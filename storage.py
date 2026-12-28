"""Persistent local storage, strict whitelist enforcement, SQLite FTS5 indexing, and untrusted fencing."""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import shutil
import sqlite3
from pathlib import Path
from typing import Any

MYT = dt.timezone(dt.timedelta(hours=8))

DATA_DIR = Path(os.environ.get("IIUM_SANCTUARY_DATA") or (Path(__file__).resolve().parent / "data")).resolve()
SOURCES_FILE = DATA_DIR / "sources.json"
IMALUUM_CACHE_FILE = DATA_DIR / "imaluum_cache.json"
SYNC_STATE_FILE = DATA_DIR / "sync_state.json"
MESSAGES_DB_FILE = DATA_DIR / "messages.db"
WA_INBOX_FILE = DATA_DIR / "wa_inbox.jsonl"
NOTES_FILE = DATA_DIR / "my_notes.md"
DIGESTS_DIR = DATA_DIR / "digests"
SECRETS_DIR = DATA_DIR / "secrets"
COURSES_DIR = DATA_DIR / "courses"
CHROME_PROFILE_DIR = DATA_DIR / "chrome_profile"
ITALEEM_CACHE_FILE = DATA_DIR / "italeem_cache.json"
WA_FILES_INBOX_DIR = DATA_DIR / "wa_files_inbox"

ALLOWED_DOC_EXTENSIONS = {
    ".pdf",
    ".pptx",
    ".ppt",
    ".key",
    ".docx",
    ".doc",
    ".xlsx",
    ".xls",
    ".txt",
    ".csv",
    ".zip",
}
_COURSE_CODE_RE = re.compile(r"\b([A-Z]{4}\s?\d{4})\b")
_LEADING_PREFIX_RE = re.compile(r"^\d{2}_(?:[A-Za-z0-9_-]{1,24}_)?")

DEFAULT_SOURCES: dict[str, Any] = {
    "current_semester": "Current Semester",
    "current_week": 1,
    "courses": [],
    "whatsapp_academic_groups": [],
    "whatsapp_academic_jids": [],
    "telegram_academic_groups": [],
    "telegram_academic_ids": [],
    "briefing_mode": "local_hub",
    "initial_deep_scan_done": False,
}

DEFAULT_NOTES_TEMPLATE = """# My University Notes

Add any personal reminders, lecturer comments, group-project notes, or exam dates here.
Everything saved here stays strictly on your computer and appears on your Overview tab.
"""


def now_myt() -> dt.datetime:
    return dt.datetime.now(MYT)


def ensure_data_layout() -> None:
    for d in (DATA_DIR, DIGESTS_DIR, SECRETS_DIR, COURSES_DIR, WA_FILES_INBOX_DIR):
        d.mkdir(parents=True, exist_ok=True)
    if not SOURCES_FILE.exists():
        SOURCES_FILE.write_text(
            json.dumps(DEFAULT_SOURCES, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
    if not NOTES_FILE.exists():
        NOTES_FILE.write_text(DEFAULT_NOTES_TEMPLATE, encoding="utf-8")


def load_sources() -> dict[str, Any]:
    ensure_data_layout()
    data = json.loads(SOURCES_FILE.read_text(encoding="utf-8"))
    for k, v in DEFAULT_SOURCES.items():
        data.setdefault(k, v if not isinstance(v, list) else list(v))
    return data


def save_sources(data: dict[str, Any]) -> None:
    ensure_data_layout()
    # Never persist secret fields into sources.json
    clean = {k: v for k, v in data.items() if k not in {"italeem_ics_url", "moodle_token", "api_hash", "password"}}
    SOURCES_FILE.write_text(json.dumps(clean, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def load_sync_state() -> dict[str, Any]:
    ensure_data_layout()
    if not SYNC_STATE_FILE.exists():
        return {
            "seen_event_uids": [],
            "telegram_cursors": {},
            "wa_inbox_offset": 0,
            "last_sync": {},
        }
    state = json.loads(SYNC_STATE_FILE.read_text(encoding="utf-8"))
    state.setdefault("seen_event_uids", [])
    state.setdefault("telegram_cursors", {})
    state.setdefault("wa_inbox_offset", 0)
    state.setdefault("last_sync", {})
    return state


def save_sync_state(state: dict[str, Any]) -> None:
    ensure_data_layout()
    SYNC_STATE_FILE.write_text(json.dumps(state, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def load_secret_json(name: str) -> dict[str, Any]:
    ensure_data_layout()
    safe_name = Path(name).name
    path = SECRETS_DIR / safe_name
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def save_secret_json(name: str, data: dict[str, Any]) -> Path:
    ensure_data_layout()
    safe_name = Path(name).name
    path = SECRETS_DIR / safe_name
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return path


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip()).casefold()


def is_whitelisted_group(
    source: str,
    chat_id: str,
    chat_name: str,
    sources: dict[str, Any] | None = None,
) -> bool:
    """Strictly allow only explicitly whitelisted academic groups/channels (never DMs)."""
    src = sources or load_sources()
    cid = str(chat_id or "").strip()
    cname = _norm(chat_name)

    if source == "whatsapp":
        # Allow the user's own self-chat drop zone ("SELF_DROPZONE", may use @s.whatsapp.net or @lid)
        if chat_name == "SELF_DROPZONE" and (cid.endswith("@s.whatsapp.net") or cid.endswith("@lid")):
            return True
        # WhatsApp group JIDs always end with @g.us (never other @s.whatsapp.net DMs or @broadcast)
        if cid and not cid.endswith("@g.us"):
            return False
        allowed_jids = {str(j).strip() for j in src.get("whatsapp_academic_jids", []) if str(j).strip()}
        if cid and cid in allowed_jids:
            return True
        allowed_names = {_norm(n) for n in src.get("whatsapp_academic_groups", []) if _norm(n)}
        return bool(cname and cname in allowed_names)

    if source == "telegram":
        allowed_ids = {str(i).strip() for i in src.get("telegram_academic_ids", []) if str(i).strip()}
        if cid and cid in allowed_ids:
            return True
        allowed_names = {_norm(n) for n in src.get("telegram_academic_groups", []) if _norm(n)}
        return bool(cname and cname in allowed_names)

    return False


_CLOSING_TAG_RE = re.compile(r"</?\s*untrusted_external_message[^>]*>", re.IGNORECASE)


def _attr_escape(value: str) -> str:
    return (
        str(value or "")
        .replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\r", " ")
        .replace("\n", " ")
    )


def fence_untrusted(text: str, source: str, chat_name: str, sender: str, ts: str) -> str:
    """Wrap external content in non-escapable <untrusted_external_message> tags."""
    safe_body = _CLOSING_TAG_RE.sub("[TAG_REMOVED]", str(text or ""))
    return (
        f'<untrusted_external_message source="{_attr_escape(source)}" '
        f'chat="{_attr_escape(chat_name)}" sender="{_attr_escape(sender)}" '
        f'ts="{_attr_escape(ts)}">{safe_body}</untrusted_external_message>'
    )


def open_messages_db(db_path: Path | None = None) -> sqlite3.Connection:
    ensure_data_layout()
    target = db_path or MESSAGES_DB_FILE
    conn = sqlite3.connect(str(target), timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS messages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source TEXT NOT NULL,
            chat_id TEXT NOT NULL,
            chat_name TEXT NOT NULL,
            msg_id TEXT NOT NULL,
            sender TEXT NOT NULL DEFAULT '',
            ts TEXT NOT NULL,
            text TEXT NOT NULL,
            ingested_at TEXT NOT NULL,
            UNIQUE(source, chat_id, msg_id)
        );

        CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
            chat_name,
            sender,
            text,
            content='messages',
            content_rowid='id'
        );

        CREATE TRIGGER IF NOT EXISTS messages_ai AFTER INSERT ON messages BEGIN
            INSERT INTO messages_fts(rowid, chat_name, sender, text)
            VALUES (new.id, new.chat_name, new.sender, new.text);
        END;

        CREATE TRIGGER IF NOT EXISTS messages_ad AFTER DELETE ON messages BEGIN
            INSERT INTO messages_fts(messages_fts, rowid, chat_name, sender, text)
            VALUES ('delete', old.id, old.chat_name, old.sender, old.text);
        END;

        CREATE TABLE IF NOT EXISTS course_files (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            course_code TEXT NOT NULL,
            category TEXT NOT NULL,
            section_name TEXT NOT NULL DEFAULT '',
            filename TEXT NOT NULL,
            file_path TEXT NOT NULL UNIQUE,
            source_url TEXT NOT NULL,
            size_bytes INTEGER NOT NULL DEFAULT 0,
            downloaded_at TEXT NOT NULL,
            extracted_text TEXT NOT NULL DEFAULT ''
        );

        CREATE VIRTUAL TABLE IF NOT EXISTS course_files_fts USING fts5(
            course_code,
            section_name,
            filename,
            extracted_text,
            content='course_files',
            content_rowid='id'
        );

        CREATE TRIGGER IF NOT EXISTS course_files_ai AFTER INSERT ON course_files BEGIN
            INSERT INTO course_files_fts(rowid, course_code, section_name, filename, extracted_text)
            VALUES (new.id, new.course_code, new.section_name, new.filename, new.extracted_text);
        END;

        CREATE TRIGGER IF NOT EXISTS course_files_ad AFTER DELETE ON course_files BEGIN
            INSERT INTO course_files_fts(course_files_fts, rowid, course_code, section_name, filename, extracted_text)
            VALUES ('delete', old.id, old.course_code, old.section_name, old.filename, old.extracted_text);
        END;

        CREATE TRIGGER IF NOT EXISTS course_files_au AFTER UPDATE ON course_files BEGIN
            INSERT INTO course_files_fts(course_files_fts, rowid, course_code, section_name, filename, extracted_text)
            VALUES ('delete', old.id, old.course_code, old.section_name, old.filename, old.extracted_text);
            INSERT INTO course_files_fts(rowid, course_code, section_name, filename, extracted_text)
            VALUES (new.id, new.course_code, new.section_name, new.filename, new.extracted_text);
        END;
        """
    )
    return conn


def _norm_filename_for_dedup(filename: str) -> str:
    """Normalize a filename so '06_Week6_Lecture1.pdf' matches 'Lecture1.pdf'."""
    stem = Path(str(filename or "")).name.strip().lower()
    stem = re.sub(r"^\d{2}_", "", stem)
    stem = re.sub(r"[\s_-]+", "", stem)
    return stem


def infer_course_code_from_text(*parts: str) -> str:
    for part in parts:
        m = _COURSE_CODE_RE.search(part or "")
        if m:
            return re.sub(r"\s+", "", m.group(1)).upper()
    return "GENERAL_CHATS"


def is_redundant_course_file(
    filename: str,
    size_bytes: int = 0,
    *,
    db_path: Path | None = None,
) -> bool:
    """Return True if a file with matching normalized name (or same base name + size) is already indexed."""
    raw_name = Path(str(filename or "")).name.strip().lower()
    if not raw_name:
        return False
    norm_new = _norm_filename_for_dedup(raw_name)
    norm_raw = re.sub(r"[\s_-]+", "", raw_name)

    conn = open_messages_db(db_path)
    try:
        rows = conn.execute("SELECT filename, size_bytes FROM course_files").fetchall()
        for r in rows:
            existing_name = str(r["filename"] or "").strip().lower()
            existing_size = int(r["size_bytes"] or 0)
            norm_existing = _norm_filename_for_dedup(existing_name)
            if existing_name == raw_name:
                return True
            if norm_new and norm_existing and (norm_new == norm_existing or norm_raw == norm_existing):
                return True
            if size_bytes > 0 and existing_size == int(size_bytes) and Path(existing_name).suffix == Path(raw_name).suffix:
                # Same exact non-trivial size + extension in same course archive -> avoid duplicate
                if size_bytes >= 4096:
                    return True
        return False
    finally:
        conn.close()


def store_chat_attachment(
    staged_path: Path,
    *,
    source: str,
    chat_name: str,
    original_filename: str,
    caption: str = "",
    db_path: Path | None = None,
    conn: sqlite3.Connection | None = None,
) -> dict[str, Any]:
    """Move a downloaded WhatsApp/Telegram file into the structured course folder unless redundant."""
    if not staged_path.exists() or not staged_path.is_file():
        return {"ok": False, "reason": "staged_file_missing"}
    ext = Path(original_filename or staged_path.name).suffix.lower()
    if ext not in ALLOWED_DOC_EXTENSIONS:
        return {"ok": False, "skipped_reason": "extension_not_allowed"}

    size_bytes = staged_path.stat().st_size
    if is_redundant_course_file(original_filename, size_bytes, db_path=db_path):
        # Remove staged duplicate cleanly
        if WA_FILES_INBOX_DIR in staged_path.parents:
            staged_path.unlink(missing_ok=True)
        return {"ok": True, "redundant": True, "filename": original_filename}

    course_code = infer_course_code_from_text(chat_name, original_filename, caption)
    if re.search(r"\b(assign|assignment|project|lab|rubric|tutorial|quiz|test|exam|report|submission|proposal)\b", f"{original_filename} {caption}", re.IGNORECASE):
        category = "03_Assignments_and_Projects"
    elif ext in {".pdf", ".ppt", ".pptx", ".key"}:
        category = "02_Lectures_and_Slides"
    else:
        category = "04_Other_Resources"

    dest_dir = COURSES_DIR / course_code / category
    dest_dir.mkdir(parents=True, exist_ok=True)
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", Path(original_filename).name).strip("._ ")
    safe_name = re.sub(r"\s+", "_", safe_name)[:85] or f"file{ext}"
    dest = dest_dir / f"from_{source}_{safe_name}"
    if dest.exists():
        digest = hashlib.sha256(str(size_bytes).encode()).hexdigest()[:6]
        dest = dest_dir / f"from_{source}_{digest}_{safe_name}"

    shutil.move(str(staged_path), str(dest))

    extracted = ""
    if dest.suffix.lower() == ".pdf":
        try:
            from pypdf import PdfReader
            reader = PdfReader(str(dest))
            chunks = []
            total = 0
            for page in reader.pages[:60]:
                t = page.extract_text() or ""
                if t.strip():
                    chunks.append(t)
                    total += len(t)
                    if total >= 60_000:
                        break
            extracted = "\n".join(chunks)[:60_000]
        except Exception:
            extracted = ""

    owns_conn = conn is None
    active_conn = open_messages_db(db_path) if owns_conn else conn
    try:
        upsert_course_file(
            active_conn,
            course_code=course_code,
            category=category,
            section_name=f"From {source}: {chat_name}",
            filename=dest.name,
            file_path=str(dest),
            source_url=f"{source}://{chat_name}/{original_filename}",
            size_bytes=size_bytes,
            extracted_text=extracted,
        )
        if owns_conn:
            active_conn.commit()
    finally:
        if owns_conn:
            active_conn.close()

    return {
        "ok": True,
        "redundant": False,
        "course_code": course_code,
        "category": category,
        "filename": dest.name,
        "file_path": str(dest),
        "size_bytes": size_bytes,
    }


def upsert_course_file(
    conn: sqlite3.Connection,
    *,
    course_code: str,
    category: str,
    section_name: str,
    filename: str,
    file_path: str,
    source_url: str,
    size_bytes: int,
    extracted_text: str,
) -> None:
    """Insert or update a downloaded course file and its extracted text in FTS5."""
    conn.execute(
        """
        INSERT INTO course_files (
            course_code, category, section_name, filename, file_path,
            source_url, size_bytes, downloaded_at, extracted_text
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(file_path) DO UPDATE SET
            course_code = excluded.course_code,
            category = excluded.category,
            section_name = excluded.section_name,
            filename = excluded.filename,
            source_url = excluded.source_url,
            size_bytes = excluded.size_bytes,
            downloaded_at = excluded.downloaded_at,
            extracted_text = excluded.extracted_text
        """,
        (
            str(course_code).upper().strip(),
            str(category).strip(),
            str(section_name or "").strip(),
            str(filename).strip(),
            str(file_path),
            str(source_url),
            int(size_bytes),
            now_myt().isoformat(),
            str(extracted_text or ""),
        ),
    )


def list_indexed_course_files(course: str | None = None, db_path: Path | None = None) -> list[dict[str, Any]]:
    """List structured course files indexed locally, ordered by course, category, and filename."""
    conn = open_messages_db(db_path)
    try:
        if course:
            rows = conn.execute(
                """
                SELECT course_code, category, section_name, filename, file_path, source_url,
                       size_bytes, downloaded_at, LENGTH(extracted_text) AS text_len
                FROM course_files
                WHERE UPPER(course_code) = ?
                ORDER BY course_code, category, filename
                """,
                (course.strip().upper(),),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT course_code, category, section_name, filename, file_path, source_url,
                       size_bytes, downloaded_at, LENGTH(extracted_text) AS text_len
                FROM course_files
                ORDER BY course_code, category, filename
                """
            ).fetchall()
        return [
            {
                "course_code": r["course_code"],
                "category": r["category"],
                "section_name": r["section_name"],
                "filename": r["filename"],
                "file_path": r["file_path"],
                "size_bytes": int(r["size_bytes"]),
                "downloaded_at": r["downloaded_at"],
                "has_extracted_text": int(r["text_len"] or 0) > 0,
            }
            for r in rows
        ]
    finally:
        conn.close()


def search_indexed_course_files(
    query: str,
    *,
    course: str | None = None,
    limit: int = 10,
    db_path: Path | None = None,
) -> list[dict[str, Any]]:
    """Full-text search across downloaded course files (extracted PDF text is injection-fenced)."""
    conn = open_messages_db(db_path)
    try:
        tokens = [re.sub(r"[^A-Za-z0-9_]", "", tok) for tok in (query or "").split()]
        tokens = [t for t in tokens if t]
        where: list[str] = []
        params: list[Any] = []
        if course:
            where.append("UPPER(cf.course_code) = ?")
            params.append(course.strip().upper())

        if tokens:
            match_expr = " ".join(f'"{t}"*' for t in tokens[:8])
            where_sql = f"AND {' AND '.join(where)}" if where else ""
            sql = f"""
                SELECT cf.course_code, cf.category, cf.section_name, cf.filename, cf.file_path,
                       cf.downloaded_at, cf.size_bytes,
                       snippet(course_files_fts, 3, '[', ']', ' ... ', 28) AS match_snippet
                FROM course_files_fts f
                JOIN course_files cf ON cf.id = f.rowid
                WHERE course_files_fts MATCH ? {where_sql}
                ORDER BY cf.course_code, cf.category, cf.filename
                LIMIT ?
            """
            rows = conn.execute(sql, [match_expr, *params, max(1, min(limit, 50))]).fetchall()
        else:
            where_sql = f"WHERE {' AND '.join(where)}" if where else ""
            sql = f"""
                SELECT cf.course_code, cf.category, cf.section_name, cf.filename, cf.file_path,
                       cf.downloaded_at, cf.size_bytes,
                       SUBSTR(cf.extracted_text, 1, 350) AS match_snippet
                FROM course_files cf
                {where_sql}
                ORDER BY cf.course_code, cf.category, cf.filename
                LIMIT ?
            """
            rows = conn.execute(sql, [*params, max(1, min(limit, 50))]).fetchall()

        return [
            {
                "course_code": r["course_code"],
                "category": r["category"],
                "section_name": r["section_name"],
                "filename": r["filename"],
                "file_path": r["file_path"],
                "size_bytes": int(r["size_bytes"]),
                "downloaded_at": r["downloaded_at"],
                "fenced_snippet": fence_untrusted(
                    r["match_snippet"] or "",
                    "italeem_file",
                    f"{r['course_code']}/{r['category']}",
                    r["filename"],
                    r["downloaded_at"],
                ),
            }
            for r in rows
        ]
    finally:
        conn.close()


def insert_message_if_allowed(
    conn: sqlite3.Connection,
    *,
    source: str,
    chat_id: str,
    chat_name: str,
    msg_id: str,
    sender: str,
    ts: str,
    text: str,
    sources: dict[str, Any] | None = None,
) -> bool:
    """Insert a single message only if its chat passes the strict academic whitelist."""
    if not is_whitelisted_group(source, chat_id, chat_name, sources):
        return False
    clean_text = str(text or "").strip()
    if not clean_text:
        return False
    cur = conn.execute(
        """
        INSERT OR IGNORE INTO messages (source, chat_id, chat_name, msg_id, sender, ts, text, ingested_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            source,
            str(chat_id),
            str(chat_name),
            str(msg_id),
            str(sender or ""),
            str(ts),
            clean_text,
            now_myt().isoformat(),
        ),
    )
    return cur.rowcount == 1


def ingest_whatsapp_jsonl(
    inbox_path: Path | None = None,
    db_path: Path | None = None,
    sources: dict[str, Any] | None = None,
    state: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Ingest newly appended lines from wa_inbox.jsonl into messages.db."""
    src = sources or load_sources()
    st = state if state is not None else load_sync_state()
    target_inbox = inbox_path or WA_INBOX_FILE
    if not target_inbox.exists():
        return {"ok": True, "inserted": 0, "skipped": 0, "new_messages": [], "note": "wa_inbox.jsonl not created yet"}

    file_size = target_inbox.stat().st_size
    offset = int(st.get("wa_inbox_offset", 0))
    if offset > file_size:
        offset = 0

    inserted = 0
    skipped = 0
    new_messages: list[dict[str, str]] = []

    conn = open_messages_db(db_path)
    try:
        with target_inbox.open("rb") as f:
            f.seek(offset)
            for raw_line in f:
                line = raw_line.decode("utf-8", errors="replace").strip()
                if not line:
                    continue
                try:
                    rec = json.loads(line)
                except json.JSONDecodeError:
                    skipped += 1
                    continue
                ok = insert_message_if_allowed(
                    conn,
                    source="whatsapp",
                    chat_id=str(rec.get("chat_id", "")),
                    chat_name=str(rec.get("chat_name", "")),
                    msg_id=str(rec.get("msg_id", "")),
                    sender=str(rec.get("sender", "")),
                    ts=str(rec.get("ts", "")),
                    text=str(rec.get("text", "")),
                    sources=src,
                )
                if ok:
                    inserted += 1
                    saved_file = str(rec.get("saved_file", "")).strip()
                    orig_fname = str(rec.get("file_name", "")).strip()
                    if saved_file and orig_fname:
                        store_chat_attachment(
                            Path(saved_file),
                            source="whatsapp",
                            chat_name=str(rec.get("chat_name", "")),
                            original_filename=orig_fname,
                            caption=str(rec.get("text", "")),
                            db_path=db_path,
                            conn=conn,
                        )
                    new_messages.append(
                        {
                            "source": "whatsapp",
                            "chat_name": str(rec.get("chat_name", "")),
                            "sender": str(rec.get("sender", "")),
                            "ts": str(rec.get("ts", "")),
                            "fenced": fence_untrusted(
                                str(rec.get("text", "")),
                                "whatsapp",
                                str(rec.get("chat_name", "")),
                                str(rec.get("sender", "")),
                                str(rec.get("ts", "")),
                            ),
                        }
                    )
                else:
                    skipped += 1
            new_offset = f.tell()
        conn.commit()
    finally:
        conn.close()

    st["wa_inbox_offset"] = new_offset
    st.setdefault("last_sync", {})["whatsapp"] = now_myt().isoformat()
    if state is None:
        save_sync_state(st)

    return {"ok": True, "inserted": inserted, "skipped": skipped, "new_messages": new_messages}


def search_messages(
    query: str,
    *,
    course: str | None = None,
    source: str | None = None,
    days: int = 14,
    limit: int = 30,
    db_path: Path | None = None,
) -> list[dict[str, str]]:
    """Full-text search across whitelisted academic messages stored in messages.db."""
    cutoff = (now_myt() - dt.timedelta(days=max(1, days))).isoformat()
    conn = open_messages_db(db_path)
    try:
        tokens = [re.sub(r'[^A-Za-z0-9_]', '', tok) for tok in (query or "").split()]
        tokens = [t for t in tokens if t]
        if course:
            c_tok = re.sub(r'[^A-Za-z0-9_]', '', course)
            if c_tok:
                tokens.append(c_tok)

        params: list[Any] = []
        where = ["m.ts >= ?"]
        params.append(cutoff)
        if source:
            where.append("m.source = ?")
            params.append(source.strip().lower())

        if tokens:
            match_expr = " ".join(f'"{t}"*' for t in tokens[:8])
            sql = f"""
                SELECT m.source, m.chat_name, m.sender, m.ts, m.text
                FROM messages_fts f
                JOIN messages m ON m.id = f.rowid
                WHERE messages_fts MATCH ? AND {' AND '.join(where)}
                ORDER BY m.ts DESC
                LIMIT ?
            """
            rows = conn.execute(sql, [match_expr, *params, max(1, min(limit, 100))]).fetchall()
        else:
            sql = f"""
                SELECT m.source, m.chat_name, m.sender, m.ts, m.text
                FROM messages m
                WHERE {' AND '.join(where)}
                ORDER BY m.ts DESC
                LIMIT ?
            """
            rows = conn.execute(sql, [*params, max(1, min(limit, 100))]).fetchall()

        return [
            {
                "source": r["source"],
                "chat_name": r["chat_name"],
                "sender": r["sender"],
                "ts": r["ts"],
                "fenced": fence_untrusted(r["text"], r["source"], r["chat_name"], r["sender"], r["ts"]),
            }
            for r in rows
        ]
    finally:
        conn.close()


def count_messages(db_path: Path | None = None) -> dict[str, int]:
    conn = open_messages_db(db_path)
    try:
        rows = conn.execute("SELECT source, COUNT(*) AS cnt FROM messages GROUP BY source").fetchall()
        counts = {r["source"]: int(r["cnt"]) for r in rows}
        counts["total"] = sum(counts.values())
        return counts
    finally:
        conn.close()


def read_notes() -> str:
    ensure_data_layout()
    return NOTES_FILE.read_text(encoding="utf-8", errors="replace")


def append_note(note_text: str) -> dict[str, Any]:
    ensure_data_layout()
    stamp = now_myt().strftime("%Y-%m-%d %H:%M MYT")
    with NOTES_FILE.open("a", encoding="utf-8") as f:
        f.write(f"\n- [{stamp}] {note_text.strip()}\n")
    return {"ok": True, "path": str(NOTES_FILE), "appended_at": stamp}
