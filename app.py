#!/usr/bin/env python3
"""Generate a self-contained tabbed HTML dashboard from d:\\OS\\iium-tracker-data.

Reads (read-only):
  - imaluum_cache.json
  - italeem_cache.json
  - sources.json
  - sync_state.json
  - my_notes.md
  - wa_listener.log
  - messages.db (messages + course_files tables, opened read-only)
  - courses/*/01_Announcements/*.md (deduplicated)

Explicitly excludes secrets/ and chrome_profile/.

Usage:
  py build_dashboard.py                # write static dashboard.html
  python app.py --serve        # serve live dashboard with working Refresh button
  py build_dashboard.py --out C:\\path\\to\\dashboard.html
"""

from __future__ import annotations

import argparse
import datetime as dt
import gzip
import hashlib
import http.server
import json
import os
import shutil
import sys
import mimetypes
import pathlib
import re
import sqlite3
import subprocess
import threading
import time
import urllib.parse
import webbrowser
from typing import Any

APP_ROOT = pathlib.Path(__file__).resolve().parent
if str(APP_ROOT) not in sys.path:
    sys.path.insert(0, str(APP_ROOT))
DATA_DIR = pathlib.Path(os.environ.get("IIUM_SANCTUARY_DATA") or (APP_ROOT / "data")).resolve()
DEFAULT_OUT = DATA_DIR / "dashboard.html"


def read_json(path: pathlib.Path, default: Any = None) -> Any:
    if not path.exists():
        return default if default is not None else {}
    return json.loads(path.read_text(encoding="utf-8", errors="replace"))


def read_text(path: pathlib.Path) -> str:
    if not path.exists():
        return ""
    return path.read_text(encoding="utf-8", errors="replace").strip()


def load_announcements(courses_dir: pathlib.Path) -> list[dict[str, str]]:
    """Read and deduplicate announcement markdown files under courses/*/01_Announcements."""
    seen: set[str] = set()
    items: list[dict[str, str]] = []
    if not courses_dir.exists():
        return items

    for md_path in sorted(courses_dir.glob("*/01_Announcements/*.md")):
        raw = read_text(md_path)
        if not raw:
            continue
        lines = raw.splitlines()
        title = lines[0].lstrip("# ").strip() if lines else md_path.stem
        course = md_path.parent.parent.name
        date = ""
        url = ""
        body_start = 1

        for idx, line in enumerate(lines[1:], start=1):
            stripped = line.strip()
            if not stripped:
                body_start = idx + 1
                break
            m_course = re.match(r"^-\s*Course:\s*(.+)$", stripped, re.I)
            m_date = re.match(r"^-\s*Date:\s*(.+)$", stripped, re.I)
            m_src = re.match(r"^-\s*Source:\s*(.+)$", stripped, re.I)
            if m_course:
                course = m_course.group(1).strip()
            elif m_date:
                date = m_date.group(1).strip()
            elif m_src:
                url = m_src.group(1).strip()
            body_start = idx + 1

        # Deduplicate parent/reply copies sharing the same base discussion URL
        base_url = url.split("&parent=")[0] if url else ""
        dedup_key = base_url or f"{course}|{date}|{title}"
        if dedup_key in seen:
            continue
        seen.add(dedup_key)

        body = "\n".join(lines[body_start:]).strip()
        # Extract author if present ("by NAME ...")
        author = ""
        m_author = re.search(r"\bby\s*\n\s*([^\n]+)", body)
        if m_author:
            author = m_author.group(1).strip()
            # Clean trailing staff/ID numbers if present
            author = re.sub(r"\s+\S*\d{3,}\s*$", "", author).strip()

        # Trim Moodle boilerplate trailing "Permalink"
        body = re.sub(r"\n?Permalink\s*$", "", body).strip()

        items.append(
            {
                "course": course,
                "date": date,
                "author": author or "i-Ta'LeEm Forum",
                "title": title,
                "url": base_url or url,
                "body": body,
            }
        )

    items.sort(key=lambda x: (x["date"], x["course"], x["title"]), reverse=True)
    return items


def load_sqlite_data(db_path: pathlib.Path, courses_root: pathlib.Path | None = None) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    if not db_path.exists():
        return [], []

    # Open read-only URI so we never interfere with active WAL listeners
    uri = f"file:{db_path.as_posix()}?mode=ro"
    conn = sqlite3.connect(uri, uri=True)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.cursor()
        tables = {
            r[0]
            for r in cur.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }

        messages: list[dict[str, Any]] = []
        if "messages" in tables:
            for r in cur.execute(
                "SELECT id, source, chat_id, chat_name, msg_id, sender, ts, text, ingested_at "
                "FROM messages ORDER BY ts DESC, id DESC"
            ).fetchall():
                messages.append(dict(r))

        course_files: list[dict[str, Any]] = []
        if "course_files" in tables:
            for r in cur.execute(
                "SELECT id, course_code, category, section_name, filename, file_path, "
                "source_url, size_bytes, downloaded_at, length(COALESCE(extracted_text, '')) AS text_len "
                "FROM course_files ORDER BY course_code, section_name, filename"
            ).fetchall():
                row = dict(r)
                fp = pathlib.Path(row.get("file_path") or "")
                croot = courses_root or (db_path.parent / "courses")
                try:
                    rel = fp.relative_to(croot).as_posix()
                except ValueError:
                    rel = f"{row['course_code']}/{row['category']}/{row['filename']}"
                row["rel_path"] = rel
                # Detect converted sibling PDF for PPTX/PPT/DOCX/DOC files
                pdf_candidate = (croot / rel).with_suffix(".pdf")
                if pdf_candidate.suffix.lower() == ".pdf" and (croot / rel).suffix.lower() != ".pdf" and pdf_candidate.is_file():
                    row["pdf_rel_path"] = pdf_candidate.relative_to(croot).as_posix()
                    row["pdf_size_bytes"] = pdf_candidate.stat().st_size
                else:
                    row["pdf_rel_path"] = ""
                    row["pdf_size_bytes"] = 0
                course_files.append(row)

        return messages, course_files
    finally:
        conn.close()


def parse_exams(raw_exams: list[list[str]]) -> list[dict[str, str]]:
    if not raw_exams or len(raw_exams) < 2:
        return []
    rows: list[dict[str, str]] = []
    for r in raw_exams[1:]:
        r = list(r) + [""] * max(0, 7 - len(r))
        date = (r[3] or "").strip()
        lower = date.lower()
        if "no final" in lower:
            etype = "none"
        elif re.match(r"^\d{2}/\d{2}/\d{4}$", date):
            etype = "scheduled"
        else:
            etype = "other"
        rows.append(
            {
                "code": (r[0] or "").strip(),
                "name": (r[1] or "").strip(),
                "section": (r[2] or "").strip(),
                "date": date or "TBA",
                "time": (r[4] or "").strip() or "—",
                "venue": (r[5] or "").strip() or "—",
                "seat": (r[6] or "").strip() or "—",
                "type": etype,
            }
        )
    return rows


def parse_cam(raw_cam: list[list[str]]) -> list[dict[str, Any]]:
    if not raw_cam or len(raw_cam) < 2:
        return []
    rows: list[dict[str, Any]] = []
    current_code = ""
    for r in raw_cam[1:]:
        r = list(r) + [""] * max(0, 5 - len(r))
        code = (r[0] or "").strip()
        if code:
            current_code = code
        rows.append(
            {
                "code": code or current_code,
                "section": (r[1] or "").strip(),
                "item": (r[2] or "").strip(),
                "marking": (r[3] or "").strip(),
                "actual": (r[4] or "").strip(),
                "isTotal": bool(code),
            }
        )
    return rows


def clean_grade_str(val: str) -> str:
    return re.sub(r"\s*Actions\s+Grade\s+analysis\s*$", "", val or "").strip()


def classify_link(url: str, context: str = "") -> str:
    """Classify a shared URL by what it does so links are cleanly foldered in the dashboard."""
    u = (url or "").lower()
    if any(k in u for k in ("drive.google.com/drive/folders", "drive.google.com/file", "colab.research.google.com", "github.io", "github.com")):
        return "project_files"
    if any(k in u for k in ("1drv.ms/w/", "docs.google.com/document", "sharepoint.com", ".docx", ".doc", ".pdf")):
        return "docs"
    if any(k in u for k in ("docs.google.com/spreadsheets", "docs.google.com/presentation", "canva.link", "canva.com", ".pptx", ".xlsx")):
        return "slides_sheets"
    if any(k in u for k in ("forms.gle", "docs.google.com/forms", "forms.office.com")):
        return "forms"
    if any(k in u for k in ("meet.google.com", "teams.microsoft.com", "zoom.us", "tel.meet")):
        return "meetings"
    return "other"


def infer_link_course(url: str, group: str = "", context: str = "") -> str:
    """Infer any 4-letter + 4-digit IIUM course code (e.g. CSCI2304, INFO2101, UNGS1301)."""
    combined = f"{group} {context} {url}".upper()
    m = re.search(r"\b([A-Z]{4})\s?(\d{4})\b", combined)
    if m:
        return f"{m.group(1)}{m.group(2)}"
    return "GENERAL"


def friendly_link_label(url: str, context: str = "") -> str:
    """Generate a short, scannable title so the user never has to read raw URLs."""
    u = (url or "").lower()
    if "drive.google.com/drive/folders" in u:
        return "Google Drive Project Folder"
    if "drive.google.com/file" in u:
        return "Google Drive Shared File"
    if "1drv.ms/w/" in u:
        return "OneDrive Word Document (.docx)"
    if "docs.google.com/document" in u:
        return "Google Doc"
    if "docs.google.com/spreadsheets" in u:
        return "Google Sheet"
    if "docs.google.com/presentation" in u:
        return "Google Slides"
    if "canva.link" in u or "canva.com" in u:
        return "Canva Slides / Design"
    if "forms.gle" in u or "docs.google.com/forms" in u:
        return "Google Form / Survey"
    if "teams.microsoft.com" in u:
        return "Microsoft Teams Meeting"
    if "meet.google.com" in u:
        return "Google Meet Class"
    if "t.me/" in u:
        return "Telegram Channel / Group"
    if "facebook.com" in u:
        return "Facebook Post"
    if "instagram.com" in u:
        return "Instagram Post"
    m = re.match(r"https?://([^/]+)", url or "")
    return m.group(1) if m else url[:50]


def extract_shared_links(
    messages: list[dict[str, Any]],
    announcements: list[dict[str, str]],
) -> list[dict[str, str]]:
    """Extract and deduplicate HTTP/HTTPS URLs from WhatsApp, Telegram, and i-Ta'LeEm announcements."""
    url_re = re.compile(r"https?://[^\s<>'\"\)\]]+", re.IGNORECASE)
    seen: set[str] = set()
    items: list[dict[str, str]] = []

    for m in messages:
        text = str(m.get("text") or "")
        for raw in url_re.findall(text):
            url = raw.rstrip(".,;:!?")
            if url in seen:
                continue
            seen.add(url)
            ctx = " ".join(text.split())[:180]
            grp = str(m.get("chat_name") or "")
            items.append(
                {
                    "url": url,
                    "label": friendly_link_label(url, ctx),
                    "course": infer_link_course(url, grp, ctx),
                    "category": classify_link(url, ctx),
                    "source": str(m.get("source") or "chat"),
                    "group": grp,
                    "sender": str(m.get("sender") or ""),
                    "date": str(m.get("ts") or "")[:16].replace("T", " "),
                    "context": ctx,
                }
            )

    for a in announcements:
        body = str(a.get("body") or "")
        for raw in url_re.findall(body):
            url = raw.rstrip(".,;:!?")
            if url in seen:
                continue
            seen.add(url)
            ctx = str(a.get("title") or "")[:180]
            grp = str(a.get("course") or "")
            items.append(
                {
                    "url": url,
                    "label": friendly_link_label(url, ctx),
                    "course": infer_link_course(url, grp, ctx),
                    "category": classify_link(url, ctx),
                    "source": "italeem",
                    "group": grp,
                    "sender": str(a.get("author") or "i-Ta'LeEm"),
                    "date": str(a.get("date") or ""),
                    "context": ctx,
                }
            )

    items.sort(key=lambda x: x["date"], reverse=True)
    return items


def build_payload(data_dir: pathlib.Path) -> dict[str, Any]:
    imaluum = read_json(data_dir / "imaluum_cache.json", {})
    italeem = read_json(data_dir / "italeem_cache.json", {})
    sources = read_json(data_dir / "sources.json", {})
    sync_state = read_json(data_dir / "sync_state.json", {})
    my_notes = read_text(data_dir / "my_notes.md")
    wa_log_raw = read_text(data_dir / "wa_listener.log")
    wa_log_lines = [ln for ln in wa_log_raw.splitlines() if ln.strip()]

    messages, course_files = load_sqlite_data(data_dir / "messages.db", data_dir / "courses")
    announcements = load_announcements(data_dir / "courses")

    digests_dir = data_dir / "digests"
    digests = (
        sorted(p.name for p in digests_dir.iterdir() if p.is_file())
        if digests_dir.exists()
        else []
    )

    assignments = []
    for a in italeem.get("assignments") or []:
        status = (a.get("status") or "").strip()
        submitted = "submitted for grading" in status.lower()
        assignments.append(
            {
                "course": a.get("course", ""),
                "name": a.get("name", ""),
                "due": a.get("due", ""),
                "status": status or "Unknown",
                "submitted": submitted,
                "url": a.get("url", ""),
            }
        )

    grades = []
    for g in italeem.get("grades") or []:
        grades.append(
            {
                "course": g.get("course", ""),
                "item": g.get("item", ""),
                "grade": clean_grade_str(g.get("grade", "-")),
                "pct": (g.get("percentage") or "-").strip(),
            }
        )

    tg_names = sources.get("telegram_academic_groups") or []
    tg_ids = sources.get("telegram_academic_ids") or []
    tg_groups = [
        {"name": tg_names[i], "id": str(tg_ids[i]) if i < len(tg_ids) else ""}
        for i in range(len(tg_names))
    ]

    scores_raw = imaluum.get("scores") or []
    scores_note = ""
    if len(scores_raw) >= 2 and scores_raw[1]:
        scores_note = " ".join(str(x) for x in scores_raw[1] if x)

    generated_at = dt.datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")

    return {
        "generatedAt": generated_at,
        "dataDir": str(data_dir),
        "overview": {
            "semester": sources.get("current_semester", "Unknown"),
            "week": sources.get("current_week", "?"),
            "briefingMode": sources.get("briefing_mode", ""),
            "initialDeepScanDone": bool(sources.get("initial_deep_scan_done", False)),
            "myNotes": my_notes,
            "imaluumCapturedAt": imaluum.get("captured_at", ""),
            "italeemCapturedAt": italeem.get("captured_at", ""),
            "lastSync": sync_state.get("last_sync") or {},
            "italeemCourses": italeem.get("courses") or [],
            "imaluumCourses": imaluum.get("courses") or [],
            "timetableCount": len(imaluum.get("timetable") or []),
            "scoresNote": scores_note,
        },
        "exams": parse_exams(imaluum.get("exams") or []),
        "cam": parse_cam(imaluum.get("cam") or []),
        "grades": grades,
        "assignments": assignments,
        "announcements": announcements,
        "courseFiles": course_files,
        "messages": messages,
        "links": extract_shared_links(messages, announcements),
        "notebooks": read_json(data_dir / "notebooklm_map.json", {}),
        "gameState": read_json(data_dir / "game_state.json", {}),
        "sources": {
            "courses": sources.get("courses") or [],
            "whatsappGroups": sources.get("whatsapp_academic_groups") or [],
            "telegramGroups": tg_groups,
            "seenEventUids": sync_state.get("seen_event_uids") or [],
            "telegramCursors": sync_state.get("telegram_cursors") or {},
            "waInboxOffset": sync_state.get("wa_inbox_offset", 0),
            "waLog": wa_log_lines,
            "digests": digests,
        },
    }


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>IIUM Sanctuary — Academic Command Center</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Fraunces:ital,opsz,wght@0,9..144,400;0,9..144,600;0,9..144,700;1,9..144,400&family=JetBrains+Mono:wght@400;500;600&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <script src="https://www.gstatic.com/antigravity/web/dev/tailwindcss.min.js"></script>
  <style>
    :root {
      color-scheme: light;
      --background: #FAF7F2;
      --bg-glow-1: rgba(15, 76, 58, 0.08);
      --bg-glow-2: rgba(184, 137, 45, 0.10);
      --card: rgba(255, 255, 255, 0.88);
      --card-solid: #FFFFFF;
      --card-hover: #F5F1E8;
      --border: rgba(17, 28, 24, 0.10);
      --card-border: rgba(17, 28, 24, 0.06);
      --foreground: #111C18;
      --muted-foreground: #5C6B64;
      --placeholder: #8B9791;
      --primary: #0F4C3A;
      --primary-hover: #14634C;
      --primary-foreground: #FAF7F2;
      --accent: #B8892D;
      --accent-soft: rgba(184, 137, 45, 0.13);
      --secondary: #EFEAE0;
      --secondary-foreground: #1A2B24;
      --link: #0F4C3A;
      --success: #15803D;
      --warning: #B45309;
      --error: #B91C1C;
      --code-foreground: #0F4C3A;
      --shadow-sm: 0 2px 6px rgba(17, 28, 24, 0.04);
      --shadow-md: 0 14px 34px -14px rgba(15, 76, 58, 0.16), 0 4px 10px rgba(17, 28, 24, 0.05);
      --glass: rgba(250, 247, 242, 0.80);
      --hero-bg: linear-gradient(135deg, #FBF7EE 0%, #EFE8D8 48%, #DCEBE5 100%);
      --hero-sun: radial-gradient(circle at 86% 24%, rgba(228, 189, 104, 0.55) 0%, rgba(228, 189, 104, 0.14) 24%, transparent 56%);
      --hero-stars: 0;
      --lattice-opacity: 0.06;
      --spot-color: rgba(15, 76, 58, 0.09);
      --spot-border: rgba(184, 137, 45, 0.45);
    }
    html.dark {
      color-scheme: dark;
      --background: #060C0B;
      --bg-glow-1: rgba(16, 185, 129, 0.12);
      --bg-glow-2: rgba(228, 189, 104, 0.09);
      --card: rgba(13, 24, 22, 0.78);
      --card-solid: #0D1816;
      --card-hover: rgba(22, 40, 36, 0.80);
      --border: rgba(228, 189, 104, 0.16);
      --card-border: rgba(243, 239, 230, 0.07);
      --foreground: #F3EFE6;
      --muted-foreground: #96ABA2;
      --placeholder: #5D7269;
      --primary: #10B981;
      --primary-hover: #34D399;
      --primary-foreground: #05130E;
      --accent: #E4BD68;
      --accent-soft: rgba(228, 189, 104, 0.14);
      --secondary: rgba(22, 39, 35, 0.85);
      --secondary-foreground: #E6E0D3;
      --link: #34D399;
      --success: #34D399;
      --warning: #FBBF24;
      --error: #F87171;
      --code-foreground: #E4BD68;
      --shadow-sm: 0 2px 8px rgba(0, 0, 0, 0.40);
      --shadow-md: 0 18px 40px -16px rgba(0, 0, 0, 0.72), 0 4px 14px rgba(16, 185, 129, 0.08);
      --glass: rgba(6, 12, 11, 0.78);
      --hero-bg: linear-gradient(135deg, #071311 0%, #0C211D 52%, #13251F 100%);
      --hero-sun: radial-gradient(circle at 84% 26%, rgba(16, 185, 129, 0.28) 0%, rgba(228, 189, 104, 0.14) 26%, transparent 58%);
      --hero-stars: 0.75;
      --lattice-opacity: 0.09;
      --spot-color: rgba(228, 189, 104, 0.10);
      --spot-border: rgba(16, 185, 129, 0.50);
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      min-height: 100vh;
      background-color: var(--background);
      background-image:
        radial-gradient(960px 460px at 10% -6%, var(--bg-glow-1), transparent 62%),
        radial-gradient(820px 420px at 92% 4%, var(--bg-glow-2), transparent 60%);
      background-attachment: fixed;
      color: var(--foreground);
      font-family: "Plus Jakarta Sans", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
      transition: background-color 180ms ease, color 160ms ease;
    }

    .font-display {
      font-family: "Fraunces", Georgia, "Times New Roman", serif;
      letter-spacing: -0.02em;
    }
    .font-mono {
      font-family: "JetBrains Mono", ui-monospace, SFMono-Regular, Menlo, monospace;
    }

    .glass-bar {
      background: var(--glass);
      backdrop-filter: blur(18px);
      -webkit-backdrop-filter: blur(18px);
      transition: background-color 500ms ease, border-color 450ms ease;
    }

    .surface-card, .glow-card {
      position: relative;
      background: var(--card);
      border: 1px solid var(--border);
      box-shadow: var(--shadow-sm), inset 0 1px 0 rgba(255, 255, 255, 0.45);
      backdrop-filter: blur(12px);
      -webkit-backdrop-filter: blur(12px);
      transition: background-color 450ms ease, border-color 260ms ease, transform 240ms cubic-bezier(0.22, 1, 0.36, 1), box-shadow 260ms ease;
    }
    html.dark .surface-card, html.dark .glow-card {
      box-shadow: var(--shadow-sm), inset 0 1px 0 rgba(255, 255, 255, 0.08);
    }

    .glow-card {
      overflow: hidden;
    }
    .glow-card::before {
      content: "";
      position: absolute;
      inset: 0;
      pointer-events: none;
      opacity: 0;
      transition: opacity 280ms ease;
      background: radial-gradient(360px circle at var(--mx, 50%) var(--my, 50%), var(--spot-color), transparent 62%);
    }
    .glow-card:hover::before {
      opacity: 1;
    }
    .glow-card:hover {
      border-color: var(--spot-border);
      box-shadow: var(--shadow-md);
      transform: translateY(-2px);
    }

    /* Cinematic Day-to-Night Hero Sanctuary */
    .hero-sanctuary {
      position: relative;
      overflow: hidden;
      background: var(--hero-bg);
      border: 1px solid var(--border);
      box-shadow: var(--shadow-md);
      transition: background 600ms ease, border-color 500ms ease;
    }
    .hero-sky {
      position: absolute;
      inset: 0;
      pointer-events: none;
      background: var(--hero-sun);
      transition: background 600ms ease;
    }
    .hero-stars {
      position: absolute;
      inset: 0;
      pointer-events: none;
      opacity: var(--hero-stars);
      transition: opacity 650ms ease;
      background-image:
        radial-gradient(1.5px 1.5px at 14% 22%, #F6E3B4, transparent),
        radial-gradient(1px 1px at 26% 68%, #FFFFFF, transparent),
        radial-gradient(1.8px 1.8px at 42% 18%, #A7F3D0, transparent),
        radial-gradient(1px 1px at 58% 42%, #F6E3B4, transparent),
        radial-gradient(1.5px 1.5px at 72% 14%, #FFFFFF, transparent),
        radial-gradient(1px 1px at 79% 62%, #E4BD68, transparent),
        radial-gradient(1.6px 1.6px at 90% 34%, #FFFFFF, transparent),
        radial-gradient(1px 1px at 34% 48%, #E4BD68, transparent),
        radial-gradient(1.2px 1.2px at 66% 78%, #A7F3D0, transparent);
    }
    .hero-lattice {
      position: absolute;
      inset: 0;
      pointer-events: none;
      opacity: var(--lattice-opacity);
      transition: opacity 600ms ease;
      background-image: url("data:image/svg+xml,%3Csvg width='72' height='72' viewBox='0 0 72 72' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='none' stroke='%23B8892D' stroke-width='0.9'%3E%3Cpolygon points='36,4 58,14 68,36 58,58 36,68 14,58 4,36 14,14'/%3E%3Crect x='17' y='17' width='38' height='38' transform='rotate(45 36 36)'/%3E%3Ccircle cx='36' cy='36' r='6'/%3E%3C/g%3E%3C/svg%3E");
      background-size: 72px 72px;
      mask-image: linear-gradient(to left, rgba(0,0,0,0.85), transparent 72%);
      -webkit-mask-image: linear-gradient(to left, rgba(0,0,0,0.85), transparent 72%);
    }

    /* Celestial Day/Night Toggle */
    .theme-toggle {
      position: relative;
      display: inline-flex;
      align-items: center;
      width: 62px;
      height: 32px;
      padding: 3px;
      border-radius: 9999px;
      border: 1px solid var(--border);
      background: linear-gradient(135deg, #F6E9C8, #D9EAE3);
      cursor: pointer;
      transition: background 450ms ease, border-color 450ms ease;
    }
    html.dark .theme-toggle {
      background: linear-gradient(135deg, #0C231E, #163029);
    }
    .theme-knob {
      width: 24px;
      height: 24px;
      border-radius: 9999px;
      display: flex;
      align-items: center;
      justify-content: center;
      background: #FFFFFF;
      color: #B8892D;
      box-shadow: 0 2px 6px rgba(0,0,0,0.22);
      transform: translateX(0);
      transition: transform 380ms cubic-bezier(0.34, 1.56, 0.64, 1), background-color 350ms ease, color 350ms ease;
    }
    html.dark .theme-knob {
      transform: translateX(30px);
      background: #0F2E26;
      color: #E4BD68;
    }

    /* Scroll reveal & tab transitions */
    .reveal {
      opacity: 0;
      transform: translateY(14px);
      transition: opacity 480ms cubic-bezier(0.22, 1, 0.36, 1), transform 480ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    .reveal.is-visible {
      opacity: 1;
      transform: translateY(0);
    }

    @keyframes fadeSlide {
      from { opacity: 0; transform: translateY(8px); }
      to { opacity: 1; transform: translateY(0); }
    }
    .panel-enter { animation: fadeSlide 260ms cubic-bezier(0.22, 1, 0.36, 1); }

    @keyframes spin { to { transform: rotate(360deg); } }
    .spin { animation: spin 750ms linear infinite; }

    @keyframes pulseDot {
      0%, 100% { opacity: 1; transform: scale(1); }
      50% { opacity: 0.45; transform: scale(0.82); }
    }
    .pulse-dot { animation: pulseDot 2.1s ease-in-out infinite; }

    .row-hover { transition: background-color 140ms ease; }
    .row-hover:hover { background-color: var(--card-hover); }

    .gold-badge {
      background: var(--accent-soft);
      color: var(--accent);
      border: 1px solid color-mix(in srgb, var(--accent) 34%, transparent);
    }
    .emerald-badge {
      background: color-mix(in srgb, var(--primary) 13%, transparent);
      color: var(--primary);
      border: 1px solid color-mix(in srgb, var(--primary) 30%, transparent);
    }

    /* Editorial Mini-Sanctuary Banner (used across all 9 inner views) */
    .editorial-banner {
      position: relative;
      overflow: hidden;
      background: var(--hero-bg);
      border: 1px solid var(--border);
      box-shadow: var(--shadow-md);
      transition: background 600ms ease, border-color 450ms ease;
    }
    .gold-hairline {
      height: 1px;
      background: linear-gradient(90deg, var(--accent), color-mix(in srgb, var(--accent) 18%, transparent), transparent);
    }

    /* Illuminated Exam Timeline & Boarding-Pass Tickets */
    .timeline-rail {
      position: relative;
    }
    .timeline-rail::before {
      content: "";
      position: absolute;
      left: 19px;
      top: 18px;
      bottom: 18px;
      width: 2px;
      background: linear-gradient(180deg, var(--accent), var(--primary), color-mix(in srgb, var(--primary) 18%, transparent));
      border-radius: 9999px;
    }
    .ticket-perf {
      border-left: 1.5px dashed var(--border);
      position: relative;
    }
    @media (max-width: 639px) {
      .ticket-perf {
        border-left: none;
        border-top: 1.5px dashed var(--border);
      }
    }
    .ticket-notch-top, .ticket-notch-bot {
      position: absolute;
      left: -8px;
      width: 14px;
      height: 14px;
      border-radius: 9999px;
      background: var(--background);
      border: 1px solid var(--border);
    }
    .ticket-notch-top { top: -8px; }
    .ticket-notch-bot { bottom: -8px; }
    @media (max-width: 639px) {
      .ticket-notch-top, .ticket-notch-bot { display: none; }
    }

    /* Dark-glass terminal log viewer */
    .terminal-glass {
      background: linear-gradient(180deg, #091310 0%, #050B09 100%);
      border: 1px solid rgba(228, 189, 104, 0.22);
      color: #D1FAE5;
      box-shadow: inset 0 1px 0 rgba(255,255,255,0.05);
    }

    .ring-progress {
      transition: stroke-dashoffset 700ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    .line-clamp-2 {
      display: -webkit-box;
      -webkit-line-clamp: 2;
      -webkit-box-orient: vertical;
      overflow: hidden;
    }

    /* Cinematic Atmosphere & Motion Upgrade */
    #scrollProgress {
      position: fixed;
      top: 0;
      left: 0;
      right: 0;
      height: 2px;
      z-index: 60;
      pointer-events: none;
      transform-origin: left center;
      transform: scaleX(0);
      background: linear-gradient(90deg, var(--primary), var(--accent), #F6E3B4);
      box-shadow: 0 0 10px color-mix(in srgb, var(--accent) 55%, transparent);
    }

    #sanctuaryCanvas {
      position: fixed;
      inset: 0;
      width: 100%;
      height: 100%;
      pointer-events: none;
      z-index: 0;
      opacity: 0.9;
    }

    .film-grain {
      position: fixed;
      inset: 0;
      pointer-events: none;
      z-index: 55;
      opacity: 0.025;
      background-image: url("data:image/svg+xml,%3Csvg viewBox='0 0 200 200' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.82' numOctaves='3' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)'/%3E%3C/svg%3E");
      background-size: 180px 180px;
    }
    html.dark .film-grain {
      opacity: 0.038;
    }

    /* One-time session Opening Curtain */
    #openingCurtain {
      position: fixed;
      inset: 0;
      z-index: 80;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      gap: 14px;
      background: var(--hero-bg);
      transition: opacity 420ms cubic-bezier(0.22, 1, 0.36, 1), visibility 420ms ease;
    }
    #openingCurtain.is-hidden {
      opacity: 0;
      visibility: hidden;
      pointer-events: none;
    }
    @keyframes curtainSweep {
      0% { transform: scaleX(0); opacity: 0.4; }
      65% { transform: scaleX(1); opacity: 1; }
      100% { transform: scaleX(1); opacity: 0.7; }
    }
    .curtain-bar {
      width: 160px;
      height: 2px;
      border-radius: 9999px;
      transform-origin: left center;
      background: linear-gradient(90deg, var(--primary), var(--accent), #F6E3B4);
      animation: curtainSweep 520ms cubic-bezier(0.22, 1, 0.36, 1) forwards;
    }

    /* 3D Glass Tilt & Specular Refraction */
    .tilt-card {
      transform-style: preserve-3d;
      will-change: transform;
    }
    .tilt-card::after {
      content: "";
      position: absolute;
      inset: 0;
      pointer-events: none;
      border-radius: inherit;
      opacity: 0;
      transition: opacity 280ms ease;
      background: linear-gradient(125deg, rgba(255, 255, 255, 0) 28%, rgba(255, 255, 255, 0.16) 46%, rgba(228, 189, 104, 0.10) 54%, rgba(255, 255, 255, 0) 72%);
      background-size: 220% 220%;
      background-position: var(--gx, 50%) var(--gy, 50%);
    }
    html.dark .tilt-card::after {
      background: linear-gradient(125deg, rgba(255, 255, 255, 0) 28%, rgba(228, 189, 104, 0.12) 48%, rgba(16, 185, 129, 0.10) 56%, rgba(255, 255, 255, 0) 74%);
      background-size: 220% 220%;
      background-position: var(--gx, 50%) var(--gy, 50%);
    }
    .tilt-card:hover::after {
      opacity: 1;
    }

    .magnetic-btn {
      will-change: transform;
      transition: transform 200ms cubic-bezier(0.22, 1, 0.36, 1), background-color 200ms ease, box-shadow 200ms ease, opacity 200ms ease;
    }

    @keyframes titleReveal {
      from { opacity: 0; transform: translateY(12px); filter: blur(4px); }
      to { opacity: 1; transform: translateY(0); filter: blur(0); }
    }
    .title-reveal {
      animation: titleReveal 540ms cubic-bezier(0.22, 1, 0.36, 1) both;
    }

    /* Content visibility for smooth scrolling across large vaults */
    .cv-auto {
      content-visibility: auto;
      contain-intrinsic-size: 260px;
    }

    /* Live Academic Pulse Marquee */
    .marquee-wrap {
      overflow: hidden;
      mask-image: linear-gradient(90deg, transparent, #000 6%, #000 94%, transparent);
      -webkit-mask-image: linear-gradient(90deg, transparent, #000 6%, #000 94%, transparent);
    }
    .marquee-track {
      display: flex;
      gap: 0.75rem;
      width: max-content;
      animation: marqueeScroll 36s linear infinite;
    }
    .marquee-wrap:hover .marquee-track {
      animation-play-state: paused;
    }
    @keyframes marqueeScroll {
      from { transform: translateX(0); }
      to { transform: translateX(-50%); }
    }

    /* Back-to-top floating pill */
    #backToTopBtn {
      position: fixed;
      right: 20px;
      bottom: 20px;
      z-index: 40;
      opacity: 0;
      transform: translateY(12px);
      pointer-events: none;
      transition: opacity 260ms ease, transform 260ms cubic-bezier(0.22, 1, 0.36, 1);
    }
    #backToTopBtn.is-shown {
      opacity: 1;
      transform: translateY(0);
      pointer-events: auto;
    }

    .audio-btn {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      height: 32px;
      padding: 0 10px;
      border-radius: 9999px;
      border: 1px solid var(--border);
      background: var(--card-solid);
      color: var(--muted-foreground);
      font-size: 11px;
      font-family: "JetBrains Mono", monospace;
      cursor: pointer;
      transition: color 200ms ease, border-color 200ms ease, background-color 200ms ease;
    }
    .audio-btn:hover { color: var(--foreground); border-color: var(--accent); }
    .audio-btn.is-playing {
      color: var(--primary);
      border-color: color-mix(in srgb, var(--primary) 50%, transparent);
      background: color-mix(in srgb, var(--primary) 12%, transparent);
    }
    .audio-bars {
      display: inline-flex;
      align-items: flex-end;
      gap: 1.5px;
      height: 10px;
    }
    .audio-bars span {
      width: 2px;
      height: 4px;
      border-radius: 2px;
      background: currentColor;
      transition: height 200ms ease;
    }
    .audio-btn.is-playing .audio-bars span:nth-child(1) { animation: eqBar 0.9s ease-in-out infinite; }
    .audio-btn.is-playing .audio-bars span:nth-child(2) { animation: eqBar 0.7s ease-in-out 0.15s infinite; }
    .audio-btn.is-playing .audio-bars span:nth-child(3) { animation: eqBar 1.05s ease-in-out 0.3s infinite; }
    @keyframes eqBar {
      0%, 100% { height: 3px; }
      50% { height: 10px; }
    }

    /* Dual-theme high-contrast primary button */
    .btn-primary-solid {
      background: linear-gradient(135deg, var(--primary), color-mix(in srgb, var(--primary) 82%, #000));
      color: var(--primary-foreground) !important;
      border: 1px solid color-mix(in srgb, var(--primary) 70%, transparent);
    }
    html.dark .btn-primary-solid {
      background: linear-gradient(135deg, #10B981, #059669);
      color: #03150E !important;
    }
    html:not(.dark) .btn-primary-solid {
      background: linear-gradient(135deg, #0F4C3A, #15664E);
      color: #FAF7F2 !important;
    }

    /* Ambient Aurora Light Mesh (fixed behind workspace) */
    .aurora-bg {
      position: fixed;
      inset: 0;
      z-index: 0;
      overflow: hidden;
      pointer-events: none;
    }
    .aurora-orb {
      position: absolute;
      border-radius: 9999px;
      filter: blur(110px);
      opacity: 0.42;
      will-change: transform;
      animation: auroraDrift 22s ease-in-out infinite alternate;
    }
    .aurora-orb-1 {
      width: 560px; height: 560px; top: -180px; left: -100px;
      background: radial-gradient(circle, rgba(15, 76, 58, 0.34), transparent 70%);
    }
    .aurora-orb-2 {
      width: 520px; height: 520px; top: 10%; right: -160px;
      background: radial-gradient(circle, rgba(184, 137, 45, 0.28), transparent 70%);
      animation-delay: -7s; animation-duration: 28s;
    }
    .aurora-orb-3 {
      width: 480px; height: 480px; bottom: -180px; left: 32%;
      background: radial-gradient(circle, rgba(13, 148, 136, 0.20), transparent 70%);
      animation-delay: -13s; animation-duration: 25s;
    }
    html.dark .aurora-orb { opacity: 0.55; filter: blur(120px); }
    html.dark .aurora-orb-1 { background: radial-gradient(circle, rgba(16, 185, 129, 0.28), transparent 70%); }
    html.dark .aurora-orb-2 { background: radial-gradient(circle, rgba(228, 189, 104, 0.22), transparent 70%); }
    html.dark .aurora-orb-3 { background: radial-gradient(circle, rgba(56, 189, 248, 0.16), transparent 70%); }
    @keyframes auroraDrift {
      0% { transform: translate3d(0, 0, 0) scale(1); }
      100% { transform: translate3d(42px, 32px, 0) scale(1.1); }
    }

    /* Gilded Italic Display Accent */
    .text-gilded {
      background: linear-gradient(110deg, #0F4C3A 0%, #B8892D 58%, #0F766E 100%);
      -webkit-background-clip: text;
      background-clip: text;
      color: transparent;
    }
    html.dark .text-gilded {
      background: linear-gradient(110deg, #34D399 0%, #F6E3B4 52%, #E4BD68 100%);
      -webkit-background-clip: text;
      background-clip: text;
      color: transparent;
    }

    /* Left Glass Sidebar Rail */
    .sidebar-rail {
      background: color-mix(in srgb, var(--background) 84%, transparent);
      backdrop-filter: blur(22px);
      -webkit-backdrop-filter: blur(22px);
      border-right: 1px solid var(--border);
      transition: transform 280ms cubic-bezier(0.22, 1, 0.36, 1), background-color 180ms ease;
    }
    html.dark .sidebar-rail {
      background: rgba(5, 11, 10, 0.86);
    }
    .nav-item-active {
      background: linear-gradient(90deg, color-mix(in srgb, var(--primary) 22%, transparent), color-mix(in srgb, var(--accent) 10%, transparent));
      border-color: color-mix(in srgb, var(--primary) 48%, transparent);
      color: var(--foreground);
      box-shadow: inset 3px 0 0 var(--accent), 0 6px 20px -10px color-mix(in srgb, var(--primary) 45%, transparent);
    }

    /* Motion paused state (explicit user toggle instead of forced blanking) */
    html.motion-off #sanctuaryCanvas,
    html.motion-off .film-grain,
    html.motion-off .aurora-orb { animation: none !important; }
    html.motion-off #sanctuaryCanvas { display: none !important; }
    html.motion-off .marquee-track { animation: none !important; }
    html.motion-off .tilt-card, html.motion-off .magnetic-btn { transform: none !important; }
    html.motion-off .pulse-dot { animation: none !important; }

    /* Single-row smooth marquee guarantee */
    .marquee-track {
      display: flex;
      flex-wrap: nowrap;
      align-items: center;
      gap: 0.75rem;
      width: max-content;
      white-space: nowrap;
      animation: marqueeScroll 34s linear infinite;
    }
    .marquee-dup {
      display: flex;
      flex-wrap: nowrap;
      align-items: center;
      gap: 0.75rem;
      flex-shrink: 0;
    }
    /* Cute rounded-squircle subject icon medallions */
    .course-avatar {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border-radius: 13px;
      flex-shrink: 0;
      box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.35), 0 4px 12px -6px rgba(0, 0, 0, 0.35);
      transition: transform 220ms cubic-bezier(0.34, 1.56, 0.64, 1);
    }
    .glow-card:hover .course-avatar {
      transform: scale(1.08) rotate(-3deg);
    }


    /* Sanctuary Isle v2 — Monster-Legends-Style Holographic Collectible Cards */
    .ml-card {
      position: relative;
      border-radius: 18px;
      overflow: hidden;
      background: linear-gradient(160deg, rgba(16, 29, 25, 0.96), rgba(8, 16, 14, 0.98));
      border: 2px solid var(--border);
      transition: transform 240ms cubic-bezier(0.22, 1, 0.36, 1), box-shadow 240ms ease;
    }
    html:not(.dark) .ml-card {
      background: linear-gradient(160deg, #FFFFFF, #F5EFE3);
    }
    .ml-card:hover {
      transform: translateY(-4px) scale(1.015);
    }
    .ml-card.rarity-common    { border-color: rgba(52, 211, 153, 0.55); box-shadow: 0 8px 24px -12px rgba(16, 185, 129, 0.45); }
    .ml-card.rarity-rare      { border-color: rgba(56, 189, 248, 0.72); box-shadow: 0 10px 28px -12px rgba(14, 165, 233, 0.55); }
    .ml-card.rarity-epic      { border-color: rgba(192, 132, 252, 0.80); box-shadow: 0 12px 32px -12px rgba(168, 85, 247, 0.62); }
    .ml-card.rarity-legendary {
      border-color: rgba(251, 191, 36, 0.95);
      box-shadow: 0 0 0 1px rgba(253, 224, 71, 0.35), 0 14px 36px -10px rgba(245, 158, 11, 0.65);
    }
    .ml-holo {
      position: relative;
      overflow: hidden;
    }
    .ml-holo::after {
      content: "";
      position: absolute;
      inset: 0;
      pointer-events: none;
      opacity: 0;
      background: linear-gradient(125deg, transparent 22%, rgba(255,255,255,0.28) 42%, rgba(251,191,36,0.24) 50%, rgba(56,189,248,0.22) 58%, transparent 78%);
      background-size: 220% 220%;
      background-position: 100% 100%;
      transition: opacity 260ms ease, background-position 580ms ease;
    }
    .ml-card:hover .ml-holo::after {
      opacity: 1;
      background-position: 0% 0%;
    }
    .ml-card.rarity-legendary .ml-holo::after {
      opacity: 0.48;
      animation: holoSweep 4.5s ease-in-out infinite;
    }
    @keyframes holoSweep {
      0%, 100% { background-position: 100% 100%; }
      50% { background-position: 0% 0%; }
    }
    .ml-art-locked {
      filter: brightness(0.18) saturate(0.25) blur(2px);
    }
    @keyframes cardRevealPop {
      0% { transform: scale(0.55) rotateY(70deg); opacity: 0; }
      65% { transform: scale(1.05) rotateY(-6deg); opacity: 1; }
      100% { transform: scale(1) rotateY(0); opacity: 1; }
    }
    .card-reveal-pop {
      animation: cardRevealPop 620ms cubic-bezier(0.22, 1, 0.36, 1) both;
    }
    .rarity-pill-common    { background: rgba(16,185,129,0.18); color: #34D399; border: 1px solid rgba(52,211,153,0.45); }
    .rarity-pill-rare      { background: rgba(14,165,233,0.18); color: #38BDF8; border: 1px solid rgba(56,189,248,0.50); }
    .rarity-pill-epic      { background: rgba(168,85,247,0.20); color: #C084FC; border: 1px solid rgba(192,132,252,0.55); }
    .rarity-pill-legendary { background: linear-gradient(135deg, rgba(251,191,36,0.28), rgba(245,158,11,0.18)); color: #FBBF24; border: 1px solid rgba(251,191,36,0.75); }
    html:not(.dark) .rarity-pill-common { color: #047857; }
    html:not(.dark) .rarity-pill-rare   { color: #0369A1; }
    html:not(.dark) .rarity-pill-epic   { color: #7E22CE; }
    html:not(.dark) .rarity-pill-legendary { color: #B45309; }



    /* Sanctuary Isle v4 — Website Perks, Life Stages, Spirit Memorial & Unified Archipelago */
    @keyframes auroraBorderShift {
      0%, 100% { border-color: rgba(52, 211, 153, 0.34); }
      50% { border-color: rgba(192, 132, 252, 0.42); }
    }
    html.perk-t1 .brand-glow-crest,
    html.perk-t1 nav button[aria-current="page"],
    html.perk-t1 aside button.active-nav {
      box-shadow: 0 0 0 1px rgba(52,211,153,0.45), 0 0 22px -6px rgba(52,211,153,0.55) !important;
    }
    html.perk-t3 .surface-card {
      animation: auroraBorderShift 9s ease-in-out infinite;
    }
    html.perk-t4 main .surface-card:first-child {
      border-color: rgba(251, 191, 36, 0.48) !important;
      box-shadow: 0 0 0 1px rgba(251,191,36,0.18), 0 18px 46px -22px rgba(251,191,36,0.40) !important;
    }
    #sanctuaryMiniHud {
      position: fixed;
      right: 18px;
      bottom: 18px;
      z-index: 60;
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 9px 14px;
      border-radius: 16px;
      background: rgba(8, 20, 16, 0.90);
      border: 1px solid rgba(251, 191, 36, 0.48);
      box-shadow: 0 14px 34px -10px rgba(0, 0, 0, 0.60), 0 0 24px -10px rgba(251, 191, 36, 0.45);
      backdrop-filter: blur(12px);
      color: #eef7f3;
      cursor: pointer;
      transition: transform 160ms ease, border-color 160ms ease;
    }
    html:not(.dark) #sanctuaryMiniHud {
      background: rgba(255, 252, 245, 0.94);
      color: #16221c;
    }
    #sanctuaryMiniHud:hover { transform: translateY(-2px); border-color: rgba(52, 211, 153, 0.85); }
    #sanctuaryRadarBanner {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 10px 15px;
      margin-bottom: 14px;
      border-radius: 16px;
      background: linear-gradient(90deg, rgba(14, 165, 233, 0.14), rgba(16, 185, 129, 0.10));
      border: 1px solid rgba(56, 189, 248, 0.38);
      font-size: 12px;
    }
    .perk-card {
      border-radius: 16px;
      border: 1px solid var(--border);
      background: rgba(8, 18, 15, 0.55);
      padding: 12px 14px;
      transition: border-color 160ms ease;
    }
    html:not(.dark) .perk-card { background: rgba(255,255,255,0.82); }
    .perk-card.perk-on {
      border-color: rgba(52, 211, 153, 0.55);
      box-shadow: 0 8px 22px -14px rgba(16, 185, 129, 0.55);
    }
    .stage-pill {
      display: inline-flex;
      align-items: center;
      gap: 3px;
      padding: 1px 7px;
      border-radius: 999px;
      font-size: 9.5px;
      font-weight: 700;
      letter-spacing: 0.04em;
    }
    .stage-baby   { background: rgba(244,114,182,0.18); color: #f9a8d4; border: 1px solid rgba(244,114,182,0.40); }
    .stage-mid    { background: rgba(56,189,248,0.18);  color: #7dd3fc; border: 1px solid rgba(56,189,248,0.40); }
    .stage-adult  { background: rgba(52,211,153,0.18);  color: #6ee7b7; border: 1px solid rgba(52,211,153,0.40); }
    .stage-elder  { background: rgba(251,191,36,0.18);  color: #fde68a; border: 1px solid rgba(251,191,36,0.42); }
    .stage-spirit { background: rgba(192,132,252,0.22); color: #e9d5ff; border: 1px solid rgba(192,132,252,0.50); }

    /* Keep reduced-motion graceful without killing visual design */
    @media (prefers-reduced-motion: reduce) {
      #openingCurtain { display: none !important; }
    }
  </style>
  <script>
    (function () {
      const saved = localStorage.getItem("iium-tracker-theme");
      const prefersDark = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
      if (saved === "dark" || (!saved && prefersDark)) {
        document.documentElement.classList.add("dark");
      }
    })();
  </script>
</head>
<body class="antialiased">
  <!-- Ambient Aurora Mesh, Scroll-Progress Gold Hairline, Particle Canvas & Film Grain -->
  <div class="aurora-bg" aria-hidden="true">
    <div class="aurora-orb aurora-orb-1"></div>
    <div class="aurora-orb aurora-orb-2"></div>
    <div class="aurora-orb aurora-orb-3"></div>
  </div>
  <div id="scrollProgress" aria-hidden="true"></div>
  <canvas id="sanctuaryCanvas" aria-hidden="true"></canvas>
  <div class="film-grain" aria-hidden="true"></div>

  <!-- One-time Session Opening Curtain -->
  <div id="openingCurtain" aria-hidden="true">
    <div class="w-12 h-12 rounded-2xl flex items-center justify-center shadow-lg border border-[var(--accent)]/45"
         style="background: linear-gradient(135deg, var(--primary), #0A3528);">
      <svg class="w-6 h-6 text-[#E4BD68]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
        <polygon points="12 2 19 5 22 12 19 19 12 22 5 19 2 12 5 5 12 2"/>
        <path d="M12 7l5 2.5L12 12 7 9.5 12 7z"/>
        <path d="M8.5 11.2v3.3c0 .9 1.6 1.8 3.5 1.8s3.5-.9 3.5-1.8v-3.3"/>
      </svg>
    </div>
    <div class="font-display text-2xl font-semibold tracking-tight">IIUM Sanctuary</div>
    <div class="curtain-bar"></div>
  </div>

  <!-- Mobile Sidebar Backdrop -->
  <div id="sidebarBackdrop" class="hidden fixed inset-0 z-30 bg-black/55 backdrop-blur-xs lg:hidden"></div>

  <!-- Observatory Shell: Fixed Glass Left Sidebar + Workspace Column -->
  <div class="relative z-10 min-h-screen flex">
    <!-- Left Glass Sidebar Rail -->
    <aside id="sidebarNav" class="sidebar-rail fixed lg:sticky top-0 left-0 z-40 h-screen w-[252px] shrink-0 flex flex-col justify-between -translate-x-full lg:translate-x-0">
      <!-- Brand Header -->
      <div class="p-4 border-b border-[var(--border)] flex items-center justify-between gap-2">
        <div class="flex items-center gap-3 min-w-0">
          <div class="w-10 h-10 rounded-xl flex items-center justify-center shrink-0 shadow-md border border-[var(--accent)]/45"
               style="background: linear-gradient(135deg, var(--primary), #0A3528);">
            <svg class="w-5 h-5 text-[#E4BD68]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
              <polygon points="12 2 19 5 22 12 19 19 12 22 5 19 2 12 5 5 12 2"/>
              <path d="M12 7l5 2.5L12 12 7 9.5 12 7z"/>
              <path d="M8.5 11.2v3.3c0 .9 1.6 1.8 3.5 1.8s3.5-.9 3.5-1.8v-3.3"/>
            </svg>
          </div>
          <div class="min-w-0">
            <h1 class="font-display text-base font-semibold leading-none tracking-tight">IIUM Sanctuary</h1>
            <div class="text-[10px] font-mono text-[var(--accent)] tracking-[0.14em] uppercase mt-1">Observatory v5</div>
          </div>
        </div>
        <button id="closeSidebarBtn" type="button" class="lg:hidden p-1.5 rounded-lg hover:bg-[var(--secondary)] text-[var(--muted-foreground)] cursor-pointer" aria-label="Close navigation">&times;</button>
      </div>

      <!-- Categorized Navigation -->
      <nav id="tabBar" class="flex-1 overflow-y-auto px-3 py-4 space-y-5" aria-label="Dashboard sections"></nav>

      <!-- Sidebar Controls Footer -->
      <div class="p-3.5 border-t border-[var(--border)] space-y-2.5 bg-[var(--card)]/35">
        <div class="flex items-center justify-between gap-2">
          <span id="modeBadge" class="inline-flex items-center gap-1.5 px-2.5 py-0.5 text-[10px] font-mono font-medium rounded-full border"></span>
          <button id="motionToggleBtn" type="button" class="px-2.5 py-1 text-[10px] font-mono rounded-full border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--accent)] cursor-pointer transition" title="Toggle 3D & ambient motion">Motion: ON</button>
        </div>
        <div class="flex items-center justify-between gap-2">
          <!-- Ambient Study Audio Toggle -->
          <button id="audioToggleBtn" type="button" class="audio-btn flex-1 justify-center" title="Toggle gentle ambient study audio" aria-pressed="false">
            <span class="audio-bars"><span></span><span></span><span></span></span>
            <span id="audioLabel">Focus Audio</span>
          </button>
          <!-- Celestial Day / Night Toggle -->
          <button id="themeBtn" type="button" class="theme-toggle shrink-0" title="Toggle Day / Night Sanctuary" aria-label="Toggle Day or Night theme">
            <span class="theme-knob">
              <svg id="themeIconSun" class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                <circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>
              </svg>
              <svg id="themeIconMoon" class="w-3.5 h-3.5 hidden" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>
              </svg>
            </span>
          </button>
        </div>
      </div>
    </aside>

    <!-- Main Workspace Column -->
    <div class="flex-1 min-w-0 flex flex-col">
      <!-- Sleek 60px Top Command Bar -->
      <header class="glass-bar sticky top-0 z-20 h-[62px] border-b border-[var(--border)] px-4 sm:px-6 flex items-center justify-between gap-3">
        <div class="flex items-center gap-3 min-w-0">
          <button id="mobileMenuBtn" type="button" class="lg:hidden p-2 rounded-xl border border-[var(--border)] bg-[var(--card-solid)] cursor-pointer" aria-label="Open navigation">
            <svg class="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 12h18M3 6h18M3 18h18"/></svg>
          </button>
          <div class="min-w-0">
            <div class="flex items-center gap-2">
              <span id="topbarTitle" class="font-display text-base font-semibold truncate">Overview</span>
              <span id="semBadge" class="gold-badge px-2 py-0.5 text-[10px] font-mono font-medium rounded-full shrink-0 hidden sm:inline-flex"></span>
            </div>
            <p id="subtitle" class="text-[10px] text-[var(--muted-foreground)] font-mono truncate hidden md:block"></p>
          </div>
        </div>

        <div class="flex items-center gap-2.5">
          <!-- Wide Quick Filter / Command Palette Trigger -->
          <div class="relative flex items-center">
            <svg class="w-3.5 h-3.5 text-[var(--muted-foreground)] absolute left-3 pointer-events-none" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
              <circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>
            </svg>
            <input id="globalSearch" type="search" placeholder="Search tab or jump..."
                   class="w-36 sm:w-64 md:w-72 pl-9 pr-14 py-1.5 text-xs rounded-xl bg-[var(--card-solid)] border border-[var(--border)] text-[var(--foreground)] placeholder:text-[var(--placeholder)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35 transition" />
            <button id="openCmdBtn" type="button" title="Open Command Palette (Ctrl+K)"
                    class="absolute right-1.5 px-1.5 py-0.5 text-[10px] font-mono rounded-md bg-[var(--secondary)] text-[var(--muted-foreground)] border border-[var(--border)] hover:text-[var(--foreground)] cursor-pointer transition">Ctrl K</button>
          </div>

          <!-- 1-Click Sync Now Button -->
          <button id="syncNowBtn" type="button"
                  class="magnetic-btn px-3 py-1.5 text-xs font-medium rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--accent)] transition cursor-pointer flex items-center gap-1.5 shrink-0" title="Sync connected IIUM portals now">
            <svg id="syncIcon" class="w-3.5 h-3.5 text-[var(--accent)]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
              <path d="M12 2v4M12 18v4M4.93 4.93l2.83 2.83M16.24 16.24l2.83 2.83M2 12h4M18 12h4M4.93 19.07l2.83-2.83M16.24 7.76l2.83-2.83"/>
            </svg>
            <span id="syncLabel" class="hidden sm:inline">Sync</span>
          </button>

          <!-- Magnetic Refresh Button -->
          <button id="refreshBtn" type="button"
                  class="magnetic-btn btn-primary-solid px-3.5 py-1.5 text-xs font-semibold rounded-xl transition cursor-pointer flex items-center gap-1.5 shadow-sm shrink-0">
            <svg id="refreshIcon" class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
              <path d="M21 12a9 9 0 1 1-2.64-6.36"/><polyline points="21 3 21 9 15 9"/>
            </svg>
            <span id="refreshLabel" class="hidden sm:inline">Refresh</span>
          </button>
        </div>
      </header>

      <main class="flex-1 w-full max-w-[1440px] mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-6">
        <div id="demoBanner" class="hidden text-xs px-4 py-3 rounded-2xl surface-card flex flex-wrap items-center justify-between gap-2" style="border-left:4px solid var(--accent);"></div>
        <div id="statusBar" class="hidden text-xs px-4 py-2.5 rounded-xl surface-card flex items-center justify-between gap-2"></div>
        <section id="panel" class="space-y-6 panel-enter"></section>
      </main>

      <footer class="w-full max-w-[1440px] mx-auto px-4 sm:px-6 lg:px-8 py-6 mt-4 border-t border-[var(--border)] flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-[11px] text-[var(--muted-foreground)]">
        <span>IIUM Academic Sanctuary &middot; Strictly read-only local hub (<code class="font-mono text-[var(--code-foreground)]">secrets/</code> &amp; <code class="font-mono text-[var(--code-foreground)]">chrome_profile/</code> excluded)</span>
        <span id="footerTime" class="font-mono"></span>
      </footer>
    </div>
  </div>

  <!-- Floating Back-to-Top Pill -->
  <button id="backToTopBtn" type="button" title="Back to top"
          class="magnetic-btn px-3 py-2 rounded-full surface-card text-xs font-mono font-medium flex items-center gap-1.5 cursor-pointer hover:border-[var(--accent)] shadow-lg">
    <svg class="w-3.5 h-3.5 text-[var(--primary)]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m18 15-6-6-6 6"/></svg>
    Top
  </button>

  <!-- Universal Ctrl+K Command Palette Modal -->
  <div id="commandPalette" class="hidden fixed inset-0 z-50 bg-black/55 backdrop-blur-sm flex items-start justify-center pt-[10vh] px-4">
    <div class="surface-card rounded-2xl w-full max-w-2xl overflow-hidden shadow-2xl border border-[var(--border)]">
      <div class="px-4 py-3 border-b border-[var(--border)] flex items-center gap-3">
        <svg class="w-4 h-4 text-[var(--accent)] shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>
        </svg>
        <input id="cmdInput" type="text" placeholder="Jump to tab, course, exam, PDF, link, or action..."
               class="flex-1 bg-transparent text-sm text-[var(--foreground)] placeholder:text-[var(--placeholder)] focus:outline-none" />
        <button id="cmdCloseBtn" type="button" class="px-2 py-0.5 text-[10px] font-mono rounded-md bg-[var(--secondary)] text-[var(--muted-foreground)] border border-[var(--border)] cursor-pointer">ESC</button>
      </div>
      <div id="cmdResults" class="max-h-[56vh] overflow-y-auto p-2 space-y-1"></div>
    </div>
  </div>

  <!-- Embedded Inline PDF Viewer Modal -->
  <div id="pdfModal" class="hidden fixed inset-0 z-50 bg-black/65 backdrop-blur-sm flex items-center justify-center p-4">
    <div class="surface-card rounded-2xl w-full max-w-5xl h-[89vh] flex flex-col overflow-hidden shadow-2xl">
      <div class="px-4 py-3 border-b border-[var(--border)] flex items-center justify-between gap-3">
        <div class="flex items-center gap-2 min-w-0">
          <span class="px-1.5 py-0.5 text-[10px] font-mono font-bold rounded bg-red-500/15 text-red-500 border border-red-500/30">PDF</span>
          <div id="pdfModalTitle" class="text-xs font-semibold truncate"></div>
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <a id="pdfModalExt" href="#" target="_blank" rel="noreferrer" class="px-2.5 py-1 text-xs rounded-lg border border-[var(--border)] hover:bg-[var(--secondary)] transition">New Tab &#8599;</a>
          <button id="pdfModalClose" type="button" class="px-3 py-1 text-xs font-medium rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] cursor-pointer hover:opacity-90 transition">Close</button>
        </div>
      </div>
      <iframe id="pdfModalFrame" src="" class="w-full flex-1 bg-white"></iframe>
    </div>
  </div>

  <script>
    let DATA = __DATA_JSON__;

    const esc = (s) => String(s ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");

    const fmtBytes = (b) => {
      const n = Number(b) || 0;
      if (n < 1024) return n + " B";
      if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
      return (n / (1024 * 1024)).toFixed(2) + " MB";
    };

    const fmtDateTime = (iso) => {
      if (!iso) return "—";
      try {
        const d = new Date(iso);
        if (Number.isNaN(d.getTime())) return String(iso);
        return d.toLocaleString("en-MY", {
          day: "2-digit", month: "short", year: "numeric",
          hour: "2-digit", minute: "2-digit", hour12: true
        });
      } catch {
        return String(iso);
      }
    };

    const parseDDMMYYYY = (str) => {
      const m = String(str || "").match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
      if (!m) return null;
      return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 9, 0, 0);
    };

    const daysUntil = (d) => {
      if (!d) return null;
      const now = new Date();
      const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      const target = new Date(d.getFullYear(), d.getMonth(), d.getDate());
      return Math.round((target - today) / 86400000);
    };

    const linkify = (text) => {
      const safe = esc(text);
      return safe.replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" target="_blank" rel="noreferrer" class="text-[var(--link)] underline underline-offset-2 hover:opacity-80 break-all">$1</a>');
    };

    const prettyFileName = (rawName, courseCode) => {
      let s = String(rawName || "").replace(/\.[a-z0-9]+$/i, "");
      s = s.replace(/^from_(whatsapp|telegram)_(?:[0-9a-f]{6}_)?/i, "");
      s = s.replace(/^\d{2}_/, "");
      s = s.replace(/^(Course_Materials|Continuous_Assessment|General|Assessments|Lab_Exercise_Submission)_/i, "");
      const chMatch = s.match(/^ch(\d+)(?:edited.*)?$/i);
      if (chMatch) return `Chapter ${parseInt(chMatch[1], 10)} Slides`;
      if (courseCode) {
        const reCode = new RegExp(`^${courseCode.replace(/([A-Za-z]+)(\d+)/, "$1[\\s_-]*$2")}[\\s_-]*`, "i");
        s = s.replace(reCode, "");
      }
      s = s.replace(/[_]+/g, " ").replace(/\s*-\s*/g, " — ").replace(/\s{2,}/g, " ").trim();
      s = s.replace(/\s+\(\d+\)$/, "").replace(/\s+v\d+$/i, "").trim();
      return s || String(rawName || "File");
    };

    const prettySection = (sec) => {
      const s = String(sec || "");
      if (s.toUpperCase().includes("SELF_DROPZONE")) return "WhatsApp Drop Zone";
      return s.replace(/^From whatsapp:\s*/i, "WhatsApp · ").replace(/^From telegram:\s*/i, "Telegram · ");
    };

    const ICONS = {
      overview: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="7" height="9" x="3" y="3" rx="1"/><rect width="7" height="5" x="14" y="3" rx="1"/><rect width="7" height="9" x="14" y="12" rx="1"/><rect width="7" height="5" x="3" y="16" rx="1"/></svg>`,
      exams: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></svg>`,
      grades: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><path d="m19 9-5 5-4-4-3 3"/></svg>`,
      assignments: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m9 11 3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/></svg>`,
      announcements: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 11 18-5v12L3 14v-3z"/><path d="M11.6 16.8a3 3 0 1 1-5.8-1.6"/></svg>`,
      files: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h16a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.93a2 2 0 0 1-1.66-.9l-.82-1.2A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13c0 1.1.9 2 2 2Z"/></svg>`,
      messages: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>`,
      links: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg>`,
      notebooks: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H20v20H6.5a2.5 2.5 0 0 1 0-5H20"/></svg>`,
      game: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 22 8 12 14 2 8 12 2"/><path d="m2 14 10 6 10-6"/><path d="m2 11 10 6 10-6"/></svg>`,
      sources: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2v4M12 18v4M4.93 4.93l2.83 2.83M16.24 16.24l2.83 2.83M2 12h4M18 12h4M4.93 19.07l2.83-2.83M16.24 7.76l2.83-2.83"/></svg>`
    };

    const COURSE_PALETTE_LIGHT = ["#0F4C3A", "#0F766E", "#6D28D9", "#0369A1", "#B45309", "#15803D", "#9D174D", "#4F46E5", "#A16207", "#475569"];
    const COURSE_PALETTE_DARK = ["#34D399", "#2DD4BF", "#A78BFA", "#38BDF8", "#FBBF24", "#4ADE80", "#FB7185", "#818CF8", "#FACC15", "#94A3B8"];

    const courseColor = (code) => {
      const k = String(code || "").replace(/\s+/g, "").toUpperCase();
      const dark = document.documentElement.classList.contains("dark");
      if (!k || k === "GENERAL") return dark ? "#94A3B8" : "#64748B";
      let h = 0;
      for (let i = 0; i < k.length; i++) h = (h * 31 + k.charCodeAt(i)) >>> 0;
      const pal = dark ? COURSE_PALETTE_DARK : COURSE_PALETTE_LIGHT;
      return pal[h % pal.length];
    };

    // Handcrafted cute 2-tone rounded SVG subject icons (zero external CDN)
    const SUBJECT_ICONS = {
      os: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <rect x="6.5" y="6.5" width="15" height="15" rx="4.5" fill="currentColor" fill-opacity="0.16"/>
        <path d="M10.5 3.5v3M17.5 3.5v3M10.5 21.5v3M17.5 21.5v3M3.5 10.5h3M3.5 17.5h3M21.5 10.5h3M21.5 17.5h3"/>
        <circle cx="11.5" cy="13.2" r="1.15" fill="currentColor" stroke="none"/>
        <circle cx="16.5" cy="13.2" r="1.15" fill="currentColor" stroke="none"/>
        <path d="M11.6 16.6c1.2 1.2 3.6 1.2 4.8 0"/>
      </svg>`,
      dsa: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M14 9.5l-5.5 7M14 9.5l5.5 7"/>
        <circle cx="14" cy="7" r="3.2" fill="currentColor" fill-opacity="0.22"/>
        <circle cx="7.5" cy="19.5" r="3.2" fill="currentColor" fill-opacity="0.16"/>
        <circle cx="20.5" cy="19.5" r="3.2" fill="currentColor" fill-opacity="0.16"/>
        <circle cx="14" cy="7" r="1" fill="currentColor" stroke="none"/>
      </svg>`,
      se: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M16.5 4.5c3.5 0 6.5 1 6.5 4.5 0 4.5-4.5 8.5-9.5 10.5l-4.5-4.5c2-5 6-10.5 7.5-10.5z" fill="currentColor" fill-opacity="0.18"/>
        <circle cx="16.8" cy="10.2" r="1.8" fill="currentColor" fill-opacity="0.35"/>
        <path d="M9 15l-3.5 1 1 3.5L9 19M13.5 19.5l-1 3.5-3.5-1"/>
        <path d="M6.5 22c-1.5 1.5-2.5 1.5-2.5 1.5s0-1 1.5-2.5"/>
      </svg>`,
      net: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <circle cx="13" cy="15" r="7.5" fill="currentColor" fill-opacity="0.16"/>
        <ellipse cx="13" cy="15" rx="3.5" ry="7.5"/>
        <path d="M5.8 15h14.4"/>
        <path d="M19.5 5.5a5 5 0 0 1 3.8 3.8M18.8 8.3a2.4 2.4 0 0 1 1.8 1.8"/>
        <circle cx="18.2" cy="10.8" r="1" fill="currentColor" stroke="none"/>
      </svg>`,
      db: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <ellipse cx="14" cy="7.5" rx="7.5" ry="3.3" fill="currentColor" fill-opacity="0.22"/>
        <path d="M6.5 7.5v13c0 1.8 3.4 3.3 7.5 3.3s7.5-1.5 7.5-3.3v-13"/>
        <path d="M6.5 14c0 1.8 3.4 3.3 7.5 3.3s7.5-1.5 7.5-3.3"/>
        <path d="M21 4.5l.6 1.5 1.5.6-1.5.6-.6 1.5-.6-1.5-1.5-.6 1.5-.6z" fill="currentColor" stroke="none"/>
      </svg>`,
      math: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <rect x="5" y="5" width="18" height="18" rx="5" fill="currentColor" fill-opacity="0.14"/>
        <path d="M9.5 11h4M11.5 9v4M15.5 11h3.5M15.5 17.5h3.5M15.5 15h3.5M9.5 16l3.5 3.5M13 16l-3.5 3.5"/>
      </svg>`,
      bm: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M21.5 5.5c-5.5 0-11 4.5-13 12l-2 5 5-2c7.5-2 12-7.5 12-13 0-1.2-.8-2-2-2z" fill="currentColor" fill-opacity="0.18"/>
        <path d="M8.5 19.5l9.5-9.5M6.5 23h14"/>
      </svg>`,
      islamic: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M18.8 18.8A7.5 7.5 0 0 1 11.2 6a7.8 7.8 0 1 0 9.6 10.6c-.6 1-1.3 1.7-2 2.2z" fill="currentColor" fill-opacity="0.20"/>
        <path d="M19.5 6l.9 2.1 2.1.9-2.1.9-.9 2.1-.9-2.1-2.1-.9 2.1-.9z" fill="currentColor" stroke="none"/>
      </svg>`,
      quran: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M4.5 9.5C7 8.5 11.5 8.5 14 11c2.5-2.5 7-2.5 9.5-1.5v9c-2.5-1-7-1-9.5 1.5-2.5-2.5-7-2.5-9.5-1.5v-9z" fill="currentColor" fill-opacity="0.16"/>
        <path d="M14 11v9M8 23.5l6-3.5 6 3.5"/>
        <circle cx="14" cy="5.5" r="1.2" fill="currentColor" stroke="none"/>
      </svg>`,
      usrah: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M12 4.5h4M14 4.5V7"/>
        <path d="M9.5 11c0-2.5 2-4 4.5-4s4.5 1.5 4.5 4v6.5c0 2-1.8 3.5-4.5 3.5s-4.5-1.5-4.5-3.5V11z" fill="currentColor" fill-opacity="0.18"/>
        <path d="M14 11.5c1.1 1.5 1.1 3.2 0 4.2-1.1-1-1.1-2.7 0-4.2z" fill="currentColor" stroke="none"/>
        <path d="M9.5 22.5h9"/>
      </svg>`,
      scsh: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M14 23v-9"/>
        <path d="M14 14c0-4.5 3.5-7.5 8-7.5 0 4.5-3 7.5-8 7.5z" fill="currentColor" fill-opacity="0.22"/>
        <path d="M14 16.5c0-3.5-2.8-6-6.5-6 0 3.5 2.5 6 6.5 6z" fill="currentColor" fill-opacity="0.16"/>
        <path d="M9.5 23h9"/>
      </svg>`,
      biz: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <rect x="4.5" y="15" width="4" height="7" rx="1.5" fill="currentColor" fill-opacity="0.16"/>
        <rect x="11.5" y="11" width="4" height="11" rx="1.5" fill="currentColor" fill-opacity="0.22"/>
        <rect x="18.5" y="7" width="4" height="15" rx="1.5" fill="currentColor" fill-opacity="0.30"/>
        <path d="M5 10l6-3.5 4.5 2 7-4"/>
      </svg>`,
      law: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M14 5v18M8.5 23h11M6.5 9h15"/>
        <path d="M6.5 9l-2.5 6a3 3 0 0 0 5 0L6.5 9zM21.5 9l-2.5 6a3 3 0 0 0 5 0l-2.5-6z" fill="currentColor" fill-opacity="0.18"/>
      </svg>`,
      eng: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <circle cx="14" cy="14" r="7.2" fill="currentColor" fill-opacity="0.16"/>
        <circle cx="14" cy="14" r="3"/>
        <path d="M14 4v2.8M14 21.2V24M4 14h2.8M21.2 14H24M6.9 6.9l2 2M19.1 19.1l2 2M21.1 6.9l-2 2M8.9 19.1l-2 2"/>
      </svg>`,
      book: (s) => `<svg width="${s}" height="${s}" viewBox="0 0 28 28" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
        <path d="M6 6.5A2.5 2.5 0 0 1 8.5 4H21v18H8.5A2.5 2.5 0 0 0 6 24V6.5z" fill="currentColor" fill-opacity="0.18"/>
        <path d="M6 21.5A2.5 2.5 0 0 1 8.5 19H21"/>
        <path d="M14 4v6l2-1.5L18 10V4" fill="currentColor" fill-opacity="0.28"/>
      </svg>`,
    };

    function resolveCourseFullName(code) {
      const k = String(code || "").replace(/\s+/g, "").toUpperCase();
      if (!k || k === "GENERAL" || k === "ALL") return "";
      const norm = (s) => String(s || "").replace(/\s+/g, "").toUpperCase();
      const ex = (DATA.exams || []).find(e => norm(e.code) === k && e.name);
      if (ex?.name) return ex.name.trim();
      const cam = (DATA.cam || []).find(c => norm(c.code) === k && c.isTotal && c.item);
      if (cam?.item) return cam.item.trim();
      const nb = (DATA.notebooks || {})[k];
      if (nb?.title) return String(nb.title).replace(/^.*?[—–-]\s*/, "").replace(/\s*\(.*?\)\s*$/, "").trim();
      const itc = (DATA.overview?.italeemCourses || []).find(c => norm(c).includes(k));
      if (itc) return String(itc).replace(/^[A-Z]{4}\s?\d{4}\s*[-–—:]?\s*/i, "").trim();
      return "";
    }

    function shortenSubjectName(full, code) {
      const s = String(full || "").trim();
      if (!s) {
        const k = String(code || "").replace(/\s+/g, "").toUpperCase();
        if (k.startsWith("TQTD")) return "Tilawah Al-Quran";
        if (k.startsWith("UNGS")) return "Islamic Worldview";
        if (k.startsWith("LMBD") || k.startsWith("LM")) return "Bahasa Melayu";
        if (k.startsWith("CCUB")) return "Usrah";
        return "";
      }
      const l = s.toLowerCase();
      if (l.includes("operating system")) return "Operating Systems";
      if (l.includes("data structure")) return "Data Structures";
      if (l.includes("software eng")) return "Software Eng.";
      if (l.includes("enterprise network") || l.includes("computer network")) return "Networks";
      if (l.includes("database")) return "Databases";
      if (l.includes("bahasa melayu")) return "Bahasa Melayu";
      if (l.includes("philosophy") || l.includes("islamic worldview")) return "Islamic Worldview";
      if (l.includes("tilawah") || l.includes("quran")) return "Tilawah Al-Quran";
      if (l.includes("usrah")) return "Usrah";
      if (l.includes("sustainab") || l.includes("sejahtera")) return "Sustainability";
      if (l.includes("discrete") || l.includes("linear algebra") || l.includes("calculus")) return "Mathematics";
      return s.length > 20 ? s.slice(0, 18).trim() + "…" : s;
    }

    function courseMeta(code) {
      const k = String(code || "").replace(/\s+/g, "").toUpperCase();
      const fullName = resolveCourseFullName(k);
      const shortName = shortenSubjectName(fullName, k);
      const hay = `${k} ${fullName}`.toLowerCase();
      let iconKey = "book";
      if (/operating\s*system/.test(hay)) iconKey = "os";
      else if (/data\s*structure|algorithm/.test(hay)) iconKey = "dsa";
      else if (/software\s*eng|programming|object.oriented/.test(hay)) iconKey = "se";
      else if (/network|security|telecom/.test(hay)) iconKey = "net";
      else if (/database|sql|information\s*system/.test(hay)) iconKey = "db";
      else if (/math|discrete|algebra|calculus|statistic/.test(hay)) iconKey = "math";
      else if (/bahasa\s*melayu|melayu|\blmbd|^lm\d/.test(hay)) iconKey = "bm";
      else if (/tilawah|quran|\btqtd/.test(hay)) iconKey = "quran";
      else if (/usrah|\bccub/.test(hay)) iconKey = "usrah";
      else if (/philosophy|islamic|worldview|ethics|\bungs/.test(hay)) iconKey = "islamic";
      else if (/sustainab|sejahtera|community/.test(hay)) iconKey = "scsh";
      else if (/econ|finance|account|business|manage/.test(hay)) iconKey = "biz";
      else if (/law|shariah|fiqh|legal/.test(hay)) iconKey = "law";
      else if (/engineer|mechatron|electric|mechanic|robot/.test(hay)) iconKey = "eng";
      const iconFn = SUBJECT_ICONS[iconKey] || SUBJECT_ICONS.book;
      return { iconKey, shortName, fullName: fullName || shortName || k, svg: (sz = 16) => iconFn(sz) };
    }

    const courseAvatar = (code, size = 40) => {
      const col = courseColor(code);
      const m = courseMeta(code);
      const iconSz = Math.round(size * 0.58);
      return `<div class="course-avatar" title="${esc(m.fullName)}" style="width:${size}px;height:${size}px;color:${col};background:radial-gradient(circle at 28% 24%, ${col}33, ${col}12);border:1.5px solid ${col}55;">${m.svg(iconSz)}</div>`;
    };

    const coursePill = (code, showLabel = true) => {
      const col = courseColor(code);
      const m = courseMeta(code);
      const labelHtml = (showLabel && m.shortName)
        ? `<span class="opacity-40">&middot;</span><span class="font-sans font-medium tracking-normal">${esc(m.shortName)}</span>`
        : "";
      return `<span title="${esc(m.fullName)}" class="inline-flex items-center gap-1.5 px-2.5 py-0.5 text-[11px] font-mono font-semibold rounded-full border shrink-0 max-w-full" style="color:${col};border-color:${col}48;background:${col}18;">
        <span class="inline-flex shrink-0">${m.svg(14)}</span>
        <span class="whitespace-nowrap">${esc(code)}</span>
        ${labelHtml}
      </span>`;
    };

    const courseFilterLabel = (code) => {
      if (code === "all") return "All Courses";
      const col = courseColor(code);
      const m = courseMeta(code);
      return `<span class="inline-flex items-center gap-1.5"><span style="color:${col};" class="inline-flex">${m.svg(13)}</span><span>${esc(m.shortName || code)}</span></span>`;
    };

    const extBadge = (filename) => {
      const ext = (String(filename || "").split(".").pop() || "FILE").toUpperCase().slice(0, 4);
      const colors = { PDF: "#dc2626", DOCX: "#2563eb", DOC: "#2563eb", PPTX: "#ea580c", XLSX: "#16a34a", ZIP: "#7c3aed" };
      const col = colors[ext] || "#64748b";
      return `<span class="inline-flex items-center justify-center px-1.5 py-0.5 text-[10px] font-bold font-mono rounded-md border shrink-0" style="color:${col};border-color:${col}38;background:${col}14;">${esc(ext)}</span>`;
    };

    const scoreBar = (pct, tone) => {
      const clamped = Math.max(0, Math.min(100, Number(pct) || 0));
      const color = tone === "success" ? "var(--success)" : tone === "warning" ? "var(--warning)" : tone === "error" ? "var(--error)" : "var(--primary)";
      return `
        <div class="flex items-center gap-2.5 min-w-[140px]">
          <div class="flex-1 h-2 rounded-full bg-[var(--secondary)] overflow-hidden">
            <div class="h-full rounded-full transition-all duration-500" style="width:${clamped}%;background:${color};"></div>
          </div>
          <span class="font-mono text-xs font-medium tabular-nums w-14 text-right">${clamped.toFixed(clamped % 1 === 0 ? 0 : 1)}%</span>
        </div>`;
    };

    const VALID_TABS = new Set(["overview", "exams", "grades", "assignments", "announcements", "files", "messages", "links", "notebooks", "game", "sources"]);
    const initialHashTab = String(window.location.hash || "").replace(/^#/, "").trim().toLowerCase();
    let activeTab = VALID_TABS.has(initialHashTab) ? initialHashTab : "overview";
    let searchQuery = "";
    let searchDebounceTimer = null;
    let cmdCatalogCache = null;
    let assignmentFilter = "all";
    let assignmentCourseFilter = "all";
    let announcementCourseFilter = "all";
    let messageChatFilter = "all";
    let messageSourceFilter = "all";
    let fileCourseFilter = "all";
    let fileCategoryFilter = "all";
    let gradeKindFilter = "all";
    let linkCategoryFilter = "all";
    let linkCourseFilter = "all";
    let nlmActiveCourse = "";
    let notesEditing = false;
    let countdownTimer = null;

    const nlmChatHistory = {};
    const nlmConvIds = {};
    const nlmStudioCache = {};
    const nlmStudioLoading = {};

    function getTabs() {
      return [
        { id: "overview", label: "Overview", count: null },
        { id: "exams", label: "Exams", count: (DATA.exams || []).length },
        { id: "grades", label: "Grades & CAM", count: (DATA.grades || []).length + (DATA.cam || []).length },
        { id: "assignments", label: "Assignments", count: (DATA.assignments || []).length },
        { id: "announcements", label: "Announcements", count: (DATA.announcements || []).length },
        { id: "files", label: "Course Files", count: (DATA.courseFiles || []).length },
        { id: "messages", label: "Messages", count: (DATA.messages || []).length },
        { id: "links", label: "Links", count: (DATA.links || []).length },
        { id: "notebooks", label: "NotebookLM", count: Object.keys(DATA.notebooks || {}).length },
        { id: "game", label: "Sanctuary Isle", count: `Lv.${gameLevelInfo(getGameState().xp).lv}` },
        { id: "sources", label: "Setup & Sync", count: ((DATA.sources?.telegramGroups || []).length + (DATA.sources?.whatsappGroups || []).length) },
      ];
    }

    function matchQ(str) {
      if (!searchQuery) return true;
      return String(str ?? "").toLowerCase().includes(searchQuery.toLowerCase());
    }

    function syncThemeIcons() {
      const dark = document.documentElement.classList.contains("dark");
      document.getElementById("themeIconSun")?.classList.toggle("hidden", dark);
      document.getElementById("themeIconMoon")?.classList.toggle("hidden", !dark);
    }

    function applyHeader() {
      document.getElementById("semBadge").textContent = `${DATA.overview.semester} · Week ${DATA.overview.week}`;
      document.getElementById("subtitle").textContent = `${DATA.dataDir} · Updated ${DATA.generatedAt}`;
      document.getElementById("footerTime").textContent = `Last build: ${DATA.generatedAt}`;

      const mb = document.getElementById("modeBadge");
      const isLive = window.location.protocol !== "file:";
      mb.className = `inline-flex items-center gap-1.5 px-2 py-0.5 text-[11px] font-medium rounded-full border ${
        isLive
          ? "bg-[var(--success)]/12 text-[var(--success)] border-[var(--success)]/30"
          : "bg-[var(--warning)]/12 text-[var(--warning)] border-[var(--warning)]/30"
      }`;
      mb.innerHTML = isLive
        ? `<span class="w-1.5 h-1.5 rounded-full bg-[var(--success)] pulse-dot"></span>Live`
        : `<span class="w-1.5 h-1.5 rounded-full bg-[var(--warning)]"></span>Snapshot`;
      const db = document.getElementById("demoBanner");
      if (db) {
        if (DATA.isDemo) {
          db.innerHTML = `<div class="flex items-center gap-2 flex-wrap"><span class="gold-badge px-2 py-0.5 rounded-full text-[10px] font-mono font-semibold">DEMO MODE</span><span>Showing fictional sample IIUM data so you can explore first. Everything runs 100% locally on your computer.</span></div><button type="button" id="demoSetupJump" class="btn-primary-solid px-3 py-1 rounded-xl text-[11px] font-semibold cursor-pointer">Connect My Account &rarr;</button>`;
          db.classList.remove("hidden");
          document.getElementById("demoSetupJump")?.addEventListener("click", () => switchTab("sources"));
        } else {
          db.classList.add("hidden");
        }
      }
      syncThemeIcons();
    }

    function renderTabs() {
      const bar = document.getElementById("tabBar");
      const all = getTabs();
      const byId = Object.fromEntries(all.map(t => [t.id, t]));
      const groups = [
        { label: "Command", ids: ["overview", "exams", "grades", "assignments"] },
        { label: "Knowledge", ids: ["announcements", "files", "messages", "links"] },
        { label: "Intelligence & Play", ids: ["notebooks", "game", "sources"] },
      ];
      bar.innerHTML = groups.map(grp => `
        <div class="space-y-1">
          <div class="px-2.5 text-[9px] font-mono uppercase tracking-[0.18em] text-[var(--muted-foreground)]/80 font-semibold">${esc(grp.label)}</div>
          <div class="space-y-0.5">
            ${grp.ids.map(id => byId[id]).filter(Boolean).map(t => {
              const active = t.id === activeTab;
              return `<button
                type="button"
                data-tab="${t.id}"
                class="w-full px-3 py-2 text-xs font-medium rounded-xl transition-all flex items-center justify-between gap-2 cursor-pointer border ${
                  active
                    ? "nav-item-active font-semibold"
                    : "bg-transparent border-transparent text-[var(--muted-foreground)] hover:text-[var(--foreground)] hover:bg-[var(--card)]/70"
                }"
              >
                <span class="flex items-center gap-2.5 min-w-0">
                  <span class="${active ? "text-[var(--accent)]" : ""}">${ICONS[t.id]}</span>
                  <span class="truncate">${esc(t.label)}</span>
                </span>
                ${t.count !== null ? `<span class="px-1.5 py-0.5 rounded-full text-[10px] font-mono tabular-nums shrink-0 ${active ? "gold-badge" : "bg-[var(--secondary)] text-[var(--muted-foreground)]"}">${t.count}</span>` : ""}
              </button>`;
            }).join("")}
          </div>
        </div>
      `).join("");

      const topTitle = document.getElementById("topbarTitle");
      if (topTitle) topTitle.textContent = byId[activeTab]?.label || "Overview";

      bar.querySelectorAll("button").forEach(btn => {
        btn.addEventListener("click", () => {
          closeMobileSidebar();
          switchTab(btn.dataset.tab);
        });
      });
    }

    function openMobileSidebar() {
      document.getElementById("sidebarNav")?.classList.remove("-translate-x-full");
      document.getElementById("sidebarBackdrop")?.classList.remove("hidden");
    }
    function closeMobileSidebar() {
      document.getElementById("sidebarNav")?.classList.add("-translate-x-full");
      document.getElementById("sidebarBackdrop")?.classList.add("hidden");
    }

    function switchTab(tabId, updateHash = true) {
      if (!VALID_TABS.has(tabId)) return;
      activeTab = tabId;
      if (updateHash && window.location.hash !== "#" + tabId) {
        try { history.replaceState(null, "", "#" + tabId); } catch {}
      }
      renderTabs();
      renderPanel(true);
      if (tabId === "notebooks" && window.location.protocol !== "file:") {
        loadNlmStudio(nlmActiveCourse);
      }
      if (tabId === "sources" && window.location.protocol !== "file:") {
        loadSetupStatus();
      }
      window.scrollTo({ top: 0, behavior: "smooth" });
    }

    function getScheduledExamsSorted() {
      return (DATA.exams || [])
        .filter(e => e.type === "scheduled")
        .map(e => ({ ...e, _date: parseDDMMYYYY(e.date), _days: daysUntil(parseDDMMYYYY(e.date)) }))
        .sort((a, b) => (a._date || 0) - (b._date || 0));
    }

    function greetingLabel() {
      const h = new Date().getHours();
      if (h < 12) return "Good morning";
      if (h < 18) return "Good afternoon";
      return "Good evening";
    }

    function fileHref(relPath) {
      const encoded = String(relPath || "").split("/").map(encodeURIComponent).join("/");
      return window.location.protocol !== "file:"
        ? `/files/${encoded}`
        : "file:///" + DATA.dataDir.replace(/\\/g, "/") + "/courses/" + encoded;
    }

    function startExamCountdown(targetDate) {
      if (countdownTimer) {
        clearInterval(countdownTimer);
        countdownTimer = null;
      }
      const el = document.getElementById("heroCountdown");
      if (!el || !targetDate) return;
      const tick = () => {
        const node = document.getElementById("heroCountdown");
        if (!node) {
          clearInterval(countdownTimer);
          countdownTimer = null;
          return;
        }
        const diff = Math.max(0, targetDate.getTime() - Date.now());
        const d = Math.floor(diff / 86400000);
        const h = Math.floor((diff % 86400000) / 3600000);
        const m = Math.floor((diff % 3600000) / 60000);
        const s = Math.floor((diff % 60000) / 1000);
        node.innerHTML = [
          { v: d, l: "DAYS" },
          { v: String(h).padStart(2, "0"), l: "HRS" },
          { v: String(m).padStart(2, "0"), l: "MIN" },
          { v: String(s).padStart(2, "0"), l: "SEC" },
        ].map(u => `
          <div class="px-3 py-2 rounded-xl bg-[var(--card)]/90 border border-[var(--border)] min-w-[60px] text-center shadow-sm">
            <div class="font-mono text-lg sm:text-xl font-semibold tabular-nums text-[var(--primary)] leading-none">${u.v}</div>
            <div class="text-[9px] font-mono tracking-widest text-[var(--muted-foreground)] mt-1">${u.l}</div>
          </div>
        `).join("");
      };
      tick();
      countdownTimer = setInterval(tick, 1000);
    }

    function editorialBanner({ eyebrow, title, subtitle, stats = [], rightHtml = "" }) {
      return `
        <section class="editorial-banner rounded-3xl p-5 sm:p-7 reveal">
          <div class="hero-sky"></div>
          <div class="hero-stars"></div>
          <div class="hero-lattice"></div>
          <div class="relative z-10 flex flex-col lg:flex-row lg:items-end lg:justify-between gap-5">
            <div class="max-w-2xl space-y-2.5">
              ${eyebrow ? `<div class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full gold-badge text-[10px] font-mono uppercase tracking-[0.14em] font-semibold">${eyebrow}</div>` : ""}
              <h2 class="font-display text-2xl sm:text-3xl font-semibold leading-tight tracking-tight title-reveal">${title}</h2>
              ${subtitle ? `<p class="text-xs sm:text-sm text-[var(--muted-foreground)] max-w-xl leading-relaxed">${subtitle}</p>` : ""}
              <div class="gold-hairline w-40 pt-0.5"></div>
            </div>
            <div class="flex flex-wrap lg:flex-nowrap items-center gap-2.5 shrink-0">
              ${stats.map(st => `
                <div class="surface-card rounded-2xl px-3.5 py-2.5 min-w-[92px]">
                  <div class="text-[9px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)]">${esc(st.label)}</div>
                  <div ${st.id ? `id="${esc(st.id)}"` : ""} class="font-display text-lg font-semibold leading-tight mt-0.5 tabular-nums" style="${st.color ? `color:${st.color}` : ""}">${esc(st.value)}</div>
                </div>
              `).join("")}
              ${rightHtml}
            </div>
          </div>
        </section>`;
    }

    function svgRing(pct, size = 64, color = "var(--primary)", label = "") {
      const clamped = Math.max(0, Math.min(100, Number(pct) || 0));
      const stroke = Math.max(5, Math.round(size * 0.1));
      const r = (size - stroke) / 2;
      const c = 2 * Math.PI * r;
      const offset = c * (1 - clamped / 100);
      const fontSize = Math.max(10, Math.round(size * 0.21));
      return `
        <div class="relative inline-flex items-center justify-center shrink-0" style="width:${size}px;height:${size}px;" title="${esc(label || `${clamped.toFixed(0)}%`)}">
          <svg width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" class="-rotate-90">
            <circle cx="${size/2}" cy="${size/2}" r="${r}" fill="none" stroke="var(--secondary)" stroke-width="${stroke}" />
            <circle cx="${size/2}" cy="${size/2}" r="${r}" fill="none" stroke="${color}" stroke-width="${stroke}" stroke-linecap="round"
                    stroke-dasharray="${c.toFixed(2)}" stroke-dashoffset="${offset.toFixed(2)}" class="ring-progress" />
          </svg>
          <span class="absolute font-mono font-semibold tabular-nums leading-none" style="font-size:${fontSize}px;">${Math.round(clamped)}%</span>
        </div>`;
    }

    function dateBlock(dateStr) {
      const s = String(dateStr || "").trim();
      const months = ["JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC"];
      let m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
      if (m) return { day: m[1], mon: months[Number(m[2]) - 1] || m[2], year: m[3] };
      m = s.match(/(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})/);
      if (m) return { day: m[1].padStart(2, "0"), mon: m[2].slice(0, 3).toUpperCase(), year: m[3] };
      const d = new Date(s);
      if (!Number.isNaN(d.getTime())) {
        return { day: String(d.getDate()).padStart(2, "0"), mon: months[d.getMonth()], year: String(d.getFullYear()) };
      }
      return { day: "—", mon: "TBA", year: "" };
    }

    function initialsAvatar(name, color) {
      const clean = String(name || "?").replace(/[^A-Za-z0-9\s]/g, "").trim();
      const parts = clean.split(/\s+/).filter(Boolean);
      const init = parts.length >= 2 ? (parts[0][0] + parts[1][0]).toUpperCase() : clean.slice(0, 2).toUpperCase() || "?";
      return `<div class="w-8 h-8 rounded-full flex items-center justify-center text-[11px] font-mono font-semibold shrink-0 border" style="color:${color};background:${color}18;border-color:${color}44;">${esc(init)}</div>`;
    }

    function formatIsoDay(iso) {
      if (!iso) return "Earlier";
      const d = new Date(iso);
      if (Number.isNaN(d.getTime())) return String(iso).slice(0, 10) || "Earlier";
      const now = new Date();
      const today = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
      const target = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
      const diff = Math.round((today - target) / 86400000);
      if (diff === 0) return "Today";
      if (diff === 1) return "Yesterday";
      return d.toLocaleDateString("en-MY", { weekday: "short", day: "2-digit", month: "short", year: "numeric" });
    }

    function linkServiceBadge(url, category) {
      const u = String(url || "").toLowerCase();
      if (u.includes("drive.google.com")) return { name: "Google Drive", color: "#15803D", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 3 2 19h20L12 3z"/><path d="M7 19l5-8 5 8"/></svg>` };
      if (u.includes("docs.google.com/forms") || u.includes("forms.gle") || category === "forms") return { name: "Forms", color: "#7C3AED", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/></svg>` };
      if (u.includes("docs.google.com/presentation") || u.includes("canva.com")) return { name: u.includes("canva.com") ? "Canva" : "Slides", color: "#EA580C", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="4" width="20" height="14" rx="2"/><path d="M12 18v3M8 21h8"/></svg>` };
      if (u.includes("docs.google.com/spreadsheets")) return { name: "Sheets", color: "#16A34A", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/></svg>` };
      if (u.includes("docs.google.com") || u.includes("sharepoint") || u.includes("1drv.ms") || u.includes("onedrive")) return { name: u.includes("docs.google") ? "Google Docs" : "OneDrive", color: "#0284C7", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/></svg>` };
      if (u.includes("meet.google.com") || u.includes("zoom.us") || u.includes("teams.microsoft") || category === "meetings") return { name: "Meeting", color: "#0F766E", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m22 8-6 4 6 4V8z"/><rect x="2" y="6" width="14" height="12" rx="2"/></svg>` };
      if (u.includes("github.com") || u.includes("colab.research")) return { name: u.includes("github") ? "GitHub" : "Colab", color: "#475569", icon: `<svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/></svg>` };
      return { name: "Resource", color: "var(--accent)", icon: ICONS.links };
    }

    function renderOverview() {
      const scheduled = getScheduledExamsSorted();
      const upcoming = scheduled.filter(e => e._days !== null && e._days >= 0);
      const nextExam = upcoming[0] || scheduled[0] || null;
      const allFiles = DATA.courseFiles || [];
      const totalBytes = allFiles.reduce((s, f) => s + (Number(f.size_bytes) || 0), 0);
      const slidesCount = allFiles.filter(f => f.category === "02_Lectures_and_Slides").length;
      const assignFileCount = allFiles.filter(f => f.category === "03_Assignments_and_Projects").length;
      const otherFileCount = Math.max(0, allFiles.length - slidesCount - assignFileCount);
      const fTotal = Math.max(1, allFiles.length);

      const allAssign = DATA.assignments || [];
      const submittedCount = allAssign.filter(a => a.submitted).length;
      const pendingCount = allAssign.length - submittedCount;
      const assignPct = allAssign.length ? (submittedCount / allAssign.length) * 100 : 0;
      const nbCount = Object.keys(DATA.notebooks || {}).length;

      const courseCodes = Array.from(new Set([
        ...(DATA.sources?.courses || []).filter(c => c !== "IIUM2026"),
        ...allFiles.map(f => f.course_code),
      ])).sort();

      return `
        <!-- Observatory 3D Hero Sanctuary -->
        <section class="hero-sanctuary rounded-[28px] p-6 sm:p-8 lg:p-10 reveal">
          <div class="hero-sky"></div>
          <div class="hero-stars"></div>
          <div class="hero-lattice"></div>
          <div class="relative z-10 grid grid-cols-1 lg:grid-cols-12 gap-6 items-center">
            <div class="lg:col-span-7 space-y-5">
              <div class="inline-flex items-center gap-2 px-3 py-1 rounded-full gold-badge text-[11px] font-mono font-medium">
                <span class="w-1.5 h-1.5 rounded-full bg-[var(--accent)] pulse-dot"></span>
                <span>${esc(DATA.overview.semester)}</span>
                <span>&middot;</span>
                <span>Week ${esc(DATA.overview.week)}</span>
                ${nbCount ? `<span>&middot;</span><span>${nbCount} AI Studios</span>` : ""}
              </div>
              <h2 class="font-display text-4xl sm:text-5xl font-semibold leading-[1.04] tracking-tight title-reveal">
                ${greetingLabel()}.<br/>
                <span class="italic font-normal text-gilded">Your semester, calmly illuminated.</span>
              </h2>
              <p class="text-sm text-[var(--muted-foreground)] max-w-xl leading-relaxed">
                Every exam seat from i-Ma'luum, deadline from i-Ta'LeEm, course PDF, and optional Telegram, WhatsApp &amp; NotebookLM tools—unified 100% locally on your PC.
              </p>
              <div class="flex flex-wrap gap-2.5 pt-1">
                <button type="button" data-jump="notebooks" class="magnetic-btn btn-primary-solid px-4 py-2.5 text-xs font-semibold rounded-xl shadow-md cursor-pointer transition flex items-center gap-2">
                  ${ICONS.notebooks} Open AI Studio
                </button>
                <button type="button" data-jump="exams" class="magnetic-btn px-4 py-2.5 text-xs font-semibold rounded-xl bg-[var(--card-solid)] hover:bg-[var(--card-hover)] border border-[var(--border)] text-[var(--foreground)] cursor-pointer transition flex items-center gap-2">
                  ${ICONS.exams} Exam Passes
                </button>
                <button type="button" data-jump="files" class="magnetic-btn px-4 py-2.5 text-xs font-semibold rounded-xl bg-[var(--card-solid)] hover:bg-[var(--card-hover)] border border-[var(--border)] text-[var(--foreground)] cursor-pointer transition flex items-center gap-2">
                  ${ICONS.files} Vault (${allFiles.length})
                </button>
                <button type="button" data-jump="game" class="magnetic-btn px-4 py-2.5 text-xs font-semibold rounded-xl gold-badge cursor-pointer transition flex items-center gap-2">
                  ${ICONS.game} Sanctuary Isle
                </button>
              </div>
            </div>

            <!-- Interactive 3D Emerald & Gold Crystal Astrolabe + Floating Countdown Pod -->
            <div class="lg:col-span-5 flex flex-col items-center justify-center relative gap-4">
              <div class="relative w-full max-w-[320px] h-[230px] flex items-center justify-center">
                <canvas id="hero3dCanvas" class="w-full h-full cursor-grab active:cursor-grabbing" aria-label="Interactive 3D IIUM Sanctuary Crystal"></canvas>
              </div>
              ${nextExam ? `
                <div class="surface-card tilt-card glow-card rounded-2xl p-4 w-full max-w-[360px] space-y-2.5">
                  <div class="flex items-center justify-between gap-2">
                    <span class="text-[9px] font-mono uppercase tracking-[0.16em] text-[var(--accent)] font-semibold">Next Final Exam</span>
                    ${coursePill(nextExam.code)}
                  </div>
                  <div class="flex items-baseline justify-between gap-2">
                    <div class="font-display text-sm font-semibold truncate">${esc(nextExam.name)}</div>
                    <span class="text-[10px] font-mono text-[var(--muted-foreground)] shrink-0">Seat ${esc(nextExam.seat)}</span>
                  </div>
                  <div id="heroCountdown" class="flex items-center justify-between gap-1.5"></div>
                </div>
              ` : ""}
            </div>
          </div>
        </section>

        <!-- Single-Row Live Academic Pulse Marquee -->
        ${(() => {
          const tickerItems = [];
          upcoming.slice(0, 5).forEach(e => tickerItems.push({ tab: "exams", badge: e.code, text: `Final ${e.date} · Seat ${e.seat} (${e._days === 0 ? "TODAY" : e._days + "d"})`, cls: "gold-badge" }));
          allAssign.filter(a => !a.submitted).slice(0, 3).forEach(a => tickerItems.push({ tab: "assignments", badge: a.course, text: `Pending: ${a.name.slice(0, 36)}`, cls: "emerald-badge" }));
          const nbEntries = Object.keys(DATA.notebooks || {}); if (nbEntries.length) tickerItems.push({ tab: "notebooks", badge: "STUDIO", text: `${nbEntries.length} AI Study Notebook(s) Connected`, cls: "gold-badge" });
          if (!tickerItems.length) return "";
          const renderItem = (it) => `<button type="button" data-jump="${esc(it.tab)}" class="inline-flex items-center gap-2 px-3 py-1.5 rounded-full bg-[var(--card-solid)] border border-[var(--border)] hover:border-[var(--accent)] text-[11px] whitespace-nowrap cursor-pointer transition shrink-0"><span class="px-1.5 py-0.5 rounded-full text-[9px] font-mono font-semibold ${it.cls}">${esc(it.badge)}</span><span class="text-[var(--foreground)]/90">${esc(it.text)}</span></button>`;
          return `
            <div class="surface-card rounded-2xl px-3 py-2 marquee-wrap reveal">
              <div class="marquee-track">
                ${tickerItems.map(renderItem).join("")}
                <div class="marquee-dup" aria-hidden="true">${tickerItems.map(renderItem).join("")}</div>
              </div>
            </div>`;
        })()}

        <!-- Asymmetric Visual Bento Grid -->
        <section class="grid grid-cols-1 md:grid-cols-12 gap-4 reveal">
          <!-- Card 1: Exam Readiness -->
          <button type="button" data-jump="exams" class="md:col-span-4 glow-card tilt-card rounded-2xl p-5 text-left cursor-pointer flex flex-col justify-between gap-4">
            <div class="flex items-center justify-between">
              <span class="text-[10px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)] font-semibold">Exam Readiness</span>
              <span class="text-[var(--accent)]">${ICONS.exams}</span>
            </div>
            <div class="flex items-end justify-between gap-2">
              <div class="font-display text-4xl font-semibold tabular-nums" data-countup="${scheduled.length}">${scheduled.length}</div>
              <span class="gold-badge px-2.5 py-0.5 rounded-full text-[10px] font-mono font-semibold">${nextExam ? esc(nextExam._days + "d to #1") : "TBA"}</span>
            </div>
            <div class="space-y-1.5">
              <div class="h-1.5 rounded-full bg-[var(--secondary)] overflow-hidden">
                <div class="h-full rounded-full" style="width:${nextExam ? Math.max(12, Math.min(100, 100 - nextExam._days * 2.5)) : 10}%;background:linear-gradient(90deg,var(--primary),var(--accent));"></div>
              </div>
              <div class="text-[11px] font-mono text-[var(--muted-foreground)] truncate">Next: ${nextExam ? esc(nextExam.code + " · " + nextExam.date + " · Seat " + nextExam.seat) : "TBA"}</div>
            </div>
          </button>

          <!-- Card 2: Course Library Vault with 3-Segment Distribution Bar -->
          <button type="button" data-jump="files" class="md:col-span-4 glow-card tilt-card rounded-2xl p-5 text-left cursor-pointer flex flex-col justify-between gap-4">
            <div class="flex items-center justify-between">
              <span class="text-[10px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)] font-semibold">Course Library Vault</span>
              <span class="text-[var(--primary)]">${ICONS.files}</span>
            </div>
            <div class="flex items-end justify-between gap-2">
              <div class="font-display text-4xl font-semibold tabular-nums" data-countup="${allFiles.length}">${allFiles.length}</div>
              <span class="text-[11px] font-mono text-[var(--muted-foreground)]">${fmtBytes(totalBytes)}</span>
            </div>
            <div class="space-y-1.5">
              <div class="h-2 rounded-full bg-[var(--secondary)] overflow-hidden flex">
                <div style="width:${(slidesCount/fTotal)*100}%;background:var(--primary);" title="Slides: ${slidesCount}"></div>
                <div style="width:${(assignFileCount/fTotal)*100}%;background:var(--accent);" title="Assignments: ${assignFileCount}"></div>
                <div style="width:${(otherFileCount/fTotal)*100}%;background:#64748B;" title="Other: ${otherFileCount}"></div>
              </div>
              <div class="flex items-center justify-between text-[10px] font-mono text-[var(--muted-foreground)]">
                <span>${slidesCount} slides</span>
                <span>${assignFileCount} tasks</span>
                <span>${otherFileCount} other</span>
              </div>
            </div>
          </button>

          <!-- Card 3: Assignment Velocity Ring -->
          <button type="button" data-jump="assignments" class="md:col-span-4 glow-card tilt-card rounded-2xl p-5 text-left cursor-pointer flex items-center justify-between gap-4">
            <div class="space-y-2 min-w-0">
              <div class="text-[10px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)] font-semibold">Assignment Velocity</div>
              <div class="font-display text-4xl font-semibold tabular-nums" data-countup="${pendingCount}">${pendingCount}</div>
              <div class="text-[11px] text-[var(--muted-foreground)]">pending &middot; <span class="text-[var(--success)] font-medium">${submittedCount} done</span></div>
            </div>
            ${svgRing(assignPct, 74, "var(--success)", `${submittedCount}/${allAssign.length} submitted`)}
          </button>

          <!-- Card 4: AI Study Studio & Live Wire Banner -->
          <div class="md:col-span-12 surface-card rounded-2xl p-4 sm:px-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3" style="border-left:4px solid var(--accent);">
            <div class="flex flex-wrap items-center gap-3">
              <span class="gold-badge px-2.5 py-1 rounded-full text-[10px] font-mono font-semibold">AI STUDIO LIVE</span>
              <span class="text-xs font-medium"><strong>${nbCount} AI Study Notebook(s)</strong> ready &middot; <span class="font-mono text-[var(--muted-foreground)]">${(DATA.messages || []).length} messages · ${(DATA.links || []).length} shared links</span></span>
            </div>
            <div class="flex items-center gap-2 shrink-0">
              <button type="button" data-jump="messages" class="px-3 py-1.5 text-[11px] font-medium rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] cursor-pointer transition">Live Wire</button>
              <button type="button" data-jump="notebooks" class="btn-primary-solid px-3.5 py-1.5 text-[11px] font-semibold rounded-xl cursor-pointer transition">Open Atelier &rarr;</button>
            </div>
          </div>
        </section>

        <!-- Next 3 Exams Strip + Editable Personal Notes -->
        <section class="grid grid-cols-1 lg:grid-cols-3 gap-4 reveal">
          <div class="lg:col-span-2 surface-card rounded-2xl overflow-hidden">
            <div class="px-5 py-3.5 border-b border-[var(--border)] flex items-center justify-between">
              <h3 class="font-display text-base font-semibold">Upcoming Exam Strip</h3>
              <button type="button" data-jump="exams" class="text-xs font-medium text-[var(--link)] hover:underline cursor-pointer">View all &rarr;</button>
            </div>
            <div class="divide-y divide-[var(--card-border)]">
              ${upcoming.slice(0, 3).map(e => `
                <div class="px-5 py-3.5 flex flex-wrap items-center justify-between gap-3 row-hover">
                  <div class="min-w-0 space-y-1">
                    <div class="flex items-center gap-2">
                      ${coursePill(e.code)}
                      <span class="text-sm font-medium truncate">${esc(e.name)}</span>
                    </div>
                    <div class="text-xs text-[var(--muted-foreground)] font-mono">${esc(e.date)} &middot; ${esc(e.time)} &middot; ${esc(e.venue)}</div>
                  </div>
                  <div class="flex items-center gap-2">
                    <span class="gold-badge px-2.5 py-0.5 rounded-full text-[11px] font-mono font-semibold">Seat ${esc(e.seat)}</span>
                    <span class="emerald-badge px-2.5 py-0.5 rounded-full text-[11px] font-mono">${e._days === 0 ? "TODAY" : `${e._days}d`}</span>
                  </div>
                </div>
              `).join("") || `<div class="p-6 text-xs text-[var(--muted-foreground)]">No scheduled final exams yet.</div>`}
            </div>
          </div>

          <!-- Editable Personal Notes Card -->
          <div class="surface-card rounded-2xl overflow-hidden flex flex-col">
            <div class="px-5 py-3.5 border-b border-[var(--border)] flex items-center justify-between gap-2">
              <h3 class="font-display text-base font-semibold">My Notes</h3>
              <div class="flex items-center gap-1.5">
                ${notesEditing
                  ? `<button id="saveNotesBtn" type="button" class="px-2.5 py-1 text-[11px] font-semibold rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] cursor-pointer hover:opacity-90">Save</button>
                     <button id="cancelNotesBtn" type="button" class="px-2.5 py-1 text-[11px] rounded-lg border border-[var(--border)] cursor-pointer hover:bg-[var(--secondary)]">Cancel</button>`
                  : `<button id="editNotesBtn" type="button" class="px-2.5 py-1 text-[11px] font-medium rounded-lg border border-[var(--border)] cursor-pointer hover:bg-[var(--secondary)]">Edit</button>`}
              </div>
            </div>
            <div class="p-4 flex-1">
              ${notesEditing
                ? `<textarea id="notesEditor" class="w-full h-44 p-3 text-xs font-mono rounded-xl bg-[var(--card-solid)] border border-[var(--border)] text-[var(--foreground)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35 resize-y">${esc(DATA.overview.myNotes || "")}</textarea>`
                : `<pre class="text-xs whitespace-pre-wrap leading-relaxed text-[var(--foreground)]/90 font-sans max-h-52 overflow-y-auto">${esc(DATA.overview.myNotes || "No notes yet. Click Edit to add reminders, exam tips, or scope notes.")}</pre>`}
              <div class="text-[10px] text-[var(--muted-foreground)] mt-2 font-mono">Saved directly to my_notes.md &middot; Included in daily 7 AM brief</div>
            </div>
          </div>
        </section>

        <!-- Course Pulse Grid -->
        <section class="space-y-3 reveal">
          <div class="flex items-center justify-between">
            <h3 class="font-display text-lg font-semibold">Course Pulse</h3>
            <span class="text-xs text-[var(--muted-foreground)]">${courseCodes.length} active course(s)</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
            ${courseCodes.map(code => {
              const fCount = (DATA.courseFiles || []).filter(f => f.course_code === code).length;
              const pCount = (DATA.assignments || []).filter(a => a.course.replace(/\s+/g, "").toUpperCase() === code && !a.submitted).length;
              const hasNb = Boolean((DATA.notebooks || {})[code]);
              const ex = (DATA.exams || []).find(e => e.code.replace(/\s+/g, "").toUpperCase() === code);
              const meta = courseMeta(code);
              return `
                <div class="glow-card rounded-2xl p-4 flex flex-col justify-between gap-3">
                  <div class="flex items-start gap-3">
                    ${courseAvatar(code, 44)}
                    <div class="min-w-0 flex-1 space-y-1">
                      <div class="flex items-center justify-between gap-2">
                        <span class="text-[10px] font-mono font-semibold uppercase tracking-wider" style="color:${courseColor(code)};">${esc(code)}</span>
                        ${hasNb ? `<span class="gold-badge text-[9px] font-mono px-2 py-0.5 rounded-full">NotebookLM</span>` : ""}
                      </div>
                      <div class="font-display text-sm font-semibold text-[var(--foreground)] leading-snug line-clamp-2">${esc(meta.fullName)}</div>
                      <div class="flex flex-wrap gap-2.5 text-[11px] font-mono text-[var(--muted-foreground)] pt-0.5">
                        <span>${fCount} files</span>
                        <span>${pCount} pending</span>
                        ${ex && ex.type === "scheduled" ? `<span>Exam ${esc(ex.date)}</span>` : ""}
                      </div>
                    </div>
                  </div>
                  <div class="flex gap-2">
                    <button type="button" data-open-course-files="${esc(code)}" class="flex-1 px-2.5 py-1.5 text-[11px] font-medium rounded-lg border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] cursor-pointer transition">Files</button>
                    ${hasNb ? `<button type="button" data-open-course-nb="${esc(code)}" class="flex-1 px-2.5 py-1.5 text-[11px] font-semibold rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] hover:opacity-90 cursor-pointer transition">AI Notebook</button>` : ""}
                  </div>
                </div>`;
            }).join("")}
          </div>
        </section>
      `;
    }

    function renderExams() {
      const all = (DATA.exams || []).filter(e => matchQ(`${e.code} ${e.name} ${e.date} ${e.venue} ${e.seat}`));
      const scheduled = all.filter(e => e.type === "scheduled")
        .map(e => ({ ...e, _date: parseDDMMYYYY(e.date), _days: daysUntil(parseDDMMYYYY(e.date)) }))
        .sort((a, b) => (a._date || 0) - (b._date || 0));
      const others = all.filter(e => e.type !== "scheduled");
      const upcoming = scheduled.filter(e => e._days !== null && e._days >= 0);
      const nextDays = upcoming[0]?._days;

      return `
        <div class="space-y-6 reveal">
          ${editorialBanner({
            eyebrow: "i-Ma'luum Verified · Exam Hall Passes",
            title: `Final Examination <span class="italic font-normal text-[var(--primary)]">Timeline</span>`,
            subtitle: "Every scheduled paper arranged chronologically as perforated boarding passes with verified hall and seat numbers.",
            stats: [
              { label: "Scheduled", value: scheduled.length },
              { label: "Next Paper", value: nextDays !== undefined ? `${nextDays}d` : "—", color: "var(--accent)" },
              { label: "No Final", value: others.length },
            ],
          })}

          ${scheduled.length ? `
            <div class="timeline-rail space-y-4">
              ${scheduled.map((e) => {
                const db = dateBlock(e.date);
                const col = courseColor(e.code);
                const urgency = e._days !== null && e._days <= 7 ? "bg-[var(--error)]/12 text-[var(--error)] border-[var(--error)]/30"
                  : e._days !== null && e._days <= 21 ? "bg-[var(--warning)]/12 text-[var(--warning)] border-[var(--warning)]/30"
                  : "emerald-badge";
                const daysText = e._days === null ? "TBA" : e._days === 0 ? "TODAY" : e._days < 0 ? `${Math.abs(e._days)}d ago` : `In ${e._days} days`;
                return `
                  <div class="relative pl-12 sm:pl-14 reveal">
                    <!-- Glowing Date Medallion -->
                    <div class="absolute left-0 top-4 w-10 h-10 rounded-full flex flex-col items-center justify-center border-2 shadow-sm bg-[var(--card-solid)]"
                         style="border-color:${col};box-shadow:0 0 0 4px ${col}18;">
                      <span class="font-mono text-[11px] font-bold leading-none" style="color:${col};">${esc(db.day)}</span>
                      <span class="font-mono text-[8px] tracking-wider text-[var(--muted-foreground)] leading-none mt-0.5">${esc(db.mon)}</span>
                    </div>

                    <!-- Perforated Boarding-Pass Exam Ticket -->
                    <article class="glow-card tilt-card rounded-2xl flex flex-col sm:flex-row items-stretch">
                      <div class="flex-1 p-5 flex items-start gap-4" style="border-left:4px solid ${col};">
                        ${courseAvatar(e.code, 44)}
                        <div class="flex-1 min-w-0 space-y-2.5">
                          <div class="flex flex-wrap items-center justify-between gap-2">
                            <div class="flex flex-wrap items-center gap-2">
                              ${coursePill(e.code, false)}
                              <span class="px-2.5 py-0.5 rounded-full text-[10px] font-mono font-semibold border ${urgency}">${esc(daysText)}</span>
                            </div>
                            <span class="text-[11px] font-mono text-[var(--muted-foreground)]">Section ${esc(e.section || "—")}</span>
                          </div>
                          <div>
                            <h3 class="font-display text-lg font-semibold leading-snug">${esc(e.name)}</h3>
                            <div class="mt-2 flex flex-wrap items-center gap-x-5 gap-y-1.5 text-xs text-[var(--muted-foreground)]">
                              <span class="inline-flex items-center gap-1.5 font-mono">
                                <svg class="w-3.5 h-3.5 text-[var(--accent)]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></svg>
                                ${esc(e.date)} &middot; ${esc(e.time)}
                              </span>
                              <span class="inline-flex items-center gap-1.5">
                                <svg class="w-3.5 h-3.5 text-[var(--primary)]" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></svg>
                                ${esc(e.venue)}
                              </span>
                            </div>
                          </div>
                        </div>
                      </div>

                      <!-- Ticket Seat Stub -->
                      <div class="ticket-perf sm:w-36 p-4 flex sm:flex-col items-center justify-between sm:justify-center gap-1 bg-[var(--secondary)]/35 rounded-b-2xl sm:rounded-b-none sm:rounded-r-2xl">
                        <span class="ticket-notch-top"></span>
                        <span class="ticket-notch-bot"></span>
                        <span class="text-[9px] font-mono uppercase tracking-[0.18em] text-[var(--muted-foreground)]">Seat No.</span>
                        <span class="font-display text-3xl sm:text-4xl font-semibold leading-none text-[var(--primary)] tabular-nums">${esc(e.seat || "—")}</span>
                        <span class="text-[10px] font-mono text-[var(--accent)] font-medium">${esc(db.mon)} ${esc(db.year)}</span>
                      </div>
                    </article>
                  </div>`;
              }).join("")}
            </div>
          ` : `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No scheduled final exams match your search.</div>`}

          ${others.length ? `
            <section class="space-y-3 reveal">
              <div class="flex items-center justify-between">
                <h3 class="font-display text-base font-semibold">No Final / Refer Class Teacher</h3>
                <span class="text-xs font-mono text-[var(--muted-foreground)]">${others.length} course(s)</span>
              </div>
              <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
                ${others.map(e => `
                  <div class="surface-card rounded-2xl p-4 flex items-start gap-3">
                    ${courseAvatar(e.code, 38)}
                    <div class="min-w-0 flex-1 space-y-1">
                      <div class="flex items-center justify-between gap-2">
                        <span class="text-[10px] font-mono font-semibold" style="color:${courseColor(e.code)};">${esc(e.code)}</span>
                        <span class="text-[10px] font-mono px-2 py-0.5 rounded-full bg-[var(--secondary)] text-[var(--muted-foreground)]">${esc(e.type === "no_final" ? "No Final" : "Refer Lecturer")}</span>
                      </div>
                      <div class="text-xs font-semibold leading-snug">${esc(e.name)}</div>
                      <div class="text-[11px] font-mono text-[var(--muted-foreground)]">${esc(e.date)}${e.venue && e.venue !== "—" ? " · " + esc(e.venue) : ""}</div>
                    </div>
                  </div>
                `).join("")}
              </div>
            </section>
          ` : ""}
        </div>
      `;
    }

    function classifyGradeItem(itemName) {
      const s = String(itemName || "").toLowerCase();
      if (/\b(attendance|excuse|mc\b|class activity|\[exercise\]|practice|async|asyn|survey|template|workshop|sample|draft)\b/.test(s)) return "exercise";
      if (/\b(test|midterm|mid-term|final|exam|project|written assessment|written report|presentation|assignment|kertas kerja|pembentangan|quiz|report|portfolio|evaluation|rubric|paper|course total)\b/.test(s)) return "carry_mark";
      return "exercise";
    }

    function renderGrades() {
      const camRows = (DATA.cam || []).filter(r => matchQ(`${r.code} ${r.item} ${r.actual}`));
      const allGradeRows = (DATA.grades || []).map(g => ({ ...g, kind: classifyGradeItem(g.item) }));
      const cmCount = allGradeRows.filter(g => g.kind === "carry_mark").length;
      const exCount = allGradeRows.filter(g => g.kind === "exercise").length;
      const gradedNums = allGradeRows.filter(g => g.pct && g.pct !== "-" && !Number.isNaN(parseFloat(g.pct))).map(g => parseFloat(g.pct));
      const avgPct = gradedNums.length ? (gradedNums.reduce((a, b) => a + b, 0) / gradedNums.length) : 0;

      // Group CAM rows into per-course showcase cards
      const camGroups = [];
      let curCam = null;
      for (const r of camRows) {
        if (r.isTotal || !curCam) {
          curCam = { code: r.code || "COURSE", section: r.section || "", title: r.item || "", credit: r.marking || "", actual: r.actual || "—", items: [] };
          camGroups.push(curCam);
        } else {
          curCam.items.push(r);
        }
      }

      const gradeRows = allGradeRows.filter(g => {
        if (gradeKindFilter !== "all" && g.kind !== gradeKindFilter) return false;
        return matchQ(`${g.course} ${g.item} ${g.grade} ${g.pct}`);
      });

      // Group gradebook rows by course
      const gByCourse = new Map();
      for (const g of gradeRows) {
        if (!gByCourse.has(g.course)) gByCourse.set(g.course, []);
        gByCourse.get(g.course).push(g);
      }
      const gCourseKeys = Array.from(gByCourse.keys()).sort();

      return `
        <div class="space-y-6 reveal">
          ${editorialBanner({
            eyebrow: "i-Ma'luum CAM & i-Ta'LeEm Gradebook",
            title: `Carry Marks &amp; <span class="italic font-normal text-[var(--primary)]">Progress</span>`,
            subtitle: "Official portal carry marks separated from classroom exercises, workshops, and attendance logs.",
            stats: [
              { label: "Carry Marks", value: cmCount, color: "var(--success)" },
              { label: "Exercises", value: exCount },
              { label: "Graded", value: gradedNums.length },
            ],
            rightHtml: gradedNums.length ? `
              <div class="surface-card rounded-2xl px-3.5 py-2 flex items-center gap-2.5">
                ${svgRing(avgPct, 48, avgPct >= 75 ? "var(--success)" : avgPct >= 60 ? "var(--warning)" : "var(--primary)", "Graded average")}
                <div>
                  <div class="text-[9px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)]">Avg Score</div>
                  <div class="text-xs font-semibold">Across graded</div>
                </div>
              </div>` : "",
          })}

          <!-- i-Ma'luum CAM Showcase Cards -->
          <section class="space-y-3 reveal">
            <div class="flex items-center justify-between">
              <h3 class="font-display text-lg font-semibold">i-Ma'luum Carry Marks (CAM)</h3>
              <span class="gold-badge px-2.5 py-0.5 rounded-full text-[11px] font-mono">Official Portal</span>
            </div>
            ${camGroups.length ? `
              <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                ${camGroups.map(grp => {
                  const numMatch = String(grp.actual || "").match(/([\d.]+)/);
                  const maxMatch = String(grp.marking || "").match(/\/\s*([\d.]+)/);
                  const pct = numMatch ? (maxMatch && Number(maxMatch[1]) > 0 ? (Number(numMatch[1]) / Number(maxMatch[1])) * 100 : Number(numMatch[1])) : null;
                  const col = courseColor(grp.code);
                  return `
                    <div class="glow-card rounded-2xl p-5 space-y-3">
                      <div class="flex items-start justify-between gap-3">
                        <div class="flex items-start gap-3 min-w-0">
                          ${courseAvatar(grp.code, 40)}
                          <div class="space-y-1 min-w-0">
                            <span class="text-[10px] font-mono font-semibold" style="color:${col};">${esc(grp.code)}</span>
                            <h4 class="font-display text-sm font-semibold leading-snug">${esc(grp.title)}</h4>
                            <div class="text-[11px] font-mono text-[var(--muted-foreground)]">Sec ${esc(grp.section || "—")} &middot; ${esc(grp.credit || "—")}</div>
                          </div>
                        </div>
                        ${pct !== null ? svgRing(pct, 58, col, grp.actual) : `<div class="px-2.5 py-1 rounded-xl bg-[var(--secondary)] text-[11px] font-mono text-[var(--muted-foreground)]">${esc(grp.actual)}</div>`}
                      </div>
                      ${grp.items.length ? `
                        <div class="pt-2.5 border-t border-[var(--card-border)] space-y-1.5">
                          ${grp.items.map(it => `
                            <div class="flex items-center justify-between gap-2 text-[11px]">
                              <span class="text-[var(--muted-foreground)] truncate">${esc(it.item)}</span>
                              <span class="font-mono font-semibold shrink-0">${esc(it.actual)} <span class="text-[var(--muted-foreground)] font-normal">${esc(it.marking)}</span></span>
                            </div>
                          `).join("")}
                        </div>
                      ` : `<div class="pt-2 border-t border-[var(--card-border)] text-[11px] font-mono flex items-center justify-between"><span class="text-[var(--muted-foreground)]">Official CAM Total</span><span class="font-semibold">${esc(grp.actual)}</span></div>`}
                    </div>`;
                }).join("")}
              </div>
            ` : `<div class="surface-card rounded-2xl p-6 text-center text-xs text-[var(--muted-foreground)]">No official CAM entries recorded on i-Ma'luum yet.</div>`}
          </section>

          <!-- Editorial i-Ta'LeEm Gradebook Grouped by Course -->
          <section class="space-y-3 reveal">
            <div class="surface-card rounded-2xl px-5 py-4 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 class="font-display text-lg font-semibold">i-Ta'LeEm Gradebook (${gradeRows.length})</h3>
                <p class="text-xs text-[var(--muted-foreground)]">Grouped by course · distinguished via course plans &amp; assessment rubrics</p>
              </div>
              <div class="flex flex-wrap gap-1.5">
                ${[
                  { key: "all", label: `All (${allGradeRows.length})` },
                  { key: "carry_mark", label: `Carry Marks (${cmCount})` },
                  { key: "exercise", label: `Exercises / Attendance (${exCount})` },
                ].map(m => `
                  <button type="button" data-gk="${esc(m.key)}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer transition ${
                    gradeKindFilter === m.key
                      ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                      : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                  }">${esc(m.label)}</button>
                `).join("")}
              </div>
            </div>

            ${gCourseKeys.length ? gCourseKeys.map(code => {
              const items = gByCourse.get(code);
              const col = courseColor(code);
              return `
                <div class="surface-card cv-auto rounded-2xl overflow-hidden reveal">
                  <div class="px-5 py-3 border-b border-[var(--border)] flex items-center justify-between gap-2" style="border-left:4px solid ${col};">
                    <div class="flex items-center gap-3">
                      ${courseAvatar(code, 36)}
                      <div>
                        <div class="font-display text-sm font-semibold leading-tight">${esc(courseMeta(code).fullName)}</div>
                        <div class="text-[10px] font-mono text-[var(--muted-foreground)]">${esc(code)} &middot; ${items.length} item(s)</div>
                      </div>
                    </div>
                  </div>
                  <div class="divide-y divide-[var(--card-border)]">
                    ${items.map(g => {
                      const hasGrade = g.pct && g.pct !== "-";
                      const pctNum = parseFloat(g.pct);
                      const tone = !hasGrade ? "neutral" : pctNum >= 80 ? "success" : pctNum >= 60 ? "warning" : "error";
                      const kindBadge = g.kind === "carry_mark"
                        ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-mono font-semibold bg-[var(--success)]/12 text-[var(--success)] border border-[var(--success)]/30 shrink-0">Carry Mark</span>`
                        : `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-mono bg-[var(--secondary)] text-[var(--muted-foreground)] border border-[var(--border)] shrink-0">Exercise</span>`;
                      return `
                        <div class="px-5 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 row-hover">
                          <div class="min-w-0 flex items-center gap-2.5">
                            ${kindBadge}
                            <div class="min-w-0">
                              <div class="text-xs font-medium leading-snug">${esc(g.item)}</div>
                              <div class="text-[11px] font-mono text-[var(--muted-foreground)]">Grade: ${esc(g.grade || "—")}</div>
                            </div>
                          </div>
                          <div class="sm:w-52 shrink-0">${hasGrade ? scoreBar(pctNum, tone) : `<span class="text-[11px] font-mono text-[var(--muted-foreground)] sm:float-right">Not graded yet</span>`}</div>
                        </div>`;
                    }).join("")}
                  </div>
                </div>`;
            }).join("") : `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No grade items match the current filter.</div>`}
          </section>
        </div>
      `;
    }

    function renderAssignments() {
      const allA = DATA.assignments || [];
      const totalSubmitted = allA.filter(a => a.submitted).length;
      const totalPending = allA.length - totalSubmitted;
      const compPct = allA.length ? (totalSubmitted / allA.length) * 100 : 0;

      const courses = ["all", ...Array.from(new Set(allA.map(a => a.course))).sort()];
      const filtered = allA.filter(a => {
        if (assignmentFilter === "pending" && a.submitted) return false;
        if (assignmentFilter === "submitted" && !a.submitted) return false;
        if (assignmentCourseFilter !== "all" && a.course !== assignmentCourseFilter) return false;
        return matchQ(`${a.course} ${a.name} ${a.due} ${a.status}`);
      });

      const pendingList = filtered.filter(a => !a.submitted);
      const submittedList = filtered.filter(a => a.submitted);

      const renderCard = (a, isPending) => {
        const stripe = isPending ? "var(--accent)" : "var(--success)";
        return `
          <article class="glow-card rounded-2xl p-4 sm:p-5 flex flex-col justify-between gap-3" style="border-left:4px solid ${stripe};">
            <div class="space-y-2">
              <div class="flex flex-wrap items-center justify-between gap-2">
                ${coursePill(a.course)}
                <span class="px-2.5 py-0.5 rounded-full text-[10px] font-mono font-semibold border ${
                  isPending
                    ? "bg-[var(--warning)]/12 text-[var(--warning)] border-[var(--warning)]/30"
                    : "bg-[var(--success)]/12 text-[var(--success)] border-[var(--success)]/30"
                }">${esc(isPending ? (a.status || "Pending") : "Submitted")}</span>
              </div>
              <h4 class="font-display text-sm sm:text-base font-semibold leading-snug">${esc(a.name)}</h4>
            </div>
            <div class="pt-2.5 border-t border-[var(--card-border)] flex flex-wrap items-center justify-between gap-2">
              <span class="text-[11px] font-mono text-[var(--muted-foreground)] inline-flex items-center gap-1.5">
                <svg class="w-3.5 h-3.5" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></svg>
                ${esc(a.due || "No due date")}
              </span>
              ${a.url ? `<a href="${esc(a.url)}" target="_blank" rel="noreferrer" class="px-3 py-1 text-[11px] font-semibold rounded-xl transition ${isPending ? "bg-[var(--primary)] text-[var(--primary-foreground)] hover:opacity-90" : "border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] text-[var(--foreground)]"}">${isPending ? "Open in i-Ta'LeEm &#8599;" : "View &#8599;"}</a>` : ""}
            </div>
          </article>`;
      };

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Submission Desk · i-Ta'LeEm",
            title: `Assignments &amp; <span class="italic font-normal text-[var(--primary)]">Projects</span>`,
            subtitle: "Action items highlighted first so nothing slips past a deadline, separated cleanly from completed submissions.",
            stats: [
              { label: "Pending", value: totalPending, color: "var(--warning)" },
              { label: "Submitted", value: totalSubmitted, color: "var(--success)" },
            ],
            rightHtml: `
              <div class="surface-card rounded-2xl px-3.5 py-2 flex items-center gap-2.5">
                ${svgRing(compPct, 52, "var(--success)", "Completion")}
                <div>
                  <div class="text-[9px] font-mono uppercase tracking-[0.14em] text-[var(--muted-foreground)]">Completed</div>
                  <div class="text-xs font-mono font-semibold">${totalSubmitted} / ${allA.length}</div>
                </div>
              </div>`,
          })}

          <!-- Filter Strip -->
          <div class="surface-card rounded-2xl px-5 py-3.5 flex flex-col gap-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span class="text-xs font-mono text-[var(--muted-foreground)]">Showing <strong class="text-[var(--foreground)]">${filtered.length}</strong> task(s)</span>
              <div class="flex flex-wrap gap-1.5">
                ${["all", "pending", "submitted"].map(k => `
                  <button type="button" data-af="${k}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer capitalize transition ${
                    assignmentFilter === k
                      ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                      : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                  }">${k}</button>
                `).join("")}
              </div>
            </div>
            <div class="flex flex-wrap gap-1.5">
              ${courses.map(c => `
                <button type="button" data-ac="${esc(c)}" class="px-2.5 py-1 text-[11px] font-medium rounded-full border cursor-pointer transition ${
                  assignmentCourseFilter === c
                    ? "gold-badge font-semibold"
                    : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                }">${courseFilterLabel(c)}</button>
              `).join("")}
            </div>
          </div>

          ${pendingList.length ? `
            <section class="space-y-3 reveal">
              <div class="flex items-center gap-2">
                <span class="w-2 h-2 rounded-full bg-[var(--warning)] pulse-dot"></span>
                <h3 class="font-display text-base font-semibold">Action Needed — Pending (${pendingList.length})</h3>
              </div>
              <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
                ${pendingList.map(a => renderCard(a, true)).join("")}
              </div>
            </section>
          ` : ""}

          ${submittedList.length ? `
            <section class="space-y-3 reveal">
              <div class="flex items-center gap-2">
                <span class="w-2 h-2 rounded-full bg-[var(--success)]"></span>
                <h3 class="font-display text-base font-semibold">Completed — Submitted (${submittedList.length})</h3>
              </div>
              <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3.5">
                ${submittedList.map(a => renderCard(a, false)).join("")}
              </div>
            </section>
          ` : ""}

          ${!filtered.length ? `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No assignments match the current filter.</div>` : ""}
        </div>
      `;
    }

    function renderAnnouncements() {
      const allAn = DATA.announcements || [];
      const courses = ["all", ...Array.from(new Set(allAn.map(a => a.course))).sort()];
      const filtered = allAn.filter(a => {
        if (announcementCourseFilter !== "all" && a.course !== announcementCourseFilter) return false;
        return matchQ(`${a.course} ${a.title} ${a.author} ${a.body}`);
      });

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Editorial Dispatch · Course Forums",
            title: `Course <span class="italic font-normal text-[var(--primary)]">Announcements</span>`,
            subtitle: "Faculty notices, exam reminders, and hidden forum deadlines formatted as readable dispatch cards.",
            stats: [
              { label: "Total Notices", value: allAn.length },
              { label: "Courses", value: courses.length - 1 },
            ],
          })}

          <div class="surface-card rounded-2xl px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <span class="text-xs font-mono text-[var(--muted-foreground)]"><strong class="text-[var(--foreground)]">${filtered.length}</strong> dispatch(es)</span>
            <div class="flex flex-wrap gap-1.5">
              ${courses.map(c => `
                <button type="button" data-anc="${esc(c)}" class="px-2.5 py-1 text-xs font-medium rounded-full border cursor-pointer transition ${
                  announcementCourseFilter === c
                    ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                    : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                }">${courseFilterLabel(c)}</button>
              `).join("")}
            </div>
          </div>

          <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
            ${filtered.map(a => {
              const db = dateBlock(a.date);
              const col = courseColor(a.course);
              const preview = String(a.body || "").replace(/\s+/g, " ").trim().slice(0, 170);
              return `
                <details class="glow-card rounded-2xl overflow-hidden group" style="border-left:4px solid ${col};">
                  <summary class="p-5 cursor-pointer list-none flex items-start gap-4">
                    <div class="w-12 shrink-0 text-center rounded-xl py-2 px-1 bg-[var(--secondary)]/65 border border-[var(--border)]">
                      <div class="font-display text-xl font-semibold leading-none" style="color:${col};">${esc(db.day)}</div>
                      <div class="font-mono text-[9px] tracking-widest text-[var(--muted-foreground)] mt-1">${esc(db.mon)}</div>
                    </div>
                    <div class="min-w-0 flex-1 space-y-1.5">
                      <div class="flex flex-wrap items-center justify-between gap-2">
                        ${coursePill(a.course)}
                        <span class="text-[11px] font-mono text-[var(--muted-foreground)] transition-transform group-open:rotate-180">&#9662;</span>
                      </div>
                      <h3 class="font-display text-base font-semibold leading-snug">${esc(a.title)}</h3>
                      <div class="text-[11px] text-[var(--muted-foreground)]">By <span class="font-medium text-[var(--foreground)]/80">${esc(a.author || "Lecturer")}</span>${db.year ? ` &middot; ${esc(a.date)}` : ""}</div>
                      ${preview ? `<p class="text-xs text-[var(--muted-foreground)] line-clamp-2 group-open:hidden pt-0.5">${esc(preview)}</p>` : ""}
                    </div>
                  </summary>
                  <div class="px-5 pb-4 pt-3 border-t border-[var(--card-border)] space-y-3">
                    <div class="text-xs leading-relaxed whitespace-pre-wrap text-[var(--foreground)]/90">${linkify(a.body || "")}</div>
                    ${a.url ? `<div class="flex justify-end"><a href="${esc(a.url)}" target="_blank" rel="noreferrer" class="px-3 py-1 text-[11px] font-semibold rounded-xl gold-badge hover:opacity-85 transition">Open Forum &#8599;</a></div>` : ""}
                  </div>
                </details>`;
            }).join("") || `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)] lg:col-span-2">No announcements found.</div>`}
          </div>
        </div>
      `;
    }

    function renderFiles() {
      const catMeta = [
        { key: "02_Lectures_and_Slides", label: "Lectures & Slides", color: "var(--primary)" },
        { key: "03_Assignments_and_Projects", label: "Assignments & Projects", color: "var(--accent)" },
        { key: "04_Other_Resources", label: "Other Course Materials", color: "#64748B" },
      ];
      const normCat = (raw) => {
        const s = String(raw || "");
        if (s === "02_Lectures_and_Slides" || s === "03_Assignments_and_Projects") return s;
        return "04_Other_Resources";
      };
      const allFiles = DATA.courseFiles || [];
      const courses = ["all", ...Array.from(new Set(allFiles.map(f => f.course_code))).sort()];
      const filtered = allFiles.filter(f => {
        if (fileCourseFilter !== "all" && f.course_code !== fileCourseFilter) return false;
        if (fileCategoryFilter !== "all" && normCat(f.category) !== fileCategoryFilter) return false;
        return matchQ(`${f.course_code} ${f.section_name} ${f.filename} ${prettyFileName(f.filename, f.course_code)} ${f.category}`);
      });
      const totalBytes = filtered.reduce((s, f) => s + (Number(f.size_bytes) || 0), 0);
      const indexedCount = allFiles.filter(f => Number(f.text_len) > 0).length;

      const sourceBadge = (url) => {
        const u = String(url || "");
        if (!u) return `<span class="text-[10px] font-mono text-[var(--muted-foreground)]">Local</span>`;
        if (u.startsWith("whatsapp://")) return `<span class="px-2 py-0.5 rounded-full text-[10px] font-mono emerald-badge">WhatsApp</span>`;
        if (u.startsWith("telegram://")) return `<span class="px-2 py-0.5 rounded-full text-[10px] font-mono gold-badge">Telegram</span>`;
        return `<a href="${esc(u)}" target="_blank" rel="noreferrer" class="px-2 py-0.5 rounded-full text-[10px] font-mono border border-[var(--border)] bg-[var(--card-solid)] text-[var(--link)] hover:border-[var(--primary)] transition">i-Ta'LeEm &#8599;</a>`;
      };

      const grouped = new Map();
      for (const f of filtered) {
        if (!grouped.has(f.course_code)) grouped.set(f.course_code, new Map());
        const cm = grouped.get(f.course_code);
        const ck = normCat(f.category);
        if (!cm.has(ck)) cm.set(ck, []);
        cm.get(ck).push(f);
      }
      const courseKeys = Array.from(grouped.keys()).sort();

      const bodyHtml = !courseKeys.length
        ? `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No files match the current filters.</div>`
        : courseKeys.map(code => {
            const cm = grouped.get(code);
            const col = courseColor(code);
            const cCount = Array.from(cm.values()).reduce((s, arr) => s + arr.length, 0);
            const cBytes = Array.from(cm.values()).flat().reduce((s, f) => s + (Number(f.size_bytes) || 0), 0);

            const sectionsHtml = catMeta
              .filter(m => cm.has(m.key) && cm.get(m.key).length > 0)
              .map(m => {
                const items = cm.get(m.key);
                return `
                  <div class="p-4 sm:p-5 border-t border-[var(--border)] space-y-3">
                    <div class="flex items-center justify-between gap-2">
                      <div class="flex items-center gap-2">
                        <span class="w-2.5 h-2.5 rounded-full" style="background:${m.color};"></span>
                        <h4 class="font-display text-sm font-semibold">${esc(m.label)}</h4>
                      </div>
                      <span class="text-[11px] font-mono text-[var(--muted-foreground)]">${items.length} file(s)</span>
                    </div>
                    <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
                      ${items.map(f => {
                        const href = fileHref(f.pdf_rel_path || f.rel_path);
                        const isPdf = String(f.pdf_rel_path || f.rel_path || "").toLowerCase().endsWith(".pdf");
                        const niceTitle = prettyFileName(f.filename, f.course_code);
                        return `
                          <article class="glow-card rounded-2xl p-4 flex flex-col justify-between gap-3">
                            <div class="space-y-2">
                              <div class="flex items-center justify-between gap-2">
                                ${extBadge(f.pdf_rel_path ? "file.pdf" : f.filename)}
                                ${sourceBadge(f.source_url)}
                              </div>
                              <div>
                                <a href="${esc(href)}" title="${esc(f.filename)}" ${isPdf ? `data-preview-pdf="${esc(href)}" data-preview-title="${esc(niceTitle)}"` : `target="_blank" rel="noreferrer"`} class="font-display text-sm font-semibold leading-snug hover:text-[var(--link)] hover:underline line-clamp-2">${esc(niceTitle)}</a>
                                <div class="text-[11px] text-[var(--muted-foreground)] truncate mt-0.5" title="${esc(f.section_name)}">${esc(prettySection(f.section_name))}</div>
                              </div>
                            </div>
                            <div class="pt-2.5 border-t border-[var(--card-border)] flex items-center justify-between gap-2">
                              <div class="text-[10px] font-mono text-[var(--muted-foreground)] tabular-nums">
                                ${fmtBytes(f.size_bytes)}${f.text_len > 0 ? ` · <span class="text-[var(--success)]">${Number(f.text_len).toLocaleString()}</span> ch` : ""}
                              </div>
                              ${isPdf
                                ? `<button type="button" data-preview-pdf="${esc(href)}" data-preview-title="${esc(niceTitle)}" class="px-2.5 py-1 text-[10px] font-semibold rounded-lg bg-[var(--primary)] text-[var(--primary-foreground)] hover:opacity-90 cursor-pointer transition shrink-0">Preview PDF</button>`
                                : `<a href="${esc(href)}" target="_blank" rel="noreferrer" class="px-2.5 py-1 text-[10px] font-semibold rounded-lg border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] shrink-0 transition">Open &#8599;</a>`}
                            </div>
                          </article>`;
                      }).join("")}
                    </div>
                  </div>`;
              }).join("");

            return `
              <section class="surface-card cv-auto rounded-3xl overflow-hidden reveal">
                <div class="px-5 py-4 flex flex-wrap items-center justify-between gap-3" style="border-left:4px solid ${col};">
                  <div class="flex items-center gap-3.5">
                    ${courseAvatar(code, 42)}
                    <div>
                      <div class="font-display text-base font-semibold leading-tight">${esc(courseMeta(code).fullName)}</div>
                      <div class="text-[11px] font-mono text-[var(--muted-foreground)] mt-0.5">${esc(code)} &middot; ${cCount} file(s) &middot; ${fmtBytes(cBytes)}</div>
                    </div>
                  </div>
                </div>
                ${sectionsHtml}
              </section>`;
          }).join("");

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Document Vault · Local & Indexed",
            title: `Curated <span class="italic font-normal text-[var(--primary)]">Course Library</span>`,
            subtitle: "Lecture slides, assignments, and PDFs pulled from i-Ta'LeEm, Telegram, and WhatsApp—ready for instant inline preview.",
            stats: [
              { label: "Showing", value: filtered.length },
              { label: "Vault Size", value: fmtBytes(totalBytes) },
              { label: "PDF Indexed", value: indexedCount, color: "var(--success)" },
            ],
          })}

          <section class="surface-card rounded-2xl px-5 py-4 flex flex-col gap-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex flex-wrap gap-1.5">
                ${[{ key: "all", label: "All Types" }, ...catMeta].map(m => `
                  <button type="button" data-fcat="${esc(m.key)}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer transition ${
                    fileCategoryFilter === m.key
                      ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                      : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                  }">${esc(m.label)}</button>
                `).join("")}
              </div>
            </div>
            <div class="flex flex-wrap gap-1.5">
              ${courses.map(c => `
                <button type="button" data-cf="${esc(c)}" class="px-2.5 py-1 text-[11px] font-medium rounded-full border cursor-pointer transition ${
                  fileCourseFilter === c
                    ? "gold-badge font-semibold"
                    : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                }">${courseFilterLabel(c)}</button>
              `).join("")}
            </div>
          </section>
          ${bodyHtml}
        </div>
      `;
    }

    function renderMessages() {
      const allM = DATA.messages || [];
      const waCount = allM.filter(m => m.source === "whatsapp").length;
      const tgCount = allM.filter(m => m.source === "telegram").length;
      const chats = ["all", ...Array.from(new Set(allM.map(m => m.chat_name))).sort()];
      const filtered = allM.filter(m => {
        if (messageSourceFilter !== "all" && m.source !== messageSourceFilter) return false;
        if (messageChatFilter !== "all" && m.chat_name !== messageChatFilter) return false;
        return matchQ(`${m.source} ${m.chat_name} ${m.sender} ${m.text}`);
      });

      // Group messages under editorial date dividers
      const dayGroups = [];
      let curDay = null;
      for (const m of filtered) {
        const label = formatIsoDay(m.ts);
        if (!curDay || curDay.label !== label) {
          curDay = { label, items: [] };
          dayGroups.push(curDay);
        }
        curDay.items.push(m);
      }

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Live Wire · Academic Groups Only",
            title: `Academic <span class="italic font-normal text-[var(--primary)]">Message Feed</span>`,
            subtitle: "Strictly whitelisted university WhatsApp and Telegram channels, grouped chronologically with personal DMs kept out.",
            stats: [
              { label: "Total", value: allM.length },
              { label: "WhatsApp", value: waCount, color: "var(--success)" },
              { label: "Telegram", value: tgCount, color: "var(--accent)" },
            ],
          })}

          <section class="surface-card rounded-2xl px-5 py-4 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span class="text-xs font-mono text-[var(--muted-foreground)]"><strong class="text-[var(--foreground)]">${filtered.length}</strong> message(s)</span>
              <div class="flex gap-1.5">
                ${["all", "whatsapp", "telegram"].map(s => `
                  <button type="button" data-ms="${s}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer capitalize transition ${
                    messageSourceFilter === s
                      ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                      : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                  }">${s}</button>
                `).join("")}
              </div>
            </div>
            <div class="flex flex-wrap gap-1.5">
              ${chats.map(c => `
                <button type="button" data-mc="${esc(c)}" class="px-2.5 py-1 text-[11px] font-medium rounded-full border cursor-pointer transition ${
                  messageChatFilter === c
                    ? "gold-badge font-semibold"
                    : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                }">${c === "all" ? "All Groups" : esc(c === "SELF_DROPZONE" ? "WhatsApp Drop Zone" : c)}</button>
              `).join("")}
            </div>
          </section>

          <div class="space-y-5">
            ${dayGroups.length ? dayGroups.map(dg => `
              <section class="cv-auto space-y-2.5 reveal">
                <div class="flex items-center gap-3">
                  <span class="px-3 py-1 rounded-full text-[10px] font-mono uppercase tracking-[0.14em] gold-badge font-semibold shrink-0">${esc(dg.label)}</span>
                  <div class="h-px flex-1 bg-[var(--border)]"></div>
                </div>
                <div class="space-y-2.5">
                  ${dg.items.map(m => {
                    const isWa = m.source === "whatsapp";
                    const avCol = isWa ? "#15803D" : "#B8892D";
                    const displayChat = m.chat_name === "SELF_DROPZONE" ? "WhatsApp Drop Zone" : m.chat_name;
                    return `
                      <article class="glow-card rounded-2xl p-4 flex items-start gap-3.5">
                        ${initialsAvatar(m.sender || displayChat, avCol)}
                        <div class="min-w-0 flex-1 space-y-1.5">
                          <div class="flex flex-wrap items-center justify-between gap-2">
                            <div class="flex flex-wrap items-center gap-2">
                              <span class="px-2 py-0.5 text-[10px] font-mono uppercase rounded-full ${isWa ? "emerald-badge" : "gold-badge"}">${esc(m.source)}</span>
                              <span class="text-xs font-semibold">${esc(displayChat)}</span>
                              ${m.sender ? `<span class="text-[11px] text-[var(--muted-foreground)]">&middot; ${esc(m.sender)}</span>` : ""}
                            </div>
                            <span class="text-[10px] font-mono text-[var(--muted-foreground)]">${esc(fmtDateTime(m.ts))}</span>
                          </div>
                          <div class="text-xs leading-relaxed whitespace-pre-wrap text-[var(--foreground)]/90">${linkify(m.text)}</div>
                        </div>
                      </article>`;
                  }).join("")}
                </div>
              </section>
            `).join("") : `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No messages match the current filter.</div>`}
          </div>
        </div>
      `;
    }

    function renderLinks() {
      const catLabels = {
        all: "All Types",
        project_files: "Project & Drive",
        docs: "Docs / Word",
        slides_sheets: "Slides & Sheets",
        forms: "Forms & Surveys",
        meetings: "Meetings",
        other: "Other Links",
      };
      const allLinks = DATA.links || [];
      const courses = ["all", ...Array.from(new Set(allLinks.map(l => l.course || "GENERAL"))).sort()];
      const cats = ["all", ...Array.from(new Set(allLinks.map(l => l.category || "other")))];
      const filtered = allLinks.filter(l => {
        if (linkCategoryFilter !== "all" && (l.category || "other") !== linkCategoryFilter) return false;
        if (linkCourseFilter !== "all" && (l.course || "GENERAL") !== linkCourseFilter) return false;
        return matchQ(`${l.label} ${l.url} ${l.course} ${l.group} ${l.sender} ${l.context} ${l.source}`);
      });

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Resource Atlas · Extracted Automatically",
            title: `Shared <span class="italic font-normal text-[var(--primary)]">Links &amp; Drives</span>`,
            subtitle: "Every Google Drive folder, Canva deck, survey form, OneDrive file, and meeting link captured across your academic groups.",
            stats: [
              { label: "Captured", value: allLinks.length },
              { label: "Categories", value: Math.max(0, cats.length - 1) },
              { label: "Courses", value: Math.max(0, courses.length - 1) },
            ],
          })}

          <section class="surface-card rounded-2xl px-5 py-4 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span class="text-xs font-mono text-[var(--muted-foreground)]"><strong class="text-[var(--foreground)]">${filtered.length}</strong> resource(s)</span>
              <div class="flex flex-wrap gap-1.5">
                ${cats.map(cat => `
                  <button type="button" data-lc="${esc(cat)}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer transition ${
                    linkCategoryFilter === cat
                      ? "bg-[var(--primary)] text-[var(--primary-foreground)] border-[var(--primary)] shadow-sm"
                      : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                  }">${esc(catLabels[cat] || cat)}</button>
                `).join("")}
              </div>
            </div>
            <div class="flex flex-wrap gap-1.5">
              ${courses.map(c => `
                <button type="button" data-lcourse="${esc(c)}" class="px-2.5 py-1 text-[11px] font-medium rounded-full border cursor-pointer transition ${
                  linkCourseFilter === c
                    ? "gold-badge font-semibold"
                    : "bg-[var(--card-solid)] text-[var(--muted-foreground)] border-[var(--border)] hover:text-[var(--foreground)]"
                }">${courseFilterLabel(c)}</button>
              `).join("")}
            </div>
          </section>

          <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
            ${filtered.map(l => {
              const svc = linkServiceBadge(l.url, l.category);
              return `
                <a href="${esc(l.url)}" target="_blank" rel="noopener noreferrer" class="glow-card rounded-2xl p-5 flex flex-col justify-between gap-3">
                  <div class="space-y-2.5">
                    <div class="flex items-center justify-between gap-2">
                      <span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl text-[10px] font-mono font-semibold border" style="color:${svc.color};background:${svc.color}14;border-color:${svc.color}38;">
                        ${svc.icon}${esc(svc.name)}
                      </span>
                      ${coursePill(l.course || "GENERAL")}
                    </div>
                    <div class="font-display text-sm font-semibold text-[var(--foreground)] leading-snug flex items-start justify-between gap-2">
                      <span class="line-clamp-2">${esc(l.label || l.url)}</span>
                      <span class="text-[var(--link)] shrink-0 mt-0.5">&#8599;</span>
                    </div>
                    ${l.context ? `<p class="text-[11px] text-[var(--muted-foreground)] line-clamp-2 leading-relaxed">${esc(l.context)}</p>` : ""}
                  </div>
                  <div class="pt-2.5 border-t border-[var(--card-border)] flex items-center justify-between gap-2 text-[10px] font-mono text-[var(--muted-foreground)]">
                    <span class="truncate">${esc(l.group)}${l.sender ? " · " + esc(l.sender) : ""}</span>
                    <span class="px-1.5 py-0.5 rounded-full uppercase ${l.source === "whatsapp" ? "emerald-badge" : "gold-badge"} shrink-0">${esc(l.source)}</span>
                  </div>
                </a>`;
            }).join("") || `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)] md:col-span-2 lg:col-span-3">No shared links match the current filter.</div>`}
          </div>
        </div>
      `;
    }

    function renderNlmStudioHtml(items, loading) {
      if (loading) return `<div class="py-6 text-center text-xs text-[var(--muted-foreground)]">Loading live NotebookLM Studio artifacts...</div>`;
      if (!items || !items.length) return `<div class="py-6 text-center text-xs text-[var(--muted-foreground)]">No Studio artifacts yet for this notebook. Use the command bar below to generate one.</div>`;
      return `
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          ${items.map(it => {
            const type = String(it.type || it.artifact_type || "item").toLowerCase();
            const label = it.title || it.download_filename || it.id || "Untitled";
            const href = it.artifact_url || it.url || "";
            const isDone = it.status === "completed";
            const isRun = it.status === "queued" || it.status === "in_progress";
            const dotCls = isDone ? "bg-[var(--success)]" : isRun ? "bg-[var(--warning)] pulse-dot" : "bg-[var(--muted-foreground)]";
            const typeLabel = type === "site" ? "Interactive Site" : type;
            return `
              <div class="glow-card rounded-2xl p-4 flex flex-col justify-between gap-3">
                <div class="space-y-1.5">
                  <div class="flex items-center justify-between gap-2">
                    <span class="gold-badge px-2 py-0.5 rounded-full text-[9px] font-mono uppercase tracking-wider font-semibold">${esc(typeLabel)}</span>
                    <span class="inline-flex items-center gap-1.5 text-[10px] font-mono text-[var(--muted-foreground)]">
                      <span class="w-1.5 h-1.5 rounded-full ${dotCls}"></span>${esc(it.status || "ready")}
                    </span>
                  </div>
                  <div class="font-display text-sm font-semibold leading-snug line-clamp-2">${esc(label)}</div>
                </div>
                ${href
                  ? `<a href="${esc(href)}" target="_blank" rel="noopener noreferrer" class="magnetic-btn btn-primary-solid w-full text-center px-3 py-1.5 rounded-xl text-[11px] font-semibold transition">Launch ${type === "site" ? "Site" : "Artifact"} &#8599;</a>`
                  : `<div class="text-center px-3 py-1.5 rounded-xl text-[11px] font-mono bg-[var(--secondary)]/60 text-[var(--muted-foreground)]">${isRun ? "Generating in cloud (2–5 min)..." : "Pending link"}</div>`}
              </div>`;
          }).join("")}
        </div>`;
    }

    async function loadNlmStudio(code, force = false) {
      if (window.location.protocol === "file:") return;
      if (!force && (nlmStudioCache[code] || nlmStudioLoading[code])) return;
      nlmStudioLoading[code] = true;
      const box = document.getElementById("nlmStudioBox");
      if (box && code === nlmActiveCourse) box.innerHTML = renderNlmStudioHtml([], true);
      try {
        const studioUrl = "/api/nlm/studio?course=" + encodeURIComponent(code) + (force ? "&force=1" : "");
        const res = await fetch(studioUrl);
        const data = await res.json();
        if (!res.ok || data.error) throw new Error(data.error || ("HTTP " + res.status));
        nlmStudioCache[code] = data.artifacts || [];
        if (code === nlmActiveCourse) {
          const arts = nlmStudioCache[code] || [];
          const curBox = document.getElementById("nlmStudioBox");
          if (curBox) curBox.innerHTML = renderNlmStudioHtml(arts, false);
          const siteStat = document.getElementById("nlmSiteCountStat");
          if (siteStat) siteStat.textContent = String(arts.filter(a => String(a.type || a.artifact_type || "").toLowerCase() === "site").length);
          const artLbl = document.getElementById("nlmArtCountLabel");
          if (artLbl) artLbl.textContent = arts.length ? `${arts.length} artifact(s)` : "";
        }
      } catch (err) {
        if (code === nlmActiveCourse) {
          const curBox = document.getElementById("nlmStudioBox");
          if (curBox) curBox.innerHTML = `<span class="text-[var(--error)]">Error loading Studio: ${esc(err.message)}</span>`;
        }
      } finally {
        nlmStudioLoading[code] = false;
      }
    }

    function renderNotebooks() {
      const entries = Object.entries(DATA.notebooks || {})
        .filter(([code, info]) => matchQ(`${code} ${info.title} ${info.style}`));
      if (!entries.length) {
        return `<div class="surface-card rounded-2xl p-8 text-center text-sm text-[var(--muted-foreground)]">No NotebookLM notebooks found in <code>notebooklm_map.json</code>.</div>`;
      }
      const isLive = window.location.protocol !== "file:";
      const selected = nlmActiveCourse && (DATA.notebooks || {})[nlmActiveCourse] ? nlmActiveCourse : entries[0][0];
      nlmActiveCourse = selected;
      const selInfo = (DATA.notebooks || {})[selected] || {};
      const msgs = nlmChatHistory[selected] || [];
      const cachedArts = nlmStudioCache[selected] || [];
      const starters = ["Summarize the most important exam concepts", "Explain the hardest topic like I'm 5", "Give me 5 likely exam questions with answers"];

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "AI Study Atelier · Powered by NotebookLM",
            title: `Interactive <span class="italic font-normal text-[var(--primary)]">Study Notebooks</span>`,
            subtitle: "Launch ELI5 interactive websites, generate quizzes or flashcards, and chat directly with your course PDFs—without leaving this hub.",
            stats: [
              { label: "Notebooks", value: Object.keys(DATA.notebooks || {}).length },
              { label: "Active", value: selected, color: "var(--accent)" },
              { label: "Loaded Sites", id: "nlmSiteCountStat", value: cachedArts.filter(a => String(a.type || a.artifact_type || "").toLowerCase() === "site").length || "—", color: "var(--success)" },
            ],
          })}

          <div class="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
            <!-- Left Course Rail -->
            <aside class="lg:col-span-4 space-y-2.5">
              ${entries.map(([code, info]) => {
                const active = selected === code;
                const col = courseColor(code);
                return `
                  <div class="glow-card rounded-2xl p-4 space-y-2.5 ${active ? "tilt-card ring-2 ring-[var(--primary)]/50" : ""}" style="${active ? `border-left:4px solid ${col};` : ""}">
                    <div class="flex items-start gap-3">
                      ${courseAvatar(code, 38)}
                      <div class="min-w-0 flex-1 space-y-0.5">
                        <span class="text-[10px] font-mono font-semibold" style="color:${col};">${esc(code)}</span>
                        <h3 class="font-display text-sm font-semibold leading-snug">${esc(info.title || code)}</h3>
                        <p class="text-[11px] text-[var(--muted-foreground)]">${esc(info.style || "")}</p>
                      </div>
                    </div>
                    <div class="flex gap-2">
                      <button type="button" data-nlm-pick="${esc(code)}" class="flex-1 px-3 py-1.5 text-xs font-semibold rounded-xl cursor-pointer transition border ${
                        active
                          ? "btn-primary-solid"
                          : "bg-[var(--card-solid)] text-[var(--foreground)] border-[var(--border)] hover:bg-[var(--secondary)]"
                      }">${active ? "Selected" : "Open Atelier"}</button>
                      <a href="${esc(info.url)}" target="_blank" rel="noopener noreferrer"
                         class="px-2.5 py-1.5 text-xs font-medium rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] transition" title="Open in NotebookLM">&#8599;</a>
                    </div>
                  </div>`;
              }).join("")}
            </aside>

            <!-- Right Atelier Canvas -->
            <section class="lg:col-span-8 surface-card rounded-3xl overflow-hidden">
              <div class="px-5 py-4 border-b border-[var(--border)] flex flex-wrap items-center justify-between gap-2">
                <div class="flex items-center gap-2.5 min-w-0">
                  ${coursePill(selected)}
                  <h2 class="font-display text-base font-semibold truncate">${esc(selInfo.title || selected)}</h2>
                </div>
                <button id="nlmLoadStudioBtn" type="button" data-nlm-studio="${esc(selected)}" class="px-3 py-1.5 text-xs font-medium rounded-full border border-[var(--border)] bg-[var(--card-solid)] hover:bg-[var(--secondary)] cursor-pointer transition">Refresh Studio</button>
              </div>

              ${!isLive ? `<div class="px-5 py-3 text-xs text-[var(--warning)] border-b border-[var(--border)]">Live chat &amp; Studio creation need the local server: run <code class="font-mono">python app.py --serve</code> (<code>http://127.0.0.1:8765</code>).</div>` : ""}

              <!-- Studio Site Gallery -->
              <div class="p-5 border-b border-[var(--border)] space-y-3">
                <div class="flex items-center justify-between">
                  <span class="text-[10px] font-mono uppercase tracking-[0.16em] text-[var(--accent)] font-semibold">Interactive Studio Gallery</span>
                  <span id="nlmArtCountLabel" class="text-[11px] font-mono text-[var(--muted-foreground)]">${cachedArts.length ? `${cachedArts.length} artifact(s)` : ""}</span>
                </div>
                <div id="nlmStudioBox">
                  ${nlmStudioCache[selected] ? renderNlmStudioHtml(nlmStudioCache[selected], false) : renderNlmStudioHtml([], Boolean(nlmStudioLoading[selected]))}
                </div>
              </div>

              <!-- 1-Click Studio Command Bar -->
              <form id="nlmCreateForm" class="px-5 py-3.5 border-b border-[var(--border)] bg-[var(--secondary)]/40 flex flex-wrap items-center gap-2">
                <span class="text-[10px] font-mono uppercase tracking-[0.14em] text-[var(--accent)] font-semibold mr-1">Create:</span>
                <select id="nlmCreateType" class="px-2.5 py-1.5 text-xs rounded-xl border border-[var(--border)] bg-[var(--card-solid)] text-[var(--foreground)] focus:outline-none">
                  <option value="quiz">Quiz (5 Qs)</option>
                  <option value="flashcards">Flashcards</option>
                  <option value="report">Study Guide</option>
                  <option value="site">ELI5 Interactive Site</option>
                </select>
                <input id="nlmCreatePrompt" type="text" placeholder="Focus prompt (e.g. Chapter 4 summary)..."
                       class="flex-1 min-w-[180px] px-3 py-1.5 text-xs rounded-xl border border-[var(--border)] bg-[var(--card-solid)] text-[var(--foreground)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35" />
                <button id="nlmCreateBtn" type="submit" class="px-3.5 py-1.5 text-xs font-semibold rounded-xl gold-badge hover:opacity-85 cursor-pointer transition">Generate in Studio</button>
                <span id="nlmCreateMsg" class="text-[11px] font-mono text-[var(--muted-foreground)] w-full sm:w-auto"></span>
              </form>

              <!-- Embedded Chat Studio -->
              <div class="p-5 space-y-3">
                <div class="text-[10px] font-mono uppercase tracking-[0.16em] text-[var(--muted-foreground)] font-semibold">Direct Grounded Chat</div>
                <div id="nlmChatBox" class="space-y-2.5 max-h-[380px] overflow-y-auto pr-1">
                  ${msgs.length ? msgs.map(m => `
                    <div class="rounded-2xl px-4 py-3 text-xs leading-relaxed whitespace-pre-wrap ${
                      m.role === "user"
                        ? "bg-[var(--primary)]/12 text-[var(--foreground)] ml-8 sm:ml-14 border border-[var(--primary)]/25"
                        : "bg-[var(--secondary)]/65 text-[var(--foreground)] mr-8 sm:mr-14 border border-[var(--border)]"
                    }"><div class="text-[10px] font-mono font-semibold uppercase tracking-wider text-[var(--muted-foreground)] mb-1">${m.role === "user" ? "You" : "NotebookLM"}</div>${esc(m.text)}</div>
                  `).join("") : `
                    <div class="rounded-2xl p-4 bg-[var(--secondary)]/40 border border-[var(--border)] space-y-2.5">
                      <div class="text-xs text-[var(--muted-foreground)]">Ask <strong>${esc(selected)}</strong> anything grounded in your uploaded PDFs:</div>
                      <div class="flex flex-wrap gap-1.5">
                        ${starters.map(s => `<button type="button" data-nlm-starter="${esc(s)}" class="px-3 py-1.5 text-[11px] rounded-full border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--primary)] hover:bg-[var(--primary)]/8 cursor-pointer transition text-left">${esc(s)}</button>`).join("")}
                      </div>
                    </div>
                  `}
                </div>
                <form id="nlmChatForm" class="flex gap-2">
                  <input id="nlmChatInput" type="text" placeholder="Ask ${esc(selected)} NotebookLM directly..."
                         class="flex-1 px-3.5 py-2 text-xs rounded-xl border border-[var(--border)] bg-[var(--card-solid)] text-[var(--foreground)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35" />
                  <button id="nlmSendBtn" type="submit" class="px-4 py-2 text-xs font-semibold rounded-xl bg-[var(--primary)] hover:bg-[var(--primary-hover)] text-[var(--primary-foreground)] cursor-pointer transition">Ask</button>
                </form>
              </div>
            </section>
          </div>
        </div>
      `;
    }


    // =========================================================================
    // Sanctuary Isle v4 — Unified Monster-Legends Archipelago, Distinct Animal/Plant Rarity Perks, 4 Life Stages & Mortality
    const RARITY_META = {
      common:    { tier: 1, animalName: "Meadowborn",       treeName: "Wildbloom",    color: "#34D399", weight: 45, stars: 1, eggSec: 120,  seedSec: 90,
                   gamePerk: "+10% ★ Pet/Water & +15% faster T1 hatch", webPerk: "Luminous Scholar Crest (glowing nav aura)" },
      rare:      { tier: 2, animalName: "Moonkin",          treeName: "Sunroot",      color: "#38BDF8", weight: 30, stars: 2, eggSec: 600,  seedSec: 480,
                   gamePerk: "+20% Harvest ★ & Feed/Water discount (13★)", webPerk: "Priority Deadline Radar banner across tabs" },
      epic:      { tier: 3, animalName: "Apex Warden",      treeName: "Astral Flora", color: "#C084FC", weight: 18, stars: 3, eggSec: 1800, seedSec: 1200,
                   gamePerk: "1.25× Hatch/Grow speed & +25% Sprint XP", webPerk: "Aurora Sanctuary Sheen on dashboard cards" },
      legendary: { tier: 4, animalName: "Mythic Sovereign", treeName: "World Relic",  color: "#FBBF24", weight: 7,  stars: 4, eggSec: 3600, seedSec: 2700,
                   gamePerk: "+35% All ★/XP & Guardian Aura (-40% decay)", webPerk: "Royal Gilded Frame & Floating Mini-HUD" },
    };
    function rarityLabel(rarity, kind = "animal") {
      const m = RARITY_META[rarity] || RARITY_META.common;
      return kind === "tree" ? m.treeName : m.animalName;
    }

    // Unified Archipelago Coordinates (world-space px, clean spacing, zero overlap!)
    const BIOME_DEFS = [
      { id: "desert",     name: "Sunlit Desert Oasis",    short: "Oasis",      icon: "🏜️", cost: 120, wx: -315, wy: -185, maxAnimals: 3, maxTrees: 2, rateHr: 10, color: "#FBBF24",
        topA: "#e7c37c", topB: "#ca9748", edgeL: "#916431", edgeR: "#69451f", fence: "#b07d44", accent: "#fde68a" },
      { id: "celestial",  name: "Celestial Sacred Grove", short: "Celestial",  icon: "✨", cost: 680, wx: 0,    wy: -250, maxAnimals: 5, maxTrees: 3, rateHr: 36, color: "#C084FC",
        topA: "#5f489b", topB: "#34245e", edgeL: "#4a3869", edgeR: "#2d2140", fence: "#c084fc", accent: "#f5d0fe" },
      { id: "snow",       name: "Alpine Snow Peak",       short: "Snow Peak",  icon: "❄️", cost: 460, wx: 315,  wy: -185, maxAnimals: 4, maxTrees: 2, rateHr: 24, color: "#BAE6FD",
        topA: "#edf6fc", topB: "#c1d7e8", edgeL: "#5b7085", edgeR: "#3e4e5e", fence: "#735840", accent: "#e0f2fe" },
      { id: "bamboo",     name: "Bamboo Meadow",          short: "Bamboo",     icon: "🎋", cost: 0,   wx: -320, wy: 78,   maxAnimals: 3, maxTrees: 2, rateHr: 6,  color: "#34D399",
        topA: "#4ba96c", topB: "#2d7847", edgeL: "#6e4d30", edgeR: "#4e351f", fence: "#8e653c", accent: "#6ee7b7" },
      { id: "rainforest", name: "Emerald Rainforest",     short: "Rainforest", icon: "🌴", cost: 320, wx: 0,    wy: 195,  maxAnimals: 4, maxTrees: 3, rateHr: 20, color: "#10B981",
        topA: "#2f8e59", topB: "#1a5c38", edgeL: "#4f3b26", edgeR: "#38291a", fence: "#6b5034", accent: "#34d399" },
      { id: "pond",       name: "Lotus Koi Pond",         short: "Koi Pond",   icon: "🌊", cost: 200, wx: 320,  wy: 78,   maxAnimals: 4, maxTrees: 2, rateHr: 14, color: "#38BDF8",
        topA: "#3699bd", topB: "#1b627d", edgeL: "#3d5561", edgeR: "#2b3d47", fence: "#765d46", accent: "#7dd3fc" },
    ];
    const BIOME_BY_ID = Object.fromEntries(BIOME_DEFS.map(b => [b.id, b]));
    const WORLD_BRIDGES = [
      ["bamboo", "desert"], ["desert", "celestial"], ["celestial", "snow"],
      ["snow", "pond"], ["bamboo", "rainforest"], ["rainforest", "pond"], ["bamboo", "pond"],
    ];

    const GAME_CATALOG = [
      // Animals (8)
      { id: "red_panda",      name: "Red Panda",      kind: "animal", rarity: "common",    biome: "bamboo",     element: "Bamboo",      bonus: "+4% ★ Focus",    art: "/game-assets/red_panda.webp" },
      { id: "fennec_fox",     name: "Fennec Fox",     kind: "animal", rarity: "common",    biome: "desert",     element: "Sunlit",      bonus: "+3 XP Tasks",    art: "/game-assets/fennec_fox.webp" },
      { id: "barn_owl",       name: "Barn Owl",       kind: "animal", rarity: "rare",      biome: "snow",       element: "Starlight",   bonus: "+6% ★ Focus",    art: "/game-assets/barn_owl.webp" },
      { id: "golden_koi",     name: "Golden Koi",     kind: "animal", rarity: "rare",      biome: "pond",       element: "Lotus Pond",  bonus: "+6 XP Quests",   art: "/game-assets/golden_koi.webp" },
      { id: "snow_leopard",   name: "Snow Leopard",   kind: "animal", rarity: "epic",      biome: "snow",       element: "Alpine",      bonus: "+10% ★ Focus",   art: "/game-assets/snow_leopard.webp" },
      { id: "malayan_tapir",  name: "Malayan Tapir",  kind: "animal", rarity: "epic",      biome: "rainforest", element: "Rainforest",  bonus: "+10 XP Quests",  art: "/game-assets/malayan_tapir.webp" },
      { id: "malayan_tiger",  name: "Malayan Tiger",  kind: "animal", rarity: "legendary", biome: "rainforest", element: "Royal Grove", bonus: "+15% ★ Focus",   art: "/game-assets/malayan_tiger.webp" },
      { id: "celestial_stag", name: "Celestial Stag", kind: "animal", rarity: "legendary", biome: "celestial",  element: "Moon Glade",  bonus: "+18 XP Quests",  art: "/game-assets/celestial_stag.webp" },
      // Special Plants / Trees (4)
      { id: "sakura_tree",    name: "Sakura Tree",    kind: "tree",   rarity: "common",    biome: "bamboo",     element: "Blossom",     bonus: "+3% ★ Petting",  art: "/game-assets/sakura_tree.webp" },
      { id: "golden_banyan",  name: "Golden Banyan",  kind: "tree",   rarity: "rare",      biome: "desert",     element: "Lantern",     bonus: "+6% ★ Focus",    art: "/game-assets/golden_banyan.webp" },
      { id: "moon_willow",    name: "Moon Willow",    kind: "tree",   rarity: "epic",      biome: "pond",       element: "Starlight",   bonus: "+12 XP Focus",   art: "/game-assets/moon_willow.webp" },
      { id: "world_tree",     name: "World Tree",     kind: "tree",   rarity: "legendary", biome: "celestial",  element: "Aurora",      bonus: "+20% All ★/XP",  art: "/game-assets/world_tree.webp" },
    ];
    const GAME_BY_ID = Object.fromEntries(GAME_CATALOG.map(c => [c.id, c]));

    const GAME_MOODS = [
      { id: "dawn",   label: "Spring Dawn",  sky: ["#081813", "#123227"], orb: "#A7F3D0" },
      { id: "golden", label: "Golden Hour",  sky: ["#1a1109", "#3b2312"], orb: "#FDE68A" },
      { id: "night",  label: "Starry Night", sky: ["#050b12", "#102136"], orb: "#E2E8F0" },
      { id: "sakura", label: "Sakura Sky",   sky: ["#1c0f18", "#351a2b"], orb: "#FBCFE8" },
      { id: "rain",   label: "Cozy Rain",    sky: ["#08131a", "#132936"], orb: "#7DD3FC" },
    ];

    const GAME_RANKS = [
      { lv: 1, title: "Seedling" }, { lv: 2, title: "Keeper" }, { lv: 3, title: "Seeker" },
      { lv: 4, title: "Artisan" },  { lv: 5, title: "Warden" }, { lv: 6, title: "Sage" },
      { lv: 7, title: "Luminary" }, { lv: 8, title: "Archivist" }, { lv: 9, title: "Mystic" },
      { lv: 10, title: "Grand Scholar" },
    ];

    function gameLevelInfo(xp) {
      let lv = 1, need = 100, rem = Math.max(0, Number(xp) || 0);
      while (rem >= need && lv < 10) { rem -= need; lv += 1; need = Math.round(need * 1.35); }
      const rank = GAME_RANKS[Math.min(lv - 1, GAME_RANKS.length - 1)];
      return { lv, title: rank.title, cur: rem, need, pct: Math.min(100, Math.round((rem / Math.max(1, need)) * 100)) };
    }

    function cardXpNeeded(level) { return 30 + (Math.max(1, level) - 1) * 20; }
    // 4 Distinct Life Stages: 0=Baby (Lv1-2), 1=Middle Age (Lv3-5), 2=Adult (Lv6-8), 3=Old Age/Elder (Lv9-10)
    function lifeStageInfo(owned, kind = "animal") {
      if (owned?.status === "spirit") {
        return { idx: -1, label: "Spirit", cls: "stage-spirit", icon: "👻", scale: 0.92 };
      }
      const lv = owned?.level || 1;
      if (lv <= 2) return { idx: 0, label: kind === "tree" ? "Sprout" : "Baby",       cls: "stage-baby",  icon: "🐣", scale: 0.72 };
      if (lv <= 5) return { idx: 1, label: kind === "tree" ? "Sapling" : "Middle Age", cls: "stage-mid",  icon: "🌿", scale: 0.90 };
      if (lv <= 8) return { idx: 2, label: kind === "tree" ? "Full Bloom" : "Adult",   cls: "stage-adult", icon: "👑", scale: 1.08 };
      return            { idx: 3, label: kind === "tree" ? "Ancient" : "Elder",       cls: "stage-elder", icon: "✨", scale: 1.04 };
    }

    function formatDurationMMSS(sec) {
      sec = Math.max(0, Math.ceil(sec));
      const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60;
      if (h > 0) return `${h}:${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
      return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
    }

    // --- Active Rarity Perks (Both In-Game & Across Whole Website!) ---
    function getActivePerks(st) {
      const s = st || getGameState();
      const tiers = new Set();
      for (const [id, owned] of Object.entries(s.cards || {})) {
        if (owned?.status === "spirit") continue;
        const c = GAME_BY_ID[id];
        if (c) tiers.add(RARITY_META[c.rarity]?.tier || 1);
      }
      return {
        t1: tiers.has(1), t2: tiers.has(2), t3: tiers.has(3), t4: tiers.has(4),
        feedCost: tiers.has(2) ? 13 : 15,
        petMul: tiers.has(1) ? 1.10 : 1.0,
        harvestMul: tiers.has(2) ? 1.20 : 1.0,
        hatchSpeedMul: (tiers.has(3) ? 1.25 : 1.0) * (tiers.has(1) ? 1.05 : 1.0),
        sprintXpMul: tiers.has(3) ? 1.25 : 1.0,
        globalMul: tiers.has(4) ? 1.35 : 1.0,
        decayMul: tiers.has(4) ? 0.60 : 1.0,
      };
    }

    function applySanctuaryWebsitePerks() {
      const st = getGameState();
      const pk = getActivePerks(st);
      const html = document.documentElement;
      html.classList.toggle("perk-t1", pk.t1);
      html.classList.toggle("perk-t2", pk.t2);
      html.classList.toggle("perk-t3", pk.t3);
      html.classList.toggle("perk-t4", pk.t4);

      // Tier 2 Website Perk: Priority Deadline Radar on Overview, Exams & Assignments
      const oldRadar = document.getElementById("sanctuaryRadarBanner");
      if (oldRadar) oldRadar.remove();
      const panel = document.getElementById("panel");
      if (pk.t2 && panel && (activeTab === "overview" || activeTab === "exams" || activeTab === "assignments")) {
        const nextExam = (DATA.exams || [])[0];
        const nextAsgn = (DATA.assignments || []).find(a => !/submitted|graded|done/i.test(a.status || ""));
        if (nextExam || nextAsgn) {
          const banner = document.createElement("div");
          banner.id = "sanctuaryRadarBanner";
          banner.innerHTML = `
            <div class="flex flex-wrap items-center gap-2">
              <span class="px-2 py-0.5 rounded-full text-[10px] font-mono uppercase tracking-wider bg-sky-500/20 text-sky-300 border border-sky-400/40">Moonkin / Sunroot Perk</span>
              <span class="font-semibold">Deadline Radar:</span>
              ${nextExam ? `<span class="opacity-90">🎓 ${esc(nextExam.course || "")} Exam · ${esc(nextExam.dateText || nextExam.date || "Soon")}</span>` : ""}
              ${nextExam && nextAsgn ? `<span class="opacity-40">•</span>` : ""}
              ${nextAsgn ? `<span class="opacity-90">📌 ${esc(nextAsgn.title || "Task")} (${esc(nextAsgn.dueText || nextAsgn.due || "Due soon")})</span>` : ""}
            </div>
            <button type="button" id="radarGoGame" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-sky-500/15 border border-sky-400/40 text-sky-200 cursor-pointer">Open Sanctuary →</button>
          `;
          panel.prepend(banner);
          banner.querySelector("#radarGoGame")?.addEventListener("click", () => switchTab("game"));
        }
      }

      // Tier 4 Website Perk: Persistent Floating Sanctuary Mini-HUD on non-game tabs
      const oldHud = document.getElementById("sanctuaryMiniHud");
      if (oldHud) oldHud.remove();
      if (pk.t4 && activeTab !== "game") {
        const now = Date.now();
        const readyEggs = (st.eggs || []).filter(e => e.hatchAt <= now).length;
        const hungry = Object.entries(st.cards || {}).filter(([id, o]) => GAME_BY_ID[id]?.kind === "animal" && o.status !== "spirit" && (o.vitality ?? 100) < 40).length;
        const spirits = Object.entries(st.cards || {}).filter(([id, o]) => GAME_BY_ID[id]?.kind === "animal" && o.status === "spirit").length;
        const lv = gameLevelInfo(st.xp);
        const hud = document.createElement("div");
        hud.id = "sanctuaryMiniHud";
        hud.title = "Mythic Sovereign / World Relic Website Perk — Click to visit Sanctuary Isle";
        hud.innerHTML = `
          <span style="font-size:18px;">👑</span>
          <div style="line-height:1.25;">
            <div style="font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;color:#fbbf24;">Sanctuary Lv.${lv.lv} · ${st.stars}★</div>
            <div style="font-size:11px;opacity:.92;">${
              readyEggs > 0 ? `🥚 ${readyEggs} Egg Ready!` :
              spirits > 0 ? `👻 ${spirits} Spirit awaits` :
              hungry > 0 ? `🍖 ${hungry} Hungry` :
              gameFocus.running ? `⏱ Sprint ${formatDurationMMSS(gameFocus.remainSec)}` :
              `All creatures thriving ✨`
            }</div>
          </div>`;
        hud.addEventListener("click", () => switchTab("game"));
        document.body.appendChild(hud);
      }
    }

    // --- Custom Species-Patterned SVG Eggs ---
    function renderSpeciesEggSvg(cardId, size = 52, pct = 0) {
      const uid = `eg_${cardId}_${Math.round(size)}_${Math.random().toString(36).slice(2, 6)}`;
      const palettes = {
        red_panda:      { a: "#F59E6B", b: "#B43C18", c: "#FFF1DC", rim: "#34D399" },
        fennec_fox:     { a: "#FDE29A", b: "#C68029", c: "#FFF8E4", rim: "#FBBF24" },
        barn_owl:       { a: "#4F5D8C", b: "#181E38", c: "#E0E7FF", rim: "#38BDF8" },
        golden_koi:     { a: "#38BDF8", b: "#0B4F71", c: "#FDE047", rim: "#38BDF8" },
        snow_leopard:   { a: "#E6F1FA", b: "#7B93AC", c: "#2C3D50", rim: "#C084FC" },
        malayan_tapir:  { a: "#2B313B", b: "#111419", c: "#F3F4F6", rim: "#C084FC" },
        malayan_tiger:  { a: "#FBBF24", b: "#B45309", c: "#1F130A", rim: "#FBBF24" },
        celestial_stag: { a: "#7C3AED", b: "#1E1042", c: "#FDE68A", rim: "#FBBF24" },
      };
      const p = palettes[cardId] || palettes.red_panda;
      const pattern = {
        red_panda: `<path d="M12 36 Q32 28 52 36 L52 44 Q32 36 12 44 Z" fill="${p.c}" opacity="0.88"/><path d="M14 50 Q32 43 50 50 L50 57 Q32 50 14 57 Z" fill="#3B2114" opacity="0.72"/><path d="M22 20 Q28 14 34 20 Q29 24 22 20 Z" fill="#4ADE80"/><path d="M35 21 Q41 16 45 23 Q39 26 35 21 Z" fill="#22C55E"/>`,
        fennec_fox: `<path d="M14 40 Q24 26 34 38 T54 34" fill="none" stroke="${p.c}" stroke-width="4" stroke-linecap="round" opacity="0.85"/><path d="M12 52 Q26 42 40 53 T54 48" fill="none" stroke="#92400E" stroke-width="2.5" opacity="0.5"/><circle cx="24" cy="24" r="3" fill="${p.c}" opacity="0.8"/><circle cx="40" cy="22" r="2.2" fill="${p.c}" opacity="0.7"/>`,
        barn_owl: `<circle cx="24" cy="24" r="2.4" fill="${p.c}" opacity="0.85"/><circle cx="42" cy="28" r="1.8" fill="${p.c}" opacity="0.75"/><circle cx="21" cy="44" r="2.2" fill="${p.c}" opacity="0.7"/><path d="M34 27 A9 9 0 1 0 41 41 A7 7 0 1 1 34 27 Z" fill="#FDE68A"/>`,
        golden_koi: `<path d="M14 38 Q22 30 30 38 Q38 30 46 38 Q52 32 56 38" fill="none" stroke="${p.c}" stroke-width="3" opacity="0.9"/><path d="M10 48 Q19 40 28 48 Q37 40 46 48 Q53 42 58 48" fill="none" stroke="#F59E0B" stroke-width="2.8" opacity="0.88"/>`,
        snow_leopard: `<ellipse cx="23" cy="30" rx="5" ry="4" fill="none" stroke="${p.c}" stroke-width="2.4" opacity="0.72"/><ellipse cx="42" cy="34" rx="5.5" ry="4.5" fill="none" stroke="${p.c}" stroke-width="2.4" opacity="0.68"/><ellipse cx="29" cy="49" rx="6" ry="4.5" fill="none" stroke="${p.c}" stroke-width="2.4" opacity="0.65"/>`,
        malayan_tapir: `<path d="M9 31 Q32 22 55 31 L55 52 Q32 45 9 52 Z" fill="${p.c}" opacity="0.93"/><path d="M22 40 Q32 34 42 40" fill="none" stroke="#34D399" stroke-width="2.4" stroke-linecap="round"/><path d="M32 32 L32 44" stroke="#10B981" stroke-width="2" stroke-linecap="round"/>`,
        malayan_tiger: `<path d="M10 26 Q24 30 30 25 L26 32 Q18 35 10 31 Z" fill="${p.c}" opacity="0.9"/><path d="M54 28 Q40 33 34 27 L38 35 Q46 37 54 33 Z" fill="${p.c}" opacity="0.9"/><path d="M9 42 Q25 46 33 41 L29 48 Q19 50 9 46 Z" fill="${p.c}" opacity="0.88"/><path d="M55 44 Q39 48 31 44 L36 51 Q46 52 55 49 Z" fill="${p.c}" opacity="0.88"/>`,
        celestial_stag: `<path d="M20 26 L32 18 L44 26 L38 42 L26 42 Z" fill="none" stroke="${p.c}" stroke-width="1.8" opacity="0.85"/><circle cx="32" cy="18" r="2.6" fill="#FEF08A"/><circle cx="20" cy="26" r="2.1" fill="#FDE68A"/><circle cx="44" cy="26" r="2.1" fill="#FDE68A"/><path d="M27 52 L32 45 L37 52 L32 58 Z" fill="#FDE047" opacity="0.9"/>`,
      }[cardId] || "";
      const crack = pct >= 85
        ? `<path d="M22 34 L28 40 L24 46 L33 50 L31 58 M39 24 L35 31 L42 36" fill="none" stroke="#18120B" stroke-width="2.2" stroke-linejoin="round"/>`
        : pct >= 50 ? `<path d="M24 34 L30 39 L26 45" fill="none" stroke="#18120B" stroke-width="2" stroke-linejoin="round"/>` : "";
      return `<svg width="${size}" height="${Math.round(size * 1.12)}" viewBox="0 0 64 72" fill="none" xmlns="http://www.w3.org/2000/svg">
        <defs><radialGradient id="${uid}_g" cx="35%" cy="28%" r="72%"><stop offset="0%" stop-color="${p.a}"/><stop offset="100%" stop-color="${p.b}"/></radialGradient>
        <clipPath id="${uid}_c"><path d="M32 6 C18 6 10 26 10 42 C10 56 20 65 32 65 C44 65 54 56 54 42 C54 26 46 6 32 6 Z"/></clipPath></defs>
        <ellipse cx="32" cy="66" rx="18" ry="4" fill="rgba(0,0,0,0.34)"/>
        <path d="M32 6 C18 6 10 26 10 42 C10 56 20 65 32 65 C44 65 54 56 54 42 C54 26 46 6 32 6 Z" fill="url(#${uid}_g)"/>
        <g clip-path="url(#${uid}_c)">${pattern}${crack}</g>
        <path d="M32 6 C18 6 10 26 10 42 C10 56 20 65 32 65 C44 65 54 56 54 42 C54 26 46 6 32 6 Z" stroke="${p.rim}" stroke-width="2" stroke-opacity="0.72"/>
        <ellipse cx="23" cy="21" rx="4.8" ry="9" transform="rotate(-18 23 21)" fill="white" opacity="0.28"/>
      </svg>`;
    }

    // --- Custom Illustrated Botanical SVG Seeds ---
    function renderSpeciesSeedSvg(cardId, size = 52, pct = 0) {
      const uid = `sd_${cardId}_${Math.round(size)}_${Math.random().toString(36).slice(2, 6)}`;
      const sprout = pct >= 33 ? `<path d="M32 24 C32 14 23 11 16 14 C21 20 27 21 32 24 Z" fill="#4ADE80" stroke="#065F46" stroke-width="1.2"/><path d="M32 24 C32 14 41 11 48 14 C43 20 37 21 32 24 Z" fill="#22C55E" stroke="#065F46" stroke-width="1.2"/>` : "";
      const glow = pct >= 100 ? `<circle cx="32" cy="34" r="24" fill="url(#${uid}_au)" opacity="0.55"/>` : "";
      const art = {
        sakura_tree: `<defs><radialGradient id="${uid}_au" cx="50%" cy="50%" r="50%"><stop offset="0%" stop-color="#F9A8D4"/><stop offset="100%" stop-color="transparent"/></radialGradient><linearGradient id="${uid}_w" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#FCE7F3"/><stop offset="100%" stop-color="#F472B6"/></linearGradient><radialGradient id="${uid}_b" cx="38%" cy="30%" r="68%"><stop offset="0%" stop-color="#FBCFE8"/><stop offset="100%" stop-color="#9D174D"/></radialGradient></defs>${glow}<path d="M30 42 C10 38 7 18 18 14 C26 11 31 28 32 42 Z" fill="url(#${uid}_w)" stroke="#BE185D" stroke-width="1.2"/><path d="M34 42 C54 38 57 18 46 14 C38 11 33 28 32 42 Z" fill="url(#${uid}_w)" stroke="#BE185D" stroke-width="1.2"/><path d="M32 26 C22 30 19 46 32 58 C45 46 42 30 32 26 Z" fill="url(#${uid}_b)" stroke="#831843" stroke-width="1.4"/>${sprout}`,
        golden_banyan: `<defs><radialGradient id="${uid}_au" cx="50%" cy="50%" r="50%"><stop offset="0%" stop-color="#FBBF24"/><stop offset="100%" stop-color="transparent"/></radialGradient><radialGradient id="${uid}_b" cx="36%" cy="28%" r="72%"><stop offset="0%" stop-color="#FDE68A"/><stop offset="55%" stop-color="#D97706"/><stop offset="100%" stop-color="#78350F"/></radialGradient></defs>${glow}<path d="M22 46 Q18 56 21 62 M32 54 L32 63 M42 46 Q46 56 43 62" stroke="#D97706" stroke-width="2" stroke-linecap="round"/><path d="M18 30 Q32 16 46 30 Q40 34 32 32 Q24 34 18 30 Z" fill="#92400E" stroke="#FBBF24" stroke-width="1.3"/><path d="M32 24 C21 28 19 45 32 56 C45 45 43 28 32 24 Z" fill="url(#${uid}_b)" stroke="#78350F" stroke-width="1.4"/>${sprout}`,
        moon_willow: `<defs><radialGradient id="${uid}_au" cx="50%" cy="50%" r="50%"><stop offset="0%" stop-color="#7DD3FC"/><stop offset="100%" stop-color="transparent"/></radialGradient><radialGradient id="${uid}_b" cx="36%" cy="28%" r="72%"><stop offset="0%" stop-color="#E0F2FE"/><stop offset="50%" stop-color="#818CF8"/><stop offset="100%" stop-color="#312E81"/></radialGradient></defs>${glow}<path d="M17 24 Q10 42 15 58 M47 24 Q54 42 49 58" fill="none" stroke="#A5B4FC" stroke-width="2.2" stroke-linecap="round"/><path d="M32 20 C20 26 18 46 32 57 C46 46 44 26 32 20 Z" fill="url(#${uid}_b)" stroke="#C7D2FE" stroke-width="1.4"/><path d="M34 31 A8 8 0 1 0 39 45 A6 6 0 1 1 34 31 Z" fill="#FDE68A"/>${sprout}`,
        world_tree: `<defs><radialGradient id="${uid}_au" cx="50%" cy="50%" r="50%"><stop offset="0%" stop-color="#34D399"/><stop offset="100%" stop-color="transparent"/></radialGradient><linearGradient id="${uid}_b" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#A7F3D0"/><stop offset="48%" stop-color="#10B981"/><stop offset="100%" stop-color="#064E3B"/></linearGradient></defs>${glow}<polygon points="32,12 46,32 32,58 18,32" fill="url(#${uid}_b)" stroke="#FBBF24" stroke-width="1.8"/><path d="M24 34 L32 24 L40 34 L32 45 Z" fill="#FEF08A" opacity="0.88"/><circle cx="32" cy="10" r="3" fill="#FDE68A"/>${sprout}`,
      }[cardId] || "";
      return `<svg width="${size}" height="${Math.round(size * 1.12)}" viewBox="0 0 64 72" fill="none" xmlns="http://www.w3.org/2000/svg"><ellipse cx="32" cy="64" rx="16" ry="3.8" fill="rgba(0,0,0,0.34)"/>${art}</svg>`;
    }

    // --- State & Migration (v1/v2/v3 -> v4) ---
    function defaultV4State() {
      const now = Date.now();
      return {
        version: 4, stars: 320, xp: 140, streak: 1, focusMinutes: 0, lastFocusDay: "",
        sfx: true, mood: "dawn", focusBiome: "world",
        unlockedBiomes: ["bamboo"],
        eggTokens: 3, seedTokens: 2, lastHarvestAt: now, skipDecay: false,
        eggs: [{ uid: "egg_init_1", cardId: "fennec_fox", startedAt: now - 80000, hatchAt: now + 40000, totalSec: 120 }],
        seeds: [{ uid: "seed_init_1", cardId: "sakura_tree", startedAt: now - 55000, readyAt: now + 35000, totalSec: 90 }],
        cards: {
          red_panda:   { level: 1, xp: 20, count: 1, pettedAt: 0, vitality: 100, lastCareAt: now, status: "alive", legacy: 0 },
          sakura_tree: { level: 1, xp: 10, count: 1, pettedAt: 0, vitality: 100, lastCareAt: now, status: "alive", legacy: 0 },
        },
        placed: { bamboo: ["red_panda", "sakura_tree"] },
        completedQuests: [], customQuests: [],
      };
    }

    function migrateToV4(raw) {
      if (!raw || typeof raw !== "object") return defaultV4State();
      const now = Date.now();
      const b = defaultV4State();
      b.stars = Math.max(Number(raw.stars) || 320, 120);
      b.xp = Number(raw.xp) || 0;
      b.streak = Number(raw.streak) || 1;
      b.focusMinutes = Number(raw.focusMinutes) || 0;
      b.lastFocusDay = raw.lastFocusDay || "";
      b.sfx = raw.sfx !== false;
      b.mood = raw.mood || "dawn";
      b.focusBiome = "world";
      b.skipDecay = Boolean(raw.skipDecay);
      b.unlockedBiomes = Array.isArray(raw.unlockedBiomes) && raw.unlockedBiomes.length ? raw.unlockedBiomes : ["bamboo"];
      b.eggTokens = Number.isFinite(Number(raw.eggTokens)) ? Number(raw.eggTokens) : (Number(raw.freeSpins) || 3);
      b.seedTokens = Number.isFinite(Number(raw.seedTokens)) ? Number(raw.seedTokens) : 2;
      b.lastHarvestAt = Number(raw.lastHarvestAt) || now;
      b.eggs = Array.isArray(raw.eggs) ? raw.eggs : b.eggs;
      b.seeds = Array.isArray(raw.seeds) ? raw.seeds : b.seeds;
      b.completedQuests = Array.isArray(raw.completedQuests) ? raw.completedQuests : [];
      b.customQuests = Array.isArray(raw.customQuests) ? raw.customQuests : [];
      if (raw.cards && typeof raw.cards === "object") {
        b.cards = {};
        for (const [id, c] of Object.entries(raw.cards)) {
          b.cards[id] = {
            level: Number(c.level) || 1,
            xp: Number(c.xp) || 0,
            count: Number(c.count) || 1,
            pettedAt: Number(c.pettedAt) || 0,
            vitality: Number.isFinite(Number(c.vitality)) ? Number(c.vitality) : 100,
            lastCareAt: Number(c.lastCareAt) || now,
            status: c.status === "spirit" ? "spirit" : "alive",
            legacy: Number(c.legacy) || 0,
          };
        }
      }
      b.placed = raw.placed && typeof raw.placed === "object" ? raw.placed : { bamboo: [] };
      for (const id of Object.keys(b.cards)) {
        const c = GAME_BY_ID[id];
        if (!c) continue;
        if (b.unlockedBiomes.includes(c.biome)) {
          if (!b.placed[c.biome]) b.placed[c.biome] = [];
          if (!b.placed[c.biome].includes(id)) b.placed[c.biome].push(id);
        }
      }
      return b;
    }

    function tickAnimalVitality(st) {
      if (!st || st.skipDecay) return;
      const now = Date.now();
      const pk = getActivePerks(st);
      const drainPerHr = 3.5 * pk.decayMul;
      for (const [id, o] of Object.entries(st.cards || {})) {
        if (GAME_BY_ID[id]?.kind !== "animal" || o.status === "spirit") continue;
        const hrs = Math.max(0, (now - (o.lastCareAt || now)) / 3600000);
        if (hrs < 0.05) continue;
        o.vitality = Math.max(0, Math.round(((o.vitality ?? 100) - hrs * drainPerHr) * 10) / 10);
        o.lastCareAt = now;
        if (o.vitality <= 0) {
          o.vitality = 0;
          o.status = "spirit";
        }
      }
    }

    function getGameState() {
      if (!DATA.gameState || DATA.gameState.version !== 4) {
        DATA.gameState = migrateToV4(DATA.gameState);
      }
      tickAnimalVitality(DATA.gameState);
      return DATA.gameState;
    }

    let gameDeckFilter = "all";
    let gameRevealCard = null;
    let gameSaveTimer = null;
    let gameStopFn = null;
    let gameTimerInterval = null;
    let gameCamTarget = { x: 0, y: -26, zoom: 0.71 };
    let gameCamCtrl = null; // live handle for smooth focus glides without resetting canvas!
    let gameFocus = { running: false, totalSec: 25 * 60, remainSec: 25 * 60, interval: null };

    function saveGameState() {
      clearTimeout(gameSaveTimer);
      gameSaveTimer = setTimeout(() => {
        fetch("/api/game/state", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(getGameState()) }).catch(() => {});
      }, 220);
    }

    function playGameTone(freq = 523.25, dur = 0.14, type = "sine", vol = 0.08) {
      if (!getGameState().sfx) return;
      try {
        const AC = window.AudioContext || window.webkitAudioContext;
        if (!AC) return;
        const ctx = playGameTone._ctx || (playGameTone._ctx = new AC());
        if (ctx.state === "suspended") ctx.resume().catch(() => {});
        const o = ctx.createOscillator(), g = ctx.createGain();
        o.type = type; o.frequency.value = freq;
        g.gain.setValueAtTime(vol, ctx.currentTime);
        g.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + dur);
        o.connect(g); g.connect(ctx.destination);
        o.start(); o.stop(ctx.currentTime + dur);
      } catch {}
    }

    function showGameToast(msg) {
      document.getElementById("gameToastBar")?.remove();
      const el = document.createElement("div");
      el.id = "gameToastBar";
      el.className = "fixed bottom-5 right-5 z-[10000] px-4 py-2.5 rounded-2xl text-xs font-semibold shadow-2xl border border-emerald-400/50 bg-[#0b1f18]/95 text-emerald-50 backdrop-blur-md";
      el.textContent = msg;
      document.body.appendChild(el);
      setTimeout(() => el.remove(), 3100);
    }

    function boostAllTimers(minutes) {
      const ms = minutes * 60 * 1000;
      const st = getGameState();
      for (const e of st.eggs || []) if (e.hatchAt > Date.now()) e.hatchAt = Math.max(Date.now(), e.hatchAt - ms);
      for (const s of st.seeds || []) if (s.readyAt > Date.now()) s.readyAt = Math.max(Date.now(), s.readyAt - ms);
    }

    function gameAward(stars, xp, label, eggDelta = 0, seedDelta = 0, boostMin = 0) {
      const st = getGameState();
      const pk = getActivePerks(st);
      const adjStars = Math.round(stars * pk.globalMul);
      const adjXp = Math.round(xp * pk.globalMul);
      const prevLv = gameLevelInfo(st.xp).lv;
      st.stars = (st.stars || 0) + adjStars;
      st.xp = (st.xp || 0) + adjXp;
      if (eggDelta) st.eggTokens = (st.eggTokens || 0) + eggDelta;
      if (seedDelta) st.seedTokens = (st.seedTokens || 0) + seedDelta;
      if (boostMin) boostAllTimers(boostMin);
      const nextLv = gameLevelInfo(st.xp).lv;
      saveGameState();
      applySanctuaryWebsitePerks();
      playGameTone(nextLv > prevLv ? 784 : 587.3, nextLv > prevLv ? 0.28 : 0.16, "triangle", 0.1);
      if (nextLv > prevLv) showGameToast(`Level Up! Scholar Lv.${nextLv} ${gameLevelInfo(st.xp).title}!`);
      else if (label) showGameToast(label);
    }

    function rollSpeciesByKind(kind) {
      const pool = GAME_CATALOG.filter(c => c.kind === kind);
      let r = Math.random() * 100, rarity = "common";
      for (const [k, m] of Object.entries(RARITY_META)) { if ((r -= m.weight) <= 0) { rarity = k; break; } }
      const cands = pool.filter(c => c.rarity === rarity);
      return cands[Math.floor(Math.random() * cands.length)] || pool[0];
    }

    function pendingHarvestStars() {
      const st = getGameState();
      const pk = getActivePerks(st);
      const elapsedHr = Math.min(Math.max(0, (Date.now() - (st.lastHarvestAt || Date.now())) / 3600000), 12);
      const totalRate = (st.unlockedBiomes || ["bamboo"]).reduce((sum, bid) => sum + (BIOME_BY_ID[bid]?.rateHr || 0), 0);
      return Math.floor(totalRate * elapsedHr * pk.harvestMul);
    }

    function gamePendingQuests() {
      const done = new Set(getGameState().completedQuests || []);
      return (DATA.assignments || []).filter(a => !/submitted|graded|done/i.test(a.status || "")).slice(0, 6).map((a, idx) => ({
        id: `${a.course || "GEN"}::${a.title || idx}`.slice(0, 96),
        course: a.course || "COURSE", title: a.title || "Assignment", due: a.dueText || a.due || "Upcoming",
        done: done.has(`${a.course || "GEN"}::${a.title || idx}`.slice(0, 96)),
      }));
    }

    function renderMlCard(card, st, isReveal = false) {
      const rm = RARITY_META[card.rarity] || RARITY_META.common;
      const rName = rarityLabel(card.rarity, card.kind);
      const owned = st.cards?.[card.id];
      const biome = BIOME_BY_ID[card.biome];
      const biomeUnlocked = (st.unlockedBiomes || []).includes(card.biome);
      const isSpirit = owned?.status === "spirit";
      const pk = getActivePerks(st);
      const starsHtml = "★".repeat(rm.stars) + `<span class="opacity-25">${"★".repeat(Math.max(0, 3 - rm.stars))}</span>`;

      if (!owned && !isReveal) {
        return `
          <div class="ml-card rarity-${card.rarity} opacity-85 flex flex-col">
            <div class="relative aspect-square overflow-hidden bg-black/50 flex items-center justify-center">
              <img src="${esc(card.art)}" alt="Locked" class="w-full h-full object-cover opacity-20 grayscale blur-[2px]" loading="lazy" />
              <div class="absolute inset-0 flex flex-col items-center justify-center p-3 text-center">
                <div class="text-xl font-display font-semibold text-white/90">???</div>
                <div class="mt-1">${card.kind === "animal" ? renderSpeciesEggSvg(card.id, 42, 0) : renderSpeciesSeedSvg(card.id, 42, 0)}</div>
                <div class="text-[10px] font-mono text-white/75 mt-1">${card.kind === "animal" ? "Hatch Egg" : "Grow Seed"}</div>
              </div>
              <span class="absolute top-2 left-2 px-2 py-0.5 rounded-full text-[9px] font-bold uppercase tracking-wider text-black" style="background:${rm.color};">${rName}</span>
              <span class="absolute top-2 right-2 px-2 py-0.5 rounded-full text-[9px] font-mono uppercase bg-black/60 text-white/80">${card.kind}</span>
            </div>
            <div class="p-3 space-y-1 flex-1 flex flex-col">
              <div class="font-display font-semibold text-sm">Mystery ${card.kind === "animal" ? "Species" : "Plant"}</div>
              <div class="text-[11px] text-[var(--muted-foreground)]">${esc(card.bonus)}</div>
              <div class="mt-auto pt-2 text-[10px] font-mono text-[var(--muted-foreground)]">${biome?.icon || ""} ${esc(biome?.short || "")}</div>
            </div>
          </div>`;
      }

      const lvl = owned?.level || 1;
      const cxp = owned?.xp || 0;
      const need = cardXpNeeded(lvl);
      const pct = Math.min(100, Math.round((cxp / need) * 100));
      const vit = Math.round(owned?.vitality ?? 100);
      const stage = lifeStageInfo(owned, card.kind);
      const vitColor = vit < 20 ? "#fb7185" : vit < 45 ? "#fbbf24" : "#34d399";

      return `
        <div class="ml-card rarity-${card.rarity} flex flex-col ${isSpirit ? "opacity-90" : ""}">
          <div class="ml-holo relative aspect-square overflow-hidden bg-black/40">
            <img src="${esc(card.art)}" alt="${esc(card.name)}" class="w-full h-full object-cover ${isSpirit ? "grayscale opacity-65" : ""}" loading="${isReveal ? "eager" : "lazy"}" />
            <div class="absolute inset-x-0 bottom-0 h-16 bg-gradient-to-t from-black/85 via-black/35 to-transparent pointer-events-none"></div>
            <span class="absolute top-2 left-2 px-2 py-0.5 rounded-full text-[9px] font-bold uppercase tracking-wider text-black shadow" style="background:${rm.color};">${rName}</span>
            <span class="absolute top-2 right-2 px-2 py-0.5 rounded-full text-[9px] font-mono uppercase bg-black/65 text-white/90 border border-white/15">${card.kind === "tree" ? "PLANT" : "ANIMAL"}</span>
            <div class="absolute bottom-2 left-2.5 text-xs tracking-tight drop-shadow" style="color:#FDE047;">${starsHtml}${owned?.legacy ? `<span class="ml-1 text-[9px] font-mono text-amber-200">+${owned.legacy}L</span>` : ""}</div>
            <div class="absolute bottom-2 right-2.5 px-2 py-0.5 rounded-lg bg-black/75 border border-white/20 text-[10px] font-mono font-bold text-white">LV.${lvl}</div>
          </div>
          <div class="p-3 space-y-2 flex-1 flex flex-col">
            <div class="flex items-start justify-between gap-2">
              <div class="min-w-0">
                <div class="font-display font-semibold text-sm">${esc(card.name)}</div>
                <div class="flex flex-wrap items-center gap-1 mt-0.5">
                  <span class="stage-pill ${stage.cls}">${stage.icon} ${stage.label}</span>
                  <span class="text-[10px] text-[var(--muted-foreground)]">${esc(card.bonus)}</span>
                </div>
              </div>
              <span class="text-[10px] font-mono px-1.5 py-0.5 rounded-md border border-[var(--border)] bg-white/5 shrink-0">${biome?.icon || ""}</span>
            </div>
            <div class="space-y-1">
              <div class="h-1.5 rounded-full bg-white/10 overflow-hidden"><div class="h-full rounded-full" style="width:${pct}%;background:${rm.color};"></div></div>
              <div class="flex items-center justify-between text-[10px] font-mono text-[var(--muted-foreground)]">
                <span>${lvl >= 10 ? "MAX LV.10" : `${cxp}/${need} XP`}</span>
                <span>${isSpirit ? "Spirit Shrine" : esc(biome?.short || "")}</span>
              </div>
            </div>
            ${card.kind === "animal" && !isSpirit && !isReveal ? `
              <div class="space-y-0.5">
                <div class="flex items-center justify-between text-[9.5px] font-mono"><span class="text-[var(--muted-foreground)]">Vitality</span><span style="color:${vitColor};font-weight:700;">${vit}%</span></div>
                <div class="h-1 rounded-full bg-white/10 overflow-hidden"><div class="h-full rounded-full" style="width:${vit}%;background:${vitColor};"></div></div>
              </div>
            ` : ""}
            ${isReveal ? "" : isSpirit ? `
              <div class="mt-auto pt-1 flex gap-1.5">
                <button type="button" data-card-revive="${card.id}" class="flex-1 px-2 py-1.5 rounded-xl text-[10.5px] font-semibold border border-emerald-400/60 bg-emerald-500/15 text-emerald-200 cursor-pointer">💚 Revive 60★</button>
                <button type="button" data-card-reinc="${card.id}" class="flex-1 px-2 py-1.5 rounded-xl text-[10.5px] font-semibold border border-purple-400/60 bg-purple-500/15 text-purple-200 cursor-pointer">✨ Reborn 30★</button>
              </div>
            ` : `
              <div class="mt-auto pt-1 flex gap-1.5">
                <button type="button" data-card-feed="${card.id}" class="flex-1 px-2.5 py-1.5 rounded-xl text-[11px] font-semibold border border-[var(--border)] bg-[var(--card-solid)] hover:border-amber-400/60 cursor-pointer transition" ${lvl >= 10 && vit >= 100 ? "disabled" : ""}>
                  ${card.kind === "animal" ? `Feed ${pk.feedCost}★` : `Water ${pk.feedCost}★`}
                </button>
                <button type="button" data-card-visit="${card.id}" class="px-2.5 py-1.5 rounded-xl text-[11px] font-semibold cursor-pointer transition ${
                  biomeUnlocked ? "btn-primary-solid" : "border border-amber-400/45 text-amber-300 bg-amber-500/10"
                }">${biomeUnlocked ? "Focus" : "Unlock"}</button>
              </div>
            `}
          </div>
        </div>`;
    }

    function renderGame() {
      const st = getGameState();
      const lv = gameLevelInfo(st.xp);
      const pk = getActivePerks(st);
      const ownedCount = Object.keys(st.cards || {}).length;
      const unlockedSet = new Set(st.unlockedBiomes || ["bamboo"]);
      const harvestAmt = pendingHarvestStars();
      const hungryList = Object.entries(st.cards || {}).filter(([id, o]) => GAME_BY_ID[id]?.kind === "animal" && o.status !== "spirit" && (o.vitality ?? 100) < 75);
      const spiritCount = Object.entries(st.cards || {}).filter(([id, o]) => GAME_BY_ID[id]?.kind === "animal" && o.status === "spirit").length;
      const quests = gamePendingQuests();
      const now = Date.now();
      const deckCards = GAME_CATALOG.filter(c => {
        if (gameDeckFilter === "animal") return c.kind === "animal";
        if (gameDeckFilter === "tree") return c.kind === "tree";
        if (gameDeckFilter === "owned") return Boolean(st.cards?.[c.id]);
        if (gameDeckFilter === "spirit") return st.cards?.[c.id]?.status === "spirit";
        return true;
      });
      const timerPct = Math.max(0, Math.min(100, ((gameFocus.totalSec - gameFocus.remainSec) / Math.max(1, gameFocus.totalSec)) * 100));
      const eggSlots = st.eggs || [];
      const seedSlots = st.seeds || [];

      return `
        <div class="space-y-5">
          <!-- Hero Stats Banner -->
          <section class="surface-card rounded-3xl p-5 md:p-6 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
            <div class="space-y-1.5">
              <div class="inline-flex items-center gap-2 px-2.5 py-1 rounded-full text-[10px] font-mono uppercase tracking-[0.16em] border border-amber-400/40 bg-amber-500/10 text-amber-300">
                Sanctuary Isle v4 · Unified World, 4 Life Stages &amp; Website Perks
              </div>
              <h2 class="font-display text-2xl md:text-3xl font-semibold">Scholar <span class="text-emerald-400">Lv.${lv.lv}</span> ${esc(lv.title)}</h2>
              <p class="text-xs text-[var(--muted-foreground)] max-w-2xl">ONE living Monster-Legends archipelago where every animal &amp; plant thrives simultaneously across <strong>Baby · Middle Age · Adult · Elder</strong> — unlocking real perks inside the game and across your whole IIUM dashboard.</p>
              <div class="flex items-center gap-3 pt-1 max-w-md">
                <div class="h-2 flex-1 rounded-full bg-white/10 overflow-hidden"><div class="h-full rounded-full bg-gradient-to-r from-emerald-400 to-amber-300" style="width:${lv.pct}%;"></div></div>
                <span class="text-[11px] font-mono text-[var(--muted-foreground)]">${lv.cur}/${lv.need} XP</span>
              </div>
            </div>
            <div class="grid grid-cols-2 sm:grid-cols-4 gap-2.5 shrink-0">
              <div class="rounded-2xl border border-[var(--border)] bg-black/25 px-3.5 py-2.5"><div class="text-[10px] font-mono uppercase text-[var(--muted-foreground)]">Starlight</div><div class="text-lg font-display font-semibold text-amber-300">${st.stars} ★</div></div>
              <div class="rounded-2xl border border-[var(--border)] bg-black/25 px-3.5 py-2.5"><div class="text-[10px] font-mono uppercase text-[var(--muted-foreground)]">Egg / Seed</div><div class="text-lg font-display font-semibold text-purple-300">${st.eggTokens || 0} / ${st.seedTokens || 0}</div></div>
              <div class="rounded-2xl border border-[var(--border)] bg-black/25 px-3.5 py-2.5"><div class="text-[10px] font-mono uppercase text-[var(--muted-foreground)]">Lands</div><div class="text-lg font-display font-semibold text-sky-300">${unlockedSet.size}/${BIOME_DEFS.length}</div></div>
              <div class="rounded-2xl border border-[var(--border)] bg-black/25 px-3.5 py-2.5"><div class="text-[10px] font-mono uppercase text-[var(--muted-foreground)]">Collection</div><div class="text-lg font-display font-semibold text-emerald-300">${ownedCount}/${GAME_CATALOG.length}</div></div>
            </div>
          </section>

          <!-- Unified Camera Focus Bar + Quick Actions -->
          <section class="flex flex-wrap items-center justify-between gap-2.5">
            <div class="flex flex-wrap gap-1.5">
              <button type="button" data-world-focus="world" class="biome-pill px-3 py-1.5 rounded-2xl text-xs font-semibold border cursor-pointer ${st.focusBiome === "world" ? "btn-primary-solid" : "border-[var(--border)] bg-[var(--card-solid)]"}">🌐 Whole World</button>
              ${BIOME_DEFS.map(b => {
                const open = unlockedSet.has(b.id);
                const cnt = (st.placed?.[b.id] || []).filter(id => st.cards?.[id]).length;
                return `<button type="button" data-world-focus="${b.id}" class="biome-pill px-2.5 py-1.5 rounded-2xl text-xs font-semibold border cursor-pointer flex items-center gap-1.5 ${
                  st.focusBiome === b.id ? "btn-primary-solid" : open ? "border-[var(--border)] bg-[var(--card-solid)]" : "border-amber-400/35 bg-amber-500/5 text-amber-200"
                }"><span>${b.icon}</span><span>${esc(b.short)}</span><span class="text-[10px] font-mono opacity-80">${open ? cnt : `${b.cost}★`}</span></button>`;
              }).join("")}
            </div>
            <div class="flex flex-wrap items-center gap-2">
              ${hungryList.length > 0 ? `<button type="button" id="gameFeedAllBtn" class="px-3 py-1.5 rounded-2xl text-xs font-semibold border border-rose-400/50 bg-rose-500/15 text-rose-200 cursor-pointer">🍎 Feed All (${hungryList.length})</button>` : ""}
              ${harvestAmt > 0 ? `<button type="button" id="gameHarvestBtn" class="px-3 py-1.5 rounded-2xl text-xs font-semibold border border-amber-400/60 bg-amber-500/15 text-amber-200 cursor-pointer">✨ Collect +${harvestAmt} ★</button>` : ""}
              <button type="button" id="gameSfxBtn" class="px-2.5 py-1.5 rounded-2xl text-xs font-mono border border-[var(--border)] bg-[var(--card-solid)] cursor-pointer">${st.sfx ? "🔊" : "🔇"}</button>
            </div>
          </section>

          <!-- Unified Synchronous Archipelago Canvas + Focus Sprint -->
          <div class="grid grid-cols-1 lg:grid-cols-12 gap-4">
            <section class="lg:col-span-8 surface-card rounded-3xl p-3 relative overflow-hidden">
              <div class="flex flex-wrap items-center justify-between gap-2 px-2 pb-2">
                <div>
                  <div class="text-sm font-display font-semibold">Unified Sanctuary Archipelago <span class="text-[10px] font-mono text-emerald-300 ml-1">LIVE 60FPS · ${unlockedSet.size}/6 Lands Open</span></div>
                  <div class="text-[11px] text-[var(--muted-foreground)]">Drag to pan · Scroll to zoom · Click any animal/plant to pet/water · Click 🔒 island to unlock · Click 👻 Shrine to revive!</div>
                </div>
                <div class="flex items-center gap-1.5">
                  <button type="button" id="camZoomOut" class="w-7 h-7 rounded-lg border border-[var(--border)] bg-black/25 text-xs font-bold cursor-pointer">−</button>
                  <button type="button" id="camZoomFit" class="px-2 h-7 rounded-lg border border-[var(--border)] bg-black/25 text-[10px] font-mono cursor-pointer">Fit</button>
                  <button type="button" id="camZoomIn" class="w-7 h-7 rounded-lg border border-[var(--border)] bg-black/25 text-xs font-bold cursor-pointer">+</button>
                </div>
              </div>
              <div class="relative rounded-2xl overflow-hidden border border-white/10" style="height:490px;">
                <canvas id="gameCanvas" class="w-full h-full block cursor-grab active:cursor-grabbing"></canvas>
                <div class="absolute left-3 top-3 flex flex-wrap gap-1">
                  ${GAME_MOODS.map(m => `<button type="button" data-game-mood="${m.id}" class="px-2 py-0.5 rounded-full text-[9.5px] font-mono border backdrop-blur-md cursor-pointer ${
                    st.mood === m.id ? "border-emerald-400/75 bg-emerald-500/20 text-emerald-200" : "border-white/15 bg-black/45 text-white/70"
                  }">${esc(m.label)}</button>`).join("")}
                </div>
                <div id="worldHoverTip" class="pointer-events-none hidden absolute left-3 bottom-3 px-3 py-1.5 rounded-full text-[11px] font-medium bg-black/75 border border-white/15 text-white backdrop-blur-md"></div>
              </div>
            </section>

            <!-- Focus Sprint Timer -->
            <section class="lg:col-span-4 surface-card rounded-3xl p-5 flex flex-col justify-between gap-4">
              <div class="space-y-1">
                <div class="text-[10px] font-mono uppercase tracking-[0.16em] text-emerald-400">Study Focus Sprint</div>
                <h3 class="font-display text-xl font-semibold">Power Up Your World</h3>
                <p class="text-xs text-[var(--muted-foreground)]">Finish for <strong>+1 Egg · +1 Seed · +50★ · -10m Boost · +25% Vitality</strong> to all living animals!</p>
              </div>
              <div class="flex flex-col items-center justify-center py-2">
                <div class="relative w-36 h-36 flex items-center justify-center">
                  <svg class="w-36 h-36 -rotate-90" viewBox="0 0 120 120">
                    <circle cx="60" cy="60" r="52" fill="none" stroke="rgba(255,255,255,0.08)" stroke-width="8"/>
                    <circle id="gameTimerArc" cx="60" cy="60" r="52" fill="none" stroke="#34D399" stroke-width="8" stroke-linecap="round" stroke-dasharray="326.7" stroke-dashoffset="${(326.7 * (1 - timerPct / 100)).toFixed(1)}"/>
                  </svg>
                  <div class="absolute text-center">
                    <div id="gameTimerText" class="font-mono text-2xl font-bold">${formatDurationMMSS(gameFocus.remainSec)}</div>
                    <div class="text-[10px] font-mono text-amber-300">-10m · +25% Vit</div>
                  </div>
                </div>
                <div class="flex flex-wrap gap-1.5 mt-3">
                  ${[1, 15, 25, 45].map(m => `<button type="button" data-focus-min="${m}" class="px-2.5 py-1 rounded-full text-[11px] font-mono border cursor-pointer ${
                    gameFocus.totalSec === m * 60 ? "border-amber-400/70 bg-amber-500/15 text-amber-200" : "border-[var(--border)] bg-black/20 text-[var(--muted-foreground)]"
                  }">${m}m</button>`).join("")}
                </div>
              </div>
              <div class="flex gap-2">
                <button type="button" id="gameFocusToggle" class="btn-primary-solid flex-1 py-2.5 rounded-2xl text-xs font-semibold cursor-pointer">${gameFocus.running ? "Pause Sprint" : "Start Focus Sprint"}</button>
                <button type="button" id="gameFocusReset" class="px-3.5 py-2.5 rounded-2xl text-xs border border-[var(--border)] bg-[var(--card-solid)] cursor-pointer">Reset</button>
              </div>
            </section>
          </div>

          <!-- Active Rarity Perks (Game + Website!) -->
          <section class="surface-card rounded-3xl p-5 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div>
                <div class="text-[10px] font-mono uppercase tracking-[0.16em] text-amber-300">Distinct Animal &amp; Plant Rarity Tiers</div>
                <h3 class="font-display text-lg font-semibold">Active Sanctuary &amp; Website Perks</h3>
              </div>
              <span class="text-[11px] font-mono text-[var(--muted-foreground)]">Own any living creature or plant of a tier to unlock both its Game &amp; Dashboard Perk!</span>
            </div>
            <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
              ${Object.entries(RARITY_META).map(([key, m]) => {
                const on = pk[`t${m.tier}`];
                return `<div class="perk-card ${on ? "perk-on" : "opacity-60"} space-y-1.5">
                  <div class="flex items-center justify-between gap-2">
                    <span class="text-[11px] font-bold" style="color:${m.color};">${m.animalName} / ${m.treeName}</span>
                    <span class="text-[9.5px] font-mono px-1.5 py-0.5 rounded-full ${on ? "bg-emerald-500/20 text-emerald-300" : "bg-white/10 text-white/60"}">${on ? "ACTIVE" : "LOCKED"}</span>
                  </div>
                  <div class="text-[10.5px] text-[var(--foreground)]/90">🎮 <strong>Game:</strong> ${esc(m.gamePerk)}</div>
                  <div class="text-[10.5px] text-[var(--muted-foreground)]">🌐 <strong>Website:</strong> ${esc(m.webPerk)}</div>
                </div>`;
              }).join("")}
            </div>
          </section>

          <!-- Egg Hatchery & Botanical Seed Nursery -->
          <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <section class="surface-card rounded-3xl p-5 space-y-3.5">
              <div class="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <div class="text-[10px] font-mono uppercase tracking-[0.16em] text-amber-300">Timed Hatchery · ${eggSlots.length}/4 Nests</div>
                  <h3 class="font-display text-lg font-semibold">Animal Eggs (Species-Patterned)</h3>
                  <p class="text-[11px] text-[var(--muted-foreground)]">Meadowborn 2m · Moonkin 10m · Apex Warden 30m · Mythic Sovereign 60m.</p>
                </div>
                <button type="button" id="gameNewEggBtn" class="btn-primary-solid px-3.5 py-2 rounded-2xl text-xs font-semibold cursor-pointer shrink-0">
                  ${(st.eggTokens || 0) > 0 ? `Get Free Egg (${st.eggTokens})` : "Get Egg (45 ★)"}
                </button>
              </div>
              <div class="grid grid-cols-1 gap-2.5">
                ${eggSlots.length === 0 ? `<div class="text-center py-6 text-xs text-[var(--muted-foreground)] rounded-2xl border border-dashed border-[var(--border)]">No eggs incubating. Click <strong>Get Egg</strong> to place a patterned egg!</div>` :
                eggSlots.map(e => {
                  const c = GAME_BY_ID[e.cardId] || GAME_CATALOG[0];
                  const rm = RARITY_META[c.rarity];
                  const rem = Math.max(0, (e.hatchAt - now) / 1000);
                  const pct = Math.min(100, Math.round(((e.totalSec - rem) / Math.max(1, e.totalSec)) * 100));
                  const ready = rem <= 0;
                  return `
                    <div class="hatch-slot ${ready ? "is-ready" : ""} flex items-center gap-3">
                      <div class="${ready ? "egg-ready" : "egg-wobble"} shrink-0">${renderSpeciesEggSvg(c.id, 52, pct)}</div>
                      <div class="flex-1 min-w-0 space-y-1.5">
                        <div class="flex items-center justify-between gap-2">
                          <span class="text-xs font-semibold" style="color:${rm.color};">${rarityLabel(c.rarity, "animal")} Egg${e.legacy ? ` <span class="text-amber-200">(Reborn +${e.legacy}L)</span>` : ""}</span>
                          <span class="font-mono text-[11px] font-bold ${ready ? "text-amber-300" : ""}" data-egg-timer="${e.uid}">${ready ? "READY!" : formatDurationMMSS(rem)}</span>
                        </div>
                        <div class="hatch-bar"><div data-egg-bar="${e.uid}" style="width:${pct}%;background:${rm.color};"></div></div>
                        <div class="flex gap-1.5">
                          ${ready
                            ? `<button type="button" data-hatch-egg="${e.uid}" class="btn-primary-solid flex-1 py-1 rounded-lg text-[10.5px] font-semibold cursor-pointer">Hatch Egg!</button>`
                            : `<button type="button" data-boost-egg="${e.uid}" class="flex-1 py-1 rounded-lg text-[10.5px] font-semibold border border-amber-400/45 bg-amber-500/10 text-amber-200 cursor-pointer">⚡ -5m (15★)</button>`}
                        </div>
                      </div>
                    </div>`;
                }).join("")}
              </div>
            </section>

            <section class="surface-card rounded-3xl p-5 space-y-3.5">
              <div class="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <div class="text-[10px] font-mono uppercase tracking-[0.16em] text-emerald-400">Seedling Nursery · ${seedSlots.length}/4 Plots</div>
                  <h3 class="font-display text-lg font-semibold">Botanical Plant Seeds</h3>
                  <p class="text-[11px] text-[var(--muted-foreground)]">Wildbloom 1.5m · Sunroot 8m · Astral Flora 20m · World Relic 45m.</p>
                </div>
                <button type="button" id="gameNewSeedBtn" class="btn-primary-solid px-3.5 py-2 rounded-2xl text-xs font-semibold cursor-pointer shrink-0">
                  ${(st.seedTokens || 0) > 0 ? `Get Free Seed (${st.seedTokens})` : "Get Seed (35 ★)"}
                </button>
              </div>
              <div class="grid grid-cols-1 gap-2.5">
                ${seedSlots.length === 0 ? `<div class="text-center py-6 text-xs text-[var(--muted-foreground)] rounded-2xl border border-dashed border-[var(--border)]">No seeds planted. Click <strong>Get Seed</strong> to sprout a plant!</div>` :
                seedSlots.map(s => {
                  const c = GAME_BY_ID[s.cardId] || GAME_CATALOG[8];
                  const rm = RARITY_META[c.rarity];
                  const rem = Math.max(0, (s.readyAt - now) / 1000);
                  const pct = Math.min(100, Math.round(((s.totalSec - rem) / Math.max(1, s.totalSec)) * 100));
                  const ready = rem <= 0;
                  const stLbl = ready ? "Ready!" : pct >= 66 ? "Sapling" : pct >= 33 ? "Sprout" : "Seed";
                  return `
                    <div class="hatch-slot ${ready ? "is-seed-ready" : ""} flex items-center gap-3">
                      <div class="${ready ? "seed-ready" : "seed-float"} shrink-0">${renderSpeciesSeedSvg(c.id, 52, pct)}</div>
                      <div class="flex-1 min-w-0 space-y-1.5">
                        <div class="flex items-center justify-between gap-2">
                          <span class="text-xs font-semibold" style="color:${rm.color};">${rarityLabel(c.rarity, "tree")} · ${stLbl}</span>
                          <span class="font-mono text-[11px] font-bold ${ready ? "text-emerald-300" : ""}" data-seed-timer="${s.uid}">${ready ? "READY!" : formatDurationMMSS(rem)}</span>
                        </div>
                        <div class="hatch-bar"><div data-seed-bar="${s.uid}" style="width:${pct}%;background:${rm.color};"></div></div>
                        <div class="flex gap-1.5">
                          ${ready
                            ? `<button type="button" data-harvest-seed="${s.uid}" class="btn-primary-solid flex-1 py-1 rounded-lg text-[10.5px] font-semibold cursor-pointer">Plant Tree!</button>`
                            : `<button type="button" data-water-seed="${s.uid}" class="flex-1 py-1 rounded-lg text-[10.5px] font-semibold border border-emerald-400/45 bg-emerald-500/10 text-emerald-200 cursor-pointer">💧 -3m (10★)</button>`}
                        </div>
                      </div>
                    </div>`;
                }).join("")}
              </div>
            </section>
          </div>

          <!-- Monster-Legends Holographic Card Deck -->
          <section class="surface-card rounded-3xl p-5 space-y-4">
            <div class="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 class="font-display text-lg font-semibold">My Sanctuary Deck (${ownedCount}/${GAME_CATALOG.length} Discovered)</h3>
                <p class="text-xs text-[var(--muted-foreground)]">4 Life Stages: <strong>Baby (Lv.1–2)</strong> · <strong>Middle Age (Lv.3–5)</strong> · <strong>Adult (Lv.6–8)</strong> · <strong>Elder (Lv.9–10)</strong>. Keep Vitality above 0% so animals don't become Spirits!</p>
              </div>
              <div class="flex flex-wrap gap-1.5">
                ${[
                  { k: "all", l: `All (${GAME_CATALOG.length})` },
                  { k: "animal", l: "Animals (8)" },
                  { k: "tree", l: "Plants (4)" },
                  { k: "owned", l: `Owned (${ownedCount})` },
                  ...(spiritCount > 0 ? [{ k: "spirit", l: `Spirits (${spiritCount})` }] : []),
                ].map(t => `<button type="button" data-deck-filter="${t.k}" class="px-3 py-1 text-xs font-medium rounded-full border cursor-pointer transition ${
                  gameDeckFilter === t.k ? "btn-primary-solid" : "border-[var(--border)] bg-[var(--card-solid)] text-[var(--muted-foreground)]"
                }">${esc(t.l)}</button>`).join("")}
              </div>
            </div>
            <div class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-4">
              ${deckCards.map(c => renderMlCard(c, st)).join("")}
            </div>
          </section>

          <!-- Live University Quest Board -->
          <section class="surface-card rounded-3xl p-5 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 class="font-display text-lg font-semibold">University Quest Board</h3>
                <p class="text-xs text-[var(--muted-foreground)]">Checking off real assignments awards <strong>+1 Free Egg · +50 ★ · -15m Boost</strong>!</p>
              </div>
              <div class="flex gap-2">
                <input id="gameCustomQuestInput" type="text" placeholder="Add study milestone..." class="px-3 py-1.5 rounded-xl text-xs border border-[var(--border)] bg-black/25 text-[var(--foreground)] w-48" />
                <button type="button" id="gameCustomQuestAdd" class="btn-primary-solid px-3 py-1.5 rounded-xl text-xs font-semibold cursor-pointer">+ Add</button>
              </div>
            </div>
            <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5">
              ${quests.map(q => `
                <div class="flex items-center justify-between gap-2 rounded-2xl border border-[var(--border)] bg-black/20 px-3.5 py-2.5">
                  <div class="min-w-0">
                    <div class="text-[10px] font-mono text-emerald-400">${esc(q.course)} · ${esc(q.due)}</div>
                    <div class="text-xs font-medium truncate ${q.done ? "line-through opacity-55" : ""}">${esc(q.title)}</div>
                  </div>
                  <button type="button" data-game-aq="${esc(q.id)}" class="px-2.5 py-1 rounded-xl text-[11px] font-semibold shrink-0 cursor-pointer ${
                    q.done ? "bg-emerald-500/15 text-emerald-300 border border-emerald-400/30" : "btn-primary-solid"
                  }" ${q.done ? "disabled" : ""}>${q.done ? "Done ✓" : "Claim +Egg"}</button>
                </div>
              `).join("")}
              ${(st.customQuests || []).map((q, i) => `
                <div class="flex items-center justify-between gap-2 rounded-2xl border border-[var(--border)] bg-black/20 px-3.5 py-2.5">
                  <div class="text-xs font-medium truncate ${q.done ? "line-through opacity-55" : ""}">🎯 ${esc(q.text)}</div>
                  <div class="flex gap-1.5 shrink-0">
                    <button type="button" data-game-cq-done="${i}" class="px-2.5 py-1 rounded-xl text-[11px] font-semibold cursor-pointer ${q.done ? "opacity-50 border border-[var(--border)]" : "btn-primary-solid"}" ${q.done ? "disabled" : ""}>${q.done ? "Done" : "+30★"}</button>
                    <button type="button" data-game-cq-del="${i}" class="px-2 py-1 rounded-xl text-[11px] border border-[var(--border)] cursor-pointer">×</button>
                  </div>
                </div>
              `).join("")}
            </div>
          </section>

          ${gameRevealCard ? `
            <div id="gameRevealModal" class="fixed inset-0 z-[9999] bg-black/75 backdrop-blur-md flex items-center justify-center p-4 overflow-y-auto">
              <div class="surface-card rounded-3xl p-6 max-w-sm w-full text-center space-y-4 shadow-2xl border-2" style="border-color:${RARITY_META[gameRevealCard.card.rarity].color};">
                <div class="space-y-1">
                  <div class="text-[10px] font-mono uppercase tracking-[0.2em]" style="color:${RARITY_META[gameRevealCard.card.rarity].color};">
                    ${gameRevealCard.isReborn ? "Reborn with Legacy!" : gameRevealCard.isDup ? "Duplicate Power-Up!" : gameRevealCard.card.kind === "animal" ? `${rarityLabel(gameRevealCard.card.rarity, "animal")} Hatched!` : `${rarityLabel(gameRevealCard.card.rarity, "tree")} Grown!`}
                  </div>
                  <h3 class="font-display text-2xl font-semibold">${esc(gameRevealCard.card.name)}</h3>
                </div>
                ${renderMlCard(gameRevealCard.card, st, true)}
                <div class="text-xs font-mono text-[var(--muted-foreground)]">
                  ${gameRevealCard.isDup ? `+${gameRevealCard.xpGain} Card XP · +${gameRevealCard.starBonus} ★ · +25 Scholar XP` : `Lives in ${esc(BIOME_BY_ID[gameRevealCard.card.biome]?.name || "Sanctuary")}! · +25 Scholar XP`}
                </div>
                <div class="flex gap-2">
                  <button type="button" id="revealVisitBtn" class="btn-primary-solid flex-1 py-2.5 rounded-xl text-xs font-semibold cursor-pointer">Focus ${esc(BIOME_BY_ID[gameRevealCard.card.biome]?.short || "Land")}</button>
                  <button type="button" id="revealCloseBtn" class="px-4 py-2.5 rounded-xl text-xs border border-[var(--border)] bg-[var(--card-solid)] cursor-pointer">Awesome!</button>
                </div>
              </div>
            </div>
          ` : ""}
        </div>
      `;
    }

    function gameTickFocus() {
      if (!gameFocus.running) return;
      gameFocus.remainSec -= 1;
      const txt = document.getElementById("gameTimerText");
      const arc = document.getElementById("gameTimerArc");
      if (txt) txt.textContent = formatDurationMMSS(gameFocus.remainSec);
      if (arc) {
        const pct = Math.max(0, Math.min(100, ((gameFocus.totalSec - gameFocus.remainSec) / Math.max(1, gameFocus.totalSec)) * 100));
        arc.setAttribute("stroke-dashoffset", (326.7 * (1 - pct / 100)).toFixed(1));
      }
      if (gameFocus.remainSec <= 0) {
        clearInterval(gameFocus.interval);
        gameFocus.running = false;
        gameFocus.remainSec = gameFocus.totalSec;
        const st = getGameState();
        const pk = getActivePerks(st);
        st.focusMinutes = (st.focusMinutes || 0) + Math.round(gameFocus.totalSec / 60);
        st.streak = (st.streak || 0) + (st.lastFocusDay === new Date().toDateString() ? 0 : 1);
        st.lastFocusDay = new Date().toDateString();
        // Restore +25% Vitality to all living animals!
        for (const [id, o] of Object.entries(st.cards || {})) {
          if (GAME_BY_ID[id]?.kind === "animal" && o.status !== "spirit") {
            o.vitality = Math.min(100, (o.vitality ?? 100) + 25);
            o.lastCareAt = Date.now();
          }
        }
        gameAward(50, Math.round(75 * pk.sprintXpMul), "Sprint Complete! +1 Egg · +1 Seed · -10m · +25% Vitality!", 1, 1, 10);
        renderPanel(false, true);
      }
    }

    // --- ONE Unified Synchronous Monster-Legends Archipelago Canvas ---
    function initGameCanvas() {
      if (gameStopFn) { gameStopFn(); gameStopFn = null; }
      const canvas = document.getElementById("gameCanvas");
      if (!canvas) return;
      const ctx = canvas.getContext("2d");
      const hoverTip = document.getElementById("worldHoverTip");
      let raf = 0, alive = true, lastTs = performance.now(), tTime = 0;

      // Live camera state (smoothly glides to gameCamTarget!)
      const cam = { x: gameCamTarget.x, y: gameCamTarget.y, zoom: gameCamTarget.zoom };
      let dragging = false, dragMoved = false, dragStartX = 0, dragStartY = 0, camStartX = 0, camStartY = 0;

      gameCamCtrl = {
        focus(bid) {
          if (bid === "world") { gameCamTarget = { x: 0, y: -26, zoom: 0.71 }; }
          else {
            const b = BIOME_BY_ID[bid];
            if (b) gameCamTarget = { x: b.wx, y: b.wy - 22, zoom: 1.38 };
          }
        },
        zoomBy(mul) { gameCamTarget.zoom = Math.max(0.55, Math.min(1.85, gameCamTarget.zoom * mul)); },
      };

      // Build unified live entity pool across ALL 6 biomes simultaneously!
      const stInit = getGameState();
      const entities = [];
      for (const b of BIOME_DEFS) {
        const placed = (stInit.placed?.[b.id] || []).filter(id => stInit.cards?.[id]);
        const trees = placed.filter(id => GAME_BY_ID[id]?.kind === "tree");
        const animals = placed.filter(id => GAME_BY_ID[id]?.kind === "animal");
        trees.forEach((id, i) => {
          const slot = [[-0.42, -0.32], [0.22, -0.42], [-0.08, -0.50]][i % 3];
          entities.push({ id, biomeId: b.id, kind: "tree", x: slot[0], y: slot[1], petTimer: 0, swayOff: i * 1.9 + b.wx * 0.01 });
        });
        animals.forEach((id, i) => {
          const ang = (i / Math.max(1, animals.length)) * Math.PI * 2;
          entities.push({
            id, biomeId: b.id, kind: "animal",
            x: Math.cos(ang) * 0.22, y: 0.14 + Math.sin(ang) * 0.18,
            tx: (Math.random() - 0.5) * 0.58, ty: 0.02 + (Math.random() - 0.35) * 0.48,
            facing: i % 2 === 0 ? 1 : -1, flipSmooth: i % 2 === 0 ? 1 : -1,
            wait: Math.random() * 1.0, phase: Math.random() * 6.28,
            napTimer: 0, jumpY: 0, jumpVel: 0, petTimer: 0,
          });
        });
      }

      const particles = [];
      const starsBg = Array.from({ length: 42 }, () => ({ x: Math.random(), y: Math.random(), r: 0.7 + Math.random() * 1.6, ph: Math.random() * 6.28 }));
      const ISL_HW = 142, ISL_HH = 66, ISL_DEPTH = 32;

      function isoLocal(b, u, v) {
        return { x: b.wx + (u - v) * ISL_HW, y: b.wy + (u + v) * ISL_HH };
      }

      function drawEye(x, y, r, irisA = "#8b4513", irisB = "#3b1b08", happy = false, blink = false, sleeping = false) {
        if (sleeping) {
          ctx.strokeStyle = "#22150f"; ctx.lineWidth = 1.9; ctx.lineCap = "round";
          ctx.beginPath(); ctx.arc(x, y + 0.6, r * 0.95, 0.18, Math.PI - 0.18); ctx.stroke();
        } else if (happy) {
          ctx.strokeStyle = "#22150f"; ctx.lineWidth = 2.3; ctx.lineCap = "round";
          ctx.beginPath(); ctx.arc(x, y + 1.2, r * 1.05, Math.PI + 0.12, -0.12); ctx.stroke();
        } else if (blink) {
          ctx.strokeStyle = "#22150f"; ctx.lineWidth = 2.0; ctx.lineCap = "round";
          ctx.beginPath(); ctx.moveTo(x - r, y); ctx.lineTo(x + r, y); ctx.stroke();
        } else {
          // Outer soft lash rim + sclera hint
          ctx.fillStyle = "#1b110c";
          ctx.beginPath(); ctx.ellipse(x, y, r * 1.12, r * 1.18, 0, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = "#f8f4ef";
          ctx.beginPath(); ctx.ellipse(x, y, r * 0.96, r * 1.0, 0, 0, Math.PI * 2); ctx.fill();
          // Radial colored iris
          const ig = ctx.createRadialGradient(x, y + r * 0.15, r * 0.12, x, y, r * 0.9);
          ig.addColorStop(0, irisA); ig.addColorStop(1, irisB);
          ctx.fillStyle = ig;
          ctx.beginPath(); ctx.arc(x + r * 0.04, y + r * 0.02, r * 0.84, 0, Math.PI * 2); ctx.fill();
          // Deep pupil
          ctx.fillStyle = "#0e0a09";
          ctx.beginPath(); ctx.arc(x + r * 0.06, y + r * 0.02, r * 0.44, 0, Math.PI * 2); ctx.fill();
          // Dual crisp specular catchlights!
          ctx.fillStyle = "rgba(255,255,255,0.96)";
          ctx.beginPath(); ctx.arc(x - r * 0.28, y - r * 0.34, r * 0.33, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = "rgba(255,255,255,0.75)";
          ctx.beginPath(); ctx.arc(x + r * 0.32, y + r * 0.30, r * 0.16, 0, Math.PI * 2); ctx.fill();
        }
      }

      function drawSpiritMemorial(b, ent, owned) {
        const p = isoLocal(b, ent.x, ent.y);
        const bob = Math.sin(tTime * 2.4 + ent.phase) * 7;
        ctx.save();
        ctx.translate(p.x, p.y);
        // Sacred glowing ring
        const rg = ctx.createRadialGradient(0, 2, 4, 0, 2, 30);
        rg.addColorStop(0, "rgba(216,180,254,0.45)"); rg.addColorStop(1, "transparent");
        ctx.fillStyle = rg; ctx.beginPath(); ctx.ellipse(0, 2, 30, 12, 0, 0, Math.PI * 2); ctx.fill();
        // Carved mossy memorial stone
        const sg = ctx.createLinearGradient(-12, -26, 12, 4);
        sg.addColorStop(0, "#cbd5e1"); sg.addColorStop(0.55, "#64748b"); sg.addColorStop(1, "#334155");
        ctx.fillStyle = sg; ctx.strokeStyle = "#e2e8f0"; ctx.lineWidth = 1.4;
        ctx.beginPath(); ctx.moveTo(-14, 3); ctx.lineTo(-11, -18); ctx.quadraticCurveTo(0, -32, 11, -18); ctx.lineTo(14, 3); ctx.closePath(); ctx.fill(); ctx.stroke();
        // Glowing crescent rune
        ctx.fillStyle = "#f5d0fe";
        ctx.beginPath(); ctx.arc(0, -13, 4.2, 0, Math.PI * 2); ctx.fill();
        ctx.fillStyle = "#6b21a8";
        ctx.beginPath(); ctx.arc(1.5, -13.5, 3.2, 0, Math.PI * 2); ctx.fill();
        // Ethereal translucent spirit wisp with gentle tail
        const wy = -46 + bob;
        const wg = ctx.createRadialGradient(0, wy, 2, 0, wy, 22);
        wg.addColorStop(0, "rgba(255,255,255,0.95)"); wg.addColorStop(0.38, "rgba(216,180,254,0.72)"); wg.addColorStop(1, "transparent");
        ctx.fillStyle = wg; ctx.beginPath(); ctx.arc(0, wy, 22, 0, Math.PI * 2); ctx.fill();
        ctx.fillStyle = "rgba(255,255,255,0.90)";
        ctx.beginPath(); ctx.arc(0, wy, 7.5, 0, Math.PI * 2); ctx.fill();
        ctx.font = "bold 9.5px monospace"; ctx.textAlign = "center";
        ctx.fillStyle = "rgba(26,12,42,0.8)"; ctx.beginPath(); ctx.roundRect(-28, wy - 25, 56, 15, 7); ctx.fill();
        ctx.fillStyle = "#f5d0fe"; ctx.fillText("👻 Revive", 0, wy - 14.5);
        ctx.restore();
      }

      function drawTree(b, ent, owned) {
        const p = isoLocal(b, ent.x, ent.y);
        const stg = lifeStageInfo(owned, "tree");
        const sc = 0.72 * stg.scale;
        const wind = Math.sin(tTime * 1.45 + ent.swayOff) * 5.0 + (ent.petTimer > 0 ? Math.sin(tTime * 22) * 3.5 : 0);
        const isAncient = stg.idx === 3;
        ctx.save();
        ctx.translate(p.x, p.y + 4);
        ctx.scale(sc, sc);
        ctx.fillStyle = "rgba(0,0,0,0.30)"; ctx.beginPath(); ctx.ellipse(5, 3, 46, 15, 0, 0, Math.PI * 2); ctx.fill();
        if (stg.idx >= 2) {
          const ag = ctx.createRadialGradient(0, -72, 6, 0, -72, 78);
          ag.addColorStop(0, isAncient ? "rgba(253,224,71,0.34)" : "rgba(52,211,153,0.18)"); ag.addColorStop(1, "transparent");
          ctx.fillStyle = ag; ctx.beginPath(); ctx.arc(0, -72, 78, 0, Math.PI * 2); ctx.fill();
        }
        const barkA = isAncient ? "#b0976b" : "#6f472d";
        const barkB = isAncient ? "#695535" : "#3b2213";
        const bg = ctx.createLinearGradient(-16, -68, 16, 4);
        bg.addColorStop(0, barkA); bg.addColorStop(1, barkB);

        if (ent.id === "sakura_tree") {
          // Sculpted gnarled roots & curved trunk with bark highlight
          ctx.fillStyle = bg; ctx.strokeStyle = "#2b160c"; ctx.lineWidth = 1.6;
          ctx.beginPath();
          ctx.moveTo(-24, 6); ctx.quadraticCurveTo(-12, -2, -9, -18);
          ctx.quadraticCurveTo(-15, -42, -5 + wind * 0.25, -70);
          ctx.lineTo(8 + wind * 0.25, -70);
          ctx.quadraticCurveTo(5, -42, 10, -18);
          ctx.quadraticCurveTo(16, -2, 26, 5);
          ctx.quadraticCurveTo(8, 2, 0, 8);
          ctx.quadraticCurveTo(-10, 2, -24, 6);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Bark grain highlight
          ctx.strokeStyle = "rgba(255,214,186,0.28)"; ctx.lineWidth = 2.2;
          ctx.beginPath(); ctx.moveTo(-4, -10); ctx.quadraticCurveTo(-8, -36, -1 + wind * 0.2, -62); ctx.stroke();
          // Reaching boughs
          ctx.strokeStyle = "#4d2c19"; ctx.lineCap = "round"; ctx.lineWidth = 6.5;
          [[-38, -90], [-6, -110], [38, -86], [22, -70]].forEach(([bx, by]) => {
            ctx.beginPath(); ctx.moveTo(wind * 0.2, -56); ctx.quadraticCurveTo(bx * 0.45 + wind * 0.35, -72, bx + wind * 0.65, by); ctx.stroke();
          });
          // Multi-tone storybook blossom clouds with specular pink rim!
          const clouds = [
            [-40, -90, 26, "#be185d"], [38, -84, 26, "#be185d"], [0, -98, 32, "#db2777"],
            [-32, -96, 25, "#ec4899"], [30, -91, 24, "#ec4899"], [-14, -108, 27, "#f472b6"],
            [18, -104, 25, "#f472b6"], [-3, -82, 22, "#f472b6"], [2, -117, 22, "#fbcfe8"],
            [-22, -104, 15, "#fce7f3"], [16, -99, 14, "#fce7f3"], [4, -122, 12, "#fff5f9"],
          ];
          for (const [bx, by, r, col] of clouds) {
            ctx.fillStyle = col;
            ctx.beginPath(); ctx.arc(bx + wind * (Math.abs(by) / 100), by, r, 0, Math.PI * 2); ctx.fill();
          }
          // Falling blossoms drifting gently from canopy!
          for (let i = 0; i < 4; i++) {
            const ph = (tTime * 0.45 + i * 0.27 + ent.swayOff) % 1;
            const px = -24 + i * 16 + Math.sin(tTime * 2.2 + i) * 10;
            const py = -86 + ph * 86;
            ctx.fillStyle = "rgba(251,207,232,0.88)";
            ctx.beginPath(); ctx.ellipse(px, py, 3.2, 1.8, ph * 6, 0, Math.PI * 2); ctx.fill();
          }
        } else if (ent.id === "golden_banyan") {
          ctx.fillStyle = bg; ctx.strokeStyle = "#3a220e"; ctx.lineWidth = 1.6;
          ctx.beginPath(); ctx.moveTo(-24, 6); ctx.quadraticCurveTo(-12, -24, -10 + wind * 0.15, -68); ctx.lineTo(10 + wind * 0.15, -68); ctx.quadraticCurveTo(14, -24, 26, 6); ctx.closePath(); ctx.fill(); ctx.stroke();
          // Hanging aerial roots
          ctx.strokeStyle = "#925e28"; ctx.lineWidth = 2.6;
          [-38, -24, 22, 36].forEach((ax, i) => {
            const sw = wind * 0.8 + Math.sin(tTime * 2.1 + i) * 2.5;
            ctx.beginPath(); ctx.moveTo(ax + wind * 0.55, -76); ctx.quadraticCurveTo(ax + sw, -36, ax + sw * 0.25, 0); ctx.stroke();
          });
          [[-42, -80, 29, "#064e3b"], [42, -78, 29, "#064e3b"], [0, -96, 36, "#15803d"], [-22, -90, 26, "#16a34a"], [24, -88, 25, "#16a34a"], [0, -108, 26, "#d97706"], [-20, -100, 16, "#f59e0b"], [20, -98, 16, "#f59e0b"], [0, -114, 18, "#fde047"]].forEach(([bx, by, r, col]) => {
            ctx.fillStyle = col; ctx.beginPath(); ctx.arc(bx + wind * 0.65, by, r, 0, Math.PI * 2); ctx.fill();
          });
          [-30, -8, 14, 34].forEach((lx, i) => {
            const px = lx + wind * 0.9 + Math.sin(tTime * 2.3 + i) * 2.5, py = -52 + (i % 2) * 8;
            ctx.strokeStyle = "#78350f"; ctx.lineWidth = 1.3; ctx.beginPath(); ctx.moveTo(lx + wind * 0.6, -74); ctx.lineTo(px, py); ctx.stroke();
            const lg = ctx.createRadialGradient(px, py + 5, 1, px, py + 5, 15);
            lg.addColorStop(0, "rgba(253,224,71,0.85)"); lg.addColorStop(1, "transparent");
            ctx.fillStyle = lg; ctx.beginPath(); ctx.arc(px, py + 5, 15, 0, Math.PI * 2); ctx.fill();
            ctx.fillStyle = "#fef08a"; ctx.strokeStyle = "#b45309"; ctx.lineWidth = 1;
            ctx.beginPath(); ctx.ellipse(px, py + 5, 4.5, 6.2, 0, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
          });
        } else if (ent.id === "moon_willow") {
          ctx.strokeStyle = isAncient ? "#94a3b8" : "#334155"; ctx.lineCap = "round"; ctx.lineWidth = 16;
          ctx.beginPath(); ctx.moveTo(0, 2); ctx.quadraticCurveTo(10, -34, -2 + wind * 0.2, -72); ctx.stroke();
          const wg = ctx.createRadialGradient(wind * 0.55, -94, 12, wind * 0.55, -94, 56);
          wg.addColorStop(0, "rgba(186,230,253,0.45)"); wg.addColorStop(1, "transparent");
          ctx.fillStyle = wg; ctx.beginPath(); ctx.arc(wind * 0.55, -94, 56, 0, Math.PI * 2); ctx.fill();
          [[-32, -84, 27, "#1e1b4b"], [32, -82, 27, "#1e1b4b"], [0, -98, 36, "#4338ca"], [-18, -96, 24, "#0ea5e9"], [20, -94, 24, "#38bdf8"], [0, -110, 23, "#e0f2fe"]].forEach(([bx, by, r, col]) => {
            ctx.fillStyle = col; ctx.beginPath(); ctx.arc(bx + wind * 0.6, by, r, 0, Math.PI * 2); ctx.fill();
          });
          ctx.lineWidth = 2.4;
          for (let i = -42; i <= 42; i += 8) {
            const sw = wind * 1.1 + Math.sin(tTime * 1.9 + i * 0.2) * 4.5;
            ctx.strokeStyle = i % 16 === 0 ? "#f0f9ff" : "#7dd3fc";
            ctx.beginPath(); ctx.moveTo(i + wind * 0.5, -84); ctx.quadraticCurveTo(i + sw * 0.85, -52, i + sw * 1.25, -24 + Math.cos(i) * 8); ctx.stroke();
          }
        } else {
          // World Tree — Sculpted Golden-Veined Trunk + Faceted Rotating Crystal
          ctx.fillStyle = bg; ctx.strokeStyle = "#2b160c"; ctx.lineWidth = 1.6;
          ctx.beginPath(); ctx.moveTo(-26, 6); ctx.quadraticCurveTo(-13, -32, -10 + wind * 0.2, -74); ctx.lineTo(10 + wind * 0.2, -74); ctx.quadraticCurveTo(14, -32, 27, 6); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.strokeStyle = "#fde047"; ctx.lineWidth = 2.2;
          ctx.beginPath(); ctx.moveTo(-4, -2); ctx.quadraticCurveTo(-6, -34, 2 + wind * 0.2, -68); ctx.moveTo(6, -6); ctx.quadraticCurveTo(1, -28, -3 + wind * 0.2, -52); ctx.stroke();
          [[-40, -88, 30, "#064e3b"], [40, -86, 30, "#064e3b"], [0, -104, 38, "#059669"], [-24, -102, 26, "#10b981"], [26, -98, 25, "#14b8a6"], [0, -116, 26, "#a7f3d0"]].forEach(([bx, by, r, col]) => {
            ctx.fillStyle = col; ctx.beginPath(); ctx.arc(bx + wind * 0.6, by, r, 0, Math.PI * 2); ctx.fill();
          });
          const cyC = -148 + Math.sin(tTime * 2.5) * 6;
          const cxC = wind * 0.65;
          const cg = ctx.createRadialGradient(cxC, cyC, 2, cxC, cyC, 30);
          cg.addColorStop(0, "rgba(167,243,208,0.92)"); cg.addColorStop(0.55, "rgba(251,191,36,0.35)"); cg.addColorStop(1, "transparent");
          ctx.fillStyle = cg; ctx.beginPath(); ctx.arc(cxC, cyC, 30, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = "#a7f3d0"; ctx.strokeStyle = "#fde047"; ctx.lineWidth = 1.6;
          ctx.beginPath(); ctx.moveTo(cxC, cyC - 17); ctx.lineTo(cxC + 10.5, cyC); ctx.lineTo(cxC, cyC + 17); ctx.lineTo(cxC - 10.5, cyC); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.fillStyle = "rgba(255,255,255,0.6)";
          ctx.beginPath(); ctx.moveTo(cxC, cyC - 17); ctx.lineTo(cxC + 4, cyC); ctx.lineTo(cxC, cyC + 17); ctx.lineTo(cxC - 5, cyC); ctx.closePath(); ctx.fill();
        }
        ctx.restore();
      }

      // --- 8 BESPOKE MAGNIFICENT STORYBOOK ANIMALS ---
      function drawAnimal(b, ent, owned) {
        if (owned?.status === "spirit") { drawSpiritMemorial(b, ent, owned); return; }
        const stg = lifeStageInfo(owned, "animal");
        const isBaby = stg.idx === 0, isAdult = stg.idx === 2, isElder = stg.idx === 3;
        const sleeping = isElder && ent.napTimer > 0;
        const p = isoLocal(b, ent.x, ent.y);
        const sc = 0.86 * stg.scale;
        const walking = ent.wait <= 0 && !sleeping;
        const bounceAmp = isBaby ? 7.2 : stg.idx === 1 ? 3.8 : isAdult ? 2.4 : 1.0;
        const hop = walking ? Math.abs(Math.sin(ent.phase)) * bounceAmp : 0;
        const flyY = ent.id === "barn_owl" ? (sleeping ? 4 : 26 + Math.sin(tTime * 3.5 + ent.phase) * 7) : 0;
        const air = hop + ent.jumpY * 0.34 + flyY;
        const legSw = walking ? Math.sin(ent.phase) * (isElder ? 4.2 : 9.0) : 0;
        const happy = ent.petTimer > 0;
        const blink = Math.sin(tTime * 1.45 + ent.x * 5) > 0.968;
        const headScale = isBaby ? 1.22 : isElder ? 1.02 : 1.0;
        const br = Math.sin(tTime * (sleeping ? 1.8 : 3.2) + ent.y * 4) * 1.3;

        // Ground shadow or Koi water ripples
        if (ent.id === "golden_koi") {
          for (let ri = 0; ri < 2; ri++) {
            const rr = 18 + ((tTime * 14 + ri * 11) % 22);
            ctx.strokeStyle = `rgba(186,230,253,${Math.max(0, 0.50 - (rr - 18) / 36).toFixed(3)})`;
            ctx.lineWidth = 1.4;
            ctx.beginPath(); ctx.ellipse(p.x, p.y + 3, rr * sc, rr * 0.36 * sc, 0, 0, Math.PI * 2); ctx.stroke();
          }
        } else {
          const sh = Math.max(0.45, 1 - air / 95);
          ctx.fillStyle = "rgba(0,0,0,0.34)";
          ctx.beginPath(); ctx.ellipse(p.x, p.y + 3, 27 * sc * sh, 9.5 * sc * sh, 0, 0, Math.PI * 2); ctx.fill();
        }
        // Adult / Elder noble ground aura
        if (isAdult || isElder) {
          const ag = ctx.createRadialGradient(p.x, p.y + 2, 4, p.x, p.y + 2, 34 * sc);
          ag.addColorStop(0, isElder ? "rgba(253,224,71,0.28)" : "rgba(52,211,153,0.20)"); ag.addColorStop(1, "transparent");
          ctx.fillStyle = ag; ctx.beginPath(); ctx.ellipse(p.x, p.y + 2, 34 * sc, 12 * sc, 0, 0, Math.PI * 2); ctx.fill();
        }

        ctx.save();
        ctx.translate(p.x, p.y - air);
        ctx.scale((ent.flipSmooth || 1) * sc, sc);
        ctx.lineJoin = "round"; ctx.lineCap = "round";

        if (ent.id === "red_panda") {
          // 1. Lush 7-ring curved bushy striped tail!
          ctx.save(); ctx.translate(-21, -20); ctx.rotate(-0.42 + Math.sin(tTime * (isBaby ? 9 : 4.2) + ent.phase) * (isElder ? 0.08 : 0.22));
          const tgTail = ctx.createLinearGradient(0, -10, -40, 6);
          tgTail.addColorStop(0, "#d95f20"); tgTail.addColorStop(0.55, "#c24816"); tgTail.addColorStop(1, "#421d0f");
          ctx.fillStyle = tgTail; ctx.strokeStyle = "#2d140a"; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(0, -6); ctx.bezierCurveTo(-12, -16, -32, -14, -40, -1);
          ctx.bezierCurveTo(-42, 6, -31, 13, -18, 9);
          ctx.bezierCurveTo(-8, 7, 0, 6, 0, -6);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Cream alternating tail rings
          ctx.fillStyle = "#fcecd3";
          [[-9, -3, 3.8, 7.2], [-20, -4, 4.2, 8.2], [-30, -1, 3.8, 7.5]].forEach(([rx, ry, rw, rh]) => {
            ctx.beginPath(); ctx.ellipse(rx, ry, rw, rh, 0.25, 0, Math.PI * 2); ctx.fill();
          });
          ctx.restore();
          // 2. Sculpted dark velvet limbs with subtle toe caps
          const drawLeg = (lx, sw, col) => {
            ctx.save(); ctx.translate(lx, -14); ctx.rotate(sw * 0.06);
            ctx.fillStyle = col; ctx.strokeStyle = "#1c0f09"; ctx.lineWidth = 1.4;
            ctx.beginPath();
            ctx.moveTo(-6, 0); ctx.lineTo(-7, isBaby ? 11 : 15);
            ctx.quadraticCurveTo(-5, isBaby ? 15 : 19, 1, isBaby ? 15 : 19);
            ctx.lineTo(7, isBaby ? 14 : 18);
            ctx.quadraticCurveTo(8, 8, 6, 0);
            ctx.closePath(); ctx.fill(); ctx.stroke();
            ctx.restore();
          };
          drawLeg(-14, -legSw, "#28150d"); drawLeg(12, legSw, "#28150d");
          // 3. Arched sculpted furry torso + warm rim highlight
          const tg = ctx.createLinearGradient(0, -38, 0, -8);
          tg.addColorStop(0, "#f28e44"); tg.addColorStop(0.55, "#c9531c"); tg.addColorStop(1, "#3b1f13");
          ctx.fillStyle = tg; ctx.strokeStyle = "#36180b"; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(-24, -15);
          ctx.bezierCurveTo(-24, -34, -2, -37 + br * 0.4, 16, -32 + br * 0.4);
          ctx.bezierCurveTo(25, -29, 27, -14, 16, -10);
          ctx.bezierCurveTo(2, -7, -16, -9, -24, -15);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Glossy back highlight
          ctx.strokeStyle = "rgba(255,220,175,0.45)"; ctx.lineWidth = 2.0;
          ctx.beginPath(); ctx.moveTo(-14, -29); ctx.quadraticCurveTo(2, -34 + br * 0.4, 14, -30 + br * 0.4); ctx.stroke();
          drawLeg(-7, legSw, "#462619"); drawLeg(16, -legSw, "#462619");
          // 4. Plush adorable head with cheek ruffs, snowy ear tufts & expressive eyes
          ctx.save(); ctx.translate(21, -31 + br * 0.5); ctx.scale(headScale, headScale);
          [[-10, -15, -0.38], [9, -15, 0.38]].forEach(([ex, ey, rot]) => {
            ctx.save(); ctx.translate(ex, ey); ctx.rotate(rot);
            ctx.fillStyle = "#d96426"; ctx.strokeStyle = "#36180b"; ctx.lineWidth = 1.4;
            ctx.beginPath(); ctx.moveTo(-8, 7); ctx.quadraticCurveTo(-8, -11, 0, -13); ctx.quadraticCurveTo(8, -11, 8, 7); ctx.closePath(); ctx.fill(); ctx.stroke();
            ctx.fillStyle = "#fff4e6";
            ctx.beginPath(); ctx.moveTo(-4.8, 5); ctx.quadraticCurveTo(-4.5, -7, 0, -8.5); ctx.quadraticCurveTo(4.5, -7, 4.8, 5); ctx.closePath(); ctx.fill();
            ctx.restore();
          });
          // Plush cheek ruffs + sculpted cranium
          const hg = ctx.createRadialGradient(-3, -6, 2, 0, 0, 22);
          hg.addColorStop(0, "#f59d56"); hg.addColorStop(0.68, "#d45c22"); hg.addColorStop(1, "#8f3410");
          ctx.fillStyle = hg; ctx.strokeStyle = "#36180b"; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(-18, -4); ctx.quadraticCurveTo(-18, -16, 0, -16.5);
          ctx.quadraticCurveTo(18, -16, 18, -4);
          ctx.quadraticCurveTo(22, 4, 14, 10);
          ctx.quadraticCurveTo(0, 16, -14, 10);
          ctx.quadraticCurveTo(-22, 4, -18, -4);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Cream facial mask, cheek tufts & brows (Elder gets silver frost!)
          ctx.fillStyle = isElder ? "#e5eaf0" : "#fff6ea";
          ctx.beginPath(); ctx.ellipse(-11, 4, 7.8, 5.8, -0.22, 0, Math.PI * 2); ctx.fill();
          ctx.beginPath(); ctx.ellipse(12, 4, 7.8, 5.8, 0.22, 0, Math.PI * 2); ctx.fill();
          ctx.beginPath(); ctx.ellipse(2, 6.2, 8.2, 6.0, 0, 0, Math.PI * 2); ctx.fill();
          ctx.beginPath(); ctx.ellipse(-5.5, -7.2, 3.4, 2.0, -0.35, 0, Math.PI * 2); ctx.fill();
          ctx.beginPath(); ctx.ellipse(9, -7.2, 3.4, 2.0, 0.35, 0, Math.PI * 2); ctx.fill();
          drawEye(-4.2, -1.2, isBaby ? 3.9 : 3.2, "#a14e22", "#3b1707", happy, blink, sleeping);
          drawEye(8.8, -1.2, isBaby ? 3.9 : 3.2, "#a14e22", "#3b1707", happy, blink, sleeping);
          if (isBaby || happy) {
            ctx.fillStyle = "rgba(251,113,133,0.42)";
            ctx.beginPath(); ctx.ellipse(-10.5, 4.5, 4.0, 2.3, 0, 0, Math.PI * 2); ctx.fill();
            ctx.beginPath(); ctx.ellipse(13.5, 4.5, 4.0, 2.3, 0, 0, Math.PI * 2); ctx.fill();
          }
          ctx.fillStyle = "#22130d"; ctx.beginPath(); ctx.ellipse(3.2, 4.0, 3.0, 2.1, 0, 0, Math.PI * 2); ctx.fill();
          ctx.strokeStyle = "#3a1e12"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(3.2, 6.0); ctx.quadraticCurveTo(0, 8.8, -2, 7.6); ctx.moveTo(3.2, 6.0); ctx.quadraticCurveTo(6.4, 8.8, 8.4, 7.6); ctx.stroke();
          // Delicate whiskers
          ctx.strokeStyle = "rgba(255,250,240,0.68)"; ctx.lineWidth = 0.9;
          ctx.beginPath(); ctx.moveTo(10, 5); ctx.lineTo(22, 3); ctx.moveTo(10, 7); ctx.lineTo(21, 9); ctx.stroke();
          ctx.restore();

        } else if (ent.id === "fennec_fox") {
          // Plush black-tipped desert fox brush tail
          ctx.save(); ctx.translate(-20, -18); ctx.rotate(-0.32 + Math.sin(tTime * 6 + ent.phase) * 0.24);
          const ftg = ctx.createLinearGradient(0, 0, -38, 0);
          ftg.addColorStop(0, "#f5cb86"); ftg.addColorStop(0.75, "#e8b366"); ftg.addColorStop(1, "#3b2312");
          ctx.fillStyle = ftg; ctx.strokeStyle = "#6e4016"; ctx.lineWidth = 1.3;
          ctx.beginPath(); ctx.moveTo(0, -4); ctx.bezierCurveTo(-14, -13, -30, -11, -38, 0); ctx.bezierCurveTo(-30, 11, -14, 10, 0, 5); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.restore();
          const drawLeg = (lx, sw, c) => {
            ctx.save(); ctx.translate(lx, -15); ctx.rotate(sw * 0.065);
            ctx.fillStyle = c; ctx.strokeStyle = "#6e4016"; ctx.lineWidth = 1.3;
            ctx.beginPath(); ctx.roundRect(-4.2, 0, 8.4, isBaby ? 13 : 18, 4); ctx.fill(); ctx.stroke(); ctx.restore();
          };
          drawLeg(-13, -legSw, "#d9a259"); drawLeg(12, legSw, "#d9a259");
          // Graceful body + fluffy chest ruff
          const bg = ctx.createLinearGradient(0, -34, 0, -8);
          bg.addColorStop(0, "#fde0a2"); bg.addColorStop(1, "#d99d4e");
          ctx.fillStyle = bg; ctx.strokeStyle = "#6e4016"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(-22, -16); ctx.bezierCurveTo(-20, -32, 4, -34 + br * 0.4, 21, -28 + br * 0.4); ctx.bezierCurveTo(25, -20, 20, -11, 8, -11); ctx.quadraticCurveTo(-10, -10, -22, -16); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.fillStyle = "#fff8eb"; ctx.beginPath(); ctx.ellipse(16, -20, 8, 9, 0.3, 0, Math.PI * 2); ctx.fill();
          drawLeg(-7, legSw, "#f3c77e"); drawLeg(15, -legSw, "#f3c77e");
          // Iconic huge luminous Fennec ears!
          ctx.save(); ctx.translate(20, -30 + br * 0.4); ctx.scale(headScale, headScale);
          [[-8, -14, -0.34], [6, -15, 0.34]].forEach(([ex, ey, rot]) => {
            ctx.save(); ctx.translate(ex, ey); ctx.rotate(rot);
            const eg = ctx.createLinearGradient(0, 6, 0, -28); eg.addColorStop(0, "#f5cb86"); eg.addColorStop(1, "#d69447");
            ctx.fillStyle = eg; ctx.strokeStyle = "#6e4016"; ctx.lineWidth = 1.3;
            ctx.beginPath(); ctx.moveTo(-7, 6); ctx.bezierCurveTo(-11, -12, -5, -28, 0, -30); ctx.bezierCurveTo(5, -28, 11, -12, 7, 6); ctx.closePath(); ctx.fill(); ctx.stroke();
            const eig = ctx.createLinearGradient(0, 2, 0, -22); eig.addColorStop(0, "#fde0dc"); eig.addColorStop(1, "#f7b2a4");
            ctx.fillStyle = eig; ctx.beginPath(); ctx.moveTo(-3.8, 3); ctx.quadraticCurveTo(-5, -14, 0, -23); ctx.quadraticCurveTo(5, -14, 3.8, 3); ctx.closePath(); ctx.fill();
            ctx.restore();
          });
          ctx.fillStyle = "#f7cf8d"; ctx.strokeStyle = "#6e4016"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(-14, -3); ctx.quadraticCurveTo(-14, -14, 0, -14); ctx.quadraticCurveTo(13, -14, 16, -2); ctx.quadraticCurveTo(21, 3, 15, 8); ctx.quadraticCurveTo(0, 13, -12, 8); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.fillStyle = isElder ? "#e5eaf0" : "#fff9ef"; ctx.beginPath(); ctx.ellipse(5, 5, 11.5, 6.2, 0, 0, Math.PI * 2); ctx.fill();
          drawEye(-4, -1, isBaby ? 3.7 : 3.0, "#f59e0b", "#78350f", happy, blink, sleeping);
          drawEye(8, -1, isBaby ? 3.7 : 3.0, "#f59e0b", "#78350f", happy, blink, sleeping);
          ctx.fillStyle = "#2b170c"; ctx.beginPath(); ctx.ellipse(15.5, 2.2, 2.8, 2.0, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();

        } else if (ent.id === "barn_owl") {
          const flap = sleeping ? -0.15 : Math.sin(tTime * (isBaby ? 13 : 10.5) + ent.phase) * 0.58;
          // Back sweeping scalloped plumage wing
          const drawWing = (ox, oy, ang, flipW, cA, cB) => {
            ctx.save(); ctx.translate(ox, oy); ctx.rotate(ang); ctx.scale(flipW, 1);
            const wg = ctx.createLinearGradient(0, 0, -34, 6); wg.addColorStop(0, cA); wg.addColorStop(1, cB);
            ctx.fillStyle = wg; ctx.strokeStyle = "#475569"; ctx.lineWidth = 1.3;
            ctx.beginPath();
            ctx.moveTo(0, -5); ctx.bezierCurveTo(-14, -16, -32, -12, -38, 1);
            ctx.quadraticCurveTo(-30, 8, -24, 5); ctx.quadraticCurveTo(-18, 11, -12, 6);
            ctx.quadraticCurveTo(-6, 12, 0, 5); ctx.closePath(); ctx.fill(); ctx.stroke();
            ctx.restore();
          };
          drawWing(-6, -15, -0.35 + flap, 1, "#d8c3ad", "#94a3b8");
          // Sculpted pearly breast + tawny dappled back
          const obg = ctx.createRadialGradient(2, -14, 3, 0, -10, 22);
          obg.addColorStop(0, "#ffffff"); obg.addColorStop(0.75, "#f1f5f9"); obg.addColorStop(1, "#cbd5e1");
          ctx.fillStyle = obg; ctx.strokeStyle = "#475569"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(-12, -26); ctx.bezierCurveTo(-20, -12, -16, 6, -4, 9); ctx.bezierCurveTo(10, 10, 18, -8, 12, -25); ctx.closePath(); ctx.fill(); ctx.stroke();
          // Golden chest speckles
          ctx.fillStyle = "#c4a484";
          [[-3, -8], [4, -4], [-5, 0], [3, 3]].forEach(([sx, sy]) => { ctx.beginPath(); ctx.arc(sx, sy, 1.3, 0, Math.PI * 2); ctx.fill(); });
          // Tucked golden talons
          ctx.strokeStyle = "#d97706"; ctx.lineWidth = 2.0;
          ctx.beginPath(); ctx.moveTo(-4, 8); ctx.lineTo(-4, 13); ctx.moveTo(4, 8); ctx.lineTo(4, 13); ctx.stroke();
          // Front wing
          drawWing(-2, -15, -0.18 - flap, 1, "#f1f5f9", "#cbd5e1");
          // Iconic heart-shaped pearl facial disc!
          ctx.save(); ctx.translate(8, -26); ctx.scale(headScale, headScale);
          ctx.fillStyle = "#d9bfa2"; ctx.strokeStyle = "#475569"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.moveTo(0, 12); ctx.bezierCurveTo(-18, 6, -18, -14, 0, -11); ctx.bezierCurveTo(18, -14, 18, 6, 0, 12); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.fillStyle = isElder ? "#eef2f6" : "#fffdf9";
          ctx.beginPath(); ctx.moveTo(0, 9.5); ctx.bezierCurveTo(-14, 4.5, -14, -10.5, 0, -8); ctx.bezierCurveTo(14, -10.5, 14, 4.5, 0, 9.5); ctx.closePath(); ctx.fill();
          drawEye(-4.2, -0.5, isBaby ? 3.5 : 2.9, "#fbbf24", "#1f1208", happy, blink, sleeping);
          drawEye(5.0, -0.5, isBaby ? 3.5 : 2.9, "#fbbf24", "#1f1208", happy, blink, sleeping);
          ctx.fillStyle = "#f59e0b"; ctx.strokeStyle = "#78350f"; ctx.lineWidth = 0.9;
          ctx.beginPath(); ctx.moveTo(0.4, 1.5); ctx.lineTo(4.2, 4.5); ctx.lineTo(0.4, 7.2); ctx.lineTo(-2.0, 4.5); ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.restore();

        } else if (ent.id === "golden_koi") {
          // Articulated S-curve undulating Koi with translucent silk-ribbon fins!
          const sw = Math.sin(tTime * (isBaby ? 11 : isElder ? 4 : 7.5) + ent.phase);
          // Translucent forked caudal tail fin
          ctx.save();
          const finG = ctx.createLinearGradient(-16, -12, -46, -12 + sw * 9);
          finG.addColorStop(0, "rgba(253,224,71,0.92)"); finG.addColorStop(1, "rgba(255,255,255,0.40)");
          ctx.fillStyle = finG; ctx.strokeStyle = "rgba(180,83,9,0.55)"; ctx.lineWidth = 1.0;
          ctx.beginPath();
          ctx.moveTo(-17, -12 + sw * 2);
          ctx.bezierCurveTo(-28, -28 + sw * 7, -42, -24 + sw * 10, -45, -18 + sw * 11);
          ctx.quadraticCurveTo(-36, -11 + sw * 8, -44, -2 + sw * 9);
          ctx.bezierCurveTo(-32, -2 + sw * 5, -24, -8 + sw * 2, -17, -12 + sw * 2);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Silk-ribbon pectoral fins
          ctx.fillStyle = "rgba(255,251,235,0.75)";
          ctx.beginPath(); ctx.moveTo(4, -7); ctx.bezierCurveTo(-4, 6, -16, 4, -13, -6); ctx.closePath(); ctx.fill(); ctx.stroke();
          // Curved koi body gradient
          const kg = ctx.createLinearGradient(-22, -22, 24, -6);
          kg.addColorStop(0, "#f97316"); kg.addColorStop(0.50, "#fde047"); kg.addColorStop(1, "#fffbeb");
          ctx.fillStyle = kg; ctx.strokeStyle = "#9a3412"; ctx.lineWidth = 1.4;
          ctx.beginPath();
          ctx.moveTo(24, -13);
          ctx.bezierCurveTo(18, -25, -4, -25 + sw * 2.5, -20, -12 + sw * 2);
          ctx.bezierCurveTo(-6, -2 + sw * 2.5, 16, -2, 24, -13);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Calico Kohaku vermilion patches
          ctx.fillStyle = "#ea580c";
          ctx.beginPath(); ctx.ellipse(2, -17 + sw * 1.1, 7.5, 4.2, 0.22, 0, Math.PI * 2); ctx.fill();
          ctx.beginPath(); ctx.ellipse(-10, -13 + sw * 1.6, 5.2, 3.6, -0.3, 0, Math.PI * 2); ctx.fill();
          // Delicate golden scale sheen arcs
          ctx.strokeStyle = "rgba(255,255,255,0.45)"; ctx.lineWidth = 0.9;
          [[-3, -12], [5, -11], [11, -12]].forEach(([sx, sy]) => { ctx.beginPath(); ctx.arc(sx, sy + sw * 0.8, 3.2, -0.7, 0.7); ctx.stroke(); });
          // Flowing barbels
          ctx.strokeStyle = "#f59e0b"; ctx.lineWidth = 1.3;
          ctx.beginPath(); ctx.moveTo(22, -10); ctx.quadraticCurveTo(30, -7, 29, -1); ctx.stroke();
          drawEye(15, -15, isBaby ? 3.2 : 2.6, "#38bdf8", "#0c4a6e", happy, blink, sleeping);
          ctx.restore();

        } else if (ent.id === "snow_leopard" || ent.id === "malayan_tiger") {
          const isT = ent.id === "malayan_tiger";
          const cA = isT ? "#fbbf24" : "#f4f8fc";
          const cB = isT ? "#ea580c" : "#cad6e2";
          const cC = isT ? "#9a3412" : "#7c8fa3";
          const outl = isT ? "#3b1706" : "#374759";
          const mark = isT ? "#1a0e06" : "#475569";
          // Royal golden ember halo for Adult/Elder Tiger!
          if (isT) {
            const rg = ctx.createRadialGradient(0, -24, 6, 0, -24, 48);
            rg.addColorStop(0, "rgba(251,191,36,0.22)"); rg.addColorStop(1, "transparent");
            ctx.fillStyle = rg; ctx.beginPath(); ctx.arc(0, -24, 48, 0, Math.PI * 2); ctx.fill();
          }
          // Dramatic sweeping feline tail
          ctx.save(); ctx.translate(-25, -22); ctx.rotate(-0.18 + Math.sin(tTime * 4.2 + ent.phase) * 0.20);
          ctx.strokeStyle = outl; ctx.lineWidth = isT ? 11.5 : 14.5;
          ctx.beginPath(); ctx.moveTo(0, 0); ctx.bezierCurveTo(-16, -12, -32, -14, -40, -2); ctx.stroke();
          ctx.strokeStyle = cA; ctx.lineWidth = isT ? 8.5 : 11.5;
          ctx.beginPath(); ctx.moveTo(0, 0); ctx.bezierCurveTo(-16, -12, -32, -14, -40, -2); ctx.stroke();
          ctx.strokeStyle = mark; ctx.lineWidth = isT ? 4 : 5;
          [[-12, -6], [-23, -10], [-34, -7]].forEach(([tx, ty]) => { ctx.beginPath(); ctx.moveTo(tx, ty - 2); ctx.lineTo(tx + 2, ty + 3); ctx.stroke(); });
          ctx.restore();
          // Muscular feline limbs
          const drawLeg = (lx, sw, col) => {
            ctx.save(); ctx.translate(lx, -16); ctx.rotate(sw * 0.065);
            ctx.fillStyle = col; ctx.strokeStyle = outl; ctx.lineWidth = 1.4;
            ctx.beginPath(); ctx.moveTo(-6, 0); ctx.lineTo(-7, isBaby ? 13 : 19); ctx.quadraticCurveTo(-2, isBaby ? 17 : 22, 7, isBaby ? 16 : 21); ctx.lineTo(7, 0); ctx.closePath(); ctx.fill(); ctx.stroke();
            ctx.restore();
          };
          drawLeg(-17, -legSw, cC); drawLeg(14, legSw, cC);
          // Muscular arched big-cat body!
          const fg = ctx.createLinearGradient(0, -40, 0, -10);
          fg.addColorStop(0, cA); fg.addColorStop(0.65, cB); fg.addColorStop(1, cC);
          ctx.fillStyle = fg; ctx.strokeStyle = outl; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(-26, -18);
          ctx.bezierCurveTo(-26, -34, -10, -35 + br * 0.4, 8, -37 + br * 0.4);
          ctx.bezierCurveTo(22, -39, 28, -28, 24, -15);
          ctx.quadraticCurveTo(0, -11, -26, -18);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          // Cream belly underside
          ctx.fillStyle = isT ? "#fff6e5" : "#ffffff";
          ctx.beginPath(); ctx.ellipse(0, -14.5, 20, 4.5, 0, 0, Math.PI * 2); ctx.fill();
          // Flame stripes (Tiger) OR multi-tone rosettes (Snow Leopard)!
          if (isT) {
            ctx.fillStyle = mark;
            [[-15, -31, 3.6, 13], [-5, -34, 4.0, 15], [6, -35, 3.8, 16], [16, -32, 3.2, 12]].forEach(([sx, sy, wS, hS]) => {
              ctx.beginPath(); ctx.moveTo(sx, sy); ctx.quadraticCurveTo(sx + wS, sy + hS * 0.5, sx - 1, sy + hS); ctx.quadraticCurveTo(sx - wS * 0.7, sy + hS * 0.45, sx, sy); ctx.fill();
            });
          } else {
            [[-13, -24], [-1, -28], [12, -23], [4, -19]].forEach(([rx, ry]) => {
              ctx.fillStyle = "rgba(100,116,139,0.28)"; ctx.beginPath(); ctx.ellipse(rx, ry, 4.8, 3.5, 0.2, 0, Math.PI * 2); ctx.fill();
              ctx.strokeStyle = mark; ctx.lineWidth = 1.9; ctx.beginPath(); ctx.arc(rx, ry, 4.0, 0.4, Math.PI * 1.85); ctx.stroke();
            });
          }
          drawLeg(-10, legSw, cA); drawLeg(18, -legSw, cA);
          // Regal feline head with cheek ruff & forehead crown mark
          ctx.save(); ctx.translate(25, -35 + br * 0.4); ctx.scale(headScale, headScale);
          [[-9, -13], [8, -13]].forEach(([ex, ey]) => {
            ctx.fillStyle = cA; ctx.strokeStyle = outl; ctx.lineWidth = 1.4;
            ctx.beginPath(); ctx.arc(ex, ey, 6.2, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
            ctx.fillStyle = isT ? "#fef3c7" : "#f8fafc"; ctx.beginPath(); ctx.arc(ex, ey, 3.2, 0, Math.PI * 2); ctx.fill();
          });
          // Ruff mane silhouette
          ctx.fillStyle = isT ? "#fde68a" : "#ffffff";
          ctx.beginPath(); ctx.ellipse(-10, 4, 9, 6.5, -0.2, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = fg; ctx.strokeStyle = outl; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(-17, -4); ctx.quadraticCurveTo(-16, -16, 0, -16);
          ctx.quadraticCurveTo(16, -16, 17, -4);
          ctx.quadraticCurveTo(21, 5, 13, 11);
          ctx.quadraticCurveTo(0, 15, -13, 11);
          ctx.quadraticCurveTo(-21, 5, -17, -4);
          ctx.closePath(); ctx.fill(); ctx.stroke();
          ctx.fillStyle = isElder ? "#e2e8f0" : "#ffffff";
          ctx.beginPath(); ctx.ellipse(4, 5.5, 9.8, 6.0, 0, 0, Math.PI * 2); ctx.fill();
          if (isT) {
            // Iconic Tiger forehead 王 crown mark + cheek stripes!
            ctx.strokeStyle = mark; ctx.lineWidth = 2.0;
            ctx.beginPath();
            ctx.moveTo(-3, -12); ctx.lineTo(5, -12);
            ctx.moveTo(-2, -8); ctx.lineTo(4, -8);
            ctx.moveTo(1, -12); ctx.lineTo(1, -6);
            ctx.moveTo(-14, 1); ctx.lineTo(-8, 3);
            ctx.moveTo(-14, 5); ctx.lineTo(-8, 6);
            ctx.stroke();
          }
          drawEye(-4, -1.5, isBaby ? 3.7 : 3.1, isT ? "#f59e0b" : "#38bdf8", isT ? "#78350f" : "#0c4a6e", happy, blink, sleeping);
          drawEye(9, -1.5, isBaby ? 3.7 : 3.1, isT ? "#f59e0b" : "#38bdf8", isT ? "#78350f" : "#0c4a6e", happy, blink, sleeping);
          ctx.fillStyle = isT ? "#f43f5e" : "#475569"; ctx.beginPath(); ctx.ellipse(4.5, 4.0, 3.5, 2.3, 0, 0, Math.PI * 2); ctx.fill();
          ctx.restore();

        } else if (ent.id === "malayan_tapir") {
          const drawLeg = (lx, sw, c) => {
            ctx.save(); ctx.translate(lx, -16); ctx.rotate(sw * 0.05);
            ctx.fillStyle = c; ctx.strokeStyle = "#0b0d12"; ctx.lineWidth = 1.4;
            ctx.beginPath(); ctx.roundRect(-6.8, 0, 13.6, isBaby ? 15 : 20, 5); ctx.fill(); ctx.stroke(); ctx.restore();
          };
          drawLeg(-17, -legSw, "#161a22"); drawLeg(15, legSw, "#161a22");
          // Rounded rainforest body with glossy pearl saddle blanket!
          const tg = ctx.createLinearGradient(0, -40, 0, -10); tg.addColorStop(0, "#3a4252"); tg.addColorStop(1, "#181c24");
          ctx.fillStyle = tg; ctx.strokeStyle = "#0a0d12"; ctx.lineWidth = 1.5;
          ctx.beginPath(); ctx.ellipse(0, -24 + br * 0.5, 31, 18.5, 0, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
          const sdg = ctx.createLinearGradient(-16, -42, 4, -8); sdg.addColorStop(0, "#ffffff"); sdg.addColorStop(1, "#d8e0e8");
          ctx.fillStyle = sdg; ctx.beginPath(); ctx.ellipse(-5, -24 + br * 0.5, 17, 17.5, 0, 0, Math.PI * 2); ctx.fill();
          drawLeg(-11, legSw, "#252b36"); drawLeg(19, -legSw, "#252b36");
          ctx.save(); ctx.translate(27, -30 + br * 0.5); ctx.scale(headScale, headScale);
          ctx.fillStyle = "#252b36"; ctx.strokeStyle = "#0a0d12"; ctx.lineWidth = 1.4;
          ctx.beginPath(); ctx.arc(-6, -13, 6.2, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
          ctx.fillStyle = "#f8fafc"; ctx.beginPath(); ctx.arc(-6, -15, 2.7, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = tg; ctx.beginPath(); ctx.ellipse(0, 0, 17.5, 14, 0.08, 0, Math.PI * 2); ctx.fill(); ctx.stroke();
          // Articulated wiggling proboscis snout
          const snW = Math.sin(tTime * 5 + ent.phase) * 2.2;
          ctx.beginPath(); ctx.moveTo(11, -3); ctx.bezierCurveTo(25, 0 + snW, 27, 10 + snW, 20, 13 + snW); ctx.quadraticCurveTo(13, 13, 10, 6); ctx.closePath(); ctx.fill(); ctx.stroke();
          drawEye(3, -3, isBaby ? 3.5 : 2.9, "#6ee7b7", "#064e3b", happy, blink, sleeping);
          ctx.restore();

        } else {
          // Celestial Stag — Noble Cosmic Deer with Constellation Lines, Crystalline Antlers & Orbiting Lunar Orb!
          const halo = ctx.createRadialGradient(0, -34, 8, 0, -34, 54);
          halo.addColorStop(0, "rgba(251,191,36,0.22)"); halo.addColorStop(0.6, "rgba(167,139,250,0.16)"); halo.addColorStop(1, "transparent");
          ctx.fillStyle = halo; ctx.beginPath(); ctx.arc(0, -34, 54, 0, Math.PI * 2); ctx.fill();
          const drawLeg = (lx, sw, c) => {
            ctx.save(); ctx.translate(lx, -18); ctx.rotate(sw * 0.065);
            ctx.fillStyle = c; ctx.strokeStyle = "#fde68a"; ctx.lineWidth = 1.0;
            ctx.beginPath(); ctx.roundRect(-3.8, 0, 7.6, isBaby ? 17 : 23, 3.5); ctx.fill(); ctx.stroke();
            ctx.fillStyle = "#fde047"; ctx.fillRect(-3.8, isBaby ? 14 : 19, 7.6, 4);
            ctx.restore();
          };
          drawLeg(-15, -legSw, "#4c1d95"); drawLeg(12, legSw, "#4c1d95");
          // Graceful royal body + snowy chest ruff
          const sg = ctx.createLinearGradient(-26, -38, 26, -12);
          sg.addColorStop(0, "#5b21b6"); sg.addColorStop(0.55, "#8b5cf6"); sg.addColorStop(1, "#c4b5fd");
          ctx.fillStyle = sg; ctx.strokeStyle = "#fde68a"; ctx.lineWidth = 1.5;
          ctx.beginPath();
          ctx.moveTo(-25, -20); ctx.bezierCurveTo(-24, -36, -6, -36 + br * 0.4, 14, -38 + br * 0.4);
          ctx.bezierCurveTo(26, -40, 29, -24, 18, -16); ctx.quadraticCurveTo(0, -13, -25, -20); ctx.closePath(); ctx.fill(); ctx.stroke();
          // Glowing connected constellation on flank!
          const pts = [[-13, -24], [-4, -30], [5, -23], [11, -29]];
          ctx.strokeStyle = "rgba(253,224,71,0.55)"; ctx.lineWidth = 1.1;
          ctx.beginPath(); pts.forEach(([x, y], i) => i ? ctx.lineTo(x, y) : ctx.moveTo(x, y)); ctx.stroke();
          pts.forEach(([x, y]) => { ctx.fillStyle = "#fef08a"; ctx.beginPath(); ctx.arc(x, y, 2.1, 0, Math.PI * 2); ctx.fill(); });
          // Flowing white crescent tail
          ctx.fillStyle = "#f5d0fe"; ctx.beginPath(); ctx.ellipse(-26, -24, 6, 4, -0.6, 0, Math.PI * 2); ctx.fill();
          drawLeg(-8, legSw, "#7c3aed"); drawLeg(17, -legSw, "#7c3aed");
          // Graceful neck + majestic crystalline golden antlers + pulsing lunar orb!
          ctx.save(); ctx.translate(21, -43 + br * 0.4); ctx.scale(headScale, headScale);
          ctx.strokeStyle = "#fde68a"; ctx.lineWidth = 3.2; ctx.lineCap = "round";
          ctx.beginPath();
          ctx.moveTo(-2, -10); ctx.quadraticCurveTo(-8, -24, -18, -32);
          ctx.moveTo(-8, -22); ctx.lineTo(-4, -35);
          ctx.moveTo(6, -10); ctx.quadraticCurveTo(12, -25, 22, -31);
          ctx.moveTo(12, -23); ctx.lineTo(9, -36);
          ctx.stroke();
          const pulse = 1 + Math.sin(tTime * 3.5) * 0.14;
          const mg = ctx.createRadialGradient(2, -30, 1, 2, -30, 15 * pulse);
          mg.addColorStop(0, "rgba(254,249,195,0.98)"); mg.addColorStop(0.5, "rgba(251,191,36,0.45)"); mg.addColorStop(1, "transparent");
          ctx.fillStyle = mg; ctx.beginPath(); ctx.arc(2, -30, 15 * pulse, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = "#fef9c3"; ctx.beginPath(); ctx.arc(2, -30, 4.8, 0, Math.PI * 2); ctx.fill();
          ctx.fillStyle = "#a78bfa"; ctx.strokeStyle = "#fde68a"; ctx.lineWidth = 1.5;
          ctx.beginPath(); ctx.moveTo(-11, -6); ctx.quadraticCurveTo(0, -14, 15, -4); ctx.quadraticCurveTo(19, 3, 12, 8); ctx.quadraticCurveTo(-2, 11, -11, 3); ctx.closePath(); ctx.fill(); ctx.stroke();
          drawEye(5.5, -2.5, isBaby ? 3.5 : 2.9, "#fde047", "#7c3aed", happy, blink, sleeping);
          ctx.restore();
        }
        ctx.restore();

        // Cozy status bubble: Elder Zzz nap OR Hungry/Low Vitality warning
        const vit = Math.round(owned?.vitality ?? 100);
        if (sleeping) {
          ctx.font = "bold 14px serif"; ctx.textAlign = "center"; ctx.fillStyle = "#fde68a";
          ctx.fillText("💤", p.x + 14, p.y - 46 * sc - Math.sin(tTime * 2) * 4);
        } else if (vit < 40) {
          ctx.font = "bold 10px monospace"; ctx.textAlign = "center";
          ctx.fillStyle = vit < 15 ? "#fb7185" : "#fbbf24";
          ctx.fillText(vit < 15 ? "💔 Low Vit!" : "🍖 Hungry", p.x, p.y - 48 * sc);
        }
      }

      function render(ts) {
        if (!alive) return;
        const dt = Math.min(0.05, (ts - lastTs) / 1000);
        lastTs = ts; tTime += dt;
        const st = getGameState();
        const unlockedSet = new Set(st.unlockedBiomes || ["bamboo"]);
        const harvestTotal = pendingHarvestStars();

        // Smooth camera glide
        cam.x += (gameCamTarget.x - cam.x) * Math.min(1, dt * 6.5);
        cam.y += (gameCamTarget.y - cam.y) * Math.min(1, dt * 6.5);
        cam.zoom += (gameCamTarget.zoom - cam.zoom) * Math.min(1, dt * 6.5);

        const rect = canvas.getBoundingClientRect();
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const W = Math.max(200, Math.round(rect.width * dpr));
        const H = Math.max(200, Math.round(rect.height * dpr));
        if (canvas.width !== W || canvas.height !== H) { canvas.width = W; canvas.height = H; }
        const w = rect.width, h = rect.height;

        ctx.save(); ctx.scale(dpr, dpr);
        const mood = GAME_MOODS.find(m => m.id === st.mood) || GAME_MOODS[0];
        const bg = ctx.createLinearGradient(0, 0, 0, h);
        bg.addColorStop(0, mood.sky[0]); bg.addColorStop(1, mood.sky[1]);
        ctx.fillStyle = bg; ctx.fillRect(0, 0, w, h);

        // Starfield backdrop
        for (const s of starsBg) {
          ctx.fillStyle = `rgba(255,255,255,${(0.28 + 0.35 * Math.sin(tTime * 1.8 + s.ph)).toFixed(3)})`;
          ctx.beginPath(); ctx.arc(s.x * w, s.y * h, s.r, 0, Math.PI * 2); ctx.fill();
        }
        const og = ctx.createRadialGradient(w * 0.84, h * 0.18, 6, w * 0.84, h * 0.18, 120);
        og.addColorStop(0, mood.orb + "66"); og.addColorStop(1, "transparent");
        ctx.fillStyle = og; ctx.beginPath(); ctx.arc(w * 0.84, h * 0.18, 120, 0, Math.PI * 2); ctx.fill();

        // World transform
        ctx.save();
        ctx.translate(w * 0.5, h * 0.52);
        ctx.scale(cam.zoom, cam.zoom);
        ctx.translate(-cam.x, -cam.y);

        // Glowing arched sky-bridges connecting all 6 islands
        ctx.save();
        for (const [aid, bid] of WORLD_BRIDGES) {
          const a = BIOME_BY_ID[aid], b = BIOME_BY_ID[bid];
          const bothOpen = unlockedSet.has(aid) && unlockedSet.has(bid);
          ctx.strokeStyle = bothOpen ? "rgba(251,191,36,0.42)" : "rgba(148,163,184,0.18)";
          ctx.lineWidth = bothOpen ? 4 : 2.5;
          ctx.setLineDash(bothOpen ? [] : [8, 8]);
          ctx.beginPath(); ctx.moveTo(a.wx, a.wy); ctx.quadraticCurveTo((a.wx + b.wx) * 0.5, (a.wy + b.wy) * 0.5 - 26, b.wx, b.wy); ctx.stroke();
        }
        ctx.setLineDash([]); ctx.restore();

        // Draw all 6 biome islands back-to-front by Y
        const orderedBiomes = [...BIOME_DEFS].sort((a, b) => a.wy - b.wy);
        for (const b of orderedBiomes) {
          const open = unlockedSet.has(b.id);
          const floatY = Math.sin(tTime * 1.1 + b.wx * 0.01) * 3.5;
          ctx.save(); ctx.translate(0, floatY);
          const top = isoLocal(b, -0.9, -0.9), right = isoLocal(b, 0.9, -0.9), bot = isoLocal(b, 0.9, 0.9), left = isoLocal(b, -0.9, 0.9);
          // Shadow
          ctx.fillStyle = "rgba(0,0,0,0.32)"; ctx.beginPath(); ctx.ellipse(b.wx, b.wy + ISL_HH + ISL_DEPTH + 18, ISL_HW * 0.72, 22, 0, 0, Math.PI * 2); ctx.fill();
          // Sides
          ctx.fillStyle = open ? b.edgeL : "#273038";
          ctx.beginPath(); ctx.moveTo(left.x, left.y); ctx.lineTo(bot.x, bot.y); ctx.lineTo(bot.x, bot.y + ISL_DEPTH); ctx.lineTo(left.x, left.y + ISL_DEPTH); ctx.closePath(); ctx.fill();
          ctx.fillStyle = open ? b.edgeR : "#1a2128";
          ctx.beginPath(); ctx.moveTo(right.x, right.y); ctx.lineTo(bot.x, bot.y); ctx.lineTo(bot.x, bot.y + ISL_DEPTH); ctx.lineTo(right.x, right.y + ISL_DEPTH); ctx.closePath(); ctx.fill();
          // Surface
          const tg = ctx.createLinearGradient(top.x, top.y, bot.x, bot.y);
          tg.addColorStop(0, open ? b.topA : "#3b4652"); tg.addColorStop(1, open ? b.topB : "#262f38");
          ctx.fillStyle = tg;
          ctx.beginPath(); ctx.moveTo(top.x, top.y); ctx.lineTo(right.x, right.y); ctx.lineTo(bot.x, bot.y); ctx.lineTo(left.x, left.y); ctx.closePath(); ctx.fill();
          // Border ring glow if focused
          ctx.strokeStyle = st.focusBiome === b.id ? "#fde047" : (open ? "rgba(255,255,255,0.22)" : "rgba(148,163,184,0.25)");
          ctx.lineWidth = st.focusBiome === b.id ? 2.5 : 1.2;
          ctx.stroke();

          if (open) {
            if (b.id === "pond") {
              const lp = isoLocal(b, 0.35, -0.2); ctx.fillStyle = "#16a34a"; ctx.beginPath(); ctx.ellipse(lp.x, lp.y, 13, 6.5, 0.2, 0.3, Math.PI * 2); ctx.fill();
              ctx.fillStyle = "#f472b6"; ctx.beginPath(); ctx.arc(lp.x + 2, lp.y - 2, 3.6, 0, Math.PI * 2); ctx.fill();
            }
            // Island label banner
            ctx.font = "bold 11px system-ui, sans-serif"; ctx.textAlign = "center";
            ctx.fillStyle = "rgba(8,18,14,0.72)"; ctx.beginPath(); ctx.roundRect(b.wx - 50, b.wy + ISL_HH + 32, 100, 19, 9); ctx.fill();
            ctx.fillStyle = b.color; ctx.fillText(`${b.icon} ${b.short}`, b.wx, b.wy + ISL_HH + 45);
            if (harvestTotal >= 2 && b.id === (st.unlockedBiomes?.[0] || "bamboo")) {
              const bobH = Math.sin(tTime * 3.2) * 3;
              ctx.fillStyle = "rgba(251,191,36,0.92)"; ctx.beginPath(); ctx.roundRect(b.wx - 34, b.wy - 88 + bobH, 68, 20, 10); ctx.fill();
              ctx.fillStyle = "#1c1204"; ctx.font = "bold 10px monospace"; ctx.fillText(`+${harvestTotal} ★`, b.wx, b.wy - 74 + bobH);
            }
            // Animate & depth-sort entities inside THIS island!
            const bEnts = entities.filter(e => e.biomeId === b.id);
            for (const e of bEnts) {
              const owned = st.cards?.[e.id];
              if (e.petTimer > 0) e.petTimer -= dt;
              if (e.kind !== "animal" || owned?.status === "spirit") continue;
              const stg = lifeStageInfo(owned, "animal");
              if (stg.idx === 3) {
                if (e.napTimer > 0) { e.napTimer -= dt; continue; }
                else if (Math.random() < dt * 0.08) { e.napTimer = 3.2 + Math.random() * 2.5; continue; }
              }
              const dx = e.tx - e.x, dy = e.ty - e.y, dist = Math.hypot(dx, dy);
              if (e.wait > 0) {
                e.wait -= dt;
                if (e.wait <= 0) { e.tx = (Math.random() - 0.5) * 0.90; e.ty = -0.05 + (Math.random() - 0.35) * 0.70; }
              } else if (dist > 0.03) {
                const spd = stg.idx === 0 ? 0.25 : stg.idx === 1 ? 0.22 : stg.idx === 2 ? 0.19 : 0.11;
                e.x += (dx / dist) * Math.min(dist, spd * dt);
                e.y += (dy / dist) * Math.min(dist, spd * dt);
                const sdx = dx - dy; if (Math.abs(sdx) > 0.002) e.facing = sdx >= 0 ? 1 : -1;
                e.phase += dt * (stg.idx === 0 ? 13 : stg.idx === 1 ? 10 : stg.idx === 2 ? 8 : 5);
              } else e.wait = stg.idx === 0 ? 0.35 + Math.random() * 0.5 : 0.8 + Math.random() * 1.1;
              e.flipSmooth += (e.facing - e.flipSmooth) * Math.min(1, dt * 11);
              if (e.jumpY > 0 || e.jumpVel > 0) { e.jumpY += e.jumpVel * dt; e.jumpVel -= 760 * dt; if (e.jumpY <= 0) { e.jumpY = 0; e.jumpVel = 0; } }
            }
            bEnts.sort((e1, e2) => (e1.x + e1.y) - (e2.x + e2.y));
            for (const e of bEnts) {
              const owned = st.cards?.[e.id];
              if (e.kind === "tree") drawTree(b, e, owned);
              else drawAnimal(b, e, owned);
            }
          } else {
            // Misty Locked Island badge
            ctx.fillStyle = "rgba(10,16,24,0.78)"; ctx.strokeStyle = "rgba(251,191,36,0.55)"; ctx.lineWidth = 1.5;
            ctx.beginPath(); ctx.roundRect(b.wx - 64, b.wy - 22, 128, 44, 14); ctx.fill(); ctx.stroke();
            ctx.font = "bold 12px system-ui, sans-serif"; ctx.textAlign = "center"; ctx.fillStyle = "#fef3c7";
            ctx.fillText(`🔒 ${b.short}`, b.wx, b.wy - 3);
            ctx.font = "bold 11px monospace"; ctx.fillStyle = "#fbbf24";
            ctx.fillText(`Unlock · ${b.cost} ★`, b.wx, b.wy + 13);
          }
          ctx.restore();
        }

        // World-space heart/sparkle particles
        for (let i = particles.length - 1; i >= 0; i--) {
          const pt = particles[i]; pt.life -= dt * 0.95; pt.y -= dt * 36; pt.x += pt.vx * dt;
          if (pt.life <= 0) { particles.splice(i, 1); continue; }
          ctx.save(); ctx.globalAlpha = Math.max(0, pt.life); ctx.font = "18px serif"; ctx.textAlign = "center";
          ctx.fillText(pt.ch, pt.x, pt.y); ctx.restore();
        }

        ctx.restore();
        ctx.restore();
        raf = requestAnimationFrame(render);
      }

      // Pan / Zoom / Click hit-testing
      function screenToWorld(sx, sy) {
        const r = canvas.getBoundingClientRect();
        return { x: (sx - r.width * 0.5) / cam.zoom + cam.x, y: (sy - r.height * 0.52) / cam.zoom + cam.y };
      }
      canvas.addEventListener("pointerdown", (e) => {
        dragging = true; dragMoved = false; dragStartX = e.clientX; dragStartY = e.clientY;
        camStartX = gameCamTarget.x; camStartY = gameCamTarget.y;
        canvas.setPointerCapture(e.pointerId);
      });
      canvas.addEventListener("pointermove", (e) => {
        if (!dragging) return;
        const dx = e.clientX - dragStartX, dy = e.clientY - dragStartY;
        if (Math.hypot(dx, dy) > 5) dragMoved = true;
        gameCamTarget.x = Math.max(-460, Math.min(460, camStartX - dx / cam.zoom));
        gameCamTarget.y = Math.max(-360, Math.min(320, camStartY - dy / cam.zoom));
      });
      canvas.addEventListener("pointerup", (e) => {
        if (!dragging) return;
        dragging = false;
        if (dragMoved) return;
        const r = canvas.getBoundingClientRect();
        const wp = screenToWorld(e.clientX - r.left, e.clientY - r.top);
        const stNow = getGameState();
        const unlocked = new Set(stNow.unlockedBiomes || ["bamboo"]);

        // 1. Check locked island click -> unlock!
        for (const b of BIOME_DEFS) {
          if (unlocked.has(b.id)) continue;
          if (Math.abs(wp.x - b.wx) < 92 && Math.abs(wp.y - b.wy) < 50) {
            if ((stNow.stars || 0) < b.cost) { showGameToast(`Need ${b.cost} ★ to unlock ${b.name}!`); return; }
            stNow.stars -= b.cost;
            stNow.unlockedBiomes.push(b.id);
            if (!stNow.placed[b.id]) stNow.placed[b.id] = [];
            for (const cid of Object.keys(stNow.cards || {})) {
              if (GAME_BY_ID[cid]?.biome === b.id && !stNow.placed[b.id].includes(cid)) stNow.placed[b.id].push(cid);
            }
            gameAward(0, 45, `🎉 Unlocked ${b.name}!`);
            renderPanel(false, true); return;
          }
        }
        // 2. Check entity click (pet/water/revive!)
        let best = null, bestD = 42;
        for (const ent of entities) {
          const b = BIOME_BY_ID[ent.biomeId];
          if (!b || !unlocked.has(b.id)) continue;
          const ep = isoLocal(b, ent.x, ent.y);
          const d = Math.hypot(wp.x - ep.x, wp.y - (ep.y - 18));
          if (d < bestD) { best = { ent, b, ep }; bestD = d; }
        }
        if (best) {
          const owned = stNow.cards?.[best.ent.id];
          if (owned?.status === "spirit") {
            showGameToast(`👻 ${GAME_BY_ID[best.ent.id].name} is a Spirit! Scroll to their card to Revive (60★) or Reborn (30★).`);
            gameDeckFilter = "spirit"; renderPanel(false, true); return;
          }
          best.ent.petTimer = 1.6; best.ent.napTimer = 0;
          if (best.ent.kind === "animal") best.ent.jumpVel = 240;
          const pk = getActivePerks(stNow);
          const cdOk = !owned?.pettedAt || (Date.now() - owned.pettedAt) > 30000;
          if (owned && cdOk) {
            owned.pettedAt = Date.now();
            if (best.ent.kind === "animal") { owned.vitality = Math.min(100, (owned.vitality ?? 100) + 8); owned.lastCareAt = Date.now(); }
            const gain = Math.round(5 * pk.petMul);
            gameAward(gain, 8, `💖 ${GAME_BY_ID[best.ent.id].name} (${lifeStageInfo(owned, best.ent.kind).label}) loved that! +${gain} ★`);
          } else playGameTone(659.25, 0.12, "sine", 0.06);
          for (let i = 0; i < 6; i++) particles.push({ ch: best.ent.kind === "animal" ? "💖" : "✨", x: best.ep.x + (Math.random() - 0.5) * 28, y: best.ep.y - 26, vx: (Math.random() - 0.5) * 32, life: 1.0 });
          if (hoverTip) { hoverTip.textContent = `${GAME_BY_ID[best.ent.id].name} · ${lifeStageInfo(owned, best.ent.kind).label}${best.ent.kind === "animal" ? ` · Vitality ${Math.round(owned?.vitality ?? 100)}%` : ""}`; hoverTip.classList.remove("hidden"); setTimeout(() => hoverTip.classList.add("hidden"), 2200); }
        }
      });
      canvas.addEventListener("wheel", (e) => {
        e.preventDefault();
        gameCamTarget.zoom = Math.max(0.55, Math.min(1.85, gameCamTarget.zoom * (e.deltaY < 0 ? 1.12 : 0.89)));
      }, { passive: false });

      raf = requestAnimationFrame(render);
      gameStopFn = () => {
        alive = false; cancelAnimationFrame(raf);
        if (gameTimerInterval) { clearInterval(gameTimerInterval); gameTimerInterval = null; }
      };
    }

    function bindGameEvents(panel) {
      document.querySelectorAll('[data-game-reveal-portal="1"]').forEach(el => el.remove());
      const _rm = document.getElementById("gameRevealModal");
      if (_rm && _rm.parentElement !== document.body) { _rm.setAttribute("data-game-reveal-portal", "1"); document.body.appendChild(_rm); }
      _rm?.addEventListener("click", (e) => { if (e.target === _rm) { gameRevealCard = null; _rm.remove(); renderPanel(false, true); } });
      document.getElementById("revealCloseBtn")?.addEventListener("click", () => { gameRevealCard = null; document.querySelectorAll('[data-game-reveal-portal="1"]').forEach(el => el.remove()); renderPanel(false, true); });
      document.getElementById("revealVisitBtn")?.addEventListener("click", () => {
        const b = gameRevealCard?.card?.biome;
        gameRevealCard = null; document.querySelectorAll('[data-game-reveal-portal="1"]').forEach(el => el.remove());
        if (b) { getGameState().focusBiome = b; saveGameState(); gameCamCtrl?.focus(b); }
        renderPanel(false, true);
      });

      // Smooth camera focus pills (no canvas flicker!)
      panel.querySelectorAll("[data-world-focus]").forEach(btn => {
        btn.addEventListener("click", () => {
          const bid = btn.dataset.worldFocus;
          getGameState().focusBiome = bid;
          saveGameState();
          gameCamCtrl?.focus(bid);
          panel.querySelectorAll("[data-world-focus]").forEach(b => {
            const on = b === btn;
            b.classList.toggle("btn-primary-solid", on);
          });
        });
      });
      document.getElementById("camZoomIn")?.addEventListener("click", () => gameCamCtrl?.zoomBy(1.18));
      document.getElementById("camZoomOut")?.addEventListener("click", () => gameCamCtrl?.zoomBy(0.84));
      document.getElementById("camZoomFit")?.addEventListener("click", () => { getGameState().focusBiome = "world"; gameCamCtrl?.focus("world"); });

      document.getElementById("gameFeedAllBtn")?.addEventListener("click", () => {
        const st = getGameState();
        const pk = getActivePerks(st);
        const hungry = Object.entries(st.cards || {}).filter(([id, o]) => GAME_BY_ID[id]?.kind === "animal" && o.status !== "spirit" && (o.vitality ?? 100) < 75);
        const cost = hungry.length * pk.feedCost;
        if ((st.stars || 0) < cost) { showGameToast(`Need ${cost} ★ to feed all ${hungry.length} animals!`); return; }
        st.stars -= cost;
        for (const [, o] of hungry) { o.vitality = 100; o.lastCareAt = Date.now(); o.xp = (o.xp || 0) + 18; while (o.level < 10 && o.xp >= cardXpNeeded(o.level)) { o.xp -= cardXpNeeded(o.level); o.level += 1; } }
        gameAward(0, 15, `🍎 Fed all ${hungry.length} animals back to 100% Vitality!`);
        renderPanel(false, true);
      });
      document.getElementById("gameHarvestBtn")?.addEventListener("click", () => {
        const amt = pendingHarvestStars(); if (amt <= 0) return;
        getGameState().lastHarvestAt = Date.now();
        gameAward(amt, Math.round(amt * 0.5), `✨ Collected +${amt} ★ from your archipelago!`);
        renderPanel(false, true);
      });
      document.getElementById("gameSfxBtn")?.addEventListener("click", () => { const st = getGameState(); st.sfx = !st.sfx; saveGameState(); renderPanel(false, true); });
      panel.querySelectorAll("[data-game-mood]").forEach(btn => { btn.addEventListener("click", () => { getGameState().mood = btn.dataset.gameMood; saveGameState(); renderPanel(false, true); }); });

      // Egg Hatchery
      document.getElementById("gameNewEggBtn")?.addEventListener("click", () => {
        const st = getGameState(), pk = getActivePerks(st);
        if ((st.eggs || []).length >= 4) { showGameToast("All 4 hatchery nests are full!"); return; }
        if ((st.eggTokens || 0) > 0) st.eggTokens -= 1;
        else if ((st.stars || 0) >= 45) st.stars -= 45;
        else { showGameToast("Need an Egg Token or 45 ★!"); return; }
        const card = rollSpeciesByKind("animal");
        const sec = Math.max(30, Math.round(RARITY_META[card.rarity].eggSec / pk.hatchSpeedMul));
        const now = Date.now();
        st.eggs.push({ uid: `egg_${now}_${Math.random().toString(36).slice(2, 6)}`, cardId: card.id, startedAt: now, hatchAt: now + sec * 1000, totalSec: sec });
        playGameTone(523.25, 0.14, "triangle", 0.08); saveGameState();
        showGameToast(`🥚 Placed a ${rarityLabel(card.rarity, "animal")} Egg (${formatDurationMMSS(sec)})!`);
        renderPanel(false, true);
      });
      panel.querySelectorAll("[data-boost-egg]").forEach(btn => btn.addEventListener("click", () => {
        const st = getGameState(), e = (st.eggs || []).find(x => x.uid === btn.dataset.boostEgg); if (!e) return;
        if ((st.stars || 0) < 15) { showGameToast("Need 15 ★!"); return; }
        st.stars -= 15; e.hatchAt = Math.max(Date.now(), e.hatchAt - 5 * 60 * 1000); saveGameState(); renderPanel(false, true);
      }));
      panel.querySelectorAll("[data-hatch-egg]").forEach(btn => btn.addEventListener("click", () => {
        const st = getGameState(), idx = (st.eggs || []).findIndex(x => x.uid === btn.dataset.hatchEgg); if (idx === -1) return;
        const [e] = st.eggs.splice(idx, 1), card = GAME_BY_ID[e.cardId] || GAME_CATALOG[0];
        const isReborn = Boolean(e.legacy);
        const existing = st.cards?.[card.id];
        const isDup = Boolean(existing && !isReborn);
        let xpGain = 0, starBonus = 0;
        if (isReborn) {
          st.cards[card.id] = { level: 1, xp: 0, count: (existing?.count || 1) + 1, pettedAt: 0, vitality: 100, lastCareAt: Date.now(), status: "alive", legacy: e.legacy };
        } else if (isDup) {
          xpGain = 60; starBonus = 15; existing.count = (existing.count || 1) + 1; existing.xp = (existing.xp || 0) + xpGain;
          existing.vitality = Math.min(100, (existing.vitality ?? 100) + 20); existing.status = "alive";
          while (existing.level < 10 && existing.xp >= cardXpNeeded(existing.level)) { existing.xp -= cardXpNeeded(existing.level); existing.level += 1; }
        } else {
          st.cards[card.id] = { level: 1, xp: 0, count: 1, pettedAt: 0, vitality: 100, lastCareAt: Date.now(), status: "alive", legacy: 0 };
          if ((st.unlockedBiomes || []).includes(card.biome)) { if (!st.placed[card.biome]) st.placed[card.biome] = []; if (!st.placed[card.biome].includes(card.id)) st.placed[card.biome].push(card.id); }
        }
        gameRevealCard = { card, isDup, isReborn, xpGain, starBonus };
        gameAward(starBonus, 25, "");
        renderPanel(false, true);
      }));

      // Seed Nursery
      document.getElementById("gameNewSeedBtn")?.addEventListener("click", () => {
        const st = getGameState(), pk = getActivePerks(st);
        if ((st.seeds || []).length >= 4) { showGameToast("All 4 nursery plots are full!"); return; }
        if ((st.seedTokens || 0) > 0) st.seedTokens -= 1;
        else if ((st.stars || 0) >= 35) st.stars -= 35;
        else { showGameToast("Need a Seed Token or 35 ★!"); return; }
        const card = rollSpeciesByKind("tree");
        const sec = Math.max(30, Math.round(RARITY_META[card.rarity].seedSec / pk.hatchSpeedMul));
        const now = Date.now();
        st.seeds.push({ uid: `seed_${now}_${Math.random().toString(36).slice(2, 6)}`, cardId: card.id, startedAt: now, readyAt: now + sec * 1000, totalSec: sec });
        playGameTone(587.33, 0.14, "sine", 0.08); saveGameState();
        showGameToast(`🌱 Planted a ${rarityLabel(card.rarity, "tree")} Seed (${formatDurationMMSS(sec)})!`);
        renderPanel(false, true);
      });
      panel.querySelectorAll("[data-water-seed]").forEach(btn => btn.addEventListener("click", () => {
        const st = getGameState(), s = (st.seeds || []).find(x => x.uid === btn.dataset.waterSeed); if (!s) return;
        if ((st.stars || 0) < 10) { showGameToast("Need 10 ★!"); return; }
        st.stars -= 10; s.readyAt = Math.max(Date.now(), s.readyAt - 3 * 60 * 1000); saveGameState(); renderPanel(false, true);
      }));
      panel.querySelectorAll("[data-harvest-seed]").forEach(btn => btn.addEventListener("click", () => {
        const st = getGameState(), idx = (st.seeds || []).findIndex(x => x.uid === btn.dataset.harvestSeed); if (idx === -1) return;
        const [s] = st.seeds.splice(idx, 1), card = GAME_BY_ID[s.cardId] || GAME_CATALOG[8];
        const isDup = Boolean(st.cards?.[card.id]);
        let xpGain = 0, starBonus = 0;
        if (isDup) {
          xpGain = 55; starBonus = 15; const c = st.cards[card.id]; c.count = (c.count || 1) + 1; c.xp = (c.xp || 0) + xpGain;
          while (c.level < 10 && c.xp >= cardXpNeeded(c.level)) { c.xp -= cardXpNeeded(c.level); c.level += 1; }
        } else {
          st.cards[card.id] = { level: 1, xp: 0, count: 1, pettedAt: 0, vitality: 100, lastCareAt: Date.now(), status: "alive", legacy: 0 };
          if ((st.unlockedBiomes || []).includes(card.biome)) { if (!st.placed[card.biome]) st.placed[card.biome] = []; if (!st.placed[card.biome].includes(card.id)) st.placed[card.biome].push(card.id); }
        }
        gameRevealCard = { card, isDup, xpGain, starBonus };
        gameAward(starBonus, 25, "");
        renderPanel(false, true);
      }));

      // Deck & Mortality Actions (Revive Elixir / Reincarnate Egg)
      panel.querySelectorAll("[data-deck-filter]").forEach(btn => btn.addEventListener("click", () => { gameDeckFilter = btn.dataset.deckFilter; renderPanel(false, true); }));
      panel.querySelectorAll("[data-card-feed]").forEach(btn => btn.addEventListener("click", () => {
        const id = btn.dataset.cardFeed, st = getGameState(), pk = getActivePerks(st), owned = st.cards?.[id];
        if (!owned || owned.status === "spirit") return;
        if ((st.stars || 0) < pk.feedCost) { showGameToast(`Need ${pk.feedCost} ★!`); return; }
        st.stars -= pk.feedCost;
        owned.vitality = Math.min(100, (owned.vitality ?? 100) + 35); owned.lastCareAt = Date.now();
        const prevStage = lifeStageInfo(owned, GAME_BY_ID[id].kind).label;
        owned.xp = (owned.xp || 0) + 35;
        while (owned.level < 10 && owned.xp >= cardXpNeeded(owned.level)) { owned.xp -= cardXpNeeded(owned.level); owned.level += 1; }
        const nextStage = lifeStageInfo(owned, GAME_BY_ID[id].kind).label;
        gameAward(0, 18, prevStage !== nextStage ? `✨ ${GAME_BY_ID[id].name} entered ${nextStage}!` : `Fed ${GAME_BY_ID[id].name} (+35% Vit, +35 XP)`);
        renderPanel(false, true);
      }));
      panel.querySelectorAll("[data-card-revive]").forEach(btn => btn.addEventListener("click", () => {
        const id = btn.dataset.cardRevive, st = getGameState(), owned = st.cards?.[id]; if (!owned) return;
        if ((st.stars || 0) < 60) { showGameToast("Need 60 ★ for Revive Elixir!"); return; }
        st.stars -= 60; owned.status = "alive"; owned.vitality = 100; owned.lastCareAt = Date.now();
        gameAward(0, 20, `💚 Revived ${GAME_BY_ID[id].name} at 100% Vitality!`);
        renderPanel(false, true);
      }));
      panel.querySelectorAll("[data-card-reinc]").forEach(btn => btn.addEventListener("click", () => {
        const id = btn.dataset.cardReinc, st = getGameState(), owned = st.cards?.[id]; if (!owned) return;
        if ((st.eggs || []).length >= 4) { showGameToast("Need an open Hatchery Nest!"); return; }
        if ((st.stars || 0) < 30) { showGameToast("Need 30 ★ for Reincarnation!"); return; }
        st.stars -= 30;
        const nextLegacy = (owned.legacy || 0) + 1;
        const now = Date.now();
        st.eggs.push({ uid: `egg_rb_${now}`, cardId: id, startedAt: now, hatchAt: now + 60 * 1000, totalSec: 60, legacy: nextLegacy });
        owned.status = "alive"; owned.vitality = 50; owned.lastCareAt = now;
        gameAward(0, 25, `✨ Reincarnated ${GAME_BY_ID[id].name} into a 1m Reborn Egg (+${nextLegacy} Legacy)!`);
        renderPanel(false, true);
      }));
      panel.querySelectorAll("[data-card-visit]").forEach(btn => btn.addEventListener("click", () => {
        const c = GAME_BY_ID[btn.dataset.cardVisit]; if (!c) return;
        const st = getGameState(); st.focusBiome = c.biome; saveGameState();
        gameCamCtrl?.focus(c.biome);
        document.getElementById("gameCanvas")?.scrollIntoView({ behavior: "smooth", block: "center" });
      }));

      // Focus Sprint & Quests
      panel.querySelectorAll("[data-focus-min]").forEach(btn => btn.addEventListener("click", () => { if (gameFocus.running) return; const s = Number(btn.dataset.focusMin) * 60; gameFocus.totalSec = s; gameFocus.remainSec = s; renderPanel(false, true); }));
      document.getElementById("gameFocusToggle")?.addEventListener("click", () => {
        if (gameFocus.running) { clearInterval(gameFocus.interval); gameFocus.running = false; }
        else { gameFocus.running = true; gameFocus.interval = setInterval(gameTickFocus, 1000); }
        renderPanel(false, true);
      });
      document.getElementById("gameFocusReset")?.addEventListener("click", () => { clearInterval(gameFocus.interval); gameFocus.running = false; gameFocus.remainSec = gameFocus.totalSec; renderPanel(false, true); });
      document.getElementById("gameCustomQuestAdd")?.addEventListener("click", () => {
        const text = (document.getElementById("gameCustomQuestInput")?.value || "").trim(); if (!text) return;
        const st = getGameState(); if (!st.customQuests) st.customQuests = []; st.customQuests.unshift({ text, done: false }); saveGameState(); renderPanel(false, true);
      });
      panel.querySelectorAll("[data-game-cq-done]").forEach(btn => btn.addEventListener("click", () => { const q = getGameState().customQuests?.[Number(btn.dataset.gameCqDone)]; if (!q || q.done) return; q.done = true; gameAward(30, 40, "+30★ Milestone!"); renderPanel(false, true); }));
      panel.querySelectorAll("[data-game-cq-del]").forEach(btn => btn.addEventListener("click", () => { getGameState().customQuests?.splice(Number(btn.dataset.gameCqDel), 1); saveGameState(); renderPanel(false, true); }));
      panel.querySelectorAll("[data-game-aq]").forEach(btn => btn.addEventListener("click", () => {
        const qid = btn.dataset.gameAq, st = getGameState(); if (!st.completedQuests) st.completedQuests = []; if (st.completedQuests.includes(qid)) return;
        st.completedQuests.push(qid); gameAward(50, 60, "+1 Free Egg · +50★ · -15m Boost!", 1, 0, 15); renderPanel(false, true);
      }));

      // Init canvas FIRST, THEN start 1s timer interval (so gameStopFn doesn't kill it!)
      initGameCanvas();
      gameCamCtrl?.focus(getGameState().focusBiome || "world");

      if (gameTimerInterval) clearInterval(gameTimerInterval);
      gameTimerInterval = setInterval(() => {
        if (activeTab !== "game") { clearInterval(gameTimerInterval); gameTimerInterval = null; return; }
        const st = getGameState(), now = Date.now();
        for (const e of st.eggs || []) {
          const rem = Math.max(0, (e.hatchAt - now) / 1000);
          const el = document.querySelector(`[data-egg-timer="${e.uid}"]`), bar = document.querySelector(`[data-egg-bar="${e.uid}"]`);
          if (el) el.textContent = rem <= 0 ? "READY!" : formatDurationMMSS(rem);
          if (bar) bar.style.width = `${Math.min(100, Math.round(((e.totalSec - rem) / Math.max(1, e.totalSec)) * 100))}%`;
          if (rem <= 0 && el && !el.dataset.flipped) { el.dataset.flipped = "1"; renderPanel(false, true); return; }
        }
        for (const s of st.seeds || []) {
          const rem = Math.max(0, (s.readyAt - now) / 1000);
          const el = document.querySelector(`[data-seed-timer="${s.uid}"]`), bar = document.querySelector(`[data-seed-bar="${s.uid}"]`);
          if (el) el.textContent = rem <= 0 ? "READY!" : formatDurationMMSS(rem);
          if (bar) bar.style.width = `${Math.min(100, Math.round(((s.totalSec - rem) / Math.max(1, s.totalSec)) * 100))}%`;
          if (rem <= 0 && el && !el.dataset.flipped) { el.dataset.flipped = "1"; renderPanel(false, true); return; }
        }
      }, 1000);
    }

    let setupStatusCache = null;

    async function loadSetupStatus() {
      if (window.location.protocol === "file:") return;
      try {
        const res = await fetch("/api/setup/status");
        if (!res.ok) return;
        setupStatusCache = await res.json();
        if (activeTab === "sources") renderPanel(false, true);
      } catch {}
    }

    async function runSyncNow() {
      const btn = document.getElementById("syncNowBtn");
      const icon = document.getElementById("syncIcon");
      const lbl = document.getElementById("syncLabel");
      if (btn) btn.disabled = true;
      icon?.classList.add("spin");
      if (lbl) lbl.textContent = "Syncing...";
      try {
        const res = await fetch("/api/sync", { method: "POST" });
        const data = await res.json();
        if (!res.ok || data.error) throw new Error(data.error || ("HTTP " + res.status));
        showStatus("Sync started in background — refreshing shortly...");
        const poll = setInterval(async () => {
          try {
            const sr = await fetch("/api/sync/status");
            const sd = await sr.json();
            if (!sd.running) {
              clearInterval(poll);
              if (btn) btn.disabled = false;
              icon?.classList.remove("spin");
              if (lbl) lbl.textContent = "Sync";
              await refreshData();
              showStatus("Sync finished! Dashboard updated.");
            }
          } catch { clearInterval(poll); }
        }, 2500);
      } catch (err) {
        showStatus("Sync error: " + err.message, true);
        if (btn) btn.disabled = false;
        icon?.classList.remove("spin");
        if (lbl) lbl.textContent = "Sync";
      }
    }

    function renderSources() {
      const s = DATA.sources || {};
      const last = DATA.overview?.lastSync || {};
      const st = setupStatusCache || {};
      const waGroups = s.whatsappGroups || [];
      const tgGroups = s.telegramGroups || [];
      const waLog = s.waLog || [];
      const badge = (ok, yesText = "Connected", noText = "Not set up") => ok
        ? `<span class="emerald-badge px-2.5 py-0.5 rounded-full text-[10px] font-mono font-semibold">${esc(yesText)}</span>`
        : `<span class="px-2.5 py-0.5 rounded-full text-[10px] font-mono bg-[var(--secondary)] text-[var(--muted-foreground)] border border-[var(--border)]">${esc(noText)}</span>`;

      return `
        <div class="space-y-5 reveal">
          ${editorialBanner({
            eyebrow: "Zero-Terminal Setup · 100% Local & Private",
            title: `Setup &amp; <span class="italic font-normal text-[var(--primary)]">Sync Center</span>`,
            subtitle: "Connect i-Ta'LeEm and i-Ma'luum in one click—everything stays strictly on your own PC. WhatsApp, Telegram, and NotebookLM are completely optional.",
            stats: [
              { label: "Mode", value: DATA.isDemo ? "Demo" : "Live", color: DATA.isDemo ? "var(--accent)" : "var(--success)" },
              { label: "WA Groups", value: waGroups.length },
              { label: "TG Groups", value: tgGroups.length },
            ],
            rightHtml: `<button type="button" id="toggleDemoBtn" class="px-3.5 py-2 rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--accent)] text-xs font-semibold cursor-pointer transition">${DATA.isDemo ? "Switch to My Real Data" : "Preview Demo Mode"}</button>`,
          })}

          <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 reveal">
            <section class="surface-card rounded-2xl p-5 space-y-3" style="border-left:4px solid var(--primary);">
              <div class="flex items-center justify-between gap-2">
                <h3 class="font-display text-base font-semibold">1. i-Ta'LeEm (Courses &amp; PDFs)</h3>
                ${badge(st.italeem_ready, "Connected")}
              </div>
              <p class="text-xs text-[var(--muted-foreground)] leading-relaxed">
                Opens a separate Chrome window so you can sign in normally with IIUM CAS + Authenticator. Once your dashboard loads, PDFs, announcements, assignments &amp; grades download automatically.
              </p>
              <div class="flex flex-wrap items-center gap-2.5">
                <button type="button" id="setupItaleemBtn" class="btn-primary-solid px-4 py-2 rounded-xl text-xs font-semibold cursor-pointer transition">Connect i-Ta'LeEm (1 Click)</button>
                <span class="text-[11px] font-mono text-[var(--muted-foreground)]">Last: ${esc(fmtDateTime(last.italeem_browser || DATA.overview.italeemCapturedAt))}</span>
              </div>
            </section>

            <section class="surface-card rounded-2xl p-5 space-y-3" style="border-left:4px solid var(--accent);">
              <div class="flex items-center justify-between gap-2">
                <h3 class="font-display text-base font-semibold">2. i-Ma'luum (Exams, Seats &amp; CAM)</h3>
                ${badge(st.imaluum_ready, "Saved in Keyring")}
              </div>
              <p class="text-xs text-[var(--muted-foreground)] leading-relaxed">
                Stored ONLY inside your computer's secure Credential Manager (never in plain text files).
              </p>
              <form id="imaluumSetupForm" class="flex flex-col sm:flex-row gap-2">
                <input id="imMatric" type="text" placeholder="Matric No. (e.g. 2410000)" required class="flex-1 px-3 py-1.5 text-xs rounded-xl border border-[var(--border)] bg-[var(--card-solid)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35" />
                <input id="imPassword" type="password" placeholder="CAS Password" required class="flex-1 px-3 py-1.5 text-xs rounded-xl border border-[var(--border)] bg-[var(--card-solid)] focus:outline-none focus:ring-2 focus:ring-[var(--primary)]/35" />
                <button type="submit" id="imSaveBtn" class="btn-primary-solid px-4 py-1.5 rounded-xl text-xs font-semibold cursor-pointer shrink-0">Save &amp; Sync</button>
              </form>
              <div id="imSetupMsg" class="text-[11px] font-mono text-[var(--muted-foreground)]"></div>
            </section>
          </div>

          <div class="grid grid-cols-1 md:grid-cols-3 gap-4 reveal">
            <section class="surface-card rounded-2xl p-5 space-y-3">
              <div class="flex items-center justify-between gap-2">
                <h3 class="font-display text-sm font-semibold">WhatsApp Groups (Optional)</h3>
                ${badge(st.wa_ready, "Linked", st.node_available ? "Optional" : "Needs Node.js")}
              </div>
              <p class="text-[11px] text-[var(--muted-foreground)] leading-relaxed">
                Strictly read-only listener for academic groups you pick. Personal DMs are ignored in memory.
              </p>
              <button type="button" id="setupWaBtn" class="w-full px-3 py-2 rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--primary)] text-xs font-medium cursor-pointer transition">Launch QR Setup Wizard</button>
            </section>

            <section class="surface-card rounded-2xl p-5 space-y-3">
              <div class="flex items-center justify-between gap-2">
                <h3 class="font-display text-sm font-semibold">Telegram Reader (Optional)</h3>
                ${badge(st.tg_ready, "Connected", "Optional")}
              </div>
              <p class="text-[11px] text-[var(--muted-foreground)] leading-relaxed">
                Uses your free <code class="font-mono">my.telegram.org</code> API ID/hash to read only your chosen course channels.
              </p>
              <button type="button" id="setupTgBtn" class="w-full px-3 py-2 rounded-xl border border-[var(--border)] bg-[var(--card-solid)] hover:border-[var(--accent)] text-xs font-medium cursor-pointer transition">Launch Telegram Wizard</button>
            </section>

            <section class="surface-card rounded-2xl p-5 space-y-3">
              <div class="flex items-center justify-between gap-2">
                <h3 class="font-display text-sm font-semibold">NotebookLM Studio (Optional)</h3>
                ${badge(st.nlm_available, "CLI Ready", "Optional CLI")}
              </div>
              <p class="text-[11px] text-[var(--muted-foreground)] leading-relaxed">
                Install free <code class="font-mono">notebooklm-mcp-cli</code> &amp; run <code class="font-mono">nlm login</code>, then add any course notebook URL below.
              </p>
              <form id="nbAddForm" class="space-y-2">
                <div class="flex gap-1.5">
                  <input id="nbCode" type="text" placeholder="Code (e.g. CSCI2304)" required class="w-1/2 px-2.5 py-1.5 text-[11px] rounded-lg border border-[var(--border)] bg-[var(--card-solid)]" />
                  <input id="nbTitle" type="text" placeholder="Title" required class="w-1/2 px-2.5 py-1.5 text-[11px] rounded-lg border border-[var(--border)] bg-[var(--card-solid)]" />
                </div>
                <input id="nbUrl" type="url" placeholder="https://notebooklm.google.com/notebook/..." required class="w-full px-2.5 py-1.5 text-[11px] rounded-lg border border-[var(--border)] bg-[var(--card-solid)]" />
                <button type="submit" class="w-full px-3 py-1.5 rounded-lg gold-badge text-[11px] font-semibold cursor-pointer">Save Notebook Link</button>
              </form>
            </section>
          </div>

          <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 reveal">
            <section class="surface-card rounded-2xl p-5 space-y-3">
              <div class="flex items-center justify-between">
                <h3 class="font-display text-base font-semibold">Whitelisted Academic Groups</h3>
                <span class="text-[11px] font-mono text-[var(--muted-foreground)]">${waGroups.length + tgGroups.length} total</span>
              </div>
              <div class="flex flex-wrap gap-1.5">
                ${waGroups.map(g => `<span class="px-2.5 py-1 text-[11px] rounded-full emerald-badge">WA · ${esc(g)}</span>`).join("")}
                ${tgGroups.map(g => `<span class="px-2.5 py-1 text-[11px] rounded-full gold-badge">TG · ${esc(g.name || g.id)}</span>`).join("")}
                ${(!waGroups.length && !tgGroups.length) ? `<span class="text-xs text-[var(--muted-foreground)]">No chat groups whitelisted yet (optional).</span>` : ""}
              </div>
            </section>

            <section class="terminal-glass rounded-2xl overflow-hidden flex flex-col">
              <div class="px-4 py-2.5 border-b border-white/10 flex items-center justify-between gap-2">
                <div class="flex items-center gap-1.5">
                  <span class="w-2.5 h-2.5 rounded-full bg-[#F87171]/80"></span>
                  <span class="w-2.5 h-2.5 rounded-full bg-[#FBBF24]/80"></span>
                  <span class="w-2.5 h-2.5 rounded-full bg-[#34D399]/80"></span>
                  <span class="ml-2 text-[11px] font-mono text-emerald-200/80">local-listener.log</span>
                </div>
                <span class="text-[10px] font-mono text-emerald-300/60">${waLog.length} lines</span>
              </div>
              <pre class="p-4 text-[10px] leading-relaxed font-mono max-h-48 overflow-y-auto whitespace-pre-wrap text-emerald-100/90">${esc(waLog.slice(-30).join("\n") || "Ready — all syncs stay 100% local on your machine.")}</pre>
            </section>
          </div>
        </div>
      `;
    }

    let motionEnabled = localStorage.getItem("iium-motion") !== "off";
    const isMotionOff = () => !motionEnabled;
    let pointerState = { x: -999, y: -999, active: false };
    let revealObserver = null;
    let hero3dStop = null;

    function syncMotionUI() {
      document.documentElement.classList.toggle("motion-off", !motionEnabled);
      const btn = document.getElementById("motionToggleBtn");
      if (btn) btn.textContent = motionEnabled ? "Motion: ON" : "Motion: OFF";
    }

    // Real-time interactive 3D Emerald & Gold Octahedral Astrolabe (zero external CDN)
    function initHero3D() {
      if (hero3dStop) { hero3dStop(); hero3dStop = null; }
      const canvas = document.getElementById("hero3dCanvas");
      if (!canvas) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      let w = 0, h = 0, dpr = 1, rafId = 0, alive = true;
      let rotY = 0.5, rotX = 0.35, targetX = 0.35, targetY = 0.5;
      let hovering = false;

      const resize = () => {
        const rect = canvas.getBoundingClientRect();
        dpr = Math.min(window.devicePixelRatio || 1, 2);
        w = Math.max(200, rect.width || 300);
        h = Math.max(180, rect.height || 230);
        canvas.width = Math.round(w * dpr);
        canvas.height = Math.round(h * dpr);
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      };

      const onMove = (e) => {
        const r = canvas.getBoundingClientRect();
        hovering = true;
        targetY = ((e.clientX - r.left) / Math.max(1, r.width) - 0.5) * 2.2;
        targetX = ((e.clientY - r.top) / Math.max(1, r.height) - 0.5) * 1.4;
      };
      const onLeave = () => { hovering = false; };
      canvas.addEventListener("pointermove", onMove, { passive: true });
      canvas.addEventListener("pointerleave", onLeave, { passive: true });

      const octVerts = [
        [0, 1.35, 0], [0, -1.35, 0],
        [0.98, 0, 0], [-0.98, 0, 0],
        [0, 0, 0.98], [0, 0, -0.98],
      ];
      const octFaces = [
        [0, 2, 4], [0, 4, 3], [0, 3, 5], [0, 5, 2],
        [1, 4, 2], [1, 3, 4], [1, 5, 3], [1, 2, 5],
      ];
      const innerVerts = octVerts.map(([x, y, z]) => [x * 0.52, y * 0.52, z * 0.52]);

      const project = (v, rx, ry) => {
        const cy = Math.cos(ry), sy = Math.sin(ry);
        const cx = Math.cos(rx), sx = Math.sin(rx);
        const x1 = v[0] * cy - v[2] * sy;
        const z1 = v[0] * sy + v[2] * cy;
        const y2 = v[1] * cx - z1 * sx;
        const z2 = v[1] * sx + z1 * cx;
        const fov = 4.2;
        const s = (Math.min(w, h) * 0.34) * (fov / (fov + z2 + 1.8));
        return { x: w / 2 + x1 * s, y: h / 2 - y2 * s, z: z2 };
      };

      const drawRing = (radius, tiltX, tiltZ, phase, color, lw) => {
        ctx.beginPath();
        const segs = 64;
        for (let i = 0; i <= segs; i++) {
          const a = (i / segs) * Math.PI * 2 + phase;
          let x = Math.cos(a) * radius;
          let y = Math.sin(a) * radius * 0.15;
          let z = Math.sin(a) * radius;
          const y1 = y * Math.cos(tiltX) - z * Math.sin(tiltX);
          const z1 = y * Math.sin(tiltX) + z * Math.cos(tiltX);
          const x2 = x * Math.cos(tiltZ) - y1 * Math.sin(tiltZ);
          const y2 = x * Math.sin(tiltZ) + y1 * Math.cos(tiltZ);
          const p = project([x2, y2, z1], rotX * 0.65, rotY * 0.45);
          if (i === 0) ctx.moveTo(p.x, p.y);
          else ctx.lineTo(p.x, p.y);
        }
        ctx.strokeStyle = color;
        ctx.lineWidth = lw;
        ctx.stroke();
      };

      let t = 0;
      const renderFrame = () => {
        rafId = 0;
        if (!alive || !canvas.isConnected) return;
        const dark = document.documentElement.classList.contains("dark");
        if (motionEnabled && !document.hidden) {
          t += 0.012;
          if (!hovering) {
            rotY += 0.008;
            rotX = 0.28 + Math.sin(t * 0.7) * 0.14;
          } else {
            rotY += (targetY - rotY) * 0.08;
            rotX += (targetX - rotX) * 0.08;
          }
        }

        ctx.clearRect(0, 0, w, h);

        // Pulsing core radial glow
        const pulse = 1 + Math.sin(t * 1.8) * 0.08;
        const core = ctx.createRadialGradient(w / 2, h / 2, 4, w / 2, h / 2, Math.min(w, h) * 0.48 * pulse);
        if (dark) {
          core.addColorStop(0, "rgba(52, 211, 153, 0.36)");
          core.addColorStop(0.45, "rgba(228, 189, 104, 0.14)");
          core.addColorStop(1, "rgba(0, 0, 0, 0)");
        } else {
          core.addColorStop(0, "rgba(184, 137, 45, 0.32)");
          core.addColorStop(0.48, "rgba(15, 76, 58, 0.16)");
          core.addColorStop(1, "rgba(255, 255, 255, 0)");
        }
        ctx.fillStyle = core;
        ctx.fillRect(0, 0, w, h);

        // Two golden orbital astrolabe rings
        drawRing(1.48, 0.55, 0.32, t * 0.6, dark ? "rgba(228,189,104,0.72)" : "rgba(184,137,45,0.78)", 1.45);
        drawRing(1.24, -0.78, -0.45, -t * 0.8, dark ? "rgba(52,211,153,0.62)" : "rgba(15,76,58,0.58)", 1.2);

        // Project outer faceted crystal & sort painter's order
        const pVerts = octVerts.map(v => project(v, rotX, rotY));
        const faces = octFaces.map((idx, fi) => {
          const zAvg = (pVerts[idx[0]].z + pVerts[idx[1]].z + pVerts[idx[2]].z) / 3;
          return { idx, fi, zAvg };
        }).sort((a, b) => b.zAvg - a.zAvg);

        faces.forEach(({ idx, fi }) => {
          const a = pVerts[idx[0]], b = pVerts[idx[1]], c = pVerts[idx[2]];
          const shade = 0.25 + ((fi % 4) * 0.12);
          ctx.beginPath();
          ctx.moveTo(a.x, a.y); ctx.lineTo(b.x, b.y); ctx.lineTo(c.x, c.y); ctx.closePath();
          ctx.fillStyle = dark
            ? (fi < 4 ? `rgba(16, 185, 129, ${(0.16 + shade * 0.24).toFixed(2)})` : `rgba(228, 189, 104, ${(0.10 + shade * 0.16).toFixed(2)})`)
            : (fi < 4 ? `rgba(15, 76, 58, ${(0.18 + shade * 0.25).toFixed(2)})` : `rgba(184, 137, 45, ${(0.16 + shade * 0.22).toFixed(2)})`);
          ctx.fill();
          ctx.strokeStyle = dark ? "rgba(246, 227, 180, 0.72)" : "rgba(15, 76, 58, 0.55)";
          ctx.lineWidth = 1.1;
          ctx.stroke();
        });

        // Nested glowing diamond core
        const iVerts = innerVerts.map(v => project(v, -rotX * 1.3, -rotY * 1.5));
        ctx.strokeStyle = dark ? "rgba(52, 211, 153, 0.9)" : "rgba(184, 137, 45, 0.85)";
        ctx.lineWidth = 0.95;
        octFaces.forEach(idx => {
          ctx.beginPath();
          ctx.moveTo(iVerts[idx[0]].x, iVerts[idx[0]].y);
          ctx.lineTo(iVerts[idx[1]].x, iVerts[idx[1]].y);
          ctx.lineTo(iVerts[idx[2]].x, iVerts[idx[2]].y);
          ctx.closePath();
          ctx.stroke();
        });

        // Bright specular star glint at apex
        const apex = pVerts[0];
        ctx.beginPath();
        ctx.arc(apex.x, apex.y, 2.5, 0, Math.PI * 2);
        ctx.fillStyle = dark ? "#F6E3B4" : "#FFFFFF";
        ctx.fill();

        if (motionEnabled && !document.hidden) rafId = requestAnimationFrame(renderFrame);
      };

      resize();
      renderFrame();
      window.addEventListener("resize", resize, { passive: true });
      const onVis = () => { if (!document.hidden && motionEnabled && !rafId) rafId = requestAnimationFrame(renderFrame); };
      document.addEventListener("visibilitychange", onVis);

      hero3dStop = () => {
        alive = false;
        if (rafId) cancelAnimationFrame(rafId);
        canvas.removeEventListener("pointermove", onMove);
        canvas.removeEventListener("pointerleave", onLeave);
        window.removeEventListener("resize", resize);
        document.removeEventListener("visibilitychange", onVis);
      };
    }

    function initDelegatedMotion() {
      let rafId = 0;
      let lastEvent = null;
      let hoveredTilt = null;
      let hoveredMag = null;

      const resetTilt = (el) => {
        if (!el) return;
        el.style.transform = "";
      };
      const resetMag = (el) => {
        if (!el) return;
        el.style.transform = "";
      };

      const apply = () => {
        rafId = 0;
        if (!lastEvent || isMotionOff()) return;
        const e = lastEvent;
        pointerState.x = e.clientX;
        pointerState.y = e.clientY;
        pointerState.active = true;

        const target = e.target instanceof Element ? e.target : null;
        const glow = target ? target.closest(".glow-card") : null;
        if (glow) {
          const r = glow.getBoundingClientRect();
          const px = e.clientX - r.left;
          const py = e.clientY - r.top;
          glow.style.setProperty("--mx", `${px}px`);
          glow.style.setProperty("--my", `${py}px`);
          if (glow.classList.contains("tilt-card")) {
            const nx = (px / Math.max(1, r.width)) - 0.5;
            const ny = (py / Math.max(1, r.height)) - 0.5;
            glow.style.setProperty("--gx", `${Math.round((0.5 - nx) * 100)}%`);
            glow.style.setProperty("--gy", `${Math.round((0.5 - ny) * 100)}%`);
            glow.style.transform = `perspective(900px) rotateX(${(-ny * 5.2).toFixed(2)}deg) rotateY(${(nx * 5.2).toFixed(2)}deg) translateY(-2px) translateZ(0)`;
            if (hoveredTilt && hoveredTilt !== glow) resetTilt(hoveredTilt);
            hoveredTilt = glow;
          }
        } else if (hoveredTilt) {
          resetTilt(hoveredTilt);
          hoveredTilt = null;
        }

        const mag = target ? target.closest(".magnetic-btn") : null;
        if (mag) {
          const r = mag.getBoundingClientRect();
          const dx = Math.max(-4, Math.min(4, ((e.clientX - (r.left + r.width / 2)) / Math.max(1, r.width)) * 9));
          const dy = Math.max(-4, Math.min(4, ((e.clientY - (r.top + r.height / 2)) / Math.max(1, r.height)) * 9));
          mag.style.transform = `translate3d(${dx.toFixed(1)}px, ${dy.toFixed(1)}px, 0)`;
          if (hoveredMag && hoveredMag !== mag) resetMag(hoveredMag);
          hoveredMag = mag;
        } else if (hoveredMag) {
          resetMag(hoveredMag);
          hoveredMag = null;
        }
      };

      document.addEventListener("pointermove", (e) => {
        if (e.pointerType && e.pointerType !== "mouse" && e.pointerType !== "pen") return;
        lastEvent = e;
        if (!rafId) rafId = requestAnimationFrame(apply);
      }, { passive: true });

      document.addEventListener("pointerout", (e) => {
        if (!e.relatedTarget) {
          pointerState.active = false;
          resetTilt(hoveredTilt); hoveredTilt = null;
          resetMag(hoveredMag); hoveredMag = null;
        }
      }, { passive: true });
    }

    function initScrollEffects() {
      const bar = document.getElementById("scrollProgress");
      const topBtn = document.getElementById("backToTopBtn");
      let rafId = 0;

      const update = () => {
        rafId = 0;
        const maxScroll = Math.max(1, document.documentElement.scrollHeight - window.innerHeight);
        const y = window.scrollY || 0;
        if (bar) bar.style.transform = `scaleX(${Math.max(0, Math.min(1, y / maxScroll)).toFixed(4)})`;
        if (topBtn) topBtn.classList.toggle("is-shown", y > 420);
        if (motionEnabled) {
          const lattice = document.querySelector(".hero-sanctuary .hero-lattice");
          if (lattice) lattice.style.transform = `translate3d(0, ${(Math.min(y, 400) * 0.08).toFixed(1)}px, 0)`;
        }
      };

      window.addEventListener("scroll", () => {
        if (!rafId) rafId = requestAnimationFrame(update);
      }, { passive: true });
      topBtn?.addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));
      update();
    }

    function animateCountUps() {
      if (isMotionOff()) return;
      document.querySelectorAll("[data-countup]").forEach(el => {
        const target = parseInt(el.dataset.countup, 10);
        if (Number.isNaN(target) || el.dataset.counted === "1") return;
        el.dataset.counted = "1";
        if (target === 0) { el.textContent = "0"; return; }
        const start = performance.now();
        const dur = Math.min(680, 320 + target * 5);
        const step = (now) => {
          const t = Math.min(1, (now - start) / dur);
          const ease = 1 - Math.pow(1 - t, 3);
          el.textContent = String(Math.round(target * ease));
          if (t < 1) requestAnimationFrame(step);
          else el.textContent = String(target);
        };
        requestAnimationFrame(step);
      });
    }

    function initParticleCanvas() {
      const canvas = document.getElementById("sanctuaryCanvas");
      if (!canvas) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      let w = 0, h = 0, dpr = 1;
      const COUNT = 46;
      const particles = [];
      let rafId = 0;

      const resize = () => {
        dpr = Math.min(window.devicePixelRatio || 1, 2);
        w = window.innerWidth;
        h = window.innerHeight;
        canvas.width = Math.round(w * dpr);
        canvas.height = Math.round(h * dpr);
        canvas.style.width = w + "px";
        canvas.style.height = h + "px";
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      };

      const seed = () => {
        particles.length = 0;
        for (let i = 0; i < COUNT; i++) {
          particles.push({
            x: Math.random() * w,
            y: Math.random() * h,
            vx: (Math.random() - 0.5) * 0.22,
            vy: (Math.random() - 0.5) * 0.18 - 0.04,
            r: Math.random() * 1.6 + 0.6,
            a: Math.random() * 0.45 + 0.18,
            gold: i % 3 !== 0,
          });
        }
      };

      const frame = () => {
        rafId = 0;
        if (document.hidden || isMotionOff()) return;
        const dark = document.documentElement.classList.contains("dark");
        ctx.clearRect(0, 0, w, h);

        for (let i = 0; i < particles.length; i++) {
          const p = particles[i];
          p.x += p.vx;
          p.y += p.vy;
          if (p.x < -10) p.x = w + 10;
          if (p.x > w + 10) p.x = -10;
          if (p.y < -10) p.y = h + 10;
          if (p.y > h + 10) p.y = -10;

          ctx.beginPath();
          ctx.arc(p.x, p.y, p.r, 0, Math.PI * 2);
          ctx.fillStyle = dark
            ? (p.gold ? `rgba(228,189,104,${(p.a * 0.85).toFixed(2)})` : `rgba(52,211,153,${(p.a * 0.72).toFixed(2)})`)
            : (p.gold ? `rgba(184,137,45,${(p.a * 0.42).toFixed(2)})` : `rgba(15,76,58,${(p.a * 0.28).toFixed(2)})`);
          ctx.fill();

          if (dark && pointerState.active) {
            const dx = p.x - pointerState.x;
            const dy = p.y - pointerState.y;
            const distSq = dx * dx + dy * dy;
            if (distSq < 19600) {
              const alpha = (1 - Math.sqrt(distSq) / 140) * 0.22;
              ctx.beginPath();
              ctx.moveTo(p.x, p.y);
              ctx.lineTo(pointerState.x, pointerState.y);
              ctx.strokeStyle = `rgba(228,189,104,${alpha.toFixed(3)})`;
              ctx.lineWidth = 0.7;
              ctx.stroke();
            }
          }
        }
        rafId = requestAnimationFrame(frame);
      };

      const start = () => { if (!rafId && !document.hidden) rafId = requestAnimationFrame(frame); };
      resize();
      seed();
      start();

      window.addEventListener("resize", () => { resize(); }, { passive: true });
      document.addEventListener("visibilitychange", () => {
        if (document.hidden) { if (rafId) { cancelAnimationFrame(rafId); rafId = 0; } }
        else start();
      });
    }

    function initOpeningCurtain() {
      const el = document.getElementById("openingCurtain");
      if (!el) return;
      if (isMotionOff() || sessionStorage.getItem("iium-curtain-done") === "1") {
        el.style.display = "none";
        return;
      }
      sessionStorage.setItem("iium-curtain-done", "1");
      setTimeout(() => {
        el.classList.add("is-hidden");
        setTimeout(() => { el.style.display = "none"; }, 460);
      }, 540);
    }

    function initAmbientAudio() {
      const btn = document.getElementById("audioToggleBtn");
      const lbl = document.getElementById("audioLabel");
      if (!btn) return;
      let ctx = null, masterGain = null, playing = false;

      const buildGraph = () => {
        const AudioCtx = window.AudioContext || window.webkitAudioContext;
        if (!AudioCtx) return false;
        ctx = new AudioCtx();
        masterGain = ctx.createGain();
        masterGain.gain.value = 0.0001;
        masterGain.connect(ctx.destination);

        // Soft brown/pink rain buffer (pure synthesized, zero external assets)
        const bufLen = ctx.sampleRate * 3;
        const buf = ctx.createBuffer(1, bufLen, ctx.sampleRate);
        const out = buf.getChannelData(0);
        let last = 0;
        for (let i = 0; i < bufLen; i++) {
          const white = Math.random() * 2 - 1;
          out[i] = (last + 0.025 * white) / 1.025;
          last = out[i];
        }
        const noise = ctx.createBufferSource();
        noise.buffer = buf;
        noise.loop = true;
        const filter = ctx.createBiquadFilter();
        filter.type = "lowpass";
        filter.frequency.value = 520;
        const nGain = ctx.createGain();
        nGain.gain.value = 0.18;
        noise.connect(filter).connect(nGain).connect(masterGain);
        noise.start();

        // Ultra-gentle warm sanctuary drone chord (A2 + E3)
        [110, 164.81].forEach((freq, idx) => {
          const osc = ctx.createOscillator();
          osc.type = "sine";
          osc.frequency.value = freq;
          const oGain = ctx.createGain();
          oGain.gain.value = idx === 0 ? 0.014 : 0.009;
          osc.connect(oGain).connect(masterGain);
          osc.start();
        });
        return true;
      };

      btn.addEventListener("click", async () => {
        if (!ctx && !buildGraph()) {
          showStatus("Web Audio API is unavailable in this browser.", true);
          return;
        }
        if (ctx.state === "suspended") await ctx.resume();
        playing = !playing;
        const now = ctx.currentTime;
        masterGain.gain.cancelScheduledValues(now);
        masterGain.gain.setTargetAtTime(playing ? 0.35 : 0.0001, now, 0.25);
        btn.classList.toggle("is-playing", playing);
        btn.setAttribute("aria-pressed", String(playing));
        if (lbl) lbl.textContent = playing ? "Calm On" : "Focus";
      });
    }

    function bindCursorGlowAndReveal(instant = false) {
      const reveals = document.querySelectorAll(".reveal");
      if (instant || isMotionOff() || !("IntersectionObserver" in window)) {
        reveals.forEach(el => el.classList.add("is-visible"));
      } else {
        if (revealObserver) revealObserver.disconnect();
        revealObserver = new IntersectionObserver((entries) => {
          entries.forEach((en, idx) => {
            if (en.isIntersecting) {
              setTimeout(() => en.target.classList.add("is-visible"), Math.min(idx * 45, 180));
              revealObserver.unobserve(en.target);
            }
          });
        }, { threshold: 0.04 });
        reveals.forEach(el => revealObserver.observe(el));
      }
      if (activeTab === "overview") animateCountUps();
    }

    function showStatus(msg, isError = false) {
      const bar = document.getElementById("statusBar");
      if (!bar) return;
      bar.className = `text-xs px-4 py-2.5 rounded-xl surface-card flex items-center justify-between gap-2 ${isError ? "border-[var(--error)]/40 text-[var(--error)]" : ""}`;
      bar.innerHTML = `<span>${esc(msg)}</span><button type="button" class="text-[11px] font-mono opacity-70 hover:opacity-100 cursor-pointer" onclick="this.parentElement.classList.add('hidden')">dismiss</button>`;
      bar.classList.remove("hidden");
    }

    function openPdfModal(url, title) {
      const modal = document.getElementById("pdfModal");
      document.getElementById("pdfModalTitle").textContent = title;
      document.getElementById("pdfModalExt").href = url;
      document.getElementById("pdfModalFrame").src = url;
      modal.classList.remove("hidden");
    }

    function closePdfModal() {
      const modal = document.getElementById("pdfModal");
      modal.classList.add("hidden");
      document.getElementById("pdfModalFrame").src = "about:blank";
    }

    function renderPanel(animate = false, instantReveal = false) {
      const panel = document.getElementById("panel");
      if (animate) {
        panel.classList.remove("panel-enter");
        void panel.offsetWidth;
        panel.classList.add("panel-enter");
      }
      if (activeTab === "overview") panel.innerHTML = renderOverview();
      else if (activeTab === "exams") panel.innerHTML = renderExams();
      else if (activeTab === "grades") panel.innerHTML = renderGrades();
      else if (activeTab === "assignments") panel.innerHTML = renderAssignments();
      else if (activeTab === "announcements") panel.innerHTML = renderAnnouncements();
      else if (activeTab === "files") panel.innerHTML = renderFiles();
      else if (activeTab === "messages") panel.innerHTML = renderMessages();
      else if (activeTab === "links") panel.innerHTML = renderLinks();
      else if (activeTab === "notebooks") panel.innerHTML = renderNotebooks();
      else if (activeTab === "game") panel.innerHTML = renderGame();
      else if (activeTab === "sources") panel.innerHTML = renderSources();

      if (activeTab === "overview") {
        const upcoming = getScheduledExamsSorted().filter(e => e._days !== null && e._days >= 0);
        startExamCountdown((upcoming[0] || getScheduledExamsSorted()[0])?._date || null);
        initHero3D();
      } else {
        if (countdownTimer) { clearInterval(countdownTimer); countdownTimer = null; }
        if (hero3dStop) { hero3dStop(); hero3dStop = null; }
      }
      if (activeTab === "game") {
        bindGameEvents(panel);
      } else if (gameStopFn) {
        gameStopFn(); gameStopFn = null;
      }
      applySanctuaryWebsitePerks();

      panel.querySelectorAll("[data-jump]").forEach(btn => btn.addEventListener("click", () => switchTab(btn.dataset.jump)));
      panel.querySelectorAll("[data-open-course-files]").forEach(btn => btn.addEventListener("click", () => {
        fileCourseFilter = btn.dataset.openCourseFiles;
        fileCategoryFilter = "all";
        switchTab("files");
      }));
      panel.querySelectorAll("[data-open-course-nb]").forEach(btn => btn.addEventListener("click", () => {
        nlmActiveCourse = btn.dataset.openCourseNb;
        switchTab("notebooks");
      }));
      panel.querySelectorAll("[data-af]").forEach(btn => btn.addEventListener("click", () => { assignmentFilter = btn.dataset.af; renderPanel(); }));
      panel.querySelectorAll("[data-ac]").forEach(btn => btn.addEventListener("click", () => { assignmentCourseFilter = btn.dataset.ac; renderPanel(); }));
      panel.querySelectorAll("[data-anc]").forEach(btn => btn.addEventListener("click", () => { announcementCourseFilter = btn.dataset.anc; renderPanel(); }));
      panel.querySelectorAll("[data-cf]").forEach(btn => btn.addEventListener("click", () => { fileCourseFilter = btn.dataset.cf; renderPanel(); }));
      panel.querySelectorAll("[data-fcat]").forEach(btn => btn.addEventListener("click", () => { fileCategoryFilter = btn.dataset.fcat; renderPanel(); }));
      panel.querySelectorAll("[data-gk]").forEach(btn => btn.addEventListener("click", () => { gradeKindFilter = btn.dataset.gk; renderPanel(); }));
      panel.querySelectorAll("[data-mc]").forEach(btn => btn.addEventListener("click", () => { messageChatFilter = btn.dataset.mc; renderPanel(); }));
      panel.querySelectorAll("[data-ms]").forEach(btn => btn.addEventListener("click", () => { messageSourceFilter = btn.dataset.ms; renderPanel(); }));
      panel.querySelectorAll("[data-lc]").forEach(btn => btn.addEventListener("click", () => { linkCategoryFilter = btn.dataset.lc; renderPanel(); }));
      panel.querySelectorAll("[data-lcourse]").forEach(btn => btn.addEventListener("click", () => { linkCourseFilter = btn.dataset.lcourse; renderPanel(); }));
      panel.querySelectorAll("[data-preview-pdf]").forEach(link => {
        link.addEventListener("click", (e) => {
          e.preventDefault();
          openPdfModal(link.dataset.previewPdf, link.dataset.previewTitle || "PDF Viewer");
        });
      });

      // Setup & Sync Wizard handlers
      document.getElementById("toggleDemoBtn")?.addEventListener("click", async () => {
        try {
          await fetch("/api/demo/toggle", { method: "POST" });
          await refreshData();
          loadSetupStatus();
        } catch (err) { showStatus("Failed to toggle demo mode: " + err.message, true); }
      });
      document.getElementById("setupItaleemBtn")?.addEventListener("click", async () => {
        try {
          const r = await fetch("/api/setup/italeem", { method: "POST" });
          const d = await r.json();
          showStatus(d.message || "Chrome login window launched — sign in with IIUM CAS!", !r.ok);
        } catch (err) { showStatus("Could not launch Chrome setup: " + err.message, true); }
      });
      document.getElementById("setupWaBtn")?.addEventListener("click", async () => {
        try {
          const r = await fetch("/api/setup/whatsapp", { method: "POST" });
          const d = await r.json();
          showStatus(d.message || d.error || "Launched WhatsApp QR wizard", !r.ok);
        } catch (err) { showStatus("Error: " + err.message, true); }
      });
      document.getElementById("setupTgBtn")?.addEventListener("click", async () => {
        try {
          const r = await fetch("/api/setup/telegram", { method: "POST" });
          const d = await r.json();
          showStatus(d.message || d.error || "Launched Telegram wizard", !r.ok);
        } catch (err) { showStatus("Error: " + err.message, true); }
      });
      document.getElementById("imaluumSetupForm")?.addEventListener("submit", async (e) => {
        e.preventDefault();
        const msg = document.getElementById("imSetupMsg");
        const btn = document.getElementById("imSaveBtn");
        btn.disabled = true; btn.textContent = "Testing..."; msg.textContent = "";
        try {
          const r = await fetch("/api/setup/imaluum", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              matric: document.getElementById("imMatric").value.trim(),
              password: document.getElementById("imPassword").value,
            }),
          });
          const d = await r.json();
          if (!r.ok || d.error) throw new Error(d.error || "Setup failed");
          document.getElementById("imPassword").value = "";
          msg.textContent = d.message || "Saved securely to OS Credential Manager!";
          await refreshData();
          loadSetupStatus();
        } catch (err) {
          msg.textContent = "Error: " + err.message;
        } finally { btn.disabled = false; btn.textContent = "Save & Sync"; }
      });
      document.getElementById("nbAddForm")?.addEventListener("submit", async (e) => {
        e.preventDefault();
        try {
          const r = await fetch("/api/setup/notebooks", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              code: document.getElementById("nbCode").value.trim().toUpperCase(),
              title: document.getElementById("nbTitle").value.trim(),
              url: document.getElementById("nbUrl").value.trim(),
            }),
          });
          const d = await r.json();
          if (!r.ok || d.error) throw new Error(d.error || "Failed");
          showStatus("Saved NotebookLM link!");
          await refreshData();
        } catch (err) { showStatus("Error: " + err.message, true); }
      });

      // Editable personal notes
      document.getElementById("editNotesBtn")?.addEventListener("click", () => { notesEditing = true; renderPanel(); });
      document.getElementById("cancelNotesBtn")?.addEventListener("click", () => { notesEditing = false; renderPanel(); });
      document.getElementById("saveNotesBtn")?.addEventListener("click", async () => {
        const content = document.getElementById("notesEditor")?.value ?? "";
        const btn = document.getElementById("saveNotesBtn");
        btn.disabled = true;
        btn.textContent = "Saving...";
        try {
          const res = await fetch("/api/notes", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ content }),
          });
          const data = await res.json();
          if (!res.ok || data.error) throw new Error(data.error || ("HTTP " + res.status));
          DATA.overview.myNotes = content;
          notesEditing = false;
          showStatus("Saved personal notes to my_notes.md.");
          renderPanel();
        } catch (err) {
          showStatus("Failed to save notes: " + err.message, true);
          btn.disabled = false;
          btn.textContent = "Save";
        }
      });

      // NotebookLM interactions
      panel.querySelectorAll("[data-nlm-pick]").forEach(btn => {
        btn.addEventListener("click", () => {
          nlmActiveCourse = btn.dataset.nlmPick;
          renderPanel();
          loadNlmStudio(nlmActiveCourse);
        });
      });
      document.getElementById("nlmLoadStudioBtn")?.addEventListener("click", () => loadNlmStudio(nlmActiveCourse, true));
      panel.querySelectorAll("[data-nlm-starter]").forEach(btn => {
        btn.addEventListener("click", () => {
          const inp = document.getElementById("nlmChatInput");
          if (inp) {
            inp.value = btn.dataset.nlmStarter;
            document.getElementById("nlmChatForm")?.requestSubmit();
          }
        });
      });

      document.getElementById("nlmCreateForm")?.addEventListener("submit", async (e) => {
        e.preventDefault();
        const type = document.getElementById("nlmCreateType").value;
        const prompt = document.getElementById("nlmCreatePrompt").value.trim();
        const btn = document.getElementById("nlmCreateBtn");
        const msg = document.getElementById("nlmCreateMsg");
        btn.disabled = true;
        btn.textContent = "Queuing...";
        msg.textContent = "";
        try {
          const res = await fetch("/api/nlm/create", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ course: nlmActiveCourse, artifact_type: type, prompt }),
          });
          const data = await res.json();
          if (!res.ok || data.error) throw new Error(data.error || ("HTTP " + res.status));
          msg.textContent = `Queued ${type} — refresh Studio in 2–5 min.`;
          document.getElementById("nlmCreatePrompt").value = "";
          loadNlmStudio(nlmActiveCourse, true);
        } catch (err) {
          msg.textContent = "Error: " + err.message;
        } finally {
          btn.disabled = false;
          btn.textContent = "Generate in Studio";
        }
      });

      document.getElementById("nlmChatForm")?.addEventListener("submit", async (e) => {
        e.preventDefault();
        const input = document.getElementById("nlmChatInput");
        const sendBtn = document.getElementById("nlmSendBtn");
        const q = (input?.value || "").trim();
        if (!q) return;
        const code = nlmActiveCourse;
        if (!nlmChatHistory[code]) nlmChatHistory[code] = [];
        nlmChatHistory[code].push({ role: "user", text: q });
        input.value = "";
        sendBtn.disabled = true;
        sendBtn.textContent = "Thinking...";
        renderPanel();
        try {
          const res = await fetch("/api/nlm/query", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ course: code, question: q, conversation_id: nlmConvIds[code] || "" }),
          });
          const data = await res.json();
          if (!res.ok || data.error) throw new Error(data.error || ("HTTP " + res.status));
          if (data.conversation_id) nlmConvIds[code] = data.conversation_id;
          nlmChatHistory[code].push({ role: "assistant", text: data.answer || JSON.stringify(data) });
        } catch (err) {
          nlmChatHistory[code].push({ role: "assistant", text: "Error: " + err.message });
        }
        renderPanel();
        const box = document.getElementById("nlmChatBox");
        if (box) box.scrollTop = box.scrollHeight;
      });

      bindCursorGlowAndReveal(instantReveal);
    }

    // Universal Ctrl+K Command Palette
    let cmdItems = [];
    let cmdIndex = 0;

    function buildCmdCatalog() {
      const items = [];
      getTabs().forEach(t => items.push({ kind: "TAB", title: t.label, sub: "Switch section", run: () => switchTab(t.id) }));
      items.push({ kind: "ACTION", title: "Toggle Day / Night Sanctuary", sub: "Switch color palette", run: () => toggleTheme() });
      items.push({ kind: "ACTION", title: "Refresh Live Data", sub: "Reload /api/data", run: () => refreshData() });
      Object.entries(DATA.notebooks || {}).forEach(([code, info]) => {
        items.push({ kind: "NOTEBOOK", title: `${code} — ${info.title}`, sub: info.style || "Open AI Notebook", run: () => { nlmActiveCourse = code; switchTab("notebooks"); } });
      });
      (DATA.exams || []).forEach(e => {
        items.push({ kind: "EXAM", title: `${e.code} — ${e.name}`, sub: `${e.date} · ${e.venue} (Seat ${e.seat})`, run: () => switchTab("exams") });
      });
      (DATA.courseFiles || []).forEach(f => {
        const nice = prettyFileName(f.filename, f.course_code);
        const href = fileHref(f.pdf_rel_path || f.rel_path);
        const isPdf = String(f.pdf_rel_path || f.rel_path || "").toLowerCase().endsWith(".pdf");
        items.push({
          kind: "FILE",
          title: nice,
          sub: `${f.course_code} · ${prettySection(f.section_name)}`,
          run: () => { if (isPdf) openPdfModal(href, nice); else window.open(href, "_blank"); },
        });
      });
      (DATA.links || []).forEach(l => {
        items.push({ kind: "LINK", title: l.label || l.url, sub: `${l.course || "GENERAL"} · ${l.group}`, run: () => window.open(l.url, "_blank", "noopener") });
      });
      return items;
    }

    function renderCmdResults() {
      const q = (document.getElementById("cmdInput")?.value || "").trim().toLowerCase();
      if (!cmdCatalogCache) cmdCatalogCache = buildCmdCatalog();
      const all = cmdCatalogCache;
      cmdItems = (q ? all.filter(it => `${it.kind} ${it.title} ${it.sub}`.toLowerCase().includes(q)) : all).slice(0, 30);
      cmdIndex = Math.min(cmdIndex, Math.max(0, cmdItems.length - 1));
      const box = document.getElementById("cmdResults");
      if (!cmdItems.length) {
        box.innerHTML = `<div class="p-6 text-center text-xs text-[var(--muted-foreground)]">No matches for "${esc(q)}".</div>`;
        return;
      }
      box.innerHTML = cmdItems.map((it, i) => `
        <button type="button" data-cmd-idx="${i}" class="w-full text-left px-3 py-2.5 rounded-xl flex items-center justify-between gap-3 cursor-pointer transition ${
          i === cmdIndex ? "bg-[var(--primary)]/14 text-[var(--foreground)]" : "hover:bg-[var(--secondary)]/70"
        }">
          <div class="min-w-0">
            <div class="text-xs font-medium truncate">${esc(it.title)}</div>
            <div class="text-[11px] text-[var(--muted-foreground)] truncate">${esc(it.sub)}</div>
          </div>
          <span class="px-2 py-0.5 text-[10px] font-mono rounded-full gold-badge shrink-0">${esc(it.kind)}</span>
        </button>
      `).join("");
      box.querySelectorAll("[data-cmd-idx]").forEach(btn => {
        btn.addEventListener("click", () => {
          const idx = Number(btn.dataset.cmdIdx);
          closeCmdPalette();
          cmdItems[idx]?.run();
        });
      });
    }

    function openCmdPalette() {
      const modal = document.getElementById("commandPalette");
      modal.classList.remove("hidden");
      const inp = document.getElementById("cmdInput");
      inp.value = "";
      cmdIndex = 0;
      renderCmdResults();
      setTimeout(() => inp.focus(), 10);
    }

    function closeCmdPalette() {
      document.getElementById("commandPalette").classList.add("hidden");
    }

    function toggleTheme() {
      const dark = document.documentElement.classList.toggle("dark");
      localStorage.setItem("iium-tracker-theme", dark ? "dark" : "light");
      syncThemeIcons();
      renderPanel(false, true);
    }

    async function refreshData() {
      const btn = document.getElementById("refreshBtn");
      const icon = document.getElementById("refreshIcon");
      const label = document.getElementById("refreshLabel");
      btn.disabled = true;
      icon.classList.add("spin");
      label.textContent = "Refreshing...";
      try {
        const res = await fetch("/api/data?t=" + Date.now(), { cache: "no-store" });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        DATA = await res.json();
        cmdCatalogCache = null;
        applyHeader();
        renderTabs();
        renderPanel(true);
        showStatus(`Refreshed at ${new Date().toLocaleTimeString()} — ${DATA.messages.length} messages, ${DATA.courseFiles.length} files, ${DATA.announcements.length} announcements.`);
      } catch (err) {
        showStatus(`Refresh failed: ${err.message}. Is "app.py --serve" running?`, true);
      } finally {
        btn.disabled = false;
        icon.classList.remove("spin");
        label.textContent = "Refresh";
      }
    }

    document.getElementById("refreshBtn").addEventListener("click", refreshData);
    document.getElementById("syncNowBtn")?.addEventListener("click", runSyncNow);
    document.getElementById("themeBtn").addEventListener("click", toggleTheme);
    document.getElementById("openCmdBtn").addEventListener("click", openCmdPalette);
    document.getElementById("cmdCloseBtn").addEventListener("click", closeCmdPalette);
    document.getElementById("cmdInput").addEventListener("input", () => { cmdIndex = 0; renderCmdResults(); });
    document.getElementById("commandPalette").addEventListener("click", (e) => { if (e.target.id === "commandPalette") closeCmdPalette(); });
    document.getElementById("pdfModal").addEventListener("click", (e) => { if (e.target.id === "pdfModal") closePdfModal(); });
    document.getElementById("pdfModalClose").addEventListener("click", closePdfModal);
    document.getElementById("globalSearch").addEventListener("input", (e) => {
      const val = e.target.value.trim();
      clearTimeout(searchDebounceTimer);
      searchDebounceTimer = setTimeout(() => {
        searchQuery = val;
        renderPanel();
      }, 140);
    });

    window.addEventListener("hashchange", () => {
      const h = String(window.location.hash || "").replace(/^#/, "").trim().toLowerCase();
      if (VALID_TABS.has(h) && h !== activeTab) switchTab(h, false);
    });

    document.addEventListener("keydown", (e) => {
      const cmdOpen = !document.getElementById("commandPalette").classList.contains("hidden");
      const pdfOpen = !document.getElementById("pdfModal").classList.contains("hidden");
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        if (cmdOpen) closeCmdPalette(); else openCmdPalette();
        return;
      }
      if (e.key === "Escape") {
        if (cmdOpen) closeCmdPalette();
        if (pdfOpen) closePdfModal();
        return;
      }
      if (cmdOpen) {
        if (e.key === "ArrowDown") { e.preventDefault(); cmdIndex = Math.min(cmdItems.length - 1, cmdIndex + 1); renderCmdResults(); }
        else if (e.key === "ArrowUp") { e.preventDefault(); cmdIndex = Math.max(0, cmdIndex - 1); renderCmdResults(); }
        else if (e.key === "Enter" && cmdItems[cmdIndex]) { e.preventDefault(); const it = cmdItems[cmdIndex]; closeCmdPalette(); it.run(); }
        return;
      }
      if (e.key === "/" && !["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement.tagName)) {
        e.preventDefault();
        openCmdPalette();
      }
    });

    document.getElementById("mobileMenuBtn")?.addEventListener("click", openMobileSidebar);
    document.getElementById("closeSidebarBtn")?.addEventListener("click", closeMobileSidebar);
    document.getElementById("sidebarBackdrop")?.addEventListener("click", closeMobileSidebar);
    document.getElementById("motionToggleBtn")?.addEventListener("click", () => {
      motionEnabled = !motionEnabled;
      localStorage.setItem("iium-motion", motionEnabled ? "on" : "off");
      syncMotionUI();
      if (motionEnabled) {
        initParticleCanvas();
        if (activeTab === "overview") initHero3D();
      } else if (hero3dStop) {
        hero3dStop(); hero3dStop = null;
      }
    });

    syncMotionUI();
    initOpeningCurtain();
    initDelegatedMotion();
    initScrollEffects();
    initParticleCanvas();
    initAmbientAudio();
    applyHeader();
    renderTabs();
    renderPanel(true);
    if (activeTab === "notebooks" && window.location.protocol !== "file:") {
      loadNlmStudio(nlmActiveCourse);
    }
    if (activeTab === "sources" && window.location.protocol !== "file:") {
      loadSetupStatus();
    }
  </script>
</body>
</html>
"""


def render_html(payload: dict[str, Any]) -> str:
    # Prevent accidental </script> termination inside JSON
    json_blob = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    return HTML_TEMPLATE.replace("__DATA_JSON__", json_blob)



def _has_real_data(data_dir: pathlib.Path) -> bool:
    for name in ("imaluum_cache.json", "italeem_cache.json", "messages.db"):
        p = data_dir / name
        if p.exists() and p.stat().st_size > 20:
            if name == "messages.db":
                try:
                    conn = sqlite3.connect(f"file:{p.as_posix()}?mode=ro", uri=True)
                    cnt = conn.execute("SELECT COUNT(*) FROM course_files").fetchone()[0] + conn.execute("SELECT COUNT(*) FROM messages").fetchone()[0]
                    conn.close()
                    if cnt > 0:
                        return True
                except Exception:
                    pass
            else:
                return True
    return False


def _resolve_payload(data_dir: pathlib.Path, force_demo: bool) -> dict[str, Any]:
    if force_demo:
        from demo_data import build_demo_payload
        return build_demo_payload()
    p = build_payload(data_dir)
    p["isDemo"] = False
    return p


def _spawn_wizard(script_args: list[str], cwd: pathlib.Path) -> tuple[bool, str]:
    try:
        kwargs: dict[str, Any] = {"cwd": str(cwd)}
        if os.name == "nt":
            kwargs["creationflags"] = getattr(subprocess, "CREATE_NEW_CONSOLE", 0)
        subprocess.Popen(script_args, **kwargs)
        return True, "Wizard opened in a new window. Follow the prompts there, then click Refresh!"
    except Exception as exc:
        return False, str(exc)

class PayloadCache:
    """Thread-safe mtime/size-fingerprinted cache for payload JSON and rendered HTML."""

    _WATCH_FILES = (
        "messages.db",
        "messages.db-wal",
        "imaluum_cache.json",
        "italeem_cache.json",
        "sources.json",
        "sync_state.json",
        "my_notes.md",
        "notebooklm_map.json",
        "wa_listener.log",
        "game_state.json",
    )
    _WATCH_DIRS = ("digests", "courses")

    def __init__(self, data_dir: pathlib.Path, demo_flag: dict[str, bool]) -> None:
        self.data_dir = data_dir
        self.demo_flag = demo_flag
        self._lock = threading.Lock()
        self._state: tuple[Any, dict[str, Any], bytes, bytes, str, str] | None = None

    def _fingerprint(self) -> tuple[Any, ...]:
        parts: list[Any] = []
        for name in self._WATCH_FILES:
            p = self.data_dir / name
            try:
                st = p.stat()
                parts.append((name, st.st_mtime_ns, st.st_size))
            except OSError:
                parts.append((name, 0, 0))
        for dname in self._WATCH_DIRS:
            d = self.data_dir / dname
            try:
                st = d.stat()
                parts.append((dname, st.st_mtime_ns, st.st_size))
            except OSError:
                parts.append((dname, 0, 0))
        return tuple(parts)

    def invalidate(self) -> None:
        with self._lock:
            self._state = None

    def get(self, force: bool = False) -> tuple[dict[str, Any], bytes, bytes, str, str]:
        with self._lock:
            fp = (bool(self.demo_flag.get("demo")), self._fingerprint())
            if not force and self._state is not None and self._state[0] == fp:
                _, payload, json_bytes, html_bytes, etag_json, etag_html = self._state
                return payload, json_bytes, html_bytes, etag_json, etag_html

            payload = _resolve_payload(self.data_dir, bool(self.demo_flag.get("demo")))
            json_bytes = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            html_bytes = render_html(payload).encode("utf-8")
            etag_json = f'"{hashlib.sha1(json_bytes).hexdigest()[:16]}"'
            etag_html = f'"{hashlib.sha1(html_bytes).hexdigest()[:16]}"'
            self._state = (fp, payload, json_bytes, html_bytes, etag_json, etag_html)
            return payload, json_bytes, html_bytes, etag_json, etag_html


def serve_dashboard(data_dir: pathlib.Path, port: int, open_browser: bool = True, force_demo: bool = False) -> None:
    ALLOWED_ARTIFACTS = {"site", "quiz", "flashcards", "report"}
    STUDIO_TTL_S = 45.0
    demo_state = {"demo": bool(force_demo or not _has_real_data(data_dir))}
    sync_state_mem: dict[str, Any] = {"running": False, "last_result": None}
    sync_lock = threading.Lock()
    payload_cache = PayloadCache(data_dir, demo_state)
    studio_lock = threading.Lock()
    studio_cache: dict[str, tuple[float, bytes]] = {}

    class Handler(http.server.BaseHTTPRequestHandler):
        def _send(
            self,
            code: int,
            content_type: str,
            body: bytes,
            etag: str = "",
            compressible: bool = True,
        ) -> None:
            try:
                if etag and self.headers.get("If-None-Match") == etag:
                    self.send_response(304)
                    self.send_header("ETag", etag)
                    self.send_header("Cache-Control", "no-cache")
                    self.end_headers()
                    return

                send_body = body
                use_gzip = (
                    compressible
                    and len(body) >= 1024
                    and "gzip" in (self.headers.get("Accept-Encoding") or "").lower()
                    and (content_type.startswith("text/") or "json" in content_type)
                )
                if use_gzip:
                    send_body = gzip.compress(body, compresslevel=5)

                self.send_response(code)
                self.send_header("Content-Type", content_type)
                self.send_header("Cache-Control", "no-cache")
                if etag:
                    self.send_header("ETag", etag)
                if use_gzip:
                    self.send_header("Content-Encoding", "gzip")
                    self.send_header("Vary", "Accept-Encoding")
                self.send_header("Content-Length", str(len(send_body)))
                self.end_headers()
                self.wfile.write(send_body)
            except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
                pass

        def do_GET(self) -> None:
            path = self.path.split("?", 1)[0]
            force_refresh = ("t=" in self.path or "force=1" in self.path)
            if path in ("/", "/index.html", "/dashboard.html"):
                _, _, html_bytes, _, etag_html = payload_cache.get(force=force_refresh)
                self._send(200, "text/html; charset=utf-8", html_bytes, etag=etag_html)
            elif path == "/api/data":
                _, json_bytes, _, etag_json, _ = payload_cache.get(force=force_refresh)
                self._send(200, "application/json; charset=utf-8", json_bytes, etag=etag_json)
            elif path == "/api/setup/status":
                try:
                    from connectors.imaluum import has_credentials
                    im_ok = has_credentials()
                except Exception:
                    im_ok = False
                it_cookies = data_dir / "secrets" / "italeem_cookies.json"
                wa_auth = data_dir / "secrets" / "wa_auth"
                tg_sess = data_dir / "secrets" / "telegram.session"
                out = {
                    "demo": bool(demo_state["demo"]),
                    "imaluum_ready": im_ok,
                    "italeem_ready": it_cookies.exists(),
                    "wa_ready": wa_auth.exists(),
                    "tg_ready": tg_sess.exists(),
                    "node_available": bool(shutil.which("node")),
                    "nlm_available": bool(shutil.which("nlm")),
                }
                self._send(200, "application/json; charset=utf-8", json.dumps(out).encode("utf-8"))
            elif path == "/api/sync/status":
                with sync_lock:
                    self._send(200, "application/json; charset=utf-8", json.dumps(sync_state_mem, ensure_ascii=False).encode("utf-8"))
            elif path == "/api/nlm/studio":
                qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                course = (qs.get("course") or [""])[0].strip().upper()
                force_studio = (qs.get("force") or [""])[0] == "1"
                nb_map = read_json(data_dir / "notebooklm_map.json", {})
                info = nb_map.get(course)
                if not info or not info.get("id"):
                    self._send(404, "application/json; charset=utf-8", json.dumps({"error": f"No notebook mapped for {course}"}).encode("utf-8"))
                    return
                if not force_studio:
                    with studio_lock:
                        cached = studio_cache.get(course)
                        if cached and (time.monotonic() - cached[0]) < STUDIO_TTL_S:
                            self._send(200, "application/json; charset=utf-8", cached[1])
                            return
                try:
                    proc = subprocess.run(
                        ["nlm", "studio", "status", info["id"], "--json", "--full"],
                        capture_output=True, text=True, timeout=60,
                    )
                    if proc.returncode != 0:
                        self._send(500, "application/json; charset=utf-8", json.dumps({"error": proc.stderr.strip() or proc.stdout.strip()}).encode("utf-8"))
                        return
                    raw = json.loads(proc.stdout)
                    artifacts = raw.get("artifacts", raw) if isinstance(raw, dict) else raw
                    body = json.dumps({"course": course, "artifacts": artifacts}, ensure_ascii=False).encode("utf-8")
                    with studio_lock:
                        studio_cache[course] = (time.monotonic(), body)
                    self._send(200, "application/json; charset=utf-8", body)
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
            elif path.startswith("/game-assets/"):
                fname = pathlib.Path(urllib.parse.unquote(path[len("/game-assets/"):])).name
                if not fname or "/" in fname or "\\" in fname or ".." in fname:
                    self._send(403, "text/plain; charset=utf-8", b"Forbidden")
                    return
                candidates = [data_dir / "game_assets" / fname]
                if "APP_ROOT" in globals():
                    candidates.append(APP_ROOT / "game_assets" / fname)
                target = next((p.resolve() for p in candidates if p.is_file()), None)
                if not target:
                    self._send(404, "text/plain; charset=utf-8", b"Asset not found")
                    return
                st = target.stat()
                a_etag = f'"{st.st_mtime_ns:x}-{st.st_size:x}"'
                if self.headers.get("If-None-Match") == a_etag:
                    try:
                        self.send_response(304)
                        self.send_header("ETag", a_etag)
                        self.send_header("Cache-Control", "public, max-age=86400")
                        self.end_headers()
                    except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
                        pass
                    return
                mime = "image/webp" if target.suffix.lower() == ".webp" else (mimetypes.guess_type(target.name)[0] or "application/octet-stream")
                try:
                    body = target.read_bytes()
                    self.send_response(200)
                    self.send_header("Content-Type", mime)
                    self.send_header("ETag", a_etag)
                    self.send_header("Cache-Control", "public, max-age=86400")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
                    pass
            elif path.startswith("/files/"):
                rel_raw = urllib.parse.unquote(path[len("/files/"):])
                courses_root = (data_dir / "courses").resolve()
                target = (courses_root / rel_raw).resolve()
                try:
                    target.relative_to(courses_root)
                except ValueError:
                    self._send(403, "text/plain; charset=utf-8", b"Forbidden")
                    return
                if not target.is_file():
                    self._send(404, "text/plain; charset=utf-8", b"File not found")
                    return
                st = target.stat()
                file_etag = f'"{st.st_mtime_ns:x}-{st.st_size:x}"'
                if self.headers.get("If-None-Match") == file_etag:
                    try:
                        self.send_response(304)
                        self.send_header("ETag", file_etag)
                        self.send_header("Cache-Control", "no-cache")
                        self.end_headers()
                    except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
                        pass
                    return
                mime, _ = mimetypes.guess_type(target.name)
                if target.suffix.lower() == ".pdf":
                    mime = "application/pdf"
                elif target.suffix.lower() in (".md", ".txt", ".log", ".csv"):
                    mime = "text/plain; charset=utf-8"
                elif not mime:
                    mime = "application/octet-stream"
                try:
                    body = target.read_bytes()
                    self.send_response(200)
                    self.send_header("Content-Type", mime)
                    self.send_header("ETag", file_etag)
                    self.send_header("Cache-Control", "no-cache")
                    self.send_header("Content-Disposition", f'inline; filename="{urllib.parse.quote(target.name)}"')
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
                    pass
            else:
                self._send(404, "text/plain; charset=utf-8", b"Not found")

        def do_POST(self) -> None:
            path = self.path.split("?", 1)[0]
            try:
                length = int(self.headers.get("Content-Length", "0"))
                if length > 150_000:
                    self._send(413, "application/json; charset=utf-8", b'{"error":"Payload too large"}')
                    return
                req_data = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            except Exception as exc:
                self._send(400, "application/json; charset=utf-8", json.dumps({"error": f"Invalid JSON: {exc}"}).encode("utf-8"))
                return

            if path == "/api/demo/toggle":
                demo_state["demo"] = not demo_state["demo"]
                payload_cache.invalidate()
                self._send(200, "application/json; charset=utf-8", json.dumps({"demo": demo_state["demo"]}).encode("utf-8"))
                return

            if path == "/api/sync":
                with sync_lock:
                    if sync_state_mem["running"]:
                        self._send(200, "application/json; charset=utf-8", json.dumps({"ok": True, "running": True}).encode("utf-8"))
                        return
                    sync_state_mem["running"] = True

                def _worker() -> None:
                    try:
                        from sync_all import run_sync
                        res = run_sync(download_files=True)
                        demo_state["demo"] = not _has_real_data(data_dir)
                        payload_cache.invalidate()
                        with sync_lock:
                            sync_state_mem["last_result"] = res
                    except Exception as exc:
                        with sync_lock:
                            sync_state_mem["last_result"] = {"error": str(exc)}
                    finally:
                        with sync_lock:
                            sync_state_mem["running"] = False

                threading.Thread(target=_worker, daemon=True).start()
                self._send(200, "application/json; charset=utf-8", json.dumps({"ok": True, "started": True}).encode("utf-8"))
                return

            if path == "/api/setup/italeem":
                ok, msg = _spawn_wizard([sys.executable, str(APP_ROOT / "setup_italeem_browser.py")], APP_ROOT)
                self._send(200 if ok else 500, "application/json; charset=utf-8", json.dumps({"ok": ok, "message": msg}).encode("utf-8"))
                return

            if path == "/api/setup/whatsapp":
                node_bin = shutil.which("node")
                if not node_bin:
                    self._send(400, "application/json; charset=utf-8", json.dumps({"error": "Node.js is not installed. Install LTS from https://nodejs.org/ first."}).encode("utf-8"))
                    return
                wa_dir = APP_ROOT / "connectors" / "whatsapp_listener"
                ok, msg = _spawn_wizard([node_bin, str(wa_dir / "setup_whatsapp.mjs")], wa_dir)
                self._send(200 if ok else 500, "application/json; charset=utf-8", json.dumps({"ok": ok, "message": msg}).encode("utf-8"))
                return

            if path == "/api/setup/telegram":
                ok, msg = _spawn_wizard([sys.executable, str(APP_ROOT / "setup_telegram.py")], APP_ROOT)
                self._send(200 if ok else 500, "application/json; charset=utf-8", json.dumps({"ok": ok, "message": msg}).encode("utf-8"))
                return

            if path == "/api/setup/imaluum":
                matric = str(req_data.get("matric") or "").strip()
                password = str(req_data.get("password") or "")
                if not matric or not password:
                    self._send(400, "application/json; charset=utf-8", b'{"error":"Matric and password are required"}')
                    return
                try:
                    import keyring
                    from connectors.imaluum import KEYRING_MATRIC_KEY, KEYRING_SERVICE, sync_imaluum
                    keyring.set_password(KEYRING_SERVICE, KEYRING_MATRIC_KEY, matric)
                    keyring.set_password(KEYRING_SERVICE, matric, password)
                    res = sync_imaluum()
                    if res.get("ok"):
                        demo_state["demo"] = False
                    payload_cache.invalidate()
                    c = res.get("cache") or {}
                    msg = f"Saved to OS Keyring! Synced {len(c.get('courses', []))} courses & {len(c.get('exams', []))} exam rows." if res.get("ok") else f"Saved to OS Keyring (note: {res.get('reason', 'sync skipped')})."
                    self._send(200, "application/json; charset=utf-8", json.dumps({"ok": True, "message": msg}).encode("utf-8"))
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
                return

            if path == "/api/setup/notebooks":
                code = str(req_data.get("code") or "").strip().upper()
                title = str(req_data.get("title") or code).strip()
                url_val = str(req_data.get("url") or "").strip()
                if not code or not url_val.startswith("https://"):
                    self._send(400, "application/json; charset=utf-8", b'{"error":"Valid course code and https:// URL required"}')
                    return
                m = re.search(r"/notebook/([a-f0-9-]+)", url_val, re.I)
                nb_id = m.group(1) if m else ""
                nb_path = data_dir / "notebooklm_map.json"
                nb_map = read_json(nb_path, {})
                nb_map[code] = {"id": nb_id, "title": title, "url": url_val, "style": "Custom NotebookLM Study Guide"}
                nb_path.parent.mkdir(parents=True, exist_ok=True)
                nb_path.write_text(json.dumps(nb_map, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
                payload_cache.invalidate()
                self._send(200, "application/json; charset=utf-8", b'{"ok":true}')
                return

            if path == "/api/game":
                if not isinstance(req_data, dict):
                    self._send(400, "application/json; charset=utf-8", b'{"error":"game state must be a JSON object"}')
                    return
                try:
                    game_path = data_dir / "game_state.json"
                    game_path.parent.mkdir(parents=True, exist_ok=True)
                    tmp_path = game_path.with_suffix(".tmp")
                    tmp_path.write_text(json.dumps(req_data, indent=2, ensure_ascii=False), encoding="utf-8")
                    tmp_path.replace(game_path)
                    payload_cache.invalidate()
                    self._send(200, "application/json; charset=utf-8", b'{"ok":true}')
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
                return

            if path == "/api/notes":
                content = req_data.get("content")
                if not isinstance(content, str) or len(content) > 100_000:
                    self._send(400, "application/json; charset=utf-8", b'{"error":"content must be a string <= 100KB"}')
                    return
                try:
                    notes_path = data_dir / "my_notes.md"
                    notes_path.write_text(content, encoding="utf-8")
                    payload_cache.invalidate()
                    self._send(200, "application/json; charset=utf-8", json.dumps({"ok": True, "saved_at": dt.datetime.now().isoformat()}).encode("utf-8"))
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
                return

            if path == "/api/nlm/query":
                try:
                    course = str(req_data.get("course") or "").strip().upper()
                    question = str(req_data.get("question") or "").strip()
                    conv_id = str(req_data.get("conversation_id") or "").strip()
                    if not question:
                        self._send(400, "application/json; charset=utf-8", b'{"error":"Question cannot be empty"}')
                        return
                    nb_map = read_json(data_dir / "notebooklm_map.json", {})
                    info = nb_map.get(course)
                    if not info or not info.get("id"):
                        self._send(404, "application/json; charset=utf-8", json.dumps({"error": f"No notebook mapped for {course}"}).encode("utf-8"))
                        return
                    cmd = ["nlm", "query", "notebook", info["id"], question, "--json"]
                    if conv_id:
                        cmd.extend(["-c", conv_id])
                    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
                    if proc.returncode != 0:
                        self._send(500, "application/json; charset=utf-8", json.dumps({"error": proc.stderr.strip() or proc.stdout.strip()}).encode("utf-8"))
                        return
                    raw = json.loads(proc.stdout)
                    out = {
                        "answer": raw.get("answer") or raw.get("response") or raw.get("text") or proc.stdout.strip(),
                        "conversation_id": raw.get("conversation_id") or conv_id,
                    }
                    self._send(200, "application/json; charset=utf-8", json.dumps(out, ensure_ascii=False).encode("utf-8"))
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
                return

            if path == "/api/nlm/create":
                try:
                    course = str(req_data.get("course") or "").strip().upper()
                    artifact_type = str(req_data.get("artifact_type") or "").strip().lower()
                    prompt = str(req_data.get("prompt") or "").strip()
                    if artifact_type not in ALLOWED_ARTIFACTS:
                        self._send(400, "application/json; charset=utf-8", json.dumps({"error": f"Unsupported artifact_type: {artifact_type}"}).encode("utf-8"))
                        return
                    nb_map = read_json(data_dir / "notebooklm_map.json", {})
                    info = nb_map.get(course)
                    if not info or not info.get("id"):
                        self._send(404, "application/json; charset=utf-8", json.dumps({"error": f"No notebook mapped for {course}"}).encode("utf-8"))
                        return
                    nb_id = info["id"]
                    default_focus = prompt or f"Create a clear, exam-focused {artifact_type} for {course}."
                    if artifact_type == "site":
                        cmd = ["nlm", "site", "create", nb_id, "--focus", prompt or f"Build an interactive ELI5 study website for {course} covering the key concepts, analogies, definitions, and self-checks.", "--confirm", "--json"]
                    elif artifact_type == "quiz":
                        cmd = ["nlm", "quiz", "create", nb_id, "--count", "5", "--difficulty", "3", "--focus", default_focus, "--confirm", "--json"]
                    elif artifact_type == "flashcards":
                        cmd = ["nlm", "flashcards", "create", nb_id, "--difficulty", "medium", "--focus", default_focus, "--confirm", "--json"]
                    else:
                        if prompt:
                            cmd = ["nlm", "report", "create", nb_id, "--format", "Create Your Own", "--prompt", prompt, "--confirm", "--json"]
                        else:
                            cmd = ["nlm", "report", "create", nb_id, "--format", "Study Guide", "--confirm", "--json"]
                    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
                    if proc.returncode != 0:
                        self._send(500, "application/json; charset=utf-8", json.dumps({"error": proc.stderr.strip() or proc.stdout.strip()}).encode("utf-8"))
                        return
                    with studio_lock:
                        studio_cache.pop(course, None)
                    try:
                        payload_out = json.loads(proc.stdout)
                    except Exception:
                        payload_out = {"status": "queued", "raw": proc.stdout.strip()}
                    self._send(200, "application/json; charset=utf-8", json.dumps(payload_out, ensure_ascii=False).encode("utf-8"))
                except Exception as exc:
                    self._send(500, "application/json; charset=utf-8", json.dumps({"error": str(exc)}).encode("utf-8"))
                return

            self._send(404, "text/plain; charset=utf-8", b"Not found")

        def log_message(self, fmt: str, *args: Any) -> None:
            pass

    mode = "DEMO MODE" if demo_state["demo"] else "LIVE LOCAL"
    url = f"http://127.0.0.1:{port}"
    server = http.server.ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"Serving IIUM Sanctuary [{mode}] at {url} (Ctrl+C to stop)")
    if open_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        server.server_close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Run IIUM Sanctuary local dashboard server.")
    parser.add_argument("--data-dir", type=pathlib.Path, default=DATA_DIR)
    parser.add_argument("--out", type=pathlib.Path, default=DEFAULT_OUT)
    parser.add_argument("--serve", action="store_true", help="Serve live dashboard with working Refresh button")
    parser.add_argument("--port", type=int, default=8765, help="Port for --serve (default: 8765)")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser in --serve mode")
    parser.add_argument("--demo", action="store_true", help="Preview with fictional IIUM sample data")
    args = parser.parse_args()

    payload = _resolve_payload(args.data_dir, args.demo or not _has_real_data(args.data_dir))
    html = render_html(payload)

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(html, encoding="utf-8")
    print(
        f"Wrote {args.out} "
        f"({len(payload['messages'])} messages, "
        f"{len(payload['courseFiles'])} files, "
        f"{len(payload['announcements'])} announcements, "
        f"{len(payload['assignments'])} assignments, "
        f"{len(payload['exams'])} exams)"
    )

    if args.serve:
        serve_dashboard(args.data_dir, args.port, open_browser=not args.no_browser, force_demo=args.demo)


if __name__ == "__main__":
    main()
