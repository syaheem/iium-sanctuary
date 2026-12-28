"""Dedicated Chrome Remote Debugging (CDP) crawler & structured PDF downloader for i-Ta'LeEm."""

from __future__ import annotations

import asyncio
import json
import os
import re
import socket
import subprocess
import time
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urljoin, urlparse
from urllib.request import urlopen

import requests
import websockets
from bs4 import BeautifulSoup
from pypdf import PdfReader

from storage import (
    CHROME_PROFILE_DIR,
    COURSES_DIR,
    ITALEEM_CACHE_FILE,
    ensure_data_layout,
    load_secret_json,
    load_sources,
    load_sync_state,
    now_myt,
    open_messages_db,
    save_secret_json,
    save_sources,
    save_sync_state,
    upsert_course_file,
)

ITALEEM_BASE = "https://italeemc.iium.edu.my"
ITALEEM_LOGIN_URL = f"{ITALEEM_BASE}/login/index.php?authCASattras=CASattras"

COURSE_CODE_RE = re.compile(r"\b([A-Z]{4}\s?\d{4})\b")
INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
ASSIGN_KEYWORDS_RE = re.compile(
    r"\b(assign|assignment|project|lab|rubric|tutorial|quiz|test|exam|report|case\s*study|submission|proposal)\b",
    re.IGNORECASE,
)

ALLOWED_EXTENSIONS = {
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
SLIDE_EXTENSIONS = {".pdf", ".ppt", ".pptx", ".key"}
MAX_FILE_BYTES = 50 * 1024 * 1024  # 50 MB safety cap
MAX_PDF_PAGES = 60
MAX_PDF_CHARS = 60_000


def find_chrome_executable() -> str | None:
    """Locate Chrome/Chromium (or Edge fallback) across Windows, macOS, and Linux."""
    import shutil
    local_app = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        str(Path(local_app) / "Google" / "Chrome" / "Application" / "chrome.exe") if local_app else "",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        shutil.which("google-chrome") or "",
        shutil.which("chromium") or "",
        shutil.which("chromium-browser") or "",
    ]
    for path in candidates:
        if path and Path(path).exists():
            return path
    return None


def pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def is_browser_configured() -> bool:
    return CHROME_PROFILE_DIR.exists() and any(CHROME_PROFILE_DIR.iterdir())


def extract_course_code(name: str, fallback_id: str | int = "") -> str:
    match = COURSE_CODE_RE.search(name or "")
    if match:
        return re.sub(r"\s+", "", match.group(1)).upper()
    cleaned = sanitize_filename(name, max_len=30)
    return cleaned.upper() if cleaned else f"COURSE_{fallback_id}"


def sanitize_filename(name: str, max_len: int = 90) -> str:
    cleaned = unquote(str(name or "").strip())
    cleaned = INVALID_FILENAME_RE.sub("_", cleaned)
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("._ ")
    if len(cleaned) <= max_len:
        return cleaned or "file"
    stem, dot, ext = cleaned.rpartition(".")
    if dot and len(ext) <= 8:
        keep = max(10, max_len - len(ext) - 1)
        return f"{stem[:keep].rstrip('._ ')}.{ext}"
    return cleaned[:max_len].rstrip("._ ")


def classify_resource_category(
    filename: str,
    *,
    section_name: str = "",
    link_title: str = "",
    from_assignment: bool = False,
) -> str:
    """Route every course file into a clean, ordered subfolder."""
    if from_assignment:
        return "03_Assignments_and_Projects"
    combined = f"{section_name} {link_title} {filename}"
    if ASSIGN_KEYWORDS_RE.search(combined):
        return "03_Assignments_and_Projects"
    ext = Path(filename).suffix.lower()
    if ext in SLIDE_EXTENSIONS:
        return "02_Lectures_and_Slides"
    return "04_Other_Resources"


def format_ordered_filename(section_index: int, raw_filename: str, section_name: str = "") -> str:
    """Prefix files with zero-padded section index so Explorer sorts them in course order."""
    idx_prefix = f"{max(0, section_index):02d}"
    clean_file = sanitize_filename(raw_filename, max_len=80)
    if re.match(r"^\d{2}_", clean_file):
        return clean_file
    sec_tag = ""
    if section_name:
        sec_clean = sanitize_filename(section_name, max_len=24)
        if sec_clean and sec_clean.lower() not in clean_file.lower():
            sec_tag = f"{sec_clean}_"
    combined = f"{idx_prefix}_{sec_tag}{clean_file}"
    return sanitize_filename(combined, max_len=95)


def extract_pdf_text(pdf_path: Path, max_pages: int = MAX_PDF_PAGES, max_chars: int = MAX_PDF_CHARS) -> str:
    """Extract searchable text from a downloaded PDF without failing on scanned/malformed files."""
    if pdf_path.suffix.lower() != ".pdf" or not pdf_path.exists():
        return ""
    try:
        reader = PdfReader(str(pdf_path))
        chunks: list[str] = []
        total = 0
        for page in reader.pages[:max_pages]:
            txt = page.extract_text() or ""
            if not txt.strip():
                continue
            chunks.append(txt)
            total += len(txt)
            if total >= max_chars:
                break
        return "\n".join(chunks)[:max_chars]
    except Exception:
        return ""


def get_italeem_browser_cache() -> dict[str, Any]:
    ensure_data_layout()
    if not ITALEEM_CACHE_FILE.exists():
        return {"exists": False, "captured_at": None, "courses": [], "assignments": [], "grades": [], "announcements": []}
    data = json.loads(ITALEEM_CACHE_FILE.read_text(encoding="utf-8"))
    data["exists"] = True
    return data


def _save_italeem_browser_cache(payload: dict[str, Any]) -> dict[str, Any]:
    ensure_data_layout()
    ITALEEM_CACHE_FILE.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    payload["exists"] = True
    return payload


def launch_dedicated_chrome(port: int, *, headless: bool = True, start_url: str = "about:blank") -> subprocess.Popen:
    chrome = find_chrome_executable()
    if not chrome:
        raise RuntimeError("Google Chrome (or Edge) not found on this PC.")
    CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    args = [
        chrome,
        f"--remote-debugging-port={port}",
        f"--user-data-dir={CHROME_PROFILE_DIR}",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-background-networking",
    ]
    if headless:
        args.extend(["--headless=new", "--disable-gpu"])
    args.append(start_url)
    return subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def _wait_for_cdp_version(port: int, timeout_s: float = 15.0) -> dict[str, Any]:
    deadline = time.time() + timeout_s
    last_err: Exception | None = None
    while time.time() < deadline:
        try:
            with urlopen(f"http://127.0.0.1:{port}/json/version", timeout=2) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as exc:
            last_err = exc
            time.sleep(0.35)
    raise RuntimeError(f"Chrome CDP endpoint did not start on port {port}: {last_err}")


def list_cdp_targets(port: int) -> list[dict[str, Any]]:
    with urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as resp:
        return json.loads(resp.read().decode("utf-8"))


async def _fetch_cookies_via_cdp(ws_url: str) -> list[dict[str, Any]]:
    async with websockets.connect(ws_url, max_size=10 * 1024 * 1024) as ws:
        await ws.send(json.dumps({"id": 1, "method": "Storage.getCookies"}))
        raw = await asyncio.wait_for(ws.recv(), timeout=10)
        msg = json.loads(raw)
        if "result" in msg and "cookies" in msg["result"]:
            return msg["result"]["cookies"]
        await ws.send(json.dumps({"id": 2, "method": "Network.getAllCookies"}))
        raw2 = await asyncio.wait_for(ws.recv(), timeout=10)
        return json.loads(raw2).get("result", {}).get("cookies", [])


def capture_italeem_cookies_from_port(port: int) -> list[dict[str, Any]]:
    ver = _wait_for_cdp_version(port)
    ws_url = ver.get("webSocketDebuggerUrl")
    if not ws_url:
        raise RuntimeError("Missing webSocketDebuggerUrl from Chrome CDP.")
    cookies = asyncio.run(_fetch_cookies_via_cdp(ws_url))
    return [
        c
        for c in cookies
        if any(dom in str(c.get("domain", "")).lower() for dom in ("iium.edu.my",))
    ]


def _build_session_from_cookies(cookies: list[dict[str, Any]]) -> requests.Session:
    sess = requests.Session()
    sess.headers.update({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/130.0.0.0 iium-tracker/2.0"})
    for c in cookies:
        name = c.get("name")
        value = c.get("value")
        domain = c.get("domain", "")
        path = c.get("path", "/")
        if name and value is not None:
            sess.cookies.set(name, value, domain=domain, path=path)
    return sess


def _is_login_redirect(resp: requests.Response) -> bool:
    u = resp.url.lower()
    if "sso.iium.edu.my" in u or "cas.iium.edu.my" in u:
        return True
    if "italeemc.iium.edu.my/login/" in u:
        return True
    return False


def _filename_from_response(resp: requests.Response, fallback: str = "resource") -> str:
    cd = resp.headers.get("Content-Disposition", "")
    m_utf = re.search(r"filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;]+)", cd)
    if m_utf:
        return unquote(m_utf.group(1).strip().strip('"'))
    m_std = re.search(r'filename\s*=\s*"?([^";]+)"?', cd)
    if m_std:
        return unquote(m_std.group(1).strip())
    path_name = Path(urlparse(resp.url).path).name
    if path_name and "." in path_name:
        return unquote(path_name)
    ctype = resp.headers.get("Content-Type", "").lower()
    if "pdf" in ctype:
        return f"{fallback}.pdf"
    return fallback


def _discover_courses(sess: requests.Session) -> list[dict[str, Any]]:
    courses_by_id: dict[int, dict[str, Any]] = {}

    for url in (f"{ITALEEM_BASE}/my/courses.php", f"{ITALEEM_BASE}/my/"):
        resp = sess.get(url, timeout=20, allow_redirects=True)
        if _is_login_redirect(resp):
            raise PermissionError("session_expired")
        soup = BeautifulSoup(resp.text, "html.parser")

        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/course/view.php" not in href:
                continue
            qs = parse_qs(urlparse(href).query)
            cid_list = qs.get("id")
            if not cid_list or not cid_list[0].isdigit():
                continue
            cid = int(cid_list[0])
            if cid == 1:
                continue
            title = " ".join(a.get_text(" ", strip=True).split())
            if not title or title.lower() in {"course", "enter"}:
                continue
            existing = courses_by_id.get(cid)
            if not existing or len(title) > len(existing["fullname"]):
                courses_by_id[cid] = {
                    "id": cid,
                    "fullname": title,
                    "code": extract_course_code(title, cid),
                    "url": f"{ITALEEM_BASE}/course/view.php?id={cid}",
                }

        # Always merge Moodle AJAX enrolled courses (HTML /my/courses.php only shows recent/sidebar links!)
        sk_match = re.search(r'"sesskey":"([^"]+)"', resp.text)
        if sk_match:
            sesskey = sk_match.group(1)
            ajax_url = f"{ITALEEM_BASE}/lib/ajax/service.php?sesskey={sesskey}&info=core_course_get_enrolled_courses_by_timeline_classification"
            payload = [
                {
                    "index": 0,
                    "methodname": "core_course_get_enrolled_courses_by_timeline_classification",
                    "args": {"offset": 0, "limit": 0, "classification": "all", "sort": "fullname"},
                }
            ]
            try:
                ar = sess.post(ajax_url, json=payload, timeout=20)
                aj = ar.json()
                if isinstance(aj, list) and aj and not aj[0].get("error"):
                    for c in aj[0].get("data", {}).get("courses", []):
                        cid = int(c["id"])
                        fullname = str(c.get("fullname") or c.get("shortname") or f"Course {cid}")
                        courses_by_id[cid] = {
                            "id": cid,
                            "fullname": fullname,
                            "code": extract_course_code(f"{c.get('shortname', '')} {fullname}", cid),
                            "url": f"{ITALEEM_BASE}/course/view.php?id={cid}",
                        }
            except Exception:
                pass

    return sorted(courses_by_id.values(), key=lambda x: x["code"])


def _ensure_course_dirs(course_code: str) -> Path:
    cdir = COURSES_DIR / sanitize_filename(course_code, max_len=40).upper()
    for sub in ("01_Announcements", "02_Lectures_and_Slides", "03_Assignments_and_Projects", "04_Other_Resources"):
        (cdir / sub).mkdir(parents=True, exist_ok=True)
    return cdir


def _download_resource(
    sess: requests.Session,
    url: str,
    *,
    course_code: str,
    course_dir: Path,
    section_index: int,
    section_name: str,
    link_title: str,
    from_assignment: bool,
    existing_by_url: dict[str, dict[str, Any]],
    conn: Any,
) -> dict[str, Any] | None:
    if not url or not url.startswith("http"):
        return None
    cached = existing_by_url.get(url)
    if cached and Path(cached["file_path"]).exists():
        return {"skipped": True, "file_path": cached["file_path"], "filename": cached["filename"], "category": cached["category"]}

    try:
        with sess.get(url, timeout=30, stream=True, allow_redirects=True) as resp:
            if _is_login_redirect(resp) or resp.status_code != 200:
                return None
            ctype = resp.headers.get("Content-Type", "").lower()
            # If /mod/resource/view.php served an HTML wrapper page, find embedded pluginfile link
            if "text/html" in ctype:
                html_text = resp.text
                soup = BeautifulSoup(html_text, "html.parser")
                pf = soup.find("a", href=re.compile(r"pluginfile\.php"))
                if pf and pf.get("href"):
                    nested_url = urljoin(resp.url, pf["href"])
                    return _download_resource(
                        sess,
                        nested_url,
                        course_code=course_code,
                        course_dir=course_dir,
                        section_index=section_index,
                        section_name=section_name,
                        link_title=link_title,
                        from_assignment=from_assignment,
                        existing_by_url=existing_by_url,
                        conn=conn,
                    )
                obj = soup.find(["object", "iframe", "embed"], attrs={"data": True}) or soup.find(
                    ["iframe", "embed"], attrs={"src": re.compile(r"pluginfile\.php")}
                )
                if obj:
                    nested = obj.get("data") or obj.get("src")
                    if nested:
                        return _download_resource(
                            sess,
                            urljoin(resp.url, nested),
                            course_code=course_code,
                            course_dir=course_dir,
                            section_index=section_index,
                            section_name=section_name,
                            link_title=link_title,
                            from_assignment=from_assignment,
                            existing_by_url=existing_by_url,
                            conn=conn,
                        )
                return None

            raw_name = _filename_from_response(resp, fallback=sanitize_filename(link_title, max_len=50))
            ext = Path(raw_name).suffix.lower()
            if ext not in ALLOWED_EXTENSIONS:
                return None

            clen = resp.headers.get("Content-Length")
            if clen and clen.isdigit() and int(clen) > MAX_FILE_BYTES:
                return None

            category = classify_resource_category(
                raw_name,
                section_name=section_name,
                link_title=link_title,
                from_assignment=from_assignment,
            )
            ordered_name = format_ordered_filename(section_index, raw_name, section_name=section_name)
            dest = course_dir / category / ordered_name

            total = 0
            tmp_dest = dest.with_suffix(dest.suffix + ".part")
            with tmp_dest.open("wb") as f:
                for chunk in resp.iter_content(chunk_size=65536):
                    if not chunk:
                        continue
                    total += len(chunk)
                    if total > MAX_FILE_BYTES:
                        f.close()
                        tmp_dest.unlink(missing_ok=True)
                        return None
                    f.write(chunk)
            tmp_dest.replace(dest)
    except Exception:
        return None

    extracted = extract_pdf_text(dest) if dest.suffix.lower() == ".pdf" else ""
    upsert_course_file(
        conn,
        course_code=course_code,
        category=category,
        section_name=section_name,
        filename=ordered_name,
        file_path=str(dest),
        source_url=url,
        size_bytes=total,
        extracted_text=extracted,
    )
    existing_by_url[url] = {
        "file_path": str(dest),
        "filename": ordered_name,
        "category": category,
    }
    return {
        "skipped": False,
        "file_path": str(dest),
        "filename": ordered_name,
        "category": category,
        "size_bytes": total,
        "text_chars": len(extracted),
    }


def _crawl_course(
    sess: requests.Session,
    course: dict[str, Any],
    *,
    download_files: bool,
    existing_by_url: dict[str, dict[str, Any]],
    conn: Any,
) -> dict[str, Any]:
    cid = course["id"]
    code = course["code"]
    course_dir = _ensure_course_dirs(code)

    resp = sess.get(course["url"], timeout=20, allow_redirects=True)
    if _is_login_redirect(resp):
        raise PermissionError("session_expired")
    soup = BeautifulSoup(resp.text, "html.parser")

    announcements: list[dict[str, str]] = []
    assignments: list[dict[str, str]] = []
    grades: list[dict[str, str]] = []
    new_files: list[dict[str, Any]] = []
    skipped_files = 0
    visited_forums: set[str] = set()
    visited_assigns: set[str] = set()
    visited_folders: set[str] = set()

    sections = soup.select("li.section.main, div.section, [data-for='section']")
    if not sections:
        sections = [soup]

    for sec_idx, sec in enumerate(sections, start=1):
        sec_head = sec.select_one("h3.sectionname, .sectionname, h2, h3")
        sec_name = " ".join(sec_head.get_text(" ", strip=True).split()) if sec_head else f"Section {sec_idx}"

        for a in sec.find_all("a", href=True):
            href = urljoin(ITALEEM_BASE, a["href"])
            title = " ".join(a.get_text(" ", strip=True).split()) or "Item"
            if "/mod/forum/view.php" in href and href not in visited_forums:
                visited_forums.add(href)
                try:
                    fr = sess.get(href, timeout=15)
                    if not _is_login_redirect(fr) and fr.status_code == 200:
                        fs = BeautifulSoup(fr.text, "html.parser")
                        for disc_idx, dlink in enumerate(fs.select("a[href*='/mod/forum/discuss.php']")[:8], start=1):
                            d_url = urljoin(ITALEEM_BASE, dlink["href"])
                            d_title = " ".join(dlink.get_text(" ", strip=True).split()) or f"Announcement {disc_idx}"
                            announcements.append({"course": code, "title": d_title, "url": d_url})
                            dr = sess.get(d_url, timeout=15)
                            if not _is_login_redirect(dr) and dr.status_code == 200:
                                ds = BeautifulSoup(dr.text, "html.parser")
                                body_el = ds.select_one(".post-content-container, .posting, article")
                                body_txt = body_el.get_text("\n", strip=True) if body_el else ""
                                time_el = ds.select_one("time")
                                post_date = (time_el.get("datetime", "") or time_el.get_text(strip=True))[:10] if time_el else now_myt().strftime("%Y-%m-%d")
                                safe_date = sanitize_filename(post_date, max_len=12)
                                md_name = f"{disc_idx:02d}_{safe_date}_{sanitize_filename(d_title, max_len=60)}.md"
                                md_path = course_dir / "01_Announcements" / md_name
                                md_path.write_text(f"# {d_title}\n\n- Course: {code}\n- Date: {post_date}\n- Source: {d_url}\n\n{body_txt}\n", encoding="utf-8")
                except Exception:
                    pass

            elif "/mod/assign/view.php" in href and href not in visited_assigns:
                visited_assigns.add(href)
                try:
                    ar = sess.get(href, timeout=15)
                    if not _is_login_redirect(ar) and ar.status_code == 200:
                        asoup = BeautifulSoup(ar.text, "html.parser")
                        due_text = ""
                        status_text = ""
                        for row in asoup.select("tr"):
                            th = row.find("th")
                            td = row.find("td")
                            if not th or not td:
                                continue
                            label = th.get_text(" ", strip=True).lower()
                            val = " ".join(td.get_text(" ", strip=True).split())
                            if "due date" in label:
                                due_text = val
                            elif "submission status" in label:
                                status_text = val
                        assignments.append(
                            {
                                "course": code,
                                "name": title,
                                "due": due_text,
                                "status": status_text,
                                "url": href,
                            }
                        )
                        if download_files:
                            for pf in asoup.select("a[href*='pluginfile.php']"):
                                pf_url = urljoin(ITALEEM_BASE, pf["href"])
                                res = _download_resource(
                                    sess,
                                    pf_url,
                                    course_code=code,
                                    course_dir=course_dir,
                                    section_index=sec_idx,
                                    section_name=sec_name,
                                    link_title=pf.get_text(" ", strip=True) or title,
                                    from_assignment=True,
                                    existing_by_url=existing_by_url,
                                    conn=conn,
                                )
                                if res:
                                    if res.get("skipped"):
                                        skipped_files += 1
                                    else:
                                        new_files.append(res)
                except Exception:
                    pass

            elif download_files and "/mod/folder/view.php" in href and href not in visited_folders:
                visited_folders.add(href)
                try:
                    flr = sess.get(href, timeout=15)
                    if not _is_login_redirect(flr) and flr.status_code == 200:
                        fls = BeautifulSoup(flr.text, "html.parser")
                        for pf in fls.select("a[href*='pluginfile.php']"):
                            res = _download_resource(
                                sess,
                                urljoin(ITALEEM_BASE, pf["href"]),
                                course_code=code,
                                course_dir=course_dir,
                                section_index=sec_idx,
                                section_name=sec_name,
                                link_title=pf.get_text(" ", strip=True) or title,
                                from_assignment=False,
                                existing_by_url=existing_by_url,
                                conn=conn,
                            )
                            if res:
                                if res.get("skipped"):
                                    skipped_files += 1
                                else:
                                    new_files.append(res)
                except Exception:
                    pass

            elif download_files and ("/mod/resource/view.php" in href or "pluginfile.php" in href):
                res = _download_resource(
                    sess,
                    href,
                    course_code=code,
                    course_dir=course_dir,
                    section_index=sec_idx,
                    section_name=sec_name,
                    link_title=title,
                    from_assignment=False,
                    existing_by_url=existing_by_url,
                    conn=conn,
                )
                if res:
                    if res.get("skipped"):
                        skipped_files += 1
                    else:
                        new_files.append(res)

    # Crawl course grade report
    try:
        gr = sess.get(f"{ITALEEM_BASE}/grade/report/user/index.php?id={cid}", timeout=15)
        if not _is_login_redirect(gr) and gr.status_code == 200:
            gs = BeautifulSoup(gr.text, "html.parser")
            for tr in gs.select("table.user-grade tr"):
                name_el = tr.select_one("th.column-itemname, td.column-itemname")
                grade_el = tr.select_one("td.column-grade")
                pct_el = tr.select_one("td.column-percentage")
                if not name_el or not grade_el:
                    continue
                gval = grade_el.get_text(" ", strip=True)
                if not gval or gval == "-":
                    continue
                grades.append(
                    {
                        "course": code,
                        "item": " ".join(name_el.get_text(" ", strip=True).split()),
                        "grade": gval,
                        "percentage": pct_el.get_text(" ", strip=True) if pct_el else "",
                    }
                )
    except Exception:
        pass

    # Write ordered 00_Course_Overview.md inside each course folder
    lines = [
        f"# {code} — {course['fullname']}",
        "",
        f"- **Updated:** {now_myt().strftime('%Y-%m-%d %H:%M MYT')}",
        f"- **URL:** {course['url']}",
        f"- **Folder:** `{course_dir}`",
        "",
        "## Assignments & Projects",
    ]
    if assignments:
        for a in assignments:
            lines.append(f"- **{a['name']}** — Due: {a['due'] or 'N/A'} | Status: {a['status'] or 'N/A'}")
    else:
        lines.append("- None detected.")

    lines.extend(["", "## Grades / Carry Marks"])
    if grades:
        for g in grades:
            pct = f" ({g['percentage']})" if g.get("percentage") else ""
            lines.append(f"- {g['item']}: **{g['grade']}**{pct}")
    else:
        lines.append("- No graded items visible yet.")

    lines.extend(["", "## Recent Announcements"])
    if announcements:
        for an in announcements[:10]:
            lines.append(f"- {an['title']} ({an['url']})")
    else:
        lines.append("- None detected.")

    lines.extend(["", "## Downloaded Files"])
    for sub in ("02_Lectures_and_Slides", "03_Assignments_and_Projects", "04_Other_Resources"):
        files = sorted(p.name for p in (course_dir / sub).glob("*") if p.is_file() and not p.name.endswith(".part"))
        lines.append(f"### {sub}")
        if files:
            for fn in files:
                lines.append(f"- `{fn}`")
        else:
            lines.append("- *(empty)*")

    (course_dir / "00_Course_Overview.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    return {
        "course": course,
        "course_dir": str(course_dir),
        "announcements": announcements,
        "assignments": assignments,
        "grades": grades,
        "new_files": new_files,
        "skipped_files": skipped_files,
    }


def _crawl_with_session(sess: requests.Session, download_files: bool = True) -> dict[str, Any]:
    courses = _discover_courses(sess)
    conn = open_messages_db()
    existing_by_url: dict[str, dict[str, Any]] = {}
    try:
        rows = conn.execute("SELECT source_url, file_path, filename, category FROM course_files").fetchall()
        for r in rows:
            existing_by_url[r["source_url"]] = {
                "file_path": r["file_path"],
                "filename": r["filename"],
                "category": r["category"],
            }

        all_announcements: list[dict[str, str]] = []
        all_assignments: list[dict[str, str]] = []
        all_grades: list[dict[str, str]] = []
        all_new_files: list[dict[str, Any]] = []
        total_skipped = 0

        for course in courses:
            c_res = _crawl_course(
                sess,
                course,
                download_files=download_files,
                existing_by_url=existing_by_url,
                conn=conn,
            )
            all_announcements.extend(c_res["announcements"])
            all_assignments.extend(c_res["assignments"])
            all_grades.extend(c_res["grades"])
            all_new_files.extend(c_res["new_files"])
            total_skipped += c_res["skipped_files"]

        conn.commit()
    finally:
        conn.close()

    cache_payload = {
        "captured_at": now_myt().isoformat(),
        "courses": courses,
        "announcements": all_announcements,
        "assignments": all_assignments,
        "grades": all_grades,
        "courses_dir": str(COURSES_DIR),
    }
    _save_italeem_browser_cache(cache_payload)

    # Merge discovered course codes into sources.json
    if courses:
        try:
            src = load_sources()
            existing_codes = {str(c).strip().upper() for c in src.get("courses", []) if str(c).strip()}
            merged = sorted(existing_codes | {c["code"] for c in courses if c.get("code")})
            if merged != sorted(existing_codes):
                src["courses"] = merged
                save_sources(src)
        except Exception:
            pass

    st = load_sync_state()
    st.setdefault("last_sync", {})["italeem_browser"] = now_myt().isoformat()
    save_sync_state(st)

    return {
        "ok": True,
        "configured": True,
        "session_expired": False,
        "course_count": len(courses),
        "announcement_count": len(all_announcements),
        "assignment_count": len(all_assignments),
        "grade_count": len(all_grades),
        "new_file_count": len(all_new_files),
        "skipped_file_count": total_skipped,
        "new_files": all_new_files,
        "courses_dir": str(COURSES_DIR),
        "cache": cache_payload,
    }


def save_italeem_cookies(cookies: list[dict[str, Any]]) -> None:
    """Persist captured IIUM cookies locally in secrets/italeem_cookies.json so sessions survive browser close."""
    if cookies:
        save_secret_json("italeem_cookies.json", {"saved_at": now_myt().isoformat(), "cookies": cookies})


def load_saved_italeem_cookies() -> list[dict[str, Any]]:
    data = load_secret_json("italeem_cookies.json")
    cookies = data.get("cookies")
    return cookies if isinstance(cookies, list) else []


def sync_italeem_browser(download_files: bool = True, cookies: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    """Run silent headless Chrome CDP cookie extraction and crawl all i-Ta'LeEm courses & PDFs."""
    existing_cache = get_italeem_browser_cache()
    saved_cookies = load_saved_italeem_cookies()
    if cookies is None and not saved_cookies and not is_browser_configured():
        return {
            "ok": False,
            "configured": False,
            "session_expired": False,
            "reason": "i-Ta'LeEm Chrome profile not set up yet. Run setup_italeem_browser.py once.",
            "cache": existing_cache,
        }

    proc: subprocess.Popen | None = None
    try:
        active_cookies = cookies if cookies is not None else saved_cookies
        if cookies is not None:
            save_italeem_cookies(cookies)
        if not active_cookies and is_browser_configured():
            port = pick_free_port()
            proc = launch_dedicated_chrome(port, headless=True, start_url="about:blank")
            active_cookies = capture_italeem_cookies_from_port(port)
            if active_cookies:
                save_italeem_cookies(active_cookies)
            if proc is not None:
                proc.terminate()
                try:
                    proc.wait(timeout=5)
                except Exception:
                    proc.kill()
                proc = None

        sess = _build_session_from_cookies(active_cookies)
        try:
            return _crawl_with_session(sess, download_files=download_files)
        finally:
            sess.close()
    except PermissionError:
        return {
            "ok": False,
            "configured": True,
            "session_expired": True,
            "reason": "i-Ta'LeEm browser session expired. Run setup_italeem_browser.py once to sign in again.",
            "cache": existing_cache,
        }
    except Exception as exc:
        return {
            "ok": False,
            "configured": is_browser_configured(),
            "session_expired": False,
            "reason": f"i-Ta'LeEm browser sync failed: {exc}",
            "cache": existing_cache,
        }
    finally:
        if proc is not None:
            try:
                proc.terminate()
                proc.wait(timeout=5)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
