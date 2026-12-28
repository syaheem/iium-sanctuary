"""i-Ta'LeEm (Moodle) background connector: .ics calendar export + optional read-only REST API."""

from __future__ import annotations

import datetime as dt
import hashlib
import json
from typing import Any
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from storage import MYT, load_secret_json, load_sources, load_sync_state, now_myt, save_sync_state

DEFAULT_MOODLE_BASE = "https://italeemc.iium.edu.my"


def _unfold_ics_lines(raw: str) -> list[str]:
    lines: list[str] = []
    for line in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if (line.startswith(" ") or line.startswith("\t")) and lines:
            lines[-1] += line[1:]
        else:
            lines.append(line)
    return lines


def parse_ics_dt(value: str) -> dt.datetime | None:
    """Parse an ICS datetime string and normalize to Asia/Kuala_Lumpur (+08:00)."""
    v = value.strip()
    for fmt in ("%Y%m%dT%H%M%SZ", "%Y%m%dT%H%M%S", "%Y%m%d"):
        try:
            parsed = dt.datetime.strptime(v, fmt)
            if fmt == "%Y%m%dT%H%M%SZ":
                return parsed.replace(tzinfo=dt.timezone.utc).astimezone(MYT)
            return parsed.replace(tzinfo=MYT)
        except ValueError:
            continue
    return None


def parse_ics_events(raw: str) -> list[dict[str, Any]]:
    events: list[dict[str, Any]] = []
    current: dict[str, str] | None = None
    for line in _unfold_ics_lines(raw):
        if line == "BEGIN:VEVENT":
            current = {}
            continue
        if line == "END:VEVENT" and current is not None:
            start = parse_ics_dt(current.get("DTSTART", ""))
            end = parse_ics_dt(current.get("DTEND", ""))
            summary = current.get("SUMMARY", "").replace("\\,", ",").replace("\\n", " ").replace("\\;", ";")
            description = current.get("DESCRIPTION", "").replace("\\,", ",").replace("\\n", "\n").replace("\\;", ";")
            uid = current.get("UID", "").strip()
            if not uid:
                uid = hashlib.sha256(f"{summary}|{current.get('DTSTART', '')}".encode("utf-8")).hexdigest()[:16]
            events.append(
                {
                    "uid": uid,
                    "summary": summary,
                    "description": description[:1000],
                    "categories": current.get("CATEGORIES", "").replace("\\,", ","),
                    "start": start.isoformat() if start else current.get("DTSTART", ""),
                    "end": end.isoformat() if end else current.get("DTEND", ""),
                    "_start_dt": start,
                }
            )
            current = None
            continue
        if current is None or ":" not in line:
            continue
        key_part, val = line.split(":", 1)
        key = key_part.split(";", 1)[0].upper()
        current[key] = val
    return events


def get_italeem_ics_url() -> str:
    secret = load_secret_json("italeem.json")
    url = str(secret.get("ics_url", "")).strip()
    if url:
        return url
    # Legacy fallback (read-only) if a user previously wrote it in sources.json
    src = load_sources()
    return str(src.get("italeem_ics_url", "")).strip()


def fetch_italeem_ics(
    ics_url: str | None = None,
    days_ahead: int = 21,
    include_recent_days: int = 7,
    state: dict[str, Any] | None = None,
) -> dict[str, Any]:
    url = (ics_url or get_italeem_ics_url()).strip()
    if not url:
        return {
            "ok": False,
            "configured": False,
            "error": "No i-Ta'LeEm .ics URL configured. Run setup_italeem.py once to save it in secrets/italeem.json.",
            "events": [],
            "new_events": [],
        }
    if not (url.startswith("https://") or url.startswith("http://")):
        return {"ok": False, "configured": True, "error": "Invalid .ics URL scheme.", "events": [], "new_events": []}

    try:
        req = Request(url, headers={"User-Agent": "iium-tracker/2.0"})
        with urlopen(req, timeout=20) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    except Exception as exc:
        return {"ok": False, "configured": True, "error": f"ICS fetch failed: {exc}", "events": [], "new_events": []}

    now = now_myt()
    window_start = now - dt.timedelta(days=max(0, include_recent_days))
    window_end = now + dt.timedelta(days=max(1, days_ahead))

    st = state if state is not None else load_sync_state()
    seen_uids = set(st.get("seen_event_uids", []))
    all_events: list[dict[str, Any]] = []
    new_events: list[dict[str, Any]] = []

    for ev in parse_ics_events(raw):
        sdt = ev.pop("_start_dt", None)
        if sdt is None:
            continue
        if window_start <= sdt <= window_end:
            delta_days = (sdt.date() - now.date()).days
            ev["days_from_today"] = delta_days
            ev["status"] = "overdue_or_past" if sdt < now else ("due_today" if delta_days == 0 else "upcoming")
            is_new = ev["uid"] not in seen_uids
            ev["is_new"] = is_new
            all_events.append(ev)
            if is_new:
                new_events.append(ev)
                seen_uids.add(ev["uid"])

    all_events.sort(key=lambda e: e.get("start", ""))
    st["seen_event_uids"] = sorted(seen_uids)[-2000:]
    st.setdefault("last_sync", {})["italeem_ics"] = now.isoformat()
    if state is None:
        save_sync_state(st)

    return {
        "ok": True,
        "configured": True,
        "checked_at": now.isoformat(),
        "event_count": len(all_events),
        "new_count": len(new_events),
        "events": all_events,
        "new_events": new_events,
    }


def _moodle_call(base_url: str, token: str, wsfunction: str, extra: dict[str, Any] | None = None) -> Any:
    params: dict[str, Any] = {
        "wstoken": token,
        "wsfunction": wsfunction,
        "moodlewsrestformat": "json",
    }
    if extra:
        params.update(extra)
    url = f"{base_url.rstrip('/')}/webservice/rest/server.php?{urlencode(params, doseq=True)}"
    req = Request(url, headers={"User-Agent": "iium-tracker/2.0"})
    with urlopen(req, timeout=20) as resp:
        payload = json.loads(resp.read().decode("utf-8", errors="replace"))
    if isinstance(payload, dict) and payload.get("exception"):
        raise RuntimeError(payload.get("message") or payload.get("errorcode") or "Moodle REST error")
    return payload


def fetch_italeem_moodle_rest() -> dict[str, Any]:
    """Optional read-only Moodle Web Service REST sync if student token is stored locally."""
    secret = load_secret_json("italeem.json")
    token = str(secret.get("moodle_token", "")).strip()
    base_url = str(secret.get("moodle_base_url", DEFAULT_MOODLE_BASE)).strip() or DEFAULT_MOODLE_BASE
    if not token:
        return {"ok": False, "configured": False, "courses": [], "assignments": [], "grades": []}

    result: dict[str, Any] = {
        "ok": False,
        "configured": True,
        "base_url": base_url,
        "courses": [],
        "assignments": [],
        "grades": [],
        "errors": [],
    }
    try:
        site_info = _moodle_call(base_url, token, "core_webservice_get_site_info")
        userid = site_info.get("userid")
        if not userid:
            raise RuntimeError("Missing userid from core_webservice_get_site_info")
        result["ok"] = True
    except Exception as exc:
        result["errors"].append(f"site_info: {exc}")
        return result

    course_ids: list[int] = []
    try:
        courses = _moodle_call(base_url, token, "core_enrol_get_users_courses", {"userid": userid})
        if isinstance(courses, list):
            for c in courses:
                cid = c.get("id")
                if isinstance(cid, int):
                    course_ids.append(cid)
                result["courses"].append(
                    {
                        "id": cid,
                        "shortname": c.get("shortname", ""),
                        "fullname": c.get("fullname", ""),
                    }
                )
    except Exception as exc:
        result["errors"].append(f"courses: {exc}")

    if course_ids:
        try:
            params = {f"courseids[{i}]": cid for i, cid in enumerate(course_ids)}
            assigns = _moodle_call(base_url, token, "mod_assign_get_assignments", params)
            for course_block in (assigns or {}).get("courses", []):
                cname = course_block.get("shortname") or course_block.get("fullname") or ""
                for a in course_block.get("assignments", []):
                    due_ts = a.get("duedate") or 0
                    due_iso = dt.datetime.fromtimestamp(due_ts, tz=MYT).isoformat() if due_ts else ""
                    result["assignments"].append(
                        {
                            "course": cname,
                            "name": a.get("name", ""),
                            "due": due_iso,
                            "id": a.get("id"),
                        }
                    )
        except Exception as exc:
            result["errors"].append(f"assignments: {exc}")

        for cid in course_ids:
            try:
                g = _moodle_call(
                    base_url,
                    token,
                    "gradereport_user_get_grade_items",
                    {"courseid": cid, "userid": userid},
                )
                for ug in (g or {}).get("usergrades", []):
                    for item in ug.get("gradeitems", []):
                        grade_fmt = item.get("gradeformatted")
                        if grade_fmt and str(grade_fmt).strip() != "-":
                            result["grades"].append(
                                {
                                    "course_id": cid,
                                    "item": item.get("itemname") or "Course Total",
                                    "grade": grade_fmt,
                                    "range": item.get("rangeformatted", ""),
                                    "percentage": item.get("percentageformatted", ""),
                                }
                            )
            except Exception as exc:
                result["errors"].append(f"grades({cid}): {exc}")

    return result
