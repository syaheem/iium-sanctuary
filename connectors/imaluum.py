"""i-Ma'luum connector using Windows Credential Manager (keyring) with graceful cache fallback."""

from __future__ import annotations

import datetime as dt
import json
import re
from typing import Any
from urllib.parse import urljoin

import keyring
import requests
from bs4 import BeautifulSoup

from storage import (
    IMALUUM_CACHE_FILE,
    MYT,
    ensure_data_layout,
    load_sources,
    load_sync_state,
    now_myt,
    save_sources,
    save_sync_state,
)

KEYRING_SERVICE = "iium-tracker-cas"
KEYRING_MATRIC_KEY = "matric_no"
CAS_LOGIN_URL = "https://cas.iium.edu.my:8448/cas/login?service=https%3A%2F%2Fimaluum.iium.edu.my%2Fhome"
IMALUUM_BASE = "https://imaluum.iium.edu.my"

COURSE_CODE_RE = re.compile(r"\b([A-Z]{4}\s?\d{4})\b")


def get_stored_matric() -> str | None:
    try:
        matric = keyring.get_password(KEYRING_SERVICE, KEYRING_MATRIC_KEY)
        return matric.strip() if matric else None
    except Exception:
        return None


def has_credentials() -> bool:
    matric = get_stored_matric()
    if not matric:
        return False
    try:
        pw = keyring.get_password(KEYRING_SERVICE, matric)
        return bool(pw)
    except Exception:
        return False


def get_portal_cache() -> dict[str, Any]:
    ensure_data_layout()
    if not IMALUUM_CACHE_FILE.exists():
        return {
            "exists": False,
            "captured_at": None,
            "age_days": None,
            "courses": [],
            "confirmation_slip": [],
            "timetable": [],
            "cam": [],
            "exams": [],
            "scores": [],
            "raw_notes": "",
        }
    data = json.loads(IMALUUM_CACHE_FILE.read_text(encoding="utf-8"))
    for list_key in ("courses", "confirmation_slip", "timetable", "cam", "exams", "scores"):
        data.setdefault(list_key, [])
    captured_at = data.get("captured_at")
    age_days: float | None = None
    if captured_at:
        try:
            cdt = dt.datetime.fromisoformat(captured_at)
            if cdt.tzinfo is None:
                cdt = cdt.replace(tzinfo=MYT)
            age_days = round((now_myt() - cdt).total_seconds() / 86400.0, 1)
        except ValueError:
            age_days = None
    data["exists"] = True
    data["age_days"] = age_days
    return data


def save_portal_cache(
    *,
    courses: list[Any] | None = None,
    confirmation_slip: list[Any] | None = None,
    timetable: list[Any] | None = None,
    cam: list[Any] | None = None,
    exams: list[Any] | None = None,
    scores: list[Any] | None = None,
    raw_notes: str | None = None,
    source: str = "manual_snapshot",
) -> dict[str, Any]:
    existing = get_portal_cache()
    payload = {
        "captured_at": now_myt().isoformat(),
        "source": source,
        "courses": courses if courses is not None else existing.get("courses", []),
        "confirmation_slip": (
            confirmation_slip if confirmation_slip is not None else existing.get("confirmation_slip", [])
        ),
        "timetable": timetable if timetable is not None else existing.get("timetable", []),
        "cam": cam if cam is not None else existing.get("cam", []),
        "exams": exams if exams is not None else existing.get("exams", []),
        "scores": scores if scores is not None else existing.get("scores", []),
        "raw_notes": raw_notes if raw_notes is not None else existing.get("raw_notes", ""),
    }
    ensure_data_layout()
    IMALUUM_CACHE_FILE.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    payload["exists"] = True
    payload["age_days"] = 0.0
    return payload


def _extract_tables(html: str) -> list[list[list[str]]]:
    soup = BeautifulSoup(html, "html.parser")
    tables: list[list[list[str]]] = []
    for table in soup.find_all("table"):
        rows: list[list[str]] = []
        for tr in table.find_all("tr"):
            cells = [" ".join(td.get_text(" ", strip=True).split()) for td in tr.find_all(["th", "td"])]
            if any(cells):
                rows.append(cells)
        if rows:
            tables.append(rows)
    return tables


def _extract_course_codes(text: str) -> list[str]:
    return sorted({re.sub(r"\s+", "", m.group(1)).upper() for m in COURSE_CODE_RE.finditer(text or "")})


def sync_imaluum(timeout: int = 20) -> dict[str, Any]:
    """Attempt headless CAS login via Windows Credential Manager; gracefully fall back to cache on MFA/error."""
    cache = get_portal_cache()
    matric = get_stored_matric()
    if not matric:
        return {
            "ok": False,
            "configured": False,
            "fallback": "cache",
            "reason": "No i-Ma'luum credentials saved in Windows Credential Manager. Run setup_imaluum.py once.",
            "cache": cache,
        }
    password = keyring.get_password(KEYRING_SERVICE, matric)
    if not password:
        return {
            "ok": False,
            "configured": False,
            "fallback": "cache",
            "reason": "Matric number found in Credential Manager, but password entry is missing.",
            "cache": cache,
        }

    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) iium-tracker/2.0"})

    try:
        resp = session.get(CAS_LOGIN_URL, timeout=timeout)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        form = soup.find("form")
        if form is None:
            return {
                "ok": False,
                "configured": True,
                "fallback": "cache",
                "reason": "CAS login form not found (portal layout changed or unreachable).",
                "cache": cache,
            }

        action = urljoin(resp.url, form.get("action") or resp.url)
        data: dict[str, str] = {}
        for inp in form.find_all("input"):
            name = inp.get("name")
            if name:
                data[name] = inp.get("value", "")
        data["username"] = matric
        data["password"] = password

        post_resp = session.post(action, data=data, timeout=timeout, allow_redirects=True)
        post_resp.raise_for_status()
        final_url_lower = post_resp.url.lower()
        body_lower = post_resp.text.lower()

        # Only treat MFA/CAPTCHA markers as a failure when we are still on the CAS/SSO host!
        still_on_cas = any(host in final_url_lower for host in ("cas.iium.edu.my", "sso.iium.edu.my"))
        if still_on_cas:
            if any(
                marker in body_lower
                for marker in ("two-factor", "mfa", "one-time", "otp", "authenticator", "g-recaptcha")
            ):
                return {
                    "ok": False,
                    "configured": True,
                    "fallback": "cache",
                    "reason": "IIUM CAS prompted for MFA/CAPTCHA. Using cached snapshot instead.",
                    "cache": cache,
                }
            return {
                "ok": False,
                "configured": True,
                "fallback": "cache",
                "reason": "CAS login did not redirect to i-Ma'luum (check password or MFA requirement). Using cache.",
                "cache": cache,
            }

        home_text = BeautifulSoup(post_resp.text, "html.parser").get_text(" ", strip=True)
        discovered_courses: set[str] = set(_extract_course_codes(home_text))
        confirmation_rows: list[list[str]] = []
        timetable_rows: list[list[str]] = []
        cam_rows: list[list[str]] = []
        exam_rows: list[list[str]] = []
        score_rows: list[list[str]] = []

        # Live i-Ma'luum student endpoints (read-only GETs)
        endpoints = (
            ("confirmation_slip", "/MyAcademic/confirmation-sem"),
            ("timetable", "/MyAcademic/schedule"),
            ("cam", "/MyAcademic/cam"),
            ("exams", "/MyAcademic/final-exam"),
            ("exams", "/examslip"),
            ("scores", "/MyAcademic/result"),
        )
        for key, path in endpoints:
            try:
                page = session.get(urljoin(IMALUUM_BASE, path), timeout=timeout)
                if page.status_code != 200:
                    continue
                page_url_lower = page.url.lower()
                if "cas.iium.edu.my" in page_url_lower or "sso.iium.edu.my" in page_url_lower:
                    continue
                tables = _extract_tables(page.text)
                for tbl in tables:
                    for row in tbl:
                        discovered_courses.update(_extract_course_codes(" ".join(row)))
                        if key == "confirmation_slip":
                            confirmation_rows.append(row)
                        elif key == "timetable":
                            timetable_rows.append(row)
                        elif key == "cam":
                            cam_rows.append(row)
                        elif key == "exams":
                            exam_rows.append(row)
                        elif key == "scores":
                            score_rows.append(row)
            except Exception:
                continue

        merged_courses = sorted(discovered_courses) if discovered_courses else cache.get("courses", [])
        updated = save_portal_cache(
            courses=merged_courses,
            confirmation_slip=confirmation_rows if confirmation_rows else cache.get("confirmation_slip", []),
            timetable=timetable_rows if timetable_rows else cache.get("timetable", []),
            cam=cam_rows if cam_rows else cache.get("cam", []),
            exams=exam_rows if exam_rows else cache.get("exams", []),
            scores=score_rows if score_rows else cache.get("scores", []),
            source="imaluum_cas_keyring",
        )
        if merged_courses:
            try:
                src = load_sources()
                existing_courses = {str(c).strip().upper() for c in src.get("courses", []) if str(c).strip()}
                combined = sorted(existing_courses | {str(c).strip().upper() for c in merged_courses if str(c).strip()})
                if combined != sorted(existing_courses):
                    src["courses"] = combined
                    save_sources(src)
            except Exception:
                pass

        st = load_sync_state()
        st.setdefault("last_sync", {})["imaluum"] = now_myt().isoformat()
        save_sync_state(st)
        return {
            "ok": True,
            "configured": True,
            "fallback": None,
            "cache": updated,
        }
    except Exception as exc:
        return {
            "ok": False,
            "configured": True,
            "fallback": "cache",
            "reason": f"i-Ma'luum sync failed ({exc}); serving cached snapshot.",
            "cache": cache,
        }
    finally:
        session.close()
