"""Standalone sync runner for IIUM Sanctuary (no AI agent or API keys required).

Runs every configured connector safely and skips any optional module you haven't set up yet.
Usage:
    python sync_all.py
    python sync_all.py --json
"""

from __future__ import annotations

import argparse
import asyncio
import json
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from storage import (
    WA_INBOX_FILE,
    ensure_data_layout,
    ingest_whatsapp_jsonl,
    load_secret_json,
    load_sources,
    now_myt,
    open_messages_db,
)


def run_sync(*, download_files: bool = True) -> dict[str, Any]:
    """Run all configured connectors and return a status summary."""
    ensure_data_layout()
    summary: dict[str, Any] = {
        "ran_at": now_myt().isoformat(),
        "results": {},
    }

    # 1. i-Ma'luum (OS Keyring)
    try:
        from connectors.imaluum import has_credentials, sync_imaluum

        if has_credentials():
            res = sync_imaluum()
            summary["results"]["imaluum"] = {
                "ok": bool(res.get("ok")),
                "reason": res.get("reason", ""),
                "courses": len((res.get("cache") or {}).get("courses", [])),
                "exams": len((res.get("cache") or {}).get("exams", [])),
            }
        else:
            summary["results"]["imaluum"] = {"ok": False, "skipped": True, "reason": "Not configured yet"}
    except Exception as exc:
        summary["results"]["imaluum"] = {"ok": False, "error": str(exc)}

    # 2. i-Ta'LeEm Browser Cookies (Chrome CDP)
    try:
        from connectors.italeem_browser import sync_italeem_browser

        cookies_obj = load_secret_json("italeem_cookies.json")
        if isinstance(cookies_obj, dict) and cookies_obj.get("cookies"):
            res = sync_italeem_browser(download_files=download_files, cookies=cookies_obj["cookies"])
            summary["results"]["italeem_browser"] = {
                "ok": bool(res.get("ok")),
                "reason": res.get("reason", ""),
                "courses": res.get("course_count", 0),
                "new_files": res.get("new_file_count", 0),
                "announcements": res.get("announcement_count", 0),
            }
        elif isinstance(cookies_obj, list) and cookies_obj:
            res = sync_italeem_browser(download_files=download_files, cookies=cookies_obj)
            summary["results"]["italeem_browser"] = {
                "ok": bool(res.get("ok")),
                "reason": res.get("reason", ""),
                "courses": res.get("course_count", 0),
                "new_files": res.get("new_file_count", 0),
                "announcements": res.get("announcement_count", 0),
            }
        else:
            summary["results"]["italeem_browser"] = {"ok": False, "skipped": True, "reason": "Not configured yet"}
    except Exception as exc:
        summary["results"]["italeem_browser"] = {"ok": False, "error": str(exc)}

    # 3. i-Ta'LeEm .ics Calendar (Optional)
    try:
        from connectors.italeem import fetch_italeem_ics

        it_secret = load_secret_json("italeem.json")
        ics_url = it_secret.get("ics_url", "") if isinstance(it_secret, dict) else ""
        if ics_url:
            events = fetch_italeem_ics(ics_url)
            summary["results"]["italeem_ics"] = {"ok": True, "events": len(events)}
        else:
            summary["results"]["italeem_ics"] = {"ok": False, "skipped": True, "reason": "No .ics URL saved"}
    except Exception as exc:
        summary["results"]["italeem_ics"] = {"ok": False, "error": str(exc)}

    # 4. WhatsApp Local Inbox (Optional passive listener)
    try:
        if WA_INBOX_FILE.exists():
            res = ingest_whatsapp_jsonl()
            summary["results"]["whatsapp"] = {"ok": bool(res.get("ok", True)), "ingested": res.get("inserted", 0)}
        else:
            summary["results"]["whatsapp"] = {"ok": False, "skipped": True, "reason": "No WhatsApp inbox yet"}
    except Exception as exc:
        summary["results"]["whatsapp"] = {"ok": False, "error": str(exc)}

    # 5. Telegram Read-Only Reader (Optional)
    try:
        from connectors.telegram_reader import is_telegram_configured, sync_telegram_messages

        sources = load_sources()
        if is_telegram_configured() and (sources.get("telegram_academic_ids") or sources.get("telegram_academic_groups")):
            res = sync_telegram_messages()
            summary["results"]["telegram"] = {
                "ok": bool(res.get("ok", True)),
                "messages": res.get("new_messages", 0),
                "files": res.get("new_files", 0),
            }
        else:
            summary["results"]["telegram"] = {"ok": False, "skipped": True, "reason": "Not configured yet"}
    except Exception as exc:
        summary["results"]["telegram"] = {"ok": False, "error": str(exc)}

    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Sync all configured IIUM Sanctuary sources locally.")
    parser.add_argument("--no-files", action="store_true", help="Skip downloading new PDFs/attachments")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args()

    result = run_sync(download_files=not args.no_files)
    if args.json:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        print(f"=== IIUM Sanctuary Sync ({result['ran_at']}) ===")
        for name, info in result["results"].items():
            if info.get("skipped"):
                print(f"  - {name}: skipped ({info.get('reason')})")
            elif info.get("ok"):
                extra = ", ".join(f"{k}={v}" for k, v in info.items() if k not in ("ok", "reason"))
                print(f"  + {name}: OK ({extra})")
            else:
                print(f"  ! {name}: {info.get('error') or info.get('reason')}")


if __name__ == "__main__":
    main()
