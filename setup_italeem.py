"""One-time interactive setup for i-Ta'LeEm (.ics URL and optional Moodle Mobile token)."""

from __future__ import annotations

import getpass
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from connectors.italeem import DEFAULT_MOODLE_BASE, fetch_italeem_ics, fetch_italeem_moodle_rest
from storage import load_secret_json, save_secret_json


def main() -> None:
    print("=== i-Ta'LeEm One-Time Setup ===")
    print("Tip: In i-Ta'LeEm, go to Calendar -> Export calendar -> All events -> Recent and next 60 days -> Get calendar URL.")
    existing = load_secret_json("italeem.json")

    ics_url = input("\nPaste your i-Ta'LeEm .ics calendar URL (leave blank to keep existing): ").strip()
    if ics_url:
        existing["ics_url"] = ics_url

    print("\nOptional: If IIUM enables Moodle Mobile/Security Keys (user/managetoken.php),")
    print("paste your token for silent background grades & assignment sync (otherwise press Enter to skip).")
    token = getpass.getpass("Moodle REST token (hidden, optional): ").strip()
    if token:
        existing["moodle_token"] = token
        base = input(f"Moodle base URL [{existing.get('moodle_base_url', DEFAULT_MOODLE_BASE)}]: ").strip()
        existing["moodle_base_url"] = base or existing.get("moodle_base_url", DEFAULT_MOODLE_BASE)

    save_secret_json("italeem.json", existing)
    print("\nSaved locally to D:\\OS\\iium-tracker-data\\secrets\\italeem.json (never printed in chat).")

    print("\nTesting .ics calendar fetch...")
    ics_res = fetch_italeem_ics()
    if ics_res.get("ok"):
        print(f"OK: Found {ics_res['event_count']} events in window ({ics_res['new_count']} new).")
    else:
        print(f"ICS status: {ics_res.get('error')}")

    if existing.get("moodle_token"):
        print("\nTesting Moodle REST API...")
        rest_res = fetch_italeem_moodle_rest()
        if rest_res.get("ok"):
            print(
                f"OK: {len(rest_res['courses'])} courses, {len(rest_res['assignments'])} assignments, "
                f"{len(rest_res['grades'])} graded items."
            )
            if rest_res.get("errors"):
                print(f"Partial warnings: {rest_res['errors']}")
        else:
            print(f"REST status: {rest_res.get('errors')}")


if __name__ == "__main__":
    main()
