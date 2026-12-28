"""One-time interactive Chrome CDP sign-in wizard for i-Ta'LeEm + structured PDF downloader."""

from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from connectors.italeem_browser import (
    ITALEEM_LOGIN_URL,
    capture_italeem_cookies_from_port,
    launch_dedicated_chrome,
    list_cdp_targets,
    pick_free_port,
    sync_italeem_browser,
)
from storage import CHROME_PROFILE_DIR, COURSES_DIR


def main() -> None:
    print("=== i-Ta'LeEm Dedicated Chrome CDP Setup ===")
    print(f"Using isolated profile: {CHROME_PROFILE_DIR}")
    print("Your main Chrome browser and open tabs will NOT be touched.")
    print("\n1. A dedicated Chrome window will open to IIUM CAS login.")
    print("2. Sign in with your matric number, password, and Google Authenticator.")
    print("3. As soon as your i-Ta'LeEm dashboard loads, this script automatically captures your")
    print("   session, closes Chrome, and downloads/organizes all course PDFs & materials.\n")

    port = pick_free_port()
    proc = launch_dedicated_chrome(port, headless=False, start_url=ITALEEM_LOGIN_URL)
    cookies = []
    try:
        print(f"Waiting for you to finish login (up to 5 minutes) on CDP port {port}...")
        deadline = time.time() + 300
        logged_in = False
        while time.time() < deadline:
            if proc.poll() is not None:
                print("Chrome window was closed before login completed.")
                return
            try:
                targets = list_cdp_targets(port)
                for t in targets:
                    url = str(t.get("url", "")).lower()
                    if "italeemc.iium.edu.my" in url and "/login/" not in url and "cas" not in url and "sso" not in url:
                        logged_in = True
                        break
                if logged_in:
                    break
            except Exception:
                pass
            time.sleep(2)

        if not logged_in:
            print("Timed out waiting for i-Ta'LeEm login. Please re-run setup_italeem_browser.py.")
            return

        print("Login detected! Capturing session cookies...")
        time.sleep(2)
        cookies = capture_italeem_cookies_from_port(port)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()

    print(f"Captured {len(cookies)} IIUM cookies. Running full course crawl & PDF download...")
    res = sync_italeem_browser(download_files=True, cookies=cookies)
    if res.get("ok"):
        print("\n=== Sync Complete ===")
        print(f"Courses crawled:       {res['course_count']}")
        print(f"Announcements saved:   {res['announcement_count']}")
        print(f"Assignments found:     {res['assignment_count']}")
        print(f"Grade items found:     {res['grade_count']}")
        print(f"New files downloaded:  {res['new_file_count']}")
        print(f"Existing skipped:      {res['skipped_file_count']}")
        print(f"Structured folder:     {COURSES_DIR}")
    else:
        print(f"\nSync status: {res.get('reason')}")


if __name__ == "__main__":
    main()
