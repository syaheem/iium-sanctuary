"""One-time interactive setup storing IIUM CAS credentials in Windows Credential Manager (never plaintext)."""

from __future__ import annotations

import getpass
import sys
from pathlib import Path

import keyring

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from connectors.imaluum import KEYRING_MATRIC_KEY, KEYRING_SERVICE, sync_imaluum


def main() -> None:
    print("=== i-Ma'luum Windows Credential Manager Setup ===")
    print(f"Credentials are stored ONLY inside Windows Credential Manager under '{KEYRING_SERVICE}'.")
    matric = input("IIUM Matric Number (e.g., 2410000): ").strip()
    if not matric:
        print("Aborted: matric number cannot be empty.")
        return
    password = getpass.getpass("IIUM CAS Password (hidden): ")
    if not password:
        print("Aborted: password cannot be empty.")
        return

    keyring.set_password(KEYRING_SERVICE, KEYRING_MATRIC_KEY, matric)
    keyring.set_password(KEYRING_SERVICE, matric, password)
    print("Saved to Windows Credential Manager.")

    print("\nTesting headless i-Ma'luum login...")
    res = sync_imaluum()
    if res.get("ok"):
        c = res["cache"]
        print(
            f"OK: Cached {len(c.get('courses', []))} courses, {len(c.get('timetable', []))} timetable rows, "
            f"{len(c.get('exams', []))} exam rows, {len(c.get('scores', []))} score rows."
        )
    else:
        print(f"Note: {res.get('reason')}")
        print("If IIUM CAS requires MFA on login, we will automatically fall back to your cached snapshot.")


if __name__ == "__main__":
    main()
