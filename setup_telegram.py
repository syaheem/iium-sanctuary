"""One-time interactive read-only Telegram setup & academic group whitelist picker."""

from __future__ import annotations

import asyncio
import getpass
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from connectors.telegram_reader import SESSION_PATH
from storage import load_secret_json, load_sources, save_secret_json, save_sources

API_HASH_RE = re.compile(r"^[0-9a-fA-F]{32}$")


def validate_api_hash(value: str) -> str | None:
    """Return normalized 32-char hex api_hash, or None if invalid."""
    cleaned = str(value or "").strip().strip('"').strip("'")
    if API_HASH_RE.match(cleaned):
        return cleaned.lower()
    return None


def mask_hash(value: str) -> str:
    if len(value) <= 8:
        return f"length={len(value)}"
    return f"{value[:4]}...{value[-4:]} (length={len(value)})"


async def _run_setup() -> None:
    from telethon import TelegramClient
    from telethon.errors import ApiIdInvalidError, PhoneNumberInvalidError

    print("=== Telegram Read-Only One-Time Setup ===")
    print("1. Open https://my.telegram.org/apps and copy your numeric api_id and 32-char hex api_hash.")
    secret = load_secret_json("telegram.json")

    raw_id = input(f"api_id [{secret.get('api_id', '')}]: ").strip().strip('"').strip("'")
    if raw_id:
        if not raw_id.isdigit():
            print("Invalid api_id: must be digits only (no spaces or letters).")
            return
        api_id = int(raw_id)
    else:
        api_id = int(secret.get("api_id", 0) or 0)

    raw_hash = input("api_hash (leave blank to keep existing): ").strip()
    if raw_hash:
        api_hash = validate_api_hash(raw_hash)
        if not api_hash:
            print(
                f"Invalid api_hash ({mask_hash(raw_hash.strip().strip('\"').strip(chr(39)))}). "
                "Expected exactly 32 hexadecimal characters (0-9, a-f) from https://my.telegram.org/apps."
            )
            return
        print(f"Accepted api_hash: {mask_hash(api_hash)}")
    else:
        api_hash = validate_api_hash(str(secret.get("api_hash", "")))
        if not api_hash:
            print(
                "No valid saved api_hash found. Please paste the full 32-character hex api_hash "
                "from https://my.telegram.org/apps (right-click once or Ctrl+V once in PowerShell)."
            )
            return
        print(f"Using saved api_hash: {mask_hash(api_hash)}")

    if not api_id:
        print("Aborted: api_id is required.")
        return

    save_secret_json("telegram.json", {"api_id": api_id, "api_hash": api_hash})

    client = TelegramClient(str(SESSION_PATH), api_id, api_hash)
    try:
        await client.start()
    except ApiIdInvalidError:
        print(
            "\nTelegram rejected this api_id/api_hash pair (ApiIdInvalidError).\n"
            "Double-check both values on https://my.telegram.org/apps:\n"
            "  - api_id must be the exact numeric 'App api_id'\n"
            "  - api_hash must be the exact 32-char 'App api_hash' (avoid double-pasting)\n"
            "Then re-run setup_telegram.py."
        )
        return
    except PhoneNumberInvalidError:
        print(
            "\nInvalid phone number format. Use international format with country code and no spaces, "
            "e.g. +60123456789."
        )
        return

    groups: list[tuple[str, str]] = []
    async for dialog in client.iter_dialogs():
        if dialog.is_group or dialog.is_channel:
            groups.append((str(dialog.id), str(dialog.name or "Unnamed")))

    await client.disconnect()

    if not groups:
        print("No groups or channels found on this Telegram account.")
        return

    print("\nYour Telegram Groups & Channels:")
    for idx, (gid, gname) in enumerate(groups, start=1):
        print(f"  {idx:2d}. {gname}  (id={gid})")

    pick = input("\nEnter comma-separated numbers of ACADEMIC groups to whitelist (e.g. 1,4,7): ").strip()
    if not pick:
        print("No groups selected; existing whitelist unchanged.")
        return

    selected_ids: list[str] = []
    selected_names: list[str] = []
    for part in pick.split(","):
        part = part.strip()
        if not part.isdigit():
            continue
        i = int(part) - 1
        if 0 <= i < len(groups):
            selected_ids.append(groups[i][0])
            selected_names.append(groups[i][1])

    src = load_sources()
    src["telegram_academic_ids"] = selected_ids
    src["telegram_academic_groups"] = selected_names
    save_sources(src)
    print(f"\nWhitelisted {len(selected_ids)} Telegram academic group(s): {selected_names}")
    print(f"Session stored locally at {SESSION_PATH}.session (read-only connector).")


def main() -> None:
    asyncio.run(_run_setup())


if __name__ == "__main__":
    main()
