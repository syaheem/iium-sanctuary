"""Strictly read-only Telethon connector for whitelisted academic Telegram groups/channels."""

from __future__ import annotations

import asyncio
import datetime as dt
import time
from typing import Any

from pathlib import Path
from storage import (
    ALLOWED_DOC_EXTENSIONS,
    MYT,
    SECRETS_DIR,
    WA_FILES_INBOX_DIR,
    fence_untrusted,
    insert_message_if_allowed,
    is_redundant_course_file,
    is_whitelisted_group,
    load_secret_json,
    load_sources,
    load_sync_state,
    now_myt,
    open_messages_db,
    save_sync_state,
    store_chat_attachment,
)

MAX_CHAT_FILE_BYTES = 50 * 1024 * 1024  # 50 MB safety cap

SESSION_PATH = SECRETS_DIR / "telegram_readonly"


def is_telegram_configured() -> bool:
    secret = load_secret_json("telegram.json")
    has_api = bool(secret.get("api_id") and secret.get("api_hash"))
    has_session = (SECRETS_DIR / "telegram_readonly.session").exists()
    return has_api and has_session


async def _sync_async(deep: bool = False, deep_days: int = 14) -> dict[str, Any]:
    secret = load_secret_json("telegram.json")
    api_id = secret.get("api_id")
    api_hash = secret.get("api_hash")
    session_file = SECRETS_DIR / "telegram_readonly.session"
    if not api_id or not api_hash or not session_file.exists():
        return {
            "ok": False,
            "configured": False,
            "error": "Telegram not configured yet. Run setup_telegram.py once.",
            "inserted": 0,
            "new_messages": [],
        }

    src = load_sources()
    if not src.get("telegram_academic_ids") and not src.get("telegram_academic_groups"):
        return {
            "ok": True,
            "configured": True,
            "inserted": 0,
            "new_messages": [],
            "note": "No Telegram academic groups whitelisted yet.",
        }

    from telethon import TelegramClient

    st = load_sync_state()
    cursors: dict[str, int] = {k: int(v) for k, v in st.get("telegram_cursors", {}).items()}
    cutoff = now_myt() - dt.timedelta(days=max(1, deep_days))

    inserted = 0
    groups_checked = 0
    new_messages: list[dict[str, str]] = []

    client = TelegramClient(str(SESSION_PATH), int(api_id), str(api_hash))
    conn = open_messages_db()
    try:
        await client.connect()
        if not await client.is_user_authorized():
            return {
                "ok": False,
                "configured": True,
                "error": "Telegram session expired or unauthorized. Re-run setup_telegram.py.",
                "inserted": 0,
                "new_messages": [],
            }

        async for dialog in client.iter_dialogs():
            if not (dialog.is_group or dialog.is_channel):
                continue
            chat_id = str(dialog.id)
            chat_name = str(dialog.name or "").strip()
            if not is_whitelisted_group("telegram", chat_id, chat_name, src):
                continue

            groups_checked += 1
            min_id = 0 if deep else cursors.get(chat_id, 0)
            max_seen = cursors.get(chat_id, 0)

            kwargs: dict[str, Any] = {"limit": 150 if deep else 80}
            if min_id > 0:
                kwargs["min_id"] = min_id

            async for msg in client.iter_messages(dialog.entity, **kwargs):
                if not msg or not getattr(msg, "message", None):
                    continue
                msg_dt = msg.date.astimezone(MYT) if msg.date else now_myt()
                if deep and msg_dt < cutoff:
                    break
                if msg.id > max_seen:
                    max_seen = msg.id
                sender_name = ""
                try:
                    sender = await msg.get_sender()
                    if sender is not None:
                        sender_name = (
                            getattr(sender, "first_name", None)
                            or getattr(sender, "title", None)
                            or getattr(sender, "username", "")
                            or ""
                        )
                except Exception:
                    sender_name = ""

                msg_text = str(msg.message or "")
                # Download academic attachments only if NOT already present from i-Ta'LeEm / archive
                if getattr(msg, "file", None) is not None and getattr(msg.file, "name", None):
                    orig_name = str(msg.file.name).strip()
                    ext = Path(orig_name).suffix.lower()
                    fsize = int(getattr(msg.file, "size", 0) or 0)
                    if ext in ALLOWED_DOC_EXTENSIONS and (fsize == 0 or fsize <= MAX_CHAT_FILE_BYTES):
                        if not is_redundant_course_file(orig_name, fsize):
                            try:
                                staging_dir = WA_FILES_INBOX_DIR / "tg_staging"
                                staging_dir.mkdir(parents=True, exist_ok=True)
                                dl_path = await client.download_media(msg, file=str(staging_dir / orig_name))
                                if dl_path:
                                    res_att = store_chat_attachment(
                                        Path(dl_path),
                                        source="telegram",
                                        chat_name=chat_name,
                                        original_filename=orig_name,
                                        caption=msg_text,
                                    )
                                    if res_att.get("ok") and not res_att.get("redundant"):
                                        msg_text = (msg_text + f"\n[Saved file: {res_att['file_path']}]").strip()
                            except Exception:
                                pass

                ok = insert_message_if_allowed(
                    conn,
                    source="telegram",
                    chat_id=chat_id,
                    chat_name=chat_name,
                    msg_id=str(msg.id),
                    sender=sender_name,
                    ts=msg_dt.isoformat(),
                    text=msg_text,
                    sources=src,
                )
                if ok:
                    inserted += 1
                    new_messages.append(
                        {
                            "source": "telegram",
                            "chat_name": chat_name,
                            "sender": sender_name,
                            "ts": msg_dt.isoformat(),
                            "fenced": fence_untrusted(msg_text, "telegram", chat_name, sender_name, msg_dt.isoformat()),
                        }
                    )

            cursors[chat_id] = max_seen
            # Gentle rate-limit pacing to stay passive and avoid anti-spam flags
            time.sleep(0.35)

        conn.commit()
    finally:
        conn.close()
        await client.disconnect()

    st["telegram_cursors"] = cursors
    st.setdefault("last_sync", {})["telegram"] = now_myt().isoformat()
    save_sync_state(st)

    return {
        "ok": True,
        "configured": True,
        "groups_checked": groups_checked,
        "inserted": inserted,
        "new_messages": new_messages,
    }


def sync_telegram_messages(deep: bool = False, deep_days: int = 14) -> dict[str, Any]:
    """Synchronous entry point for reading whitelisted Telegram academic groups."""
    try:
        return asyncio.run(_sync_async(deep=deep, deep_days=deep_days))
    except Exception as exc:
        return {
            "ok": False,
            "configured": is_telegram_configured(),
            "error": f"Telegram sync failed: {exc}",
            "inserted": 0,
            "new_messages": [],
        }
