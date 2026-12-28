"""Automated tests for IIUM Sanctuary (portability, demo mode, privacy-leak guard)."""

from __future__ import annotations

import importlib
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def test_demo_payload_complete() -> None:
    import demo_data

    payload = demo_data.build_demo_payload()
    assert payload["isDemo"] is True
    for key in ("overview", "exams", "cam", "grades", "assignments", "announcements", "courseFiles", "messages", "links", "notebooks", "sources"):
        assert key in payload, f"Missing key: {key}"
    assert len(payload["exams"]) >= 4
    assert len(payload["courseFiles"]) >= 5


def test_render_html_contains_observatory_shell() -> None:
    import app
    import demo_data

    html = app.render_html(demo_data.build_demo_payload())
    for marker in ("sidebarNav", "hero3dCanvas", "aurora-bg", "marquee-track", "demoBanner", "setupItaleemBtn", "imaluumSetupForm"):
        assert marker in html, f"Missing marker: {marker}"


def test_portable_storage_and_whitelist(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setenv("IIUM_SANCTUARY_DATA", str(tmp_path))
    import storage

    importlib.reload(storage)
    assert storage.DATA_DIR == tmp_path.resolve()
    storage.ensure_data_layout()
    assert storage.SOURCES_FILE.exists()
    assert storage.NOTES_FILE.exists()

    # Personal DMs and non-whitelisted groups MUST be blocked
    sources = {"whatsapp_academic_groups": ["CSCI 2304 Official"], "whatsapp_academic_jids": ["12345@g.us"]}
    assert storage.is_whitelisted_group("whatsapp", "99999@s.whatsapp.net", "Mom", sources) is False
    assert storage.is_whitelisted_group("whatsapp", "88888@g.us", "Family Chat", sources) is False
    assert storage.is_whitelisted_group("whatsapp", "12345@g.us", "CSCI 2304 Official", sources) is True

    # Notes read/write round-trip
    storage.append_note("Study Chapter 4 tonight")
    assert "Study Chapter 4 tonight" in storage.read_notes()


def test_zero_personal_data_leaks() -> None:
    """Guard against accidentally committing personal paths, matric numbers, or group names."""
    forbidden = [
        r"D:\OS\iium-tracker",
        "2510825",
        "39993011",
        "60196832580",
        "7ac1c757",
        "bc3744a1",
        "Group OSSSSSS",
        "KICT Batch 251",
        "GROUP UNGGUS",
        "ospf-hello-ai-monitor",
        "BICS2305",
        "SCSH1201",
    ]
    scan_exts = {".py", ".mjs", ".js", ".ps1", ".bat", ".sh", ".md", ".json", ".txt"}
    skip_dirs = {".git", ".venv", "node_modules", "__pycache__", "data", "tests"}

    hits: list[str] = []
    for path in ROOT.rglob("*"):
        if not path.is_file():
            continue
        if any(part in skip_dirs for part in path.parts):
            continue
        if path.suffix.lower() not in scan_exts:
            continue
        text = path.read_text(encoding="utf-8", errors="ignore")
        for needle in forbidden:
            if needle.lower() in text.lower():
                hits.append(f"{path.relative_to(ROOT)} contains '{needle}'")
    assert not hits, "Personal data leak(s) detected:\n" + "\n".join(hits)
