"""Realistic fictional demo dataset for IIUM Sanctuary (zero personal data)."""

from __future__ import annotations

import time

import datetime as dt
from typing import Any


def build_demo_payload() -> dict[str, Any]:
    """Return a fictional, polished IIUM student payload for instant preview."""
    now = dt.datetime.now().astimezone()
    d = lambda days: (now + dt.timedelta(days=days)).strftime("%d/%m/%Y")
    d_long = lambda days: (now + dt.timedelta(days=days)).strftime("%a, %d %b %Y, %I:%M %p")
    iso = lambda days_ago, hh=10, mm=0: (
        (now - dt.timedelta(days=days_ago)).replace(hour=hh, minute=mm, second=0, microsecond=0).isoformat()
    )

    return {
        "generatedAt": now.strftime("%Y-%m-%d %H:%M:%S %Z"),
        "dataDir": "Demo Mode (Sample Data)",
        "isDemo": True,
        "overview": {
            "semester": "2026/2027-1",
            "week": 13,
            "briefingMode": "demo",
            "initialDeepScanDone": True,
            "myNotes": (
                "Final Exam Scope Reminders (Demo):\n"
                "- INFO 2101: Chapters 1, 2, 4, 6 & SQL normalization\n"
                "- CSCI 2304: Process scheduling, memory paging & deadlock prevention\n"
                "- MATH 1302: Eigenvalues, graph theory & induction proofs\n\n"
                "Tip: Click 'Setup & Sync' in the left sidebar whenever you are ready to connect your own i-Ta'LeEm & i-Ma'luum!"
            ),
            "imaluumCapturedAt": iso(0, 8, 30),
            "italeemCapturedAt": iso(0, 8, 35),
            "lastSync": {
                "italeem_ics": iso(0, 8, 32),
                "italeem_browser": iso(0, 8, 35),
                "imaluum": iso(0, 8, 30),
                "telegram": iso(0, 8, 36),
            },
            "italeemCourses": ["INFO 2101", "CSCI 2304", "MATH 1302", "UNGS 1301", "LM 2020", "CCUB 1061"],
            "imaluumCourses": ["INFO 2101", "CSCI 2304", "MATH 1302", "UNGS 1301", "LM 2020", "CCUB 1061"],
            "timetableCount": 6,
            "scoresNote": "Current demo snapshot — connect your real i-Ma'luum account to view live grades.",
        },
        "exams": [
            {
                "code": "LM 2020",
                "name": "Bahasa Melayu Kerjaya (Sains & Teknologi)",
                "section": "4",
                "date": d(14),
                "time": "AM",
                "venue": "MAIN HALL (ICC)",
                "seat": "214",
                "type": "scheduled",
            },
            {
                "code": "MATH 1302",
                "name": "Discrete Structures & Linear Algebra",
                "section": "2",
                "date": d(17),
                "time": "PM",
                "venue": "EXAM HALL A",
                "seat": "42",
                "type": "scheduled",
            },
            {
                "code": "INFO 2101",
                "name": "Database Systems",
                "section": "1",
                "date": d(21),
                "time": "AM",
                "venue": "KICT HALL",
                "seat": "18",
                "type": "scheduled",
            },
            {
                "code": "CSCI 2304",
                "name": "Operating Systems",
                "section": "3",
                "date": d(24),
                "time": "PM",
                "venue": "KICT HALL",
                "seat": "109",
                "type": "scheduled",
            },
            {
                "code": "UNGS 1301",
                "name": "Basic Philosophy & Islamic Worldview",
                "section": "7",
                "date": "No final",
                "time": "—",
                "venue": "—",
                "seat": "—",
                "type": "none",
            },
            {
                "code": "CCUB 1061",
                "name": "Usrah 2",
                "section": "12",
                "date": "REFER CLASS TEACHER",
                "time": "—",
                "venue": "—",
                "seat": "—",
                "type": "other",
            },
        ],
        "cam": [
            {"code": "CSCI 2304", "section": "3", "item": "Operating Systems", "marking": "3.0 Cr", "actual": "44.5 / 60", "isTotal": True},
            {"code": "CSCI 2304", "section": "3", "item": "Midterm Exam", "marking": "/ 20", "actual": "16.0", "isTotal": False},
            {"code": "CSCI 2304", "section": "3", "item": "Lab Project", "marking": "/ 25", "actual": "19.5", "isTotal": False},
            {"code": "CSCI 2304", "section": "3", "item": "Quizzes (Best 3)", "marking": "/ 15", "actual": "9.0", "isTotal": False},
            {"code": "INFO 2101", "section": "1", "item": "Database Systems", "marking": "3.0 Cr", "actual": "49.0 / 60", "isTotal": True},
            {"code": "INFO 2101", "section": "1", "item": "ERD & SQL Assignment", "marking": "/ 20", "actual": "18.0", "isTotal": False},
            {"code": "INFO 2101", "section": "1", "item": "Group Project", "marking": "/ 25", "actual": "20.5", "isTotal": False},
            {"code": "INFO 2101", "section": "1", "item": "Quiz 1 & 2", "marking": "/ 15", "actual": "10.5", "isTotal": False},
            {"code": "MATH 1302", "section": "2", "item": "Discrete Structures", "marking": "3.0 Cr", "actual": "40.0 / 50", "isTotal": True},
        ],
        "grades": [
            {"course": "CSCI 2304", "item": "Midterm Test (Chapters 1-3)", "grade": "16.00 / 20.00", "pct": "80.0%"},
            {"course": "CSCI 2304", "item": "Lab Exercise 4 — Threads", "grade": "9.00 / 10.00", "pct": "90.0%"},
            {"course": "CSCI 2304", "item": "Week 10 Attendance", "grade": "1.00 / 1.00", "pct": "100.0%"},
            {"course": "INFO 2101", "item": "Written Report — Normalization", "grade": "18.00 / 20.00", "pct": "90.0%"},
            {"course": "INFO 2101", "item": "Quiz 2 — SQL Joins", "grade": "10.50 / 15.00", "pct": "70.0%"},
            {"course": "MATH 1302", "item": "Assignment 2 — Graph Coloring", "grade": "16.50 / 20.00", "pct": "82.5%"},
            {"course": "UNGS 1301", "item": "Group Presentation Slides", "grade": "17.50 / 20.00", "pct": "87.5%"},
            {"course": "LM 2020", "item": "Kertas Kerja Rasmi", "grade": "-", "pct": "-"},
        ],
        "assignments": [
            {"course": "CSCI 2304", "name": "Group Project: Mini Process Scheduler Simulation", "due": d_long(3), "status": "No submission", "submitted": False, "url": ""},
            {"course": "INFO 2101", "name": "Lab 7: Stored Procedures & Triggers", "due": d_long(5), "status": "No submission", "submitted": False, "url": ""},
            {"course": "CCUB 1061", "name": "Semester E-Portfolio Reflection", "due": d_long(6), "status": "No submission", "submitted": False, "url": ""},
            {"course": "MATH 1302", "name": "Problem Set 5 — Eigenvalues", "due": d_long(8), "status": "No submission", "submitted": False, "url": ""},
            {"course": "CSCI 2304", "name": "Assignment 2: Deadlock Banker's Algorithm", "due": d_long(-4), "status": "Submitted for grading", "submitted": True, "url": ""},
            {"course": "INFO 2101", "name": "ER Diagram & Schema Design", "due": d_long(-9), "status": "Submitted for grading", "submitted": True, "url": ""},
            {"course": "UNGS 1301", "name": "Essay Draft: Ethics in AI", "due": d_long(-11), "status": "Submitted for grading", "submitted": True, "url": ""},
            {"course": "LM 2020", "name": "Pembentangan Kumpulan", "due": d_long(-15), "status": "Submitted for grading", "submitted": True, "url": ""},
        ],
        "announcements": [
            {
                "course": "CSCI 2304",
                "date": (now - dt.timedelta(days=1)).strftime("%d %b %Y"),
                "author": "Dr. Amina Rahman",
                "title": "Final Exam Scope & Formula Sheet Reminder",
                "url": "",
                "body": "Assalamualaikum everyone,\n\nPlease note that the final examination will focus on Chapters 1, 2, 4, 6, and 9. Bring your own scientific calculator (non-programmable). Sample past-year questions have been uploaded to Week 13.",
            },
            {
                "course": "INFO 2101",
                "date": (now - dt.timedelta(days=3)).strftime("%d %b %Y"),
                "author": "Assoc. Prof. Hakim Ismail",
                "title": "Project Demo Slot Booking Open",
                "url": "",
                "body": "Dear students,\n\nGroup project demo slots for Week 14 are now open. Please ensure all team members attend and bring your working database backup SQL script.",
            },
            {
                "course": "CCUB 1061",
                "date": (now - dt.timedelta(days=5)).strftime("%d %b %Y"),
                "author": "Course Coordinator",
                "title": "Reminder: E-Portfolio Submission Deadline",
                "url": "",
                "body": "All Usrah sections must finalize their e-portfolio reflections before the end of Week 14. Double-check sharing permissions before submitting.",
            },
            {
                "course": "UNGS 1301",
                "date": (now - dt.timedelta(days=7)).strftime("%d %b %Y"),
                "author": "Dr. Farhan Yusof",
                "title": "No Final Exam — Updated Assessment Breakdown",
                "url": "",
                "body": "As announced in Week 1, this course uses 100% continuous assessment. Final reflection submissions will be graded by next Friday.",
            },
        ],
        "courseFiles": [
            {"id": 1, "course_code": "CSCI2304", "category": "02_Lectures_and_Slides", "section_name": "Week 01 - Intro", "filename": "Ch01_OS_Overview.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 2480000, "text_len": 14200},
            {"id": 2, "course_code": "CSCI2304", "category": "02_Lectures_and_Slides", "section_name": "Week 04 - CPU", "filename": "Ch04_Process_Scheduling.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 4120000, "text_len": 28600},
            {"id": 3, "course_code": "CSCI2304", "category": "02_Lectures_and_Slides", "section_name": "Week 09 - Memory", "filename": "Ch09_Virtual_Memory_Paging.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 5340000, "text_len": 35900},
            {"id": 4, "course_code": "CSCI2304", "category": "03_Assignments_and_Projects", "section_name": "Group Project", "filename": "Project_Rubric_Scheduler.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "whatsapp://demo", "size_bytes": 620000, "text_len": 4100},
            {"id": 5, "course_code": "INFO2101", "category": "02_Lectures_and_Slides", "section_name": "Week 06 - Normalization", "filename": "Lecture06_1NF_2NF_3NF_BCNF.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 3290000, "text_len": 19400},
            {"id": 6, "course_code": "INFO2101", "category": "03_Assignments_and_Projects", "section_name": "Lab Guides", "filename": "Lab07_Triggers_Instructions.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 840000, "text_len": 5200},
            {"id": 7, "course_code": "MATH1302", "category": "02_Lectures_and_Slides", "section_name": "Week 11 - Graphs", "filename": "Graph_Theory_Cheat_Sheet.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "telegram://demo", "size_bytes": 1950000, "text_len": 11300},
            {"id": 8, "course_code": "UNGS1301", "category": "04_Other_Resources", "section_name": "Course Plan", "filename": "UNGS1301_Course_Outline.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "", "size_bytes": 410000, "text_len": 6400},
            {"id": 9, "course_code": "LM2020", "category": "02_Lectures_and_Slides", "section_name": "Minggu 08", "filename": "Format_Surat_Rasmi_Terkini.pdf", "rel_path": "", "pdf_rel_path": "", "source_url": "whatsapp://demo", "size_bytes": 1180000, "text_len": 7800},
        ],
        "messages": [
            {"id": 1, "source": "whatsapp", "chat_name": "CSCI 2304 Project Group", "sender": "Aiman", "ts": iso(0, 9, 15), "text": "Guys, slides draft is ready in Drive: https://drive.google.com/drive/folders/demo-example — let's rehearse tonight at 9 PM!"},
            {"id": 2, "source": "telegram", "chat_name": "INFO 2101 Section 1", "sender": "Class Rep", "ts": iso(1, 14, 40), "text": "Prof confirmed tomorrow's class is replaced with project consultation on Google Meet: https://meet.google.com/abc-defg-hij"},
            {"id": 3, "source": "whatsapp", "chat_name": "MATH 1302 Study Circle", "sender": "Nadia", "ts": iso(2, 20, 5), "text": "Shared the past-year worked solutions PDF here. Focus on Question 4 (matrix diagonalization)."},
            {"id": 4, "source": "telegram", "chat_name": "Kulliyyah Announcements", "sender": "Academic Office", "ts": iso(3, 11, 20), "text": "Final examination seating slips are now live on i-Ma'luum. Verify your hall and seat number before exam week."},
        ],
        "links": [
            {"url": "https://drive.google.com/drive/folders/demo-example", "label": "Google Drive Project Folder", "course": "CSCI2304", "category": "project_files", "source": "whatsapp", "group": "CSCI 2304 Project Group", "sender": "Aiman", "date": iso(0, 9, 15)[:16].replace("T", " "), "context": "Slides draft is ready in Drive — let's rehearse tonight!"},
            {"url": "https://meet.google.com/abc-defg-hij", "label": "Google Meet Class", "course": "INFO2101", "category": "meetings", "source": "telegram", "group": "INFO 2101 Section 1", "sender": "Class Rep", "date": iso(1, 14, 40)[:16].replace("T", " "), "context": "Project consultation link for Week 13"},
            {"url": "https://www.canva.com/design/demo", "label": "Canva Slides / Design", "course": "UNGS1301", "category": "slides_sheets", "source": "whatsapp", "group": "UNGS Group 4", "sender": "Hana", "date": iso(4, 16, 10)[:16].replace("T", " "), "context": "Final presentation deck template"},
        ],
        "notebooks": {
            "CSCI2304": {"id": "", "title": "CSCI 2304 — Operating Systems (ELI5)", "url": "https://notebooklm.google.com/", "style": "Explain Like I'm 5 + exam definitions"},
            "INFO2101": {"id": "", "title": "INFO 2101 — Database Systems", "url": "https://notebooklm.google.com/", "style": "Visual ER diagrams & SQL practice"},
            "MATH1302": {"id": "", "title": "MATH 1302 — Discrete Structures", "url": "https://notebooklm.google.com/", "style": "Step-by-step worked proofs"},
        },
        "gameState": {
            "version": 4,
            "stars": 480,
            "xp": 540,
            "streak": 6,
            "focusMinutes": 140,
            "lastFocusDay": "",
            "sfx": True,
            "mood": "dawn",
            "focusBiome": "world",
            "unlockedBiomes": ["bamboo", "pond", "rainforest", "snow", "celestial"],
            "eggTokens": 3,
            "seedTokens": 2,
            "lastHarvestAt": int(time.time() * 1000) - 2 * 3600 * 1000,
            "skipDecay": True,
            "eggs": [
                {"uid": "demo_egg_1", "cardId": "red_panda", "startedAt": int(time.time() * 1000) - 125 * 1000, "hatchAt": int(time.time() * 1000) - 5 * 1000, "totalSec": 120},
                {"uid": "demo_egg_2", "cardId": "malayan_tiger", "startedAt": int(time.time() * 1000) - 1320 * 1000, "hatchAt": int(time.time() * 1000) + 2280 * 1000, "totalSec": 3600},
            ],
            "seeds": [
                {"uid": "demo_seed_1", "cardId": "sakura_tree", "startedAt": int(time.time() * 1000) - 95 * 1000, "readyAt": int(time.time() * 1000) - 5 * 1000, "totalSec": 90},
                {"uid": "demo_seed_2", "cardId": "world_tree", "startedAt": int(time.time() * 1000) - 1600 * 1000, "readyAt": int(time.time() * 1000) + 1100 * 1000, "totalSec": 2700},
            ],
            "cards": {
                "red_panda":      {"level": 2, "xp": 15, "count": 1, "pettedAt": 0, "vitality": 92, "lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "sakura_tree":    {"level": 3, "xp": 40, "count": 2, "pettedAt": 0, "vitality": 100,"lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "golden_koi":     {"level": 4, "xp": 20, "count": 1, "pettedAt": 0, "vitality": 85, "lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "moon_willow":    {"level": 5, "xp": 35, "count": 1, "pettedAt": 0, "vitality": 100,"lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "malayan_tapir":  {"level": 5, "xp": 20, "count": 1, "pettedAt": 0, "vitality": 88, "lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "malayan_tiger":  {"level": 8, "xp": 40, "count": 1, "pettedAt": 0, "vitality": 96, "lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "celestial_stag": {"level": 7, "xp": 10, "count": 1, "pettedAt": 0, "vitality": 100,"lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "world_tree":     {"level": 7, "xp": 50, "count": 1, "pettedAt": 0, "vitality": 100,"lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "snow_leopard":   {"level": 9, "xp": 25, "count": 2, "pettedAt": 0, "vitality": 72, "lastCareAt": int(time.time() * 1000), "status": "alive",  "legacy": 0},
                "barn_owl":       {"level": 3, "xp": 10, "count": 1, "pettedAt": 0, "vitality": 0,  "lastCareAt": int(time.time() * 1000), "status": "spirit", "legacy": 0},
            },
            "placed": {
                "bamboo":     ["red_panda", "sakura_tree"],
                "pond":       ["golden_koi", "moon_willow"],
                "rainforest": ["malayan_tapir", "malayan_tiger"],
                "snow":       ["snow_leopard", "barn_owl"],
                "celestial":  ["celestial_stag", "world_tree"],
            },
            "completedQuests": [],
            "customQuests": [{"text": "Review Week 13 lecture summary", "done": False}],
        },
        "sources": {
            "courses": ["CSCI2304", "INFO2101", "MATH1302", "UNGS1301", "LM2020", "CCUB1061"],
            "whatsappGroups": ["CSCI 2304 Project Group", "MATH 1302 Study Circle"],
            "telegramGroups": [{"name": "INFO 2101 Section 1", "id": "demo-1"}, {"name": "Kulliyyah Announcements", "id": "demo-2"}],
            "seenEventUids": [],
            "telegramCursors": {},
            "waInboxOffset": 0,
            "waLog": [
                "[demo] Read-only local listener preview.",
                "[demo] Zero personal DMs are ever stored or read.",
                "[demo] Connect your own account anytime from Setup & Sync.",
            ],
            "digests": ["demo_briefing_week13.md"],
        },
    }
