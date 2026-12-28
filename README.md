# IIUM Sanctuary

> A calm, **100% local**, zero-API academic command center for **International Islamic University Malaysia (IIUM)** students.  
> **No coding skills, no paid API keys, no cloud servers, and no AI IDE required.**

All your **i-Ta'LeEm** courses/PDFs/assignments/announcements, **i-Ma'luum** exam seats/CAM, and optional **WhatsApp**, **Telegram**, and **Google NotebookLM** study tools — organized in one fast, beautiful dashboard right on your own laptop.

![IIUM Sanctuary Overview](docs/screenshots/overview-dark.png)

---

## Quick Start (3 Easy Steps — No Coding Needed!)

### Windows
1. Click the green **`<> Code`** button at the top of this page → **`Download ZIP`**.
2. **Unzip** the folder anywhere you like (e.g., your `Desktop` or `Documents`).
3. Double-click **`START_HERE.bat`**.
   - On the very first run, it automatically sets everything up and opens the dashboard in your browser at `http://127.0.0.1:8765`.
   - You'll start in **Demo Mode** with fictional sample data so you can explore right away!
   - *(If Windows says Python isn't installed yet, download it once from [python.org/downloads](https://www.python.org/downloads/) — remember to tick **"Add Python to PATH"** at the bottom of the installer!)*

### macOS / Linux
```bash
chmod +x start.sh
./start.sh
```

---

## Connect Your Own IIUM Account (Zero Terminal)

Inside the dashboard, click **`Setup & Sync`** in the left sidebar:

1. **i-Ta'LeEm (1 Click):** Click **`Connect i-Ta'LeEm (1 Click)`**. A separate Chrome window opens so you can sign in normally using your IIUM CAS + Google Authenticator. Once your dashboard loads, IIUM Sanctuary automatically downloads and organizes your courses, slides, PDFs, assignments, announcements, and gradebook into `data/courses/`.
2. **i-Ma'luum (Exams, Seat Numbers & CAM):** Enter your matric number and CAS password in the card and click **`Save & Sync`**. Your password is saved **exclusively inside your computer's secure OS Credential Manager** (`keyring`) — never in a plain-text file.

![IIUM Sanctuary Setup & Sync Center](docs/screenshots/setup-dark.png)

---

## Features at a Glance

- **Exam Timeline & Boarding Passes:** Verified hall, date, time, and oversized seat-number stubs with live countdown.
- **Grades & CAM Dashboard:** Official i-Ma'luum Carry Marks separated cleanly from classroom exercises & attendance, with animated progress rings.
- **Assignments & Deadlines:** Urgent pending tasks highlighted first, separated from completed submissions.
- **Curated Course File Vault:** Every PDF/slide/doc organized by course & category with **built-in inline PDF preview** and full-text search.
- **Universal `Ctrl + K` Command Palette:** Jump to any course, exam, PDF, or shared link in milliseconds.
- **Day & Night Sanctuary Themes:** Sunlit Marble & Emerald (Day) ↔ Midnight Observatory & Gold (Night), interactive 3D hero crystal, single-row scrolling marquee, optional Focus Audio, and a `Motion: ON / OFF` switch.
- **Blazing Fast Local Server:** Built-in gzip compression, `ETag` / `304 Not Modified`, and mtime-fingerprinted caching.

- **Cute Illustrated Subject Icons:** Every course automatically gets a friendly 2-tone rounded-squircle SVG icon (microchip, binary tree, rocket, globe, feather quill, lantern, crescent, Quran on Rehal, sprouting leaf, and more) with clear human-readable names.
- **Sanctuary Isle v4 (Unified Monster-Legends Archipelago, Rarity Perks, 4 Life Stages & Mortality):** Built right inside the dashboard! ALL **6 connected biome islands** live synchronously at 60fps in **one pan-and-zoom floating archipelago** (`Bamboo Meadow`, `Sunlit Desert Oasis`, `Lotus Koi Pond`, `Emerald Rainforest`, `Alpine Snow Peak`, `Celestial Sacred Grove`). Unlock **distinct special rarity names** for **Animals** (*Meadowborn · Moonkin · Apex Warden · Mythic Sovereign*) and **Plants** (*Wildbloom · Sunroot · Astral Flora · World Relic*) — each tier grants real **in-game AND website-wide perks** (*Luminous Scholar Crest*, *Priority Deadline Radar*, *Aurora Sheen*, *Royal Gilded Frame & Floating Mini-HUD*). Hatch **8 species-patterned SVG eggs**, grow **4 custom botanical tree seeds**, watch **4 distinct life stages** (*Baby · Middle Age · Adult · Elder* with silver-frosted fur & cozy naps), and care for animal **Vitality** (with **Spirit Memorials**, `Revive Elixir`, and `Reincarnate Egg` with permanent `Legacy` stars).

![IIUM Sanctuary Isle Study Game](docs/screenshots/game-dark.png)

![IIUM Sanctuary Collectible Animal & Tree Deck](docs/screenshots/cards-dark.png)

![IIUM Sanctuary Final Examination Timeline](docs/screenshots/exams-dark.png)

---

## Optional Add-Ons (Skip These If You Don't Need Them!)

All three optional modules can be turned on later from **`Setup & Sync`**:

| Module | What It Does | Requirement |
| :--- | :--- | :--- |
| **WhatsApp Groups** | Strictly **read-only** listener for academic groups you explicitly whitelist (ignores all personal DMs in memory; never sends messages or marks read). | [Node.js LTS](https://nodejs.org/) |
| **Telegram Reader** | Strictly **read-only** sync for chosen academic channels/groups via your free `my.telegram.org` API ID & hash. | Free Telegram API ID/hash |
| **NotebookLM Studio** | Embeds your course Google NotebookLM notebooks, live Studio websites/quizzes/flashcards, and grounded chat right inside the dashboard. | Free [`notebooklm-mcp-cli`](https://pypi.org/project/notebooklm-mcp-cli/) + `nlm login` |

### Optional: Automatic Daily 7:00 AM Sync (Windows)
Run once in PowerShell if you want Windows Task Scheduler to refresh your portals silently every morning (no AI app needed):
```powershell
.\scripts\install_daily_sync.ps1
```
To remove it anytime:
```powershell
.\scripts\uninstall_daily_sync.ps1
```

---

## Privacy & Security Guarantee

- **100% Local:** Your courses, PDFs, messages, notes, and cookies stay strictly inside the local `data/` folder on your computer. Nothing is uploaded anywhere.
- **Secure Passwords:** i-Ma'luum credentials are stored only inside **Windows Credential Manager / macOS Keychain / Linux Secret Service** (`keyring`).
- **Strictly Read-Only Chat Sync:** The WhatsApp & Telegram listeners have zero send/reply/mark-as-read code paths and strictly drop personal DMs and non-whitelisted chats.
- **Strict `.gitignore`:** Local data, databases, cookies, session files, and logs are ignored by default so they can never be accidentally committed.

---

## Tech Stack
- **Backend:** Pure Python 3.10+ (`http.server`, `sqlite3` FTS5, `requests`, `beautifulsoup4`, `pypdf`, `keyring`, `websockets`, optional `telethon`).
- **Frontend:** Self-contained HTML/CSS/JS with Tailwind utility styles, interactive 2D/3D Canvas, and Web Audio API ambient sound.
- **Optional WhatsApp Listener:** Node.js + `@whiskeysockets/baileys` (read-only).

## License
[MIT](LICENSE) — free to use, modify, and share with fellow IIUM students.

> *Disclaimer: Unofficial student-built project, not affiliated with or endorsed by IIUM.*
