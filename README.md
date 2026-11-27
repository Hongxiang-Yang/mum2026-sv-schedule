# MUM 2026 · Student Volunteers Schedule

A mobile-friendly, Apple-inspired volunteer self-signup and scheduling dashboard backed by **Google Sheets + Google Apps Script** and hosted on **GitHub Pages**.

## Key Features

- **Equal-Badge Self-Signup Pool (Drag-Only)**: All 11 student volunteers start at the top with **9 equal shift badges** (`99` total open seats across Dec 1–4 ≈ `11.5h` average per volunteer). Volunteers drag their name badge from the top pool directly into open schedule slots (or drag placed badges between lanes or back to the pool).
- **Task-Specific Lanes**: Each session displays its actual tasks (`Registration`, `Coffee Break Help`, `Poster & Demo Support`, `Session & Photo Support`, `Keynote Hall Support`, `Workshop & DC Support`), while Lunch and social blocks render cleanly as `—`.
- **Organizer Admin Page (Hongxiang & Lucas Only)**: Passcode-protected Admin console (`Organizer Admin` in the footer, default passcode `mum2026` configurable in `config.js` and Google Sheet `Config` tab) to edit required headcounts and task names per slot, manage Google Sheets sync, and copy volunteer personal links.
- **Live Two-Way Google Sheets Sync**: Both `doGet` and `doPost` are supported in [`google-apps-script/Code.gs`](./google-apps-script/Code.gs) with `LockService`.
- **My Shifts & `.ics` Calendar Export**: Each volunteer can filter their personal shifts (`?sv=Name`) and download an `.ics` file with 10-minute reminders.

---

## Setup Guide (3 Minutes)

1. Upload `MUM2026_SV_Schedule.xlsx` to **Google Drive** → Open with **Google Sheets** → **File → Save as Google Sheets**.
2. In the `Config` tab of Google Sheets, set `admin_passcode` (and match `ADMIN_PASSCODE` in [`config.js`](./config.js)).
3. Open **Extensions → Apps Script**, replace the code with [`google-apps-script/Code.gs`](./google-apps-script/Code.gs), and click **Save**.
4. Click **Deploy → New deployment → Web app**:
   - **Execute as**: `Me`
   - **Who has access**: `Anyone`
5. Copy the `/exec` URL into [`config.js`](./config.js) (`APPS_SCRIPT_URL`), push to GitHub, and enable **GitHub Pages** (`Deploy from a branch` → `main` / `/ (root)`).

---

## Regenerating / Backend Controls

- Empty self-signup board (default): `python scripts/generate_schedule.py`
- Pre-filled equal-20.0h board: `python scripts/generate_schedule.py --prefill`
