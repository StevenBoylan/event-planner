# 📋 Event Invite Tracker

A lightweight team tool for coordinating event invites. Runs locally in your browser, writes to a shared Google Sheet so everyone on the team stays in sync.

---

## Features

- Add contacts with **Name, Email, Role, Type, Status, Notes**
- **Type** options: Client · Fleet Owner · Investor · Advisor · Government · Other
- **Status** options: Contacted · No Answer · Attending · Can't Attend
- Live metrics dashboard (total, attending, contacted, etc.)
- Filter and search the contact list
- Export filtered list as CSV
- Update or delete contacts
- All data lives in a shared Google Sheet — one source of truth

---

## Setup (one-time, per machine)

### 1. Clone the repo

```bash
git clone https://github.com/YOUR_ORG/event-tracker.git
cd event-tracker
```

### 2. Create a Google Cloud Service Account

1. Go to [console.cloud.google.com](https://console.cloud.google.com)
2. Create a new project (or use an existing one)
3. Enable these two APIs:
   - **Google Sheets API**
   - **Google Drive API**
4. Go to **IAM & Admin → Service Accounts** → Create Service Account
   - Give it any name (e.g. `event-tracker`)
   - Role: **Editor** (or Basic → Editor)
5. Click the service account → **Keys** tab → **Add Key → JSON**
6. Download the JSON file and rename it to `credentials.json`
7. Place `credentials.json` in the root of this project folder

> ⚠️ `credentials.json` is in `.gitignore` — it will NOT be committed. Share it with team members directly (e.g. via Signal or a secure channel).

### 3. Share the Google Sheet with the service account

1. Run `install.bat` and then `run.bat` once — the app will **automatically create** the Google Sheet called `EventInviteTracker`
2. Or: create a sheet manually at [sheets.google.com](https://sheets.google.com) named `EventInviteTracker`
3. Share it with the **service account email** (looks like `event-tracker@your-project.iam.gserviceaccount.com`) — give **Editor** access

### 4. Install dependencies

Double-click `install.bat` (Windows) — this creates a virtual environment and installs all packages.

```
install.bat
```

---

## Running the App

```
run.bat
```

The browser will open automatically at `http://localhost:8501`.

---

## Changing the Sheet Name

Edit `run.bat` and change this line:

```bat
set SHEET_NAME=EventInviteTracker
```

---

## Team Usage

Each team member:
1. Clones the repo
2. Gets `credentials.json` from you (shared securely — not via GitHub)
3. Runs `install.bat` once
4. Runs `run.bat` to use the app

All writes go to the same Google Sheet in real time.

---

## Stack

| Component | Tool |
|-----------|------|
| UI        | [Streamlit](https://streamlit.io) |
| Database  | Google Sheets via [gspread](https://gspread.readthedocs.io) |
| Auth      | Google Service Account (OAuth2) |
| Launcher  | Windows `.bat` scripts |

---

## Troubleshooting

| Error | Fix |
|-------|-----|
| `credentials.json not found` | Place the file in the project root |
| `SpreadsheetNotFound` | App will auto-create it on first run; make sure API is enabled |
| `403 Forbidden` | Share the sheet with the service account email |
| `Python not found` | Install Python 3.10+ from python.org, tick "Add to PATH" |
| Browser doesn't open | Go to http://localhost:8501 manually |
