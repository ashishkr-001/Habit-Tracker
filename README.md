# Google Sheets Habit Tracker (Google Apps Script)

A modular Google Apps Script (V8) habit tracker that generates and maintains a clean 14-tab Google Sheet workbook:

- **`Yearly Dashboard`** — **Yearly Statistics** heading, 6 KPI summary cards, January–December Completion % **Area chart**, Mental-State monthly averages **Line chart**, **12 clickable Monthly Summary Cards**, 12-month summary table with `#gid=` links, YTD Habit Performance table, and YTD Goal vs Actual **Bar chart**.
- **`Setup`** — Central control panel for Target Year, Week Grouping (`Monday`, `Sunday`, or `Fixed 7-Day`), habits (10 defaults, expandable up to 50), goals, and mental-state metrics (`Mood`, `Energy`, `Focus`, `Stress` on a `1–5` scale, with inverted scale for `Stress`).
- **`Jan` – `Dec`** — 12 monthly sheets with exact day counts (including leap-year February 29), weekday names & dates, clear weekly boundaries, native checkboxes with soft sage green completed styling, alternating subtle rows, frozen habit names & header rows, live formulas (active habits, completed, remaining, daily %, per-habit goal/actual/%, `SPARKLINE` progress bars), mental-state block (`1–5`), Weekly Summary, **Habit Analysis** table, and 3 automatically updating charts (`Area`, `Bar`, `Line`).

Designed on a clean white background with soft sage green progress bars, light gray section headers, dark gray `Inter` typography, and compact summary cards.

---

## Exact Files to Copy into Google Apps Script

All files live inside the **`src/`** folder of this project:

| Order | File to Copy | How to Add It in Apps Script Editor |
| :---: | :--- | :--- |
| 1 | `src/appsscript.json` | Enable **Project Settings → Show "appsscript.json" manifest file in editor**, then replace its contents. |
| 2 | `src/Config.gs` | Click **+** → **Script**, name it `Config`, paste contents. |
| 3 | `src/Calculations.gs` | Click **+** → **Script**, name it `Calculations`, paste contents. |
| 4 | `src/Styles.gs` | Click **+** → **Script**, name it `Styles`, paste contents. |
| 5 | `src/MonthlyTracker.gs` | Click **+** → **Script**, name it `MonthlyTracker`, paste contents. |
| 6 | `src/Dashboard.gs` | Click **+** → **Script**, name it `Dashboard`, paste contents. |
| 7 | `src/Code.gs` | Paste into the default **`Code.gs`** file that Apps Script creates automatically. |
| 8 | `src/Tests.gs` *(optional)* | Click **+** → **Script**, name it `Tests`, paste contents (lets you run `runAllTests`). |

*(Do **not** copy `README.md`, `.clasp.json.example`, or `.claspignore` into Google Apps Script.)*

---

## Beginner Installation Guide (Copy & Paste — No Command Line Needed)

### Step 1: Create a Blank Google Sheet
1. Go to [sheets.google.com](https://sheets.google.com) and click **Blank spreadsheet**.
2. Give it a name at the top-left, such as **`Habit Tracker 2026`**.
3. *(Recommended)* Check your timezone under **File → Settings → Time zone**.

### Step 2: Open Apps Script
1. In your spreadsheet menu bar, click **Extensions → Apps Script**.
2. A new browser tab opens showing a single file named **`Code.gs`**.

### Step 3: Paste the Project Files
1. **Replace `Code.gs`:** Delete the starter `myFunction()` text, then copy and paste everything from **`src/Code.gs`**.
2. **Add the other script files:** Click the **`+`** icon next to **Files** → choose **Script**. Create and paste each of these (Apps Script adds `.gs` automatically):
   - `Config` ← paste `src/Config.gs`
   - `Calculations` ← paste `src/Calculations.gs`
   - `Styles` ← paste `src/Styles.gs`
   - `MonthlyTracker` ← paste `src/MonthlyTracker.gs`
   - `Dashboard` ← paste `src/Dashboard.gs`
   - `Tests` *(optional)* ← paste `src/Tests.gs`
3. **Update `appsscript.json`:** Click the **Project Settings** gear icon on the left → check **Show "appsscript.json" manifest file in editor**. Go back to **Editor**, click `appsscript.json`, and paste `src/appsscript.json`. Change `"Asia/Kolkata"` to match your spreadsheet's timezone if needed (for example `"America/New_York"` or `"Europe/London"`).
4. Click the **Save** icon (or press `Ctrl+S`).

### Step 4: Run `setupHabitTracker` for the First Time
1. In the Apps Script editor toolbar, open the function dropdown (next to **Debug**) and select **`setupHabitTracker`**.
2. Click **Run**.
3. **Approve permissions** (Google shows this once for your own script):
   - Click **Review permissions** → select your Google account.
   - If you see *"Google hasn't verified this app"*, click **Advanced → Go to [Project Name] (unsafe) → Allow**.
4. Wait ~20–35 seconds until the execution finishes.
5. Switch back to your Google Sheet tab and reload the page — you will now see all **14 tabs** and the **`Habit Tracker`** menu in the top bar!

---

## Alternative Installation: Using `clasp` CLI

If you prefer pushing from your computer:

1. Enable the Apps Script API at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
2. Install and log in:
   ```bash
   npm install -g @google/clasp
   clasp login
   ```
3. In your Google Sheet, open **Extensions → Apps Script → Project Settings** and copy the **Script ID**.
4. Copy `.clasp.json.example` to `.clasp.json` and replace `REPLACE_WITH_YOUR_APPS_SCRIPT_ID` with your Script ID:
   ```powershell
   Copy-Item .clasp.json.example .clasp.json
   ```
5. Push all files inside `src/`:
   ```bash
   clasp push
   ```
6. Reload your Google Sheet and click **Habit Tracker → Set up tracker**.

---

## Using the `Habit Tracker` Menu

| Menu Item | What It Does |
| :--- | :--- |
| **Set up tracker** | Builds or repairs all 14 tabs (`setupHabitTracker`). Safe to run multiple times — preserves all existing checkboxes, mental-state ratings, daily notes, and inline habit edits. |
| **Add habit** | Prompts for habit name, category, and weekly goal (`1–7`), adds it to `Setup` with a stable ID, and syncs all 12 months without losing existing check-ins. |
| **Rename habit** | Prompts for Habit ID (e.g. `H01`) or current name and renames it across all 12 months without changing its ID or erasing history. |
| **Refresh dashboard** | Rebuilds `Yearly Dashboard` and its charts from the live monthly tabs. |
| **Create next year** | Saves a backup copy in Google Drive (`<Name> (<Year> Backup)`), increments Target Year, and generates a fresh tracker keeping your habits and metrics. |
| **Open current month** | Jumps straight to the current month's sheet. |
| **More Tools → …** | Safe sync (all months / active month), refresh charts (active / all), and explicit confirmed reset (`resetHabitTracker`). |

---

## Verifying Everything Works

1. **Run built-in unit tests:** In the Apps Script editor, select **`runAllTests`** (`Tests.gs`) and click **Run**. The Execution Log should show **`Test Summary: 15 passed, 0 failed`**.
2. **Test checkboxes & charts:** Open `Jan`, check a few boxes on Day 1, and confirm cells turn soft sage green, `Completed`/`Remaining`/`Daily Completion %` update instantly, and the **Area chart** updates automatically.
3. **Test mental-state validation:** Enter `0`, `6`, or text in a `Mood` cell — it should be rejected. Enter `1`–`5` — it accepts and updates the trend chart.
4. **Test safe re-run:** Click **Habit Tracker → Set up tracker** again and verify your check-ins, ratings, and notes are still intact with no duplicate charts.
