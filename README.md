# Issues & Pod Task Dashboard (Google Apps Script)

Google Sheets–bound Apps Script for **issue tracking**, **pod weekly task logging**, **completed-task details**, and **read-only dashboards** (executive issues view, weekly summary, pod leaderboard).

**Version:** 3.0  
**Maintainer:** Saad Aslam

---

## Features

| Area | Description |
|------|-------------|
| **Issues** | Log issues with status, pod, category, GitHub refs, links, and artifacts. Optional CSV paste import. |
| **Executive Dashboard** | KPIs by status, issues by pod, active blockers, issues by category. |
| **Pod Lead Portal** | Current-week task log, bulk historical weeks, per-pod history dialog. |
| **Weekly Task Log** | Week (Monday), pod, lead, assigned/completed counts, completion %, blockers, notes. |
| **Completed Tasks** | Per completed task: GitHub number, link, description, start/end dates (from weekly dialogs). |
| **Weekly Summary** | Rebuilt sheet summarizing each week and all pods. |
| **Pod Leaderboard** | All-time pod rankings (sorted by **tasks completed**), per-week rankings, KPI strip. |
| **Automation** | Optional Monday 8:00 AM trigger to refresh dashboards. |

Pods are fixed to **Pod-1** through **Pod-12** (see `ALL_PODS` in `dashboard.gs`).

---

## Repository layout

| File | Purpose |
|------|---------|
| `dashboard.gs` | All script: menus, dialogs, sheet setup, dashboard builders, triggers. |
| `README.md` | This document. |
| `PR_DESCRIPTION.md` | Suggested text for a GitHub pull request (copy when opening the PR). |

---

## Prerequisites

- Google account with access to **Google Sheets** and **Google Apps Script**.
- A Google Spreadsheet that will host the tool (create new or use existing).

---

## Installation

1. Open your Google Spreadsheet.
2. Go to **Extensions → Apps Script**.
3. Remove any default `Code.gs` content (or rename the project).
4. Create a script file named **`dashboard`** (or keep a single file) and paste the contents of **`dashboard.gs`** from this repository.
5. Save the project (**Ctrl+S** / **Cmd+S**).
6. Close the Apps Script tab, return to the Sheet, and **refresh the page** so custom menus load (`onOpen` runs on open).

**First-time setup in the spreadsheet**

1. Open the **⚙️ Setup** menu.
2. Run **🏗️ Initialize All Sheets** (authorize the script when prompted).
3. Optionally run **⏱️ Set Weekly Auto-Refresh Trigger** for Monday refreshes.

---

## Sheet tabs (created by setup)

| Tab | Role |
|-----|------|
| Issues | Raw issue rows + validations |
| Weekly Task Log | One row per pod per week (aggregates) |
| Completed Tasks | One row per completed task detail |
| Executive Dashboard | Generated report |
| Weekly Summary | Generated report |
| Pod Leaderboard | Generated report |
| Config | Organization name and metadata |

---

## Custom menus

### 📋 Issues

- Add New Issue, Import from CSV Paste  
- Refresh Dashboard, Format Issues Sheet  

### 📊 Pod Lead Portal

- **Log This Week’s Tasks** — current week; optional completed-task cards (GitHub no. + link required per task).  
- **Log Previous Weeks (Bulk)** — multiple past weeks in one session.  
- Refresh Weekly Summary, Refresh Pod Leaderboard, View Pod History  

### 📈 Reports

- Rebuild Executive Dashboard, Weekly Summary, Pod Leaderboard  

### ⚙️ Setup

- Initialize All Sheets, weekly trigger on/off, About  

---

## Issues — Status column

The **Status** column uses a dropdown. Values must match **exactly**:

`Open` · `In Progress` · `Blocker` · `Resolved` · `Closed`

Other text will not match validation and may not appear correctly in dashboard counts.

---

## Pod Lead workflow (quick)

1. **Pod Lead Portal → Log This Week’s Tasks** for the current week, **or**  
2. **Pod Lead Portal → Log Previous Weeks (Bulk)** to backfill.  
3. Use **Reports** or **Pod Lead Portal** items to refresh **Weekly Summary** and **Pod Leaderboard** after bulk edits.

---

## Development notes

- Script is **bound** to the active spreadsheet (`SpreadsheetApp.getActiveSpreadsheet()`).
- To share with pod leads: share the Google Sheet with appropriate permissions; menus appear for anyone who can open the file (edit access needed to log data).
- After changing `dashboard.gs` in the Apps Script editor, copy changes back to this repo for version control.

---

## License

Specify your organization’s license here if applicable.
