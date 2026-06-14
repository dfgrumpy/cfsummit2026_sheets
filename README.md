# ColdFusion + Google Sheets — Code Samples

Companion code for the CFSummit 2026 talk **"ColdFusion and Google Sheets: A match made in spreadsheet heaven"** by Dave Ferguson ([@DFGrumpy](https://twitter.com/DFGrumpy)).

Each phase builds on the previous one. Copy the files for the phase you want into your Google Sheets project via **Extensions → Apps Script**.

---

## Phase 1 — The Beginning

**File:** `phase1_Code.gs`

A custom menu item that fetches JSON from a ColdFusion REST API and writes it to the active sheet. No sidebar, no HTML — just the minimum viable proof of concept in ~30 lines.

**Key concepts:**
- `onOpen()` — runs automatically when the spreadsheet opens; used to add a custom menu
- `UrlFetchApp.fetch()` — server-side HTTP, no CORS restrictions
- `sheet.getRange(...).setValues(rows)` — batch write (one API call for all rows, not one per cell)

---

## Phase 2 — The Sidebar

**Files:** `phase2_Code.gs`, `phase2_Sidebar.html`

Replaces the raw menu action with an HTML sidebar panel. The sidebar runs in the user's browser; `Code.gs` runs on Google's servers. They communicate via `google.script.run`.

**Key concepts:**
- `HtmlService.createHtmlOutputFromFile()` — serves an HTML file as a sidebar panel
- `google.script.run.withSuccessHandler().withFailureHandler().functionName()` — async bridge from browser to server
- Always return a `{ success, ... }` result object from server functions; never let exceptions propagate unhandled

---

## Phase 3 — The Dashboard

**Files:** `phase3_Code.gs`, `phase3_Sidebar.html`

Adds stat selectors to the sidebar. When the user loads data, the script builds a Dashboard sheet with top-10 data tables and charts — one per selected stat. Subsequent refreshes use a smart diff so only changed charts are rebuilt (no flicker).

**Key concepts:**
- `STAT_CONFIG` — a single config object drives the sidebar checkboxes, data columns, chart types, and colors
- Smart diff rebuild — chart titles include a `[STATKEY]` tag; on refresh the script diffs existing vs. selected to add/remove only what changed
- `Charts.ChartType.BAR / COLUMN / AREA` — chart type is driven by config, not hardcoded

---

## Phase 4 — The Full Stack

**Files:** `phase4_Code.gs`, `phase4_Sidebar.html`, `phase4_NewPlayerModal.html`

Completes the loop: users can submit new or updated player data from the sidebar. Submissions are POSTed to an API, logged to a **Submissions** sheet, and immediately applied as overrides on top of the loaded API data. The dashboard reflects changes without a full reload.

**Key concepts:**
- `UrlFetchApp.fetch(url, { method: 'post', payload: JSON.stringify(data) })` — POST with JSON body
- Submissions sheet as an override layer — raw API data is never mutated; submissions patch it on each load/refresh
- `showModalDialog()` — opens a centered modal for the new player entry form
- `getLoadedPlayers()` — server function that returns current Data sheet contents so the sidebar can pre-fill a form

> **Note:** The demo POST endpoint is `https://jsonplaceholder.typicode.com/posts` — a free public test API. Replace it with your own endpoint before using in production.

---

## API Shape

The ColdFusion API used in these examples returns a JSON array:

```json
[
  {
    "RANK": 1,
    "PLAYERNAME": "PlayerOne",
    "TEAMNAME": "Team Alpha",
    "AVGSCORE": 1842.5,
    "AVGKILLS": 6.2,
    "TOTALKILLS": 124,
    "TOTALDAMAGE": 48200,
    "BESTNSCORE": 3100,
    "EVENTS": 20
  }
]
```

Swap in any JSON API that returns an array of objects — just update the field mapping in `Code.gs`.

---

## How to Use

1. Open a Google Sheet
2. Go to **Extensions → Apps Script**
3. Paste `Code.gs` content into the default `Code.gs` file
4. For Phase 2+, add a new HTML file (via the **+** button) named `Sidebar` and paste the corresponding `Sidebar.html` content
5. For Phase 4, add a second HTML file named `NewPlayerModal` and paste `phase4_NewPlayerModal.html`
6. Save, reload the spreadsheet, and use the **Leaderboard** menu that appears
