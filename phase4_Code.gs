// ============================================================
// ITERATION 4: Full Pattern — Load + Submit
// Builds on Iteration 3 (revised): stat selectors, smart diff
// dashboard, season guard, clear-on-open, and refresh without
// reload. Adds a POST request pattern — a form in the sidebar
// submits JSON to an API and logs the response to a sheet.
// Uses https://jsonplaceholder.typicode.com as a safe demo endpoint.
// ============================================================

const STAT_CONFIG = {
  TOTALDAMAGE: { label: 'Total Damage',  field: 'TOTALDAMAGE', chartType: 'BAR',     color: '#ff4500' },
  TOTALKILLS:  { label: 'Total Kills',   field: 'TOTALKILLS',  chartType: 'COLUMN',  color: '#56b3f4' },
  AVGSCORE:    { label: 'Avg Score',     field: 'AVGSCORE',    chartType: 'BAR',     color: '#ffd700' },
  AVGKILLS:    { label: 'Avg Kills',     field: 'AVGKILLS',    chartType: 'COLUMN',  color: '#6fcf97' },
  BESTNSCORE:  { label: 'Best Score',    field: 'BESTNSCORE',  chartType: 'AREA',    color: '#c77dff' },
  EVENTS:      { label: 'Events Played', field: 'EVENTS',      chartType: 'COLUMN',  color: '#f4a261' },
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🎮 Leaderboard')
    .addItem('Open Data Loader', 'showSidebar')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Apex Leaderboard')
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ── NEW PLAYER MODAL ─────────────────────────────────────────
// Launched from the sidebar when the user chooses "New player…"
// in the player selector. Opens a centred modal dialog that
// contains a self-contained data entry form (NewPlayerModal.html).
function showNewPlayerModal() {
  const html = HtmlService.createHtmlOutputFromFile('NewPlayerModal')
    .setWidth(520)
    .setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, '➕ Add New Player');
}

// ── CLEAR DASHBOARD ──────────────────────────────────────────
// Called when the sidebar opens. Wipes the Data, Dashboard, and
// Submissions sheets so the user always starts fresh. Submissions
// headers are rebuilt automatically by logSubmission() on the
// first submit after a clear.
function clearDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const dataSheet = ss.getSheetByName('Data');
  if (dataSheet) {
    dataSheet.clearContents();
    dataSheet.clearFormats();
  }

  const dashSheet = ss.getSheetByName('Dashboard');
  if (dashSheet) {
    dashSheet.clearContents();
    dashSheet.clearFormats();
    dashSheet.getCharts().forEach(c => dashSheet.removeChart(c));
  }

  const logSheet = ss.getSheetByName('Submissions');
  if (logSheet) {
    logSheet.clearContents();
    logSheet.clearFormats();
  }
}

// ── GET STAT OPTIONS ──────────────────────────────────────────
// Returns the available stat keys and labels so the sidebar
// can render the checkboxes dynamically from server config.
function getStatOptions() {
  return Object.entries(STAT_CONFIG).map(([key, cfg]) => ({
    key:   key,
    label: cfg.label
  }));
}

// ── GET LOADED PLAYERS ────────────────────────────────────────
// Returns the players currently in the Data sheet so the submit
// tab can render a player selector and auto-fill the form.
// Stat values are keyed by STAT_CONFIG key (e.g. TOTALDAMAGE) so
// the sidebar can map them straight onto the stat_<KEY> inputs.
// Returns [] if no data has been loaded yet.
function getLoadedPlayers() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName('Data');
  if (!dataSheet || dataSheet.getLastRow() < 2) return [];

  const rows = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, 9).getValues();

  // Data sheet column layout (0-based here):
  // 0:Rank 1:PlayerName 2:TeamName 3:AvgScore 4:AvgKills
  // 5:TotalKills 6:TotalDamage 7:BestScore 8:Events
  return rows
    .filter(r => r[1] && r[1].toString().trim() !== '')
    .map(r => ({
      playerName:  r[1].toString().trim(),
      teamName:    r[2] ? r[2].toString().trim() : '',
      AVGSCORE:    r[3],
      AVGKILLS:    r[4],
      TOTALKILLS:  r[5],
      TOTALDAMAGE: r[6],
      BESTNSCORE:  r[7],
      EVENTS:      r[8]
    }));
}

// ── LOAD DATA ────────────────────────────────────────────────
// Fetches JSON, writes to Data sheet, then builds the dashboard
// using the selected stats passed in from the sidebar.
// season:        '1' or '2'
// selectedStats: array of stat keys, e.g. ['TOTALDAMAGE', 'TOTALKILLS']
function loadLeaderboardData(season, selectedStats) {
  const BASE_URL = '{API_URL_GOES_HERE}';

  try {
    const response = UrlFetchApp.fetch(BASE_URL + season);
    const data = JSON.parse(response.getContentText());

    // --- Write to the Data sheet ---
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let dataSheet = ss.getSheetByName('Data');
    if (!dataSheet) dataSheet = ss.insertSheet('Data');
    dataSheet.clearContents();
    dataSheet.clearFormats();

    const headers = [
      'Rank', 'Player Name', 'Team Name', 'Avg Score',
      'Avg Kills', 'Total Kills', 'Total Damage', 'Best Score', 'Events'
    ];
    dataSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    dataSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1a1a2e').setFontColor('#ffffff').setFontWeight('bold');

    const rows = data.map(p => [
      p.RANK, p.PLAYERNAME, p.TEAMNAME, p.AVGSCORE,
      p.AVGKILLS, p.TOTALKILLS, p.TOTALDAMAGE, p.BESTNSCORE, p.EVENTS
    ]);
    dataSheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    dataSheet.autoResizeColumns(1, headers.length);
    dataSheet.setFrozenRows(1);

    // --- Apply submissions directly to the Data sheet cells ---
    // After the raw API data is written, overwriteDataWithSubmissions
    // scans the Submissions sheet and patches matching rows in place.
    // Charts reference these cells directly, so they update automatically.
    overwriteDataWithSubmissions(dataSheet, ss);

    // --- Build dashboard ---
    buildDashboard(dataSheet, season, selectedStats);

    ss.setActiveSheet(ss.getSheetByName('Dashboard') || dataSheet);
    return { success: true, count: data.length };

  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ── REFRESH DASHBOARD ─────────────────────────────────────────
// Applies any submissions to the Data sheet then rebuilds the
// dashboard. Charts reference Data sheet cells directly so
// patching the cells is all that's needed — no array merging.
function refreshDashboard(season, selectedStats) {
  try {
    const ss        = SpreadsheetApp.getActiveSpreadsheet();
    const dataSheet = ss.getSheetByName('Data');

    if (!dataSheet || dataSheet.getLastRow() < 2) {
      return { success: false, error: 'No data loaded yet. Please load data first.' };
    }

    // If no stat selection provided (e.g. called from the modal), default to
    // all stats so the dashboard always rebuilds with the full set.
    const stats = (selectedStats && selectedStats.length > 0)
      ? selectedStats
      : Object.keys(STAT_CONFIG);

    // Patch the Data sheet cells with any submissions, then rebuild dashboard.
    overwriteDataWithSubmissions(dataSheet, ss);
    buildDashboard(dataSheet, season, stats);

    ss.setActiveSheet(ss.getSheetByName('Dashboard'));
    return { success: true, count: dataSheet.getLastRow() - 1 };

  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ── SUBMIT DATA ───────────────────────────────────────────────
// Accepts a plain object from the sidebar (playerName, teamName,
// plus one value per STAT_CONFIG key) and POSTs it to an API.
// After a successful POST, logs the submission to the Submissions
// sheet so it will be applied as an override on the next data load.
function submitData(formData) {
  const POST_URL = 'https://jsonplaceholder.typicode.com/posts';

  try {
    const options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(formData),
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(POST_URL, options);
    const statusCode = response.getResponseCode();
    const responseBody = JSON.parse(response.getContentText());

    if (statusCode >= 200 && statusCode < 300) {
      logSubmission(formData, responseBody);
      // Immediately patch the Data sheet so the next dashboard refresh
      // picks up this submission without the user needing to reload data.
      const ss        = SpreadsheetApp.getActiveSpreadsheet();
      const dataSheet = ss.getSheetByName('Data');
      if (dataSheet && dataSheet.getLastRow() > 1) {
        overwriteDataWithSubmissions(dataSheet, ss);
      }
      return { success: true, statusCode: statusCode, response: responseBody };
    } else {
      return { success: false, statusCode: statusCode, error: 'API returned ' + statusCode };
    }

  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ── LOG SUBMISSION ────────────────────────────────────────────
// Logs a submission to the Submissions sheet.
// Column layout: Timestamp | API ID | Player Name | Team Name | [one col per STAT_CONFIG key]
// This structure is what overwriteDataWithSubmissions reads back to apply overrides.
function logSubmission(formData, responseBody) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName('Submissions');

  // Build the expected header dynamically from STAT_CONFIG
  const statKeys   = Object.keys(STAT_CONFIG);
  const statLabels = statKeys.map(k => STAT_CONFIG[k].label);
  const headers    = ['Timestamp', 'API ID', 'Player Name', 'Team Name', ...statLabels];

  if (!logSheet) {
    // Sheet doesn't exist yet — create it fresh
    logSheet = ss.insertSheet('Submissions');
  } else {
    // Sheet exists — check whether the header row matches the expected layout.
    // This handles the case where the sheet was created by an older version of
    // the script with different columns (e.g. the hardcoded 5-column layout).
    const existingHeader = logSheet.getLastRow() > 0
      ? logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0]
      : [];
    const headersMatch = headers.every((h, i) => existingHeader[i] === h)
                      && existingHeader.length === headers.length;

    if (!headersMatch) {
      // Header mismatch — wipe and rebuild the sheet with the correct structure.
      // Existing submissions with the old column layout can't be reliably remapped,
      // so they are cleared. This only happens once on the first run after an upgrade.
      logSheet.clearContents();
      logSheet.clearFormats();
    }
  }

  // Write headers if the sheet is empty (new sheet or just cleared)
  if (logSheet.getLastRow() === 0) {
    logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    logSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1a1a2e').setFontColor('#ffffff').setFontWeight('bold');
    logSheet.autoResizeColumns(1, headers.length);
  }

  // Build the data row: fixed fields first, then stat values in STAT_CONFIG key order
  const statValues = statKeys.map(k => formData[k] !== undefined ? formData[k] : '');
  logSheet.appendRow([
    new Date().toISOString(),
    responseBody.id     || '',
    formData.playerName || '',
    formData.teamName   || '',
    ...statValues
  ]);
}

// ── OVERWRITE DATA WITH SUBMISSIONS ──────────────────────────
// Reads the Submissions sheet and patches the Data sheet cells
// directly — no arrays, no merging. Charts reference Data sheet
// cells so they update automatically once the cells change.
//
// Match logic: Player Name column (case-insensitive).
//   - Match found → overwrite the stat columns in that row
//   - No match    → append a new row at the bottom of the Data sheet
function overwriteDataWithSubmissions(dataSheet, ss) {
  const logSheet = ss.getSheetByName('Submissions');
  if (!logSheet || logSheet.getLastRow() < 2) return;

  // Read Submissions header and data rows
  const lastCol     = logSheet.getLastColumn();
  const subHeader   = logSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const subRows     = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, lastCol).getValues();

  // Map submission column headers → index (normalised)
  const subColIdx = {};
  subHeader.forEach((h, i) => { subColIdx[h.toString().trim().toLowerCase()] = i; });

  // Data sheet column layout (1-based):
  // 1:Rank  2:PlayerName  3:TeamName  4:AvgScore  5:AvgKills
  // 6:TotalKills  7:TotalDamage  8:BestScore  9:Events
  const DATA_COLS = {
    PLAYERNAME:  2,
    TEAMNAME:    3,
    AVGSCORE:    4,
    AVGKILLS:    5,
    TOTALKILLS:  6,
    TOTALDAMAGE: 7,
    BESTNSCORE:  8,
    EVENTS:      9
  };
  const TOTAL_COLS = 9;

  // Build a map of playerName (lowercase) → sheet row number from the Data sheet
  const dataLastRow = dataSheet.getLastRow();
  const playerRows  = {};
  if (dataLastRow > 1) {
    const nameCol = dataSheet.getRange(2, 2, dataLastRow - 1, 1).getValues();
    nameCol.forEach((r, i) => {
      if (r[0]) playerRows[r[0].toString().trim().toLowerCase()] = i + 2; // +2: 1-based + header
    });
  }

  subRows.forEach(function(subRow) {
    const nameVal = subColIdx['player name'] !== undefined
      ? subRow[subColIdx['player name']] : '';
    if (!nameVal || nameVal.toString().trim() === '') return;

    const nameKey  = nameVal.toString().trim().toLowerCase();
    const teamVal  = subColIdx['team name'] !== undefined
      ? subRow[subColIdx['team name']] : '';

    if (playerRows.hasOwnProperty(nameKey)) {
      // ── Matched player — overwrite stat cells in their existing row ──
      const targetRow = playerRows[nameKey];

      // Update team name if provided
      if (teamVal && teamVal.toString().trim() !== '') {
        dataSheet.getRange(targetRow, DATA_COLS.TEAMNAME).setValue(teamVal.toString().trim());
      }

      // Update each stat column where the submission has a value
      Object.entries(STAT_CONFIG).forEach(([key, cfg]) => {
        const subIdx = subColIdx[cfg.label.toLowerCase()];
        if (subIdx === undefined) return;
        const val = subRow[subIdx];
        if (val !== '' && val !== null && val !== undefined) {
          dataSheet.getRange(targetRow, DATA_COLS[key]).setValue(val);
        }
      });

    } else {
      // ── No match — append new player row at the bottom ──
      const newRow = new Array(TOTAL_COLS).fill('');
      newRow[0] = ''; // Rank — leave blank for new submissions
      newRow[DATA_COLS.PLAYERNAME  - 1] = nameVal.toString().trim();
      newRow[DATA_COLS.TEAMNAME    - 1] = teamVal ? teamVal.toString().trim() : '';

      Object.entries(STAT_CONFIG).forEach(([key, cfg]) => {
        const subIdx = subColIdx[cfg.label.toLowerCase()];
        if (subIdx !== undefined && subRow[subIdx] !== '') {
          newRow[DATA_COLS[key] - 1] = subRow[subIdx];
        }
      });

      dataSheet.appendRow(newRow);
      // Track the new row in case a later submission also matches this player
      playerRows[nameKey] = dataSheet.getLastRow();
    }
  });
}

// ── BUILD DASHBOARD ───────────────────────────────────────────
// Smart diff rebuild — only adds/removes charts that changed.
// Charts that are already on the sheet for a still-selected stat
// are left completely untouched, so the user sees no flicker.
//
// How chart identity works:
//   Each chart title is tagged with the stat key in square brackets,
//   e.g. "Top 10 · Total Damage · Season 2 [TOTALDAMAGE]".
//   On refresh, we read existing chart titles, extract the tag,
//   and diff against the new selection to know what to add/remove.
function buildDashboard(dataSheetOrArray, season, selectedStats) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let dash = ss.getSheetByName('Dashboard');
  if (!dash) dash = ss.insertSheet('Dashboard');

  if (!selectedStats || selectedStats.length === 0) return;

  // Accept either a Sheet object or a pre-built array.
  // When called after overwriteDataWithSubmissions, we pass the Data sheet
  // directly so buildDashboard always reads the latest cell values.
  let data;
  if (Array.isArray(dataSheetOrArray)) {
    data = dataSheetOrArray;
  } else {
    const sheet   = dataSheetOrArray;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rawRows = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    data = rawRows.map(row => ({
      RANK:        row[0],
      PLAYERNAME:  row[1],
      TEAMNAME:    row[2],
      AVGSCORE:    row[3],
      AVGKILLS:    row[4],
      TOTALKILLS:  row[5],
      TOTALDAMAGE: row[6],
      BESTNSCORE:  row[7],
      EVENTS:      row[8]
    }));
  }

  const CHART_W   = 480;
  const CHART_H   = 320;
  const ROW_H     = 21;
  const SLOT_SIZE = 18;
  const DATA_COL  = 1;
  const CHART_COL = 4;
  const START_ROW = 1;

  // ── Step 1: Diff existing charts against new selection ──
  // Build a map of { statKey -> chart } for what's currently on the sheet.
  // The stat key is extracted from the "[STATKEY]" tag in the chart title.
  const existingCharts = {};
  dash.getCharts().forEach(function(chart) {
    const title = chart.getOptions().get('title') || '';
    const match = title.match(/\[([A-Z]+)\]$/);
    if (match) existingCharts[match[1]] = chart;
  });

  const existingKeys = Object.keys(existingCharts);
  const addKeys      = selectedStats.filter(k => !existingKeys.includes(k));
  const removeKeys   = existingKeys.filter(k => !selectedStats.includes(k));

  // ── Step 2: Handle removals ──
  // If anything was removed, wipe everything and do a full rebuild.
  // This keeps the layout clean — remaining charts slide up to fill gaps
  // rather than leaving empty slots. A full rebuild is the only way to
  // reposition existing charts since the API has no move operation.
  // If nothing was removed (pure addition), skip this and only add new charts.
  if (removeKeys.length > 0) {
    dash.clearContents();
    dash.clearFormats();
    dash.getCharts().forEach(c => dash.removeChart(c));
    // After clearing, every stat in selectedStats is effectively "new"
    addKeys.length = 0;
    selectedStats.forEach(k => addKeys.push(k));
  }

  // ── Step 3: Pre-set row heights for the full potential range ──
  const lastRow = START_ROW + 3 * SLOT_SIZE + 1;
  for (let r = START_ROW; r <= lastRow; r++) {
    dash.setRowHeight(r, ROW_H);
  }

  dash.setColumnWidth(3, 16);

  // ── Step 4: Always rewrite ALL data tables ──
  // Data tables are always rewritten regardless of addKeys/removeKeys.
  // This is what makes submission overrides appear on dashboard refresh —
  // the data in the Data sheet has changed, so the tables must be rewritten
  // even when the stat selection hasn't changed.
  // Only chart insertion (Step 5) is gated by addKeys.
  selectedStats.forEach(function(statKey, index) {
    const cfg = STAT_CONFIG[statKey];
    if (!cfg) return;

    const top10 = [...data]
      .sort((a, b) => parseFloat(b[cfg.field]) - parseFloat(a[cfg.field]))
      .slice(0, 10);

    const slotRow = START_ROW + index * SLOT_SIZE;

    dash.getRange(slotRow, DATA_COL, 1, 2).setValues([['Player', cfg.label]]);
    dash.getRange(slotRow, DATA_COL, 1, 2)
      .setBackground('#1a1a2e').setFontColor(cfg.color).setFontWeight('bold');

    const dataRows = top10.map(p => [p.PLAYERNAME, parseFloat(p[cfg.field])]);
    dash.getRange(slotRow + 1, DATA_COL, top10.length, 2).setValues(dataRows);
    dash.getRange(slotRow + 1, DATA_COL, top10.length, 2)
      .setBackground('#111111').setFontColor('#cccccc');
  });

  // Resize columns after all new data is written
  dash.autoResizeColumn(1);
  dash.autoResizeColumn(2);
  dash.setColumnWidth(1, dash.getColumnWidth(1) + 16);
  dash.setColumnWidth(2, dash.getColumnWidth(2) + 16);

  // ── Step 5: Insert charts only for newly added stats ──
  addKeys.forEach(function(statKey) {
    const index = selectedStats.indexOf(statKey);
    const cfg   = STAT_CONFIG[statKey];
    if (!cfg) return;

    const top10 = [...data]
      .sort((a, b) => parseFloat(b[cfg.field]) - parseFloat(a[cfg.field]))
      .slice(0, 10);

    const slotRow   = START_ROW + index * SLOT_SIZE;
    const dataRange = dash.getRange(slotRow, DATA_COL, top10.length + 1, 2);

    // Title includes a [STATKEY] tag so we can identify this chart on future refreshes
    const title = 'Top 10 · ' + cfg.label + ' · Season ' + season + ' [' + statKey + ']';

    const chartBuilder = dash.newChart()
      .addRange(dataRange)
      .setPosition(slotRow, CHART_COL, 0, 0)
      .setOption('title',           title)
      .setOption('titleTextStyle',  { color: cfg.color, bold: true, fontSize: 13 })
      .setOption('backgroundColor', { fill: '#1a1a1a' })
      .setOption('chartArea',       { left: '22%', top: '12%', width: '70%', height: '72%' })
      .setOption('legend',          { position: 'none' })
      .setOption('colors',          [cfg.color])
      .setOption('width',  CHART_W)
      .setOption('height', CHART_H);

    switch (cfg.chartType) {
      case 'AREA':
        chartBuilder
          .setChartType(Charts.ChartType.AREA)
          .setOption('hAxis', { textStyle: { color: '#bbb' }, slantedText: true, slantedTextAngle: 40, gridlines: { color: '#2a2a2a' } })
          .setOption('vAxis', { textStyle: { color: '#bbb' }, gridlines: { color: '#2a2a2a' } })
          .setOption('areaOpacity', 0.25)
          .setOption('lineWidth', 3)
          .setOption('pointSize', 5);
        break;
      case 'COLUMN':
        chartBuilder
          .setChartType(Charts.ChartType.COLUMN)
          .setOption('hAxis', { textStyle: { color: '#bbb' }, slantedText: true, slantedTextAngle: 40, gridlines: { color: '#2a2a2a' } })
          .setOption('vAxis', { textStyle: { color: '#bbb' }, gridlines: { color: '#2a2a2a' } })
          .setOption('bar',   { groupWidth: '68%' });
        break;
      case 'BAR':
      default:
        chartBuilder
          .setChartType(Charts.ChartType.BAR)
          .setOption('hAxis', { textStyle: { color: '#bbb' }, gridlines: { color: '#2a2a2a' } })
          .setOption('vAxis', { textStyle: { color: '#bbb' } })
          .setOption('bar',   { groupWidth: '68%' });
        break;
    }

    dash.insertChart(chartBuilder.build());
  });
}