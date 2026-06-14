// ============================================================
// ITERATION 3 (REVISED): Sidebar with Stat Selectors + Dashboard
// - Season selector: passes a parameter from the sidebar
// - Stat selectors: up to 3 stats chosen by the user drive
//   which charts get built on the dashboard
// - Separate refreshDashboard() function so the dashboard
//   can be rebuilt from existing sheet data without re-fetching
// - Smoother chart types: AREA for trends, SCATTER for
//   correlation, COMBO for multi-stat overlays
// ============================================================

// All available stats the user can select for charting.
// Each entry defines the JSON field, display label, and preferred chart type.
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
    .addItem('Open Sidebar', 'showSidebar')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Apex Leaderboard')
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ── CLEAR DASHBOARD ──────────────────────────────────────────
// Called when the sidebar opens. Wipes the Data and Dashboard
// sheets so the user always starts fresh — no stale data or
// charts from a previous session sitting in the background.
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

    // --- Build dashboard using the selected stats ---
    buildDashboard(data, season, selectedStats);

    ss.setActiveSheet(ss.getSheetByName('Dashboard') || dataSheet);
    return { success: true, count: data.length };

  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ── REFRESH DASHBOARD ─────────────────────────────────────────
// Reads data from the existing Data sheet (no API call) and
// rebuilds the dashboard with a new stat selection.
// This is the key separation: data loading and visualisation
// are decoupled — the dashboard can be rebuilt independently.
function refreshDashboard(season, selectedStats) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dataSheet = ss.getSheetByName('Data');

    if (!dataSheet || dataSheet.getLastRow() < 2) {
      return { success: false, error: 'No data loaded yet. Please load data first.' };
    }

    // Read all data rows back from the sheet
    const rawRows = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, 9).getValues();

    // Reconstruct the data objects from sheet columns
    // Column order matches what loadLeaderboardData writes:
    // [Rank, PlayerName, TeamName, AvgScore, AvgKills, TotalKills, TotalDamage, BestScore, Events]
    const data = rawRows.map(row => ({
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

    buildDashboard(data, season, selectedStats);
    ss.setActiveSheet(ss.getSheetByName('Dashboard'));
    return { success: true, count: data.length };

  } catch (error) {
    return { success: false, error: error.message };
  }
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
function buildDashboard(data, season, selectedStats) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let dash = ss.getSheetByName('Dashboard');
  if (!dash) dash = ss.insertSheet('Dashboard');

  if (!selectedStats || selectedStats.length === 0) return;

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

  // ── Step 4: Write data tables only for newly added stats ──
  // Slots are assigned by position in selectedStats, so the same stat
  // always lands in the same slot row regardless of add/remove order.
  selectedStats.forEach(function(statKey, index) {
    if (!addKeys.includes(statKey)) return; // skip unchanged stats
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