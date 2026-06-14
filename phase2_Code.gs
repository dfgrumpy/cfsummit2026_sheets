// ============================================================
// ITERATION 2: Adding a Sidebar
// Introduces the HTML Service. The custom menu now opens a
// sidebar instead of running the function directly. The sidebar
// has a button that calls loadLeaderboardData() via
// google.script.run — the bridge between browser and server.
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🎮 Leaderboard')
    .addItem('Open Sidebar', 'showSidebar')
    .addToUi();
}

// Loads the HTML file and displays it as a sidebar panel.
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Apex Leaderboard')
    .setWidth(280);
  SpreadsheetApp.getUi().showSidebar(html);
}

// Called by the sidebar via google.script.run.
// Returns a result object so the sidebar can update its UI.
function loadLeaderboardData() {
  const API_URL = '{API_URL_GOES_HERE}';

  try {
    // --- Fetch and parse ---
    const response = UrlFetchApp.fetch(API_URL);
    const data = JSON.parse(response.getContentText());

    // --- Clear and write headers ---
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.clearContents();
    sheet.clearFormats();

    const headers = [
      'Rank', 'Player Name', 'Team Name', 'Avg Score',
      'Avg Kills', 'Total Kills', 'Total Damage', 'Best Score', 'Events'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1a1a2e')
      .setFontColor('#ffffff')
      .setFontWeight('bold');

    // --- Write data rows ---
    const rows = data.map(p => [
      p.RANK, p.PLAYERNAME, p.TEAMNAME, p.AVGSCORE,
      p.AVGKILLS, p.TOTALKILLS, p.TOTALDAMAGE, p.BESTNSCORE, p.EVENTS
    ]);
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    sheet.autoResizeColumns(1, headers.length);
    sheet.setFrozenRows(1);

    // Return a success result to the sidebar
    return { success: true, count: data.length };

  } catch (error) {
    // Return a failure result to the sidebar
    return { success: false, error: error.message };
  }
}
