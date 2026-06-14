// ============================================================
// ITERATION 1: The Bare Minimum
// Adds a custom menu to the sheet. When clicked, fetches JSON
// from the API and writes it directly into the active sheet.
// No sidebar, no HTML — just Apps Script doing the work.
// ============================================================

// Runs automatically when the spreadsheet is opened.
// Adds a custom "Leaderboard" menu to the toolbar.
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🎮 Player Leaderboard')
    .addItem('Load Season Data', 'loadLeaderboardData')
    .addToUi();
}

// Fetches JSON from the API and writes it to the active sheet.
function loadLeaderboardData() {
  const API_URL = '{API_URL_GOES_HERE}';

  // --- Step 1: Fetch the data ---
  const response = UrlFetchApp.fetch(API_URL);
  const data = JSON.parse(response.getContentText());

  // --- Step 2: Get the active sheet and clear it ---
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.clearContents();
  sheet.clearFormats();

  // --- Step 3: Write the header row ---
  const headers = [
    'Rank', 'Player Name', 'Team Name', 'Avg Score',
    'Avg Kills', 'Total Kills', 'Total Damage', 'Best Score', 'Events'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Style the header row
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#1a1a2e')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  // --- Step 4: Map each player object to a row array ---
  // data is an array of objects, e.g. { RANK: 1, PLAYERNAME: "...", ... }
  // We use .map() to transform it into a 2D array for setValues()
  const rows = data.map(player => [
    player.RANK,
    player.PLAYERNAME,
    player.TEAMNAME,
    player.AVGSCORE,
    player.AVGKILLS,
    player.TOTALKILLS,
    player.TOTALDAMAGE,
    player.BESTNSCORE,
    player.EVENTS
  ]);

  // --- Step 5: Write all rows in ONE call (batch write = fast) ---
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  // --- Step 6: Tidy up the sheet ---
  sheet.autoResizeColumns(1, headers.length);
  sheet.setFrozenRows(1);

  // Show a confirmation popup
  SpreadsheetApp.getUi().alert('✅ Done! Loaded ' + data.length + ' players.');
}
