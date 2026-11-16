/**
 * Mardi Gras Lounge & 8-Day Countdown Web App
 * Google Apps Script Entry Point (Code.gs)
 *
 * Connected Sheets:
 * - Sheet 2: "High Score" (Leaderboard rankings & scores)
 * - Sheet 3: "Mask Gallery" (Haute couture masquerade mask archive)
 */

function doGet(e) {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('New Orleans Mardi Gras Lounge')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput('<h3>Error loading Mardi Gras Lounge: ' + err.toString() + '</h3>');
  }
}

// Helper to get or auto-create a named sheet with formatted headers
function getOrCreateSheet(sheetName, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#581c87').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

// ==========================================
// GOOGLE ACCOUNT & SHEET 2 PROGRESS SYNC
// ==========================================
var HIGH_SCORE_SHEET_NAME = 'High Score';
var HIGH_SCORE_HEADERS = [
  'Timestamp',
  'Player Name',
  'Google Account',
  'Doubloons',
  'Beads',
  'Games Completed',
  'Completed Days'
];

/**
 * Safely retrieves the active user's Google email (e.g. reathb@google.com)
 */
function getCurrentUserEmail() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

/**
 * Loads the player's saved progress from Sheet 2 matching their Google Account email!
 * Automatically restores all their beads & progress across multiple computers.
 */
function loadPlayerProgressFromSheet() {
  var userEmail = getCurrentUserEmail();
  try {
    var sheet = getOrCreateSheet(HIGH_SCORE_SHEET_NAME, HIGH_SCORE_HEADERS);
    var data = sheet.getDataRange().getValues();
    if (userEmail && data.length > 1) {
      for (var i = 1; i < data.length; i++) {
        var rowEmail = String(data[i][2] || '').trim().toLowerCase();
        if (rowEmail === userEmail.toLowerCase()) {
          var completedDays = [];
          try {
            var rawDays = data[i][6];
            completedDays = rawDays ? JSON.parse(rawDays) : [];
          } catch (e) {}

          return {
            found: true,
            email: userEmail,
            playerName: String(data[i][1] || ''),
            doubloons: parseInt(data[i][3], 10) || 0,
            beads: parseInt(data[i][4], 10) || 0,
            completedDays: completedDays
          };
        }
      }
    }
  } catch (err) {
    Logger.log('Error reading Sheet 2 player progress: ' + err);
  }

  return {
    found: false,
    email: userEmail
  };
}

/**
 * Saves or updates player score & progress in Sheet 2, tagged with their Google Account email
 */
function savePlayerProgressToSheet(scoreData) {
  var userEmail = getCurrentUserEmail();
  try {
    var sheet = getOrCreateSheet(HIGH_SCORE_SHEET_NAME, HIGH_SCORE_HEADERS);
    var data = sheet.getDataRange().getValues();
    var existingRowIdx = -1;

    var playerName = scoreData.name || scoreData.playerName || 'Carnival Guest';
    var doubloons = parseInt(scoreData.doubloons, 10) || 0;
    var beads = parseInt(scoreData.beads, 10) || 0;
    var completedDays = Array.isArray(scoreData.completedDays) ? scoreData.completedDays : [];
    var daysJson = JSON.stringify(completedDays);

    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][2] || '').trim().toLowerCase();
      var rowName = String(data[i][1] || '').trim();
      if ((userEmail && rowEmail === userEmail.toLowerCase()) || (!userEmail && rowName === playerName)) {
        existingRowIdx = i + 1;
        break;
      }
    }

    var timeZone = Session.getScriptTimeZone() || 'America/New_York';
    var timestampStr = Utilities.formatDate(new Date(), timeZone, 'M/d/yyyy h:mm:ss a');

    var row = [
      timestampStr,
      playerName,
      userEmail,
      doubloons,
      beads,
      completedDays.length,
      daysJson
    ];

    if (existingRowIdx > 0) {
      sheet.getRange(existingRowIdx, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return { success: true, email: userEmail };
  } catch (err) {
    Logger.log('Error saving player progress to Sheet 2: ' + err);
    return { success: false, error: err.toString() };
  }
}

// Backward compatible high score reader for leaderboard view
function getHighScoresFromSheet() {
  try {
    var sheet = getOrCreateSheet(HIGH_SCORE_SHEET_NAME, HIGH_SCORE_HEADERS);
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    return data.slice(1);
  } catch (err) {
    Logger.log('Error reading High Score sheet: ' + err);
    return [];
  }
}

// ==========================================
// SHEET 3: MASK GALLERY
// Columns: ID | Timestamp | Mask Name | Designer | Silhouette | Fabric/Color | Plumage | Has Gems | Has Bead Fringe | Beads Tossed
// ==========================================
var MASK_GALLERY_SHEET_NAME = 'Mask Gallery';
var MASK_GALLERY_HEADERS = [
  'Mask ID',
  'Date Created',
  'Mask Name',
  'Designer Name',
  'Silhouette',
  'Fabric / Color',
  'Plumage',
  'Has Gems',
  'Has Bead Fringe',
  'Beads Tossed'
];

function getMaskGalleryFromSheet() {
  try {
    var sheet = getOrCreateSheet(MASK_GALLERY_SHEET_NAME, MASK_GALLERY_HEADERS);
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    return data.slice(1);
  } catch (err) {
    Logger.log('Error reading Mask Gallery sheet: ' + err);
    return [];
  }
}

function saveMaskToSheet(maskRow) {
  try {
    var sheet = getOrCreateSheet(MASK_GALLERY_SHEET_NAME, MASK_GALLERY_HEADERS);
    sheet.appendRow(maskRow);
    return { success: true };
  } catch (err) {
    Logger.log('Error saving mask to sheet: ' + err);
    return { success: false, error: err.toString() };
  }
}

function incrementMaskBeads(maskId) {
  try {
    var sheet = getOrCreateSheet(MASK_GALLERY_SHEET_NAME, MASK_GALLERY_HEADERS);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === maskId) {
        var currentVotes = parseInt(data[i][9], 10) || 0;
        sheet.getRange(i + 1, 10).setValue(currentVotes + 1);
        return { success: true, newCount: currentVotes + 1 };
      }
    }
    return { success: false, message: 'Mask not found' };
  } catch (err) {
    Logger.log('Error incrementing mask beads: ' + err);
    return { success: false, error: err.toString() };
  }
}
