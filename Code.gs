/**
 * Twilight Camp — June 2028 (100% Self-Contained Google Apps Script Web App)
 *
 * Database:
 * Uses the bound Google Spreadsheet automatically (tab: "CampProgress") so
 * every camper's progress follows their Google account across any computer.
 * If created as a standalone script, it auto-creates a single spreadsheet and
 * stores its ID in Script Properties ("CAMP_SHEET_ID").
 *
 * Setup:
 * 1. Create a Google Sheet (optional — recommended for easy viewing).
 * 2. Open Extensions -> Apps Script.
 * 3. Paste this file into Code.gs.
 * 4. Create HTML file "index" and paste index.html.
 * 5. Create HTML file "construction" and paste construction.html.
 * 6. Deploy -> New deployment -> Web app
 *    - Execute as: Me (so everyone writes to the sheet cleanly)
 *    - Who has access: Anyone within your organization
 *
 * Lock Schedule:
 * Switches automatically to construction.html right after June 30, 2028 (EDT).
 * Append ?preview=construction to the deployed URL anytime to preview the lock screen.
 */

var LOCK_AT_ISO = '2028-07-01T00:00:00-04:00';
var SHEET_NAME = 'CampProgress';
var SCRIPT_PROP_SHEET_ID = 'CAMP_SHEET_ID';

var HEADERS = [
  'email',
  'updatedAt',
  'firefliesTotal',
  'firefliesAmber',
  'firefliesMint',
  'firefliesGold',
  'firefliesBlueMoon',
  'lifetimeFireflies',
  'badgesCount',
  'earnedBadges',
  'constellationsCount',
  'unlockedConstellations',
  'embersPoked',
  'smoresGolden',
  'smoresCharred',
  'caughtBlueMoon',
  'caughtShootingStar',
  'goldenStreak',
  'stateJson',
];

function isSeasonEnded_() {
  return new Date().getTime() >= new Date(LOCK_AT_ISO).getTime();
}

function doGet(e) {
  var preview = e && e.parameter && String(e.parameter.preview || '').toLowerCase();
  var showConstruction = preview === 'construction' || isSeasonEnded_();
  var fileName = showConstruction ? 'construction' : 'index';
  var title = showConstruction
    ? 'Twilight Camp — See You Next Season'
    : 'Twilight Camp — June 2028';

  return HtmlService.createHtmlOutputFromFile(fileName)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getCamperEmail_() {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    email = '';
  }
  if (!email) {
    try {
      email = Session.getEffectiveUser().getEmail() || '';
    } catch (err2) {
      email = '';
    }
  }
  return String(email || 'anonymous').trim().toLowerCase();
}

function getOrCreateSpreadsheet_() {
  var active = null;
  try {
    active = SpreadsheetApp.getActiveSpreadsheet();
  } catch (err) {
    active = null;
  }
  if (active) return active;

  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(SCRIPT_PROP_SHEET_ID);
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (err2) {
      // Fall through and create a fresh spreadsheet
    }
  }

  var created = SpreadsheetApp.create('Twilight Camp — Progress DB');
  props.setProperty(SCRIPT_PROP_SHEET_ID, created.getId());
  return created;
}

function getOrCreateSheet_() {
  var ss = getOrCreateSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function findUserRowIndex_(sheet, email) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var emails = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < emails.length; i++) {
    if (String(emails[i][0] || '').trim().toLowerCase() === email) {
      return i + 2; // 1-indexed sheet row
    }
  }
  return -1;
}

function buildRow_(email, state) {
  var safe = state || {};
  var ff = safe.fireflies || {};
  var badges = Array.isArray(safe.earnedBadges) ? safe.earnedBadges : [];
  var constellations = Array.isArray(safe.unlockedConstellations)
    ? safe.unlockedConstellations
    : [];
  var treats = Array.isArray(safe.toastedMarshmallows) ? safe.toastedMarshmallows : [];

  var smoresGolden = 0;
  var smoresCharred = 0;
  for (var i = 0; i < treats.length; i++) {
    var t = treats[i];
    if (!t || !t.name || String(t.name).toLowerCase().indexOf("s'more") === -1) continue;
    if (t.level === 'charred') smoresCharred++;
    else smoresGolden++;
  }

  return [
    email,
    new Date().toISOString(),
    Number(ff.total || 0),
    Number(ff.amber || 0),
    Number(ff.mint || 0),
    Number(ff.gold || 0),
    Number(ff.blueMoon || 0),
    Number(safe.lifetimeFireflies || 0),
    badges.length,
    badges.join(', '),
    constellations.length,
    constellations.join(', '),
    Number(safe.embersPoked || 0),
    smoresGolden,
    smoresCharred,
    Boolean(safe.caughtBlueMoon),
    Boolean(safe.caughtShootingStar),
    Number(safe.goldenStreak || 0),
    JSON.stringify(safe),
  ];
}

/**
 * Called by the web app on load to hydrate the signed-in user's campsite progress.
 */
function loadUserProgress() {
  var email = getCamperEmail_();
  var sheet = getOrCreateSheet_();
  var rowIndex = findUserRowIndex_(sheet, email);
  if (rowIndex === -1) {
    return { email: email, state: null, updatedAt: null, storage: 'sheet' };
  }

  var row = sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0];
  var updatedAt = row[1] || null;
  var rawJson = row[HEADERS.length - 1];
  var parsed = null;
  if (rawJson) {
    try {
      parsed = JSON.parse(String(rawJson));
    } catch (err) {
      parsed = null;
    }
  }
  return { email: email, state: parsed, updatedAt: updatedAt, storage: 'sheet' };
}

/**
 * Called automatically (debounced) whenever a camper makes progress.
 */
function saveUserProgress(state) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var email = getCamperEmail_();
    var sheet = getOrCreateSheet_();
    var rowIndex = findUserRowIndex_(sheet, email);
    var values = buildRow_(email, state);
    if (rowIndex === -1) {
      sheet.appendRow(values);
    } else {
      sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([values]);
    }
    SpreadsheetApp.flush();
    return { ok: true, email: email, updatedAt: values[1] };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Called when a camper clicks "Start fresh" in the Camp Journal.
 */
function resetUserProgress() {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var email = getCamperEmail_();
    var sheet = getOrCreateSheet_();
    var rowIndex = findUserRowIndex_(sheet, email);
    if (rowIndex !== -1) {
      sheet.deleteRow(rowIndex);
      SpreadsheetApp.flush();
    }
    return { ok: true, email: email };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Optional admin helper to inspect campsite totals directly from the Apps Script editor.
 */
function getCampStats() {
  var sheet = getOrCreateSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { campers: 0, totalFireflies: 0, totalSmores: 0, totalEmbersPoked: 0 };
  }
  var rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  var totalFireflies = 0;
  var totalSmores = 0;
  var totalEmbersPoked = 0;
  for (var i = 0; i < rows.length; i++) {
    totalFireflies += Number(rows[i][7] || 0);
    totalSmores += Number(rows[i][13] || 0) + Number(rows[i][14] || 0);
    totalEmbersPoked += Number(rows[i][12] || 0);
  }
  return {
    campers: rows.length,
    totalFireflies: totalFireflies,
    totalSmores: totalSmores,
    totalEmbersPoked: totalEmbersPoked,
  };
}
