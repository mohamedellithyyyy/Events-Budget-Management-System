function EwaError(message) {
  this.name = 'EwaError';
  this.message = message;
}
EwaError.prototype = Object.create(Error.prototype);

function fail_(message) {
  throw new EwaError(message);
}

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/** Exact name first, then a forgiving match (case / spacing / stray symbols). */
function getSheet_(name, required) {
  var book = ss_();
  var sheet = book.getSheetByName(name);
  if (sheet) return sheet;

  var wanted = normalizeName_(name);
  var all = book.getSheets();
  for (var i = 0; i < all.length; i++) {
    if (normalizeName_(all[i].getName()) === wanted) return all[i];
  }
  if (required) {
    fail_('The sheet "' + name + '" is missing.\n\n' +
          'It is one of the system sheets. Restore it (or rename the tab back) ' +
          'and try again.');
  }
  return null;
}

function normalizeName_(name) {
  return String(name)
    .replace(/[☀-➿️‍⬀-⯿]/g, '')
    .replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function colLetter_(index) {
  var s = '';
  while (index > 0) {
    var m = (index - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    index = Math.floor((index - m - 1) / 26);
  }
  return s;
}

function a1_(row, col) {
  return colLetter_(col) + row;
}

/** Absolute single-column range, e.g. $Y$4:$Y$483 */
function colRange_(col, firstRow, lastRow) {
  var c = '$' + colLetter_(col) + '$';
  return c + firstRow + ':' + c + lastRow;
}

/** Quotes a sheet name for a formula (apostrophes doubled). */
function q_(sheetName) {
  return "'" + String(sheetName).replace(/'/g, "''") + "'";
}

var MDQ = null;
function mdq_() {
  if (!MDQ) MDQ = q_(SHEET.MAIN);
  return MDQ;
}

// ---------------------------------------------------------------------------
// Sheet naming
// ---------------------------------------------------------------------------
function planSheetName(event, edition) {
  return budgetSheetName_(PLAN_PREFIX, event, edition);
}

function factSheetName(event, edition) {
  return budgetSheetName_(FACT_PREFIX, event, edition);
}

/**
 * "PLAN <Event> Budget | <Edition>", degraded in two steps if it would exceed
 * SHEET_NAME_LIMIT. The edition is never dropped — it is what makes an event
 * unique.
 */
function budgetSheetName_(prefix, event, edition) {
  var name = prefix + event + ' Budget | ' + edition;
  if (name.length <= SHEET_NAME_LIMIT) return name;

  name = prefix + event + ' | ' + edition;
  if (name.length <= SHEET_NAME_LIMIT) return name;

  var tail = ' | ' + edition;
  var keep = SHEET_NAME_LIMIT - prefix.length - tail.length - 1;
  return prefix + event.substring(0, Math.max(keep, 1)) + '…' + tail;
}

function eventKey(event, edition) {
  return event + ' | ' + edition;
}

// ---------------------------------------------------------------------------
// Messages
// ---------------------------------------------------------------------------
function toast_(message, title) {
  try { ss_().toast(message, title || 'National EwA', 6); } catch (e) {}
}

function alert_(title, message) {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (e) {
    toast_(message, title);
  }
}

/** Turns any failure into a readable dialog instead of a red stack trace. */
function guard_(title, fn) {
  try {
    return fn();
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (!(e && e.name === 'EwaError')) {
      msg = 'Something went wrong.\n\n' + msg;
    }
    alert_(title, msg);
    return null;
  }
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
function isBlank_(v) {
  return v === null || v === undefined || String(v).trim() === '';
}

function num_(v) {
  var n = Number(v);
  return isNaN(n) ? 0 : n;
}

function ensureColumns_(sheet, count) {
  if (sheet.getMaxColumns() < count) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), count - sheet.getMaxColumns());
  }
}

function ensureRows_(sheet, count) {
  if (sheet.getMaxRows() < count) {
    sheet.insertRowsAfter(sheet.getMaxRows(), count - sheet.getMaxRows());
  }
}

/**
 * Copies a template sheet and renames it. copyTo() carries every bit of
 * formatting, column width, row height, merge, validation and conditional
 * format across — which is exactly why the script never redraws your design.
 */
function copyTemplate_(templateName, newName) {
  var tpl = getSheet_(templateName, true);
  var copy = tpl.copyTo(ss_());
  copy.setName(newName);
  copy.showSheet();
  return copy;
}

function removeProtections_(sheet) {
  var types = [SpreadsheetApp.ProtectionType.RANGE,
               SpreadsheetApp.ProtectionType.SHEET];
  for (var t = 0; t < types.length; t++) {
    var list = sheet.getProtections(types[t]);
    for (var i = 0; i < list.length; i++) {
      try { if (list[i].canEdit()) list[i].remove(); } catch (e) {}
    }
  }
}
