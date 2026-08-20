
function getMonths() {
  var sheet = getSheet_(SHEET.MAIN, true);
  var values = sheet.getRange(MD.firstRow, MD.monthsCol, 12, 1).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    if (!isBlank_(values[i][0])) out.push(String(values[i][0]).trim());
  }
  return out.length === 12 ? out : MONTHS.slice();
}

/** [[name, currency], ...] */
function getAccounts() {
  var sheet = getSheet_(SHEET.MAIN, true);
  var values = sheet.getRange(MD.firstRow, MD.accountCol, 20, 2).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    if (isBlank_(values[i][0])) break;
    out.push([String(values[i][0]).trim(),
              String(values[i][1] || BASE_CURRENCY).trim()]);
  }
  return out.length ? out : ACCOUNTS.slice();
}

function getAccountNames() {
  return getAccounts().map(function (a) { return a[0]; });
}

function getIncomeCategories() {
  return readList_(MD.incomeCol, INCOME_CATEGORIES);
}

function getExpenseCategories() {
  return readList_(MD.expenseCol, EXPENSE_CATEGORIES);
}

function readList_(col, fallback) {
  var sheet = getSheet_(SHEET.MAIN, true);
  var values = sheet.getRange(MD.firstRow, col, 30, 1).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    if (isBlank_(values[i][0])) break;
    out.push(String(values[i][0]).trim());
  }
  return out.length ? out : fallback.slice();
}

/** The YEARS column (Q4:Q9) as numbers. */
function getYears() {
  var sheet = getSheet_(SHEET.MAIN, true);
  var values = sheet.getRange(MD.firstRow, MD.yearCol, MD.yearsMax + 10, 1)
                    .getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    if (isBlank_(values[i][0])) break;
    out.push(num_(values[i][0]));
  }
  return out.length ? out : [2026, 2027, 2028, 2029, 2030, 2031];
}

/** {RUB:1, EUR:<number or null>} — null means "not set yet". */
function getFxRates() {
  var sheet = getSheet_(SHEET.MAIN, true);
  var values = sheet.getRange(MD.firstRow, MD.fxCurCol, 10, 2).getValues();
  var out = {};
  for (var i = 0; i < values.length; i++) {
    var cur = String(values[i][0] || '').trim();
    if (!cur) break;
    var rate = values[i][1];
    out[cur] = (isBlank_(rate) || num_(rate) === 0) ? null : num_(rate);
  }
  return out;
}

// ---------------------------------------------------------------------------
// EVENTS register
// ---------------------------------------------------------------------------
/** [{id, event, edition, key, plan, fact}] in register order. */
function getEvents() {
  return readEventsFromSheet_(getSheet_(SHEET.MAIN, true));
}

function readEventsFromSheet_(sheet) {
  var values = sheet.getRange(MD.firstRow, MD.eventIdCol, MD.eventsMax, 3)
                    .getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var ev = String(values[i][1] || '').trim();
    var ed = String(values[i][2] || '').trim();
    if (!ev || !ed) continue;
    out.push({
      id: String(values[i][0] || '').trim(),
      event: ev,
      edition: ed,
      key: eventKey(ev, ed),
      plan: planSheetName(ev, ed),
      fact: factSheetName(ev, ed),
      row: MD.firstRow + i
    });
  }
  return out;
}

function eventExists(event, edition) {
  var wanted = eventKey(event, edition).toUpperCase();
  var all = getEvents();
  for (var i = 0; i < all.length; i++) {
    if (all[i].key.toUpperCase() === wanted) return true;
  }
  return false;
}

function nextEventId_() {
  var all = getEvents();
  var max = 0;
  for (var i = 0; i < all.length; i++) {
    var m = /^E(\d+)$/.exec(all[i].id);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  var n = String(max + 1);
  while (n.length < 3) n = '0' + n;
  return 'E' + n;
}

/**
 * Appends one event to 'Main Data' → EVENTS. Only the three register cells are
 * written; no formatting is applied, so the row keeps whatever styling your
 * sheet already has.
 */
function updateMainDataEvents(event, edition) {
  var sheet = getSheet_(SHEET.MAIN, true);
  var all = getEvents();
  if (all.length >= MD.eventsMax) {
    fail_('The events register is full (' + MD.eventsMax + ' events).\n' +
          'Raise MD.eventsMax in Config.gs if you really need more.');
  }
  // first genuinely empty row in the register
  var values = sheet.getRange(MD.firstRow, MD.eventIdCol, MD.eventsMax, 3)
                    .getValues();
  var target = MD.firstRow + values.length;
  for (var i = 0; i < values.length; i++) {
    if (isBlank_(values[i][1]) && isBlank_(values[i][2])) {
      target = MD.firstRow + i;
      break;
    }
  }
  var record = {
    id: nextEventId_(),
    event: event,
    edition: edition,
    key: eventKey(event, edition),
    plan: planSheetName(event, edition),
    fact: factSheetName(event, edition),
    row: target
  };
  sheet.getRange(target, MD.eventIdCol, 1, 3)
       .setValues([[record.id, record.event, record.edition]]);
  return record;
}

function clearEventRow_(row) {
  var sheet = getSheet_(SHEET.MAIN, false);
  if (sheet) sheet.getRange(row, MD.eventIdCol, 1, 3).clearContent();
}
