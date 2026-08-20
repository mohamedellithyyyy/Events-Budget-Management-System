var MENU_TITLE = 'EwA Tools';

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.deleteMenu(MENU_TITLE)
    .addItem('Create Event', 'createEvent')
    .addItem("Clear Form Event",'resetCreateEventForm')
    .addItem('Refresh Dashboard', 'menuRefreshDashboard')
    .addSeparator()
    .addItem('Clear filters on this FACT sheet', 'clearFactFilter')
    .addItem('Re-apply filter on this FACT sheet', 'menuApplyFactFilter')
    .addSeparator()
    .addItem('Protect System Sheets', 'protectSystemSheets')
    .addItem('Unprotect System Sheets', 'unprotectSystemSheets')
    .addSeparator()
    .addSubMenu(ui.createMenu('⚙️ System Setup')
      .addItem('Run setup (first time / after editing the templates)', 'systemSetup')
      .addItem('Check system health', 'checkSystemHealth')
      .addItem('Repair the open PLAN/FACT sheet', 'repairActiveEventSheet'))
    .addToUi();
}

function menuRefreshDashboard() {
  guard_('Refresh Dashboard', function () { return refreshDashboard(false); });
}

function menuApplyFactFilter() {
  guard_('Apply Fact filter', function () {
    var sheet = SpreadsheetApp.getActiveSheet();
    if (!isFactSheet_(sheet)) fail_('Open a FACT sheet first, then run this again.');
    var hidden = applyFactFilter(sheet);
    toast_(hidden + ' row(s) hidden by the current filter.', 'Fact');
    return hidden;
  });
}

/** Central onEdit dispatcher (installed by systemSetup as an installable trigger). */
function onEditHandler(e) {
  if (!e || !e.range) return;
  try {
    var sheet = e.range.getSheet();
    var name = normalizeName_(sheet.getName());
    if (name === normalizeName_(SHEET.CREATE)) {
      handleCreateEventEdit_(e, sheet);
      return;
    }
    if (name.indexOf('FACT ') === 0) {
      handleFactEdit_(e, sheet);
      return;
    }
  } catch (err) {
    var msg = (err && err.message) ? err.message : String(err);
    try { alert_('National EwA', msg); } catch (e2) { toast_(msg, 'National EwA'); }
  }
}

// ===========================================================================
// SETUP
// ===========================================================================
/**
 * Wires the workbook up. Run once after adding the script, and again any time
 * you change the 'Plan Design' / 'Fact design' templates or add a year to
 * Main Data.
 *
 * It writes formulas and dropdowns only — it never redraws your design, and it
 * never touches a PLAN or FACT sheet that already exists (use Repair for that).
 */
function systemSetup() {
  return guard_('System Setup', function () {
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(30000)) {
      fail_('Another action is still running. Wait a few seconds and try again.');
    }
    try {
      getSheet_(SHEET.MAIN, true);
      writePlanFormulas(getSheet_(SHEET.PLAN_TPL, true));
      var factTpl = getSheet_(SHEET.FACT_TPL, true);
      writeFactFormulas(factTpl);
      applyFactDropdowns(factTpl);
      applyFactConditionalFormatting_(factTpl);
      resetFactFilters(factTpl);
      prepareCreateEventSheet();
      writeDashboardFormulas();
      installOnEditTrigger_();
      refreshDashboard(true);

      var events = getEvents();
      alert_('System Setup',
             '✅  The workbook is wired up.\n\n' +
             '• Dashboard formulas + hidden engine written\n' +
             '• Plan / Fact templates ready\n' +
             '• Create Event form ready (year dropdown + run checkbox)\n' +
             '• onEdit trigger installed\n' +
             '• ' + events.length + ' event(s) connected\n\n' +
             'Your layout, colours, widths and heights were not touched.');
      return true;
    } finally {
      lock.releaseLock();
    }
  });
}

function installOnEditTrigger_() {
  var existing = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === 'onEditHandler') {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }
  ScriptApp.newTrigger('onEditHandler').forSpreadsheet(ss_()).onEdit().create();
}

// ===========================================================================
// PROTECTION
// ===========================================================================
function protectSystemSheets() {
  return guard_('Protect System Sheets', function () {
    var main = getSheet_(SHEET.MAIN, true);
    removeProtections_(main);
    var mp = main.protect().setDescription('EwA — Main Data is a system reference');
    mp.setUnprotectedRanges([main.getRange(a1_(5, MD.fxRateCol))]);  // EUR rate
    try {
      mp.removeEditors(mp.getEditors());
      mp.addEditor(Session.getEffectiveUser());
    } catch (e) {}

    applyDashboardProtection_();

    var events = getEvents();
    for (var i = 0; i < events.length; i++) {
      var p = getSheet_(events[i].plan, false);
      var f = getSheet_(events[i].fact, false);
      if (p) applyPlanProtection_(p);
      if (f) applyFactProtection_(f);
    }
    alert_('Protect System Sheets',
           '✅  Protection applied.\n\n' +
           '• Main Data — locked except the EUR→RUB rate cell\n' +
           '• Dashboard — locked except the three filters\n' +
           '• PLAN / FACT — still fully editable; only their calculated cells ' +
           'warn before being overwritten');
    return true;
  });
}

function unprotectSystemSheets() {
  return guard_('Unprotect System Sheets', function () {
    var names = [SHEET.MAIN, SHEET.DASH, SHEET.CREATE, SHEET.PLAN_TPL,
                 SHEET.FACT_TPL];
    var events = getEvents();
    for (var i = 0; i < events.length; i++) {
      names.push(events[i].plan);
      names.push(events[i].fact);
    }
    for (var n = 0; n < names.length; n++) {
      var sheet = getSheet_(names[n], false);
      if (sheet) removeProtections_(sheet);
    }
    alert_('Unprotect System Sheets', 'Protection removed from every system sheet.');
    return true;
  });
}

// ===========================================================================
// HEALTH CHECK / REPAIR
// ===========================================================================
function checkSystemHealth() {
  return guard_('Check system health', function () {
    var lines = [];
    var ok = function (t) { lines.push('✅  ' + t); };
    var bad = function (t) { lines.push('❌  ' + t); };
    var warn = function (t) { lines.push('⚠️  ' + t); };

    [SHEET.DASH, SHEET.CREATE, SHEET.MAIN, SHEET.PLAN_TPL, SHEET.FACT_TPL]
      .forEach(function (n) {
        getSheet_(n, false) ? ok(n + ' exists') : bad(n + ' is MISSING');
      });

    ok(getMonths().length + ' months, ' + getAccounts().length + ' accounts');
    ok(getIncomeCategories().length + ' income and ' +
       getExpenseCategories().length + ' expense categories');
    ok('years: ' + getYears().join(', '));

    var fx = getFxRates();
    for (var cur in fx) {
      if (cur === BASE_CURRENCY) continue;
      if (fx[cur] === null) {
        warn(cur + '→RUB rate is not set (Main Data O5) — ' + cur +
             ' transactions stay blank in the ₽ column and are excluded');
      } else {
        ok(cur + '→RUB = ' + fx[cur]);
      }
    }

    var events = getEvents();
    ok(events.length + ' event(s) registered');
    for (var i = 0; i < events.length; i++) {
      var p = getSheet_(events[i].plan, false);
      var f = getSheet_(events[i].fact, false);
      if (p && f) {
        var yr = p.getRange(PL.yearCell).getValue();
        (isBlank_(yr) ? warn(events[i].key + ' — PLAN + FACT present, but YEAR ' +
                             '(Plan!' + PL.yearCell + ') is empty')
                      : ok(events[i].key + ' — PLAN + FACT present, year ' + yr));
      } else {
        bad(events[i].key + ' — ' + (!p ? 'PLAN missing ' : '') +
            (!f ? 'FACT missing' : ''));
      }
    }
    if (events.length > (DB.evLastRow - DB.evFirstRow + 1)) {
      warn('EVENT OVERVIEW shows ' + (DB.evLastRow - DB.evFirstRow + 1) +
           ' rows; you have ' + events.length + ' events');
    }

    var triggers = ScriptApp.getProjectTriggers().filter(function (t) {
      return t.getHandlerFunction() === 'onEditHandler';
    });
    triggers.length ? ok('onEdit trigger installed')
                    : warn('onEdit trigger missing — run System Setup');

    alert_('System health', lines.join('\n'));
    return lines;
  });
}

/**
 * Rewrites the calculated cells of the PLAN or FACT sheet that is open, without
 * losing anything typed: the plan grids and the transaction rows are left
 * exactly as they are.
 */
function repairActiveEventSheet() {
  return guard_('Repair sheet', function () {
    var sheet = SpreadsheetApp.getActiveSheet();
    var name = sheet.getName();
    var events = getEvents();
    for (var i = 0; i < events.length; i++) {
      if (events[i].plan === name) {
        writePlanFormulas(sheet);
        refreshDashboard(true);
        alert_('Repair sheet', 'PLAN formulas rewritten. Your budget numbers ' +
                               'were not touched.');
        return true;
      }
      if (events[i].fact === name) {
        writeFactFormulas(sheet);
        applyFactDropdowns(sheet);
        applyFactConditionalFormatting_(sheet);
        applyFactFilter(sheet);
        refreshDashboard(true);
        alert_('Repair sheet', 'FACT formulas, dropdowns and highlighting ' +
                               'rewritten. Your transactions were not touched.');
        return true;
      }
    }
    fail_('"' + name + '" is not a registered PLAN or FACT sheet.\n\n' +
          'Open the sheet you want to repair first.');
  });
}
