function hCol_(col) { return colRange_(col, DB.hFirstRow, H_LAST_ROW); }
function mCol_(col) { return colRange_(col, DB.hFirstRow, M_LAST_ROW); }

/** SUMIFS over the engine honouring the EVENT + MONTH filters. */
function dbSumifs_(sumCol, monthCrit) {
  return 'SUMIFS(' + hCol_(sumCol) + ',' + hCol_(H.key) + ',' + CRIT.event +
         ',' + hCol_(H.month) + ',' + (monthCrit || CRIT.month) + ')';
}

/** SUMIFS cumulative from January up to the selected month. */
function dbSumifsCum_(sumCol) {
  return 'SUMIFS(' + hCol_(sumCol) + ',' + hCol_(H.key) + ',' + CRIT.event +
         ',' + hCol_(H.midx) + ',"<="&' + CRIT.midx + ')';
}

// ===========================================================================
// Visible formulas — written once, then never touched again
// ===========================================================================
/**
 * Writes every calculated cell on your dashboard. Safe to re-run: it only ever
 * sets formulas and the handful of number formats the metrics need.
 */
function writeDashboardFormulas() {
  var sheet = getSheet_(SHEET.DASH, true);
  ensureColumns_(sheet, H_LAST_COL);
  ensureRows_(sheet, Math.max(H_LAST_ROW, DB.evLastRow + 1));

  // ---- criteria cells ------------------------------------------------------
  sheet.getRange('R1').setValue(
    'HIDDEN ENGINE — do not edit (rebuilt by Refresh Dashboard)');
  sheet.getRange('S1').setFormula(
    '=IF($' + DB.filterEvent + '="' + ALL_EVENTS + '","*",$' + DB.filterEvent + ')');
  sheet.getRange('T1').setFormula(
    '=IF($' + DB.filterMonth + '="' + ALL_MONTHS + '","*",$' + DB.filterMonth + ')');
  sheet.getRange('U1').setFormula(
    '=IF($' + DB.filterMonth + '="' + ALL_MONTHS + '",12,IFERROR(MATCH($' +
    DB.filterMonth + ',' + mdq_() + '!' + MD.monthsRange + ',0),12))');
  sheet.getRange('V1').setFormula(
    '=IF($' + DB.filterYear + '="' + ALL_YEARS + '","*",TEXT($' +
    DB.filterYear + ',"0"))');
  sheet.getRange('W1').setFormula(
    '=IF($' + DB.filterYear + '="' + ALL_YEARS + '",DATE(1900,1,1),DATE($' +
    DB.filterYear + ',1,1))');
  sheet.getRange('X1').setFormula(
    '=IF($' + DB.filterYear + '="' + ALL_YEARS + '",DATE(2999,12,31),DATE($' +
    DB.filterYear + ',12,31))');
  sheet.getRange('W1:X1').setNumberFormat(FMT.date);

  writeEngineHeaders_(sheet);

  // ---- KPI cards -----------------------------------------------------------
  sheet.getRange(DB.kpiIncome).setFormula('=' + dbSumifs_(H.factInc));
  sheet.getRange(DB.kpiExpense).setFormula('=' + dbSumifs_(H.factExp));
  sheet.getRange(DB.kpiBalance).setFormula('=' + DB.kpiIncome + '-' + DB.kpiExpense);
  // ROI = (income − expense) / expense
  sheet.getRange(DB.kpiRoi).setFormula(
    '=IFERROR((' + DB.kpiIncome + '-' + DB.kpiExpense + ')/' + DB.kpiExpense + ',"")');
  sheet.getRange(DB.kpiRoi).setNumberFormat(FMT.pct);

  // ---- PLAN vs FACT --------------------------------------------------------
  var ri = DB.pvfIncomeRow, re = DB.pvfExpenseRow, rb = DB.pvfBalanceRow;
  sheet.getRange('C' + ri).setFormula('=' + dbSumifs_(H.planInc));
  sheet.getRange('D' + ri).setFormula('=' + dbSumifs_(H.factInc));
  sheet.getRange('E' + ri).setFormula('=D' + ri + '-C' + ri);
  sheet.getRange('F' + ri).setFormula('=IFERROR(E' + ri + '/C' + ri + ',"")');
  sheet.getRange('G' + ri).setFormula(
    '=IF(C' + ri + '=0,"—",IF(D' + ri + '>=C' + ri + ',"🟢 On target",IF(D' + ri +
    '>=0.9*C' + ri + ',"🟡 Watch","🔴 Behind plan")))');

  sheet.getRange('C' + re).setFormula('=' + dbSumifs_(H.planExp));
  sheet.getRange('D' + re).setFormula('=' + dbSumifs_(H.factExp));
  sheet.getRange('E' + re).setFormula('=C' + re + '-D' + re);
  sheet.getRange('F' + re).setFormula('=IFERROR(E' + re + '/C' + re + ',"")');
  sheet.getRange('G' + re).setFormula(
    '=IF(C' + re + '=0,"—",IF(D' + re + '<=C' + re + ',"🟢 Within budget",IF(D' +
    re + '<=1.05*C' + re + ',"🟡 Watch","🔴 Over budget")))');

  sheet.getRange('C' + rb).setFormula('=C' + ri + '-C' + re);
  sheet.getRange('D' + rb).setFormula('=D' + ri + '-D' + re);
  sheet.getRange('E' + rb).setFormula('=D' + rb + '-C' + rb);
  sheet.getRange('F' + rb).setFormula('=IFERROR(E' + rb + '/ABS(C' + rb + '),"")');
  sheet.getRange('G' + rb).setFormula(
    '=IF(D' + rb + '>=C' + rb + ',"🟢 Ahead of plan",IF(D' + rb +
    '>=0,"🟡 Positive, below plan","🔴 Negative"))');
  // the VARIANCE column holds ₽, not a percentage
  sheet.getRange('E' + ri + ':E' + rb).setNumberFormat(FMT.rub);

  // ---- opening / closing balance ------------------------------------------
  var br = DB.balRow;
  sheet.getRange('B' + br).setFormula(
    '=SUMIFS(' + mCol_(H.mOpening) + ',' + mCol_(H.mKey) + ',' + CRIT.event +
    ',' + mCol_(H.mYear) + ',' + CRIT.year + ')');
  sheet.getRange('C' + br).setFormula('=' + dbSumifsCum_(H.factInc));
  sheet.getRange('D' + br).setFormula('=' + dbSumifsCum_(H.factExp));
  sheet.getRange('E' + br).setFormula('=B' + br + '+C' + br + '-D' + br);
  sheet.getRange('F' + br).setFormula('=' + dbSumifs_(H.transfers));

  // ---- breakdowns ----------------------------------------------------------
  dashBreakdown_(sheet, DB.incFirstRow, DB.incLastRow, DB.incTotalRow,
                 H.planIncCat, H.factIncCat, true);
  dashBreakdown_(sheet, DB.expFirstRow, DB.expLastRow, DB.expTotalRow,
                 H.planExpCat, H.factExpCat, false);

  writeEventOverview_(sheet);
  return sheet;
}

function dashBreakdown_(sheet, firstRow, lastRow, totalRow, planBase, factBase,
                        isIncome) {
  var n = lastRow - firstRow + 1;
  var plan = [], fact = [], varc = [], share = [];
  for (var i = 0; i < n; i++) {
    var r = firstRow + i;
    plan.push(['=' + dbSumifs_(planBase + i)]);
    fact.push(['=' + dbSumifs_(factBase + i)]);
    varc.push([isIncome ? '=D' + r + '-C' + r : '=C' + r + '-D' + r]);
    share.push(['=IFERROR(D' + r + '/$D$' + totalRow + ',"")']);
  }
  sheet.getRange(firstRow, 3, n, 1).setFormulas(plan);
  sheet.getRange(firstRow, 4, n, 1).setFormulas(fact);
  sheet.getRange(firstRow, 5, n, 1).setFormulas(varc);
  sheet.getRange(firstRow, 6, n, 1).setFormulas(share);
  sheet.getRange('C' + totalRow).setFormula('=SUM(C' + firstRow + ':C' + lastRow + ')');
  sheet.getRange('D' + totalRow).setFormula('=SUM(D' + firstRow + ':D' + lastRow + ')');
  sheet.getRange('E' + totalRow).setFormula('=SUM(E' + firstRow + ':E' + lastRow + ')');
  sheet.getRange('F' + totalRow).setFormula('=IF(D' + totalRow + '=0,"",1)');
}

/**
 * EVENT OVERVIEW — every event, always. Respects MONTH and YEAR, ignores the
 * EVENT filter on purpose: its whole job is the national comparison.
 */
function writeEventOverview_(sheet) {
  var off = DB.evFirstRow - 1;
  var n = DB.evLastRow - DB.evFirstRow + 1;
  var cols = {B: [], C: [], D: [], E: [], F: [], G: [], H: [], I: [], J: [], K: []};

  for (var i = 0; i < n; i++) {
    var r = DB.evFirstRow + i;
    var keyRef = 'INDEX(' + mCol_(H.mKey) + ',ROW()-' + off + ')';
    var pick = function (col) {
      return '=IFERROR(IF(INDEX(' + mCol_(col) + ',ROW()-' + off + ')="","",' +
             'INDEX(' + mCol_(col) + ',ROW()-' + off + ')),"")';
    };
    var agg = function (src) {
      return '=IF($B' + r + '="","",SUMIFS(' + hCol_(src) + ',' + hCol_(H.key) +
             ',' + keyRef + ',' + hCol_(H.month) + ',' + CRIT.month + '))';
    };
    cols.B.push([pick(H.mEvent)]);
    cols.C.push([pick(H.mEdition)]);
    cols.D.push([agg(H.planInc)]);
    cols.E.push([agg(H.factInc)]);
    cols.F.push([agg(H.planExp)]);
    cols.G.push([agg(H.factExp)]);
    cols.H.push(['=IF($B' + r + '="","",E' + r + '-G' + r + ')']);
    // ROI = (fact income − fact expense) / fact expense
    cols.I.push(['=IF($B' + r + '="","",IFERROR((E' + r + '-G' + r + ')/G' + r + ',""))']);
    // EFFECTIVENESS = average of income achievement and expense discipline,
    // counting only the halves that exist for the current filter.
    cols.J.push(['=IF($B' + r + '="","",IF(AND($D' + r + '<=0,OR($F' + r +
                 '<=0,$G' + r + '<=0)),"",IF(AND($D' + r + '>0,$F' + r +
                 '>0,$G' + r + '>0),($E' + r + '/$D' + r + '+$F' + r + '/$G' + r +
                 ')/2,IF($D' + r + '>0,$E' + r + '/$D' + r + ',$F' + r + '/$G' +
                 r + '))))']);
    cols.K.push(['=IF($B' + r + '="","",IF($F' + r + '=0,"— no plan",IF($G' + r +
                 '<=$F' + r + ',"🟢 Within budget",IF($G' + r + '<=1.05*$F' + r +
                 ',"🟡 Watch","🔴 Over budget"))))']);
  }
  var order = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'];
  for (var c = 0; c < order.length; c++) {
    sheet.getRange(DB.evFirstRow, 2 + c, n, 1).setFormulas(cols[order[c]]);
  }
  sheet.getRange(DB.evFirstRow, 8, n, 1).setNumberFormat(FMT.rub);   // BALANCE
  sheet.getRange(DB.evFirstRow, 9, n, 1).setNumberFormat(FMT.pct);   // ROI
  sheet.getRange(DB.evFirstRow, 10, n, 1).setNumberFormat(FMT.pct);  // EFFECTIVENESS
}

function writeEngineHeaders_(sheet) {
  var heads = [[H.key, 'EVENT KEY'], [H.month, 'MONTH'], [H.midx, 'MONTH IDX'],
               [H.year, 'EVENT YEAR'], [H.planInc, 'PLAN INCOME'],
               [H.planExp, 'PLAN EXPENSE'], [H.factInc, 'FACT INCOME'],
               [H.factExp, 'FACT EXPENSE'], [H.transfers, 'TRANSFERS'],
               [H.mKey, 'KEY'], [H.mEvent, 'EVENT'], [H.mEdition, 'EDITION'],
               [H.mOpening, 'OPENING'], [H.mYear, 'YEAR'],
               [H.mPlan, 'PLAN SHEET'], [H.mFact, 'FACT SHEET'],
               [H.mId, 'EVENT ID']];
  var inc = getIncomeCategories(), exp = getExpenseCategories();
  for (var i = 0; i < inc.length; i++) {
    heads.push([H.planIncCat + i, 'PLAN ' + inc[i]]);
    heads.push([H.factIncCat + i, 'FACT ' + inc[i]]);
  }
  for (var j = 0; j < exp.length; j++) {
    heads.push([H.planExpCat + j, 'PLAN ' + exp[j]]);
    heads.push([H.factExpCat + j, 'FACT ' + exp[j]]);
  }
  for (var k = 0; k < heads.length; k++) {
    sheet.getRange(DB.hHeaderRow, heads[k][0]).setValue(heads[k][1]);
  }
}

// ===========================================================================
// AUTOMATIC DISCOVERY
// ===========================================================================
/**
 * Rebuilds the hidden engine from 'Main Data' → EVENTS and refreshes the three
 * filter dropdowns. Run it after creating or deleting an event by hand.
 * It touches nothing you can see except a filter that pointed at a deleted
 * event.
 */
function refreshDashboard(quiet) {
  var sheet = getSheet_(SHEET.DASH, true);
  ensureColumns_(sheet, H_LAST_COL);
  ensureRows_(sheet, Math.max(H_LAST_ROW, DB.evLastRow + 1));

  var events = getEvents();
  var usable = [], missing = [];
  for (var i = 0; i < events.length; i++) {
    var p = getSheet_(events[i].plan, false);
    var f = getSheet_(events[i].fact, false);
    if (p && f) usable.push(events[i]); else missing.push(events[i].key);
  }
  if (usable.length > (DB.evLastRow - DB.evFirstRow + 1)) {
    toast_('EVENT OVERVIEW has room for ' + (DB.evLastRow - DB.evFirstRow + 1) +
           ' events; ' + usable.length + ' are registered. The extra ones are ' +
           'still counted in the KPIs.', 'Heads up');
  }

  writeEngineRows_(sheet, usable);
  writeMetaBlock_(sheet, usable);
  writeFilterLists_(sheet, usable);
  applyFilterValidation_(sheet, usable);
  sheet.hideColumns(H_FIRST_COL, H_LAST_COL - H_FIRST_COL + 1);

  if (!quiet) {
    var msg = 'Dashboard refreshed — ' + usable.length + ' event(s) connected.';
    if (missing.length) {
      alert_('Refresh Dashboard', msg +
             '\n\nRegistered in Main Data but missing their PLAN/FACT sheets:\n• ' +
             missing.join('\n• ') +
             '\n\nRecreate them with Create Event, or delete those rows from the ' +
             'EVENTS register.');
    } else {
      toast_(msg, 'Refresh Dashboard');
    }
  }
  return usable.length;
}

/** One row per (event × month) — the engine of the whole dashboard. */
function writeEngineRows_(sheet, events) {
  var width = H.transfers - H.key + 1;
  var catWidth = H.factExpCat + EXPENSE_CATEGORIES.length - H.planIncCat;
  var totalWidth = H.factExpCat + getExpenseCategories().length - H.key;

  // wipe first, so a deleted event cannot leave ghost rows behind
  sheet.getRange(DB.hFirstRow, H.key, H_LAST_ROW - DB.hFirstRow + 1, totalWidth)
       .clearContent();
  if (!events.length) return;

  var inc = getIncomeCategories(), exp = getExpenseCategories();
  var months = getMonths();
  var out = [];

  for (var e = 0; e < events.length; e++) {
    var PQ = q_(events[e].plan);
    var FQ = q_(events[e].fact);
    var fr = FA.txFirstRow, lr = FA.txLastRow;
    var fc = function (col) {
      return FQ + '!' + colRange_(col, fr, lr);
    };
    var dateWindow = fc(TX.date) + ',">="&' + CRIT.dateFrom + ',' +
                     fc(TX.date) + ',"<="&' + CRIT.dateTo;

    for (var m = 1; m <= 12; m++) {
      var row = DB.hFirstRow + out.length;
      var monthCell = '$' + colLetter_(H.month) + row;
      var yearCell = '$' + colLetter_(H.year) + row;
      // the plan belongs to the event's own YEAR; zero it when another year is
      // selected, so plan and fact always answer the same question
      var planGate = function (ref) {
        return '=IF(OR(' + CRIT.year + '="*",' + yearCell + '=' + CRIT.year +
               '),' + ref + ',0)';
      };
      var factSum = function (kind) {
        return '=SUMIFS(' + fc(TX.amountRub) + ',' + fc(TX.type) + ',"' + kind +
               '",' + fc(TX.month) + ',' + monthCell + ',' + dateWindow + ')';
      };
      var factCat = function (kind, cat) {
        return '=SUMIFS(' + fc(TX.amountRub) + ',' + fc(TX.type) + ',"' + kind +
               '",' + fc(TX.category) + ',"' + cat + '",' + fc(TX.month) + ',' +
               monthCell + ',' + dateWindow + ')';
      };

      var line = [];
      line[H.key - H.key] = events[e].key;
      line[H.month - H.key] = months[m - 1];
      line[H.midx - H.key] = m;
      line[H.year - H.key] = '=TEXT(' + PQ + '!' + PL.yearCell + ',"0")';
      line[H.planInc - H.key] = planGate(PQ + '!C' + (PL.sumHeaderRow + m));
      line[H.planExp - H.key] = planGate(PQ + '!D' + (PL.sumHeaderRow + m));
      line[H.factInc - H.key] = factSum('Income');
      line[H.factExp - H.key] = factSum('Expense');
      line[H.transfers - H.key] = factSum('Transfer');

      var gcol = colLetter_(PL.gridFirstCol + m - 1);
      for (var i = 0; i < inc.length; i++) {
        line[H.planIncCat + i - H.key] =
          planGate(PQ + '!' + gcol + (PL.incFirstRow + i));
        line[H.factIncCat + i - H.key] = factCat('Income', inc[i]);
      }
      for (var j = 0; j < exp.length; j++) {
        line[H.planExpCat + j - H.key] =
          planGate(PQ + '!' + gcol + (PL.expFirstRow + j));
        line[H.factExpCat + j - H.key] = factCat('Expense', exp[j]);
      }
      for (var c = 0; c < totalWidth; c++) if (line[c] === undefined) line[c] = '';
      out.push(line);
    }
  }
  sheet.getRange(DB.hFirstRow, H.key, out.length, totalWidth).setValues(out);
}

function writeMetaBlock_(sheet, events) {
  var width = H.mId - H.mKey + 1;
  sheet.getRange(DB.hFirstRow, H.mKey, M_LAST_ROW - DB.hFirstRow + 1, width)
       .clearContent();
  if (!events.length) return;
  var out = [];
  for (var i = 0; i < events.length && i < DB.maxEvents; i++) {
    var PQ = q_(events[i].plan);
    out.push([events[i].key, events[i].event, events[i].edition,
              '=' + PQ + '!' + PL.openingCell,
              '=TEXT(' + PQ + '!' + PL.yearCell + ',"0")',
              events[i].plan, events[i].fact, events[i].id]);
  }
  sheet.getRange(DB.hFirstRow, H.mKey, out.length, width).setValues(out);
  sheet.getRange(DB.hFirstRow, H.mOpening, out.length, 1).setNumberFormat(FMT.rub);
}

function writeFilterLists_(sheet, events) {
  sheet.getRange(DB.hHeaderRow, H.vEvents, M_LAST_ROW, 1).clearContent();
  sheet.getRange(DB.hHeaderRow, H.vMonths, 14, 1).clearContent();
  sheet.getRange(DB.hHeaderRow, H.vYears, 14, 1).clearContent();

  var ev = [[ALL_EVENTS]];
  for (var i = 0; i < events.length; i++) ev.push([events[i].key]);
  sheet.getRange(DB.hHeaderRow, H.vEvents, ev.length, 1).setValues(ev);

  var months = getMonths();
  var mo = [[ALL_MONTHS]];
  for (var m = 0; m < months.length; m++) mo.push([months[m]]);
  sheet.getRange(DB.hHeaderRow, H.vMonths, mo.length, 1).setValues(mo);

  var years = getYears();
  var yr = [[ALL_YEARS]];
  for (var y = 0; y < years.length; y++) yr.push([years[y]]);
  sheet.getRange(DB.hHeaderRow, H.vYears, yr.length, 1).setValues(yr);

  defineName_('DASH_EVENTS', SHEET.DASH,
              '$' + colLetter_(H.vEvents) + '$' + DB.hHeaderRow + ':$' +
              colLetter_(H.vEvents) + '$' + (DB.hHeaderRow + events.length));
  defineName_('DASH_MONTHS', SHEET.DASH,
              '$' + colLetter_(H.vMonths) + '$' + DB.hHeaderRow + ':$' +
              colLetter_(H.vMonths) + '$' + (DB.hHeaderRow + months.length));
  defineName_('DASH_YEARS', SHEET.DASH,
              '$' + colLetter_(H.vYears) + '$' + DB.hHeaderRow + ':$' +
              colLetter_(H.vYears) + '$' + (DB.hHeaderRow + years.length));
}

function defineName_(name, sheetName, rangeA1) {
  var book = ss_();
  try {
    var existing = book.getNamedRanges();
    for (var i = 0; i < existing.length; i++) {
      if (existing[i].getName() === name) existing[i].remove();
    }
  } catch (e) {}
  book.setNamedRange(name, book.getRange(q_(sheetName) + '!' + rangeA1));
}

function applyFilterValidation_(sheet, events) {
  var evValues = [ALL_EVENTS];
  for (var i = 0; i < events.length; i++) evValues.push(events[i].key);
  sheet.getRange(DB.filterEvent).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(evValues, true)
      .setAllowInvalid(false)
      .setHelpText('One event edition, or All Events for the national view.')
      .build());

  var moValues = [ALL_MONTHS].concat(getMonths());
  sheet.getRange(DB.filterMonth).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(moValues, true)
      .setAllowInvalid(false).build());

  var yrValues = [ALL_YEARS].concat(getYears().map(String));
  sheet.getRange(DB.filterYear).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(yrValues, true)
      .setAllowInvalid(false).build());

  // a filter pointing at something that no longer exists would silently show ₽0
  var cur = String(sheet.getRange(DB.filterEvent).getValue() || '').trim();
  if (evValues.indexOf(cur) === -1) sheet.getRange(DB.filterEvent).setValue(ALL_EVENTS);
  var curMo = String(sheet.getRange(DB.filterMonth).getValue() || '').trim();
  if (moValues.indexOf(curMo) === -1) sheet.getRange(DB.filterMonth).setValue(ALL_MONTHS);
  var curYr = String(sheet.getRange(DB.filterYear).getValue() || '').trim();
  if (yrValues.indexOf(curYr) === -1) sheet.getRange(DB.filterYear).setValue(ALL_YEARS);
}

/** The dashboard is a report: everything except the three filters is locked. */
function applyDashboardProtection_() {
  var sheet = getSheet_(SHEET.DASH, true);
  removeProtections_(sheet);
  var p = sheet.protect().setDescription('EwA — dashboard is calculated');
  p.setUnprotectedRanges([sheet.getRange(DB.filterEvent),
                          sheet.getRange(DB.filterMonth),
                          sheet.getRange(DB.filterYear)]);
  try {
    p.removeEditors(p.getEditors());
    p.addEditor(Session.getEffectiveUser());
  } catch (e) {}
}
