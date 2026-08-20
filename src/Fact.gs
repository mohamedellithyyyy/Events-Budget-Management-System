
function createFactSheet(event, edition, planName, year) {
  var name = factSheetName(event, edition);
  if (getSheet_(name, false)) {
    fail_('A sheet called "' + name + '" already exists.\n' +
          'Rename or delete it first, or use a different edition.');
  }
  var sheet = copyTemplate_(SHEET.FACT_TPL, name);
  sheet.getRange(FA.eventCell).setValue(event);
  sheet.getRange(FA.editionCell).setValue(edition);
  sheet.getRange(FA.yearCell).setValue(num_(year));
  sheet.getRange(FA.openingCell)
       .setFormula('=' + q_(planName) + '!' + PL.openingCell);

  // a fresh event starts with no transactions
  var n = FA.txLastRow - FA.txFirstRow + 1;
  var inputs = [TX.date, TX.type, TX.category, TX.account, TX.toAccount,
                TX.description, TX.amount, TX.reference, TX.notes];
  for (var i = 0; i < inputs.length; i++) {
    sheet.getRange(FA.txFirstRow, inputs[i], n, 1).clearContent();
  }

  writeFactFormulas(sheet);
  applyFactDropdowns(sheet);
  applyFactConditionalFormatting_(sheet);
  resetFactFilters(sheet);
  return sheet;
}

/** (Re)writes every calculated cell on a FACT sheet. Typed data is untouched. */
function writeFactFormulas(sheet) {
  var MQ = mdq_();
  var fr = FA.txFirstRow, lr = FA.txLastRow, n = lr - fr + 1;
  var hc = colLetter_(FA.helperCol);

  ensureColumns_(sheet, FA.helperCol + 4);
  ensureRows_(sheet, lr + 1);

  // ---- hidden helper cells: filter criteria + the year dropdown list -------
  sheet.getRange(hc + '1').setFormula(
    '=IF($' + FA.filterMonth + '="' + ALL_MONTHS + '","*",$' + FA.filterMonth + ')');
  sheet.getRange(hc + '2').setFormula(
    '=IF($' + FA.filterYear + '="' + ALL_YEARS + '",DATE(1900,1,1),DATE($' +
    FA.filterYear + ',1,1))');
  sheet.getRange(hc + '3').setFormula(
    '=IF($' + FA.filterYear + '="' + ALL_YEARS + '",DATE(2999,12,31),DATE($' +
    FA.filterYear + ',12,31))');
  sheet.getRange(hc + '4').setFormula(
    '=IF($' + FA.filterType + '="' + ALL_TYPES + '","*",$' + FA.filterType + ')');
  sheet.getRange(hc + '2:' + hc + '3').setNumberFormat(FMT.date);

  sheet.getRange(hc + '6').setValue(ALL_YEARS);
  var years = getYears();
  var yearRows = [];
  for (var y = 0; y < 6; y++) {
    yearRows.push([y < years.length ? years[y] : '']);
  }
  sheet.getRange(7, FA.helperCol, 6, 1).setValues(yearRows);
  sheet.hideColumns(FA.helperCol, 4);

  // ---- per-row calculated columns -----------------------------------------
  var ids = [], months = [], curs = [], rates = [], rubs = [];
  for (var i = 0; i < n; i++) {
    var r = fr + i;
    var d = '$' + colLetter_(TX.date) + r;
    var a = '$' + colLetter_(TX.account) + r;
    var cur = '$' + colLetter_(TX.currency) + r;
    var amt = '$' + colLetter_(TX.amount) + r;
    var rate = '$' + colLetter_(TX.rate) + r;
    var lookup = 'INDEX(' + MQ + '!' + MD.fxRateRange + ',MATCH(' + cur + ',' +
                 MQ + '!' + MD.fxCurRange + ',0))';

    ids.push(['=IF(' + d + '="","",$' + FA.eventCell.charAt(0) + '$' +
              FA.eventCell.substring(1) + '&"-"&TEXT(ROW()-' + FA.txHeaderRow +
              ',"0000"))']);
    months.push(['=IF(' + d + '="","",IFERROR(INDEX(' + MQ + '!' +
                 MD.monthsRange + ',MONTH(' + d + ')),"?"))']);
    curs.push(['=IF(' + a + '="","",IFERROR(INDEX(' + MQ + '!' + MD.accCurRange +
               ',MATCH(' + a + ',' + MQ + '!' + MD.accountsRange + ',0)),"?"))']);
    // no rate set  ->  blank (no warning text is displayed)
    rates.push(['=IF(' + cur + '="","",IFERROR(IF(' + lookup + '=0,"",' +
                lookup + '),""))']);
    rubs.push(['=IF(OR(' + amt + '="",NOT(ISNUMBER(' + rate + '))),"",' +
               amt + '*' + rate + ')']);
  }
  sheet.getRange(fr, TX.txid, n, 1).setFormulas(ids);
  sheet.getRange(fr, TX.month, n, 1).setFormulas(months);
  sheet.getRange(fr, TX.currency, n, 1).setFormulas(curs);
  sheet.getRange(fr, TX.rate, n, 1).setFormulas(rates);
  sheet.getRange(fr, TX.amountRub, n, 1).setFormulas(rubs);

  // ---- header KPIs (MONTH + YEAR aware) -----------------------------------
  var R = function (col) { return colRange_(col, fr, lr); };
  var MONTH_C = '$' + hc + '$1';
  var YFROM = '$' + hc + '$2';
  var YTO = '$' + hc + '$3';
  var kpi = function (kind) {
    return '=SUMIFS(' + R(TX.amountRub) + ',' + R(TX.type) + ',"' + kind + '",' +
           R(TX.month) + ',' + MONTH_C + ',' + R(TX.date) + ',">="&' + YFROM +
           ',' + R(TX.date) + ',"<="&' + YTO + ')';
  };
  sheet.getRange(FA.kpiIncome).setFormula(kpi('Income'));
  sheet.getRange(FA.kpiExpense).setFormula(kpi('Expense'));
  sheet.getRange(FA.kpiNet).setFormula('=' + FA.kpiIncome + '-' + FA.kpiExpense);
  sheet.getRange(FA.kpiClosing).setFormula('=' + FA.openingCell + '+' + FA.kpiNet);
  sheet.getRange(FA.transfersAmount).setFormula(kpi('Transfer'));
  sheet.getRange(FA.transfersCount).setFormula(
    '=COUNTIFS(' + R(TX.type) + ',"Transfer",' + R(TX.month) + ',' + MONTH_C +
    ',' + R(TX.date) + ',">="&' + YFROM + ',' + R(TX.date) + ',"<="&' + YTO + ')');

  // ---- account balances (whole event, native currency) --------------------
  var accounts = getAccounts();
  for (var k = 0; k < accounts.length && k < (FA.accLastRow - FA.accFirstRow + 1); k++) {
    var ar = FA.accFirstRow + k;
    var nameRef = '$' + colLetter_(FA.accNameCol) + ar;
    sheet.getRange(ar, FA.accNameCol).setValue(accounts[k][0]);
    sheet.getRange(ar, FA.accCurCol).setValue(accounts[k][1]);
    sheet.getRange(ar, FA.accInCol).setFormula(
      '=SUMIFS(' + R(TX.amount) + ',' + R(TX.type) + ',"Income",' +
      R(TX.account) + ',' + nameRef + ')+SUMIFS(' + R(TX.amount) + ',' +
      R(TX.type) + ',"Transfer",' + R(TX.toAccount) + ',' + nameRef + ')');
    sheet.getRange(ar, FA.accOutCol).setFormula(
      '=SUMIFS(' + R(TX.amount) + ',' + R(TX.type) + ',"Expense",' +
      R(TX.account) + ',' + nameRef + ')+SUMIFS(' + R(TX.amount) + ',' +
      R(TX.type) + ',"Transfer",' + R(TX.account) + ',' + nameRef + ')');
    sheet.getRange(ar, FA.accBalCol).setFormula(
      '=' + colLetter_(FA.accInCol) + ar + '-' + colLetter_(FA.accOutCol) + ar);
  }
}

/** Type / category / account / amount dropdowns + the three filter dropdowns. */
function applyFactDropdowns(sheet) {
  var fr = FA.txFirstRow, n = FA.txLastRow - FA.txFirstRow + 1;
  var hc = colLetter_(FA.helperCol);

  sheet.getRange(fr, TX.type, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(TX_TYPES, true)
      .setAllowInvalid(false)
      .setHelpText('Income, Expense or Transfer. Transfers are never counted ' +
                   'as income or expense.').build());

  var allCats = getIncomeCategories().concat(getExpenseCategories())
                                     .concat([TRANSFER_CATEGORY]);
  sheet.getRange(fr, TX.category, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(allCats, true)
      .setAllowInvalid(false)
      .setHelpText('Choose TYPE first and this list narrows to the matching ' +
                   'categories.').build());

  var accRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(getAccountNames(), true).setAllowInvalid(false)
    .setHelpText('Accounts come from Main Data. The currency is derived from ' +
                 'the account.').build();
  sheet.getRange(fr, TX.account, n, 1).setDataValidation(accRule);
  sheet.getRange(fr, TX.toAccount, n, 1).setDataValidation(accRule);

  sheet.getRange(fr, TX.amount, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireNumberGreaterThan(0)
      .setAllowInvalid(false)
      .setHelpText('A positive number. Direction comes from TYPE, not from a ' +
                   'minus sign.').build());

  // ---- the three view filters ---------------------------------------------
  sheet.getRange(FA.filterMonth).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([ALL_MONTHS].concat(getMonths()), true)
      .setAllowInvalid(false).build());
  sheet.getRange(FA.filterType).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([ALL_TYPES].concat(TX_TYPES), true)
      .setAllowInvalid(false).build());
  sheet.getRange(FA.filterYear).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([ALL_YEARS].concat(getYears().map(String)), true)
      .setAllowInvalid(false).build());
}

function resetFactFilters(sheet) {
  sheet.getRange(FA.filterMonth).setValue(ALL_MONTHS);
  sheet.getRange(FA.filterType).setValue(ALL_TYPES);
  sheet.getRange(FA.filterYear).setValue(ALL_YEARS);
  sheet.showRows(FA.txFirstRow, FA.txLastRow - FA.txFirstRow + 1);
}

// ---------------------------------------------------------------------------
// Conditional formatting on the transaction rows
// ---------------------------------------------------------------------------
/**
 * Two rules, applied to the whole transaction block (B:O):
 *
 *   1. A Transfer with no TO ACCOUNT turns the row red — money that left an
 *      account without arriving anywhere is always a mistake.
 *   2. Every other Transfer row is muted blue italic, so a transfer can never
 *      be misread as income or spending at a glance.
 *
 * Rule order matters: Google Sheets applies the first matching rule, so the
 * error rule is pushed first and wins over the muted rule.
 *
 * The old third rule highlighted "⚠ SET RATE" in the FX RATE column. It is
 * gone on purpose — you asked for that warning not to be displayed any more,
 * and the column is simply blank when no rate is set. See the note at the
 * bottom of this file if you ever want it back.
 *
 * Re-running this never stacks duplicates: rules whose ranges are exactly the
 * ones this function manages are replaced, and any rule you added yourself
 * elsewhere on the sheet is left alone.
 */
function applyFactConditionalFormatting_(sheet) {
  var n = FA.txLastRow - FA.txFirstRow + 1;
  var body = sheet.getRange(FA.txFirstRow, TX.txid, n, TX.notes - TX.txid + 1);
  var bodyA1 = body.getA1Notation();

  var typeCol = '$' + colLetter_(TX.type) + FA.txFirstRow;
  var toCol = '$' + colLetter_(TX.toAccount) + FA.txFirstRow;

  var kept = sheet.getConditionalFormatRules().filter(function (rule) {
    var ranges = rule.getRanges();
    for (var i = 0; i < ranges.length; i++) {
      if (ranges[i].getA1Notation() !== bodyA1) return true;   // not ours — keep
    }
    return false;                                              // ours — replace
  });

  // 1. a transfer that has no destination account is an error
  kept.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + typeCol + '="Transfer",' + toCol + '="")')
    .setBackground(CF.errorBg).setFontColor(CF.errorFont).setBold(true)
    .setRanges([body]).build());

  // 2. transfers are shown muted, so they never read as income or expense
  kept.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=' + typeCol + '="Transfer"')
    .setBackground(CF.transferBg).setFontColor(CF.transferFont).setItalic(true)
    .setRanges([body]).build());

  sheet.setConditionalFormatRules(kept);
}

/*
 * To bring back a visual flag for a missing FX rate, add this as a THIRD rule
 * above (it highlights a row whose account has a currency but no rate yet,
 * without displaying any warning text):
 *
 *   var curCol  = '$' + colLetter_(TX.currency) + FA.txFirstRow;
 *   var rateCol = '$' + colLetter_(TX.rate) + FA.txFirstRow;
 *   kept.push(SpreadsheetApp.newConditionalFormatRule()
 *     .whenFormulaSatisfied('=AND(' + curCol + '<>"",' + rateCol + '="")')
 *     .setBackground(CF.errorBg).setFontColor(CF.errorFont)
 *     .setRanges([body]).build());
 */

// ---------------------------------------------------------------------------
// The view filter
// ---------------------------------------------------------------------------
/**
 * Hides the transaction rows that do not match MONTH / TYPE / YEAR.
 * Empty rows below the data are always left visible so there is somewhere to
 * type the next transaction.
 */
function applyFactFilter(sheet) {
  sheet = sheet || SpreadsheetApp.getActiveSheet();
  var fr = FA.txFirstRow, lr = FA.txLastRow, n = lr - fr + 1;

  var month = String(sheet.getRange(FA.filterMonth).getValue() || ALL_MONTHS).trim();
  var type = String(sheet.getRange(FA.filterType).getValue() || ALL_TYPES).trim();
  var yearRaw = sheet.getRange(FA.filterYear).getValue();
  var year = isBlank_(yearRaw) ? ALL_YEARS : String(yearRaw).trim();

  var data = sheet.getRange(fr, TX.date, n, TX.notes - TX.date + 1).getValues();
  var dateIdx = 0;
  var monthIdx = TX.month - TX.date;
  var typeIdx = TX.type - TX.date;

  // no filter at all -> show everything and stop
  if (month === ALL_MONTHS && type === ALL_TYPES && year === ALL_YEARS) {
    sheet.showRows(fr, n);
    return 0;
  }

  var hidden = 0;
  var runStart = -1;
  for (var i = 0; i <= n; i++) {
    var hide = false;
    if (i < n) {
      var row = data[i];
      var hasDate = !isBlank_(row[dateIdx]);
      if (hasDate) {
        if (month !== ALL_MONTHS && String(row[monthIdx]).trim() !== month) hide = true;
        if (type !== ALL_TYPES && String(row[typeIdx]).trim() !== type) hide = true;
        if (year !== ALL_YEARS) {
          var d = row[dateIdx];
          var yr = (d instanceof Date) ? d.getFullYear() : NaN;
          if (String(yr) !== year) hide = true;
        }
      }
    }
    // batch consecutive hidden rows into single calls — much faster
    if (hide && runStart === -1) runStart = i;
    if ((!hide || i === n) && runStart !== -1) {
      sheet.hideRows(fr + runStart, i - runStart);
      hidden += i - runStart;
      runStart = -1;
    }
    if (!hide && i < n) sheet.showRows(fr + i, 1);
  }
  return hidden;
}

/** Menu action: clears the three filters and unhides every transaction row. */
function clearFactFilter() {
  return guard_('Clear Fact filter', function () {
    var sheet = SpreadsheetApp.getActiveSheet();
    if (!isFactSheet_(sheet)) {
      fail_('Open a FACT sheet first, then run this again.');
    }
    resetFactFilters(sheet);
    toast_('Filters cleared — all transaction rows are visible again.', 'Fact');
    return true;
  });
}

function isFactSheet_(sheet) {
  return normalizeName_(sheet.getName()).indexOf('FACT ') === 0;
}

// ---------------------------------------------------------------------------
// onEdit behaviour
// ---------------------------------------------------------------------------
/** Routed here from the dispatcher in Code.gs. */
function handleFactEdit_(e, sheet) {
  var range = e.range;
  var a1 = range.getA1Notation();

  if (a1 === FA.filterMonth || a1 === FA.filterType || a1 === FA.filterYear) {
    applyFactFilter(sheet);
    return;
  }
  if (range.getColumn() === TX.type &&
      range.getRow() >= FA.txFirstRow && range.getRow() <= FA.txLastRow) {
    for (var i = 0; i < range.getNumRows(); i++) {
      applyDependentCategory_(sheet, range.getRow() + i);
    }
  }
}

/** Narrows the CATEGORY dropdown to match the TYPE that was just chosen. */
function applyDependentCategory_(sheet, row) {
  var type = String(sheet.getRange(row, TX.type).getValue() || '').trim();
  var list;
  if (type === 'Income') list = getIncomeCategories();
  else if (type === 'Expense') list = getExpenseCategories();
  else if (type === 'Transfer') list = [TRANSFER_CATEGORY];
  else list = getIncomeCategories().concat(getExpenseCategories())
                                   .concat([TRANSFER_CATEGORY]);

  var catCell = sheet.getRange(row, TX.category);
  catCell.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(list, true).setAllowInvalid(false)
    .setHelpText('Categories available for TYPE = ' + (type || 'any')).build());

  var current = String(catCell.getValue() || '').trim();
  if (type === 'Transfer') catCell.setValue(TRANSFER_CATEGORY);
  else if (current && list.indexOf(current) === -1) catCell.clearContent();
}

/**
 * FACT sheets stay fully editable. Only the calculated columns and the KPI /
 * account blocks get a warning-only protection.
 */
function applyFactProtection_(sheet) {
  removeProtections_(sheet);
  var n = FA.txLastRow - FA.txFirstRow + 1;
  var ranges = [
    sheet.getRange(FA.txFirstRow, TX.txid, n, 1),
    sheet.getRange(FA.txFirstRow, TX.month, n, 1),
    sheet.getRange(FA.txFirstRow, TX.currency, n, 1),
    sheet.getRange(FA.txFirstRow, TX.rate, n, 1),
    sheet.getRange(FA.txFirstRow, TX.amountRub, n, 1),
    sheet.getRange('G4:G7'),
    sheet.getRange('H5:I5'),
    sheet.getRange(FA.accFirstRow, FA.accInCol,
                   FA.accLastRow - FA.accFirstRow + 1, 3)
  ];
  for (var i = 0; i < ranges.length; i++) {
    ranges[i].protect()
      .setDescription('EwA — calculated, do not overwrite')
      .setWarningOnly(true);
  }
}
