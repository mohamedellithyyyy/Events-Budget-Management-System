
function createPlanSheet(event, edition, opening, year) {
  var name = planSheetName(event, edition);
  if (getSheet_(name, false)) {
    fail_('A sheet called "' + name + '" already exists.\n' +
          'Rename or delete it first, or use a different edition.');
  }
  var sheet = copyTemplate_(SHEET.PLAN_TPL, name);
  sheet.getRange(PL.eventCell).setValue(event);
  sheet.getRange(PL.editionCell).setValue(edition);
  sheet.getRange(PL.openingCell).setValue(num_(opening));
  sheet.getRange(PL.yearCell).setValue(num_(year));

  // a fresh event starts with an empty budget
  sheet.getRange(PL.incFirstRow, PL.gridFirstCol,
                 PL.incLastRow - PL.incFirstRow + 1, 12).clearContent();
  sheet.getRange(PL.expFirstRow, PL.gridFirstCol,
                 PL.expLastRow - PL.expFirstRow + 1, 12).clearContent();

  writePlanFormulas(sheet);
  return sheet;
}

/**
 * (Re)writes every calculated cell on a PLAN sheet. Values the user typed in
 * the two category grids are never touched.
 */
function writePlanFormulas(sheet) {
  var gc1 = PL.gridFirstCol, gc2 = PL.gridLastCol, gct = PL.gridTotalCol;
  var incGrid = '$' + colLetter_(gc1) + '$' + PL.incFirstRow + ':$' +
                colLetter_(gc2) + '$' + PL.incLastRow;
  var expGrid = '$' + colLetter_(gc1) + '$' + PL.expFirstRow + ':$' +
                colLetter_(gc2) + '$' + PL.expLastRow;

  var inc = [], exp = [], net = [], bal = [];
  for (var m = 0; m < 12; m++) {
    var r = PL.sumFirstRow + m;
    inc.push(['=SUM(INDEX(' + incGrid + ',0,ROW()-' + PL.sumHeaderRow + '))']);
    exp.push(['=SUM(INDEX(' + expGrid + ',0,ROW()-' + PL.sumHeaderRow + '))']);
    net.push(['=C' + r + '-D' + r]);
    var prev = (m === 0) ? '$C$' + PL.openingCell.substring(1) : 'F' + (r - 1);
    bal.push(['=' + prev + '+E' + r]);
  }
  sheet.getRange(PL.sumFirstRow, 3, 12, 1).setFormulas(inc);
  sheet.getRange(PL.sumFirstRow, 4, 12, 1).setFormulas(exp);
  sheet.getRange(PL.sumFirstRow, 5, 12, 1).setFormulas(net);
  sheet.getRange(PL.sumFirstRow, 6, 12, 1).setFormulas(bal);

  var t = PL.sumTotalRow;
  sheet.getRange('C' + t).setFormula('=SUM(C' + PL.sumFirstRow + ':C' + PL.sumLastRow + ')');
  sheet.getRange('D' + t).setFormula('=SUM(D' + PL.sumFirstRow + ':D' + PL.sumLastRow + ')');
  sheet.getRange('E' + t).setFormula('=C' + t + '-D' + t);
  sheet.getRange('F' + t).setFormula('=F' + PL.sumLastRow);

  planGridTotals_(sheet, PL.incFirstRow, PL.incLastRow, PL.incTotalRow);
  planGridTotals_(sheet, PL.expFirstRow, PL.expLastRow, PL.expTotalRow);

  // the YEAR cell is a plain dropdown of the years listed in 'Main Data'
  sheet.getRange(PL.yearCell).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(getYears().map(String), true)
      .setAllowInvalid(false)
      .setHelpText('The calendar year this edition belongs to. The dashboard ' +
                   'YEAR filter uses it to decide which plan figures to show.')
      .build());
}

function planGridTotals_(sheet, firstRow, lastRow, totalRow) {
  var gc1 = PL.gridFirstCol, gc2 = PL.gridLastCol, gct = PL.gridTotalCol;
  var rowTotals = [];
  for (var r = firstRow; r <= lastRow; r++) {
    rowTotals.push(['=SUM(' + colLetter_(gc1) + r + ':' + colLetter_(gc2) + r + ')']);
  }
  sheet.getRange(firstRow, gct, rowTotals.length, 1).setFormulas(rowTotals);

  var colTotals = [];
  for (var c = gc1; c <= gct; c++) {
    var cl = colLetter_(c);
    colTotals.push('=SUM(' + cl + firstRow + ':' + cl + lastRow + ')');
  }
  sheet.getRange(totalRow, gc1, 1, colTotals.length).setFormulas([colTotals]);
}

/**
 * PLAN sheets stay fully editable — they are the MCVP's working sheets.
 * Only the calculated blocks get a warning-only protection so a stray paste
 * cannot silently destroy a formula.
 */
function applyPlanProtection_(sheet) {
  removeProtections_(sheet);
  var last = colLetter_(PL.gridTotalCol);
  var ranges = [
    sheet.getRange('C' + PL.sumFirstRow + ':F' + PL.sumTotalRow),
    sheet.getRange(a1_(PL.incFirstRow, PL.gridTotalCol) + ':' +
                   a1_(PL.incTotalRow, PL.gridTotalCol)),
    sheet.getRange('C' + PL.incTotalRow + ':' + last + PL.incTotalRow),
    sheet.getRange(a1_(PL.expFirstRow, PL.gridTotalCol) + ':' +
                   a1_(PL.expTotalRow, PL.gridTotalCol)),
    sheet.getRange('C' + PL.expTotalRow + ':' + last + PL.expTotalRow)
  ];
  for (var i = 0; i < ranges.length; i++) {
    ranges[i].protect()
      .setDescription('EwA — calculated, do not overwrite')
      .setWarningOnly(true);
  }
}
