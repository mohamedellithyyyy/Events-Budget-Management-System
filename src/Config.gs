var SHEET = {
  DASH:     'Dashboard',
  CREATE:   'Create Event',
  PLAN_TPL: 'Plan Design',
  FACT_TPL: 'Fact Design',
  MAIN:     'Main Data'
};

/** Generated event sheets: "PLAN <Event> Budget | <Edition>". */
var PLAN_PREFIX = 'PLAN ';
var FACT_PREFIX = 'FACT ';

/** Google allows 100-char tab names, Excel 31. 31 keeps .xlsx export possible. */
var SHEET_NAME_LIMIT = 31;

/** Allowed characters in an event name / edition. */
var NAME_ALLOWED = /^[0-9A-Za-zЀ-ӿ' \-_.’]+$/;

// ---------------------------------------------------------------------------
// Reference values (these live in 'Main Data'; the arrays are the fallback)
// ---------------------------------------------------------------------------
var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
              'July', 'August', 'September', 'October', 'November', 'December'];

var ACCOUNTS = [
  ['Сбербанк основной счет', 'RUB'],
  ['Сбербанк аламни счет', 'RUB'],
  ['Сбербанк евро счет', 'EUR'],
  ['Юникредит основной счет', 'RUB'],
  ['Юникредит евро счет', 'EUR'],
  ['Карта', 'RUB']
];

var INCOME_CATEGORIES = ['Registration', 'Sponsorship', 'Partnership',
                         'Grant', 'Donations', 'Other Income'];

var EXPENSE_CATEGORIES = ['Venue', 'Marketing', 'Food', 'Materials', 'Transport',
                          'Accommodation', 'Software', 'Bank Fees', 'Operations',
                          'Other Expense'];

var TX_TYPES = ['Income', 'Expense', 'Transfer'];
var TRANSFER_CATEGORY = 'Transfer';
var BASE_CURRENCY = 'RUB';

var ALL_EVENTS = 'All Events';
var ALL_MONTHS = 'All Months';
var ALL_YEARS  = 'All Years';
var ALL_TYPES  = 'All Types';

// ---------------------------------------------------------------------------
// 'Main Data'
// ---------------------------------------------------------------------------
var MD = {
  headerRow: 3,
  firstRow: 4,
  monthsCol: 1,      // A
  accountCol: 3,     // C
  accCurCol: 4,      // D
  incomeCol: 6,      // F
  expenseCol: 8,     // H
  eventIdCol: 10,    // J
  eventCol: 11,      // K
  editionCol: 12,    // L
  fxCurCol: 14,      // N
  fxRateCol: 15,     // O
  yearCol: 17,       // Q
  eventsMax: 40,
  yearsMax: 6,
  monthsRange: '$A$4:$A$15',
  accountsRange: '$C$4:$C$9',
  accCurRange: '$D$4:$D$9',
  fxCurRange: '$N$4:$N$5',
  fxRateRange: '$O$4:$O$5',
  yearsRange: '$Q$4:$Q$9'
};

// ---------------------------------------------------------------------------
// 'Create Event - Design'
// ---------------------------------------------------------------------------
var CE = {
  eventCell: 'C4',
  editionCell: 'C6',
  openingCell: 'C8',
  currencyCell: 'C10',
  yearCell: 'C12',
  runCell: 'F12',
  statusCell: 'B15',
  listFirstRow: 19,
  listRows: 21
};

// ---------------------------------------------------------------------------
// 'Plan Design'  (and every PLAN sheet generated from it)
// ---------------------------------------------------------------------------
var PL = {
  eventCell: 'C4', editionCell: 'C5', openingCell: 'C6',
  currencyCell: 'C7', yearCell: 'C8',
  sumHeaderRow: 11, sumFirstRow: 12, sumLastRow: 23, sumTotalRow: 24,
  incHeaderRow: 27, incFirstRow: 28, incLastRow: 33, incTotalRow: 34,
  expHeaderRow: 37, expFirstRow: 38, expLastRow: 47, expTotalRow: 48,
  gridFirstCol: 3,   // C = January
  gridLastCol: 14,   // N = December
  gridTotalCol: 15   // O = TOTAL
};

// ---------------------------------------------------------------------------
// 'Fact design'  (and every FACT sheet generated from it)
// ---------------------------------------------------------------------------
var FA = {
  eventCell: 'C4', editionCell: 'C5', openingCell: 'C6',
  currencyCell: 'C7', yearCell: 'C8',
  kpiIncome: 'G4', kpiExpense: 'G5', kpiNet: 'G6', kpiClosing: 'G7',
  transfersAmount: 'H5', transfersCount: 'I5',
  filterMonth: 'H7', filterType: 'I7', filterYear: 'J7',
  txHeaderRow: 11, txFirstRow: 12, txLastRow: 511,
  accFirstRow: 12, accLastRow: 17,
  accNameCol: 17,   // Q
  accCurCol: 18,    // R
  accInCol: 19,     // S
  accOutCol: 20,    // T
  accBalCol: 21,    // U
  helperCol: 23     // W  (hidden: filter criteria + the year list)
};

/** Transaction columns (1-based). */
var TX = {
  txid: 2, date: 3, month: 4, type: 5, category: 6, account: 7,
  toAccount: 8, description: 9, currency: 10, amount: 11, rate: 12,
  amountRub: 13, reference: 14, notes: 15
};

// ---------------------------------------------------------------------------
// 'Dashboard - Desgin'
// ---------------------------------------------------------------------------
var DB = {
  filterEvent: 'E5', filterMonth: 'I5', filterYear: 'M5',
  kpiIncome: 'B8', kpiExpense: 'F8', kpiBalance: 'J8', kpiRoi: 'N8',
  pvfIncomeRow: 13, pvfExpenseRow: 14, pvfBalanceRow: 15,
  balRow: 19,
  incFirstRow: 23, incLastRow: 28, incTotalRow: 29,
  expFirstRow: 33, expLastRow: 42, expTotalRow: 43,
  evFirstRow: 47, evLastRow: 67,
  hCritRow: 1,
  hHeaderRow: 3,
  hFirstRow: 4,
  maxEvents: 40
};

/** Hidden engine columns on the dashboard (1-based). */
var H = {
  key: 19,          // S
  month: 20,        // T
  midx: 21,         // U
  year: 22,         // V
  planInc: 23,      // W
  planExp: 24,      // X
  factInc: 25,      // Y
  factExp: 26,      // Z
  transfers: 27,    // AA
  planIncCat: 28,   // AB..AG  (6)
  planExpCat: 34,   // AH..AQ  (10)
  factIncCat: 44,   // AR..AW  (6)
  factExpCat: 50,   // AX..BG  (10)
  mKey: 61,         // BI
  mEvent: 62,       // BJ
  mEdition: 63,     // BK
  mOpening: 64,     // BL
  mYear: 65,        // BM
  mPlan: 66,        // BN
  mFact: 67,        // BO
  mId: 68,          // BP
  vEvents: 70,      // BR
  vMonths: 71,      // BS
  vYears: 72        // BT
};
var H_FIRST_COL = 18;                                   // R (label cell)
var H_LAST_COL = 72;
var H_LAST_ROW = DB.hFirstRow + DB.maxEvents * 12 - 1;  // 483
var M_LAST_ROW = DB.hFirstRow + DB.maxEvents - 1;       // 43

/** Criteria cells driving every SUMIFS on the dashboard. */
var CRIT = {
  event: '$S$1',      // event filter, or "*"
  month: '$T$1',      // month filter, or "*"
  midx: '$U$1',       // index of the selected month (12 when All Months)
  year: '$V$1',       // year filter as text, or "*"
  dateFrom: '$W$1',   // 01 Jan of the selected year (1900 when All Years)
  dateTo: '$X$1'      // 31 Dec of the selected year (2999 when All Years)
};

var FMT = {
  rub: '₽#,##0;[Red]-₽#,##0;"–"',
  pct: '0.0%;[Red]-0.0%;"–"',
  num: '#,##0.00;[Red]-#,##0.00;"–"',
  rate: '#,##0.0000',
  date: 'dd.mm.yyyy',
  int: '#,##0',
  text: '@'
};

/**
 * The only colours the script ever applies, and only through the conditional-
 * formatting rules on FACT transaction rows. They match the palette already in
 * your design, so a highlighted row still looks like it belongs.
 */
var CF = {
  transferBg: '#E8EEF4',    // muted blue — a transfer is not income or expense
  transferFont: '#1B4D7A',
  errorBg: '#FBE3E3',       // red — a transfer with no destination account
  errorFont: '#A32020'
};
