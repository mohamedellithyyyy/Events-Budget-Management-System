function validateCreateEventForm() {
  var sheet = getSheet_(SHEET.CREATE, true);
  getSheet_(SHEET.MAIN, true);
  getSheet_(SHEET.PLAN_TPL, true);
  getSheet_(SHEET.FACT_TPL, true);

  var event = String(sheet.getRange(CE.eventCell).getValue() || '').trim();
  var edition = String(sheet.getRange(CE.editionCell).getValue() || '').trim();
  var openingRaw = sheet.getRange(CE.openingCell).getValue();
  var yearRaw = sheet.getRange(CE.yearCell).getValue();

  if (!event) {
    fail_('EVENT NAME is empty.\n\nType the event name in ' + CE.eventCell +
          ' — for example YL, Summit or Conference.');
  }
  if (!edition) {
    fail_('EDITION is empty.\n\nType the edition in ' + CE.editionCell +
          " — for example 26'2.");
  }
  if (!NAME_ALLOWED.test(event)) {
    fail_('EVENT NAME contains characters that cannot go in a sheet name.\n\n' +
          'Allowed: letters (Latin or Cyrillic), digits, spaces, apostrophe, ' +
          'hyphen, underscore and dot.\nNot allowed: \\ / ? * [ ] :');
  }
  if (!NAME_ALLOWED.test(edition)) {
    fail_('EDITION contains characters that cannot go in a sheet name.\n\n' +
          'Allowed: letters, digits, spaces, apostrophe, hyphen, underscore ' +
          'and dot.\nNot allowed: \\ / ? * [ ] :');
  }
  if (event.length > 40 || edition.length > 12) {
    fail_('EVENT NAME must be 40 characters or fewer, EDITION 12 or fewer.');
  }
  if (isBlank_(openingRaw)) {
    fail_('OPENING BALANCE is empty.\n\nType the amount the event starts with ' +
          'in ' + CE.openingCell + '. Enter 0 if it starts from nothing.');
  }
  var opening = Number(openingRaw);
  if (isNaN(opening)) {
    fail_('OPENING BALANCE must be a number.\n\n"' + openingRaw + '" is not a ' +
          'number. Digits only — no spaces, no ₽ sign, no text.');
  }
  if (opening < 0) {
    fail_('OPENING BALANCE cannot be negative.\n\nAn event starts with 0 or more.');
  }
  if (isBlank_(yearRaw)) {
    fail_('YEAR is empty.\n\nPick the year in ' + CE.yearCell +
          '. The dashboard YEAR filter uses it to decide which plan figures ' +
          'belong to which year.');
  }
  var year = Number(yearRaw);
  var years = getYears();
  if (isNaN(year) || years.indexOf(year) === -1) {
    fail_('YEAR must be one of the years listed in Main Data (' +
          years.join(', ') + ').\n\nAdd another year to Main Data column Q if ' +
          'you need one.');
  }
  if (eventExists(event, edition)) {
    fail_('Event already exists.\n\n"' + eventKey(event, edition) + '" is ' +
          'already registered in Main Data → EVENTS.\n\nUse a different ' +
          'edition, or open the existing PLAN / FACT sheets.');
  }

  var planName = planSheetName(event, edition);
  var factName = factSheetName(event, edition);
  if (getSheet_(planName, false) || getSheet_(factName, false)) {
    fail_('A sheet with that name already exists.\n\n"' + planName + '" or "' +
          factName + '" is already in this file even though the event is not ' +
          'in the register.\n\nRename or delete that sheet first.');
  }
  if (planName !== PLAN_PREFIX + event + ' Budget | ' + edition) {
    toast_('The sheet name was shortened to fit the ' + SHEET_NAME_LIMIT +
           '-character limit:\n' + planName, 'Name shortened');
  }
  return {event: event, edition: edition, opening: opening, year: year,
          plan: planName, fact: factName};
}

function createEvent() {
  return guard_('Create Event', function () {
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(20000)) {
      fail_('Another action is still running. Wait a few seconds and try again.');
    }
    try {
      var form;
      try {
        form = validateCreateEventForm();
      } catch (badForm) {
        setCreateStatus_('❌ ' + String(badForm.message || badForm).split('\n')[0]);
        throw badForm;
      }
      setCreateStatus_('⏳ Creating "' + eventKey(form.event, form.edition) + '" …');

      var record = updateMainDataEvents(form.event, form.edition);
      var planSheet = null, factSheet = null;
      try {
        planSheet = createPlanSheet(form.event, form.edition, form.opening,
                                    form.year);
        factSheet = createFactSheet(form.event, form.edition, record.plan,
                                    form.year);
      } catch (inner) {
        rollbackEvent_(record, planSheet, factSheet);
        setCreateStatus_('❌ Creation failed and was rolled back — nothing was ' +
                         'left half-created.');
        throw inner;
      }

      refreshDashboard(true);
      resetCreateEventForm();
      setCreateStatus_('✅ Created ' + eventKey(form.event, form.edition) +
                       ' (' + form.year + ') — PLAN and FACT are ready.');
      alert_('Create Event',
             '✅  Event created: ' + eventKey(form.event, form.edition) + '\n\n' +
             '• ' + record.id + ' added to Main Data → EVENTS\n' +
             '• ' + record.plan + '  created\n' +
             '• ' + record.fact + '  created\n' +
             '• Year: ' + form.year + '\n' +
             '• Dashboard filters and Event Overview updated\n\n' +
             'Next: open the PLAN sheet and enter the budget, then record real ' +
             'movements in the FACT sheet.');
      ss_().setActiveSheet(planSheet);
      return record;
    } finally {
      lock.releaseLock();
    }
  });
}

function rollbackEvent_(record, planSheet, factSheet) {
  try { if (planSheet) ss_().deleteSheet(planSheet); } catch (e) {}
  try { if (factSheet) ss_().deleteSheet(factSheet); } catch (e) {}
  try { if (record && record.row) clearEventRow_(record.row); } catch (e) {}
}

function resetCreateEventForm() {
  var sheet = getSheet_(SHEET.CREATE, true);
  sheet.getRange(CE.eventCell).clearContent();
  sheet.getRange(CE.editionCell).clearContent();
  sheet.getRange(CE.openingCell).clearContent();
  sheet.getRange(CE.yearCell).clearContent();
  sheet.getRange(CE.runCell).setValue(false);
}

function setCreateStatus_(message) {
  try {
    var sheet = getSheet_(SHEET.CREATE, false);
    if (sheet) sheet.getRange(CE.statusCell).setValue(message);
  } catch (e) {}
}

/** Puts the year dropdown and the run checkbox on the form. */
function prepareCreateEventSheet() {
  var sheet = getSheet_(SHEET.CREATE, true);
  sheet.getRange(CE.yearCell).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(getYears().map(String), true)
      .setAllowInvalid(false)
      .setHelpText('The calendar year this edition belongs to.').build());

  var run = sheet.getRange(CE.runCell);
  if (run.getValue() !== true && run.getValue() !== false) run.insertCheckboxes();
  run.setValue(false);

  // mirror of the EVENTS register
  var MQ = mdq_();
  var ids = [], names = [], eds = [], sheets = [];
  for (var i = 0; i < CE.listRows; i++) {
    var src = MD.firstRow + i;
    ids.push(['=IF(' + MQ + '!$J$' + src + '="","",' + MQ + '!$J$' + src + ')']);
    names.push(['=IF(' + MQ + '!$K$' + src + '="","",' + MQ + '!$K$' + src + ')']);
    eds.push(['=IF(' + MQ + '!$L$' + src + '="","",' + MQ + '!$L$' + src + ')']);
    sheets.push(['=IF(' + MQ + '!$K$' + src + '="","","PLAN + FACT")']);
  }
  sheet.getRange(CE.listFirstRow, 2, CE.listRows, 1).setFormulas(ids);
  sheet.getRange(CE.listFirstRow, 3, CE.listRows, 1).setFormulas(names);
  sheet.getRange(CE.listFirstRow, 4, CE.listRows, 1).setFormulas(eds);
  sheet.getRange(CE.listFirstRow, 5, CE.listRows, 1).setFormulas(sheets);
  return sheet;
}

/** Routed here from the dispatcher when the run checkbox is ticked. */
function handleCreateEventEdit_(e, sheet) {
  if (e.range.getA1Notation() !== CE.runCell) return;
  if (e.range.getValue() !== true) return;
  sheet.getRange(CE.runCell).setValue(false);
  createEvent();
}
