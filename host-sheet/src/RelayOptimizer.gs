const RELAY_V1 = {
  assignments: 'Relay Assignments',
  config: 'Relay Events',
  roster: 'Swimmers',
  tryouts: 'Tryouts',
};

const RELAY_V1_PRINT_SHEET = 'Relay Print Sheet';

const RELAY_V1_CONFIG_HEADERS = [
  'Priority',
  'Event #',
  'Active',
  'Event',
  'Level',
  'Gender',
  'Leg 1 Event',
  'Leg 2 Event',
  'Leg 3 Event',
  'Leg 4 Event',
  'Leg 5 Event',
  'Leg 6 Event',
  'Grade Restriction',
  'Max Teams',
  'Max Relay Count',
];

// Pre-'Event #' header layout, kept only so the one-time migration function
// (renumberRelayEventsForMavericksInvite_) can recognize a not-yet-migrated
// sheet before RELAY_V1_CONFIG_HEADERS gained the 'Event #' column.
const RELAY_V1_CONFIG_HEADERS_LEGACY_ = [
  'Priority',
  'Active',
  'Event',
  'Level',
  'Gender',
  'Leg 1 Event',
  'Leg 2 Event',
  'Leg 3 Event',
  'Leg 4 Event',
  'Leg 5 Event',
  'Leg 6 Event',
  'Grade Restriction',
  'Max Teams',
  'Max Relay Count',
];

// Official event numbers for the 2026 Mavericks Relays invite (Mountain View
// HS host), keyed by normalized `${event name}|${level}` so both the M and F
// rows of an event (which always share one event number) resolve the same
// way. Built with relayV1NormalizeEventName_/relayV1Level_.
const RELAY_V1_MAVERICKS_EVENT_NUMBERS_ = {
  '200medleyrelay|Varsity': 1,
  '200medleyrelay|JV': 2,
  '350freerelay|Varsity': 3,
  '200flyrelay|Varsity': 4,
  '200flyrelay|JV': 5,
  '200breastrelay|Varsity': 6,
  '200breastrelay|JV': 7,
  '200freerelay|Varsity': 8,
  '200freerelay|JV': 9,
  '400imrelay|Varsity': 10,
  '400imrelay|JV': 11,
  'intertuberelay|Varsity': 12,
  // Some seasons run Intertube open to any level rather than Varsity-only;
  // both keys resolve to the same event number.
  'intertuberelay|Any': 12,
  '200backrelay|Varsity': 13,
  '200backrelay|JV': 14,
  '400freerelay|Varsity': 15,
  '400freerelay|JV': 16,
  '200mixedmedleyrelay|Varsity': 17,
  '200froshfreerelay|Any': 18,
  'allcoachesrelay|Any': 19,
};

function relayV1MavericksEventKey_(eventName, level) {
  return `${relayV1NormalizeEventName_(eventName)}|${relayV1Level_(level)}`;
}

// Looks up a canonical Mavericks event number, tolerating the "Coaches
// Relay" short name some seasons use in place of "All Coaches Relay".
function relayV1MavericksEventNumber_(eventName, level) {
  const key = relayV1MavericksEventKey_(eventName, level);
  if (RELAY_V1_MAVERICKS_EVENT_NUMBERS_[key]) {
    return RELAY_V1_MAVERICKS_EVENT_NUMBERS_[key];
  }
  if (relayV1NormalizeEventName_(eventName).endsWith('coachesrelay')) {
    return RELAY_V1_MAVERICKS_EVENT_NUMBERS_['allcoachesrelay|Any'];
  }
  return undefined;
}

const RELAY_V1_ASSIGNMENT_HEADERS = [
  'Relay ID',
  'Event',
  'Team',
  'Level',
  'Gender',
  'Lock',
  'Leg 1 ID',
  'Leg 1',
  'Leg 1 Time',
  'Leg 2 ID',
  'Leg 2',
  'Leg 2 Time',
  'Leg 3 ID',
  'Leg 3',
  'Leg 3 Time',
  'Leg 4 ID',
  'Leg 4',
  'Leg 4 Time',
  'Leg 5 ID',
  'Leg 5',
  'Leg 5 Time',
  'Leg 6 ID',
  'Leg 6',
  'Leg 6 Time',
  'Predicted Time',
  'Relay Loads',
  'Notes',
];

const RELAY_V1_MAX_LEGS = 6;
const RELAY_V1_MAX_COMPETITOR_EVENTS = 4;
const RELAY_V1_MEDLEY_STROKES = ['Back', 'Breast', 'Fly', 'Free'];
const RELAY_V1_COACHES_RELAY_LEGS = [
  '*50 Back',
  '*50 Breast',
  '*50 Fly',
  '50 Free',
];
const RELAY_V1_CONFIG_HEADER_ROW = 11;
// Where the exceptions and coach blocks go on a sheet that has neither yet.
// On an existing sheet they are found by label instead — see
// relayV1ExceptionFirstColumn_/relayV1CoachLabelColumn_. Widening the event
// table shifts these blocks right, and hardcoding their columns is what caused
// a second, offset copy of each block to be stamped over the coach's lists
// when 'Event #' was added.
const RELAY_V1_EXCEPTION_FIRST_COLUMN = 17;
const RELAY_V1_EXCEPTION_FIRST_DATA_ROW = 3;
const RELAY_V1_EXCEPTION_MAX_ROWS = 20;
const RELAY_V1_COACH_LABEL_COLUMN = 20;
const RELAY_V1_COACH_FIRST_DATA_ROW = 3;
const RELAY_V1_COACH_MAX_ROWS = 3;
const RELAY_V1_CONSTRAINTS = [
  ['Max counted events per swimmer', 4],
  ['Varsity events score', true],
  ['JV events score', true],
  ['Intertube relay scores', false],
  ['Intertube counts toward event limit', false],
  ['Move selected Varsity swimmers to JV', false],
  ['Move selected JV swimmers to Varsity', false],
  ['Cross-level swimmers fill after same-level swimmers', true],
];

function initializeRelayOptimizer() {
  const ui = SpreadsheetApp.getUi();
  const choice = ui.alert(
    'Set Up Relay Optimizer',
    'This archives the legacy Relay Assignments sheet, creates an editable Relay Events configuration, and builds new ID-based assignments. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (choice !== ui.Button.YES) return;

  const spreadsheet = SpreadsheetApp.getActive();
  initializeRelayOptimizer_(spreadsheet);
  const result = optimizeRelayAssignments_(spreadsheet);
  ui.alert(relayV1Summary_(result));
}

function optimizeRelayAssignments() {
  const spreadsheet = SpreadsheetApp.getActive();
  if (!spreadsheet.getSheetByName(RELAY_V1.config)) {
    SpreadsheetApp.getUi().alert(
      'Run "Set Up Relay Optimizer" first to create the editable Relay Events sheet.'
    );
    return;
  }
  SpreadsheetApp.getUi().alert(
    relayV1Summary_(optimizeRelayAssignments_(spreadsheet))
  );
}

function regenerateAllRelayAssignments() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = prepareRelayV1Assignments_(spreadsheet);
  const unlockedRelays = relayV1UnlockAllRelays_(assignments);
  const result = optimizeRelayAssignments_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `${relayV1Summary_(result)} ${unlockedRelays} relay(s) unlocked and regenerated.`
  );
}

/**
 * Clears every leg whose swimmer is no longer eligible — retired, deleted,
 * marked unavailable, or moved between Varsity and JV — without re-running the
 * optimizer. Locked relays are cleaned too and stay locked, so the coach can
 * work through the blanks by hand. Run Optimize afterwards to have the blanks
 * filled automatically instead.
 */
function refreshRelayAvailability() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const configSheet = prepareRelayV1Config_(spreadsheet);
  if (!relayV1SameConfigHeaders_(configSheet)) {
    ui.alert(
      'Run "Set Up Relay Optimizer" first to create the Relay Events sheet.'
    );
    return;
  }

  const assignments = prepareRelayV1Assignments_(spreadsheet);
  if (!relayV1DataRowCount_(assignments)) {
    ui.alert(
      'Run "Optimize Relay Assignments" first — there is nothing to refresh.'
    );
    return;
  }

  const constraints = readRelayV1Constraints_(configSheet);
  const config = readRelayV1Config_(configSheet, constraints);
  const exceptions = relayV1ReadExceptions_(configSheet);
  const coachNames = relayV1ReadCoachRelayNames_(configSheet);
  const allSwimmers = readRelayV1Swimmers_(spreadsheet);
  const swimmers = allSwimmers.filter(
    swimmer => !relayV1IsUnavailable_(swimmer, exceptions)
  );

  const numRows = relayV1DataRowCount_(assignments);
  const range = assignments.getRange(
    2,
    1,
    numRows,
    RELAY_V1_ASSIGNMENT_HEADERS.length
  );
  // Locked rows are the coach's decision and are never edited here — they get
  // a Notes entry from relayV1RefreshAssignmentsSheet_ instead. Only unlocked
  // rows have ineligible swimmers cleared, and only Optimize refills them.
  const lockColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Lock');
  const currentRows = range.getValues();
  const unlockedRows = currentRows.filter(
    row => !relayV1Boolean_(row[lockColumn])
  );
  const sanitizedUnlocked = relayV1SanitizeAssignmentRows_(
    unlockedRows,
    allSwimmers,
    config,
    constraints,
    exceptions
  );
  let unlockedIndex = 0;
  const sanitized = {
    blankedLegs: sanitizedUnlocked.blankedLegs,
    rows: currentRows.map(row =>
      relayV1Boolean_(row[lockColumn])
        ? row
        : sanitizedUnlocked.rows[unlockedIndex++]
    ),
  };

  // Blanking a leg would violate the leftover requireValueInList rule on that
  // cell, so drop the leg-name validation before writing and rebuild it after.
  RELAY_V1_LEG_NAME_COLS.forEach(column =>
    assignments.getRange(2, column, numRows, 1).clearDataValidations()
  );
  SpreadsheetApp.flush();
  range.setValues(sanitized.rows);
  applyRelayV1LegDropdowns_(
    assignments,
    swimmers,
    config,
    constraints,
    exceptions,
    coachNames
  );
  relayV1RefreshAssignmentsSheet_(spreadsheet, assignments);

  ui.alert(
    sanitized.blankedLegs
      ? `${sanitized.blankedLegs} leg(s) cleared on unlocked relays for swimmers who are no longer eligible. ` +
          'Locked relays were left exactly as they are — see the Notes column for what needs attention, ' +
          'then pick replacements from the leg dropdowns or run Optimize Relay Assignments to fill the blanks.'
      : 'Every unlocked relay leg is still filled by an eligible swimmer. Nothing to clear.'
  );
}

function refreshRelayEventExceptionControls() {
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = prepareRelayV1Config_(spreadsheet);
  formatRelayV1Config_(sheet);
  SpreadsheetApp.getUi().alert(
    'Relay Participation Exceptions is ready in columns P:R on Relay Events.'
  );
}

function applyRelayEventExceptionsAndOptimize() {
  const spreadsheet = SpreadsheetApp.getActive();
  const configSheet = prepareRelayV1Config_(spreadsheet);
  const plan = relayV1ReadExceptionPlan_(configSheet);
  const swimmers = readRelayV1Swimmers_(spreadsheet);
  const selectedSwimmers = relayV1ResolveExceptionSwimmers_(swimmers, plan);

  relayV1WriteExceptions_(configSheet, plan);
  const lockResult = relayV1LockUnaffectedRelays_(
    spreadsheet,
    selectedSwimmers,
    plan
  );
  const result = optimizeRelayAssignments_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `${relayV1Summary_(result)} ${lockResult.lockedRelays} unaffected relay(s) locked; ${lockResult.unlockedRelays} relay(s) left unlocked for the listed swimmers.`
  );
}

/**
 * Applies a meet-specific exception plan, preserves relays that do not
 * include any listed swimmer, and regenerates the remaining relays.
 *
 * Each argument is a comma-separated list of roster names. This function is
 * intentionally UI-free so it can also be run through clasp.
 */
function configureRelayMeetExceptionsAndOptimize(
  unavailableNames,
  varsityInJvNames,
  jvInVarsityNames
) {
  const spreadsheet = SpreadsheetApp.getActive();
  const configSheet = prepareRelayV1Config_(spreadsheet);
  const swimmers = readRelayV1Swimmers_(spreadsheet);
  const plan = {
    unavailable: relayV1ParseNames_(unavailableNames),
    varsityInJv: relayV1ParseNames_(varsityInJvNames),
    jvInVarsity: relayV1ParseNames_(jvInVarsityNames),
  };
  const selectedSwimmers = relayV1ResolveExceptionSwimmers_(swimmers, plan);

  relayV1WriteExceptions_(configSheet, plan);
  const lockResult = relayV1LockUnaffectedRelays_(
    spreadsheet,
    selectedSwimmers,
    plan
  );
  const result = optimizeRelayAssignments_(spreadsheet);
  return {
    ...result,
    unavailable: plan.unavailable,
    varsityInJv: plan.varsityInJv,
    jvInVarsity: plan.jvInVarsity,
    lockedRelays: lockResult.lockedRelays,
    unlockedRelays: lockResult.unlockedRelays,
  };
}

function applyOfficialRelayMeetRules() {
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = prepareRelayV1Config_(spreadsheet);
  if (!relayV1SameConfigHeaders_(sheet)) {
    SpreadsheetApp.getUi().alert(
      'Run "Set Up Relay Optimizer" first to create the Relay Events sheet.'
    );
    return;
  }

  const headerRow = relayV1ConfigHeaderRow_(sheet);
  const values = sheet
    .getRange(
      headerRow,
      1,
      sheet.getLastRow() - headerRow + 1,
      sheet.getLastColumn()
    )
    .getValues();
  const index = relayV1HeaderIndex_(values[0]);
  const constraints = readRelayV1Constraints_(sheet);
  let corrected400ImRows = 0;
  values.slice(1).forEach(row => {
    if (
      relayV1NormalizeEventName_(relayV1Cell_(row, index, 'Event')) !==
      '400imrelay'
    )
      return;
    [1, 2, 3, 4].forEach(leg => {
      row[index[`Leg ${leg} Event`]] = '100 IM';
    });
    row[index['Leg 5 Event']] = '';
    row[index['Leg 6 Event']] = '';
    corrected400ImRows++;
  });

  if (corrected400ImRows) {
    sheet
      .getRange(
        headerRow + 1,
        1,
        values.length - 1,
        RELAY_V1_CONFIG_HEADERS.length
      )
      .setValues(values.slice(1));
  }
  formatRelayV1Config_(sheet);
  SpreadsheetApp.getUi().alert(
    `Official relay strategy is active. Corrected ${corrected400ImRows} 400 IM relay row(s) to four 100 IM legs. Each swimmer is limited to ${constraints.maxCountedEvents} counted events; use the controls at the top of Relay Events to adjust scoring and cross-level eligibility.`
  );
}

/**
 * One-time (but safe to re-run) migration: adds the 'Event #' column to
 * Relay Events if it isn't there yet, numbers every row against the 2026
 * Mavericks Relays invite's official 19-event program, and reorders rows to
 * match. Preserves every existing row and its hand-edited fields (Max Teams,
 * Grade Restriction, custom rows) — only inserts a column and reorders rows,
 * never clears/reseeds the sheet.
 */
function renumberRelayEventsForMavericksInvite() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = spreadsheet.getSheetByName(RELAY_V1.config);
  if (!sheet) {
    ui.alert(
      'No "Relay Events" sheet found. Run "Set Up Relay Optimizer" first.'
    );
    return;
  }

  const result = relayV1EnsureEventNumberColumn_(sheet);
  if (!result.headerRow) {
    ui.alert(
      'Could not find the Relay Events header row. Run "Set Up Relay Optimizer" first.'
    );
    return;
  }
  formatRelayV1Config_(sheet);
  if (!result.dataRows) {
    ui.alert('Relay Events has no event rows to renumber yet.');
    return;
  }
  ui.alert(
    `${result.matched} row(s) matched against the 19-event Mavericks Relays program and renumbered. ` +
      `${result.unmatched} row(s) left unmatched — check for renamed or duplicate events and number them by hand if needed.`
  );
}

/**
 * UI-free half of the 'Event #' migration, safe to re-run and cheap when the
 * sheet is already migrated. Every entry point calls this through
 * prepareRelayV1Config_ so the sheet can never be left on the pre-'Event #'
 * layout that the column constants (RELAY_V1_EXCEPTION_FIRST_COLUMN and
 * friends) no longer describe.
 *
 * insertColumnBefore(2) shifts the whole sheet, so the exceptions and coach
 * blocks to the right of the event table travel with their data intact — they
 * are located by label afterwards (relayV1FindLabelColumn_) rather than by a
 * constant, so no rescue/rewrite is needed.
 */
function relayV1EnsureEventNumberColumn_(sheet) {
  const empty = { headerRow: 0, dataRows: 0, matched: 0, unmatched: 0 };
  const scanRows = Math.min(sheet.getLastRow(), RELAY_V1_CONFIG_HEADER_ROW + 1);
  if (scanRows < 1) return empty;

  const rows = sheet
    .getRange(1, 1, scanRows, RELAY_V1_CONFIG_HEADERS.length)
    .getDisplayValues();
  let headerRow = 0;
  let alreadyMigrated = false;
  for (let i = 0; i < rows.length; i++) {
    if (
      RELAY_V1_CONFIG_HEADERS.every(
        (header, column) => rows[i][column] === header
      )
    ) {
      headerRow = i + 1;
      alreadyMigrated = true;
      break;
    }
    if (
      RELAY_V1_CONFIG_HEADERS_LEGACY_.every(
        (header, column) => rows[i][column] === header
      )
    ) {
      headerRow = i + 1;
      break;
    }
  }
  if (!headerRow) return empty;

  if (!alreadyMigrated) {
    sheet.insertColumnBefore(2);
    sheet.getRange(headerRow, 2).setValue('Event #');
  }

  const dataRows = sheet.getLastRow() - headerRow;
  if (dataRows <= 0)
    return { headerRow, dataRows: 0, matched: 0, unmatched: 0 };

  const index = relayV1HeaderIndex_(RELAY_V1_CONFIG_HEADERS);
  const values = sheet
    .getRange(headerRow + 1, 1, dataRows, RELAY_V1_CONFIG_HEADERS.length)
    .getValues();

  let matched = 0;
  let unmatched = 0;
  values.forEach(row => {
    const eventNumber = relayV1MavericksEventNumber_(
      relayV1Cell_(row, index, 'Event'),
      relayV1Cell_(row, index, 'Level')
    );
    if (eventNumber) {
      row[index['Event #']] = eventNumber;
      matched++;
    } else {
      unmatched++;
    }
  });

  const ordered = values
    .map((row, position) => ({ row, position }))
    .sort((a, b) => {
      const aNum = a.row[index['Event #']];
      const bNum = b.row[index['Event #']];
      const aBlank = aNum === '' || aNum === null || aNum === undefined;
      const bBlank = bNum === '' || bNum === null || bNum === undefined;
      if (aBlank && bBlank) return a.position - b.position;
      if (aBlank) return 1;
      if (bBlank) return -1;
      if (aNum !== bNum) return aNum - bNum;
      return a.position - b.position;
    })
    .map(entry => entry.row);

  sheet
    .getRange(headerRow + 1, 1, ordered.length, RELAY_V1_CONFIG_HEADERS.length)
    .setValues(ordered);
  return { headerRow, dataRows, matched, unmatched };
}

function refreshRelayAssignmentsIfConfigured_() {
  const spreadsheet = SpreadsheetApp.getActive();
  if (!spreadsheet.getSheetByName(RELAY_V1.config)) return;
  try {
    optimizeRelayAssignments_(spreadsheet);
  } catch (error) {
    console.error('Relay refresh skipped:', error);
  }
}

function refreshRelayNamesFromRoster_(spreadsheet, rename) {
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || assignments.getLastRow() < 2) {
    return { ok: false, changedCells: 0, unresolvedIds: 0, fallbackCells: 0 };
  }
  if (relayV1SameHeaders_(assignments, RELAY_V1_ASSIGNMENT_HEADERS)) {
    return relayV1RefreshAssignmentNamesFromRoster_(
      spreadsheet,
      assignments,
      rename
    );
  }
  return relayV1RefreshLegacyAssignmentNames_(assignments, rename);
}

function relayV1RosterNamesById_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(RELAY_V1.roster);
  if (!roster || roster.getLastRow() < 2) return new Map();
  const values = roster.getDataRange().getValues();
  const index = relayV1HeaderIndex_(values[0]);
  const idColumn = index['Swimmer ID'];
  const nameColumn = index.Name;
  if (idColumn === undefined || nameColumn === undefined) return new Map();
  const names = new Map();
  values.slice(1).forEach(row => {
    const id = String(row[idColumn] || '').trim();
    const name = String(row[nameColumn] || '').trim();
    if (id && name) names.set(id, name);
  });
  return names;
}

function relayV1RefreshAssignmentNamesFromRoster_(
  spreadsheet,
  assignments,
  rename
) {
  const namesById = relayV1RosterNamesById_(spreadsheet);
  if (!namesById.size) {
    return { ok: false, changedCells: 0, unresolvedIds: 0, fallbackCells: 0 };
  }

  const configSheet = spreadsheet.getSheetByName(RELAY_V1.config);
  const constraints = configSheet
    ? readRelayV1Constraints_(configSheet)
    : { maxCountedEvents: RELAY_V1_MAX_COMPETITOR_EVENTS };
  const config = configSheet
    ? readRelayV1Config_(configSheet, constraints)
    : [];
  const eventByKey = new Map(
    config.map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event,
    ])
  );
  const values = assignments
    .getRange(
      2,
      1,
      relayV1DataRowCount_(assignments),
      RELAY_V1_ASSIGNMENT_HEADERS.length
    )
    .getValues();
  const oldName = String((rename && rename.oldName) || '').trim();
  const newName = String((rename && rename.newName) || '').trim();
  let changedCells = 0;
  let unresolvedIds = 0;
  let fallbackCells = 0;

  values.forEach(row => {
    const eventName = String(row[1] || '').trim();
    const level = relayV1Level_(row[3]);
    const gender = relayV1Gender_(row[4]);
    const event = eventByKey.get(`${eventName}|${level}|${gender}`) || {
      event: eventName,
      legs: [],
    };
    RELAY_V1_LEG_ID_COLS_0.forEach((idColumn, legIndex) => {
      const nameColumn = RELAY_V1_LEG_NAME_COLS_0[legIndex];
      const id = String(row[idColumn] || '').trim();
      const currentDisplay = String(row[nameColumn] || '').trim();
      if (id) {
        const currentName = namesById.get(id);
        if (!currentName) {
          if (currentDisplay) unresolvedIds++;
          return;
        }
        const displayName = relayV1LegDisplayName_(
          event,
          legIndex,
          currentName
        );
        if (row[nameColumn] !== displayName) {
          row[nameColumn] = displayName;
          changedCells++;
        }
        return;
      }
      if (
        oldName &&
        newName &&
        !relayV1IsCoachesRelay_(eventName) &&
        relayV1RawSwimmerName_(currentDisplay).trim() === oldName
      ) {
        row[nameColumn] = currentDisplay.replace(oldName, newName);
        changedCells++;
        fallbackCells++;
      }
    });
  });

  const rowCount = Math.max(assignments.getMaxRows() - 1, values.length, 1);
  RELAY_V1_LEG_NAME_COLS_0.forEach(column => {
    assignments.getRange(2, column + 1, rowCount, 1).clearDataValidations();
  });
  SpreadsheetApp.flush();
  if (changedCells) {
    assignments
      .getRange(2, 1, values.length, RELAY_V1_ASSIGNMENT_HEADERS.length)
      .setValues(values);
  }

  let validationRefreshed = false;
  if (
    configSheet &&
    typeof readRelayV1Swimmers_ === 'function' &&
    typeof applyRelayV1LegDropdowns_ === 'function'
  ) {
    const exceptions = relayV1ReadExceptions_(configSheet);
    const swimmers = readRelayV1Swimmers_(spreadsheet).filter(
      swimmer => !relayV1IsUnavailable_(swimmer, exceptions)
    );
    applyRelayV1LegDropdowns_(
      assignments,
      swimmers,
      config,
      constraints,
      exceptions,
      relayV1ReadCoachRelayNames_(configSheet)
    );
    validationRefreshed = true;
  }

  const summary = relayV1RefreshAssignmentsSheet_(spreadsheet, assignments);
  return {
    ok: true,
    changedCells,
    unresolvedIds,
    fallbackCells,
    validationRefreshed,
    swimmerCount: summary && summary.swimmerCount ? summary.swimmerCount : 0,
  };
}

function relayV1RefreshLegacyAssignmentNames_(assignments, rename) {
  const oldName = String((rename && rename.oldName) || '').trim();
  const newName = String((rename && rename.newName) || '').trim();
  if (!oldName || !newName || oldName === newName) {
    return {
      ok: false,
      legacy: true,
      changedCells: 0,
      unresolvedIds: 0,
      fallbackCells: 0,
    };
  }
  const values = assignments.getDataRange().getValues();
  const headerRow = values.findIndex(
    row =>
      String(row[0] || '').trim() === 'Event' &&
      row.some(value => /^Leg \d+$/.test(String(value || '').trim()))
  );
  if (headerRow === -1) {
    return {
      ok: false,
      legacy: true,
      changedCells: 0,
      unresolvedIds: 0,
      fallbackCells: 0,
    };
  }
  const legColumns = values[headerRow]
    .map((value, column) =>
      /^Leg \d+$/.test(String(value || '').trim()) ? column : -1
    )
    .filter(column => column !== -1);
  let changedCells = 0;
  for (let rowIndex = headerRow + 1; rowIndex < values.length; rowIndex++) {
    legColumns.forEach(column => {
      const display = String(values[rowIndex][column] || '').trim();
      const rawName = relayV1RawSwimmerName_(display);
      if (rawName !== oldName) return;
      values[rowIndex][column] = display.replace(rawName, newName);
      changedCells++;
    });
  }
  const firstDataRow = headerRow + 2;
  const dataRowCount = values.length - headerRow - 1;
  if (changedCells && dataRowCount > 0) {
    assignments
      .getRange(firstDataRow, 1, dataRowCount, values[headerRow].length)
      .setValues(values.slice(headerRow + 1));
  }
  legColumns.forEach(column => {
    assignments
      .getRange(firstDataRow, column + 1, Math.max(dataRowCount, 1), 1)
      .clearDataValidations();
  });
  return {
    ok: true,
    legacy: true,
    changedCells,
    unresolvedIds: 0,
    fallbackCells: changedCells,
    validationRefreshed: false,
  };
}

function initializeRelayOptimizer_(spreadsheet) {
  const config = prepareRelayV1Config_(spreadsheet);
  if (!relayV1SameConfigHeaders_(config)) {
    config.clear();
    relayV1EnsureConfigLayout_(config);
    config
      .getRange(
        RELAY_V1_CONFIG_HEADER_ROW,
        1,
        1,
        RELAY_V1_CONFIG_HEADERS.length
      )
      .setValues([RELAY_V1_CONFIG_HEADERS]);
    const defaults = relayV1DefaultEvents_();
    config
      .getRange(
        RELAY_V1_CONFIG_HEADER_ROW + 1,
        1,
        defaults.length,
        RELAY_V1_CONFIG_HEADERS.length
      )
      .setValues(defaults);
  }
  relayV1EnsureConfigLayout_(config);
  relayV1EnsureCoachesRelayConfig_(config);
  formatRelayV1Config_(config);
  prepareRelayV1Assignments_(spreadsheet);
}

function prepareRelayV1Config_(spreadsheet) {
  const config =
    spreadsheet.getSheetByName(RELAY_V1.config) ||
    spreadsheet.insertSheet(RELAY_V1.config);
  // Must run before the exception/coach blocks are written: it is what puts the
  // sheet on the layout those blocks' columns are computed against.
  relayV1EnsureEventNumberColumn_(config);
  relayV1EnsureConfigLayout_(config);
  relayV1EnsureExceptionControls_(config);
  relayV1EnsureCoachRelayControls_(config);
  relayV1EnsureCoachesRelayConfig_(config);
  return config;
}

function relayV1EnsureConfigLayout_(sheet) {
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  if (headerRow && headerRow < RELAY_V1_CONFIG_HEADER_ROW) {
    sheet.insertRowsBefore(headerRow, RELAY_V1_CONFIG_HEADER_ROW - headerRow);
  }

  // Carry existing settings over by label, not by row position: a positional
  // read silently re-labels every toggle if the sheet's row order ever differs
  // from RELAY_V1_CONSTRAINTS (older layouts used different wording).
  const existing = new Map(
    sheet
      .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 2)
      .getValues()
      .map(row => [String(row[0] || '').trim(), row[1]])
  );
  const values = RELAY_V1_CONSTRAINTS.map(([label, defaultValue]) => [
    label,
    existing.get(label) === undefined || existing.get(label) === ''
      ? defaultValue
      : existing.get(label),
  ]);
  sheet.getRange(1, 1).setValue('Relay Optimizer Constraints');
  sheet
    .getRange(2, 2)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireNumberBetween(1, 12)
        .setAllowInvalid(false)
        .build()
    );
  // insertCheckboxes() rather than a requireCheckbox() rule, because it also
  // coerces cells that have lost their checkbox and are sitting as bare
  // TRUE/FALSE text. It blanks the values it touches, so write the settings
  // back afterwards.
  sheet.getRange(3, 2, values.length - 1, 1).insertCheckboxes();
  sheet.getRange(2, 1, values.length, 2).setValues(values);
}

// The exceptions and coach blocks sit to the right of the event table, so their
// columns shift every time the table gains one (as 'Event #' did). Find them by
// their own header labels instead of trusting the constants, and fall back to
// the constants only when the block has not been written yet. Without this, a
// widened event table silently writes a second, offset copy of each block on
// top of the coach's existing lists.
function relayV1FindLabelColumn_(sheet, row, label) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1 || sheet.getLastRow() < row) return 0;
  const values = sheet.getRange(row, 1, 1, lastColumn).getDisplayValues()[0];
  const column = values.findIndex(
    value => String(value || '').trim() === label
  );
  return column === -1 ? 0 : column + 1;
}

function relayV1ExceptionFirstColumn_(sheet) {
  return (
    relayV1FindLabelColumn_(sheet, 2, 'Unavailable for this meet') ||
    relayV1FindLabelColumn_(sheet, 1, 'Relay Participation Exceptions') ||
    RELAY_V1_EXCEPTION_FIRST_COLUMN
  );
}

function relayV1CoachLabelColumn_(sheet) {
  return (
    relayV1FindLabelColumn_(sheet, 2, 'Slot') ||
    relayV1FindLabelColumn_(sheet, 1, 'Coaches Relay Pre-fill') ||
    RELAY_V1_COACH_LABEL_COLUMN
  );
}

function relayV1EnsureExceptionControls_(sheet) {
  const firstColumn = relayV1ExceptionFirstColumn_(sheet);
  const choiceRange = sheet.getRange(
    RELAY_V1_EXCEPTION_FIRST_DATA_ROW,
    firstColumn,
    RELAY_V1_EXCEPTION_MAX_ROWS,
    3
  );
  const swimmerNames = relayV1RosterNamesForExceptions_(sheet.getParent());

  sheet
    .getRange(1, firstColumn, 1, 3)
    .setValues([['Relay Participation Exceptions', '', '']])
    .setBackground('#0b5394')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet
    .getRange(2, firstColumn, 1, 3)
    .setValues([
      [
        'Unavailable for this meet',
        'Varsity to JV automatic',
        'JV to Varsity automatic',
      ],
    ])
    .setBackground('#cfe2f3')
    .setFontWeight('bold')
    .setWrap(true);
  sheet
    .getRange(1, firstColumn)
    .setNote(
      'Choose up to 20 swimmers per column. Unavailable swimmers are excluded from relay assignments and dropdowns. Listed cross-level swimmers compete only at their selected level during optimization. Run Apply Relay Participation Exceptions after changing these lists to refresh the affected relays.'
    );
  [firstColumn, firstColumn + 1, firstColumn + 2].forEach(column =>
    sheet.setColumnWidth(column, 210)
  );

  if (!swimmerNames.length) {
    choiceRange.clearDataValidations();
    return;
  }

  choiceRange.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(swimmerNames)
      .setAllowInvalid(false)
      .build()
  );
}

function relayV1EnsureCoachRelayControls_(sheet) {
  const labelColumn = relayV1CoachLabelColumn_(sheet);
  const nameColumn = labelColumn + 1;
  const coachRows = Array.from(
    { length: RELAY_V1_COACH_MAX_ROWS },
    (_, index) => [`Coach ${index + 1}`]
  );

  // A misaligned block (see relayV1FindLabelColumn_) can stamp the slot labels
  // straight over the coach names. Drop a "name" that is really just its own
  // slot label so the coach re-enters it rather than fielding a swimmer called
  // "Coach 2".
  const nameRange = sheet.getRange(
    RELAY_V1_COACH_FIRST_DATA_ROW,
    nameColumn,
    RELAY_V1_COACH_MAX_ROWS,
    1
  );
  const names = nameRange.getDisplayValues();
  if (
    names.some(
      (row, index) => String(row[0] || '').trim() === `Coach ${index + 1}`
    )
  ) {
    nameRange.setValues(
      names.map((row, index) =>
        String(row[0] || '').trim() === `Coach ${index + 1}` ? [''] : row
      )
    );
  }

  sheet
    .getRange(1, labelColumn, 1, 2)
    .setValues([['Coaches Relay Pre-fill', '']])
    .setBackground('#0b5394')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet
    .getRange(2, labelColumn, 1, 2)
    .setValues([['Slot', 'Coach name']])
    .setBackground('#cfe2f3')
    .setFontWeight('bold');
  sheet
    .getRange(
      RELAY_V1_COACH_FIRST_DATA_ROW,
      labelColumn,
      RELAY_V1_COACH_MAX_ROWS,
      1
    )
    .setValues(coachRows)
    .setFontWeight('bold');
  sheet
    .getRange(1, labelColumn)
    .setNote(
      'Enter up to three coach names. An active All Coaches Relay pre-fills these names, and every coach plus every active swimmer is selectable in that relay.'
    );
  sheet.setColumnWidth(labelColumn, 100);
  sheet.setColumnWidth(nameColumn, 210);
}

function relayV1ReadCoachRelayNames_(sheet) {
  const names = sheet
    .getRange(
      RELAY_V1_COACH_FIRST_DATA_ROW,
      relayV1CoachLabelColumn_(sheet) + 1,
      RELAY_V1_COACH_MAX_ROWS,
      1
    )
    .getDisplayValues()
    .flat()
    .map(name => String(name || '').trim())
    .filter(Boolean);
  const uniqueNames = new Map();
  names.forEach(name => {
    const key = relayV1NameKey_(name);
    if (!uniqueNames.has(key)) uniqueNames.set(key, name);
  });
  return Array.from(uniqueNames.values());
}

function relayV1EnsureCoachesRelayConfig_(sheet) {
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  if (!headerRow) return;

  const headers = sheet
    .getRange(headerRow, 1, 1, RELAY_V1_CONFIG_HEADERS.length)
    .getValues()[0];
  const index = relayV1HeaderIndex_(headers);
  const coachNames = relayV1ReadCoachRelayNames_(sheet);
  const lastRow = sheet.getLastRow();
  const dataRows = Math.max(lastRow - headerRow, 0);
  const values = dataRows
    ? sheet
        .getRange(headerRow + 1, 1, dataRows, RELAY_V1_CONFIG_HEADERS.length)
        .getValues()
    : [];
  const rowIndex = values.findIndex(
    row =>
      relayV1NormalizeEventName_(relayV1Cell_(row, index, 'Event')) ===
      'allcoachesrelay'
  );
  const row =
    rowIndex === -1
      ? Array(RELAY_V1_CONFIG_HEADERS.length).fill('')
      : values[rowIndex];

  row[index.Priority] =
    Number(row[index.Priority]) ||
    values.reduce(
      (highest, candidate) =>
        Math.max(highest, Number(candidate[index.Priority]) || 0),
      0
    ) + 1;
  row[index.Active] = true;
  row[index.Event] = 'All Coaches Relay';
  row[index.Level] = 'Any';
  row[index.Gender] = 'Mixed';
  if (index['Event #'] !== undefined) {
    row[index['Event #']] =
      RELAY_V1_MAVERICKS_EVENT_NUMBERS_['allcoachesrelay|Any'] || '';
  }
  RELAY_V1_COACHES_RELAY_LEGS.forEach((legEvent, legIndex) => {
    row[index[`Leg ${legIndex + 1} Event`]] = legEvent;
  });
  [5, 6].forEach(leg => {
    row[index[`Leg ${leg} Event`]] = '';
  });
  row[index['Grade Restriction']] = '';
  row[index['Max Teams']] = 1;
  row[index['Max Relay Count']] = 4;

  if (rowIndex === -1) {
    sheet
      .getRange(headerRow + dataRows + 1, 1, 1, RELAY_V1_CONFIG_HEADERS.length)
      .setValues([row]);
  } else {
    sheet
      .getRange(headerRow + rowIndex + 1, 1, 1, RELAY_V1_CONFIG_HEADERS.length)
      .setValues([row]);
  }
}

function relayV1RosterNamesForExceptions_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(RELAY_V1.roster);
  if (!roster || roster.getLastRow() < 2) return [];

  const values = roster.getDataRange().getValues();
  const index = relayV1HeaderIndex_(values[0]);
  const activeColumn = index.Active;
  return Array.from(
    new Set(
      values
        .slice(1)
        .filter(
          row =>
            activeColumn === undefined || relayV1Boolean_(row[activeColumn])
        )
        .map(row => String(relayV1Cell_(row, index, 'Name') || '').trim())
        .filter(Boolean)
    )
  ).sort((left, right) => left.localeCompare(right));
}

function relayV1ReadExceptions_(sheet) {
  const plan = relayV1ReadExceptionPlan_(sheet);
  const namesAt = key =>
    new Set(
      (plan[key] || []).map(name => relayV1NameKey_(name)).filter(Boolean)
    );

  return {
    unavailable: namesAt('unavailable'),
    varsityInJv: namesAt('varsityInJv'),
    jvInVarsity: namesAt('jvInVarsity'),
  };
}

function relayV1ReadExceptionPlan_(sheet) {
  const values = sheet
    .getRange(
      RELAY_V1_EXCEPTION_FIRST_DATA_ROW,
      relayV1ExceptionFirstColumn_(sheet),
      RELAY_V1_EXCEPTION_MAX_ROWS,
      3
    )
    .getDisplayValues();
  return {
    unavailable: values.map(row => String(row[0] || '').trim()).filter(Boolean),
    varsityInJv: values.map(row => String(row[1] || '').trim()).filter(Boolean),
    jvInVarsity: values.map(row => String(row[2] || '').trim()).filter(Boolean),
  };
}

function relayV1ParseNames_(value) {
  return String(value || '')
    .split(',')
    .map(name => name.trim())
    .filter(Boolean);
}

function relayV1ResolveExceptionSwimmers_(swimmers, plan) {
  const swimmersByName = new Map(
    swimmers.map(swimmer => [relayV1NameKey_(swimmer.name), swimmer])
  );
  const selected = [
    ...plan.unavailable,
    ...plan.varsityInJv,
    ...plan.jvInVarsity,
  ];
  const missing = selected.filter(
    name => !swimmersByName.has(relayV1NameKey_(name))
  );
  if (missing.length)
    throw new Error(
      `These names are not active swimmers in the Swimmers sheet: ${missing.join(', ')}.`
    );

  const invalidVarsityInJv = plan.varsityInJv.filter(
    name => swimmersByName.get(relayV1NameKey_(name)).level !== 'Varsity'
  );
  if (invalidVarsityInJv.length)
    throw new Error(
      `Varsity-to-JV selections must be Varsity swimmers: ${invalidVarsityInJv.join(', ')}.`
    );

  const invalidJvInVarsity = plan.jvInVarsity.filter(
    name => swimmersByName.get(relayV1NameKey_(name)).level !== 'JV'
  );
  if (invalidJvInVarsity.length)
    throw new Error(
      `JV-to-Varsity selections must be JV swimmers: ${invalidJvInVarsity.join(', ')}.`
    );

  return selected.map(name => swimmersByName.get(relayV1NameKey_(name)));
}

function relayV1WriteExceptions_(sheet, plan) {
  const values = Array.from(
    { length: RELAY_V1_EXCEPTION_MAX_ROWS },
    (_, index) => [
      plan.unavailable[index] || '',
      plan.varsityInJv[index] || '',
      plan.jvInVarsity[index] || '',
    ]
  );
  sheet
    .getRange(
      RELAY_V1_EXCEPTION_FIRST_DATA_ROW,
      relayV1ExceptionFirstColumn_(sheet),
      RELAY_V1_EXCEPTION_MAX_ROWS,
      3
    )
    .setValues(values);
  relayV1SetConstraintValue_(
    sheet,
    'Move selected Varsity swimmers to JV',
    plan.varsityInJv.length > 0
  );
  relayV1SetConstraintValue_(
    sheet,
    'Move selected JV swimmers to Varsity',
    plan.jvInVarsity.length > 0
  );
}

function relayV1SetConstraintValue_(sheet, label, value) {
  const labels = sheet
    .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 1)
    .getDisplayValues()
    .flat();
  const rowOffset = labels.indexOf(label);
  if (rowOffset === -1)
    throw new Error(`Missing Relay Events constraint: ${label}.`);
  sheet.getRange(rowOffset + 2, 2).setValue(value);
}

function relayV1NameKey_(name) {
  return String(name || '')
    .trim()
    .toLocaleLowerCase();
}

function relayV1IsUnavailable_(swimmer, exceptions) {
  return !!(
    exceptions &&
    exceptions.unavailable &&
    exceptions.unavailable.has(relayV1NameKey_(swimmer.name))
  );
}

function relayV1ConfigHeaderRow_(sheet) {
  if (
    sheet.getLastRow() < 1 ||
    sheet.getLastColumn() < RELAY_V1_CONFIG_HEADERS.length
  )
    return 0;
  const rows = sheet
    .getRange(
      1,
      1,
      Math.min(sheet.getLastRow(), RELAY_V1_CONFIG_HEADER_ROW + 1),
      RELAY_V1_CONFIG_HEADERS.length
    )
    .getDisplayValues();
  const index = rows.findIndex(row =>
    RELAY_V1_CONFIG_HEADERS.every((header, column) => row[column] === header)
  );
  return index === -1 ? 0 : index + 1;
}

function relayV1SameConfigHeaders_(sheet) {
  return !!relayV1ConfigHeaderRow_(sheet);
}

function readRelayV1Constraints_(sheet) {
  const values = sheet
    .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 2)
    .getValues();
  const valuesByLabel = new Map(
    values.map(row => [String(row[0] || '').trim(), row[1]])
  );
  const valueFor = (label, defaultValue) =>
    valuesByLabel.has(label) ? valuesByLabel.get(label) : defaultValue;
  return {
    maxCountedEvents: Math.max(
      1,
      Math.floor(
        Number(valueFor('Max counted events per swimmer', 4)) ||
          RELAY_V1_MAX_COMPETITOR_EVENTS
      )
    ),
    varsityEventsScore: relayV1Boolean_(valueFor('Varsity events score', true)),
    jvEventsScore: relayV1Boolean_(valueFor('JV events score', true)),
    intertubeRelayScores: relayV1Boolean_(
      valueFor('Intertube relay scores', false)
    ),
    intertubeCountsTowardEventLimit: relayV1Boolean_(
      valueFor('Intertube counts toward event limit', false)
    ),
    allowVarsityInJv: relayV1Boolean_(
      valueFor(
        'Move selected Varsity swimmers to JV',
        valueFor(
          'Allow selected Varsity swimmers in JV dropdowns',
          valueFor('Allow Varsity swimmers in JV events', false)
        )
      )
    ),
    allowJvInVarsity: relayV1Boolean_(
      valueFor(
        'Move selected JV swimmers to Varsity',
        valueFor(
          'Allow selected JV swimmers in Varsity dropdowns',
          valueFor('Allow JV swimmers in Varsity events', false)
        )
      )
    ),
    crossLevelFillAfterSameLevel: relayV1Boolean_(
      valueFor('Cross-level swimmers fill after same-level swimmers', true)
    ),
  };
}

function relayV1DefaultEvents_() {
  const groups = [
    ['Varsity', 'M'],
    ['Varsity', 'F'],
    ['JV', 'M'],
    ['JV', 'F'],
  ];
  const varsityOnly = [
    ['Varsity', 'M'],
    ['Varsity', 'F'],
  ];
  const anyLevel = [
    ['Any', 'M'],
    ['Any', 'F'],
  ];
  const legs6_ = values => {
    const padded = values.slice(0, RELAY_V1_MAX_LEGS);
    while (padded.length < RELAY_V1_MAX_LEGS) padded.push('');
    return padded;
  };

  const rows = [];
  let priority = 1;
  const addEvent_ = (name, groupList, legValues, options) => {
    const opts = options || {};
    groupList.forEach(([level, gender]) => {
      rows.push([
        priority++,
        relayV1MavericksEventNumber_(name, level) || '',
        true,
        name,
        level,
        gender,
        ...legs6_(legValues),
        opts.gradeRestriction || '',
        opts.maxTeams || 1,
        opts.maxRelayCount || 4,
      ]);
    });
  };

  addEvent_('200 Medley Relay', groups, [
    '*50 Back',
    '*50 Breast',
    '*50 Fly',
    '50 Free',
  ]);
  addEvent_('200 Fly Relay', groups, [
    '*50 Fly',
    '*50 Fly',
    '*50 Fly',
    '*50 Fly',
  ]);
  addEvent_('200 Breast Relay', groups, [
    '*50 Breast',
    '*50 Breast',
    '*50 Breast',
    '*50 Breast',
  ]);
  addEvent_('200 Back Relay', groups, [
    '*50 Back',
    '*50 Back',
    '*50 Back',
    '*50 Back',
  ]);
  addEvent_('200 Free Relay', groups, [
    '50 Free',
    '50 Free',
    '50 Free',
    '50 Free',
  ]);
  addEvent_('400 Free Relay', groups, [
    '100 Free',
    '100 Free',
    '100 Free',
    '100 Free',
  ]);
  addEvent_('400 IM Relay', groups, ['100 IM', '100 IM', '100 IM', '100 IM']);
  addEvent_('350 Free Relay', varsityOnly, ['50 Free', '100 Free', '200 Free']);
  addEvent_('Intertube Relay', varsityOnly, [
    '*25 Free',
    '*25 Free',
    '*25 Free',
    '*25 Free',
    '*25 Free',
    '*25 Free',
  ]);
  addEvent_(
    '200 Mixed Medley Relay',
    [['Varsity', 'Mixed']],
    ['*50 Back', '*50 Breast', '*50 Fly', '50 Free']
  );
  addEvent_(
    '200 Frosh Free Relay',
    anyLevel,
    ['50 Free', '50 Free', '50 Free', '50 Free'],
    { gradeRestriction: '9' }
  );
  rows.push([
    priority++,
    RELAY_V1_MAVERICKS_EVENT_NUMBERS_['allcoachesrelay|Any'] || '',
    false,
    'All Coaches Relay',
    'Any',
    'Mixed',
    ...legs6_(RELAY_V1_COACHES_RELAY_LEGS),
    '',
    1,
    4,
  ]);
  return rows;
}

function prepareRelayV1Assignments_(spreadsheet) {
  let assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (
    assignments &&
    !relayV1SameHeaders_(assignments, RELAY_V1_ASSIGNMENT_HEADERS)
  ) {
    assignments.setName(
      `${RELAY_V1.assignments} Legacy ${Utilities.formatDate(
        new Date(),
        Session.getScriptTimeZone(),
        'yyyy-MM-dd HHmmss'
      )}`
    );
    assignments.hideSheet();
    assignments = null;
  }
  if (!assignments) assignments = spreadsheet.insertSheet(RELAY_V1.assignments);
  if (
    assignments.getLastRow() === 0 ||
    !relayV1SameHeaders_(assignments, RELAY_V1_ASSIGNMENT_HEADERS)
  ) {
    assignments.clear();
    assignments
      .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
      .setValues([RELAY_V1_ASSIGNMENT_HEADERS]);
  }
  formatRelayV1Assignments_(assignments);
  return assignments;
}

function optimizeRelayAssignments_(spreadsheet) {
  const configSheet = prepareRelayV1Config_(spreadsheet);
  if (!configSheet) throw new Error('Missing Relay Events configuration.');
  if (!relayV1SameConfigHeaders_(configSheet))
    throw new Error('Relay Events configuration is missing its event table.');
  const constraints = readRelayV1Constraints_(configSheet);
  const config = readRelayV1Config_(configSheet, constraints);
  const exceptions = relayV1ReadExceptions_(configSheet);
  const coachNames = relayV1ReadCoachRelayNames_(configSheet);
  const allSwimmers = readRelayV1Swimmers_(spreadsheet);
  const swimmers = allSwimmers.filter(
    swimmer => !relayV1IsUnavailable_(swimmer, exceptions)
  );
  const assignments = prepareRelayV1Assignments_(spreadsheet);
  const sanitized = relayV1SanitizeAssignmentRows_(
    readLockedRelayV1Rows_(assignments),
    allSwimmers,
    config,
    constraints,
    exceptions
  );
  const lockedRows = sanitized.rows;
  const lockedByRelayId = new Map(lockedRows.map(row => [row[0], row]));
  // Count loads only after sanitizing, so swimmers who were just blanked out of
  // a locked relay do not keep consuming an event slot.
  const loads = new Map();
  lockedRows.forEach(row => {
    const event = relayV1AssignmentEvent_(row, config);
    if (!event || !event.countsTowardEventLimit) return;
    relayV1LegIds_(row).forEach(id => {
      if (id) loads.set(id, (loads.get(id) || 0) + 1);
    });
  });

  const outputRows = [];
  let assignedRelays = 0;
  let warnings = 0;
  config.forEach(event => {
    for (let team = 1; team <= event.maxTeams; team++) {
      const relayId = relayV1Id_(event, team);
      const locked = lockedByRelayId.get(relayId);
      if (locked) {
        // A locked relay is untouchable, full stop. The optimizer used to top up
        // blank legs on locked rows; that made "locked" mean "mostly locked",
        // and a coach who deliberately left a leg open to fill by hand would
        // find it filled for them. Unlock the row to have it optimized.
        outputRows.push(locked);
        continue;
      }
      const result = buildRelayV1Team_(
        event,
        team,
        swimmers,
        loads,
        exceptions,
        coachNames
      );
      outputRows.push(result.row);
      assignedRelays++;
      if (result.warning) warnings++;
    }
  });

  // The NOT SWIMMING block sits below the grid with its own merges and fills;
  // clearContents() would leave those behind. Drop it before the rewrite and
  // let relayV1RefreshAssignmentsSheet_ rebuild it against the new lineup.
  relayV1ClearUnassignedBlock_(assignments);
  assignments.clearContents();
  // Leftover per-cell dropdown validation from a prior optimize run (e.g. a
  // run with fewer rows/different event-to-row mapping) is NOT removed by
  // clearContents(). Clear it explicitly before writing new values, or a
  // stale "requireValueInList" rule on a reused row can reject a perfectly
  // valid swimmer name for the new event now occupying that row and throw
  // "The data you entered ... violates the data validation rules".
  assignments
    .getRange(
      1,
      1,
      assignments.getMaxRows(),
      RELAY_V1_ASSIGNMENT_HEADERS.length
    )
    .clearDataValidations();
  assignments
    .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .setValues([RELAY_V1_ASSIGNMENT_HEADERS]);
  if (outputRows.length) {
    assignments
      .getRange(2, 1, outputRows.length, RELAY_V1_ASSIGNMENT_HEADERS.length)
      .setValues(outputRows);
  }
  formatRelayV1Assignments_(assignments);
  applyRelayV1LegDropdowns_(
    assignments,
    swimmers,
    config,
    constraints,
    exceptions,
    coachNames
  );
  relayV1RefreshAssignmentsSheet_(spreadsheet, assignments);
  return {
    assignedRelays,
    lockedRelays: lockedRows.length,
    warnings,
    blankedLegs: sanitized.blankedLegs,
  };
}

function readRelayV1Config_(sheet, constraints) {
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  if (!headerRow) return [];
  const settings = constraints || readRelayV1Constraints_(sheet);
  const values = sheet
    .getRange(
      headerRow,
      1,
      sheet.getLastRow() - headerRow + 1,
      sheet.getLastColumn()
    )
    .getValues();
  const index = relayV1HeaderIndex_(values[0]);
  return values
    .slice(1)
    .map(row => ({
      priority: Number(relayV1Cell_(row, index, 'Priority')) || 999,
      active: relayV1Boolean_(relayV1Cell_(row, index, 'Active')),
      event: String(relayV1Cell_(row, index, 'Event') || '').trim(),
      level: relayV1Level_(relayV1Cell_(row, index, 'Level')),
      gender: relayV1Gender_(relayV1Cell_(row, index, 'Gender')),
      // Leg N Event columns are front-packed: trailing blanks mean the event
      // uses fewer than RELAY_V1_MAX_LEGS legs (e.g. a 3-leg 350 Free Relay).
      legs: [1, 2, 3, 4, 5, 6]
        .map(leg =>
          String(relayV1Cell_(row, index, `Leg ${leg} Event`) || '').trim()
        )
        .filter(Boolean),
      gradeRestriction: String(
        relayV1Cell_(row, index, 'Grade Restriction') || ''
      ).trim(),
      maxTeams: Math.max(
        1,
        Math.floor(Number(relayV1Cell_(row, index, 'Max Teams')) || 1)
      ),
      maxRelayCount: Math.max(
        1,
        Math.floor(Number(relayV1Cell_(row, index, 'Max Relay Count')) || 4)
      ),
      countsTowardEventLimit: relayV1CountsTowardEventLimit_(
        relayV1Cell_(row, index, 'Event'),
        settings
      ),
      scoringWeight: relayV1ScoringWeight_(
        relayV1Cell_(row, index, 'Event'),
        relayV1Cell_(row, index, 'Level'),
        settings
      ),
      constraints: settings,
    }))
    .filter(
      event =>
        event.active &&
        event.event &&
        event.level &&
        event.gender &&
        event.legs.length > 0
    )
    .sort((left, right) => {
      const restrictionDifference =
        Number(Boolean(right.gradeRestriction)) -
        Number(Boolean(left.gradeRestriction));
      if (restrictionDifference) return restrictionDifference;
      const scoringDifference = right.scoringWeight - left.scoringWeight;
      return scoringDifference || left.priority - right.priority;
    });
}

function readRelayV1Swimmers_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(RELAY_V1.roster);
  const tryouts = spreadsheet.getSheetByName(RELAY_V1.tryouts);
  if (!roster || !tryouts)
    throw new Error(
      'Swimmers and Tryouts are required for relay optimization.'
    );

  const rosterValues = roster.getDataRange().getValues();
  const rosterIndex = relayV1HeaderIndex_(rosterValues[0]);
  const timesById = readRelayV1TryoutTimes_(tryouts);
  const jvRanksById = readRelayV1JvRanks_(spreadsheet);
  const currentYear = new Date().getFullYear();
  return rosterValues
    .slice(1)
    .map(row => {
      const id = String(
        relayV1Cell_(row, rosterIndex, 'Swimmer ID') || ''
      ).trim();
      return {
        id,
        name: String(relayV1Cell_(row, rosterIndex, 'Name') || '').trim(),
        gender: relayV1Gender_(relayV1Cell_(row, rosterIndex, 'Gender')),
        level: relayV1Level_(relayV1Cell_(row, rosterIndex, 'Level')),
        active: relayV1Boolean_(relayV1Cell_(row, rosterIndex, 'Active')),
        grade: relayV1Grade_(
          relayV1Cell_(row, rosterIndex, 'Grad Year'),
          currentYear
        ),
        times: timesById.get(id) || new Map(),
        jvRank: jvRanksById.get(id) || Infinity,
      };
    })
    .filter(
      swimmer =>
        swimmer.id &&
        swimmer.name &&
        swimmer.active &&
        swimmer.gender &&
        swimmer.level &&
        swimmer.level !== 'Unknown'
    );
}

function readRelayV1TryoutTimes_(tryouts) {
  const values = tryouts.getDataRange().getValues();
  const index = relayV1HeaderIndex_(values[0]);
  const timesById = new Map();
  values.slice(1).forEach(row => {
    const id = String(relayV1Cell_(row, index, 'Swimmer ID') || '').trim();
    if (!id) return;
    const times = new Map();
    Object.keys(index).forEach(header => {
      const seconds = relayV1TimeToSeconds_(relayV1Cell_(row, index, header));
      if (seconds !== null) times.set(header, seconds);
    });
    timesById.set(id, times);
  });
  return timesById;
}

function readRelayV1JvRanks_(spreadsheet) {
  const rankings = spreadsheet.getSheetByName('JV Rankings Data');
  if (!rankings || rankings.getLastRow() < 2) return new Map();
  const values = rankings.getDataRange().getValues();
  const index = relayV1HeaderIndex_(values[0]);
  const ranksById = new Map();
  values.slice(1).forEach(row => {
    const id = String(relayV1Cell_(row, index, 'Swimmer ID') || '').trim();
    const rank = Number(relayV1Cell_(row, index, 'Overall Rank'));
    if (id && Number.isFinite(rank) && rank > 0) ranksById.set(id, rank);
  });
  return ranksById;
}

/**
 * `prefilled` is an optional Map of legIndex -> { swimmer, estimate } for legs
 * the coach has already set (a locked relay). Those legs are kept verbatim and
 * only the remaining slots are filled, which is what lets Optimize top up a
 * locked relay without disturbing the coach's picks. Their contribution to
 * `loads` is the caller's responsibility, since the caller has to count locked
 * relays before any optimizing starts.
 */
function buildRelayV1Team_(
  event,
  team,
  swimmers,
  loads,
  exceptions,
  coachNames,
  prefilled
) {
  if (relayV1IsCoachesRelay_(event.event))
    return buildRelayV1CoachesTeam_(event, team, swimmers, loads, coachNames);

  const kept = prefilled || new Map();
  const isMixed = event.gender === 'Mixed';
  const eligible = swimmers.filter(
    swimmer =>
      relayV1IsAutomaticLevelEligible_(
        swimmer,
        event.level,
        event.constraints,
        exceptions
      ) &&
      (isMixed
        ? swimmer.gender === 'M' || swimmer.gender === 'F'
        : swimmer.gender === event.gender) &&
      (!event.gradeRestriction || swimmer.grade === event.gradeRestriction)
  );
  // Co-ed relays (e.g. 200 Mixed Medley) split evenly by gender across legs;
  // this cap keeps the auto-optimizer from picking, say, 4 boys and 0 girls.
  const genderCap = isMixed ? Math.floor(event.legs.length / 2) : Infinity;
  const genderCounts = { M: 0, F: 0 };
  const usedIds = new Set();
  const legs = event.legs.map((legEvent, legIndex) => {
    const leg = kept.get(legIndex);
    if (!leg) return null;
    usedIds.add(leg.swimmer.id);
    if (isMixed) genderCounts[leg.swimmer.gender]++;
    return leg;
  });
  relayV1LegSelectionOrder_(event.legs.length).forEach(legIndex => {
    if (legs[legIndex]) return;
    const legEvent = event.legs[legIndex];
    const candidates = eligible
      .filter(
        swimmer =>
          !usedIds.has(swimmer.id) &&
          (!event.countsTowardEventLimit ||
            (loads.get(swimmer.id) || 0) <
              Math.min(
                event.maxRelayCount,
                event.constraints.maxCountedEvents
              )) &&
          (!isMixed || genderCounts[swimmer.gender] < genderCap)
      )
      .map(swimmer => ({
        swimmer,
        estimate: relayV1TimeEstimate_(swimmer, legEvent),
      }))
      .sort((left, right) => {
        const levelDifference =
          relayV1LevelSelectionPriority_(
            left.swimmer,
            event.level,
            event.constraints,
            exceptions
          ) -
          relayV1LevelSelectionPriority_(
            right.swimmer,
            event.level,
            event.constraints,
            exceptions
          );
        if (levelDifference) return levelDifference;
        const leftTime =
          left.estimate.seconds === null ? Infinity : left.estimate.seconds;
        const rightTime =
          right.estimate.seconds === null ? Infinity : right.estimate.seconds;
        if (leftTime !== rightTime) return leftTime - rightTime;
        if (left.estimate.estimated !== right.estimate.estimated)
          return left.estimate.estimated ? 1 : -1;
        const jvRankDifference = left.swimmer.jvRank - right.swimmer.jvRank;
        if (jvRankDifference) return jvRankDifference;
        const loadDifference =
          (loads.get(left.swimmer.id) || 0) -
          (loads.get(right.swimmer.id) || 0);
        return (
          loadDifference || left.swimmer.name.localeCompare(right.swimmer.name)
        );
      });
    const selected = candidates[0];
    if (!selected) return;
    usedIds.add(selected.swimmer.id);
    if (event.countsTowardEventLimit) {
      loads.set(selected.swimmer.id, (loads.get(selected.swimmer.id) || 0) + 1);
    }
    if (isMixed) genderCounts[selected.swimmer.gender]++;
    legs[legIndex] = selected;
  });

  const missingLegs = legs.filter(leg => !leg).length;
  const estimatedLegs = legs.filter(
    leg => leg && leg.estimate.estimated
  ).length;
  const unknownTimeLegs = legs.filter(
    leg => leg && leg.estimate.seconds === null
  ).length;
  const predictedSeconds =
    missingLegs || unknownTimeLegs
      ? null
      : legs.reduce((sum, leg) => sum + leg.estimate.seconds, 0);
  const row = [
    relayV1Id_(event, team),
    event.event,
    team,
    event.level,
    event.gender,
    false,
  ];
  legs.forEach((leg, legIndex) => {
    row.push(leg ? leg.swimmer.id : '');
    row.push(
      leg ? relayV1LegDisplayName_(event, legIndex, leg.swimmer.name) : ''
    );
    row.push(
      leg
        ? relayV1FormatTime_(leg.estimate.seconds, leg.estimate.estimated)
        : ''
    );
  });
  // Pad unused leg slots (events with fewer than RELAY_V1_MAX_LEGS legs) so
  // every assignment row stays the same width.
  for (let padded = legs.length; padded < RELAY_V1_MAX_LEGS; padded++) {
    row.push('', '', '');
  }
  const loadSummary = legs
    .filter(Boolean)
    .map(leg =>
      event.countsTowardEventLimit
        ? `${leg.swimmer.name}: ${loads.get(leg.swimmer.id)}`
        : `${leg.swimmer.name}: exempt`
    )
    .join(' | ');
  const strokeGuide = relayV1MedleyStrokeGuide_(event);
  const assignmentNote = missingLegs
    ? `Need ${missingLegs} more eligible swimmer(s); check Level, Gender, or relay load limit.`
    : unknownTimeLegs
      ? `${unknownTimeLegs} leg(s) have no recorded time.`
      : estimatedLegs
        ? `${estimatedLegs} leg(s) estimated from a 100-yard stroke time.`
        : event.scoringWeight
          ? 'Score-first strategy; anchor selected before the remaining legs.'
          : 'Non-scoring relay filled after scoring squads.';
  const notes = strokeGuide
    ? `${strokeGuide} ${assignmentNote}`
    : assignmentNote;
  row.push(
    relayV1FormatTime_(predictedSeconds, estimatedLegs > 0),
    loadSummary,
    notes
  );
  return { row, warning: !!(missingLegs || unknownTimeLegs || estimatedLegs) };
}

function buildRelayV1CoachesTeam_(event, team, swimmers, loads, coachNames) {
  const coaches = (coachNames || []).slice(0, RELAY_V1_COACH_MAX_ROWS);
  const usedNames = new Set(coaches.map(relayV1NameKey_));
  const maxRelayCount = Math.min(
    event.maxRelayCount,
    event.constraints.maxCountedEvents
  );
  const availableSwimmers = (swimmers || []).filter(
    swimmer =>
      !usedNames.has(relayV1NameKey_(swimmer.name)) &&
      (!event.countsTowardEventLimit ||
        (loads.get(swimmer.id) || 0) < maxRelayCount)
  );
  const legs = coaches.map(name => ({ coach: name }));
  while (legs.length < event.legs.length && availableSwimmers.length) {
    const legIndex = legs.length;
    const legEvent = event.legs[legIndex] || '50 Free';
    const swimmerEntries = availableSwimmers
      .map(swimmer => ({
        swimmer,
        estimate: relayV1TimeEstimate_(swimmer, legEvent),
      }))
      .sort((left, right) => {
        const leftTime =
          left.estimate.seconds === null ? Infinity : left.estimate.seconds;
        const rightTime =
          right.estimate.seconds === null ? Infinity : right.estimate.seconds;
        return (
          leftTime - rightTime ||
          left.swimmer.name.localeCompare(right.swimmer.name)
        );
      });
    const swimmerEntry = swimmerEntries[0];
    if (!swimmerEntry) break;
    availableSwimmers.splice(
      availableSwimmers.findIndex(
        swimmer => swimmer.id === swimmerEntry.swimmer.id
      ),
      1
    );
    if (event.countsTowardEventLimit) {
      loads.set(
        swimmerEntry.swimmer.id,
        (loads.get(swimmerEntry.swimmer.id) || 0) + 1
      );
    }
    legs.push(swimmerEntry);
  }

  const row = [
    relayV1Id_(event, team),
    event.event,
    team,
    event.level,
    event.gender,
    false,
  ];
  legs.forEach((leg, legIndex) => {
    if (leg.coach) {
      row.push('', relayV1LegDisplayName_(event, legIndex, leg.coach), '');
      return;
    }
    row.push(leg.swimmer.id);
    row.push(relayV1LegDisplayName_(event, legIndex, leg.swimmer.name));
    row.push(relayV1FormatTime_(leg.estimate.seconds, leg.estimate.estimated));
  });
  for (let padded = legs.length; padded < RELAY_V1_MAX_LEGS; padded++) {
    row.push('', '', '');
  }

  const missingLegs = event.legs.length - legs.length;
  const notes = [
    coaches.length
      ? `Pre-filled ${coaches.length} coach(es).`
      : 'No coaches configured.',
    missingLegs
      ? `Need ${missingLegs} more team swimmer(s).`
      : 'Remaining leg(s) filled from active team swimmers.',
  ].join(' ');
  row.push(
    relayV1FormatTime_(null, false),
    legs
      .map(leg =>
        leg.coach
          ? `${leg.coach}: exempt`
          : `${leg.swimmer.name}: ${loads.get(leg.swimmer.id) || 0}`
      )
      .join(' | '),
    notes
  );
  return { row, warning: missingLegs > 0 };
}

function readLockedRelayV1Rows_(sheet) {
  if (!relayV1SameHeaders_(sheet, RELAY_V1_ASSIGNMENT_HEADERS)) return [];
  return relayV1ReadDataRows_(sheet).filter(row =>
    relayV1Boolean_(row[5])
  );
}

/**
 * Blanks any leg whose swimmer is no longer eligible to swim it, for every
 * reason a swimmer can lose eligibility between meets — not just the
 * Unavailable list. Locked rows are sanitized too (the caller keeps the lock),
 * so a stale entry can never survive a refresh just because the coach pinned
 * the relay.
 *
 * Legs with no Leg N ID are left alone: those are hand-typed names and coaches
 * relay slots, which have no roster row to check against.
 */
function relayV1SanitizeAssignmentRows_(
  rows,
  swimmers,
  config,
  constraints,
  exceptions
) {
  const swimmersById = new Map(
    (swimmers || []).map(swimmer => [swimmer.id, swimmer])
  );
  const notesColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes');
  let blankedLegs = 0;

  const sanitizedRows = rows.map(row => {
    const sanitized = row.slice();
    const event = relayV1AssignmentEvent_(sanitized, config);
    const level = relayV1Level_(sanitized[3]);
    const gender = relayV1Gender_(sanitized[4]);
    const gradeRestriction = (event && event.gradeRestriction) || '';
    const reasons = [];

    RELAY_V1_LEG_ID_COLS_0.forEach((idColumn, legIndex) => {
      const id = String(sanitized[idColumn] || '').trim();
      if (!id) return;
      const swimmer = swimmersById.get(id);
      const displayName = relayV1RawSwimmerName_(
        sanitized[RELAY_V1_LEG_NAME_COLS_0[legIndex]]
      ).trim();
      const label = (swimmer && swimmer.name) || displayName || id;

      let reason = '';
      if (!swimmer) {
        reason = 'no longer on the active roster';
      } else if (relayV1IsUnavailable_(swimmer, exceptions)) {
        reason = 'unavailable for this meet';
      } else if (
        !relayV1IsAutomaticLevelEligible_(
          swimmer,
          level,
          constraints,
          exceptions
        )
      ) {
        reason = `no longer ${level}-eligible`;
      } else if (
        gender === 'Mixed'
          ? swimmer.gender !== 'M' && swimmer.gender !== 'F'
          : swimmer.gender !== gender
      ) {
        reason = `no longer matches this relay's gender (${gender})`;
      } else if (gradeRestriction && swimmer.grade !== gradeRestriction) {
        reason = `no longer meets the grade ${gradeRestriction} restriction`;
      }
      if (!reason) return;

      sanitized[idColumn] = '';
      sanitized[RELAY_V1_LEG_NAME_COLS_0[legIndex]] = '';
      sanitized[RELAY_V1_LEG_TIME_COLS_0[legIndex]] = '';
      reasons.push(`${label} removed: ${reason}.`);
      blankedLegs++;
    });

    if (reasons.length) {
      sanitized[notesColumn] = [
        String(sanitized[notesColumn] || '').trim(),
        ...reasons,
        'Pick a replacement from the leg dropdown.',
      ]
        .filter(Boolean)
        .join(' ');
    }
    return sanitized;
  });

  return { rows: sanitizedRows, blankedLegs };
}

function relayV1LegIds_(row) {
  return RELAY_V1_LEG_ID_COLS_0.map(column => String(row[column] || '').trim());
}

function relayV1TimeEstimate_(swimmer, event) {
  const direct = swimmer.times.get(event);
  if (direct !== undefined) return { seconds: direct, estimated: false };
  const fallbackEvents = {
    '*50 Back': '100 Back',
    '*50 Breast': '100 Breast',
    '*50 Fly': '100 Fly',
    '50 Free': '100 Free',
    '*25 Free': '50 Free',
  };
  const fallback = fallbackEvents[event];
  const fallbackSeconds = fallback ? swimmer.times.get(fallback) : undefined;
  return fallbackSeconds === undefined
    ? { seconds: null, estimated: false }
    : { seconds: fallbackSeconds / 2, estimated: true };
}

function relayV1Id_(event, team) {
  return [event.event, event.level, event.gender, team].join(' | ');
}

function relayV1AssignmentEvent_(row, config) {
  const eventName = String(row[1] || '').trim();
  const level = relayV1Level_(row[3]);
  const gender = relayV1Gender_(row[4]);
  return config.find(
    event =>
      event.event === eventName &&
      event.level === level &&
      event.gender === gender
  );
}

function relayV1LegSelectionOrder_(legCount) {
  return Array.from({ length: legCount }, (_, index) => legCount - index - 1);
}

function relayV1IsMedleyRelay_(eventName) {
  return (
    relayV1IsCoachesRelay_(eventName) ||
    relayV1NormalizeEventName_(eventName).includes('medleyrelay')
  );
}

function relayV1StrokeForLegEvent_(legEvent) {
  const value = String(legEvent || '').toLowerCase();
  if (value.includes('back')) return 'Back';
  if (value.includes('breast')) return 'Breast';
  if (value.includes('fly')) return 'Fly';
  if (value.includes('free')) return 'Free';
  if (value.includes('im')) return 'IM';
  return '';
}

function relayV1LegDisplayName_(event, legIndex, swimmerName) {
  const name = String(swimmerName || '').trim();
  if (!name || !relayV1IsMedleyRelay_(event.event)) return name;
  const stroke =
    relayV1StrokeForLegEvent_((event.legs || [])[legIndex]) ||
    RELAY_V1_MEDLEY_STROKES[legIndex];
  return stroke ? `${stroke}: ${name}` : name;
}

function relayV1RawSwimmerName_(displayName) {
  return String(displayName || '')
    .trim()
    .replace(/^(?:Back|Breast|Fly|Free|IM):\s*/i, '');
}

function relayV1MedleyStrokeGuide_(event) {
  if (!relayV1IsMedleyRelay_(event.event)) return '';
  const legs = event.legs || [];
  const strokes = Array.from(
    { length: legs.length || RELAY_V1_MEDLEY_STROKES.length },
    (_, legIndex) =>
      relayV1StrokeForLegEvent_(legs[legIndex]) ||
      RELAY_V1_MEDLEY_STROKES[legIndex]
  ).filter(Boolean);
  return strokes.length ? `Stroke order: ${strokes.join(' -> ')}.` : '';
}

function relayV1NormalizeEventName_(eventName) {
  return String(eventName || '')
    .trim()
    .toLowerCase()
    .replace(/freestyle/g, 'free')
    .replace(/[^a-z0-9]/g, '');
}

function relayV1IsCoachesRelay_(eventName) {
  return relayV1NormalizeEventName_(eventName) === 'allcoachesrelay';
}

function relayV1CountsTowardEventLimit_(eventName, constraints) {
  const normalizedEvent = relayV1NormalizeEventName_(eventName);
  return (
    normalizedEvent !== 'intertuberelay' ||
    !!(constraints && constraints.intertubeCountsTowardEventLimit)
  );
}

function relayV1ScoringWeight_(eventName, level, constraints) {
  const settings = constraints || {
    varsityEventsScore: true,
    jvEventsScore: true,
    intertubeRelayScores: false,
  };
  const normalizedEvent = relayV1NormalizeEventName_(eventName);
  if (normalizedEvent === 'allcoachesrelay') return 0;
  if (normalizedEvent === 'intertuberelay')
    return settings.intertubeRelayScores ? 1 : 0;
  const normalizedLevel = relayV1Level_(level);
  if (normalizedLevel === 'JV') return settings.jvEventsScore ? 1 : 0;
  if (normalizedLevel !== 'Varsity' || !settings.varsityEventsScore) return 0;
  // Mixed medley points contribute to both varsity trophies.
  return normalizedEvent === '200mixedmedleyrelay' ? 2 : 1;
}

// Level eligibility for the coach-driven paths (dropdowns, manual edits).
// Unlike the automatic check this does NOT exclude swimmers marked unavailable:
// the coach must still be able to pick someone who is out and have it flagged,
// rather than find them missing from the list with no explanation.
function relayV1IsManualLevelEligible_(
  swimmer,
  eventLevel,
  constraints,
  exceptions
) {
  return (
    eventLevel === 'Any' ||
    relayV1EffectiveMeetLevel_(swimmer, constraints, exceptions) === eventLevel
  );
}

function relayV1LockUnaffectedRelays_(spreadsheet, selectedSwimmers, plan) {
  const assignments = prepareRelayV1Assignments_(spreadsheet);
  if (!relayV1DataRowCount_(assignments))
    return { lockedRelays: 0, unlockedRelays: 0 };

  const selectedIds = new Set(
    selectedSwimmers.map(swimmer => String(swimmer.id || '').trim())
  );
  const selectedNames = new Set(
    selectedSwimmers.map(swimmer => relayV1NameKey_(swimmer.name))
  );
  const varsityInJv = new Set(
    ((plan && plan.varsityInJv) || []).map(relayV1NameKey_)
  );
  const jvInVarsity = new Set(
    ((plan && plan.jvInVarsity) || []).map(relayV1NameKey_)
  );
  const numRows = relayV1DataRowCount_(assignments);
  const rows = assignments
    .getRange(2, 1, numRows, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .getValues();
  const lockColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Lock');
  let lockedRelays = 0;
  let unlockedRelays = 0;

  const lockValues = rows.map(row => {
    const containsSelectedId = RELAY_V1_LEG_ID_COLS_0.some(column =>
      selectedIds.has(String(row[column] || '').trim())
    );
    const containsSelectedName = RELAY_V1_LEG_NAME_COLS_0.some(column =>
      selectedNames.has(relayV1NameKey_(relayV1RawSwimmerName_(row[column])))
    );
    const rowLevel = relayV1Level_(row[3]);
    const rowGender = relayV1Gender_(row[4]);
    const isTargetMovementRelay = selectedSwimmers.some(swimmer => {
      const name = relayV1NameKey_(swimmer.name);
      return (
        (varsityInJv.has(name) &&
          rowLevel === 'JV' &&
          rowGender === swimmer.gender) ||
        (jvInVarsity.has(name) &&
          rowLevel === 'Varsity' &&
          rowGender === swimmer.gender)
      );
    });
    const locked =
      !containsSelectedId && !containsSelectedName && !isTargetMovementRelay;
    if (locked) lockedRelays++;
    else unlockedRelays++;
    row[lockColumn] = locked;
    return [locked];
  });

  assignments.getRange(2, lockColumn + 1, numRows, 1).setValues(lockValues);
  return { lockedRelays, unlockedRelays };
}

function relayV1UnlockAllRelays_(assignments) {
  const rowCount = relayV1DataRowCount_(assignments);
  if (!rowCount) return 0;
  const lockColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Lock') + 1;
  assignments.getRange(2, lockColumn, rowCount, 1).setValue(false);
  return rowCount;
}

function relayV1IsAutomaticLevelEligible_(
  swimmer,
  eventLevel,
  constraints,
  exceptions
) {
  if (relayV1IsUnavailable_(swimmer, exceptions)) return false;
  return (
    eventLevel === 'Any' ||
    relayV1EffectiveMeetLevel_(swimmer, constraints, exceptions) === eventLevel
  );
}

function relayV1EffectiveMeetLevel_(swimmer, constraints, exceptions) {
  const settings = constraints || {};
  const name = relayV1NameKey_(swimmer.name);
  if (
    swimmer.level === 'Varsity' &&
    settings.allowVarsityInJv &&
    exceptions &&
    exceptions.varsityInJv &&
    exceptions.varsityInJv.has(name)
  )
    return 'JV';
  if (
    swimmer.level === 'JV' &&
    settings.allowJvInVarsity &&
    exceptions &&
    exceptions.jvInVarsity &&
    exceptions.jvInVarsity.has(name)
  )
    return 'Varsity';
  return swimmer.level;
}

function relayV1LevelSelectionPriority_(
  swimmer,
  eventLevel,
  constraints,
  exceptions
) {
  const settings = constraints || {};
  return settings.crossLevelFillAfterSameLevel &&
    eventLevel !== 'Any' &&
    relayV1EffectiveMeetLevel_(swimmer, constraints, exceptions) !== eventLevel
    ? 1
    : 0;
}

function relayV1TimeToSeconds_(value) {
  if (value === '' || value === null || value === undefined) return null;
  if (typeof value === 'number')
    return value > 0 && value < 1 ? value * 86400 : value;
  if (value instanceof Date) {
    return (
      value.getHours() * 3600 +
      value.getMinutes() * 60 +
      value.getSeconds() +
      value.getMilliseconds() / 1000
    );
  }
  const match = String(value)
    .trim()
    .replace('*', '')
    .match(/^(\d*):(\d{1,2})(?:\.(\d+))?$/);
  if (!match) return null;
  return (
    Number(match[1] || 0) * 60 +
    Number(match[2]) +
    Number(`0.${match[3] || '0'}`)
  );
}

function relayV1FormatTime_(seconds, estimated) {
  if (seconds === null || seconds === undefined || !Number.isFinite(seconds))
    return 'TBD';
  const minutes = Math.floor(seconds / 60);
  const remaining = seconds - minutes * 60;
  const formatted = `${String(minutes).padStart(2, '0')}:${remaining.toFixed(2).padStart(5, '0')}`;
  return estimated ? `${formatted}*` : formatted;
}

function relayV1HeaderIndex_(headers) {
  return headers.reduce((index, header, position) => {
    index[String(header || '').trim()] = position;
    return index;
  }, {});
}

function relayV1Cell_(row, index, header) {
  return index[header] === undefined ? '' : row[index[header]];
}

function relayV1Level_(level) {
  const value = String(level || '')
    .trim()
    .toUpperCase();
  if (value === 'V' || value === 'VARSITY') return 'Varsity';
  if (value === 'JV') return 'JV';
  if (value === 'ANY') return 'Any';
  return '';
}

function relayV1Gender_(gender) {
  const value = String(gender || '')
    .trim()
    .toUpperCase();
  if (value === 'M' || value === 'MALE' || value === 'MEN') return 'M';
  if (value === 'F' || value === 'FEMALE' || value === 'WOMEN') return 'F';
  if (value === 'MIXED' || value === 'CO-ED' || value === 'COED')
    return 'Mixed';
  return '';
}

// Replicates the grade formula used elsewhere in the codebase (Season2026.gs /
// core.gs entry sheets): grade = 13 - (grad year - current year), clamped to
// the 9-12 high school range.
function relayV1Grade_(gradYear, currentYear) {
  const numeric = parseInt(gradYear, 10);
  if (!gradYear || Number.isNaN(numeric)) return '';
  const grade = 13 - (numeric - currentYear);
  return grade >= 9 && grade <= 12 ? String(grade) : '';
}

function relayV1Boolean_(value) {
  return (
    value === true ||
    ['TRUE', 'YES', 'Y', '1'].includes(
      String(value || '')
        .trim()
        .toUpperCase()
    )
  );
}

function relayV1SameHeaders_(sheet, headers) {
  if (sheet.getLastColumn() < headers.length) return false;
  const actual = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
  return headers.every((header, index) => actual[index] === header);
}

function formatRelayV1Config_(sheet) {
  relayV1EnsureConfigLayout_(sheet);
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  // relayV1EnsureEventNumberColumn_ should have made this unreachable. Failing
  // loudly beats the old silent return, which left the Active checkboxes and
  // Level/Gender dropdowns un-refreshed with no indication why.
  if (!headerRow)
    throw new Error(
      `Could not find the ${RELAY_V1.config} header row (expected row ${RELAY_V1_CONFIG_HEADER_ROW}: ${RELAY_V1_CONFIG_HEADERS.join(', ')}). Run "Set Up Relay Optimizer" to rebuild it.`
    );
  const firstDataRow = headerRow + 1;
  const numDataRows = Math.max(sheet.getLastRow() - headerRow, 1);
  sheet
    .getRange(1, 1, 1, 2)
    .setBackground('#0b5394')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  // Font colour has to be set, not just the background. This block sits inside
  // an older full-width dark-blue banner whose white font survives a background
  // change, which renders the settings — and their checkbox glyphs, which draw
  // in the font colour — white on white and completely invisible.
  sheet
    .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 1)
    .setBackground('#cfe2f3')
    .setFontColor('#000000')
    .setFontWeight('bold');
  sheet
    .getRange(2, 2, RELAY_V1_CONSTRAINTS.length, 1)
    .setBackground('#ffffff')
    .setFontColor('#000000')
    .setFontWeight('normal');
  sheet
    .getRange(headerRow, 1, 1, RELAY_V1_CONFIG_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(headerRow);
  const index = relayV1HeaderIndex_(RELAY_V1_CONFIG_HEADERS);
  // insertCheckboxes() blanks the values it touches, so preserve each event's
  // Active setting across the re-format instead of silently deactivating the
  // whole program.
  const activeRange = sheet.getRange(
    firstDataRow,
    index.Active + 1,
    numDataRows,
    1
  );
  const activeValues = activeRange
    .getValues()
    .map(row => [relayV1Boolean_(row[0])]);
  activeRange.insertCheckboxes();
  activeRange.setValues(activeValues);
  sheet
    .getRange(firstDataRow, index.Level + 1, numDataRows, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['JV', 'Varsity', 'Any'])
        .setAllowInvalid(false)
        .build()
    );
  sheet
    .getRange(firstDataRow, index.Gender + 1, numDataRows, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['F', 'M', 'Mixed'])
        .setAllowInvalid(false)
        .build()
    );
  for (let column = 1; column <= RELAY_V1_CONFIG_HEADERS.length; column++)
    sheet.setColumnWidth(column, 125);
  sheet.setColumnWidth(index.Event + 1, 190);
  sheet.setColumnWidth(index.Priority + 1, 255);
  sheet.setColumnWidth(index['Event #'] + 1, 80);
  sheet.setColumnWidth(index.Active + 1, 90);
  applySquadRowColorsToSheet_(sheet);
}

function formatRelayV1Assignments_(sheet) {
  sheet
    .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  // insertCheckboxes() blanks the values it touches, and this runs on every
  // optimize before the locked rows are read — preserve the coach's locks.
  const lockRange = sheet.getRange(
    2,
    RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Lock') + 1,
    Math.max(relayV1DataRowCount_(sheet), 1),
    1
  );
  const lockValues = lockRange
    .getValues()
    .map(row => [relayV1Boolean_(row[0])]);
  lockRange.insertCheckboxes();
  lockRange.setValues(lockValues);
  sheet.setColumnWidth(1, 270);
  sheet.setColumnWidth(2, 180);
  RELAY_V1_LEG_NAME_COLS.forEach(column => sheet.setColumnWidth(column, 170));
  sheet.setColumnWidth(RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes') + 1, 300);
  // Leg N ID columns are internal lookup helpers (raw swimmer UUIDs) used by
  // handleRelayAssignmentEdit_/relayV1RefreshAssignmentsSheet_. Hide them so
  // the sheet reads like a clean coach-facing grid (matches the 2025 manual
  // grid look): only the Leg N name/time columns stay visible.
  RELAY_V1_LEG_ID_COLS_0.forEach(column => sheet.hideColumns(column + 1));
  sheet
    .getRange(1, 8)
    .setNote(
      "Pick any eligible swimmer from the dropdown to override the auto-assignment. Medley legs display as Back: Name, Breast: Name, Fly: Name, or Free: Name. Colors show each swimmer's counted-event load: green 1-2, yellow 3, orange at the configured limit, red for duplicate legs or an over-limit swimmer."
    );
  applySquadRowColorsToSheet_(sheet);
}

function relayV1Summary_(result) {
  const parts = [
    `${result.assignedRelays} relay team(s) optimized.`,
    `${result.lockedRelays} locked team(s) preserved.`,
  ];
  if (result.blankedLegs)
    parts.push(
      `${result.blankedLegs} leg(s) cleared for swimmers who are no longer eligible.`
    );
  parts.push(`${result.warnings} team(s) need coach review.`);
  return parts.join(' ');
}

// Appends a titled block of one-line rows under a print sheet table. Used for
// the violations list and the NOT SWIMMING list, so the sheet the coach carries
// on deck shows both who is over-entered and who was left out.
function relayV1AppendPrintBlock_(
  sheet,
  startRow,
  width,
  title,
  lines,
  emptyLine,
  color
) {
  const needed = startRow + lines.length + 1 - sheet.getMaxRows();
  if (needed > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needed);
  const banner = sheet.getRange(startRow, 1, 1, width);
  banner.merge();
  banner
    .setValue(lines.length ? `${title} (${lines.length})` : title)
    .setBackground(lines.length ? color : '#d9ead3')
    .setFontColor(lines.length ? '#ffffff' : '#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');
  const body = lines.length ? lines : [emptyLine];
  body.forEach((line, index) => {
    const range = sheet.getRange(startRow + 1 + index, 1, 1, width);
    range.merge();
    range
      .setValue(line)
      .setWrap(true)
      .setVerticalAlignment('middle')
      .setFontWeight(lines.length ? 'bold' : 'normal');
  });
  return startRow + 1 + body.length;
}

// Reads the swimmer summary this run just rebuilt and turns its Violations
// column into one printable line per swimmer.
function relayV1PrintViolationRows_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName('Relay Swimmer Assignment Summary');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getDisplayValues();
  const index = relayV1HeaderIndex_(values[0]);
  if (index.Violations === undefined) return [];
  return values
    .slice(1)
    .filter(row => String(row[index.Violations] || '').trim())
    // Swimmers with no relay at all are listed in their own block below.
    .filter(
      row => String(row[index.Violations]).trim() !== 'not entered in any relay'
    )
    .map(row => {
      const who = [row[index.Level], row[index.Gender]]
        .filter(Boolean)
        .join(' ');
      return `${row[index.Swimmer]}${who ? ` (${who})` : ''} — ${row[index.Violations]}`;
    });
}

function createCompactRelayPrintSheet(silent) {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || !relayV1DataRowCount_(assignments)) {
    if (!silent)
      relayV1ShowSummaryMessage_(
        'Run "Optimize Relay Assignments" first — there are no assignments to print.'
      );
    return;
  }

  const sourceHeaders = assignments
    .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .getDisplayValues()[0];
  const sourceValues = [sourceHeaders].concat(
    relayV1DataRowCount_(assignments)
      ? assignments
          .getRange(
            2,
            1,
            relayV1DataRowCount_(assignments),
            RELAY_V1_ASSIGNMENT_HEADERS.length
          )
          .getDisplayValues()
      : []
  );
  const index = relayV1HeaderIndex_(sourceHeaders);
  const requiredHeaders = ['Event', 'Team', 'Level', 'Gender', 'Leg 1'];
  const missingHeaders = requiredHeaders.filter(
    header => index[header] === undefined
  );
  if (missingHeaders.length) {
    if (!silent)
      relayV1ShowSummaryMessage_(
        `Relay Assignments is missing: ${missingHeaders.join(', ')}.`
      );
    return;
  }

  // Display values carry whatever the coach actually typed, write-ins included.
  // The Notes column is written by relayV1RefreshAssignmentsSheet_, so the text
  // beside each row here is the same violation text the assignments sheet shows.
  const outputRows = sourceValues
    .slice(1)
    .filter(row => String(row[index.Event] || '').trim())
    .map(row => {
      const level = relayV1Level_(row[index.Level]) || row[index.Level];
      const gender = relayV1Gender_(row[index.Gender]) || row[index.Gender];
      const swimmers = RELAY_V1_LEG_NAME_COLS_0.map((column, legIndex) => {
        const swimmer = String(row[column] || '').trim();
        return swimmer ? `Leg ${legIndex + 1}: ${swimmer}` : '';
      })
        .filter(Boolean)
        .join(' | ');
      return [
        row[index.Event],
        row[index.Team],
        [level, gender].filter(Boolean).join(' '),
        swimmers || 'Unassigned',
        index.Notes === undefined ? '' : String(row[index.Notes] || '').trim(),
      ];
    });
  const summary = refreshRelaySwimmerSummary_(spreadsheet);

  let printSheet = spreadsheet.getSheetByName(RELAY_V1_PRINT_SHEET);
  if (!printSheet) printSheet = spreadsheet.insertSheet(RELAY_V1_PRINT_SHEET);
  printSheet.getDataRange().breakApart();
  printSheet.clear();
  printSheet.clearFormats();
  printSheet.clearConditionalFormatRules();

  const title = 'Mountain View HS Relay Assignments';
  const generatedAt = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'MMMM d, yyyy'
  );
  const headers = ['Event', 'Team', 'Division', 'Swimmers', 'Notes / Violations'];
  printSheet.getRange(1, 1, 1, headers.length).merge();
  printSheet
    .getRange(1, 1)
    .setValue(title)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  printSheet
    .getRange(2, 1, 1, headers.length)
    .merge()
    .setValue(`Generated ${generatedAt}`)
    .setFontStyle('italic')
    .setFontSize(9)
    .setHorizontalAlignment('center');
  printSheet.getRange(3, 1, 1, headers.length).setValues([headers]);
  printSheet
    .getRange(3, 1, 1, headers.length)
    .setBackground('#cfe2f3')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  if (outputRows.length) {
    printSheet
      .getRange(4, 1, outputRows.length, headers.length)
      .setValues(outputRows)
      .setVerticalAlignment('middle')
      .setWrap(true);
  }

  printSheet.setFrozenRows(3);
  printSheet.setColumnWidth(1, 160);
  printSheet.setColumnWidth(2, 55);
  printSheet.setColumnWidth(3, 95);
  printSheet.setColumnWidth(4, 420);
  printSheet.setColumnWidth(5, 300);
  if (outputRows.length) printSheet.setRowHeights(4, outputRows.length, 36);
  printSheet
    .getRange(3, 1, Math.max(outputRows.length + 1, 1), headers.length)
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      '#b7b7b7',
      SpreadsheetApp.BorderStyle.SOLID
    );

  // One line per swimmer needing attention, not one per occurrence — the coach
  // wants a list of people to deal with, not a list of cells.
  const violationLines = [];
  const unassigned = (summary && summary.unassigned) || [];
  relayV1PrintViolationRows_(spreadsheet).forEach(line =>
    violationLines.push(line)
  );

  let nextRow = outputRows.length + 5;
  nextRow = relayV1AppendPrintBlock_(
    printSheet,
    nextRow,
    headers.length,
    'VIOLATIONS',
    violationLines,
    'No violations.',
    '#f4cccc'
  );
  relayV1AppendPrintBlock_(
    printSheet,
    nextRow + 1,
    headers.length,
    RELAY_V1_UNASSIGNED_BANNER,
    unassigned.map(
      swimmer => `${swimmer.name} — ${swimmer.level} ${swimmer.gender} — 0 relays`
    ),
    'All active swimmers are entered in at least one relay.',
    RELAY_V1_UNAVAILABLE_COLOR
  );

  applyRelayPrintPageSettings_(printSheet, 'landscape');
  spreadsheet.setActiveSheet(printSheet);
  if (!silent)
    relayV1ShowSummaryMessage_(
      [
        `Relay Print Sheet is ready with ${outputRows.length} relay team(s).`,
        `${violationLines.length} swimmer(s) in violation; ${unassigned.length} not swimming.`,
      ].join(' ')
    );
  return { sheet: printSheet, rowCount: outputRows.length };
}

function applyRelayPrintPageSettings_(sheet, orientation) {
  try {
    const pageOrientation = SpreadsheetApp.PageOrientation;
    const value =
      pageOrientation &&
      pageOrientation[orientation === 'portrait' ? 'PORTRAIT' : 'LANDSCAPE'];
    if (value && typeof sheet.setPageOrientation === 'function') {
      sheet.setPageOrientation(value);
    }
  } catch (error) {
    console.log(`Page orientation setting skipped: ${error.message}`);
  }

  try {
    const paperSize = SpreadsheetApp.PaperSize;
    if (
      paperSize &&
      paperSize.LETTER &&
      typeof sheet.setPaperSize === 'function'
    ) {
      sheet.setPaperSize(paperSize.LETTER);
    }
  } catch (error) {
    console.log(`Paper size setting skipped: ${error.message}`);
  }

  try {
    if (typeof sheet.setFitToWidth === 'function') sheet.setFitToWidth(true);
    if (typeof sheet.setFitToHeight === 'function') sheet.setFitToHeight(false);
    if (typeof sheet.setPrintGridlines === 'function')
      sheet.setPrintGridlines(false);
  } catch (error) {
    console.log(`Print scaling setting skipped: ${error.message}`);
  }
}

// Adds any relayV1DefaultEvents_() rows not already present in the live
// Relay Events sheet, matched by Event+Level+Gender (wording-normalized so
// e.g. "200 Freestyle Relay" and the default's "200 Free Relay" count as the
// same event). Never touches or duplicates rows the coach already has.
function mergeRelayV1DefaultEvents() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = prepareRelayV1Config_(spreadsheet);
  if (!relayV1SameConfigHeaders_(sheet)) {
    ui.alert(
      'Run "Set Up Relay Optimizer" first to create the Relay Events sheet.'
    );
    return;
  }

  const lastRow = sheet.getLastRow();
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  const existingKeys = new Set();
  if (lastRow > headerRow) {
    const index = relayV1HeaderIndex_(
      sheet.getRange(headerRow, 1, 1, sheet.getLastColumn()).getValues()[0]
    );
    sheet
      .getRange(headerRow + 1, 1, lastRow - headerRow, sheet.getLastColumn())
      .getValues()
      .forEach(row => {
        existingKeys.add(
          relayV1EventKey_(
            relayV1Cell_(row, index, 'Event'),
            relayV1Cell_(row, index, 'Level'),
            relayV1Cell_(row, index, 'Gender')
          )
        );
      });
  }

  const missing = relayV1DefaultEvents_().filter(
    row => !existingKeys.has(relayV1EventKey_(row[2], row[3], row[4]))
  );

  if (!missing.length) {
    ui.alert(
      'Every default relay event is already in the Relay Events sheet. Nothing to add.'
    );
    return;
  }

  const startRow = Math.max(sheet.getLastRow() + 1, headerRow + 1);
  sheet
    .getRange(startRow, 1, missing.length, RELAY_V1_CONFIG_HEADERS.length)
    .setValues(missing);
  formatRelayV1Config_(sheet);
  ui.alert(
    `Added ${missing.length} missing relay event row(s). Run "Optimize Relay Assignments" next to regenerate the assignments sheet.`
  );
}

function relayV1EventKey_(event, level, gender) {
  const normalizedEvent = relayV1NormalizeEventName_(event);
  return `${normalizedEvent}|${relayV1Level_(level)}|${relayV1Gender_(gender)}`;
}

// Builds/refreshes a per-swimmer rollup of every relay assignment on the
// live Relay Assignments sheet (mirrors the 2025 workbook's "Swimmer
// Assignment Summary" tab). Safe to re-run any time after optimizing.
function buildRelaySwimmerSummary() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || !relayV1DataRowCount_(assignments)) {
    relayV1ShowSummaryMessage_(
      'Run "Optimize Relay Assignments" first — there are no assignments yet.'
    );
    return;
  }
  const result = refreshRelaySwimmerSummary_(spreadsheet);
  relayV1ShowSummaryMessage_(
    `Swimmer Assignment Summary refreshed: ${result.swimmerCount} swimmer(s) with at least one relay assignment.`
  );
}

function refreshRelayNamesAndPrintOutputs() {
  const spreadsheet = SpreadsheetApp.getActive();
  const nameResult = refreshRelayNamesFromRoster_(spreadsheet);
  if (!nameResult.ok) {
    relayV1ShowSummaryMessage_(
      'Relay name refresh could not find an active Relay Assignments sheet.'
    );
    return nameResult;
  }

  let summary = { ok: false, swimmerCount: 0 };
  if (
    relayV1SameHeaders_(
      spreadsheet.getSheetByName(RELAY_V1.assignments),
      RELAY_V1_ASSIGNMENT_HEADERS
    )
  ) {
    summary = refreshRelaySwimmerSummary_(spreadsheet);
  }

  createCompactRelayPrintSheet();
  generateRelayEntryCards();

  const ambiguous = nameResult.ambiguousSheets || [];
  const warnings = [
    nameResult.unresolvedIds
      ? `${nameResult.unresolvedIds} unresolved relay leg reference(s)`
      : '',
    nameResult.fallbackCells
      ? `${nameResult.fallbackCells} legacy name-only relay cell(s)`
      : '',
    ambiguous.length ? `History not rewritten on: ${ambiguous.join(', ')}` : '',
  ].filter(Boolean);
  relayV1ShowSummaryMessage_(
    [
      `Relay names refreshed: ${nameResult.changedCells || 0} cell(s).`,
      `Summary: ${summary.swimmerCount || 0} swimmer(s).`,
      nameResult.validationRefreshed
        ? 'Relay dropdowns refreshed.'
        : 'Relay dropdowns were not rebuilt for the legacy sheet format.',
      warnings.length ? `Warnings: ${warnings.join('; ')}` : '',
      'Relay Print Sheet and Relay Entry Cards were generated.',
    ]
      .filter(Boolean)
      .join('\n')
  );
  return { nameResult, summary };
}

function generateRelayPdfs() {
  let cardsResult = null;
  try {
    const spreadsheet = SpreadsheetApp.getActive();
    const nameResult = refreshRelayNamesFromRoster_(spreadsheet);
    if (!nameResult.ok) {
      relayV1ShowSummaryMessage_(
        'Relay PDFs could not be generated because Relay Assignments is missing or uses an unsupported layout.'
      );
      return;
    }

    const printResult = createCompactRelayPrintSheet(true);
    if (!printResult) return;
    cardsResult = generateRelayEntryCards(true);
    if (!cardsResult) return;
    SpreadsheetApp.flush();

    const stamp = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'yyyy-MM-dd_HHmm'
    );
    const assignmentPdf = exportRelayPdfFile_(
      `Relay Assignments - ${stamp}.pdf`,
      `https://docs.google.com/spreadsheets/d/${encodeURIComponent(
        spreadsheet.getId()
      )}/export?format=pdf&gid=${printResult.sheet.getSheetId()}&size=letter&portrait=false&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&horizontal_alignment=CENTER&top_margin=0.25&bottom_margin=0.25&left_margin=0.25&right_margin=0.25`
    );
    const cardsPdf = exportRelayPdfFile_(
      `Relay Entry Cards - ${stamp}.pdf`,
      `https://docs.google.com/document/d/${encodeURIComponent(
        cardsResult.docId
      )}/export?format=pdf`
    );

    relayV1ShowSummaryMessage_(
      [
        `Created ${printResult.rowCount} relay assignment row(s).`,
        `Assignments PDF: ${assignmentPdf.url}`,
        `Entry Cards PDF: ${cardsPdf.url}`,
        nameResult.unresolvedIds
          ? `Warning: ${nameResult.unresolvedIds} relay leg reference(s) were not found in Swimmers.`
          : '',
      ]
        .filter(Boolean)
        .join('\n\n')
    );
    return { assignmentPdf, cardsPdf };
  } catch (error) {
    console.error('Relay PDF generation failed:', error);
    const docLink =
      cardsResult && cardsResult.url
        ? `\n\nFormatted entry-cards Doc: ${cardsResult.url}`
        : '';
    relayV1ShowSummaryMessage_(
      `Relay PDF generation failed: ${error.message}.${docLink}\n\nThe relay assignments and formatted Doc are not changed by this export failure.`
    );
  }
}

function exportRelayPdfFile_(fileName, exportUrl) {
  const response = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    muteHttpExceptions: true,
  });
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    throw new Error(`PDF export failed with HTTP ${status}.`);
  }
  const file = getRelayOutputFolder_().createFile(
    response.getBlob().setName(fileName)
  );
  return { id: file.getId(), name: file.getName(), url: file.getUrl() };
}

function getRelayOutputFolder_() {
  const folderName = 'MVHS Relay Outputs';
  const folders = DriveApp.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
}

function relayV1ShowSummaryMessage_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    console.log(message);
  }
}

function refreshRelaySwimmerSummary_(spreadsheet) {
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || !relayV1DataRowCount_(assignments)) {
    return { ok: false, swimmerCount: 0 };
  }

  const configSheet = spreadsheet.getSheetByName(RELAY_V1.config);
  const exceptions = configSheet ? relayV1ReadExceptions_(configSheet) : null;
  const swimmers = readRelayV1Swimmers_(spreadsheet).filter(
    swimmer => !relayV1IsUnavailable_(swimmer, exceptions)
  );
  const swimmersById = new Map(swimmers.map(swimmer => [swimmer.id, swimmer]));
  const constraints = configSheet
    ? readRelayV1Constraints_(configSheet)
    : { maxCountedEvents: RELAY_V1_MAX_COMPETITOR_EVENTS };
  const config = configSheet
    ? readRelayV1Config_(configSheet, constraints)
    : [];
  const rows = assignments
    .getRange(
      2,
      1,
      relayV1DataRowCount_(assignments),
      RELAY_V1_ASSIGNMENT_HEADERS.length
    )
    .getValues();
  relayV1NormalizeMedleyDisplayRows_(
    assignments,
    rows,
    config,
    swimmers,
    constraints,
    exceptions
  );

  // Keyed on the Leg N ID when there is one and on the normalized name when
  // there is not, so a coach's write-in shows up here instead of silently
  // weighing nothing against the event limit.
  const bySwimmer = new Map();
  const unavailableSwimmers = readRelayV1Swimmers_(spreadsheet).filter(swimmer =>
    relayV1IsUnavailable_(swimmer, exceptions)
  );
  const unavailableById = new Map(
    unavailableSwimmers.map(swimmer => [swimmer.id, swimmer])
  );
  rows.forEach(row => {
    const eventLabel = `${row[1]} (${row[3]}/${row[4]})`;
    const assignmentEvent = relayV1AssignmentEvent_(row, config);
    const countsTowardEventLimit = assignmentEvent
      ? assignmentEvent.countsTowardEventLimit
      : relayV1CountsTowardEventLimit_(row[1], constraints);
    const isCoachesRelay = relayV1IsCoachesRelay_(row[1]);
    RELAY_V1_LEG_NAME_COLS_0.forEach((nameColumn, legIndex) => {
      const display = String(row[nameColumn] || '').trim();
      if (!display) return;
      const raw = relayV1RawSwimmerName_(display).trim();
      const id = String(row[RELAY_V1_LEG_ID_COLS_0[legIndex]] || '').trim();
      const swimmer = swimmersById.get(id) || unavailableById.get(id) || null;
      const key = id || `name:${relayV1NameKey_(raw)}`;
      if (!bySwimmer.has(key)) {
        bySwimmer.set(key, {
          name: swimmer ? swimmer.name : raw,
          level: swimmer ? swimmer.level : '',
          gender: swimmer ? swimmer.gender : '',
          countedEvents: 0,
          events: [],
          writeIn: !swimmer && !isCoachesRelay,
          unavailable: !!swimmer && unavailableById.has(swimmer.id),
        });
      }
      const entry = bySwimmer.get(key);
      if (countsTowardEventLimit && !isCoachesRelay) entry.countedEvents++;
      entry.events.push(`${eventLabel} - Leg ${legIndex + 1}`);
    });
  });
  const unassigned = relayV1UnassignedSwimmers_(spreadsheet, rows);

  const summarySheetName = 'Relay Swimmer Assignment Summary';
  let sheet = spreadsheet.getSheetByName(summarySheetName);
  if (!sheet) {
    // Migrate the pre-Standard-Meet name if present, so history isn't
    // orphaned under a name this function no longer writes to.
    const legacy = spreadsheet.getSheetByName('Swimmer Assignment Summary');
    if (legacy) {
      legacy.setName(summarySheetName);
      sheet = legacy;
    } else {
      sheet = spreadsheet.insertSheet(summarySheetName);
    }
  }
  sheet.clear();

  const headers = [
    'Swimmer',
    'Level',
    'Gender',
    '# Counted Events',
    '# Relay Entries',
    'Violations',
    'Relay Events',
  ];
  const entered = Array.from(bySwimmer.values()).sort((left, right) =>
    left.name.localeCompare(right.name)
  );
  const violationsFor_ = entry => {
    const reasons = [];
    if (entry.unavailable) reasons.push('marked unavailable for this meet');
    if (entry.writeIn) reasons.push('write-in — not on the roster');
    if (entry.countedEvents > constraints.maxCountedEvents)
      reasons.push(
        `${entry.countedEvents} counted events (max ${constraints.maxCountedEvents})`
      );
    return reasons.join('; ');
  };
  const outputRows = entered
    .map(entry => [
      entry.name,
      entry.level,
      entry.gender,
      entry.countedEvents,
      entry.events.length,
      violationsFor_(entry),
      entry.events.join(' | '),
    ])
    .concat(
      unassigned.map(swimmer => [
        swimmer.name,
        swimmer.level,
        swimmer.gender,
        0,
        0,
        'not entered in any relay',
        '',
      ])
    );

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (outputRows.length) {
    sheet
      .getRange(2, 1, outputRows.length, headers.length)
      .setValues(outputRows);
  }
  sheet
    .getRange(1, 1, 1, headers.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(6, 300);
  sheet.setColumnWidth(7, 500);
  if (outputRows.length) {
    sheet.getRange(2, 4, outputRows.length, 1).setBackgrounds(
      entered
        .map(entry => [
          entry.unavailable
            ? RELAY_V1_UNAVAILABLE_COLOR
            : relayV1LoadColor_(
                entry.countedEvents,
                constraints.maxCountedEvents
              ),
        ])
        .concat(unassigned.map(() => ['#ffffff']))
    );
  }
  applySquadRowColorsToSheet_(sheet);
  return { ok: true, swimmerCount: outputRows.length, unassigned };
}

function relayV1NormalizeMedleyDisplayRows_(
  sheet,
  rows,
  config,
  swimmers,
  constraints,
  exceptions
) {
  if (!rows.length) return;
  const eventByKey = new Map(
    (config || []).map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event,
    ])
  );
  // Notes deliberately untouched: relayV1RefreshAssignmentsSheet_ owns that
  // column now. This used to rewrite it, which stripped any coach text that
  // happened to follow a "Stroke order:" prefix.
  const validationUpdates = [];
  let changed = false;

  rows.forEach((row, rowIndex) => {
    const key = `${String(row[1] || '').trim()}|${relayV1Level_(row[3])}|${relayV1Gender_(row[4])}`;
    const configuredEvent = eventByKey.get(key);
    const event = configuredEvent || {
      event: String(row[1] || '').trim(),
      legs: [],
    };
    if (!relayV1IsMedleyRelay_(event.event)) return;

    RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
      const rawName = relayV1RawSwimmerName_(row[column]);
      const displayName = rawName
        ? relayV1LegDisplayName_(event, legIndex, rawName)
        : '';
      if (row[column] !== displayName) {
        validationUpdates.push({
          row: rowIndex + 2,
          column: column + 1,
          legIndex,
          event,
          swimmers: configuredEvent
            ? relayV1EligibleSwimmersForEvent_(
                swimmers,
                event,
                row[3],
                row[4],
                constraints,
                exceptions
              )
            : swimmers,
          displayName,
        });
        row[column] = displayName;
        changed = true;
      }
    });

  });

  if (!changed) return;
  validationUpdates.forEach(update => {
    sheet.getRange(update.row, update.column).clearDataValidations();
  });
  if (validationUpdates.length) SpreadsheetApp.flush();
  RELAY_V1_LEG_NAME_COLS_0.forEach(column => {
    sheet
      .getRange(2, column + 1, rows.length, 1)
      .setValues(rows.map(row => [row[column]]));
  });
  SpreadsheetApp.flush();
  validationUpdates.forEach(update => {
    relayV1ApplyMedleyLegValidation_(
      sheet.getRange(update.row, update.column),
      update.event,
      update.legIndex,
      update.swimmers,
      update.displayName
    );
  });
}

function relayV1EligibleSwimmersForEvent_(
  swimmers,
  event,
  level,
  gender,
  constraints,
  exceptions
) {
  const eventLevel = relayV1Level_(level);
  const eventGender = relayV1Gender_(gender);
  return (swimmers || []).filter(
    swimmer =>
      relayV1IsManualLevelEligible_(
        swimmer,
        eventLevel,
        constraints,
        exceptions
      ) &&
      (eventGender === 'Mixed' || swimmer.gender === eventGender) &&
      (!event.gradeRestriction || swimmer.grade === event.gradeRestriction)
  );
}

function relayV1ApplyMedleyLegValidation_(
  cell,
  event,
  legIndex,
  swimmers,
  currentDisplayName
) {
  const choices = Array.from(
    new Set(
      (swimmers || [])
        .map(swimmer => relayV1LegDisplayName_(event, legIndex, swimmer.name))
        .filter(Boolean)
        .concat(currentDisplayName || '')
    )
  ).sort((left, right) => left.localeCompare(right));
  if (!choices.length) return;

  cell.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(choices)
      .setAllowInvalid(false)
      .build()
  );
}

function relayV1CoachRelayDropdownNames_(
  swimmers,
  coachNames,
  event,
  legIndex
) {
  const names = (coachNames || [])
    .map(coachName => relayV1LegDisplayName_(event, legIndex, coachName))
    .concat(
      (swimmers || []).map(swimmer =>
        relayV1LegDisplayName_(event, legIndex, swimmer.name)
      )
    );
  return Array.from(new Set(names.filter(Boolean))).sort((left, right) =>
    left.localeCompare(right)
  );
}

const RELAY_V1_LEG_ID_COLS_0 = [6, 9, 12, 15, 18, 21];
const RELAY_V1_LEG_NAME_COLS_0 = [7, 10, 13, 16, 19, 22];
const RELAY_V1_LEG_TIME_COLS_0 = [8, 11, 14, 17, 20, 23];
const RELAY_V1_LEG_NAME_COLS = [8, 11, 14, 17, 20, 23];
const RELAY_V1_PREDICTED_TIME_COL_0 =
  RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Predicted Time');
const RELAY_V1_RELAY_LOADS_COL_0 =
  RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Relay Loads');

// Lets a coach override any leg with a dropdown of eligible (active, matching
// Level/Gender/Grade Restriction) swimmers, instead of only accepting the
// auto-optimized pick.
function applyRelayV1LegDropdowns_(
  sheet,
  swimmers,
  config,
  constraints,
  exceptions,
  coachNames
) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const numRows = lastRow - 1;
  const rows = sheet
    .getRange(2, 1, numRows, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .getValues();
  const namesByGroup = new Map();
  const gradeRestrictionByKey = new Map(
    (config || []).map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event.gradeRestriction,
    ])
  );
  const eventByKey = new Map(
    (config || []).map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event,
    ])
  );

  rows.forEach((row, index) => {
    const level = relayV1Level_(row[3]);
    const gender = relayV1Gender_(row[4]);
    const eventName = String(row[1] || '').trim();
    const eventConfig = eventByKey.get(`${eventName}|${level}|${gender}`);
    const gradeRestriction =
      gradeRestrictionByKey.get(`${eventName}|${level}|${gender}`) || '';
    const isCoachesRelay = relayV1IsCoachesRelay_(eventName);
    const sheetRow = index + 2;
    RELAY_V1_LEG_NAME_COLS.forEach((column, legIndex) => {
      const key = `${eventName}|${level}|${gender}|${gradeRestriction}|${legIndex}|${isCoachesRelay}`;
      if (!namesByGroup.has(key)) {
        const names = isCoachesRelay
          ? relayV1CoachRelayDropdownNames_(
              swimmers,
              coachNames,
              eventConfig || { event: eventName, legs: [] },
              legIndex
            )
          : relayV1EligibleRelayDropdownNames_(
              swimmers,
              level,
              gender,
              gradeRestriction,
              eventConfig || { event: eventName, legs: [] },
              legIndex,
              constraints,
              exceptions
            );
        namesByGroup.set(key, names);
      }
      const names = namesByGroup.get(key);
      const currentValue = String(row[column - 1] || '').trim();
      // Keep whatever is already in the cell as a choice so an existing pick
      // never renders as invalid, and allow invalid input so a coach can type a
      // name that is not on the roster at all. The rules are guidelines: a
      // write-in is accepted and reported, never rejected.
      // Historical note: this used to widen the list only for legs with no
      // Leg N ID, with allowInvalid false. An ID-bearing leg that was not in the
      // eligible list was left out so the cell was flagged — but Sheets refused
      // the coach's typed replacement outright, which is the behaviour this
      // replaces. Stale entries are now surfaced in Notes instead.
      const choices =
        currentValue && !names.includes(currentValue)
          ? [...names, currentValue].sort((left, right) =>
              left.localeCompare(right)
            )
          : names;
      const rule = choices.length
        ? SpreadsheetApp.newDataValidation()
            .requireValueInList(choices)
            .setAllowInvalid(true)
            .build()
        : null;
      const cell = sheet.getRange(sheetRow, column);
      if (rule) cell.setDataValidation(rule);
      else cell.clearDataValidations();
    });
  });
}

function relayV1EligibleRelayDropdownNames_(
  swimmers,
  level,
  gender,
  gradeRestriction,
  event,
  legIndex,
  constraints,
  exceptions
) {
  const isMixed = gender === 'Mixed';
  return Array.from(
    new Set(
      (swimmers || [])
        .filter(
          swimmer =>
            relayV1IsManualLevelEligible_(
              swimmer,
              level,
              constraints,
              exceptions
            ) &&
            (isMixed
              ? swimmer.gender === 'M' || swimmer.gender === 'F'
              : swimmer.gender === gender) &&
            (!gradeRestriction || swimmer.grade === gradeRestriction)
        )
        .map(swimmer => relayV1LegDisplayName_(event, legIndex, swimmer.name))
    )
  ).sort((left, right) => left.localeCompare(right));
}

// ===== NOT SWIMMING block =====

const RELAY_V1_UNAVAILABLE_COLOR = '#ff1493';
const RELAY_V1_UNASSIGNED_BANNER = 'NOT SWIMMING — no relays assigned';

// The assignments grid is followed by a blank spacer row and the NOT SWIMMING
// block, so getLastRow() overshoots the real data. Every read of the grid must
// go through this instead: it counts only the leading rows that carry a Relay
// ID.
function relayV1DataRowCount_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let count = 0;
  while (count < ids.length && String(ids[count][0] || '').trim()) count++;
  return count;
}

function relayV1ReadDataRows_(sheet) {
  const numRows = relayV1DataRowCount_(sheet);
  if (!numRows) return [];
  return sheet
    .getRange(2, 1, numRows, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .getValues();
}

// Active, available swimmers who did not land on a single relay. Matches by
// Swimmer ID and by name, so a coach's write-in counts as being entered.
function relayV1UnassignedSwimmers_(spreadsheet, rows) {
  const configSheet = spreadsheet.getSheetByName(RELAY_V1.config);
  const exceptions = configSheet ? relayV1ReadExceptions_(configSheet) : null;
  const entered = new Set();
  (rows || []).forEach(row => {
    RELAY_V1_LEG_NAME_COLS_0.forEach((nameColumn, legIndex) => {
      const id = String(row[RELAY_V1_LEG_ID_COLS_0[legIndex]] || '').trim();
      if (id) entered.add(id);
      const raw = relayV1RawSwimmerName_(row[nameColumn]).trim();
      if (raw) entered.add(`name:${relayV1NameKey_(raw)}`);
    });
  });
  return readRelayV1Swimmers_(spreadsheet)
    .filter(
      swimmer =>
        !entered.has(swimmer.id) &&
        !entered.has(`name:${relayV1NameKey_(swimmer.name)}`) &&
        !relayV1IsUnavailable_(swimmer, exceptions)
    )
    .sort((left, right) => left.name.localeCompare(right.name));
}

// Clears the spacer row and everything under it. Call before rewriting the
// grid so a shorter lineup cannot leave a stale block stranded below it.
function relayV1ClearUnassignedBlock_(sheet) {
  const firstBlockRow = relayV1DataRowCount_(sheet) + 2;
  const lastRow = sheet.getLastRow();
  if (lastRow < firstBlockRow) return;
  const range = sheet.getRange(
    firstBlockRow,
    1,
    lastRow - firstBlockRow + 1,
    Math.max(sheet.getLastColumn(), 1)
  );
  // clear() does not unmerge. Without this, a run with fewer unassigned
  // swimmers leaves merged bands behind and the next merge() lands wrong.
  range.breakApart();
  range.clear();
}

function relayV1WriteUnassignedBlock_(sheet, unassigned) {
  relayV1ClearUnassignedBlock_(sheet);
  const width = RELAY_V1_ASSIGNMENT_HEADERS.length;
  const startRow = relayV1DataRowCount_(sheet) + 3;
  const needed = startRow + unassigned.length + 1 - sheet.getMaxRows();
  if (needed > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needed);

  const banner = sheet.getRange(startRow, 1, 1, width);
  banner.merge();
  banner
    .setValue(
      unassigned.length
        ? `${RELAY_V1_UNASSIGNED_BANNER} (${unassigned.length})`
        : RELAY_V1_UNASSIGNED_BANNER
    )
    .setBackground(unassigned.length ? RELAY_V1_UNAVAILABLE_COLOR : '#d9ead3')
    .setFontColor(unassigned.length ? '#ffffff' : '#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');

  const lines = unassigned.length
    ? unassigned.map(
        swimmer => `${swimmer.name} — ${swimmer.level} ${swimmer.gender} — 0 relays`
      )
    : ['All active swimmers are entered in at least one relay.'];
  lines.forEach((line, index) => {
    const range = sheet.getRange(startRow + 1 + index, 1, 1, width);
    range.merge();
    range
      .setValue(line)
      .setFontWeight(unassigned.length ? 'bold' : 'normal')
      .setBackground('#ffffff');
  });
}

// Recomputes Predicted Time and Relay Loads, and highlights violations, for
// every row currently on the sheet. Safe to call after either a full
// auto-optimize or a single manual dropdown edit.
function relayV1RefreshAssignmentsSheet_(spreadsheet, sheet) {
  const numRows = relayV1DataRowCount_(sheet);
  if (!numRows) return { ok: false, swimmerCount: 0 };
  const range = sheet.getRange(
    2,
    1,
    numRows,
    RELAY_V1_ASSIGNMENT_HEADERS.length
  );
  const rows = range.getValues();
  // Snapshot of the coach's assignments. Nothing below may change who is
  // swimming: the re-evaluate action recomputes derived columns only. Leg
  // names are compared by swimmer identity rather than by exact text, so the
  // medley "Back: "/"Fly: " prefixing below is still allowed to normalize the
  // display while a genuine reassignment is caught and undone. Only
  // optimizeRelayAssignments_ reassigns swimmers.
  const lockColumn0 = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Lock');
  const frozenNames = rows.map(row =>
    RELAY_V1_LEG_NAME_COLS_0.map(column => row[column])
  );
  const frozenLocks = rows.map(row => row[lockColumn0]);

  const configSheet = spreadsheet.getSheetByName(RELAY_V1.config)
    ? prepareRelayV1Config_(spreadsheet)
    : null;
  const constraints = configSheet
    ? readRelayV1Constraints_(configSheet)
    : { maxCountedEvents: RELAY_V1_MAX_COMPETITOR_EVENTS };
  const config = configSheet
    ? readRelayV1Config_(configSheet, constraints)
    : [];
  const coachNameKeys = new Set(
    (configSheet ? relayV1ReadCoachRelayNames_(configSheet) : []).map(
      relayV1NameKey_
    )
  );
  const legCountByKey = new Map();
  const countsTowardEventLimitByKey = new Map();
  const eventByKey = new Map();
  config.forEach(event => {
    const key = `${event.event}|${event.level}|${event.gender}`;
    legCountByKey.set(key, event.legs.length);
    countsTowardEventLimitByKey.set(key, event.countsTowardEventLimit);
    eventByKey.set(key, event);
  });

  // Coach names can have been selected as swimmers before a Coaches Relay was
  // locked. Keep those legs non-counting when recalculating the live row.
  rows.forEach(row => {
    if (!relayV1IsCoachesRelay_(row[1])) return;
    RELAY_V1_LEG_NAME_COLS_0.forEach((nameColumn, legIndex) => {
      const coachName = relayV1RawSwimmerName_(row[nameColumn]);
      if (!coachNameKeys.has(relayV1NameKey_(coachName))) return;
      row[RELAY_V1_LEG_ID_COLS_0[legIndex]] = '';
      row[RELAY_V1_LEG_TIME_COLS_0[legIndex]] = '';
    });
  });

  const exceptions = configSheet ? relayV1ReadExceptions_(configSheet) : null;
  const swimmersById = new Map(
    readRelayV1Swimmers_(spreadsheet).map(swimmer => [swimmer.id, swimmer])
  );
  // Key on the Leg N ID when there is one, on the normalized name when there
  // is not. Counting by ID alone made a hand-typed swimmer weigh nothing, so a
  // coach could push someone past the limit and see no warning at all.
  const legKey_ = (row, legIndex) => {
    const id = String(row[RELAY_V1_LEG_ID_COLS_0[legIndex]] || '').trim();
    if (id) return id;
    const raw = relayV1RawSwimmerName_(
      row[RELAY_V1_LEG_NAME_COLS_0[legIndex]]
    ).trim();
    return raw ? `name:${relayV1NameKey_(raw)}` : '';
  };
  const countById = new Map();
  rows.forEach(row => {
    const key = `${String(row[1] || '').trim()}|${relayV1Level_(row[3])}|${relayV1Gender_(row[4])}`;
    const countsTowardEventLimit = countsTowardEventLimitByKey.has(key)
      ? countsTowardEventLimitByKey.get(key)
      : relayV1CountsTowardEventLimit_(row[1], constraints);
    if (!countsTowardEventLimit) return;
    if (relayV1IsCoachesRelay_(row[1])) return;
    RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
      const legIdentity = legKey_(row, legIndex);
      if (legIdentity)
        countById.set(legIdentity, (countById.get(legIdentity) || 0) + 1);
    });
  });

  const backgrounds = rows.map(() =>
    RELAY_V1_LEG_NAME_COLS_0.map(() => '#ffffff')
  );

  rows.forEach((row, rowIndex) => {
    const key = `${String(row[1] || '').trim()}|${relayV1Level_(row[3])}|${relayV1Gender_(row[4])}`;
    const eventConfig = eventByKey.get(key);
    if (eventConfig && relayV1IsMedleyRelay_(eventConfig.event)) {
      RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
        const rawName = relayV1RawSwimmerName_(row[column]);
        if (rawName)
          row[column] = relayV1LegDisplayName_(eventConfig, legIndex, rawName);
      });
    }
    // Unused leg slots (events with fewer than RELAY_V1_MAX_LEGS legs) are
    // always blank by design and must not count as "missing".
    const legCount = legCountByKey.has(key)
      ? legCountByKey.get(key)
      : relayV1IsMedleyRelay_(row[1])
        ? RELAY_V1_MEDLEY_STROKES.length
        : RELAY_V1_MAX_LEGS;
    const names = RELAY_V1_LEG_NAME_COLS_0.map(column =>
      String(row[column] || '').trim()
    );
    const ids = RELAY_V1_LEG_ID_COLS_0.map(column =>
      String(row[column] || '').trim()
    );
    const seconds = RELAY_V1_LEG_TIME_COLS_0.map(column =>
      relayV1TimeToSeconds_(row[column])
    );
    const activeNames = names.slice(0, legCount);
    const activeSeconds = seconds.slice(0, legCount);
    const estimated = RELAY_V1_LEG_TIME_COLS_0.slice(0, legCount).some(column =>
      String(row[column] || '').includes('*')
    );
    const missingLegs = activeNames.filter(name => !name).length;
    const unknownTimeLegs = activeSeconds.filter(
      (value, index) => activeNames[index] && value === null
    ).length;
    const predictedSeconds =
      missingLegs || unknownTimeLegs
        ? null
        : activeSeconds.reduce((sum, value) => sum + value, 0);
    row[RELAY_V1_PREDICTED_TIME_COL_0] = relayV1FormatTime_(
      predictedSeconds,
      estimated
    );

    const countsTowardEventLimit = countsTowardEventLimitByKey.has(key)
      ? countsTowardEventLimitByKey.get(key)
      : relayV1CountsTowardEventLimit_(row[1], constraints);
    const isCoachesRelay = relayV1IsCoachesRelay_(row[1]);
    const legKeys = RELAY_V1_LEG_NAME_COLS_0.map((column, legIndex) =>
      legKey_(row, legIndex)
    );
    row[RELAY_V1_RELAY_LOADS_COL_0] = names
      .map((name, index) =>
        name
          ? isCoachesRelay && !ids[index]
            ? `${name}: exempt`
            : countsTowardEventLimit
              ? `${name}: ${countById.get(legKeys[index]) || 1}/${constraints.maxCountedEvents}`
              : `${name}: exempt`
          : null
      )
      .filter(Boolean)
      .join(' | ');

    const maxAllowed = countsTowardEventLimit
      ? constraints.maxCountedEvents
      : Infinity;
    const rowIssues = [];
    RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
      const name = names[legIndex];
      if (!name) return;
      const legIdentity = legKeys[legIndex];
      const swimmer = swimmersById.get(ids[legIndex]);
      const rawName = relayV1RawSwimmerName_(name).trim();
      const isCoachName = coachNameKeys.has(relayV1NameKey_(rawName));
      const writeIn = !swimmer && !isCoachName;
      const unavailable =
        !!swimmer && relayV1IsUnavailable_(swimmer, exceptions);
      const duplicateInRow =
        legIdentity &&
        legKeys.filter(key => key && key === legIdentity).length > 1;
      const load = countById.get(legIdentity) || 0;
      const overCap = load > maxAllowed;

      if (unavailable) {
        // Entered while marked unavailable — the one thing the coach has to
        // resolve before the meet, so it outranks every other colour.
        backgrounds[rowIndex][legIndex] = RELAY_V1_UNAVAILABLE_COLOR;
        rowIssues.push(`${rawName}: marked unavailable for this meet.`);
      } else if (duplicateInRow || overCap) {
        backgrounds[rowIndex][legIndex] = '#f4cccc';
      } else {
        backgrounds[rowIndex][legIndex] = relayV1LoadColor_(
          countsTowardEventLimit ? load : 0,
          constraints.maxCountedEvents
        );
      }
      if (duplicateInRow)
        rowIssues.push(`${rawName}: entered twice in this relay.`);
      if (overCap)
        rowIssues.push(
          `${rawName}: ${load} counted events (max ${constraints.maxCountedEvents}).`
        );
      if (writeIn)
        rowIssues.push(
          `${rawName}: write-in — not on the roster, no seed time.`
        );
    });
    // Notes is composed from scratch every run, never appended to. Appending
    // would restate the same violation on each re-evaluate until the cell was
    // unreadable, and the coach re-evaluates often.
    const notesColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes');
    row[notesColumn] = [
      eventConfig && relayV1IsMedleyRelay_(eventConfig.event)
        ? relayV1MedleyStrokeGuide_(eventConfig)
        : '',
    ]
      .concat(rowIssues)
      .concat(
        missingLegs
          ? [
              missingLegs === legCount
                ? 'Unassigned.'
                : `${missingLegs} leg(s) still open.`,
            ]
          : []
      )
      .filter(Boolean)
      .join(' ');
  });

  // Enforce the guarantee rather than assume it: a bug above that reassigned a
  // swimmer would be silent and unrecoverable, so any leg whose occupant
  // changed identity is restored, and Lock is restored outright.
  rows.forEach((row, rowIndex) => {
    RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
      const before = frozenNames[rowIndex][legIndex];
      const sameSwimmer =
        relayV1NameKey_(relayV1RawSwimmerName_(row[column])) ===
        relayV1NameKey_(relayV1RawSwimmerName_(before));
      if (!sameSwimmer) row[column] = before;
    });
    row[lockColumn0] = frozenLocks[rowIndex];
  });
  range.setValues(rows);
  RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
    const columnBackgrounds = backgrounds.map(rowBackgrounds => [
      rowBackgrounds[legIndex],
    ]);
    sheet
      .getRange(2, column + 1, numRows, 1)
      .setBackgrounds(columnBackgrounds)
      .setFontColors(
        columnBackgrounds.map(([color]) => [
          color === RELAY_V1_UNAVAILABLE_COLOR ? '#ffffff' : '#000000',
        ])
      );
  });
  relayV1WriteUnassignedBlock_(sheet, relayV1UnassignedSwimmers_(spreadsheet, rows));
  return refreshRelaySwimmerSummary_(spreadsheet);
}

function relayV1LoadColor_(load, maxCountedEvents) {
  if (!load) return '#ffffff';
  if (load > maxCountedEvents) return '#f4cccc';
  if (load >= maxCountedEvents) return '#f6b26b';
  if (load === maxCountedEvents - 1) return '#ffe599';
  if (load === 2) return '#b6d7a8';
  return '#d9ead3';
}

// Fires when a coach picks a new name from a Leg dropdown on Relay
// Assignments: syncs the hidden Leg ID cell, looks up a predicted time for
// the newly picked swimmer, and refreshes totals/violation highlighting.
function handleRelayAssignmentEdit_(event) {
  const range = event.range;
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  const column = range.getColumn();
  const legIndex = RELAY_V1_LEG_NAME_COLS.indexOf(column);
  if (legIndex === -1 || range.getRow() < 2) return;

  const sheet = range.getSheet();
  const row = range.getRow();
  const spreadsheet = sheet.getParent();
  if (!relayV1SameHeaders_(sheet, RELAY_V1_ASSIGNMENT_HEADERS)) return;

  const rowValues = sheet
    .getRange(row, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .getValues()[0];
  const newName = String(rowValues[column - 1] || '').trim();
  const rawName = relayV1RawSwimmerName_(newName);
  const idColumn = column - 1;
  const timeColumn = column + 1;

  if (!newName) {
    sheet.getRange(row, idColumn).setValue('');
    sheet.getRange(row, timeColumn).setValue('');
    relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
    return;
  }

  const level = relayV1Level_(rowValues[3]);
  const gender = relayV1Gender_(rowValues[4]);
  const isMixed = gender === 'Mixed';
  const configSheet = spreadsheet.getSheetByName(RELAY_V1.config)
    ? prepareRelayV1Config_(spreadsheet)
    : null;
  const constraints = configSheet ? readRelayV1Constraints_(configSheet) : null;
  const exceptions = configSheet ? relayV1ReadExceptions_(configSheet) : null;
  const coachNames = configSheet
    ? relayV1ReadCoachRelayNames_(configSheet)
    : [];
  const config = configSheet
    ? readRelayV1Config_(configSheet, constraints)
    : [];
  const eventConfig = config.find(
    candidate =>
      candidate.event === String(rowValues[1] || '').trim() &&
      candidate.level === level &&
      candidate.gender === gender
  );
  const gradeRestriction = eventConfig ? eventConfig.gradeRestriction : '';

  const swimmers = readRelayV1Swimmers_(spreadsheet).filter(
    candidate => !relayV1IsUnavailable_(candidate, exceptions)
  );
  if (relayV1IsCoachesRelay_(rowValues[1])) {
    const coachName = coachNames.find(
      name => relayV1NameKey_(name) === relayV1NameKey_(rawName)
    );
    if (coachName) {
      sheet.getRange(row, column).setValue(coachName);
      sheet.getRange(row, idColumn).setValue('');
      sheet.getRange(row, timeColumn).setValue('');
      relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
      return;
    }

    const coachRelaySwimmer = swimmers.find(
      candidate => candidate.name === rawName
    );
    if (!coachRelaySwimmer) {
      // Not a configured coach and not on the roster: keep it as a write-in.
      // No ID and no time, and the refresh reports it.
      sheet.getRange(row, idColumn).setValue('');
      sheet.getRange(row, timeColumn).setValue('');
      relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
      return;
    }

    const coachRelayLegEvent = eventConfig ? eventConfig.legs[legIndex] : null;
    const coachRelayEstimate = coachRelayLegEvent
      ? relayV1TimeEstimate_(coachRelaySwimmer, coachRelayLegEvent)
      : { seconds: null, estimated: false };
    sheet
      .getRange(row, column)
      .setValue(
        relayV1LegDisplayName_(
          eventConfig || { event: rowValues[1], legs: [] },
          legIndex,
          coachRelaySwimmer.name
        )
      );
    sheet.getRange(row, idColumn).setValue(coachRelaySwimmer.id);
    sheet
      .getRange(row, timeColumn)
      .setValue(
        relayV1FormatTime_(
          coachRelayEstimate.seconds,
          coachRelayEstimate.estimated
        )
      );
    relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
    return;
  }

  const swimmer = swimmers.find(
    candidate =>
      candidate.name === rawName &&
      relayV1IsManualLevelEligible_(
        candidate,
        level,
        constraints,
        exceptions
      ) &&
      (isMixed
        ? candidate.gender === 'M' || candidate.gender === 'F'
        : candidate.gender === gender) &&
      (!gradeRestriction || candidate.grade === gradeRestriction)
  );
  if (!swimmer) {
    // The name stays exactly as typed. A coach write-in ("Big Bird") or an
    // ineligible pick is kept with a blank ID and no predicted time, and
    // relayV1RefreshAssignmentsSheet_ colors it and lists it in Notes. The
    // rules are guidelines — this used to raise a modal and wipe the cell.
    sheet.getRange(row, idColumn).setValue('');
    sheet.getRange(row, timeColumn).setValue('');
    relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
    return;
  }

  const legEvent = eventConfig ? eventConfig.legs[legIndex] : null;
  const estimate = legEvent
    ? relayV1TimeEstimate_(swimmer, legEvent)
    : { seconds: null, estimated: false };

  sheet
    .getRange(row, column)
    .setValue(
      relayV1LegDisplayName_(
        eventConfig || { event: rowValues[1], legs: [] },
        legIndex,
        swimmer.name
      )
    );
  sheet.getRange(row, idColumn).setValue(swimmer.id);
  sheet
    .getRange(row, timeColumn)
    .setValue(relayV1FormatTime_(estimate.seconds, estimate.estimated));

  relayV1RefreshAssignmentsSheet_(spreadsheet, sheet);
}
