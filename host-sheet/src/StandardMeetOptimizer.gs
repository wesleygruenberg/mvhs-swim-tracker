// Standard (regular dual/invitational) swim meet optimizer: individual
// events + relays in one meet, as opposed to RelayOptimizer.gs's relay-only
// tryout meet. Self-contained, mirrors RelayOptimizer.gs's architecture
// (ID-based swimmer refs, per-row Lock, meet-scoped exceptions) and reuses
// its generic helpers directly (time parsing/estimation, level eligibility,
// name utilities) rather than duplicating them.

const STANDARD_MEET_V1 = {
  events: 'Standard Meet Events',
  assignments: 'Standard Meet Assignments',
};

const STANDARD_MEET_V1_PRINT_SHEET = 'Standard Meet Print Sheet';
const STANDARD_MEET_V1_SUMMARY_SHEET = 'Standard Meet Swimmer Assignment Summary';

const STANDARD_MEET_V1_CONFIG_HEADERS = [
  'Event #',
  'Priority',
  'Active',
  'Event',
  'Type',
  'Level',
  'Gender',
  'Individual Event',
  'Leg 1 Event',
  'Leg 2 Event',
  'Leg 3 Event',
  'Leg 4 Event',
  'Grade Restriction',
  'Max Entries',
];
const STANDARD_MEET_V1_CONFIG_HEADER_ROW = 7;

const STANDARD_MEET_V1_CONSTRAINTS_LABELS = [
  ['Option A - Max Individual Events', 3],
  ['Option A - Max Relay Events', 1],
  ['Option B - Max Individual Events', 2],
  ['Option B - Max Relay Events', 2],
];

const STANDARD_MEET_V1_EXCEPTION_FIRST_COLUMN = 16;
const STANDARD_MEET_V1_EXCEPTION_FIRST_DATA_ROW = 3;
const STANDARD_MEET_V1_EXCEPTION_MAX_ROWS = 20;

const STANDARD_MEET_V1_ASSIGNMENT_HEADERS = [
  'Entry ID',
  'Event #',
  'Event',
  'Type',
  'Level',
  'Gender',
  'Entry #',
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
  'Predicted Time',
  'Loads',
  'Notes',
];
const STANDARD_MEET_V1_LEG_ID_COLS_0 = [8, 11, 14, 17];
const STANDARD_MEET_V1_LEG_NAME_COLS_0 = [9, 12, 15, 18];
const STANDARD_MEET_V1_LEG_TIME_COLS_0 = [10, 13, 16, 19];

// ===== Menu-facing wrappers =====

function initializeStandardMeetOptimizer() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const choice = ui.alert(
    'Set Up Standard Meet Optimizer',
    'This creates an editable Standard Meet Events configuration (seeded with the standard 11-event dual-meet program, if not already present) and a Standard Meet Assignments sheet. Existing event rows are never cleared or reseeded. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (choice !== ui.Button.YES) return;
  const config = standardMeetV1PrepareConfig_(spreadsheet);
  const seeded = standardMeetV1SeedDefaultEventsIfEmpty_(config);
  standardMeetV1PrepareAssignments_(spreadsheet);
  ui.alert(
    seeded
      ? 'Standard Meet Events is ready with the standard 11-event program. Adjust Max Entries, Active, and Priority as needed, then run "Optimize Standard Meet Assignments".'
      : 'Standard Meet Events already has event rows — left as-is. Run "Optimize Standard Meet Assignments" when ready.'
  );
}

function optimizeStandardMeetAssignments() {
  const spreadsheet = SpreadsheetApp.getActive();
  if (!spreadsheet.getSheetByName(STANDARD_MEET_V1.events)) {
    SpreadsheetApp.getUi().alert(
      'Run "Set Up Standard Meet Optimizer" first to create the editable Standard Meet Events sheet.'
    );
    return;
  }
  SpreadsheetApp.getUi().alert(
    standardMeetV1Summary_(optimizeStandardMeetAssignments_(spreadsheet))
  );
}

function regenerateAllStandardMeetAssignments() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = standardMeetV1PrepareAssignments_(spreadsheet);
  const unlocked = standardMeetV1UnlockAllRows_(assignments);
  const result = optimizeStandardMeetAssignments_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `${standardMeetV1Summary_(result)} ${unlocked} entry(ies) unlocked and regenerated.`
  );
}

function refreshStandardMeetExceptionControls() {
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = standardMeetV1PrepareConfig_(spreadsheet);
  formatStandardMeetV1Config_(sheet);
  SpreadsheetApp.getUi().alert(
    'Standard Meet Participation Exceptions is ready in columns P:R on Standard Meet Events.'
  );
}

function applyStandardMeetExceptionsAndOptimize() {
  const spreadsheet = SpreadsheetApp.getActive();
  const configSheet = standardMeetV1PrepareConfig_(spreadsheet);
  const plan = standardMeetV1ReadExceptionPlan_(configSheet);
  const swimmers = readRelayV1Swimmers_(spreadsheet);
  const selectedSwimmers = relayV1ResolveExceptionSwimmers_(swimmers, plan);

  standardMeetV1WriteExceptions_(configSheet, plan);
  const lockResult = standardMeetV1LockUnaffectedRows_(
    spreadsheet,
    selectedSwimmers,
    plan
  );
  const result = optimizeStandardMeetAssignments_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `${standardMeetV1Summary_(result)} ${lockResult.locked} unaffected entry(ies) locked; ${lockResult.unlocked} entry(ies) left unlocked for the listed swimmers.`
  );
}

// Re-reads the grid, recomputes every derived column and rebuilds all three
// outputs. Deliberately does not touch a single assignment — locked or not.
// Only "Optimize Standard Meet Assignments" changes who swims what.
function refreshStandardMeetAndPrintOutputs() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments || !standardMeetV1DataRowCount_(assignments)) {
    SpreadsheetApp.getUi().alert(
      'Run "Optimize Standard Meet Assignments" first — there is nothing to evaluate yet.'
    );
    return;
  }
  const result = standardMeetV1RefreshAssignmentsSheet_(
    spreadsheet,
    assignments
  );
  createStandardMeetPrintSheet(true);
  generateStandardMeetEntryCards(true);
  SpreadsheetApp.getUi().alert(
    [
      'Standard meet re-evaluated. No assignments were changed.',
      `${result.swimmerCount} swimmer row(s) in the summary; ${result.violationCount} entry(ies) with violations.`,
      result.unassigned.length
        ? `${result.unassigned.length} active swimmer(s) are NOT SWIMMING — see the block at the bottom of Standard Meet Assignments.`
        : 'Every active swimmer is entered in at least one event.',
      'Print sheet and entry cards were regenerated.',
    ].join('\n')
  );
}

function buildStandardMeetSwimmerSummary() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments || !standardMeetV1DataRowCount_(assignments)) {
    SpreadsheetApp.getUi().alert(
      'Run "Optimize Standard Meet Assignments" first — there are no assignments yet.'
    );
    return;
  }
  const result = standardMeetV1RefreshSwimmerSummary_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `Standard Meet Swimmer Assignment Summary refreshed: ${result.swimmerCount} row(s), including write-ins and swimmers with no events.`
  );
}

// ===== Constraints block (rows 1-5, columns A:B) =====

function standardMeetV1EnsureConstraintsLayout_(sheet) {
  sheet.getRange(1, 1).setValue('Standard Meet Optimizer Constraints');
  const existing = sheet
    .getRange(2, 1, STANDARD_MEET_V1_CONSTRAINTS_LABELS.length, 2)
    .getValues();
  const values = STANDARD_MEET_V1_CONSTRAINTS_LABELS.map(([label, def], i) => [
    label,
    existing[i][1] === '' ? def : existing[i][1],
  ]);
  sheet.getRange(2, 1, values.length, 2).setValues(values);
  sheet
    .getRange(2, 2, values.length, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireNumberBetween(0, 20)
        .setAllowInvalid(false)
        .build()
    );
}

// A swimmer's assignment is valid under EITHER Option A or Option B — e.g.
// the default 3 individual + 1 relay, OR 2 individual + 2 relay.
function standardMeetV1ReadConstraints_(sheet) {
  const values = sheet
    .getRange(2, 1, STANDARD_MEET_V1_CONSTRAINTS_LABELS.length, 2)
    .getValues();
  const byLabel = new Map(values.map(row => [String(row[0] || '').trim(), row[1]]));
  const num = (label, def) => {
    const value = Number(byLabel.get(label));
    return Number.isFinite(value) ? value : def;
  };
  return {
    optionAIndividual: num('Option A - Max Individual Events', 3),
    optionARelay: num('Option A - Max Relay Events', 1),
    optionBIndividual: num('Option B - Max Individual Events', 2),
    optionBRelay: num('Option B - Max Relay Events', 2),
    // Cross-level exceptions always take effect once listed — there's no
    // separate opt-in checkbox here (unlike Relay Events), since listing a
    // swimmer under Varsity-to-JV / JV-to-Varsity already states intent.
    allowVarsityInJv: true,
    allowJvInVarsity: true,
    crossLevelFillAfterSameLevel: true,
  };
}

function standardMeetV1WithinLimits_(individualCount, relayCount, constraints) {
  const optionA =
    individualCount <= constraints.optionAIndividual &&
    relayCount <= constraints.optionARelay;
  const optionB =
    individualCount <= constraints.optionBIndividual &&
    relayCount <= constraints.optionBRelay;
  return optionA || optionB;
}

function standardMeetV1CanAssign_(
  individualCount,
  relayCount,
  addingIndividual,
  constraints
) {
  const nextIndividual = individualCount + (addingIndividual ? 1 : 0);
  const nextRelay = relayCount + (addingIndividual ? 0 : 1);
  return standardMeetV1WithinLimits_(nextIndividual, nextRelay, constraints);
}

// ===== Event table (header row 7, seeded with the standard 11-event
// program in NFHS dual-meet order; Event # doubles as fill Priority) =====

function standardMeetV1ConfigHeaderRow_(sheet) {
  if (
    sheet.getLastRow() < 1 ||
    sheet.getLastColumn() < STANDARD_MEET_V1_CONFIG_HEADERS.length
  )
    return 0;
  const rows = sheet
    .getRange(
      1,
      1,
      Math.min(sheet.getLastRow(), STANDARD_MEET_V1_CONFIG_HEADER_ROW + 1),
      STANDARD_MEET_V1_CONFIG_HEADERS.length
    )
    .getDisplayValues();
  const index = rows.findIndex(row =>
    STANDARD_MEET_V1_CONFIG_HEADERS.every((header, column) => row[column] === header)
  );
  return index === -1 ? 0 : index + 1;
}

function standardMeetV1SameConfigHeaders_(sheet) {
  return !!standardMeetV1ConfigHeaderRow_(sheet);
}

function standardMeetV1EnsureConfigLayout_(sheet) {
  standardMeetV1EnsureConstraintsLayout_(sheet);
  if (!standardMeetV1ConfigHeaderRow_(sheet)) {
    sheet
      .getRange(
        STANDARD_MEET_V1_CONFIG_HEADER_ROW,
        1,
        1,
        STANDARD_MEET_V1_CONFIG_HEADERS.length
      )
      .setValues([STANDARD_MEET_V1_CONFIG_HEADERS]);
  }
}

function standardMeetV1PrepareConfig_(spreadsheet) {
  const config =
    spreadsheet.getSheetByName(STANDARD_MEET_V1.events) ||
    spreadsheet.insertSheet(STANDARD_MEET_V1.events);
  standardMeetV1EnsureConfigLayout_(config);
  standardMeetV1EnsureExceptionControls_(config);
  return config;
}

// Never clears/reseeds existing rows — only fills the table when it's
// genuinely empty, so re-running "Set Up" is always safe.
function standardMeetV1SeedDefaultEventsIfEmpty_(sheet) {
  const headerRow = standardMeetV1ConfigHeaderRow_(sheet);
  if (!headerRow) return false;
  const dataRows = sheet.getLastRow() - headerRow;
  if (dataRows > 0) return false;
  const defaults = standardMeetV1DefaultEvents_();
  sheet
    .getRange(headerRow + 1, 1, defaults.length, STANDARD_MEET_V1_CONFIG_HEADERS.length)
    .setValues(defaults);
  formatStandardMeetV1Config_(sheet);
  return true;
}

// Per-event Varsity/JV entry counts, taken from the coach-provided
// HS_Swim_Meet_Entries_By_Gender.xlsx template (Girls/Boys tabs are
// identical). 500 Free and 400 Free Relay have no JV section in that
// template — jv: 0 marks those JV rows inactive by default rather than
// omitting them, so a coach can still switch them on later if the rules
// change. Keyed by canonical Event name, shared by the default seed and by
// syncStandardMeetEntryCounts() (which updates an already-seeded sheet).
//
// JV swims shorter distances in events 3 and 5, so those events carry a
// different canonical name per level: an entry with only a `jv` key is a
// JV-only event name, and one with only `varsity` is Varsity-only. A missing
// key means "this event has no row at that level" — never "default to 1".
const STANDARD_MEET_V1_ENTRY_TEMPLATE_ = {
  '200 Medley Relay': { varsity: 3, jv: 3 },
  '200 Free': { varsity: 3, jv: 3 },
  '200 IM': { varsity: 3 },
  '100 IM': { jv: 3 },
  '50 Free': { varsity: 6, jv: 6 },
  '100 Fly': { varsity: 3 },
  '50 Fly': { jv: 3 },
  '100 Free': { varsity: 3, jv: 3 },
  '500 Free': { varsity: 3, jv: 0 },
  '200 Free Relay': { varsity: 3, jv: 3 },
  '100 Back': { varsity: 3, jv: 3 },
  '100 Breast': { varsity: 3, jv: 3 },
  '400 Free Relay': { varsity: 3, jv: 0 },
};

// JV rows seeded before the per-level rename. Maps the old canonical name to
// the new one so syncStandardMeetEntryCounts() can migrate an existing sheet
// in place instead of forcing a reseed.
const STANDARD_MEET_V1_JV_EVENT_RENAMES_ = {
  '200 IM': '100 IM',
  '100 Fly': '50 Fly',
};

// Max entries for one (Event name, Level) pair, or undefined when the event
// has no row at that level.
function standardMeetV1MaxEntries_(name, level) {
  const counts = STANDARD_MEET_V1_ENTRY_TEMPLATE_[name];
  if (!counts) return undefined;
  return level === 'Varsity' ? counts.varsity : counts.jv;
}

// The standard 11-event NFHS dual-meet program, in meet order (also used as
// each event's Event # and default fill Priority). JV swims a shorter
// distance in two events, so the canonical Event name is per-level: JV's
// event 3 is "100 IM" and its event 5 is "50 Fly". The "Individual Event"
// column is the separate Tryouts lookup key used for seed-time ranking, which
// is why JV's 50 Fly looks up the practice-distance "*50 Fly" split.
function standardMeetV1DefaultEvents_() {
  const groups = [
    ['Varsity', 'M'],
    ['Varsity', 'F'],
    ['JV', 'M'],
    ['JV', 'F'],
  ];
  const rows = [];
  // `varsity` / `jv` are each {name, lookup}; passing a bare string means the
  // same canonical name at both levels.
  const spec_ = (value, level) =>
    typeof value === 'string'
      ? { name: value, lookup: value }
      : { name: value.name, lookup: value.lookup || value.name };
  const addIndividual_ = (eventNumber, varsity, jv) => {
    groups.forEach(([level, gender]) => {
      const spec = spec_(level === 'Varsity' ? varsity : jv, level);
      const maxEntries = standardMeetV1MaxEntries_(spec.name, level) || 0;
      rows.push([
        eventNumber,
        eventNumber,
        maxEntries > 0,
        spec.name,
        'Individual',
        level,
        gender,
        spec.lookup,
        '',
        '',
        '',
        '',
        '',
        maxEntries,
      ]);
    });
  };
  const addRelay_ = (eventNumber, name, legValues) => {
    groups.forEach(([level, gender]) => {
      const maxEntries = standardMeetV1MaxEntries_(name, level) || 0;
      rows.push([
        eventNumber,
        eventNumber,
        maxEntries > 0,
        name,
        'Relay',
        level,
        gender,
        '',
        ...legValues,
        '',
        maxEntries,
      ]);
    });
  };
  addRelay_(1, '200 Medley Relay', ['*50 Back', '*50 Breast', '*50 Fly', '50 Free']);
  addIndividual_(2, '200 Free', '200 Free');
  addIndividual_(3, '200 IM', '100 IM');
  addIndividual_(4, '50 Free', '50 Free');
  addIndividual_(5, '100 Fly', { name: '50 Fly', lookup: '*50 Fly' });
  addIndividual_(6, '100 Free', '100 Free');
  addIndividual_(7, '500 Free', '500 Free');
  addRelay_(8, '200 Free Relay', ['50 Free', '50 Free', '50 Free', '50 Free']);
  addIndividual_(9, '100 Back', '100 Back');
  addIndividual_(10, '100 Breast', '100 Breast');
  addRelay_(11, '400 Free Relay', ['100 Free', '100 Free', '100 Free', '100 Free']);
  return rows;
}

// Renames JV event rows seeded before the per-level split (200 IM -> 100 IM,
// 100 Fly -> 50 Fly) and resets their Tryouts lookup key. Returns the number
// of rows changed. Mutates `dataValues` in place; the caller writes it back.
function standardMeetV1RenameJvEventRows_(dataValues, index) {
  let renamed = 0;
  dataValues.forEach(row => {
    if (relayV1Level_(relayV1Cell_(row, index, 'Level')) !== 'JV') return;
    const oldName = String(relayV1Cell_(row, index, 'Event') || '').trim();
    const newName = STANDARD_MEET_V1_JV_EVENT_RENAMES_[oldName];
    if (!newName) return;
    row[index.Event] = newName;
    row[index['Individual Event']] =
      newName === '50 Fly' ? '*50 Fly' : newName;
    renamed++;
  });
  return renamed;
}

// standardMeetV1Id_ derives Entry ID from the event name, so a JV rename would
// orphan every existing assignment row — and with it the coach's Lock
// checkboxes, since locks are matched by Entry ID. Rewrite Event and Entry ID
// on the assignments grid in the same pass. Swimmers, times and locks are left
// exactly as they are.
function standardMeetV1RenameJvAssignmentRows_(spreadsheet) {
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments) return 0;
  const rows = standardMeetV1ReadDataRows_(assignments);
  if (!rows.length) return 0;
  const eventColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Event');
  const entryNumColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Entry #');
  let renamed = 0;
  const updates = rows.map(row => {
    const oldName = String(row[eventColumn] || '').trim();
    const newName = STANDARD_MEET_V1_JV_EVENT_RENAMES_[oldName];
    if (!newName || relayV1Level_(row[4]) !== 'JV') {
      return [row[0], oldName];
    }
    renamed++;
    return [
      standardMeetV1Id_(
        { event: newName, level: relayV1Level_(row[4]), gender: relayV1Gender_(row[5]) },
        row[entryNumColumn]
      ),
      newName,
    ];
  });
  if (!renamed) return 0;
  assignments
    .getRange(2, 1, updates.length, 1)
    .setValues(updates.map(update => [update[0]]));
  assignments
    .getRange(2, eventColumn + 1, updates.length, 1)
    .setValues(updates.map(update => [update[1]]));
  return renamed;
}

// Updates Max Entries (and Active, for events with no section at a level) on
// an already-seeded Standard Meet Events sheet to match
// STANDARD_MEET_V1_ENTRY_TEMPLATE_, matched by (Event, Level) so it never
// touches Priority, custom rows, or any other hand-edited field. Also migrates
// JV rows seeded under the old shared event names.
function syncStandardMeetEntryCounts() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = spreadsheet.getSheetByName(STANDARD_MEET_V1.events);
  if (!sheet) {
    ui.alert('Run "Set Up Standard Meet Optimizer" first to create the Standard Meet Events sheet.');
    return;
  }
  const headerRow = standardMeetV1ConfigHeaderRow_(sheet);
  if (!headerRow) {
    ui.alert('Standard Meet Events is missing its event table header row.');
    return;
  }
  const dataRows = sheet.getLastRow() - headerRow;
  if (dataRows <= 0) {
    ui.alert('Standard Meet Events has no event rows yet.');
    return;
  }
  const values = sheet
    .getRange(headerRow, 1, dataRows + 1, STANDARD_MEET_V1_CONFIG_HEADERS.length)
    .getValues();
  const index = relayV1HeaderIndex_(values[0]);
  let updated = 0;
  const dataValues = values.slice(1);
  const renamedEvents = standardMeetV1RenameJvEventRows_(dataValues, index);
  dataValues.forEach(row => {
    const eventName = String(relayV1Cell_(row, index, 'Event') || '').trim();
    const level = relayV1Level_(relayV1Cell_(row, index, 'Level'));
    const maxEntries = standardMeetV1MaxEntries_(eventName, level);
    if (maxEntries === undefined) return;
    row[index['Max Entries']] = maxEntries;
    row[index.Active] = maxEntries > 0;
    updated++;
  });
  sheet
    .getRange(headerRow + 1, 1, dataValues.length, STANDARD_MEET_V1_CONFIG_HEADERS.length)
    .setValues(dataValues);
  formatStandardMeetV1Config_(sheet);
  const renamedAssignments = renamedEvents
    ? standardMeetV1RenameJvAssignmentRows_(spreadsheet)
    : 0;
  ui.alert(
    [
      `${updated} row(s) updated to match HS_Swim_Meet_Entries_By_Gender.xlsx (Max Entries, and Active for the events with no section at that level).`,
      renamedEvents
        ? `${renamedEvents} JV event row(s) renamed to the JV distance (200 IM -> 100 IM, 100 Fly -> 50 Fly).`
        : '',
      renamedAssignments
        ? `${renamedAssignments} existing assignment row(s) renumbered to match; swimmers and locks were preserved.`
        : '',
    ]
      .filter(Boolean)
      .join('\n\n')
  );
}

function standardMeetV1ReadConfig_(sheet) {
  const headerRow = standardMeetV1ConfigHeaderRow_(sheet);
  if (!headerRow) return [];
  const dataRows = sheet.getLastRow() - headerRow;
  if (dataRows <= 0) return [];
  const values = sheet
    .getRange(headerRow, 1, dataRows + 1, STANDARD_MEET_V1_CONFIG_HEADERS.length)
    .getValues();
  const index = relayV1HeaderIndex_(values[0]);
  return values
    .slice(1)
    .map(row => ({
      eventNumber: relayV1Cell_(row, index, 'Event #'),
      priority: Number(relayV1Cell_(row, index, 'Priority')) || 999,
      active: relayV1Boolean_(relayV1Cell_(row, index, 'Active')),
      event: String(relayV1Cell_(row, index, 'Event') || '').trim(),
      type:
        String(relayV1Cell_(row, index, 'Type') || '').trim() === 'Relay'
          ? 'Relay'
          : 'Individual',
      level: relayV1Level_(relayV1Cell_(row, index, 'Level')),
      gender: relayV1Gender_(relayV1Cell_(row, index, 'Gender')),
      individualEvent: String(
        relayV1Cell_(row, index, 'Individual Event') || ''
      ).trim(),
      legs: [1, 2, 3, 4]
        .map(leg => String(relayV1Cell_(row, index, `Leg ${leg} Event`) || '').trim())
        .filter(Boolean),
      gradeRestriction: String(
        relayV1Cell_(row, index, 'Grade Restriction') || ''
      ).trim(),
      maxEntries: Math.max(
        0,
        Math.floor(Number(relayV1Cell_(row, index, 'Max Entries'))) || 0
      ),
    }))
    .filter(event => event.event && event.level && event.gender);
}

// ===== Participation exceptions (columns P:R, mirrors Relay Events) =====

function standardMeetV1EnsureExceptionControls_(sheet) {
  const firstColumn = STANDARD_MEET_V1_EXCEPTION_FIRST_COLUMN;
  const swimmerNames = relayV1RosterNamesForExceptions_(sheet.getParent());
  sheet
    .getRange(1, firstColumn, 1, 3)
    .setValues([['Standard Meet Participation Exceptions', '', '']])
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
      'Choose up to 20 swimmers per column. Unavailable swimmers are excluded from optimization. Listed cross-level swimmers compete only at their selected level during optimization. Run Apply Standard Meet Participation Exceptions after changing these lists to refresh the affected entries.'
    );
  [firstColumn, firstColumn + 1, firstColumn + 2].forEach(column =>
    sheet.setColumnWidth(column, 210)
  );
  const choiceRange = sheet.getRange(
    STANDARD_MEET_V1_EXCEPTION_FIRST_DATA_ROW,
    firstColumn,
    STANDARD_MEET_V1_EXCEPTION_MAX_ROWS,
    3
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

function standardMeetV1ReadExceptionPlan_(sheet) {
  const values = sheet
    .getRange(
      STANDARD_MEET_V1_EXCEPTION_FIRST_DATA_ROW,
      STANDARD_MEET_V1_EXCEPTION_FIRST_COLUMN,
      STANDARD_MEET_V1_EXCEPTION_MAX_ROWS,
      3
    )
    .getDisplayValues();
  return {
    unavailable: values.map(row => String(row[0] || '').trim()).filter(Boolean),
    varsityInJv: values.map(row => String(row[1] || '').trim()).filter(Boolean),
    jvInVarsity: values.map(row => String(row[2] || '').trim()).filter(Boolean),
  };
}

function standardMeetV1ReadExceptions_(sheet) {
  const plan = standardMeetV1ReadExceptionPlan_(sheet);
  const namesAt = key =>
    new Set((plan[key] || []).map(name => relayV1NameKey_(name)).filter(Boolean));
  return {
    unavailable: namesAt('unavailable'),
    varsityInJv: namesAt('varsityInJv'),
    jvInVarsity: namesAt('jvInVarsity'),
  };
}

function standardMeetV1WriteExceptions_(sheet, plan) {
  const values = Array.from(
    { length: STANDARD_MEET_V1_EXCEPTION_MAX_ROWS },
    (_, index) => [
      plan.unavailable[index] || '',
      plan.varsityInJv[index] || '',
      plan.jvInVarsity[index] || '',
    ]
  );
  sheet
    .getRange(
      STANDARD_MEET_V1_EXCEPTION_FIRST_DATA_ROW,
      STANDARD_MEET_V1_EXCEPTION_FIRST_COLUMN,
      STANDARD_MEET_V1_EXCEPTION_MAX_ROWS,
      3
    )
    .setValues(values);
}

// ===== Assignments sheet =====

function standardMeetV1SameAssignmentHeaders_(sheet) {
  if (sheet.getLastColumn() < STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    return false;
  const headers = sheet
    .getRange(1, 1, 1, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .getDisplayValues()[0];
  return STANDARD_MEET_V1_ASSIGNMENT_HEADERS.every(
    (header, column) => headers[column] === header
  );
}

// The assignments grid is followed by a blank spacer row and the NOT SWIMMING
// block (standardMeetV1WriteUnassignedBlock_), so getLastRow() overshoots the
// real data. Every read of the grid must go through this instead: it counts
// only the leading rows that carry an Entry ID.
function standardMeetV1DataRowCount_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let count = 0;
  while (count < ids.length && String(ids[count][0] || '').trim()) count++;
  return count;
}

// Display-formatted grid rows (times as rendered), with no trailing block.
function standardMeetV1ReadDisplayRows_(sheet) {
  const numRows = standardMeetV1DataRowCount_(sheet);
  if (!numRows) return [];
  return sheet
    .getRange(2, 1, numRows, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .getDisplayValues();
}

function standardMeetV1AssignmentHeaders_(sheet) {
  return sheet
    .getRange(1, 1, 1, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .getDisplayValues()[0];
}

// Rows of the grid plus the derived columns, with no trailing block. Returns
// [] when the sheet is empty or its headers no longer match.
function standardMeetV1ReadDataRows_(sheet) {
  if (!standardMeetV1SameAssignmentHeaders_(sheet)) return [];
  const numRows = standardMeetV1DataRowCount_(sheet);
  if (!numRows) return [];
  return sheet
    .getRange(2, 1, numRows, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .getValues();
}

function standardMeetV1PrepareAssignments_(spreadsheet) {
  let assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments) assignments = spreadsheet.insertSheet(STANDARD_MEET_V1.assignments);
  if (
    assignments.getLastRow() === 0 ||
    !standardMeetV1SameAssignmentHeaders_(assignments)
  ) {
    assignments.clear();
    assignments
      .getRange(1, 1, 1, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
      .setValues([STANDARD_MEET_V1_ASSIGNMENT_HEADERS]);
  }
  formatStandardMeetV1Assignments_(assignments);
  return assignments;
}

function standardMeetV1Id_(event, entryNum) {
  return [event.event, event.level, event.gender, entryNum].join(' | ');
}

function standardMeetV1LegIds_(row) {
  return STANDARD_MEET_V1_LEG_ID_COLS_0.map(column => String(row[column] || '').trim());
}

function standardMeetV1ReadLockedRows_(sheet) {
  const lockColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Lock');
  return standardMeetV1ReadDataRows_(sheet).filter(row =>
    relayV1Boolean_(row[lockColumn])
  );
}

function standardMeetV1UnlockAllRows_(assignments) {
  const rowCount = standardMeetV1DataRowCount_(assignments);
  if (!rowCount) return 0;
  const lockColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Lock') + 1;
  assignments.getRange(2, lockColumn, rowCount, 1).setValue(false);
  return rowCount;
}

function standardMeetV1LockUnaffectedRows_(spreadsheet, selectedSwimmers, plan) {
  const assignments = standardMeetV1PrepareAssignments_(spreadsheet);
  const numRows = standardMeetV1DataRowCount_(assignments);
  if (!numRows) return { locked: 0, unlocked: 0 };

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
  const rows = assignments
    .getRange(2, 1, numRows, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .getValues();
  const lockColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Lock');
  let locked = 0;
  let unlocked = 0;

  const lockValues = rows.map(row => {
    const containsSelectedId = STANDARD_MEET_V1_LEG_ID_COLS_0.some(column =>
      selectedIds.has(String(row[column] || '').trim())
    );
    const containsSelectedName = STANDARD_MEET_V1_LEG_NAME_COLS_0.some(column =>
      selectedNames.has(relayV1NameKey_(relayV1RawSwimmerName_(row[column])))
    );
    const rowLevel = relayV1Level_(row[4]);
    const rowGender = relayV1Gender_(row[5]);
    const isTargetMovementRow = selectedSwimmers.some(swimmer => {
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
    const isLocked =
      !containsSelectedId && !containsSelectedName && !isTargetMovementRow;
    if (isLocked) locked++;
    else unlocked++;
    row[lockColumn] = isLocked;
    return [isLocked];
  });

  assignments.getRange(2, lockColumn + 1, numRows, 1).setValues(lockValues);
  return { locked, unlocked };
}

// ===== Optimizer engine =====

function optimizeStandardMeetAssignments_(spreadsheet) {
  const configSheet = standardMeetV1PrepareConfig_(spreadsheet);
  const constraints = standardMeetV1ReadConstraints_(configSheet);
  const config = standardMeetV1ReadConfig_(configSheet);
  const exceptions = standardMeetV1ReadExceptions_(configSheet);
  const allSwimmers = readRelayV1Swimmers_(spreadsheet);
  const swimmers = allSwimmers.filter(
    swimmer => !relayV1IsUnavailable_(swimmer, exceptions)
  );
  const assignments = standardMeetV1PrepareAssignments_(spreadsheet);
  // Locked rows are reused exactly as the coach left them, including anyone
  // marked unavailable: standardMeetV1RefreshAssignmentsSheet_ colours those
  // legs neon pink and lists them, rather than deleting a deliberate entry.
  const lockedRows = standardMeetV1ReadLockedRows_(assignments);
  const lockedByEntryId = new Map(lockedRows.map(row => [row[0], row]));

  // Per-swimmer running {individual, relay} counts, seeded from locked rows
  // so newly-generated entries respect what's already frozen.
  const counts = new Map();
  const bump_ = (id, isIndividual) => {
    const entry = counts.get(id) || { individual: 0, relay: 0 };
    if (isIndividual) entry.individual++;
    else entry.relay++;
    counts.set(id, entry);
  };
  lockedRows.forEach(row => {
    const isIndividual = row[3] === 'Individual';
    standardMeetV1LegIds_(row).forEach(id => {
      if (id) bump_(id, isIndividual);
    });
  });

  const outputRows = [];
  let assignedEntries = 0;
  let warnings = 0;
  config
    .filter(event => event.active)
    .sort((a, b) => a.priority - b.priority)
    .forEach(event => {
      const usedForEvent = new Set();
      for (let entryNum = 1; entryNum <= event.maxEntries; entryNum++) {
        const entryId = standardMeetV1Id_(event, entryNum);
        const locked = lockedByEntryId.get(entryId);
        let row;
        if (locked) {
          row = locked;
        } else {
          const built =
            event.type === 'Individual'
              ? standardMeetV1BuildIndividualEntry_(
                  event,
                  entryNum,
                  swimmers,
                  counts,
                  usedForEvent,
                  exceptions,
                  constraints
                )
              : standardMeetV1BuildRelayTeam_(
                  event,
                  entryNum,
                  swimmers,
                  counts,
                  usedForEvent,
                  exceptions,
                  constraints
                );
          row = built.row;
          assignedEntries++;
          if (built.warning) warnings++;
        }
        outputRows.push(row);
        standardMeetV1LegIds_(row).forEach(id => {
          if (id) usedForEvent.add(id);
        });
      }
    });

  // The NOT SWIMMING block sits below the grid with its own merges and fills;
  // clearContents() would leave those behind. Drop it before the rewrite and
  // let the refresh below rebuild it against the new lineup.
  standardMeetV1ClearUnassignedBlock_(assignments);
  assignments.clearContents();
  assignments
    .getRange(1, 1, assignments.getMaxRows(), STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .clearDataValidations();
  assignments
    .getRange(1, 1, 1, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .setValues([STANDARD_MEET_V1_ASSIGNMENT_HEADERS]);
  if (outputRows.length) {
    assignments
      .getRange(2, 1, outputRows.length, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
      .setValues(outputRows);
  }
  formatStandardMeetV1Assignments_(assignments);
  // Derived columns, colors, dropdowns, the NOT SWIMMING block and the swimmer
  // summary all come from the same evaluation the coach's re-evaluate uses, so
  // an optimized sheet and a hand-edited one are reported identically.
  standardMeetV1RefreshAssignmentsSheet_(spreadsheet, assignments);
  return { assignedEntries, lockedEntries: lockedRows.length, warnings };
}

function standardMeetV1BuildIndividualEntry_(
  event,
  entryNum,
  swimmers,
  counts,
  usedForEvent,
  exceptions,
  constraints
) {
  const eligible = swimmers.filter(
    swimmer =>
      !usedForEvent.has(swimmer.id) &&
      relayV1IsAutomaticLevelEligible_(swimmer, event.level, constraints, exceptions) &&
      swimmer.gender === event.gender &&
      (!event.gradeRestriction || swimmer.grade === event.gradeRestriction)
  );
  const candidates = eligible
    .filter(swimmer => {
      const current = counts.get(swimmer.id) || { individual: 0, relay: 0 };
      return standardMeetV1CanAssign_(
        current.individual,
        current.relay,
        true,
        constraints
      );
    })
    .map(swimmer => ({
      swimmer,
      estimate: relayV1TimeEstimate_(swimmer, event.individualEvent),
    }))
    .sort((left, right) => {
      const levelDifference =
        relayV1LevelSelectionPriority_(left.swimmer, event.level, constraints, exceptions) -
        relayV1LevelSelectionPriority_(right.swimmer, event.level, constraints, exceptions);
      if (levelDifference) return levelDifference;
      const leftTime = left.estimate.seconds === null ? Infinity : left.estimate.seconds;
      const rightTime = right.estimate.seconds === null ? Infinity : right.estimate.seconds;
      if (leftTime !== rightTime) return leftTime - rightTime;
      if (left.estimate.estimated !== right.estimate.estimated)
        return left.estimate.estimated ? 1 : -1;
      const jvRankDifference = left.swimmer.jvRank - right.swimmer.jvRank;
      if (jvRankDifference) return jvRankDifference;
      const leftLoad = (counts.get(left.swimmer.id) || {}).individual || 0;
      const rightLoad = (counts.get(right.swimmer.id) || {}).individual || 0;
      return leftLoad - rightLoad || left.swimmer.name.localeCompare(right.swimmer.name);
    });

  const selected = candidates[0];
  const row = [
    standardMeetV1Id_(event, entryNum),
    event.eventNumber,
    event.event,
    'Individual',
    event.level,
    event.gender,
    entryNum,
    false,
  ];
  if (selected) {
    const current = counts.get(selected.swimmer.id) || { individual: 0, relay: 0 };
    current.individual++;
    counts.set(selected.swimmer.id, current);
    row.push(
      selected.swimmer.id,
      selected.swimmer.name,
      relayV1FormatTime_(selected.estimate.seconds, selected.estimate.estimated)
    );
  } else {
    row.push('', '', '');
  }
  for (let padded = 1; padded < 4; padded++) row.push('', '', '');

  const predictedSeconds = selected ? selected.estimate.seconds : null;
  const predictedEstimated = selected ? selected.estimate.estimated : false;
  const loadSummary = selected
    ? `${selected.swimmer.name}: ${(counts.get(selected.swimmer.id) || {}).individual || 0}`
    : '';
  const notes = !selected
    ? 'No eligible swimmer available for this slot; check Level, Gender, or event-count limits.'
    : selected.estimate.seconds === null
      ? 'No recorded time for this event.'
      : selected.estimate.estimated
        ? 'Estimated from a related event time.'
        : '';
  row.push(relayV1FormatTime_(predictedSeconds, predictedEstimated), loadSummary, notes);
  return { row, warning: !selected || !!notes };
}

function standardMeetV1BuildRelayTeam_(
  event,
  entryNum,
  swimmers,
  counts,
  usedForEvent,
  exceptions,
  constraints
) {
  const eligible = swimmers.filter(
    swimmer =>
      relayV1IsAutomaticLevelEligible_(swimmer, event.level, constraints, exceptions) &&
      swimmer.gender === event.gender &&
      (!event.gradeRestriction || swimmer.grade === event.gradeRestriction)
  );
  const usedIds = new Set(usedForEvent);
  const legs = event.legs.map(() => null);
  relayV1LegSelectionOrder_(event.legs.length).forEach(legIndex => {
    const legEvent = event.legs[legIndex];
    const candidates = eligible
      .filter(swimmer => {
        if (usedIds.has(swimmer.id)) return false;
        const current = counts.get(swimmer.id) || { individual: 0, relay: 0 };
        return standardMeetV1CanAssign_(
          current.individual,
          current.relay,
          false,
          constraints
        );
      })
      .map(swimmer => ({ swimmer, estimate: relayV1TimeEstimate_(swimmer, legEvent) }))
      .sort((left, right) => {
        const levelDifference =
          relayV1LevelSelectionPriority_(left.swimmer, event.level, constraints, exceptions) -
          relayV1LevelSelectionPriority_(right.swimmer, event.level, constraints, exceptions);
        if (levelDifference) return levelDifference;
        const leftTime = left.estimate.seconds === null ? Infinity : left.estimate.seconds;
        const rightTime = right.estimate.seconds === null ? Infinity : right.estimate.seconds;
        if (leftTime !== rightTime) return leftTime - rightTime;
        if (left.estimate.estimated !== right.estimate.estimated)
          return left.estimate.estimated ? 1 : -1;
        const jvRankDifference = left.swimmer.jvRank - right.swimmer.jvRank;
        if (jvRankDifference) return jvRankDifference;
        const leftLoad = (counts.get(left.swimmer.id) || {}).relay || 0;
        const rightLoad = (counts.get(right.swimmer.id) || {}).relay || 0;
        return leftLoad - rightLoad || left.swimmer.name.localeCompare(right.swimmer.name);
      });
    const selected = candidates[0];
    if (!selected) return;
    usedIds.add(selected.swimmer.id);
    const current = counts.get(selected.swimmer.id) || { individual: 0, relay: 0 };
    current.relay++;
    counts.set(selected.swimmer.id, current);
    legs[legIndex] = selected;
  });

  const missingLegs = legs.filter(leg => !leg).length;
  const estimatedLegs = legs.filter(leg => leg && leg.estimate.estimated).length;
  const unknownTimeLegs = legs.filter(leg => leg && leg.estimate.seconds === null).length;
  const predictedSeconds =
    missingLegs || unknownTimeLegs
      ? null
      : legs.reduce((sum, leg) => sum + leg.estimate.seconds, 0);

  const row = [
    standardMeetV1Id_(event, entryNum),
    event.eventNumber,
    event.event,
    'Relay',
    event.level,
    event.gender,
    entryNum,
    false,
  ];
  legs.forEach((leg, legIndex) => {
    row.push(
      leg ? leg.swimmer.id : '',
      leg ? relayV1LegDisplayName_(event, legIndex, leg.swimmer.name) : '',
      leg ? relayV1FormatTime_(leg.estimate.seconds, leg.estimate.estimated) : ''
    );
  });

  const loadSummary = legs
    .filter(Boolean)
    .map(leg => `${leg.swimmer.name}: ${(counts.get(leg.swimmer.id) || {}).relay || 0}`)
    .join(' | ');
  const strokeGuide = relayV1MedleyStrokeGuide_(event);
  const assignmentNote = missingLegs
    ? `Need ${missingLegs} more eligible swimmer(s); check Level, Gender, or event-count limits.`
    : unknownTimeLegs
      ? `${unknownTimeLegs} leg(s) have no recorded time.`
      : estimatedLegs
        ? `${estimatedLegs} leg(s) estimated from a related event time.`
        : '';
  const notes = strokeGuide ? `${strokeGuide} ${assignmentNote}`.trim() : assignmentNote;
  row.push(relayV1FormatTime_(predictedSeconds, estimatedLegs > 0), loadSummary, notes);
  return { row, warning: !!(missingLegs || unknownTimeLegs || estimatedLegs) };
}

function standardMeetV1Summary_(result) {
  return `${result.assignedEntries} entry(ies) optimized. ${result.lockedEntries} locked entry(ies) preserved. ${result.warnings} entry(ies) need coach review.`;
}

// ===== Formatting =====

function formatStandardMeetV1Config_(sheet) {
  standardMeetV1EnsureConstraintsLayout_(sheet);
  const headerRow = standardMeetV1ConfigHeaderRow_(sheet);
  if (!headerRow) return;
  const firstDataRow = headerRow + 1;
  const numDataRows = Math.max(sheet.getLastRow() - headerRow, 1);
  sheet
    .getRange(1, 1, 1, 2)
    .setBackground('#0b5394')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet
    .getRange(2, 1, STANDARD_MEET_V1_CONSTRAINTS_LABELS.length, 1)
    .setBackground('#cfe2f3')
    .setFontWeight('bold');
  sheet
    .getRange(2, 2, STANDARD_MEET_V1_CONSTRAINTS_LABELS.length, 1)
    .setBackground('#ffffff');
  sheet
    .getRange(headerRow, 1, 1, STANDARD_MEET_V1_CONFIG_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(headerRow);
  const index = relayV1HeaderIndex_(STANDARD_MEET_V1_CONFIG_HEADERS);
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
    .getRange(firstDataRow, index.Type + 1, numDataRows, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['Individual', 'Relay'])
        .setAllowInvalid(false)
        .build()
    );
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
  for (let column = 1; column <= STANDARD_MEET_V1_CONFIG_HEADERS.length; column++)
    sheet.setColumnWidth(column, 110);
  sheet.setColumnWidth(index.Event + 1, 170);
  sheet.setColumnWidth(index.Priority + 1, 200);
  sheet.setColumnWidth(index['Event #'] + 1, 70);
  sheet.setColumnWidth(index.Active + 1, 70);
  applySquadRowColorsToSheet_(sheet);
}

function formatStandardMeetV1Assignments_(sheet) {
  sheet
    .getRange(1, 1, 1, STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  // insertCheckboxes() blanks the values it touches, and this runs on every
  // optimize before the locked rows are read — preserve the coach's locks.
  const lockColumn = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Lock') + 1;
  const lockRange = sheet.getRange(
    2,
    lockColumn,
    Math.max(standardMeetV1DataRowCount_(sheet), 1),
    1
  );
  const lockValues = lockRange
    .getValues()
    .map(row => [relayV1Boolean_(row[0])]);
  lockRange.insertCheckboxes();
  lockRange.setValues(lockValues);
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(3, 170);
  STANDARD_MEET_V1_LEG_NAME_COLS_0.forEach(column => sheet.setColumnWidth(column + 1, 160));
  sheet.setColumnWidth(
    STANDARD_MEET_V1_ASSIGNMENT_HEADERS.indexOf('Notes') + 1,
    260
  );
  STANDARD_MEET_V1_LEG_ID_COLS_0.forEach(column => sheet.hideColumns(column + 1));
  applySquadRowColorsToSheet_(sheet);
}

// ===== Evaluation: loads, violations, colors =====
//
// One pass over whatever is currently on the assignments grid, shared by the
// re-evaluate action, the swimmer summary and the print sheet so all three
// always agree. Read-only with respect to who is assigned — it reports, it
// never reassigns.

const STANDARD_MEET_V1_COLORS = {
  empty: '#ffffff',
  // Entered while marked unavailable. Outranks every other state: this is the
  // one the coach has to act on before the meet starts.
  unavailable: '#ff1493',
  jvViolation: '#b4a7d6',
  violation: '#f4cccc',
  atCap: '#f6b26b',
  nearCap: '#ffe599',
  two: '#b6d7a8',
  one: '#d9ead3',
};

// A swimmer may swim Option A or Option B, so the ceiling on total events is
// whichever option allows more.
function standardMeetV1MaxTotalEvents_(constraints) {
  return Math.max(
    constraints.optionAIndividual + constraints.optionARelay,
    constraints.optionBIndividual + constraints.optionBRelay
  );
}

function standardMeetV1LoadColor_(load, constraints) {
  const total = load.individual + load.relay;
  if (!total) return STANDARD_MEET_V1_COLORS.empty;
  if (load.unavailable) return STANDARD_MEET_V1_COLORS.unavailable;
  if (!standardMeetV1WithinLimits_(load.individual, load.relay, constraints)) {
    // JV has no hard governing-body cap — the limits are the coach's own
    // guideline there, so an over-entered JV swimmer reads purple rather than
    // the red reserved for a genuine Varsity rules violation.
    return load.level === 'JV'
      ? STANDARD_MEET_V1_COLORS.jvViolation
      : STANDARD_MEET_V1_COLORS.violation;
  }
  const cap = standardMeetV1MaxTotalEvents_(constraints);
  if (total >= cap) return STANDARD_MEET_V1_COLORS.atCap;
  if (total === cap - 1) return STANDARD_MEET_V1_COLORS.nearCap;
  if (total === 2) return STANDARD_MEET_V1_COLORS.two;
  return STANDARD_MEET_V1_COLORS.one;
}

// Identifies a leg's occupant. Roster swimmers key on their stable Swimmer ID;
// a coach's write-in has no ID, so it keys on the normalized name instead —
// that is what makes write-ins count toward a load rather than vanishing.
function standardMeetV1ParticipantKey_(id, displayName) {
  const trimmedId = String(id || '').trim();
  if (trimmedId) return trimmedId;
  const raw = relayV1RawSwimmerName_(displayName).trim();
  return raw ? `name:${relayV1NameKey_(raw)}` : '';
}

function standardMeetV1DescribeLoad_(load, constraints) {
  return `${load.individual} individual + ${load.relay} relay, max is ${constraints.optionAIndividual}I+${constraints.optionARelay}R or ${constraints.optionBIndividual}I+${constraints.optionBRelay}R`;
}

function standardMeetV1DefaultConstraints_() {
  return {
    optionAIndividual: 3,
    optionARelay: 1,
    optionBIndividual: 2,
    optionBRelay: 2,
    allowVarsityInJv: true,
    allowJvInVarsity: true,
    crossLevelFillAfterSameLevel: true,
  };
}

// Everything the outputs need about the current state of the grid. `rows` is
// the raw grid; nothing in here writes to the sheet.
function standardMeetV1Evaluate_(spreadsheet, rows) {
  const configSheet = spreadsheet.getSheetByName(STANDARD_MEET_V1.events);
  const constraints = configSheet
    ? standardMeetV1ReadConstraints_(configSheet)
    : standardMeetV1DefaultConstraints_();
  const exceptions = configSheet
    ? standardMeetV1ReadExceptions_(configSheet)
    : null;
  const config = configSheet ? standardMeetV1ReadConfig_(configSheet) : [];
  const legCountByKey = new Map(
    config.map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event.type === 'Relay' ? Math.max(event.legs.length, 1) : 1,
    ])
  );
  const swimmers = readRelayV1Swimmers_(spreadsheet);
  const byId = new Map(swimmers.map(swimmer => [swimmer.id, swimmer]));
  const byNameKey = new Map(
    swimmers.map(swimmer => [relayV1NameKey_(swimmer.name), swimmer])
  );

  // Pass 1 — tally every occupied leg.
  const loads = new Map();
  const cells = rows.map(() =>
    STANDARD_MEET_V1_LEG_NAME_COLS_0.map(() => null)
  );
  rows.forEach((row, rowIndex) => {
    const isIndividual = String(row[3] || '').trim() !== 'Relay';
    const eventLabel = `${row[2]} (${row[4]}/${row[5]})`;
    STANDARD_MEET_V1_LEG_NAME_COLS_0.forEach((nameColumn, legIndex) => {
      const display = String(row[nameColumn] || '').trim();
      if (!display) return;
      const raw = relayV1RawSwimmerName_(display).trim();
      const id = String(
        row[STANDARD_MEET_V1_LEG_ID_COLS_0[legIndex]] || ''
      ).trim();
      const swimmer =
        byId.get(id) || byNameKey.get(relayV1NameKey_(raw)) || null;
      const key = standardMeetV1ParticipantKey_(
        swimmer ? swimmer.id : id,
        display
      );
      if (!key) return;
      if (!loads.has(key)) {
        loads.set(key, {
          key,
          swimmer,
          name: swimmer ? swimmer.name : raw,
          level: swimmer ? swimmer.level : '',
          gender: swimmer ? swimmer.gender : '',
          individual: 0,
          relay: 0,
          writeIn: !swimmer,
          unavailable: swimmer
            ? relayV1IsUnavailable_(swimmer, exceptions)
            : false,
          events: [],
        });
      }
      const load = loads.get(key);
      if (isIndividual) load.individual++;
      else load.relay++;
      load.events.push(
        isIndividual ? eventLabel : `${eventLabel} - Leg ${legIndex + 1}`
      );
      cells[rowIndex][legIndex] = { key, swimmer, name: raw, display };
    });
  });

  // Pass 2 — per-row violations and per-leg colors, now that every load is known.
  const rowReports = rows.map((row, rowIndex) => {
    const eventKey = `${String(row[2] || '').trim()}|${relayV1Level_(row[4])}|${relayV1Gender_(row[5])}`;
    const isIndividual = String(row[3] || '').trim() !== 'Relay';
    const legCount = legCountByKey.has(eventKey)
      ? legCountByKey.get(eventKey)
      : isIndividual
        ? 1
        : STANDARD_MEET_V1_LEG_NAME_COLS_0.length;
    const rowCells = cells[rowIndex];
    const keyCounts = new Map();
    rowCells.forEach(cell => {
      if (!cell) return;
      keyCounts.set(cell.key, (keyCounts.get(cell.key) || 0) + 1);
    });

    const colors = rowCells.map(cell => {
      if (!cell) return STANDARD_MEET_V1_COLORS.empty;
      const load = loads.get(cell.key);
      if ((keyCounts.get(cell.key) || 0) > 1) {
        return load.level === 'JV'
          ? STANDARD_MEET_V1_COLORS.jvViolation
          : STANDARD_MEET_V1_COLORS.violation;
      }
      return standardMeetV1LoadColor_(load, constraints);
    });

    const violations = [];
    const seen = new Set();
    rowCells.forEach(cell => {
      if (!cell || seen.has(cell.key)) return;
      seen.add(cell.key);
      const load = loads.get(cell.key);
      if ((keyCounts.get(cell.key) || 0) > 1)
        violations.push(`${load.name}: entered twice in this event.`);
      if (load.unavailable)
        violations.push(`${load.name}: marked unavailable for this meet.`);
      if (load.writeIn)
        violations.push(
          `${load.name}: write-in — not on the roster, no seed time.`
        );
      if (!standardMeetV1WithinLimits_(load.individual, load.relay, constraints))
        violations.push(
          `${load.name}: ${standardMeetV1DescribeLoad_(load, constraints)}.`
        );
    });

    const missing = rowCells.slice(0, legCount).filter(cell => !cell).length;
    if (missing)
      violations.push(
        missing === legCount ? 'Unassigned.' : `${missing} leg(s) still open.`
      );

    return { colors, violations, legCount };
  });

  // Anyone active and available who did not land in a single event.
  const assignedKeys = new Set(loads.keys());
  const unassigned = swimmers
    .filter(
      swimmer =>
        !assignedKeys.has(swimmer.id) &&
        !relayV1IsUnavailable_(swimmer, exceptions)
    )
    .sort((left, right) => left.name.localeCompare(right.name));

  return {
    constraints,
    exceptions,
    config,
    loads,
    rowReports,
    unassigned,
    swimmers,
  };
}

// ===== Unassigned-swimmers block =====

const STANDARD_MEET_V1_UNASSIGNED_BANNER = 'NOT SWIMMING — no events assigned';

// Clears the spacer row and everything under it. Call before rewriting the
// grid so a shorter lineup cannot leave a stale block stranded below it.
function standardMeetV1ClearUnassignedBlock_(sheet) {
  const firstBlockRow = standardMeetV1DataRowCount_(sheet) + 2;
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

function standardMeetV1WriteUnassignedBlock_(sheet, unassigned) {
  standardMeetV1ClearUnassignedBlock_(sheet);
  const width = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length;
  const startRow = standardMeetV1DataRowCount_(sheet) + 3;
  const needed = startRow + unassigned.length + 1 - sheet.getMaxRows();
  if (needed > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needed);

  const banner = sheet.getRange(startRow, 1, 1, width);
  banner.merge();
  banner
    .setValue(
      unassigned.length
        ? `${STANDARD_MEET_V1_UNASSIGNED_BANNER} (${unassigned.length})`
        : STANDARD_MEET_V1_UNASSIGNED_BANNER
    )
    .setBackground(
      unassigned.length
        ? STANDARD_MEET_V1_COLORS.unavailable
        : STANDARD_MEET_V1_COLORS.one
    )
    .setFontColor(unassigned.length ? '#ffffff' : '#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');

  const lines = unassigned.length
    ? unassigned.map(
        swimmer => `${swimmer.name} — ${swimmer.level} ${swimmer.gender} — 0 events`
      )
    : ['All active swimmers are entered in at least one event.'];
  lines.forEach((line, index) => {
    const range = sheet.getRange(startRow + 1 + index, 1, 1, width);
    range.merge();
    range
      .setValue(line)
      .setFontWeight(unassigned.length ? 'bold' : 'normal')
      .setBackground('#ffffff');
  });
}

// ===== Leg dropdowns =====

// Level eligibility without the availability gate. relayV1IsAutomaticLevelEligible_
// refuses anyone marked unavailable, which is right for the optimizer but wrong
// here: the coach must still be able to pick someone who is out, and see it
// flagged neon pink, rather than find them missing from the list.
function standardMeetV1IsLevelEligible_(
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

function standardMeetV1EligibleDropdownNames_(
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
            standardMeetV1IsLevelEligible_(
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

function applyStandardMeetV1LegDropdowns_(
  sheet,
  swimmers,
  config,
  constraints,
  exceptions
) {
  const rows = standardMeetV1ReadDataRows_(sheet);
  if (!rows.length) return;
  const eventByKey = new Map(
    (config || []).map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event,
    ])
  );
  const namesByGroup = new Map();

  rows.forEach((row, index) => {
    const eventName = String(row[2] || '').trim();
    const level = relayV1Level_(row[4]);
    const gender = relayV1Gender_(row[5]);
    const eventConfig = eventByKey.get(`${eventName}|${level}|${gender}`);
    const gradeRestriction = eventConfig ? eventConfig.gradeRestriction : '';
    const sheetRow = index + 2;
    STANDARD_MEET_V1_LEG_NAME_COLS_0.forEach((column0, legIndex) => {
      const key = `${eventName}|${level}|${gender}|${gradeRestriction}|${legIndex}`;
      if (!namesByGroup.has(key)) {
        namesByGroup.set(
          key,
          standardMeetV1EligibleDropdownNames_(
            swimmers,
            level,
            gender,
            gradeRestriction,
            eventConfig || { event: eventName, legs: [] },
            legIndex,
            constraints,
            exceptions
          )
        );
      }
      const names = namesByGroup.get(key);
      const currentValue = String(row[column0] || '').trim();
      // Always keep whatever is already in the cell as a choice, so an existing
      // pick never renders as invalid. New write-ins are accepted because the
      // rule allows invalid input — the coach gets a small corner marker, not a
      // rejection dialog, and the evaluation flags it properly downstream.
      const choices =
        currentValue && !names.includes(currentValue)
          ? [...names, currentValue].sort((left, right) =>
              left.localeCompare(right)
            )
          : names;
      const cell = sheet.getRange(sheetRow, column0 + 1);
      if (!choices.length) {
        cell.clearDataValidations();
        return;
      }
      cell.setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInList(choices)
          .setAllowInvalid(true)
          .build()
      );
    });
  });
}

// ===== Re-evaluate (never changes an assignment) =====

// Recomputes every derived column, recolors the leg cells, rebuilds the
// dropdowns and rewrites the NOT SWIMMING block for whatever is currently on
// the sheet.
//
// It writes ONLY Leg N ID, Leg N Time, Predicted Time, Loads, Notes, cell
// formats, data validations and the block below the grid. It never writes a
// Leg N name cell, never touches Lock, and never adds or removes a grid row —
// locked or unlocked. Only the optimizer changes assignments. That is why the
// derived columns are written as individual column ranges rather than pushing
// the whole row back with setValues.
function standardMeetV1RefreshAssignmentsSheet_(spreadsheet, sheet) {
  const rows = standardMeetV1ReadDataRows_(sheet);
  if (!rows.length) return { ok: false, swimmerCount: 0, unassigned: [] };
  const numRows = rows.length;
  const report = standardMeetV1Evaluate_(spreadsheet, rows);
  const byNameKey = new Map(
    report.swimmers.map(swimmer => [relayV1NameKey_(swimmer.name), swimmer])
  );
  const eventByKey = new Map(
    report.config.map(event => [
      `${event.event}|${event.level}|${event.gender}`,
      event,
    ])
  );

  const legIds = STANDARD_MEET_V1_LEG_ID_COLS_0.map(() => []);
  const legTimes = STANDARD_MEET_V1_LEG_TIME_COLS_0.map(() => []);
  const predicted = [];
  const loadsText = [];
  const notesText = [];
  const backgrounds = [];
  const fontColors = [];

  rows.forEach((row, rowIndex) => {
    const eventName = String(row[2] || '').trim();
    const level = relayV1Level_(row[4]);
    const gender = relayV1Gender_(row[5]);
    const isIndividual = String(row[3] || '').trim() !== 'Relay';
    const eventConfig = eventByKey.get(`${eventName}|${level}|${gender}`);
    const rowReport = report.rowReports[rowIndex];

    const seconds = [];
    let anyUnknown = false;
    let estimatedLegs = 0;
    let unknownTimeLegs = 0;
    const loadParts = [];

    STANDARD_MEET_V1_LEG_NAME_COLS_0.forEach((nameColumn, legIndex) => {
      const display = String(row[nameColumn] || '').trim();
      if (!display) {
        legIds[legIndex].push(['']);
        legTimes[legIndex].push(['']);
        return;
      }
      const raw = relayV1RawSwimmerName_(display).trim();
      const existingId = String(
        row[STANDARD_MEET_V1_LEG_ID_COLS_0[legIndex]] || ''
      ).trim();
      const matched = byNameKey.get(relayV1NameKey_(raw));
      // Backfill the hidden ID from the visible name the coach typed, so the
      // name is the source of truth. A name with no roster match keeps a blank
      // ID and is reported as a write-in.
      const swimmer =
        matched ||
        report.swimmers.find(candidate => candidate.id === existingId) ||
        null;
      legIds[legIndex].push([swimmer ? swimmer.id : '']);

      const legEvent = isIndividual
        ? eventConfig
          ? eventConfig.individualEvent
          : eventName
        : eventConfig
          ? eventConfig.legs[legIndex]
          : '';
      const estimate =
        swimmer && legEvent
          ? relayV1TimeEstimate_(swimmer, legEvent)
          : { seconds: null, estimated: false };
      legTimes[legIndex].push([
        relayV1FormatTime_(estimate.seconds, estimate.estimated),
      ]);
      if (estimate.estimated) estimatedLegs++;
      if (estimate.seconds === null) {
        anyUnknown = true;
        unknownTimeLegs++;
      } else seconds.push(estimate.seconds);

      const load = report.loads.get(
        standardMeetV1ParticipantKey_(swimmer ? swimmer.id : existingId, display)
      );
      if (load)
        loadParts.push(`${load.name}: ${load.individual}I+${load.relay}R`);
    });

    const activeLegs = rowReport.legCount;
    const filledLegs = STANDARD_MEET_V1_LEG_NAME_COLS_0.slice(
      0,
      activeLegs
    ).filter(column => String(row[column] || '').trim()).length;
    const complete = filledLegs === activeLegs && !anyUnknown;
    predicted.push([
      relayV1FormatTime_(
        complete ? seconds.reduce((sum, value) => sum + value, 0) : null,
        estimatedLegs > 0
      ),
    ]);
    loadsText.push([loadParts.join(' | ')]);

    const strokeGuide = eventConfig ? relayV1MedleyStrokeGuide_(eventConfig) : '';
    const timeNote = unknownTimeLegs
      ? `${unknownTimeLegs} entry(ies) have no recorded time.`
      : estimatedLegs
        ? `${estimatedLegs} time(s) estimated from a related event.`
        : '';
    notesText.push([
      [strokeGuide, rowReport.violations.join(' '), timeNote]
        .filter(Boolean)
        .join(' '),
    ]);
    backgrounds.push(rowReport.colors);
    fontColors.push(
      rowReport.colors.map(color =>
        color === STANDARD_MEET_V1_COLORS.unavailable ? '#ffffff' : '#000000'
      )
    );
  });

  STANDARD_MEET_V1_LEG_ID_COLS_0.forEach((column0, legIndex) => {
    sheet.getRange(2, column0 + 1, numRows, 1).setValues(legIds[legIndex]);
    sheet
      .getRange(2, STANDARD_MEET_V1_LEG_TIME_COLS_0[legIndex] + 1, numRows, 1)
      .setValues(legTimes[legIndex]);
  });
  const headerIndex = relayV1HeaderIndex_(STANDARD_MEET_V1_ASSIGNMENT_HEADERS);
  sheet
    .getRange(2, headerIndex['Predicted Time'] + 1, numRows, 1)
    .setValues(predicted);
  sheet.getRange(2, headerIndex.Loads + 1, numRows, 1).setValues(loadsText);
  sheet.getRange(2, headerIndex.Notes + 1, numRows, 1).setValues(notesText);
  STANDARD_MEET_V1_LEG_NAME_COLS_0.forEach((column0, legIndex) => {
    sheet
      .getRange(2, column0 + 1, numRows, 1)
      .setBackgrounds(backgrounds.map(colors => [colors[legIndex]]))
      .setFontColors(fontColors.map(colors => [colors[legIndex]]));
  });

  applyStandardMeetV1LegDropdowns_(
    sheet,
    report.swimmers,
    report.config,
    report.constraints,
    report.exceptions
  );
  standardMeetV1WriteUnassignedBlock_(sheet, report.unassigned);
  const summary = standardMeetV1RefreshSwimmerSummary_(spreadsheet);
  return {
    ok: true,
    swimmerCount: summary.swimmerCount,
    unassigned: report.unassigned,
    violationCount: report.rowReports.filter(row => row.violations.length)
      .length,
  };
}

// Fires when a coach edits a Leg N cell on Standard Meet Assignments. Unlike
// the relay handler this never rejects a name: an unrecognized entry is kept
// as a write-in and reported, because the rules are guidelines.
function handleStandardMeetAssignmentEdit_(event) {
  const range = event.range;
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  if (range.getRow() < 2) return;
  const column0 = range.getColumn() - 1;
  if (STANDARD_MEET_V1_LEG_NAME_COLS_0.indexOf(column0) === -1) return;
  const sheet = range.getSheet();
  if (!standardMeetV1SameAssignmentHeaders_(sheet)) return;
  if (range.getRow() > standardMeetV1DataRowCount_(sheet) + 1) return;
  standardMeetV1RefreshAssignmentsSheet_(sheet.getParent(), sheet);
}

// ===== Swimmer summary =====

// Per-swimmer view of the current grid. Built from standardMeetV1Evaluate_, so
// it counts write-ins (which have no Swimmer ID) and lists everyone who is not
// entered at all — the two cases the old ID-only walk silently dropped.
function standardMeetV1RefreshSwimmerSummary_(spreadsheet) {
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments) return { swimmerCount: 0 };
  const rows = standardMeetV1ReadDataRows_(assignments);
  const report = standardMeetV1Evaluate_(spreadsheet, rows);
  const constraints = report.constraints;

  let sheet = spreadsheet.getSheetByName(STANDARD_MEET_V1_SUMMARY_SHEET);
  if (!sheet) sheet = spreadsheet.insertSheet(STANDARD_MEET_V1_SUMMARY_SHEET);
  sheet.clear();

  const headers = [
    'Swimmer',
    'Level',
    'Gender',
    '# Individual',
    '# Relay',
    'Constraint OK?',
    'Violations',
    'Events',
  ];

  const entered = Array.from(report.loads.values()).sort((left, right) =>
    left.name.localeCompare(right.name)
  );
  const outputRows = entered.map(load => {
    const withinLimits = standardMeetV1WithinLimits_(
      load.individual,
      load.relay,
      constraints
    );
    const violations = [];
    if (load.unavailable) violations.push('marked unavailable for this meet');
    if (load.writeIn) violations.push('write-in — not on the roster');
    if (!withinLimits)
      violations.push(standardMeetV1DescribeLoad_(load, constraints));
    return [
      load.name,
      load.level,
      load.gender,
      load.individual,
      load.relay,
      withinLimits && !load.unavailable && !load.writeIn ? 'OK' : 'Review',
      violations.join('; '),
      load.events.join(' | '),
    ];
  });
  report.unassigned.forEach(swimmer => {
    outputRows.push([
      swimmer.name,
      swimmer.level,
      swimmer.gender,
      0,
      0,
      'Review',
      'not entered in any event',
      '',
    ]);
  });

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (outputRows.length) {
    sheet.getRange(2, 1, outputRows.length, headers.length).setValues(outputRows);
    // Same ramp the leg cells use, so a swimmer reads the same on both sheets.
    const loadColors = entered
      .map(load => [standardMeetV1LoadColor_(load, constraints)])
      .concat(report.unassigned.map(() => [STANDARD_MEET_V1_COLORS.empty]));
    sheet.getRange(2, 4, outputRows.length, 1).setBackgrounds(loadColors);
    sheet.getRange(2, 5, outputRows.length, 1).setBackgrounds(loadColors);
  }
  sheet
    .getRange(1, 1, 1, headers.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(7, 320);
  sheet.setColumnWidth(8, 500);
  applySquadRowColorsToSheet_(sheet);
  standardMeetV1AddConstraintFormatting_(sheet, outputRows.length);
  return { swimmerCount: outputRows.length, unassigned: report.unassigned };
}

const STANDARD_MEET_V1_RULE_TAG = 'MVHS_STANDARD_MEET_CONSTRAINT';

function standardMeetV1IsManagedRule_(rule) {
  const condition = rule.getBooleanCondition();
  if (!condition) return false;
  return condition
    .getCriteriaValues()
    .some(value => String(value || '').includes(STANDARD_MEET_V1_RULE_TAG));
}

// setConditionalFormatRules() replaces the whole rule set, so filter out only
// this function's own rules and keep everything else — otherwise this wipes the
// squad colors applied moments earlier. Rules are tagged via a no-op N("...")
// term the same way SquadColorCoding.gs tags its own.
function standardMeetV1AddConstraintFormatting_(sheet, rowCount) {
  const range = sheet.getRange(2, 6, Math.max(rowCount, 1), 1);
  const tagged = (label, color) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        `=AND(N("${STANDARD_MEET_V1_RULE_TAG}")=0,EXACT($F2,"${label}"))`
      )
      .setBackground(color)
      .setRanges([range])
      .build();
  const kept = sheet
    .getConditionalFormatRules()
    .filter(rule => !standardMeetV1IsManagedRule_(rule));
  sheet.setConditionalFormatRules(
    kept.concat([tagged('OK', '#d9ead3'), tagged('Review', '#f4cccc')])
  );
}

// ===== Print sheet =====

// Appends a titled block of one-line rows under a print sheet table. Used for
// the violations list and the NOT SWIMMING list, so the sheet the coach carries
// on deck shows both who is over-entered and who was left out.
function standardMeetV1AppendPrintBlock_(
  sheet,
  startRow,
  width,
  title,
  lines,
  emptyLine,
  color
) {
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

function createStandardMeetPrintSheet(silent) {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments || !standardMeetV1DataRowCount_(assignments)) {
    if (!silent)
      SpreadsheetApp.getUi().alert(
        'Run "Optimize Standard Meet Assignments" first — there are no assignments to print.'
      );
    return;
  }

  const index = relayV1HeaderIndex_(
    standardMeetV1AssignmentHeaders_(assignments)
  );
  const requiredHeaders = [
    'Event #',
    'Event',
    'Type',
    'Level',
    'Gender',
    'Entry #',
    'Leg 1',
  ];
  const missingHeaders = requiredHeaders.filter(
    header => index[header] === undefined
  );
  if (missingHeaders.length) {
    if (!silent)
      SpreadsheetApp.getUi().alert(
        `Standard Meet Assignments is missing: ${missingHeaders.join(', ')}.`
      );
    return;
  }

  // Display values carry whatever the coach actually typed, write-ins included.
  // The evaluation runs over the underlying values so the violation text beside
  // each row is the same text the summary and the assignments sheet show.
  const report = standardMeetV1Evaluate_(
    spreadsheet,
    standardMeetV1ReadDataRows_(assignments)
  );
  const outputRows = [];
  standardMeetV1ReadDisplayRows_(assignments).forEach((row, rowIndex) => {
    if (!String(row[index.Event] || '').trim()) return;
    const level = relayV1Level_(row[index.Level]) || row[index.Level];
    const gender = relayV1Gender_(row[index.Gender]) || row[index.Gender];
    const isRelay = row[index.Type] === 'Relay';
    const swimmers = STANDARD_MEET_V1_LEG_NAME_COLS_0.map((column, legIndex) => {
      const name = String(row[column] || '').trim();
      if (!name) return '';
      return isRelay ? `Leg ${legIndex + 1}: ${name}` : name;
    })
      .filter(Boolean)
      .join(' | ');
    const rowReport = report.rowReports[rowIndex];
    outputRows.push([
      row[index['Event #']],
      row[index.Event],
      row[index['Entry #']],
      [level, gender].filter(Boolean).join(' '),
      swimmers || 'Unassigned',
      rowReport ? rowReport.violations.join(' ') : '',
    ]);
  });

  let printSheet = spreadsheet.getSheetByName(STANDARD_MEET_V1_PRINT_SHEET);
  if (!printSheet) printSheet = spreadsheet.insertSheet(STANDARD_MEET_V1_PRINT_SHEET);
  // The violation and NOT SWIMMING blocks are merged bands whose rows move as
  // the lineup changes, and clear() does not unmerge.
  printSheet.getDataRange().breakApart();
  printSheet.clear();
  printSheet.clearFormats();
  printSheet.clearConditionalFormatRules();

  const schoolName = entryCardsSchoolName_(spreadsheet);
  const title = `${schoolName} Standard Meet Assignments`;
  const generatedAt = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'MMMM d, yyyy'
  );
  const headers = [
    'Event #',
    'Event',
    'Entry #',
    'Division',
    'Swimmers',
    'Notes / Violations',
  ];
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
  printSheet.setColumnWidth(1, 60);
  printSheet.setColumnWidth(2, 150);
  printSheet.setColumnWidth(3, 60);
  printSheet.setColumnWidth(4, 95);
  printSheet.setColumnWidth(5, 420);
  printSheet.setColumnWidth(6, 300);
  if (outputRows.length) printSheet.setRowHeights(4, outputRows.length, 30);
  printSheet
    .getRange(3, 1, Math.max(outputRows.length + 1, 1), headers.length)
    .setBorder(true, true, true, true, true, true, '#b7b7b7', SpreadsheetApp.BorderStyle.SOLID);

  // One line per swimmer in violation, not one per occurrence — the coach wants
  // a list of people to deal with, not a list of cells.
  const violationLines = [];
  Array.from(report.loads.values())
    .sort((left, right) => left.name.localeCompare(right.name))
    .forEach(load => {
      const reasons = [];
      if (load.unavailable) reasons.push('marked unavailable for this meet');
      if (load.writeIn) reasons.push('write-in — not on the roster, no seed time');
      if (
        !standardMeetV1WithinLimits_(
          load.individual,
          load.relay,
          report.constraints
        )
      )
        reasons.push(standardMeetV1DescribeLoad_(load, report.constraints));
      if (!reasons.length) return;
      const who = [load.level, load.gender].filter(Boolean).join(' ');
      violationLines.push(
        `${load.name}${who ? ` (${who})` : ''} — ${reasons.join('; ')}`
      );
    });

  let nextRow = outputRows.length + 5;
  nextRow = standardMeetV1AppendPrintBlock_(
    printSheet,
    nextRow,
    headers.length,
    'VIOLATIONS',
    violationLines,
    'No violations.',
    STANDARD_MEET_V1_COLORS.violation
  );
  standardMeetV1AppendPrintBlock_(
    printSheet,
    nextRow + 1,
    headers.length,
    STANDARD_MEET_V1_UNASSIGNED_BANNER,
    report.unassigned.map(
      swimmer => `${swimmer.name} — ${swimmer.level} ${swimmer.gender} — 0 events`
    ),
    'All active swimmers are entered in at least one event.',
    STANDARD_MEET_V1_COLORS.unavailable
  );

  applyRelayPrintPageSettings_(printSheet, 'landscape');
  spreadsheet.setActiveSheet(printSheet);
  if (!silent)
    SpreadsheetApp.getUi().alert(
      [
        `Standard Meet Print Sheet is ready with ${outputRows.length} entry(ies).`,
        `${violationLines.length} swimmer(s) in violation; ${report.unassigned.length} not swimming.`,
      ].join('\n')
    );
}

// ===== Entry cards =====

// Maps a canonical event name (e.g. "200 IM", "50 Fly") to the printed
// individual-card grid's {group, option}. Varsity and JV events have
// different names for events 3 and 5, so the grid in
// ENTRY_CARDS_INDIVIDUAL_GRID carries both distances.
function standardMeetV1IndividualGridSpot_(eventName) {
  const clean = String(eventName || '').replace('*', '').trim();
  const match = clean.match(/^(\d+)\s+(.+)$/);
  if (!match) return { group: '', option: '' };
  const distance = match[1];
  const strokeWord = match[2].toLowerCase();
  const groupByStroke = {
    free: 'Free',
    im: 'IM',
    fly: 'Butterfly',
    back: 'Backstroke',
    breast: 'Breaststroke',
  };
  return { group: groupByStroke[strokeWord] || '', option: distance };
}

// Resolves a leg to the name printed on the card. The visible Leg N cell wins:
// it is what the coach actually typed, including write-ins. The hidden ID is
// used only to reformat a known swimmer as "Last, First" — never to override
// the name on screen, which used to make cards disagree with the print sheet
// after a hand-edit.
function standardMeetV1CardName_(rawName, id, nameLookup, byNameKey) {
  const display = relayV1RawSwimmerName_(rawName).trim();
  if (!display) return '';
  const matched = byNameKey.get(relayV1NameKey_(display));
  if (matched && nameLookup.has(matched.id))
    return nameLookup.get(matched.id).display;
  const trimmedId = String(id || '').trim();
  if (!matched && trimmedId && nameLookup.has(trimmedId))
    return nameLookup.get(trimmedId).display;
  return display;
}

function generateStandardMeetEntryCards(silent) {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  if (!assignments || !standardMeetV1DataRowCount_(assignments)) {
    if (!silent)
      SpreadsheetApp.getUi().alert(
        'No Standard Meet Assignments found. Run "Optimize Standard Meet Assignments" first.'
      );
    return;
  }
  const byNameKey = new Map(
    readRelayV1Swimmers_(spreadsheet).map(swimmer => [
      relayV1NameKey_(swimmer.name),
      swimmer,
    ])
  );

  const nameLookup = entryCardsNameLookup_(spreadsheet);
  const index = relayV1HeaderIndex_(
    standardMeetV1AssignmentHeaders_(assignments)
  );
  const cards = [];

  standardMeetV1ReadDataRows_(assignments).forEach(row => {
    const eventName = String(relayV1Cell_(row, index, 'Event') || '').trim();
    if (!eventName) return;
    const level = relayV1Level_(relayV1Cell_(row, index, 'Level'));
    const type = relayV1Cell_(row, index, 'Type');
    const eventNumber = relayV1Cell_(row, index, 'Event #');

    if (type === 'Relay') {
      const names = [1, 2, 3, 4].map(leg =>
        standardMeetV1CardName_(
          relayV1Cell_(row, index, `Leg ${leg}`),
          relayV1Cell_(row, index, `Leg ${leg} ID`),
          nameLookup,
          byNameKey
        )
      );
      if (!names.some(Boolean)) return;
      cards.push({
        type: 'relay',
        eventNumber,
        eventName,
        level,
        legCount: 4,
        swimmerDisplayNames: names,
      });
      return;
    }

    const display = standardMeetV1CardName_(
      relayV1Cell_(row, index, 'Leg 1'),
      relayV1Cell_(row, index, 'Leg 1 ID'),
      nameLookup,
      byNameKey
    );
    if (!display) return;
    const spot = standardMeetV1IndividualGridSpot_(eventName);
    cards.push({
      type: 'individual',
      eventNumber,
      level,
      eventGroup: spot.group,
      eventOption: spot.option,
      swimmerDisplayName: display,
    });
  });

  entryCardsSortByEventNumber_(cards);
  const title = `Standard Meet Entry Cards - ${Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  )}`;
  const result = entryCardsBuildDoc_(spreadsheet, title, cards);
  if (!result) return;
  if (!silent)
    SpreadsheetApp.getUi().alert(
      `Generated ${cards.length} standard meet entry card(s).\n\n${result.url}`
    );
}
