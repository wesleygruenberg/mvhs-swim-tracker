const RELAY_V1 = {
  assignments: 'Relay Assignments',
  config: 'Relay Events',
  roster: 'Swimmers',
  tryouts: 'Tryouts',
};

const RELAY_V1_PRINT_SHEET = 'Relay Print Sheet';

const RELAY_V1_CONFIG_HEADERS = [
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
const RELAY_V1_EXCEPTION_FIRST_COLUMN = 16;
const RELAY_V1_EXCEPTION_FIRST_DATA_ROW = 3;
const RELAY_V1_EXCEPTION_MAX_ROWS = 20;
const RELAY_V1_COACH_LABEL_COLUMN = 19;
const RELAY_V1_COACH_NAME_COLUMN = 20;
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

function refreshRelayAssignmentsIfConfigured_() {
  const spreadsheet = SpreadsheetApp.getActive();
  if (!spreadsheet.getSheetByName(RELAY_V1.config)) return;
  try {
    optimizeRelayAssignments_(spreadsheet);
  } catch (error) {
    console.error('Relay refresh skipped:', error);
  }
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

  const existing = sheet
    .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 2)
    .getValues();
  const values = RELAY_V1_CONSTRAINTS.map(([label, defaultValue], index) => [
    label,
    existing[index][1] === '' ? defaultValue : existing[index][1],
  ]);
  sheet.getRange(1, 1).setValue('Relay Optimizer Constraints');
  sheet.getRange(2, 1, values.length, 2).setValues(values);
  sheet
    .getRange(2, 2)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireNumberBetween(1, 12)
        .setAllowInvalid(false)
        .build()
    );
  sheet
    .getRange(3, 2, values.length - 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireCheckbox()
        .setAllowInvalid(false)
        .build()
    );
}

function relayV1EnsureExceptionControls_(sheet) {
  const firstColumn = RELAY_V1_EXCEPTION_FIRST_COLUMN;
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
  const labelColumn = RELAY_V1_COACH_LABEL_COLUMN;
  const nameColumn = RELAY_V1_COACH_NAME_COLUMN;
  const coachRows = Array.from(
    { length: RELAY_V1_COACH_MAX_ROWS },
    (_, index) => [`Coach ${index + 1}`]
  );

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
      RELAY_V1_COACH_NAME_COLUMN,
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
      RELAY_V1_EXCEPTION_FIRST_COLUMN,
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
      RELAY_V1_EXCEPTION_FIRST_COLUMN,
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
  const lockedRows = relayV1RemoveUnavailableSwimmersFromRows_(
    readLockedRelayV1Rows_(assignments),
    allSwimmers,
    exceptions
  );
  const lockedByRelayId = new Map(lockedRows.map(row => [row[0], row]));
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
  return { assignedRelays, lockedRelays: lockedRows.length, warnings };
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

function buildRelayV1Team_(
  event,
  team,
  swimmers,
  loads,
  exceptions,
  coachNames
) {
  if (relayV1IsCoachesRelay_(event.event))
    return buildRelayV1CoachesTeam_(event, team, swimmers, loads, coachNames);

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
  const legs = event.legs.map(() => null);
  relayV1LegSelectionOrder_(event.legs.length).forEach(legIndex => {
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
  const availableSwimmers = (swimmers || [])
    .filter(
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
  if (
    sheet.getLastRow() < 2 ||
    !relayV1SameHeaders_(sheet, RELAY_V1_ASSIGNMENT_HEADERS)
  )
    return [];
  return sheet
    .getDataRange()
    .getValues()
    .slice(1)
    .filter(row => relayV1Boolean_(row[5]));
}

function relayV1RemoveUnavailableSwimmersFromRows_(rows, swimmers, exceptions) {
  const unavailableIds = new Set(
    (swimmers || [])
      .filter(swimmer => relayV1IsUnavailable_(swimmer, exceptions))
      .map(swimmer => swimmer.id)
  );
  if (!unavailableIds.size) return rows;

  const notesColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes');
  return rows.map(row => {
    const sanitized = row.slice();
    let removed = false;
    RELAY_V1_LEG_ID_COLS_0.forEach((idColumn, legIndex) => {
      const id = String(sanitized[idColumn] || '').trim();
      if (!unavailableIds.has(id)) return;
      sanitized[idColumn] = '';
      sanitized[RELAY_V1_LEG_NAME_COLS_0[legIndex]] = '';
      sanitized[RELAY_V1_LEG_TIME_COLS_0[legIndex]] = '';
      removed = true;
    });
    if (removed) {
      const existingNotes = String(sanitized[notesColumn] || '').trim();
      sanitized[notesColumn] = [
        existingNotes,
        'Unavailable swimmer removed; select a replacement.',
      ]
        .filter(Boolean)
        .join(' ');
    }
    return sanitized;
  });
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

function relayV1IsManualLevelEligible_(
  swimmer,
  eventLevel,
  constraints,
  exceptions
) {
  return relayV1IsAutomaticLevelEligible_(
    swimmer,
    eventLevel,
    constraints,
    exceptions
  );
}

function relayV1LockUnaffectedRelays_(spreadsheet, selectedSwimmers, plan) {
  const assignments = prepareRelayV1Assignments_(spreadsheet);
  if (assignments.getLastRow() < 2)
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
  const numRows = assignments.getLastRow() - 1;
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
  if (assignments.getLastRow() < 2) return 0;
  const rowCount = assignments.getLastRow() - 1;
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
  if (!headerRow) return;
  const firstDataRow = headerRow + 1;
  const numDataRows = Math.max(sheet.getLastRow() - headerRow, 1);
  sheet
    .getRange(1, 1, 1, 2)
    .setBackground('#0b5394')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet
    .getRange(2, 1, RELAY_V1_CONSTRAINTS.length, 1)
    .setBackground('#cfe2f3')
    .setFontWeight('bold');
  sheet.getRange(2, 2, RELAY_V1_CONSTRAINTS.length, 1).setBackground('#ffffff');
  sheet
    .getRange(headerRow, 1, 1, RELAY_V1_CONFIG_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(headerRow);
  sheet.getRange(firstDataRow, 2, numDataRows, 1).insertCheckboxes();
  sheet
    .getRange(firstDataRow, 4, numDataRows, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['JV', 'Varsity', 'Any'])
        .setAllowInvalid(false)
        .build()
    );
  sheet
    .getRange(firstDataRow, 5, numDataRows, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['F', 'M', 'Mixed'])
        .setAllowInvalid(false)
        .build()
    );
  for (let column = 1; column <= RELAY_V1_CONFIG_HEADERS.length; column++)
    sheet.setColumnWidth(column, 125);
  sheet.setColumnWidth(3, 190);
  sheet.setColumnWidth(1, 255);
  sheet.setColumnWidth(2, 150);
  applySquadRowColorsToSheet_(sheet);
}

function formatRelayV1Assignments_(sheet) {
  sheet
    .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet
    .getRange(2, 6, Math.max(sheet.getLastRow() - 1, 1), 1)
    .insertCheckboxes();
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
  return `${result.assignedRelays} relay team(s) optimized. ${result.lockedRelays} locked team(s) preserved. ${result.warnings} team(s) need coach review.`;
}

function createCompactRelayPrintSheet() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || assignments.getLastRow() < 2) {
    relayV1ShowSummaryMessage_(
      'Run "Optimize Relay Assignments" first — there are no assignments to print.'
    );
    return;
  }

  const sourceValues = assignments.getDataRange().getDisplayValues();
  const sourceHeaders = sourceValues[0];
  const index = relayV1HeaderIndex_(sourceHeaders);
  const requiredHeaders = ['Event', 'Team', 'Level', 'Gender', 'Leg 1'];
  const missingHeaders = requiredHeaders.filter(
    header => index[header] === undefined
  );
  if (missingHeaders.length) {
    relayV1ShowSummaryMessage_(
      `Relay Assignments is missing: ${missingHeaders.join(', ')}.`
    );
    return;
  }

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
      ];
    });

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
  const headers = ['Event', 'Team', 'Division', 'Swimmers'];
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
  printSheet.setColumnWidth(4, 580);
  if (outputRows.length) printSheet.setRowHeights(4, outputRows.length, 36);
  printSheet.getRange(3, 1, Math.max(outputRows.length + 1, 1), headers.length).setBorder(
    true,
    true,
    true,
    true,
    true,
    true,
    '#b7b7b7',
    SpreadsheetApp.BorderStyle.SOLID
  );

  printSheet.setPageOrientation(SpreadsheetApp.PageOrientation.LANDSCAPE);
  printSheet.setPaperSize(SpreadsheetApp.PaperSize.LETTER);
  printSheet.setFitToWidth(true);
  printSheet.setFitToHeight(false);
  printSheet.setPrintGridlines(false);
  spreadsheet.setActiveSheet(printSheet);
  relayV1ShowSummaryMessage_(
    `Relay Print Sheet is ready with ${outputRows.length} relay team(s).`
  );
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
  if (!assignments || assignments.getLastRow() < 2) {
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

function relayV1ShowSummaryMessage_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    console.log(message);
  }
}

function refreshRelaySwimmerSummary_(spreadsheet) {
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || assignments.getLastRow() < 2) {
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
      assignments.getLastRow() - 1,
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

  const bySwimmer = new Map();
  rows.forEach(row => {
    const eventLabel = `${row[1]} (${row[3]}/${row[4]})`;
    const assignmentEvent = relayV1AssignmentEvent_(row, config);
    const countsTowardEventLimit = assignmentEvent
      ? assignmentEvent.countsTowardEventLimit
      : relayV1CountsTowardEventLimit_(row[1], constraints);
    RELAY_V1_LEG_ID_COLS_0.forEach((column, legIndex) => {
      const id = String(row[column] || '').trim();
      if (!id) return;
      const swimmer = swimmersById.get(id);
      if (!bySwimmer.has(id)) {
        bySwimmer.set(id, {
          name: swimmer ? swimmer.name : String(row[column + 1] || '').trim(),
          level: swimmer ? swimmer.level : '',
          gender: swimmer ? swimmer.gender : '',
          countedEvents: 0,
          events: [],
        });
      }
      const entry = bySwimmer.get(id);
      if (countsTowardEventLimit) entry.countedEvents++;
      entry.events.push(`${eventLabel} - Leg ${legIndex + 1}`);
    });
  });

  const summarySheetName = 'Swimmer Assignment Summary';
  let sheet = spreadsheet.getSheetByName(summarySheetName);
  if (!sheet) sheet = spreadsheet.insertSheet(summarySheetName);
  sheet.clear();

  const headers = [
    'Swimmer',
    'Level',
    'Gender',
    '# Counted Events',
    '# Relay Entries',
    'Relay Events',
  ];
  const outputRows = Array.from(bySwimmer.values())
    .sort((left, right) => left.name.localeCompare(right.name))
    .map(entry => [
      entry.name,
      entry.level,
      entry.gender,
      entry.countedEvents,
      entry.events.length,
      entry.events.join(' | '),
    ]);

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
  sheet.setColumnWidth(6, 500);
  if (outputRows.length) {
    sheet
      .getRange(2, 4, outputRows.length, 1)
      .setBackgrounds(
        outputRows.map(row => [
          relayV1LoadColor_(row[3], constraints.maxCountedEvents),
        ])
      );
  }
  applySquadRowColorsToSheet_(sheet);
  return { ok: true, swimmerCount: outputRows.length };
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
  const notesColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes');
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

    const existingNote = String(row[notesColumn] || '')
      .replace(/^Stroke order:[^.]*\.\s*/, '')
      .trim();
    const note = [relayV1MedleyStrokeGuide_(event), existingNote]
      .filter(Boolean)
      .join(' ');
    if (row[notesColumn] !== note) {
      row[notesColumn] = note;
      changed = true;
    }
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
  sheet
    .getRange(2, notesColumn + 1, rows.length, 1)
    .setValues(rows.map(row => [row[notesColumn]]));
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
      const rule = names.length
        ? SpreadsheetApp.newDataValidation()
            .requireValueInList(names)
            .setAllowInvalid(false)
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

// Recomputes Predicted Time and Relay Loads, and highlights violations, for
// every row currently on the sheet. Safe to call after either a full
// auto-optimize or a single manual dropdown edit.
function relayV1RefreshAssignmentsSheet_(spreadsheet, sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, swimmerCount: 0 };
  const numRows = lastRow - 1;
  const range = sheet.getRange(
    2,
    1,
    numRows,
    RELAY_V1_ASSIGNMENT_HEADERS.length
  );
  const rows = range.getValues();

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

  const countById = new Map();
  rows.forEach(row => {
    const key = `${String(row[1] || '').trim()}|${relayV1Level_(row[3])}|${relayV1Gender_(row[4])}`;
    const countsTowardEventLimit = countsTowardEventLimitByKey.has(key)
      ? countsTowardEventLimitByKey.get(key)
      : relayV1CountsTowardEventLimit_(row[1], constraints);
    if (!countsTowardEventLimit) return;
    RELAY_V1_LEG_ID_COLS_0.forEach(column => {
      const id = String(row[column] || '').trim();
      if (id) countById.set(id, (countById.get(id) || 0) + 1);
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
      const notesColumn = RELAY_V1_ASSIGNMENT_HEADERS.indexOf('Notes');
      const existingNote = String(row[notesColumn] || '')
        .replace(/^Stroke order:[^.]*\.\s*/, '')
        .trim();
      row[notesColumn] = [relayV1MedleyStrokeGuide_(eventConfig), existingNote]
        .filter(Boolean)
        .join(' ');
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
    row[RELAY_V1_RELAY_LOADS_COL_0] = names
      .map((name, index) =>
        name
          ? isCoachesRelay && !ids[index]
            ? `${name}: exempt`
            : countsTowardEventLimit
            ? `${name}: ${countById.get(ids[index]) || 1}/${constraints.maxCountedEvents}`
            : `${name}: exempt`
          : null
      )
      .filter(Boolean)
      .join(' | ');

    const maxAllowed = countsTowardEventLimit
      ? constraints.maxCountedEvents
      : Infinity;
    RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
      const name = names[legIndex];
      if (!name) return;
      const duplicateInRow =
        ids[legIndex] &&
        ids.filter(id => id && id === ids[legIndex]).length > 1;
      const overCap =
        ids[legIndex] && (countById.get(ids[legIndex]) || 0) > maxAllowed;
      const load = countById.get(ids[legIndex]) || 0;
      if (duplicateInRow || overCap)
        backgrounds[rowIndex][legIndex] = '#f4cccc';
      else
        backgrounds[rowIndex][legIndex] = relayV1LoadColor_(
          countsTowardEventLimit ? load : 0,
          constraints.maxCountedEvents
        );
    });
  });

  range.setValues(rows);
  RELAY_V1_LEG_NAME_COLS_0.forEach((column, legIndex) => {
    const columnBackgrounds = backgrounds.map(rowBackgrounds => [
      rowBackgrounds[legIndex],
    ]);
    sheet.getRange(2, column + 1, numRows, 1).setBackgrounds(columnBackgrounds);
  });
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
      SpreadsheetApp.getUi().alert(
        `"${rawName}" is not a configured coach or an active swimmer.`
      );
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
    SpreadsheetApp.getUi().alert(
      `"${rawName}" is not an eligible ${level} ${gender} swimmer.`
    );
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
