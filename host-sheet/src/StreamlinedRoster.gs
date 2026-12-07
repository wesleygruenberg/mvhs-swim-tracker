const STREAMLINED_ROSTER = {
  roster: 'Swimmers',
  tryouts: 'Tryouts',
  rankings: 'Tryout Rankings',
  rankingsData: 'Rankings Data',
  jvRankingsData: 'JV Rankings Data',
  views: 'Roster Views',
};

const STREAMLINED_ROSTER_HEADERS = [
  'Swimmer ID',
  'Name',
  'Grad Year',
  'Gender',
  'Level',
  'Active',
  'Notes',
];
const LEVEL_OVERRIDE_HEADER = 'Level Override';

const VARSITY_EXCLUDED_TRYOUT_EVENTS = [
  '*50 Fly',
  '100 IM',
  '*50 Back',
  '*50 Breast',
  '*200F',
];
const JV_TRYOUT_EVENTS = VARSITY_EXCLUDED_TRYOUT_EVENTS.slice();

function initializeStreamlinedRoster() {
  const ui = SpreadsheetApp.getUi();
  const choice = ui.alert(
    'Initialize Streamlined Roster',
    'This preserves current swimmers and tryout times, adds stable swimmer IDs and Active status, and makes Tryouts follow Swimmers automatically. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (choice !== ui.Button.YES) return;

  const result = initializeStreamlinedRosterCore_();
  ui.alert(
    `Roster migration complete for ${result.swimmerCount} swimmer(s). Add or edit active swimmers on Swimmers; Tryouts will now keep its roster, names, and genders synchronized automatically.`
  );
}

function runStreamlinedRosterMigration() {
  return initializeStreamlinedRosterCore_();
}

function initializeStreamlinedRosterCore_() {
  const spreadsheet = SpreadsheetApp.getActive();
  migrateSwimmersToStreamlinedSchema_(spreadsheet);
  buildRosterViews_(spreadsheet);
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  applySquadColorCoding_(spreadsheet);
  const swimmerCount = Math.max(
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster).getLastRow() - 1,
    0
  );
  return { ok: true, swimmerCount };
}

function repairPartialStreamlinedRosterMigration_() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster || roster.getLastColumn() < STREAMLINED_ROSTER_HEADERS.length)
    return false;

  const rosterHeaders = roster
    .getRange(1, 1, 1, STREAMLINED_ROSTER_HEADERS.length)
    .getDisplayValues()[0];
  if (
    !STREAMLINED_ROSTER_HEADERS.every(
      (header, index) => rosterHeaders[index] === header
    )
  ) {
    return false;
  }

  const tryouts = spreadsheet.getSheetByName(STREAMLINED_ROSTER.tryouts);
  const tryoutsUseIds =
    tryouts &&
    tryouts.getLastColumn() >= 1 &&
    String(tryouts.getRange(1, 1).getDisplayValue()).trim() === 'Swimmer ID';
  const viewsReady = !!spreadsheet.getSheetByName(STREAMLINED_ROSTER.views);
  const rankingsData = spreadsheet.getSheetByName(
    STREAMLINED_ROSTER.rankingsData
  );
  const rankingsView = spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankings);
  const rankingsReady =
    !!rankingsData &&
    !!rankingsView &&
    String(rankingsView.getRange('A1').getValue()).includes(
      'Male Tryout Rankings'
    );
  if (tryoutsUseIds && viewsReady && rankingsReady) return false;

  buildRosterViews_(spreadsheet);
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  return true;
}

function buildRosterViews_(spreadsheet) {
  const views =
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.views) ||
    spreadsheet.insertSheet(STREAMLINED_ROSTER.views);
  views.clear();

  views
    .getRange('A1')
    .setValue('Active Attendance Roster')
    .setFontWeight('bold');
  views
    .getRange(2, 1, 1, STREAMLINED_ROSTER_HEADERS.length)
    .setValues([STREAMLINED_ROSTER_HEADERS]);
  views
    .getRange('A3')
    .setFormula(
      '=IFERROR(SORT(FILTER(Swimmers!A2:G,Swimmers!F2:F=TRUE),4,TRUE,5,TRUE,2,TRUE),"")'
    );

  views.getRange('I1').setValue('Relay Eligible Roster').setFontWeight('bold');
  views
    .getRange(2, 9, 1, STREAMLINED_ROSTER_HEADERS.length)
    .setValues([STREAMLINED_ROSTER_HEADERS]);
  views
    .getRange('I3')
    .setFormula(
      '=IFERROR(SORT(FILTER(Swimmers!A2:G,Swimmers!F2:F=TRUE,Swimmers!E2:E<>"Unknown"),4,TRUE,5,TRUE,2,TRUE),"")'
    );

  views.getRange('A2:G2').setFontWeight('bold').setBackground('#d9eaf7');
  views.getRange('I2:O2').setFontWeight('bold').setBackground('#d9eaf7');
  views.setFrozenRows(2);
  for (let column = 1; column <= 15; column++)
    views.setColumnWidth(column, 140);
  if (!views.isSheetHidden()) views.hideSheet();
}

function migrateSwimmersToStreamlinedSchema_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster) throw new Error('Missing Swimmers sheet.');

  const values = roster.getDataRange().getValues();
  const oldHeaders = values[0].map(value => String(value || '').trim());
  const oldIndex = indexHeaders_(oldHeaders);
  const migratedRows = values
    .slice(1)
    .map(row => {
      const name = getCell_(row, oldIndex, 'Name');
      if (!String(name || '').trim()) return null;
      return [
        getCell_(row, oldIndex, 'Swimmer ID') || Utilities.getUuid(),
        name,
        getCell_(row, oldIndex, 'Grad Year'),
        normalizeRosterGender_(getCell_(row, oldIndex, 'Gender')),
        normalizeRosterLevel_(getCell_(row, oldIndex, 'Level')),
        oldIndex.Active === undefined
          ? true
          : toBoolean_(getCell_(row, oldIndex, 'Active')),
        getCell_(row, oldIndex, 'Notes'),
      ];
    })
    .filter(Boolean);

  roster.clear();
  roster
    .getRange(1, 1, 1, STREAMLINED_ROSTER_HEADERS.length)
    .setValues([STREAMLINED_ROSTER_HEADERS]);
  if (migratedRows.length) {
    roster
      .getRange(2, 1, migratedRows.length, STREAMLINED_ROSTER_HEADERS.length)
      .setValues(migratedRows);
  }
  formatRoster_(roster, migratedRows.length + 1);
}

function syncTryoutsFromRoster_() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster) return;

  const swimmers = getActiveRoster_(roster);
  const tryouts =
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.tryouts) ||
    spreadsheet.insertSheet(STREAMLINED_ROSTER.tryouts);
  const headers = streamlinedTryoutHeaders_();
  const existingTimes = getExistingTryoutTimes_(tryouts, headers, swimmers);
  const rows = swimmers.map(swimmer => [
    swimmer.id,
    swimmer.name,
    swimmer.gender,
    ...(existingTimes.get(swimmer.id) || Array(headers.length - 3).fill('')),
  ]);

  tryouts.clear();
  tryouts.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length)
    tryouts.getRange(2, 1, rows.length, headers.length).setValues(rows);
  formatStreamlinedTryouts_(tryouts, rows.length + 1, headers.length);
  applySquadColorsToTryouts_(tryouts, swimmers);
}

function buildLiveTryoutRankings() {
  repairShiftedSwimmerHeaders_();
  const spreadsheet = SpreadsheetApp.getActive();
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  SpreadsheetApp.flush();
  const assignment = assignVarsityLevelsFromTryoutRankings_(spreadsheet);
  buildRosterViews_(spreadsheet);
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  refreshRosterAnnouncementFromSwimmers_(
    spreadsheet,
    spreadsheet
      .getSheetByName(STREAMLINED_ROSTER.roster)
      .getDataRange()
      .getValues()
  );
  applySquadColorCoding_(spreadsheet);
  SpreadsheetApp.getUi().alert(
    `Tryout rankings and squads updated: ${assignment.varsityCount} Varsity, ${assignment.jvCount} JV.`
  );
}

function assignVarsityLevelsFromTryoutRankings() {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignment = assignVarsityLevelsFromTryoutRankings_(spreadsheet);
  buildRosterViews_(spreadsheet);
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  refreshRosterAnnouncementFromSwimmers_(
    spreadsheet,
    spreadsheet
      .getSheetByName(STREAMLINED_ROSTER.roster)
      .getDataRange()
      .getValues()
  );
  applySquadColorCoding_(spreadsheet);
  const message = `${assignment.varsityCount} swimmer(s) assigned to Varsity and ${assignment.jvCount} to JV.`;
  PropertiesService.getDocumentProperties().setProperty(
    'TRYOUT_2026_SQUAD_LEVELS_APPLIED',
    'true'
  );
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    console.log(message);
  }
  return assignment;
}

function assignVarsityLevelsFromTryoutRankings_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  const rankings = spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankingsData);
  if (!roster || !rankings) {
    throw new Error(
      'Build Live Tryout Rankings before assigning squad levels.'
    );
  }

  const levelOverrideColumn = ensureLevelOverrideColumn_(roster);
  const rankingValues = rankings.getDataRange().getValues();
  const rankingIndex = indexHeaders_(
    rankingValues[0].map(value => String(value || '').trim())
  );
  const rosterValues = roster.getDataRange().getValues();
  const rosterIndex = indexHeaders_(
    rosterValues[0].map(value => String(value || '').trim())
  );
  const requiredRankingColumns = [
    'Swimmer ID',
    'Name',
    'Gender (M/F)',
    'Overall Rank',
  ];
  const requiredRosterColumns = ['Swimmer ID', 'Gender', 'Level', 'Active'];
  if (
    requiredRankingColumns.some(column => rankingIndex[column] === undefined) ||
    requiredRosterColumns.some(column => rosterIndex[column] === undefined)
  ) {
    throw new Error(
      'The roster or ranking columns are not ready for assignment.'
    );
  }

  const rankedByGender = { M: [], F: [] };
  rankingValues.slice(1).forEach(row => {
    const id = String(row[rankingIndex['Swimmer ID']] || '').trim();
    const gender = normalizeRosterGender_(row[rankingIndex['Gender (M/F)']]);
    if (!id || !rankedByGender[gender]) return;
    rankedByGender[gender].push({
      id,
      name: String(row[rankingIndex.Name] || '').trim(),
      rank: Number(row[rankingIndex['Overall Rank']]) || Infinity,
    });
  });

  const varsityIds = new Set();
  Object.keys(rankedByGender).forEach(gender => {
    rankedByGender[gender]
      .sort(
        (left, right) =>
          left.rank - right.rank || left.name.localeCompare(right.name)
      )
      .slice(0, 15)
      .forEach(swimmer => varsityIds.add(swimmer.id));
  });

  let varsityCount = 0;
  let jvCount = 0;
  const overrides = [];
  const levels = rosterValues.slice(1).map(row => {
    if (!toBoolean_(row[rosterIndex.Active])) {
      overrides.push([row[rosterIndex[LEVEL_OVERRIDE_HEADER]]]);
      return [row[rosterIndex.Level]];
    }
    const gender = normalizeRosterGender_(row[rosterIndex.Gender]);
    if (gender !== 'M' && gender !== 'F') {
      overrides.push([row[rosterIndex[LEVEL_OVERRIDE_HEADER]]]);
      return [row[rosterIndex.Level]];
    }
    const automaticLevel = varsityIds.has(
      String(row[rosterIndex['Swimmer ID']] || '').trim()
    )
      ? 'Varsity'
      : 'JV';
    const existingOverride = normalizeLevelOverride_(
      row[rosterIndex[LEVEL_OVERRIDE_HEADER]]
    );
    const currentLevel = normalizeLevelOverride_(row[rosterIndex.Level]);
    const seededOverride =
      levelOverrideColumn.created &&
      !existingOverride &&
      currentLevel &&
      currentLevel !== automaticLevel
        ? currentLevel
        : '';
    const override = existingOverride || seededOverride;
    overrides.push([override]);
    const level = override || automaticLevel;
    if (level === 'Varsity') {
      varsityCount++;
    } else {
      jvCount++;
    }
    return [level];
  });

  if (levels.length) {
    roster
      .getRange(2, rosterIndex.Level + 1, levels.length, 1)
      .setValues(levels);
  }
  if (levelOverrideColumn.created && overrides.length) {
    roster
      .getRange(2, rosterIndex[LEVEL_OVERRIDE_HEADER] + 1, overrides.length, 1)
      .setValues(overrides);
  }
  return { varsityCount, jvCount };
}

function refreshRosterAnnouncementFromSwimmers_(spreadsheet, rosterValues) {
  if (
    typeof parseSwimmersForRoster_ !== 'function' ||
    typeof createRosterAnnouncementSheet_ !== 'function'
  )
    return;
  const ranks =
    typeof getTryoutRanksForAnnouncement_ === 'function'
      ? getTryoutRanksForAnnouncement_(spreadsheet)
      : new Map();
  createRosterAnnouncementSheet_(parseSwimmersForRoster_(rosterValues, ranks));
}

function applyTryoutSquadLevelsOnce_() {
  const properties = PropertiesService.getDocumentProperties();
  if (properties.getProperty('TRYOUT_2026_SQUAD_LEVELS_APPLIED') === 'true') {
    return false;
  }
  assignVarsityLevelsFromTryoutRankings();
  return true;
}

// Orchestrates the two-sheet rankings system:
//  - "Rankings Data" (hidden): one row per Tryouts row, live formulas that
//    compute a rank for every event (blank if untimed), summary stats, and a
//    combined "rank (time)" / "rank (No Time)" display string per event.
//  - "Tryout Rankings" (visible): a Male section stacked above a Female
//    section, each a single SORT/FILTER array formula pulling its gender's
//    rows out of "Rankings Data" in Overall Rank order. This matches the
//    2025 layout (and the column contract HSMeet_loadTryoutRankings already
//    expects: Overall Rank, Name, Avg Rank, Best Rank, Best Event, then each
//    event as "{Event} (Rank)").
function buildLiveTryoutRankings_(spreadsheet) {
  const eventHeaders = streamlinedTryoutHeaders_().slice(3);
  buildTryoutRankingsData_(spreadsheet, eventHeaders);
  buildJvTryoutRankingsData_(spreadsheet, JV_TRYOUT_EVENTS);
  buildTryoutRankingsView_(spreadsheet, eventHeaders, JV_TRYOUT_EVENTS);
}

function buildTryoutRankingsData_(spreadsheet, eventHeaders) {
  const data =
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankingsData) ||
    spreadsheet.insertSheet(STREAMLINED_ROSTER.rankingsData);

  const n = eventHeaders.length;
  const rankHeaders = eventHeaders.map(header => `${header} Rank`);
  const displayHeaders = eventHeaders.map(header => `${header} Display`);
  const headers = [
    'Swimmer ID',
    'Name',
    'Gender (M/F)',
    ...rankHeaders,
    'Events Timed',
    'Average Rank',
    'Best Rank',
    'Overall Rank',
    'Best Event',
    ...displayHeaders,
  ];
  const maxRows = 250;
  data.clear();
  data.getRange(1, 1, 1, headers.length).setValues([headers]);

  const firstRankColumn = columnLetter_(4);
  const lastRankColumn = columnLetter_(3 + n);
  const eventsTimedColumn = columnLetter_(4 + n);
  const averageRankColumn = columnLetter_(5 + n);
  const bestRankColumn = columnLetter_(6 + n);
  const overallRankColumn = columnLetter_(7 + n);
  const eventNamesLiteral = `{${eventHeaders
    .map(header => `"${header.replace(/"/g, '""')}"`)
    .join(',')}}`;

  const formulas = Array.from({ length: maxRows }, (_, index) => {
    const row = index + 2;
    const rankFormulas = eventHeaders.map((event, eventIndex) => {
      const tryoutColumn = columnLetter_(eventIndex + 4);
      const timeCell = `Tryouts!${tryoutColumn}${row}`;
      const timeRange = `Tryouts!${tryoutColumn}$2:${tryoutColumn}`;
      if (VARSITY_EXCLUDED_TRYOUT_EVENTS.includes(event)) return `=""`;
      const timeSeconds = tryoutTimeSecondsFormula_(timeCell);
      const timeSecondsRange = tryoutTimeSecondsFormula_(timeRange);
      const rankedTimes = `FILTER(${timeSecondsRange},Tryouts!$C$2:$C=$C${row},${timeSecondsRange}<>"")`;
      const noTimeRank = `COUNT(${rankedTimes})+1`;
      return `=IF($A${row}="","",IF(${timeSeconds}="",${noTimeRank},RANK(${timeSeconds},${rankedTimes},1)))`;
    });
    const displayFormulas = eventHeaders.map((event, eventIndex) => {
      const tryoutColumn = columnLetter_(eventIndex + 4);
      const rankColumn = columnLetter_(eventIndex + 4);
      const timeCell = `Tryouts!${tryoutColumn}${row}`;
      if (VARSITY_EXCLUDED_TRYOUT_EVENTS.includes(event)) return `=""`;
      const eligibleTime = `${tryoutTimeSecondsFormula_(timeCell)}<>""`;
      return `=IF($C${row}="","",IF(${eligibleTime},${rankColumn}${row}&" ("&${timeCell}&")",${rankColumn}${row}&" (No Time)"))`;
    });
    const timedEvents = eventHeaders
      .map((event, eventIndex) => {
        if (VARSITY_EXCLUDED_TRYOUT_EVENTS.includes(event)) return null;
        const tryoutColumn = columnLetter_(eventIndex + 4);
        return `--(${tryoutTimeSecondsFormula_(`Tryouts!${tryoutColumn}${row}`)}<>"")`;
      })
      .filter(Boolean)
      .join('+');
    return [
      `=IF(Tryouts!A${row}="","",Tryouts!A${row})`,
      `=IF(A${row}="","",Tryouts!B${row})`,
      `=IF(A${row}="","",Tryouts!C${row})`,
      ...rankFormulas,
      `=IF($A${row}="","",${timedEvents})`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",AVERAGE(${firstRankColumn}${row}:${lastRankColumn}${row})),"")`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",MIN(${firstRankColumn}${row}:${lastRankColumn}${row})),"")`,
      `=IFERROR(IF(${averageRankColumn}${row}="","",RANK(${averageRankColumn}${row},FILTER($${averageRankColumn}$2:$${averageRankColumn},$C$2:$C=$C${row},$${averageRankColumn}$2:$${averageRankColumn}<>""),1)),"")`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",INDEX(${eventNamesLiteral},MATCH(MIN(${firstRankColumn}${row}:${lastRankColumn}${row}),${firstRankColumn}${row}:${lastRankColumn}${row},0))),"")`,
      ...displayFormulas,
    ];
  });
  data.getRange(2, 1, maxRows, headers.length).setFormulas(formulas);
  data.setFrozenRows(1);
  if (!data.isSheetHidden()) data.hideSheet();

  return {
    overallRankColumn,
    averageRankColumn,
    bestRankColumn,
    bestEventColumn: columnLetter_(8 + n),
    displayStartColumn: columnLetter_(9 + n),
    displayEndColumn: columnLetter_(8 + 2 * n),
    maxRows,
  };
}

function buildJvTryoutRankingsData_(spreadsheet, eventHeaders) {
  const data =
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.jvRankingsData) ||
    spreadsheet.insertSheet(STREAMLINED_ROSTER.jvRankingsData);
  const n = eventHeaders.length;
  const rankHeaders = eventHeaders.map(header => `${header} Rank`);
  const displayHeaders = eventHeaders.map(header => `${header} Display`);
  const headers = [
    'Swimmer ID',
    'Name',
    'Gender (M/F)',
    'Level',
    ...rankHeaders,
    'Events Timed',
    'Average Rank',
    'Best Rank',
    'Overall Rank',
    'Best Event',
    ...displayHeaders,
  ];
  const maxRows = 250;
  const rankStartColumn = 5;
  const firstRankColumn = columnLetter_(rankStartColumn);
  const lastRankColumn = columnLetter_(rankStartColumn + n - 1);
  const eventsTimedColumn = columnLetter_(rankStartColumn + n);
  const averageRankColumn = columnLetter_(rankStartColumn + n + 1);
  const bestRankColumn = columnLetter_(rankStartColumn + n + 2);
  const overallRankColumn = columnLetter_(rankStartColumn + n + 3);
  const tryoutLastRow = maxRows + 1;
  const tryoutColumnByEvent = new Map(
    streamlinedTryoutHeaders_().map((header, index) => [
      header,
      columnLetter_(index + 1),
    ])
  );
  const eventNamesLiteral = `{${eventHeaders
    .map(header => `"${header.replace(/"/g, '""')}"`)
    .join(',')}}`;

  data.clear();
  data.getRange(1, 1, 1, headers.length).setValues([headers]);
  const formulas = Array.from({ length: maxRows }, (_, index) => {
    const row = index + 2;
    const rankFormulas = eventHeaders.map((event, eventIndex) => {
      const tryoutColumn = tryoutColumnByEvent.get(event);
      const timeCell = `Tryouts!${tryoutColumn}${row}`;
      const timeRange = `Tryouts!${tryoutColumn}$2:${tryoutColumn}$${tryoutLastRow}`;
      const timeSeconds = tryoutTimeSecondsFormula_(timeCell);
      const timeSecondsRange = tryoutTimeSecondsFormula_(timeRange);
      const rankedTimes = `FILTER(${timeSecondsRange},Tryouts!$C$2:$C$${tryoutLastRow}=$C${row},'JV Rankings Data'!$D$2:$D$${tryoutLastRow}="JV",${timeSecondsRange}<>"")`;
      const noTimeRank = `COUNT(${rankedTimes})+1`;
      return `=IF($A${row}="","",IF($D${row}<>"JV","",IF(${timeSeconds}="",${noTimeRank},RANK(${timeSeconds},${rankedTimes},1))))`;
    });
    const displayFormulas = eventHeaders.map((event, eventIndex) => {
      const tryoutColumn = tryoutColumnByEvent.get(event);
      const rankColumn = columnLetter_(rankStartColumn + eventIndex);
      const timeCell = `Tryouts!${tryoutColumn}${row}`;
      const eligibleTime = `${tryoutTimeSecondsFormula_(timeCell)}<>""`;
      return `=IF($D${row}<>"JV","",IF(${eligibleTime},${rankColumn}${row}&" ("&${timeCell}&")",${rankColumn}${row}&" (No Time)"))`;
    });
    const timedEvents = eventHeaders
      .map((event, eventIndex) => {
        const tryoutColumn = tryoutColumnByEvent.get(event);
        return `--(${tryoutTimeSecondsFormula_(`Tryouts!${tryoutColumn}${row}`)}<>"")`;
      })
      .join('+');
    return [
      `=IF(Tryouts!A${row}="","",Tryouts!A${row})`,
      `=IF(A${row}="","",Tryouts!B${row})`,
      `=IF(A${row}="","",Tryouts!C${row})`,
      `=IF(A${row}="","",IFERROR(VLOOKUP(A${row},Swimmers!$A:$E,5,FALSE),""))`,
      ...rankFormulas,
      `=IF($A${row}="","",IF($D${row}<>"JV","",${timedEvents}))`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",AVERAGE(${firstRankColumn}${row}:${lastRankColumn}${row})),"")`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",MIN(${firstRankColumn}${row}:${lastRankColumn}${row})),"")`,
      `=IFERROR(IF(${averageRankColumn}${row}="","",RANK(${averageRankColumn}${row},FILTER($${averageRankColumn}$2:$${averageRankColumn},$C$2:$C=$C${row},$D$2:$D="JV",$${averageRankColumn}$2:$${averageRankColumn}<>""),1)),"")`,
      `=IFERROR(IF(${eventsTimedColumn}${row}=0,"",INDEX(${eventNamesLiteral},MATCH(MIN(${firstRankColumn}${row}:${lastRankColumn}${row}),${firstRankColumn}${row}:${lastRankColumn}${row},0))),"")`,
      ...displayFormulas,
    ];
  });
  data.getRange(2, 1, maxRows, headers.length).setFormulas(formulas);
  data.setFrozenRows(1);
  if (!data.isSheetHidden()) data.hideSheet();

  return {
    overallRankColumn,
    averageRankColumn,
    bestRankColumn,
    bestEventColumn: columnLetter_(rankStartColumn + n + 4),
    displayStartColumn: columnLetter_(rankStartColumn + n + 5),
    displayEndColumn: columnLetter_(rankStartColumn + 2 * n + 4),
    maxRows,
  };
}

// Reserved data rows per gender block on the visible sheet. Generous but
// fixed, so the Male block's array formula never collides with the Female
// block stacked beneath it (same technique as any SORT/FILTER spill layout).
const TRYOUT_RANKINGS_ROWS_PER_BLOCK = 150;

function buildTryoutRankingsView_(spreadsheet, eventHeaders, jvEventHeaders) {
  const view =
    spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankings) ||
    spreadsheet.insertSheet(STREAMLINED_ROSTER.rankings);
  view.getDataRange().breakApart();
  view.clear();
  if (view.getFilter()) view.getFilter().remove();

  const n = eventHeaders.length;
  const columns = 5 + n;
  const source = "'Rankings Data'";
  const overallRankColumn = columnLetter_(7 + n);
  const averageRankColumn = columnLetter_(5 + n);
  const bestRankColumn = columnLetter_(6 + n);
  const bestEventColumn = columnLetter_(8 + n);
  const displayStartColumn = columnLetter_(9 + n);
  const displayEndColumn = columnLetter_(8 + 2 * n);
  const headers = [
    'Rank',
    'Name',
    'Avg Rank',
    'Best Rank',
    'Best Event',
    ...eventHeaders.map(header => `${header} (Rank)`),
  ];

  const maleCount = countTryoutSwimmersByGender_(spreadsheet, 'M');
  const blocks = [
    { gender: 'M', title: 'Male Tryout Rankings', startRow: 1 },
    {
      gender: 'F',
      title: 'Female Tryout Rankings',
      startRow: Math.max(6, maleCount + 5),
    },
  ];

  blocks.forEach(block => {
    const bannerRow = block.startRow;
    const headerRow = block.startRow + 1;
    const dataRow = block.startRow + 2;

    // Split the banner into two merges at the frozen-column boundary (col 2/3).
    // A single merge spanning columns 1..columns would straddle the frozen
    // column line and Sheets refuses to freeze columns through a merged cell.
    view.getRange(bannerRow, 1, 1, 2).merge().setBackground('#1c4587');
    view
      .getRange(bannerRow, 3, 1, columns - 2)
      .merge()
      .setValue(block.title)
      .setBackground('#1c4587')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    view
      .getRange(headerRow, 1, 1, columns)
      .setValues([headers])
      .setBackground('#d9eaf7')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    view.setRowHeight(bannerRow, 28);

    view
      .getRange(dataRow, 1)
      .setFormula(
        `=IFERROR(SORT(FILTER({${source}!$${overallRankColumn}$2:$${overallRankColumn},${source}!$B$2:$B,${source}!$${averageRankColumn}$2:$${averageRankColumn},${source}!$${bestRankColumn}$2:$${bestRankColumn},${source}!$${bestEventColumn}$2:$${bestEventColumn},${source}!$${displayStartColumn}$2:$${displayEndColumn}},${source}!$C$2:$C="${block.gender}",${source}!$B$2:$B<>""),1,TRUE),"")`
      );
    view
      .getRange(dataRow + 14, 1, 1, columns)
      .setBorder(
        null,
        null,
        true,
        null,
        null,
        null,
        '#1c4587',
        SpreadsheetApp.BorderStyle.SOLID_MEDIUM
      );
  });

  formatTryoutRankingsView_(view, columns, n, blocks);
  appendJvTryoutRankingsBlocks_(
    spreadsheet,
    view,
    jvEventHeaders,
    maleCount,
    countTryoutSwimmersByGender_(spreadsheet, 'F')
  );
  applySquadColorsToRankingsView_(view);
}

function appendJvTryoutRankingsBlocks_(
  spreadsheet,
  view,
  eventHeaders,
  varsityMaleCount,
  varsityFemaleCount
) {
  const eventCount = eventHeaders.length;
  const columns = 5 + eventCount;
  const rankStartColumn = 5;
  const averageRankColumn = columnLetter_(rankStartColumn + eventCount + 1);
  const bestRankColumn = columnLetter_(rankStartColumn + eventCount + 2);
  const overallRankColumn = columnLetter_(rankStartColumn + eventCount + 3);
  const bestEventColumn = columnLetter_(rankStartColumn + eventCount + 4);
  const displayStartColumn = columnLetter_(rankStartColumn + eventCount + 5);
  const displayEndColumn = columnLetter_(rankStartColumn + 2 * eventCount + 4);
  const maleCount = countRosterSwimmersByGenderAndLevel_(
    spreadsheet,
    'M',
    'JV'
  );
  const femaleCount = countRosterSwimmersByGenderAndLevel_(
    spreadsheet,
    'F',
    'JV'
  );
  const maleStartRow = varsityMaleCount + varsityFemaleCount + 9;
  const blocks = [
    {
      gender: 'M',
      title: 'Male JV Tryout Rankings',
      startRow: maleStartRow,
      rows: Math.max(15, maleCount),
    },
    {
      gender: 'F',
      title: 'Female JV Tryout Rankings',
      startRow: maleStartRow + Math.max(15, maleCount) + 4,
      rows: Math.max(15, femaleCount),
    },
  ];
  const headers = [
    'Rank',
    'Name',
    'Avg Rank',
    'Best Rank',
    'Best Event',
    ...eventHeaders.map(header => `${header} (Rank)`),
  ];
  const source = "'JV Rankings Data'";

  blocks.forEach(block => {
    const headerRow = block.startRow + 1;
    const dataRow = block.startRow + 2;
    view.getRange(block.startRow, 1, 1, 2).merge().setBackground('#38761d');
    view
      .getRange(block.startRow, 3, 1, columns - 2)
      .merge()
      .setValue(block.title)
      .setBackground('#38761d')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    view
      .getRange(headerRow, 1, 1, columns)
      .setValues([headers])
      .setBackground('#d9ead3')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    view.setRowHeight(block.startRow, 28);
    view
      .getRange(dataRow, 1)
      .setFormula(
        `=IFERROR(SORT(FILTER({${source}!$${overallRankColumn}$2:$${overallRankColumn},${source}!$B$2:$B,${source}!$${averageRankColumn}$2:$${averageRankColumn},${source}!$${bestRankColumn}$2:$${bestRankColumn},${source}!$${bestEventColumn}$2:$${bestEventColumn},${source}!$${displayStartColumn}$2:$${displayEndColumn}},${source}!$C$2:$C="${block.gender}",${source}!$D$2:$D="JV",${source}!$B$2:$B<>""),1,TRUE),"")`
      );

    view
      .getRange(dataRow + 14, 1, 1, columns)
      .setBorder(
        null,
        null,
        true,
        null,
        null,
        null,
        '#38761d',
        SpreadsheetApp.BorderStyle.SOLID_MEDIUM
      );
  });
}
function countTryoutSwimmersByGender_(spreadsheet, gender) {
  const tryouts = spreadsheet.getSheetByName(STREAMLINED_ROSTER.tryouts);
  if (!tryouts || tryouts.getLastRow() < 2) return 0;
  const values = tryouts.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  return values
    .slice(1)
    .filter(
      row => normalizeRosterGender_(row[index['Gender (M/F)']]) === gender
    ).length;
}

function countRosterSwimmersByGenderAndLevel_(spreadsheet, gender, level) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster || roster.getLastRow() < 2) return 0;
  const values = roster.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  return values
    .slice(1)
    .filter(
      row =>
        toBoolean_(row[index.Active]) &&
        normalizeRosterGender_(row[index.Gender]) === gender &&
        normalizeRosterLevel_(row[index.Level]) === level
    ).length;
}

function formatTryoutRankingsView_(view, columns, eventCount, blocks) {
  view.setFrozenColumns(2);
  view.setColumnWidth(1, 60);
  view.setColumnWidth(2, 190);
  view.setColumnWidth(3, 85);
  view.setColumnWidth(4, 85);
  view.setColumnWidth(5, 140);
  for (let column = 6; column <= columns; column++)
    view.setColumnWidth(column, 150);

  // One range per gender block's DATA rows only (excludes each block's own
  // banner/header rows, which would otherwise get caught by the "non-blank"
  // catch-all rule below and have their background overridden).
  const eventRanges = blocks.map(block =>
    view.getRange(
      block.startRow + 2,
      6,
      TRYOUT_RANKINGS_ROWS_PER_BLOCK,
      Math.max(eventCount, 1)
    )
  );

  const rules = [];
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .setRanges(eventRanges)
      .whenFormulaSatisfied('=REGEXMATCH(F3,"No Time")')
      .setBackground('#d9d9d9')
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .setRanges(eventRanges)
      .whenFormulaSatisfied(
        '=IFERROR(VALUE(REGEXEXTRACT(F3,"^\\d+"))<=3,FALSE)'
      )
      .setBackground('#b7e1cd')
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .setRanges(eventRanges)
      .whenFormulaSatisfied(
        '=IFERROR(VALUE(REGEXEXTRACT(F3,"^\\d+"))<=8,FALSE)'
      )
      .setBackground('#fff2cc')
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .setRanges(eventRanges)
      .whenFormulaSatisfied(
        '=IFERROR(VALUE(REGEXEXTRACT(F3,"^\\d+"))<=15,FALSE)'
      )
      .setBackground('#fce5cd')
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .setRanges(eventRanges)
      .whenFormulaSatisfied('=F3<>""')
      .setBackground('#f4cccc')
      .build()
  );
  view.setConditionalFormatRules(rules);
}

function handleRosterEdit_(event) {
  const roster = event.range.getSheet();
  ensureLevelOverrideColumn_(roster);
  const headers = roster
    .getRange(1, 1, 1, roster.getLastColumn())
    .getValues()[0];
  const index = indexHeaders_(headers.map(value => String(value || '').trim()));
  const nameOnlyEdit =
    index.Name !== undefined &&
    event.range.getNumRows() === 1 &&
    event.range.getNumColumns() === 1 &&
    event.range.getColumn() === index.Name + 1 &&
    event.range.getRow() >= 2;
  const oldName = nameOnlyEdit ? String(event.oldValue || '').trim() : '';
  if (
    index['Swimmer ID'] === undefined ||
    index.Active === undefined ||
    event.range.getLastRow() < 2
  )
    return;

  recordManualLevelOverrides_(roster, event.range, index);

  const firstRow = Math.max(2, event.range.getRow());
  const rowCount = event.range.getLastRow() - firstRow + 1;
  const columnCount = STREAMLINED_ROSTER_HEADERS.length;
  const range = roster.getRange(firstRow, 1, rowCount, columnCount);
  const rows = range.getValues();
  let changed = false;

  rows.forEach(row => {
    const name = String(row[index.Name] || '').trim();
    if (!name) return;
    if (!String(row[index['Swimmer ID']] || '').trim()) {
      row[index['Swimmer ID']] = Utilities.getUuid();
      changed = true;
    }
    if (row[index.Active] === '') {
      row[index.Active] = true;
      changed = true;
    }
  });
  if (changed) range.setValues(rows);
  assignBlankActiveSwimmersToJV_(roster.getParent());
  applySquadRowColorsToSheet_(roster);
  syncTryoutsFromRoster_();

  const editedRow = nameOnlyEdit ? rows[0] : null;
  const newName = editedRow ? String(editedRow[index.Name] || '').trim() : '';
  const swimmerId = editedRow
    ? String(editedRow[index['Swimmer ID']] || '').trim()
    : '';
  if (nameOnlyEdit && swimmerId && newName && oldName && oldName !== newName) {
    const renameResult = propagateSwimmerNameChange_(
      roster.getParent(),
      swimmerId,
      oldName,
      newName
    );
    if (typeof refreshRelayNamesFromRoster_ === 'function') {
      renameResult.relay = refreshRelayNamesFromRoster_(roster.getParent(), {
        oldName,
        newName,
        swimmerId,
      });
    }
    console.log('Swimmer name propagation complete:', renameResult);
  } else if (nameOnlyEdit && typeof refreshRelayNamesFromRoster_ === 'function') {
    refreshRelayNamesFromRoster_(roster.getParent(), { swimmerId });
  } else {
    refreshRelayAssignmentsIfConfigured_();
  }
}

function assignBlankActiveSwimmersToJV_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster || roster.getLastRow() < 2) return 0;

  const values = roster.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  if (
    index.Gender === undefined ||
    index.Level === undefined ||
    index.Active === undefined
  ) {
    return 0;
  }

  let assignedCount = 0;
  const levels = values.slice(1).map(row => {
    const hasBlankLevel = !String(row[index.Level] || '').trim();
    const gender = normalizeRosterGender_(row[index.Gender]);
    const isEligible =
      toBoolean_(row[index.Active]) && (gender === 'M' || gender === 'F');
    if (hasBlankLevel && isEligible) {
      assignedCount++;
      return ['JV'];
    }
    return [row[index.Level]];
  });

  if (assignedCount) {
    roster.getRange(2, index.Level + 1, levels.length, 1).setValues(levels);
  }
  return assignedCount;
}

function ensureLevelOverrideColumn_(roster) {
  const headers = roster
    .getRange(1, 1, 1, roster.getLastColumn())
    .getDisplayValues()[0]
    .map(value => String(value || '').trim());
  const existingColumn = headers.indexOf(LEVEL_OVERRIDE_HEADER);
  if (existingColumn !== -1) return { index: existingColumn, created: false };

  const column = headers.length + 1;
  roster
    .getRange(1, column)
    .setValue(LEVEL_OVERRIDE_HEADER)
    .setFontWeight('bold');
  roster.setColumnWidth(column, 130);
  return { index: column - 1, created: true };
}

function recordManualLevelOverrides_(roster, editedRange, index) {
  const levelColumn = index.Level + 1;
  const overrideColumn = index[LEVEL_OVERRIDE_HEADER] + 1;
  const editsLevel =
    editedRange.getColumn() <= levelColumn &&
    editedRange.getLastColumn() >= levelColumn;
  if (!editsLevel || overrideColumn <= 0) return 0;

  const firstRow = Math.max(2, editedRange.getRow());
  const rowCount = editedRange.getLastRow() - firstRow + 1;
  if (rowCount <= 0) return 0;

  const overrides = roster
    .getRange(firstRow, levelColumn, rowCount, 1)
    .getValues()
    .map(([level]) => [normalizeLevelOverride_(level)]);
  roster.getRange(firstRow, overrideColumn, rowCount, 1).setValues(overrides);
  return overrides.filter(([level]) => level).length;
}

function normalizeLevelOverride_(value) {
  const level = normalizeRosterLevel_(value);
  return level === 'Varsity' || level === 'JV' ? level : '';
}

function getActiveRoster_(roster) {
  const values = roster.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  return values
    .slice(1)
    .map(row => ({
      id: String(getCell_(row, index, 'Swimmer ID') || '').trim(),
      name: String(getCell_(row, index, 'Name') || '').trim(),
      gender: normalizeRosterGender_(getCell_(row, index, 'Gender')),
      level: normalizeRosterLevel_(getCell_(row, index, 'Level')),
      active: toBoolean_(getCell_(row, index, 'Active')),
    }))
    .filter(
      swimmer => swimmer.id && swimmer.name && swimmer.gender && swimmer.active
    )
    .sort((left, right) => left.name.localeCompare(right.name));
}

function getExistingTryoutTimes_(tryouts, headers, swimmers) {
  if (tryouts.getLastRow() < 2) return new Map();
  const values = tryouts.getDataRange().getValues();
  const existingHeaders = values[0].map(value => String(value || '').trim());
  const idIndex = existingHeaders.indexOf('Swimmer ID');
  const nameIndex = existingHeaders.indexOf('Name');
  const rosterIdByName = new Map(
    swimmers.map(swimmer => [swimmer.name.toLocaleLowerCase(), swimmer.id])
  );

  const expectedTimeHeaders = headers.slice(3);
  const existingTimeIndexes = expectedTimeHeaders.map(header =>
    existingHeaders.indexOf(header)
  );
  const timesById = new Map();
  values.slice(1).forEach(row => {
    const id =
      idIndex >= 0
        ? String(row[idIndex] || '').trim()
        : rosterIdByName.get(
            String(row[nameIndex] || '')
              .trim()
              .toLocaleLowerCase()
          );
    if (!id) return;
    timesById.set(
      id,
      existingTimeIndexes.map(index => (index >= 0 ? row[index] : ''))
    );
  });
  return timesById;
}

function repairTryoutRosterData() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster) throw new Error('Missing Swimmers sheet.');

  const values = roster.getDataRange().getValues();
  const headers = values[0].map(value => String(value || '').trim());
  const index = indexHeaders_(headers);
  const nameIndex = index.Name;
  const activeIndex = index.Active;
  const notesIndex = index.Notes;
  if (
    nameIndex === undefined ||
    activeIndex === undefined ||
    notesIndex === undefined
  ) {
    throw new Error('Swimmers does not use the streamlined roster columns.');
  }

  values.slice(1).forEach(row => {
    if (normalizeTryoutName_(row[nameIndex]) === "new o'brien") {
      row[nameIndex] = "Emmalyn O'Brien";
    }
  });

  ['Josie Cafferty', "Emmalyn O'Brien"].forEach(name => {
    const matchingRows = values
      .slice(1)
      .filter(
        row =>
          normalizeTryoutName_(row[nameIndex]) === normalizeTryoutName_(name)
      );
    matchingRows.slice(1).forEach(row => {
      row[activeIndex] = false;
      const note = String(row[notesIndex] || '').trim();
      row[notesIndex] = [note, `Inactive duplicate of ${name}.`]
        .filter(Boolean)
        .join(' ');
    });
  });

  roster
    .getRange(2, 1, values.length - 1, headers.length)
    .setValues(values.slice(1));
  syncTryoutsFromRoster_();
  buildLiveTryoutRankings_(spreadsheet);
  const message =
    "Tryout roster repaired. The duplicate Josie Cafferty entry is inactive, and New O'Brien now synchronizes as Emmalyn O'Brien.";
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    console.log(message);
  }
  return { ok: true, message };
}

function normalizeTryoutName_(name) {
  return String(name || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLocaleLowerCase();
}

function tryoutTimeSecondsFormula_(reference) {
  const cleaned = `REGEXREPLACE(TO_TEXT(${reference}),"[^0-9:.]","")`;
  const normalized = `IF(REGEXMATCH(${cleaned},"^:"),"0"&${cleaned},${cleaned})`;
  return `ARRAYFORMULA(IF(${normalized}="","",IFERROR(IF(REGEXMATCH(${normalized},"^\\d+:\\d{1,2}(?:\\.\\d+)?$"),VALUE(REGEXEXTRACT(${normalized},"^\\d+"))*60+VALUE(REGEXEXTRACT(${normalized},":(\\d{1,2}(?:\\.\\d+)?)$")),VALUE(${normalized})),"")))`;
}

function streamlinedTryoutHeaders_() {
  return [
    'Swimmer ID',
    'Name',
    'Gender (M/F)',
    '50 Free',
    '*50 Fly',
    '100 Fly',
    '100 IM',
    '200 IM',
    '*50 Back',
    '100 Back',
    '200 Free',
    '*50 Breast',
    '100 Breast',
    '100 Free',
    '*200F',
    '500 Free',
  ];
}

function formatRoster_(roster, lastRow) {
  // Swimmers is a Google Sheets table. Table columns reject range-level
  // formatting and validation changes, but remain editable by coaches.
  roster.setFrozenRows(1);
  roster.setColumnWidth(1, 240);
  roster.setColumnWidth(2, 190);
  roster.setColumnWidth(7, 330);
  applySquadRowColorsToSheet_(roster);
}

function repairShiftedSwimmerHeaders_() {
  const roster = SpreadsheetApp.getActive().getSheetByName(
    STREAMLINED_ROSTER.roster
  );
  if (!roster || roster.getLastColumn() < STREAMLINED_ROSTER_HEADERS.length)
    return false;

  const headers = roster
    .getRange(1, 1, 1, STREAMLINED_ROSTER_HEADERS.length)
    .getDisplayValues()[0]
    .map(header => String(header || '').trim());
  const expected = STREAMLINED_ROSTER_HEADERS;
  const legacyHeadersOverwroteIds =
    headers.slice(0, 5).join('|') ===
      ['Name', 'Grad Year', 'Gender', 'Level', 'Notes'].join('|') &&
    headers[5] === 'Active' &&
    headers[6] === 'Notes';
  if (legacyHeadersOverwroteIds)
    roster.getRange(1, 1, 1, expected.length).setValues([expected]);

  const movedValidation = moveShiftedSwimmerValidations_(roster);
  if (legacyHeadersOverwroteIds) formatRoster_(roster, roster.getLastRow());
  return legacyHeadersOverwroteIds || movedValidation;
}

function moveShiftedSwimmerValidations_(roster) {
  const rowCount = Math.max(roster.getLastRow() - 1, 0);
  if (!rowCount) return false;

  const oldRules = roster.getRange(2, 2, rowCount, 3).getDataValidations();
  if (!oldRules.some(row => row[0])) return false;

  const nameRange = roster.getRange(2, 2, rowCount, 1);
  const gradYearRange = roster.getRange(2, 3, rowCount, 1);
  const genderRange = roster.getRange(2, 4, rowCount, 1);
  const levelRange = roster.getRange(2, 5, rowCount, 1);
  nameRange.clearDataValidations();
  gradYearRange.setDataValidations(oldRules.map(row => [row[0]]));
  genderRange.setDataValidations(oldRules.map(row => [row[1]]));
  levelRange.setDataValidations(oldRules.map(row => [row[2]]));
  return true;
}

function formatStreamlinedTryouts_(tryouts, lastRow, columns) {
  // Keep the identity columns visible so their order matches the roster schema.
  tryouts.setFrozenRows(1);
  tryouts.showColumns(1, 1);
  tryouts.setColumnWidth(1, 240);
  tryouts.setColumnWidth(2, 190);
  tryouts.setColumnWidth(3, 105);
  for (let column = 4; column <= columns; column++)
    tryouts.setColumnWidth(column, 95);
}

function indexHeaders_(headers) {
  return headers.reduce((index, header, position) => {
    index[header] = position;
    return index;
  }, {});
}

function getCell_(row, index, header) {
  return index[header] === undefined ? '' : row[index[header]];
}

function normalizeRosterGender_(gender) {
  const value = String(gender || '')
    .trim()
    .toUpperCase();
  return value === 'FEMALE' ? 'F' : value === 'MALE' ? 'M' : value;
}

function normalizeRosterLevel_(level) {
  const value = String(level || '')
    .trim()
    .toUpperCase();
  if (value === 'V' || value === 'VARSITY') return 'Varsity';
  if (value === 'JV') return 'JV';
  return 'Unknown';
}

function toBoolean_(value) {
  return (
    value === true ||
    ['TRUE', 'YES', 'Y', '1'].includes(
      String(value || '')
        .trim()
        .toUpperCase()
    )
  );
}

function columnLetter_(column) {
  let result = '';
  let value = column;
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}
