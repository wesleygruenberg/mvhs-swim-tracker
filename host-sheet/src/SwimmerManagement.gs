const SWIMMER_MGMT = {
  roster: 'Swimmers',
  attendance: 'Master Attendance',
  tryouts: 'Tryouts',
  results: 'Results',
  personalRecords: 'Personal Records',
};

// Adding a swimmer is already simple: type a Name in a new row on Swimmers
// and handleRosterEdit_ (StreamlinedRoster.gs) auto-fills a Swimmer ID and
// Active = true. Removing needs more care: a swimmer with any history
// (attendance, tryout times, results, PRs) must be retired, not deleted,
// so those records never point at a vanished ID/name.
function removeSwimmer() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(SWIMMER_MGMT.roster);
  if (!roster) {
    ui.alert('Missing Swimmers sheet.');
    return;
  }

  const response = ui.prompt(
    'Remove Swimmer',
    "Enter the swimmer's Name or Swimmer ID:",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const query = response.getResponseText().trim();
  if (!query) return;

  const found = findSwimmerRowByIdOrName_(roster, query);
  if (!found) {
    ui.alert(`No swimmer found matching "${query}".`);
    return;
  }
  if (found.ambiguous) {
    ui.alert(
      `Multiple swimmers are named "${query}". Use their Swimmer ID instead:\n\n` +
        found.matches.map(match => `${match.name} — ${match.id}`).join('\n')
    );
    return;
  }

  const summary = swimmerDataSummary_(spreadsheet, found);
  const hasData =
    summary.attendance > 0 ||
    summary.tryoutTimes ||
    summary.results > 0 ||
    summary.personalRecords > 0;

  if (hasData) {
    const details = [
      summary.attendance > 0 ? `${summary.attendance} attendance record(s)` : null,
      summary.tryoutTimes ? 'recorded tryout time(s)' : null,
      summary.results > 0 ? `${summary.results} Results row(s)` : null,
      summary.personalRecords > 0 ? 'a Personal Records entry' : null,
    ]
      .filter(Boolean)
      .join(', ');
    const choice = ui.alert(
      'Cannot Delete — Has Data',
      `${found.name} (${found.id}) has ${details}. Deleting would orphan that history.\n\n` +
        'Retire them instead? They will disappear from Attendance, Tryouts, and Relay Assignments, but their history stays intact. Uncheck their "Active" box later to bring them back.',
      ui.ButtonSet.YES_NO
    );
    if (choice !== ui.Button.YES) return;
    roster.getRange(found.rowNumber, found.index.Active + 1).setValue(false);
    syncTryoutsFromRoster_();
    refreshRelayAssignmentsIfConfigured_();
    ui.alert(`${found.name} has been retired.`);
    return;
  }

  const confirm = ui.alert(
    'Remove Swimmer',
    `${found.name} (${found.id}) has no attendance, tryout times, results, or PR history. Delete them from Swimmers permanently?`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;
  roster.deleteRow(found.rowNumber);
  syncTryoutsFromRoster_();
  refreshRelayAssignmentsIfConfigured_();
  ui.alert(`${found.name} has been removed.`);
}

// Escape hatch for a swimmer who needs to be fully purged (duplicate entry,
// entered by mistake, etc.) regardless of history. Requires the exact
// Swimmer ID plus typing their name to confirm, since this is irreversible.
function nukeSwimmerById() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(SWIMMER_MGMT.roster);
  if (!roster) {
    ui.alert('Missing Swimmers sheet.');
    return;
  }

  const idResponse = ui.prompt(
    'Danger Zone — Permanently Delete Swimmer',
    'Enter the exact Swimmer ID to permanently purge. This cannot be undone.',
    ui.ButtonSet.OK_CANCEL
  );
  if (idResponse.getSelectedButton() !== ui.Button.OK) return;
  const id = idResponse.getResponseText().trim();
  if (!id) return;

  const found = findSwimmerRowByIdOrName_(roster, id);
  if (!found || found.ambiguous || found.id !== id) {
    ui.alert(`No swimmer found with Swimmer ID "${id}".`);
    return;
  }

  const rosterValues = roster.getDataRange().getValues();
  const rosterIndex = indexHeaders_(
    rosterValues[0].map(value => String(value || '').trim())
  );
  const sameNameCount = rosterValues
    .slice(1)
    .filter(
      row =>
        String(row[rosterIndex.Name] || '')
          .trim()
          .toLowerCase() === found.name.toLowerCase() &&
        String(row[rosterIndex['Swimmer ID']] || '').trim() !== found.id
    ).length;

  const summary = swimmerDataSummary_(spreadsheet, found);
  const lines = [
    'Swimmers: 1 row',
    `Master Attendance: ${summary.attendance} row(s)`,
    `Tryouts: ${summary.tryoutTimes ? 'recorded time(s) will be cleared' : 'no recorded times'}`,
    `Results: ${summary.results} row(s) (matched by name)`,
    `Personal Records: ${summary.personalRecords ? '1 entry (matched by name)' : 'none'}`,
    'Relay Assignments: any leg referencing this swimmer will be cleared',
  ];
  if (sameNameCount > 0) {
    lines.push(
      `\n⚠ WARNING: ${sameNameCount} other active swimmer(s) share the exact name "${found.name}". Results and Personal Records are matched by name only — this purge may also remove their history.`
    );
  }

  ui.alert(
    'Confirm Permanent Deletion',
    `About to permanently delete:\n\n${lines.join('\n')}`,
    ui.ButtonSet.OK
  );

  const confirmResponse = ui.prompt(
    "Type the swimmer's exact name to confirm",
    `To permanently delete ${found.name} (${found.id}), type their name exactly:`,
    ui.ButtonSet.OK_CANCEL
  );
  if (confirmResponse.getSelectedButton() !== ui.Button.OK) return;
  if (confirmResponse.getResponseText().trim() !== found.name) {
    ui.alert('Name did not match. Deletion cancelled.');
    return;
  }

  nukeSwimmerEverywhere_(spreadsheet, found);
  ui.alert(`${found.name} (${found.id}) has been permanently deleted.`);
}

function nukeSwimmerEverywhere_(spreadsheet, swimmer) {
  const roster = spreadsheet.getSheetByName(SWIMMER_MGMT.roster);
  roster.deleteRow(swimmer.rowNumber);

  swimmerMgmtDeleteRowsById_(
    spreadsheet.getSheetByName(SWIMMER_MGMT.attendance),
    swimmer.id
  );
  swimmerMgmtDeleteRowsByName_(
    spreadsheet.getSheetByName(SWIMMER_MGMT.results),
    swimmer.name
  );
  swimmerMgmtDeleteRowsByIdOrName_(
    spreadsheet.getSheetByName(SWIMMER_MGMT.personalRecords),
    swimmer.id,
    swimmer.name
  );

  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (assignments) swimmerMgmtClearRelayLegReferences_(assignments, swimmer.id);

  syncTryoutsFromRoster_();
  buildRosterViews_(spreadsheet);
  refreshRelayAssignmentsIfConfigured_();
}

function findSwimmerRowByIdOrName_(roster, query) {
  const values = roster.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  const idCol = index['Swimmer ID'];
  const nameCol = index['Name'];
  const trimmedQuery = String(query || '').trim();
  const matches = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const id = idCol !== undefined ? String(row[idCol] || '').trim() : '';
    const name = nameCol !== undefined ? String(row[nameCol] || '').trim() : '';
    if (id && id === trimmedQuery) {
      return { rowNumber: i + 1, id, name, index };
    }
    if (name && name.toLowerCase() === trimmedQuery.toLowerCase()) {
      matches.push({ rowNumber: i + 1, id, name, index });
    }
  }
  if (matches.length === 1) return matches[0];
  if (matches.length > 1) return { ambiguous: true, matches };
  return null;
}

function swimmerDataSummary_(spreadsheet, swimmer) {
  const summary = {
    attendance: 0,
    tryoutTimes: false,
    results: 0,
    personalRecords: 0,
  };

  const attendance = spreadsheet.getSheetByName(SWIMMER_MGMT.attendance);
  if (attendance && attendance.getLastRow() > 1) {
    const headerValues = attendance
      .getRange(1, 1, 1, attendance.getLastColumn())
      .getValues()[0]
      .map(value => String(value || '').trim());
    const index = indexHeaders_(headerValues);
    const idCol = index['Swimmer ID'];
    if (idCol !== undefined) {
      const values = attendance
        .getRange(2, 1, attendance.getLastRow() - 1, attendance.getLastColumn())
        .getValues();
      summary.attendance = values.filter(
        row => String(row[idCol] || '').trim() === swimmer.id
      ).length;
    }
  }

  const tryouts = spreadsheet.getSheetByName(SWIMMER_MGMT.tryouts);
  if (tryouts && tryouts.getLastRow() > 1) {
    const headerValues = tryouts
      .getRange(1, 1, 1, tryouts.getLastColumn())
      .getValues()[0]
      .map(value => String(value || '').trim());
    const index = indexHeaders_(headerValues);
    const idCol = index['Swimmer ID'];
    if (idCol !== undefined) {
      const skipCols = new Set(
        [idCol, index['Name'], index['Gender (M/F)'], index['Gender']].filter(
          value => value !== undefined
        )
      );
      const row = tryouts
        .getRange(2, 1, tryouts.getLastRow() - 1, tryouts.getLastColumn())
        .getValues()
        .find(candidate => String(candidate[idCol] || '').trim() === swimmer.id);
      if (row) {
        summary.tryoutTimes = row.some(
          (value, colIndex) =>
            !skipCols.has(colIndex) && String(value || '').trim() !== ''
        );
      }
    }
  }

  const results = spreadsheet.getSheetByName(SWIMMER_MGMT.results);
  if (results && results.getLastRow() > 1) {
    const nameCol = swimmerMgmtFindColumn_(results, [
      'Swimmer',
      'Name',
      'Swimmer Name',
    ]);
    if (nameCol !== -1) {
      const values = results
        .getRange(2, 1, results.getLastRow() - 1, results.getLastColumn())
        .getValues();
      summary.results = values.filter(
        row =>
          String(row[nameCol] || '')
            .trim()
            .toLowerCase() === swimmer.name.toLowerCase()
      ).length;
    }
  }

  const pr = spreadsheet.getSheetByName(SWIMMER_MGMT.personalRecords);
  if (pr && pr.getLastRow() > 1) {
    const headerValues = pr
      .getRange(1, 1, 1, pr.getLastColumn())
      .getValues()[0]
      .map(value => String(value || '').trim());
    const index = indexHeaders_(headerValues);
    const idCol = index['Swimmer ID'];
    const nameCol =
      index['Name'] !== undefined
        ? index['Name']
        : swimmerMgmtFindColumn_(pr, ['Name']);
    const skipCols = new Set(
      [idCol, nameCol, index['Gender'], index['Gender (M/F)']].filter(
        value => value !== undefined && value !== -1
      )
    );
    const rows = pr
      .getRange(2, 1, pr.getLastRow() - 1, pr.getLastColumn())
      .getValues();
    const row =
      idCol !== undefined
        ? rows.find(
            candidate => String(candidate[idCol] || '').trim() === swimmer.id
          )
        : nameCol !== -1
          ? rows.find(
              candidate =>
                String(candidate[nameCol] || '')
                  .trim()
                  .toLowerCase() === swimmer.name.toLowerCase()
            )
          : null;
    if (row) {
      summary.personalRecords = row.some(
        (value, colIndex) =>
          !skipCols.has(colIndex) && String(value || '').trim() !== ''
      )
        ? 1
        : 0;
    }
  }

  return summary;
}

function swimmerMgmtFindColumn_(sheet, candidateHeaders) {
  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0]
    .map(value => String(value || '').trim().toLowerCase());
  for (const candidate of candidateHeaders) {
    const index = headers.indexOf(candidate.toLowerCase());
    if (index !== -1) return index;
  }
  return -1;
}

function propagateSwimmerNameChange_(spreadsheet, swimmerId, oldName, newName) {
  const result = {
    attendance: 0,
    results: 0,
    personalRecords: 0,
    refreshedViews: [],
    ambiguousSheets: [],
  };
  const id = String(swimmerId || '').trim();
  const previous = String(oldName || '').trim();
  const current = String(newName || '').trim();
  if (!id || !previous || !current || previous === current) return result;

  const roster = spreadsheet.getSheetByName(SWIMMER_MGMT.roster);
  const rosterNameColumn = roster
    ? swimmerMgmtFindColumn_(roster, ['Name'])
    : -1;
  const rosterIdColumn = roster
    ? swimmerMgmtFindColumn_(roster, ['Swimmer ID', 'SwimmerID', 'ID'])
    : -1;
  let ambiguous = false;
  if (roster && roster.getLastRow() > 1 && rosterNameColumn !== -1) {
    const rosterValues = roster
      .getRange(2, 1, roster.getLastRow() - 1, roster.getLastColumn())
      .getValues();
    const previousKey = previous.toLocaleLowerCase();
    ambiguous = rosterValues.some(
      row =>
        String(row[rosterNameColumn] || '')
          .trim()
          .toLocaleLowerCase() === previousKey &&
        (rosterIdColumn === -1 || String(row[rosterIdColumn] || '').trim() !== id)
    );
  }

  result.attendance = swimmerMgmtUpdateNameReferences_(
    spreadsheet.getSheetByName(SWIMMER_MGMT.attendance),
    id,
    previous,
    current,
    !ambiguous
  );

  ['Results', 'Personal Records'].forEach(sheetName => {
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (ambiguous && sheet) {
      const nameColumn = swimmerMgmtFindColumn_(sheet, [
        'Swimmer',
        'Name',
        'Swimmer Name',
      ]);
      if (nameColumn !== -1) result.ambiguousSheets.push(sheetName);
      return;
    }
    const updated = swimmerMgmtUpdateNameReferences_(
      sheet,
      id,
      previous,
      current,
      true
    );
    if (sheetName === 'Results') result.results = updated;
    else result.personalRecords = updated;
  });

  if (
    typeof PR_PAGE_SHEET !== 'undefined' &&
    spreadsheet.getSheetByName(PR_PAGE_SHEET) &&
    typeof prPagePrepareSheet_ === 'function' &&
    typeof prPageRefresh_ === 'function'
  ) {
    const page = prPagePrepareSheet_(spreadsheet);
    prPageRefresh_(spreadsheet, page);
    result.refreshedViews.push(PR_PAGE_SHEET);
  }

  if (
    spreadsheet.getSheetByName('Roster Announcement') &&
    typeof refreshRosterAnnouncementFromSwimmers_ === 'function'
  ) {
    refreshRosterAnnouncementFromSwimmers_(
      spreadsheet,
      roster.getDataRange().getValues()
    );
    result.refreshedViews.push('Roster Announcement');
  }

  if (
    (spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankings) ||
      spreadsheet.getSheetByName(STREAMLINED_ROSTER.rankingsData)) &&
    typeof buildLiveTryoutRankings_ === 'function'
  ) {
    buildLiveTryoutRankings_(spreadsheet);
    result.refreshedViews.push('Tryout Rankings');
  }

  if (typeof setupValidations === 'function') {
    try {
      setupValidations();
      result.refreshedViews.push('Swimmer dropdowns');
    } catch (error) {
      console.error('Swimmer dropdown refresh skipped:', error);
    }
  }

  return result;
}

function swimmerMgmtUpdateNameReferences_(
  sheet,
  swimmerId,
  oldName,
  newName,
  allowNameFallback
) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const nameColumn = swimmerMgmtFindColumn_(sheet, [
    'Swimmer',
    'Name',
    'Swimmer Name',
  ]);
  if (nameColumn === -1) return 0;
  const idColumn = swimmerMgmtFindColumn_(sheet, [
    'Swimmer ID',
    'SwimmerID',
    'ID',
  ]);
  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  const oldKey = String(oldName || '').trim().toLocaleLowerCase();
  let updated = 0;
  values.forEach(row => {
    const matches =
      idColumn !== -1
        ? String(row[idColumn] || '').trim() === swimmerId
        : allowNameFallback &&
          String(row[nameColumn] || '').trim().toLocaleLowerCase() === oldKey;
    if (!matches || String(row[nameColumn] || '').trim() === newName) return;
    row[nameColumn] = newName;
    updated++;
  });
  if (updated) {
    sheet
      .getRange(2, 1, values.length, sheet.getLastColumn())
      .setValues(values);
  }
  return updated;
}

function swimmerMgmtDeleteRowsById_(sheet, id) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const headerValues = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0]
    .map(value => String(value || '').trim());
  const index = indexHeaders_(headerValues);
  const idCol = index['Swimmer ID'];
  if (idCol === undefined) return;
  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (String(values[i][idCol] || '').trim() === id) sheet.deleteRow(i + 2);
  }
}

function swimmerMgmtDeleteRowsByName_(sheet, name) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const nameCol = swimmerMgmtFindColumn_(sheet, [
    'Swimmer',
    'Name',
    'Swimmer Name',
  ]);
  if (nameCol === -1) return;
  const values = sheet
    .getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
    .getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (
      String(values[i][nameCol] || '')
        .trim()
        .toLowerCase() === name.toLowerCase()
    )
      sheet.deleteRow(i + 2);
  }
}

function swimmerMgmtDeleteRowsByIdOrName_(sheet, id, name) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const headerValues = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0]
    .map(value => String(value || '').trim());
  const index = indexHeaders_(headerValues);
  if (index['Swimmer ID'] !== undefined) {
    swimmerMgmtDeleteRowsById_(sheet, id);
  } else {
    swimmerMgmtDeleteRowsByName_(sheet, name);
  }
}

function swimmerMgmtClearRelayLegReferences_(sheet, id) {
  if (sheet.getLastRow() < 2) return;
  const numRows = sheet.getLastRow() - 1;
  const range = sheet.getRange(
    2,
    1,
    numRows,
    RELAY_V1_ASSIGNMENT_HEADERS.length
  );
  const rows = range.getValues();
  let changed = false;
  rows.forEach(row => {
    RELAY_V1_LEG_ID_COLS_0.forEach((idCol, legIndex) => {
      if (String(row[idCol] || '').trim() === id) {
        row[idCol] = '';
        row[RELAY_V1_LEG_NAME_COLS_0[legIndex]] = '';
        row[RELAY_V1_LEG_TIME_COLS_0[legIndex]] = '';
        changed = true;
      }
    });
  });
  if (changed) {
    range.setValues(rows);
    relayV1RefreshAssignmentsSheet_(sheet.getParent(), sheet);
  }
}
