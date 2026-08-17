const SEASON_2026 = {
  attendance: 'Master Attendance',
  attendanceSummary: 'Attendance Summary',
  contactImport: '2026 Contact Import',
  incomingSwimmers: 'Incoming Swimmers 2026',
  roster: 'Swimmers',
  rosterArchivePrefix: '2025 Roster Archive',
  swimmerRefactor: 'Swimmer Refactor',
  tryoutCandidates: 'Tryout Candidates',
  tryouts: 'Tryouts',
};

function prepare2026Tryouts() {
  const ui = SpreadsheetApp.getUi();
  const choice = ui.alert(
    'Prepare 2026 Tryouts',
    'This archives the current Swimmers roster, clears live attendance, and creates fresh contact and tryout sheets. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (choice !== ui.Button.YES) return;

  const spreadsheet = SpreadsheetApp.getActive();
  archiveCurrentRoster_(spreadsheet);
  resetSheet_(spreadsheet, SEASON_2026.attendance, [
    'Date',
    'Name',
    'Present',
    'Excused',
    'Level',
    'Gender',
    'Timestamp',
  ]);
  resetSheet_(spreadsheet, SEASON_2026.contactImport, [
    'Team Status',
    'Grade',
    'Bag Number',
    'Swimmer',
    'Parent First Name',
    'Email 1',
    'Email 2',
    'Swimmer Email',
    'Phone Number',
    'Aktivate Status',
  ]);
  resetSheet_(spreadsheet, SEASON_2026.tryoutCandidates, [
    'Name',
    'Grade',
    'Contact Status',
    'Parent/Guardian',
    'Parent Email 1',
    'Parent Email 2',
    'Swimmer Email',
    'Phone',
    'Registration Status',
    'Gender',
    'Tryout Ready?',
    'Notes',
  ]);
  resetSheet_(spreadsheet, SEASON_2026.incomingSwimmers, [
    'Team Status',
    'Grade',
    'Bag Number',
    'Swimmer',
    'Parent First Name',
    'Email 1',
    'Email 2',
    'Swimmer Email',
    'Phone Number',
    'Aktivate Status',
    'Gender',
    'Notes',
  ]);
  resetSheet_(spreadsheet, SEASON_2026.swimmerRefactor, [
    'Previous Name',
    'Updated Name',
    'Gender (M/F)',
    'Grad Year',
    'Level',
    'Notes',
    'Apply?',
  ]);
  rebuildTryoutsFromSwimmers2026();

  const summary = spreadsheet.getSheetByName(SEASON_2026.attendanceSummary);
  if (summary) summary.clear();

  ui.alert(
    '2026 tryout setup is ready. Returning swimmers were kept, graduating seniors were removed, attendance was cleared, and Tryouts was rebuilt without times. Enter new swimmers on "Incoming Swimmers 2026" and choose Attendance > Import Incoming Swimmers.'
  );
}

function import2026ContactList() {
  const spreadsheet = SpreadsheetApp.getActive();
  const source = spreadsheet.getSheetByName(SEASON_2026.contactImport);
  if (!source) {
    throw new Error('Run "Prepare 2026 Tryouts" before importing contacts.');
  }

  const rows = source.getDataRange().getDisplayValues();
  if (rows.length < 2) {
    SpreadsheetApp.getUi().alert(
      'No contact rows found. Paste the spreadsheet data below the headers in "2026 Contact Import" first.'
    );
    return;
  }

  const candidates = rows
    .slice(1)
    .filter(row => row[3].trim() && row[3].trim() !== 'Swimmer')
    .map(row => [
      row[3].trim(),
      row[1].trim(),
      row[0].trim(),
      row[4].trim(),
      row[5].trim(),
      row[6].trim(),
      row[7].trim(),
      row[8].trim(),
      row[9].trim(),
      '',
      '',
      '',
    ]);

  const target = spreadsheet.getSheetByName(SEASON_2026.tryoutCandidates);
  if (!target) {
    throw new Error(
      'Missing Tryout Candidates sheet. Run "Prepare 2026 Tryouts" first.'
    );
  }

  target
    .getRange(2, 1, Math.max(target.getMaxRows() - 1, 1), 12)
    .clearContent();
  if (candidates.length) {
    target.getRange(2, 1, candidates.length, 12).setValues(candidates);
  }
  target.autoResizeColumns(1, 12);
  target.setFrozenRows(1);
  SpreadsheetApp.getUi().alert(
    `${candidates.length} contacts imported. Complete Gender and Tryout Ready? before using the Tryouts sheet.`
  );
}

function importIncomingSwimmers2026() {
  const spreadsheet = SpreadsheetApp.getActive();
  const intake = spreadsheet.getSheetByName(SEASON_2026.incomingSwimmers);
  if (!intake) {
    throw new Error(
      'Run "Prepare 2026 Tryouts" before importing new swimmers.'
    );
  }

  const rows = intake.getDataRange().getDisplayValues().slice(1);
  const existing = getRosterRowsByName_(spreadsheet);
  let added = 0;
  let updated = 0;
  const missing = [];

  rows.forEach((row, index) => {
    const name = row[3].trim();
    if (!name) return;

    const gender = normalizeGender_(row[10]);
    const level = normalizeLevel_(row[0]);
    if (!gender || !level) {
      missing.push(index + 2);
      return;
    }

    const grade = row[1].trim();
    const gradYear = graduationYearForGrade_(grade);
    const notes = [
      row[11].trim(),
      row[4].trim() ? `Parent/Guardian: ${row[4].trim()}` : '',
      row[5].trim() ? `Email: ${row[5].trim()}` : '',
      row[6].trim() ? `Email 2: ${row[6].trim()}` : '',
      row[7].trim() ? `Swimmer email: ${row[7].trim()}` : '',
      row[8].trim() ? `Phone: ${row[8].trim()}` : '',
      row[9].trim() ? `Aktivate: ${row[9].trim()}` : '',
    ]
      .filter(Boolean)
      .join(' | ');

    const existingRow = existing.get(name.toLocaleLowerCase());
    if (existingRow) {
      existingRow.sheet
        .getRange(existingRow.row, 1, 1, 5)
        .setValues([[name, gradYear, gender, level, notes]]);
      updated++;
    } else {
      const roster = spreadsheet.getSheetByName(SEASON_2026.roster);
      roster
        .getRange(roster.getLastRow() + 1, 1, 1, 5)
        .setValues([[name, gradYear, gender, level, notes]]);
      existing.set(name.toLocaleLowerCase(), {
        sheet: roster,
        row: roster.getLastRow(),
      });
      added++;
    }
    upsertTryoutSwimmer_(spreadsheet, name, gender);
  });

  const message = [
    `${added} swimmer(s) added`,
    `${updated} swimmer(s) updated`,
  ];
  if (missing.length) {
    message.push(
      `Rows ${missing.join(', ')} skipped because Gender or Team Status is missing/invalid`
    );
  }
  SpreadsheetApp.getUi().alert(message.join('. ') + '.');
}

function rebuildTryoutsFromSwimmers2026() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(SEASON_2026.roster);
  if (!roster) throw new Error('Missing Swimmers sheet.');

  const swimmers = roster
    .getDataRange()
    .getValues()
    .slice(1)
    .map(row => [String(row[0] || '').trim(), normalizeGender_(row[2])])
    .filter(row => row[0] && row[1])
    .sort((left, right) =>
      left[1] === right[1]
        ? left[0].localeCompare(right[0])
        : left[1].localeCompare(right[1])
    );

  const headers = tryoutHeaders_();
  const tryouts = resetSheet_(spreadsheet, SEASON_2026.tryouts, headers);
  if (swimmers.length) {
    const rows = swimmers.map(swimmer => [
      swimmer[0],
      swimmer[1],
      ...Array(headers.length - 2).fill(''),
    ]);
    tryouts.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
  formatTryoutsSheet_(tryouts, headers.length);
  SpreadsheetApp.getUi().alert(
    `Tryouts rebuilt with ${swimmers.length} swimmer(s) and no times.`
  );
}

function applySwimmerRefactor2026() {
  const spreadsheet = SpreadsheetApp.getActive();
  const refactor = spreadsheet.getSheetByName(SEASON_2026.swimmerRefactor);
  if (!refactor) throw new Error('Missing Swimmer Refactor sheet.');

  const changes = refactor
    .getDataRange()
    .getDisplayValues()
    .slice(1)
    .map((row, index) => ({ row, rowNumber: index + 2 }))
    .filter(item => isTruthy_(item.row[6]) && item.row[0].trim());
  if (!changes.length) {
    SpreadsheetApp.getUi().alert(
      'No refactor rows are marked Apply?. Edit Swimmers directly for simple corrections, or add a checked mapping here when an old name must be replaced elsewhere.'
    );
    return;
  }

  const issues = [];
  changes.forEach(change => {
    const [previousName, updatedName, gender, gradYear, level, notes] =
      change.row;
    const newName = updatedName.trim() || previousName.trim();
    const normalizedGender = gender.trim() ? normalizeGender_(gender) : '';
    if (gender.trim() && !normalizedGender) {
      issues.push(`Row ${change.rowNumber}: Gender must be M or F.`);
      return;
    }
    updateRosterSwimmer_(
      spreadsheet,
      previousName.trim(),
      newName,
      normalizedGender,
      gradYear.trim(),
      normalizeLevel_(level) || level.trim(),
      notes.trim(),
      issues,
      change.rowNumber
    );
    replaceSwimmerReference_(
      spreadsheet,
      SEASON_2026.attendance,
      'Name',
      previousName,
      newName,
      normalizedGender
    );
    replaceSwimmerReference_(
      spreadsheet,
      SEASON_2026.tryouts,
      'Name',
      previousName,
      newName,
      normalizedGender
    );
    replaceSwimmerReference_(
      spreadsheet,
      'Results',
      'Swimmer',
      previousName,
      newName,
      ''
    );
    replaceSwimmerReference_(
      spreadsheet,
      SEASON_2026.tryoutCandidates,
      'Name',
      previousName,
      newName,
      normalizedGender
    );
    replaceSwimmerReference_(
      spreadsheet,
      SEASON_2026.incomingSwimmers,
      'Swimmer',
      previousName,
      newName,
      normalizedGender
    );
  });

  if (issues.length) {
    SpreadsheetApp.getUi().alert(
      `Refactor completed with issues:\n${issues.join('\n')}`
    );
  } else {
    SpreadsheetApp.getUi().alert(
      'Swimmer refactor complete. Swimmers, attendance, tryouts, results, and 2026 intake records are synchronized.'
    );
  }
}

function archiveCurrentRoster_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(SEASON_2026.roster);
  if (!roster || roster.getLastRow() < 2) return;

  const archiveName = `${SEASON_2026.rosterArchivePrefix} ${Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd HHmmss'
  )}`;
  roster.copyTo(spreadsheet).setName(archiveName);

  const rows = roster.getDataRange().getValues();
  const returningRows = rows
    .slice(1)
    .filter(row => isReturningSwimmer_(row[1]));
  resetSheet_(spreadsheet, SEASON_2026.roster, rows[0].slice(0, 5));
  if (returningRows.length) {
    roster.getRange(2, 1, returningRows.length, 5).setValues(returningRows);
  }
}

function getRosterRowsByName_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(SEASON_2026.roster);
  const rows = roster.getDataRange().getValues();
  const byName = new Map();
  rows.slice(1).forEach((row, index) => {
    const name = String(row[0] || '').trim();
    if (name)
      byName.set(name.toLocaleLowerCase(), { sheet: roster, row: index + 2 });
  });
  return byName;
}

function isReturningSwimmer_(gradYear) {
  const numericYear = Number(gradYear);
  return !Number.isFinite(numericYear) || numericYear > 2026;
}

function normalizeGender_(gender) {
  const value = String(gender || '')
    .trim()
    .toUpperCase();
  if (value === 'M' || value === 'MALE') return 'M';
  if (value === 'F' || value === 'FEMALE') return 'F';
  return '';
}

function normalizeLevel_(level) {
  const value = String(level || '')
    .trim()
    .toUpperCase();
  if (value === 'V' || value === 'VARSITY') return 'Varsity';
  if (value === 'JV') return 'JV';
  return '';
}

function graduationYearForGrade_(grade) {
  const offsets = { FR: 4, SO: 3, JR: 2, SR: 1 };
  const offset =
    offsets[
      String(grade || '')
        .trim()
        .toUpperCase()
    ];
  return offset ? 2026 + offset : '';
}

function tryoutHeaders_() {
  return [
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

function formatTryoutsSheet_(sheet, columnCount) {
  sheet
    .getRange(1, 1, 1, columnCount)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet
    .getRange(1, 1, Math.max(sheet.getLastRow(), 2), columnCount)
    .createFilter();
  sheet.setColumnWidth(1, 190);
  sheet.setColumnWidth(2, 105);
  for (let column = 3; column <= columnCount; column++)
    sheet.setColumnWidth(column, 95);
}

function upsertTryoutSwimmer_(spreadsheet, name, gender) {
  const tryouts = spreadsheet.getSheetByName(SEASON_2026.tryouts);
  if (!tryouts) return;
  const rows = tryouts.getDataRange().getValues();
  const index = rows.findIndex(
    row =>
      String(row[0] || '')
        .trim()
        .toLocaleLowerCase() === name.toLocaleLowerCase()
  );
  if (index >= 1) {
    tryouts.getRange(index + 1, 2).setValue(gender);
    return;
  }
  tryouts
    .getRange(tryouts.getLastRow() + 1, 1, 1, tryoutHeaders_().length)
    .setValues([
      [name, gender, ...Array(tryoutHeaders_().length - 2).fill('')],
    ]);
}

function updateRosterSwimmer_(
  spreadsheet,
  previousName,
  updatedName,
  gender,
  gradYear,
  level,
  notes,
  issues,
  refactorRow
) {
  const roster = spreadsheet.getSheetByName(SEASON_2026.roster);
  const rows = roster.getDataRange().getValues();
  const rowIndex = rows.findIndex(
    row =>
      String(row[0] || '')
        .trim()
        .toLocaleLowerCase() === previousName.toLocaleLowerCase()
  );
  if (rowIndex < 1) {
    issues.push(
      `Row ${refactorRow}: "${previousName}" was not found on Swimmers.`
    );
    return;
  }
  const existing = rows[rowIndex];
  roster
    .getRange(rowIndex + 1, 1, 1, 5)
    .setValues([
      [
        updatedName,
        gradYear || existing[1],
        gender || existing[2],
        level || existing[3],
        notes || existing[4],
      ],
    ]);
}

function replaceSwimmerReference_(
  spreadsheet,
  sheetName,
  nameHeader,
  previousName,
  updatedName,
  gender
) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return;
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(header => String(header || '').trim());
  const nameColumn = headers.indexOf(nameHeader);
  const genderColumn = headers.findIndex(
    header => header === 'Gender' || header === 'Gender (M/F)'
  );
  if (nameColumn < 0) return;
  values.slice(1).forEach((row, index) => {
    if (
      String(row[nameColumn] || '')
        .trim()
        .toLocaleLowerCase() !== previousName.trim().toLocaleLowerCase()
    )
      return;
    sheet.getRange(index + 2, nameColumn + 1).setValue(updatedName);
    if (gender && genderColumn >= 0)
      sheet.getRange(index + 2, genderColumn + 1).setValue(gender);
  });
}

function isTruthy_(value) {
  return ['TRUE', 'YES', 'Y', '1', 'X'].includes(
    String(value || '')
      .trim()
      .toUpperCase()
  );
}

function resetSheet_(spreadsheet, name, headers) {
  const sheet =
    spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}
