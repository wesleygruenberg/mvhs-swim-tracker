const SQUAD_COLOR_RULE_TAG = 'MVHS_SQUAD_COLOR';
const SQUAD_COLOR_PALETTE = [
  { level: 'Varsity', gender: 'M', color: '#9fc5e8', tag: 'VARSITY_M' },
  { level: 'Varsity', gender: 'F', color: '#f4cccc', tag: 'VARSITY_F' },
  { level: 'JV', gender: 'M', color: '#d9eaf7', tag: 'JV_M' },
  { level: 'JV', gender: 'F', color: '#fce4ec', tag: 'JV_F' },
];

function applySquadColorCoding() {
  const result = applySquadColorCoding_(SpreadsheetApp.getActive());
  const message = `Squad colors refreshed on ${result.sheetCount} sheet(s). Blue shades are M; rose shades are F; darker shades are Varsity.`;
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (error) {
    console.log(message);
  }
  return result;
}

function applySquadColorCoding_(spreadsheet) {
  let sheetCount = 0;
  spreadsheet.getSheets().forEach(sheet => {
    if (sheet.isSheetHidden()) return;
    if (applySquadRowColorsToSheet_(sheet)) sheetCount++;
  });

  const tryouts = spreadsheet.getSheetByName('Tryouts');
  const roster = spreadsheet.getSheetByName('Swimmers');
  if (tryouts && roster && !tryouts.isSheetHidden()) {
    applySquadColorsToTryouts_(tryouts, getActiveRoster_(roster));
    sheetCount++;
  }
  sheetCount += applySquadColorsToSectionedViews_(spreadsheet);
  return { ok: true, sheetCount };
}

function ensureSquadColorCoding_(spreadsheet) {
  let sheetCount = 0;
  spreadsheet.getSheets().forEach(sheet => {
    if (sheet.isSheetHidden() || !squadColorFindHeader_(sheet)) return;
    if (squadColorHasManagedRule_(sheet)) return;
    if (applySquadRowColorsToSheet_(sheet)) sheetCount++;
  });

  const tryouts = spreadsheet.getSheetByName('Tryouts');
  const roster = spreadsheet.getSheetByName('Swimmers');
  if (tryouts && roster && !tryouts.isSheetHidden()) {
    applySquadColorsToTryouts_(tryouts, getActiveRoster_(roster));
    sheetCount++;
  }
  sheetCount += applySquadColorsToSectionedViews_(spreadsheet);
  return { ok: true, sheetCount };
}

function applySquadColorsToSectionedViews_(spreadsheet) {
  let sheetCount = 0;
  const rankings = spreadsheet.getSheetByName('Tryout Rankings');
  if (rankings && !rankings.isSheetHidden()) {
    if (applySquadColorsToRankingsView_(rankings)) sheetCount++;
  }
  const announcement = spreadsheet.getSheetByName('Roster Announcement');
  if (announcement && !announcement.isSheetHidden()) {
    if (applySquadColorsToRosterAnnouncement_(announcement)) sheetCount++;
  }
  return sheetCount;
}

function applySquadColorsToRankingsView_(sheet) {
  if (sheet.getLastRow() < 3) return false;
  const values = sheet.getDataRange().getDisplayValues();
  const squadOrder = [
    { color: squadColorFor_('Varsity', 'M') },
    { color: squadColorFor_('Varsity', 'F') },
    { color: squadColorFor_('JV', 'M') },
    { color: squadColorFor_('JV', 'F') },
  ];
  const blocks = values
    .map((row, index) => ({ row: index + 1, values: row }))
    .filter(
      block =>
        block.values[0] === 'Rank' &&
        block.values[1] === 'Name' &&
        block.values[2] === 'Avg Rank'
    )
    .slice(0, squadOrder.length)
    .map((block, index) => ({ ...block, squad: squadOrder[index] }));
  if (!blocks.length) return false;

  blocks.forEach((block, index) => {
    const nextBannerRow =
      index + 1 < blocks.length
        ? blocks[index + 1].row - 1
        : sheet.getLastRow() + 1;
    const firstDataRow = block.row + 1;
    const rowCount = Math.max(1, Math.min(nextBannerRow - firstDataRow, 150));
    sheet
      .getRange(firstDataRow, 1, rowCount, 5)
      .setBackground(block.squad.color);
  });
  return true;
}

function squadColorForRankingTitle_(title) {
  const value = String(title || '').toUpperCase();
  if (value.includes('FEMALE JV TRYOUT RANKINGS'))
    return { color: squadColorFor_('JV', 'F') };
  if (value.includes('FEMALE TRYOUT RANKINGS'))
    return { color: squadColorFor_('Varsity', 'F') };
  if (value.includes('MALE JV TRYOUT RANKINGS'))
    return { color: squadColorFor_('JV', 'M') };
  if (value.includes('MALE TRYOUT RANKINGS'))
    return { color: squadColorFor_('Varsity', 'M') };
  return null;
}

function applySquadColorsToRosterAnnouncement_(sheet) {
  if (sheet.getLastRow() < 2 || sheet.getLastColumn() < 4) return false;
  const headers = sheet.getRange(1, 1, 1, 4).getDisplayValues()[0];
  const colors = headers.map(header => {
    const value = String(header || '').toUpperCase();
    if (value === 'VARSITY MEN') return squadColorFor_('Varsity', 'M');
    if (value === 'VARSITY WOMEN') return squadColorFor_('Varsity', 'F');
    if (value === 'JV MEN') return squadColorFor_('JV', 'M');
    if (value === 'JV WOMEN') return squadColorFor_('JV', 'F');
    return '#ffffff';
  });
  if (colors.every(color => color === '#ffffff')) return false;

  sheet.getRange(1, 1, 1, 4).setBackgrounds([colors]).setFontColor('#1f1f1f');
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  const dataRowCount = values.findIndex(row =>
    row.every(value => value === '')
  );
  const rowCount = dataRowCount === -1 ? values.length : dataRowCount;
  if (rowCount) {
    sheet
      .getRange(2, 1, rowCount, 4)
      .setBackgrounds(Array.from({ length: rowCount }, () => colors));
  }
  return true;
}

function applySquadRowColorsToSheet_(sheet) {
  const header = squadColorFindHeader_(sheet);
  if (!header) return false;

  const lastColumn = sheet.getLastColumn();
  const firstDataRow = header.row + 1;
  const rowCount = Math.max(sheet.getMaxRows() - header.row, 1);
  const excludedColumns = squadColorExcludedColumns_(header.values);
  const ranges = squadColorDataRanges_(
    sheet,
    firstDataRow,
    rowCount,
    lastColumn,
    excludedColumns
  );
  if (!ranges.length) return false;

  const rules = sheet
    .getConditionalFormatRules()
    .filter(rule => !squadColorIsManagedRule_(rule));
  const managedRules = SQUAD_COLOR_PALETTE.map(entry =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(
        squadColorFormula_(
          header.levelColumn,
          header.genderColumn,
          firstDataRow,
          entry
        )
      )
      .setBackground(entry.color)
      .setRanges(ranges)
      .build()
  );
  sheet.setConditionalFormatRules(rules.concat(managedRules));
  return true;
}

function applySquadColorsToTryouts_(tryouts, swimmers) {
  const rowCount = Math.max(tryouts.getLastRow() - 1, 0);
  if (!rowCount) return;
  const columnCount = tryouts.getLastColumn();
  const colorById = new Map(
    swimmers.map(swimmer => [
      swimmer.id,
      squadColorFor_(swimmer.level, swimmer.gender),
    ])
  );
  const ids = tryouts.getRange(2, 1, rowCount, 1).getValues();
  const backgrounds = ids.map(([id]) =>
    Array(columnCount).fill(colorById.get(String(id || '').trim()) || '#ffffff')
  );
  tryouts.getRange(2, 1, rowCount, columnCount).setBackgrounds(backgrounds);
}

function squadColorFindHeader_(sheet) {
  const rowCount = Math.min(Math.max(sheet.getLastRow(), 1), 20);
  const columnCount = sheet.getLastColumn();
  if (!columnCount) return null;
  const rows = sheet.getRange(1, 1, rowCount, columnCount).getDisplayValues();
  for (let row = 0; row < rows.length; row++) {
    const values = rows[row].map(value => String(value || '').trim());
    const levelColumn = squadColorHeaderColumn_(values, [
      'Level',
      'Level Snapshot',
    ]);
    const genderColumn = squadColorHeaderColumn_(values, [
      'Gender',
      'Gender Snapshot',
      'Gender (M/F)',
    ]);
    if (levelColumn && genderColumn)
      return { row: row + 1, values, levelColumn, genderColumn };
  }
  return null;
}

function squadColorHeaderColumn_(headers, candidates) {
  const index = headers.findIndex(header => candidates.includes(header));
  return index === -1 ? 0 : index + 1;
}

function squadColorExcludedColumns_(headers) {
  const excluded = new Set();
  headers.forEach((header, index) => {
    if (/^Leg [1-6]$/.test(header) || header === '# Counted Events') {
      excluded.add(index + 1);
    }
  });
  return excluded;
}

function squadColorDataRanges_(
  sheet,
  startRow,
  rowCount,
  columnCount,
  excluded
) {
  const ranges = [];
  let startColumn = 1;
  for (let column = 1; column <= columnCount + 1; column++) {
    if (column <= columnCount && !excluded.has(column)) continue;
    if (column > startColumn) {
      ranges.push(
        sheet.getRange(startRow, startColumn, rowCount, column - startColumn)
      );
    }
    startColumn = column + 1;
  }
  return ranges;
}

function squadColorFormula_(levelColumn, genderColumn, row, entry) {
  const levelReference = `$${squadColorColumnLetter_(levelColumn)}${row}`;
  const genderReference = `$${squadColorColumnLetter_(genderColumn)}${row}`;
  const levelPattern = entry.level === 'Varsity' ? '^(V|VARSITY)$' : '^JV$';
  const genderPattern =
    entry.gender === 'M' ? '^(M|MALE|MEN)$' : '^(F|FEMALE|WOMEN)$';
  return `=AND(N("${SQUAD_COLOR_RULE_TAG}_${entry.tag}")=0,REGEXMATCH(UPPER(TO_TEXT(${levelReference})),"${levelPattern}"),REGEXMATCH(UPPER(TO_TEXT(${genderReference})),"${genderPattern}"))`;
}

function squadColorFor_(level, gender) {
  const normalizedLevel = String(level || '')
    .trim()
    .toUpperCase();
  const normalizedGender = String(gender || '')
    .trim()
    .toUpperCase();
  const matching = SQUAD_COLOR_PALETTE.find(
    entry =>
      (entry.level === 'Varsity'
        ? normalizedLevel === 'VARSITY' || normalizedLevel === 'V'
        : normalizedLevel === 'JV') &&
      (entry.gender === 'M'
        ? normalizedGender === 'M' || normalizedGender === 'MALE'
        : normalizedGender === 'F' || normalizedGender === 'FEMALE')
  );
  return matching ? matching.color : '#ffffff';
}

function squadColorIsManagedRule_(rule) {
  const condition = rule.getBooleanCondition();
  if (!condition) return false;
  return condition
    .getCriteriaValues()
    .some(value => String(value || '').includes(SQUAD_COLOR_RULE_TAG));
}

function squadColorHasManagedRule_(sheet) {
  return sheet
    .getConditionalFormatRules()
    .some(rule => squadColorIsManagedRule_(rule));
}

function squadColorColumnLetter_(column) {
  let result = '';
  let value = column;
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}
