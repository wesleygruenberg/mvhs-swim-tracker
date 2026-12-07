// PR (personal record) tracking page: a swimmer x event matrix sourced
// directly from Tryouts. For now, a swimmer's "PR" is whatever time is in
// their Tryouts row for that event — there's no separate results log wired
// up yet (a future results-PDF scraper is out of scope here). Script-rebuilt
// (not live formulas) on demand via the "Refresh PR Page" menu item, matching
// this codebase's dominant idiom for Tryouts-derived sheets.

const PR_PAGE_SHEET = 'PR Page';

// The 8 core Varsity-distance individual events. JV-only asterisk variants
// (e.g. *50 Fly) stay one click away in Tryouts rather than doubling this
// sheet's width for marginal value.
const PR_PAGE_EVENTS = [
  '50 Free',
  '100 Free',
  '200 Free',
  '500 Free',
  '200 IM',
  '100 Fly',
  '100 Back',
  '100 Breast',
];

const PR_PAGE_HEADERS = ['Swimmer ID', 'Name', 'Level', 'Gender'].concat(
  PR_PAGE_EVENTS
);

function refreshPRPage() {
  const spreadsheet = SpreadsheetApp.getActive();
  const sheet = prPagePrepareSheet_(spreadsheet);
  const count = prPageRefresh_(spreadsheet, sheet);
  SpreadsheetApp.getUi().alert(`PR Page refreshed for ${count} active swimmer(s).`);
}

function prPagePrepareSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(PR_PAGE_SHEET);
  if (!sheet) sheet = spreadsheet.insertSheet(PR_PAGE_SHEET);
  if (sheet.getLastRow() === 0 || !prPageSameHeaders_(sheet)) {
    sheet.clear();
    sheet.getRange(1, 1, 1, PR_PAGE_HEADERS.length).setValues([PR_PAGE_HEADERS]);
  }
  sheet.setFrozenRows(1);
  sheet
    .getRange(1, 1, 1, PR_PAGE_HEADERS.length)
    .setBackground('#1c4587')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.hideColumns(1);
  for (let column = 1; column <= PR_PAGE_HEADERS.length; column++) {
    sheet.setColumnWidth(column, 90);
  }
  sheet.setColumnWidth(2, 160);
  return sheet;
}

function prPageSameHeaders_(sheet) {
  if (sheet.getLastColumn() < PR_PAGE_HEADERS.length) return false;
  const headers = sheet
    .getRange(1, 1, 1, PR_PAGE_HEADERS.length)
    .getDisplayValues()[0];
  return PR_PAGE_HEADERS.every((header, column) => headers[column] === header);
}

function prPageRefresh_(spreadsheet, sheet) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  const tryouts = spreadsheet.getSheetByName(STREAMLINED_ROSTER.tryouts);
  if (!roster || !tryouts || roster.getLastRow() < 2) return 0;

  const swimmers = getActiveRoster_(roster);
  const tryoutById = new Map();
  if (tryouts.getLastRow() >= 2) {
    const tryoutValues = tryouts.getDataRange().getValues();
    const tryoutIndex = indexHeaders_(
      tryoutValues[0].map(value => String(value || '').trim())
    );
    tryoutValues.slice(1).forEach(row => {
      const id = String(getCell_(row, tryoutIndex, 'Swimmer ID') || '').trim();
      if (id) tryoutById.set(id, { row, index: tryoutIndex });
    });
  }

  const rows = swimmers.map(swimmer => {
    const tryout = tryoutById.get(swimmer.id);
    const times = PR_PAGE_EVENTS.map(event => {
      if (!tryout || tryout.index[event] === undefined) return '';
      return tryout.row[tryout.index[event]] || '';
    });
    return [swimmer.id, swimmer.name, swimmer.level, swimmer.gender, ...times];
  });

  const clearRows = Math.max(sheet.getMaxRows() - 1, 1);
  sheet.getRange(2, 1, clearRows, PR_PAGE_HEADERS.length).clearContent();
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, PR_PAGE_HEADERS.length).setValues(rows);
  }
  applySquadRowColorsToSheet_(sheet);
  return rows.length;
}
