// ===== Final Attendance Report (season-end, letter eligibility) =====
//
// Letter rule: Attendance % = (Present + Tardy) / (Present + Tardy + Unexcused).
// Excused absences are neutral (removed from the denominator). Days without
// a record for a swimmer (post-season practices, joined late, level-only
// practices) are not counted. Swimmers letter at >= 90%.

const FINAL_ATTENDANCE_REPORT = {
  threshold: 0.9,
  summarySheet: 'Final Attendance Report',
  detailSheet: 'Final Attendance Detail',
};

const FINAL_ATTENDANCE_CODES = {
  Present: 'P',
  Tardy: 'T',
  Excused: 'E',
  Absent: 'U',
};

const FINAL_ATTENDANCE_COLORS = {
  P: '#d9ead3',
  T: '#fff2cc',
  E: '#cfe2f3',
  U: '#f4cccc',
  met: '#b6d7a8',
  notMet: '#ea9999',
  notEvaluated: '#d9d9d9',
  header: '#1c4587',
};

const FINAL_ATTENDANCE_WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const FINAL_ATTENDANCE_MONTHS = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
];

function generateFinalAttendanceReport() {
  // Menu-only (sheet editors), so read the bound spreadsheet directly rather
  // than going through the web app's coach allowlist.
  const spreadsheet = SpreadsheetApp.getActive();
  const inputs = loadFinalAttendanceInputs_(spreadsheet);
  const report = buildFinalAttendanceReportData_(
    inputs.roster,
    inputs.records,
    FINAL_ATTENDANCE_REPORT.threshold
  );
  if (!report.seasonDates.length)
    throw new Error('No attendance records are available.');

  const doc = buildFinalAttendanceDoc_(report);
  writeFinalAttendanceSummarySheet_(spreadsheet, report, doc.getUrl());
  writeFinalAttendanceDetailSheet_(spreadsheet, report);

  const html = HtmlService.createHtmlOutput(
    `<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">
      <p><b>${report.totals.met}</b> of <b>${report.totals.evaluated}</b> evaluated swimmers met the 90% requirement.</p>
      <p>Sheets refreshed: <i>${FINAL_ATTENDANCE_REPORT.summarySheet}</i> and <i>${FINAL_ATTENDANCE_REPORT.detailSheet}</i>.</p>
      <p><a href="${doc.getUrl()}" target="_blank">Open the printable parent/athlete report (Google Doc)</a></p>
    </div>`
  )
    .setWidth(420)
    .setHeight(190);
  SpreadsheetApp.getUi().showModalDialog(html, 'Final Attendance Report');
  return { ok: true, url: doc.getUrl(), totals: report.totals };
}

function loadFinalAttendanceInputs_(spreadsheet) {
  const rosterSheet = spreadsheet.getSheetByName(SHEET_NAMES_ATTENDANCE.roster);
  if (!rosterSheet) throw new Error('Missing Swimmers sheet');
  const rosterValues = rosterSheet.getDataRange().getValues();
  const rosterIndex = indexMap(rosterValues.shift());
  const roster = rosterValues
    .map(row => ({
      id: String(val(row, rosterIndex, ROSTER_HEADERS.id) || '').trim(),
      name: String(val(row, rosterIndex, ROSTER_HEADERS.name) || '').trim(),
      gradYear: val(row, rosterIndex, ROSTER_HEADERS.gradYear),
      gender: normalizeGender_(val(row, rosterIndex, ROSTER_HEADERS.gender)),
      level: normalizeLevel_(val(row, rosterIndex, ROSTER_HEADERS.level)),
      active:
        rosterIndex[ROSTER_HEADERS.active] === undefined ||
        toBool(val(row, rosterIndex, ROSTER_HEADERS.active)),
    }))
    .filter(swimmer => swimmer.id && swimmer.name);

  const attendanceSheet = spreadsheet.getSheetByName(SHEET_NAMES_ATTENDANCE.attendance);
  if (!attendanceSheet) throw new Error('Missing Master Attendance sheet');
  const values = attendanceSheet.getDataRange().getValues();
  if (!isCurrentAttendanceHeader_(values[0] || []))
    throw new Error(
      'Master Attendance still uses the legacy format. Choose Swim Tools > Set Up Attendance Status Tracking first.'
    );
  const index = indexMap(values.shift());
  const records = values.map(row => ({
    date: toDateString(val(row, index, ATTEND_HEADERS.date)),
    id: String(val(row, index, ATTEND_HEADERS.id) || '').trim(),
    status: strictAttendanceStatus_(val(row, index, ATTEND_HEADERS.status)),
    timestamp: val(row, index, ATTEND_HEADERS.ts),
  }));
  return { roster, records };
}

function buildFinalAttendanceReportData_(roster, records, threshold) {
  const rosterById = new Map(roster.map(swimmer => [String(swimmer.id), swimmer]));
  const newestByKey = new Map();
  let duplicateRecords = 0;
  let invalidRecords = 0;
  let unknownSwimmerRecords = 0;

  records.forEach((record, rowIndex) => {
    if (!record.date && !record.id) return;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(record.date || '') || !record.id || !record.status) {
      invalidRecords++;
      return;
    }
    const id = String(record.id);
    if (!rosterById.has(id)) {
      unknownSwimmerRecords++;
      return;
    }
    const key = `${record.date}::${id}`;
    const timestamp = new Date(record.timestamp || 0).getTime();
    const candidate = {
      date: record.date,
      id,
      status: record.status,
      order: Number.isNaN(timestamp) ? 0 : timestamp,
      rowIndex,
    };
    const previous = newestByKey.get(key);
    if (previous) duplicateRecords++;
    if (
      !previous ||
      candidate.order > previous.order ||
      (candidate.order === previous.order && candidate.rowIndex > previous.rowIndex)
    )
      newestByKey.set(key, candidate);
  });

  const logById = new Map(roster.map(swimmer => [String(swimmer.id), []]));
  const seasonDateSet = new Set();
  newestByKey.forEach(record => {
    logById.get(record.id).push({ date: record.date, status: record.status });
    seasonDateSet.add(record.date);
  });
  const seasonDates = Array.from(seasonDateSet).sort();

  const levelOrder = { Varsity: 0, JV: 1 };
  const genderOrder = { M: 0, F: 1 };
  const swimmers = roster
    .map(swimmer => {
      const log = logById
        .get(String(swimmer.id))
        .sort((first, second) => (first.date < second.date ? -1 : 1));
      return finalAttendanceSwimmerResult_(swimmer, log, threshold);
    })
    .sort(
      (first, second) =>
        (levelOrder[first.level] ?? 9) - (levelOrder[second.level] ?? 9) ||
        (genderOrder[first.gender] ?? 9) - (genderOrder[second.gender] ?? 9) ||
        first.name.localeCompare(second.name, 'en', { sensitivity: 'base' })
    );

  const evaluated = swimmers.filter(swimmer => swimmer.evaluated);
  const totals = {
    swimmers: swimmers.length,
    evaluated: evaluated.length,
    met: evaluated.filter(swimmer => swimmer.met).length,
    notMet: evaluated.filter(swimmer => !swimmer.met).length,
    notEvaluated: swimmers.length - evaluated.length,
    averageRate: evaluated.length
      ? evaluated.reduce((sum, swimmer) => sum + swimmer.rate, 0) / evaluated.length
      : null,
  };

  return {
    threshold,
    seasonDates,
    startDate: seasonDates[0] || '',
    endDate: seasonDates[seasonDates.length - 1] || '',
    swimmers,
    totals,
    duplicateRecords,
    invalidRecords,
    unknownSwimmerRecords,
  };
}

function finalAttendanceSwimmerResult_(swimmer, log, threshold) {
  const counts = { Present: 0, Tardy: 0, Excused: 0, Absent: 0 };
  log.forEach(entry => counts[entry.status]++);
  const attended = counts.Present + counts.Tardy;
  const counted = attended + counts.Absent;
  // Integer math avoids floating-point edge cases right at the threshold.
  const requiredAttended = Math.ceil(counted * threshold - 1e-9);
  const evaluated = counted > 0;
  const met = evaluated && attended >= requiredAttended;
  const result = {
    id: swimmer.id,
    name: swimmer.name,
    level: swimmer.level || 'Unknown',
    gender: swimmer.gender || 'Unknown',
    gradYear: swimmer.gradYear,
    active: swimmer.active,
    log,
    counts,
    recorded: log.length,
    attended,
    counted,
    rate: evaluated ? attended / counted : null,
    requiredAttended,
    maxUnexcused: counted - requiredAttended,
    shortfall: evaluated ? Math.max(0, requiredAttended - attended) : 0,
    evaluated,
    met,
    letterStatus: !evaluated ? 'Not Evaluated' : met ? 'Met' : 'Not Met',
    firstDate: log.length ? log[0].date : '',
    lastDate: log.length ? log[log.length - 1].date : '',
  };
  result.explanation = finalAttendanceExplanation_(result, threshold);
  return result;
}

function finalAttendanceExplanation_(result, threshold) {
  const percentRequired = `${Math.round(threshold * 100)}%`;
  if (!result.recorded) {
    return `No practice attendance was recorded${result.active ? '' : ' (inactive swimmer)'}, so the ${percentRequired} requirement could not be evaluated.`;
  }
  if (!result.evaluated) {
    return `All ${result.recorded} recorded practice(s) were excused absences, so there are no counted practices. Coach review required.`;
  }
  const excusedNote = result.counts.Excused
    ? ` ${plural_(result.counts.Excused, 'excused absence')} ${result.counts.Excused === 1 ? 'was' : 'were'} not counted against the total.`
    : '';
  const base = `Attended ${result.attended} of ${result.counted} counted practices (${formatFinalAttendancePercent_(result.rate)}).`;
  if (result.met) {
    return `${base} Met the ${percentRequired} requirement: needed ${result.requiredAttended}, with ${plural_(result.counts.Absent, 'unexcused absence')} (up to ${result.maxUnexcused} allowed).${excusedNote}`;
  }
  return `${base} Did not meet the ${percentRequired} requirement: needed ${result.requiredAttended}, ${plural_(result.shortfall, 'practice')} short. ${plural_(result.counts.Absent, 'unexcused absence')} exceeded the ${result.maxUnexcused} allowed.${excusedNote}`;
}

function plural_(count, noun) {
  return `${count} ${noun}${count === 1 ? '' : 's'}`;
}

// Floors to one decimal so a rate just under the threshold never displays as 90.0%.
function formatFinalAttendancePercent_(rate) {
  if (rate === null || rate === undefined) return '—';
  return `${(Math.floor(rate * 1000 + 1e-9) / 10).toFixed(1)}%`;
}

function parseIsoDateUtc_(isoDate) {
  const [year, month, day] = isoDate.split('-').map(Number);
  return new Date(Date.UTC(year, month - 1, day));
}

function isoDateUtc_(date) {
  return date.toISOString().slice(0, 10);
}

function formatFinalAttendanceDate_(isoDate, includeWeekday) {
  const date = parseIsoDateUtc_(isoDate);
  const text = `${FINAL_ATTENDANCE_MONTHS[date.getUTCMonth()]} ${date.getUTCDate()}`;
  return includeWeekday ? `${FINAL_ATTENDANCE_WEEKDAYS[date.getUTCDay()]}, ${text}` : text;
}

// Rows = Monday-start weeks spanning the swimmer's own first..last record;
// columns = weekdays the team practiced at all. Cells: status code, '—' when
// the team practiced but this swimmer had no record, '' when no practice.
function finalAttendanceWeekGrid_(log, seasonDates) {
  const weekdays = Array.from(
    new Set(seasonDates.map(date => (parseIsoDateUtc_(date).getUTCDay() + 6) % 7))
  ).sort();
  if (!log.length) return { weekdays, header: [], rows: [] };
  const seasonSet = new Set(seasonDates);
  const statusByDate = new Map(log.map(entry => [entry.date, entry.status]));
  const header = ['Week of'].concat(
    weekdays.map(offset => FINAL_ATTENDANCE_WEEKDAYS[(offset + 1) % 7])
  );
  const first = parseIsoDateUtc_(log[0].date);
  const last = parseIsoDateUtc_(log[log.length - 1].date);
  const monday = new Date(first.getTime());
  monday.setUTCDate(monday.getUTCDate() - ((monday.getUTCDay() + 6) % 7));
  const rows = [];
  for (const week = monday; week <= last; week.setUTCDate(week.getUTCDate() + 7)) {
    const row = [formatFinalAttendanceDate_(isoDateUtc_(week), false)];
    weekdays.forEach(offset => {
      const day = new Date(week.getTime());
      day.setUTCDate(day.getUTCDate() + offset);
      const iso = isoDateUtc_(day);
      if (statusByDate.has(iso)) row.push(FINAL_ATTENDANCE_CODES[statusByDate.get(iso)]);
      else if (seasonSet.has(iso) && day >= first && day <= last) row.push('—');
      else row.push('');
    });
    rows.push(row);
  }
  return { weekdays, header, rows };
}

function finalAttendanceGenderLabel_(gender) {
  return gender === 'M' ? 'Boys' : gender === 'F' ? 'Girls' : 'Unknown';
}

function finalAttendancePolicyLines_(report) {
  const percent = `${Math.round(report.threshold * 100)}%`;
  return [
    `Letter requirement: attend at least ${percent} of counted practices.`,
    'Attendance % = (Present + Tardy) ÷ (Present + Tardy + Unexcused absences).',
    'Tardy counts as attended. Excused absences are neutral: they are removed from the total and do not help or hurt.',
    'Only practices where the swimmer was on the attendance list are counted (e.g., Varsity-only and post-season practices do not count against JV swimmers).',
  ];
}

// ----- Spreadsheet output -----

function writeFinalAttendanceSummarySheet_(spreadsheet, report, docUrl) {
  const name = FINAL_ATTENDANCE_REPORT.summarySheet;
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.clear();
  sheet.clearConditionalFormatRules();

  const generated = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const headerBlock = [
    ['Final Attendance Report'],
    [`Season ${formatFinalAttendanceDate_(report.startDate, false)} – ${formatFinalAttendanceDate_(report.endDate, false)}, ${report.endDate.slice(0, 4)} · ${report.seasonDates.length} practice days · Generated ${generated}`],
    [`Printable parent/athlete report: ${docUrl}`],
  ]
    .concat(finalAttendancePolicyLines_(report).map(line => [line]))
    .concat([[
      `Team: ${report.totals.met} met · ${report.totals.notMet} did not meet · ${report.totals.notEvaluated} not evaluated · Average attendance ${formatFinalAttendancePercent_(report.totals.averageRate)} (evaluated swimmers)`,
    ]]);
  sheet.getRange(1, 1, headerBlock.length, 1).setValues(headerBlock);
  sheet.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  sheet.getRange(3, 1).setFormula(`=HYPERLINK("${docUrl}","Open printable parent/athlete report (Google Doc)")`);
  sheet.getRange(headerBlock.length, 1).setFontWeight('bold');

  const headers = [
    'Swimmer', 'Level', 'Gender', 'Grad Year', 'Letter Status',
    'Attendance %', 'Attended', 'Counted Practices', 'Required (90%)',
    'Short By', 'Present', 'Tardy', 'Excused', 'Unexcused',
    'Max Unexcused Allowed', 'Practices Recorded', 'Active',
    'First Practice', 'Last Practice', 'Explanation',
  ];
  const tableRow = headerBlock.length + 2;
  const rows = report.swimmers.map(swimmer => [
    swimmer.name,
    swimmer.level,
    finalAttendanceGenderLabel_(swimmer.gender),
    swimmer.gradYear,
    swimmer.letterStatus === 'Met' ? '✅ Met' : swimmer.letterStatus === 'Not Met' ? '❌ Not Met' : '— Not Evaluated',
    finalAttendanceSheetRate_(swimmer.rate),
    swimmer.attended,
    swimmer.counted,
    swimmer.evaluated ? swimmer.requiredAttended : '',
    swimmer.evaluated ? swimmer.shortfall : '',
    swimmer.counts.Present,
    swimmer.counts.Tardy,
    swimmer.counts.Excused,
    swimmer.counts.Absent,
    swimmer.evaluated ? swimmer.maxUnexcused : '',
    swimmer.recorded,
    swimmer.active ? 'Yes' : 'No',
    swimmer.firstDate,
    swimmer.lastDate,
    swimmer.explanation,
  ]);
  sheet
    .getRange(tableRow, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground(FINAL_ATTENDANCE_COLORS.header)
    .setFontColor('#ffffff')
    .setWrap(true)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center');
  if (rows.length) {
    const body = sheet.getRange(tableRow + 1, 1, rows.length, headers.length);
    sheet.getRange(tableRow + 1, 18, rows.length, 2).setNumberFormat('@');
    body.setValues(rows).setVerticalAlignment('middle');
    body.setBackgrounds(
      report.swimmers.map(swimmer => {
        const color = finalAttendanceStatusColor_(swimmer);
        return headers.map((_, column) => (column === 4 || column === 5 ? color : null));
      })
    );
    sheet.getRange(tableRow + 1, 2, rows.length, 18).setHorizontalAlignment('center');
    sheet.getRange(tableRow + 1, 4, rows.length, 1).setNumberFormat('0');
    sheet.getRange(tableRow + 1, 5, rows.length, 2).setFontWeight('bold');
    sheet.getRange(tableRow + 1, 6, rows.length, 1).setNumberFormat('0.0%');
    sheet.getRange(tableRow + 1, 20, rows.length, 1).setWrap(true);
  }
  sheet.setFrozenRows(tableRow);
  sheet.setFrozenColumns(1);
  sheet.setColumnWidth(1, 190);
  sheet.setColumnWidths(2, 18, 80);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidths(18, 2, 95);
  sheet.setColumnWidth(20, 560);
  sheet.setRowHeight(tableRow, 48);
}

// Floored to 0.1% so a rate just under the threshold never displays as 90.0%.
function finalAttendanceSheetRate_(rate) {
  if (rate === null || rate === undefined) return '';
  return Math.floor(rate * 1000 + 1e-9) / 1000;
}
function writeFinalAttendanceDetailSheet_(spreadsheet, report) {
  const name = FINAL_ATTENDANCE_REPORT.detailSheet;
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.clear();
  const dates = report.seasonDates;
  const fixed = ['Swimmer', 'Level', 'Attendance %', 'Letter Status'];
  const weekdayRow = fixed.map(() => '').concat(
    dates.map(date => FINAL_ATTENDANCE_WEEKDAYS[parseIsoDateUtc_(date).getUTCDay()])
  );
  const dateRow = fixed.concat(dates.map(date => formatFinalAttendanceDate_(date, false)));
  const rows = report.swimmers.map(swimmer => {
    const statusByDate = new Map(swimmer.log.map(entry => [entry.date, entry.status]));
    return [
      swimmer.name,
      swimmer.level,
      finalAttendanceSheetRate_(swimmer.rate),
      swimmer.letterStatus,
    ].concat(dates.map(date => (statusByDate.has(date) ? FINAL_ATTENDANCE_CODES[statusByDate.get(date)] : '')));
  });

  sheet.getRange(1, 1).setValue(
    'Legend: P = Present · T = Tardy (counts as attended) · E = Excused (not counted) · U = Unexcused absence · blank = not on that practice list'
  ).setFontWeight('bold');
  const width = fixed.length + dates.length;
  sheet.getRange(2, 1, 2, width).setValues([weekdayRow, dateRow])
    .setFontWeight('bold')
    .setBackground(FINAL_ATTENDANCE_COLORS.header)
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  if (rows.length) {
    const body = sheet.getRange(4, 1, rows.length, width);
    body.setValues(rows);
    sheet.getRange(4, 3, rows.length, 1).setNumberFormat('0.0%');
    body.setBackgrounds(
      rows.map((row, rowIndex) => {
        const statusColor = finalAttendanceStatusColor_(report.swimmers[rowIndex]);
        return row.map((cell, column) =>
          column === 2 || column === 3
            ? statusColor
            : column >= fixed.length
              ? FINAL_ATTENDANCE_COLORS[cell] || null
              : null
        );
      })
    );
    sheet.getRange(4, 2, rows.length, width - 1).setHorizontalAlignment('center');
  }
  sheet.setFrozenRows(3);
  sheet.setFrozenColumns(fixed.length);
  sheet.setColumnWidth(1, 190);
  sheet.setColumnWidths(2, 3, 95);
  if (dates.length) sheet.setColumnWidths(fixed.length + 1, dates.length, 46);
}

// ----- Google Doc output -----

function buildFinalAttendanceDoc_(report) {
  const generated = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const doc = DocumentApp.create(
    `MVHS Swimming ${report.endDate.slice(0, 4)} Final Attendance Report (${generated})`
  );
  const body = doc.getBody();
  body
    .setPageWidth(612)
    .setPageHeight(792)
    .setMarginTop(40)
    .setMarginBottom(40)
    .setMarginLeft(48)
    .setMarginRight(48);
  doc
    .addFooter()
    .appendParagraph(
      `Mountain View High School Swimming · Final Attendance Report · Generated ${generated}`
    )
    .editAsText()
    .setFontSize(8)
    .setForegroundColor('#666666');

  renderFinalAttendanceCover_(body, report);
  report.swimmers.forEach(swimmer => {
    body.appendPageBreak();
    renderFinalAttendanceSwimmerPage_(body, report, swimmer);
  });

  const first = body.getChild(0);
  if (
    body.getNumChildren() > 1 &&
    first.getType() === DocumentApp.ElementType.PARAGRAPH &&
    first.asParagraph().getText() === ''
  )
    body.removeChild(first);
  doc.saveAndClose();
  return doc;
}

function appendFinalAttendanceText_(body, text, options) {
  const paragraph = body.appendParagraph(text);
  const settings = options || {};
  if (text)
    paragraph
      .editAsText()
      .setFontSize(settings.size || 10)
      .setBold(!!settings.bold)
      .setForegroundColor(settings.color || '#000000');
  if (settings.align) paragraph.setAlignment(settings.align);
  paragraph.setSpacingAfter(settings.spacingAfter === undefined ? 4 : settings.spacingAfter);
  return paragraph;
}

function styleFinalAttendanceTable_(table, fontSize) {
  table.setBorderColor('#bfbfbf').setBorderWidth(0.5);
  for (let r = 0; r < table.getNumRows(); r++) {
    const row = table.getRow(r);
    for (let c = 0; c < row.getNumCells(); c++) {
      row.getCell(c)
        .setPaddingTop(2)
        .setPaddingBottom(2)
        .setPaddingLeft(4)
        .setPaddingRight(4)
        .editAsText()
        .setFontSize(fontSize);
    }
  }
  const header = table.getRow(0);
  for (let c = 0; c < header.getNumCells(); c++) {
    header.getCell(c)
      .setBackgroundColor(FINAL_ATTENDANCE_COLORS.header)
      .editAsText()
      .setBold(true)
      .setForegroundColor('#ffffff');
  }
}

function renderFinalAttendanceCover_(body, report) {
  const center = DocumentApp.HorizontalAlignment.CENTER;
  appendFinalAttendanceText_(body, 'Mountain View High School Swimming', {
    size: 12, bold: true, color: '#1c4587', align: center, spacingAfter: 0,
  });
  appendFinalAttendanceText_(body, `${report.endDate.slice(0, 4)} Season Final Attendance Report`, {
    size: 20, bold: true, align: center, spacingAfter: 2,
  });
  appendFinalAttendanceText_(
    body,
    `${formatFinalAttendanceDate_(report.startDate, false)} – ${formatFinalAttendanceDate_(report.endDate, false)} · ${report.seasonDates.length} practice days`,
    { size: 10, color: '#555555', align: center, spacingAfter: 12 }
  );

  appendFinalAttendanceText_(body, 'How attendance is calculated', { size: 12, bold: true });
  finalAttendancePolicyLines_(report).forEach(line => {
    body
      .appendListItem(line)
      .setGlyphType(DocumentApp.GlyphType.BULLET)
      .editAsText()
      .setFontSize(10)
      .setBold(false);
  });
  appendFinalAttendanceText_(
    body,
    'Codes: P = Present · T = Tardy · E = Excused · U = Unexcused absence · — = practice held but not on this swimmer\'s list',
    { size: 9, color: '#555555', spacingAfter: 10 }
  );

  appendFinalAttendanceText_(
    body,
    `Team summary: ${report.totals.met} met · ${report.totals.notMet} did not meet · ${report.totals.notEvaluated} not evaluated · average attendance ${formatFinalAttendancePercent_(report.totals.averageRate)}`,
    { size: 11, bold: true, spacingAfter: 6 }
  );
  const cells = [['Swimmer', 'Squad', 'Attended / Counted', 'Attendance %', 'Excused', 'Unexcused', 'Letter']].concat(
    report.swimmers.map(swimmer => [
      swimmer.name,
      `${swimmer.level} ${finalAttendanceGenderLabel_(swimmer.gender)}`,
      swimmer.evaluated ? `${swimmer.attended} / ${swimmer.counted}` : '—',
      formatFinalAttendancePercent_(swimmer.rate),
      String(swimmer.counts.Excused),
      String(swimmer.counts.Absent),
      swimmer.letterStatus,
    ])
  );
  const table = body.appendTable(cells);
  styleFinalAttendanceTable_(table, 8);
  report.swimmers.forEach((swimmer, index) => {
    table.getRow(index + 1).getCell(6).setBackgroundColor(finalAttendanceStatusColor_(swimmer));
  });
}

function finalAttendanceStatusColor_(swimmer) {
  if (!swimmer.evaluated) return FINAL_ATTENDANCE_COLORS.notEvaluated;
  return swimmer.met ? FINAL_ATTENDANCE_COLORS.met : FINAL_ATTENDANCE_COLORS.notMet;
}

function renderFinalAttendanceSwimmerPage_(body, report, swimmer) {
  appendFinalAttendanceText_(body, swimmer.name, { size: 18, bold: true, spacingAfter: 0 });
  const gradYear = swimmer.gradYear ? ` · Class of ${swimmer.gradYear}` : '';
  appendFinalAttendanceText_(
    body,
    `${swimmer.level} ${finalAttendanceGenderLabel_(swimmer.gender)}${gradYear}${swimmer.active ? '' : ' · Inactive'}`,
    { size: 10, color: '#555555', spacingAfter: 8 }
  );

  const percent = `${Math.round(report.threshold * 100)}%`;
  const bannerText = !swimmer.evaluated
    ? `NOT EVALUATED for the ${percent} letter requirement`
    : swimmer.met
      ? `MET the ${percent} letter requirement — ${formatFinalAttendancePercent_(swimmer.rate)}`
      : `DID NOT MEET the ${percent} letter requirement — ${formatFinalAttendancePercent_(swimmer.rate)}`;
  const banner = body.appendTable([[bannerText]]);
  banner.setBorderWidth(0);
  banner.getRow(0).getCell(0)
    .setBackgroundColor(finalAttendanceStatusColor_(swimmer))
    .setPaddingTop(6)
    .setPaddingBottom(6)
    .editAsText()
    .setFontSize(13)
    .setBold(true);
  banner.getRow(0).getCell(0).getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  appendFinalAttendanceText_(body, swimmer.explanation, { size: 10, spacingAfter: 8 });

  const stats = body.appendTable([
    ['Practices Recorded', 'Present', 'Tardy', 'Excused', 'Unexcused', 'Counted', 'Attended', 'Needed (90%)', 'Attendance %'],
    [
      swimmer.recorded,
      swimmer.counts.Present,
      swimmer.counts.Tardy,
      swimmer.counts.Excused,
      swimmer.counts.Absent,
      swimmer.counted,
      swimmer.attended,
      swimmer.evaluated ? swimmer.requiredAttended : '—',
      formatFinalAttendancePercent_(swimmer.rate),
    ].map(String),
  ]);
  styleFinalAttendanceTable_(stats, 9);
  for (let c = 0; c < stats.getRow(1).getNumCells(); c++) {
    stats.getRow(1).getCell(c).editAsText().setBold(true).setFontSize(11);
  }

  if (swimmer.log.length) {
    appendFinalAttendanceText_(
      body,
      `Practice-by-practice record (${formatFinalAttendanceDate_(swimmer.firstDate, false)} – ${formatFinalAttendanceDate_(swimmer.lastDate, false)})`,
      { size: 11, bold: true, spacingAfter: 2 }
    );
    appendFinalAttendanceText_(
      body,
      'P = Present · T = Tardy · E = Excused · U = Unexcused · — = not on that practice list · blank = no practice',
      { size: 8, color: '#555555', spacingAfter: 4 }
    );
    const grid = finalAttendanceWeekGrid_(swimmer.log, report.seasonDates);
    const gridTable = body.appendTable([grid.header].concat(grid.rows));
    styleFinalAttendanceTable_(gridTable, 8);
    grid.rows.forEach((row, rowIndex) => {
      row.forEach((cell, column) => {
        const color = column > 0 ? FINAL_ATTENDANCE_COLORS[cell] : null;
        if (color) gridTable.getRow(rowIndex + 1).getCell(column).setBackgroundColor(color);
      });
    });

    appendFinalAttendanceText_(body, 'Missed or late practices', { size: 11, bold: true, spacingAfter: 2 });
    [
      ['Unexcused absences', 'Absent'],
      ['Excused absences (not counted)', 'Excused'],
      ['Tardies (counted as attended)', 'Tardy'],
    ].forEach(([label, status]) => {
      const dates = swimmer.log
        .filter(entry => entry.status === status)
        .map(entry => formatFinalAttendanceDate_(entry.date, true));
      const paragraph = appendFinalAttendanceText_(
        body,
        `${label} (${dates.length}): ${dates.length ? dates.join('; ') : 'None'}`,
        { size: 9, spacingAfter: 2 }
      );
      paragraph.editAsText().setBold(0, label.length - 1, true);
    });
  }
}
