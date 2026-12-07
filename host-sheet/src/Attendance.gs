const SHEET_NAMES_ATTENDANCE = {
  roster: 'Swimmers',
  attendance: 'Master Attendance',
};

const ROSTER_HEADERS = {
  id: 'Swimmer ID',
  name: 'Name',
  gradYear: 'Grad Year',
  gender: 'Gender',
  level: 'Level',
  active: 'Active',
  notes: 'Notes',
};

const ATTEND_HEADERS = {
  date: 'Date',
  id: 'Swimmer ID',
  status: 'Status',
  name: 'Name Snapshot',
  level: 'Level Snapshot',
  gender: 'Gender Snapshot',
  ts: 'Timestamp',
};

const ATTENDANCE_STATUSES = ['Present', 'Absent', 'Excused', 'Tardy'];

const ATTENDANCE_SPREADSHEET_ID_PROPERTY = 'ATTENDANCE_SPREADSHEET_ID';
const ATTENDANCE_COACH_EMAILS_PROPERTY = 'ATTENDANCE_COACH_EMAILS';

function parseAttendanceCoachEmails_(configuredEmails) {
  return String(configuredEmails || '')
    .split(/[\s,;]+/)
    .map(email => email.trim().toLowerCase())
    .filter(Boolean);
}

function getAttendanceCoachAccess_() {
  const properties = PropertiesService.getScriptProperties();
  const configuredEmails = properties.getProperty(
    ATTENDANCE_COACH_EMAILS_PROPERTY
  );
  const email = String(Session.getActiveUser().getEmail() || '')
    .trim()
    .toLowerCase();
  const allowedEmails = parseAttendanceCoachEmails_(configuredEmails);
  if (!allowedEmails.length) {
    return {
      authorized: false,
      email,
      reason: `Missing script property ${ATTENDANCE_COACH_EMAILS_PROPERTY}.`,
    };
  }
  if (!email) {
    return {
      authorized: false,
      email,
      reason: 'A signed-in Google account is required.',
    };
  }
  if (!allowedEmails.includes(email)) {
    return {
      authorized: false,
      email,
      reason: `Google account ${email} is not authorized for attendance.`,
    };
  }
  return { authorized: true, email, reason: '' };
}

function assertAttendanceCoachAccess_() {
  const access = getAttendanceCoachAccess_();
  if (!access.authorized) throw new Error(access.reason);
  return access;
}

function getAttendanceSpreadsheet_() {
  assertAttendanceCoachAccess_();
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty(
    ATTENDANCE_SPREADSHEET_ID_PROPERTY
  );
  if (!spreadsheetId) {
    throw new Error(
      `Missing script property ${ATTENDANCE_SPREADSHEET_ID_PROPERTY}. Attendance access is disabled until a target spreadsheet is configured.`
    );
  }
  return SpreadsheetApp.openById(spreadsheetId);
}

function getRosterSorted() {
  const ss = getAttendanceSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAMES_ATTENDANCE.roster);
  if (!sh) throw new Error('Missing Swimmers sheet');

  const values = sh.getDataRange().getValues();
  const header = values.shift();
  const idx = indexMap(header);

  const rows = values
    .map(r => ({
      id: val(r, idx, ROSTER_HEADERS.id),
      name: val(r, idx, ROSTER_HEADERS.name),
      gradYear: val(r, idx, ROSTER_HEADERS.gradYear),
      gender: val(r, idx, ROSTER_HEADERS.gender),
      level: val(r, idx, ROSTER_HEADERS.level),
      active: val(r, idx, ROSTER_HEADERS.active),
      notes: val(r, idx, ROSTER_HEADERS.notes),
    }))
    .filter(x => x.id && x.name && x.name.trim() !== '');

  // Normalize gender and level values
  rows.forEach(r => {
    // Normalize gender (M/Male -> M, F/Female -> F)
    const genderStr = String(r.gender || '')
      .toUpperCase()
      .trim();
    if (genderStr === 'MALE' || genderStr === 'M') {
      r.gender = 'M';
    } else if (genderStr === 'FEMALE' || genderStr === 'F') {
      r.gender = 'F';
    } else {
      r.gender = 'Unknown';
    }

    // Normalize level (V -> Varsity, JV -> JV)
    const levelStr = String(r.level || '')
      .toUpperCase()
      .trim();
    if (levelStr === 'V' || levelStr === 'VARSITY') {
      r.level = 'Varsity';
    } else if (levelStr === 'JV') {
      r.level = 'JV';
    } else {
      r.level = 'Unknown';
    }
  });

  // Filter out any with invalid gender/level after normalization
  const validRows = rows.filter(
    x =>
      x.id &&
      (x.gender === 'M' || x.gender === 'F' || x.gender === 'Unknown') &&
      (x.level === 'Varsity' || x.level === 'JV' || x.level === 'Unknown') &&
      (idx[ROSTER_HEADERS.active] === undefined || toBool(x.active))
  );

  // Sorting: Varsity → JV; M → F; Name asc
  const levelOrder = { Varsity: 0, JV: 1, Unknown: 2 };
  const genderOrder = { M: 0, F: 1, Unknown: 2 };

  validRows.sort((a, b) => {
    const lv = (levelOrder[a.level] ?? 99) - (levelOrder[b.level] ?? 99);
    if (lv !== 0) return lv;
    const gv = (genderOrder[a.gender] ?? 99) - (genderOrder[b.gender] ?? 99);
    if (gv !== 0) return gv;
    return a.name.localeCompare(b.name, 'en', { sensitivity: 'base' });
  });

  return validRows;
}

function getAttendanceForDate(yyyy_mm_dd) {
  const ss = getAttendanceSpreadsheet_();
  const sh = ensureAttendanceHeader(
    ss.getSheetByName(SHEET_NAMES_ATTENDANCE.attendance)
  );

  const data = sh.getDataRange().getValues();
  const header = data.shift();
  const idx = indexMap(header);

  const attendanceById = new Map();
  data.forEach(r => {
    const d = toDateString(val(r, idx, ATTEND_HEADERS.date));
    if (d !== yyyy_mm_dd) return;
    const id = String(val(r, idx, ATTEND_HEADERS.id) ?? '').trim();
    if (!id) return;
    attendanceById.set(
      id,
      normalizeAttendanceStatus_(val(r, idx, ATTEND_HEADERS.status))
    );
  });

  return Object.fromEntries(attendanceById);
}

function getAttendanceDashboard(startDate, endDate, level) {
  const spreadsheet = getAttendanceSpreadsheet_();
  const roster = getRosterSorted();
  const attendanceSheet = ensureAttendanceHeader(
    spreadsheet.getSheetByName(SHEET_NAMES_ATTENDANCE.attendance)
  );
  const values = attendanceSheet.getDataRange().getValues();
  const index = indexMap(values.shift());
  const records = values.map(row => ({
    date: toDateString(val(row, index, ATTEND_HEADERS.date)),
    id: String(val(row, index, ATTEND_HEADERS.id) || '').trim(),
    status: strictAttendanceStatus_(val(row, index, ATTEND_HEADERS.status)),
    timestamp: val(row, index, ATTEND_HEADERS.ts),
  }));
  return aggregateAttendanceDashboard_(
    roster,
    records,
    startDate,
    endDate,
    level
  );
}

function aggregateAttendanceDashboard_(
  roster,
  records,
  startDate,
  endDate,
  level
) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(endDate || ''))
    throw new Error('Invalid dashboard end date.');
  const allRosterById = new Map(
    roster.map(swimmer => [String(swimmer.id), swimmer])
  );
  const effectiveStartDate = startDate || records.reduce((earliest, record) => {
    if (
      /^\d{4}-\d{2}-\d{2}$/.test(record.date || '') &&
      record.date <= endDate &&
      record.status &&
      allRosterById.has(String(record.id)) &&
      record.date < earliest
    )
      return record.date;
    return earliest;
  }, endDate);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(effectiveStartDate))
    throw new Error('Invalid dashboard start date.');
  if (effectiveStartDate > endDate)
    throw new Error('Dashboard start date must not follow the end date.');

  const selectedLevel = ['All', 'Varsity', 'JV'].includes(level)
    ? level
    : 'All';
  const selectedRoster = roster.filter(
    swimmer => selectedLevel === 'All' || swimmer.level === selectedLevel
  );
  const rosterById = new Map(
    selectedRoster.map(swimmer => [String(swimmer.id), swimmer])
  );
  const newestByKey = new Map();
  const practiceDates = new Set();
  let duplicateRecords = 0;
  let invalidRecords = 0;
  let unknownSwimmerRecords = 0;

  records.forEach((record, rowIndex) => {
    if (
      !record.date ||
      record.date < effectiveStartDate ||
      record.date > endDate
    )
      return;
    if (!record.id || !record.status) {
      invalidRecords++;
      return;
    }
    if (!allRosterById.has(String(record.id))) {
      unknownSwimmerRecords++;
      return;
    }
    practiceDates.add(record.date);
    if (!rosterById.has(String(record.id))) return;
    const key = `${record.date}::${record.id}`;
    const timestamp = new Date(record.timestamp || 0).getTime();
    const candidate = {
      ...record,
      timestampOrder: Number.isNaN(timestamp) ? 0 : timestamp,
      rowIndex,
    };
    if (newestByKey.has(key)) duplicateRecords++;
    const previous = newestByKey.get(key);
    if (
      !previous ||
      candidate.timestampOrder > previous.timestampOrder ||
      (candidate.timestampOrder === previous.timestampOrder &&
        candidate.rowIndex > previous.rowIndex)
    ) {
      newestByKey.set(key, candidate);
    }
  });

  const dates = Array.from(practiceDates).sort();
  const statuses = () => ({ Present: 0, Tardy: 0, Excused: 0, Absent: 0 });
  const dailyByDate = new Map(
    dates.map(date => [
      date,
      {
        date,
        expected: selectedRoster.length,
        recorded: 0,
        missing: selectedRoster.length,
        statuses: statuses(),
      },
    ])
  );
  const swimmerById = new Map(
    selectedRoster.map(swimmer => [
      String(swimmer.id),
      {
        id: swimmer.id,
        name: swimmer.name,
        level: swimmer.level,
        gender: swimmer.gender,
        recorded: 0,
        missing: dates.length,
        statuses: statuses(),
      },
    ])
  );

  newestByKey.forEach(record => {
    const daily = dailyByDate.get(record.date);
    const swimmer = swimmerById.get(String(record.id));
    daily.recorded++;
    daily.missing--;
    daily.statuses[record.status]++;
    swimmer.recorded++;
    swimmer.missing--;
    swimmer.statuses[record.status]++;
  });

  const withRate = item => ({
    ...item,
    attendanceRate: provisionalAttendanceRate_(item.statuses, item.recorded),
  });
  const daily = Array.from(dailyByDate.values()).map(withRate);
  const swimmers = Array.from(swimmerById.values()).map(withRate);
  const watchList = swimmers
    .filter(swimmer => swimmer.attendanceRate !== null && swimmer.attendanceRate <= 0.9)
    .sort(
      (first, second) =>
        first.attendanceRate - second.attendanceRate ||
        first.name.localeCompare(second.name)
    );
  const totals = daily.reduce(
    (result, day) => {
      result.recorded += day.recorded;
      result.missing += day.missing;
      ATTENDANCE_STATUSES.forEach(status => {
        result.statuses[status] += day.statuses[status];
      });
      return result;
    },
    { recorded: 0, missing: 0, statuses: statuses() }
  );

  return {
    startDate: effectiveStartDate,
    endDate,
    level: selectedLevel,
    rosterCount: selectedRoster.length,
    unknownSquadCount: selectedRoster.filter(s => s.level === 'Unknown').length,
    duplicateRecords,
    invalidRecords,
    unknownSwimmerRecords,
    totals: withRate(totals),
    daily,
    swimmers,
    watchList,
    ratePolicy:
      'Practice days have recorded attendance. Provisional rate: (Present + Tardy + Excused) / recorded rows; missing records are excluded.',
  };
}

function provisionalAttendanceRate_(statuses, recorded) {
  if (!recorded) return null;
  return (statuses.Present + statuses.Tardy + statuses.Excused) / recorded;
}

function upsertAttendance(
  yyyy_mm_dd,
  attendanceArray /* [{id, name, status, level, gender}] */
) {
  const ss = getAttendanceSpreadsheet_();
  const sh = ensureAttendanceHeader(
    ss.getSheetByName(SHEET_NAMES_ATTENDANCE.attendance)
  );

  const range = sh.getDataRange();
  const values = range.getValues();
  const header = values.shift();
  const idx = indexMap(header);

  // One row per date and immutable swimmer ID.
  const keyOf = (d, id) => `${d}::${id}`;
  const rowIndexByKey = new Map();
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const d = toDateString(val(r, idx, ATTEND_HEADERS.date));
    const id = String(val(r, idx, ATTEND_HEADERS.id) ?? '').trim();
    if (d && id) rowIndexByKey.set(keyOf(d, id), i + 2);
  }

  const nowIso = new Date().toISOString();
  const appendRows = [];

  attendanceArray.forEach(it => {
    const id = String(it.id || '').trim();
    if (!id) return;
    const k = keyOf(yyyy_mm_dd, id);
    const row = rowIndexByKey.get(k);
    const status = normalizeAttendanceStatus_(it.status);
    if (row) {
      const existingRow = values[row - 2];
      existingRow[idx[ATTEND_HEADERS.status]] = status;
      existingRow[idx[ATTEND_HEADERS.name]] = it.name ?? '';
      existingRow[idx[ATTEND_HEADERS.level]] = it.level ?? '';
      existingRow[idx[ATTEND_HEADERS.gender]] = it.gender ?? '';
      existingRow[idx[ATTEND_HEADERS.ts]] = nowIso;
    } else {
      const rowVals = Array(header.length).fill('');
      rowVals[idx[ATTEND_HEADERS.date]] = yyyy_mm_dd;
      rowVals[idx[ATTEND_HEADERS.id]] = id;
      rowVals[idx[ATTEND_HEADERS.status]] = status;
      rowVals[idx[ATTEND_HEADERS.name]] = it.name ?? '';
      rowVals[idx[ATTEND_HEADERS.level]] = it.level ?? '';
      rowVals[idx[ATTEND_HEADERS.gender]] = it.gender ?? '';
      rowVals[idx[ATTEND_HEADERS.ts]] = nowIso;
      appendRows.push(rowVals);
    }
  });

  if (values.length)
    sh.getRange(2, 1, values.length, header.length).setValues(values);
  if (appendRows.length) {
    sh.getRange(
      sh.getLastRow() + 1,
      1,
      appendRows.length,
      header.length
    ).setValues(appendRows);
  }

  return { ok: true, updated: attendanceArray.length };
}

// ----- helpers -----
function ensureAttendanceHeader(sh) {
  if (!sh) {
    // Create the sheet if it doesn't exist
    const ss = getAttendanceSpreadsheet_();
    sh = ss.insertSheet(SHEET_NAMES_ATTENDANCE.attendance);
  }

  const lastCol = sh.getLastColumn();
  if (lastCol === 0) {
    writeAttendanceHeader_(sh);
    return sh;
  }

  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (!isCurrentAttendanceHeader_(header)) {
    throw new Error(
      'Master Attendance still uses the legacy format. Choose Attendance > Initialize Attendance Status Tracking first.'
    );
  }

  return sh;
}

function initializeAttendanceStatusTracking() {
  const result = initializeAttendanceStatusTrackingCore_();
  SpreadsheetApp.getUi().alert(
    result.alreadyCurrent
      ? 'Attendance is ready for Present, Absent, Excused, and Tardy statuses.'
      : `Attendance migration complete: ${result.migratedCount} record(s) converted. ${result.unmatchedCount} unmatched legacy record(s) remain in the hidden archive.`
  );
}

function runAttendanceStatusMigration() {
  return initializeAttendanceStatusTrackingCore_();
}

function repairEmptyAttendanceStatusTracking_() {
  const spreadsheet = getAttendanceSpreadsheet_();
  let attendance = spreadsheet.getSheetByName(
    SHEET_NAMES_ATTENDANCE.attendance
  );
  if (!attendance) {
    attendance = spreadsheet.insertSheet(SHEET_NAMES_ATTENDANCE.attendance);
  }
  if (attendance.getLastRow() > 1) return false;

  const header = attendance.getLastColumn()
    ? attendance
        .getRange(1, 1, 1, attendance.getLastColumn())
        .getDisplayValues()[0]
    : [];
  if (isCurrentAttendanceHeader_(header)) return false;

  attendance.clear();
  writeAttendanceHeader_(attendance);
  formatAttendanceSheet_(attendance);
  return true;
}

function initializeAttendanceStatusTrackingCore_() {
  const spreadsheet = getAttendanceSpreadsheet_();
  const roster = spreadsheet.getSheetByName(SHEET_NAMES_ATTENDANCE.roster);
  if (!roster || roster.getLastRow() < 2) {
    throw new Error(
      'Initialize the streamlined Swimmers roster before attendance.'
    );
  }
  const rosterByName = getRosterByName_(roster);
  let attendance = spreadsheet.getSheetByName(
    SHEET_NAMES_ATTENDANCE.attendance
  );
  if (!attendance)
    attendance = spreadsheet.insertSheet(SHEET_NAMES_ATTENDANCE.attendance);

  const currentValues = attendance.getDataRange().getValues();
  const currentHeader = currentValues[0] || [];
  if (
    attendance.getLastColumn() === 0 ||
    isCurrentAttendanceHeader_(currentHeader)
  ) {
    if (attendance.getLastColumn() === 0) writeAttendanceHeader_(attendance);
    formatAttendanceSheet_(attendance);
    return {
      ok: true,
      alreadyCurrent: true,
      migratedCount: 0,
      unmatchedCount: 0,
    };
  }

  const archive = attendance
    .copyTo(spreadsheet)
    .setName(
      `Master Attendance Legacy ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmmss')}`
    );
  archive.hideSheet();
  const legacyIndex = indexMap(currentHeader);
  const migratedRows = [];
  let unmatched = 0;
  currentValues.slice(1).forEach(row => {
    const date = toDateString(val(row, legacyIndex, 'Date'));
    const name = String(val(row, legacyIndex, 'Name') || '').trim();
    if (!date || !name) return;
    const swimmer = rosterByName.get(name.toLocaleLowerCase());
    if (!swimmer) {
      unmatched++;
      return;
    }
    migratedRows.push([
      date,
      swimmer.id,
      toBool(val(row, legacyIndex, 'Excused'))
        ? 'Excused'
        : toBool(val(row, legacyIndex, 'Present'))
          ? 'Present'
          : 'Absent',
      swimmer.name,
      swimmer.level,
      swimmer.gender,
      val(row, legacyIndex, 'Timestamp') || new Date().toISOString(),
    ]);
  });

  attendance.clear();
  writeAttendanceHeader_(attendance);
  if (migratedRows.length)
    attendance
      .getRange(2, 1, migratedRows.length, migratedRows[0].length)
      .setValues(migratedRows);
  formatAttendanceSheet_(attendance);
  return {
    ok: true,
    alreadyCurrent: false,
    migratedCount: migratedRows.length,
    unmatchedCount: unmatched,
  };
}

function writeAttendanceHeader_(sheet) {
  sheet
    .getRange(1, 1, 1, 7)
    .setValues([
      [
        ATTEND_HEADERS.date,
        ATTEND_HEADERS.id,
        ATTEND_HEADERS.status,
        ATTEND_HEADERS.name,
        ATTEND_HEADERS.level,
        ATTEND_HEADERS.gender,
        ATTEND_HEADERS.ts,
      ],
    ]);
}

function isCurrentAttendanceHeader_(header) {
  return (
    String(header[0] || '').trim() === ATTEND_HEADERS.date &&
    String(header[1] || '').trim() === ATTEND_HEADERS.id &&
    String(header[2] || '').trim() === ATTEND_HEADERS.status
  );
}

function formatAttendanceSheet_(sheet) {
  sheet
    .getRange(1, 1, 1, 7)
    .setFontWeight('bold')
    .setBackground('#1c4587')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet
    .getRange(2, 3, Math.max(sheet.getMaxRows() - 1, 1), 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(ATTENDANCE_STATUSES)
        .setAllowInvalid(false)
        .build()
    );
  sheet.setColumnWidth(1, 105);
  sheet.setColumnWidth(2, 240);
  sheet.setColumnWidth(3, 105);
  sheet.setColumnWidth(4, 190);
  applySquadRowColorsToSheet_(sheet);
}

function getRosterByName_(roster) {
  const values = roster.getDataRange().getValues();
  const index = indexMap(values[0]);
  const result = new Map();
  values.slice(1).forEach(row => {
    const name = String(val(row, index, ROSTER_HEADERS.name) || '').trim();
    const id = String(val(row, index, ROSTER_HEADERS.id) || '').trim();
    if (!name || !id) return;
    result.set(name.toLocaleLowerCase(), {
      id,
      name,
      level: val(row, index, ROSTER_HEADERS.level),
      gender: val(row, index, ROSTER_HEADERS.gender),
    });
  });
  return result;
}

function normalizeAttendanceStatus_(status) {
  return strictAttendanceStatus_(status) || 'Absent';
}

function strictAttendanceStatus_(status) {
  const value = String(status || '')
    .trim()
    .toLowerCase();
  if (value === 'unexcused' || value === 'unexcused absence') return 'Absent';
  return (
    ATTENDANCE_STATUSES.find(candidate => candidate.toLowerCase() === value) ||
    null
  );
}

function indexMap(header) {
  const map = {};
  header.forEach((h, i) => {
    map[String(h).trim()] = i;
  });
  return map;
}

function val(row, idx, key) {
  const i = idx[key];
  return i === undefined ? '' : row[i];
}

function toBool(v) {
  if (typeof v === 'boolean') return v;
  const s = String(v).toLowerCase();
  return s === 'true' || s === 'y' || s === 'yes' || s === '1';
}

function toDateString(v) {
  if (!v) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  // strings like "2025-08-18"
  const s = String(v).trim();
  // Normalize if needed
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? s : '';
}

// Exposed to client
function api_getRosterAndAttendance(yyyy_mm_dd) {
  const roster = getRosterSorted();
  const attendanceById = getAttendanceForDate(yyyy_mm_dd);
  const merged = roster.map(r => ({
    id: r.id,
    name: r.name,
    level: r.level,
    gender: r.gender,
    status: attendanceById[r.id] || null,
  }));
  return { date: yyyy_mm_dd, roster: merged };
}

function api_saveAttendance(
  yyyy_mm_dd,
  attendanceList /* [{id, name, status, level, gender}] */
) {
  return upsertAttendance(yyyy_mm_dd, attendanceList);
}

function api_getAttendanceDashboard(startDate, endDate, level) {
  return getAttendanceDashboard(startDate, endDate, level);
}

function refreshAttendanceDashboardSheet() {
  const spreadsheet = getAttendanceSpreadsheet_();
  const attendance = spreadsheet.getSheetByName(
    SHEET_NAMES_ATTENDANCE.attendance
  );
  if (!attendance || attendance.getLastRow() < 2)
    throw new Error('No attendance records are available.');

  const dates = attendance
    .getRange(2, 1, attendance.getLastRow() - 1, 1)
    .getValues()
    .flat()
    .map(toDateString)
    .filter(Boolean)
    .sort();
  const dashboard = getAttendanceDashboard(dates[0], dates[dates.length - 1], 'All');
  const name = 'Attendance Dashboard';
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.clear();
  sheet.getRange('A1').setValue('Attendance Dashboard').setFontSize(16).setFontWeight('bold');
  sheet.getRange('A2').setValue(dashboard.ratePolicy);
  sheet.getRange('A4:I4').setValues([[
    'Date',
    'Present',
    'Tardy',
    'Excused',
    'Absent',
    'Recorded',
    'Missing',
    'Expected',
    'Provisional Rate',
  ]]).setFontWeight('bold');
  const rows = dashboard.daily.map(day => [
    day.date,
    day.statuses.Present,
    day.statuses.Tardy,
    day.statuses.Excused,
    day.statuses.Absent,
    day.recorded,
    day.missing,
    day.expected,
    day.attendanceRate,
  ]);
  if (rows.length) sheet.getRange(5, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(5, 9, Math.max(rows.length, 1), 1).setNumberFormat('0.0%');
  sheet.setFrozenRows(4);
  sheet.autoResizeColumns(1, 9);
  return { ok: true, rows: rows.length };
}
