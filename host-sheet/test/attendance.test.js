const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = process.argv[2] || path.resolve(__dirname, '../..');
const source = file =>
  fs.readFileSync(path.join(ROOT, 'host-sheet/src', file), 'utf8');

let failures = 0;
function check(label, actual, expected) {
  const pass = JSON.stringify(actual) === JSON.stringify(expected);
  if (!pass) failures++;
  console.log(`${pass ? 'PASS' : 'FAIL'}  ${label}`);
  if (!pass) console.log('  got ', actual, '\n  want', expected);
}

const server = {
  console,
  Date,
  Map,
  Set,
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: key => server.__properties[key] || null,
    }),
  },
  SpreadsheetApp: {},
  Session: {
    getScriptTimeZone: () => 'UTC',
    getActiveUser: () => ({ getEmail: () => server.__activeEmail }),
  },
  Utilities: {
    formatDate: date => date.toISOString().slice(0, 10),
  },
};
server.__properties = {};
server.__activeEmail = '';
server.globalThis = server;
vm.createContext(server);
vm.runInContext(source('Attendance.gs'), server, { filename: 'Attendance.gs' });
vm.runInContext(
  'globalThis.aggregateAttendanceDashboard_ = aggregateAttendanceDashboard_;' +
    'globalThis.getAttendanceCoachAccess_ = getAttendanceCoachAccess_;' +
    'globalThis.strictAttendanceStatus_ = strictAttendanceStatus_;',
  server
);

server.__properties.ATTENDANCE_COACH_EMAILS =
  'Coach@Example.com; owner@example.com';
server.__activeEmail = 'coach@example.com';
check(
  'configured coach email is authorized case-insensitively',
  server.getAttendanceCoachAccess_().authorized,
  true
);
server.__activeEmail = 'other@example.com';
check(
  'unlisted signed-in account is denied',
  server.getAttendanceCoachAccess_().authorized,
  false
);
server.__activeEmail = '';
check(
  'anonymous session is denied',
  server.getAttendanceCoachAccess_().authorized,
  false
);
server.__properties.ATTENDANCE_COACH_EMAILS = '';
server.__activeEmail = 'coach@example.com';
check(
  'missing allowlist configuration fails closed',
  server.getAttendanceCoachAccess_().authorized,
  false
);

const roster = [
  { id: 'v1', name: 'Varsity One', level: 'Varsity', gender: 'F' },
  { id: 'j1', name: 'JV One', level: 'JV', gender: 'M' },
  { id: 'u1', name: 'Unknown One', level: 'Unknown', gender: 'F' },
];
const records = [
  {
    date: '2026-09-21',
    id: 'v1',
    status: 'Absent',
    timestamp: '2026-09-21T10:00:00Z',
  },
  {
    date: '2026-09-21',
    id: 'v1',
    status: 'Tardy',
    timestamp: '2026-09-21T11:00:00Z',
  },
  {
    date: '2026-09-21',
    id: 'j1',
    status: 'Present',
    timestamp: '2026-09-21T10:00:00Z',
  },
  {
    date: '2026-09-22',
    id: 'u1',
    status: 'Excused',
    timestamp: '2026-09-22T10:00:00Z',
  },
  {
    date: '2026-09-22',
    id: 'missing-roster',
    status: 'Present',
    timestamp: '2026-09-22T10:00:00Z',
  },
];
const all = server.aggregateAttendanceDashboard_(
  roster,
  records,
  '2026-09-21',
  '2026-09-22',
  'All'
);
check('newest duplicate wins', all.daily[0].statuses.Tardy, 1);
check('duplicate rows counted', all.duplicateRecords, 1);
check(
  'missing records stay separate from Absent',
  [all.totals.statuses.Absent, all.totals.missing],
  [0, 3]
);
check(
  'Unknown squad included in All',
  [all.rosterCount, all.unknownSquadCount],
  [3, 1]
);
check('orphan attendance row reported', all.unknownSwimmerRecords, 1);
check(
  'provisional rate includes Tardy and Excused',
  all.totals.attendanceRate,
  1
);

const varsity = server.aggregateAttendanceDashboard_(
  roster,
  records,
  '2026-09-21',
  '2026-09-22',
  'Varsity'
);
check(
  'Varsity filter excludes JV and Unknown',
  [varsity.rosterCount, varsity.totals.recorded, varsity.totals.missing],
  [1, 1, 1]
);
check(
  'filtered-out roster rows are not reported as orphans',
  varsity.unknownSwimmerRecords,
  1
);

const corrected = server.aggregateAttendanceDashboard_(
  roster,
  [
    { date: '2026-09-18', id: 'v1', status: 'Present' },
    {
      date: '2026-09-21',
      id: 'v1',
      status: 'Excused',
      timestamp: '2026-09-21T10:00:00Z',
    },
    {
      date: '2026-09-21',
      id: 'v1',
      status: 'Absent',
      timestamp: '2026-09-21T11:00:00Z',
    },
  ],
  '2026-09-18',
  '2026-09-21',
  'All'
);
check(
  'days without any attendance are excluded',
  corrected.daily.map(day => day.date),
  ['2026-09-18', '2026-09-21']
);
check(
  'corrected absence lowers a swimmer rate',
  [corrected.swimmers[0].attendanceRate, corrected.swimmers[0].statuses.Absent],
  [0.5, 1]
);

check(
  'unexcused labels map to Absent without accepting unrelated statuses',
  [
    server.strictAttendanceStatus_('Unexcused'),
    server.strictAttendanceStatus_('Unexcused Absence'),
    server.strictAttendanceStatus_('Unknown'),
  ],
  ['Absent', 'Absent', null]
);
const literalUnexcused = server.aggregateAttendanceDashboard_(
  roster,
  [
    {
      date: '2026-09-07',
      id: 'v1',
      status: server.strictAttendanceStatus_('Unexcused'),
    },
    { date: '2026-09-18', id: 'v1', status: 'Present' },
  ],
  '',
  '2026-09-27',
  'All'
);
check(
  'literal unexcused absence lowers rate rather than disappearing',
  [
    literalUnexcused.swimmers[0].attendanceRate,
    literalUnexcused.invalidRecords,
  ],
  [0.5, 0]
);

const olderCorrection = [
  {
    date: '2026-09-07',
    id: 'v1',
    status: 'Excused',
    timestamp: '2026-09-07T10:00:00Z',
  },
  {
    date: '2026-09-07',
    id: 'v1',
    status: 'Absent',
    timestamp: '2026-09-07T11:00:00Z',
  },
  { date: '2026-09-18', id: 'v1', status: 'Present' },
];
const season = server.aggregateAttendanceDashboard_(
  roster,
  olderCorrection,
  '',
  '2026-09-27',
  'All'
);
check(
  'default range includes an older corrected absence',
  [season.startDate, season.swimmers[0].attendanceRate],
  ['2026-09-07', 0.5]
);
const recent = server.aggregateAttendanceDashboard_(
  roster,
  olderCorrection,
  '2026-09-14',
  '2026-09-27',
  'All'
);
check(
  'narrower range excludes earlier absence',
  recent.swimmers[0].attendanceRate,
  1
);

const practiceDays = [
  '2026-09-07',
  '2026-09-08',
  '2026-09-09',
  '2026-09-10',
  '2026-09-11',
  '2026-09-14',
  '2026-09-15',
  '2026-09-16',
  '2026-09-17',
  '2026-09-18',
];
const watchRoster = roster.concat({
  id: 'no-records',
  name: 'No Records',
  level: 'Varsity',
  gender: 'M',
});
const watchRecords = practiceDays.map((date, sessionIndex) => ({
  date,
  id: 'v1',
  status: sessionIndex === 3 ? 'Absent' : 'Present',
}));
watchRecords.push(
  { date: '2026-09-07', id: 'j1', status: 'Present' },
  { date: '2026-09-18', id: 'j1', status: 'Absent' },
  { date: '2026-09-07', id: 'u1', status: 'Present' }
);
const watched = server.aggregateAttendanceDashboard_(
  watchRoster,
  watchRecords,
  '',
  '2026-09-27',
  'All'
);
check(
  'watch list includes rates at and below 90%, but not 100% or N/A',
  watched.watchList.map(swimmer => [swimmer.id, swimmer.attendanceRate]),
  [
    ['j1', 0.5],
    ['v1', 0.9],
  ]
);
check(
  'no-practice days do not add missing records',
  [watched.daily.length, watched.totals.missing],
  [10, 27]
);

const stateSource = source('AttendanceState.html')
  .replace(/^<script>\s*/, '')
  .replace(/\s*<\/script>\s*$/, '');
const client = { console };
client.globalThis = client;
vm.createContext(client);
vm.runInContext(stateSource, client, { filename: 'AttendanceState.html' });
const model = client.AttendanceEntryState;
const state = model.create('2026-09-21');
const first = model.beginLoad(state, '2026-09-21');
model.applyLoad(state, first, { date: '2026-09-21', roster });
model.setStatus(state, 'v1', 'Tardy');
model.setStatus(state, 'j1', 'Present');
check(
  'edits across squad switches share one dirty payload',
  model.savePayload(state).map(row => [row.id, row.status]),
  [
    ['v1', 'Tardy'],
    ['j1', 'Present'],
  ]
);
check(
  'untouched Unknown swimmer is not default-written',
  model.savePayload(state).some(row => row.id === 'u1'),
  false
);

const stale = model.beginLoad(state, '2026-09-22');
const latest = model.beginLoad(state, '2026-09-23');
check(
  'stale date response is ignored',
  model.applyLoad(state, stale, { date: '2026-09-22', roster: [] }),
  false
);
check(
  'latest date response is accepted',
  model.applyLoad(state, latest, { date: '2026-09-23', roster }),
  true
);
const back = model.beginLoad(state, '2026-09-21');
model.applyLoad(state, back, { date: '2026-09-21', roster });
check(
  'unsaved edits survive date changes',
  model.savePayload(state).map(row => row.id),
  ['v1', 'j1']
);
model.markSaved(state, model.savePayload(state));
check('saved edits clear dirty state', model.hasUnsaved(state), false);

const uiElements = new Map();
function makeElement(id) {
  return {
    value: '',
    children: [],
    listeners: {},
    classList: { add() {}, remove() {}, toggle() {} },
    addEventListener(event, handler) {
      this.listeners[event] = handler;
    },
    querySelectorAll() {
      return [];
    },
    appendChild(child) {
      this.children.push(child);
    },
    get innerHTML() {
      return this.markup || '';
    },
    set innerHTML(markup) {
      this.markup = markup;
      if (id === 'dashboardContent') {
        ['watchRows', 'dailyRows', 'swimmerRows'].forEach(childId =>
          uiElements.set(childId, makeElement(childId))
        );
      }
    },
  };
}
function uiElement(id) {
  if (!uiElements.has(id)) uiElements.set(id, makeElement(id));
  return uiElements.get(id);
}
uiElement('date').value = '2026-09-27';
uiElement('dashboardEnd').value = '2026-09-27';
const dashboardTab = makeElement('dashboardTab');
dashboardTab.dataset = { view: 'dashboard' };
const scriptRun = {
  withSuccessHandler(handler) {
    this.success = handler;
    return this;
  },
  withFailureHandler() {
    return this;
  },
  api_getRosterAndAttendance() {},
  api_getAttendanceDashboard(startDate, endDate, level) {
    this.request = [startDate, endDate, level];
    this.success(watched);
  },
};
let pendingChanges = false;
const ui = {
  document: {
    getElementById: uiElement,
    createElement: () => makeElement(''),
    querySelectorAll: selector =>
      selector === '.view-tab' ? [dashboardTab] : [],
  },
  AttendanceEntryState: { ...model, hasUnsaved: () => pendingChanges },
  google: { script: { run: scriptRun } },
  setTimeout() {},
};
vm.createContext(ui);
vm.runInContext(
  source('AttendanceUI.js.html')
    .replace(/^<script>\s*/, '')
    .replace(/\s*<\/script>\s*$/, ''),
  ui,
  { filename: 'AttendanceUI.js.html' }
);
dashboardTab.listeners.click();
check('dashboard requests all recorded dates by default', scriptRun.request, [
  '',
  '2026-09-27',
  'All',
]);
check(
  'dashboard displays the resolved start date',
  uiElement('dashboardStart').value,
  '2026-09-07'
);
check(
  'coach watch list renders lowest rate first',
  uiElement('watchRows').children.map(row => [
    row.children[0].children[0].textContent,
    row.children[0].children[1].textContent,
  ]),
  [
    ['JV One - JV', '50%'],
    ['Varsity One - Varsity', '90%'],
  ]
);
check(
  'daily view shows only recorded practices',
  uiElement('dailyRows').children.length,
  10
);
pendingChanges = true;
dashboardTab.listeners.click();
check(
  'dashboard warns about unsaved attendance changes',
  uiElement('dashboardContent').innerHTML.includes(
    'Unsaved attendance changes'
  ),
  true
);

vm.runInContext(source('AttendanceReport.gs'), server, {
  filename: 'AttendanceReport.gs',
});
vm.runInContext(
  'globalThis.buildFinalAttendanceReportData_ = buildFinalAttendanceReportData_;' +
    'globalThis.finalAttendanceWeekGrid_ = finalAttendanceWeekGrid_;' +
    'globalThis.formatFinalAttendancePercent_ = formatFinalAttendancePercent_;',
  server
);
const finalRoster = [
  { id: 'a', name: 'At Ninety', level: 'JV', gender: 'F', active: true },
  { id: 'b', name: 'Below', level: 'Varsity', gender: 'M', active: true },
  { id: 'c', name: 'Inactive', level: 'JV', gender: 'M', active: false },
];
const finalRecords = [];
for (let day = 1; day <= 10; day++) {
  const date = `2026-09-${String(day).padStart(2, '0')}`;
  finalRecords.push({
    date,
    id: 'a',
    status: day === 1 ? 'Absent' : day === 2 ? 'Tardy' : 'Present',
    timestamp: '2026-09-01T00:00:00Z',
  });
  finalRecords.push({
    date,
    id: 'b',
    status: day <= 2 ? 'Absent' : 'Present',
    timestamp: '2026-09-01T00:00:00Z',
  });
}
// Excused is neutral; a newer re-save overrides the older Absent row.
finalRecords.push({ date: '2026-09-11', id: 'a', status: 'Excused', timestamp: '2026-09-01T00:00:00Z' });
finalRecords.push({ date: '2026-09-01', id: 'b', status: 'Excused', timestamp: '2026-09-02T00:00:00Z' });
const finalReport = server.buildFinalAttendanceReportData_(finalRoster, finalRecords, 0.9);
const finalById = id => finalReport.swimmers.find(s => s.id === id);
check(
  'exactly 90% letters; tardy attends, excused is neutral',
  [finalById('a').attended, finalById('a').counted, finalById('a').met, finalById('a').counts.Excused],
  [9, 10, true, 1]
);
check(
  'newest re-save wins and short swimmer reports shortfall',
  [finalById('b').counted, finalById('b').met, finalById('b').requiredAttended, finalById('b').shortfall, finalReport.duplicateRecords],
  [9, false, 9, 1, 1]
);
check(
  'swimmer without records is not evaluated',
  [finalById('c').letterStatus, finalReport.totals.met, finalReport.totals.notEvaluated],
  ['Not Evaluated', 1, 1]
);
check(
  'percent display never rounds up to the threshold',
  server.formatFinalAttendancePercent_(0.8999),
  '89.9%'
);
check(
  'week grid marks team practices missing from a swimmer list',
  server.finalAttendanceWeekGrid_(
    [{ date: '2026-09-07', status: 'Present' }, { date: '2026-09-09', status: 'Excused' }],
    ['2026-09-07', '2026-09-08', '2026-09-09']
  ).rows,
  [['Sep 7', 'P', '—', 'E']]
);

if (failures) process.exitCode = 1;
else console.log('\nAll attendance tests passed.');
