// Exercises the standard-meet evaluation core outside Apps Script.
//
//   node host-sheet/test/evaluation.test.js .
//
// Apps Script has no local test runner, and the load/violation/colour rules are
// the part of this feature that is easiest to get quietly wrong. This loads the
// real .gs sources into a vm context, stubs the handful of Google globals they
// touch at load time, and swaps the sheet-reading functions for in-memory
// fakes -- so the rules are checked against the actual shipping code rather
// than a copy of it.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = process.argv[2];
const read = f => fs.readFileSync(path.join(ROOT, 'host-sheet/src', f), 'utf8');

const sandbox = {
  console,
  SpreadsheetApp: {
    getActive: () => null,
    newDataValidation: () => {
      const b = {
        requireValueInList: () => b,
        requireNumberBetween: () => b,
        setAllowInvalid: () => b,
        build: () => ({}),
      };
      return b;
    },
    newConditionalFormatRule: () => {
      const b = {
        whenTextEqualTo: () => b,
        whenFormulaSatisfied: () => b,
        setBackground: () => b,
        setRanges: () => b,
        build: () => ({}),
      };
      return b;
    },
    getUi: () => ({ alert: () => {} }),
    flush: () => {},
    BorderStyle: { SOLID: 'SOLID' },
  },
  Utilities: { formatDate: () => '2026-08-20' },
  Session: { getScriptTimeZone: () => 'UTC' },
};
sandbox.globalThis = sandbox;
vm.createContext(sandbox);

vm.runInContext(
  read('RelayOptimizer.gs') + '\n' + read('StandardMeetOptimizer.gs'),
  sandbox,
  { filename: 'combined.gs' }
);

// Top-level const in a vm script lives in the context's global lexical scope,
// not on the global object, so bridge the ones the assertions need.
vm.runInContext(
  'globalThis.STANDARD_MEET_V1_COLORS = STANDARD_MEET_V1_COLORS;',
  sandbox
);

// ---- fakes -----------------------------------------------------------------
const CONSTRAINTS = {
  optionAIndividual: 1,
  optionARelay: 3,
  optionBIndividual: 2,
  optionBRelay: 2,
  allowVarsityInJv: true,
  allowJvInVarsity: true,
  crossLevelFillAfterSameLevel: true,
};

let ROSTER = [];
let UNAVAILABLE = new Set();
let CONFIG = [];

vm.runInContext(
  `
  standardMeetV1ReadConstraints_ = () => __CONSTRAINTS;
  standardMeetV1ReadExceptions_ = () => ({
    unavailable: __UNAVAILABLE,
    varsityInJv: new Set(),
    jvInVarsity: new Set(),
  });
  standardMeetV1ReadConfig_ = () => __CONFIG;
  readRelayV1Swimmers_ = () => __ROSTER;
`,
  sandbox
);

const SHEET = { getSheetByName: () => ({}) };

function swimmer(name, level, gender) {
  return {
    id: 'id-' + name.toLowerCase().replace(/\W+/g, '-'),
    name,
    level,
    gender,
    active: true,
    grade: '11',
    times: new Map(),
    jvRank: Infinity,
  };
}

// Builds one assignments row in STANDARD_MEET_V1_ASSIGNMENT_HEADERS order.
function row(event, type, level, gender, entry, legs) {
  const r = new Array(23).fill('');
  r[0] = `${event} | ${level} | ${gender} | ${entry}`;
  r[1] = 1;
  r[2] = event;
  r[3] = type;
  r[4] = level;
  r[5] = gender;
  r[6] = entry;
  r[7] = false;
  const ID = [8, 11, 14, 17];
  const NAME = [9, 12, 15, 18];
  legs.forEach((leg, i) => {
    if (!leg) return;
    r[NAME[i]] = leg.display;
    r[ID[i]] = leg.id || '';
  });
  return r;
}

function evaluate(rows) {
  sandbox.__CONSTRAINTS = CONSTRAINTS;
  sandbox.__UNAVAILABLE = UNAVAILABLE;
  sandbox.__CONFIG = CONFIG;
  sandbox.__ROSTER = ROSTER;
  return sandbox.standardMeetV1Evaluate_(SHEET, rows);
}

// ---- scenario --------------------------------------------------------------
const ace = swimmer('Ace Garcia', 'Varsity', 'M');
const roy = swimmer('Connor Roy', 'Varsity', 'M');
const dodds = swimmer('Beckham Dodds', 'JV', 'M');
const blood = swimmer('Alex Blood', 'JV', 'M');
const bench = swimmer('Never Swims', 'JV', 'M');
const out = swimmer('Sick Kid', 'Varsity', 'M');
ROSTER = [ace, roy, dodds, blood, bench, out];
UNAVAILABLE = new Set([sandbox.relayV1NameKey_('Sick Kid')]);

CONFIG = [
  { event: '200 Medley Relay', type: 'Relay', level: 'Varsity', gender: 'M', legs: ['a', 'b', 'c', 'd'] },
  { event: '50 Free', type: 'Individual', level: 'Varsity', gender: 'M', legs: [] },
  { event: '100 Free', type: 'Individual', level: 'Varsity', gender: 'M', legs: [] },
  { event: '100 IM', type: 'Individual', level: 'JV', gender: 'M', legs: [] },
  { event: '50 Fly', type: 'Individual', level: 'JV', gender: 'M', legs: [] },
  { event: '200 Free', type: 'Individual', level: 'JV', gender: 'M', legs: [] },
];

const L = s => ({ display: s.name, id: s.id });
const rows = [
  // Ace: 1 relay + 2 individual = over (Option A allows 1I+3R, Option B 2I+2R;
  // 2I+1R is legal under B). Add a third individual to break it.
  row('200 Medley Relay', 'Relay', 'Varsity', 'M', 1, [
    L(ace), L(blood), { display: 'Big Bird' }, L(out),
  ]),
  row('50 Free', 'Individual', 'Varsity', 'M', 1, [L(ace)]),
  row('100 Free', 'Individual', 'Varsity', 'M', 1, [L(ace)]),
  row('200 Free', 'Individual', 'Varsity', 'M', 1, [L(ace)]),
  // JV swimmer over the same limits -> purple.
  row('100 IM', 'Individual', 'JV', 'M', 1, [L(dodds)]),
  row('50 Fly', 'Individual', 'JV', 'M', 1, [L(dodds)]),
  row('200 Free', 'Individual', 'JV', 'M', 1, [L(dodds)]),
];

const report = evaluate(rows);
const C = sandbox.STANDARD_MEET_V1_COLORS;
const name = c =>
  Object.keys(C).find(k => C[k] === c) || c;

let failures = 0;
function check(label, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (!ok) failures++;
  console.log(
    `${ok ? 'PASS' : 'FAIL'}  ${label}\n        got ${JSON.stringify(actual)}` +
      (ok ? '' : `\n        want ${JSON.stringify(expected)}`)
  );
}

const load = k => report.loads.get(k);
check(
  'Ace counted across relay + 3 individual',
  [load(ace.id).individual, load(ace.id).relay],
  [3, 1]
);
check(
  'write-in Big Bird is counted, not dropped',
  (() => {
    const l = load('name:' + sandbox.relayV1NameKey_('Big Bird'));
    return [!!l, l && l.relay, l && l.writeIn];
  })(),
  [true, 1, true]
);
check(
  'unavailable swimmer flagged',
  load(out.id).unavailable,
  true
);
check(
  'unavailable leg is neon pink',
  name(report.rowReports[0].colors[3]),
  'unavailable'
);
// Beckham Dodds swims 3 JV individual events -- illegal under both options,
// but JV limits are the coach's guideline rather than a rules violation.
check(
  'JV over limit is purple, not red',
  name(report.rowReports[4].colors[0]),
  'jvViolation'
);
check(
  'Varsity over limit is red (3I+1R fails both options)',
  name(report.rowReports[1].colors[0]),
  'violation'
);
check(
  '2I+1R is legal under Option B, so no violation colour',
  name(
    sandbox.standardMeetV1LoadColor_(
      { individual: 2, relay: 1, level: 'Varsity' },
      CONSTRAINTS
    )
  ),
  'nearCap'
);
check(
  'write-in cell is not coloured as a violation',
  name(report.rowReports[0].colors[2]),
  'one'
);
check(
  'unassigned lists everyone available with no events, and nobody else',
  report.unassigned.map(s => s.name),
  ['Connor Roy', 'Never Swims']
);
check(
  'the unavailable swimmer is not listed as unassigned (they are entered)',
  report.unassigned.some(s => s.name === 'Sick Kid'),
  false
);
check(
  'row violations name the swimmer and the limit',
  report.rowReports[1].violations,
  ['Ace Garcia: 3 individual + 1 relay, max is 1I+3R or 2I+2R.']
);

// Duplicate in one relay.
const dup = [
  row('200 Medley Relay', 'Relay', 'Varsity', 'M', 1, [
    L(roy), L(roy), L(ace), L(ace),
  ]),
];
const dupReport = evaluate(dup);
check(
  'same swimmer twice in one relay is flagged red',
  name(dupReport.rowReports[0].colors[0]),
  'violation'
);
check(
  'duplicate violation text',
  dupReport.rowReports[0].violations.filter(v => v.includes('twice')),
  ['Connor Roy: entered twice in this event.', 'Ace Garcia: entered twice in this event.']
);

// Empty slots.
const partial = [
  row('200 Medley Relay', 'Relay', 'Varsity', 'M', 1, [L(roy), null, null, null]),
  row('50 Free', 'Individual', 'Varsity', 'M', 1, [null]),
];
const partialReport = evaluate(partial);
check(
  'partial relay reports open legs',
  partialReport.rowReports[0].violations,
  ['3 leg(s) still open.']
);
check(
  'empty individual reads Unassigned',
  partialReport.rowReports[1].violations,
  ['Unassigned.']
);

// Colour ramp across the legal range. Walk 1I + 0..3R, the Option A shape --
// 0I+4R would be illegal (A caps relays at 3, B at 2) and correctly reads red.
const ramp = [0, 1, 2, 3].map(n =>
  name(
    sandbox.standardMeetV1LoadColor_(
      { individual: 1, relay: n, level: 'Varsity' },
      CONSTRAINTS
    )
  )
);
check('ramp over 1I + 0..3R', ramp, ['one', 'two', 'nearCap', 'atCap']);
check(
  '4 relays is illegal under both options, not merely at the cap',
  name(
    sandbox.standardMeetV1LoadColor_(
      { individual: 0, relay: 4, level: 'Varsity' },
      CONSTRAINTS
    )
  ),
  'violation'
);
check(
  '3 individual is illegal under both options',
  name(
    sandbox.standardMeetV1LoadColor_(
      { individual: 3, relay: 0, level: 'Varsity' },
      CONSTRAINTS
    )
  ),
  'violation'
);
check(
  'max total events is 4',
  sandbox.standardMeetV1MaxTotalEvents_(CONSTRAINTS),
  4
);

// JV event renaming.
check(
  'JV seeds 100 IM and 50 Fly, Varsity keeps 200 IM and 100 Fly',
  sandbox
    .standardMeetV1DefaultEvents_()
    .filter(r => [3, 5].includes(r[0]))
    .map(r => `${r[5]} ${r[3]} <- ${r[7]}`),
  [
    'Varsity 200 IM <- 200 IM',
    'Varsity 200 IM <- 200 IM',
    'JV 100 IM <- 100 IM',
    'JV 100 IM <- 100 IM',
    'Varsity 100 Fly <- 100 Fly',
    'Varsity 100 Fly <- 100 Fly',
    'JV 50 Fly <- *50 Fly',
    'JV 50 Fly <- *50 Fly',
  ]
);
check(
  'JV 500 Free and 400 Free Relay stay inactive',
  sandbox
    .standardMeetV1DefaultEvents_()
    .filter(r => r[5] === 'JV' && ['500 Free', '400 Free Relay'].includes(r[3]))
    .map(r => [r[3], r[2], r[13]]),
  [
    ['500 Free', false, 0],
    ['500 Free', false, 0],
    ['400 Free Relay', false, 0],
    ['400 Free Relay', false, 0],
  ]
);
check(
  'entry-card grid has JV distances',
  [
    sandbox.standardMeetV1IndividualGridSpot_('100 IM'),
    sandbox.standardMeetV1IndividualGridSpot_('50 Fly'),
  ],
  [
    { group: 'IM', option: '100' },
    { group: 'Butterfly', option: '50' },
  ]
);

console.log(
  failures ? `\n${failures} FAILURE(S)` : '\nAll checks passed.'
);
process.exit(failures ? 1 : 0);
