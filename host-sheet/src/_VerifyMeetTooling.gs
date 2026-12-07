/**
 * Verification harness for the Standard Meet / Relay assignment tooling.
 *
 * Run `runMeetVerification` from the Apps Script editor and read the execution
 * log. It exercises the checks in the project plan's Verification section
 * against the live sheet.
 *
 * Everything it mutates is snapshotted first and written back in a `finally`
 * block, so a completed run leaves the assignment grid exactly as it found it.
 * It deliberately calls the internal `_` helpers rather than the menu wrappers,
 * because every wrapper ends in `SpreadsheetApp.getUi().alert(...)`, which is
 * unreliable outside a spreadsheet-attached UI session.
 *
 * This file is a test fixture. It is safe to delete once verification is done.
 */

function runMeetVerification() {
  const log = [];
  const tally = { pass: 0, fail: 0, skip: 0 };

  function check(name, fn) {
    let outcome;
    try {
      outcome = fn();
    } catch (err) {
      tally.fail++;
      const where = err && err.stack ? String(err.stack).split('\n')[1] || '' : '';
      log.push(`ERROR ${name} :: ${err && err.message ? err.message : err} ${where.trim()}`);
      return;
    }
    if (outcome === true || outcome === undefined || outcome === null) {
      tally.pass++;
      log.push(`PASS  ${name}`);
    } else if (outcome === 'skip' || (outcome && outcome.skip)) {
      tally.skip++;
      log.push(`SKIP  ${name}${outcome && outcome.skip ? ` :: ${outcome.skip}` : ''}`);
    } else {
      tally.fail++;
      log.push(`FAIL  ${name} :: ${outcome}`);
    }
  }

  function info(line) {
    log.push(`      ${line}`);
  }

  const spreadsheet = SpreadsheetApp.getActive();
  const width = STANDARD_MEET_V1_ASSIGNMENT_HEADERS.length;
  const stdSheet = spreadsheet.getSheetByName(STANDARD_MEET_V1.assignments);
  const cfgSheet = spreadsheet.getSheetByName(STANDARD_MEET_V1.events);
  const relaySheet = spreadsheet.getSheetByName(RELAY_V1.assignments);

  log.push(`=== Meet tooling verification — ${new Date().toISOString()} ===`);

  // ---- 0. Preconditions -----------------------------------------------------

  check('0a Standard Meet Assignments sheet exists with data', () => {
    if (!stdSheet) return 'sheet missing';
    const n = standardMeetV1DataRowCount_(stdSheet);
    info(`standard rows=${n}`);
    return n > 0 ? true : 'no data rows';
  });

  check('0b Standard Meet Events sheet exists with config', () => {
    if (!cfgSheet) return 'sheet missing';
    const config = standardMeetV1ReadConfig_(cfgSheet);
    info(`config events=${config.length}`);
    return config.length > 0 ? true : 'no config rows';
  });

  check('0c Relay Assignments sheet exists with data', () => {
    if (!relaySheet) return { skip: 'Relay Assignments not present' };
    const n = relayV1DataRowCount_(relaySheet);
    info(`relay rows=${n}`);
    return n > 0 ? true : { skip: 'no relay data rows' };
  });

  if (!stdSheet || !cfgSheet || !standardMeetV1DataRowCount_(stdSheet)) {
    log.push('ABORT: standard meet sheets not usable.');
    Logger.log(log.join('\n'));
    return log.join('\n');
  }

  // ---- Pure-function checks (no sheet mutation) -----------------------------

  const swimmers = readRelayV1Swimmers_(spreadsheet);
  const constraints = standardMeetV1ReadConstraints_(cfgSheet);
  const exceptions = standardMeetV1ReadExceptions_(cfgSheet);
  const config = standardMeetV1ReadConfig_(cfgSheet);
  const byNameKey = new Map(swimmers.map(s => [relayV1NameKey_(s.name), s]));

  info(`roster=${swimmers.length} unavailable=${exceptions.unavailable.size} cap=${standardMeetV1MaxTotalEvents_(constraints)}`);

  // Plan step 4 — colour ramp.
  check('4a colour: unavailable outranks everything (neon pink)', () => {
    const color = standardMeetV1LoadColor_(
      { individual: 1, relay: 0, level: 'Varsity', unavailable: true }, constraints);
    return color === STANDARD_MEET_V1_COLORS.unavailable ? true : `got ${color}`;
  });

  check('4b colour: Varsity over the limit is red', () => {
    const load = { individual: 9, relay: 9, level: 'Varsity', unavailable: false };
    const color = standardMeetV1LoadColor_(load, constraints);
    return color === STANDARD_MEET_V1_COLORS.violation ? true : `got ${color}`;
  });

  check('4c colour: JV over the limit is purple, not red', () => {
    const load = { individual: 9, relay: 9, level: 'JV', unavailable: false };
    const color = standardMeetV1LoadColor_(load, constraints);
    return color === STANDARD_MEET_V1_COLORS.jvViolation ? true : `got ${color}`;
  });

  check('4d colour: at the cap is orange, one under is yellow', () => {
    const cap = standardMeetV1MaxTotalEvents_(constraints);
    // Build a legal split that reaches the cap under whichever option is larger.
    const atCapI = constraints.optionAIndividual + constraints.optionARelay >= cap
      ? constraints.optionAIndividual : constraints.optionBIndividual;
    const atCapR = cap - atCapI;
    const atCap = standardMeetV1LoadColor_(
      { individual: atCapI, relay: atCapR, level: 'Varsity', unavailable: false }, constraints);
    const under = standardMeetV1LoadColor_(
      { individual: Math.max(atCapI - 1, 0), relay: atCapR, level: 'Varsity', unavailable: false },
      constraints);
    if (atCap !== STANDARD_MEET_V1_COLORS.atCap) return `at cap got ${atCap}`;
    return under === STANDARD_MEET_V1_COLORS.nearCap ? true : `one under got ${under}`;
  });

  check('4e colour: 3 individual + 0 relay is a violation under both options', () => {
    const within = standardMeetV1WithinLimits_(3, 0, constraints);
    return within === false ? true : 'treated as legal';
  });

  // Plan step 2 — JV event names.
  check('2a JV events renamed to 100 IM and 50 Fly', () => {
    const jv = config.filter(e => e.level === 'JV').map(e => e.event);
    const missing = ['100 IM', '50 Fly'].filter(n => jv.indexOf(n) === -1);
    const stale = ['200 IM', '100 Fly'].filter(n => jv.indexOf(n) !== -1);
    info(`JV events: ${Array.from(new Set(jv)).join(', ')}`);
    if (missing.length) return `missing ${missing.join('/')} on JV`;
    if (stale.length) return `stale Varsity distance still on JV: ${stale.join('/')}`;
    return true;
  });

  check('2b JV has no 500 Free and no 400 Free Relay', () => {
    const jv = config.filter(e => e.level === 'JV' && e.active).map(e => e.event);
    const bad = ['500 Free', '400 Free Relay'].filter(n => jv.indexOf(n) !== -1);
    return bad.length ? `active JV ${bad.join('/')}` : true;
  });

  check('2c Varsity keeps 200 IM and 100 Fly', () => {
    const v = config.filter(e => e.level === 'Varsity').map(e => e.event);
    const missing = ['200 IM', '100 Fly'].filter(n => v.indexOf(n) === -1);
    return missing.length ? `Varsity missing ${missing.join('/')}` : true;
  });

  // Plan step 7 — unavailable swimmers stay selectable.
  check('7a unavailable swimmers remain in the dropdown list', () => {
    const sample = swimmers.filter(s => s.level && s.gender)[0];
    if (!sample) return { skip: 'no roster swimmer to test with' };
    const synthetic = {
      unavailable: new Set([relayV1NameKey_(sample.name)]),
      varsityInJv: new Set(),
      jvInVarsity: new Set(),
    };
    const names = standardMeetV1EligibleDropdownNames_(
      swimmers, sample.level, sample.gender, '', '50 Free', 0, constraints, synthetic);
    const present = names.some(n => relayV1NameKey_(relayV1RawSwimmerName_(n)) === relayV1NameKey_(sample.name));
    info(`sample=${sample.name} (${sample.level} ${sample.gender}) listSize=${names.length}`);
    return present ? true : `${sample.name} was filtered out of the dropdown`;
  });

  check('3a dropdown list is scoped to the row gender', () => {
    const target = config.filter(e => e.gender === 'M' || e.gender === 'F')[0];
    if (!target) return { skip: 'no single-gender event configured' };
    const names = standardMeetV1EligibleDropdownNames_(
      swimmers, target.level, target.gender, target.gradeRestriction,
      target.event, 0, constraints, exceptions);
    const wrong = names.filter(n => {
      const s = byNameKey.get(relayV1NameKey_(relayV1RawSwimmerName_(n)));
      return s && s.gender !== target.gender;
    });
    info(`${target.event} ${target.level}/${target.gender}: ${names.length} eligible`);
    return wrong.length ? `${wrong.length} wrong-gender entries e.g. ${wrong[0]}` : true;
  });

  check('3b medley legs render as "Stroke: Name"', () => {
    const medley = config.filter(e => e.type === 'Relay' && /Medley/i.test(e.event))[0];
    if (!medley) return { skip: 'no medley relay configured' };
    const names = standardMeetV1EligibleDropdownNames_(
      swimmers, medley.level, medley.gender, medley.gradeRestriction,
      medley.event, 0, constraints, exceptions);
    if (!names.length) return { skip: 'no eligible swimmers for the medley' };
    info(`medley leg 1 sample: ${names[0]}`);
    return names[0].indexOf(':') !== -1 ? true : `no stroke prefix on "${names[0]}"`;
  });

  // ---- Snapshot everything the mutating checks touch ------------------------

  function captureStd() {
    const n = standardMeetV1DataRowCount_(stdSheet);
    return { rows: n, values: n ? stdSheet.getRange(2, 1, n, width).getValues() : [] };
  }

  function captureRelay() {
    if (!relaySheet) return null;
    const n = relayV1DataRowCount_(relaySheet);
    const w = RELAY_V1_ASSIGNMENT_HEADERS.length;
    return { rows: n, width: w, values: n ? relaySheet.getRange(2, 1, n, w).getValues() : [] };
  }

  // Only the columns a coach owns. Derived columns are expected to change.
  function fingerprint(snap, legNameCols, lockCol) {
    return snap.values
      .map(row => legNameCols.map(c => String(row[c] || '')).concat([String(row[lockCol])]).join('\u001f'))
      .join('\u001e');
  }

  const stdFingerprint = snap => fingerprint(snap, STANDARD_MEET_V1_LEG_NAME_COLS_0, 7);
  const relayFingerprint = snap => fingerprint(snap, RELAY_V1_LEG_NAME_COLS_0, 5);

  const stdBefore = captureStd();
  const relayBefore = captureRelay();

  function restoreStd(snap) {
    const current = standardMeetV1DataRowCount_(stdSheet);
    if (current > snap.rows) {
      stdSheet.getRange(2 + snap.rows, 1, current - snap.rows, width).clearDataValidations().clearContent();
    }
    if (snap.rows) {
      const range = stdSheet.getRange(2, 1, snap.rows, width);
      range.clearDataValidations();
      range.setValues(snap.values);
    }
  }

  function restoreRelay(snap) {
    if (!snap || !relaySheet) return;
    const current = relayV1DataRowCount_(relaySheet);
    if (current > snap.rows) {
      relaySheet.getRange(2 + snap.rows, 1, current - snap.rows, snap.width)
        .clearDataValidations().clearContent();
    }
    if (snap.rows) {
      const range = relaySheet.getRange(2, 1, snap.rows, snap.width);
      range.clearDataValidations();
      range.setValues(snap.values);
    }
  }

  try {
    // ---- 6. Re-evaluate is non-destructive (the strongest check) -----------

    check('6  re-evaluate x3 leaves leg names and locks byte-identical', () => {
      const before = stdFingerprint(stdBefore);
      for (let i = 0; i < 3; i++) standardMeetV1RefreshAssignmentsSheet_(spreadsheet, stdSheet);
      const after = stdFingerprint(captureStd());
      if (before !== after) {
        const b = before.split('\u001e');
        const a = after.split('\u001e');
        const firstDiff = b.findIndex((row, i) => row !== a[i]);
        return `row ${firstDiff + 2} changed: "${b[firstDiff]}" -> "${a[firstDiff]}"`;
      }
      return true;
    });

    check('12 refresh does not drop conditional format rules on the summary', () => {
      const summary = spreadsheet.getSheetByName(STANDARD_MEET_V1_SUMMARY_SHEET);
      if (!summary) return { skip: 'summary sheet not built yet' };
      const before = summary.getConditionalFormatRules().length;
      standardMeetV1RefreshSwimmerSummary_(spreadsheet);
      const after = spreadsheet.getSheetByName(STANDARD_MEET_V1_SUMMARY_SHEET)
        .getConditionalFormatRules();
      const managed = after.filter(r => standardMeetV1IsManagedRule_(r)).length;
      info(`rules before=${before} after=${after.length} (managed=${managed}, other=${after.length - managed})`);
      if (after.length < before) return `rule count fell ${before} -> ${after.length}`;
      return after.length - managed > 0 || before === 0
        ? true
        : 'all non-standard-meet rules were wiped (A10 regression)';
    });

    check('8  NOT SWIMMING banner appears exactly once', () => {
      const last = stdSheet.getLastRow();
      const colA = stdSheet.getRange(1, 1, last, 1).getDisplayValues();
      const hits = colA.filter(r => String(r[0]).indexOf(STANDARD_MEET_V1_UNASSIGNED_BANNER) === 0);
      info(`banner rows=${hits.length}, dataRows=${standardMeetV1DataRowCount_(stdSheet)}, lastRow=${last}`);
      return hits.length === 1 ? true : `found ${hits.length}`;
    });

    check('9a dataRowCount stops before the NOT SWIMMING block', () => {
      const n = standardMeetV1DataRowCount_(stdSheet);
      const rows = standardMeetV1ReadDataRows_(stdSheet);
      if (rows.length !== n) return `readDataRows=${rows.length} vs count=${n}`;
      const bad = rows.filter(r => !String(r[0] || '').trim() ||
        String(r[2] || '').indexOf(STANDARD_MEET_V1_UNASSIGNED_BANNER) === 0);
      return bad.length ? `${bad.length} block rows read as data` : true;
    });

    check('5a leg dropdowns accept a typed write-in (allowInvalid)', () => {
      const cell = stdSheet.getRange(2, STANDARD_MEET_V1_LEG_NAME_COLS_0[0] + 1);
      const rule = cell.getDataValidation();
      if (!rule) return 'no data validation on Leg 1 of row 2';
      info(`criteria=${rule.getCriteriaType()} allowInvalid=${rule.getAllowInvalid()}`);
      return rule.getAllowInvalid() === true ? true : 'allowInvalid is false — write-ins rejected';
    });

    check('10a relay leg dropdowns accept a typed write-in', () => {
      if (!relaySheet || !relayV1DataRowCount_(relaySheet)) return { skip: 'no relay rows' };
      const cell = relaySheet.getRange(2, RELAY_V1_LEG_NAME_COLS_0[0] + 1);
      const rule = cell.getDataValidation();
      if (!rule) return 'no data validation on relay Leg 1 of row 2';
      return rule.getAllowInvalid() === true ? true : 'allowInvalid is false';
    });

    // ---- 5. Write-in is accepted and flagged -------------------------------

    check('5b write-in "Big Bird" counts as a load and is flagged', () => {
      const target = 2; // sheet row
      const legCol = STANDARD_MEET_V1_LEG_NAME_COLS_0[1] + 1;
      const idCol = STANDARD_MEET_V1_LEG_ID_COLS_0[1] + 1;
      stdSheet.getRange(target, legCol).setValue('Big Bird');
      stdSheet.getRange(target, idCol).setValue('');
      SpreadsheetApp.flush();

      standardMeetV1RefreshAssignmentsSheet_(spreadsheet, stdSheet);

      const kept = stdSheet.getRange(target, legCol).getDisplayValue();
      const rows = standardMeetV1ReadDataRows_(stdSheet);
      const report = standardMeetV1Evaluate_(spreadsheet, rows);
      const writeIns = Array.from(report.loads.values()).filter(l => l.writeIn);
      const bird = writeIns.filter(l => relayV1NameKey_(l.name).indexOf('bigbird') !== -1 ||
        /big\s*bird/i.test(l.name));
      const notes = String(stdSheet.getRange(target, 23).getDisplayValue());
      const predicted = String(stdSheet.getRange(target, 21).getDisplayValue()).trim();
      info(`kept="${kept}" writeIns=${writeIns.length} notes="${notes.slice(0, 90)}" predicted="${predicted}"`);

      if (!/big\s*bird/i.test(kept)) return `cell was rewritten to "${kept}"`;
      if (!bird.length) return 'write-in did not register as a load';
      if (bird[0].individual + bird[0].relay < 1) return 'write-in load counted as zero';
      if (!/write-in|not on roster/i.test(notes)) return `Notes did not flag it: "${notes}"`;
      if (predicted && predicted !== 'TBD') return `Predicted Time should be blank/TBD, got "${predicted}"`;
      return true;
    });

    // ---- 1. Locks survive Optimize (the headline fix) ----------------------

    check('1  lock survives Optimize — names and checkbox both intact', () => {
      const n = standardMeetV1DataRowCount_(stdSheet);
      const rows = stdSheet.getRange(2, 1, n, width).getValues();
      // Prefer a fully-populated relay row; fall back to any populated row.
      let index = rows.findIndex(r => String(r[3]).trim() === 'Relay' &&
        STANDARD_MEET_V1_LEG_NAME_COLS_0.every(c => String(r[c] || '').trim()));
      if (index === -1) {
        index = rows.findIndex(r => String(r[STANDARD_MEET_V1_LEG_NAME_COLS_0[0]] || '').trim());
      }
      if (index === -1) return { skip: 'no populated row to lock' };

      const entryId = String(rows[index][0]);
      const expected = STANDARD_MEET_V1_LEG_NAME_COLS_0.map(c => String(rows[index][c] || ''));
      stdSheet.getRange(index + 2, 8).setValue(true);
      SpreadsheetApp.flush();
      info(`locking row ${index + 2} (${entryId}): ${expected.filter(Boolean).join(' / ')}`);

      const result = optimizeStandardMeetAssignments_(spreadsheet);
      info(`optimize: ${standardMeetV1Summary_(result)}`);

      const after = standardMeetV1ReadDataRows_(stdSheet);
      const found = after.filter(r => String(r[0]) === entryId)[0];
      if (!found) return `entry ${entryId} vanished from the sheet`;
      const names = STANDARD_MEET_V1_LEG_NAME_COLS_0.map(c => String(found[c] || ''));
      if (names.join('|') !== expected.join('|')) {
        return `names changed: "${expected.join('/')}" -> "${names.join('/')}"`;
      }
      if (found[7] !== true) return `Lock checkbox was cleared (now ${JSON.stringify(found[7])})`;
      return true;
    });

    check('9b Optimize leaves exactly one NOT SWIMMING block', () => {
      const last = stdSheet.getLastRow();
      const colA = stdSheet.getRange(1, 1, last, 1).getDisplayValues();
      const hits = colA.filter(r => String(r[0]).indexOf(STANDARD_MEET_V1_UNASSIGNED_BANNER) === 0);
      return hits.length === 1 ? true : `found ${hits.length} banner rows after Optimize`;
    });

    check('9c Optimize output still reads back cleanly', () => {
      const rows = standardMeetV1ReadDataRows_(stdSheet);
      const bad = rows.filter(r => !String(r[0] || '').trim());
      const report = standardMeetV1Evaluate_(spreadsheet, rows);
      info(`rows=${rows.length} loads=${report.loads.size} notSwimming=${report.unassigned.length}`);
      return bad.length ? `${bad.length} rows without an Entry ID` : true;
    });

    check('11 locked row is immutable under Apply Participation Exceptions', () => {
      const n = standardMeetV1DataRowCount_(stdSheet);
      const rows = stdSheet.getRange(2, 1, n, width).getValues();
      const index = rows.findIndex(r => r[7] === true &&
        String(r[STANDARD_MEET_V1_LEG_NAME_COLS_0[0]] || '').trim());
      if (index === -1) return { skip: 'no locked populated row' };
      const entryId = String(rows[index][0]);
      const expected = STANDARD_MEET_V1_LEG_NAME_COLS_0.map(c => String(rows[index][c] || ''));

      const plan = standardMeetV1ReadExceptionPlan_(cfgSheet);
      const selected = relayV1ResolveExceptionSwimmers_(swimmers, plan);
      standardMeetV1LockUnaffectedRows_(spreadsheet, selected, plan);
      optimizeStandardMeetAssignments_(spreadsheet);

      const after = standardMeetV1ReadDataRows_(stdSheet);
      const found = after.filter(r => String(r[0]) === entryId)[0];
      if (!found) return `entry ${entryId} vanished`;
      const names = STANDARD_MEET_V1_LEG_NAME_COLS_0.map(c => String(found[c] || ''));
      return names.join('|') === expected.join('|')
        ? true
        : `locked row changed: "${expected.join('/')}" -> "${names.join('/')}"`;
    });

    // ---- 10. Relay parity --------------------------------------------------

    check('10b relay re-evaluate x3 leaves leg names and locks byte-identical', () => {
      if (!relayBefore || !relayBefore.rows) return { skip: 'no relay rows' };
      const before = relayFingerprint(captureRelay());
      for (let i = 0; i < 3; i++) relayV1RefreshAssignmentsSheet_(spreadsheet, relaySheet);
      const after = relayFingerprint(captureRelay());
      if (before !== after) {
        const b = before.split('\u001e');
        const a = after.split('\u001e');
        const d = b.findIndex((row, i) => row !== a[i]);
        return `row ${d + 2} changed: "${b[d]}" -> "${a[d]}"`;
      }
      return true;
    });

    check('10c relay NOT SWIMMING banner appears exactly once', () => {
      if (!relaySheet) return { skip: 'no relay sheet' };
      const last = relaySheet.getLastRow();
      const colA = relaySheet.getRange(1, 1, last, 1).getDisplayValues();
      const hits = colA.filter(r => String(r[0]).indexOf(RELAY_V1_UNASSIGNED_BANNER) === 0);
      info(`relay banner rows=${hits.length}, dataRows=${relayV1DataRowCount_(relaySheet)}, lastRow=${last}`);
      return hits.length === 1 ? true : `found ${hits.length}`;
    });

    check('10d Refresh Relay Availability leaves locked relay rows alone', () => {
      if (!relaySheet || !relayV1DataRowCount_(relaySheet)) return { skip: 'no relay rows' };
      const w = RELAY_V1_ASSIGNMENT_HEADERS.length;
      const n = relayV1DataRowCount_(relaySheet);
      const rows = relaySheet.getRange(2, 1, n, w).getValues();
      let index = rows.findIndex(r => r[5] === true &&
        String(r[RELAY_V1_LEG_NAME_COLS_0[0]] || '').trim());
      if (index === -1) {
        index = rows.findIndex(r => String(r[RELAY_V1_LEG_NAME_COLS_0[0]] || '').trim());
        if (index === -1) return { skip: 'no populated relay row' };
        relaySheet.getRange(index + 2, 6).setValue(true);
        SpreadsheetApp.flush();
      }
      const relayId = String(rows[index][0]);
      const expected = RELAY_V1_LEG_NAME_COLS_0.map(c => String(rows[index][c] || ''));
      relayV1RefreshAssignmentsSheet_(spreadsheet, relaySheet);
      const after = relayV1ReadDataRows_(relaySheet);
      const found = after.filter(r => String(r[0]) === relayId)[0];
      if (!found) return `relay ${relayId} vanished`;
      const names = RELAY_V1_LEG_NAME_COLS_0.map(c => String(found[c] || ''));
      return names.join('|') === expected.join('|')
        ? true
        : `locked relay changed: "${expected.join('/')}" -> "${names.join('/')}"`;
    });
  } finally {
    // Put the coach's grid back exactly as it was, then rebuild derived output.
    try {
      restoreStd(stdBefore);
      restoreRelay(relayBefore);
      SpreadsheetApp.flush();
      standardMeetV1RefreshAssignmentsSheet_(spreadsheet, stdSheet);
      if (relaySheet) relayV1RefreshAssignmentsSheet_(spreadsheet, relaySheet);
      standardMeetV1RefreshSwimmerSummary_(spreadsheet);
      const restored = stdFingerprint(captureStd());
      log.push(restored === stdFingerprint(stdBefore)
        ? 'RESTORE ok — assignment grid returned to its pre-test state.'
        : 'RESTORE MISMATCH — grid differs from the pre-test snapshot; check the backup.');
    } catch (err) {
      log.push(`RESTORE FAILED :: ${err && err.message ? err.message : err}`);
    }
  }

  log.push(`=== ${tally.pass} passed, ${tally.fail} failed, ${tally.skip} skipped ===`);
  const text = log.join('\n');
  Logger.log(text);
  return text;
}

// Temporary dev runner. Writes the report onto a scratch tab so it can be read
// without opening the Apps Script execution log. Delete with the rest of this
// file once verification is done.
function showMeetVerification() {
  const spreadsheet = SpreadsheetApp.getActive();
  let text;
  try {
    text = runMeetVerification();
  } catch (err) {
    text = `HARNESS CRASHED :: ${err && err.message ? err.message : err}\n${err && err.stack ? err.stack : ''}`;
  }
  const name = '_Verification Report';
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  sheet.clear();
  const lines = String(text).split('\n');
  sheet.getRange(1, 1, lines.length, 1).setValues(lines.map(line => [line]));
  sheet.setColumnWidth(1, 900);
  sheet.getRange(1, 1, lines.length, 1).setFontFamily('Courier New').setFontSize(9);
  sheet.activate();
}
