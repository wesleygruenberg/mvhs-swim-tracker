// ===== Roster CSV export (school athletics template) =====
//
// Exports Swimmers to the flat roster.csv layout the school's athletics site
// wants. The template carries fields a swim roster does not track (jersey,
// height, weight, positions), so those get their own columns on Swimmers for
// the coach to fill in; the ones that ARE derivable from the roster
// (firstname/lastname from Name, classyear from Grad Year) are computed and the
// matching column is only an override for when the derivation is wrong.
//
// The site rejects the ENTIRE file if any single value is invalid, so the
// export validates every row first and refuses to hand over a file it knows
// will bounce — see validateRosterExportRecords_.

// Exact header row of the template file, in order. The site accepts any column
// order but requires every header to be present.
const ROSTER_EXPORT_TEMPLATE_HEADERS = [
  'iscaptain',
  'jersey',
  'firstname',
  'lastname',
  'position1',
  'position2',
  'position3',
  'bio',
  'classyear',
  'heightfeet',
  'heightinches',
  'weight',
];

// Columns appended to Swimmers, in template order. `derived: true` means a
// blank cell is filled in on export rather than left empty.
const ROSTER_EXPORT_COLUMNS = [
  { header: 'Captain', field: 'iscaptain', width: 80, checkbox: true },
  { header: 'Jersey', field: 'jersey', width: 70 },
  { header: 'First Name', field: 'firstname', width: 130, derived: true },
  { header: 'Last Name', field: 'lastname', width: 150, derived: true },
  { header: 'Position 1', field: 'position1', width: 120, positions: true },
  { header: 'Position 2', field: 'position2', width: 120, positions: true },
  { header: 'Position 3', field: 'position3', width: 120, positions: true },
  { header: 'Bio', field: 'bio', width: 320 },
  { header: 'Class Year', field: 'classyear', width: 90, derived: true },
  { header: 'Height (ft)', field: 'heightfeet', width: 90 },
  { header: 'Height (in)', field: 'heightinches', width: 90 },
  { header: 'Weight', field: 'weight', width: 80 },
];

// The only position strings the site accepts for Swimming, spelled exactly as
// it spells them.
const ROSTER_EXPORT_POSITIONS = [
  '200 M.R.',
  '200 Free',
  '200 IM',
  '50 Free',
  '100 Fly',
  '100 Free',
  '500 Free',
  '200 F.R.',
  '100 Back',
  '100 Brst.',
  '400 F.R.',
];

// The rest of this workbook writes event names in the team's own vocabulary
// ("100 Breast", "200 Medley Relay"). Translate those on the way out rather
// than making the coach learn the site's abbreviations. Keys are compared
// case-insensitively with punctuation and spaces stripped.
const ROSTER_EXPORT_POSITION_ALIASES = {
  '100breast': '100 Brst.',
  '100breaststroke': '100 Brst.',
  '100brst': '100 Brst.',
  '100backstroke': '100 Back',
  '100butterfly': '100 Fly',
  '200medleyrelay': '200 M.R.',
  '200mr': '200 M.R.',
  medleyrelay: '200 M.R.',
  '200freerelay': '200 F.R.',
  '200fr': '200 F.R.',
  '400freerelay': '400 F.R.',
  '400fr': '400 F.R.',
  '200freestyle': '200 Free',
  '50freestyle': '50 Free',
  '100freestyle': '100 Free',
  '500freestyle': '500 Free',
  '200individualmedley': '200 IM',
};

const ROSTER_EXPORT_BIO_MAX = 500;

// One file per squad — the site keeps Varsity and JV as separate rosters.
const ROSTER_EXPORT_SQUADS = [
  { level: 'Varsity', filename: 'roster-varsity.csv' },
  { level: 'JV', filename: 'roster-jv.csv' },
];

// --- menu entry points -----------------------------------------------------

function addRosterExportColumns() {
  const roster = rosterExportSheet_();
  const added = ensureRosterExportColumns_(roster).added;
  SpreadsheetApp.getUi().alert(
    added.length
      ? `Added ${added.length} column(s) to Swimmers: ${added.join(', ')}.\n\n` +
          'First Name, Last Name and Class Year fill themselves in on export ' +
          'when you leave them blank — only type in them to override what the ' +
          'roster already knows.\n\n' +
          'Position 1-3 accept only: ' +
          ROSTER_EXPORT_POSITIONS.join(', ')
      : 'Swimmers already has every roster.csv column.'
  );
}

function exportRosterCsv() {
  const roster = rosterExportSheet_();
  ensureRosterExportColumns_(roster);
  const result = buildRosterExports_();
  if (!result.squads.some(squad => squad.rowCount || squad.errors.length)) {
    SpreadsheetApp.getUi().alert(
      'No active swimmers to export. Check the Active and Level columns on Swimmers.'
    );
    return;
  }
  showRosterCsvDownload_(result);
}

// --- sheet columns ---------------------------------------------------------

function rosterExportSheet_() {
  const roster = SpreadsheetApp.getActive().getSheetByName(
    STREAMLINED_ROSTER.roster
  );
  if (!roster) {
    throw new Error(
      `Sheet "${STREAMLINED_ROSTER.roster}" is missing. Run the roster setup first.`
    );
  }
  return roster;
}

// Appends any missing export column to the right of whatever is already there.
// Matching is by header text, never by position, so this stays correct
// alongside "Level Override" (which appends itself the same way) and survives
// the coach reordering or inserting columns.
function ensureRosterExportColumns_(roster) {
  const headers = rosterExportHeaders_(roster);
  const added = [];
  let column = headers.length;

  ROSTER_EXPORT_COLUMNS.forEach(spec => {
    if (headers.indexOf(spec.header) !== -1) return;
    column += 1;
    if (roster.getMaxColumns() < column) {
      roster.insertColumnsAfter(
        roster.getMaxColumns(),
        column - roster.getMaxColumns()
      );
    }
    roster.getRange(1, column).setValue(spec.header).setFontWeight('bold');
    roster.setColumnWidth(column, spec.width);
    if (spec.checkbox) rosterExportDecorateColumn_(roster, column, 'checkbox');
    if (spec.positions)
      rosterExportDecorateColumn_(roster, column, 'positions');
    added.push(spec.header);
  });

  return { index: indexHeaders_(rosterExportHeaders_(roster)), added };
}

// Swimmers is a Google Sheets table, and table columns reject some range-level
// changes. A failure here costs nothing — the column still works as free text,
// and the export validates the values regardless — so it must not abort setup.
function rosterExportDecorateColumn_(roster, column, kind) {
  const rowCount = Math.max(roster.getLastRow() - 1, 1);
  try {
    const range = roster.getRange(2, column, rowCount, 1);
    if (kind === 'checkbox') {
      range.insertCheckboxes();
      return;
    }
    range.setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(ROSTER_EXPORT_POSITIONS, true)
        .setAllowInvalid(true)
        .build()
    );
  } catch (error) {
    console.warn(`Column decoration skipped (${kind}):`, error);
  }
}

function rosterExportHeaders_(roster) {
  return roster
    .getRange(1, 1, 1, roster.getLastColumn())
    .getDisplayValues()[0]
    .map(value => String(value || '').trim());
}

// --- CSV ------------------------------------------------------------------

// The site keeps Varsity and JV as separate rosters, so this produces one file
// per squad. Each squad validates independently: a bad value on JV must not
// hold up the Varsity upload, since the site rejects a file as a whole.
function buildRosterExports_() {
  const roster = rosterExportSheet_();
  const values = roster.getDataRange().getValues();
  const index = indexHeaders_(
    values[0].map(value => String(value || '').trim())
  );
  const seasonYear = rosterExportSeasonStartYear_();

  const active = values
    .slice(1)
    .filter(
      row =>
        String(getCell_(row, index, 'Name') || '').trim() &&
        rosterExportBoolean_(getCell_(row, index, 'Active'))
    );

  const squads = ROSTER_EXPORT_SQUADS.map(squad => {
    const records = active
      .filter(
        row => relayV1Level_(getCell_(row, index, 'Level')) === squad.level
      )
      .map(row => rosterExportRecord_(row, index, seasonYear))
      .sort(
        (left, right) =>
          left.lastname.localeCompare(right.lastname) ||
          left.firstname.localeCompare(right.firstname)
      );
    return {
      level: squad.level,
      filename: squad.filename,
      csv: rosterExportCsvText_(records),
      rowCount: records.length,
      errors: validateRosterExportRecords_(records),
    };
  });

  // Anyone active but not on a squad would silently vanish from both files.
  const unassigned = active
    .filter(row => !relayV1Level_(getCell_(row, index, 'Level')))
    .map(row => String(getCell_(row, index, 'Name') || '').trim());

  return { squads, unassigned };
}

function rosterExportCsvText_(records) {
  const lines = [ROSTER_EXPORT_TEMPLATE_HEADERS.join(',')].concat(
    records.map(record =>
      ROSTER_EXPORT_TEMPLATE_HEADERS.map(field =>
        rosterExportCsvCell_(record[field])
      ).join(',')
    )
  );
  // CRLF + trailing newline: what spreadsheet importers expect from RFC 4180.
  return lines.join('\r\n') + '\r\n';
}

function rosterExportRecord_(row, index, seasonYear) {
  const cell = header => String(getCell_(row, index, header) || '').trim();
  const record = { sourceName: cell('Name') };
  ROSTER_EXPORT_COLUMNS.forEach(spec => {
    record[spec.field] = cell(spec.header);
  });

  const split = rosterExportSplitName_(record.sourceName);
  if (!record.firstname) record.firstname = split.first;
  if (!record.lastname) record.lastname = split.last;
  // classyear is the numeric grade level, not the graduation year.
  if (!record.classyear) {
    record.classyear = relayV1Grade_(cell('Grad Year'), seasonYear);
  }
  record.iscaptain = rosterExportBoolean_(getCell_(row, index, 'Captain'))
    ? 'Yes'
    : 'No';
  ['position1', 'position2', 'position3'].forEach(field => {
    record[field] = rosterExportPosition_(record[field]);
  });
  return record;
}

// Maps whatever the coach typed onto one of ROSTER_EXPORT_POSITIONS. Anything
// unrecognised is passed through untouched so validation can name it.
function rosterExportPosition_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (ROSTER_EXPORT_POSITIONS.indexOf(text) !== -1) return text;
  const key = text.toLowerCase().replace(/[^a-z0-9]/g, '');
  const exact = ROSTER_EXPORT_POSITIONS.filter(
    position => position.toLowerCase().replace(/[^a-z0-9]/g, '') === key
  );
  return exact.length ? exact[0] : ROSTER_EXPORT_POSITION_ALIASES[key] || text;
}

// --- validation ------------------------------------------------------------

// The site refuses the whole file on a single bad value, so every rule it
// documents is checked here and reported per swimmer before anything is
// downloaded.
function validateRosterExportRecords_(records) {
  const errors = [];
  const note = (record, message) =>
    errors.push(`${record.sourceName || '(unnamed)'}: ${message}`);

  records.forEach(record => {
    if (!record.lastname) {
      note(record, 'no last name — every athlete must have one.');
    }
    ['firstname', 'lastname'].forEach(field => {
      if (/\d/.test(record[field])) {
        note(record, `${field} "${record[field]}" cannot contain numbers.`);
      }
    });

    if (!record.classyear) {
      note(
        record,
        'no class year — fill in Grad Year, or type the grade (5-12) into Class Year.'
      );
    } else {
      const message = rosterExportNumberError_(
        'Class Year',
        record.classyear,
        5,
        12
      );
      if (message) note(record, message);
    }

    [
      ['position1', record.position1],
      ['position2', record.position2],
      ['position3', record.position3],
    ].forEach(([field, value]) => {
      if (value && ROSTER_EXPORT_POSITIONS.indexOf(value) === -1) {
        note(record, `${field} "${value}" is not an accepted position.`);
      }
    });

    if (record.bio.length > ROSTER_EXPORT_BIO_MAX) {
      note(
        record,
        `bio is ${record.bio.length} characters; the limit is ${ROSTER_EXPORT_BIO_MAX}.`
      );
    }

    [
      ['Height (ft)', record.heightfeet, 4, 7],
      ['Height (in)', record.heightinches, 0, 11],
      ['Weight', record.weight, 10, 999],
    ].forEach(([label, value, min, max]) => {
      const message = rosterExportNumberError_(label, value, min, max);
      if (message) note(record, message);
    });
  });

  return errors;
}

function rosterExportNumberError_(label, value, min, max) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (!/^\d+$/.test(text)) {
    return `${label} "${text}" must be a whole number (${min}-${max}).`;
  }
  const numeric = Number(text);
  return numeric < min || numeric > max
    ? `${label} is ${numeric}; it must be between ${min} and ${max}.`
    : '';
}

// --- value helpers ---------------------------------------------------------

// "Firstname Lastname" splits on the FIRST space so multi-word surnames
// ("Freiin von Twickel") survive intact. "Lastname, Firstname" is also
// accepted because that is how most meet-management exports write names.
function rosterExportSplitName_(name) {
  const commaAt = name.indexOf(',');
  if (commaAt !== -1) {
    return {
      first: name.slice(commaAt + 1).trim(),
      last: name.slice(0, commaAt).trim(),
    };
  }
  const spaceAt = name.indexOf(' ');
  if (spaceAt === -1) return { first: name, last: '' };
  return {
    first: name.slice(0, spaceAt).trim(),
    last: name.slice(spaceAt + 1).trim(),
  };
}

// The school year in progress, which is what grade level is measured against:
// it starts in the previous calendar year for any month before August.
function rosterExportSeasonStartYear_() {
  const now = new Date();
  return now.getMonth() >= 7 ? now.getFullYear() : now.getFullYear() - 1;
}

function rosterExportBoolean_(value) {
  if (value === true) return true;
  const text = String(value || '')
    .trim()
    .toUpperCase();
  return text === 'TRUE' || text === 'YES' || text === 'Y' || text === '1';
}

function rosterExportCsvCell_(value) {
  const text = String(value === undefined || value === null ? '' : value);
  return /[",\r\n]/.test(text) || text !== text.trim()
    ? `"${text.replace(/"/g, '""')}"`
    : text;
}

function rosterExportEscapeHtml_(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

// --- download dialog -------------------------------------------------------

// One block per squad. The site rejects a whole file on a single bad value, so
// a squad with known errors is not offered for download — listing what to fix
// is more use than a download that will bounce. Squads are independent: JV
// errors never block the Varsity file.
function rosterExportSquadSection_(squad, position) {
  const heading = `<h3>${squad.level}</h3>`;
  const wrapper = position === 0 ? '<div>' : '<div class="squad">';

  if (!squad.rowCount) {
    return `${wrapper}${heading}<p>No active ${squad.level} swimmers.</p></div>`;
  }
  if (squad.errors.length) {
    return (
      `${wrapper}${heading}` +
      `<p class="bad">${squad.errors.length} value(s) would be rejected by the
         import. Fix these on Swimmers, then export again.</p>
       <ol>${squad.errors
         .map(error => `<li>${rosterExportEscapeHtml_(error)}</li>`)
         .join('')}</ol></div>`
    );
  }
  return (
    `${wrapper}${heading}` +
    `<p><b>${squad.rowCount}</b> swimmer(s) ready.</p>
     <button onclick="download('${squad.filename}')">
       Download ${squad.filename}
     </button>
     <textarea readonly onclick="this.select()">${rosterExportEscapeHtml_(
       squad.csv
     )}</textarea></div>`
  );
}

function showRosterCsvDownload_(result) {
  const style = `<style>
       body { font: 13px/1.5 Arial, sans-serif; margin: 16px; }
       button { font-size: 14px; padding: 8px 16px; cursor: pointer; }
       textarea { width: 100%; height: 110px; margin-top: 8px;
                  font-family: monospace; font-size: 11px; }
       p { color: #444; }
       h3 { margin: 0 0 6px; }
       ol { max-height: 200px; overflow-y: auto; padding-left: 22px; }
       li { margin-bottom: 4px; }
       .squad { border-top: 1px solid #ddd; padding-top: 14px;
                margin-top: 14px; }
       .bad { color: #b00020; font-weight: bold; }
       .warn { color: #8a6d00; }
     </style>`;

  const sections = result.squads.map((squad, position) =>
    rosterExportSquadSection_(squad, position)
  );

  // Active swimmers with no Level land in neither file, which is silent data
  // loss unless it is called out here.
  const unassigned = result.unassigned.length
    ? `<p class="warn squad">${result.unassigned.length} active swimmer(s) have
         no Varsity/JV level and are in neither file:
         ${rosterExportEscapeHtml_(result.unassigned.join(', '))}</p>`
    : '';

  const script = `<script>
       var FILES = ${JSON.stringify(
         result.squads.reduce((files, squad) => {
           files[squad.filename] = squad.csv;
           return files;
         }, {})
       )};
       function download(filename) {
         // A Blob URL rather than a data: URI, so the sandboxed iframe that
         // Apps Script dialogs run in does not block the download.
         var url = URL.createObjectURL(
           new Blob([FILES[filename]], { type: 'text/csv;charset=utf-8;' })
         );
         var a = document.createElement('a');
         a.href = url;
         a.download = filename;
         document.body.appendChild(a);
         a.click();
         document.body.removeChild(a);
         URL.revokeObjectURL(url);
       }
     </script>`;

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(
      style + sections.join('') + unassigned + script
    )
      .setWidth(620)
      .setHeight(560),
    'Export Roster CSV'
  );
}
