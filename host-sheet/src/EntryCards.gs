// Shared entry-card Google Doc generator, used by both the relay-meet
// optimizer (generateRelayEntryCards, this file) and the standard-meet
// optimizer (generateStandardMeetEntryCards, StandardMeetOptimizer.gs).
// Card layout mirrors the team's paper "High School Individual Event Card"
// and "High School Relay Entry Card" templates: Event #, Varsity/JV,
// swimmer name(s), and (for individual cards) which distance/stroke, with
// the correct answer pre-marked bold+underline instead of left for hand
// circling. Relay cards include the template's event box, Heat/Lane, and
// Watch Times fields.

const ENTRY_CARDS_MEET_SETTINGS_SHEET = 'Meet Settings';
const ENTRY_CARDS_DEFAULT_SCHOOL = 'Mountain View';
const ENTRY_CARDS_MEET_SETTINGS_DEFAULTS = [
  ['School Name', ENTRY_CARDS_DEFAULT_SCHOOL],
  ['Meet Name', ''],
  ['Meet Date', ''],
];
const ENTRY_CARDS_FONT_SIZE_BUMP = 0;
const ENTRY_CARDS_DEFAULT_FONT_SIZE = 11 + ENTRY_CARDS_FONT_SIZE_BUMP;
const ENTRY_CARDS_LINE_SPACING = 1.5;
const ENTRY_CARDS_PARAGRAPH_SPACING_AFTER = 2;
const ENTRY_CARDS_SWIMMER_NAME_FONT_BUMP = 3;

function entryCardsFontSize_(baseSize) {
  return Number(baseSize || 11) + ENTRY_CARDS_FONT_SIZE_BUMP;
}

function entryCardsSwimmerNameFontSize_(baseSize) {
  return Number(baseSize || 11) + ENTRY_CARDS_SWIMMER_NAME_FONT_BUMP;
}

// The individual entry card's printed event grid. `group` must match a
// card's `eventGroup`/`eventOption` exactly (case-sensitive) for the bold
// pre-mark to land on the right cell.
// IM 100 and Butterfly 50 are the JV distances for events 3 and 5; both levels
// share one printed grid so a single card stock works for the whole team.
const ENTRY_CARDS_INDIVIDUAL_GRID = [
  { group: 'Free', options: ['50', '100', '200', '500'] },
  { group: 'IM', options: ['100', '200'] },
  { group: 'Butterfly', options: ['50', '100'] },
  { group: 'Backstroke', options: ['100'] },
  { group: 'Breaststroke', options: ['100'] },
];

function entryCardsEnsureMeetSettings_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(ENTRY_CARDS_MEET_SETTINGS_SHEET);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(ENTRY_CARDS_MEET_SETTINGS_SHEET);
    sheet
      .getRange(1, 1, 1, 2)
      .setValues([['Label', 'Value']])
      .setFontWeight('bold')
      .setBackground('#1c4587')
      .setFontColor('#ffffff');
    sheet
      .getRange(2, 1, ENTRY_CARDS_MEET_SETTINGS_DEFAULTS.length, 2)
      .setValues(ENTRY_CARDS_MEET_SETTINGS_DEFAULTS);
    sheet.setColumnWidth(1, 140);
    sheet.setColumnWidth(2, 240);
    sheet.setFrozenRows(1);
    return sheet;
  }
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const labels = sheet
    .getRange(1, 1, lastRow, 1)
    .getDisplayValues()
    .map(row => String(row[0] || '').trim());
  ENTRY_CARDS_MEET_SETTINGS_DEFAULTS.forEach(([label, defaultValue]) => {
    if (labels.indexOf(label) === -1) sheet.appendRow([label, defaultValue]);
  });
  return sheet;
}

function entryCardsSettingValue_(spreadsheet, label) {
  const sheet = entryCardsEnsureMeetSettings_(spreadsheet);
  const values = sheet.getDataRange().getDisplayValues();
  const row = values.find(r => String(r[0] || '').trim() === label);
  return row ? String(row[1] || '').trim() : '';
}

function entryCardsSchoolName_(spreadsheet) {
  return (
    entryCardsSettingValue_(spreadsheet, 'School Name') ||
    ENTRY_CARDS_DEFAULT_SCHOOL
  );
}

// Map(Swimmer ID -> {first, last, display: 'Last, First'}). The roster only
// stores a combined Name field, so this splits it on the fly (last
// whitespace-separated token = last name) rather than persisting a split
// column on the roster.
function entryCardsNameLookup_(spreadsheet) {
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  const lookup = new Map();
  if (!roster || roster.getLastRow() < 2) return lookup;
  const values = roster.getDataRange().getValues();
  const index = relayV1HeaderIndex_(values[0]);
  values.slice(1).forEach(row => {
    const id = relayV1Cell_(row, index, 'Swimmer ID');
    if (!id) return;
    const name = String(relayV1Cell_(row, index, 'Name') || '').trim();
    const { first, last } = entryCardsSplitName_(name);
    const display = last ? `${last}, ${first}` : first || name;
    lookup.set(id, { first, last, display });
  });
  return lookup;
}

function entryCardsSplitName_(name) {
  const trimmed = String(name || '').trim();
  if (!trimmed) return { first: '', last: '' };
  const parts = trimmed.split(/\s+/);
  if (parts.length === 1) return { first: parts[0], last: '' };
  const last = parts.pop();
  return { first: parts.join(' '), last };
}

// segments: [{text, bold, underline}]. Reuses the cell's initial empty
// paragraph for the first line so cards don't start with a blank line.
function entryCardsNewParagraph_(cell) {
  const childCount = cell.getNumChildren();
  if (childCount > 0) {
    const firstChild = cell.getChild(0);
    if (
      childCount === 1 &&
      firstChild.getType() === DocumentApp.ElementType.PARAGRAPH &&
      firstChild.asParagraph().getText() === ''
    ) {
      return firstChild.asParagraph();
    }
  }
  return cell.appendParagraph('');
}

function entryCardsAppendLine_(cell, segments) {
  return entryCardsAppendFormattedLine_(cell, segments);
}

function entryCardsAppendFormattedLine_(cell, segments, options) {
  const paragraph = entryCardsNewParagraph_(cell);
  const settings = options || {};
  const validSegments = (segments || []).filter(
    segment => segment && segment.text
  );
  const lineText = validSegments.map(segment => segment.text).join('');
  const textElement = paragraph.appendText(lineText);
  const defaultFontSize =
    settings.fontSize === undefined
      ? ENTRY_CARDS_DEFAULT_FONT_SIZE
      : entryCardsFontSize_(settings.fontSize);
  textElement
    .setBold(false)
    .setUnderline(false)
    .setFontSize(defaultFontSize);

  let offset = 0;
  validSegments.forEach(segment => {
    const start = offset;
    const end = offset + segment.text.length - 1;
    const baseFontSize =
      segment.fontSize !== undefined ? segment.fontSize : undefined;
    if (segment.bold) textElement.setBold(start, end, true);
    if (segment.underline) textElement.setUnderline(start, end, true);
    if (baseFontSize !== undefined) {
      textElement.setFontSize(start, end, entryCardsFontSize_(baseFontSize));
    }
    offset += segment.text.length;
  });

  if (settings.alignment) paragraph.setAlignment(settings.alignment);
  const spacingAfter =
    settings.spacingAfter === undefined
      ? ENTRY_CARDS_PARAGRAPH_SPACING_AFTER
      : settings.spacingAfter;
  paragraph
    .setSpacingBefore(0)
    .setSpacingAfter(spacingAfter)
    .setLineSpacing(settings.lineSpacing || ENTRY_CARDS_LINE_SPACING);
  return paragraph;
}

function entryCardsAppendFieldLine_(cell, label, value, options) {
  const displayValue = value
    ? ` ${value}`
    : ' ______________________________';
  return entryCardsAppendFormattedLine_(
    cell,
    [
      { text: label },
      { text: displayValue, underline: true },
    ],
    options
  );
}

function entryCardsRenderIndividualCard_(cell, card, schoolName) {
  entryCardsAppendLine_(cell, [{ text: 'High School', bold: true }]);
  entryCardsAppendLine_(cell, [
    { text: 'Individual Event Card', bold: true },
  ]);
  entryCardsAppendLine_(cell, [{ text: `Event #: ${card.eventNumber || ''}` }]);
  entryCardsAppendLine_(cell, [
    {
      text: 'Varsity',
      bold: card.level === 'Varsity',
      underline: card.level === 'Varsity',
    },
    { text: '      ' },
    {
      text: 'Jr Varsity',
      bold: card.level === 'JV',
      underline: card.level === 'JV',
    },
  ]);
  ENTRY_CARDS_INDIVIDUAL_GRID.forEach(group => {
    const segments = [{ text: `${group.group}: ` }];
    group.options.forEach(option => {
      const isMatch =
        group.group === card.eventGroup && option === card.eventOption;
      segments.push({ text: `${option}  `, bold: isMatch, underline: isMatch });
    });
    entryCardsAppendLine_(cell, segments);
  });
  entryCardsAppendLine_(cell, [{ text: ' ' }]);
  entryCardsAppendFormattedLine_(cell, [
    { text: 'Swimmer: ' },
    {
      text: card.swimmerDisplayName || '',
      fontSize: entryCardsSwimmerNameFontSize_(11),
    },
  ]);
  entryCardsAppendLine_(cell, [{ text: `School: ${schoolName}` }]);
}

function entryCardsRenderRelayCard_(cell, card, schoolName) {
  const center = DocumentApp.HorizontalAlignment.CENTER;
  const small = { fontSize: 9 };
  const centeredSmall = { fontSize: 9, alignment: center };

  cell
    .setPaddingTop(4)
    .setPaddingBottom(4)
    .setPaddingLeft(6)
    .setPaddingRight(6);
  entryCardsAppendFormattedLine_(
    cell,
    [{ text: 'High School', bold: true }],
    { fontSize: 11, alignment: center, lineSpacing: 1, spacingAfter: 0 }
  );
  entryCardsAppendFormattedLine_(
    cell,
    [{ text: 'Relay Entry Card', bold: true }],
    { fontSize: 11, alignment: center, lineSpacing: 1, spacingAfter: 0 }
  );

  const infoTable = cell.appendTable();
  const infoRow = infoTable.appendTableRow();
  const infoCell = infoRow.appendTableCell();
  infoCell
    .setPaddingTop(5)
    .setPaddingBottom(5)
    .setPaddingLeft(7)
    .setPaddingRight(7);
  entryCardsAppendFieldLine_(
    infoCell,
    'Event #:',
    card.eventNumber || '',
    small
  );
  entryCardsAppendFieldLine_(
    infoCell,
    'Event Name:',
    card.eventName || '',
    small
  );
  entryCardsAppendFormattedLine_(
    infoCell,
    [
      {
        text: `${card.level === 'Varsity' ? '☒' : '☐'} Varsity`,
        bold: card.level === 'Varsity',
      },
      { text: '             ' },
      {
        text: `${card.level === 'JV' ? '☒' : '☐'} Jr. Varsity`,
        bold: card.level === 'JV',
      },
    ],
    centeredSmall
  );
  entryCardsAppendFieldLine_(infoCell, 'School:', schoolName, small);
  entryCardsAppendFormattedLine_(
    infoCell,
    [{ text: 'Heat: ________       Lane: ________' }],
    small
  );
  infoTable.setBorderColor('#4f67a1').setBorderWidth(1.5);

  entryCardsAppendFormattedLine_(
    cell,
    [{ text: 'Swimmers', bold: true }],
    { fontSize: 10, alignment: center }
  );
  entryCardsAppendFormattedLine_(
    cell,
    [{ text: '(Last Name, First Name)', bold: true }],
    { fontSize: 8, alignment: center }
  );
  const legCount = card.legCount || 4;
  for (let leg = 0; leg < legCount; leg++) {
    const name =
      (card.swimmerDisplayNames && card.swimmerDisplayNames[leg]) || '';
    entryCardsAppendFormattedLine_(
      cell,
      [
        { text: `${leg + 1}. ` },
        {
          text: name || '____________________________',
          fontSize: name
            ? entryCardsSwimmerNameFontSize_(8)
            : entryCardsFontSize_(8),
        },
      ],
      { fontSize: 8 }
    );
  }
  entryCardsAppendFormattedLine_(
    cell,
    [{ text: 'Watch Times:', bold: true }],
    { fontSize: 9 }
  );
  entryCardsAppendFormattedLine_(
    cell,
    [{ text: '1. ____________________    2. ____________________' }],
    { fontSize: 8 }
  );
}

// Stable sort by numeric Event #, blanks/unmatched last.
function entryCardsSortByEventNumber_(cards) {
  cards
    .map((card, position) => ({ card, position }))
    .sort((a, b) => {
      const aNum = Number(a.card.eventNumber);
      const bNum = Number(b.card.eventNumber);
      const aBlank = !a.card.eventNumber || isNaN(aNum);
      const bBlank = !b.card.eventNumber || isNaN(bNum);
      if (aBlank && bBlank) return a.position - b.position;
      if (aBlank) return 1;
      if (bBlank) return -1;
      if (aNum !== bNum) return aNum - bNum;
      return a.position - b.position;
    })
    .forEach((entry, index) => {
      cards[index] = entry.card;
    });
  return cards;
}

function entryCardsRenderCard_(cell, card, schoolName) {
  if (card.type === 'relay') {
    entryCardsRenderRelayCard_(cell, card, schoolName);
  } else {
    entryCardsRenderIndividualCard_(cell, card, schoolName);
  }
}

// Keep the paper template's four-card Letter page: two columns by two rows.
const ENTRY_CARDS_PER_PAGE = 4;

// Builds a single Google Doc, laid out as separate small tables of exactly
// ENTRY_CARDS_PER_PAGE cards with an explicit page break between each group.
// A single continuous table lets Google Docs auto-paginate mid-row, which
// visibly splits a card's swimmer list across two pages — building small
// per-page tables instead keeps every card intact on one page. Returns
// {doc, url}, or null (after alerting) if there are no cards to print.
function entryCardsBuildDoc_(spreadsheet, title, cards) {
  if (!cards.length) {
    SpreadsheetApp.getUi().alert('No entries found to generate cards for.');
    return null;
  }
  const schoolName = entryCardsSchoolName_(spreadsheet);
  const doc = DocumentApp.create(title);
  const body = doc.getBody();
  body
    .setPageWidth(612)
    .setPageHeight(792)
    .setMarginTop(30)
    .setMarginBottom(30)
    .setMarginLeft(36)
    .setMarginRight(36);

  for (let pageStart = 0; pageStart < cards.length; pageStart += ENTRY_CARDS_PER_PAGE) {
    if (pageStart > 0) body.appendPageBreak();
    const table = body.appendTable();
    const pageEnd = Math.min(pageStart + ENTRY_CARDS_PER_PAGE, cards.length);
    for (let i = pageStart; i < pageEnd; i += 2) {
      const row = table.appendTableRow();
      const leftCell = row.appendTableCell();
      leftCell.setVerticalAlignment(DocumentApp.VerticalAlignment.TOP);
      entryCardsRenderCard_(leftCell, cards[i], schoolName);
      if (cards[i + 1]) {
        const rightCell = row.appendTableCell();
        rightCell.setVerticalAlignment(DocumentApp.VerticalAlignment.TOP);
        entryCardsRenderCard_(rightCell, cards[i + 1], schoolName);
      } else {
        row.appendTableCell();
      }
      row.setMinimumHeight(315);
    }
    table.setBorderColor('#ffffff').setBorderWidth(0);
    table.setColumnWidth(0, 270).setColumnWidth(1, 270);
  }

  if (body.getNumChildren() > 0) {
    const leadingParagraph = body.getChild(0);
    if (
      body.getNumChildren() > 1 &&
      leadingParagraph.getType() === DocumentApp.ElementType.PARAGRAPH &&
      leadingParagraph.asParagraph().getText() === ''
    ) {
      body.removeChild(leadingParagraph);
    }
  }

  doc.saveAndClose();
  return { doc, url: doc.getUrl() };
}

// Reads Relay Events into Map(`${normalizedEvent}|${level}` -> {eventNumber,
// legCount, eventName}). legCount comes from the event's configured (front-
// packed) Leg N Event columns, not from which legs happen to be filled on a
// given assignment row, so a partially-unfilled Intertube relay still shows
// 6 blank lines rather than however many happened to get assigned.
function relayEntryCardsEventConfig_(spreadsheet) {
  const map = new Map();
  const sheet = spreadsheet.getSheetByName(RELAY_V1.config);
  if (!sheet) return map;
  const headerRow = relayV1ConfigHeaderRow_(sheet);
  if (!headerRow) return map;
  const dataRows = sheet.getLastRow() - headerRow;
  if (dataRows <= 0) return map;
  const values = sheet
    .getRange(headerRow, 1, dataRows + 1, RELAY_V1_CONFIG_HEADERS.length)
    .getValues();
  const index = relayV1HeaderIndex_(values[0]);
  values.slice(1).forEach(row => {
    const eventName = String(relayV1Cell_(row, index, 'Event') || '').trim();
    if (!eventName) return;
    const level = relayV1Level_(relayV1Cell_(row, index, 'Level'));
    const legCount = [1, 2, 3, 4, 5, 6].filter(
      leg =>
        String(relayV1Cell_(row, index, `Leg ${leg} Event`) || '').trim() !== ''
    ).length;
    const key = `${relayV1NormalizeEventName_(eventName)}|${level}`;
    map.set(key, {
      eventName,
      eventNumber: relayV1Cell_(row, index, 'Event #'),
      legCount: legCount || 4,
    });
  });
  return map;
}

// Generates one relay entry card per Relay Assignments row that has at
// least one swimmer filled in, regardless of that row's Lock state (cards
// always reflect current sheet state — locking only affects optimize).
function generateRelayEntryCards(silent) {
  const spreadsheet = SpreadsheetApp.getActive();
  const assignments = spreadsheet.getSheetByName(RELAY_V1.assignments);
  if (!assignments || !relayV1DataRowCount_(assignments)) {
    if (!silent)
      SpreadsheetApp.getUi().alert(
        'No Relay Assignments found. Run "Optimize Relay Assignments" first.'
      );
    return;
  }

  const eventConfig = relayEntryCardsEventConfig_(spreadsheet);
  const nameLookup = entryCardsNameLookup_(spreadsheet);
  const byNameKey = new Map(
    readRelayV1Swimmers_(spreadsheet).map(swimmer => [
      relayV1NameKey_(swimmer.name),
      swimmer,
    ])
  );
  const index = relayV1HeaderIndex_(
    assignments
      .getRange(1, 1, 1, RELAY_V1_ASSIGNMENT_HEADERS.length)
      .getDisplayValues()[0]
  );
  const cards = [];

  relayV1ReadDataRows_(assignments).forEach(row => {
    const eventName = String(relayV1Cell_(row, index, 'Event') || '').trim();
    if (!eventName) return;
    const level = relayV1Level_(relayV1Cell_(row, index, 'Level'));
    const key = `${relayV1NormalizeEventName_(eventName)}|${level}`;
    const config = eventConfig.get(key);
    const legCount = config ? config.legCount : 4;
    const names = [];
    for (let leg = 1; leg <= legCount; leg++) {
      // The visible Leg N cell wins: it is what the coach actually typed,
      // write-ins included. The hidden ID only reformats a known swimmer as
      // "Last, First" — it used to override the name outright, which made
      // cards print the previous swimmer after a hand-edit while the print
      // sheet printed the new one.
      const rawName = relayV1RawSwimmerName_(
        relayV1Cell_(row, index, `Leg ${leg}`)
      ).trim();
      if (!rawName) {
        names.push('');
        continue;
      }
      const matched = byNameKey.get(relayV1NameKey_(rawName));
      const id = String(relayV1Cell_(row, index, `Leg ${leg} ID`) || '').trim();
      if (matched && nameLookup.has(matched.id))
        names.push(nameLookup.get(matched.id).display);
      else if (!matched && id && nameLookup.has(id))
        names.push(nameLookup.get(id).display);
      else names.push(rawName);
    }
    if (!names.some(Boolean)) return;
    cards.push({
      type: 'relay',
      eventNumber: config ? config.eventNumber : '',
      eventName,
      level,
      legCount,
      swimmerDisplayNames: names,
    });
  });

  // Assignment rows are written in the optimizer's internal build order
  // (grade-restricted events first, etc.), not event order — sort by Event #
  // so cards come out in the order a coach will actually hand them out.
  entryCardsSortByEventNumber_(cards);

  const title = `Relay Entry Cards - ${Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  )}`;
  const result = entryCardsBuildDoc_(spreadsheet, title, cards);
  if (!result) return;
  if (!silent)
    SpreadsheetApp.getUi().alert(
      `Generated ${cards.length} relay entry card(s).\n\n${result.url}`
    );
  return { docId: result.doc.getId(), url: result.url, cardCount: cards.length };
}
