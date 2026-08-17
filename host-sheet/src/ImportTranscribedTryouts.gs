/** =========================
 *  One-time import: 2026 tryout times transcribed from photographed
 *  roster/time sheets (swim_times_transcribed.xlsx). Adds any swimmer not
 *  already on the Swimmers roster, then fills in blank Tryouts time cells
 *  by name. Never overwrites a cell that already has a value.
 *
 *  Run manually from the Apps Script editor: importTranscribedTryoutTimes2026
 *  =========================
 */

// [name, gender, 50 Free, *50 Fly, 100 Fly, 100 IM, 200 IM, *50 Back,
//  100 Back, 200 Free, *50 Breast, 100 Breast, 100 Free, *200F, 500 Free, note]
const TRANSCRIBED_TRYOUT_TIMES_2026 = [
  ['Ace Garcia', 'M', '23.6', '', '', '', '2:07.14', '', '', '', '', '1:06.8', '50.90', '', '', '200 IM corrected from 2:03.14 after learning Brigitta crosses her 7s.'],
  ['Alex Blood', 'M', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
  ['Beckham Dodds', 'M', '29.8', '', '', '1:30.4', '', '', '', '', '', '1:38', '1:08.8', '', '', 'A stray mark appears in the 200 IM cell; not entered as a time.'],
  ['Cole Bryson', 'M', '29.72', '', '', '', '2:59.07', '', '', '', '', '1:22.17', '1:05.8', '', '', ''],
  ['Connor Roy', 'M', '24.47', '', '', '', '2:10', '', '', '', '', '1:04.13', '52.27', '', '', ''],
  ['Davis Crowley', 'M', '29.33', '', '', '', '2:57.10', '', '', '', '', '1:24.57', '1:05.53', '', '', ''],
  ['Edward Naseath', 'M', '', '', '', '', '2:36.2', '', '', '', '', '1:24.2', '1:01.21', '', '', ''],
  ['Garret Black', 'M', '28.28', '', '', '', '2:37', '', '', '', '', '1:15', '59.72', '', '', ''],
  ['Gavin Schmiege', 'M', '25.8', '', '', '', '2:36.8', '', '', '', '', '1:17.3', '57.4', '', '', ''],
  ['Jacek Brown', 'M', '24.47', '', '1:01.36', '', '2:32', '', '1:03.5', '', '', '1:09.2', '52.14', '', '', ''],
  ['Jakob Figueroa', 'M', '33.8', '', '', '1:32.37', '', '', '', '', '', '1:39.36', '1:18.9', '', '', 'Crossed-out writing appears in the 100 Fly area; only the clear replacement time was entered.'],
  ['Logan Channer', 'M', '27.00', '', '1:12.93', '', '', '', '1:17.9', '', '', '1:31', '1:05.6', '', '', 'Crossed-out writing appears in the 100 IM area.'],
  ['Maddox Disch', 'M', '23.09', '', '55.01', '', '2:19.2', '', '1:02.41', '', '', '1:08.03', '50.05', '1:56.64', '5:39.21', 'Slash marks appear in several empty event cells; treated as no time.'],
  ['Matthew Blood', 'M', '26.8', '', '', '', '', '', '1:06.5', '', '', '', '', '2:13.7', '', '100 Back and *200 F are from the supplementary male sheet.'],
  ['Mitchel Blackburn', 'M', '30.09', '', '', '', '2:53', '', '', '', '', '1:28.74', '1:09.6', '', '', ''],
  ['Noah Figueroa', 'M', '28', '', '', '', '2:47', '', '', '', '', '1:19.28', '1:00', '', '', ''],
  ['Oliver Matta', 'M', '28.4', '', '', '', '2:49', '', '', '', '', '1:22.54', '1:01.5', '', '', ''],
  ['Raif Brown', 'M', '26.2', '', '1:09.50', '', '2:15', '', '1:00.57', '', '', '1:10.08', '55.7', '', '', 'A small crossed/illegible mark appears in the 100 IM cell.'],
  ['Scott Ong', 'M', '36.28', '', '', '1:41.52', '', '', '', '', '', '', '1:19.05', '', '', ''],
  ['Sean Campbell', 'M', '26.68', '', '', '', '2:37', '', '', '', '', '1:20.4', '59.13', '', '', ''],
  ['Shire Garcia', 'M', '26.8', '', '', '', '2:28.55', '', '', '', '', '1:21.84', '56.84', '', '', ''],
  ['Abby Pratt', 'F', '41.3', '', '', '1:43.45', '', '', '', '', '', '1:49.77', '1:26.81', '', '', ''],
  ['Abigail Chally', 'F', '28.53', '', '', '', '2:46.15', '', '', '', '', '1:31.73', '1:01.66', '', '', ''],
  ["Abigail O'Brien", 'F', '1:01.69', '', '', '', '', '', '', '', '', '', '1:00*', '', '', '100 Free value confirmed by handwritten margin note; asterisk preserved.'],
  ['Adelaide Gruenberg', 'F', '28.68', '', '', '', '2:43', '', '', '', '', '', '', '', '', ''],
  ['Ainsley Figueroa', 'F', '37.2', '', '', '1:33.04', '', '', '', '', '', '1:31', '1:22', '', '', '100 Free 1:22 confirmed by margin note.'],
  ['Alesia Herwey', 'F', '31.8', '', '', '', '3:03.7', '', '', '', '', '1:44.60', '1:22?', '', '', '100 Free row alignment is unclear in the photo; flagged rather than guessed.'],
  ['Anna Walker', 'F', '49.2', '', '', '', '4:21.1', '', '', '', '', '1:39.5', '1:48.3', '', '', '100 Free 1:48.3 confirmed by margin note.'],
  ['Avery Dodds', 'F', '31.4', '', '', '1:32.15', '', '', '', '', '', '1:59.70', '1:08.9', '', '', ''],
  ['Avery Emery', 'F', '43.07', '', '', '1:37.08?', '', '', '', '', '', '1:33.41', '1:35.01', '', '', '100 IM handwriting is overwritten/uncertain; 100 Free 1:35.01 confirmed by margin note.'],
  ['Brinna Gann', 'F', '43.45', '', '', '', '3:34.05', '', '', '', '', '2:02.6', '1:16.6', '', '', ''],
  ['Callie Temple', 'F', '28.9', '', '', '', '2:39.0', '', '', '', '', '1:42', '1:27.8', '', '', ''],
  ['Charlotte Binder', 'F', '32.0', '', '', '', '2:44', '', '', '', '', '1:10.13', '1:03', '', '', ''],
  ['Cierra Knapp', 'F', '32.00', '', '', '', '3:01.23', '', '', '', '', '1:26.5', '1:07.26', '', '', ''],
  ['Ella Logan', 'F', '31.17', '', '', '', '2:55', '', '', '', '', '1:39.44', '1:10.8', '', '', ''],
  ['Ellie Johnson', 'F', '1:05', '', '', '3:21.79', '', '', '', '', '2:14.52', '2:14.52*', '2:33.68', '', '', 'The breast entries are unusual; preserved exactly as read.'],
  ["Emmalyn O'Brien", 'F', '55.5', '', '', '2:20.3', '', '', '', '', '', '2:18.74', '50.3*', '', '', "100 Free 50.3* confirmed by margin note; unusual versus 50 Free, preserved as written."],
  ['Emree Portteus', 'F', '32', '', '', '', '3:05', '', '', '', '', '1:25', '1:08.5', '', '', ''],
  ['Jenna Archabal', 'F', '44', '', '', '1:44.12', '', '', '', '', '', '1:45.1', '1:39.3', '', '', ''],
  ['Josie Cafferty', 'F', '33.31', '', '', '', '3:06', '', '', '', '', '1:45.36', '1:10.6', '', '', ''],
  ['Kara Sigman', 'F', '32.6', '', '', '', '3:09', '', '', '', '', '1:30', '1:14', '', '', ''],
  ['Kate Poulson', 'F', '37.2', '', '', '', '3:16.09', '', '', '', '', '1:29.2', '1:19.9', '', '', ''],
  ['Lily Gentry', 'F', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
  ['Madeleine Bean', 'F', '41', '', '', '1:51.80', '', '', '', '', '', '2:09.32', '1:33.5', '', '', ''],
  ['Mirja Brewer', 'F', '', '', '', '', '', '', '', '', '', '1:34.45', '', '', '', '100 Breast row alignment is somewhat uncertain.'],
  ['Miya Beaufort', 'F', '31', '', '', '', '2:50', '', '', '', '', '1:24', '1:08.9', '', '', ''],
  ['Nicole Shen', 'F', '', '', '', '', '', '', '', '', '', '', '', '', '', ''],
  ['Olivia Hussmann', 'F', '27.23', '', '', '', '2:37.6', '', '', '', '', '1:25.84', '58.82', '', '', '200 IM last digit is slightly overwritten but reads as 2:37.6.'],
  ['Samyuktha Shyam', 'F', '37.08', '', '', '1:42.68', '', '', '', '', '', '1:54.30', '1:25.30', '', '', ''],
  ['Sarah Jensen', 'F', '38.53', '', '', '', '', '', '', '', '', '1:57.73', '1:25.9', '', '', ''],
  ['Scotlyn Huffaker', 'F', '28.67', '', '', '', '2:44', '', '', '', '', '1:32', '1:02.3', '', '', ''],
  ['Selene Campbell', 'F', '31', '', '', '', '2:40.10', '', '', '', '', '1:28.5', '1:06.3', '', '', ''],
  ['Teneale Wilson', 'F', '27.6', '', '', '', '2:35', '', '', '', '', '1:23', '59.00', '', '', ''],
];

// Diagnostic only — logs the raw Swimmers row(s) for a name so we can see
// why they were excluded from the active roster used by Tryouts sync.
function diagnoseSwimmerRow_(nameQuery) {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  const values = roster.getDataRange().getValues();
  const header = values[0];
  const query = nameQuery.trim().toLocaleLowerCase();
  const matches = values
    .slice(1)
    .filter(row => String(row[1] || '').trim().toLocaleLowerCase().includes(query));
  Logger.log(`Header: ${JSON.stringify(header)}`);
  if (!matches.length) {
    Logger.log(`No Swimmers row found matching "${nameQuery}".`);
  }
  matches.forEach(row => Logger.log(JSON.stringify(row)));
}

function diagnoseBeckhamDodds() {
  diagnoseSwimmerRow_('Beckham Dodds');
}

// One-time fix: Beckham Dodds already existed on the Swimmers roster with a
// blank Gender cell, which excludes him from getActiveRoster_() and thus
// from the Tryouts sheet. The transcription confirms his gender is 'M'.
function fixBeckhamDoddsGender() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  const values = roster.getDataRange().getValues();
  const header = values[0].map(value => String(value || '').trim());
  const nameCol = header.indexOf('Name');
  const genderCol = header.indexOf('Gender');
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][nameCol] || '').trim() === 'Beckham Dodds') {
      roster.getRange(i + 1, genderCol + 1).setValue('M');
      Logger.log(`Set Gender=M for Beckham Dodds at row ${i + 1}.`);
      return;
    }
  }
  Logger.log('Beckham Dodds not found.');
}

function importTranscribedTryoutTimes2026() {
  const spreadsheet = SpreadsheetApp.getActive();
  const roster = spreadsheet.getSheetByName(STREAMLINED_ROSTER.roster);
  if (!roster) throw new Error('Missing Swimmers sheet.');

  const rosterValues = roster.getDataRange().getValues();
  const rosterHeaderIndex = indexHeaders_(
    rosterValues[0].map(value => String(value || '').trim())
  );
  const knownNames = new Set(
    rosterValues
      .slice(1)
      .map(row =>
        String(getCell_(row, rosterHeaderIndex, 'Name') || '')
          .trim()
          .toLocaleLowerCase()
      )
      .filter(Boolean)
  );

  const newRosterRows = [];
  TRANSCRIBED_TRYOUT_TIMES_2026.forEach(record => {
    const name = record[0];
    const key = name.toLocaleLowerCase();
    if (knownNames.has(key)) return;
    const gender = record[1];
    const note = record[15];
    newRosterRows.push([
      Utilities.getUuid(),
      name,
      '',
      gender,
      'Unknown',
      true,
      note
        ? `Imported from 2026 tryout photo transcription: ${note}`
        : 'Added from 2026 tryout photo transcription.',
    ]);
    knownNames.add(key);
  });

  if (newRosterRows.length) {
    roster
      .getRange(
        roster.getLastRow() + 1,
        1,
        newRosterRows.length,
        STREAMLINED_ROSTER_HEADERS.length
      )
      .setValues(newRosterRows);
  }

  syncTryoutsFromRoster_();

  const tryouts = spreadsheet.getSheetByName(STREAMLINED_ROSTER.tryouts);
  const tryoutValues = tryouts.getDataRange().getValues();
  const tryoutHeaderIndex = indexHeaders_(
    tryoutValues[0].map(value => String(value || '').trim())
  );
  const nameColumn = tryoutHeaderIndex['Name'];
  const rowIndexByName = new Map();
  for (let i = 1; i < tryoutValues.length; i++) {
    const name = String(tryoutValues[i][nameColumn] || '')
      .trim()
      .toLocaleLowerCase();
    if (name) rowIndexByName.set(name, i);
  }

  const eventHeaders = streamlinedTryoutHeaders_().slice(3);
  let timesWritten = 0;
  let cellsSkippedNonBlank = 0;
  const notFound = [];

  TRANSCRIBED_TRYOUT_TIMES_2026.forEach(record => {
    const name = record[0];
    const rowIndex = rowIndexByName.get(name.toLocaleLowerCase());
    if (rowIndex === undefined) {
      notFound.push(name);
      return;
    }
    const times = record.slice(2, 2 + eventHeaders.length);
    times.forEach((value, eventIndex) => {
      if (!value) return;
      const columnIndex = 3 + eventIndex; // 0-based: ID, Name, Gender, then events
      if (String(tryoutValues[rowIndex][columnIndex] || '').trim() !== '') {
        cellsSkippedNonBlank++;
        return;
      }
      tryoutValues[rowIndex][columnIndex] = value;
      timesWritten++;
    });
  });

  tryouts
    .getRange(1, 1, tryoutValues.length, tryoutValues[0].length)
    .setValues(tryoutValues);

  const summary = [
    `${newRosterRows.length} new swimmer(s) added to Swimmers.`,
    `${timesWritten} tryout time(s) written to Tryouts.`,
    cellsSkippedNonBlank
      ? `${cellsSkippedNonBlank} cell(s) already had a value and were left unchanged.`
      : null,
    notFound.length
      ? `Could not find a Tryouts row for: ${notFound.join(', ')}`
      : null,
  ]
    .filter(Boolean)
    .join('\n');

  Logger.log(summary);
  try {
    // getUi() only works when triggered from the Sheet's own UI (menu click),
    // not when run directly from the Apps Script editor.
    SpreadsheetApp.getUi().alert('Tryout Import Complete', summary, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    // No UI context available (e.g. running from the script editor); the
    // summary is still available in the execution log via Logger.log above.
  }

  return summary;
}
