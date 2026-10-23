/**
 * Finds the latest existing history sheet and checks whether the target date
 * falls inside it. If not, creates (empty) intermediate history sheets until the
 * target date is covered. Returns { sheet, number }.
 */
function getOrCreateHistorySheetForDate(spreadsheet, targetDate) {
  // find the sheets matching the pattern provided by the history prefix, sorted by number (latest first)
  const historyEntries = spreadsheet
    .getSheets()
    .map(sheet => ({ sheet: sheet, number: parseHistoryNumber(sheet.getName()) }))
    .filter(entry => entry.number !== null)
    .sort((a, b) => b.number - a.number);

  // fail if there is no history sheet at all
  if (historyEntries.length === 0) {
    throw new Error('No history sheet has been found. Create at least a first history sheet, providing a date range.');
  }

  // read latest history sheet
  const lastHistorySheet = historyEntries[0].sheet;
  const lastHistoryNumber = historyEntries[0].number;

  // read start date of the latest history sheet
  const startDate = new Date(
    lastHistorySheet
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL)
      .getValue()
  );
  startDate.setHours(0, 0, 0, 0);

  // read end date of the latest history sheet
  const endDate = new Date(
    lastHistorySheet
      .getRange(HISTORY_TITLE_ROW, HISTORY_END_DATE_COL)
      .getValue()
  );
  endDate.setHours(0, 0, 0, 0);

  // if the target date is inside the latest week, then nothing to create
  if (targetDate.getTime() >= startDate.getTime() && targetDate.getTime() <= endDate.getTime()) {
    return historyEntries[0];
  }

  // raise an error if the target date is before the latest existing week
  if (targetDate.getTime() < startDate.getTime()) {
    throw new Error('Today is before the start of the latest history sheet.');
  }

  let currentHistoryNumber = lastHistoryNumber;
  let currentStartDate = new Date(startDate);
  while (true) {
    // move on to the next week
    currentHistoryNumber++;
    const newStartDate = new Date(currentStartDate);
    newStartDate.setDate(newStartDate.getDate() + 7);
    const newEndDate = new Date(newStartDate);
    newEndDate.setDate(newEndDate.getDate() + 6);

    // create the new history sheet
    const newHistorySheet = spreadsheet
      .insertSheet(historySheetName(currentHistoryNumber), HISTORY_SHEET_START_INDEX);

    newHistorySheet
      .getRange(HISTORY_TITLE_ROW, STANDARD_START_COL)
      .setValue('Semaine du');
    newHistorySheet
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL)
      .setValue(newStartDate);
    newHistorySheet
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL + 1)
      .setValue('au');
    newHistorySheet
      .getRange(HISTORY_TITLE_ROW, HISTORY_END_DATE_COL)
      .setValue(newEndDate);

    // format the new sheet
    formatNewHistorySheet(newHistorySheet);

    // if the target date is inside this new week then return it
    if (targetDate.getTime() >= newStartDate.getTime() && targetDate.getTime() <= newEndDate.getTime()) {
      return { sheet: newHistorySheet, number: currentHistoryNumber };
    }

    currentStartDate = newStartDate;
  }
}



// ---------------------------------------------------------------------------
// Helpers: naming convention of the history sheets ("<prefix> <number>").
// Used only by getOrCreateHistorySheetForDate; the prefix itself is defined
// in config/sheetNames.js (HISTORY_SHEET_PREFIX).
// ---------------------------------------------------------------------------

/**
 * Builds the name of a history sheet from its number (e.g. 7 -> "Semaine 7").
 */
function historySheetName(historyNumber) {
  return HISTORY_SHEET_PREFIX + historyNumber;
}


/**
 * Extracts the number from a history sheet name (e.g. "Semaine 7" -> 7).
 * Returns null if the sheet is not a history sheet.
 */
function parseHistoryNumber(sheetName) {
  const match = new RegExp('^' + HISTORY_SHEET_PREFIX + '(\\d+)$').exec(sheetName);
  return match ? parseInt(match[1], 10) : null;
}