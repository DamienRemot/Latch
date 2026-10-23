/**
 * Archives the table of the workout sheet into the right history sheet
 * stacking it below the tables already there.
 */
function archiveWorkoutToHistory(workoutSheet) {
  const spreadsheet = workoutSheet.getParent();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // count the exercise rows of the workout
  const exerciseRowCount = workoutSheet.getLastRow() - WORKOUT_FIRST_EXERCISE_ROW + 1;
  if (exerciseRowCount <= 0) return;
  const tableRowCount = 1 + exerciseRowCount;

  // find the history sheet where this workout must be archived
  const historyResult = getOrCreateHistorySheetForDate(spreadsheet, today);
  const historySheet = historyResult.sheet;

  // find the next free row for the new history table
  const titleRow = historySheet.getLastRow() + HISTORY_TABLE_GAP_ROW_COUNT + 1;

  // read the workout name (day and session)
  const workoutName = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, STANDARD_START_COL)
    .getValue();

  // read the total time of the workout
  const totalTime = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL)
    .getDisplayValue();

  // write the title and stats of the new history table
  historySheet
    .getRange(titleRow, STANDARD_START_COL)
    .setValue(workoutName);
  historySheet
    .getRange(titleRow, STANDARD_START_COL + 1)
    .setValue('Temps total');
  historySheet
    .getRange(titleRow, STANDARD_START_COL + 2)
    .setValue(totalTime);
  historySheet
    .getRange(titleRow, STANDARD_START_COL + 3)
    .setValue('Faite le');
  historySheet
    .getRange(titleRow, STANDARD_START_COL + 4)
    .setValue(today);

  // copy the content (values and format) of the workout table
  const sourceRange = workoutSheet
    .getRange(WORKOUT_HEADER_ROW, 1, tableRowCount, STANDARD_COL_COUNT);
  const destinationRange = historySheet
    .getRange(titleRow + 1, STANDARD_START_COL, tableRowCount, STANDARD_COL_COUNT);
  sourceRange.copyTo(destinationRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  sourceRange.copyTo(destinationRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

  // color the table according to the day and format its content
  colorierUnHistorique(historySheet, titleRow, workoutName);
  mettreEnFormeUnHistorique(historySheet, titleRow, tableRowCount);
}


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
    mettreEnFormeNouvelleFeuilleSemaine(newHistorySheet);

    // if the target date is inside this new week then return it
    if (targetDate.getTime() >= newStartDate.getTime() && targetDate.getTime() <= newEndDate.getTime()) {
      return { sheet: newHistorySheet, number: currentHistoryNumber };
    }

    currentStartDate = newStartDate;
  }
}