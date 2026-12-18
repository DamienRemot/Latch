/**
 * Archives the table of the workout sheet into the right history sheet
 * stacking it below the tables already there. Exercise and equipment are
 * merged in a single column "exercise (equipment)".
 */
function archiveWorkoutToHistory(workoutSheet) {
  const spreadsheet = workoutSheet.getParent();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // count the exercise rows of the workout
  const exerciseRowCount = workoutSheet.getLastRow() - WORKOUT_FIRST_EXERCISE_ROW + 1;
  if (exerciseRowCount <= 0) return;
  const tableRowCount = 1 + exerciseRowCount; // header row + exercise rows

  // find the history sheet where this workout must be archived
  const historyResult = getOrCreateHistorySheetForDate(spreadsheet, today);
  const historySheet = historyResult.sheet;

  // find the next free row for the new history table
  const titleRow = historySheet.getLastRow() + HISTORY_TABLE_GAP_ROW_COUNT + 1;

  // read the workout name (day and session)
  const workoutName = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_START_COL)
    .getValue();

  // read the total time of the workout (a reminder is not a real time)
  const timeCell = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL);
  const totalTime = hasReminderStyle(timeCell) ? '' : timeCell.getDisplayValue();

  // write the title and stats of the new history table
  historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL)
    .setValue(workoutName);
  historySheet
    .getRange(titleRow, HISTORY_TABLE_TIME_LABEL_COL)
    .setValue(HISTORY_TABLE_TIME_LABEL);
  historySheet
    .getRange(titleRow, HISTORY_TABLE_TIME_VALUE_COL)
    .setValue(totalTime);
  historySheet
    .getRange(titleRow, HISTORY_TABLE_DONE_ON_LABEL_COL)
    .setValue(HISTORY_TABLE_DONE_ON_LABEL);
  historySheet
    .getRange(titleRow, HISTORY_TABLE_DONE_ON_VALUE_COL)
    .setValue(today);

  // data columns (unit, reps/weight, rest, comments): values and format, one column to the left
  const sourceDataRange = workoutSheet
    .getRange(WORKOUT_HEADER_ROW, WORKOUT_DATA_START_COL, tableRowCount, DATA_COL_COUNT);
  const destinationDataRange = historySheet
    .getRange(titleRow + 1, HISTORY_TABLE_START_COL + 1, tableRowCount, DATA_COL_COUNT);
  sourceDataRange.copyTo(destinationDataRange, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  sourceDataRange.copyTo(destinationDataRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

  // first column: format of the exercise column, "exercise | equipment" as value
  const sourceNameRange = workoutSheet
    .getRange(WORKOUT_HEADER_ROW, WORKOUT_START_COL, tableRowCount, 1);
  const destinationNameRange = historySheet
    .getRange(titleRow + 1, HISTORY_TABLE_START_COL, tableRowCount, 1);
  sourceNameRange.copyTo(destinationNameRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

  const mergedNames = workoutSheet
    .getRange(WORKOUT_HEADER_ROW, WORKOUT_START_COL, tableRowCount, 2)
    .getValues()
    .map((row, i) => [i === 0 ? HISTORY_EXERCISE_HEADER_LABEL : mergeExerciseAndEquipment(row[0], row[1])]);
  destinationNameRange.setValues(mergedNames);

  // color the table according to the day and format its content
  colorHistoryTable(historySheet, titleRow, workoutName);
  formatHistoryTable(historySheet, titleRow, tableRowCount);
}


// ---------------------------------------------------------------------------
// Helper: name of an exercise row in the history.
// Used only by archiveWorkoutToHistory.
// ---------------------------------------------------------------------------

/**
 * "exercise (equipment)", or just the exercise when there is no equipment.
 */
function mergeExerciseAndEquipment(exerciseName, equipment) {
  if (!exerciseName) return '';
  const normalized = normalizeEquipment(equipment);
  return normalized === ''
    ? String(exerciseName)
    : String(exerciseName) + HISTORY_EQUIPMENT_PREFIX + normalized + HISTORY_EQUIPMENT_SUFFIX;
}