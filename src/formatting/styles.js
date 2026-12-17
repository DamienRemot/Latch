/**
 * Formats a history table: title cell, stats cells, header and content,
 * then draws its borders.
 */
function formatHistoryTable(historySheet, titleRow, tableRowCount) {
  const titleCell = historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL);
  const timeLabelCell = historySheet
    .getRange(titleRow, HISTORY_TABLE_TIME_LABEL_COL);
  const timeValueCell = historySheet
    .getRange(titleRow, HISTORY_TABLE_TIME_VALUE_COL);
  const doneOnLabelCell = historySheet
    .getRange(titleRow, HISTORY_TABLE_DONE_ON_LABEL_COL);
  const doneOnValueCell = historySheet
    .getRange(titleRow, HISTORY_TABLE_DONE_ON_VALUE_COL);
  const titleAndStatsRange = historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL, 1, HISTORY_TABLE_TITLE_ROW_COL_COUNT);
  const headerRange = historySheet
    .getRange(titleRow + 1, HISTORY_TABLE_START_COL, 1, STANDARD_COL_COUNT);
  const tableContentRange = historySheet
    .getRange(titleRow + 2, HISTORY_TABLE_START_COL, tableRowCount - 1, STANDARD_COL_COUNT);

  titleCell
    .setFontColor('white');
  titleCell
    .setFontLine('underline');
  titleCell
    .setFontSize(HISTORY_TABLE_TITLE_FONT_SIZE);
  titleCell
    .setHorizontalAlignment('center');

  timeLabelCell
    .setHorizontalAlignment('right');

  timeValueCell
    .setHorizontalAlignment('left');

  doneOnLabelCell
    .setHorizontalAlignment('right');

  doneOnValueCell
    .setNumberFormat(HISTORY_DATE_FORMAT);
  doneOnValueCell
    .setHorizontalAlignment('left');

  titleAndStatsRange
    .setFontWeight('bold');
  titleAndStatsRange
    .setVerticalAlignment('middle');

  headerRange.setFontColor('white');

  tableContentRange.setFontColor(null);
  tableContentRange.setFontStyle('normal');

  setHistoryTableBorders(historySheet, titleRow, tableRowCount);
}


/**
 * Draws the borders of a history table: thick outline around the title row,
 * medium separator after the title cell, thick line under the table.
 */
function setHistoryTableBorders(historySheet, titleRow, tableRowCount) {
  const titleRange = historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL, 1, HISTORY_TABLE_TITLE_ROW_COL_COUNT);
  titleRange
    .setBorder(true, true, false, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
  titleRange
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL)
    .setBorder(null, null, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  historySheet
    .getRange(titleRow + tableRowCount, HISTORY_TABLE_START_COL, 1, STANDARD_COL_COUNT)
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
}


/**
 * Formats a newly created history sheet: title cell, dates, column widths
 * and row heights.
 */
function formatNewHistorySheet(newHistorySheet) {
  const titleCell = newHistorySheet
    .getRange(HISTORY_TITLE_ROW, HISTORY_TITLE_COL);
  titleCell.setFontWeight('bold');
  titleCell.setFontSize(HISTORY_MAIN_TITLE_FONT_SIZE);
  titleCell.setHorizontalAlignment('center');
  titleCell.setVerticalAlignment('middle');

  const datesRange = newHistorySheet
    .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL, 1, HISTORY_DATES_COL_COUNT);
  datesRange.setFontWeight('bold');
  datesRange.setHorizontalAlignment('center');
  datesRange.setVerticalAlignment('middle');

  STANDARD_TABLE_COL_WIDTHS.forEach((width, i) => {
    newHistorySheet
      .setColumnWidth(i + 1, width);
  });
  newHistorySheet
    .setRowHeights(1, newHistorySheet.getMaxRows(), HISTORY_ROW_HEIGHT);
}


/**
 * Draws the borders of the rows added to the exercise list.
 */
function formatExerciseList(exerciseListSheet, oldLastRow, newLastRow) {
  const newExerciseCount = newLastRow - oldLastRow;

  const newExercisesRange = exerciseListSheet
    .getRange(oldLastRow + 1, EXERCISE_LIST_START_COL, newExerciseCount, STANDARD_COL_COUNT);
  newExercisesRange
    .setBorder(true, null, null, null, null, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  newExercisesRange
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  newExercisesRange
    .setBorder(null, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);

  exerciseListSheet
    .getRange(oldLastRow + 1, EXERCISE_REPS_COLS[0], newExerciseCount, REPS_AND_WEIGHT_COL_COUNT)
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  EXERCISE_REPS_COLS.forEach(repsCol => {
    exerciseListSheet
      .getRange(oldLastRow + 1, repsCol, newExerciseCount, SET_COL_COUNT)
      .setBorder(null, null, null, null, false, null);
  });
}


/**
 * Styles the reps/weight cells as grey/italic reminders of the last workout.
 */
function styleWorkoutReminders(repsAndWeightRange) {
  repsAndWeightRange.setFontColor(REMINDER_FONT_COLOR);
  repsAndWeightRange.setFontStyle('italic');
}


/**
 * Removes the reminder style (grey/italic) from the given cell or range.
 */
function removeWorkoutReminderStyle(range) {
  range.setFontColor(null);
  range.setFontStyle('normal');
}