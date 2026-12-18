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
    .getRange(titleRow + 1, HISTORY_TABLE_START_COL, 1, HISTORY_TABLE_COL_COUNT);
  const tableContentRange = historySheet
    .getRange(titleRow + 2, HISTORY_TABLE_START_COL, tableRowCount - 1, HISTORY_TABLE_COL_COUNT);

  titleCell
    .setFontColor(HEADER_FONT_COLOR);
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

  headerRange.setFontColor(HEADER_FONT_COLOR);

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
    .setBorder(true, true, false, true, null, null, BORDER_COLOR, BORDER_THICK);
  titleRange
    .setBorder(null, null, true, null, null, null, BORDER_COLOR, BORDER_MEDIUM);

  historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL)
    .setBorder(null, null, null, true, null, null, BORDER_COLOR, BORDER_MEDIUM);

  historySheet
    .getRange(titleRow + tableRowCount, HISTORY_TABLE_START_COL, 1, HISTORY_TABLE_COL_COUNT)
    .setBorder(null, null, true, null, null, null, BORDER_COLOR, BORDER_THICK);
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

  HISTORY_TABLE_COL_WIDTHS.forEach((width, i) => {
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
    .setBorder(true, null, null, null, null, true, BORDER_COLOR, BORDER_THIN);
  newExercisesRange
    .setBorder(null, null, null, null, true, null, BORDER_COLOR, BORDER_MEDIUM);
  newExercisesRange
    .setBorder(null, true, true, true, null, null, BORDER_COLOR, BORDER_THICK);

  exerciseListSheet
    .getRange(oldLastRow + 1, EXERCISE_REPS_COLS[0], newExerciseCount, REPS_AND_WEIGHT_COL_COUNT)
    .setBorder(null, null, null, null, true, null, BORDER_COLOR, BORDER_THIN);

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


/**
 * Formats a newly added equipment column of the equipment list.
 */
function formatNewEquipmentColumn(equipmentListSheet, targetCol) {
  const previousCol = targetCol - 1;
  const lastRow = Math.max(equipmentListSheet.getLastRow(), EQUIPMENT_LIST_HEADER_ROW);
  const rowCount = lastRow - EQUIPMENT_LIST_HEADER_ROW + 1;

  const previousColumn = equipmentListSheet.getRange(EQUIPMENT_LIST_HEADER_ROW, previousCol, rowCount, 1);
  const newColumn = equipmentListSheet.getRange(EQUIPMENT_LIST_HEADER_ROW, targetCol, rowCount, 1);

  // same format as the previous column (fill, font, alignment, borders)
  previousColumn.copyTo(newColumn, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  equipmentListSheet.setColumnWidth(targetCol, EQUIPMENT_LIST_COL_WIDTH);

  // the thick right border moves to the new last column
  previousColumn
    .setBorder(null, null, null, true, null, null, BORDER_COLOR, BORDER_THIN);
  newColumn
    .setBorder(null, null, null, true, null, null, BORDER_COLOR, BORDER_THICK);
}


/**
 * Formats a row added at the bottom of the equipment list.
 */
function formatNewEquipmentRow(equipmentListSheet, newRow) {
  const colCount = equipmentListSheet.getLastColumn() - EQUIPMENT_LIST_START_COL + 1;
  const newRange = equipmentListSheet.getRange(newRow, EQUIPMENT_LIST_START_COL, 1, colCount);

  // model: an inner row (two rows above), or the previous one when there is none
  const modelRow = newRow - 2 >= EQUIPMENT_LIST_FIRST_ROW ? newRow - 2 : newRow - 1;
  if (modelRow >= EQUIPMENT_LIST_FIRST_ROW) {
    equipmentListSheet
      .getRange(modelRow, EQUIPMENT_LIST_START_COL, 1, colCount)
      .copyTo(newRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }

  // thin line on top (replaces the previous closing line), thick line at the bottom
  newRange
    .setBorder(true, null, null, null, null, null, BORDER_COLOR, BORDER_THIN);
  newRange
    .setBorder(null, null, true, null, null, null, BORDER_COLOR, BORDER_THICK);
}

/**
 * True if the cell is styled as a reminder (italic), meaning its content is not
 * a value typed by the user.
 */
function hasReminderStyle(cell) {
  return cell.getFontStyle() === 'italic';
}