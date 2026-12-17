/**
 * Colors each row of the program sheet with the light color of the matching
 * day, defined in WORKOUT_COLOR_PALETTE.
 */
function colorProgramSheet(programSheet) {
  // count the workouts and stop if there are none
  const workoutCount = programSheet.getLastRow() - PROGRAM_HEADER_ROW;
  if (workoutCount < 1) return;

  // read the list of days/workouts
  const workoutNames = programSheet
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, PROGRAM_START_COL, workoutCount, 1)
    .getValues();

  // color each row according to WORKOUT_COLOR_PALETTE
  workoutNames.forEach((row, i) => {
    const colors = WORKOUT_COLOR_PALETTE[row[0]];
    if (!colors) return;

    const rowNumber = PROGRAM_FIRST_WORKOUT_ROW + i;
    programSheet
      .getRange(rowNumber, PROGRAM_START_COL, 1, PROGRAM_COL_COUNT)
      .setBackground(colors.light);
  });
}


/**
 * Colors the day selector of the workout sheet with the light color of the
 * currently selected day, and the table header with the strong color of the
 * same day.
 */
function colorWorkoutSheet(workoutSheet) {
  // read the day shown in the selector and its colors
  const workoutNameCell = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_START_COL);
  const workoutName = workoutNameCell.getValue();
  const colors = WORKOUT_COLOR_PALETTE[workoutName];
  if (!colors) return;

  // color the selector and the table header
  workoutNameCell
    .setBackground(colors.light);
  workoutSheet
    .getRange(WORKOUT_HEADER_ROW, WORKOUT_START_COL, 1, STANDARD_COL_COUNT)
    .setBackground(colors.background);
}


/**
 * Colors the title row of a history table: the title cell with the strong
 * color of the day, and the stat cells with its light color.
 */
function colorHistoryTable(historySheet, titleRow, workoutName) {
  const colors = WORKOUT_COLOR_PALETTE[workoutName];
  if (!colors) return;
  historySheet
    .getRange(titleRow, HISTORY_TABLE_START_COL)
    .setBackground(colors.background);
  historySheet
    .getRange(titleRow, HISTORY_TABLE_TIME_LABEL_COL, 1, HISTORY_TABLE_STATS_COL_COUNT)
    .setBackground(colors.light);
}