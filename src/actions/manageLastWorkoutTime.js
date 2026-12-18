/**
 * Shows the time of the last saved workout in the timer cell, as a grey/italic
 * reminder. Leaves the cell empty when there is none.
 */
function showLastWorkoutTime(workoutSheet, programSheet, programRow) {
  const timeCell = workoutSheet.getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL);
  const lastTimeCell = programSheet.getRange(programRow, PROGRAM_LAST_TIME_COL);

  timeCell.clearContent();
  removeWorkoutReminderStyle(timeCell);
  if (lastTimeCell.isBlank()) return;

  lastTimeCell.copyTo(timeCell, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  timeCell.setNumberFormat(lastTimeCell.getNumberFormat());
  styleWorkoutReminders(timeCell);
}


/**
 * Stores the time of the workout just done in the program sheet, to show it as a
 * reminder next time. Does nothing when the time is empty or still a reminder.
 */
function saveLastWorkoutTime(workoutSheet, programSheet) {
  const timeCell = workoutSheet.getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL);
  if (timeCell.isBlank() || hasReminderStyle(timeCell)) return;

  const workoutName = workoutSheet.getRange(WORKOUT_TITLE_ROW, WORKOUT_START_COL).getValue();
  const programRow = getProgramWorkoutRow(programSheet, workoutName);
  if (programRow === -1) return;

  const target = programSheet.getRange(programRow, PROGRAM_LAST_TIME_COL);
  timeCell.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  target.setNumberFormat(timeCell.getNumberFormat());
}