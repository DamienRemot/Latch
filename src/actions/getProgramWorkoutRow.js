/**
 * Row of a workout in the program sheet, or -1 if it is not there.
 */
function getProgramWorkoutRow(programSheet, workoutName) {
  const workoutCount = programSheet.getLastRow() - PROGRAM_HEADER_ROW;
  if (workoutCount < 1) return -1;

  const index = programSheet
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, PROGRAM_START_COL, workoutCount, 1)
    .getValues()
    .map(row => row[0])
    .indexOf(workoutName);
  return index === -1 ? -1 : PROGRAM_FIRST_WORKOUT_ROW + index;
}