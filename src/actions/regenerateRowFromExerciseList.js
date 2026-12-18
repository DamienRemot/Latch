/**
 * Regenerates a whole exercise row (unit, reps/weight, rest, comments) from the
 * exercise list, for the given (exercise, equipment) pair, and restyles it as
 * grey/italic reminders. A pair never done gives an empty reminder.
 * Called when the exercise or its equipment changes on a single row.
 */
function regenerateRowFromExerciseList(workoutSheet, exerciseListSheet, workoutRow, exerciseName, equipment, exerciseListKeys) {
  const dataRange = workoutSheet
    .getRange(workoutRow, WORKOUT_DATA_START_COL, 1, DATA_COL_COUNT);

  const indexInList = exerciseListKeys.indexOf(exerciseKey(exerciseName, equipment));
  if (indexInList === -1) {
    dataRange.clearContent();
    return;
  }

  const exerciseRowInList = EXERCISE_LIST_FIRST_ROW + indexInList;

  const storedData = exerciseListSheet
    .getRange(exerciseRowInList, EXERCISE_LIST_DATA_START_COL, 1, DATA_COL_COUNT)
    .getValues();
  dataRange.setValues(storedData);

  const repsAndWeightRange = workoutSheet
    .getRange(workoutRow, EXERCISE_REPS_COLS[0], 1, REPS_AND_WEIGHT_COL_COUNT);
  styleWorkoutReminders(repsAndWeightRange);
}