/**
 * Regenerates a whole exercise row (unit, reps/weight, rest, comments) from the
 * exercise list, and restyles it as grey/italic reminders.
 * Called by onEdit when the exercise (first column) changes on a single row.
 */
function regenerateRowFromExerciseList(workoutSheet, exerciseListSheet, workoutRow, exerciseName, exerciseListNames) {
  const indexInExerciseList = exerciseListNames.indexOf(exerciseName);
  if (indexInExerciseList === -1) {
    return;
  }

  const exerciseRowInList = EXERCISE_LIST_FIRST_ROW + indexInExerciseList;

  const storedData = exerciseListSheet
    .getRange(exerciseRowInList, EXERCISE_LIST_DATA_START_COL, 1, STANDARD_COL_COUNT - 1)
    .getValues();

  const dataRange = workoutSheet
    .getRange(workoutRow, WORKOUT_DATA_START_COL, 1, STANDARD_COL_COUNT - 1);
  dataRange.setValues(storedData);

  const repsAndWeightRange = workoutSheet
    .getRange(workoutRow, EXERCISE_REPS_COLS[0], 1, REPS_AND_WEIGHT_COL_COUNT);

  styleWorkoutReminders(repsAndWeightRange);
}