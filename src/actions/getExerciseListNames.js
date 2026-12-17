/**
 * Returns the names of all the exercises stored in the exercise list.
 */
function getExerciseListNames(exerciseListSheet) {
  const lastExerciseListRow = exerciseListSheet.getLastRow();
  return exerciseListSheet
    .getRange(EXERCISE_LIST_FIRST_ROW, EXERCISE_LIST_START_COL, Math.max(lastExerciseListRow - EXERCISE_LIST_FIRST_ROW + 1, 1), 1)
    .getValues()
    .map(row => row[0]);
}