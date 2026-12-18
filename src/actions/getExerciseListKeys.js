/**
 * Returns the lookup key of every row of the exercise list, in sheet order,
 * so that the index in the array matches the row (EXERCISE_LIST_FIRST_ROW + index).
 */
function getExerciseListKeys(exerciseListSheet) {
  const lastExerciseListRow = exerciseListSheet.getLastRow();
  const rowCount = Math.max(lastExerciseListRow - EXERCISE_LIST_FIRST_ROW + 1, 1);
  const colCount = EXERCISE_LIST_EQUIPMENT_COL - EXERCISE_LIST_START_COL + 1;

  return exerciseListSheet
    .getRange(EXERCISE_LIST_FIRST_ROW, EXERCISE_LIST_START_COL, rowCount, colCount)
    .getValues()
    .map(row => exerciseKey(row[0], row[colCount - 1]));
}