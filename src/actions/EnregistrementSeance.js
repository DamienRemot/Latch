/**
 * Saves the workout of the day: copies each exercise's latest values into the
 * exercise list, restyles the reminders, archives the workout in the history
 * and clears the timer cell.
 */
function saveWorkout() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME);
  const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);

  const lastWorkoutRow = workoutSheet.getLastRow();
  const lastExerciseListRow = exerciseListSheet.getLastRow();

  // read names of the exercises already stored in the exercise list
  const exerciseListNames = exerciseListSheet
    .getRange(EXERCISE_LIST_FIRST_ROW, STANDARD_START_COL, Math.max(lastExerciseListRow - EXERCISE_LIST_FIRST_ROW + 1, 1), 1)
    .getValues()
    .map(r => r[0]);

  // go through each exercise row of today's workout
  for (let workoutRow = WORKOUT_FIRST_EXERCISE_ROW; workoutRow <= lastWorkoutRow; workoutRow++) {
    const exerciseName = workoutSheet
      .getRange(workoutRow, STANDARD_START_COL)
      .getValue(); 
    if (!exerciseName) continue;

    // read the new data of the exercise (unit, sets, rest, comments)
    const newExerciseData = workoutSheet
      .getRange(workoutRow, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
      .getValues()[0];

    // look for the exercise in the exercise list
    const exerciseIndexInList = exerciseListNames.indexOf(exerciseName);
    let exerciseListRow;
    if (exerciseIndexInList !== -1) {
      exerciseListRow = EXERCISE_LIST_FIRST_ROW + exerciseIndexInList;
    } else {
      // append new exercise at the end of the exercise list
      exerciseListRow = exerciseListSheet.getLastRow() + 1;
      exerciseListSheet
        .getRange(exerciseListRow, STANDARD_START_COL)
        .setValue(exerciseName); 
      exerciseListNames.push(exerciseName);
    }

    // write the exercise data in the exercise list
    exerciseListSheet
      .getRange(exerciseListRow, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
      .setValues([newExerciseData]);

  }

  // format the rows added to the exercise list, if any
  const newLastExerciseListRow = exerciseListSheet.getLastRow();
  if (newLastExerciseListRow > lastExerciseListRow) {
    mettreEnFormeListeExercice(exerciseListSheet, lastExerciseListRow, newLastExerciseListRow);
  }

  // restyle the workout rows as grey/italic reminders of the values just saved
  const workoutExerciseCount = lastWorkoutRow - WORKOUT_FIRST_EXERCISE_ROW + 1;
  const repsAndWeightRange = workoutSheet
    .getRange(WORKOUT_FIRST_EXERCISE_ROW, EXERCISE_REPS_COLS[0], workoutExerciseCount, REPS_AND_WEIGHT_COL_COUNT);
  styliserRappelsSeance(repsAndWeightRange);

  // archive the workout table in the history
  archiveWorkoutToHistory(workoutSheet);

  // clear the timer cell
  workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL)
    .clearContent();
}