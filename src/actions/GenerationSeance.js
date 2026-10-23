/**
 * Generates the table of the workout sheet for the given day: clears the previous
 * table and replaces it with one row per exercise of the program, pre-filled
 * from the exercise list.
 */
function generateWorkoutTable(workoutSheet, programSheet, exerciseListSheet) {
  // find the row of today's workout in the program sheet
  const workoutName = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, STANDARD_START_COL)
    .getValue();
  const lastProgramRow = programSheet.getLastRow();
  const programWorkoutNames = programSheet
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, STANDARD_START_COL, lastProgramRow - 1, 1)
    .getValues()
    .map(row => row[0]);
  const workoutIndexInProgram = programWorkoutNames.indexOf(workoutName);
  if (workoutIndexInProgram === -1) {
    throw new Error('Workout "' + workoutName + '" not found in the program sheet.');
  }
  const workoutRowInProgram = PROGRAM_FIRST_WORKOUT_ROW + workoutIndexInProgram;

  // read the exercises of this workout
  const exercisesText = programSheet
    .getRange(workoutRowInProgram, STANDARD_START_COL + 1)
    .getValue();
  const workoutExerciseNames = exercisesText
    .split(', ')
    .filter(name => name !== '');

  // clear the previous table (from the first exercise row to the last used row)
  const lastWorkoutRow = workoutSheet.getLastRow();
  const workoutExerciseCount = lastWorkoutRow - WORKOUT_FIRST_EXERCISE_ROW + 1;
  if (lastWorkoutRow >= WORKOUT_FIRST_EXERCISE_ROW) {
    workoutSheet
      .getRange(WORKOUT_FIRST_EXERCISE_ROW, STANDARD_START_COL, workoutExerciseCount, STANDARD_COL_COUNT)
      .clearContent();
  }
  
  // load the names of the known exercises (used for lookups)
  const exerciseListNames = getExerciseListNames(exerciseListSheet);

  colorWorkoutSheet(workoutSheet);

  // write one row per exercise
  workoutExerciseNames.forEach((exerciseName, i) => {
    const workoutRow = WORKOUT_FIRST_EXERCISE_ROW + i;
    workoutSheet.getRange(workoutRow, STANDARD_START_COL).setValue(exerciseName);
    regenerateRowFromExerciseList(workoutSheet, exerciseListSheet, workoutRow, exerciseName, exerciseListNames);
  });
}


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
    .getRange(exerciseRowInList, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
    .getValues();

  const dataRange = workoutSheet
    .getRange(workoutRow, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1);
  dataRange.setValues(storedData);

  const repsAndWeightRange = workoutSheet
    .getRange(workoutRow, EXERCISE_REPS_COLS[0], 1, REPS_AND_WEIGHT_COL_COUNT);

  styleWorkoutReminders(repsAndWeightRange);
}