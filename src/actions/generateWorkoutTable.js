/**
 * Generates the table of the workout sheet for the given day: clears the previous
 * table and replaces it with one row per exercise of the program, pre-filled
 * from the exercise list.
 */
function generateWorkoutTable(workoutSheet, programSheet, exerciseListSheet) {
  // find the row of today's workout in the program sheet
  const workoutName = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_START_COL)
    .getValue();
  const lastProgramRow = programSheet.getLastRow();
  const programWorkoutNames = programSheet
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, PROGRAM_START_COL, lastProgramRow - PROGRAM_HEADER_ROW, 1)
    .getValues()
    .map(row => row[0]);
  const workoutIndexInProgram = programWorkoutNames.indexOf(workoutName);
  if (workoutIndexInProgram === -1) {
    throw new Error(workoutNotInProgramMessage(workoutName));
  }
  const workoutRowInProgram = PROGRAM_FIRST_WORKOUT_ROW + workoutIndexInProgram;

  // read the exercises of this workout
  const exercisesText = programSheet
    .getRange(workoutRowInProgram, PROGRAM_EXERCISES_COL)
    .getValue();
  const workoutExerciseNames = exercisesText
    .split(PROGRAM_EXERCISES_SEPARATOR)
    .filter(name => name !== '');

  // clear the previous table (from the first exercise row to the last used row)
  const lastWorkoutRow = workoutSheet.getLastRow();
  const workoutExerciseCount = lastWorkoutRow - WORKOUT_FIRST_EXERCISE_ROW + 1;
  if (lastWorkoutRow >= WORKOUT_FIRST_EXERCISE_ROW) {
    workoutSheet
      .getRange(WORKOUT_FIRST_EXERCISE_ROW, WORKOUT_START_COL, workoutExerciseCount, STANDARD_COL_COUNT)
      .clearContent();
  }

  // load the names of the known exercises (used for lookups)
  const exerciseListNames = getExerciseListNames(exerciseListSheet);

  colorWorkoutSheet(workoutSheet);

  // write one row per exercise
  workoutExerciseNames.forEach((exerciseName, i) => {
    const workoutRow = WORKOUT_FIRST_EXERCISE_ROW + i;
    workoutSheet.getRange(workoutRow, WORKOUT_START_COL).setValue(exerciseName);
    regenerateRowFromExerciseList(workoutSheet, exerciseListSheet, workoutRow, exerciseName, exerciseListNames);
  });
}