/**
 * Saves the workout of the day: copies each (exercise, equipment) pair's latest
 * values into the exercise list, makes sure the pair is in the equipment catalog,
 * restyles the reminders, stores the time in the program sheet, archives the workout
 * in the history and clears the timer cell.
 */
function saveWorkout() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME);
  const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME);
  const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
  const equipmentListSheet = spreadsheet.getSheetByName(EQUIPMENT_LIST_SHEET_NAME);

  const lastWorkoutRow = workoutSheet.getLastRow();
  const lastExerciseListRow = exerciseListSheet.getLastRow();

  // keys of the (exercise, equipment) pairs already stored in the exercise list
  const exerciseListKeys = getExerciseListKeys(exerciseListSheet);
  const equipmentCatalog = getEquipmentCatalog(equipmentListSheet);

  // go through each exercise row of today's workout
  for (let workoutRow = WORKOUT_FIRST_EXERCISE_ROW; workoutRow <= lastWorkoutRow; workoutRow++) {
    const exerciseName = workoutSheet
      .getRange(workoutRow, WORKOUT_START_COL)
      .getValue();
    if (!exerciseName) continue;

    const equipment = workoutSheet
      .getRange(workoutRow, WORKOUT_EQUIPMENT_COL)
      .getValue();
    const key = exerciseKey(exerciseName, equipment);

    // make sure the pair is in the equipment catalog
    addEquipmentToCatalog(equipmentListSheet, equipmentCatalog, exerciseName, equipment);

    // read the new data of the pair (unit, sets, rest, comments)
    const newExerciseData = workoutSheet
      .getRange(workoutRow, WORKOUT_DATA_START_COL, 1, DATA_COL_COUNT)
      .getValues()[0];

    // look for the pair in the exercise list
    const indexInList = exerciseListKeys.indexOf(key);
    let exerciseRowInList;
    if (indexInList !== -1) {
      exerciseRowInList = EXERCISE_LIST_FIRST_ROW + indexInList;
    } else {
      // append new pair at the end of the exercise list
      exerciseRowInList = exerciseListSheet.getLastRow() + 1;
      exerciseListSheet
        .getRange(exerciseRowInList, EXERCISE_LIST_START_COL)
        .setValue(exerciseName);
      exerciseListSheet
        .getRange(exerciseRowInList, EXERCISE_LIST_EQUIPMENT_COL)
        .setValue(displayEquipment(equipment));
      exerciseListKeys.push(key);
    }

    // write the pair's data in the exercise list
    exerciseListSheet
      .getRange(exerciseRowInList, EXERCISE_LIST_DATA_START_COL, 1, DATA_COL_COUNT)
      .setValues([newExerciseData]);

    // refresh the equipment dropdown of the row (the catalog may have just changed)
    const catalogEntry = equipmentCatalog.find(e => e.name === String(exerciseName).trim());
    setEquipmentDropdown(workoutSheet.getRange(workoutRow, WORKOUT_EQUIPMENT_COL), catalogEntry);
  }

  // format the rows added to the exercise list, if any
  const newLastExerciseListRow = exerciseListSheet.getLastRow();
  if (newLastExerciseListRow > lastExerciseListRow) {
    formatExerciseList(exerciseListSheet, lastExerciseListRow, newLastExerciseListRow);
  }

  // restyle the workout rows as grey/italic reminders of the values just saved
  const workoutExerciseCount = lastWorkoutRow - WORKOUT_FIRST_EXERCISE_ROW + 1;
  const repsAndWeightRange = workoutSheet
    .getRange(WORKOUT_FIRST_EXERCISE_ROW, EXERCISE_REPS_COLS[0], workoutExerciseCount, REPS_AND_WEIGHT_COL_COUNT);
  styleWorkoutReminders(repsAndWeightRange);

  // store the time of this workout in the program sheet (shown as a reminder next time)
  saveLastWorkoutTime(workoutSheet, programSheet);
  const timeCell = workoutSheet.getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL);
  if (!timeCell.isBlank()) {
    styleWorkoutReminders(timeCell);
  }

  // archive the workout table in the history
  archiveWorkoutToHistory(workoutSheet);
}