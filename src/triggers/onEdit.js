/**
 * Reserved Apps Script name: runs on every edit of the spreadsheet.
 * Only reacts to edits made on the workout sheet.
 */
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== WORKOUT_SHEET_NAME) return;

  const editedCell = e.range;
  const editedCol = editedCell.getColumn();
  const editedRow = editedCell.getRow();

  // case 1: the workout of the day changed
  if (editedRow === WORKOUT_TITLE_ROW && editedCol === WORKOUT_START_COL) {
    const spreadsheet = sheet.getParent();
    const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME);
    const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
    const equipmentListSheet = spreadsheet.getSheetByName(EQUIPMENT_LIST_SHEET_NAME);
    colorWorkoutSheet(sheet);
    generateWorkoutTable(sheet, programSheet, exerciseListSheet, equipmentListSheet);
    return;
  }

  // case 2: the exercise changed on a single row: default equipment and dropdown, then reminders
  if (editedRow >= WORKOUT_FIRST_EXERCISE_ROW && editedCol === WORKOUT_START_COL) {
    const exerciseName = editedCell.getValue();
    if (exerciseName) {
      const spreadsheet = sheet.getParent();
      const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
      const equipmentListSheet = spreadsheet.getSheetByName(EQUIPMENT_LIST_SHEET_NAME);

      const equipment = fillEquipmentCell(sheet, editedRow, getEquipmentCatalog(equipmentListSheet), exerciseName);
      regenerateRowFromExerciseList(sheet, exerciseListSheet, editedRow, exerciseName, equipment, getExerciseListKeys(exerciseListSheet));
    }
    return;
  }

  // case 3: the equipment changed on a single row
  if (editedRow >= WORKOUT_FIRST_EXERCISE_ROW && editedCol === WORKOUT_EQUIPMENT_COL) {
    const exerciseName = sheet.getRange(editedRow, WORKOUT_START_COL).getValue();
    if (exerciseName) {
      const spreadsheet = sheet.getParent();
      const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
      regenerateRowFromExerciseList(sheet, exerciseListSheet, editedRow, exerciseName, editedCell.getValue(), getExerciseListKeys(exerciseListSheet));
    }
    return;
  }

  // case 4: the time was typed: it is no longer a reminder
  if (editedRow === WORKOUT_TITLE_ROW && editedCol === WORKOUT_TIME_VALUE_COL) {
    removeWorkoutReminderStyle(editedCell);
    return;
  }

  // case 5: a reps or weight cell was edited: it is no longer a reminder
  if (
    editedRow >= WORKOUT_FIRST_EXERCISE_ROW
    && editedCol >= EXERCISE_REPS_COLS[0]
    && editedCol < EXERCISE_REPS_COLS[0] + REPS_AND_WEIGHT_COL_COUNT
  ) {
    removeWorkoutReminderStyle(editedCell);
  }
}