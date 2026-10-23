/**
 * Reserved Apps Script name: runs when the spreadsheet is opened.
 * Creates the custom menu and colors the program and workout sheets.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Séance')
    .addItem('Enregistrer la séance du jour', 'saveWorkout')
    .addToUi();

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME);
  const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME);

  colorProgramSheet(programSheet);
  colorWorkoutSheet(workoutSheet);
}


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
  if (editedRow === WORKOUT_TITLE_ROW && editedCol === STANDARD_START_COL) {
    const spreadsheet = sheet.getParent();
    const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME);
    const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
    colorWorkoutSheet(sheet);
    generateWorkoutTable(sheet, programSheet, exerciseListSheet);
    return;
  }

  // case 2: the exercise changed on a single row
  if (editedRow >= WORKOUT_FIRST_EXERCISE_ROW && editedCol === STANDARD_START_COL) {
    const exerciseName = editedCell.getValue();
    if (exerciseName) {
      const spreadsheet = sheet.getParent();
      const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME);
      const exerciseListNames = getExerciseListNames(exerciseListSheet);
      regenerateRowFromExerciseList(sheet, exerciseListSheet, editedRow, exerciseName, exerciseListNames);
    }
    return;
  }

  // case 3: a data cell was edited
  if (
    editedRow >= WORKOUT_FIRST_EXERCISE_ROW
    && editedCol >= STANDARD_START_COL + 1
    && editedCol <= STANDARD_START_COL + STANDARD_COL_COUNT - 1
  ) {
    removeWorkoutReminderStyle(editedCell);
  }
}