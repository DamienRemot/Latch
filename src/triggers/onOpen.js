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