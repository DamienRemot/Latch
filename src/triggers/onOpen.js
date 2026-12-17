/**
 * Reserved Apps Script name: runs when the spreadsheet is opened.
 * Creates the custom menu and colors the program and workout sheets.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_TITLE_LABEL)
    .addItem(MENU_SAVE_WORKOUT_LABEL, 'saveWorkout')
    .addToUi();

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME);
  const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME);

  colorProgramSheet(programSheet);
  colorWorkoutSheet(workoutSheet);
}