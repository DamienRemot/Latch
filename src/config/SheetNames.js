const SHEET_WORKOUT = 'Séance';
const SHEET_PROGRAM = 'Programme';
const SHEET_EXERCISE_LIST = 'Liste Exercices';

const SHEET_WEEK_PREFIX = 'Semaine ';
const WEEK_SHEETS_START_INDEX = 3; // number of fixed sheets (workout, program, exercise list) before the week sheets

function weekSheetName(weekNumber) {
  return SHEET_WEEK_PREFIX + weekNumber;
}

// returns the week number, or null if the sheet is not a week sheet
function parseWeekNumber(sheetName) {
  const match = new RegExp('^' + SHEET_WEEK_PREFIX + '(\\d+)$').exec(sheetName);
  return match ? parseInt(match[1], 10) : null;
}