const WORKOUT_SHEET_NAME  = 'Séance';
const PROGRAM_SHEET_NAME  = 'Programme';
const EXERCISE_LIST_SHEET_NAME  = 'Liste Exercices';

const HISTORY_SHEET_PREFIX = 'Semaine ';
const FIXED_SHEET_COUNT = 3; // workout, program, exercise list
const HISTORY_SHEET_START_INDEX = FIXED_SHEET_COUNT;

function historySheetName(historyNumber) {
  return HISTORY_SHEET_PREFIX + historyNumber;
}

// returns the history number, or null if the sheet is not a history sheet
function parseHistoryNumber(sheetName) {
  const match = new RegExp('^' + HISTORY_SHEET_PREFIX + '(\\d+)$').exec(sheetName);
  return match ? parseInt(match[1], 10) : null;
}