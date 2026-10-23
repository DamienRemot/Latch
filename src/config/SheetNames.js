const SHEET_WORKOUT = 'Séance';
const SHEET_PROGRAM = 'Programme';
const SHEET_EXERCISE_LIST = 'Liste Exercices';

const SHEET_HISTORY_PREFIX = 'Semaine ';
const HISTORY_SHEETS_START_INDEX = 3; // number of fixed sheets (workout, program, exercise list) before the history sheets

function historySheetName(historyNumber) {
  return SHEET_HISTORY_PREFIX + historyNumber;
}

// returns the history number, or null if the sheet is not a history sheet
function parseHistoryNumber(sheetName) {
  const match = new RegExp('^' + SHEET_HISTORY_PREFIX + '(\\d+)$').exec(sheetName);
  return match ? parseInt(match[1], 10) : null;
}