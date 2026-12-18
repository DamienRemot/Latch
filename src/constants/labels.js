const MENU_TITLE_LABEL        = 'Séance';
const MENU_SAVE_WORKOUT_LABEL = 'Enregistrer la séance du jour';

const EQUIPMENT_LIST_HEADER_LABEL = 'Matériel ';

const HISTORY_TABLE_TIME_LABEL 		= 'Temps total';
const HISTORY_TABLE_DONE_ON_LABEL 	= 'Faite le';
const HISTORY_WEEK_OF_LABEL 		= 'Semaine du';
const HISTORY_DATES_SEPARATOR_LABEL = 'au';
const HISTORY_EQUIPMENT_PREFIX      = ' (';
const HISTORY_EQUIPMENT_SUFFIX      = ')';
const HISTORY_EXERCISE_HEADER_LABEL = 'Exercice';
const HISTORY_DATE_FORMAT = 'dd/mm/yyyy';

function workoutNotInProgramMessage(workoutName) {
  return 'Workout "' + workoutName + '" not found in the program sheet.';
}
const NO_HISTORY_SHEET_MESSAGE = 'No history sheet has been found. Create at least a first history sheet, providing a date range.';
const TODAY_BEFORE_HISTORY_MESSAGE = 'Today is before the start of the latest history sheet.';