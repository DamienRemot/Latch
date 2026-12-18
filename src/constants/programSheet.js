const PROGRAM_HEADER_ROW          = 1;
const PROGRAM_FIRST_WORKOUT_ROW   = PROGRAM_HEADER_ROW + 1;

const PROGRAM_START_COL           = 1;                          // workout names
const PROGRAM_EXERCISES_COL       = PROGRAM_START_COL + 1;      // exercise names, in one cell
const PROGRAM_DAY_COL             = PROGRAM_EXERCISES_COL + 1;  // day of the week
const PROGRAM_LAST_TIME_COL       = PROGRAM_DAY_COL + 1;        // time of the last workout done
const PROGRAM_COL_COUNT           = PROGRAM_LAST_TIME_COL - PROGRAM_START_COL + 1;

const PROGRAM_EXERCISES_SEPARATOR = ', ';