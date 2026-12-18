const STANDARD_TABLE_COL_WIDTHS = [250, 150, 80, 70, 70, 70, 70, 70, 70, 70, 70, 85, 600];

const EXERCISE_REPS_COLS        = [4, 6, 8, 10];
const EXERCISE_WEIGHT_COLS      = EXERCISE_REPS_COLS.map(col => col + 1);
const SETS_PER_WORKOUT          = EXERCISE_REPS_COLS.length;
const SET_COL_COUNT             = 2; // one reps column + one weight column
const REPS_AND_WEIGHT_COL_COUNT = SETS_PER_WORKOUT * SET_COL_COUNT;
const FIXED_COL_COUNT           = 5; // columns other than the reps/weight pairs
const STANDARD_COL_COUNT        = FIXED_COL_COUNT + REPS_AND_WEIGHT_COL_COUNT;

const IDENTITY_COL_COUNT        = 2; // exercise name + equipment
const DATA_COL_COUNT            = STANDARD_COL_COUNT - IDENTITY_COL_COUNT; // unit, reps/weight, rest, comments

// exercise and equipment share one column
const HISTORY_TABLE_COL_COUNT  = STANDARD_COL_COUNT - IDENTITY_COL_COUNT + 1; 
// STANDARD_TABLE_COL_WIDTHS without the equipment column
const HISTORY_TABLE_COL_WIDTHS = [350, 80, 70, 70, 70, 70, 70, 70, 70, 70, 85, 650]; 