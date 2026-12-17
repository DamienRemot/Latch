const STANDARD_TABLE_COL_WIDTHS 	= [300, 80, 70, 70, 70, 70, 70, 70, 70, 70, 85, 700];

const EXERCISE_REPS_COLS 		= [3, 5, 7, 9];
const EXERCISE_WEIGHT_COLS 		= EXERCISE_REPS_COLS.map(col => col + 1);
const SETS_PER_WORKOUT 			= EXERCISE_REPS_COLS.length;
const SET_COL_COUNT             = 2; // one reps column + one weight column
const REPS_AND_WEIGHT_COL_COUNT = SETS_PER_WORKOUT * SET_COL_COUNT;
const FIXED_COL_COUNT 			= 4; // columns other than the reps/weight pairs

const STANDARD_COL_COUNT 		= FIXED_COL_COUNT + REPS_AND_WEIGHT_COL_COUNT;
const STANDARD_START_COL 		= 1;