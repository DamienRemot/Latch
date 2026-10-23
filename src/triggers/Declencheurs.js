function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Séance')
    .addItem('Enregistrer la séance du jour', 'saveWorkout')
    .addToUi();

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME );
  const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME );

  colorProgramSheet(programSheet);
  colorWorkoutSheet(workoutSheet);
}

function onEdit(e) {
  const workoutSheet = e.source.getActiveSheet();
  if (workoutSheet.getName() !== WORKOUT_SHEET_NAME ) return;

  const cellule = e.range;
  const colonne = cellule.getColumn();
  const ligne = cellule.getRow();

  // cas 1 : changement de la séance du jour
  if (ligne === WORKOUT_TITLE_ROW && colonne === STANDARD_START_COL) {
    const spreadsheet = workoutSheet.getParent();
    const programSheet = spreadsheet.getSheetByName(PROGRAM_SHEET_NAME );
    const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME );
    colorWorkoutSheet(workoutSheet);
    generateWorkoutTable(workoutSheet, programSheet, exerciseListSheet);
    return;
  }

  // cas 2 : changement d'exercice sur une ligne individuelle
  if (ligne >= WORKOUT_FIRST_EXERCISE_ROW && colonne === STANDARD_START_COL) {
    const nomExercice = cellule.getValue();
    if (nomExercice) {
      const spreadsheet = workoutSheet.getParent();
      const exerciseListSheet = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME );
      const exercicesListeComplete = getExerciseListNames(exerciseListSheet);
      regenerateRowFromExerciseList(workoutSheet,  exerciseListSheet, ligne, nomExercice, exercicesListeComplete);
    }
    return;
  }

  // cas 3 : édition d'une cellule de données
  if (
    ligne >= WORKOUT_FIRST_EXERCISE_ROW 
    && colonne >= STANDARD_START_COL + 1 
    && colonne <= STANDARD_START_COL + STANDARD_COL_COUNT - 1
  ) {
    removeWorkoutReminderStyle(cellule)
  }
}