function enregistrerSeance() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const workoutSheet = spreadsheet.getSheetByName(WORKOUT_SHEET_NAME );
  const feuilleListe = spreadsheet.getSheetByName(EXERCISE_LIST_SHEET_NAME );

  const derniereLigneSeance = workoutSheet.getLastRow();
  const derniereLigneListe = feuilleListe.getLastRow();

  // liste des exercices déjà enregistrés dans "Liste Exercices"
  const exercicesListeComplete = feuilleListe
    .getRange(EXERCISE_LIST_FIRST_ROW, STANDARD_START_COL, Math.max(derniereLigneListe - EXERCISE_LIST_FIRST_ROW + 1, 1), 1)
    .getValues()
    .map(r => r[0]);

  // parcourt chaque ligne d'exercice de la séance du jour
  for (let ligneExerciceSeance = WORKOUT_FIRST_EXERCISE_ROW; ligneExerciceSeance <= derniereLigneSeance; ligneExerciceSeance++) {
    const nomExercice = workoutSheet
      .getRange(ligneExerciceSeance, STANDARD_START_COL)
      .getValue(); 
    if (!nomExercice) continue;

    // récupère les nouvelles données de l'exercice (unité, séries, repos, commentaires)
    const nouvelleDonneesExercice = workoutSheet
      .getRange(ligneExerciceSeance, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
      .getValues()[0];

    // recherche si l'exercice existe déjà dans "Liste Exercices"
    const indexExerciceDansListe = exercicesListeComplete.indexOf(nomExercice);
    let ligneExerciceDansListe;
    if (indexExerciceDansListe !== -1) {
      ligneExerciceDansListe = EXERCISE_LIST_FIRST_ROW + indexExerciceDansListe;
    } else {
      // ajoute l'exercice en fin de "Liste Exercices" s'il est nouveau
      ligneExerciceDansListe = feuilleListe.getLastRow() + 1;
      feuilleListe
        .getRange(ligneExerciceDansListe, STANDARD_START_COL)
        .setValue(nomExercice); 
      exercicesListeComplete.push(nomExercice);
    }

    // écrit les données de l'exercice dans "Liste Exercices"
    feuilleListe
      .getRange(ligneExerciceDansListe, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
      .setValues([nouvelleDonneesExercice]);

  }

  const nouvelleDerniereLigneListe = feuilleListe.getLastRow();
  if (nouvelleDerniereLigneListe > derniereLigneListe) {
    mettreEnFormeListeExercice(feuilleListe, derniereLigneListe, nouvelleDerniereLigneListe);
  }

  // remet la ligne de séance en gris/italique avec les valeurs fraîchement enregistrées
  const nbExercicesSeance = derniereLigneSeance - WORKOUT_FIRST_EXERCISE_ROW + 1
  const plageRepsEtCharges = workoutSheet
    .getRange(WORKOUT_FIRST_EXERCISE_ROW, EXERCISE_REPS_COLS[0], nbExercicesSeance, REPS_AND_WEIGHT_COL_COUNT)
  styliserRappelsSeance(plageRepsEtCharges)

  // archive le tableau de la séance dans l'historique hebdomadaire
  archiveWorkoutToHistory(workoutSheet);

  // efface le temps précédement renseigné
  workoutSheet
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL)
    .clearContent();
}