/**
 * Génère le tableau de la feuille "Séance" pour le jour donné et efface l'ancien tableau (lignes 4+)
 * pour le remplacer par une ligne par exercice du Programme, pré-remplie depuis "Liste Exercices"
 */
function genererTableauSeance(workoutSheet, feuilleProgramme, exerciseListSheet) {
  // recherche de la ligne du jour dans "Programme"
  const nomSeance = workoutSheet
    .getRange(WORKOUT_TITLE_ROW, STANDARD_START_COL)
    .getValue()
  const derniereLigneProgramme = feuilleProgramme.getLastRow();
  const nomsSeance = feuilleProgramme
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, STANDARD_START_COL, derniereLigneProgramme - 1, 1)
    .getValues()
    .map(r => r[0]);
  const indexSeance = nomsSeance.indexOf(nomSeance);
  const ligneSeanceDansProgramme = PROGRAM_FIRST_WORKOUT_ROW + indexSeance;

  // récupération des exercices correspondants
  const exercicesTexte = feuilleProgramme
    .getRange(ligneSeanceDansProgramme, STANDARD_START_COL + 1)
    .getValue();
  const listeExercicesSeance = exercicesTexte
    .split(', ')
    .filter(e => e !== '');

  // efface l'ancien tableau (lignes 4 à la dernière ligne utilisée, colonnes A à N)
  const derniereLigneSeance = workoutSheet.getLastRow();
  const nbExercicesSeance = derniereLigneSeance - WORKOUT_FIRST_EXERCISE_ROW + 1
  if (derniereLigneSeance >= WORKOUT_FIRST_EXERCISE_ROW) {
    workoutSheet
      .getRange(WORKOUT_FIRST_EXERCISE_ROW, STANDARD_START_COL, nbExercicesSeance, STANDARD_COL_COUNT)
      .clearContent();
  }
  
  // charge la liste des exercices connus dans "Liste Exercices" (pour la recherche)
  const listeExercicesComplete = obtenirListeExercicesComplete(exerciseListSheet)

  colorierSeance(workoutSheet);

  // écrit une ligne par exercice
  listeExercicesSeance.forEach((nomExercice, i) => {
    const ligneExerciceSeance = WORKOUT_FIRST_EXERCISE_ROW + i;

    workoutSheet.getRange(ligneExerciceSeance, 1).setValue(nomExercice);    
    regenererLigneDepuisListe(workoutSheet, ligneExerciceSeance, nomExercice, exerciseListSheet, listeExercicesComplete);
  });
}

function obtenirListeExercicesComplete(exerciseListSheet) {
  const derniereLigneListe = exerciseListSheet.getLastRow();
  const exercicesListeComplete = exerciseListSheet
    .getRange(EXERCISE_LIST_FIRST_ROW, 1, Math.max(derniereLigneListe - EXERCISE_LIST_FIRST_ROW + 1, 1), 1)
    .getValues()
    .map(r => r[0]);
  return exercicesListeComplete
}

/**
 * Régénère toute une ligne (Unité, Reps/Charge, Repos, Commentaires) d'un exercice
 * donné depuis "Liste Exercices", et la remet en gris/italique.
 * Appelée par onEdit quand l'exercice (colonne A) change sur une ligne individuelle.
 */
function regenererLigneDepuisListe(workoutSheet, ligneExerciceSeance, nomExercice, exerciseListSheet, exercicesListe) {

  const indexExistant = exercicesListe.indexOf(nomExercice);
  if (indexExistant === -1) {
    return;
  }

  const ligneExerciceListe = EXERCISE_LIST_FIRST_ROW + indexExistant;

  const donneesHistorique = exerciseListSheet
    .getRange(ligneExerciceListe, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1)
    .getValues();

  const plageExerciceDonnees = workoutSheet
    .getRange(ligneExerciceSeance, STANDARD_START_COL + 1, 1, STANDARD_COL_COUNT - 1);
  plageExerciceDonnees.setValues(donneesHistorique);

  const plageExerciceRepsEtCharges = workoutSheet
    .getRange(ligneExerciceSeance, EXERCISE_REPS_COLS[0], 1, REPS_AND_WEIGHT_COL_COUNT);

  styliserRappelsSeance(plageExerciceRepsEtCharges);
}