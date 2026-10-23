function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Séance')
    .addItem('Enregistrer la séance du jour', 'enregistrerSeance')
    .addToUi();

  const classeur = SpreadsheetApp.getActiveSpreadsheet();
  const feuilleSeance = classeur.getSheetByName(SHEET_WORKOUT);
  const feuilleProgramme = classeur.getSheetByName(SHEET_PROGRAM);

  colorierProgramme(feuilleProgramme);
  colorierSeance(feuilleSeance);
}

function onEdit(e) {
  const feuilleSeance = e.source.getActiveSheet();
  if (feuilleSeance.getName() !== SHEET_WORKOUT) return;

  const cellule = e.range;
  const colonne = cellule.getColumn();
  const ligne = cellule.getRow();

  // cas 1 : changement de la séance du jour
  if (ligne === LIGNE_TITRE_SEANCE && colonne === COLONNE_DEBUT_STANDARD) {
    const classeur = feuilleSeance.getParent();
    const feuilleProgramme = classeur.getSheetByName(SHEET_PROGRAM);
    const feuilleListe = classeur.getSheetByName(SHEET_EXERCISE_LIST);
    colorierSeance(feuilleSeance);
    genererTableauSeance(feuilleSeance, feuilleProgramme, feuilleListe);
    return;
  }

  // cas 2 : changement d'exercice sur une ligne individuelle
  if (ligne >= LIGNE_PREMIER_EXERCICE_SEANCE && colonne === COLONNE_DEBUT_STANDARD) {
    const nomExercice = cellule.getValue();
    if (nomExercice) {
      const classeur = feuilleSeance.getParent();
      const feuilleListe = classeur.getSheetByName(SHEET_EXERCISE_LIST);
      const exercicesListeComplete = obtenirListeExercicesComplete(feuilleListe);
      regenererLigneDepuisListe(feuilleSeance, ligne, nomExercice, feuilleListe, exercicesListeComplete);
    }
    return;
  }

  // cas 3 : édition d'une cellule de données
  if (
    ligne >= LIGNE_PREMIER_EXERCICE_SEANCE 
    && colonne >= COLONNE_DEBUT_STANDARD + 1 
    && colonne <= COLONNE_DEBUT_STANDARD + NB_COLONNES_STANDARD - 1
  ) {
    retirerStyleRappelsSeance(cellule)
  }
}