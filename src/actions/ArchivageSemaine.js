/**
 * Archive le tableau de la feuille "Séance" vers la bonne feuille "Semaine n",
 * en l'empilant à la suite des tableaux déjà présents.
 */
function archiverSeanceDansSemaine(feuilleSeance) {
  const classeur = feuilleSeance.getParent();
  const aujourdhui = new Date();
  aujourdhui.setHours(0, 0, 0, 0);

  // recherche de la feuille de sauvegarde des historiques de séances
  const resultatSemaine = obtenirOuCreerFeuilleSemaine(classeur, aujourdhui);
  const feuilleSemaine = resultatSemaine.feuille;

  // recherche de la prochaine ligne sur laquelle coller le nouvel historique
  const ligneTitre = feuilleSemaine.getLastRow() + HISTORY_TABLE_GAP_ROW_COUNT + 1;

  // recherche du nombre d'exercice dans la séance
  const nbLignesExercices = feuilleSeance.getLastRow() - WORKOUT_FIRST_EXERCISE_ROW + 1;
  if (nbLignesExercices <= 0) return;
  const nbLignesTableau = 1 + nbLignesExercices;

  // recherche du jour et de la séance associée
  const nomSeance = feuilleSeance
    .getRange(WORKOUT_TITLE_ROW, STANDARD_START_COL)
    .getValue()

  // recherche du temps total de la séance
  const tempsTotalValeur = feuilleSeance
    .getRange(WORKOUT_TITLE_ROW, WORKOUT_TIME_VALUE_COL)
    .getDisplayValue();

  // écriture du titre et des stats du nouvel historique 
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL)
    .setValue(nomSeance);
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 1)
    .setValue('Temps total');
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 2)
    .setValue(tempsTotalValeur);
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 3)
    .setValue('Faite le');
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 4)
    .setValue(aujourdhui);
  
  // écriture du ontenu du nouvel historique
  const plageSourceFormat = feuilleSeance
    .getRange(WORKOUT_HEADER_ROW, 1, nbLignesTableau, STANDARD_COL_COUNT);
  const plageDestinationFormat = feuilleSemaine
    .getRange(ligneTitre + 1, STANDARD_START_COL, nbLignesTableau, STANDARD_COL_COUNT);
  plageSourceFormat.copyTo(plageDestinationFormat, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);
  plageSourceFormat.copyTo(plageDestinationFormat, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

  // coloration du tableau selon le jour et mise en forme de son contenu
  colorierUnHistorique(feuilleSemaine, ligneTitre, nomSeance);
  mettreEnFormeUnHistorique(feuilleSemaine, ligneTitre, nbLignesTableau);
}


/**
 * Trouve la dernière feuille "Semaine n" existante et vérifie si la date du jour
 * tombe dedans. Si non, crée les feuilles "Semaine n+1", "Semaine n+2", ... jusqu'à couvrir la date du jour. 
 * Renvoie { feuille, numero }.
 */
function obtenirOuCreerFeuilleSemaine(classeur, dateJour) {
  // recherche les feuilles qui matchent le pattern "Semaine n", et les tri avec leur numéro
  const feuillesSemaineAvecNumero = classeur
    .getSheets()
    .map(f => ({ feuille: f, numero: parseHistoryNumber(f.getName()) }))
    .filter(w => w.numero !== null)
    .sort((a, b) => b.numero - a.numero);

  // lève une erreur s'il n'y a pas de feuille "Semaine n"
  if (feuillesSemaineAvecNumero.length === 0) {
    throw new Error('Aucune feuille "Semaine n" trouvée. Crée au moins "Semaine 1" avec son intervalle de dates.');
  }

  // récupère la semaine la plus récente dans l'historique
  const derniereFeuilleSemaine = feuillesSemaineAvecNumero[0].feuille;
  const dernierNumero = feuillesSemaineAvecNumero[0].numero;

  // defini la date de début de semaine
  const dateDebut = new Date(
    derniereFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL)
      .getValue()
  );
  dateDebut.setHours(0, 0, 0, 0);

  // defini la date de fin de semaine
  const dateFin = new Date(
    derniereFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_END_DATE_COL)
      .getValue()
  );
  dateFin.setHours(0, 0, 0, 0);

  // vérification si la date du jour est comprise dans la semaine considérée
  if (dateJour.getTime() >= dateDebut.getTime() && dateJour.getTime() <= dateFin.getTime()) {
    return feuillesSemaineAvecNumero[0];
  }

  let numeroCourant = dernierNumero;
  let debutCourant = new Date(dateDebut);

  // garde-fou si la date du jour précède la dernière semaine existante
  if (dateJour.getTime() < dateDebut.getTime()) {
    throw new Error('Today is before the start of the latest history sheet.');
  }

  while (true) {
    // incrémente les numéros et les dates
    numeroCourant++;
    const nouveauDebut = new Date(debutCourant);
    nouveauDebut.setDate(nouveauDebut.getDate() + 7);
    const nouveauFin = new Date(nouveauDebut);
    nouveauFin.setDate(nouveauFin.getDate() + 6);

    // génère la nouvelle feuille "Semaine n"
    const nouvelleFeuilleSemaine = classeur
      .insertSheet(historySheetName(numeroCourant), HISTORY_SHEETS_START_INDEX);

    nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, STANDARD_START_COL)
      .setValue('Semaine du');
    nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL)
      .setValue(nouveauDebut);
    nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL + 1)
      .setValue('au');
    nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_END_DATE_COL)
      .setValue(nouveauFin);

    // mise en forme de la nouvelle feuille
    mettreEnFormeNouvelleFeuilleSemaine(nouvelleFeuilleSemaine);

    // vérification si la date du jour est comprise dans la semaine considérée
    if (dateJour.getTime() >= nouveauDebut.getTime() && dateJour.getTime() <= nouveauFin.getTime()) {
      return { feuille: nouvelleFeuilleSemaine, numero: numeroCourant };
    }

    debutCourant = nouveauDebut;
  }
}