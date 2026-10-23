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
  const ligneTitre = feuilleSemaine.getLastRow() + NB_LIGNES_ENTRE_TABLEAUX_SEMAINE + 1;

  // recherche du nombre d'exercice dans la séance
  const nbLignesExercices = feuilleSeance.getLastRow() - LIGNE_PREMIER_EXERCICE_SEANCE + 1;
  if (nbLignesExercices <= 0) return;
  const nbLignesTableau = 1 + nbLignesExercices;

  // recherche du jour et de la séance associée
  const nomSeance = feuilleSeance
    .getRange(LIGNE_TITRE_SEANCE, COLONNE_DEBUT_STANDARD)
    .getValue()

  // recherche du temps total de la séance
  const tempsTotalValeur = feuilleSeance
    .getRange(LIGNE_TITRE_SEANCE, COLONNE_TEMPS_VALEUR_SEANCE)
    .getDisplayValue();

  // écriture du titre et des stats du nouvel historique 
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD)
    .setValue(nomSeance);
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 1)
    .setValue('Temps total');
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 2)
    .setValue(tempsTotalValeur);
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 3)
    .setValue('Faite le');
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 4)
    .setValue(aujourdhui);
  
  // écriture du ontenu du nouvel historique
  const plageSourceFormat = feuilleSeance
    .getRange(LIGNE_EN_TETE_SEANCE, 1, nbLignesTableau, NB_COLONNES_STANDARD);
  const plageDestinationFormat = feuilleSemaine
    .getRange(ligneTitre + 1, COLONNE_DEBUT_STANDARD, nbLignesTableau, NB_COLONNES_STANDARD);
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
    .map(f => ({ feuille: f, numero: parseWeekNumber(f.getName()) }))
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
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_DEBUT_SEMAINE)
      .getValue()
  );
  dateDebut.setHours(0, 0, 0, 0);

  // defini la date de fin de semaine
  const dateFin = new Date(
    derniereFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_FIN_SEMAINE)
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
    throw new Error('Today is before the start of the latest week sheet.');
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
      .insertSheet(weekSheetName(numeroCourant), WEEK_SHEETS_START_INDEX);

    nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DEBUT_STANDARD)
      .setValue('Semaine du');
    nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_DEBUT_SEMAINE)
      .setValue(nouveauDebut);
    nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_DEBUT_SEMAINE + 1)
      .setValue('au');
    nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_FIN_SEMAINE)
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