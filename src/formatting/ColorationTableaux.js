/**
 * Colorie chaque ligne de la feuille "Programme" avec la couleur claire
 * du jour correspondant, définie dans PALETTE_COULEURS_JOURS (fichier Couleurs).
 */
function colorierProgramme(feuilleProgramme) {
  // récupère le nombre de séances et arrète la fonction si ce nombre est nul
  const nbSeances = feuilleProgramme.getLastRow() - 1
  if (nbSeances < 1) return;

  // récupère la liste des jours/séances
  const joursListe = feuilleProgramme
    .getRange(PROGRAM_FIRST_WORKOUT_ROW, STANDARD_START_COL, nbSeances, 1)
    .getValues();

  // colorie le tableau selon PALETTE_COULEURS_JOURS
  joursListe.forEach((ligneJour, i) => {
    const couleurs = DAY_COLOR_PALETTE[ligneJour[0]];
    if (!couleurs) return; 

    const numeroLigne = PROGRAM_FIRST_WORKOUT_ROW + i;
    feuilleProgramme
      .getRange(numeroLigne, STANDARD_START_COL, 1, PROGRAM_COL_COUNT)
      .setBackground(couleurs.light);
  });
}

/**
 * Colorie le fond du sélecteur de jour sur la feuille "Séance"
 * avec la couleur claire du jour actuellement sélectionné ainsi que 
 * l'en-tête du tableau sur la feuille "Séance" avec la couleur vive 
 * de ce même jour
 */
function colorierSeance(feuilleSeance) {
  // récupère le jour affiché sur le sélecteur et la couleur correspondante
  const celluleNomSeance = feuilleSeance
    .getRange(WORKOUT_TITLE_ROW, STANDARD_START_COL);
  const nomSeance = celluleNomSeance.getValue();
  const couleurs = DAY_COLOR_PALETTE[nomSeance];
  if (!couleurs) return;

  // colorie le tableau
  celluleNomSeance
    .setBackground(couleurs.light);
  feuilleSeance
    .getRange(WORKOUT_HEADER_ROW, STANDARD_START_COL, 1, STANDARD_COL_COUNT)
    .setBackground(couleurs.background);
}

  
/**
 * Colorie la ligne de titre sur "Semaine n" : la cellule de titre en couleur
 * vive du jour, et les 4 cellules de stats en couleur claire du jour.
 */
function colorierUnHistorique(feuilleSemaine, ligneTitre, nomSeance) {
  const couleurs = DAY_COLOR_PALETTE[nomSeance];
  if (!couleurs) return;
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL)
    .setBackground(couleurs.background);
  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 1, 1, 4)
    .setBackground(couleurs.light);
}