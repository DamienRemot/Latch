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
    .getRange(LIGNE_PREMIERE_SEANCE_PROGRAMME, COLONNE_DEBUT_STANDARD, nbSeances, 1)
    .getValues();

  // colorie le tableau selon PALETTE_COULEURS_JOURS
  joursListe.forEach((ligneJour, i) => {
    const couleurs = PALETTE_COULEURS_JOURS[ligneJour[0]];
    if (!couleurs) return; 

    const numeroLigne = LIGNE_PREMIERE_SEANCE_PROGRAMME + i;
    feuilleProgramme
      .getRange(numeroLigne, COLONNE_DEBUT_STANDARD, 1, NB_COLONNES_PROGRAMME)
      .setBackground(couleurs.clair);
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
    .getRange(LIGNE_TITRE_SEANCE, COLONNE_DEBUT_STANDARD);
  const nomSeance = celluleNomSeance.getValue();
  const couleurs = PALETTE_COULEURS_JOURS[nomSeance];
  if (!couleurs) return;

  // colorie le tableau
  celluleNomSeance
    .setBackground(couleurs.clair);
  feuilleSeance
    .getRange(LIGNE_EN_TETE_SEANCE, COLONNE_DEBUT_STANDARD, 1, NB_COLONNES_STANDARD)
    .setBackground(couleurs.fond);
}

  
/**
 * Colorie la ligne de titre sur "Semaine n" : la cellule de titre en couleur
 * vive du jour, et les 4 cellules de stats en couleur claire du jour.
 */
function colorierUnHistorique(feuilleSemaine, ligneTitre, nomSeance) {
  const couleurs = PALETTE_COULEURS_JOURS[nomSeance];
  if (!couleurs) return;
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD)
    .setBackground(couleurs.fond);
  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 1, 1, 4)
    .setBackground(couleurs.clair);
}