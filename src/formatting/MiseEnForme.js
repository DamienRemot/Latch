function mettreEnFormeUnHistorique(feuilleSemaine, ligneTitre, nbLignesTableau) {
  const celluleTitre = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD)
  const celluleTempsTexte = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 1);
  const celluleTempsValeur = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 2);
  const celluleDerniereTexte = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 3);
  const celluleDerniereValeur = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD + 4);
  const plageTitreEtStats = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD, 1, 5)
  const plageEnTete = feuilleSemaine
    .getRange(ligneTitre + 1, COLONNE_DEBUT_STANDARD, 1, NB_COLONNES_STANDARD)
  const plageContenuTableau = feuilleSemaine
    .getRange(ligneTitre + 2, COLONNE_DEBUT_STANDARD, nbLignesTableau - 1, NB_COLONNES_STANDARD)
  
  celluleTitre
    .setFontColor('white');
  celluleTitre
    .setFontLine('underline');
  celluleTitre
    .setFontSize(11);
  celluleTitre
    .setHorizontalAlignment('center')

  celluleTempsTexte
    .setHorizontalAlignment('right');

  celluleTempsValeur
    .setHorizontalAlignment('left');

  celluleDerniereTexte
    .setHorizontalAlignment('right');

  celluleDerniereValeur
    .setNumberFormat('dd/mm/yyyy');
  celluleDerniereValeur
    .setHorizontalAlignment('left');

  plageTitreEtStats
    .setFontWeight('bold');
  plageTitreEtStats
    .setVerticalAlignment('middle');

  plageEnTete.setFontColor('white')

  plageContenuTableau.setFontColor(null);
  plageContenuTableau.setFontStyle('normal');

  poserBorduresSurUnHistorique(feuilleSemaine, ligneTitre, nbLignesTableau);
}

function poserBorduresSurUnHistorique(feuilleSemaine, ligneTitre, nbLignesTableau) {
  const plage_titre = feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD, 1, 5)
  plage_titre
    .setBorder(true, true, false, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
  plage_titre
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  feuilleSemaine
    .getRange(ligneTitre, COLONNE_DEBUT_STANDARD)
    .setBorder(null, null, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  
  feuilleSemaine
    .getRange(ligneTitre + nbLignesTableau, COLONNE_DEBUT_STANDARD, 1 , NB_COLONNES_STANDARD)
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
}

function mettreEnFormeNouvelleFeuilleSemaine(nouvelleFeuilleSemaine) {
    const celluleSemaineDu = nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DEBUT_STANDARD);
    celluleSemaineDu.setFontWeight('bold');
    celluleSemaineDu.setFontSize(FONT_SIZE_SEMAINE_DU);
    celluleSemaineDu.setHorizontalAlignment('center');
    celluleSemaineDu.setVerticalAlignment('middle');

    const plageDatesEtAu = nouvelleFeuilleSemaine
      .getRange(LIGNE_TITRE_SEMAINE, COLONNE_DATE_DEBUT_SEMAINE, 1, 3);
    plageDatesEtAu.setFontWeight('bold');
    plageDatesEtAu.setHorizontalAlignment('center');
    plageDatesEtAu.setVerticalAlignment('middle');

    LARGEURS_COLONNES_TABLEAU_SEANCE.forEach((largeur, i) => {
      nouvelleFeuilleSemaine
        .setColumnWidth(i + 1, largeur);
    });
    nouvelleFeuilleSemaine
      .setRowHeights(1, nouvelleFeuilleSemaine.getMaxRows(), 50);
}

function mettreEnFormeListeExercice(feuilleListe, ancienneDerniereLigneListe, nouvelleDerniereLigneListe) {
  const nbNouveauxExercicesListe = nouvelleDerniereLigneListe - ancienneDerniereLigneListe;
  
  const plageNouveauxExercicesListe = feuilleListe
    .getRange(ancienneDerniereLigneListe + 1, COLONNE_DEBUT_STANDARD, nbNouveauxExercicesListe, NB_COLONNES_STANDARD);
  plageNouveauxExercicesListe
    .setBorder(true, null, null, null, null, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  plageNouveauxExercicesListe
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  plageNouveauxExercicesListe
    .setBorder(null, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);

  feuilleListe
    .getRange(ancienneDerniereLigneListe + 1, COLONNES_REPETITIONS_EXERCICES[0], nbNouveauxExercicesListe, NB_COLONNES_REPS_ET_CHARGES)
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  
  COLONNES_REPETITIONS_EXERCICES.forEach((colonneRepetitions) => {
    feuilleListe
      .getRange(ancienneDerniereLigneListe + 1, colonneRepetitions, nbNouveauxExercicesListe, 2)
      .setBorder(null, null, null, null, false, null);
  });
}

function styliserRappelsSeance(plageRepsEtCharges) {
  plageRepsEtCharges.setFontColor(COULEUR_HISTORIQUE);
  plageRepsEtCharges.setFontStyle('italic');
}

function retirerStyleRappelsSeance(cellule) {
    cellule.setFontColor(null);
    cellule.setFontStyle('normal');
}
