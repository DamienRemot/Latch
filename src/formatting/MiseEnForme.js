function mettreEnFormeUnHistorique(feuilleSemaine, ligneTitre, nbLignesTableau) {
  const celluleTitre = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL)
  const celluleTempsTexte = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 1);
  const celluleTempsValeur = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 2);
  const celluleDerniereTexte = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 3);
  const celluleDerniereValeur = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL + 4);
  const plageTitreEtStats = feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL, 1, 5)
  const plageEnTete = feuilleSemaine
    .getRange(ligneTitre + 1, STANDARD_START_COL, 1, STANDARD_COL_COUNT)
  const plageContenuTableau = feuilleSemaine
    .getRange(ligneTitre + 2, STANDARD_START_COL, nbLignesTableau - 1, STANDARD_COL_COUNT)
  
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
    .getRange(ligneTitre, STANDARD_START_COL, 1, 5)
  plage_titre
    .setBorder(true, true, false, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
  plage_titre
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  feuilleSemaine
    .getRange(ligneTitre, STANDARD_START_COL)
    .setBorder(null, null, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  
  feuilleSemaine
    .getRange(ligneTitre + nbLignesTableau, STANDARD_START_COL, 1 , STANDARD_COL_COUNT)
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
}

function mettreEnFormeNouvelleFeuilleSemaine(nouvelleFeuilleSemaine) {
    const celluleSemaineDu = nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, STANDARD_START_COL);
    celluleSemaineDu.setFontWeight('bold');
    celluleSemaineDu.setFontSize(HISTORY_TITLE_FONT_SIZE);
    celluleSemaineDu.setHorizontalAlignment('center');
    celluleSemaineDu.setVerticalAlignment('middle');

    const plageDatesEtAu = nouvelleFeuilleSemaine
      .getRange(HISTORY_TITLE_ROW, HISTORY_START_DATE_COL, 1, 3);
    plageDatesEtAu.setFontWeight('bold');
    plageDatesEtAu.setHorizontalAlignment('center');
    plageDatesEtAu.setVerticalAlignment('middle');

    WORKOUT_TABLE_COL_WIDTHS.forEach((largeur, i) => {
      nouvelleFeuilleSemaine
        .setColumnWidth(i + 1, largeur);
    });
    nouvelleFeuilleSemaine
      .setRowHeights(1, nouvelleFeuilleSemaine.getMaxRows(), 50);
}

function mettreEnFormeListeExercice(exerciseListSheet, ancienneDerniereLigneListe, nouvelleDerniereLigneListe) {
  const nbNouveauxExercicesListe = nouvelleDerniereLigneListe - ancienneDerniereLigneListe;
  
  const plageNouveauxExercicesListe = exerciseListSheet
    .getRange(ancienneDerniereLigneListe + 1, STANDARD_START_COL, nbNouveauxExercicesListe, STANDARD_COL_COUNT);
  plageNouveauxExercicesListe
    .setBorder(true, null, null, null, null, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  plageNouveauxExercicesListe
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  plageNouveauxExercicesListe
    .setBorder(null, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);

  exerciseListSheet
    .getRange(ancienneDerniereLigneListe + 1, EXERCISE_REPS_COLS[0], nbNouveauxExercicesListe, REPS_AND_WEIGHT_COL_COUNT)
    .setBorder(null, null, null, null, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  
  EXERCISE_REPS_COLS.forEach((colonneRepetitions) => {
    exerciseListSheet
      .getRange(ancienneDerniereLigneListe + 1, colonneRepetitions, nbNouveauxExercicesListe, 2)
      .setBorder(null, null, null, null, false, null);
  });
}

function styliserRappelsSeance(plageRepsEtCharges) {
  plageRepsEtCharges.setFontColor(REMINDER_FONT_COLOR);
  plageRepsEtCharges.setFontStyle('italic');
}

function retirerStyleRappelsSeance(cellule) {
    cellule.setFontColor(null);
    cellule.setFontStyle('normal');
}
