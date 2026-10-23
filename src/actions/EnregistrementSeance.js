function enregistrerSeance() {
  const classeur = SpreadsheetApp.getActiveSpreadsheet();
  const feuilleSeance = classeur.getSheetByName(SHEET_WORKOUT);
  const feuilleListe = classeur.getSheetByName(SHEET_EXERCISE_LIST);

  const derniereLigneSeance = feuilleSeance.getLastRow();
  const derniereLigneListe = feuilleListe.getLastRow();

  // liste des exercices déjà enregistrés dans "Liste Exercices"
  const exercicesListeComplete = feuilleListe
    .getRange(LIGNE_PREMIER_EXERCICE_LISTE, COLONNE_DEBUT_STANDARD, Math.max(derniereLigneListe - LIGNE_PREMIER_EXERCICE_LISTE + 1, 1), 1)
    .getValues()
    .map(r => r[0]);

  // parcourt chaque ligne d'exercice de la séance du jour
  for (let ligneExerciceSeance = LIGNE_PREMIER_EXERCICE_SEANCE; ligneExerciceSeance <= derniereLigneSeance; ligneExerciceSeance++) {
    const nomExercice = feuilleSeance
      .getRange(ligneExerciceSeance, COLONNE_DEBUT_STANDARD)
      .getValue(); 
    if (!nomExercice) continue;

    // récupère les nouvelles données de l'exercice (unité, séries, repos, commentaires)
    const nouvelleDonneesExercice = feuilleSeance
      .getRange(ligneExerciceSeance, COLONNE_DEBUT_STANDARD + 1, 1, NB_COLONNES_STANDARD - 1)
      .getValues()[0];

    // recherche si l'exercice existe déjà dans "Liste Exercices"
    const indexExerciceDansListe = exercicesListeComplete.indexOf(nomExercice);
    let ligneExerciceDansListe;
    if (indexExerciceDansListe !== -1) {
      ligneExerciceDansListe = LIGNE_PREMIER_EXERCICE_LISTE + indexExerciceDansListe;
    } else {
      // ajoute l'exercice en fin de "Liste Exercices" s'il est nouveau
      ligneExerciceDansListe = feuilleListe.getLastRow() + 1;
      feuilleListe
        .getRange(ligneExerciceDansListe, COLONNE_DEBUT_STANDARD)
        .setValue(nomExercice); 
      exercicesListeComplete.push(nomExercice);
    }

    // écrit les données de l'exercice dans "Liste Exercices"
    feuilleListe
      .getRange(ligneExerciceDansListe, COLONNE_DEBUT_STANDARD + 1, 1, NB_COLONNES_STANDARD - 1)
      .setValues([nouvelleDonneesExercice]);

  }

  const nouvelleDerniereLigneListe = feuilleListe.getLastRow();
  if (nouvelleDerniereLigneListe > derniereLigneListe) {
    mettreEnFormeListeExercice(feuilleListe, derniereLigneListe, nouvelleDerniereLigneListe);
  }

  // remet la ligne de séance en gris/italique avec les valeurs fraîchement enregistrées
  const nbExercicesSeance = derniereLigneSeance - LIGNE_PREMIER_EXERCICE_SEANCE + 1
  const plageRepsEtCharges = feuilleSeance
    .getRange(LIGNE_PREMIER_EXERCICE_SEANCE, COLONNES_REPETITIONS_EXERCICES[0], nbExercicesSeance, NB_COLONNES_REPS_ET_CHARGES)
  styliserRappelsSeance(plageRepsEtCharges)

  // archive le tableau de la séance dans l'historique hebdomadaire
  archiverSeanceDansSemaine(feuilleSeance);

  // efface le temps précédement renseigné
  feuilleSeance
    .getRange(LIGNE_TITRE_SEANCE, COLONNE_TEMPS_VALEUR_SEANCE)
    .clearContent();
}