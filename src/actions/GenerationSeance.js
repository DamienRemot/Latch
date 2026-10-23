/**
 * Génère le tableau de la feuille "Séance" pour le jour donné et efface l'ancien tableau (lignes 4+)
 * pour le remplacer par une ligne par exercice du Programme, pré-remplie depuis "Liste Exercices"
 */
function genererTableauSeance(feuilleSeance, feuilleProgramme, feuilleListe) {
  // recherche de la ligne du jour dans "Programme"
  const nomSeance = feuilleSeance
    .getRange(LIGNE_TITRE_SEANCE, COLONNE_DEBUT_STANDARD)
    .getValue()
  const derniereLigneProgramme = feuilleProgramme.getLastRow();
  const nomsSeance = feuilleProgramme
    .getRange(LIGNE_PREMIERE_SEANCE_PROGRAMME, COLONNE_DEBUT_STANDARD, derniereLigneProgramme - 1, 1)
    .getValues()
    .map(r => r[0]);
  const indexSeance = nomsSeance.indexOf(nomSeance);
  const ligneSeanceDansProgramme = LIGNE_PREMIERE_SEANCE_PROGRAMME + indexSeance;

  // récupération des exercices correspondants
  const exercicesTexte = feuilleProgramme
    .getRange(ligneSeanceDansProgramme, COLONNE_DEBUT_STANDARD + 1)
    .getValue();
  const listeExercicesSeance = exercicesTexte
    .split(', ')
    .filter(e => e !== '');

  // efface l'ancien tableau (lignes 4 à la dernière ligne utilisée, colonnes A à N)
  const derniereLigneSeance = feuilleSeance.getLastRow();
  const nbExercicesSeance = derniereLigneSeance - LIGNE_PREMIER_EXERCICE_SEANCE + 1
  if (derniereLigneSeance >= LIGNE_PREMIER_EXERCICE_SEANCE) {
    feuilleSeance
      .getRange(LIGNE_PREMIER_EXERCICE_SEANCE, COLONNE_DEBUT_STANDARD, nbExercicesSeance, NB_COLONNES_STANDARD)
      .clearContent();
  }
  
  // charge la liste des exercices connus dans "Liste Exercices" (pour la recherche)
  const listeExercicesComplete = obtenirListeExercicesComplete(feuilleListe)

  colorierSeance(feuilleSeance);

  // écrit une ligne par exercice
  listeExercicesSeance.forEach((nomExercice, i) => {
    const ligneExerciceSeance = LIGNE_PREMIER_EXERCICE_SEANCE + i;

    feuilleSeance.getRange(ligneExerciceSeance, 1).setValue(nomExercice);    
    regenererLigneDepuisListe(feuilleSeance, ligneExerciceSeance, nomExercice, feuilleListe, listeExercicesComplete);
  });
}

function obtenirListeExercicesComplete(feuilleListe) {
  const derniereLigneListe = feuilleListe.getLastRow();
  const exercicesListeComplete = feuilleListe
    .getRange(LIGNE_PREMIER_EXERCICE_LISTE, 1, Math.max(derniereLigneListe - LIGNE_PREMIER_EXERCICE_LISTE + 1, 1), 1)
    .getValues()
    .map(r => r[0]);
  return exercicesListeComplete
}

/**
 * Régénère toute une ligne (Unité, Reps/Charge, Repos, Commentaires) d'un exercice
 * donné depuis "Liste Exercices", et la remet en gris/italique.
 * Appelée par onEdit quand l'exercice (colonne A) change sur une ligne individuelle.
 */
function regenererLigneDepuisListe(feuilleSeance, ligneExerciceSeance, nomExercice, feuilleListe, exercicesListe) {

  const indexExistant = exercicesListe.indexOf(nomExercice);
  if (indexExistant === -1) {
    return;
  }

  const ligneExerciceListe = LIGNE_PREMIER_EXERCICE_LISTE + indexExistant;

  const donneesHistorique = feuilleListe
    .getRange(ligneExerciceListe, COLONNE_DEBUT_STANDARD + 1, 1, NB_COLONNES_STANDARD - 1)
    .getValues();

  const plageExerciceDonnees = feuilleSeance
    .getRange(ligneExerciceSeance, COLONNE_DEBUT_STANDARD + 1, 1, NB_COLONNES_STANDARD - 1);
  plageExerciceDonnees.setValues(donneesHistorique);

  const plageExerciceRepsEtCharges = feuilleSeance
    .getRange(ligneExerciceSeance, COLONNES_REPETITIONS_EXERCICES[0], 1, NB_COLONNES_REPS_ET_CHARGES);

  styliserRappelsSeance(plageExerciceRepsEtCharges);
}