const COULEUR_HISTORIQUE = '#999999';
const PALETTE_COULEURS_JOURS = {
  'Dos':                    { fond: '#4a86c5', clair: '#cfe2f3' },
  'Quads/Fessiers':         { fond: '#38761d', clair: '#d9ead3' },
  'Pecs/Abdos':             { fond: '#cc4125', clair: '#f4cccc' },
  'Ischios/Lombaires':      { fond: '#45818e', clair: '#d0e0e3' }, 
  'Epaules':                { fond: '#a64d79', clair: '#ead1dc' },
  'Biceps/Triceps':         { fond: '#e69138', clair: '#fce5cd' },
  'Epaules/Biceps/Triceps': { fond: '#d9695f', clair: '#f6d5d1' },
  'Bonus':                  { fond: '#666666', clair: '#e0e0e0' }
};
//  const NB_SEANCES = Object.keys(PALETTE_COULEURS_JOURS).length;

const COLONNE_DEBUT_STANDARD = 1;
const COLONNES_REPETITIONS_EXERCICES = [3, 5, 7, 9];
const COLONNES_CHARGES_EXERCICES = COLONNES_REPETITIONS_EXERCICES.map(col => col + 1);
const NB_SERIES_PAR_SEANCE = COLONNES_REPETITIONS_EXERCICES.length;
const NB_COLONNES_STANDARD = 4 + NB_SERIES_PAR_SEANCE * 2;
const NB_COLONNES_REPS_ET_CHARGES = NB_SERIES_PAR_SEANCE * 2

const LARGEURS_COLONNES_TABLEAU_SEANCE = [300, 80, 70, 70, 70, 70, 70, 70, 70, 70, 85, 700];


const LIGNE_TITRE_SEANCE = 1;
const LIGNE_EN_TETE_SEANCE = 2;
const LIGNE_PREMIER_EXERCICE_SEANCE = LIGNE_EN_TETE_SEANCE + 1;
const COLONNE_TEMPS_TEXTE_SEANCE = 3;
const COLONNE_TEMPS_VALEUR_SEANCE = COLONNE_TEMPS_TEXTE_SEANCE + 1;

const LIGNE_EN_TETE_LISTE = 1;
const LIGNE_PREMIER_EXERCICE_LISTE = LIGNE_EN_TETE_LISTE + 1;      

const LIGNE_TITRE_SEMAINE = 1;
const LIGNE_PREMIER_TABLEAU_SEMAINE = 3;
const NB_LIGNES_ENTRE_TABLEAUX_SEMAINE = 1;
const COLONNE_DATE_DEBUT_SEMAINE = 2;
const COLONNE_DATE_FIN_SEMAINE = 4;
const FONT_SIZE_SEMAINE_DU = 12

const LIGNE_EN_TETE_PROGRAMME = 1;
const LIGNE_PREMIERE_SEANCE_PROGRAMME = LIGNE_EN_TETE_PROGRAMME + 1;      
const NB_COLONNES_PROGRAMME = 3;
