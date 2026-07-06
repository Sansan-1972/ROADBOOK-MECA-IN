/* ============================================================================== */
/* [BLOC 1] : CONFIGURATION ET CONSTANTES DES ONGLETS                            */
/* ============================================================================== */

// Noms des onglets sources et de l'onglet cible secret
const NOM_ONGLET_HISTO_SHIFTS = "HISTO_RECEPTION_SHIFTS";
const NOM_ONGLET_PERMANENTS = "PERMANENTS";
const NOM_ONGLET_CIBLE_STATS = "STATS_PERMANENTS";
const NOM_ONGLET_SUIVI_CONTAINERS = "SUIVI_CONTAINERS";

// ID du fichier Google Sheets d'optimisation de Guillaume
const ID_SHEET_OPTIMISATION_GUILLAUME = "1y62kEjB0MjMOHf3eUaPAqgSyctghqIMZnnNxSJ-NA4o";
const NOM_ONGLET_DONNEES_GUILLAUME = "Données";

// Index des colonnes pour l'onglet HISTO_RECEPTION_SHIFTS (0 = Colonne A, 1 = Colonne B, etc.)
const INDEX_COL_HISTO_DATE = 0;       // Colonne A : Date et Heure
const INDEX_COL_HISTO_SHIFT = 1;      // Colonne B : Shift concerné
const INDEX_COL_HISTO_COLIS = 2;      // Colonne C : Colis nets du shift

// Index des colonnes pour l'onglet PERMANENTS
const INDEX_COL_PERM_DATE = 0;        // Colonne A : Date
const INDEX_COL_PERM_ACT_MATIN = 1;   // Colonne B : Permanent Activité Matin
const INDEX_COL_PERM_ACT_AM = 3;      // Colonne D : Permanent Activité AM
const INDEX_COL_PERM_ACT_NUIT = 5;    // Colonne F : Permanent Activité Nuit

// Index des colonnes pour l'onglet SUIVI_CONTAINERS
const INDEX_COL_SUIVI_CONTAINER_NOM = 0; // Colonne A : Nom du Container
const INDEX_COL_SUIVI_HEURE_FIN = 2;     // Colonne C : Heure Fin de Déchargement


/* ============================================================================== */
/* [BLOC 2] : FONCTION PRINCIPALE DE CALCUL DES STATISTIQUES ENRICHIES            */
/* ============================================================================== */

function genererStatistiquesPermanents() {
  const classeur = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Récupération des feuilles locales
  const feuilleHisto = classeur.getSheetByName(NOM_ONGLET_HISTO_SHIFTS);
  const feuillePermanents = classeur.getSheetByName(NOM_ONGLET_PERMANENTS);
  const feuilleSuiviContainers = classeur.getSheetByName(NOM_ONGLET_SUIVI_CONTAINERS);
  
  if (!feuilleHisto || !feuillePermanents || !feuilleSuiviContainers) {
    Logger.log("Erreur : Un des onglets nécessaires est introuvable.");
    return;
  }
  
  const donneesHisto = feuilleHisto.getDataRange().getValues();
  const donneesPermanents = feuillePermanents.getDataRange().getValues();
  const donneesSuiviContainers = feuilleSuiviContainers.getDataRange().getValues();
  
  // 2. Chargement des scores externes de Guillaume
  const dicoScoresGuillaume = chargerDictionnaireScoresGuillaume();
  
  // 3. Détermination de la semaine ISO actuelle
  const dateAujourdhui = new Date();
  const infoSemaineActuelle = obtenirSemaineEtAnneeISO(dateAujourdhui);
  
  // 4. Cartographie des permanents par [Date][TypeShift]
  const cartePermanentsParDate = {};
  for (let i = 1; i < donneesPermanents.length; i++) {
    const ligneClair = donneesPermanents[i];
    const dateBrute = ligneClair[INDEX_COL_PERM_DATE];
    if (!dateBrute) continue;
    
    const cleDate = formaterDateEnCle(dateBrute);
    cartePermanentsParDate[cleDate] = {
      "MATIN": String(ligneClair[INDEX_COL_PERM_ACT_MATIN]).toUpperCase().trim(),
      "AM": String(ligneClair[INDEX_COL_PERM_ACT_AM]).toUpperCase().trim(),
      "NUIT": String(ligneClair[INDEX_COL_PERM_ACT_NUIT]).toUpperCase().trim()
    };
  }
  
  // 5. Initialisation de l'objet de stockage global des permanents
  const statistiquesParPersonne = {};
  
  const initialiserStructureStructure = (nom) => {
    if (!statistiquesParPersonne[nom]) {
      statistiquesParPersonne[nom] = {
        nom: nom,
        colisGlobal: 0, shiftsGlobal: 0,
        colisSemaineEnCours: 0, shiftsSemaineEnCours: 0,
        sommeScoresGlobal: 0, nbContainersGlobal: 0,
        sommeScoresSemaine: 0, nbContainersSemaine: 0
      };
    }
  };

  // 6. Analyse des volumes de colis (via HISTO_RECEPTION_SHIFTS)
  for (let j = 1; j < donneesHisto.length; j++) {
    const ligneHisto = donneesHisto[j];
    const dateBruteHisto = ligneHisto[INDEX_COL_HISTO_DATE];
    const texteShiftRaw = ligneHisto[INDEX_COL_HISTO_SHIFT];
    const colisNets = Number(ligneHisto[INDEX_COL_HISTO_COLIS]) || 0;
    
    if (!dateBruteHisto || !texteShiftRaw) continue;
    
    const cleDateHisto = formaterDateEnCle(dateBruteHisto);
    const typeShift = extraireTypeShift(texteShiftRaw);
    
    if (typeShift === "INCONNU") continue;
    
    if (cartePermanentsParDate[cleDateHisto] && cartePermanentsParDate[cleDateHisto][typeShift]) {
      const nomPermanent = cartePermanentsParDate[cleDateHisto][typeShift];
      if (nomPermanent === "" || nomPermanent === "UNDEFINED") continue;
      
      initialiserStructureStructure(nomPermanent);
      
      statistiquesParPersonne[nomPermanent].colisGlobal += colisNets;
      statistiquesParPersonne[nomPermanent].shiftsGlobal += 1;
      
      const infoSemaineShift = obtenirSemaineEtAnneeISO(new Date(dateBruteHisto));
      if (infoSemaineShift.semaine === infoSemaineActuelle.semaine && infoSemaineShift.annee === infoSemaineActuelle.annee) {
        statistiquesParPersonne[nomPermanent].colisSemaineEnCours += colisNets;
        statistiquesParPersonne[nomPermanent].shiftsSemaineEnCours += 1;
      }
    }
  }
  
  // 7. Analyse de la difficulté des containers (via SUIVI_CONTAINERS et Heure Fin)
  for (let k = 1; k < donneesSuiviContainers.length; k++) {
    const ligneContainer = donneesSuiviContainers[k];
    const nomContainer = String(ligneContainer[INDEX_COL_SUIVI_CONTAINER_NOM]).toUpperCase().trim();
    const dateHeureFinBrute = ligneContainer[INDEX_COL_SUIVI_HEURE_FIN];
    
    if (!nomContainer || !dateHeureFinBrute) continue;
    
    // Extraction de la date et du shift basés sur l'heure de FIN
    const objetDateFin = new Date(dateHeureFinBrute);
    if (isNaN(objetDateFin.getTime())) continue;
    
    const cleDateContainer = formaterDateEnCle(objetDateFin);
    const typeShiftContainer = determinerShiftParHeureFin(objetDateFin);
    
    // Récupération du score associé dans le dictionnaire de Guillaume
    const scoreContainer = dicoScoresGuillaume[nomContainer] || 0;
    
    // Attribution du score au permanent d'activité présent
    if (cartePermanentsParDate[cleDateContainer] && cartePermanentsParDate[cleDateContainer][typeShiftContainer]) {
      const nomPermanentEnPoste = cartePermanentsParDate[cleDateContainer][typeShiftContainer];
      if (nomPermanentEnPoste === "" || nomPermanentEnPoste === "UNDEFINED") continue;
      
      initialiserStructureStructure(nomPermanentEnPoste);
      
      // Cumul difficulté Global
      statistiquesParPersonne[nomPermanentEnPoste].sommeScoresGlobal += scoreContainer;
      statistiquesParPersonne[nomPermanentEnPoste].nbContainersGlobal += 1;
      
      // Cumul difficulté Semaine En Cours
      const infoSemaineCtn = obtenirSemaineEtAnneeISO(objetDateFin);
      if (infoSemaineCtn.semaine === infoSemaineActuelle.semaine && infoSemaineCtn.annee === infoSemaineActuelle.annee) {
        statistiquesParPersonne[nomPermanentEnPoste].sommeScoresSemaine += scoreContainer;
        statistiquesParPersonne[nomPermanentEnPoste].nbContainersSemaine += 1;
      }
    }
  }
  
  // 8. Préparation des lignes du tableau final à écrire
  const lignesTableauFinal = [];
  
  for (const nom in statistiquesParPersonne) {
    const stat = statistiquesParPersonne[nom];
    
    // Calculs des moyennes de colis
    const moyenneColisGlobale = stat.shiftsGlobal > 0 ? Math.round(stat.colisGlobal / stat.shiftsGlobal) : 0;
    const moyenneColisSemaine = stat.shiftsSemaineEnCours > 0 ? Math.round(stat.colisSemaineEnCours / stat.shiftsSemaineEnCours) : 0;
    
    // Calculs des moyennes de difficulté (Scores)
    const moyenneScoreGlobale = stat.nbContainersGlobal > 0 ? Math.round((stat.sommeScoresGlobal / stat.nbContainersGlobal) * 10) / 10 : 0;
    const moyenneScoreSemaine = stat.nbContainersSemaine > 0 ? Math.round((stat.sommeScoresSemaine / stat.nbContainersSemaine) * 10) / 10 : 0;
    
    lignesTableauFinal.push([
      stat.nom,
      moyenneColisGlobale,
      stat.colisGlobal,
      stat.shiftsGlobal,
      moyenneScoreGlobale,         // Nouvelle Colonne E : Difficulté Moyenne Globale
      stat.nbContainersGlobal,
      moyenneColisSemaine,
      stat.colisSemaineEnCours,
      stat.shiftsSemaineEnCours,
      moyenneScoreSemaine          // Nouvelle Colonne J : Difficulté Moyenne Semaine
    ]);
  }
  
  // Tri du tableau : par la meilleure moyenne de colis globale (ordre décroissant)
  lignesTableauFinal.sort((a, b) => b[1] - a[1]);
  
  // 9. Écriture des données dans l'onglet dédié secret
  let feuilleCible = classeur.getSheetByName(NOM_ONGLET_CIBLE_STATS);
  if (!feuilleCible) {
    feuilleCible = classeur.insertSheet(NOM_ONGLET_CIBLE_STATS);
  } else {
    feuilleCible.clearContents();
  }
  
  // En-têtes mis à jour avec les colonnes de score
  const enTetes = [
    [
      "NOM DU PERMANENT", "MOYENNE GLOBAL (Colis/Shift)", "TOTAL COLIS GLOBAL", "NB SHIFTS GLOBAL", "SCORE DIFFICULTÉ MOY. GLOBAL", "TOTAL CONTAINERS GLOBAL",
      "MOYENNE SEMAINE EN COURS", "TOTAL COLIS SEMAINE", "NB SHIFTS SEMAINE", "SCORE DIFFICULTÉ MOY. SEMAINE"
    ]
  ];
  
  feuilleCible.getRange(1, 1, 1, enTetes[0].length).setValues(enTetes).setFontWeight("bold").setBackground("#cbd5e1");
  if (lignesTableauFinal.length > 0) {
    feuilleCible.getRange(2, 1, lignesTableauFinal.length, lignesTableauFinal[0].length).setValues(lignesTableauFinal);
  }
  
  feuilleCible.autoResizeColumns(1, enTetes[0].length);
  Logger.log("Mise à jour des statistiques secrètes (Colis + Difficulté) terminée.");
}


/* ============================================================================== */
/* [BLOC 3] : FONCTIONS UTILITAIRES DE PARSING ET RECHERCHE ISO                   */
/* ============================================================================== */

/**
 * Transforme n'importe quel format de date (Objet Date ou String) en clé standardisé YYYY-MM-DD
 */
function formaterDateEnCle(valeurDate) {
  let d = valeurDate;
  if (!(d instanceof Date)) {
    d = new Date(valeurDate);
  }
  // Sécurité si la conversion échoue
  if (isNaN(d.getTime())) return "";
  
  const annee = d.getFullYear();
  const mois = ("0" + (d.getMonth() + 1)).slice(-2);
  const jour = ("0" + d.getDate()).slice(-2);
  
  return annee + "-" + mois + "-" + jour;
}

/**
 * Normalise le texte d'un shift pour l'associer à une des 3 catégories de permanents d'activité.
 */
function extraireTypeShift(texteShift) {
  const chaineAnettoyer = String(texteShift).toUpperCase();
  
  if (chaineAnettoyer.includes("MATIN")) {
    return "MATIN";
  } else if (chaineAnettoyer.includes("APRÈS-MIDI") || chaineAnettoyer.includes("APRES-MIDI")) {
    return "AM";
  } else if (chaineAnettoyer.includes("NUIT")) {
    return "NUIT";
  }
  
  return "INCONNU"; // Pour écarter les lignes "AVANT RAZ MINUIT" par exemple
}

/**
 * Renvoie le numéro de semaine ISO et l'année correspondante pour une date donnée.
 */
function obtenirSemaineEtAnneeISO(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const numeroJour = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - numeroJour);
  const debutAnnee = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const numeroSemaine = Math.ceil((((d - debutAnnee) / 86400000) + 1) / 7);
  
  return {
    semaine: numeroSemaine,
    annee: d.getUTCFullYear()
  };
}
/* ============================================================================== */
/* [BLOC 4] : RÉCUPÉRATION DES SCORES DE GUILLAUME ET PARSING DES HEURES          */
/* ============================================================================== */

/**
 * Se connecte au fichier externe de Guillaume et crée un dictionnaire { NOM_CONTAINER: SCORE }
 */
function chargerDictionnaireScoresGuillaume() {
  const dictionnaireScores = {};
  
  try {
    const classeurGuillaume = SpreadsheetApp.openById(ID_SHEET_OPTIMISATION_GUILLAUME);
    const feuilleDonnees = classeurGuillaume.getSheetByName(NOM_ONGLET_DONNEES_GUILLAUME);
    
    if (!feuilleDonnees) {
      Logger.log("Attention : Onglet '" + NOM_ONGLET_DONNEES_GUILLAUME + "' introuvable dans le fichier de Guillaume.");
      return dictionnaireScores;
    }
    
    const donneesGuillaume = feuilleDonnees.getDataRange().getValues();
    
    // Parcours du fichier (on démarre à 1 pour sauter l'en-tête)
    // Colonne A (0) = CONTAINER, Colonne J (9) = SCORE DIFFICULTÉ
    for (let i = 1; i < donneesGuillaume.length; i++) {
      const nomContainer = String(donneesGuillaume[i][0]).toUpperCase().trim();
      const scoreDifficulte = Number(donneesGuillaume[i][9]) || 0;
      
      if (nomContainer !== "") {
        dictionnaireScores[nomContainer] = scoreDifficulte;
      }
    }
  } catch (erreur) {
    Logger.log("Erreur lors de l'accès au fichier de Guillaume : " + erreur.message);
    Logger.log("Vérifie que ton compte a bien les droits d'accès/partage sur ce fichier.");
  }
  
  return dictionnaireScores;
}

/**
 * Détermine le shift (MATIN, AM, NUIT) basé uniquement sur la valeur de l'Heure de Fin
 */
function determinerShiftParHeureFin(dateHeureFin) {
  if (!(dateHeureFin instanceof Date) || isNaN(dateHeureFin.getTime())) {
    // Si c'est une chaîne de caractères, on essaie de la convertir
    const tentativeDate = new Date(dateHeureFin);
    if (isNaN(tentativeDate.getTime())) return "INCONNU";
    dateHeureFin = tentativeDate;
  }
  
  const heures = dateHeureFin.getHours();
  
  // Règle de répartition selon l'heure de fin de traitement
  if (heures >= 6 && heures < 14) {
    return "MATIN"; // Shift du matin (Bilan 13h)
  } else if (heures >= 14 && heures < 21) {
    return "AM";    // Shift après-midi (Bilan 20h)
  } else {
    return "NUIT";  // Shift de nuit (Bilan 06h)
  }
}

