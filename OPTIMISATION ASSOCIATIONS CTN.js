// =============================================================================
// THÈME : CALCUL DES DUOS DE CONTAINERS (ALGORITHME DE GUILLAUME V4)
// BLOC 1.1 : MOTEUR DE CALCUL ALIGNÉ SUR LE SCRIPT DE RÉFÉRENCE
// =============================================================================

function calculerDictionnaryAssociations() {
  const dictionnaireResultats = {};
  
  // 1. Connexion au fichier indépendant de Guillaume via ton ID global
  let ssGuillaume = null;
  try {
    ssGuillaume = SpreadsheetApp.openById(ID_SHEET_OPTIMISATION);
  } catch(e) {
    Logger.log("❌ Impossible d'ouvrir le fichier de Guillaume. Vérifie l'ID_SHEET_OPTIMISATION.");
    return dictionnaireResultats;
  }

  const sheetDonnees = ssGuillaume.getSheetByName("Données");
  const sheetFollowGuillaume = ssGuillaume.getSheetByName("FOLLOW");

  if (!sheetDonnees || !sheetFollowGuillaume) {
    Logger.log("❌ Onglet 'Données' ou 'FOLLOW' introuvable dans le fichier de Guillaume.");
    return dictionnaireResultats;
  }

  // 2. Récupération des scores de Guillaume (Col A = Container, Col J = Score)
  const mapScores = {};
  const dataDonnees = sheetDonnees.getDataRange().getValues();
  for (let i = 1; i < dataDonnees.length; i++) {
    let contId = String(dataDonnees[i][0]).trim().toUpperCase();
    let scoreVal = parseFloat(dataDonnees[i][9]) || 0;
    if (contId) mapScores[contId] = scoreVal;
  }

  // 3. Extraction des candidats disponibles dans le FOLLOW de Guillaume
  const candidatsGuillaume = [];
  let sumScoresGlobal = 0;
  let countScoresGlobal = 0;
  
  const followValuesGuillaume = sheetFollowGuillaume.getDataRange().getValues();
  for (let i = 1; i < followValuesGuillaume.length; i++) {
    let contId = String(followValuesGuillaume[i][0]).trim().toUpperCase();
    let porteCand = String(followValuesGuillaume[i][12]).trim(); // Col M = Porte
    let scoreCand = mapScores[contId] || 0;
    
    if (contId && scoreCand > 0) {
      sumScoresGlobal += scoreCand;
      countScoresGlobal++;
      candidatsGuillaume.push({ 
        container: contId, 
        score: scoreCand, 
        porte: porteCand || "Parking",
        indexLigne: i // Utilisation de l'ordre de saisie pour l'ancienneté
      });
    }
  }

  // 4. Calcul du score idéal dynamique (Moyenne x 2)
  const SCORE_IDEAL = countScoresGlobal > 0 ? Math.round((sumScoresGlobal / countScoresGlobal) * 2) : 60;

  // 5. Génération du dictionnaire des correspondances pour CHAQUE conteneur connu
  Object.keys(mapScores).forEach(nomCible => {
    let scoreCible = mapScores[nomCible] || 0;
    let matches = [];

    candidatsGuillaume.forEach(cand => {
      if (cand.container !== nomCible) {
        let totalCombiné = scoreCible + cand.score;
        let ecart = Math.abs(SCORE_IDEAL - totalCombiné);
        matches.push({ 
          conteneur: cand.container, 
          porte: cand.porte, 
          ecart: ecart,
          indexLigne: cand.indexLigne
        });
      }
    });

    // Tri par écart (meilleur score) et à score égal, par index de ligne (le plus ancien dans le tableau)
    matches.sort((a, b) => {
      if (Math.abs(a.ecart - b.ecart) < 0.1) {
        return a.indexLigne - b.indexLigne; // Plus petit index = arrivé en premier dans le tableau
      }
      return a.ecart - b.ecart;
    });

    // Extraction du Top 2 attendu par l'interface
    dictionnaireResultats[nomCible] = matches.slice(0, 2).map(m => {
      return { conteneur: m.conteneur, porte: m.porte };
    });
  });

  return dictionnaireResultats;
}