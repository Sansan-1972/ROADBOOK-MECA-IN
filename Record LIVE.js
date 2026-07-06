/* ============================================================================== */
/* [BLOC_RECORD_GS_01] : MOTEUR DE RECHERCHE DYNAMIQUE DU RECORD HISTORIQUE        */
/* ============================================================================== */

/**
 * Parcourt l'onglet HISTO_RECEPTION_SHIFTS pour extraire le record absolu d'un shift.
 * @param {string} nomDuShiftLive - Le nom du shift actuel (ex: "🌅 MATIN ", "☀️ APRÈS-MIDI ")
 * @return {number} Le nombre maximal de colis trouvé dans l'histoire pour ce shift
 */
function obtenirRecordAbsoluDuShift(nomDuShiftLive) {
  var classeurParametres = SpreadsheetApp.getActiveSpreadsheet();
  var feuilleHistorique = classeurParametres.getSheetByName("HISTO_RECEPTION_SHIFTS");
  
  // Sécurité si l'onglet a été renommé ou est introuvable
  if (!feuilleHistorique) {
    Logger.log("⚠️ Onglet 'HISTO_RECEPTION_SHIFTS' introuvable pour le calcul du record.");
    return 0;
  }
  
  var donneesHistoriques = feuilleHistorique.getDataRange().getValues();
  var recordMaximumTrouve = 0;
  
  // Nettoyage textuel pour s'assurer de la correspondance (ex: "MATIN")
  var motCleShiftRecherche = "";
  if (nomDuShiftLive.indexOf("MATIN") !== -1) motCleShiftRecherche = "MATIN";
  else if (nomDuShiftLive.indexOf("APRÈS-MIDI") !== -1 || nomDuShiftLive.indexOf("APRES-MIDI") !== -1) motCleShiftRecherche = "APRÈS-MIDI";
  else if (nomDuShiftLive.indexOf("NUIT") !== -1) motCleShiftRecherche = "NUIT";
  
  if (motCleShiftRecherche === "") return 0;

  // On boucle sur l'historique en sautant la ligne d'entête (index 0)
  for (var indexLigne = 1; indexLigne < donneesHistoriques.length; indexLigne++) {
    var ligneEnCours = donneesHistoriques[indexLigne];
    var nomDuShiftHistorique = String(ligneEnCours[1]).toUpperCase(); // Colonne B : Nom du Shift
    var volumeColisHistorique = parseFloat(ligneEnCours[2]) || 0;     // Colonne C : Colis Nets

    // Si la ligne de l'historique correspond au shift recherché (Matin, Aprem ou Nuit)
    if (nomDuShiftHistorique.indexOf(motCleShiftRecherche) !== -1) {
      if (volumeColisHistorique > recordMaximumTrouve) {
        recordMaximumTrouve = volumeColisHistorique;
      }
    }
  }
  
  return recordMaximumTrouve;
}

/* ============================================================================== */
/* [BLOC_RECORD_GS_02] : ENRICHISSEMENT DU FLUX DE DONNÉES DU WEB APP             */
/* ============================================================================== */

/**
 * Fonction d'interception à appeler à la toute fin du moteur principal.
 * Elle injecte les données du record directement dans l'objet final envoyé au web.
 * @param {Object} objetResultatFinal - L'objet 'resultatFinal' de calculMoteurBackground()
 * @return {Object} L'objet modifié contenant les indicateurs du record
 */
function injecterIndicateursRecordBattu(objetResultatFinal) {
  try {
    var nomDuShiftActuel = objetResultatFinal.performances.live.nom;
    var colisActuelsDuLive = parseInt(objetResultatFinal.performances.live.colis) || 0;
    
    // Récupération du record via le BLOC 01
    var recordHistoriqueDuShift = obtenirRecordAbsoluDuShift(nomDuShiftActuel);
    
    // Détermination si le record est battu en direct !
    var estUnRecordBattu = false;
    if (colisActuelsDuLive > recordHistoriqueDuShift && recordHistoriqueDuShift > 0) {
      estUnRecordBattu = true;
    }
    
    // Injection des variables explicites dans le flux de données existant
    objetResultatFinal.performances.live.valeurRecordAABattre = recordHistoriqueDuShift;
    objetResultatFinal.performances.live.isRecordShiftBattu = estUnRecordBattu;
    
  } catch(erreur) {
    Logger.log("Erreur injection record : " + erreur.message);
    // En cas d'erreur, on initialise des valeurs neutres pour ne pas faire planter l'application
    objetResultatFinal.performances.live.valeurRecordAABattre = 0;
    objetResultatFinal.performances.live.isRecordShiftBattu = false;
  }
  
  return objetResultatFinal;
}