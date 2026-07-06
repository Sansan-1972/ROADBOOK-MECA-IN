// ==============================================================================
// FICHIER : SauvegardeShifts.gs
// THÈME : RELEVÉS AUTOMATIQUES ET ENREGISTREMENT DE FIN DE SHIFT (COLIS + CTN)
// ==============================================================================

// ==============================================================================
// [BLOC 1] : ACTION PRINCIPALE - CALCUL ET SAUVEGARDE DU SHIFT (COLIS + CTN)
// Déclenché à 06h05, 13h05, 20h05 et 23h50
// ==============================================================================
function executerReleveCompteurReception() {
  // 1. Récupération du cumul des colis depuis le Pipeline (1B_PERF)
  var classeurPipeline = SpreadsheetApp.openById(ID_SHEET_PIPELINE);
  var feuillePerf = classeurPipeline.getSheetByName(ONGLET_1B_PERF);
  if (!feuillePerf) return;
  
  var donneesPerf = feuillePerf.getDataRange().getValues();
  var cumulGlobalAInstantT = 0;
  
  for (var i = 1; i < donneesPerf.length; i++) {
    var zone = String(donneesPerf[i][0]).toUpperCase();
    if (zone.indexOf("RECEPTION") !== -1) {
      cumulGlobalAInstantT += parseFloat(donneesPerf[i][2]) || 0;
    }
  }
  
  // 2. Détermination du nom du Shift selon l'heure actuelle
  var maintenant = new Date();
  var heureActuelle = maintenant.getHours();
  var nomDuShift = "RELEVÉ MANUEL";
  
  if (heureActuelle === 6 || heureActuelle === 7) nomDuShift = "🌃 NUIT (Bilan 06h00)";
  else if (heureActuelle === 13 || heureActuelle === 14) nomDuShift = "🌅 MATIN (Bilan 13h00)";
  else if (heureActuelle === 20 || heureActuelle === 21) nomDuShift = "☀️ APRÈS-MIDI (Bilan 20h00)";
  else if (heureActuelle === 23 || heureActuelle === 0) nomDuShift = "🕛 AVANT RAZ MINUIT (Bilan 23h59)";

  // 3. Calcul automatique du nombre de containers fermés sur le Shift (Période de grâce incluse)
  var nbContainersFermesSurLeShift = 0;
  if (nomDuShift.indexOf("23h59") === -1) { // On ne compte pas les containers à 23h59 pour éviter les doublons
    nbContainersFermesSurLeShift = compterContainersFermesSurLeShift(nomDuShift, maintenant);
  }

  // 4. Ouverture de l'onglet de destination historique
  var classeurBase = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
  var feuilleHisto = classeurBase.getSheetByName(ONGLET_HISTO_SHIFTS);
  if (!feuilleHisto) return;

  var derniereLigne = feuilleHisto.getLastRow();
  var colisNetsDuShift = cumulGlobalAInstantT; 
  
  // Logique de soustraction pour avoir les colis nets du Shift
  if (derniereLigne > 1) {
    var derniereDateEnregistree = new Date(feuilleHisto.getRange(derniereLigne, 1).getValue());
    var nomDernierShift = String(feuilleHisto.getRange(derniereLigne, 2).getValue());
    var cumulPrecedent = parseFloat(feuilleHisto.getRange(derniereLigne, 4).getValue()) || 0;
    
    if (nomDuShift.indexOf("06h00") !== -1) {
      var netAvantMinuit = 0;
      if (nomDernierShift.indexOf("23h59") !== -1) {
        netAvantMinuit = parseFloat(feuilleHisto.getRange(derniereLigne, 3).getValue()) || 0;
      }
      colisNetsDuShift = cumulGlobalAInstantT + netAvantMinuit;
    } 
    else if (derniereDateEnregistree.toDateString() === maintenant.toDateString()) {
      colisNetsDuShift = cumulGlobalAInstantT - cumulPrecedent;
      if (colisNetsDuShift < 0) colisNetsDuShift = cumulGlobalAInstantT;
    }
  }

  // 5. Enregistrement de la nouvelle ligne dans HISTO_RECEPTION_SHIFTS
  // Colonne A: Horodatage | B: Nom du Shift | C: Colis Nets | D: Cumul global | E: Nb Containers
  feuilleHisto.appendRow([maintenant, nomDuShift, colisNetsDuShift, cumulGlobalAInstantT, nbContainersFermesSurLeShift]);
}

// ==============================================================================
// [BLOC 2] : SOUS-FONCTION - COMPTEUR DE CONTAINERS AVEC PÉRIODE DE GRÂCE
// Va chercher dans SUIVI_CONTAINERS le nombre de conteneurs finis sur le créneau
// ==============================================================================
function compterContainersFermesSurLeShift(nomDuShift, dateReleve) {
  var compteur = 0;
  try {
    var classeurBase = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
    var feuilleSuivi = classeurBase.getSheetByName("SUIVI_CONTAINERS");
    if (!feuilleSuivi) return 0;

    var donneesSuivi = feuilleSuivi.getDataRange().getValues();
    
    // Définition des bornes temporelles en millisecondes pour la comparaison
    var debutCible = 0;
    var finCible = 0;
    
    var annee = dateReleve.getFullYear();
    var mois = dateReleve.getMonth();
    var jour = dateReleve.getDate();

    if (nomDuShift.indexOf("13h00") !== -1) {
      // 🌅 MATIN : Containers finis entre 06h00 et 13h30 (30 min de grâce accordées au matin)
      debutCible = new Date(annee, mois, jour, 6, 0, 0).getTime();
      finCible = new Date(annee, mois, jour, 13, 30, 0).getTime();
    } 
    else if (nomDuShift.indexOf("20h00") !== -1) {
      // ☀️ APRÈS-MIDI : Containers finis entre 13h30 et 20h30 (30 min de grâce accordées à l'aprem)
      debutCible = new Date(annee, mois, jour, 13, 30, 0).getTime();
      finCible = new Date(annee, mois, jour, 20, 30, 0).getTime();
    } 
    else if (nomDuShift.indexOf("06h00") !== -1) {
      // 🌕 NUIT : Containers finis entre 20h30 la veille et 06h00 ce matin
      var veille = new Date(dateReleve.getTime() - 24 * 60 * 60 * 1000);
      debutCible = new Date(veille.getFullYear(), veille.getMonth(), veille.getDate(), 20, 30, 0).getTime();
      finCible = new Date(annee, mois, jour, 6, 0, 0).getTime();
    }

    // Balayage de l'onglet SUIVI_CONTAINERS (Ligne 1 = En-têtes, Colonne C (index 2) = HEURE FIN)
    for (var i = 1; i < donneesSuivi.length; i++) {
      var heureFinBrute = donneesSuivi[i][2]; 
      
      if (heureFinBrute && heureFinBrute !== "" && heureFinBrute !== "-") {
        var dateFinObj = null;
        if (heureFinBrute instanceof Date) {
          dateFinObj = heureFinBrute;
        } else {
          // Sécurité si l'heure est au format texte "JJ/MM/AAAA HH:MM:SS"
          var parts = String(heureFinBrute).split(" ");
          if (parts.length === 2) {
            var dateParts = parts[0].split("/");
            var timeParts = parts[1].split(":");
            if (dateParts.length === 3 && timeParts.length >= 2) {
              dateFinObj = new Date(dateParts[2], dateParts[1] - 1, dateParts[0], timeParts[0], timeParts[1], timeParts[2] || 0);
            }
          }
        }

        // Si la date est valide, on vérifie si elle tombe dans notre créneau cible
        if (dateFinObj && !isNaN(dateFinObj.getTime())) {
          var timestampFin = dateFinObj.getTime();
          if (timestampFin >= debutCible && timestampFin < finCible) {
            compteur++;
          }
        }
      }
    }
  } catch (err) {
    console.error("Erreur compteur containers shift : " + err.message);
  }
  return compteur;
}

// ==============================================================================
// [BLOC 3] : PROGRAMMATION DES TRIGGERS ET PLANIFICATION AUTOMATIQUE
// ==============================================================================

/**
 * Le Chef d'Orchestre : Tourne à 1h du matin pour programmer les 4 relevés exacts de la journée.
 */
function planifierRelevesPrecisesDuJour() {
  var nomFonction = "executerReleveCompteurReception";

  // 1. On supprime les alarmes de la veille pour nettoyer la mémoire
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === nomFonction) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // 2. Création des heures cibles pour AUJOURD'HUI
  var mtn = new Date();
  var annee = mtn.getFullYear();
  var mois = mtn.getMonth();
  var jour = mtn.getDate();

  var t6 = new Date(annee, mois, jour, 6, 5, 0);   // 06h05
  var t13 = new Date(annee, mois, jour, 13, 5, 0); // 13h05
  var t20 = new Date(annee, mois, jour, 20, 5, 0); // 20h05
  var t23 = new Date(annee, mois, jour, 23, 50, 0);// 23h50 (Sécurité avant RAZ de Jaguar)

  // 3. Programmation des lancements (uniquement si l'heure n'est pas encore passée)
  if (mtn < t6) ScriptApp.newTrigger(nomFonction).timeBased().at(t6).create();
  if (mtn < t13) ScriptApp.newTrigger(nomFonction).timeBased().at(t13).create();
  if (mtn < t20) ScriptApp.newTrigger(nomFonction).timeBased().at(t20).create();
  if (mtn < t23) ScriptApp.newTrigger(nomFonction).timeBased().at(t23).create();
}

/**
 * ⚡ A LANCER UNE SEULE FOIS MANUELLEMENT POUR TOUT METTRE EN ROUTE
 */
function activerChefDOrchestre() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }

  // Crée le déclencheur quotidien de nuit
  ScriptApp.newTrigger("planifierRelevesPrecisesDuJour").timeBased().everyDays(1).atHour(1).create();

  // Planifie la journée en cours immédiatement
  planifierRelevesPrecisesDuJour();

  SpreadsheetApp.getUi().alert("✅ Le Chef d'Orchestre est activé ! Les relevés (Colis + Containers) se feront désormais à 06h05, 13h05, 20h05 et 23h50 précises !");
}