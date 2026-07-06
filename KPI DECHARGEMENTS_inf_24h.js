// ==============================================================================
// FICHIER : KPI_LeadTime24h.gs (Script autonome) - CORRECTION DU CODE 3
// ==============================================================================

function executerCalculGlobalKPI() {
  try {
    var ssParam = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
    var feuilleSuivi = ssParam.getSheetByName("SUIVI_CONTAINERS");
    var feuilleKpi = ssParam.getSheetByName("KPI");
    
    if (!feuilleSuivi) return;
    
    // 1. Initialiser l'onglet KPI
    if (!feuilleKpi) {
      feuilleKpi = ssParam.insertSheet("KPI");
    }
    
    // Titres propres
    var headers = [["CONTAINER", "PORTE", "ARRIVÉE SITE", "FIN DÉCHARGEMENT", "DURÉE BRUTE (h)", "HEURES FERMÉES (h)", "HEURES OUVRABLES (h)", "OBJECTIF 24H"]];
    feuilleKpi.getRange("A1:H1").setValues(headers);
    feuilleKpi.getRange("A1:H1").setFontWeight("bold").setBackground("#134F5C").setFontColor("white").setHorizontalAlignment("center");
    
    // 2. Historique (anti-doublons)
    var donneesKpi = feuilleKpi.getDataRange().getValues();
    var conteneursTraites = {};
    for (var k = 1; k < donneesKpi.length; k++) {
      var ctnCode = String(donneesKpi[k][0]).trim().toUpperCase();
      if (ctnCode) conteneursTraites[ctnCode] = true;
    }
    
    var ssPlanning = SpreadsheetApp.openById(ID_SHEET_PLANNING);
    
    // 3. Charger le Calendrier (PLANNING CONTAINERS)
    var feuilleCalendrier = ssPlanning.getSheetByName("CALENDRIER") || ssPlanning.getSheetByName("PLANNING CONTAINERS") || ssPlanning.getSheets()[0]; 
    var dataCal = feuilleCalendrier.getDataRange().getValues();
    var mapCal = {};
    for (var i = 1; i < dataCal.length; i++) {
      var d = dataCal[i][0]; 
      if (d instanceof Date) {
        mapCal[formatDateKey(d)] = parseInt(dataCal[i][1]) || 0; 
      }
    }

    // 4. Charger FOLLOW (Pour l'heure d'arrivée réelle)
    var feuilleFollow = ssPlanning.getSheetByName("FOLLOW");
    var dataFollow = feuilleFollow ? feuilleFollow.getDataRange().getValues() : [];
    var dictArrivees = {};
    for (var f = 2; f < dataFollow.length; f++) {
      var ctnFollow = String(dataFollow[f][0]).trim().toUpperCase();
      var arrival = combineDateTime(dataFollow[f][5], dataFollow[f][6]);
      if (ctnFollow !== "" && arrival) {
        dictArrivees[ctnFollow] = arrival;
      }
    }
    
    // 5. Calcul depuis SUIVI_CONTAINERS
    var dataSuivi = feuilleSuivi.getDataRange().getValues();
    var nouvellesLignes = [];
    
    for (var s = 1; s < dataSuivi.length; s++) {
      var nomCtn = String(dataSuivi[s][0]).trim().toUpperCase();
      var dateFinReelle = dataSuivi[s][2];
      var porte = dataSuivi[s][4];
      
      var vraieDateArrivee = dictArrivees[nomCtn];

      if (nomCtn && vraieDateArrivee && dateFinReelle instanceof Date && !conteneursTraites[nomCtn]) {
        
        // Exécution de la méthode brute - fermée
        var resultats = calculerParSoustraction(vraieDateArrivee, dateFinReelle, mapCal);
        
        var heuresBrutes = Math.round((resultats.brutes / 60) * 10) / 10;
        var heuresFermees = Math.round((resultats.fermees / 60) * 10) / 10;
        var heuresOuvrables = Math.round((resultats.ouvertes / 60) * 10) / 10;
        
        var respectObjectif = "";
        if (heuresOuvrables <= 0) {
           respectObjectif = "⚠️ ERREUR (0h)";
        } else if (heuresOuvrables <= 24) {
           respectObjectif = "CONFORME ✅";
        } else {
           respectObjectif = "HORS DÉLAI ❌";
        }

        nouvellesLignes.push([nomCtn, porte, vraieDateArrivee, dateFinReelle, heuresBrutes, heuresFermees, heuresOuvrables, respectObjectif]);
      }
    }
    
    // 6. Injection et mise en forme
    if (nouvellesLignes.length > 0) {
      var derniereLigne = feuilleKpi.getLastRow();
      var rangeInsertion = feuilleKpi.getRange(derniereLigne + 1, 1, nouvellesLignes.length, 8);
      rangeInsertion.setValues(nouvellesLignes);
      
      feuilleKpi.getRange(2, 3, feuilleKpi.getLastRow() - 1, 2).setNumberFormat("dd/MM/yyyy HH:mm");
      feuilleKpi.getRange(2, 5, feuilleKpi.getLastRow() - 1, 3).setNumberFormat("0.0 \"h\"");
      feuilleKpi.getRange(2, 1, feuilleKpi.getLastRow() - 1, 8).setHorizontalAlignment("center");
      
      var zoneTri = feuilleKpi.getRange(2, 1, feuilleKpi.getLastRow() - 1, 8);
      zoneTri.sort({column: 3, ascending: false});
    }
    
  } catch (erreur) {
    console.error("Erreur KPI : " + erreur);
  }
}

// ==============================================================================
// LE MOTEUR BASTA CORRIGÉ : BRUT - FERMÉ = OUVERT (AVEC CODE 3 INTÉGRÉ)
// ==============================================================================
function calculerParSoustraction(start, end, mapCal) {
  var tsStart = start.getTime();
  var tsEnd = end.getTime();
  
  var minutesBrutes = Math.floor((tsEnd - tsStart) / 60000);
  if (minutesBrutes < 0) minutesBrutes = 0;
  
  var minutesFermees = 0;
  var cursor = new Date(tsStart);
  
  while (cursor.getTime() < tsEnd) {
    var key = formatDateKey(cursor);
    var niv = mapCal[key];
    if (niv === undefined) niv = 0;
    
    var h = cursor.getHours();
    var m = cursor.getMinutes();
    var day = cursor.getDay();
    var timeDecimal = h + (m / 60);
    var ouvert = false;

    // 1. SHIFT MATIN (6h - 13h) : Codes 1, 2, 3, 4 (Ajout du 3 !)
    if ((niv === 1 || niv === 2 || niv === 3 || niv === 4) && day !== 0 && timeDecimal >= 6 && timeDecimal < 13) {
      ouvert = true;
    }

    // 2. SHIFT APREM : Codes 2, 3 (Ajout du 3 !)
    if (niv === 2 || niv === 3) {
      if (day === 6 && timeDecimal >= 13 && timeDecimal < 19) { // Samedi 19h
        ouvert = true;
      } else if (day !== 0 && day !== 6 && timeDecimal >= 13 && timeDecimal < 20) { // Semaine 20h
        ouvert = true;
      }
    }
    
    // 3. SHIFT NUIT (Soirée : 20h - 24h) : Codes 3, 4
    if (niv === 3 || niv === 4) {
      if (day === 0 && timeDecimal >= 22) { // Dimanche 22h
        ouvert = true;
      } else if (day !== 0 && timeDecimal >= 20) { // Semaine 20h
        ouvert = true;
      }
    }
    
    // 4. SHIFT NUIT (Matinée : 0h - 6h) : Dépend de la veille
    if (timeDecimal < 6) {
      var hier = new Date(cursor.getTime() - 86400000);
      var keyHier = formatDateKey(hier);
      var nivHier = mapCal[keyHier];
      if (nivHier === undefined) nivHier = 0;
      
      var dayHier = hier.getDay();
      if (nivHier === 3 || nivHier === 4) {
        if (dayHier === 0 && timeDecimal < 5) { // Fin nuit Dimanche à 5h
          ouvert = true;
        } else if (dayHier !== 0 && timeDecimal < 3) { // Fin nuit Semaine à 3h
          ouvert = true;
        }
      }
    }

    // Si ce n'est pas une minute d'ouverture, on la compte en fermeture
    if (!ouvert) {
      minutesFermees++;
    }
    cursor.setTime(cursor.getTime() + 60000); 
  }

  var minutesOuvertes = minutesBrutes - minutesFermees;

  return {
    brutes: minutesBrutes,
    fermees: minutesFermees,
    ouvertes: minutesOuvertes
  };
}

function combineDateTime(dateVal, timeVal) {
  if (!dateVal) return null;
  var d = new Date(dateVal);
  if (isNaN(d.getTime())) return null;
  d.setHours(0,0,0,0);
  
  if (timeVal instanceof Date) {
    d.setHours(timeVal.getHours(), timeVal.getMinutes(), 0);
  } else if (typeof timeVal === "string" && timeVal.trim() !== "") {
    var tp = timeVal.split(':');
    if (tp.length >= 2) d.setHours(parseInt(tp[0],10), parseInt(tp[1],10), 0);
  } else if (typeof timeVal === "number") {
    var totalMinutes = Math.round(timeVal * 24 * 60);
    d.setHours(Math.floor(totalMinutes / 60), totalMinutes % 60, 0);
  }
  return d;
}

function formatDateKey(dateObj) {
  if (!dateObj) return null;
  return dateObj.getFullYear() + "-" + (dateObj.getMonth() + 1) + "-" + dateObj.getDate();
}



 // ==============================================================================
// [BLOC] : LECTURE DE L'ONGLET KPI POUR L'AFFICHAGE DASHBOARD (AVEC HISTORIQUE)
// ==============================================================================
// ==============================================================================
// BLOC INTEGRAL : EXTRACTION ET CALCUL AGREGÉ DES STATISTIQUES (TAUX & MOYENNE)
// ==============================================================================
function obtenirStatsLeadTimeKPI() {
  try {
    var idParametres = "1O2QXw20vCDygOLSr-qpOaevhdXCFWXEr7_MXmr00XUI"; 
    var ssParam = SpreadsheetApp.openById(idParametres);
    var sheetKpi = ssParam.getSheetByName("KPI");
    if (!sheetKpi) return null;

    var data = sheetKpi.getDataRange().getValues();

    // Outil de calcul du numéro de semaine ISO
    var getNumSemaine = function(d) {
      var date = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
      var jour = date.getUTCDay() || 7;
      date.setUTCDate(date.getUTCDate() + 4 - jour);
      var debutAnnee = new Date(Date.UTC(date.getUTCFullYear(),0,1));
      return Math.ceil((((date - debutAnnee) / 86400000) + 1)/7);
    };

    var statsBrutes = { jour: {}, semaine: {}, mois: {}, annee: {} };

    for (var i = 1; i < data.length; i++) {
      var dateFin = data[i][3]; // Colonne D : Fin de déchargement
      var statut = String(data[i][7]);  // Colonne H : Statut (CONFORME...)
      
      // Sécurisation de la lecture de la durée en colonne G (Index 6)
      // Gère les nombres purs et nettoie les textes à virgule si besoin (ex: "5,3 h")
      var valBruteG = data[i][6];
      var dureeOuvrableHeures = 0;
      if (typeof valBruteG === "number") {
        dureeOuvrableHeures = valBruteG;
      } else if (valBruteG) {
        dureeOuvrableHeures = parseFloat(String(valBruteG).replace(',', '.')) || 0;
      }

      if (dateFin instanceof Date) {
        var y = dateFin.getFullYear();
        var m = dateFin.getMonth() + 1; 
        var d = dateFin.getDate();
        var s = getNumSemaine(dateFin);

        // Clés de tri temporelles
        var keyJour = y + "-" + ("0"+m).slice(-2) + "-" + ("0"+d).slice(-2);
        var keySemaine = y + "-S" + ("0"+s).slice(-2);
        var keyMois = y + "-" + ("0"+m).slice(-2);
        var keyAnnee = y.toString();

        var estDansLesTemps = (statut.indexOf("CONFORME") !== -1) ? 1 : 0;

        // Fonction interne d'accumulation de données
        var addStat = function(obj, key) {
          if(!obj[key]) obj[key] = { total: 0, conforme: 0, sommeDureesAccumulees: 0, cle: key };
          obj[key].total++;
          obj[key].conforme += estDansLesTemps;
          obj[key].sommeDureesAccumulees += dureeOuvrableHeures; 
        };

        addStat(statsBrutes.jour, keyJour);
        addStat(statsBrutes.semaine, keySemaine);
        addStat(statsBrutes.mois, keyMois);
        addStat(statsBrutes.annee, keyAnnee);
      }
    }

    // Transformation des dictionnaires en tableaux triés pour l'affichage HTML
    var formaterEtTrier = function(objDico) {
      var tableau = Object.keys(objDico).map(function(k) {
        var pct = objDico[k].total > 0 ? Math.round((objDico[k].conforme / objDico[k].total) * 100) : 0;
        var moyenneDureeArrondie = objDico[k].total > 0 ? Math.round((objDico[k].sommeDureesAccumulees / objDico[k].total) * 10) / 10 : 0;
        
        return { 
          cle: k, 
          total: objDico[k].total, 
          conforme: objDico[k].conforme, 
          pct: pct, 
          moy: moyenneDureeArrondie 
        };
      });
      
      // Tri du plus récent au plus ancien
      tableau.sort(function(a, b) { return a.cle < b.cle ? 1 : -1; });
      return tableau;
    };

    return {
      jour: formaterEtTrier(statsBrutes.jour),
      semaine: formaterEtTrier(statsBrutes.semaine),
      mois: formaterEtTrier(statsBrutes.mois),
      annee: formaterEtTrier(statsBrutes.annee)
    };

  } catch (e) { 
    // En cas de bug, on log l'erreur exacte dans la console Apps Script pour débugger au besoin
    console.error("Erreur obtenirStatsLeadTimeKPI : " + e.toString());
    return null; 
  }
}