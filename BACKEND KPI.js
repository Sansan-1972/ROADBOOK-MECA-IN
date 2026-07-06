// ==============================================================================
// FICHIER : Backend KPI.gs 
// THÈME : CALCUL ET EXTRACTION DES MÉTRIQUES POUR LE DASHBOARD (KPI + GRAPHIQUES)
// ==============================================================================

// ==============================================================================
// [BLOC 1] : FONCTION POUR LES CARTES KPI (Haut de page)
// Calcule les Totaux, Moyennes et Records avec prise en compte de l'historique
// ==============================================================================
function obtenirDonneesKpi() {
  var metriques = {
    totalColis: 0, nbShiftsTotal: 0, moyenneShift: 0,
    recordShift: { valeur: 0, date: "" }, recordJour: { valeur: 0, date: "" }, recordSemaine: { valeur: 0, date: "" },
    
    totalContainers: 0, nbJoursCtn: 0, moyenneJourCtn: 0,
    recordShiftCtn: { valeur: 0, date: "--" }, recordJourCtn: { valeur: 0, date: "" }, recordSemaineCtn: { valeur: 0, date: "" }
  };

  try {
    var classeurParam = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
    var feuilleHisto = classeurParam.getSheetByName(ONGLET_HISTO_SHIFTS); 
    
    if (feuilleHisto) {
      var donneesHisto = feuilleHisto.getDataRange().getValues();
      
      var dicoJoursColis = {}; var dicoSemainesColis = {};
      var dicoJoursCtn = {};   var dicoSemainesCtn = {};
      
      for (var i = 1; i < donneesHisto.length; i++) {
        // --- LECTURE DES NOUVEAUX SHIFTS ---
        var dateLigne = donneesHisto[i][0];   // Colonne A : Date
        var colisShift = parseFloat(donneesHisto[i][2]) || 0; // Colonne C : Colis
        var ctnShift = parseFloat(donneesHisto[i][4]) || 0;   // Colonne E : Containers 
        
        // --- LECTURE DE L'HISTORIQUE ---
        var dateHistoStr = donneesHisto[i][7]; // Colonne H : Date texte 
        var ctnHistoJour = parseFloat(donneesHisto[i][8]) || 0; // Colonne I : Nb CTN
        
        // ==========================================
        // TRAITEMENT DES NOUVEAUX SHIFTS (A, C, E)
        // ==========================================
        if (dateLigne) {
          var dateObj = null;
          if (dateLigne instanceof Date) { dateObj = dateLigne; } 
          else if (typeof dateLigne === "string" && dateLigne !== "") {
            var parts = dateLigne.split(" "); var dateParts = parts[0].split("/");
            if (dateParts.length === 3) dateObj = new Date(dateParts[2], dateParts[1] - 1, dateParts[0]);
          }
          
          if (dateObj && !isNaN(dateObj.getTime())) {
            var jourStr = ("0" + dateObj.getDate()).slice(-2) + "/" + ("0" + (dateObj.getMonth() + 1)).slice(-2) + "/" + dateObj.getFullYear();
            var d = new Date(Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()));
            d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay()||7));
            var yearStart = new Date(Date.UTC(d.getUTCFullYear(),0,1));
            var weekNo = Math.ceil((((d - yearStart) / 86400000) + 1)/7);
            var semaineStr = "S" + ("0" + weekNo).slice(-2) + " " + d.getUTCFullYear();

            // Agrégation COLIS
            if (colisShift > 0) {
              metriques.totalColis += colisShift; metriques.nbShiftsTotal++;
              if (colisShift > metriques.recordShift.valeur) { metriques.recordShift.valeur = colisShift; metriques.recordShift.date = jourStr; }
              if (!dicoJoursColis[jourStr]) dicoJoursColis[jourStr] = 0; dicoJoursColis[jourStr] += colisShift;
              if (!dicoSemainesColis[semaineStr]) dicoSemainesColis[semaineStr] = 0; dicoSemainesColis[semaineStr] += colisShift;
            }

            // Agrégation CONTAINERS (Nouveau)
            if (ctnShift > 0) {
              metriques.totalContainers += ctnShift; 
              if (ctnShift > metriques.recordShiftCtn.valeur) { metriques.recordShiftCtn.valeur = ctnShift; metriques.recordShiftCtn.date = jourStr; }
              if (!dicoJoursCtn[jourStr]) dicoJoursCtn[jourStr] = 0; dicoJoursCtn[jourStr] += ctnShift;
              if (!dicoSemainesCtn[semaineStr]) dicoSemainesCtn[semaineStr] = 0; dicoSemainesCtn[semaineStr] += ctnShift;
            }
          }
        }
        
        // ==========================================
        // TRAITEMENT DE L'HISTORIQUE JOURNALIER (H et I)
        // ==========================================
        if (dateHistoStr && ctnHistoJour > 0) {
           var dateHistoObj = null;
           if (dateHistoStr instanceof Date) { dateHistoObj = dateHistoStr; }
           else {
             var chaineH = String(dateHistoStr).toLowerCase().trim();
             var moisFr = { "janvier":0, "février":1, "fevrier":1, "mars":2, "avril":3, "mai":4, "juin":5, "juillet":6, "août":7, "aout":7, "septembre":8, "octobre":9, "novembre":10, "décembre":11, "decembre":11 };
             var partsH = chaineH.split(" ");
             if (partsH.length >= 4) {
               var jh = parseInt(partsH[1], 10); var mh = moisFr[partsH[2]]; var ah = parseInt(partsH[3], 10);
               if (!isNaN(jh) && mh !== undefined && !isNaN(ah)) dateHistoObj = new Date(ah, mh, jh);
             } else if (chaineH.indexOf("/") !== -1) {
               var testS = chaineH.split("/");
               if (testS.length === 3) dateHistoObj = new Date(testS[2], testS[1] - 1, testS[0]);
             }
           }
           
           if (dateHistoObj && !isNaN(dateHistoObj.getTime())) {
             var jourStrH = ("0" + dateHistoObj.getDate()).slice(-2) + "/" + ("0" + (dateHistoObj.getMonth() + 1)).slice(-2) + "/" + dateHistoObj.getFullYear();
             var dH = new Date(Date.UTC(dateHistoObj.getFullYear(), dateHistoObj.getMonth(), dateHistoObj.getDate()));
             dH.setUTCDate(dH.getUTCDate() + 4 - (dH.getUTCDay()||7));
             var yStartH = new Date(Date.UTC(dH.getUTCFullYear(),0,1));
             var wNoH = Math.ceil((((dH - yStartH) / 86400000) + 1)/7);
             var semStrH = "S" + ("0" + wNoH).slice(-2) + " " + dH.getUTCFullYear();
             
             metriques.totalContainers += ctnHistoJour; 
             if (!dicoJoursCtn[jourStrH]) dicoJoursCtn[jourStrH] = 0; dicoJoursCtn[jourStrH] += ctnHistoJour;
             if (!dicoSemainesCtn[semStrH]) dicoSemainesCtn[semStrH] = 0; dicoSemainesCtn[semStrH] += ctnHistoJour;
           }
        }
      }
      
      // ==========================================
      // CONSOLIDATION COLIS
      // ==========================================
      for (var jc in dicoJoursColis) { if (dicoJoursColis[jc] > metriques.recordJour.valeur) { metriques.recordJour.valeur = dicoJoursColis[jc]; metriques.recordJour.date = jc; } }
      for (var sc in dicoSemainesColis) { if (dicoSemainesColis[sc] > metriques.recordSemaine.valeur) { metriques.recordSemaine.valeur = dicoSemainesColis[sc]; metriques.recordSemaine.date = sc; } }
      if (metriques.nbShiftsTotal > 0) metriques.moyenneShift = Math.round(metriques.totalColis / metriques.nbShiftsTotal);

      // ==========================================
      // CONSOLIDATION CONTAINERS (AVEC MOYENNE PAR JOUR)
      // ==========================================
      for (var jct in dicoJoursCtn) { if (dicoJoursCtn[jct] > metriques.recordJourCtn.valeur) { metriques.recordJourCtn.valeur = dicoJoursCtn[jct]; metriques.recordJourCtn.date = jct; } }
      for (var sct in dicoSemainesCtn) { if (dicoSemainesCtn[sct] > metriques.recordSemaineCtn.valeur) { metriques.recordSemaineCtn.valeur = dicoSemainesCtn[sct]; metriques.recordSemaineCtn.date = sct; } }
      
      // La moyenne par jour est calculée en divisant le total par le nombre de jours travaillés enregistrés
      metriques.nbJoursCtn = Object.keys(dicoJoursCtn).length;
      if (metriques.nbJoursCtn > 0) metriques.moyenneJourCtn = (metriques.totalContainers / metriques.nbJoursCtn).toFixed(1); 
      
    }
  } catch (erreur) { console.error("Erreur KPI : " + erreur.message); }

  return metriques;
}

// ==============================================================================
// [BLOC 2] : EXTRACTION ET AGRÉGATION DES DONNÉES POUR LE GRAPHIQUE (CHART.JS)
// Trie les colis par Jour, par Semaine et par Mois
// ==============================================================================
function obtenirDonneesGraphiqueColis() {
  var classeurParam = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
  var feuilleHisto = classeurParam.getSheetByName(ONGLET_HISTO_SHIFTS);
  
  if (!feuilleHisto) {
    return { erreur: "L'onglet " + ONGLET_HISTO_SHIFTS + " est introuvable." };
  }

  var donneesHisto = feuilleHisto.getDataRange().getValues();

  // Dictionnaires pour stocker les totaux
  var agregatJour = {};
  var agregatSemaine = {};
  var agregatMois = {};

  for (var i = 1; i < donneesHisto.length; i++) {
    var dateLigne = donneesHisto[i][0]; // Colonne A (Date)
    var nbColis = parseFloat(donneesHisto[i][2]) || 0; // Colonne C (Colis)

    var dateObj = null;
    if (dateLigne instanceof Date) {
      dateObj = dateLigne;
    } else if (typeof dateLigne === "string" && dateLigne !== "") {
      var parts = dateLigne.split(" ");
      var dateParts = parts[0].split("/");
      if (dateParts.length === 3) {
        dateObj = new Date(dateParts[2], dateParts[1] - 1, dateParts[0]);
      }
    }

    if (dateObj && !isNaN(dateObj.getTime()) && nbColis > 0) {
      var annee = dateObj.getFullYear();
      var mois = ("0" + (dateObj.getMonth() + 1)).slice(-2);
      var jour = ("0" + dateObj.getDate()).slice(-2);
      
      // Calcul du numéro de semaine ISO
      var d = new Date(Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()));
      d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay()||7));
      var yearStart = new Date(Date.UTC(d.getUTCFullYear(),0,1));
      var weekNo = Math.ceil((((d - yearStart) / 86400000) + 1)/7);
      
      var cleJour = annee + "-" + mois + "-" + jour; // ex: 2026-06-28
      var cleSemaine = d.getUTCFullYear() + "-S" + ("0" + weekNo).slice(-2); // ex: 2026-S26
      var cleMois = annee + "-" + mois;              // ex: 2026-06

      // Sommes cumulées
      agregatJour[cleJour] = (agregatJour[cleJour] || 0) + nbColis;
      agregatSemaine[cleSemaine] = (agregatSemaine[cleSemaine] || 0) + nbColis;
      agregatMois[cleMois] = (agregatMois[cleMois] || 0) + nbColis;
    }
  }

  // Renvoie les données prêtes pour le JS du Front-End
  return {
    parJour: formaterPourGraphique(agregatJour),
    parSemaine: formaterPourGraphique(agregatSemaine),
    parMois: formaterPourGraphique(agregatMois)
  };
}

// ==============================================================================
// [BLOC 3] : UTILITAIRE POUR TRIER LES DONNÉES DU GRAPHIQUE
// ==============================================================================
function formaterPourGraphique(dictionnaireBrut) {
  var clesTriees = Object.keys(dictionnaireBrut).sort(); // Tri chronologique
  var labels = [];
  var valeurs = [];
  
  clesTriees.forEach(function(cle) {
    labels.push(cle);
    valeurs.push(dictionnaireBrut[cle]);
  });
  
  return { labels: labels, valeurs: valeurs };
}
// Changement de vue au clic sur les boutons Jour / Semaine / Mois
      function changerVueGraphique(nouvelleVue) {
        if (!donneesGlobalesHisto) return; 
        vueActuelle = nouvelleVue;
        
        document.getElementById('btn-jour').classList.remove('actif');
        document.getElementById('btn-semaine').classList.remove('actif');
        document.getElementById('btn-mois').classList.remove('actif');
        
        if (nouvelleVue === 'parJour') document.getElementById('btn-jour').classList.add('actif');
        if (nouvelleVue === 'parSemaine') document.getElementById('btn-semaine').classList.add('actif');
        if (nouvelleVue === 'parMois') document.getElementById('btn-mois').classList.add('actif');
        
        afficherGraphique(vueActuelle);
      }
