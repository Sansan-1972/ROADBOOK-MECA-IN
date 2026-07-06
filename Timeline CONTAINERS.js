// ==============================================================================
// FICHIER : TimeLine.gs
// ==============================================================================

function obtenirDonneesChronologie(joursAObserver) {
  var limiteJours = joursAObserver || 5; 
  var classeurData = SpreadsheetApp.openById(ID_SHEET_PARAMETRES); 
  var feuilleSuivi = classeurData.getSheetByName("SUIVI_CONTAINERS");
  
  if (!feuilleSuivi) return [{ erreur: "L'onglet SUIVI_CONTAINERS est introuvable." }];
  
  var donnees = feuilleSuivi.getDataRange().getValues();
  var fluxNettoyes = [];
  
  var maintenant = new Date();
  var timestampLimite = maintenant.getTime() - (limiteJours * 24 * 60 * 60 * 1000);
  
  for (var i = donnees.length - 1; i >= 1; i--) {
    var ligne = donnees[i];
    var container = String(ligne[0]).trim();
    
    if (!container || container.toUpperCase() === "CONTAINER") continue;
    
    var objDebut = extracteurDateInfaillible(ligne[1]);
    if (!objDebut) continue; 
    if (objDebut.getTime() < timestampLimite) continue; 
    
    var objFin = extracteurDateInfaillible(ligne[2]);
    var statut = "Terminé";
    
    if (!objFin) {
      statut = "En Cours";
      objFin = new Date(); 
    }
    
    var porteNettoyee = String(ligne[4]).toUpperCase().replace(/[^0-9]/g, "");
    var nbColis = String(ligne[3]).trim() || "0";
    
    // NOUVEAUTÉ : On récupère l'info Robot / SA dans la colonne F (index 5)
    var typeFlux = String(ligne[5]).trim() || ""; 

    var jourDebutUTC = Date.UTC(objDebut.getFullYear(), objDebut.getMonth(), objDebut.getDate());
    var jourFinUTC = Date.UTC(objFin.getFullYear(), objFin.getMonth(), objFin.getDate());
    var ecartJours = Math.round((jourFinUTC - jourDebutUTC) / (1000 * 60 * 60 * 24));
    
    if (ecartJours < 0 || (ecartJours === 0 && objFin.getTime() < objDebut.getTime())) {
      ecartJours = 0;
      objFin = new Date(objDebut.getTime() + 30 * 60000);
    }
    
    if (ecartJours === 0) {
      var cleISO = objDebut.getFullYear() + "-" + String(objDebut.getMonth() + 1).padStart(2, '0') + "-" + String(objDebut.getDate()).padStart(2, '0');
      fluxNettoyes.push({
        container: container,
        porte: porteNettoyee,
        nbColis: nbColis,
        typeFlux: typeFlux, // Envoyé au HTML
        statut: statut,
        dateCleISO: cleISO,
        heureDebutDecimale: objDebut.getHours() + (objDebut.getMinutes() / 60),
        heureFinDecimale: objFin.getHours() + (objFin.getMinutes() / 60)
      });
    } else {
      for (var j = 0; j <= ecartJours; j++) {
        var dateSegment = new Date(jourDebutUTC + (j * 24 * 60 * 60 * 1000));
        var cleISO = dateSegment.getUTCFullYear() + "-" + String(dateSegment.getUTCMonth() + 1).padStart(2, '0') + "-" + String(dateSegment.getUTCDate()).padStart(2, '0');
        
        var hDebut = 0; var hFin = 24;  
        if (j === 0) hDebut = objDebut.getHours() + (objDebut.getMinutes() / 60);
        if (j === ecartJours) {
          hFin = objFin.getHours() + (objFin.getMinutes() / 60);
          if (hFin === 0) continue; 
        }
        
        fluxNettoyes.push({
          container: container,
          porte: porteNettoyee,
          nbColis: nbColis,
          typeFlux: typeFlux, // Envoyé au HTML
          statut: statut,
          dateCleISO: cleISO,
          heureDebutDecimale: hDebut,
          heureFinDecimale: hFin
        });
      }
    }
  }
  return fluxNettoyes;
}

function extracteurDateInfaillible(valeur) {
  if (!valeur || valeur === "") return null;
  if (valeur instanceof Date && !isNaN(valeur.getTime())) return valeur;
  var chaine = String(valeur).trim();
  var parties = chaine.split(/[\sTàa]+/); 
  var blocDate = parties[0].match(/\d+/g);
  if (!blocDate || blocDate.length < 2) return null;
  var jour = parseInt(blocDate[0], 10);
  var mois = parseInt(blocDate[1], 10) - 1; 
  var annee = new Date().getFullYear();     
  if (blocDate.length >= 3) {
    annee = parseInt(blocDate[2], 10);
    if (annee < 100) annee += 2000; 
  }
  var heures = 0; var minutes = 0;
  if (parties.length > 1) {
    var blocHeure = parties[1].match(/\d+/g);
    if (blocHeure) {
      heures = parseInt(blocHeure[0], 10) || 0;
      minutes = blocHeure.length > 1 ? parseInt(blocHeure[1], 10) : 0;
    }
  }
  return new Date(annee, mois, jour, heures, minutes, 0);
}