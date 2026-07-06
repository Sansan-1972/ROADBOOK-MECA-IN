// ==============================================================================
// FICHIER : ModulePPCC.gs
// INFOS PIOCHÉES SUR IMPORT PACKING LIST : PPCC ET REJET
// ==============================================================================

function obtenirDictionnairePackingList() {
  var resultat = { skus: {}, containers: {} };
  try {
    var classeurPlanning = SpreadsheetApp.openById(ID_SHEET_PLANNING);
    var feuillePacking = classeurPlanning.getSheetByName("import packing list");
    
    if (feuillePacking) {
      var donnees = feuillePacking.getDataRange().getValues();
      
      for (var i = 1; i < donnees.length; i++) {
        var ctn = String(donnees[i][0]).trim().toUpperCase(); 
        var sku = String(donnees[i][3]).trim();               
        var nbCartons = parseFloat(donnees[i][7]) || 0;       
        var secteur = String(donnees[i][11]).trim();      
        var ppcc = parseFloat(donnees[i][12]) || 0;       
        var valeurLL = String(donnees[i][19]).trim().toUpperCase(); 
        
        var estLL = (valeurLL === "OUI" || valeurLL === "Y" || valeurLL === "YES");

        // 🛑 NOUVEAU : Lecture de la Colonne S (index 18) pour le Hors-Gabarit / Non Méca
        var valeurNonMeca = String(donnees[i][18]).trim().toUpperCase();
        var estNonMeca = (valeurNonMeca === "OUI" || valeurNonMeca === "Y" || valeurNonMeca === "YES");

        if (sku !== "") {
          // Dictionnaire global par SKU
          if (!resultat.skus[sku]) {
             resultat.skus[sku] = { ppcc: 0, secteur: "", isLL: false, isNonMeca: false };
          }
          if (secteur !== "") resultat.skus[sku].secteur = secteur;
          if (ppcc > 0) resultat.skus[sku].ppcc = ppcc;
          if (estLL) resultat.skus[sku].isLL = true;
          if (estNonMeca) resultat.skus[sku].isNonMeca = true; // Sauvegarde du statut Non Méca

          // Dictionnaire croisé par Container (pour l'alerte AS400)
          if (ctn !== "") {
             if (!resultat.containers[ctn]) resultat.containers[ctn] = {};
             if (!resultat.containers[ctn][sku]) resultat.containers[ctn][sku] = 0;
             resultat.containers[ctn][sku] += nbCartons;
          }
        }
      }
    }
  } catch (erreur) {
    console.error("Erreur lecture import packing list : " + erreur);
  }
  return resultat;
}