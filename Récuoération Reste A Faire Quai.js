// ==============================================================================
// THÈME : CALCUL DES FLUX, CORRECTION DES PORTES ET HORODATAGE DE QUAI
// Fichier : Récupération Rest a faire quai.gs
// ==============================================================================

/**
 * Fonction ultra-robuste pour transformer les dates/heures (françaises ou Google) en Timestamp
 */
function convertirEnTimestamp(valeurDate, valeurHeure) {
  try {
    var dateObj = new Date();
    var dateTrouvee = false;

    // 1. Analyse de la Date
    if (valeurDate instanceof Date) {
      dateObj = new Date(valeurDate.getTime());
      dateTrouvee = true;
    } else if (typeof valeurDate === "string" && valeurDate.trim() !== "") {
      var cleanDate = valeurDate.split(" ")[0]; 
      var dp = cleanDate.split(/[/\-]/);
      if (dp.length >= 2) {
        var jour = parseInt(dp[0], 10);
        var mois = parseInt(dp[1], 10) - 1;
        var annee = dp.length >= 3 ? parseInt(dp[2], 10) : new Date().getFullYear();
        if (annee < 100) annee += 2000;
        dateObj = new Date(annee, mois, jour);
        dateTrouvee = true;
      }
    }

    if (!dateTrouvee) return Infinity;

    dateObj.setHours(0, 0, 0, 0); // On remet à minuit par précaution

    // 2. Analyse de l'Heure
    if (valeurHeure instanceof Date) {
      dateObj.setHours(valeurHeure.getHours(), valeurHeure.getMinutes(), 0);
    } else if (typeof valeurHeure === "string" && valeurHeure.trim() !== "") {
      var tp = valeurHeure.split(':');
      if (tp.length >= 2) dateObj.setHours(parseInt(tp[0], 10), parseInt(tp[1], 10), 0);
    } else if (typeof valeurHeure === "number") {
       var minutesTotales = Math.round(valeurHeure * 24 * 60);
       dateObj.setHours(Math.floor(minutesTotales / 60), minutesTotales % 60, 0);
    }

    return dateObj.getTime();
  } catch(e) {
    return Infinity;
  }
}

/**
 * Formate un timestamp pour l'affichage (ex: "25/06 14:30")
 */
function formaterDateMoisHeure(ts) {
  if (ts === Infinity || isNaN(ts) || ts === 0) return "--/-- --:--";
  var d = new Date(ts);
  var jour = ("0" + d.getDate()).slice(-2);
  var mois = ("0" + (d.getMonth() + 1)).slice(-2);
  var h = ("0" + d.getHours()).slice(-2);
  var m = ("0" + d.getMinutes()).slice(-2);
  return jour + "/" + mois + " " + h + ":" + m;
}

function obtenirDonneesRoadbook_OLD() {
  var classeurPipeline = SpreadsheetApp.openById(ID_SHEET_PIPELINE);
  var tableauResteAFaire = classeurPipeline.getSheetByName(ONGLET_RESTE_A_FAIRE).getDataRange().getValues();
  var tableauAvisCt = classeurPipeline.getSheetByName(ONGLET_AVIS_CT).getDataRange().getValues();
  var tableauPquu = classeurPipeline.getSheetByName(ONGLET_PQUU).getDataRange().getValues();
  
  var classeurFollow = SpreadsheetApp.openById(ID_SHEET_FOLLOW);
  var tableauFollow = classeurFollow.getSheetByName(ONGLET_FOLLOW).getDataRange().getValues();

  var heureDerniereMajPipeline = "-";
  var maintenantTs = new Date().getTime();
  var aujourdhuiTs = new Date();
  aujourdhuiTs.setHours(0, 0, 0, 0); // Pour le seuil < J (Rouge) vs Aujourd'hui (Bleu)

  // DICTIONNAIRE FOLLOW (CORRECTION PORTE + DATES)
  var dictFollow = {};
  for (var j = 1; j < tableauFollow.length; j++) {
    var row = tableauFollow[j];
    var ctn = String(row[0]).trim().toUpperCase();
    if (ctn !== "") {
      // Les index exacts d'après vos colonnes de A à O (0 à 14) :
      // Index 4 = Date RDV | Index 5 = Heure RDV | Index 12 = Porte | Index 13 = Date Arrivée | Index 14 = Heure Arrivée
      dictFollow[ctn] = {
        dateRdv: row[4],
        heureRdv: row[5],
        porte: String(row[12]).trim(), // CORRIGÉ
        dateArrivee: row[13],
        heureArrivee: row[14]
      };
    }
  }

  // DICTIONNAIRE PQUU (Poids et Mesures)
  var dictPquu = {};
  var indexColVariantePquu = 1; // <--- METS 1 POUR COLONNE B, 2 POUR COLONNE C, 3 POUR COLONNE D, etc.
  for (var k = 1; k < tableauPquu.length; k++) {
    var skuPquu = String(tableauPquu[k][0]).trim();
    var variantePquu = String(tableauPquu[k][indexColVariantePquu]).trim(); // Extraction de la variante spécifique
    var poidsBrut = String(tableauPquu[k][4]).replace(',', '.');
    var poidsBrut = String(tableauPquu[k][4]).replace(',', '.'); 
    var poidsEnKg = (parseFloat(poidsBrut) / 1000).toFixed(2); 
    var longueur = String(tableauPquu[k][5]).trim();
    var largeur = String(tableauPquu[k][6]).trim();
    var hauteur = String(tableauPquu[k][7]).trim();
    
    if (skuPquu !== "") {
      // Clé unique qui associe le SKU à sa variante pour l'unicité
      var cleUniquePquu = skuPquu + "_" + variantePquu;
      
      dictPquu[cleUniquePquu] = {
        poids: !isNaN(poidsEnKg) ? poidsEnKg + " kg" : "? kg",
        mesures: (longueur && longueur !== "0") ? longueur + "x" + largeur + "x" + hauteur : "Non renseigné"
      };
    }
  }
  

  var dictAvis = {};
  for (var l = 1; l < tableauAvisCt.length; l++) {
    var skuAvis = String(tableauAvisCt[l][0]).trim();
    var varianteAvis = String(tableauAvisCt[l][4]).trim();
    var typeAvis = String(tableauAvisCt[l][5]).trim().toUpperCase();
    var conteneurAvis = String(tableauAvisCt[l][6]).trim().toUpperCase();
    if (conteneurAvis !== "" && skuAvis !== "") {
      dictAvis[conteneurAvis + "_" + skuAvis] = { variante: varianteAvis, type: typeAvis };
    }
  }

  var conteneursEnCours = {};
  var conteneursArrives = {};
  var conteneursEnAttente = {};

  for (var i = 1; i < tableauResteAFaire.length; i++) {
    var ligneActuelle = tableauResteAFaire[i];
    var idConteneur = String(ligneActuelle[0]).trim().toUpperCase(); 
    var skuId = String(ligneActuelle[1]).trim();
    var qtyAttendue = parseFloat(ligneActuelle[2]) || 0;
    var qtyRecue = parseFloat(ligneActuelle[3]) || 0;
    var statut = String(ligneActuelle[5]).trim().toUpperCase();
    
    if (statut === "ACTIVE" && ligneActuelle[6]) heureDerniereMajPipeline = String(ligneActuelle[6]).trim();
    
    if ((statut === "ACTIVE" || statut === "RELEASED") && idConteneur !== "" && idConteneur !== "SINGLE") {
      
      var followData = dictFollow[idConteneur] || { porte: "", dateRdv: null, heureRdv: null, dateArrivee: null, heureArrivee: null };
      var cibleDictionnaire = null;
      var labelStatut = "";
      
      // Variables pour la ligne de sous-titre de Date
      var texteDateSub = "";
      var colorDateSub = "gris";
      var alerte20h = false;
      var timestampDeTri = 0;

      var tsArrivee = convertirEnTimestamp(followData.dateArrivee, followData.heureArrivee);
      var tsRdv = convertirEnTimestamp(followData.dateRdv, followData.heureRdv);

      // Logique de dispatching dans les 3 catégories
      if (statut === "ACTIVE") {
        cibleDictionnaire = conteneursEnCours;
        labelStatut = "EN COURS";
      } else if (statut === "RELEASED") {
        if (followData.porte !== "") {
          cibleDictionnaire = conteneursArrives;
          labelStatut = "ARRIVÉ";
        } else {
          var datePureRdv = new Date(tsRdv);
          datePureRdv.setHours(0,0,0,0);
          if (tsRdv !== Infinity && datePureRdv.getTime() <= aujourdhuiTs.getTime()) {
            cibleDictionnaire = conteneursEnAttente;
            labelStatut = "EN ATTENTE";
          }
        }
      }

      // Construction du bloc Date/Heure sous le container
      if (labelStatut === "EN COURS" || labelStatut === "ARRIVÉ") {
        if (tsArrivee !== Infinity) {
          texteDateSub = "Arrivée: " + formaterDateMoisHeure(tsArrivee);
          timestampDeTri = tsArrivee;
          // Si arrivé avant aujourd'hui (< J) -> Rouge, sinon Bleu
          colorDateSub = (tsArrivee < aujourdhuiTs.getTime()) ? "rouge" : "bleu";
          // Si plus de 20 heures sur site -> Alerte
          if ((maintenantTs - tsArrivee) > (20 * 60 * 60 * 1000)) {
            alerte20h = true;
          }
        }
      } else if (labelStatut === "EN ATTENTE") {
        if (tsRdv !== Infinity) {
           texteDateSub = "RDV: " + formaterDateMoisHeure(tsRdv);
           timestampDeTri = tsRdv;
           colorDateSub = "gris"; // Gris sobre pour les RDV non arrivés
        }
      }

      if (cibleDictionnaire) {
        if (!cibleDictionnaire[idConteneur]) {
          cibleDictionnaire[idConteneur] = {
            nomConteneur: idConteneur,
            porte: followData.porte || "-",
            totalColisAttendus: 0,
            totalColisRecus: 0,
            statut: labelStatut,
            listeSKUs: {},
            nbRobot: 0,
            nbSemiAuto: 0,
            texteDate: texteDateSub,
            couleurDate: colorDateSub,
            depasse20h: alerte20h,
            tsTri: timestampDeTri
          };
        }
        
        var ctn = cibleDictionnaire[idConteneur];
        ctn.totalColisAttendus += qtyAttendue;
        ctn.totalColisRecus += qtyRecue;

        // ==============================================================================
        // BLOC N°2 [Récupération Rest a faire quai.gs] : INTERROGATION DU DICTIONNAIRE PQUU
        // Fix : Recherche par SKU + Variante (avec une sécurité si la variante est vide)
        // ==============================================================================
          var infosAvis = dictAvis[idConteneur + "_" + skuId] || { variante: "INCONNU", type: "INCONNU" };
        
        // On interroge avec la clé combinée. Si pas trouvé, on cherche le SKU seul (au cas où).
          var donnéesPquu = dictPquu[skuId + "_" + infosAvis.variante] || dictPquu[skuId + "_"] || { poids: "? kg", mesures: "Non renseigné" };

        if (infosAvis.type.includes("RAPIDPALL")) ctn.nbRobot += qtyAttendue;
        else ctn.nbSemiAuto += qtyAttendue;

        if (!ctn.listeSKUs[skuId]) {
          ctn.listeSKUs[skuId] = {
            sku: skuId,
            qtyAttendue: 0,
            qtyRecue: 0,
            variante: infosAvis.variante,
            type: infosAvis.type === "RAPIDPALL" ? "🤖 Robot" : "👷 Semi-Auto",
            poids: donnéesPquu.poids,
            mesures: donnéesPquu.mesures
          };
        }
        ctn.listeSKUs[skuId].qtyAttendue += qtyAttendue;
        ctn.listeSKUs[skuId].qtyRecue += qtyRecue;
      }
    }
  }

  function formaterEtTrierListe(dictionnaireCible, activerTri) {
    var liste = [];
    for (var cle in dictionnaireCible) {
      var ctn = dictionnaireCible[cle];
      var totalQualifie = ctn.nbRobot + ctn.nbSemiAuto;
      var texteRsa = "🛠️ MIXTE";
      
      if (totalQualifie > 0) {
        var ratioRobot = ctn.nbRobot / totalQualifie;
        if (ratioRobot === 1) texteRsa = "🤖 R";
        else if (ratioRobot >= 0.75) texteRsa = "🤖 R/sa";
        else if (ratioRobot > 0.25) texteRsa = "🤖👷 R/SA";
        else if (ratioRobot > 0) texteRsa = "👷 SA/r";
        else texteRsa = "👷 SA";
      }

      var nbSkusDifferents = Object.keys(ctn.listeSKUs).length;
      ctn.caracteristiques = texteRsa + " | 🏷️ x" + nbSkusDifferents;
      ctn.detailsSKU = Object.values(ctn.listeSKUs);
      liste.push(ctn);
    }

    if (activerTri) {
      liste.sort(function(a, b) { return a.tsTri - b.tsTri; }); // Trie du plus ancien au plus récent
    }
    return liste;
  }

  return {
    fluxEnCours: formaterEtTrierListe(conteneursEnCours, false),
    fluxArrives: formaterEtTrierListe(conteneursArrives, true),
    fluxEnAttente: formaterEtTrierListe(conteneursEnAttente, true),
    horodatagePipeline: heureDerniereMajPipeline
  };
}