// ==============================================================================
// FICHIER : LogiqueDonnees.gs 
// Moteur principal de calcul et de mise en cache
// ==============================================================================


const INDEX_QTY_AVIS = 2;



// ==============================================================================
// [BLOC 2] : LECTURE DES GOOGLE SHEETS
// ==============================================================================
function calculMoteurBackground() {
  var classeurPipeline = SpreadsheetApp.openById(ID_SHEET_PIPELINE);
  var tableauResteAFaire = classeurPipeline.getSheetByName(ONGLET_RESTE_A_FAIRE).getDataRange().getValues();
  var tableauAvisCt = classeurPipeline.getSheetByName(ONGLET_AVIS_CT).getDataRange().getValues();
  var tableauPquu = classeurPipeline.getSheetByName(ONGLET_PQUU).getDataRange().getValues();
  var classeurFollow = SpreadsheetApp.openById(ID_SHEET_FOLLOW);
  var tableauFollow = classeurFollow.getSheetByName(ONGLET_FOLLOW).getDataRange().getValues();

  var donneesPerf = classeurPipeline.getSheetByName(ONGLET_1B_PERF).getDataRange().getValues();
  var classeurParam = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);

  var feuilleSuivi = classeurParam.getSheetByName(ONGLET_SUIVI_CONTAINERS);
  var donneesSuivi = feuilleSuivi ? feuilleSuivi.getDataRange().getValues() : [];
  var dictSuivi = {};

  for (var s = 1; s < donneesSuivi.length; s++) {
    var ctnTrack = String(donneesSuivi[s][0]).trim().toUpperCase();
    if (ctnTrack) dictSuivi[ctnTrack] = { ligne: s + 1, debut: donneesSuivi[s][1], fin: donneesSuivi[s][2] };
  }
  // 🔴 NOUVEAU : CHARGEMENT DU SUIVI CDK LIVE
  // ==============================================================================
  // [CORRECTION BUG MULTI-LIGNES] ACCROCHAGE ET CUMUL DU SUIVI CDK PAR SKU
  // ==============================================================================
  var feuilleCdk = classeurParam.getSheetByName("SUIVI_CDK_LIVE");
  var donneesCdk = feuilleCdk ? feuilleCdk.getDataRange().getValues() : [];
  var dictCdkLive = {};
  var dictCdkSkuLive = {};

  var totalPalettesSansPlace = 0;
  for (var d = 1; d < donneesCdk.length; d++) {
    var ctnCdk = String(donneesCdk[d][0]).trim().toUpperCase(); // Colonne A (CONTAINER)
    var skuCdk = String(donneesCdk[d][1]).trim().replace(/^0+/, '');              // Colonne B (SKU)
    var qteCdk = parseInt(donneesCdk[d][4], 10) || 0;           // Colonne E (QUANTITE COLIS CDK)
    var badgeCdk = String(donneesCdk[d][7]).trim();             // Colonne H (CARACTÉRISTIQUE)

    if (ctnCdk !== "" && badgeCdk !== "") {
      dictCdkLive[ctnCdk] = badgeCdk;
    }
    if (ctnCdk !== "" && skuCdk !== "" && qteCdk > 0) {
      var cleUniqueCtnSku = ctnCdk + "_" + skuCdk;
      dictCdkSkuLive[cleUniqueCtnSku] = (dictCdkSkuLive[cleUniqueCtnSku] || 0) + qteCdk;
    }

    // 🚨 Cumul des palettes sans place trouvées en colonne M (index 12)
    if (donneesCdk[d][12]) {
      var statutGravi = String(donneesCdk[d][12]).trim();
      if (statutGravi.indexOf("PAL SANS PLACE") !== -1) {
        var extractionChiffre = statutGravi.match(/\d+/);
        if (extractionChiffre) totalPalettesSansPlace += parseInt(extractionChiffre[0], 10);
      }
    }
  }

  // ==============================================================================
  // [BLOC 3] : CALCUL DES PERFORMANCES (SHIFTS & LIVE)
  // ==============================================================================
  var feuilleHisto = classeurParam.getSheetByName(ONGLET_HISTO_SHIFTS);
  var donneesHisto = feuilleHisto ? feuilleHisto.getDataRange().getValues() : [];

  var cumulActuelJaguar = 0;
  for (var p = 1; p < donneesPerf.length; p++) {
    var zone = String(donneesPerf[p][0]).toUpperCase();
    if (zone.indexOf("RECEPTION") !== -1) cumulActuelJaguar += parseFloat(donneesPerf[p][2]) || 0;
  }

  var historiqueShifts = [];
  var dernierCumulAujourdhui = 0;
  var netAvantMinuit = 0;
  var cumulGlobalA23h59 = 0;

  var maintenant = new Date();
  var aujourdhuiStr = maintenant.toDateString();
  var heureActuelle = maintenant.getHours();

  var dateHier = new Date();
  dateHier.setDate(dateHier.getDate() - 1);
  var dateHierStr = dateHier.toDateString();

  for (var h = donneesHisto.length - 1; h >= 1; h--) {
    var row = donneesHisto[h];
    var dateHisto = new Date(row[0]);
    var nomShiftComplet = String(row[1]);

    if (nomShiftComplet.indexOf("23h59") !== -1) {
      if (dateHisto.toDateString() === dateHierStr) {
        netAvantMinuit = parseFloat(row[2]) || 0;
        cumulGlobalA23h59 = parseFloat(row[3]) || 0;
      }
      break;
    }
  }

  var shiftsTrouves = 0;
  for (var h = donneesHisto.length - 1; h >= 1; h--) {
    var row = donneesHisto[h];
    var nomShiftComplet = String(row[1]);

    if (nomShiftComplet.indexOf("23h59") === -1 && shiftsTrouves < 2) {
      var parts = nomShiftComplet.split(" ");
      historiqueShifts.unshift({ nom: parts[0] + " " + parts[1], colis: row[2] });
      shiftsTrouves++;
    }
  }

  if (donneesHisto.length > 1) {
    var lastRow = donneesHisto[donneesHisto.length - 1];
    var dateLast = new Date(lastRow[0]);
    if (dateLast.toDateString() === aujourdhuiStr) {
      dernierCumulAujourdhui = parseFloat(lastRow[3]) || 0;
    }
  }

  var liveNet = (heureActuelle < 6) ? (cumulActuelJaguar + netAvantMinuit) : (cumulActuelJaguar - dernierCumulAujourdhui);
  if (liveNet < 0) liveNet = cumulActuelJaguar;
  var vraiCumulDeLaJournee = Number(cumulActuelJaguar) + Number(netAvantMinuit);

  var nomLive = "🌕 NUIT ";
  if (heureActuelle >= 6 && heureActuelle < 13) nomLive = "🌅 MATIN ";
  else if (heureActuelle >= 13 && heureActuelle < 20) nomLive = "☀️ APRÈS-MIDI ";
  // ==============================================================================
  // [BLOC SERVEUR N°12-A] : RÉCUPÉRATION DES PERMANENTS DU SHIFT EN COURS
  // ==============================================================================
  var dateCiblePermanents = new Date(maintenant.getTime());
  var typeShiftPourPermanents = "NUIT";

  // Alignement sur tes règles d'heures strictes (6h-12h59 / 13h-19h59 / 20h-5h59)
  if (heureActuelle >= 6 && heureActuelle < 13) {
    typeShiftPourPermanents = "MATIN";
  } else if (heureActuelle >= 13 && heureActuelle < 20) {
    typeShiftPourPermanents = "AM";
  } else if (heureActuelle < 6) {
    // Si on est entre 00h00 et 05h59, le shift NUIT appartient à la ligne de la veille
    dateCiblePermanents.setDate(dateCiblePermanents.getDate() - 1);
  }

  var feuillePermanents = classeurParam.getSheetByName("PERMANENTS");
  var nomPermanentActivite = "-";
  var nomPermanentTechnique = "-";

  if (feuillePermanents) {
    var donneesPermanents = feuillePermanents.getDataRange().getValues();

    // Fonction locale rapide pour formater proprement la comparaison de date
    var normaliserDateCible = function (dateBrute) {
      if (!(dateBrute instanceof Date)) dateBrute = new Date(dateBrute);
      if (isNaN(dateBrute.getTime())) return "";
      return dateBrute.getFullYear() + "-" + ("0" + (dateBrute.getMonth() + 1)).slice(-2) + "-" + ("0" + dateBrute.getDate()).slice(-2);
    };

    var cleDateCible = normaliserDateCible(dateCiblePermanents);

    // Sélection des colonnes cibles d'après la structure de ton onglet PERMANENTS
    var colIndexActivite = 1; // Par défaut colonne B (Matin)
    var colIndexTechnique = 2; // Par défaut colonne C (Matin)

    if (typeShiftPourPermanents === "AM") {
      colIndexActivite = 3;  // Colonne D (Après-midi)
      colIndexTechnique = 4; // Colonne E (Après-midi)
    } else if (typeShiftPourPermanents === "NUIT") {
      colIndexActivite = 5;  // Colonne F (Nuit)
      colIndexTechnique = 6; // Colonne G (Nuit)
    }

    // Parcours de l'onglet PERMANENTS pour trouver la bonne journée
    for (var idxLigne = 1; idxLigne < donneesPermanents.length; idxLigne++) {
      var dateCellule = donneesPermanents[idxLigne][0];
      if (dateCellule && normaliserDateCible(dateCellule) === cleDateCible) {
        nomPermanentActivite = String(donneesPermanents[idxLigne][colIndexActivite]).trim().toUpperCase();
        nomPermanentTechnique = String(donneesPermanents[idxLigne][colIndexTechnique]).trim().toUpperCase();
        break;
      }
    }
  }
  var performancesDashboard = {
    historique: historiqueShifts,
    live: { nom: nomLive, colis: liveNet },
    cumulJour: vraiCumulDeLaJournee
  };

  // ==============================================================================
  // MODIFICATION [BLOC N°3] : CONVERSION PQUU EN DICTIONNAIRE MULTI-VARIANTE
  // Fix : Utilisation d'une clé combinée (SKU + Variante en Col B) pour ne plus écraser
  // ==============================================================================
  var dictPquu = {};
  var indexColVariantePquu = 1; // Correspond à la colonne B

  for (var k = 1; k < tableauPquu.length; k++) {
    var skuPquu = String(tableauPquu[k][0]).trim();
    var variantePquu = String(tableauPquu[k][indexColVariantePquu]).trim();
    var poidsBrut = String(tableauPquu[k][4]).replace(',', '.');
    var poidsEnKg = (parseFloat(poidsBrut) / 1000).toFixed(2);
    var longueur = String(tableauPquu[k][5]).trim();
    var largeur = String(tableauPquu[k][6]).trim();
    var hauteur = String(tableauPquu[k][7]).trim();

    if (skuPquu !== "") {
      var cleUniquePquu = skuPquu + "_" + variantePquu;
      dictPquu[cleUniquePquu] = {
        poids: !isNaN(poidsEnKg) ? poidsEnKg + " kg" : "? kg",
        mesures: (longueur && longueur !== "0") ? longueur + "x" + largeur + "x" + hauteur : "Non renseigné"
      };
    }
  }

  // ==============================================================================
  // [BLOC 4] : NOUVEAU SYSTÈME DE DÉTECTION DE MAJ (LA FEINTE) ET DICTIONNAIRES
  // On ignore les dates crades. On compare l'activité avec la mémoire du script.
  // ==============================================================================

  // 1. Calcul de l'empreinte actuelle (Somme QTY_ATTENDUE + QTY_RECUE)
  var empreinteActiviteActuelle = 0;
  for (var r = 1; r < tableauResteAFaire.length; r++) {
    empreinteActiviteActuelle += (parseFloat(tableauResteAFaire[r][2]) || 0);
    empreinteActiviteActuelle += (parseFloat(tableauResteAFaire[r][3]) || 0);
  }

  // 2. Appel de la mémoire persistante du script
  var memoire = PropertiesService.getScriptProperties();
  var ancienneEmpreinte = parseFloat(memoire.getProperty('MEMOIRE_EMPREINTE_ACTIVITE')) || 0;
  var ancienneHeureMaj = memoire.getProperty('MEMOIRE_HEURE_MAJ') || "--/-- --:--";

  var heureDerniereMajPipeline = ancienneHeureMaj;

  // 3. Comparaison : Est-ce que le tableau a bougé depuis le dernier passage ?
  if (empreinteActiviteActuelle !== ancienneEmpreinte) {
    var dateMtn = new Date();
    heureDerniereMajPipeline = ("0" + dateMtn.getDate()).slice(-2) + "/" +
      ("0" + (dateMtn.getMonth() + 1)).slice(-2) + " " +
      ("0" + dateMtn.getHours()).slice(-2) + ":" +
      ("0" + dateMtn.getMinutes()).slice(-2);

    // On sauvegarde la nouvelle empreinte et la nouvelle heure en mémoire
    memoire.setProperty('MEMOIRE_EMPREINTE_ACTIVITE', empreinteActiviteActuelle.toString());
    memoire.setProperty('MEMOIRE_HEURE_MAJ', heureDerniereMajPipeline);
  }

  // 4. NETTOYAGE ET PRÉPARATION DES DICTIONNAIRES STATUTS (L'ancien code date est supprimé)
  var dictStatutCtn = {};
  var dictAvis = {};

  var donneesPackingListFull = obtenirDictionnairePackingList();
  var dictPackingList = donneesPackingListFull.skus;
  var dictCtnPackingList = donneesPackingListFull.containers;

  for (var i = 1; i < tableauResteAFaire.length; i++) {
    var idCtn = String(tableauResteAFaire[i][0]).trim().toUpperCase();
    var stat = String(tableauResteAFaire[i][5]).trim().toUpperCase();

    // On stocke juste les statuts, on s'en fout de la date (colonne G) maintenant !
    if ((stat === "ACTIVE" || stat === "RELEASED") && idCtn !== "" && idCtn !== "SINGLE") {
      if (!dictStatutCtn[idCtn]) dictStatutCtn[idCtn] = { statut: stat, majPipeline: "" };
      if (stat === "ACTIVE") dictStatutCtn[idCtn].statut = "ACTIVE";
    }
  }
  // ------------------------------------------------------------------------------
  // 5. LA SÉCURITÉ CRITIQUE (POUR SAUVER LES HEURES DE FIN !)
  // On force les containers commencés mais non finis à rester en mémoire
  // ------------------------------------------------------------------------------
  for (var ctnTrack in dictSuivi) {
    if (!dictSuivi[ctnTrack].fin) {
      if (!dictStatutCtn[ctnTrack]) dictStatutCtn[ctnTrack] = { statut: "ACTIVE", majPipeline: "" };
    }
  }

  // 6. Constitution du dictionnaire Follow

  var dictFollow = {};
  for (var j = 1; j < tableauFollow.length; j++) {
    var row = tableauFollow[j];
    var ctn = String(row[0]).trim().toUpperCase();
    if (ctn !== "") dictFollow[ctn] = { dateRdv: row[4], heureRdv: row[5], porte: String(row[12]).trim(), dateArrivee: row[13], heureArrivee: row[14] };
  }

  // ==============================================================================
  // [BLOC 5] : FUSION MASTER SUR BASE AVIS_CT
  // ==============================================================================
  var conteneursDict = {};

  for (var l = 1; l < tableauAvisCt.length; l++) {
    var skuAvis = String(tableauAvisCt[l][0]).trim();
    var qtyAvisExpected = parseFloat(tableauAvisCt[l][INDEX_QTY_AVIS]) || 0;
    var varianteAvis = String(tableauAvisCt[l][4]).trim();
    var typeAvis = String(tableauAvisCt[l][5]).trim().toUpperCase();
    var idCtnAvis = String(tableauAvisCt[l][6]).trim().toUpperCase();

    if (idCtnAvis !== "" && skuAvis !== "") {
      dictAvis[idCtnAvis + "_" + skuAvis] = { variante: varianteAvis, type: typeAvis };
    }

    if (idCtnAvis !== "" && skuAvis !== "" && dictStatutCtn[idCtnAvis]) {
      if (!conteneursDict[idCtnAvis]) {
        conteneursDict[idCtnAvis] = {
          nomConteneur: idCtnAvis, statut: dictStatutCtn[idCtnAvis].statut, majPipeline: dictStatutCtn[idCtnAvis].majPipeline,
          listeSKUs: {}, totalColisAttendus: 0, totalColisRecus: 0, nbRobot: 0, nbSemiAuto: 0
        };
      }

      // ==============================================================================
      // MODIFICATION [BLOC N°4] : RÉCUPÉRATION PQUU LORS DU PREMIER PASSAGE (AVIS)
      // Fix : Interrogation par clé combinée SKU + Variante
      // ==============================================================================
      var donnéesPquu = dictPquu[skuAvis + "_" + varianteAvis] || dictPquu[skuAvis + "_"] || { poids: "? kg", mesures: "Non renseigné" };
      var infosSpecifiques = dictPackingList[skuAvis] || { ppcc: "?", secteur: "", isLL: false };

      if (!conteneursDict[idCtnAvis].listeSKUs[skuAvis]) {
        conteneursDict[idCtnAvis].listeSKUs[skuAvis] = {
          sku: skuAvis,
          qtyAttendue: qtyAvisExpected,
          qtyRecue: qtyAvisExpected,
          variante: varianteAvis,
          type: typeAvis === "RAPIDPALL" ? "🤖 Robot" : "👷 Semi-Auto",
          poids: donnéesPquu.poids, mesures: donnéesPquu.mesures,
          ppcc: infosSpecifiques.ppcc, secteur: infosSpecifiques.secteur, isLL: infosSpecifiques.isLL
        };
      } else {
        conteneursDict[idCtnAvis].listeSKUs[skuAvis].qtyAttendue += qtyAvisExpected;
        conteneursDict[idCtnAvis].listeSKUs[skuAvis].qtyRecue += qtyAvisExpected;
      }
    }
  }

  for (var i = 1; i < tableauResteAFaire.length; i++) {
    var idCtnRaf = String(tableauResteAFaire[i][0]).trim().toUpperCase();
    var skuIdRaf = String(tableauResteAFaire[i][1]).trim();
    var qtyAttendueRaf = parseFloat(tableauResteAFaire[i][2]) || 0;
    var resteAFaireRaf = parseFloat(tableauResteAFaire[i][4]) || 0;

    if (conteneursDict[idCtnRaf]) {
      if (conteneursDict[idCtnRaf].listeSKUs[skuIdRaf]) {
        var skuObj = conteneursDict[idCtnRaf].listeSKUs[skuIdRaf];
        if (qtyAttendueRaf > skuObj.qtyAttendue) {
          skuObj.qtyAttendue = qtyAttendueRaf;
        }
        skuObj.qtyRecue = skuObj.qtyAttendue - resteAFaireRaf;
        if (skuObj.qtyRecue < 0) skuObj.qtyRecue = 0;
      }
      else if (skuIdRaf !== "") {
        var infosAvis = dictAvis[idCtnRaf + "_" + skuIdRaf] || { variante: "INCONNU", type: "INCONNU" };

        // ==============================================================================
        // MODIFICATION [BLOC N°5] : RÉCUPÉRATION PQUU DE SECOURS (RAF) VIA LA VARIANTE
        // Fix : Interrogation par clé combinée SKU + Variante
        // ==============================================================================
        var donnéesPquu2 = dictPquu[skuIdRaf + "_" + infosAvis.variante] || dictPquu[skuIdRaf + "_"] || { poids: "? kg", mesures: "Non renseigné" };
        var infosSpeDico = dictPackingList[skuIdRaf] || { ppcc: "?", secteur: "", isLL: false };

        var calculRecu = qtyAttendueRaf - resteAFaireRaf;
        conteneursDict[idCtnRaf].listeSKUs[skuIdRaf] = {
          sku: skuIdRaf,
          qtyAttendue: qtyAttendueRaf,
          qtyRecue: calculRecu < 0 ? 0 : calculRecu,
          variante: infosAvis.variante,
          type: infosAvis.type.includes("RAPIDPALL") ? "🤖 Robot" : "👷 Semi-Auto",
          poids: donnéesPquu2.poids, mesures: donnéesPquu2.mesures,
          ppcc: infosSpeDico.ppcc, secteur: infosSpeDico.secteur, isLL: infosSpeDico.isLL
        };
      }
    }
  }

  // ================================================================================================================================
  // [BLOC 6] : CLASSIFICATION DES CONTAINERS (EN COURS, ARRIVES, ATTENTE) + Gestion Porte inconnue(si admin saisie pas la porte)
  // ================================================================================================================================
  var conteneursEnCours = {}, conteneursArrives = {}, conteneursEnAttente = {};
  var maintenantTs = new Date().getTime();
  var aujourdhuiTs = new Date(); aujourdhuiTs.setHours(0, 0, 0, 0);
  var listePortesQuai = ['25', '27', '28', '30', '32'];

  for (var ctnId in conteneursDict) {
    var ctn = conteneursDict[ctnId];
    var followData = dictFollow[ctnId] || { porte: "", dateRdv: null, heureRdv: null, dateArrivee: null, heureArrivee: null };
    var tsArrivee = convertirEnTimestamp(followData.dateArrivee, followData.heureArrivee);
    var tsRdv = convertirEnTimestamp(followData.dateRdv, followData.heureRdv);
    var tsMajPipeline = convertirEnTimestamp(ctn.majPipeline, "");

    var ageMajJours = (tsMajPipeline !== Infinity) ? (maintenantTs - tsMajPipeline) / (1000 * 3600 * 24) : 0;
    var tsRef = (tsArrivee !== Infinity) ? tsArrivee : tsRdv;
    var ageRdvJours = (tsRef !== Infinity) ? (maintenantTs - tsRef) / (1000 * 3600 * 24) : 0;

    // 🛡️ BOUCLIER ANTI-ERREUR DE SAISIE :
    // Si le container est ACTIVE dans le pipeline ou possède un début réel enregistré dans le suivi,
    // on ignore la barrière des 14 jours. On ne filtre que les vieux RDV obsolètes non commencés.
    var estUnContainerActifSysteme = (ctn.statut === "ACTIVE") || (dictSuivi[ctnId] && dictSuivi[ctnId].debut);

    if (!estUnContainerActifSysteme) {
      if (ageMajJours > 14 || ageRdvJours > 14) continue;
    }

    var cibleDictionnaire = null, labelStatut = "", texteDateSub = "", colorDateSub = "gris", alerte20h = false, timestampDeTri = 0;
    var porteClean = followData.porte.replace('.', '').trim();

    if (ctn.statut === "ACTIVE" || (ctn.statut === "RELEASED" && listePortesQuai.indexOf(porteClean) !== -1)) {
      cibleDictionnaire = conteneursEnCours;
      labelStatut = (ctn.statut === "ACTIVE") ? "EN COURS" : "À QUAI";
    } else if (ctn.statut === "RELEASED") {
      if (followData.porte !== "") { cibleDictionnaire = conteneursArrives; labelStatut = "ARRIVÉ"; }
      else {
        var datePureRdv = new Date(tsRdv); datePureRdv.setHours(0, 0, 0, 0);
        if (tsRdv !== Infinity && datePureRdv.getTime() <= aujourdhuiTs.getTime()) { cibleDictionnaire = conteneursEnAttente; labelStatut = "EN ATTENTE"; }
      }
    }

    if (labelStatut === "EN COURS" || labelStatut === "À QUAI" || labelStatut === "ARRIVÉ") {
      if (tsArrivee !== Infinity) {
        texteDateSub = "Arrivée: " + formaterDateMoisHeure(tsArrivee); timestampDeTri = tsArrivee;
        colorDateSub = (tsArrivee < aujourdhuiTs.getTime()) ? "rouge" : "bleu";
        if ((maintenantTs - tsArrivee) > (20 * 60 * 60 * 1000)) alerte20h = true;
      }
    } else if (labelStatut === "EN ATTENTE") {
      if (tsRdv !== Infinity) { texteDateSub = "RDV: " + formaterDateMoisHeure(tsRdv); timestampDeTri = tsRdv; colorDateSub = "gris"; }
    }

    if (cibleDictionnaire) {
      ctn.porte = porteClean || "-"; ctn.statut = labelStatut; ctn.texteDate = texteDateSub; ctn.couleurDate = colorDateSub;
      ctn.depasse20h = alerte20h; ctn.tsTri = timestampDeTri; ctn.heureDebutAffichee = ""; ctn.heureFinAffichee = "";

      for (var sku in ctn.listeSKUs) {
        var sData = ctn.listeSKUs[sku];
        ctn.totalColisAttendus += sData.qtyAttendue;
        ctn.totalColisRecus += sData.qtyRecue;
        if (sData.type.includes("Robot")) ctn.nbRobot += sData.qtyAttendue; else ctn.nbSemiAuto += sData.qtyAttendue;
      }
      cibleDictionnaire[ctnId] = ctn;
    }
  }

  // ==============================================================================
  // [BLOC 7] : MODULE TRACKING (HEURES DEBUT / FIN REELS & ÉCRITURE SHEET)
  // ==============================================================================
  var sauvegardeNecessaire = false;
  var maintenantDate = new Date();

  for (var cleCtn in conteneursEnCours) {
    var leCtn = conteneursEnCours[cleCtn];
    var dataSuivi = dictSuivi[cleCtn];

    if (leCtn.totalColisRecus > 0) {
      if (!dataSuivi || !dataSuivi.debut) {
        leCtn.nouveauDebut = maintenantDate; leCtn.heureDebutAffichee = formaterJusteHeure(maintenantDate); sauvegardeNecessaire = true;
      } else { leCtn.heureDebutAffichee = formaterJusteHeure(new Date(dataSuivi.debut)); }
    }

    if (leCtn.totalColisAttendus > 0 && leCtn.totalColisRecus >= leCtn.totalColisAttendus) {
      if (dataSuivi && !dataSuivi.fin) {
        leCtn.nouvelleFin = maintenantDate; leCtn.heureFinAffichee = formaterJusteHeure(maintenantDate); sauvegardeNecessaire = true;
      } else if (dataSuivi && dataSuivi.fin) { leCtn.heureFinAffichee = formaterJusteHeure(new Date(dataSuivi.fin)); }
    }
  }

  if (sauvegardeNecessaire && feuilleSuivi) {
    for (var cleCtn2 in conteneursEnCours) {
      var leCtn2 = conteneursEnCours[cleCtn2];
      var dataSuivi2 = dictSuivi[cleCtn2];

      var totalQualifie = leCtn2.nbRobot + leCtn2.nbSemiAuto;
      var texteRsa = "MIXTE";
      if (totalQualifie > 0) {
        var ratioRobot = leCtn2.nbRobot / totalQualifie;
        if (ratioRobot === 1) texteRsa = "R";
        else if (ratioRobot >= 0.75) texteRsa = "R/sa";
        else if (ratioRobot > 0.25) texteRsa = "R/SA";
        else if (ratioRobot > 0) texteRsa = "SA/r";
        else texteRsa = "SA";
      }

      if (leCtn2.nouveauDebut && !dataSuivi2) {
        feuilleSuivi.appendRow([leCtn2.nomConteneur, leCtn2.nouveauDebut, "", leCtn2.totalColisAttendus, leCtn2.porte, texteRsa]);
      }
      else if (leCtn2.nouveauDebut && dataSuivi2) {
        feuilleSuivi.getRange(dataSuivi2.ligne, 2).setValue(leCtn2.nouveauDebut);
        feuilleSuivi.getRange(dataSuivi2.ligne, 6).setValue(texteRsa);
      }

      if (leCtn2.nouvelleFin && dataSuivi2) {
        feuilleSuivi.getRange(dataSuivi2.ligne, 3).setValue(leCtn2.nouvelleFin);
      }
    }
  }

  // ==============================================================================
  // [BLOC 8] : FORMATAGE DES OBJETS POUR LE DASHBOARD (FRONTEND)
  // ==============================================================================

  function formaterEtTrierListe(dictionnaireCible, activerTri, dictCdkLive, dictCdkSkuLive) {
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

      var alertesTextes = [];
      var packListDuCtn = dictCtnPackingList[ctn.nomConteneur];
      if (packListDuCtn) {
        for (var skuPL in packListDuCtn) {
          var qtyAttenduePL = packListDuCtn[skuPL];
          var skuDansJaguar = ctn.listeSKUs[skuPL];

          // On récupère les infos de la Packing List pour ce SKU (avec sécurité s'il n'existe pas)
          var infoSkuPL = dictPackingList[skuPL] || { ppcc: 0, secteur: "", isLL: false, isNonMeca: false };

          if (!skuDansJaguar) {
            // 🛑 CORRECTION ALERTES : Si le SKU est Non Méca (Col S = OUI)
            if (infoSkuPL.isNonMeca) {
              alertesTextes.push("⚠️SKU NON MECA " + skuPL + ", " + qtyAttenduePL + " Colis à sortir en rejet Boom");
            } else {
              alertesTextes.push("sku " + skuPL + " manquant " + qtyAttenduePL + " colis");
            }

            ctn.listeSKUs[skuPL] = {
              sku: skuPL,
              qtyAttendue: qtyAttenduePL,
              qtyRecue: 0,
              variante: infoSkuPL.isNonMeca ? "⚠️ NON MÉCA (REJET)" : "⚠️ MANQUANT",
              type: "❌ ERREUR DIQ",
              poids: "? kg", mesures: "Non renseigné",
              ppcc: infoSkuPL.ppcc,
              secteur: infoSkuPL.secteur,
              isLL: infoSkuPL.isLL
            };
          } else if (skuDansJaguar.qtyAttendue < qtyAttenduePL) {
            var diff = qtyAttenduePL - skuDansJaguar.qtyAttendue;

            // 🛑 CORRECTION ALERTES : Idem si c'est un écart partiel de quantité sur un SKU Non Méca
            if (infoSkuPL.isNonMeca) {
              alertesTextes.push("/!\\ sku " + skuPL + ", " + diff + " colis Non méca : à sortir en rejet Boom");
            } else {
              alertesTextes.push("sku " + skuPL + " manquant " + diff + " colis");
            }
          }
        }
      }

      ctn.alerteFluxRaw = alertesTextes.length > 0 ? alertesTextes.join(" | ") : "";

      var sumSTD = 0;
      var sumROUV = 0;
      var sumLL = 0;
      var totalColisPourMoyenne = 0;
      var sommePPCCPonderee = 0;
      var palettesEstimeesSTD = 0;

      var tranchesPoids = {
        "lvl1": { count: 0, text: "🏋️", max: 12 }, "lvl2": { count: 0, text: "🏋️🏋️", max: 15 },
        "lvl3": { count: 0, text: "🏋️🏋️🏋️", max: 17 }, "lvl4": { count: 0, text: "🏋️🏋️🏋️🏋️", max: 20 },
        "lvl5": { count: 0, text: "🏋️🏋️🏋️🏋️🏋️", max: 24 }, "lvl6": { count: 0, text: "🏋️🏋️🏋️🏋️🏋️🏋️", max: 999 }
      };

      for (var sku in ctn.listeSKUs) {
        var pVal = parseFloat(ctn.listeSKUs[sku].poids);
        var q = ctn.listeSKUs[sku].qtyAttendue;
        var ppccVal = parseFloat(ctn.listeSKUs[sku].ppcc) || 0;
        // 🔴 CORRECTION ICI : Association directe sur l'objet réel sans passer par une variable fantôme
        ctn.listeSKUs[sku].qteCdk = dictCdkSkuLive[ctn.nomConteneur + "_" + sku] || 0;
        if (ctn.listeSKUs[sku].secteur === "76") {
          sumSTD += q;
          if (ppccVal > 0) palettesEstimeesSTD += (q / ppccVal);
        }
        if (ctn.listeSKUs[sku].secteur === "96") sumROUV += q;
        if (ctn.listeSKUs[sku].isLL) sumLL += q;

        if (ppccVal > 0) {
          sommePPCCPonderee += (ppccVal * q);
          totalColisPourMoyenne += q;
        }

        if (!isNaN(pVal)) {
          if (pVal < 12) tranchesPoids.lvl1.count += q; else if (pVal < 15) tranchesPoids.lvl2.count += q;
          else if (pVal < 17) tranchesPoids.lvl3.count += q; else if (pVal < 20) tranchesPoids.lvl4.count += q;
          else if (pVal < 24) tranchesPoids.lvl5.count += q; else tranchesPoids.lvl6.count += q;
        }
        // On récupère les colis CDK pour ce couple Container + SKU précis
        skuObj.qteCdk = dictCdkSkuLive[ctn.nomConteneur + "_" + sku] || 0;


      }


      var ppccMoyen = "?";
      if (totalColisPourMoyenne > 0) {
        ppccMoyen = Math.round(sommePPCCPonderee / totalColisPourMoyenne);
      }

      var badgesSecteur = [];
      if (sumSTD > 0) {
        var textePalettes = palettesEstimeesSTD > 0 ? " (~" + Math.ceil(palettesEstimeesSTD) + " pal)" : "";
        badgesSecteur.push("STD: " + sumSTD + textePalettes);
      }
      if (sumROUV > 0) badgesSecteur.push("ROUV: " + sumROUV);
      if (sumLL > 0) badgesSecteur.push("LL: " + sumLL);

      // 🔴 NOUVEAU : RECUPERATION DU BADGE CDK POUR CE CONTENEUR

      var texteCdkHtml = "";
      var texteCdkPrint = "";
      if (dictCdkLive[ctn.nomConteneur]) {
        texteCdkHtml = "<span style='color:#0284c7; font-weight:900;'>" + dictCdkLive[ctn.nomConteneur] + "</span>";
        texteCdkPrint = dictCdkLive[ctn.nomConteneur];
      }

      // ==============================================================================
      // VERSION 1 : AFFICHAGE COMPACT POUR LES CARTES DES QUAIS (Haut de page)
      // ==============================================================================
      var nbSkusDifferents = Object.keys(ctn.listeSKUs).length;
      var infosExtra = "";
      if (badgesSecteur.length > 0) infosExtra += " &nbsp;|&nbsp; ⚠️ " + badgesSecteur.join(" / ");
      var affichageCdkCarte = texteCdkHtml ? " <br>" + texteCdkHtml : "";


      // Ajout du badge CDK à la fin
      ctn.caracteristiques = texteRsa + " &nbsp;|&nbsp; 🏷️ SKU: x" + nbSkusDifferents + infosExtra + " &nbsp;|&nbsp; 🧱 PPCC: " + ppccMoyen + affichageCdkCarte;

      // ==============================================================================
      // VERSION 2 : AFFICHAGE GRILLE POUR LE TABLEAU (Bas de page)
      // ==============================================================================
      var stylePpcc = (ppccMoyen !== "?" && ppccMoyen <= 10) ? "font-size: 22px; font-weight: 900; color: var(--orange-flash);" : "";

      // On passe à 5 colonnes pour insérer le CDK proprement
      var htmlGrille = `<div style="display: grid; grid-template-columns: 150px 110px 110px 220px; gap: 60px; align-items: center; text-align: center; white-space: nowrap;">`;
      htmlGrille += `<span>${texteRsa}</span>`;
      htmlGrille += `<span>🏷️ SKU: x${nbSkusDifferents}</span>`;
      htmlGrille += `<span style="${stylePpcc}">🧱 PPCC: ${ppccMoyen}</span>`;
      htmlGrille += `<span>${texteCdkHtml}</span>`; // Injection de la caractéristique CDK

      if (badgesSecteur.length > 0) {
        htmlGrille += `<span>⚠️ ` + badgesSecteur.join(" / ") + `</span>`;
      } else {
        htmlGrille += `<span></span>`;
      }
      htmlGrille += `</div>`;

      ctn.caracteristiquesTableau = htmlGrille;

      // ==============================================================================
      // VERSION 3 : GRILLE ALIGNÉE ET SANS "|" POUR L'IMPRESSION PAPIER
      // ==============================================================================
      var htmlGrillePrint = `<div style="display: grid; grid-template-columns: 80px 80px 80px 90px 140px; align-items: center; text-align: left; white-space: nowrap;">`;

      htmlGrillePrint += `<span>${texteRsa}</span>`;
      htmlGrillePrint += `<span>🏷️ SKU: x${nbSkusDifferents}</span>`;
      htmlGrillePrint += `<span>🧱 PPCC: ${ppccMoyen}</span>`;
      htmlGrillePrint += `<span style="color:#0284c7; font-weight:bold;">${texteCdkPrint}</span>`; // CDK sur l'impression

      if (badgesSecteur.length > 0) {
        htmlGrillePrint += `<span>⚠️ ` + badgesSecteur.join(" / ") + `</span>`;
      } else {
        htmlGrillePrint += `<span></span>`;
      }
      htmlGrillePrint += `</div>`;

      ctn.caracteristiquesPrint = htmlGrillePrint;





      // --- Suite de ton code normal ---
      ctn.detailsSKU = Object.values(ctn.listeSKUs);

      var repartitionDisplay = [];
      if (tranchesPoids.lvl1.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl1.count, icon: tranchesPoids.lvl1.text });
      if (tranchesPoids.lvl2.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl2.count, icon: tranchesPoids.lvl2.text });
      if (tranchesPoids.lvl3.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl3.count, icon: tranchesPoids.lvl3.text });
      if (tranchesPoids.lvl4.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl4.count, icon: tranchesPoids.lvl4.text });
      if (tranchesPoids.lvl5.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl5.count, icon: tranchesPoids.lvl5.text });
      if (tranchesPoids.lvl6.count > 0) repartitionDisplay.push({ qty: tranchesPoids.lvl6.count, icon: tranchesPoids.lvl6.text });

      ctn.tranchesPoids = repartitionDisplay; liste.push(ctn);
    }

    if (activerTri) liste.sort(function (a, b) { return a.tsTri - b.tsTri; });
    return liste;
  }


  // ==============================================================================
  // [MODIFICATION BLOC 9] : SAUVEGARDE EN CACHE AVEC LE LIEN DU DICTIONNAIRE GLOBAL
  // ==============================================================================

  // 🚧 Lecture de la mémoire pour savoir quelles portes sont HS
  var memoireDocks = PropertiesService.getScriptProperties();
  var etatsPortesHS = {
    "25": memoireDocks.getProperty("PORTE_25_HS") === "OUI",
    "27": memoireDocks.getProperty("PORTE_27_HS") === "OUI",
    "28": memoireDocks.getProperty("PORTE_28_HS") === "OUI",
    "30": memoireDocks.getProperty("PORTE_30_HS") === "OUI",
    "32": memoireDocks.getProperty("PORTE_32_HS") === "OUI"
  };
  // 📦 [STEP 1] Lecture de l'état de remplissage de la zone ALL
  var memoireAll = PropertiesService.getScriptProperties();
  var statsAll = {
    occupe: parseInt(memoireAll.getProperty("ALL_PLACES_OCCUPEES")) || 0,
    total: parseInt(memoireAll.getProperty("ALL_PLACES_TOTALES")) || 0
  };

  var resultatFinal = {
    fluxEnCours: formaterEtTrierListe(conteneursEnCours, false, dictCdkLive, dictCdkSkuLive),
    fluxArrives: formaterEtTrierListe(conteneursArrives, true, dictCdkLive, dictCdkSkuLive),
    fluxEnAttente: formaterEtTrierListe(conteneursEnAttente, true, dictCdkLive, dictCdkSkuLive),
    horodatagePipeline: heureDerniereMajPipeline,
    performances: performancesDashboard,
    dictionnaireAssociations: calculerDictionnaryAssociations(),
    // 🚨 Envoi du nombre total de palettes bloquées au tableau de bord Web
    totalPalettesSansPlace: totalPalettesSansPlace,
    etatsPortesHS: etatsPortesHS,
    // 📦 Transmission des statistiques au Front-End
    statsAll: statsAll,
    // 🚧 On joint le détail cellule par cellule des gravitaires
    listeDetailsGravitaires: JSON.parse(memoireDocks.getProperty("CACHE_DETAILS_GRAVITAIRES") || "[]")
  };
  resultatFinal = injecterIndicateursRecordBattu(resultatFinal);
  var jsonStr = JSON.stringify(resultatFinal);
  var cache = CacheService.getScriptCache();
  var chunkSize = 40000;
  var totalChunks = Math.ceil(jsonStr.length / chunkSize);

  cache.put('MOTEUR_CHUNKS_V3', totalChunks.toString(), 21600);

  for (var c = 0; c < totalChunks; c++) { cache.put('MOTEUR_DATA_V3_' + c, jsonStr.substring(c * chunkSize, (c + 1) * chunkSize), 21600); }

  return resultatFinal;
}

// ==============================================================================
// [BLOC 10] : GESTION DES APPELS ET TRIGGERS
// ==============================================================================
function obtenirDonneesRoadbook() {
  var cache = CacheService.getScriptCache();
  var chunks = cache.get('MOTEUR_CHUNKS_V3');

  if (!chunks) return calculMoteurBackground();

  var jsonStr = "";
  for (var i = 0; i < parseInt(chunks); i++) {
    var chunk = cache.get('MOTEUR_DATA_V3_' + i);
    if (!chunk) return calculMoteurBackground();
    jsonStr += chunk;
  }
  return JSON.parse(jsonStr);
}

function activerMoteurRapide() {
  var nomFonction = "calculMoteurBackground";
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === nomFonction) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger(nomFonction).timeBased().everyMinutes(5).create();
  calculMoteurBackground();
}


// ==============================================================================
// [BLOC 11] :🚧 FONCTION INTERACTIVE : BASCULER UNE PORTE EN MODE HS / MAINTENANCE
// ==============================================================================

function basculerPorteMaintenance(porteId) {
  var memoire = PropertiesService.getScriptProperties();
  var cle = "PORTE_" + porteId + "_HS";
  var etatActuel = memoire.getProperty(cle);
  memoire.setProperty(cle, etatActuel === "OUI" ? "NON" : "OUI");

  // ⚡ On reconstruit et on renvoie immédiatement le tableau propre au site Web
  return {
    "25": memoire.getProperty("PORTE_25_HS") === "OUI",
    "27": memoire.getProperty("PORTE_27_HS") === "OUI",
    "28": memoire.getProperty("PORTE_28_HS") === "OUI",
    "30": memoire.getProperty("PORTE_30_HS") === "OUI",
    "32": memoire.getProperty("PORTE_32_HS") === "OUI"
  };
}