/* ============================================================================== */
/* [BLOC 01] : CONFIGURATION GENERALE ET DECLARATION DES CONSTANTES              */
/* ============================================================================== */

// ID des classeurs si les onglets sont dans des fichiers Google Sheets séparés. 
var ID_CLASSEUR_PIPELINE = "1yGX49JjZU28NvpMS6SsRnuYeQMLy_sV_n_dV2qOiBX0";
var ID_CLASSEUR_DASHBOARD = "";

// Noms exacts des trois onglets sources et cibles
var NOM_ONGLET_XDOCK = "XDOCK";                 // Les commandes de ton Pipeline Jaguar
var NOM_ONGLET_REFERENTIEL_CAR = "CAR XDOCK";    // Ton référentiel Destination (NUM / CAR)
var NOM_ONGLET_ARRIVAGES = "RESTE_A_FAIRE_QUAI"; // Uniquement le flux physique réel en quai
var NOM_ONGLET_SORTIE_LIVE = "SUIVI_CDK_LIVE";   // L'onglet en dur créé sur ton Dashboard

// Index des colonnes pour l'onglet "XDOCK" (Colonne A = 0, B = 1, etc.)
var COLONNE_XDOCK_CLIENT = 0;      // Colonne A (WHID/CUSTOMER)
var COLONNE_XDOCK_SKU = 4;         // Colonne E (SKU ARTICLE)
var COLONNE_XDOCK_QTE_COLIS = 6;   // Colonne G (QUANTITE DEMANDEE)
var COLONNE_XDOCK_QTE_PAL = 8;     // Colonne I (NB PALETTES)

// Index des colonnes pour l'onglet "RESTE_A_FAIRE_QUAI"
var COLONNE_ARRIVAGE_CONTAINER = 0;// Colonne A (CONTAINER_ID)
var COLONNE_ARRIVAGE_SKU = 1;      // Colonne B (SKU_ID)
var COLONNE_ARRIVAGE_RESTE = 4;    // Colonne E (RESTE_A_FAIRE)


/* ============================================================================== */
/* [BLOC 02] : LOGIQUE DE DECODAGE DU CODE TIERS CLIENT                          */
/* ============================================================================== */

function extraireNumeroClientDepuisFormatTiers(chaineTiersBrute) {
  if (!chaineTiersBrute || typeof chaineTiersBrute !== "string") {
    return null;
  }
  var motifRegulierExplicite = /DCTN#\d{3}(\d{5})\d{3}/;
  var resultatCapture = chaineTiersBrute.match(motifRegulierExplicite);
  if (resultatCapture && resultatCapture[1]) {
    return parseInt(resultatCapture[1], 10);
  }
  return null;
}


/* ============================================================================== */
/* [BLOC 03] : CHARGEMENT DU REFERENTIEL "CAR XDOCK"                             */
/* ============================================================================== */

function chargerDictionnaireReferentielDestinations() {

  var classeurCible = ID_CLASSEUR_DASHBOARD ? SpreadsheetApp.openById(ID_CLASSEUR_DASHBOARD) : SpreadsheetApp.getActiveSpreadsheet();
  var ongletReferentiel = classeurCible.getSheetByName(NOM_ONGLET_REFERENTIEL_CAR);

  if (!ongletReferentiel) {
    throw new Error("Impossible de trouver l'onglet référentiel obligatoire : " + NOM_ONGLET_REFERENTIEL_CAR);
  }

  var donneesBrutesReferentiel = ongletReferentiel.getDataRange().getValues();
  var dictionnaireDestinations = {};

  for (var indexLigne = 1; indexLigne < donneesBrutesReferentiel.length; indexLigne++) {
    var numeroClientBrut = donneesBrutesReferentiel[indexLigne][0];
    var nomClairDestinataire = donneesBrutesReferentiel[indexLigne][1];
    if (numeroClientBrut !== "") {
      var cleNumeroClient = parseInt(numeroClientBrut, 10);
      dictionnaireDestinations[cleNumeroClient] = nomClairDestinataire;
    }
  }
  return dictionnaireDestinations;
}


/* ============================================================================== */
/* [BLOC 04] : RECUPERATION DES BESOINS XDOCK (COMMANDES DU JAGUAR)              */
/* ============================================================================== */

function extraireBesoinsXdockOrganisesParSku() {

  var classeurPipeline = ID_CLASSEUR_PIPELINE ? SpreadsheetApp.openById(ID_CLASSEUR_PIPELINE) : SpreadsheetApp.getActiveSpreadsheet();
  var ongletXdock = classeurPipeline.getSheetByName(NOM_ONGLET_XDOCK);

  if (!ongletXdock) {
    throw new Error("L'onglet de commandes XDOCK est introuvable.");
  }

  var matriceDonneesXdock = ongletXdock.getDataRange().getValues();
  var cartographieBesoinsXdock = {};

  for (var ligneCourante = 1; ligneCourante < matriceDonneesXdock.length; ligneCourante++) {
    var texteClientBrut = matriceDonneesXdock[ligneCourante][COLONNE_XDOCK_CLIENT];
    var referenceSku = String(matriceDonneesXdock[ligneCourante][COLONNE_XDOCK_SKU]).trim();
    var quantiteColisCommandee = parseInt(matriceDonneesXdock[ligneCourante][COLONNE_XDOCK_QTE_COLIS], 10) || 0;
    var quantitePalettesCommandee = parseFloat(matriceDonneesXdock[ligneCourante][COLONNE_XDOCK_QTE_PAL]) || 0.0;

    var idClientDecode = extraireNumeroClientDepuisFormatTiers(texteClientBrut);

    if (!idClientDecode || referenceSku === "" || quantiteColisCommandee <= 0) {
      continue;
    }

    if (!cartographieBesoinsXdock[referenceSku]) {
      cartographieBesoinsXdock[referenceSku] = [];
    }

    cartographieBesoinsXdock[referenceSku].push({
      codeClient: idClientDecode,
      colisDemandes: quantiteColisCommandee,
      palettesDemandees: quantitePalettesCommandee,
      colisAttribuesCdk: 0
    });
  }
  return cartographieBesoinsXdock;
}


/* ============================================================================== */
/* [BLOC 05] : RECUPERATION DU STOCK REEL AU QUAI (APPLICATION WEB)               */
/* ============================================================================== */

function recupererStockPhysiqueUniquementEnQuai() {
  var classeurSourcePipeline = ID_CLASSEUR_PIPELINE ? SpreadsheetApp.openById(ID_CLASSEUR_PIPELINE) : SpreadsheetApp.getActiveSpreadsheet();
  var ongletFluxQuai = classeurSourcePipeline.getSheetByName(NOM_ONGLET_ARRIVAGES);

  if (!ongletFluxQuai) {
    Logger.log("[ERREUR] Impossible de charger l'onglet de flux de quai.");
    return [];
  }

  var matriceDonneesQuai = ongletFluxQuai.getDataRange().getValues();
  var listeStockPhysiqueDisponible = [];

  for (var indexLigne = 1; indexLigne < matriceDonneesQuai.length; indexLigne++) {
    var identifiantConteneur = String(matriceDonneesQuai[indexLigne][COLONNE_ARRIVAGE_CONTAINER]).trim();
    var codeSkuArticle = String(matriceDonneesQuai[indexLigne][COLONNE_ARRIVAGE_SKU]).trim();
    var quantiteColisResteAFaire = parseInt(matriceDonneesQuai[indexLigne][COLONNE_ARRIVAGE_RESTE], 10) || 0;

    if (identifiantConteneur === "" || codeSkuArticle === "" || quantiteColisResteAFaire <= 0) {
      continue;
    }

    listeStockPhysiqueDisponible.push({
      conteneurId: identifiantConteneur,
      sku: codeSkuArticle,
      colisDisponibles: quantiteColisResteAFaire
    });
  }
  return listeStockPhysiqueDisponible;
}


/* ============================================================================== */
/* [BLOC 06] : MOTEUR MATHEMATIQUE ET ALLOCATION DU CROSS-DOCKING                 */
/* ============================================================================== */

function calculerVentilationCrossDocking() {
  var dictionnaireNomsClients = chargerDictionnaireReferentielDestinations();
  var dictionnaireBesoinsXdock = extraireBesoinsXdockOrganisesParSku();
  var listeStockEnCoursAuQuai = recupererStockPhysiqueUniquementEnQuai();

  var syntheseCdkCalculee = [];

  for (var i = 0; i < listeStockEnCoursAuQuai.length; i++) {
    var ligneStock = listeStockEnCoursAuQuai[i];
    var idContainer = ligneStock.conteneurId;
    var skuEntrant = ligneStock.sku;
    var colisDisponiblesDansContainer = ligneStock.colisDisponibles;

    if (dictionnaireBesoinsXdock[skuEntrant]) {
      var listeCommandesPourCeSku = dictionnaireBesoinsXdock[skuEntrant];

      for (var k = 0; k < listeCommandesPourCeSku.length; k++) {
        var commandeEnCours = listeCommandesPourCeSku[k];
        var resteAComblerPourLeClient = commandeEnCours.colisDemandes - commandeEnCours.colisAttribuesCdk;

        if (resteAComblerPourLeClient <= 0 || colisDisponiblesDansContainer <= 0) {
          continue;
        }

        var qteAttribueeCdk = Math.min(colisDisponiblesDansContainer, resteAComblerPourLeClient);

        commandeEnCours.colisAttribuesCdk += qteAttribueeCdk;
        colisDisponiblesDansContainer -= qteAttribueeCdk;

        var prorataPaletteCdk = 0;
        if (commandeEnCours.colisDemandes > 0) {
          prorataPaletteCdk = (qteAttribueeCdk / commandeEnCours.colisDemandes) * commandeEnCours.palettesDemandees;
        }

        var nomDestinationClair = dictionnaireNomsClients[commandeEnCours.codeClient] || "TIERS_" + commandeEnCours.codeClient;

        syntheseCdkCalculee.push({
          container: idContainer,
          sku: skuEntrant,
          clientNumero: commandeEnCours.codeClient,
          clientNom: nomDestinationClair,
          nbColisCdk: qteAttribueeCdk,
          nbPalettesCdk: parseFloat(prorataPaletteCdk.toFixed(2))
        });
      }
    }
  }
  return syntheseCdkCalculee;
}


/* ============================================================================== */
/* [BLOC 07] : INJECTION ET ECRITURE EN DUR SUR LE SPREADSHEET (CORRIGÉ !)        */
/* ============================================================================== */

function ecrireSyntheseCrossDockSurDashboard(listeSyntheseCdk) {
  var classeurDashboard = ID_CLASSEUR_DASHBOARD ? SpreadsheetApp.openById(ID_CLASSEUR_DASHBOARD) : SpreadsheetApp.getActiveSpreadsheet();
  var ongletCdkLive = classeurDashboard.getSheetByName(NOM_ONGLET_SORTIE_LIVE);

  if (!ongletCdkLive) {
    ongletCdkLive = classeurDashboard.insertSheet(NOM_ONGLET_SORTIE_LIVE);
  } else {
    ongletCdkLive.getRange("A1:H2000").clear();
  }

  // ⚡ ICI ON AJOUTE LES COLONNES G ET H POUR REJOINDRE TON INTEGRATION INDEX.GS
  var entetesTableau = [
    ["CONTAINER", "SKU ARTICLE", "CODE CLIENT", "DESTINATION", "QUANTITE COLIS CDK", "ESTIMATION PALETTES CDK", "TOTAL COLIS CTN CDK", "CARACTÉRISTIQUE VISUELLE"]
  ];

  if (!listeSyntheseCdk || listeSyntheseCdk.length === 0) {
    ongletCdkLive.getRange(1, 1, 1, entetesTableau[0].length).setValues(entetesTableau).setFontWeight("bold");
    ongletCdkLive.getRange(2, 1).setValue("Aucun Cross-Dock détecté sur les conteneurs actuellement en quai.");
    return;
  }

  // Étape A : Calcul rapide du cumul de colis Cross-Dock par conteneur
  var totauxParConteneur = {};
  for (var c = 0; c < listeSyntheseCdk.length; c++) {
    var ctnId = listeSyntheseCdk[c].container;
    totauxParConteneur[ctnId] = (totauxParConteneur[ctnId] || 0) + listeSyntheseCdk[c].nbColisCdk;
  }

  // Étape B : Construction de la matrice finale (8 colonnes complètes)
  var lignesAInsererEnDur = [];
  for (var indexLigne = 0; indexLigne < listeSyntheseCdk.length; indexLigne++) {
    var donneesLigne = listeSyntheseCdk[indexLigne];
    var totalCtnCdk = totauxParConteneur[donneesLigne.container];
    var texteBadgeVisuel = "⏩ " + totalCtnCdk + " colis CDK"; // Ton badge texte tout prêt !

    lignesAInsererEnDur.push([
      donneesLigne.container,
      donneesLigne.sku,
      donneesLigne.clientNumero,
      donneesLigne.clientNom,
      donneesLigne.nbColisCdk,
      donneesLigne.nbPalettesCdk,
      totalCtnCdk,       // Colonne G
      texteBadgeVisuel   // Colonne H (celle attendue par dictCdkLive[d][7])
    ]);
  }

  // Écriture propre
  ongletCdkLive.getRange(1, 1, 1, entetesTableau[0].length)
    .setValues(entetesTableau)
    .setFontWeight("bold")
    .setBackground("#E0E0E0");

  ongletCdkLive.getRange(2, 1, lignesAInsererEnDur.length, entetesTableau[0].length)
    .setValues(lignesAInsererEnDur);

  ongletCdkLive.autoResizeColumns(1, entetesTableau[0].length);
}


/* ============================================================================== */
/* [BLOC 08] : CHEF D'ORCHESTRE / POINT D'ENTREE AUTOMATIQUE                      */
/* ============================================================================== */

function executerMiseAJourAutomatiqueCrossDock() {
  Logger.log("[START] Lancement de la mise à jour synchrone du Cross-Dock...");
  try {
    // 1. Calcul de la ventilation sur le stock réel quai

    var resultatCalculsCdkLive = calculerVentilationCrossDocking();

    // 2. Écriture immédiate du détail par SKU dans le tableau (Colonnes A à H)

    ecrireSyntheseCrossDockSurDashboard(resultatCalculsCdkLive);

    // 3. 🚀CALCUL DU NB DE PALETTES XDOCK SUR LES CONTAINERS EN OCURS

    genererSynthesePalettesEtControleGravitaires(resultatCalculsCdkLive);

    // ⚡ LE FIX CACHE : On efface l'ancienne photo en cache pour forcer le site à lire les vrais chiffres ALL
    var cache = CacheService.getScriptCache();
    cache.remove('MOTEUR_CHUNKS_V3');

    Logger.log("[END] Synchronisation Cross-Dock finie avec succès.");
  } catch (erreurAffichee) {
    Logger.log("[ERREUR CRITIQUE] Échec lors du traitement automatique : " + erreurAffichee.message);
  }
}



/* ============================================================================== */
/* [BLOC 10] : SIMULATION DE LA CAPACITE ET SATURATION DES GRAVITAIRES            */
/* ============================================================================== */

/**
 * Croise COEL et SLAD pour calculer les places disponibles par destination,
 * compare avec les palettes CDK attendues en cours, pioche dans les "ALL" si besoin,
 * et génère une alerte de saturation en colonnes J, K, L, M de SUIVI_CDK_LIVE.
 * @param {Array<Object>} listeDetailsCdk Le résultat brut du moteur de calcul CDK
 */
function genererSynthesePalettesEtControleGravitaires(listeDetailsCdk) {



  var classeurDashboard = ID_CLASSEUR_DASHBOARD ? SpreadsheetApp.openById(ID_CLASSEUR_DASHBOARD) : SpreadsheetApp.getActiveSpreadsheet();
  var dictionnaireNomsClients = chargerDictionnaireReferentielDestinations();


  // ------------------------------------------------------------------------------
  // ÉTAPE 1 : Identification des containers actuellement "En Cours" (Déchargement actif)
  // ------------------------------------------------------------------------------
  var feuilleSuiviPortes = classeurDashboard.getSheetByName("SUIVI_CONTAINERS");
  var donneesSuiviPortes = feuilleSuiviPortes ? feuilleSuiviPortes.getDataRange().getValues() : [];
  var listeContainersEnCours = {};

  for (var i = 1; i < donneesSuiviPortes.length; i++) {
    var idContainerSuivi = String(donneesSuiviPortes[i][0]).trim().toUpperCase();
    var heureDebut = donneesSuiviPortes[i][1];
    var heureFin = donneesSuiviPortes[i][2];
    if (idContainerSuivi !== "" && heureDebut && heureDebut !== "-" && (!heureFin || heureFin === "-")) {
      listeContainersEnCours[idContainerSuivi] = true;
    }
  }

  // Cumul du besoin de palettes CDK attendues par Destination pour le Live "En Cours"
  var dictionnaireBesoinPalettesEnCours = {};
  for (var c = 0; c < listeDetailsCdk.length; c++) {
    var ligneCdk = listeDetailsCdk[c];
    var idContainerCdk = ligneCdk.container.trim().toUpperCase();

    if (listeContainersEnCours[idContainerCdk] === true) {
      var nomDestination = ligneCdk.clientNom;
      var estimationPalettes = parseFloat(ligneCdk.nbPalettesCdk) || 0.0;
      dictionnaireBesoinPalettesEnCours[nomDestination] = (dictionnaireBesoinPalettesEnCours[nomDestination] || 0.0) + estimationPalettes;
    }
  }

  // ------------------------------------------------------------------------------
  // ÉTAPE 2 : Cartographie du stock physique des Gravitaires (COEL)
  // ------------------------------------------------------------------------------
  var classeurPipeline = SpreadsheetApp.openById(ID_CLASSEUR_PIPELINE);
  var feuilleCoel = classeurPipeline.getSheetByName("COEL");
  var donneesCoel = feuilleCoel ? feuilleCoel.getDataRange().getValues() : [];
  var dictionnaireStockCoel = {}; // Clé: ID_Gravitaire -> Valeur: Nb Palettes Présentes

  for (var x = 1; x < donneesCoel.length; x++) {
    var idGravitaireCoel = String(donneesCoel[x][3]).trim(); // Colonne D (PLC_UNIT)
    var palettesPresentes = parseInt(donneesCoel[x][6], 10) || 0; // Colonne G (FILL_ACTUAL)
    if (idGravitaireCoel !== "") {
      dictionnaireStockCoel[idGravitaireCoel] = palettesPresentes;
    }
  }

  // ------------------------------------------------------------------------------
  // ÉTAPE 3 : Rapprochement avec les Destinations (SLAD) et calcul des places libres
  // ------------------------------------------------------------------------------
  var feuilleSlad = classeurPipeline.getSheetByName("SLAD");
  var donneesSlad = feuilleSlad ? feuilleSlad.getDataRange().getValues() : [];
  var dictionnairePlacesLibresParDestination = {}; // Clé: Nom Clair de la Destination
  // 📦 [STEP 1] Compteurs pour le remplissage de la zone de débordement ALL
  var palettesAllOccupees = 0;
  var placesAllTotales = 0;

  for (var y = 1; y < donneesSlad.length; y++) {
    var localisationBrute = String(donneesSlad[y][0]).trim(); // Colonne A (LOCATION)
    var destinationBrute = String(donneesSlad[y][2]).trim();  // Colonne C (CUSTOMER_ID)

    if (localisationBrute === "" || destinationBrute === "") continue;

    // Extraction de la clé de liaison (les 10 derniers caractères)
    var idGravitaireLiaison = localisationBrute.substring(localisationBrute.length - 10);

    // Récupération de l'occupation depuis COEL (par défaut 0 si non trouvé)
    var palettesOccupees = dictionnaireStockCoel[idGravitaireLiaison] || 0;
    var placesLibresSurCeGravitaire = 11 - palettesOccupees; // Capacité max de 11 palettes
    if (placesLibresSurCeGravitaire < 0) placesLibresSurCeGravitaire = 0;

    // Extraction des 3 derniers caractères de la destination
    var troisDerniersCaracteres = destinationBrute.substring(destinationBrute.length - 3).toUpperCase();
    var nomDestinationClair = "";

    if (troisDerniersCaracteres === "ALL") {
      nomDestinationClair = "ALL";
      // 🚨 On cumule l'occupation réelle et la capacité max (11 places par gravitaire ALL ouvert)
      palettesAllOccupees += palettesOccupees;
      placesAllTotales += 11;
    } else {
      var codeClientCourt = parseInt(troisDerniersCaracteres, 10);
      // Traduction en nom clair (ex: 181 -> CAC LILLE)
      nomDestinationClair = dictionnaireNomsClients[codeClientCourt] || "TIERS_" + codeClientCourt;
    }

    // Cumul des places libres (car plusieurs gravitaires peuvent pointer sur un même client)
    dictionnairePlacesLibresParDestination[nomDestinationClair] = (dictionnairePlacesLibresParDestination[nomDestinationClair] || 0) + placesLibresSurCeGravitaire;
  }

  // ------------------------------------------------------------------------------
  // ÉTAPE 4 : Algorithme d'arbitrage de capacité et gestion des débordements "ALL"
  // ------------------------------------------------------------------------------
  var placesLibresGlobalesAll = dictionnairePlacesLibresParDestination["ALL"] || 0;

  var ongletCdkLive = classeurDashboard.getSheetByName(NOM_ONGLET_SORTIE_LIVE);
  if (!ongletCdkLive) return;

  // Nettoyage complet de l'ancienne zone de supervision (Colonnes J, K, L, M)
  ongletCdkLive.getRange("J1:M100").clear();

  var entetesTableau = [["DESTINATION EN COURS", "PALETTES CDK ATTENDUES", "PLACES GRAVI DISPO", "STATUT CAPACITÉ / ALERTE"]];
  var matriceLignesAInserer = [];

  // On passe en revue toutes les destinations qui ont un besoin en cours
  for (var destNom in dictionnaireBesoinPalettesEnCours) {
    var besoinPalettes = parseFloat(dictionnaireBesoinPalettesEnCours[destNom].toFixed(2));
    var placesLibresDediees = dictionnairePlacesLibresParDestination[destNom] || 0;

    var statutAlerteText = "OK ✅";
    var resteACombler = besoinPalettes - placesLibresDediees;

    // Si le besoin dépasse les places dédiées du client, on tape dans le stock tampon "ALL"
    if (resteACombler > 0) {

      var quantiteAbsorbeeParAll = Math.min(resteACombler, placesLibresGlobalesAll);
      placesLibresGlobalesAll -= quantiteAbsorbeeParAll; // Déduction des places utilisées dans le tampon
      resteACombler -= quantiteAbsorbeeParAll;

      if (resteACombler > 0) {
        // Alerte critique : nombre de palettes physiques qui débordent arrondi au supérieur
        var placesManquantesArrondies = Math.ceil(resteACombler);
        statutAlerteText = "⚠️ " + placesManquantesArrondies + " PAL SANS PLACE";
      } else {
        statutAlerteText = "Délestage sur ALL 🔄";
      }
    }

    matriceLignesAInserer.push([
      destNom,
      besoinPalettes,
      placesLibresDediees,
      statutAlerteText
    ]);
  }

  // ------------------------------------------------------------------------------
  // ÉTAPE 5 : Écriture et mise en forme visuelle automatique
  // ------------------------------------------------------------------------------
  ongletCdkLive.getRange(1, 10, 1, 4)
    .setValues(entetesTableau)
    .setFontWeight("bold")
    .setBackground("#0f172a") // Style Noir Acier sombre
    .setFontColor("white");

  if (matriceLignesAInserer.length > 0) {
    ongletCdkLive.getRange(2, 10, matriceLignesAInserer.length, 4)
      .setValues(matriceLignesAInserer)
      .setFontWeight("bold");

    // Tri par volume de palettes CDK attendues décroissant
    ongletCdkLive.getRange(2, 10, matriceLignesAInserer.length, 4).sort({ column: 11, ascending: false });

    // Application d'une couleur rouge flashy sur les lignes d'alerte pour ton coup d'œil
    var valeursStatuts = ongletCdkLive.getRange(2, 13, matriceLignesAInserer.length, 1).getValues();
    for (var r = 0; r < valeursStatuts.length; r++) {
      if (String(valeursStatuts[r][0]).indexOf("attention") !== -1) {
        ongletCdkLive.getRange(2 + r, 10, 1, 4).setBackground("#fee2e2").setFontColor("#991b1b"); // Fond rouge léger, texte rouge foncé
      } else if (String(valeursStatuts[r][0]).indexOf("OK") !== -1) {
        ongletCdkLive.getRange(2 + r, 13, 1, 1).setFontColor("#15803d"); // Statut OK en vert
      }
    }
  } else {
    ongletCdkLive.getRange(2, 10).setValue("Aucun flux CDK actif sur les conteneurs en cours.");
  }

  // 🚧 [FUSION OPTIMISÉE SLAD] : Extraction directe depuis les colonnes A et D de SLAD
  var cartographieGravitairesBrute = [];
  for (var indexY = 1; indexY < donneesSlad.length; indexY++) {
    var loc = String(donneesSlad[indexY][0]).trim();     // Colonne A (EVIN.SHP.0.0.PCSP02DS47)
    var destRaw = String(donneesSlad[indexY][3]).trim();  // 🟥 Colonne D (CAR HATVAN ou ALL)

    if (loc === "" || destRaw === "") continue;

    // Récupération de l'occupation via COEL
    var idGrav = loc.substring(loc.length - 10);
    var occ = dictionnaireStockCoel[idGrav] || 0;

    // ✨ LE NETTOYAGE : On vire le mot "CAR " (et les espaces) s'il est au début du texte
    var destClair = destRaw.replace(/^CAR\s+/i, "").trim();

    cartographieGravitairesBrute.push({
      emplacement: loc,
      destination: destClair, // Envoie directement "HATVAN", "ALL", etc.
      occupe: occ
    });
  }

  // ⚡ SAUVEGARDES CONJOINTES : On garde le ALL ET les détails pour le pop-up sans rien écraser
  PropertiesService.getScriptProperties().setProperties({
    "ALL_PLACES_OCCUPEES": palettesAllOccupees.toString(),
    "ALL_PLACES_TOTALES": placesAllTotales.toString(),
    "CACHE_DETAILS_GRAVITAIRES": JSON.stringify(cartographieGravitairesBrute)
  });

  ongletCdkLive.autoResizeColumns(10, 4);
}