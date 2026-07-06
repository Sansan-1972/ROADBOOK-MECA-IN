// ==========================================
// BLOC CONFIGURATION 7.1 : PARAMETRES API DLS
// ==========================================
const URL_DLS_LOGIN = "https://dls-platform.com/user/login";
const URL_DLS_OCCUPATION_QUAI = "https://dls-platform.com/Dock/occupancy";

const IDENTIFIANTS_DLS = { 
  "email": "admin-recep.evin", 
  "password": "Test2022", 
  "module": "ctrl", 
  "language_id": 1 
};

// ==========================================
// BLOC LOGIQUE 7.2 : EXTRACTION SÉCURISÉE DEPUIS L'AUTOPLATEFORME
// ==========================================
/**
 * Se connecte à l'Autoplateforme DLS, extrait les conteneurs aux quais 101-108,
 * et récupère leurs heures précises d'arrivée et de traitement.
 * @return {Object} Dictionnaire indexé par le numéro de porte
 */
function extraireHorodatagesDepuisAutoplateforme() {
  try {
    // 1. Authentification et récupération du Token JWT / Cookie
    const optionAuthentification = {
      "method": "post",
      "contentType": "application/json",
      "payload": JSON.stringify(IDENTIFIANTS_DLS),
      "muteHttpExceptions": true
    };
    
    const reponseLogin = UrlFetchApp.fetch(URL_DLS_LOGIN, optionAuthentification);
    if (reponseLogin.getResponseCode() !== 200 && reponseLogin.getResponseCode() !== 201) {
      Logger.log("⚠️ Échec de connexion à l'Autoplateforme DLS.");
      return {};
    }

    const jetonSecuriteJwt = JSON.parse(reponseLogin.getContentText()).jwt_auth_token;
    let enteteCookieBrut = reponseLogin.getAllHeaders()['Set-Cookie'];
    let chaineCookie = "";
    if (enteteCookieBrut) {
      chaineCookie = Array.isArray(enteteCookieBrut) ? enteteCookieBrut[0].split(';')[0] : enteteCookieBrut.split(';')[0];
    }

    // 2. Interrogation du statut des dockets (quais)
    const optionsRequeteStatut = {
      "method": "get",
      "headers": { 
        "Authorization": "Bearer " + jetonSecuriteJwt, 
        "Cookie": chaineCookie 
      },
      "muteHttpExceptions": true
    };

    const reponseStatutsQuais = UrlFetchApp.fetch(URL_DLS_OCCUPATION_QUAI, optionsRequeteStatut);
    let dictionnaireContainersDLS = {};

    if (reponseStatutsQuais.getResponseCode() === 200) {
      const listeZonesLogistiques = JSON.parse(reponseStatutsQuais.getContentText());
      
      if (Array.isArray(listeZonesLogistiques)) {
        listeZonesLogistiques.forEach(zone => {
          // Normalisation de la liste des camions/mouvements présents
          let listeMouvementsCamions = (zone.ios && zone.ios.length > 0) ? zone.ios : (zone.io ? [zone.io] : []);
          
          listeMouvementsCamions.forEach(io => {
            let operationMetier = io.operation || {};
            let typeOperation = operationMetier.operation_type || {};
            let nomPorteDock = operationMetier.dock?.name || "";
            let numeroPorteNettoye = nomPorteDock.toString().replace(/[^0-9]/g, '');
            let idPorteNumerique = parseInt(numeroPorteNettoye, 10);

            // 🎯 FILTRE : Déchargement ("U" pour Unload) sur les portes cibles (101 à 108)
            if (typeOperation.code === "U" && idPorteNumerique >= 101 && idPorteNumerique <= 108) {
              let nomTransporteur = (io.driver && io.driver.carrier_chartered_name) ? io.driver.carrier_chartered_name : (io.vehicle?.carrier?.name || "");
              
              // 🕒 Extraction des Horodatages Natifs de l'Autoplateforme
              // io.created_at correspond généralement à l'heure d'enregistrement (Check-in / Arrivée barrière)
              let horodatageArrivee = io.created_at || io.status_date || "";
              
              // Si l'opération est terminée ("OP_FINISHED" ou similaire selon ton API), on prend la date de statut
              let horodatageFin = "";
              if (io.state && (io.state.code === "OP_FINISHED" || io.state.code === "COMPLETED")) {
                horodatageFin = io.status_date || "";
              }

              // Stockage propre des données extraites
              dictionnaireContainersDLS[numeroPorteNettoye] = {
                idContainer: operationMetier.reference || "",
                transporteur: nomTransporteur,
                statutCodeDLS: io.state?.code || "",
                enCoursDechargement: (io.state && io.state.code === "OP_RUNNING"),
                heureArriveeBrute: horodatageArrivee, // Format ISO String renvoyé par l'API (ex: "2026-06-30T14:22:00Z")
                heureFinBrute: horodatageFin
              };
            }
          });
        });
      }
    }
    
    return dictionnaireContainersDLS;
    
  } catch (erreurSysteme) {
    Logger.log("❌ Erreur lors de l'exécution du bloc DLS : " + erreurSysteme.toString());
    return {};
  }
}