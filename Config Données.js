// ==============================================================================
// THÈME : CONFIGURATION ET VARIABLES DYNAMIQUES
// Nom du fichier recommandé : ConfigApp.gs
// ==============================================================================

// Les identifiants de vos fichiers
const ID_SHEET_PIPELINE = "1yGX49JjZU28NvpMS6SsRnuYeQMLy_sV_n_dV2qOiBX0"; // IC PIPELINE DU JAGUAR
const ID_SHEET_PARAMETRES = "1O2QXw20vCDygOLSr-qpOaevhdXCFWXEr7_MXmr00XUI";// ID DASHBOARD ROADBOOK
const ID_SHEET_FOLLOW = "1LBg0TyLs_5Q6okZr7Fa1bsHjTby_83VUH5xAaJUli0Q";// ID du fichier FOLLOW
const ID_SHEET_PLANNING = "1sM6ZpgqU_SKVl5iI3WX9oFsApA-Qj5SujDtqM7gODAI"; // ID  PLANNING CONTAINERS
const ID_SHEET_OPTIMISATION="1y62kEjB0MjMOHf3eUaPAqgSyctghqIMZnnNxSJ-NA4o" // sheets Guillaume

// Noms des onglets
const ONGLET_CONFIG = "Configuration"; // A SUPPRIMER ??
const ONGLET_AVIS_CT = "AVIS_CT";// PIPELINE
const ONGLET_RESTE_A_FAIRE = "RESTE_A_FAIRE_QUAI"; // PIPELINE
const ONGLET_FOLLOW = "RDV ENTREPOT"; // FOLLOW
const ONGLET_PQUU = "PQUU";             // PIPELINE
const ONGLET_1B_PERF = "1B_PERF"; //PIPELINE
const ONGLET_HISTO_SHIFTS = "HISTO_RECEPTION_SHIFTS";// DASHBOARD ROADBOOK
const ongletHebdo ="Planning global HEBDO"; // PLANNING CONTAINERS A SUPPRIMER ???
const ONGLET_SUIVI_CONTAINERS = "SUIVI_CONTAINERS"; // DASHBOARD ROADBOOK

/**
 * Fonction qui va lire le nouveau Sheet pour récupérer les paramètres dynamiques
 * que vous pourrez modifier à la volée (ex: Objectifs, Noms des équipes).
 */
function obtenirVariablesDeConfiguration() {
  var dictionnaireConfig = {};
  try {
    var classeurConfig = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
    var feuilleConfig = classeurConfig.getSheetByName(ONGLET_CONFIG);
    
    if (feuilleConfig) {
      var donneesConfig = feuilleConfig.getDataRange().getValues();
      // On boucle pour créer un dictionnaire { "NomVariable": "Valeur" }
      for (var i = 1; i < donneesConfig.length; i++) {
        var nomVariable = donneesConfig[i][0];
        var valeurVariable = donneesConfig[i][1];
        if (nomVariable) {
          dictionnaireConfig[nomVariable] = valeurVariable;
        }
      }
    }
  } catch (erreur) {
    // Si le fichier de config n'est pas encore prêt, on renvoie un objet vide
    console.error("Fichier de configuration non accessible : " + erreur);
  }
  return dictionnaireConfig;
}