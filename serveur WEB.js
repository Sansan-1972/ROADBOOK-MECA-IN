// ==============================================================================
// FICHIER : Code.gs
// THÈME : SERVEUR WEB ET POINT D'ENTRÉE
// ==============================================================================

// ==============================================================================
// [BLOC 1] : FONCTION PRINCIPALE D'AFFICHAGE DE LA PAGE (ROUTAGE MULTI-PAGES)
// ==============================================================================
function doGet(evenement) {

  // 1. On enregistre la connexion de l'utilisateur dans l'historique
  enregistrerConnexionUtilisateur();
  
  // 2. On vérifie si l'URL contient un paramètre de page (ex: ?page=TimeLine)
  // Par défaut, si aucun paramètre n'est précisé, on charge la page principale "Index"

  var nomDeLaPageCible = "Index"; 
  if (evenement && evenement.parameter && evenement.parameter.page) {
    nomDeLaPageCible = evenement.parameter.page;
  }
  
  // 3. On tente de charger le fichier HTML correspondant (Index, KPI ou TimeLine)

  var modeleHtmlGenere;
  try {
    modeleHtmlGenere = HtmlService.createTemplateFromFile(nomDeLaPageCible);
  } catch (erreur) {
    // Sécurité : Si le fichier demandé n'existe pas ou contient une erreur, on recharge l'Index
    modeleHtmlGenere = HtmlService.createTemplateFromFile('Index');
  }
  
  // 4. On évalue le modèle HTML pour exécuter le code interne s'il y en a

  var pageWebFinale = modeleHtmlGenere.evaluate();
  
  // 5. On adapte dynamiquement le titre de l'onglet du navigateur

  if (nomDeLaPageCible === "Index") {
    pageWebFinale.setTitle('Dashboard Roadbook');
  } else if (nomDeLaPageCible === "KPI") {
    pageWebFinale.setTitle('Tableau de Bord - KPI');
  } else {
    pageWebFinale.setTitle('Dashboard - ' + nomDeLaPageCible);
  }
  
  // 6. Configuration de sécurité pour autoriser l'affichage de l'application (iframe Google)

  pageWebFinale.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  
  // 7. APPLICATION DU ZOOM MOBILE TRICHEUR (0.1)
  // On injecte ton réglage magique sur TOUTES les pages ouvertes (Index, KPI, TimeLine) 

  // pour que l'affichage reste parfait et uniforme sur ton téléphone.
  pageWebFinale.addMetaTag('viewport', 'width=device-width, initial-scale=0.3');
  
  // 8. Envoi de la page finale au navigateur du PC ou du Mobile

  return pageWebFinale;
}

// ==============================================================================
// [BLOC 2] : FONCTION DE LOG DES UTILISATEURS
// Enregistre l'email de la personne qui ouvre le site (Sauf exception)
// ==============================================================================
function enregistrerConnexionUtilisateur() {
  try {
    // Récupération de l'email via le compte Google Workspace
    var emailUtilisateur = Session.getActiveUser().getEmail();
    
    // 🛑 NOUVEAU : EXCLUSION DE TON ADRESSE EMAIL
    if (emailUtilisateur === "sandrine.pradet@decathlon.com") {
      return; // On arrête tout, on n'écrit rien dans le fichier !
    }
    
    // Sécurité si l'email est masqué (ex: navigation privée sans être connecté)
    if (!emailUtilisateur || emailUtilisateur === "") {
      emailUtilisateur = "Utilisateur inconnu / anonyme";
    }

    // On ouvre le fichier de paramètres (qui est défini dans ConfigApp.gs)
    var classeurParam = SpreadsheetApp.openById(ID_SHEET_PARAMETRES);
    var feuilleLog = classeurParam.getSheetByName("Logsheet");

    // Si l'onglet "Logsheet" n'existe pas encore, on le crée et on met les en-têtes
    if (!feuilleLog) {
      feuilleLog = classeurParam.insertSheet("Logsheet");
      feuilleLog.appendRow(["DATE ET HEURE", "EMAIL UTILISATEUR"]);
      feuilleLog.getRange("A1:B1").setFontWeight("bold");
      feuilleLog.getRange("A1:B1").setBackground("#cbd5e1");
    }

    // On ajoute la ligne avec la date actuelle et l'email
    feuilleLog.appendRow([new Date(), emailUtilisateur]);
    
  } catch (erreur) {
    console.error("Impossible d'enregistrer le log utilisateur : " + erreur);
  }
}
// ==============================================================================
// [BLOC 3] : FONCTION DEBUG
// ENVOIE UN MAIL E SIGNALEMENT BUG
// ==============================================================================

function envoyerEmailBug(texteMessage) {
  try {
    var emailUtilisateur = Session.getActiveUser().getEmail();

    if (!emailUtilisateur || emailUtilisateur === "") {
      emailUtilisateur = "Utilisateur non connecté ou anonyme";
    }
    
    var sujet = "🚨 BUG - Dashboard Roadbook MECA IN";
    
    var corps = "Bonjour Sandrine,\n\n" +
                "Un problème a été signalé en direct depuis l'interface du Dashboard Roadbook.\n\n" +
                "👤 Signalé par : " + emailUtilisateur + "\n" +
                "📅 Date/Heure du constat : " + new Date().toLocaleString("fr-FR") + "\n\n" +
                "📝 Message de l'utilisateur :\n" + texteMessage + "\n\n";

    MailApp.sendEmail("sandrine.pradet@decathlon.com", sujet, corps);
    return true; 

  } catch (erreur) {
    console.error("Erreur envoi mail : " + erreur);
    return false; 
  }
}
          