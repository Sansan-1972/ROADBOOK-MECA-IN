/* ============================================================================== */
/* SCRIPT LOURD : MISE À JOUR DU CACHE "ROUVIGNIES" (BASÉ SUR TON CODE ORIGINAL)  */
/* ============================================================================== */
function mettreAJourCacheRouvignies() {
  try {
    // 1. Connexion aux fichiers grâce à tes variables globales
    const classeurPlanning = SpreadsheetApp.openById(ID_SHEET_PLANNING);
    const ongletPlanning = classeurPlanning.getSheetByName(ongletHebdo); // "Planning global HEBDO"
    
    const classeurParametres = SpreadsheetApp.openById(ID_SHEET_PARAMETRES); 
    const ongletSuivi = classeurParametres.getSheetByName("SUIVI_CONTAINERS"); 
    const ongletCache = classeurParametres.getSheetByName("ROUVIGNIES"); 
    
    if (!ongletPlanning || !ongletCache) return;

    // 🚀 OPTIMISATION : On charge tout en mémoire
    const donneesHebdo = ongletPlanning.getDataRange().getValues();
    const donneesSuivi = ongletSuivi ? ongletSuivi.getDataRange().getValues() : [];
    const fuseauHoraire = Session.getScriptTimeZone();

    // ⚠️ REPRISE DE TES BORNES EXACTES : J-15 à J+5
    const dateDuJour = new Date();
    dateDuJour.setHours(0, 0, 0, 0);
    const timestampDebut = dateDuJour.getTime() - (15 * 24 * 60 * 60 * 1000); 
    const timestampFin = dateDuJour.getTime() + (5 * 24 * 60 * 60 * 1000) + (24 * 60 * 60 * 1000); 

    // Recherche de la ligne d'en-tête (Ton code d'origine)
    let enteteHebdo = [];
    let ligneDeDemarrage = 1; 

    for (let k = 0; k < 5; k++) {
      let ligneTexte = donneesHebdo[k].join(" ").toUpperCase();
      if (ligneTexte.includes("96 (ROUV)")) {
        enteteHebdo = donneesHebdo[k].map(titre => String(titre).toUpperCase().trim());
        ligneDeDemarrage = k + 1;
        break;
      }
    }

    const indexColCtnHebdo = enteteHebdo.indexOf("CONTAINER");
    const indexColRouvHebdo = enteteHebdo.indexOf("96 (ROUV)"); 
    const indexColDateHebdo = enteteHebdo.indexOf("DATE RDV");

    if (indexColCtnHebdo === -1 || indexColRouvHebdo === -1) return;

    let dictionnaireContainersRouv = {};

    // 1. Récupération des containers Rouv (Ton code d'origine)
    for (let i = ligneDeDemarrage; i < donneesHebdo.length; i++) {
      let ligne = donneesHebdo[i];
      let nomContainer = String(ligne[indexColCtnHebdo]).toUpperCase().trim();
      let valeurRouvColis = ligne[indexColRouvHebdo]; 

      if (nomContainer && nomContainer !== "" && valeurRouvColis && valeurRouvColis !== "" && valeurRouvColis !== 0) {
        dictionnaireContainersRouv[nomContainer] = valeurRouvColis;
      }
    }

    let tableauFinal = [["CONTAINER", "NB_COLIS", "STATUT", "DATE_RDV"]]; 
    
    // 2. Extraction avec les dates (Ton code d'origine)
    for (let i = ligneDeDemarrage; i < donneesHebdo.length; i++) {
      let ligne = donneesHebdo[i];
      let nomContainer = String(ligne[indexColCtnHebdo]).toUpperCase().trim();
      let dateRdvRaw = ligne[indexColDateHebdo];

      if (dictionnaireContainersRouv[nomContainer] !== undefined && dateRdvRaw) {
        // LA fameuse ligne de ton code qui fonctionnait très bien !
        let dateRdvObj = new Date(dateRdvRaw);
        let timestampRdv = dateRdvObj.getTime();

        if (timestampRdv >= timestampDebut && timestampRdv <= timestampFin) {
          
          let statutImpression = "Planifié / En cours";
          
          if (donneesSuivi.length > 0) {
            for (let j = 0; j < donneesSuivi.length; j++) {
              if (String(donneesSuivi[j][0]).toUpperCase().trim() === nomContainer) {
                statutImpression = "Terminé (Historique)";
                break;
              }
            }
          }

          let dejaPresent = tableauFinal.some(c => c[0] === nomContainer);
          if (!dejaPresent) {
            tableauFinal.push([
              nomContainer,
              dictionnaireContainersRouv[nomContainer],
              statutImpression,
              Utilities.formatDate(dateRdvObj, fuseauHoraire, "dd/MM")
            ]);
          }
        }
      }
    }

    // Écriture d'un coup dans le cache
    ongletCache.clearContents();
    ongletCache.getRange(1, 1, tableauFinal.length, tableauFinal[0].length).setValues(tableauFinal);

  } catch (erreur) {
    throw new Error(erreur.message);
  }
}


/* ============================================================================== */
/* SCRIPT LÉGER : LECTURE INSTANTANÉE POUR LE POP-UP (Lié au bouton HTML)         */
/* ============================================================================== */
function recupererContainersRouvigniesElargis() {
  try {
    const classeurParametres = SpreadsheetApp.openById(ID_SHEET_PARAMETRES); 
    const ongletCache = classeurParametres.getSheetByName("ROUVIGNIES");
    
    if (!ongletCache) throw new Error("Onglet ROUVIGNIES introuvable.");

    // Lecture ultra rapide
    const donneesCache = ongletCache.getDataRange().getDisplayValues();
    let listeResultats = [];

    // On boucle à partir de 1 pour passer la ligne d'entête
    for (let i = 1; i < donneesCache.length; i++) {
      let ligne = donneesCache[i];
      if (ligne[0] && ligne[0] !== "") {
        listeResultats.push({
          nomConteneur: ligne[0],
          totalColisAttendus: ligne[1],
          statutActuel: ligne[2],
          dateRdvTexte: ligne[3]
        });
      }
    }

    return listeResultats;

  } catch (erreur) {
    throw new Error("Erreur de lecture du cache : " + erreur.message);
  }
}