/**
 * @file Tagger_Backend.gs
 * Contient toute la logique serveur pour la fonctionnalité de Classification par Tags.
 */

/**
 * Récupère et groupe par catégorie tous les tags disponibles depuis le fichier de configuration.
 */
/**
 * Récupère et groupe par catégorie tous les tags disponibles depuis le fichier de configuration.
 * CETTE VERSION FILTRE LES TAGS DE GOUVERNANCE.
 */
function getTagsConfigData() {
  try {
    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const tagsSheet = spreadSheet.getSheetByName('Tags_DB');
    const tagsData = tagsSheet.getRange('A2:B' + tagsSheet.getLastRow()).getValues();
    
    const groupedTags = {};
    const categoryOrder = [];
    
    tagsData.forEach(row => {
      const category = row[0].trim();
      const value = row[1];
      
      // --- AJOUT DE LA CONDITION DE FILTRAGE CI-DESSOUS ---
      // Si la catégorie est une catégorie de gouvernance, on l'ignore et on passe à la suivante.
      if (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') {
        return; // 'return' dans un forEach agit comme un 'continue'
      }
      // --- FIN DE L'AJOUT ---

      if (category && value) {
        if (!groupedTags[category]) {
          groupedTags[category] = [];
          categoryOrder.push(category);
        }
        groupedTags[category].push(value);
      }
    });

    return { success: true, tags: groupedTags, order: categoryOrder };

  } catch (e) {
    Logger.log("Error in getTagsConfigData: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Récupère l'ID du document actuellement actif.
 */
function getActiveDocumentId() {
  var id = getCurrentFileId_();
  if (!id) throw new Error("No current file selected. Please open the add-on from Drive.");
  return id;
}

/**
 * Sauvegarde les tags sélectionnés dans notre feuille de calcul Registry_DB.
 * @param {string} fileId - L'ID du fichier à taguer.
 * @param {object} selectedTags - Un objet contenant les tags choisis par l'utilisateur.
 */
function saveTagsToFile(fileId, selectedTags) {
  try {
    // 1) ID du fichier courant (depuis l’add-on Drive) si non fourni
    fileId = getCurrentFileId_() || fileId;
    if (!fileId) throw new Error("No current file selected.");

    const ss  = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const reg = ss.getSheetByName('Registry_DB');
    const data = reg.getDataRange().getValues();
    const headers = data.shift();

    const cFileId = headers.indexOf('File_ID_Drive');
    const cTags   = headers.indexOf('Tags_Cache');
    if (cFileId === -1 || cTags === -1) {
      throw new Error("Registry_DB is missing required columns: File_ID_Drive or Tags_Cache.");
    }

    // 2) Trouver la ligne du fichier
    let rowToUpdate = -1;
    let existingStr = '';
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][cFileId]) === fileId) {
        rowToUpdate = i + 2; // (+1 header) +1 car index 1-based
        existingStr = String(data[i][cTags] || '');
        break;
      }
    }
    if (rowToUpdate === -1) {
      throw new Error("File not found in the registry. A document must be named with the Naming Tool before it can be tagged.");
    }

    // 3) Récupérer les tags de gouvernance déjà SAUVEGARDÉS (source de vérité)
    let keepGov = [];
    try {
      const gov = getSavedGovernanceForFile(fileId); // { success, saved:{status, confidentiality} }
      if (gov && gov.success && gov.saved) {
        if (gov.saved.status)          keepGov.push(String(gov.saved.status).trim());
        if (gov.saved.confidentiality) keepGov.push(String(gov.saved.confidentiality).trim());
      }
    } catch (e) {
      // Si jamais la lecture échoue, on retombe sur l’existant en filtrant "au mieux"
      const existingArr = existingStr ? existingStr.split(',').map(s => s.trim()).filter(Boolean) : [];
      // pas de connaissance des listes → on ne filtre rien, on gardera tout l’existant en plus (voir plus bas)
      keepGov = existingArr;
    }

    // 4) Aplatir les tags reçus du Tagger
    let incoming = [];
    for (const k in selectedTags) {
      const v = selectedTags[k];
      if (Array.isArray(v)) incoming = incoming.concat(v);
      else if (v) incoming.push(v);
    }
    incoming = incoming.map(s => String(s).trim()).filter(Boolean);

    // 5) Fusionner : (gouvernance conservée) + (nouvelles classifications), sans doublons
    const merged = Array.from(new Set([].concat(keepGov, incoming))).filter(Boolean);

    // 6) Écrire
    reg.getRange(rowToUpdate, cTags + 1).setValue(merged.join(','));

    // 7) Invalidation cache de recherche
    invalidateSearchCache_();

    return { success: true, message: "Tags saved successfully in the registry!" };

  } catch (e) {
    Logger.log("Error in saveTagsToFile: " + e.message);
    return { success: false, error: e.message };
  }
}


/**
 * NOUVELLE FONCTION
 * Récupère les tags déjà sauvegardés pour un fichier donné depuis le registre.
 * @param {string} fileId L'ID du fichier à inspecter.
 * @returns {object} Un objet contenant la liste des tags sauvegardés.
 */
function getSavedTagsForFile(fileId) {
  try {
    // *** IMPORTANT : on force l’ID du fichier courant (Drive) ***
    fileId = getCurrentFileId_() || fileId;
    if (!fileId) throw new Error("No current file selected.");

    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const registrySheet = spreadSheet.getSheetByName('Registry_DB');
    const data = registrySheet.getDataRange().getValues();
    const headers = data.shift();

    const fileIdCol = headers.indexOf('File_ID_Drive');
    const tagsCacheCol = headers.indexOf('Tags_Cache');

    if (fileIdCol === -1 || tagsCacheCol === -1) {
      throw new Error("Colonnes 'File_ID_Drive' ou 'Tags_Cache' introuvables dans Registry_DB.");
    }

    let savedTagsString = "";
    for (let i = 0; i < data.length; i++) {
      if (data[i][fileIdCol] === fileId) {
        savedTagsString = data[i][tagsCacheCol];
        break;
      }
    }

    // Transforme la chaîne de caractères en un tableau propre
    const savedTagsArray = savedTagsString ? savedTagsString.split(',').map(tag => tag.trim()) : [];

    return { success: true, savedTags: savedTagsArray };
  } catch (e) {
    Logger.log("Error in getSavedTagsForFile: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Combine tout ce qu'il faut pour initialiser Tagger en 1 seul appel:
 * - tags master (groupés par catégorie + ordre)
 * - tags sauvegardés pour le fichier actif
 */
function getTaggerInitDataCombined() {
  const ssCfg = SpreadsheetApp.openById(CONFIG_HUB_ID);

  // 1) TAGS MASTER depuis Tags_DB (A: catégorie, B: valeur)
  const tagsSheet = ssCfg.getSheetByName('Tags_DB');
  const groupedTags = {};
  const categoryOrder = [];

  if (tagsSheet && tagsSheet.getLastRow() >= 2) {
    const values = tagsSheet.getRange(2, 1, tagsSheet.getLastRow() - 1, 2).getValues();
    values.forEach(row => {
      const category = String(row[0] || '').trim();
      const value = row[1];

      // même filtrage que ta fonction existante (on ignore la gouvernance ici)
      if (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') return;

      if (category && value) {
        if (!groupedTags[category]) {
          groupedTags[category] = [];
          categoryOrder.push(category);
        }
        groupedTags[category].push(value);
      }
    });
  }
  // 2) TAGS DU FICHIER ACTIF depuis Registry_DB (colonne Tags_Cache)
  const fileId = getCurrentFileId_();
  if (!fileId) return { success: true, tags: groupedTags, order: categoryOrder, savedTags: [] };

  const registrySheet = ssCfg.getSheetByName('Registry_DB');

  let savedTags = [];
  if (registrySheet && registrySheet.getLastRow() >= 2) {
    const headers = registrySheet.getRange(1,1,1,registrySheet.getLastColumn()).getValues()[0];
    const cFileId = headers.indexOf('File_ID_Drive') + 1;
    const cTags   = headers.indexOf('Tags_Cache') + 1;
    if (cFileId && cTags) {
      const lastRow = registrySheet.getLastRow();
      const idCol = registrySheet.getRange(2, cFileId, lastRow - 1, 1).getValues();
      const tagsCol = registrySheet.getRange(2, cTags,   lastRow - 1, 1).getValues();
      for (let i = 0; i < idCol.length; i++) {
        if (String(idCol[i][0]) === fileId) {
          const raw = String(tagsCol[i][0] || '');
          savedTags = raw ? raw.split(',').map(s => s.trim()).filter(Boolean) : [];
          break;
        }
      }
    }
  }

  return {
    success: true,
    tags: groupedTags,
    order: categoryOrder,
    savedTags: savedTags
  };
}

/**
 * Cache 10 min la liste master seulement (order + tags), mais merge toujours les tags du fichier (live).
 */
function getTaggerInitDataCached() {
  const cache = CacheService.getScriptCache();
  const KEY = 'TAGGER_MASTER_COMBINED_V1';

  // lire master (groupedTags + order) depuis cache si possible
  let master = null;
  const cached = cache.get(KEY);
  if (cached) {
    try { master = JSON.parse(cached); } catch(e) {}
  }
  if (!master) {
    // recalculer master depuis Tags_DB (même logique que plus haut)
    const ssCfg = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const tagsSheet = ssCfg.getSheetByName('Tags_DB');

    const groupedTags = {};
    const categoryOrder = [];
    if (tagsSheet && tagsSheet.getLastRow() >= 2) {
      const values = tagsSheet.getRange(2, 1, tagsSheet.getLastRow() - 1, 2).getValues();
      values.forEach(row => {
        const category = String(row[0] || '').trim();
        const value = row[1];
        if (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') return;
        if (category && value) {
          if (!groupedTags[category]) {
            groupedTags[category] = [];
            categoryOrder.push(category);
          }
          groupedTags[category].push(value);
        }
      });
    }
    master = { tags: groupedTags, order: categoryOrder };
    cache.put(KEY, JSON.stringify(master), 600); // 10 minutes
  }

  // tags du fichier (live)
  const live = getTaggerInitDataCombined(); // réutilise savedTags calculé
  return {
    success: true,
    tags: master.tags,
    order: master.order,
    savedTags: live.savedTags
  };
}

function invalidateTaggerCache() {
  CacheService.getScriptCache().remove('TAGGER_MASTER_COMBINED_V1');
}

/** Utilise le fileId courant (Drive) pour lire les tags déjà enregistrés */
function getSavedTagsForCurrentFile() {
  const fileId = getCurrentFileId_();
  if (!fileId) return { success: false, error: 'No current file selected.' };
  return getSavedTagsForFile(fileId); // ta fonction existante
}

/** Utilise le fileId courant (Drive) pour enregistrer les tags (array à plat) */
function updateTagsForCurrentFile(tagsFlat) {
  const fileId = getCurrentFileId_();
  if (!fileId) return { success: false, error: 'No current file selected.' };
  // réutilise ta logique existante en construisant une map simple {MIXED: [...]}
  const selectedTags = { MIXED: Array.isArray(tagsFlat) ? tagsFlat : [] };
  return saveTagsToFile(fileId, selectedTags); // ta fonction existante
}
/**
 * Update simplifié: met à jour Tags_Cache pour le fichier actif (UPSERT sur la ligne existante si possible).
 */
function updateTagsForActiveFile(tagsArray) {
  // Compatibilité arrière : redirige vers la bonne fonction Drive-aware
  return updateTagsForCurrentFile(tagsArray);
}
