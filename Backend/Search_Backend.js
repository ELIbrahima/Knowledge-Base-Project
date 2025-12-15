/**
 * @file Search_Backend.gs
 * Contient la logique serveur pour la fonctionnalité de Recherche Avancée.
 */

/**
 * Recherche dans le registre en fonction d'un mot-clé et retourne les résultats.
 * @param {string} keyword - Le mot-clé à rechercher.
 * @returns {object} Un objet contenant les résultats ou une erreur.
 */

function adminInvalidateSearchCache() {
  invalidateSearchCache_();
}


function searchFilesByKeyword(keyword) {
  try {
    if (!keyword || keyword.trim() === '') {
      return { success: true, results: [] }; // Retourne un résultat vide si la recherche est vide
    }

    const lowerCaseKeyword = keyword.toLowerCase();

    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const registrySheet = spreadSheet.getSheetByName('Registry_DB');
    const data = registrySheet.getDataRange().getValues();
    const headers = data.shift(); // Sépare la ligne d'en-tête

    const fileNameIndex = headers.indexOf('File_Name');
    const fileIdIndex = headers.indexOf('File_ID_Drive');

    if (fileNameIndex === -1 || fileIdIndex === -1) {
      throw new Error("Colonnes 'File_Name' ou 'File_ID_Drive' introuvables dans Registry_DB.");
    }

    const results = [];
    data.forEach(row => {
      const fileName = row[fileNameIndex];
      // Recherche insensible à la casse
      if (fileName && fileName.toLowerCase().includes(lowerCaseKeyword)) {
        results.push({
          name: fileName,
          id: row[fileIdIndex]
        });
      }
    });

    return { success: true, results: results };

  } catch (e) {
    Logger.log("Error in searchFilesByKeyword: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * FONCTION DE TEST
 * Appelle notre vraie fonction de recherche avec un mot-clé prédéfini.
 */
function testMySearch() {
  // Mettez ici un mot qui se trouve dans un de vos noms de fichiers de test
  const keywordToTest = "Configuration-Tool"; 

  const searchResult = searchFilesByKeyword(keywordToTest);

  // Affiche le résultat dans le journal pour qu'on puisse le voir
  Logger.log(searchResult);
}

/**
 * NOUVELLE FONCTION 25/09/2025
 * Recherche dans le registre en combinant un mot-clé et des filtres par tags.
 * @param {object} searchCriteria - Un objet contenant le mot-clé et les tags.
 * @returns {object} Un objet contenant les résultats.
 */
/**
 * NOUVELLE VERSION : Recherche dans le registre en combinant plusieurs mots-clés et des filtres par tags.
 * @param {object} searchCriteria - Un objet contenant le mot-clé et les tags.
 * @returns {object} Un objet contenant les résultats.
 */
function advancedSearch(searchCriteria) {
  try {
    const keywordString = searchCriteria.keyword || "";
    const selectedTags = searchCriteria.tags || [];
    
    if (keywordString.trim() === '' && selectedTags.length === 0) {
      return { success: true, results: [] };
    }

    // --- MODIFICATION CI-DESSOUS ---
    // On découpe la recherche en mots-clés individuels
    const keywords = keywordString.toLowerCase().split(/\s+/).filter(kw => kw);
    // --- FIN DE LA MODIFICATION ---

    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const registrySheet = spreadSheet.getSheetByName('Registry_DB');
    const data = registrySheet.getDataRange().getValues();
    const headers = data.shift();

    const fileNameIndex = headers.indexOf('File_Name');
    const fileIdIndex = headers.indexOf('File_ID_Drive');
    const tagsCacheIndex = headers.indexOf('Tags_Cache');

    if (fileNameIndex === -1 || fileIdIndex === -1 || tagsCacheIndex === -1) {
      throw new Error("Colonnes requises introuvables dans Registry_DB.");
    }

    const results = [];
    data.forEach(row => {
      const fileName = row[fileNameIndex];
      const fileTags = row[tagsCacheIndex] ? row[tagsCacheIndex].split(',') : [];

      // --- MODIFICATION CI-DESSOUS ---
      // Condition 1 : TOUS les mots-clés doivent être présents dans le nom de fichier
      const keywordMatch = keywords.every(kw => fileName && fileName.toLowerCase().includes(kw));
      // --- FIN DE LA MODIFICATION ---

      // Condition 2 : Tous les tags sélectionnés doivent être présents dans les tags du fichier
      const tagsMatch = selectedTags.every(selectedTag => fileTags.includes(selectedTag));

      if (keywordMatch && tagsMatch) {
        results.push({
          name: fileName,
          id: row[fileIdIndex]
        });
      }
    });

    return { success: true, results: results };

  } catch (e) {
    Logger.log("Error in advancedSearch: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Regroupe les données d'init pour Search (tags + ordre).
 * On réutilise getTagsConfigData() du Tagger (déjà filtré des catégories de gouvernance).
 */
function getSearchInitDataCombined() {
  // Si tu préfères éviter la dépendance, tu peux lire Tags_DB ici.
  var data = getTagsConfigData(); // { success, tags, order }
  return data;
}

/**
 * Version mise en cache (5 minutes) pour éviter de relire les feuilles à chaque onglet.
 */
function getSearchInitDataCached() {
  var cache = CacheService.getScriptCache();
  var key = 'search_init_v1';
  var cached = cache.get(key);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  var fresh = getSearchInitDataCombined();
  try { cache.put(key, JSON.stringify(fresh), 300 /*sec*/); } catch (e) {}
  return fresh;
}

/** Cache keys */
const SEARCH_CACHE_KEY = 'REGISTRY_SEARCH_INDEX_V1';

/** Invalider le cache (à appeler après rename/tags/governance updates) */
function invalidateSearchCache_() {
  try { CacheService.getScriptCache().remove(SEARCH_CACHE_KEY); } catch (e) {}
}

/** Lit headers dynamiquement */
function getRegistryHeaders_(sheet) {
  return sheet.getRange(1,1,1, sheet.getLastColumn()).getValues()[0];
}

/** Retourne [startRow, numRows] sans getDataRange() inutile */
function getRegistryDataRange_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null; // pas de données
  return { startRow: 2, numRows: lastRow - 1 };
}

/** Construit un snapshot minimal: id, name, nameLower, tags (array) */
function buildSearchIndex_() {
  const ss = SpreadsheetApp.openById(CONFIG_HUB_ID);
  const sheet = ss.getSheetByName('Registry_DB');
  const rangeInfo = getRegistryDataRange_(sheet);
  if (!rangeInfo) return { rows: [], ts: Date.now() };

  const headers = getRegistryHeaders_(sheet);
  const colId = headers.indexOf('File_ID_Drive');
  const colName = headers.indexOf('File_Name');
  const colTags = headers.indexOf('Tags_Cache');
  if (colId === -1 || colName === -1 || colTags === -1) {
    throw new Error("Registry_DB missing columns: File_ID_Drive / File_Name / Tags_Cache");
  }

  // --- normalise: extrait l'ID pur depuis URL/ID/texte quelconque ---
  function extractId(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    // /file/d/ID/...
    let m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (m) return m[1];
    // open?id=ID
    m = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m) return m[1];
    // déjà un ID (pas d'espace, pas de slash)
    if (/^[a-zA-Z0-9_-]+$/.test(s)) return s;
    return s; // dernier recours (mais évite ça)
  }

  const values = sheet.getRange(rangeInfo.startRow, 1, rangeInfo.numRows, headers.length).getValues();
  const rows = values.map(r => {
    const name = String(r[colName] || '');
    const idRaw = r[colId];
    const id = extractId(idRaw);
    const tagsStr = String(r[colTags] || '');
    const tags = tagsStr ? tagsStr.split(',').map(s => s.trim()).filter(Boolean) : [];
    return { id, name, nameLower: name.toLowerCase(), tags };
  });

  return { rows, ts: Date.now() };
}


/** Récupère le snapshot en cache (TTL ~10 min) */
function getSearchIndexCached_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(SEARCH_CACHE_KEY);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const snap = buildSearchIndex_();
  try { cache.put(SEARCH_CACHE_KEY, JSON.stringify(snap), 600); } catch (e) {}
  return snap;
}

/**
 * Nouvelle recherche paginée (50 par défaut)
 * @param {{keyword:string,tags:string[]}} searchCriteria
 * @param {string|null} pageToken encodé base64 (offset)
 * @param {number} pageSize
 * @returns {{success:boolean, results:Array<{id,name}>, total:number, nextPageToken?:string, tookMs:number}}
 */
function advancedSearchPaged(searchCriteria, pageToken, pageSize) {
  const t0 = Date.now();
  try {
    const kwStr = (searchCriteria && searchCriteria.keyword || '').toLowerCase().trim();
    const tagsSel = (searchCriteria && searchCriteria.tags) || [];
    const keywords = kwStr ? kwStr.split(/\s+/).filter(Boolean) : [];

    const snap = getSearchIndexCached_();
    let list = snap.rows;

    if (keywords.length) {
      list = list.filter(r => keywords.every(kw => r.nameLower.includes(kw)));
    }
    if (tagsSel.length) {
      list = list.filter(r => tagsSel.every(tag => r.tags.includes(tag)));
    }

    const total = list.length;

    const size = Math.min(Math.max(Number(pageSize) || 50, 1), 200);
    const offset = pageToken ? (Number(Utilities.newBlob(Utilities.base64Decode(pageToken)).getDataAsString()) || 0) : 0;

    const slice = list.slice(offset, offset + size).map(r => ({ id: r.id, name: r.name }));
    const nextOffset = offset + size;
    const nextPageToken = nextOffset < total ? Utilities.base64Encode(String(nextOffset)) : null;

    return {
      success: true,
      results: slice,
      total: total,
      nextPageToken: nextPageToken || undefined,
      tookMs: Date.now() - t0
    };
  } catch (e) {
    return { success: false, error: e.message || String(e), tookMs: Date.now() - t0 };
  }
}


