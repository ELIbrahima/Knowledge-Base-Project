/**
 * @file Namer_Backend.gs
 * Contient toute la logique serveur pour la fonctionnalité "Nommer / Renommer".
 */

/**
 * Récupère les listes de configuration pour le formulaire de nommage.
 * @returns {object} Un objet contenant les listes de produits et de types de documents.
 */
function getNamerConfigData() {
  try {
    // La variable CONFIG_HUB_ID est dans le fichier Backend/Globals.gs
    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);

    // Lire l'onglet des produits dont le statut est "Active"
    const productsSheet = spreadSheet.getSheetByName('Products_DB');
    const productsData = productsSheet.getRange('A2:D' + productsSheet.getLastRow()).getValues();

    const products = productsData
      .filter(row => row[3] === 'Active') // On ne prend que les produits où la colonne D (Status) est "Active"
      .map(row => ({ code: row[0], name: row[1] })); // Formatte les données

    // Lire l'onglet des types de documents
    const docTypesSheet = spreadSheet.getSheetByName('DocTypes_DB');
    const docTypes = docTypesSheet.getRange('A2:A' + docTypesSheet.getLastRow()).getValues()
      .flat()
      .filter(name => name);

    return { products, docTypes };

  } catch (e) {
    Logger.log('Error in getNamerConfigData: ' + e.message);
    return { error: e.message };
  }
}

/**
 * Version mise en cache de getNamerConfigData() pour accélérer l’ouverture de Naming.
 * Cache 10 minutes. Utilise invalidateNamerCache() pour purger si tu modifies la DB.
 */
function getNamerConfigDataCached() {
  const cache = CacheService.getScriptCache();
  const key = 'NAMER_CONFIG_V1';
  const cached = cache.get(key);
  if (cached) {
    try { return JSON.parse(cached); } catch (_) { /* ignore */ }
  }

  const data = getNamerConfigData(); // ta fonction existante
  // si erreur, on renvoie tel quel (pas de cache en erreur)
  if (!data || data.error) return data;

  cache.put(key, JSON.stringify(data), 600); // 600s = 10 min
  return data;
}

/** Purge manuelle du cache Naming (à lancer après mise à jour des feuilles Products/DocTypes). */
function invalidateNamerCache() {
  const cache = CacheService.getScriptCache();
  cache.remove('NAMER_CONFIG_V1');
}

/**
 * Construit le nom de fichier final en se basant sur la règle et les données fournies.
 * @param {object} formData Un objet contenant les choix du formulaire.
 * @returns {object} Un objet contenant le nom final ou une erreur.
 */
function generateFinalName(formData) {
  try {
    const { rule, contextCode, docType, descriptor, version } = formData;

    if (!descriptor || descriptor.trim() === '') {
      throw new Error("The 'Descriptor' field cannot be empty.");
    }

    const cleanDescriptor = descriptor.trim().replace(/\s+/g, '-');
    let finalName = "";

    switch (rule) {
      case 'event':
        // Pour un document événementiel, on récupère la date de création du fichier.
        const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
        const file = DriveApp.getFileById(spreadsheet.getId());
        const creationDate = file.getDateCreated();
        const dateString = Utilities.formatDate(creationDate, Session.getScriptTimeZone(), "yyyyMMdd");
        finalName = `${dateString}_${contextCode}_${docType}_${cleanDescriptor}`;
        break;

      case 'general':
        finalName = `${contextCode}_${docType}_${cleanDescriptor}`;
        break;

      case 'evolving':
      default:
        if (!version || version.trim() === '') {
          throw new Error("The 'Version' field is required for an Evolving document.");
        }
        const cleanVersion = version.trim();
        // La version est bien à la fin, comme demandé
        finalName = `${contextCode}_${docType}_${cleanDescriptor}_${cleanVersion}`;
        break;
    }

    return { success: true, fileName: finalName };

  } catch (e) {
    Logger.log("Error in generateFinalName: " + e.message);
    return { success: false, error: e.message };
  }
}
/**
 * Renomme la feuille de calcul active avec le nom fourni.
 * @param {string} newName - Le nouveau nom complet du fichier.
 * @returns {object} Un objet indiquant le succès ou l'échec.
 */
function renameActiveDocument(newName) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    spreadsheet.rename(newName);
    return { success: true, message: 'File successfully renamed to:\n\n' + newName };
  } catch (e) {
    Logger.log("Error in renameActiveDocument: " + e.message);
    return { success: false, error: e.message };
  }
}
/**
 * NOUVELLE VERSION ROBUSTE : Génère le nom, renomme le fichier ET l'enregistre dans le registre.
 * Cette version trouve les colonnes par leur nom et est insensible à leur ordre.
 */
function nameAndRegisterDocument(formData) {
    const lock = LockService.getDocumentLock();
    lock.waitLock(20000); // 20s

    try {
        const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
        const registrySheet = spreadSheet.getSheetByName('Registry_DB');

        // --- 1) Génération du nom de BASE ---
        const { rule, contextCode, docType, descriptor, version } = formData;
        if (!descriptor || descriptor.trim() === '') {
            throw new Error("The 'Descriptor' field cannot be empty.");
        }
        const cleanDescriptor = descriptor.trim().replace(/\s+/g, '-');

        let finalNameBase = ""; // Nom SANS le suffixe de gouvernance
        let docDate = null;     // string yyyy-MM-dd (pour registry)
        let docVersion = null;  // string (pour registry)

        const fileId = getCurrentFileId_();
        if (!fileId) throw new Error("No current fileId found in properties.");

        switch (rule) {
            case 'event': {
                const fileForDate = DriveApp.getFileById(fileId);
                const creationDate = fileForDate.getDateCreated();
                docDate = Utilities.formatDate(creationDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
                finalNameBase = `${docDate.replace(/-/g, '')}_${contextCode}_${docType}_${cleanDescriptor}`;
                break;
            }
            case 'general': {
                finalNameBase = `${contextCode}_${docType}_${cleanDescriptor}`;
                break;
            }
            case 'evolving':
            default: {
                if (!version || version.trim() === '') {
                    throw new Error("The 'Version' field is required.");
                }
                docVersion = version.trim();
                finalNameBase = `${contextCode}_${docType}_${cleanDescriptor}_${docVersion}`;
                break;
            }
        }

        // --- 2) Construction du nom FINAL (Base + Suffixe) ---
        
        // On lit le suffixe de gouvernance existant DEPUIS LE REGISTRE
        const governanceSuffix = buildGovSuffixFromRegistry_(fileId); 
        
        // On combine le NOUVEAU nom de base avec l'ANCIEN suffixe
        const finalNameWithSuffix = finalNameBase + governanceSuffix;

        // --- 3) Renommage du fichier (une seule fois) ---
        renameCurrentFile_(finalNameWithSuffix); // Utilise la fonction de Code.gs

        // --- 4) UPSERT dans Registry_DB ---
        const lastCol = registrySheet.getLastColumn();
        const headers = registrySheet.getRange(1, 1, 1, lastCol).getValues()[0];

        function colIndex(name) {
            const i = headers.indexOf(name);
            return i === -1 ? -1 : i + 1; // 1-based for Range
        }

        const cUniqueId = colIndex('Unique_ID');
        const cFileId = colIndex('File_ID_Drive');
        const cFileName = colIndex('File_Name');
        const cProductCode = colIndex('Product_Code');
        const cNamingType = colIndex('Naming_Type');
        const cDocDate = colIndex('Document_Date');
        const cVersion = colIndex('Version');
        const cCreationDate = colIndex('Creation_Date');
        const cTagsCache = colIndex('Tags_Cache');
        const cUpdatedAt = colIndex('Updated_At');

        if (cFileId === -1) {
            throw new Error("Registry_DB must contain a 'File_ID_Drive' column.");
        }
        if (cFileName === -1) {
            throw new Error("Registry_DB must contain a 'File_Name' column.");
        }

        const lastRow = registrySheet.getLastRow();
        let existingRow = -1;
        if (lastRow >= 2) {
            const fileIdColRange = registrySheet.getRange(2, cFileId, lastRow - 1, 1).getValues();
            for (let i = 0; i < fileIdColRange.length; i++) {
                if (String(fileIdColRange[i][0]) === fileId) {
                    existingRow = 2 + i; // vraie ligne (1-based)
                    break;
                }
            }
        }

        const now = new Date();

        if (existingRow !== -1) {
            // --- UPDATE existant ---
            // On sauvegarde le nom COMPLET (avec suffixe)
            if (cFileName !== -1) registrySheet.getRange(existingRow, cFileName).setValue(finalNameWithSuffix);
            if (cProductCode !== -1) registrySheet.getRange(existingRow, cProductCode).setValue(contextCode);
            if (cNamingType !== -1) registrySheet.getRange(existingRow, cNamingType).setValue(rule);
            if (cDocDate !== -1) registrySheet.getRange(existingRow, cDocDate).setValue(docDate);
            if (cVersion !== -1) registrySheet.getRange(existingRow, cVersion).setValue(docVersion);
            if (cUpdatedAt !== -1) registrySheet.getRange(existingRow, cUpdatedAt).setValue(now);

        } else {
            // --- INSERT nouvelle ligne ---
            const row = new Array(headers.length).fill('');
            function setIfExists(colIdx, value) {
                if (colIdx !== -1) row[colIdx - 1] = value;
            }
            setIfExists(cUniqueId, lastRow);
            setIfExists(cFileId, fileId);
            setIfExists(cFileName, finalNameWithSuffix); // Sauvegarde nom COMPLET
            setIfExists(cProductCode, contextCode);
            setIfExists(cNamingType, rule);
            setIfExists(cDocDate, docDate);
            setIfExists(cVersion, docVersion);
            setIfExists(cCreationDate, now);
            setIfExists(cUpdatedAt, now);
            registrySheet.appendRow(row);
        }
        
        invalidateSearchCache_();

        return { success: true, message: 'File successfully renamed and registered:\n\n' + finalNameWithSuffix };

    } catch (e) {
        Logger.log("Error in nameAndRegisterDocument (UPSERT): " + e.message);
        return { success: false, error: e.message };
    } finally {
        try { lock.releaseLock(); } catch (_) { }
    }
}

/** Nommer + enregistrer POUR UN FILE ID DONNÉ (utilisé par le bouton Quick Naming) */
function nameAndRegisterDocumentForFile(fileId, formData) {
    const lock = LockService.getDocumentLock();
    lock.waitLock(20000);
    try {
        if (!fileId) throw new Error("No fileId");

        const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
        const registrySheet = spreadSheet.getSheetByName('Registry_DB');

        // --- 1) Génération du nom de BASE ---
        const { rule, contextCode, docType, descriptor, version } = formData;
        if (!descriptor || descriptor.trim() === '') {
            throw new Error("The 'Descriptor' field cannot be empty.");
        }
        const cleanDescriptor = descriptor.trim().replace(/\s+/g, '-');

        let finalNameBase = ""; // Nom SANS le suffixe de gouvernance
        let docDate = null;
        let docVersion = null;

        switch (rule) {
            case 'event': {
                const fileForDate = DriveApp.getFileById(fileId);
                const creationDate = fileForDate.getDateCreated();
                docDate = Utilities.formatDate(creationDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
                finalNameBase = `${docDate.replace(/-/g, '')}_${contextCode}_${docType}_${cleanDescriptor}`;
                break;
            }
            case 'general': {
                finalNameBase = `${contextCode}_${docType}_${cleanDescriptor}`;
                break;
            }
            case 'evolving':
            default: {
                if (!version || version.trim() === '') {
                    throw new Error("The 'Version' field is required.");
                }
                docVersion = version.trim();
                finalNameBase = `${contextCode}_${docType}_${cleanDescriptor}_${docVersion}`;
                break;
            }
        }

        // --- 2) Construction du nom FINAL (Base + Suffixe) ---
        
        // On lit le suffixe de gouvernance existant DEPUIS LE REGISTRE
        const governanceSuffix = buildGovSuffixFromRegistry_(fileId);
        
        // On combine le NOUVEAU nom de base avec l'ANCIEN suffixe
        const finalNameWithSuffix = finalNameBase + governanceSuffix;

        // --- 3) Renommage du fichier (une seule fois) ---
        DriveApp.getFileById(fileId).setName(finalNameWithSuffix);
        
        // --- 4) UPSERT dans Registry_DB ---
        const lastCol = registrySheet.getLastColumn();
        const headers = registrySheet.getRange(1, 1, 1, lastCol).getValues()[0];

        function colIndex(name) {
            const i = headers.indexOf(name);
            return i === -1 ? -1 : i + 1;
        }

        const cUniqueId = colIndex('Unique_ID');
        const cFileId = colIndex('File_ID_Drive');
        const cFileName = colIndex('File_Name');
        const cProductCode = colIndex('Product_Code');
        const cNamingType = colIndex('Naming_Type');
        const cDocDate = colIndex('Document_Date');
        const cVersion = colIndex('Version');
        const cCreationDate = colIndex('Creation_Date');
        const cUpdatedAt = colIndex('Updated_At');

        if (cFileId === -1 || cFileName === -1) {
            throw new Error("Registry_DB must contain 'File_ID_Drive' and 'File_Name'.");
        }

        const lastRow = registrySheet.getLastRow();
        let existingRow = -1;
        if (lastRow >= 2) {
            const fileIdColRange = registrySheet.getRange(2, cFileId, lastRow - 1, 1).getValues();
            for (let i = 0; i < fileIdColRange.length; i++) {
                if (String(fileIdColRange[i][0]) === fileId) {
                    existingRow = 2 + i;
                    break;
                }
            }
        }

        const now = new Date();

        if (existingRow !== -1) {
            // --- UPDATE ---
            if (cFileName !== -1) registrySheet.getRange(existingRow, cFileName).setValue(finalNameWithSuffix);
            if (cProductCode !== -1) registrySheet.getRange(existingRow, cProductCode).setValue(contextCode);
            if (cNamingType !== -1) registrySheet.getRange(existingRow, cNamingType).setValue(rule);
            if (cDocDate !== -1) registrySheet.getRange(existingRow, cDocDate).setValue(docDate);
            if (cVersion !== -1) registrySheet.getRange(existingRow, cVersion).setValue(docVersion);
            if (cUpdatedAt !== -1) registrySheet.getRange(existingRow, cUpdatedAt).setValue(now);
        } else {
            // --- INSERT ---
            const row = new Array(headers.length).fill('');
            function setIfExists(ci, v) { if (ci !== -1) row[ci - 1] = v; }
            setIfExists(cUniqueId, lastRow);
            setIfExists(cFileId, fileId);
            setIfExists(cFileName, finalNameWithSuffix); // Sauvegarde nom COMPLET
            setIfExists(cProductCode, contextCode);
            setIfExists(cNamingType, rule);
            setIfExists(cDocDate, docDate);
            setIfExists(cVersion, docVersion);
            setIfExists(cCreationDate, now);
            setIfExists(cUpdatedAt, now);
            registrySheet.appendRow(row);
        }

        if (typeof invalidateSearchCache_ === 'function') {
            try { invalidateSearchCache_(); } catch (_) { }
        }

        return { success: true, message: 'File successfully renamed and registered:\n\n' + finalNameWithSuffix };
    } catch (e) {
        Logger.log("Error in nameAndRegisterDocumentForFile: " + e.message);
        return { success: false, error: e.message };
    } finally {
        try { lock.releaseLock(); } catch (_) { }
    }
}

// --- Helpers robustes pour suffixe gouvernance (fin de nom) ---

// Lit les valeurs autorisées depuis Tags_DB (via ton cache existant)
function getAllowedGovValues_() {
  // Utilise ton existant : getGovernanceInitDataCached() -> { success, options:{ DOCUMENT_STATUS:[], CONFIDENTIALITY:[] } }
  var init = (typeof getGovernanceInitDataCached === 'function')
    ? getGovernanceInitDataCached()
    : getGovernanceInitDataCombined();

  var statuses = (init && init.options && init.options.DOCUMENT_STATUS) || [];
  var confs    = (init && init.options && init.options.CONFIDENTIALITY) || [];
  // Nettoyage trim
  statuses = statuses.map(function(s){ return String(s || '').trim(); });
  confs    = confs.map(function(s){ return String(s || '').trim(); });
  return { statuses: statuses, confs: confs };
}

// Normalisation pour comparer sans se faire piéger par points/espaces/casse
function _normGovToken_(s) {
  return String(s || '')
    .toUpperCase()
    .replace(/\./g, '')   // retire les points
    .replace(/\s+/g, ' ') // espaces multiples -> simple espace
    .trim();
}
// Retire en fin de nom tout suffixe gouvernance reconnu (0, 1 ou 2 crochets)
function stripGovSuffix_(name) {
  if (!name) return name;
  var allowed = getAllowedGovValues_(); // {statuses: [...], confs: [...]}

  // On va retirer itérativement les tokens [ ... ] en fin de nom
  var baseName = String(name).trim();
  var changed = true;

  while (changed) {
    changed = false;
    
    // ❗️ LA VRAIE CORRECTION EST ICI : [_\s]*
    // ❗️ Cherche "zéro ou plusieurs espaces OU underscores" avant le crochet
    var match = baseName.match(/[_\s]*\[([^\]]+)\]$/);
    
    if (!match) {
      break; // Plus de tags à la fin
    }

    var tokenInBracket = match[1]; // Ce qu'il y a dans le crochet (ex: "IND. APPS INT")
    var nTok = _normGovToken_(tokenInBracket); // Normalisé (ex: "IND APPS INT")

    // Est-ce un status ou une conf connue (en normalisé) ?
    var isStatus = allowed.statuses.some(function(s){ return _normGovToken_(s) === nTok; });
    var isConf = allowed.confs.some(function(s){ return _normGovToken_(s) === nTok; });

    if (isStatus || isConf) {
      // C'est un tag de gouvernance reconnu. On le retire.
      // On retire tout le match (y compris l'espace/underscore avant)
      baseName = baseName.substring(0, match.index);
      changed = true; // On continue la boucle, peut-être qu'il y a un autre tag avant
    }
  }
  return baseName.trim(); // Renvoie le nom nettoyé
}
// Construit " [STATUS][CONF]" à partir de Tags_Cache exacts
function buildGovSuffixFromRegistry_(fileId) {
  var ss  = SpreadsheetApp.openById(CONFIG_HUB_ID);
  var reg = ss.getSheetByName('Registry_DB');
  var headers = reg.getRange(1,1,1,reg.getLastColumn()).getValues()[0];

  function idx(name){ var i=headers.indexOf(name); return i===-1 ? -1 : i+1; }
  var cFileId = idx('File_ID_Drive');
  var cTags   = idx('Tags_Cache');
  if (cFileId < 1 || cTags < 1) return '';

  var lastRow = reg.getLastRow();
  if (lastRow < 2) return '';

  var ids = reg.getRange(2, cFileId, lastRow-1, 1).getValues();
  var row = -1;
  for (var i=0;i<ids.length;i++){
    if (String(ids[i][0]) === String(fileId)) { row = 2+i; break; }
  }
  if (row === -1) return '';

  var tagsStr = String(reg.getRange(row, cTags).getValue() || '');
  var arr = tagsStr ? tagsStr.split(',').map(function(s){return String(s).trim();}).filter(Boolean) : [];

  var allowed = getAllowedGovValues_();
  var status = '';
  var conf   = '';

  // On matche en normalisant pour tolérer points/casse/espaces
  arr.forEach(function(t){
    var nt = _normGovToken_(t);
    if (!status && allowed.statuses.some(function(s){ return _normGovToken_(s) === nt; })) status = t; // garde la forme EXACTE dans Tags_Cache
    if (!conf   && allowed.confs.some(function(s){    return _normGovToken_(s) === nt; })) conf   = t;
  });

  var parts = [];
  if (status) parts.push('[' + status + ']');
  if (conf)   parts.push('[' + conf   + ']');
  return parts.length ? (' ' + parts.join('')) : '';
}

// Applique le suffixe de fin et synchronise File_Name (remplace toujours proprement)
function applyGovernanceEndingAndSync_(fileId) {
  var file = DriveApp.getFileById(fileId);
  var current = file.getName();
  var base = stripGovSuffix_(current);
  var suffix = buildGovSuffixFromRegistry_(fileId);
  var final = base + suffix;
  if (final !== current) file.setName(final);

  // MAJ File_Name dans Registry_DB
  var ss  = SpreadsheetApp.openById(CONFIG_HUB_ID);
  var reg = ss.getSheetByName('Registry_DB');
  var headers = reg.getRange(1,1,1,reg.getLastColumn()).getValues()[0];

  function idx(name){ var i=headers.indexOf(name); return i===-1 ? -1 : i+1; }
  var cFileId   = idx('File_ID_Drive');
  var cFileName = idx('File_Name');
  if (cFileId < 1 || cFileName < 1) return;

  var lastRow = reg.getLastRow();
  if (lastRow < 2) return;

  var ids = reg.getRange(2, cFileId, lastRow-1, 1).getValues();
  for (var i=0;i<ids.length;i++){
    if (String(ids[i][0]) === String(fileId)) {
      reg.getRange(2+i, cFileName).setValue(final);
      break;
    }
  }
}














