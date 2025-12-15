/**
 * @file Governance_Backend.gs
 * Contient la logique serveur pour la fonctionnalité "Set Governance".
 */

/**
 * Récupère les options de gouvernance (Statut et Confidentialité) depuis le fichier de configuration.
 * @returns {object} Un objet contenant les listes pour le statut et la confidentialité.
 */
function getGovernanceOptions() {
  try {
    const spreadSheet = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const tagsSheet = spreadSheet.getSheetByName('Tags_DB');
    const tagsData = tagsSheet.getRange('A2:B' + tagsSheet.getLastRow()).getValues();

    const governanceOptions = {
      DOCUMENT_STATUS: [],
      CONFIDENTIALITY: []
    };

    tagsData.forEach(row => {
      const category = row[0].trim();
      const value = row[1];

      if (category === 'DOCUMENT_STATUS') {
        governanceOptions.DOCUMENT_STATUS.push(value);
      } else if (category === 'CONFIDENTIALITY') {
        governanceOptions.CONFIDENTIALITY.push(value);
      }
    });

    // LIGNE AJOUTÉE POUR LA VÉRIFICATION
    Logger.log(governanceOptions);

    return { success: true, options: governanceOptions };

  } catch (e) {
    Logger.log("Error in getGovernanceOptions: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Sauvegarde le statut et la confidentialité dans le registre.
 * @param {string} fileId L'ID du fichier.
 * @param {object} governanceData Un objet avec le statut et la confidentialité.
 */
function saveGovernanceData(fileId, governanceData) {
  try {
    // 1) ID courant (priorité à l’ID stocké par l’UI)
    fileId = getCurrentFileId_() || fileId;
    if (!fileId) throw new Error("No current file selected.");

    // 2) Accès au Registry
    const ss  = SpreadsheetApp.openById(CONFIG_HUB_ID);
    const reg = ss.getSheetByName('Registry_DB');
    const data = reg.getDataRange().getValues();
    const headers = data.shift(); // 1ère ligne = entêtes

    const cFileId = headers.indexOf('File_ID_Drive');
    const cTags   = headers.indexOf('Tags_Cache');
    if (cFileId === -1 || cTags === -1) {
      throw new Error("Colonnes requises introuvables dans Registry_DB.");
    }

    // 3) Trouver la ligne du fichier
    let rowToUpdate = -1;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][cFileId]) === String(fileId)) {
        rowToUpdate = i + 2; // offset entête -> ligne réelle (1-based)
        break;
      }
    }
    if (rowToUpdate === -1) {
      throw new Error("Ce fichier doit d'abord être nommé avec l'Outil de Nommage.");
    }

    // 4) Lire l’existant dans Tags_Cache
    const existingStr = String(data[rowToUpdate - 2][cTags] || '');
    let tagsArray = existingStr
      ? existingStr.split(',').map(s => s.trim()).filter(Boolean)
      : [];

    // 5) Préparer les listes de gouvernance (pour retirer proprement les anciens)
    const allStatus = (governanceData && governanceData.allStatusOptions) || [];
    const allConf   = (governanceData && governanceData.allConfidentialityOptions) || [];

    // 6) Retirer les anciens tags de gouvernance uniquement (ne touche pas aux autres tags business)
    tagsArray = tagsArray.filter(t => !allStatus.includes(t) && !allConf.includes(t));

    // 7) Ajouter les nouveaux si fournis (avec trim + sans doublon)
    const newStatus = (governanceData && typeof governanceData.status === 'string')
      ? governanceData.status.trim() : null;
    const newConf = (governanceData && typeof governanceData.confidentiality === 'string')
      ? governanceData.confidentiality.trim() : null;

    if (newStatus) tagsArray.push(newStatus);
    if (newConf)   tagsArray.push(newConf);

    // Anti-doublons (en préservant l’ordre d’insertion)
    const seen = new Set();
    tagsArray = tagsArray.filter(t => {
      if (seen.has(t)) return false;
      seen.add(t);
      return true;
    });

    // 8) Écrire Tags_Cache normalisé (format inchangé: séparateur comma sans espace)
    reg.getRange(rowToUpdate, cTags + 1).setValue(tagsArray.join(','));

    // 9) Invalider le cache de recherche pour refléter immédiatement le nouveau set de tags
    try { invalidateSearchCache_(); } catch (_) {}
    applyGovernanceEndingAndSync_(fileId);
    // ✅ AUCUN renommage ici : plus d’appel à un bandeau, filigrane, ou rebuildName...
    return { success: true, message: "Gouvernance sauvegardée avec succès !" };

  } catch (e) {
    Logger.log("Error in saveGovernanceData: " + e.message);
    return { success: false, error: e.message };
  }
}

/** Reprend le nom réel du fichier dans Drive et le reflète dans Registry_DB.File_Name */
function syncRegistryFileName_(fileId){
  var ss = SpreadsheetApp.openById(CONFIG_HUB_ID);
  var reg = ss.getSheetByName('Registry_DB');
  var headers = reg.getRange(1,1,1,reg.getLastColumn()).getValues()[0];

  function col(name){ var i = headers.indexOf(name); return (i === -1) ? -1 : (i+1); }

  var cFileId    = col('File_ID_Drive');
  var cFileName  = col('File_Name');
  var cUpdatedAt = col('Updated_At');

  if (cFileId === -1 || cFileName === -1) throw new Error("Registry_DB must contain File_ID_Drive and File_Name.");

  var lastRow = reg.getLastRow();
  if (lastRow < 2) return;

  var ids = reg.getRange(2, cFileId, lastRow - 1, 1).getValues();
  var row = -1;
  for (var i=0;i<ids.length;i++){
    if (String(ids[i][0]) === String(fileId)) { row = 2 + i; break; }
  }
  if (row === -1) return;

  var driveName = DriveApp.getFileById(fileId).getName();
  reg.getRange(row, cFileName).setValue(driveName);
  if (cUpdatedAt !== -1) reg.getRange(row, cUpdatedAt).setValue(new Date());
}

/**
 * NOUVELLE FONCTION (UTILITAIRE)
 * Récupère l'ID du document actuellement actif.
 */
function getActiveDocumentId() {
  var id = getCurrentFileId_();
  if (!id) throw new Error("No current file selected. Please open the add-on from Drive.");
  return id;
}


/**
 * NOUVELLE FONCTION
 * Récupère les tags de gouvernance déjà sauvegardés pour un fichier donné.
 * @param {string} fileId L'ID du fichier à inspecter.
 * @returns {object} Un objet contenant le statut et la confidentialité sauvegardés.
 */
function getSavedGovernanceForFile(fileId) {
  try {
    // *** IMPORTANT : on force l’ID du fichier courant ***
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

    const savedTagsArray = savedTagsString ? savedTagsString.split(',').map(tag => tag.trim()) : [];
    const savedGovernance = { status: null, confidentiality: null };

    // On lit toutes les options possibles pour les identifier
    const allOptions = getGovernanceOptions().options;

    savedTagsArray.forEach(tag => {
      if (allOptions.DOCUMENT_STATUS.includes(tag)) {
        savedGovernance.status = tag;
      } else if (allOptions.CONFIDENTIALITY.includes(tag)) {
        savedGovernance.confidentiality = tag;
      }
    });

    return { success: true, saved: savedGovernance };
  } catch (e) {
    Logger.log("Error in getSavedGovernanceForFile: " + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * NOUVELLE FONCTION
 * Met à jour le document actif (Doc ou Sheet) avec un bandeau de statut visuel.
 * @param {string} fileId L'ID du fichier à modifier.
 * @param {string} status Le statut à afficher (ex: "Draft", "Approved").
 */
function updateDocumentStatusBanner(fileId, status) {
  // Définit les styles pour chaque statut
  const statusStyles = {
    'Draft': { color: '#ffffff', background: '#d93025' }, // Blanc sur Rouge
    'In Review': { color: '#202124', background: '#ff9800' }, // Noir sur Orange
    'Approved': { color: '#ffffff', background: '#1e8e3e' }, // Blanc sur Vert
    'Archived': { color: '#5f6368', background: '#e8eaed' }  // Gris sur Gris clair
  };

  const style = statusStyles[status];
  if (!style) return; // Ne fait rien si le statut n'est pas reconnu

  try {
    // ESSAI 1 : Le fichier est-il un Google Doc ?
    const doc = DocumentApp.openById(fileId);
    const header = doc.getHeader() || doc.addHeader();
    header.clear(); // Nettoie l'ancien bandeau
    const paragraph = header.appendParagraph(status.toUpperCase());
    paragraph.setAttributes({
      [DocumentApp.Attribute.BACKGROUND_COLOR]: style.background,
      [DocumentApp.Attribute.FOREGROUND_COLOR]: style.color,
      [DocumentApp.Attribute.BOLD]: true,
      [DocumentApp.Attribute.HORIZONTAL_ALIGNMENT]: DocumentApp.HorizontalAlignment.CENTER,
    });
    return; // Succès, on s'arrête là

  } catch (e) {
    // Si ce n'est pas un Doc, on continue
  }

  try {
    // ESSAI 2 : Le fichier est-il un Google Sheet ?
    const sheet = SpreadsheetApp.openById(fileId).getSheets()[0];
    // On nettoie un éventuel ancien bandeau en supprimant la première ligne si elle est gelée
    if (sheet.getFrozenRows() >= 1) {
      sheet.deleteRow(1);
    }
    sheet.insertRowBefore(1);
    const range = sheet.getRange("A1");
    range.setValue(status.toUpperCase());
    range.setBackground(style.background);
    range.setFontColor(style.color);
    range.setFontWeight('bold');
    range.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);

    // Fusionne les cellules pour un bandeau complet (optionnel, mais plus propre)
    const lastColumn = sheet.getLastColumn();
    if (lastColumn > 1) {
      sheet.getRange(1, 1, 1, lastColumn).merge();
    }

  } catch (e) {
    // Si ce n'est ni un Doc ni un Sheet, on ne fait rien
    Logger.log("Le fichier n'est ni un Google Doc ni un Google Sheet. Impossible d'ajouter un bandeau.");
  }
}

/**
 * NOUVELLE FONCTION
 * Met à jour un Google Doc avec un filigrane de confidentialité.
 * @param {string} fileId L'ID du fichier à modifier.
 * @param {string} confidentiality Le niveau de confidentialité choisi.
 */
function updateConfidentialityWatermark(fileId, confidentiality) {
  // On définit quels niveaux de confidentialité déclenchent un filigrane.
  // Pour l'instant, on peut mettre le plus élevé, mais c'est facile à étendre.
  const levelsWithWatermark = ['Confidential']; // Mettez ici les noms exacts de votre `Tags_DB`

  try {
    // Cette fonction ne doit agir que sur les Google Docs.
    const doc = DocumentApp.openById(fileId);
    const body = doc.getBody();

    // 1. On nettoie d'abord tous les anciens filigranes pour éviter les doublons
    const existingWatermarks = body.getWatermarks();
    existingWatermarks.forEach(watermark => watermark.remove());

    // 2. Si le niveau de confidentialité choisi est dans notre liste, on ajoute le nouveau filigrane
    if (confidentiality && levelsWithWatermark.includes(confidentiality)) {
      body.addWatermark(DocumentApp.newWatermark().setText(confidentiality.toUpperCase()).build());
    }

  } catch (e) {
    // Si le fichier n'est pas un Google Doc, une erreur sera levée et nous l'ignorons.
    // C'est normal, on ne peut pas mettre de filigrane sur un Google Sheet.
    Logger.log("Le fichier n'est pas un Google Doc. Impossible d'ajouter un filigrane.");
  }
}

/** Retourne les options de gouvernance (réutilise ta fonction existante) */
function getGovernanceInitDataCombined() {
  return getGovernanceOptions(); // { success, options: { DOCUMENT_STATUS:[], CONFIDENTIALITY:[] } }
}

/** Version mise en cache (5 min) pour éviter la relecture de Tags_DB à chaque onglet */
function getGovernanceInitDataCached() {
  var cache = CacheService.getScriptCache();
  var key = 'governance_init_v1';
  var cached = cache.get(key);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  var fresh = getGovernanceInitDataCombined();
  try { cache.put(key, JSON.stringify(fresh), 300); } catch (e) {}
  return fresh;
}

/**
 * Convertit les libellés UI vers tokens propres pour le suffixe (crochets).
 * - Status : déjà en UPPERCASE (DRAFT/PUBLISHED/ARCHIVED) → on garde tel quel
 * - Confidentialité :
 *   'Ind. Apps. INT' -> 'IND_APPS_INT'
 *   'AL INT'         -> 'AL_INT'
 *   'EXT'            -> 'EXT'
 */
function normalizeGovTokens_(status, confidentiality) {
  function norm(s) {
    return (s || '').trim();
  }
  const s = norm(status);
  const c = norm(confidentiality);

  // status : s (ex: 'DRAFT', 'PUBLISHED', 'ARCHIVED')
  const S = s ? s.toUpperCase().replace(/\s+/g, '_') : '';

  // confidentiality mapping
  let C = '';
  if (c) {
    const map = {
      'IND. APPS. INT': 'IND_APPS_INT',
      'IND APPS INT':   'IND_APPS_INT',
      'AL INT':         'AL_INT',
      'EXT':            'EXT'
    };
    const key = c.toUpperCase().replace(/\s+/g, ' ').replace(/\.+/g,'').trim();
    C = map[key] || c.toUpperCase().replace(/\s+/g, '_');
  }

  return { S, C };
}

/**
 * Retire un ancien suffixe gouvernance "_[...]" en fin de nom, puis ajoute le nouveau si présent.
 * Respecte l'ordre : ... _[STATUS]_[CONF]
 */
function rebuildNameWithGovernanceSuffix_(fileId, status, confidentiality) {
  const file = DriveApp.getFileById(fileId);
  let name = file.getName();

  // 1) enlever ancien suffixe en fin de nom : _[XXXX] ou _[XXXX]_[YYYY]
  //    Pattern : underscore + [UPPER/UNDERSCORE] optionnellement 2 fois
  const suffixRe = /_(\[[A-Za-z0-9_]+\])(?:_(\[[A-Za-z0-9_]+\]))?$/;
  name = name.replace(suffixRe, ''); // si présent, on retire

  // 2) construire le nouveau suffixe (si des valeurs sont fournies)
  const { S, C } = normalizeGovTokens_(status, confidentiality);
  const parts = [];
  if (S) parts.push('[' + S + ']');
  if (C) parts.push('[' + C + ']');

  if (parts.length > 0) {
    name = name + '_' + parts.join('_');
  }

  // 3) renommer
  file.setName(name);
  // (optionnel) si c’est un Sheet : tente aussi rename Spreadsheet
  try { SpreadsheetApp.openById(fileId).rename(name); } catch (_) {}
}



