const CONFIG_HUB_ID = '1hg-oVzVzOOQxzeHfNDq_qzgmo9XvrgE-gNLzYMhXZsM';
const WEBAPP_URL    = 'https://script.google.com/a/macros/airliquide.com/s/AKfycby0EqH_HFihPmE9M9trpwnG4lbKBNf0HLARsjTnzH-9jTcrOdyrbgla3NBxsVVcV6ny6A/exec'; // ← colle ici l’URL /exec de ta Web App

/**
 * Crée le menu personnalisé à l'ouverture.
 */
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('Knowledge Manager')
      .addItem('Open Menu', 'showMainSidebar')   // <- menu unifié
      .addSeparator()
      .addItem('Naming Tool', 'showNamerSidebar')
      .addSeparator()
      .addItem('Tagging Tool', 'showTaggerSidebar')
      .addSeparator()
      .addItem('Advanced Search', 'showSearchSidebar') // NOUVEAU
      .addSeparator()
      .addItem('Set Governance', 'showGovernanceSidebar')
      .addToUi();
}

/**
 * Affiche la barre latérale pour la fonctionnalité "Nommer / Renommer".
 */
function showNamerSidebar() {
  setCurrentFileIdFromActive_(); // <-- ajoute cette ligne 
  // --- CORRECTION APPLIQUÉE ICI ---
  const htmlTemplate = HtmlService.createTemplateFromFile('Frontend/Namer');
  const html = htmlTemplate.evaluate()
      .setTitle('Naming Tool');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Affiche la barre latérale pour la fonctionnalité "Tags".
 */
function showTaggerSidebar() {
  setCurrentFileIdFromActive_(); // <-- ajoute cette ligne 
  // --- Cette fonction utilisait déjà la bonne méthode ---
  const htmlTemplate = HtmlService.createTemplateFromFile('Frontend/Tagger');
  const html = htmlTemplate.evaluate()
      .setTitle('Tagging Tool');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Affiche la barre latérale pour la fonctionnalité "Advanced Search".
 */
function showSearchSidebar() {
  setCurrentFileIdFromActive_(); // <-- ajoute cette ligne 
  const htmlTemplate = HtmlService.createTemplateFromFile('Frontend/Search');
  const html = htmlTemplate.evaluate().setTitle('Advanced Search');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Permet d'inclure le contenu d'un fichier (CSS ou JS) dans un autre fichier HTML.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * NOUVELLE FONCTION
 * Affiche la barre latérale pour la fonctionnalité de Gouvernance.
 */
function showGovernanceSidebar() {
  setCurrentFileIdFromActive_(); // <-- ajoute cette ligne 
  const htmlTemplate = HtmlService.createTemplateFromFile('Frontend/Governance');
  const html = htmlTemplate.evaluate().setTitle('Set Governance');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Affiche la barre latérale unifiée avec les onglets.
 */
function showMainSidebar() {
  setCurrentFileIdFromActive_(); // <-- ajoute cette ligne 
  const htmlTemplate = HtmlService.createTemplateFromFile('Frontend/Main_UI');
  const html = htmlTemplate.evaluate().setTitle('Knowledge Base Tool');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Ouvre la fonctionnalité demandée depuis le menu.
 * On réutilise tes fonctions existantes showNamerSidebar(), etc.
 */
function openFeature(id) {
  switch (id) {
    case 'namer':      return showNamerSidebar();
    case 'tagger':     return showTaggerSidebar();
    case 'search':     return showSearchSidebar();
    case 'governance': return showGovernanceSidebar();
    default:
      throw new Error('Feature inconnue: ' + id);
  }
}
/**
 * Rendu unique, côté serveur, de tous les onglets.
 * Réutilise la même logique que getFeatureHtml(id) (bootstrap inclus).
 */

/** Construit le HTML des groupes de tags (même rendu que le front) */
function renderTaggerGroupsHtml_(groupedTags, order) {
  function esc(s) {
    return String(s)
      .replace(/&/g,'&amp;').replace(/</g,'&lt;')
      .replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  }
  let htmlClassif = '';
  let htmlGov = '';
  (order || []).forEach(category => {
    const values = (groupedTags && groupedTags[category]) || [];
    const nice = esc(category.replace(/_/g,' ').replace(/\b\w/g, m => m.toUpperCase()));
    const block = [`<h4>${nice}</h4>`];
    values.forEach(v => {
      const id = `${category}_${String(v).replace(/\s+/g,'-')}`;
      const inputType = (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') ? 'radio' : 'checkbox';
      block.push(
        `<div class="tag-group-item">
           <input type="${inputType}" id="${esc(id)}" name="${esc(category)}" value="${esc(v)}">
           <label for="${esc(id)}">${esc(v)}</label>
         </div>`
      );
    });
    const chunk = block.join('');
    if (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') {
      htmlGov += chunk;
    } else {
      htmlClassif += chunk;
    }
  });
  return { htmlClassif, htmlGov };
}

/** Construit le HTML des filtres de Search (titres + checkboxes) */
function renderSearchFiltersHtml_(groupedTags, order) {
  function esc(s) {
    return String(s)
      .replace(/&/g,'&amp;').replace(/</g,'&lt;')
      .replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  }
  var html = '';
  (order || []).forEach(function(category) {
    var values = (groupedTags && groupedTags[category]) || [];
    // Si getTagsConfigData() exclut déjà DOC_STATUS/CONFIDENTIALITY, ceci est optionnel
    if (category === 'DOCUMENT_STATUS' || category === 'CONFIDENTIALITY') return;

    html += '<h4 style="margin-top:10px;margin-bottom:5px;">' +
            esc(category.replace(/_/g,' ')) + '</h4>';
    values.forEach(function(v) {
      var id = 'filter_' + String(v).replace(/\s+/g,'-');
      html += '<div class="tag-group-item">' +
                '<input type="checkbox" class="tag-filter" id="' + esc(id) + '" value="' + esc(v) + '">' +
                '<label for="' + esc(id) + '" style="font-weight:normal;">' + esc(v) + '</label>' +
              '</div>';
    });
  });
  return html;
}

/** Construit le HTML des deux groupes radio (Status / Confidentiality) pour un affichage instantané */
function renderGovernanceOptionsHtml_(options) {
  function esc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;')
                                  .replace(/>/g,'&gt;').replace(/"/g,'&quot;');}
  var html = '';
  if (!options) return html;

  function block(title, name, values) {
    var out = '<label style="font-weight:bold;">' + esc(title) + '</label><div class="radio-group">';
    (values || []).forEach(function(v){
      var id = name + '_' + String(v).replace(/\s+/g,'-');
      out += '<div class="radio-group-item">' +
               '<input type="radio" name="'+esc(name)+'" id="'+esc(id)+'" value="'+esc(v)+'">' +
               '<label for="'+esc(id)+'">'+esc(v)+'</label>' +
             '</div>';
    });
    out += '</div>';
    return out;
  }

  html += block('Document Status', 'DOCUMENT_STATUS', options.DOCUMENT_STATUS);
  html += block('Confidentiality', 'CONFIDENTIALITY', options.CONFIDENTIALITY);
  return html;
}
/** Retourne tout le HTML évalué d'une feature + bootstrap JSON + html pré-rendu quand utile */
function getFeatureHtml(id) {
  const fileMap = {
    namer: 'Frontend/Namer',
    tagger: 'Frontend/Tagger',
    search: 'Frontend/Search',
    governance: 'Frontend/Governance',
  };
  const file = fileMap[id];
  if (!file) throw new Error('Feature inconnue: ' + id);

  const tpl = HtmlService.createTemplateFromFile(file);

  // ----- BOOTSTRAP PAR FEATURE -----
  let bootstrap = {};
  if (id === 'namer') {
    bootstrap.namerInit = (typeof getNamerConfigDataCached === 'function')
      ? getNamerConfigDataCached()
      : getNamerConfigData();
  }
  if (id === 'tagger') {
    const data = (typeof getTaggerInitDataCached === 'function')
      ? getTaggerInitDataCached()
      : getTaggerInitDataCombined();
    bootstrap.taggerInit = data;

    // (optionnel) si tu utilises le pré-rendu HTML des groupes :
    if (data && data.success !== false && typeof renderTaggerGroupsHtml_ === 'function') {
      bootstrap.taggerHtml = renderTaggerGroupsHtml_(data.tags, data.order); // { htmlClassif, htmlGov }
    }
  }
  // (search/governance : on fera pareil ensuite)
  if (id === 'search') {
    const data = (typeof getSearchInitDataCached === 'function')
      ? getSearchInitDataCached()
      : getSearchInitDataCombined();
    bootstrap.searchInit = data;
    if (data && data.success !== false && typeof renderSearchFiltersHtml_ === 'function') {
      bootstrap.searchFiltersHtml = renderSearchFiltersHtml_(data.tags, data.order);
    }
    // ➕ AJOUTER CES LIGNES POUR GOVERNANCE DANS SEARCH
    const gov = (typeof getGovernanceInitDataCached === 'function')
      ? getGovernanceInitDataCached()
      : getGovernanceInitDataCombined();
    bootstrap.searchGovernance = gov;  // { success, options:{DOCUMENT_STATUS:[], CONFIDENTIALITY:[]} }
    if (gov && gov.success !== false && gov.options && typeof renderGovernanceOptionsHtml_ === 'function') {
      bootstrap.searchGovHtml = renderGovernanceOptionsHtml_(gov.options); // HTML pré-rendu des deux groupes
    }
  }

   if (id === 'governance') {
    const data = (typeof getGovernanceInitDataCached === 'function')
      ? getGovernanceInitDataCached()
      : getGovernanceInitDataCombined();
    bootstrap.governanceInit = data;
    if (data && data.success !== false && data.options && typeof renderGovernanceOptionsHtml_ === 'function') {
      bootstrap.governanceHtml = renderGovernanceOptionsHtml_(data.options); // pré-rendu instantané
    }

    // Injecter aussi les sélections déjà sauvegardées pour le fichier actif (instantané)
    // Utiliser seulement le fileId courant, pas ActiveSpreadsheet
    var fid = getCurrentFileId_();
    if (fid) {
      bootstrap.governanceSaved = getSavedGovernanceForFile(fid);
    }

  }

  // Évalue le template
  tpl.BOOTSTRAP_JSON = JSON.stringify(bootstrap || {});
  const full = tpl.evaluate().getContent();

  // 1) on extrait UNIQUEMENT l'intérieur du <body> de la feature
  const m = full.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  const bodyInner = m ? m[1] : full; // au cas où le template n’a pas de <body>

  // 2) on prépare le bootstrap à exécuter AVANT les scripts de la feature
  const bootScript =
    `<script id="__bootstrap__">window.__BOOTSTRAP__ = ${tpl.BOOTSTRAP_JSON || '{}'};</script>`;

  // 3) on renvoie un fragment HTML minimal : bootstrap + contenu "body"
  //    (PAS de <html>/<head>/<body> ici → pas d’empilement inter-features)
  return bootScript + bodyInner;
}

/** Regroupe tous les onglets en une fois (utilisé par Main_UI pour du pré-chargement local) */
function getAllFeaturesHtml() {
  return {
    namer: getFeatureHtml('namer'),
    tagger: getFeatureHtml('tagger'),
    search: getFeatureHtml('search'),
    governance: getFeatureHtml('governance'),
  };
}

/** Encode une chaîne en Base64 (standard) pour transport sûr dans le DOM */
function b64Encode(str) {
  return Utilities.base64Encode(str); // Base64 standard
}

/** Version encodée: renvoie chaque feature déjà pré-rendue et encodée en Base64 */
function getAllFeaturesHtmlB64() {
  return {
    namer:      b64Encode(getFeatureHtml('namer')),
    tagger:     b64Encode(getFeatureHtml('tagger')),
    search:     b64Encode(getFeatureHtml('search')),
    governance: b64Encode(getFeatureHtml('governance')),
  };
}


/** Stocke le fileId courant (si fourni) et ouvre l’UI web */
function doGet(e) {
  var fileId = (e && e.parameter && e.parameter.fileId) || '';

  var props = PropertiesService.getUserProperties();
  if (fileId) {
    props.setProperty('KM_FILE_ID', fileId);     // on bosse sur CE fichier
  } else {
    props.deleteProperty('KM_FILE_ID');          // 🧹 mode Accueil: AUCUN fichier courant
  }

  return HtmlService.createTemplateFromFile('Frontend/Main_UI')
    .evaluate()
    .setTitle('Knowledge Manager');
}


/** Récupère le fileId courant (Drive) ou, en fallback, l’ID du Sheet actif */
/** Récupère le fileId courant. Doit être posé par doGet (Drive) ou par les sidebars (Sheets). */
function getCurrentFileId_() {
  return PropertiesService.getUserProperties().getProperty('KM_FILE_ID') || null;
}

/** Renomme le fichier courant (Drive générique + compat Sheet si c’en est un) */
function renameCurrentFile_(newName) {
  var id = getCurrentFileId_();
  if (!id) throw new Error('No current fileId');
  DriveApp.getFileById(id).setName(newName);
  try { SpreadsheetApp.openById(id).rename(newName); } catch (e) { /* pas un Sheet, c’est ok */ }
}

/** Carte d’accueil côté Drive : bouton qui ouvre la Web App sur le fichier sélectionné */
function onDriveItemsSelected(e) {
  // Récupère l’ID du 1er fichier sélectionné (si vide -> on affiche quand même les 2 boutons)
  var id = '';
  try {
    id = e && e.drive && e.drive.selectedItems && e.drive.selectedItems[0] && e.drive.selectedItems[0].id || '';
  } catch (_) {}

  var openUrl = WEBAPP_URL + (id ? ('?fileId=' + encodeURIComponent(id)) : '');

  // Bouton 1 — Quick Naming (ouvre une carte interne)
  var quickBtn = CardService.newTextButton()
    .setText('Quick Naming')
    .setTextButtonStyle(CardService.TextButtonStyle.FILLED)
    .setOnClickAction(
      CardService.newAction()
        .setFunctionName('showQuickNaming')  // <— DOIT correspondre à la fonction ci-dessous
        .setParameters({ fileId: id })
    );

  // Bouton 2 — Ouvrir la Web App complète
  // Bouton 2 — Ouvrir la Web App complète (via ActionResponse, robuste)
  var openBtn = CardService.newTextButton()
    .setText('Open Knowledge Manager')
    .setOnClickAction(
      CardService.newAction()
        .setFunctionName('openWebAppFromCard')
        .setParameters({ fileId: id || '' })
    );

  var section = CardService.newCardSection()
    .addWidget(CardService.newTextParagraph().setText('Choose an action:'))
    .addWidget(quickBtn)
    .addWidget(openBtn);

  var card = CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Knowledge Manager'))
    .addSection(section)
    .build();

  // IMPORTANT : Drive attend un TABLEAU de cartes
  return [card];
}

function noop() {}

/** Ouvre la Web App depuis une carte Drive (plein écran, plus fiable) */
function openWebAppFromCard(e) {
  var fileId = (e && e.parameters && e.parameters.fileId) || '';
  var url = WEBAPP_URL + (fileId ? ('?fileId=' + encodeURIComponent(fileId)) : '');
  var ol = CardService.newOpenLink()
    .setUrl(url)
    .setOpenAs(CardService.OpenAs.FULL_SIZE); // ouvre en plein écran
  return CardService.newActionResponseBuilder()
    .setOpenLink(ol)
    .build();
}
/** Expose l’ID courant (Drive) au reste du code */
function getCurrentFileId() { 
  return getCurrentFileId_(); 
}

function setCurrentFileIdFromActive_() {
  try {
    var id = SpreadsheetApp.getActiveSpreadsheet().getId();
    PropertiesService.getUserProperties().setProperty('KM_FILE_ID', id);
  } catch (e) {
    // pas dans un Sheet -> ignore
  }
}

function onHomepage(e) {
  var openUrl = WEBAPP_URL; // ouvre la Web App SANS ?fileId=
  var card = CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Knowledge Manager'))
    .addSection(
      CardService.newCardSection()
        .addWidget(CardService.newTextParagraph().setText('Open the Knowledge Manager (search & browse).'))
        .addWidget(
          CardService.newTextButton()
            .setText('Open Knowledge Manager')
            .setOnClickAction(CardService.newAction().setFunctionName('noop'))
            .setOpenLink(CardService.newOpenLink().setUrl(openUrl))
        )
    )
    .build();
  return [card];
}
/** Ouvre la carte “Quick Naming” dans le panneau Drive */
function showQuickNaming(e) {
  var fileId = (e && e.parameters && e.parameters.fileId) || '';
  if (!fileId) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText('Select a file in Drive first.'))
      .build();
  }
  // Par défaut (première ouverture) : rule = general
  var state = {
    rule: 'general',
    contextCode: '',
    docType: '',
    descriptor: '',
    version: ''
  };
  return buildQuickNamerCard_(fileId, state);
}

/** Reconstruit la carte quand on change la règle (dropdown Rule) */
function quickNamingRebuild(e) {
  var fileId = (e && e.parameters && e.parameters.fileId) || '';
  var fi = (e && e.commonEventObject && e.commonEventObject.formInputs) || {};

  function pick(name) {
    var x = fi[name];
    if (!x) return '';
    if (x.stringInputs && x.stringInputs.value && x.stringInputs.value.length) {
      return String(x.stringInputs.value[0] || '').trim();
    }
    return '';
  }

  var state = {
    rule:        pick('rule') || 'general',
    contextCode: pick('contextCode'),
    docType:     pick('docType'),
    descriptor:  pick('descriptor'),
    version:     pick('version')
  };
  // On pousse une nouvelle carte avec l’UI adaptée
  return CardService.newNavigation().updateCard(buildQuickNamerCard_(fileId, state));
}
/** Construit la carte Quick Naming en fonction de l’état (rule + champs saisis) */
function buildQuickNamerCard_(fileId, state) {
  // Données
  var cfg = (typeof getNamerConfigDataCached === 'function')
    ? getNamerConfigDataCached()
    : getNamerConfigData();

  var products = (cfg && cfg.products) || []; // [{code,name}]
  var docTypes = (cfg && cfg.docTypes)  || []; // ['Spec', 'Strategy', ...]

  // Section principale
  var section = CardService.newCardSection().setHeader('Quick Naming');

  // Règle
  var rule = CardService.newSelectionInput()
    .setType(CardService.SelectionInputType.DROPDOWN)
    .setTitle('Rule')
    .setFieldName('rule')
    .setOnChangeAction(
      CardService.newAction()
        .setFunctionName('quickNamingRebuild')
        .setParameters({ fileId: fileId })
    );
  rule.addItem('General', 'general',   state.rule === 'general');
  rule.addItem('Event (date-based)', 'event', state.rule === 'event');
  rule.addItem('Evolving (requires Version)', 'evolving', state.rule === 'evolving');

  // Contexte
  var ctx = CardService.newSelectionInput()
    .setType(CardService.SelectionInputType.DROPDOWN)
    .setTitle('Product / Context')
    .setFieldName('contextCode');
  (products || []).forEach(function(p){
    var label = (p && p.code) ? (p.code + (p.name ? (' — ' + p.name) : '')) : '';
    var value = (p && p.code) || '';
    if (value) ctx.addItem(label, value, value === state.contextCode);
  });

  // Doc type
  var dt = CardService.newSelectionInput()
    .setType(CardService.SelectionInputType.DROPDOWN)
    .setTitle('Document Type')
    .setFieldName('docType');
  (docTypes || []).forEach(function(t){
    var v = String(t);
    dt.addItem(v, v, v === state.docType);
  });

  // Descriptor
  var desc = CardService.newTextInput()
    .setFieldName('descriptor')
    .setTitle('Descriptor')
    .setValue(state.descriptor || '')
    .setHint('Short slug. Example: quarterly-review');

  section.addWidget(rule)
         .addWidget(ctx)
         .addWidget(dt)
         .addWidget(desc);

  // UI conditionnelle
  if (state.rule === 'event') {
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
    section.addWidget(
      CardService.newTextParagraph().setText('Date (auto): ' + today)
    );
  }
  if (state.rule === 'evolving') {
    var ver = CardService.newTextInput()
      .setFieldName('version')
      .setTitle('Version')
      .setValue(state.version || '')
      .setHint('e.g. v1, v1.2, R3');
    section.addWidget(ver);
  }

  // Séparateur
  section.addWidget(CardService.newDivider());

  // Bouton
  var btn = CardService.newTextButton()
    .setText('Generate & Apply')
    .setTextButtonStyle(CardService.TextButtonStyle.FILLED)
    .setOnClickAction(
      CardService.newAction()
        .setFunctionName('quickApplyName')
        .setParameters({ fileId: fileId })
    );
  section.addWidget(btn);

  // --- DÉBUT MODIFICATION POLICY ---
  // Je Remplace l'ancien widget "Tip" par la proposition de Gontran Lien Policy :
  
  var policyUrl = "https://docs.google.com/presentation/d/1jjmMc51ue_LiKuwlYE8U_MX54qfxHbUadBoiYNBCbuc/edit?usp=sharing"; // lien de la Policy

  var policyBtn = CardService.newTextButton()
    .setText('Policy')
    .setOpenLink(CardService.newOpenLink().setUrl(policyUrl));

  // je l'ajoute à la section
  section.addWidget(policyBtn);
  // --- FIN MODIFICATION POLICY ---

  // En-tête minimal (sans logo)
  var header = CardService.newCardHeader()
      .setTitle('Naming Tool')
      .setSubtitle('Knowledge Manager');

  return CardService.newCardBuilder()
    .setHeader(header)
    .addSection(section)
    .build();
}
/** Action du bouton “Generate & Apply” — appelle la même logique que l’UI Naming */
function quickApplyName(e) {
  try {
    var fileId = (e && e.parameters && e.parameters.fileId) || '';
    if (!fileId) throw new Error('No file selected.');

    var fi = (e.commonEventObject && e.commonEventObject.formInputs) || {};
    function pick(name) {
      var x = fi[name];
      if (!x) return '';
      if (x.stringInputs && x.stringInputs.value && x.stringInputs.value.length) {
        return String(x.stringInputs.value[0] || '').trim();
      }
      return '';
    }

    var formData = {
      rule:        pick('rule')       || 'general',
      contextCode: pick('contextCode'),
      docType:     pick('docType'),
      descriptor:  pick('descriptor'),
      version:     pick('version')
    };

    // Validations (identiques à l’UI)
    if (!formData.descriptor)    throw new Error('Descriptor is required.');
    if (!formData.contextCode)   throw new Error('Product/Context is required.');
    if (!formData.docType)       throw new Error('Document Type is required.');
    if (formData.rule === 'evolving' && !formData.version) {
      throw new Error('Version is required for Evolving rule.');
    }

    var res = nameAndRegisterDocumentForFile(fileId, formData);
    var msg = (res && res.success) ? (res.message || 'Renamed & registered.') : (res && res.error ? res.error : 'Unexpected error.');

    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText(msg))
      .build();

  } catch (err) {
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText('Error: ' + (err.message || err)))
      .build();
  }
}






