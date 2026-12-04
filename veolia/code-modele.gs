/**
 * Réclamations Ré-Use — version compte Veolia.
 * Deux formulaires servis par ce script, réservés aux comptes Veolia connectés :
 *  - Saisie (lien de l'application Web) : enregistre une réclamation dans la feuille « Réclamations »
 *    et donne à l'agent un code de suivi (ex. RU-K7P4Q) ;
 *  - Traitement (même lien suivi de ?f=traitement) : après l'intervention, l'agent terrain saisit le
 *    code de suivi et le traitement, enregistré dans la feuille « Traitements ».
 * Le code de suivi relie les deux feuilles. Les agents ne voient jamais les réclamations enregistrées.
 *
 * Installation : Extensions > Apps Script, coller ce code, enregistrer,
 * puis Déployer > Nouveau déploiement > Application Web
 * (Exécuter en tant que : Moi ; Qui a accès : Anyone within Veolia).
 */

const VERSION = 'Veolia 20';
const CODE_RE = /^RU-[2-9A-Z]{5}$/;
const SHEET_NAME = 'Réclamations';
const FOLDER_NAME = 'Photos réclamations Ré-Use';
const DATE_FMT = 'dd/MM/yyyy HH:mm';

const TRAITEMENTS_SHEET = 'Traitements';
const HEADERS = ['N° de réclamation', 'Code de suivi', 'Date de réception', "Date d'envoi", 'Agent', 'Matricule',
  'Nom du réclamant', 'Téléphone', 'E-mail',
  'Adresse', 'Quartier', 'Secteur', 'Préfecture', 'Commune', 'Latitude', 'Longitude', 'Précision (m)', 'Source position', 'Carte',
  'Nature', 'Localisation fuite', 'Importance fuite', 'Détail nature', 'Depuis', 'Période', 'CIL', 'Date/heure souhaitée',
  'Observations', 'Aperçu photo', 'Lien photo', 'Etat de la réclamation', 'ID envoi'];
const TRAITEMENT_HEADERS = ['N° de réclamation', 'Code de suivi', 'Date réception', 'Etat de la réclamation',
  'Début intervention', 'Fin intervention', 'Métier', 'Nature réclamation',
  'Type client', 'Nom du client', 'CIL', 'Téléphone portable 1', 'Téléphone fixe', 'Nombre de rappels',
  'Nombre de photos', 'Photos', 'Agent', 'Matricule', 'Compte Veolia', "Date d'envoi"];
const TEXT_COLS = ['N° de réclamation', 'Code de suivi', 'Matricule', 'CIL', 'Téléphone', 'E-mail', 'Téléphone portable 1', 'Téléphone fixe'];
const DATE_COLS = ['Date de réception', "Date d'envoi", 'Date réception', 'Début intervention', 'Fin intervention'];
const HIDDEN_COLS = ['ID envoi'];

const NATURES = ['Réfection', "Fuite d'eau", "Qualité d'eau", 'Problème de Pression', 'Demande Coupure',
  'Demande Rebranchement', 'DFO', "Manque d'eau", 'Appel Client pour Information'];
const ETATS = ['Non encore Transmise', 'Transmise mais non encore résolue', 'Résolue Provisoirement', 'Résolue Définitivement'];
const ANCIENS_ETATS = { 'Ouverte': ETATS[0], 'En cours': ETATS[1], 'Clôturée': ETATS[3] };
const TYPES_CLIENT = ['Particulier', 'Autorité', 'Communes', 'Elus', 'Résidences Royales', 'Industriels', 'V.I.P',
  'GC-Entreprises', 'Planifié', 'GC-Administrations', 'Numéro Vert'];

function doGet(e) {
  if (e && e.parameter && e.parameter.reparer) {
    let note = '';
    try { note = ' Lignes réparées : ' + reparerAnciennesLignes() + '.'; } catch (err) { note = ' Réparation impossible : ' + err.message; }
    return ContentService.createTextOutput('Le script des réclamations Ré-Use fonctionne. (version ' + VERSION + ')' + note);
  }
  const f = e && e.parameter ? e.parameter.f : '';
  preparerFeuilles();
  const url = ScriptApp.getService().getUrl();
  const page = f === 'traitement' ? TRAITEMENT_HTML : FORM_HTML;
  return HtmlService.createHtmlOutput(page.split('__URL__').join(url))
    .setTitle(f === 'traitement' ? 'Traitement Ré-Use' : 'Réclamations Ré-Use')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ===================== Saisie ===================== */

// Appelée par le formulaire de saisie (google.script.run).
function envoyer(d) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const compte = Session.getActiveUser().getEmail();
    d.agent = [String(d.agent || '').trim(), compte ? '(' + compte + ')' : ''].filter(String).join(' ');
    const reception = parseDateTime(d.reception);
    if (!reception || reception > new Date(Date.now() + 864e5)) return { ok: false, error: 'date de réception manquante ou invalide' };
    for (const k of ['matricule', 'nom', 'adresse', 'quartier', 'secteur', 'prefecture', 'ville', 'nature']) {
      if (!d[k] || !String(d[k]).trim()) return { ok: false, error: 'champ manquant (' + k + ')' };
    }
    if (NATURES.indexOf(d.nature) < 0) return { ok: false, error: 'nature inconnue' };

    const sh = getSheet();
    const c = cols(sh);

    // Même envoi reçu deux fois (réseau coupé puis rétabli) : on ne le duplique pas.
    if (d.clientId && sh.getLastRow() > 1) {
      const found = sh.getRange(2, c['ID envoi'], sh.getLastRow() - 1, 1)
        .createTextFinder(String(d.clientId)).matchEntireCell(true).findNext();
      if (found) return { ok: true, code: sh.getRange(found.getRow(), c['Code de suivi']).getValue(), doublon: true };
    }

    const code = CODE_RE.test(String(d.code || '')) ? String(d.code) : nouveauCode();
    const hasPos = d.lat !== '' && d.lat != null && d.lng !== '' && d.lng != null && isFinite(d.lat) && isFinite(d.lng);

    const values = {
      'Code de suivi': code, 'Date de réception': reception, "Date d'envoi": new Date(),
      'Agent': safe(d.agent), 'Matricule': safe(d.matricule),
      'Nom du réclamant': safe(d.nom), 'CIL': safe(d.cil), 'Téléphone': safe(d.tel), 'E-mail': safe(d.email),
      'Adresse': safe(d.adresse), 'Quartier': safe(d.quartier), 'Secteur': safe(d.secteur), 'Préfecture': safe(d.prefecture), 'Commune': safe(d.ville),
      'Latitude': hasPos ? Number(d.lat) : '', 'Longitude': hasPos ? Number(d.lng) : '',
      'Précision (m)': hasPos && d.precision !== '' && isFinite(d.precision) ? Number(d.precision) : '',
      'Source position': hasPos ? safe(d.sourcePos || 'GPS') : '',
      'Nature': d.nature, 'Localisation fuite': safe(d.localisation), 'Importance fuite': safe(d.importance),
      'Détail nature': safe(d.detail), 'Depuis': safe(d.depuis), 'Période': safe(d.periode),
      'Date/heure souhaitée': safe(d.souhaite), 'Observations': safe(d.obs),
      'Etat de la réclamation': ETATS[0], 'ID envoi': safe(d.clientId)
    };
    const line = new Array(sh.getLastColumn()).fill('');
    Object.keys(values).forEach(h => { if (c[h]) line[c[h] - 1] = values[h]; });
    sh.appendRow(line);
    const row = sh.getLastRow();

    // Lien carte : vrai lien cliquable, conservé dans le fichier Excel téléchargé.
    if (hasPos) {
      sh.getRange(row, c['Carte']).setRichTextValue(link('Ouvrir la carte',
        'https://www.google.com/maps?q=' + Number(d.lat) + ',' + Number(d.lng)));
    }
    // Photo en grand format : rangée dans Google Drive, lien dans le tableau.
    const full = jpeg(d.photo);
    if (full && full.length < 8 * 1024 * 1024) {
      const file = getFolder().createFile(Utilities.newBlob(full, 'image/jpeg', code + '.jpg'));
      sh.getRange(row, c['Lien photo']).setRichTextValue(link('Voir la photo', file.getUrl()));
    }
    // Aperçu : petite image posée dans la ligne, visible aussi dans Excel.
    const small = jpeg(d.vignette);
    if (small && small.length < 1.5 * 1024 * 1024) {
      try {
        placeThumb(sh, row, c['Aperçu photo'], Utilities.newBlob(small, 'image/jpeg', code + '-apercu.jpg'));
      } catch (e) {
        sh.getRange(row, c['Aperçu photo']).setValue('aperçu indisponible');
      }
    }
    return { ok: true, code: code };
  } catch (err) {
    return { ok: false, error: 'erreur du tableau : ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ===================== Traitement ===================== */

// Appelée par le formulaire de traitement (google.script.run). Ne renvoie aucune donnée du tableau.
function enregistrerTraitement(t) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    t = t || {};
    for (const k of ['code', 'agent', 'matricule', 'etat']) {
      if (!t[k] || !String(t[k]).trim()) return { ok: false, error: 'champ manquant (' + k + ')' };
    }
    if (ETATS.indexOf(t.etat) < 0) return { ok: false, error: 'état de la réclamation invalide' };
    const code = String(t.code).trim().toUpperCase();
    if (!CODE_RE.test(code)) return { ok: false, error: 'code de suivi invalide (exemple : RU-K7P4Q)' };
    const sh = getSheet(), c = cols(sh);
    const row = trouverLigne(sh, c, code, 'Code de suivi');
    if (!row) return { ok: false, error: 'code de suivi inconnu. Vérifiez le code donné lors de la saisie de la réclamation.' };
    const nature = String(sh.getRange(row, c['Nature']).getValue() || '');
    const reception = c['Date de réception'] ? toDate(sh.getRange(row, c['Date de réception']).getValue()) : null;

    // État : mis à jour aussi dans la feuille des réclamations.
    if (c['Etat de la réclamation']) sh.getRange(row, c['Etat de la réclamation']).setValue(t.etat);

    // Une ligne par traitement dans la feuille « Traitements », reliée par le code de suivi.
    const ts = getSheetFor(TRAITEMENTS_SHEET, TRAITEMENT_HEADERS), tc = cols(ts);
    const photos = (Array.isArray(t.photos) ? t.photos : []).slice(0, 5).map(jpeg).filter(b => b && b.length < 8 * 1024 * 1024);
    const values = {
      'Code de suivi': code, 'Date réception': reception || '', 'Etat de la réclamation': t.etat,
      'Début intervention': parseDateTime(t.debut) || '', 'Fin intervention': parseDateTime(t.fin) || '',
      'Métier': 'Ré-Use', 'Nature réclamation': nature,
      'Type client': TYPES_CLIENT.indexOf(t.typeClient) >= 0 ? t.typeClient : '',
      'Nom du client': safe(t.nomClient), 'CIL': safe(t.cil), 'Téléphone portable 1': safe(t.telPortable), 'Téléphone fixe': safe(t.telFixe),
      'Nombre de rappels': Math.max(0, parseInt(t.rappels, 10) || 0), 'Nombre de photos': photos.length,
      'Agent': safe(t.agent), 'Matricule': safe(t.matricule), 'Compte Veolia': Session.getActiveUser().getEmail(),
      "Date d'envoi": new Date()
    };
    const line = new Array(ts.getLastColumn()).fill('');
    Object.keys(values).forEach(h => { if (tc[h]) line[tc[h] - 1] = values[h]; });
    ts.appendRow(line);
    const trow = ts.getLastRow();
    lierNumeroReclamation(ts, trow, trow);

    // Photos : rangées dans Google Drive, un lien par photo dans la même case.
    if (photos.length && tc['Photos']) {
      const urls = photos.map((b, i) => getFolder().createFile(Utilities.newBlob(b, 'image/jpeg', code + '-traitement-' + (i + 1) + '.jpg')).getUrl());
      const labels = urls.map((u, i) => 'Photo ' + (i + 1));
      const rt = SpreadsheetApp.newRichTextValue().setText(labels.join('  '));
      let pos = 0;
      labels.forEach((l, i) => { rt.setLinkUrl(pos, pos + l.length, urls[i]); pos += l.length + 2; });
      ts.getRange(trow, tc['Photos']).setRichTextValue(rt.build());
    }
    return { ok: true };
  } catch (err) {
    return { ok: false, error: 'erreur du tableau : ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// Formulaire de traitement : renvoie seulement la nature et l'adresse de la réclamation liée au code.
function natureDuCode(code) {
  try {
    code = String(code || '').trim().toUpperCase();
    if (!CODE_RE.test(code)) return { ok: false, error: 'code de suivi invalide (exemple : RU-K7P4Q)' };
    const sh = getSheet(), c = cols(sh), row = trouverLigne(sh, c, code, 'Code de suivi');
    if (!row) return { ok: false, error: 'Code de suivi inconnu : vérifiez le code donné lors de la saisie.' };
    const v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
    const g = h => c[h] ? String(v[c[h] - 1] || '') : '';
    const carteRt = c['Carte'] ? sh.getRange(row, c['Carte']).getRichTextValue() : null;
    return {
      ok: true, nature: g('Nature'), reception: c['Date de réception'] ? fmt(v[c['Date de réception'] - 1]) : '',
      adresse: { adresse: g('Adresse'), quartier: g('Quartier'), secteur: g('Secteur'), prefecture: g('Préfecture'), commune: g('Commune'),
                 carte: carteRt && carteRt.getLinkUrl() ? carteRt.getLinkUrl() : '' }
    };
  } catch (err) {
    return { ok: false, error: 'vérification impossible : ' + err.message };
  }
}

// Code de suivi aléatoire, unique dans le tableau.
function nouveauCode() {
  const a = '23456789ABCDEFGHJKMNPQRSTUVWXYZ';
  const sh = getSheet(), c = cols(sh);
  for (;;) {
    let s = 'RU-';
    for (let i = 0; i < 5; i++) s += a[Math.floor(Math.random() * a.length)];
    if (!trouverLigne(sh, c, s, 'Code de suivi')) return s;
  }
}

function trouverLigne(sh, c, valeur, entete) {
  if (!valeur || !c[entete] || sh.getLastRow() < 2) return 0;
  const found = sh.getRange(2, c[entete], sh.getLastRow() - 1, 1)
    .createTextFinder(String(valeur)).matchEntireCell(true).findNext();
  return found ? found.getRow() : 0;
}

/* ===================== Tableau ===================== */

// Numéro de colonne de chaque en-tête, lu dans le tableau lui-même.
function cols(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const m = {};
  head.forEach((h, i) => { if (h !== '' && !m[String(h)]) m[String(h)] = i + 1; });
  return m;
}

function getSheet() {
  return getSheetFor(SHEET_NAME, HEADERS);
}

function getSheetFor(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    styleHeader(sh.getRange(1, 1, 1, headers.length));
    sh.setFrozenRows(1);
    headers.forEach((h, i) => formatColumn(sh, i + 1, h));
  } else {
    mettreAJourColonnes(sh, headers);
  }
  return sh;
}

function formatColumn(sh, col, h) {
  const body = sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1);
  if (TEXT_COLS.indexOf(h) >= 0) body.setNumberFormat('@');
  if (DATE_COLS.indexOf(h) >= 0) body.setNumberFormat(DATE_FMT);
  if (h === 'Etat de la réclamation') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ETATS, true).build());
  if (h === 'Type client') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES_CLIENT, true).setAllowInvalid(true).build());
  if (h === 'Aperçu photo') sh.setColumnWidth(col, 160);
  if (HIDDEN_COLS.indexOf(h) >= 0) sh.hideColumns(col);
}

// Tableau créé avec une version précédente : renomme et ajoute les colonnes manquantes.
function mettreAJourColonnes(sh, headers) {
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const rename = (from, to) => {
    const i = head.indexOf(from);
    if (i >= 0 && head.indexOf(to) < 0) { sh.getRange(1, i + 1).setValue(to); head[i] = to; return i + 1; }
    return 0;
  };
  // Le N° Saisie n'est plus utilisé : sa colonne est retirée.
  ['N° Saisie', 'N° réclamation'].forEach(h => {
    const i = head.indexOf(h);
    if (i >= 0 && headers === HEADERS) { sh.deleteColumn(i + 1); head.splice(i, 1); }
  });
  const etatCol = rename('Statut', 'Etat de la réclamation');
  if (etatCol) {
    if (sh.getLastRow() > 1) {
      const r = sh.getRange(2, etatCol, sh.getLastRow() - 1, 1);
      r.clearDataValidations();
      r.setValues(r.getValues().map(v => [etatDe(v[0])]));
    }
    formatColumn(sh, etatCol, 'Etat de la réclamation');
  }
  const oldPhoto = head.indexOf('Photo');
  if (oldPhoto >= 0 && head.indexOf('Aperçu photo') < 0) {
    sh.insertColumnBefore(oldPhoto + 1);
    sh.getRange(1, oldPhoto + 1, 1, 2).setValues([['Aperçu photo', 'Lien photo']]);
    styleHeader(sh.getRange(1, oldPhoto + 1, 1, 2));
    sh.setColumnWidth(oldPhoto + 1, 160);
    head.splice(oldPhoto, 1, 'Aperçu photo', 'Lien photo');
  }
  headers.forEach((h, i) => {
    if (head.indexOf(h) >= 0) return;
    // Place la colonne juste après la précédente de la liste (ou en fin de tableau).
    const prev = i > 0 ? head.indexOf(headers[i - 1]) : -1;
    const at = i === 0 ? 1 : prev >= 0 ? prev + 2 : head.length + 1;
    if (at <= head.length) sh.insertColumnBefore(at); else sh.insertColumnAfter(head.length);
    sh.getRange(1, at, sh.getMaxRows(), 1).clearDataValidations().setBackground(null).setNumberFormat('General');
    sh.showColumns(at);
    sh.getRange(1, at).setValue(h);
    styleHeader(sh.getRange(1, at));
    formatColumn(sh, at, h);
    head.splice(at - 1, 0, h);
    if (headers === TRAITEMENT_HEADERS && h === 'N° de réclamation') lierNumeroReclamation(sh, 2, sh.getLastRow());
  });
}

// À chaque ouverture d'un formulaire : met les deux feuilles à jour (colonnes manquantes,
// formules du N° de réclamation dans « Traitements »), sans attendre le prochain envoi.
function preparerFeuilles() {
  try {
    getSheet();
    const ts = getSheetFor(TRAITEMENTS_SHEET, TRAITEMENT_HEADERS);
    lierNumeroReclamation(ts, 2, ts.getLastRow());
  } catch (err) {}
}

// Feuille « Traitements » : le N° de réclamation est repris de la feuille « Réclamations »
// par une formule (recherche du code de suivi). Il se met à jour dès que le numéro y est saisi.
function lierNumeroReclamation(ts, from, to) {
  if (to < from || to < 2) return;
  const rs = getSheet(), rc = cols(rs), tc = cols(ts);
  if (!rc['N° de réclamation'] || !rc['Code de suivi'] || !tc['N° de réclamation'] || !tc['Code de suivi']) return;
  const L = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const ref = "'" + SHEET_NAME.replace(/'/g, "''") + "'!";
  const num = ref + L(rc['N° de réclamation']) + ':' + L(rc['N° de réclamation']);
  const cod = ref + L(rc['Code de suivi']) + ':' + L(rc['Code de suivi']);
  const key = L(tc['Code de suivi']);
  const f = [];
  for (let r = Math.max(from, 2); r <= to; r++) f.push(['=IFERROR(INDEX(' + num + ',MATCH(' + key + r + ',' + cod + ',0))&"","")']);
  ts.getRange(Math.max(from, 2), tc['N° de réclamation'], f.length, 1).setFormulas(f);
}

function styleHeader(range) {
  return range.setFontWeight('bold').setBackground('#0f6e86').setFontColor('#ffffff');
}

/**
 * Répare le tableau : anciens liens en #ERROR! et anciens états (Ouverte, En cours, Clôturée).
 * Se lance à l'ouverture du lien du script suivi de ?reparer=1, ou depuis l'éditeur.
 */
function reparerAnciennesLignes() {
  const sh = getSheet(), c = cols(sh), last = sh.getLastRow();
  if (last < 2) return 0;
  const n = sh.getLastColumn();
  const values = sh.getRange(2, 1, last - 1, n).getValues();
  const formulas = sh.getRange(2, 1, last - 1, n).getFormulas();
  const urlOf = f => { const m = String(f || '').match(/HYPERLINK\("([^"]+)"/i); return m ? m[1] : null; };
  let fixed = 0;
  values.forEach((v, i) => {
    const row = i + 2, f = formulas[i];
    let changed = false;
    const carte = c['Carte'] && urlOf(f[c['Carte'] - 1]);
    if (carte) { sh.getRange(row, c['Carte']).setRichTextValue(link('Ouvrir la carte', carte)); changed = true; }
    const photo = c['Lien photo'] && urlOf(f[c['Lien photo'] - 1]);
    if (photo) {
      sh.getRange(row, c['Lien photo']).setRichTextValue(link('Voir la photo', photo));
      addThumb(sh, row, c['Aperçu photo'], photo);
      changed = true;
    }
    const etat = c['Etat de la réclamation'] && v[c['Etat de la réclamation'] - 1];
    if (etat && ANCIENS_ETATS[etat]) { sh.getRange(row, c['Etat de la réclamation']).setValue(ANCIENS_ETATS[etat]); changed = true; }
    if (changed) fixed++;
  });
  return fixed;
}

function placeThumb(sh, row, col, blob) {
  const img = sh.insertImage(blob, col, row, 4, 4);
  const ratio = img.getHeight() / img.getWidth();
  img.setWidth(150).setHeight(Math.round(150 * ratio));
  sh.setRowHeight(row, Math.round(150 * ratio) + 10);
}

function addThumb(sh, row, col, driveUrl) {
  const id = (String(driveUrl).match(/[-\w]{25,}/) || [])[0];
  if (!id || !col) return;
  try {
    const file = DriveApp.getFileById(id);
    const blob = file.getThumbnail() || (file.getSize() < 1.5 * 1024 * 1024 ? file.getBlob() : null);
    if (blob) placeThumb(sh, row, col, blob);
  } catch (e) {}
}

/* ===================== Outils ===================== */

function etatDe(v) {
  const s = String(v || '');
  return ANCIENS_ETATS[s] || s || ETATS[0];
}

// Date et heure au format AAAA-MM-JJ ou AAAA-MM-JJTHH:MM.
function parseDateTime(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?$/);
  if (!m) return null;
  const dt = new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  if (isNaN(dt) || dt.getMonth() !== +m[2] - 1) return null;
  return dt;
}

function toDate(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  const m = String(v || '').match(/^(\d{2})\/(\d{2})\/(\d{4})(?: (\d{2}):(\d{2}))?/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)) : null;
}

function fmt(v) {
  if (v instanceof Date) return isNaN(v) ? '' : Utilities.formatDate(v, Session.getScriptTimeZone(), DATE_FMT);
  return v == null ? '' : String(v);
}

function norm(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
}

function link(text, url) {
  return SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(url).build();
}

function jpeg(dataUrl) {
  if (typeof dataUrl !== 'string' || dataUrl.indexOf('data:image/jpeg;base64,') !== 0) return null;
  return Utilities.base64Decode(dataUrl.split(',')[1]);
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// Empêche qu'un texte saisi soit interprété comme une formule dans le tableau.
function safe(v) {
  const s = v == null ? '' : String(v).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
