/* Google Apps Script — à coller sur script.google.com (Nouveau projet).
   Propriétés du script (Paramètres du projet > Propriétés du script) :
   SUPABASE_URL, SUPABASE_ANON_KEY, SHEET_SECRET (le même secret que dans 1-supabase.sql)
   Après modification : Déployer > Gérer les déploiements > ✏ > Nouvelle version (l'adresse reste la même). */
const P = PropertiesService.getScriptProperties();
const SECT = ['Dely Ibrahim', 'Saïd Hamdine', 'Ben Aknoun'];
const RED = '#c8102e', BLACK = '#000000';
const TAILLES = ['XS', 'S', 'M', 'L', 'XL', 'XXL', '3XL'];
const JOURS = { reunion: 14, projet: 60 };   // durée de synchronisation après la création

function sb_(path, jwt, opt) {
  opt = opt || {};
  opt.headers = Object.assign({ apikey: P.getProperty('SUPABASE_ANON_KEY'), Authorization: 'Bearer ' + (jwt || P.getProperty('SUPABASE_ANON_KEY')), 'Content-Type': 'application/json' }, opt.headers || {});
  opt.muteHttpExceptions = true;
  const r = UrlFetchApp.fetch(P.getProperty('SUPABASE_URL') + path, opt);
  if (r.getResponseCode() >= 300) throw new Error(r.getContentText());
  const t = r.getContentText();
  return t ? JSON.parse(t) : null;
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

// Une propriété par feuille (une seule propriété est limitée à 9 Ko) ; sig = empreinte du dernier contenu envoyé
const hash_ = o => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(o), Utilities.Charset.UTF_8));
const save_ = x => P.setProperty('f_' + x.ssid, JSON.stringify(x));
const load_ = ssid => { const v = P.getProperty('f_' + ssid); return v ? JSON.parse(v) : null; };
function migrate_() {   // reprend l'ancienne liste unique « sheets » ; à appeler sous verrou
  const old = P.getProperty('sheets');
  if (!old) return;
  JSON.parse(old).forEach(x => { x.sig = hash_(JSON.parse(x.sig)); save_(x); });
  P.deleteProperty('sheets');
}

// Appelé par le site quand tu crées une réunion ou une feuille de projet (réservé aux admins)
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const jwt = b.tok || b.jwt;
    if (!jwt) throw new Error('Connexion requise');
    const u = sb_('/auth/v1/user', jwt);
    const prof = sb_('/rest/v1/profiles?select=role&user_id=eq.' + u.id, jwt);
    if (!prof.length || prof[0].role !== 'admin') throw new Error('Réservé aux administrateurs');
    const rows = sb_('/rest/v1/docs?select=id,data&collection=eq.members&limit=5000', jwt);
    if (b.action === 'projet') {
      const p = sb_('/rest/v1/docs?select=id,data&collection=eq.projects&id=eq.' + encodeURIComponent(b.id), jwt);
      if (!p.length) throw new Error('Projet introuvable');
      return out_(createProject_(p[0], rows));
    }
    return out_(createSheet_(b, rows));
  } catch (err) { return out_({ error: String(err.message || err) }); }
}

function createSheet_(b, rows) {
  const members = rows.map(r => Object.assign({ id: r.id }, r.data)).filter(m => !m.deleted && m.status !== 'inactif');
  const sel = (b.sector || '').trim();
  const secs = SECT.indexOf(sel) >= 0 ? [sel] : SECT;
  const ss = SpreadsheetApp.create('Présences — ' + (b.title || 'Réunion') + ' — ' + b.date);
  const meta = ss.insertSheet('_data');
  const info = [], warns = [];
  secs.forEach((s, i) => {
    try {
    const list = members.filter(m => m.sector === s).sort((a, c) => (a.nom + a.prenom).localeCompare(c.nom + c.prenom));
    const seen = {};
    const names = list.map(m => { let n = (m.nom + ' ' + m.prenom).trim(); if (seen[n]) n += ' (' + m.id + ')'; seen[n] = 1; return n; });
    const n = Math.max(names.length, 1);
    meta.getRange(1, 2 * i + 1, n, 2).setValues(names.length ? names.map((nm, k) => [nm, list[k].id]) : [['', '']]);
    const sh = ss.insertSheet(s, i);
    sh.setTabColor(RED); sh.setHiddenGridlines(true);
    sh.getRange('A1:C1').merge().setValue('PRÉSENCES — ' + (b.title || 'Réunion').toUpperCase()).setBackground(BLACK).setFontColor('#ffffff').setFontSize(16).setFontWeight('bold').setVerticalAlignment('middle');
    sh.getRange('A2:C2').merge().setValue(s + '  ·  ' + b.date).setBackground(RED).setFontColor('#ffffff').setFontWeight('bold');
    sh.getRange('A3:C3').merge().setFormula('="Présents : "&COUNTA(B6:B' + (5 + n) + ')&" / ' + names.length + '"').setFontWeight('bold').setFontColor(RED).setFontSize(12);
    sh.getRange('A4:C4').merge().setValue('Sur chaque ligne, choisis un membre présent dans la liste déroulante. Un nom en rouge = doublon.').setFontStyle('italic').setFontColor('#666666');
    sh.getRange('A5:C5').setValues([['N°', 'Membre présent (choisir dans la liste)', '']]).setBackground(BLACK).setFontColor('#ffffff').setFontWeight('bold');
    const nums = []; for (let k = 1; k <= n; k++) nums.push([k]);
    sh.getRange(6, 1, n, 1).setValues(nums).setHorizontalAlignment('center').setFontColor('#666666');
    const dv = SpreadsheetApp.newDataValidation().requireValueInRange(meta.getRange(1, 2 * i + 1, n, 1), true).setAllowInvalid(false).build();
    sh.getRange(6, 2, n, 1).setDataValidation(dv);
    const rg = sh.getRange(6, 1, n, 2);
    rg.setBorder(true, true, true, true, true, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($B6<>"",COUNTIF($B$6:$B$' + (5 + n) + ',$B6)>1)').setBackground('#ffd6dc').setFontColor(RED).setRanges([sh.getRange(6, 2, n, 1)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B6<>""').setBackground('#f1f1f1').setBold(true).setRanges([sh.getRange(6, 2, n, 1)]).build()
    ]);
    sh.setColumnWidth(1, 55); sh.setColumnWidth(2, 360); sh.setColumnWidth(3, 20);
    sh.setRowHeight(1, 44); sh.setFrozenRows(5);
    info.push(s);
    } catch (e) { warns.push(s + ' : ' + e.message); }
  });
  ss.deleteSheet(ss.getSheetByName('Sheet1') || ss.getSheetByName('Feuille 1'));
  meta.hideSheet();
  const file = DriveApp.getFileById(ss.getId());
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  SpreadsheetApp.flush();
  const entry = { ssid: ss.getId(), meetingId: b.id, secs: info, created: Date.now() };
  entry.sig = hash_(readPresent_(entry));
  save_(entry);
  try { ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create(); } catch (e) { warns.push('déclencheur : ' + e.message); }
  return { url: ss.getUrl(), warn: warns.join(' | ') };
}

// À lancer UNE fois à la main (Exécuter > setup) : filet de sécurité, vérifie les feuilles toutes les 5 minutes
function setup() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'syncAll') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncAll').timeBased().everyMinutes(5).create();
}

// Lit une feuille et l'envoie à Supabase seulement si son contenu a changé
function sync_(x) {
  const data = x.kind === 'projet' ? readOrders_(x) : readPresent_(x), sig = hash_(data);
  if (sig === x.sig) return;
  const secret = P.getProperty('SHEET_SECRET');
  if (x.kind === 'projet') sb_('/rest/v1/rpc/project_sheet_sync', null, { method: 'post', payload: JSON.stringify({ p_secret: secret, p_id: x.projectId, p_holder: data.holder, p_rows: data.rows }) });
  else sb_('/rest/v1/rpc/sheet_sync', null, { method: 'post', payload: JSON.stringify({ p_secret: secret, p_id: x.meetingId, p_patch: { present: data } }) });
  x.sig = sig;
}

// Instantané : déclenché à chaque modification d'une feuille
function onSheetEdit(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    migrate_();
    const x = load_(e.source.getId());
    if (x) { sync_(x); save_(x); }
  } finally { lock.releaseLock(); }
}

function syncAll() {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    migrate_();
    const now = Date.now(), ids = [];
    P.getKeys().filter(k => k.indexOf('f_') === 0).forEach(k => {
      const x = JSON.parse(P.getProperty(k));
      if (now - x.created > JOURS[x.kind || 'reunion'] * 864e5) { P.deleteProperty(k); return; }
      ids.push(x.ssid);
      try {
        const upd = DriveApp.getFileById(x.ssid).getLastUpdated().getTime();
        if (upd === x.seen) return;   // feuille inchangée : on ne l'ouvre pas (quota Google)
        sync_(x); x.seen = upd; save_(x);
      } catch (e) { console.error(x.ssid + ' : ' + e); }
    });
    // supprime les déclencheurs des vieilles feuilles (limite de 20)
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'onSheetEdit' && ids.indexOf(t.getTriggerSourceId()) < 0) ScriptApp.deleteTrigger(t); });
  } finally { lock.releaseLock(); }
}

// ---- Feuille d'un projet : commandes, tailles, argent encaissé par le responsable
const ROW0 = 7;   // première ligne de saisie
function createProject_(proj, rows) {
  const p = proj.data, orders = p.orders || {}, price = +p.price || 0, warns = [];
  const all = rows.map(r => Object.assign({ id: r.id }, r.data)).filter(m => !m.deleted && (m.status !== 'inactif' || orders[m.id]))
    .sort((a, c) => (a.nom + a.prenom).localeCompare(c.nom + c.prenom));
  if (!all.length) throw new Error('Aucun membre');
  const seen = {}, nameOf = {};
  all.forEach(m => { let n = (m.nom + ' ' + m.prenom).trim(); if (seen[n]) n += ' (' + m.id + ')'; seen[n] = 1; nameOf[m.id] = n; });
  // Commandes déjà sur le site : une ligne par membre et par taille
  const pre = [];
  Object.keys(orders).filter(k => nameOf[k]).forEach(k => {
    const o = orders[k], by = o.s || { [o.t || '']: +o.q || 1 };
    Object.keys(by).forEach(t => pre.push([nameOf[k], t, by[t], '']));
  });
  const n = Math.max(pre.length, all.length) + 30, last = ROW0 + n - 1;
  const ss = SpreadsheetApp.create('Projet — ' + p.name);
  const sh = ss.getSheets()[0].setName('Commandes'), meta = ss.insertSheet('_data');
  meta.getRange(1, 1, all.length, 2).setValues(all.map(m => [nameOf[m.id], m.id]));
  sh.setTabColor(RED); sh.setHiddenGridlines(true);
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setBackground('#0d0b0b').setFontColor('#f3eded');
  sh.getRange('A1:F1').merge().setValue(String(p.name).toUpperCase()).setBackground(BLACK).setFontColor('#ffffff').setFontSize(16).setFontWeight('bold').setVerticalAlignment('middle');
  sh.getRange('A2:F2').merge().setValue(price ? 'Prix : ' + price + ' DA' : 'Prix libre').setBackground(RED).setFontColor('#ffffff').setFontWeight('bold');
  sh.getRange('A3:F3').merge().setFormula('="Lignes : "&COUNTA(B' + ROW0 + ':B' + last + ')&"   ·   Encaissé : "&SUM(E' + ROW0 + ':E' + last + ')&" DA"').setFontWeight('bold').setFontColor('#ff6b82').setFontSize(12);
  sh.getRange('A4:B4').merge().setValue('Responsable (qui garde l’argent) →').setFontWeight('bold');
  sh.getRange('C4:F4').merge().setBackground('#2f2828').setFontWeight('bold');
  sh.getRange('A5:F5').merge().setValue('Une ligne par membre et par taille. « Encaissé » = total que TU as reçu de ce membre pour cette ligne. Ligne en rouge = doublon.').setFontStyle('italic').setFontColor('#a39a98').setWrap(true);
  sh.getRange('A6:F6').setValues([['N°', 'Membre', 'Taille', 'Quantité', 'Encaissé (DA)', 'Total (DA)']]).setBackground(RED).setFontColor('#ffffff').setFontWeight('bold');
  const nums = [], tot = [];
  for (let k = 0; k < n; k++) { nums.push([k + 1]); const l = ROW0 + k; tot.push([price ? '=IF(B' + l + '="","",IF(D' + l + '="",1,D' + l + ')*' + price + ')' : '']); }
  sh.getRange(ROW0, 1, n, 1).setValues(nums).setHorizontalAlignment('center').setFontColor('#a39a98');
  sh.getRange(ROW0, 6, n, 1).setFormulas(tot).setFontColor('#a39a98');
  sh.getRange(ROW0, 5, n, 2).setNumberFormat('#,##0');
  if (pre.length) sh.getRange(ROW0, 2, pre.length, 4).setValues(pre);
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange(ROW0, 2, n, 1).setDataValidation(dv().requireValueInRange(meta.getRange(1, 1, all.length, 1), true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 3, n, 1).setDataValidation(dv().requireValueInList(TAILLES, true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 4, n, 1).setDataValidation(dv().requireNumberBetween(1, 100).setAllowInvalid(false).setHelpText('Quantité entre 1 et 100').build());
  sh.getRange(ROW0, 5, n, 1).setDataValidation(dv().requireNumberBetween(0, 10000000).setAllowInvalid(false).setHelpText('Montant en DA, chiffres seulement').build());
  const body = sh.getRange(ROW0, 1, n, 6);
  body.setBorder(true, true, true, true, true, true, '#3a3030', SpreadsheetApp.BorderStyle.SOLID);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($B' + ROW0 + '<>"",COUNTIFS($B$' + ROW0 + ':$B$' + last + ',$B' + ROW0 + ',$C$' + ROW0 + ':$C$' + last + ',$C' + ROW0 + ')>1)').setBackground(RED).setFontColor('#ffffff').setRanges([body]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B' + ROW0 + '<>""').setBackground('#241a1b').setBold(true).setRanges([body]).build()
  ]);
  if (p.sizes) {
    sh.getRange('H6:I6').setValues([['Taille', 'Pièces']]).setBackground(RED).setFontColor('#ffffff').setFontWeight('bold');
    sh.getRange(ROW0, 8, TAILLES.length, 1).setValues(TAILLES.map(t => [t])).setFontWeight('bold');
    sh.getRange(ROW0, 9, TAILLES.length, 1).setFormulas(TAILLES.map((t, i) => ['=SUMIFS(D$' + ROW0 + ':D$' + last + ',C$' + ROW0 + ':C$' + last + ',H' + (ROW0 + i) + ')+COUNTIFS(B$' + ROW0 + ':B$' + last + ',"<>",C$' + ROW0 + ':C$' + last + ',H' + (ROW0 + i) + ',D$' + ROW0 + ':D$' + last + ',"")']));
  } else sh.hideColumns(3);
  [50, 260, 80, 90, 130, 110, 20, 80, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(1, 44); sh.setRowHeight(5, 38); sh.setFrozenRows(6);
  meta.hideSheet();
  SpreadsheetApp.flush();
  const x = { ssid: ss.getId(), kind: 'projet', projectId: proj.id, created: Date.now(), sig: '' };
  // Premier envoi : si la fonction SQL manque ou si le secret est faux, on le sait tout de suite et on ne laisse pas de feuille morte
  try { sync_(x); } catch (e) { DriveApp.getFileById(x.ssid).setTrashed(true); throw new Error('Supabase a refusé la feuille (SQL installé ? secret identique ?) : ' + e.message); }
  save_(x);
  DriveApp.getFileById(x.ssid).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  try { ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create(); } catch (e) { warns.push('mise à jour toutes les 5 min au lieu d’instantanée (' + e.message + ')'); }
  return { url: ss.getUrl(), warn: warns.join(' | ') };
}

// { holder, rows: { idMembre: { s: {taille: quantité}, p: total encaissé } } }
function readOrders_(x) {
  const ss = SpreadsheetApp.openById(x.ssid), sh = ss.getSheetByName('Commandes'), meta = ss.getSheetByName('_data');
  const ids = {}, rows = {};
  meta.getRange(1, 1, Math.max(meta.getLastRow(), 1), 2).getValues().forEach(r => { if (r[0]) ids[r[0]] = r[1]; });
  sh.getRange(ROW0, 2, sh.getMaxRows() - ROW0 + 1, 4).getValues().forEach(r => {
    const id = ids[r[0]];
    if (!id) return;
    const o = rows[id] = rows[id] || { s: {}, p: 0 }, t = String(r[1] || ''), q = Math.max(1, Math.round(+r[2]) || 1);
    o.s[t] = (o.s[t] || 0) + q;
    o.p += Math.max(0, Math.round(+r[3]) || 0);
  });
  return { holder: String(sh.getRange('C4').getValue() || '').trim(), rows: rows };
}

function readPresent_(x) {
  const ss = SpreadsheetApp.openById(x.ssid), meta = ss.getSheetByName('_data'), present = {};
  x.secs.forEach(s => {
    const i = SECT.indexOf(s) >= 0 && x.secs.length === SECT.length ? SECT.indexOf(s) : x.secs.indexOf(s);
    const sh = ss.getSheetByName(s);
    const pairs = meta.getRange(1, 2 * i + 1, Math.max(meta.getLastRow(), 1), 2).getValues().filter(r => r[0] !== '');
    const picked = {};
    sh.getRange(6, 2, Math.max(pairs.length, 1), 1).getValues().forEach(r => { if (r[0]) picked[r[0]] = true; });
    pairs.forEach(p => { present[p[1]] = !!picked[p[0]]; });
  });
  return present;
}

// TEST : à lancer à la main (Exécuter > testCreate). Crée une feuille de démonstration et affiche l'erreur exacte s'il y en a une.
function testCreate() {
  const rows = [];
  SECT.forEach((s, i) => { for (let k = 1; k <= 5; k++) rows.push({ id: 't' + i + k, data: { nom: 'NOM' + k, prenom: 'Prenom' + k, sector: s, status: 'actif' } }); });
  const r = createSheet_({ id: 'test', title: 'Test', date: '2026-01-01', sector: '' }, rows);
  console.log('RESULTAT : ' + JSON.stringify(r));
}