/* Google Apps Script — à coller sur script.google.com (Nouveau projet).
   Propriétés du script (Paramètres du projet > Propriétés du script) :
   SUPABASE_URL, SUPABASE_ANON_KEY, SHEET_SECRET (le même secret que dans 1-supabase.sql)
   Après modification : Déployer > Gérer les déploiements > ✏ > Nouvelle version (l'adresse reste la même). */
const P = PropertiesService.getScriptProperties();
const SECT = ['Dely Ibrahim', 'Saïd Hamdine', 'Ben Aknoun'];
const RED = '#c8102e', BLACK = '#000000';
const TAILLES = ['XS', 'S', 'M', 'L', 'XL', 'XXL', '3XL'];
const JOURS = { reunion: 14, projet: 60, depense: 3650 };   // durée de synchronisation après la création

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
    if (b.action === 'recu') return out_(saveReceipt_(b));
    if (b.id === '_feuilles') return out_(listSheets_());
    if (b.id === '_fermer') return out_(closeSheet_(String(b.ssid || ''), b.force === true));
    if (b.id === '_bilan') return out_(reportBook_(b.b || {}));
    if (b.id === '_depense') return out_(expenseBook_(b.nouveau === true));
    const rows = sb_('/rest/v1/docs?select=id,data&collection=eq.members&limit=5000', jwt);
    if (b.action === 'projet') {
      const p = sb_('/rest/v1/docs?select=id,data&collection=eq.projects&id=eq.' + encodeURIComponent(b.id), jwt);
      if (!p.length) throw new Error('Projet introuvable');
      return out_(createProject_(p[0], rows));
    }
    return out_(createSheet_(b, rows));
  } catch (err) { return out_({ error: String(err.message || err) }); }
}

// Photo de reçu, déjà réduite par le site : rangée dans ton Drive, pas dans Supabase
function saveReceipt_(b) {
  const data = String(b.data || '');
  if (!data || data.length > 4e6) throw new Error('Photo trop lourde');
  const bytes = Utilities.base64Decode(data);
  if ((bytes[0] & 255) !== 0xFF || (bytes[1] & 255) !== 0xD8) throw new Error('Image JPEG attendue');
  const it = DriveApp.getFoldersByName('Reçus — gestion des membres');
  const dir = it.hasNext() ? it.next() : DriveApp.createFolder('Reçus — gestion des membres');
  const file = dir.createFile(Utilities.newBlob(bytes, 'image/jpeg', String(b.name || 'recu').slice(0, 80) + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: file.getUrl() };
}

// Les formules utilisent « ; » : c'est le séparateur d'une feuille en français
function newBook_(name) { const ss = SpreadsheetApp.create(name); ss.setSpreadsheetLocale('fr_FR'); return ss; }

function createSheet_(b, rows) {
  const members = rows.map(r => Object.assign({ id: r.id }, r.data)).filter(m => !m.deleted && m.status !== 'inactif');
  const sel = (b.sector || '').trim();
  const secs = SECT.indexOf(sel) >= 0 ? [sel] : SECT;
  const ss = newBook_('Présences — ' + (b.title || 'Réunion') + ' — ' + b.date);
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
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($B6<>"";COUNTIF($B$6:$B$' + (5 + n) + ';$B6)>1)').setBackground('#ffd6dc').setFontColor(RED).setRanges([sh.getRange(6, 2, n, 1)]).build(),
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

// ---- Résumé des réunions : photo à un instant donné, calculée par le site. Aucun déclencheur, rien ne revient vers le site.
const COUL = { 'Dely Ibrahim': '#c8102e', 'Ben Aknoun': '#2a78d6', 'Saïd Hamdine': '#eda100' };   // une couleur fixe par secteur
function reportBook_(b) {
  if (!b.L || !b.L.length) throw new Error('aucune réunion à résumer');
  const tx = v => { const s = String(v == null ? '' : v); return /^[=+\-@']/.test(s) ? "'" + s : s; };   // un nom n'est jamais une formule
  const pc = v => v == null ? '–' : v / 100, warns = [], GREY = '#666666';
  const ss = newBook_('Bilan des réunions — ' + tx(b.jour));
  try {
    // Un onglet : titre noir, sous-titre rouge, puis un tableau avec en-tête
    const tab = (name, title, cols, rows, widths) => {
      const sh = ss.insertSheet(name, ss.getSheets().length), w = cols.length;
      if (w > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
      if (rows.length + 4 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 4 - sh.getMaxRows());
      sh.setTabColor(RED); sh.setHiddenGridlines(true);
      sh.getRange(1, 1, 1, w).setBackground(BLACK).setFontColor('#ffffff').setFontSize(15).setFontWeight('bold').setVerticalAlignment('middle');
      sh.getRange(2, 1, 1, w).setBackground(RED).setFontColor('#ffffff').setFontWeight('bold');
      sh.getRange(1, 1).setValue(title); sh.getRange(2, 1).setValue(tx(b.periode));
      sh.getRange(4, 1, 1, w).setNumberFormat('@').setValues([cols.map(tx)]).setBackground(BLACK).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
      if (rows.length) {
        sh.getRange(5, 1, rows.length, 1).setNumberFormat('@');   // « 12/11 2026 » reste du texte, pas une date
        sh.getRange(5, 1, rows.length, w).setValues(rows).setHorizontalAlignment('center').setBorder(true, true, true, true, true, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
        sh.getRange(5, 1, rows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
      }
      widths.forEach((x, i) => sh.setColumnWidth(i + 1, x));
      sh.setRowHeight(1, 40); sh.setFrozenRows(4);
      return sh;
    };

    // Résumé
    const R = ss.getSheets()[0]; R.setName('Résumé');
    R.setTabColor(BLACK); R.setHiddenGridlines(true);
    for (let c = 1; c <= 6; c++) R.setColumnWidth(c, 150);
    R.getRange(1, 1, 1, 6).merge().setValue('BILAN DES RÉUNIONS').setBackground(BLACK).setFontColor('#ffffff').setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    R.getRange(2, 1, 1, 6).merge().setValue(tx(b.periode) + '  ·  ' + tx(b.filtre)).setBackground(RED).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    R.setRowHeight(1, 52); R.setRowHeight(4, 46); R.setRowHeight(5, 36);
    R.getRange(4, 1, 1, 6).setNumberFormat('@').setValues([b.k.map(x => tx(x[0]))]).setFontSize(24).setFontWeight('bold').setFontColor(RED).setBackground('#f5f5f5').setHorizontalAlignment('center').setVerticalAlignment('middle');
    R.getRange(5, 1, 1, 6).setValues([b.k.map(x => tx(x[1]))]).setFontSize(9).setFontColor(GREY).setBackground('#f5f5f5').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    const ns = b.secs.length;
    R.getRange(7, 1, 1, 6).setValues([['Secteur', 'Membres', 'Présence totale', 'Réunions de zone', 'Réunions du secteur', 'Jamais venus']]).setBackground(BLACK).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
    R.getRange(8, 1, ns, 6).setValues(b.secs.map(s => [tx(s[0]), s[1], pc(s[2]), pc(s[3]), pc(s[4]), s[5]])).setHorizontalAlignment('center').setBorder(true, true, true, true, true, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
    R.getRange(8, 3, ns, 3).setNumberFormat('0%');
    R.getRange(8, 1, ns, 1).setHorizontalAlignment('left').setFontWeight('bold');
    R.getRange(9 + ns, 1, 1, 6).merge().setValue('Un membre compte seulement pour les réunions de zone et les réunions de son secteur.').setFontColor(GREY).setFontStyle('italic');

    // Réunions de zone, secteur par secteur
    const Z = b.L.filter(x => !x.s), names = b.secs.map(s => s[0]);
    const lab = x => tx(x.c + ' ' + x.t), of = (x, s) => x.by.filter(y => y[0] === s)[0];
    let zs = null;
    if (Z.length) {
      zs = tab('Zone par secteur', 'PARTICIPATION DES SECTEURS AUX RÉUNIONS DE ZONE', ['Réunion'].concat(names, ['Total'], names.map(n => n + ' : présents')),
        Z.map(x => [lab(x)].concat(names.map(s => { const y = of(x, s); return y ? y[1] / y[2] : ''; }), [x.p / x.n], names.map(s => { const y = of(x, s); return y ? y[1] + ' sur ' + y[2] : '–'; }))),
        [260].concat(names.map(() => 120), [90], names.map(() => 150)));
      zs.getRange(5, 2, Z.length, names.length + 1).setNumberFormat('0%');
    }
    // Toutes les réunions
    const as = tab('Toutes les réunions', 'TOUTES LES RÉUNIONS', ['Réunion', 'Taux', 'Présents', 'Concernés', 'Date', 'Type'],
      b.L.map(x => [lab(x), x.p / x.n, x.p, x.n, "'" + x.d, x.s ? tx(x.s) : 'Zone']), [260, 90, 90, 90, 130, 150]);
    as.getRange(5, 2, b.L.length, 1).setNumberFormat('0%');
    // Jamais venus
    const nv = tab('Jamais venus', 'JAMAIS VENUS DEPUIS LE DÉBUT : ' + b.nev.length, ['Membre', 'Secteur', 'Réunions manquées'], b.nev.map(x => [tx(x[0]), tx(x[1]), x[2]]), [300, 160, 160]);
    nv.getRange(2, 1).setValue('Toutes les réunions passées qui concernent le membre');
    if (b.nev.length) nv.getRange(4, 1, b.nev.length + 1, 3).createFilter();
    else nv.getRange(5, 1).setValue('Tout le monde est venu au moins une fois 🎉');
    // Détail des membres
    const nm = b.L.length, ms = tab('Membres', 'DÉTAIL DES MEMBRES', ['Membre', 'Secteur', 'Présences', 'Concerné par', 'Taux'].concat(b.L.map(x => x.c + ' ' + x.t)),
      b.mem.map(m => [tx(m[0]), tx(m[1]), m[2], m[3], m[2] / m[3]].concat(m[4])), [240, 130, 90, 100, 70].concat(b.L.map(() => 95)));
    if (b.mem.length) {
      ms.getRange(5, 5, b.mem.length, 1).setNumberFormat('0%');
      ms.getRange(5, 6, b.mem.length, nm).setBackgrounds(b.mem.map(m => m[4].map(v => v === '✔' ? '#d9f2e3' : v === '✖' ? '#ffd6dc' : '#f1f1f1')));
      ms.getRange(4, 1, b.mem.length + 1, 5 + nm).createFilter();
    }
    ms.getRange(3, 1).setValue('✔ présent · ✖ absent · – pas concerné').setFontColor(GREY).setFontStyle('italic');
    ms.setFrozenColumns(1);

    // Graphiques : un problème sur l'un d'eux ne doit pas empêcher de livrer la feuille
    let row = 11 + ns;
    const chart = (title, sh, r, c, h, w, colors, max) => {
      try {
        let k = R.newChart().asColumnChart().addRange(sh.getRange(r, c, h, 1)).addRange(sh.getRange(r, w[0], h, w[1])).setNumHeaders(1).setTitle(title).setColors(colors)
          .setLegendPosition(w[1] > 1 ? Charts.Position.TOP : Charts.Position.NONE).setOption('width', 900).setOption('height', 360).setPosition(row, 1, 0, 0);
        k = k.setRange(0, max);
        R.insertChart(k.build()); row += 19;
      } catch (e) { warns.push('graphique « ' + title + ' » : ' + e.message); }
    };
    // Au-delà de 12 réunions les barres deviennent illisibles : le graphique garde les dernières, le tableau garde tout
    const plot = (title, sh, n, w, colors) => {
      const h = Math.min(n, 12);
      if (n <= 12) return chart(title, sh, 4, 1, n + 1, w, colors, 1);
      // plage continue obligatoire : copie des dernières lignes à droite du tableau
      const c0 = w[0] + w[1] + 8, v = [[''].concat(sh.getRange(4, w[0], 1, w[1]).getValues()[0])].concat(sh.getRange(5 + n - h, 1, h, 1).getValues().map((l, i) => [l[0]].concat(sh.getRange(5 + n - h + i, w[0], 1, w[1]).getValues()[0])));
      sh.getRange(4, c0, h + 1, 1 + w[1]).setValues(v).setFontColor('#999999');
      sh.getRange(5, c0 + 1, h, w[1]).setNumberFormat('0%');
      chart(title + ' (12 dernières)', sh, 4, c0, h + 1, [c0 + 1, w[1]], colors, 1);
    };
    if (zs) plot('Participation de chaque secteur aux réunions de zone', zs, Z.length, [2, names.length], names.map(n => COUL[n] || GREY));
    plot('Présence par réunion', as, b.L.length, [2, 1], [RED]);
    if (b.nev.length) chart('Membres jamais venus, par secteur', R, 7, 1, ns + 1, [6, 1], [RED], Math.max.apply(null, b.secs.map(s => s[5]).concat(4)));
    R.activate();
    SpreadsheetApp.flush();
    try { DriveApp.getFileById(ss.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { warns.push('partage : ' + e.message); }
    return { url: ss.getUrl(), warn: warns.join(' | ') };
  } catch (e) {
    try { DriveApp.getFileById(ss.getId()).setTrashed(true); } catch (x) { console.error(x); }
    throw e;
  }
}

// À lancer UNE fois à la main (Exécuter > setup) : filet de sécurité, vérifie les feuilles toutes les 5 minutes
function setup() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'syncAll') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncAll').timeBased().everyMinutes(5).create();
}

// Remises au trésorier : envoie les lignes cochées, puis écrit l'état renvoyé par le site dans la colonne M
function remits_(x) {
  if (!x.rm) return;
  const data = readRemits_(x), sig = hash_(data);
  if (sig === x.rsig && !x.wait) return;
  const st = sb_('/rest/v1/rpc/sheet_remit', null, { method: 'post', payload: JSON.stringify({ p_secret: P.getProperty('SHEET_SECRET'), p_id: x.projectId, p_sheet: x.fs, p_rows: data }) }) || {};
  const ss = SpreadsheetApp.openById(x.ssid);
  x.secs.forEach((name, i) => {
    const rg = ss.getSheetByName(name).getRange(ROW0, 13, NREM, 1), old = rg.getValues();
    const txt = old.map((_, k) => { const s = st[i + '-' + k]; return [!s ? '' : s.st === 'ok' ? '✔ Reçu : ' + s.a + ' DA' : s.st === 'void' ? '✖ Refusé' : '⏳ En attente']; });
    if (JSON.stringify(txt) !== JSON.stringify(old)) rg.setValues(txt);
  });
  x.rsig = sig; x.wt = Date.now();
  x.wait = Object.keys(st).some(k => st[k].st === 'pending');
}

// Lit une feuille et l'envoie à Supabase seulement si son contenu a changé
function sync_(x) {
  if (x.kind === 'depense') return expenses_(x);
  if (x.kind === 'projet') remits_(x);
  const data = x.kind === 'projet' ? readOrders_(x) : readPresent_(x), sig = hash_(data);
  if (sig === x.sig) return;
  const secret = P.getProperty('SHEET_SECRET');
  if (x.kind === 'projet') sb_('/rest/v1/rpc/project_sheet_sync', null, { method: 'post', payload: JSON.stringify({ p_secret: secret, p_id: x.projectId, p_holder: '', p_rows: data, p_sheet: x.fs || '' }) });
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
      if (!x) return;   // fermée entre-temps
      if (now - x.created > JOURS[x.kind || 'reunion'] * 864e5) { P.deleteProperty(k); return; }
      ids.push(x.ssid);
      try {
        const upd = DriveApp.getFileById(x.ssid).getLastUpdated().getTime();
        // remise en attente : on redemande son état au plus toutes les 15 min
        if (upd === x.seen && !(x.wait && now - (x.wt || 0) > 14 * 6e4) && !(x.kind === 'depense' && now - (x.wt || 0) > 59 * 6e4)) return;   // feuille inchangée : on ne l'ouvre pas (quota Google)
        sync_(x); x.seen = upd; save_(x);
      } catch (e) { console.error(x.ssid + ' : ' + e); }
    });
    // supprime les déclencheurs des vieilles feuilles (limite de 20)
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'onSheetEdit' && ids.indexOf(t.getTriggerSourceId()) < 0) ScriptApp.deleteTrigger(t); });
  } finally { lock.releaseLock(); }
}

// ---- Feuilles ouvertes : liste et fermeture depuis le site
function listSheets_() {
  migrate_();
  let warn = '';
  const tr = () => ScriptApp.getProjectTriggers();
  if (!tr().some(t => t.getHandlerFunction() === 'syncAll')) {   // sans lui, pas de ménage ni de rattrapage
    try { setup(); } catch (e) { warn = 'vérification toutes les 5 min impossible à activer : ' + e.message; }
  }
  const T = tr(), src = {};
  T.forEach(t => { if (t.getHandlerFunction() === 'onSheetEdit') src[t.getTriggerSourceId()] = 1; });
  const list = P.getKeys().filter(k => k.indexOf('f_') === 0).map(k => JSON.parse(P.getProperty(k))).filter(x => x).map(x => {
    let name = 'Feuille introuvable', gone = true;
    try { const f = DriveApp.getFileById(x.ssid); name = f.getName(); gone = f.isTrashed(); } catch (e) { console.error(x.ssid + ' : ' + e); }
    return { ssid: x.ssid, kind: x.kind || 'reunion', name: name, gone: gone, created: x.created, live: !!src[x.ssid] };
  }).sort((a, b) => b.created - a.created);
  return { ok: true, n: T.length, max: 20, warn: warn, list: list };
}

function closeSheet_(ssid, force) {
  if (!/^[\w-]{10,}$/.test(ssid)) throw new Error('feuille inconnue');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    migrate_();
    const x = load_(ssid);
    let f = null; try { f = DriveApp.getFileById(ssid); } catch (e) { console.error(ssid + ' : ' + e); }
    // plus suivie par le script : on ne touche qu'à un fichier qu'il a créé
    if (!x && (!f || !/^(\(ancienne\) )*(Projet|Présences|Dépenses) — /.test(f.getName()))) throw new Error('feuille inconnue');
    if (x && !force) {
      try { sync_(x); } catch (e) { return { retry: true, error: 'Les dernières lignes n’ont pas pu être récupérées (' + e.message + ')' }; }
    }
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'onSheetEdit' && t.getTriggerSourceId() === ssid) ScriptApp.deleteTrigger(t); });
    P.deleteProperty('f_' + ssid);
    let warn = '';
    try { if (f) f.setTrashed(true); } catch (e) { warn = 'mets la feuille à la corbeille toi-même (' + e.message + ')'; }
    return { ok: true, warn: warn };
  } finally { lock.releaseLock(); }
}

// ---- Feuille des dépenses du trésorier : une seule, permanente. Colonnes A à I visibles, J = identifiant caché de la ligne
const ND = 500, PAYP = 'Paiement produit', CATS = [PAYP, 'Peinture', 'Tissu', 'Transport', 'Tenue', 'Autre'];
function expenseBook_(fresh) {
  const cur = P.getKeys().filter(k => k.indexOf('f_') === 0).map(k => JSON.parse(P.getProperty(k))).filter(x => x && x.kind === 'depense')[0];
  if (cur && !fresh) {
    try { const f = DriveApp.getFileById(cur.ssid); if (!f.isTrashed()) return { url: f.getUrl(), warn: '' }; } catch (e) { console.error(e); }
  }
  const ss = newBook_('Dépenses — Trésorier'), sh = ss.getSheets()[0].setName('Dépenses'), meta = ss.insertSheet('_data'), last = ROW0 + ND - 1, warns = [];
  const head = (a, bg) => sh.getRange(a).setBackground(bg).setFontColor('#ffffff').setFontWeight('bold');
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  sh.setTabColor(RED); sh.setHiddenGridlines(true);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setBackground('#0d0b0b').setFontColor('#f3eded');
  sh.getRange('A1:I1').merge().setValue('DÉPENSES').setFontSize(16).setVerticalAlignment('middle'); head('A1:I1', BLACK);
  sh.getRange('A2:I2').merge().setValue('Argent sorti de la caisse par le trésorier'); head('A2:I2', RED);
  sh.getRange('A3:I3').merge().setFormula('="Total coché : "&TEXT(SUMPRODUCT(C' + ROW0 + ':C' + last + '*H' + ROW0 + ':H' + last + ');"# ##0")&" DA"').setFontWeight('bold').setFontColor('#ff6b82').setFontSize(13);
  sh.getRange('A4:I5').merge().setValue('1 ligne = 1 dépense. Remplis la ligne, puis coche « Envoyer » : elle arrive sur le site, à confirmer. Pour un « Paiement produit », le projet et « Payé à » sont obligatoires. Ne modifie plus une ligne déjà confirmée.').setFontStyle('italic').setFontColor('#a39a98').setWrap(true).setVerticalAlignment('middle');
  sh.getRange('A6:I6').setValues([['N°', 'Date', 'Montant (DA)', 'Type', 'Projet', 'Payé à', 'Détail', 'Envoyer', 'État']]); head('A6:I6', RED);
  const nums = []; for (let k = 1; k <= ND; k++) nums.push([k]);
  sh.getRange(ROW0, 1, ND, 1).setValues(nums).setHorizontalAlignment('center').setFontColor('#a39a98');
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange(ROW0, 2, ND, 1).setNumberFormat('dd/mm/yyyy').setDataValidation(dv().requireDate().setAllowInvalid(false).setHelpText('Une date, ex. 23/12/2026. Vide = aujourd’hui').build());
  sh.getRange(ROW0, 3, ND, 1).setNumberFormat('#,##0').setDataValidation(dv().requireNumberBetween(1, 100000000).setAllowInvalid(false).setHelpText('Montant en DA, chiffres seulement').build());
  sh.getRange(ROW0, 4, ND, 1).setDataValidation(dv().requireValueInList(CATS, true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 5, ND, 1).setDataValidation(dv().requireValueInRange(meta.getRange(1, 1, 300, 1), true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 8, ND, 1).insertCheckboxes().setHorizontalAlignment('center');
  const body = sh.getRange(ROW0, 1, ND, 9);
  body.setBorder(true, true, true, true, true, true, '#3a3030', SpreadsheetApp.BorderStyle.SOLID);
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$H' + ROW0 + '=TRUE').setBackground('#3a1218').setFontColor('#ffffff').setRanges([body]).build()]);
  const pr = sh.getRange(ROW0, 9, ND, 2).protect().setDescription('État rempli par le site'); pr.removeEditors(pr.getEditors());
  [45, 100, 120, 150, 170, 150, 230, 80, 190].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.hideColumns(10); sh.setRowHeight(1, 44); sh.setRowHeight(4, 30); sh.setRowHeight(5, 30); sh.setFrozenRows(6);
  meta.hideSheet(); SpreadsheetApp.flush();
  const x = { ssid: ss.getId(), kind: 'depense', created: Date.now() };
  try { sync_(x); } catch (e) { DriveApp.getFileById(x.ssid).setTrashed(true); throw new Error('Supabase a refusé la feuille (SQL installé ? secret identique ?) : ' + e.message); }
  if (cur) {
    try { sync_(cur); DriveApp.getFileById(cur.ssid).setName('(ancienne) Dépenses — Trésorier'); } catch (e) { warns.push('ancienne feuille : ' + e.message); }
    P.deleteProperty('f_' + cur.ssid);
  }
  save_(x);
  DriveApp.getFileById(x.ssid).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  try { ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create(); } catch (e) { warns.push('mise à jour toutes les 5 min au lieu d’instantanée (' + e.message + ')'); }
  return { url: ss.getUrl(), warn: warns.join(' | ') };
}

function expenses_(x) {
  const ss = SpreadsheetApp.openById(x.ssid), sh = ss.getSheetByName('Dépenses'), meta = ss.getSheetByName('_data');
  if (!sh) throw new Error('onglet « Dépenses » introuvable : ne le renomme pas');
  const n = sh.getMaxRows() - ROW0 + 1, tz = ss.getSpreadsheetTimeZone(), pid = {}, rows = {}, used = {}, bad = {};
  const pj = meta.getRange(1, 1, 300, 2).getValues(); pj.forEach(r => { if (r[0]) pid[r[0]] = r[1]; });
  const v = sh.getRange(ROW0, 2, n, 9).getValues();
  const ids = v.map((r, i) => {   // l'identifiant suit la ligne si on en supprime une autre ; une ligne copiée en reçoit un nouveau
    const on = r[6] === true; let id = String(r[8] || '');
    if (used[id]) id = '';
    if (!on) { if (id) used[id] = 1; return [id]; }
    const a = Math.round(+r[1]) || 0;
    if (a <= 0) bad[i] = '⚠ Écris le montant';
    else if (r[2] === PAYP && !pid[r[3]]) bad[i] = '⚠ Choisis le projet';
    else if (r[2] === PAYP && !String(r[4]).trim()) bad[i] = '⚠ Écris « Payé à »';
    if (!id && !bad[i]) id = Utilities.getUuid();
    if (id) used[id] = 1;
    if (!bad[i]) rows[id] = { a: a, d: r[0] && r[0].getTime ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : '', c: String(r[2] || ''), p: pid[r[3]] || '', b: String(r[4] || ''), l: String(r[5] || '') };
    return [id];
  });
  // identifiants écrits AVANT l'envoi : si l'envoi échoue, le suivant reprend les mêmes, donc pas de doublon
  if (ids.some((d, i) => d[0] !== String(v[i][8] || ''))) { sh.getRange(ROW0, 10, n, 1).setValues(ids); SpreadsheetApp.flush(); }
  const res = sb_('/rest/v1/rpc/sheet_out', null, { method: 'post', payload: JSON.stringify({ p_secret: P.getProperty('SHEET_SECRET'), p_sheet: x.ssid, p_rows: rows }) }) || {};
  const st = res.st || {};
  const txt = v.map((r, i) => { const s = st[ids[i][0]]; return [bad[i] || (!s ? '' : s.st === 'ok' ? '✔ Confirmé : ' + s.a + ' DA' : s.st === 'void' ? '✖ Refusé' : '⏳ En attente')]; });
  if (txt.some((t, i) => t[0] !== v[i][7])) sh.getRange(ROW0, 9, n, 1).setValues(txt);
  const seen = {}, list = Object.keys(res.pj || {}).map(id => { let l = String(res.pj[id] || '').trim() || id; if (seen[l]) l += ' (' + id + ')'; seen[l] = 1; return [l, id]; })
    .sort((a, b) => a[0].localeCompare(b[0])).slice(0, 300);
  while (list.length < 300) list.push(['', '']);
  if (JSON.stringify(list) !== JSON.stringify(pj)) {
    // projet renommé sur le site : on corrige aussi les lignes déjà remplies, sinon elles perdraient leur projet
    const byId = {}; list.forEach(l => { if (l[1]) byId[l[1]] = l[0]; });
    const col = v.map(r => [byId[pid[r[3]]] || r[3]]);
    meta.getRange(1, 1, 300, 2).setValues(list); SpreadsheetApp.flush();
    if (col.some((c, i) => c[0] !== v[i][3])) sh.getRange(ROW0, 5, n, 1).setValues(col);
  }
  x.wt = Date.now();
  x.wait = Object.keys(st).some(k => st[k].st === 'pending');
}

// ---- Feuille d'un projet : un onglet par secteur, rempli par son collecteur
const ROW0 = 7;   // première ligne de saisie
const NREM = 20;  // lignes de remise au trésorier par onglet
function createProject_(proj, rows) {
  const p = proj.data, orders = p.orders || {}, price = +p.price || 0, warns = [];
  const all = rows.map(r => Object.assign({ id: r.id }, r.data)).filter(m => !m.deleted && (m.status !== 'inactif' || orders[m.id]))
    .sort((a, c) => (a.nom + a.prenom).localeCompare(c.nom + c.prenom));
  if (!all.length) throw new Error('Aucun membre');
  const seen = {};
  all.forEach(m => { m.label = (m.nom + ' ' + m.prenom).trim(); if (seen[m.label]) m.label += ' (' + m.id + ')'; seen[m.label] = 1; });
  const ss = newBook_('Projet — ' + p.name), first = ss.getSheets()[0], meta = ss.insertSheet('_data');
  SECT.forEach((sec, i) => {
    const list = all.filter(m => m.sector === sec), pre = [];
    // Commandes déjà sur le site : une ligne par membre et par taille
    list.filter(m => orders[m.id]).forEach(m => {
      const o = orders[m.id], by = o.s || { [o.t || '']: +o.q || 1 };
      Object.keys(by).forEach(t => pre.push([m.label, TAILLES.indexOf(t) < 0 ? '' : t, by[t], '']));
    });
    const len = Math.max(list.length, 1);
    meta.getRange(1, 2 * i + 1, len, 2).setValues(list.length ? list.map(m => [m.label, m.id]) : [['', '']]);
    projectTab_(ss.insertSheet(sec, i), sec, p, price, pre, meta.getRange(1, 2 * i + 1, len, 1), Math.max(pre.length, list.length) + 20);
  });
  ss.deleteSheet(first);
  meta.hideSheet();
  SpreadsheetApp.flush();
  const x = { ssid: ss.getId(), fs: ss.getId(), secs: SECT, kind: 'projet', projectId: proj.id, created: Date.now(), sig: '', rsig: '', rm: 1 };
  // Premier envoi : si la fonction SQL manque ou si le secret est faux, on le sait tout de suite et on ne laisse pas de feuille morte
  try { sync_(x); } catch (e) { DriveApp.getFileById(x.ssid).setTrashed(true); throw new Error('Supabase a refusé la feuille (SQL installé ? secret identique ?) : ' + e.message); }
  // Une seule feuille active par projet : l'ancienne n'est plus lue
  P.getKeys().filter(k => k.indexOf('f_') === 0).forEach(k => {
    const o = JSON.parse(P.getProperty(k));
    if (o.projectId !== proj.id) return;
    try { sync_(o); const f = DriveApp.getFileById(o.ssid); f.setName('(ancienne) ' + f.getName()); } catch (e) { warns.push('ancienne feuille : ' + e.message); }
    P.deleteProperty(k);
  });
  save_(x);
  DriveApp.getFileById(x.ssid).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  try { ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create(); } catch (e) { warns.push('mise à jour toutes les 5 min au lieu d’instantanée (' + e.message + ')'); }
  return { url: ss.getUrl(), warn: warns.join(' | ') };
}

function projectTab_(sh, sec, p, price, pre, names, n) {
  const last = ROW0 + n - 1, col = (c, abs) => abs ? '$' + c + '$' + ROW0 + ':$' + c + '$' + last : c + ROW0 + ':' + c + last;
  const head = (a, bg) => sh.getRange(a).setBackground(bg).setFontColor('#ffffff').setFontWeight('bold');
  sh.setTabColor(RED); sh.setHiddenGridlines(true);
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setBackground('#0d0b0b').setFontColor('#f3eded');
  sh.getRange('A1:F1').merge().setValue(String(p.name).toUpperCase()).setFontSize(16).setVerticalAlignment('middle'); head('A1:F1', BLACK);
  sh.getRange('A2:F2').merge().setValue(sec + (price ? '  ·  Prix : ' + price + ' DA' : '')); head('A2:F2', RED);
  sh.getRange('A3:F3').merge().setFormula('="Encaissé : "&TEXT(SUM(' + col('E') + ');"# ##0")&" DA   ·   "&COUNTA(' + col('B') + ')&" ligne(s)"').setFontWeight('bold').setFontColor('#ff6b82').setFontSize(13);
  sh.getRange('A4:B4').merge().setValue('Nom du collecteur (obligatoire) →').setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange('C4:F4').merge().setBackground('#ffffff').setFontColor(BLACK).setFontWeight('bold');
  sh.getRange('A5:F5').merge().setValue('1 ligne = 1 membre' + (p.sizes ? ' et 1 taille' : '') + '. « Encaissé » = total reçu de ce membre : s’il repaye, remplace par le nouveau total. Rouge = doublon.').setFontStyle('italic').setFontColor('#a39a98').setWrap(true);
  sh.getRange('A6:F6').setValues([['N°', 'Membre', 'Taille', 'Quantité', 'Encaissé (DA)', 'À payer (DA)']]); head('A6:F6', RED);
  const nums = [], tot = [];
  for (let k = 0; k < n; k++) { const l = ROW0 + k; nums.push([k + 1]); tot.push(['=IF(B' + l + '="";"";MAX(1;D' + l + ')*' + price + ')']); }
  sh.getRange(ROW0, 1, n, 1).setValues(nums).setHorizontalAlignment('center').setFontColor('#a39a98');
  sh.getRange(ROW0, 5, n, 2).setNumberFormat('#,##0');
  if (price) sh.getRange(ROW0, 6, n, 1).setFormulas(tot).setFontColor('#a39a98'); else sh.hideColumns(6);
  if (pre.length) sh.getRange(ROW0, 2, pre.length, 4).setValues(pre);
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange(ROW0, 2, n, 1).setDataValidation(dv().requireValueInRange(names, true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 3, n, 1).setDataValidation(dv().requireValueInList(TAILLES, true).setAllowInvalid(false).build());
  sh.getRange(ROW0, 4, n, 1).setDataValidation(dv().requireNumberBetween(1, 100).setAllowInvalid(false).setHelpText('Quantité entre 1 et 100').build());
  sh.getRange(ROW0, 5, n, 1).setDataValidation(dv().requireNumberBetween(0, 10000000).setAllowInvalid(false).setHelpText('Montant en DA, chiffres seulement').build());
  const body = sh.getRange(ROW0, 1, n, 6);
  body.setBorder(true, true, true, true, true, true, '#3a3030', SpreadsheetApp.BorderStyle.SOLID);
  const rule = (f, bg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg).setFontColor('#ffffff').setRanges([body]).build();
  sh.setConditionalFormatRules([
    rule('=AND($B' + ROW0 + '<>"";SUMPRODUCT((' + col('B', 1) + '=$B' + ROW0 + ')*(' + col('C', 1) + '=$C' + ROW0 + '))>1)', RED),
    rule('=$B' + ROW0 + '<>""', '#3a1218')
  ]);
  if (p.sizes) {
    sh.getRange('H6:I6').setValues([['Taille', 'Pièces']]); head('H6:I6', RED);
    sh.getRange(ROW0, 8, TAILLES.length + 1, 1).setValues(TAILLES.concat('Total').map(t => [t])).setFontWeight('bold');
    // quantité vide = 1 pièce
    const f = TAILLES.map((t, i) => ['=SUMPRODUCT((' + col('B', 1) + '<>"")*(' + col('C', 1) + '=H' + (ROW0 + i) + ')*((' + col('D', 1) + '="")+' + col('D', 1) + '))']);
    sh.getRange(ROW0, 9, f.length + 1, 1).setFormulas(f.concat([['=SUM(I' + ROW0 + ':I' + (ROW0 + f.length - 1) + ')']])).setFontWeight('bold');
  } else sh.hideColumns(3);
  // Bloc « Transfert au trésorier »
  const r2 = ROW0 + NREM - 1, km = 'K' + ROW0 + ':K' + r2, lm = 'L' + ROW0 + ':L' + r2;
  sh.getRange('K1:M1').merge().setValue('TRANSFERT AU TRÉSORIER').setVerticalAlignment('middle'); head('K1:M1', BLACK);
  sh.getRange('K2:M2').merge().setValue(sec); head('K2:M2', RED);
  sh.getRange('K3:M3').merge().setFormula('="Reste sur toi : "&TEXT(SUM(' + col('E') + ')-SUMPRODUCT(' + km + '*' + lm + ');"# ##0")&" DA"').setFontWeight('bold').setFontColor('#ff6b82').setFontSize(13);
  sh.getRange('K4:M5').merge().setValue('Tu donnes l’argent au trésorier ? Écris le montant, puis coche « Transférer ». 1 ligne = 1 remise : ne modifie pas une ligne déjà reçue, prends la suivante.').setFontStyle('italic').setFontColor('#a39a98').setWrap(true);
  sh.getRange('K6:M6').setValues([['Montant remis (DA)', 'Transférer', 'État']]); head('K6:M6', RED);
  sh.getRange(ROW0, 11, NREM, 1).setNumberFormat('#,##0').setDataValidation(dv().requireNumberBetween(1, 10000000).setAllowInvalid(false).setHelpText('Montant en DA, chiffres seulement').build());
  sh.getRange(ROW0, 12, NREM, 1).insertCheckboxes().setHorizontalAlignment('center');
  sh.getRange(ROW0, 11, NREM, 3).setBorder(true, true, true, true, true, true, '#3a3030', SpreadsheetApp.BorderStyle.SOLID);
  const pr = sh.getRange(ROW0, 13, NREM, 1).protect().setDescription('État rempli par le site');
  pr.removeEditors(pr.getEditors());
  [45, 250, 75, 85, 125, 115, 20, 75, 75, 20, 150, 90, 170].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(1, 44); sh.setRowHeight(4, 30); sh.setRowHeight(5, 40); sh.setFrozenRows(6);
}

// { idMembre: { s: {taille: quantité}, p: total encaissé, h: collecteur } } ; les anciennes feuilles ont un seul onglet « Commandes »
function readOrders_(x) {
  const ss = SpreadsheetApp.openById(x.ssid), meta = ss.getSheetByName('_data'), rows = {}, last = Math.max(meta.getLastRow(), 1);
  (x.secs || ['Commandes']).forEach((name, i) => {
    const sh = ss.getSheetByName(name), ids = {};
    if (!sh) throw new Error('onglet « ' + name + ' » introuvable : ne le renomme pas');
    meta.getRange(1, 2 * i + 1, last, 2).getValues().forEach(r => { if (r[0]) ids[r[0]] = r[1]; });
    const h = String(sh.getRange('C4').getValue() || '').trim() || (x.secs ? 'Collecteur ' + name : 'Responsable feuille');
    sh.getRange(ROW0, 2, sh.getMaxRows() - ROW0 + 1, 4).getValues().forEach(r => {
      const id = ids[r[0]];
      if (!id) return;
      const o = rows[id] = rows[id] || { s: {}, p: 0, h: h }, t = String(r[1] || ''), q = Math.max(1, Math.round(+r[2]) || 1);
      o.s[t] = (o.s[t] || 0) + q;
      o.p += Math.max(0, Math.round(+r[3]) || 0);
    });
  });
  return rows;
}

// { "onglet-ligne": { a: montant, h: collecteur } } : seulement les lignes cochées
function readRemits_(x) {
  const ss = SpreadsheetApp.openById(x.ssid), out = {};
  x.secs.forEach((name, i) => {
    const sh = ss.getSheetByName(name);
    if (!sh) throw new Error('onglet « ' + name + ' » introuvable : ne le renomme pas');
    const h = String(sh.getRange('C4').getValue() || '').trim() || 'Collecteur ' + name;
    sh.getRange(ROW0, 11, NREM, 2).getValues().forEach((r, k) => { const a = Math.round(+r[0]) || 0; if (r[1] === true && a > 0) out[i + '-' + k] = { a: a, h: h }; });
  });
  return out;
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