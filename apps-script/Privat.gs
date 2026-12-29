/**
 * DomesTIC, secció «Metges i escola»: llegeix carpetes del Drive de qui l'instal·la.
 * Cada persona en té un de propi, al seu compte de Google i amb la seua clau. Torna noms i
 * enllaços de documents, i guarda les fotos noves que s'hi envien des de l'app, només dins de
 * les carpetes de GRUPS. No canvia ni esborra cap document, i no toca el full compartit.
 * També guarda les despeses personals en un full de càlcul propi, al mateix Drive.
 *
 * Instal·lació (cada persona, al seu compte): script.google.com > Projecte nou, enganxa
 * aquest codi, omple GRUPS, executa "configurar" i publica com a aplicació web
 * (Executa com: Jo; Qui hi té accés: Qualsevol).
 *
 * Perquè l'app llija el text de les fotos: Serveis (+) > Drive API > Afig. Sense això també
 * guarda les fotos, però la fitxa s'ha d'omplir a mà.
 *
 * IMPORTANT: el repositori és públic. No hi puges mai GRUPS ni FULLS ni RENDA omplits.
 *
 * Cada carpeta és l'enllaç de Drive entre cometes, o bé:
 *   { c: 'enllaç', solta: true }   només els documents solts, sense subcarpetes
 *   { c: 'enllaç', enllac: true }  només l'enllaç a la carpeta (per a carpetes de fotos)
 * "fitxers" (opcional) són enllaços a documents concrets.
 *
 * DESCRIPCIONS (opcional) és l'enllaç a una carpeta privada amb fitxers .txt. Cada línia és
 * "id o enllaç del document | descripció curta". Si un document es repetix, val el fitxer més
 * nou. La descripció que escrigues als detalls d'un document al Drive passa davant de totes.
 *
 * RENDA (opcional) és l'enllaç a la carpeta de la declaració de la renda, on van els tiquets.
 *
 * FULLS (opcional) són pestanyes d'un full de càlcul teu que l'app mostra, només en els aparells
 * connectats a este script. Només es lligen: { clau: 'mora' o 'cb', nom, ic, llibre: 'enllaç', pestanya }
 *
 * CONVIDATS (opcional) són altres persones que poden usar este script amb una clau pròpia i limitada:
 *   { virtudes: { nom: 'Virtudes', fulls: ['mora', 'cb'], renda: true, foto: true } }
 * Només veuen eixos FULLS i les seues despeses personals, que van a un full de càlcul a banda en este Drive.
 * Amb renda, els seus tiquets van a la carpeta RENDA de l'amo, amb el seu nom, i l'amo veu la seua llista; amb
 * foto, poden llegir un tiquet amb la càmera. Mai veuen els documents, ni la renda ni les despeses de l'amo.
 * La clau es crea sola quan l'app la demana.
 */
var RENDA = '';
var DESCRIPCIONS = '';
var GRUPS = [
  { nom: 'Metges', carpetes: [], fitxers: [] },
  { nom: 'Escola', carpetes: [], fitxers: [] }
];
var FULLS = [];
var CONVIDATS = {};

function configurar() {
  var props = PropertiesService.getScriptProperties();
  var clau = props.getProperty('CLAU');
  if (!clau) {
    clau = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
    props.setProperty('CLAU', clau);
  }
  llista_().forEach(function (g) {
    var amb = g.carpetes.reduce(function (s, c) { return s + c.fitxers.filter(function (f) { return f.desc; }).length; }, 0);
    var n = g.carpetes.reduce(function (s, c) { return s + c.fitxers.length; }, 0);
    Logger.log(g.nom + ': ' + n + ' documents, ' + amb + ' amb descripció' + (g.errors ? ', ' + g.errors + ' carpetes o documents que no s\'han pogut obrir' : ''));
  });
  FULLS.forEach(function (f) { Logger.log(f.nom + ': ' + pestanya_(f.clau).files.length + ' files'); });
  Logger.log(lector_() ? 'Lector de fotos: activat' : 'Lector de fotos: NO activat. Prem el + de Serveis, tria Drive API i prem Afig.');
  if (typeof activarVista === 'function') activarVista(); // Vehicles i Cases, si el script du eixa part
  Logger.log('Clau privada: ' + clau);
}

var CONVIDAT = ''; // qui fa la petició, si no és l'amo; ho posa doPost
function clauDe_(qui, crea) {
  var props = PropertiesService.getScriptProperties(), clau = props.getProperty('CLAU_' + qui);
  if (!clau && crea) {
    clau = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
    props.setProperty('CLAU_' + qui, clau);
  }
  return clau;
}
function convidat_(key) {
  return Object.keys(CONVIDATS).filter(function (q) { var c = clauDe_(q); return !!c && c === key; })[0] || '';
}
function convidatFa_(cos) {
  var C = CONVIDATS[CONVIDAT];
  if (cos.accio === 'full') return C.fulls.indexOf(cos.clau) >= 0 ? pestanya_(cos.clau) : { ok: false, error: 'full' };
  if (cos.accio === 'despeses') { var r = despeses_(cos.canvis); r.url = ''; return r; }
  if (cos.accio === 'renda') { // sense la carpeta ni els enllaços: són de l'amo
    if (!C.renda) return { ok: true, renda: false };
    var q = renda_(cos); q.carpeta = '';
    (q.renda || []).forEach(function (x) { x.tiquets = x.tiquets.map(function () { return 'guardat'; }); });
    return q;
  }
  if (cos.accio === 'llig' && C.foto) return llig_(cos);
  if (cos.accio) return { ok: false, error: 'permis' };
  return { ok: true, grups: [], desa: false, lector: !!C.foto && lector_(), renda: !!(C.renda && RENDA),
    fulls: FULLS.filter(function (f) { return C.fulls.indexOf(f.clau) >= 0; }).map(function (f) { return { clau: f.clau, nom: f.nom, ic: f.ic }; }) };
}

function id_(enllac) {
  var m = String(enllac).match(/[-\w]{25,}/);
  return m ? m[0] : String(enllac);
}

function descripcions_() {
  var d = {}, ll = [];
  if (!DESCRIPCIONS) return d;
  try {
    var fs = DriveApp.getFolderById(id_(DESCRIPCIONS)).getFilesByType('text/plain');
    while (fs.hasNext()) ll.push(fs.next());
    ll.sort(function (a, b) { return a.getLastUpdated().getTime() - b.getLastUpdated().getTime(); });
    ll.forEach(function (f) {
      f.getBlob().getDataAsString('UTF-8').split(/\r?\n/).forEach(function (l) {
        var i = l.indexOf('|');
        if (i > 0) d[id_(l.slice(0, i).trim())] = l.slice(i + 1).trim();
      });
    });
  } catch (e) { Logger.log('No s\'han pogut llegir les descripcions: ' + e); }
  return d;
}

function fitxer_(f, desc) {
  return { nom: f.getName(), url: f.getUrl(), tipus: f.getMimeType(), data: f.getLastUpdated().getTime(),
    desc: (f.getDescription() || desc[f.getId()] || '').slice(0, 200) };
}

function carpeta_(c, cami, opcions, eixida, desc) {
  var d = { nom: cami, url: c.getUrl(), fitxers: [] };
  eixida.push(d);
  if (opcions.enllac) { d.enllac = true; return; }
  var fs = c.getFiles();
  while (fs.hasNext()) d.fitxers.push(fitxer_(fs.next(), desc));
  d.fitxers.sort(function (a, b) { return b.data - a.data; });
  if (opcions.solta) return;
  var subs = c.getFolders(), ll = [];
  while (subs.hasNext()) ll.push(subs.next());
  ll.sort(function (a, b) { return a.getName().localeCompare(b.getName()); });
  ll.forEach(function (s) { carpeta_(s, cami + ' › ' + s.getName(), {}, eixida, desc); });
}

function llista_() {
  var desc = descripcions_();
  return GRUPS.map(function (g) {
    var eixida = [], solts = [], errors = 0;
    (g.carpetes || []).forEach(function (x) {
      var o = typeof x === 'string' ? { c: x } : x;
      try { var c = DriveApp.getFolderById(id_(o.c)); carpeta_(c, c.getName(), o, eixida, desc); } catch (e) { errors++; }
    });
    (g.fitxers || []).forEach(function (x) {
      try { solts.push(fitxer_(DriveApp.getFileById(id_(x)), desc)); } catch (e) { errors++; }
    });
    if (solts.length) eixida.push({ nom: 'Documents solts', url: '', fitxers: solts });
    return { nom: g.nom, errors: errors, carpetes: eixida.filter(function (d) { return d.fitxers.length || d.nom.indexOf(' › ') < 0; }) };
  });
}

// Torna sencera una pestanya de FULLS, i cap altra. No escriu mai res.
function pestanya_(clau) {
  var f = FULLS.filter(function (x) { return x.clau === clau; })[0];
  if (!f) return { ok: false, error: 'full' };
  var llibre = SpreadsheetApp.openById(id_(f.llibre)), zona = llibre.getSpreadsheetTimeZone();
  var files = llibre.getSheetByName(f.pestanya).getDataRange().getValues().map(function (fila) {
    return fila.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, zona, 'yyyy-MM-dd') : v; });
  });
  while (files.length && files[files.length - 1].every(function (v) { return v === ''; })) files.pop();
  return { ok: true, files: files };
}

// L'única escriptura als FULLS, quan l'amo marca «Fet» a l'app en una reserva de Mora: «Sí» a la columna Missatge, o
// «cridat» darrere del que ja hi haja a Revisar.
// La reserva es busca pel número i les dates; si no n'hi ha exactament una, no toca res.
function moraFet_(cos) {
  var f = FULLS.filter(function (x) { return x.clau === 'mora'; })[0];
  if (!f) return { ok: false, error: 'full' };
  var pany = LockService.getScriptLock();
  pany.waitLock(20000);
  try {
    var llibre = SpreadsheetApp.openById(id_(f.llibre)), zona = llibre.getSpreadsheetTimeZone(), sh = llibre.getSheetByName(f.pestanya);
    var files = sh.getDataRange().getValues(), net = function (v) { return String(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim(); };
    var cap = files[0].map(net), col = function (n) { for (var i = 0; i < cap.length; i++) if (cap[i].indexOf(n) === 0) return i; return -1; };
    var cE = col('data entrada'), cX = col('data eixida'), cN = col('num. reserva'), cM = col(cos.accio === 'cridat' ? 'revisar' : 'missatge');
    if (cE < 0 || cX < 0 || cN < 0 || cM < 0) return { ok: false, error: 'columnes' };
    var dia = function (v) { return v instanceof Date ? Utilities.formatDate(v, zona, 'yyyy-MM-dd') : String(v); }, bones = [];
    for (var i = 1; i < files.length; i++) {
      if (cos.ent && dia(files[i][cE]) === cos.ent && dia(files[i][cX]) === cos.eix && String(files[i][cN]) === String(cos.num)) bones.push(i);
    }
    if (bones.length !== 1) return { ok: false, error: 'reserva' };
    var ara = files[bones[0]][cM], nou = cos.accio !== 'cridat' ? (net(ara) === 'si' ? '' : 'Sí') : /cridat|cridada|trucat|trucada/.test(net(ara)) ? '' : (ara === '' ? '' : ara + ' · ') + 'cridat';
    if (nou) { sh.getRange(bones[0] + 1, cM + 1).setValue(nou); SpreadsheetApp.flush(); }
    return { ok: true, escrit: true };
  } finally { pany.releaseLock(); }
}

function lector_() { return typeof Drive !== 'undefined' && !!Drive.Files; }

// Torna la carpeta només si és una de les de GRUPS o està dins d'una d'elles.
function permesa_(id) {
  var dins = {}, sola = {};
  GRUPS.forEach(function (g) {
    (g.carpetes || []).forEach(function (x) {
      var o = typeof x === 'string' ? { c: x } : x;
      if (!o.enllac) (o.solta ? sola : dins)[id_(o.c)] = true;
    });
  });
  var c = DriveApp.getFolderById(id_(id)), nivell = [c];
  if (sola[c.getId()]) return c;
  for (var n = 0; n < 10 && nivell.length; n++) {
    var amunt = [];
    for (var i = 0; i < nivell.length; i++) {
      if (dins[nivell[i].getId()]) return c;
      var ps = nivell[i].getParents();
      while (ps.hasNext()) amunt.push(ps.next());
    }
    nivell = amunt;
  }
  return null;
}

function blob_(cos, nom) {
  if (!/^(image\/[\w.+-]+|application\/pdf)$/.test(cos.tipus || '')) throw new Error('tipus');
  return Utilities.newBlob(Utilities.base64Decode(cos.dades), cos.tipus, nom);
}

function net_(t, max) { return String(t || '').replace(/[\\\/\s]+/g, ' ').trim().slice(0, max); }

// Llig el text d'una foto amb el lector de Google Drive. El document de treball s'esborra.
function llig_(cos) {
  if (!lector_()) return { ok: false, error: 'lector' };
  var doc = Drive.Files.create({ name: 'DomesTIC lectura temporal', mimeType: 'application/vnd.google-apps.document' }, blob_(cos, 'foto'), { ocrLanguage: 'ca' });
  try { return { ok: true, text: DocumentApp.openById(doc.id).getBody().getText().slice(0, 20000) }; }
  finally { Drive.Files.remove(doc.id); }
}

// Guarda la foto original. Si ja hi és (mateix nom i mida, per un reintent), no la repetix.
function guarda_(cos) {
  var c = permesa_(cos.carpeta), nom = net_(cos.nom, 180), nova = net_(cos.nova, 80), f = null;
  if (!c || !nom) return { ok: false, error: 'carpeta' };
  var b = blob_(cos, nom);
  if (nova) { var fs = c.getFoldersByName(nova); c = fs.hasNext() ? fs.next() : c.createFolder(nova); }
  var iguals = c.getFilesByName(nom), mida = b.getBytes().length;
  while (!f && iguals.hasNext()) { var x = iguals.next(); if (x.getSize() === mida) f = x; }
  if (!f) f = c.createFile(b);
  var desc = String(cos.desc || '').replace(/\s+/g, ' ').trim().slice(0, 200);
  if (desc) f.setDescription(desc);
  return { ok: true, fitxer: fitxer_(f, {}) };
}

// ---------- Despeses personals ----------
// Viuen en un full de càlcul al Drive de qui té este script, que es crea la primera vegada que
// s'usa. No passen mai pel full compartit. També es poden escriure o corregir en el mateix full.
var DESPESES_FULL = 'Despeses';

function despesesFull_() {
  var props = PropertiesService.getScriptProperties(), on = 'DESPESES' + (CONVIDAT ? '_' + CONVIDAT : ''), id = props.getProperty(on);
  if (id) {
    var vell = SpreadsheetApp.openById(id).getSheetByName(DESPESES_FULL);
    if (!vell) throw new Error('Al full de despeses falta la pestanya «' + DESPESES_FULL + '».');
    return vell;
  }
  var llibre = SpreadsheetApp.create('Despeses personals' + (CONVIDAT ? ' de ' + CONVIDATS[CONVIDAT].nom : '') + ' (DomesTIC)'), sh = llibre.getSheets()[0];
  llibre.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  sh.setName(DESPESES_FULL);
  sh.getRange(1, 1, 1, 5).setValues([['Data', 'Import', 'Concepte', 'Categoria', 'id']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  sh.getRange('B2:B').setNumberFormat('#,##0.00');
  props.setProperty(on, llibre.getId());
  return sh;
}

// canvis: [{ id, data 'AAAA-MM-DD', import en euros, text, cat }] o [{ id, esborrat: 1 }]. Torna-les totes.
// Repetir un canvi no el duplica: es reconeix per l'id.
function despeses_(canvis) {
  var pany = LockService.getUserLock();
  pany.waitLock(20000);
  try {
    var sh = despesesFull_(), zona = sh.getParent().getSpreadsheetTimeZone();
    var llig = function () { var n = sh.getLastRow() - 1; return n > 0 ? sh.getRange(2, 1, n, 5).getValues() : []; };
    (canvis || []).slice(0, 50).forEach(function (x) {
      if (!x || !/^[a-z0-9]{6,40}$/.test(x.id || '')) throw new Error('despesa sense id');
      var i = llig().map(function (r) { return String(r[4]); }).indexOf(x.id);
      if (x.esborrat) {
        if (i >= 0) sh.deleteRow(i + 2);
        var rs = sh.getParent().getSheetByName('Renda'), k = rs ? rendaFiles_(rs).map(function (r) { return String(r[5]); }).indexOf(x.id) : -1;
        if (k >= 0) rs.deleteRow(k + 2); // el tiquet es queda al Drive
        return;
      }
      if (!(x.import > 0) || !isFinite(x.import) || !/^\d{4}-\d\d-\d\d$/.test(x.data || '')) throw new Error('despesa incompleta');
      // L'apòstrof fa que el full ho guarde com a text, i no com a fórmula o data.
      var fila = [Utilities.parseDate(x.data, zona, 'yyyy-MM-dd'), Math.round(x.import * 100) / 100, "'" + String(x.text || '').replace(/\s+/g, ' ').trim().slice(0, 200), "'" + String(x.cat || '').trim().slice(0, 60), "'" + x.id];
      sh.getRange(i >= 0 ? i + 2 : sh.getLastRow() + 1, 1, 1, 5).setValues([fila]);
    });
    SpreadsheetApp.flush();
    var mal = 0, files = [];
    llig().forEach(function (r, i) {
      if (r[0] === '' && r[1] === '' && r[2] === '') return;
      if (!(r[0] instanceof Date) || typeof r[1] !== 'number' || !(r[1] > 0)) { mal++; return; }
      if (!r[4]) { r[4] = Utilities.getUuid().replace(/-/g, ''); sh.getRange(i + 2, 5).setValue("'" + r[4]); } // escrita a mà en el full
      files.push({ id: String(r[4]), data: Utilities.formatDate(r[0], zona, 'yyyy-MM-dd'), import: r[1], text: String(r[2]), cat: String(r[3]) });
    });
    return { ok: true, despeses: files, mal: mal, url: sh.getParent().getUrl() };
  } finally { pany.releaseLock(); }
}

// ---------- Declaració de la renda ----------
// Despeses marcades per a la renda, personals o compartides. La llista va a la pestanya «Renda» del full
// privat de despeses. Els tiquets, a la subcarpeta «Factures AAAA» de la carpeta RENDA (es crea si no hi és).
// Mai esborra ni canvia cap document d'eixa carpeta.
function rendaCarpeta_(any) {
  var arrel = DriveApp.getFolderById(id_(RENDA)), nom = 'Factures ' + any, fs = arrel.getFoldersByName(nom);
  while (fs.hasNext()) { var c = fs.next(); if (!c.isTrashed()) return c; }
  return arrel.createFolder(nom);
}

function rendaFull_() {
  var llibre = despesesFull_().getParent(), sh = llibre.getSheetByName('Renda');
  if (sh) return sh;
  sh = llibre.insertSheet('Renda', llibre.getSheets().length);
  sh.getRange(1, 1, 1, 6).setValues([['Any', 'Data', 'Import', 'Concepte', 'Tiquets', 'id']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('C2:C').setNumberFormat('#,##0.00');
  return sh;
}

function rendaFiles_(sh) { var n = sh.getLastRow() - 1; return n > 0 ? sh.getRange(2, 1, n, 6).getValues() : []; }
function rendaEnllacos_(v) { return String(v || '').split(/\s+/).filter(String); }

// Guarda el tiquet original. Si és un reintent (mateixa mida que un que ja té la despesa), no el repetix.
function rendaTiquet_(m, foto, urls) {
  var b = blob_(foto, 'tiquet'), mida = b.getBytes().length;
  for (var i = 0; i < urls.length; i++) {
    try { if (DriveApp.getFileById(id_(urls[i])).getSize() === mida) return urls; } catch (e) {}
  }
  var euros = m.import % 1 ? m.import.toFixed(2).replace('.', ',') : String(m.import);
  var ext = foto.tipus === 'application/pdf' ? 'pdf' : foto.tipus === 'image/jpeg' ? 'jpg' : foto.tipus.split('/')[1].replace(/\W.*/, '');
  b.setName(m.data + ' ' + (CONVIDAT ? CONVIDATS[CONVIDAT].nom + ' - ' : '') + net_(m.text, 100) + ' ' + euros + '€' + (urls.length ? ' (' + (urls.length + 1) + ')' : '') + '.' + ext);
  return urls.concat(rendaCarpeta_(m.data.slice(0, 4)).createFile(b).getUrl());
}

function rendaLlista_(sh) {
  var zona = sh.getParent().getSpreadsheetTimeZone();
  return rendaFiles_(sh).filter(function (r) { return r[5] && r[1] instanceof Date; }).map(function (r) {
    return { id: String(r[5]), any: Number(r[0]), data: Utilities.formatDate(r[1], zona, 'yyyy-MM-dd'), import: Number(r[2]) || 0, text: String(r[3]), tiquets: rendaEnllacos_(r[4]) };
  });
}

// El que han marcat els convidats, només per a l'amo, que és qui porta els papers.
function rendaConvidats_() {
  return Object.keys(CONVIDATS).filter(function (q) { return CONVIDATS[q].renda; }).map(function (q) {
    var g = { nom: CONVIDATS[q].nom, renda: [] }, id = PropertiesService.getScriptProperties().getProperty('DESPESES_' + q);
    try { var sh = id && SpreadsheetApp.openById(id).getSheetByName('Renda'); if (sh) g.renda = rendaLlista_(sh); } catch (e) { g.error = true; }
    return g;
  });
}

// marca: { id, data, import, text }, amb foto (opcional): { tipus, dades }. lleva: id. Sense res, només torna la llista.
function renda_(cos) {
  if (!RENDA) return { ok: true, renda: false };
  var pany = LockService.getUserLock();
  pany.waitLock(20000);
  try {
    var sh = rendaFull_(), zona = sh.getParent().getSpreadsheetTimeZone(), m = cos.marca;
    var on = function (id) { return rendaFiles_(sh).map(function (r) { return String(r[5]); }).indexOf(id); };
    if (cos.lleva) { var j = on(String(cos.lleva)); if (j >= 0) sh.deleteRow(j + 2); }
    if (m) {
      if (!/^[a-z0-9]{6,40}$/.test(m.id || '') || !(m.import > 0) || !isFinite(m.import) || !/^\d{4}-\d\d-\d\d$/.test(m.data || '')) throw new Error('despesa incompleta');
      var i = on(m.id), urls = i >= 0 ? rendaEnllacos_(rendaFiles_(sh)[i][4]) : [];
      if (cos.foto) urls = rendaTiquet_(m, cos.foto, urls);
      sh.getRange(i >= 0 ? i + 2 : sh.getLastRow() + 1, 1, 1, 6).setValues([[Number(m.data.slice(0, 4)), Utilities.parseDate(m.data, zona, 'yyyy-MM-dd'),
        Math.round(m.import * 100) / 100, "'" + String(m.text || '').replace(/\s+/g, ' ').trim().slice(0, 200), "'" + urls.join('\n'), "'" + m.id]]);
    }
    SpreadsheetApp.flush();
    return { ok: true, carpeta: DriveApp.getFolderById(id_(RENDA)).getUrl(), renda: rendaLlista_(sh), altres: CONVIDAT ? [] : rendaConvidats_() };
  } finally { pany.releaseLock(); }
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return resposta_({ ok: true }); }

function doPost(e) {
  var cos;
  try { cos = JSON.parse(e.postData.contents); } catch (err) { return resposta_({ ok: false, error: 'json' }); }
  var clau = PropertiesService.getScriptProperties().getProperty('CLAU');
  if (!clau || !cos || !cos.key) return resposta_({ ok: false, error: 'clau' });
  CONVIDAT = cos.key === clau ? '' : convidat_(cos.key);
  if (cos.key !== clau && !CONVIDAT) return resposta_({ ok: false, error: 'clau' });
  try {
    if (CONVIDAT) return resposta_(convidatFa_(cos));
    if (cos.accio === 'convida') return resposta_(CONVIDATS.hasOwnProperty(cos.qui) ? { ok: true, convidat: cos.qui, clau: clauDe_(cos.qui, true) } : { ok: false, error: 'convidat' });
    if (cos.accio === 'full') return resposta_(pestanya_(cos.clau));
    if (cos.accio === 'missatge' || cos.accio === 'cridat') return resposta_(moraFet_(cos));
    if (cos.accio === 'llig') return resposta_(llig_(cos));
    if (cos.accio === 'guarda') return resposta_(guarda_(cos));
    if (cos.accio === 'despeses') return resposta_(despeses_(cos.canvis));
    if (cos.accio === 'renda') return resposta_(renda_(cos));
  } catch (err) { return resposta_({ ok: false, error: String(err && err.message || err).slice(0, 200) }); }
  return resposta_({ ok: true, grups: llista_(), desa: true, lector: lector_(),
    fulls: FULLS.map(function (f) { return { clau: f.clau, nom: f.nom, ic: f.ic }; }) });
}
