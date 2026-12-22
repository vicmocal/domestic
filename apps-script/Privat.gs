/**
 * DomesTIC, secció «Metges i escola»: llegeix carpetes del Drive de qui l'instal·la.
 * Cada persona en té un de propi, al seu compte de Google i amb la seua clau. Torna noms i
 * enllaços de documents, i guarda les fotos noves que s'hi envien des de l'app, només dins de
 * les carpetes de GRUPS. No canvia ni esborra cap document, i no toca el full compartit.
 *
 * Instal·lació (cada persona, al seu compte): script.google.com > Projecte nou, enganxa
 * aquest codi, omple GRUPS, executa "configurar" i publica com a aplicació web
 * (Executa com: Jo; Qui hi té accés: Qualsevol).
 *
 * Perquè l'app llija el text de les fotos: Serveis (+) > Drive API > Afig. Sense això també
 * guarda les fotos, però la fitxa s'ha d'omplir a mà.
 *
 * IMPORTANT: el repositori és públic. No hi puges mai GRUPS ni FULLS omplits.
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
 * FULLS (opcional) són pestanyes d'un full de càlcul teu que l'app mostra, només en els aparells
 * connectats a este script. Només es lligen: { clau: 'mora' o 'cb', nom, ic, llibre: 'enllaç', pestanya }
 */
var DESCRIPCIONS = '';
var GRUPS = [
  { nom: 'Metges', carpetes: [], fitxers: [] },
  { nom: 'Escola', carpetes: [], fitxers: [] }
];
var FULLS = [];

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

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return resposta_({ ok: true }); }

function doPost(e) {
  var cos;
  try { cos = JSON.parse(e.postData.contents); } catch (err) { return resposta_({ ok: false, error: 'json' }); }
  var clau = PropertiesService.getScriptProperties().getProperty('CLAU');
  if (!clau || !cos || cos.key !== clau) return resposta_({ ok: false, error: 'clau' });
  try {
    if (cos.accio === 'full') return resposta_(pestanya_(cos.clau));
    if (cos.accio === 'llig') return resposta_(llig_(cos));
    if (cos.accio === 'guarda') return resposta_(guarda_(cos));
  } catch (err) { return resposta_({ ok: false, error: String(err && err.message || err).slice(0, 200) }); }
  return resposta_({ ok: true, grups: llista_(), desa: true, lector: lector_(),
    fulls: FULLS.map(function (f) { return { clau: f.clau, nom: f.nom, ic: f.ic }; }) });
}
