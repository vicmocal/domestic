/**
 * DomesTIC, secció «Metges i escola»: llegeix carpetes del Drive de qui l'instal·la.
 * Cada persona en té un de propi, al seu compte de Google i amb la seua clau. No escriu
 * mai res al Drive ni al full compartit de l'app: només torna noms i enllaços de documents.
 *
 * Instal·lació (cada persona, al seu compte): script.google.com > Projecte nou, enganxa
 * aquest codi, omple GRUPS, executa "configurar" i publica com a aplicació web
 * (Executa com: Jo; Qui hi té accés: Qualsevol).
 *
 * IMPORTANT: el repositori és públic. No hi puges mai GRUPS omplit.
 *
 * Cada carpeta és l'enllaç de Drive entre cometes, o bé:
 *   { c: 'enllaç', solta: true }   només els documents solts, sense subcarpetes
 *   { c: 'enllaç', enllac: true }  només l'enllaç a la carpeta (per a carpetes de fotos)
 * "fitxers" (opcional) són enllaços a documents concrets.
 */
var GRUPS = [
  { nom: 'Metges', carpetes: [], fitxers: [] },
  { nom: 'Escola', carpetes: [], fitxers: [] }
];

function configurar() {
  var props = PropertiesService.getScriptProperties();
  var clau = props.getProperty('CLAU');
  if (!clau) {
    clau = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
    props.setProperty('CLAU', clau);
  }
  llista_().forEach(function (g) {
    var n = g.carpetes.reduce(function (s, c) { return s + c.fitxers.length; }, 0);
    Logger.log(g.nom + ': ' + n + ' documents' + (g.errors ? ', ' + g.errors + ' carpetes o documents que no s\'han pogut obrir' : ''));
  });
  Logger.log('Clau privada: ' + clau);
}

function id_(enllac) {
  var m = String(enllac).match(/[-\w]{25,}/);
  return m ? m[0] : String(enllac);
}

function fitxer_(f) {
  return { nom: f.getName(), url: f.getUrl(), tipus: f.getMimeType(), data: f.getLastUpdated().getTime() };
}

function carpeta_(c, cami, opcions, eixida) {
  var d = { nom: cami, url: c.getUrl(), fitxers: [] };
  eixida.push(d);
  if (opcions.enllac) return;
  var fs = c.getFiles();
  while (fs.hasNext()) d.fitxers.push(fitxer_(fs.next()));
  d.fitxers.sort(function (a, b) { return b.data - a.data; });
  if (opcions.solta) return;
  var subs = c.getFolders(), ll = [];
  while (subs.hasNext()) ll.push(subs.next());
  ll.sort(function (a, b) { return a.getName().localeCompare(b.getName()); });
  ll.forEach(function (s) { carpeta_(s, cami + ' › ' + s.getName(), {}, eixida); });
}

function llista_() {
  return GRUPS.map(function (g) {
    var eixida = [], solts = [], errors = 0;
    (g.carpetes || []).forEach(function (x) {
      var o = typeof x === 'string' ? { c: x } : x;
      try { var c = DriveApp.getFolderById(id_(o.c)); carpeta_(c, c.getName(), o, eixida); } catch (e) { errors++; }
    });
    (g.fitxers || []).forEach(function (x) {
      try { solts.push(fitxer_(DriveApp.getFileById(id_(x)))); } catch (e) { errors++; }
    });
    if (solts.length) eixida.push({ nom: 'Documents solts', url: '', fitxers: solts });
    return { nom: g.nom, errors: errors, carpetes: eixida.filter(function (d) { return d.fitxers.length || d.nom.indexOf(' › ') < 0; }) };
  });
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
  return resposta_({ ok: true, grups: llista_() });
}
