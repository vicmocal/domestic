/**
 * DomesTIC: pont entre l'app i el full de Google.
 * Instal·lació: Extensions > Apps Script dins del full, enganxa aquest codi,
 * executa una vegada "configurar" i publica com a aplicació web
 * (Executa com: Jo; Qui hi té accés: Qualsevol).
 */
var COLS = ['id', 'llista', 'text', 'seccio', 'notes', 'estat', 'pos', 'dades', 'actualitzat', 'esborrat', 'srv'];
var FULL = 'items';

function configurar() {
  var props = PropertiesService.getScriptProperties();
  var clau = props.getProperty('CLAU');
  if (!clau) {
    clau = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    props.setProperty('CLAU', clau);
  }
  full_();
  Logger.log('Clau per a l\'app: ' + clau);
  return clau;
}

function full_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(FULL);
  if (!sh) {
    sh = ss.insertSheet(FULL);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return resposta_({ ok: true, app: 'DomesTIC' });
}

function doPost(e) {
  var cos;
  try { cos = JSON.parse(e.postData.contents); } catch (err) { return resposta_({ ok: false, error: 'json' }); }
  var clau = PropertiesService.getScriptProperties().getProperty('CLAU');
  if (!clau || cos.key !== clau) return resposta_({ ok: false, error: 'clau' });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = full_();
    var n = sh.getLastRow() - 1;
    var dades = n > 0 ? sh.getRange(2, 1, n, COLS.length).getValues() : [];
    var fila = {};
    for (var i = 0; i < dades.length; i++) fila[String(dades[i][0])] = i;

    var ara = Date.now();
    var noves = [];
    (cos.changes || []).forEach(function (it) {
      if (!it || !it.id) return;
      var r = [
        String(it.id), it.llista || '', it.text || '', it.seccio || '', it.notes || '',
        Number(it.estat) || 0, Number(it.pos) || 0, JSON.stringify(it.dades || {}),
        Number(it.actualitzat) || ara, it.esborrat ? 1 : 0, ara
      ];
      var idx = fila[r[0]];
      if (idx === undefined) {
        noves.push(r);
        fila[r[0]] = dades.length;
        dades.push(r);
      } else if (Number(dades[idx][8]) <= r[8]) {
        dades[idx] = r;
        sh.getRange(idx + 2, 1, 1, COLS.length).setValues([r]);
      }
    });
    if (noves.length) sh.getRange(sh.getLastRow() + 1, 1, noves.length, COLS.length).setValues(noves);

    var des = Number(cos.since) || 0;
    var eixida = [];
    dades.forEach(function (r) {
      if (Number(r[10]) > des) {
        var d = {};
        try { d = JSON.parse(r[7] || '{}'); } catch (err) {}
        eixida.push({
          id: String(r[0]), llista: String(r[1]), text: String(r[2]), seccio: String(r[3]), notes: String(r[4]),
          estat: Number(r[5]) || 0, pos: Number(r[6]) || 0, dades: d,
          actualitzat: Number(r[8]) || 0, esborrat: Number(r[9]) ? 1 : 0
        });
      }
    });
    return resposta_({ ok: true, now: ara, items: eixida });
  } finally {
    lock.releaseLock();
  }
}
