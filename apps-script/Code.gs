/**
 * DomesTIC: pont entre l'app i el full de Google.
 * Instal·lació: Extensions > Apps Script dins del full, enganxa aquest codi,
 * executa una vegada "configurar" i publica com a aplicació web
 * (Executa com: Jo; Qui hi té accés: Qualsevol).
 */
var COLS = ['id', 'llista', 'text', 'seccio', 'notes', 'estat', 'pos', 'dades', 'actualitzat', 'esborrat', 'srv'];
var FULL = 'items';

/**
 * Persones amb clau pròpia: només reben el que diu ací. Qui té la clau general (CLAU) ho rep tot.
 * La clau de cada convidat es crea sola quan l'app la demana amb la clau general.
 *   llistes: les úniques que pot canviar. fulles: seccions de «_vista» que pot llegir.
 * De les Tasques i Converses dels altres només rep, i només per a llegir, les que li compartixen (dades.amb).
 */
var CONVIDATS = {
  virtudes: { llistes: ['fonteta', 'tendes', 'tasques-virtudes', 'converses-virtudes'], fulles: ['cases', 'vehicles'] }
};
var COMPARTIBLES = /^(tasques|converses)(-|$)/;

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

function dades_(r) { try { return JSON.parse(r[7] || '{}') || {}; } catch (err) { return {}; } }

// r = fila del full.
function potCanviar_(qui, r) { return CONVIDATS[qui].llistes.indexOf(String(r[1])) >= 0; }
function potVeure_(qui, r) {
  var llista = String(r[1]), d;
  if (potCanviar_(qui, r)) return true;
  if (llista === '_vista') return CONVIDATS[qui].fulles.indexOf(dades_(r).sec) >= 0;
  if (!COMPARTIBLES.test(llista)) return false;
  d = dades_(r);
  return Array.isArray(d.amb) && d.amb.indexOf(qui) >= 0;
}

// Un text que comença per = o + el full el prendria per una fórmula; l'apòstrof ho evita i no es llig.
function segur_(r) { return r.map(function (v) { return typeof v === 'string' && /^[=+]/.test(v) ? "'" + v : v; }); }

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
  if (!clau || !cos || !cos.key) return resposta_({ ok: false, error: 'clau' });
  var qui = cos.key === clau ? '' : convidat_(cos.key);
  if (cos.key !== clau && !qui) return resposta_({ ok: false, error: 'clau' });
  if (cos.accio === 'convida') {
    if (qui || !CONVIDATS.hasOwnProperty(cos.qui)) return resposta_({ ok: false, error: 'convidat' });
    return resposta_({ ok: true, convidat: cos.qui, clau: clauDe_(cos.qui, true) });
  }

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
      if (qui && !(potCanviar_(qui, r) && (idx === undefined || potCanviar_(qui, dades[idx])))) return;
      if (idx === undefined) {
        noves.push(r);
        fila[r[0]] = dades.length;
        dades.push(r);
      } else if (Number(dades[idx][8]) <= r[8]) {
        dades[idx] = r;
        sh.getRange(idx + 2, 1, 1, COLS.length).setValues([segur_(r)]);
      }
    });
    if (noves.length) sh.getRange(sh.getLastRow() + 1, 1, noves.length, COLS.length).setValues(noves.map(segur_));

    var des = Number(cos.since) || 0;
    var eixida = [];
    dades.forEach(function (r) {
      if (Number(r[10]) > des) {
        if (qui && !potVeure_(qui, r)) {
          // Potser abans sí que ho veia (li ho han deixat de compartir): que ho esborre del seu mòbil.
          if (des && COMPARTIBLES.test(String(r[1]))) eixida.push({ id: String(r[0]), llista: '', text: '', seccio: '', notes: '', estat: 0, pos: 0, dades: {}, actualitzat: Number(r[8]) || 0, esborrat: 1 });
          return;
        }
        var d = dades_(r);
        if (qui && d.url && r[1] === '_vista') delete d.url; // l'enllaç al llibre sencer
        eixida.push({
          id: String(r[0]), llista: String(r[1]), text: String(r[2]), seccio: String(r[3]), notes: String(r[4]),
          estat: Number(r[5]) || 0, pos: Number(r[6]) || 0, dades: d,
          actualitzat: Number(r[8]) || 0, esborrat: Number(r[9]) ? 1 : 0
        });
      }
    });
    return resposta_({ ok: true, now: ara, qui: qui, items: eixida });
  } finally {
    lock.releaseLock();
  }
}
