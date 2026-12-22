/**
 * DomesTIC: ensenya a l'app les fulles Vehicles i Cases (Cases26, Cases27…) del llibre de comptabilitat,
 * i escriu al llibre els canvis que es fan des de l'app. El llibre és l'única font.
 * Parla amb el full de dades de l'app com ho faria un mòbil: amb l'adreça i la clau de l'app.
 * Del llibre només toca les pestanyes de VISTA_FULLES; de les altres no en trau res.
 * Instal·lació: omplir les tres constants i executar una vegada «activarVista» (o «configurar», si va dins de Privat.gs).
 */
var VISTA_LLIBRE = '';
var VISTA_APP = '';
var VISTA_CLAU = '';
var VISTA_FULLES = [
  { nom: /^Vehicles$/, sec: 'vehicles' },
  { nom: /^Cases\d\d$/, sec: 'cases', acumulat: 2 } // columna de la fila «Acumulat»
];
var VISTA_MAX = 45000; // una cel·la del full de dades no admet més de 50.000 caràcters

// ---------- Activadors ----------
/** Es pot repetir: torna a posar els activadors sense duplicar-los i fa una còpia nova. Un error seu no para qui la crida. */
function activarVista() {
  // Si en acceptar els permisos no es van marcar totes les caselles, para ací i torna a obrir la finestra de Google.
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  try {
    if (!VISTA_LLIBRE || !VISTA_APP || !VISTA_CLAU) throw new Error('falten dades al principi de la part «Vista»');
    var llibre = SpreadsheetApp.openById(VISTA_LLIBRE);
    ScriptApp.getProjectTriggers().forEach(function (t) { if (/^vista/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
    var P = PropertiesService.getScriptProperties();
    Object.keys(P.getProperties()).forEach(function (k) { if (/^VISTA_M_/.test(k)) P.setProperty(k, ''); });
    ScriptApp.newTrigger('vistaEnCanviar').forSpreadsheet(llibre).onChange().create();
    ScriptApp.newTrigger('vistaCada').timeBased().everyMinutes(5).create();
    if (!vistaAmbPany_(true, 25000)) throw new Error('hi havia una altra còpia en marxa; torna-ho a executar');
    Logger.log('Vehicles i Cases: activat. L\'app ja ensenya les fulles del llibre.');
  } catch (e) {
    Logger.log('Vehicles i Cases: NO activat (' + (e && e.message || e) + ')');
  }
}
function vistaEnCanviar() { vistaAmbPany_(true, 500); }
// Cada cinc minuts mira si hi ha canvis fets a l'app. La còpia sencera, una vegada cada hora: els canvis
// del llibre ja els porta vistaEnCanviar, i Google limita els minuts al dia que poden treballar els activadors.
function vistaCada() { vistaAmbPany_(new Date().getMinutes() < 5, 500); }
/** Una sola còpia alhora. Qui troba el pany agafat no fa cua: deixa apuntat que falta copiar i ho fa qui el té, o vistaCada. */
function vistaAmbPany_(copia, espera) {
  var P = PropertiesService.getScriptProperties(), lock = LockService.getScriptLock(), falta = 'VISTA_FALTA';
  if (!lock.tryLock(espera)) { if (copia) P.setProperty(falta, '1'); return false; }
  try {
    for (var volta = 0; volta < 2; volta++) {
      copia = !!P.getProperty(falta) || (copia && !volta);
      if (volta && !copia) break;
      P.deleteProperty(falta);
      try { vistaFes_(null, copia); } catch (e) { if (copia) P.setProperty(falta, '1'); throw e; }
    }
    return true;
  } finally { lock.releaseLock(); }
}

function vistaFes_(llibre, copia) {
  var P = PropertiesService.getScriptProperties(), since = Number(P.getProperty('VISTA_SINCE')) || 0;
  var r = vistaApp_([], since), fets = [];
  var ordres = r.items.filter(function (i) { return i.llista === '_ordres' && !i.esborrat && !i.dades.error; })
    .sort(function (a, b) { // les files noves, al final i de baix cap amunt, perquè no moguen les altres
      var fa = a.dades.tipus === 'fila', fb = b.dades.tipus === 'fila';
      return fa !== fb ? (fa ? 1 : -1) : fa ? b.dades.f - a.dades.f : a.actualitzat - b.actualitzat;
    });
  if (!copia && !ordres.length) { P.setProperty('VISTA_SINCE', String(r.now)); return; }
  llibre = llibre || SpreadsheetApp.openById(VISTA_LLIBRE);
  var tocades = {}, fetes = JSON.parse(P.getProperty('VISTA_FETES') || '[]');
  ordres.forEach(function (o) {
    // Ja feta, però l'avís no va arribar a l'app: només cal tornar a avisar.
    var abans = fetes.filter(function (x) { return x[0] === o.id; }).pop(), quan = o.actualitzat, e;
    if (abans && (abans[1] === quan || o.dades.tipus === 'fila')) { o.esborrat = 1; fets.push(o); return; }
    try { e = vistaAplica_(llibre, o.dades, tocades, !!abans); } catch (x) { e = 'No s\'ha pogut escriure: ' + (x && x.message || x); }
    if (e) o.dades.error = e; else { o.esborrat = 1; fetes.push([o.id, quan]); }
    fets.push(o);
  });
  if (ordres.length) { SpreadsheetApp.flush(); P.setProperty('VISTA_FETES', JSON.stringify(fetes.slice(-60))); }
  var marques = {};
  vistaItems_(llibre).forEach(function (it) {
    var marca = vistaMarca_(it);
    if (P.getProperty('VISTA_M_' + it.id) === marca) return;
    marques['VISTA_M_' + it.id] = marca;
    it.dades.quan = new Date().toISOString();
    fets.push(it);
  });
  // Trossos que ja no calen perquè la fulla s'ha fet menuda, i pestanyes que ja no estan.
  var sobren = [];
  var vius = {}; vistaItems_.ids.forEach(function (id) { vius[id] = true; });
  Object.keys(P.getProperties()).forEach(function (k) {
    var id = k.slice(8);
    if (/^VISTA_M_/.test(k) && !vius[id]) { fets.push(vistaItem_(id, '', {}, 1)); sobren.push(k); }
  });
  if (fets.length) vistaApp_(fets, r.now);
  // Es guarda al final: si alguna cosa falla abans, la pròxima vegada es torna a mirar tot.
  sobren.forEach(function (k) { P.deleteProperty(k); });
  Object.keys(marques).forEach(function (k) { P.setProperty(k, marques[k]); });
  P.setProperty('VISTA_SINCE', String(r.now));
}
function vistaApp_(canvis, since) {
  // Una ordre retocada al mòbil mentre s'aplicava ha de guanyar: per això només se li suma 1.
  var ara = Date.now();
  canvis.forEach(function (i) { i.actualitzat = i.llista === '_ordres' ? i.actualitzat + 1 : ara; });
  var r = JSON.parse(UrlFetchApp.fetch(VISTA_APP, { method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify({ key: VISTA_CLAU, since: since, changes: canvis }) }).getContentText());
  if (!r.ok) throw new Error('L\'app no ha acceptat la petició: ' + r.error);
  return r;
}
function vistaMarca_(it) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([it.text, it.dades]), Utilities.Charset.UTF_8));
}
function vistaItem_(id, text, dades, esborrat) {
  return { id: id, llista: '_vista', text: text, seccio: '', notes: '', estat: 0, pos: 0, dades: dades, esborrat: esborrat || 0 };
}
function vistaFulla_(nom) { return VISTA_FULLES.filter(function (f) { return f.nom.test(nom); })[0]; }

// ---------- Del llibre a l'app ----------
function vistaItems_(llibre) {
  var res = [];
  llibre.getSheets().forEach(function (sh) {
    var cfg = vistaFulla_(sh.getName()); if (!cfg) return;
    var d = vistaLlig_(llibre, sh, cfg), id = 'vista-' + sh.getName(), files = d.files, n = 1, tros = [], mida = 0;
    var tanca = function () {
      if (n === 1) { d.files = tros; res.push(vistaItem_(id, sh.getName(), d)); }
      else res.push(vistaItem_(id + '~' + n, sh.getName(), { sec: cfg.sec, part: n, files: tros }));
      n++; tros = []; mida = 0;
    };
    d.files = []; var cap = JSON.stringify(d).length;
    files.forEach(function (f) {
      var m = JSON.stringify(f).length + 1;
      if (tros.length && mida + m + (n === 1 ? cap : 100) > VISTA_MAX) tanca();
      tros.push(f); mida += m;
    });
    tanca();
    res[res.length - n + 1].dades.parts = n - 1;
  });
  vistaItems_.ids = res.map(function (i) { return i.id; });
  return res;
}
/** L'última fila: també compta la fila buida del final d'un bloc, que és on s'escriurà el pròxim apunt. */
function vistaFiles_(sh) {
  return sh.getRange(1, 1, sh.getMaxRows(), 1).getMergedRanges().reduce(function (n, m) { return Math.max(n, m.getRow() + m.getNumRows() - 1); }, Math.max(sh.getLastRow(), 1));
}
/** Una fulla com la veu qui obri el llibre: textos, colors, cel·les combinades i notes. */
function vistaLlig_(llibre, sh, cfg) {
  var nf = vistaFiles_(sh), nc = Math.max(sh.getLastColumn(), 1), r = sh.getRange(1, 1, nf, nc), tz = llibre.getSpreadsheetTimeZone();
  var T = r.getDisplayValues(), V = r.getValues(), F = r.getFormulas(), N = r.getNotes(), B = r.getBackgrounds(), C = r.getFontColors();
  var W = r.getFontWeights(), I = r.getFontStyles(), A = r.getHorizontalAlignments(), Z = r.getFontSizes();
  var span = {}, tapada = {}, estils = [], ix = {}, files = [], cols = [], f, c;
  r.getMergedRanges().forEach(function (m) {
    var a = m.getRow() - 1, b = m.getColumn() - 1, h = m.getNumRows(), w = m.getNumColumns();
    span[a + ',' + b] = [h, w];
    for (var i = 0; i < h; i++) for (var j = 0; j < w; j++) if (i || j) tapada[(a + i) + ',' + (b + j)] = true;
  });
  for (f = 0; f < nf; f++) {
    var fila = [];
    for (c = 0; c < nc; c++) {
      var k = f + ',' + c;
      if (tapada[k]) { fila.push(null); continue; }
      var s = {}, v = V[f][c], al = String(A[f][c]);
      if (B[f][c] && B[f][c] !== '#ffffff') s.b = B[f][c];
      if (C[f][c] && C[f][c] !== '#000000') s.c = C[f][c];
      if (W[f][c] === 'bold') s.n = 1;
      if (I[f][c] === 'italic') s.i = 1;
      if (/center/.test(al)) s.a = 'c'; else if (/right/.test(al) || (/general/.test(al) && (typeof v === 'number' || v instanceof Date))) s.a = 'r';
      if (Z[f][c] !== 10) s.m = Z[f][c];
      if (F[f][c]) s.x = 1;
      if (T[f][c] === '' && !Object.keys(s).length && !span[k] && !N[f][c]) { fila.push(null); continue; }
      var js = JSON.stringify(s); if (!(js in ix)) { ix[js] = estils.length; estils.push(s); }
      var cel = [T[f][c], ix[js], span[k] ? span[k][0] : 1, span[k] ? span[k][1] : 1, N[f][c]];
      if (!cel[4]) { cel.pop(); if (cel[3] === 1) { cel.pop(); if (cel[2] === 1) cel.pop(); } }
      fila.push(cel);
    }
    files.push(fila);
  }
  for (c = 1; c <= nc; c++) cols.push(sh.getColumnWidth(c));
  return {
    sec: cfg.sec, url: llibre.getUrl() + '#gid=' + sh.getSheetId(), congelades: [sh.getFrozenRows(), sh.getFrozenColumns()],
    cols: cols, estils: estils, files: files, venc: vistaVenc_(T, V, tz)
  };
}
// Venciments: les dates de les columnes «Venc.» i «Pròx.», amb el nom del bloc i el títol de damunt.
function vistaVenc_(T, V, tz) {
  var res = [], titol = '', nom = '', cols = [];
  (T[1] || []).forEach(function (t, c) { if (T[0][c]) titol = T[0][c]; if (/^(venc|pr[oò]x)/i.test(t)) cols.push([c, titol]); });
  for (var f = 2; f < T.length; f++) {
    if (T[f][0]) nom = T[f][0];
    cols.forEach(function (x) { if (V[f][x[0]] instanceof Date) res.push({ nom: nom, que: x[1], data: Utilities.formatDate(V[f][x[0]], tz, 'yyyy-MM-dd'), f: f, c: x[0] }); });
  }
  return res;
}

// ---------- De l'app al llibre ----------
/** Fa un canvi demanat des de l'app. Torna '' si ha anat bé o el motiu si no s'ha fet.
 *  «repetida»: la mateixa ordre ja s'havia aplicat i s'ha retocat; la seua cel·la ja no és com l'esperava. */
function vistaAplica_(llibre, o, tocades, repetida) {
  var cfg = vistaFulla_(String(o.tab || '')), sh = cfg && llibre.getSheetByName(o.tab), f = Number(o.f), c = Number(o.c);
  if (!sh) return 'Aquesta fulla ja no està al llibre.';
  if (!(f >= 2 && f < vistaFiles_(sh)) || f % 1) return 'Aquesta fila no es pot canviar.';
  if (o.tipus !== 'fila' && (!(c >= 0 && c < sh.getLastColumn()) || c % 1)) return 'Aquesta columna no es pot canviar.';
  var ara = sh.getRange(f + 1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], salta = o.salta || [];
  var igual = Array.isArray(o.fila) && ara.every(function (t, i) { return salta.indexOf(i) >= 0 || tocades[[o.tab, f, i]] || (repetida && i === c) || t === String(o.fila[i] === null || o.fila[i] === undefined ? '' : o.fila[i]); });
  if (!igual) return 'Aquesta fila ha canviat al llibre mentrestant. Mira com està ara i torna-ho a escriure.';
  var bloc = vistaBloc_(sh, cfg, f);
  if (!bloc) return 'Aquesta fila no és de cap bloc: canvia-la al llibre.';
  if (o.tipus === 'fila') return vistaFilaNova_(sh, bloc);
  var cel = sh.getRange(f + 1, c + 1);
  if (cel.isPartOfMerge()) { var m = cel.getMergedRanges()[0]; if (m.getRow() !== f + 1 || m.getColumn() !== c + 1) return 'Aquesta cel·la forma part d\'una altra.'; }
  if (c === 0 && !String(o.nou || '').trim()) return 'El nom no es pot deixar buit.';
  if (cel.getFormula()) return 'Aquesta cel·la es calcula sola.';
  var x = vistaValor_(String(o.nou === undefined ? '' : o.nou).trim(), cel.getNumberFormat(), llibre.getSpreadsheetTimeZone());
  if (x.error) return x.error;
  cel.setValue(x.v);
  tocades[[o.tab, f, c]] = true;
  return '';
}
/** Entén el que s'ha escrit segons el format de la cel·la: data, número o text. */
function vistaValor_(t, format, tz) {
  if (t === '' || t === '-') return { v: t };
  var m, d;
  if (/y/i.test(format) || (format !== '@' && /^\d{1,2}\/\d{1,2}\/(\d{2}|\d{4})$/.test(t))) {
    if ((m = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2}|\d{4})$/))) d = [m[3], +m[2], +m[1]];
    else if ((m = t.match(/^(\d{1,2})[\/.-](\d{2}|\d{4})$/))) d = [m[2], +m[1], 0]; // només mes: l'últim dia, com al llibre
    if (d) {
      var any = d[0].length === 2 ? 2000 + Number(d[0]) : Number(d[0]), ultim = new Date(Date.UTC(any, d[1], 0)).getUTCDate(), dia = d[2] || ultim;
      if (d[1] >= 1 && d[1] <= 12 && dia >= 1 && dia <= ultim) return { v: Utilities.parseDate(any + '-' + ('0' + d[1]).slice(-2) + '-' + ('0' + dia).slice(-2), tz, 'yyyy-MM-dd') };
    }
    return { error: '«' + t + '» no és una data. Escriu-la com 05/01/26' + (/d/i.test(format) ? '' : ' o 02/27') + '.' };
  }
  var net = t.replace(/\s*(€|km)$/i, '').replace(/\s/g, '');
  if (/^-?(\d+|\d{1,3}(\.\d{3})+)(,\d+)?$/.test(net)) return { v: Number(net.replace(/\./g, '').replace(',', '.')) };
  if (/^-?\d+\.\d{1,2}$/.test(net)) return { v: Number(net) };
  if (/€/.test(format)) return { error: '«' + t + '» no és un import.' };
  return { v: /^[=+\-@']|^[\d\s.,:\/%]+$/.test(t) ? "'" + t : t }; // text tal com està, mai una fórmula
}
/** Primera i última fila (base 0) del bloc on està la fila f, sense comptar «Acumulat». Res si no és dins de cap bloc. */
function vistaBloc_(sh, cfg, f) {
  var n = vistaFiles_(sh), k = cfg.acumulat || 1, A = sh.getRange(1, 1, n, k).getDisplayValues(), ini = f, fi;
  var acumulat = function (i) { return !!cfg.acumulat && /^acumulat$/i.test(A[i][k - 1].trim()); };
  while (ini > 2 && !A[ini][0]) ini--;
  if (!A[ini][0] || /^total$/i.test(A[ini][0].trim())) return null;
  for (fi = ini; fi + 1 < n && !A[fi + 1][0] && !acumulat(fi + 1);) fi++;
  return f > fi ? null : { ini: ini, fi: fi };
}
/** Afig una fila buida al final del bloc, per dins, perquè cresquen les sumes i les cel·les combinades. */
function vistaFilaNova_(sh, bloc) {
  var nc = sh.getLastColumn(), ini = bloc.ini, fi = bloc.fi, x;
  if (fi === ini) return 'Aquest bloc només té una fila: afig-ne una al llibre.';
  sh.insertRowsBefore(fi + 1, 1); // la nova queda penúltima: s'hi puja l'última i la buida queda al final
  for (x = 1; x <= nc; x++) {
    var vella = sh.getRange(fi + 2, x), nova = sh.getRange(fi + 1, x);
    if (vella.isPartOfMerge() || nova.isPartOfMerge()) continue;
    vella.copyTo(nova); vella.clearContent(); vella.clearNote();
  }
  return '';
}
