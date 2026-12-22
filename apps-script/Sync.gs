/**
 * DomesTIC: manté iguals les fitxes de l'app (Vehicles i Cases) i el llibre de comptabilitat,
 * en els dos sentits. Va en el mateix projecte que Code.gs, en un fitxer a banda.
 * Instal·lació: posa l'identificador del llibre a SYNC_LLIBRE i executa una vegada «activarSync».
 *
 * Com decidix: de cada dada guarda l'últim valor que era igual als dos llocs (full «sync_base»).
 * Si només ha canviat en un lloc, passa a l'altre. Si ha canviat en els dos, mana el llibre.
 * Del llibre només llig i escriu les pestanyes de SYNC_CFG; de les altres no en trau res.
 * Tot el que canvia queda apuntat al full «sync_registre».
 */
var SYNC_LLIBRE = '';

// unics: cel·les úniques de cada bloc. llistes: columnes amb una línia per rebut o manteniment.
var SYNC_CFG = [
  {
    full: /^Vehicles$/, app: 'vehicles', afigBlocs: true,
    caps: { B: 'Pren.', C: 'Venc.', D: 'Prima', E: 'Pròx.', F: 'Venc.', G: 'Import', H: 'Km', I: 'Detall', J: 'Import' },
    unics: [
      { text: 'Assegurança', seccio: 'Venciments', cada: '12', camps: { pren: 'B', data: 'C', import: 'D' } },
      { text: 'ITV', seccio: 'Venciments', camps: { data: 'E' } },
      { text: 'Impost de circulació', seccio: 'Venciments', cada: '12', camps: { data: 'F', import: 'G' } }
    ],
    llistes: [{ grup: 'Manteniment', seccio: 'Historial', ordre: 'km', camps: { km: 'H', text: 'I', import: 'J' } }]
  },
  {
    full: /^Cases\d\d$/, app: 'cases', acumulat: 'B',
    caps: { B: 'Pren.', C: 'Venc.', D: 'Prima', E: 'Any', F: 'Import', G: 'Data', H: 'Import', I: 'Data', J: 'Import', K: 'Data', L: 'Import', M: 'Data', N: 'Detall', O: 'Import' },
    unics: [
      { text: 'Assegurança', seccio: 'Venciments', cada: '12', camps: { pren: 'B', data: 'C', import: 'D' } },
      { text: 'IBI', seccio: 'Rebuts', grup: 'IBI', camps: { any: 'E', import: 'F' } }
    ],
    llistes: [
      { grup: 'Comunitat', seccio: 'Rebuts', ordre: 'data', camps: { data: 'G', import: 'H' } },
      { grup: 'Llum', seccio: 'Rebuts', ordre: 'data', camps: { data: 'I', import: 'J' } },
      { grup: 'Aigua', seccio: 'Rebuts', ordre: 'data', camps: { data: 'K', import: 'L' } },
      { grup: 'Altres', seccio: 'Rebuts', ordre: 'data', camps: { data: 'M', text: 'N', import: 'O' } }
    ]
  }
];

// ---------- Instal·lació i activadors ----------
function activarSync() {
  if (!SYNC_LLIBRE) throw new Error('Falta l\'identificador del llibre a SYNC_LLIBRE.');
  var llibre = SpreadsheetApp.openById(SYNC_LLIBRE);
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SYNC_COPIA')) {
    var copia = llibre.copy(llibre.getName() + ' (còpia abans de sincronitzar)');
    props.setProperty('SYNC_COPIA', copia.getId());
  }
  desactivarSync();
  sincronitza();
  ScriptApp.newTrigger('syncEnCanviar').forSpreadsheet(llibre).onChange().create();
  ScriptApp.newTrigger('sincronitza').timeBased().everyMinutes(5).create();
  Logger.log('Fet: l\'app i «' + llibre.getName() + '» ja se sincronitzen.');
}
function desactivarSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['syncEnCanviar', 'sincronitza'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
}
function syncEnCanviar(e) { if (!e || e.changeType !== 'FORMAT') sincronitza(); }

function sincronitza() {
  var lock = LockService.getScriptLock(); // el mateix que fa servir doPost
  if (!lock.tryLock(20000)) return;
  try { sync_(SpreadsheetApp.getActive(), SpreadsheetApp.openById(SYNC_LLIBRE)); } finally { lock.releaseLock(); }
}

// ---------- Motor ----------
function sync_(dades, llibre) {
  var C = { tz: llibre.getSpreadsheetTimeZone(), avisos: [], log: [], canvis: 0, magatzem: syItems_(dades), base: syBase_(dades) };
  SYNC_CFG.forEach(function (cfg) {
    var sh = syPestanya_(llibre, cfg);
    if (!sh) { C.avisos.push('No trobe la pestanya de ' + cfg.app + ' a la comptabilitat.'); return; }
    if (!syCapsOk_(sh, cfg)) { C.avisos.push('Les columnes de «' + sh.getName() + '» han canviat: no la sincronitze.'); return; }
    syPestanyaSync_(C, sh, cfg);
  });
  SpreadsheetApp.flush();
  syEstat_(C);
  C.magatzem.guarda();
  C.base.guarda();
  syRegistre_(dades, C);
  return C;
}

// De Cases26, Cases27… agafa la més nova.
function syPestanya_(llibre, cfg) {
  return llibre.getSheets().filter(function (s) { return cfg.full.test(s.getName()); })
    .sort(function (a, b) { return a.getName() < b.getName() ? 1 : -1; })[0] || null;
}
function syCol_(l) { return l.charCodeAt(0) - 64; }
function syNorm_(t) { return String(t || '').toLowerCase().replace(/\(.*?\)/g, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim(); }
function syCapsOk_(sh, cfg) {
  var fila = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
  return Object.keys(cfg.caps).every(function (l) { return syNorm_(fila[syCol_(l) - 1]) === syNorm_(cfg.caps[l]); });
}

/** Llig els blocs d'una pestanya: { nom, ini, fi, vals, forms, notes } amb totes les files del bloc. */
function syBlocs_(sh, cfg) {
  var ultima = sh.getLastRow(), n = ultima - 2;
  if (n < 1) return [];
  var r = sh.getRange(3, 1, n, sh.getLastColumn()), V = r.getValues(), F = r.getFormulas(), N = r.getNotes();
  var blocs = [], act = null;
  for (var i = 0; i < n; i++) {
    var a = String(V[i][0]).trim();
    if (syNorm_(a) === 'total') { act = null; continue; }
    if (a) { act = { nom: a, ini: i + 3, fi: i + 3, tancat: !cfg.acumulat }; blocs.push(act); }
    if (!act) continue;
    if (cfg.acumulat && syNorm_(V[i][syCol_(cfg.acumulat) - 1]) === 'acumulat') { act.fi = i + 2; act.tancat = true; act = null; continue; }
    act.fi = i + 3;
  }
  blocs.forEach(function (b) {
    var d = b.ini - 3, h = b.fi - 2;
    b.vals = V.slice(d, h); b.forms = F.slice(d, h); b.notes = N.slice(d, h);
  });
  return blocs;
}

// Valor d'una cel·la en el format de l'app; els números, sense decimals (al llibre no es toquen). En les cel·les úniques, un text on toca data o número («-») és null.
function syLlig_(C, v, camp, unic) {
  if (v === '' || v === null || v === undefined) return '';
  if (camp === 'text' || camp === 'pren') return String(v).trim();
  if (camp === 'data') return v instanceof Date ? Utilities.formatDate(v, C.tz, 'yyyy-MM-dd') : unic ? null : String(v).trim();
  return typeof v === 'number' ? Math.round(v) : unic ? null : String(v).trim();
}
function syEscriu_(C, v, camp) {
  if (v === '' || v === null || v === undefined) return '';
  if (camp === 'data' && /^\d{4}-\d\d-\d\d$/.test(v)) return Utilities.parseDate(v, C.tz, 'yyyy-MM-dd');
  if (typeof v === 'number') return v;
  return /^[=+\-@]|^[\d\s.,:\/%€-]+$/.test(v) && v !== '-' ? "'" + v : v; // que el full no ho convertisca en fórmula, data o número
}
// Valors d'un item de l'app per als camps d'una regla.
function syDeItem_(it, camps) {
  var v = {};
  Object.keys(camps).forEach(function (k) {
    if (k === 'text') { v.text = String(it.text || '').trim(); return; }
    var x = it.dades[k];
    if (x === undefined || x === null || x === '') { v[k] = ''; return; }
    if (k !== 'data' && k !== 'pren' && typeof x !== 'number' && /^-?\d+([.,]\d+)?$/.test(String(x).trim())) x = Number(String(x).trim().replace(',', '.'));
    v[k] = typeof x === 'number' ? Math.round(x) : String(x).trim();
  });
  return v;
}
function syPosaItem_(it, v) {
  Object.keys(v).forEach(function (k) {
    if (v[k] === null) return;
    if (k === 'text') { if (v.text) it.text = v.text; } else if (k === 'nota') it.notes = v.nota;
    else if (v[k] === '') delete it.dades[k]; else it.dades[k] = v[k];
  });
}

/** Fusió de tres bandes d'un conjunt de camps. Torna { v: valors finals, full: camps a escriure al llibre, app: camps a canviar a l'app }. */
function syFusiona_(b, f, a) {
  var r = { v: {}, full: {}, app: {}, xoc: false };
  Object.keys(f).forEach(function (k) {
    var fv = f[k], av = a[k] === undefined ? '' : a[k], bv = b ? b[k] : undefined;
    if (fv === null) { // al llibre hi ha un «-»: només s'hi escriu si s'ha posat un valor nou a l'app
      if (b && av !== '' && av !== bv) { r.full[k] = av; r.v[k] = av; } else r.v[k] = b ? (bv === undefined ? null : bv) : (av === '' ? null : av);
      return;
    }
    if (fv === av) r.v[k] = fv;
    else if (bv === undefined || bv === null) { if (fv !== '') { r.app[k] = fv; r.v[k] = fv; } else { r.full[k] = av; r.v[k] = av; } }
    else if (av === bv) { r.app[k] = fv; r.v[k] = fv; }
    else if (fv === bv) { r.full[k] = av; r.v[k] = av; }
    else { r.app[k] = fv; r.v[k] = fv; r.xoc = true; }
  });
  return r;
}
function syTe_(o) { return Object.keys(o).length > 0; }
function syIgual_(a, b) { return Object.keys(a).every(function (k) { return a[k] === (b[k] === undefined ? '' : b[k]); }); }
function sySemblant_(a, b) { return Object.keys(a).filter(function (k) { return a[k] !== '' && a[k] === b[k]; }).length; }

/** Diu a quin element de B (base) correspon cada element de S (full): iguals en ordre, iguals moguts i, al final, semblants. */
function syAparella_(S, B) {
  var n = S.length, m = B.length, T = [], i, j, par = S.map(function () { return -1; }), usat = {};
  for (i = n; i >= 0; i--) { T[i] = []; for (j = m; j >= 0; j--) T[i][j] = i === n || j === m ? 0 : syIgual_(S[i], B[j]) ? T[i + 1][j + 1] + 1 : Math.max(T[i + 1][j], T[i][j + 1]); }
  for (i = 0, j = 0; i < n && j < m;) {
    if (syIgual_(S[i], B[j]) && T[i][j] === T[i + 1][j + 1] + 1) { par[i++] = j; usat[j++] = true; } else if (T[i + 1][j] >= T[i][j + 1]) i++; else j++;
  }
  S.forEach(function (s, x) { if (par[x] < 0) for (var y = 0; y < m; y++) if (!usat[y] && syIgual_(s, B[y])) { par[x] = y; usat[y] = true; break; } });
  var cand = [];
  S.forEach(function (s, x) { if (par[x] < 0) B.forEach(function (b, y) { var p = usat[y] ? 0 : sySemblant_(s, b); if (p) cand.push([p, Math.abs(x - y), x, y]); }); });
  cand.sort(function (p, q) { return q[0] - p[0] || p[1] - q[1]; }).forEach(function (c) { if (par[c[2]] < 0 && !usat[c[3]]) { par[c[2]] = c[3]; usat[c[3]] = true; } });
  return par;
}

function syPestanyaSync_(C, sh, cfg) {
  var M = C.magatzem, tab = sh.getName(), blocs = syBlocs_(sh, cfg), pre = tab + '|';
  var fitxes = M.tots(cfg.app), claus = C.base.claus(pre), lliures = claus.slice(), sense = [];
  // 1. Quin bloc és cada fitxa: pel nom de l'última vegada, pel nom de l'app o, si només en falta una, perquè li han canviat el nom.
  blocs.forEach(function (b) {
    claus.forEach(function (k) { if (!b.id && lliures.indexOf(k) >= 0 && C.base.llig(k).nom === b.nom) { b.id = k.slice(pre.length); lliures.splice(lliures.indexOf(k), 1); } });
  });
  blocs.forEach(function (b) {
    if (b.id) return;
    var f = fitxes.filter(function (x) { return syNorm_(x.text) === syNorm_(b.nom) && !blocs.some(function (y) { return y.id === x.id; }); })[0];
    if (f) { b.id = f.id; var k = lliures.indexOf(pre + f.id); if (k >= 0) lliures.splice(k, 1); } else sense.push(b);
  });
  if (sense.length === 1 && lliures.length === 1) { sense[0].id = lliures[0].slice(pre.length); lliures = []; sense = []; }
  sense.forEach(function (b, i) {
    var nom = b.nom.toLowerCase().replace(/(^|[\s(])(\S)/g, function (m, p, c) { return p + c.toUpperCase(); });
    var it = M.nou({ llista: cfg.app, text: nom, pos: (fitxes.length + i + 1) * 10 });
    b.id = it.id; C.log.push(['full → app', nom, 'fitxa nova', '', '']);
  });
  lliures.forEach(function (k) { C.avisos.push('«' + C.base.llig(k).nom + '» ja no està a ' + tab + '. La fitxa de l\'app es queda com estava.'); });
  // 2. De baix a dalt, perquè inserir files no canvie el lloc dels blocs que falten.
  blocs.slice().reverse().forEach(function (b) {
    var f = M.items[b.id];
    if (!f || f.esborrat) return; // fitxa esborrada a l'app: el bloc del llibre no es toca
    if (!b.tancat) { C.avisos.push('A «' + b.nom + '» li falta la fila «Acumulat»: no la sincronitze.'); return; }
    syBloc_(C, sh, cfg, tab, b, f);
  });
  // 3. Fitxes noves de l'app que encara no tenen bloc.
  fitxes.forEach(function (f) {
    if (f.esborrat || blocs.some(function (b) { return b.id === f.id; }) || claus.indexOf(pre + f.id) >= 0) return;
    if (!cfg.afigBlocs) { C.avisos.push('«' + f.text + '» no té lloc a ' + tab + ': cal crear-li el bloc al llibre.'); return; }
    var fila = sh.getLastRow() + 1;
    if (fila > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    sh.getRange(fila, 1).setValue(syEscriu_(C, f.text.toUpperCase(), 'text'));
    SpreadsheetApp.flush();
    C.canvis++; C.log.push(['app → full', f.text, 'fitxa nova', '', '']);
    var nou = syBlocs_(sh, cfg).filter(function (b) { return b.ini === fila; })[0];
    if (nou) { nou.id = f.id; syBloc_(C, sh, cfg, tab, nou, f); }
  });
}

function syBloc_(C, sh, cfg, tab, bloc, fitxa) {
  var M = C.magatzem, clau = tab + '|' + bloc.id, base = C.base.llig(clau) || { unics: {}, llistes: {} };
  var nova = { nom: bloc.nom, unics: {}, llistes: {} }, ll = cfg.app + '-el', els = M.tots(ll).filter(function (i) { return i.dades.fitxa === bloc.id; });
  var meu = function (i) { return !i.dades.full || i.dades.full === tab; };
  var diu = function (sentit, que, abans, despres) { C.canvis++; C.log.push([sentit, fitxa.text, que, abans ? JSON.stringify(abans) : '', despres ? JSON.stringify(despres) : '']); };

  cfg.unics.forEach(function (u) {
    var f = {}, b = base.unics[u.text], k;
    for (k in u.camps) f[k] = syLlig_(C, bloc.vals[0][syCol_(u.camps[k]) - 1], k, true);
    var it = b && M.items[b.id];
    if (it && it.esborrat) { // esborrat a l'app: el llibre es queda igual i no es torna a crear fins que canvie
      if (syIgual_(f, b.v)) { nova.unics[u.text] = b; return; }
      it = null;
    }
    if (!it) it = els.filter(function (i) { return !i.esborrat && i.seccio === u.seccio && syNorm_(i.text).indexOf(syNorm_(u.text)) === 0 && (!u.grup || (i.dades.grup === u.grup && (i.dades.full === tab || (!i.dades.full && '20' + tab.slice(-2) === String(i.dades.any))))); })[0];
    if (!it) {
      if (!f.data && !f.import) return;
      it = M.nou({ llista: ll, text: u.text, seccio: u.seccio, pos: 10, dades: { fitxa: bloc.id } });
      if (u.cada) it.dades.cada = u.cada;
      if (u.grup) { it.dades.grup = u.grup; it.dades.full = tab; }
      b = null;
    }
    var a = syDeItem_(it, u.camps), r = syFusiona_(b && b.id === it.id ? b.v : null, f, a);
    if (syTe_(r.app)) { syPosaItem_(it, r.app); if (u.grup) it.dades.full = tab; M.toca(it); diu(r.xoc ? 'full → app (canviat als dos llocs)' : 'full → app', u.text, a, r.app); }
    for (k in r.full) sh.getRange(bloc.ini, syCol_(u.camps[k])).setValue(syEscriu_(C, r.full[k], k));
    if (syTe_(r.full)) diu('app → full', u.text, f, r.full);
    nova.unics[u.text] = { id: it.id, v: r.v };
  });

  var plans = cfg.llistes.map(function (L) { return syLlista_(C, L, tab, bloc, base.llistes[L.grup] || [], ll, els, meu, diu); });
  var cap = bloc.fi - bloc.ini + 1, falten = Math.max.apply(null, plans.map(function (p) { return p.final.length; })) - cap;
  if (falten > 0) {
    if (cap > 1) {
      sh.insertRowsBefore(bloc.fi, falten); // dins del bloc: així creixen sols les sumes i les cel·les combinades
    } else if (!cfg.acumulat) {
      sh.insertRowsAfter(bloc.ini, falten);
      for (var c = 1; c < Math.min.apply(null, cfg.llistes.map(function (L) { return syCols_(L)[0]; })); c++) sh.getRange(bloc.ini, c, falten + 1, 1).merge();
    } else {
      C.avisos.push('A «' + bloc.nom + '» no queden files lliures a ' + tab + '.');
      plans.forEach(function (p) { if (p.final.length > cap) p.descarta = true; });
      falten = 0;
    }
    if (falten > 0) plans.forEach(function (p) {
      syCols_(p.L).forEach(function (col) {
        sh.getRange(bloc.ini, col, cap + falten, 1).setNumberFormat(sh.getRange(bloc.ini, col).getNumberFormat());
      });
      if (p.S.some(function (s) { return s.fila === cap - 1; })) p.refer = true;
    });
    if (falten > 0) cap += falten;
  }
  plans.forEach(function (p) {
    if (p.descarta) { nova.llistes[p.L.grup] = base.llistes[p.L.grup] || []; return; }
    if (p.refer) syReescriu_(C, sh, bloc.ini, cap, p);
    else p.final.forEach(function (e) {
      for (var k in e.canvia) syCella_(C, sh, bloc.ini + e.fila, p.L, k, e.v[k]);
    });
    nova.llistes[p.L.grup] = p.final.map(function (e) { return { id: e.id, v: e.v }; });
  });
  C.base.posa(clau, nova);
}
function syCols_(L) { return Object.keys(L.camps).map(function (k) { return syCol_(L.camps[k]); }).sort(function (a, b) { return a - b; }); }
function syCella_(C, sh, fila, L, k, v) {
  if (k === 'nota') sh.getRange(fila, syCol_(L.camps.import)).setNote(v || '');
  else sh.getRange(fila, syCol_(L.camps[k])).setValue(syEscriu_(C, v, k));
}

/** Compara una llista del full amb l'app i torna com ha de quedar. */
function syLlista_(C, L, tab, bloc, base, ll, els, meu, diu) {
  var M = C.magatzem, S = [], k;
  bloc.vals.forEach(function (fila, i) {
    var v = {}, cru = {};
    for (k in L.camps) { var c = syCol_(L.camps[k]) - 1; v[k] = syLlig_(C, fila[c], k); cru[k] = bloc.forms[i][c] || (typeof fila[c] === 'string' ? syEscriu_(C, fila[c], k) : fila[c]); }
    if (!syTe_(v) || Object.keys(v).every(function (x) { return v[x] === ''; })) return;
    v.nota = String(bloc.notes[i][syCol_(L.camps.import) - 1] || '').trim();
    S.push({ v: v, cru: cru, fila: i, canvia: {} });
  });
  var deApp = function (i) { var v = syDeItem_(i, L.camps); v.nota = String(i.notes || '').trim(); return v; };
  var posa = function (i, v) { syPosaItem_(i, v); i.dades.full = tab; if ('km' in v) i.seccio = typeof v.km === 'string' && v.km ? 'Tasques' : L.seccio; M.toca(i); };
  var crea = function (v, n) {
    var d = { fitxa: bloc.id, grup: L.grup }, i = M.nou({ llista: ll, text: v.text || L.grup, seccio: L.seccio, pos: typeof v.km === 'number' ? -v.km : (n + 1) * 10, dades: d });
    posa(i, v); diu('full → app', L.grup, null, v); return i;
  };
  var par = syAparella_(S.map(function (s) { return s.v; }), base.map(function (b) { return b.v; })), vistos = {}, usat = {}, final = [], refer = false;
  var solts = els.filter(function (i) { return !i.esborrat && i.dades.grup === L.grup && meu(i) && !base.some(function (b) { return b.id === i.id; }); });
  S.forEach(function (s, n) {
    var b = par[n] >= 0 ? base[par[n]] : null, it = b && M.items[b.id];
    if (b) usat[par[n]] = true;
    if (b && it && it.esborrat) {
      if (syIgual_(s.v, b.v)) { refer = true; diu('app → full', L.grup + ' esborrat', s.v, null); return; }
      it.esborrat = 0; posa(it, s.v); diu('full → app', L.grup + ' recuperat (canviat al full i esborrat a l\'app)', null, s.v);
    } else if (it) {
      var a = deApp(it), r = syFusiona_(b.v, s.v, a);
      if (syTe_(r.app)) { posa(it, r.app); diu(r.xoc ? 'full → app (canviat als dos llocs)' : 'full → app', L.grup, a, r.app); }
      if (syTe_(r.full)) { s.canvia = r.full; diu('app → full', L.grup, s.v, r.full); }
      s.v = r.v;
    } else { // nou al full: si ja està apuntat igual a l'app, és el mateix
      it = solts.filter(function (i) { var x = deApp(i); return !vistos[i.id] && Object.keys(L.camps).every(function (c) { return x[c] === s.v[c]; }); })[0];
      if (it) { var r2 = syFusiona_(null, { nota: s.v.nota }, deApp(it)); if (syTe_(r2.full)) s.canvia = r2.full; s.v.nota = r2.v.nota; if (syTe_(r2.app) || it.dades.full !== tab) posa(it, r2.app); }
      else it = crea(s.v, n);
    }
    s.id = it.id; vistos[it.id] = true; final.push(s);
  });
  var afig = [];
  base.forEach(function (b, j) {
    var it = M.items[b.id];
    if (usat[j] || !it || it.esborrat) return;
    if (syIgual_(b.v, deApp(it))) { it.esborrat = 1; M.toca(it); diu('full → app', L.grup + ' esborrat', b.v, null); } else afig.push(it);
  });
  solts.forEach(function (i) { if (!vistos[i.id]) afig.push(i); });
  var ordre = function (v) { var x = v[L.ordre]; return x === '' ? -1 : L.ordre === 'km' && typeof x === 'string' ? Infinity : x; };
  var any = (tab.match(/\d\d$/) || [''])[0]; // Cases26 només admet rebuts de 2026
  afig.forEach(function (it) {
    var v = deApp(it), o = ordre(v), p = final.length;
    if (any && !it.dades.full && v.data && v.data.slice(0, 4) !== '20' + any) { C.avisos.push(it.text + ' del ' + v.data.split('-').reverse().join('/') + ': no hi ha pestanya de Cases per a eixe any.'); return; }
    if (Object.keys(L.camps).every(function (c) { return v[c] === '' || c === 'text'; }) && !('text' in L.camps)) return; // encara buit
    for (var x = 0; x < final.length; x++) { var y = ordre(final[x].v); if (o === -1 ? y === Infinity : y !== -1 && y > o) { p = x; break; } }
    if (!it.dades.full) { it.dades.full = tab; M.toca(it); }
    final.splice(p, 0, { id: it.id, v: v, cru: null, canvia: {} }); refer = true;
    diu('app → full', L.grup, null, v);
  });
  return { L: L, S: S, final: final, refer: refer };
}
/** Torna a escriure una llista sencera, una línia darrere de l'altra. Les cel·les que no han canviat conserven la fórmula. */
function syReescriu_(C, sh, ini, cap, p) {
  Object.keys(p.L.camps).forEach(function (k) {
    var col = [];
    for (var i = 0; i < cap; i++) { var e = p.final[i]; col.push([!e ? '' : e.cru && !(k in e.canvia) ? e.cru[k] : syEscriu_(C, e.v[k], k)]); }
    sh.getRange(ini, syCol_(p.L.camps[k]), cap, 1).setValues(col);
  });
  var notes = [];
  for (var i = 0; i < cap; i++) notes.push([p.final[i] ? p.final[i].v.nota || '' : '']);
  sh.getRange(ini, syCol_(p.L.camps.import), cap, 1).setNotes(notes);
}

// ---------- Dades de l'app, base i registre ----------
function syItems_(ss) {
  var sh = ss.getSheetByName(FULL), n = sh.getLastRow() - 1, V = n > 0 ? sh.getRange(2, 1, n, COLS.length).getValues() : [];
  var M = { items: {}, fila: {}, bruts: {} }, comptador = 0;
  V.forEach(function (r, i) {
    var d = {}; try { d = JSON.parse(r[7] || '{}'); } catch (e) {}
    M.items[String(r[0])] = { id: String(r[0]), llista: String(r[1]), text: String(r[2]), seccio: String(r[3]), notes: String(r[4]), estat: Number(r[5]) || 0, pos: Number(r[6]) || 0, dades: d, esborrat: Number(r[9]) ? 1 : 0 };
    M.fila[String(r[0])] = i + 2;
  });
  M.tots = function (l) { return Object.keys(M.items).map(function (k) { return M.items[k]; }).filter(function (i) { return i.llista === l; }); };
  M.toca = function (it) { M.bruts[it.id] = true; };
  M.nou = function (o) {
    var it = { id: o.id || 'sy' + Date.now().toString(36) + (comptador++).toString(36) + Math.random().toString(36).slice(2, 5), llista: o.llista, text: o.text, seccio: o.seccio || '', notes: '', estat: 0, pos: o.pos || 0, dades: o.dades || {}, esborrat: 0 };
    M.items[it.id] = it; M.toca(it); return it;
  };
  M.guarda = function () {
    var ara = Date.now(), nous = [];
    var net = function (t) { return t.charAt(0) === '=' ? ' ' + t : t; }; // que no siga una fórmula
    var fila = function (i) { return [i.id, i.llista, net(i.text), i.seccio, net(i.notes), i.estat, i.pos, JSON.stringify(i.dades), ara, i.esborrat, ara]; };
    var posa = function (f, files) { // columnes de text com a text, perquè el full no en convertisca cap en data o número
      sh.getRange(f, 1, files.length, 5).setNumberFormat('@'); sh.getRange(f, 8, files.length, 1).setNumberFormat('@');
      sh.getRange(f, 1, files.length, COLS.length).setValues(files);
    };
    Object.keys(M.bruts).forEach(function (id) { if (M.fila[id]) posa(M.fila[id], [fila(M.items[id])]); else nous.push(fila(M.items[id])); });
    if (nous.length) posa(sh.getLastRow() + 1, nous);
  };
  return M;
}
function syFull_(ss, nom, caps) {
  var sh = ss.getSheetByName(nom);
  if (!sh) { sh = ss.insertSheet(nom); sh.getRange(1, 1, 1, caps.length).setValues([caps]); sh.setFrozenRows(1); }
  return sh;
}
function syBase_(ss) {
  var sh = syFull_(ss, 'sync_base', ['clau', 'valors']), n = sh.getLastRow() - 1, D = {}, abans = {};
  if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach(function (r) { D[r[0]] = JSON.parse(r[1]); abans[r[0]] = r[1]; });
  return {
    llig: function (k) { return D[k]; }, posa: function (k, v) { D[k] = v; },
    claus: function (pre) { return Object.keys(D).filter(function (k) { return k.indexOf(pre) === 0; }); },
    guarda: function () {
      var ks = Object.keys(D), files = ks.map(function (k) { return [k, JSON.stringify(D[k])]; });
      if (!files.length || files.every(function (f) { return abans[f[0]] === f[1]; })) return;
      sh.getRange(2, 1, files.length, 2).setNumberFormat('@').setValues(files);
    }
  };
}
function syEstat_(C) {
  var M = C.magatzem, it = M.items['sync-estat'], avisos = C.avisos;
  if (it && !C.canvis && JSON.stringify(it.dades.avisos || []) === JSON.stringify(avisos)) return;
  if (!it) it = M.nou({ id: 'sync-estat', llista: '_sync', text: '' });
  it.text = avisos.length ? 'Hi ha coses per revisar' : 'Igual que la comptabilitat';
  it.dades = { quan: new Date().toISOString(), avisos: avisos };
  M.toca(it);
}
function syRegistre_(ss, C) {
  if (!C.log.length) return;
  var sh = syFull_(ss, 'sync_registre', ['quan', 'sentit', 'fitxa', 'què', 'abans', 'després']), ara = new Date();
  sh.getRange(sh.getLastRow() + 1, 1, C.log.length, 6).setValues(C.log.map(function (l) { return [ara].concat(l); }));
  var sobren = sh.getLastRow() - 3000;
  if (sobren > 0) sh.deleteRows(2, sobren);
}
