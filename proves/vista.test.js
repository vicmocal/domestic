// Proves d'apps-script/Vista.gs amb un llibre simulat i dades inventades. Ús: node proves/vista.test.js
const fs = require('fs'), path = require('path'), assert = require('assert'), crypto = require('crypto');
const arrel = path.join(__dirname, '..', 'apps-script');
const D = iso => new Date(iso + 'T00:00:00Z'), iso = d => d.toISOString().slice(0, 10), p2 = n => String(n).padStart(2, '0');
const TIPUS = { d: 'dd/MM/yy', m: 'MM/yy', e: '#,##0.00 €', n: '#,##0', g: 'General' };
const cel = (v = '', f = 'g', x = {}) => Object.assign({ v, f: TIPUS[f], nota: '', formula: '' }, x);

class Full {
  constructor(nom, gid, files, merges) { this.nom = nom; this.gid = gid; this.g = files; this.m = merges || []; this.escrits = 0; this.lectures = 0; }
  getName() { return this.nom; } getSheetId() { return this.gid; }
  getMaxRows() { return this.g.length; }
  getLastRow() { let n = this.g.length; while (n && !this.g[n - 1].some((_, c) => this.text(n - 1, c) !== '')) n--; return n; } getLastColumn() { return Math.max(...this.g.map(f => f.length)); }
  getFrozenRows() { return 2; } getFrozenColumns() { return 1; } getColumnWidth(c) { return 40 + c; }
  valor(f, c) {
    const x = this.g[f][c]; if (!x) return ''; if (!x.formula) return x.v;
    const m = x.formula.match(/^=SUM\((\d+),(\d+),(\d+)\)$/); let s = 0; // =SUM(columna, de, a) en base 0
    for (let i = +m[2]; i <= +m[3]; i++) { const v = this.valor(i, +m[1]); if (typeof v === 'number') s += v; }
    return s;
  }
  text(f, c) {
    const v = this.valor(f, c), fm = (this.g[f][c] || {}).f || '';
    if (v instanceof Date) return (/dd/.test(fm) ? p2(v.getUTCDate()) + '/' : '') + p2(v.getUTCMonth() + 1) + '/' + String(v.getUTCFullYear()).slice(2);
    if (typeof v === 'number') return /€/.test(fm) ? v.toFixed(2).replace('.', ',') + ' €' : String(v).replace('.', ',');
    return v;
  }
  insertRowsBefore(n) { this.insereix(n - 1); }
  insertRowsAfter(n) { this.insereix(n); }
  insereix(i) {
    this.g.splice(i, 0, this.g[0].map((_, c) => cel('', 'g', { f: ((this.g[i] || this.g[i - 1])[c] || {}).f || 'General' })));
    this.m.forEach(m => { if (m.f >= i) m.f++; else if (m.f + m.h > i) m.h++; });
    this.g.forEach(f => f.forEach(x => { if (x && x.formula) x.formula = x.formula.replace(/\((\d+),(\d+),(\d+)\)/, (_, c, a, b) => `(${c},${+a >= i ? +a + 1 : a},${+b >= i ? +b + 1 : b})`); }));
    this.escrits++;
  }
  getRange(f, c, nf = 1, nc = 1) {
    this.lectures++;
    const sh = this, mapa = fn => Array.from({ length: nf }, (_, i) => Array.from({ length: nc }, (_, j) => fn(f - 1 + i, c - 1 + j)));
    const est = (k, d) => mapa((a, b) => (sh.g[a][b] || {})[k] || d), x0 = () => (sh.g[f - 1][c - 1] = sh.g[f - 1][c - 1] || cel());
    const toca = m => m.f < f - 1 + nf && m.f + m.h > f - 1 && m.c < c - 1 + nc && m.c + m.w > c - 1;
    const R = m => ({ getRow: () => m.f + 1, getColumn: () => m.c + 1, getNumRows: () => m.h, getNumColumns: () => m.w });
    return {
      f, c,
      getDisplayValues: () => mapa((a, b) => sh.text(a, b)), getValues: () => mapa((a, b) => sh.valor(a, b)), getFormulas: () => est('formula', ''), getNotes: () => est('nota', ''),
      getBackgrounds: () => est('fons', '#ffffff'), getFontColors: () => est('color', '#000000'), getFontWeights: () => est('pes', 'normal'), getFontStyles: () => est('cursiva', 'normal'),
      getHorizontalAlignments: () => est('al', 'general'), getFontSizes: () => est('mida', 10), getNumberFormat: () => x0().f, getFormula: () => x0().formula,
      getMergedRanges: () => sh.m.filter(toca).map(R), isPartOfMerge: () => sh.m.some(toca),
      setValue(v) { assert(!(typeof v === 'string' && /^[=+]/.test(v)), 'fórmula colada'); x0().v = typeof v === 'string' ? v.replace(/^'/, '') : v; sh.escrits++; },
      clearContent() { x0().v = ''; x0().formula = ''; sh.escrits++; }, clearNote() { x0().nota = ''; },
      copyTo(d, tipus) {
        for (let i = 0; i < nf; i++) for (let j = 0; j < nc; j++) {
          const o = sh.g[f - 1 + i][c - 1 + j] || cel();
          sh.g[d.f - 1 + i][d.c - 1 + j] = tipus ? cel('', 'g', { f: o.f, fons: o.fons }) : { ...o };
        }
        sh.escrits++;
      }
    };
  }
}

function mon(fulls) {
  const w = { props: {}, trig: [], log: [], app: { items: {}, t: 1e6 }, talla: false, posts: 0 };
  const llibre = { getSheets: () => fulls, getSheetByName: n => fulls.find(f => f.getName() === n) || null, getUrl: () => 'https://exemple/llibre', getSpreadsheetTimeZone: () => 'UTC' };
  // El mateix doPost de Code.gs, reduït.
  const post = (url, o) => {
    const b = JSON.parse(o.payload), A = w.app; w.posts++;
    if (w.talla && b.changes.length) throw new Error('sense xarxa');
    if (w.enEnviar && b.changes.length) w.enEnviar();
    assert.equal(b.key, 'K');
    const ara = ++A.t;
    b.changes.forEach(i => {
      assert(JSON.stringify(i.dades).length <= 49000, 'massa gran');
      const v = A.items[i.id]; if (!v || v.actualitzat <= i.actualitzat) A.items[i.id] = { ...JSON.parse(JSON.stringify(i)), srv: ara };
    });
    return { getContentText: () => JSON.stringify({ ok: true, now: ara, items: Object.values(A.items).filter(i => i.srv > b.since) }) };
  };
  const props = {
    getProperty: k => (k in w.props ? w.props[k] : null), setProperty: (k, v) => { assert(String(v).length < 9000); w.props[k] = String(v); },
    deleteProperty: k => delete w.props[k], getProperties: () => ({ ...w.props })
  };
  const nou = fn => { const t = { getHandlerFunction: () => fn, forSpreadsheet: () => t, onChange: () => t, timeBased: () => t, everyMinutes: () => t, create: () => w.trig.push(t) }; return t; };
  const G = {
    SpreadsheetApp: { openById: () => llibre, flush() {}, CopyPasteType: { PASTE_FORMAT: 'f' } }, PropertiesService: { getScriptProperties: () => props },
    LockService: { getScriptLock: () => ({ tryLock: () => !w.agafat, releaseLock() {} }) }, UrlFetchApp: { fetch: post }, Logger: { log: t => w.log.push(t) },
    ScriptApp: { AuthMode: {}, requireAllScopes() {}, getProjectTriggers: () => w.trig.slice(), deleteTrigger: t => w.trig.splice(w.trig.indexOf(t), 1), newTrigger: nou },
    Utilities: { base64Encode: b => b.toString('base64'), computeDigest: (_, s) => crypto.createHash('md5').update(s).digest(), DigestAlgorithm: {}, Charset: {}, formatDate: iso, parseDate: D }
  };
  const codi = fs.readFileSync(path.join(arrel, 'Vista.gs'), 'utf8')
    .replace("VISTA_LLIBRE = ''", "VISTA_LLIBRE = 'L'").replace("VISTA_APP = ''", "VISTA_APP = 'U'").replace("VISTA_CLAU = ''", "VISTA_CLAU = 'K'");
  Object.assign(w, new Function(...Object.keys(G), codi + ';return {activarVista,vistaEnCanviar,vistaCada,vistaFes_,vistaValor_};')(...Object.values(G)));
  let n = 0;
  w.ordre = (d, id) => { id = id || 'o' + (++n); w.app.items[id] = { id, llista: '_ordres', text: '', dades: d, actualitzat: Date.now() + 10 * (++n), esborrat: 0, srv: ++w.app.t }; return id; };
  w.fila = (sh, f) => sh.g[f].map((_, c) => sh.text(f, c));
  w.passa = copia => w.vistaFes_(null, !!copia);
  return w;
}
// Una pestanya que peta si algú en mira res més que el nom.
const prohibida = nom => new Proxy({}, { get: (_, k) => { if (k === 'getName') return () => nom; throw new Error('S\'ha tocat ' + nom); } });
const vehicles = () => new Full('Vehicles', 1, [
  [cel('Vehicle', 'g', { pes: 'bold', fons: '#dddddd' }), cel('Assegurança'), cel(), cel(), cel('ITV'), cel('Impost'), cel(), cel('Manteniment'), cel(), cel()],
  ['', 'Pren.', 'Venc.', 'Prima', 'Pròx.', 'Venc.', 'Import', 'Km', 'Detall', 'Import'].map(t => cel(t)),
  [cel('Cotxe'), cel('Pep'), cel(D('2027-03-05'), 'd'), cel(300, 'e'), cel(D('2027-02-28'), 'm'), cel(D('2027-09-30'), 'd'), cel(50, 'e'), cel(1000, 'n'), cel('Oli', 'g', { nota: 'Taller' }), cel(80, 'e')],
  [...Array(7).fill(0).map(() => cel()), cel(2000, 'n'), cel('Rodes'), cel(200, 'e')],
  [cel('Moto'), cel('Pep'), cel(D('2027-01-01'), 'd'), cel(90, 'e'), cel(D('2027-01-31'), 'm'), cel('-', 'd'), cel(20, 'e'), cel(10, 'n'), cel('Fre'), cel(15, 'e')],
  [...Array(7).fill(0).map(() => cel()), cel(20, 'n'), cel('Llum'), cel(5, 'e')]
], [{ f: 0, c: 1, h: 1, w: 3 }, ...[2, 4].flatMap(f => [0, 1, 2, 3, 4, 5, 6].map(c => ({ f, c, h: 2, w: 1 })))]);
const cases = nom => new Full(nom || 'Cases26', 2, [
  [cel('Casa'), cel('Assegurança'), cel('Llum'), cel()], [cel(), cel('Venc.'), cel('Data'), cel('Import')],
  [cel('Gran'), cel(D('2027-04-01'), 'd'), cel(D('2026-01-05'), 'd'), cel(10, 'e')],
  [cel(), cel(), cel(D('2026-02-05'), 'd'), cel(20.5, 'e')],
  [cel(), cel('Acumulat'), cel(), cel('', 'e', { formula: '=SUM(3,2,3)' })],
  [cel('TOTAL'), cel(), cel(), cel('', 'e', { formula: '=SUM(3,4,4)' })]
], [{ f: 2, c: 0, h: 3, w: 1 }, { f: 2, c: 1, h: 2, w: 1 }]);

const proves = {
  'còpia: textos, combinades, notes, estils i venciments; les altres pestanyes ni es miren'() {
    const w = mon([prohibida('Mora'), vehicles(), prohibida('CB'), cases(), prohibida('anticMORA'), prohibida('anticCB'), prohibida('Cases'), prohibida('Vehicles 2')]);
    w.activarVista();
    assert(/: activat/.test(w.log[0]), w.log[0]);
    assert.deepEqual(Object.keys(w.app.items).sort(), ['vista-Cases26', 'vista-Vehicles']);
    const v = w.app.items['vista-Vehicles'].dades, c = w.app.items['vista-Cases26'].dades;
    assert.deepEqual(v.files[2][0], ['Cotxe', v.files[2][0][1], 2]); assert.equal(v.files[3][0], null);
    assert.deepEqual(v.files[0][1].slice(2), [1, 3]); assert.deepEqual(v.files[2][8].slice(2), [1, 1, 'Taller']);
    assert.equal(v.files[2][9][0], '80,00 €'); assert.equal(v.estils[v.files[0][0][1]].n, 1); assert.equal(v.estils[v.files[2][9][1]].a, 'r');
    assert.deepEqual(v.venc[0], { nom: 'Cotxe', que: 'Assegurança', data: '2027-03-05', f: 2, c: 2 }); assert.equal(v.venc.length, 5);
    assert.equal(c.estils[c.files[4][3][1]].x, 1); assert.equal(c.files[5][3][0], '30,50 €'); assert.equal(v.parts, 1); assert.deepEqual(v.congelades, [2, 1]);
  },
  'activar dues vegades no duplica activadors ni lleva els d\'altri; un error no para configurar'() {
    const w = mon([vehicles()]); w.trig.push({ getHandlerFunction: () => 'altra' });
    w.activarVista(); w.activarVista(); assert.deepEqual(w.trig.map(t => t.getHandlerFunction()).sort(), ['altra', 'vistaCada', 'vistaEnCanviar']);
    const x = mon([vehicles()]); x.talla = true; x.activarVista(); assert(/NO activat/.test(x.log.pop())); assert.equal(x.trig.length, 2);
  },
  'sense canvis no reescriu res, i sense ordres ni obri el llibre'() {
    const s = vehicles(), w = mon([s]); w.passa(1); const srv = w.app.items['vista-Vehicles'].srv;
    w.passa(1); assert.equal(w.app.items['vista-Vehicles'].srv, srv);
    const l = s.lectures; w.passa(0); assert.equal(s.lectures, l); assert.equal(s.escrits, 0);
  },
  'ordre: escriu al llibre, s\'esborra i torna la vista nova'() {
    const s = vehicles(), c = cases(), w = mon([s, c]); w.passa(1);
    const a = w.ordre({ tab: 'Vehicles', f: 2, c: 4, nou: '02/28', fila: w.fila(s, 2) }), b = w.ordre({ tab: 'Cases26', f: 3, c: 3, nou: '57,69', fila: w.fila(c, 3) }); w.passa(0);
    assert.equal(iso(s.g[2][4].v), '2028-02-29'); assert.equal(c.g[3][3].v, 57.69); assert(w.app.items[a].esborrat && w.app.items[b].esborrat);
    assert.equal(w.app.items['vista-Cases26'].dades.files[5][3][0], '67,69 €');
  },
  'dues ordres de la mateixa fila, i fila canviada mentrestant'() {
    const s = vehicles(), w = mon([s]); w.passa(1); const f = w.fila(s, 4);
    w.ordre({ tab: 'Vehicles', f: 4, c: 8, nou: 'Fre nou', fila: f }); w.ordre({ tab: 'Vehicles', f: 4, c: 9, nou: '30', fila: f, salta: [8] }); w.passa(0);
    assert.deepEqual([s.g[4][8].v, s.g[4][9].v], ['Fre nou', 30]);
    const x = w.ordre({ tab: 'Vehicles', f: 4, c: 9, nou: '99', fila: f }); w.passa(0);
    assert(/ha canviat/.test(w.app.items[x].dades.error)); assert.equal(s.g[4][9].v, 30);
    const n = w.posts; w.passa(0); assert.equal(w.posts, n + 1); // una ordre amb error no es torna a provar
  },
  'ordre retocada al mòbil mentre s\'aplicava: guanya el valor nou'() {
    const s = vehicles(), w = mon([s]); w.passa(1); const f = w.fila(s, 4), a = w.ordre({ tab: 'Vehicles', f: 4, c: 9, nou: '30', fila: f });
    w.enEnviar = () => { w.enEnviar = null; w.ordre({ tab: 'Vehicles', f: 4, c: 9, nou: '40', fila: f }, a); };
    w.passa(0); assert(!w.app.items[a].esborrat); assert.equal(s.g[4][9].v, 30);
    w.passa(0); assert.equal(s.g[4][9].v, 40); assert(w.app.items[a].esborrat);
  },
  'no escriu fora de Vehicles i Cases, ni títols, fórmules o cel·les tapades'() {
    const c = cases(), s = vehicles(); c.g.splice(5, 0, c.g[0].map(() => cel())); // la fila buida d'abans de TOTAL
    const w = mon([prohibida('Mora'), prohibida('CB'), c, s]);
    const ids = [
      { tab: 'Mora', f: 3, c: 1, nou: 'x', fila: [] }, { tab: 'CB', f: 3, tipus: 'fila', fila: [] }, { tab: 'Cases26', f: 1, c: 1, nou: 'x', fila: w.fila(c, 1) },
      { tab: 'Cases26', f: 4, c: 3, nou: '1', fila: w.fila(c, 4) }, { tab: 'Vehicles', f: 3, c: 0, nou: 'x', fila: w.fila(s, 3) }, { tab: 'Cases26', f: 99, c: 1, nou: 'x' },
      { tab: 'Cases26', f: 3, c: 3, nou: '5' }, { tab: 'Cases26', f: 4, tipus: 'fila', fila: w.fila(c, 4) }, { tab: 'Cases26', f: 5, tipus: 'fila', fila: w.fila(c, 5) }, {},
      { tab: 'Cases26', f: 4, c: 1, nou: 'x', fila: w.fila(c, 4) }, { tab: 'Cases26', f: 5, c: 2, nou: '1', fila: w.fila(c, 5) }, { tab: 'Cases26', f: 6, c: 2, nou: '01/01/26', fila: w.fila(c, 6) },
      { tab: 'Cases26', f: 2, c: 0, nou: ' ', fila: w.fila(c, 2) }
    ].map(d => w.ordre(d));
    w.passa(0); ids.forEach(i => assert(w.app.items[i].dades.error, i)); assert.equal(c.escrits + s.escrits, 0);
  },
  'si es talla la xarxa després d\'escriure, no es fa dues vegades'() {
    const s = vehicles(), w = mon([s]); w.passa(1);
    const a = w.ordre({ tab: 'Vehicles', f: 2, c: 7, nou: '1.500', fila: w.fila(s, 2) }), b = w.ordre({ tab: 'Vehicles', f: 2, tipus: 'fila', fila: w.fila(s, 2) });
    w.talla = true; assert.throws(() => w.passa(0)); const n = s.g.length; assert.equal(n, 7); w.talla = false; w.passa(0);
    assert.equal(s.g.length, n); assert.equal(s.g[2][7].v, 1500); assert(w.app.items[a].esborrat && w.app.items[b].esborrat);
    assert.equal(w.app.items['vista-Vehicles'].dades.files.length, n);
  },
  'fila nova: dins del bloc, buida al final, combinades i sumes creixen'() {
    const c = cases(), s = vehicles(), w = mon([c, s]); w.passa(1);
    w.ordre({ tab: 'Cases26', f: 2, tipus: 'fila', fila: w.fila(c, 2) }); w.ordre({ tab: 'Vehicles', f: 3, tipus: 'fila', fila: w.fila(s, 3) }); w.passa(0);
    assert.equal(c.g[3][3].v, 20.5); assert.equal(c.g[4][3].v, ''); assert.equal(c.g[5][3].formula, '=SUM(3,2,4)'); assert.equal(c.m[0].h, 4);
    assert.equal(s.g[3][8].v, 'Rodes'); assert.equal(s.g[4][8].v, ''); assert.equal(s.m[1].h, 3); assert.equal(s.g[5][0].v, 'Moto');
    w.ordre({ tab: 'Cases26', f: 4, c: 3, nou: '9', fila: w.fila(c, 4) }); w.passa(0); assert.equal(c.valor(6, 3), 39.5);
    w.ordre({ tab: 'Vehicles', f: 5, tipus: 'fila', fila: w.fila(s, 5) }); w.passa(0);
    // L'últim bloc: la fila buida del final també ha d'arribar a l'app i s'hi ha de poder escriure.
    assert.equal(s.g.length, 8); assert.equal(s.g[6][8].v, 'Llum'); assert.equal(w.app.items['vista-Vehicles'].dades.files.length, 8);
    w.ordre({ tab: 'Vehicles', f: 7, c: 8, nou: 'Oli', fila: w.fila(s, 7) }); w.passa(0); assert.equal(s.g[7][8].v, 'Oli');
  },
  'files noves i cel·les alhora: res cau a una altra fila'() {
    const s = vehicles(), w = mon([s]); w.passa(1); const f2 = w.fila(s, 2), f4 = w.fila(s, 4);
    w.ordre({ tab: 'Vehicles', f: 2, tipus: 'fila', fila: f2 }); w.ordre({ tab: 'Vehicles', f: 4, tipus: 'fila', fila: f4 }); w.ordre({ tab: 'Vehicles', f: 4, c: 9, nou: '16', fila: f4 }); w.passa(0);
    assert.equal(s.g.length, 8); assert.equal(s.g[5][0].v, 'Moto'); assert.equal(s.g[5][9].v, 16); assert.equal(s.g[4][8].v, '');
  },
  'canvis seguits al llibre: no fan cua i no se\'n perd cap'() {
    const s = vehicles(), w = mon([s]); w.vistaEnCanviar(); const v = () => w.app.items['vista-Vehicles'].dades.files[2][8][0];
    s.g[2][8].v = 'A'; w.enEnviar = () => { w.enEnviar = null; s.g[2][8].v = 'B'; w.agafat = true; w.vistaEnCanviar(); w.vistaEnCanviar(); w.agafat = false; };
    w.vistaEnCanviar(); assert.equal(v(), 'B'); assert(!w.props.VISTA_FALTA);
    s.g[2][8].v = 'C'; w.agafat = true; w.vistaEnCanviar(); w.agafat = false; w.vistaCada(); assert.equal(v(), 'C');
    s.g[2][8].v = 'D'; w.talla = true; assert.throws(w.vistaEnCanviar); w.talla = false; w.vistaCada(); assert.equal(v(), 'D');
  },
  'valors: el que s\'entén i el que no'() {
    const v = mon([]).vistaValor_, d = (t, f) => { const r = v(t, f, 'UTC'); return r.error ? 'E' : r.v instanceof Date ? iso(r.v) : r.v; };
    [['05/01/26', 'dd/MM/yy', '2026-01-05'], ['5-1-2026', 'dd/MM/yy', '2026-01-05'], ['02/27', 'MM/yy', '2027-02-28'], ['31/02/26', 'dd/MM/yy', 'E'], ['13/27', 'MM/yy', 'E'], ['', 'dd/MM/yy', ''], ['-', '#,##0.00 €', '-'],
      ['57 €', '#,##0.00 €', 57], ['1.234,5', '#,##0.00 €', 1234.5], ['12.50', '#,##0.00 €', 12.5], ['molt', '#,##0.00 €', 'E'], ['164.000 km', '#,##0', 164000], ['propera', '#,##0', 'propera'],
      ['=1+1', 'General', "'=1+1"], ['+34 600', 'General', "'+34 600"], ['Oli. Filtre', 'General', 'Oli. Filtre'], ['12/05', 'General', "'12/05"], ['09/03/26', 'General', '2026-03-09']].forEach(([t, f, r]) => assert.strictEqual(d(t, f), r, t + ' ' + f));
  },
  'fulla gran: es partix, i els trossos que sobren s\'esborren'() {
    const s = vehicles(), w = mon([s]); for (let i = 0; i < 900; i++) s.g.push(s.g[4].map((_, c) => cel('text llarg ' + i + ' ' + c)));
    w.passa(1); const p = w.app.items['vista-Vehicles'].dades.parts; assert(p > 1);
    const tot = [...Array(p)].flatMap((_, i) => w.app.items['vista-Vehicles' + (i ? '~' + (i + 1) : '')].dades.files); assert.equal(tot.length, s.g.length);
    s.g.length = 7; w.passa(1); assert.equal(w.app.items['vista-Vehicles'].dades.parts, 1);
    for (let i = 2; i <= p; i++) assert(w.app.items['vista-Vehicles~' + i].esborrat);
  },
  'any nou, i pestanya que desapareix'() {
    const l = [cases('Cases26')], w = mon(l); w.passa(1); l.push(cases('Cases27')); w.passa(1); assert(w.app.items['vista-Cases27'] && !w.app.items['vista-Cases26'].esborrat);
    l.shift(); w.passa(1); assert(w.app.items['vista-Cases26'].esborrat);
  },
  'cap identificador al codi del repo'() { const t = fs.readFileSync(path.join(arrel, 'Vista.gs'), 'utf8'); ['LLIBRE', 'APP', 'CLAU'].forEach(k => assert(t.includes('var VISTA_' + k + " = '';"))); }
};
let mal = 0;
Object.entries(proves).forEach(([n, f]) => { try { f(); console.log('✓ ' + n); } catch (e) { mal++; console.log('✗ ' + n + '\n   ' + e.stack.split('\n').slice(0, 6).join('\n   ')); } });
process.exit(mal ? 1 : 0);
