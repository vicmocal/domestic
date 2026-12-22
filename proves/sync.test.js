// Proves de apps-script/Sync.gs amb un full de càlcul simulat i dades inventades: node proves/sync.test.js
'use strict';
const fs = require('fs'), path = require('path'), assert = require('assert');
const src = ['Code.gs', 'Sync.gs'].map(f => fs.readFileSync(path.join(__dirname, '../apps-script', f), 'utf8')).join('\n');
const D = s => new Date(s + 'T00:00:00Z');
const iso = d => d.toISOString().slice(0, 10);

// ---------- Full simulat ----------
class Full {
  constructor(nom, vals) { this.nom = nom; this.c = vals.map(f => f.map(v => ({ v: v === undefined ? '' : v, n: '' }))); this.m = []; this.max = 200; this.amp = Math.max(...vals.map(f => f.length), 1); this.escrits = 0; }
  getName() { return this.nom; }
  cel(f, c) { while (this.c.length < f) this.c.push([]); const r = this.c[f - 1]; while (r.length < c) r.push({ v: '', n: '' }); return r[c - 1]; }
  getLastRow() { for (let i = this.c.length; i; i--) if (this.c[i - 1].some(x => x.v !== '')) return i; return 0; }
  getLastColumn() { return this.amp; }
  getMaxRows() { return this.max; }
  setFrozenRows() {}
  deleteRows(f, n) { this.c.splice(f - 1, n); }
  insertRowsBefore(f, n) { this.mou(f, n); }
  insertRowsAfter(f, n) { this.mou(f + 1, n); }
  mou(f, n) { // com Sheets: rangs de fórmules i cel·les combinades creixen si la fila cau a dins
    this.getRangeCheck = 0; this.cel(f, 1); this.c.splice(f - 1, 0, ...Array.from({ length: n }, () => []));
    const mv = x => x >= f ? x + n : x;
    this.m = this.m.map(([a, b, c]) => [mv(a), mv(b), c]);
    this.c.forEach(r => r.forEach(x => { if (typeof x.v === 'string' && x.v[0] === '=') x.v = x.v.replace(/([A-Z])(\d+)/g, (_, l, k) => l + mv(+k)); }));
  }
  valor(x) {
    if (x.v && x.v.lit !== undefined) return x.v.lit;
    if (typeof x.v !== 'string' || x.v[0] !== '=') return x.v;
    let m = x.v.match(/^=SUM\(([A-Z])(\d+):[A-Z](\d+)\)$/);
    if (m) { let t = 0; for (let i = +m[2]; i <= +m[3]; i++) { const v = this.valor(this.cel(i, m[1].charCodeAt(0) - 64)); if (typeof v === 'number') t += v; } return t; }
    return x.v.slice(1).split('+').reduce((t, p) => t + (/^[A-Z]/.test(p) ? this.valor(this.cel(+p.slice(1), p.charCodeAt(0) - 64)) : +p), 0);
  }
  getRange(f, c, nf = 1, nc = 1) {
    const S = this, per = g => Array.from({ length: nf }, (_, i) => Array.from({ length: nc }, (_, j) => g(S.cel(f + i, c + j), i, j)));
    const entra = v => typeof v === 'string' && v[0] === "'" ? { lit: v.slice(1) } : v;
    const R = {
      getValues: () => per(x => S.valor(x)), getValue: () => S.valor(S.cel(f, c)), getNotes: () => per(x => x.n),
      getFormulas: () => per(x => typeof x.v === 'string' && x.v[0] === '=' ? x.v : ''),
      setValues: V => { S.escrits++; assert.equal(V.length, nf); per((x, i, j) => { x.v = entra(V[i][j]); }); return R; },
      setValue: v => { S.escrits++; S.cel(f, c).v = entra(v); return R; },
      setNotes: V => { per((x, i, j) => { x.n = V[i][j]; }); return R; }, setNote: v => { S.cel(f, c).n = v; return R; },
      setNumberFormat: () => R, getNumberFormat: () => '', merge: () => { S.m.push([f, f + nf - 1, c]); return R; }
    };
    return R;
  }
}
class Llibre {
  constructor(...fulls) { this.f = fulls; }
  getSpreadsheetTimeZone() { return 'UTC'; }
  getSheets() { return this.f; }
  getSheetByName(n) { return this.f.find(x => x.nom === n) || null; }
  insertSheet(n) { const s = new Full(n, [[]]); s.amp = 11; this.f.push(s); return s; }
}
const api = new Function('Utilities', 'SpreadsheetApp', src + '\nreturn { sync_: sync_, COLS: COLS };')(
  { formatDate: iso, parseDate: D }, { flush() {} });

// ---------- Dades inventades ----------
const CV = [['VEHICLE', 'ASSEGURANÇA', '', '', 'ITV', 'IMP. CIRC.', '', 'MANTENIMENT', '', ''], ['', 'Pren.', 'Venc.', 'Prima', 'Pròx.', 'Venc.', 'Import', 'Km', 'Detall', 'Import']];
const CC = [['CASA', 'ASSEGURANÇA'], ['', 'Pren.', 'Venc.', 'Prima', 'Any', 'Import', 'Data', 'Import', 'Data', 'Import', 'Data', 'Import', 'Data', 'Detall', 'Import']];
const buit = n => Array(n).fill('');
function mon() {
  const v = new Full('Vehicles', [...CV,
    ['COTXE', 'Anna', D('2027-05-10'), 300, D('2027-02-28'), D('2027-09-30'), 50, 1000, 'Oli', 90],
    [...buit(7), 2000, 'Rodes', ''], [...buit(7), 2000, 'Filtre', 20],
    ['MOTO', 'Pau', D('2027-03-01'), 100, D('2026-11-30'), '-', '-', 500, 'Bateria', 40], [...buit(7), 'propera', 'llum', '']]);
  v.m = [1, 2, 3, 4, 5, 6, 7].flatMap(c => [[3, 5, c], [6, 7, c]]);
  const ac = (a, b) => ['', 'Acumulat', '', `=SUM(D${a}:D${b})`, '', `=SUM(F${a}:F${b})`, '', `=SUM(H${a}:H${b})`, '', `=SUM(J${a}:J${b})`, '', `=SUM(L${a}:L${b})`, '', '', `=SUM(O${a}:O${b})`];
  const c = new Full('Cases26', [...CC,
    ['MAR', 'Anna', D('2027-11-20'), 200, 2026, 280, D('2026-01-05'), 70, D('2026-01-08'), 24, D('2026-02-01'), 30, D('2025-05-20'), 'Taxa', 120],
    [...buit(6), D('2026-02-05'), 70, D('2026-02-08'), 23], [...buit(6), D('2026-03-05'), 70, D('2026-03-08'), '=20+3'], ac(3, 5),
    ['MUNTANYA (casa + hort)', 'Pau', D('2027-04-17'), 90, 2026, 140, '', '', D('2026-01-10'), 50], [...buit(8), D('2026-02-10'), 60], ac(7, 8),
    [], ['TOTAL', '', '', '=D6+D9', '', '', '', '=H6+H9', '', '=J6+J9', '', '', '', '', '']]);
  c.m = [1, 2, 3].flatMap(k => [[3, 5, k], [7, 8, k]]);
  c.cel(4, 8).n = 'Garatge';
  const secret = new Full('Privada', [['SECRET', 12345]]);
  secret.getRange = () => { throw new Error('ha llegit una pestanya privada'); };
  const items = new Full('items', [api.COLS]); items.amp = 11;
  const w = { v, c, items, llibre: new Llibre(v, c, secret), dades: new Llibre(items) };
  w.posa = (id, llista, text, seccio, dades, extra = {}) => { const r = { id, llista, text, seccio, notes: '', estat: 0, pos: 0, dades, esborrat: 0, ...extra }; fila(w, r); return r; };
  w.sync = () => { const e = [v.escrits, c.escrits]; const C = api.sync_(w.dades, w.llibre); C.escrits = v.escrits + c.escrits - e[0] - e[1]; return C; };
  w.it = () => w.items.c.slice(1).map(r => ({ id: r[0].v, llista: r[1].v, text: w.items.valor(r[2]), seccio: r[3].v, notes: r[4].v, estat: r[5].v, pos: r[6].v, dades: JSON.parse(r[7].v), esborrat: r[9].v }));
  w.un = f => { const l = w.it().filter(i => !i.esborrat && f(i)); assert.equal(l.length, 1, 'n’hi ha ' + l.length); return l[0]; };
  w.llum = casa => w.it().filter(i => !i.esborrat && i.dades.fitxa === casa && i.dades.grup === 'Llum');
  w.posa('mar', 'cases', 'Mar', '', {}); w.posa('mun', 'cases', 'Muntanya', '', {});
  w.posa('mar-1', 'cases-el', 'Assegurança', 'Venciments', { fitxa: 'mar', data: '2027-11-01', cada: '12' }, { notes: 'nota meua' });
  return w;
}
function fila(w, r) {
  const v = [r.id, r.llista, r.text, r.seccio, r.notes, r.estat, r.pos, JSON.stringify(r.dades), 1, r.esborrat, 1];
  let f = w.items.c.findIndex(x => x[0] && x[0].v === r.id) + 1; if (!f) f = w.items.getLastRow() + 1;
  v.forEach((x, j) => { w.items.cel(f, j + 1).v = typeof x === 'string' && x[0] === '=' ? { lit: x } : x; });
}
const col = (s, l, a, b) => Array.from({ length: b - a + 1 }, (_, i) => { const x = s.valor(s.cel(a + i, l.charCodeAt(0) - 64)); return x instanceof Date ? iso(x) : x; });
const foto = s => JSON.stringify(s.c.map(r => r.map(x => [x.v, x.n])).map(r => { while (r.length && r[r.length - 1][0] === '' && !r[r.length - 1][1]) r.pop(); return r; }));

// ---------- Proves ----------
const proves = {
  'la primera vegada importa i no toca el llibre'() {
    const w = mon(), a = [foto(w.v), foto(w.c)], C = w.sync();
    assert.deepEqual([foto(w.v), foto(w.c)], a); assert.equal(C.escrits, 0); assert.deepEqual(C.avisos, []);
    const s = w.un(i => i.id === 'mar-1'); assert.equal(s.dades.data, '2027-11-20'); assert.equal(s.dades.import, 200); assert.equal(s.dades.pren, 'Anna'); assert.equal(s.notes, 'nota meua');
    assert.equal(w.llum('mar').length, 3); assert.equal(w.llum('mun').length, 2);
    assert.equal(w.un(i => i.notes === 'Garatge').dades.data, '2026-02-05');
    assert.equal(w.un(i => i.dades.km === 'propera').seccio, 'Tasques');
    assert.equal(w.un(i => i.dades.grup === 'IBI' && i.dades.fitxa === 'mar').dades.any, 2026);
    assert.equal(w.it().filter(i => i.llista === 'vehicles').map(i => i.text).join(), 'Cotxe,Moto');
    assert.equal(w.it().filter(i => i.text === 'Impost de circulació').length, 1);
    assert(!JSON.stringify(w.dades.f.map(foto)).includes('SECRET'));
  },
  'repetir no fa res'() { const w = mon(); w.sync(); const n = foto(w.items), C = w.sync(); assert.equal(C.canvis, 0); assert.equal(C.escrits, 0); assert.equal(foto(w.items), n); },
  'canvi al llibre → app'() {
    const w = mon(); w.sync(); w.c.cel(4, 10).v = 99; w.v.cel(3, 3).v = D('2028-05-10'); const C = w.sync();
    assert(w.llum('mar').some(i => i.dades.import === 99 && i.dades.data === '2026-02-08')); assert.equal(w.un(i => i.text === 'Assegurança' && i.dades.import === 300).dades.data, '2028-05-10'); assert.equal(C.escrits, 0); assert.equal(w.llum('mar').length, 3);
  },
  'canvi a l’app → llibre, només eixa cel·la'() {
    const w = mon(); w.sync(); const i = w.un(x => x.dades.grup === 'Llum' && x.dades.import === 24); i.dades.import = 25; fila(w, i);
    const s = w.un(x => x.text === 'ITV' && x.dades.data === '2026-11-30'); s.dades.data = '2028-11-30'; fila(w, s);
    const C = w.sync(); assert.equal(C.escrits, 2); assert.deepEqual(col(w.c, 'J', 3, 5), [25, 23, 23]); assert.equal(col(w.v, 'E', 6, 6)[0], '2028-11-30'); assert.equal(w.c.cel(5, 10).v, '=20+3'); assert.equal(w.sync().canvis, 0);
  },
  'rebut nou a l’app amb el bloc ple: insereix fila, sumes i notes bé'() {
    const w = mon(); w.sync(); w.posa('n1', 'cases-el', 'Llum', 'Rebuts', { fitxa: 'mar', grup: 'Llum', data: '2026-02-20', import: 1000 }); w.sync();
    assert.deepEqual(col(w.c, 'J', 3, 7), [24, 23, 1000, 23, 1070]); assert.deepEqual(col(w.c, 'I', 3, 6), ['2026-01-08', '2026-02-08', '2026-02-20', '2026-03-08']);
    assert.deepEqual(col(w.c, 'H', 3, 7), [70, 70, 70, '', 210]); assert.equal(w.c.cel(4, 8).n, 'Garatge'); assert.equal(w.c.cel(6, 10).v, '=20+3');
    assert.deepEqual(w.c.m[0], [3, 6, 1]); assert.equal(col(w.c, 'J', 12, 12)[0], 1070 + 110); assert.equal(col(w.c, 'A', 8, 8)[0], 'MUNTANYA (casa + hort)'); assert.equal(w.sync().canvis, 0);
    assert.equal(w.un(i => i.id === 'n1').dades.full, 'Cases26');
  },
  'manteniment nou va per km, abans de «propera»'() {
    const w = mon(); w.sync(); const m = w.un(i => i.text === 'Moto'); w.posa('n2', 'vehicles-el', '=Oli 5/30', 'Historial', { fitxa: m.id, grup: 'Manteniment', km: 900, import: 35 }); w.posa('n3', 'vehicles-el', 'ITV', 'Historial', { fitxa: m.id, data: '2026-12-01' });
    w.sync(); assert.deepEqual(col(w.v, 'H', 6, 9), [500, 900, 'propera', '']); assert.equal(col(w.v, 'I', 7, 7)[0], '=Oli 5/30'); assert.equal(w.sync().canvis, 0); assert.deepEqual(w.v.m[1], [6, 8, 1]);
  },
  'esborrar a cada costat'() {
    const w = mon(); w.sync(); const i = w.un(x => x.dades.grup === 'Llum' && x.dades.import === 24); i.esborrat = 1; fila(w, i); [7, 8].forEach(c => { w.c.cel(4, c).v = ''; }); w.c.cel(4, 8).n = '';
    w.sync(); assert.deepEqual(col(w.c, 'J', 3, 6), [23, 23, '', 46]); assert.equal(w.it().filter(x => x.dades.grup === 'Comunitat' && !x.esborrat).length, 2); assert.equal(w.llum('mar').length, 2); assert.equal(w.sync().canvis, 0);
  },
  'xoc: mana el llibre; esborrat contra canviat: no es perd'() {
    const w = mon(); w.sync(); const a = w.un(x => x.dades.grup === 'Llum' && x.dades.import === 24), b = w.un(x => x.dades.grup === 'Llum' && x.dades.import === 50);
    a.dades.import = 1; fila(w, a); w.c.cel(3, 10).v = 2; b.esborrat = 1; fila(w, b); w.c.cel(7, 10).v = 51; const C = w.sync();
    assert.equal(w.un(x => x.id === a.id).dades.import, 2); assert.equal(w.un(x => x.id === b.id).dades.import, 51); assert(C.log.some(l => /dos llocs/.test(l[1 - 1])));
  },
  'files inserides i reordenades a mà'() {
    const w = mon(); w.sync(); const ids = w.llum('mar').map(i => i.id + i.dades.data).sort(); w.c.insertRowsBefore(4, 1); w.c.cel(4, 9).v = D('2026-01-20'); w.c.cel(4, 10).v = 5;
    const p = w.c.cel(3, 9).v, q = w.c.cel(3, 10).v; w.c.cel(3, 9).v = w.c.cel(5, 9).v; w.c.cel(3, 10).v = w.c.cel(5, 10).v; w.c.cel(5, 9).v = p; w.c.cel(5, 10).v = q;
    w.sync(); const ara = w.llum('mar').map(i => i.id + i.dades.data); assert.equal(ara.length, 4); ids.forEach(x => assert(ara.includes(x)));
  },
  'dos rebuts iguals són dos rebuts'() { const w = mon(); w.sync(); w.c.cel(7, 9).v = D('2026-02-10'); w.c.cel(7, 10).v = 60; w.sync(); assert.equal(w.llum('mun').length, 2); assert.equal(w.sync().canvis, 0); },
  'un altre any no entra i avisa'() { const w = mon(); w.sync(); w.posa('n4', 'cases-el', 'Llum', 'Rebuts', { fitxa: 'mar', grup: 'Llum', data: '2027-01-02', import: 9 }); const C = w.sync(); assert.equal(C.escrits, 0); assert.equal(C.avisos.length, 1); assert.equal(w.un(i => i.id === 'n4').dades.full, undefined); },
  'pestanya de l’any nou'() {
    const w = mon(); w.sync(); const abans = foto(w.c), n = w.llum('mar').length; const c27 = new Full('Cases27', [...CC, ['MAR', 'Anna', D('2027-11-20'), 200], [], ['', 'Acumulat']]); w.llibre.f.push(c27);
    w.posa('n5', 'cases-el', 'Llum', 'Rebuts', { fitxa: 'mar', grup: 'Llum', data: '2027-01-02', import: 9 }); w.sync(); assert.equal(col(c27, 'J', 3, 3)[0], 9); assert.equal(foto(w.c), abans); assert.equal(w.llum('mar').length, n + 1); assert.equal(w.it().filter(i => i.text === 'Assegurança' && i.dades.fitxa === 'mar').length, 1);
  },
  'capçalera canviada o pestanya que falta: no toca res'() { const w = mon(); w.sync(); const n = w.it().length; w.c.cel(2, 9).v = 'Altra'; w.llibre.f = w.llibre.f.filter(f => f !== w.v); const C = w.sync(); assert.equal(C.avisos.length, 2); assert.equal(C.escrits, 0); assert.equal(w.it().filter(i => !i.esborrat).length, n); },
  'bloc que falta o canvia de nom'() {
    const w = mon(); w.sync(); w.v.cel(3, 1).v = 'COTXE NOU'; w.sync(); assert.equal(w.it().filter(i => i.llista === 'vehicles').length, 2); assert.equal(w.sync().canvis, 0);
    w.v.c.splice(5, 2); const C = w.sync(); assert.equal(C.avisos.length, 1); assert(w.it().some(i => i.text === 'Bateria' && !i.esborrat));
  },
  'esborrar una fitxa a l’app no buida el llibre'() { const w = mon(); w.sync(); const a = foto(w.v); w.it().forEach(i => { if (i.text === 'Moto' || (i.dades.fitxa && i.llista === 'vehicles-el')) { i.esborrat = 1; if (i.text === 'Moto') w.moto = i.id; } }); w.it().filter(i => i.id === w.moto || i.dades.fitxa === w.moto).forEach(i => { i.esborrat = 1; fila(w, i); }); w.sync(); assert.equal(foto(w.v), a); },
  'esborrar un venciment a l’app no esborra la cel·la ni torna'() { const w = mon(); w.sync(); const a = foto(w.v), i = w.un(x => x.text === 'ITV' && x.dades.data === '2026-11-30'); i.esborrat = 1; fila(w, i); w.sync(); assert.equal(w.sync().canvis, 0); assert.equal(foto(w.v), a); assert(!w.it().some(x => x.text === 'ITV' && x.dades.data === '2026-11-30' && !x.esborrat)); },
  'vehicle nou a l’app'() {
    const w = mon(); w.sync(); w.posa('bici', 'vehicles', 'Bici', '', {}); w.posa('b1', 'vehicles-el', 'Frens', 'Historial', { fitxa: 'bici', grup: 'Manteniment', km: 10, import: 5 }); w.posa('b2', 'vehicles-el', 'Cadena', 'Historial', { fitxa: 'bici', grup: 'Manteniment', km: 20, import: 6 });
    w.sync(); assert.deepEqual(col(w.v, 'A', 8, 9), ['BICI', '']); assert.deepEqual(col(w.v, 'I', 8, 9), ['Frens', 'Cadena']); assert.equal(w.sync().canvis, 0);
  },
  'el «-» es respecta, i s’hi escriu si es posa una data'() {
    const w = mon(); w.sync(); assert.equal(w.v.cel(6, 6).v, '-'); const m = w.un(i => i.text === 'Moto'); w.posa('im', 'vehicles-el', 'Impost de circulació', 'Venciments', { fitxa: m.id, data: '2027-09-30' }); w.sync(); const i = w.un(x => x.id === 'im'); i.dades.data = '2028-09-30'; fila(w, i); w.sync(); assert.equal(col(w.v, 'F', 6, 6)[0], '2028-09-30');
  }
};
let mal = 0;
for (const [n, f] of Object.entries(proves)) { try { f(); console.log('✓', n); } catch (e) { mal++; console.log('✗', n, '\n   ', e.stack.split('\n').slice(0, 4).join('\n    ')); } }
// Atzar: molts canvis als dos costats; sempre han d'acabar iguals i amb les sumes bé.
let llavor = 7; const rnd = n => (llavor = (llavor * 1103515245 + 12345) % 2147483648) % n;
for (let t = 0; t < 300 && !mal; t++) {
  const w = mon(); w.sync();
  for (let p = 0; p < 6; p++) {
    for (let k = rnd(4); k >= 0; k--) {
      const ll = w.it().filter(i => !i.esborrat && i.dades.grup === 'Llum'), i = ll.length && ll[rnd(ll.length)], o = rnd(5);
      const fi = w.c.c.findIndex(r => r[1] && r[1].v === 'Acumulat'), f = 3 + rnd(fi - 2);
      if (o === 0) w.posa('r' + t + '_' + p + '_' + k, 'cases-el', 'Llum', 'Rebuts', { fitxa: rnd(2) ? 'mar' : 'mun', grup: 'Llum', data: `2026-0${1 + rnd(9)}-1${rnd(10)}`, import: rnd(90) + 1 });
      else if (o === 1 && i) { i.dades.import = rnd(500) + 1; fila(w, i); } else if (o === 2 && i) { i.esborrat = 1; fila(w, i); }
      else if (o === 3) { w.c.cel(f, 9).v = D(`2026-0${1 + rnd(9)}-2${rnd(8)}`); w.c.cel(f, 10).v = rnd(90) + 1; } else { w.c.cel(f, 9).v = ''; w.c.cel(f, 10).v = ''; }
    }
    w.sync();
    const app = w.it().filter(i => !i.esborrat && i.dades.grup === 'Llum').map(i => i.dades.data + '/' + i.dades.import).sort(), ac = [], ful = []; let suma = 0;
    w.c.c.forEach((r, x) => { if (r[1] && r[1].v === 'Acumulat') ac.push(w.c.valor(r[9])); else if (x > 1 && r[8] && r[8].v) { const v = w.c.valor(r[9]); ful.push(iso(r[8].v) + '/' + v); suma += v; } });
    try { assert.deepEqual(app, ful.sort()); assert.equal(ac[0] + ac[1], suma); assert.equal(w.sync().canvis, 0); } catch (e) { mal++; console.log('✗ atzar', t, p, e.message.slice(0, 600)); break; }
  }
}
console.log(mal ? mal + ' errors' : 'Tot bé'); process.exit(mal ? 1 : 0);
