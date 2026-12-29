// Clau pròpia de Virtudes: què rep i què pot canviar. Executa Code.gs i Privat.gs amb un Google de mentida.
// node proves/convidats.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert'), path = require('path');
const { inspect } = require('util');

function full() {
  const files = [];
  return { files, getLastRow: () => files.length, setFrozenRows() {}, setName() {}, deleteRow(n) { files.splice(n - 1, 1); },
    getRange: (f, c, n, m) => ({ setNumberFormat() {}, setValue(v) { files[f - 1][c - 1] = String(v).replace(/^'/, ''); }, getValues: () => Array.from({ length: n }, (_, i) => Array.from({ length: m }, (_, j) => (files[f - 1 + i] || [])[c - 1 + j] ?? '')),
      setValues(v) { v.forEach((r, i) => { const d = files[f - 1 + i] = files[f - 1 + i] || []; r.forEach((x, j) => { assert(!(typeof x === 'string' && /^[=+]/.test(x)), 'fórmula: ' + x); d[c - 1 + j] = typeof x === 'string' && x[0] === "'" ? x.slice(1) : x; }); }); return { setFontWeight() {} }; } }) };
}
function carrega(fitxer, canvia) {
  const props = { CLAU: 'general' }, items = full(), creats = []; let n = 0; items.files.push(['id']);
  // La carpeta de la renda i el lector de fotos.
  const fotos = {}, carpetes = {}, it = a => ({ hasNext: () => a.length > 0, next: () => a.shift() });
  const carpeta = nom => carpetes[nom] = { nom, fs: [], subs: [], isTrashed: () => false, getUrl: () => 'https://drive.google.com/' + nom, getFoldersByName: x => it(carpetes[nom].subs.filter(s => s.nom === x)), createFolder: x => { const s = carpeta(x); carpetes[nom].subs.push(s); return s; },
    createFile(b) { const id = 'tiquet' + String(++n).padStart(25, '0'), f = { nom: b.nom, getSize: () => b.bytes.length, getUrl: () => 'https://drive.google.com/file/d/' + id }; fotos[id] = f; carpetes[nom].fs.push(f); return f; } };
  const temporals = [];
  const ctx = { Date, JSON, DriveApp: { getFolderById: x => carpetes[x] || carpeta(x), getFileById: x => fotos[x] }, DocumentApp: { openById: () => ({ getBody: () => ({ getText: () => 'BAR PEPE\n28/12/2026\nTOTAL 9,30' }) }) },
    Drive: { Files: { create: () => { temporals.push(1); return { id: 'doc' }; }, remove: () => temporals.pop() } }, Logger: { log() {} }, PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }), getUserLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Utilities: { base64Decode: x => Buffer.from(x, 'base64'), newBlob: (bytes, tipus, nom) => ({ nom, bytes, getBytes: () => bytes, setName(x) { this.nom = x; } }), getUuid: () => 'uuid-' + (++n) + '-' + 'x'.repeat(20), parseDate: d => new Date(d + 'T12:00'), formatDate: d => d.toISOString().slice(0, 10) }, Session: { getScriptTimeZone: () => 'Europe/Madrid' },
    ContentService: { MimeType: {}, createTextOutput: t => ({ t, setMimeType() { return this; } }) },
    SpreadsheetApp: { flush() {}, getActive: () => ({ getSheetByName: () => items, insertSheet: () => items }),
      create(nom) { const sh = full(), b = { nom, getId: () => nom, getUrl: () => 'https://docs.google.com/x', setSpreadsheetTimeZone() {}, getSpreadsheetTimeZone: () => 'Europe/Madrid', fulls: { Despeses: sh }, getSheets: () => Object.values(b.fulls), getSheetByName: x => b.fulls[x] || null, insertSheet: x => { const s = full(); s.getParent = () => b; return b.fulls[x] = s; }, sh }; sh.getParent = () => b; creats.push(b); return b; },
      openById: id => creats.find(b => b.nom === id) || { getSpreadsheetTimeZone: () => 'Europe/Madrid', getSheetByName: p => ({ getDataRange: () => ({ getValues: () => [[p, 1]] }) }) } } };
  vm.createContext(ctx); vm.runInContext(canvia(fs.readFileSync(path.join(__dirname, '../apps-script', fitxer), 'utf8')), ctx);
  return { ctx, props, items, creats, carpetes, temporals, post: cos => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(cos) } }).t) };
}
let t = 1; const it = (id, llista, dades, mes) => Object.assign({ id, llista, text: id, dades: dades || {}, actualitzat: ++t }, mes);

// ---------- Script principal ----------
const A = carrega('Code.gs', x => x), ids = r => r.items.map(i => i.id).sort().join();
const vic = (changes, since) => A.post({ key: 'general', since: since || 0, changes });
vic([it('t1', 'tasques'), it('t2', 'tasques', { amb: ['virtudes'] }), it('t3', 'tasques-vero', { amb: ['vic'] }), it('v1', 'tasques-virtudes'), it('c1', 'converses-vero', { amb: ['vic', 'virtudes'] }), it('p1', 'poblet'), it('f1', 'fonteta'),
  it('d1', 'despeses'), it('r1', 'regals'), it('ll', 'llistes', { grup: 'tasques', lid: 'lx' }), it('vista-Cases26', '_vista', { sec: 'cases', url: 'https://docs.google.com/x' }), it('vista-Cases26~2', '_vista', { sec: 'cases', part: 2 }), it('vista-X', '_vista', { sec: 'altra' }), it('o1', '_ordres', { tab: 'Cases26' })]);
assert.equal(A.post({ key: 'mala' }).error, 'clau');
assert.equal(A.post({ since: 0 }).error, 'clau');
assert.equal(A.post({ key: 'general', accio: 'convida', qui: 'vero' }).error, 'convidat');
const clau = A.post({ key: 'general', accio: 'convida', qui: 'virtudes' }).clau;
assert(clau.length >= 32 && clau === A.post({ key: 'general', accio: 'convida', qui: 'virtudes' }).clau);
assert.equal(A.post({ key: clau, accio: 'convida', qui: 'virtudes' }).error, 'convidat');
const vir = (changes, since) => A.post({ key: clau, since: since || 0, changes });
const r1 = vir([]);
assert.equal(ids(r1), 'c1,f1,t2,v1,vista-Cases26,vista-Cases26~2'); assert.equal(r1.qui, 'virtudes'); assert.equal(vic([]).qui, '');
assert(!inspect(r1).includes('docs.google.com')); assert.equal(vic([]).items.find(i => i.id === 'vista-Cases26').dades.url, 'https://docs.google.com/x');
// Només canvia el que és seu; ni el que li compartixen, ni les fulles, ni pot endur-se'n res dels altres.
const abans = JSON.stringify(vic([]).items.filter(i => i.id !== 'v1' && i.id !== 'f1'));
vir([it('t2', 'tasques', { amb: ['virtudes'] }, { text: 'X' }), it('t2', 'tasques-virtudes', {}, { text: 'X' }), it('t1', 'fonteta', {}, { text: 'X' }), it('p1', 'poblet', {}, { esborrat: 1 }), it('vista-Cases26', '_vista', { sec: 'cases' }, { text: 'X' }),
  it('o2', '_ordres', { tab: 'Cases26' }), it('n1', 'tasques', { amb: ['virtudes'] }), it('d2', 'despeses'), it('v1', 'tasques-virtudes', { amb: ['vic'] }, { text: '=A1' }), it('f1', 'fonteta', {}, { estat: 1 }), it('v2', 'converses-virtudes', {}, { text: '+34' })]);
const ara = vic([]).items;
assert.equal(JSON.stringify(ara.filter(i => !['v1', 'f1', 'v2'].includes(i.id))), abans);
assert.equal(ara.find(i => i.id === 'v1').text, '=A1'); assert.equal(ara.find(i => i.id === 'v2').text, '+34'); assert.equal(ara.find(i => i.id === 'f1').estat, 1);
// Si li deixen de compartir una tasca, li arriba esborrada i sense contingut; de les altres, res.
const des = Date.now() - 1; while (Date.now() <= des + 1);
vic([it('t2', 'tasques', { amb: [] }, { text: 'secret' }), it('p1', 'poblet', {}, { text: 'secret' })]);
const r2 = vir([], des + 1); assert(r2.items.some(i => i.id === 't2' && i.esborrat === 1)); assert(!JSON.stringify(r2).includes('secret') && !JSON.stringify(r2).includes('p1'));

// ---------- Script privat ----------
const B = carrega('Privat.gs', x => x.replace('var FULLS = [];', "var FULLS = [{ clau: 'mora', nom: 'Mora', llibre: 'L', pestanya: 'Mora' }, { clau: 'cb', nom: 'CB', llibre: 'L', pestanya: 'CB' }, { clau: 'altre', nom: 'Altre', llibre: 'L', pestanya: 'Altre' }];")
  .replace('var CONVIDATS = {};', "var CONVIDATS = { virtudes: { nom: 'Virtudes', fulls: ['mora', 'cb'], renda: true, foto: true }, vero: { nom: 'Vero', fulls: ['mora'] } };").replace("var RENDA = '';", "var RENDA = 'renda';"));
const k2 = B.post({ key: 'general', accio: 'convida', qui: 'virtudes' }).clau, fa = cos => B.post(Object.assign({ key: k2 }, cos));
assert.deepEqual(fa({}).grups, []); assert.deepEqual(fa({}).fulls.map(f => f.clau), ['mora', 'cb']);
assert.equal(fa({ accio: 'full', clau: 'mora' }).files[0][0], 'Mora'); assert.equal(fa({ accio: 'full', clau: 'altre' }).ok, false);
for (const accio of ['guarda', 'convida', 'qualsevol']) assert.equal(fa({ accio, qui: 'virtudes' }).error, 'permis');
assert.deepEqual([fa({}).renda, fa({}).lector], [true, true]);
// Vero: només Mora, mai CB ni els documents.
const k3 = B.post({ key: 'general', accio: 'convida', qui: 'vero' }).clau, ve = cos => B.post(Object.assign({ key: k3 }, cos));
assert(k3 && k3 !== k2); assert.deepEqual(ve({}).fulls.map(f => f.clau), ['mora']); assert.deepEqual(ve({}).grups, []);
assert.equal(ve({ accio: 'full', clau: 'mora' }).files[0][0], 'Mora'); assert.equal(ve({ accio: 'full', clau: 'cb' }).ok, false);
for (const accio of ['llig', 'guarda', 'convida']) assert.equal(ve({ accio, qui: 'vero' }).error, 'permis');
const d = id => ({ id, data: '2026-12-26', import: 5, text: id });
B.post({ key: 'general', accio: 'despeses', canvis: [d('devicvic')] });
const seues = fa({ accio: 'despeses', canvis: [d('devirtudes')] });
assert.deepEqual(seues.despeses.map(x => x.id), ['devirtudes']); assert.equal(seues.url, '');
assert.deepEqual(B.post({ key: 'general', accio: 'despeses' }).despeses.map(x => x.id), ['devicvic']);
assert.deepEqual(B.creats.map(b => b.nom), ['Despeses personals (DomesTIC)', 'Despeses personals de Virtudes (DomesTIC)']);
assert.equal(B.post({ key: 'mala' }).error, 'clau');
// Renda: els tiquets de Virtudes van a la carpeta de l'amo amb el seu nom. Ella només rep els seus, sense enllaços; Vero, res.
const foto = n => ({ tipus: 'image/jpeg', dades: Buffer.alloc(n, 1).toString('base64') }), marca = (id, text) => ({ id, data: '2026-12-26', import: 5, text });
B.post({ key: 'general', accio: 'renda', marca: marca('devicvic', 'Secret de Víc'), foto: foto(3) });
const sv = fa({ accio: 'renda', marca: marca('devirtudes', 'Gafes'), foto: foto(4) });
assert.deepEqual(sv.renda.map(x => [x.id, x.tiquets]), [['devirtudes', ['guardat']]]); assert(!/google|Secret/.test(JSON.stringify(sv))); assert.deepEqual(sv.altres, []);
assert.equal(fa({ accio: 'renda', lleva: 'devicvic' }).renda.length, 1);
assert.deepEqual(B.carpetes['Factures 2026'].fs.map(f => f.nom), ['2026-12-26 Secret de Víc 5€.jpg', '2026-12-26 Virtudes - Gafes 5€.jpg']);
const rv = B.post({ key: 'general', accio: 'renda' }); assert.deepEqual(rv.renda.map(x => x.id), ['devicvic']);
assert.deepEqual(rv.altres.map(g => [g.nom, g.renda.map(x => x.text)]), [['Virtudes', ['Gafes']]]); assert(/drive\.google/.test(rv.altres[0].renda[0].tiquets[0]));
assert.equal(ve({ accio: 'renda' }).renda, false); assert.deepEqual([ve({}).renda, ve({}).lector], [false, false]);
assert(/TOTAL/.test(fa(Object.assign({ accio: 'llig' }, foto(3))).text)); assert.equal(B.temporals.length, 0);
// «Fet» en un missatge de Mora: només l'amo, només eixa casella, i res si la reserva no és clara.
const mora = [['Data entrada', 'Data eixida', 'Missatge', 'Núm. reserva', 'Revisar'], [new Date('2099-01-01T12:00'), new Date('2099-01-03T12:00'), 'NO', 55, 'Nova'], [new Date('2099-01-08T12:00'), new Date('2099-01-09T12:00'), '', '', ''], [new Date('2099-02-01T12:00'), new Date('2099-02-03T12:00'), 'NO', 7], [new Date('2099-02-01T12:00'), new Date('2099-02-03T12:00'), 'NO', 7]], escrits = [];
B.ctx.SpreadsheetApp.openById = () => ({ getSpreadsheetTimeZone: () => 'Europe/Madrid', getSheetByName: () => ({ getDataRange: () => ({ getValues: () => mora }), getRange: (f, c) => ({ setValue: v => { escrits.push([f, c, v]); mora[f - 1][c - 1] = v; } }) }) });
const fet = (key, num, ent, eix) => B.post({ key, accio: 'missatge', num, ent, eix }), ok = { ok: true, escrit: true };
for (const k of [k2, k3]) assert.equal(fet(k, 55, '2099-01-01', '2099-01-03').error, 'permis');
assert.equal(fet('general', 7, '2099-02-01', '2099-02-03').error, 'reserva'); assert.equal(fet('general', 55, '2099-01-01', '2099-01-04').error, 'reserva'); assert.equal(fet('general').error, 'reserva');
assert.deepEqual(escrits, []);
assert.deepEqual(fet('general', 55, '2099-01-01', '2099-01-03'), ok); assert.deepEqual(fet('general', 55, '2099-01-01', '2099-01-03'), ok); assert.deepEqual(fet('general', '', '2099-01-08', '2099-01-09'), ok);
assert.deepEqual(escrits, [[2, 3, 'Sí'], [3, 3, 'Sí']]); escrits.length = 0;
const crida = (key, num, ent, eix) => B.post({ key, accio: 'cridat', num, ent, eix });
for (const k of [k2, k3]) assert.equal(crida(k, 55, '2099-01-01', '2099-01-03').error, 'permis');
for (let i = 0; i < 2; i++) { assert.deepEqual(crida('general', 55, '2099-01-01', '2099-01-03'), ok); assert.deepEqual(crida('general', '', '2099-01-08', '2099-01-09'), ok); }
assert.deepEqual(escrits, [[2, 5, 'Nova · cridat'], [3, 5, 'cridat']]);
console.log('Tot bé');
