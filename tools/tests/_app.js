// Carrega os módulos reais 01–12c num escopo só, com DOM, Firebase e relógio falsos. Usado pelos testes de correção.
process.env.TZ = 'America/Sao_Paulo';
const fs = require('fs'), path = require('path');
const JS = path.resolve(__dirname, '..', '..', 'js');

module.exports = function abrirApp() {
  const rel = { agora: new Date(2026, 11, 20, 12).getTime() };
  class DataFixa extends Date { constructor(...a) { if (a.length) super(...a); else super(rel.agora); } static now() { return rel.agora++; } }
  const els = {};
  const novo = id => {
    const e = { id, value: '', checked: false, textContent: '', innerHTML: '', style: { display: 'none' }, dataset: {}, options: [], className: '', files: [],
      classList: { add() {}, remove() {}, toggle() {}, contains: () => false }, appendChild(o) { e.options.push(o); }, append(...f) { e.firstChild = f[0]; }, remove() { delete els[id]; },
      setAttribute() {}, removeAttribute() {}, addEventListener() {}, focus() {}, select() {}, click() {}, querySelector: () => novo('x'), querySelectorAll: () => [], closest: () => novo('x'), parentElement: null };
    e.parentElement = { style: {}, parentElement: { style: {} } };
    return e;
  };
  const registrar = e => { if (e.id) els[e.id] = e; };
  const documento = { getElementById: id => id === 'nao-salvo-banner' ? els[id] || null : (els[id] = els[id] || novo(id)), querySelector: () => null, querySelectorAll: () => [], createElement: () => novo(''), body: { appendChild: registrar }, addEventListener() {},
    documentElement: novo('html'), activeElement: null };
  const cache = {}; const eventos = {};
  const fb = { escritas: [], modo: 'ok', servidor: null };   // modo: ok | recusa | excecao
  const ref = () => ({ on() {}, off() {}, once: async () => ({ val: () => fb.servidor }),
    update: upd => { if (fb.modo === 'excecao') throw new Error('invalid key'); if (fb.modo === 'recusa') return Promise.reject(new Error('PERMISSION_DENIED')); fb.escritas.push(JSON.parse(JSON.stringify(upd))); return Promise.resolve(); } });
  const auth = () => ({ currentUser: null, signOut: async () => {}, onAuthStateChanged() {}, setPersistence: async () => {} });
  const falsos = { Date: DataFixa, console: { log() {}, warn() {}, error() {} }, document: documento, window: { addEventListener: (n, f) => { eventos[n] = f; } }, navigator: {}, matchMedia: () => ({ matches: false }),
    setTimeout: (f, ms) => (ms > 1000 ? 0 : setTimeout(f, 0)), clearTimeout() {}, setInterval() {}, getComputedStyle: () => ({ getPropertyValue: () => '' }), confirm: () => true, prompt: () => null, URL: { createObjectURL: () => '', revokeObjectURL() {} },
    localStorage: { getItem: k => cache[k] || null, setItem: (k, v) => { if (fb.semCache) throw new Error('quota'); cache[k] = v; }, removeItem: k => { delete cache[k]; } }, sessionStorage: { getItem: () => null, setItem() {}, removeItem() {}, clear() {} },
    firebase: { initializeApp() {}, database: () => ({ ref }), auth }, FileReader: class { readAsText(f) { this.onload({ target: { result: f } }); } } };
  const fonte = fs.readdirSync(JS).filter(f => f.endsWith('.js') && f < '12d').sort().map(f => fs.readFileSync(path.join(JS, f), 'utf8')).join('\n');
  const run = new Function(...Object.keys(falsos), fonte + '\n;return __c => eval(__c);')(...Object.values(falsos));
  const el = id => documento.getElementById(id);
  const toasts = [];
  run('__t => { toast = __t; renderHistorico = renderDashboard = renderContas = goto = () => {}; }')(m => toasts.push(m));
  const estado = o => run('__s => { S = { ...estadoVazio(), ...__s }; }')({ settings: { u1: 'Ana', u2: 'Bia', usdRate: 5 }, ...o });
  const conectar = dados => { fb.servidor = dados; run('firebaseAuthReady = true'); run('__s => _onFirebaseValue(__s)')({ val: () => JSON.parse(JSON.stringify(dados)) }); };
  return { run, el, els, fb, rel, cache, toasts, eventos, estado, conectar, S: () => run('S'), espera: () => new Promise(r => setTimeout(r, 15)) };
};
module.exports.placar = nome => {
  let falhas = 0;
  const check = (n, ok, info) => { if (ok) console.log('  ok  ', n); else { falhas++; console.log('  FAIL', n, info !== undefined ? JSON.stringify(info).slice(0, 500) : ''); } };
  return { check, fim: () => { console.log(falhas ? `\n${falhas} FALHA(S)` : `\n${nome} OK`); process.exit(falhas ? 1 : 0); } };
};
