// FinançasCasal — 01-firebase-sync.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.

// ─── FIREBASE INIT ────────────────────────────────────────────────────────────
const firebaseConfig = {
  apiKey: "AIzaSyDzAAKHfTpNq16nzWXdZdJ8c4nRYswOrEw",
  authDomain: "almeida-wosniak-dre.firebaseapp.com",
  databaseURL: "https://almeida-wosniak-dre-default-rtdb.firebaseio.com",
  projectId: "almeida-wosniak-dre",
  storageBucket: "almeida-wosniak-dre.firebasestorage.app",
  messagingSenderId: "486795966461",
  appId: "1:486795966461:web:c7b8363c998b772f738b94"
};
let db = null;
try {
  firebase.initializeApp(firebaseConfig);
  db = firebase.database();
} catch(e) {
  console.warn('Firebase init failed (offline mode):', e);
}

function fbToArray(obj) {
  if (!obj) return [];
  if (Array.isArray(obj)) return obj;
  return Object.values(obj);
}

let firebaseReady = false;
let firebaseAuthReady = false;

// ─── TEMA (claro / escuro) ────────────────────────────────────────────────────
function cssVar(name) { return getComputedStyle(document.documentElement).getPropertyValue(name).trim(); }
function currentTheme() { return document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light'; }
function applyTheme(mode) {                       // mode: 'light' | 'dark' | 'auto'
  try { localStorage.setItem('fincasal_theme', mode); } catch (e) {}
  const dark = mode === 'dark' || (mode === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
  if (dark) document.documentElement.setAttribute('data-theme', 'dark');
  else document.documentElement.removeAttribute('data-theme');
  const meta = document.querySelector('meta[name="theme-color"]');
  if (meta) meta.content = dark ? '#0a1120' : '#0c1a36';
  const lbl = document.getElementById('theme-label');
  const tg = document.getElementById('theme-toggle');
  if (lbl) lbl.textContent = dark ? 'Modo claro' : 'Modo escuro';
  if (tg) tg.querySelector('use').setAttribute('href', dark ? '#i-sun' : '#i-moon');
  if (window.Chart) {                             // canvas não lê CSS vars: ajusta os defaults
    Chart.defaults.color = cssVar('--text-3');
    Chart.defaults.borderColor = cssVar('--chart-grid');
  }
  // re-renderiza a página atual (gráficos precisam redesenhar com as cores novas)
  if (firebaseReady && typeof goto === 'function') redesenharPagina(paginaAtual());
}
function toggleTheme() { applyTheme(currentTheme() === 'dark' ? 'light' : 'dark'); }

// ─── PÁGINA ABERTA ────────────────────────────────────────────────────────────
// O navegador reescreve o style como "display: none" (com espaço), então seletor de atributo
// não serve pra saber qual página está aberta: olha o valor de verdade.
function paginaAtual() {
  const el = [...document.querySelectorAll('section[id^="page-"]')].find(s => s.style.display !== 'none');
  return el ? el.id.replace('page-', '') : '';
}
// Só telas de leitura. Nova, Chat e Config ficam de fora: redesenhar mexeria no que está sendo digitado.
function redesenharPagina(page) {
  if (page === 'dashboard') renderDashboard();
  else if (page === 'historico') renderHistorico(true);   // true = mantém os lançamentos selecionados
  else if (page === 'dividas') renderDividas();
  else if (page === 'investimentos') renderInvestimentos();
  else if (page === 'leiaaqui') renderLeiaAqui();
  else if (page === 'mensagens') renderMensagensPanel();
  else if (page === 'orcamento') renderOrcamento();
  else if (page === 'categorias') renderCategorias();
  else if (page === 'vencimentos') renderVencimentos();
  else if (page === 'contas') renderContas();
  else if (page === 'graficos') renderGraficos();
}
function modalAberto() {
  return [...document.querySelectorAll('div[id$="-modal"]')].some(d => d.style.display !== 'none' && d.querySelector('#modal-backdrop'));
}
function digitandoNaPagina() {
  const a = document.activeElement;
  if (!a || !a.closest || !a.closest('section[id^="page-"]')) return false;
  if (a.isContentEditable || a.tagName === 'TEXTAREA' || a.tagName === 'SELECT') return true;
  return a.tagName === 'INPUT' && !['checkbox', 'radio', 'button', 'submit'].includes(a.type);
}
// Mudança vinda do outro aparelho: redesenha já, ou espera a pessoa terminar de digitar / fechar o modal.
let _redesenhoPendente = false;
function redesenharQuandoDer() {
  if (modalAberto() || digitandoNaPagina()) { _redesenhoPendente = true; return; }
  _redesenhoPendente = false;
  redesenharPagina(paginaAtual());
}
if (typeof document !== 'undefined' && document.addEventListener) {
  ['focusout', 'click', 'keyup'].forEach(ev => document.addEventListener(ev, () => {
    if (_redesenhoPendente) setTimeout(() => { if (_redesenhoPendente && firebaseReady) redesenharQuandoDer(); }, 200);
  }));
}

// ─── AVISO DE ALTERAÇÃO NÃO SALVA ─────────────────────────────────────────────
// Fica na tela até a pessoa fechar. Não reenvia sozinho: quem decide é ela.
let _falhaNaoVista = false;
function mostrarAvisoFixo(texto) {
  let b = document.getElementById('nao-salvo-banner');
  if (!b) {
    b = document.createElement('div');
    b.id = 'nao-salvo-banner';
    b.setAttribute('role', 'alert');
    b.style.cssText = 'position:fixed;left:50%;bottom:20px;transform:translateX(-50%);z-index:9998;width:max-content;max-width:min(560px,calc(100vw - 32px));display:flex;align-items:center;gap:14px;background:#b91c1c;color:#fff;padding:12px 16px;border-radius:10px;font-size:13px;line-height:1.45;font-weight:600;box-shadow:0 8px 24px rgba(0,0,0,.3);';
    const msg = document.createElement('span');
    const ok = document.createElement('button');
    ok.type = 'button'; ok.textContent = 'Entendi';
    ok.style.cssText = 'flex:none;background:rgba(255,255,255,.18);color:#fff;border:1px solid rgba(255,255,255,.45);border-radius:8px;padding:6px 12px;font-weight:700;cursor:pointer;';
    ok.onclick = () => { b.remove(); if (_falhaNaoVista) { _falhaNaoVista = false; if (_inflight === 0) updateSyncStatus('ok'); } };
    b.append(msg, ok);
    document.body.appendChild(b);
  }
  b.firstChild.textContent = texto;
}
function avisarNaoSalvo(motivo) {
  _falhaNaoVista = true;
  mostrarAvisoFixo('A última alteração NÃO foi salva. ' + (motivo || 'O servidor recusou a gravação.') + ' Confira na tela e faça de novo.');
}

// Fechar a aba com gravação a caminho perderia a alteração: o navegador pergunta antes.
if (typeof window !== 'undefined' && window.addEventListener) {
  window.addEventListener('beforeunload', e => { if (_inflight > 0) { e.preventDefault(); e.returnValue = ''; } });
}

function updateSyncStatus(status) {
  const el = document.getElementById('sync-status');
  if (!el) return;
  if (status === 'ok' && _falhaNaoVista) return;   // não dizer "sincronizado" por cima de uma falha não vista
  const icon = (n, color) => `<svg class="ico-sm" style="stroke:${color};fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;width:13px;height:13px;vertical-align:-2px;"><use href="#i-${n}"/></svg>`;
  if (status === 'ok') { el.innerHTML = icon('cloud', '#10b981') + ' sincronizado'; el.title = 'Firebase sincronizado'; el.dataset.state = 'ok'; }
  else if (status === 'error') { el.innerHTML = icon('cloud-off', '#e11d48') + ' erro de sync'; el.title = 'Erro de sincronização'; el.dataset.state = 'error'; console.error('SYNC ERROR from:', new Error().stack); }
  else if (status === 'syncing') { el.innerHTML = icon('refresh', '#f59e0b') + ' salvando'; el.title = 'Sincronizando...'; el.dataset.state = 'syncing'; }
}

// ─── SYNC GRANULAR ────────────────────────────────────────────────────────────
// Cada coleção vive no Firebase como objeto {id: item} (não mais array inteiro).
// save() calcula o que mudou desde o último snapshot recebido (_remote) e manda só
// isso num único update() multi-path. Dois dispositivos editando itens diferentes
// ao mesmo tempo não se sobrescrevem mais.
const ID_COLLECTIONS = ['transactions', 'accounts', 'debts', 'investments', 'deletedIds', 'loveMessages'];
const KEY_FIELDS     = ['settings', 'budget', 'catOrcGroup', 'chatHistory', 'customCats', 'customBanks', 'acertos', 'contasFixas'];
// Mapas gravados campo a campo: cada um mexe numa meta/configuração diferente sem apagar a do outro.
const CAMPOS_POR_ITEM = ['settings', 'budget', 'catOrcGroup', 'acertos'];
let _remote = null;             // último estado conhecido do Firebase (strings estáveis por id)
let _migrateColls = new Set();  // coleções ainda no formato antigo (array) → reescrever a chave inteira 1x
let _inflight = 0;              // escritas em andamento
let _pendingSnapshot = null;    // snapshot que chegou durante uma escrita (processa depois)
let _lastPushFail = 0;          // quando a última escrita falhou (limita retentativa automática)
let _redesenharSempre = true;   // próximo snapshot redesenha a tela mesmo sem mudança
let _lastAutoPush = 0;          // última escrita automática do listener (reparo/migração)

// Normaliza como o Firebase armazena: chaves ordenadas, sem null/undefined/vazios.
// Assim comparar stableStr(local) === stableStr(remoto) não dá falso positivo.
function fbNormalize(v) {
  if (v === null || v === undefined) return undefined;
  if (Array.isArray(v)) {
    const out = v.map(fbNormalize).map(x => x === undefined ? null : x);
    return out.length ? out : undefined;
  }
  if (typeof v === 'object') {
    const out = {};
    Object.keys(v).sort().forEach(k => { const x = fbNormalize(v[k]); if (x !== undefined) out[k] = x; });
    return Object.keys(out).length ? out : undefined;
  }
  return v;
}
function stableStr(v) { const n = fbNormalize(v); return n === undefined ? '' : JSON.stringify(n); }

// Formato antigo = chave do Firebase não bate com o id do item (array posicional 0,1,2...).
function _isLegacyShape(v) {
  if (!v || typeof v !== 'object') return false;
  if (Array.isArray(v)) return v.some((it, i) => it && String(it.id) !== String(i));
  return Object.keys(v).some(k => v[k] && String(v[k].id) !== k);
}

function _snapshotToRemote(fbData) {
  const r = {};
  ID_COLLECTIONS.forEach(c => {
    r[c] = {};
    fbToArray(fbData[c]).forEach(it => { if (it && it.id) r[c][String(it.id)] = stableStr(it); });
  });
  KEY_FIELDS.forEach(k => { r[k] = stableStr(fbData[k]); });
  return r;
}

// O que mudou dentro de um mapa: {chave: valor novo ou null}. null = não dá pra separar, grava inteiro
// (nome com caractere que o Firebase recusa; "/" viraria outro caminho).
function _diffCampo(antesStr, agoraStr) {
  const antes = antesStr ? JSON.parse(antesStr) : {}, agora = agoraStr ? JSON.parse(agoraStr) : {};
  if ([antes, agora].some(o => !o || typeof o !== 'object' || Array.isArray(o))) return null;
  const chaves = [...new Set([...Object.keys(antes), ...Object.keys(agora)])];
  if (chaves.some(c => !c || /[.#$\/\[\]\x00-\x1f\x7f]/.test(c))) return null;
  const dif = {};
  chaves.forEach(c => { if (stableStr(antes[c]) !== stableStr(agora[c])) dif[c] = c in agora ? agora[c] : null; });
  return dif;
}

// Envia pro Firebase SÓ o que mudou em relação a _remote. Se _remote é null (primeiro uso
// ou falha anterior), grava tudo por id de uma vez.
// `automatica` = reparo/limpeza do próprio app (falha não gera aviso pra pessoa).
function pushToFirebase(automatica) {
  if (!db || !firebaseAuthReady || !firebaseReady) return;
  const clean = v => JSON.parse(JSON.stringify(v === undefined ? null : v));
  const full = !_remote;
  const next = full ? {} : _remote;
  const upd = {};
  const migrando = [..._migrateColls];
  const desfazer = [];   // se a gravação falhar, _remote volta a dizer o que o servidor realmente tem
  const trocar = (mapa, chave, valor) => {
    const antes = mapa[chave];
    if (valor === undefined) delete mapa[chave]; else mapa[chave] = valor;
    desfazer.push(() => {
      if (mapa[chave] !== valor) return;             // outra gravação já mexeu nesta chave
      if (antes === undefined) delete mapa[chave]; else mapa[chave] = antes;
    });
  };

  ID_COLLECTIONS.forEach(c => {
    const local = (S[c] || []).filter(it => it && it.id);
    if (full || _migrateColls.has(c) || !next[c]) {
      // Reescreve a chave inteira no formato {id: item}
      const antes = next[c], obj = {}; next[c] = {};
      const novo = next[c];
      desfazer.push(() => { if (next[c] === novo) next[c] = antes; });
      local.forEach(it => { obj[String(it.id)] = clean(it); next[c][String(it.id)] = stableStr(it); });
      upd[c] = obj;
      return;
    }
    const seen = new Set();
    local.forEach(it => {
      const id = String(it.id); seen.add(id);
      const str = stableStr(it);
      if (next[c][id] !== str) { upd[c + '/' + id] = clean(it); trocar(next[c], id, str); }
    });
    Object.keys(next[c]).forEach(id => {
      if (!seen.has(id)) { upd[c + '/' + id] = null; trocar(next[c], id, undefined); }
    });
  });

  KEY_FIELDS.forEach(k => {
    const str = stableStr(S[k]);
    if (!full && next[k] === str) return;
    const dif = !full && CAMPOS_POR_ITEM.includes(k) ? _diffCampo(next[k], str) : null;
    if (dif) Object.keys(dif).forEach(c => { upd[k + '/' + c] = dif[c]; });
    else upd[k] = clean(S[k]);
    trocar(next, k, str);
  });

  _remote = next;
  _migrateColls.clear();
  const nPaths = Object.keys(upd).length;
  if (!nPaths) { updateSyncStatus('ok'); return; }

  updateSyncStatus('syncing');
  _inflight++;
  // update() pode falhar NA HORA (exceção: nome com . / # $ [ ]) ou depois (sem permissão).
  let envio, naHora = false;
  try { envio = db.ref('data').update(upd); } catch (e) { naHora = true; envio = Promise.reject(e); }
  envio.then(() => {
    updateSyncStatus('ok');
  }).catch(e => {
    if (_remote === next) {
      if (full) _remote = null;                      // primeiro uso: continua sem base conhecida
      else { desfazer.reverse().forEach(f => f()); migrando.forEach(c => _migrateColls.add(c)); }
    }
    _lastPushFail = Date.now();
    _redesenharSempre = true;
    console.warn('Firebase save error:', e);
    if (!automatica && typeof avisarNaoSalvo === 'function') avisarNaoSalvo(naHora ? 'Algum nome tem um caractere que o banco de dados não aceita ( . / # $ [ ] ).' : '');
    updateSyncStatus('error');
    // Falha na hora não gera snapshot de volta: busca o estado do servidor, senão o item
    // recusado ficaria na memória e derrubaria também as próximas gravações.
    const ref = naHora && db.ref('data'), gen = _listenerGen;
    if (ref && ref.once) ref.once('value').then(s => { if (gen !== _listenerGen) return; if (_inflight > 0) _pendingSnapshot = s; else _onFirebaseValue(s); }).catch(() => {});
  }).finally(() => {
    _inflight--;
    if (_inflight === 0 && _pendingSnapshot) {
      const snap = _pendingSnapshot; _pendingSnapshot = null;
      _onFirebaseValue(snap);
    }
  });
}

// Merge dois arrays por ID — mantém ambos os lados, prefere o mais recente por updatedAt
// Tombstones impedem que itens deletados ressuscitem
function mergeArrayById(local, remote, tombstones) {
  const tombSet = new Set((tombstones || []).map(t => t.id));
  const merged = new Map();
  for (const item of local) {
    if (item && item.id && !tombSet.has(item.id)) merged.set(item.id, item);
  }
  for (const item of remote) {
    if (!item || !item.id || tombSet.has(item.id)) continue;
    const existing = merged.get(item.id);
    if (!existing) { merged.set(item.id, item); continue; }
    const remoteTime = item.updatedAt || item.at || '';
    const localTime = existing.updatedAt || existing.at || '';
    if (remoteTime > localTime) merged.set(item.id, item);
  }
  return Array.from(merged.values());
}

// Merge dois arrays de tombstones (union por ID)
function mergeTombstones(local, remote) {
  const map = new Map();
  for (const t of (local || [])) { if (t && t.id) map.set(t.id, t); }
  for (const t of (remote || [])) { if (t && t.id && !map.has(t.id)) map.set(t.id, t); }
  return Array.from(map.values());
}

function initFirebaseSync() {
  if (!db) return;

  // Persistir sessão entre reloads (fica logado no dispositivo)
  firebase.auth().setPersistence(firebase.auth.Auth.Persistence.LOCAL).catch(()=>{});

  // Sem login anônimo: os dados só são baixados após login REAL (e-mail/senha).
  firebase.auth().onAuthStateChanged(user => {
    if (user && !user.isAnonymous) {
      if (!emailToUserKey(user.email)) { recusarConta(); return; }   // conta que não é do casal
      if (!firebaseAuthReady) {
        firebaseAuthReady = true;
        _startFirebaseListener();
      }
      onAuthenticated(user);
    } else {
      // Sessão caiu com o app aberto (saiu em outra aba, por exemplo): não deixa dados na tela
      if (firebaseAuthReady) limparDadosLocais();
      firebaseAuthReady = false;
      firebaseReady = false;
      showLoginScreen();
    }
  });
}

let _listenerGen = 0;      // muda a cada login/logout: ouvinte antigo que ainda dispare é ignorado
let _listenerRef = null;
function _stopFirebaseListener() {
  _listenerGen++;
  if (_listenerRef) { try { _listenerRef.off('value'); } catch (e) {} _listenerRef = null; }
  _pendingSnapshot = null;
}
function _startFirebaseListener() {
  _stopFirebaseListener();
  const gen = _listenerGen;
  _listenerRef = db.ref('data');
  _listenerRef.on('value', (snapshot) => {
    if (gen !== _listenerGen) return;
    // Chegou snapshot no meio de uma escrita nossa: guarda o mais recente e processa
    // quando a escrita terminar (antes era descartado → perdia mudança do outro dispositivo)
    if (_inflight > 0) { _pendingSnapshot = snapshot; return; }
    _onFirebaseValue(snapshot);
  }, (error) => {
    if (gen !== _listenerGen) return;
    console.error('Firebase listen error:', error.code, error.message);
    updateSyncStatus('error');
  });
}

// Lançamentos/contas que existiam aqui e vieram AUSENTES do servidor. Não é exclusão normal
// (essa deixa itens ou tombstones): mantém na tela, avisa e não regrava nada por cima.
let _colecoesSumidas = [];
function _dadosReais(c) {   // ignora as contas-padrão criadas pelo próprio app (carimbo de 2020)
  return (S[c] || []).filter(it => it && it.id && !(c === 'accounts' && String(it.updatedAt || '').startsWith('2020-')));
}
// Restaurar backup é a pessoa mandando gravar: aí os itens da coleção sumida voltam pro servidor.
function liberarColecoesSumidas() {
  if (!_remote) return;
  _colecoesSumidas.forEach(c => { _remote[c] = ID_COLLECTIONS.includes(c) ? {} : ''; });
  _colecoesSumidas = [];
}

function avisarColecoesSumidas() {
  mostrarAvisoFixo('Os lançamentos ou contas não vieram do servidor. O que está na tela é a cópia deste aparelho. Exporte um backup em Configurações antes de mexer em qualquer coisa.');
}

function _onFirebaseValue(snapshot) {
    const fbData = snapshot.val();
    const remotoAntes = firebaseReady && _remote ? JSON.stringify(_remote) : null;

    // Firebase vazio — primeiro uso. Marcar como pronto e enviar dados locais.
    // Se aqui HÁ dados de verdade, banco vazio é problema, não primeiro uso: não regrava.
    if (!fbData) {
      firebaseReady = true;
      if (_dadosReais('transactions').length || _dadosReais('accounts').length) {
        _colecoesSumidas = [...ID_COLLECTIONS, ...KEY_FIELDS];
        _remote = _snapshotToRemote(S);
        avisarColecoesSumidas();
        return;
      }
      _remote = null;
      save();
      return;
    }

    // Coleções ainda no formato antigo (array) serão reescritas 1x como {id: item}
    ID_COLLECTIONS.forEach(c => { if (_isLegacyShape(fbData[c])) _migrateColls.add(c); });
    if (_migrateColls.size) console.log('[sync] migrando para formato por id:', [..._migrateColls].join(', '));
    _remote = _snapshotToRemote(fbData);
    // Se o banco tinha vindo TODO vazio, as outras coleções também seguem protegidas.
    const vigiadas = _colecoesSumidas.length > 2 ? _colecoesSumidas : ['transactions', 'accounts'];
    // Continua protegida enquanto voltar com bem menos do que há aqui: um lançamento novo (deste ou do
    // outro aparelho) recria a chave com 1 item, e aceitar isso apagaria a última cópia completa.
    const poucos = c => _colecoesSumidas.includes(c) && ID_COLLECTIONS.includes(c)
      && fbToArray(fbData[c]).length < (S[c] || []).length / 2;
    const sumidas = vigiadas.filter(c => stableStr(S[c]) && (!fbData[c] || poucos(c)));
    sumidas.forEach(c => { _remote[c] = _snapshotToRemote({ [c]: S[c] })[c]; });
    const avisar = sumidas.some(c => ID_COLLECTIONS.includes(c) && _dadosReais(c).length && !_colecoesSumidas.includes(c));
    const manter = c => sumidas.includes(c);
    _colecoesSumidas = sumidas;
    if (avisar) avisarColecoesSumidas();

    // ── FIREBASE É A FONTE DA VERDADE ──
    // Substituir estado local com dados do Firebase (sem merge)
    const tombSet = new Set((fbToArray(fbData.deletedIds) || []).map(t => t.id));

    if (fbData.transactions && !manter('transactions')) S.transactions = fbToArray(fbData.transactions).filter(t => t && t.id && !tombSet.has(t.id));
    if (fbData.accounts && !manter('accounts')) S.accounts     = fbToArray(fbData.accounts).filter(a => a && a.id && !tombSet.has(a.id));
    // Ausente = vazia (o Firebase não guarda coleção vazia). Manter a lista antiga fazia o
    // último item apagado no outro aparelho voltar na gravação seguinte.
    if (!manter('debts')) S.debts        = fbToArray(fbData.debts).filter(d => d && d.id && !tombSet.has(d.id));
    if (!manter('investments')) S.investments  = fbToArray(fbData.investments).filter(i => i && i.id && !tombSet.has(i.id));
    if (!manter('deletedIds')) S.deletedIds   = fbToArray(fbData.deletedIds);
    if (fbData.settings)     S.settings     = { ...S.settings, ...fbData.settings };
    if (!manter('budget')) S.budget       = fbData.budget || {};
    if (!manter('catOrcGroup')) S.catOrcGroup  = fbData.catOrcGroup || {};
    if (!manter('chatHistory')) S.chatHistory  = fbToArray(fbData.chatHistory);
    if (fbData.customCats)   S.customCats   = normalizeCustomCats(fbData.customCats);
    if (!manter('acertos')) S.acertos      = fbData.acertos || {};
    if (!manter('contasFixas')) S.contasFixas  = fbToArray(fbData.contasFixas);
    if (fbData.customBanks)  { S.customBanks = fbData.customBanks; Object.assign(BANKS, S.customBanks); }
    if (!manter('loveMessages')) S.loveMessages = fbToArray(fbData.loveMessages).filter(m => m && (!m.id || !tombSet.has(m.id)));

    // ── REPAROS (rodam SEMPRE, sem flags one-time) ──
    let needsRepair = false;

    // 1. Contas/cartões sem titular
    if (S.settings.u1) {
      S.accounts.forEach(a => {
        if (!a.owner) {
          const thayseCards = ['bradesco', 'mercado_pago', 'itau'];
          a.owner = thayseCards.includes(a.bank) ? S.settings.u2 : S.settings.u1;
          a.updatedAt = new Date().toISOString();
          needsRepair = true;
        }
      });
    }

    // 2. Categorias customizadas — garantir que nunca fiquem faltando
    if (!S.customCats) S.customCats = JSON.parse(JSON.stringify(DEFAULT_CATS));
    // Firebase ainda sem despesaOrder → grava 1x (idempotente: depois disso ela vem no snapshot)
    if (!(fbData.customCats && Array.isArray(fbData.customCats.despesaOrder))) { normalizeCustomCats(S.customCats); needsRepair = true; }
    const desp = S.customCats.despesa;
    if (desp) {
      // 'Presentes' saiu em 2026-09-28: virou Diversos › Presentes (não recriar a categoria)
      const required = { 'Diversos': [], 'Servicos': [], 'Pedro': ['Festa de Aniversário'], 'Taxas': ['Pgto Fatura'] };
      for (const [cat, subs] of Object.entries(required)) {
        // Firebase não armazena array vazio: categoria sem subcategoria SEMPRE chega ausente.
        // Só marca reparo quando há subcategorias a gravar (senão vira escrita infinita).
        if (!desp[cat]) { desp[cat] = subs.slice(); if (subs.length) needsRepair = true; }
      }
      if (desp['Saúde'] && !desp['Saúde'].includes('Cuidados Pessoais')) {
        desp['Saúde'].push('Cuidados Pessoais'); needsRepair = true;
      }
    }

    // 3. Parcelas do formulário com a data da compra repetida em todas (bug antigo:
    //    histórico/dashboard empilhavam as N parcelas no mês da compra).
    //    Assinatura exata do bug (as duas condições juntas):
    //      a) outra parcela da MESMA compra tem a MESMA data;
    //      b) faturaRef está (NN-1) meses à frente do que a data daria.
    //    Só mexe em `date` (faturaRef intacto → faturas não mudam). Idempotente: depois de
    //    corrigidas, as parcelas ficam em meses diferentes e nunca mais casam com (a).
    let txRepaired = 0;
    const parcNum = t => {
      if (!(t.parcelaTotal > 1) || !t.faturaRef || !t.date) return 0;
      const mp = /^(\d+)\/(\d+)$/.exec(t.parcela || '');
      return mp ? parseInt(mp[1]) : 0;
    };
    const grupoKey = t => [t.accountId, t.parcelaTotal, (t.desc || '').replace(/\s*\(\d+\/\d+\)\s*$/, ''), t.date].join('|');
    const numsPorGrupo = {};
    S.transactions.forEach(t => {
      const nn = parcNum(t);
      if (nn) (numsPorGrupo[grupoKey(t)] = numsPorGrupo[grupoKey(t)] || new Set()).add(nn);
    });
    const alvos = S.transactions.filter(t => {
      const nn = parcNum(t);
      if (nn < 2 || numsPorGrupo[grupoKey(t)].size < 2) return false;
      const card = S.accounts.find(a => a.id === t.accountId);
      const fechaDia = card ? parseInt(card.fecha) || 1 : 1;
      const [y, m, d] = t.date.split('-').map(Number);
      const ymData = y * 12 + (m - 1) + (d > fechaDia ? 1 : 0);
      const [fy, fm] = t.faturaRef.split('-').map(Number);
      return (fy * 12 + (fm - 1)) - ymData === nn - 1;
    });
    alvos.forEach(t => {
      t.date = addMesesData(t.date, parcNum(t) - 1);
      t.updatedAt = new Date().toISOString();
      txRepaired++;
    });
    if (txRepaired) console.log(`[reparo] ${txRepaired} parcela(s) com data corrigida`);

    // 4. Tombstones com mais de 30 dias saem do Firebase (antes só limpava o localStorage)
    const cutoff = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000).toISOString();
    const nTombs = S.deletedIds.length;
    S.deletedIds = S.deletedIds.filter(t => t && t.deletedAt > cutoff);
    const tombsRemoved = nTombs - S.deletedIds.length;

    // Marcar Firebase como carregado ANTES de cachear e renderizar
    firebaseReady = true;

    // Reparos / migração / limpeza vão pro Firebase numa única escrita (só o que mudou).
    // Limites: 1 min após falha (ex.: sem permissão) e no máximo 1 escrita automática a cada
    // 10 s — evita ping-pong com outro dispositivo rodando versão antiga do app (que regrava
    // arrays) e loop de escrita falha → snapshot → escrita falha. Saves do usuário não passam
    // por aqui e não têm limite.
    const now = Date.now();
    const autoPushOk = now - _lastPushFail > 60000 && now - _lastAutoPush > 10000;
    if ((needsRepair || txRepaired || tombsRemoved || _migrateColls.size) && autoPushOk) {
      _lastAutoPush = now;
      pushToFirebase(true);
    }

    // Cachear no localStorage (backup offline)
    gravarCache();

    // Update header
    document.getElementById('header-users').textContent = `${S.settings.u1} & ${S.settings.u2}`;

    // Re-render só se logado
    if (sessionStorage.getItem('fincasal_auth')) {
      // Eco da própria gravação não muda nada na tela: só redesenha se veio novidade.
      const mudou = _redesenharSempre || remotoAntes !== JSON.stringify(_remote);
      _redesenharSempre = false;
      if (typeof onDadosAtualizados === 'function') onDadosAtualizados();
      if (mudou || paginaAtual() === 'dashboard') redesenharQuandoDer();
      updateLeiaAquiVisibility();
    }

    updateSyncStatus('ok');
}
