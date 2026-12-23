// FinançasCasal — 04-auth-nav.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.

// ─── LOGIN ────────────────────────────────────────────────────────────────────
// Mapa e-mail -> usuário do app (privado, casal)
const USER_EMAILS = {
  'almeida.paulojr08@gmail.com': 'u1',
  'thay_wosniak@yahoo.com.br': 'u2'
};
function emailToUserKey(email) {
  return USER_EMAILS[(email || '').trim().toLowerCase()] || '';   // '' = não é conta do casal
}

// Conta válida no Firebase mas fora da lista: não entra e não baixa nada.
function recusarConta() {
  sessionStorage.removeItem('fincasal_auth');
  sessionStorage.removeItem('fincasal_logged_user');
  showLoginScreen();
  firebase.auth().signOut().catch(() => {}).then(() => {
    const err = document.getElementById('login-err');
    if (err) { err.textContent = 'Esta conta não tem acesso ao FinançasCasal'; err.style.display = 'block'; err.style.color = '#e11d48'; }
  });
}

function showLoginScreen() {
  const ls = document.getElementById('login-screen');
  if (ls) ls.style.display = 'flex';
}

function checkAuth() {
  // Visibilidade controlada por onAuthStateChanged; mostra login até o Firebase decidir.
  if (!db || !firebase.auth().currentUser) showLoginScreen();
}

function onAuthenticated(user) {
  if (!emailToUserKey(user.email)) { recusarConta(); return; }
  sessionStorage.setItem('fincasal_auth', '1');
  sessionStorage.setItem('fincasal_logged_user', emailToUserKey(user.email));
  const ls = document.getElementById('login-screen');
  if (ls) ls.style.display = 'none';
  const err = document.getElementById('login-err');
  if (err) err.style.display = 'none';
  updateLeiaAquiVisibility();
  if (!paginaAtual()) goto('dashboard');
}

function traduzErroAuth(e) {
  const m = {
    'auth/invalid-email': 'E-mail inválido',
    'auth/weak-password': 'Senha muito curta (mínimo 6 caracteres)',
    'auth/email-already-in-use': 'Este e-mail já tem conta. Use a senha correta',
    'auth/too-many-requests': 'Muitas tentativas. Aguarde alguns minutos.',
    'auth/network-request-failed': 'Sem conexão. Verifique a internet.',
    'auth/operation-not-allowed': 'Login por e-mail/senha não está ativado no Firebase.',
    'auth/invalid-login-credentials': 'E-mail ou senha incorretos'
  };
  return (m[e.code] || e.message || 'Erro ao entrar');
}

async function doLogin() {
  const email = document.getElementById('login-user').value.trim();
  const pass = document.getElementById('login-pass').value;
  const err = document.getElementById('login-err');
  const showErr = (msg, color) => { err.textContent = msg; err.style.display = 'block'; err.style.color = color || '#e11d48'; };

  if (!email || !pass) { showErr('Informe e-mail e senha'); return; }
  if (!email.includes('@')) { showErr('Use seu e-mail completo (ex: nome@dominio.com)'); return; }
  if (!db) { showErr('Sem conexão com o servidor. Tente recarregar.'); return; }

  showErr('Entrando...', '#f59e0b');
  try {
    await firebase.auth().signInWithEmailAndPassword(email, pass);
    // onAuthStateChanged cuida de mostrar o app
  } catch (e) {
    // O Firebase devolve o MESMO erro para "senha errada" e "conta inexistente".
    // As duas contas do casal já existem: aqui nunca se cria conta.
    if (['auth/user-not-found','auth/invalid-credential','auth/invalid-login-credentials'].includes(e.code)) {
      showErr('E-mail ou senha incorretos');
      document.getElementById('login-pass').value = '';
    } else if (e.code === 'auth/wrong-password') {
      showErr('Senha incorreta');
      document.getElementById('login-pass').value = '';
    } else {
      showErr(traduzErroAuth(e));
    }
  }
}

async function esqueciSenha() {
  const email = document.getElementById('login-user').value.trim();
  const err = document.getElementById('login-err');
  const showErr = (msg, color) => { err.textContent = msg; err.style.display = 'block'; err.style.color = color; };
  if (!email || !email.includes('@')) { showErr('Digite seu e-mail acima primeiro', '#f59e0b'); return; }
  try {
    await firebase.auth().sendPasswordResetEmail(email);
    showErr('Link de redefinição enviado para ' + email, '#059669');
  } catch (e) { showErr(traduzErroAuth(e), '#e11d48'); }
}

// Tira os dados do casal deste navegador (memória e cache). No Firebase nada muda.
function limparDadosLocais() {
  _stopFirebaseListener();
  firebaseReady = false;
  _remote = null; _migrateColls.clear(); _colecoesSumidas = []; _redesenharSempre = true; _redesenhoPendente = false;
  _falhaNaoVista = false;
  const b = document.getElementById('nao-salvo-banner'); if (b) b.remove();
  S = estadoVazio();
  _estadoInicial = JSON.stringify(S);
  try { localStorage.removeItem('fincasal_v2'); } catch (e) {}
  selectedTxIds.clear();
  // O conteúdo já desenhado não fica atrás do login, e o próximo login abre no Dashboard
  document.querySelectorAll('section[id^="page-"]').forEach(el => { el.style.display = 'none'; });
  // Nem os valores ficam no HTML escondido
  ['painel-alertas', 'dash-executivo', 'dash-insights', 'dash-confirmar', 'dash-projecao', 'recent-list', 'cc-recent-list', 'hist-cards', 'nova-recentes', 'xp-resumo'].forEach(id => { const el = document.getElementById(id); if (el) el.innerHTML = ''; });
  document.querySelectorAll('section .hv').forEach(el => { if (!el.children.length && /\$/.test(el.textContent)) el.textContent = ''; });
}

let _saindo = false;
async function logout() {
  if (_saindo) return;
  _saindo = true;
  try {
    // Espera a gravação em andamento: sair no meio perderia a alteração
    if (_inflight > 0) toast('Terminando de salvar antes de sair...', 15000);
    for (let i = 0; i < 60 && _inflight > 0; i++) await new Promise(r => setTimeout(r, 250));
    if (_inflight > 0 && !confirm('A última alteração ainda não chegou ao servidor (sem internet?). Sair agora vai perdê-la. Sair mesmo assim?')) return;
    if (db) { try { await firebase.auth().signOut(); } catch (e) { toast('❌ Não foi possível sair. Tente de novo.'); return; } }
    limparDadosLocais();
    // Gravação que ficou presa sem internet: recarrega pra não sobrar nada dela na memória
    if (_inflight > 0) { _inflight = 0; sessionStorage.clear(); location.reload(); return; }
    sessionStorage.removeItem('fincasal_auth');
    sessionStorage.removeItem('fincasal_logged_user');
    document.getElementById('login-user').value = '';
    document.getElementById('login-pass').value = '';
    const err = document.getElementById('login-err'); if (err) err.style.display = 'none';
    showLoginScreen();
    updateLeiaAquiVisibility();
  } finally { _saindo = false; }
}

// ─── MOBILE SIDEBAR ──────────────────────────────────────────────────────────
function toggleSidebar() {
  const sidebar = document.getElementById('app-sidebar');
  const overlay = document.getElementById('sidebar-overlay');
  const isOpen = sidebar.classList.contains('sidebar-open');
  if (isOpen) {
    closeSidebar();
  } else {
    sidebar.classList.add('sidebar-open');
    overlay.style.display = 'block';
  }
}

function closeSidebar() {
  const sidebar = document.getElementById('app-sidebar');
  const overlay = document.getElementById('sidebar-overlay');
  sidebar.classList.remove('sidebar-open');
  overlay.style.display = 'none';
}

// ─── NAVIGATION ───────────────────────────────────────────────────────────────
function goto(page) {
  closeSidebar();
  document.querySelectorAll('[id^="page-"]').forEach(el => el.style.display = 'none');
  const el = document.getElementById('page-' + page);
  if (el) el.style.display = (page === 'chat') ? 'flex' : 'block';

  document.querySelectorAll('.nav-item').forEach(n => { n.classList.remove('nav-active'); n.removeAttribute('aria-current'); });
  const nav = document.querySelector(`.nav-item[data-page="${page}"]`);
  if (nav) nav.setAttribute('aria-current', 'page');
  if (nav) nav.classList.add('nav-active');

  if (page === 'dashboard') renderDashboard();
  if (page === 'historico') { histReady = false; renderHistorico(); }
  if (page === 'graficos')  renderGraficos();
  if (page === 'config')    loadConfig();
  if (page === 'chat')      initChat();
  if (page === 'contas')    renderContas();
  if (page === 'nova')      { setTodayDate(); refreshTitularSelect(); setType(currentType);
    const h = document.getElementById('f-desc-hint'); if (h) h.style.display = 'none';
    setTimeout(() => { const d = document.getElementById('f-descricao'); if (d) d.focus(); }, 50); }
  if (page === 'orcamento')  renderOrcamento();
  if (page === 'vencimentos') renderVencimentos();
  if (page === 'categorias') renderCategorias();
  if (page === 'dividas')    renderDividas();
  if (page === 'investimentos') renderInvestimentos();
  if (page === 'mensagens') renderMensagensPanel();
  if (page === 'leiaaqui') renderLeiaAqui();
}

// ─── HELPERS ──────────────────────────────────────────────────────────────────
const _brlFmt = new Intl.NumberFormat('pt-BR', { style:'currency', currency:'BRL' });   // criar um por chamada deixava a lista lenta
function brl(v) {
  return _brlFmt.format(v||0);
}

function fmtDate(s) {
  if (!s) return '';
  const [y,m,d] = s.split('-');
  return `${d}/${m}/${y}`;
}

function toggleRecorrenteMeses() {
  const checked = document.getElementById('f-recorrente').checked;
  document.getElementById('f-recorrente-meses-row').style.display = checked ? 'block' : 'none';
}

function setTodayDate() {
  document.getElementById('f-data').value = hojeLocal();
}

// O emoji do começo da mensagem vira o ícone do sistema (✅ → certo, ❌ → erro...).
const TOAST_ICONES = { '✅': 'check-circle', '❌': 'alert', '⛔': 'alert', '⚠️': 'alert', '🗑️': 'trash', '📥': 'download', '📤': 'upload', '✨': 'sparkles', '🔄': 'refresh', '💌': 'mensagens' };
function toast(msg, dur=3000) {
  const t = document.getElementById('toast');
  let texto = String(msg), ic = 'info';
  for (const e in TOAST_ICONES) if (texto.startsWith(e) || texto.endsWith(e)) { ic = TOAST_ICONES[e]; texto = texto.replace(e, '').trim(); break; }
  t.innerHTML = `<svg class="ico-sm toast-ico is-${ic}" aria-hidden="true"><use href="#i-${ic}"/></svg><span></span>`;
  t.lastElementChild.textContent = texto;
  if (/\d,\d{2}/.test(texto)) t.lastElementChild.className = 'hv-auto';   // respeita "ocultar valores"
  t.style.display = 'flex';
  t.style.opacity = '1';
  clearTimeout(t._to);
  t._to = setTimeout(() => { t.style.opacity = '0'; setTimeout(()=>t.style.display='none', 300); }, dur);
}

function refreshUserSelects() {
  const { u1, u2 } = S.settings;
  const fu = document.getElementById('fil-usuario');
  if (fu) fu.innerHTML = `<option value="">Todos</option><option value="${escapeHtml(u1)}">${escapeHtml(u1)}</option><option value="${escapeHtml(u2)}">${escapeHtml(u2)}</option>`;
}

function refreshContaSelect(filterType = 'all') {
  const sel = document.getElementById('f-conta');
  if (!sel) return;
  let accounts = S.accounts;
  if (filterType === 'conta')  accounts = accounts.filter(a => a.accountType !== 'cartao');
  if (filterType === 'cartao') accounts = accounts.filter(a => a.accountType === 'cartao');

  // Filtrar por titular selecionado
  const titular = document.getElementById('f-usuario')?.value;
  if (titular) accounts = accounts.filter(a => a.owner === titular);

  if (!accounts.length) {
    const msg = filterType === 'cartao' ? '— Nenhum cartão cadastrado —' : '— Nenhuma conta cadastrada —';
    sel.innerHTML = `<option value="">${msg}</option>`;
    return;
  }
  sel.innerHTML = accounts.map(a => {
    const b = bankOf(a.bank);
    const cur = b.currency === 'USD' ? ' (USD)' : '';
    return `<option value="${a.id}">${escapeHtml(b.name)} — ${escapeHtml(a.label)}${cur}</option>`;
  }).join('');
  onContaChange();
}

function onTitularChange() {
  // Recarregar contas filtradas pelo titular selecionado
  if (currentType === 'despesa') {
    setFormaPgto(formaPgto);
  } else {
    refreshContaSelect('conta');
  }
  if (currentType === 'transferencia') {
    const titular = document.getElementById('f-usuario')?.value;
    const destSel = document.getElementById('f-conta-destino');
    let destAccounts = S.accounts.filter(a => a.accountType === 'conta');
    if (titular) destAccounts = destAccounts.filter(a => a.owner === titular);
    destSel.innerHTML = destAccounts.map(a => `<option value="${a.id}">${escapeHtml(bankOf(a.bank).name)} — ${escapeHtml(a.label)}</option>`).join('');
  }
}

function onContaChange() {
  const sel = document.getElementById('f-conta');
  const acc = S.accounts.find(a => a.id === sel?.value);
  // Update currency prefix
  const isUSD = acc && BANKS[acc.bank]?.currency === 'USD';
  const prefix = document.getElementById('f-currency-prefix');
  if (prefix) prefix.textContent = isUSD ? '$' : 'R$';
  if (typeof refreshFaturaForm === 'function') refreshFaturaForm();
}

function refreshTitularSelect() {
  const { u1, u2 } = S.settings;
  const sel = document.getElementById('f-usuario');
  if (sel) sel.innerHTML = `<option value="${escapeHtml(u1)}">${escapeHtml(u1)}</option><option value="${escapeHtml(u2)}">${escapeHtml(u2)}</option>`;
}

function destroyChart(id) {
  if (charts[id]) { charts[id].destroy(); delete charts[id]; }
}

let formaPgto = 'debito';
