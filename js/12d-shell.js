// FinançasCasal — 12d-shell.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.
// Casca do sistema: topbar, sidebar recolhível, painel de alertas, menu do usuário, resumo executivo,
// ocultar valores em todas as telas e padrão visual dos gráficos. SÓ LEITURA de S.

// ─── TRILHA E EVENTOS DE PÁGINA ───────────────────────────────────────────────
const PAGINAS = {
  dashboard: ['Visão geral', 'Dashboard'], contas: ['Visão geral', 'Contas e cartões'],
  nova: ['Operação', 'Nova transação'], historico: ['Operação', 'Histórico'],
  vencimentos: ['Operação', 'Vencimentos'], categorias: ['Operação', 'Categorias'],
  orcamento: ['Planejamento', 'Orçamento'], dividas: ['Planejamento', 'Dívidas'], investimentos: ['Planejamento', 'Investimentos'],
  graficos: ['Análise', 'Gráficos'], chat: ['Análise', 'Assistente IA'],
  config: ['Sistema', 'Configurações'], mensagens: ['Sistema', 'Mensagens'], leiaaqui: ['Sistema', 'Leia aqui']
};
let shellPagina = null;

function icone(nome, cls = 'ico-sm') { return `<svg class="${cls}"><use href="#i-${nome}"/></svg>`; }

function atualizarTopbar(page) {
  const [grupo, titulo] = PAGINAS[page] || ['', page];
  document.getElementById('tb-grupo').textContent = grupo;
  document.getElementById('tb-titulo').textContent = titulo;
  document.title = titulo + ' · Almeida & Wosniak';
  atualizarUsuario();
}

// À parte: na abertura os nomes só chegam com os dados, depois da primeira troca de tela
function atualizarUsuario() {
  const nome = getLoggedUserName() || '';
  document.getElementById('tb-nome').textContent = nome;
  document.getElementById('menu-nome').textContent = nome;
  document.getElementById('tb-avatar').textContent = (nome.trim()[0] || '–').toUpperCase();
  document.getElementById('menu-casal').textContent = [S.settings.u1, S.settings.u2].filter(Boolean).join(' & ');
}

const _gotoBase = window.goto;
window.goto = function (page) {
  fecharPopovers();
  const r = _gotoBase.apply(this, arguments);
  // Voltar ao topo só quando troca de tela (o tema e o sync também chamam goto da tela atual)
  if (page !== shellPagina) { const m = document.getElementById('app-main'); if (m) m.scrollTop = 0; }
  shellPagina = page;
  try { atualizarTopbar(page); if (page === 'nova') renderNovaRecentes(); } catch (e) { console.warn('shell:', e); }
  agendarAlertas();
  document.dispatchEvent(new CustomEvent('fc:page', { detail: { page } }));
  return r;
};

const _renderDashboardBase = window.renderDashboard;
window.renderDashboard = function () {
  atualizarUsuario();
  const r = _renderDashboardBase.apply(this, arguments);
  try { renderExecutivo(); } catch (e) { console.warn('resumo executivo:', e); }
  agendarAlertas();
  document.dispatchEvent(new CustomEvent('fc:dashboard'));
  return r;
};

const _updateSyncStatusBase = window.updateSyncStatus;
window.updateSyncStatus = function (status) {
  const r = _updateSyncStatusBase.apply(this, arguments);
  if (status === 'ok') agendarAlertas();
  return r;
};

// ─── SIDEBAR RECOLHÍVEL ───────────────────────────────────────────────────────
// Só preferência de tela; a classe já é aplicada no <head> antes do primeiro paint.
function sidebarCompacta() { return document.documentElement.classList.contains('sb-compacta'); }
function pintarBotaoSidebar() {
  const b = document.getElementById('btn-sidebar'), c = sidebarCompacta();
  b.setAttribute('aria-expanded', String(!c));
  b.setAttribute('aria-label', c ? 'Expandir menu' : 'Recolher menu');
}
function toggleSidebarCompacta() {
  const c = document.documentElement.classList.toggle('sb-compacta');
  try { localStorage.setItem('fincasal_sidebar', c ? 'compacta' : 'aberta'); } catch (e) {}
  pintarBotaoSidebar();
  esconderDica();
}
function esconderDica() { const t = document.getElementById('sb-tip'); if (t) t.remove(); }
function mostrarDica(ev) {
  const alvo = ev.target.closest && ev.target.closest('.nav-item, .sb-collapse');
  esconderDica();
  if (!alvo || !sidebarCompacta() || innerWidth <= 768) return;
  const r = alvo.getBoundingClientRect(), t = document.createElement('div');
  t.id = 'sb-tip'; t.setAttribute('role', 'tooltip');
  t.textContent = alvo.classList.contains('sb-collapse') ? 'Expandir menu' : alvo.querySelector('.nav-label').textContent;
  t.style.left = (r.right + 10) + 'px'; t.style.top = (r.top + r.height / 2) + 'px';
  document.body.appendChild(t);
}
(function () {
  const sb = document.getElementById('app-sidebar');
  sb.addEventListener('mouseover', mostrarDica);
  sb.addEventListener('focusin', mostrarDica);
  sb.addEventListener('mouseleave', esconderDica);
  sb.addEventListener('focusout', esconderDica);
  sb.addEventListener('click', esconderDica);
  // recolhida, o rótulo some da tela mas o leitor de tela continua lendo o item
  sb.querySelectorAll('.nav-item').forEach(n => { if (n.id !== 'nav-leiaaqui') n.setAttribute('aria-label', n.querySelector('.nav-label').textContent); });
  pintarBotaoSidebar();
})();

// ─── POPOVERS (alertas e usuário) ─────────────────────────────────────────────
const POPOVERS = { 'btn-alertas': 'painel-alertas', 'btn-usuario': 'menu-usuario' };
function fecharPopovers(exceto) {
  let fechou = null;
  Object.entries(POPOVERS).forEach(([b, p]) => {
    const pop = document.getElementById(p);
    if (b === exceto || pop.hidden) return;
    pop.hidden = true; fechou = b;
    document.getElementById(b).setAttribute('aria-expanded', 'false');
  });
  return fechou;
}
function alternarPopover(btnId) {
  fecharPopovers(btnId);
  const pop = document.getElementById(POPOVERS[btnId]);
  pop.hidden = !pop.hidden;
  document.getElementById(btnId).setAttribute('aria-expanded', String(!pop.hidden));
  return !pop.hidden;
}
function toggleMenuUsuario() { alternarPopover('btn-usuario'); }
document.addEventListener('mousedown', ev => { if (!ev.target.closest('.pop-wrap')) fecharPopovers(); });
document.addEventListener('keydown', ev => {
  if (ev.key !== 'Escape') return;
  const b = fecharPopovers();
  if (b) document.getElementById(b).focus();
});

// ─── ALERTAS ──────────────────────────────────────────────────────────────────
let shellAlertas = [], _alertasTimer = null;
function agendarAlertas() { clearTimeout(_alertasTimer); _alertasTimer = setTimeout(atualizarAlertas, 350); }
function atualizarAlertas() {
  shellAlertas = [];
  if (typeof gerarAlertas === 'function' && typeof firebaseReady !== 'undefined' && firebaseReady) {
    try { shellAlertas = gerarAlertas() || []; } catch (e) { console.warn('alertas:', e); }
  }
  const pedemAcao = shellAlertas.filter(a => a.nivel === 'critico' || a.nivel === 'atencao').length;
  const n = pedemAcao || shellAlertas.length;
  const c = document.getElementById('alertas-contador');
  c.style.display = n ? '' : 'none';
  c.textContent = n > 9 ? '9+' : n;
  c.classList.toggle('is-leve', !pedemAcao);
  document.getElementById('btn-alertas').setAttribute('aria-label', n ? `Alertas: ${n}` : 'Alertas: nenhum');
  if (!document.getElementById('painel-alertas').hidden) renderAlertas();
}
function renderAlertas() {
  const pedem = shellAlertas.filter(a => a.nivel === 'critico' || a.nivel === 'atencao').length;
  // titulo e detalhe já vêm escapados de gerarAlertas(); o resto vem de listas fixas
  document.getElementById('painel-alertas').innerHTML =
    `<div class="pop-topo"><b>Alertas</b><span>${pedem ? `${pedem} ${pedem === 1 ? 'pede' : 'pedem'} atenção` : 'Tudo em ordem'}</span></div>` +
    (shellAlertas.length
      ? `<div class="pop-lista">${shellAlertas.map((a, i) => `<button type="button" class="alerta ${escapeHtml(a.nivel)}" onclick="abrirAlerta(${i})">
          <span class="alerta-ico">${icone(escapeHtml(a.icone || 'info'))}</span><span><b>${a.titulo}</b><span class="hv">${a.detalhe || ''}</span></span></button>`).join('')}</div>`
      : `<div class="pop-vazio">${icone('check-circle', 'ico')}<p>Nenhum alerta no momento.</p></div>`);
}
function toggleAlertas() { if (alternarPopover('btn-alertas')) { atualizarAlertas(); renderAlertas(); } }
function abrirAlerta(i) {
  const a = shellAlertas[i];
  fecharPopovers();
  if (a && a.page) goto(a.page);
}

// ─── RESUMO EXECUTIVO + SAÚDE FINANCEIRA ──────────────────────────────────────
function renderExecutivo() {
  const el = document.getElementById('dash-executivo');
  const anual = dashPeriodMode === 'ano';
  const ym = anual ? String(dashYear) : `${dashYear}-${String(dashMonth + 1).padStart(2, '0')}`;
  const texto = typeof resumoExecutivo === 'function' ? resumoExecutivo(ym) : '';
  const saude = typeof calcSaudeFinanceira === 'function' ? calcSaudeFinanceira(ym) : null;
  if (!texto && !saude) { el.style.display = 'none'; el.innerHTML = ''; return; }
  const cor = pct => pct >= 70 ? 'pos' : (pct >= 40 ? 'warn' : 'neg');
  let medidor = '';
  if (saude) {
    const tem = typeof saude.score === 'number', sc = tem ? Math.max(0, Math.min(100, Math.round(saude.score))) : 0;
    const arco = 'M14 78 A60 60 0 0 1 134 78', comp = Math.PI * 60;
    const traco = { pos: '#10a37a', warn: '#dd8f1c', neg: '#dc4463' }[cor(sc)];
    medidor = `<div class="exec-saude">
      <div class="medidor" role="img" aria-label="Saúde financeira: ${tem ? sc + ' de 100, ' : ''}${escapeHtml(saude.nivel)}" style="--cor:${traco};--cor-texto:var(--${tem ? cor(sc) : 'muted'});">
        <svg viewBox="0 0 148 84"><path class="trilho" d="${arco}"/>${sc ? `<path class="valor" d="${arco}" stroke-dasharray="${(comp * sc / 100).toFixed(1)} ${comp.toFixed(1)}"/>` : ''}</svg>
        <p class="medidor-num" id="saude-score">${tem ? sc : '–'}</p>
        <p class="medidor-nivel">${escapeHtml(saude.nivel)}</p>
      </div>
      <div class="fatores"><p class="exec-titulo" style="margin:0;">Saúde financeira</p>${(saude.fatores || []).map(f => {
        const pct = f.max > 0 ? Math.max(0, Math.min(100, f.pontos / f.max * 100)) : 0;
        return `<div class="fator" title="${escapeHtml(f.detalhe || '')}"><div><span>${escapeHtml(f.nome)}</span><span>${Math.round(f.pontos)}/${Math.round(f.max)}</span></div><div class="barra is-${cor(pct)}"><i style="width:${pct.toFixed(0)}%"></i></div></div>`;
      }).join('')}</div>
    </div>`;
  }
  el.innerHTML = `<div class="card exec"><div><h2 class="exec-titulo">Resumo executivo de ${anual ? dashYear : `${MESES_FULL[dashMonth].toLowerCase()} de ${dashYear}`}</h2><div class="exec-texto">${texto || 'Sem lançamentos suficientes para resumir este período.'}</div></div>${medidor}</div>`;
  el.style.display = '';
}

// ─── NOVA TRANSAÇÃO: conferência dos últimos lançamentos ──────────────────────
function renderNovaRecentes() {
  const el = document.getElementById('nova-recentes');
  const ult = S.transactions.filter(t => t && t.updatedAt && t.desc && t.date).sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt)) || String(b.date).localeCompare(String(a.date))).slice(0, 8);
  if (!ult.length) { el.style.display = 'none'; return; }
  el.style.display = '';
  el.innerHTML = '<div class="card-head"><h2 class="card-title">Últimos lançamentos</h2><button type="button" class="link" onclick="goto(\'historico\')">Histórico</button></div>' + ult.map(t => {
    const v = amountBrl(t), entra = t.type === 'receita' || v < 0;
    return `<div class="mini-linha"><span><b>${escapeHtml(t.desc)}</b><small>${escapeHtml(fmtDate(t.date))} · ${escapeHtml(t.category || 'Sem categoria')} · ${escapeHtml(t.user || '')}</small></span><span class="hv ${entra ? 'green' : ''}">${entra ? '+' : '-'}${brl(Math.abs(v))}</span></div>`;
  }).join('');
}

// ─── OCULTAR VALORES EM TODAS AS TELAS ────────────────────────────────────────
// O botão agora fica na topbar. Muitos renders não marcam o dinheiro com .hv; enquanto está oculto, todo
// texto com cara de valor (1.234,56) dentro do conteúdo e dos modais recebe .hv-auto. Desligado, custo zero.
let _olheiro = null;
function marcarValores(raiz) {
  if (!raiz || raiz.nodeType !== 1) return;
  const w = document.createTreeWalker(raiz, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    const p = n.parentElement;
    if (p && p.tagName !== 'OPTION' && /\d,\d{2}(?!\d|%)|R\$\s?[\d.]*\d\.\d{3}|US\$\s?\d/.test(n.nodeValue)) p.classList.add('hv-auto');
  }
}
const _toggleHideValuesBase = window.toggleHideValues;
window.toggleHideValues = function () {
  const r = _toggleHideValuesBase.apply(this, arguments);
  document.documentElement.classList.toggle('hide-values', valuesHidden);
  const btn = document.getElementById('btn-hide-values');
  btn.setAttribute('aria-pressed', String(valuesHidden));
  if (!valuesHidden) { btn.style.background = ''; btn.style.borderColor = ''; document.getElementById('eye-icon').style.stroke = ''; }
  if (_olheiro) { _olheiro.disconnect(); _olheiro = null; }
  if (valuesHidden) {
    const alvos = [document.getElementById('app-main'), ...document.querySelectorAll('body > div[id$="-modal"]')];
    alvos.forEach(marcarValores);
    _olheiro = new MutationObserver(ms => ms.forEach(m => { marcarValores(m.target); }));
    alvos.forEach(a => _olheiro.observe(a, { childList: true, subtree: true }));
  }
  return r;
};

// ─── MODAIS: foco entra ao abrir, fica preso e volta ao fechar ────────────────
(function () {
  const wraps = [...document.querySelectorAll('body > div[id$="-modal"]')];
  const caixa = w => w.querySelector('.modal-box');
  const volta = new Map();
  const aberto = w => w.style.display !== 'none';
  const obs = new MutationObserver(ms => ms.forEach(({ target: w }) => {
    if (aberto(w) && !volta.has(w)) {
      volta.set(w, document.activeElement);
      const c = caixa(w);
      if (c) { c.scrollTop = 0; if (!c.contains(document.activeElement)) c.focus({ preventScroll: true }); }
    } else if (!aberto(w) && volta.has(w)) {
      const a = volta.get(w); volta.delete(w);
      if (a && a.isConnected && a !== document.body) a.focus({ preventScroll: true });
    }
  }));
  wraps.forEach(w => {
    obs.observe(w, { attributes: true, attributeFilter: ['style'] });
    const t = w.querySelector('.modal-title');
    if (t && caixa(w)) { if (!t.id) t.id = w.id + '-titulo'; caixa(w).setAttribute('aria-labelledby', t.id); }
  });
  document.addEventListener('keydown', ev => {
    if (ev.key !== 'Tab') return;
    const w = wraps.filter(aberto).pop();
    if (!w || !caixa(w)) return;
    const f = [...caixa(w).querySelectorAll('button, input, select, textarea, a[href], summary')].filter(e => !e.disabled && e.offsetParent !== null);
    if (!f.length) return;
    const i = f.indexOf(document.activeElement);
    if (ev.shiftKey && i <= 0) { ev.preventDefault(); f[f.length - 1].focus(); }
    else if (!ev.shiftKey && (i === -1 || i === f.length - 1)) { ev.preventDefault(); f[0].focus(); }
  });
})();

// ─── PADRÃO VISUAL DOS GRÁFICOS ───────────────────────────────────────────────
// Cor de texto e grade são trocadas por applyTheme(); aqui entra o que não muda com o tema.
(function () {
  if (!window.Chart) return;
  const d = Chart.defaults;
  d.font.family = "Inter, 'Segoe UI', sans-serif";
  d.font.size = 12;
  d.scale.border.display = false;
  d.scale.ticks.padding = 6;
  d.datasets.bar.maxBarThickness = 26;
  d.set('scales.linear', { ticks: { maxTicksLimit: 7 } });
  d.elements.line.borderWidth = 2;
  d.elements.point.hoverRadius = 5;
  Object.assign(d.plugins.legend, { align: 'end' });
  Object.assign(d.plugins.legend.labels, { usePointStyle: true, pointStyle: 'rectRounded', boxHeight: 7 });
  Object.assign(d.plugins.tooltip, { backgroundColor: '#0c1a36', titleColor: '#fff', bodyColor: '#dbe3f3', borderColor: 'rgba(255,255,255,0.14)', borderWidth: 1,
    cornerRadius: 7, padding: 10, boxPadding: 5, usePointStyle: true, titleFont: { weight: '600' } });
})();
