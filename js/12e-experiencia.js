// FinançasCasal — 12e-experiencia.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.
//
// Abertura, contagem dos indicadores, dinâmica de rolagem, paleta de comandos (Ctrl+K) e atalhos.
// SÓ LEITURA de S: nada aqui grava no Firebase nem guarda dado do casal no navegador.
// Regra do módulo: se qualquer animação falhar, o conteúdo fica visível e com o valor certo.
// Fica num bloco fechado; só saem daqui abrirPaleta() e abrirAtalhos().
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  const el = (tag, attrs, html) => {
    const e = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => e.setAttribute(k, v));
    if (html !== undefined) e.innerHTML = html;
    return e;
  };
  const semMovimento = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
  const pronto = () => typeof firebaseReady !== 'undefined' && firebaseReady === true;
  const valoresOcultos = () => typeof valuesHidden !== 'undefined' && valuesHidden === true;
  const secoes = () => [...document.querySelectorAll('section[id^="page-"]')];
  const paginaAtual = () => { const s = secoes().find(x => x.style.display !== 'none'); return s ? s.id.slice(5) : ''; };
  const logado = () => {
    const ls = $('login-screen');
    return !!sessionStorage.getItem('fincasal_auth') && !(ls && ls.style.display !== 'none');
  };
  const modalAberto = () => [...document.querySelectorAll('div[id$="-modal"]')].some(d => d.style.display !== 'none' && d.querySelector('#modal-backdrop'));

  // Usa o sprite do index quando o ícone existe; senão, o desenho embutido.
  const TRACOS = {
    'chevron-left': '<path d="m15 18-6-6 6-6"/>', 'chevron-right': '<path d="m9 18 6-6-6-6"/>',
    'arrow-up': '<path d="m5 12 7-7 7 7"/><path d="M12 19V5"/>', 'check': '<path d="M20 6 9 17l-5-5"/>',
    'calendar': '<rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
    'user': '<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>',
    'eye': '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
    'command': '<path d="M15 6v12a3 3 0 1 0 3-3H6a3 3 0 1 0 3 3V6a3 3 0 1 0-3 3h12a3 3 0 1 0-3-3"/>',
    'print': '<path d="M6 9V3h12v6"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect width="12" height="8" x="6" y="14"/>',
  };
  const icone = n => document.getElementById('i-' + n)
    ? `<svg class="ico" aria-hidden="true"><use href="#i-${n}"/></svg>`
    : `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true">${TRACOS[n] || '<circle cx="12" cy="12" r="4"/>'}</svg>`;

  // ─── ABERTURA ───────────────────────────────────────────────────────────────
  // O CSS cobre a tela desde o primeiro paint (html:not([data-xp])::before) e tem o próprio
  // relógio de 6 s: mesmo que este arquivo não carregue, o app aparece.
  let aberturaFora = false;
  function iniciarAbertura() {
    const LIMITE = 5700;                                   // + a saída, fica abaixo de 6 s
    const pintura = performance.getEntriesByName('first-paint')[0];
    const passou = pintura ? performance.now() - pintura.startTime : 0;
    let curta = false;
    try { curta = !!sessionStorage.getItem('fc_abertura'); sessionStorage.setItem('fc_abertura', '1'); } catch (e) {}
    const minimo = curta ? 320 : 700, inicio = performance.now(), resta = Math.max(300, LIMITE - passou);
    const etapas = ['Autenticando', 'Sincronizando dados', 'Preparando o painel'];
    const tela = el('div', { id: 'xp-abertura', class: curta ? 'xp-curta' : '', role: 'status', 'aria-label': 'Carregando o sistema' },
      `<div class="xp-ab-caixa">
        <div class="xp-ab-marca"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 19V9M10 19V5M16 19v-7M22 19H2"/></svg></div>
        <p class="xp-ab-nome">Almeida &amp; Wosniak</p>
        <div class="xp-ab-trilho"><i></i></div>
        <ol>${etapas.map(e => `<li>${icone('check')}<span>${e}</span></li>`).join('')}</ol>
      </div>`);
    tela.style.animationDelay = Math.round(resta) + 'ms';   // trava em CSS, independe dos timers abaixo
    document.body.appendChild(tela);
    document.documentElement.setAttribute('data-xp', '1');

    const itens = [...tela.querySelectorAll('li')], barra = tela.querySelector('i');
    let semLogin = false, feitas = -1, relogio = 0;
    const sair = () => {
      if (aberturaFora) return;
      aberturaFora = true;
      clearInterval(relogio);
      tela.classList.add('xp-saindo');
      setTimeout(() => tela.remove(), 300);
      if (!semLogin && !pronto() && logado() && typeof toast === 'function') toast('A sincronização está demorando. Os valores atualizam assim que a conexão responder.', 5000);
      try { agendar(); } catch (e) {}
    };
    const marcar = n => {
      if (n === feitas) return;
      feitas = n;
      itens.forEach((li, i) => { li.className = i < n ? 'xp-ok' : i === n ? 'xp-agora' : ''; });
      barra.style.transform = `scaleX(${[0.12, 0.45, 0.8, 1][n]})`;
    };
    // firebaseReady vira true na MESMA tarefa que desenha o painel; visto de um timer, os dois já aconteceram.
    const passo = () => {
      const t = performance.now() - inicio;
      const auth = typeof firebaseAuthReady !== 'undefined' && firebaseAuthReady === true;
      marcar(pronto() ? 3 : auth ? 1 : 0);
      if (t >= minimo && (semLogin || pronto())) sair();
    };
    relogio = setInterval(passo, 40);
    setTimeout(sair, resta);
    passo();
    // Só para saber que NÃO há login (senão o app espera o Firebase). Depois do init(), que registra o dele.
    window.addEventListener('load', () => setTimeout(() => {
      try {
        if (typeof db === 'undefined' || !db) { semLogin = true; return; }
        const parar = firebase.auth().onAuthStateChanged(u => { semLogin = !u || !!u.isAnonymous; });
        setTimeout(() => { if (typeof parar === 'function') parar(); }, 7000);
      } catch (e) { semLogin = true; }
    }, 0));
  }

  // ─── CONTAGEM DOS INDICADORES ───────────────────────────────────────────────
  // O texto do elemento NUNCA é tocado: quem escreve nele é só o app. O número em movimento é um
  // ::after por cima (data-xp-num) e, ao terminar ou cancelar, some e resta o texto original.
  const KPIS = ['c-saldo', 'c-receitas', 'c-despesas', 'c-invest'];
  const kpi = {};                                          // id → { el, texto, visto, anim }
  const lerBrl = txt => { const n = Number(txt.replace(/[^\d,-]/g, '').replace(',', '.')); return Number.isFinite(n) && brl(n) === txt ? n : null; };
  const naTela = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.bottom > 0 && r.top < innerHeight; };

  function pararContagem(k) {
    if (!k.anim) return;
    cancelAnimationFrame(k.anim.raf); clearTimeout(k.anim.trava);
    k.anim = null;
    k.el.classList.remove('xp-num'); k.el.removeAttribute('data-xp-num');
  }
  function contar(k, de, dur) {
    const para = lerBrl(k.texto);
    if (para === null || de === null || de === para || semMovimento() || valoresOcultos() || document.hidden) return;
    const a = k.anim = { alvo: k.texto, t0: performance.now(), raf: 0, trava: setTimeout(() => pararContagem(k), dur + 250) };
    const quadroNum = agora => {
      if (k.anim !== a) return;
      const p = Math.min(1, Math.max(0, (agora - a.t0) / dur));
      if (p >= 1) { pararContagem(k); return; }
      k.el.setAttribute('data-xp-num', brl(de + (para - de) * (1 - Math.pow(1 - p, 4))));
      a.raf = requestAnimationFrame(quadroNum);
    };
    k.el.setAttribute('data-xp-num', brl(de)); k.el.classList.add('xp-num');
    a.raf = requestAnimationFrame(quadroNum);
  }
  function kpiMudou(k) {
    const txt = k.el.textContent;
    if (k.anim) {
      if (txt === k.anim.alvo) return;                     // snapshot sem mudança: segue a mesma contagem
      pararContagem(k); k.texto = txt; return;             // valor novo no meio: vale ele, já
    }
    const antes = k.texto;
    k.texto = txt;
    if (k.visto && pronto() && txt !== antes && naTela(k.el)) contar(k, lerBrl(antes), 380);
  }
  function estrearKpis() {                                 // primeira vez que o indicador aparece
    if (!aberturaFora || !pronto()) return;
    Object.values(kpi).forEach(k => {
      if (k.visto || !naTela(k.el)) return;
      k.visto = true; k.texto = k.el.textContent;
      contar(k, 0, 750);
    });
  }

  // ─── ENTRADA DOS CARDS ──────────────────────────────────────────────────────
  // Web Animations sem fill no fim: acabou ou foi cancelada, o card volta ao estado normal (visível).
  // O card só fica transparente entre "quase na tela" e "na tela", com teto de 1,2 s.
  const revelados = new Set();                             // página já animada nesta carga
  const vivas = new Set();
  let obsPreparo = null, obsEntrada = null;
  function soltarEntradas() {
    [obsPreparo, obsEntrada].forEach(o => o && o.disconnect());
    obsPreparo = obsEntrada = null;
    vivas.forEach(a => { try { a.cancel(); } catch (e) {} });
    vivas.clear();
  }
  function prepararEntradas() {
    const pag = paginaAtual();
    if (!pag || !aberturaFora || !pronto() || !('IntersectionObserver' in window)) return;
    const chave = pag === 'dashboard' ? 'dashboard-' + dashView : pag;
    if (revelados.has(chave)) return;
    revelados.add(chave);
    soltarEntradas();
    if (semMovimento() || !Element.prototype.animate) return;
    const alvos = [...$('page-' + pag).querySelectorAll('.card')].filter(c => !c.parentElement.closest('.card') && c.offsetParent).slice(0, 60);
    if (!alvos.length) return;
    const main = $('app-main'), animDe = new WeakMap();
    obsEntrada = new IntersectionObserver(es => es.forEach(e => {
      const a = e.isIntersecting && animDe.get(e.target);
      if (a) { a.play(); obsEntrada.unobserve(e.target); }
    }), { root: main, rootMargin: '0px 0px -16px 0px' });
    obsPreparo = new IntersectionObserver(es => {
      let n = 0;
      es.forEach(e => {
        if (!e.isIntersecting) return;
        obsPreparo.unobserve(e.target);
        const a = e.target.animate([{ opacity: 0, transform: 'translateY(14px)' }, { opacity: 1, transform: 'none' }],
          { duration: 300, delay: Math.min(n++, 5) * 30, easing: 'cubic-bezier(.2,.7,.2,1)', fill: 'backwards' });
        a.pause(); vivas.add(a); animDe.set(e.target, a);
        a.onfinish = a.oncancel = () => vivas.delete(a);
        setTimeout(() => { if (a.playState === 'paused') a.play(); }, 1200);
        obsEntrada.observe(e.target);
      });
    }, { root: main, rootMargin: '0px 0px 140px 0px' });
    alvos.forEach(c => obsPreparo.observe(c));
  }
  function mostrarTudo() { soltarEntradas(); Object.values(kpi).forEach(pararContagem); }

  // ─── ROLAGEM: progresso, resumo fixo, índice e voltar ao topo ───────────────
  // Camada fixa medida sobre #app-main, abaixo da topbar. Um único cálculo por quadro, só quando algo muda.
  let camada, progresso, resumo, indice, topo, pendente = 0, resumoChave = '', indiceChave = '';
  const RESUMOS = {
    'dashboard-conta':   { ancora: ['c-saldo', 'c-invest'], itens: [['Saldo', 'c-saldo'], ['Receitas', 'c-receitas'], ['Despesas', 'c-despesas']], mes: true },
    'dashboard-credito': { ancora: ['cc-limite-total', 'cc-fatura-atual'], itens: [['Fatura', 'cc-fatura-atual'], ['Limite usado', 'cc-limite-usado'], ['Disponível', 'cc-limite-disp']], mes: true },
    'historico':         { ancora: ['hist-sum-rec', 'hist-sum-inv'], itens: [['Receitas', 'hist-sum-rec'], ['Despesas', 'hist-sum-desp'], ['Pendentes', 'hist-sum-pend']] },
  };
  const SECOES = {
    'dashboard-conta': [['dash-executivo', 'Resumo executivo'], ['dash-confirmar', 'A confirmar'], ['dash-insights', 'Destaques'], ['dash-projecao', 'Projeção de caixa'],
      ['c-saldo', 'Indicadores', '.card'], ['deb-cat-list', 'Categorias e balanço', '.card'], ['ch-cat-stacked', 'Análise por categoria', '.card'], ['recent-list', 'Transações recentes', '.card']],
    'dashboard-credito': [['dash-executivo', 'Resumo executivo'], ['cc-limite-total', 'Limites e fatura', '.card'], ['cc-fixo-val', 'Fixos e parcelas', '.card'],
      ['ch-cc-faturas', 'Faturas e categorias', '.card'], ['cc-recent-list', 'Últimas compras', '.card']],
  };
  const visao = () => { const p = paginaAtual(); return p === 'dashboard' ? 'dashboard-' + dashView : p; };
  const periodoPainel = () => dashPeriodMode === 'ano' ? `Ano ${dashYear}` : `${MESES_FULL[dashMonth]} ${dashYear}`;
  const titularPainel = () => titularFilter === 'ambos' ? 'Ambos' : (titularFilter === 'paulo' ? S.settings.u1 : S.settings.u2);
  function rolarPara(y) { $('app-main').scrollTo({ top: Math.max(0, y), behavior: semMovimento() ? 'auto' : 'smooth' }); }
  function ancestralComum(a, b) { let p = a; while (p && !p.contains(b)) p = p.parentElement; return p; }

  function montarCamada() {
    camada = el('div', { id: 'xp-camada' });
    progresso = el('div', { id: 'xp-progresso', 'aria-hidden': 'true' }, '<i></i>');
    resumo = el('div', { id: 'xp-resumo', role: 'region', 'aria-label': 'Resumo fixo' });
    indice = el('nav', { id: 'xp-indice', 'aria-label': 'Seções do painel' });
    topo = el('button', { id: 'xp-topo', type: 'button', 'aria-label': 'Voltar ao topo', title: 'Voltar ao topo' }, icone('arrow-up'));
    topo.onclick = () => rolarPara(0);
    resumo.addEventListener('click', ev => {
      const b = ev.target.closest('button'); if (!b) return;
      if (b.dataset.mes) dashNavMonth(Number(b.dataset.mes)); else rolarPara(0);
    });
    indice.addEventListener('click', ev => {
      const b = ev.target.closest('button'); if (!b) return;
      const alvo = alvosIndice()[Number(b.dataset.i)]; if (!alvo) return;
      const folga = camada.getBoundingClientRect().top + 60;
      rolarPara($('app-main').scrollTop + alvo.no.getBoundingClientRect().top - folga);
    });
    camada.append(progresso, resumo, indice, topo);
    document.body.appendChild(camada);
  }
  function alvosIndice() {
    return (SECOES[visao()] || []).map(([id, nome, sobe]) => { const n = $(id); return n && { nome, no: sobe ? n.closest(sobe) || n : n }; })
      .filter(x => x && x.no.offsetParent && x.no.offsetHeight > 8)
      .map(x => ({ ...x, y: x.no.getBoundingClientRect().top })).sort((a, b) => a.y - b.y);
  }
  function posicionar(main) {
    const r = main.getBoundingClientRect(), tb = $('app-topbar');
    let cima = r.top;
    if (tb && tb.offsetHeight) cima = Math.max(cima, tb.getBoundingClientRect().bottom);
    else if (tb) cima += parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--topbar-h')) || 60;
    camada.style.cssText = `left:${r.left}px;top:${Math.max(0, cima)}px;width:${main.clientWidth}px;height:${Math.max(0, innerHeight - Math.max(0, cima))}px;--xp-calha:${getComputedStyle(main).paddingLeft}`;
    return Math.max(0, cima);
  }
  function atualizarResumo(v, cima) {
    const cfg = RESUMOS[v], a = cfg && $(cfg.ancora[0]), b = cfg && $(cfg.ancora[1]);
    const grade = a && b && ancestralComum(a, b);
    const ver = !!grade && pronto() && logado() && grade.offsetHeight > 0 && grade.getBoundingClientRect().bottom < cima + 4;
    resumo.classList.toggle('xp-visivel', ver);
    resumo.inert = !ver;
    if (!ver) return;
    resumo.classList.toggle('hide-values', valoresOcultos());
    const filtroData = ($('fil-data-de') || {}).value || ($('fil-data-ate') || {}).value;
    const periodo = cfg.mes ? periodoPainel() : filtroData ? 'Período filtrado' : (histMesSel === null ? `Ano ${histAno}` : `${MESES_FULL[histMesSel]} ${histAno}`);
    const lado = cfg.mes ? titularPainel() : ($('hist-count') || {}).textContent || '';
    const itens = cfg.itens.map(([nome, id]) => [nome, $(id).textContent, getComputedStyle($(id)).color]);
    const chave = JSON.stringify([v, periodo, lado, itens]);
    if (chave === resumoChave) return;
    resumoChave = chave;
    const foco = resumo.contains(document.activeElement) ? document.activeElement.dataset.mes : null;
    const seta = (d, n, rot) => `<button type="button" data-mes="${d}" aria-label="${rot}" title="${rot}">${icone(n)}</button>`;
    resumo.innerHTML = `<div class="xp-periodo">${cfg.mes ? seta(-1, 'chevron-left', 'Período anterior') : ''}<b>${escapeHtml(periodo)}</b>${cfg.mes ? seta(1, 'chevron-right', 'Próximo período') : ''}<span>${escapeHtml(lado)}</span></div>
      <dl>${itens.map(([n, t, c]) => `<div><dt>${n}</dt><dd class="hv" style="color:${c}">${escapeHtml(t)}</dd></div>`).join('')}</dl>
      <button type="button" class="xp-subir" aria-label="Voltar ao topo" title="Voltar ao topo">${icone('arrow-up')}</button>`;
    if (foco) { const b2 = resumo.querySelector(`[data-mes="${foco}"]`); if (b2) b2.focus(); }
  }
  function atualizarIndice(main, cima) {
    const alvos = innerWidth >= 1500 && pronto() && logado() ? alvosIndice() : [];
    const ver = alvos.length > 2;
    indice.classList.toggle('xp-visivel', ver);
    indice.inert = !ver;
    if (!ver) return;
    const chave = alvos.map(a => a.nome).join('|');
    if (chave !== indiceChave) {
      indiceChave = chave;
      indice.innerHTML = alvos.map((a, i) => `<button type="button" data-i="${i}"><span>${a.nome}</span><i></i></button>`).join('');
    }
    // Sobrou calha à direita do conteúdo? Mostra os nomes; senão, só os traços (nomes ao passar o mouse).
    const pag = $('page-dashboard').getBoundingClientRect(), m = main.getBoundingClientRect();
    indice.classList.toggle('xp-largo', m.left + main.clientWidth - pag.right >= 190);
    const noFim = main.scrollTop + main.clientHeight >= main.scrollHeight - 4;
    let ativo = 0;
    alvos.forEach((a, i) => { if (a.y <= cima + 140) ativo = i; });
    if (noFim) ativo = alvos.length - 1;
    [...indice.children].forEach((b, i) => { if (i === ativo) b.setAttribute('aria-current', 'true'); else b.removeAttribute('aria-current'); });
  }
  function quadro() {
    pendente = 0;
    const main = $('app-main'); if (!main || !camada) return;
    const cima = posicionar(main), sobra = main.scrollHeight - main.clientHeight;
    progresso.classList.toggle('xp-visivel', sobra > 160 && logado());
    progresso.firstChild.style.transform = `scaleX(${sobra > 0 ? Math.min(1, main.scrollTop / sobra) : 0})`;
    camada.classList.toggle('xp-sem-topbar', !$('app-topbar'));
    atualizarResumo(visao(), cima);
    // O botão solto cobriria os valores da lista: com o resumo fixo aberto, quem sobe é o botão dele
    const verTopo = main.scrollTop > 500 && !resumo.classList.contains('xp-visivel');
    topo.classList.toggle('xp-visivel', verTopo);
    topo.inert = !verTopo;
    atualizarIndice(main, cima);
    prepararEntradas();
    estrearKpis();
  }
  function agendar() { if (!pendente) pendente = requestAnimationFrame(quadro); }

  let paginaAntes = '', buscaDaPaleta = '';
  function paginaMudou() {
    const pag = paginaAtual();
    if (pag && pag !== paginaAntes) {
      const veio = paginaAntes;
      paginaAntes = pag;
      mostrarTudo();
      $('app-main').scrollTop = 0;
      // Filtro que a paleta pôs no Histórico não fica escondendo lançamentos na próxima visita
      if (veio === 'historico' && buscaDaPaleta) { const f = $('fil-search'); if (f && f.value === buscaDaPaleta) f.value = ''; buscaDaPaleta = ''; }
      if (veio && aberturaFora && !semMovimento()) { try { $('page-' + pag).animate([{ opacity: 0.2 }, { opacity: 1 }], { duration: 160, easing: 'ease-out' }); } catch (e) {} }
    }
    agendar();
  }

  // ─── PALETA DE COMANDOS E PAINEL DE ATALHOS ─────────────────────────────────
  const norm = s => String(s === null || s === undefined ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
  const PAGINAS = [['dashboard', 'Dashboard', 'D', 'painel inicio resumo saldo'], ['nova', 'Nova Transação', 'N', 'lancar adicionar'], ['historico', 'Histórico', 'H', 'lancamentos extrato transacoes'],
    ['vencimentos', 'Vencimentos', 'V', 'contas a pagar calendario'], ['contas', 'Contas', 'C', 'bancos cartoes'], ['categorias', 'Categorias', 'T', 'subcategorias'], ['orcamento', 'Orçamento', 'O', 'metas limite'],
    ['dividas', 'Dívidas', 'F', 'financiamento emprestimo parcelas'], ['investimentos', 'Investimentos', 'I', 'aportes rendimento'], ['graficos', 'Gráficos', 'G', 'analise relatorio'],
    ['chat', 'Assistente IA', 'A', 'perguntar salem'], ['config', 'Configurações', 'S', 'senha ajustes sistema'], ['mensagens', 'Enviar Mensagem', 'M', 'recado'], ['leiaaqui', 'Leia aqui', 'L', 'recado mensagens']];
  const paginasVisiveis = () => PAGINAS.filter(([p]) => { const n = document.querySelector(`.nav-item[data-page="${p}"]`); return n && n.style.display !== 'none'; });
  const ir = p => { if (paginaAtual() !== p) goto(p); };
  function painelNoMes(m, a) {
    ir('dashboard');
    if (dashPeriodMode !== 'mes') setDashPeriodMode('mes');
    dashMonth = m; dashYear = a; dashNavMonth(0);
  }
  function acoes() {
    const hoje = new Date(), novo = t => () => { goto('nova'); setType(t); };
    const outro = dashView === 'conta' ? 'credito' : 'conta';
    const tit = [['ambos', 'Ambos'], ['paulo', S.settings.u1], ['esposa', S.settings.u2]].filter(([f, n]) => n && f !== titularFilter);
    return [
      { nome: 'Nova despesa', ic: 'nova', chave: 'adicionar lancar gasto', faz: novo('despesa') },
      { nome: 'Nova receita', ic: 'nova', chave: 'adicionar lancar entrada', faz: novo('receita') },
      { nome: 'Nova transferência', ic: 'nova', chave: 'adicionar lancar', faz: novo('transferencia') },
      { nome: outro === 'credito' ? 'Ver painel de crédito' : 'Ver painel de conta', ic: outro === 'credito' ? 'dividas' : 'contas', chave: 'visao cartao cartoes banco fatura', faz: () => { ir('dashboard'); setDashView(outro); } },
      { nome: 'Mês anterior', ic: 'calendar', dica: '←', chave: 'periodo voltar', faz: () => { ir('dashboard'); dashNavMonth(-1); } },
      { nome: 'Próximo mês', ic: 'calendar', dica: '→', chave: 'periodo avancar', faz: () => { ir('dashboard'); dashNavMonth(1); } },
      { nome: 'Ir para o mês atual', ic: 'calendar', chave: 'hoje periodo', faz: () => painelNoMes(hoje.getMonth(), hoje.getFullYear()) },
      { nome: dashPeriodMode === 'ano' ? 'Ver painel por mês' : 'Ver painel do ano', ic: 'calendar', chave: 'periodo anual mensal', faz: () => { ir('dashboard'); setDashPeriodMode(dashPeriodMode === 'ano' ? 'mes' : 'ano'); } },
      ...tit.map(([f, n]) => ({ nome: 'Titular: ' + n, ic: 'user', chave: 'filtrar pessoa', faz: () => { ir('dashboard'); setTitularFilter(f); } })),
      { nome: 'Consultar faturas', ic: 'dividas', chave: 'cartao cartoes credito', faz: () => { ir('historico'); abrirFaturaModal(); } },
      { nome: valoresOcultos() ? 'Mostrar valores' : 'Ocultar valores', ic: 'eye', chave: 'privacidade esconder', faz: () => { toggleHideValues(); agendar(); } },
      { nome: currentTheme() === 'dark' ? 'Usar tema claro' : 'Usar tema escuro', ic: currentTheme() === 'dark' ? 'sun' : 'moon', chave: 'alternar modo cor', faz: () => toggleTheme() },
      { nome: 'Exportar Histórico (CSV)', ic: 'download', chave: 'excel planilha baixar', faz: () => { ir('historico'); exportarExcel(); } },
      { nome: 'Baixar backup completo', ic: 'download', chave: 'exportar json dados', faz: () => exportarDados() },
      { nome: 'Imprimir ou salvar em PDF', ic: 'print', chave: 'relatorio', faz: () => setTimeout(() => window.print(), 250) },
      { nome: 'Atalhos do teclado', ic: 'command', dica: '?', chave: 'ajuda teclas', faz: () => abrirAtalhos() },
    ];
  }
  function lerPeriodo(q) {                                 // "março", "mar 2025", "03/2025"
    let m = /^(\d{1,2})[\/-](\d{4})$/.exec(q), mes = -1, ano = dashYear;
    if (m) { mes = Number(m[1]) - 1; ano = Number(m[2]); }
    else if ((m = /^([a-z]{3,})(?:[\s\/-]+(?:de\s+)?(\d{4}))?$/.exec(q))) { mes = MESES_FULL.findIndex(n => norm(n).startsWith(m[1])); if (m[2]) ano = Number(m[2]); }
    return mes >= 0 && mes < 12 && ano >= 2000 && ano <= 2100 ? { mes, ano } : null;
  }
  function buscaLocal(q, limite) {                         // reserva, se o módulo de inteligência não estiver
    const partes = norm(q).split(/\s+/).filter(Boolean), casa = (...c) => { const t = norm(c.join(' ')); return partes.every(p => t.includes(p)); };
    const tx = (typeof txByTitular === 'function' ? txByTitular(S.transactions) : S.transactions).filter(t => t && casa(t.desc, t.category, t.subcategory))
      .sort((a, b) => String(b.date || '').localeCompare(String(a.date || ''))).slice(0, limite)
      .map(t => ({ tipo: 'lancamento', id: t.id, titulo: t.desc, sub: `${fmtDate(t.date)} · ${t.category || ''}`, valor: amountBrl(t), page: 'historico' }));
    const lista = (arr, tipo, page, nome, sub) => (arr || []).filter(x => x && casa(nome(x))).slice(0, 3).map(x => ({ tipo, id: x.id, titulo: nome(x), sub: sub(x), valor: null, page }));
    return [...tx, ...lista(S.accounts, 'conta', 'contas', a => a.label, a => a.owner), ...lista(S.debts, 'divida', 'dividas', d => d.desc, () => 'Dívida'),
      ...lista(S.investments, 'investimento', 'investimentos', i => i.desc, () => 'Investimento')].slice(0, limite);
  }
  function buscarDados(q) {
    try { const r = typeof buscarGlobal === 'function' ? buscarGlobal(q, 8) : buscaLocal(q, 8); return Array.isArray(r) ? r : []; }
    catch (e) { console.warn('Busca:', e); return []; }
  }
  function abrirResultado(r) {
    const t = r.tipo === 'lancamento' && S.transactions.find(x => x.id === r.id);
    if (!t || t.type === 'investimento' || !/^\d{4}-\d{2}/.test(t.date || '')) { goto(t && t.type === 'investimento' ? 'investimentos' : r.page || 'historico'); return; }
    ir('historico');
    ['fil-search', 'fil-tipo', 'fil-pagamento', 'fil-conta', 'fil-categoria', 'fil-subcategoria', 'fil-custo', 'fil-status', 'fil-recorrente', 'fil-titular', 'fil-data-de', 'fil-data-ate']
      .forEach(id => { const f = $(id); if (f) f.value = ''; });
    histAno = Number(t.date.slice(0, 4)); histMesSel = Number(t.date.slice(5, 7)) - 1; histReady = true;
    $('fil-search').value = t.desc || '';
    buscaDaPaleta = $('fil-search').value;
    renderHistorico();
    setTimeout(() => {                                     // depois do "volta ao topo" da troca de página
      const chk = [...document.querySelectorAll('#hist-cards [data-txid]')].find(c => c.dataset.txid === String(t.id));
      const linha = chk && chk.closest('.tx-card'); if (!linha) return;
      linha.scrollIntoView({ block: 'center', behavior: semMovimento() ? 'auto' : 'smooth' });
      linha.classList.add('xp-achado');
      setTimeout(() => linha.classList.remove('xp-achado'), 2400);
    }, 60);
  }

  let caixa = null, itens = [], sel = 0, focoAntes = null, atraso = 0;   // caixa = janela aberta (paleta ou atalhos)
  function abrirCaixa(tipo, rotulo, html) {
    if (caixa) fecharCaixa();
    esconderDica();
    focoAntes = document.activeElement;
    caixa = el('div', { id: 'xp-' + tipo, class: 'xp-fundo' + (valoresOcultos() ? ' hide-values' : '') }, `<div class="xp-janela" role="dialog" aria-modal="true" aria-label="${rotulo}">${html}</div>`);
    caixa.dataset.tipo = tipo;
    caixa.addEventListener('mousedown', ev => { if (ev.target === caixa) { ev.preventDefault(); fecharCaixa(); } });
    document.body.appendChild(caixa);
  }
  function fecharCaixa() {
    if (!caixa) return;
    clearTimeout(atraso); atraso = 0;
    caixa.remove(); caixa = null; itens = [];
    if (focoAntes && focoAntes.isConnected && focoAntes.getClientRects().length) focoAntes.focus({ preventScroll: true });
    focoAntes = null;
  }
  function listar() {
    const campo = $('xp-campo'); if (!campo) return;
    const bruto = campo.value, q = norm(bruto), partes = q.split(/\s+/).filter(Boolean), grupos = [];
    const inicia = (txt, p) => (' ' + txt).includes(' ' + p);   // casa só com começo de palavra
    const nota = (nome, chave) => { const n = norm(nome); return !partes.every(p => inicia(n, p) || inicia(chave, p)) ? 0 : n.startsWith(q) ? 3 : inicia(n, q) ? 2 : 1; };
    const filtrar = arr => q ? arr.map(a => [nota(a.nome, a.chave || ''), a]).filter(x => x[0]).sort((a, b) => b[0] - a[0]).map(x => x[1]) : arr;
    const paginas = paginasVisiveis().map(([p, nome, tecla, chave]) => ({ nome, ic: p, dica: 'G ' + tecla, chave, faz: () => goto(p) }));
    const per = q && lerPeriodo(q);
    if (per) grupos.push(['Período', [{ nome: `Painel em ${MESES_FULL[per.mes]} de ${per.ano}`, ic: 'calendar', faz: () => painelNoMes(per.mes, per.ano) }]]);
    const ac = filtrar(acoes()), pg = filtrar(paginas);
    grupos.push(['Ir para', pg], ['Ações', ac]);
    if (q.length >= 2) {
      const icones = { lancamento: 'historico', conta: 'contas', divida: 'dividas', investimento: 'investimentos', categoria: 'categorias' };
      grupos.push(['Nos seus dados', buscarDados(bruto.trim()).map(r => ({ nome: r.titulo, sub: r.sub, valor: r.valor, ic: icones[r.tipo] || 'search', faz: () => abrirResultado(r) }))]);
    }
    itens = []; sel = 0;
    const html = grupos.filter(g => g[1].length).map(([titulo, lista]) => `<div role="group" aria-label="${titulo}"><p class="xp-grupo" aria-hidden="true">${titulo}</p>` + lista.map(it => {
      const i = itens.push(it) - 1;
      const valor = typeof it.valor === 'number' && Number.isFinite(it.valor) ? `<span class="xp-valor hv">${escapeHtml(brl(it.valor))}</span>` : '';
      return `<div class="xp-item" role="option" id="xp-op-${i}" data-i="${i}" aria-selected="false">${icone(it.ic)}<span class="xp-nome">${escapeHtml(it.nome)}${it.sub ? `<small>${escapeHtml(it.sub)}</small>` : ''}</span>${valor}${it.dica ? `<kbd class="kbd">${it.dica}</kbd>` : ''}</div>`;
    }).join('') + '</div>').join('');
    $('xp-lista').innerHTML = html || `<div class="xp-vazio">Nada encontrado para “${escapeHtml(bruto.trim())}”.<br><small>Tente parte da descrição, uma categoria ou um mês.</small></div>`;
    $('xp-lista').scrollTop = 0;
    marcarItem(0);
  }
  function marcarItem(i) {
    const campo = $('xp-campo'); if (!campo) return;
    const ant = $('xp-op-' + sel); if (ant) ant.setAttribute('aria-selected', 'false');
    if (!itens.length) { campo.removeAttribute('aria-activedescendant'); return; }
    sel = (i + itens.length) % itens.length;
    const op = $('xp-op-' + sel);
    op.setAttribute('aria-selected', 'true');
    campo.setAttribute('aria-activedescendant', op.id);
    if (sel === 0) $('xp-lista').scrollTop = 0; else op.scrollIntoView({ block: 'nearest' });
  }
  function executar(i) {
    const it = itens[i]; if (!it) return;
    fecharCaixa();
    try { it.faz(); } catch (e) { console.error('Paleta:', e); if (typeof toast === 'function') toast('Não foi possível concluir essa ação.'); }
  }
  function abrirPaletaInterna() {
    if (!logado() || !aberturaFora) return;
    if (caixa && caixa.dataset.tipo === 'paleta') { fecharCaixa(); return; }
    if (modalAberto()) { toast('Feche a janela aberta para usar a busca.'); return; }
    abrirCaixa('paleta', 'Busca e comandos', `<div class="xp-topo-busca">${icone('search')}
        <input id="xp-campo" type="text" role="combobox" aria-expanded="true" aria-controls="xp-lista" aria-autocomplete="list" aria-label="Buscar ou executar um comando" placeholder="Buscar lançamento, página, mês ou ação" autocomplete="off" spellcheck="false">
        <kbd class="kbd">Esc</kbd></div>
      <div id="xp-lista" role="listbox" aria-label="Resultados"></div>
      <div class="xp-rodape" aria-hidden="true"><span><kbd class="kbd">↑</kbd> <kbd class="kbd">↓</kbd> escolher</span><span><kbd class="kbd">Enter</kbd> abrir</span><span><kbd class="kbd">?</kbd> atalhos fora da busca</span></div>`);
    const campo = $('xp-campo'), lista = $('xp-lista');
    campo.addEventListener('input', () => { clearTimeout(atraso); atraso = setTimeout(() => { atraso = 0; listar(); }, 70); });
    lista.addEventListener('mousedown', ev => ev.preventDefault());        // o foco fica no campo
    lista.addEventListener('mousemove', ev => { const o = ev.target.closest('.xp-item'); if (o && Number(o.dataset.i) !== sel) { $('xp-op-' + sel).setAttribute('aria-selected', 'false'); sel = Number(o.dataset.i); o.setAttribute('aria-selected', 'true'); campo.setAttribute('aria-activedescendant', o.id); } });
    lista.addEventListener('click', ev => { const o = ev.target.closest('.xp-item'); if (o) executar(Number(o.dataset.i)); });
    listar();
    campo.focus();
  }
  function abrirAtalhosInterno() {
    if (!logado() || !aberturaFora || modalAberto()) return;
    const k = t => t.split(' ').map(x => `<kbd class="kbd">${x}</kbd>`).join(' ');
    const linha = (t, d) => `<div><dt>${d}</dt><dd>${k(t)}</dd></div>`;
    abrirCaixa('atalhos', 'Atalhos do teclado', `<header><h2>Atalhos do teclado</h2><button type="button" id="xp-fechar" aria-label="Fechar">${icone('x')}</button></header>
      <div class="xp-colunas"><section><h3>Geral</h3><dl>${linha('Ctrl K', 'Buscar e executar comandos') + linha('N', 'Nova transação') + linha('/', 'Buscar no Histórico') + linha('← →', 'Mudar o mês do painel')
        + linha('Ctrl Enter', 'Salvar a nova transação') + linha('Esc', 'Fechar a janela aberta') + linha('?', 'Mostrar esta lista')}</dl></section>
      <section><h3>Ir para uma página</h3><dl>${paginasVisiveis().map(([, nome, t]) => linha('G ' + t, nome)).join('')}</dl></section></div>`);
    const b = $('xp-fechar'); b.onclick = fecharCaixa; b.focus();
  }

  // ─── TECLADO ────────────────────────────────────────────────────────────────
  // Captura na janela: com a paleta aberta (ou depois do G) a tecla não chega aos atalhos de 13-boot.js.
  let esperaG = 0, relogioDica = 0;
  function esconderDica() { clearTimeout(esperaG); clearTimeout(relogioDica); esperaG = 0; const d = $('xp-dica'); if (d) d.remove(); }
  function armarG() {
    esconderDica();
    esperaG = setTimeout(esconderDica, 3000);
    relogioDica = setTimeout(() => {
      document.body.appendChild(el('div', { id: 'xp-dica', role: 'status' }, '<b>Ir para</b>' + paginasVisiveis().map(([, n, t]) => `<span><kbd class="kbd">${t}</kbd>${n}</span>`).join('')));
    }, 450);
  }
  window.addEventListener('keydown', ev => {
    const segurar = () => { ev.preventDefault(); ev.stopImmediatePropagation(); };
    if ((ev.ctrlKey || ev.metaKey) && !ev.altKey && !ev.shiftKey && ev.key.toLowerCase() === 'k') { if (logado()) { segurar(); abrirPaletaInterna(); } return; }
    if (caixa) {
      ev.stopImmediatePropagation();
      if (ev.isComposing) return;
      const paleta = caixa.dataset.tipo === 'paleta';
      if (ev.key === 'Escape') { ev.preventDefault(); fecharCaixa(); }
      else if (ev.key === 'Tab') { ev.preventDefault(); (paleta ? $('xp-campo') : $('xp-fechar')).focus(); }
      else if (!paleta) return;
      else if (ev.key === 'ArrowDown') { ev.preventDefault(); marcarItem(sel + 1); }
      else if (ev.key === 'ArrowUp') { ev.preventDefault(); marcarItem(sel - 1); }
      else if (ev.key === 'PageDown') { ev.preventDefault(); marcarItem(Math.min(sel + 7, itens.length - 1)); }
      else if (ev.key === 'PageUp') { ev.preventDefault(); marcarItem(Math.max(sel - 7, 0)); }
      else if (ev.key === 'Enter') { ev.preventDefault(); if (atraso) { clearTimeout(atraso); atraso = 0; listar(); } executar(sel); }
      return;
    }
    const alvo = ev.target, tag = (alvo && alvo.tagName || '').toLowerCase();
    if (tag === 'input' || tag === 'textarea' || tag === 'select' || (alvo && alvo.isContentEditable)) return;
    if (ev.ctrlKey || ev.metaKey || ev.altKey || ['Shift', 'CapsLock'].includes(ev.key) || !logado() || modalAberto()) return;
    if (esperaG) {
      const letra = ev.key.toUpperCase(), p = paginasVisiveis().find(x => x[2] === letra);
      esconderDica();
      if (p) { segurar(); goto(p[0]); } else if (ev.key === 'Escape') segurar();
      return;
    }
    if (ev.repeat) return;
    if (ev.key === 'g' || ev.key === 'G') { segurar(); armarG(); }
    else if (ev.key === '?') { segurar(); abrirAtalhosInterno(); }
  }, true);
  window.addEventListener('mousedown', () => { if (esperaG) esconderDica(); }, true);

  // ─── LIGAÇÕES ───────────────────────────────────────────────────────────────
  function ligar() {
    montarCamada();
    const main = $('app-main'), obsKpi = new MutationObserver(() => { Object.values(kpi).forEach(kpiMudou); agendar(); });
    KPIS.forEach(id => {
      const e = $(id); if (!e) return;
      kpi[id] = { el: e, texto: e.textContent, visto: false, anim: null };
      obsKpi.observe(e, { childList: true, characterData: true, subtree: true });
    });
    // Tudo que muda o resumo fixo passa por estes textos ou por classe/estilo das seções e do login
    const obsTexto = new MutationObserver(agendar);
    ['dash-subtitle', 'cc-fatura-atual', 'cc-limite-disp', 'hist-count', 'hist-sum-rec', 'hist-sum-desp', 'hist-sum-pend'].forEach(id => { const e = $(id); if (e) obsTexto.observe(e, { childList: true, characterData: true, subtree: true }); });
    const obsPagina = new MutationObserver(paginaMudou);
    secoes().forEach(s => obsPagina.observe(s, { attributes: true, attributeFilter: ['style', 'class'] }));
    const login = $('login-screen');
    if (login) new MutationObserver(() => { if (!logado()) { fecharCaixa(); esconderDica(); } agendar(); }).observe(login, { attributes: true, attributeFilter: ['style'] });
    document.addEventListener('fc:page', paginaMudou);
    document.addEventListener('fc:dashboard', agendar);
    main.addEventListener('scroll', agendar, { passive: true });
    window.addEventListener('resize', agendar);
    if ('ResizeObserver' in window) { const ro = new ResizeObserver(agendar); ro.observe(main); secoes().forEach(s => ro.observe(s)); if ($('app-topbar')) ro.observe($('app-topbar')); }
    window.addEventListener('beforeprint', mostrarTudo);
    paginaAntes = paginaAtual();
    agendar();
  }

  window.abrirPaleta = abrirPaletaInterna;
  window.abrirAtalhos = abrirAtalhosInterno;
  try { ligar(); } catch (e) { console.error('Experiência:', e); }
  try { iniciarAbertura(); } catch (e) { console.error('Abertura:', e); aberturaFora = true; document.documentElement.setAttribute('data-xp', '1'); const t = $('xp-abertura'); if (t) t.remove(); }
})();
