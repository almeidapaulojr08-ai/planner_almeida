// FinançasCasal — 12c-inteligencia.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.

// ─── INTELIGÊNCIA (saúde financeira, alertas, resumo, assinaturas, busca) ─────
// SÓ LEITURA: nada aqui altera S, grava no Firebase ou mexe na tela. Todas respeitam titularFilter e
// nunca lançam exceção (dado faltando = item ignorado).
//   calcSaudeFinanceira(ym), gerarAlertas(), resumoExecutivo(ym) → textos prontos pra innerHTML
//   detectarAssinaturas(), buscarGlobal(q, limite)              → textos CRUS (quem desenha escapa)
// Mesmos cortes de renderInsights/calcProjecao: despesa acima de R$ 10 mil e receita acima de
// R$ 20 mil são eventuais (compra da casa, venda de bem) e não contam como dia a dia.
const INT_TETO_DESP = 10000, INT_TETO_REC = 20000;
const INT_MAX_ALERTAS = 12;
// Contas da casa, escola, impostos: recorrentes, mas não são assinatura que dá pra cancelar
const INT_NAO_ASSINATURA = /\b(aluguel|condominio|escola|creche|mensalidade escolar|luz|energia|agua|gas|iptu|ipva|imposto|impostos|financiamento|emprestimo|consorcio|poupanca|mesada|pensao)\b/;

function _intTenta(fn, padrao) {
  try { return fn(); } catch (e) { console.warn('[inteligencia]', e && e.message); return padrao; }
}

// normDesc é cara (Unicode + regex) e as descrições se repetem muito: guarda o resultado por texto
const _intNormCache = new Map();
function _intNorm(s) {
  const k = String(s || '');
  let v = _intNormCache.get(k);
  if (v === undefined) {
    if (_intNormCache.size > 8000) _intNormCache.clear();
    v = normDesc(k);
    _intNormCache.set(k, v);
  }
  return v;
}

function _intValor(t) { const v = Number(amountBrl(t)); return Number.isFinite(v) ? v : 0; }
function _intLista(v) { return Array.isArray(v) ? v.filter(x => x && typeof x === 'object') : []; }
function _intParcelada(t) { return !!(t.parcela || t.parcelaTotal || /\(\d+\/\d+\)\s*$/.test(t.desc || '')); }
function _intDias(de, ate) { return Math.round((new Date(ate + 'T12:00:00') - new Date(de + 'T12:00:00')) / 864e5); }
function _intSomaDias(ymd, n) { const d = new Date(ymd + 'T12:00:00'); d.setDate(d.getDate() + n); return hojeLocal(d); }
function _intNomeMes(ym) { return MESES_FULL[parseInt(ym.slice(5, 7)) - 1].toLowerCase(); }
function _intDDMM(ymd) { return `${ymd.slice(8, 10)}/${ymd.slice(5, 7)}`; }
function _intPlural(n, um, varios) { return `${n} ${n === 1 ? um : varios}`; }
function _intPct(v) { return `${Math.round(v * 100)}%`; }
function _intTxt(s, max = 42) { const x = String(s || '').trim() || 'Sem descrição'; return escapeHtml(x.length > max ? x.slice(0, max - 1) + '…' : x); }
function _intNomes(lista, max = 3) {
  const nomes = lista.slice(0, max).map(n => _intTxt(n, 28));
  return nomes.join(', ') + (lista.length > max ? ` e mais ${lista.length - max}` : '');
}
function _intQuando(dias) {
  if (dias < 0) return `venceu há ${_intPlural(-dias, 'dia', 'dias')}`;
  return dias === 0 ? 'vence hoje' : dias === 1 ? 'vence amanhã' : `vence em ${dias} dias`;
}

// Uma passada nos lançamentos → totais por mês. Tudo que vem depois lê daqui.
function _intBase() {
  const cfg = S.settings || {};
  const nome = titularFilter === 'ambos' ? null : (titularFilter === 'paulo' ? cfg.u1 : cfg.u2);
  const hoje = hojeLocal(), agora = new Date();
  const b = {
    nome, hoje, ymHoje: hoje.slice(0, 7), dia: agora.getDate(),
    diasMes: new Date(agora.getFullYear(), agora.getMonth() + 1, 0).getDate(),
    txs: [], meses: new Map(), rendaPorUser: new Map(), temPendente: false,
    contas: _intLista(S.contasFixas).filter(c => !nome || c.user === nome),
    cartoes: _intLista(S.accounts).filter(a => a.accountType === 'cartao' && (!nome || a.owner === nome)),
  };
  for (const t of _intLista(S.transactions)) {
    if (typeof t.date !== 'string' || !/^\d{4}-\d{2}-\d{2}/.test(t.date)) continue;
    const ym = t.date.slice(0, 7), v = _intValor(t), doTitular = !nome || t.user === nome;
    const recNormal = t.type === 'receita' && !t.isTransfer && !isPgtoFatura(t) && t.category !== 'Venda de bem' && v <= INT_TETO_REC;
    if (recNormal) {
      const porMes = b.rendaPorUser.get(t.user) || {};
      porMes[ym] = (porMes[ym] || 0) + v;
      b.rendaPorUser.set(t.user, porMes);
    }
    if (!doTitular) continue;
    b.txs.push(t);
    if (t.pago === false) b.temPendente = true;
    let m = b.meses.get(ym);
    if (!m) b.meses.set(ym, m = { n: 0, rec: 0, recNormal: 0, gasto: 0, gastoNormal: 0, gastoAteHoje: 0, cats: {} });
    m.n++;
    if (t.type === 'receita' && !t.isTransfer) { m.rec += v; if (recNormal) m.recNormal += v; }
    else if (t.type === 'despesa' && !t.isTransfer && !isExcludedFromChart(t)) {
      m.gasto += v;
      const cat = t.category || 'Outros';
      m.cats[cat] = (m.cats[cat] || 0) + v;
      if (v <= INT_TETO_DESP) { m.gastoNormal += v; if (t.date <= hoje) m.gastoAteHoje += v; }
    }
  }
  return b;
}

// Últimos n meses FECHADOS terminando em ym (mês corrente ou futuro recua pro último fechado)
function _intMesesFechados(b, ym, n) {
  const fim = ym >= b.ymHoje ? ymShift(b.ymHoje, -1) : ym;
  return Array.from({ length: n }, (_, i) => ymShift(fim, i - n + 1));
}

// Renda mensal típica (6 meses fechados). O ajuste manual da projeção é do casal: só vale sem filtro.
function _intRenda(b) {
  const manual = b.nome ? 0 : (parseFloat((S.settings || {}).rendaMensal) || 0);
  if (manual > 0) return manual;
  return valorTipico(_intMesesFechados(b, b.ymHoje, 6).map(k => (b.meses.get(k) || {}).recNormal || 0));
}
function _intRendaDe(b, user) {
  const porMes = b.rendaPorUser.get(user);
  return porMes ? valorTipico(_intMesesFechados(b, b.ymHoje, 6).map(k => porMes[k] || 0)) : 0;
}

// Ritmo do mês: mesma conta do card "Ritmo do mês" (renderInsights)
function _intRitmo(b, ym) {
  const m = b.meses.get(ym) || { gasto: 0, gastoNormal: 0, gastoAteHoje: 0 };
  const ant = [1, 2, 3].map(i => (b.meses.get(ymShift(ym, -i)) || {}).gastoNormal || 0).filter(g => g > 0);
  const media = ant.length ? ant.reduce((s, g) => s + g, 0) / ant.length : 0;
  const proj = ym === b.ymHoje ? Math.max(m.gastoAteHoje / b.dia * b.diasMes, m.gastoNormal) : m.gastoNormal;
  return { gasto: m.gasto, media, proj, dif: media > 0 ? (proj - media) / media : null };
}

// Orçamento do mês: planejado x realizado, igual à tela Orçamento.
function _intOrcamento(b, ym) {
  const [ano, mes] = ym.split('-').map(Number), planos = new Map();
  Object.keys(S.catOrcGroup || {}).forEach(cat => {
    const plano = Number((S.budget || {})[getBudgetKey(ano, mes - 1, cat)]) || 0;
    if (plano > 0) planos.set(cat, { cat, plano, real: 0, avulso: 0 });
  });
  if (!planos.size) return [];
  for (const t of b.txs) {
    if (t.type !== 'despesa' || !t.date.startsWith(ym)) continue;
    const p = planos.get(t.category);
    if (!p) continue;
    const v = _intValor(t);
    p.real += v;
    if (t.date <= b.hoje && !t.recorrente && !_intParcelada(t)) p.avulso += v;
  }
  // Só o gasto avulso é extrapolado: conta fixa já paga não se repete no mês
  return [...planos.values()].map(p => ({ ...p, proj: ym === b.ymHoje ? p.real - p.avulso + Math.max(p.avulso, p.avulso / b.dia * b.diasMes) : p.real }));
}

// Contas e faturas em aberto, do mês passado ao próximo. Situação vem de vencCelula (tela Vencimentos).
// → [{ tipo: 'fatura'|'conta', id, nome, valor, total, venc, dias, ym, status, cartao }]
function _intCompromissos(b) {
  const itens = [], cobertos = new Set();
  const yms = [-1, 0, 1].map(k => ymShift(b.ymHoje, k));
  b.cartoes.forEach(c => _intTenta(() => {
    const fixa = b.contas.find(x => x.tipo === 'cartao' && x.cartaoId === c.id) || {};
    const conta = { tipo: 'cartao', cartaoId: c.id, dia: parseInt(fixa.dia) || parseInt(c.vence) || 10 };
    yms.forEach(ym => {
      const cel = vencCelula(conta, ym);
      if (!['aberto', 'atrasado', 'parcial'].includes(cel.status)) return;
      const valor = cel.status === 'parcial' ? cel.total - cel.pago : txByTitular(cel.txs).reduce((s, t) => s + _intValor(t), 0);
      if (!(valor > 0.01)) return;
      itens.push({ tipo: 'fatura', id: `${c.id}-${ym}`, nome: (BANKS[c.bank] || {}).name || c.label || 'Cartão', valor, total: cel.total, venc: cel.venc, dias: _intDias(b.hoje, cel.venc), ym, status: cel.status, cartao: c });
    });
  }));
  const porMes = yms.map(ym => b.txs.filter(t => t.date.startsWith(ym)));
  b.contas.filter(c => c.tipo !== 'cartao').forEach(c => _intTenta(() => {
    const cels = yms.map((ym, i) => ({ ym, cel: vencCelula(c, ym, porMes[i]) }));
    cels.forEach(({ ym, cel }, i) => {
      if (!cel.venc) return;
      cel.txs.forEach(t => cobertos.add(t));
      const base = { tipo: 'conta', id: `${c.id}-${ym}`, nome: c.nome, venc: cel.venc, dias: _intDias(b.hoje, cel.venc), ym };
      if (cel.status === 'aberto' || cel.status === 'atrasado') {
        const valor = cel.txs.filter(t => t.pago === false).reduce((s, t) => s + _intValor(t), 0);
        itens.push({ ...base, valor, total: cel.total, status: cel.status });
      } else if (cel.status === 'vazio' && i > 0 && cels[i - 1].cel.status !== 'vazio') {
        itens.push({ ...base, valor: 0, total: 0, status: 'sem-lancamento' });   // veio mês passado, ainda não neste
      }
    });
  }));
  const de = _intSomaDias(b.hoje, -60), ate = _intSomaDias(b.hoje, 31);
  for (const t of b.txs) {
    if (t.pago !== false || t.type !== 'despesa' || t.formaPgto === 'credito' || t.isTransfer || t.date < de || t.date > ate || isPgtoFatura(t) || cobertos.has(t)) continue;
    const venc = t.date.slice(0, 10), dias = _intDias(b.hoje, venc), valor = _intValor(t);
    if (valor > 0) itens.push({ tipo: 'conta', id: String(t.id || venc), nome: t.desc, valor, total: valor, venc, dias, ym: venc.slice(0, 7), status: dias < 0 ? 'atrasado' : 'aberto' });
  }
  return itens.sort((a, z) => a.dias - z.dias);
}
function _intAtrasados(itens) { return itens.filter(i => i.status === 'atrasado' && i.dias < 0); }

// ─── SAÚDE FINANCEIRA ─────────────────────────────────────────────────────────
// Fator sem dado fica fora da lista e do denominador: score = pontos / máximo disponível.
function calcSaudeFinanceira(ym) {
  const vazio = { score: null, nivel: 'Sem dados', fatores: [] };
  return _intTenta(() => {
    const b = _intBase();
    let ref = String(ym || '');
    if (/^\d{4}$/.test(ref)) ref += '-12';                       // visão anual do dashboard
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(ref) || ref > b.ymHoje) ref = b.ymHoje;
    const fatores = [];
    const add = (nome, max, fracao, detalhe) => {
      if (Number.isFinite(fracao)) fatores.push({ nome, pontos: Math.round(Math.max(0, Math.min(1, fracao)) * max), max, detalhe });
    };
    const janela = _intMesesFechados(b, ref, 3);
    const fechados = janela.map(k => ({ k, ...(b.meses.get(k) || {}) })).filter(m => m.recNormal > 0 && m.gastoNormal > 0);
    const periodo = fechados.length ? (fechados.length === 1 ? _intNomeMes(fechados[0].k) : `${_intNomeMes(fechados[0].k)} a ${_intNomeMes(fechados[fechados.length - 1].k)}`) : '';
    const rec = fechados.reduce((s, m) => s + m.recNormal, 0), gasto = fechados.reduce((s, m) => s + m.gastoNormal, 0);
    const renda = _intRenda(b);

    _intTenta(() => {   // 20% guardado = nota cheia
      if (!fechados.length) return;
      const taxa = (rec - gasto) / rec;
      add('Taxa de poupança', 25, taxa / 0.2, taxa >= 0 ? `Sobrou ${_intPct(taxa)} da renda (${periodo})` : `Gastos ${_intPct(-taxa)} acima da renda (${periodo})`);
    });
    _intTenta(() => {   // até 30% da renda = nota cheia; 70% ou mais = zero
      if (!b.cartoes.length || !fechados.length) return;
      const ids = new Set(b.cartoes.map(c => c.id)), meses = new Set(fechados.map(m => m.k));
      let total = 0, n = 0;
      for (const t of b.txs) {
        if (t.type !== 'despesa' || t.formaPgto !== 'credito' || !ids.has(t.accountId)) continue;
        const v = _intValor(t);
        if (v <= INT_TETO_DESP && meses.has(getTxFaturaRef(t))) { total += v; n++; }
      }
      if (!n) return;
      const peso = Math.max(0, total / rec);
      add('Peso das faturas', 20, (0.7 - peso) / 0.4, `Cartões consomem ${_intPct(peso)} da renda (ideal: até 30%)`);
    });
    _intTenta(() => {   // só o que dá pra resgatar rápido; 6 meses de gasto = nota cheia
      const invs = _intLista(S.investments).filter(i => !b.nome || i.titular === b.nome);
      const gastoMes = valorTipico(fechados.map(m => m.gastoNormal));
      if (!invs.length || !gastoMes) return;
      const liquido = invs.filter(i => i.tipo === 'reserva' || i.tipo === 'renda_fixa').reduce((s, i) => s + (Number(calcValorAtual(i)) || 0), 0);
      const meses = liquido / gastoMes;
      add('Reserva de emergência', 20, meses / 6, `Reserva e renda fixa cobrem ${meses.toFixed(1).replace('.', ',')} ${meses >= 0.95 && meses < 1.05 ? 'mês' : 'meses'} de gasto (meta: 6)`);
    });
    _intTenta(() => {   // só há registro confiável de atraso no mês atual e no anterior
      if (ref < ymShift(b.ymHoje, -1) || (!b.contas.length && !b.temPendente)) return;
      const n = _intAtrasados(_intCompromissos(b)).filter(i => i.ym <= ref).length;
      add('Contas em dia', 15, 1 - n / 3, n ? `${_intPlural(n, 'conta vencida', 'contas vencidas')} sem pagamento registrado` : 'Nenhuma conta vencida em aberto');
    });
    _intTenta(() => {   // mês em andamento não prova aderência: usa o último fechado; senão, só a partir do dia 10.
                        // A meta é do casal: com um titular filtrado, metade do gasto pareceria "dentro"
      if (b.nome) return;
      const fechado = ref === b.ymHoje ? ymShift(ref, -1) : ref;
      let mes = fechado, cats = _intOrcamento(b, fechado);
      if (!cats.length && ref === b.ymHoje && b.dia >= 10) { mes = ref; cats = _intOrcamento(b, ref); }
      if (!cats.length) return;
      const dentro = cats.filter(c => c.real <= c.plano).length;
      add('Orçamento', 10, dentro / cats.length, `${dentro} de ${_intPlural(cats.length, 'categoria', 'categorias')} dentro do planejado em ${_intNomeMes(mes)}`);
    });
    _intTenta(() => {   // até 15% da renda = nota cheia; 50% ou mais = zero
      const dividas = _intLista(S.debts).filter(d => !b.nome || d.titular === b.nome);
      if (!dividas.length || !renda) return;
      const mensal = dividas.filter(d => d.status !== 'paga').reduce((s, d) => s + (Number(d.parcelaAmount) || 0), 0);
      const peso = mensal / renda;
      add('Dívidas', 10, (0.5 - peso) / 0.35, mensal > 0 ? `Parcelas somam ${_intPct(peso)} da renda (ideal: até 15%)` : 'Todas as dívidas quitadas');
    });

    const max = fatores.reduce((s, f) => s + f.max, 0);
    if (max < 40) return { ...vazio, fatores };                  // pouco dado: nota seria chute
    const score = Math.round(fatores.reduce((s, f) => s + f.pontos, 0) / max * 100);
    return { score, nivel: score >= 80 ? 'Excelente' : score >= 60 ? 'Boa' : score >= 40 ? 'Atenção' : 'Crítica', fatores };
  }, vazio);
}

// ─── ALERTAS ──────────────────────────────────────────────────────────────────
// Valores em dinheiro ficam só em `detalhe` (quem desenha põe a classe hv nele).
function gerarAlertas() {
  return _intTenta(() => {
    const b = _intBase(), out = [];
    const add = (id, nivel, titulo, detalhe, page, icone) => out.push({ id, nivel, titulo, detalhe, page, icone });
    const itens = _intTenta(() => _intCompromissos(b), []);
    const faturas = itens.filter(i => i.tipo === 'fatura'), contas = itens.filter(i => i.tipo === 'conta');

    // 1. Contas vencidas / vencendo: até 2 viram alertas próprios, mais que isso vira um só
    const agrupar = (lista, prefixo, nivel, tituloGrupo) => {
      if (!lista.length) return;
      if (lista.length <= 2) return lista.forEach(i => add(`${prefixo}-${i.id}`, nivel, `${_intTxt(i.nome)} ${_intQuando(i.dias)}`, `${brl(i.valor)} · vencimento ${_intDDMM(i.venc)}`, 'vencimentos', 'vencimentos'));
      add(`${prefixo}-grupo-${b.hoje}`, nivel, tituloGrupo(lista.length), `${_intNomes(lista.map(i => i.nome))} · total ${brl(lista.reduce((s, i) => s + i.valor, 0))}`, 'vencimentos', 'vencimentos');
    };
    _intTenta(() => {
      agrupar(_intAtrasados(contas), 'conta-vencida', 'critico', n => `${n} contas vencidas em aberto`);
      agrupar(contas.filter(i => i.status === 'aberto' && i.dias >= 0 && i.dias <= 5), 'conta-vence', 'atencao', n => `${n} contas vencem nos próximos 5 dias`);
      const sem = contas.filter(i => i.status === 'sem-lancamento' && i.dias <= 5 && i.dias > -31);
      if (sem.length) add(`conta-sem-lancamento-${b.ymHoje}`, 'info', sem.length === 1 ? `${_intTxt(sem[0].nome)}: sem lançamento neste mês` : `${sem.length} contas fixas sem lançamento neste mês`,
        sem.length === 1 ? `Vencimento ${_intDDMM(sem[0].venc)}. Já foi paga ou ainda falta lançar?` : `${_intNomes(sem.map(i => i.nome))}. Já foram pagas ou falta lançar?`, 'vencimentos', 'vencimentos');
    });

    // 2. Faturas: um alerta por cartão junta prazo e peso na renda
    _intTenta(() => {
      _intAtrasados(faturas).forEach(f => add(`fatura-vencida-${f.id}`, 'critico', `Fatura ${_intTxt(f.nome)} ${_intQuando(f.dias)}`, `${brl(f.valor)} sem pagamento registrado`, 'vencimentos', 'contas'));
      // Paga em parte: só se o resto não foi parcelado numa fatura seguinte
      const parcelou = (cartaoId, ym) => b.txs.some(t => t.accountId === cartaoId && isParcelamentoFatura(t) && getTxFaturaRef(t) > ym);
      faturas.filter(f => f.status === 'parcial' && f.dias < 0 && f.dias >= -45 && !parcelou(f.cartao.id, f.ym))
        .forEach(f => add(`fatura-parcial-${f.id}`, 'atencao', `Fatura ${_intTxt(f.nome)} de ${_intNomeMes(f.ym)} paga em parte`, `Faltam ${brl(f.valor)} de ${brl(f.total)}. Saldo em aberto costuma cair no rotativo`, 'vencimentos', 'contas'));
      const vistos = new Set();
      faturas.filter(f => f.dias >= 0).forEach(f => {
        if (vistos.has(f.cartao.id)) return;
        vistos.add(f.cartao.id);
        const renda = _intRendaDe(b, f.cartao.owner), peso = renda > 0 ? f.valor / renda : 0;
        const pesoTxt = peso > 0.3 ? ` · ${_intPct(peso)} da renda de ${_intTxt(f.cartao.owner)} (ideal: até 30%)` : '';
        if (f.dias <= 7) add(`fatura-vence-${f.id}`, 'atencao', `Fatura ${_intTxt(f.nome)} ${_intQuando(f.dias)}`, `${brl(f.valor)}${pesoTxt}`, 'vencimentos', 'contas');
        else if (peso > 0.3) add(`fatura-peso-${f.id}`, 'atencao', `Fatura ${_intTxt(f.nome)} de ${_intNomeMes(f.ym)} está pesada`, `${brl(f.valor)}${pesoTxt}`, 'vencimentos', 'contas');
      });
    });
    _intTenta(() => {
      const parc = b.txs.filter(t => isParcelamentoFatura(t) && getTxFaturaRef(t) === b.ymHoje);
      if (parc.length) add(`parcelamento-${b.ymHoje}`, 'atencao', 'Fatura parcelada em andamento', `${brl(parc.reduce((s, t) => s + _intValor(t), 0))} neste mês. Os juros são altos: quitar antes costuma valer a pena`, 'dashboard', 'contas');
    });

    // 3. Dívida marcada como atrasada
    _intTenta(() => _intLista(S.debts).filter(d => d.status === 'atrasada' && (!b.nome || d.titular === b.nome)).slice(0, 2)
      .forEach(d => add(`divida-${d.id}`, 'critico', `Dívida atrasada: ${_intTxt(d.desc)}`, d.parcelaAmount ? `Parcela de ${brl(Number(d.parcelaAmount))}` : 'Confira na tela Dívidas', 'dividas', 'dividas')));

    // 4. Orçamento: estourado e a caminho
    _intTenta(() => {
      const cats = _intOrcamento(b, b.ymHoje);
      const est = cats.filter(c => c.real > c.plano).sort((x, y) => (y.real - y.plano) - (x.real - x.plano));
      if (est.length) add(`orcamento-estourado-${b.ymHoje}`, 'atencao', est.length === 1 ? `Orçamento de ${_intTxt(est[0].cat)} estourado` : `Orçamento estourado em ${est.length} categorias`,
        est.length === 1 ? `${brl(est[0].real)} de ${brl(est[0].plano)} planejados` : `Maior excesso: ${_intTxt(est[0].cat)} (+${brl(est[0].real - est[0].plano)})`, 'orcamento', 'orcamento');
      const cam = b.dia < 7 ? [] : cats.filter(c => c.real <= c.plano && c.real >= c.plano * 0.6 && c.proj > c.plano * 1.1);
      if (cam.length) add(`orcamento-ritmo-${b.ymHoje}`, 'info', cam.length === 1 ? `${_intTxt(cam[0].cat)} deve passar do orçamento` : `${cam.length} categorias devem passar do orçamento`,
        cam.length === 1 ? `${brl(cam[0].real)} de ${brl(cam[0].plano)}; no ritmo atual fecha em ${brl(cam[0].proj)}` : _intNomes(cam.map(c => c.cat)), 'orcamento', 'orcamento');
    });

    // 5. Projeção negativa (mesma conta do card de projeção) e dois meses seguidos no vermelho
    _intTenta(() => {
      const neg = ((calcProjecao(b.ymHoje) || {}).rows || []).find(r => r.res < 0);
      if (neg) add(`projecao-${neg.k}`, neg.acum < 0 ? 'critico' : 'atencao', `${MESES_FULL[parseInt(neg.k.slice(5, 7)) - 1]} projetado no negativo`,
        `Faltariam ${brl(-neg.res)}: entradas de ${brl(neg.entradas)}, saídas de ${brl(neg.saidas)}`, 'dashboard', 'graficos');
    });
    const [ant2, ant1] = [-2, -1].map(k => ({ k: ymShift(b.ymHoje, k), ...(b.meses.get(ymShift(b.ymHoje, k)) || {}) }));
    _intTenta(() => {
      if ([ant1, ant2].every(m => m.recNormal > 0 && m.gastoNormal > m.recNormal)) add(`vermelho-${ant1.k}`, 'atencao', 'Dois meses seguidos gastando mais do que entrou',
        `${_intNomeMes(ant2.k)}: ${brl(ant2.gastoNormal - ant2.recNormal)} · ${_intNomeMes(ant1.k)}: ${brl(ant1.gastoNormal - ant1.recNormal)} acima da renda`, 'graficos', 'graficos');
    });

    // 6. Assinatura que subiu nos últimos 2 meses
    const assin = _intTenta(() => _intAssinaturas(b), []);
    _intTenta(() => {
      const subiu = assin.filter(a => a.aumentoPct >= 5 && a.ultimoValor - a.valorAnterior >= 2 && a.mudouEm >= _intSomaDias(b.hoje, -62)).sort((x, y) => (y.ultimoValor - y.valorAnterior) - (x.ultimoValor - x.valorAnterior));
      if (subiu.length === 1) add(`assinatura-${subiu[0].chave}`, 'info', `${_intTxt(subiu[0].nome)} ficou ${Math.round(subiu[0].aumentoPct)}% mais cara`, `De ${brl(subiu[0].valorAnterior)} para ${brl(subiu[0].ultimoValor)} por mês`, 'historico', 'refresh');
      else if (subiu.length) add(`assinaturas-${b.ymHoje}`, 'info', `${subiu.length} assinaturas ficaram mais caras`, `${_intNomes(subiu.map(a => a.nome))} · +${brl(subiu.reduce((s, a) => s + a.ultimoValor - a.valorAnterior, 0))} por mês`, 'historico', 'refresh');
    });

    // 7. Lançamentos recentes: valor fora do padrão da loja e possível repetido
    _intTenta(() => {
      const deFora = _intSomaDias(b.hoje, -10), deDup = _intSomaDias(b.hoje, -15), deHist = _intSomaDias(b.hoje, -365);
      const lojas = new Map();
      for (const t of b.txs) {
        if (t.type !== 'despesa' || t.isTransfer || t.date > b.hoje || t.date < deHist || !t.desc || _intParcelada(t) || isExcludedFromChart(t)) continue;
        const v = _intValor(t);
        if (v <= 0) continue;
        const k = _intNorm(t.desc);
        let l = lojas.get(k);
        if (!l) lojas.set(k, l = []);
        l.push({ t, v });
      }
      const fixas = new Set(assin.map(a => _intNorm(a.nome))), fora = [], dups = [];
      lojas.forEach((l, k) => {
        if (l.length < 2) return;
        const antigos = l.filter(x => x.t.date < deFora).map(x => x.v).sort((x, y) => x - y);
        if (antigos.length >= 4 && !fixas.has(k)) {
          const med = antigos[Math.floor(antigos.length / 2)];
          l.forEach(x => { if (x.t.date >= deFora && x.v > med * 2.5 && x.v - med > 100) fora.push({ ...x, med }); });
        }
        // Mesmo dia, valor, conta e titular. Loja que já repetia assim antes é hábito, não engano.
        const vistos = new Map();
        let habito = false;
        const novos = [];
        l.forEach(x => {
          const ch = `${x.t.date}|${x.v.toFixed(2)}|${x.t.accountId}|${x.t.user}`, n = (vistos.get(ch) || 0) + 1;
          vistos.set(ch, n);
          if (n === 2) { if (x.t.date >= deDup) novos.push(x); else habito = true; }
        });
        if (!habito) dups.push(...novos.filter(x => x.v >= 20));
      });
      fora.sort((x, y) => (y.v - y.med) - (x.v - x.med)).slice(0, 2).forEach(x => add(`fora-padrao-${x.t.id}`, 'info', `${_intTxt(x.t.desc)}: valor acima do costume`, `${brl(x.v)} em ${_intDDMM(x.t.date)}; o normal nessa loja é ${brl(x.med)}`, 'historico', 'search'));
      if (dups.length) add(`repetido-${dups.map(x => x.t.id).join('-').slice(0, 60)}`, 'info', dups.length === 1 ? 'Lançamento repetido? Vale conferir' : `${dups.length} lançamentos repetidos? Vale conferir`,
        dups.length === 1 ? `${_intTxt(dups[0].t.desc)}, ${brl(dups[0].v)}, duas vezes em ${_intDDMM(dups[0].t.date)}` : _intNomes(dups.map(x => x.t.desc)), 'historico', 'search');
    });

    // 8. Boas notícias
    _intTenta(() => {
      if (ant1.recNormal > 0 && ant1.gastoNormal > 0) {
        const taxa = (ant1.recNormal - ant1.gastoNormal) / ant1.recNormal;
        if (taxa >= 0.2) add(`poupanca-${ant1.k}`, 'positivo', `${MESES_FULL[parseInt(ant1.k.slice(5, 7)) - 1]} fechou com ${_intPct(taxa)} de sobra`, `${brl(ant1.recNormal - ant1.gastoNormal)} a mais de entradas do que de gastos`, 'graficos', 'investimentos');
      }
      const r = _intRitmo(b, b.ymHoje);
      if (b.dia >= 10 && r.dif !== null && r.dif <= -0.1 && r.gasto > 0) add(`ritmo-${b.ymHoje}`, 'positivo', `Gastos ${_intPct(-r.dif)} abaixo da média`, `No ritmo atual o mês fecha em ${brl(r.proj)}; a média é ${brl(r.media)}`, 'dashboard', 'graficos');
      const fim = b.txs.filter(t => { const m = t.date.startsWith(b.ymHoje) && /^(\d+)\/(\d+)$/.exec(t.parcela || ''); return m && m[1] === m[2] && parseInt(m[2]) > 1; });
      if (fim.length) add(`parcelas-${b.ymHoje}`, 'positivo', `${_intPlural(fim.length, 'parcelamento termina', 'parcelamentos terminam')} neste mês`, `Alívio de ${brl(fim.reduce((s, t) => s + _intValor(t), 0))} por mês a partir do próximo`, 'historico', 'historico');
    });

    const peso = { critico: 0, atencao: 1, info: 2, positivo: 3 };
    return out.map((a, i) => ({ a, i })).sort((x, y) => peso[x.a.nivel] - peso[y.a.nivel] || x.i - y.i).slice(0, INT_MAX_ALERTAS).map(x => x.a);
  }, []);
}

// ─── RESUMO EXECUTIVO ─────────────────────────────────────────────────────────
// Entradas = card Receitas; gastos = card Ritmo/Gasto do mês (sem pagamento de fatura e transferências).
function resumoExecutivo(ym) {
  const padrao = 'Ainda não há lançamentos suficientes para um resumo.';
  return _intTenta(() => {
    const b = _intBase(), din = v => `<b class="hv">${brl(v)}</b>`;
    let ref = String(ym || b.ymHoje);
    const anual = /^\d{4}$/.test(ref);
    if (!anual && !/^\d{4}-(0[1-9]|1[0-2])$/.test(ref)) ref = b.ymHoje;
    const meses = [...b.meses.entries()].filter(([k]) => k.startsWith(ref)).map(([, m]) => m);
    const tot = { rec: 0, recNormal: 0, gasto: 0, cats: {} };
    meses.forEach(m => {
      tot.rec += m.rec; tot.recNormal += m.recNormal; tot.gasto += m.gasto;
      Object.keys(m.cats).forEach(c => { tot.cats[c] = (tot.cats[c] || 0) + m.cats[c]; });
    });
    const quando = anual ? `Em ${ref}` : `Em ${_intNomeMes(ref)}${ref.slice(0, 4) === b.hoje.slice(0, 4) ? '' : ' de ' + ref.slice(0, 4)}`;
    if (!tot.rec && !tot.gasto) return b.txs.length ? `${quando} ainda não há lançamentos.` : padrao;

    const eventual = tot.rec - tot.recNormal;
    let f1 = `${quando} entraram ${din(tot.rec)}${eventual > 0.01 ? ` (${din(eventual)} de entradas eventuais)` : ''} e os gastos somam ${din(tot.gasto)}`;
    const atual = ref === b.ymHoje;
    if (!anual && ref <= b.ymHoje) {
      const r = _intRitmo(b, ref);
      if (atual && b.dia < 7) f1 += ' até agora';                // cedo demais pra comparar ritmo
      else if (r.dif !== null) f1 += Math.abs(r.dif) < 0.03 ? ', em linha com a média dos 3 meses anteriores' : `, ${atual ? 'em ritmo ' : ''}${_intPct(Math.abs(r.dif))} ${r.dif > 0 ? 'acima' : 'abaixo'} da média dos 3 meses anteriores`;
    }
    const frases = [f1 + '.'];
    const top = Object.entries(tot.cats).sort((x, y) => y[1] - x[1])[0];
    if (top && top[1] > 0 && tot.gasto > 0) frases.push(`A maior categoria é ${_intTxt(top[0])}, com ${din(top[1])} (${_intPct(top[1] / tot.gasto)} do total).`);
    if (atual) {
      const itens = _intTenta(() => _intCompromissos(b), []), atras = _intAtrasados(itens);
      const prox = itens.find(i => i.dias >= 0 && i.status === 'aberto' && i.valor > 0);
      if (atras.length) frases.push(`Há ${_intPlural(atras.length, 'vencimento em atraso', 'vencimentos em atraso')}, somando ${din(atras.reduce((s, i) => s + i.valor, 0))}.`);
      else if (prox) frases.push(`Próximo vencimento: ${prox.tipo === 'fatura' ? 'fatura ' : ''}${_intTxt(prox.nome)}, ${din(prox.valor)} em ${_intDDMM(prox.venc)}.`);
    }
    return frases.join(' ');
  }, padrao);
}

// ─── ASSINATURAS ──────────────────────────────────────────────────────────────
// Mesma descrição e titular, uma vez por mês, em 3+ meses, valor estável (no máximo um reajuste
// acima de 10% nas últimas 6 cobranças) e cobrada nos últimos 45 dias. Lançamento futuro não conta.
function _intAssinaturas(b) {
  const grupos = new Map();
  for (const t of b.txs) {
    if (t.type !== 'despesa' || t.isTransfer || t.date > b.hoje || !t.desc || _intParcelada(t) || isExcludedFromChart(t)) continue;
    const v = _intValor(t);
    if (v <= 0 || v > INT_TETO_DESP) continue;
    const k = _intNorm(t.desc) + '|' + (t.user || '');
    let g = grupos.get(k);
    if (!g) grupos.set(k, g = []);
    g.push(t);
  }
  const limite = _intSomaDias(b.hoje, -45), out = [];
  grupos.forEach((g, chave) => {
    if (g.length < 3) return;
    g.sort((x, y) => (x.date < y.date ? -1 : x.date > y.date ? 1 : 0));
    const ult = g[g.length - 1];
    if (ult.date < limite) return;
    if (INT_NAO_ASSINATURA.test(_intNorm(`${ult.category || ''} ${ult.subcategory || ''} ${ult.desc}`))) return;
    const serie = g.slice(-6);
    if (new Set(serie.map(t => t.date.slice(0, 7))).size < Math.max(3, serie.length - 1)) return;
    const espacos = serie.slice(1).map((t, i) => _intDias(serie[i].date.slice(0, 10), t.date.slice(0, 10))).sort((x, y) => x - y);
    const tipicoDias = espacos[Math.floor(espacos.length / 2)];
    if (tipicoDias < 24 || tipicoDias > 37) return;
    // Em dólar compara na moeda original: câmbio não é reajuste
    const moeda = t => t.currency || 'BRL', mesmaMoeda = serie.every(t => moeda(t) === moeda(ult));
    const val = t => mesmaMoeda ? Number(t.amount) : _intValor(t);
    const varia = serie.slice(1).map((t, i) => val(t) / val(serie[i]) - 1);
    if (varia.some(x => Math.abs(x) > 1)) return;                // mais que dobrou: é compra avulsa, não reajuste
    const degraus = varia.filter(x => Math.abs(x) > 0.1).length;
    if (degraus > 1 || (degraus === 1 && serie.length < 4)) return;
    let i = varia.length - 1;
    while (i >= 0 && Math.abs(varia[i]) <= 0.01) i--;
    const ultimoValor = _intValor(ult), conta = _intLista(S.accounts).find(a => a.id === ult.accountId);
    out.push({
      nome: String(ult.desc).trim(), valorMensal: ultimoValor, valorAnual: Math.round(ultimoValor * 1200) / 100, ultimoValor,
      valorAnterior: i >= 0 ? _intValor(serie[i]) : ultimoValor, aumentoPct: i >= 0 ? Math.round(varia[i] * 1000) / 10 : 0,
      ultimaData: ult.date.slice(0, 10), conta: conta ? (conta.label || '') : '',
      mudouEm: i >= 0 ? serie[i + 1].date.slice(0, 10) : '', chave,
    });
  });
  return out.sort((x, y) => y.valorMensal - x.valorMensal);
}
function detectarAssinaturas() {
  return _intTenta(() => _intAssinaturas(_intBase()).map(({ mudouEm, chave, ...a }) => a), []);
}

// ─── BUSCA GLOBAL ─────────────────────────────────────────────────────────────
// Todas as palavras têm de bater (descrição, categoria, titular, conta, observação ou valor).
// Cadastros vêm antes, limitados à metade, pra não esconder lançamentos.
function buscarGlobal(q, limite = 8) {
  return _intTenta(() => {
    const busca = _intNorm(q), max = Math.max(1, parseInt(limite) || 8);
    if (!busca) return [];
    const termos = busca.split(' ');
    const nome = titularFilter === 'ambos' ? null : (titularFilter === 'paulo' ? S.settings.u1 : S.settings.u2);
    const bate = texto => termos.every(p => texto.includes(p));
    const nota = titulo => titulo === busca ? 3 : titulo.startsWith(busca) ? 2 : titulo.includes(busca) ? 1 : 0;
    const num = v => Number.isFinite(Number(v)) ? Number(v) : null;
    const contas = _intLista(S.accounts), rotulo = new Map(contas.map(a => [a.id, a.label || '']));
    const cad = [];
    const addCad = (tipo, id, titulo, sub, valor, page, extra = '') => {
      const t = _intNorm(titulo);
      if (titulo && bate(t + ' ' + _intNorm(extra))) cad.push({ nota: nota(t), r: { tipo, id: String(id || titulo), titulo: String(titulo), sub, valor, page } });
    };
    contas.filter(a => !nome || a.owner === nome).forEach(a => addCad('conta', a.id, a.label || (BANKS[a.bank] || {}).name, [a.accountType === 'cartao' ? 'Cartão' : 'Conta', a.owner].filter(Boolean).join(' · '), null, 'contas', (BANKS[a.bank] || {}).name));
    _intLista(S.debts).filter(d => !nome || d.titular === nome).forEach(d => {
      const saldo = d.sistema === 'price' || d.sistema === 'sac' ? calcSaldoDevedor(d) : Math.max(0, (d.totalAmount || 0) - (d.parcelasPagas || 0) * (d.parcelaAmount || 0));
      addCad('divida', d.id, d.desc, ['Dívida', d.titular].filter(Boolean).join(' · '), num(saldo), 'dividas', (BANKS[d.bank] || {}).name);
    });
    _intLista(S.investments).filter(i => !nome || i.titular === nome).forEach(i => addCad('investimento', i.id, i.desc, [(TIPO_INVEST[i.tipo] || {}).label || 'Investimento', i.titular].filter(Boolean).join(' · '), num(calcValorAtual(i)), 'investimentos', (TIPO_INVEST[i.tipo] || {}).label));
    // Não usar getCats(): sem customCats ela grava os padrões em S
    const cats = (S.customCats && S.customCats.despesa) || DEFAULT_CATS.despesa;
    Object.keys(cats).forEach(c => addCad('categoria', c, c, 'Categoria de despesa', null, 'categorias', (Array.isArray(cats[c]) ? cats[c] : []).join(' ')));
    cad.sort((x, y) => y.nota - x.nota);

    const lanc = [];
    for (const t of txByTitular(_intLista(S.transactions))) {
      const titulo = _intNorm(t.desc), v = _intValor(t), fixo = Math.abs(v).toFixed(2);
      if (!bate(`${titulo} ${_intNorm(t.category)} ${_intNorm(t.subcategory)} ${_intNorm(t.user)} ${_intNorm(rotulo.get(t.accountId))} ${_intNorm(t.notes)} ${fixo} ${fixo.replace('.', ',')}`)) continue;
      lanc.push({ nota: nota(titulo), t, v });
    }
    // Futuro (recorrentes já lançados) vai pro fim: quem busca quer o que aconteceu
    const hoje = hojeLocal(), d = x => String(x.t.date || ''), futuro = x => d(x) > hoje ? 1 : 0;
    lanc.sort((x, y) => futuro(x) - futuro(y) || y.nota - x.nota || (futuro(x) ? d(x).localeCompare(d(y)) : d(y).localeCompare(d(x))));
    const nCad = Math.min(cad.length, Math.max(Math.ceil(max / 2), max - lanc.length));
    return cad.slice(0, nCad).map(x => x.r).concat(lanc.slice(0, max - nCad).map(({ t, v }) => ({
      tipo: 'lancamento', id: String(t.id || ''), titulo: String(t.desc || 'Sem descrição'),
      sub: [fmtDate(t.date), t.isTransfer ? 'Transferência' : t.type === 'receita' ? 'Receita' : 'Despesa', t.category, t.user].filter(Boolean).join(' · '),
      valor: v, page: 'historico',
    })));
  }, []);
}
