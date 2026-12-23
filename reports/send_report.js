// ─────────────────────────────────────────────────────────────────────────────
// Relatório financeiro do FinançasCasal via Telegram.
// Cada pessoa recebe 2 mensagens: "Geral (casal)" + a dela (só os valores dela).
//
// Variáveis de ambiente (GitHub Secrets):
//   FIREBASE_SERVICE_ACCOUNT  → JSON da service account (string)
//   FIREBASE_DB_URL           → https://almeida-wosniak-dre-default-rtdb.firebaseio.com
//   TELEGRAM_BOT_TOKEN        → token do @BotFather
//   TELEGRAM_CHAT_IDS         → pares chatid:Nome separados por vírgula.
//                               Ex: 111111111:Nome1,222222222:Nome2
//                               O Nome tem que ser IGUAL ao usado nas transações.
//   ANTHROPIC_API_KEY         → (opcional) chave da Anthropic. Se existir, o relatório Geral
//                               ganha 2–3 frases de leitura geradas pelo Claude. Sem ela, nada muda.
// ─────────────────────────────────────────────────────────────────────────────
const admin = require('firebase-admin');

const MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];

function brl(v) {
  return 'R$ ' + (Math.round((v || 0) * 100) / 100).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
// Nome com "<" ou "&" fazia o Telegram recusar a mensagem inteira
function esc(v) { return String(v === null || v === undefined ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

// Saldo devedor: cópia de saldoDivida()/calcSaldoDevedor() de js/11-dividas.js (mudou lá, muda aqui)
function saldoDivida(d) {
  const temBase = d.parcelasBase !== null && d.parcelasBase !== undefined && d.parcelasBase !== '' && Number(d.parcelasBase) >= 0;
  const total = d.totalParcelas || 0;
  const base = temBase ? Math.min(Number(d.parcelasBase), total) : 0;
  const n = total - base, pagas = Math.max(0, (d.parcelasPagas || 0) - base);
  if (!(d.sistema === 'price' || d.sistema === 'sac' || temBase)) return Math.max(0, (d.totalAmount || 0) - (d.parcelasPagas || 0) * (d.parcelaAmount || 0));
  if (n <= 0) return temBase ? 0 : Math.max(0, d.principal || d.totalAmount || 0);
  const principal = d.principal || d.totalAmount || 0, taxa = (d.taxaMensal || 0) / 100;
  if (d.sistema === 'price' && taxa > 0) {
    const f = Math.pow(1 + taxa, n), pmt = principal * (taxa * f) / (f - 1);
    let saldo = principal;
    for (let i = 0; i < pagas; i++) saldo -= pmt - saldo * taxa;
    return Math.max(0, saldo);
  }
  return Math.max(0, principal - (principal / n) * pagas);
}
function fbToArray(obj) {
  if (!obj) return [];
  if (Array.isArray(obj)) return obj.filter(Boolean);
  return Object.values(obj);
}

// Chama a API da Anthropic (HTTP direto; sem SDK pra não inflar o npm install do Actions)
async function gerarLeituraIA(relatorioHtml, nome) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return null;
  const texto = relatorioHtml.replace(/<[^>]+>/g, '');
  const foco = nome
    ? `Este relatório é SÓ do ${nome} (contas, gastos, faturas e parcelas em nome dele/dela). Fale diretamente com ${nome}, na segunda pessoa, sobre os números dele/dela.`
    : 'Este relatório é o consolidado do casal. Fale com os dois.';
  try {
    const res = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': key,
        'anthropic-version': '2023-06-01',
        'anthropic-beta': 'server-side-fallback-2026-07-01'
      },
      body: JSON.stringify({
        model: 'claude-opus-5',
        max_tokens: 600,
        fallbacks: 'default',
        output_config: { effort: 'low' },
        system: 'Você é Salem, assistente financeiro de um casal brasileiro (Paulo e Thayse). Recebe um relatório com saldos, gastos do mês, faturas e parcelas. ' + foco + ' Escreva 2 ou 3 frases curtas em PT-BR, tom de colega, apontando o que mais merece atenção (ritmo do mês, fatura pesada, algo fora do padrão) e, se couber, um elogio honesto. Sem saudação, sem lista, sem markdown, sem inventar números que não estejam no relatório.',
        messages: [{ role: 'user', content: texto }]
      })
    });
    if (!res.ok) { console.error('Leitura IA: HTTP', res.status, (await res.text()).slice(0, 200)); return null; }
    const data = await res.json();
    if (data.stop_reason === 'refusal') return null;
    const out = (data.content || []).filter(b => b.type === 'text').map(b => b.text).join(' ').trim();
    return out ? esc(out) : null;
  } catch (e) {
    console.error('Leitura IA falhou (segue sem):', e.message);
    return null;
  }
}

async function main() {
  const svc = JSON.parse(process.env.FIREBASE_SERVICE_ACCOUNT);
  admin.initializeApp({ credential: admin.credential.cert(svc), databaseURL: process.env.FIREBASE_DB_URL });
  const rtdb = admin.database();

  // ── trava anti-duplicata ──
  // O relatório pode ser disparado por mais de um gatilho (cron do GitHub + cron-job.org).
  // Se já foi enviado há menos de 5 h, pula — a não ser que FORCE=true (botão "Run workflow").
  const force = String(process.env.FORCE || '').toLowerCase() === 'true';
  const lastSentAt = (await rtdb.ref('reportMeta/lastSentAt').once('value')).val();
  const horasDesde = lastSentAt ? (Date.now() - new Date(lastSentAt).getTime()) / 36e5 : Infinity;
  if (!force && horasDesde < 5) {
    console.log(`Relatório já enviado há ${horasDesde.toFixed(1)} h (${lastSentAt}). Pulando para não duplicar.`);
    process.exit(0);
  }

  const data = (await rtdb.ref('data').once('value')).val() || {};

  const txsAll = fbToArray(data.transactions);
  const accountsAll = fbToArray(data.accounts);
  const investmentsAll = fbToArray(data.investments);
  const debts = fbToArray(data.debts);
  const settings = data.settings || {};
  const budget = data.budget || {};
  const catOrcGroup = data.catOrcGroup || {};
  const usdRate = settings.usdRate || 5.7;

  const amountBrl = t => {
    const base = t.currency === 'USD' ? (t.amount || 0) * usdRate : (t.amount || 0);
    return t.isNegative ? -base : base;
  };
  const isPgtoFatura = t => (t.desc && t.desc.startsWith('Pagamento Fatura')) || (t.category === 'Taxas' && t.subcategory === 'Pgto Fatura');
  // Mesma regra de estaPendente() em js/02-state.js (mudou lá, muda aqui): débito conta como pago quando chega o dia
  const DEBITO_AUTO_DESDE = '2026-12-23';
  const agora = new Date();
  const hojeISO = `${agora.getFullYear()}-${String(agora.getMonth() + 1).padStart(2, '0')}-${String(agora.getDate()).padStart(2, '0')}`;
  const estaPendente = t => t.pago === false && (t.type !== 'despesa' || t.formaPgto === 'credito' || !t.date || t.date < DEBITO_AUTO_DESDE || t.date > hojeISO);
  // Mesma regra de isExcludedFromChart() em js/06-dashboard.js (mudou lá, muda aqui)
  const ehAporte = t => t.type === 'despesa' && !t.isTransfer && [t.category, t.subcategory].some(x => ['investimento', 'investimentos'].includes(String(x || '').trim().toLowerCase()));
  const isExcl = t => {
    if (ehAporte(t)) return true;
    if (isPgtoFatura(t)) return true;
    if (t.category === 'Taxas' && t.subcategory === 'Parcelamento Fatura') return true;   // as compras já contaram quando feitas
    const sub = (t.subcategory || '').toLowerCase(), cat = (t.category || '').toLowerCase();
    if (['investimento','investimentos','emprestimo','empréstimo','emprestimos','empréstimos','ajuste saldo','conciliacao','conciliação'].includes(sub) || sub.startsWith('ajuste saldo/')) return true;
    if (cat === 'taxas' && sub === 'banco') return true;
    if (cat === 'théo' && sub === 'poupança') return true;
    return false;
  };
  const gastoReal = t => t.type === 'despesa' && !t.isTransfer && !isExcl(t);
  const bankName = a => (a && a.bank ? a.bank.charAt(0).toUpperCase() + a.bank.slice(1).replace('_', ' ') : (a && a.label) || 'Conta');

  const cardById = {}; accountsAll.forEach(a => { if (a.accountType === 'cartao') cardById[a.id] = a; });
  const faturaRefDe = t => {
    if (t.faturaRef) return t.faturaRef;
    const c = cardById[t.accountId];
    if (!c || !c.fecha || !t.date) return (t.date || '').slice(0, 7);
    const fecha = parseInt(c.fecha) || 1;
    const [y, m, d] = t.date.split('-').map(Number);
    const ym = y * 12 + (m - 1) + (d > fecha ? 1 : 0);
    return `${Math.floor(ym / 12)}-${String(ym % 12 + 1).padStart(2, '0')}`;
  };

  const hoje = new Date();
  const ym = `${hoje.getFullYear()}-${String(hoje.getMonth() + 1).padStart(2, '0')}`;
  const dPrev = new Date(hoje.getFullYear(), hoje.getMonth() - 1, 1);
  const ymPrev = `${dPrev.getFullYear()}-${String(dPrev.getMonth() + 1).padStart(2, '0')}`;
  const diaDoMes = hoje.getDate();
  const fechamentoMes = diaDoMes === 1; // envio diario: so no dia 1 e 'fechamento'
  const alvoYM = fechamentoMes ? ymPrev : ym;
  const dComp = new Date(parseInt(alvoYM.slice(0, 4)), parseInt(alvoYM.slice(5, 7)) - 2, 1);
  const compYM = `${dComp.getFullYear()}-${String(dComp.getMonth() + 1).padStart(2, '0')}`;

  // ── Monta o relatório. scopeName=null → casal; senão só os dados dessa pessoa ──
  function buildReport(scopeName) {
    const txs = scopeName ? txsAll.filter(t => t.user === scopeName) : txsAll;
    const accounts = scopeName ? accountsAll.filter(a => a.owner === scopeName) : accountsAll;
    const investments = scopeName ? investmentsAll.filter(i => i.titular === scopeName) : investmentsAll;

    const L = [];
    L.push(`<b>💰 FinançasCasal — ${scopeName ? esc(scopeName) : 'Geral (casal)'}</b>`);
    L.push(`<i>${fechamentoMes ? 'Fechamento de ' + MESES[dPrev.getMonth()] : MESES[hoje.getMonth()] + ' (parcial, dia ' + diaDoMes + ')'}</i>`);
    L.push('');

    // Saldos por conta
    L.push(`<b>🏦 Saldos por conta</b>`);
    let saldoTotal = 0;
    const contas = accounts.filter(a => a.accountType !== 'cartao');
    if (!contas.length) L.push('<i>— sem contas —</i>');
    contas.forEach(a => {
      const acc = txs.filter(t => t.accountId === a.id && (t.date || '') <= ym + '-31');
      const rec = acc.filter(t => t.type === 'receita').reduce((s, t) => s + amountBrl(t), 0);
      const desp = acc.filter(t => t.type === 'despesa' && t.formaPgto !== 'credito' && !estaPendente(t)).reduce((s, t) => s + amountBrl(t), 0);
      const bal = rec - desp; saldoTotal += bal;
      L.push(`• ${esc(a.label || bankName(a))}: <b>${brl(bal)}</b>`);
    });
    L.push(`<b>Total: ${brl(saldoTotal)}</b>`);
    L.push('');

    // Movimento do mês
    const gastoAlvo = txs.filter(t => (t.date || '').startsWith(alvoYM) && gastoReal(t)).reduce((s, t) => s + amountBrl(t), 0);
    const gastoComp = txs.filter(t => (t.date || '').startsWith(compYM) && gastoReal(t)).reduce((s, t) => s + amountBrl(t), 0);
    const recAlvo = txs.filter(t => (t.date || '').startsWith(alvoYM) && t.type === 'receita' && !t.isTransfer).reduce((s, t) => s + amountBrl(t), 0);
    L.push(`<b>📊 Movimento do mês</b>`);
    L.push(`• Receitas: <b>${brl(recAlvo)}</b>`);
    let dl = `• Despesas: <b>${brl(gastoAlvo)}</b>`;
    if (gastoComp > 0) { const dif = (gastoAlvo - gastoComp) / gastoComp * 100; dl += ` (${dif >= 0 ? '📈 +' : '📉 '}${dif.toFixed(0)}% vs mês anterior)`; }
    L.push(dl);
    const aportes = txs.filter(t => (t.date || '').startsWith(alvoYM) && ehAporte(t)).reduce((s, t) => s + amountBrl(t), 0);
    if (aportes > 0) L.push(`• Investido: <b>${brl(aportes)}</b>`);
    L.push(`• Saldo do mês: <b>${brl(recAlvo - gastoAlvo)}</b>`);
    L.push('');

    // Top subcategorias (rótulo "Sub (Categoria)"; sem sub, usa só a categoria)
    const porSub = {};
    txs.filter(t => (t.date || '').startsWith(alvoYM) && gastoReal(t)).forEach(t => {
      const cat = t.category || 'Sem categoria';
      const k = t.subcategory ? `${t.subcategory} (${cat})` : cat;
      porSub[k] = (porSub[k] || 0) + amountBrl(t);
    });
    const top = Object.entries(porSub).sort((a, b) => b[1] - a[1]).slice(0, 5);
    if (top.length) { L.push(`<b>🏷️ Top subcategorias</b>`); top.forEach(([c, v]) => L.push(`• ${esc(c)}: ${brl(v)}`)); L.push(''); }

    // Próximas faturas
    const fats = [];
    // Fatura do mês X vence no mês X (mesma regra do app). Pra cada cartão, a primeira fatura
    // (este mês ou o próximo) que ainda não venceu e não está paga.
    const hoje0 = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate());
    accounts.filter(a => a.accountType === 'cartao').forEach(c => {
      const venceDia = parseInt(c.vence) || 10;
      for (let k = 0; k < 2; k++) {
        const d = new Date(hoje.getFullYear(), hoje.getMonth() + k, 1);
        const venc = new Date(d.getFullYear(), d.getMonth(), Math.min(venceDia, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()));
        if (venc < hoje0) continue;
        const ymF = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
        const doCartao = txs.filter(t => t.type === 'despesa' && t.formaPgto === 'credito' && faturaRefDe(t) === ymF && t.accountId === c.id);
        const total = doCartao.reduce((s, t) => s + amountBrl(t), 0);
        if (total <= 0) continue;
        const pago = txs.filter(t => isPgtoFatura(t) && t.faturaCartaoId === c.id && t.faturaYM === ymF).reduce((s, t) => s + Math.abs(t.amount || 0), 0);
        if (pago >= total - 0.01 || doCartao.every(t => t.pago === true)) continue;
        fats.push({ nome: c.label || bankName(c), total, dias: Math.round((venc - hoje0) / 86400000) });
        break;
      }
    });
    if (fats.length) { fats.sort((a, b) => a.dias - b.dias); L.push(`<b>💳 Próximas faturas</b>`); fats.forEach(f => L.push(`• ${esc(f.nome)}: <b>${brl(f.total)}</b> — vence em ${f.dias} dia${f.dias !== 1 ? 's' : ''}`)); L.push(''); }

    // Parcelas terminando
    const term = txs.filter(t => {
      if (!(t.date || '').startsWith(alvoYM)) return false;
      const m = /^(\d+)\/(\d+)$/.exec(t.parcela || '');
      return m && m[1] === m[2] && parseInt(m[2]) > 1;
    });
    if (term.length) { const val = term.reduce((s, t) => s + amountBrl(t), 0); L.push(`🎉 <b>${term.length} parcela(s) terminando</b> — alívio de ${brl(val)}/mês`); L.push(''); }

    // Orçamento estourado (só no relatório do casal — o planejamento é compartilhado)
    if (!scopeName) {
      const est = [];
      Object.keys(catOrcGroup).forEach(cat => {
        const plan = budget[`${alvoYM}-${cat.replace(/[.#$/\[\]]/g, '_')}`] || 0;
        if (plan <= 0) return;
        const real = txsAll.filter(t => t.type === 'despesa' && t.category === cat && (t.date || '').startsWith(alvoYM)).reduce((s, t) => s + amountBrl(t), 0);
        if (real > plan) est.push(`• ${esc(cat)}: ${brl(real)} (planejado ${brl(plan)})`);
      });
      if (est.length) { L.push(`⚠️ <b>Orçamento estourado</b>`); est.forEach(e => L.push(e)); L.push(''); }
    }

    // Patrimônio
    const invTotal = investments.filter(i => i.tipo !== 'negocio').reduce((s, i) => s + (i.valorAtual || i.valorInvestido || 0), 0);
    L.push(`<b>📈 Patrimônio</b>`);
    L.push(`• Investido: ${brl(invTotal)}`);
    if (!scopeName) {
      const dividaTotal = debts.filter(d => d.status !== 'paga').reduce((s, d) => s + saldoDivida(d), 0);   // mesmo número da tela Dívidas
      if (dividaTotal > 0) L.push(`• Dívidas em aberto: ${brl(dividaTotal)}`);
      L.push(`• Líquido (contas + invest − dívidas): <b>${brl(saldoTotal + invTotal - dividaTotal)}</b>`);
    } else {
      L.push(`• Líquido (contas + invest): <b>${brl(saldoTotal + invTotal)}</b>`);
    }

    return L.join('\n');
  }

  // ── envio ──
  const token = process.env.TELEGRAM_BOT_TOKEN;
  const raw = (process.env.TELEGRAM_CHAT_IDS || '').split(',').map(s => s.trim()).filter(Boolean);
  if (!token || !raw.length) throw new Error('TELEGRAM_BOT_TOKEN ou TELEGRAM_CHAT_IDS ausentes');

  // aceita "id:Nome" (personalizado) ou só "id" (recebe só o geral)
  const destinos = raw.map(e => { const i = e.indexOf(':'); return i > 0 ? { id: e.slice(0, i).trim(), nome: e.slice(i + 1).trim() } : { id: e, nome: null }; });

  let relatorioCasal = buildReport(null);
  const cachePessoa = {};

  // ── Leitura em 2–3 frases pelo Claude (opcional): no geral e em cada relatório individual ──
  const comLeitura = async (rel, nome) => {
    const leitura = await gerarLeituraIA(rel, nome);
    return leitura ? rel.replace('\n', '\n' + `<i>${leitura}</i>\n`) : rel;
  };
  relatorioCasal = await comLeitura(relatorioCasal, null);

  let enviados = 0, falhas = 0;
  async function enviar(chatId, texto) {
    const res = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ chat_id: chatId, text: texto, parse_mode: 'HTML', disable_web_page_preview: true })
    });
    const body = await res.json();
    if (!body.ok) { falhas++; console.error(`Falha ao enviar para ${chatId}:`, body.description); }
    else { enviados++; console.log(`Enviado para ${chatId}`); }
  }

  for (const d of destinos) {
    await enviar(d.id, relatorioCasal);                 // 1ª msg: geral (casal)
    if (d.nome) {                                        // 2ª msg: só os dados da pessoa
      if (!(d.nome in cachePessoa)) cachePessoa[d.nome] = await comLeitura(buildReport(d.nome), d.nome);
      await enviar(d.id, cachePessoa[d.nome]);
    }
  }
  // Nada chegou: não marca como enviado (o próximo gatilho tenta de novo) e o Actions fica vermelho.
  // Chegou em parte: marca, senão quem já recebeu ganharia tudo repetido, mas também acusa a falha.
  if (!enviados) throw new Error('nenhuma mensagem foi entregue');
  await rtdb.ref('reportMeta').update({ lastSentAt: new Date().toISOString(), lastTrigger: process.env.TRIGGER || 'desconhecido' });
  if (falhas) throw new Error(`${falhas} mensagem(ns) não foram entregues`);
  console.log('Relatório concluído.');
  process.exit(0);
}

main().catch(e => { console.error('Erro no relatório:', e.message); process.exit(1); });
