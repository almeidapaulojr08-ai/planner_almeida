// Testa js/12c-inteligencia.js com os módulos reais (02 a 12c), relógio fixo no fuso do Brasil e dados fictícios.
process.env.TZ = 'America/Sao_Paulo';
const fs = require('fs'), path = require('path');
const JS = path.resolve(__dirname, '..', '..', 'js');
let fails = 0;
function check(nome, cond, info) { if (cond) console.log('  ok  ', nome); else { fails++; console.log('  FAIL', nome, info !== undefined ? JSON.stringify(info).slice(0, 600) : ''); } }

// ── Ambiente: um contexto só, relógio ajustável ──
let agora = new Date(2026, 9, 20, 12).getTime();
class DataFixa extends Date { constructor(...a) { if (a.length) super(...a); else super(agora); } static now() { return agora; } }
const avisos = [];
const el = () => new Proxy(function () {}, { get: (_, k) => k === Symbol.toPrimitive ? () => '' : k === 'length' ? 0 : el(), set: () => true, apply: () => el() });
const ctx = {};
const falsos = { Date: DataFixa, console: { log() {}, error() {}, warn: (...a) => avisos.push(a.join(' ')) }, document: el(), window: {}, navigator: {}, setTimeout() {}, setInterval() {},
  localStorage: { getItem: () => null, setItem() { throw new Error('gravou no localStorage'); } }, sessionStorage: { getItem: () => null }, firebaseReady: true, ctx };
// Escopo de função, não vm: no vm todo acesso a global é interceptado e o teste de desempenho mediria isso
const fonteApp = fs.readdirSync(JS).filter(f => f.endsWith('.js') && f >= '02' && f < '12d').sort().map(f => fs.readFileSync(path.join(JS, f), 'utf8')).join('\n');
const run = new Function(...Object.keys(falsos), fonteApp + '\n;return __c => eval(__c);')(...Object.values(falsos));
const hoje = (y, m, d, h = 12) => { agora = new Date(y, m - 1, d, h).getTime(); };

const U1 = 'Ana', U2 = 'Bia';
let seq = 0;
const tx = (date, desc, amount, extra = {}) => ({ id: 't' + (++seq), type: 'despesa', formaPgto: 'debito', currency: 'BRL', pago: true, date, desc, amount, category: 'Mercado', subcategory: '', user: U1, accountId: 'c1', ...extra });
const rec = (date, amount, extra = {}) => tx(date, 'Salário', amount, { type: 'receita', formaPgto: null, category: 'Salário', ...extra });
const estado = o => ({ transactions: [], accounts: [], chatHistory: [], budget: {}, catOrcGroup: {}, debts: [], investments: [], deletedIds: [], loveMessages: [], acertos: {}, contasFixas: [], customCats: null, settings: { u1: U1, u2: U2, usdRate: 5 }, ...o });

// Roda tudo e garante: não lançou, não engoliu erro interno, não alterou S
function rodar(nome, S, { titular = 'ambos', ym = '2026-10', avisosOk = false } = {}) {
  ctx.__S = S; run('S = ctx.__S'); run(`titularFilter = '${titular}'`);
  const antes = JSON.stringify(S); avisos.length = 0;
  let r;
  try {
    r = run(`({ saude: calcSaudeFinanceira('${ym}'), alertas: gerarAlertas(), resumo: resumoExecutivo('${ym}'), assin: detectarAssinaturas(), busca: buscarGlobal('a') })`);
  } catch (e) { check(nome + ': não lança', false, e.stack); return null; }
  check(nome + ': não altera S', JSON.stringify(S) === antes);
  if (!avisosOk) check(nome + ': sem erro interno', !avisos.length, avisos);
  return r;
}
const fator = (r, n) => r.saude.fatores.find(f => f.nome === n);
const alerta = (r, p) => r.alertas.find(a => a.id.startsWith(p));
const cartao = { id: 'k1', bank: 'nubank', label: 'Cartão Nu', owner: U1, accountType: 'cartao', fecha: '2', vence: '10' };
const conta = { id: 'c1', bank: 'nubank', label: 'Conta Nu', owner: U1, accountType: 'conta' };
const MESES6 = ['04', '05', '06', '07', '08', '09'];
const base = () => MESES6.flatMap(m => [rec(`2026-${m}-05`, 5000), tx(`2026-${m}-12`, 'Compras do mês ' + m, 4000)]);

console.log('1) base vazia e dados quebrados');
let r = rodar('vazia', estado({}));
check('score null / Sem dados', r.saude.score === null && r.saude.nivel === 'Sem dados' && !r.saude.fatores.length, r.saude);
check('nenhum alerta, busca e assinaturas vazias', !r.alertas.length && !r.assin.length && !r.busca.some(b => b.tipo === 'lancamento'), r);
check('customCats não foi criado pela busca', run('S.customCats') === null);
rodar('S sem coleções', { settings: {} }, { avisosOk: true });
run('S = {}'); check('S = {} não lança', run(`[calcSaudeFinanceira(), gerarAlertas(), resumoExecutivo(), detectarAssinaturas(), buscarGlobal('x'), buscarGlobal()].length`) === 6);
r = rodar('campos faltando', estado({
  accounts: [{ id: 'x' }, { ...cartao, bank: 'nao_existe', vence: undefined }], contasFixas: [{ id: 'f' }, { id: 'g', tipo: 'cartao', user: U1 }], debts: [{ id: 'd' }], investments: [{ id: 'i' }],
  transactions: [{ id: 'a' }, { id: 'b', type: 'despesa' }, { id: 'c', type: 'despesa', date: '2026-10-01' }, { id: 'd', type: 'receita', date: '2026-10-01', amount: 'abc' }, { id: 'e', type: 'despesa', formaPgto: 'credito', accountId: 'k1', amount: 10 }, ...base()] }));
check('sem NaN/undefined nos textos', !/NaN|undefined|null/.test(JSON.stringify([r.alertas, r.resumo, r.saude.fatores])), r);
r = run(`resumoExecutivo('lixo') + resumoExecutivo('2026') + resumoExecutivo('2031-01') + JSON.stringify(calcSaudeFinanceira('2026'))`);
check('ym inválido, anual e futuro', typeof r === 'string' && !/NaN|undefined/.test(r), r);

console.log('2) saúde: distorções conhecidas da base');
r = rodar('normal', estado({ transactions: base() }));
check('fator sem dado sai da conta (sobra só poupança → sem nota)', r.saude.fatores.length === 1 && r.saude.score === null, r.saude);
check('taxa de 20% = 25/25', fator(r, 'Taxa de poupança').pontos === 25, r.saude);
const ref = estado({ accounts: [conta, cartao], investments: [{ id: 'i', tipo: 'reserva', valorAtual: 12000 }], transactions: base() });
const nota = rodar('com reserva e casa', ref).saude;
const sujo = estado({ ...ref, transactions: [...base(), rec('2026-08-10', 180000, { category: 'Venda de bem', desc: 'Venda do apto' }), rec('2026-09-10', 15000, { category: 'Venda de bem', desc: 'Venda do carro' }), tx('2026-09-15', 'Entrada da casa', 168000),
  tx('2026-09-10', 'Pagamento Fatura Nubank', 3000, { category: 'Taxas', subcategory: 'Pgto Fatura' }), tx('2026-09-05', 'Parcela fatura', 900, { category: 'Taxas', subcategory: 'Parcelamento Fatura', formaPgto: 'credito', accountId: 'k1', faturaRef: '2026-09' })] });
r = rodar('venda de bem + casa + parcelamento', sujo);
check('poupança igual à da base limpa', fator(r, 'Taxa de poupança').detalhe === nota.fatores[0].detalhe, [r.saude, nota]);
check('reserva em meses certa (3 meses = 10/20)', fator(r, 'Reserva de emergência').pontos === 10, r.saude);
check('pontos nunca passam do máximo', r.saude.fatores.every(f => f.pontos >= 0 && f.pontos <= f.max));
r = rodar('proporcional', estado({ investments: [{ id: 'i', tipo: 'reserva', valorAtual: 24000 }], transactions: base() }));
check('nota cheia só com os fatores disponíveis = 100', r.saude.score === 100 && r.saude.nivel === 'Excelente', r.saude);

console.log('3) mês parcial');
hoje(2026, 10, 3);
const parcial = estado({ ...ref, transactions: [...base(), tx('2026-10-02', 'Padaria', 20)], budget: { '2026-10-Mercado': 4000 }, catOrcGroup: { Mercado: 'essencial' } });
r = rodar('dia 3', parcial);
check('dia 3 não muda a saúde nem dá ponto de orçamento', r.saude.score === nota.score && !fator(r, 'Orçamento'), r.saude);
check('dia 3 não comemora gasto baixo nem compara ritmo', !alerta(r, 'ritmo-') && r.resumo.includes('até agora') && !r.resumo.includes('média'), r);
hoje(2026, 10, 31, 22);
check('22h do dia 31 ainda é dia 31 (UTC já virou o mês)', run('hojeLocal()') === '2026-10-31' && new Date(agora).toISOString().startsWith('2026-11-01'), run('hojeLocal()'));

console.log('4) vencimentos e faturas');
hoje(2026, 10, 20);
const luz = { id: 'luz', nome: 'Luz', dia: 15, user: U1, tipo: 'lanc', texto: 'energia' };
r = rodar('conta vencida', estado({ accounts: [conta], contasFixas: [luz], transactions: [...base(), tx('2026-10-15', 'Energia', 200, { pago: false, category: 'Casa' })] }));
check('um único alerta crítico para a conta', r.alertas.filter(a => a.nivel === 'critico').length === 1 && alerta(r, 'conta-vencida-luz').titulo === 'Luz venceu há 5 dias', r.alertas);
check('fator Contas em dia perde 5 pontos', fator(r, 'Contas em dia').pontos === 10, r.saude);
r = rodar('conta paga', estado({ accounts: [conta], contasFixas: [luz], transactions: [...base(), tx('2026-10-15', 'Energia', 200, { category: 'Casa' })] }));
check('paga não alerta', !alerta(r, 'conta-'), r.alertas);
r = rodar('muitas vencidas', estado({ transactions: [...base(), ...[1, 2, 3, 4].map(i => tx('2026-10-1' + i, 'Boleto ' + i, 50, { pago: false }))] }));
check('4 vencidas viram um alerta só', r.alertas.filter(a => a.nivel === 'critico').length === 1 && r.alertas[0].titulo.startsWith('4 contas'), r.alertas);
const cred = (ym, v, extra) => tx('2026-' + String(+ym.slice(5) - 1).padStart(2, '0') + '-15', 'Loja ' + ym, v, { formaPgto: 'credito', accountId: 'k1', faturaRef: ym, pago: false, ...extra });
hoje(2026, 10, 6);
r = rodar('fatura próxima e pesada', estado({ accounts: [conta, cartao], transactions: [...base(), cred('2026-10', 2500)] }));
check('prazo e peso num alerta só', r.alertas.filter(a => a.id.startsWith('fatura')).length === 1 && alerta(r, 'fatura-vence').titulo === 'Fatura Nubank vence em 4 dias' && alerta(r, 'fatura-vence').detalhe.includes('50% da renda'), r.alertas);
hoje(2026, 10, 20);
const pgto = tx('2026-10-10', 'Pagamento Fatura Nubank', 1000, { category: 'Taxas', subcategory: 'Pgto Fatura', faturaCartaoId: 'k1', faturaYM: '2026-10' });
r = rodar('fatura paga em parte', estado({ accounts: [conta, cartao], transactions: [...base(), cred('2026-10', 2500, { pago: true }), pgto] }));
check('avisa o que falta', (alerta(r, 'fatura-parcial') || {}).detalhe && alerta(r, 'fatura-parcial').detalhe.replace(/\s/g, ' ').includes('R$ 1.500,00'), r.alertas);
r = rodar('resto parcelado', estado({ accounts: [conta, cartao], transactions: [...base(), cred('2026-10', 2500, { pago: true }), pgto, cred('2026-11', 550, { category: 'Taxas', subcategory: 'Parcelamento Fatura' })] }));
check('se parcelou o resto, não cobra a fatura antiga', !alerta(r, 'fatura-parcial'), r.alertas);

console.log('5) orçamento, projeção, padrão da loja, repetidos');
r = rodar('orçamento', estado({ transactions: [...base(), tx('2026-10-10', 'Feira', 900)], budget: { '2026-10-Mercado': 800 }, catOrcGroup: { Mercado: 'essencial' } }));
check('estourado', !!alerta(r, 'orcamento-estourado') && !alerta(r, 'orcamento-ritmo'), r.alertas);
r = rodar('orçamento a caminho', estado({ transactions: [...base(), tx('2026-10-10', 'Feira', 600)], budget: { '2026-10-Mercado': 800 }, catOrcGroup: { Mercado: 'essencial' } }));
check('a caminho', !!alerta(r, 'orcamento-ritmo') && !alerta(r, 'orcamento-estourado'), r.alertas);
r = rodar('conta fixa não é ritmo', estado({ transactions: [...base(), tx('2026-10-10', 'Feira', 600, { recorrente: true })], budget: { '2026-10-Mercado': 800 }, catOrcGroup: { Mercado: 'essencial' } }));
check('gasto recorrente não é extrapolado', !alerta(r, 'orcamento-ritmo'), r.alertas);
r = rodar('no vermelho', estado({ transactions: MESES6.flatMap(m => [rec(`2026-${m}-05`, 3000), tx(`2026-${m}-12`, 'Compras ' + m, 4000)]) }));
check('projeção negativa = card de projeção', !!alerta(r, 'projecao-2026-11') && run(`calcProjecao('2026-10').rows[0].res`) === -1000 && !!alerta(r, 'vermelho-'), r.alertas);
const loja = [1, 2, 3, 4, 5].map(i => tx(`2026-0${i + 3}-20`, 'Farmácia Sol', 60));
r = rodar('fora do padrão', estado({ transactions: [...base(), ...loja, tx('2026-10-18', 'FARMACIA SOL', 400)] }));
check('valor acima do costume da mesma loja', !!alerta(r, 'fora-padrao'), r.alertas);
r = rodar('repetido', estado({ transactions: [...base(), tx('2026-10-18', 'Posto', 150), tx('2026-10-18', 'Posto', 150)] }));
check('repetido recente vira "conferir" (info)', (alerta(r, 'repetido') || {}).nivel === 'info', r.alertas);
r = rodar('repetido por hábito', estado({ transactions: [...base(), tx('2026-08-18', 'Posto', 150), tx('2026-08-18', 'Posto', 150), tx('2026-10-18', 'Posto', 150), tx('2026-10-18', 'Posto', 150)] }));
check('loja que já repetia não alerta', !alerta(r, 'repetido'), r.alertas);
check('ordem de gravidade e máximo de 12', r.alertas.length <= 12 && r.alertas.map(a => ['critico', 'atencao', 'info', 'positivo'].indexOf(a.nivel)).every((v, i, a) => !i || v >= a[i - 1]));

console.log('6) assinaturas');
const mensal = (desc, vals, extra) => vals.map((v, i) => tx(`2026-${String(10 - vals.length + 1 + i).padStart(2, '0')}-08`, desc, v, { category: 'Assinaturas', ...extra }));
r = rodar('assinaturas', estado({ accounts: [conta], transactions: [...base(), ...mensal('Streaming X', [40, 40, 40, 40, 50]), tx('2026-11-08', 'Streaming X', 50, { pago: false }), ...mensal('Notebook', [300, 300, 300, 300], { parcela: '01/10', parcelaTotal: 10 }),
  ...mensal('Energia', [100, 100, 100, 100], { category: 'Casa', subcategory: 'Luz' }), ...mensal('Mercadinho', [80, 200, 45, 130]), ...mensal('Só dois', [10, 10]), ...['04', '05', '06', '07'].map(m => tx(`2026-${m}-08`, 'Cancelada', 30))] }));
check('só a assinatura de verdade', r.assin.length === 1 && r.assin[0].nome === 'Streaming X', r.assin);
check('valores do contrato', r.assin[0] && r.assin[0].valorMensal === 50 && r.assin[0].valorAnual === 600 && r.assin[0].valorAnterior === 40 && r.assin[0].aumentoPct === 25 && r.assin[0].ultimaData === '2026-10-08' && r.assin[0].conta === 'Conta Nu', r.assin);
check('campos exatos do contrato', Object.keys(r.assin[0] || {}).join() === 'nome,valorMensal,valorAnual,ultimoValor,valorAnterior,aumentoPct,ultimaData,conta', r.assin[0]);
check('alerta de aumento', !!alerta(r, 'assinatura-'), r.alertas);

console.log('7) titular filtrado');
const doisTit = estado({ accounts: [conta, { ...cartao, id: 'k2', owner: U2 }], transactions: [...base(), ...MESES6.map(m => rec(`2026-${m}-06`, 2000, { user: U2 })), rec('2026-10-05', 777, { user: U2 }), tx('2026-10-10', 'Boleto da Bia', 90, { user: U2, pago: false })] });
r = rodar('só Bia', doisTit, { titular: 'esposa' });
check('resumo só com as receitas dela', r.resumo.includes('777,00') && !!alerta(r, 'conta-vencida'), r.resumo);
r = rodar('só Ana', doisTit, { titular: 'paulo' });
check('nada da Bia aparece para a Ana', !alerta(r, 'conta-vencida') && !/Bia/.test(JSON.stringify(r)), r);

console.log('8) HTML malicioso');
const mau = '<img src=x onerror=alert(1)>"\'';
r = rodar('html', estado({ accounts: [{ ...conta, label: mau }, { ...cartao, bank: 'zz', label: mau, owner: mau }], contasFixas: [{ ...luz, nome: mau }], debts: [{ id: 'd', desc: mau, status: 'atrasada', parcelaAmount: 10 }],
  budget: { ['2026-10-' + mau]: 10 }, catOrcGroup: { [mau]: 'estilo' }, transactions: [...base(), ...MESES6.map(m => rec(`2026-${m}-01`, 1000, { user: mau })), cred('2026-11', 900, { user: mau }), tx('2026-10-15', 'Energia', 50, { pago: false }), tx('2026-10-18', mau, 9000, { category: mau }), tx('2026-10-18', mau, 9000, { category: mau })] }));
const html = r.alertas.map(a => a.titulo + a.detalhe).join('') + r.resumo + r.saude.fatores.map(f => f.detalhe).join('');
check('só <b class="hv"> sobra como tag', !/<(?!b class="hv">|\/b>)/.test(html), html);
check('o texto malicioso foi exercitado', (html.match(/&lt;img/g) || []).length >= 5, html);
check('busca devolve texto cru', run(`buscarGlobal('onerror')`).some(x => x.titulo === mau));
check('aria: ids e páginas válidos', r.alertas.every(a => a.id && a.titulo && a.detalhe && ['critico', 'atencao', 'info', 'positivo'].includes(a.nivel)));
const index = fs.readFileSync(path.join(JS, '..', 'index.html'), 'utf8');
const fonte = fs.readFileSync(path.join(JS, '12c-inteligencia.js'), 'utf8');
const usos = [...fonte.matchAll(/'(\w+)', '(\w+)'\)/g)].map(m => [m[1], m[2]]).filter(([p, i]) => i !== p + 's');   // tira os _intPlural('dia', 'dias')
check('toda página e ícone de alerta existe no index', usos.length > 10 && usos.every(([p, i]) => index.includes(`id="page-${p}"`) && index.includes(`id="i-${i}"`)), usos);

console.log('9) busca');
ctx.__S = estado({ accounts: [conta, cartao], debts: [{ id: 'd1', desc: 'Financiamento', totalAmount: 1000, parcelaAmount: 100, parcelasPagas: 2, titular: U1 }], transactions: [tx('2026-10-01', 'Farmácia Nova', 59.9), tx('2026-09-01', 'Farmácia Nova', 10), tx('2027-01-01', 'Farmácia Nova', 11), ...Array.from({ length: 20 }, (_, i) => tx('2026-08-10', 'Nu compra ' + i, i + 1))] });
run('S = ctx.__S; titularFilter = "ambos"');
check('sem acento e mais recente primeiro, futuro por último', run(`buscarGlobal('farmacia nova').filter(x => x.tipo === 'lancamento').map(x => x.valor).join()`) === '59.9,10,11', run(`buscarGlobal('farmacia nova')`));
check('por valor', run(`buscarGlobal('59,90')`).length === 1);
check('saldo da dívida igual à tela', run(`buscarGlobal('financ')[0].valor`) === 800, run(`buscarGlobal('financ')`));
check('respeita o limite e mistura tipos', run(`buscarGlobal('nu', 6)`).length === 6 && new Set(run(`buscarGlobal('nu', 6)`).map(x => x.tipo)).size > 1);

console.log('10) desempenho com 3.000 lançamentos');
const cartoes = [1, 2, 3, 4, 5].map(i => ({ ...cartao, id: 'k' + i }));
const grande = estado({ accounts: [conta, ...cartoes], contasFixas: Array.from({ length: 15 }, (_, i) => ({ id: 'cf' + i, nome: 'Conta ' + i, dia: i + 1, user: U1, tipo: 'lanc', texto: 'loja ' + i + '|outra' })),
  transactions: Array.from({ length: 3000 }, (_, i) => tx(`${i % 2 ? 2026 : 2025}-${String(i % 12 + 1).padStart(2, '0')}-${String(i % 28 + 1).padStart(2, '0')}`, `Loja ${i % 400} São João`, 10 + i % 300, { formaPgto: i % 3 ? 'credito' : 'debito', accountId: i % 3 ? 'k' + (i % 5 + 1) : 'c1', pago: i % 7 !== 0, faturaRef: i % 2 ? undefined : '2026-10' })) });
rodar('3.000', grande);
run('_intNormCache.clear()');
const cron = () => { const t0 = process.hrtime.bigint(); run(`gerarAlertas(); calcSaudeFinanceira('2026-10')`); return Number(process.hrtime.bigint() - t0) / 1e6; };
// Melhor de 9: outro processo pesado no PC só atrasa, nunca adianta; o mínimo é o custo do código
const t = Array.from({ length: 9 }, cron).sort((a, b) => a - b);
check(`alertas + saúde < 60 ms (melhor ${t[0].toFixed(1)} ms, mediana ${t[4].toFixed(1)} ms)`, t[0] < 60, t);

console.log(fails ? `${fails} FALHA(S)` : 'INTELIGENCIA OK');
process.exit(fails ? 1 : 0);
