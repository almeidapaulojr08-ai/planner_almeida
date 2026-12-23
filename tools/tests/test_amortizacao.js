// P2: saldo devedor depois de amortização extra, em todas as telas que mostram dívida e no relatório.
const fs = require('fs'), path = require('path');
const abrir = require('./_app'), { check, fim } = abrir.placar('AMORTIZACAO');
const src = fs.readFileSync(path.join(__dirname, '..', '..', 'reports', 'send_report.js'), 'utf8');
const saldoRel = new Function(src.slice(src.indexOf('function saldoDivida'), src.indexOf('function fbToArray')) + '; return saldoDivida;')();
const pmt = (pv, i, n) => pv * (i * (1 + i) ** n) / ((1 + i) ** n - 1);
const DIV = {
  sac:     { sistema: 'sac', principal: 240000, totalAmount: 410000, parcelaAmount: 2350, totalParcelas: 360, parcelasPagas: 5, taxaMensal: 0.72 },
  price:   { sistema: 'price', principal: 60000, totalAmount: 60000, parcelaAmount: +pmt(60000, 0.015, 48).toFixed(2), totalParcelas: 48, parcelasPagas: 10, taxaMensal: 1.5 },
  simples: { sistema: 'simples', principal: 12000, totalAmount: 12000, parcelaAmount: 1000, totalParcelas: 12, parcelasPagas: 3, taxaMensal: 0 },
};
const app = d => { const a = abrir(); a.run('firebaseReady = true'); a.estado({ accounts: [{ id: 'c1', bank: 'nubank', label: 'x', owner: 'Ana', accountType: 'conta' }], debts: [{ id: 'd1', bank: 'caixa', desc: 'Casa', status: 'em_dia', titular: 'Ana', vencimentoDia: 28, dataInicio: '2026-07-31', pagamentos: [], amortizacoesExtra: [], ...d }] }); return a; };
const saldo = a => a.run('saldoDivida(S.debts[0])'), d0 = a => a.S().debts[0];
const amortizar = (a, v, modo) => { a.run("abrirPagarAmortModal('d1')"); a.el('pa-divida-id').value = 'd1'; a.el('pa-valor').value = String(v); a.el('pa-data').value = '2026-12-20'; a.el('pa-conta').value = 'c1'; a.el('pa-titular').value = 'Ana'; a.el('pa-modo').value = modo; a.run('confirmarPagarAmortizacao()'); };
const pagar = a => { a.el('pp-divida-id').value = 'd1'; a.el('pp-valor').value = '100'; a.el('pp-data').value = '2026-12-20'; a.el('pp-conta').value = 'c1'; a.el('pp-titular').value = 'Ana'; a.run('confirmarPagarParcela()'); };
const perto = (x, y) => Math.abs(x - y) < 0.01;

for (const [nome, d] of Object.entries(DIV)) for (const modo of ['prazo', 'parcela']) {
  console.log(`${nome} / reduzir ${modo}`);
  const a = app(d), s0 = saldo(a);
  amortizar(a, 2000, modo);
  check('saldo = anterior − valor', perto(saldo(a), s0 - 2000), [s0, saldo(a), d0(a)]);
  check('prazo não aumenta e é número', d0(a).totalParcelas <= d.totalParcelas && Number.isInteger(d0(a).totalParcelas), d0(a).totalParcelas);
  const s1 = saldo(a), n = d0(a).totalParcelas - d0(a).parcelasPagas, i = d.taxaMensal / 100;
  pagar(a);
  const amortEsperada = nome === 'price' ? pmt(s1, i, n) - s1 * i : s1 / n;
  check('pagar parcela depois baixa uma amortização', perto(s1 - saldo(a), amortEsperada), [s1 - saldo(a), amortEsperada]);
  const s2 = saldo(a); amortizar(a, 1500, modo);
  check('segunda amortização seguida', perto(saldo(a), s2 - 1500), [s2, saldo(a)]);
  check('relatório do Telegram mostra o mesmo saldo', perto(saldoRel(d0(a)), saldo(a)), [saldoRel(d0(a)), saldo(a)]);
  // tabela: continua da parcela seguinte e termina zerada
  a.run("abrirTabelaAmort('d1')");
  const linhas = a.el('amort-tbody').innerHTML.split('<tr').slice(1).map(l => l.split('<td').slice(1).map(x => x.replace(/^[^>]*>/, '').replace(/<[^>]+>/g, '').trim()));
  check('tabela começa na parcela seguinte e fecha em zero', +linhas[0][0] === d0(a).parcelasPagas + 1 && +linhas.at(-1)[0] === d0(a).totalParcelas && /0,00$/.test(linhas.at(-1)[5]) && !/NaN/.test(a.el('amort-resumo').innerHTML), [linhas[0], linhas.at(-1)]);
  check('juros a pagar não negativos', a.run('calcTotalJuros(S.debts[0])') >= -0.01 && isFinite(a.run('calcTotalComJuros(S.debts[0])')));
  // simulador parte do mesmo saldo
  a.run("abrirSimulAmort('d1')"); a.el('simul-divida-id').value = 'd1'; a.el('simul-valor').value = '1000'; a.el('simul-data').value = '2026-12-20'; a.run('calcSimulacao()');
  check('simulador parte do saldo da tela', a.el('simul-antes').innerHTML.includes(a.run('brl(saldoDivida(S.debts[0]))')) && !/NaN/.test(a.el('simul-depois').innerHTML), a.el('simul-antes').innerHTML);
  check('IA vê o mesmo saldo', a.run('buildSystemPrompt()').includes(a.run('brl(saldoDivida(S.debts[0]))')) && a.run("processChat('quanto devo')").includes(a.run('brl(saldoDivida(S.debts[0]))')));
  a.run('renderDividas()'); const pct = +(a.el('dividas-list').innerHTML.match(/#4f46e5;">(\d+)%/) || [])[1];
  check('progresso entre 0 e 100', pct >= 0 && pct <= 100, pct);
  // editar
  const antes = JSON.stringify([d0(a).parcelasBase, d0(a).amortizacoesExtra.length, saldo(a)]);
  a.run("editarDivida('d1')"); a.el('div-edit-id').value = 'd1'; a.el('div-banco').value = 'caixa'; a.el('div-desc').value = 'Casa nova'; a.run('salvarDivida()');
  check('editar a dívida não perde o campo nem muda o saldo', d0(a).desc === 'Casa nova' && JSON.stringify([d0(a).parcelasBase, d0(a).amortizacoesExtra.length, saldo(a)]) === antes, [antes, d0(a)]);
}

console.log('financiamento da casa');
let a = app(DIV.sac); amortizar(a, 10000, 'prazo');
check('236.666,67 − 10.000 = 226.666,67', a.run('brl(saldoDivida(S.debts[0]))').replace(/\s/g, ' ') === 'R$ 226.666,67', saldo(a));
a = app(DIV.sac); amortizar(a, saldo(a), 'prazo');
check('quitar com amortização zera', saldo(a) === 0 && d0(a).status === 'paga', d0(a));

console.log('dívida antiga (sem o campo)');
const velha = { ...DIV.sac, principal: 226666.67, totalParcelas: 356, amortizacoesExtra: [{ date: '2026-10-01', amount: 10000 }] };
a = app(velha);
const contaDeHoje = 226666.67 - 226666.67 / 356 * 5;
check('continua mostrando o mesmo número de hoje', perto(saldo(a), contaDeHoje) && !('parcelasBase' in d0(a)), [saldo(a), contaDeHoje]);
pagar(a); check('pagar parcela não cria o campo', !('parcelasBase' in d0(a)) && perto(saldo(a), 226666.67 - 226666.67 / 356 * 6));
const s = saldo(a); amortizar(a, 10000, 'prazo');
check('nova amortização tira exatamente o valor do número que estava na tela', perto(saldo(a), s - 10000), [s, saldo(a)]);
for (const d of [{}, { sistema: 'sac' }, { sistema: 'price', taxaMensal: 1 }, { parcelasBase: 3 }, { sistema: 'sac', parcelasBase: 12, totalParcelas: 12, principal: 5, parcelasPagas: 12 }]) check('incompleta não dá NaN com o campo: ' + JSON.stringify(d), !('parcelasBase' in d) || isFinite(app(d).run('saldoDivida({ ...S.debts[0] })')));
fim();
