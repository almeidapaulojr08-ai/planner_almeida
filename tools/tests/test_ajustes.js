// Aporte fora das despesas, confirmar todas, gravação campo a campo e parcelasBase no formulário de dívida.
const abrir = require('./_app'), { check, fim } = abrir.placar('AJUSTES');
const tx = (id, o = {}) => ({ id, type: 'despesa', desc: id, amount: 100, category: 'Casa', subcategory: '', date: '2026-12-05', user: 'Ana', accountId: 'c1', formaPgto: 'debito', pago: true, ...o });
const conta = { id: 'c1', bank: 'nubank', label: 'x', owner: 'Ana', accountType: 'conta' };
const limpo = s => String(s).replace(/\s/g, ' ');
(async () => {
  console.log('aporte');
  let a = abrir();
  const ap = o => a.run('__t => ehAporte(__t)')(tx('x', o));
  check('categoria ou subcategoria de investimento é aporte', ap({ category: 'Investimentos' }) && ap({ subcategory: 'investimento' }));
  check('receita, transferência e gasto comum não são', !ap({ category: 'Investimentos', type: 'receita' }) && !ap({ category: 'Investimentos', isTransfer: true }) && !ap({}));
  a.estado({ accounts: [conta], transactions: [tx('r', { type: 'receita', amount: 1000 }), tx('g', { amount: 200 }), tx('i', { amount: 300, category: 'Investimentos' })] });
  check('gasto real sem o aporte', a.run('S.transactions.filter(ehGastoReal).length') === 1);
  check('saldo da conta continua descontando o aporte', a.run('saldoConta(S.accounts[0])') === 500);
  const r = limpo(a.run("processChat('resumo')"));
  check('resumo do chat: despesa 200, investido 300, saldo 500', r.includes('R$ 200,00') && r.includes('R$ 300,00') && r.includes('R$ 500,00'), r);
  const soma = o => limpo(a.run('__o => executeAITool("summarize_transactions", __o)')({ start: '2026-12-01', end: '2026-12-31', ...o }));
  check('IA: total de despesas sem aporte, mas acha se pedir a categoria', soma({}).includes('TOTAL: R$ 200,00') && soma({ category: 'Investimentos' }).includes('TOTAL: R$ 300,00'), soma({}));

  console.log('confirmar todas');
  a = abrir(); const perguntas = [];
  const base = { transactions: { p1: tx('p1', { pago: false }), p2: tx('p2', { pago: false, date: '2026-03-05' }) }, accounts: { c1: conta }, settings: { u1: 'Ana', u2: 'Bia', usdRate: 5 } };
  a.conectar(base); a.run('__f => { confirm = __f; }')(m => { perguntas.push(limpo(m)); return false; });
  a.el('conf-val-p1').value = '150'; a.el('conf-val-p2').value = '100'; a.fb.escritas.length = 0;
  a.run("confirmarTodas('2026')");
  check('ano: pergunta com quantidade, período e valor digitado', /2 contas do ANO INTEIRO de 2026.*R\$ 250,00/.test(perguntas[0]), perguntas);
  check('cancelar não muda nem grava nada', a.S().transactions.every(t => !t.confirmado && t.amount === 100) && !a.fb.escritas.length);
  a.run('__f => { confirm = __f; }')(m => { perguntas.push(limpo(m)); return true; }); a.run("confirmarTodas('2026-12')");
  const p = id => a.S().transactions.find(t => t.id === id);
  check('mês: só o mês, com o valor digitado', /1 conta de dezembro/i.test(perguntas[1]) && p('p1').confirmado && p('p1').amount === 150 && !p('p2').confirmado, perguntas);

  console.log('gravação campo a campo');
  a = abrir(); a.conectar({ ...base, budget: { '2026-12-Casa': 10, '2026-12-Lazer': 20 }, catOrcGroup: { Casa: 'essencial' } }); a.run('save()'); await a.espera(); a.fb.escritas.length = 0;
  const chaves = () => a.fb.escritas.flatMap(e => Object.keys(e)).sort().join();
  a.run("S.budget['2026-12-Casa'] = 15; save()"); await a.espera();
  check('uma meta: grava só ela', chaves() === 'budget/2026-12-Casa' && a.fb.escritas[0]['budget/2026-12-Casa'] === 15, a.fb.escritas);
  a.fb.escritas.length = 0; a.run("delete S.budget['2026-12-Lazer']; S.settings.rendaMensal = 9; save()"); await a.espera();
  check('meta apagada vira null e configuração vai sozinha', chaves() === 'budget/2026-12-Lazer,settings/rendaMensal' && a.fb.escritas[0]['budget/2026-12-Lazer'] === null, a.fb.escritas);
  a.fb.escritas.length = 0; a.run('save()'); await a.espera(); check('sem mudança não grava', !a.fb.escritas.length, a.fb.escritas);
  a.run("S.catOrcGroup['A/B'] = 'estilo'; save()"); await a.espera();
  check('nome com barra não vira outro caminho', chaves() === 'catOrcGroup', chaves());
  a.fb.escritas.length = 0; a.fb.modo = 'recusa'; a.run("S.budget['2026-12-Casa'] = 30; save()"); await a.espera(); a.fb.modo = 'ok'; a.run('save()'); await a.espera();
  check('recusada: a próxima gravação ainda sabe que falta', chaves() === 'budget/2026-12-Casa', a.fb.escritas);

  console.log('parcelas até a última amortização');
  const div = { id: 'd1', bank: 'caixa', desc: 'Casa', status: 'em_dia', titular: 'Ana', sistema: 'sac', principal: 90000, totalAmount: 90000, parcelaAmount: 1900, totalParcelas: 100, parcelasPagas: 10, taxaMensal: 1, vencimentoDia: 5 };
  const abrirDiv = d => { a = abrir(); a.conectar({ ...base, debts: { d1: { ...div, ...d } } }); a.run("editarDivida('d1')"); a.el('div-edit-id').value = 'd1'; a.el('div-banco').value = 'caixa'; };
  const d1 = () => a.S().debts[0], vis = () => a.el('div-base-wrap').style.display;
  const amort = { amortizacoesExtra: [{ date: '2026-10-01', amount: 10000 }] };
  abrirDiv({}); a.run('salvarDivida()'); check('sem amortização: campo escondido e nada criado', vis() === 'none' && !('parcelasBase' in d1()));
  abrirDiv({}); check('abrir para editar SAC mantém a parcela gravada', +a.el('div-parcela-val').value === 1900, a.el('div-parcela-val').value);
  a.el('div-principal').value = '80000'; a.run('calcParcelaDivida()'); check('mudou o principal: 1ª parcela do SAC', +a.el('div-parcela-val').value === 1600, a.el('div-parcela-val').value);
  abrirDiv(amort); const s0 = a.run('saldoDivida(S.debts[0])'); a.run('salvarDivida()');
  check('dívida antiga: campo visível em branco, salvar não muda o saldo', vis() === 'block' && !('parcelasBase' in d1()) && a.run('saldoDivida(S.debts[0])') === s0);
  a.run("editarDivida('d1')"); a.el('div-edit-id').value = 'd1'; a.el('div-base').value = '10'; a.run('previaSaldoBase()'); const previa = limpo(a.el('div-base-previa').textContent); a.run('salvarDivida()');
  check('preenchido corrige o saldo e a prévia mostra o mesmo', d1().parcelasBase === 10 && a.run('saldoDivida(S.debts[0])') === 90000 && previa.includes('90.000,00'), [d1(), previa]);
  for (const v of ['11', '-1', '2.5']) { a.run("editarDivida('d1')"); a.el('div-edit-id').value = 'd1'; a.el('div-base').value = v; a.run('salvarDivida()'); check('recusa ' + v, d1().parcelasBase === 10); }
  a.run("editarDivida('d1')"); a.el('div-edit-id').value = 'd1'; a.el('div-base').value = ''; a.run('salvarDivida()'); check('apagar volta ao cálculo antigo', !('parcelasBase' in d1()) && a.run('saldoDivida(S.debts[0])') === s0);
  fim();
})();
