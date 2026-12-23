// F1: mudar o fechamento do cartão não move nenhuma compra já lançada; compra nova usa o fechamento novo.
const abrir = require('./_app'), { check, fim } = abrir.placar('FECHAMENTO');
const card = (fecha) => ({ id: 'k1', bank: 'nubank', label: 'Cartão', owner: 'Ana', accountType: 'cartao', limite: '1000', fecha, vence: '10' });
const c = (id, date, o = {}) => ({ id, type: 'despesa', formaPgto: 'credito', accountId: 'k1', amount: 10, date, desc: id, category: 'Casa', user: 'Ana', ...o });

for (const [nome, antes, depois] of [['2 → 20', '2', '20'], ['fecha vazio → 15', '', '15'], ['20 → vazio', '20', '']]) {
  console.log(nome);
  const a = abrir(); a.run('firebaseReady = true');
  a.estado({ accounts: [card(antes), { ...card('5'), id: 'k2' }], transactions: [c('com', '2026-03-10', { faturaRef: '2026-05' }), c('sem1', '2026-03-01'), c('sem2', '2026-03-10'), c('sem3', '2026-12-31'),
    { ...c('semdata'), date: undefined }, c('outro', '2026-03-10', { accountId: 'k2' }), c('deb', '2026-03-10', { formaPgto: 'debito' })] });
  const refs = () => a.run('JSON.stringify(S.transactions.filter(t => t.formaPgto === "credito").map(t => [t.id, getTxFaturaRef(t)]))');
  const r0 = refs();
  a.run("editarConta('k1')"); a.el('cm-banco').value = 'nubank'; a.el('cm-owner').value = 'Ana'; a.el('cm-fecha').value = depois; a.run('salvarConta()');
  check('fatura de todos os lançamentos idêntica', refs() === r0, [r0, refs()]);
  check('fechamento novo gravado', (a.S().accounts[0].fecha || '') === depois);
  check('sem data segue sem fatura; débito e outro cartão intactos', a.S().transactions.filter(t => ['semdata', 'deb', 'outro'].includes(t.id)).every(t => !('faturaRef' in t)));
  check('avisa que as faturas foram mantidas', /continuam nas mesmas faturas/.test(a.toasts.at(-1)), a.toasts);
  const nova = a.run("getTxFaturaRef({ accountId: 'k1', date: '2026-03-17' })");
  check('compra nova usa o fechamento novo', nova === { '20': '2026-03', '15': '2026-04', '': '2026-03' }[depois], nova);
}

console.log('editar depois um lançamento antigo');
const a = abrir(); a.run('firebaseReady = true');
a.estado({ accounts: [card('2')], transactions: [c('x', '2026-03-10')] });
a.run("editarConta('k1')"); a.el('cm-banco').value = 'nubank'; a.el('cm-owner').value = 'Ana'; a.el('cm-fecha').value = '20'; a.run('salvarConta()');
check('presa em abril', a.S().transactions[0].faturaRef === '2026-04');
a.run("abrirEditModal('x')"); a.el('ed-notes').value = 'nota'; a.el('ed-amount').value = '12'; a.run('salvarEdicao()');
const t = a.S().transactions[0];
check('editar nota e valor não move de fatura', t.faturaRef === '2026-04' && t.notes === 'nota' && t.amount === 12, t);
a.run("editarConta('k1')"); a.el('cm-banco').value = 'nubank'; a.el('cm-owner').value = 'Ana'; a.el('cm-label').value = 'Outro nome'; const n = a.toasts.length; a.run('salvarConta()');
check('salvar sem mexer no fechamento não fala de faturas', !/faturas/.test(a.toasts.slice(n).join()), a.toasts.slice(n));
fim();
