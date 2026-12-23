// Débito nasce pago; recorrente futuro vira pago sozinho no dia; crédito e pendência antiga não mudam.
const abrir = require('./_app'), { check, fim } = abrir.placar('DEBITO');
const conta = { id: 'c1', bank: 'nubank', label: 'x', owner: 'Ana', accountType: 'conta' };
const cartao = { id: 'k1', bank: 'nubank', label: 'k', owner: 'Ana', accountType: 'cartao', fecha: 10, vence: 20 };
const tx = (id, o = {}) => ({ id, type: 'despesa', desc: id, amount: 100, category: 'Casa', subcategory: '', date: '2026-12-26', user: 'Ana', accountId: 'c1', formaPgto: 'debito', pago: false, ...o });
const dia = (a, d) => { a.rel.agora = new Date(d + 'T12:00:00').getTime(); };
const novo = (hoje, forma, o = {}) => {
  const a = abrir(); dia(a, hoje); a.conectar({ accounts: { c1: conta, k1: cartao }, settings: { u1: 'Ana', u2: 'Bia', usdRate: 5 } });
  a.run("setType('despesa')"); a.run(`setFormaPgto('${forma}')`);
  const v = { 'f-conta': forma === 'credito' ? 'k1' : 'c1', 'f-valor': '100', 'f-descricao': 'Luz', 'f-categoria': 'Casa', 'f-usuario': 'Ana', 'f-data': hoje, 'f-fatura': '', ...o.v };
  Object.keys(v).forEach(k => { a.el(k).value = v[k]; });
  a.el('f-recorrente').checked = !!o.rec; a.el('f-recorrente-meses').value = '4'; a.el('f-pago').checked = false;
  a.visivel = a.el('f-row-pago').style.display;
  const nome = a.run('typeof addTransaction') === 'function' ? 'addTransaction' : NOME;
  a.run('__e => ' + nome + '(__e)')({ preventDefault() {} });
  return a;
};
const NOME = (require('fs').readFileSync(require('path').join(__dirname, '../../js/05-transacoes.js'), 'utf8').match(/function (\w+)\(e\) \{\s*e\.preventDefault/) || [])[1];

let a = novo('2026-12-23', 'debito');
check('débito novo nasce pago, sem a caixa na tela', a.S().transactions.length === 1 && a.S().transactions[0].pago === true && a.visivel === 'none', a.S().transactions);
a = novo('2026-12-23', 'credito');
check('crédito continua como era', a.S().transactions.length === 1 && a.S().transactions[0].pago === false && a.visivel === 'block', a.S().transactions);
a = novo('2026-12-23', 'debito', { rec: true });
const pend = () => a.run('S.transactions.map(t => estaPendente(t))').join();
check('recorrente: 1ª paga, futuras pendentes', pend() === 'false,true,true,true', pend());
dia(a, '2027-01-22'); check('véspera ainda pendente', pend() === 'false,true,true,true', pend());
dia(a, '2027-01-23'); check('no dia conta como paga', pend() === 'false,false,true,true', pend());
a = novo('2026-12-23', 'debito', { rec: true, v: { 'f-data': '2026-10-05' } });
check('recorrente começando no passado: meses passados pagos', pend() === 'false,false,false,true', pend());

a = abrir(); dia(a, '2026-12-27');
a.estado({ accounts: [conta, cartao], transactions: [tx('r', { type: 'receita', amount: 1000, pago: true }), tx('hoje'), tx('velha', { date: '2026-11-10' }), tx('futura', { date: '2026-12-30' }), tx('cred', { formaPgto: 'credito', accountId: 'k1' })] });
check('saldo desconta só o débito cujo dia chegou', a.run('saldoConta(S.accounts[0])') === 900, a.run('saldoConta(S.accounts[0])'));
const p = id => a.S().transactions.find(t => t.id === id);
a.run("abrirEditModal('hoje')"); check('edição de débito pago: sem a caixa', a.el('ed-row-pago').style.display === 'none' && a.el('ed-pago').checked);
a.run("abrirEditModal('velha')"); check('pendência antiga: caixa aparece desmarcada', a.el('ed-row-pago').style.display === 'block' && !a.el('ed-pago').checked);
a.run("abrirEditModal('cred')"); a.run("setEditFormaPgto('debito')"); a.el('ed-conta').value = 'c1'; a.run('salvarEdicao()');
check('crédito trocado para débito fica pago', p('cred').formaPgto === 'debito' && p('cred').pago === true, p('cred'));
a.run("abrirEditModal('cred')"); a.run("setEditFormaPgto('credito')"); a.el('ed-conta').value = 'k1'; a.run('salvarEdicao()');
check('débito trocado para crédito volta a pendente', p('cred').formaPgto === 'credito' && p('cred').pago === false, p('cred'));
fim();
