// Regressões da auditoria: perda de dados na sincronização, leitura de valores/datas, backup, IA e login.
const abrir = require('./_app'), { check, fim } = abrir.placar('CORRECOES');
const tx = (id, o = {}) => ({ id, type: 'despesa', formaPgto: 'debito', amount: 10, date: '2026-12-05', desc: id, category: 'Casa', user: 'Ana', accountId: 'c1', pago: true, updatedAt: '2026-12-05T10:00:00Z', ...o });
const conta = { id: 'c1', bank: 'nubank', label: 'Conta', owner: 'Ana', accountType: 'conta', updatedAt: '2026-01-01T00:00:00Z' };
const cats = { receita: ['Salário'], investimento: ['CDB'], despesa: { Casa: ['Luz'], Pedro: ['Festa de Aniversário'], Taxas: ['Pgto Fatura'] }, despesaOrder: ['Casa', 'Pedro', 'Taxas', 'Diversos', 'Servicos'] };
const base = () => ({ settings: { u1: 'Ana', u2: 'Bia', usdRate: 5 }, accounts: { c1: conta }, transactions: { a: tx('a'), b: tx('b') }, customCats: cats, budget: { '2026-12-Casa': 500 }, debts: { d1: { id: 'd1', desc: 'x' } }, contasFixas: [{ id: 'f' }] });
const J = x => JSON.parse(JSON.stringify(x));

(async () => {
  console.log('D1 antes de conectar');
  let a = abrir(); a.estado({ transactions: [tx('a')] }); a.run('marcarAppIniciado()'); a.run("S.transactions.push({ id: 'novo' })");
  let erro; try { a.run('save()'); } catch (e) { erro = e; }
  check('save recusa, volta o estado e avisa', erro && a.S().transactions.length === 1 && /nada foi salvo/.test(a.toasts.at(-1)) && !a.fb.escritas.length && !a.cache.fincasal_v2);
  const ev = { error: erro, p: 0, preventDefault() { this.p = 1; } }; a.eventos.error(ev); const ev2 = { error: new Error('outro'), p: 0, preventDefault() { this.p = 1; } }; a.eventos.error(ev2);
  check('só esse erro é silenciado no console', ev.p === 1 && ev2.p === 0);
  a = abrir(); a.estado({}); a.run('save()'); check('save dentro do init (antes do boot terminar) não avisa', !a.toasts.length && a.cache.fincasal_v2);
  a.conectar(base()); a.run('marcarAppIniciado()'); a.run("S.transactions.push({ id: 'n2', amount: 1 }); save()");
  check('depois de conectar grava só o novo', Object.keys(a.fb.escritas.at(-1)).join() === 'transactions/n2', a.fb.escritas);

  console.log('D2/D4 gravação que falha');
  for (const modo of ['recusa', 'excecao']) {
    a = abrir(); a.conectar(base()); a.run('marcarAppIniciado()'); await a.espera(); a.fb.escritas.length = 0;
    const antes = a.run('JSON.stringify(_remote)'); a.fb.modo = modo;
    a.run("S.transactions[0].amount = 99; S.transactions.push({ id: 'n', amount: 1 }); S.transactions = S.transactions.filter(t => t.id !== 'b'); save()"); await a.espera();
    check(modo + ': não trava, _remote volta ao que o servidor tem', a.run('_inflight') === 0 && a.run('JSON.stringify(_remote)') === antes);
    check(modo + ': aviso fixo na tela e status de erro', /NÃO foi salva/.test(a.els['nao-salvo-banner'].firstChild.textContent) && a.el('sync-status').dataset.state === 'error');
    check(modo + ': não reenviou sozinho', a.fb.escritas.length === 0);
    if (modo === 'excecao') check('excecao: memória volta ao estado do servidor', a.S().transactions.map(t => t.id).join() === 'a,b' && a.S().transactions[0].amount === 10, a.S().transactions);
    a.fb.modo = 'ok'; a.run('S.settings.x = 1; save()'); await a.espera();
    check(modo + ': próxima gravação não regrava a base inteira', !Object.keys(a.fb.escritas[0]).includes('transactions'), Object.keys(a.fb.escritas[0]));
  }
  a = abrir(); a.conectar(base()); a.fb.modo = 'recusa'; a.run('S.settings.x = 2; pushToFirebase(true)'); await a.espera();
  check('falha de gravação automática não assusta a pessoa', !a.els['nao-salvo-banner']);
  const sair = { p: 0, preventDefault() { this.p = 1; } }; a.eventos.beforeunload(sair); a.run('_inflight = 1'); const sair2 = { p: 0, preventDefault() { this.p = 1; } }; a.eventos.beforeunload(sair2);
  check('fechar a aba só pergunta com gravação em andamento', !sair.p && sair2.p);

  console.log('D3 coleção ausente');
  a = abrir(); a.conectar(base()); const sem = base(); delete sem.debts; delete sem.contasFixas; delete sem.budget; a.conectar(sem);
  check('dívidas, contas fixas e metas ausentes ficam vazias', !a.S().debts.length && !a.S().contasFixas.length && !Object.keys(a.S().budget).length && !a.els['nao-salvo-banner']);
  const semTx = base(); delete semTx.transactions; await a.espera(); a.fb.escritas.length = 0; a.conectar(semTx);
  check('lançamentos ausentes: mantém na tela e avisa', a.S().transactions.length === 2 && /não vieram do servidor/.test(a.els['nao-salvo-banner'].firstChild.textContent));
  a.run('S.settings.y = 1; save()'); await a.espera();
  check('e não regrava por cima', Object.keys(a.fb.escritas.at(-1)).every(k => k.startsWith('settings/')) && a.fb.escritas.at(-1)['settings/y'] === 1, a.fb.escritas);
  { const b = abrir(), cinco = base(); ['c', 'd', 'e'].forEach(k => { cinco.transactions[k] = tx(k); }); b.conectar(cinco); b.conectar(semTx); b.conectar({ ...semTx, transactions: { f: tx('f') } });
    check('chave recriada com 1 item (outro aparelho lançou) não apaga a cópia daqui', b.S().transactions.length === 5 && JSON.parse(b.cache.fincasal_v2).transactions.length === 5, b.S().transactions.length);
    b.conectar(cinco); check('voltando o servidor completo, segue o servidor de novo', b.S().transactions.length === 5 && b.run('_colecoesSumidas.length') === 0); }
  a.run('__o => importarDados(__o)')({ target: { files: [JSON.stringify({ transactions: [tx('a'), tx('b')] })], value: '' } }); await a.espera();
  check('restaurar backup grava os lançamentos de volta', 'transactions/a' in a.fb.escritas.at(-1) && 'transactions/b' in a.fb.escritas.at(-1), a.fb.escritas.at(-1));
  a = abrir(); a.conectar(base()); await a.espera(); a.fb.escritas.length = 0; a.conectar(null); await a.espera();
  check('banco inteiro vazio com dados aqui: não regrava, avisa', !a.fb.escritas.length && a.S().transactions.length === 2 && a.els['nao-salvo-banner'], a.fb.escritas);
  a = abrir(); a.estado({}); a.conectar(null); await a.espera(); check('primeiro uso de verdade continua gravando', a.fb.escritas.length === 1);

  console.log('D5 cache bloqueado');
  a = abrir(); a.fb.semCache = true; a.conectar(base()); a.run('S.settings.z = 1; save()'); await a.espera();
  check('grava no Firebase mesmo assim', a.fb.escritas.some(e => e['settings/z'] === 1));

  console.log('chaves e categorias');
  check('nome comum dá a mesma chave de sempre', a.run("getBudgetKey(2026, 11, 'Alimentação')") === '2026-12-Alimentação');
  check('proibidos trocados só na chave', !/[.#$/\[\]]/.test(a.run("getBudgetKey(2026, 11, 'Ações / FIIs.[x]#$')")));
  a = abrir(); a.conectar(base()); a.run("S.budget['2026-11-Casa'] = 300; S.catOrcGroup = { Casa: 'essencial' }; renameCatDespesa('Casa', 'Lar')");
  check('renomear leva metas de todos os meses e o grupo', a.S().budget['2026-12-Lar'] === 500 && a.S().budget['2026-11-Lar'] === 300 && !('2026-12-Casa' in a.S().budget) && a.S().catOrcGroup.Lar === 'essencial' && !a.S().catOrcGroup.Casa);
  a.run("renameCatDespesa('Lar', 'Água/Luz')"); check('renomear com barra é recusado', !!a.S().customCats.despesa.Lar);

  console.log('valores e datas importados');
  const v = s => a.run('__s => lerValor(__s)')(s);
  for (const [s, e] of [['31,90', 31.9], ['31.90', 31.9], ['R$ 1.234,56', 1234.56], ['1,234.56', 1234.56], ['1.234', 1234], ['1.234.567', 1234567], ['12.345.678,9', 12345678.9], ['1234', 1234], ['-50,00', -50], ['50,00-', 50], ['0,05', 0.05], [31.9, 31.9]]) check(`"${s}" = ${e}`, v(s) === e, v(s));
  check('sem número → NaN', ['', null, undefined, 'abc', '-'].every(s => Number.isNaN(v(s))));
  a.run("S.accounts = [{ id: 'c1', owner: 'Ana', accountType: 'conta' }]"); a.el('imp-conta').value = 'c1'; a.el('imp-tipo').value = 'despesa';
  const csv = t => { a.run('__t => parseCSV(__t)')(t); return a.run('pendingImportTxs.map(t => [t.date, t.desc, t.amount])'); };
  check('CSV ; com BOM, CRLF e acento', JSON.stringify(csv('\uFEFFData Lançamento;Histórico;Valor (R$)\r\n05/12/2026;LUZ, ÁGUA;-1.234,56\r\n')) === '[["2026-12-05","LUZ, ÁGUA",1234.56]]', csv('Data;Histórico;Valor\n05/12/2026;x;1'));
  check('CSV , com aspas', JSON.stringify(csv('date,title,amount\n2026-12-05,"Loja, a ""boa""",1200.50')) === '[["2026-12-05","Loja, a \\"boa\\"",1200.5]]', csv('date,title,amount\n2026-12-05,"Loja, a ""boa""",1200.50'));
  a.run("S.accounts.push({ id: 'k1', owner: 'Ana', accountType: 'cartao' })"); a.el('imp-conta').value = 'k1';
  check('fatura Nubank: pagamento e estorno (negativos) não viram gasto, e avisa', JSON.stringify(csv('date,title,amount\n2026-12-01,Mercado,31.90\n2026-12-05,Pagamento recebido,-1500.00')) === '[["2026-12-01","Mercado",31.9]]' && /1 linha/.test(a.toasts.at(-1)));
  a.el('imp-conta').value = 'c1';
  check('CSV com tab sem cabeçalho', JSON.stringify(csv('05/12/2026\tA\t10,00\n06/12/2026\tB\t20')) === '[["2026-12-05","A",10],["2026-12-06","B",20]]');
  const fat = (t, m, y) => a.run('(__t, __m, __y) => parseFaturaText(__t, __m, __y).map(x => [x.date, x.amount])')(t, m, y);
  check('fatura de jan/2027: dezembro é 2026, janeiro é 2027', JSON.stringify(fat('15 DEZ A 10,00\n02 JAN B 1.250,00\n20/12 C 5.50\n20/12/25 D 7,00', 0, 2027)) === '[["2026-12-15",10],["2027-01-02",1250],["2026-12-20",5.5],["2025-12-20",7]]', fat('15 DEZ A 10,00\n02 JAN B 1.250,00\n20/12 C 5.50\n20/12/25 D 7,00', 0, 2027));
  check('resumo do chat fecha com os cards do Painel', (() => { const b = abrir(); b.estado({ transactions: [tx('r', { type: 'receita', amount: 1000 }), tx('p', { amount: 300, desc: 'Pagamento Fatura X' }), tx('q', { amount: 50, pago: false }), tx('t', { amount: 70, isTransfer: true })] }); return /R\$\s700,00/.test(b.run("processChat('resumo')")); })());
  const mes = s => a.run('__s => parseMonthFromMsg(__s)')(s);
  check('meses só como palavra inteira', ['maior gasto', 'gastei com outros', 'comprar', 'setor', 'dezena'].every(s => mes(s) === null) && mes('gastei em março?') === 2 && mes('mai/2026') === 4 && mes('dez 2026') === 11 && mes('03/2026') === 2);

  console.log('backup, apagar tudo, titular');
  const imp = o => a.run('__o => importarDados(__o)')({ target: { files: [JSON.stringify(o)], value: '' } });
  a = abrir(); a.conectar(base()); a.run("S.deletedIds.push({ id: 'z', deletedAt: '2026-12-19T00:00:00Z' })");
  imp({ transactions: [tx('z'), tx('novo'), tx('a', { amount: 1, updatedAt: '2020' })], budget: { '2026-12-Casa': 1, '2026-10-Casa': 9 }, settings: { u1: 'Outro' } });
  check('traz o que falta, mantém atual em conflito, avisa os barrados', a.S().transactions.map(t => t.id).sort().join() === 'a,b,novo' && a.S().transactions[0].amount === 10 && a.S().budget['2026-12-Casa'] === 500 && a.S().budget['2026-10-Casa'] === 9 && a.S().settings.u1 === 'Ana' && /1 item/.test(a.toasts.at(-1)) && !/sucesso/.test(a.toasts.at(-1)), a.toasts);
  imp({ transactions: [tx('novo')] }); check('sem conflito diz sucesso', /sucesso/.test(a.toasts.at(-1)));
  a.run('apagarTudo()'); check('cancelar o APAGAR não apaga', a.S().transactions.length === 3);
  a.run("prompt = () => 'apagar'; exportou = 0; exportarDados = () => { exportou = 1; }; apagarTudo()"); check('digitando APAGAR exporta e apaga', a.run('exportou') === 1 && !a.S().transactions.length);
  a = abrir(); a.conectar(base()); a.el('cfg-u1').value = 'Aninha'; a.el('cfg-u2').value = 'Bia'; a.run('salvarConfig()');
  check('nome de titular com lançamentos não troca', a.S().settings.u1 === 'Ana' && /Não dá pra trocar/.test(a.toasts.at(-1)));
  a.el('cfg-u1').value = 'Ana'; a.el('cfg-u2').value = 'Beatriz'; a.run('salvarConfig()'); check('nome sem nenhum registro troca', a.S().settings.u2 === 'Beatriz');

  console.log('assistente e login');
  a = abrir(); a.conectar(base()); a.run('confirm = () => false');
  check('IA não exclui nem importa sem confirmação', /NÃO autorizou/.test(a.run("executeAITool('delete_transaction', { id: 'a' })")) && /NÃO autorizou/.test(a.run("executeAITool('import_fatura_text', { text: 'X 1,00', month: 12, year: 2026, accountId: 'c1' })")) && a.S().transactions.length === 2);
  check('IA com valor inválido não grava', /Não adicionei/.test(a.run("executeAITool('add_transaction', { desc: 'x', amount: 'abc', date: '2026-12-01' })")) && a.S().transactions.length === 2);
  check('e-mail fora da lista não é ninguém', a.run("emailToUserKey('x@y.com')") === '' && a.run("emailToUserKey(' ' + Object.keys(USER_EMAILS)[0].toUpperCase())") === 'u1');
  await a.run('logout()'); check('sair limpa memória e cache', !a.S().transactions.length && !a.S().settings.apiKey && !a.cache.fincasal_v2 && a.run('firebaseReady') === false);
  a = abrir(); a.conectar(base()); a.run('marcarAppIniciado()'); a.fb.modo = 'excecao'; a.run('S.settings.q = 1; save()'); await a.run('logout()'); await a.espera();
  check('resposta atrasada do servidor depois de sair não traz os dados de volta', !a.S().transactions.length && !a.cache.fincasal_v2);
  fim();
})();
