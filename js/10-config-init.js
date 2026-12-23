// FinançasCasal — 10-config-init.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.

// ─── CONFIG ───────────────────────────────────────────────────────────────────
function loadConfig() {
  document.getElementById('cfg-u1').value=S.settings.u1;
  document.getElementById('cfg-u2').value=S.settings.u2;
  document.getElementById('cfg-apikey').value=S.settings.apiKey;
  document.getElementById('cfg-password').value='';
  document.getElementById('cfg-password2').value='';
  setProvider(S.settings.apiProvider);
}

function setProvider(p) {
  S.settings.apiProvider=p;
  document.getElementById('pbtn-openai').className  = 'provider-btn'+(p==='openai'?' active':'');
  document.getElementById('pbtn-anthropic').className = 'provider-btn'+(p==='anthropic'?' active':'');
  const row = document.getElementById('cfg-model-row');
  const sel = document.getElementById('cfg-model');
  if (row && sel) {
    row.style.display = p === 'anthropic' ? 'block' : 'none';
    sel.innerHTML = AI_MODELS.map(m => `<option value="${m.id}">${m.label}</option>`).join('');
    sel.value = AI_MODELS.some(m => m.id === S.settings.aiModel) ? S.settings.aiModel : AI_DEFAULT_MODEL;
  }
}

// O nome do titular é o que liga cada lançamento à pessoa. Trocar só aqui escondia tudo que
// já estava no nome antigo.
function titularEmUso(nome) {
  if (!nome) return 0;
  return S.transactions.filter(t => t && t.user === nome).length + S.accounts.filter(a => a && a.owner === nome).length +
    [...(S.debts || []), ...(S.investments || [])].filter(x => x && x.titular === nome).length;
}

function salvarConfig() {
  for (const k of ['u1', 'u2']) {
    const campo = document.getElementById('cfg-' + k), atual = S.settings[k], n = titularEmUso(atual);
    if (campo.value.trim() && campo.value.trim() !== atual && n) {
      campo.value = atual;
      toast(`❌ Não dá pra trocar o nome "${atual}": ${n} registros estão nesse nome e sumiriam dos filtros. Nada foi salvo.`, 7000);
      return;
    }
  }
  S.settings.u1=document.getElementById('cfg-u1').value.trim()||S.settings.u1;
  S.settings.u2=document.getElementById('cfg-u2').value.trim()||S.settings.u2;
  S.settings.apiKey=document.getElementById('cfg-apikey').value.trim();
  const mSel=document.getElementById('cfg-model'); if (mSel && mSel.value) S.settings.aiModel=mSel.value;
  const p1=document.getElementById('cfg-password').value;
  const p2=document.getElementById('cfg-password2').value;
  if (p1 || p2) {
    if (p1 !== p2) { toast('❌ As senhas não coincidem!'); return; }
    if (p1.length < 6) { toast('❌ Senha deve ter pelo menos 6 caracteres'); return; }
    const u = db ? firebase.auth().currentUser : null;
    if (!u) { toast('❌ Faça login novamente para trocar a senha'); return; }
    u.updatePassword(p1).then(() => {
      document.getElementById('cfg-password').value='';
      document.getElementById('cfg-password2').value='';
      toast('✅ Senha alterada!');
    }).catch(e => {
      if (e.code === 'auth/requires-recent-login') toast('⚠️ Por segurança, saia e entre de novo antes de trocar a senha.');
      else toast('❌ ' + (e.message || 'Erro ao trocar senha'));
    });
  }
  save();
  document.getElementById('header-users').textContent=`${S.settings.u1} & ${S.settings.u2}`;
  refreshUserSelects();
  updateAIStatus();
  toast('✅ Configurações salvas!');
}

function exportarDados() {
  const exportData = {
    version: 2,
    exportedAt: new Date().toISOString(),
    transactions: S.transactions,
    accounts: S.accounts,
    debts: S.debts,
    investments: S.investments,
    budget: S.budget,
    catOrcGroup: S.catOrcGroup,
    chatHistory: S.chatHistory,
    customCats: S.customCats,
    customBanks: S.customBanks,
    deletedIds: S.deletedIds,
    loveMessages: S.loveMessages || [],
    acertos: S.acertos || {},
    contasFixas: S.contasFixas || [],
    settings: { u1: S.settings.u1, u2: S.settings.u2 }
  };
  const blob = new Blob([JSON.stringify(exportData, null, 2)], {type:'application/json'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `financas_casal_backup_${hojeLocal()}.json`;
  a.click();
  URL.revokeObjectURL(a.href);
  toast('📤 Backup completo exportado!');
}

function importarDados(e) {
  const file = e.target.files[0];
  if (!file) return;
  const r = new FileReader();
  r.onload = ev => {
    try {
      const d = JSON.parse(ev.target.result);
      const itens = c => fbToArray(d[c]).filter(x => x && x.id);
      const tombstones = mergeTombstones(S.deletedIds, itens('deletedIds'));
      // Merge por ID (não substitui, combina). Item excluído há menos de 30 dias NÃO volta: conta e avisa.
      const apagados = new Set(tombstones.map(t => t.id));
      let barrados = 0;
      const juntar = c => {
        barrados += itens(c).filter(x => apagados.has(x.id)).length;
        S[c] = mergeArrayById(S[c] || [], itens(c), tombstones);
      };
      ['transactions', 'accounts', 'debts', 'investments', 'loveMessages'].forEach(c => { if (d[c]) juntar(c); });
      // Metas, grupos, acertos e bancos: em conflito vale o que está no app agora
      const metas = {};
      Object.entries(d.budget || {}).forEach(([k, v]) => { metas[k.slice(0, 8) + chaveOrcamento(k.slice(8))] = v; });
      const metasMantidas = Object.keys(metas).filter(k => k in (S.budget || {}) && S.budget[k] !== metas[k]).length;
      S.budget = { ...metas, ...(S.budget || {}) };
      if (d.catOrcGroup)  S.catOrcGroup  = { ...d.catOrcGroup, ...(S.catOrcGroup || {}) };
      if (d.acertos)      S.acertos      = { ...d.acertos, ...(S.acertos || {}) };
      if (d.customBanks)  { S.customBanks = { ...d.customBanks, ...(S.customBanks || {}) }; Object.assign(BANKS, S.customBanks); }
      if (d.contasFixas && !(S.contasFixas || []).length) S.contasFixas = fbToArray(d.contasFixas);
      if (d.deletedIds)   S.deletedIds   = tombstones;
      if (d.customCats && !S.customCats) S.customCats = normalizeCustomCats(d.customCats);
      if (d.settings) {
        const { u1, u2, ...resto } = d.settings;
        S.settings = { ...S.settings, ...resto, u1: S.settings.u1 || u1 || '', u2: S.settings.u2 || u2 || '' };
      }
      liberarColecoesSumidas();
      save();
      const avisos = [];
      if (barrados) avisos.push(`${barrados} item(ns) não voltaram porque foram excluídos nos últimos 30 dias`);
      if (metasMantidas) avisos.push(`${metasMantidas} meta(s) ficaram com o valor atual`);
      toast(avisos.length ? '⚠️ Backup importado em parte: ' + avisos.join('; ') + '.' : '📥 Backup importado com sucesso!', avisos.length ? 9000 : 3000);
      goto('dashboard');
    } catch (err) { if (err instanceof ErroNaoSalvo) return; console.warn('Importar backup:', err); toast('❌ Arquivo inválido'); }
  };
  r.readAsText(file);
  e.target.value = '';
}

function apagarTudo() {
  exportarDados();   // baixa uma cópia antes de qualquer coisa
  const resp = prompt(`Isto apaga ${S.transactions.length} lançamentos e as conversas do assistente, para os dois, e não pode ser desfeito.\n\nUm backup acabou de ser baixado neste aparelho.\n\nPara confirmar, digite APAGAR:`);
  if (resp === null) return;
  if (resp.trim().toUpperCase() !== 'APAGAR') { toast('Nada foi apagado: a palavra não confere.'); return; }
  S.transactions=[];
  S.chatHistory=[];
  save();
  toast('🗑️ Lançamentos e conversas apagados');
  goto('dashboard');
}

// ─── INIT ─────────────────────────────────────────────────────────────────────
function seedAccounts() {
  // Use old timestamp so Firebase data ALWAYS wins in merge
  const _seed = '2020-01-01T00:00:00.000Z';
  const defaults = [
    { id: 'nubank_conta',  bank:'nubank',  label:'Conta Nubank',   owner: S.settings.u1, accountType:'conta', tipoConta:'corrente', updatedAt: _seed },
    { id: 'sicredi_conta', bank:'sicredi', label:'Conta Sicredi',  owner: S.settings.u1, accountType:'conta', tipoConta:'corrente', updatedAt: _seed },
    { id: 'card_nubank',   bank:'nubank',  label:'Cartão Nubank',  owner: S.settings.u1, accountType:'cartao', tipoConta:null, limite:'17500', fecha:'2', vence:'10', updatedAt: _seed },
    { id: 'card_sicredi',  bank:'sicredi', label:'Cartão Sicredi', owner: S.settings.u1, accountType:'cartao', tipoConta:null, limite:'13000', fecha:'2', vence:'15', updatedAt: _seed },
  ];
  let changed = false;
  // Only add missing accounts, NEVER remove or deduplicate existing ones
  // Check by bank+accountType to avoid duplicates when user already created one manually
  for (const a of defaults) {
    const exists = S.accounts.find(x => x.id === a.id || (x.bank === a.bank && x.accountType === a.accountType));
    if (!exists) { S.accounts.push(a); changed = true; }
  }
  if (changed) save();
}

function importExcelData() {
  // Importação automática DESATIVADA permanentemente.
  // Os dados já foram importados. Qualquer nova importação deve ser feita
  // manualmente pelo Assistente IA ou pelo modal de Import.
  return;
}
