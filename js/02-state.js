// FinançasCasal — 02-state.js
// Módulo carregado em ordem por index.html (escopo global compartilhado). Não use import/export.

// ─── STATE ────────────────────────────────────────────────────────────────────
function estadoVazio() {
  return {
    transactions: [],
    accounts: [],
    chatHistory: [],
    budget: {},
    catOrcGroup: {},
    debts: [],
    investments: [],
    deletedIds: [],
    loveMessages: [],
    acertos: {},          // { 'YYYY-MM': { amount, from, to, at } } — acerto de contas do casal
    contasFixas: [],      // grade de Vencimentos (12b-vencimentos.js)
    customCats: null,
    settings: {
      u1: '', u2: '',
      apiKey: '', apiProvider: 'openai',
      password: '',
      usdRate: null, usdRateAt: null
    }
  };
}
let S = estadoVazio();
let currentType = 'receita';
let charts = {};
let deleteId = null;
let editContaId = null;
let titularFilter = 'ambos';
let dashView = 'conta';
let barChartType = 'bar';
let ccCardFilter = '';
let ccCatMode = 'cat';       // 'cat' or 'sub'
let ccCatDrillCat = null;    // categoria clicada para drill-down no crédito

// Detecta transação de pagamento de fatura (excluir dos gráficos de despesas)
function isPgtoFatura(t) {
  return (t.desc && t.desc.startsWith('Pagamento Fatura')) ||
         (t.category === 'Taxas' && t.subcategory === 'Pgto Fatura');
}

// Parcela de fatura parcelada (quando não dá pra pagar a fatura cheia e o resto vira N parcelas).
// Entra na FATURA (é o que se paga), mas NÃO é gasto novo: as compras já foram contadas quando feitas.
function isParcelamentoFatura(t) {
  return t.category === 'Taxas' && t.subcategory === 'Parcelamento Fatura';
}

const CATS = {
  receita:      ['Salário','Freelance','Bônus','Aluguel Recebido','Dividendos','Reembolso','Outros'],
  investimento: ['Renda Fixa','Ações','FIIs','Tesouro Direto','Criptomoedas','Poupança','Previdência','Outros']
};

// Despesa categories with subcategories
const CATS_DESPESA = {
  'Alimentação':  ['Restaurante','Delivery','Lanchonete/Bar','Mercado','Geral'],
  'Mercado':      [],
  'Saúde':        ['Farmácia','Academia/Fitness','Médico','Exames','Suplementos','Geral'],
  'Assinaturas':  ['Streaming','Software/App','Games','Outros'],
  'Lazer':        ['Passeio','Shows/Eventos','Bar/Balada','Hobbies','Geral'],
  'Viagem':       ['Hospedagem','Transporte','Alimentação','Passeio','Geral'],
  'Carro':        ['Combustível','IPVA/Licenciamento','Manutenção','Estacionamento','Pedágio'],
  'Vestuário':    [],
  'Educação':     ['Cursos','Livros','Material','Escola','Geral'],
  'Casa':         ['Internet','Luz','Água','Gás','Aluguel','Condomínio','Manutenção','Geral'],
  'Games':        [],
  'Presente':     [],
  'Pets':         ['Ração','Veterinário','Banho/Tosa','Geral'],
  'Outros':       [],
};

// O Firebase não guarda array vazio: categoria de despesa sem subcategoria chegava AUSENTE
// e sumia do modal (foi assim que Vestuário/Mercado/Games/Presente viraram "fantasmas").
// `despesaOrder` (lista de nomes, nunca vazia) diz quais categorias existem e em que ordem.
// Rodar em TODO ponto que carrega customCats, antes de qualquer save().
function normalizeCustomCats(cc) {
  if (!cc || typeof cc !== 'object') return cc;
  const desp = cc.despesa || {};
  const subs = n => Array.isArray(desp[n]) ? desp[n].filter(Boolean) : [];
  const out = {};
  (Array.isArray(cc.despesaOrder) ? cc.despesaOrder : []).forEach(n => { if (n && !(n in out)) out[n] = subs(n); });
  Object.keys(desp).forEach(n => { if (!(n in out)) out[n] = subs(n); });
  cc.despesa = out;
  cc.despesaOrder = Object.keys(out);
  return cc;
}

const COLORS = ['#4f5bd5','#0ea5b7','#e0912f','#8b6fd6','#3b82c4','#c2578f','#5f9e8f','#b7791f','#7c8aa5','#a855a0','#2f6f9f','#9a8c5a'];
const MESES  = ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'];
const MESES_FULL = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];

const BANKS = {
  bradesco: {
    name:'Bradesco', color:'#CC0000', bg:'#FFF0F0', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#CC0000"/><text x="24" y="32" text-anchor="middle" fill="white" font-family="Arial,sans-serif" font-weight="900" font-size="20">B</text>`
  },
  nubank: {
    name:'Nubank', color:'#820AD1', bg:'#F5E6FF', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#820AD1"/><text x="24" y="32" text-anchor="middle" fill="white" font-family="Arial,sans-serif" font-weight="900" font-size="16" letter-spacing="-1">Nu</text>`
  },
  sicredi: {
    name:'Sicredi', color:'#007A3D', bg:'#E6FFF2', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#007A3D"/><text x="24" y="32" text-anchor="middle" fill="white" font-family="Arial,sans-serif" font-weight="900" font-size="14">SC</text>`
  },
  binance: {
    name:'Binance', color:'#F0B90B', bg:'#FFFBEA', currency:'USD',
    svg:`<rect width="48" height="48" rx="0" fill="#F0B90B"/><polygon points="24,10 28,14 24,18 20,14" fill="white"/><polygon points="15,19 19,15 23,19 19,23" fill="white"/><polygon points="33,19 29,15 25,19 29,23" fill="white"/><polygon points="24,20 28,24 24,28 20,24" fill="white"/><polygon points="24,30 28,26 32,30 28,34" fill="white"/><polygon points="24,30 20,26 16,30 20,34" fill="white"/>`
  },
  caixa: {
    name:'Caixa', color:'#005CA9', bg:'#E6F0FF', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#005CA9"/><path d="M24 8 L38 20 L34 20 L34 38 L14 38 L14 20 L10 20 Z" fill="#F79520"/><rect x="20" y="26" width="8" height="12" fill="#005CA9"/>`
  },
  itau: {
    name:'Itau', color:'#003399', bg:'#E6ECFF', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#003399"/><text x="24" y="32" text-anchor="middle" fill="#FF6600" font-family="Arial,sans-serif" font-weight="900" font-size="16">IT</text>`
  },
  mercado_pago: {
    name:'Mercado Pago', color:'#009EE3', bg:'#E6F7FF', currency:'BRL',
    svg:`<rect width="48" height="48" rx="0" fill="#009EE3"/><text x="24" y="32" text-anchor="middle" fill="white" font-family="Arial,sans-serif" font-weight="900" font-size="14">MP</text>`
  },
};

// Banco de uma conta, sempre com nome/cor/moeda: conta apontando pra banco que não existe mais
// (banco personalizado removido, backup antigo) derrubava a tela inteira.
function bankOf(key) {
  return BANKS[key] || { name: String(key || 'Banco'), color: 'var(--text-3)', bg: 'var(--bg)', currency: 'BRL', svg: '<text x="24" y="31" text-anchor="middle" fill="white" font-size="16">?</text>' };
}

// ─── VALOR DIGITADO/IMPORTADO ─────────────────────────────────────────────────
// Lê valor em qualquer formato: "31,90", "31.90", "1.234,56", "1,234.56", "R$ 1.234".
// O último separador só é decimal se vier seguido de 1 ou 2 dígitos; os outros são de milhar.
// Texto sem número → NaN. O sinal de menos é preservado.
function lerValor(txt) {
  const s = String(txt === null || txt === undefined ? '' : txt).replace(/[^\d.,-]/g, '');
  const m = s.match(/^(-?)([\d.,]*\d)-?$/);
  if (!m) return NaN;
  const dec = m[2].match(/^(.*)[.,](\d{1,2})$/);
  const inteiro = (dec ? dec[1] : m[2]).replace(/[.,]/g, '') || '0';
  return parseFloat(m[1] + inteiro + '.' + (dec ? dec[2] : '0'));
}

// ─── DATA DE HOJE ─────────────────────────────────────────────────────────────
// 'YYYY-MM-DD' no fuso do aparelho. NÃO usar toISOString() pra isso: ele é UTC, e no Brasil
// (UTC-3) das 21h à meia-noite já devolve o dia seguinte (e, no último dia, o mês seguinte).
// Carimbos de sincronização (updatedAt, deletedAt) continuam em toISOString().
function hojeLocal(d = new Date()) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

// Débito sai direto da conta: ninguém precisa marcar como pago. O que tem data futura (recorrente dos
// próximos meses) fica pendente até o dia chegar e daí conta como pago sozinho, sem gravar nada.
// Pendências de débito anteriores a DEBITO_AUTO_DESDE continuam como estavam, pra não mexer em saldo antigo.
// Tem cópia em reports/send_report.js: mudou aqui, muda lá.
const DEBITO_AUTO_DESDE = '2026-12-23';
function estaPendente(t) {
  if (t.pago !== false) return false;
  if (t.type !== 'despesa' || t.formaPgto === 'credito' || !t.date || t.date < DEBITO_AUTO_DESDE) return true;
  return t.date > hojeLocal();
}

// ─── PERSISTENCE ──────────────────────────────────────────────────────────────
function load() {
  try {
    const d = JSON.parse(localStorage.getItem('fincasal_v2') || '{}');
    if (d.transactions) S.transactions = d.transactions;
    if (d.accounts)     S.accounts     = d.accounts;
    if (d.chatHistory)  S.chatHistory  = d.chatHistory;
    if (d.budget)       S.budget       = d.budget;
    if (d.catOrcGroup)  S.catOrcGroup  = d.catOrcGroup;
    if (d.debts)        S.debts        = d.debts;
    if (d.investments)  S.investments  = d.investments;
    if (d.deletedIds)   S.deletedIds   = d.deletedIds;
    if (d.loveMessages) S.loveMessages = d.loveMessages;
    if (d.acertos)      S.acertos      = d.acertos;
    if (d.contasFixas)  S.contasFixas  = d.contasFixas;
    if (d.customCats)   S.customCats   = normalizeCustomCats(d.customCats);
    if (d.customBanks)  { S.customBanks = d.customBanks; Object.assign(BANKS, d.customBanks); }
    if (d.settings)     S.settings     = { ...S.settings, ...d.settings };
  } catch(e) {}
}

// Cache offline. Navegador com armazenamento cheio/bloqueado não pode impedir a gravação no Firebase.
function gravarCache() {
  try { localStorage.setItem('fincasal_v2', JSON.stringify(S)); } catch (e) { console.warn('Cache local não gravado:', e && e.name); }
}

// Antes do primeiro snapshot, o que for salvo seria apagado quando os dados chegarem. Então a
// gravação da PESSOA é recusada: o estado volta ao que era e o erro abaixo interrompe quem chamou
// save(), antes de limpar o formulário ou dizer "salvo". As gravações do init() não passam por
// aqui (appIniciado só fica true depois dele).
class ErroNaoSalvo extends Error {}
let appIniciado = false;
let _estadoInicial = null;      // cópia do estado enquanto o Firebase não responde
function marcarAppIniciado() { appIniciado = true; if (!firebaseReady) _estadoInicial = JSON.stringify(S); }
function recusarAntesDeConectar() {
  if (_estadoInicial) S = JSON.parse(_estadoInicial);
  toast('Ainda conectando ao servidor: nada foi salvo. Espere "sincronizado" aparecer e tente de novo.', 6000);
  throw new ErroNaoSalvo('Gravação recusada: Firebase ainda não respondeu');
}
if (typeof window !== 'undefined' && window.addEventListener) {
  window.addEventListener('error', e => { if (e.error instanceof ErroNaoSalvo) e.preventDefault(); });
  window.addEventListener('unhandledrejection', e => { if (e.reason instanceof ErroNaoSalvo) e.preventDefault(); });
}

function save() {
  if (appIniciado && !firebaseReady) recusarAntesDeConectar();
  _estadoInicial = null;
  if (S.customCats && S.customCats.despesa) S.customCats.despesaOrder = Object.keys(S.customCats.despesa);
  gravarCache();
  // Só envia pro Firebase se ele já carregou pelo menos 1x (evita sobrescrever dados reais
  // com defaults). Manda só o que mudou, por item — ver pushToFirebase().
  pushToFirebase();
}

// ─── USD RATE ─────────────────────────────────────────────────────────────────
async function fetchUsdRate() {
  const ONE_HOUR = 60 * 60 * 1000;
  const now = Date.now();
  if (S.settings.usdRate && S.settings.usdRateAt && (now - S.settings.usdRateAt) < ONE_HOUR) return;
  try {
    const r = await fetch('https://open.er-api.com/v6/latest/USD');
    const d = await r.json();
    S.settings.usdRate   = d.rates.BRL;
    S.settings.usdRateAt = now;
    if (firebaseReady) { gravarCache(); pushToFirebase(true); }   // antes disso vale só na memória
  } catch(e) {
    if (!S.settings.usdRate) S.settings.usdRate = 5.7; // fallback
  }
}

function usdToBrl(amount) {
  return amount * (S.settings.usdRate || 5.7);
}
