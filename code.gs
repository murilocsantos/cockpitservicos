// =========================================================================
// CENTRAL DE SERVIÇOS - SÃO PAULO (Web App + status report por e-mail)
//  Página4 (lista de MIT013) --sincronização--> Página6 (base do site)
//  Tipos: PROJETO = Implantação Tradicional | ACT = Serviço Recorrente | BANCO_HORAS
// =========================================================================
var ID_PLANILHA_MATRIZ = "1HGV7n8l8SzaS9ijYVZ4lYwKxZMHZSEet1Dr8qKhycro"; // anterior: 1P1ias41NcOz2PdY8JJDyqzOh_-GT4ztgMlSS4n_kRB8

// Retângulo lido de cada aba [linhas, colunas] (nunca a aba inteira). Se o template crescer, aumente aqui.
var BLOCOS = {
  tap: [40, 10],      // até J
  input: [72, 52],    // até AZ
  pend: [3000, 24],   // até X (só até a última linha preenchida)
  backlog: [104, 30], // Controle de Backlog: ACT 5-104, Banco de Horas 5-64 (até AD)
  horas: [20, 26]     // ACT: "Horas Contrato Previsto vs Realizado" (P11:P13)
};
// API do Sheets: várias MIT013 em paralelo, 2 chamadas por planilha. A cota padrão é 60 leituras/minuto por usuário;
// se passar disso (ou a API não estiver ativada), a leitura volta para o SpreadsheetApp, uma planilha por vez.
var COTA_API_MIN = 55, LOTE_API = 25;
var CACHE_TABELA_SEG = 21600, CACHE_MIT_SEG = 1800;
var TEMPO_MAX_MS = 4.5 * 60 * 1000;         // margem antes do corte de 6 min
var CHAVE_CACHE_TABELA = 'projetos_v3', PREFIXO_CACHE_MIT = 'mit6_';
// Sincronização incremental: relê só MIT013 alteradas no Drive ou sem leitura há MAX_IDADE_HORAS.
var MAX_IDADE_HORAS = 26, GRAVAR_A_CADA = 40, LOTE_DRIVE = 50;
// Intervalo da sincronização automática (o Apps Script aceita 1, 5, 10, 15 ou 30 minutos).
// Depois de mudar, rode instalarSincronizacaoAutomatica() de novo no editor.
var INTERVALO_SYNC_MIN = 30;
var PROP_SYNC_MODO = 'SYNC_MODO', PROP_SYNC_INICIO = 'SYNC_INICIO';
// Muda a cada gravação da Página6: o cache da tabela é por versão (nunca serve dado antigo) e o site recarrega quando ela muda.
var PROP_VERSAO_BASE = 'VERSAO_BASE';
var DIAG_LINHA = 0; // diagnosticar(): 0 = todas as linhas da Página4; n = só a linha n (com células brutas e preview)

// Memória da execução: cada chamada do site é uma execução nova do script. O que a mesma chamada pede várias vezes
// (planilha, abas, listas do cache, tabela de projetos) é aberto/lido uma vez só. Nada daqui passa para outra chamada.
var MEMO_ = { ss: null, abas: {}, cache: {}, versoes: null, tabela: null, trava: 0, tocadas: {} };
function getPlanilhaMatriz() {
  if (MEMO_.ss) return MEMO_.ss;
  try { const ss = SpreadsheetApp.getActiveSpreadsheet(); if (ss) return (MEMO_.ss = ss); } catch (e) {}
  return (MEMO_.ss = SpreadsheetApp.openById(ID_PLANILHA_MATRIZ));
}

function doGet() {
  urlCockpit_(); // guarda o link publicado (/exec) para os convites
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Central de Serviços - São Paulo')
    .setSandboxMode(HtmlService.SandboxMode.IFRAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// =========================================================================
// HELPERS
// =========================================================================
const txt = v => String(v == null ? "" : v).trim();

function colIdx(str) {
  let s = 0;
  for (let i = 0; i < str.length; i++) s = s * 26 + str.charCodeAt(i) - 64;
  return s - 1;
}

function colunaLetra(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function getVal(m, row, col) {
  const r = row - 1, c = colIdx(col);
  return m && r >= 0 && r < m.length && c >= 0 && c < m[r].length ? m[r][c] : "";
}

/**
 * Primeiro valor preenchido numa faixa da linha (ex.: S18:AF18), protege contra mesclagens.
 * Com `valida`, ignora legendas (textos com "|") e exige que o valor passe no validador.
 */
function faixa(m, row, ini, fim, valida) {
  const r = row - 1;
  if (!m || r < 0 || r >= m.length) return "";
  for (let c = colIdx(ini), f = Math.min(colIdx(fim), m[r].length - 1); c <= f; c++) {
    const v = txt(m[r][c]);
    if (v && (!valida || (v.indexOf("|") === -1 && valida(v)))) return v;
  }
  return "";
}

/** Linha cujo rótulo contém `rotulo`: primeiro valor à direita que passe no validador (ignora legendas). */
function buscarPorRotulo(m, rotulo, valida, maxLinhas) {
  if (!m) return "";
  for (let r = 0; r < Math.min(m.length, maxLinhas || 30); r++) {
    const c = m[r].findIndex(v => String(v).toUpperCase().indexOf(rotulo) !== -1);
    if (c === -1) continue;
    const v = m[r].slice(c + 1).map(txt).find(x => x && x.indexOf("|") === -1 && valida(x));
    if (v) return v;
  }
  return "";
}

/** Primeiro valor preenchido (ignora vazio e "-"). */
function primeiroValor() {
  for (let i = 0; i < arguments.length; i++) { const v = txt(arguments[i]); if (v && v !== "-") return v; }
  return "-";
}

/** "valor A" + separador + "valor B" (só se B existir). */
const juntar = (a, b, sep) => txt(a) + (txt(b) && txt(b) !== "-" ? sep + txt(b) : "");

/** Valor de célula utilizável: não vazio, não "-", não erro de fórmula nem "Carregando...". */
function valorUtil(v) {
  const s = txt(v), up = s.toUpperCase();
  return !!s && s !== "-" && s.charAt(0) !== "#" && up.indexOf("LOADING") !== 0 && up.indexOf("CARREGANDO") !== 0;
}

/** Converte "45%", "0,45", "45" ou 0.45 em 45 (inteiro 0-100). */
function parsePct(valor) {
  const bruto = txt(valor);
  if (!bruto || bruto === "-") return 0;
  const n = parseFloat(bruto.replace(/[^\d,.\-]/g, "").replace(",", "."));
  if (isNaN(n)) return 0;
  return bruto.indexOf("%") !== -1 || !(n > 0 && n <= 1.5) ? Math.round(n) : Math.round(n * 100);
}

/** Para a Página6: "45%" ou o texto original se não for número. */
function fmtPct(valor) {
  const bruto = txt(valor);
  if (!bruto || bruto === "-") return "-";
  return isNaN(parseFloat(bruto.replace(/[^\d,.\-]/g, "").replace(",", "."))) ? bruto : parsePct(bruto) + "%";
}

/** "R$ 1.234,50" / "12,5 h" / "1234.5" -> número. */
function parseNumBR(valor) {
  let s = String(valor == null ? "" : valor).replace(/[^\d,.\-]/g, "");
  if (s.indexOf(",") !== -1) s = s.replace(/\./g, "").replace(",", ".");
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/** "dd/mm/aaaa" -> Date (ou null). */
function parseDataBR(valor) {
  const m = String(valor || "").match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (!m) return null;
  const ano = parseInt(m[3], 10), d = new Date(ano < 100 ? ano + 2000 : ano, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
  return isNaN(d.getTime()) ? null : d;
}

function fmtMoedaBR(n) {
  const p = (Math.round((Number(n) || 0) * 100) / 100).toFixed(2).split(".");
  return "R$ " + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ".") + "," + p[1];
}

const fmtHoras = n => (Math.round(n * 10) / 10).toString().replace(".", ",") + " h";

function extrairIDLimpo(texto) {
  if (!texto) return "";
  const m = txt(texto).match(/([a-zA-Z0-9_-]{25,})/);
  return m ? m[1] : txt(texto);
}

function nomeTipo(tipo) {
  return tipo === "ACT" ? "Serviço Recorrente" : tipo === "BANCO_HORAS" ? "Banco de Horas" : "Implantação Tradicional";
}

// =========================================================================
// CACHE (gzip + pedaços de 90KB; o limite por chave é ~100KB)
// =========================================================================
function cachePut_(chave, texto, segundos) {
  try {
    const b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob('').setDataFromString(texto, 'UTF-8')).getBytes());
    const n = Math.ceil(b64.length / 90000), mapa = {};
    if (n > 30) return false;
    for (let i = 0; i < n; i++) mapa[chave + '_' + i] = b64.substring(i * 90000, (i + 1) * 90000);
    mapa[chave + '_n'] = String(n);
    CacheService.getScriptCache().putAll(mapa, segundos);
    return true;
  } catch (e) { return false; }
}

function cacheGet_(chave) {
  const cache = CacheService.getScriptCache(), n = parseInt(cache.get(chave + '_n'), 10);
  if (!n) return null;
  const chaves = Array.from({ length: n }, (x, i) => chave + '_' + i), mapa = cache.getAll(chaves);
  if (chaves.some(k => mapa[k] == null)) return null; // expirou pela metade: refaz
  try {
    const gz = Utilities.newBlob(Utilities.base64Decode(chaves.map(k => mapa[k]).join('')), 'application/x-gzip');
    return Utilities.ungzip(gz).getDataAsString('UTF-8');
  } catch (e) { return null; }
}

function cacheRemove_(chave) {
  delete MEMO_.cache[chave];
  const aba = abaDoCache_(chave);
  if (aba) return novaVersaoAbas_([aba]); // cache por versão da aba: a versão nova já descarta o antigo
  cacheApagar_(chave);
}
function cacheApagar_(chave) {
  const cache = CacheService.getScriptCache(), n = parseInt(cache.get(chave + '_n'), 10);
  if (!n) return;
  try { cache.removeAll([chave + '_n'].concat(Array.from({ length: n }, (x, i) => chave + '_' + i))); } catch (e) {}
}

// ---- Cache por aba. A chave leva a versão da aba; toda trava que mexe na aba grava (flush) e só então muda a versão.
// Assim uma leitura antiga guardada no cache nunca é servida depois de uma gravação (fica numa versão que ninguém mais pede).
var CACHE_POR_ABA_ = null;
function abaDoCache_(chave) {
  if (!CACHE_POR_ABA_) {
    CACHE_POR_ABA_ = {};
    [[CACHE_ACESSOS, ABA_ACESSOS], [CACHE_VINCULOS, ABA_VINCULOS], [CACHE_COMPLEMENTARES, ABA_COMPLEMENTARES], [CACHE_ENCERRAMENTOS, ABA_ENCERRAMENTOS],
     [CACHE_RECURSOS, ABA_RECURSOS], [CACHE_AGENDAS, ABA_AGENDAS], [CACHE_CATALOGO_DOCS, ABA_CATALOGO_DOCS], [CACHE_DOCS_PROJETO, ABA_DOCS_PROJETO],
     [CACHE_PRODUTOS, ABA_PRODUTOS]].forEach(x => { CACHE_POR_ABA_[x[0]] = x[1]; });
  }
  return CACHE_POR_ABA_[chave] || '';
}
const propVersaoAba_ = aba => 'VER_' + String(aba).normalize('NFD').replace(/[^A-Za-z0-9]/g, '');
function versaoAba_(aba) {
  if (!MEMO_.versoes) { try { MEMO_.versoes = PropertiesService.getScriptProperties().getProperties() || {}; } catch (e) { MEMO_.versoes = {}; } }
  return MEMO_.versoes[propVersaoAba_(aba)] || '0';
}
function novaVersaoAbas_(abas) {
  if (!abas.length) return;
  const props = PropertiesService.getScriptProperties(), v = Date.now() + '' + Math.floor(Math.random() * 1000);
  abas.forEach(a => { props.setProperty(propVersaoAba_(a), v); if (MEMO_.versoes) MEMO_.versoes[propVersaoAba_(a)] = v; });
  MEMO_.cache = {};
}

function limparCache() {
  soEditor_();
  abaDoCache_('');
  novaVersaoAbas_(Object.keys(CACHE_POR_ABA_).map(k => CACHE_POR_ABA_[k]));
  marcarNovaVersaoBase_();
  return "Cache da tabela limpo.";
}

/**
 * Versão atual do que a pessoa vê (o site consulta periodicamente para saber se precisa recarregar):
 * muda quando a Página6 é gravada ou quando acessos/vínculos mudam.
 */
function versaoBase() {
  const p = PropertiesService.getScriptProperties();
  return (p.getProperty(PROP_VERSAO_BASE) || '0') + '.' + (p.getProperty(PROP_VERSAO_ACESSOS) || '0');
}

/** Versão só da Página6 (chave do cache da tabela). */
function versaoTabela_() {
  return PropertiesService.getScriptProperties().getProperty(PROP_VERSAO_BASE) || '0';
}

function marcarNovaVersaoBase_() {
  PropertiesService.getScriptProperties().setProperty(PROP_VERSAO_BASE, String(Date.now()));
}

// =========================================================================
// LEITURA DE UMA MIT013
// =========================================================================

/**
 * Localiza as abas pelos nomes numa varredura só (devolve os nomes originais de cada papel).
 * TAP/TAB nunca casa com "TABELA"; INPUT tem preferência sobre STATUS.
 */
function localizarAbas(nomesAbas) {
  const r = { nomes: [], tap: null, input: null, pend: null, backlog: null, horas: null };
  let prioTap = 99, inputPorNome = false;
  nomesAbas.forEach(original => {
    const nome = String(original).toUpperCase().trim();
    r.nomes.push(nome);
    const p = nome === "TAP" || nome === "TAB" ? 1 : /^TA[PB](\s|$|[^A-Z])/.test(nome) ? 2
      : /(^|[^A-Z])TA[PB]([^A-Z]|$)/.test(nome) ? 3 : nome.indexOf("ABERTURA") !== -1 ? 4 : 99;
    if (p < prioTap) { r.tap = original; prioTap = p; }
    if (nome.indexOf("INPUT") !== -1 && !inputPorNome) { r.input = original; inputPorNome = true; }
    else if (!r.input && nome.indexOf("STATUS") !== -1) r.input = original;
    if (!r.pend && nome.indexOf("PEND") !== -1) r.pend = original;
    if (!r.backlog && nome.indexOf("BACKLOG") !== -1) r.backlog = original;
    if (!r.horas && nome.indexOf("HORAS") !== -1 && /REALIZADO|PREVISTO|CONTRATO/.test(nome)) r.horas = original;
  });
  if (!r.input && nomesAbas.length) r.input = nomesAbas[0];
  return r;
}

/** Lê um retângulo fixo: 1 chamada; só consulta o tamanho da aba se passar dos limites dela. */
function lerBloco(aba, linhas, colunas) {
  if (!aba) return null;
  try { return aba.getRange(1, 1, linhas, colunas).getDisplayValues(); } catch (e) {}
  const nL = Math.min(linhas, aba.getMaxRows()), nC = Math.min(colunas, aba.getMaxColumns());
  return nL < 1 || nC < 1 ? null : aba.getRange(1, 1, nL, nC).getDisplayValues();
}

/** Texto dos RÓTULOS de uma área (linhas e colunas 0-based [ini, fim)) em maiúsculas. */
function textoRotulos(m, linhaIni, linhaFim, colIni, colFim) {
  if (!m) return "";
  const partes = [];
  for (let r = linhaIni - 1; r < Math.min(m.length, linhaFim); r++)
    for (let c = colIni; c < Math.min(m[r].length, colFim); c++) if (txt(m[r][c])) partes.push(txt(m[r][c]));
  return " " + partes.join(" | ").toUpperCase() + " ";
}

// Rótulos exclusivos de cada template: [área, regex, tipo, peso, motivo]
var REGRAS_TIPO = [
  ["inp", /PARADA DO BANCO|BANCO DE HORAS/, "bh", 3, "Input 'Banco de Horas'"],
  ["inp", /SALDO DISPON/, "bh", 2, "Input 'Saldo Disponível'"],
  ["inp", /TOTAL UTILIZADO/, "bh", 2, "Input 'Total Utilizado'"],
  ["inp", /PONTO DE FUN|\bUST\b/, "bh", 2, "Input 'Ponto de Função/UST'"],
  ["inp", /CONSULTORIA/, "bh", 1, "Input 'Valor Consultoria'"],
  ["inp", /A CONSUMIR/, "bh", 1, "Input 'Horas a Consumir'"],
  ["inp", /CHURN/, "act", 3, "Input 'Risco de Churn'"],
  ["inp", /RECORRENTE/, "act", 2, "Input 'Valor Recorrente'"],
  ["inp", /% ?PREVISTO/, "act", 2, "Input '% Previsto'"],
  ["inp", /% ?REALIZADO/, "act", 2, "Input '% Realizado'"],
  ["tab", /BANCO DE HORAS/, "bh", 2, "TAB 'Banco de Horas'"],
  ["tab", /P\. ?FUN|PONTO DE FUN/, "bh", 1, "TAB 'Ponto de Função'"],
  ["tab", /RECORRENTE/, "act", 2, "TAB 'Valor Recorrente'"],
  ["bl", /ORDEM (DE )?SERVI/, "bh", 2, "Backlog 'Ordem de Serviço'"],
  ["bl", /FATURADO/, "bh", 1, "Backlog 'Faturado'"],
  ["bl", /\bUST\b|PONTO DE FUN/, "bh", 1, "Backlog 'UST/PF'"],
  ["bl", /DATA PREVISTA/, "act", 1, "Backlog 'Data Prevista'"]
];

/**
 * Banco de Horas x Serviço Recorrente usam as mesmas abas: pontua só os RÓTULOS
 * (Input A:R linhas 1-22, TAB colunas A-B e E-F, cabeçalho do Backlog), nunca os valores.
 */
function pontuarTipoBHxACT(input, tap, backlog, temAbaHoras) {
  const textos = {
    inp: textoRotulos(input, 1, 22, 0, colIdx("S")),
    tab: textoRotulos(tap, 1, 30, 0, 2) + textoRotulos(tap, 1, 30, 4, 6),
    bl: textoRotulos(backlog, 1, 4, 0, 30)
  };
  const pts = { bh: 0, act: 0, motivos: [] };
  REGRAS_TIPO.forEach(r => { if (r[1].test(textos[r[0]])) { pts[r[2]] += r[3]; pts.motivos.push(r[2].toUpperCase() + ":" + r[4]); } });
  if (temAbaHoras) { pts.act += 2; pts.motivos.push("ACT:aba Horas Previsto vs Realizado"); }
  return pts;
}

/** Família ACT / Banco de Horas: aba TAB, Controle de Backlog, aba de horas ou valor em R$ no S16. */
function ehFamiliaACT(nomes, input, temAbaHoras) {
  if (temAbaHoras || nomes.some(n => /(^|[^A-Z])TAB([^A-Z]|$)/.test(n) || n.indexOf("BACKLOG") !== -1)) return true;
  const s16 = String(getVal(input, 16, "S")), n = parseFloat(s16.replace(/[^\d,.\-]/g, "").replace(",", "."));
  return s16.indexOf("R$") !== -1 || (!isNaN(n) && s16.indexOf("%") === -1 && n > 100);
}

/** 1 = PROJETO, 2 = ACT, 3 = BANCO_HORAS (empate na pontuação = ACT). */
function identificarTipo(nomes, input, tap, backlog, temAbaHoras) {
  if (!ehFamiliaACT(nomes, input, temAbaHoras)) return 1;
  const pts = pontuarTipoBHxACT(input, tap, backlog, temAbaHoras);
  return pts.bh > pts.act ? 3 : 2;
}

/**
 * Monta a MIT013 a partir dos blocos: `ler(papel)` devolve a matriz da aba (tap, input, pend, backlog, horas) ou null.
 * Backlog/Horas só na família ACT; Pendências (MIT006) na Implantação Tradicional ou quando não há backlog.
 */
function montarMIT_(nomes, temAbaHoras, ler) {
  const tap = ler('tap'), input = ler('input'), familiaACT = ehFamiliaACT(nomes, input, temAbaHoras);
  const backlog = familiaACT ? ler('backlog') : null, horas = familiaACT ? ler('horas') : null;
  const tipo = familiaACT ? identificarTipo(nomes, input, tap, backlog, temAbaHoras) : 1;
  let pend = tipo === 1 || !backlog ? ler('pend') : null;
  if (pend && pend.length < 2) pend = null;
  return { tipo: tipo, tap: tap, input: input, pend: pend, backlog: backlog, horas: horas };
}

/** Leitura pelo SpreadsheetApp (reserva da API): abre a MIT013 e lê só as abas que o tipo usa. */
function lerMIT013_(idMIT, ssAberta) {
  const abas = (ssAberta || SpreadsheetApp.openById(idMIT)).getSheets(), nomes = abas.map(a => a.getName()), refs = localizarAbas(nomes);
  return montarMIT_(refs.nomes, !!refs.horas, papel => {
    const aba = refs[papel] === null ? null : abas[nomes.indexOf(refs[papel])];
    if (papel !== 'pend') return lerBloco(aba, BLOCOS[papel][0], BLOCOS[papel][1]);
    const ultima = aba ? Math.min(aba.getLastRow(), BLOCOS.pend[0]) : 0;
    return ultima > 1 ? lerBloco(aba, ultima, BLOCOS.pend[1]) : null;
  });
}

var usoApi_ = []; // horário de cada chamada à API do Sheets nesta execução (controle da cota por minuto)

/**
 * Lê várias MIT013 pela API do Sheets em paralelo: 1 chamada com os nomes das abas e 1 batchGet com todos os blocos.
 * Devolve { id: mit } só das que deram certo; as demais devem ser lidas por lerMIT013.
 */
function lerMITsApi_(ids) {
  const res = {}, agora = Date.now();
  ids = ids.filter((id, i) => id && ids.indexOf(id) === i);
  usoApi_ = usoApi_.filter(t => agora - t < 60000);
  if (!ids.length || usoApi_.length + ids.length * 2 > COTA_API_MIN) return res;
  ids.forEach(() => usoApi_.push(agora, agora));
  try {
    const API = 'https://sheets.googleapis.com/v4/spreadsheets/', token = ScriptApp.getOAuthToken();
    const buscar = urls => UrlFetchApp.fetchAll(urls.map(url => ({ url: url, headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true })))
      .map((r, i) => {
        if (r.getResponseCode() === 200) return JSON.parse(r.getContentText());
        console.log("API do Sheets respondeu " + r.getResponseCode() + " (" + urls[i].split('/spreadsheets/')[1].split(/[/?]/)[0] + "): " + r.getContentText().slice(0, 200));
        return null;
      });
    const planos = buscar(ids.map(id => API + id + '?fields=sheets.properties.title')).map((meta, i) => {
      if (!meta || !meta.sheets) return null;
      const refs = localizarAbas(meta.sheets.map(s => s.properties.title));
      return { id: ids[i], refs: refs, papeis: Object.keys(BLOCOS).filter(p => refs[p] !== null) };
    }).filter(Boolean);
    const intervalo = (nome, papel) => encodeURIComponent("'" + nome.replace(/'/g, "''") + "'!A1:" + colunaLetra(BLOCOS[papel][1]) + BLOCOS[papel][0]);
    buscar(planos.map(p => API + p.id + '/values:batchGet?valueRenderOption=FORMATTED_VALUE&' + p.papeis.map(papel => 'ranges=' + intervalo(p.refs[papel], papel)).join('&')))
      .forEach((dados, i) => {
        if (!dados || !dados.valueRanges) return;
        const p = planos[i], blocos = {};
        p.papeis.forEach((papel, k) => { blocos[papel] = (dados.valueRanges[k] || {}).values || []; });
        res[p.id] = montarMIT_(p.refs.nomes, !!p.refs.horas, papel => blocos[papel] || null);
      });
  } catch (e) {
    console.log("API do Sheets indisponível, lendo pelo SpreadsheetApp: " + e.message);
  }
  return res;
}

/** Uma MIT013 reaproveitando leitura recente (pré-visualizar + enviar): API primeiro, SpreadsheetApp de reserva. */
function lerMIT013Cache_(idMIT) {
  const chave = PREFIXO_CACHE_MIT + idMIT, bruto = cacheGet_(chave);
  if (bruto) try { return JSON.parse(bruto); } catch (e) {}
  const dados = lerMITsApi_([idMIT])[idMIT] || lerMIT013_(idMIT);
  cachePut_(chave, JSON.stringify(dados), CACHE_MIT_SEG);
  return dados;
}

// =========================================================================
// CAMPOS DA MIT013
// =========================================================================
const ehRotuloCodigoCliente = s => { const up = String(s || "").toUpperCase(); return /C[ÓO]D/.test(up) && up.indexOf("CLIENTE") !== -1; };

/** Código do cliente na TAP/TAB: C26:F26, depois B26, depois o valor à direita do rótulo "Código ... Cliente". */
function lerCodigoCliente(tap) {
  if (!tap) return "-";
  const ok = v => valorUtil(v) && !ehRotuloCodigoCliente(v);
  const oficial = ["C", "D", "E", "F", "B"].map(c => getVal(tap, 26, c)).find(ok);
  if (oficial) return txt(oficial);
  for (const linha of tap) {
    const k = linha.findIndex(ehRotuloCodigoCliente);
    const v = k === -1 ? null : linha.slice(k + 1).find(ok);
    if (v) return txt(v);
  }
  return "-";
}

/** Horas ("1.234,5", "120 h", "120:30"): dígitos e no máximo a letra h. */
const ehHoras = v => /\d/.test(v) && !/[A-GI-Za-gi-z]/.test(v);
const ehPercentual = v => /\d/.test(v) && !/[A-Za-z]/.test(v);

/** ACT - aba de horas: P11 realizado, P12 planejado, P13 baseline contratado (rótulo como reserva). */
function lerHorasACT(bloco) {
  const pega = (linha, rotulo) => {
    const v = bloco ? faixa(bloco, linha, "P", "T", ehHoras) || buscarPorRotulo(bloco, rotulo, ehHoras, BLOCOS.horas[0]) : "";
    return valorUtil(v) ? v : "-";
  };
  return { encontrado: !!bloco, realizado: pega(11, "TRABALHO REALIZADO"), planejado: pega(12, "TRABALHO PLANEJADO"), contratado: pega(13, "BASELINE") };
}

/** Pendências abertas e críticas (MIT006). */
function contarPendencias(pend) {
  const res = { abertas: 0, criticas: 0, detalhes: [] };
  if (!pend || pend.length < 2) return res;
  let idxID = 0, idxCrit = 7, idxStatus = 15, inicio = 1;
  for (let p = 0; p < Math.min(pend.length, 15); p++) {
    const linha = pend[p].join(" ").toUpperCase();
    if (linha.indexOf("ID") === -1 || linha.indexOf("STATUS") === -1) continue;
    pend[p].forEach((h, c) => {
      const nome = txt(h).toUpperCase();
      if (nome === "ID") idxID = c;
      if (nome.indexOf("CRITICIDADE") !== -1) idxCrit = c;
      if (nome === "STATUS") idxStatus = c;
    });
    inicio = p + 1;
    break;
  }
  for (let r = inicio; r < pend.length; r++) {
    const id = txt(pend[r][idxID]), crit = txt(pend[r][idxCrit]).toLowerCase(), status = txt(pend[r][idxStatus]).toLowerCase();
    if (!id || id.toUpperCase() === "ID" || id === "-" || (!status && !crit) || /conclu|finaliz/.test(status)) continue;
    res.abertas++;
    if (crit === "alta" || /crític|critic/.test(crit)) { res.criticas++; res.detalhes.push('ID: ' + id + ' | Status: ' + status); }
  }
  return res;
}

// =========================================================================
// SEMÁFOROS
// =========================================================================
var EMOJIS_STATUS = ["🟢", "🟡", "🔴", "🔵", "⚪", "⚫", "🟠"];
var PALAVRAS_SEMAFORO = /PRAZO|ATRASAD|ATEN[CÇ][AÃ]O|PARADO|CONSOLIDADO|F[AÁ]BRICA|NOVO|SEM ATUALIZ|BAIXO|M[EÉ]DIO|ALTO|CONTROLAD|CR[IÍ]TIC/;

const ehValorSemaforo = v => v.length <= 40 && (EMOJIS_STATUS.some(e => v.indexOf(e) !== -1) || PALAVRAS_SEMAFORO.test(v.toUpperCase()) || classificarSemaforo(v) !== null);

/** Último recurso: primeiro texto curto da faixa que não seja legenda nem rótulo. */
const textoFaixa = (m, row, ini, fim) => faixa(m, row, ini, fim, v => v.length <= 40 && !/SEM[ÁA]FORO|STATUS DO/.test(v.toUpperCase()));

/** Legendas das MIT013: emoji -> { rotulo, cor, termo (reconhece o texto sem emoji) }. A ordem importa. */
function legenda(itens) {
  const o = {};
  itens.forEach(i => { o[i[0]] = { emoji: i[0], rotulo: i[1], cor: i[2], termo: i[3] }; });
  return o;
}
var NOVO = ["⚪", "NOVO OU SEM ATUALIZAÇÃO", "cinza", /NOVO|SEM ATUALIZ/];
var CONSOLIDADO = ["🔵", "CONSOLIDADO EM OUTRA MIT013", "azul", /CONSOLIDADO/];
var LEGENDA_CHURN = legenda([["🟢", "BAIXO", "verde", /BAIXO/], ["🟡", "MÉDIO", "amarelo", /M[EÉ]DIO/], ["🔴", "ALTO", "vermelho", /\bALTO\b/], NOVO]);
var LEGENDA_PROGRESSO = legenda([["🟢", "NO PRAZO", "verde", /PRAZO/], ["🟡", "PONTO DE ATENÇÃO", "amarelo", /ATEN[CÇ][AÃ]O/],
  ["🔴", "ATRASADO", "vermelho", /ATRASAD/], CONSOLIDADO, NOVO]);
var LEGENDA_STATUS_PROJETO = legenda([["🟢", "NO PRAZO", "verde", /PRAZO/], ["🟡", "EM ATENÇÃO", "amarelo", /ATEN[CÇ][AÃ]O/],
  ["🔴", "ATRASADO", "vermelho", /ATRASAD/], ["🟠", "PARADO", "laranja", /PARADO/], CONSOLIDADO, ["⚫", "FÁBRICA", "preto", /F[AÁ]BRICA/], NOVO]);

function aplicarLegenda(valor, leg) {
  const s = txt(valor), up = s.toUpperCase(), itens = Object.keys(leg).map(k => leg[k]);
  return itens.find(i => s.indexOf(i.emoji) !== -1) || itens.find(i => i.termo.test(up)) || null;
}

/** Texto para a Página6 / site. Ex.: "🟢 Baixo". */
function textoSemaforoACT(valor, leg) {
  const item = aplicarLegenda(valor, leg);
  return item ? item.emoji + " " + item.rotulo.charAt(0) + item.rotulo.slice(1).toLowerCase() : txt(valor) || "-";
}

// Riscos da Implantação Tradicional: [regex, emoji, rótulo, cor]
var REGRAS_STATUS = [
  [/PRAZO/, "🟢", "No Prazo", "verde"], [/ATRASADO/, "🔴", "Atrasado", "vermelho"], [/ATENÇÃO|ATENCAO/, "🟡", "Em Atenção", "amarelo"],
  [/PARADO/, "🟠", "Parado", "laranja"], [/CONSOLIDADO/, "🔵", "Consolidado", "azul"], [/FÁBRICA|FABRICA/, "⚫", "Fábrica", "fabrica"]
];
// Coluna C dos riscos do ACT / Banco de Horas
var REGRAS_RISCO_ACT = [[/CONTROLADO/, "🟢", "Controlado"], [/CRÍTICO|CRITICO/, "🔴", "Crítico"], [/ATENÇÃO|ATENCAO/, "🟡", "Atenção"]];

const regraStatus = (valor, regras) => { const s = txt(valor), up = s.toUpperCase(); return regras.find(r => r[0].test(up) || s.indexOf(r[1]) !== -1) || null; };

function traduzirStatusRisco(valor) {
  const r = regraStatus(valor, REGRAS_STATUS);
  return r ? r[2] : txt(valor).replace(/([✀-➿]|[-]|\uD83C[\uDC00-\uDFFF]|\uD83D[\uDC00-\uDFFF]|[‑-⛿]|\uD83E[\uDD10-\uDDFF])/g, '').trim() || "-";
}

function traduzirStatusRiscoACT(valor) {
  const r = regraStatus(valor, REGRAS_RISCO_ACT);
  return r ? r[2] : traduzirStatusRisco(valor);
}

/** Controlado/Crítico, Baixo/Médio/Alto, Verde/Amarelo/Vermelho, 🟩🟨🟥 -> cor (ou null). */
function classificarSemaforo(valor) {
  const s = txt(valor), up = s.toUpperCase();
  if (!s) return null;
  if (/CONTROLAD|\bBAIXO\b|\bVERDE\b|\bOK\b|NORMAL|EM DIA|ADIANTADO/.test(up) || /🟩|✅/.test(s)) return 'verde';
  if (/CR[IÍ]TIC|\bALTO\b|\bALTA\b|VERMELH/.test(up) || /🟥|❌/.test(s)) return 'vermelho';
  if (/M[EÉ]DI[OA]|AMAREL|ALERTA/.test(up) || /🟨|⚠/.test(s)) return 'amarelo';
  return null;
}

// Cores dos badges do e-mail: [fundo, texto, borda, bolinha]
var CORES_BADGE = {
  verde: ['#ecfdf5', '#065f46', '#a7f3d0', '#10b981'], amarelo: ['#fefce8', '#854d0e', '#fef08a', '#eab308'],
  vermelho: ['#fef2f2', '#991b1b', '#fecaca', '#ef4444'], azul: ['#eff6ff', '#1e40af', '#bfdbfe', '#3b82f6'],
  cinza: ['#f8fafc', '#475569', '#cbd5e1', '#94a3b8'], laranja: ['#fff7ed', '#9a3412', '#fed7aa', '#f97316'],
  preto: ['#f8fafc', '#0f172a', '#cbd5e1', '#1e293b'], fabrica: ['#f8fafc', '#002233', '#cbd5e1', '#002233'],
  neutro: ['#f1f5f9', '#64748b', '#cbd5e1', '#94a3b8']
};

function badge(cor, texto) {
  const e = CORES_BADGE[cor];
  return `<span style="background-color: ${e[0]}; color: ${e[1]}; border: 1px solid ${e[2]}; padding: 4px 10px; border-radius: 4px; font-size: 11px; font-weight: bold;">` +
    `<span style="color:${e[3]}; font-size: 14px;">●</span>&nbsp;${texto}</span>`;
}

function htmlSemaforo(valor) {
  const s = txt(valor), r = regraStatus(s, REGRAS_STATUS);
  if (r) return badge(r[3], r[2].toUpperCase());
  const cor = classificarSemaforo(s);
  if (!cor) return badge('neutro', s ? 'NÃO RECONHECIDO: ' + s : 'NÃO INFORMADO');
  const rotulo = s.replace(/[^A-Za-z0-9À-ÿ %\/\-]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
  return badge(cor, rotulo || { verde: 'CONTROLADO', amarelo: 'ATENÇÃO', vermelho: 'CRÍTICO' }[cor]);
}

function htmlSemaforoLegenda(valor, leg) {
  const item = aplicarLegenda(valor, leg);
  return item ? badge(item.cor, item.rotulo) : htmlSemaforo(valor);
}

// =========================================================================
// CONTROLE DE BACKLOG (colunas por template)
// =========================================================================
var LAYOUT_BACKLOG_ACT = {
  ultimaLinha: 104, area: "E", categoria: "F", descricao: "G", respCliente: "H", respTotvs: "I",
  prioridade: "J", esforco: "K", dataPrevista: "L", dataConclusao: "M", evolucao: "O", saldo: "P", etapa: "Q"
};
// Banco de Horas não tem "Data Prevista": atraso não é calculado.
var LAYOUT_BACKLOG_BH = {
  ultimaLinha: 64, area: "E", categoria: "F", descricao: "G", tipoItem: "H", respCliente: "J", respTotvs: "K",
  prioridade: "L", numeroOS: "O", esforco: "P", esforcoUst: "Q", sprint: "R", dataConclusao: "T",
  evolucao: "V", saldo: "W", saldoUst: "X", etapa: "Y", faturado: "AA", valorTotal: "AD"
};

function analisarBacklog(matriz, layout) {
  const L = layout || LAYOUT_BACKLOG_ACT;
  const res = {
    encontrado: !!matriz, total: 0, abertos: 0, concluidos: 0, atrasados: 0, prioridadeAlta: 0, horasPrevistas: 0, saldoHoras: 0,
    itensAbertos: [], temDataPrevista: !!L.dataPrevista, ustPrevisto: 0, saldoUst: 0, valorTotal: 0, faturados: 0
  };
  if (!matriz) return res;
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);

  for (let r = 5; r <= Math.min(matriz.length, L.ultimaLinha); r++) {
    const cel = campo => L[campo] ? txt(getVal(matriz, r, L[campo])) : "";
    const descricao = cel("descricao");
    if (!descricao || descricao.toUpperCase().indexOf("DESCRIÇÃO") === 0) continue;
    const etapa = cel("etapa"), etapaUp = etapa.toUpperCase(), pct = parsePct(cel("evolucao")), conclusao = cel("dataConclusao");

    res.total++;
    res.horasPrevistas += parseNumBR(cel("esforco"));
    res.saldoHoras += parseNumBR(cel("saldo"));
    res.ustPrevisto += parseNumBR(cel("esforcoUst"));
    res.saldoUst += parseNumBR(cel("saldoUst"));
    res.valorTotal += parseNumBR(cel("valorTotal"));
    if (/^S(IM)?$/i.test(cel("faturado"))) res.faturados++;

    if (etapaUp.indexOf("CANCEL") !== -1) continue;
    if ((conclusao && conclusao !== "-") || pct >= 100 || /CONCLU|FINALIZ|ENTREGUE/.test(etapaUp)) { res.concluidos++; continue; }

    res.abertos++;
    const prioridade = cel("prioridade"), alta = /ALTA|CRÍT|CRIT|URGENTE/.test(prioridade.toUpperCase());
    const dataPrevista = cel("dataPrevista"), dtPrev = parseDataBR(dataPrevista), atrasado = !!(dtPrev && dtPrev.getTime() < hoje.getTime());
    if (alta) res.prioridadeAlta++;
    if (atrasado) res.atrasados++;
    res.itensAbertos.push({
      descricao: descricao, area: cel("area"), categoria: cel("categoria"), tipoItem: cel("tipoItem"),
      respCliente: cel("respCliente"), respTotvs: cel("respTotvs"), prioridade: prioridade || "-", esforco: cel("esforco"),
      numeroOS: cel("numeroOS"), sprint: cel("sprint"), dataPrevista: dataPrevista || "-", evolucao: pct + "%",
      saldo: cel("saldo"), etapa: etapa || "-", atrasado: atrasado, alta: alta,
      _ordem: dtPrev ? dtPrev.getTime() : (alta ? 0 : Number.MAX_SAFE_INTEGER)
    });
  }
  // Atrasados primeiro, depois pela data prevista mais próxima.
  res.itensAbertos.sort((a, b) => a.atrasado !== b.atrasado ? (a.atrasado ? -1 : 1) : a._ordem - b._ordem);
  res.itensAbertos.forEach(it => delete it._ordem);
  return res;
}

// =========================================================================
// EXTRAÇÃO DOS CAMPOS (usada pela sincronização E pelo e-mail)
// Devolve um objeto com as chaves de COLUNAS; campos com "_" são só para o e-mail.
// =========================================================================
function extrairCampos_(mit) {
  const tap = mit.tap, input = mit.input;
  const T = (linha, col) => tap ? txt(getVal(tap, linha, col)) : "-";
  const c = { tipo: ["", "PROJETO", "ACT", "BANCO_HORAS"][mit.tipo], codigoCliente: lerCodigoCliente(tap) };

  if (mit.tipo === 1) {
    const sem = {
      realizado: faixa(input, 27, "S", "U", ehValorSemaforo) || buscarPorRotulo(input, "SEMÁFORO REALIZADO", ehValorSemaforo, 40) || textoFaixa(input, 27, "S", "U"),
      planejado: faixa(input, 28, "S", "U", ehValorSemaforo) || buscarPorRotulo(input, "SEMÁFORO PLANEJADO", ehValorSemaforo, 40) || textoFaixa(input, 28, "S", "U")
    };
    Object.assign(c, {
      // Só o C6: o 2º código (D6) não é mais lido. Contrato a mais vira "projeto complementar" no cadastro.
      contrato: T(6, "C"),
      cliente: T(7, "C"), descricao: T(8, "C"), valor: T(9, "C"), gpp: T(5, "G"), cpgp: T(6, "G"),
      dataAtualizacao: txt(getVal(input, 11, "S")), dataGoLive: txt(getVal(input, 25, "V")),
      realizado: fmtPct(getVal(input, 16, "S")), planejado: fmtPct(getVal(input, 17, "S")),
      riscoAd: getVal(input, 29, "S"), riscoInt: getVal(input, 30, "S"), riscoEsc: getVal(input, 31, "S"), riscoFin: getVal(input, 32, "S"),
      semaforoRealizado: textoSemaforoACT(sem.realizado, LEGENDA_STATUS_PROJETO),
      semaforoPlanejado: textoSemaforoACT(sem.planejado, LEGENDA_STATUS_PROJETO)
    });

  } else if (mit.tipo === 3) {
    // Aba "Status Report Executivo - Input" + TAB
    const S = (linha, fim) => primeiroValor(faixa(input, linha, "S", fim || "AF"));
    const parada = primeiroValor(faixa(input, 11, "S", "BA"), faixa(input, 12, "S", "BA"));
    const total = S(15), utilizado = S(18), pct = parseNumBR(total) > 0 ? Math.round(parseNumBR(utilizado) / parseNumBR(total) * 100) : null;
    const bl = analisarBacklog(mit.backlog, LAYOUT_BACKLOG_BH);
    Object.assign(c, {
      codigoPsa: primeiroValor(faixa(tap, 7, "C", "D")),
      cliente: primeiroValor(faixa(tap, 8, "C", "D"), S(6)), contrato: primeiroValor(faixa(tap, 9, "C", "D")), descricao: S(6),
      valor: primeiroValor(getVal(tap, 10, "C"), total), gpp: primeiroValor(getVal(tap, 6, "G")),
      cpgp: primeiroValor(getVal(tap, 7, "G"), S(8)), dataAtualizacao: S(10, "BA"),
      dataInicio: primeiroValor(faixa(input, 7, "S", "X"), getVal(tap, 15, "C")), dataFim: primeiroValor(faixa(input, 7, "Y", "AF"), getVal(tap, 16, "C")),
      duracao: primeiroValor(getVal(tap, 17, "C")), duracaoEncerrar: primeiroValor(getVal(tap, 18, "C")), dataBook: primeiroValor(getVal(tap, 6, "C")),
      horasTotais: S(20), realizado: pct === null ? "-" : pct + "%",
      riscoInt: textoSemaforoACT(faixa(input, 14, "S", "W", ehValorSemaforo) || buscarPorRotulo(input, "STATUS DO PROGRESSO", ehValorSemaforo) || textoFaixa(input, 14, "S", "W"), LEGENDA_PROGRESSO),
      // Com data = banco parado; sem data (ou "🔺Sem Data...") = em andamento.
      bhDataParada: parseDataBR(parada) ? parada : "-", bhConsultoria: S(16), bhSaldo: S(17), bhUtilizado: utilizado,
      bhValorPfUst: S(19), bhTotalContrato: total, bhNomeInput: S(6),
      backlogAberto: bl.encontrado ? bl.abertos : "-", backlogAtrasado: bl.encontrado ? bl.prioridadeAlta : "-", // 2º número = prioridade alta
      _backlog: bl, _pctBH: pct
    });

  } else {
    const hrs = lerHorasACT(mit.horas), bl = analisarBacklog(mit.backlog);
    const semaforo = (linha, rotulo) => faixa(input, linha, "S", "W", ehValorSemaforo) || buscarPorRotulo(input, rotulo, ehValorSemaforo) || textoFaixa(input, linha, "S", "W");
    const pct = (linha, rotulo) => faixa(input, linha, "S", "AF", ehPercentual) || buscarPorRotulo(input, rotulo, ehPercentual);
    Object.assign(c, {
      codigoPsa: T(7, "C"), gpp: T(6, "G"), cpgp: T(7, "G"),
      contrato: tap ? juntar(getVal(tap, 9, "C"), getVal(tap, 9, "D"), " / ") : "-",
      cliente: tap ? juntar(getVal(tap, 8, "C"), getVal(tap, 8, "D"), " ") : "-",
      descricao: txt(getVal(input, 6, "S")),
      valor: primeiroValor(faixa(tap, 10, "C", "F")), valorRecorrente: primeiroValor(faixa(tap, 11, "C", "F")),
      dataAtualizacao: primeiroValor(faixa(input, 10, "S", "BA")),
      dataInicio: primeiroValor(faixa(input, 7, "S", "X"), getVal(tap, 16, "C")), dataFim: primeiroValor(faixa(input, 7, "Y", "AF"), getVal(tap, 17, "C")),
      duracao: primeiroValor(getVal(tap, 18, "C")), duracaoEncerrar: primeiroValor(getVal(tap, 19, "C")), dataBook: primeiroValor(getVal(tap, 6, "C")),
      horasTotais: hrs.encontrado ? hrs.contratado : primeiroValor(faixa(input, 20, "S", "AF")),
      horasRealizadas: hrs.realizado, horasPlanejadas: hrs.planejado,
      riscoAd: textoSemaforoACT(semaforo(14, "RISCO DE CHURN"), LEGENDA_CHURN),
      riscoInt: textoSemaforoACT(semaforo(15, "STATUS DO PROGRESSO"), LEGENDA_PROGRESSO),
      realizado: fmtPct(pct(19, "% REALIZADO")), planejado: fmtPct(pct(18, "% PREVISTO")),
      backlogAberto: bl.encontrado ? bl.abertos : "-", backlogAtrasado: bl.encontrado ? bl.atrasados : "-",
      _backlog: bl
    });
  }

  const pend = contarPendencias(mit.pend);
  return Object.assign(c, { pendenciasAbertas: pend.abertas, pendenciasCriticas: pend.criticas, _pend: pend });
}

// =========================================================================
// PÁGINA6: colunas [cabeçalho, chave do site]. Chaves com "_" controlam a sincronização.
// =========================================================================
var COLUNAS = [
  ["MIT013", "mit013"], ["DRIVE", "drive"], ["EMAIL", "email"], ["PAINEL PENDÊNCIAS", "painel"], ["TIPO", "tipo"],
  ["CÓDIGO CLIENTE", "codigoCliente"], ["CLIENTE", "cliente"], ["CONTRATO", "contrato"], ["DESCRIÇÃO CONTRATO PSA", "descricao"],
  ["VALOR", "valor"], ["GPP", "gpp"], ["CP/GP", "cpgp"], ["DATA ATUALIZAÇÃO", "dataAtualizacao"], ["DATA GO LIVE", "dataGoLive"],
  ["REALIZADO %", "realizado"], ["PLANEJADO %", "planejado"],
  ["RISCO ADERÊNCIA", "riscoAd"], ["RISCO INTEGRAÇÃO", "riscoInt"], ["RISCO ESCOPO", "riscoEsc"], ["RISCO FINANCEIRO", "riscoFin"],
  ["PENDÊNCIAS ABERTAS", "pendenciasAbertas"], ["PENDÊNCIAS CRÍTICAS", "pendenciasCriticas"],
  ["CÓDIGO PSA", "codigoPsa"], ["DATA INÍCIO", "dataInicio"], ["DATA FIM", "dataFim"], ["HORAS TOTAIS", "horasTotais"],
  ["VALOR RECORRENTE", "valorRecorrente"], ["DURAÇÃO CONTRATUAL", "duracao"], ["DURAÇÃO PARA ENCERRAR", "duracaoEncerrar"],
  ["BACKLOG ABERTO", "backlogAberto"], ["BACKLOG ATRASADO", "backlogAtrasado"], ["DATA CRIAÇÃO BOOK", "dataBook"],
  ["HORAS REALIZADAS", "horasRealizadas"], ["HORAS PLANEJADAS", "horasPlanejadas"],
  ["SEMÁFORO REALIZADO", "semaforoRealizado"], ["SEMÁFORO PLANEJADO", "semaforoPlanejado"],
  ["BH DATA PARADA", "bhDataParada"], ["BH VALOR CONSULTORIA", "bhConsultoria"], ["BH SALDO DISPONÍVEL", "bhSaldo"],
  ["BH TOTAL UTILIZADO", "bhUtilizado"], ["BH VALOR PF/UST", "bhValorPfUst"], ["BH TOTAL CONTRATO", "bhTotalContrato"], ["BH NOME INPUT", "bhNomeInput"],
  ["SYNC ID", "_id"], ["SYNC MODIFICADO", "_mod"], ["SYNC LIDO EM", "_lido"]
];
var CABECALHO_P6 = COLUNAS.map(c => c[0]);
var COL_SYNC_ID = CABECALHO_P6.length - 3, COL_SYNC_MOD = CABECALHO_P6.length - 2, COL_SYNC_LIDO = CABECALHO_P6.length - 1;

/** Linha da Página6 a partir dos campos (vazio = "-"). */
function linhaPagina6_(campos, e) {
  const v = Object.assign({}, campos, { mit013: e.link, drive: e.drive, email: e.email, painel: e.painel || "", _id: e.id });
  return COLUNAS.map(c => v[c[1]] != null ? v[c[1]] : (c[1].charAt(0) === "_" ? "" : "-"));
}

// =========================================================================
// TABELA DO SITE (lê a Página6, com cache)
// =========================================================================
function lerProjetosDaPlanilha_() {
  const aba = getPlanilhaMatriz().getSheetByName('Página6');
  if (!aba || aba.getLastRow() <= 1 || aba.getLastColumn() < 1) return [];
  const dados = aba.getRange(1, 1, aba.getLastRow(), aba.getLastColumn()).getDisplayValues();
  const cab = dados[0].map(h => txt(h).toUpperCase()), idx = CABECALHO_P6.map(h => cab.indexOf(h));
  if (idx[0] === -1) return [];
  const lista = [];
  for (let i = 1; i < dados.length; i++) {
    if (!txt(dados[i][idx[0]])) continue;
    const p = { linha: i + 1 };
    COLUNAS.forEach((c, k) => { if (c[1].charAt(0) !== "_") p[c[1]] = idx[k] > -1 ? txt(dados[i][idx[k]]) : ""; });
    p.tipo = p.tipo || 'PROJETO';
    lista.push(p);
  }
  return lista;
}

/**
 * Página6 inteira no formato { versao, campos, linhas } (sem repetir o nome dos campos em cada projeto).
 * A chave do cache inclui a versão da base: depois de qualquer gravação na Página6 a próxima leitura já é nova.
 * Uso interno: o site recebe só os projetos liberados para a pessoa (getProjetosCompacto).
 */
function tabelaCompacta_() {
  const versao = versaoTabela_();
  if (MEMO_.tabela && MEMO_.tabela.versao === versao) return MEMO_.tabela;
  const chave = CHAVE_CACHE_TABELA + '_' + versao, cacheado = cacheGet_(chave);
  if (cacheado) try { return (MEMO_.tabela = JSON.parse(cacheado)); } catch (e) {}
  const projetos = lerProjetosDaPlanilha_(), campos = projetos.length ? Object.keys(projetos[0]) : [];
  const compacto = { versao: versao, campos: campos, linhas: projetos.map(p => campos.map(c => p[c])) };
  if (projetos.length) { cachePut_(chave, JSON.stringify(compacto), CACHE_TABELA_SEG); MEMO_.tabela = compacto; } // lista vazia não vai para o cache
  return compacto;
}

/** Chamado pelo site: só os projetos que a pessoa pode ver (admin vê todos). Campo extra "meu" = vínculo direto. */
function getProjetosCompacto() {
  const u = exigirUsuario_(), c = tabelaCompacta_(), iMit = c.campos.indexOf('mit013');
  const vis = projetosVisiveis_(u), meus = vinculosDe_(u.email), enc = encerramentosRapido_(), iFim = c.campos.indexOf('dataFim');
  // encerramento: 'ENCERRADO' | 'ANDAMENTO' | '' (só vale enquanto a data fim da MIT013 for a mesma da decisão)
  const situacao = l => { const e = enc[extrairIDLimpo(l[iMit])]; return e && iFim > -1 && e.dataFim === txt(l[iFim]) ? e.situacao : ''; };
  const linhas = (c.linhas || []).filter(l => !vis || vis[extrairIDLimpo(l[iMit])])
    .map(l => l.concat([!!meus[extrairIDLimpo(l[iMit])], situacao(l)]));
  return { versao: versaoBase(), campos: c.campos.length ? c.campos.concat(['meu', 'encerramento']) : [], linhas: linhas };
}

function getProjetos_() {
  const c = tabelaCompacta_();
  return (c.linhas || []).map(l => { const p = {}; c.campos.forEach((k, i) => p[k] = l[i]); return p; });
}

/**
 * Aceita { id, linha } vindo do site (ou só o número da linha).
 * Com id procura pela planilha: as linhas podem mudar numa sincronização e o e-mail nunca pode ir para o projeto errado.
 */
function getProjetoPorLinha_(ref) {
  const lista = getProjetos_(), id = ref && typeof ref === 'object' ? txt(ref.id) : '';
  if (id) return lista.find(p => extrairIDLimpo(p.mit013) === id) || null;
  const linha = Number(ref && typeof ref === 'object' ? ref.linha : ref);
  return lista.find(p => p.linha === linha) || null;
}

// =========================================================================
// SINCRONIZAÇÃO INCREMENTAL
//  - A Página6 nunca é apagada: linhas antigas são reaproveitadas pelo ID da planilha.
//  - Consulta em paralelo a data de modificação no Drive e só abre as MIT013 alteradas
//    (ou sem leitura há MAX_IDADE_HORAS). A completa relê tudo.
//  - Grava a cada GRAVAR_A_CADA leituras, agenda a continuação se o tempo acabar
//    e usa LockService para nunca rodar duas ao mesmo tempo.
// Uso: sincronizarProjetos() (botão do site) | sincronizarTudo() (editor)
//      instalarSincronizacaoAutomatica() uma vez: incremental a cada INTERVALO_SYNC_MIN minutos + completa às 3h
// =========================================================================
function sincronizarProjetos() { // botão do site (só pessoas cadastradas) e acionador automático
  const quem = emailGoogle_();
  if (quem && quem !== emailDono_()) exigirUsuario_();
  return executarSincronizacao_('incremental');
}
function sincronizarTudo()               { soEditor_(); return executarSincronizacao_('completa'); }
function sincronizacaoAgendada()         { return sincronizarProjetos(); } // nome antigo do acionador (compatibilidade)
function sincronizacaoCompletaAgendada() { return executarSincronizacao_('completa'); }
function continuarSincronizacao()        { return executarSincronizacao_(null); }

function executarSincronizacao_(modoPedido) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return "Já existe uma sincronização em andamento (sua ou de outra pessoa). Atualize a página em alguns minutos.";
  try { return sincronizar_(modoPedido); } finally { lock.releaseLock(); }
}

function sincronizar_(modoPedido) {
  const t0 = Date.now(), props = PropertiesService.getScriptProperties(), ss = getPlanilhaMatriz();
  const aba4 = ss.getSheetByName('Página4');
  if (!aba4) return "Aba 'Página4' não encontrada.";
  const entradas = lerEntradasPagina4_(aba4);
  if (typeof entradas === 'string') return entradas;
  if (!entradas.length) return "Nenhum dado na Página4 para sincronizar.";

  // Sincronização cortada pelo tempo continua com o mesmo modo e início (pedir a completa recomeça como completa).
  const modoSalvo = props.getProperty(PROP_SYNC_MODO), inicioSalvo = Number(props.getProperty(PROP_SYNC_INICIO) || 0);
  const retomando = !!(modoSalvo && inicioSalvo && t0 - inicioSalvo < 12 * 3600 * 1000 && !(modoPedido === 'completa' && modoSalvo !== 'completa'));
  const modo = retomando ? modoSalvo : modoPedido || 'incremental', inicioSync = retomando ? inicioSalvo : t0;

  const aba6 = ss.getSheetByName('Página6') || ss.insertSheet('Página6');
  const anteriores = lerLinhasAnterioresPagina6_(aba6);
  const datasMod = buscarDatasModificacao_(entradas.map(e => e.id));
  const driveOk = Object.keys(datasMod).length > 0;
  const linhas = [], fila = [];
  let mudouEstrutura = !anteriores.cabecalhoOk || anteriores.total !== entradas.length;

  entradas.forEach((e, i) => {
    const ant = e.id ? anteriores.porId[e.id] : null;
    const linha = linhaComAnterior_(e, ant);
    if (!ant || ant.pos !== i || COLS_PAGINA4.some(c => ant.linha[c] !== linha[c])) mudouEstrutura = true;
    linhas.push(linha);
    if (!e.id) return;
    const lido = Date.parse(ant ? ant.linha[COL_SYNC_LIDO] : '') || 0;
    const ler = !ant || !lido ? true
      : retomando && lido >= inicioSync ? false // já lida antes do corte por tempo
      : modo === 'completa' || !datasMod[e.id] || datasMod[e.id] !== ant.linha[COL_SYNC_MOD] || t0 - lido > MAX_IDADE_HORAS * 3600 * 1000;
    if (ler) fila.push(i);
  });

  if (mudouEstrutura) gravarPagina6_(aba6, linhas); // alinha a Página6 com a Página4 já no início

  let lidos = 0, erros = 0, desdeGravacao = 0;
  const processar = (i, mit) => {
    const e = entradas[i];
    let nova;
    try {
      nova = linhaPagina6_(extrairCampos_(mit || lerMIT013_(e.id)), e);
      nova[COL_SYNC_MOD] = datasMod[e.id] || '';
    } catch (err) {
      erros++;
      console.log("Erro ao ler a MIT013 da linha " + e.linhaPagina4 + " da Página4: " + err.message);
      // Mantém os dados anteriores (planilha inacessível por um momento não some do site) e tenta de novo na próxima.
      nova = anteriores.porId[e.id] ? linhas[i].slice() : linhaPagina6_({ tipo: "PROJETO", pendenciasAbertas: 0, pendenciasCriticas: 0 }, e);
      nova[COL_SYNC_MOD] = '';
    }
    nova[COL_SYNC_LIDO] = new Date().toISOString();
    linhas[i] = nova;
    lidos++;
    if (++desdeGravacao >= GRAVAR_A_CADA) { gravarPagina6_(aba6, linhas); desdeGravacao = 0; }
  };

  // Em lotes: o que a API leu em paralelo é processado na hora; o resto vai pelo SpreadsheetApp enquanto houver tempo.
  const restantes = fila.slice();
  lotes: while (restantes.length && Date.now() - t0 <= TEMPO_MAX_MS) {
    const lote = restantes.splice(0, LOTE_API), viaApi = lerMITsApi_(lote.map(i => entradas[i].id));
    const semApi = lote.filter(i => {
      if (!viaApi[entradas[i].id]) return true;
      processar(i, viaApi[entradas[i].id]);
      return false;
    });
    for (let j = 0; j < semApi.length; j++) {
      if (Date.now() - t0 > TEMPO_MAX_MS) { restantes.unshift.apply(restantes, semApi.slice(j)); break lotes; }
      processar(semApi[j]);
    }
  }
  if (desdeGravacao > 0) gravarPagina6_(aba6, linhas); // cada gravação muda a versão da base (o site recarrega sozinho)

  const resumo = lidos + " planilha(s) lida(s)" + (erros ? " (" + erros + " com erro, veja o registro de execução)" : "") + ", " + (entradas.length - fila.length) + " sem alteração";
  const aviso = driveOk ? "" : " Aviso: não foi possível consultar as datas de modificação no Drive, então tudo foi relido (confira os escopos no appsscript.json).";

  if (restantes.length) {
    props.setProperty(PROP_SYNC_MODO, modo);
    props.setProperty(PROP_SYNC_INICIO, String(inicioSync));
    const faltam = "Sincronização parcial: " + resumo + ". Faltam " + restantes.length;
    try {
      agendarContinuacao_();
      return faltam + ", que continuam automaticamente em ~1 minuto." + aviso;
    } catch (err) { // sem permissão para criar acionador (ex.: usuário do site)
      return faltam + ": clique em 'Sincronizar Base' novamente para continuar." + aviso;
    }
  }
  props.deleteProperty(PROP_SYNC_MODO);
  props.deleteProperty(PROP_SYNC_INICIO);
  return "Sincronização " + (modo === 'completa' ? "completa" : "concluída") + ": " + resumo + "." + aviso;
}

/** Linhas válidas da Página4: [{ link, drive, email, id, linhaPagina4 }] (ou texto de erro). */
function lerEntradasPagina4_(aba4) {
  const ult = aba4.getLastRow(), ultCol = aba4.getLastColumn();
  if (ult <= 1 || ultCol < 1) return [];
  const data = aba4.getRange(1, 1, ult, ultCol).getDisplayValues();
  const col = termo => data[0].findIndex(h => txt(h).toUpperCase().indexOf(termo) !== -1);
  const cMIT = col('MIT013'), cDrive = col('DRIVE'), cEmail = col('EMAIL'), cPainel = col('PAINEL');
  if (cMIT === -1) return "Coluna 'MIT013' não encontrada.";
  const links = aba4.getRange(1, cMIT + 1, ult, 1).getRichTextValues(); // hiperlinks cujo texto não tem o ID
  const saida = [];
  for (let i = 1; i < data.length; i++) {
    let link = txt(data[i][cMIT]);
    if (!link) continue;
    const url = links[i] && links[i][0] ? links[i][0].getLinkUrl() : null;
    if (url) link = url;
    saida.push({ link: link, drive: cDrive > -1 ? txt(data[i][cDrive]) : "", email: cEmail > -1 ? txt(data[i][cEmail]) : "",
      painel: cPainel > -1 ? txt(data[i][cPainel]) : "", id: extrairIDLimpo(link), linhaPagina4: i + 1 });
  }
  return saida;
}

// Colunas da Página6 que vêm sempre da Página4 (MIT013, Drive, e-mail e painel de pendências).
var COLS_PAGINA4 = [0, 1, 2, 3];

/** Linha da Página6 de uma entrada da Página4, reaproveitando o que já foi lido (ant) da MIT013. */
function linhaComAnterior_(e, ant) {
  const linha = linhaPagina6_({}, e);
  if (ant) ant.linha.forEach((v, c) => { if (COLS_PAGINA4.indexOf(c) === -1 && c !== COL_SYNC_ID) linha[c] = v; });
  return linha;
}

/** Página6 atual no layout de COLUNAS (aceita a Página6 antiga, sem as colunas SYNC). */
function lerLinhasAnterioresPagina6_(aba6) {
  const res = { porId: {}, total: 0, cabecalhoOk: false };
  if (aba6.getLastRow() < 1 || aba6.getLastColumn() < 1) return res;
  const dados = aba6.getRange(1, 1, aba6.getLastRow(), aba6.getLastColumn()).getDisplayValues();
  const cab = dados[0].map(h => txt(h).toUpperCase()), pos = CABECALHO_P6.map(h => cab.indexOf(h));
  res.cabecalhoOk = CABECALHO_P6.every((h, i) => cab[i] === h);
  const iMit = cab.findIndex(h => h.indexOf('MIT013') !== -1);
  if (iMit === -1) return res;
  dados.slice(1).forEach(row => {
    if (!txt(row[iMit])) return;
    const linha = pos.map((p, c) => p > -1 ? row[p] : (c >= COL_SYNC_ID ? '' : '-'));
    const id = linha[COL_SYNC_ID] = linha[COL_SYNC_ID] || extrairIDLimpo(row[iMit]);
    if (!res.porId[id]) res.porId[id] = { linha: linha, pos: res.total };
    res.total++;
  });
  return res;
}

/** Grava cabeçalho + linhas de uma vez e limpa o que sobrar. Colunas SYNC vão com apóstrofo (texto puro). */
function gravarPagina6_(aba6, linhas) {
  const nC = CABECALHO_P6.length, nL = linhas.length + 1, ultL = aba6.getLastRow(), ultC = aba6.getLastColumn();
  if (aba6.getMaxColumns() < nC) aba6.insertColumnsAfter(aba6.getMaxColumns(), nC - aba6.getMaxColumns());
  if (aba6.getMaxRows() < nL) aba6.insertRowsAfter(aba6.getMaxRows(), nL - aba6.getMaxRows());
  const valores = [CABECALHO_P6].concat(linhas.map(l => l.slice(0, nC).map((v, c) => {
    v = v == null ? '' : String(v);
    return c >= COL_SYNC_ID && v && v.charAt(0) !== "'" ? "'" + v : v;
  })));
  aba6.getRange(1, 1, nL, nC).setValues(valores);
  if (ultC > nC) aba6.getRange(1, nC + 1, Math.max(ultL, 1), ultC - nC).clearContent();
  if (ultL > nL) aba6.getRange(nL + 1, 1, ultL - nL, Math.max(ultC, nC)).clearContent();
  SpreadsheetApp.flush();
  marcarNovaVersaoBase_(); // o site vê a mudança na próxima consulta, mesmo com a sincronização ainda em andamento
}

/** Data de modificação no Drive de cada MIT013, em paralelo ({ id: "2026-09-15T12:34:56.789Z" }). Precisa de drive.readonly. */
function buscarDatasModificacao_(ids) {
  const resultado = {}, unicos = ids.filter((id, i) => id && id.length >= 25 && ids.indexOf(id) === i);
  if (!unicos.length) return resultado;
  const token = ScriptApp.getOAuthToken();
  for (let i = 0; i < unicos.length; i += LOTE_DRIVE) {
    const lote = unicos.slice(i, i + LOTE_DRIVE);
    try {
      UrlFetchApp.fetchAll(lote.map(id => ({
        url: 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?fields=modifiedTime&supportsAllDrives=true',
        headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
      }))).forEach((r, j) => {
        const mod = r.getResponseCode() === 200 ? JSON.parse(r.getContentText()).modifiedTime : null;
        if (mod) resultado[lote[j]] = mod;
      });
    } catch (e) {
      console.log("Falha ao consultar datas de modificação no Drive: " + e.message);
    }
  }
  return resultado;
}

function agendarContinuacao_() {
  removerGatilhos_(['continuarSincronizacao']);
  ScriptApp.newTrigger('continuarSincronizacao').timeBased().after(60 * 1000).create();
}

function removerGatilhos_(nomes) {
  ScriptApp.getProjectTriggers().filter(g => nomes.indexOf(g.getHandlerFunction()) !== -1).forEach(g => ScriptApp.deleteTrigger(g));
}

/** Rode UMA vez no editor com a conta dona da planilha matriz (os acionadores rodam como quem os instalou). */
function instalarSincronizacaoAutomatica() {
  soEditor_();
  // A cada INTERVALO_SYNC_MIN minutos roda exatamente a mesma sincronização do botão "Sincronizar Base".
  removerGatilhos_(['sincronizarProjetos', 'sincronizacaoAgendada', 'sincronizacaoCompletaAgendada']);
  ScriptApp.newTrigger('sincronizarProjetos').timeBased().everyMinutes(INTERVALO_SYNC_MIN).create();
  ScriptApp.newTrigger('sincronizacaoCompletaAgendada').timeBased().atHour(3).everyDays(1).inTimezone('America/Sao_Paulo').create();
  return "Sincronização automática instalada: incremental a cada " + INTERVALO_SYNC_MIN + " minutos e completa às 3h.";
}

function removerSincronizacaoAutomatica() {
  soEditor_();
  removerGatilhos_(['sincronizarProjetos', 'sincronizacaoAgendada', 'sincronizacaoCompletaAgendada', 'continuarSincronizacao']);
  return "Sincronização automática removida.";
}

/** Zera uma sincronização que travou no meio. */
function reiniciarSincronizacao() {
  soEditor_();
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROP_SYNC_MODO);
  props.deleteProperty(PROP_SYNC_INICIO);
  removerGatilhos_(['continuarSincronizacao']);
  return "Sincronização reiniciada. Rode sincronizarProjetos() ou sincronizarTudo() novamente.";
}

/**
 * DIAGNÓSTICO: rode no editor e veja o registro de execução. Para cada linha da Página4 mostra abas encontradas,
 * tipo e pontuação, e os campos lidos x gravados na Página6. Com DIAG_LINHA = n, mostra também as células
 * brutas dos semáforos e do código do cliente e mede o preview do e-mail.
 */
function diagnosticar() {
  soEditor_();
  const log = m => console.log(m), props = PropertiesService.getScriptProperties(), ss = getPlanilhaMatriz(), t0 = Date.now();
  log("Sincronização pendente: modo=" + props.getProperty(PROP_SYNC_MODO) + " | início=" + props.getProperty(PROP_SYNC_INICIO));
  const entradas = lerEntradasPagina4_(ss.getSheetByName('Página4'));
  if (typeof entradas === 'string') return log(entradas);
  const naP6 = {};
  lerProjetosDaPlanilha_().forEach(p => { naP6[extrairIDLimpo(p.mit013)] = p; });
  const nomeAba = a => a || "NÃO ACHOU";
  const CAMPOS = ['codigoCliente', 'cliente', 'contrato', 'dataAtualizacao', 'realizado', 'planejado', 'riscoAd', 'riscoInt', 'horasTotais',
    'horasRealizadas', 'horasPlanejadas', 'semaforoRealizado', 'semaforoPlanejado', 'bhSaldo', 'bhUtilizado', 'bhDataParada', 'backlogAberto'];

  entradas.filter(e => !DIAG_LINHA || e.linhaPagina4 === DIAG_LINHA).forEach(e => {
    if (Date.now() - t0 > TEMPO_MAX_MS) return;
    try {
      const ss = SpreadsheetApp.openById(e.id), refs = localizarAbas(ss.getSheets().map(a => a.getName()));
      const tApi = Date.now(), viaApi = lerMITsApi_([e.id])[e.id], tSheets = Date.now(), mit = lerMIT013_(e.id), c = extrairCampos_(mit), p6 = naP6[e.id] || {};
      log("   leitura: API do Sheets " + (viaApi ? ((tSheets - tApi) / 1000).toFixed(1) + "s" : "FALHOU (veja as mensagens acima)") + " | SpreadsheetApp " + ((Date.now() - tSheets) / 1000).toFixed(1) + "s" +
          (viaApi && JSON.stringify(extrairCampos_(viaApi)) !== JSON.stringify(c) ? " | ATENÇÃO: campos diferentes entre as duas leituras" : ""));
      const pts = pontuarTipoBHxACT(mit.input, mit.tap, mit.backlog, !!refs.horas);
      log("Página4 linha " + e.linhaPagina4 + " -> " + nomeTipo(c.tipo) + " | abas: " + refs.nomes.join(" | "));
      log("   TAP=" + nomeAba(refs.tap) + " | INPUT=" + nomeAba(refs.input) + " | PEND=" + nomeAba(refs.pend) + " | BACKLOG=" + nomeAba(refs.backlog) + " | HORAS=" + nomeAba(refs.horas));
      log("   pontos Banco de Horas=" + pts.bh + " | Serviço Recorrente=" + pts.act + " | " + (pts.motivos.join(", ") || "nenhum rótulo"));
      CAMPOS.filter(k => c[k] !== undefined).forEach(k => log("   " + k + ": lido='" + c[k] + "' | Página6='" + (p6[k] === undefined ? "(sem linha)" : p6[k]) + "'"));
      if (!DIAG_LINHA) return;
      [[refs.input, "S14:W15"], [refs.input, "S27:U28"], [refs.tap, "B26:F26"]].forEach(a => {
        if (a[0]) log("   " + a[0] + "!" + a[1] + " = " + JSON.stringify(ss.getSheetByName(a[0]).getRange(a[1]).getDisplayValues()));
      });
      const t = Date.now(), html = prepararDadosDashboard_({ id: e.id }).html;
      log("   preview do e-mail: " + html.length + " caracteres em " + ((Date.now() - t) / 1000).toFixed(1) + "s");
    } catch (err) {
      log("Página4 linha " + e.linhaPagina4 + " | ERRO: " + err.message);
    }
  });
}

// =========================================================================
// DADOS DO E-MAIL (campos + listas da aba Input)
// =========================================================================
// Listas por tipo: [linha inicial, linha final, colunas...]
var LISTAS_INPUT = {
  PROJETO:     { ativ: [36, 44, "S", "AY"], risco: [46, 56, "S", "V", "X"], prox: [59, 69, "V", "AA", "S"] },
  ACT:         { ativ: [23, 33, "S", "AV"], risco: [35, 45, "S", "V", "W"], prox: [48, 58, "AX", "S", null] },
  BANCO_HORAS: { ativ: [23, 33, "S", "AV"], risco: [35, 45, "S", "V", "W"], prox: [48, 58, "AX", "V", "S"] }
};

/** Linhas de uma lista da Input com descrição e data preenchidas: [{ rot, desc }]. */
function lerItens(input, ini, fim, colDesc, colData, rotulo) {
  const itens = [];
  for (let r = ini; r <= fim; r++) {
    const desc = txt(getVal(input, r, colDesc)), data = getVal(input, r, colData), up = desc.toUpperCase();
    if (desc && up.indexOf("DESCRIÇÃO") === -1 && up !== "NAN" && data !== "") itens.push({ rot: rotulo(r, data), desc: desc, linha: r });
  }
  return itens;
}

function coletarDadosMIT_(ref) {
  const proj = getProjetoPorLinha_(ref);
  if (!proj) throw new Error("Projeto não encontrado na Página6 (a base pode ter sido sincronizada agora). Atualize a página e tente de novo.");
  const id = extrairIDLimpo(proj.mit013);
  if (!id) throw new Error("Faltando o link da MIT013 deste projeto.");

  const mit = lerMIT013Cache_(id), input = mit.input, d = extrairCampos_(mit), L = LISTAS_INPUT[d.tipo];
  const legenda_ = (v, leg) => htmlSemaforoLegenda(v === "-" ? "" : v, leg);
  Object.assign(d, { drive: proj.drive, email: proj.email, realizadoPct: parsePct(d.realizado), planejadoPct: parsePct(d.planejado) });

  if (d.tipo === "PROJETO") {
    d.faseAtual = txt(getVal(input, 15, "S") || "-");
    d.fases = ["Iniciação", "Refinamento", "Execução", "Go Live", "Op. Assistida"].map((nome, i) =>
      ({ nome: nome, peso: getVal(input, 22 + i, "P"), progresso: getVal(input, 22 + i, "S"), data: getVal(input, 22 + i, "V") }));
    d.semaforos = [["Risco Aderência", d.riscoAd], ["Risco Integração", d.riscoInt], ["Risco Escopo", d.riscoEsc], ["Risco Financeiro", d.riscoFin]]
      .map(r => [r[0], htmlSemaforo(r[1])]);
  } else if (d.tipo === "ACT") {
    d.semaforos = [["Risco de Churn", legenda_(d.riscoAd, LEGENDA_CHURN)], ["Status do Progresso", legenda_(d.riscoInt, LEGENDA_PROGRESSO)]];
  } else {
    d.semaforos = [["Status do Progresso", legenda_(d.riscoInt, LEGENDA_PROGRESSO)]];
  }

  const traduzir = d.tipo === "PROJETO" ? traduzirStatusRisco : traduzirStatusRiscoACT;
  d.atividades = lerItens(input, L.ativ[0], L.ativ[1], L.ativ[2], L.ativ[3], (r, data) => data);
  d.riscos = lerItens(input, L.risco[0], L.risco[1], L.risco[4], L.risco[2], (r, data) => data + ' | ' + traduzir(getVal(input, r, L.risco[3])));
  // Data e status separados (usados no modelo MIT007, que colore cada risco pela legenda).
  d.riscos.forEach(i => { i.data = txt(getVal(input, i.linha, L.risco[2])); i.status = traduzir(getVal(input, i.linha, L.risco[3])); });
  d.proximos = lerItens(input, L.prox[0], L.prox[1], L.prox[3], L.prox[2], (r, data) => {
    const os = L.prox[4] ? txt(getVal(input, r, L.prox[4])) : "";
    return (L.prox[4] && (d.tipo === "PROJETO" || (os && os !== "-")) ? 'OS: ' + os + ' | ' : '') + 'Final: ' + data;
  });
  return d;
}

// =========================================================================
// PREVIEW E ENVIO (chamados pelo Index.html)
// =========================================================================
// Dois modelos de e-mail: "dashboard" (Dashboard Executivo, HTML) e "mit007" (One Page Report oficial: imagem do slide no corpo).
function gerarPreviewDashboard(ref) {
  exigirProjeto_(ref);
  const r = prepararDadosDashboard_(ref);
  return { html: r.html, emails: r.dados.email };
}

function prepararDadosDashboard_(ref) {
  const dados = coletarDadosMIT_(ref);
  return { dados: dados, html: montarHtmlDashboard(dados) };
}

/**
 * modelo: "dashboard" | "mit007"; layoutMit007: "claro" (Modelo I) | "escuro" (Modelo II);
 * arquivoMit007: cópia gerada no preview (o e-mail sai exatamente com o que foi visto, sem gerar de novo).
 */
function dispararDashboardParaProjeto(ref, modelo, layoutMit007, arquivoMit007) {
  const u = exigirProjeto_(ref);
  if (arquivoMit007 && !donoTempMit007_(arquivoMit007, u)) arquivoMit007 = ""; // cópia de outra pessoa: gera de novo
  const d = coletarDadosMIT_(ref), bl = d._backlog, mit007 = modelo === 'mit007';
  const destinatarios = String(d.email).split(/[;,\n]+/).map(txt).filter(Boolean).join(",");
  if (!destinatarios) throw new Error("Este projeto ainda não tem e-mails para envio. Use o botão 'Editar' do projeto e informe os destinatários.");

  const assunto = "Status Report - " + (mit007 ? "One Page Report" : nomeTipo(d.tipo)) + ": " + (d.cliente && d.cliente !== "-" ? d.cliente : "Projeto") + (d.contrato && d.contrato !== "-" ? " (" + d.contrato + ")" : "");
  const itens = lista => lista.map(i => '[' + i.rot + '] ' + i.desc).join("\n");
  const texto = [
    assunto,
    "Atualização: " + d.dataAtualizacao,
    d.tipo === "BANCO_HORAS" ? "Contrato utilizado: " + (d._pctBH === null ? "-" : d._pctBH + "%") : "Realizado: " + d.realizadoPct + "% | Planejado: " + d.planejadoPct + "%",
    bl && bl.encontrado
      ? "Backlog: " + bl.abertos + " em aberto | " + (d.tipo === "BANCO_HORAS" ? bl.prioridadeAlta + " prioridade alta" : bl.atrasados + " atrasados") + " | saldo " + fmtHoras(bl.saldoHoras)
      : "Pendências abertas: " + d.pendenciasAbertas + " | Críticas: " + d.pendenciasCriticas,
    d.tipo === "ACT" ? "Valor do contrato: " + d.valor + " | Recorrente: " + d.valorRecorrente : "",
    d.tipo === "BANCO_HORAS" ? "Total contrato: " + d.bhTotalContrato + " | Utilizado: " + d.bhUtilizado + " | Saldo disponível: " + d.bhSaldo +
      " | Horas a consumir: " + d.horasTotais + (d.bhDataParada !== "-" ? " | Parado em " + d.bhDataParada : " | Em andamento") : "",
    d.tipo === "ACT" ? "Horas - Contratado: " + d.horasTotais + " | Planejado: " + d.horasPlanejadas + " | Realizado: " + d.horasRealizadas : "",
    d.atividades.length ? "\nAtividades:\n" + itens(d.atividades) : "",
    d.riscos.length ? "\nRiscos:\n" + itens(d.riscos) : "",
    d.proximos.length ? "\nPróximos passos:\n" + itens(d.proximos) : ""
  ].join("\n");

  if (mit007) {
    // Como orienta a própria MIT007: a imagem do One Page Report vai no corpo do e-mail.
    const arq = pngParaEnvioMit007_(d, layoutMit007, arquivoMit007);
    const html = `<div style="font-family: Arial, sans-serif;"><img src="cid:mit007" alt="${assunto.replace(/"/g, '&quot;')}" style="display: block; width: 100%; max-width: 1200px; height: auto; border: 0;"></div>`;
    const opcoes = { htmlBody: html, inlineImages: { mit007: arq.png } };
    if (ANEXAR_PPTX_NO_EMAIL) opcoes.attachments = [exportarMit007_(arq.arquivo, "pptx").setName(arq.nome + ".pptx")];
    GmailApp.sendEmail(destinatarios, assunto, texto, opcoes);
    apagarTempMit007_(arq.arquivo);
    registrarEnvioMit007_(ref, u); // documentação: MIT007 enviada hoje (não impede o envio se falhar)
  } else {
    GmailApp.sendEmail(destinatarios, assunto, texto, { htmlBody: montarHtmlDashboard(d) });
  }
  return "Status report (" + (mit007 ? "One Page Report MIT007" : "Dashboard Executivo") + ") enviado para: " + destinatarios;
}

// =========================================================================
// HTML DO E-MAIL
// =========================================================================
var LOGO_SVG = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 302 92" style="fill:#000000; width: 130px; height: auto; display: block;">
            <path d="M75.8,22.7c-.4-1.6-1.4-3-2.9-4-7.5-5.6-16.4-9.8-26.1-12.4-.9-.2-1.9-.4-2.9-.4s-2,.1-2.9.4c-9.7,2.5-18.6,6.7-26.1,12.4-1.4,1.1-2.4,2.5-2.9,4-1.1-4.1-1.7,8.3-1.7,12.4v21.7c0,4.2.6,8.3,1.7,12.4.4,1.6,1.4,3,2.9,4,7.5,5.6,16.4,9.8,26.1,12.4.9.2,1.9.4,2.9.4s2-.1,2.9-.4c9.7-2.5,18.6-6.7,26.1-12.4,1.4-1.1,2.4-2.5,2.9-4,1.1-4.1,1.7-8.3,1.7-12.4v-21.7c0-4.2-.6-8.3-1.7-12.4M74.8,47.4c-.4,1.4-1.3,2.6-2.6,3.6-3.7,2.8-7.7,5.2-12.1,7.2-4.3,2-8.9,3.7-13.7,4.9-.8.2-1.7.3-2.6.3s-1.8-.1-2.6-.3c-4.8-1.2-9.4-2.9-13.7-4.9-4.3-2-8.4-4.5-12.1-7.2-1.3-1-2.2-2.2-2.6-3.6h0c-.3-.9-.3-1.9,0-2.8h0c.4-1.4,1.3-2.6,2.6-3.6,3.7-2.8,7.7-5.2,12.1-7.2,4.3-2,8.9-3.7,13.7-4.9.8-.2,1.7-.3,2.6-.3s1.8.1,2.6.3c4.8,1.2,9.4,2.9,13.7,4.9,4.3,2,8.4,4.5,12.1,7.2,1.3,1,2.2,2.2,2.6,3.6.3.9.3,1.9,0,2.8"/>
            <path d="M106.5,34.4h-9.8c-1.6,0-2.5-.9-2.5-2.5v-6h34.3v6c0,1.6-.9,2.5-2.5,2.5h-9.8v31.7h-9.7v-31.7Z"/>
            <path d="M153.6,57.4c2.4-1,4.1-2.2,6.1-3.8,1.5-1.2,2.3-2.7,2.4-4.5.3-2.5.3-3.6,0-6.1-.2-1.7-1-3.3-2.4-4.5-2-1.6-3.7-2.8-6.1-3.9-.7-.3-1.6-.5-2.6-.5s-1.8.2-2.6.5c-2.4,1-4.1,2.2-6.1,3.9-1.5,1.1-2.3,2.8-2.4,4.5-.3,2.5-.3,3.6,0,6.1.2,1.8.9,3.3,2.4,4.5,2,1.6,3.7,2.8,6.1,3.8.8.3,1.6.4,2.6.4s1.8-.1,2.6-.4M144.7,66c-2.8-1.1-6.2-2.8-8.6-4.6-3.5-2.6-5.7-6.6-6.2-10.9-.3-3.1-.3-5.8,0-8.9.5-4.3,2.7-8.3,6.2-10.9,2.4-1.9,5.7-3.6,8.6-4.7,2-.8,4.1-1.3,6.3-1.3s4.4.6,6.3,1.3c2.9,1.1,6.2,2.8,8.6,4.7,3.5,2.5,5.7,6.6,6.2,10.9.3,3.1.3,5.8,0,8.9-.5,4.3-2.7,8.3-6.2,10.9-2.4,1.8-5.7,3.5-8.6,4.6-2,.8-4.1,1.4-6.3,1.4s-4.3-.6-6.3-1.4"/>
            <path d="M185.8,34.4h-9.8c-1.6,0-2.5-.9-2.5-2.5v-6h34.3v6c0,1.6-.9,2.5-2.5,2.5h-9.8v31.7h-9.7v-31.7Z"/>
            <path d="M226.6,64.6l-10.7-13.8c-.8-1-1-1.8-1-3v-21.9h7c1.6,0,2.5.9,2.5,2.5v17.5c0,1.2.3,2.1,1,3.1l7.1,8.8,6.8-8.8c.7-1,1-1.9,1-3.1v-17.5c0-1.6.9-2.5,2.5-2.5h7v21.9c0,1.2-.3,2.1-1,3.1l-10.5,13.7c-.8,1-1.7,1.5-3,1.5h-5.7c-1.3,0-2.2-.4-3-1.5"/>
            <path d="M256.1,53.1h7.5c1.7,0,2,.6,2.5,2.2.7,2.4,2.7,3.6,6.9,3.6h2.2c4.3,0,6.5-1.3,6.5-4v-.9c0-1.6-1.4-2.7-4.2-3.2l-9.4-1.7c-6.7-1.2-11.3-4.4-11.3-10.3v-2.3c0-7.4,6.6-11.6,14.5-11.6h4.5c9.5,0,14.8,5,14.8,13h-7.6c-1.5,0-1.9-.4-2.2-1.6-.6-2.2-2.2-3.3-5.5-3.3h-2.6c-3,0-6,.8-6,3.6v.9c0,1.4,1.3,2.5,3.9,2.9l9.9,1.8c6.6,1.2,11.1,4.2,11.1,10.4v2.4c0,8-7.1,12-15.6,12h-4.1c-9.3,0-15.9-4.2-15.9-13.9"/>
          </svg>`;

function montarHtmlDashboard(d) {
  const ROT = 'font-size: 10px; text-transform: uppercase; font-weight: bold; color: #64748b; margin-bottom: 4px; letter-spacing: 0.5px;';
  const TITULO = 'font-size: 16px; font-weight: bold; color: #002233; border-bottom: 2px solid #00DBFF; padding-bottom: 8px;';
  const ehProjeto = d.tipo === "PROJETO", ehBH = d.tipo === "BANCO_HORAS", bl = d._backlog || {};
  const div = (estilo, html) => `<div style="${estilo}">${html}</div>`;
  const secao = (titulo, margem, html) => div('margin-bottom: 35px;', div(`${TITULO} margin-bottom: ${margem}px;`, titulo) + html);
  const pct = v => Math.max(0, Math.min(Number(v) || 0, 100));

  // ---- Informações do contrato
  const cel = (rot, html, largura) => `<td${largura ? ` width="${largura}"` : ''} valign="top" style="padding-bottom: ${largura ? 20 : 15}px;">${div(ROT, rot)}${html}</td>`;
  const tr = function() { return '<tr>' + Array.prototype.join.call(arguments, '') + '</tr>'; };
  const inteira = html => `<tr><td colspan="3" valign="top">${html}</td></tr>`;
  const b15 = v => div('font-size: 15px; font-weight: bold;', v), b13 = v => div('font-size: 13px; font-weight: bold;', v);
  const sub = v => div('font-size: 11px; color: #64748b; margin-top: 2px;', v);
  const inicio = (rot2, html2, rot3, html3) => tr(cel('Cliente', b15(d.cliente) + sub('Cód: ' + d.codigoCliente), '33%'), cel(rot2, html2, '33%'), cel(rot3, html3, '34%'));
  const pessoas = extra => tr(cel('GPP', div('font-size: 13px;', d.gpp)), cel('CP / GP / LP', div('font-size: 13px;', d.cpgp)), extra);
  const vigencia = cel('Vigência Contratual', div('font-size: 12px; font-weight: bold; color: #2563eb;', 'Início: ' + d.dataInicio) + div('font-size: 12px; font-weight: bold; color: #991b1b; margin-top: 2px;', 'Fim: ' + d.dataFim));
  const duracao = cel('Duração', div('font-size: 12px;', `Contratual: <b>${d.duracao}</b>`) + div('font-size: 12px; margin-top: 2px;', `Para encerrar: <b>${d.duracaoEncerrar}</b>`));
  const book = inteira(div('font-size: 10px; color: #94a3b8; padding-bottom: 10px;', 'Book criado em: ' + d.dataBook));
  const descricao = rot => inteira(div(ROT, rot) + div('font-size: 13px; line-height: 1.4;', d.descricao));
  const etiqueta = (cores, texto) => `<span style="background-color: ${cores[0]}; color: ${cores[1]}; border: 1px solid ${cores[2]}; padding: 3px 8px; border-radius: 4px; font-size: 11px; font-weight: bold;">${texto}</span>`;

  const info = ehProjeto
    ? inicio('Contrato(s)', b15(d.contrato), 'Valor do Projeto', b15(d.valor)) +
      pessoas(cel('Atualização / Go Live', b13(d.dataAtualizacao) + div('font-size: 11px; color: #10b981; margin-top: 2px; font-weight: bold;', 'Go Live: ' + d.dataGoLive))) +
      descricao('Projeto PSA')
    : ehBH
    ? inicio('Banco de Horas / PSA', b15(d.contrato) + sub('Cód PSA: ' + d.codigoPsa), 'Valor do Contrato (Horas + P. Função)', b15(d.valor)) + pessoas(vigencia) +
      tr(cel('Situação do Banco', d.bhDataParada && d.bhDataParada !== "-" ? etiqueta(CORES_BADGE.vermelho, 'PARADO EM ' + d.bhDataParada) : etiqueta(CORES_BADGE.verde, 'EM ANDAMENTO')),
        cel('Horas a Consumir', b13(d.horasTotais)), duracao) + book + descricao('Nome do Cliente / Banco de Horas')
    : inicio('Contrato / PSA', b15(d.contrato) + sub('Cód PSA: ' + d.codigoPsa), 'Horas (Baseline Contratado)',
        b15(d.horasTotais) + sub(`Planejado: <b>${d.horasPlanejadas}</b> &nbsp;|&nbsp; Realizado: <b style="color: #002233;">${d.horasRealizadas}</b>`)) +
      pessoas(vigencia) + tr(cel('Valor do Contrato', b13(d.valor)), cel('Valor Recorrente', b13(d.valorRecorrente)), duracao) + book + descricao('Nome BA / Descrição');

  // ---- Progresso (Banco de Horas: consumo do contrato)
  const topo = (rot, titulo, direita) => `<table width="100%" cellpadding="0" cellspacing="0"><tr><td valign="middle">` +
    div('font-size: 11px; font-weight: bold; color: #002233; text-transform: uppercase; letter-spacing: 0.5px;', rot) +
    div('font-size: 20px; font-weight: bold; color: #002233; margin-top: 2px;', titulo) + `</td><td valign="middle" align="right">${direita}</td></tr></table>`;
  let progresso;
  if (ehBH) {
    const uso = d._pctBH, cor = uso > 100 ? '#dc2626' : uso >= 85 ? '#f59e0b' : '#002233';
    const card = (titulo, valor, destaque) => `<td style="background: ${destaque ? '#f0f9ff' : '#f8fafc'}; border: 1px solid #e2e8f0; border-radius: 6px; padding: 10px 12px; width: 25%; vertical-align: top;">` +
      div('font-size: 10px; color: #64748b; text-transform: uppercase; font-weight: bold;', titulo) + div('font-size: 15px; font-weight: bold; color: #002233; margin-top: 4px;', valor) + '</td>';
    progresso = topo('Consumo do Banco de Horas', 'Data de Atualização: ' + d.dataAtualizacao, div('font-size: 14px;', `Contrato utilizado: <b>${uso === null ? '-' : uso + '%'}</b>`)) +
      `<div style="background-color: #e2e8f0; border-radius: 6px; height: 16px; width: 100%; margin-top: 15px; overflow: hidden;"><div style="background-color: ${cor}; height: 100%; width: ${pct(uso)}%; border-radius: 6px;"></div></div>` +
      `<table style="width: 100%; border-collapse: separate; border-spacing: 8px; margin: 10px 0 0 -8px;">` +
      tr(card('Total Contrato', d.bhTotalContrato, true), card('Total Utilizado', d.bhUtilizado), card('Saldo Disponível', d.bhSaldo, true), card('Horas a Consumir', d.horasTotais)) +
      tr(card('Valor Consultoria', d.bhConsultoria), card('Valor Ponto de Função / UST', d.bhValorPfUst), '<td colspan="2"></td>') + '</table>';
  } else {
    const ref = ehProjeto ? 'Planejado' : 'Previsto', barra = (cor, v) => `<div style="background-color: ${cor}; height: 100%; width: ${pct(v)}%; border-radius: 6px; position: absolute; top: 0; left: 0;"></div>`;
    const legenda_ = (cor, texto, margem) => `<span style="display:inline-block; width:10px; height:10px; background:${cor}; border-radius:2px; margin-right:4px;${margem ? ' margin-left: 10px;' : ''}"></span> ${texto}`;
    progresso = topo(ehProjeto ? 'Fase Atual' : 'Progresso de Alocação', ehProjeto ? d.faseAtual : 'Data de Atualização: ' + d.dataAtualizacao,
        div('font-size: 14px; margin-bottom: 4px;', `Avanço Realizado: <b>${d.realizadoPct}%</b>`) + div('font-size: 14px;', `Avanço ${ref}: <b>${d.planejadoPct}%</b>`)) +
      `<div style="background-color: #e2e8f0; border-radius: 6px; height: 16px; width: 100%; margin-top: 15px; position: relative; overflow: hidden;">${barra('#00DBFF', d.planejadoPct)}${barra('#002233', d.realizadoPct)}</div>` +
      div('font-size: 10px; color: #64748b; margin-top: 6px; text-align: right;', legenda_('#002233', 'Realizado') + ' ' + legenda_('#00DBFF', ref, true));
  }

  // ---- Fases (Implantação Tradicional)
  const th = (texto, alinhar) => `<th style="padding: 10px 12px; text-align: ${alinhar}; font-size: 11px; text-transform: uppercase; border-bottom: 1px solid #cbd5e1;">${texto}</th>`;
  const TD_FASE = 'padding: 10px 12px; border-bottom: 1px solid #e2e8f0; font-size: 12px;';
  const fases = !ehProjeto ? '' : div('margin-bottom: 35px;', div(`${TITULO} margin-bottom: 12px;`, 'Cronograma e Fases') +
    `<table style="width: 100%; border-collapse: collapse;"><tr style="background-color: #f8fafc;">${th('Fase', 'left')}${th('Peso', 'center')}${th('Progresso', 'center')}${th('Data Final', 'center')}</tr>` +
    d.fases.map(f => `<tr><td style="${TD_FASE}">${f.nome}</td><td style="${TD_FASE} text-align: center;">${f.peso}</td><td style="${TD_FASE} text-align: center; font-weight: bold;">${f.progresso}</td><td style="${TD_FASE} text-align: center;">${f.data}</td></tr>`).join('') + '</table>');

  // ---- Semáforos (cards de 2 em 2)
  const CARD_RISCO = 'background: #ffffff; border: 1px solid #e2e8f0; padding: 15px 10px; border-radius: 6px; width: 50%; text-align: center;';
  const cards = d.semaforos.map(s => `<td style="${CARD_RISCO}${d.semaforos.length === 1 ? ' width: 100%;' : ''}">` +
    div('font-size: 11px; color: #002233; font-weight: bold; text-transform: uppercase; margin-bottom: 10px;', s[0]) + s[1] + '</td>');
  let linhasRisco = '';
  for (let i = 0; i < cards.length; i += 2) linhasRisco += tr(cards[i], cards[i + 1] || '');
  const riscos = secao(ehProjeto ? 'Riscos do Projeto' : ehBH ? 'Avaliação' : 'Avaliação de Riscos', 15,
    `<table style="width: 100%; border-collapse: separate; border-spacing: 8px; margin-left: -8px;">${linhasRisco}</table>`);

  // ---- Pendências (MIT006) ou Controle de Backlog
  const pendencia = (valor, titulo, fundo, borda, lateral, cor) => `<td style="background: ${fundo}; border: 1px solid ${borda}; border-left: 4px solid ${lateral}; border-radius: 6px; padding: 15px 20px; width: 50%;">` +
    div(`font-size: 32px; font-weight: bold; color: ${cor}; line-height: 1;`, valor) + div(`font-size: 11px; color: ${lateral === '#dc2626' ? '#991b1b' : '#64748b'}; text-transform: uppercase; font-weight: bold; margin-top: 6px;`, titulo) + '</td>';
  let pendencias = div('margin-bottom: 35px;', `<table style="width: 100%; border-collapse: separate; border-spacing: 10px; margin-left: -10px;">` +
    tr(pendencia(d.pendenciasAbertas, 'Pendências Abertas (MIT006)', '#f8fafc', '#e2e8f0', '#00DBFF', '#002233'),
       pendencia(d.pendenciasCriticas, 'Pendências Críticas', '#fef2f2', '#fecaca', '#dc2626', '#991b1b')) + '</table>');

  if (!ehProjeto && bl.encontrado) {
    const card = (valor, titulo, borda, cor, fundo) => `<td style="background: ${fundo}; border: 1px solid #e2e8f0; border-left: 4px solid ${borda}; border-radius: 6px; padding: 12px 14px; width: 25%;">` +
      div(`font-size: 24px; font-weight: bold; color: ${cor}; line-height: 1;`, valor) + div('font-size: 10px; color: #64748b; text-transform: uppercase; font-weight: bold; margin-top: 6px;', titulo) + '</td>';
    const TH = 'padding: 8px; text-align: left; font-size: 10px; text-transform: uppercase; color: #002233; border-bottom: 1px solid #cbd5e1;';
    const TD = 'padding: 8px; border-bottom: 1px solid #e2e8f0; font-size: 11px; vertical-align: top;';
    const MAX_ITENS = 15, itens = bl.itensAbertos || [];
    const td = (html, extra) => `<td style="${TD}${extra || ''}">${html}</td>`;
    const linhas = itens.slice(0, MAX_ITENS).map(it => '<tr>' +
      (bl.temDataPrevista
        ? td(it.dataPrevista + (it.atrasado ? '<br><span style="font-size: 9px;">ATRASADO</span>' : ''), (it.atrasado ? ' color: #991b1b; font-weight: bold;' : '') + ' white-space: nowrap;')
        : td((it.numeroOS || '-') + (it.sprint ? '<br><span style="font-size: 9px; color: #64748b;">Sprint ' + it.sprint + '</span>' : ''), ' white-space: nowrap;')) +
      td(it.descricao + (it.area || it.categoria ? div('font-size: 10px; color: #64748b; margin-top: 2px;', [it.area, it.categoria].filter(Boolean).join(' · ')) : '')) +
      td([it.respTotvs && 'TOTVS: ' + it.respTotvs, it.respCliente && 'Cliente: ' + it.respCliente].filter(Boolean).join('<br>') || '-') +
      td(it.prioridade, it.alta ? ' color: #991b1b; font-weight: bold;' : '') + td(it.evolucao, ' text-align: center;') + td(it.etapa) + '</tr>').join('');
    const numero = n => (Math.round(n * 10) / 10).toString().replace('.', ',');
    pendencias = secao('Controle de Backlog', 15,
      `<table style="width: 100%; border-collapse: separate; border-spacing: 8px; margin-left: -8px;">` +
      tr(card(bl.abertos, 'Itens em aberto', '#00DBFF', '#002233', '#f8fafc'),
         bl.temDataPrevista ? card(bl.atrasados, 'Atrasados', '#dc2626', '#991b1b', '#fef2f2') : card(bl.faturados, 'Faturados', '#6366f1', '#3730a3', '#eef2ff'),
         card(bl.prioridadeAlta, 'Prioridade alta', '#f97316', '#9a3412', '#fff7ed'), card(bl.concluidos + '/' + bl.total, 'Concluídos', '#10b981', '#065f46', '#ecfdf5')) + '</table>' +
      div('font-size: 12px; color: #64748b; margin: 4px 0 12px 0;',
        `Esforço previsto: <b style="color: #002233;">${fmtHoras(bl.horasPrevistas)}</b> &nbsp;|&nbsp; Saldo de horas: <b style="color: #002233;">${fmtHoras(bl.saldoHoras)}</b>` +
        (bl.temDataPrevista ? '' : ` &nbsp;|&nbsp; UST/PF previsto: <b style="color: #002233;">${numero(bl.ustPrevisto)}</b> &nbsp;|&nbsp; Valor total calculado: <b style="color: #002233;">${fmtMoedaBR(bl.valorTotal)}</b>`)) +
      (linhas
        ? `<table style="width: 100%; border-collapse: collapse;"><tr style="background-color: #f8fafc;"><th style="${TH}">${bl.temDataPrevista ? 'Data Prevista' : 'Nº OS / Sprint'}</th><th style="${TH}">Descrição</th><th style="${TH}">Responsável</th>` +
          `<th style="${TH}">Prioridade</th><th style="${TH} text-align: center;">% Evol.</th><th style="${TH}">Etapa</th></tr>${linhas}</table>` +
          (itens.length > MAX_ITENS ? div('font-size: 11px; color: #64748b; margin-top: 6px;', '+ ' + (itens.length - MAX_ITENS) + ' item(ns) em aberto não exibido(s).') : '')
        : div('font-size: 12px; color: #10b981; font-weight: bold;', 'Nenhum item em aberto no backlog.')));
  }

  // ---- Listas da aba Input
  const lista = (titulo, itens, caixa, cor, corLinha) => !itens.length ? '' :
    div('margin-bottom: 25px;' + (caixa || ''), div(`font-size: 15px; font-weight: bold; color: ${cor}; margin-bottom: 10px;`, titulo) +
      '<ul style="margin: 0; padding-left: 20px; font-size: 13px; line-height: 1.6;">' +
      itens.map(i => `<li style="margin-bottom: 8px; padding-bottom: 8px; border-bottom: 1px dashed ${corLinha};"><b style="color:${cor === '#9f1239' ? '#991b1b' : '#002233'};">[${i.rot}]</b> ${i.desc}</li>`).join('') + '</ul>');
  const botaoDrive = d.drive ? `<a href="${d.drive}" target="_blank" style="display: inline-block; padding: 12px 24px; color: #002233 !important; background-color: #00DBFF; text-decoration: none; border-radius: 6px; font-weight: bold; font-size: 14px;">Acessar Drive do Projeto</a>` : '';

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
  <style>@media (max-width: 600px) { body { padding: 0 !important; } }</style></head>
  <body style="font-family: Verdana, Arial, sans-serif; background-color: #f1f5f9; margin: 0; padding: 40px 10px; color: #002233;">
    <div style="max-width: 760px; margin: 0 auto; background-color: #ffffff; border-radius: 8px; overflow: hidden; border: 1px solid #e2e8f0;">
      <div style="background-color: #ffffff; padding: 30px 40px; border-bottom: 1px solid #e2e8f0; border-top: 5px solid #00DBFF;">
        <table width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
          <td valign="middle" align="left">
            <div style="font-size: 13px; font-weight: 700; color: #002233; text-transform: uppercase; letter-spacing: 1px;">Dashboard Executivo</div>
            <div style="margin: 6px 0 0 0; font-size: 26px; font-weight: bold; color: #002233;">Status Report</div>
            <div style="margin-top: 4px; font-size: 13px; font-weight: 600; color: #64748b;">${nomeTipo(d.tipo)}</div>
          </td>
          <td valign="middle" align="right" width="130">${LOGO_SVG}</td>
        </tr></table>
      </div>
      <div style="background-color: #f8fafc; padding: 25px 40px; border-bottom: 1px solid #e2e8f0;">
        <table width="100%" cellpadding="0" cellspacing="0" style="font-size: 13px; color: #002233;">${info}</table>
      </div>
      <div style="padding: 30px 40px;">
        ${div('margin-bottom: 30px;', progresso)}
        ${fases}
        ${riscos}
        ${pendencias}
        ${lista('Atividades Realizadas no Período', d.atividades, '', '#002233', '#e2e8f0')}
        ${lista('Pontos de Atenção &amp; Riscos', d.riscos, ' background-color: #fff1f2; border: 1px solid #fecdd3; padding: 15px 20px; border-radius: 6px;', '#9f1239', '#fecaca')}
        ${lista('Próximos Passos', d.proximos, '', '#002233', '#e2e8f0')}
        <div style="text-align: center; margin-top: 40px; border-top: 1px solid #e2e8f0; padding-top: 30px;">
          ${botaoDrive}
          <div style="font-size: 11px; color: #94a3b8; margin-top: 15px;">Mensagem automática gerada pela Central de Serviços - São Paulo.</div>
        </div>
      </div>
    </div>
  </body></html>`;
}

// =========================================================================
// MIT007 - STATUS REPORT ONE PAGE REPORT (documento oficial)
// O modelo oficial fica no Drive como Apresentações Google (MIT007_modelo.pptx convertido).
// Para cada envio: copia o modelo, preenche, exporta PNG (corpo do e-mail) e PPTX (download) e apaga a cópia.
// Slides do modelo: 1º = Modelo I (fundo claro) | 2º = Modelo II (fundo escuro).
// =========================================================================
var ID_MODELO_MIT007 = "1zqie3-EzO19x7FQ9uNUQ5hDP7fn2Io_KkZGAEke2fZg"; // ID do Google Slides do modelo (o trecho entre /d/ e /edit no link)
var ANEXAR_PPTX_NO_EMAIL = false; // true = além da imagem no corpo, anexa o PPTX preenchido ao e-mail
var FONTE_MIT007 = "Verdana";

var STATUS_MIT007 = [ // [chave, rótulo, cor] - cores da legenda do modelo MIT007
  ["conforme", "Conforme planejado", "#00B050"], ["risco", "Em risco", "#FF9900"], ["impactado", "Impactado", "#FF0000"],
  ["finalizado", "Finalizado", "#0000FF"], ["naoIniciado", "Não iniciado", "#434343"]
];

/** Semáforo / status de risco da MIT013 -> item da legenda MIT007 (ou null se não reconhecer). */
function statusMit007_(valor) {
  const s = txt(valor), up = s.toUpperCase();
  if (!s || s === "-") return null;
  const k = /FINALIZ|CONCLU|ENCERRAD/.test(up) ? "finalizado"
    : /ATRASAD|CR[IÍ]TIC|PARADO|IMPACTAD/.test(up) || /🔴|🟠|🟥/.test(s) ? "impactado"
    : /ATEN[CÇ]|EM RISCO|ALERTA/.test(up) || /🟡|🟨/.test(s) ? "risco"
    : /PRAZO|CONTROLAD|CONFORME|EM DIA/.test(up) || /🟢|🟩|✅/.test(s) ? "conforme"
    : /NOVO|SEM ATUALIZ|N[AÃ]O INICIADO/.test(up) || /⚪/.test(s) ? "naoIniciado" : null;
  return STATUS_MIT007.find(x => x[0] === k) || null;
}

/** Cor para um semáforo (legenda MIT007; Baixo/Médio/Alto e verde/amarelo/vermelho também). */
function corMit007_(valor) {
  const s = statusMit007_(valor);
  return s ? s[2] : { verde: "#00B050", amarelo: "#FF9900", vermelho: "#FF0000" }[classificarSemaforo(valor)] || null;
}

const semEmoji_ = v => txt(v).replace(/^[^0-9A-Za-zÀ-ÿ]+/, "").trim() || "-";
const valorOuTraco_ = v => { const s = txt(v); return s && s !== "-" ? s : "-"; };

/** Indicadores do quadro INDICADORES: [rótulo, valor, cor do valor (opcional)]. 12 por tipo (2 linhas de 6). */
function indicadoresMit007_(d) {
  const bl = d._backlog || {}, pct = n => n === null || n === undefined || n === "" ? "-" : n + "%";
  const sem = (rot, v) => { const st = statusMit007_(v), t = semEmoji_(v); return [rot, t === "-" && st ? st[1] : t, corMit007_(v)]; }; // só emoji -> rótulo da legenda
  const vermelhoSe = n => Number(n) > 0 ? "#FF0000" : null;
  const backlog = bl.encontrado
    ? [["Backlog em aberto", bl.abertos], d.tipo === "BANCO_HORAS" ? ["Backlog prior. alta", bl.prioridadeAlta, vermelhoSe(bl.prioridadeAlta)] : ["Backlog atrasado", bl.atrasados, vermelhoSe(bl.atrasados)]]
    : [["Pendências abertas", d.pendenciasAbertas], ["Pendências críticas", d.pendenciasCriticas, vermelhoSe(d.pendenciasCriticas)]];
  if (d.tipo === "PROJETO") return [
    sem("Status geral", d.semaforoRealizado), ["Fase atual", d.faseAtual], ["Avanço realizado", pct(d.realizadoPct)], ["Avanço planejado", pct(d.planejadoPct)],
    ["Go Live", d.dataGoLive], ["Atualização", d.dataAtualizacao]
  ].concat(backlog, [sem("Risco aderência", d.riscoAd), sem("Risco integração", d.riscoInt), sem("Risco escopo", d.riscoEsc), sem("Risco financeiro", d.riscoFin)]);
  if (d.tipo === "BANCO_HORAS") {
    const uso = d._pctBH;
    return [
      sem("Status do progresso", d.riscoInt), ["Situação do banco", d.bhDataParada && d.bhDataParada !== "-" ? "Parado em " + d.bhDataParada : "Em andamento", d.bhDataParada && d.bhDataParada !== "-" ? "#FF0000" : "#00B050"],
      ["Contrato utilizado", pct(uso), uso > 100 ? "#FF0000" : uso >= 85 ? "#FF9900" : null], ["Total contrato", d.bhTotalContrato], ["Total utilizado", d.bhUtilizado], ["Saldo disponível", d.bhSaldo],
      ["Horas a consumir", d.horasTotais], ["Atualização", d.dataAtualizacao], ["Início vigência", d.dataInicio], ["Fim vigência", d.dataFim]
    ].concat(backlog);
  }
  return [
    sem("Status do progresso", d.riscoInt), sem("Risco de churn", d.riscoAd), ["Avanço realizado", pct(d.realizadoPct)], ["Avanço previsto", pct(d.planejadoPct)],
    ["Horas contratadas", d.horasTotais], ["Horas planejadas", d.horasPlanejadas], ["Horas realizadas", d.horasRealizadas], ["Atualização", d.dataAtualizacao],
    ["Início vigência", d.dataInicio], ["Fim vigência", d.dataFim]
  ].concat(backlog);
}

// ---- Desempenho: o slide é preenchido com UMA chamada à API do Slides (batchUpdate), e não célula a célula.
// A cópia preenchida fica numa pasta temporária: o preview exporta só o PNG; o PPTX é exportado ao clicar em "Baixar"
// e o envio reaproveita o PNG do preview (cache). Cópias com mais de TEMP_MIT007_MIN minutos são apagadas.
var TEMP_MIT007_MIN = 60, PROP_PASTA_TEMP_MIT007 = 'PASTA_TEMP_MIT007', PREFIXO_CACHE_PNG_MIT007 = 'mit007png_';
var EMU_POR_PT = 12700;

/** API do Slides: serviço avançado "Slides" se estiver ativado; senão REST com o token do script. */
function slidesApi_(id, requests) {
  if (typeof Slides !== 'undefined') return requests ? Slides.Presentations.batchUpdate({ requests: requests }, id) : Slides.Presentations.get(id);
  const r = UrlFetchApp.fetch("https://slides.googleapis.com/v1/presentations/" + id + (requests ? ":batchUpdate" : ""), {
    method: requests ? "post" : "get", contentType: "application/json", payload: requests ? JSON.stringify({ requests: requests }) : undefined,
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) throw new Error("API do Slides respondeu " + r.getResponseCode() + ": " + r.getContentText().slice(0, 300) +
    (r.getResponseCode() === 403 ? " (ative o serviço avançado 'Google Slides API' no editor: Serviços > +)" : ""));
  return JSON.parse(r.getContentText());
}

const rgb_ = hex => { const h = String(hex).replace('#', ''); return { opaqueColor: { rgbColor: { red: parseInt(h.substr(0, 2), 16) / 255, green: parseInt(h.substr(2, 2), 16) / 255, blue: parseInt(h.substr(4, 2), 16) / 255 } } }; };
const pt_ = n => ({ magnitude: n, unit: "PT" });

/** Texto da caixa (mesmos índices da API: UTF-16) e posição/tamanho em pt. */
function lerCaixaSlides_(el) {
  const tr = el.transform || {}, uni = tr.unit === "PT" ? 1 : 1 / EMU_POR_PT, w = el.size ? el.size.width.magnitude * (el.size.width.unit === "PT" ? 1 : 1 / EMU_POR_PT) : 0;
  const h = el.size ? el.size.height.magnitude * (el.size.height.unit === "PT" ? 1 : 1 / EMU_POR_PT) : 0;
  const texto = ((el.shape && el.shape.text && el.shape.text.textElements) || []).map(t => t.textRun ? t.textRun.content : t.autoText ? t.autoText.content : "").join("");
  return { id: el.objectId, texto: texto, esq: (tr.translateX || 0) * uni, topo: (tr.translateY || 0) * uni, larg: w * Math.abs(tr.scaleX || 1), alt: h * Math.abs(tr.scaleY || 1) };
}

/**
 * Requisições que trocam "Item1/Item2" pelos itens, mantendo marcador e estilo do modelo (o texto novo entra DENTRO
 * de "Item1", herdando a formatação dele). Reduz a fonte até caber (24 -> 10pt); se não couber, corta com "+ N item(ns)".
 * itens: [{ texto, destaque: [início, tamanho, cor] (opcional) }]
 */
function requisicoesListaMit007_(caixa, itens) {
  const s = caixa.texto, i1 = s.indexOf("Item1"), i2 = s.indexOf("Item2"), id = caixa.id;
  if (i1 === -1) return [];
  const larg = Math.max(100, caixa.larg - 38 - 96), alt = Math.max(30, caixa.alt - 38 - 62);
  const cabe = (linhas, tam) => linhas.reduce((h, l) => h + Math.max(1, Math.ceil(l.texto.length * tam * 0.6 / larg)) * tam * 1.2, 0) <= alt;
  let lista = itens.length ? itens.slice() : [{ texto: "Nenhum item informado no período." }];
  let tam = 24;
  while (tam > 10 && !cabe(lista, tam)) tam--;
  let fora = 0;
  const comAviso = () => fora ? lista.concat([{ texto: "+ " + fora + " item(ns) - ver MIT013" }]) : lista;
  while (lista.length > 1 && !cabe(comAviso(), tam)) { lista.pop(); fora++; }
  lista = comAviso();

  const novo = lista.map(l => l.texto.replace(/[\r\n]+/g, " ")).join("\n"), L = novo.length, faixa = (a, b) => ({ type: "FIXED_RANGE", startIndex: a, endIndex: b });
  const req = [];
  if (i2 > i1) req.push({ deleteText: { objectId: id, textRange: faixa(i1 + 5, i2 + 5) } });  // "\nItem2"
  req.push({ insertText: { objectId: id, insertionIndex: i1 + 1, text: novo } });                // "I" + novo + "tem1"
  req.push({ deleteText: { objectId: id, textRange: faixa(i1 + 1 + L, i1 + 5 + L) } });         // tira "tem1"
  req.push({ deleteText: { objectId: id, textRange: faixa(i1, i1 + 1) } });                     // tira "I"
  req.push({ updateTextStyle: { objectId: id, textRange: faixa(i1, i1 + L), style: { fontSize: pt_(tam) }, fields: "fontSize" } });
  let pos = i1;
  lista.forEach(l => {
    if (l.destaque && l.destaque[1] > 0) req.push({ updateTextStyle: { objectId: id, textRange: faixa(pos + l.destaque[0], pos + l.destaque[0] + l.destaque[1]),
      style: { foregroundColor: rgb_(l.destaque[2]), bold: true }, fields: "foregroundColor,bold" } });
    pos += l.texto.replace(/[\r\n]+/g, " ").length + 1;
  });
  return req;
}

/** Requisições do quadro INDICADORES: tabela (rótulo em cima, valor embaixo) dentro da área do modelo. */
function requisicoesIndicadoresMit007_(slideId, caixa, indicadores, escuro) {
  const COLS = 6, grupos = Math.ceil(indicadores.length / COLS), linhas = grupos * 2, margem = 24, topo = 70, id = "mit007_indicadores";
  const larg = caixa.larg - 2 * margem, alt = caixa.alt - topo - margem;
  const req = [{ createTable: { objectId: id, rows: linhas, columns: COLS, elementProperties: { pageObjectId: slideId,
    size: { width: pt_(larg), height: pt_(alt) }, transform: { scaleX: 1, scaleY: 1, translateX: caixa.esq + margem, translateY: caixa.topo + topo, unit: "PT" } } } }];
  for (let r = 0; r < linhas; r++) {
    const rotulo = r % 2 === 0;
    req.push({ updateTableRowProperties: { objectId: id, rowIndices: [r], tableRowProperties: { minRowHeight: pt_(alt / linhas) }, fields: "minRowHeight" } });
    req.push({ updateTableCellProperties: { objectId: id, tableRange: { location: { rowIndex: r, columnIndex: 0 }, rowSpan: 1, columnSpan: COLS },
      tableCellProperties: { tableCellBackgroundFill: { solidFill: { color: rgb_(rotulo ? (escuro ? "#1C3A4D" : "#F2F2F2") : "#FFFFFF").opaqueColor } }, contentAlignment: "MIDDLE" },
      fields: "tableCellBackgroundFill.solidFill.color,contentAlignment" } });
    for (let c = 0; c < COLS; c++) {
      const ind = indicadores[Math.floor(r / 2) * COLS + c];
      if (!ind) continue;
      const texto = rotulo ? ind[0].toUpperCase() : valorOuTraco_(ind[1]), cel = { rowIndex: r, columnIndex: c };
      const cor = rotulo ? (escuro ? "#FFFFFF" : "#434343") : (ind[2] || (escuro ? "#002233" : "#363636"));
      req.push({ insertText: { objectId: id, cellLocation: cel, text: texto, insertionIndex: 0 } });
      req.push({ updateTextStyle: { objectId: id, cellLocation: cel, textRange: { type: "ALL" },
        style: { fontFamily: FONTE_MIT007, fontSize: pt_(rotulo ? 13 : 20), bold: true, foregroundColor: rgb_(cor) }, fields: "fontFamily,fontSize,bold,foregroundColor" } });
      req.push({ updateParagraphStyle: { objectId: id, cellLocation: cel, textRange: { type: "ALL" }, style: { alignment: "CENTER" }, fields: "alignment" } });
    }
  }
  return req;
}

/** Preenche a cópia do modelo numa única chamada. Devolve o ID do slide que ficou. */
function preencherMit007_(presId, d, escuro) {
  const pres = slidesApi_(presId), slides = pres.slides || [], idx = escuro && slides.length > 1 ? 1 : 0, slide = slides[idx];
  const util = v => { const s = txt(v); return s && s !== "-" ? s : ""; };
  const caixas = {};
  (slide.pageElements || []).forEach(el => {
    if (!el.shape || !el.shape.text) return;
    const cx = lerCaixaSlides_(el), up = cx.texto.toUpperCase();
    if (up.indexOf("PANORAMA GERAL") !== -1) caixas.panorama = cx;
    else if (up.indexOf("RISCOS E DECIS") !== -1) caixas.riscos = cx;
    else if (up.indexOf("PRINCIPAIS ATIVIDADES") !== -1) caixas.proximos = cx;
    else if (up.trim() === "INDICADORES") caixas.indicadores = cx;
  });
  const faltando = ["panorama", "riscos", "proximos", "indicadores"].filter(k => !caixas[k]);
  if (faltando.length) throw new Error("O modelo da MIT007 mudou: não encontrei a(s) caixa(s) " + faltando.join(", ") + ".");

  const comData = (desc, extra) => ({ texto: desc + (util(extra) ? " (" + util(extra) + ")" : "") });
  const riscos = d.riscos.map(i => {
    const st = statusMit007_(i.status), rotulo = st ? st[1] : util(i.status), base = i.desc + (rotulo ? " - " : "");
    const it = comData(base + rotulo, i.data);
    if (rotulo) it.destaque = [base.length, rotulo.length, st ? st[2] : (escuro ? "#FFFFFF" : "#363636")];
    return it;
  });
  const req = slides.filter((s, i) => i !== idx).map(s => ({ deleteObject: { objectId: s.objectId } }))
    .concat([
      { replaceAllText: { containsText: { text: "{{nome_cliente}}", matchCase: true }, replaceText: util(d.cliente) || "Cliente", pageObjectIds: [slide.objectId] } },
      { replaceAllText: { containsText: { text: "{{nome_projeto}}", matchCase: true }, replaceText: util(d.tipo === "PROJETO" ? d.descricao : d.contrato) || nomeTipo(d.tipo), pageObjectIds: [slide.objectId] } }
    ])
    .concat(requisicoesListaMit007_(caixas.panorama, d.atividades.map(i => comData(i.desc, i.rot))))
    .concat(requisicoesListaMit007_(caixas.riscos, riscos))
    .concat(requisicoesListaMit007_(caixas.proximos, d.proximos.map(i => comData(i.desc, i.rot))))
    .concat(requisicoesIndicadoresMit007_(slide.objectId, caixas.indicadores, indicadoresMit007_(d), escuro));
  slidesApi_(presId, req);
  return slide.objectId;
}

// ---- Arquivos temporários
function pastaTempMit007_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(PROP_PASTA_TEMP_MIT007);
  if (id) try { const p = DriveApp.getFolderById(id); if (!p.isTrashed()) return p; } catch (e) {}
  const p = DriveApp.createFolder("MIT007 - arquivos temporários (Cockpit, pode apagar)");
  props.setProperty(PROP_PASTA_TEMP_MIT007, p.getId());
  return p;
}

/** Apaga as cópias antigas (o preview que ninguém enviou não fica acumulando no Drive). */
function limparTempMit007_(pasta) {
  const limite = Date.now() - TEMP_MIT007_MIN * 60000, it = pasta.getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < limite) try { f.setTrashed(true); } catch (e) {} }
}

/** Só aceita arquivos da pasta temporária da MIT007 (o ID vem do navegador). */
function arquivoTempMit007_(fileId) {
  const f = DriveApp.getFileById(String(fileId || "")), pasta = pastaTempMit007_().getId(), pais = f.getParents();
  let ok = false;
  while (pais.hasNext()) if (pais.next().getId() === pasta) ok = true;
  if (!ok || f.isTrashed()) throw new Error("A MIT007 gerada expirou. Feche e abra o preview de novo.");
  return f;
}

function apagarTempMit007_(fileId) {
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
  cacheRemove_(PREFIXO_CACHE_PNG_MIT007 + fileId);
}

function exportarMit007_(fileId, formato) {
  const opcoes = { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  const r = UrlFetchApp.fetch("https://docs.google.com/presentation/d/" + fileId + "/export/" + formato, opcoes);
  if (r.getResponseCode() === 200) return r.getBlob();
  if (formato === "png") { // reserva: miniatura em alta pela API do Slides
    const pres = slidesApi_(fileId), pageId = pres.slides[0].objectId;
    const t = UrlFetchApp.fetch("https://slides.googleapis.com/v1/presentations/" + fileId + "/pages/" + pageId +
      "/thumbnail?thumbnailProperties.mimeType=PNG&thumbnailProperties.thumbnailSize=LARGE", opcoes);
    if (t.getResponseCode() === 200) return UrlFetchApp.fetch(JSON.parse(t.getContentText()).contentUrl).getBlob();
  }
  throw new Error("Falha ao exportar a MIT007 (" + formato + ", HTTP " + r.getResponseCode() + "): " + r.getContentText().slice(0, 200));
}

function nomeArquivoMit007_(d) {
  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  return ("MIT007 - Status Report - " + (txt(d.cliente) || "Projeto") + (d.contrato && d.contrato !== "-" ? " - " + d.contrato : "") + " - " + hoje).replace(/[\\\/:*?"<>|]+/g, "-");
}

/** Copia o modelo para a pasta temporária, preenche e exporta o PNG. modelo: "claro" (Modelo I) | "escuro" (Modelo II). */
function criarMit007_(d, modelo) {
  if (!ID_MODELO_MIT007) throw new Error("Modelo da MIT007 não configurado: preencha ID_MODELO_MIT007 no code.gs com o ID do Google Slides do modelo.");
  const pasta = pastaTempMit007_();
  limparTempMit007_(pasta);
  const nome = nomeArquivoMit007_(d), copia = DriveApp.getFileById(ID_MODELO_MIT007).makeCopy(nome, pasta), id = copia.getId();
  try {
    preencherMit007_(id, d, modelo === "escuro");
    const png = exportarMit007_(id, "png").setName(nome + ".png");
    cachePut_(PREFIXO_CACHE_PNG_MIT007 + id, Utilities.base64Encode(png.getBytes()), TEMP_MIT007_MIN * 60);
    return { arquivo: id, nome: nome, png: png };
  } catch (e) { apagarTempMit007_(id); throw e; }
}

/**
 * Rode UMA vez no editor (com a conta que executa o Web App) para autorizar Slides + Drive + Gmail + chamadas externas.
 * Também confere se o ID_MODELO_MIT007 aponta para um Google Slides acessível e se a API do Slides responde.
 */
function autorizarMit007() {
  soEditor_();
  const arq = DriveApp.getFileById(ID_MODELO_MIT007), pres = slidesApi_(ID_MODELO_MIT007);
  SlidesApp.openById(ID_MODELO_MIT007);
  GmailApp.getAliases();
  pastaTempMit007_();
  const msg = "Autorização OK. Modelo: '" + arq.getName() + "' (" + arq.getMimeType() + ") com " + (pres.slides || []).length + " slide(s). API do Slides: " +
    (typeof Slides !== 'undefined' ? "serviço avançado" : "REST");
  console.log(msg);
  return msg;
}

/** Chamado pelo site ao escolher "MIT007": imagem para o preview + ID da cópia (para baixar o PPTX e enviar sem gerar de novo). */
function gerarMit007(ref, modelo) {
  const u = exigirProjeto_(ref), d = coletarDadosMIT_(ref), r = criarMit007_(d, modelo);
  CacheService.getScriptCache().put(PREFIXO_DONO_MIT007 + r.arquivo, u.email, TEMP_MIT007_MIN * 60); // só quem gerou baixa/envia esta cópia
  return { png: Utilities.base64Encode(r.png.getBytes()), arquivo: r.arquivo, nome: r.nome, emails: d.email };
}

var PREFIXO_DONO_MIT007 = 'mit007dono_';
const donoTempMit007_ = (arquivo, u) => CacheService.getScriptCache().get(PREFIXO_DONO_MIT007 + String(arquivo || '')) === u.email;

/** Botão "Baixar PPTX": exporta a cópia já preenchida no preview. */
function baixarPptxMit007(arquivo) {
  const u = exigirUsuario_();
  if (!donoTempMit007_(arquivo, u)) throw new Error("A MIT007 gerada expirou. Feche e abra o preview de novo.");
  const f = arquivoTempMit007_(arquivo);
  return { pptx: Utilities.base64Encode(exportarMit007_(f.getId(), "pptx").getBytes()), nome: f.getName() };
}

/** PNG para o e-mail: o mesmo do preview (cache ou nova exportação da cópia); sem cópia válida, gera de novo. */
function pngParaEnvioMit007_(d, modelo, arquivo) {
  if (arquivo) try {
    const f = arquivoTempMit007_(arquivo), b64 = cacheGet_(PREFIXO_CACHE_PNG_MIT007 + f.getId());
    const png = b64 ? Utilities.newBlob(Utilities.base64Decode(b64), "image/png", f.getName() + ".png") : exportarMit007_(f.getId(), "png");
    return { arquivo: f.getId(), nome: f.getName(), png: png };
  } catch (e) { console.log("MIT007 do preview indisponível, gerando de novo: " + e.message); }
  return criarMit007_(d, modelo);
}

// =========================================================================
// ACESSOS, PERFIS E CADASTRO DE PROJETOS (mesmo modelo da Central de Apoio ao CP)
//  - Só entra quem um admin cadastrou na aba "Acessos"; a pessoa é reconhecida pela conta Google (sem senha).
//    Cada convite chega por e-mail com o link do Cockpit.
//  - Cargos: ADMIN = vê todos os projetos e abre "Configurações de Admin" (com senha);
//            GPP   = vê os próprios projetos e os dos CPs vinculados a ele;
//            CP e OUTROS = só os próprios projetos.
//  - "Próprios" = vínculos ATIVOS na aba "Vínculos": quem cadastrou o projeto ou recebeu liberação de um admin.
//  - Implantação: "Executar como: Eu" e "Quem pode acessar: qualquer pessoa da organização" (só assim o Google
//    informa o e-mail de quem abriu).
//  - O 1º acesso da conta dona do script vira o primeiro ADMIN automaticamente; a senha de admin é criada por ele
//    na própria tela e fica só como hash nas Propriedades do script (nunca no código nem no navegador).
//    Esqueceu a senha? Rode redefinirSenhaAdmin() no editor: o próximo admin a entrar cria outra.
// =========================================================================
var ABA_ACESSOS = 'Acessos', ABA_VINCULOS = 'Vínculos', ABA_LOG = 'Log';
var CAB_ACESSOS = ['ID', 'NOME', 'E-MAIL', 'CARGO', 'ATIVO', 'GPP (ID)', 'CRIADO EM', 'CRIADO POR', 'ÚLTIMO ACESSO', 'CONVITE', 'VALORES', 'VISUALIZAÇÃO'];
var MODOS_VISUAL = ['auto', 'cards', 'lista']; // como cada pessoa vê as tabelas (coluna VISUALIZAÇÃO; vazio = auto)
var CAB_VINCULOS = ['ID MIT013', 'E-MAIL', 'STATUS', 'ORIGEM', 'POR', 'EM'];
var CAB_LOG = ['DATA', 'USUÁRIO', 'AÇÃO', 'DETALHE'];
var CARGOS = ['ADMIN', 'GPP', 'CP', 'OUTROS'];
var CABECALHO_P4_NOVAS = ['PAINEL PENDÊNCIAS', 'CADASTRADO POR', 'CADASTRADO EM'];
var PROP_VERSAO_ACESSOS = 'VERSAO_ACESSOS', PROP_ADMIN_HASH = 'ADMIN_HASH', PROP_ADMIN_SALT = 'ADMIN_SALT';
var CACHE_ACESSOS = 'acessos_v1', CACHE_VINCULOS = 'vinculos_v1', CACHE_ACESSOS_SEG = 300;
var SESSAO_ADMIN_SEG = 6 * 3600, MAX_TENTATIVAS_ADMIN = 5, BLOQUEIO_ADMIN_SEG = 300, SENHA_ADMIN_MIN = 8;
var NOME_APP = 'Cockpit - Serviços São Paulo';
var LOG_MAX_LINHAS = 5000;

// ---- Utilitários
function emailGoogle_() { try { return txt(Session.getActiveUser().getEmail()).toLowerCase(); } catch (e) { return ''; } }
function emailDono_() { try { return txt(Session.getEffectiveUser().getEmail()).toLowerCase(); } catch (e) { return ''; } }

/** Funções de manutenção: só pelo editor do Apps Script (ou pelo site, na conta dona do script). */
function soEditor_() {
  const quem = emailGoogle_();
  if (!quem || quem !== emailDono_()) throw new Error("Função de manutenção: rode pelo editor do Apps Script.");
}

const seguro_ = v => typeof v === 'string' && /^[=+@]/.test(v) ? "'" + v : v; // texto nunca vira fórmula
const novoId_ = () => Utilities.getUuid().replace(/-/g, '').slice(0, 10);
const ativo_ = v => v === true || ['TRUE', 'SIM', 'S', '1', 'X', 'VERDADEIRO', 'ATIVO'].indexOf(txt(v).toUpperCase()) > -1;
const emailValido_ = e => /^[^\s@,;|]+@[^\s@,;|]+\.[^\s@,;|]+$/.test(e);

/** Só o ID da planilha: aceita o link do Google Sheets (/spreadsheets/d/ID) ou o próprio ID. */
function idPlanilha_(v) {
  const s = txt(v), m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,})/) || s.match(/^([a-zA-Z0-9_-]{25,})$/);
  return m ? m[1] : '';
}

function linkOpcional_(v, rotulo) {
  const s = txt(v);
  if (!s) return '';
  if (!/^https:\/\/\S+$/i.test(s)) throw new Error(rotulo + " inválido: use um endereço que comece com https://");
  return s.slice(0, 1000);
}

function normalizarEmails_(texto) {
  const validos = [], invalidos = [];
  String(texto || '').split(/[\s,;]+/).forEach(e => {
    e = e.trim().toLowerCase();
    if (!e) return;
    if (!emailValido_(e)) invalidos.push(e); else if (validos.indexOf(e) < 0) validos.push(e);
  });
  return { validos: validos, invalidos: invalidos };
}

/** Trava das abas Acessos/Vínculos (a trava do script fica com a sincronização, que pode levar minutos). */
function comTrava_(fn) {
  let l = null;
  try { l = LockService.getDocumentLock(); } catch (e) {}
  if (!l) return dentroDaTrava_(fn);
  if (!l.tryLock(15000)) throw new Error("O sistema está ocupado. Tente novamente em instantes.");
  try { return dentroDaTrava_(fn); } finally { l.releaseLock(); }
}
function dentroDaTrava_(fn) {
  const primeira = !MEMO_.trava;
  if (primeira) { MEMO_.tocadas = {}; MEMO_.cache = {}; }
  MEMO_.trava++;
  try { return fn(); }
  finally {
    MEMO_.trava--;
    if (primeira) {
      abaDoCache_('');
      const cacheadas = {};
      Object.keys(CACHE_POR_ABA_).forEach(k => { cacheadas[CACHE_POR_ABA_[k]] = 1; });
      const mexidas = Object.keys(MEMO_.tocadas).filter(a => cacheadas[a]);
      MEMO_.tocadas = {};
      if (mexidas.length) {
        try { SpreadsheetApp.flush(); } catch (e) {} // grava antes de mudar a versão (e antes de soltar a trava)
        novaVersaoAbas_(mexidas);
      }
    }
  }
}

function abaCockpit_(nome, cab) {
  if (MEMO_.trava) MEMO_.tocadas[nome] = 1;
  const m = MEMO_.abas[nome];
  if (m && m.n >= cab.length) return m.sh;
  const ss = getPlanilhaMatriz();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#002233').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  } else {
    // Coluna nova no código (ex.: VALOR HORA, VALORES): o cabeçalho ganha a coluna sozinho, sem mexer nos dados.
    const lc = sh.getLastColumn();
    if (lc < cab.length) sh.getRange(1, lc + 1, 1, cab.length - lc).setValues([cab.slice(lc)]).setFontWeight('bold').setBackground('#002233').setFontColor('#ffffff');
  }
  MEMO_.abas[nome] = { sh: sh, n: cab.length };
  return sh;
}

/** Apaga linhas (números da planilha) de baixo para cima, juntando as vizinhas numa chamada só. */
function apagarLinhas_(sh, linhas) {
  const l = linhas.filter((x, i, a) => x > 1 && a.indexOf(x) === i).sort((a, b) => b - a);
  for (let i = 0; i < l.length;) {
    let j = i;
    while (j + 1 < l.length && l[j + 1] === l[j] - 1) j++;
    sh.deleteRows(l[j], i === j ? 1 : j - i + 1);
    i = j + 1;
  }
  return l.length;
}
/** Regrava linhas inteiras: pares [linha da planilha, valores]; vizinhas vão numa chamada só. */
function gravarLinhas_(sh, pares, nCols) {
  const p = pares.slice().sort((a, b) => a[0] - b[0]);
  for (let i = 0; i < p.length;) {
    let j = i;
    while (j + 1 < p.length && p[j + 1][0] === p[j][0] + 1) j++;
    sh.getRange(p[i][0], 1, j - i + 1, nCols).setValues(p.slice(i, j + 1).map(x => x[1]));
    i = j + 1;
  }
}

function registrarLog_(acao, detalhe) {
  try {
    const sh = abaCockpit_(ABA_LOG, CAB_LOG);
    sh.appendRow([new Date(), emailGoogle_() || 'sistema', acao, seguro_(String(detalhe || '').slice(0, 500))]);
    const excesso = sh.getLastRow() - 1 - LOG_MAX_LINHAS;
    if (excesso > 0) sh.deleteRows(2, excesso);
  } catch (e) {} // o log nunca interrompe a operação
}

// ---- Leitura das abas (com cache; toda gravação limpa o cache e muda a versão que o site consulta)
function lerAcessos_() {
  const sh = abaCockpit_(ABA_ACESSOS, CAB_ACESSOS), n = sh.getLastRow();
  if (n < 2) return [];
  const tz = Session.getScriptTimeZone(), fmt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm') : txt(v);
  return sh.getRange(2, 1, n - 1, CAB_ACESSOS.length).getValues().map((r, i) => ({
    _row: i + 2, id: txt(r[0]), nome: txt(r[1]), email: txt(r[2]).toLowerCase(),
    cargo: CARGOS.indexOf(txt(r[3]).toUpperCase()) > -1 ? txt(r[3]).toUpperCase() : 'CP',
    ativo: ativo_(r[4]), gppId: txt(r[5]), criadoEm: fmt(r[6]), criadoPor: txt(r[7]), ultimoAcesso: fmt(r[8]), convite: txt(r[9]),
    valores: ativo_(r[10]), // pode abrir a tela de valores (e ver/editar o valor hora dos recursos)
    visual: MODOS_VISUAL.indexOf(txt(r[11]).toLowerCase()) > -1 ? txt(r[11]).toLowerCase() : 'auto'
  })).filter(a => a.email);
}

function lerVinculos_() {
  const sh = abaCockpit_(ABA_VINCULOS, CAB_VINCULOS), n = sh.getLastRow();
  if (n < 2) return [];
  const tz = Session.getScriptTimeZone(), fmt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm') : txt(v);
  return sh.getRange(2, 1, n - 1, CAB_VINCULOS.length).getValues().map((r, i) => ({
    _row: i + 2, mitId: txt(r[0]), email: txt(r[1]).toLowerCase(), status: txt(r[2]).toUpperCase() === 'PENDENTE' ? 'PENDENTE' : 'ATIVO',
    origem: txt(r[3]), por: txt(r[4]), em: fmt(r[5])
  })).filter(v => v.mitId && v.email);
}

function lerComCache_(chave, ler) {
  if (MEMO_.cache[chave]) return MEMO_.cache[chave];
  const aba = abaDoCache_(chave), k = aba ? chave + '@' + versaoAba_(aba) : chave; // versão lida ANTES dos dados
  const bruto = cacheGet_(k);
  if (bruto) try { return (MEMO_.cache[chave] = JSON.parse(bruto)); } catch (e) {}
  const lista = ler();
  cachePut_(k, JSON.stringify(lista), CACHE_ACESSOS_SEG);
  if (!MEMO_.trava) MEMO_.cache[chave] = lista;
  return lista;
}
const acessosRapido_ = () => lerComCache_(CACHE_ACESSOS, lerAcessos_);
const vinculosRapido_ = () => lerComCache_(CACHE_VINCULOS, lerVinculos_);

function acessosMudaram_() {
  cacheRemove_(CACHE_ACESSOS);
  cacheRemove_(CACHE_VINCULOS);
  PropertiesService.getScriptProperties().setProperty(PROP_VERSAO_ACESSOS, String(Date.now()));
}

/** { idMIT013: true } dos vínculos ATIVOS da pessoa. */
function vinculosDe_(email) {
  const m = {};
  vinculosRapido_().forEach(v => { if (v.email === email && v.status === 'ATIVO') m[v.mitId] = true; });
  return m;
}

/** null = vê tudo (ADMIN). Senão { idMIT013: 1 } do que a pessoa pode ver (GPP inclui os CPs vinculados a ele). */
function projetosVisiveis_(u) {
  if (u.cargo === 'ADMIN') return null;
  const emails = {};
  emails[u.email] = 1;
  if (u.cargo === 'GPP') acessosRapido_().forEach(a => { if (a.gppId === u.id && a.ativo) emails[a.email] = 1; });
  const vis = {};
  vinculosRapido_().forEach(v => { if (v.status === 'ATIVO' && emails[v.email]) vis[v.mitId] = 1; });
  return vis;
}

/** A pessoa vê o projeto (vis = projetosVisiveis_)? O complementar segue o projeto principal dele. */
function podeVerProjeto_(vis, id, compl) {
  if (!vis || vis[id]) return true;
  const c = (compl || complementaresPorId_())[id];
  return !!(c && vis[c.principal]);
}

/** Pode abrir a tela de valores (e ver/editar valor hora)? Conferido no servidor a cada chamada. */
function exigirValores_() {
  const u = exigirUsuario_();
  if (!u.valores) throw new Error("Você não tem acesso à tela de valores. Peça a um administrador.");
  return u;
}

// ---- Quem está acessando
/** status: ok | sem_email (o Google não informou a conta) | sem_acesso (não cadastrado) | inativo */
function identificar_() {
  const email = emailGoogle_();
  if (!email) return { status: 'sem_email' };
  const lista = acessosRapido_();
  let a = lista.find(x => x.email === email);
  if (!a && email === emailDono_() && !lista.some(x => x.cargo === 'ADMIN')) a = criarPrimeiroAdmin_(email);
  if (!a) return { status: 'sem_acesso', email: email };
  if (!a.ativo) return { status: 'inativo', email: email };
  return { status: 'ok', usuario: a };
}

function criarPrimeiroAdmin_(email) {
  return comTrava_(() => {
    const atual = lerAcessos_();
    const ja = atual.find(x => x.email === email);
    if (ja || atual.some(x => x.cargo === 'ADMIN')) return ja || null;
    const nome = email.split('@')[0].replace(/[._]+/g, ' ').replace(/\b\w/g, c => c.toUpperCase());
    abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).appendRow([novoId_(), nome, email, 'ADMIN', true, '', new Date(), 'automático (dono do script)', '', '']);
    acessosMudaram_();
    registrarLog_('Primeiro admin criado', email);
    return lerAcessos_().find(x => x.email === email) || null;
  });
}

function exigirUsuario_() {
  const r = identificar_();
  if (r.status === 'ok') return r.usuario;
  throw new Error(r.status === 'sem_email' ? "Não foi possível identificar sua conta Google. Abra o Cockpit com a sua conta TOTVS."
    : r.status === 'inativo' ? "Seu acesso ao Cockpit está desativado. Fale com um administrador."
    : "Seu acesso ao Cockpit ainda não foi liberado. Fale com um administrador.");
}

/** Confere se a pessoa pode ver o projeto ({ id } vindo do site). Devolve o usuário. */
function exigirProjeto_(ref) {
  const u = exigirUsuario_(), id = ref && typeof ref === 'object' ? txt(ref.id) : '';
  if (!id) throw new Error("Projeto não informado. Atualize a página e tente de novo.");
  const vis = projetosVisiveis_(u);
  if (vis && !vis[id]) throw new Error("Você não tem acesso a este projeto.");
  return u;
}

function marcarUltimoAcesso_(u) {
  const cache = CacheService.getScriptCache(), chave = 'ultacesso_' + u.email;
  if (cache.get(chave)) return;
  try {
    abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).getRange(u._row, 9).setValue(new Date());
    cache.put(chave, '1', 6 * 3600);
  } catch (e) {}
}

/** Chamado pelo site ao abrir: quem é a pessoa e, se tiver acesso, os projetos dela. */
function iniciarCockpit() {
  const r = identificar_();
  if (r.status !== 'ok') {
    if (r.status === 'sem_acesso') registrarNegado_(r.email);
    const admins = r.status === 'sem_email' ? [] : acessosRapido_().filter(a => a.cargo === 'ADMIN' && a.ativo).map(a => ({ nome: a.nome, email: a.email }));
    return { status: r.status, email: r.email || '', admins: admins };
  }
  const u = r.usuario;
  marcarUltimoAcesso_(u);
  return { status: 'ok', usuario: { nome: u.nome, email: u.email, cargo: u.cargo, valores: !!u.valores, visual: u.visual || 'auto' }, contaServidor: emailDono_(), dados: getProjetosCompacto() };
}

/** Guarda como a pessoa prefere ver as tabelas (auto | cards | lista): vale nos próximos acessos, em qualquer computador. */
function preferenciaSalvarVisual(modo) {
  const u = exigirUsuario_(), m = txt(modo).toLowerCase();
  if (MODOS_VISUAL.indexOf(m) < 0) throw new Error("Modo de visualização inválido.");
  comTrava_(() => {
    const a = lerAcessos_().find(x => x.email === u.email);
    if (a) abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).getRange(a._row, 12).setValue(m);
  });
  cacheRemove_(CACHE_ACESSOS); // só a lista em cache; não muda a versão dos acessos (ninguém precisa recarregar)
  return m;
}

// ---- Planilha da pessoa
/**
 * A MIT013 precisa estar compartilhada com a pessoa (dono, editor, leitor ou acesso geral da organização):
 * assim ninguém cadastra a MIT013 de outro CP só porque a conta do Cockpit consegue abrir.
 */
function exigirPlanilhaDaPessoa_(id, email) {
  const f = DriveApp.getFileById(id);
  let dono = null;
  try { dono = f.getOwner(); } catch (e) {}
  if (!dono) return; // Drive compartilhado: os membros da pasta não aparecem na lista de editores
  const pessoas = [];
  try { pessoas.push(dono.getEmail()); } catch (e) {}
  try { f.getEditors().forEach(p => pessoas.push(p.getEmail())); } catch (e) {}
  try { f.getViewers().forEach(p => pessoas.push(p.getEmail())); } catch (e) {}
  if (pessoas.some(p => txt(p).toLowerCase() === email)) return;
  try {
    const ac = f.getSharingAccess();
    if (ac === DriveApp.Access.DOMAIN || ac === DriveApp.Access.DOMAIN_WITH_LINK || ac === DriveApp.Access.ANYONE || ac === DriveApp.Access.ANYONE_WITH_LINK) return;
  } catch (e) {}
  throw new Error("Esta MIT013 não está compartilhada com você (" + email + "). Peça ao dono da planilha para compartilhá-la com você e tente de novo.");
}

/** Abre a MIT013 com a conta do Cockpit, com mensagem clara para cada problema. */
function abrirMit013_(id) {
  const conta = emailDono_() || "a conta que publicou o Cockpit";
  let f;
  try { f = DriveApp.getFileById(id); }
  catch (e) {
    throw new Error("Não consegui acessar esta planilha. Confira se o link está certo e se a MIT013 está compartilhada (Leitor já basta) com " + conta + ".");
  }
  if (f.isTrashed()) throw new Error("Esta planilha está na lixeira do Google Drive.");
  const tipo = f.getMimeType();
  if (tipo !== MimeType.GOOGLE_SHEETS) {
    throw new Error(/sheet|excel/i.test(tipo)
      ? "Esta MIT013 está em formato Excel. Abra no Google Sheets, use Arquivo > Salvar como Planilhas Google e cadastre o link da nova planilha."
      : "O link não é de uma planilha do Google Sheets.");
  }
  try { return SpreadsheetApp.openById(id); }
  catch (e) { throw new Error("Não consegui abrir esta planilha com a conta do Cockpit (" + conta + "). Compartilhe a MIT013 com ela (Leitor já basta)."); }
}

/** Estilo da MIT013 pelo mapeamento existente; sem as abas TAP/TAB e Input/Status não é uma MIT013 reconhecida. */
function reconhecerMit013_(ss) {
  const nomes = ss.getSheets().map(a => a.getName()), refs = localizarAbas(nomes);
  const temInput = refs.nomes.some(n => n.indexOf("INPUT") !== -1 || n.indexOf("STATUS") !== -1);
  const faltam = [];
  if (!refs.tap) faltam.push("a aba TAP/TAB");
  if (!temInput) faltam.push("a aba Input (Status Report)");
  if (faltam.length) throw new Error("Não reconheci o estilo desta MIT013: não encontrei " + faltam.join(" nem ") +
    ". Confira se o link é de uma MIT013 (Implantação Tradicional, Serviço Recorrente ou Banco de Horas). Abas encontradas: " + nomes.join(", ") + ".");
}

// ---- Página4: colunas novas e gravação
function colunasPagina4_(aba4) {
  const ultC = Math.max(aba4.getLastColumn(), 1);
  let cab = aba4.getRange(1, 1, 1, ultC).getDisplayValues()[0].map(h => txt(h).toUpperCase());
  const faltam = CABECALHO_P4_NOVAS.filter(h => cab.indexOf(h) === -1);
  if (faltam.length) {
    if (aba4.getMaxColumns() < cab.length + faltam.length) aba4.insertColumnsAfter(aba4.getMaxColumns(), cab.length + faltam.length - aba4.getMaxColumns());
    aba4.getRange(1, cab.length + 1, 1, faltam.length).setValues([faltam]).setFontWeight('bold');
    cab = cab.concat(faltam);
  }
  const col = termo => cab.findIndex(h => h.indexOf(termo) !== -1);
  return { total: cab.length, mit: col('MIT013'), drive: col('DRIVE'), email: col('EMAIL'), painel: col('PAINEL'), por: col('CADASTRADO POR'), em: col('CADASTRADO EM') };
}

function acrescentarPagina4_(aba4, e, por) {
  const c = colunasPagina4_(aba4), linha = new Array(c.total).fill('');
  [[c.mit, e.link], [c.drive, e.drive], [c.email, e.email], [c.painel, e.painel], [c.por, por], [c.em, new Date()]]
    .forEach(x => { if (x[0] > -1) linha[x[0]] = seguro_(x[1]); });
  aba4.appendRow(linha);
}

/** Reescreve a Página6 alinhada com a Página4, reaproveitando o que já foi lido (sem abrir outras MIT013). campos = leitura nova do projeto id. */
function gravarProjetoNaPagina6_(id, campos) {
  const ss = getPlanilhaMatriz(), aba4 = ss.getSheetByName('Página4'), aba6 = ss.getSheetByName('Página6') || ss.insertSheet('Página6');
  const anteriores = lerLinhasAnterioresPagina6_(aba6), entradas = lerEntradasPagina4_(aba4);
  if (typeof entradas === 'string') throw new Error(entradas);
  const linhas = entradas.map(e => linhaComAnterior_(e, e.id ? anteriores.porId[e.id] : null));
  const i = entradas.findIndex(e => e.id === id);
  if (i > -1 && campos) {
    const nova = linhaPagina6_(campos, entradas[i]);
    nova[COL_SYNC_MOD] = buscarDatasModificacao_([id])[id] || '';
    nova[COL_SYNC_LIDO] = new Date().toISOString();
    linhas[i] = nova;
  }
  gravarPagina6_(aba6, linhas);
}

/** Executa com a trava da sincronização (que reescreve a Página6). Devolve false se não conseguiu a trava a tempo. */
function comTravaBase_(fn, esperaMs) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(esperaMs || 30000)) return false;
  try { fn(); return true; } finally { lock.releaseLock(); }
}

// ---- Vínculos pessoa x projeto
function gravarVinculo_(mitId, email, status, origem, por) {
  comTrava_(() => {
    const sh = abaCockpit_(ABA_VINCULOS, CAB_VINCULOS), v = lerVinculos_().find(x => x.mitId === mitId && x.email === email);
    if (v) sh.getRange(v._row, 3, 1, 4).setValues([[status, seguro_(origem), por, new Date()]]);
    else sh.appendRow([mitId, email, status, seguro_(origem), por, new Date()]);
  });
  acessosMudaram_();
}

function removerVinculos_(filtro) {
  let n = 0;
  comTrava_(() => {
    const sh = abaCockpit_(ABA_VINCULOS, CAB_VINCULOS);
    n = apagarLinhas_(sh, lerVinculos_().filter(filtro).map(v => v._row));
  });
  if (n) acessosMudaram_();
  return n;
}

// =========================================================================
// CP: CADASTRO, EDIÇÃO E REMOÇÃO DE PROJETOS (chamados pelo site)
// =========================================================================
// =========================================================================
// PROJETOS COMPLEMENTARES (cliente com mais de um contrato)
//  Ao cadastrar uma MIT013 de um cliente que já tem projeto com outro código, o site pergunta se é um projeto novo.
//  "Não" = complementar: fica só na aba "Complementares" (ID da MIT013, código, cliente e o projeto principal).
//  Não entra na Página4: não vira card, a MIT013 dele não é sincronizada e nenhum outro dado é lido.
//  Serve para receber horas no planejamento de agenda; quem vê o principal vê o complementar.
// =========================================================================
var ABA_COMPLEMENTARES = 'Complementares';
var CAB_COMPLEMENTARES = ['ID MIT013', 'CÓDIGO', 'CLIENTE', 'CÓDIGO CLIENTE', 'PRINCIPAL (ID MIT013)', 'CADASTRADO POR', 'CADASTRADO EM'];
var CACHE_COMPLEMENTARES = 'complementares_v1';

function lerComplementares_() {
  const sh = abaCockpit_(ABA_COMPLEMENTARES, CAB_COMPLEMENTARES), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, CAB_COMPLEMENTARES.length).getValues().map((r, i) => ({
    _row: i + 2, id: txt(r[0]), codigo: txt(r[1]), cliente: txt(r[2]), codigoCliente: txt(r[3]), principal: txt(r[4])
  })).filter(c => c.id && c.principal);
}
const complementaresRapido_ = () => lerComCache_(CACHE_COMPLEMENTARES, lerComplementares_);
function complementaresPorId_() { const m = {}; complementaresRapido_().forEach(c => { m[c.id] = c; }); return m; }

/** Código do contrato do projeto (o que diferencia dois projetos do mesmo cliente). */
function codigoProjeto_(p) {
  const c = txt(p.contrato).split(' / ')[0].trim();
  return c && c !== '-' ? c : (txt(p.codigoPsa) && txt(p.codigoPsa) !== '-' ? txt(p.codigoPsa) : '-');
}

/** Mesmo cliente: pelo código do cliente quando os dois têm; senão pelo nome (sem acento, maiúsculas e espaços). */
function mesmoCliente_(a, b) {
  const cod = v => { const s = txt(v); return s && s !== '-' ? s.toUpperCase() : ''; };
  if (cod(a.codigoCliente) && cod(b.codigoCliente)) return cod(a.codigoCliente) === cod(b.codigoCliente);
  const n = v => { const s = normNome_(v); return s && s !== '-' ? s : ''; };
  return !!n(a.cliente) && n(a.cliente) === n(b.cliente);
}

/** Projetos principais (da base) do mesmo cliente com outro código. */
function projetosDoMesmoCliente_(campos, id) {
  const codigo = codigoProjeto_(campos);
  return getProjetos_().filter(p => {
    const pid = extrairIDLimpo(p.mit013);
    return pid && pid !== id && mesmoCliente_(p, campos) && codigoProjeto_(p) !== codigo;
  }).map(p => ({ id: extrairIDLimpo(p.mit013), codigo: codigoProjeto_(p), cliente: txt(p.cliente), descricao: txt(p.descricao), tipo: nomeTipo(p.tipo) }));
}

function nomeComplementar_(c) { return (c.cliente && c.cliente !== '-' ? c.cliente : 'Complementar') + ' (' + c.codigo + ')'; }

/** Grava o complementar (só identificação + vínculo ao principal). */
function cadastrarComplementar_(u, id, campos, principal) {
  const c = { id: id, codigo: codigoProjeto_(campos), cliente: txt(campos.cliente), codigoCliente: txt(campos.codigoCliente), principal: principal.id };
  comTrava_(() => {
    if (lerComplementares_().some(x => x.id === id)) throw new Error("Esta MIT013 já está cadastrada como projeto complementar.");
    abaCockpit_(ABA_COMPLEMENTARES, CAB_COMPLEMENTARES).appendRow([id, seguro_(c.codigo), seguro_(c.cliente), seguro_(c.codigoCliente), principal.id, u.email, new Date()]);
  });
  cacheRemove_(CACHE_COMPLEMENTARES);
  cacheRemove_(PREFIXO_CACHE_MIT + id); // nada do complementar fica guardado além da identificação
  registrarLog_('Projeto complementar cadastrado', u.email + ' · ' + nomeComplementar_(c) + ' → principal ' + principal.codigo + ' · ' + id);
  let msg = "Contrato " + c.codigo + " cadastrado como complementar de " + principal.codigo + " (" + principal.cliente + "). Ele não tem card: use-o no Planejamento de agendas.";
  // Quem cadastrou só usa o complementar se enxergar o principal: se não enxerga, segue a regra de projeto existente
  if (!podeVerProjeto_(projetosVisiveis_(u), principal.id, {})) msg += " " + projetoExistente_(u, principal.id).msg;
  return { tipo: 'ok', aba: '', complementar: true, msg: msg };
}

/** Admin: desfaz um complementar (as horas já lançadas nele continuam na aba Agendas). */
function adminExcluirComplementar(token, id) {
  exigirAdmin_(token);
  id = txt(id);
  let c = null;
  comTrava_(() => {
    c = lerComplementares_().find(x => x.id === id);
    if (!c) throw new Error("Complementar não encontrado.");
    abaCockpit_(ABA_COMPLEMENTARES, CAB_COMPLEMENTARES).deleteRow(c._row);
  });
  cacheRemove_(CACHE_COMPLEMENTARES);
  registrarLog_('Projeto complementar excluído', nomeComplementar_(c) + ' · ' + id);
  const r = adminDados(token);
  r.aviso = "Complementar " + c.codigo + " excluído. A MIT013 pode ser cadastrada de novo.";
  return r;
}

/**
 * d: { mit013 (obrigatório), drive, painel, emails, decisao?, principal? }.
 * Cliente que já tem projeto com outro código: devolve { tipo: 'pergunta', candidatos } e o site chama de novo com
 * decisao = 'novo' (projeto independente) ou 'complementar' (+ principal = ID do projeto principal).
 * Devolve { tipo: 'ok' | 'aviso', msg, aba } (aba = tipo do projeto, para o site abrir a aba certa).
 */
function projetoCadastrar(d) {
  const u = exigirUsuario_();
  d = d || {};
  const id = idPlanilha_(d.mit013);
  if (!id) throw new Error("Link da MIT013 inválido. Abra a MIT013 no Google Sheets e copie o endereço da barra do navegador (começa com https://docs.google.com/spreadsheets/d/...).");
  const drive = linkOpcional_(d.drive, "Link do Drive"), painel = linkOpcional_(d.painel, "Link do painel de pendências");
  const em = normalizarEmails_(d.emails);
  if (em.invalidos.length) throw new Error("E-mail(s) inválido(s): " + em.invalidos.join(", "));
  const decisao = txt(d.decisao);
  if (decisao && ['novo', 'complementar'].indexOf(decisao) < 0) throw new Error("Resposta inválida. Atualize a página e tente de novo.");

  const jaCompl = complementaresPorId_()[id];
  if (jaCompl) return { tipo: 'aviso', aba: '', msg: "Esta MIT013 já está cadastrada como contrato complementar (" + jaCompl.codigo + "). Ela aparece no Planejamento de agendas." };

  const aba4 = getPlanilhaMatriz().getSheetByName('Página4');
  if (!aba4) throw new Error("Aba 'Página4' não encontrada na planilha base.");
  const existe = () => { const ent = lerEntradasPagina4_(aba4); return typeof ent !== 'string' && ent.some(e => e.id === id); };
  if (existe()) return projetoExistente_(u, id);

  const ss = abrirMit013_(id);
  if (u.cargo !== 'ADMIN') exigirPlanilhaDaPessoa_(id, u.email);
  reconhecerMit013_(ss);
  // 2ª chamada (depois da pergunta): reaproveita a leitura da 1ª
  let mit = null;
  const bruto = decisao ? cacheGet_(PREFIXO_CACHE_MIT + id) : null;
  if (bruto) try { mit = JSON.parse(bruto); } catch (e) {}
  if (!mit) mit = lerMIT013_(id, ss);
  const campos = extrairCampos_(mit);
  cachePut_(PREFIXO_CACHE_MIT + id, JSON.stringify(mit), CACHE_MIT_SEG); // o primeiro preview já sai rápido

  // Cliente com projeto de outro código: pergunta antes de cadastrar
  const candidatos = projetosDoMesmoCliente_(campos, id);
  if (candidatos.length && !decisao)
    return { tipo: 'pergunta', candidatos: candidatos, novo: { codigo: codigoProjeto_(campos), cliente: txt(campos.cliente), tipo: nomeTipo(campos.tipo) } };
  if (decisao === 'complementar') {
    if (!candidatos.length) throw new Error("Não há outro projeto deste cliente na base para vincular. Cadastre como projeto novo.");
    const principal = candidatos.length === 1 && !txt(d.principal) ? candidatos[0] : candidatos.find(c => c.id === txt(d.principal));
    if (!principal) throw new Error("Escolha a qual projeto principal este contrato fica vinculado.");
    return cadastrarComplementar_(u, id, campos, principal);
  }

  const entrada = { link: 'https://docs.google.com/spreadsheets/d/' + id + '/edit', drive: drive, email: em.validos.join(', '), painel: painel, id: id };
  let duplicado = false;
  const gravou = comTravaBase_(() => {
    if (existe()) { duplicado = true; return; } // outra pessoa cadastrou enquanto esta lia a planilha
    acrescentarPagina4_(aba4, entrada, u.email);
    gravarProjetoNaPagina6_(id, campos);
  });
  if (duplicado) return projetoExistente_(u, id);
  if (!gravou) acrescentarPagina4_(aba4, entrada, u.email); // sincronização em andamento: entra na próxima rodada
  gravarVinculo_(id, u.email, 'ATIVO', 'cadastrou', u.email);
  // Documentação: produtos escolhidos no cadastro + obrigatórios das quatro fases (não impede o cadastro se falhar)
  try {
    const prods = normalizarProdutos_(d.produtos || []);
    if (prods.length) comTrava_(() => gravarProdutos_(id, prods, u.email));
    garantirDocsComTrava_(id, txt(campos.tipo));
  } catch (e) { registrarLog_('Documentação não preparada no cadastro', id + ' · ' + e.message); }
  registrarLog_('Projeto cadastrado', u.email + ' · ' + campos.cliente + ' (' + nomeTipo(campos.tipo) + ') · ' + id);
  const nome = campos.cliente && campos.cliente !== '-' ? campos.cliente : 'Projeto';
  return gravou
    ? { tipo: 'ok', aba: campos.tipo, msg: nome + " (" + nomeTipo(campos.tipo) + ") foi cadastrado e já está no seu Cockpit." }
    : { tipo: 'aviso', aba: campos.tipo, msg: nome + " foi cadastrado. Há uma sincronização em andamento: ele aparece no Cockpit assim que ela terminar (alguns minutos)." };
}

/** Projeto que já está na base: não duplica. Libera para a pessoa se a MIT013 está compartilhada com ela; senão vira pedido ao admin. */
function projetoExistente_(u, id) {
  const p = getProjetos_().find(x => extrairIDLimpo(x.mit013) === id), aba = p ? p.tipo : '';
  const nome = p && p.cliente && p.cliente !== '-' ? p.cliente : 'Este projeto';
  if (u.cargo === 'ADMIN') return { tipo: 'aviso', aba: aba, msg: nome + " já está na base. Como admin, você já vê todos os projetos." };
  const v = lerVinculos_().find(x => x.mitId === id && x.email === u.email);
  if (v && v.status === 'ATIVO') return { tipo: 'aviso', aba: aba, msg: nome + " já está no seu Cockpit." };
  let compartilhada = false;
  try { exigirPlanilhaDaPessoa_(id, u.email); compartilhada = true; } catch (e) {}
  if (compartilhada) {
    gravarVinculo_(id, u.email, 'ATIVO', 'cadastrou (já existia na base)', u.email);
    registrarLog_('Projeto existente vinculado', u.email + ' · ' + id);
    return { tipo: 'ok', aba: aba, msg: nome + " já estava cadastrado na base e foi adicionado ao seu Cockpit (sem duplicar)." };
  }
  if (!v) gravarVinculo_(id, u.email, 'PENDENTE', 'pedido de acesso', u.email);
  registrarLog_('Pedido de acesso a projeto', u.email + ' · ' + id);
  return { tipo: 'aviso', aba: '', msg: "Este projeto já existe na base, mas a MIT013 não está compartilhada com você. Seu pedido de acesso foi enviado aos administradores. " +
    "Outra opção: peça ao dono da planilha para compartilhá-la com você e cadastre o link de novo." };
}

/** Edita Drive, painel de pendências e e-mails de um projeto que a pessoa vê. d: { drive, painel, emails }. */
function projetoEditar(mitId, d) {
  const u = exigirProjeto_({ id: mitId });
  d = d || {};
  const drive = linkOpcional_(d.drive, "Link do Drive"), painel = linkOpcional_(d.painel, "Link do painel de pendências");
  const em = normalizarEmails_(d.emails);
  if (em.invalidos.length) throw new Error("E-mail(s) inválido(s): " + em.invalidos.join(", "));
  let achou = false;
  const gravou = comTravaBase_(() => {
    const aba4 = getPlanilhaMatriz().getSheetByName('Página4'), entradas = lerEntradasPagina4_(aba4);
    const e = typeof entradas === 'string' ? null : entradas.find(x => x.id === mitId);
    if (!e) return;
    achou = true;
    const c = colunasPagina4_(aba4);
    [[c.drive, drive], [c.email, em.validos.join(', ')], [c.painel, painel]].forEach(x => { if (x[0] > -1) aba4.getRange(e.linhaPagina4, x[0] + 1).setValue(seguro_(x[1])); });
    gravarProjetoNaPagina6_(mitId, null);
  });
  if (!gravou) throw new Error("Há uma sincronização em andamento. Tente de novo em alguns minutos.");
  if (!achou) throw new Error("Projeto não encontrado na base. Atualize a página.");
  registrarLog_('Projeto editado', u.email + ' · ' + mitId);
  return "Projeto atualizado.";
}

/** Tira o projeto do Cockpit da pessoa (só o vínculo dela; o projeto continua na base). */
function projetoRemoverDoMeuCockpit(mitId) {
  const u = exigirUsuario_(), id = txt(mitId);
  const n = removerVinculos_(v => v.mitId === id && v.email === u.email);
  if (!n) throw new Error(u.cargo === 'ADMIN' ? "Como admin você vê todos os projetos; não há vínculo seu para remover."
    : "Este projeto não está vinculado a você (você o vê pelo seu cargo de GPP).");
  registrarLog_('Projeto removido do Cockpit', u.email + ' · ' + id);
  return "Projeto removido do seu Cockpit. Ele continua na base e pode ser cadastrado de novo.";
}

// =========================================================================
// ADMIN (senha + sessão; toda função confere a sessão E o cargo ADMIN da conta Google)
// =========================================================================
function hashSenha_(senha) {
  const p = PropertiesService.getScriptProperties();
  let salt = p.getProperty(PROP_ADMIN_SALT);
  if (!salt) { salt = Utilities.getUuid() + Utilities.getUuid(); p.setProperty(PROP_ADMIN_SALT, salt); }
  let h = salt + String(senha);
  for (let i = 0; i < 1000; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8)
      .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
  }
  return h;
}

function exigirCargoAdmin_() {
  const u = exigirUsuario_();
  if (u.cargo !== 'ADMIN') throw new Error("Acesso restrito a administradores.");
  return u;
}

function exigirAdmin_(token) {
  const u = exigirCargoAdmin_(), cache = CacheService.getScriptCache(), chave = 'admsess_' + String(token || '');
  if (!token || cache.get(chave) !== u.email) throw new Error("SESSAO_ADMIN");
  cache.put(chave, u.email, SESSAO_ADMIN_SEG); // renova a cada ação
  return u;
}

function abrirSessaoAdmin_(u) {
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('admsess_' + token, u.email, SESSAO_ADMIN_SEG);
  return { token: token };
}

/** O site pergunta se a senha já existe (para mostrar "Entrar" ou "Criar senha"). */
function adminStatus() {
  exigirCargoAdmin_();
  return { temSenha: !!PropertiesService.getScriptProperties().getProperty(PROP_ADMIN_HASH) };
}

function adminCriarSenha(senha) {
  const u = exigirCargoAdmin_(), p = PropertiesService.getScriptProperties();
  return comTrava_(() => {
    if (p.getProperty(PROP_ADMIN_HASH)) throw new Error("A senha de admin já foi criada. Use 'Entrar'.");
    if (String(senha || '').length < SENHA_ADMIN_MIN) throw new Error("A senha precisa ter pelo menos " + SENHA_ADMIN_MIN + " caracteres.");
    p.setProperty(PROP_ADMIN_HASH, hashSenha_(senha));
    registrarLog_('Senha de admin criada', u.email);
    return abrirSessaoAdmin_(u);
  });
}

function adminEntrar(senha) {
  const u = exigirCargoAdmin_(), cache = CacheService.getScriptCache(), chave = 'admfalhas_' + u.email;
  const falhas = Number(cache.get(chave) || 0);
  if (falhas >= MAX_TENTATIVAS_ADMIN) throw new Error("Muitas tentativas. Aguarde alguns minutos e tente de novo.");
  const hash = PropertiesService.getScriptProperties().getProperty(PROP_ADMIN_HASH);
  if (!hash) throw new Error("A senha de admin ainda não foi criada.");
  if (hashSenha_(String(senha || '')) !== hash) {
    cache.put(chave, String(falhas + 1), BLOQUEIO_ADMIN_SEG);
    Utilities.sleep(600);
    registrarLog_('Senha de admin incorreta', u.email);
    throw new Error("Senha incorreta.");
  }
  cache.remove(chave);
  registrarLog_('Login admin', u.email);
  return abrirSessaoAdmin_(u);
}

function adminSair(token) {
  if (token) CacheService.getScriptCache().remove('admsess_' + String(token));
  return true;
}

function adminTrocarSenha(token, atual, nova) {
  const u = exigirAdmin_(token), p = PropertiesService.getScriptProperties();
  if (hashSenha_(String(atual || '')) !== p.getProperty(PROP_ADMIN_HASH)) throw new Error("Senha atual incorreta.");
  if (String(nova || '').length < SENHA_ADMIN_MIN) throw new Error("A nova senha precisa ter pelo menos " + SENHA_ADMIN_MIN + " caracteres.");
  p.setProperty(PROP_ADMIN_HASH, hashSenha_(nova));
  registrarLog_('Senha de admin alterada', u.email);
  return "Senha alterada.";
}

/** Editor: apaga a senha de admin (o próximo admin que abrir as Configurações cria outra). */
function redefinirSenhaAdmin() {
  soEditor_();
  PropertiesService.getScriptProperties().deleteProperty(PROP_ADMIN_HASH);
  registrarLog_('Senha de admin redefinida', 'pelo editor');
  return "Senha de admin apagada. O próximo admin que abrir 'Configurações de Admin' cria uma nova.";
}

/** Tudo o que a tela de admin precisa. */
function adminDados(token) {
  const eu = exigirAdmin_(token), acessos = lerAcessos_(), vinculos = lerVinculos_();
  const porId = {};
  acessos.forEach(a => { porId[a.id] = a; });
  const projetos = getProjetos_().map(p => ({ id: extrairIDLimpo(p.mit013), cliente: p.cliente, contrato: p.contrato, descricao: p.descricao, tipo: p.tipo }))
    .filter(p => p.id);
  const conhecidos = {};
  projetos.forEach(p => { conhecidos[p.id] = 1; });
  const aba4 = getPlanilhaMatriz().getSheetByName('Página4'), entradas = aba4 ? lerEntradasPagina4_(aba4) : [];
  if (typeof entradas !== 'string') entradas.forEach(e => { // cadastrados que ainda esperam a sincronização
    if (e.id && !conhecidos[e.id]) { conhecidos[e.id] = 1; projetos.push({ id: e.id, cliente: '(aguardando sincronização)', contrato: '', descricao: e.link, tipo: '' }); }
  });
  return {
    eu: eu.email, cargos: CARGOS,
    acessos: acessos.map(a => ({
      id: a.id, nome: a.nome, email: a.email, cargo: a.cargo, ativo: a.ativo, gppId: a.gppId, gppNome: porId[a.gppId] ? porId[a.gppId].nome : '',
      criadoEm: a.criadoEm, ultimoAcesso: a.ultimoAcesso, convite: a.convite, valores: a.valores,
      projetos: vinculos.filter(v => v.email === a.email && v.status === 'ATIVO').length
    })),
    vinculos: vinculos.map(v => ({ mitId: v.mitId, email: v.email, status: v.status, origem: v.origem, por: v.por, em: v.em })),
    projetos: projetos,
    complementares: lerComplementares_().map(c => ({ id: c.id, codigo: c.codigo, cliente: c.cliente, principal: c.principal })),
    // valor hora só vai para quem tem acesso à tela de valores
    recursos: lerRecursos_().map(r => eu.valores ? Object.assign(recursoPublico_(r), { valorHora: r.valorHora }) : recursoPublico_(r)),
    euValores: !!eu.valores,
    negados: lerNegados_().filter(n => !acessos.some(a => a.email === n.email)),
    urlConvite: urlCockpit_()
  };
}

// Link do Cockpit no convite. Só o link publicado (/exec) abre para todos: o /dev (teste no editor) só abre para quem
// edita o script, e quem recebia o convite caía no "você não tem acesso" do Google.
// O link é descoberto sozinho: sempre que alguém abre o Cockpit por um /exec, ele é guardado (implantação nova = link
// novo guardado no primeiro acesso). Se o Google não informar o link, o admin cola em Configurações > Link dos convites.
// URL_COCKPIT_FIXO é só o último recurso (usado quando nada foi guardado ainda).
var URL_COCKPIT_FIXO = 'https://script.google.com/a/macros/totvs.com.br/s/AKfycbzjLSdI-CSQtlRDcznO8FKAyF6u4abCpuIeCt86uSzSojU71ATKvZUTYUaXiu5djj8b/exec';
var PROP_URL_COCKPIT = 'URL_COCKPIT';
function ehLinkExec_(u) { return /^https:\/\/script\.google\.com\/\S+\/exec$/.test(String(u || '')); }
function urlCockpit_() {
  let atual = '';
  try { atual = String(ScriptApp.getService().getUrl() || '').replace(/[?#].*$/, ''); } catch (e) {}
  try {
    const props = PropertiesService.getScriptProperties();
    if (ehLinkExec_(atual)) {
      if (props.getProperty(PROP_URL_COCKPIT) !== atual) props.setProperty(PROP_URL_COCKPIT, atual);
      return atual;
    }
    const salvo = props.getProperty(PROP_URL_COCKPIT);
    if (ehLinkExec_(salvo)) return salvo; // nunca manda o /dev
  } catch (e) {}
  return ehLinkExec_(URL_COCKPIT_FIXO) ? URL_COCKPIT_FIXO : '';
}

/** Admin cola o link publicado (quando o Google não informa sozinho). */
function adminSalvarUrlCockpit(token, url) {
  exigirAdmin_(token);
  const u = txt(url).replace(/[?#].*$/, '');
  if (!ehLinkExec_(u)) throw new Error("Cole o link publicado do Cockpit: começa com https://script.google.com/ e termina em /exec (o /dev não serve).");
  PropertiesService.getScriptProperties().setProperty(PROP_URL_COCKPIT, u);
  registrarLog_('Link dos convites', u);
  const d = adminDados(token);
  d.aviso = d.urlConvite === u ? "Link dos convites salvo." : "Link salvo, mas o Google informou outro link publicado (" + d.urlConvite + "), que continua valendo.";
  return d;
}

// ---- Tentativas de entrada sem cadastro (o admin vê o e-mail exato que o Google informou e cadastra com 1 clique)
var PROP_NEGADOS = 'ACESSOS_NEGADOS', MAX_NEGADOS = 30;
function lerNegados_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PROP_NEGADOS) || '[]'); } catch (e) { return []; } }
function registrarNegado_(email) {
  try {
    const cache = CacheService.getScriptCache(), chave = 'negado_' + email;
    if (cache.get(chave)) return; // no máximo 1 registro por hora por e-mail
    cache.put(chave, '1', 3600);
    const em = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
    const lista = [{ email: email, em: em }].concat(lerNegados_().filter(n => n.email !== email)).slice(0, MAX_NEGADOS);
    PropertiesService.getScriptProperties().setProperty(PROP_NEGADOS, JSON.stringify(lista));
    registrarLog_('Acesso negado (sem cadastro)', email);
  } catch (e) {}
}
/** Admin: some da lista de tentativas (ex.: e-mail de fora que não deve entrar). */
function adminDescartarNegado(token, email) {
  exigirAdmin_(token);
  const e = txt(email).toLowerCase();
  PropertiesService.getScriptProperties().setProperty(PROP_NEGADOS, JSON.stringify(lerNegados_().filter(n => n.email !== e)));
  return adminDados(token);
}

var SEM_LINK_ = " (sem o link: abra o Cockpit uma vez pelo link publicado, que termina em /exec, e reenvie)";
/** Convite por e-mail (sempre que alguém é cadastrado; o admin também pode reenviar). Devolve o status gravado na aba. */
function enviarConvite_(a, por) {
  const tz = Session.getScriptTimeZone(), quando = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm'), url = urlCockpit_();
  const esc = t => String(t || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const cargo = { ADMIN: 'Administrador', GPP: 'GPP', CP: 'CP', OUTROS: 'Outros' }[a.cargo] || a.cargo;
  try {
    const html = `<div style="font-family: Verdana, Arial, sans-serif; background: #f1f5f9; padding: 30px 10px; color: #002233;">
      <div style="max-width: 560px; margin: 0 auto; background: #ffffff; border: 1px solid #e2e8f0; border-top: 5px solid #00DBFF; border-radius: 8px; overflow: hidden;">
        <div style="padding: 24px 30px; border-bottom: 1px solid #e2e8f0;">${LOGO_SVG}
          <div style="font-size: 13px; font-weight: 700; color: #002233; text-transform: uppercase; letter-spacing: 1px; margin-top: 14px;">Convite</div>
          <div style="font-size: 22px; font-weight: bold; margin-top: 4px;">${esc(NOME_APP)}</div></div>
        <div style="padding: 24px 30px; font-size: 14px; line-height: 1.6; color: #334155;">
          <p style="margin: 0 0 12px;">Olá, <b>${esc(a.nome)}</b>!</p>
          <p style="margin: 0 0 12px;">Seu acesso ao Cockpit foi liberado com o perfil <b>${esc(cargo)}</b>. Entre com a sua conta Google da TOTVS (<b>${esc(a.email)}</b>).</p>
          <p style="margin: 0 0 20px;">No primeiro acesso o Cockpit aparece vazio: clique em <b>Adicionar projeto</b> e cole o link da planilha MIT013 dos seus projetos.</p>
          ${url ? `<a href="${esc(url)}" style="display: inline-block; padding: 12px 24px; background: #00DBFF; color: #002233; text-decoration: none; border-radius: 6px; font-weight: bold;">Abrir o Cockpit</a>`
            : `<p style="margin: 0;">Peça o link do Cockpit para ${esc(por)}.</p>`}
        </div>
        <div style="padding: 14px 30px; background: #f8fafc; font-size: 11px; color: #94a3b8;">Convite enviado por ${esc(por)} em ${quando}. Mensagem automática.</div>
      </div></div>`;
    const texto = "Olá, " + a.nome + "!\n\nSeu acesso ao " + NOME_APP + " foi liberado com o perfil " + cargo + ". Entre com a sua conta Google da TOTVS (" + a.email + ").\n" +
      "No primeiro acesso, clique em 'Adicionar projeto' e cole o link da planilha MIT013 dos seus projetos.\n\n" + (url ? "Link: " + url + "\n" : "Peça o link do Cockpit para " + por + ".\n");
    GmailApp.sendEmail(a.email, "Seu acesso ao " + NOME_APP, texto, { htmlBody: html, name: NOME_APP });
    return "Enviado em " + quando + (url ? '' : SEM_LINK_);
  } catch (e) {
    return "Falhou em " + quando + ": " + String(e.message || e).slice(0, 150);
  }
}

/** Cria ou edita um acesso. d: { id?, nome, email, cargo, gppId? }. Cadastro novo sempre recebe o convite por e-mail. */
function adminSalvarAcesso(token, d) {
  const eu = exigirAdmin_(token);
  d = d || {};
  const nome = txt(d.nome).replace(/\s+/g, ' ').slice(0, 120), email = txt(d.email).toLowerCase().slice(0, 160), cargo = txt(d.cargo).toUpperCase();
  let gppId = cargo === 'CP' ? txt(d.gppId) : '';
  if (nome.length < 3) throw new Error("Informe o nome.");
  if (!emailValido_(email)) throw new Error("Informe um e-mail válido.");
  if (CARGOS.indexOf(cargo) < 0) throw new Error("Escolha o cargo: Admin, GPP, CP ou Outros.");
  let novo = null, aviso = '';
  comTrava_(() => {
    const lista = lerAcessos_(), sh = abaCockpit_(ABA_ACESSOS, CAB_ACESSOS);
    const atual = d.id ? lista.find(a => a.id === txt(d.id)) : null;
    if (d.id && !atual) throw new Error("Acesso não encontrado (pode ter sido excluído).");
    if (lista.some(a => a.email === email && (!atual || a.id !== atual.id))) throw new Error("Já existe um acesso com este e-mail.");
    if (gppId) {
      const g = lista.find(a => a.id === gppId);
      if (!g || g.cargo !== 'GPP') throw new Error("O GPP escolhido não está cadastrado como GPP.");
      if (atual && g.id === atual.id) gppId = '';
    }
    if (atual && atual.cargo === 'ADMIN' && cargo !== 'ADMIN' && lista.filter(a => a.cargo === 'ADMIN' && a.ativo).length <= 1)
      throw new Error("Este é o único admin ativo. Cadastre outro admin antes de mudar o cargo.");
    if (atual) {
      sh.getRange(atual._row, 2, 1, 5).setValues([[seguro_(nome), email, cargo, atual.ativo, gppId]]);
      sh.getRange(atual._row, 11).setValue(!!d.valores);
      if (atual.cargo === 'GPP' && cargo !== 'GPP') // CPs que tinham este GPP ficam sem GPP
        lista.filter(a => a.gppId === atual.id).forEach(a => sh.getRange(a._row, 6).setValue(''));
      if (atual.email !== email) { // vínculos acompanham o novo e-mail
        const sv = abaCockpit_(ABA_VINCULOS, CAB_VINCULOS);
        lerVinculos_().filter(v => v.email === atual.email).forEach(v => sv.getRange(v._row, 2).setValue(email));
      }
    } else {
      novo = { id: novoId_(), nome: nome, email: email, cargo: cargo };
      sh.appendRow([novo.id, seguro_(nome), email, cargo, true, gppId, new Date(), eu.email, '', 'enviando...', !!d.valores]);
    }
  });
  if (novo) {
    aviso = enviarConvite_(novo, eu.email);
    comTrava_(() => { const a = lerAcessos_().find(x => x.id === novo.id); if (a) abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).getRange(a._row, 10).setValue(seguro_(aviso)); });
  }
  acessosMudaram_();
  registrarLog_(novo ? 'Acesso criado' : 'Acesso editado', nome + ' <' + email + '> · ' + cargo + (d.valores ? ' · com acesso a valores' : '') + (aviso ? ' · convite: ' + aviso : ''));
  const r = adminDados(token);
  r.aviso = novo ? (aviso.indexOf('Enviado') === 0 ? "Acesso criado e convite enviado para " + email + (aviso.indexOf(SEM_LINK_) > -1 ? SEM_LINK_ : '') + "." : "Acesso criado, mas o convite não foi enviado: " + aviso) : "Acesso atualizado.";
  return r;
}

function adminReenviarConvite(token, id) {
  const eu = exigirAdmin_(token), a = lerAcessos_().find(x => x.id === txt(id));
  if (!a) throw new Error("Acesso não encontrado.");
  if (!a.ativo) throw new Error("Ative o acesso antes de reenviar o convite.");
  const st = enviarConvite_(a, eu.email);
  comTrava_(() => { const x = lerAcessos_().find(y => y.id === a.id); if (x) abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).getRange(x._row, 10).setValue(seguro_(st)); });
  acessosMudaram_();
  registrarLog_('Convite reenviado', a.email + ' · ' + st);
  const r = adminDados(token);
  r.aviso = st.indexOf('Enviado') === 0 ? "Convite reenviado para " + a.email + (st.indexOf(SEM_LINK_) > -1 ? SEM_LINK_ : '') + "." : "O convite não foi enviado: " + st;
  return r;
}

function adminAcessoAtivo(token, id, ativo) {
  const eu = exigirAdmin_(token);
  comTrava_(() => {
    const lista = lerAcessos_(), a = lista.find(x => x.id === txt(id));
    if (!a) throw new Error("Acesso não encontrado.");
    if (!ativo && a.email === eu.email) throw new Error("Você não pode desativar o seu próprio acesso.");
    if (!ativo && a.cargo === 'ADMIN' && lista.filter(x => x.cargo === 'ADMIN' && x.ativo).length <= 1) throw new Error("Este é o único admin ativo.");
    abaCockpit_(ABA_ACESSOS, CAB_ACESSOS).getRange(a._row, 5).setValue(!!ativo);
    registrarLog_(ativo ? 'Acesso ativado' : 'Acesso desativado', a.nome + ' <' + a.email + '>');
  });
  acessosMudaram_();
  return adminDados(token);
}

/** Exclui o acesso e os vínculos dele (os projetos continuam na base). */
function adminExcluirAcesso(token, id) {
  const eu = exigirAdmin_(token);
  let alvo = null;
  comTrava_(() => {
    const lista = lerAcessos_(), a = lista.find(x => x.id === txt(id)), sh = abaCockpit_(ABA_ACESSOS, CAB_ACESSOS);
    if (!a) throw new Error("Acesso não encontrado.");
    if (a.email === eu.email) throw new Error("Você não pode excluir o seu próprio acesso.");
    if (a.cargo === 'ADMIN' && a.ativo && lista.filter(x => x.cargo === 'ADMIN' && x.ativo).length <= 1) throw new Error("Este é o único admin ativo.");
    lista.filter(x => x.gppId === a.id).forEach(x => sh.getRange(x._row, 6).setValue(''));
    sh.deleteRow(a._row);
    alvo = a;
  });
  removerVinculos_(v => v.email === alvo.email);
  acessosMudaram_();
  registrarLog_('Acesso excluído', alvo.nome + ' <' + alvo.email + '>');
  return adminDados(token);
}

/** Libera projetos para uma pessoa (também aprova pedidos pendentes). */
function adminLiberarProjetos(token, email, ids) {
  const eu = exigirAdmin_(token);
  email = txt(email).toLowerCase();
  ids = [].concat(ids || []).map(txt).filter(Boolean);
  if (!lerAcessos_().some(a => a.email === email)) throw new Error("Pessoa não cadastrada em Acessos.");
  if (!ids.length) throw new Error("Escolha ao menos um projeto.");
  const aba4 = getPlanilhaMatriz().getSheetByName('Página4'), entradas = lerEntradasPagina4_(aba4);
  const naBase = {};
  if (typeof entradas !== 'string') entradas.forEach(e => { naBase[e.id] = 1; });
  ids.forEach(id => { if (!naBase[id]) throw new Error("Projeto não encontrado na base: " + id); });
  ids.forEach(id => gravarVinculo_(id, email, 'ATIVO', 'liberado por admin', eu.email));
  registrarLog_('Projetos liberados', email + ' · ' + ids.join(', '));
  return adminDados(token);
}

/** Remove a liberação (ou recusa o pedido) de um projeto para uma pessoa. */
function adminRemoverLiberacao(token, email, id) {
  exigirAdmin_(token);
  email = txt(email).toLowerCase();
  const n = removerVinculos_(v => v.email === email && v.mitId === txt(id));
  if (!n) throw new Error("Esta pessoa não tinha esse projeto.");
  registrarLog_('Liberação removida', email + ' · ' + id);
  return adminDados(token);
}

/** Apaga o projeto da base (Página4, Página6 e vínculos). A planilha MIT013 não é tocada. */
function adminExcluirProjeto(token, id) {
  exigirAdmin_(token);
  id = txt(id);
  let achou = false;
  const gravou = comTravaBase_(() => {
    const aba4 = getPlanilhaMatriz().getSheetByName('Página4'), entradas = lerEntradasPagina4_(aba4);
    if (typeof entradas === 'string') return;
    entradas.filter(e => e.id === id).sort((a, b) => b.linhaPagina4 - a.linhaPagina4).forEach(e => { aba4.deleteRow(e.linhaPagina4); achou = true; });
    if (achou) gravarProjetoNaPagina6_(id, null);
  });
  if (!gravou) throw new Error("Há uma sincronização em andamento. Tente de novo em alguns minutos.");
  if (!achou) throw new Error("Projeto não encontrado na base.");
  removerVinculos_(v => v.mitId === id);
  cacheRemove_(PREFIXO_CACHE_MIT + id);
  // os complementares do projeto saem junto (as horas lançadas continuam na aba Agendas)
  let nCompl = 0;
  comTrava_(() => {
    const sh = abaCockpit_(ABA_COMPLEMENTARES, CAB_COMPLEMENTARES);
    nCompl = apagarLinhas_(sh, lerComplementares_().filter(c => c.principal === id).map(c => c._row));
  });
  if (nCompl) cacheRemove_(CACHE_COMPLEMENTARES);
  registrarLog_('Projeto excluído da base', id + (nCompl ? ' (+' + nCompl + ' complementar(es))' : ''));
  return adminDados(token);
}

// =========================================================================
// ENCERRAMENTO DE CONTRATOS (Serviço Recorrente e Banco de Horas)
//  Faltando 1 mês (ou menos) para a data fim, o contrato ganha um aviso na própria aba do site.
//  Lá alguém com acesso ao projeto confirma: "Encerrou" (vai para os Finalizados) ou "Ainda não encerrou"
//  (o aviso sai). A decisão vale para todos e só enquanto a data fim da MIT013 for a mesma:
//  se a data fim mudar (ex.: contrato prorrogado), o projeto volta a seguir a regra pela data nova.
// =========================================================================
var ABA_ENCERRAMENTOS = 'Encerramentos';
var CAB_ENCERRAMENTOS = ['ID MIT013', 'SITUAÇÃO', 'DATA FIM', 'POR', 'EM'];
var CACHE_ENCERRAMENTOS = 'encerramentos_v1';

/** { idMIT013: { situacao, dataFim } } */
function lerEncerramentos_() {
  const sh = abaCockpit_(ABA_ENCERRAMENTOS, CAB_ENCERRAMENTOS), n = sh.getLastRow(), m = {};
  if (n < 2) return m;
  sh.getRange(2, 1, n - 1, 3).getDisplayValues().forEach(r => {
    const id = txt(r[0]), sit = txt(r[1]).toUpperCase();
    if (id && (sit === 'ENCERRADO' || sit === 'ANDAMENTO')) m[id] = { situacao: sit, dataFim: txt(r[2]) };
  });
  return m;
}
const encerramentosRapido_ = () => lerComCache_(CACHE_ENCERRAMENTOS, lerEncerramentos_);

/** Chamado pelo site. situacao: 'ENCERRADO' | 'ANDAMENTO' | '' (desfaz a decisão). */
function projetoDefinirEncerramento(mitId, situacao) {
  const id = txt(mitId), u = exigirProjeto_({ id: id }), sit = txt(situacao).toUpperCase();
  if (['ENCERRADO', 'ANDAMENTO', ''].indexOf(sit) < 0) throw new Error("Situação inválida.");
  const p = getProjetos_().find(x => extrairIDLimpo(x.mit013) === id);
  if (!p) throw new Error("Projeto não encontrado na base. Atualize a página.");
  const dataFim = txt(p.dataFim);
  if (sit && (!dataFim || dataFim === '-')) throw new Error("Este projeto não tem data fim na MIT013.");
  comTrava_(() => {
    const sh = abaCockpit_(ABA_ENCERRAMENTOS, CAB_ENCERRAMENTOS), n = sh.getLastRow();
    const ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => txt(r[0])) : [];
    const pos = ids.indexOf(id);
    if (!sit) { if (pos > -1) sh.deleteRow(pos + 2); return; }
    const linha = [id, sit, "'" + dataFim, u.email, new Date()]; // data fim como texto: comparada com o que a MIT013 mostra
    if (pos > -1) sh.getRange(pos + 2, 1, 1, linha.length).setValues([linha]); else sh.appendRow(linha);
  });
  cacheRemove_(CACHE_ENCERRAMENTOS);
  PropertiesService.getScriptProperties().setProperty(PROP_VERSAO_ACESSOS, String(Date.now())); // o site de todos recarrega
  const nome = p.cliente && p.cliente !== '-' ? p.cliente : 'Projeto';
  registrarLog_('Encerramento: ' + (sit || 'desfeito'), u.email + ' · ' + nome + ' · fim ' + dataFim + ' · ' + id);
  return sit === 'ENCERRADO' ? nome + " foi marcado como encerrado e foi para os Finalizados."
    : sit === 'ANDAMENTO' ? nome + " continua em andamento: o aviso de encerramento saiu."
    : nome + " voltou a seguir a data fim da MIT013.";
}

// =========================================================================
// PLANEJAMENTO DE AGENDAS (referência: Painel MIT006, mas por horas e com todos os projetos juntos)
//  - Recursos: cadastro próprio (consultores não precisam acessar o Cockpit). Qualquer pessoa com acesso
//    cadastra; editar e desativar é com o admin (Configurações de Admin).
//  - Agendas: horas por dia de um recurso num projeto (passos de 15 min, de 15 min até 15h por lançamento).
//    Quem vê o projeto lança e edita. A soma do dia em todos os projetos pode passar de 8h ou 15h: o Cockpit
//    só avisa (sem bloqueio). Tipos do MIT006: NORMAL, GLOSADA (não é cobrada) e INVESTIMENTO (por conta da TOTVS).
//  - Feriados nacionais calculados aqui (fixos + Sexta-feira Santa; Carnaval e Corpus Christi como facultativos).
// =========================================================================
var ABA_RECURSOS = 'Recursos', ABA_AGENDAS = 'Agendas';
var CAB_RECURSOS = ['ID', 'NOME', 'E-MAIL', 'FUNÇÃO', 'ATIVO', 'CRIADO EM', 'CRIADO POR', 'VALOR HORA'];
var VALOR_HORA_MAX = 100000, VALORES_MAX_DIAS = 732; // tela de valores: até 2 anos por consulta
var CAB_AGENDAS = ['ID MIT013', 'RECURSO (ID)', 'DATA', 'MINUTOS', 'TIPO', 'OBSERVAÇÃO', 'POR', 'EM'];
var TIPOS_AGENDA = ['NORMAL', 'GLOSADA', 'INVESTIMENTO'];
var AGENDA_PASSO_MIN = 15, AGENDA_JORNADA_MIN = 480, AGENDA_MAX_MIN = 900; // 8h de jornada; mínimo 15 min e máximo 15h por lançamento
var AGENDA_MAX_ALTERACOES = 800, AGENDA_MAX_DIAS_CONSULTA = 400;
var CACHE_RECURSOS = 'recursos_v1', CACHE_AGENDAS = 'agendas_v1';
var FERIADOS_FACULTATIVOS = true; // false = não mostra Carnaval e Corpus Christi

const fmtMinutos_ = m => { const h = Math.floor(m / 60), r = m % 60; return h + 'h' + (r ? ('0' + r).slice(-2) : ''); };
const isoDeData_ = d => d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
const dataBR_ = iso => iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4);

/** 'yyyy-MM-dd' válido (aceita Date e 'dd/MM/yyyy') ou ''. */
function dataIso_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : isoDeData_(v);
  const s = txt(v).replace(/^'/, ''), br = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/), m = br ? [0, br[3], br[2], br[1]] : s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return '';
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return d.getFullYear() === Number(m[1]) && d.getMonth() === Number(m[2]) - 1 && d.getDate() === Number(m[3]) ? isoDeData_(d) : '';
}

// ---- Feriados
/** Feriados nacionais do ano (fixos + Sexta-feira Santa) e pontos facultativos (Carnaval, Corpus Christi). */
function feriadosNacionais_(ano) {
  const lista = [['01-01', 'Confraternização Universal'], ['04-21', 'Tiradentes'], ['05-01', 'Dia do Trabalho'], ['09-07', 'Independência do Brasil'],
    ['10-12', 'Nossa Senhora Aparecida'], ['11-02', 'Finados'], ['11-15', 'Proclamação da República'],
    ['11-20', 'Dia Nacional de Zumbi e da Consciência Negra'], ['12-25', 'Natal']].map(f => ({ data: ano + '-' + f[0], nome: f[1], tipo: 'nacional' }));
  // Páscoa (algoritmo de Meeus/Jones/Butcher)
  const a = ano % 19, b = Math.floor(ano / 100), c = ano % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25),
    g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4,
    l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
    mes = Math.floor((h + l - 7 * m + 114) / 31), dia = ((h + l - 7 * m + 114) % 31) + 1;
  const rel = n => isoDeData_(new Date(ano, mes - 1, dia + n));
  lista.push({ data: rel(-2), nome: 'Sexta-feira Santa', tipo: 'nacional' });
  if (FERIADOS_FACULTATIVOS) lista.push({ data: rel(-48), nome: 'Carnaval', tipo: 'facultativo' }, { data: rel(-47), nome: 'Carnaval', tipo: 'facultativo' },
    { data: rel(60), nome: 'Corpus Christi', tipo: 'facultativo' });
  return lista.sort((x, y) => x.data < y.data ? -1 : 1);
}

/** { 'yyyy-MM-dd': { nome, tipo } } do período. */
function feriadosEntre_(ini, fim) {
  const o = {};
  for (let ano = Number(ini.slice(0, 4)); ano <= Number(fim.slice(0, 4)); ano++)
    feriadosNacionais_(ano).forEach(f => { if (f.data >= ini && f.data <= fim) o[f.data] = { nome: f.nome, tipo: f.tipo }; });
  return o;
}

// ---- Recursos
function lerRecursos_() {
  const sh = abaCockpit_(ABA_RECURSOS, CAB_RECURSOS), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, CAB_RECURSOS.length).getValues().map((r, i) => ({
    _row: i + 2, id: txt(r[0]), nome: txt(r[1]), email: txt(r[2]).toLowerCase(), funcao: txt(r[3]), ativo: ativo_(r[4]), valorHora: lerValorHora_(r[7])
  })).filter(r => r.id && r.nome);
}
const recursosRapido_ = () => lerComCache_(CACHE_RECURSOS, lerRecursos_);
// Sem valor hora: o valor só sai pelas funções da tela de valores (exigirValores_) ou para admin com essa permissão.
const recursoPublico_ = r => ({ id: r.id, nome: r.nome, email: r.email, funcao: r.funcao, ativo: r.ativo });

/** Valor hora gravado na planilha: número >= 0 ou null (vazio = recurso sem valor hora). */
function lerValorHora_(v) {
  if (typeof v === 'number') return isFinite(v) && v >= 0 ? Math.round(v * 100) / 100 : null;
  const s = txt(v);
  if (!s) return null;
  const n = numValor_(s);
  return isFinite(n) && n >= 0 && /\d/.test(s) ? Math.round(n * 100) / 100 : null;
}

/** "150,50" / "1.200,00" / "1.200" / "R$ 90" -> número (NaN se não for número). */
function numValor_(v) {
  let s = txt(v).replace(/R\$\s*/i, '').replace(/\s/g, '');
  if (!/^-?[\d.,]+$/.test(s)) return NaN;
  if (s.indexOf(',') !== -1) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, ''); // "1.200" = milhar
  return Number(s);
}

/** Valor hora digitado na tela ("150", "150,50", "R$ 1.200,00"; vazio = limpar). Devolve número ou ''. */
function validarValorHora_(v) {
  if (v === null || v === undefined || txt(v) === '') return '';
  const n = typeof v === 'number' ? v : numValor_(v);
  if (!isFinite(n) || n < 0) throw new Error("Valor hora inválido: use só números (ex.: 150,00).");
  if (n > VALOR_HORA_MAX) throw new Error("Valor hora acima do limite (R$ " + VALOR_HORA_MAX + ").");
  return Math.round(n * 100) / 100;
}
const normNome_ = s => txt(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');

/** Valida nome/e-mail/função e confere duplicidade (ignorando o próprio id). */
function validarRecurso_(d, lista, id) {
  const nome = txt(d.nome).replace(/\s+/g, ' ').slice(0, 120), email = txt(d.email).toLowerCase().slice(0, 160), funcao = txt(d.funcao).slice(0, 80);
  if (nome.length < 3) throw new Error("Informe o nome do recurso.");
  if (email && !emailValido_(email)) throw new Error("E-mail do recurso inválido.");
  if (lista.some(r => r.id !== id && normNome_(r.nome) === normNome_(nome))) throw new Error("Já existe um recurso com o nome " + nome + ".");
  if (email && lista.some(r => r.id !== id && r.email === email)) throw new Error("Já existe um recurso com o e-mail " + email + ".");
  return { nome: nome, email: email, funcao: funcao };
}

/** Qualquer pessoa com acesso cadastra um recurso. d: { nome, email?, funcao? }. */
function recursoCriar(d) {
  const u = exigirUsuario_();
  let novo = null;
  d = d || {};
  // valor hora: só quem tem acesso à tela de valores grava (para os demais o campo é ignorado)
  const valorHora = u.valores ? validarValorHora_(d.valorHora) : '';
  comTrava_(() => {
    const v = validarRecurso_(d, lerRecursos_(), '');
    novo = { id: novoId_(), nome: v.nome, email: v.email, funcao: v.funcao, ativo: true };
    abaCockpit_(ABA_RECURSOS, CAB_RECURSOS).appendRow([novo.id, seguro_(v.nome), v.email, seguro_(v.funcao), true, new Date(), u.email, valorHora]);
  });
  cacheRemove_(CACHE_RECURSOS);
  registrarLog_('Recurso cadastrado', novo.nome + (novo.email ? ' <' + novo.email + '>' : ''));
  return { id: novo.id, recursos: lerRecursos_().map(recursoPublico_), msg: novo.nome + " foi cadastrado como recurso." };
}

/** Admin: cria ou edita um recurso. d: { id?, nome, email, funcao }. */
function adminSalvarRecurso(token, d) {
  const eu = exigirAdmin_(token);
  d = d || {};
  let nome = '';
  comTrava_(() => {
    const lista = lerRecursos_(), sh = abaCockpit_(ABA_RECURSOS, CAB_RECURSOS), atual = d.id ? lista.find(r => r.id === txt(d.id)) : null;
    if (d.id && !atual) throw new Error("Recurso não encontrado.");
    const v = validarRecurso_(d, lista, atual ? atual.id : '');
    nome = v.nome;
    // valor hora: só com acesso à tela de valores e só quando o site mandou o campo (senão o valor atual fica)
    const mexeValor = eu.valores && Object.prototype.hasOwnProperty.call(d, 'valorHora'), valor = mexeValor ? validarValorHora_(d.valorHora) : '';
    if (atual) {
      sh.getRange(atual._row, 2, 1, 3).setValues([[seguro_(v.nome), v.email, seguro_(v.funcao)]]);
      if (mexeValor) sh.getRange(atual._row, 8).setValue(valor);
    } else sh.appendRow([novoId_(), seguro_(v.nome), v.email, seguro_(v.funcao), true, new Date(), eu.email, valor]);
  });
  cacheRemove_(CACHE_RECURSOS);
  registrarLog_(d.id ? 'Recurso editado' : 'Recurso cadastrado', nome);
  const r = adminDados(token);
  r.aviso = d.id ? "Recurso atualizado." : nome + " foi cadastrado como recurso.";
  return r;
}

/** Admin: ativa/desativa (o histórico de agendas continua; desativado não recebe lançamentos novos). */
function adminRecursoAtivo(token, id, ativo) {
  exigirAdmin_(token);
  let nome = '';
  comTrava_(() => {
    const r = lerRecursos_().find(x => x.id === txt(id));
    if (!r) throw new Error("Recurso não encontrado.");
    abaCockpit_(ABA_RECURSOS, CAB_RECURSOS).getRange(r._row, 5).setValue(!!ativo);
    nome = r.nome;
  });
  cacheRemove_(CACHE_RECURSOS);
  registrarLog_(ativo ? 'Recurso ativado' : 'Recurso desativado', nome);
  return adminDados(token);
}

// ---- Lançamentos
/** [[mit, recursoId, 'yyyy-MM-dd', minutos, tipo, obs, por, em]] (formato compacto, também no cache). */
function lerAgendas_() {
  const sh = abaCockpit_(ABA_AGENDAS, CAB_AGENDAS), n = sh.getLastRow();
  if (n < 2) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n - 1, CAB_AGENDAS.length).getValues().map(r => {
    const tipo = txt(r[4]).toUpperCase();
    return [txt(r[0]), txt(r[1]), dataIso_(r[2]), Math.round(Number(r[3]) || 0), TIPOS_AGENDA.indexOf(tipo) > -1 ? tipo : 'NORMAL', txt(r[5]), txt(r[6]),
      r[7] instanceof Date ? Utilities.formatDate(r[7], tz, 'dd/MM/yyyy HH:mm') : txt(r[7])];
  }).filter(a => a[0] && a[1] && a[2] && a[3] > 0);
}
const agendasRapido_ = () => lerComCache_(CACHE_AGENDAS, lerAgendas_);

/**
 * Chamado pelo site: agendas do período nos projetos que a pessoa vê.
 * outros = horas do recurso em projetos que ela não vê ({ 'recursoId|data': minutos }), só para a soma do dia.
 * Com mitId: também o total do projeto (todo o período) e os recursos que já trabalharam nele.
 */
function agendaDados(ini, fim, mitId) {
  const u = exigirUsuario_();
  ini = dataIso_(ini); fim = dataIso_(fim);
  if (!ini || !fim || fim < ini) throw new Error("Período inválido.");
  if ((new Date(fim) - new Date(ini)) / 864e5 > AGENDA_MAX_DIAS_CONSULTA) throw new Error("Período grande demais (máximo de " + AGENDA_MAX_DIAS_CONSULTA + " dias).");
  const vis = projetosVisiveis_(u), compl = complementaresPorId_(), id = txt(mitId), lanc = [], outros = {}, totais = { NORMAL: 0, GLOSADA: 0, INVESTIMENTO: 0 }, recsProjeto = {};
  if (id && !podeVerProjeto_(vis, id, compl)) throw new Error("Você não tem acesso a este projeto.");
  const ve = {}; // cache da visibilidade por projeto
  agendasRapido_().forEach(a => {
    if (id && a[0] === id) { totais[a[4]] += a[3]; recsProjeto[a[1]] = 1; }
    if (a[2] < ini || a[2] > fim) return;
    if (!(a[0] in ve)) ve[a[0]] = podeVerProjeto_(vis, a[0], compl);
    if (ve[a[0]]) lanc.push(a);
    else outros[a[1] + '|' + a[2]] = (outros[a[1] + '|' + a[2]] || 0) + a[3];
  });
  // Complementares que a pessoa vê (pelo principal), com o código do principal para a tela identificar
  const codPrincipal = {};
  getProjetos_().forEach(p => { codPrincipal[extrairIDLimpo(p.mit013)] = codigoProjeto_(p); });
  const complementares = Object.keys(compl).map(k => compl[k]).filter(c => codPrincipal[c.principal] && podeVerProjeto_(vis, c.id, compl))
    .map(c => ({ id: c.id, codigo: c.codigo, cliente: c.cliente, principal: c.principal, codigoPrincipal: codPrincipal[c.principal] }));
  return {
    ini: ini, fim: fim, recursos: recursosRapido_().map(recursoPublico_), lancamentos: lanc, outros: outros, feriados: feriadosEntre_(ini, fim),
    regras: { passo: AGENDA_PASSO_MIN, jornada: AGENDA_JORNADA_MIN, maximo: AGENDA_MAX_MIN },
    projeto: id ? { totais: totais, recursos: Object.keys(recsProjeto) } : null,
    complementares: complementares
  };
}

/**
 * Exportação das agendas para Excel (o site monta o arquivo). Mesma regra de acesso do planejador:
 * só os projetos que a pessoa vê (complementares pelo principal). Sem mitId: agenda geral.
 * Com mitId: só esse projeto (e os complementares dele, se comComplementares).
 * Devolve { ini, fim, projeto, linhas: [[data, cliente, código, código do principal, tipo do projeto, recurso, função, tipo, minutos, observação, lançado por, lançado em]], feriados }.
 */
function agendaExportar(ini, fim, mitId, comComplementares) {
  const u = exigirUsuario_();
  ini = dataIso_(ini); fim = dataIso_(fim);
  if (!ini || !fim || fim < ini) throw new Error("Período inválido.");
  if ((new Date(fim) - new Date(ini)) / 864e5 > AGENDA_MAX_DIAS_CONSULTA) throw new Error("Período grande demais (máximo de " + AGENDA_MAX_DIAS_CONSULTA + " dias).");
  const vis = projetosVisiveis_(u), compl = complementaresPorId_(), id = txt(mitId);
  if (id && !podeVerProjeto_(vis, id, compl)) throw new Error("Você não tem acesso a este projeto.");
  const info = {};
  getProjetos_().forEach(p => {
    info[extrairIDLimpo(p.mit013)] = { cliente: txt(p.cliente), codigo: codigoProjeto_(p), principal: '', tipo: nomeTipo(p.tipo), descricao: txt(p.descricao) };
  });
  Object.keys(compl).forEach(k => {
    const c = compl[k], pr = info[c.principal];
    info[k] = { cliente: c.cliente, codigo: c.codigo, principal: pr ? pr.codigo : '?', tipo: 'Complementar', descricao: '' };
  });
  const alvo = {};
  if (id) {
    alvo[id] = 1;
    if (comComplementares) Object.keys(compl).forEach(k => { if (compl[k].principal === id) alvo[k] = 1; });
  }
  const recs = {};
  recursosRapido_().forEach(r => { recs[r.id] = r; });
  const ve = {}, linhas = [];
  agendasRapido_().forEach(a => {
    if (a[2] < ini || a[2] > fim) return;
    if (id) { if (!alvo[a[0]]) return; }
    else { if (!(a[0] in ve)) ve[a[0]] = podeVerProjeto_(vis, a[0], compl); if (!ve[a[0]]) return; }
    const p = info[a[0]] || { cliente: 'Projeto fora da base', codigo: '-', principal: '', tipo: '-' }, r = recs[a[1]] || { nome: 'Recurso excluído', funcao: '' };
    linhas.push([a[2], p.cliente && p.cliente !== '-' ? p.cliente : 'Projeto', p.codigo, p.principal, p.tipo, r.nome, r.funcao || '', a[4], a[3], a[5] || '', a[6] || '', a[7] || '']);
  });
  linhas.sort((x, y) => x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : String(x[1] + x[2]).localeCompare(y[1] + y[2], 'pt-BR') || x[5].localeCompare(y[5], 'pt-BR'));
  registrarLog_('Agenda exportada', u.email + ' · ' + (id ? (info[id] ? info[id].cliente + ' ' + info[id].codigo : id) : 'agenda geral') + ' · ' + ini + ' a ' + fim + ' · ' + linhas.length + ' lançamento(s)');
  return { ini: ini, fim: fim, projeto: id ? Object.assign({ id: id }, info[id] || {}) : null, linhas: linhas, feriados: feriadosEntre_(ini, fim), regras: { jornada: AGENDA_JORNADA_MIN, maximo: AGENDA_MAX_MIN } };
}
/**
 * Grava as alterações da agenda de um projeto (quem vê o projeto pode). Só a quantidade de horas por dia.
 * alteracoes: [{ recurso, data, minutos, tipo, obs }] — minutos 0 apaga o lançamento do dia.
 * Devolve { msg, avisos }: dias acima de 8h ou 15h somando todos os projetos, e lançamentos em fim de semana/feriado (sem bloquear).
 */
/** Confere o acesso e devolve o nome do projeto da agenda (da base, ou complementar com o principal ainda na base). */
function projetoDaAgenda_(u, id, compl) {
  if (!id) throw new Error("Projeto não informado. Atualize a página e tente de novo.");
  if (!podeVerProjeto_(projetosVisiveis_(u), id, compl)) throw new Error("Você não tem acesso a este projeto.");
  const c = compl[id], principal = getProjetos_().find(x => extrairIDLimpo(x.mit013) === (c ? c.principal : id));
  const p = c && principal ? { cliente: nomeComplementar_(c) + ', complementar de ' + codigoProjeto_(principal) } : principal;
  if (!p) throw new Error("Projeto não encontrado na base. Atualize a página.");
  return p.cliente && p.cliente !== '-' ? p.cliente : 'Projeto';
}

/** Avisos (sem bloqueio) dos dias gravados: soma do recurso em TODOS os projetos e dias não úteis. alvo = { 'recursoId|data': 1 }. */
function avisosAgenda_(alvo, recursos) {
  const soma = {};
  lerAgendas_().forEach(a => { const k = a[1] + '|' + a[2]; if (alvo[k]) soma[k] = (soma[k] || 0) + a[3]; });
  const datas = Object.keys(alvo).map(k => k.split('|')[1]).sort();
  const fer = datas.length ? feriadosEntre_(datas[0], datas[datas.length - 1]) : {};
  const avisos = [];
  Object.keys(alvo).sort((a, b) => a.split('|')[1] < b.split('|')[1] ? -1 : 1).forEach(k => {
    const rec = recursos[k.split('|')[0]].nome, data = k.split('|')[1], t = soma[k] || 0, dia = new Date(data + 'T12:00:00').getDay();
    if (t > AGENDA_MAX_MIN) avisos.push(rec + " em " + dataBR_(data) + ": " + fmtMinutos_(t) + " somando todos os projetos (acima do limite de 15h por dia).");
    else if (t > AGENDA_JORNADA_MIN) avisos.push(rec + " em " + dataBR_(data) + ": " + fmtMinutos_(t) + " somando todos os projetos (acima da jornada de 8h).");
    if (fer[data]) avisos.push(rec + " em " + dataBR_(data) + ": " + (fer[data].tipo === 'nacional' ? "feriado nacional" : "ponto facultativo") + " (" + fer[data].nome + ").");
    else if (dia === 0 || dia === 6) avisos.push(rec + " em " + dataBR_(data) + ": " + (dia === 0 ? "domingo" : "sábado") + ".");
  });
  return avisos;
}

function agendaSalvar(mitId, alteracoes, consulta) {
  const id = txt(mitId), u = exigirUsuario_(), compl = complementaresPorId_();
  const p = { cliente: projetoDaAgenda_(u, id, compl) };
  alteracoes = Array.isArray(alteracoes) ? alteracoes : [];
  if (!alteracoes.length) throw new Error("Nenhuma alteração para salvar.");
  if (alteracoes.length > AGENDA_MAX_ALTERACOES) throw new Error("Alterações demais de uma vez (máximo de " + AGENDA_MAX_ALTERACOES + "). Salve em partes.");
  const recursos = {};
  lerRecursos_().forEach(r => { recursos[r.id] = r; });
  const novas = {};
  alteracoes.forEach(c => {
    c = c || {};
    const rec = recursos[txt(c.recurso)], data = dataIso_(c.data), min = Number(c.minutos), tipo = txt(c.tipo || 'NORMAL').toUpperCase();
    if (!rec) throw new Error("Recurso não encontrado. Atualize a página.");
    if (!data) throw new Error("Data inválida: " + txt(c.data));
    if (!(min >= 0) || min % AGENDA_PASSO_MIN !== 0) throw new Error("As horas precisam ser múltiplas de " + AGENDA_PASSO_MIN + " minutos.");
    if (min > AGENDA_MAX_MIN) throw new Error("Cada lançamento vai até " + fmtMinutos_(AGENDA_MAX_MIN) + " por dia (mínimo de " + AGENDA_PASSO_MIN + " minutos).");
    if (TIPOS_AGENDA.indexOf(tipo) < 0) throw new Error("Tipo de agenda inválido.");
    if (min > 0 && !rec.ativo) throw new Error(rec.nome + " está desativado: não recebe agendas novas.");
    novas[rec.id + '|' + data] = { rec: rec.id, data: data, min: min, tipo: tipo, obs: txt(c.obs).slice(0, 300) };
  });

  const agora = new Date();
  let mudou = 0;
  comTrava_(() => {
    // só projeto, recurso e data para achar as linhas; grava só o que mudou (o resto da aba não é tocado)
    const sh = abaCockpit_(ABA_AGENDAS, CAB_AGENDAS), n = sh.getLastRow();
    const chaves = n > 1 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
    const pos = {};
    chaves.forEach((l, i) => { if (txt(l[0]) === id) pos[txt(l[1]) + '|' + dataIso_(l[2])] = i + 2; });
    const trocar = [], incluir = [], apagar = [];
    Object.keys(novas).forEach(k => {
      const c = novas[k], r = pos[k];
      if (c.min === 0) { if (r) { apagar.push(r); mudou++; } return; }
      // texto puro: data com apóstrofo (não vira data do Sheets) e observação nunca vira fórmula
      const linha = [id, c.rec, "'" + c.data, c.min, c.tipo, seguro_(c.obs), u.email, agora];
      if (r) trocar.push([r, linha]); else incluir.push(linha);
      mudou++;
    });
    gravarLinhas_(sh, trocar, CAB_AGENDAS.length);
    if (incluir.length) sh.getRange(Math.max(n, 1) + 1, 1, incluir.length, CAB_AGENDAS.length).setValues(incluir);
    apagarLinhas_(sh, apagar); // por último: as de cima não mudam de número antes de gravar
  });
  cacheRemove_(CACHE_AGENDAS);
  const nome = p.cliente && p.cliente !== '-' ? p.cliente : 'Projeto';
  registrarLog_('Agenda salva', u.email + ' · ' + nome + ' · ' + mudou + ' dia(s) · ' + id);

  const alvo = {};
  Object.keys(novas).forEach(k => { if (novas[k].min > 0) alvo[k] = 1; });
  return comDadosAgenda_({ msg: "Agenda de " + nome + " salva (" + mudou + " dia(s) alterado(s)).", avisos: avisosAgenda_(alvo, recursos) }, consulta);
}

/** consulta = { ini, fim, mit } do que a tela mostra: a resposta já leva a agenda atualizada (sem uma segunda chamada). */
function comDadosAgenda_(r, consulta) {
  if (consulta && consulta.ini && consulta.fim) try { r.dados = agendaDados(consulta.ini, consulta.fim, consulta.mit || ''); } catch (e) {}
  return r;
}

/**
 * Lançamento em vários dias: horas de um recurso já lançadas por dia ({ data: { min, aqui } }), para o calendário
 * marcar os dias com conflito antes de confirmar. min = soma em todos os projetos; aqui = minutos neste projeto.
 */
function agendaOcupacao(recursoId, ini, fim, mitId) {
  const u = exigirUsuario_(), id = txt(mitId), rec = txt(recursoId);
  ini = dataIso_(ini); fim = dataIso_(fim);
  if (!ini || !fim || fim < ini) throw new Error("Período inválido.");
  if ((new Date(fim) - new Date(ini)) / 864e5 > AGENDA_MAX_DIAS_CONSULTA) throw new Error("Período grande demais (máximo de " + AGENDA_MAX_DIAS_CONSULTA + " dias).");
  if (id && !podeVerProjeto_(projetosVisiveis_(u), id, complementaresPorId_())) throw new Error("Você não tem acesso a este projeto.");
  const dias = {};
  if (rec) agendasRapido_().forEach(a => {
    if (a[1] !== rec || a[2] < ini || a[2] > fim) return;
    const o = dias[a[2]] || (dias[a[2]] = { min: 0, aqui: 0 });
    o.min += a[3];
    if (a[0] === id) o.aqui += a[3];
  });
  return { ini: ini, fim: fim, dias: dias, feriados: feriadosEntre_(ini, fim) };
}

/**
 * Lança as mesmas horas de um recurso em vários dias escolhidos no calendário: um lançamento por dia.
 * Nunca mexe num lançamento que já existe. Dias em que o recurso já tem horas NESTE projeto são sempre pulados
 * (edite o dia na grade); dias com horas só em OUTROS projetos são pulados ou lançados conforme d.conflito.
 * d: { recurso, datas: ['yyyy-MM-dd'], minutos, tipo, obs, conflito: 'pular' | 'lancar' }.
 * Devolve { msg, criados: [datas], pulados: [{ data, min, motivo: 'projeto' | 'outros' }], avisos }.
 */
function agendaLancarLote(mitId, d, consulta) {
  const id = txt(mitId), u = exigirUsuario_(), compl = complementaresPorId_();
  const nome = projetoDaAgenda_(u, id, compl);
  d = d || {};
  const recursos = {};
  lerRecursos_().forEach(r => { recursos[r.id] = r; });
  const rec = recursos[txt(d.recurso)], min = Number(d.minutos), tipo = txt(d.tipo || 'NORMAL').toUpperCase(), obs = txt(d.obs).slice(0, 300);
  if (!rec) throw new Error("Recurso não encontrado. Atualize a página.");
  if (!rec.ativo) throw new Error(rec.nome + " está desativado: não recebe agendas novas.");
  if (!(min >= AGENDA_PASSO_MIN && min <= AGENDA_MAX_MIN) || min % AGENDA_PASSO_MIN !== 0)
    throw new Error("As horas por dia vão de " + AGENDA_PASSO_MIN + " minutos a " + fmtMinutos_(AGENDA_MAX_MIN) + ", em passos de " + AGENDA_PASSO_MIN + " minutos.");
  if (TIPOS_AGENDA.indexOf(tipo) < 0) throw new Error("Tipo de agenda inválido.");
  const brutas = Array.isArray(d.datas) ? d.datas : [], quer = {};
  brutas.forEach(x => { const iso = dataIso_(x); if (!iso) throw new Error("Data inválida: " + txt(x)); quer[iso] = 1; });
  const datas = Object.keys(quer).sort();
  if (!datas.length) throw new Error("Selecione pelo menos um dia no calendário.");
  if (datas.length > AGENDA_MAX_ALTERACOES) throw new Error("Dias demais de uma vez (máximo de " + AGENDA_MAX_ALTERACOES + ").");
  const lancarConflitos = txt(d.conflito) === 'lancar', agora = new Date(), criados = [], pulados = [];
  comTrava_(() => {
    // conferido de novo aqui dentro da trava: vale o que está na planilha agora, não o que a tela viu
    const sh = abaCockpit_(ABA_AGENDAS, CAB_AGENDAS), n = sh.getLastRow();
    const linhas = n > 1 ? sh.getRange(2, 1, n - 1, CAB_AGENDAS.length).getValues() : [];
    const ocup = {};
    linhas.forEach(l => {
      if (txt(l[1]) !== rec.id) return;
      const dt = dataIso_(l[2]), m = Math.round(Number(l[3]) || 0);
      if (!quer[dt] || m <= 0) return;
      const o = ocup[dt] || (ocup[dt] = { min: 0, aqui: false });
      o.min += m;
      if (txt(l[0]) === id) o.aqui = true;
    });
    const novas = [];
    datas.forEach(dt => {
      const o = ocup[dt];
      if (o && o.aqui) { pulados.push({ data: dt, min: o.min, motivo: 'projeto' }); return; }
      if (o && !lancarConflitos) { pulados.push({ data: dt, min: o.min, motivo: 'outros' }); return; }
      novas.push([id, rec.id, "'" + dt, min, tipo, seguro_(obs), u.email, agora]);
      criados.push(dt);
    });
    // só acrescenta linhas no fim da aba: nenhuma linha existente é regravada
    if (novas.length) sh.getRange(Math.max(n, 1) + 1, 1, novas.length, CAB_AGENDAS.length).setValues(novas);
  });
  cacheRemove_(CACHE_AGENDAS);
  registrarLog_('Agenda em lote', u.email + ' · ' + nome + ' · ' + rec.nome + ' · ' + criados.length + ' dia(s) lançado(s), ' + pulados.length + ' pulado(s) · ' + fmtMinutos_(min) + '/dia · ' + id);
  const alvo = {};
  criados.forEach(dt => { alvo[rec.id + '|' + dt] = 1; });
  const msg = criados.length
    ? criados.length + " dia(s) lançado(s) para " + rec.nome + " em " + nome + " (" + fmtMinutos_(min) + " por dia, " + fmtMinutos_(min * criados.length) + " no total)" +
      (pulados.length ? "; " + pulados.length + " dia(s) com horas já lançadas foram pulados" : "") + "."
    : "Nenhum dia lançado: todos os dias escolhidos já tinham horas de " + rec.nome + ".";
  return comDadosAgenda_({ msg: msg, criados: criados, pulados: pulados, avisos: avisosAgenda_(alvo, recursos) }, consulta);
}

// =========================================================================
// TELA DE VALORES (acesso restrito: coluna VALORES da aba Acessos, ligada pelo admin)
//  Todas as funções conferem a permissão no servidor (exigirValores_): esconder a tela não basta.
//  Valor = horas da agenda × valor hora atual do recurso (todas as horas: Normal, Glosada e Investimento, separadas).
//  Só entram os projetos que a pessoa vê; os complementares somam no principal (o site também mostra separado).
// =========================================================================
function valoresDados(ini, fim) {
  const u = exigirValores_();
  ini = dataIso_(ini); fim = dataIso_(fim);
  if (!ini || !fim || fim < ini) throw new Error("Período inválido.");
  if ((new Date(fim) - new Date(ini)) / 864e5 > VALORES_MAX_DIAS) throw new Error("Período grande demais (máximo de 2 anos).");
  const vis = projetosVisiveis_(u), compl = complementaresPorId_(), projetos = [], principais = {};
  getProjetos_().forEach(p => {
    const id = extrairIDLimpo(p.mit013);
    if (!id || !podeVerProjeto_(vis, id, compl)) return;
    principais[id] = 1;
    projetos.push({ id: id, codigo: codigoProjeto_(p), cliente: txt(p.cliente), descricao: txt(p.descricao), tipo: p.tipo });
  });
  const complementares = Object.keys(compl).map(k => compl[k]).filter(c => principais[c.principal])
    .map(c => ({ id: c.id, codigo: c.codigo, cliente: c.cliente, principal: c.principal }));
  const conhecidos = {};
  projetos.forEach(p => { conhecidos[p.id] = 1; });
  complementares.forEach(c => { conhecidos[c.id] = 1; });
  // Admin (vê tudo): horas de projetos que saíram da base também aparecem, como "fora da base"
  const todas = agendasRapido_();
  const lanc = todas.filter(a => a[2] >= ini && a[2] <= fim && (conhecidos[a[0]] || (!vis && podeVerProjeto_(vis, a[0], compl))))
    .map(a => [a[0], a[1], a[2], a[3], a[4]]);
  // Quem não é admin só vê o valor hora de quem já trabalhou (em qualquer data) nos projetos que ele acompanha
  const meus = vis ? recursosDosProjetos_(todas, conhecidos) : null;
  return {
    ini: ini, fim: fim, projetos: projetos, complementares: complementares, lancamentos: lanc, todos: !vis,
    recursos: lerRecursos_().filter(r => !meus || meus[r.id]).map(r => Object.assign(recursoPublico_(r), { valorHora: r.valorHora }))
  };
}

/** IDs dos recursos com horas em algum dos projetos (mapa id -> 1). */
function recursosDosProjetos_(agendas, projetos) {
  const r = {};
  agendas.forEach(a => { if (projetos[a[0]]) r[a[1]] = 1; });
  return r;
}

/** Grava (ou limpa, com valor vazio) o valor hora de um recurso. Quem não é admin só mexe nos analistas dos projetos dele. */
function valoresSalvarValorHora(id, valor) {
  const u = exigirValores_(), v = validarValorHora_(valor), vis = projetosVisiveis_(u);
  if (vis) {
    const compl = complementaresPorId_(), meus = {};
    Object.keys(vis).forEach(k => { meus[k] = 1; });
    Object.keys(compl).forEach(k => { if (vis[compl[k].principal]) meus[k] = 1; });
    if (!recursosDosProjetos_(agendasRapido_(), meus)[txt(id)]) throw new Error("Esse analista não trabalhou em nenhum projeto que você acompanha.");
  }
  let nome = '';
  comTrava_(() => {
    const r = lerRecursos_().find(x => x.id === txt(id));
    if (!r) throw new Error("Recurso não encontrado.");
    abaCockpit_(ABA_RECURSOS, CAB_RECURSOS).getRange(r._row, 8).setValue(v);
    nome = r.nome;
  });
  cacheRemove_(CACHE_RECURSOS);
  registrarLog_('Valor hora alterado', u.email + ' · ' + nome + ' · ' + (v === '' ? 'sem valor' : fmtMoedaBR(v)));
  return { id: txt(id), valorHora: v === '' ? null : v, msg: "Valor hora de " + nome + (v === '' ? " removido." : ": " + fmtMoedaBR(v) + ".") };
}

// =========================================================================
// DOCUMENTAÇÃO DAS MITs POR PROJETO (aba "Documentação" nos detalhes do projeto)
//  - Catálogo de Documentos: um ID único por documento (há códigos repetidos: MIT041, MIT010, MIT045...).
//    O código abaixo semeia o catálogo; na planilha dá para ajustar nomes e links (o ID nunca muda).
//  - Documentos do Projeto: um registro por linha. Obrigatórios e "quando aplicável" entram sozinhos (ORIGEM = AUTO)
//    e não podem ser excluídos; opcionais, personalizados e registros extras (ex.: várias atas) podem.
//  - Produto: "Todos" entra em qualquer projeto; FLUIG / TOTVS CRM só se o projeto tiver o produto
//    (aba Produtos do Projeto). Se o produto sair, os documentos dele só ficam ocultos (nada é apagado).
//  - MIT045: Simplificado OU Completo (grupo); escolher um marca o outro como "não aplicável".
//  - Complementares não têm documentação: fica só no projeto principal.
// =========================================================================
var ABA_CATALOGO_DOCS = 'Catálogo de Documentos', ABA_DOCS_PROJETO = 'Documentos do Projeto', ABA_PRODUTOS = 'Produtos do Projeto';
var CAB_CATALOGO_DOCS = ['ID', 'CÓDIGO', 'NOME', 'FASE', 'PRODUTO', 'ENVIO/APROVAÇÃO', 'OBRIGATORIEDADE', 'LINK DO MODELO', 'GRUPO (UM DOS DOIS)', 'ORDEM'];
var CAB_DOCS_PROJETO = ['ID', 'ID MIT013', 'ID DOCUMENTO', 'TÍTULO', 'STATUS', 'APLICÁVEL', 'LINK DO DOCUMENTO', 'OBSERVAÇÃO', 'STATUS ALTERADO EM', 'STATUS ALTERADO POR',
  'DATA DO REGISTRO', 'ORIGEM', 'CÓDIGO (PERSONALIZADO)', 'NOME (PERSONALIZADO)', 'FASE (PERSONALIZADO)', 'MODELO (PERSONALIZADO)', 'ALTERADO EM', 'ALTERADO POR',
  'ID DO DOCUMENTO PAI', 'MÓDULO'];
// Árvore por módulo: qualquer documento do projeto pode ter módulos (ex.: MIT041 de Financeiro, Compras e Estoque).
// Cada módulo é uma linha (ORIGEM = MODULO) com status, link, observação e data próprios; o status do documento vem dos módulos.
var DOCS_MAX_MODULOS = 40;
var MODULOS_SUGERIDOS = ['Financeiro', 'Compras', 'Estoque', 'Faturamento', 'Vendas', 'Fiscal', 'Contabilidade', 'Ativo Fixo', 'Gestão de Pessoas',
  'Folha de Pagamento', 'Ponto Eletrônico', 'PCP', 'Custos', 'Manutenção', 'Qualidade', 'Contratos', 'Tesouraria', 'Logística', 'Serviços', 'CRM'];
var CAB_PRODUTOS = ['ID MIT013', 'PRODUTOS', 'ALTERADO POR', 'ALTERADO EM'];
var FASES_DOC = ['Preparação', 'Refinamento', 'Realização', 'Operação'];
var STATUS_DOC = ['NAO_INICIADA', 'EM_ANDAMENTO', 'ENVIADA_EMAIL', 'ENVIADA_ASSINATURA', 'FINALIZADA'];
var OBRIG_DOC = ['OBRIGATORIO', 'QUANDO_APLICAVEL', 'OPCIONAL', 'INATIVO']; // INATIVO = saiu do processo: não entra nem aparece para adicionar
// Ajustes de 12/2026 no catálogo já semeado na planilha (rodam uma vez; a versão fica nas propriedades do script):
//  Ata de Reunião vira opcional (é gerada em toda reunião: um registro por ata); MIT013 sai (o projeto já é a própria MIT013,
//  o que se acompanha é a atualização dela); MIT008 sai (não é usada; o status report é a MIT007).
var AJUSTE_CATALOGO_VERSAO = '2', PROP_AJUSTE_CATALOGO = 'DOCS_CATALOGO_AJUSTE';
var AJUSTES_CATALOGO = [['PRE-MIT005', 'OPCIONAL'], ['PRE-MIT013', 'INATIVO'], ['REF-MIT008', 'INATIVO']];
// Obrigatoriedade diferente por tipo de projeto. Serviço recorrente: o termo de validação (MIT010) sai a cada agenda de analista, quando aplicável.
var OBRIG_POR_TIPO = { ACT: { 'REA-MIT010-VAL': 'QUANDO_APLICAVEL' } };
var DOC_MIT010_ACT = 'REA-MIT010-VAL', DOC_MIT007 = 'REF-MIT007';
var DOCS_ATZ_DIAS = 7, DOCS_COBRANCA_DIAS = 60, DOCS_MAX_DEST = 40, DOCS_MAX_MSG = 1000;
var PRODUTOS_PROJETO = ['Protheus', 'RM', 'Datasul', 'Winthor', 'FLUIG', 'TOTVS CRM', 'TOTVS Identity', 'TOTVS Analytics', 'Gesplan', 'Outros'];
var DOCS_MAX_TEXTO = 500;

/** Catálogo inicial (pedido de 12/2026). [id, código, nome, fase, produto, envio, obrigatoriedade, link do modelo, grupo] */
function catalogoPadrao_() {
  const g = (id, url) => url ? 'https://docs.google.com/' + url + '/copy' : '';
  const P = 'Preparação', R = 'Refinamento', E = 'Realização', O = 'Operação', T = 'Todos', EE = 'Envio por e-mail', AE = 'Aprovação por e-mail', AS = 'Assinatura', NA = 'N/A';
  const lista = [
    ['PRE-MIT024', 'MIT024', 'Guia de boas vindas', P, T, EE, 'OBRIGATORIO', g(0, 'presentation/d/1AOZBj2Gw1swncW6IWJMc-Dij8FaLfzC7WwSunW9dRQc')],
    ['PRE-MIT005', 'MIT005', 'Ata de Reunião', P, T, AE, 'OPCIONAL', g(0, 'document/d/1OBLItP969bwSDD6BiFvXkQZfSqHGbQm3jCDwdpKLHjQ')],
    ['PRE-MIT013', 'MIT013', 'Monitoramento e Controle do Projeto', P, T, NA, 'INATIVO', g(0, 'spreadsheets/d/1X-b-NeCWBMJs5NCI3xnpqb0qp0J988QZSCP-iTocHWc')],
    ['PRE-MIT031', 'MIT031', 'Solicitação de Mudança', P, T, AS, 'QUANDO_APLICAVEL', g(0, 'document/d/1YsIei5gGQ_yEtLH1d4yuIi5HWz2bxyEFiGtCFIA0Xc4')],
    ['REF-MIT008', 'MIT008', 'Status Report', R, T, EE, 'INATIVO', g(0, 'presentation/d/1y-Hk9C25V1g-_r9eEfFmmh2jYNkNHdHgFg_zbXnYyoA')],
    ['REF-MIT007', 'MIT007', 'Status Report - One Page Report', R, T, EE, 'OBRIGATORIO', g(0, 'presentation/d/1uIyoihwESvPp7iRvc6l9TexytrI5v7G-hx__jqtGbj4')],
    ['REF-MIT041-DIAG', 'MIT041', 'Diagrama dos Processos', R, T, AS, 'OBRIGATORIO', g(0, 'document/d/1WJURsOWgPNbmWBgj1KsTKMEZQSp16k6UOjKsXlYAu18')],
    ['REF-MIT044', 'MIT044', 'Especificação da Customização', R, T, AS, 'QUANDO_APLICAVEL', g(0, 'document/d/1kBLTabtNTVE-NPFnyENTMxVn__EXuWkoh-1Qc_phmIQ')],
    ['REF-MIT041-NEG', 'MIT041', 'Escopo de Negócios', R, 'TOTVS CRM', AS, 'QUANDO_APLICAVEL', g(0, 'document/d/1vG4YEAZyPZ2IZq2Wsu7LFygws6qArKfGcbYKopkULfQ')],
    ['REF-MIT041-TEC', 'MIT041', 'Escopo Técnico', R, 'TOTVS CRM', AS, 'QUANDO_APLICAVEL', g(0, 'document/d/1ddat5lsST2Edtlwol-fuRjN2e8Zp3DvjDhX4OFrr7cA')],
    ['REF-MIT095', 'MIT095', 'Engenharia Identity', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/1XA1Cbh__qXQS7oMI9RcXjImOR_8M_15bztBc-QzX9_M')],
    ['REF-MIT096', 'MIT096', 'Engenharia Analytics', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/12PF9rBm3hIcZyAYCFXrpHK-n0gmXmpSjmjgmTxNKIds')],
    ['REF-MIT097', 'MIT097', 'Engenharia Portais', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/14PjVS11R-hkToEuSnh5QLxok4TLK2T4Qin71m2BvdcY')],
    ['REF-MIT098', 'MIT098', 'Engenharia de Processos / BPM', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/110TjfVjGjnAfo9VlHCgB3tiv6Ev7AefV7pB9EzDtOkw')],
    ['REF-MIT099', 'MIT099', 'Engenharia de Integração', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/1lIzgOIt0jampvXZphvUAyx7UTHDCj4b57JPqtt-ZTUQ')],
    ['REF-MIT100', 'MIT100', 'Engenharia ESB', R, 'FLUIG', AS, 'OBRIGATORIO', g(0, 'document/d/1fFYlYxn0DTVN6y7QC1lOAUm40k7k7vfKKbzCHoEqdnQ')],
    ['REA-MIT010-VAL', 'MIT010', 'Termo de Validação (Marco/Entrega, Homologação, Go-live e Suspensão)', E, T, AS, 'OBRIGATORIO', g(0, 'document/d/1HAMy3d3azSP1EJx1XhYsNd-_rSrZ2k3VAjv9Fm6Lnxo')],
    ['REA-MIT037', 'MIT037', 'Roteiro de Capacitação', E, T, AS, 'OBRIGATORIO', g(0, 'spreadsheets/d/1nTAKiCXIYBTfbyBxzmu9R5JAz3aEh3feMlfiQVzo1Xg')],
    ['REA-MIT045-SIMP', 'MIT045', 'Roteiro de Testes - Simplificado', E, T, NA, 'OBRIGATORIO', g(0, 'spreadsheets/d/1UCPn_wceVSjh7XOfvcW49jJnEzurJgSYXC_x-tjfAkk'), 'MIT045 Roteiro de Testes'],
    ['REA-MIT045-COMP', 'MIT045', 'Roteiro de Testes - Completo', E, T, NA, 'OBRIGATORIO', g(0, 'spreadsheets/d/17PaWk6QYnX135L8pSqGw_KahFiyltjXZunMMK22mlU8'), 'MIT045 Roteiro de Testes'],
    ['REA-MIT054', 'MIT054', 'Plano de Virada e Rollback', E, T, AE, 'OBRIGATORIO', g(0, 'spreadsheets/d/1xyakTWIlSvAtqMDMDuOhE_U1DNoh4FlS-qHR9c_21VQ')],
    ['REA-MIT010-PIL', 'MIT010', 'Termo de Execução do Piloto - TOTVS CRM', E, 'TOTVS CRM', AS, 'OBRIGATORIO', g(0, 'document/d/1c2_24PePx2vxfO3Qjj-IcrVj6b2Hymuxd23jdrm-LH0')],
    ['OPE-MIT062', 'MIT062', 'Certificado de Conclusão dos Serviços', O, T, AS, 'OBRIGATORIO', g(0, 'document/d/1EDDMgOx5BAfTplsAMXPoJ3OReNNku--pDWTP89ODZoA')]
  ];
  // Opcionais (botão "Adicionar documento"): link do modelo e forma de envio ficam para preencher depois na planilha
  const opc = [
    [P, 'MA001', 'Apresentação - Metodologia de Projetos TOTVS'], [P, 'MA016', 'Termo de Liberação de Faturamento'], [P, 'MA080', 'KickOff Interno'],
    [P, 'MA082', 'Checklist de Sizing (TOTVS Otimização Logística)'], [P, 'MIT006', 'Lista de Retrospectiva e Pendências'], [P, 'MIT021', 'Termo de Abertura'],
    [P, 'MIT030', 'Plano de Projeto'], [P, 'MIT030', 'Plano de Projeto - Unificado (Linha Winthor)'], [P, 'MIT032', 'Modelo de Cronograma do Projeto'], [P, 'MIT065', 'Transição Comercial'],
    [E, 'MIT025', 'Checklist de Entrega de Ambiente - TOTVS FLUIG'], [E, 'MIT025', 'Checklist de Entrega de Ambiente - TOTVS IDENTITY'],
    [E, 'MIT025', 'Validação e Homologação de Infraestrutura (TOTVS CRM)'], [E, 'MIT043', 'Plano de Configuração - Protheus'], [E, 'MIT043', 'Plano de Configuração - RM'],
    [E, 'MIT043', 'Plano de Configuração - Datasul'], [E, 'MIT043', 'Plano de Configuração - TOTVS CRM'], [E, 'MIT043', 'Checklist de Implantação Básica (FLUIG)'],
    [E, 'MIT043', 'Gesplan - [OF] Cadastros Financing'], [E, 'MIT043', 'Gesplan - [OF] Cadastros Financing Protheus'], [E, 'MIT043', 'Gesplan - [OF] Parametrização Contábil Caixa Financing'],
    [E, 'MIT043', 'Gesplan - [AL] Cadastros Lease'], [E, 'MIT043', 'Gesplan - [AL] Parametrização Lease'], [E, 'MIT043', 'Gesplan - [GCT] Parametrizações Outros ERPs'],
    [E, 'MIT043', 'Gesplan - [GCT] Parametrizações Protheus'], [E, 'MIT043', 'Gesplan - [GCT] Parametrizações Protheus (esteira)'],
    [E, 'MIT043', 'Gesplan - [GCT] Tabela Integração - Legados e ERPs próprios'], [E, 'MIT053', 'Roteiro de Conversão de Dados'], [E, 'MIT055', 'Roteiro de Interface'],
    [E, 'MA009', 'Comunicação interna de Go Live'], [E, 'MA054', 'Plano de Virada e Rollback - Apresentação'], [E, 'MA072', 'Manual de Operação do Sistema'],
    [E, 'MA084', 'Checklist de Configuração - TOTVS Analytics (GoodData)'], [E, 'MA085', 'Checklist de Variáveis - TOTVS Analytics (GoodData)'],
    [O, 'MA079', 'Atestado de Capacidade Técnica'], [O, 'MA081', 'Transição para o Suporte'], [O, 'MA081', 'Checklist de Transição - Serviços x Suporte (TOTVS CRM)'],
    [O, 'MIT060', 'Lições Aprendidas'], [O, 'MIT083', 'Termo de Liberação da Virada - Essencial I e WMS (Linha Winthor)']
  ];
  const conta = {}, pref = { 'Preparação': 'OPC-PRE', 'Realização': 'OPC-REA', 'Operação': 'OPC-OPE', 'Refinamento': 'OPC-REF' };
  opc.forEach(o => {
    const base = pref[o[0]] + '-' + o[1];
    conta[base] = (conta[base] || 0) + 1;
    lista.push([base + (conta[base] > 1 ? '-' + conta[base] : ''), o[1], o[2], o[0], T, '', 'OPCIONAL', '']);
  });
  return lista.map((l, i) => l.concat(l.length < 9 ? [''] : []).concat([i + 1]));
}

/** Catálogo lido da planilha; documentos novos do código entram no fim (nunca sobrescreve o que foi ajustado na planilha). */
function lerCatalogoDocs_() {
  const sh = abaCockpit_(ABA_CATALOGO_DOCS, CAB_CATALOGO_DOCS);
  let n = sh.getLastRow(), linhas = n > 1 ? sh.getRange(2, 1, n - 1, CAB_CATALOGO_DOCS.length).getValues() : [];
  const tem = {};
  linhas.forEach(l => { tem[txt(l[0])] = 1; });
  const faltam = catalogoPadrao_().filter(l => !tem[l[0]]), props = PropertiesService.getScriptProperties(),
    ajustar = props.getProperty(PROP_AJUSTE_CATALOGO) !== AJUSTE_CATALOGO_VERSAO;
  if (faltam.length || ajustar) comTrava_(() => {
    const m = sh.getLastRow(), ja = {};
    if (m > 1) sh.getRange(2, 1, m - 1, 1).getValues().forEach(l => { ja[txt(l[0])] = 1; });
    const novos = faltam.filter(l => !ja[l[0]]);
    if (novos.length) sh.getRange(Math.max(m, 1) + 1, 1, novos.length, CAB_CATALOGO_DOCS.length).setValues(novos);
    if (ajustar) { // só a coluna OBRIGATORIEDADE dos itens da lista; o resto do que foi ajustado na planilha fica
      const muda = {};
      AJUSTES_CATALOGO.forEach(a => { muda[a[0]] = a[1]; });
      const k = sh.getLastRow();
      if (k > 1) sh.getRange(2, 1, k - 1, 1).getValues().forEach((l, i) => { if (muda[txt(l[0])]) sh.getRange(i + 2, 7).setValue(muda[txt(l[0])]); });
      props.setProperty(PROP_AJUSTE_CATALOGO, AJUSTE_CATALOGO_VERSAO);
      registrarLog_('Catálogo de documentos ajustado', 'versão ' + AJUSTE_CATALOGO_VERSAO + ' · ' + AJUSTES_CATALOGO.map(a => a[0] + '=' + a[1]).join(', '));
    }
    n = sh.getLastRow();
    linhas = n > 1 ? sh.getRange(2, 1, n - 1, CAB_CATALOGO_DOCS.length).getValues() : [];
  });
  return linhas.map(l => {
    const fase = FASES_DOC.find(f => normNome_(f) === normNome_(l[3])) || FASES_DOC[0], obrig = txt(l[6]).toUpperCase().replace(/[\s-]+/g, '_');
    return { id: txt(l[0]), codigo: txt(l[1]), nome: txt(l[2]), fase: fase, produto: txt(l[4]) || 'Todos', envio: txt(l[5]),
      obrig: OBRIG_DOC.indexOf(obrig) > -1 ? obrig : 'OPCIONAL', modelo: txt(l[7]), grupo: txt(l[8]), ordem: Number(l[9]) || 999 };
  }).filter(c => c.id && c.nome).sort((a, b) => a.ordem - b.ordem);
}
var CACHE_CATALOGO_DOCS = 'catdocs_v2', CACHE_DOCS_PROJETO = 'docsprj_v1', CACHE_PRODUTOS = 'prods_v1';
const catalogoDocsRapido_ = () => lerComCache_(CACHE_CATALOGO_DOCS, lerCatalogoDocs_);
/** Obrigatoriedade do documento no projeto (o tipo pode mudar: serviço recorrente). */
const obrigDe_ = (c, tipo) => (OBRIG_POR_TIPO[tipo] || {})[c.id] || c.obrig;
const entraSozinho_ = o => o === 'OBRIGATORIO' || o === 'QUANDO_APLICAVEL';

function lerProdutos_() { return MEMO_.trava ? lerProdutosPlanilha_() : lerComCache_(CACHE_PRODUTOS, lerProdutosPlanilha_); }
function lerProdutosPlanilha_() {
  const sh = abaCockpit_(ABA_PRODUTOS, CAB_PRODUTOS), n = sh.getLastRow(), m = {};
  if (n > 1) sh.getRange(2, 1, n - 1, CAB_PRODUTOS.length).getValues().forEach((l, i) => {
    const id = txt(l[0]);
    if (id) m[id] = { _row: i + 2, produtos: txt(l[1]).split(/\s*[,;]\s*/).filter(Boolean) };
  });
  return m;
}
function produtosDe_(id) { const p = lerProdutos_()[id]; return p ? p.produtos.slice() : []; }
/** Lista de produtos válida (sem repetição, só os da lista oficial, na ordem dela). */
function normalizarProdutos_(lista) {
  const quer = {};
  (Array.isArray(lista) ? lista : txt(lista).split(/\s*[,;]\s*/)).forEach(p => { quer[normNome_(p)] = 1; });
  return PRODUTOS_PROJETO.filter(p => quer[normNome_(p)]);
}
function gravarProdutos_(id, produtos, email) {
  const sh = abaCockpit_(ABA_PRODUTOS, CAB_PRODUTOS), atual = lerProdutos_()[id], linha = [id, produtos.join(', '), email, new Date()];
  if (atual) sh.getRange(atual._row, 1, 1, CAB_PRODUTOS.length).setValues([linha]); else sh.appendRow(linha);
}
/** O documento do catálogo vale para o projeto com esses produtos? */
const produtoServe_ = (c, produtos) => !c.produto || normNome_(c.produto) === 'todos' || produtos.some(p => normNome_(p) === normNome_(c.produto));

/** Registros de documentos do projeto (id vazio = todos). Cópias: quem usa pode mexer à vontade. */
function lerDocsProjeto_(id) {
  const todos = MEMO_.trava ? lerDocsPlanilha_() : lerComCache_(CACHE_DOCS_PROJETO, lerDocsPlanilha_);
  return todos.filter(d => !id || d.mit === id).map(d => Object.assign({}, d));
}
function lerDocsPlanilha_() {
  const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), n = sh.getLastRow();
  if (n < 2) return [];
  const tz = Session.getScriptTimeZone(), fmt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm') : txt(v);
  return sh.getRange(2, 1, n - 1, CAB_DOCS_PROJETO.length).getValues().map((l, i) => ({
    _row: i + 2, id: txt(l[0]), mit: txt(l[1]), docId: txt(l[2]), titulo: txt(l[3]), status: STATUS_DOC.indexOf(txt(l[4]).toUpperCase()) > -1 ? txt(l[4]).toUpperCase() : 'NAO_INICIADA',
    aplicavel: ['SIM', 'NAO'].indexOf(txt(l[5]).toUpperCase()) > -1 ? txt(l[5]).toUpperCase() : '', link: txt(l[6]), obs: txt(l[7]), statusEm: fmt(l[8]), statusPor: txt(l[9]),
    data: dataIso_(l[10]), origem: txt(l[11]).toUpperCase() || 'AUTO', pCodigo: txt(l[12]), pNome: txt(l[13]), pFase: txt(l[14]), pModelo: txt(l[15]), em: fmt(l[16]), por: txt(l[17]),
    pai: txt(l[18]), modulo: txt(l[19])
  })).filter(d => d.id);
}

/** Projeto com documentação: da base (Página6), nunca complementar. Confere o acesso. */
function exigirProjetoDocs_(mitId) {
  const id = txt(mitId), u = exigirUsuario_();
  if (!id) throw new Error("Projeto não informado. Atualize a página e tente de novo.");
  if (complementaresPorId_()[id]) throw new Error("Projeto complementar não tem controle de documentação: ele fica no projeto principal.");
  if (!podeVerProjeto_(projetosVisiveis_(u), id)) throw new Error("Você não tem acesso a este projeto.");
  const p = getProjetos_().find(x => extrairIDLimpo(x.mit013) === id);
  if (!p) throw new Error("Projeto não encontrado na base. Atualize a página.");
  return { u: u, id: id, nome: p.cliente && p.cliente !== '-' ? p.cliente : 'Projeto', tipo: txt(p.tipo), p: p };
}
const projetoBase_ = id => getProjetos_().find(x => extrairIDLimpo(x.mit013) === id) || null;

/** Inclui no projeto os obrigatórios e "quando aplicável" que faltam (respeitando os produtos). Devolve quantos entraram. */
function docsFaltando_(id, produtos, catalogo, existentes, tipo) {
  const tem = {};
  existentes.forEach(d => { if (d.origem === 'AUTO' || d.origem === 'REMOVIDO') tem[d.docId] = 1; }); // excluído do projeto não volta sozinho
  const agora = new Date();
  return catalogo.filter(c => entraSozinho_(obrigDe_(c, tipo)) && produtoServe_(c, produtos) && !tem[c.id])
    .map(c => [novoId_(), id, c.id, '', 'NAO_INICIADA', obrigDe_(c, tipo) === 'OBRIGATORIO' && !c.grupo ? 'SIM' : '', '', '', '', '', '', 'AUTO', '', '', '', '', agora, 'sistema', '', '']);
}
function garantirDocsProjeto_(id, produtos, catalogo, existentes, tipo) {
  const novas = docsFaltando_(id, produtos, catalogo, existentes, tipo);
  if (novas.length) {
    const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO);
    sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, novas.length, CAB_DOCS_PROJETO.length).setValues(novas);
  }
  return novas.length;
}
function garantirDocsComTrava_(id, tipo) {
  const catalogo = catalogoDocsRapido_(); // fora da trava: a 1ª leitura pode semear o catálogo (que usa a trava)
  if (tipo === undefined) { const p = projetoBase_(id); tipo = p ? txt(p.tipo) : ''; }
  if (!docsFaltando_(id, produtosDe_(id), catalogo, lerDocsProjeto_(id), tipo).length) return 0; // nada a incluir: sem trava
  return comTrava_(() => garantirDocsProjeto_(id, produtosDe_(id), catalogo, lerDocsProjeto_(id), tipo));
}

/** Tudo que a aba Documentação precisa (e já inclui os obrigatórios que faltarem, inclusive em projetos antigos). */
function docsDados(mitId) {
  const ctx = exigirProjetoDocs_(mitId);
  garantirDocsComTrava_(ctx.id, ctx.tipo);
  return montarDocs_(ctx.id, ctx.p);
}

/** Registro gerado sozinho e nunca mexido (ninguém alterou nada nele). */
const docIntocado_ = d => d.por === 'sistema' && d.status === 'NAO_INICIADA' && !d.link && !d.obs && !d.titulo && !d.data;

/**
 * Itens do projeto já com os dados do catálogo. Gerados sozinhos que deixaram de entrar (opcional / inativo) somem se
 * ninguém mexeu neles; se mexeram, ficam e podem ser excluídos. ocultos = do produto que saiu; obsoletos = os que sumiram.
 */
function itensDocs_(linhas, porId, produtos, tipo) {
  let ocultos = 0, obsoletos = 0;
  const itens = [], filhos = {}, removidos = [];
  linhas.forEach(d => { if (d.pai) (filhos[d.pai] = filhos[d.pai] || []).push(d); });
  linhas.forEach(d => {
    if (d.pai) return; // módulo: vai dentro do documento pai
    if (d.origem === 'TERMO') return; // termo de agenda: seção própria (Termos de agenda)
    if (d.origem === 'REMOVIDO') { // excluído deste projeto (mesmo obrigatório): fora da lista, do progresso e da cobrança
      const k = porId[d.docId];
      if (k) removidos.push({ id: d.id, docId: d.docId, codigo: k.codigo, nome: k.nome, fase: k.fase, em: d.em, por: d.por });
      return;
    }
    const c = porId[d.docId], mods = (filhos[d.id] || []).map(m => ({ id: m.id, modulo: m.modulo, status: m.status, titulo: m.titulo, data: m.data, link: m.link, obs: m.obs,
      statusEm: m.statusEm, statusPor: m.statusPor, em: m.em, por: m.por }));
    if (d.origem !== 'PERSONALIZADO' && !c) return; // documento tirado do catálogo
    if (c && d.origem === 'AUTO' && !produtoServe_(c, produtos)) { ocultos++; return; } // produto saiu do projeto
    const obrig = c ? obrigDe_(c, tipo) : 'OPCIONAL', saiu = d.origem === 'AUTO' && !entraSozinho_(obrig);
    if (saiu && docIntocado_(d) && !mods.length) { obsoletos++; return; }
    const base = d.origem === 'PERSONALIZADO'
      ? { codigo: d.pCodigo, nome: d.pNome, fase: FASES_DOC.indexOf(d.pFase) > -1 ? d.pFase : FASES_DOC[0], produto: 'Todos', envio: '', obrig: 'OPCIONAL', modelo: d.pModelo, grupo: '', ordem: 9999 }
      : c;
    // "SIM" gravado sozinho quando o documento era obrigatório e hoje não é (ex.: MIT010 em serviço recorrente): volta a "a definir"
    let ap = d.origem === 'AUTO' ? d.aplicavel : 'SIM';
    if (d.origem === 'AUTO' && ap === 'SIM' && d.por === 'sistema' && obrig === 'QUANDO_APLICAVEL' && !base.grupo) ap = '';
    if (saiu) ap = 'SIM'; // ficou porque alguém usou: conta como adicionado
    itens.push({ id: d.id, docId: d.docId, codigo: base.codigo, nome: base.nome, fase: base.fase, produto: base.produto, envio: base.envio, obrig: saiu ? 'OPCIONAL' : obrig,
      grupo: base.grupo, modelo: base.modelo, ordem: base.ordem, origem: saiu ? 'ADICIONADO' : d.origem, titulo: d.titulo, data: d.data, status: mods.length ? statusDosModulos_(mods) : d.status,
      statusProprio: d.status, aplicavel: ap, link: d.link, obs: d.obs, statusEm: d.statusEm, statusPor: d.statusPor, em: d.em, por: d.por, removivel: true, // obrigatório também: some deste projeto e pode ser restaurado
      modulos: mods, modsFim: mods.filter(m => m.status === 'FINALIZADA').length });
  });
  itens.sort((a, b) => FASES_DOC.indexOf(a.fase) - FASES_DOC.indexOf(b.fase) || a.ordem - b.ordem || (a.origem === 'AUTO' ? -1 : 0) - (b.origem === 'AUTO' ? -1 : 0) || (a.data || '').localeCompare(b.data || ''));
  removidos.sort((a, b) => FASES_DOC.indexOf(a.fase) - FASES_DOC.indexOf(b.fase) || a.codigo.localeCompare(b.codigo));
  return { itens: itens, ocultos: ocultos, obsoletos: obsoletos, removidos: removidos };
}

/** Status do documento com módulos: todos iguais = esse status; misturados = em andamento (finalizado só com todos finalizados). */
function statusDosModulos_(mods) {
  const s = mods[0].status;
  return mods.every(m => m.status === s) ? s : 'EM_ANDAMENTO';
}

/** Atualização da MIT013 (data da Página6): atrasada = sem data ou mais de DOCS_ATZ_DIAS dias (a mesma regra do ícone dos cards). */
function atualizacaoMit013_(s) {
  const iso = dataIso_(txt(s)), hoje = isoDeData_(new Date());
  if (!iso) return { data: '', dias: null, atrasada: true, texto: 'Sem data de atualização na MIT013' };
  const dias = Math.round((new Date(hoje + 'T12:00:00') - new Date(iso + 'T12:00:00')) / 86400000), atrasada = dias > DOCS_ATZ_DIAS;
  return { data: dataBR_(iso), dias: dias, atrasada: atrasada,
    texto: (atrasada ? 'Atualização atrasada: ' : 'Atualização em dia: ') + 'última em ' + dataBR_(iso) + (dias > 0 ? ' (há ' + dias + ' dia' + (dias === 1 ? '' : 's') + ')' : ' (hoje)') };
}

/**
 * Serviço recorrente: dias com agenda (do projeto e dos complementares dele) nos últimos DOCS_COBRANCA_DIAS dias, até hoje,
 * sem um registro do termo de validação (MIT010) com a mesma data. Não é obrigatório: serve para cobrar.
 */
var DOCS_TERMOS_MESES = 12; // termos de agenda: a tela mostra até 12 meses (a cobrança continua nos últimos DOCS_COBRANCA_DIAS)
const termoOk_ = t => !!t && (t.origem !== 'TERMO' || t.status === 'FINALIZADA'); // registro antigo (por dia) conta como feito

/**
 * Termos de agenda (MIT010 do serviço recorrente): um termo por analista por dia com agenda no projeto (e nos complementares).
 * Registro novo: linha ORIGEM=TERMO com a data e o ID do recurso (coluna MÓDULO). Registro antigo de MIT010 com data vale para o dia todo.
 * faltam (cobrança, últimos DOCS_COBRANCA_DIAS dias): por dia, os analistas sem termo finalizado.
 * detalhe: também a lista de até DOCS_TERMOS_MESES meses, analista por analista, para a tela.
 */
function termosAct_(id, linhas, agendas, compl, recs, detalhe) {
  const hoje = isoDeData_(new Date()), d0 = new Date(), d1 = new Date();
  d0.setDate(d0.getDate() - DOCS_COBRANCA_DIAS); d1.setMonth(d1.getMonth() - DOCS_TERMOS_MESES);
  const iniCob = isoDeData_(d0), iniDet = isoDeData_(d1), ini = detalhe && iniDet < iniCob ? iniDet : iniCob;
  const ids = {}, ag = {}, porChave = {}, porDia = {};
  ids[id] = 1;
  Object.keys(compl).forEach(k => { if (compl[k].principal === id) ids[k] = 1; });
  agendas.forEach(a => {
    if (!ids[a[0]] || a[2] < ini || a[2] > hoje) return;
    const k = a[1] + '|' + a[2], x = ag[k] || (ag[k] = { rec: a[1], data: a[2], minutos: 0 });
    x.minutos += a[3];
  });
  linhas.forEach(d => {
    if (d.docId !== DOC_MIT010_ACT || !d.data || d.pai) return;
    if (d.origem === 'TERMO') porChave[d.modulo + '|' + d.data] = d;
    else if (d.origem !== 'REMOVIDO') porDia[d.data] = d;
  });
  const nome = r => (recs[r] || { nome: 'Recurso excluído' }).nome;
  const termoDe = k => porChave[k] || porDia[ag[k].data] || null;
  const chaves = Object.keys(ag).sort((a, b) => ag[b].data.localeCompare(ag[a].data) || nome(ag[a].rec).localeCompare(nome(ag[b].rec), 'pt-BR'));
  const faltamDia = {};
  let total = 0, feitos = 0;
  chaves.forEach(k => {
    const x = ag[k];
    if (x.data < iniCob) return;
    total++;
    if (termoOk_(termoDe(k))) { feitos++; return; }
    const f = faltamDia[x.data] || (faltamDia[x.data] = { data: x.data, minutos: 0, recursos: [] });
    f.minutos += x.minutos; f.recursos.push(nome(x.rec));
  });
  const faltam = Object.keys(faltamDia).sort().reverse().map(k => { faltamDia[k].recursos.sort((a, b) => a.localeCompare(b, 'pt-BR')); return faltamDia[k]; });
  const r = { janela: DOCS_COBRANCA_DIAS, dias: total, registrados: feitos, semTermo: total - feitos, faltam: faltam };
  if (detalhe) {
    r.meses = DOCS_TERMOS_MESES;
    r.desde = ini;
    r.lista = chaves.map(k => {
      const x = ag[k], t = termoDe(k), rr = recs[x.rec] || {};
      return { rec: x.rec, nome: nome(x.rec), funcao: txt(rr.funcao), data: x.data, minutos: x.minutos, ok: termoOk_(t),
        termo: t ? { id: t.id, status: t.status, link: t.link, obs: t.obs, em: t.em, por: t.por, statusEm: t.statusEm, statusPor: t.statusPor, antigo: t.origem !== 'TERMO' } : null };
    });
  }
  return r;
}

/**
 * Registra ou altera termos de agenda: itens = [{ recurso, data }] (um ou vários de uma vez, ex.: o mesmo termo para a semana toda).
 * campos: { link, status, obs } (só os enviados mudam). Colar o link finaliza o termo (se o status não vier junto).
 */
function docsTermos(mitId, itens, campos) {
  const ctx = exigirProjetoDocs_(mitId), u = ctx.u;
  if (ctx.tipo !== 'ACT') throw new Error("Termos de agenda são do serviço recorrente.");
  campos = campos || {};
  const tem = k => Object.prototype.hasOwnProperty.call(campos, k);
  const vistos = {}, lista = [];
  (Array.isArray(itens) ? itens : []).forEach(x => {
    const rec = txt(x && x.recurso), data = dataIso_(x && x.data), k = rec + '|' + data;
    if (!rec || !data) throw new Error("Agenda inválida. Atualize a aba Documentação.");
    if (!vistos[k]) { vistos[k] = 1; lista.push({ rec: rec, data: data, k: k }); }
  });
  if (!lista.length) throw new Error("Escolha ao menos uma agenda.");
  if (lista.length > 300) throw new Error("Agendas demais de uma vez (máximo de 300).");
  const link = tem('link') ? linkDoc_(campos.link, "O link do termo") : null;
  let status = tem('status') ? txt(campos.status) : null;
  if (status !== null && STATUS_DOC.indexOf(status) < 0) throw new Error("Status inválido.");
  if (status === null && link) status = 'FINALIZADA'; // colou o link: termo finalizado
  const obs = tem('obs') ? seguro_(txt(campos.obs).slice(0, DOCS_MAX_TEXTO)) : null;
  if (status === null && link === null && obs === null) throw new Error("Nada para salvar.");
  // só agendas que existem neste projeto (ou nos complementares dele)
  const compl = complementaresPorId_(), ids = {}, existe = {}, recs = mapaRecursos_();
  ids[ctx.id] = 1;
  Object.keys(compl).forEach(k => { if (compl[k].principal === ctx.id) ids[k] = 1; });
  agendasRapido_().forEach(a => { if (ids[a[0]]) existe[a[1] + '|' + a[2]] = 1; });
  lista.forEach(x => { if (!existe[x.k]) throw new Error("Não há agenda de " + (recs[x.rec] ? recs[x.rec].nome : 'recurso') + " em " + x.data.split('-').reverse().join('/') + " neste projeto."); });
  let novos = 0, alterados = 0;
  comTrava_(() => {
    const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), agora = new Date(), atuais = {}, linhas = [];
    lerDocsProjeto_(ctx.id).forEach(d => { if (d.origem === 'TERMO' && d.docId === DOC_MIT010_ACT) atuais[d.modulo + '|' + d.data] = d; });
    lista.forEach(x => {
      const d = atuais[x.k];
      if (!d) {
        const st = status || 'NAO_INICIADA', mudou = st !== 'NAO_INICIADA';
        linhas.push([novoId_(), ctx.id, DOC_MIT010_ACT, '', st, 'SIM', link || '', obs || '', mudou ? agora : '', mudou ? u.email : '', "'" + x.data, 'TERMO', '', '', '', '', agora, u.email, '', x.rec]);
        novos++;
        return;
      }
      if (status !== null && status !== d.status) { sh.getRange(d._row, 5).setValue(status); sh.getRange(d._row, 9, 1, 2).setValues([[agora, u.email]]); }
      if (link !== null) sh.getRange(d._row, 7).setValue(link);
      if (obs !== null) sh.getRange(d._row, 8).setValue(obs);
      sh.getRange(d._row, 17, 1, 2).setValues([[agora, u.email]]);
      alterados++;
    });
    if (linhas.length) sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, linhas.length, CAB_DOCS_PROJETO.length).setValues(linhas);
  });
  registrarLog_('Termos de agenda', u.email + ' · ' + ctx.nome + ' · ' + novos + ' novo(s), ' + alterados + ' alterado(s)' + (status ? ' · ' + status : '') + (link ? ' · com link' : '') + ' · ' + ctx.id);
  const r = montarDocs_(ctx.id, ctx.p);
  r.msgTermos = (novos + alterados) + ' termo(s) ' + (status === 'FINALIZADA' ? 'finalizado(s)' : 'salvo(s)') + '.';
  return r;
}

/** Progresso (mesma regra da tela): só o que se aplica; "a definir" fora; grupo (MIT045) conta uma vez e, sem escolha, como pendente. */
function progressoDocs_(itens) {
  let total = 0, feitos = 0, aDefinir = 0;
  const grupos = {}, pendentes = [], definir = [];
  itens.forEach(i => {
    if (i.grupo && i.origem === 'AUTO') { const g = grupos[i.grupo] = grupos[i.grupo] || { sim: [], fase: i.fase }; if (i.aplicavel === 'SIM') g.sim.push(i); return; }
    if (i.aplicavel === 'NAO') return;
    if (i.aplicavel !== 'SIM') { aDefinir++; definir.push(i); return; }
    total++;
    if (i.status === 'FINALIZADA') feitos++; else pendentes.push(i);
  });
  Object.keys(grupos).forEach(k => {
    const g = grupos[k];
    if (!g.sim.length) { total++; pendentes.push({ codigo: k.split(' ')[0], nome: k.split(' ').slice(1).join(' ') + ' (escolher Simplificado ou Completo)', fase: g.fase, status: 'NAO_INICIADA', grupo: k }); return; }
    g.sim.forEach(i => { total++; if (i.status === 'FINALIZADA') feitos++; else pendentes.push(i); });
  });
  return { total: total, feitos: feitos, aDefinir: aDefinir, pct: total ? Math.round(feitos / total * 100) : 0, pendentes: pendentes, definir: definir };
}

function montarDocs_(id, p) {
  const catalogo = catalogoDocsRapido_(), porId = {}, produtos = produtosDe_(id);
  p = p || projetoBase_(id) || {};
  const tipo = txt(p.tipo), linhas = lerDocsProjeto_(id);
  catalogo.forEach(c => { porId[c.id] = c; });
  const r = itensDocs_(linhas, porId, produtos, tipo);
  return {
    id: id, tipo: tipo, produtos: produtos, opcoesProdutos: PRODUTOS_PROJETO, fases: FASES_DOC, itens: r.itens, ocultosPorProduto: r.ocultos, removidos: r.removidos,
    mit013: atualizacaoMit013_(p.dataAtualizacao), modulosSugeridos: modulosSugeridos_(linhas),
    termos: tipo === 'ACT' ? termosAct_(id, linhas, agendasRapido_(), complementaresPorId_(), mapaRecursos_(), true) : null,
    catalogo: catalogo.filter(c => produtoServe_(c, produtos) && obrigDe_(c, tipo) !== 'INATIVO')
      .map(c => ({ id: c.id, codigo: c.codigo, nome: c.nome, fase: c.fase, obrig: obrigDe_(c, tipo), produto: c.produto, modelo: c.modelo }))
  };
}
/** Módulos para sugerir: os que o projeto já usa (mais usados primeiro) e depois a lista padrão. */
function modulosSugeridos_(linhas) {
  const n = {}, nome = {};
  linhas.forEach(d => { if (d.pai && d.modulo) { const k = normNome_(d.modulo); n[k] = (n[k] || 0) + 1; nome[k] = nome[k] || d.modulo; } });
  const usados = Object.keys(n).sort((a, b) => n[b] - n[a] || nome[a].localeCompare(nome[b], 'pt-BR')).map(k => nome[k]);
  return usados.concat(MODULOS_SUGERIDOS.filter(m => !n[normNome_(m)]));
}
const mapaRecursos_ = () => { const m = {}; recursosRapido_().forEach(r => { m[r.id] = r; }); return m; };

/** Linha do registro no projeto (conferindo que é dele). */
function registroDoc_(id, regId) {
  const d = lerDocsProjeto_(id).find(x => x.id === txt(regId));
  if (!d) throw new Error("Documento não encontrado no projeto. Atualize a aba Documentação.");
  return d;
}
const linkDoc_ = (v, rot) => { const s = txt(v); if (!s) return ''; if (!/^https?:\/\/\S+$/i.test(s)) throw new Error(rot + " precisa ser um link (https://...)."); return s.slice(0, 1000); };

/**
 * Altera um documento do projeto. campos (só os enviados mudam): { status, aplicavel: 'SIM'|'NAO'|'', link, obs, titulo, data }.
 * Status muda data e usuário da última mudança de status. No grupo do MIT045, marcar um como aplicável marca o outro como não aplicável.
 */
function docsSalvar(mitId, regId, campos) {
  const ctx = exigirProjetoDocs_(mitId), u = ctx.u;
  campos = campos || {};
  const tem = k => Object.prototype.hasOwnProperty.call(campos, k);
  if (tem('status') && STATUS_DOC.indexOf(txt(campos.status)) < 0) throw new Error("Status inválido.");
  if (tem('aplicavel') && ['SIM', 'NAO', ''].indexOf(txt(campos.aplicavel)) < 0) throw new Error("Escolha Aplicável ou Não aplicável.");
  const link = tem('link') ? linkDoc_(campos.link, "O link do documento") : null, data = tem('data') ? dataIso_(campos.data) : null;
  const modulo = tem('modulo') ? txt(campos.modulo).replace(/\s+/g, ' ').slice(0, 60) : null;
  if (modulo !== null && !modulo) throw new Error("Informe o nome do módulo.");
  if (tem('data') && txt(campos.data) && !data) throw new Error("Data inválida.");
  const catalogo = catalogoDocsRapido_();
  let resumo = '';
  comTrava_(() => {
    const d = registroDoc_(ctx.id, regId), c = catalogo.find(x => x.id === d.docId), sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), agora = new Date();
    const irmaos = lerDocsProjeto_(ctx.id), mods = irmaos.filter(x => x.pai === d.id);
    if (d.pai && tem('aplicavel')) throw new Error("Módulo não tem \"aplicável\": use o documento ou exclua o módulo.");
    // link novo colado (sem status junto): o documento fica finalizado e, se estava "a definir"/não aplicável, passa a aplicável
    const finalizarPeloLink = !!link && link !== d.link && !tem('status') && !mods.length && d.status !== 'FINALIZADA';
    if (link && link !== d.link && d.origem === 'AUTO' && !d.pai && d.aplicavel !== 'SIM' && !tem('aplicavel')) campos.aplicavel = 'SIM';
    if (finalizarPeloLink) campos.status = 'FINALIZADA';
    if (mods.length && tem('status') && txt(campos.status) !== d.status) throw new Error("Este documento tem módulos: o status vem deles. Mude o status de cada módulo.");
    if (modulo !== null) {
      if (!d.pai) throw new Error("Só módulos têm nome de módulo.");
      if (irmaos.some(x => x.pai === d.pai && x.id !== d.id && normNome_(x.modulo) === normNome_(modulo))) throw new Error("Já existe o módulo " + modulo + " neste documento.");
      sh.getRange(d._row, 20).setValue(seguro_(modulo));
      resumo += ' módulo=' + modulo;
    }
    if (tem('aplicavel') && d.origem === 'AUTO') {
      const ap = txt(campos.aplicavel);
      if (c && obrigDe_(c, ctx.tipo) === 'OBRIGATORIO' && !c.grupo && ap !== 'SIM') throw new Error("Documento obrigatório: sempre se aplica ao projeto.");
      sh.getRange(d._row, 6).setValue(ap);
      if (c && c.grupo && ap === 'SIM') // MIT045: o outro do grupo deixa de se aplicar
        lerDocsProjeto_(ctx.id).filter(x => x.origem === 'AUTO' && x.id !== d.id && (catalogo.find(k => k.id === x.docId) || {}).grupo === c.grupo)
          .forEach(x => sh.getRange(x._row, 6).setValue('NAO'));
      resumo += ' aplicável=' + (ap || 'a definir');
    }
    if (tem('status') && txt(campos.status) !== d.status) {
      sh.getRange(d._row, 5).setValue(txt(campos.status));
      sh.getRange(d._row, 9, 1, 2).setValues([[agora, u.email]]);
      resumo += ' status=' + txt(campos.status);
    }
    if (link !== null) { sh.getRange(d._row, 7).setValue(link); resumo += ' link'; }
    if (tem('obs')) { sh.getRange(d._row, 8).setValue(seguro_(txt(campos.obs).slice(0, DOCS_MAX_TEXTO))); resumo += ' obs'; }
    if (tem('titulo')) sh.getRange(d._row, 4).setValue(seguro_(txt(campos.titulo).slice(0, 200)));
    if (data !== null) sh.getRange(d._row, 11).setValue(data ? "'" + data : '');
    sh.getRange(d._row, 17, 1, 2).setValues([[agora, u.email]]);
    const pai = d.pai ? irmaos.find(x => x.id === d.pai) : null;
    resumo = (c ? c.codigo + ' ' + c.nome : pai ? pai.pCodigo + ' ' + pai.pNome : d.pCodigo + ' ' + d.pNome) + (d.pai ? ' / ' + d.modulo : '') + ' ·' + resumo;
  });
  registrarLog_('Documentação alterada', u.email + ' · ' + ctx.nome + ' · ' + resumo + ' · ' + ctx.id);
  return montarDocs_(ctx.id, ctx.p);
}

/**
 * Adiciona um documento ao projeto: d.docId = do catálogo (opcional, ou mais um registro de qualquer documento, ex.: outra ata)
 * ou d.personalizado = { codigo, nome, fase, modelo }. d.titulo e d.data identificam o registro (opcionais).
 */
function docsAdicionar(mitId, d) {
  const ctx = exigirProjetoDocs_(mitId), u = ctx.u;
  d = d || {};
  const titulo = txt(d.titulo).slice(0, 200), data = dataIso_(d.data), link = linkDoc_(d.link, "O link do documento");
  if (txt(d.data) && !data) throw new Error("Data inválida.");
  let linha, rot;
  if (d.personalizado) {
    const p = d.personalizado, codigo = txt(p.codigo).toUpperCase().slice(0, 20), nome = txt(p.nome).replace(/\s+/g, ' ').slice(0, 200), fase = FASES_DOC.find(f => f === txt(p.fase));
    if (!codigo) throw new Error("Informe o código do documento (ex.: MIT099).");
    if (nome.length < 3) throw new Error("Informe o nome do documento.");
    if (!fase) throw new Error("Escolha a fase do documento.");
    const modelo = linkDoc_(p.modelo, "O link do modelo");
    linha = [novoId_(), ctx.id, 'PERSONALIZADO', seguro_(titulo), 'NAO_INICIADA', 'SIM', '', '', '', '', data ? "'" + data : '', 'PERSONALIZADO', seguro_(codigo), seguro_(nome), fase, modelo, new Date(), u.email, '', ''];
    rot = codigo + ' ' + nome + ' (personalizado)';
  } else {
    const c = catalogoDocsRapido_().find(x => x.id === txt(d.docId));
    if (!c || obrigDe_(c, ctx.tipo) === 'INATIVO') throw new Error("Documento não encontrado no catálogo.");
    if (!produtoServe_(c, produtosDe_(ctx.id))) throw new Error("Este documento é de " + c.produto + ", que não está nos produtos do projeto.");
    const doProjeto = lerDocsProjeto_(ctx.id), excluido = doProjeto.find(x => x.docId === c.id && !x.pai && x.origem === 'REMOVIDO');
    if (excluido && !doProjeto.some(x => x.docId === c.id && !x.pai && x.origem !== 'REMOVIDO')) { const rr = docsRestaurar(mitId, excluido.id); return link ? docsSalvar(mitId, excluido.id, { link: link }) : rr; }
    const jaTem = doProjeto.some(x => x.docId === c.id && !x.pai && x.origem !== 'REMOVIDO');
    linha = [novoId_(), ctx.id, c.id, seguro_(titulo), 'NAO_INICIADA', 'SIM', '', '', '', '', data ? "'" + data : '', jaTem ? 'REGISTRO' : 'ADICIONADO', '', '', '', '', new Date(), u.email, '', ''];
    rot = c.codigo + ' ' + c.nome + (jaTem ? ' (mais um registro)' : '');
  }
  if (link) { linha[4] = 'FINALIZADA'; linha[6] = link; linha[8] = new Date(); linha[9] = u.email; rot += ' · com link (finalizado)'; } // já com o link: entra finalizado
  comTrava_(() => { const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO); sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, 1, CAB_DOCS_PROJETO.length).setValues([linha]); });
  registrarLog_('Documento adicionado', u.email + ' · ' + ctx.nome + ' · ' + rot + ' · ' + ctx.id);
  const r = montarDocs_(ctx.id, ctx.p);
  r.novo = linha[0];
  return r;
}

/**
 * Abre um documento do projeto em módulos (árvore): modulos = ['Financeiro', 'Compras'] ou 'Financeiro, Compras'.
 * Repetidos (no pedido ou já no documento) são ignorados. Cada módulo começa "Não iniciada".
 */
function docsAdicionarModulos(mitId, regId, modulos) {
  const ctx = exigirProjetoDocs_(mitId);
  const nomes = (Array.isArray(modulos) ? modulos : txt(modulos).split(/[,;\n]+/)).map(m => txt(m).replace(/\s+/g, ' ').slice(0, 60)).filter(Boolean);
  if (!nomes.length) throw new Error("Informe ao menos um módulo (ex.: Financeiro).");
  let novos = [], pai = null;
  comTrava_(() => {
    const todos = lerDocsProjeto_(ctx.id);
    pai = todos.find(x => x.id === txt(regId));
    if (!pai) throw new Error("Documento não encontrado no projeto. Atualize a aba Documentação.");
    if (pai.pai) throw new Error("Um módulo não se divide em outros módulos: adicione no documento.");
    if (pai.aplicavel === 'NAO' && pai.origem === 'AUTO') throw new Error("Documento marcado como não aplicável: não recebe módulos.");
    const ja = {}, vistos = {};
    todos.filter(x => x.pai === pai.id).forEach(x => { ja[normNome_(x.modulo)] = 1; });
    nomes.forEach(n => { const k = normNome_(n); if (!ja[k] && !vistos[k]) { vistos[k] = 1; novos.push(n); } });
    if (!novos.length) throw new Error("Esses módulos já estão neste documento.");
    if (Object.keys(ja).length + novos.length > DOCS_MAX_MODULOS) throw new Error("No máximo " + DOCS_MAX_MODULOS + " módulos por documento.");
    const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), agora = new Date();
    const linhas = novos.map(n => [novoId_(), ctx.id, pai.docId, '', 'NAO_INICIADA', 'SIM', '', '', '', '', '', 'MODULO', '', '', '', '', agora, ctx.u.email, pai.id, seguro_(n)]);
    sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, linhas.length, CAB_DOCS_PROJETO.length).setValues(linhas);
  });
  registrarLog_('Módulos do documento', ctx.u.email + ' · ' + ctx.nome + ' · ' + (pai.origem === 'PERSONALIZADO' ? pai.pCodigo : pai.docId) + ' · ' + novos.join(', ') + ' · ' + ctx.id);
  return montarDocs_(ctx.id, ctx.p);
}

/** Remove um documento adicionado (opcional, personalizado ou registro extra). Obrigatórios e "quando aplicável" não saem. */
function docsRemover(mitId, regId) {
  const ctx = exigirProjetoDocs_(mitId), catalogoRm = catalogoDocsRapido_();
  let rot = '';
  comTrava_(() => {
    const d = registroDoc_(ctx.id, regId);
    if (d.origem === 'REMOVIDO') throw new Error("Este documento já foi excluído do projeto.");
    const c = d.origem === 'AUTO' && !d.pai ? catalogoRm.find(x => x.id === d.docId) : null;
    const marcar = !!(c && entraSozinho_(obrigDe_(c, ctx.tipo))); // obrigatório/quando aplicável: marca (senão voltaria sozinho)
    const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), mods = lerDocsProjeto_(ctx.id).filter(x => x.pai === d.id);
    if (marcar) { sh.getRange(d._row, 12).setValue('REMOVIDO'); sh.getRange(d._row, 17, 1, 2).setValues([[new Date(), ctx.u.email]]); }
    apagarLinhas_(sh, (marcar ? [] : [d]).concat(mods).map(x => x._row)); // de baixo para cima, vizinhas juntas
    rot = d.pai ? 'módulo ' + d.modulo + ' de ' + d.docId : (d.origem === 'PERSONALIZADO' ? d.pCodigo + ' ' + d.pNome : d.docId + (d.titulo ? ' · ' + d.titulo : '')) + (mods.length ? ' (com ' + mods.length + ' módulo(s))' : '');
  });
  registrarLog_('Documento removido', ctx.u.email + ' · ' + ctx.nome + ' · ' + rot + ' · ' + ctx.id);
  return montarDocs_(ctx.id, ctx.p);
}

/** Volta para o projeto um documento excluído (obrigatório ou "quando aplicável"), com o que já tinha (status, link, observação). */
function docsRestaurar(mitId, regId) {
  const ctx = exigirProjetoDocs_(mitId);
  let rot = '';
  comTrava_(() => {
    const d = registroDoc_(ctx.id, regId);
    if (d.origem !== 'REMOVIDO') throw new Error("Este documento já está no projeto.");
    const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO);
    sh.getRange(d._row, 12).setValue('AUTO');
    sh.getRange(d._row, 17, 1, 2).setValues([[new Date(), ctx.u.email]]);
    rot = d.docId;
  });
  registrarLog_('Documento restaurado', ctx.u.email + ' · ' + ctx.nome + ' · ' + rot + ' · ' + ctx.id);
  return montarDocs_(ctx.id, ctx.p);
}

/** Produtos do projeto (seleção múltipla). Documentos de produto que entrou passam a aparecer; de produto que saiu, ficam ocultos. */
function projetoSalvarProdutos(mitId, produtos) {
  const ctx = exigirProjetoDocs_(mitId), lista = normalizarProdutos_(produtos), catalogo = catalogoDocsRapido_();
  comTrava_(() => {
    gravarProdutos_(ctx.id, lista, ctx.u.email);
    garantirDocsProjeto_(ctx.id, lista, catalogo, lerDocsProjeto_(ctx.id), ctx.tipo);
  });
  registrarLog_('Produtos do projeto', ctx.u.email + ' · ' + ctx.nome + ' · ' + (lista.join(', ') || 'nenhum') + ' · ' + ctx.id);
  return montarDocs_(ctx.id, ctx.p);
}

/** Editor: inclui os obrigatórios em todos os projetos da base (os antigos também ganham sozinhos ao abrir a aba). */
function prepararDocumentosTodos() {
  soEditor_();
  const catalogo = lerCatalogoDocs_(), prods = lerProdutos_(), compl = complementaresPorId_();
  let total = 0, projetos = 0;
  comTrava_(() => {
    const todos = lerDocsProjeto_(''), porProj = {};
    todos.forEach(d => { (porProj[d.mit] = porProj[d.mit] || []).push(d); });
    getProjetos_().forEach(p => {
      const id = extrairIDLimpo(p.mit013);
      if (!id || compl[id]) return;
      const n = garantirDocsProjeto_(id, prods[id] ? prods[id].produtos : [], catalogo, porProj[id] || [], txt(p.tipo));
      if (n) { total += n; projetos++; }
    });
  });
  registrarLog_('Documentação preparada', total + ' documento(s) em ' + projetos + ' projeto(s)');
  return total + " documento(s) obrigatório(s) incluído(s) em " + projetos + " projeto(s).";
}

/** MIT007 enviada pelo Cockpit: o documento do projeto passa a "Enviada por e-mail" com a data de hoje. Nunca impede o envio. */
function registrarEnvioMit007_(ref, u) {
  try {
    const id = ref && typeof ref === 'object' ? txt(ref.id) : '';
    if (!id || complementaresPorId_()[id] || !projetoBase_(id)) return;
    garantirDocsComTrava_(id);
    const hoje = isoDeData_(new Date());
    comTrava_(() => {
      const d = lerDocsProjeto_(id).find(x => x.docId === DOC_MIT007 && x.origem === 'AUTO');
      if (!d) return;
      const sh = abaCockpit_(ABA_DOCS_PROJETO, CAB_DOCS_PROJETO), agora = new Date();
      if (d.status !== 'FINALIZADA' && d.status !== 'ENVIADA_EMAIL') {
        sh.getRange(d._row, 5).setValue('ENVIADA_EMAIL');
        sh.getRange(d._row, 9, 1, 2).setValues([[agora, u.email]]);
      }
      sh.getRange(d._row, 11).setValue("'" + hoje); // data do último envio
      sh.getRange(d._row, 17, 1, 2).setValues([[agora, u.email]]);
    });
  } catch (e) { registrarLog_('MIT007 não registrada na documentação', String(e.message || e).slice(0, 200)); }
}

// =========================================================================
// PAINEL DE DOCUMENTAÇÃO (aba "Documentação" do topo) E COBRANÇA POR E-MAIL
//  - Projetos da base que a pessoa vê (sem complementares). Obrigatórios que faltam entram de uma vez (uma trava só).
//  - Cobrança: um e-mail por responsável (vínculos ativos de pessoas com acesso ativo), com as pendências de todos
//    os projetos dele. Projeto sem ninguém vinculado: vai para quem está cobrando.
// =========================================================================
var ROT_STATUS_DOC = { NAO_INICIADA: 'Não iniciada', EM_ANDAMENTO: 'Em andamento', ENVIADA_EMAIL: 'Enviada por e-mail', ENVIADA_ASSINATURA: 'Enviada para assinatura', FINALIZADA: 'Finalizada' };

/** Projetos visíveis com os documentos montados. ids (opcional) = { id: 1 } para limitar. */
function painelProjetos_(u, ids) {
  const vis = projetosVisiveis_(u), compl = complementaresPorId_(), catalogo = catalogoDocsRapido_(), prods = lerProdutos_(), vistos = {}, lista = [];
  getProjetos_().forEach(p => {
    const id = extrairIDLimpo(p.mit013);
    if (!id || vistos[id] || compl[id] || (ids && !ids[id]) || !podeVerProjeto_(vis, id, compl)) return;
    vistos[id] = 1;
    lista.push({ id: id, p: p, tipo: txt(p.tipo), produtos: prods[id] ? prods[id].produtos : [] });
  });
  const agrupa = ls => { const m = {}; ls.forEach(d => { (m[d.mit] = m[d.mit] || []).push(d); }); return m; };
  let por = agrupa(lerDocsProjeto_(''));
  if (lista.some(x => docsFaltando_(x.id, x.produtos, catalogo, por[x.id] || [], x.tipo).length)) {
    comTrava_(() => { const atual = agrupa(lerDocsProjeto_('')); lista.forEach(x => garantirDocsProjeto_(x.id, x.produtos, catalogo, atual[x.id] || [], x.tipo)); });
    por = agrupa(lerDocsProjeto_(''));
  }
  const porId = {}, acessos = {}, resp = {}, agendas = agendasRapido_(), recs = mapaRecursos_(), enc = encerramentosRapido_();
  catalogo.forEach(c => { porId[c.id] = c; });
  // encerrado = alguém confirmou "Encerrou" e a data fim da MIT013 ainda é a da confirmação (mesma regra da lista de projetos)
  const encerrado = x => { const e = enc[x.id]; return !!(e && e.situacao === 'ENCERRADO' && e.dataFim === txt(x.p.dataFim)); };
  acessosRapido_().forEach(a => { if (a.ativo) acessos[a.email] = a; });
  vinculosRapido_().forEach(v => { if (v.status === 'ATIVO' && acessos[v.email]) (resp[v.mitId] = resp[v.mitId] || []).push(v.email); });
  return lista.map(x => {
    const ls = por[x.id] || [];
    return {
      id: x.id, cliente: txt(x.p.cliente) && txt(x.p.cliente) !== '-' ? txt(x.p.cliente) : 'Projeto', codigo: codigoProjeto_(x.p), tipo: x.tipo,
      cpgp: txt(x.p.cpgp), gpp: txt(x.p.gpp), produtos: x.produtos, mit013: atualizacaoMit013_(x.p.dataAtualizacao), encerrado: encerrado(x), dataFim: txt(x.p.dataFim),
      termos: x.tipo === 'ACT' ? termosAct_(x.id, ls, agendas, compl, recs) : null,
      itens: itensDocs_(ls, porId, x.produtos, x.tipo).itens,
      responsaveis: (resp[x.id] || []).filter((e, i, a) => a.indexOf(e) === i).map(e => ({ email: e, nome: acessos[e].nome, cargo: acessos[e].cargo }))
    };
  });
}

/** Chamado pelo site: tudo do painel de documentação (gráficos e tabela são montados na tela). */
function docsPainel() {
  const u = exigirUsuario_();
  return {
    hoje: isoDeData_(new Date()), fases: FASES_DOC, atzDias: DOCS_ATZ_DIAS, janelaTermos: DOCS_COBRANCA_DIAS, maxDestinatarios: DOCS_MAX_DEST,
    projetos: painelProjetos_(u).map(x => Object.assign(x, {
      itens: x.itens.map(i => ({ docId: i.docId, codigo: i.codigo, nome: i.nome, fase: i.fase, status: i.status, aplicavel: i.aplicavel, obrig: i.obrig, grupo: i.grupo, origem: i.origem, data: i.data, titulo: i.titulo,
        modulos: (i.modulos || []).map(m => ({ modulo: m.modulo, status: m.status })) }))
    }))
  };
}

/** Pendências por responsável dos projetos escolhidos (só projetos com algo a cobrar). */
function montarCobranca_(u, ids) {
  const lista = Array.isArray(ids) ? ids.map(txt).filter(Boolean) : [];
  if (!lista.length) throw new Error("Escolha ao menos um projeto para cobrar.");
  if (lista.length > 500) throw new Error("Projetos demais de uma vez.");
  const filtro = {};
  lista.forEach(i => { filtro[i] = 1; });
  const projetos = painelProjetos_(u, filtro), comPend = [], semPend = [];
  projetos.forEach(x => {
    const pr = progressoDocs_(x.itens), termos = x.termos ? x.termos.faltam : [];
    if (pr.pendentes.length || pr.definir.length || x.mit013.atrasada || termos.length) comPend.push(Object.assign(x, { pr: pr, termosFaltam: termos }));
    else semPend.push(x.cliente + (x.codigo ? ' (' + x.codigo + ')' : ''));
  });
  const dest = {};
  comPend.forEach(x => {
    const rs = x.responsaveis.length ? x.responsaveis : [{ email: u.email, nome: u.nome, cargo: u.cargo }];
    rs.forEach(r => {
      const d = dest[r.email] = dest[r.email] || { email: r.email, nome: r.nome || r.email, cargo: r.cargo || '', projetos: [], semResponsavel: 0 };
      d.projetos.push(x);
      if (!x.responsaveis.length) d.semResponsavel++;
    });
  });
  const destinatarios = Object.keys(dest).map(k => dest[k]).sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));
  return { destinatarios: destinatarios, semPendencia: semPend, projetos: comPend.length, naoEncontrados: lista.length - projetos.length };
}

const assuntoCobranca_ = n => "Documentação pendente (MITs) - " + n + " projeto" + (n === 1 ? '' : 's');

/** E-mail de cobrança de um responsável: { html, texto }. */
function emailCobranca_(d, mensagem, por) {
  const esc = t => String(t == null ? '' : t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const url = urlCockpit_(), quando = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'), txtL = [];
  const li = (t, cor) => `<li style="margin: 0 0 4px;${cor ? ' color: ' + cor + ';' : ''}">${t}</li>`;
  const modsPend = i => (i.modulos || []).filter(m => m.status !== 'FINALIZADA');
  const blocos = d.projetos.map(x => {
    const pr = x.pr, partes = [], tl = [x.cliente + (x.codigo ? ' (' + x.codigo + ')' : '') + ' - ' + pr.feitos + ' de ' + pr.total + ' finalizados (' + pr.pct + '%)'];
    if (x.mit013.atrasada) { partes.push(`<p style="margin: 8px 0; color: #b91c1c;"><b>MIT013:</b> ${esc(x.mit013.texto)}</p>`); tl.push('  MIT013: ' + x.mit013.texto); }
    FASES_DOC.forEach(f => {
      const ps = pr.pendentes.filter(i => i.fase === f);
      if (!ps.length) return;
      partes.push(`<p style="margin: 10px 0 4px; font-weight: bold; color: #002233;">${esc(f)}</p><ul style="margin: 0; padding-left: 18px;">` +
        ps.map(i => li(`<b>${esc(i.codigo)}</b> · ${esc(i.nome)}${i.titulo ? ' (' + esc(i.titulo) + ')' : ''} <span style="color: #64748b;">— ${esc(ROT_STATUS_DOC[i.status] || i.status)}</span>` +
          (modsPend(i).length ? `<div style="font-size: 12px; color: #475569; margin: 2px 0 0 4px;">Módulos pendentes: ${modsPend(i).map(m => esc(m.modulo) + ' (' + esc(ROT_STATUS_DOC[m.status] || m.status) + ')').join(', ')}</div>` : ''))).join('') + '</ul>');
      tl.push('  ' + f + ':');
      ps.forEach(i => tl.push('   - ' + i.codigo + ' ' + i.nome + (i.titulo ? ' (' + i.titulo + ')' : '') + ' - ' + (ROT_STATUS_DOC[i.status] || i.status) +
        (modsPend(i).length ? ' | módulos pendentes: ' + modsPend(i).map(m => m.modulo + ' (' + (ROT_STATUS_DOC[m.status] || m.status) + ')').join(', ') : '')));
    });
    if (pr.definir.length) {
      partes.push(`<p style="margin: 10px 0 4px; font-weight: bold; color: #002233;">A definir se se aplicam</p><ul style="margin: 0; padding-left: 18px;">` +
        pr.definir.map(i => li(`<b>${esc(i.codigo)}</b> · ${esc(i.nome)}`)).join('') + '</ul>');
      tl.push('  A definir: ' + pr.definir.map(i => i.codigo + ' ' + i.nome).join('; '));
    }
    if (x.termosFaltam.length) {
      const mostra = x.termosFaltam.slice(0, 15);
      partes.push(`<p style="margin: 10px 0 4px; font-weight: bold; color: #002233;">MIT010 (termo de validação) sem registro para agendas dos últimos ${DOCS_COBRANCA_DIAS} dias</p><ul style="margin: 0; padding-left: 18px;">` +
        mostra.map(t => li(`${dataBR_(t.data)} — ${esc(t.recursos.join(', '))} (${fmtMinutos_(t.minutos)})`)).join('') +
        (x.termosFaltam.length > mostra.length ? li('e mais ' + (x.termosFaltam.length - mostra.length) + ' dia(s)', '#64748b') : '') + '</ul>');
      tl.push('  MIT010 sem registro: ' + x.termosFaltam.map(t => dataBR_(t.data)).join(', '));
    }
    txtL.push(tl.join('\n'));
    const cor = pr.pct >= 100 ? '#16a34a' : pr.pct >= 50 ? '#00a3c4' : '#f59e0b';
    return `<div style="border: 1px solid #e2e8f0; border-radius: 8px; padding: 14px 16px; margin: 0 0 14px;">
      <div style="font-size: 15px; font-weight: bold; color: #002233;">${esc(x.cliente)}${x.codigo ? ` <span style="font-weight: normal; color: #64748b;">(${esc(x.codigo)})</span>` : ''}</div>
      <div style="font-size: 12px; color: #475569; margin-top: 2px;">${esc(nomeTipo(x.tipo))} · ${pr.feitos} de ${pr.total} documentos finalizados (${pr.pct}%)</div>
      <div style="height: 6px; background: #e2e8f0; border-radius: 3px; margin-top: 8px;"><div style="height: 6px; width: ${Math.min(100, pr.pct)}%; background: ${cor}; border-radius: 3px;"></div></div>
      <div style="font-size: 13px; color: #334155;">${partes.join('')}</div></div>`;
  });
  const msg = txt(mensagem);
  const html = `<div style="font-family: Verdana, Arial, sans-serif; background: #f1f5f9; padding: 30px 10px; color: #002233;">
    <div style="max-width: 640px; margin: 0 auto; background: #ffffff; border: 1px solid #e2e8f0; border-top: 5px solid #00DBFF; border-radius: 8px; overflow: hidden;">
      <div style="padding: 24px 30px; border-bottom: 1px solid #e2e8f0;">${LOGO_SVG}
        <div style="font-size: 13px; font-weight: 700; color: #002233; text-transform: uppercase; letter-spacing: 1px; margin-top: 14px;">Documentação das MITs</div>
        <div style="font-size: 22px; font-weight: bold; margin-top: 4px;">Pendências dos seus projetos</div></div>
      <div style="padding: 24px 30px; font-size: 14px; line-height: 1.6; color: #334155;">
        <p style="margin: 0 0 12px;">Olá, <b>${esc(d.nome)}</b>!</p>
        ${msg ? `<p style="margin: 0 0 14px; white-space: pre-line; border-left: 3px solid #00DBFF; padding-left: 10px;">${esc(msg)}</p>` : ''}
        <p style="margin: 0 0 16px;">Estes são os documentos que ainda faltam nos projetos em que você está:</p>
        ${blocos.join('')}
        ${url ? `<a href="${esc(url)}" style="display: inline-block; margin-top: 6px; padding: 12px 24px; background: #00DBFF; color: #002233; text-decoration: none; border-radius: 6px; font-weight: bold;">Abrir o Cockpit</a>` : ''}
      </div>
      <div style="padding: 14px 30px; background: #f8fafc; font-size: 11px; color: #94a3b8;">Enviado por ${esc(por)} pelo ${esc(NOME_APP)} em ${quando}.</div>
    </div></div>`;
  const texto = 'Olá, ' + d.nome + '!\n\n' + (msg ? msg + '\n\n' : '') + 'Documentos que ainda faltam nos seus projetos:\n\n' + txtL.join('\n\n') + (url ? '\n\nCockpit: ' + url : '') + '\n\nEnviado por ' + por + '.';
  return { html: html, texto: texto };
}

/** Chamado pelo site: quem vai receber e o que vai em cada e-mail (nada é enviado). */
function docsCobrancaPrevia(ids, mensagem) {
  const u = exigirUsuario_(), c = montarCobranca_(u, ids), msg = txt(mensagem).slice(0, DOCS_MAX_MSG);
  return {
    assunto: assuntoCobranca_(c.projetos), projetos: c.projetos, semPendencia: c.semPendencia, naoEncontrados: c.naoEncontrados, maxDestinatarios: DOCS_MAX_DEST, eu: u.email,
    destinatarios: c.destinatarios.map(d => ({
      email: d.email, nome: d.nome, cargo: d.cargo, semResponsavel: d.semResponsavel, html: emailCobranca_(d, msg, u.nome || u.email).html,
      projetos: d.projetos.map(x => ({ id: x.id, cliente: x.cliente, codigo: x.codigo, pendentes: x.pr.pendentes.length, aDefinir: x.pr.definir.length, mit013Atrasada: x.mit013.atrasada, termos: x.termosFaltam.length }))
    }))
  };
}

/** Chamado pelo site: envia a cobrança. op = { mensagem, copiaParaMim, excluir: [e-mails que não devem receber] }. */
function docsCobrancaEnviar(ids, op) {
  const u = exigirUsuario_(), c = montarCobranca_(u, ids);
  op = op || {};
  const msg = txt(op.mensagem).slice(0, DOCS_MAX_MSG), fora = {};
  (Array.isArray(op.excluir) ? op.excluir : []).forEach(e => { fora[txt(e).toLowerCase()] = 1; });
  const alvo = c.destinatarios.filter(d => !fora[d.email]);
  if (!alvo.length) throw new Error(c.destinatarios.length ? "Escolha ao menos um destinatário." : "Nenhuma pendência nos projetos escolhidos: nada a cobrar.");
  if (alvo.length > DOCS_MAX_DEST) throw new Error("No máximo " + DOCS_MAX_DEST + " pessoas por envio. Filtre menos projetos.");
  const enviados = [], falhas = [], por = u.nome || u.email;
  alvo.forEach(d => {
    try {
      const e = emailCobranca_(d, msg, por), opcoes = { htmlBody: e.html, name: NOME_APP, replyTo: u.email };
      if (op.copiaParaMim && d.email !== u.email) opcoes.cc = u.email;
      GmailApp.sendEmail(d.email, assuntoCobranca_(d.projetos.length), e.texto, opcoes);
      enviados.push(d.email);
    } catch (e) { falhas.push({ email: d.email, erro: String(e.message || e).slice(0, 150) }); }
  });
  registrarLog_('Cobrança de documentação', u.email + ' · ' + enviados.length + ' e-mail(s) · ' + c.projetos + ' projeto(s)' + (enviados.length ? ' · ' + enviados.join(', ') : '') + (falhas.length ? ' · falhas: ' + falhas.map(f => f.email).join(', ') : ''));
  return {
    enviados: enviados, falhas: falhas,
    msg: enviados.length ? "Cobrança enviada para " + enviados.length + " pessoa" + (enviados.length === 1 ? '' : 's') + "." + (falhas.length ? " " + falhas.length + " falhou(aram)." : '') : "Nenhum e-mail enviado: " + falhas.map(f => f.erro).join('; ')
  };
}
