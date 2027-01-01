/**
 * BIBLIOTECA DE TAREFAS PESSOAIS · Google Sheets + App da Web
 *
 * Abas da planilha: Tarefas · Projetos · Compras · Rotina · Doces · Pesquisas · Gastos · Listas · Regras
 * Legenda = código curto (D, C, M, S...). Pode ter vários, separados por vírgula ("D, C"), nunca por "/".
 * Categoria = a gaveta: palavra inteira (Saúde, Doces...), uma só por item.
 * Tags = os adesivos: palavras inteiras (Curso, Livre...), podem ser várias, separadas por vírgula.
 * A aba Listas guarda as legendas com o significado, as categorias, as tags, as pessoas e os status do site.
 *
 * Responsável = quem faz a tarefa (Alana, Samuel...), também pode ter mais de um.
 * Pessoa = de quem é ou sobre quem é (ex.: a Alana liga, mas o assunto é do Samuel). Pode ter mais de uma.
 * Projetos: aba Projetos (ID PJ001...). Na aba Tarefas, a coluna "Projetos" tem os IDs dos projetos da tarefa.
 * Regras: aba Regras (ID da regra, descrição, Ligada Sim/Não). O site liga e desliga por lá.
 * Subtarefas: na aba Tarefas, a coluna "Tarefa mãe" tem o ID da tarefa principal (ex.: T012).
 * O site protege tudo com senha (menu 📚 Biblioteca > Definir senha do site).
 */

const ABAS = {
  Tarefas:   { prefixo: 'T', colunas: ['ID', 'Legenda', 'Tarefa', 'Categoria', 'Tags', 'Responsável', 'Pessoa', 'Data', 'Valor', 'Status', 'Observação', 'Feito em', 'Tarefa mãe', 'Projetos'] },
  Projetos:  { prefixo: 'PJ', colunas: ['ID', 'Projeto', 'Legenda', 'Categoria', 'Tags', 'Status', 'Observação'] },
  Compras:   { prefixo: 'C', colunas: ['ID', 'Legenda', 'Item', 'Categoria', 'Tags', 'Pessoa', 'Preço', 'Onde', 'Status', 'Observação'] },
  Rotina:    { prefixo: 'R', colunas: ['ID', 'Período', 'Item', 'Frequência', 'Observação', 'Último feito'] },
  Doces:     { prefixo: 'V', colunas: ['ID', 'Data', 'Movimento', 'Quem', 'Quantidade', 'Produto', 'Valor', 'Pago?', 'Observação'] },
  Pesquisas: { prefixo: 'P', colunas: ['ID', 'Tema', 'Item', 'Quanto / Horário', 'Época / Função', 'Receita / Notas'] },
  Gastos:    { prefixo: 'G', colunas: ['ID', 'Data', 'Descrição', 'Pessoa', 'Valor', 'Tipo', 'Observação'] },
  Listas:    { prefixo: '',  colunas: ['Legenda', 'Significado', 'Categoria', 'Tags', 'Responsável', 'Status'] },
  Regras:    { prefixo: '',  colunas: ['ID', 'Regra', 'Ligada'] }
};
const COLUNAS_DATA = ['Data', 'Feito em', 'Último feito'];
const COLUNAS_VALOR = ['Valor', 'Preço'];
const COLUNAS_MULTI = ['Legenda', 'Tags', 'Responsável', 'Pessoa', 'Projetos']; // vários valores na célula, separados por vírgula: "D, C" 
const DIAS_LOGIN = 60; // o celular fica conectado por 60 dias

/* ---------- Menu da planilha ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📚 Biblioteca')
    .addItem('Definir senha do site', 'definirSenha')
    .addItem('Arrumar abas e colunas', 'configurarPlanilha')
    .addItem('Desconectar todos os celulares', 'desconectarTodos')
    .addToUi();
}

function configurarPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // planilha ainda no formato antigo (Categorias, sem Legenda): não cria coluna, para não misturar os dois formatos
  const antiga = ['Tarefas', 'Projetos', 'Compras'].some(function (nome) {
    const sh = ss.getSheetByName(nome); if (!sh) return false;
    const cab = cabecalho_(sh); return cab.indexOf('Categorias') >= 0 && cab.indexOf('Legenda') < 0;
  });
  if (antiga) {
    SpreadsheetApp.getUi().alert('As colunas ainda estão no formato antigo (Tags e Categorias). Troque para Legenda, Categoria e Tags antes de usar este botão. Nada foi mudado.');
    return;
  }
  ss.setSpreadsheetLocale('pt_BR');
  Object.keys(ABAS).forEach(function (nome) {
    let sh = ss.getSheetByName(nome);
    if (!sh) sh = ss.insertSheet(nome);
    const cols = ABAS[nome].colunas;
    const largura = Math.max(sh.getLastColumn(), 1);
    const cab = sh.getRange(1, 1, 1, largura).getValues()[0].map(String);
    // acrescenta só as colunas que faltam, no fim; nunca apaga nada
    cols.forEach(function (c) {
      if (cab.indexOf(c) < 0) {
        const vazia = cab.indexOf('');
        const pos = vazia >= 0 ? vazia + 1 : cab.length + 1;
        sh.getRange(1, pos).setValue(c);
        cab[pos - 1] = c;
      }
    });
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setFontColor('#ffffff').setBackground('#6b4599');
  });
  SpreadsheetApp.getActive().toast('Abas conferidas. Nada foi apagado.', '📚 Biblioteca', 5);
}

function definirSenha() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Senha do site', 'Digite a senha que vai abrir o site (mínimo 4 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const s = r.getResponseText().trim();
  if (s.length < 4) { ui.alert('A senha precisa ter pelo menos 4 caracteres.'); return; }
  PropertiesService.getScriptProperties().setProperty('senha', hash_(s));
  ui.alert('Senha salva! Use essa senha para entrar no site.');
}

function desconectarTodos() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).forEach(function (k) { if (k.indexOf('tok_') === 0) props.deleteProperty(k); });
  SpreadsheetApp.getActive().toast('Todos os celulares vão pedir a senha de novo.', '📚 Biblioteca', 5);
}

/* ---------- Site ---------- */

/** Endereço do site no Cloudflare. Depois de publicar, cole aqui (ex.: 'https://biblioteca-tarefas.pages.dev/').
 *  Com ele preenchido, o link /exec só leva para o site. Vazio: o próprio link /exec abre o site. */
const SITE_URL = 'https://tarefas-pessoais.pages.dev/';

/** Funções que o site pode chamar pelo fetch (doPost). */
const API_SITE = { entrar: entrar, carregar: carregar, salvar: salvar, salvarVarios: salvarVarios, excluir: excluir };

function doPost(e) {
  let saida;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API_SITE[req.fn];
    if (typeof fn !== 'function') throw new Error('Função não permitida: ' + req.fn);
    const dados = fn.apply(null, req.args || []);
    saida = { ok: true, dados: dados === undefined ? null : dados };
  } catch (err) {
    saida = { ok: false, erro: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

/* O site abre direto por este link /exec. O script busca a versão mais nova do site no GitHub,
   então mudanças no site entram sozinhas: só é preciso colar este código de novo quando ELE mudar. */
const SITE_GITHUB = 'https://raw.githubusercontent.com/oracaobomdiajesus-art/tarefas-pessoais/main/index.html';

function doGet() {
  const cache = CacheService.getScriptCache();
  let html = '', erro = '';
  try {
    const r = UrlFetchApp.fetch(SITE_GITHUB + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      html = r.getContentText();
      if (html.length < 95000) cache.put('site', html, 21600);
    } else erro = 'GitHub respondeu ' + r.getResponseCode();
  } catch (e) { erro = String(e && e.message || e); }
  if (!html) html = cache.get('site') || '';
  if (!html) {
    // Plano B: o próprio navegador busca o site no GitHub (não depende de permissão do script).
    html = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="font:16px Arial,sans-serif;text-align:center;padding:40px 16px;color:#6b4599">' +
      '<p id="m">📚 Abrindo a Biblioteca…</p><script>' +
      'fetch(' + JSON.stringify(SITE_GITHUB) + '+"?t="+Date.now()).then(function(r){if(!r.ok)throw new Error("GitHub "+r.status);return r.text();})' +
      '.then(function(h){document.open();document.write(h);document.close();})' +
      '.catch(function(e){document.getElementById("m").innerHTML="Não consegui abrir o site. Mande um print para o Claude.<br><small>"+' +
      JSON.stringify(erro) + '+" / "+e.message+"</small>";});' +
      '</script></body></html>';
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Biblioteca de Tarefas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function entrar(senha) {
  const salva = PropertiesService.getScriptProperties().getProperty('senha');
  if (!salva) throw new Error('A senha ainda não foi criada. Na planilha, use o menu 📚 Biblioteca > Definir senha do site.');
  if (hash_(String(senha || '')) !== salva) { Utilities.sleep(800); throw new Error('Senha incorreta.'); }
  const token = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('tok_' + token, String(Date.now() + DIAS_LOGIN * 864e5));
  return token;
}

function carregar(token) {
  checar_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dados = {};
  // lê todas as abas da planilha (aba nova aparece no site sem mudar este código)
  ss.getSheets().forEach(function (sh) { dados[sh.getName()] = ler_(ss, sh.getName()); });
  Object.keys(ABAS).forEach(function (nome) { if (!dados[nome]) dados[nome] = ler_(ss, nome); });
  return dados;
}

/** Cria ou atualiza uma linha. item = { ID: 'T012', Tarefa: '...', ... }. Sem ID = linha nova. */
function salvar(token, aba, item) {
  checar_(token);
  return comTrava_(function () { return salvar_(aba, item); });
}

/** Salva várias linhas de uma vez (ex.: ligar várias tarefas a um projeto). */
function salvarVarios(token, aba, itens) {
  checar_(token);
  return comTrava_(function () { return (itens || []).map(function (it) { return salvar_(aba, it); }); });
}

function salvar_(aba, item) {
  if (aba === 'Listas') throw new Error('Aba inválida.');
  const sh = aba_(aba);
  const cab = cabecalho_(sh);
  const iId = cab.indexOf('ID');
  if (iId < 0) throw new Error('A aba ' + aba + ' não tem a coluna ID.');
  let linha = -1;
  if (item.ID) linha = acharLinha_(sh, iId, item.ID);
  if (linha < 0 && !item.ID) item.ID = proximoId_(sh, iId, ABAS[aba] ? ABAS[aba].prefixo : aba.charAt(0).toUpperCase());
  const atual = linha > 0 ? sh.getRange(linha, 1, 1, cab.length).getValues()[0] : cab.map(function () { return ''; });
  const nova = cab.map(function (c, i) {
    if (!(c in item)) return atual[i];
    return paraPlanilha_(c, item[c]);
  });
  if (linha > 0) sh.getRange(linha, 1, 1, cab.length).setValues([nova]);
  else sh.appendRow(nova);
  return item.ID;
}

/** Apaga uma linha. Na aba Tarefas também apaga as subtarefas dela. */
function excluir(token, aba, id) {
  checar_(token);
  if (aba === 'Listas') throw new Error('Aba inválida.');
  return comTrava_(function () {
    const sh = aba_(aba);
    const cab = cabecalho_(sh);
    const iId = cab.indexOf('ID');
    const iMae = cab.indexOf('Tarefa mãe');
    const vals = sh.getDataRange().getValues();
    for (let r = vals.length - 1; r >= 1; r--) {
      const ehEla = String(vals[r][iId]) === String(id);
      const ehFilha = iMae >= 0 && String(vals[r][iMae]) === String(id);
      if (ehEla || ehFilha) sh.deleteRow(r + 1);
    }
    // projeto apagado: tira o ID dele das tarefas
    if (aba === 'Projetos') {
      const t = aba_('Tarefas'), ct = cabecalho_(t), iP = ct.indexOf('Projetos');
      if (iP >= 0 && t.getLastRow() > 1) {
        const rg = t.getRange(2, iP + 1, t.getLastRow() - 1, 1), v = rg.getValues();
        rg.setValues(v.map(function (x) {
          return [String(x[0]).split(/\s*,\s*/).filter(function (p) { return p && p !== String(id); }).join(', ')];
        }));
      }
    }
    return true;
  });
}

/* ---------- Ajudantes ---------- */

function comTrava_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Abre a aba; se não existir e for conhecida, cria com o cabeçalho. */
function aba_(nome) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    if (!ABAS[nome]) throw new Error('Aba não encontrada: ' + nome);
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, ABAS[nome].colunas.length).setValues([ABAS[nome].colunas]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#6b4599');
    sh.setFrozenRows(1);
  }
  return sh;
}

function checar_(token) {
  if (!token) throw new Error('LOGIN');
  const props = PropertiesService.getScriptProperties();
  const ate = Number(props.getProperty('tok_' + token) || 0);
  if (!ate || ate < Date.now()) { props.deleteProperty('tok_' + token); throw new Error('LOGIN'); }
}

function hash_(s) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'biblioteca:' + s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}

function cabecalho_(sh) {
  return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (c) { return String(c).trim(); });
}

function ler_(ss, nome) {
  const sh = ss.getSheetByName(nome);
  if (!sh) return { colunas: ABAS[nome].colunas, linhas: [] };
  const vals = sh.getDataRange().getValues();
  const cab = vals.shift().map(function (c) { return String(c).trim(); });
  const fuso = ss.getSpreadsheetTimeZone();
  const linhas = vals.filter(function (r) { return r.some(function (v) { return v !== ''; }); }).map(function (r) {
    const o = {};
    cab.forEach(function (c, i) {
      if (!c) return;
      let v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, fuso, 'dd/MM/yyyy');
      else if (typeof v === 'number' && COLUNAS_VALOR.indexOf(c) >= 0) v = v.toFixed(2).replace('.', ',');
      else v = String(v);
      o[c] = v;
    });
    return o;
  });
  return { colunas: cab.filter(String), linhas: linhas };
}

function paraPlanilha_(col, v) {
  v = v == null ? '' : String(v).trim();
  if (v === '') return '';
  if (COLUNAS_DATA.indexOf(col) >= 0) {
    const m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    const iso = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    return v;
  }
  if (COLUNAS_VALOR.indexOf(col) >= 0 || col === 'Quantidade') {
    let t = v.replace(/[R$\s]/g, '');
    if (t.indexOf(',') >= 0) t = t.replace(/\./g, '').replace(',', '.');
    const n = Number(t);
    return isNaN(n) ? v : n;
  }
  if (COLUNAS_MULTI.indexOf(col) >= 0) {
    return v.split(/\s*[,;\/]\s*/).filter(String).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(', ');
  }
  if (/^[=+\-@]/.test(v)) return "'" + v; // evita virar fórmula
  return v;
}

function acharLinha_(sh, iId, id) {
  const ids = sh.getRange(1, iId + 1, sh.getLastRow(), 1).getValues();
  for (let r = 1; r < ids.length; r++) if (String(ids[r][0]) === String(id)) return r + 1;
  return -1;
}

function proximoId_(sh, iId, prefixo) {
  const ids = sh.getLastRow() > 1 ? sh.getRange(2, iId + 1, sh.getLastRow() - 1, 1).getValues() : [];
  let max = 0;
  ids.forEach(function (r) {
    const n = Number(String(r[0]).replace(/\D/g, ''));
    if (n > max) max = n;
  });
  return prefixo + String(max + 1).padStart(3, '0');
}
