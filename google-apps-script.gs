/**
 * ============================================================================
 *  Cadastro de Atletas de Jiu-Jitsu — backend em Google Planilhas
 * ============================================================================
 *
 *  COMO INSTALAR
 *  1. Crie uma planilha nova em https://sheets.new e dê um nome a ela
 *     (ex.: "Cadastro Jiu-Jitsu").
 *  2. Na planilha: menu Extensões > Apps Script.
 *  3. Apague o conteúdo do editor e cole TODO este arquivo.
 *  4. Troque o valor de TOKEN abaixo por uma senha longa e sua.
 *  5. Salve (ícone de disquete).
 *  6. Clique em "Implantar" > "Nova implantação".
 *       - Tipo: "Aplicativo da Web"
 *       - Executar como: "Eu" (sua conta)
 *       - Quem pode acessar: "Qualquer pessoa"
 *  7. Autorize o acesso quando o Google pedir (aparece um aviso de app não
 *     verificado: "Avançado" > "Acessar <nome do projeto>").
 *  8. Copie a URL gerada (termina em /exec) e cole no app, em Nuvem.
 *
 *  IMPORTANTE: sempre que alterar este código, use "Implantar" >
 *  "Gerenciar implantações" > editar (lápis) > Versão: "Nova versão".
 *  Criar uma implantação nova gera outra URL.
 *
 *  SEGURANÇA: a URL /exec fica acessível a quem a tiver, por isso o TOKEN.
 *  Não publique a URL nem o token. Como aqui há nomes de menores, telefones e
 *  filiação, trate os dois como senha.
 * ============================================================================
 */

const TOKEN = 'troque-isto-por-uma-senha-longa-e-aleatoria';

const ABA_ALUNOS = 'Alunos';
const ABA_CONFIG = 'Academia';
const COL_JSON   = 'DADOS_JSON';

/** Ponto de entrada das gravações e leituras vindas do app. */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (req.token !== TOKEN) {
      return saida({ ok: false, erro: 'Token inválido. Confira o campo Token no app.' });
    }
    if (req.acao === 'salvar')   return saida(salvarTudo(req));
    if (req.acao === 'carregar') return saida(carregarTudo());
    if (req.acao === 'ping')     return saida({ ok: true, servico: 'cadastro-jiujitsu' });

    return saida({ ok: false, erro: 'Ação desconhecida: ' + req.acao });
  } catch (err) {
    return saida({ ok: false, erro: String(err && err.message ? err.message : err) });
  }
}

/** Aberto no navegador, o /exec só confirma que a implantação está de pé. */
function doGet() {
  return saida({ ok: true, servico: 'cadastro-jiujitsu', versao: 1 });
}

function saida(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* -------------------------------------------------------------------------- */
/*  Gravação                                                                   */
/* -------------------------------------------------------------------------- */

/**
 * O app envia as tabelas já prontas (cabeçalho + linhas), então toda a regra
 * de negócio — nomes de faixa, contagem de graus, medalhas — vive num lugar só.
 * Aqui a planilha é reescrita por completo para espelhar o app.
 */
function salvarTudo(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tabelas = req.tabelas || {};
  const nomes = Object.keys(tabelas);

  if (!nomes.length) return { ok: false, erro: 'Nenhuma tabela recebida.' };

  nomes.forEach(function (nome) { escreverTabela(ss, nome, tabelas[nome]); });
  escreverConfig(ss, req.config || {}, (req.alunos || []).length);

  return {
    ok: true,
    alunos: (req.alunos || []).length,
    abas: nomes,
    em: new Date().toISOString()
  };
}

function escreverTabela(ss, nome, tabela) {
  const cab = tabela.cab || [];
  const linhas = tabela.linhas || [];
  if (!cab.length) return;

  let sh = ss.getSheetByName(nome);
  if (!sh) sh = ss.insertSheet(nome);
  sh.clear();

  // Normaliza o comprimento de cada linha para o setValues não recusar.
  const dados = [cab].concat(linhas.map(function (l) {
    const c = (l || []).slice(0, cab.length);
    while (c.length < cab.length) c.push('');
    return c.map(function (v) { return v == null ? '' : v; });
  }));

  const iJson = cab.indexOf(COL_JSON);
  if (iJson >= 0) {
    // JSON longo precisa ficar como texto puro, sem a planilha tentar interpretar.
    sh.getRange(1, iJson + 1, dados.length, 1).setNumberFormat('@');
  }

  sh.getRange(1, 1, dados.length, cab.length).setValues(dados);

  const hCab = sh.getRange(1, 1, 1, cab.length);
  hCab.setFontWeight('bold').setBackground('#eceff3').setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 28);

  try { sh.autoResizeColumns(1, Math.min(cab.length, 26)); } catch (err) {}

  if (iJson >= 0) {
    sh.setColumnWidth(iJson + 1, 120);
    sh.hideColumns(iJson + 1);   // coluna técnica: é ela que devolve os dados ao app
  }
  if (linhas.length) {
    sh.getRange(2, 1, linhas.length, cab.length).setVerticalAlignment('middle');
  }
}

function escreverConfig(ss, cfg, qtd) {
  let sh = ss.getSheetByName(ABA_CONFIG);
  if (!sh) sh = ss.insertSheet(ABA_CONFIG);
  sh.clear();
  sh.getRange(1, 1, 6, 2).setValues([
    ['Campo', 'Valor'],
    ['Academia / equipe', cfg.academia || ''],
    ['Professor responsável', cfg.professor || ''],
    ['Endereço / contato', cfg.endereco || ''],
    ['Alunos sincronizados', qtd],
    ['Última sincronização', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss')]
  ]);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#eceff3');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 2);
}

/* -------------------------------------------------------------------------- */
/*  Leitura                                                                    */
/* -------------------------------------------------------------------------- */

function carregarTudo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(ABA_ALUNOS);
  if (!sh) return { ok: true, alunos: [], config: lerConfig(ss) };

  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return { ok: true, alunos: [], config: lerConfig(ss) };

  const cab = vals[0].map(String);
  const iJson = cab.indexOf(COL_JSON);
  if (iJson < 0) {
    return { ok: false, erro: 'A aba "' + ABA_ALUNOS + '" não tem a coluna ' + COL_JSON +
                             '. Envie os dados do app uma vez antes de baixar.' };
  }

  const alunos = [];
  for (let i = 1; i < vals.length; i++) {
    const s = String(vals[i][iJson] || '').trim();
    if (!s) continue;
    try { alunos.push(JSON.parse(s)); } catch (err) {}
  }
  return { ok: true, alunos: alunos, config: lerConfig(ss) };
}

function lerConfig(ss) {
  const sh = ss.getSheetByName(ABA_CONFIG);
  if (!sh) return null;
  const v = sh.getDataRange().getValues();
  const mapa = {};
  v.forEach(function (l) { mapa[String(l[0])] = String(l[1] == null ? '' : l[1]); });
  return {
    academia:  mapa['Academia / equipe'] || '',
    professor: mapa['Professor responsável'] || '',
    endereco:  mapa['Endereço / contato'] || ''
  };
}

/* -------------------------------------------------------------------------- */
/*  Teste manual: rode esta função no editor para conferir o acesso à planilha. */
/* -------------------------------------------------------------------------- */
function testarLeitura() {
  const r = carregarTudo();
  Logger.log('Alunos encontrados: ' + (r.alunos ? r.alunos.length : 0));
  Logger.log(JSON.stringify(r.config));
}
