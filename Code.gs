/**
 * ============================================================
 *  CLEALCO · PORTAL DE SOLICITAÇÕES — Code.gs
 * ============================================================
 *  Este arquivo cobre:
 *   1) Servir o Index.html como Web App (doGet)
 *   2) Criar/conferir as abas da planilha, JÁ SEPARADAS POR
 *      UNIDADE (Queiroz / Clementina) — setupPlanilha
 *   3) Login do PPCM (validarLoginPPCM) — lista de usuários
 *      compartilhada entre as duas unidades
 *   4) Leitura das solicitações por tipo + unidade
 *      (getSolicitacoes)
 *   5) Atualização de Status PCM / N° Solicitação / Aprovação
 *      (atualizarSolicitacao)
 *   6) Inserção de novas solicitações (inserirSolicitacao) —
 *      pronto para quando os formulários forem construídos.
 *
 *  IMPORTANTE: rode setupPlanilha() UMA VEZ manualmente
 *  (selecione a função no editor do Apps Script e clique em
 *  "Executar") para criar todas as abas — de AMBAS as unidades —
 *  com os cabeçalhos corretos antes de usar o Portal.
 * ============================================================
 */

// ------------------------------------------------------------
// CONFIGURAÇÃO
// ------------------------------------------------------------

// ------------------------------------------------------------
// ID DA PLANILHA — cole aqui o ID exato (fica na URL da planilha:
// docs.google.com/spreadsheets/d/ESSE-PEDACO-AQUI/edit).
//
// Isso resolve um problema conhecido do Apps Script: quando o
// código roda pelo site publicado (Web App) em vez de rodar
// manualmente no editor, SpreadsheetApp.getActiveSpreadsheet()
// às vezes não consegue determinar com certeza qual planilha usar
// e pode ler dados vazios/errados. Apontando o ID exato, isso
// nunca mais acontece, não importa de onde o código seja chamado.
// ------------------------------------------------------------
var SPREADSHEET_ID = '1nf3o9TEaNOss2e7vQisQ-aMgfkYknNPb2qQrmuGHMZg';

function getPlanilha() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID === 'COLE_AQUI_O_ID_DA_PLANILHA') {
    // Ainda não configurado — usa o comportamento antigo como fallback
    // (funciona no editor, mas pode falhar no site publicado).
    return SpreadsheetApp.getActiveSpreadsheet();
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ------------------------------------------------------------
// PASTA DO DRIVE PARA ANEXOS (orçamentos em PDF, etc.)
//
// Crie uma pasta no seu Google Drive (ex: "Anexos - Portal Clealco"),
// abra ela, copie o ID que aparece na URL
// (drive.google.com/drive/folders/ESSE-PEDACO-AQUI) e cole abaixo.
// Se deixar em branco, os anexos vão parar na raiz do Drive da
// conta que está rodando o script — funciona, mas fica bagunçado.
// ------------------------------------------------------------
// ------------------------------------------------------------
// PASTAS DO DRIVE PARA ANEXOS (orçamentos em PDF, etc.) — uma por unidade.
// ------------------------------------------------------------
var PASTA_ANEXOS_QUEIROZ_ID = '1u5abjkBaqXsrOPdqtplPcf5lAt9JA28I';
var PASTA_ANEXOS_CLEMENTINA_ID = '17tz-tIGyT-RpLUkXqX9rcyYzydbxNqWc';

function getPastaAnexos(unidade) {
  return unidade === 'clementina' ? PASTA_ANEXOS_CLEMENTINA_ID : PASTA_ANEXOS_QUEIROZ_ID;
}

// Pastas onde ficam as Notas Fiscais emitidas (PPCM anexa na Gestão PPCM).
var PASTA_NF_QUEIROZ_ID = '1L_lNtDuqDG_tvG4tYWRxy7FtbYCXaE-C';
var PASTA_NF_CLEMENTINA_ID = '1NwS87ZhrNByCI1a6NIyvGiexEOKmzew1';
function getPastaNF(unidade) {
  return unidade === 'clementina' ? PASTA_NF_CLEMENTINA_ID : PASTA_NF_QUEIROZ_ID;
}

var SHEET_USUARIOS_GERAL = 'Usuários Solicitantes'; // login único — as próprias pessoas se cadastram aqui


// Unidades disponíveis. A chave (ex: 'queiroz') é o que o
// front-end envia; o "label" é usado para montar o nome da aba.
var UNIDADES = {
  queiroz: { label: 'Queiroz' },
  clementina: { label: 'Clementina' }
};

// Estrutura de colunas por tipo de solicitação (igual para as
// duas unidades — só o nome da aba muda).
var TIPOS = {
  materiais: {
    nomeBase: 'Solicitação de Materiais',
    // Cabeçalhos limpos: sem espaço (usa _), sem símbolo, tudo por extenso.
    colunas: ['Data', 'Solicitante', 'Codigo', 'Material', 'Quantidade',
              'Preco_Unitario', 'Preco_Total', 'Setor', 'Centro_Custo', 'Tipo', 'Observacoes',
              'Anexo', 'Status_PCM', 'Numero_Solicitacao', 'O.S', 'Aprovacao'],
    // chaves seguras usadas nos objetos JS (mesma ordem das colunas acima).
    chaves: ['data', 'solicitante', 'codigo', 'material', 'quantidade',
             'precoUnitario', 'precoTotal', 'setor', 'centroCusto', 'tipo', 'observacoes',
             'anexo', 'statusPcm', 'numSolicitacao', 'os', 'aprovacao']
  },
  servicos: {
    nomeBase: 'Solicitação de Serviço',
    // Sem Descricao_Detalhada — virou redundante com Observacao.
    colunas: ['Data', 'Solicitante', 'Setor', 'Codigo', 'Numero_OS', 'Servico', 'Valor',
              'Centro_Custo', 'Numero_Orcamento', 'Tipo', 'Equipamento',
              'Fornecedor', 'Numero_ETA', 'Observacao', 'Anexo',
              'Status_PCM', 'Numero_Solicitacao', 'Aprovacao', 'ID_Grupo'],
    chaves: ['data', 'solicitante', 'setor', 'codigo', 'numOS', 'servico', 'valor',
             'centroCusto', 'numeroOrcamento', 'tipo', 'equipamento',
             'fornecedor', 'numETA', 'observacao', 'anexo',
             'statusPcm', 'numSolicitacao', 'aprovacao', 'grupo']
  },
  notafiscal: {
    nomeBase: 'Solicitação de Nota Fiscal',
    // Sem Numero_Solicitacao nem Aprovacao — Nota Fiscal não passa por
    // esse fluxo. Ordem alinhada com a planilha antiga (print de referência).
    colunas: ['Data', 'Status_PCM', 'Solicitante', 'Unidade', 'Tipo_NF', 'NFe_Entrada',
              'Codigo_Fornecedor', 'Fornecedor', 'Quantidade', 'Codigo', 'Material',
              'Preco_Unitario', 'Preco_Total', 'Setor', 'Centro_Custo',
              'Transporte', 'Observacoes', 'Anexo', 'Arquivo_NF'],
    chaves: ['data', 'statusPcm', 'solicitante', 'unidade', 'tipoNF', 'nfeEntrada',
             'codigoFornecedor', 'fornecedor', 'quantidade', 'codigo', 'material',
             'precoUnitario', 'precoTotal', 'setor', 'centroCusto',
             'transporte', 'observacoes', 'anexo', 'arquivoNF']
  },
  eta: {
    nomeBase: 'Solicitação de ETA',
    // Sem Numero_Solicitacao nem Aprovacao — ETA (Elaboração Técnica de
    // Aquisição) não passa por esse fluxo. "Fornecedor" continua sendo o
    // nome da coluna por baixo, mas no formulário aparece como
    // "Fornecedores Indicados".
    colunas: ['Data', 'Solicitante', 'Setor', 'Fornecedor', 'Tipo', 'Descricao',
              'Valor', 'Observacoes', 'Anexo', 'Status_PCM'],
    chaves: ['data', 'solicitante', 'setor', 'fornecedor', 'tipo', 'descricao',
             'valor', 'observacoes', 'anexo', 'statusPcm']
  },
  cadastro: {
    nomeBase: 'Cadastro de Materiais',
    // Sem Numero_Solicitacao nem Aprovacao — Cadastro não passa por esse fluxo.
    // 'Codigo' não é mais pedido no formulário (o item ainda não tem código);
    // a coluna continua na planilha para o PPCM preencher depois, se quiser.
    // 'Fabricante' fica no fim pra não deslocar as linhas já existentes.
    colunas: ['Data', 'Solicitante', 'Codigo', 'Material', 'Unidade',
              'Setor', 'Observacoes', 'Anexo', 'Status_PCM', 'Fabricante'],
    chaves: ['data', 'solicitante', 'codigo', 'material', 'unidade',
             'setor', 'observacoes', 'anexo', 'statusPcm', 'fabricante']
  }
};

// Só Materiais e Serviço passam por aprovação. ETA, Nota Fiscal e
// Cadastro de Materiais não têm esse fluxo — a coluna "Aprovacao"
// continua existindo na planilha por consistência, mas fica em
// branco pra esses três tipos (nunca ganha "Aguardando" sozinho).
var TIPOS_COM_APROVACAO = ['materiais', 'servicos'];

// ------------------------------------------------------------
// FLUXO DE APROVAÇÃO EM 3 NÍVEIS
//
// Cada setor cai num "grupo" do Nível 1. Passando pelo Nível 1, o grupo
// sobe pra um "grupo" do Nível 2. Todo mundo desce pro Nível 3, que é
// único. Gerência Industrial e ETA pulam 1 e 2 e vão direto pro 3.
//
// Status conforme a solicitação avança:
//   Aguardando -> (1ª aprovação) -> Pré Aprovado
//              -> (2ª aprovação) -> Pré Aprovado 1
//              -> (3ª aprovação) -> Aprovado
// Reprovar em qualquer nível joga direto pra "Reprovado" (final).
//
// Gerência Industrial / ETA nascem direto em "Pré Aprovado 1" (pulam
// pro Nível 3 sem passar pelos dois primeiros).
// ------------------------------------------------------------

var SETOR_PARA_GRUPO_N1 = {
  'Elétrica': 'Elétrica/Instrumentação/Automação',
  'Mecânica': 'Mecânica/Caldeiraria/Civil',
  'Usinagem': 'Mecânica/Caldeiraria/Civil',
  'Fábrica de Açúcar': 'Fábrica de Açúcar/Tratamento de Caldo',
  'Tratamento de Caldo': 'Fábrica de Açúcar/Tratamento de Caldo',
  'Destilaria': 'Destilaria',
  'Extração de Caldo': 'Extração de Caldo',
  'Geração de Vapor': 'Geração de Vapor'
};

var GRUPO_N1_PARA_N2 = {
  'Elétrica/Instrumentação/Automação': 'Manutenções',
  'Mecânica/Caldeiraria/Civil': 'Manutenções',
  'Fábrica de Açúcar/Tratamento de Caldo': 'Fábrica/Destilaria',
  'Destilaria': 'Fábrica/Destilaria',
  'Extração de Caldo': 'Extração e Utilidades',
  'Geração de Vapor': 'Extração e Utilidades'
};

var SETORES_DIRETO_N3 = ['Gerência Industrial'];
var GRUPO_N3_NOME = 'Aprovação Final';

// Aprovação única (não passa pelos 3 níveis): cobre o setor "Laboratório"
// e o setor "ETA" (Estação de Tratamento de Água) — dentro de Materiais
// e Serviços — porque o responsável pelas duas áreas é a mesma pessoa.
// (Isso não tem nada a ver com a "Solicitação de ETA", que é Elaboração
// Técnica de Aquisição — um tipo de solicitação totalmente diferente,
// que não passa por aprovação nenhuma.)
var GRUPO_LABORATORIO_ETA = 'Laboratório / ETA';
var SETORES_LABORATORIO_ETA = ['Laboratório', 'ETA'];

var GRUPOS_FLUXO_APROVACAO = [
  { nivel: 0, grupo: GRUPO_LABORATORIO_ETA },
  { nivel: 1, grupo: 'Elétrica/Instrumentação/Automação' },
  { nivel: 1, grupo: 'Mecânica/Caldeiraria/Civil' },
  { nivel: 1, grupo: 'Fábrica de Açúcar/Tratamento de Caldo' },
  { nivel: 1, grupo: 'Destilaria' },
  { nivel: 1, grupo: 'Extração de Caldo' },
  { nivel: 1, grupo: 'Geração de Vapor' },
  { nivel: 2, grupo: 'Manutenções' },
  { nivel: 2, grupo: 'Fábrica/Destilaria' },
  { nivel: 2, grupo: 'Extração e Utilidades' },
  { nivel: 3, grupo: GRUPO_N3_NOME }
];

var SHEET_FLUXO_APROVACAO = 'Fluxo_Aprovacao'; // nome base — vira "Fluxo_Aprovacao - Queiroz" / "- Clementina"

function nomeAbaFluxo(unidade) {
  return SHEET_FLUXO_APROVACAO + ' - ' + (unidade === 'clementina' ? 'Clementina' : 'Queiroz');
}

/**
 * Dado o setor de uma solicitação (de Materiais ou Serviços) e o status
 * atual dela, devolve { nivel, grupo } de quem precisa agir agora, ou
 * null se já está numa situação final (Aprovado/Reprovado) ou o status
 * é desconhecido.
 *
 * Nível 0 = aprovação única (Laboratório/ETA) — um passo só, não sobe
 * pra mais nenhum nível depois.
 */
function proximaEtapaAprovacao(setor, statusAtual) {
  statusAtual = statusAtual || 'Aguardando';

  // Setor "Laboratório" ou setor "ETA" (Estação de Tratamento de Água)
  // têm aprovação única, com o mesmo aprovador — não passam pelos 3 níveis.
  if (SETORES_LABORATORIO_ETA.indexOf(setor) > -1) {
    if (statusAtual === 'Aguardando') return { nivel: 0, grupo: GRUPO_LABORATORIO_ETA };
    return null;
  }

  if (SETORES_DIRETO_N3.indexOf(setor) > -1) {
    // Gerência Industrial: só existe o Nível 3 pra eles.
    if (statusAtual === 'Pré Aprovado 1') return { nivel: 3, grupo: GRUPO_N3_NOME };
    return null;
  }

  var grupoN1 = SETOR_PARA_GRUPO_N1[setor];
  if (!grupoN1) return null;

  if (statusAtual === 'Aguardando') return { nivel: 1, grupo: grupoN1 };

  var grupoN2 = GRUPO_N1_PARA_N2[grupoN1];
  if (statusAtual === 'Pré Aprovado') return { nivel: 2, grupo: grupoN2 };
  if (statusAtual === 'Pré Aprovado 1') return { nivel: 3, grupo: GRUPO_N3_NOME };

  return null; // Aprovado, Reprovado, ou status não reconhecido
}

/**
 * Status inicial de aprovação pra uma nova solicitação, dado o setor.
 * Gerência Industrial já nasce em "Pré Aprovado 1" (pula os dois
 * primeiros níveis). Laboratório e ETA (como setor) nascem em
 * "Aguardando" mesmo — o próximo passo deles é a aprovação única, não
 * o Nível 1. Os demais nascem em "Aguardando" também.
 */
function statusInicialAprovacao(setor) {
  return SETORES_DIRETO_N3.indexOf(setor) > -1 ? 'Pré Aprovado 1' : 'Aguardando';
}

/**
 * Próximo status depois de uma aprovação nesse nível. Nível 0 =
 * aprovação única, fecha direto em "Aprovado".
 */
function proximoStatusAposAprovar(nivel, n2Direto) {
  if (nivel === 0) return 'Aprovado';
  if (nivel === 1) return 'Pré Aprovado';
  if (nivel === 2) return n2Direto ? 'Aprovado' : 'Pré Aprovado 1'; // n2Direto: linha 99 "N2_APROVA_DIRETO" = Sim
  return 'Aprovado'; // nível 3
}


/**
 * Lê a aba "Fluxo_Aprovacao" e devolve todas as linhas (nível, grupo,
 * nome do aprovador) — usada tanto pra tela de Aprovações (saber quem
 * pode aprovar o quê) quanto pra tela de Fluxograma (editar).
 */
/**
 * Adiciona ao Fluxo_Aprovacao (nas duas unidades) qualquer grupo que
 * ainda não exista lá — sem apagar nem mexer nos aprovadores que você
 * já configurou. Rode essa função (pelo editor do Apps Script) uma vez
 * depois de atualizar o código, sempre que um grupo novo for criado
 * (como o "Laboratório / ETA").
 */
function sincronizarGruposFluxoAprovacao() {
  var ss = getPlanilha();
  ['queiroz', 'clementina'].forEach(function (unidade) {
    var nomeAba = nomeAbaFluxo(unidade);
    var aba = ss.getSheetByName(nomeAba);
    if (!aba) return; // aba ainda nem existe — deixa o setupPlanilha() criar do zero

    var existentes = getFluxoAprovacao(unidade).map(function (l) { return l.nivel + '|' + l.grupo; });
    GRUPOS_FLUXO_APROVACAO.forEach(function (g) {
      var chave = g.nivel + '|' + g.grupo;
      if (existentes.indexOf(chave) === -1) {
        aba.appendRow([g.nivel, g.grupo, '']);
      }
    });
  });
}

function getFluxoAprovacao(unidade) {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAbaFluxo(unidade));
  if (!aba || aba.getLastRow() < 2) return [];

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxNivel = header.indexOf('Nivel');
  var idxGrupo = header.indexOf('Grupo');
  var idxNome = header.indexOf('Nome_Aprovador');

  var linhas = [];
  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    linhas.push({
      linha: i + 2,
      nivel: Number(linha[idxNivel]) || 0,
      grupo: linha[idxGrupo] || '',
      nomeAprovador: linha[idxNome] || ''
    });
  }
  return linhas;
}

/**
 * Atualiza o nome do aprovador de um grupo específico (usado pela tela
 * de Fluxograma, quando o PCM troca quem aprova cada etapa).
 */
function atualizarAprovadorFluxo(nivel, grupo, nomeAprovador, unidade) {
  var ss = getPlanilha();
  var nomeAba = nomeAbaFluxo(unidade);
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxNivel = header.indexOf('Nivel');
  var idxGrupo = header.indexOf('Grupo');
  var idxNome = header.indexOf('Nome_Aprovador');

  for (var i = 1; i < dados.length; i++) {
    if (Number(dados[i][idxNivel]) === Number(nivel) && dados[i][idxGrupo] === grupo) {
      aba.getRange(i + 1, idxNome + 1).setValue(nomeAprovador);
      return { ok: true };
    }
  }
  // Linha de configuração (nível 99): cria na primeira vez.
  if (Number(nivel) === 99) {
    aba.appendRow([99, grupo, nomeAprovador]);
    return { ok: true };
  }
  return { ok: false, erro: 'Grupo "' + grupo + '" (nível ' + nivel + ') não encontrado na aba.' };
}

/**
 * Lista de nomes cadastrados em "Usuários Solicitantes" — usada pra
 * preencher o menu suspenso de "quem é o aprovador" na tela de
 * Fluxograma.
 */
function getListaDeUsuarios() {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba || aba.getLastRow() < 2) return [];

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxNome = header.indexOf('Nome');
  if (idxNome === -1) return [];

  var nomes = [];
  for (var i = 1; i < dados.length; i++) {
    var nome = String(dados[i][idxNome] || '').trim();
    if (nome && nomes.indexOf(nome) === -1) nomes.push(nome);
  }
  return nomes.sort();
}

/**
 * Devolve os (nível, grupo) que essa pessoa pode aprovar, olhando a
 * aba Fluxo_Aprovacao. Comparação por nome, sem diferenciar
 * maiúsculas/minúsculas.
 */
function getNiveisAprovador(nome, unidade) {
  var nomeNormalizado = String(nome || '').trim().toLowerCase();
  if (!nomeNormalizado) return [];

  return getFluxoAprovacao(unidade)
    .filter(function (linha) { return linha.nivel !== 99 && String(linha.nomeAprovador || '').trim().toLowerCase() === nomeNormalizado; })
    .map(function (linha) { return { nivel: linha.nivel, grupo: linha.grupo }; });
}


/**
 * Monta o nome real da aba na planilha a partir do tipo + unidade.
 * Ex: nomeDaAba('materiais','queiroz') -> "Solicitação de Materiais - Queiroz"
 */
function nomeDaAba(tipo, unidade) {
  var tipoCfg = TIPOS[tipo];
  var unidadeCfg = UNIDADES[unidade];
  if (!tipoCfg || !unidadeCfg) return null;
  return tipoCfg.nomeBase + ' - ' + unidadeCfg.label;
}

// Base de preços — uma ÚNICA aba, compartilhada entre as unidades.
// Usada para autocompletar Material + Preço Unitário na tela de
// Solicitação de Materiais a partir do Código informado.
var PRECOS_NOME_ABA = 'Preços';
var PRECOS_COLUNAS = ['Código', 'Material', 'Preço Unitário'];

// Base de Setor + Centro de Custo — compartilhada entre unidades.
// Usada para o combo dependente na Solicitação de Materiais: ao
// escolher o Setor, a lista de Centro de Custo é filtrada.
var CENTROS_CUSTO_NOME_ABA = 'Centros de Custo';
var CENTROS_CUSTO_COLUNAS = ['Setor', 'Centro de Custo', 'Nome do Centro'];


// ------------------------------------------------------------
// WEB APP
// ------------------------------------------------------------

function doGet(e) {
  // Teste rápido da API: abra a URL /exec?ping=1 no navegador
  if (e && e.parameter && e.parameter.ping) {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, api: 'portal-clealco' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Clealco · Portal de Solicitações')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ------------------------------------------------------------
// API WEB — usada pela versão hospedada no GitHub Pages.
// O index.html de lá chama estas mesmas funções via fetch (POST),
// no lugar do google.script.run. Só as funções da lista abaixo
// podem ser chamadas de fora. A segurança continua a mesma de antes:
// cada função valida o token de sessão recebido nos argumentos.
// ------------------------------------------------------------
var API_FUNCOES_PERMITIDAS = [
  'atualizarAprovadorFluxo',
  'atualizarPrecoItem',
  'atualizarPrecoPorCodigo',
  'atualizarSolicitacao',
  'cadastrarPreco',
  'criarContaSolicitante',
  'duplicarSolicitacao',
  'enviarSenhaPorEmail',
  'excluirMinhaSolicitacao',
  'excluirPrecoItem',
  'excluirPrecosLote',
  'excluirSolicitacao',
  'getCentrosCusto',
  'getConfigLogin',
  'getDataAtualizacao',
  'getFluxoAprovacao',
  'getHistoricoAprovacao',
  'getLinksAtualizacao',
  'getListaDeUsuarios',
  'getNovasNF',
  'getPrecos',
  'getPrecosAdmin',
  'getSolicitacoes',
  'getUnidadePreferida',
  'inserirSolicitacao',
  'inserirSolicitacoesEmLote',
  'obterArquivoDrive',
  'restaurarSessao',
  'salvarAnexo',
  'salvarArquivoNF',
  'salvarEmailRecuperacao',
  'salvarLinkAtualizacao',
  'setCriarContaHabilitado',
  'validarLoginSolicitante'
];

function doPost(e) {
  var saida = function (obj) {
    return ContentService.createTextOutput(JSON.stringify(obj))
      .setMimeType(ContentService.MimeType.JSON);
  };
  try {
    var corpo = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var nome = String(corpo.fn || '');
    var args = corpo.args || [];
    if (API_FUNCOES_PERMITIDAS.indexOf(nome) === -1) {
      return saida({ ok: false, erro: 'Função não permitida: ' + nome });
    }
    var global_ = (typeof globalThis !== 'undefined') ? globalThis : this;
    var fn = global_[nome];
    if (typeof fn !== 'function') {
      return saida({ ok: false, erro: 'Função não encontrada: ' + nome });
    }
    var resultado = fn.apply(null, args);
    return saida({ ok: true, result: (resultado === undefined ? null : resultado) });
  } catch (err) {
    return saida({ ok: false, erro: String((err && err.message) || err) });
  }
}


// ------------------------------------------------------------
// SETUP — rodar uma vez para criar/conferir todas as abas
// ------------------------------------------------------------

function setupPlanilha() {
  var ss = getPlanilha();

  criarAbaSeNaoExistir(ss, SHEET_USUARIOS_GERAL, ['Usuário', 'Senha', 'Nome', 'Permissão PPCM', 'Unidade', 'Pop up NF', 'E-mail']);

  // Uma aba de Fluxo_Aprovacao por unidade — Queiroz e Clementina têm
  // supervisão/coordenação/gerência diferentes, então cada uma escolhe
  // seus próprios aprovadores em cada etapa.
  ['queiroz', 'clementina'].forEach(function (unidade) {
    var nomeAba = nomeAbaFluxo(unidade);
    criarAbaSeNaoExistir(ss, nomeAba, ['Nivel', 'Grupo', 'Nome_Aprovador']);
    var abaFluxo = ss.getSheetByName(nomeAba);
    if (abaFluxo.getLastRow() < 2) {
      GRUPOS_FLUXO_APROVACAO.forEach(function (g) {
        abaFluxo.appendRow([g.nivel, g.grupo, '']);
      });
    }
  });

  var criadas = [];
  Object.keys(UNIDADES).forEach(function (unidade) {
    Object.keys(TIPOS).forEach(function (tipo) {
      var nome = nomeDaAba(tipo, unidade);
      criarAbaSeNaoExistir(ss, nome, TIPOS[tipo].colunas);
      criadas.push(nome);
    });
  });

  criarAbaSeNaoExistir(ss, PRECOS_NOME_ABA, PRECOS_COLUNAS);
  criadas.push(PRECOS_NOME_ABA + ' (compartilhada entre as unidades)');

  criarAbaSeNaoExistir(ss, CENTROS_CUSTO_NOME_ABA, CENTROS_CUSTO_COLUNAS);
  criadas.push(CENTROS_CUSTO_NOME_ABA + ' (compartilhada entre as unidades)');

  criarAbaSeNaoExistir(ss, HIST_APROV_ABA, HIST_APROV_COLS);
  criadas.push(HIST_APROV_ABA + ' (compartilhada entre as unidades)');

  SpreadsheetApp.getUi().alert(
    'Planilha configurada!\n\nAbas criadas/conferidas:\n' +
    '- ' + SHEET_USUARIOS_GERAL + ' (login único — a coluna "Permissão PPCM" com 1 libera a Gestão PPCM)\n' +
    criadas.map(function (n) { return '- ' + n; }).join('\n') +
    '\n\nPreencha "Preços" e "Centros de Custo" antes de usar a Solicitação de Materiais.'
  );
}

function criarAbaSeNaoExistir(ss, nome, colunas) {
  var aba = ss.getSheetByName(nome);
  if (!aba) {
    aba = ss.insertSheet(nome);
  }
  if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, colunas.length).setValues([colunas]);
    aba.getRange(1, 1, 1, colunas.length)
      .setFontWeight('bold')
      .setBackground('#F1EFE9')
      .setFontColor('#23281F');
    aba.setFrozenRows(1);
    aba.autoResizeColumns(1, colunas.length);
  }
  return aba;
}


// ------------------------------------------------------------
// LOGIN ÚNICO (dá acesso ao site; a Gestão PPCM é liberada por
// uma coluna de permissão dentro da mesma aba)
// ------------------------------------------------------------
// LOGIN GERAL (quem faz solicitações — não é o PCM)
// ------------------------------------------------------------
// Fica numa aba separada da "Usuários" do PCM. Qualquer pessoa
// pode criar a própria conta pela tela de login do site.

/**
 * Valida usuário e senha contra a aba "Usuários Solicitantes".
 * Retorna { ok: true, nome } ou { ok: false, erro }.
 */
/**
 * Olha só a coluna "Unidade" (QRZ / CLE) da aba de usuários pra essa
 * pessoa — sem checar senha nenhuma, é só uma sugestão. Usado na tela
 * de login pra já pré-selecionar a unidade certa assim que a pessoa
 * termina de digitar o usuário, antes até de digitar a senha — pra ela
 * não esquecer de trocar. Devolve 'queiroz', 'clementina', ou null se
 * não tiver nada definido (aí respeita o que a pessoa escolher na tela).
 */
function getUnidadePreferida(usuario) {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) return null;

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxUser = header.indexOf('Usuário');
  var idxUnidade = header.indexOf('Unidade');
  if (idxUnidade === -1) return null; // coluna ainda não existe na planilha

  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][idxUser]).trim().toLowerCase() === String(usuario).trim().toLowerCase()) {
      var valor = String(dados[i][idxUnidade] || '').trim().toUpperCase();
      if (valor === 'CLE') return 'clementina';
      if (valor === 'QRZ') return 'queiroz';
      return null;
    }
  }
  return null;
}

// ------------------------------------------------------------
// SESSÃO PERSISTENTE (72h) — o navegador guarda usuário + unidade +
// validade + um token assinado (HMAC) com um segredo que só existe
// no servidor. A senha NUNCA é guardada no navegador.
// ------------------------------------------------------------
var SESSAO_DURACAO_MS = 72 * 60 * 60 * 1000;

function segredoSessao_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('SESSION_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SESSION_SECRET', s);
  }
  return s;
}

function assinarSessao_(usuario, unidade, exp) {
  var msg = String(usuario).trim().toLowerCase() + '|' + unidade + '|' + exp;
  var bytes = Utilities.computeHmacSha256Signature(msg, segredoSessao_());
  return Utilities.base64EncodeWebSafe(bytes);
}

function anexarSessao_(res, usuario, unidade) {
  var exp = Date.now() + SESSAO_DURACAO_MS;
  res.sessao = { exp: exp, token: assinarSessao_(usuario, unidade, exp) };
  return res;
}

/**
 * Reabre a sessão guardada no navegador sem pedir senha, se o token for
 * válido e não tiver passado de 72h desde o login. Relê nome/permissões
 * da planilha (mudanças de permissão valem na hora).
 */
function restaurarSessao(usuario, unidade, exp, token) {
  if (!usuario || !unidade || !exp || !token) return { ok: false };
  if (Number(exp) < Date.now()) return { ok: false, expirada: true };
  if (assinarSessao_(usuario, unidade, Number(exp)) !== token) return { ok: false };

  var aba = getPlanilha().getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) return { ok: false };
  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxUser = header.indexOf('Usuário');
  var idxNome = header.indexOf('Nome');
  var idxPermissao = header.indexOf('Permissão PPCM');
  var idxPopupNF = header.indexOf('Pop up NF');
  var idxEmail = header.indexOf('E-mail');
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][idxUser]).trim().toLowerCase() === String(usuario).trim().toLowerCase()) {
      var nome = idxNome > -1 ? dados[i][idxNome] : usuario;
      return {
        ok: true,
        nome: nome,
        permissaoPPCM: idxPermissao > -1 && String(dados[i][idxPermissao]).trim() === '1',
        popupNF: idxPopupNF > -1 && String(dados[i][idxPopupNF]).trim() === '1',
        temEmail: idxEmail > -1 && String(dados[i][idxEmail]).trim() !== '',
        niveisAprovador: getNiveisAprovador(nome, unidade)
      };
    }
  }
  return { ok: false };
}

function validarLoginSolicitante(usuario, senha, unidade) {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) {
    return { ok: false, erro: 'Aba "Usuários Solicitantes" não encontrada. Rode setupPlanilha() primeiro.' };
  }

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxUser = header.indexOf('Usuário');
  var idxSenha = header.indexOf('Senha');
  var idxNome = header.indexOf('Nome');
  var idxPermissao = header.indexOf('Permissão PPCM');
  var idxPopupNF = header.indexOf('Pop up NF');
  var idxEmail = header.indexOf('E-mail');

  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    var mesmoUsuario = String(linha[idxUser]).trim().toLowerCase() === String(usuario).trim().toLowerCase();
    var mesmaSenha = String(linha[idxSenha]) === String(senha);
    if (mesmoUsuario && mesmaSenha) {
      var valorPermissao = idxPermissao > -1 ? String(linha[idxPermissao]).trim() : '';
      var nome = idxNome > -1 ? linha[idxNome] : usuario;
      return anexarSessao_({
        ok: true,
        nome: nome,
        permissaoPPCM: valorPermissao === '1',
        popupNF: idxPopupNF > -1 && String(linha[idxPopupNF]).trim() === '1',
        temEmail: idxEmail > -1 && String(linha[idxEmail]).trim() !== '',
        niveisAprovador: getNiveisAprovador(nome, unidade)
      }, usuario, unidade);
    }
  }

  return { ok: false, erro: 'Usuário ou senha incorretos.' };
}

/**
/**
 * Recuperação de senha por e-mail.
 * A coluna "E-mail" é criada sozinha na aba "Usuários Solicitantes" se não existir.
 */
function colunaEmail_(aba) {
  var ultima = Math.max(aba.getLastColumn(), 1);
  var header = aba.getRange(1, 1, 1, ultima).getValues()[0];
  var idx = header.indexOf('E-mail');
  if (idx > -1) return idx + 1;
  aba.getRange(1, ultima + 1).setValue('E-mail');
  return ultima + 1;
}

function emailValido_(e) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(e);
}

/**
 * Rode UMA vez no editor do Apps Script (selecione esta função e clique em
 * Executar) só para o Google pedir a autorização de envio de e-mail.
 * Não envia nada.
 */
function autorizarEnvioEmail() {
  Logger.log('Envios restantes hoje: ' + MailApp.getRemainingDailyQuota());
}

function salvarEmailRecuperacao(usuario, unidade, exp, token, email) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }
  email = String(email || '').trim();
  if (!emailValido_(email)) return { ok: false, erro: 'Informe um e-mail válido.' };

  var aba = getPlanilha().getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) return { ok: false, erro: 'Aba de usuários não encontrada.' };
  var dados = aba.getDataRange().getValues();
  var idxUser = dados[0].indexOf('Usuário');
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][idxUser]).trim().toLowerCase() === String(usuario).trim().toLowerCase()) {
      aba.getRange(i + 1, colunaEmail_(aba)).setValue(email);
      return { ok: true };
    }
  }
  return { ok: false, erro: 'Usuário não encontrado.' };
}

function enviarSenhaPorEmail(usuario) {
  usuario = String(usuario || '').trim();
  if (!usuario) return { ok: false, erro: 'Digite o seu usuário primeiro.' };

  var cache = CacheService.getScriptCache();
  var chaveCache = 'esqsenha_' + usuario.toLowerCase();
  if (cache.get(chaveCache)) return { ok: false, erro: 'A senha já foi enviada há pouco. Aguarde 2 minutos para pedir de novo.' };

  var aba = getPlanilha().getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) return { ok: false, erro: 'Não foi possível enviar agora.' };
  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxUser = header.indexOf('Usuário'), idxSenha = header.indexOf('Senha'), idxNome = header.indexOf('Nome');
  var idxEmail = header.indexOf('E-mail');
  var naoEnviado = { ok: false, erro: 'Não foi possível enviar. Confira o usuário — ou talvez não haja e-mail cadastrado; nesse caso procure o PCM.' };
  if (idxEmail < 0) return naoEnviado;

  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][idxUser]).trim().toLowerCase() === usuario.toLowerCase()) {
      var email = String(dados[i][idxEmail] || '').trim();
      if (!emailValido_(email)) return naoEnviado;
      var nome = idxNome > -1 ? dados[i][idxNome] : usuario;
      MailApp.sendEmail({
        to: email,
        name: 'Portal de Solicitações Clealco',
        subject: 'Recuperação de senha — Portal de Solicitações',
        body: 'Olá, ' + nome + '!\n\nVocê pediu a recuperação da sua senha no Portal de Solicitações.\n\n' +
              'Usuário: ' + dados[i][idxUser] + '\nSenha: ' + dados[i][idxSenha] + '\n\n' +
              'Se não foi você quem pediu, avise o PCM.'
      });
      cache.put(chaveCache, '1', 120);
      var partes = email.split('@');
      return { ok: true, email: partes[0].charAt(0) + '***@' + partes[1] };
    }
  }
  return naoEnviado;
}

/**
 * Cria uma nova conta na aba "Usuários Solicitantes".
 * Recusa se o usuário já existir (comparação sem diferenciar maiúsculas/minúsculas).
 */
// ------------------------------------------------------------
// CRIAR CONTA — liga/desliga (padrão: DESLIGADO)
// ------------------------------------------------------------
var CRIAR_CONTA_PROP = 'CRIAR_CONTA_HABILITADO';

function criarContaHabilitada_() {
  return PropertiesService.getScriptProperties().getProperty(CRIAR_CONTA_PROP) === 'sim';
}

/** Público (a tela de login precisa saber antes de logar). */
function getConfigLogin() {
  return { ok: true, criarConta: criarContaHabilitada_() };
}

/** Só PPCM: habilita ou desabilita a criação de conta na tela de login. */
function setCriarContaHabilitado(usuario, unidade, exp, token, habilitar) {
  var erro = sessaoPPCM_(usuario, unidade, exp, token);
  if (erro) return { ok: false, erro: erro };
  PropertiesService.getScriptProperties().setProperty(CRIAR_CONTA_PROP, habilitar ? 'sim' : 'nao');
  return { ok: true, criarConta: !!habilitar };
}

function criarContaSolicitante(usuario, senha, nome, unidade) {
  if (!criarContaHabilitada_()) {
    return { ok: false, erro: 'A criação de contas está desativada no momento. Procure o PCM.' };
  }
  usuario = String(usuario || '').trim();
  senha = String(senha || '').trim();
  nome = String(nome || '').trim();

  if (!usuario || !senha || !nome) {
    return { ok: false, erro: 'Preencha usuário, senha e nome.' };
  }

  var ss = getPlanilha();
  var aba = ss.getSheetByName(SHEET_USUARIOS_GERAL);
  if (!aba) {
    return { ok: false, erro: 'Aba "Usuários Solicitantes" não encontrada. Rode setupPlanilha() primeiro.' };
  }

  var dados = aba.getDataRange().getValues();
  var header = dados[0];
  var idxUser = header.indexOf('Usuário');

  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][idxUser]).trim().toLowerCase() === usuario.toLowerCase()) {
      return { ok: false, erro: 'Esse usuário já existe. Escolha outro ou faça login.' };
    }
  }

  aba.appendRow([usuario, senha, nome]);
  var resp = { ok: true, nome: nome };
  if (unidade) anexarSessao_(resp, usuario, unidade);
  return resp;
}


// ------------------------------------------------------------
// LEITURA — usado pelas telas Status e PPCM (por tipo + unidade)
// ------------------------------------------------------------

/**
 * Retorna todas as linhas da aba correspondente ao tipo+unidade,
 * como lista de objetos { <coluna>: valor, ..., linha: N }.
 * "linha" é o número da linha real na planilha (para updates).
 */
function getSolicitacoes(tipo, unidade) {
  var cfg = TIPOS[tipo];
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!cfg || !nomeAba) {
    throw new Error('Tipo/unidade inválidos: "' + tipo + '" / "' + unidade + '".');
  }

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) {
    throw new Error('Aba "' + nomeAba + '" não encontrada na planilha. Confira o nome exato da aba (maiúsculas, acentos e espaços) ou rode setupPlanilha() novamente.');
  }
  if (aba.getLastRow() < 2) return []; // aba existe, só ainda não tem linhas de dados

  var dados = aba.getDataRange().getValues();
  var linhas = dados.slice(1); // linha 1 é o cabeçalho — ignoramos o texto dele

  // IMPORTANTE: montamos os objetos usando chaves seguras (cfg.chaves),
  // por POSIÇÃO da coluna — nunca usando o texto do cabeçalho da planilha
  // como nome de propriedade. Chaves com acento/cifrão/símbolo de grau
  // (como "R$ Unitário" ou "N° Solicitação") já causaram problema na
  // serialização entre o servidor e o navegador; chaves simples tipo
  // "precoUnitario" e "numSolicitacao" evitam isso de vez.
  //
  // TAMBÉM CONVERTEMOS QUALQUER VALOR DO TIPO Date PRA TEXTO aqui.
  // Confirmado por teste: um objeto Date bruto na resposta faz o
  // google.script.run devolver a resposta inteira quebrada (undefined)
  // pro navegador, sem erro nenhum — silenciosamente. Nunca devolver
  // Date cru pro cliente.
  // O número da linha é o da PLANILHA (posição antes de filtrar). Antes ele era
  // calculado depois do filtro: bastava existir uma linha em branco (sem Data)
  // acima do item pra gravação ir parar na linha errada.
  return linhas
    .map(function (linha, i) { return { v: linha, n: i + 2 }; })
    .filter(function (x) { return x.v[0] !== '' && x.v[0] !== null; })
    .map(function (x) {
      var linha = x.v;
      var obj = { linha: x.n };
      cfg.chaves.forEach(function (chave, idx) {
        var valor = linha[idx];
        if (valor instanceof Date) {
          valor = Utilities.formatDate(valor, Session.getScriptTimeZone(), 'dd/MM/yyyy');
        }
        obj[chave] = valor !== undefined ? valor : '';
      });
      return obj;
    });
}


// ------------------------------------------------------------
// ATUALIZAÇÃO — usado pelo painel "Atualizar" do PPCM
// ------------------------------------------------------------

/**
 * Atualiza campos específicos (por nome de coluna) de uma linha,
 * na aba correspondente ao tipo + unidade.
 * dados = { 'Status PCM': 'Comprado', 'N° Solicitação': '12345', 'Aprovação': 'Aprovado' }
 */
/**
 * Depois de apagar uma linha de um grupo de duplicadas: se sobrou só uma
 * linha com aquele ID_Grupo, ela volta ao normal (ID apagado).
 */
function grupoDaLinha_(aba, cfg, linha) {
  var idx = cfg.colunas.indexOf('ID_Grupo');
  if (idx < 0 || aba.getLastColumn() < idx + 1) return '';
  return String(aba.getRange(linha, idx + 1).getValue() || '').trim();
}
function limparGrupoOrfao_(aba, cfg, grupo) {
  var idx = cfg.colunas.indexOf('ID_Grupo');
  if (idx < 0 || !grupo || aba.getLastRow() < 2) return;
  var vals = aba.getRange(2, idx + 1, aba.getLastRow() - 1, 1).getValues();
  var achadas = [];
  vals.forEach(function (v, i) { if (String(v[0]).trim() === grupo) achadas.push(i + 2); });
  if (achadas.length === 1) aba.getRange(achadas[0], idx + 1).clearContent();
}

/**
 * Exclui uma solicitação — só quem enviou (conferido pelo nome do login) pode.
 * Confere a sessão (token) e se a linha ainda é a mesma (data + item),
 * porque as linhas de baixo sobem quando uma é apagada.
 */
function excluirMinhaSolicitacao(tipo, unidade, numeroLinha, conferir, usuario, exp, token) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos.' };
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }

  var perfil = restaurarSessao(usuario, unidade, exp, token);
  if (!perfil || !perfil.ok) return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = getPlanilha().getSheetByName(nomeAba);
    if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };
    numeroLinha = Number(numeroLinha);
    if (!numeroLinha || numeroLinha < 2 || numeroLinha > aba.getLastRow()) {
      return { ok: false, erro: 'Solicitação não encontrada (talvez já tenha sido excluída).' };
    }

    var chaves = TIPOS[tipo].chaves;
    var valores = aba.getRange(numeroLinha, 1, 1, chaves.length).getValues()[0];
    var norm = function (v) { return String(v === null || v === undefined ? '' : v).trim().toLowerCase(); };

    var iSol = chaves.indexOf('solicitante');
    if (norm(valores[iSol]) !== norm(perfil.nome)) {
      return { ok: false, erro: 'Você só pode excluir solicitações que você mesmo enviou.' };
    }

    var iStatus = chaves.indexOf('statusPcm');
    if (iStatus > -1 && String(valores[iStatus]).trim() !== '') {
      return { ok: false, jaSolicitado: true, erro: 'Este item já foi solicitado pelo PCM e não pode mais ser excluído.' };
    }

    conferir = conferir || {};
    var iItem = chaves.indexOf(conferir.itemCol);
    var dataLinha = valores[0];
    if (dataLinha instanceof Date) {
      dataLinha = Utilities.formatDate(dataLinha, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
    var mesmaData = !conferir.data || norm(dataLinha) === norm(conferir.data) || String(conferir.data).indexOf(String(dataLinha)) > -1;
    var mesmoItem = iItem < 0 || !conferir.item || norm(valores[iItem]) === norm(conferir.item);
    if (!mesmoItem || !mesmaData) {
      return { ok: false, erro: 'A lista mudou. Atualize a tela e tente de novo.' };
    }

    var grupoApagado = grupoDaLinha_(aba, TIPOS[tipo], numeroLinha);
    aba.deleteRow(numeroLinha);
    try { historicoAposExclusao_(tipo, unidade, numeroLinha); } catch (e) {}
    limparGrupoOrfao_(aba, TIPOS[tipo], grupoApagado);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function atualizarSolicitacao(tipo, unidade, numeroLinha, dados) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos: ' + tipo + ' / ' + unidade };

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var header = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];

  numeroLinha = Number(numeroLinha);
  if (!numeroLinha || numeroLinha < 2 || numeroLinha > aba.getLastRow()) {
    return { ok: false, erro: 'Linha não encontrada. Atualize a tela e tente de novo.' };
  }

  // Conferência opcional (usada nas aprovações): só grava se a linha ainda é a mesma
  // solicitação que a pessoa viu (data + item) — evita aprovar o item errado se a
  // planilha mudou desde que a tela foi carregada.
  if (dados['_conferirData'] || dados['_conferirItem']) {
    var chavesC = TIPOS[tipo] ? TIPOS[tipo].chaves : [];
    var valsC = aba.getRange(numeroLinha, 1, 1, chavesC.length).getValues()[0];
    var normC = function (v) { return String(v === null || v === undefined ? '' : v).trim().toLowerCase(); };
    var dC = valsC[0];
    if (dC instanceof Date) dC = Utilities.formatDate(dC, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    var iItemC = chavesC.indexOf(String(dados['_conferirItemCol'] || ''));
    var okData = !dados['_conferirData'] || normC(dC) === normC(dados['_conferirData']);
    var okItem = iItemC < 0 || !dados['_conferirItem'] || normC(valsC[iItemC]) === normC(dados['_conferirItem']);
    if (!okData || !okItem) {
      return { ok: false, erro: 'A lista mudou desde que você abriu a tela. Atualize (🔄) e tente de novo.' };
    }
  }

  // Aprovação: se a coluna não existir com esse nome, avisa em vez de "gravar" em lugar nenhum.
  if (dados['Aprovacao'] !== undefined && header.indexOf('Aprovacao') < 0) {
    return { ok: false, erro: 'Coluna "Aprovacao" não encontrada na aba "' + nomeAba + '". Confira o cabeçalho.' };
  }

  // Histórico de aprovações: guarda o status anterior pra só registrar quando mudar.
  var idxAprov = header.indexOf('Aprovacao');
  var statusAntes = '';
  if (dados['Aprovacao'] !== undefined && idxAprov > -1 && TIPOS_COM_APROVACAO.indexOf(tipo) > -1) {
    statusAntes = String(aba.getRange(numeroLinha, idxAprov + 1).getValue() || '').trim();
  }

  Object.keys(dados).forEach(function (campo) {
    var idx = header.indexOf(campo);
    if (idx > -1) {
      aba.getRange(numeroLinha, idx + 1).setValue(dados[campo]);
    }
  });

  // Confere se o status ficou mesmo gravado (relê a célula).
  if (dados['Aprovacao'] !== undefined && idxAprov > -1) {
    SpreadsheetApp.flush();
    var gravado = String(aba.getRange(numeroLinha, idxAprov + 1).getValue() || '').trim();
    if (gravado !== String(dados['Aprovacao'] || '').trim()) {
      return { ok: false, erro: 'O status não foi gravado na planilha (linha ' + numeroLinha + '). Tente de novo.' };
    }
  }

  if (dados['Aprovacao'] !== undefined && idxAprov > -1 && TIPOS_COM_APROVACAO.indexOf(tipo) > -1) {
    var novo = String(dados['Aprovacao'] || '').trim();
    if (novo && novo !== statusAntes) {
      try { registrarHistoricoAprovacao_(tipo, unidade, numeroLinha, novo, String(dados['_usuario'] || '')); } catch (e) { Logger.log('Histórico de aprovação falhou: ' + e); }
    }
  }

  return { ok: true };
}


// ------------------------------------------------------------
// BASE DE PREÇOS — usada pela Solicitação de Materiais
// ------------------------------------------------------------

/**
 * Retorna a lista de preços (Código, Material, Preço Unitário).
 * A base é ÚNICA e compartilhada entre Queiroz e Clementina — o
 * parâmetro "unidade" é aceito só por compatibilidade com a
 * chamada do front-end, mas não influencia o resultado.
 * Se houver códigos duplicados na base, o front-end usa o
 * primeiro que encontrar.
 *
 * Lê pela POSIÇÃO da coluna (A=Código, B=Material, C=Preço
 * Unitário) em vez do nome do cabeçalho — assim funciona mesmo
 * se o texto do cabeçalho variar um pouco. O preço é convertido
 * de forma tolerante a formatos como "R$ 32,30", "0,16" (texto
 * com vírgula) ou já numérico.
 */
/**
 * Cadastra um código novo na aba "Preços" (base compartilhada entre as
 * unidades). Recusa se o código já existir. Usa trava pra evitar duas
 * pessoas cadastrando o mesmo código ao mesmo tempo.
 */
function cadastrarPreco(codigo, material, precoUnitario) {
  codigo = String(codigo || '').trim();
  material = String(material || '').trim();
  var preco = Number(precoUnitario);
  if (!codigo || !material || !(preco >= 0) || isNaN(preco)) {
    return { ok: false, erro: 'Informe código, material e preço.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
    if (!aba) return { ok: false, erro: 'Aba "' + PRECOS_NOME_ABA + '" não encontrada.' };

    if (aba.getLastRow() >= 2) {
      var codigos = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < codigos.length; i++) {
        if (String(codigos[i][0]).trim() === codigo) {
          return { ok: false, jaExiste: true, erro: 'O código ' + codigo + ' já existe na base de preços.' };
        }
      }
    }
    // Código como texto (mantém zeros à esquerda e evita notação científica); preço como número.
    var novaLinha = aba.getLastRow() + 1;
    aba.getRange(novaLinha, 1).setNumberFormat('@').setValue(codigo);
    aba.getRange(novaLinha, 2).setValue(material);
    aba.getRange(novaLinha, 3).setValue(preco);
    return { ok: true, codigo: codigo, material: material, precoUnitario: preco };
  } finally {
    lock.releaseLock();
  }
}

function getPrecos(unidade) {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(PRECOS_NOME_ABA);
  if (!aba || aba.getLastRow() < 2) return [];

  var dados = aba.getDataRange().getValues();
  var linhas = dados.slice(1); // ignora o cabeçalho

  return linhas
    .filter(function (linha) { return linha[0] !== '' && linha[0] !== null; })
    .map(function (linha) {
      return {
        codigo: String(linha[0]).trim(),
        material: linha[1],
        precoUnitario: parsePrecoServidor(linha[2])
      };
    });
}

/**
 * Tela "Valores" (só PPCM): lista a base inteira com o número da linha
 * e permite editar descrição/valor de um material.
 */
function getPrecosAdmin() {
  var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
  if (!aba || aba.getLastRow() < 2) return [];
  var dados = aba.getRange(2, 1, aba.getLastRow() - 1, 3).getValues();
  var lista = [];
  dados.forEach(function (linha, i) {
    if (linha[0] === '' || linha[0] === null) return;
    lista.push({ linha: i + 2, codigo: String(linha[0]).trim(), material: String(linha[1] === null ? '' : linha[1]), precoUnitario: parsePrecoServidor(linha[2]) });
  });
  return lista;
}

/**
 * Corrige o valor unitário de um material na base "Preços" (qualquer usuário
 * logado, quando percebe que o preço da base está desatualizado ao fazer uma
 * solicitação). Só mexe na base — as solicitações já registradas não mudam.
 */
function atualizarPrecoPorCodigo(usuario, unidade, exp, token, codigo, preco) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida.' };
  }
  codigo = String(codigo || '').trim();
  preco = Number(preco);
  if (!codigo || isNaN(preco) || !(preco > 0)) return { ok: false, erro: 'Valor inválido.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
    if (!aba || aba.getLastRow() < 2) return { ok: false, erro: 'Base de preços vazia.' };
    var codigos = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < codigos.length; i++) {
      if (String(codigos[i][0]).trim() === codigo) {
        aba.getRange(i + 2, 3).setValue(preco); // só a coluna do valor
        return { ok: true };
      }
    }
    return { ok: false, erro: 'Código não encontrado na base.' };
  } finally {
    lock.releaseLock();
  }
}

function excluirPrecoItem(usuario, unidade, exp, token, linha, codigoConferencia) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }
  var perfil = restaurarSessao(usuario, unidade, exp, token);
  if (!perfil || !perfil.ok || !perfil.permissaoPPCM) return { ok: false, erro: 'Apenas o PPCM pode excluir materiais da base.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
    linha = Number(linha);
    if (!aba || !linha || linha < 2 || linha > aba.getLastRow()) return { ok: false, erro: 'Material não encontrado. Recarregue a tela.' };
    if (String(aba.getRange(linha, 1).getValue()).trim() !== String(codigoConferencia).trim()) {
      return { ok: false, erro: 'A base mudou. Recarregue a tela e tente de novo.' };
    }
    aba.deleteRow(linha);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// Exclui vários materiais da base de uma vez (itens = [{linha, codigo}]). Apaga de baixo para cima
// para os números de linha não mudarem durante a exclusão. Só apaga se o código conferir.
function excluirPrecosLote(usuario, unidade, exp, token, itens) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }
  var perfil = restaurarSessao(usuario, unidade, exp, token);
  if (!perfil || !perfil.ok || !perfil.permissaoPPCM) return { ok: false, erro: 'Apenas o PPCM pode excluir materiais da base.' };
  if (!itens || !itens.length) return { ok: false, erro: 'Nenhum material selecionado.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
    if (!aba) return { ok: false, erro: 'Aba de preços não encontrada.' };
    var ultima = aba.getLastRow();
    var codigos = ultima >= 2 ? aba.getRange(1, 1, ultima, 1).getValues() : [];
    var lista = itens.map(function (i) { return { linha: Number(i.linha), codigo: String(i.codigo).trim() }; })
      .sort(function (a, b) { return b.linha - a.linha; });
    var excluidos = 0, ignorados = 0, vistos = {};
    lista.forEach(function (i) {
      if (!i.linha || i.linha < 2 || i.linha > ultima || vistos[i.linha] ||
          String(codigos[i.linha - 1][0]).trim() !== i.codigo) { ignorados++; return; }
      vistos[i.linha] = true;
      aba.deleteRow(i.linha);
      excluidos++;
    });
    return { ok: true, excluidos: excluidos, ignorados: ignorados };
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------
// HISTÓRICO DE APROVAÇÕES — quando cada etapa aconteceu
// ------------------------------------------------------------
// Aba única "Historico_Aprovacoes" (as duas unidades): uma linha por
// mudança de status. Colunas: Unidade | Tipo | Linha | Chave | Status | Data_Hora | Usuario
// "Linha" é a linha da solicitação na aba da unidade; "Chave" (data|solicitante|item)
// serve pra reconferir caso alguém apague/mova linhas direto na planilha.

var HIST_APROV_ABA = 'Historico_Aprovacoes';
var HIST_APROV_COLS = ['Unidade', 'Tipo', 'Linha', 'Chave', 'Status', 'Data_Hora', 'Usuario'];

function abaHistoricoAprov_() {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(HIST_APROV_ABA);
  if (!aba) aba = criarAbaSeNaoExistir(ss, HIST_APROV_ABA, HIST_APROV_COLS);
  return aba;
}

/** Rode esta função uma vez no editor do Apps Script para criar a aba já. */
function criarAbaHistoricoAprovacoes() {
  abaHistoricoAprov_();
}

function chaveHistorico_(tipo, valoresLinha) {
  var ch = TIPOS[tipo].chaves;
  function v(k) { var i = ch.indexOf(k); return i < 0 ? '' : valoresLinha[i]; }
  var d = v('data');
  if (d instanceof Date) d = Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  var item = tipo === 'servicos' ? v('servico') : v('material');
  return [d, v('solicitante'), item].map(function (x) { return String(x === null || x === undefined ? '' : x).trim().toLowerCase(); }).join('|');
}

function registrarHistoricoAprovacao_(tipo, unidade, linha, status, usuario) {
  var nomeAba = nomeDaAba(tipo, unidade);
  var aba = getPlanilha().getSheetByName(nomeAba);
  if (!aba) return;
  var vals = aba.getRange(linha, 1, 1, TIPOS[tipo].chaves.length).getValues()[0];
  var agora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    abaHistoricoAprov_().appendRow([unidade, tipo, linha, chaveHistorico_(tipo, vals), status, agora, usuario || '']);
  } finally { lock.releaseLock(); }
}

// Uma linha foi excluída da aba da unidade: apaga o histórico dela e
// sobe em 1 o número das linhas que estavam abaixo.
function historicoAposExclusao_(tipo, unidade, linhaExcluida) {
  var aba = getPlanilha().getSheetByName(HIST_APROV_ABA);
  if (!aba || aba.getLastRow() < 2) return;
  var n = aba.getLastRow() - 1;
  var rng = aba.getRange(2, 1, n, HIST_APROV_COLS.length);
  var vals = rng.getValues();
  var mantidas = [];
  vals.forEach(function (r) {
    if (r[0] === unidade && r[1] === tipo) {
      var l = Number(r[2]);
      if (l === linhaExcluida) return;
      if (l > linhaExcluida) r[2] = l - 1;
    }
    mantidas.push(r);
  });
  if (mantidas.length === vals.length && !vals.some(function (r, i) { return r[2] !== mantidas[i][2]; })) return;
  rng.clearContent();
  if (mantidas.length) aba.getRange(2, 1, mantidas.length, HIST_APROV_COLS.length).setValues(mantidas);
}

/**
 * Devolve a linha do tempo de uma solicitação: data do pedido (coluna Data)
 * + cada mudança de status registrada. Só PPCM.
 */
function getHistoricoAprovacao(usuario, unidade, exp, token, tipo, linha) {
  var erro = sessaoPPCM_(usuario, unidade, exp, token);
  if (erro) return { ok: false, erro: erro };
  if (TIPOS_COM_APROVACAO.indexOf(tipo) < 0) return { ok: false, erro: 'Tipo inválido.' };
  var nomeAba = nomeDaAba(tipo, unidade);
  var aba = getPlanilha().getSheetByName(nomeAba);
  linha = Number(linha);
  if (!aba || !linha || linha < 2 || linha > aba.getLastRow()) return { ok: false, erro: 'Solicitação não encontrada.' };

  var vals = aba.getRange(linha, 1, 1, TIPOS[tipo].chaves.length).getValues()[0];
  var dataPedido = vals[0];
  if (dataPedido instanceof Date) dataPedido = Utilities.formatDate(dataPedido, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  var chave = chaveHistorico_(tipo, vals);

  var eventos = [];
  var h = abaHistoricoAprov_(); // cria a aba se ainda não existir
  if (h && h.getLastRow() >= 2) {
    var linhas = h.getRange(2, 1, h.getLastRow() - 1, HIST_APROV_COLS.length).getValues()
      .filter(function (r) { return r[0] === unidade && r[1] === tipo; });
    var porLinha = linhas.filter(function (r) { return Number(r[2]) === linha && String(r[3]) === chave; });
    // Se a linha mudou de lugar (alguém mexeu direto na planilha), acha pela chave.
    var sel = porLinha.length ? porLinha : linhas.filter(function (r) { return String(r[3]) === chave; });
    sel.forEach(function (r) {
      var dt = r[5];
      if (dt instanceof Date) dt = Utilities.formatDate(dt, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
      eventos.push({ status: String(r[4]), dataHora: String(dt), usuario: String(r[6] || '') });
    });
  }
  var iAprov = TIPOS[tipo].chaves.indexOf('aprovacao');
  return { ok: true, dataPedido: String(dataPedido || ''), statusAtual: String(vals[iAprov] || ''), eventos: eventos };
}


// ------------------------------------------------------------
// ATUALIZAÇÃO — links editáveis e data da última atualização de cada planilha
// ------------------------------------------------------------

var LINKS_ATU_ABA = 'Links_Atualizacao';   // Unidade | Grupo | Nome | Link

function sessaoPPCM_(usuario, unidade, exp, token) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return 'Sessão inválida. Saia e entre novamente.';
  }
  var perfil = restaurarSessao(usuario, unidade, exp, token);
  if (!perfil || !perfil.ok || !perfil.permissaoPPCM) return 'Apenas o PPCM pode usar esta tela.';
  return '';
}

// Links que o PPCM editou pela tela (sobrepõem os links padrão do portal).
function getLinksAtualizacao(usuario, unidade, exp, token) {
  var erro = sessaoPPCM_(usuario, unidade, exp, token);
  if (erro) return { ok: false, erro: erro };
  var aba = getPlanilha().getSheetByName(LINKS_ATU_ABA);
  var mapa = {};
  if (aba && aba.getLastRow() >= 2) {
    aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues().forEach(function (l) {
      if (String(l[0]).trim() === unidade) mapa[String(l[1]).trim() + '|' + String(l[2]).trim()] = String(l[3] || '').trim();
    });
  }
  return { ok: true, links: mapa };
}

function salvarLinkAtualizacao(usuario, unidade, exp, token, grupo, nome, url) {
  var erro = sessaoPPCM_(usuario, unidade, exp, token);
  if (erro) return { ok: false, erro: erro };
  grupo = String(grupo || '').trim(); nome = String(nome || '').trim(); url = String(url || '').trim();
  if (!grupo || !nome) return { ok: false, erro: 'Item inválido.' };
  if (url && !/^https:\/\/(docs|drive)\.google\.com\//.test(url) && !/^https:\/\//.test(url)) {
    return { ok: false, erro: 'O link precisa começar com https://' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = getPlanilha();
    var aba = ss.getSheetByName(LINKS_ATU_ABA);
    if (!aba) {
      aba = ss.insertSheet(LINKS_ATU_ABA);
      aba.getRange(1, 1, 1, 4).setValues([['Unidade', 'Grupo', 'Nome', 'Link']]);
    }
    var ultima = aba.getLastRow();
    var linha = 0;
    if (ultima >= 2) {
      var dados = aba.getRange(2, 1, ultima - 1, 3).getValues();
      for (var i = 0; i < dados.length; i++) {
        if (String(dados[i][0]).trim() === unidade && String(dados[i][1]).trim() === grupo && String(dados[i][2]).trim() === nome) { linha = i + 2; break; }
      }
    }
    if (!linha) linha = ultima + 1;
    aba.getRange(linha, 1, 1, 4).setValues([[unidade, grupo, nome, url]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// Data mais recente da coluna "Data" da aba (gid do link) de uma planilha. Ignora datas futuras.
function getDataAtualizacao(usuario, unidade, exp, token, url) {
  var erro = sessaoPPCM_(usuario, unidade, exp, token);
  if (erro) return { ok: false, erro: erro };
  var m = String(url || '').match(/\/spreadsheets\/d\/([\w-]+)/);
  if (!m) return { ok: true, data: null };
  var g = String(url).match(/[#&?]gid=(\d+)/);
  var gid = g ? Number(g[1]) : null;

  var cache = CacheService.getScriptCache();
  var chave = 'atu_' + m[1] + '_' + (gid === null ? 'x' : gid);
  var guardado = cache.get(chave);
  if (guardado !== null) return { ok: true, data: guardado === '-' ? null : guardado };

  var resultado = null;
  try {
    var ss = SpreadsheetApp.openById(m[1]);
    var aba = null;
    var abas = ss.getSheets();
    if (gid !== null) { for (var i = 0; i < abas.length; i++) { if (abas[i].getSheetId() === gid) { aba = abas[i]; break; } } }
    if (!aba) aba = abas[0];
    var ultLinha = aba.getLastRow(), ultCol = aba.getLastColumn();
    if (ultLinha >= 2 && ultCol >= 1) {
      var topo = aba.getRange(1, 1, Math.min(10, ultLinha), ultCol).getValues();
      var lh = -1, col = -1;
      function norm(v) { return String(v).trim().toLowerCase(); }
      for (var r = 0; r < topo.length && col < 0; r++) {
        for (var c2 = 0; c2 < ultCol; c2++) { if (norm(topo[r][c2]) === 'data') { lh = r; col = c2; break; } }
      }
      for (var r2 = 0; r2 < topo.length && col < 0; r2++) {
        for (var c3 = 0; c3 < ultCol; c3++) { if (norm(topo[r2][c3]).indexOf('data') === 0) { lh = r2; col = c3; break; } }
      }
      if (col >= 0 && ultLinha > lh + 1) {
        var vals = aba.getRange(lh + 2, col + 1, ultLinha - lh - 1, 1).getValues();
        var hoje = new Date(); hoje.setHours(23, 59, 59, 999);
        var max = null;
        vals.forEach(function (x) {
          var v = x[0], d = null;
          if (v instanceof Date) d = v;
          else if (typeof v === 'string') {
            var s = v.trim(), p = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
            if (p) d = new Date(Number(p[3]), Number(p[2]) - 1, Number(p[1]));
            else { p = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (p) d = new Date(Number(p[1]), Number(p[2]) - 1, Number(p[3])); }
          }
          if (d && !isNaN(d.getTime()) && d.getFullYear() >= 2000 && d <= hoje && (!max || d > max)) max = d;
        });
        if (max) resultado = Utilities.formatDate(max, Session.getScriptTimeZone(), 'dd/MM/yyyy');
      }
    }
  } catch (e) {
    return { ok: true, data: null, aviso: 'Sem acesso à planilha.' };
  }
  cache.put(chave, resultado || '-', 300);
  return { ok: true, data: resultado };
}

function atualizarPrecoItem(usuario, unidade, exp, token, linha, codigoConferencia, material, preco) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }
  var perfil = restaurarSessao(usuario, unidade, exp, token);
  if (!perfil || !perfil.ok || !perfil.permissaoPPCM) return { ok: false, erro: 'Apenas o PPCM pode alterar os valores.' };

  material = String(material || '').trim();
  preco = Number(preco);
  if (!material || isNaN(preco) || preco < 0) return { ok: false, erro: 'Informe uma descrição e um valor válidos.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = getPlanilha().getSheetByName(PRECOS_NOME_ABA);
    linha = Number(linha);
    if (!aba || !linha || linha < 2 || linha > aba.getLastRow()) return { ok: false, erro: 'Material não encontrado. Recarregue a tela.' };
    if (String(aba.getRange(linha, 1).getValue()).trim() !== String(codigoConferencia).trim()) {
      return { ok: false, erro: 'A base mudou. Recarregue a tela e tente de novo.' };
    }
    aba.getRange(linha, 2).setValue(material);
    aba.getRange(linha, 3).setValue(preco);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Converte valores de preço vindos da planilha para número,
 * tolerando: número puro (32.3), texto com vírgula decimal
 * ("32,3" ou "0,16"), símbolo de moeda ("R$ 32,30") e separador
 * de milhar ("R$ 1.634,00").
 */
function parsePrecoServidor(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;

  var s = String(v).trim().replace(/[^\d,.-]/g, ''); // tira "R$", espaços, letras
  if (s === '') return 0;

  if (s.indexOf(',') > -1) {
    // formato brasileiro: ponto é milhar, vírgula é decimal
    s = s.replace(/\./g, '').replace(',', '.');
  }

  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}


// ------------------------------------------------------------
// CENTROS DE CUSTO — combo dependente do Setor, usado na
// Solicitação de Materiais (e futuramente nas outras)
// ------------------------------------------------------------

/**
 * Retorna a lista de Setor / Centro de Custo / Nome do Centro.
 * Lida pela posição da coluna (A/B/C), igual à base de Preços.
 */
function getCentrosCusto() {
  var ss = getPlanilha();
  var aba = ss.getSheetByName(CENTROS_CUSTO_NOME_ABA);
  if (!aba || aba.getLastRow() < 2) return [];

  var dados = aba.getDataRange().getValues();
  var linhas = dados.slice(1);

  return linhas
    .filter(function (linha) { return linha[0] !== '' && linha[0] !== null; })
    .map(function (linha) {
      return {
        setor: String(linha[0]).trim(),
        centroCusto: String(linha[1]).trim(),
        nomeCentro: linha[2]
      };
    });
}


// ------------------------------------------------------------
// INSERÇÃO — pronto para quando os formulários forem plugados
// ------------------------------------------------------------

/**
 * Insere uma nova linha na aba do tipo + unidade informados.
 * dados = { 'Material': 'Lona de borracha', 'Quantidade': 2, ... }
 * Campos não informados ficam em branco.
 */
/**
 * Exclui uma linha de vez — usada pelo botão Excluir no popup de
 * detalhes do Serviço (com confirmação já feita do lado do site).
 */
function excluirSolicitacao(tipo, unidade, linha) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos: ' + tipo + ' / ' + unidade };

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cfg = TIPOS[tipo];
    var grupoApagado = grupoDaLinha_(aba, cfg, linha);
    aba.deleteRow(linha);
    try { historicoAposExclusao_(tipo, unidade, linha); } catch (e) {}
    limparGrupoOrfao_(aba, cfg, grupoApagado);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/**
 * Duplica uma linha existente — cria uma cópia exata, logo em seguida
 * na planilha. Usado quando uma solicitação de Serviço vem com peça e
 * serviço juntos: o PCM duplica a linha e coloca um N° de Solicitação
 * diferente em cada uma (um pra material, um pro serviço).
 */
function duplicarSolicitacao(tipo, unidade, linha) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos: ' + tipo + ' / ' + unidade };

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var cfg = TIPOS[tipo];
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var nCols = cfg.colunas.length;
    // Garante que a coluna ID_Grupo exista (abas antigas ainda não têm).
    var idxGrupo = cfg.colunas.indexOf('ID_Grupo'); // 0-based; -1 se o tipo não usa
    if (idxGrupo > -1) {
      if (aba.getMaxColumns() < nCols) aba.insertColumnsAfter(aba.getMaxColumns(), nCols - aba.getMaxColumns());
      if (String(aba.getRange(1, idxGrupo + 1).getValue()).trim() === '') aba.getRange(1, idxGrupo + 1).setValue('ID_Grupo');
    }

    var valores = aba.getRange(linha, 1, 1, nCols).getValues()[0];
    var grupo = '';
    if (idxGrupo > -1) {
      grupo = String(valores[idxGrupo] || '').trim();
      if (!grupo) {
        // Novo grupo: G1, G2, G3... (próximo número livre na aba)
        var maior = 0;
        var ultima = aba.getLastRow();
        if (ultima >= 2) {
          aba.getRange(2, idxGrupo + 1, ultima - 1, 1).getValues().forEach(function (v) {
            var m = String(v[0]).match(/^G(\d+)$/i);
            if (m) maior = Math.max(maior, Number(m[1]));
          });
        }
        grupo = 'G' + (maior + 1);
        aba.getRange(linha, idxGrupo + 1).setValue(grupo); // marca a linha original também
      }
      valores[idxGrupo] = grupo;
    }
    aba.appendRow(valores);
    return { ok: true, linha: aba.getLastRow(), grupo: grupo };
  } finally {
    lock.releaseLock();
  }
}

function inserirSolicitacao(tipo, unidade, dados) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos: ' + tipo + ' / ' + unidade };

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var cfg = TIPOS[tipo];
  var linha = cfg.colunas.map(function (col) {
    if (col === 'Data' && !dados['Data']) {
      return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
    // Status_PCM fica em branco — é o PCM quem define isso na Gestão PPCM.
    // Aprovação já nasce no status certo — a maioria "Aguardando", mas
    // Gerência Industrial e ETA pulam direto pro Nível 3 (ver proximaEtapaAprovacao).
    if (col === 'Aprovacao' && !dados['Aprovacao'] && TIPOS_COM_APROVACAO.indexOf(tipo) > -1) return statusInicialAprovacao(dados['Setor']);
    if (col === 'Tipo' && !dados['Tipo'] && (tipo === 'servicos' || tipo === 'eta' || tipo === 'materiais')) return 'Safra';
    return dados[col] !== undefined ? dados[col] : '';
  });

  aba.appendRow(linha);
  return { ok: true, linha: aba.getLastRow() };
}

/**
 * Insere várias linhas de uma vez na aba do tipo + unidade
 * informados — usado pela tela de Solicitação de Materiais,
 * que permite adicionar vários itens antes de enviar tudo junto.
 * listaDados = [ { 'Material': '...', 'Quantidade': 2, ... }, ... ]
 */
function inserirSolicitacoesEmLote(tipo, unidade, listaDados) {
  var nomeAba = nomeDaAba(tipo, unidade);
  if (!nomeAba) return { ok: false, erro: 'Tipo/unidade inválidos: ' + tipo + ' / ' + unidade };

  var ss = getPlanilha();
  var aba = ss.getSheetByName(nomeAba);
  if (!aba) return { ok: false, erro: 'Aba "' + nomeAba + '" não encontrada.' };

  var cfg = TIPOS[tipo];
  // Grava a data como TEXTO formatado (não como objeto Date). Um objeto
  // Date bruto vindo de volta na leitura já provou quebrar o
  // google.script.run silenciosamente — melhor nem gravar assim.
  var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');

  var linhas = listaDados.map(function (dados) {
    return cfg.colunas.map(function (col) {
      if (col === 'Data' && !dados['Data']) return hoje;
      // Status_PCM fica em branco — é o PCM quem define isso na Gestão PPCM.
      // Aprovação já nasce no status certo (ver proximaEtapaAprovacao).
      if (col === 'Aprovacao' && !dados['Aprovacao'] && TIPOS_COM_APROVACAO.indexOf(tipo) > -1) return statusInicialAprovacao(dados['Setor']);
      if (col === 'Tipo' && !dados['Tipo'] && (tipo === 'servicos' || tipo === 'eta' || tipo === 'materiais')) return 'Safra';
      return dados[col] !== undefined ? dados[col] : '';
    });
  });

  if (linhas.length > 0) {
    var linhaInicial = aba.getLastRow() + 1;
    aba.getRange(linhaInicial, 1, linhas.length, cfg.colunas.length).setValues(linhas);
  }

  return { ok: true, quantidade: linhas.length };
}


// ------------------------------------------------------------
// ANEXOS — salvar PDF/imagem no Drive e devolver o link
// ------------------------------------------------------------

/**
 * Salva um arquivo (base64) na pasta do Drive da unidade certa e devolve a URL.
 * base64Data: string base64 pura (sem o prefixo "data:...;base64,")
 * nomeArquivo: ex. "orcamento_bomba_123.pdf"
 * mimeType: ex. "application/pdf"
 * unidade: 'queiroz' ou 'clementina' — decide em qual pasta o arquivo cai.
 */
/**
 * Salva a Nota Fiscal emitida (enviada pelo PPCM) numa subpasta
 * "Notas Fiscais" dentro da pasta de anexos da unidade — a subpasta é
 * criada sozinha na primeira vez. Devolve o link do arquivo.
 */
/**
 * Aviso de Nota Fiscal nova (pop-up no canto da tela). Consulta barata:
 * só olha o fim da aba. ultimaLinhaVista = null -> só devolve a linha
 * atual (usado como ponto de partida, sem avisar nada).
 */
function getNovasNF(unidade, ultimaLinhaVista) {
  var aba = getPlanilha().getSheetByName(nomeDaAba('notafiscal', unidade));
  var ultima = aba ? aba.getLastRow() : 0;
  var res = { ultimaLinha: ultima, total: 0, novas: [] };
  if (!aba || ultimaLinhaVista === null || ultimaLinhaVista === undefined || ultimaLinhaVista === '') return res;
  ultimaLinhaVista = Number(ultimaLinhaVista) || 0;
  if (ultima <= ultimaLinhaVista) return res;

  var chaves = TIPOS.notafiscal.chaves;
  var desde = Math.max(ultimaLinhaVista + 1, 2);
  res.total = ultima - desde + 1;
  var qtd = Math.min(res.total, 20);
  var inicio = ultima - qtd + 1;
  var valores = aba.getRange(inicio, 1, qtd, chaves.length).getValues();
  var iSol = chaves.indexOf('solicitante'), iMat = chaves.indexOf('material'), iForn = chaves.indexOf('fornecedor');
  valores.forEach(function (v, k) {
    if (v[0] === '' || v[0] === null) return;
    res.novas.push({
      linha: inicio + k,
      solicitante: String(v[iSol] || ''),
      material: String(v[iMat] || ''),
      fornecedor: String(v[iForn] || '')
    });
  });
  return res;
}

function salvarArquivoNF(base64Data, nomeArquivo, mimeType, unidade) {
  var bytes = Utilities.base64Decode(base64Data);
  var blob = Utilities.newBlob(bytes, mimeType, nomeArquivo);
  var pasta = DriveApp.getFolderById(getPastaNF(unidade));
  var arquivo = pasta.createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, url: arquivo.getUrl(), id: arquivo.getId() };
}

/**
 * Entrega um arquivo do Drive ao navegador (base64) sem o usuário precisar abrir
 * drive.google.com — útil quando a rede da empresa bloqueia esse endereço.
 * Segurança: exige sessão válida e só entrega arquivos que estejam dentro das
 * pastas de anexos/NF do portal (nunca outros arquivos do Drive do dono do script).
 */
function obterArquivoDrive(usuario, unidade, exp, token, url) {
  if (!usuario || !exp || !token || Number(exp) < Date.now() || assinarSessao_(usuario, unidade, Number(exp)) !== token) {
    return { ok: false, erro: 'Sessão inválida. Saia e entre novamente.' };
  }
  var m = String(url || '').match(/\/d\/([\w-]+)/) || String(url || '').match(/[?&]id=([\w-]+)/);
  if (!m) return { ok: false, erro: 'Link de arquivo inválido.' };

  var arquivo;
  try { arquivo = DriveApp.getFileById(m[1]); }
  catch (e) { return { ok: false, erro: 'Arquivo não encontrado no Drive.' }; }

  // Só pastas do portal (e subpastas até 4 níveis acima do arquivo)
  var permitidas = [PASTA_ANEXOS_QUEIROZ_ID, PASTA_ANEXOS_CLEMENTINA_ID, PASTA_NF_QUEIROZ_ID, PASTA_NF_CLEMENTINA_ID];
  var dentro = false;
  var nivel = [arquivo];
  for (var d = 0; d < 4 && !dentro && nivel.length; d++) {
    var proximo = [];
    nivel.forEach(function (item) {
      var pais = item.getParents();
      while (pais.hasNext()) {
        var pai = pais.next();
        if (permitidas.indexOf(pai.getId()) > -1) dentro = true;
        proximo.push(pai);
      }
    });
    nivel = proximo;
  }
  if (!dentro) return { ok: false, erro: 'Este arquivo não pertence às pastas do portal.' };

  var blob = arquivo.getBlob();
  var bytes = blob.getBytes();
  if (bytes.length > 20 * 1024 * 1024) {
    return { ok: false, erro: 'Arquivo muito grande para abrir pelo app (' + Math.round(bytes.length / 1048576) + ' MB).' };
  }
  return { ok: true, nome: arquivo.getName(), mime: blob.getContentType() || 'application/octet-stream', base64: Utilities.base64Encode(bytes) };
}

function salvarAnexo(base64Data, nomeArquivo, mimeType, unidade) {
  var bytes = Utilities.base64Decode(base64Data);
  var blob = Utilities.newBlob(bytes, mimeType, nomeArquivo);
  var pasta = DriveApp.getFolderById(getPastaAnexos(unidade));
  var arquivo = pasta.createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, url: arquivo.getUrl(), id: arquivo.getId() };
}
