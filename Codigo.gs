// Configuração e integração com Google Planilhas
const ABAS = {
  equipe: {nome:'Equipe', campos:{id:'ID', nome:'Nome', papel:'Papel', versao:'Versão', email:'E-mail Google'}},
  projetos: {nome:'Projetos', campos:{id:'ID', nome:'Projeto', objetivo:'Objetivo', prazo:'Prazo', versao:'Versão'}},
  tarefas: {nome:'Tarefas', campos:{id:'ID', projetoId:'ID do projeto', titulo:'Tarefa', etapa:'Etapa', status:'Situação', responsavelId:'ID do responsável', revisorId:'ID do revisor', prazo:'Prazo', prioridade:'Prioridade', dependenciaId:'ID da dependência', descricao:'Descrição', criterio:'Critério de aceitação', link:'Link do material', checklist:'Checklist', arquivada:'Arquivada', versao:'Versão'}}
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('isacarlos </>')
    .addItem('Abrir painel de equipe', 'abrirPainel')
    .addToUi();
}

function configurarBase() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  if (!planilha) throw new Error('Abra o Apps Script pela planilha em Extensões → Apps Script.');
  return comTrava_(function () {
    const propriedades = PropertiesService.getScriptProperties();
    const idSalvo = propriedades.getProperty('PLANILHA_ID');
    if (idSalvo && idSalvo !== planilha.getId()) {
      throw new Error('Este projeto de script já está vinculado a outra planilha.');
    }
    Object.keys(ABAS).forEach(function (tipo) {
      const esquema = ABAS[tipo];
      const cabecalhos = Object.values(esquema.campos);
      const aba = planilha.getSheetByName(esquema.nome) || planilha.insertSheet(esquema.nome);
      if (aba.getMaxColumns() < cabecalhos.length) {
        aba.insertColumnsAfter(aba.getMaxColumns(), cabecalhos.length - aba.getMaxColumns());
      }
      if (aba.getLastRow() > 0) {
        if (tipo === 'equipe') acrescentarEmailEquipe_(aba, cabecalhos);
        conferirCabecalho_(aba, esquema);
      } else {
        aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
        aba.setFrozenRows(1);
        aba.setColumnWidths(1, cabecalhos.length, 145);
        ['titulo','nome','objetivo','descricao','criterio','email'].forEach(function (campo) {
          const coluna = Object.keys(esquema.campos).indexOf(campo) + 1;
          if (coluna) aba.setColumnWidth(coluna, 260);
        });
      }
      aba.getRange(1, 1, 1, cabecalhos.length)
        .setFontWeight('bold').setBackground('#56143c').setFontColor('#ffffff');
      aba.setTabColor('#d02a78');
    });
    if (!idSalvo) {
      const exemplos = exemplos_(hoje_(planilha));
      const base = lerBase_(planilha);
      Object.keys(ABAS).forEach(function (tipo) {
        const faltantes = exemplos[tipo].filter(item => !item_(base[tipo], item.id));
        if (faltantes.length) gravarLinhas_(planilha, tipo, faltantes);
      });
      propriedades.setProperty('PLANILHA_ID', planilha.getId());
    }
    SpreadsheetApp.flush();
    console.log('Painel preparado: ' + planilha.getUrl());
    return 'Base configurada. Recarregue a planilha para ver o menu isacarlos </>.';
  });
}

function doGet() {
  return criarInterface_();
}

function abrirPainel() {
  const painel = criarInterface_().setWidth(1240).setHeight(830);
  SpreadsheetApp.getUi().showModelessDialog(painel, 'isacarlos </>');
}

function criarInterface_() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('isacarlos </> | Gestão de projetos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function abrirBase_() {
  const id = PropertiesService.getScriptProperties().getProperty('PLANILHA_ID');
  if (!id) throw new Error('Execute configurarBase no editor do Apps Script para preparar a planilha.');
  return SpreadsheetApp.openById(id);
}

function operar(acao, entrada) {
  const dados = entrada && typeof entrada === 'object' ? entrada : {};
  if (acao === 'enviarGoogleTarefas') return enviarGoogleTarefas_(dados.projetoId);
  return comTrava_(function () {
    const planilha = abrirBase_();
    const base = lerBase_(planilha);
    const criarId = function () { return Utilities.getUuid(); };
    const operacoes = {
      salvarProjeto: ['projetos', salvarProjeto_],
      salvarPessoa: ['equipe', salvarPessoa_],
      salvarTarefa: ['tarefas', salvarTarefa_],
      arquivarTarefa: ['tarefas', arquivarTarefa_]
    };
    let registroId = '';
    if (acao !== 'carregar') {
      if (!Object.prototype.hasOwnProperty.call(operacoes, acao)) throw new Error('Operação desconhecida.');
      const [tipo, executar] = operacoes[acao];
      const registro = executar(base, dados, criarId);
      salvarLinha_(planilha, tipo, registro);
      const indice = base[tipo].findIndex(item => item.id === registro.id);
      if (indice < 0) base[tipo].push(registro);
      else base[tipo][indice] = registro;
      registroId = registro.id;
    }
    return Object.assign(base, {etapas:ETAPAS, status:STATUS, prioridades:PRIORIDADES, hoje:hoje_(planilha), planilhaUrl:planilha.getUrl(), registroId});
  });
}

function comTrava_(executar) {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(15000)) throw new Error('O painel está ocupado. Tente novamente em instantes.');
  try {
    return executar();
  } finally {
    trava.releaseLock();
  }
}

function hoje_(planilha) {
  return Utilities.formatDate(new Date(), planilha.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function acrescentarEmailEquipe_(aba, cabecalhos) {
  const coluna = cabecalhos.length;
  const atuais = aba.getRange(1, 1, 1, coluna).getValues()[0];
  if (atuais[coluna - 1] || atuais.slice(0, -1).some((valor, i) => valor !== cabecalhos[i])) return;
  if (aba.getRange(1, coluna, aba.getLastRow(), 1).getValues().some(linha => linha[0] !== '')) return;
  aba.getRange(1, coluna, 1, 1).setValues([[cabecalhos[coluna - 1]]]);
  aba.setColumnWidth(coluna, 260);
}

function conferirCabecalho_(aba, esquema) {
  const esperado = Object.values(esquema.campos);
  if (aba.getMaxColumns() < esperado.length || aba.getRange(1, 1, 1, esperado.length).getValues()[0].some((valor, i) => valor !== esperado[i])) {
    const instrucao = esquema.nome === 'Equipe' ? ' Se atualizou o painel, execute configurarBase.' : '';
    throw new Error('Os cabeçalhos da aba ' + esquema.nome + ' precisam seguir a ordem do painel.' + instrucao);
  }
}

function lerBase_(planilha) {
  const fuso = planilha.getSpreadsheetTimeZone();
  return Object.fromEntries(Object.entries(ABAS).map(function ([tipo, esquema]) {
    const aba = planilha.getSheetByName(esquema.nome);
    if (!aba) throw new Error('Aba ' + esquema.nome + ' não encontrada. Execute configurarBase pela planilha.');
    conferirCabecalho_(aba, esquema);
    const campos = Object.keys(esquema.campos);
    const total = aba.getLastRow() - 1;
    const linhas = total > 0 ? aba.getRange(2, 1, total, campos.length).getValues() : [];
    const registros = linhas.filter(linha => String(linha[0]).trim()).map(function (linha) {
      return Object.fromEntries(campos.map(function (campo, i) {
        const valor = linha[i];
        if (campo === 'prazo' && valor instanceof Date) return [campo, Utilities.formatDate(valor, fuso, 'yyyy-MM-dd')];
        if (campo === 'checklist') return [campo, String(valor).split(',').filter(Boolean)];
        if (campo === 'arquivada') return [campo, valor === true || String(valor).toLowerCase() === 'sim'];
        return [campo, String(valor)];
      }));
    });
    if (new Set(registros.map(item => item.id)).size !== registros.length) throw new Error('Há IDs duplicados na aba ' + esquema.nome + '.');
    return [tipo, registros];
  }));
}

function valorCelula_(valor) {
  if (Array.isArray(valor)) return valor.join(',');
  if (typeof valor === 'boolean') return valor ? 'sim' : 'não';
  const texto = String(valor == null ? '' : valor);
  return /^[=+@'\-]/.test(texto) ? "'" + texto : texto;
}

function gravarLinhas_(planilha, tipo, registros, linhaInicial) {
  const esquema = ABAS[tipo];
  const aba = planilha.getSheetByName(esquema.nome);
  const campos = Object.keys(esquema.campos);
  const primeiraLinha = linhaInicial || aba.getLastRow() + 1;
  const ultimaLinha = primeiraLinha + registros.length - 1;
  if (ultimaLinha > aba.getMaxRows()) aba.insertRowsAfter(aba.getMaxRows(), ultimaLinha - aba.getMaxRows());
  const valores = registros.map(item => campos.map(campo => valorCelula_(item[campo])));
  aba.getRange(primeiraLinha, 1, registros.length, campos.length).setNumberFormat('@').setValues(valores);
  SpreadsheetApp.flush();
}

function salvarLinha_(planilha, tipo, registro) {
  const aba = planilha.getSheetByName(ABAS[tipo].nome);
  const total = aba.getLastRow() - 1;
  const ids = total > 0 ? aba.getRange(2, 1, total, 1).getValues() : [];
  const indice = ids.findIndex(linha => String(linha[0]) === registro.id);
  gravarLinhas_(planilha, tipo, [registro], indice < 0 ? undefined : indice + 2);
}

// Regras do painel e projeto de exemplo
const ETAPAS = [
  {id:'fluxo', nome:'Fluxo', icone:'account_tree', cor:'violeta', resumo:'Mapeie o caminho do usuário e os cenários alternativos.', itens:['Desenhar o caminho principal','Mapear exceções e caminhos alternativos','Alinhar os critérios de aceitação']},
  {id:'modelagem', nome:'Modelagem', icone:'schema', cor:'violeta', resumo:'Defina os dados, os estados e as regras do sistema.', itens:['Identificar entidades e relações','Modelar estados e transições','Validar regras e contratos']},
  {id:'design', nome:'Design', icone:'palette', cor:'rosa', resumo:'Planeje a interface, a acessibilidade e os estados das telas.', itens:['Criar ou atualizar o protótipo','Cobrir estados de erro, espera e sucesso','Revisar a acessibilidade']},
  {id:'documentacao', nome:'Documentação', icone:'description', cor:'azul', resumo:'Registre decisões, regras, integrações e instruções.', itens:['Registrar a decisão e suas razões','Documentar regras e integrações','Vincular o documento à tarefa']},
  {id:'codigo', nome:'Codificação', icone:'code', cor:'rosa', resumo:'Implemente a solução e registre as mudanças no repositório.', itens:['Implementar conforme os critérios','Tratar falhas e casos de borda','Executar as verificações locais']},
  {id:'texto', nome:'Revisão de texto', icone:'spellcheck', cor:'ambar', resumo:'Revise a clareza e a consistência dos textos do produto.', itens:['Revisar clareza e ortografia','Padronizar a terminologia','Conferir botões e mensagens de erro']},
  {id:'revisao', nome:'Revisão técnica', icone:'rate_review', cor:'azul', resumo:'Revise mudanças, riscos e comportamento com outra pessoa.', itens:['Revisar as mudanças no código','Conferir riscos e critérios de aceitação','Registrar parecer e ajustes']},
  {id:'teste', nome:'Testes', icone:'science', cor:'verde', resumo:'Valide o comportamento e registre evidências.', itens:['Testar o caminho principal e as falhas','Executar testes de regressão','Registrar evidências e pendências']},
  {id:'entrega', nome:'Entrega', icone:'rocket_launch', cor:'verde', resumo:'Valide o aceite e registre como acompanhar a entrega.', itens:['Confirmar o aceite da entrega','Atualizar o guia ou as notas da versão','Definir quem acompanha após a entrega']}
];

const STATUS = [
  {id:'a-fazer', nome:'A fazer', cor:'neutra'},
  {id:'andamento', nome:'Em andamento', cor:'rosa'},
  {id:'revisao', nome:'Em revisão', cor:'violeta'},
  {id:'bloqueada', nome:'Bloqueada', cor:'ambar'},
  {id:'concluida', nome:'Concluída', cor:'verde'}
];

const PRIORIDADES = [
  {id:'baixa', nome:'Baixa'},
  {id:'media', nome:'Média'},
  {id:'alta', nome:'Alta'}
];

function texto_(valor, limite, campo, obrigatorio) {
  const texto = typeof valor === 'string' ? valor.trim() : '';
  if (obrigatorio && !texto) throw new Error('Preencha ' + campo + '.');
  if (texto.length > limite) throw new Error('O campo ' + campo + ' aceita até ' + limite + ' caracteres.');
  return texto;
}

function data_(valor, campo) {
  if (!valor) return '';
  if (typeof valor === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(valor)) {
    const data = new Date(valor + 'T00:00:00Z');
    if (!isNaN(data) && data.toISOString().slice(0, 10) === valor) return valor;
  }
  throw new Error('Informe uma data válida em ' + campo + '.');
}

function dataRelativa_(hoje, dias) {
  const data = new Date(hoje + 'T12:00:00Z');
  data.setUTCDate(data.getUTCDate() + dias);
  return data.toISOString().slice(0, 10);
}

function item_(lista, id) {
  return lista.find(item => item.id === id);
}

function existente_(lista, entrada, permiteNovo) {
  if (!entrada.id && permiteNovo) return null;
  const item = item_(lista, entrada.id);
  if (!item) throw new Error('Registro não encontrado. Atualize o painel.');
  if (item.versao !== entrada.versao) {
    throw new Error('Este registro mudou enquanto estava aberto. Atualize o painel e abra o registro novamente.');
  }
  return item;
}

function link_(valor) {
  const url = texto_(valor, 800, 'link do material', false);
  if (url && !/^https?:\/\/[^\s/?#\\]+(?:[/?#][^\s\\]*)?$/i.test(url)) {
    throw new Error('Use um link completo que comece com https:// ou http://.');
  }
  return url;
}

function salvarProjeto_(base, entrada, criarId) {
  const anterior = existente_(base.projetos, entrada, true);
  return {
    id: anterior ? anterior.id : criarId(),
    nome: texto_(entrada.nome, 90, 'o nome do projeto', true),
    objetivo: texto_(entrada.objetivo, 700, 'o objetivo', false),
    prazo: data_(entrada.prazo, 'prazo do projeto'),
    versao: criarId()
  };
}

function normalizarEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function salvarPessoa_(base, entrada, criarId) {
  const anterior = existente_(base.equipe, entrada, false);
  const valorEmail = entrada.email === undefined ? anterior.email : entrada.email;
  const email = normalizarEmail_(texto_(valorEmail, 254, 'o e-mail Google', false));
  if (email && !/^[^\s@]+@[^\s@.]+(?:\.[^\s@.]+)+$/.test(email)) throw new Error('Informe um e-mail Google válido.');
  if (email && base.equipe.some(pessoa => pessoa.id !== anterior.id && normalizarEmail_(pessoa.email) === email)) {
    throw new Error('Este e-mail Google já está vinculado a outro integrante.');
  }
  return {
    id: anterior.id,
    nome: texto_(entrada.nome, 60, 'o nome da pessoa', true),
    papel: texto_(entrada.papel, 80, 'o papel na equipe', true),
    email,
    versao: criarId()
  };
}

function validarDependencia_(base, id, projetoId, dependenciaId, dependenciaAnterior) {
  if (!dependenciaId) return;
  const dependencia = item_(base.tarefas, dependenciaId);
  if (!dependencia || dependencia.projetoId !== projetoId || (dependencia.arquivada && dependenciaId !== dependenciaAnterior)) {
    throw new Error('Selecione uma dependência ativa do mesmo projeto.');
  }
  const visitados = new Set([id]);
  let atual = dependencia;
  while (atual) {
    if (visitados.has(atual.id)) throw new Error('Esta dependência criaria um ciclo entre tarefas.');
    visitados.add(atual.id);
    atual = item_(base.tarefas, atual.dependenciaId);
  }
}

function salvarTarefa_(base, entrada, criarId) {
  const anterior = existente_(base.tarefas, entrada, true);
  if (anterior && anterior.arquivada) throw new Error('Restaure a tarefa antes de editá-la.');
  const id = anterior ? anterior.id : criarId();
  const projetoId = anterior ? anterior.projetoId : entrada.projetoId;
  if (!item_(base.projetos, projetoId)) throw new Error('Selecione um projeto.');
  const etapa = item_(ETAPAS, entrada.etapa);
  if (!etapa || !item_(STATUS, entrada.status) || !item_(PRIORIDADES, entrada.prioridade)) {
    throw new Error('Confira a etapa, a situação e a prioridade.');
  }
  const responsavelId = entrada.responsavelId || '';
  const revisorId = entrada.revisorId || '';
  if (!item_(base.equipe, responsavelId)) throw new Error('Selecione a pessoa responsável.');
  if (revisorId && !item_(base.equipe, revisorId)) throw new Error('Selecione alguém da equipe para a revisão.');
  if (revisorId === responsavelId) throw new Error('Escolha outra pessoa para a revisão.');
  const dependenciaId = entrada.dependenciaId || '';
  validarDependencia_(base, id, projetoId, dependenciaId, anterior && anterior.dependenciaId);
  const marcados = Array.isArray(entrada.checklist) ? entrada.checklist.map(String) : [];
  return {
    id, projetoId,
    titulo: texto_(entrada.titulo, 120, 'o título da tarefa', true),
    etapa: etapa.id,
    status: entrada.status,
    responsavelId, revisorId,
    prazo: data_(entrada.prazo, 'prazo da tarefa'),
    prioridade: entrada.prioridade,
    dependenciaId,
    descricao: texto_(entrada.descricao, 1800, 'a descrição', false),
    criterio: texto_(entrada.criterio, 1000, 'o critério de aceitação', false),
    link: link_(entrada.link),
    checklist: etapa.itens.map((_, indice) => String(indice)).filter(indice => marcados.includes(indice)),
    arquivada: false,
    versao: criarId()
  };
}

function arquivarTarefa_(base, entrada, criarId) {
  const anterior = existente_(base.tarefas, entrada, false);
  if (typeof entrada.arquivada !== 'boolean') throw new Error('Selecione se a tarefa deve ser arquivada ou restaurada.');
  return Object.assign({}, anterior, {arquivada: entrada.arquivada, versao: criarId()});
}

function exemplos_(hoje) {
  const equipe = [
    {id:'pessoa-1', nome:'Pessoa 1', papel:'Produto e documentação', versao:'inicial', email:''},
    {id:'pessoa-2', nome:'Pessoa 2', papel:'Engenharia de software', versao:'inicial', email:''},
    {id:'pessoa-3', nome:'Pessoa 3', papel:'Design e qualidade', versao:'inicial', email:''}
  ];
  const projetos = [{id:'projeto-exemplo', nome:'Checkout da loja', objetivo:'Entregar o fluxo de compra com pagamento, confirmação e mensagens claras em caso de erro.', prazo:dataRelativa_(hoje, 14), versao:'inicial'}];
  const entregas = [
    ['Mapear o fluxo de compra','fluxo','concluida',1,3,-6,'alta','','Incluir pagamento aprovado, recusado e pendente.','O mapa cobre os três resultados de pagamento.'],
    ['Modelar pedido e pagamento','modelagem','concluida',2,1,-4,'alta','T01','Desenhar os estados do pedido e das tentativas de pagamento.','O diagrama descreve as transições e a regra para cliques repetidos.'],
    ['Prototipar a tela de checkout','design','concluida',3,1,-2,'media','T01','Criar o protótipo da tela e os estados de espera e erro.','O protótipo inclui navegação por teclado e mensagens de erro visíveis.'],
    ['Documentar o contrato da API','documentacao','concluida',1,2,-1,'media','T02','Registrar os campos e as respostas do serviço de pagamentos.','O documento descreve os campos obrigatórios e os códigos de retorno.'],
    ['Integrar a API de pagamentos','codigo','bloqueada',2,3,-1,'alta','T04','O acesso ao ambiente de testes do fornecedor está pendente.','Uma compra de teste registra o pagamento e atualiza o pedido.'],
    ['Implementar a tela de checkout','codigo','andamento',2,3,2,'alta','T03','Construir o formulário e usar respostas simuladas enquanto a integração está bloqueada.','A tela trata pagamento aprovado, recusado e pendente com dados simulados.'],
    ['Revisar mensagens de erro','texto','revisao',1,3,1,'media','T03','Revisar o texto para cartão recusado e conexão indisponível.','As mensagens dão uma próxima ação clara em linguagem simples.'],
    ['Preparar os cenários de teste','teste','andamento',3,2,3,'alta','T02','Cobrir fluxo principal, recusa e dois cliques no botão de pagamento.','Há cenários com resultado esperado para cada caso.'],
    ['Revisar a integração de pagamento','revisao','a-fazer',3,2,6,'alta','T05','Revisar o tratamento de falhas e de cliques repetidos.','A revisão registra uma decisão para cada ponto levantado.'],
    ['Validar o checkout de ponta a ponta','teste','a-fazer',3,2,9,'alta','T09','Executar os testes usando o ambiente do fornecedor.','Os resultados e as evidências estão registrados na tarefa.'],
    ['Publicar e validar a entrega','entrega','a-fazer',1,2,13,'media','T10','Alinhar o aceite e registrar as notas da versão.','O aceite está registrado e a equipe sabe quem acompanha após o lançamento.']
  ];
  const tarefas = entregas.map(([titulo, etapa, status, responsavel, revisor, dias, prioridade, dependenciaId, descricao, criterio], indice) => ({
    id:'T' + String(indice + 1).padStart(2, '0'), projetoId:projetos[0].id, titulo, etapa, status,
    responsavelId:'pessoa-' + responsavel, revisorId:'pessoa-' + revisor, prazo:dataRelativa_(hoje, dias),
    prioridade, dependenciaId, descricao, criterio, link:'',
    checklist:status === 'concluida' ? ['0','1','2'] : [], arquivada:false, versao:'inicial'
  }));
  return {equipe, projetos, tarefas};
}

// Envio individual para o Google Tarefas
const NOME_LISTA_GOOGLE = 'isacarlos';

function enviarGoogleTarefas_(projetoId) {
  if (typeof Tasks === 'undefined') {
    throw new Error('No editor do Apps Script, adicione Tasks API em Serviços para ativar o Google Tarefas.');
  }
  const email = normalizarEmail_(Session.getActiveUser().getEmail());
  const emailExecucao = normalizarEmail_(Session.getEffectiveUser().getEmail());
  if (!email || email !== emailExecucao) {
    throw new Error('Abra o painel com a sua conta Google. No app da Web, use a implantação que executa como o usuário que acessa.');
  }

  const {planilha, projeto, tarefas} = comTrava_(function () {
    const planilha = abrirBase_();
    const base = lerBase_(planilha);
    const perfil = base.equipe.filter(pessoa => normalizarEmail_(pessoa.email) === email);
    if (perfil.length !== 1) throw new Error('Cadastre o e-mail desta conta Google em um perfil na área Equipe.');
    const projeto = item_(base.projetos, projetoId);
    if (!projeto) throw new Error('Selecione um projeto válido no painel.');
    const tarefas = base.tarefas.filter(tarefa => tarefa.projetoId === projeto.id && tarefa.responsavelId === perfil[0].id && !tarefa.arquivada && tarefa.status !== 'concluida');
    return {planilha, projeto, tarefas};
  });

  const resultado = {total:tarefas.length, novas:0, atualizadas:0, existentes:0, falha:''};
  if (!tarefas.length) return resultado;
  const trava = LockService.getUserLock();
  if (!trava.tryLock(10000)) throw new Error('Já há um envio em andamento para a sua conta.');
  try {
    exportarTarefas_(planilha, projeto, tarefas, resultado);
  } catch (erro) {
    resultado.falha = String(erro && erro.message || erro).slice(0, 240);
  } finally {
    trava.releaseLock();
  }
  return resultado;
}

function listarGoogle_(listar, opcoes) {
  const itens = [];
  let pageToken;
  do {
    const pagina = listar(pageToken ? Object.assign({pageToken}, opcoes) : opcoes);
    itens.push(...(pagina.items || []));
    pageToken = pagina.nextPageToken;
  } while (pageToken);
  return itens;
}

function exportarTarefas_(planilha, projeto, tarefas, resultado) {
  const propriedades = PropertiesService.getUserProperties();
  const gravados = propriedades.getProperties();
  const listas = listarGoogle_(opcoes => Tasks.Tasklists.list(opcoes), {maxResults:100});
  const lista = item_(listas, gravados.googleTasksList) || listas.find(item => item.title === NOME_LISTA_GOOGLE) || Tasks.Tasklists.insert({title:NOME_LISTA_GOOGLE});
  propriedades.setProperty('googleTasksList', lista.id);

  const itens = listarGoogle_(opcoes => Tasks.Tasks.list(lista.id, opcoes), {maxResults:100, showCompleted:true, showHidden:true});
  const porId = new Map(itens.map(item => [item.id, item]));
  const prefixo = '[isacarlos ' + planilha.getId() + '/';
  const porReferencia = new Map();
  itens.forEach(function (item) {
    const referencia = String(item.notes || '').split(/\r?\n/).find(linha => linha.startsWith(prefixo) && linha.endsWith(']'));
    if (referencia) porReferencia.set(referencia, item);
  });

  tarefas.forEach(function (tarefa) {
    const referencia = prefixo + tarefa.id + ']';
    const chave = 'googleTarefa.' + tarefa.id;
    const anterior = porId.get(gravados[chave]) || porReferencia.get(referencia);
    const data = data_(tarefa.prazo, 'prazo da tarefa ' + tarefa.titulo);
    const due = data ? data + 'T00:00:00.000Z' : null;
    if (!anterior) {
      const dados = {title:tarefa.titulo, notes:[projeto.nome, planilha.getUrl(), '', referencia].join('\n')};
      if (due) dados.due = due;
      const criada = Tasks.Tasks.insert(dados, lista.id);
      resultado.novas++;
      propriedades.setProperty(chave, criada.id);
      return;
    }

    const mudancas = {};
    if (anterior.title !== tarefa.titulo) mudancas.title = tarefa.titulo;
    if (String(anterior.due || '').slice(0, 10) !== data) mudancas.due = due;
    if (Object.keys(mudancas).length) {
      Tasks.Tasks.patch(mudancas, lista.id, anterior.id);
      resultado.atualizadas++;
    } else {
      resultado.existentes++;
    }
    if (gravados[chave] !== anterior.id) propriedades.setProperty(chave, anterior.id);
  });
}
