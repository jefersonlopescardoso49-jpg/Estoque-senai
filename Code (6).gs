
/***************************************************************
 * SENAI - SISTEMA INTELIGENTE DE CONTROLE DE ESTOQUE
 *
 * BACKEND: GOOGLE APPS SCRIPT
 * BANCO DE DADOS: GOOGLE SHEETS
 *
 * Módulos:
 * 1. Cadastro de materiais
 * 2. Entrada de materiais
 * 3. Retirada e empréstimos
 * 4. Devoluções parciais e totais
 * 5. Histórico de movimentações
 * 6. Controle por matrícula
 * 7. Código de barras
 * 8. Dashboard e alertas
 * 9. Edição e exclusão de materiais
 ***************************************************************/


/* =============================================================
   1. CONFIGURAÇÕES
============================================================= */

const CONFIG = {
  BANCO_ID: 'ID_BANCO_ESTOQUE',

  ABAS: {
    MATERIAIS: 'Materiais',
    MOVIMENTACOES: 'Movimentacoes',
    EMPRESTIMOS: 'Emprestimos'
  },

  COLUNAS: {
    MATERIAIS: [
      'ID',
      'Codigo',
      'Nome',
      'Categoria',
      'Unidade',
      'Quantidade',
      'Minimo',
      'Localizacao',
      'Sala',
      'Bloco',
      'Ativo',
      'CriadoEm',
      'AtualizadoEm'
    ],

    MOVIMENTACOES: [
      'ID',
      'Codigo',
      'Material',
      'Tipo',
      'Quantidade',
      'Responsavel',
      'DataHora',
      'Observacao',
      'Sala',
      'Bloco',
      'Matricula',
      'EmprestimoID'
    ],

    EMPRESTIMOS: [
      'ID',
      'Codigo',
      'Material',
      'QuantidadeRetirada',
      'QuantidadeDevolvida',
      'Responsavel',
      'Matricula',
      'Sala',
      'Bloco',
      'RetiradaEm',
      'Status',
      'Observacao'
    ]
  }
};


/* =============================================================
   2. ABERTURA DO SISTEMA
============================================================= */

function doGet(e) {
  const parametros = (e && e.parameter) ? e.parameter : {};

  // A página do scanner é aberta em uma aba própria, fora do iframe principal.
  const urlAplicativo = ScriptApp.getService().getUrl();

  // O leitor ocupa a mesma guia e retorna ao estoque após a leitura.
  if (parametros.scanner === '1') {
    const scanner = HtmlService.createTemplateFromFile('Scanner');
    scanner.nonce = String(parametros.nonce || '');
    scanner.webAppUrl = urlAplicativo;
    return scanner.evaluate()
      .setTitle('SENAI | Leitor de código de barras')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const pagina = HtmlService.createTemplateFromFile('Index');
  pagina.webAppUrl = urlAplicativo;
  pagina.codigoLido = '';
  if (parametros.scanResult) {
    const nonceRetorno = String(parametros.scanResult || '').trim();
    if (/^[a-zA-Z0-9_-]{8,160}$/.test(nonceRetorno)) {
      const cache = CacheService.getScriptCache();
      pagina.codigoLido = cache.get('scan_' + nonceRetorno) || '';
      cache.remove('scan_' + nonceRetorno);
    }
  }
  return pagina.evaluate()
    .setTitle('SENAI | Controle de Estoque')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


/* =============================================================
   3. BANCO DE DADOS
============================================================= */

function inicializarBanco() {

  const props = PropertiesService.getScriptProperties();

  let id = props.getProperty(CONFIG.BANCO_ID);
  let banco;

  if (id) {
    try {
      banco = SpreadsheetApp.openById(id);
    } catch (erro) {
      throw new Error(
        'Não foi possível acessar o banco de dados. Verifique as permissões.'
      );
    }
  } else {
    banco = SpreadsheetApp.create(
      'SENAI - Sistema de Controle de Estoque'
    );

    id = banco.getId();

    props.setProperty(CONFIG.BANCO_ID, id);
  }

  prepararAba_(
    banco,
    CONFIG.ABAS.MATERIAIS,
    CONFIG.COLUNAS.MATERIAIS
  );

  prepararAba_(
    banco,
    CONFIG.ABAS.MOVIMENTACOES,
    CONFIG.COLUNAS.MOVIMENTACOES
  );

  prepararAba_(
    banco,
    CONFIG.ABAS.EMPRESTIMOS,
    CONFIG.COLUNAS.EMPRESTIMOS
  );

  return {
    sucesso: true,
    mensagem: 'Banco de dados inicializado com sucesso!',
    url: banco.getUrl()
  };
}


/* =============================================================
   4. PREPARAÇÃO E ATUALIZAÇÃO DAS ABAS
============================================================= */

function prepararAba_(banco, nome, colunas) {

  let aba = banco.getSheetByName(nome);

  if (!aba) {
    aba = banco.insertSheet(nome);
  }

  if (aba.getLastRow() === 0) {

    aba.getRange(1, 1, 1, colunas.length)
      .setValues([colunas]);

  } else {

    const ultimaColuna = aba.getLastColumn();

    const existentes = aba.getRange(
      1,
      1,
      1,
      ultimaColuna
    ).getDisplayValues()[0];

    const duplicadas = existentes.filter(
      (v, i) => v && existentes.indexOf(v) !== i
    );

    if (duplicadas.length) {
      throw new Error(
        'Existem cabeçalhos duplicados na aba ' + nome
      );
    }

    colunas.forEach(coluna => {

      if (!existentes.includes(coluna)) {

        const novaColuna = aba.getLastColumn() + 1;

        aba.getRange(1, novaColuna).setValue(coluna);

      }

    });

  }

  const totalColunas = aba.getLastColumn();

  aba.setFrozenRows(1);

  aba.getRange(1, 1, 1, totalColunas)
    .setBackground('#12365A')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');

  return aba;
}


/* =============================================================
   5. CONEXÃO COM AS PLANILHAS
============================================================= */

function obterBanco_() {

  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(CONFIG.BANCO_ID);

  // Se o banco ainda não foi configurado neste projeto, inicializa
  // automaticamente. Se já existe, reutiliza a mesma planilha.
  if (!id) {
    const resultado = inicializarBanco();
    if (!resultado || !resultado.sucesso) {
      throw new Error('Não foi possível inicializar o banco de dados.');
    }
    id = props.getProperty(CONFIG.BANCO_ID);
  }

  if (!id) {
    throw new Error('O ID da planilha não foi salvo nas propriedades do projeto.');
  }

  try {
    return SpreadsheetApp.openById(id);
  } catch (erro) {
    throw new Error(
      'Não foi possível abrir a planilha do estoque. Verifique se ela existe e se a conta proprietária autorizou o Apps Script. Detalhe: ' + erro.message
    );
  }
}


function obterAba_(nome) {

  const aba = obterBanco_().getSheetByName(nome);

  if (!aba) {
    throw new Error('Aba não encontrada: ' + nome);
  }

  return aba;
}


function obterColunas_(aba) {

  return aba.getRange(
    1,
    1,
    1,
    aba.getLastColumn()
  ).getDisplayValues()[0];
}


function obterRegistros_(aba) {

  const ultima = aba.getLastRow();

  if (ultima < 2) return [];

  const colunas = obterColunas_(aba);

  const valores = aba.getRange(
    2,
    1,
    ultima - 1,
    colunas.length
  ).getValues();

  return valores.map((linha, indice) => {

    const objeto = {
      _linha: indice + 2
    };

    colunas.forEach((coluna, i) => {
      objeto[coluna] = linha[i];
    });

    return objeto;

  });

}


function adicionarRegistro_(aba, dados) {

  const colunas = obterColunas_(aba);

  const linha = colunas.map(coluna => {

    return dados[coluna] !== undefined
      ? dados[coluna]
      : '';

  });

  aba.appendRow(linha);

  return aba.getLastRow();
}


function atualizarRegistro_(aba, numeroLinha, dados) {

  const colunas = obterColunas_(aba);

  const atual = aba.getRange(
    numeroLinha,
    1,
    1,
    colunas.length
  ).getValues()[0];

  colunas.forEach((coluna, i) => {

    if (dados[coluna] !== undefined) {
      atual[i] = dados[coluna];
    }

  });

  aba.getRange(
    numeroLinha,
    1,
    1,
    colunas.length
  ).setValues([atual]);

}


/* =============================================================
   6. FUNÇÕES AUXILIARES
============================================================= */

function gerarID_() {
  return Utilities.getUuid();
}


function agora_() {
  return new Date();
}


function numeroValido_(valor, minimo) {

  const numero = Number(valor);

  if (
    !Number.isSafeInteger(numero) ||
    numero < minimo
  ) {
    throw new Error('Quantidade inválida.');
  }

  return numero;
}


function texto_(valor) {
  return String(valor === undefined || valor === null ? '' : valor).trim();
}


function formatarData_(data) {

  if (!(data instanceof Date)) return texto_(data);

  return Utilities.formatDate(
    data,
    Session.getScriptTimeZone(),
    'dd/MM/yyyy HH:mm:ss'
  );

}


function localizarMaterial_(codigo) {

  const aba = obterAba_(CONFIG.ABAS.MATERIAIS);

  const registros = obterRegistros_(aba);

  const material = registros.find(m =>
    String(m.Codigo) === String(codigo) &&
    String(m.Ativo).toUpperCase() !== 'FALSE'
  );

  if (!material) {
    throw new Error('Material não encontrado ou inativo.');
  }

  return {
    aba: aba,
    dados: material
  };

}


function obterEmprestimo_(id) {

  const aba = obterAba_(CONFIG.ABAS.EMPRESTIMOS);

  const registros = obterRegistros_(aba);

  const emprestimo = registros.find(
    e => String(e.ID) === String(id)
  );

  if (!emprestimo) {
    throw new Error('Empréstimo não encontrado.');
  }

  return {
    aba: aba,
    dados: emprestimo
  };

}


function registrarHistorico_(dados) {

  const aba = obterAba_(CONFIG.ABAS.MOVIMENTACOES);

  adicionarRegistro_(aba, {
    ID: gerarID_(),
    Codigo: dados.codigo,
    Material: dados.material,
    Tipo: dados.tipo,
    Quantidade: dados.quantidade,
    Responsavel: dados.responsavel,
    DataHora: agora_(),
    Observacao: dados.observacao || '',
    Sala: dados.sala || '',
    Bloco: dados.bloco || '',
    Matricula: dados.matricula || '',
    EmprestimoID: dados.emprestimoID || ''
  });

}


/* =============================================================
   7. GERAÇÃO AUTOMÁTICA DE CÓDIGO
============================================================= */

function gerarCodigoBarras() {

  const materiais = listarMateriais(true);

  let maior = 0;

  materiais.forEach(m => {

    const resultado = String(m.codigo).match(/^SENAI-(\d+)$/);

    if (resultado) {
      maior = Math.max(maior, Number(resultado[1]));
    }

  });

  return 'SENAI-' + String(maior + 1).padStart(6, '0');

}


/* =============================================================
   8. CADASTRAR MATERIAL
============================================================= */

function cadastrarMaterial_(dados) {

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    const nome = texto_(dados.nome);
    const unidade = texto_(dados.unidade);

    if (!nome || !unidade) {
      throw new Error('Preencha o nome e a unidade.');
    }

    const quantidade = numeroValido_(dados.quantidade, 0);
    const minimo = numeroValido_(dados.minimo, 0);

    const codigo = texto_(dados.codigo) || gerarCodigoBarras();

    const aba = obterAba_(CONFIG.ABAS.MATERIAIS);

    const registros = obterRegistros_(aba);

    if (registros.some(m => String(m.Codigo) === codigo)) {
      throw new Error('Código de barras já cadastrado.');
    }

    const id = gerarID_();
    const data = agora_();

    adicionarRegistro_(aba, {

      ID: id,
      Codigo: codigo,
      Nome: nome,
      Categoria: texto_(dados.categoria),
      Unidade: unidade,
      Quantidade: quantidade,
      Minimo: minimo,
      Localizacao: texto_(dados.localizacao),
      Sala: texto_(dados.sala),
      Bloco: texto_(dados.bloco),
      Ativo: true,
      CriadoEm: data,
      AtualizadoEm: data

    });

    return {
      sucesso: true,
      mensagem: 'Material cadastrado com sucesso!',
      id: id,
      codigo: codigo
    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   9. LISTAR MATERIAIS
============================================================= */

function listarMateriais(incluirInativos) {

  const aba = obterAba_(CONFIG.ABAS.MATERIAIS);

  const registros = obterRegistros_(aba);

  return registros
    .filter(m => incluirInativos ||
      String(m.Ativo).toUpperCase() !== 'FALSE'
    )
    .map(m => ({

      id: texto_(m.ID),
      codigo: texto_(m.Codigo),
      nome: texto_(m.Nome),
      categoria: texto_(m.Categoria),
      unidade: texto_(m.Unidade),

      quantidade: Number(m.Quantidade) || 0,
      minimo: Number(m.Minimo) || 0,

      localizacao: texto_(m.Localizacao),
      sala: texto_(m.Sala),
      bloco: texto_(m.Bloco),

      ativo: String(m.Ativo).toUpperCase() !== 'FALSE',

      criadoEm: formatarData_(m.CriadoEm),
      atualizadoEm: formatarData_(m.AtualizadoEm)

    }));

}


/* =============================================================
   10. CONSULTAR MATERIAL POR CÓDIGO
============================================================= */

function buscarMaterialPorCodigo(codigo) {

  codigo = texto_(codigo);

  if (!codigo) {
    throw new Error('Informe o código do material.');
  }

  const material = listarMateriais().find(
    m => m.codigo === codigo
  );

  if (!material) {
    return {
      encontrado: false,
      mensagem: 'Material não encontrado.'
    };
  }

  return {
    encontrado: true,
    ...material
  };

}


/* =============================================================
   10.1 IDENTIFICAR PRODUTO PELO CÓDIGO DE BARRAS
   Consulta bases públicas externas. A cobertura depende do cadastro
   existente em cada base; se não houver resultado, o usuário informa
   o nome manualmente.
============================================================= */
function identificarProdutoPorCodigo(codigo) {
  codigo = String(codigo || '').replace(/\s+/g, '').trim();
  if (!codigo) return { encontrado: false, mensagem: 'Código vazio.' };

  // Evita consultas repetidas e respeita limites das APIs públicas.
  var cache = CacheService.getScriptCache();
  var chave = 'produto_barcode_' + codigo;
  var salvo = cache.get(chave);
  if (salvo) {
    try { return JSON.parse(salvo); } catch (e) {}
  }

  var resultado = null;

  // Base ampla de UPC/EAN/GTIN (limite gratuito publicado: 100 req/dia).
  try {
    var url = 'https://api.upcitemdb.com/prod/trial/lookup?upc=' + encodeURIComponent(codigo);
    var resp = UrlFetchApp.fetch(url, {
      method: 'get', muteHttpExceptions: true,
      headers: { 'Accept': 'application/json', 'User-Agent': 'SENAI-Controle-Estoque/1.0' }
    });
    if (resp.getResponseCode() === 200) {
      var json = JSON.parse(resp.getContentText());
      if (json.items && json.items.length) {
        var item = json.items[0];
        var nome = String(item.title || '').trim();
        if (nome) resultado = {
          encontrado: true, nome: nome,
          categoria: String(item.category || '').split('>')[0].trim(),
          marca: String(item.brand || '').trim(),
          origem: 'UPCitemdb'
        };
      }
    }
  } catch (e) { Logger.log('Falha UPCitemdb: ' + e); }

  // Bases abertas complementares: alimentos e produtos não alimentares.
  var bases = [
    'https://world.openfoodfacts.org/api/v2/product/' + encodeURIComponent(codigo) + '.json?fields=product_name,product_name_pt,brands,categories',
    'https://world.openproductsfacts.org/api/v2/product/' + encodeURIComponent(codigo) + '.json?fields=product_name,product_name_pt,brands,categories'
  ];
  for (var i = 0; !resultado && i < bases.length; i++) {
    try {
      var r = UrlFetchApp.fetch(bases[i], {
        method: 'get', muteHttpExceptions: true,
        headers: { 'User-Agent': 'SENAI-Controle-Estoque/1.0 (Google Apps Script)' }
      });
      if (r.getResponseCode() === 200) {
        var j = JSON.parse(r.getContentText());
        if (j && j.status === 1 && j.product) {
          var pr = j.product;
          var nm = String(pr.product_name_pt || pr.product_name || '').trim();
          if (nm) resultado = {
            encontrado: true, nome: nm,
            categoria: String(pr.categories || '').split(',')[0].trim(),
            marca: String(pr.brands || '').split(',')[0].trim(),
            origem: i === 0 ? 'Open Food Facts' : 'Open Products Facts'
          };
        }
      }
    } catch (e) { Logger.log('Falha base aberta: ' + e); }
  }

  if (!resultado) resultado = {
    encontrado: false, mensagem: 'Não encontramos esse código nas bases consultadas. Informe o nome manualmente.'
  };
  // Cache por 6 horas; não guarda erro temporário de API por muito tempo.
  cache.put(chave, JSON.stringify(resultado), resultado.encontrado ? 21600 : 900);
  return resultado;
}


/* =============================================================
   11. PESQUISAR MATERIAIS
============================================================= */

function pesquisarMateriais(termo) {

  termo = texto_(termo).toLowerCase();

  const materiais = listarMateriais();

  if (!termo) return materiais;

  return materiais.filter(m => {

    return [
      m.codigo,
      m.nome,
      m.categoria,
      m.sala,
      m.bloco,
      m.localizacao
    ].some(valor =>
      String(valor).toLowerCase().includes(termo)
    );

  });

}


/* =============================================================
   12. EDITAR MATERIAL
============================================================= */

function atualizarMaterial_(dados) {

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    const id = texto_(dados.id);

    if (!id) throw new Error('ID do material não informado.');

    const aba = obterAba_(CONFIG.ABAS.MATERIAIS);

    const registro = obterRegistros_(aba).find(
      m => String(m.ID) === id
    );

    if (!registro) {
      throw new Error('Material não encontrado.');
    }

    const nome = texto_(dados.nome);
    const unidade = texto_(dados.unidade);

    if (!nome || !unidade) {
      throw new Error('Nome e unidade são obrigatórios.');
    }

    const codigo = texto_(dados.codigo);

    if (!codigo) {
      throw new Error('Código de barras obrigatório.');
    }

    const duplicado = obterRegistros_(aba).some(m =>
      String(m.Codigo) === codigo &&
      String(m.ID) !== id
    );

    if (duplicado) {
      throw new Error('Este código já pertence a outro material.');
    }

    atualizarRegistro_(aba, registro._linha, {

      Codigo: codigo,
      Nome: nome,
      Categoria: texto_(dados.categoria),
      Unidade: unidade,
      Minimo: numeroValido_(dados.minimo, 0),
      Localizacao: texto_(dados.localizacao),
      Sala: texto_(dados.sala),
      Bloco: texto_(dados.bloco),
      AtualizadoEm: agora_()

    });

    return {
      sucesso: true,
      mensagem: 'Material atualizado com sucesso!'
    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   13. EXCLUIR MATERIAL
   Exclusão lógica para preservar o histórico.
============================================================= */

function excluirMaterial_(id) {

  const identificador = texto_(id);
  if (!identificador) {
    throw new Error('Não foi recebido o ID do material. Atualize a página e tente novamente.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    const aba = obterAba_(CONFIG.ABAS.MATERIAIS);
    const registros = obterRegistros_(aba);

    const registro = registros.find(m =>
      texto_(m.ID) === identificador
    );

    if (!registro) {
      throw new Error('Material não encontrado. Atualize a lista e tente novamente.');
    }

    // Se já estiver inativo, retorna uma resposta clara sem alterar o histórico.
    if (String(registro.Ativo).toUpperCase() === 'FALSE') {
      return {
        sucesso: true,
        mensagem: 'Este material já estava excluído da lista.'
      };
    }

    // Não permite desativar material que ainda tenha empréstimo pendente.
    const emprestimos = obterRegistros_(
      obterAba_(CONFIG.ABAS.EMPRESTIMOS)
    );

    const codigoMaterial = texto_(registro.Codigo);
    const possuiPendente = emprestimos.some(e =>
      texto_(e.Codigo) === codigoMaterial &&
      texto_(e.Status).toUpperCase() === 'PENDENTE'
    );

    if (possuiPendente) {
      throw new Error(
        'Não é possível excluir este material porque existem empréstimos pendentes. Registre a devolução primeiro.'
      );
    }

    // Exclusão lógica: preserva movimentações e empréstimos antigos.
    atualizarRegistro_(aba, registro._linha, {
      Ativo: false,
      AtualizadoEm: agora_()
    });

    SpreadsheetApp.flush();

    // Confirma que a alteração foi realmente gravada na planilha.
    const registroAtualizado = obterRegistros_(aba).find(m =>
      texto_(m.ID) === identificador
    );

    if (!registroAtualizado || String(registroAtualizado.Ativo).toUpperCase() !== 'FALSE') {
      throw new Error('O Google Sheets não confirmou a exclusão. Verifique as permissões da planilha e tente novamente.');
    }

    return {
      sucesso: true,
      id: identificador,
      mensagem: 'Material excluído da lista com sucesso. O histórico foi preservado.'
    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   14. REGISTRAR ENTRADA DE MATERIAL
============================================================= */

function registrarEntrada(dados) {

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    dados = dados || {};
    const codigo = texto_(dados.codigo);
    const nomeInformado = texto_(dados.nome);
    const quantidade = numeroValido_(dados.quantidade, 1);

    const responsavel = texto_(dados.responsavel);
    const matricula = texto_(dados.matricula);

    if (!codigo) {
      throw new Error('Informe ou leia o código de barras.');
    }

    if (!nomeInformado) {
      throw new Error('Informe o nome do objeto/material.');
    }

    if (!responsavel || !matricula) {
      throw new Error('Informe o responsável e a matrícula.');
    }

    const aba = obterAba_(CONFIG.ABAS.MATERIAIS);
    let encontrado = null;

    try {
      encontrado = localizarMaterial_(codigo);
    } catch (e) {
      // Código ainda não cadastrado: a entrada cria o material usando o nome informado.
      encontrado = null;
    }

    let material;
    let estoqueAtual;
    let novoEstoque;

    if (encontrado) {
      material = encontrado.dados;
      estoqueAtual = Number(material.Quantidade) || 0;
      novoEstoque = estoqueAtual + quantidade;

      atualizarRegistro_(aba, material._linha, {
        Quantidade: novoEstoque,
        AtualizadoEm: agora_()
      });

      // Mantém o nome já cadastrado para preservar o histórico e a identificação do item.
      material.Nome = material.Nome || nomeInformado;

    } else {
      const data = agora_();
      material = {
        ID: gerarID_(),
        Codigo: codigo,
        Nome: nomeInformado,
        Categoria: '',
        Unidade: 'UN',
        Quantidade: quantidade,
        Minimo: 0,
        Localizacao: '',
        Sala: texto_(dados.sala),
        Bloco: texto_(dados.bloco),
        Ativo: true,
        CriadoEm: data,
        AtualizadoEm: data
      };

      adicionarRegistro_(aba, material);
      estoqueAtual = 0;
      novoEstoque = quantidade;
      material.Nome = nomeInformado;
    }

    registrarHistorico_({

      codigo: codigo,
      material: material.Nome,
      tipo: 'ENTRADA',
      quantidade: quantidade,
      responsavel: responsavel,
      matricula: matricula,
      sala: texto_(dados.sala) || texto_(material.Sala),
      bloco: texto_(dados.bloco) || texto_(material.Bloco),
      observacao: texto_(dados.observacao)

    });

    return {
      sucesso: true,
      mensagem: 'Entrada registrada!',
      estoqueAnterior: estoqueAtual,
      estoqueAtual: novoEstoque
    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   15. REGISTRAR RETIRADA E CRIAR EMPRÉSTIMO
============================================================= */

function registrarSaida(dados) {

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    const codigo = texto_(dados.codigo);
    const quantidade = numeroValido_(dados.quantidade, 1);

    const responsavel = texto_(dados.responsavel);
    const matricula = texto_(dados.matricula);
    const sala = texto_(dados.sala);
    const bloco = texto_(dados.bloco);

    if (!responsavel || !matricula || !sala || !bloco) {
      throw new Error(
        'Preencha responsável, matrícula, sala e bloco.'
      );
    }

    const encontrado = localizarMaterial_(codigo);

    const material = encontrado.dados;
    const aba = encontrado.aba;

    const estoqueAtual = Number(material.Quantidade) || 0;

    if (quantidade > estoqueAtual) {
      throw new Error(
        'Estoque insuficiente. Disponível: ' + estoqueAtual
      );
    }

    const novoEstoque = estoqueAtual - quantidade;

    const idEmprestimo = gerarID_();

    const data = agora_();

    // Atualiza o estoque.

    atualizarRegistro_(aba, material._linha, {

      Quantidade: novoEstoque,
      AtualizadoEm: data

    });

    // Cria o empréstimo pendente.

    const abaEmprestimos = obterAba_(
      CONFIG.ABAS.EMPRESTIMOS
    );

    adicionarRegistro_(abaEmprestimos, {

      ID: idEmprestimo,
      Codigo: codigo,
      Material: material.Nome,
      QuantidadeRetirada: quantidade,
      QuantidadeDevolvida: 0,
      Responsavel: responsavel,
      Matricula: matricula,
      Sala: sala,
      Bloco: bloco,
      RetiradaEm: data,
      Status: 'PENDENTE',
      Observacao: texto_(dados.observacao)

    });

    // Histórico.

    registrarHistorico_({

      codigo: codigo,
      material: material.Nome,
      tipo: 'SAIDA',
      quantidade: quantidade,
      responsavel: responsavel,
      matricula: matricula,
      sala: sala,
      bloco: bloco,
      observacao: texto_(dados.observacao),
      emprestimoID: idEmprestimo

    });

    return {

      sucesso: true,
      mensagem: 'Retirada registrada com sucesso!',

      emprestimoID: idEmprestimo,

      estoqueAnterior: estoqueAtual,
      estoqueAtual: novoEstoque

    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   16. LISTAR EMPRÉSTIMOS
============================================================= */

function listarEmprestimos(filtro) {

  const aba = obterAba_(CONFIG.ABAS.EMPRESTIMOS);

  const registros = obterRegistros_(aba);

  filtro = texto_(filtro).toUpperCase();

  return registros
    .filter(e => !filtro || String(e.Status) === filtro)
    .map(e => ({

      id: texto_(e.ID),
      codigo: texto_(e.Codigo),
      material: texto_(e.Material),

      quantidadeRetirada: Number(e.QuantidadeRetirada) || 0,
      quantidadeDevolvida: Number(e.QuantidadeDevolvida) || 0,

      quantidadePendente:
        (Number(e.QuantidadeRetirada) || 0) -
        (Number(e.QuantidadeDevolvida) || 0),

      responsavel: texto_(e.Responsavel),
      matricula: texto_(e.Matricula),

      sala: texto_(e.Sala),
      bloco: texto_(e.Bloco),

      retiradaEm: formatarData_(e.RetiradaEm),

      status: texto_(e.Status),
      observacao: texto_(e.Observacao)

    }))
    .reverse();

}


/* =============================================================
   17. BUSCAR EMPRÉSTIMO
============================================================= */

function buscarEmprestimo(id) {

  const resultado = listarEmprestimos().find(
    e => e.id === String(id)
  );

  if (!resultado) {
    throw new Error('Empréstimo não encontrado.');
  }

  return resultado;

}


/* =============================================================
   18. REGISTRAR DEVOLUÇÃO
   Permite devolução parcial ou total.
============================================================= */

function registrarDevolucao(dados) {

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {

    const id = texto_(dados.emprestimoID);
    const quantidade = numeroValido_(dados.quantidade, 1);

    const responsavel = texto_(dados.responsavel);
    const matricula = texto_(dados.matricula);

    if (!id || !responsavel || !matricula) {
      throw new Error(
        'Informe o empréstimo, o responsável pela devolução e a matrícula.'
      );
    }

    const encontrado = obterEmprestimo_(id);

    const emprestimo = encontrado.dados;

    if (emprestimo.Status !== 'PENDENTE') {
      throw new Error('Este empréstimo já foi finalizado.');
    }

    const retirada = Number(emprestimo.QuantidadeRetirada) || 0;
    const devolvida = Number(emprestimo.QuantidadeDevolvida) || 0;

    const pendente = retirada - devolvida;

    if (quantidade > pendente) {
      throw new Error(
        'Quantidade maior que a pendente. Falta devolver: ' + pendente
      );
    }

    const materialEncontrado = localizarMaterial_(
      emprestimo.Codigo
    );

    const material = materialEncontrado.dados;

    const estoqueAtual = Number(material.Quantidade) || 0;
    const novoEstoque = estoqueAtual + quantidade;

    const totalDevolvido = devolvida + quantidade;

    const status = totalDevolvido >= retirada
      ? 'DEVOLVIDO'
      : 'PENDENTE';

    // Atualiza estoque.

    atualizarRegistro_(
      materialEncontrado.aba,
      material._linha,
      {
        Quantidade: novoEstoque,
        AtualizadoEm: agora_()
      }
    );

    // Atualiza empréstimo.

    atualizarRegistro_(
      encontrado.aba,
      emprestimo._linha,
      {
        QuantidadeDevolvida: totalDevolvido,
        Status: status
      }
    );

    // Registra histórico.

    registrarHistorico_({

      codigo: emprestimo.Codigo,
      material: emprestimo.Material,
      tipo: 'DEVOLUCAO',
      quantidade: quantidade,
      responsavel: responsavel,
      matricula: matricula,
      sala: texto_(dados.sala) || texto_(emprestimo.Sala),
      bloco: texto_(dados.bloco) || texto_(emprestimo.Bloco),

      observacao:
        texto_(dados.observacao) +
        ' | Empréstimo: ' + id,

      emprestimoID: id

    });

    return {

      sucesso: true,
      mensagem: status === 'DEVOLVIDO'
        ? 'Devolução completa! Empréstimo finalizado.'
        : 'Devolução parcial registrada!',

      quantidadePendente: retirada - totalDevolvido,
      estoqueAtual: novoEstoque,
      status: status

    };

  } finally {
    lock.releaseLock();
  }

}


/* =============================================================
   19. HISTÓRICO COMPLETO
============================================================= */

function listarMovimentacoes(filtros) {

  const aba = obterAba_(CONFIG.ABAS.MOVIMENTACOES);

  let registros = obterRegistros_(aba);

  filtros = filtros || {};

  const termo = texto_(filtros.termo).toLowerCase();
  const tipo = texto_(filtros.tipo).toUpperCase();
  const matricula = texto_(filtros.matricula).toLowerCase();

  registros = registros.filter(m => {

    const correspondeTermo = !termo || [

      m.Material,
      m.Codigo,
      m.Responsavel,
      m.Matricula

    ].some(v => String(v).toLowerCase().includes(termo));

    const correspondeTipo =
      !tipo || String(m.Tipo).toUpperCase() === tipo;

    const correspondeMatricula =
      !matricula ||
      String(m.Matricula).toLowerCase().includes(matricula);

    let correspondeData = true;

    if (filtros.dataInicial && m.DataHora instanceof Date) {

      const inicio = new Date(filtros.dataInicial + 'T00:00:00');

      correspondeData = m.DataHora >= inicio;

    }

    if (filtros.dataFinal && m.DataHora instanceof Date) {

      const fim = new Date(filtros.dataFinal + 'T23:59:59');

      correspondeData = correspondeData && m.DataHora <= fim;

    }

    return correspondeTermo &&
      correspondeTipo &&
      correspondeMatricula &&
      correspondeData;

  });

  return registros
    .sort((a, b) => {
      const da = a.DataHora instanceof Date ? a.DataHora.getTime() : 0;
      const db = b.DataHora instanceof Date ? b.DataHora.getTime() : 0;
      return db - da;
    })
    .slice(0, 500)
    .map(m => ({

      id: texto_(m.ID),
      codigo: texto_(m.Codigo),
      material: texto_(m.Material),
      tipo: texto_(m.Tipo),

      quantidade: Number(m.Quantidade) || 0,

      responsavel: texto_(m.Responsavel),
      matricula: texto_(m.Matricula),

      data: formatarData_(m.DataHora),

      sala: texto_(m.Sala),
      bloco: texto_(m.Bloco),

      observacao: texto_(m.Observacao),

      emprestimoID: texto_(m.EmprestimoID)

    }));

}


/* =============================================================
   20. DASHBOARD
============================================================= */

function obterDadosDashboard() {

  const materiais = listarMateriais();

  const movimentacoes = listarMovimentacoes();

  const emprestimos = listarEmprestimos();

  const quantidadeTotal = materiais.reduce(
    (total, m) => total + m.quantidade,
    0
  );

  const estoqueBaixo = materiais.filter(
    m => m.quantidade <= m.minimo
  );

  const emprestimosPendentes = emprestimos.filter(
    e => e.status === 'PENDENTE'
  );

  const totalEmprestado = emprestimosPendentes.reduce(
    (total, e) => total + e.quantidadePendente,
    0
  );

  const entradas = movimentacoes.filter(
    m => m.tipo === 'ENTRADA'
  ).length;

  const saidas = movimentacoes.filter(
    m => m.tipo === 'SAIDA'
  ).length;

  const devolucoes = movimentacoes.filter(
    m => m.tipo === 'DEVOLUCAO'
  ).length;

  return {

    indicadores: {

      totalMateriais: materiais.length,

      totalUnidades: quantidadeTotal,

      estoqueBaixo: estoqueBaixo.length,

      emprestimosPendentes: emprestimosPendentes.length,

      unidadesEmprestadas: totalEmprestado,

      totalMovimentacoes: movimentacoes.length,

      entradas: entradas,
      saidas: saidas,
      devolucoes: devolucoes

    },

    materiais: materiais,

    estoqueBaixo: estoqueBaixo,

    movimentacoes: movimentacoes.slice(0, 20),

    emprestimosPendentes: emprestimosPendentes.slice(0, 30)

  };

}


/* =============================================================
   21. FUNÇÕES DE COMPATIBILIDADE
============================================================= */

function testarConexao() {

  const banco = obterBanco_();

  // Confirma que as três abas esperadas estão acessíveis.
  const abas = [
    CONFIG.ABAS.MATERIAIS,
    CONFIG.ABAS.MOVIMENTACOES,
    CONFIG.ABAS.EMPRESTIMOS
  ];
  const faltantes = abas.filter(nome => !banco.getSheetByName(nome));

  if (faltantes.length) {
    throw new Error('Abas ausentes no banco: ' + faltantes.join(', ') + '. Execute inicializarBanco.');
  }

  return {
    sucesso: true,
    mensagem: 'Conexão com o banco estabelecida!',
    nome: banco.getName(),
    url: banco.getUrl(),
    abas: abas
  };

}


function obterDadosIniciais() {

  return obterDadosDashboard();

}


function obterDadosEtiqueta(codigo) {

  return buscarMaterialPorCodigo(codigo);

}


/*
 * Função de compatibilidade:
 * Entrada e saída podem utilizar esta função.
 * Devolução deve utilizar registrarDevolucao(),
 * pois precisa identificar o empréstimo original.
 */

function registrarMovimentacao(dados) {

  const tipo = texto_(dados.tipo).toUpperCase();

  if (tipo === 'ENTRADA') {
    return registrarEntrada(dados);
  }

  if (tipo === 'SAIDA' || tipo === 'RETIRADA') {
    return registrarSaida(dados);
  }

  if (tipo === 'DEVOLUCAO') {
    throw new Error(
      'Para devolver um material, informe o ID do empréstimo e utilize registrarDevolucao().'
    );
  }

  throw new Error('Tipo de movimentação inválido.');

}


/* =============================================================
   22. PONTOS DE ENTRADA PÚBLICOS PARA O INDEX.HTML
   Mantém os nomes chamados pelo google.script.run.
============================================================= */

function cadastrarMaterial(token, dados) {
  return executarAdmin(token, 'cadastrarMaterial', [dados]);
}

function atualizarMaterial(token, dados) {
  return executarAdmin(token, 'atualizarMaterial', [dados]);
}

function excluirMaterial(token, id) {
  return executarAdmin(token, 'excluirMaterial', [id]);
}


/* =============================================================
   23. INFORMAÇÕES DO SISTEMA
============================================================= */

function obterInformacoesSistema() {

  const banco = obterBanco_();

  return {

    nome: 'SENAI - Controle de Estoque',

    versao: '2.0',

    banco: banco.getName(),

    urlBanco: banco.getUrl(),

    fusoHorario: Session.getScriptTimeZone(),

    status: 'ONLINE'

  };

}


/* =============================================================
   24. CARGA INICIAL DO ESTOQUE SENAI
   Execute manualmente UMA vez: cadastrarEstoqueInicialSENAI()
   A função não duplica materiais já cadastrados.
============================================================= */

function cadastrarEstoqueInicialSENAI() {
  // Garante que as abas existam no mesmo banco usado pelo site.
  inicializarBanco();

  const aba = obterAba_(CONFIG.ABAS.MATERIAIS);
  const existentes = obterRegistros_(aba);
  const codigosExistentes = new Set(existentes.map(m => texto_(m.Codigo)));
  const nomesExistentes = new Set(
    existentes.map(m => texto_(m.Nome).toLowerCase())
  );

  const materiaisGerais = [
    { nome: 'Monitor', quantidade: 22 },
    { nome: 'Cadeira', quantidade: 28 },
    { nome: 'Mouse', quantidade: 22 },
    { nome: 'Teclado', quantidade: 22 },
    { nome: 'CPU', quantidade: 22 }
  ];

  const notebooks = [
    { modelo: 'HP PROBOOK', codigos: [
      '142439', '142429', '142444', '142432', '142420',
      '142421', '142418', '142448', '142427', '142428',
      '142445', '142419', '142438', '142447', '142437',
      '142426', '142446', '142436', '142450'
    ]},
    { modelo: 'DELL', codigos: [
      '166487', '16483', '166406', '166467', '166490',
      '166479', '166485', '166403', '165484', '166404',
      '166181', '166399', '166283', '166484', '166401',
      '166494', '166478', '166405', '166282', '166400',
      '166466', '166407', '166402', '166193', '166286'
    ]}
  ];

  let cadastrados = 0;
  let ignorados = 0;
  const data = agora_();

  // Materiais gerais: preserva qualquer cadastro existente com o mesmo nome.
  materiaisGerais.forEach(item => {
    if (nomesExistentes.has(item.nome.toLowerCase())) {
      ignorados++;
      return;
    }

    const codigo = gerarCodigoBarras();
    adicionarRegistro_(aba, {
      ID: gerarID_(),
      Codigo: codigo,
      Nome: item.nome,
      Categoria: 'Material de informática',
      Unidade: 'UN',
      Quantidade: item.quantidade,
      Minimo: 0,
      Localizacao: 'Administrativo',
      Sala: '',
      Bloco: '',
      Ativo: true,
      CriadoEm: data,
      AtualizadoEm: data
    });

    codigosExistentes.add(codigo);
    nomesExistentes.add(item.nome.toLowerCase());
    cadastrados++;
  });

  // Notebooks: um registro por código de barras, quantidade unitária.
  notebooks.forEach(grupo => {
    grupo.codigos.forEach(codigo => {
      if (codigosExistentes.has(codigo)) {
        ignorados++;
        return;
      }

      adicionarRegistro_(aba, {
        ID: gerarID_(),
        Codigo: codigo,
        Nome: 'Notebook ' + grupo.modelo,
        Categoria: 'Notebook',
        Unidade: 'UN',
        Quantidade: 1,
        Minimo: 0,
        Localizacao: 'Administrativo',
        Sala: '',
        Bloco: '',
        Ativo: true,
        CriadoEm: data,
        AtualizadoEm: data
      });

      codigosExistentes.add(codigo);
      cadastrados++;
    });
  });

  SpreadsheetApp.flush();

  return {
    sucesso: true,
    cadastrados: cadastrados,
    ignorados: ignorados,
    totalCodigosNotebook: 44,
    mensagem: 'Carga inicial concluída. Atualize o site para visualizar os materiais.'
  };
}
/***************************************************************
 * SENAI - AUTENTICAÇÃO DE ADMINISTRADOR POR SENHA
 * Configure somente ADMIN_SENHA em:
 * Apps Script > Configurações do projeto > Propriedades do script.
 * Não coloque a senha diretamente no código.
 ***************************************************************/

const ADMIN_SESSAO_SEGUNDOS_ = 6 * 60 * 60; // 6 horas
const ADMIN_FUNCOES_ = ['cadastrarMaterial', 'atualizarMaterial', 'excluirMaterial'];

function loginAdmin(senha) {
  const senhaAutorizada = String(
    PropertiesService.getScriptProperties().getProperty('ADMIN_SENHA') || ''
  );

  if (!senhaAutorizada) {
    throw new Error('A senha do administrador ainda não foi configurada. Cadastre ADMIN_SENHA nas propriedades do projeto.');
  }

  Utilities.sleep(600);
  if (String(senha || '') !== senhaAutorizada) {
    throw new Error('Senha de administrador incorreta.');
  }

  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('adm_' + token, '1', ADMIN_SESSAO_SEGUNDOS_);
  return { sucesso: true, token: token, duracaoSegundos: ADMIN_SESSAO_SEGUNDOS_ };
}

function logoutAdmin(token) {
  if (token) CacheService.getScriptCache().remove('adm_' + String(token));
  return { sucesso: true };
}

function validarAdmin_(token) {
  const sessaoValida = token && CacheService.getScriptCache().get('adm_' + String(token));
  const senhaConfigurada = PropertiesService.getScriptProperties().getProperty('ADMIN_SENHA');
  if (!sessaoValida || !senhaConfigurada) {
    throw new Error('Acesso restrito ao administrador. Entre novamente.');
  }
  return true;
}

function executarAdmin(token, nome, args) {
  validarAdmin_(token);
  if (ADMIN_FUNCOES_.indexOf(nome) < 0) throw new Error('Operação administrativa não permitida.');

  const funcoes = {
    cadastrarMaterial: cadastrarMaterial_,
    atualizarMaterial: atualizarMaterial_,
    excluirMaterial: excluirMaterial_
  };
  return funcoes[nome].apply(null, args || []);
}


/* =============================================================
   COMUNICAÇÃO DO LEITOR DE CÓDIGO DE BARRAS
============================================================= */
function publicarLeitura(nonce, codigo) {
  nonce = String(nonce || '').trim();
  codigo = String(codigo || '').trim();
  if (!/^[a-zA-Z0-9_-]{8,160}$/.test(nonce)) {
    throw new Error('Sessão do leitor inválida. Feche e abra o leitor novamente.');
  }
  if (!codigo || codigo.length > 100) {
    throw new Error('Código de barras inválido.');
  }
  CacheService.getScriptCache().put('scan_' + nonce, codigo, 180);
  return { sucesso: true };
}

function obterLeitura(nonce) {
  nonce = String(nonce || '').trim();
  if (!/^[a-zA-Z0-9_-]{8,160}$/.test(nonce)) return '';
  const cache = CacheService.getScriptCache();
  const chave = 'scan_' + nonce;
  const codigo = cache.get(chave) || '';
  if (codigo) cache.remove(chave);
  return codigo;
}
