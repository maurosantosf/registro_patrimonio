// =================================================================
// APP DE REGISTRO DE PATRIMÔNIO
// Backend principal - Google Apps Script
// =================================================================

// ---- CONFIGURAÇÕES GLOBAIS ----
var DRIVE_FOLDER_NAME = 'Fotos_Patrimonio'; // Nome da pasta no Google Drive

// Nomes das abas
var ABA_ESTOQUE   = 'ESTOQUE_BASE';
var ABA_MOVIMENT  = 'MOVIMENTACOES';
var ABA_INVENTARIO = 'INVENTARIO_AJUSTES';
var ABA_CONFIG    = 'CONFIGURACOES';

// =================================================================
// PONTO DE ENTRADA DO WEB APP
// =================================================================
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Registro de Patrimônio')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Util: inclui outros arquivos HTML dentro do Index.html
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =================================================================
// SETUP INICIAL DAS PLANILHAS E GERENCIAMENTO
// =================================================================
function getSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  
  // Se já temos o ID salvo, retornamos a planilha
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      // Falhou em abrir (planilha pode ter sido apagada). Vamos recriar abaixo.
      props.deleteProperty('SPREADSHEET_ID');
    }
  }

  // Se não tem ID, criamos a planilha automaticamente
  var ss = SpreadsheetApp.create('Patrimônio - Base de Dados');
  id = ss.getId();
  props.setProperty('SPREADSHEET_ID', id);
  Logger.log('Nova planilha criada automaticamente. ID: ' + id);

  // -- Configura as abas --
  var sheetsConfig = [
    {
      name: ABA_ESTOQUE,
      headers: ['ID_Patrimonio', 'Descricao', 'Empresa_Dona', 'Saldo_Atual', 'Estado_Conservacao', 'URL_Foto', 'Categoria', 'Data_Cadastro', 'Observacao']
    },
    {
      name: ABA_MOVIMENT,
      headers: ['ID_Movimentacao', 'ID_Patrimonio', 'Descricao_Item', 'Data', 'Empresa', 'Tipo_Movimento', 'Quantidade', 'Motivo', 'Operador', 'Observacao']
    },
    {
      name: ABA_INVENTARIO,
      headers: ['ID_Ajuste', 'Data', 'ID_Patrimonio', 'Descricao_Item', 'Qtde_Sistema', 'Qtde_Fisico_Contado', 'Divergencia', 'Acao_Tomada', 'Operador']
    },
    {
      name: ABA_CONFIG,
      headers: ['Tipo', 'Valor', 'Ativo']
    }
  ];

  sheetsConfig.forEach(function(cfg) {
    var sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
    }
    // Escreve cabeçalhos apenas se a aba estiver vazia
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(cfg.headers);
      // Estiliza o cabeçalho
      sheet.getRange(1, 1, 1, cfg.headers.length)
        .setBackground('#1a1a2e')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  });

  // Popula configurações padrão se a aba de config estiver vazia
  var configSheet = ss.getSheetByName(ABA_CONFIG);
  if (configSheet.getLastRow() <= 1) {
    var configPadrao = [
      ['EMPRESA', 'Minha Empresa (Próprio)', 'TRUE'],
      ['EMPRESA', 'Cliente A', 'TRUE'],
      ['EMPRESA', 'Cliente B', 'TRUE'],
      ['EMPRESA', 'Fornecedor Z', 'TRUE'],
      ['MOTIVO', 'Uso Interno', 'TRUE'],
      ['MOTIVO', 'Empréstimo', 'TRUE'],
      ['MOTIVO', 'Devolução', 'TRUE'],
      ['MOTIVO', 'Quebra / Avaria', 'TRUE'],
      ['MOTIVO', 'Perda', 'TRUE'],
      ['MOTIVO', 'Compra', 'TRUE'],
      ['MOTIVO', 'Ajuste de Inventário', 'TRUE'],
      ['ESTADO', 'Novo', 'TRUE'],
      ['ESTADO', 'Bom Estado', 'TRUE'],
      ['ESTADO', 'Desgastado', 'TRUE'],
      ['ESTADO', 'Danificado', 'TRUE'],
      ['CATEGORIA', 'Patrimônio', 'TRUE'],
      ['CATEGORIA', 'Bem de Consumo', 'TRUE'],
      ['CATEGORIA', 'Equipamento', 'TRUE'],
      ['CATEGORIA', 'Palete', 'TRUE'],
      ['CATEGORIA', 'Informática', 'TRUE'],
    ];
    configSheet.getRange(2, 1, configPadrao.length, 3).setValues(configPadrao);
  }

  // Remove a aba padrão original se existir
  var defaultSheet = ss.getSheetByName('Plan1') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Página1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
  
  SpreadsheetApp.flush();
  return ss;
}

function gerarId(prefixo) {
  return prefixo + '_' + new Date().getTime();
}

function getFotosFolder() {
  var folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

// Converte linhas da planilha em array de objetos usando cabeçalho como chaves
function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0];
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    result.push(obj);
  }
  return result;
}

// =================================================================
// CONFIGURAÇÕES (Dropdowns)
// =================================================================
function getConfiguracoes() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(ABA_CONFIG);
    var rows = sheetToObjects(sheet);

    var config = { empresas: [], motivos: [], estados: [], categorias: [] };
    rows.forEach(function(row) {
      if (row['Ativo'] !== 'TRUE' && row['Ativo'] !== true) return;
      switch (row['Tipo']) {
        case 'EMPRESA':   config.empresas.push(row['Valor']); break;
        case 'MOTIVO':    config.motivos.push(row['Valor']); break;
        case 'ESTADO':    config.estados.push(row['Valor']); break;
        case 'CATEGORIA': config.categorias.push(row['Valor']); break;
      }
    });
    return { success: true, data: config };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// =================================================================
// ESTOQUE (ESTOQUE_BASE)
// =================================================================
function getEstoque() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(ABA_ESTOQUE);
    var items = sheetToObjects(sheet);
    // Formatar datas
    items = items.map(function(item) {
      if (item['Data_Cadastro'] instanceof Date) {
        item['Data_Cadastro'] = Utilities.formatDate(item['Data_Cadastro'], 'America/Sao_Paulo', 'dd/MM/yyyy');
      }
      return item;
    });
    return { success: true, data: items };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function registrarItem(payload) {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(ABA_ESTOQUE);

    var id = gerarId('PAT');
    var agora = new Date();
    var dataFormatada = Utilities.formatDate(agora, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');

    var novaLinha = [
      id,
      payload.descricao,
      payload.empresa,
      payload.saldo_inicial || 0,
      payload.estado,
      payload.url_foto || '',
      payload.categoria,
      dataFormatada,
      payload.observacao || ''
    ];

    sheet.appendRow(novaLinha);
    SpreadsheetApp.flush();

    return { success: true, id: id, message: 'Item cadastrado com sucesso!' };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// =================================================================
// MOVIMENTAÇÕES
// =================================================================
function registrarMovimentacao(payload) {
  try {
    var ss = getSpreadsheet();
    var estoqueSheet = ss.getSheetByName(ABA_ESTOQUE);
    var movSheet = ss.getSheetByName(ABA_MOVIMENT);

    // Busca o item no estoque
    var estoqueData = estoqueSheet.getDataRange().getValues();
    var headers = estoqueData[0];
    var idCol = headers.indexOf('ID_Patrimonio');
    var saldoCol = headers.indexOf('Saldo_Atual');
    var descCol = headers.indexOf('Descricao');
    var itemRow = -1;

    for (var i = 1; i < estoqueData.length; i++) {
      if (estoqueData[i][idCol] === payload.id_patrimonio) {
        itemRow = i + 1; // +1 porque planilha é 1-indexada
        break;
      }
    }

    if (itemRow === -1) {
      return { success: false, error: 'Item não encontrado no estoque.' };
    }

    var saldoAtual = parseFloat(estoqueData[itemRow - 1][saldoCol]) || 0;
    var qtde = parseFloat(payload.quantidade) || 0;
    var novoSaldo;

    if (payload.tipo_movimento === 'Entrada') {
      novoSaldo = saldoAtual + qtde;
    } else { // Saída
      if (qtde > saldoAtual) {
        return { success: false, error: 'Quantidade de saída (' + qtde + ') maior que o saldo atual (' + saldoAtual + ').' };
      }
      novoSaldo = saldoAtual - qtde;
    }

    // Atualiza saldo no estoque
    estoqueSheet.getRange(itemRow, saldoCol + 1).setValue(novoSaldo);

    // Registra movimentação
    var id = gerarId('MOV');
    var agora = new Date();
    var dataFormatada = Utilities.formatDate(agora, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
    var descricaoItem = estoqueData[itemRow - 1][descCol];

    movSheet.appendRow([
      id,
      payload.id_patrimonio,
      descricaoItem,
      dataFormatada,
      payload.empresa,
      payload.tipo_movimento,
      qtde,
      payload.motivo,
      payload.operador || 'Sistema',
      payload.observacao || ''
    ]);

    SpreadsheetApp.flush();
    return { success: true, novoSaldo: novoSaldo, message: 'Movimentação registrada! Novo saldo: ' + novoSaldo };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function getMovimentacoes(filtros) {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(ABA_MOVIMENT);
    var items = sheetToObjects(sheet);

    // Aplicar filtros
    if (filtros) {
      if (filtros.empresa) items = items.filter(function(r) { return r['Empresa'] === filtros.empresa; });
      if (filtros.tipo_movimento) items = items.filter(function(r) { return r['Tipo_Movimento'] === filtros.tipo_movimento; });
      if (filtros.motivo) items = items.filter(function(r) { return r['Motivo'] === filtros.motivo; });
      if (filtros.descricao) {
        var desc = filtros.descricao.toLowerCase();
        items = items.filter(function(r) { return r['Descricao_Item'].toLowerCase().indexOf(desc) !== -1; });
      }
    }

    return { success: true, data: items };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// =================================================================
// INVENTÁRIO
// =================================================================
function getEstoqueParaInventario() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(ABA_ESTOQUE);
    var items = sheetToObjects(sheet);
    // Retorna apenas ID, Descrição e Saldo para não revelar tudo no inventário "cego"
    var resumo = items.map(function(item) {
      return { ID_Patrimonio: item['ID_Patrimonio'], Descricao: item['Descricao'], Saldo_Sistema: item['Saldo_Atual'] };
    });
    return { success: true, data: resumo };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function registrarInventario(payload) {
  try {
    var ss = getSpreadsheet();
    var invSheet = ss.getSheetByName(ABA_INVENTARIO);
    var estoqueSheet = ss.getSheetByName(ABA_ESTOQUE);

    var estoqueData = estoqueSheet.getDataRange().getValues();
    var headers = estoqueData[0];
    var idCol = headers.indexOf('ID_Patrimonio');
    var saldoCol = headers.indexOf('Saldo_Atual');
    var descCol = headers.indexOf('Descricao');

    var agora = new Date();
    var dataFormatada = Utilities.formatDate(agora, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');

    payload.itens.forEach(function(inv) {
      var qtdeContada = parseFloat(inv.qtde_contada) || 0;
      var qtdeSistema = 0;
      var descricaoItem = '';
      var itemRow = -1;

      for (var i = 1; i < estoqueData.length; i++) {
        if (estoqueData[i][idCol] === inv.id_patrimonio) {
          qtdeSistema = parseFloat(estoqueData[i][saldoCol]) || 0;
          descricaoItem = estoqueData[i][descCol];
          itemRow = i + 1;
          break;
        }
      }

      var divergencia = qtdeContada - qtdeSistema;
      var acao = 'Sem divergência';
      if (divergencia !== 0) {
        acao = divergencia > 0 ? 'Sobra: ajuste positivo' : 'Falta: ajuste negativo';
        // Atualiza saldo no estoque
        if (itemRow !== -1) {
          estoqueSheet.getRange(itemRow, saldoCol + 1).setValue(qtdeContada);
        }
      }

      invSheet.appendRow([
        gerarId('INV'),
        dataFormatada,
        inv.id_patrimonio,
        descricaoItem,
        qtdeSistema,
        qtdeContada,
        divergencia,
        acao,
        payload.operador || 'Sistema'
      ]);
    });

    SpreadsheetApp.flush();
    return { success: true, message: 'Inventário registrado com sucesso!' };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// =================================================================
// UPLOAD DE FOTO
// =================================================================
function uploadFoto(base64Data, nomeArquivo, mimeType) {
  try {
    var folder = getFotosFolder();
    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, nomeArquivo);
    var file = folder.createFile(blob);
    // Torna o arquivo público para leitura
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var fileId = file.getId();
    var directUrl = 'https://drive.google.com/uc?export=view&id=' + fileId;
    return { success: true, url: directUrl, fileId: fileId };
  } catch (e) {
    return { success: false, error: e.message };
  }
}
