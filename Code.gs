// ============================================================
// Code.gs — Cola este código substituindo tudo que está no Code.gs
// ============================================================

const DADOS_ABA = 'DADOS';
const HIST_ABA  = 'HISTORICO';

// Cria o menu "Frota" na planilha ao abrir
function onOpen() {
  SpreadsheetApp.getActiveSpreadsheet().addMenu('Frota', [
    { name: '1. Criar abas (DADOS + HISTORICO)',    functionName: 'criarAbas' },
    { name: '2. Importar Cavalos',                  functionName: 'migrarCavalo' },
    { name: '3. Importar Carretas + Utilitários',   functionName: 'migrarCarretaUtil' },
    { name: '4. Adicionar novas colunas (upgrade)',  functionName: 'expandirDados' },
    { name: '5. Atualizar com Relatório Frota 2026', functionName: 'atualizarComRelatorio' },
    { name: '--- Diagnóstico ---',                  functionName: 'verificarDados' },
    { name: 'Verificar dados importados',            functionName: 'verificarDados' },
    { name: 'Ver colunas CAVALO',                    functionName: 'verColunasCavalo' },
  ]);
}

// Exibe alerta — funciona tanto pelo menu da planilha quanto pelo editor
function msg(titulo, texto) {
  try {
    SpreadsheetApp.getUi().alert(titulo, texto, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch(e) {
    SpreadsheetApp.getActiveSpreadsheet().toast(texto, titulo, 30);
    Logger.log(titulo + ': ' + texto);
  }
}

// ----- PONTO DE ENTRADA DO WEB APP -----
function doGet(e) {
  const acao  = (e.parameter.action || '').toLowerCase();
  const placa = (e.parameter.placa  || '').trim().toUpperCase();

  if (acao === 'qrcodes') {
    return gerarPaginaQR();
  }

  if (!placa) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:40px;text-align:center">' +
      '<h2 style="color:#555">Use o QR code do veículo para acessar.</h2></div>'
    );
  }

  // Modo debug: ?placa=XXX&debug=1  — mostra o JSON puro sem HTML
  if (e.parameter.debug === '1') {
    const dbg = getVeiculo(placa);
    return HtmlService.createHtmlOutput(
      '<pre style="font-size:13px;padding:16px">' +
      (dbg ? JSON.stringify(dbg, null, 2) : 'null — placa não encontrada: ' + placa) +
      '</pre>'
    );
  }

  const veiculo = getVeiculo(placa);

  if (!veiculo) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:40px;text-align:center">' +
      '<h2 style="color:#c00">Veículo <strong>' + placa + '</strong> não encontrado.</h2></div>'
    );
  }

  const tpl = HtmlService.createTemplateFromFile('index');
  tpl.veiculoJson = JSON.stringify(veiculo);
  tpl.placa       = placa;

  return tpl.evaluate()
    .setTitle('Frota – ' + placa)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ----- LEITURA DO VEÍCULO -----
function getVeiculo(placa) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DADOS_ABA);
  if (!sheet) return null;

  const data    = sheet.getDataRange().getValues();
  const headers = data[0];

  for (let i = 1; i < data.length; i++) {
    if ((data[i][0] || '').toString().trim().toUpperCase() !== placa) continue;
    const obj = {};
    headers.forEach((h, j) => {
      const v = data[i][j];
      obj[h] = (v instanceof Date) ? fmtDate(v) : (v !== null && v !== undefined ? String(v) : '');
    });
    return obj;
  }
  return null;
}

// ----- ATUALIZAÇÃO (chamada do cliente via google.script.run) -----
function atualizarServico(placa, item, responsavel, dataISO, kmAtual, observacao) {
  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const dadosSheet = ss.getSheetByName(DADOS_ABA);
  const histSheet  = ss.getSheetByName(HIST_ABA);

  const dataDate = parseDateISO(dataISO);

  // Registra histórico
  histSheet.appendRow([
    new Date(), placa.toUpperCase(), item, responsavel,
    dataDate, kmAtual ? parseInt(kmAtual) : '', observacao || ''
  ]);

  // Localiza linha do veículo
  const data    = dadosSheet.getDataRange().getValues();
  const headers = data[0];

  const colIdx = {};
  headers.forEach((h, i) => { colIdx[h] = i + 1; });

  let rowNum = -1;
  for (let i = 1; i < data.length; i++) {
    if ((data[i][0] || '').toString().trim().toUpperCase() === placa.toUpperCase()) {
      rowNum = i + 1;
      break;
    }
  }
  if (rowNum === -1) throw new Error('Veículo não encontrado: ' + placa);

  const fabricante = (data[rowNum - 1][headers.indexOf('Fabricante')] || '').toUpperCase();

  function set(col, val) {
    if (colIdx[col]) dadosSheet.getRange(rowNum, colIdx[col]).setValue(val);
  }
  function dias(d, n) { const r = new Date(d); r.setDate(r.getDate() + n); return r; }
  function meses(d, n) { const r = new Date(d); r.setMonth(r.getMonth() + n); return r; }
  function anos(d, n)  { const r = new Date(d); r.setFullYear(r.getFullYear() + n); return r; }

  switch (item) {
    case 'revisao':     // alias para compatibilidade
    case 'rev_prev':
      set('Revisao_Data', dataDate);
      set('Revisao_Prox_Data', meses(dataDate, 6));
      if (kmAtual) {
        const km = parseInt(kmAtual);
        set('Revisao_KM', km);
        set('KM_Atual',   km);
        set('Revisao_Prox_KM', km + intervaloKM(fabricante));
      }
      break;
    case 'rev_corr':
      set('RevCorr_Data', dataDate);
      break;
    case 'oleo':
      set('Oleo_Data', dataDate);
      set('Oleo_Prox',  meses(dataDate, 6));
      break;
    case 'lavlub':
      set('LavLub_Data', dataDate);
      set('LavLub_Prox', dias(dataDate, 45));
      break;
    case 'lavagem':
      set('Lavagem_Data', dataDate);
      set('Lavagem_Prox', dias(dataDate, 30));
      break;
    case 'lubrificacao':
      set('Lubrificacao_Data', dataDate);
      set('Lubrificacao_Prox', dias(dataDate, 30));
      break;
    case 'calibragem':
      set('Calibragem_Data', dataDate);
      set('Calibragem_Prox', dias(dataDate, 30));
      break;
    case 'calib_pneu':
      set('CalibPneu_Data', dataDate);
      set('CalibPneu_Prox', dias(dataDate, 30));
      break;
    case 'extintor':
      set('Extintor_Data', dataDate);
      set('Extintor_Prox', anos(dataDate, 1));
      break;
    case 'rodizio':
      set('Rodizio_Data', dataDate);
      set('Rodizio_Prox',  dias(dataDate, 90));
      break;
    case 'tacografo':
      set('Tacografo_Data', dataDate);
      set('Tacografo_Prox', anos(dataDate, 2));
      break;
    case 'opacidade':
      set('Opacidade_Data', dataDate);
      set('Opacidade_Prox', anos(dataDate, 1));
      break;
    case 'crlv':            set('CRLV_Veiculo',    dataDate); break;
    case 'licenca_federal':  set('Licenca_Federal',  dataDate); break;
    case 'licenca_estadual': set('Licenca_Estadual', dataDate); break;
    case 'licenca_parana':   set('Licenca_Parana',   dataDate); break;
  }

  return { ok: true };
}

// ----- GERA PÁGINA COM TODOS OS QR CODES -----
// As imagens são buscadas no servidor (UrlFetchApp) e embutidas como base64
// para evitar bloqueio de imagens externas pelo Apps Script.
function gerarPaginaQR() {
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DADOS_ABA);
  const data    = sheet.getDataRange().getValues();
  const baseUrl = ScriptApp.getService().getUrl();

  // Monta lista de veículos
  const veiculos = [];
  for (let i = 1; i < data.length; i++) {
    const placa = (data[i][0] || '').toString().trim();
    if (!placa || placa.length < 5) continue;
    veiculos.push({
      placa: placa,
      tipo:  (data[i][1] || '').toString(),
      fab:   (data[i][2] || '').toString(),
      url:   baseUrl + '?placa=' + encodeURIComponent(placa)
    });
  }

  // Busca QR codes em lotes de 30 para não exceder limite do UrlFetch
  const LOTE = 30;
  const respostas = [];
  for (let inicio = 0; inicio < veiculos.length; inicio += LOTE) {
    const lote = veiculos.slice(inicio, inicio + LOTE);
    const reqs = lote.map(v => ({
      url: 'https://quickchart.io/qr?text=' + encodeURIComponent(v.url) + '&size=150&margin=1',
      muteHttpExceptions: true
    }));
    const resp = UrlFetchApp.fetchAll(reqs);
    resp.forEach(function(r) { respostas.push(r); });
    if (inicio + LOTE < veiculos.length) Utilities.sleep(1500);
  }

  let html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>QR Codes Frota</title>';
  html += '<style>body{font-family:sans-serif;margin:0;padding:8px;background:#f5f5f5}';
  html += '.btn{display:inline-block;margin:10px;padding:10px 20px;background:#1b3a5c;color:#fff;border:none;border-radius:8px;font-size:15px;cursor:pointer}';
  html += '.grid{display:flex;flex-wrap:wrap;gap:12px;padding:8px}';
  html += '.qr{border:1px solid #ccc;border-radius:10px;padding:12px;text-align:center;width:186px;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.1)}';
  html += '.qr img{width:150px;height:150px;display:block;margin:0 auto}';
  html += '.qr p{margin:8px 0 2px;font-weight:700;font-size:15px}';
  html += '.qr small{color:#666;font-size:11px}';
  html += '@media print{.no-print{display:none}.qr{break-inside:avoid}}</style></head><body>';
  html += '<div class="no-print" style="padding:8px">';
  html += '<button class="btn" onclick="window.print()">🖨️ Imprimir todos</button>';
  html += '<span style="margin-left:16px;color:#666;font-size:13px">' + veiculos.length + ' veículos</span>';
  html += '</div><div class="grid">';

  veiculos.forEach(function(v, i) {
    try {
      const resp = respostas[i];
      if (resp && resp.getResponseCode() === 200) {
        const b64     = Utilities.base64Encode(resp.getContent());
        const dataUri = 'data:image/png;base64,' + b64;
        html += '<div class="qr"><img src="' + dataUri + '">';
        html += '<p>' + v.placa + '</p>';
        html += '<small>' + v.tipo + (v.fab ? ' · ' + v.fab : '') + '</small></div>';
      }
    } catch(err) { /* ignora falha individual */ }
  });

  html += '</div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('QR Codes – Frota');
}

// ----- HELPERS -----
function intervaloKM(fabricante) {
  if (fabricante.includes('VOLKS') || fabricante.includes('VW')) return 25000;
  if (fabricante.includes('INTERNAC'))                           return 30000;
  return 40000;
}

function fmtDate(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) return '';
  if (d.getFullYear() > 2100 || d.getFullYear() < 2000) return '';
  return d.getDate().toString().padStart(2,'0') + '/' +
         (d.getMonth()+1).toString().padStart(2,'0') + '/' +
         d.getFullYear();
}

function parseDateISO(str) {
  if (!str) return '';
  const p = str.split('-');
  return (p.length === 3)
    ? new Date(parseInt(p[0]), parseInt(p[1])-1, parseInt(p[2]))
    : new Date(str);
}

// ============================================================
// MIGRAÇÃO — dividida em 3 funções para evitar timeout
// Rode na ordem: 1) criarAbas  2) migrarCavalo  3) migrarCarretaUtil
// ============================================================

function criarAbas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ['DADOS','HISTORICO'].forEach(n => { const s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });

  const dadosSheet = ss.insertSheet('DADOS');
  const histSheet  = ss.insertSheet('HISTORICO');

  const HEADERS = [
    'Placa','Tipo','Fabricante','Operacao','Descricao',
    'Revisao_OS','Revisao_Data','Revisao_KM','KM_Atual','Revisao_Prox_KM','Revisao_Prox_Data',
    'LavLub_Data','LavLub_Prox',
    'Lavagem_Data','Lavagem_Prox',
    'Lubrificacao_Data','Lubrificacao_Prox',
    'Calibragem_Data','Calibragem_Prox',
    'Tacografo_Data','Tacografo_Prox',
    'Opacidade_Data','Opacidade_Prox',
    'CRLV_Veiculo','CRLV_Carreta','CRLV_Carreta2',
    'Licenca_Federal','Licenca_Estadual','Licenca_Parana',
    'RevCorr_Data',
    'Oleo_Data','Oleo_Prox',
    'CalibPneu_Data','CalibPneu_Prox',
    'Extintor_Data','Extintor_Prox',
    'Rodizio_Data','Rodizio_Prox'
  ];

  dadosSheet.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);
  histSheet.getRange(1,1,1,7).setValues([
    ['Timestamp','Placa','Item','Responsavel','Data_Servico','KM_Informado','Observacao']
  ]);

  msg('Passo 1 OK', 'Abas DADOS e HISTORICO criadas. Agora rode migrarCavalo.');
}

function migrarCavalo() {
  var ss         = SpreadsheetApp.getActiveSpreadsheet();
  var dadosSheet = ss.getSheetByName('DADOS');

  if (!dadosSheet) { msg('Erro', 'Rode criarAbas primeiro.'); return; }

  var cavalo = ss.getSheetByName('CAVALO');
  if (!cavalo) { msg('Erro', 'Aba CAVALO não encontrada.'); return; }

  // Limpa DADOS (mantém cabeçalho)
  var ultimaLinha = dadosSheet.getLastRow();
  if (ultimaLinha > 1) dadosSheet.getRange(2, 1, ultimaLinha - 1, 29).clearContent();

  // Estrutura confirmada: A=Placa B=Fab C=Oper D=Rastr E=OS F=DataOS
  //   G=KMult H=DataAt I=KMat J=KMprox K=FaltaKM L=LavLub M=ProxLav
  //   N=Taco O=Renov P=Opac Q=ProxLaud R=CRLV S=LicFed T=LicEst
  var totalLinhas = Math.min(cavalo.getLastRow() - 2, 400);
  if (totalLinhas <= 0) { msg('Erro', 'Sem dados no CAVALO'); return; }

  var dados = cavalo.getRange(3, 1, totalLinhas, 20).getValues();
  var novas = [];

  for (var i = 0; i < dados.length; i++) {
    var r = dados[i];
    var placa = String(r[0] || '').trim();
    if (placa.length < 5) continue;

    novas.push([
      placa,            // Placa          col A (idx 0)
      'Cavalo',         // Tipo
      r[1] || '',       // Fabricante     col B (idx 1)
      r[2] || '',       // Operacao       col C (idx 2)
      '',               // Descricao
      r[4] || '',       // Revisao_OS     col E (idx 4)
      vd(r[5]),         // Revisao_Data   col F (idx 5)  Data O.S.
      vn(r[6]),         // Revisao_KM     col G (idx 6)  KM Ult. Revisão
      vn(r[8]),         // KM_Atual       col I (idx 8)
      vn(r[9]),         // Revisao_Prox_KM col J (idx 9)
      '',               // Revisao_Prox_Data
      vd(r[11]),        // LavLub_Data    col L (idx 11) Lav. e Lub.
      vd(r[12]),        // LavLub_Prox    col M (idx 12) Próx. Lav. E Lub.
      '','',            // Lavagem_Data, Lavagem_Prox
      '','',            // Lubrificacao_Data, Lubrificacao_Prox
      '','',            // Calibragem_Data, Calibragem_Prox
      vd(r[13]),        // Tacografo_Data col N (idx 13) Cert. Cronotacógrafo
      vd(r[14]),        // Tacografo_Prox col O (idx 14) Renovação Cert.
      vd(r[15]),        // Opacidade_Data col P (idx 15)
      vd(r[16]),        // Opacidade_Prox col Q (idx 16) Próx. Laudo
      vd(r[17]),        // CRLV_Veiculo   col R (idx 17)
      '','',            // CRLV_Carreta, CRLV_Carreta2
      vd(r[18]),        // Licenca_Federal col S (idx 18)
      vd(r[19]),        // Licenca_Estadual col T (idx 19)
      ''                // Licenca_Parana
    ]);
  }

  if (novas.length > 0) {
    dadosSheet.getRange(2, 1, novas.length, 29).setValues(novas);
  }

  msg('Passo 2 OK', novas.length + ' cavalos importados.\nRode "Verificar dados importados" para confirmar.');
}

// Adiciona as novas colunas ao DADOS existente sem apagar nada (upgrade)
function expandirDados() {
  var dados = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DADOS');
  if (!dados) { msg('Erro', 'Aba DADOS não encontrada.'); return; }

  var novas = ['RevCorr_Data','Oleo_Data','Oleo_Prox','CalibPneu_Data','CalibPneu_Prox','Extintor_Data','Extintor_Prox','Rodizio_Data','Rodizio_Prox'];
  var headers = dados.getRange(1, 1, 1, dados.getLastColumn()).getValues()[0];
  var adicionar = novas.filter(function(n){ return headers.indexOf(n) < 0; });

  if (adicionar.length === 0) { msg('OK', 'Todas as colunas novas já existem.'); return; }

  var col = headers.length + 1;
  dados.getRange(1, col, 1, adicionar.length).setValues([adicionar]);
  msg('Colunas adicionadas!', adicionar.length + ' novas colunas: ' + adicionar.join(', ') + '\n\nDados existentes preservados.');
}

// Confirma o que foi salvo na aba DADOS (resultado aparece nos Logs do editor)
function verificarDados() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var dados = ss.getSheetByName('DADOS');
  if (!dados) { msg('Erro', 'DADOS não encontrada'); return; }

  var cab = dados.getRange(1, 1, 1, 29).getValues()[0];
  var row = dados.getRange(2, 1, 1, 29).getValues()[0];

  var texto = 'Linha 2 do DADOS:\n\n';
  for (var i = 0; i < cab.length; i++) {
    var v = row[i];
    if (v !== '' && v !== null && v !== undefined) {
      texto += cab[i] + ': ' + v + '\n';
    }
  }

  Logger.log(texto);
  msg('Verificação DADOS', texto);
}

function verColunasCavalo() {
  var cavalo  = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CAVALO');
  var hdr     = cavalo.getRange(2, 1, 1, 30).getValues()[0];
  var amostra = cavalo.getRange(3, 1, 1, 30).getValues()[0];

  var texto = 'CABEÇALHOS (linha 2):\n';
  hdr.forEach(function(h, i) { if (h) texto += 'Col ' + (i+1) + ': "' + h + '"\n'; });
  texto += '\nPRIMEIRA LINHA (linha 3):\n';
  amostra.forEach(function(v, i) { if (v !== '' && v !== null) texto += 'Col ' + (i+1) + ': ' + v + '\n'; });

  Logger.log(texto);
  msg('Estrutura CAVALO', texto);
}

function migrarCarretaUtil() {
  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const dadosSheet = ss.getSheetByName('DADOS');

  if (!dadosSheet) { msg('Erro', 'Rode criarAbas e migrarCavalo primeiro.'); return; }

  // Remove carretas/utilitários antigos (mantém cavalos que ficam no início)
  // Identifica a primeira linha que não é Cavalo e apaga dali em diante
  const existente = dadosSheet.getDataRange().getValues();
  var primeiraCarreta = -1;
  for (var ri = 1; ri < existente.length; ri++) {
    if (existente[ri][1] !== 'Cavalo') { primeiraCarreta = ri + 1; break; }
  }
  if (primeiraCarreta > 0) {
    dadosSheet.getRange(primeiraCarreta, 1, existente.length - primeiraCarreta + 1, 29).clearContent();
  }

  var rows = [];
  var e = '';

  // ---- CARRETA ----
  // Cabeçalho na linha 1; colunas: 0=Placa,1=Cliente,2=Fab,3=OS,4=DataOS,5=ProxRev,6=CRLV
  const carreta = ss.getSheetByName('CARRETA');
  if (carreta) {
    var hdrC = carreta.getRange(1, 1, 1, 12).getValues()[0];
    function norm2(s){ return s.toString().toLowerCase().replace(/[^a-z0-9]/g,''); }
    function colC(kw){ return hdrC.map(norm2).findIndex(function(h){ return h.indexOf(norm2(kw))>=0; }); }

    var cPlaca = colC('placa');   if (cPlaca < 0) cPlaca = 0;
    var cCliente= colC('coluna'); if (cCliente < 0) cCliente = 1;
    var cFab   = colC('fabric');  if (cFab < 0) cFab = 2;
    var cOS    = colC('o.s');     if (cOS < 0) cOS = 3;
    var cDataOS= colC('data');    if (cDataOS < 0) cDataOS = 4;
    var cProxR = colC('prox');    if (cProxR < 0) cProxR = 5;
    var cCRLV  = colC('crlv');    if (cCRLV < 0) cCRLV = 6;

    var dc = carreta.getRange(2, 1, Math.min(carreta.getLastRow()-1,200), 12).getValues();
    dc.forEach(function(row) {
      var placa = (row[cPlaca]||'').toString().trim();
      if (placa.length < 5) return;
      rows.push([
        placa,'Carreta', row[cFab]||'', row[cCliente]||'', '',
        row[cOS]||'', sd(row[cDataOS]), e,e,e, sd(row[cProxR]),
        e,e, e,e, e,e, e,e, e,e, e,e,
        sd(row[cCRLV]), e, e, e,e,e
      ]);
    });
  }

  // ---- UTILITÁRIOS ----
  // Cabeçalho na linha 2; dados a partir da linha 3
  // cols: 0=Descr,1=Placa,2=Fab,3=OS,4=DataOS,5=KMult,6=KMat,7=KMprox,8=Calib,9=Lub,10=Lav
  const util = ss.getSheetByName('UTILITÁRIOS');
  if (util) {
    var hdrU = util.getRange(2, 1, 1, 15).getValues()[0];
    function norm3(s){ return s.toString().toLowerCase().replace(/[^a-z0-9]/g,''); }
    function colU(kw){ return hdrU.map(norm3).findIndex(function(h){ return h.indexOf(norm3(kw))>=0; }); }

    var uDescr = colU('observ');  if (uDescr < 0) uDescr = 0;
    var uPlaca = colU('placa');   if (uPlaca < 0) uPlaca = 1;
    var uFab   = colU('fabric');  if (uFab < 0) uFab = 2;
    var uOS    = colU('o.s');     if (uOS < 0) uOS = 3;
    var uDataOS= colU('data');    if (uDataOS < 0) uDataOS = 4;
    var uKMult = colU('ult');     if (uKMult < 0) uKMult = 5;
    var uKMat  = colU('atual');   if (uKMat < 0) uKMat = 6;
    var uKMpr  = colU('proxim');  if (uKMpr < 0) uKMpr = 7;
    var uCalib = colU('calib');   if (uCalib < 0) uCalib = 8;
    var uLub   = colU('lubri');   if (uLub < 0) uLub = 9;
    var uLav   = colU('lavag');   if (uLav < 0) uLav = 10;

    var du = util.getRange(3, 1, Math.min(util.getLastRow()-2,50), 15).getValues();
    du.forEach(function(row) {
      var placa = (row[uPlaca]||'').toString().trim();
      if (placa.length < 5) return;
      rows.push([
        placa,'Utilitário', row[uFab]||'', '', row[uDescr]||'',
        row[uOS]||'', sd(row[uDataOS]), sn(row[uKMult]), sn(row[uKMat]), sn(row[uKMpr]), e,
        e,e,
        sd(row[uLav]),e,
        sd(row[uLub]),e,
        sd(row[uCalib]),e,
        e,e, e,e, e,e,e, e,e,e
      ]);
    });
  }

  if (rows.length > 0) {
    var startRow = dadosSheet.getLastRow() + 1;
    dadosSheet.getRange(startRow, 1, rows.length, 29).setValues(rows);
  }

  msg('Migração concluída!',
    'Carretas e utilitários: ' + rows.length + ' veículos.\nTotal no DADOS: ' +
    (dadosSheet.getLastRow() - 1) + ' veículos.');
}

// Helpers da migração
function sd(val) {
  if (!val || val === '' || val === '---' || val === '-' || val === '#N/D') return '';
  if (val instanceof Date) {
    if (isNaN(val.getTime()) || val.getFullYear() > 2100 || val.getFullYear() < 2000) return '';
    return val;
  }
  if (typeof val === 'string') {
    const m = val.match(/(\d{2})\/(\d{2})\/(\d{4})/);
    if (m) {
      const d = new Date(+m[3], +m[2]-1, +m[1]);
      return (d.getFullYear() > 2100 || d.getFullYear() < 2000) ? '' : d;
    }
  }
  return '';
}
function sn(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') return Math.round(val);
  const s = val.toString().replace(/[^\d]/g,'');
  return s ? parseInt(s) : '';
}

// ============================================================
// ATUALIZAÇÃO COM RELATÓRIO FROTA 2026
// Pré-requisito: aba "FROTA2026" com os dados da aba "PLACA NR" do Excel
// ============================================================
function atualizarComRelatorio() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var frota = ss.getSheetByName('FROTA2026');
  if (!frota) {
    msg('Aba não encontrada',
      'Crie uma aba chamada FROTA2026 nesta planilha e cole os dados\n' +
      'da aba "PLACA NR" do arquivo "RELATORIO FROTA 2026.xlsx".\n\n' +
      'Como fazer:\n' +
      '1. Abra o Excel pelo Google Drive (converter para Sheets)\n' +
      '2. Copie toda a aba PLACA NR (Ctrl+A → Ctrl+C)\n' +
      '3. Volte nesta planilha, crie uma nova aba, renomeie para FROTA2026\n' +
      '4. Cole (Ctrl+V)\n' +
      '5. Rode esta função novamente');
    return;
  }

  var dados = ss.getSheetByName('DADOS');
  if (!dados) { msg('Erro', 'Aba DADOS não encontrada.'); return; }

  // Carrega tudo na memória para escrita em lote (rápido)
  var fRows  = frota.getDataRange().getValues();
  var dRange = dados.getDataRange();
  var dRows  = dRange.getValues();
  var dHdr   = dRows[0];

  // Índice nome → posição no array (0-based)
  var CI = {};
  dHdr.forEach(function(h, i) { CI[h] = i; });

  // Índice placa normalizada → posição no array dRows (0-based; 0 = header)
  var placaMap = {};
  for (var r = 1; r < dRows.length; r++) {
    var p = String(dRows[r][CI['Placa']] || '').replace(/[^A-Z0-9]/gi, '').toUpperCase();
    if (p.length >= 5) placaMap[p] = r;
  }

  // Mapeia nome do mês (sem acento) → índice 0-based
  var MESES = {
    'janeiro':0,'fevereiro':1,'marco':2,'abril':3,'maio':4,'junho':5,
    'julho':6,'agosto':7,'setembro':8,'outubro':9,'novembro':10,'dezembro':11
  };

  // "Novembro: placas com finais 6, 7 e 8" → Date(último dia do mês em 2026)
  function parseCRLV(texto) {
    if (!texto) return null;
    var t = String(texto).toLowerCase()
              .normalize('NFD').replace(/[̀-ͯ]/g, '') // remove acentos/cedilha
              .trim();
    var m = t.match(/^([a-z]+)/);
    if (!m) return null;
    var mes = MESES[m[1]];
    if (mes === undefined) return null;
    return new Date(2026, mes + 1, 0); // último dia do mês, ano 2026
  }

  var atualizados    = 0;
  var baixados       = 0;
  var naoEncontrados = [];

  // Estrutura da aba FROTA2026 (espelha PLACA NR do Excel):
  //  0=Código(sem hífen)  1=Placa(com hífen)  2=Frota  3=Marca  4=Modelo
  //  5=Tipo  6=Chassi  7=RENAVAN  8=CLASSE  9=PROPRIETÁRIO
  //  10=FILIAL  11=SITUAÇÃO  12=ULTKMT  13=FINAL PLACA  14=VENCIMENTO
  for (var i = 1; i < fRows.length; i++) {
    var row      = fRows[i];
    var situacao = String(row[11] || '').toUpperCase().trim();

    var placa = String(row[0] || '').replace(/[^A-Z0-9]/gi, '').toUpperCase();
    if (placa.length < 5) continue;

    if (situacao === 'BAIXADO') { baixados++; continue; }

    var dIdx = placaMap[placa];
    if (dIdx === undefined) { naoEncontrados.push(placa); continue; }

    var marca        = String(row[3]  || '').trim(); // Marca
    var modelo       = String(row[4]  || '').trim(); // Modelo
    var proprietario = String(row[9]  || '').trim(); // PROPRIETÁRIO
    var kmBruto      = row[12];                      // ULTKMT
    var vencimento   = row[14];                      // VENCIMENTO

    if (marca        !== '' && CI['Fabricante']   !== undefined) dRows[dIdx][CI['Fabricante']]   = marca;
    if (modelo       !== '' && CI['Descricao']    !== undefined) dRows[dIdx][CI['Descricao']]    = modelo;
    if (proprietario !== '' && CI['Operacao']     !== undefined) dRows[dIdx][CI['Operacao']]     = proprietario;

    var kn = parseInt(String(kmBruto || '').replace(/\D/g, ''));
    if (!isNaN(kn) && kn > 0 && CI['KM_Atual'] !== undefined) dRows[dIdx][CI['KM_Atual']] = kn;

    var crlvDate = parseCRLV(vencimento);
    if (crlvDate && CI['CRLV_Veiculo'] !== undefined) dRows[dIdx][CI['CRLV_Veiculo']] = crlvDate;

    atualizados++;
  }

  // Escreve tudo de volta em uma única chamada (muito mais rápido que célula a célula)
  dRange.setValues(dRows);

  var resumo = atualizados + ' veículos atualizados.\n' +
               baixados    + ' BAIXADOS ignorados (não existem mais na frota).\n';
  if (naoEncontrados.length > 0) {
    resumo += '\n' + naoEncontrados.length + ' placa(s) do relatório não encontradas no DADOS:\n';
    resumo += naoEncontrados.slice(0, 30).join(', ');
    if (naoEncontrados.length > 30) resumo += '\n... e mais ' + (naoEncontrados.length - 30);
  }
  msg('Atualização concluída!', resumo);
}

// vd / vn — usados por migrarCavalo (versão simplificada sem filtragem extra)
function vd(val) {
  if (val === null || val === undefined || val === '' || val === '---' || val === '-') return '';
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  if (typeof val === 'string') {
    var m = val.match(/(\d{2})\/(\d{2})\/(\d{4})/);
    if (m) return new Date(parseInt(m[3]), parseInt(m[2])-1, parseInt(m[1]));
  }
  return '';
}
function vn(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') return Math.round(val);
  var s = String(val).replace(/[^\d]/g, '');
  return s ? parseInt(s) : '';
}
