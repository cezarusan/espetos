// Controle de Espetos - script da planilha (Google Apps Script) - versao 4 (estoque + custos + custo por lancamento)
// 1) TROQUE a senha abaixo por uma sua (a mesma senha sera pedida uma vez em cada aparelho).
const CHAVE = 'TROQUE_ESTA_CHAVE';

const ABA = 'Lancamentos';
const COLUNAS = ['id', 'data', 'cliente', 'estabelecimento', 'cidade', 'espeto', 'qtd', 'valor_unit', 'pago', 'registrado_em', 'pagamentos', 'entregue', 'custo_unit'];
const ABA_EST = 'Estoque';
const COL_EST = ['id', 'data', 'espeto', 'qtd', 'origem', 'registrado_em', 'motivo'];
const ABA_CUSTO = 'Custos';
const COL_CUSTO = ['espeto', 'custo', 'atualizado_em'];

function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.getRange('A:B').setNumberFormat('@');           // id e data como texto
    sh.setFrozenRows(1);
  }
  const h = sh.getRange(1, 1, 1, COLUNAS.length).getValues()[0];
  for (let i = 0; i < COLUNAS.length; i++) {
    if (String(h[i]) !== COLUNAS[i]) sh.getRange(1, i + 1).setValue(COLUNAS[i]).setFontWeight('bold');
  }
  sh.getRange(1, 11, sh.getMaxRows(), 1).setNumberFormat('@');  // pagamentos como texto
  return sh;
}

function abaEst_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA_EST);
  if (!sh) {
    sh = ss.insertSheet(ABA_EST);
    sh.getRange('A:B').setNumberFormat('@');
    sh.getRange(1, 1, 1, COL_EST.length).setValues([COL_EST]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const h = sh.getRange(1, 1, 1, COL_EST.length).getValues()[0];
  for (let i = 0; i < COL_EST.length; i++) {
    if (String(h[i]) !== COL_EST[i]) sh.getRange(1, i + 1).setValue(COL_EST[i]).setFontWeight('bold');
  }
  return sh;
}

function abaCusto_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA_CUSTO);
  if (!sh) {
    sh = ss.insertSheet(ABA_CUSTO);
    sh.getRange(1, 1, 1, COL_CUSTO.length).setValues([COL_CUSTO]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function chaveNome_(s) { return String(s || '').trim().toLowerCase(); }

function listarCusto_() {
  const v = abaCusto_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '').map(r => ({ espeto: String(r[0]), custo: Number(r[1]) }));
}

function linhaCusto_(sh, nome) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const nomes = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < nomes.length; i++) if (chaveNome_(nomes[i][0]) === chaveNome_(nome)) return i + 2;
  return 0;
}

function salvarCusto_(nome, custo) {
  const sh = abaCusto_();
  const vals = [String(nome).trim().slice(0, 120), Number(custo), new Date()];
  const linha = linhaCusto_(sh, nome) || sh.getLastRow() + 1;
  sh.getRange(linha, 1, 1, vals.length).setValues([vals]);
}

function excluirCusto_(nome) {
  const sh = abaCusto_();
  const linha = linhaCusto_(sh, nome);
  if (linha) sh.deleteRow(linha);
}

function pg_(v) {
  try { const a = JSON.parse(String(v || '[]')); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}

function resposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}

function listar_() {
  const v = aba_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), data: texto_(r[1]), cliente: String(r[2]), est: String(r[3]), cidade: String(r[4]),
    espeto: String(r[5]), qtd: Number(r[6]), vu: Number(r[7]), pago: String(r[8]).toUpperCase() === 'SIM', pagamentos: pg_(r[10]),
    entregue: String(r[11] || '').toUpperCase() === 'SIM',
    custo_unit: (r[12] === '' || r[12] === null) ? null : Number(r[12])
  }));
}

function listarEst_() {
  const v = abaEst_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), data: texto_(r[1]), espeto: String(r[2]), qtd: Number(r[3]), origem: String(r[4]), motivo: String(r[6] || '')
  }));
}

function linhaDoId_(sh, id) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function salvar_(it) {
  const sh = aba_();
  const vals = [String(it.id), String(it.data), it.cliente, it.est, it.cidade, it.espeto,
                Number(it.qtd), Number(it.vu), it.pago ? 'SIM' : 'NÃO', new Date(), JSON.stringify(it.pagamentos || []),
                it.entregue ? 'SIM' : 'NÃO',
                (it.custo_unit === null || it.custo_unit === undefined || it.custo_unit === '') ? '' : Number(it.custo_unit)];
  const linha = linhaDoId_(sh, it.id) || sh.getLastRow() + 1;
  sh.getRange(linha, 1, 1, vals.length).setValues([vals]);
}

function excluir_(id) {
  const sh = aba_();
  const linha = linhaDoId_(sh, id);
  if (linha) sh.deleteRow(linha);
}

function salvarEst_(it) {
  const sh = abaEst_();
  const vals = [String(it.id), String(it.data), String(it.espeto).slice(0, 120), Number(it.qtd), String(it.origem || '').slice(0, 60), new Date(), String(it.motivo || '').slice(0, 300)];
  const linha = linhaDoId_(sh, it.id) || sh.getLastRow() + 1;
  sh.getRange(linha, 1, 1, vals.length).setValues([vals]);
}

function excluirEst_(id) {
  const sh = abaEst_();
  const linha = linhaDoId_(sh, id);
  if (linha) sh.deleteRow(linha);
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.chave !== CHAVE) return resposta_({ ok: false, erro: 'chave' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const r = { ok: true };
      if (b.action === 'save') salvar_(b.item);
      else if (b.action === 'delete') excluir_(b.id);
      else if (b.action === 'saveEst') salvarEst_(b.item);
      else if (b.action === 'deleteEst') excluirEst_(b.id);
      else if (b.action === 'saveCusto') { if (!(Number(b.custo) >= 0)) throw new Error('custo invalido'); salvarCusto_(b.espeto, b.custo); }
      else if (b.action === 'deleteCusto') excluirCusto_(b.espeto);
      else if (b.action === 'listCusto') r.custos = listarCusto_();
      else if (b.action === 'list') { r.items = listar_(); r.entradas = listarEst_(); r.v = 4; }
      return resposta_(r);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return resposta_({ ok: false, erro: String(err) });
  }
}

function doGet() {
  return ContentService.createTextOutput('Controle de Espetos: script no ar.');
}
