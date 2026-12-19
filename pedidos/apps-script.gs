// Cezaru Espetos Pedidos - Google Apps Script
// Recebe os pedidos do app e grava na planilha "Cezaru Espetos - Pedidos" (criada sozinha na primeira vez).
// Abas: Pedidos (uma linha por pedido) e Itens (uma linha por espeto pedido).

function planilha_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('Cezaru Espetos - Pedidos');
    props.setProperty('SHEET_ID', ss.getId());
    var p = ss.getSheets()[0];
    p.setName('Pedidos');
    p.appendRow(['Data/hora', 'Pedido', 'Cliente', 'Cidade', 'Espetaria', 'Qtde espetos', 'Total (R$)', 'Observação']);
    p.setFrozenRows(1);
    var i = ss.insertSheet('Itens');
    i.appendRow(['Data/hora', 'Pedido', 'Cliente', 'Cidade', 'Categoria', 'Espeto', 'Qtde', 'Preço unit. (R$)', 'Subtotal (R$)']);
    i.setFrozenRows(1);
  }
  return ss;
}

function txt_(v, max) {
  var s = String(v == null ? '' : v).slice(0, max || 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function num_(v) {
  var n = Number(v);
  return isFinite(n) ? n : 0;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.tipo !== 'pedido' || !d.itens || !d.itens.length || d.itens.length > 60) {
      return json_({ ok: false, erro: 'pedido invalido' });
    }
    var ss = planilha_();
    var agora = new Date();
    var id = txt_(d.id, 30), cli = txt_(d.cliente, 80), cid = txt_(d.cidade, 80);
    var qtdTotal = 0, valorTotal = 0;
    var linhas = d.itens.map(function (it) {
      var q = num_(it.qtd), pr = num_(it.preco);
      qtdTotal += q;
      valorTotal += q * pr;
      return [agora, id, cli, cid, txt_(it.categoria, 60), txt_(it.nome, 120), q, pr, q * pr];
    });
    ss.getSheetByName('Pedidos').appendRow([agora, id, cli, cid, txt_(d.espetaria, 80), qtdTotal, valorTotal, txt_(d.obs, 300)]);
    var itens = ss.getSheetByName('Itens');
    itens.getRange(itens.getLastRow() + 1, 1, linhas.length, 9).setValues(linhas);
    return json_({ ok: true, id: id });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, app: 'Cezaru Espetos Pedidos' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
