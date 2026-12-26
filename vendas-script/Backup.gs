// Backup semanal da planilha de vendas, no seu Google Drive.
// Arquivo separado do Code.gs. Cria a pasta "Backups - Controle de Vendas" e guarda as ultimas 8 copias.
// Mexe so nos arquivos dessa pasta cujo nome comeca com "Backup Controle de Vendas - ".
const PASTA_BACKUP = 'Backups - Controle de Vendas';
const PREFIXO_BACKUP = 'Backup Controle de Vendas - ';
const MANTER_BACKUPS = 8;

function fazerBackup() {
  const hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const it = DriveApp.getFoldersByName(PASTA_BACKUP);
  const pasta = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_BACKUP);
  const nome = PREFIXO_BACKUP + hoje;

  let jaTem = false;
  const existentes = pasta.getFilesByName(nome);
  while (existentes.hasNext()) { existentes.next(); jaTem = true; }
  if (!jaTem) DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).makeCopy(nome, pasta);

  // mantem so os mais recentes; os antigos vao para a lixeira (recuperaveis por 30 dias)
  const copias = [];
  const fi = pasta.getFiles();
  while (fi.hasNext()) { const f = fi.next(); if (f.getName().indexOf(PREFIXO_BACKUP) === 0) copias.push(f); }
  copias.sort((a, b) => b.getName().localeCompare(a.getName()));
  copias.slice(MANTER_BACKUPS).forEach(f => f.setTrashed(true));
}

// Rode UMA vez para ligar o backup automatico (todo domingo, por volta das 3h).
function ativarBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'fazerBackup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fazerBackup').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
}
