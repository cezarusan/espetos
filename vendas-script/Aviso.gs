// Aviso de cobranca: avisa no WhatsApp (CallMeBot) quando uma entrega completa 5, 7 e 10 dias com valor a receber (inclusive se foi paga so em parte).
// Arquivo separado do Code.gs. Funciona com o Code.gs versao 3 (usa a funcao listar_).
// Os dados do WhatsApp ficam em Configuracoes do projeto > Propriedades do script (nao no codigo):
//   WHATS_FONE   = seu numero com codigo do pais, so numeros (ex.: 5518999999999)
//   WHATS_APIKEY = a apikey que o CallMeBot enviar
const DIAS_AVISO = [5, 7, 10];   // avisa quando a entrega completa 5, 7 e 10 dias com valor a receber (inclusive pago parcial)

function propr_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

function brlTxt_(v) {
  return 'R$ ' + (Math.round(v * 100) / 100).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function enviarWhats_(texto) {
  const fone = propr_('WHATS_FONE').replace(/\D/g, ''), key = propr_('WHATS_APIKEY');
  if (!fone || !key) return false;
  const url = 'https://api.callmebot.com/whatsapp.php?phone=%2B' + fone + '&text=' + encodeURIComponent(texto) + '&apikey=' + encodeURIComponent(key);
  try {
    return UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getResponseCode() === 200;
  } catch (e) { return false; }
}

// Se o WhatsApp falhar (bot fora do ar, sem configuracao), manda o mesmo aviso por e-mail para o dono do script.
function enviarAviso_(texto) {
  if (enviarWhats_(texto)) return true;
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Pagamentos pendentes', texto);
    return true;
  } catch (e) { return false; }
}

function avisarPendencias() {
  const tz = Session.getScriptTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dia = s => { const p = String(s).split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]) / 86400000; };
  let avisados = {};
  try { const a = JSON.parse(propr_('AVISADOS') || '{}'); avisados = (a && !Array.isArray(a)) ? a : {}; } catch (e) { avisados = {}; }
  const grupos = {};
  listar_().forEach(l => {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(l.data)) return;
    const total = l.qtd * l.vu;
    const pg = l.pagamentos || [];
    let pago = pg.reduce((s, p) => s + (Number(p.valor) || 0), 0);
    if (!pg.length && l.pago) pago = total;
    const k = l.data + '|' + l.cliente.trim().toLowerCase() + '|' + l.est.trim().toLowerCase();
    const g = grupos[k] || (grupos[k] = { chave: k, cliente: l.cliente, est: l.est, data: l.data, dias: Math.floor(dia(hoje) - dia(l.data)), total: 0, pago: 0 });
    g.total += total; g.pago += Math.min(pago, total);
  });
  // so entregas ainda com valor a receber e que ja chegaram a uma das etapas (5, 7, 10 dias)
  Object.keys(grupos).forEach(k => {
    const g = grupos[k];
    g.falta = Math.round((g.total - g.pago) * 100) / 100;
    g.etapa = DIAS_AVISO.filter(d => d <= g.dias).pop() || 0;
    if (g.falta < 0.005 || !g.etapa) delete grupos[k];
  });
  const manter = {};                                       // esquece entregas ja pagas
  Object.keys(avisados).forEach(k => { if (grupos[k]) manter[k] = avisados[k]; });
  const novos = Object.keys(grupos).filter(k => grupos[k].etapa > (manter[k] || 0)).map(k => grupos[k]).sort((a, b) => b.dias - a.dias);
  const guardar = o => PropertiesService.getScriptProperties().setProperty('AVISADOS', JSON.stringify(o));
  if (!novos.length) { guardar(manter); return; }

  const linhas = novos.map(g => (g.dias >= 10 ? '🔴 ' : '• ') + g.cliente + (g.est ? ' (' + g.est + ')' : '') + ': falta ' + brlTxt_(g.falta) +
    (g.pago > 0.005 ? ' (já pagou ' + brlTxt_(g.pago) + ' de ' + brlTxt_(g.total) + ')' : '') +
    ' | entrega ' + g.data.split('-').reverse().join('/') + ' (' + g.dias + ' dias)');
  const total = novos.reduce((s, g) => s + g.falta, 0);
  const cab = '⚠️ *Pagamentos pendentes*\n';
  const rod = '\n*Total a receber: ' + brlTxt_(total) + '*';
  // divide em mensagens de ate ~1200 caracteres
  const msgs = []; let atual = cab;
  linhas.forEach(l => { if ((atual + l).length > 1200) { msgs.push(atual); atual = '⚠️ *Pendentes (continuação)*\n'; } atual += l + '\n'; });
  msgs.push(atual + rod);
  let tudoOk = true;
  msgs.forEach(m => { if (!enviarAviso_(m)) tudoOk = false; });
  if (tudoOk) { novos.forEach(g => { manter[g.chave] = g.etapa; }); guardar(manter); }
}

// Rode UMA vez para ligar o aviso diario (todo dia, por volta das 9h).
function ativarAviso() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'avisarPendencias').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('avisarPendencias').timeBased().everyDays(1).atHour(9).create();
}

// Rode para conferir se o WhatsApp esta configurado (veja o resultado em Registro de execucao).
function testarAviso() {
  const ok = enviarWhats_('✅ Teste do aviso de cobrança do Controle de Espetos.');
  Logger.log(ok ? 'WhatsApp enviado.' : 'Nao enviou. Confira WHATS_FONE e WHATS_APIKEY nas propriedades do script e se o CallMeBot foi ativado.');
}
