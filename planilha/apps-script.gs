/**
 * Registro de leads da Missão Demo · Mapa de Missões
 * Cole este código em Extensões → Apps Script da sua planilha e implante como "App da Web".
 * Cada pessoa vira uma linha (identificada pelo ID) que é atualizada a cada etapa da missão.
 */
const ABA = 'Leads';
const COLUNAS = ['ID', 'Início', 'Nome', 'WhatsApp', 'Nível', 'Etapa atual', 'Acertos no Lightning',
                 'Respondeu por', 'Concluiu a missão', 'Clicou em Garantir vaga', 'Clicou no WhatsApp', 'Última atividade'];
const ETAPAS = { inicio: '1. Começou', lightning: '2. Fez o Lightning', resposta: '3. Respondeu a Emma', concluiu: '4. Concluiu' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);  // evita duas pessoas escrevendo na mesma linha ao mesmo tempo
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = abaLeads_();
    const ultima = sh.getLastRow();
    const ids = ultima > 1 ? sh.getRange(2, 1, ultima - 1, 1).getValues().flat() : [];
    const pos = ids.indexOf(d.id);
    const linha = pos === -1 ? ultima + 1 : pos + 2;
    const r = pos === -1 ? COLUNAS.map(() => '') : sh.getRange(linha, 1, 1, COLUNAS.length).getValues()[0];
    const agora = new Date();

    r[0] = d.id;
    if (!r[1]) r[1] = agora;
    if (d.name) r[2] = d.name;
    if (d.phone) r[3] = "'" + d.phone;               // apóstrofo = guarda como texto (não perde o zero/DDD)
    if (d.level) r[4] = d.level;
    if (ETAPAS[d.event] && (!r[5] || ETAPAS[d.event] > r[5])) r[5] = ETAPAS[d.event];  // só avança, nunca volta
    if (d.score !== undefined) r[6] = d.score + ' de ' + d.total;
    if (d.reply) r[7] = d.reply;
    if (d.event === 'concluiu') r[8] = 'Sim';
    if (d.event === 'clicou_vaga') r[9] = 'Sim';
    if (d.event === 'clicou_whatsapp') r[10] = 'Sim';
    r[11] = agora;

    sh.getRange(linha, 1, 1, COLUNAS.length).setValues([r]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Abrir a URL do App da Web no navegador mostra "funcionando" — serve para testar.
function doGet() { abaLeads_(); return ContentService.createTextOutput('funcionando'); }

function abaLeads_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
  if (sh.getLastRow() === 0) {
    sh.appendRow(COLUNAS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUNAS.length).setFontWeight('bold').setBackground('#f5c451');
  }
  return sh;
}
