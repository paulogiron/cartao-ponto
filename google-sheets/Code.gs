/**
 * Cartão Ponto → Planilha Google
 * Cole este código em Extensões → Apps Script da planilha e implante como "App da Web".
 * Troque o TOKEN abaixo por uma senha sua e use a mesma senha nos Ajustes do app.
 */
const TOKEN = 'TROQUE-ESTA-SENHA';

const ABA_DIAS = 'Dias trabalhados';
const ABA_LOG = 'Registros (log)';
const CAB_DIAS = ['Data', 'Dia', 'Entrada', 'Saída Intervalo', 'Retorno Intervalo', 'Saída', 'Total Horas',
  'Horas Extras', 'Horas Negativas', 'Sábado', 'Domingo', 'Observações', 'Localização', 'Editado à mão', 'Atualizado em'];
const CAB_LOG = ['Recebido em (servidor)', 'Data', 'Registro', 'Hora', 'Latitude', 'Longitude', 'Precisão (m)',
  'Distância do local (m)', 'Mapa', 'Origem'];

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.token !== TOKEN) return json_({ ok: false, error: 'senha' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const dias = aba_(ss, ABA_DIAS, CAB_DIAS);
      const log = aba_(ss, ABA_LOG, CAB_LOG);
      (body.days || []).forEach(d => gravaDia_(dias, d));
      (body.punches || []).forEach(p => log.appendRow([new Date(), p.data, p.registro, p.hora,
        p.lat || '', p.lng || '', p.acc || '', p.dist || '',
        p.lat ? 'https://www.google.com/maps?q=' + p.lat + ',' + p.lng : (p.erro || 'sem localização'), p.origem || '']));
      ordena_(dias);
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doGet() { return json_({ ok: true, app: 'cartao-ponto' }); }

function aba_(ss, nome, cab) {
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold')
      .setBackground('#4f81bd').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1);
  }
  return sh;
}

function gravaDia_(sh, d) {
  const cor = { red: '#f4c7c3', orange: '#fce8b2', norm: '#dce6f1' }[d.cls] || '#ffffff';
  const linha = [d.data, d.dia, d.p[0] || '', d.p[1] || '', d.p[2] || '', d.p[3] || '', d.total, d.extras, d.negativas,
    d.sabado, d.domingo, d.obs || '', d.mapa || '', d.manual ? 'Sim' : ''];
  const datas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
  const i = datas.indexOf(d.data);
  const vazio = !d.p.some(Boolean) && !d.obs && !d.tipo;
  if (vazio) { if (i >= 0) sh.deleteRow(i + 2); return; }
  const row = i >= 0 ? i + 2 : sh.getLastRow() + 1;
  const rg = sh.getRange(row, 1, 1, linha.length);
  rg.setNumberFormat('@').setValues([linha]);
  sh.getRange(row, 1, 1, CAB_DIAS.length).setBackground(cor);
  sh.getRange(row, 15).setNumberFormat('dd/MM/yyyy HH:mm').setValue(new Date());
  if (d.extrasMin > 0) sh.getRange(row, 8).setBackground('#34a853').setFontColor('#ffffff');
  else sh.getRange(row, 8).setFontColor('#000000');
  if (d.negMin > 0) sh.getRange(row, 9).setBackground('#ff0000').setFontColor('#ffffff');
  else sh.getRange(row, 9).setFontColor('#000000');
}

function ordena_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 2) return;
  const rg = sh.getRange(2, 1, n, sh.getLastColumn());
  const vals = rg.getValues(), bgs = rg.getBackgrounds(), fcs = rg.getFontColors();
  const key = s => { const p = String(s).split('/'); return p[2] + p[1] + p[0]; };
  const idx = vals.map((_, i) => i).sort((a, b) => key(vals[a][0]) < key(vals[b][0]) ? -1 : 1);
  if (idx.every((v, i) => v === i)) return;
  rg.setValues(idx.map(i => vals[i])).setBackgrounds(idx.map(i => bgs[i])).setFontColors(idx.map(i => fcs[i]));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
