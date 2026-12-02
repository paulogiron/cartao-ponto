/**
 * Cartão Ponto → Planilha Google
 * Cole este código em Extensões → Apps Script da planilha e implante como "App da Web".
 * Troque o TOKEN abaixo por uma senha sua e use a mesma senha nos Ajustes do app.
 *
 * A planilha fica organizada assim (um único link para a empresa):
 *   Resumo            → uma linha por mês, com totais e saldo acumulado do ano
 *   2026-12 Dez, ...  → uma aba por mês, com todos os dias, no layout do cartão de ponto
 *   Registros (log)   → cada batida, com a hora em que chegou ao Google e a localização
 */
const TOKEN = 'TROQUE-ESTA-SENHA';

const ABA_RESUMO = 'Resumo';
const ABA_LOG = 'Registros (log)';
const MESES = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
const DIAS = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];
const CAB_MES = ['Data', 'Dia', 'Entrada', 'Saída Intervalo', 'Retorno Intervalo', 'Saída', 'Total Horas',
  'Horas Extras', 'Horas Negativas', 'Sábado', 'Domingo', 'Observações', 'Localização', 'Editado à mão', 'Atualizado em'];
const CAB_LOG = ['Recebido em (servidor)', 'Data', 'Registro', 'Hora', 'Latitude', 'Longitude', 'Precisão (m)',
  'Distância do local (m)', 'Mapa', 'Origem'];
const CAB_RESUMO = ['Mês', 'Horas Extras', 'Horas Negativas', 'Sub-Total', 'Sábado', 'Domingo', 'Saldo acumulado no ano',
  'Férias (dias)', 'Folgas (dias)', 'Consultas / atestados (dias)', 'Faltas (dias)'];
const AZUL = '#4f81bd', LINHA = '#dce6f1', VERMELHO = '#f4c7c3', LARANJA = '#fce8b2', LILAS = '#d9d2e9';

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.token !== TOKEN) return json_({ ok: false, error: 'senha' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // Fórmulas são gravadas em inglês (exigência do Apps Script); com a localidade Brasil
    // a planilha mostra SE/TEXTO/SOMA com ponto e vírgula.
    if (ss.getSpreadsheetLocale() !== 'pt_BR') ss.setSpreadsheetLocale('pt_BR');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      (body.days || []).forEach(d => gravaDia_(ss, d));
      if ((body.days || []).length) resumo_(ss);
      const log = cabecalho_(ss.getSheetByName(ABA_LOG) || ss.insertSheet(ABA_LOG), CAB_LOG);
      (body.punches || []).forEach(p => log.appendRow([new Date(), p.data, p.registro, p.hora,
        p.lat || '', p.lng || '', p.acc || '', p.dist || '',
        p.lat ? 'https://www.google.com/maps?q=' + p.lat + ',' + p.lng : (p.erro || 'sem localização'), p.origem || '']));
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doGet() { return json_({ ok: true, app: 'cartao-ponto' }); }

function cabecalho_(sh, cab) {
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold')
      .setBackground(AZUL).setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
    sh.setFrozenRows(1);
  }
  return sh;
}

function hm_(s) { // "8:07" → fração do dia
  const m = String(s || '').match(/^(-?)(\d+):(\d{2})$/);
  if (!m) return 0;
  const v = (Number(m[2]) * 60 + Number(m[3])) / 1440;
  return m[1] ? -v : v;
}

function nomeAba_(ano, mes) { return ano + '-' + String(mes + 1).padStart(2, '0') + ' ' + MESES[mes]; }

function abaMes_(ss, ano, mes) {
  const nome = nomeAba_(ano, mes);
  let sh = ss.getSheetByName(nome);
  if (sh) return sh;
  // posição: depois do Resumo, em ordem de data
  const meses = ss.getSheets().map(s => s.getName()).filter(n => /^\d{4}-\d{2} /.test(n));
  const pos = meses.filter(n => n < nome).length + 1;
  sh = ss.insertSheet(nome, Math.min(pos, ss.getSheets().length));
  cabecalho_(sh, CAB_MES);
  const n = new Date(ano, mes + 1, 0).getDate();
  const linhas = [], cores = [];
  for (let d = 1; d <= n; d++) {
    const dt = new Date(ano, mes, d), w = dt.getDay();
    linhas.push([String(d).padStart(2, '0') + '/' + String(mes + 1).padStart(2, '0') + '/' + ano, DIAS[w],
      '', '', '', '', 0, 0, 0, 0, 0, '', '', '', '']);
    cores.push(new Array(CAB_MES.length).fill(w === 0 || w === 6 ? VERMELHO : LINHA));
  }
  sh.getRange(2, 1, n, 2).setNumberFormat('@');
  sh.getRange(2, 3, n, 4).setNumberFormat('@');
  sh.getRange(2, 1, n, CAB_MES.length).setValues(linhas).setBackgrounds(cores);
  sh.getRange(2, 7, n, 5).setNumberFormat('[h]:mm');
  sh.getRange(2, 15, n, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, 1, n, 1).setFontWeight('bold');
  sh.setColumnWidth(12, 260);
  totais_(sh);
  resumo_(ss);
  return sh;
}

/** Quadro de totais à direita da aba do mês (regravado a cada envio, para corrigir abas antigas). */
function totais_(sh) {
  const n = sh.getLastRow() - 1;
  const L = Math.max(n + 1, 2);
  const tot = [['Horas Extras', `=SUM(H2:H${L})`], ['Horas Negativas', `=SUM(I2:I${L})`],
    ['Sub-Total', '=IF(R3-R4<0,"-","")&TEXT(ABS(R3-R4),"[h]:mm")'], ['Sábado', `=SUM(J2:J${L})`], ['Domingo', `=SUM(K2:K${L})`]];
  sh.getRange(3, 17, 5, 1).setValues(tot.map(t => [t[0]]));
  sh.getRange(3, 18, 5, 1).setNumberFormat('[h]:mm').setFormulas(tot.map(t => [t[1]]));
  sh.getRange(3, 17, 5, 1).setBackground(AZUL).setFontColor('#ffffff').setFontWeight('bold');
  sh.getRange(3, 18, 5, 1).setBackground(LINHA).setNumberFormat('[h]:mm').setHorizontalAlignment('right');
  sh.getRange(5, 18).setBackground('#34a853').setFontColor('#ffffff').setFontWeight('bold');
  sh.setColumnWidth(17, 130);
}

function gravaDia_(ss, d) {
  const [dd, mm, aaaa] = d.data.split('/').map(Number);
  const sh = abaMes_(ss, aaaa, mm - 1);
  const row = dd + 1;
  const w = new Date(aaaa, mm - 1, dd).getDay();
  const vazio = !d.p.some(Boolean) && !d.obs && !d.tipo;
  const cor = vazio ? (w === 0 || w === 6 ? VERMELHO : LINHA) : ({ red: VERMELHO, orange: LARANJA, norm: LINHA, aus: LILAS }[d.cls] || LINHA);
  sh.getRange(row, 3, 1, 4).setValues([[d.p[0] || '', d.p[1] || '', d.p[2] || '', d.p[3] || '']]);
  sh.getRange(row, 7, 1, 5).setValues([[hm_(d.total), hm_(d.extras), hm_(d.negativas), hm_(d.sabado), hm_(d.domingo)]]);
  sh.getRange(row, 12, 1, 3).setValues([[d.obs || '', d.mapa || '', d.manual ? 'Sim' : '']]);
  sh.getRange(row, 15).setValue(vazio ? '' : new Date());
  sh.getRange(row, 1, 1, CAB_MES.length).setBackground(cor).setFontColor('#000000');
  if (d.extrasMin > 0) sh.getRange(row, 8).setBackground('#34a853').setFontColor('#ffffff');
  if (d.negMin > 0) sh.getRange(row, 9).setBackground('#ff0000').setFontColor('#ffffff');
}

function resumo_(ss) {
  let sh = ss.getSheetByName(ABA_RESUMO);
  if (!sh) { sh = ss.insertSheet(ABA_RESUMO, 0); }
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearFormat();
  cabecalho_(sh, CAB_RESUMO);
  sh.getRange(1, 1, 1, CAB_RESUMO.length).setValues([CAB_RESUMO]).setFontWeight('bold')
    .setBackground(AZUL).setFontColor('#ffffff').setWrap(true);
  const meses = ss.getSheets().map(s => s.getName()).filter(n => /^\d{4}-\d{2} /.test(n)).sort();
  meses.forEach(n => totais_(ss.getSheetByName(n)));
  const linhas = meses.map((n, i) => {
    const r = i + 2, q = "'" + n + "'!";
    const ano = n.slice(0, 4);
    const primeira = meses.findIndex(x => x.slice(0, 4) === ano) + 2;
    return [n, `=${q}R3`, `=${q}R4`, `=IF(B${r}-C${r}<0,"-","")&TEXT(ABS(B${r}-C${r}),"[h]:mm")`, `=${q}R6`, `=${q}R7`,
      `=IF(SUM(B${primeira}:B${r})-SUM(C${primeira}:C${r})<0,"-","")&TEXT(ABS(SUM(B${primeira}:B${r})-SUM(C${primeira}:C${r})),"[h]:mm")`,
      `=COUNTIF(${q}L2:L32,"Férias*")`, `=COUNTIF(${q}L2:L32,"Folga*")`, `=COUNTIF(${q}L2:L32,"Consulta médica*")`, `=COUNTIF(${q}L2:L32,"Falta*")`];
  });
  if (linhas.length) {
    sh.getRange(2, 1, linhas.length, 1).setNumberFormat('@').setValues(linhas.map(l => [l[0]]));
    sh.getRange(2, 2, linhas.length, CAB_RESUMO.length - 1).setNumberFormat('0').setFormulas(linhas.map(l => l.slice(1)));
    sh.getRange(2, 1, linhas.length, CAB_RESUMO.length).setBackground(LINHA);
    sh.getRange(2, 2, linhas.length, 2).setNumberFormat('[h]:mm');
    sh.getRange(2, 5, linhas.length, 2).setNumberFormat('[h]:mm');
    sh.getRange(2, 7, linhas.length, 1).setFontWeight('bold');
  }
  sh.setColumnWidth(1, 120);
  sh.setColumnWidth(7, 170);
  sh.getRange(1, 8, Math.max(1, linhas.length + 1), 4).setHorizontalAlignment('center');
  if (ss.getSheets()[0].getName() !== ABA_RESUMO) { ss.setActiveSheet(sh); ss.moveActiveSheet(1); }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode pelo editor (escolha "atualizarResumo" e clique em Executar) para refazer o Resumo e os totais na hora. */
function atualizarResumo() { resumo_(SpreadsheetApp.getActiveSpreadsheet()); }
