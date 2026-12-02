/**
 * Cartão Ponto → Planilha Google
 * Cole este código em Extensões → Apps Script da planilha e implante como "App da Web".
 * Troque o TOKEN abaixo por uma senha sua e use a mesma senha nos Ajustes do app.
 *
 * A planilha fica organizada assim (um único link para a empresa):
 *   Resumo           → uma linha por mês, com totais, saldo acumulado do ano e dias de ausência
 *   2026, 2027, ...  → uma aba por ano; dentro dela, um bloco por mês que abre e fecha (botão + / −)
 *   Registros (log)  → cada batida, com a hora em que chegou ao Google e a localização
 *
 * Todas as fórmulas usam só ":" e "-" (sem vírgula nem ponto e vírgula),
 * então funcionam com a planilha em português ou em inglês.
 */
const TOKEN = 'TROQUE-ESTA-SENHA';

const ABA_RESUMO = 'Resumo';
const ABA_LOG = 'Registros (log)';
const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
const DIAS = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb'];
const CAB_MES = ['Data', 'Dia', 'Entrada', 'Saída Intervalo', 'Retorno Intervalo', 'Saída', 'Total Horas',
  'Horas Extras', 'Horas Negativas', 'Sábado', 'Domingo', 'Observações', 'Localização', 'Editado à mão', 'Atualizado em'];
const CAB_LOG = ['Recebido em (servidor)', 'Data', 'Registro', 'Hora', 'Latitude', 'Longitude', 'Precisão (m)',
  'Distância do local (m)', 'Mapa', 'Origem'];
const CAB_RESUMO = ['Mês', 'Horas Extras', 'Horas Negativas', 'Sub-Total', 'Sábado', 'Domingo', 'Saldo acumulado no ano',
  'Férias (dias)', 'Folgas (dias)', 'Consultas / atestados (dias)', 'Faltas (dias)'];
const AZUL = '#4f81bd', AZUL_ESCURO = '#2f5687', LINHA = '#dce6f1', VERMELHO = '#f4c7c3', LARANJA = '#fce8b2', LILAS = '#d9d2e9', TOTAL = '#c9daf8';
const NC = CAB_MES.length;
const BLOCO = 36; // linhas por mês: título, cabeçalho, 31 dias, totais, sub-total, linha em branco

// Linhas do bloco de um mês (1 = primeira linha da aba)
const inicio_ = m => 1 + m * BLOCO;           // título do mês
const linhaDia_ = (m, d) => inicio_(m) + 1 + d; // dia 1 fica 2 linhas abaixo do título
const linhaTotal_ = m => inicio_(m) + 33;
const linhaSub_ = m => inicio_(m) + 34;

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.token !== TOKEN) return json_({ ok: false, error: 'senha' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss.getSpreadsheetLocale() !== 'pt_BR') ss.setSpreadsheetLocale('pt_BR');
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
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

/** Rode pelo editor (escolha a função e clique em Executar) para refazer o Resumo na hora. */
function atualizarResumo() { resumo_(SpreadsheetApp.getActiveSpreadsheet()); }

/** Rode pelo editor depois de reenviar os dias pelo app: apaga as abas antigas de um mês só ("2026-11 Nov") e "Dias trabalhados". */
function apagarAbasAntigas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheets().filter(s => /^\d{4}-\d{2} /.test(s.getName()) || s.getName() === 'Dias trabalhados')
    .forEach(s => ss.deleteSheet(s));
  resumo_(ss);
}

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

/** Aba do ano, com os 12 meses montados de uma vez. */
function abaAno_(ss, ano) {
  const nome = String(ano);
  let sh = ss.getSheetByName(nome);
  if (sh) return sh;
  const anos = ss.getSheets().map(s => s.getName()).filter(n => /^\d{4}$/.test(n));
  sh = ss.insertSheet(nome, Math.min(1 + anos.filter(n => n < nome).length, ss.getSheets().length));
  const total = 12 * BLOCO;
  if (sh.getMaxRows() < total) sh.insertRowsAfter(sh.getMaxRows(), total - sh.getMaxRows());
  if (sh.getMaxColumns() < NC) sh.insertColumnsAfter(sh.getMaxColumns(), NC - sh.getMaxColumns());

  const vals = [], cores = [], fontes = [], pesos = [];
  const linha = (v, c, f, p) => { vals.push(v); cores.push(new Array(NC).fill(c)); fontes.push(new Array(NC).fill(f || '#000000')); pesos.push(new Array(NC).fill(p || 'normal')); };
  const vazio = () => new Array(NC).fill('');
  for (let m = 0; m < 12; m++) {
    const n = new Date(ano, m + 1, 0).getDate();
    const t = vazio(); t[0] = MESES[m] + ' ' + ano; linha(t, AZUL_ESCURO, '#ffffff', 'bold');
    linha(CAB_MES.slice(), AZUL, '#ffffff', 'bold');
    for (let d = 1; d <= 31; d++) {
      const r = vazio();
      if (d <= n) {
        const w = new Date(ano, m, d).getDay();
        r[0] = String(d).padStart(2, '0') + '/' + String(m + 1).padStart(2, '0') + '/' + ano; r[1] = DIAS[w];
        for (let c = 6; c <= 10; c++) r[c] = 0;
        linha(r, w === 0 || w === 6 ? VERMELHO : LINHA);
      } else linha(r, '#ffffff');
    }
    const a = linhaDia_(m, 1), b = linhaDia_(m, 31);
    const tot = vazio(); tot[0] = 'Totais de ' + MESES[m];
    ['G', 'H', 'I', 'J', 'K'].forEach((col, i) => tot[6 + i] = `=SUM(${col}${a}:${col}${b})`);
    linha(tot, TOTAL, '#000000', 'bold');
    const sub = vazio(); sub[0] = 'Sub-total (extras − negativas)'; sub[7] = `=H${linhaTotal_(m)}-I${linhaTotal_(m)}`;
    linha(sub, TOTAL, '#000000', 'bold');
    linha(vazio(), '#ffffff');
  }
  const rg = sh.getRange(1, 1, total, NC);
  rg.setNumberFormat('@');
  for (let m = 0; m < 12; m++) {
    sh.getRange(linhaDia_(m, 1), 7, 31, 5).setNumberFormat('[h]:mm');
    sh.getRange(linhaTotal_(m), 7, 2, 5).setNumberFormat('[h]:mm');
    sh.getRange(linhaDia_(m, 1), 15, 31, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  }
  rg.setValues(vals).setBackgrounds(cores).setFontColors(fontes).setFontWeights(pesos).setVerticalAlignment('middle');
  for (let m = 0; m < 12; m++) {
    sh.getRange(linhaDia_(m, 1), 1, 31, 1).setFontWeight('bold');
    sh.getRange(inicio_(m) + 1, 1, 1, NC).setWrap(true);
  }
  // esconde as linhas de dias que não existem (ex.: 30 e 31 de fevereiro)
  for (let m = 0; m < 12; m++) {
    const n = new Date(ano, m + 1, 0).getDate();
    if (n < 31) sh.hideRows(linhaDia_(m, n + 1), 31 - n);
  }
  // grupos que abrem e fecham: o botão fica na linha do título do mês
  sh.setRowGroupControlPosition(SpreadsheetApp.GroupControlTogglePosition.BEFORE);
  const hoje = new Date();
  for (let m = 0; m < 12; m++) {
    sh.getRange(inicio_(m) + 1, 1, 34, 1).shiftRowGroupDepth(1);
    const atual = hoje.getFullYear() === ano && hoje.getMonth() === m;
    if (!atual) sh.getRowGroup(inicio_(m) + 1, 1).collapse();
  }
  sh.setColumnWidth(1, 200);
  sh.setColumnWidth(12, 260);
  return sh;
}

function gravaDia_(ss, d) {
  const [dd, mm, aaaa] = d.data.split('/').map(Number);
  const sh = abaAno_(ss, aaaa);
  const m = mm - 1, row = linhaDia_(m, dd);
  const w = new Date(aaaa, m, dd).getDay();
  const vazio = !d.p.some(Boolean) && !d.obs && !d.tipo;
  const cor = vazio ? (w === 0 || w === 6 ? VERMELHO : LINHA) : ({ red: VERMELHO, orange: LARANJA, norm: LINHA, aus: LILAS }[d.cls] || LINHA);
  sh.getRange(row, 3, 1, 4).setValues([[d.p[0] || '', d.p[1] || '', d.p[2] || '', d.p[3] || '']]);
  sh.getRange(row, 7, 1, 5).setValues([[hm_(d.total), hm_(d.extras), hm_(d.negativas), hm_(d.sabado), hm_(d.domingo)]]);
  sh.getRange(row, 12, 1, 3).setValues([[d.obs || '', d.mapa || '', d.manual ? 'Sim' : '']]);
  sh.getRange(row, 15).setValue(vazio ? '' : new Date());
  sh.getRange(row, 1, 1, NC).setBackground(cor).setFontColor('#000000');
  if (d.extrasMin > 0) sh.getRange(row, 8).setBackground('#34a853').setFontColor('#ffffff');
  if (d.negMin > 0) sh.getRange(row, 9).setBackground('#ff0000').setFontColor('#ffffff');
}

function resumo_(ss) {
  let sh = ss.getSheetByName(ABA_RESUMO);
  if (!sh) sh = ss.insertSheet(ABA_RESUMO, 0);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearFormat();
  sh.getRange(1, 1, 1, CAB_RESUMO.length).setValues([CAB_RESUMO]).setFontWeight('bold')
    .setBackground(AZUL).setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  const hoje = new Date();
  const anos = ss.getSheets().map(s => s.getName()).filter(n => /^\d{4}$/.test(n)).sort();
  const nomes = [], formulas = [], contagens = [];
  anos.forEach(nome => {
    const ano = Number(nome), aba = ss.getSheetByName(nome), q = "'" + nome + "'!";
    const tudo = aba.getRange(1, 1, 12 * BLOCO, NC).getDisplayValues();
    const primeira = nomes.length + 2;
    for (let m = 0; m < 12; m++) {
      const dias = tudo.slice(linhaDia_(m, 1) - 1, linhaDia_(m, 31));
      const temDado = dias.some(r => r[2] || r[5] || r[11]);
      const passou = ano < hoje.getFullYear() || (ano === hoje.getFullYear() && m <= hoje.getMonth());
      if (!temDado && !passou) continue;
      const r = nomes.length + 2, t = linhaTotal_(m);
      nomes.push([MESES[m] + ' ' + ano]);
      formulas.push([`=${q}H${t}`, `=${q}I${t}`, `=B${r}-C${r}`, `=${q}J${t}`, `=${q}K${t}`, `=SUM(B$${primeira}:B${r})-SUM(C$${primeira}:C${r})`]);
      const obs = dias.map(x => String(x[11]));
      const conta = pre => obs.filter(o => o.indexOf(pre) === 0).length;
      contagens.push([conta('Férias'), conta('Folga'), conta('Consulta médica'), conta('Falta')]);
    }
  });
  if (nomes.length) {
    const n = nomes.length;
    sh.getRange(2, 1, n, 1).setNumberFormat('@').setValues(nomes);
    sh.getRange(2, 2, n, 6).setNumberFormat('[h]:mm').setFormulas(formulas);
    sh.getRange(2, 8, n, 4).setNumberFormat('0').setValues(contagens).setHorizontalAlignment('center');
    sh.getRange(2, 1, n, CAB_RESUMO.length).setBackground(LINHA);
    sh.getRange(2, 7, n, 1).setFontWeight('bold');
  }
  sh.setColumnWidth(1, 140);
  sh.setColumnWidth(7, 170);
  if (ss.getSheets()[0].getName() !== ABA_RESUMO) { ss.setActiveSheet(sh); ss.moveActiveSheet(1); }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
