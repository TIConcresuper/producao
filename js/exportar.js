/* Monta o Excel baixado: "dados" (a planilha importada), "Diferenças" e "Totais", com fórmulas. */
const COR = { verde: 'FF1E664A', verdeEsc: 'FF134632', verdeCl: 'FFE4F0EA', amarelo: 'FFF4A712', cinza: 'FF9D9C9C', sup: 'FFF7F7F5', borda: 'FFDCDCD7', txt: 'FF232B2E', muted: 'FF5F676B', verm: 'FFC0392B', branco: 'FFFFFFFF' };
const letra = i => XLSX.utils.encode_col(i);
const fundo = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } });
const fonte = (size, cor = COR.txt, bold = false, extra) => ({ name: 'Segoe UI', size, color: { argb: cor }, bold, ...extra });

// Aba "dados": um arquivo já limpo mantém a formatação original.
// Quando houve linhas removidas (arquivo direto do ERP), a aba é recriada, limpa e formatada.
async function abaDados(cur) {
  if (!cur.removidas && /\.xls[xm]$/i.test(cur.nome)) {
    try {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(cur.buf);
      const ws = wb.getWorksheet(cur.aba);
      if (ws) {
        wb.worksheets.filter(s => s !== ws).forEach(s => wb.removeWorksheet(s.id));
        wb.definedNames.model = [];
        ws.name = 'dados';
        ws.state = 'visible';
        return wb;
      }
    } catch (e) { console.warn('Recriando a aba dados', e); }
  }
  const { grade, col, cab } = cur, wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('dados', { views: [{ state: 'frozen', ySplit: cab }] });
  grade.forEach((r, i) => r.forEach((c, j) => {
    if (vazio(c?.v) || (i === cab - 2 && norm(c.v).startsWith('dados '))) return;
    const d = ws.getCell(i + 1, j + 1);
    d.value = c.v;
    d.font = { name: 'Arial', size: i === 0 && cab > 1 ? 14 : 8, bold: i < cab };
    d.alignment = { horizontal: 'left' };
    if (c.z && c.z !== 'General') d.numFmt = c.z;
  }));
  // "Dados Programação" e "Dados Realizado" ficam em cima das próprias colunas
  if (cab > 1) [['Dados Programação', col.prog], ['Dados Realizado', col.real]].forEach(([texto, c]) => {
    const x = ws.getCell(cab - 1, c[0] + 1);
    x.value = texto; x.font = { name: 'Arial', size: 8, bold: true }; x.alignment = { horizontal: 'left' };
    if (c[4] - c[0] === 4) ws.mergeCells(cab - 1, c[0] + 1, cab - 1, c[4] + 1);
  });
  grade[cab - 1].forEach((c, j) => { ws.getColumn(j + 1).width = Math.max(6.5, String(c?.v ?? '').length + 2.5); });
  if (col.data >= 0) ws.getColumn(col.data + 1).width = 13.7;
  ws.autoFilter = { from: { row: cab, column: 1 }, to: { row: grade.length, column: grade[cab - 1].length } };
  return wb;
}

function abaDiferencas(wb, cur) {
  const ws = wb.addWorksheet('Diferenças', { views: [{ state: 'frozen', ySplit: 3, showGridLines: false }], properties: { tabColor: { argb: COR.amarelo } } });
  const tit = ['Pedido', 'RPS', 'Programação', 'Dif. Início (min)', 'Dif. Saída (min)', 'Dif. Chegada Obra (min)', 'Dif. Saída Obra (min)', 'Dif. Ret. Central (min)', 'Total das Diferenças (min)'];
  [11, 11, 14, 13, 13, 16, 15, 16, 17].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  for (let c = 1; c <= 9; c++) { ws.getCell(1, c).fill = fundo(COR.amarelo); ws.getCell(2, c).fill = fundo(COR.sup); }
  ws.getCell('A1').value = 'Diferenças: programado x realizado, em minutos';
  ws.getCell('A1').font = fonte(14, COR.verdeEsc, true);
  ws.getCell('A2').value = 'Realizado menos programado. Positivo é atraso, negativo é adiantamento e vazio indica falta de um dos horários.';
  ws.getCell('A2').font = fonte(9, COR.muted);
  ws.getRow(1).height = 28; ws.getRow(2).height = 18; ws.getRow(3).height = 34;
  ws.getCell('A1').alignment = ws.getCell('A2').alignment = { vertical: 'middle' };
  tit.forEach((t, i) => Object.assign(ws.getCell(3, i + 1), { value: t, font: fonte(10, COR.branco, true), fill: fundo(COR.verde), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true } }));
  const linha = { bottom: { style: 'thin', color: { argb: COR.borda } } }, { col } = cur;
  cur.cargas.forEach((c, k) => {
    const r = k + 4, ref = i => `dados!${letra(i)}${c.linha}`;
    const id = [[col.pedido, c.pedido], [col.rps, c.rps], [col.data, c.data]].map(([i, v]) => {
      if (i < 0) return null;
      const bruto = cur.grade[c.linha - 1][i]?.v;
      return bruto == null ? null : { formula: ref(i), result: bruto };
    });
    const dif = c.dif.map((v, i) => { const p = ref(col.prog[i]), q = ref(col.real[i]); return { formula: `IF(OR(${p}="",${q}=""),"",IFERROR(ROUND((${q}-${p})*1440,0),""))`, result: v ?? '' }; });
    [...id, ...dif, { formula: `IF(COUNT(D${r}:H${r})=0,"",SUM(D${r}:H${r}))`, result: c.total ?? '' }].forEach((v, i) => {
      const x = ws.getCell(r, i + 1);
      x.value = v; x.font = fonte(10, COR.txt, i === 8); x.alignment = { horizontal: 'center' }; x.border = linha;
      x.numFmt = i === 2 ? 'dd/mm/yyyy' : i > 2 ? '0' : 'General';
      if (k % 2) x.fill = fundo(COR.sup);
    });
  });
  const fim = cur.n + 3;
  ws.autoFilter = `A3:I${fim}`;
  [['D', LIM_INICIO], ['F', LIM_CHEGADA]].forEach(([l, lim], i) => ws.addConditionalFormatting({ ref: `${l}4:${l}${fim}`, rules: [{ type: 'expression', priority: i + 1, formulae: [`AND(ISNUMBER(${l}4),${l}4>${lim})`], style: { font: { color: { argb: COR.verm }, bold: true } } }] }));
  ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:3' };
}

// Aba "Totais": 52 colunas estreitas (B a BA) formam os cartões e as barras.
function abaTotais(wb, cur, emblema) {
  const ws = wb.addWorksheet('Totais', { views: [{ showGridLines: false }], properties: { tabColor: { argb: COR.verde } } });
  for (let c = 1; c <= 54; c++) ws.getColumn(c).width = 2.8;
  const alt = (r, h) => { ws.getRow(r).height = h; };
  const faixa = (r, a, b, est) => { for (let c = a; c <= b; c++) Object.assign(ws.getCell(r, c), est); };
  const area = (r, a, b, valor, est) => { faixa(r, a, b, est); ws.mergeCells(r, a, r, b); ws.getCell(r, a).value = valor; };
  const meio = (horizontal, indent = 0) => ({ horizontal, vertical: 'middle', indent });

  // Cabeçalho
  for (const r of [1, 2, 3, 4]) faixa(r, 1, 54, { fill: fundo(COR.amarelo) });
  faixa(5, 1, 54, { fill: fundo(COR.verde) });
  [8, 28, 20, 8, 4, 14].forEach((h, i) => alt(i + 1, h));
  area(2, 8, 53, cur.titulo, { fill: fundo(COR.amarelo), font: fonte(18, COR.verdeEsc, true), alignment: { ...meio('left'), shrinkToFit: true } });
  area(3, 8, 53, 'Assertividade: programação x produção. Gerado em ' + new Date().toLocaleDateString('pt-BR'), { fill: fundo(COR.amarelo), font: fonte(10, 'FF1B2124'), alignment: meio('left') });
  if (emblema) ws.addImage(wb.addImage({ buffer: emblema, extension: 'png' }), { tl: { col: 1.5, row: 1 }, ext: { width: 62, height: 62 } });

  // Indicadores
  const T = '$B$8', pct = (a, n) => (n ? a / n : 0), [ad, po] = cur.blocos;
  [[2, 17, 'TOTAL DE CARGAS', { formula: 'COUNTA(dados!A' + (cur.cab + 1) + ':A1048576)', result: cur.n }, 'Linhas preenchidas em “dados”', COR.cinza, '#,##0'],
   [20, 35, 'ADERÊNCIA À PROGRAMAÇÃO', { formula: 'R16', result: pct(ad.pos, cur.n) }, `Início até ${LIM_INICIO} min após o programado`, COR.verde, '0.00%'],
   [38, 53, 'ÍNDICE DE PONTUALIDADE', { formula: 'AS16', result: pct(po.pos, cur.n) }, `Chegada na obra até ${LIM_CHEGADA} min após o programado`, COR.amarelo, '0.00%'],
  ].forEach(([a, b, nome, valor, nota, cor, fmt]) => {
    area(7, a, b, nome, { fill: fundo(COR.sup), font: fonte(10, COR.muted, true), alignment: meio('left', 1) });
    area(8, a, b, valor, { fill: fundo(COR.sup), font: fonte(28, COR.txt, true), alignment: meio('left', 1), numFmt: fmt });
    area(9, a, b, nota, { fill: fundo(COR.sup), font: fonte(9, COR.muted), alignment: meio('left', 1) });
    for (const r of [7, 8, 9]) ws.getCell(r, a).border = { left: { style: 'thick', color: { argb: cor } } };
  });
  [22, 44, 20, 16].forEach((h, i) => alt(i + 7, h));

  // Painéis: título, barra e tabela
  const linha = { bottom: { style: 'thin', color: { argb: COR.borda } } };
  [[2, ad, 'D'], [29, po, 'F']].forEach(([a, b, l], j) => {
    const z = a + 24, v = a + 16, V = letra(v - 1), R = `'Diferenças'!$${l}$4:$${l}$1048576`;
    area(11, a, z, b.titulo.toUpperCase(), { fill: fundo(COR.verde), font: fonte(12, COR.branco, true), alignment: meio('left', 1) });
    faixa(13, a, z, { fill: fundo('FFEEEEEA') });
    const ini = letra(a - 1), k = `COLUMN(${ini}13)-${a - 1}`;
    const cor = (f, c, p) => ({ type: 'expression', priority: 10 + j * 3 + p, formulae: [f], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: c } } } });
    ws.addConditionalFormatting({ ref: `${ini}13:${letra(z - 1)}13`, rules: [
      cor(`${k}<=ROUND($${V}$16*25,0)`, COR.verde, 0),
      cor(`${k}<=ROUND(($${V}$16+$${V}$18)*25,0)`, COR.verm, 1),
      cor(`${T}>0`, COR.cinza, 2)] });
    const itens = [
      [`Total de Cargas menores que ${b.lim}min`, { formula: `COUNTIF(${R},"<=${b.lim}")`, result: b.pos }, COR.verde],
      [`% de ${b.nome} Positiva`, { formula: `IF(${T}=0,0,${V}15/${T})`, result: pct(b.pos, cur.n) }],
      [`Total de Cargas maiores que ${b.lim}min`, { formula: `COUNTIF(${R},">${b.lim}")`, result: b.neg }, COR.verm],
      [`% de ${b.nome} Negativa`, { formula: `IF(${T}=0,0,${V}17/${T})`, result: pct(b.neg, cur.n) }],
      ['Cargas sem horário para calcular', { formula: `${T}-${V}15-${V}17`, result: b.sem }, COR.cinza]];
    itens.forEach(([nome, valor, marca], i) => {
      const r = 15 + i, p = i === 1 || i === 3, f = p ? { fill: fundo(i === 1 ? COR.verdeCl : 'FFFBE7E4') } : {}, tom = p ? (i === 1 ? COR.verde : COR.verm) : i === 4 ? COR.muted : COR.txt;
      area(r, a, v - 1, marca ? { richText: [{ text: '■  ', font: fonte(11, marca) }, { text: nome, font: fonte(11, tom) }] } : nome, { font: fonte(11, tom, p), alignment: meio('left', 1), border: linha, ...f });
      area(r, v, z, valor, { font: fonte(p ? 15 : 11, tom, p), alignment: meio('right', 1), border: linha, numFmt: p ? '0.00%' : '#,##0', ...f });
    });
  });
  [28, 8, 24, 8, 24, 28, 24, 28, 24, 12].forEach((h, i) => alt(i + 11, h));
  area(21, 2, 53, '“Menores que” inclui o próprio limite e as cargas adiantadas. Os números são calculados a partir das abas “dados” e “Diferenças”.', { font: fonte(9, COR.muted), alignment: meio('left') });
  ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true, printArea: 'A$1:BB$21' };
}

async function gerarExcel(cur) {
  const wb = await abaDados(cur);
  let emblema = null;
  try { const r = await fetch('img/emblema.png'); if (r.ok) emblema = await r.arrayBuffer(); } catch { /* segue sem o emblema */ }
  abaDiferencas(wb, cur);
  abaTotais(wb, cur, emblema);
  wb.views = [{ activeTab: 2, firstSheet: 0, visibility: 'visible' }]; // abre direto em "Totais"
  wb.worksheets.forEach((s, i) => { if (s.views?.length) s.views = s.views.map(v => ({ ...v, tabSelected: i === 2 })); });
  return new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
