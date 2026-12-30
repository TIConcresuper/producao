/* Leitura da planilha "dados" e cálculo das diferenças e dos totais. */
const LIM_INICIO = 5;    // limite da aderência à programação, em minutos
const LIM_CHEGADA = 15;  // limite do índice de pontualidade, em minutos
const ETAPAS = ['inicio', 'saida', 'chegada obra', 'saida obra', 'ret. central'];

// Tira acentos, espaços das pontas e maiúsculas, para comparar textos.
const norm = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();

// Horário (texto "07:30" ou valor de hora do Excel) em minutos.
function minutos(v) {
  if (typeof v === 'number') return v * 1440;
  const m = /^\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$/.exec(v ?? '');
  return m ? +m[1] * 60 + +m[2] + (+m[3] || 0) / 60 : null;
}

function dataTexto(v) {
  if (typeof v !== 'number') return String(v ?? '');
  const d = new Date(Math.round((v - 25569) * 864e5));
  return isNaN(d) ? String(v) : d.toLocaleDateString('pt-BR', { timeZone: 'UTC', day: '2-digit', month: '2-digit', year: 'numeric' });
}

// Abre o arquivo e devolve { ws, linhas, col, cab }:
// ws = aba "dados"; col = posição das colunas; cab = linha dos títulos.
function lerPlanilha(buf, nome) {
  let wb;
  try {
    if (/\.csv$/i.test(nome)) {
      let s;
      try { s = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { s = new TextDecoder('windows-1252').decode(buf); }
      wb = XLSX.read(s, { type: 'string', raw: true });
    } else wb = XLSX.read(buf, { type: 'array', cellNF: true });
  } catch { throw Error('Não consegui abrir este arquivo. Confira se é uma planilha .xlsx, .xls ou .csv sem senha.'); }

  const aba = wb.SheetNames.find(n => norm(n) === 'dados') ?? wb.SheetNames[0], ws = wb.Sheets[aba];
  if (!ws || !ws['!ref']) throw Error('A aba “dados” está vazia.');
  const e = XLSX.utils.decode_range(ws['!ref']).e;
  const m = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, blankrows: true, range: { s: { r: 0, c: 0 }, e } });

  const cab = m.slice(0, 30).findIndex(r => { const t = Array.from(r || [], norm); return ETAPAS.every(s => t.filter(x => x === s).length >= 2); });
  if (cab < 0) throw Error('Não encontrei os títulos esperados. A planilha precisa ter Início, Saída, Chegada Obra, Saída Obra e Ret. Central em “Dados Programação” e de novo em “Dados Realizado”.');
  const t = Array.from(m[cab], norm), onde = s => t.indexOf(s);
  const col = { pedido: onde('pedido'), rps: onde('rps'), data: onde('programacao'), prog: ETAPAS.map(onde), real: ETAPAS.map(s => t.indexOf(s, onde(s) + 1)) };

  const linhas = [];
  m.forEach((r, i) => {
    if (i <= cab || !r || r[0] == null || r[0] === '') return; // conta só linhas com a coluna A preenchida
    const g = c => (c < 0 ? '' : r[c]);
    linhas.push({ linha: i + 1, pedido: String(g(col.pedido) ?? ''), rps: String(g(col.rps) ?? ''), data: dataTexto(g(col.data)), prog: col.prog.map(c => minutos(r[c])), real: col.real.map(c => minutos(r[c])) });
  });
  if (!linhas.length) throw Error('A planilha tem os títulos, mas nenhuma carga preenchida abaixo deles.');
  return { ws, aba, linhas, col, cab: cab + 1 };
}

// Diferença = realizado - programado, arredondada para minutos.
function calcular(linhas) {
  let anterior = '';
  const cargas = linhas.map(l => {
    const dif = l.prog.map((p, i) => { if (p == null || l.real[i] == null) return null; const d = l.real[i] - p; return Math.sign(d) * Math.round(Math.abs(d) + 1e-6) || 0; });
    const ok = dif.filter(x => x != null), r = l.real.filter(x => x != null), chave = l.real.slice(1).join();
    const repetido = l.real.slice(1).every(x => x != null) && chave === anterior;
    anterior = chave;
    return { ...l, dif, total: ok.length ? ok.reduce((a, b) => a + b, 0) : null, falta: ok.length < 5, foraOrdem: r.some((x, i) => i && x < r[i - 1]), repetido };
  });
  const conta = f => cargas.filter(f).length, n = cargas.length;
  const bloco = (titulo, nome, lim, i) => {
    const pos = conta(c => c.dif[i] != null && c.dif[i] <= lim), neg = conta(c => c.dif[i] > lim);
    return { titulo, nome, lim, pos, neg, sem: n - pos - neg };
  };
  return {
    cargas, n,
    blocos: [bloco('Aderência à programação', 'Aderência a Prog.', LIM_INICIO, 0), bloco('Índice de pontualidade', 'Pontualidade', LIM_CHEGADA, 2)],
    conferir: conta(c => c.foraOrdem || c.repetido),
  };
}
