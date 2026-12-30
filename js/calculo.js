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

// O ERP grava a coluna "Hora" como número com texto dentro (<v>15:30</v>), e a leitura viraria 15.
// Aqui essas células passam a ser texto, antes de abrir a planilha.
function corrigirHorasDoErp(buf) {
  try {
    const zip = XLSX.CFB.read(new Uint8Array(buf), { type: 'array' });
    let mudou = false;
    zip.FileIndex.forEach(f => {
      if (!/\.xml$/i.test(f.name) || !/sheet/i.test(f.name) || !f.content?.length) return;
      const xml = new TextDecoder().decode(new Uint8Array(f.content));
      const novo = xml.replace(/<c ((?:(?! t=)[^>])*)>(\s*<v>\d{1,2}:\d{2}(?::\d{2})?<\/v>)/g, '<c $1 t="str">$2');
      if (novo !== xml) { f.content = new TextEncoder().encode(novo); f.size = f.content.length; mudou = true; }
    });
    return mudou ? new Uint8Array(XLSX.CFB.write(zip, { fileType: 'zip', type: 'array' })) : buf;
  } catch { return buf; }
}

const vazio = v => v == null || String(v).trim() === '';

// Linhas que o ERP repete a cada página, depois do primeiro cabeçalho: vazias, "Dados Programação / Dados Realizado" e títulos das colunas.
function tipoRepetida(valores, cabecalho) {
  const t = valores.map(norm).filter(Boolean);
  if (!t.length) return 'vazia';
  if (t.every(x => x === 'dados programacao' || x === 'dados realizado')) return 'titulo';
  if (t.join('|') === cabecalho) return 'titulo';
  return null;
}

// Abre o arquivo, remove as linhas repetidas pelo ERP e devolve { grade, linhas, col, cab, ... }:
// grade = células da aba "dados" já limpa; linhas = cargas; col = posição das colunas; cab = linha dos títulos.
function lerPlanilha(buf, nome) {
  let wb;
  try {
    if (/\.csv$/i.test(nome)) {
      let s;
      try { s = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { s = new TextDecoder('windows-1252').decode(buf); }
      wb = XLSX.read(s, { type: 'string', raw: true });
    } else wb = XLSX.read(/\.xls[xm]$/i.test(nome) ? corrigirHorasDoErp(buf) : buf, { type: 'array', cellNF: true });
  } catch { throw Error('Não consegui abrir este arquivo. Confira se é uma planilha .xlsx, .xls ou .csv sem senha.'); }

  const aba = wb.SheetNames.find(n => norm(n) === 'dados') ?? wb.SheetNames[0], ws = wb.Sheets[aba];
  if (!ws || !ws['!ref']) throw Error('A planilha está vazia.');
  const fim = XLSX.utils.decode_range(ws['!ref']).e;
  const tudo = Array.from({ length: fim.r + 1 }, (_, r) => Array.from({ length: fim.c + 1 }, (_, c) => ws[XLSX.utils.encode_cell({ r, c })]));
  const valores = r => r.map(c => c?.v);

  const cab = tudo.slice(0, 30).findIndex(r => { const t = valores(r).map(norm); return ETAPAS.every(s => t.filter(x => x === s).length >= 2); });
  if (cab < 0) throw Error('Não encontrei os títulos esperados. A planilha precisa ter Início, Saída, Chegada Obra, Saída Obra e Ret. Central em “Dados Programação” e de novo em “Dados Realizado”.');
  const t = valores(tudo[cab]).map(norm), onde = s => t.indexOf(s), cabecalho = t.filter(Boolean).join('|');
  const col = { pedido: onde('pedido'), rps: onde('rps'), data: onde('programacao'), prog: ETAPAS.map(onde), real: ETAPAS.map(s => t.indexOf(s, onde(s) + 1)) };

  // Limpeza: vale só para as linhas abaixo do primeiro cabeçalho.
  let ultima = tudo.length;
  while (ultima > cab + 1 && valores(tudo[ultima - 1]).every(vazio)) ultima--; // sobras vazias no fim não contam
  const removidas = { vazia: 0, titulo: 0 };
  const grade = tudo.slice(0, ultima).filter((r, i) => {
    const tipo = i > cab ? tipoRepetida(valores(r), cabecalho) : null;
    if (tipo) removidas[tipo]++;
    return !tipo;
  });

  const linhas = [];
  grade.forEach((r, i) => {
    if (i <= cab || vazio(r[0]?.v)) return; // conta só linhas com a coluna A preenchida
    const g = c => r[c]?.v;
    linhas.push({ linha: i + 1, pedido: String(g(col.pedido) ?? ''), rps: String(g(col.rps) ?? ''), data: dataTexto(g(col.data)), prog: col.prog.map(c => minutos(g(c))), real: col.real.map(c => minutos(g(c))) });
  });
  if (!linhas.length) throw Error('A planilha tem os títulos, mas nenhuma carga preenchida abaixo deles.');
  return { grade, aba, linhas, col, cab: cab + 1, removidas: removidas.vazia + removidas.titulo };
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
