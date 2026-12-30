/* Tela: importar, pedir o título, mostrar os totais e a tabela, baixar o Excel. */
{
  const $ = i => document.getElementById(i), PAG = 50;
  const TIT = ['Linha', 'Pedido', 'RPS', 'Programação', 'Dif. Início (min)', 'Dif. Saída (min)', 'Dif. Chegada Obra (min)', 'Dif. Saída Obra (min)', 'Dif. Ret. Central (min)', 'Total das Diferenças (min)'];
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
  const num = n => n.toLocaleString('pt-BR');
  const pct = (a, b) => (b ? (a / b) * 100 : 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + '%';
  let cur = null, espera = null, ordem = { c: 0, d: 1 }, pag = 0, downloads = null;

  /* Última importação, guardada só neste navegador (IndexedDB). */
  const banco = (modo, f) => new Promise((ok, no) => {
    const a = indexedDB.open('assertividade', 1);
    a.onupgradeneeded = () => a.result.createObjectStore('importacao');
    a.onerror = () => no(a.error);
    a.onsuccess = () => { const t = a.result.transaction('importacao', modo), r = f(t.objectStore('importacao')); t.oncomplete = () => { a.result.close(); ok(r.result); }; t.onerror = () => no(t.error); };
  });
  const guardar = () => banco('readwrite', s => s.put({ titulo: cur.titulo, nome: cur.nome, buf: cur.buf }, 'atual')).catch(() => {});

  const erro = t => { $('err').textContent = t; $('err').hidden = !t; };
  let relogio;
  const aviso = t => { $('toast').textContent = t; $('toast').hidden = false; clearTimeout(relogio); relogio = setTimeout(() => { $('toast').hidden = true; }, 5000); };

  /* Importar */
  async function importar(arq) {
    if (!arq) return;
    erro('');
    try {
      const buf = await arq.arrayBuffer();
      pedirTitulo({ nome: arq.name, buf, ...lerPlanilha(buf, arq.name) });
    } catch (x) { erro(x.message + (cur ? ' Os números abaixo continuam sendo os da importação anterior.' : '')); }
  }
  const resumo = p => `${num(p.linhas.length)} cargas` + (p.removidas ? `. ${num(p.removidas)} linhas vazias ou de cabeçalho repetido foram removidas.` : '');
  function pedirTitulo(p) {
    espera = p;
    $('dt').textContent = p.editar ? 'Editar título' : 'Dê um título a esta importação';
    $('tn').textContent = `${p.nome}: ${resumo(p)}`;
    $('ts').textContent = p.editar ? 'Salvar título' : 'Concluir importação';
    $('ti').value = p.titulo || ''; $('te').hidden = true;
    if (!$('dlg').open) $('dlg').showModal();
    $('ti').focus();
  }
  $('tf').onsubmit = e => {
    e.preventDefault();
    const t = $('ti').value.trim();
    if (!t) { $('te').hidden = false; $('ti').focus(); return; }
    const p = espera; $('dlg').close();
    mostrar({ ...p, titulo: t, editar: false }); guardar();
  };
  $('ti').oninput = () => { $('te').hidden = true; };
  $('tc').onclick = () => $('dlg').close();

  /* Mostrar resultados */
  function mostrar(p) {
    cur = { ...p, ...calcular(p.linhas) }; pag = 0; ordem = { c: 0, d: 1 }; $('q').value = ''; $('flt').value = 'all'; erro('');
    $('st').textContent = cur.titulo;
    $('sub').textContent = cur.exemplo ? 'Importe a sua planilha para ver os números reais.' : `${cur.nome}: ${resumo(cur)}`;
    $('empty').hidden = $('demo').hidden = true; $('res').hidden = $('clear').hidden = false;
    $('ren').hidden = !!cur.exemplo; botaoBaixar();
    const [a, p2] = cur.blocos;
    $('kpis').innerHTML = `<div class="card kpi c"><span class="n">${num(cur.n)}</span><span class="l">Total de cargas</span></div>
      <div class="card kpi"><span class="n">${pct(a.pos, cur.n)}</span><span class="l">Aderência à programação</span></div>
      <div class="card kpi y"><span class="n">${pct(p2.pos, cur.n)}</span><span class="l">Índice de pontualidade</span></div>
      <button type="button" class="card kpi r" id="conf" title="Horários realizados fora de ordem ou iguais aos da carga anterior. Clique para ver."><span class="n">${num(cur.conferir)}</span><span class="l">Cargas com horários a conferir</span></button>`;
    $('conf').onclick = () => { $('q').value = ''; $('flt').value = 'sus'; pag = 0; tabela(); $('dif').scrollIntoView(); };
    $('two').innerHTML = cur.blocos.map(b => {
      const w = x => (x ? `style="width:${(x / cur.n) * 100}%"` : 'hidden');
      return `<div class="card"><h2>${b.titulo}</h2><div class="pbar" role="img" aria-label="${pct(b.pos, cur.n)} positiva e ${pct(b.neg, cur.n)} negativa"><i class="pos" ${w(b.pos)}></i><i class="ng" ${w(b.neg)}></i><i class="nd" ${w(b.sem)}></i></div><table>
        <tr><td><span class="sw pos"></span>Total de Cargas menores que ${b.lim}min</td><td>${num(b.pos)}</td></tr><tr class="pc"><td>% de ${b.nome} Positiva</td><td>${pct(b.pos, cur.n)}</td></tr>
        <tr><td><span class="sw ng"></span>Total de Cargas maiores que ${b.lim}min</td><td>${num(b.neg)}</td></tr><tr class="pc"><td>% de ${b.nome} Negativa</td><td>${pct(b.neg, cur.n)}</td></tr>
        <tr><td><span class="sw nd"></span>Cargas sem horário para calcular</td><td>${num(b.sem)}</td></tr></table></div>`;
    }).join('');
    tabela();
  }

  /* Tabela de diferenças */
  const valores = c => [c.linha, c.pedido, c.rps, c.data, ...c.dif, c.total];
  function lista() {
    const q = norm($('q').value), ini = c => c.dif[0], che = c => c.dif[2];
    const f = { all: () => true, a1: c => ini(c) != null && ini(c) <= LIM_INICIO, a0: c => ini(c) > LIM_INICIO, p1: c => che(c) != null && che(c) <= LIM_CHEGADA, p0: c => che(c) > LIM_CHEGADA, nd: c => c.falta, sus: c => c.foraOrdem || c.repetido }[$('flt').value];
    const chave = v => (ordem.c === 3 ? String(v).split('/').reverse().join('') : ordem.c < 3 && v !== '' && !isNaN(v) ? +v : v);
    return cur.cargas.filter(c => f(c) && (!q || [c.pedido, c.rps, c.data].some(x => norm(x).includes(q)))).sort((a, b) => {
      const x = chave(valores(a)[ordem.c]), y = chave(valores(b)[ordem.c]);
      if (x == null || y == null) return (x == null) - (y == null);
      return (x < y ? -1 : x > y ? 1 : 0) * ordem.d || a.linha - b.linha;
    });
  }
  function tabela() {
    const L = lista(), pags = Math.max(1, Math.ceil(L.length / PAG)); pag = Math.min(pag, pags - 1);
    $('hd').innerHTML = TIT.map((t, i) => `<th aria-sort="${ordem.c === i ? (ordem.d > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" data-c="${i}">${t}${ordem.c === i ? (ordem.d > 0 ? ' ↑' : ' ↓') : ''}</button></th>`).join('');
    $('tb').innerHTML = L.slice(pag * PAG, pag * PAG + PAG).map(c => {
      const m = [c.foraOrdem && 'Horários realizados fora de ordem.', c.repetido && 'Horários iguais aos da carga anterior.'].filter(Boolean).join(' ');
      return `<tr${m ? ` class="conf" title="${m}"` : ''}>` + valores(c).map((v, i) => `<td${(i === 4 && v > LIM_INICIO) || (i === 6 && v > LIM_CHEGADA) ? ' class="late"' : ''}>${v == null ? '–' : esc(v)}</td>`).join('') + '</tr>';
    }).join('') || '<tr><td colspan="10" style="text-align:left">Nenhuma carga com esse filtro.</td></tr>';
    $('pi').textContent = L.length ? `${num(pag * PAG + 1)} a ${num(Math.min(L.length, (pag + 1) * PAG))} de ${num(L.length)} cargas` : '0 cargas';
    $('prev').disabled = !pag; $('next').disabled = pag >= pags - 1;
  }
  $('q').oninput = $('flt').onchange = () => { pag = 0; tabela(); };
  $('hd').onclick = e => { const b = e.target.closest('button'); if (!b) return; const c = +b.dataset.c; ordem = { c, d: ordem.c === c ? -ordem.d : 1 }; pag = 0; tabela(); $('hd').querySelectorAll('button')[c].focus(); };
  $('prev').onclick = () => { pag--; tabela(); }; $('next').onclick = () => { pag++; tabela(); };

  /* Baixar o Excel */
  const noClaude = !!window.claude?.use; // no claude.ai o download passa por uma permissão própria
  const botaoBaixar = () => { $('down').hidden = !cur || !!cur.exemplo || (noClaude && !downloads); };
  if (noClaude) claude.use('downloads').then(d => { downloads = d; botaoBaixar(); }).catch(() => {});
  $('down').onclick = async () => {
    $('down').disabled = true; $('down').textContent = 'Gerando…';
    try {
      const data = await gerarExcel(cur), filename = (cur.titulo.replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').replace(/^[ .]+|[ .]+$/g, '') || 'Assertividade') + '.xlsx';
      if (downloads) await downloads.save({ filename, data });
      else { const a = document.createElement('a'); a.href = URL.createObjectURL(data); a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); }
      aviso('Excel gerado com as abas dados, Diferenças e Totais.');
    } catch (x) { console.error(x); aviso('O Excel não foi baixado. Clique em “Baixar Excel” para tentar de novo.'); }
    $('down').disabled = false; $('down').textContent = 'Baixar Excel';
  };

  /* Botões do cartão de importação */
  $('file').onchange = e => { importar(e.target.files[0]); e.target.value = ''; };
  addEventListener('dragover', e => { e.preventDefault(); $('drop').classList.add('on'); });
  addEventListener('dragleave', e => { if (!e.relatedTarget) $('drop').classList.remove('on'); });
  addEventListener('drop', e => { e.preventDefault(); $('drop').classList.remove('on'); importar(e.dataTransfer.files[0]); });
  $('ren').onclick = () => pedirTitulo({ ...cur, editar: true });
  $('clear').onclick = async () => { await banco('readwrite', s => s.delete('atual')).catch(() => {}); try { localStorage.removeItem('assertividade-v1'); } catch { /* */ } location.reload(); };
  $('demo').onclick = () => {
    let s = 7; const rnd = n => (s = (s * 16807) % 2147483647) % n, linhas = [];
    for (let i = 0; i < 24; i++) {
      const b = 420 + i * 20, p = [0, 20, 40, 100, 120].map(x => b + x), k = rnd(50) - 18;
      linhas.push({ linha: i + 4, pedido: String(9000 + (i % 5)), rps: String(50000 + i), data: '05/01/2026', prog: i % 11 === 7 ? [b, null, null, null, b + 120] : p, real: p.map((x, j) => x + k + j * rnd(6)) });
    }
    mostrar({ titulo: 'Exemplo com dados fictícios', nome: 'Exemplo', linhas, exemplo: true });
  };

  /* Tema claro e escuro */
  const raiz = document.documentElement, svg = d => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${d}"/></svg>`;
  let escolha = null; try { escolha = localStorage.getItem('tema'); } catch { /* */ }
  const escuro = matchMedia('(prefers-color-scheme: dark)');
  function tema() {
    const t = escolha || { dark: 'escuro', light: 'claro' }[raiz.dataset.theme] || (escuro.matches ? 'escuro' : 'claro');
    raiz.dataset.tema = t;
    $('tema').innerHTML = svg(t === 'escuro' ? 'M12 17a5 5 0 100-10 5 5 0 000 10zM12 1v2M12 21v2M4.2 4.2l1.4 1.4M18.4 18.4l1.4 1.4M1 12h2M21 12h2M4.2 19.8l1.4-1.4M18.4 5.6l1.4-1.4' : 'M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z');
  }
  $('tema').onclick = () => { escolha = raiz.dataset.tema === 'escuro' ? 'claro' : 'escuro'; try { localStorage.setItem('tema', escolha); } catch { /* */ } tema(); };
  escuro.addEventListener('change', tema);
  new MutationObserver(tema).observe(raiz, { attributes: true, attributeFilter: ['data-theme'] });
  tema();

  /* Reabre a última importação */
  banco('readonly', s => s.get('atual')).then(g => { if (g && !cur) mostrar({ ...g, ...lerPlanilha(g.buf, g.nome) }); }).catch(() => {});
}
