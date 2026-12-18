/* Telas e interação do app Minhas Finanças */
(function () {
  'use strict';
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => Array.from(document.querySelectorAll(s));
  const D = window.Dados, CM = window.ContaMicrosoft, P = window.Planilha;
  const MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  const MESES_LONGOS = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const CORES = { 'Itaú': '#FF7F00', 'Nubank': '#8A05BE', 'Santander': '#C00000', 'Mercado Pago': '#00A6E0', 'Contas fixas': '#1F4E78', 'Conta corrente': '#5B7F95' };
  const brl = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' });
  const r2 = (v) => Math.round(v * 100) / 100;
  let ocultar = localStorage.getItem('mf.ocultar') === '1';
  const MASCARA = 'R$ ••••••';
  const R = (v) => (v == null || isNaN(v) ? '—' : (ocultar ? MASCARA : brl.format(v)));
  const mascararTexto = (t) => (ocultar ? String(t).replace(/R\$\s?-?[\d.,]+/g, 'R$ •••') : t);
  const curto = (v, txt) => (ocultar ? '•••' : txt);
  const rot = (m) => MESES[+m.slice(5, 7) - 1] + '/' + m.slice(2, 4);
  const rotLongo = (m) => MESES_LONGOS[+m.slice(5, 7) - 1] + ' ' + m.slice(0, 4);
  const hojeISO = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const el = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
  const corDe = (nome) => CORES[nome] || '#0f6e56';

  let mes = hojeISO().slice(0, 7) + '-01';
  let telaAtual = 'v-resumo';
  let verTodos = false;
  let verTodasCat = false;

  // ---------- navegação ----------
  function mostrar(tela) {
    telaAtual = tela;
    ['v-resumo', 'v-plano', 'v-projecao', 'v-metas', 'v-lancar', 'v-ajustes'].forEach((t) => { $('#' + t).hidden = t !== tela; });
    $$('.nav [data-tela]').forEach((b) => b.classList.toggle('ativo', b.dataset.tela === tela));
    $('#mes-barra').hidden = tela !== 'v-resumo';
    if (tela === 'v-lancar') prepararForm();
    if (tela === 'v-ajustes') desenharAjustes();
    if (tela === 'v-projecao') desenharProjecao();
    if (tela === 'v-metas') desenharMetas();
    if (tela === 'v-plano' && window.TelaPlano) window.TelaPlano.desenhar();
    $$('.nav [data-tela]').forEach((b) => { if (tela === 'v-metas' && b.dataset.tela === 'v-plano') b.classList.add('ativo'); });
    window.scrollTo(0, 0);
  }
  $$('.nav [data-tela]').forEach((b) => b.addEventListener('click', () => mostrar(b.dataset.tela)));

  let toastTimer;
  function toast(msg, ms = 2600) {
    const t = $('#toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, ms);
  }

  // ---------- status de sincronização ----------
  function desenharStatus() {
    const p = $('#pill-sync'), txt = $('#sync-texto');
    const nFila = D.fila().length + (D.metasPendentes() ? 1 : 0) + (D.planoPendente() ? 1 : 0);
    p.classList.remove('girando', 'pendente', 'erro');
    if (D.estado.sincronizando) { p.classList.add('girando'); txt.textContent = 'Sincronizando…'; return; }
    if (D.estado.erro) { p.classList.add('erro'); txt.textContent = nFila ? nFila + ' na fila' : 'Sem conexão'; return; }
    if (nFila) { p.classList.add('pendente'); txt.textContent = nFila + ' na fila'; return; }
    const u = D.ultimaSync();
    txt.textContent = u ? 'Atualizado ' + new Date(u).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }) : 'Sincronizar';
  }
  $('#pill-sync').addEventListener('click', () => sincronizar(true));

  async function sincronizar(manual) {
    const r = await D.sincronizar();
    if (!r.ok && r.erro) {
      if (r.erro.codigo === 'sem_login') return iniciarLogin();
      const msg = r.erro.codigo === 'bloqueado' ? 'Planilha aberta no Excel. Tento de novo depois.'
        : r.erro.codigo === 'nao_encontrado' ? r.erro.message + ' Confira em Ajustes.'
        : r.erro.codigo === 'conflito' ? 'A planilha estava sendo alterada. Tento de novo depois.'
        : (navigator.onLine === false ? 'Sem internet. Os lançamentos ficam na fila.' : r.erro.message);
      if (manual || D.fila().length) toast(msg, 3800);
    } else if (r.ok && manual) toast('Planilha atualizada.');
    desenharTudo();
  }
  D.ouvir(desenharStatus);

  // ---------- mês ----------
  function desenharMeses() {
    const sel = $('#sel-mes');
    const meses = D.mesesDisponiveis();
    if (!meses.includes(mes)) meses.push(mes);
    meses.sort();
    sel.replaceChildren(...meses.map((m) => new Option(rotLongo(m), m)));
    sel.value = mes;
  }
  $('#sel-mes').addEventListener('change', (e) => { mes = e.target.value; verTodos = false; desenharResumo(); });
  const mudarMes = (n) => { mes = P.addMes(mes, n); verTodos = false; verTodasCat = false; desenharMeses(); desenharResumo(); };
  $('#mes-ant').addEventListener('click', () => mudarMes(-1));
  $('#mes-prox').addEventListener('click', () => mudarMes(1));
  // deslizar o dedo no resumo troca de mês
  let toqueX = null, toqueY = null;
  $('#v-resumo').addEventListener('touchstart', (e) => { toqueX = e.touches[0].clientX; toqueY = e.touches[0].clientY; }, { passive: true });
  $('#v-resumo').addEventListener('touchend', (e) => {
    if (toqueX == null) return;
    const dx = e.changedTouches[0].clientX - toqueX, dy = e.changedTouches[0].clientY - toqueY;
    if (Math.abs(dx) > 70 && Math.abs(dx) > Math.abs(dy) * 1.5) mudarMes(dx < 0 ? 1 : -1);
    toqueX = null;
  }, { passive: true });

  // ---------- resumo ----------
  function barras(alvo, itens, cor) {
    alvo.replaceChildren();
    if (!itens.length) { alvo.appendChild(el('p', 'vazio', 'Nada nesta fatura.')); return; }
    const max = Math.max(...itens.map((i) => i.valor)) || 1;
    itens.forEach((i) => {
      const b = el('div', 'barra');
      b.append(el('span', 'nome', i.nome), el('span', 'val', R(i.valor)));
      const tr = el('div', 'trilho'), en = el('div', 'enchimento');
      en.style.width = Math.max(2, (i.valor / max) * 100) + '%'; en.style.background = cor(i.nome);
      tr.appendChild(en); b.appendChild(tr); alvo.appendChild(b);
    });
  }

  function grafico(alvo, serie) {
    const NS = 'http://www.w3.org/2000/svg';
    const W = Math.max(280, alvo.clientWidth || 320), H = 160, base = H - 22, topo = 20;
    const max = Math.max(...serie.map((s) => s.valor), 1);
    const svg = document.createElementNS(NS, 'svg');
    svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', 'Despesas dos últimos 6 meses');
    const passo = W / serie.length, larg = passo * 0.56;
    serie.forEach((s, i) => {
      const x = i * passo + (passo - larg) / 2, h = ((base - topo) * s.valor) / max;
      const g = document.createElementNS(NS, 'g'); g.style.cursor = 'pointer';
      const r = document.createElementNS(NS, 'rect');
      r.setAttribute('x', x); r.setAttribute('y', base - h); r.setAttribute('width', larg); r.setAttribute('height', Math.max(1, h)); r.setAttribute('rx', 6);
      r.setAttribute('fill', s.mes === mes ? 'var(--pri)' : 'var(--linha)');
      const t1 = document.createElementNS(NS, 'text');
      t1.setAttribute('x', x + larg / 2); t1.setAttribute('y', base - h - 6); t1.setAttribute('text-anchor', 'middle'); t1.setAttribute('class', 'rot-valor');
      t1.textContent = curto(s.valor, s.valor >= 1000 ? (s.valor / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + 'k' : String(Math.round(s.valor)));
      const t2 = document.createElementNS(NS, 'text');
      t2.setAttribute('x', x + larg / 2); t2.setAttribute('y', H - 6); t2.setAttribute('text-anchor', 'middle'); t2.textContent = rot(s.mes);
      g.append(r, t1, t2);
      g.addEventListener('click', () => { mes = s.mes; desenharMeses(); desenharResumo(); });
      svg.appendChild(g);
    });
    alvo.replaceChildren(svg);
  }

  function desenharResumo() {
    const c = D.cache();
    const d = D.painel(mes);
    $('#r-mes').textContent = rotLongo(mes);
    const sh = $('#r-saldo'); sh.textContent = d.saldo == null ? 'sem dados' : R(d.saldo); sh.classList.toggle('negativo', d.saldo != null && d.saldo < 0);
    $('#r-receitas').textContent = R(d.receitas);
    $('#r-despesas').textContent = R(d.despesas);
    const pct = d.receitas > 0 ? d.despesas / d.receitas : null;
    const med = $('#r-medidor');
    med.style.width = pct == null ? '0%' : Math.min(100, pct * 100) + '%';
    med.classList.toggle('alto', pct != null && pct >= 0.85 && pct < 1);
    med.classList.toggle('estourou', pct != null && pct >= 1);
    $('#r-comprometido').textContent = pct == null ? 'Sem receitas lançadas nesta fatura' : Math.round(pct * 100) + '% das receitas já comprometidas com despesas';
    const v = $('#r-var');
    if (d.variacao == null) { v.textContent = 'Sem comparação com o mês anterior'; v.className = 'info'; }
    else { v.textContent = (d.variacao > 0 ? '▲ ' : '▼ ') + Math.abs(d.variacao).toLocaleString('pt-BR') + '% de despesas vs mês anterior'; v.className = 'info ' + (d.variacao > 0 ? 'ruim' : 'bom'); }
    const ri = $('#r-ritmo');
    const rt = mes === D.mesAtual() ? D.ritmo() : null;
    if (rt && rt.temDados) {
      ri.hidden = false;
      ri.textContent = 'Compras até o dia ' + rt.dia + ': ' + R(rt.atual) + ' · mês passado: ' + R(rt.anterior);
      ri.className = 'info ' + (rt.atual > rt.anterior ? 'ruim' : 'bom');
    } else ri.hidden = true;
    const al = D.alertas(mes);
    $('#r-alertas-card').hidden = !al.length;
    const ICONES = { alta: '▲', parcela: '⏱', risco: '!', meta: '◎' };
    $('#r-alertas').replaceChildren(...al.map((a) => {
      const li = el('li'); const ic = el('span', 'ic ic-' + a.tipo, ICONES[a.tipo] || '•');
      const t = el('div'); t.append(el('b', null, a.texto), el('small', null, mascararTexto(a.detalhe)));
      if (a.tipo === 'risco') li.addEventListener('click', () => mostrar('v-projecao'));
      if (a.tipo === 'meta') li.addEventListener('click', () => mostrar('v-metas'));
      li.append(ic, t); return li;
    }));
    $('#r-cartoes').textContent = R(d.cartoes);
    $('#r-fixas').textContent = R(d.fixas);
    $('#r-futuras').textContent = R(d.futuras);
    $('#r-fila').textContent = String(d.pendentes);
    rosca($('#r-rosca'), d.contas);
    barras($('#r-contas'), d.contas, corDe);
    const cats = verTodasCat ? d.categorias : d.categorias.slice(0, 6);
    barras($('#r-categorias'), cats, () => 'var(--pri)');
    $('#r-cat-mais').hidden = verTodasCat || d.categorias.length <= 6;
    grafico($('#r-serie'), d.serie);

    const lista = $('#r-lista'); lista.replaceChildren();
    $('#r-qtd').textContent = d.itens.length ? '(' + d.itens.length + ')' : '';
    const mostrarItens = verTodos ? d.itens : d.itens.slice(0, 15);
    if (!d.itens.length) lista.appendChild(el('li', 'vazio', 'Nada lançado nesta fatura.'));
    mostrarItens.forEach((i) => {
      const li = el('li');
      const av = el('div', 'av', (i.conta || '?').slice(0, 2).toUpperCase()); av.style.background = corDe(i.conta);
      const meio = el('div', 'li-meio');
      const ds = el('div', 'li-desc', i.descricao || '(sem descrição)');
      if (i.pendente) ds.appendChild(el('span', 'etiqueta', 'na fila'));
      meio.append(ds, el('div', 'li-det', [i.categoria, i.conta, i.parcela].filter(Boolean).join(' · ')));
      const val = el('div', 'li-val ' + (i.valor > 0 ? 'bom' : ''), (i.valor > 0 ? '+' : '') + R(Math.abs(i.valor)));
      li.append(av, meio, val);
      if (i.pendente) {
        const x = el('button', 'x', '×'); x.type = 'button'; x.setAttribute('aria-label', 'Excluir da fila');
        x.addEventListener('click', () => { D.remover(i.id); toast('Lançamento removido da fila.'); desenharTudo(); });
        li.appendChild(x);
      }
      lista.appendChild(li);
    });
    $('#r-mais').hidden = verTodos || d.itens.length <= 15;
    $('#r-rodape').textContent = c ? 'Planilha lida em ' + new Date(c.at).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : 'Carregando a planilha…';
  }
  $('#r-mais').addEventListener('click', () => { verTodos = true; desenharResumo(); });
  $('#r-cat-mais').addEventListener('click', () => { verTodasCat = true; desenharResumo(); });

  function rosca(alvo, itens) {
    const NS = 'http://www.w3.org/2000/svg';
    const total = itens.reduce((a, i) => a + i.valor, 0);
    const svg = document.createElementNS(NS, 'svg'); svg.setAttribute('viewBox', '0 0 110 110'); svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', 'Divisão das despesas por cartão');
    const r = 42, c = 2 * Math.PI * r; let acum = 0;
    const fundo = document.createElementNS(NS, 'circle'); fundo.setAttribute('cx', 55); fundo.setAttribute('cy', 55); fundo.setAttribute('r', r);
    fundo.setAttribute('fill', 'none'); fundo.setAttribute('stroke', 'var(--linha)'); fundo.setAttribute('stroke-width', 16); svg.appendChild(fundo);
    if (total > 0) itens.forEach((i) => {
      const fr = i.valor / total;
      const ci = document.createElementNS(NS, 'circle'); ci.setAttribute('cx', 55); ci.setAttribute('cy', 55); ci.setAttribute('r', r);
      ci.setAttribute('fill', 'none'); ci.setAttribute('stroke', corDe(i.nome)); ci.setAttribute('stroke-width', 16);
      ci.setAttribute('stroke-dasharray', (fr * c) + ' ' + c); ci.setAttribute('stroke-dashoffset', -acum * c);
      ci.setAttribute('transform', 'rotate(-90 55 55)'); svg.appendChild(ci); acum += fr;
    });
    const t = document.createElementNS(NS, 'text'); t.setAttribute('x', 55); t.setAttribute('y', 59); t.setAttribute('text-anchor', 'middle');
    t.textContent = curto(total, total >= 1000 ? (total / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + ' mil' : String(Math.round(total)));
    svg.appendChild(t); alvo.replaceChildren(svg);
  }

  // ---------- lançar ----------
  const form = { mov: 'Despesa', conta: null, categoria: null, tipo: 'À vista', parcelas: 2, mesEditado: false };

  function lerValor(txt) {
    let t = String(txt || '').replace(/[^\d,.-]/g, '');
    if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
    const v = parseFloat(t);
    return isFinite(v) && v > 0 ? Math.round(v * 100) / 100 : null;
  }

  function chips(alvo, opcoes, atual, aoEscolher) {
    alvo.replaceChildren(...opcoes.map((o) => {
      const b = el('button', 'chip' + (o === atual ? ' ativo' : ''), o); b.type = 'button';
      b.addEventListener('click', () => { aoEscolher(o); });
      return b;
    }));
  }

  function calcMesFatura() {
    if (form.mesEditado) return;
    const d = $('#f-data').value || hojeISO();
    const base = d.slice(0, 7) + '-01';
    const ehCartao = form.conta && form.conta !== 'Conta corrente';
    const m = form.mov === 'Receita' || !ehCartao ? base : P.addMes(base, 1);
    $('#f-mes').value = m.slice(0, 7);
  }

  function desenharForm() {
    const cfg = D.config();
    $$('#form [data-mov]').forEach((b) => b.classList.toggle('ativo', b.dataset.mov === form.mov));
    $$('#f-tipo [data-tipo]').forEach((b) => b.classList.toggle('ativo', b.dataset.tipo === form.tipo));
    const cats = form.mov === 'Receita' ? cfg.categoriasReceita : cfg.categoriasDespesa;
    if (!cats.includes(form.categoria)) form.categoria = null;
    if (!form.conta) form.conta = form.mov === 'Receita' ? (cfg.contas.find((c) => c === 'Conta corrente') || cfg.contas[0]) : cfg.contas[0];
    chips($('#f-contas'), cfg.contas, form.conta, (o) => { form.conta = o; calcMesFatura(); desenharForm(); });
    chips($('#f-categorias'), cats, form.categoria, (o) => { form.categoria = o; desenharForm(); });
    $('#f-parcelas').hidden = form.tipo !== 'Parcelado';
    $('#parc-n').textContent = form.parcelas;
    const v = lerValor($('#f-valor').value);
    $('#parc-valor').textContent = v ? '= ' + form.parcelas + 'x de ' + R(v / form.parcelas) : '';
    // sugestões
    const sug = D.sugestoes(form.mov);
    const alvo = $('#f-sugestoes');
    alvo.replaceChildren(...sug.map((s) => {
      const b = el('button', 'chip sug'); b.type = 'button';
      b.append(document.createTextNode(s.descricao), el('small', null, s.categoria + ' · ' + s.conta));
      b.addEventListener('click', () => {
        $('#f-desc').value = s.descricao;
        if (cfg.contas.includes(s.conta)) form.conta = s.conta;
        if (cats.includes(s.categoria)) form.categoria = s.categoria;
        calcMesFatura(); desenharForm();
        if (!lerValor($('#f-valor').value)) $('#f-valor').focus();
      });
      return b;
    }));
    alvo.hidden = !sug.length;
  }

  function prepararForm() {
    if (!$('#f-data').value) $('#f-data').value = hojeISO();
    calcMesFatura();
    desenharForm();
    $('#f-erro').hidden = true;
    setTimeout(() => $('#f-valor').focus(), 150);
  }

  $$('#form [data-mov]').forEach((b) => b.addEventListener('click', () => { form.mov = b.dataset.mov; form.conta = null; form.categoria = null; calcMesFatura(); desenharForm(); }));
  $$('#f-tipo [data-tipo]').forEach((b) => b.addEventListener('click', () => { form.tipo = b.dataset.tipo; desenharForm(); }));
  $('#parc-menos').addEventListener('click', () => { form.parcelas = Math.max(2, form.parcelas - 1); desenharForm(); });
  $('#parc-mais').addEventListener('click', () => { form.parcelas = Math.min(48, form.parcelas + 1); desenharForm(); });
  $('#f-valor').addEventListener('input', () => { if (form.tipo === 'Parcelado') desenharForm(); });
  $('#f-data').addEventListener('change', calcMesFatura);
  $('#f-mes').addEventListener('change', () => { form.mesEditado = true; });

  $('#form').addEventListener('submit', async (ev) => {
    ev.preventDefault();
    const erro = $('#f-erro'); erro.hidden = true;
    const valor = lerValor($('#f-valor').value);
    const desc = $('#f-desc').value.trim();
    const mesF = $('#f-mes').value;
    const falta = [];
    if (!valor) falta.push('o valor');
    if (!desc) falta.push('a descrição');
    if (!form.categoria) falta.push('a categoria');
    if (!/^\d{4}-\d{2}$/.test(mesF)) falta.push('o mês da fatura');
    if (falta.length) { erro.textContent = 'Preencha ' + falta.join(', ') + '.'; erro.hidden = false; return; }
    D.adicionar({
      data: $('#f-data').value || null, movimento: form.mov, conta: form.conta, descricao: desc, categoria: form.categoria,
      tipo: form.tipo, parcelas: form.tipo === 'Parcelado' ? form.parcelas : null, valor_total: valor, mes_fatura: mesF + '-01'
    });
    const mesLanc = mesF + '-01';
    $('#f-valor').value = ''; $('#f-desc').value = '';
    form.categoria = null; form.tipo = 'À vista'; form.parcelas = 2; form.mesEditado = false;
    toast('Lançado! Gravando na planilha…');
    mes = mesLanc; desenharMeses();
    mostrar('v-resumo');
    desenharTudo();
    await sincronizar(false);
    if (!D.fila().length) toast('Gravado na planilha ✓');
  });

  // ---------- projeção ----------
  let simulacao = null; // {valor, parcelas, inicio}

  function graficoLinha(alvo, base, sim) {
    const NS = 'http://www.w3.org/2000/svg';
    const W = Math.max(280, alvo.clientWidth || 320), H = 190, m = { t: 16, r: 10, b: 24, l: 10 };
    const todos = base.concat(sim || []).map((r) => r.saldo);
    let mn = Math.min(...todos), mx = Math.max(...todos);
    if (mx === mn) mx = mn + 1;
    const pad = (mx - mn) * 0.1; mn -= pad; mx += pad;
    const x = (i) => m.l + (i * (W - m.l - m.r)) / Math.max(1, base.length - 1);
    const y = (v) => m.t + ((mx - v) * (H - m.t - m.b)) / (mx - mn);
    const svg = document.createElementNS(NS, 'svg'); svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', 'Linha do saldo projetado mês a mês');
    const add = (tag, at) => { const e = document.createElementNS(NS, tag); Object.entries(at).forEach(([k, v]) => e.setAttribute(k, v)); svg.appendChild(e); return e; };
    if (mn < 0 && mx > 0) add('line', { x1: m.l, x2: W - m.r, y1: y(0), y2: y(0), class: 'linha-zero' });
    const caminho = (rows) => rows.map((r, i) => (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(r.saldo).toFixed(1)).join(' ');
    const area = caminho(base) + ` L ${x(base.length - 1)} ${H - m.b} L ${x(0)} ${H - m.b} Z`;
    add('path', { d: area, fill: '#2a6496', opacity: 0.12 });
    add('path', { d: caminho(base), fill: 'none', stroke: '#2a6496', 'stroke-width': 2.5, 'stroke-linejoin': 'round' });
    if (sim) add('path', { d: caminho(sim), fill: 'none', stroke: 'var(--aviso)', 'stroke-width': 2.5, 'stroke-dasharray': '6 4' });
    const passo = Math.ceil(base.length / 6);
    const idx = [];
    for (let k = 0; k < base.length; k += passo) idx.push(k);
    const last = base.length - 1;
    if (idx[idx.length - 1] !== last) { if (last - idx[idx.length - 1] >= passo * 0.75) idx.push(last); else idx[idx.length - 1] = last; }
    idx.forEach((k) => {
      const t = add('text', { x: x(k), y: H - 6, 'text-anchor': k === 0 ? 'start' : (k === last ? 'end' : 'middle') }); t.textContent = rot(base[k].mes);
    });
    const ult = sim ? sim[sim.length - 1] : base[base.length - 1];
    const tf = add('text', { x: W - m.r, y: Math.max(12, y(ult.saldo) - 8), 'text-anchor': 'end', class: 'rot-valor' });
    tf.textContent = curto(ult.saldo, (ult.saldo / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + ' mil');
    alvo.replaceChildren(svg);
  }

  function desenharProjecao() {
    const n = D.horizonte();
    $('#p-meses').textContent = n;
    const base = D.projecao(n);
    const sim = simulacao ? D.projecao(n, simulacao) : null;
    const ref = sim || base;
    const fim = ref.rows[ref.rows.length - 1];
    $('#p-mes-final').textContent = rotLongo(fim.mes);
    $('#p-final').textContent = R(ref.final);
    $('#p-final').classList.toggle('negativo', ref.final < 0);
    $('#p-menor').textContent = ref.negativo
      ? 'Atenção: fica negativo em ' + rot(ref.negativo.mes) + ' (' + R(ref.negativo.saldo) + ')'
      : 'Menor saldo: ' + R(ref.menor.saldo) + ' em ' + rot(ref.menor.mes) + ' · sobra média ' + R(ref.mediaResultado) + '/mês';
    graficoLinha($('#p-grafico'), base.rows, sim && sim.rows);
    $('#p-leg-sim').hidden = !sim; $('#p-leg-sim-txt').hidden = !sim;
    // impacto da simulação
    const imp = $('#s-impacto');
    if (sim) {
      const dif = r2(sim.final - base.final);
      imp.hidden = false; imp.className = 'impacto' + (sim.negativo ? ' ruim' : '');
      imp.textContent = 'Parcela de ' + R(simulacao.valor / simulacao.parcelas) + ' por ' + simulacao.parcelas + ' meses. Saldo em ' + rot(fim.mes) + ': ' + R(base.final) + ' → ' + R(sim.final) + ' (' + R(dif) + ').'
        + (sim.negativo ? ' O saldo ficaria negativo em ' + rot(sim.negativo.mes) + '.' : ' O menor saldo seria ' + R(sim.menor.saldo) + ' em ' + rot(sim.menor.mes) + '.');
    } else imp.hidden = true;
    $('#s-limpar').hidden = !sim;
    // mês a mês
    const lista = $('#p-lista'); lista.replaceChildren();
    ref.rows.forEach((r) => {
      const li = el('li');
      const l1 = el('div', 'proj-linha');
      l1.append(el('span', 'proj-mes', rotLongo(r.mes)), el('span', 'proj-saldo ' + (r.saldo < 0 ? 'ruim' : ''), R(r.saldo)));
      const l2 = el('div', 'proj-linha');
      l2.append(el('span', 'proj-res ' + (r.resultado >= 0 ? 'bom' : 'ruim'), (r.resultado >= 0 ? 'Sobra ' : 'Falta ') + R(Math.abs(r.resultado))), el('span', 'sub', 'toque para detalhes'));
      const det = el('div', 'proj-det'); det.hidden = true;
      [['Receitas', r.receitas], ['Cartões já lançados', -r.cartoes], ['Gasto avulso estimado', -r.avulso], ['Contas fixas', -r.fixas], ['Reserva', -r.reserva]].concat(r.nova ? [['Compra simulada', -r.nova]] : [])
        .forEach(([k, v]) => det.append(el('span', null, k), el('span', null, R(v))));
      li.append(l1, l2, det);
      li.addEventListener('click', () => { det.hidden = !det.hidden; });
      lista.appendChild(li);
    });
    // premissas
    const pr = base.premissas;
    const dl = $('#p-premissas'); dl.replaceChildren();
    [['Saldo em conta no início', pr.saldo_inicial], ['Contas fixas por mês', pr.contas_fixas], ['Gasto avulso estimado/mês', pr.avulso_mes], ['Reserva separada por mês', pr.reserva_mes]]
      .forEach(([k, v]) => dl.append(el('dt', null, k), el('dd', null, R(v))));
    $('#p-premissas-nota').hidden = false;
  }
  $('#p-menos').addEventListener('click', () => { D.definirHorizonte(D.horizonte() - 1); desenharProjecao(); });
  $('#p-mais').addEventListener('click', () => { D.definirHorizonte(D.horizonte() + 1); desenharProjecao(); });
  function lerSimulacao() {
    const valor = lerValor($('#s-valor').value);
    const parcelas = Math.max(1, Math.min(48, parseInt($('#s-parc').value, 10) || 1));
    const ini = $('#s-inicio').value;
    simulacao = valor ? { valor, parcelas, inicio: (/^\d{4}-\d{2}$/.test(ini) ? ini : P.addMes(D.mesAtual(), 1).slice(0, 7)) + '-01' } : null;
    desenharProjecao();
  }
  ['#s-valor', '#s-parc', '#s-inicio'].forEach((s) => $(s).addEventListener('input', lerSimulacao));
  $('#s-inicio').value = P.addMes(D.mesAtual(), 1).slice(0, 7);
  $('#s-limpar').addEventListener('click', () => { $('#s-valor').value = ''; simulacao = null; desenharProjecao(); });

  // ---------- metas ----------
  const SELOS = { ok: ['No ritmo', 'selo-ok'], apertado: ['Apertado', 'selo-apertado'], dificil: ['Fora do ritmo', 'selo-dificil'], concluida: ['Concluída', 'selo-concluida'] };

  function abrirFormMeta(meta) {
    $('#m-form').hidden = false;
    $('#m-form-titulo').textContent = meta ? 'Editar meta' : 'Nova meta';
    $('#m-id').value = meta ? meta.id : '';
    $('#m-desc').value = meta ? meta.descricao : '';
    $('#m-valor').value = meta ? String(meta.valor).replace('.', ',') : '';
    $('#m-guardado').value = meta && meta.guardado ? String(meta.guardado).replace('.', ',') : '';
    $('#m-prazo').value = meta && meta.prazo ? meta.prazo : '';
    $('#m-erro').hidden = true;
    $('#m-nova').hidden = true;
    setTimeout(() => $('#m-desc').focus(), 100);
  }
  function fecharFormMeta() { $('#m-form').hidden = true; $('#m-nova').hidden = false; }
  $('#m-nova').addEventListener('click', () => abrirFormMeta(null));
  $('#m-cancelar').addEventListener('click', fecharFormMeta);
  $('#m-form').addEventListener('submit', (ev) => {
    ev.preventDefault();
    const desc = $('#m-desc').value.trim(), valor = lerValor($('#m-valor').value);
    const guardado = lerValor($('#m-guardado').value) || 0, prazo = $('#m-prazo').value;
    const err = $('#m-erro');
    if (!desc || !valor) { err.textContent = 'Preencha o que você quer e o valor.'; err.hidden = false; return; }
    if (prazo && prazo + '-01' < D.mesAtual()) { err.textContent = 'O prazo precisa ser deste mês em diante.'; err.hidden = false; return; }
    D.salvarMeta({ id: $('#m-id').value || null, descricao: desc, valor, guardado, prazo: prazo || null });
    fecharFormMeta(); desenharMetas(); toast('Meta salva. Vou gravar na planilha.');
    sincronizar(false);
  });

  function desenharMetas() {
    const pj = D.projecao(12);
    $('#m-sobra').textContent = R(pj.mediaResultado);
    const alvo = $('#m-lista'); alvo.replaceChildren();
    const lista = D.metas();
    if (!lista.length) {
      const c = el('div', 'card');
      c.append(el('h2', null, 'Nenhuma meta ainda'), el('p', 'sub', 'Toque em "Nova meta", escreva o que você quer, o valor e, se quiser, até quando. Eu calculo quanto guardar por mês, se cabe na sua projeção e onde dá para cortar.'));
      alvo.appendChild(c);
    }
    lista.forEach((m) => {
      const pl = D.planoMeta(m);
      const c = el('div', 'card meta-card');
      const topo = el('div', 'meta-topo');
      const tt = el('div'); tt.append(el('h3', null, m.descricao), el('span', 'sub', m.prazo ? 'até ' + rotLongo(m.prazo + '-01') : 'sem prazo'));
      const [txtSelo, clsSelo] = SELOS[pl.status] || ['', ''];
      topo.append(tt, el('span', 'selo ' + clsSelo, txtSelo));
      const pg = el('div', 'progresso'); const pgf = el('div'); pgf.style.width = Math.round(pl.progresso * 100) + '%'; pg.appendChild(pgf);
      const nums = el('div', 'meta-nums'); nums.append(el('span', null, R(m.guardado || 0) + ' de ' + R(m.valor)), el('span', null, Math.round(pl.progresso * 100) + '%'));
      const ul = el('ul', 'meta-linhas');
      const item = (rotulo, valor) => { const li = el('li'); li.append(document.createTextNode(rotulo + ' '), el('b', null, valor)); ul.appendChild(li); };
      if (pl.status !== 'concluida') {
        item('Falta:', R(pl.falta));
        if (pl.porMes != null) item('Guardar por mês:', R(pl.porMes) + ' (' + pl.nMeses + ' meses)');
        item('Sua sobra disponível:', R(pl.disponivel) + '/mês');
        if (pl.previsao) item('No ritmo atual você chega em:', rotLongo(pl.previsao));
        else item('No ritmo atual:', 'sem sobra para guardar');
      } else ul.appendChild(el('li', null, 'Parabéns, meta atingida!'));
      c.append(topo, pg, nums, ul);
      // plano de ação
      if (pl.status !== 'concluida' && (pl.gap > 0 || pl.porMes == null)) {
        const plano = el('div', 'plano');
        if (pl.gap > 0) {
          plano.appendChild(el('h4', null, 'Como chegar lá: economize ' + R(pl.gap) + ' por mês'));
          if (pl.sugestoes.length) {
            const lu = el('ul');
            pl.sugestoes.forEach((s) => { const li = el('li'); li.append(el('b', null, s.categoria + ': '), document.createTextNode('−' + R(s.corte) + '/mês (' + s.pct + '% de ' + R(s.media) + ')')); lu.appendChild(li); });
            plano.appendChild(lu);
          }
          const extras = [];
          if (!pl.cobreTudo) extras.push('Mesmo com esses cortes ainda faltam ' + R(pl.restante) + ' por mês.');
          if (pl.previsao) extras.push('Sem cortar nada, você chega lá em ' + rotLongo(pl.previsao) + '.');
          if (pl.reservaMes > 0) extras.push('Outra opção: usar parte dos ' + R(pl.reservaMes) + ' que vão para a reserva todo mês.');
          if (extras.length) plano.appendChild(el('p', null, extras.join(' ')));
        } else {
          plano.appendChild(el('h4', null, 'Dica'));
          plano.appendChild(el('p', null, pl.disponivel > 0 ? 'Defina um prazo para eu calcular quanto guardar por mês. Guardando toda a sobra (' + R(pl.disponivel) + '), você chega lá em ' + rotLongo(pl.previsao) + '.' : 'Pela projeção não está sobrando dinheiro. Veja a aba Projeção e os maiores gastos por categoria no Resumo.'));
        }
        c.appendChild(plano);
      }
      // ações
      const gl = el('div', 'guardar-linha'); gl.hidden = true;
      const inp = el('input', 'entrada'); inp.type = 'text'; inp.inputMode = 'decimal'; inp.placeholder = 'Quanto você guardou? (R$)';
      const ok = el('button', 'btn btn-primario', 'Somar'); ok.type = 'button';
      ok.addEventListener('click', () => {
        const v = lerValor(inp.value); if (!v) return;
        D.salvarMeta({ ...m, guardado: r2((m.guardado || 0) + v) }); D.registrarAporte(m.id, v); toast('Somado à meta.'); desenharMetas(); sincronizar(false);
      });
      gl.append(inp, ok);
      const ac = el('div', 'meta-acoes');
      const b1 = el('button', 'btn btn-primario', '＋ Guardei'); b1.type = 'button'; b1.addEventListener('click', () => { gl.hidden = !gl.hidden; if (!gl.hidden) inp.focus(); });
      const b2 = el('button', 'btn', 'Editar'); b2.type = 'button'; b2.addEventListener('click', () => { abrirFormMeta(m); window.scrollTo(0, 0); });
      const b3 = el('button', 'btn btn-perigo', 'Excluir'); b3.type = 'button';
      let confirmar = false;
      b3.addEventListener('click', () => {
        if (!confirmar) { confirmar = true; b3.textContent = 'Confirmar?'; setTimeout(() => { confirmar = false; b3.textContent = 'Excluir'; }, 3000); return; }
        D.excluirMeta(m.id); toast('Meta excluída.'); desenharMetas(); sincronizar(false);
      });
      ac.append(b1, b2, b3);
      c.append(ac, gl);
      alvo.appendChild(c);
    });
    $('#m-rodape').textContent = D.metasPendentes() ? 'Alterações das metas aguardando ir para a planilha.' : 'As metas ficam no celular e na aba Metas da planilha.';
  }

  // ---------- ajustes ----------
  async function desenharAjustes() {
    $('#a-arquivo').value = D.arquivo();
    const u = D.ultimaSync();
    const n = D.fila().length;
    $('#a-sync').textContent = (u ? 'Última leitura da planilha: ' + new Date(u).toLocaleString('pt-BR') : 'Ainda não sincronizado.') + (n ? ' · ' + n + ' lançamento(s) na fila.' : ' · Nada na fila.')
      + (D.estado.erro ? ' · Último erro: ' + D.estado.erro.message : '');
    const fl = $('#a-fila'); fl.replaceChildren();
    D.fila().forEach((f) => {
      const li = el('li');
      const meio = el('div', 'li-meio');
      meio.append(el('div', 'li-desc', f.descricao), el('div', 'li-det', f.conta + ' · fatura ' + rot(f.mes_fatura)));
      const x = el('button', 'x', '×'); x.type = 'button'; x.setAttribute('aria-label', 'Excluir da fila');
      x.addEventListener('click', () => { D.remover(f.id); desenharAjustes(); desenharTudo(); });
      li.append(meio, el('div', 'li-val', R(+f.valor_total)), x);
      fl.appendChild(li);
    });
    try { const me = await CM.usuario(); $('#a-usuario').textContent = me.displayName + ' (' + me.userPrincipalName + ')'; }
    catch (e) { $('#a-usuario').textContent = CM.logado() ? 'Conectado' : 'Não conectado'; }
  }
  $('#a-salvar-arquivo').addEventListener('click', async () => { D.definirArquivo($('#a-arquivo').value); toast('Recarregando…'); await sincronizar(true); desenharAjustes(); });
  $('#a-sincronizar').addEventListener('click', async () => { await sincronizar(true); desenharAjustes(); });
  $('#a-sair').addEventListener('click', () => {
    if (D.fila().length) { toast('Há lançamentos na fila. Sincronize antes de sair.', 3500); return; }
    CM.sair(); localStorage.removeItem('mf.cache'); iniciarLogin();
  });

  // ---------- olho: ocultar/mostrar valores ----------
  function aplicarOlho() {
    const b = $('#btn-olho');
    b.classList.toggle('fechado', ocultar);
    b.setAttribute('aria-pressed', String(ocultar));
    b.setAttribute('aria-label', ocultar ? 'Mostrar valores' : 'Ocultar valores');
  }
  $('#btn-olho').addEventListener('click', () => {
    ocultar = !ocultar;
    localStorage.setItem('mf.ocultar', ocultar ? '1' : '0');
    aplicarOlho();
    desenharTudo();
    if (telaAtual === 'v-ajustes') desenharAjustes();
    if (telaAtual === 'v-lancar') desenharForm();
  });
  aplicarOlho();

  // ---------- login e início ----------
  function iniciarLogin() {
    $('#v-login').hidden = false;
    ['#topo', '#nav', '#conteudo'].forEach((s) => { $(s).hidden = true; });
  }
  $('#btn-entrar').addEventListener('click', async () => {
    const b = $('#btn-entrar'), e = $('#login-erro');
    b.disabled = true; e.hidden = true;
    try { await CM.entrar(); abrirApp(); }
    catch (err) { e.textContent = err.message || 'Não foi possível entrar.'; e.hidden = false; }
    b.disabled = false;
  });

  function desenharTudo() {
    desenharStatus();
    desenharMeses();
    if (telaAtual === 'v-resumo') desenharResumo();
    if (telaAtual === 'v-projecao') desenharProjecao();
    if (telaAtual === 'v-metas') desenharMetas();
    if (telaAtual === 'v-plano' && window.TelaPlano) window.TelaPlano.desenhar();
  }

  function abrirApp() {
    $('#v-login').hidden = true;
    ['#topo', '#nav', '#conteudo'].forEach((s) => { $(s).hidden = false; });
    mostrar('v-resumo');
    desenharTudo();
    sincronizar(false);
  }

  document.addEventListener('visibilitychange', () => { if (!document.hidden && CM.logado()) sincronizar(false); });
  window.addEventListener('online', () => { if (CM.logado() && (D.fila().length || D.metasPendentes() || D.planoPendente())) sincronizar(false); });
  window.addEventListener('resize', () => { if (telaAtual === 'v-resumo') grafico($('#r-serie'), D.painel(mes).serie); });

  window.UI = { R, el, toast, rot, rotLongo, mostrar, lerValor, sincronizar: (m) => sincronizar(m), abrirNovaMeta: () => { mostrar('v-metas'); abrirFormMeta(null); }, ocultando: () => ocultar };
  CM.iniciar();
  if (CM.logado()) abrirApp(); else iniciarLogin();
})();
