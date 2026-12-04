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
  const R = (v) => (v == null || isNaN(v) ? '—' : brl.format(v));
  const rot = (m) => MESES[+m.slice(5, 7) - 1] + '/' + m.slice(2, 4);
  const rotLongo = (m) => MESES_LONGOS[+m.slice(5, 7) - 1] + ' ' + m.slice(0, 4);
  const hojeISO = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const el = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
  const corDe = (nome) => CORES[nome] || '#0f6e56';

  let mes = hojeISO().slice(0, 7) + '-01';
  let telaAtual = 'v-resumo';
  let verTodos = false;

  // ---------- navegação ----------
  function mostrar(tela) {
    telaAtual = tela;
    ['v-resumo', 'v-lancar', 'v-ajustes'].forEach((t) => { $('#' + t).hidden = t !== tela; });
    $$('.nav [data-tela]').forEach((b) => b.classList.toggle('ativo', b.dataset.tela === tela));
    $('#mes-barra').hidden = tela !== 'v-resumo';
    if (tela === 'v-lancar') prepararForm();
    if (tela === 'v-ajustes') desenharAjustes();
    window.scrollTo(0, 0);
  }
  $$('.nav [data-tela]').forEach((b) => b.addEventListener('click', () => mostrar(b.dataset.tela)));
  $('#btn-ajustes').addEventListener('click', () => mostrar('v-ajustes'));

  let toastTimer;
  function toast(msg, ms = 2600) {
    const t = $('#toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, ms);
  }

  // ---------- status de sincronização ----------
  function desenharStatus() {
    const p = $('#pill-sync'), txt = $('#sync-texto');
    const nFila = D.fila().length;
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
  const mudarMes = (n) => { mes = P.addMes(mes, n); verTodos = false; desenharMeses(); desenharResumo(); };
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
      t1.textContent = s.valor >= 1000 ? (s.valor / 1000).toLocaleString('pt-BR', { maximumFractionDigits: 1 }) + 'k' : Math.round(s.valor);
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
    $('#r-despesas').textContent = R(d.despesas);
    const v = $('#r-var');
    if (d.variacao == null) { v.textContent = 'sem comparação'; v.className = ''; }
    else { v.textContent = (d.variacao > 0 ? '▲ ' : '▼ ') + Math.abs(d.variacao).toLocaleString('pt-BR') + '%'; v.className = 'chip-var'; }
    $('#r-cartoes').textContent = R(d.cartoes);
    $('#r-fixas').textContent = R(d.fixas);
    $('#r-receitas').textContent = R(d.receitas);
    const s = $('#r-saldo'); s.textContent = d.saldo == null ? 'sem dados' : R(d.saldo); s.className = d.saldo == null ? '' : (d.saldo >= 0 ? 'bom' : 'ruim');
    $('#r-futuras').textContent = R(d.futuras);
    $('#r-fila').textContent = String(d.pendentes);
    barras($('#r-contas'), d.contas, corDe);
    barras($('#r-categorias'), d.categorias, () => 'var(--pri)');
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
  }

  function abrirApp() {
    $('#v-login').hidden = true;
    ['#topo', '#nav', '#conteudo'].forEach((s) => { $(s).hidden = false; });
    mostrar('v-resumo');
    desenharTudo();
    sincronizar(false);
  }

  document.addEventListener('visibilitychange', () => { if (!document.hidden && CM.logado()) sincronizar(false); });
  window.addEventListener('online', () => { if (CM.logado() && D.fila().length) sincronizar(false); });
  window.addEventListener('resize', () => { if (telaAtual === 'v-resumo') grafico($('#r-serie'), D.painel(mes).serie); });

  CM.iniciar();
  if (CM.logado()) abrirApp(); else iniciarLogin();
})();
