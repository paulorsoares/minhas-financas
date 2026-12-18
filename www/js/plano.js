/* Tela "Plano" (ano de 2027): orçamento 50/30/20, sonhos, calendário, gastos do ano, hábitos e lista */
(function () {
  'use strict';
  const $ = (s) => document.querySelector(s);
  const D = window.Dados, U = () => window.UI, P = window.Planilha;
  const DIAS = ['S', 'T', 'Q', 'Q', 'S', 'S', 'D'];
  const MES3 = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
  const CORES_GRUPO = ['#f3f1ec', '#b9b4ab', '#8fd4b0', '#f2c27b', '#9db9e8'];
  let mesOrc = null;

  const el = (...a) => U().el(...a);
  const R = (v) => U().R(v);
  const salvo = (msg) => { U().toast(msg || 'Salvo. Vou gravar na planilha.'); U().sincronizar(false); desenhar(); };

  // anel de progresso em SVG
  function anel(pct, cor, tam = 92, esp = 9, txt) {
    const NS = 'http://www.w3.org/2000/svg';
    const r = (tam - esp) / 2, c = 2 * Math.PI * r;
    const svg = document.createElementNS(NS, 'svg');
    svg.setAttribute('viewBox', `0 0 ${tam} ${tam}`); svg.setAttribute('class', 'pl-anel'); svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', Math.round(pct * 100) + '%');
    const mk = (attrs) => { const e = document.createElementNS(NS, 'circle'); Object.entries(attrs).forEach(([k, v]) => e.setAttribute(k, v)); svg.appendChild(e); return e; };
    mk({ cx: tam / 2, cy: tam / 2, r, fill: 'none', stroke: 'rgba(255,255,255,.12)', 'stroke-width': esp });
    const v = Math.max(0, Math.min(1, pct));
    if (v > 0) mk({ cx: tam / 2, cy: tam / 2, r, fill: 'none', stroke: pct > 1 ? '#ff8a7a' : cor, 'stroke-width': esp, 'stroke-linecap': 'round', 'stroke-dasharray': `${v * c} ${c}`, transform: `rotate(-90 ${tam / 2} ${tam / 2})`, class: 'pl-anel-arco' });
    const t = document.createElementNS(NS, 'text');
    t.setAttribute('x', tam / 2); t.setAttribute('y', tam / 2 + 5); t.setAttribute('text-anchor', 'middle');
    t.textContent = txt != null ? txt : Math.round(pct * 100) + '%';
    svg.appendChild(t);
    return svg;
  }

  function contagem(ano) {
    const hoje = new Date(D.hojeISO() + 'T12:00:00');
    const ini = new Date(ano + '-01-01T12:00:00'), fim = new Date(ano + '-12-31T12:00:00');
    if (hoje < ini) { const n = Math.round((ini - hoje) / 864e5); return 'Faltam ' + n + ' dia' + (n === 1 ? '' : 's') + ' pra ' + ano; }
    if (hoje > fim) return ano + ' terminou. Bora planejar o próximo?';
    const n = Math.round((hoje - ini) / 864e5) + 1, tot = Math.round((fim - ini) / 864e5) + 1;
    return 'Dia ' + n + ' de ' + tot + ' · ' + Math.round((n / tot) * 100) + '% do ano';
  }

  function editarTexto(alvo, valorAtual, placeholder, aoSalvar) {
    const inp = el('input', 'entrada pl-inline'); inp.value = valorAtual || ''; inp.placeholder = placeholder; inp.maxLength = 90;
    const pai = alvo.parentNode; pai.replaceChild(inp, alvo); inp.focus();
    let feito = false;
    const fim = (ok) => { if (feito) return; feito = true; if (ok && inp.value.trim() !== (valorAtual || '')) aoSalvar(inp.value.trim()); else desenhar(); };
    inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') fim(true); if (e.key === 'Escape') fim(false); });
    inp.addEventListener('blur', () => fim(true));
  }

  // ---------- topo ----------
  function desenharTopo(pl) {
    $('#pl-ano').textContent = pl.ano;
    $('#pl-lista-ano').textContent = pl.ano;
    $('#pl-contagem').textContent = contagem(pl.ano);
    const pw = $('#pl-palavra'); pw.textContent = pl.palavra || 'toque aqui';
    pw.classList.toggle('vazio', !pl.palavra);
    $('#pl-frase-txt').textContent = pl.frase || 'Toque para escrever a frase do seu ano.';
  }
  $('#pl-palavra').addEventListener('click', (e) => editarTexto(e.currentTarget, D.plano().palavra, 'Uma palavra: constância, coragem…', (v) => { D.alterarPlano((pl) => { pl.palavra = v; }); salvo(); }));
  $('#pl-frase').addEventListener('click', () => editarTexto($('#pl-frase-txt'), D.plano().frase, 'Sua frase para o ano', (v) => { D.alterarPlano((pl) => { pl.frase = v; }); salvo(); }));

  // ---------- orçamento ----------
  function desenharOrcamento() {
    const mes = mesOrc || D.mesAtual();
    const o = D.orcamentoMes(mes);
    $('#pl-orc-mes').textContent = '· ' + U().rotLongo(mes);
    const box = $('#pl-aneis'); box.replaceChildren();
    o.grupos.forEach((g, i) => {
      const it = el('div', 'pl-anel-item');
      it.appendChild(anel(g.uso, CORES_GRUPO[i % CORES_GRUPO.length]));
      it.append(el('b', null, g.grupo), el('small', null, R(g.gasto) + ' de ' + R(g.limite)));
      if (g.uso > 1) it.appendChild(el('span', 'pl-estouro', 'passou ' + Math.round((g.uso - 1) * 100) + '%'));
      box.appendChild(it);
    });
    let nota = 'Renda do mês ' + R(o.renda) + '. Gasto até agora ' + R(o.gastoPlano) + ' de ' + R(o.limiteGastos) + ' nas categorias com limite.';
    if (o.semGrupo.length) nota += ' Sem grupo: ' + o.semGrupo.join(', ') + '.';
    $('#pl-orc-nota').textContent = nota;
  }
  function desenharEditorOrc() {
    const ed = $('#pl-orc-editor'); ed.replaceChildren();
    const pl = D.plano();
    const todas = D.config().categoriasDespesa.concat(['Contas fixas', 'Aportes']);
    const rasc = pl.orcamento.map((g) => ({ ...g, categorias: g.categorias.slice() }));
    const redesenhar = () => {
      ed.replaceChildren();
      rasc.forEach((g, i) => {
        const bloco = el('div', 'pl-orc-grupo');
        const cab = el('div', 'pl-orc-cab');
        const nome = el('b', null, g.grupo);
        const pct = el('input', 'entrada pl-pct'); pct.type = 'number'; pct.min = 0; pct.max = 100; pct.value = g.pct;
        pct.addEventListener('input', () => { g.pct = Math.max(0, Math.min(100, +pct.value || 0)); somaTxt.textContent = 'Soma: ' + rasc.reduce((a, x) => a + x.pct, 0) + '%'; });
        cab.append(nome, pct, el('span', 'sub', '% da renda'));
        const chips = el('div', 'chips');
        todas.forEach((c) => {
          const b = el('button', 'chip' + (g.categorias.includes(c) ? ' ativo' : ''), c); b.type = 'button';
          b.addEventListener('click', () => {
            rasc.forEach((x) => { x.categorias = x.categorias.filter((y) => y !== c); });
            if (!b.classList.contains('ativo')) rasc[i].categorias.push(c);
            redesenhar();
          });
          chips.appendChild(b);
        });
        bloco.append(cab, chips); ed.appendChild(bloco);
      });
      const somaTxt = el('p', 'pl-nota', 'Soma: ' + rasc.reduce((a, x) => a + x.pct, 0) + '%');
      const acoes = el('div', 'grade2');
      const cancelar = el('button', 'btn', 'Cancelar'); cancelar.type = 'button';
      const ok = el('button', 'btn btn-primario', 'Salvar'); ok.type = 'button';
      cancelar.addEventListener('click', () => { ed.hidden = true; });
      ok.addEventListener('click', () => {
        const tot = rasc.reduce((a, x) => a + x.pct, 0);
        if (tot !== 100) { U().toast('Os percentuais precisam somar 100% (hoje: ' + tot + '%).', 3200); return; }
        D.alterarPlano((p) => { p.orcamento = rasc; }); ed.hidden = true; salvo('Orçamento ajustado.');
      });
      acoes.append(cancelar, ok);
      ed.append(somaTxt, acoes);
    };
    redesenhar();
  }
  $('#pl-orc-ajustar').addEventListener('click', () => { const ed = $('#pl-orc-editor'); ed.hidden = !ed.hidden; if (!ed.hidden) desenharEditorOrc(); });

  // ---------- sonhos ----------
  function desenharSonhos(pl) {
    const g = $('#pl-sonhos-grade'); g.replaceChildren();
    const lista = D.metas();
    if (!lista.length) g.appendChild(el('p', 'pl-nota', 'Seus sonhos aparecem aqui: viagem, reserva de emergência, abrir um negócio… Toque em "Novo sonho".'));
    lista.forEach((m) => {
      const plm = D.planoMeta(m);
      const c = el('button', 'pl-sonho'); c.type = 'button';
      c.appendChild(anel(plm.progresso, plm.status === 'dificil' ? '#ff8a7a' : (plm.status === 'apertado' ? '#f2c27b' : '#8fd4b0'), 52, 6));
      c.append(el('b', null, m.descricao), el('small', null, m.prazo ? 'até ' + U().rotLongo(m.prazo + '-01') : 'sem prazo'));
      c.appendChild(el('span', 'pl-sonho-valor', plm.porMes != null ? R(plm.porMes) + '/mês' : (plm.previsao ? 'chega em ' + U().rot(plm.previsao) : '—')));
      c.addEventListener('click', () => U().mostrar('v-metas'));
      g.appendChild(c);
    });
  }
  $('#pl-sonhos-ver').addEventListener('click', () => U().mostrar('v-metas'));
  $('#pl-sonho-novo').addEventListener('click', () => U().abrirNovaMeta());

  // ---------- calendário ----------
  function desenharCalendario(pl) {
    const cal = $('#pl-cal'); cal.replaceChildren();
    const atual = D.mesAtual().slice(0, 7);
    D.calendario().forEach((m, i) => {
      const c = el('div', 'pl-mes' + (m.mes === atual ? ' atual' : '') + (m.mes < atual ? ' passado' : ''));
      c.appendChild(el('b', null, MES3[i]));
      if (m.itens.length) {
        const pts = el('div', 'pl-pontos');
        m.itens.forEach((it) => pts.appendChild(el('i', 'd d-' + it.tipo)));
        c.appendChild(pts);
        m.itens.slice(0, 3).forEach((it) => c.appendChild(el('span', 'pl-mes-item' + (it.feito ? ' feito' : ''), it.texto)));
        if (m.itens.length > 3) c.appendChild(el('span', 'pl-mes-item', '+' + (m.itens.length - 3)));
      }
      cal.appendChild(c);
    });
  }

  // ---------- gastos do ano ----------
  function abrirFormGasto(g) {
    $('#pl-gasto-form').hidden = false;
    $('#pg-id').value = g ? g.id : '';
    $('#pg-item').value = g ? g.item : '';
    $('#pg-valor').value = g ? String(g.valor).replace('.', ',') : '';
    $('#pg-parc').value = g ? (g.parcelas || 1) : '';
    $('#pg-mes').value = g ? g.mes : (D.plano().ano + '-01');
    $('#pg-item').focus();
  }
  function desenharGastos() {
    const ga = D.gastosAno();
    const ul = $('#pl-gastos-lista'); ul.replaceChildren();
    if (!ga.itens.length) ul.appendChild(el('li', 'pl-nota', 'IPVA, IPTU, seguro, matrícula, presentes de Natal… Cadastre e eu digo quanto separar por mês.'));
    ga.itens.forEach((g) => {
      const li = el('li');
      const m = +String(g.mes).slice(5, 7);
      li.appendChild(el('span', 'pl-mes-tag', m ? MES3[m - 1] : '—'));
      const meio = el('div', 'li-meio'); meio.append(el('div', 'li-desc', g.item), el('div', 'li-det', R(g.valor) + ' ' + (g.parcelas > 1 ? 'em ' + g.forma : 'à vista')));
      const dir = el('div', 'pl-dir'); dir.append(el('b', null, R(g.porMes)), el('small', null, 'por mês'));
      li.append(meio, dir);
      const x = el('button', 'x', '×'); x.type = 'button'; x.setAttribute('aria-label', 'Excluir ' + g.item);
      x.addEventListener('click', (e) => { e.stopPropagation(); D.removerItem('gastosAno', g.id); salvo('Removido.'); });
      li.appendChild(x);
      li.addEventListener('click', () => abrirFormGasto(g));
      ul.appendChild(li);
    });
    $('#pl-gastos-total').textContent = ga.itens.length ? R(ga.totalMes) + ' por mês no total para não ser pego de surpresa.' : '';
  }
  $('#pl-gasto-novo').addEventListener('click', () => abrirFormGasto(null));
  $('#pg-cancelar').addEventListener('click', () => { $('#pl-gasto-form').hidden = true; });
  $('#pl-gasto-form').addEventListener('submit', (e) => {
    e.preventDefault();
    const item = $('#pg-item').value.trim(), valor = U().lerValor($('#pg-valor').value), mes = $('#pg-mes').value;
    if (!item || !valor || !/^\d{4}-\d{2}$/.test(mes)) { U().toast('Preencha o item, o valor e o mês.'); return; }
    D.salvarItem('gastosAno', { id: $('#pg-id').value || null, item, valor, mes, parcelas: Math.max(1, parseInt($('#pg-parc').value, 10) || 1) }, 'g');
    $('#pl-gasto-form').hidden = true; salvo();
  });

  // ---------- hábitos ----------
  function desenharHabitos() {
    const s = D.semanaHabitos();
    const g = $('#pl-habitos-grade'); g.replaceChildren();
    if (!s.habitos.length) { g.appendChild(el('p', 'pl-nota', 'Ex.: beber 2L de água, ler 20 minutos, treinar. Toque nos dias para marcar.')); return; }
    const cab = el('div', 'pl-hab-linha pl-hab-cab'); cab.appendChild(el('span'));
    s.dias.forEach((d, i) => cab.appendChild(el('span', 'pl-dia' + (d === s.hoje ? ' hoje' : ''), DIAS[i])));
    cab.appendChild(el('span'));
    g.appendChild(cab);
    s.habitos.forEach((h) => {
      const ln = el('div', 'pl-hab-linha');
      ln.appendChild(el('span', 'pl-hab-nome', h.habito));
      s.dias.forEach((d, i) => {
        const b = el('button', 'pl-check' + (h.marcados[i] ? ' on' : '') + (d === s.hoje ? ' hoje' : '') + (d > s.hoje ? ' futuro' : ''), h.marcados[i] ? '✓' : '');
        b.type = 'button'; b.setAttribute('aria-label', h.habito + ' ' + d); b.disabled = d > s.hoje;
        b.addEventListener('click', () => { D.alternarHabito(h.id, d); desenharHabitos(); U().sincronizar(false); });
        ln.appendChild(b);
      });
      const x = el('button', 'x pl-hab-x', '×'); x.type = 'button'; x.setAttribute('aria-label', 'Remover hábito ' + h.habito);
      let conf = false;
      x.addEventListener('click', () => { if (!conf) { conf = true; x.textContent = '?'; setTimeout(() => { conf = false; x.textContent = '×'; }, 2500); return; } D.removerItem('habitos', h.id); salvo('Hábito removido.'); });
      ln.appendChild(x);
      g.appendChild(ln);
    });
  }
  $('#pl-habito-novo').addEventListener('click', () => { const f = $('#pl-habito-form'); f.hidden = !f.hidden; if (!f.hidden) $('#ph-nome').focus(); });
  $('#pl-habito-form').addEventListener('submit', (e) => {
    e.preventDefault(); const n = $('#ph-nome').value.trim(); if (!n) return;
    D.salvarItem('habitos', { habito: n }, 'h'); $('#ph-nome').value = ''; $('#pl-habito-form').hidden = true; salvo();
  });

  // ---------- lista do ano ----------
  function desenharLista(pl) {
    const ul = $('#pl-lista-itens'); ul.replaceChildren();
    const feitos = pl.lista.filter((x) => x.feito).length;
    $('#pl-lista-cont').textContent = feitos + ' de ' + pl.lista.length + ' vividos';
    pl.lista.forEach((it) => {
      const li = el('li', it.feito ? 'feito' : '');
      const b = el('button', 'pl-box' + (it.feito ? ' on' : ''), it.feito ? '✓' : ''); b.type = 'button'; b.setAttribute('aria-label', 'Marcar ' + it.item);
      b.addEventListener('click', () => { D.salvarItem('lista', { id: it.id, feito: !it.feito }, 'l'); salvo(it.feito ? 'Desmarcado.' : 'Vivido! ✨'); });
      const t = el('span', 'pl-check-txt', it.item);
      if (it.mes) t.appendChild(el('small', null, ' · ' + MES3[+it.mes.slice(5, 7) - 1]));
      const x = el('button', 'x', '×'); x.type = 'button'; x.setAttribute('aria-label', 'Remover ' + it.item);
      x.addEventListener('click', () => { D.removerItem('lista', it.id); salvo('Removido.'); });
      li.append(b, t, x); ul.appendChild(li);
    });
  }
  $('#pl-lista-form').addEventListener('submit', (e) => {
    e.preventDefault(); const t = $('#pli-item').value.trim(); if (!t) return;
    D.salvarItem('lista', { item: t, mes: $('#pli-mes').value || '', feito: false }, 'l');
    $('#pli-item').value = ''; $('#pli-mes').value = ''; salvo();
  });

  function desenhar() {
    const pl = D.plano();
    desenharTopo(pl);
    desenharOrcamento();
    desenharSonhos(pl);
    desenharCalendario(pl);
    desenharGastos();
    desenharHabitos();
    desenharLista(pl);
    $('#pl-rodape').textContent = D.planoPendente() ? 'Alterações aguardando ir para a planilha.' : 'Tudo aqui também fica na aba "Plano 2027" da planilha.';
  }

  window.TelaPlano = { desenhar };
})();
