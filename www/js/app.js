/* Telas do Meu Controle: Início e Dinheiro */
(function () {
  'use strict';
  const Di = window.Diario, G = window.Google;
  const D = window.Dados, CM = window.ContaMicrosoft, Pl = window.Planilha;
  const $ = (i) => document.getElementById(i);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => '&#' + c.charCodeAt(0) + ';');
  const soma = (a, f) => a.reduce((t, x) => t + f(x), 0);
  const MES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  const LONGO = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const rot = (m) => MES[+m.slice(5, 7) - 1] + '/' + m.slice(2, 4), longo = (m) => LONGO[+m.slice(5, 7) - 1];
  const dia = (d) => (d ? d.slice(8, 10) + '/' + d.slice(5, 7) : 'sem data');
  const guarda = { ler: (k) => { try { return localStorage.getItem(k); } catch (e) { return null; } }, por: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { /* sem armazenamento */ } } };
  let ocultar = guarda.ler('mf.ocultar') === '1', tema = guarda.ler('mf.tema') || 'dark';
  let mes = D.mesAtual(), busca = '', filtro = '', mais = false;
  const R = (v) => (ocultar ? 'R$ ••••' : 'R$ ' + (+v || 0).toLocaleString('pt-BR', { minimumFractionDigits: Math.round(v * 100) % 100 ? 2 : 0, maximumFractionDigits: 2 }));
  const sinal = (v) => (v < 0 ? '−' : '') + R(Math.abs(v));
  function lerValor(txt) {
    let t = String(txt || '').replace(/[^\d,.-]/g, '');
    if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.'); else if (/^-?\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, '');
    const v = parseFloat(t);
    return isFinite(v) ? Math.round(v * 100) / 100 : null;
  }
  const paraCampo = (v) => String(v).replace('.', ',');

  // ---------- desenhos ----------
  const P = {sapato:'M3 17v-6c2 1 4 0 5-3l3 3c2 2 5 3 8 3 2 0 2 3 2 3zM3 17h18v2H3zM10 11l-1.500 1.500M12.500 13 11 14.500',cadeira:'M7 3h10l-1 9H8zM6 12h12v3H6zM12 15v3M7 21l5-3 5 3',fone:'M7 2.500h10v19H7zM11 18.500h2',sacola:'M6 8h12l1 13H5zM9 8a3 3 0 0 1 6 0',mercado:'M3 4h2l2.500 11h10L20 7H6M9 19.500h.01M17 19.500h.01',carro:'M4 16v-4l2-5h12l2 5v4zM4 12h16M7 16v2M17 16v2',saude:'M12 20s-7-4.500-7-10a4 4 0 0 1 7-2 4 4 0 0 1 7 2c0 5.500-7 10-7 10z',casa:'M4 11l8-7 8 7v9H4zM10 20v-6h4v6',prato:'M7 3v7M4.500 3v4a2.500 2.500 0 0 0 5 0V3M7 10v11M17 3c-3 2-3 8 0 9v9M17 3v9',lazer:'M4 7h16v10H4zM10 10l4 2-4 2z',mais:'M12 5v14M5 12h14',duv:'M9 9a3 3 0 1 1 4 2.800c-1 .4-1 1.200-1 2.200M12 17.500h.01',banco:'M3 10l9-6 9 6zM5 10v8M10 10v8M14 10v8M19 10v8M3 20h18',cartao:'M3 6h18v12H3zM3 10h18M7 15h3',olho:'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6',risco:'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM4 4l16 16',alvo:'M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8',repete:'M4 9a8 8 0 0 1 14-3l2 2M20 4v4h-4M20 15a8 8 0 0 1-14 3l-2-2M4 20v-4h4',meta:'M5 21V4h13l-3 4 3 4H5',dia:'M4 6h16v14H4zM4 10h16M8 3v4M16 3v4',casa2:'M3 11 12 4l9 7v9h-6v-6H9v6H3z',ponto:'M6 12h.01M12 12h.01M18 12h.01',jogo:'M7 8h10a4 4 0 0 1 4 4v3a3 3 0 0 1-5 2l-1-1H9l-1 1a3 3 0 0 1-5-2v-3a4 4 0 0 1 4-4zM8 11v3M6.500 12.500h3M16 12.500h.01',ajuste:'M4 7h10M18 7h2M4 17h2M10 17h10M16 5v4M8 15v4'};
  const ic = (k) => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="${P[k]}"/></svg>`;
  const EST = { Mercado: ['mercado', '--verde'], Carro: ['carro', '--azul'], 'Alimentação fora': ['prato', '--cor'], Casa: ['casa', '--amar'], Saúde: ['saude', '--cor'], Assinaturas: ['repete', '--azul'], Vestuário: ['sacola', '--rosa'], 'Lazer/Viagem': ['lazer', '--rosa'], 'Jogos/Apps': ['jogo', '--verde'], 'Compras online': ['sacola', '--azul'], Outros: ['ponto', '--mut'], 'Sem categoria': ['duv', '--amar'] };
  const estilo = (l) => (l.movimento === 'Receita' ? ['mais', '--verde'] : EST[l.categoria] || ['ponto', '--mut']);
  const til = (k, c) => `<span class="tile" style="--c:var(${c})">${ic(k)}</span>`;
  const barra = (p, c) => `<div class="bar" style="--c:var(${c})"><i style="width:${Math.max(0, Math.min(100, p))}%"></i></div>`;
  const pill = (t, c) => `<span class="pill" style="--c:var(${c})">${t}</span>`;
  const linha = (k, c, n, s, v, attr) => `<${attr ? 'button type="button" class="r lanc" ' + attr : 'div class="r"'}>${til(k, c)}<span class="x">${n}<br><small>${s}</small></span><span class="n">${v}</span></${attr ? 'button' : 'div'}>`;

  function curva(l) {
    const mesHoje = D.mesAtual().slice(0, 7), hoje = +D.hojeISO().slice(8, 10), fim = new Date(+mesHoje.slice(0, 4), +mesHoje.slice(5, 7), 0).getDate();
    const semDia = soma(l.avista.filter((x) => !x.data || x.data.slice(0, 7) !== mesHoje), (x) => x.valor_parcela);
    let a = semDia; const pt = [[0, a]];
    for (let d = 1; d <= hoje; d++) { a += soma(l.avista.filter((x) => x.data && x.data.slice(0, 7) === mesHoje && +x.data.slice(8, 10) === d), (x) => x.valor_parcela); pt.push([d / fim * 1000, a]); }
    const lim = Math.max(0, l.limite), mx = Math.max(lim, a, 1) * 1.12, y = (v) => (150 - v / mx * 140).toFixed(1), X = hoje / fim * 1000;
    const s = pt.map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ' ' + y(p[1])).join(''), dir = X > 560;
    return `<div class="gr" style="padding:0"><svg class="ch" viewBox="0 0 1000 150" preserveAspectRatio="none" role="img" aria-label="Compras à vista até hoje em relação ao limite"><path d="${s}V150H0z" fill="#fff" opacity=".2"/><path d="M0 ${y(lim)}H1000" stroke="#fff" stroke-width="2" stroke-dasharray="6 7" vector-effect="non-scaling-stroke" opacity=".75"/><path d="${s}" fill="none" stroke="#fff" stroke-width="4" stroke-linejoin="round" vector-effect="non-scaling-stroke"/><path d="M${X} ${y(a)}V150" stroke="#ffc93c" stroke-width="3" vector-effect="non-scaling-stroke"/></svg><span style="left:22px;top:calc(${y(lim) / 1.5}% + 6px)">limite ${R(lim)}</span><span style="${dir ? 'right:calc(' + (100 - X / 10) + '% + 10px)' : 'left:calc(' + X / 10 + '% + 10px)'};bottom:14px">hoje, ${R(l.gasto)}</span></div>`;
  }

  const COR = ['--azul', '--verde', '--rosa', '--amar', '--cor'];
  const prod = (n) => (/t[êe]nis|sapat|bota|chuteira/i.test(n) ? 'sapato' : /cadeira|sof[áa]|poltrona/i.test(n) ? 'cadeira' : /celular|telefone|iphone|galaxy/i.test(n) ? 'fone' : /carro|moto/i.test(n) ? 'carro' : 'sacola');
  const anel = (p, c, t) => { const r = t / 2 - 7, k = 2 * Math.PI * r, v = Math.max(0, Math.min(1, p)); return `<span class="anel" style="width:${t}px"><svg width="${t}" height="${t}" aria-hidden="true"><circle cx="${t / 2}" cy="${t / 2}" r="${r}" fill="none" stroke="var(--pan2)" stroke-width="12"/>${v ? `<circle cx="${t / 2}" cy="${t / 2}" r="${r}" fill="none" stroke="var(${c})" stroke-width="12" stroke-linecap="round" stroke-dasharray="${v * k} ${k}"/>` : ''}</svg><b style="font-size:${t / 4.6}px">${Math.round(p * 100)}%</b></span>`; };
  const meses = (n) => n + (n === 1 ? ' mês' : ' meses');
  const quando = (d) => (d.agora ? 'Pode comprar agora' : d.mes ? 'Espere até o fim de ' + rot(d.mes) : 'Ainda não cabe no plano');
  function situacao(x) {
    if (x.pronta) return ['Meta alcançada', '--verde'];
    if (!x.fim) return ['Defina quanto guardar por mês', '--amar'];
    if (x.atraso == null) return ['Pronta em ' + rot(x.fim), '--verde'];
    return x.atraso > 0 ? ['Atrasada em ' + meses(x.atraso), '--cor'] : [x.atraso ? 'No ritmo, ' + meses(-x.atraso) + ' de folga' : 'No ritmo, bem no prazo', '--verde'];
  }
  const daPlanilha = () => { const p = D.premissas(); return !D.metas().length && p.meta_reserva > 0 ? p : null; };

  let diaSel = null;
  const SEM = ['seg', 'ter', 'qua', 'qui', 'sex', 'sáb', 'dom'];
  const eventosDe = (d) => G.eventos(d).map((e, i) => `<div class="ev" style="--c:var(${COR[[0, 2, 1, 3][i % 4]]})"><span class="n">${e.hora || 'o dia'}</span><span>${esc(e.titulo)}${e.local ? `<br><small>${esc(e.local)}</small>` : ''}</span></div>`).join('');
  const prazoTxt = (p) => (!p ? '' : p < D.hojeISO() ? `<small class="no">venceu ${dia(p)}</small>` : `<small>${p === D.hojeISO() ? 'para hoje' : 'até ' + dia(p)}</small>`);
  const tarefasDe = (n) => G.tarefas().slice(0, n).map((t) => `<label class="tk"><input type="checkbox" data-tar="${esc(t.id)}" ${G.conectado() ? '' : 'disabled'}><span>${esc(t.titulo)} ${prazoTxt(t.prazo)}</span></label>`).join('');
  function google() {
    if (!G.disponivel()) return '<p class="m">A ligação com o Google ainda vai ser liberada.</p>';
    if (G.conectado()) return G.est.erro ? `<p class="no">${esc(G.est.erro.message)}</p>` : '';
    return `<button type="button" class="p" data-google>${G.usado() ? 'Atualizar com o Google' : 'Conectar o Google'}</button>${G.usado() ? `<small>Mostrando o que foi lido em ${new Date(G.quando()).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })}.</small>` : ''}`;
  }
  const statusDiario = () => { const e = Di.est; return e.erro ? 'Não consegui salvar. O texto está guardado neste aparelho.' : !e.pronto ? 'Abrindo…' : e.salvando || e.texto !== e.salvo ? 'Salvando…' : e.texto ? 'Salvo no OneDrive.' : 'Fica em uma pasta separada da planilha.'; };

  const V = {
    dia() {
      const sem = D.semanaHabitos(), hoje = sem.hoje, sel = sem.dias.includes(diaSel) ? diaSel : hoje, ev = eventosDe(sel), tk = tarefasDe(99), e = Di.est;
      return `<div class="sem w">${sem.dias.map((d, i) => `<button type="button" data-dia="${d}" class="${d === sel ? 'on' : ''}" aria-pressed="${d === sel}"><small>${d === hoje ? 'hoje' : SEM[i]}</small>${+d.slice(8)}</button>`).join('')}</div>
      <section class="card s6"><h2>Agenda${sel === hoje ? ' de hoje' : ', dia ' + dia(sel)}</h2>${ev ? `<div style="display:grid;gap:8px">${ev}</div>` : G.usado() ? '<p class="m">Nada marcado.</p>' : '<p class="m">Mostra os compromissos do seu Google Agenda.</p>'}</section>
      <section class="card s6"><div class="r"><h2>Tarefas</h2>${pill('Junto com o Muse', '--azul')}</div>${tk ? `<div>${tk}</div>` : G.usado() ? '<p class="m">Nenhuma tarefa aberta.</p>' : '<p class="m">Usa o Google Tarefas, a mesma lista do Muse.</p>'}${G.conectado() ? '<form id="f-tar" class="r"><input id="nt" class="x" aria-label="Nova tarefa" placeholder="Nova tarefa" maxlength="120" autocomplete="off"><button class="p">Incluir</button></form>' : ''}${google()}</section>
      <section class="card s6"><h2>Hábitos da semana</h2>${sem.habitos.length ? `<div class="hab">${sem.habitos.map((h) => `<button type="button" class="nome" data-hab="${esc(h.id)}">${esc(h.habito)}</button>${sem.dias.map((d, j) => `<button type="button" id="h-${esc(h.id)}-${j}" data-marca="${esc(h.id)}" data-d="${d}" aria-pressed="${h.marcados[j]}" ${d > hoje ? 'disabled' : ''} aria-label="${esc(h.habito)}, dia ${dia(d)}">${+d.slice(8)}</button>`).join('')}`).join('')}</div>` : '<p class="m">Escolha um ou dois hábitos para começar.</p>'}<button type="button" data-hab="">Incluir hábito</button></section>
      <section class="card s6"><h2>Diário</h2>${ocultar ? '<p class="m">Oculto. Toque no olho para mostrar.</p>' : `<textarea id="di" aria-label="Diário de hoje" placeholder="Como foi o seu dia?" ${e.pronto ? '' : 'disabled'}>${esc(e.texto)}</textarea><small id="di-st" role="status">${statusDiario()}</small>${e.anteriores.map((a) => `<details><summary>${dia(a.dia)}</summary><p style="white-space:pre-wrap;overflow-wrap:anywhere">${esc(a.texto)}</p></details>`).join('')}`}</section>`;
    },
    metas() {
      const ms = D.metas(), pj = D.projecao(3).rows, pl = daPlanilha(), prox = pj[1];
      return `<section class="card hero w" style="min-height:0;padding-bottom:24px"><div><p>Sobra prevista em ${longo(prox.mes)}, com as metas separadas</p><p class="n" id="sb">${sinal(prox.resultado)}</p><p>${prox.resultado < 0 ? 'As metas e os gastos passam do que entra. Diminua um dos valores.' : 'Mude o valor de uma meta e veja a sobra mudar.'}</p></div></section>
      ${pl ? `<section class="card w"><h2>Sua reserva da planilha</h2><p>Meta de ${R(pl.meta_reserva)}, com ${R(pl.reserva_guardada)} guardados e ${R(pl.reserva_mes)} por mês.</p><button type="button" class="p" id="trazer">Acompanhar por aqui</button></section>` : ''}
      ${ms.map((m, i) => { const x = D.infoMeta(m), c = COR[i % 5], [t, tc] = situacao(x), mx = Math.max(2000, Math.ceil(Math.max(x.por, x.precisa || 0) * 1.5 / 100) * 100);
        return `<section class="card s6" style="--c:var(${c})"><div class="r">${anel(m.valor ? (m.guardado || 0) / m.valor : 0, c, 120)}<div class="x"><h2>${esc(m.descricao)}</h2><p class="n" style="font-size:26px">${R(m.guardado)}</p><small>de ${R(m.valor)}</small></div></div>
        ${x.pronta ? '' : `<label>Guardar por mês: <b id="mo-${esc(m.id)}" class="n" style="color:var(--ink);font-size:22px">${R(x.por)}</b><input type="range" id="mr-${esc(m.id)}" data-por="${esc(m.id)}" min="0" max="${mx}" step="5" value="${x.por}"></label>
        <p>${x.fim ? `Você chega lá em <b>${rot(x.fim)}</b>.` : 'Sem guardar nada, a meta não anda.'} ${x.prazo ? `<span class="m">Prazo: ${rot(x.prazo)}.</span>` : ''}</p>`}
        ${pill(t, tc)}${!x.pronta && x.precisa && (x.atraso > 0 || !x.fim) ? `<button type="button" data-usar="${esc(m.id)}" data-v="${x.precisa}">Usar ${R(x.precisa)} por mês, para chegar no prazo</button>` : ''}
        <div class="chips">${x.pronta ? '' : `<button type="button" class="p" data-guardei="${esc(m.id)}">Guardei</button>`}<button type="button" data-meta="${esc(m.id)}">Editar</button></div></section>`; }).join('')}
      <section class="card s6"><h2>Nova meta</h2><p class="m">Diga o que quer alcançar, quanto custa e até quando. O app calcula quanto guardar.</p><button type="button" class="p" data-meta="">Criar meta</button></section>`;
    },
    desejos() {
      const a = D.avaliarDesejos(), k = Math.min(12, Math.max(5, ...a.itens.map((d) => (d.mes ? Pl.mesesEntre(D.mesAtual(), d.mes) + 1 : 0))));
      const pts = ['agora', ...Array.from({ length: k }, (_, i) => Pl.addMes(D.mesAtual(), i))];
      return `<section class="card w"><h2>Quando cada compra cabe</h2><div class="lin" style="--k:${k + 1}">${pts.map((p) => { const t = a.itens.filter((d) => (p === 'agora' ? d.agora : d.mes === p)); return `<div class="${t.length ? 'tem' : ''}">${t.map((d) => `<span class="tile" style="--c:var(--rosa)" title="${esc(d.item)}">${ic(prod(d.item))}</span>`).join('')}<b></b><small>${p === 'agora' ? p : MES[+p.slice(5, 7) - 1]}</small></div>`; }).join('')}</div>
      ${a.vermelho.length ? `<p class="no cap">${a.vermelho.slice(0, 3).map(longo).join(', ')}${a.vermelho.length > 3 ? ' e outros meses' : ''} ${a.vermelho.length > 1 ? 'fecham' : 'fecha'} no vermelho. Isso é coberto antes de liberar os desejos.</p>` : ''}
      <div class="r"><span class="x">Já guardado para desejos</span><span class="n">${R(a.caixa)}</span><button type="button" id="caixa">Mudar</button></div><small>Soma o que está guardado com a sobra prevista de cada mês, na ordem da lista.</small></section>
      ${a.itens.map((d, i) => { const c = d.agora ? '--verde' : d.mes ? '--rosa' : '--cor'; return `<section class="card s6"><div class="r"><span class="tile gde" style="--c:var(${c})">${ic(prod(d.item))}</span><div class="x"><h2>${esc(d.item)}</h2><p class="n big">${R(d.preco)}</p></div><small>${i + 1}º</small></div>${pill(quando(d), c)}${barra(d.preco ? d.tem / d.preco * 100 : 0, c)}
      <p class="m">${d.agora ? 'O dinheiro já está guardado, sem mexer nas metas.' : d.falta <= 0 ? 'O dinheiro está guardado, mas faria falta nos meses no vermelho.' : `Se comprar hoje, faltam ${R(d.falta)}.${d.atrasa ? ` Tirando da meta ${esc(d.atrasa.meta)}, ela atrasa ${meses(d.atrasa.meses)}.` : ''}`}</p>
      <div class="chips"><button type="button" ${d.agora ? 'class="p"' : ''} data-comprei="${esc(d.id)}">Comprei</button>${i ? `<button type="button" id="su-${esc(d.id)}" data-subir="${esc(d.id)}">Subir prioridade</button>` : ''}<button type="button" class="t" data-des="${esc(d.id)}">Editar</button></div></section>`; }).join('')}
      <section class="card s6"><h2>O que você quer comprar?</h2><p class="m">Inclua o item e o preço, e o app diz quando cabe.</p><button type="button" class="p" data-des="">Incluir desejo</button></section>`;
    },
    inicio() {
      const l = D.livre(), sc = D.linhas().filter((x) => x.categoria === 'Sem categoria').length;
      const m = D.mesAtual(), p = D.painel(m), cont = D.config().contas, sal = D.app().saldos;
      const cc = sal.filter((s) => s.tipo !== 'Invest.'), inv = sal.filter((s) => s.tipo === 'Invest.');
      const cartoes = Object.entries(p.porConta).filter(([k, v]) => v && k !== 'Conta corrente' && cont.includes(k));
      const pj = D.projecao(4).rows;
      return `<section class="card hero s7"><div><p>${l.livre < 0 ? 'A fatura de ' + longo(l.mes) + ' já passou do que cabe em' : 'Livre para gastar na fatura de ' + longo(l.mes)}</p><p class="n">${R(Math.abs(l.livre))}</p><p>Contas fixas, parcelas e metas já separadas.</p></div>${curva(l)}</section>
      <section class="card s5"><h2>Contas</h2>${sal.length ? linha('banco', '--verde', 'Saldo em conta', ((d) => (d ? 'atualizado em ' + dia(d) : 'toque para atualizar'))(cc.map((s) => s.em).filter(Boolean).sort().pop()), sinal(soma(cc, (s) => s.saldo)), 'data-saldos') + (inv.length ? linha('alvo', '--amar', 'Reserva', esc(inv.map((s) => s.conta).join(', ')), sinal(soma(inv, (s) => s.saldo)), 'data-saldos') : '') : ''}
      ${cartoes.map(([k, v]) => linha('cartao', '--azul', esc(k), ((k2) => (k2 && k2.vence ? 'vence dia ' + k2.vence : 'fatura de ' + longo(m)))(D.app().cartoes.find((z) => z.conta === k)), R(v))).join('') || '<p class="m">Nenhuma fatura neste mês.</p>'}</section>
      ${hojeResumo()}
      ${sc ? `<section class="card aviso w"><p><b>${sc} ${sc > 1 ? 'compras' : 'compra'} sem categoria.</b></p><button type="button" data-ir="dinheiro">Conferir</button></section>` : ''}
      ${resumoPlanos()}
      <section class="card s6"><h2>Como fica ${longo(l.mes)}</h2><div class="det">${[['Receitas', l.receitas], ['Contas fixas', -l.fixas], ['Parcelas e assinaturas', -l.comprometido], ['Metas e reserva', -l.reserva], ['Compras à vista já feitas', -l.gasto]].map(([a, b]) => `<div class="r"><span>${a}</span><span class="n">${sinal(b)}</span></div>`).join('')}<div class="r"><b>Livre</b><span class="n big ${l.livre < 0 ? 'no' : ''}">${sinal(l.livre)}</span></div></div></section>
      <section class="card s6"><h2>Próximos meses, no ritmo de hoje</h2>${colunas(pj)}<small>Conta também o seu gasto médio à vista, de ${R(D.premissas().avulso_mes)} por mês.</small></section>`;
    },
    dinheiro() {
      const ls = D.linhas(), sc = ls.filter((x) => x.categoria === 'Sem categoria'), cats = D.config().categoriasDespesa, o = D.orcamentoMes(mes);
      const parc = ls.filter((x) => x.movimento === 'Despesa' && x.tipo === 'Parcelado' && x.primeiro_mes <= mes && x.ultimo_mes >= mes).sort((a, b) => b.valor_parcela - a.valor_parcela);
      const cor = ['--azul', '--rosa', '--verde', '--amar'];
      return `<div class="mes w"><button type="button" data-mes="-1" aria-label="Mês anterior">‹</button><b>${longo(mes)} de ${mes.slice(0, 4)}</b><button type="button" data-mes="1" aria-label="Próximo mês">›</button></div>
      ${sc.length ? `<section class="card w"><div class="r"><h2>Para conferir</h2>${pill(sc.length + (sc.length > 1 ? ' compras' : ' compra'), '--amar')}</div>${sc.map((x) => linha('duv', '--amar', esc(x.descricao), dia(x.data) + ', ' + esc(x.conta), R(x.valor_total)) + `<div class="chips">${cats.map((c) => `<button type="button" data-cat="${esc(x.id)}" data-c="${esc(c)}" style="display:flex;gap:8px;align-items:center;padding-inline:12px"><span style="color:var(${(EST[c] || ['', '--mut'])[1]});display:flex">${ic((EST[c] || ['ponto'])[0])}</span>${esc(c)}</button>`).join('')}</div>`).join('')}</section>` : ''}
      <section class="card s6"><h2>50/30/20 em ${longo(mes)}</h2>${o.grupos.map((g, i) => { const fut = g.categorias.includes('Aportes'); return `<div style="display:grid;gap:8px"><div class="r"><span><b>${esc(g.grupo)}</b> <small>${g.pct}%</small></span><span class="n">${R(g.gasto)}</span></div>${barra(g.uso * 100, g.uso > 1 && !fut ? '--cor' : cor[i % 4])}<small>${g.uso > 1 && !fut ? 'Passou de' : 'de'} ${R(g.limite)}</small></div>`; }).join('')}</section>
      <section class="card s6"><h2>Sobra prevista por mês</h2>${colunas(D.projecao(8).rows)}<small>Em reais, depois de contas fixas, cartões, gasto médio e reserva.</small></section>
      <section class="card w"><h2>Lançamentos de ${longo(mes)}</h2><div class="two"><input id="bq" type="search" aria-label="Buscar" placeholder="Buscar" value="${esc(busca)}"><select id="bf" aria-label="Filtrar"><option value="">Todos</option><optgroup label="Contas">${D.config().contas.map((c) => `<option value="c:${esc(c)}" ${filtro === 'c:' + c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</optgroup><optgroup label="Categorias">${cats.map((c) => `<option value="k:${esc(c)}" ${filtro === 'k:' + c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</optgroup></select></div><div id="ll" style="display:grid;gap:10px">${lista()}</div></section>
      ${contasMes()}
      <section class="card s6"><div class="r"><h2>Parcelas</h2><span class="n">${R(soma(parc, (x) => x.valor_parcela))}</span></div>${parc.slice(0, 8).map((x) => linha('cartao', '--cor', esc(x.descricao), 'última em ' + rot(x.ultimo_mes) + ', ' + esc(x.conta), R(x.valor_parcela), `data-ed="${esc(x.id)}"`)).join('') || '<p class="m">Nenhuma parcela neste mês.</p>'}${parc.length > 8 ? `<small>Mais ${parc.length - 8} na lista de lançamentos.</small>` : ''}</section>`;
    }
  };
  function hojeResumo() {
    const s = D.semanaHabitos(), i = s.dias.indexOf(s.hoje), ev = eventosDe(s.hoje), tk = tarefasDe(4), ha = s.habitos.map((h) => `<button type="button" data-marca="${esc(h.id)}" data-d="${s.hoje}" id="ih-${esc(h.id)}" aria-pressed="${h.marcados[i]}" class="hb">${esc(h.habito)}</button>`).join('');
    return `<section class="card w"><div class="r"><h2>Hoje</h2><button type="button" data-ir="dia">Abrir o dia</button></div>${ev || tk ? `<div class="hoje">${ev ? `<div style="display:grid;gap:8px;align-content:start">${ev}</div>` : ''}${tk ? `<div>${tk}</div>` : ''}</div>` : ''}${ha ? `<div class="chips">${ha}</div>` : ''}${!ev && !tk && !ha ? '<p class="m">Tarefas, agenda, hábitos e diário ficam na tela Dia.</p>' : ''}</section>`;
  }
  function resumoPlanos() {
    const ms = D.metas(), it = D.avaliarDesejos().itens, d = it[0], d2 = it.find((x) => x !== d && x.mes);
    return `<section class="card s6"><h2>Metas</h2>${ms.slice(0, 3).map((m, i) => { const [t, c] = situacao(D.infoMeta(m)); return `<div class="r">${anel(m.valor ? (m.guardado || 0) / m.valor : 0, COR[i % 5], 78)}<span class="x"><b>${esc(m.descricao)}</b><br><small style="color:var(${c})">${t}</small></span></div>`; }).join('') || '<p class="m">Nenhuma meta ainda.</p>'}<button type="button" data-ir="metas">${ms.length ? 'Ver metas' : 'Criar meta'}</button></section>
      <section class="card desejo s6">${d ? `<svg class="i arte" viewBox="0 0 24 24" aria-hidden="true"><path d="${P[prod(d.item)]}"/></svg><div><p>Próxima compra</p><p style="font:600 26px/1.15 Outfit,sans-serif;margin-top:6px">${esc(d.item)}</p><p class="n" style="margin-top:4px">${R(d.preco)}</p></div><div><p><b>${quando(d)}</b></p>${d2 ? `<p style="font-size:14px;margin-top:4px">Depois: ${esc(d2.item)}, em ${rot(d2.mes)}</p>` : ''}</div><button type="button" data-ir="desejos">Ver desejos</button>` : '<div><p>Próxima compra</p><p style="font:600 26px/1.15 Outfit,sans-serif;margin-top:6px">O que você quer comprar?</p></div><button type="button" data-ir="desejos">Incluir desejo</button>'}</section>`;
  }
  function contasMes() {
    const cs = D.contasDoMes(mes), falta = soma(cs.filter((c) => !c.pago), (c) => c.valor), hoje = D.hojeISO();
    return `<section class="card s6"><div class="r"><h2>Contas de ${longo(mes)}</h2>${cs.length ? pill(falta > 0 ? 'Falta ' + R(falta) : 'Tudo pago', falta > 0 ? '--amar' : '--verde') : ''}</div>${cs.map((c) => {
      const v = c.dia ? mes.slice(0, 8) + String(Math.min(c.dia, new Date(+mes.slice(0, 4), +mes.slice(5, 7), 0).getDate())).padStart(2, '0') : null, atraso = !c.pago && v && v < hoje;
      const sub = c.pago ? 'paga em ' + dia(c.pago) : (v ? (atraso ? 'venceu dia ' : 'vence dia ') + +v.slice(8) : 'sem vencimento') + (c.estimado ? ', valor estimado' : '');
      return `<div class="r"><button type="button" class="chk" id="pg-${esc(c.id)}" data-pago="${esc(c.id)}" aria-pressed="${!!c.pago}" aria-label="${c.pago ? 'Desmarcar' : 'Marcar como paga'}: ${esc(c.nome)}"></button>${c.cartao ? `<div class="x">${esc(c.nome)}<br><small class="${atraso ? 'no' : ''}">${sub}</small></div>` : `<button type="button" class="lanc x" data-fixa="${esc(c.id)}">${esc(c.nome)}<br><small class="${atraso ? 'no' : ''}">${sub}</small></button>`}<span class="n">${R(c.valor)}</span></div>`;
    }).join('') || '<p class="m">As contas deste mês estão na planilha antiga.</p>'}<button type="button" data-fixa="">Incluir conta fixa</button></section>`;
  }
  function colunas(rows) {
    const mx = Math.max(1, ...rows.map((x) => Math.abs(x.resultado)));
    return `<div class="cols" style="grid-template-columns:repeat(${rows.length},minmax(0,1fr))">${rows.map((x) => `<div><span class="v" style="justify-content:center">${ocultar ? '••' : (x.resultado < 0 ? '−' : '') + (Math.abs(x.resultado) >= 1000 ? (Math.abs(x.resultado) / 1000).toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' mil' : Math.round(Math.abs(x.resultado)))}</span><span><i class="${x.resultado < 0 ? 'ng' : ''}" style="height:${Math.max(3, Math.abs(x.resultado) / mx * 100)}%"></i></span><small>${MES[+x.mes.slice(5, 7) - 1]}</small></div>`).join('')}</div>`;
  }
  function lista() {
    const q = busca.toLowerCase();
    const a = D.linhas().filter((x) => x.primeiro_mes && x.primeiro_mes <= mes && x.ultimo_mes >= mes && (!q || x.descricao.toLowerCase().includes(q)) && (!filtro || (filtro[0] === 'c' ? x.conta : x.categoria) === filtro.slice(2)))
      .sort((x, y) => (!!y.pendente - !!x.pendente) || String(y.data || '').localeCompare(String(x.data || '')) || y.valor_parcela - x.valor_parcela);
    const n = mais ? a.length : 15;
    return a.slice(0, n).map((x) => {
      const [k, c] = estilo(x), pc = x.tipo === 'Parcelado' ? ', parcela ' + (Pl.mesesEntre(x.primeiro_mes, mes) + 1) + '/' + x.parcelas : x.tipo === 'Recorrente' ? ', fixo' : '';
      return linha(k, c, esc(x.descricao || 'Sem descrição'), (x.data ? dia(x.data) + ', ' : '') + esc(x.conta) + pc + (x.pendente ? ', aguardando envio' : ''), (x.movimento === 'Receita' ? '+ ' : '') + R(x.valor_parcela), `data-ed="${esc(x.id)}"`);
    }).join('') + (a.length > n ? `<button type="button" id="mais">Ver mais ${a.length - n}</button>` : '') || '<p class="m">Nada encontrado.</p>';
  }

  // ---------- navegação ----------
  const TELAS = [['inicio', 'Início', 'casa2'], ['dia', 'Dia', 'dia'], ['dinheiro', 'Dinheiro', 'cartao'], ['metas', 'Metas', 'meta'], ['desejos', 'Desejos', 'sacola']];
  const tela = () => (V[location.hash.slice(1)] ? location.hash.slice(1) : 'inicio');
  function status() {
    const b = $('sync'), n = D.pendencias(), u = D.ultimaSync(), e = D.estado.erro;
    b.classList.toggle('erro', !!e && !D.estado.sincronizando);
    b.textContent = D.estado.sincronizando ? 'Sincronizando…' : e ? (e.codigo === 'sem_login' ? 'Entre de novo para atualizar' : e.codigo === 'bloqueado' ? 'Planilha aberta no Excel' : 'Não consegui atualizar') + (n ? ', ' + n + ' aguardando envio' : '') : n ? n + ' aguardando envio' : u ? 'Atualizado às ' + new Date(u).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }) : 'Sincronizar';
  }
  function draw() {
    const esc0 = document.activeElement;
    if (esc0 && esc0.id === 'di' && tela() === 'dia') { status(); return; }
    const t = tela(), at = document.activeElement, f = at && at.id, pos = f === 'bq' || f === 'nt' ? at.selectionStart : null, novaTar = $('nt') ? $('nt').value : '';
    $('nav').innerHTML = TELAS.map((x) => `<a href="#${x[0]}" ${x[0] === t ? 'aria-current="page"' : ''}>${ic(x[2])}${x[1]}</a>`).join('') + `<button type="button" id="novo" aria-label="Lançar">${ic('mais')}Lançar</button>`;
    $('tit').textContent = TELAS.find((x) => x[0] === t)[1];
    $('v').innerHTML = D.cache() ? V[t]() : '<p class="w m">Carregando a planilha…</p>';
    $('ajustes').innerHTML = ic('ajuste');
    $('olho').innerHTML = ic(ocultar ? 'risco' : 'olho'); $('olho').setAttribute('aria-pressed', ocultar); $('olho').setAttribute('aria-label', ocultar ? 'Mostrar valores' : 'Ocultar valores');
    document.documentElement.style.colorScheme = tema;
    document.querySelector('meta[name=theme-color]').content = tema === 'dark' ? '#0d0e12' : '#f2f2f4';
    status();
    if (novaTar && $('nt')) $('nt').value = novaTar;
    if (f && $(f)) { $(f).focus({ preventScroll: true }); if (pos != null) $(f).setSelectionRange(pos, pos); }
  }
  let tm;
  function toast(msg, desfazer) {
    const t = $('toast'); t.innerHTML = `<span>${esc(msg)}</span>` + (desfazer ? '<button type="button" id="undo">Desfazer</button>' : '<span></span>'); t.hidden = false;
    clearTimeout(tm); tm = setTimeout(() => { t.hidden = true; }, desfazer ? 6000 : 3200);
    toast.desfazer = desfazer;
  }
  async function sincronizar(avisar) {
    const r = await D.sincronizar();
    if (D.estado.aviso) { toast(D.estado.aviso); D.estado.aviso = null; }
    if (r.erro && r.erro.codigo === 'sem_login') { if (!D.cache()) mostrarLogin(r.erro.message); }
    else if (avisar) toast(r.ok ? 'Tudo atualizado.' : (r.erro && r.erro.message) || 'Já estou sincronizando.');
    if (r.ok && D.pendencias() && !espera) sincronizar();
  }
  // correções esperam alguns segundos antes de ir para a planilha, para dar tempo de desfazer
  let espera = null;
  function depois() { clearTimeout(espera); espera = setTimeout(() => { espera = null; sincronizar(); }, 6200); }
  function comDesfazer(id, msg) { if (id) toast(msg, () => { toast(D.desfazer(id) ? 'Desfeito.' : 'Já foi para a planilha.'); }); else toast(msg); depois(); }

  // ---------- lançamento ----------
  let editando = null, mesManual = false, confirma = false;
  const op = (a, s) => a.map((c) => `<option ${c === s ? 'selected' : ''}>${esc(c)}</option>`).join('');
  function categorias(s) { const c = D.config(); $('fc').innerHTML = '<option value="">Decidir depois</option>' + op($('fm').value === 'Receita' ? c.categoriasReceita : c.categoriasDespesa, s); }
  function ajustarMes() { $('lab-n').hidden = $('ft').value !== 'Parcelado'; if (!mesManual) $('ff').value = D.mesFatura($('fp').value, $('fd').value || D.hojeISO(), $('fm').value).slice(0, 7); }
  let comprando = null;
  function abrirLanc(l, compra) {
    editando = l || null; mesManual = !!l; confirma = false; comprando = compra || null;
    $('l-tit').textContent = l ? 'Corrigir lançamento' : 'Novo lançamento'; $('fe').textContent = '';
    $('l-exc').hidden = !l; $('l-exc').textContent = l && l.tipo === 'Parcelado' ? 'Excluir a compra e todas as parcelas' : 'Excluir';
    $('fv').value = l ? paraCampo(l.valor_total) : ''; $('fo').value = l ? l.descricao : '';
    $('fm').value = l ? l.movimento : 'Despesa'; $('fd').value = l ? l.data || '' : D.hojeISO();
    $('fp').innerHTML = op([...new Set(D.config().contas.concat(l ? [l.conta] : []))], l && l.conta);
    categorias(l && l.categoria); $('ft').value = l ? l.tipo : 'À vista'; $('fn').value = l && l.tipo === 'Parcelado' ? l.parcelas : 2;
    if (l) $('ff').value = l.primeiro_mes.slice(0, 7);
    $('sug').innerHTML = D.sugestoes('Despesa', 40).map((s) => `<option value="${esc(s.descricao)}">`).join('');
    if (compra) { $('fv').value = paraCampo(compra.preco); $('fo').value = compra.item; }
    ajustarMes(); $('d-lanc').showModal(); if (!l) $('fv').focus();
  }
  $('fo').addEventListener('change', () => {
    if (editando) return;
    const s = D.sugestoes($('fm').value, 999).find((x) => x.descricao.toLowerCase() === $('fo').value.trim().toLowerCase());
    if (!s) return;
    if (D.config().contas.includes(s.conta)) $('fp').value = s.conta;
    if (!$('fc').value && s.categoria !== 'Sem categoria') $('fc').value = s.categoria;
    ajustarMes();
  });
  ['fm', 'fp', 'fd', 'ft'].forEach((i) => $(i).addEventListener('change', () => { if (i === 'fm') { categorias(); if ($('fm').value === 'Receita' && D.config().contas.includes('Conta corrente')) $('fp').value = 'Conta corrente'; } if (i !== 'ft' && !editando) mesManual = false; ajustarMes(); }));
  $('ff').addEventListener('change', () => { mesManual = true; });
  $('f-lanc').addEventListener('submit', (e) => {
    e.preventDefault();
    const v = lerValor($('fv').value), desc = $('fo').value.trim(), falta = [];
    if (!(v > 0)) falta.push('um valor maior que zero'); if (!desc) falta.push('a descrição'); if (!/^\d{4}-\d{2}$/.test($('ff').value)) falta.push('o mês da fatura');
    const n = parseInt($('fn').value, 10); if ($('ft').value === 'Parcelado' && !(n >= 1 && n <= 48)) falta.push('de 1 a 48 parcelas');
    if (falta.length) { $('fe').textContent = 'Falta ' + falta.join(', ') + '.'; return; }
    const d = { data: $('fd').value || null, movimento: $('fm').value, conta: $('fp').value, descricao: desc, categoria: $('fc').value || null, tipo: $('ft').value, parcelas: $('ft').value === 'Parcelado' ? n : null, valor_total: v, mes_fatura: $('ff').value + '-01' };
    $('d-lanc').close();
    if (editando) comDesfazer(D.corrigir(editando, d), 'Lançamento corrigido.');
    else { D.adicionar(d); if (comprando) D.removerDesejo(comprando.id); toast('Lançado na fatura de ' + longo(d.mes_fatura) + '.'); sincronizar(); }
  });
  $('l-exc').addEventListener('click', () => {
    if (!confirma) { confirma = true; $('l-exc').textContent = 'Toque de novo para confirmar'; return; }
    $('d-lanc').close(); comDesfazer(D.excluir(editando), 'Lançamento excluído.');
  });

  // ---------- pagamento das contas ----------
  let pagando = null;
  function pagar(id) {
    const c = D.contasDoMes(mes).find((x) => x.id === id); if (!c) return;
    if (c.varia && !c.pago) { pagando = c; $('p-tit').textContent = c.nome + ' de ' + longo(mes); $('pv').value = paraCampo(c.valor); $('pp').checked = true; $('pe').textContent = ''; $('d-pago').showModal(); return; }
    D.marcarMes(id, mes, { pago: c.pago ? null : D.hojeISO() }); depois();
  }
  $('f-pago').addEventListener('submit', (e) => {
    e.preventDefault(); const v = lerValor($('pv').value);
    if (!(v >= 0)) { $('pe').textContent = 'Digite o valor da conta.'; return; }
    D.marcarMes(pagando.id, mes, { valor: v, pago: $('pp').checked ? D.hojeISO() : null }); $('d-pago').close(); toast('Conta atualizada.'); depois();
  });

  // ---------- contas fixas e saldos ----------
  let fixa = null;
  function abrirFixa(id) {
    fixa = D.app().fixas.find((f) => f.id === id) || null;
    $('x-tit').textContent = fixa ? 'Corrigir conta fixa' : 'Nova conta fixa'; $('xn').value = fixa ? fixa.conta : ''; $('xv').value = fixa ? paraCampo(fixa.valor) : ''; $('xd').value = fixa && fixa.dia ? fixa.dia : ''; $('xm').checked = !!(fixa && fixa.varia);
    $('xe').textContent = ''; $('x-exc').hidden = !fixa; confirma = false; $('x-exc').textContent = 'Encerrar esta conta'; $('d-fixa').showModal();
  }
  $('f-fixa').addEventListener('submit', (e) => {
    e.preventDefault();
    const v = lerValor($('xv').value), dd = $('xd').value;
    if (!$('xn').value.trim() || !(v > 0) || (dd && !(+dd >= 1 && +dd <= 31))) { $('xe').textContent = 'Preencha o nome, um valor maior que zero e um dia de 1 a 31, se houver.'; return; }
    D.salvarFixa({ id: fixa && fixa.id, conta: $('xn').value, valor: v, dia: dd, varia: $('xm').checked }); $('d-fixa').close(); toast('Conta fixa salva.'); sincronizar();
  });
  $('x-exc').addEventListener('click', () => { if (!confirma) { confirma = true; $('x-exc').textContent = 'Toque de novo para confirmar'; return; } D.excluirFixa(fixa.id); $('d-fixa').close(); toast('Conta encerrada. Os meses passados continuam.'); sincronizar(); });
  function abrirSaldos() { $('se').textContent = ''; $('s-lista').innerHTML = D.app().saldos.map((s, i) => `<label>${esc(s.conta)}<input id="s${i}" inputmode="decimal" value="${esc(paraCampo(s.saldo))}"></label>`).join(''); $('d-saldos').showModal(); }
  $('f-saldos').addEventListener('submit', (e) => {
    e.preventDefault();
    const a = D.app().saldos, vs = a.map((s, i) => lerValor($('s' + i).value));
    if (vs.includes(null)) { $('se').textContent = 'Há um saldo sem número.'; return; }
    a.forEach((s, i) => D.salvarSaldo(s.conta, vs[i])); $('d-saldos').close(); toast('Saldos atualizados.'); sincronizar();
  });

  // ---------- metas e desejos ----------
  let meta = null, desejo = null, pergunta = null;
  function abrirMeta(id) {
    meta = D.metas().find((m) => m.id === id) || null; confirma = false;
    $('m-tit').textContent = meta ? 'Editar meta' : 'Nova meta'; $('mn').value = meta ? meta.descricao : ''; $('mv').value = meta ? paraCampo(meta.valor) : ''; $('mg').value = meta ? paraCampo(meta.guardado || 0) : ''; $('mz').value = meta && meta.prazo ? meta.prazo : ''; $('mz').min = D.mesAtual().slice(0, 7);
    $('mp').value = meta ? paraCampo(D.infoMeta(meta).por) : ''; $('me').textContent = ''; $('m-exc').hidden = !meta; $('m-exc').textContent = 'Excluir meta'; $('d-meta').showModal();
  }
  $('f-meta').addEventListener('submit', (e) => {
    e.preventDefault();
    const n = $('mn').value.trim(), v = lerValor($('mv').value), g = $('mg').value.trim() ? lerValor($('mg').value) : 0, z = $('mz').value, p = $('mp').value.trim() ? lerValor($('mp').value) : null;
    if (!n || !(v > 0) || !(g >= 0) || (p != null && !(p >= 0))) { $('me').textContent = 'Preencha o nome e um valor maior que zero.'; return; }
    if (z && !(meta && meta.prazo === z) && z < D.mesAtual().slice(0, 7)) { $('me').textContent = 'O prazo precisa ser deste mês em diante.'; return; }
    const m = D.salvarMeta({ id: meta && meta.id, descricao: n, valor: v, guardado: g, prazo: z || null });
    D.salvarMetaMes(m.id, p != null ? p : D.infoMeta(m).precisa || 0); $('d-meta').close(); toast('Meta salva.'); sincronizar();
  });
  $('m-exc').addEventListener('click', () => { if (!confirma) { confirma = true; $('m-exc').textContent = 'Toque de novo para confirmar'; return; } D.removerMeta(meta.id); $('d-meta').close(); toast('Meta excluída.'); sincronizar(); });
  function abrirDesejo(id) {
    desejo = D.des().desejos.find((x) => x.id === id) || null; confirma = false;
    $('w-tit').textContent = desejo ? 'Editar desejo' : 'Novo desejo'; $('wn').value = desejo ? desejo.item : ''; $('wv').value = desejo ? paraCampo(desejo.preco) : ''; $('we').textContent = ''; $('w-exc').hidden = !desejo; $('w-exc').textContent = 'Remover da lista'; $('d-des').showModal();
  }
  $('f-des').addEventListener('submit', (e) => {
    e.preventDefault(); const n = $('wn').value.trim(), v = lerValor($('wv').value);
    if (!n || !(v > 0)) { $('we').textContent = 'Preencha o item e um preço maior que zero.'; return; }
    D.salvarDesejo({ id: desejo && desejo.id, item: n, preco: v }); $('d-des').close(); toast('Desejo salvo.'); sincronizar();
  });
  $('w-exc').addEventListener('click', () => { if (!confirma) { confirma = true; $('w-exc').textContent = 'Toque de novo para confirmar'; return; } D.removerDesejo(desejo.id); $('d-des').close(); toast('Desejo removido.'); sincronizar(); });
  function perguntar(titulo, rotulo, valor, fim, minimo) { pergunta = { fim, minimo }; $('v-tit').textContent = titulo; $('v-rot').textContent = rotulo; $('vv').value = valor ? paraCampo(valor) : ''; $('ve').textContent = ''; $('d-valor').showModal(); }
  $('f-valor').addEventListener('submit', (e) => { e.preventDefault(); const v = lerValor($('vv').value); if (v == null || v < pergunta.minimo) { $('ve').textContent = pergunta.minimo ? 'Digite um valor maior que zero.' : 'Digite um valor.'; return; } $('d-valor').close(); pergunta.fim(v); sincronizar(); });
  document.addEventListener('input', (e) => { const i = e.target.dataset.por; if (i) $('mo-' + i).textContent = R(+e.target.value); });
  document.addEventListener('change', (e) => { const i = e.target.dataset.por; if (i) { D.salvarMetaMes(i, +e.target.value); depois(); } });

  // ---------- dia ----------
  let habito = null;
  function abrirHabito(id) { habito = D.plano().habitos.find((h) => h.id === id) || null; confirma = false; $('hb-tit').textContent = habito ? 'Editar hábito' : 'Novo hábito'; $('hn').value = habito ? habito.habito : ''; $('he').textContent = ''; $('h-exc').hidden = !habito; $('h-exc').textContent = 'Excluir hábito'; $('d-hab').showModal(); }
  $('f-hab').addEventListener('submit', (e) => { e.preventDefault(); const n = $('hn').value.trim(); if (!n) { $('he').textContent = 'Escreva o nome do hábito.'; return; } D.salvarItem('habitos', { ...(habito || {}), habito: n }, 'h'); $('d-hab').close(); toast('Hábito salvo.'); sincronizar(); });
  $('h-exc').addEventListener('click', () => { if (!confirma) { confirma = true; $('h-exc').textContent = 'Toque de novo: apaga também as marcações'; return; } D.removerItem('habitos', habito.id); $('d-hab').close(); toast('Hábito excluído.'); sincronizar(); });
  document.addEventListener('input', (e) => { if (e.target.id === 'di') { Di.digitar(e.target.value); $('di-st').textContent = statusDiario(); } });
  document.addEventListener('focusout', (e) => { if (e.target.id === 'di') { Di.salvar(); setTimeout(draw, 0); } });
  Di.ouvir(() => {
    if (document.activeElement && document.activeElement.id === 'di') { $('di-st').textContent = statusDiario(); if (!Di.est.salvando && $('di').value !== Di.est.texto) $('di').value = Di.est.texto; }
    else if (!$('app').hidden && tela() === 'dia') draw();
  });
  G.ouvir(() => { if (!$('app').hidden) draw(); });
  async function noGoogle(fn, msg) { try { await fn(); if (msg) toast(msg); } catch (e) { toast(e.message); draw(); } }
  document.addEventListener('submit', (e) => { if (e.target.id === 'f-tar') { e.preventDefault(); const n = $('nt').value.trim(); if (n) { $('nt').value = ''; noGoogle(() => G.criar(n), 'Tarefa incluída.'); } } });
  document.addEventListener('change', (e) => { const i = e.target.dataset.tar; if (!i) return; const t = G.tarefas().find((x) => x.id === i); if (t) noGoogle(async () => { await G.concluir(t, true); toast('Tarefa concluída.', () => noGoogle(() => G.concluir(t, false), 'Tarefa reaberta.')); }); });

  // ---------- ajustes ----------
  function abrirAjustes() { $('a-arq').value = D.arquivo(); $('a-info').textContent = (D.ultimaSync() ? 'Última leitura: ' + new Date(D.ultimaSync()).toLocaleString('pt-BR') + '.' : '') + (D.estado.erro ? ' Último erro: ' + D.estado.erro.message : ''); $('d-aj').showModal(); }
  $('f-aj').addEventListener('submit', (e) => { e.preventDefault(); if ($('a-arq').value.trim() !== D.arquivo() && D.pendencias()) { $('a-info').textContent = 'Há alterações aguardando envio. Sincronize antes de trocar o arquivo.'; return; } if (/controle 2026/i.test($('a-arq').value)) { $('a-info').textContent = 'A Controle 2026 fica só guardada. Use outro arquivo.'; return; } D.definirArquivo($('a-arq').value); $('d-aj').close(); sincronizar(true); });
  $('a-sair').addEventListener('click', () => { if (D.pendencias() || Di.pendente()) { $('a-info').textContent = 'Há alterações aguardando envio. Sincronize antes de sair.'; return; } CM.sair(); D.limpar(); Di.limpar(); G.limpar(); $('d-aj').close(); mostrarLogin(); });

  // ---------- cliques ----------
  document.addEventListener('click', (e) => {
    const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (b.id === 'novo') abrirLanc();
    else if (b.id === 'ajustes') abrirAjustes();
    else if (b.id === 'olho') { ocultar = !ocultar; guarda.por('mf.ocultar', ocultar ? '1' : '0'); draw(); }
    else if (b.id === 'tema') { tema = tema === 'dark' ? 'light' : 'dark'; guarda.por('mf.tema', tema); draw(); }
    else if (b.id === 'sync') { if (D.estado.erro && D.estado.erro.codigo === 'sem_login') entrar(); else sincronizar(true); }
    else if (b.id === 'undo') { const f = toast.desfazer; $('toast').hidden = true; if (f) f(); }
    else if (b.id === 'mais') { mais = true; $('ll').innerHTML = lista(); }
    else if ('fechar' in d) b.closest('dialog').close();
    else if (d.ir) location.hash = d.ir;
    else if (d.mes) { mes = Pl.addMes(mes, +d.mes); mais = false; draw(); }
    else if (d.cat) { const l = D.linhas().find((x) => x.id === d.cat); if (l) comDesfazer(D.corrigir(l, { categoria: d.c }), 'Categoria salva: ' + d.c + '.'); }
    else if (d.ed) { const l = D.linhas().find((x) => x.id === d.ed); if (l) abrirLanc(l); }
    else if (d.dia) { diaSel = d.dia; draw(); }
    else if ('google' in d) noGoogle(() => G.conectar());
    else if (d.marca) { D.alternarHabito(d.marca, d.d); depois(); }
    else if ('hab' in d) abrirHabito(d.hab);
    else if ('meta' in d) abrirMeta(d.meta);
    else if ('des' in d) abrirDesejo(d.des);
    else if (d.usar) { D.salvarMetaMes(d.usar, +d.v); toast('Valor mensal ajustado.'); depois(); }
    else if (d.guardei) { const m = D.metas().find((x) => x.id === d.guardei); perguntar('Guardei para ' + m.descricao, 'Quanto você guardou? (R$)', D.infoMeta(m).por, (v) => { D.guardei(m.id, v); toast('Registrado na meta.'); }, 0.01); }
    else if (d.subir) { D.subirDesejo(d.subir); depois(); }
    else if (d.comprei) { const x = D.des().desejos.find((y) => y.id === d.comprei); if (x) abrirLanc(null, x); }
    else if (b.id === 'caixa') perguntar('Guardado para desejos', 'Quanto você já tem separado só para isso? (R$)', D.des().caixa, (v) => { D.definirCaixa(v); toast('Valor atualizado.'); }, 0);
    else if (b.id === 'trazer') { const p = D.premissas(), por = p.reserva_mes, f = Math.max(0, p.meta_reserva - p.reserva_guardada); const m = D.salvarMeta({ descricao: 'Reserva de emergência', valor: p.meta_reserva, guardado: p.reserva_guardada, prazo: por ? Pl.addMes(D.mesAtual(), Math.ceil(f / por) - 1).slice(0, 7) : null }); D.salvarMetaMes(m.id, por); toast('Reserva incluída nas metas.'); sincronizar(); }
    else if (d.pago) pagar(d.pago);
    else if ('fixa' in d) abrirFixa(d.fixa);
    else if ('saldos' in d) abrirSaldos();
  });
  document.addEventListener('input', (e) => { if (e.target.id === 'bq') { busca = e.target.value; $('ll').innerHTML = lista(); } });
  document.addEventListener('change', (e) => { if (e.target.id === 'bf') { filtro = e.target.value; $('ll').innerHTML = lista(); } });
  window.addEventListener('hashchange', () => { draw(); window.scrollTo(0, 0); if (tela() === 'dia') Di.abrir(); });

  // ---------- entrada ----------
  function mostrarLogin(msg) { $('login-erro').textContent = msg || ''; $('login').hidden = false; $('app').hidden = true; document.documentElement.style.colorScheme = tema; }
  async function entrar() { $('login-erro').textContent = ''; try { await CM.entrar(); abrir(); } catch (e) { mostrarLogin(e.message || 'Não foi possível entrar.'); } }
  $('entrar').addEventListener('click', entrar);
  function abrir() { $('login').hidden = true; $('app').hidden = false; draw(); sincronizar(); G.atualizar(); if (tela() === 'dia' || Di.pendente()) Di.abrir(); }
  D.ouvir(() => { if (!$('app').hidden) draw(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden) { Di.salvar(); return; } if (CM.logado()) { if (!espera) sincronizar(); G.atualizar(); if (tela() === 'dia') Di.abrir(); } });
  window.addEventListener('online', () => { if (CM.logado() && D.pendencias()) sincronizar(); });
  if ('serviceWorker' in navigator && location.protocol === 'https:' && !(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform())) navigator.serviceWorker.register('sw.js').catch(() => {});
  CM.iniciar();
  (async () => { let erro = ''; try { await CM.concluirWeb(); } catch (e) { erro = e.message; } if (CM.logado()) abrir(); else mostrarLogin(erro); })();
})();
