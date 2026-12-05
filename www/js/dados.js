/*
 * Dados do app: cache local da planilha, fila de lançamentos ainda não gravados
 * e a sincronização com o OneDrive. Também os cálculos do resumo.
 */
(function (raiz) {
  'use strict';
  const K = { cache: 'mf.cache', fila: 'mf.fila', arquivo: 'mf.arquivo', ultimaSync: 'mf.ultimaSync', metas: 'mf.metas', metasAlteradas: 'mf.metasAlteradas', horizonte: 'mf.horizonte' };
  const ARQUIVO_PADRAO = 'Controle 2026.xlsx';
  const P = () => raiz.Planilha;
  const r2 = (v) => Math.round(v * 100) / 100;
  const ler = (k, padrao) => { try { const v = localStorage.getItem(k); return v == null ? padrao : JSON.parse(v); } catch (e) { return padrao; } };
  const gravar = (k, v) => localStorage.setItem(k, JSON.stringify(v));

  const estado = { sincronizando: false, ouvintes: [] };
  const avisar = () => estado.ouvintes.forEach((f) => { try { f(); } catch (e) { console.error(e); } });

  function arquivo() { return ler(K.arquivo, ARQUIVO_PADRAO); }
  function definirArquivo(nome) { gravar(K.arquivo, (nome || '').trim() || ARQUIVO_PADRAO); }
  function cache() { return ler(K.cache, null); }
  function fila() { return ler(K.fila, []); }
  function ultimaSync() { return ler(K.ultimaSync, null); }

  function novoId() { return 'f' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }

  function adicionar(l) {
    const f = fila();
    f.push({ ...l, id: novoId(), criado_em: new Date().toISOString() });
    gravar(K.fila, f);
    avisar();
  }
  function remover(id) { gravar(K.fila, fila().filter((x) => x.id !== id)); avisar(); }

  // Linhas da planilha + fila, no mesmo formato
  function linhas() {
    const c = cache();
    const base = c ? c.lanc : [];
    const pend = fila().map((a) => {
      const n = a.tipo === 'Parcelado' ? Math.max(1, +a.parcelas || 1) : 1;
      return {
        id: a.id, data: a.data, movimento: a.movimento, conta: a.conta, descricao: a.descricao, categoria: a.categoria,
        tipo: a.tipo, parcelas: n, valor_total: +a.valor_total, primeiro_mes: a.mes_fatura,
        ultimo_mes: a.tipo === 'Recorrente' ? '2099-12-01' : P().addMes(a.mes_fatura, n - 1),
        valor_parcela: r2(+a.valor_total / n), pendente: true
      };
    });
    return base.concat(pend);
  }

  async function sincronizar() {
    if (estado.sincronizando) return { ok: false, motivo: 'em andamento' };
    estado.sincronizando = true; estado.erro = null; avisar();
    const CM = raiz.ContaMicrosoft;
    try {
      for (let tentativa = 0; tentativa < 2; tentativa++) {
        const { buffer, eTag, id } = await CM.baixar(arquivo());
        let final = buffer, mudou = false, feitos = new Set();
        const pend = fila();
        if (pend.length) {
          const r = await P().acrescentarLancamentos(final, pend);
          if (r.buffer) { final = r.buffer; mudou = true; }
          feitos = new Set(r.adicionados.concat(r.ignorados));
        }
        const enviarMetas = ler(K.metasAlteradas, false);
        if (enviarMetas) { final = await P().gravarMetas(final, metas()); mudou = true; }
        if (mudou) {
          try { await CM.enviar(id, eTag, final); }
          catch (e) { if (e.codigo === 'conflito' && tentativa === 0) continue; throw e; }
        }
        if (feitos.size) gravar(K.fila, fila().filter((x) => !feitos.has(x.id)));
        if (enviarMetas) gravar(K.metasAlteradas, false);
        const dados = await P().lerPlanilha(final);
        gravar(K.cache, { ...dados, at: new Date().toISOString() });
        if (dados.metas && !ler(K.metasAlteradas, false)) gravar(K.metas, dados.metas);
        gravar(K.ultimaSync, new Date().toISOString());
        return { ok: true };
      }
      return { ok: false };
    } catch (e) {
      estado.erro = e;
      return { ok: false, erro: e };
    } finally {
      estado.sincronizando = false; avisar();
    }
  }

  // ---------- cálculos ----------
  const VIVO_DESDE = '2026-11-01'; // a partir daqui os cartões vêm dos lançamentos
  function resumo(mes, ls) {
    const c = cache();
    const mensal = c ? c.mensal : [];
    const base = mensal.find((r) => r.mes === mes) || null;
    const vivo = mes >= VIVO_DESDE || !base;
    const ativos = ls.filter((l) => l.primeiro_mes && l.primeiro_mes <= mes && l.ultimo_mes >= mes);
    const porConta = {};
    if (vivo) ativos.filter((l) => l.movimento === 'Despesa').forEach((l) => { porConta[l.conta] = (porConta[l.conta] || 0) + l.valor_parcela; });
    else Object.assign(porConta, { 'Itaú': base.itau, 'Nubank': base.nubank, 'Santander': base.santander, 'Mercado Pago': base.mercado_pago });
    const cartoes = Object.values(porConta).reduce((a, b) => a + (b || 0), 0);
    const fixas = base ? base.contas_fixas : 0;
    const receitas = vivo ? ativos.filter((l) => l.movimento === 'Receita').reduce((a, l) => a + l.valor_parcela, 0) : base.receitas;
    const disponivel = base ? base.disponivel - base.receitas + receitas : null;
    return { mes, ativos, porConta, cartoes: r2(cartoes), fixas: r2(fixas), receitas: r2(receitas), despesas: r2(cartoes + fixas), saldo: disponivel == null ? null : r2(disponivel - cartoes - fixas) };
  }

  function painel(mes) {
    const ls = linhas();
    const r = resumo(mes, ls);
    const ant = resumo(P().addMes(mes, -1), ls);
    const variacao = ant.despesas ? Math.round(((r.despesas - ant.despesas) / ant.despesas) * 1000) / 10 : null;
    let futuras = 0;
    ls.filter((l) => l.movimento === 'Despesa' && l.tipo === 'Parcelado' && l.ultimo_mes > mes).forEach((l) => {
      for (let m = l.primeiro_mes > mes ? l.primeiro_mes : P().addMes(mes, 1); m <= l.ultimo_mes; m = P().addMes(m, 1)) futuras += l.valor_parcela;
    });
    const contas = Object.entries(r.porConta).filter(([, v]) => v).map(([nome, v]) => ({ nome, valor: r2(v) }));
    if (r.fixas) contas.push({ nome: 'Contas fixas', valor: r.fixas });
    contas.sort((a, b) => b.valor - a.valor);
    const cat = {};
    r.ativos.filter((l) => l.movimento === 'Despesa').forEach((l) => { cat[l.categoria] = (cat[l.categoria] || 0) + l.valor_parcela; });
    const categorias = Object.entries(cat).map(([nome, v]) => ({ nome, valor: r2(v) })).sort((a, b) => b.valor - a.valor);
    const serie = [];
    for (let i = 5; i >= 0; i--) { const m = P().addMes(mes, -i); serie.push({ mes: m, valor: resumo(m, ls).despesas }); }
    const itens = r.ativos.map((l) => {
      const n = P().mesesEntre(l.primeiro_mes, mes) + 1;
      return {
        id: l.id, descricao: l.descricao, categoria: l.categoria, conta: l.conta, pendente: !!l.pendente, data: l.data || '',
        parcela: l.tipo === 'Parcelado' ? n + '/' + l.parcelas : (l.tipo === 'Recorrente' ? 'fixo' : ''),
        valor: l.movimento === 'Receita' ? l.valor_parcela : -l.valor_parcela
      };
    }).sort((a, b) => (b.pendente - a.pendente) || String(b.data).localeCompare(String(a.data)) || (Math.abs(b.valor) - Math.abs(a.valor)));
    return { ...r, variacao, futuras: r2(futuras), contas, categorias, serie, itens, pendentes: fila().length };
  }

  function mesesDisponiveis() {
    const c = cache();
    const hoje = new Date();
    const atual = hoje.getFullYear() + '-' + String(hoje.getMonth() + 1).padStart(2, '0') + '-01';
    let ini = c && c.mensal.length ? c.mensal[0].mes : atual;
    let fim = c && c.mensal.length ? c.mensal[c.mensal.length - 1].mes : atual;
    const lim = P().addMes(atual, 12);
    linhas().forEach((l) => { if (l.primeiro_mes && l.primeiro_mes > fim && l.primeiro_mes <= lim) fim = l.primeiro_mes; });
    if (atual > fim) fim = atual;
    if (atual < ini) ini = atual;
    const out = [];
    for (let m = ini; m <= fim; m = P().addMes(m, 1)) out.push(m);
    return out;
  }

  // Sugestões para lançar rápido: descrições recentes com conta e categoria
  function sugestoes(movimento, max = 8) {
    const vistos = new Map();
    const ls = linhas().filter((l) => l.movimento === movimento && l.descricao);
    ls.sort((a, b) => String(b.data || b.primeiro_mes).localeCompare(String(a.data || a.primeiro_mes)));
    for (const l of ls) {
      const k = l.descricao.trim().toLowerCase();
      if (!vistos.has(k)) vistos.set(k, { descricao: l.descricao.trim(), conta: l.conta, categoria: l.categoria, vezes: 0 });
      vistos.get(k).vezes++;
    }
    return [...vistos.values()].sort((a, b) => b.vezes - a.vezes).slice(0, max);
  }

  function config() {
    const c = cache();
    const cfg = c && c.config ? c.config : {};
    return {
      contas: cfg.contas && cfg.contas.length ? cfg.contas : ['Itaú', 'Nubank', 'Mercado Pago', 'Santander', 'Conta corrente'],
      categoriasDespesa: cfg.categoriasDespesa && cfg.categoriasDespesa.length ? cfg.categoriasDespesa : ['Mercado', 'Carro', 'Alimentação fora', 'Casa', 'Saúde', 'Assinaturas', 'Vestuário', 'Lazer/Viagem', 'Jogos/Apps', 'Compras online', 'Outros'],
      categoriasReceita: cfg.categoriasReceita && cfg.categoriasReceita.length ? cfg.categoriasReceita : ['Salário', 'Reembolso', 'Outras receitas']
    };
  }

  // ---------- v2: premissas, projeção, metas, alertas ----------
  const mesAtual = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-01'; };
  const hojeISO = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const soma = (arr, f) => arr.reduce((a, x) => a + (f ? f(x) : x), 0);
  const ativosEm = (ls, m) => ls.filter((l) => l.primeiro_mes && l.primeiro_mes <= m && l.ultimo_mes >= m);

  function premissas() {
    const c = cache();
    const pr = (c && c.premissas) || {};
    const mensal = c ? c.mensal : [];
    const ultimo = mensal.length ? mensal[mensal.length - 1] : null;
    const ls = linhas();
    const ini = mesAtual();
    // gasto avulso estimado: média das compras à vista do mês anterior e deste (igual à aba Projeção)
    const avista = (m) => soma(ls.filter((l) => l.movimento === 'Despesa' && l.tipo === 'À vista' && l.primeiro_mes === m), (l) => l.valor_parcela);
    const avulsoCalc = Math.round(((avista(P().addMes(ini, -1)) + avista(ini)) / 2) / 10) * 10;
    return {
      mes_inicial: ini,
      saldo_inicial: pr.saldo_inicial != null ? pr.saldo_inicial : (ultimo ? r2(ultimo.disponivel - ultimo.receitas) : 0),
      contas_fixas: pr.contas_fixas != null ? pr.contas_fixas : (ultimo ? ultimo.contas_fixas : 0),
      avulso_mes: avulsoCalc || pr.avulso_mes || 0,
      reserva_mes: pr.separar_reserva ? (pr.reserva_mes || 0) : 0,
      meta_reserva: pr.meta_reserva, reserva_guardada: pr.reserva_guardada,
      da_planilha: !!c && !!c.premissas
    };
  }

  function horizonte() { return ler(K.horizonte, 12); }
  function definirHorizonte(n) { gravar(K.horizonte, Math.max(1, Math.min(36, parseInt(n, 10) || 12))); }

  // Projeção mês a mês, com a mesma lógica da aba Projeção. compra = {valor, parcelas, inicio}
  function projecao(meses, compra) {
    const pr = premissas();
    const ls = linhas();
    const rows = [];
    let saldo = pr.saldo_inicial;
    for (let i = 0; i < meses; i++) {
      const m = P().addMes(pr.mes_inicial, i);
      const at = ativosEm(ls, m);
      const receitas = soma(at.filter((l) => l.movimento === 'Receita'), (l) => l.valor_parcela);
      const cartoes = soma(at.filter((l) => l.movimento === 'Despesa'), (l) => l.valor_parcela);
      const jaAvista = soma(ls.filter((l) => l.movimento === 'Despesa' && l.tipo === 'À vista' && l.primeiro_mes === m), (l) => l.valor_parcela);
      const avulso = Math.max(0, pr.avulso_mes - jaAvista);
      let nova = 0;
      if (compra && compra.valor > 0 && compra.parcelas > 0 && m >= compra.inicio && m < P().addMes(compra.inicio, compra.parcelas)) nova = compra.valor / compra.parcelas;
      const resultado = receitas - cartoes - avulso - pr.contas_fixas - nova - pr.reserva_mes;
      saldo += resultado;
      rows.push({ mes: m, receitas: r2(receitas), cartoes: r2(cartoes), avulso: r2(avulso), fixas: r2(pr.contas_fixas), nova: r2(nova), reserva: r2(pr.reserva_mes), resultado: r2(resultado), saldo: r2(saldo) });
    }
    const menor = rows.reduce((a, r) => (a == null || r.saldo < a.saldo ? r : a), null);
    const negativo = rows.find((r) => r.saldo < 0) || null;
    return { rows, premissas: pr, final: rows.length ? rows[rows.length - 1].saldo : pr.saldo_inicial, menor, negativo, mediaResultado: rows.length ? r2(soma(rows, (r) => r.resultado) / rows.length) : 0 };
  }

  // média mensal por categoria nas últimas faturas com dados de lançamento (até 3)
  function mediasCategoria(ate) {
    const ls = linhas();
    const meses = [];
    for (let i = 1; i <= 3; i++) { const m = P().addMes(ate, -i); if (m >= VIVO_DESDE) meses.push(m); }
    if (!meses.length) meses.push(ate);
    const tot = {};
    meses.forEach((m) => ativosEm(ls, m).filter((l) => l.movimento === 'Despesa').forEach((l) => { tot[l.categoria] = (tot[l.categoria] || 0) + l.valor_parcela; }));
    const out = {};
    Object.entries(tot).forEach(([k, v]) => { out[k] = r2(v / meses.length); });
    return { medias: out, meses };
  }

  function alertas(mes) {
    const out = [];
    const ls = linhas();
    const atual = {};
    ativosEm(ls, mes).filter((l) => l.movimento === 'Despesa').forEach((l) => { atual[l.categoria] = (atual[l.categoria] || 0) + l.valor_parcela; });
    const { medias, meses } = mediasCategoria(mes);
    if (mes >= VIVO_DESDE && meses.length && meses[0] !== mes) {
      Object.entries(atual).forEach(([cat, v]) => {
        const md = medias[cat] || 0;
        if (v > 150 && v > md * 1.3 && v - md > 100) out.push({ tipo: 'alta', peso: v - md, texto: cat + ' está ' + (md ? Math.round((v / md - 1) * 100) + '% acima' : 'bem acima') + ' da média', detalhe: 'R$ ' + v.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) + ' nesta fatura · média R$ ' + md.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) });
      });
    }
    const prox = P().addMes(mes, 1);
    const novas = ls.filter((l) => l.movimento === 'Despesa' && l.tipo === 'Parcelado' && l.primeiro_mes === prox);
    const vNovas = soma(novas, (l) => l.valor_parcela);
    if (vNovas > 200) out.push({ tipo: 'parcela', peso: vNovas, texto: 'Parcelas novas começam em ' + prox.slice(5, 7) + '/' + prox.slice(2, 4), detalhe: novas.length + ' compra(s) · R$ ' + vNovas.toLocaleString('pt-BR', { maximumFractionDigits: 0 }) + ' por mês' });
    if (mes === mesAtual()) {
      const pj = projecao(horizonte());
      if (pj.negativo) out.push({ tipo: 'risco', peso: 1e9, texto: 'Pela projeção, o saldo fica negativo em ' + pj.negativo.mes.slice(5, 7) + '/' + pj.negativo.mes.slice(2, 4), detalhe: 'Veja a aba Projeção para simular cortes' });
    }
    metas().forEach((m) => {
      const pl = planoMeta(m);
      if (pl.status === 'dificil') out.push({ tipo: 'meta', peso: 5e8, texto: 'Meta "' + m.descricao + '" está fora do ritmo', detalhe: 'Abra Metas para ver o plano' });
    });
    return out.sort((a, b) => b.peso - a.peso).slice(0, 4);
  }

  // ritmo de gastos: compras com data neste mês até hoje x mesmo período do mês anterior
  function ritmo() {
    const hoje = hojeISO();
    const dia = +hoje.slice(8, 10);
    const ini = hoje.slice(0, 7) + '-01';
    const antIni = P().addMes(ini, -1);
    const antFim = antIni.slice(0, 8) + String(Math.min(dia, 28)).padStart(2, '0');
    const ls = linhas().filter((l) => l.movimento === 'Despesa' && l.data);
    const atual = soma(ls.filter((l) => l.data >= ini && l.data <= hoje), (l) => l.valor_total);
    const anterior = soma(ls.filter((l) => l.data >= antIni && l.data <= antFim), (l) => l.valor_total);
    return { dia, atual: r2(atual), anterior: r2(anterior), temDados: anterior > 0 || atual > 0 };
  }

  // ---------- metas ----------
  function metas() { return ler(K.metas, []); }
  function salvarMetas(lista) { gravar(K.metas, lista); gravar(K.metasAlteradas, true); avisar(); }
  function salvarMeta(m) {
    const lista = metas();
    const i = lista.findIndex((x) => x.id === m.id);
    const item = { ...m, id: m.id || 'm' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), valor: r2(+m.valor), guardado: r2(+m.guardado || 0) };
    if (i >= 0) lista[i] = item; else lista.push(item);
    salvarMetas(lista);
    return item;
  }
  function excluirMeta(id) { salvarMetas(metas().filter((m) => m.id !== id)); }
  function metasPendentes() { return ler(K.metasAlteradas, false); }

  const PRIORIDADE = ['Alimentação fora', 'Jogos/Apps', 'Lazer/Viagem', 'Compras online', 'Vestuário', 'Assinaturas', 'Outros', 'Mercado', 'Carro', 'Casa', 'Saúde'];
  const ESSENCIAIS = ['Mercado', 'Carro', 'Casa', 'Saúde'];

  function planoMeta(meta) {
    const ini = mesAtual();
    const falta = Math.max(0, r2(meta.valor - (meta.guardado || 0)));
    const nMeses = meta.prazo ? Math.max(1, P().mesesEntre(ini, meta.prazo + '-01') + 1) : null;
    const porMes = nMeses ? r2(falta / nMeses) : null;
    const pj = projecao(Math.max(nMeses || 12, 3));
    const janela = pj.rows.slice(0, nMeses || 12);
    const sobraMedia = janela.length ? r2(soma(janela, (r) => r.resultado) / janela.length) : 0;
    // outras metas com prazo consomem parte da sobra
    const outras = metas().filter((m) => m.id !== meta.id && m.prazo).map((m) => {
      const f = Math.max(0, m.valor - (m.guardado || 0));
      return f / Math.max(1, P().mesesEntre(ini, m.prazo + '-01') + 1);
    });
    const disponivel = r2(sobraMedia - soma(outras));
    const progresso = meta.valor > 0 ? Math.min(1, (meta.guardado || 0) / meta.valor) : 0;
    if (falta <= 0) return { status: 'concluida', falta, porMes: 0, nMeses, disponivel, sobraMedia, progresso, sugestoes: [], texto: 'Meta atingida! 🎉' };
    let status, previsao = null;
    if (porMes != null) status = disponivel >= porMes ? 'ok' : (disponivel >= porMes * 0.6 ? 'apertado' : 'dificil');
    else status = disponivel > 0 ? 'ok' : 'dificil';
    if (disponivel > 0) previsao = P().addMes(ini, Math.ceil(falta / disponivel) - 1);
    // sugestões de corte para cobrir a diferença
    const gap = porMes != null ? r2(porMes - Math.max(0, disponivel)) : 0;
    const sugestoes = [];
    if (gap > 0) {
      const { medias } = mediasCategoria(ini);
      let coberto = 0;
      const cats = Object.keys(medias).sort((a, b) => {
        const pa = PRIORIDADE.indexOf(a), pb = PRIORIDADE.indexOf(b);
        return (pa < 0 ? 99 : pa) - (pb < 0 ? 99 : pb) || medias[b] - medias[a];
      });
      for (const c of cats) {
        if (coberto >= gap) break;
        const pct = ESSENCIAIS.includes(c) ? 0.1 : 0.3;
        const possivel = r2(medias[c] * pct);
        if (possivel < 20) continue;
        const usar = Math.min(possivel, r2(gap - coberto));
        coberto += usar;
        sugestoes.push({ categoria: c, media: medias[c], corte: r2(usar), pct: Math.round((usar / medias[c]) * 100) });
      }
      const pr = premissas();
      return {
        status, falta, porMes, nMeses, disponivel, sobraMedia, progresso, previsao, gap, sugestoes,
        cobreTudo: coberto >= gap - 1, restante: r2(Math.max(0, gap - coberto)), reservaMes: pr.reserva_mes
      };
    }
    return { status, falta, porMes, nMeses, disponivel, sobraMedia, progresso, previsao, gap: 0, sugestoes };
  }

  raiz.Dados = {
    estado, ouvir: (f) => estado.ouvintes.push(f), arquivo, definirArquivo, cache, fila, ultimaSync,
    adicionar, remover, sincronizar, painel, mesesDisponiveis, sugestoes, config,
    premissas, projecao, horizonte, definirHorizonte, alertas, ritmo, mediasCategoria,
    metas, salvarMeta, excluirMeta, metasPendentes, planoMeta, mesAtual
  };
})(window);
