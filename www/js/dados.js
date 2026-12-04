/*
 * Dados do app: cache local da planilha, fila de lançamentos ainda não gravados
 * e a sincronização com o OneDrive. Também os cálculos do resumo.
 */
(function (raiz) {
  'use strict';
  const K = { cache: 'mf.cache', fila: 'mf.fila', arquivo: 'mf.arquivo', ultimaSync: 'mf.ultimaSync' };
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
        let final = buffer;
        const pend = fila();
        if (pend.length) {
          const r = await P().acrescentarLancamentos(buffer, pend);
          if (r.buffer) {
            try { await CM.enviar(id, eTag, r.buffer); }
            catch (e) { if (e.codigo === 'conflito' && tentativa === 0) continue; throw e; }
            final = r.buffer;
          }
          const feitos = new Set(r.adicionados.concat(r.ignorados));
          gravar(K.fila, fila().filter((x) => !feitos.has(x.id)));
        }
        const dados = await P().lerPlanilha(final);
        gravar(K.cache, { ...dados, at: new Date().toISOString() });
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

  raiz.Dados = {
    estado, ouvir: (f) => estado.ouvintes.push(f), arquivo, definirArquivo, cache, fila, ultimaSync,
    adicionar, remover, sincronizar, painel, mesesDisponiveis, sugestoes, config
  };
})(window);
