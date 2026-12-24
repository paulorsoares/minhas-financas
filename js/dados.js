/*
 * Dados do app: cache local da planilha, fila de lançamentos ainda não gravados
 * e a sincronização com o OneDrive. Também os cálculos do resumo.
 */
(function (raiz) {
  'use strict';
  const K = { cache: 'mf.cache', fila: 'mf.fila', arquivo: 'mf.arquivo', ultimaSync: 'mf.ultimaSync', metas: 'mf.metas', metasAlteradas: 'mf.metasAlteradas', horizonte: 'mf.horizonte', plano: 'mf.plano', planoAlterado: 'mf.planoAlterado', ops: 'mf.ops', app: 'mf.app', appAlterado: 'mf.appAlterado', des: 'mf.des', desAlterado: 'mf.desAlterado' };
  const ARQUIVO_PADRAO = 'Controle teste.xlsx'; // vira Controle.xlsx na virada do ano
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

  // ---------- corrigir e excluir ----------
  function ops() { return ler(K.ops, []); }
  const paraDados = (l) => ({ data: l.data || null, movimento: l.movimento, conta: l.conta, descricao: l.descricao, categoria: l.categoria === 'Sem categoria' ? null : l.categoria, tipo: l.tipo, parcelas: l.tipo === 'Parcelado' ? l.parcelas : null, valor_total: +l.valor_total, mes_fatura: l.primeiro_mes });
  function enfileirar(op) { const o = { ...op, id: novoId() }; gravar(K.ops, ops().concat(o)); avisar(); return o.id; }
  function corrigir(l, mudancas) {
    const dados = { ...paraDados(l), ...mudancas };
    if (l.pendente) { gravar(K.fila, fila().map((x) => (x.id === l.id ? { ...x, ...dados } : x))); avisar(); return null; }
    return enfileirar({ acao: 'corrigir', linha: l.linha, chave: P().chaveDoLanc(l), dados });
  }
  function excluir(l) {
    if (l.pendente) { remover(l.id); return null; }
    return enfileirar({ acao: 'excluir', linha: l.linha, chave: P().chaveDoLanc(l) });
  }
  function desfazer(id) { const antes = ops(), dep = antes.filter((o) => o.id !== id); gravar(K.ops, dep); avisar(); return dep.length < antes.length; }
  function aplicarOps(base) {
    let ls = base;
    ops().forEach((o) => {
      let i = ls.findIndex((l) => l.linha === o.linha && P().chaveDoLanc(l) === o.chave);
      if (i < 0) i = ls.findIndex((l) => P().chaveDoLanc(l) === o.chave);
      if (i < 0) return;
      if (o.acao === 'excluir') { ls = ls.filter((_, k) => k !== i); return; }
      const d = o.dados, n = d.tipo === 'Parcelado' ? Math.max(1, +d.parcelas || 1) : 1;
      ls = ls.map((l, k) => (k !== i ? l : {
        ...l, data: d.data, movimento: d.movimento, conta: d.conta, descricao: String(d.descricao).trim(), categoria: d.categoria || 'Sem categoria', tipo: d.tipo, parcelas: n,
        valor_total: r2(+d.valor_total), primeiro_mes: d.mes_fatura, ultimo_mes: d.tipo === 'Recorrente' ? '2099-12-01' : P().addMes(d.mes_fatura, n - 1), valor_parcela: r2(+d.valor_total / n)
      }));
    });
    return ls;
  }

  // Linhas da planilha + correções + fila, no mesmo formato
  function linhas() {
    const c = cache();
    const base = aplicarOps(c ? c.lanc : []);
    const pend = fila().map((a) => {
      const n = a.tipo === 'Parcelado' ? Math.max(1, +a.parcelas || 1) : 1;
      return {
        id: a.id, data: a.data, movimento: a.movimento, conta: a.conta, descricao: a.descricao, categoria: a.categoria || 'Sem categoria',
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
          const r = await P().acrescentarLancamentos(final, pend, hojeISO());
          if (r.buffer) { final = r.buffer; mudou = true; }
          feitos = new Set(r.adicionados.concat(r.ignorados));
        }
        const fazer = ops();
        let resolvidas = new Set();
        if (fazer.length) {
          const r = await P().alterarLancamentos(final, fazer, hojeISO());
          if (r.buffer) { final = r.buffer; mudou = true; }
          resolvidas = new Set(r.feitos.concat(r.perdidos));
          if (r.perdidos.length) estado.aviso = r.perdidos.length + ' alteração não foi feita: o lançamento mudou na planilha.';
        }
        const appEnviado = ler(K.appAlterado, false) ? JSON.stringify(app()) : null;
        if (appEnviado) { final = await P().gravarApp(final, JSON.parse(appEnviado)); mudou = true; }
        const desEnviado = ler(K.desAlterado, false) ? JSON.stringify(des()) : null;
        if (desEnviado) { final = await P().gravarDesejos(final, JSON.parse(desEnviado)); mudou = true; }
        const enviarMetas = ler(K.metasAlteradas, false) ? JSON.stringify(metas()) : null;
        if (enviarMetas) { final = await P().gravarMetas(final, JSON.parse(enviarMetas), hojeISO()); mudou = true; }
        const enviarPlano = ler(K.planoAlterado, false) ? JSON.stringify(plano()) : null;
        if (enviarPlano) { final = await P().gravarPlano(final, JSON.parse(enviarPlano)); mudou = true; }
        if (mudou) {
          const lido = await P().lerPlanilha(final);
          const base = await P().gravarMensal(final, baseMensal(lido, appEnviado || ler(K.appAlterado, false) ? app() : { fixas: lido.fixas || [], saldos: lido.saldos || [], meses: lido.meses || [] }));
          if (base) final = base;
          try { await CM.enviar(id, eTag, final); }
          catch (e) { if (e.codigo === 'conflito' && tentativa === 0) continue; throw e; }
        }
        if (feitos.size) gravar(K.fila, fila().filter((x) => !feitos.has(x.id)));
        if (resolvidas.size) gravar(K.ops, ops().filter((o) => !resolvidas.has(o.id)));
        if (appEnviado && JSON.stringify(app()) === appEnviado) gravar(K.appAlterado, false);
        if (desEnviado && JSON.stringify(des()) === desEnviado) gravar(K.desAlterado, false);
        if (enviarMetas && JSON.stringify(metas()) === enviarMetas) gravar(K.metasAlteradas, false);
        if (enviarPlano && JSON.stringify(plano()) === enviarPlano) gravar(K.planoAlterado, false);
        const dados = await P().lerPlanilha(final);
        gravar(K.cache, { ...dados, at: new Date().toISOString() });
        if (dados.fixas && !ler(K.appAlterado, false)) gravar(K.app, { fixas: dados.fixas, saldos: dados.saldos || [], cartoes: dados.cartoes, meses: dados.meses });
        if (dados.desejos && !ler(K.desAlterado, false)) gravar(K.des, dados.desejos);
        if (dados.metas && !ler(K.metasAlteradas, false)) gravar(K.metas, dados.metas);
        if (dados.plano && !ler(K.planoAlterado, false)) gravar(K.plano, dados.plano);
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

  // ---------- contas fixas e saldos ----------
  function app() { const a = ler(K.app, null) || {}; return { fixas: a.fixas || [], saldos: a.saldos || [], cartoes: a.cartoes || [], meses: a.meses || [] }; }
  function alterarApp(fn) { const a = app(); fn(a); gravar(K.app, a); gravar(K.appAlterado, true); avisar(); }
  const fixaVale = (f, mes) => (!f.inicio || f.inicio <= mes.slice(0, 7)) && (!f.fim || f.fim >= mes.slice(0, 7));
  const fixasEm = (mes) => app().fixas.filter((f) => fixaVale(f, mes)).sort((a, b) => (a.dia || 99) - (b.dia || 99));
  const doMes = (id, mes, a = app()) => a.meses.find((x) => x.id === id && x.mes === mes.slice(0, 7)) || null;
  // Conta que muda todo mês: vale o valor real do mês; sem ele, repete o último valor real como estimativa
  function valorFixa(f, mes, a = app()) {
    const real = doMes(f.id, mes, a);
    if (real && real.valor != null) return { valor: real.valor, estimado: false };
    if (!f.varia) return { valor: f.valor, estimado: false };
    const ult = a.meses.filter((x) => x.id === f.id && x.valor != null && x.mes < mes.slice(0, 7)).sort((a, b) => b.mes.localeCompare(a.mes))[0];
    return { valor: ult ? ult.valor : f.valor, estimado: true };
  }
  // Contas fixas e faturas do mês, com vencimento e pagamento
  function contasDoMes(mes) {
    if (totalFixas(mes) == null) return [];
    const venc = (c) => (app().cartoes.find((x) => x.conta === c) || {}).vence || null;
    const cartoes = Object.entries(resumo(mes, linhas()).porConta).filter(([c, v]) => v > 0 && c !== 'Conta corrente').map(([c, v]) => ({ id: 'cartao:' + c, nome: 'Fatura ' + c, valor: r2(v), dia: venc(c), cartao: true, estimado: false }));
    const fx = fixasEm(mes).map((f) => ({ id: f.id, nome: f.conta, dia: f.dia, varia: !!f.varia, ...valorFixa(f, mes) }));
    return fx.concat(cartoes).map((c) => ({ ...c, pago: (doMes(c.id, mes) || {}).pago || null })).sort((a, b) => (a.dia || 99) - (b.dia || 99));
  }
  function marcarMes(id, mes, mud) {
    alterarApp((a) => {
      const m = mes.slice(0, 7); let x = a.meses.find((y) => y.id === id && y.mes === m);
      if (!x) { x = { mes: m, id, valor: null, pago: null }; a.meses.push(x); }
      Object.assign(x, mud);
      if (x.valor == null && !x.pago) a.meses = a.meses.filter((y) => y !== x);
    });
  }
  // Linhas de 2027 em diante para a base do Power BI
  function baseMensal(lido, a) {
    if (!a.fixas.length) return [];
    const out = [], fim = Math.max(2027, +mesAtual().slice(0, 4)) + '-12-01';
    for (let m = '2027-01-01'; m <= fim; m = P().addMes(m, 1)) {
      const at = ativosEm(lido.lanc, m), desp = at.filter((l) => l.movimento === 'Despesa');
      const de = (c) => r2(soma(desp.filter((l) => l.conta === c), (l) => l.valor_parcela));
      const receitas = r2(soma(at.filter((l) => l.movimento === 'Receita'), (l) => l.valor_parcela));
      const fx = a.fixas.filter((f) => fixaVale(f, m)).map((f) => ({ id: f.id, v: valorFixa(f, m, a).valor })), fixas = r2(soma(fx, (f) => f.v));
      const pago = r2(soma(fx.filter((f) => (doMes(f.id, m, a) || {}).pago), (f) => f.v) + soma(a.meses.filter((x) => x.mes === m.slice(0, 7) && x.pago && x.id.startsWith('cartao:')), (x) => de(x.id.slice(7))));
      out.push({ 'Mês': m, 'Total a pagar': r2(soma(desp, (l) => l.valor_parcela) + fixas), 'Pago': pago, 'Disponível': r2(soma(a.saldos, (x) => x.saldo) + receitas), 'Itaú': de('Itaú'), 'Nubank': de('Nubank'), 'Santander': de('Santander'), 'Mercado Pago': de('Mercado Pago'), 'Contas fixas': fixas, 'Receitas lançadas': receitas });
    }
    return out;
  }
  // total das contas fixas do mês; null quando o mês é anterior ao cadastro no app
  function totalFixas(mes) {
    const fs = app().fixas;
    if (!fs.length || !fs.some((f) => !f.inicio || f.inicio <= mes.slice(0, 7))) return null;
    return r2(fixasEm(mes).reduce((a, f) => a + valorFixa(f, mes).valor, 0));
  }
  // mudar o valor vale do mês atual em diante; os meses passados ficam como estavam
  function salvarFixa(f) {
    alterarApp((a) => {
      const agora = [mesAtual().slice(0, 7), ...a.fixas.map((x) => x.inicio || '')].sort()[0] > mesAtual().slice(0, 7) ? a.fixas.map((x) => x.inicio || '').sort()[0] : mesAtual().slice(0, 7);
      const i = a.fixas.findIndex((x) => x.id === f.id);
      const nova = { id: novoId(), conta: f.conta.trim(), valor: r2(+f.valor), dia: +f.dia || null, inicio: agora, fim: null, varia: !!f.varia };
      if (i < 0) { a.fixas.push(nova); return; }
      const at = a.fixas[i];
      if (at.valor === nova.valor || at.varia || !at.inicio || at.inicio >= agora) { a.fixas[i] = { ...at, conta: nova.conta, valor: nova.valor, dia: nova.dia, varia: nova.varia }; return; }
      nova.fim = at.fim; a.fixas[i] = { ...at, fim: P().addMes(agora + '-01', -1).slice(0, 7) }; a.fixas.push(nova);
      a.meses.forEach((x) => { if (x.id === at.id && x.mes >= agora) x.id = nova.id; });
    });
  }
  function excluirFixa(id) {
    alterarApp((a) => {
      const agora = mesAtual().slice(0, 7), at = a.fixas.find((x) => x.id === id);
      if (!at) return;
      if (at.inicio && at.inicio >= agora) a.fixas = a.fixas.filter((x) => x.id !== id);
      else at.fim = P().addMes(agora + '-01', -1).slice(0, 7);
    });
  }
  function salvarSaldo(conta, saldo) { alterarApp((a) => { const x = a.saldos.find((y) => y.conta === conta); if (x) { x.saldo = r2(+saldo); x.em = hojeISO(); } else a.saldos.push({ conta, tipo: 'Conta', saldo: r2(+saldo), em: hojeISO() }); }); }

  // ---------- metas e desejos ----------
  function des() { const d = ler(K.des, null) || {}; return { desejos: d.desejos || [], metaMes: d.metaMes || {}, caixa: +d.caixa || 0 }; }
  function alterarDes(fn) { const d = des(); fn(d); gravar(K.des, d); gravar(K.desAlterado, true); avisar(); }
  const guardadoNoMes = (id) => soma(plano().aportes.filter((a) => a.metaId === id && (a.data || '').slice(0, 7) === mesAtual().slice(0, 7)), (a) => +a.valor || 0);
  // Quanto vai para as metas em cada mês, a partir deste. Meta concluída deixa de separar dinheiro.
  // null = ainda não há meta com valor mensal; vale a reserva da planilha.
  function separar(meses) {
    const mm = des().metaMes, ms = metas().filter((m) => mm[m.id] != null);
    if (!ms.length) return null;
    const falta = ms.map((m) => Math.max(0, m.valor - (m.guardado || 0)));
    return Array.from({ length: meses }, (_, i) => r2(soma(ms.map((m, k) => {
      const v = Math.min(falta[k], i ? mm[m.id] : Math.max(0, mm[m.id] - guardadoNoMes(m.id))); falta[k] -= v; return v;
    }))));
  }
  function infoMeta(m) {
    const por = des().metaMes[m.id] || 0, falta = Math.max(0, r2(m.valor - (m.guardado || 0))), ini = mesAtual();
    let i = 0, f = falta;
    if (por > 0) for (; i < 600; i++) { f -= i ? por : Math.max(0, por - guardadoNoMes(m.id)); if (f <= 0.004) break; }
    const fim = falta <= 0 ? ini : por > 0 && i < 600 ? P().addMes(ini, i) : null;
    const prazo = m.prazo ? m.prazo + '-01' : null, n = prazo ? Math.max(1, P().mesesEntre(ini, prazo) + 1) : null;
    return { por, falta, pronta: falta <= 0, fim, prazo, atraso: prazo && fim ? P().mesesEntre(prazo, fim) : null, precisa: n ? Math.ceil(falta / n / 5) * 5 : null };
  }
  function salvarMetaMes(id, v) { alterarDes((d) => { d.metaMes[id] = r2(Math.max(0, +v || 0)); }); }
  function removerMeta(id) { excluirMeta(id); alterarDes((d) => { delete d.metaMes[id]; }); }
  function guardei(id, valor) { const m = metas().find((x) => x.id === id); if (!m) return; registrarAporte(id, valor); salvarMeta({ ...m, guardado: r2((m.guardado || 0) + valor) }); }
  function salvarDesejo(x) { alterarDes((d) => { const i = d.desejos.findIndex((y) => y.id === x.id), n = { id: x.id || novoId(), item: x.item.trim(), preco: r2(+x.preco) }; if (i < 0) d.desejos.push(n); else d.desejos[i] = n; }); }
  function removerDesejo(id) { alterarDes((d) => { d.desejos = d.desejos.filter((x) => x.id !== id); }); }
  function subirDesejo(id) { alterarDes((d) => { const i = d.desejos.findIndex((x) => x.id === id); if (i > 0) d.desejos.splice(i - 1, 0, d.desejos.splice(i, 1)[0]); }); }
  function definirCaixa(v) { alterarDes((d) => { d.caixa = r2(+v || 0); }); }
  // Libera na ordem da lista. O mês só vale se o dinheiro não fizer falta depois (meses no vermelho vêm antes).
  function avaliarDesejos() {
    const d = des(), rows = projecao(36).rows; let ac = d.caixa;
    const saldo = [d.caixa, ...rows.map((x) => (ac += x.resultado))], seguro = saldo.slice();
    for (let i = seguro.length - 2; i >= 0; i--) seguro[i] = Math.min(seguro[i], seguro[i + 1]);
    const alvo = metas().find((m) => (d.metaMes[m.id] || 0) > 0 && infoMeta(m).falta > 0);
    let cum = 0;
    const itens = d.desejos.map((x) => {
      const antes = cum; cum = r2(cum + x.preco);
      const q = seguro.findIndex((v) => v >= cum - 0.004), tem = Math.max(0, Math.min(x.preco, r2(d.caixa - antes))), falta = r2(x.preco - tem);
      return { ...x, agora: q === 0, mes: q > 0 ? rows[q - 1].mes : null, tem, falta, atrasa: alvo && falta > 0 ? { meta: alvo.descricao, meses: Math.ceil(falta / d.metaMes[alvo.id]) } : null };
    });
    return { itens, caixa: d.caixa, vermelho: rows.filter((x) => x.resultado < 0).map((x) => x.mes) };
  }

  // Quanto ainda cabe na próxima fatura, sem comprometer contas, parcelas e reserva
  function livre() {
    const ls = linhas(), mes = P().addMes(mesAtual(), 1), at = ativosEm(ls, mes), pr = premissas();
    const receitas = soma(at.filter((l) => l.movimento === 'Receita'), (l) => l.valor_parcela);
    const desp = at.filter((l) => l.movimento === 'Despesa');
    const avista = desp.filter((l) => l.tipo === 'À vista');
    const gasto = soma(avista, (l) => l.valor_parcela);
    const comprometido = soma(desp, (l) => l.valor_parcela) - gasto;
    const tf = totalFixas(mes), fixas = tf == null ? pr.contas_fixas : tf;
    const sp = separar(2), reserva = sp ? sp[1] : pr.reserva_mes;
    const limite = receitas - fixas - comprometido - reserva;
    return { mes, receitas: r2(receitas), fixas: r2(fixas), comprometido: r2(comprometido), reserva: r2(reserva), limite: r2(limite), gasto: r2(gasto), livre: r2(limite - gasto), avista };
  }

  // Mês da fatura = mês em que ela vence. Compras a partir do dia de fechamento vão para a seguinte.
  function mesFatura(conta, data, movimento) {
    const c = cache(), base = data.slice(0, 7) + '-01';
    const k = (c && c.config && c.config.cartoes && c.config.cartoes[conta]) || { cartao: conta !== 'Conta corrente' };
    if (movimento === 'Receita' || !k.cartao) return base;
    const cad = app().cartoes.find((x) => x.conta === conta);
    if (!cad || !cad.fecha) return P().addMes(base, 1);
    const fim = new Date(+data.slice(0, 4), +data.slice(5, 7), 0).getDate();
    const fechou = +data.slice(8, 10) >= Math.min(cad.fecha, fim) ? 1 : 0;
    return P().addMes(base, fechou + (cad.vence && cad.vence < cad.fecha ? 1 : 0));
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
    const tf = totalFixas(mes);
    const fixas = tf != null ? tf : (base ? base.contas_fixas : 0);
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
    const sp = separar(meses);
    for (let i = 0; i < meses; i++) {
      const m = P().addMes(pr.mes_inicial, i);
      const at = ativosEm(ls, m);
      const receitas = soma(at.filter((l) => l.movimento === 'Receita'), (l) => l.valor_parcela);
      const cartoes = soma(at.filter((l) => l.movimento === 'Despesa'), (l) => l.valor_parcela);
      const jaAvista = soma(ls.filter((l) => l.movimento === 'Despesa' && l.tipo === 'À vista' && l.primeiro_mes === m), (l) => l.valor_parcela);
      const avulso = Math.max(0, pr.avulso_mes - jaAvista);
      let nova = 0;
      if (compra && compra.valor > 0 && compra.parcelas > 0 && m >= compra.inicio && m < P().addMes(compra.inicio, compra.parcelas)) nova = compra.valor / compra.parcelas;
      const tf = totalFixas(m), fixas = tf == null ? pr.contas_fixas : tf;
      const resultado = receitas - cartoes - avulso - fixas - nova - (sp ? sp[i] : pr.reserva_mes);
      saldo += resultado;
      rows.push({ mes: m, receitas: r2(receitas), cartoes: r2(cartoes), avulso: r2(avulso), fixas: r2(fixas), nova: r2(nova), reserva: r2(sp ? sp[i] : pr.reserva_mes), resultado: r2(resultado), saldo: r2(saldo) });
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
  // ---------- Plano 2027 ----------
  const ORC_PADRAO = [
    { grupo: 'Necessidades', pct: 50, categorias: ['Contas fixas', 'Mercado', 'Carro', 'Casa', 'Saúde'] },
    { grupo: 'Desejos', pct: 30, categorias: ['Alimentação fora', 'Assinaturas', 'Vestuário', 'Lazer/Viagem', 'Jogos/Apps', 'Compras online', 'Outros'] },
    { grupo: 'Futuro', pct: 20, categorias: ['Aportes'] }
  ];
  const novoIdP = (p) => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  function plano() {
    const pl = ler(K.plano, null) || {};
    return {
      ano: pl.ano || 2027, palavra: pl.palavra || '', frase: pl.frase || '',
      orcamento: pl.orcamento && pl.orcamento.length ? pl.orcamento : ORC_PADRAO,
      gastosAno: pl.gastosAno || [], habitos: pl.habitos || [], habitosLog: pl.habitosLog || [],
      lista: pl.lista || [], aportes: pl.aportes || []
    };
  }
  function salvarPlano(pl) { gravar(K.plano, pl); gravar(K.planoAlterado, true); avisar(); }
  function alterarPlano(fn) { const pl = plano(); fn(pl); salvarPlano(pl); return pl; }
  function planoPendente() { return ler(K.planoAlterado, false); }

  // itens de lista (gastos, hábitos, lista): adiciona/edita/remove
  function salvarItem(colecao, item, prefixo) {
    return alterarPlano((pl) => {
      const arr = pl[colecao];
      const i = item.id ? arr.findIndex((x) => x.id === item.id) : -1;
      if (i >= 0) arr[i] = { ...arr[i], ...item }; else arr.push({ ...item, id: novoIdP(prefixo) });
    });
  }
  function removerItem(colecao, id) {
    return alterarPlano((pl) => {
      pl[colecao] = pl[colecao].filter((x) => x.id !== id);
      if (colecao === 'habitos') pl.habitosLog = pl.habitosLog.filter((x) => x.habitoId !== id);
    });
  }
  function alternarHabito(habitoId, data) {
    return alterarPlano((pl) => {
      const i = pl.habitosLog.findIndex((x) => x.habitoId === habitoId && x.data === data);
      if (i >= 0) pl.habitosLog.splice(i, 1); else pl.habitosLog.push({ data, habitoId });
    });
  }

  // orçamento 50/30/20 de um mês (fatura)
  function orcamentoMes(mes) {
    const pl = plano();
    const ls = linhas();
    const r = resumo(mes, ls);
    const renda = r.receitas > 0 ? r.receitas : soma(ls.filter((l) => l.movimento === 'Receita' && l.tipo === 'Recorrente' && l.primeiro_mes <= mes && l.ultimo_mes >= mes), (l) => l.valor_parcela);
    const desp = ativosEm(ls, mes).filter((l) => l.movimento === 'Despesa');
    const fixas = r.fixas || (premissas().contas_fixas || 0);
    const aportesMes = soma(pl.aportes.filter((a) => (a.data || '').slice(0, 7) === mes.slice(0, 7)), (a) => +a.valor || 0);
    const usadas = new Set();
    const grupos = pl.orcamento.map((g) => {
      let gasto = 0;
      g.categorias.forEach((c) => {
        usadas.add(c);
        if (c === 'Contas fixas') gasto += fixas;
        else if (c === 'Aportes') gasto += aportesMes;
        else gasto += soma(desp.filter((l) => l.categoria === c), (l) => l.valor_parcela);
      });
      const limite = r2(renda * g.pct / 100);
      return { grupo: g.grupo, pct: g.pct, categorias: g.categorias, gasto: r2(gasto), limite, uso: limite > 0 ? gasto / limite : 0 };
    });
    const semGrupo = [...new Set(desp.map((l) => l.categoria))].filter((c) => !usadas.has(c));
    const gastoPlano = soma(grupos.filter((g) => !g.categorias.includes('Aportes')), (g) => g.gasto);
    const limiteGastos = soma(grupos.filter((g) => !g.categorias.includes('Aportes')), (g) => g.limite);
    return { mes, renda: r2(renda), grupos, semGrupo, gastoPlano: r2(gastoPlano), limiteGastos: r2(limiteGastos) };
  }

  // gastos do ano: quanto separar por mês
  function gastosAno() {
    const pl = plano();
    const ini = mesAtual() > pl.ano + '-01-01' ? mesAtual() : pl.ano + '-01-01';
    const itens = pl.gastosAno.map((g) => {
      const venc = (g.mes || pl.ano + '-12') + '-01';
      const n = +g.parcelas || 1;
      const meses = n > 1 ? n : Math.max(1, P().mesesEntre(ini, venc) + 1);
      return { ...g, porMes: r2((+g.valor || 0) / meses), forma: n > 1 ? n + 'x' : 'à vista' };
    }).sort((a, b) => String(a.mes).localeCompare(String(b.mes)));
    return { itens, totalMes: r2(soma(itens, (i) => i.porMes)) };
  }

  // calendário do ano: o que acontece em cada mês
  function calendario() {
    const pl = plano();
    const meses = [];
    for (let i = 1; i <= 12; i++) meses.push({ mes: pl.ano + '-' + String(i).padStart(2, '0'), itens: [] });
    const achar = (m) => meses.find((x) => x.mes === (m || '').slice(0, 7));
    metas().forEach((m) => { const x = achar(m.prazo); if (x) x.itens.push({ tipo: 'sonho', texto: m.descricao }); });
    pl.gastosAno.forEach((g) => { const x = achar(g.mes); if (x) x.itens.push({ tipo: 'gasto', texto: g.item }); });
    pl.lista.forEach((l) => { const x = achar(l.mes); if (x) x.itens.push({ tipo: 'lista', texto: l.item, feito: l.feito }); });
    return meses;
  }

  // semana atual dos hábitos (segunda a domingo)
  function semanaHabitos(refISO) {
    const pl = plano();
    const ref = new Date((refISO || hojeISO()) + 'T12:00:00');
    const dow = (ref.getDay() + 6) % 7; // 0 = segunda
    const dias = [];
    for (let i = 0; i < 7; i++) { const d = new Date(ref); d.setDate(ref.getDate() - dow + i); dias.push(d.toISOString().slice(0, 10)); }
    const feitos = new Set(pl.habitosLog.map((x) => x.habitoId + '|' + x.data));
    return { dias, hoje: hojeISO(), habitos: pl.habitos.map((h) => ({ ...h, marcados: dias.map((d) => feitos.has(h.id + '|' + d)), total: dias.filter((d) => feitos.has(h.id + '|' + d)).length })) };
  }

  function registrarAporte(metaId, valor) {
    alterarPlano((pl) => { pl.aportes.push({ id: novoIdP('a'), data: hojeISO(), metaId, valor: r2(+valor) }); });
  }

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

  function limpar() { Object.values(K).filter((k) => k !== K.arquivo).forEach((k) => localStorage.removeItem(k)); estado.erro = null; }

  raiz.Dados = {
    limpar,
    linhas, ops, corrigir, excluir, desfazer, app, contasDoMes, marcarMes, fixasEm, totalFixas, salvarFixa, excluirFixa, salvarSaldo, livre, mesFatura, resumo,
    pendencias: () => fila().length + ops().length + [K.appAlterado, K.desAlterado, K.metasAlteradas, K.planoAlterado].filter((k) => ler(k, false)).length,
    des, separar, infoMeta, salvarMetaMes, removerMeta, guardei, salvarDesejo, removerDesejo, subirDesejo, definirCaixa, avaliarDesejos,
    estado, ouvir: (f) => estado.ouvintes.push(f), arquivo, definirArquivo, cache, fila, ultimaSync,
    adicionar, remover, sincronizar, painel, mesesDisponiveis, sugestoes, config,
    premissas, projecao, horizonte, definirHorizonte, alertas, ritmo, mediasCategoria,
    metas, salvarMeta, excluirMeta, metasPendentes, planoMeta, mesAtual,
    plano, alterarPlano, planoPendente, salvarItem, removerItem, alternarHabito, orcamentoMes, gastosAno, calendario, semanaHabitos, registrarAporte, hojeISO
  };
})(window);
