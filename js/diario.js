/*
 * Diário: um arquivo de texto por dia, em uma pasta do OneDrive separada da planilha.
 * O texto só fica no aparelho enquanto não foi enviado.
 */
(function (raiz) {
  'use strict';
  const PASTA = 'Meu Controle - Diario', K = 'mf.diario';
  const D = () => raiz.Dados, CM = () => raiz.ContaMicrosoft;
  const est = { dia: null, texto: '', salvo: '', eTag: null, pronto: false, salvando: false, erro: null, anteriores: [] };
  const ouvintes = []; const avisar = () => ouvintes.forEach((f) => f());
  const url = (dia) => '/me/drive/root:/' + encodeURIComponent(PASTA) + '/' + dia + '.txt';
  const rascunho = () => { try { return JSON.parse(localStorage.getItem(K) || 'null'); } catch (e) { return null; } };
  const guardar = (r) => { if (r) localStorage.setItem(K, JSON.stringify(r)); else localStorage.removeItem(K); };

  async function texto(item) {
    const u = item['@microsoft.graph.downloadUrl'];
    const r = u ? await fetch(u) : await CM().graph('/me/drive/items/' + item.id + '/content');
    if (!r.ok) throw new Error('Não consegui ler o diário (' + r.status + ').');
    return (await r.text()).replace(/^\uFEFF/, '');
  }
  async function lerDia(dia) {
    const r = await CM().graph(url(dia));
    if (r.status === 404) return { texto: '', eTag: null };
    if (!r.ok) throw new Error('Não consegui abrir o diário (' + r.status + ').');
    const item = await r.json();
    return { texto: await texto(item), eTag: item.eTag };
  }
  async function escrever(dia, txt, eTag) {
    const r = await CM().graph(url(dia) + ':/content' + (eTag ? '' : '?@microsoft.graph.conflictBehavior=fail'), { method: 'PUT', headers: { 'Content-Type': 'text/plain; charset=utf-8', ...(eTag ? { 'If-Match': eTag } : {}) }, body: txt });
    if (r.status === 412 || r.status === 409) return null;
    if (!r.ok) throw new Error('Não consegui salvar o diário (' + r.status + ').');
    return (await r.json()).eTag;
  }
  // Outro aparelho mudou o mesmo dia: junta os dois textos em vez de escolher um
  const juntar = (la, aqui) => (!la || aqui.includes(la) ? aqui : la.includes(aqui) ? la : la.trimEnd() + '\n\n' + aqui);

  // Envia um texto que ficou pendente, do dia em que foi escrito
  async function enviar(dia, txt, eTag) {
    let e = await escrever(dia, txt, eTag);
    for (let i = 0; e == null && i < 3; i++) { const la = await lerDia(dia); txt = juntar(la.texto, txt); e = await escrever(dia, txt, la.eTag); }
    if (e == null) throw new Error('O diário está mudando em outro aparelho. Tente de novo.');
    return { texto: txt, eTag: e };
  }

  async function abrir() {
    const hoje = D().hojeISO();
    if (est.carregando || est.salvando || (est.pronto && est.dia === hoje)) return;
    est.carregando = true; est.erro = null;
    try {
      const r = rascunho();
      if (r && r.dia !== hoje) { await enviar(r.dia, r.texto, r.eTag); guardar(null); }
      const la = await lerDia(hoje);
      const local = r && r.dia === hoje ? r.texto : null;
      Object.assign(est, { dia: hoje, eTag: la.eTag, salvo: la.texto, texto: local != null ? (r.eTag === la.eTag ? local : juntar(la.texto, local)) : la.texto, pronto: true });
      const l = await CM().graph('/me/drive/root:/' + encodeURIComponent(PASTA) + ':/children?$orderby=name%20desc&$top=8');
      if (l.ok) {
        const it = (await l.json()).value.filter((x) => /^\d{4}-\d{2}-\d{2}\.txt$/.test(x.name) && x.name.slice(0, 10) < hoje).slice(0, 5);
        est.anteriores = await Promise.all(it.map(async (x) => ({ dia: x.name.slice(0, 10), texto: await texto(x) })));
      }
    } catch (e) { est.erro = e; } finally { est.carregando = false; avisar(); }
    if (est.pronto && est.texto !== est.salvo) salvar();
  }
  let t;
  function digitar(txt) {
    est.texto = txt; guardar({ dia: est.dia, texto: txt, eTag: est.eTag });
    clearTimeout(t); t = setTimeout(salvar, 1500);
  }
  async function salvar() {
    clearTimeout(t);
    if (!est.pronto || est.salvando || est.texto === est.salvo) return;
    est.salvando = true; est.erro = null; avisar();
    const envio = est.texto;
    try {
      const r = await enviar(est.dia, envio, est.eTag);
      est.eTag = r.eTag; est.salvo = r.texto;
      if (est.texto === envio) { est.texto = r.texto; guardar(null); } else guardar({ dia: est.dia, texto: est.texto, eTag: est.eTag });
    } catch (e) { est.erro = e; } finally { est.salvando = false; avisar(); }
    if (!est.erro && est.texto !== est.salvo) t = setTimeout(salvar, 800);
  }
  const pendente = () => !!rascunho();
  function limpar() { guardar(null); Object.assign(est, { dia: null, texto: '', salvo: '', eTag: null, pronto: false, erro: null, anteriores: [] }); }
  raiz.Diario = { est, abrir, digitar, salvar, pendente, limpar, ouvir: (f) => ouvintes.push(f) };
})(window);
