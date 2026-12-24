/*
 * Google Tarefas (a mesma lista que o Muse usa) e Google Agenda, só leitura.
 * O acesso dura cerca de uma hora; depois, um toque renova.
 */
(function (raiz) {
  'use strict';
  const CLIENT_ID = '1079230034533-66chtbicrhqtul418qavgvahmrcqb5pf.apps.googleusercontent.com'; // público; só funciona no endereço do app
  const ESCOPOS = 'https://www.googleapis.com/auth/tasks https://www.googleapis.com/auth/calendar.events.readonly';
  const K = 'mf.google', API = 'https://tasks.googleapis.com/tasks/v1', CAL = 'https://www.googleapis.com/calendar/v3';
  const ler = () => { try { return JSON.parse(localStorage.getItem(K) || 'null') || {}; } catch (e) { return {}; } };
  const gravar = (m) => localStorage.setItem(K, JSON.stringify({ ...ler(), ...m }));
  const est = { carregando: false, erro: null };
  const ouvintes = []; const avisar = () => ouvintes.forEach((f) => f());
  const id = () => raiz.__googleTeste || CLIENT_ID;
  const disponivel = () => !!id();
  const conectado = () => { const g = ler(); return !!g.token && Date.now() < g.expira; };
  const usado = () => !!ler().token;

  let gsi;
  function biblioteca() {
    if (raiz.google && raiz.google.accounts) return Promise.resolve();
    return gsi || (gsi = new Promise((ok, erro) => { const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.onload = ok; s.onerror = () => { gsi = null; erro(new Error('Não consegui abrir o login do Google.')); }; document.head.appendChild(s); }));
  }
  async function conectar() {
    await biblioteca();
    await new Promise((ok, erro) => {
      raiz.google.accounts.oauth2.initTokenClient({
        client_id: id(), scope: ESCOPOS, prompt: usado() ? '' : 'consent',
        callback: (r) => { if (r.error) return erro(new Error('O Google não autorizou: ' + (r.error_description || r.error))); gravar({ token: r.access_token, expira: Date.now() + (Number(r.expires_in || 3600) - 60) * 1000 }); ok(); },
        error_callback: (e) => erro(new Error(e && e.type === 'popup_closed' ? 'A janela do Google foi fechada.' : 'O navegador bloqueou a janela do Google.'))
      }).requestAccessToken();
    });
    return atualizar();
  }
  async function api(url, op = {}) {
    const r = await fetch(url, { ...op, headers: { Authorization: 'Bearer ' + ler().token, ...(op.body ? { 'Content-Type': 'application/json' } : {}) } });
    if (r.status === 401) { gravar({ expira: 0 }); throw Object.assign(new Error('O acesso ao Google expirou.'), { codigo: 'expirou' }); }
    if (!r.ok) throw new Error('O Google respondeu com erro (' + r.status + ').');
    return r.status === 204 ? null : r.json();
  }
  async function todas(url) { const out = []; let p = ''; do { const r = await api(url + (p ? '&pageToken=' + encodeURIComponent(p) : '')); out.push(...(r.items || [])); p = r.nextPageToken; } while (p); return out; }
  const isoDe = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');

  async function atualizar() {
    if (!conectado() || est.carregando) return;
    est.carregando = true; est.erro = null;
    try {
      const listas = await todas(API + '/users/@me/lists?maxResults=100');
      const tarefas = (await Promise.all(listas.map(async (l) => (await todas(API + '/lists/' + encodeURIComponent(l.id) + '/tasks?maxResults=100&showCompleted=false')).filter((t) => t.title && !t.parent).map((t) => ({ id: t.id, lista: l.id, nomeLista: l.title, titulo: t.title, prazo: t.due ? t.due.slice(0, 10) : null, pos: t.position }))))).flat();
      const h = new Date(), seg = new Date(h.getFullYear(), h.getMonth(), h.getDate() - (h.getDay() + 6) % 7), fim = new Date(seg.getFullYear(), seg.getMonth(), seg.getDate() + 7);
      const ev = await todas(CAL + '/calendars/primary/events?singleEvents=true&orderBy=startTime&maxResults=250&timeMin=' + encodeURIComponent(seg.toISOString()) + '&timeMax=' + encodeURIComponent(fim.toISOString()));
      const eventos = ev.filter((e) => e.status !== 'cancelled' && !(e.attendees || []).some((a) => a.self && a.responseStatus === 'declined')).map((e) => {
        const d = e.start.dateTime ? new Date(e.start.dateTime) : null;
        // evento de dia inteiro termina no dia seguinte, segundo o Google
        return { titulo: e.summary || 'Sem título', local: e.location || '', dia: d ? isoDe(d) : e.start.date, ate: d ? null : e.end.date, hora: d ? String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') : null };
      });
      gravar({ tarefas, eventos, principal: (listas[0] || {}).id || null, at: Date.now() });
    } catch (e) { est.erro = e; } finally { est.carregando = false; avisar(); }
  }
  async function concluir(t, feito) {
    await api(API + '/lists/' + encodeURIComponent(t.lista) + '/tasks/' + encodeURIComponent(t.id), { method: 'PATCH', body: JSON.stringify(feito ? { status: 'completed' } : { status: 'needsAction', completed: null }) });
    await atualizar();
  }
  async function criar(titulo) { await api(API + '/lists/' + encodeURIComponent(ler().principal || '@default') + '/tasks', { method: 'POST', body: JSON.stringify({ title: titulo }) }); await atualizar(); }
  const tarefas = () => (ler().tarefas || []).slice().sort((a, b) => (a.prazo || '9').localeCompare(b.prazo || '9') || String(a.pos).localeCompare(String(b.pos)));
  const eventos = (dia) => (ler().eventos || []).filter((e) => (e.ate ? e.dia <= dia && dia < e.ate : e.dia === dia)).sort((a, b) => (a.hora || '').localeCompare(b.hora || ''));
  function limpar() { localStorage.removeItem(K); }
  raiz.Google = { est, disponivel, conectado, usado, conectar, atualizar, concluir, criar, tarefas, eventos, limpar, quando: () => ler().at || 0, ouvir: (f) => ouvintes.push(f) };
})(window);
