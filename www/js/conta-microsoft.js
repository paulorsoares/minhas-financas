/*
 * Login na conta Microsoft (pessoal) com OAuth 2.0 + PKCE e acesso ao OneDrive.
 * - O login abre no navegador do sistema e volta para o app pelo endereço
 *   com.paulo.minhasfinancas://auth (configurado no registro do Azure).
 * - A troca do código por token usa o HTTP nativo do Capacitor, porque a Microsoft
 *   não aceita essa troca vinda de dentro de uma página para apps do tipo "celular".
 */
(function (raiz) {
  'use strict';
  const CLIENT_ID = '36edaa6a-8684-4995-ac9f-e4956cfcf6d8';
  const REDIRECT = 'com.paulo.minhasfinancas://auth';
  const AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0';
  const ESCOPOS = 'Files.ReadWrite offline_access User.Read';
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const K = { tokens: 'mf.tokens', pkce: 'mf.pkce' };

  const plugins = () => (raiz.Capacitor && raiz.Capacitor.Plugins) || {};
  const ehNativo = () => !!(raiz.Capacitor && raiz.Capacitor.isNativePlatform && raiz.Capacitor.isNativePlatform());

  function b64url(bytes) {
    let s = '';
    new Uint8Array(bytes).forEach((b) => { s += String.fromCharCode(b); });
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function aleatorio(n) { const a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }

  function lerTokens() { try { return JSON.parse(localStorage.getItem(K.tokens) || 'null'); } catch (e) { return null; } }
  function salvarTokens(t) {
    const atual = lerTokens() || {};
    const novo = {
      access_token: t.access_token,
      refresh_token: t.refresh_token || atual.refresh_token,
      expira: Date.now() + (Number(t.expires_in || 3600) - 120) * 1000
    };
    localStorage.setItem(K.tokens, JSON.stringify(novo));
    return novo;
  }

  async function postToken(campos) {
    const corpo = Object.entries(campos).map(([k, v]) => encodeURIComponent(k) + '=' + encodeURIComponent(v)).join('&');
    const Http = plugins().CapacitorHttp;
    let status, dados;
    if (Http && ehNativo()) {
      const r = await Http.request({ method: 'POST', url: AUTH + '/token', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, data: corpo });
      status = r.status; dados = typeof r.data === 'string' ? JSON.parse(r.data) : r.data;
    } else {
      const r = await fetch(AUTH + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: corpo });
      status = r.status; dados = await r.json();
    }
    if (status >= 400 || !dados.access_token) {
      const e = new Error((dados && (dados.error_description || dados.error)) || 'Falha no login');
      e.codigo = dados && dados.error;
      throw e;
    }
    return salvarTokens(dados);
  }

  let esperandoLogin = null;
  async function tratarRetorno(url) {
    if (!url || !url.startsWith(REDIRECT)) return;
    const q = new URL(url.replace(REDIRECT, 'https://retorno/auth')).searchParams;
    const pkce = JSON.parse(sessionStorage.getItem(K.pkce) || localStorage.getItem(K.pkce) || 'null');
    try { if (plugins().Browser) await plugins().Browser.close(); } catch (e) { /* nem todo Android permite fechar */ }
    const fim = esperandoLogin; esperandoLogin = null;
    if (!fim) return;
    if (q.get('error')) return fim.rejeitar(new Error(q.get('error_description') || q.get('error')));
    if (!pkce || q.get('state') !== pkce.state) return fim.rejeitar(new Error('Retorno de login inválido. Tente de novo.'));
    try {
      const t = await postToken({ client_id: CLIENT_ID, grant_type: 'authorization_code', code: q.get('code'), redirect_uri: REDIRECT, code_verifier: pkce.verifier, scope: ESCOPOS });
      localStorage.removeItem(K.pkce);
      fim.resolver(t);
    } catch (e) { fim.rejeitar(e); }
  }

  function iniciar() {
    const App = plugins().App;
    if (App && App.addListener) App.addListener('appUrlOpen', (ev) => tratarRetorno(ev.url));
  }

  async function entrar() {
    const verifier = aleatorio(48);
    const desafio = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    const state = aleatorio(16);
    localStorage.setItem(K.pkce, JSON.stringify({ verifier, state }));
    const url = AUTH + '/authorize?' + new URLSearchParams({
      client_id: CLIENT_ID, response_type: 'code', redirect_uri: REDIRECT, response_mode: 'query',
      scope: ESCOPOS, state, code_challenge: desafio, code_challenge_method: 'S256', prompt: 'select_account'
    }).toString();
    const p = new Promise((resolver, rejeitar) => { esperandoLogin = { resolver, rejeitar }; });
    if (plugins().Browser) await plugins().Browser.open({ url });
    else raiz.open(url, '_blank');
    return p;
  }

  function sair() { localStorage.removeItem(K.tokens); }
  function logado() { const t = lerTokens(); return !!(t && t.refresh_token); }

  async function token() {
    const t = lerTokens();
    if (!t) throw Object.assign(new Error('Entre com sua conta Microsoft.'), { codigo: 'sem_login' });
    if (t.access_token && Date.now() < t.expira) return t.access_token;
    try {
      const n = await postToken({ client_id: CLIENT_ID, grant_type: 'refresh_token', refresh_token: t.refresh_token, scope: ESCOPOS, redirect_uri: REDIRECT });
      return n.access_token;
    } catch (e) {
      if (e.codigo === 'invalid_grant') { sair(); e.codigo = 'sem_login'; e.message = 'Sua sessão expirou. Entre de novo.'; }
      throw e;
    }
  }

  async function graph(caminho, opcoes = {}) {
    const tk = await token();
    const r = await fetch(caminho.startsWith('http') ? caminho : GRAPH + caminho, {
      ...opcoes, headers: { Authorization: 'Bearer ' + tk, ...(opcoes.headers || {}) }
    });
    return r;
  }

  const caminhoItem = (arquivo) => '/me/drive/root:/' + arquivo.split('/').map(encodeURIComponent).join('/');

  async function usuario() {
    const r = await graph('/me?$select=displayName,userPrincipalName');
    if (!r.ok) throw new Error('Não consegui ler seus dados (' + r.status + ').');
    return r.json();
  }

  // Baixa o arquivo; devolve { buffer, eTag, id }
  async function baixar(arquivo) {
    const r = await graph(caminhoItem(arquivo) + '?$select=id,eTag,name,size,@microsoft.graph.downloadUrl');
    if (r.status === 404) throw Object.assign(new Error('Não encontrei "' + arquivo + '" no seu OneDrive.'), { codigo: 'nao_encontrado' });
    if (!r.ok) throw new Error('Erro ao acessar o OneDrive (' + r.status + ').');
    const item = await r.json();
    const url = item['@microsoft.graph.downloadUrl'];
    let buffer;
    try {
      const d = await fetch(url);
      if (!d.ok) throw new Error('download ' + d.status);
      buffer = await d.arrayBuffer();
    } catch (e) {
      const d = await graph('/me/drive/items/' + item.id + '/content');
      if (!d.ok) throw new Error('Não consegui baixar a planilha (' + d.status + ').');
      buffer = await d.arrayBuffer();
    }
    return { buffer, eTag: item.eTag, id: item.id };
  }

  // Envia o arquivo só se ninguém mudou desde o download (If-Match)
  async function enviar(id, eTag, buffer) {
    const r = await graph('/me/drive/items/' + id + '/content', {
      method: 'PUT',
      headers: { 'If-Match': eTag, 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
      body: buffer
    });
    if (r.status === 412) throw Object.assign(new Error('A planilha mudou enquanto eu gravava.'), { codigo: 'conflito' });
    if (r.status === 423) throw Object.assign(new Error('A planilha está aberta e bloqueada no Excel.'), { codigo: 'bloqueado' });
    if (!r.ok) throw new Error('Não consegui gravar a planilha (' + r.status + ').');
    return r.json();
  }

  raiz.ContaMicrosoft = { iniciar, entrar, sair, logado, token, usuario, baixar, enviar };
})(window);
