/*
 * Leitura e escrita do Controle 2026.xlsx direto no XML do arquivo.
 * - lerPlanilha(buffer): devolve as tabelas tblLanc e tblMensal já convertidas.
 * - acrescentarLancamentos(buffer, pendentes): acrescenta linhas no fim da tblLanc,
 *   com as mesmas fórmulas da tabela e os resultados já calculados, sem mexer em
 *   formatação, validações ou outras abas. Devolve o novo arquivo.
 * Funciona no navegador (window.Planilha) e no Node (module.exports), com JSZip.
 */
(function (raiz) {
  'use strict';
  const JSZipRef = (typeof module !== 'undefined' && module.exports) ? require('jszip') : raiz.JSZip;
  const EPOCA = Date.UTC(1899, 11, 30);
  const DIA = 86400000;

  const serialParaISO = (n) => new Date(EPOCA + Math.round(Number(n)) * DIA).toISOString().slice(0, 10);
  const isoParaSerial = (iso) => Math.round((Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - EPOCA) / DIA);
  const addMes = (iso, n) => { const y = +iso.slice(0, 4), m = +iso.slice(5, 7) - 1 + n; const yy = y + Math.floor(m / 12), mm = ((m % 12) + 12) % 12 + 1; return yy + '-' + String(mm).padStart(2, '0') + '-01'; };
  const mesesEntre = (a, b) => (+b.slice(0, 4) - +a.slice(0, 4)) * 12 + (+b.slice(5, 7) - +a.slice(5, 7));
  const desesc = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const colNum = (c) => c.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  const colLetra = (n) => { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
  const r2 = (v) => Math.round(v * 100) / 100;

  async function abrir(buffer) {
    const zip = await JSZipRef.loadAsync(buffer);
    const txt = async (p) => { const f = zip.file(p); return f ? f.async('string') : null; };
    const wb = await txt('xl/workbook.xml');
    const wbRels = await txt('xl/_rels/workbook.xml.rels');
    const ssXml = (await txt('xl/sharedStrings.xml')) || '';
    const shared = [];
    for (const m of ssXml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
      let t = '';
      for (const p of m[1].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) t += p[1];
      shared.push(desesc(t));
    }
    // abas e suas tabelas
    const abas = {};
    for (const m of wb.matchAll(/<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)) {
      const rel = new RegExp('Id="' + m[2] + '"[^>]*Target="([^"]+)"').exec(wbRels) || new RegExp('Target="([^"]+)"[^>]*Id="' + m[2] + '"').exec(wbRels);
      if (rel) abas[desesc(m[1])] = 'xl/' + rel[1].replace(/^\/?xl\//, '');
    }
    const tabelas = {};
    for (const caminho of Object.values(abas)) {
      const relsPath = caminho.replace('worksheets/', 'worksheets/_rels/') + '.rels';
      const rels = await txt(relsPath);
      if (!rels) continue;
      for (const m of rels.matchAll(/Target="([^"]*tables\/[^"]+)"/g)) {
        const tPath = 'xl/tables/' + m[1].split('/').pop();
        const tXml = await txt(tPath);
        const nome = /<table [^>]*\bname="([^"]+)"/.exec(tXml);
        if (nome) tabelas[nome[1]] = { tPath, tXml, sheetPath: caminho };
      }
    }
    return { zip, txt, wb, shared, abas, tabelas };
  }

  function lerCelulas(sheetXml, shared, r1, r2l, c1, c2) {
    const linhas = {};
    const reRow = /<row [^>]*\br="(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g;
    let m;
    while ((m = reRow.exec(sheetXml))) {
      const r = +m[1];
      if (r < r1 || r > r2l || !m[2]) continue;
      const vals = {};
      for (const c of m[2].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const col = colNum(c[1]);
        if (col < c1 || col > c2) continue;
        const attrs = c[2], corpo = c[3] || '';
        const t = (/\bt="([^"]+)"/.exec(attrs) || [])[1];
        let v = null;
        if (t === 'inlineStr') { const x = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(corpo); v = x ? desesc(x[1]) : ''; }
        else {
          const x = /<v>([\s\S]*?)<\/v>/.exec(corpo);
          if (x) {
            if (t === 's') v = shared[+x[1]];
            else if (t === 'str' || t === 'e') v = desesc(x[1]);
            else if (t === 'b') v = x[1] === '1';
            else v = Number(x[1]);
          }
        }
        vals[col - c1] = v;
      }
      linhas[r] = vals;
    }
    return linhas;
  }

  function lerTabela(info, sheetXml, shared) {
    const ref = /<table [^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(info.tXml);
    const c1 = colNum(ref[1]), r1 = +ref[2], c2 = colNum(ref[3]), rUlt = +ref[4];
    const cols = [...info.tXml.matchAll(/<tableColumn [^>]*\bname="([^"]+)"/g)].map((m) => desesc(m[1]));
    const cel = lerCelulas(sheetXml, shared, r1 + 1, rUlt, c1, c2);
    const rows = [];
    for (let r = r1 + 1; r <= rUlt; r++) {
      const v = cel[r] || {};
      const o = { _linha: r };
      cols.forEach((nome, i) => { o[nome] = v[i] === undefined ? null : v[i]; });
      rows.push(o);
    }
    return { rows, ref: { c1, r1, c2, rUlt }, cols };
  }

  async function lerPlanilha(buffer) {
    const p = await abrir(buffer);
    const tl = p.tabelas.tblLanc, tm = p.tabelas.tblMensal;
    if (!tl) throw new Error('Não encontrei a tabela tblLanc na planilha.');
    const shLanc = await p.txt(tl.sheetPath);
    const lancT = lerTabela(tl, shLanc, p.shared);
    const iso = (v) => (typeof v === 'number' && v > 0) ? serialParaISO(v) : null;
    const num = (v) => (typeof v === 'number' ? v : (v == null || v === '' ? 0 : Number(v) || 0));
    const lanc = lancT.rows.filter((r) => r['Movimento']).map((r, i) => ({
      id: 'p' + r._linha,
      linha: r._linha,
      data: iso(r['Data']),
      movimento: r['Movimento'],
      conta: r['Conta/Cartão'] || 'Sem conta',
      descricao: r['Descrição'] == null ? '' : String(r['Descrição']),
      categoria: r['Categoria'] || 'Sem categoria',
      tipo: r['Tipo'] || 'À vista',
      parcelas: num(r['Nº parcelas']) || 1,
      valor_total: r2(num(r['Valor total'])),
      mes: iso(r['Mês (manual)']),
      primeiro_mes: iso(r['1º mês']),
      ultimo_mes: iso(r['Último mês']),
      valor_parcela: r2(num(r['Valor parcela'])),
      saldo_pagar: r2(num(r['Saldo a pagar']))
    }));
    let mensal = [];
    if (tm) {
      const shM = tm.sheetPath === tl.sheetPath ? shLanc : await p.txt(tm.sheetPath);
      const mT = lerTabela(tm, shM, p.shared);
      mensal = mT.rows.filter((r) => typeof r['Mês'] === 'number').map((r) => ({
        mes: serialParaISO(r['Mês']),
        total_pagar: r2(num(r['Total a pagar'])), pago: r2(num(r['Pago'])), disponivel: r2(num(r['Disponível'])),
        itau: r2(num(r['Itaú'])), nubank: r2(num(r['Nubank'])), santander: r2(num(r['Santander'])),
        mercado_pago: r2(num(r['Mercado Pago'])), contas_fixas: r2(num(r['Contas fixas'])), receitas: r2(num(r['Receitas lançadas']))
      }));
    }
    // listas da aba Config (contas e categorias), se existir
    const config = { contas: [], categoriasDespesa: [], categoriasReceita: [], cartoes: {} };
    const cfgPath = p.abas['Config'];
    if (cfgPath) {
      const cfg = lerCelulas(await p.txt(cfgPath), p.shared, 2, 40, 1, 6);
      for (let r = 2; r <= 40; r++) {
        const v = cfg[r] || {};
        if (r <= 20 && v[0] && typeof v[0] === 'string' && !/^Dia de fechamento|^Para criar/.test(v[0])) { config.contas.push(v[0]); config.cartoes[v[0]] = { cartao: v[1] === 'Sim', fechamento: num(v[2]) || null }; }
        if (v[4] && typeof v[4] === 'string') (v[5] === 'Receita' ? config.categoriasReceita : config.categoriasDespesa).push(v[4]);
      }
    }
    // premissas da aba Projeção (valores calculados pelo Excel na última vez que foi aberto)
    let premissas = null;
    const projPath = p.abas['Projeção'];
    if (projPath) {
      const pr = lerCelulas(await p.txt(projPath), p.shared, 5, 34, 3, 3);
      const v = (r) => (pr[r] || {})[0];
      premissas = {
        mes_inicial: typeof v(5) === 'number' ? serialParaISO(v(5)) : null,
        saldo_inicial: typeof v(6) === 'number' ? r2(v(6)) : null,
        contas_fixas: typeof v(7) === 'number' ? r2(v(7)) : null,
        avulso_mes: typeof v(8) === 'number' ? r2(v(8)) : null,
        meta_reserva: typeof v(29) === 'number' ? r2(v(29)) : null,
        reserva_guardada: typeof v(30) === 'number' ? r2(v(30)) : null,
        reserva_mes: typeof v(31) === 'number' ? r2(v(31)) : null,
        separar_reserva: v(32) === 'Sim'
      };
    }
    // metas (aba Metas, tabela tblMetas), se já existir
    let metas = null;
    const tMetas = p.tabelas.tblMetas;
    if (tMetas) {
      const mT = lerTabela(tMetas, await p.txt(tMetas.sheetPath), p.shared);
      metas = mT.rows.filter((r) => r['Meta'] && r['Valor alvo']).map((r) => ({
        id: r['ID'] ? String(r['ID']) : 'm' + r._linha,
        descricao: String(r['Meta']),
        valor: r2(num(r['Valor alvo'])),
        prazo: /^\d{4}-\d{2}/.test(String(r['Prazo'] || '')) ? String(r['Prazo']).slice(0, 7) : null,
        guardado: r2(num(r['Já guardado'])),
        criada_em: r['Criada em'] ? String(r['Criada em']) : null
      }));
    }
    const plano = await lerPlano(p);
    const { fixas, saldos, cartoes, meses } = await lerApp(p);
    const desejos = await lerDesejos(p);
    return { lanc, mensal, config, premissas, metas, plano, fixas, saldos, cartoes, meses, desejos };
  }

  // Cria ou reescreve a aba "Metas" com a tabela tblMetas
  const COLS_METAS = ['ID', 'Meta', 'Valor alvo', 'Prazo', 'Já guardado', 'Falta', 'Por mês até o prazo', 'Atualizada em'];
  async function gravarMetas(buffer, metas, hojeISO) {
    const p = await abrir(buffer);
    const hoje = hojeISO || new Date().toISOString().slice(0, 10);
    const linhas = [COLS_METAS];
    for (const m of metas) {
      const falta = Math.max(0, r2(m.valor - (m.guardado || 0)));
      let porMes = '';
      if (m.prazo) { const n = mesesEntre(hoje.slice(0, 7) + '-01', m.prazo + '-01') + 1; porMes = n > 0 ? r2(falta / n) : falta; }
      linhas.push([m.id, m.descricao, r2(m.valor), m.prazo || '', r2(m.guardado || 0), falta, porMes, hoje]);
    }
    if (linhas.length === 1) linhas.push(['', '', '', '', '', '', '', '']);
    const ult = linhas.length;
    const ultCol = colLetra(COLS_METAS.length);
    const cel = (c, r, v) => (v === '' || v == null) ? '' : (typeof v === 'number' ? `<c r="${c}${r}"><v>${v}</v></c>` : `<c r="${c}${r}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`);
    const sheetData = '<sheetData>' + linhas.map((ln, i) => `<row r="${i + 1}">` + ln.map((v, j) => cel(colLetra(j + 1), i + 1, v)).join('') + '</row>').join('') + '</sheetData>';
    const ref = `A1:${ultCol}${ult}`;
    const t = p.tabelas.tblMetas;
    if (t) {
      let sh = await p.txt(t.sheetPath);
      sh = sh.replace(/<sheetData\s*\/>|<sheetData>[\s\S]*?<\/sheetData>/, sheetData);
      sh = sh.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="${ref}"/>`);
      let tab = t.tXml.replace(/(<table [^>]*\bref=")[^"]+"/, (_, a) => a + ref + '"').replace(/(<autoFilter ref=")[^"]+"/, (_, a) => a + ref + '"');
      p.zip.file(t.sheetPath, sh);
      p.zip.file(t.tPath, tab);
    } else {
      const nomes = Object.keys(p.zip.files);
      const prox = (re) => Math.max(0, ...nomes.map((n) => { const m = re.exec(n); return m ? +m[1] : 0; })) + 1;
      const nSheet = prox(/^xl\/worksheets\/sheet(\d+)\.xml$/);
      const nTab = prox(/^xl\/tables\/table(\d+)\.xml$/);
      let maxId = 0;
      for (const n of nomes.filter((x) => /^xl\/tables\/table\d+\.xml$/.test(x))) { const x = await p.txt(n); const m = /<table [^>]*\bid="(\d+)"/.exec(x); if (m) maxId = Math.max(maxId, +m[1]); }
      const sheetPath = `xl/worksheets/sheet${nSheet}.xml`, tabPath = `xl/tables/table${nTab}.xml`;
      const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const larguras = [12, 34, 14, 10, 14, 14, 18, 14];
      const sh = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS}" xmlns:r="${NSR}"><dimension ref="${ref}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${larguras.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>${sheetData}<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`;
      const tab = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="${NS}" id="${maxId + 1}" name="tblMetas" displayName="tblMetas" ref="${ref}" totalsRowShown="0"><autoFilter ref="${ref}"/><tableColumns count="${COLS_METAS.length}">${COLS_METAS.map((c, i) => `<tableColumn id="${i + 1}" name="${esc(c)}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleMedium7" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
      p.zip.file(sheetPath, sh);
      p.zip.file(tabPath, tab);
      p.zip.file(`xl/worksheets/_rels/sheet${nSheet}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${NSR}/table" Target="../tables/table${nTab}.xml"/></Relationships>`);
      let rels = await p.txt('xl/_rels/workbook.xml.rels');
      let rid = 'rIdMetas', k = 1; while (rels.includes(`Id="${rid}"`)) rid = 'rIdMetas' + (++k);
      rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="${NSR}/worksheet" Target="worksheets/sheet${nSheet}.xml"/></Relationships>`);
      p.zip.file('xl/_rels/workbook.xml.rels', rels);
      const maxSheetId = Math.max(0, ...[...p.wb.matchAll(/<sheet [^>]*sheetId="(\d+)"/g)].map((m) => +m[1]));
      let wb = p.wb.replace('</sheets>', `<sheet name="Metas" sheetId="${maxSheetId + 1}" r:id="${rid}"/></sheets>`);
      p.zip.file('xl/workbook.xml', wb);
      let ct = await p.txt('[Content_Types].xml');
      ct = ct.replace('</Types>', `<Override PartName="/${sheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/${tabPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>`);
      p.zip.file('[Content_Types].xml', ct);
    }
    const tipoSaida = (typeof module !== 'undefined' && module.exports) ? 'nodebuffer' : 'arraybuffer';
    return p.zip.generateAsync({ type: tipoSaida, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // resultado das fórmulas J a N de um lançamento
  function calcular(pd, valor, refMes) {
    const tipo = pd.tipo;
    const parc = tipo === 'Parcelado' ? Math.max(1, parseInt(pd.parcelas, 10) || 1) : null;
    const qtd = parc || 1;
    const primeiro = pd.mes_fatura.slice(0, 7) + '-01';
    const ultimo = tipo === 'Recorrente' ? '2099-12-01' : addMes(primeiro, qtd - 1);
    const vparc = valor / qtd;
    let sit;
    if (refMes < primeiro) sit = 'A iniciar';
    else if (refMes > ultimo) sit = 'Quitada';
    else if (tipo === 'Parcelado') sit = String(mesesEntre(primeiro, refMes) + 1).padStart(2, '0') + '/' + String(qtd).padStart(2, '0');
    else sit = tipo === 'Recorrente' ? 'Fixo' : 'À vista';
    const saldo = tipo === 'Parcelado' && pd.movimento !== 'Receita' ? vparc * Math.max(0, Math.min(qtd, mesesEntre(refMes, ultimo) + 1)) : 0;
    return { tipo, parc, primeiro, ultimo, vparc, sit, saldo };
  }
  const chaveLanc = (data, conta, desc, valor, mes) => [data || '', conta || '', String(desc || '').trim().toLowerCase(), r2(+valor || 0).toFixed(2), (mes || '').slice(0, 7)].join('|');
  const isoOuNada = (v) => (typeof v === 'number' && v > 0 ? serialParaISO(v) : null);
  const chaveDaLinha = (o) => chaveLanc(isoOuNada(o['Data']), o['Conta/Cartão'] || 'Sem conta', o['Descrição'], o['Valor total'], isoOuNada(o['1º mês']));
  const chaveDoLanc = (l) => chaveLanc(l.data, l.conta, l.descricao, l.valor_total, l.primeiro_mes);

  /*
   * Corrige e exclui linhas da tblLanc. ops: [{ id, acao: 'corrigir'|'excluir', linha, chave, dados }]
   * A linha só é tocada se ainda for o mesmo lançamento (chave). Ao excluir, o conteúdo das
   * linhas de baixo sobe e a tabela encolhe; estilos e fórmulas de cada linha ficam onde estão.
   */
  async function alterarLancamentos(buffer, ops, hojeISO) {
    const p = await abrir(buffer);
    const tl = p.tabelas.tblLanc;
    if (!tl) throw new Error('Não encontrei a tabela tblLanc na planilha.');
    let sh = await p.txt(tl.sheetPath);
    const t = lerTabela(tl, sh, p.shared);
    const prim = t.ref.r1 + 1, ultima = t.ref.rUlt;
    const FIXAS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'], CALC = ['J', 'K', 'L', 'M', 'N'];
    const hoje = hojeISO || new Date().toISOString().slice(0, 10);
    const refMes = hoje.slice(0, 7) + '-01';

    const fisicas = new Map();
    for (const m of sh.matchAll(/<row [^>]*\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g)) { const n = +m[1]; if (n >= prim && n <= ultima) fisicas.set(n, m[0]); }
    const itens = t.rows.map((obj) => {
      const cel = {};
      for (const c of (fisicas.get(obj._linha) || '').matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const tt = (/\bt="[^"]+"/.exec(c[2]) || [''])[0];
        cel[c[1]] = { t: tt, corpo: CALC.includes(c[1]) ? ((/<v>[\s\S]*?<\/v>/.exec(c[3] || '') || [''])[0]) : (c[3] || '') };
      }
      return { obj, cel, linha: obj._linha };
    });
    const originais = itens.slice();
    const texto = (v) => (v == null || v === '' ? { t: '', corpo: '' } : { t: 't="inlineStr"', corpo: `<is><t>${esc(v)}</t></is>` });
    const numero = (v) => (v == null || v === '' ? { t: '', corpo: '' } : { t: '', corpo: `<v>${v}</v>` });

    const feitos = [], perdidos = [];
    let excluiu = false;
    for (const op of ops) {
      let i = itens.findIndex((x) => x.linha === op.linha && x.obj['Movimento'] && chaveDaLinha(x.obj) === op.chave);
      if (i < 0) {
        const iguais = itens.map((x, k) => k).filter((k) => itens[k].obj['Movimento'] && chaveDaLinha(itens[k].obj) === op.chave);
        if (iguais.length !== 1) { perdidos.push(op.id); continue; }
        i = iguais[0];
      }
      if (op.acao === 'excluir') {
        if (itens.length === 1) throw new Error('A tabela precisa ter pelo menos um lançamento.');
        itens.splice(i, 1); excluiu = true; feitos.push(op.id); continue;
      }
      const d = op.dados, valor = r2(+d.valor_total), k = calcular(d, valor, refMes);
      const x = { obj: { ...itens[i].obj }, cel: { ...itens[i].cel }, linha: itens[i].linha };
      const por = (col, nome, v, cel) => { if (x.obj[nome] === v || (x.obj[nome] == null && (v == null || v === ''))) return; x.obj[nome] = v; x.cel[col] = cel(v); };
      por('A', 'Data', d.data ? isoParaSerial(d.data) : null, numero);
      por('B', 'Movimento', d.movimento, texto); por('C', 'Conta/Cartão', d.conta, texto);
      por('D', 'Descrição', String(d.descricao).trim(), texto); por('E', 'Categoria', d.categoria || null, texto);
      por('F', 'Tipo', k.tipo, texto); por('G', 'Nº parcelas', k.parc, numero);
      if (r2(+x.obj['Valor total'] || 0) !== valor) por('H', 'Valor total', valor, numero);
      if (isoOuNada(x.obj['1º mês']) !== k.primeiro) por('I', 'Mês (manual)', isoParaSerial(k.primeiro), numero);
      x.obj['1º mês'] = isoParaSerial(k.primeiro);
      x.cel.J = numero(isoParaSerial(k.primeiro)); x.cel.K = numero(isoParaSerial(k.ultimo)); x.cel.L = numero(+k.vparc.toFixed(10));
      x.cel.M = { t: 't="str"', corpo: `<v>${esc(k.sit)}</v>` }; x.cel.N = numero(+k.saldo.toFixed(10));
      itens[i] = x; feitos.push(op.id);
    }
    if (!feitos.length) return { buffer: null, feitos, perdidos };

    const novaUltima = prim + itens.length - 1;
    const trocas = new Map();
    for (let n = prim; n <= ultima; n++) {
      const idx = n - prim;
      if (n > novaUltima) { trocas.set(n, ''); continue; }
      if (itens[idx] === originais[idx]) continue;
      const fis = fisicas.get(n), it = itens[idx];
      if (!fis) throw new Error('A linha ' + n + ' da planilha está vazia; nada foi gravado.');
      const vistos = new Set();
      let nova = fis.replace(/<c r="([A-Z]+)\d+"([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, (tudo, col, attrs, _f, corpo) => {
        if (!FIXAS.includes(col) && !CALC.includes(col)) return tudo;
        vistos.add(col);
        const c = it.cel[col] || { t: '', corpo: '' };
        const base = attrs.replace(/\s*\bt="[^"]+"/, '').trimEnd() + (c.t ? ' ' + c.t : '');
        const f = CALC.includes(col) ? ((/<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>)/.exec(corpo || '') || [''])[0]) : '';
        return f || c.corpo ? `<c r="${col}${n}"${base}>${f}${c.corpo}</c>` : `<c r="${col}${n}"${base}/>`;
      });
      if (FIXAS.some((c) => it.cel[c] && it.cel[c].corpo && !vistos.has(c))) throw new Error('A linha ' + n + ' da planilha tem um formato que não reconheço; nada foi gravado.');
      trocas.set(n, nova);
    }
    sh = sh.replace(/<row [^>]*\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (m, n) => (trocas.has(+n) ? trocas.get(+n) : m));
    if (excluiu) {
      sh = sh.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)(\d+)"\/>/, (m, a, b, n) => (+n === ultima ? `<dimension ref="${a}:${b}${novaUltima}"/>` : m));
      sh = sh.replace(new RegExp('(<xm:sqref>[A-Z]+' + prim + ':[A-Z]+)' + ultima + '(</xm:sqref>)', 'g'), (_, a, b) => a + novaUltima + b);
      const ref = `${colLetra(t.ref.c1)}${t.ref.r1}:${colLetra(t.ref.c2)}${novaUltima}`;
      p.zip.file(tl.tPath, tl.tXml.replace(/(<table [^>]*\bref=")[^"]+"/, (_, a) => a + ref + '"').replace(/(<autoFilter ref=")[^"]+"/, (_, a) => a + ref + '"'));
      // a ordem de cálculo cita as células removidas; o Excel recria esse arquivo sozinho
      if (p.zip.file('xl/calcChain.xml')) {
        p.zip.remove('xl/calcChain.xml');
        p.zip.file('[Content_Types].xml', (await p.txt('[Content_Types].xml')).replace(/<Override [^>]*calcChain[^>]*\/>/, ''));
        p.zip.file('xl/_rels/workbook.xml.rels', (await p.txt('xl/_rels/workbook.xml.rels')).replace(/<Relationship [^>]*calcChain[^>]*\/>/, ''));
      }
    }
    p.zip.file(tl.sheetPath, sh);
    if (!/fullCalcOnLoad/.test(p.wb)) p.zip.file('xl/workbook.xml', p.wb.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" '));
    return { buffer: await gerar(p), feitos, perdidos };
  }
  const gerar = (p) => p.zip.generateAsync({ type: (typeof module !== 'undefined' && module.exports) ? 'nodebuffer' : 'arraybuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

  async function acrescentarLancamentos(buffer, pendentes, hojeISO) {
    const p = await abrir(buffer);
    const tl = p.tabelas.tblLanc;
    if (!tl) throw new Error('Não encontrei a tabela tblLanc na planilha.');
    let sh = await p.txt(tl.sheetPath);
    let tab = tl.tXml;
    let wb = p.wb;
    const ref = /<table [^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(tab);
    const c1 = ref[1], r1 = +ref[2], c2 = ref[3], ultima = +ref[4];
    const reModelo = new RegExp('<row [^>]*\\br="' + ultima + '"[^>]*>[\\s\\S]*?</row>');
    const modelo = reModelo.exec(sh)[0];
    const estilos = {};
    for (const m of modelo.matchAll(new RegExp('<c r="([A-Z]+)' + ultima + '" s="(\\d+)"', 'g'))) estilos[m[1]] = m[2];
    const formulas = {};
    for (const col of ['J', 'K', 'L', 'M', 'N']) {
      const m = new RegExp('<c r="' + col + ultima + '"[^>]*>(<f[^>]*>[\\s\\S]*?</f>)').exec(modelo);
      if (!m) throw new Error('A linha modelo da tblLanc não tem a fórmula da coluna ' + col + '.');
      formulas[col] = m[1];
    }
    const attrsLinha = /<row ([^>]*)>/.exec(modelo)[1].replace(/\br="\d+"\s*/, '').trim();

    const hoje = hojeISO || new Date().toISOString().slice(0, 10);
    const h3 = /<c r="H3"[^>]*>[\s\S]*?<v>([\d.]+)<\/v>/.exec(sh);
    let refMes = h3 ? serialParaISO(+h3[1]) : hoje.slice(0, 7) + '-01';
    if (refMes < hoje.slice(0, 7) + '-01') refMes = hoje.slice(0, 7) + '-01';

    // chaves já existentes para não duplicar
    const atual = lerTabela(tl, sh, p.shared);
    const chave = (data, conta, desc, valor, mes) => [data || '', conta || '', String(desc || '').trim().toLowerCase(), r2(+valor || 0).toFixed(2), (mes || '').slice(0, 7)].join('|');
    const existentes = new Set(atual.rows.filter((r) => r['Movimento']).map((r) => chave(
      typeof r['Data'] === 'number' ? serialParaISO(r['Data']) : '', r['Conta/Cartão'], r['Descrição'], r['Valor total'],
      typeof r['Mês (manual)'] === 'number' ? serialParaISO(r['Mês (manual)']) : '')));

    const novas = [], adicionados = [], ignorados = [];
    let n = ultima;
    const s = (c) => estilos[c] || '0';
    const celTxt = (c, r, v) => (v == null || v === '') ? `<c r="${c}${r}" s="${s(c)}"/>` : `<c r="${c}${r}" s="${s(c)}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`;
    const celNum = (c, r, v) => (v == null || v === '') ? `<c r="${c}${r}" s="${s(c)}"/>` : `<c r="${c}${r}" s="${s(c)}"><v>${v}</v></c>`;
    for (const pd of pendentes) {
      const valor = r2(+pd.valor_total);
      const k = chave(pd.data, pd.conta, pd.descricao, valor, pd.mes_fatura);
      if (existentes.has(k)) { ignorados.push(pd.id); continue; }
      existentes.add(k);
      n++;
      const { tipo, parc, primeiro, ultimo, vparc, sit, saldo } = calcular(pd, valor, refMes);
      const cel = [
        celNum('A', n, pd.data ? isoParaSerial(pd.data) : null),
        celTxt('B', n, pd.movimento), celTxt('C', n, pd.conta), celTxt('D', n, String(pd.descricao).trim()),
        celTxt('E', n, pd.categoria), celTxt('F', n, tipo), celNum('G', n, parc), celNum('H', n, valor),
        celNum('I', n, isoParaSerial(primeiro)),
        `<c r="J${n}" s="${s('J')}">${formulas.J}<v>${isoParaSerial(primeiro)}</v></c>`,
        `<c r="K${n}" s="${s('K')}">${formulas.K}<v>${isoParaSerial(ultimo)}</v></c>`,
        `<c r="L${n}" s="${s('L')}">${formulas.L}<v>${+vparc.toFixed(10)}</v></c>`,
        `<c r="M${n}" s="${s('M')}" t="str">${formulas.M}<v>${esc(sit)}</v></c>`,
        `<c r="N${n}" s="${s('N')}">${formulas.N}<v>${+saldo.toFixed(10)}</v></c>`
      ];
      novas.push(`<row r="${n}" ${attrsLinha}>` + cel.join('') + '</row>');
      adicionados.push(pd.id);
    }
    if (!novas.length) return { buffer: null, adicionados, ignorados };
    if (new RegExp('<row [^>]*\\br="' + (ultima + 1) + '"').test(sh)) throw new Error('Há linhas logo abaixo da tabela de lançamentos; nada foi gravado.');
    sh = sh.replace(modelo, modelo + novas.join(''));
    sh = sh.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, (_, a, b) => `<dimension ref="${a}:${b}${n}"/>`);
    sh = sh.replace(new RegExp('(<xm:sqref>[A-Z]+' + (r1 + 1) + ':[A-Z]+)' + ultima + '(</xm:sqref>)', 'g'), (_, a, b) => a + n + b);
    const novoRef = `${c1}${r1}:${c2}${n}`;
    tab = tab.replace(/(<table [^>]*\bref=")[^"]+"/, (_, a) => a + novoRef + '"');
    tab = tab.replace(/(<autoFilter ref=")[^"]+"/, (_, a) => a + novoRef + '"');
    if (!/fullCalcOnLoad/.test(wb)) wb = wb.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" ');
    p.zip.file(tl.sheetPath, sh);
    p.zip.file(tl.tPath, tab);
    p.zip.file('xl/workbook.xml', wb);
    const tipoSaida = (typeof module !== 'undefined' && module.exports) ? 'nodebuffer' : 'arraybuffer';
    const out = await p.zip.generateAsync({ type: tipoSaida, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { buffer: out, adicionados, ignorados };
  }

  // ---------- Plano 2027: várias tabelas lado a lado numa aba só ----------
  const ABA_PLANO = 'Plano 2027';
  const BLOCOS_PLANO = [
    { tabela: 'tblPlano', titulo: 'Ano', cols: ['Campo', 'Valor'] },
    { tabela: 'tblOrcamento', titulo: 'Orçamento do mês', cols: ['Grupo', '% da renda', 'Categorias'] },
    { tabela: 'tblGastosAno', titulo: 'Gastos do ano', cols: ['ID', 'Item', 'Valor', 'Mês', 'Parcelas'] },
    { tabela: 'tblHabitos', titulo: 'Hábitos', cols: ['ID', 'Hábito'] },
    { tabela: 'tblHabitosLog', titulo: 'Hábitos feitos', cols: ['Data', 'Hábito ID'] },
    { tabela: 'tblLista', titulo: 'Lista do ano', cols: ['ID', 'Item', 'Mês', 'Feito'] },
    { tabela: 'tblAportes', titulo: 'Aportes (guardei)', cols: ['ID', 'Data', 'Meta ID', 'Valor'] }
  ];
  function planoParaLinhas(pl) {
    return {
      tblPlano: [['Ano', pl.ano || 2027], ['Palavra', pl.palavra || ''], ['Frase', pl.frase || '']],
      tblOrcamento: (pl.orcamento || []).map((g) => [g.grupo, g.pct, (g.categorias || []).join('; ')]),
      tblGastosAno: (pl.gastosAno || []).map((g) => [g.id, g.item, r2(+g.valor || 0), g.mes || '', g.parcelas || 1]),
      tblHabitos: (pl.habitos || []).map((h) => [h.id, h.habito]),
      tblHabitosLog: (pl.habitosLog || []).map((x) => [x.data, x.habitoId]),
      tblLista: (pl.lista || []).map((x) => [x.id, x.item, x.mes || '', x.feito ? 'Sim' : 'Não']),
      tblAportes: (pl.aportes || []).map((a) => [a.id, a.data, a.metaId, r2(+a.valor || 0)])
    };
  }
  function linhasParaPlano(t) {
    const rows = (n) => (t[n] || []).filter((r) => r.some((v) => v !== null && v !== ''));
    const campo = {}; rows('tblPlano').forEach((r) => { campo[r[0]] = r[1]; });
    const s = (v) => (v == null ? '' : String(v));
    return {
      ano: +campo['Ano'] || 2027, palavra: s(campo['Palavra']), frase: s(campo['Frase']),
      orcamento: rows('tblOrcamento').map((r) => ({ grupo: s(r[0]), pct: +r[1] || 0, categorias: s(r[2]).split(';').map((x) => x.trim()).filter(Boolean) })),
      gastosAno: rows('tblGastosAno').map((r) => ({ id: s(r[0]), item: s(r[1]), valor: +r[2] || 0, mes: s(r[3]).slice(0, 7), parcelas: +r[4] || 1 })),
      habitos: rows('tblHabitos').map((r) => ({ id: s(r[0]), habito: s(r[1]) })),
      habitosLog: rows('tblHabitosLog').map((r) => ({ data: s(r[0]).slice(0, 10), habitoId: s(r[1]) })),
      lista: rows('tblLista').map((r) => ({ id: s(r[0]), item: s(r[1]), mes: s(r[2]).slice(0, 7), feito: s(r[3]) === 'Sim' })),
      aportes: rows('tblAportes').map((r) => ({ id: s(r[0]), data: s(r[1]).slice(0, 10), metaId: s(r[2]), valor: +r[3] || 0 }))
    };
  }

  async function lerPlano(p) {
    if (!p.tabelas.tblPlano) return null;
    const sh = await p.txt(p.tabelas.tblPlano.sheetPath);
    const t = {};
    for (const b of BLOCOS_PLANO) {
      const info = p.tabelas[b.tabela];
      if (!info) { t[b.tabela] = []; continue; }
      const lt = lerTabela(info, info.sheetPath === p.tabelas.tblPlano.sheetPath ? sh : await p.txt(info.sheetPath), p.shared);
      t[b.tabela] = lt.rows.map((r) => lt.cols.map((c) => r[c]));
    }
    return linhasParaPlano(t);
  }

  const gravarPlano = (buffer, plano) => gravarBlocos(buffer, ABA_PLANO, BLOCOS_PLANO, planoParaLinhas(plano), 'rIdPlano');

  // ---------- Desejos, valor mensal das metas e dinheiro guardado para desejos ----------
  const BLOCOS_DESEJOS = [
    { tabela: 'tblDesejos', titulo: 'Desejos, por prioridade', cols: ['ID', 'Item', 'Preço'] },
    { tabela: 'tblMetaMes', titulo: 'Guardar por mês em cada meta', cols: ['Meta ID', 'Por mês'] },
    { tabela: 'tblCaixaDesejos', titulo: 'Guardado para desejos', cols: ['Campo', 'Valor'] }
  ];
  async function lerDesejos(p) {
    const ler = async (nome) => { const i = p.tabelas[nome]; return i ? lerTabela(i, await p.txt(i.sheetPath), p.shared).rows : []; };
    if (!p.tabelas.tblDesejos) return null;
    const metaMes = {};
    (await ler('tblMetaMes')).forEach((r) => { if (r['Meta ID']) metaMes[String(r['Meta ID'])] = r2(+r['Por mês'] || 0); });
    return {
      desejos: (await ler('tblDesejos')).filter((r) => r['Item']).map((r) => ({ id: String(r['ID']), item: String(r['Item']), preco: r2(+r['Preço'] || 0) })),
      metaMes, caixa: r2(+((await ler('tblCaixaDesejos')).find((r) => r['Campo']) || {})['Valor'] || 0)
    };
  }
  const gravarDesejos = (buffer, d) => gravarBlocos(buffer, 'Desejos', BLOCOS_DESEJOS, {
    tblDesejos: d.desejos.map((x) => [x.id, x.item, r2(x.preco)]),
    tblMetaMes: Object.entries(d.metaMes).map(([k, v]) => [k, r2(v)]),
    tblCaixaDesejos: [['Guardado para desejos', r2(d.caixa)]]
  }, 'rIdDesejos');

  // ---------- Base mensal do Power BI (tblMensal) ----------
  // De 2027 em diante o app grava os valores prontos; as linhas anteriores não são tocadas.
  async function gravarMensal(buffer, meses) {
    const p = await abrir(buffer), t = p.tabelas.tblMensal;
    if (!t || !meses.length) return null;
    let sh = await p.txt(t.sheetPath);
    const tab = lerTabela(t, sh, p.shared), { c1, r1, c2 } = tab.ref;
    const linhaDe = new Map(tab.rows.filter((x) => typeof x['Mês'] === 'number').map((x) => [serialParaISO(x['Mês']), x._linha]));
    let ultima = tab.ref.rUlt;
    const cols = tab.cols.map((nome, i) => ({ nome, L: colLetra(c1 + i) }));
    const achar = (n) => (new RegExp('<row [^>]*\\br="' + n + '"[^>]*?(?:/>|>[\\s\\S]*?</row>)').exec(sh) || [null])[0];
    const modelo = achar(ultima) || '', estilo = {};
    for (const m of modelo.matchAll(/<c r="([A-Z]+)\d+"[^>]*?\bs="(\d+)"/g)) estilo[m[1]] = m[2];
    for (const mm of meses) {
      let n = linhaDe.get(mm['Mês']);
      if (!n) { n = ++ultima; linhaDe.set(mm['Mês'], n); }
      const cel = cols.map(({ nome, L }) => {
        const v = nome === 'Mês' ? isoParaSerial(mm['Mês']) : mm[nome];
        return v == null ? '' : `<c r="${L}${n}"${estilo[L] ? ` s="${estilo[L]}"` : ''}><v>${v}</v></c>`;
      }).join('');
      const at = achar(n);
      if (!at) {
        const depois = [...sh.matchAll(/<row [^>]*\br="(\d+)"/g)].find((x) => +x[1] > n);
        const nova = `<row r="${n}">${cel}</row>`;
        sh = depois ? sh.slice(0, depois.index) + nova + sh.slice(depois.index) : sh.replace('</sheetData>', nova + '</sheetData>');
        continue;
      }
      const abre = /^<row [^>]*?(?=\/?>)/.exec(at)[0].replace(/\s*spans="[^"]*"/, '');
      const antes = [], dep = [];
      for (const c of at.matchAll(/<c r="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)) { const k = colNum(c[1]); if (k < c1) antes.push(c[0]); else if (k > c2) dep.push(c[0]); }
      sh = sh.replace(at, () => abre + '>' + antes.join('') + cel + dep.join('') + '</row>');
    }
    const ref = `${colLetra(c1)}${r1}:${colLetra(c2)}${ultima}`;
    p.zip.file(t.sheetPath, sh);
    p.zip.file(t.tPath, t.tXml.replace(/(<table [^>]*\bref=")[^"]+"/, (_, a) => a + ref + '"').replace(/(<autoFilter ref=")[^"]+"/, (_, a) => a + ref + '"'));
    return gerar(p);
  }

  // ---------- Contas fixas e saldos do app ----------
  const ABA_APP = 'App';
  const BLOCOS_APP = [
    { tabela: 'tblFixas', titulo: 'Contas fixas', cols: ['ID', 'Conta', 'Valor', 'Dia', 'Início', 'Fim', 'Varia'] },
    { tabela: 'tblSaldos', titulo: 'Saldos em conta', cols: ['Conta', 'Tipo', 'Saldo', 'Atualizado em'] },
    { tabela: 'tblCartoes', titulo: 'Cartões', cols: ['Cartão', 'Fecha dia', 'Vence dia'] },
    { tabela: 'tblMeses', titulo: 'Valor real e pagamento por mês', cols: ['Mês', 'Conta ID', 'Valor real', 'Pago em'] }
  ];
  async function lerApp(p) {
    const ler = async (nome) => { const info = p.tabelas[nome]; return info ? lerTabela(info, await p.txt(info.sheetPath), p.shared).rows : null; };
    const s = (v) => (v == null || v === '' ? null : String(v));
    const f = await ler('tblFixas'), c = await ler('tblSaldos'), k = await ler('tblCartoes'), m = await ler('tblMeses');
    return {
      fixas: f && f.filter((r) => r['Conta']).map((r) => ({ id: String(r['ID']), conta: String(r['Conta']), valor: r2(+r['Valor'] || 0), dia: +r['Dia'] || null, inicio: s(r['Início']), fim: s(r['Fim']), varia: r['Varia'] === 'Sim' })),
      cartoes: (k || []).filter((r) => r['Cartão']).map((r) => ({ conta: String(r['Cartão']), fecha: +r['Fecha dia'] || null, vence: +r['Vence dia'] || null })),
      meses: (m || []).filter((r) => r['Mês'] && r['Conta ID']).map((r) => ({ mes: String(r['Mês']), id: String(r['Conta ID']), valor: typeof r['Valor real'] === 'number' ? r2(r['Valor real']) : null, pago: s(r['Pago em']) })),
      saldos: c && c.filter((r) => r['Conta']).map((r) => ({ conta: String(r['Conta']), tipo: s(r['Tipo']) || 'Conta', saldo: r2(+r['Saldo'] || 0), em: s(r['Atualizado em']) }))
    };
  }
  const gravarApp = (buffer, { fixas, saldos, cartoes = [], meses = [] }) => gravarBlocos(buffer, ABA_APP, BLOCOS_APP, {
    tblFixas: fixas.map((f) => [f.id, f.conta, r2(f.valor), f.dia || '', f.inicio || '', f.fim || '', f.varia ? 'Sim' : '']),
    tblSaldos: saldos.map((x) => [x.conta, x.tipo, r2(x.saldo), x.em || '']),
    tblCartoes: cartoes.map((x) => [x.conta, x.fecha || '', x.vence || '']),
    tblMeses: meses.map((x) => [x.mes, x.id, x.valor == null ? '' : r2(x.valor), x.pago || ''])
  }, 'rIdApp');

  async function gravarBlocos(buffer, ABA, BLOCOS, dados, ridBase) {
    const p = await abrir(buffer);
    const existente = p.tabelas[BLOCOS[0].tabela];
    // posição de cada bloco: colunas consecutivas com uma coluna vazia entre eles
    let col = 1; const pos = [];
    for (const b of BLOCOS) { pos.push({ ...b, c1: col, c2: col + b.cols.length - 1, linhas: dados[b.tabela].length ? dados[b.tabela] : [b.cols.map(() => '')] }); col += b.cols.length + 1; }
    const maxLinhas = Math.max(...pos.map((b) => b.linhas.length)) + 2;
    const cel = (c, r, v) => (v === '' || v == null) ? '' : (typeof v === 'number' ? `<c r="${c}${r}"><v>${v}</v></c>` : `<c r="${c}${r}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`);
    let rowsXml = '';
    for (let r = 1; r <= maxLinhas; r++) {
      let cs = '';
      for (const b of pos) {
        for (let j = 0; j < b.cols.length; j++) {
          const L = colLetra(b.c1 + j);
          if (r === 1) cs += j === 0 ? cel(L, r, b.titulo) : '';
          else if (r === 2) cs += cel(L, r, b.cols[j]);
          else { const ln = b.linhas[r - 3]; cs += ln ? cel(L, r, ln[j]) : ''; }
        }
      }
      rowsXml += `<row r="${r}">${cs}</row>`;
    }
    const sheetData = `<sheetData>${rowsXml}</sheetData>`;
    const ultCol = colLetra(pos[pos.length - 1].c2);
    const dim = `A1:${ultCol}${maxLinhas}`;
    const refDe = (b) => `${colLetra(b.c1)}2:${colLetra(b.c2)}${2 + b.linhas.length}`;
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    if (existente) {
      const shPath = existente.sheetPath;
      let sh = await p.txt(shPath);
      sh = sh.replace(/<sheetData\s*\/>|<sheetData>[\s\S]*?<\/sheetData>/, sheetData).replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="${dim}"/>`);
      p.zip.file(shPath, sh);
      for (const b of pos) {
        const info = p.tabelas[b.tabela];
        if (!info) continue;
        const ref = refDe(b);
        p.zip.file(info.tPath, info.tXml.replace(/(<table [^>]*\bref=")[^"]+"/, (_, a) => a + ref + '"').replace(/(<autoFilter ref=")[^"]+"/, (_, a) => a + ref + '"'));
      }
    } else {
      const nomes = Object.keys(p.zip.files);
      const prox = (re) => Math.max(0, ...nomes.map((n) => { const m = re.exec(n); return m ? +m[1] : 0; })) + 1;
      const nSheet = prox(/^xl\/worksheets\/sheet(\d+)\.xml$/);
      let nTab = prox(/^xl\/tables\/table(\d+)\.xml$/);
      let maxId = 0;
      for (const n of nomes.filter((x) => /^xl\/tables\/table\d+\.xml$/.test(x))) { const x = await p.txt(n); const m = /<table [^>]*\bid="(\d+)"/.exec(x); if (m) maxId = Math.max(maxId, +m[1]); }
      const sheetPath = `xl/worksheets/sheet${nSheet}.xml`;
      let rels = '', parts = '', ct = await p.txt('[Content_Types].xml');
      pos.forEach((b, i) => {
        const tabPath = `xl/tables/table${nTab}.xml`; const ref = refDe(b);
        p.zip.file(tabPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="${NS}" id="${maxId + 1 + i}" name="${b.tabela}" displayName="${b.tabela}" ref="${ref}" totalsRowShown="0"><autoFilter ref="${ref}"/><tableColumns count="${b.cols.length}">${b.cols.map((c, j) => `<tableColumn id="${j + 1}" name="${esc(c)}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleLight8" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`);
        rels += `<Relationship Id="rId${i + 1}" Type="${NSR}/table" Target="../tables/table${nTab}.xml"/>`;
        parts += `<tablePart r:id="rId${i + 1}"/>`;
        ct = ct.replace('</Types>', `<Override PartName="/${tabPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>`);
        nTab++;
      });
      const larg = []; pos.forEach((b) => { b.cols.forEach((c, j) => larg.push(`<col min="${b.c1 + j}" max="${b.c1 + j}" width="${/Categorias|Item|Hábito|Valor$|Frase/.test(c) && j > 0 ? 30 : 13}" customWidth="1"/>`)); });
      p.zip.file(sheetPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS}" xmlns:r="${NSR}"><dimension ref="${dim}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${larg.join('')}</cols>${sheetData}<tableParts count="${pos.length}">${parts}</tableParts></worksheet>`);
      p.zip.file(`xl/worksheets/_rels/sheet${nSheet}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
      let wrels = await p.txt('xl/_rels/workbook.xml.rels');
      let rid = ridBase, k = 1; while (wrels.includes(`Id="${rid}"`)) rid = ridBase + (++k);
      p.zip.file('xl/_rels/workbook.xml.rels', wrels.replace('</Relationships>', `<Relationship Id="${rid}" Type="${NSR}/worksheet" Target="worksheets/sheet${nSheet}.xml"/></Relationships>`));
      const maxSheetId = Math.max(0, ...[...p.wb.matchAll(/<sheet [^>]*sheetId="(\d+)"/g)].map((m) => +m[1]));
      p.zip.file('xl/workbook.xml', p.wb.replace('</sheets>', `<sheet name="${ABA}" sheetId="${maxSheetId + 1}" r:id="${rid}"/></sheets>`));
      p.zip.file('[Content_Types].xml', ct.replace('</Types>', `<Override PartName="/${sheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`));
    }
    const tipoSaida = (typeof module !== 'undefined' && module.exports) ? 'nodebuffer' : 'arraybuffer';
    return p.zip.generateAsync({ type: tipoSaida, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  const api = { lerPlanilha, acrescentarLancamentos, alterarLancamentos, chaveDoLanc, gravarApp, gravarDesejos, gravarMensal, gravarMetas, gravarPlano, addMes, mesesEntre, serialParaISO, isoParaSerial };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else raiz.Planilha = api;
})(typeof window !== 'undefined' ? window : globalThis);
