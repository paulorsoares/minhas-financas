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
    const config = { contas: [], categoriasDespesa: [], categoriasReceita: [] };
    const cfgPath = p.abas['Config'];
    if (cfgPath) {
      const cfg = lerCelulas(await p.txt(cfgPath), p.shared, 2, 40, 1, 6);
      for (let r = 2; r <= 40; r++) {
        const v = cfg[r] || {};
        if (r <= 20 && v[0] && typeof v[0] === 'string' && !/^Dia de fechamento|^Para criar/.test(v[0])) config.contas.push(v[0]);
        if (v[4] && typeof v[4] === 'string') (v[5] === 'Receita' ? config.categoriasReceita : config.categoriasDespesa).push(v[4]);
      }
    }
    return { lanc, mensal, config };
  }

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
      const tipo = pd.tipo;
      const parc = tipo === 'Parcelado' ? Math.max(1, parseInt(pd.parcelas, 10) || 1) : null;
      const qtd = parc || 1;
      const primeiro = pd.mes_fatura.slice(0, 7) + '-01';
      const ultimo = tipo === 'Recorrente' ? '2099-12-01' : addMes(primeiro, (tipo === 'Parcelado' ? qtd : 1) - 1);
      const vparc = tipo === 'Parcelado' ? valor / qtd : valor;
      let sit;
      if (refMes < primeiro) sit = 'A iniciar';
      else if (refMes > ultimo) sit = 'Quitada';
      else if (tipo === 'Parcelado') sit = String(mesesEntre(primeiro, refMes) + 1).padStart(2, '0') + '/' + String(qtd).padStart(2, '0');
      else sit = tipo === 'Recorrente' ? 'Fixo' : 'À vista';
      let saldo = 0;
      if (tipo === 'Parcelado' && pd.movimento !== 'Receita') saldo = vparc * Math.max(0, Math.min(qtd, mesesEntre(refMes, ultimo) + 1));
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

  const api = { lerPlanilha, acrescentarLancamentos, addMes, mesesEntre, serialParaISO, isoParaSerial };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else raiz.Planilha = api;
})(typeof window !== 'undefined' ? window : globalThis);
