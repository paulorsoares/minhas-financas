"""Cria a aba "Painel 2027" (visual escuro, fórmulas vivas) no Controle 2026.xlsx.
Uso: python3 -I painel.py entrada.xlsx saida.xlsx
Edita o XML direto para preservar tudo que o Excel já tem no arquivo."""
import re, sys, zipfile
from xml.sax.saxutils import escape

ENT, SAI = sys.argv[1], sys.argv[2]
NOME = 'Painel 2027'
zin = zipfile.ZipFile(ENT)
arq = {n: zin.read(n) for n in zin.namelist()}
txt = lambda n: arq[n].decode('utf8')

wb = txt('xl/workbook.xml')
if f'name="{NOME}"' in wb:
    sys.exit('a aba já existe')

# ---------- estilos ----------
st = txt('xl/styles.xml')
def bloco(tag):
    m = re.search(r'<%s count="(\d+)"[^>]*>(.*?)</%s>' % (tag, tag), st, re.S)
    return m
novos = {'fonts': [], 'fills': [], 'cellXfs': [], 'dxfs': [], 'numFmts': []}
base = {t: int(bloco(t).group(1)) for t in novos}

def add(tag, xml):
    lst = novos[tag]
    if xml in lst:
        return base[tag] + lst.index(xml)
    lst.append(xml)
    return base[tag] + len(lst) - 1

FMT = {}
def numfmt(code):
    if code in FMT: return FMT[code]
    i = 300 + len(FMT)
    novos['numFmts'].append(f'<numFmt numFmtId="{i}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>')
    FMT[code] = i
    return i

COR = dict(bg='FF14161C', card='FF1F232B', txt='FFF2F2F2', mudo='FF9AA3AF', ouro='FFF6DCAE',
           laranja='FFE49B6A', menta='FF8FD4B0', verm='FFFF8A7A', azul='FF8EB8FF', linha='FF2C313A')
FONTE = 'Segoe UI'
def estilo(cor='txt', tam=10, neg=False, ita=False, fundo='card', fmt=0, h=None, v='center', quebra=False, fonte=FONTE):
    f = add('fonts', f'<font>{"<b/>" if neg else ""}{"<i/>" if ita else ""}<sz val="{tam}"/><color rgb="{COR[cor]}"/><name val="{fonte}"/><family val="2"/></font>')
    fi = add('fills', f'<fill><patternFill patternType="solid"><fgColor rgb="{COR[fundo]}"/><bgColor indexed="64"/></patternFill></fill>')
    if isinstance(fmt, str): fmt = numfmt(fmt)
    al = f'<alignment vertical="{v}"' + (f' horizontal="{h}"' if h else '') + (' wrapText="1"' if quebra else '') + '/>'
    return add('cellXfs', f'<xf numFmtId="{fmt}" fontId="{f}" fillId="{fi}" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1">{al}</xf>')

S = dict(
    fundo=estilo(fundo='bg'), card=estilo(),
    pilula=estilo('ouro', 10, True, fundo='bg'),
    titulo=estilo('txt', 26, True, fundo='bg', fonte='Segoe UI Semibold'),
    palavra=estilo('laranja', 34, True, fundo='bg', fonte='Segoe UI Semibold'),
    frase=estilo('mudo', 11, ita=True, fundo='bg'),
    h=estilo('txt', 13, True), hmes=estilo('ouro', 11, True, fmt='mmmm" de "yyyy', h='right'),
    hdir=estilo('mudo', 9, h='right'),
    col=estilo('mudo', 8, True), cold=estilo('mudo', 8, True, h='right'), colc=estilo('mudo', 8, True, h='center'),
    t=estilo(), tn=estilo(neg=True), tm=estilo('mudo', 9),
    rs=estilo(fmt='"R$" #,##0.00', h='right'), rsn=estilo(neg=True, fmt='"R$" #,##0.00', h='right'),
    rsouro=estilo('ouro', 12, True, fmt='"R$" #,##0.00', h='right'),
    pct=estilo(neg=True, fmt='0%', h='right'), pctm=estilo('mudo', fmt='0%', h='right'),
    barra=estilo('menta', 10, fonte='Consolas'), barrao=estilo('ouro', 10, fonte='Consolas'),
    mes=estilo('mudo', 9, fmt='mmm/yy', h='center'), mesn=estilo('ouro', 10, True, fmt='mmmm', h='left'),
    sonho=estilo('ouro', 9, quebra=True), gasto=estilo('azul', 9, quebra=True), viver=estilo('menta', 9, quebra=True),
    dia=estilo('mudo', 8, True, h='center'), dian=estilo('mudo', 8, fmt='dd', h='center'),
    hab=estilo('menta', 13, h='center'), ok=estilo('menta', 12, True, h='center'),
    nota=estilo('mudo', 8, ita=True, quebra=True),
)
DXF_VERM = add('dxfs', f'<dxf><font><color rgb="{COR["verm"]}"/></font></dxf>')
DXF_HOJE = add('dxfs', f'<dxf><font><b/><color rgb="{COR["ouro"]}"/></font></dxf>')

def gravar_estilos():
    global st
    for tag, lst in novos.items():
        if not lst: continue
        m = bloco(tag)
        n = int(m.group(1)) + len(lst)
        ini = m.group(0).replace(f'<{tag} count="{m.group(1)}"', f'<{tag} count="{n}"', 1)
        ini = ini[: -len(f'</{tag}>')] + ''.join(lst) + f'</{tag}>'
        st = st[: m.start()] + ini + st[m.end():]
    arq['xl/styles.xml'] = st.encode('utf8')

# ---------- células ----------
cel = {}  # (linha, col) -> (estilo, tipo, conteudo)
def L(c):  # letra -> número
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
def ref(r, c):
    s = ''
    while c: c, k = divmod(c - 1, 26); s = chr(65 + k) + s
    return f'{s}{r}'
def put(a, v, s, arr=False):
    m = re.match(r'([A-Z]+)(\d+)', a)
    cel[(int(m.group(2)), L(m.group(1)))] = (S[s] if isinstance(s, str) else s, v, arr)
merges, cfs = [], []

ANO = '$P$2'
M = '$G$6'       # mês do orçamento
CHAVE_M = '$P$6'  # "AAAA-MM" do mês
RENDA = '$D$11'
FIXAS = '$P$11'
APORTES = '$P$12'
INI = '$P$16'
def chave(d): return f'YEAR({d})&"-"&RIGHT("0"&MONTH({d}),2)'

# topo
put('P2', '=IFERROR(VALUE(INDEX(tblPlano[Valor],MATCH("Ano",tblPlano[Campo],0))),2027)', 't')
put('B2', f'=IF(TODAY()<DATE({ANO},1,1),"  Faltam "&(DATE({ANO},1,1)-TODAY())&" dias pra "&{ANO}&"  ",IF(YEAR(TODAY())={ANO},"  Dia "&(TODAY()-DATE({ANO}-1,12,31))&" de "&(DATE({ANO},12,31)-DATE({ANO}-1,12,31))&" · "&TEXT((TODAY()-DATE({ANO}-1,12,31))/(DATE({ANO},12,31)-DATE({ANO}-1,12,31)),"0%")&" do ano  ","  "&{ANO}&" ficou pra trás  "))', 'pilula')
put('B3', f'={ANO}&" é o ano de"', 'titulo')
put('Q4', '=IFERROR(""&INDEX(tblPlano[Valor],MATCH("Palavra",tblPlano[Campo],0)),"")', 't')
put('Q5', '=IFERROR(""&INDEX(tblPlano[Valor],MATCH("Frase",tblPlano[Campo],0)),"")', 't')
put('B4', '=IF(Q4="","constância",Q4)&"."', 'palavra')
put('B5', '=IF(Q5="","Escreva a frase do seu ano no app (tela Plano).","“"&Q5&"”")', 'frase')
put('N2', 'Atualiza sozinho com o app', 'hdir')
for c in 'BCDEFGHIJKLMN':
    pass

# ---------- Cada mês (B7:G13) ----------
put('B7', 'Cada mês', 'h')
put('G7', f'=MAX(DATE({ANO},1,1),DATE(YEAR(TODAY()),MONTH(TODAY()),1))', 'hmes')
M = '$G$7'
CHAVE_M = '$P$7'
put('P7', '=' + chave(M), 't')
for c, t, s in [('B', 'GRUPO', 'col'), ('C', '% RENDA', 'cold'), ('D', 'LIMITE', 'cold'), ('E', 'GASTO', 'cold'), ('F', 'USO', 'cold'), ('G', '', 'col')]:
    put(f'{c}8', t, s)
for i in range(3):
    r = 9 + i
    put(f'B{r}', f'=IFERROR(""&INDEX(tblOrcamento[Grupo],{i+1}),"")', 'tn')
    put(f'Q{r}', f'=IFERROR(";"&SUBSTITUTE(INDEX(tblOrcamento[Categorias],{i+1}),"; ",";")&";","")', 't')
    put(f'C{r}', f'=IF(B{r}="","",N(INDEX(tblOrcamento[% da renda],{i+1}))/100)', 'pctm')
    put(f'D{r}', f'=IF(B{r}="","",RENDA_*C{r})'.replace('RENDA_', '$D$13'), 'rs')
    put(f'E{r}', (f'=IF(B{r}="","",SUMPRODUCT((tblLanc[Movimento]="Despesa")*(tblLanc[1º mês]<={M})*(tblLanc[Último mês]>={M})'
                  f'*(tblLanc[Categoria]<>"Contas fixas")*(tblLanc[Categoria]<>"Aportes")*ISNUMBER(SEARCH(";"&tblLanc[Categoria]&";",Q{r})),tblLanc[Valor parcela])'
                  f'+IF(ISNUMBER(SEARCH(";Contas fixas;",Q{r})),$P$13,0)+IF(ISNUMBER(SEARCH(";Aportes;",Q{r})),$P$14,0))'), 'rsn')
    put(f'F{r}', f'=IF(OR(B{r}="",N(D{r})=0),"",E{r}/D{r})', 'pct')
    put(f'G{r}', f'=IF(F{r}="","",REPT("▰",MIN(10,ROUND(F{r}*10,0)))&REPT("▱",MAX(0,10-ROUND(F{r}*10,0))))', 'barra')
cfs.append(('F9:G11', '$F9>1', DXF_VERM))
put('B13', 'Renda do mês', 'tm')
put('D13', f'=SUMPRODUCT((tblLanc[Movimento]="Receita")*(tblLanc[1º mês]<={M})*(tblLanc[Último mês]>={M}),tblLanc[Valor parcela])', 'rsouro')
put('E13', '=IF(SUM(D9:D11)=0,"","Gasto R$ "&FIXED(SUM(E9:E11),0)&" de R$ "&FIXED(SUM(D9:D11),0))', 'tm')
put('P13', f'=IF(N(IFERROR(INDEX(tblMensal[Contas fixas],MATCH({M},tblMensal[Mês],0)),0))=0,N(Projeção!$C$7),INDEX(tblMensal[Contas fixas],MATCH({M},tblMensal[Mês],0)))', 't')
put('P14', f'=SUMPRODUCT((LEFT(tblAportes[Data],7)={CHAVE_M})*1,tblAportes[Valor])', 't')
put('B14', 'Troque o mês em G7 para ver outro mês. Os grupos e % vêm da aba Plano 2027 (ajuste pelo app).', 'nota')
merges.append('B14:G14')

# ---------- Sonhos do ano (I7:N14) ----------
put('I7', 'Sonhos do ano', 'h')
put('N7', '=COUNTIF(tblMetas[Meta],"?*")&" sonhos"', 'hdir')
for c, t, s in [('I', 'SONHO', 'col'), ('J', 'ALVO', 'cold'), ('K', 'GUARDADO', 'cold'), ('L', '%', 'cold'), ('M', '', 'col'), ('N', 'POR MÊS', 'cold')]:
    put(f'{c}8', t, s)
for i in range(6):
    r = 9 + i
    put(f'I{r}', f'=IFERROR(""&INDEX(tblMetas[Meta],{i+1}),"")', 'tn')
    put(f'J{r}', f'=IF(I{r}="","",N(INDEX(tblMetas[Valor alvo],{i+1})))', 'rs')
    put(f'K{r}', f'=IF(I{r}="","",N(INDEX(tblMetas[Já guardado],{i+1})))', 'rs')
    put(f'L{r}', f'=IF(I{r}="","",IF(N(J{r})=0,0,MIN(1,K{r}/J{r})))', 'pct')
    put(f'M{r}', f'=IF(I{r}="","",REPT("▰",ROUND(L{r}*10,0))&REPT("▱",10-ROUND(L{r}*10,0)))', 'barrao')
    put(f'N{r}', f'=IF(I{r}="","",N(INDEX(tblMetas[Por mês até o prazo],{i+1})))', 'rs')

# ---------- Gastos do ano (B17:G27) ----------
put('B17', 'Gastos do ano', 'h')
put('G17', '="pra não ser pego de surpresa"', 'hdir')
put('P16', f'=MAX(DATE({ANO},1,1),DATE(YEAR(TODAY()),MONTH(TODAY()),1))', 't')
for c, t, s in [('B', 'ITEM', 'col'), ('C', 'VALOR', 'cold'), ('D', 'MÊS', 'colc'), ('E', 'FORMA', 'colc'), ('F', 'POR MÊS', 'cold')]:
    put(f'{c}18', t, s)
for i in range(8):
    r = 19 + i
    put(f'B{r}', f'=IFERROR(""&INDEX(tblGastosAno[Item],{i+1}),"")', 't')
    put(f'C{r}', f'=IF(B{r}="","",N(INDEX(tblGastosAno[Valor],{i+1})))', 'rs')
    put(f'Q{r}', f'=IF(B{r}="","",IFERROR(DATE(LEFT(INDEX(tblGastosAno[Mês],{i+1}),4),RIGHT(INDEX(tblGastosAno[Mês],{i+1}),2),1),DATE({ANO},12,1)))', 't')
    put(f'R{r}', f'=IF(B{r}="","",MAX(1,N(INDEX(tblGastosAno[Parcelas],{i+1}))))', 't')
    put(f'D{r}', f'=IF(B{r}="","",Q{r})', 'mes')
    put(f'E{r}', f'=IF(B{r}="","",IF(R{r}>1,R{r}&"x","à vista"))', 'tm')
    put(f'F{r}', f'=IF(B{r}="","",IF(R{r}>1,C{r}/R{r},C{r}/MAX(1,(YEAR(Q{r})-YEAR({INI}))*12+MONTH(Q{r})-MONTH({INI})+1)))', 'rsn')
put('B27', 'Separar por mês', 'tm')
put('F27', '=SUM(F19:F26)', 'rsouro')

# ---------- Lista do ano (I17:N27) ----------
put('I17', 'Lista do ano', 'h')
put('N17', '=COUNTIF(tblLista[Feito],"Sim")&" de "&COUNTIF(tblLista[Item],"?*")&" vividos"', 'hdir')
for c, t, s in [('I', 'QUERO VIVER', 'col'), ('M', 'QUANDO', 'colc'), ('N', 'FEITO', 'colc')]:
    put(f'{c}18', t, s)
for i in range(8):
    r = 19 + i
    put(f'I{r}', f'=IFERROR(""&INDEX(tblLista[Item],{i+1}),"")', 't')
    merges.append(f'I{r}:L{r}')
    put(f'M{r}', f'=IF(OR(I{r}="",IFERROR(INDEX(tblLista[Mês],{i+1}),"")=""),"",IFERROR(DATE(LEFT(INDEX(tblLista[Mês],{i+1}),4),RIGHT(INDEX(tblLista[Mês],{i+1}),2),1),""))', 'mes')
    put(f'N{r}', f'=IF(I{r}="","",IF(INDEX(tblLista[Feito],{i+1})="Sim","✓","○"))', 'ok')

# ---------- Seu ano (B30:N43) ----------
put('B30', 'Seu ano', 'h')
put('N30', '="● sonho   ● gasto   ● viver"', 'hdir')
for c, t in [('B', 'MÊS'), ('C', 'SONHOS (PRAZO)'), ('G', 'GASTOS DO ANO'), ('K', 'QUERO VIVER')]:
    put(f'{c}31', t, 'col')
for n in range(1, 13):
    r = 31 + n
    put(f'B{r}', f'=DATE({ANO},{n},1)', 'mesn')
    put(f'P{r}', f'={ANO}&"-"&RIGHT("0"&{n},2)', 't')
    put(f'C{r}', f'=_xlfn.TEXTJOIN(" · ",TRUE,IF(tblMetas[Prazo]=$P{r},""&tblMetas[Meta],""))', 'sonho', arr=True)
    put(f'G{r}', f'=_xlfn.TEXTJOIN(" · ",TRUE,IF(tblGastosAno[Mês]=$P{r},""&tblGastosAno[Item],""))', 'gasto', arr=True)
    put(f'K{r}', f'=_xlfn.TEXTJOIN(" · ",TRUE,IF(tblLista[Mês]=$P{r},IF(tblLista[Feito]="Sim","✓ ","")&tblLista[Item],""))', 'viver', arr=True)
    merges += [f'C{r}:F{r}', f'G{r}:J{r}', f'K{r}:N{r}']
cfs.append(('B32:B43', 'AND(YEAR(TODAY())=YEAR($B32),MONTH(TODAY())=MONTH($B32))', DXF_HOJE))

# ---------- Hábitos da semana (B46:J53) ----------
put('B46', 'Hábitos da semana', 'h')
put('J46', '="semana de "&TEXT(TODAY()-WEEKDAY(TODAY(),3),"dd/mm")', 'hdir')
for k, d in enumerate('STQQSSD'):
    c = chr(ord('C') + k)
    put(f'{c}47', d, 'dia')
    put(f'{c}48', f'=TODAY()-WEEKDAY(TODAY(),3)+{k}', 'dian')
put('J47', 'SEMANA', 'colc')
for i in range(6):
    r = 49 + i
    put(f'B{r}', f'=IFERROR(""&INDEX(tblHabitos[Hábito],{i+1}),"")', 't')
    put(f'P{r}', f'=IFERROR(""&INDEX(tblHabitos[ID],{i+1}),"")', 't')
    for k in range(7):
        c = chr(ord('C') + k)
        d = f'{c}$48'
        put(f'{c}{r}', (f'=IF($B{r}="","",IF(COUNTIFS(tblHabitosLog[Hábito ID],$P{r},tblHabitosLog[Data],'
                        f'YEAR({d})&"-"&RIGHT("0"&MONTH({d}),2)&"-"&RIGHT("0"&DAY({d}),2))>0,"●",IF({d}>TODAY(),"·","○")))'), 'hab')
    put(f'J{r}', f'=IF(B{r}="","",COUNTIF(C{r}:I{r},"●")&"/7")', 'tm')
put('L46', 'Como usar', 'h')
put('L48', 'Tudo aqui é calculado: lançamentos, sonhos, gastos do ano, hábitos e lista vêm do app (abas Plano 2027 e Metas). Não precisa digitar nada nesta aba.', 'nota')
merges.append('L48:N53')

# ---------- montar a planilha ----------
ULT_L, ULT_C = 56, L('O')
cards = [(7, 14, 'B', 'G'), (7, 14, 'I', 'N'), (17, 27, 'B', 'G'), (17, 27, 'I', 'N'), (30, 43, 'B', 'N'), (46, 54, 'B', 'J'), (46, 54, 'L', 'N')]
def no_card(r, c):
    return any(a - 1 <= r <= b + 1 and L(x) <= c <= L(y) for a, b, x, y in cards)
linhas = []
alturas = {3: 36, 4: 46, 5: 22, 2: 22, 7: 26, 17: 26, 30: 26, 46: 26, 6: 10, 16: 10, 29: 10, 45: 10}
for r in range(1, ULT_L + 1):
    cs = []
    for c in range(1, L('R') + 1):
        if (r, c) in cel:
            s, v, arr = cel[(r, c)]
        elif c <= ULT_C:
            s, v, arr = (S['card'] if no_card(r, c) else S['fundo']), None, False
        else:
            continue
        a = ref(r, c)
        if v is None:
            cs.append(f'<c r="{a}" s="{s}"/>')
        elif isinstance(v, str) and v.startswith('='):
            f = escape(v[1:])
            fa = f' t="array" ref="{a}"' if arr else ''
            cs.append(f'<c r="{a}" s="{s}" t="str"><f{fa}>{f}</f><v></v></c>')
        else:
            cs.append(f'<c r="{a}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>')
    ht = alturas.get(r, 20 if 32 <= r <= 43 else 19)
    linhas.append(f'<row r="{r}" ht="{ht}" customHeight="1">{"".join(cs)}</row>')

larg = {'A': 3, 'B': 22, 'C': 12, 'D': 15, 'E': 13, 'F': 13, 'G': 21, 'H': 3, 'I': 24, 'J': 13, 'K': 13, 'L': 8, 'M': 14, 'N': 13, 'O': 3}
cols = ''.join(f'<col min="{L(k)}" max="{L(k)}" width="{w}" customWidth="1"/>' for k, w in larg.items())
cols += f'<col min="{L("P")}" max="{L("R")}" width="9" hidden="1" customWidth="1"/>'
cols += f'<col min="{L("S")}" max="40" width="9" style="{S["fundo"]}"/>'
MERGES = ''.join('<mergeCell ref="%s"/>' % m for m in merges)
cf = ''.join(f'<conditionalFormatting sqref="{rg}"><cfRule type="expression" dxfId="{d}" priority="{i+1}"><formula>{escape(f)}</formula></cfRule></conditionalFormatting>' for i, (rg, f, d) in enumerate(cfs))
sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
         '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
         '<sheetPr><tabColor rgb="FFE49B6A"/><pageSetUpPr fitToPage="1"/></sheetPr>'
         f'<dimension ref="A1:R{ULT_L}"/>'
         '<sheetViews><sheetView showGridLines="0" showRowColHeaders="0" tabSelected="1" zoomScale="100" workbookViewId="0"><selection activeCell="G7" sqref="G7"/></sheetView></sheetViews>'
         f'<sheetFormatPr defaultRowHeight="19" customHeight="1"/><cols>{cols}</cols>'
         f'<sheetData>{"".join(linhas)}</sheetData>'
         f'<mergeCells count="{len(merges)}">{MERGES}</mergeCells>'
         f'{cf}'
         '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
         '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>'
         '</worksheet>')

# arquivo novo
k = 1
while f'xl/worksheets/sheet{k}.xml' in arq: k += 1
caminho = f'xl/worksheets/sheet{k}.xml'
arq[caminho] = sheet.encode('utf8')
gravar_estilos()

rels = txt('xl/_rels/workbook.xml.rels')
ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
rid = f'rId{max(ids) + 1}'
rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{k}.xml"/></Relationships>')
arq['xl/_rels/workbook.xml.rels'] = rels.encode('utf8')
ct = txt('[Content_Types].xml')
ct = ct.replace('</Types>', f'<Override PartName="/{caminho}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
arq['[Content_Types].xml'] = ct.encode('utf8')

sid = max(int(x) for x in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wb)) + 1
wb = re.sub(r'<sheets>', f'<sheets><sheet name="{NOME}" sheetId="{sid}" r:id="{rid}"/>', wb, count=1)
wb = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + 1}"', wb)
wb = re.sub(r'activeTab="\d+"', 'activeTab="0"', wb)
wb = re.sub(r' firstSheet="\d+"', '', wb)
wb = re.sub(r'<calcPr([^>]*?)\s*fullCalcOnLoad="[^"]*"', r'<calcPr\1', wb)
wb = re.sub(r'<calcPr', '<calcPr fullCalcOnLoad="1"', wb, count=1)
arq['xl/workbook.xml'] = wb.encode('utf8')
for n in list(arq):
    if n.startswith('xl/worksheets/sheet') and n != caminho:
        s = txt(n)
        if 'tabSelected="1"' in s:
            arq[n] = s.replace(' tabSelected="1"', '').encode('utf8')

with zipfile.ZipFile(SAI, 'w', zipfile.ZIP_DEFLATED) as z:
    for n in zin.namelist():
        z.writestr(n, arq[n])
    for n in arq:
        if n not in zin.namelist():
            z.writestr(n, arq[n])
print('ok', caminho, rid, 'estilos novos:', {k: len(v) for k, v in novos.items()})
