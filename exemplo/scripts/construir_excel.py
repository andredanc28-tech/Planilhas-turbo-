"""FASE 4 (rota Excel) da skill: constrói o sistema turbinado a partir dos dados limpos (.cache/*.pkl).
Uso: python3 construir_excel.py saida.xlsx   (env FONT=Inter para renderizar no Linux)"""
import os, re, sys, datetime as dt
import pandas as pd, xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc, xl_col_to_name as col

OUT = sys.argv[1]
FONT = os.environ.get("FONT", "Segoe UI")
APP = "Distribuidora Gelato"
T = dict(primary="#0B3D2E", primary_dark="#072A20", primary_soft="#E7F0EC", accent="#F2B705",
         canvas="#F3F5F4", card="#FFFFFF", border="#E1E6E3", text="#1E2430", muted="#6B7585",
         success="#1E8E3E", warning="#C98A00", danger="#D93025", calc_bg="#F7F8F8")

dados = pd.read_pickle(".cache/dados.pkl").sort_values(["data", "aba", "linha"]).reset_index(drop=True)
precos = pd.read_pickle(".cache/precos.pkl")
mig = pd.read_pickle(".cache/migracao.pkl")
dados["id"] = range(1, len(dados) + 1)
N = len(dados); ULTIMO_ID = N

wb = xlsxwriter.Workbook(OUT)
wb.set_properties({"title": f"{APP} — Painel Comercial", "company": APP, "comments": "v1.0 — gerado pela skill planilhas-turbo-webapp"})
_fmt = {}
def F(**p):
    p = {"font_name": FONT, "font_size": 10, "font_color": T["text"], "valign": "vcenter", **p}
    k = tuple(sorted(p.items()))
    if k not in _fmt: _fmt[k] = wb.add_format(p)
    return _fmt[k]

def this_row(table, f):
    """[@Col] / [@[Col X]] -> tb[[#This Row],[Col]] (forma completa: Excel e LibreOffice entendem)."""
    f = re.sub(r"\[@\[([^\]]+)\]\]", lambda m: f"{table}[[#This Row],[{m.group(1)}]]", f)
    return re.sub(r"\[@([^\[\]]+)\]", lambda m: f"{table}[[#This Row],[{m.group(1)}]]", f)

class Canvas:
    """Acumula conteúdo + estilo por célula e grava no final (permite bordas de cartão + conteúdo na mesma célula)."""
    def __init__(s, ws, base): s.ws, s.base, s.cells, s.merges = ws, base, {}, []
    def style(s, r, c, **p): s.cells.setdefault((r, c), {"v": None, "p": {}})["p"].update(p)
    def put(s, r, c, v, **p): s.style(r, c, **p); s.cells[(r, c)]["v"] = v
    def merge(s, r1, c1, r2, c2, v=None, **p):
        if (r1, c1) == (r2, c2): return s.put(r1, c1, v, **p)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1): s.style(r, c, **p)
        s.cells[(r1, c1)]["v"] = v; s.merges.append((r1, c1, r2, c2))
    def card(s, r1, c1, r2, c2):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                b = {"bg_color": T["card"]}
                if r == r1: b.update(top=1, top_color=T["border"])
                if r == r2: b.update(bottom=1, bottom_color=T["border"])
                if c == c1: b.update(left=1, left_color=T["border"])
                if c == c2: b.update(right=1, right_color=T["border"])
                s.style(r, c, **b)
    def flush(s):
        inside = set()
        for r1, c1, r2, c2 in s.merges:
            p = {}
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    p.update({k: v for k, v in s.cells[(r, c)]["p"].items() if k not in p or k in ("top", "bottom", "left", "right") or k.endswith("_color")})
                    inside.add((r, c))
            p = {**s.cells[(r1, c1)]["p"], **{k: v for k, v in p.items() if k in ("top", "bottom", "left", "right", "top_color", "bottom_color", "left_color", "right_color")}}
            v = s.cells[(r1, c1)]["v"]
            fmt = F(**{**s.base, **p})
            if isinstance(v, str) and v.startswith("="):
                s.ws.merge_range(r1, c1, r2, c2, "", fmt); s.ws.write_formula(r1, c1, v, fmt)
            else:
                s.ws.merge_range(r1, c1, r2, c2, v if v is not None else "", fmt)
        for (r, c), d in s.cells.items():
            if (r, c) in inside: continue
            fmt = F(**{**s.base, **d["p"]}); v = d["v"]
            if v is None: s.ws.write_blank(r, c, None, fmt)
            elif isinstance(v, str) and v.startswith("="): s.ws.write_formula(r, c, v, fmt)
            elif isinstance(v, (dt.date, dt.datetime)): s.ws.write_datetime(r, c, v, fmt)
            else: s.ws.write(r, c, v, fmt)

TABS = [("📊 Dashboard", "Dashboard"), ("Vendas", "Vendas"), ("Cadastros", "Cadastros"), ("LEIA-ME", "Leia-me")]
def app_bar(cv, last_col, sub, current):
    """Barra de app: nome do sistema + navegação entre abas."""
    ws = cv.ws
    ws.set_row(0, 8); ws.set_row(1, 34); ws.set_row(2, 20); ws.set_row(3, 10)
    for c in range(1, last_col + 1): cv.style(1, c, bg_color=T["primary"])
    cv.put(1, 1, f"{APP}  ·  Painel Comercial", font_color="#FFFFFF", bold=True, font_size=14, indent=1)
    c = last_col - 2 * (len(TABS) - 1)
    for sheet, label in TABS:
        is_cur = sheet == current
        ws.write_url(1, c, f"internal:'{sheet}'!A1", F(bg_color=T["primary"], font_color=T["accent"] if is_cur else "#FFFFFF",
                     bold=is_cur, font_size=10, align="center"), string=label)
        cv.cells.pop((1, c), None); c += 2
    cv.put(2, 1, sub, font_color=T["muted"], font_size=9, indent=1)

# abas na ordem final de exibição
wsD = wb.add_worksheet("📊 Dashboard"); wsV = wb.add_worksheet("Vendas"); wsC = wb.add_worksheet("Cadastros")
wsL = wb.add_worksheet("LEIA-ME"); wsK = wb.add_worksheet("_CALC"); wsQ = wb.add_worksheet("_QA")

# ---------------------------------------------------------------- Vendas (tabela de fato)
COLS = [  # nome, largura, tipo, formato
    ("ID", 7, "in", "0"), ("Data", 11, "in", "dd/mm/yyyy"), ("Cliente", 28, "in", None), ("Vendedor", 15, "in", None),
    ("Produto", 30, "in", None), ("Qtd", 6, "in", "0"), ("Preço Unit", 12, "in", '"R$" #,##0.00'), ("Status", 12, "in", None),
    ("Competência", 13, "calc", "mmm/yy"), ("Total", 12, "calc", '"R$" #,##0.00'), ("Preço Tabela", 11, "calc", '"R$" #,##0.00'),
    ("Desconto", 9, "calc", "0.0%;-0.0%;-"), ("Custo Unit", 10, "calc", '"R$" #,##0.00'), ("Margem R$", 12, "calc", '"R$" #,##0.00'),
    ("Margem %", 9, "calc", "0.0%")]
FORM = {
    "Competência": '=IF([@Data]="","",DATE(YEAR([@Data]),MONTH([@Data]),1))',
    "Total": '=IF(OR([@Qtd]="",[@[Preço Unit]]=""),"",[@Qtd]*[@[Preço Unit]])',
    "Preço Tabela": '=IFERROR(INDEX(tb_Produtos[Preço Tabela],MATCH([@Produto],tb_Produtos[Produto],0)),"")',
    "Desconto": '=IF(OR([@[Preço Tabela]]="",[@[Preço Unit]]=""),"",1-[@[Preço Unit]]/[@[Preço Tabela]])',
    "Custo Unit": '=IFERROR(INDEX(tb_Produtos[Custo],MATCH([@Produto],tb_Produtos[Produto],0)),"")',
    "Margem R$": '=IF(OR([@Total]="",[@[Custo Unit]]=""),"",[@Total]-[@Qtd]*[@[Custo Unit]])',
    "Margem %": '=IF(OR([@[Margem R$]]="",[@Total]=0),"",[@[Margem R$]]/[@Total])'}
HDR = 4; R0 = HDR + 1; RN = HDR + N; RMAX = RN + 5000
cvV = Canvas(wsV, {"bg_color": T["canvas"]})
wsV.hide_gridlines(2); wsV.set_tab_color(T["primary"]); wsV.set_zoom(90)
wsV.set_column(0, 0, 2, F(bg_color=T["canvas"]))
for i, (n, w, t, nf) in enumerate(COLS, start=1):
    wsV.set_column(i, i, w, F(bg_color=T["canvas"]))
wsV.set_column(len(COLS) + 1, 40, 4, F(bg_color=T["canvas"]))
app_bar(cvV, len(COLS), "Lançamentos de venda · digite na primeira linha vazia abaixo da tabela, que ela cresce sozinha. "
        "Colunas verdes-claras são calculadas.", "Vendas")
cvV.put(2, len(COLS) - 2, "Próximo ID:", font_color=T["muted"], font_size=9, align="right")
cvV.put(2, len(COLS) - 1, "=MAX(tb_Vendas[ID])+1", bold=True, font_color=T["primary"], align="left", num_format="0")
cvV.flush()
wsV.set_row(HDR, 30)
data_rows = [[r.id, r.data, r.cliente, r.vendedor, r.produto, int(r.qtd), float(r.preco), r.status] + [None] * 7 for r in dados.itertuples()]
cols_spec = []
for n, w, t, nf in COLS:
    hp = dict(bold=True, font_color="#FFFFFF", bg_color=T["primary"], text_wrap=True) if t == "in" else \
         dict(bold=True, font_color=T["primary_dark"], bg_color=T["primary_soft"], text_wrap=True)
    cp = dict(num_format=nf) if nf else {}
    if t == "calc": cp.update(font_color=T["muted"], bg_color=T["calc_bg"])
    spec = {"header": n, "header_format": F(**hp), "format": F(**cp)}
    if n in FORM: spec["formula"] = this_row("tb_Vendas", FORM[n])
    cols_spec.append(spec)
wsV.add_table(HDR, 1, RN, len(COLS), {"name": "tb_Vendas", "style": "Table Style Light 1", "data": data_rows, "columns": cols_spec})
wsV.freeze_panes(R0, 0); wsV.set_landscape(); wsV.fit_to_pages(1, 0); wsV.repeat_rows(HDR)
# blindagem: validações (alcançam linhas novas abaixo da tabela)
def dv(c, opts): wsV.data_validation(R0, c, RMAX, c, {**opts, "error_type": "stop"})
dv(1, {"validate": "custom", "value": f"=COUNTIF($B${R0+1}:$B${RMAX+1},B{R0+1})=1", "error_title": "ID repetido", "error_message": "Este ID já existe. Use o 'Próximo ID' mostrado acima da tabela."})
dv(2, {"validate": "date", "criteria": "between", "minimum": dt.date(2020, 1, 1), "maximum": dt.date(2035, 12, 31), "error_title": "Data inválida", "error_message": "Digite uma data válida no formato dd/mm/aaaa."})
dv(3, {"validate": "list", "source": "=lst_Clientes", "error_title": "Cliente não cadastrado", "error_message": "Escolha um cliente da lista. Cliente novo? Cadastre primeiro na aba Cadastros."})
dv(4, {"validate": "list", "source": "=lst_Vendedores", "error_title": "Vendedor inválido", "error_message": "Escolha um vendedor da lista."})
dv(5, {"validate": "list", "source": "=lst_Produtos", "error_title": "Produto não cadastrado", "error_message": "Escolha um produto da lista. Produto novo? Cadastre na aba Cadastros."})
dv(6, {"validate": "integer", "criteria": ">", "value": 0, "error_title": "Quantidade inválida", "error_message": "Quantidade deve ser um número inteiro maior que zero."})
dv(7, {"validate": "decimal", "criteria": ">", "value": 0, "error_title": "Preço inválido", "error_message": "Digite só o número (ex.: 89,90), sem 'R$'."})
dv(8, {"validate": "list", "source": ["Pago", "A receber"], "error_title": "Status inválido", "error_message": "Use Pago ou A receber."})
rng = f"B{R0+1}:P{RMAX+1}"
wsV.conditional_format(rng, {"type": "formula", "criteria": f'=AND($B{R0+1}<>"",OR($C{R0+1}="",$D{R0+1}="",$E{R0+1}="",$F{R0+1}="",$G{R0+1}="",$H{R0+1}=""))',
                             "format": wb.add_format({"bg_color": "#FDECEA"})})
wsV.conditional_format(f"I{R0+1}:I{RMAX+1}", {"type": "cell", "criteria": "==", "value": '"A receber"', "format": wb.add_format({"font_color": T["warning"], "bold": True})})
wsV.conditional_format(f"I{R0+1}:I{RMAX+1}", {"type": "cell", "criteria": "==", "value": '"Pago"', "format": wb.add_format({"font_color": T["success"]})})
wsV.conditional_format(f"M{R0+1}:M{RMAX+1}", {"type": "formula", "criteria": f'=AND(ISNUMBER($M{R0+1}),$M{R0+1}>cfg_DescontoMax)', "format": wb.add_format({"font_color": T["danger"], "bold": True})})

# ---------------------------------------------------------------- Cadastros
cvC = Canvas(wsC, {"bg_color": T["canvas"]})
wsC.set_landscape(); wsC.fit_to_pages(1, 1); wsC.hide_gridlines(2); wsC.set_tab_color(T["accent"]); wsC.set_zoom(90)
widths = [2, 30, 12, 12, 11, 3, 28, 11, 11, 13, 10, 3, 28, 13, 11]
for i, w in enumerate(widths): wsC.set_column(i, i, w, F(bg_color=T["canvas"]))
wsC.set_column(len(widths), 40, 4, F(bg_color=T["canvas"]))
app_bar(cvC, 14, "Cadastros e parâmetros · altere aqui e o sistema inteiro se atualiza.", "Cadastros")
for c, t in [(1, "PRODUTOS"), (6, "CLIENTES"), (12, "VENDEDORES E METAS")]:
    cvC.put(4, c, t, bold=True, font_color=T["primary"], font_size=9)
cvC.put(10, 12, "PARÂMETROS", bold=True, font_color=T["primary"], font_size=9)
params = [("Desconto máximo sem aprovação", 0.05, "0%", "cfg_DescontoMax"), ("Início do painel", dt.date(2026, 1, 1), "dd/mm/yyyy", "cfg_InicioPainel")]
for i, (lbl, v, nf, nm) in enumerate(params):
    r = 11 + i
    cvC.put(r, 12, lbl, bg_color=T["card"], bottom=1, bottom_color=T["border"], font_size=9, indent=1)
    cvC.put(r, 13, v, bg_color="#FFFBEA", bottom=1, bottom_color=T["border"], num_format=nf, bold=True, locked=False)
    wb.define_name(nm, f"=Cadastros!${col(13)}${r+1}")
cvC.flush()
hdr_in = lambda: F(bold=True, font_color="#FFFFFF", bg_color=T["primary"], text_wrap=True)
hdr_calc = lambda: F(bold=True, font_color=T["primary_dark"], bg_color=T["primary_soft"], text_wrap=True)
calc = lambda nf=None: F(font_color=T["muted"], bg_color=T["calc_bg"], **({"num_format": nf} if nf else {}))
wsC.set_row(5, 30)
wsC.add_table(5, 1, 5 + len(precos), 4, {"name": "tb_Produtos", "style": "Table Style Light 1",
    "data": [[p.produto, p.preco_tab, p.custo, None] for p in precos.itertuples()],
    "columns": [{"header": "Produto", "header_format": hdr_in()},
                {"header": "Preço Tabela", "header_format": hdr_in(), "format": F(num_format='"R$" #,##0.00')},
                {"header": "Custo", "header_format": hdr_in(), "format": F(num_format='"R$" #,##0.00')},
                {"header": "Margem Tabela", "header_format": hdr_calc(), "format": calc("0.0%"),
                 "formula": this_row("tb_Produtos", '=IF([@[Preço Tabela]]=0,"",([@[Preço Tabela]]-[@Custo])/[@[Preço Tabela]])')}]})
clientes = sorted(dados.cliente.unique())
wsC.add_table(5, 6, 5 + len(clientes), 10, {"name": "tb_Clientes", "style": "Table Style Light 1",
    "data": [[c, None, None, None, None] for c in clientes],
    "columns": [{"header": "Cliente", "header_format": hdr_in()},
                {"header": "Primeira compra", "header_format": hdr_calc(), "format": calc("dd/mm/yyyy"),
                 "formula": this_row("tb_Clientes", '=IF(COUNTIF(tb_Vendas[Cliente],[@Cliente])=0,"",_xlfn.MINIFS(tb_Vendas[Data],tb_Vendas[Cliente],[@Cliente]))')},
                {"header": "Última compra", "header_format": hdr_calc(), "format": calc("dd/mm/yyyy"),
                 "formula": this_row("tb_Clientes", '=IF(COUNTIF(tb_Vendas[Cliente],[@Cliente])=0,"",_xlfn.MAXIFS(tb_Vendas[Data],tb_Vendas[Cliente],[@Cliente]))')},
                {"header": "Faturamento total", "header_format": hdr_calc(), "format": calc('"R$" #,##0'),
                 "formula": this_row("tb_Clientes", '=SUMIFS(tb_Vendas[Total],tb_Vendas[Cliente],[@Cliente])')},
                {"header": "Dias sem comprar", "header_format": hdr_calc(), "format": calc("0"),
                 "formula": this_row("tb_Clientes", '=IF([@[Última compra]]="","",MAX(tb_Vendas[Data])-[@[Última compra]])')}]})
wsC.conditional_format(6, 10, 6 + 500, 10, {"type": "cell", "criteria": ">", "value": 30, "format": wb.add_format({"font_color": T["danger"], "bold": True})})
# metas: SUGESTÃO = média Jun–Nov do vendedor + 10%, arredondada (validar com o cliente)
meta = (dados[dados.mes >= 6].groupby("vendedor").total.sum() / 6 * 1.10).round(-3)
vend = sorted(dados.vendedor.unique())
wsC.add_table(5, 12, 5 + len(vend), 14, {"name": "tb_Vendedores", "style": "Table Style Light 1",
    "data": [[v, float(meta[v]), 0.03] for v in vend],
    "columns": [{"header": "Vendedor", "header_format": hdr_in()},
                {"header": "Meta Mensal", "header_format": hdr_in(), "format": F(num_format='"R$" #,##0')},
                {"header": "Comissão", "header_format": hdr_in(), "format": F(num_format="0.0%")}]})
for nm, ref in [("lst_Clientes", "=tb_Clientes[Cliente]"), ("lst_Produtos", "=tb_Produtos[Produto]"), ("lst_Vendedores", "=tb_Vendedores[Vendedor]")]:
    wb.define_name(nm, ref)

# ---------------------------------------------------------------- _CALC (oculta)
wsK.set_column(0, 30, 14)
hdrK = F(bold=True, bg_color="#DDDDDD")
wsK.write(0, 0, "Camada de cálculo do Dashboard — não editar. Tudo aqui é lido pelo Dashboard.", F(bold=True))
# parâmetros derivados
wsK.write_row(2, 0, ["Parâmetro", "Valor"], hdrK)
P = [("calc_Vend", "Critério vendedor", '=IF(sel_Vendedor="Todos","*",sel_Vendedor)', None),
     ("calc_Meta", "Meta do filtro", '=IF(sel_Vendedor="Todos",SUM(tb_Vendedores[Meta Mensal]),SUMIFS(tb_Vendedores[Meta Mensal],tb_Vendedores[Vendedor],sel_Vendedor))', '#,##0'),
     ("calc_AReceber", "A receber até o mês", '=SUMIFS(tb_Vendas[Total],tb_Vendas[Status],"A receber",tb_Vendas[Vendedor],calc_Vend,tb_Vendas[Competência],"<="&sel_Mes)', '#,##0.00'),
     ("calc_AReceber60", "A receber +60 dias", '=SUMIFS(tb_Vendas[Total],tb_Vendas[Status],"A receber",tb_Vendas[Vendedor],calc_Vend,tb_Vendas[Competência],"<="&EDATE(sel_Mes,-2))', '#,##0.00')]
for i, (nm, lbl, f, nf) in enumerate(P, start=3):
    wsK.write(i, 0, lbl); wsK.write_formula(i, 1, f, F(num_format=nf) if nf else None)
    wb.define_name(nm, f"='_CALC'!$B${i+1}")
# série de 12 meses terminando no mês selecionado
TR0 = 10
heads = ["Competência", "Faturamento", "Fat (gráfico)", "Meta", "Margem R$", "Margem %", "Nº vendas", "Ticket médio", "A receber (mês)", "% Meta"]
wsK.write_row(TR0 - 1, 0, heads, hdrK)
for i in range(12):
    r = TR0 + i; R = r + 1
    crit = f'tb_Vendas[Competência],$A{R},tb_Vendas[Vendedor],calc_Vend'
    wsK.write_formula(r, 0, f"=EDATE(sel_Mes,{i-11})", F(num_format="mmm/yy"))
    wsK.write_formula(r, 1, f"=SUMIFS(tb_Vendas[Total],{crit})", F(num_format="#,##0.00"))
    wsK.write_formula(r, 2, f"=IF(B{R}=0,NA(),B{R})", F(num_format="#,##0.00"))
    wsK.write_formula(r, 3, "=calc_Meta", F(num_format="#,##0"))
    wsK.write_formula(r, 4, f"=SUMIFS(tb_Vendas[Margem R$],{crit})", F(num_format="#,##0.00"))
    wsK.write_formula(r, 5, f'=IF(B{R}=0,"",E{R}/B{R})', F(num_format="0.0%"))
    wsK.write_formula(r, 6, f"=COUNTIFS({crit})")
    wsK.write_formula(r, 7, f'=IF(G{R}=0,"",B{R}/G{R})', F(num_format="#,##0.00"))
    wsK.write_formula(r, 8, f'=SUMIFS(tb_Vendas[Total],{crit},tb_Vendas[Status],"A receber")', F(num_format="#,##0.00"))
    wsK.write_formula(r, 9, f'=IF(D{R}=0,"",B{R}/D{R})', F(num_format="0%"))
CUR, PREV = TR0 + 11 + 1, TR0 + 10 + 1  # linhas Excel (1-based) do mês atual / anterior
for nm, c in [("kpi_Fat", "B"), ("kpi_Margem", "E"), ("kpi_MargemPct", "F"), ("kpi_NVendas", "G"), ("kpi_Ticket", "H"), ("kpi_PctMeta", "J")]:
    wb.define_name(nm, f"='_CALC'!${c}${CUR}"); wb.define_name(nm + "_Ant", f"='_CALC'!${c}${PREV}")
TRNG = lambda c: f"'_CALC'!${c}${TR0+1}:${c}${TR0+12}"

def ranking(c0, title, src_list, n_slots, top, metric_formula):
    """Bloco de ranking sem SORT/FILTER (compatível com qualquer Excel): lista -> valor -> chave de desempate -> top N."""
    L = [col(c0 + k) for k in range(8)]
    wsK.write_row(TR0 - 1, c0, [f"{title}: item", "Valor", "Fat", "Margem R$", "Chave", "Rank: item", "Rank: valor", "Rank: margem %"], hdrK)
    for i in range(n_slots):
        r = TR0 + i; R = r + 1
        wsK.write_formula(r, c0, f'=IFERROR(INDEX({src_list},{i+1}),"")')
        crit = f'{{}},{L[0]}{R},tb_Vendas[Competência],sel_Mes,tb_Vendas[Vendedor],calc_Vend'
        wsK.write_formula(r, c0 + 1, f'=IF({L[0]}{R}="","",{metric_formula.format(crit.format(KEYCOL))})')
        wsK.write_formula(r, c0 + 2, f'=IF({L[0]}{R}="","",SUMIFS(tb_Vendas[Total],{crit.format(KEYCOL)}))')
        wsK.write_formula(r, c0 + 3, f'=IF({L[0]}{R}="","",SUMIFS(tb_Vendas[Margem R$],{crit.format(KEYCOL)}))')
        wsK.write_formula(r, c0 + 4, f'=IF({L[0]}{R}="","",{L[1]}{R}-{i+1}/1000000)')
    keys = f"${L[4]}${TR0+1}:${L[4]}${TR0+n_slots}"
    for k in range(top):
        r = TR0 + k; R = r + 1
        m = f"MATCH(LARGE({keys},{k+1}),{keys},0)"
        wsK.write_formula(r, c0 + 5, f'=IFERROR(INDEX(${L[0]}${TR0+1}:${L[0]}${TR0+n_slots},{m}),"")')
        wsK.write_formula(r, c0 + 6, f'=IFERROR(INDEX(${L[1]}${TR0+1}:${L[1]}${TR0+n_slots},{m}),NA())', F(num_format="#,##0"))
        wsK.write_formula(r, c0 + 7, f'=IFERROR(INDEX(${L[3]}${TR0+1}:${L[3]}${TR0+n_slots},{m})/INDEX(${L[2]}${TR0+1}:${L[2]}${TR0+n_slots},{m}),"")', F(num_format="0.0%"))
    return c0 + 5
KEYCOL = "tb_Vendas[Produto]"
PROD_RANK = ranking(12, "Produto", "tb_Produtos[Produto]", 30, 10, "SUMIFS(tb_Vendas[Margem R$],{})")
KEYCOL = "tb_Vendas[Cliente]"
CLI_RANK = ranking(21, "Cliente", "tb_Clientes[Cliente]", 200, 5, "SUMIFS(tb_Vendas[Total],{})")
# listas dos filtros do Dashboard
wsK.write(TR0 - 1, 30, "Lista meses", hdrK); wsK.write(TR0 - 1, 31, "Lista vendedores", hdrK)
for i in range(24): wsK.write_formula(TR0 + i, 30, f"=EDATE(cfg_InicioPainel,{i})", F(num_format="mmm/yy"))
wsK.write(TR0, 31, "Todos")
for i in range(20): wsK.write_formula(TR0 + 1 + i, 31, f'=IFERROR(INDEX(tb_Vendedores[Vendedor],{i+1}),"")')
wb.define_name("lst_Meses", f"='_CALC'!$AE${TR0+1}:$AE${TR0+24}")
wb.define_name("lst_VendFiltro", f"=OFFSET('_CALC'!$AF${TR0+1},0,0,1+COUNTA(tb_Vendedores[Vendedor]),1)")
wsK.hide(); wsK.protect()

# ---------------------------------------------------------------- _QA (oculta): integridade + conciliação da migração
wsQ.set_column(0, 0, 46); wsQ.set_column(1, 12, 14)
wsQ.write(0, 0, "Qualidade dos dados — checagens vivas", F(bold=True, font_size=12))
checks = [
    ("IDs duplicados", "=SUMPRODUCT(--(COUNTIF(tb_Vendas[ID],tb_Vendas[ID])>1))", True),
    ("Vendas com campo obrigatório vazio", '=SUMPRODUCT((tb_Vendas[ID]<>"")*(((tb_Vendas[Data]="")+(tb_Vendas[Cliente]="")+(tb_Vendas[Vendedor]="")+(tb_Vendas[Produto]="")+(tb_Vendas[Qtd]="")+(tb_Vendas[Preço Unit]=""))>0))', True),
    ("Cliente fora do cadastro", '=SUMPRODUCT((tb_Vendas[Cliente]<>"")*(COUNTIF(tb_Clientes[Cliente],tb_Vendas[Cliente])=0))', True),
    ("Produto fora do cadastro", '=SUMPRODUCT((tb_Vendas[Produto]<>"")*(COUNTIF(tb_Produtos[Produto],tb_Vendas[Produto])=0))', True),
    ("Vendedor fora do cadastro", '=SUMPRODUCT((tb_Vendas[Vendedor]<>"")*(COUNTIF(tb_Vendedores[Vendedor],tb_Vendas[Vendedor])=0))', True),
    ("Datas fora da faixa (antes do início ou >31 dias no futuro)", '=COUNTIFS(tb_Vendas[Data],"<"&cfg_InicioPainel)+COUNTIFS(tb_Vendas[Data],">"&(TODAY()+31))', True),
    ("(info) Vendas com desconto acima da alçada", '=COUNTIFS(tb_Vendas[Desconto],">"&cfg_DescontoMax)', False)]
wsQ.write_row(2, 0, ["Checagem", "Ocorrências"], hdrK)
for i, (lbl, f, is_alert) in enumerate(checks, start=3):
    wsQ.write(i, 0, lbl); wsQ.write_formula(i, 1, f)
n_alert = sum(1 for c in checks if c[2])
wsQ.write(3 + len(checks), 0, "TOTAL DE ALERTAS", F(bold=True))
wsQ.write_formula(3 + len(checks), 1, f"=SUM(B4:B{3+n_alert})", F(bold=True))
wb.define_name("qa_Alertas", f"='_QA'!$B${4+len(checks)}")
c0 = 13
wsQ.write(c0, 0, f"Conciliação da migração (registros com ID ≤ {ULTIMO_ID}; lançamentos novos não entram)", F(bold=True, font_size=12))
wsQ.write_row(c0 + 2, 0, ["Mês", "Linhas legado", "Duplicatas removidas", "Linhas esperadas", "Linhas atuais", "Soma legado", "Ajuste totais digitados", "Soma esperada", "Soma atual", "Status"], hdrK)
conc = mig["conc"]
for i, r in enumerate(conc.itertuples()):
    R = c0 + 3 + i; X = R + 1; m = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov"].index(r.mes) + 1
    comp = f"DATE(2026,{m},1)"
    wsQ.write(R, 0, f"{r.mes}/26")
    wsQ.write_row(R, 1, [r.linhas_legado, r.duplicatas, r.linhas_novo])
    wsQ.write_formula(R, 4, f'=COUNTIFS(tb_Vendas[Competência],{comp},tb_Vendas[ID],"<={ULTIMO_ID}")')
    wsQ.write_row(R, 5, [r.soma_legado, r.dif_totais_divergentes, r.soma_novo], F(num_format="#,##0.00"))
    wsQ.write_formula(R, 8, f'=SUMIFS(tb_Vendas[Total],tb_Vendas[Competência],{comp},tb_Vendas[ID],"<={ULTIMO_ID}")', F(num_format="#,##0.00"))
    wsQ.write_formula(R, 9, f'=IF(AND(E{X}=D{X},ABS(I{X}-H{X})<0.01),"OK","DIVERGE")')
wsQ.hide(); wsQ.protect()

# ---------------------------------------------------------------- Dashboard
wsD.activate(); wsD.set_first_sheet()
wsD.hide_gridlines(2); wsD.hide_row_col_headers(); wsD.set_tab_color(T["primary_dark"]); wsD.set_zoom(100)
CW, GW = 9, 2.3
GUT = {4, 8, 12, 16}  # colunas de respiro entre cartões (E, I, M, Q)
wsD.set_column(0, 0, GW, F(bg_color=T["canvas"]))
for c in range(1, 20): wsD.set_column(c, c, GW if c in GUT else CW, F(bg_color=T["canvas"]))
wsD.set_column(20, 40, CW, F(bg_color=T["canvas"]))
cv = Canvas(wsD, {"bg_color": T["canvas"]})
app_bar(cv, 19, None, "📊 Dashboard")
cv.put(2, 1, "Vendas, margem e recebíveis  ·  dados até", font_color=T["muted"], font_size=9, indent=1)
cv.merge(2, 5, 2, 6, "=MAX(tb_Vendas[Data])", font_color=T["muted"], font_size=9, bold=True, num_format="dd/mm/yyyy", align="left")
for r, h in {4: 30, 5: 12, 6: 24, 7: 40, 8: 20, 9: 30, 10: 8, 11: 16, 12: 28}.items(): wsD.set_row(r, h)
# filtros
cv.put(4, 1, "MÊS", font_size=8, bold=True, font_color=T["muted"], align="right")
cv.merge(4, 2, 4, 3, dt.date(2026, 11, 1), num_format="mmm/yy", bold=True, font_size=11, align="center", bg_color=T["card"],
         top=1, bottom=1, left=1, right=1, top_color=T["primary"], bottom_color=T["primary"], left_color=T["primary"], right_color=T["primary"], locked=False)
cv.put(4, 5, "VENDEDOR", font_size=8, bold=True, font_color=T["muted"], align="right")
cv.merge(4, 6, 4, 7, "Todos", bold=True, font_size=11, align="center", bg_color=T["card"],
         top=1, bottom=1, left=1, right=1, top_color=T["primary"], bottom_color=T["primary"], left_color=T["primary"], right_color=T["primary"], locked=False)
cv.put(4, 9, "▾ escolha nos campos ao lado", font_size=8, font_color=T["muted"], italic=True)
cv.merge(4, 15, 4, 19, '=IF(qa_Alertas=0,"●  Dados íntegros","●  "&qa_Alertas&" alerta(s) de qualidade")', font_size=9, bold=True, align="right", font_color=T["success"])
wb.define_name("sel_Mes", "='📊 Dashboard'!$C$5"); wb.define_name("sel_Vendedor", "='📊 Dashboard'!$G$5")
wsD.data_validation("C5", {"validate": "list", "source": "=lst_Meses", "error_message": "Escolha um mês da lista."})
wsD.data_validation("G5", {"validate": "list", "source": "=lst_VendFiltro", "error_message": "Escolha um vendedor ou Todos."})
# cartões de KPI
KPIS = [  # rótulo, valor, formato, linha 9 (fórmula, formato), sparkline (coluna _CALC, tipo), direção boa
    ("FATURAMENTO DO MÊS", "=kpi_Fat", '"R$" #,##0', ('=IF(kpi_Fat_Ant=0,"",kpi_Fat/kpi_Fat_Ant-1)', '▲ 0.0% "vs mês ant.";▼ 0.0% "vs mês ant.";0.0%'), ("B", "column"), 1),
    ("ATINGIMENTO DA META", '=IF(calc_Meta=0,"",kpi_Fat/calc_Meta)', "0%", ("=calc_Meta", '"Meta: R$" #,##0'), ("J", "column"), 0),
    ("MARGEM DE CONTRIBUIÇÃO", '=IF(kpi_Fat=0,"",kpi_MargemPct)', "0.0%", ('=IF(OR(kpi_Fat=0,kpi_Fat_Ant=0),"",(kpi_MargemPct-kpi_MargemPct_Ant)*100)', '▲ 0.0 "p.p. vs mês ant.";▼ 0.0 "p.p. vs mês ant.";0.0 "p.p."'), ("F", "column"), 1),
    ("TICKET MÉDIO", '=IF(kpi_NVendas=0,"",kpi_Ticket)', '"R$" #,##0', ("=kpi_NVendas", '0 "vendas no mês"'), ("H", "column"), 0),
    ("A RECEBER (ACUMULADO)", "=calc_AReceber", '"R$" #,##0', ("=calc_AReceber60", '"+60 dias: R$" #,##0'), ("I", "column"), -1)]
for k, (lbl, val, nf, (sub, subnf), (sc, st), good) in enumerate(KPIS):
    c1 = 1 + 4 * k; c2 = c1 + 2
    cv.card(6, c1, 10, c2)
    cv.merge(6, c1, 6, c2, lbl, font_size=8, bold=True, font_color=T["muted"], indent=1)
    cv.merge(7, c1, 7, c2, val, font_size=22, bold=True, num_format=nf, indent=1, align="left",
             font_color=T["text"])
    cv.merge(8, c1, 8, c2, sub, font_size=9, num_format=subnf, indent=1, align="left", font_color=T["danger"] if good == -1 else T["muted"], bold=good == -1)
    cv.merge(9, c1, 9, c2, None)
    wsD.add_sparkline(9, c1, {"range": TRNG(sc), "type": st, "series_color": T["primary"], "negative_color": T["danger"],
                              "high_point": st == "line", "last_point": True, "weight": 2.25, "markers_color": T["accent"], "last_color": T["accent"]})
    if good == 1:  # variação: verde se subiu, vermelho se caiu
        cell = rc(8, c1)
        wsD.conditional_format(cell, {"type": "cell", "criteria": ">", "value": 0, "format": wb.add_format({"font_color": T["success"], "bold": True})})
        wsD.conditional_format(cell, {"type": "cell", "criteria": "<", "value": 0, "format": wb.add_format({"font_color": T["danger"], "bold": True})})
wsD.conditional_format("F8", {"type": "cell", "criteria": ">=", "value": 1, "format": wb.add_format({"font_color": T["success"]})})
wsD.conditional_format("F8", {"type": "cell", "criteria": "between", "minimum": 0, "maximum": 0.8999, "format": wb.add_format({"font_color": T["danger"]})})
# cartões de gráfico
cv.card(12, 1, 29, 11); cv.card(12, 13, 29, 19)
cv.merge(12, 1, 12, 11, "Faturamento mensal × meta  ·  últimos 12 meses", bold=True, font_size=11, indent=1)
cv.merge(12, 13, 12, 19, "Margem por produto no mês (R$)", bold=True, font_size=11, indent=1)
for r in range(13, 30): wsD.set_row(r, 17)
def chart_base(ch):
    ch.set_chartarea({"border": {"none": True}, "fill": {"color": T["card"]}})
    ch.set_plotarea({"fill": {"color": T["card"]}})
    ch.set_legend({"position": "top", "font": {"name": FONT, "size": 9, "color": T["muted"]}})
ch = wb.add_chart({"type": "column"})
ch.add_series({"name": "Faturamento", "categories": TRNG("A"), "values": TRNG("C"), "fill": {"color": T["primary"]}, "gap": 60})
ln = wb.add_chart({"type": "line"})
ln.add_series({"name": "Meta", "categories": TRNG("A"), "values": TRNG("D"), "line": {"color": T["accent"], "width": 2.25, "dash_type": "dash"}})
ch.combine(ln); chart_base(ch)
ch.set_x_axis({"text_axis": True, "num_format": "mmm/yy", "num_font": {"name": FONT, "size": 8, "color": T["muted"]}, "line": {"color": T["border"]}, "major_tick_mark": "none"})
ch.set_y_axis({"num_format": '#,##0,"k"', "num_font": {"name": FONT, "size": 8, "color": T["muted"]}, "line": {"none": True},
               "major_gridlines": {"visible": True, "line": {"color": "#EEF1EF"}}, "major_tick_mark": "none"})
ch.set_size({"width": 640, "height": 372})
wsD.insert_chart(13, 1, ch, {"x_offset": 6, "y_offset": 2})
pc = f"'_CALC'!${col(PROD_RANK)}${TR0+1}:${col(PROD_RANK)}${TR0+10}"
pv = f"'_CALC'!${col(PROD_RANK+1)}${TR0+1}:${col(PROD_RANK+1)}${TR0+10}"
br = wb.add_chart({"type": "bar"})
br.add_series({"name": "Margem R$", "categories": pc, "values": pv, "fill": {"color": T["primary"]}, "gap": 45,
               "data_labels": {"value": True, "num_format": '#,##0', "font": {"name": FONT, "size": 8, "color": T["text"]}}})
chart_base(br); br.set_legend({"none": True}); br.set_title({"none": True})
br.set_y_axis({"reverse": True, "num_font": {"name": FONT, "size": 8, "color": T["text"]}, "line": {"color": T["border"]}, "major_tick_mark": "none"})
br.set_x_axis({"visible": False, "major_gridlines": {"visible": False}})
br.set_size({"width": 412, "height": 372})
wsD.insert_chart(13, 13, br, {"x_offset": 4, "y_offset": 2})
# tabelas: top 5 clientes e desempenho por vendedor
wsD.set_row(30, 16); wsD.set_row(31, 28); wsD.set_row(32, 22)
cv.card(31, 1, 38, 11); cv.card(31, 13, 38, 19)
cv.merge(31, 1, 31, 11, "Top 5 clientes do mês", bold=True, font_size=11, indent=1)
cv.merge(31, 13, 31, 19, "Desempenho por vendedor no mês (sem filtro de vendedor)", bold=True, font_size=11, indent=1)
th = dict(font_size=8, bold=True, font_color=T["muted"], bottom=1, bottom_color=T["border"])
for (c1, c2, t, al) in [(1, 5, "CLIENTE", "left"), (6, 7, "FATURAMENTO", "right"), (9, 9, "% DO MÊS", "right"), (10, 11, "MARGEM %", "right")]:
    cv.merge(32, c1, 32, c2, t, align=al, indent=1 if al == "left" else 0, **th)
cv.style(32, 8, **th)
CR = lambda c: f"'_CALC'!${col(c)}$"
for i in range(5):
    r = 33 + i; R = TR0 + 1 + i; wsD.set_row(r, 21)
    cv.merge(r, 1, r, 5, f'=IFERROR(INDEX(\'_CALC\'!${col(CLI_RANK)}${TR0+1}:${col(CLI_RANK)}${TR0+5},{i+1}),"")', indent=1, font_size=10)
    cv.merge(r, 6, r, 7, f'=IF({CR(CLI_RANK)}{R}="","",{CR(CLI_RANK+1)}{R})', num_format='"R$" #,##0', align="right", bold=True)
    cv.put(r, 9, f'=IF(OR({CR(CLI_RANK)}{R}="",kpi_Fat=0),"",{CR(CLI_RANK+1)}{R}/kpi_Fat)', num_format="0.0%", align="right", font_color=T["muted"])
    cv.merge(r, 10, r, 11, f'=IF({CR(CLI_RANK)}{R}="","",{CR(CLI_RANK+2)}{R})', num_format="0.0%", align="right")
for (c1, c2, t, al) in [(13, 14, "VENDEDOR", "left"), (15, 15, "FATURAM.", "right"), (17, 17, "% META", "right"), (18, 18, "MARGEM", "right"), (19, 19, "COMISSÃO", "right")]:
    cv.merge(32, c1, 32, c2, t, align=al, indent=1 if al == "left" else 0, **th)
cv.style(32, 16, **th)
for i in range(4):
    r = 33 + i; R = r + 1
    nm = f'INDEX(tb_Vendedores[Vendedor],{i+1})'
    fat = f'SUMIFS(tb_Vendas[Total],tb_Vendas[Vendedor],$N{R},tb_Vendas[Competência],sel_Mes)'
    cv.merge(r, 13, r, 14, f'=IFERROR({nm},"")', indent=1)
    cv.put(r, 15, f'=IF($N{R}="","",{fat})', num_format='"R$" #,##0', align="right", bold=True)
    cv.put(r, 17, f'=IF($N{R}="","",IFERROR(P{R}/INDEX(tb_Vendedores[Meta Mensal],{i+1}),""))', num_format="0%", align="right")
    cv.put(r, 18, f'=IF(OR($N{R}="",P{R}=0),"",SUMIFS(tb_Vendas[Margem R$],tb_Vendas[Vendedor],$N{R},tb_Vendas[Competência],sel_Mes)/P{R})', num_format="0.0%", align="right")
    cv.put(r, 19, f'=IF($N{R}="","",P{R}*INDEX(tb_Vendedores[Comissão],{i+1}))', num_format='"R$" #,##0', align="right", font_color=T["muted"])
wsD.conditional_format("R34:R37", {"type": "data_bar", "bar_color": T["primary_soft"], "bar_solid": True, "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1.2})
wsD.conditional_format("R34:R37", {"type": "cell", "criteria": ">=", "value": 1, "format": wb.add_format({"font_color": T["success"], "bold": True})})
cv.put(39, 1, "Fonte: aba Vendas  ·  filtros: mês e vendedor no topo  ·  definições dos indicadores na aba LEIA-ME", font_size=8, font_color=T["muted"], italic=True)
cv.flush()
wsD.conditional_format("P5", {"type": "formula", "criteria": "=qa_Alertas>0", "format": wb.add_format({"font_color": T["danger"]})})
wsD.protect("", {"objects": True, "select_locked_cells": True, "select_unlocked_cells": True})
wsD.set_landscape(); wsD.fit_to_pages(1, 1); wsD.print_area("A1:U41"); wsD.set_paper(9)

# ---------------------------------------------------------------- LEIA-ME
wsL.set_landscape(); wsL.fit_to_pages(1, 1); wsL.hide_gridlines(2); wsL.set_tab_color(T["muted"])
wsL.set_column(0, 0, 2, F(bg_color=T["canvas"])); wsL.set_column(1, 1, 30, F(bg_color=T["canvas"])); wsL.set_column(2, 2, 70, F(bg_color=T["canvas"]))
wsL.set_column(3, 9, 9, F(bg_color=T["canvas"])); wsL.set_column(10, 40, 4, F(bg_color=T["canvas"]))
cvL = Canvas(wsL, {"bg_color": T["canvas"]})
app_bar(cvL, 9, "Guia de uso · versão 1.0", "LEIA-ME")
txt = [
    ("h", "COMO LANÇAR UMA VENDA"),
    ("Onde", "Aba Vendas, na primeira linha vazia logo abaixo da tabela. A tabela cresce sozinha e as colunas verdes-claras se calculam."),
    ("ID", "Use o número de 'Próximo ID' mostrado acima da tabela. O sistema recusa ID repetido."),
    ("Cliente / Produto / Vendedor", "Escolha na lista. Cliente ou produto novo: cadastre primeiro na aba Cadastros."),
    ("Preço", "Digite só o número (ex.: 89,90). Desconto acima do limite em Cadastros › Parâmetros aparece em vermelho."),
    ("Status", "'Pago' ou 'A receber'. Ao receber, troque para 'Pago'. É isso que alimenta o card A Receber."),
    ("h", "DASHBOARD"),
    ("Filtros", "Escolha o mês e o vendedor nos campos do topo. Todos os cards, gráficos e tabelas obedecem a esses filtros."),
    ("Faturamento do mês", "Soma de Qtd × Preço das vendas do mês (pagas ou não). A variação compara com o mês anterior."),
    ("Atingimento da meta", "Faturamento ÷ meta mensal (soma das metas dos vendedores, ou a meta do vendedor filtrado)."),
    ("Margem de contribuição", "(Faturamento − Qtd × Custo do produto) ÷ Faturamento. Mostra quanto sobra das vendas para pagar despesas fixas e gerar lucro."),
    ("Ticket médio", "Faturamento ÷ número de vendas do mês."),
    ("A receber (acumulado)", "Soma das vendas 'A receber' até o mês filtrado. '+60 dias' = vendas em aberto de dois ou mais meses antes."),
    ("Comissão", "Faturamento do vendedor no mês × % de comissão em Cadastros › Vendedores."),
    ("Selo de qualidade", "'Dados íntegros' em verde significa que não há ID duplicado, campo obrigatório vazio, cadastro inexistente nem data fora da faixa. Detalhes: clique com o botão direito numa aba › Reexibir › _QA."),
    ("h", "PREMISSAS DESTA VERSÃO"),
    ("Custo histórico", "A margem usa o custo atual do cadastro de produtos, inclusive para vendas antigas (a planilha anterior não registrava custo por data)."),
    ("Metas", "As metas mensais iniciais são uma SUGESTÃO (média de jun–nov/26 + 10%). Ajuste em Cadastros › Vendedores."),
    ("Compatibilidade", "Funciona no Excel 2019, 2021 e 365 (Windows/Mac/Web). Não usa macros."),
    ("h", "VERSÃO E SUPORTE"),
    ("v1.0", "Migração de 11 abas mensais (Jan–Nov/26) para tabela única, com conciliação 100% (ver _QA)."),
    ("Suporte", "[preencher: nome / WhatsApp / e-mail da consultoria]")]
r = 4
for k, v in txt:
    if k == "h":
        r += 1; cvL.put(r, 1, v, bold=True, font_color=T["primary"], font_size=9); r += 1; continue
    cvL.put(r, 1, k, bold=True, bg_color=T["card"], bottom=1, bottom_color=T["border"], indent=1, valign="top")
    cvL.put(r, 2, v, bg_color=T["card"], bottom=1, bottom_color=T["border"], text_wrap=True, valign="top")
    wsL.set_row(r, 6 + 14 * max(1, -(-len(v) // 72))); r += 1
cvL.flush()
# ordem das abas: Dashboard primeiro
wb.close()
print("ok", OUT, "linhas:", N)
