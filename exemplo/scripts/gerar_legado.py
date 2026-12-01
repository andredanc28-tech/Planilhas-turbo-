"""Gera uma planilha legada FICTÍCIA e propositalmente bagunçada (distribuidora de bebidas)."""
import random, datetime as dt, sys
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font

random.seed(42)
out = sys.argv[1]
PRODUTOS = [  # produto, preço tabela, custo
    ("Cerveja Pilsen 600ml cx12", 89.90, 61.00), ("Cerveja IPA Long Neck cx24", 189.00, 128.00),
    ("Refrigerante Cola 2L fd6", 54.00, 39.50), ("Refrigerante Guaraná 2L fd6", 48.00, 33.80),
    ("Água Mineral 500ml fd12", 18.50, 10.20), ("Água com Gás 500ml fd12", 22.00, 12.90),
    ("Energético 250ml fd6", 39.90, 27.40), ("Suco Uva Integral 1L cx6", 72.00, 50.10),
    ("Chopp Pilsen Barril 30L", 420.00, 300.00), ("Gelo Filtrado 5kg", 9.90, 4.10),
]
CLIENTES = ["Bar do Zé", "Boteco Central", "Restaurante Sabor & Arte", "Lanchonete Ponto Certo",
    "Mercadinho São Jorge", "Pizzaria Bella Napoli", "Hotel Mirante", "Choperia Alemã",
    "Quiosque Praia Norte", "Padaria Trigo de Ouro", "Bar Esquina 22", "Restaurante Oliva",
    "Empório Gourmet", "Conveniência Posto Sol", "Buffet Festa Feliz", "Hamburgueria Brasa",
    "Clube Atlético", "Sushi Kenzo", "Cantina da Nona", "Espetinho do Gaúcho",
    "Bar Lua Cheia", "Café Aroma", "Adega Vinhedo", "Lanchonete Universitária", "Pub Irish Rose"]
VEND = {"João Silva": ["João Silva", "joao silva ", "J. Silva", "JOÃO SILVA"],
        "Marina Costa": ["Marina Costa", "MARINA COSTA", "Marina", "marina costa"],
        "Pedro Alves": ["Pedro Alves", "pedro alves", "Pedro A."]}
MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov"]
NOMES = ["JANEIRO","FEVEREIRO","MARÇO","ABRIL","MAIO","JUNHO","JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO"]
VERDE = PatternFill("solid", fgColor="92D050")
peso_cli = [random.uniform(0.3, 3) for _ in CLIENTES]

wb = Workbook(); wb.remove(wb.active)
resumo_rows = []
for m, (aba, nome) in enumerate(zip(MESES, NOMES), start=1):
    ws = wb.create_sheet(aba)
    ws["A1"] = f"VENDAS {nome} 2026"; ws["A1"].font = Font(bold=True, size=14)
    ws.append([]); ws.append(["Data", "Cliente", "Vendedor", "Produto", "Qtd", "Valor Unit", "Total", "Pago?"])
    n = int(110 + m * 6 + random.randint(-10, 10))          # cresce ao longo do ano
    dias = sorted(random.randint(1, 28) for _ in range(n))
    r = 4
    for i, d in enumerate(dias):
        if random.random() < 0.015:                            # linha em branco perdida no meio
            r += 1
        prod, preco, _ = random.choice(PRODUTOS)
        vend = random.choices(list(VEND), weights=[5, 4, 3])[0]
        cli = random.choices(CLIENTES, weights=peso_cli)[0]
        qtd = random.choice([1, 1, 2, 2, 3, 4, 5, 6, 8, 10]) if "Barril" not in prod else random.choice([1, 1, 2])
        preco = round(preco * random.choice([1, 1, 1, 0.97, 0.95, 0.93]), 2)   # descontos
        data = dt.date(2026, m, d)
        rnd = random.random()
        if rnd < 0.05:   data_cel = data.strftime("%d/%m/%Y")             # data como texto
        elif rnd < 0.07: data_cel = f"{d}/{m}"                             # sem ano
        elif rnd < 0.075: data_cel = dt.date(2062, m, d)                   # ano digitado errado
        else:            data_cel = data
        cli_cel = cli
        if random.random() < 0.08: cli_cel = random.choice([cli.upper(), cli + " ", cli.lower(), cli.replace("é", "e").replace("ã", "a")])
        vend_cel = random.choice(VEND[vend]) if random.random() < 0.25 else vend
        ws.cell(r, 1, data_cel); ws.cell(r, 2, cli_cel); ws.cell(r, 3, vend_cel); ws.cell(r, 4, prod); ws.cell(r, 5, qtd)
        if random.random() < 0.06:          # preço como texto -> total digitado à mão
            ws.cell(r, 6, f"R$ {preco:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            ws.cell(r, 7, round(qtd * preco, 2))
        elif random.random() < 0.012:       # total digitado à mão, com erro
            ws.cell(r, 6, preco); ws.cell(r, 7, round(qtd * preco * random.choice([10, 0.1, 1.1]), 2))
        else:
            ws.cell(r, 6, preco); ws.cell(r, 7, f"=E{r}*F{r}")
        pago = (m <= 9 and random.random() < 0.9) or (m == 10 and random.random() < 0.6) or (m == 11 and random.random() < 0.25)
        if m <= 3:                           # Jan-Mar: status por COR
            if pago:
                for c in range(1, 9): ws.cell(r, c).fill = VERDE
        else:
            ws.cell(r, 8, "OK" if pago else ("pendente" if random.random() < 0.5 else None))
        if random.random() < 0.012:          # duplicata exata (copiou e colou 2x)
            r += 1
            for c in range(1, 9):
                ws.cell(r, c, ws.cell(r - 1, c).value if c != 7 or not str(ws.cell(r-1, 7).value).startswith("=") else f"=E{r}*F{r}")
                ws.cell(r, c).fill = ws.cell(r - 1, c).fill.copy()
        r += 1
    last = r - 1
    tot = last + 2
    ws.cell(tot, 6, "TOTAL"); ws.cell(tot, 7, "=SUM(G4:G150)")       # intervalo fixo!
    ws.cell(tot, 6).font = ws.cell(tot, 7).font = Font(bold=True)
    resumo_rows.append((aba, tot))

wsr = wb.create_sheet("Resumo", 0)
wsr.append(["RESUMO 2026"]); wsr.append([]); wsr.append(["Mês", "Faturamento", "Comissão (3%)"])
for i, (aba, tot) in enumerate(resumo_rows, start=4):
    wsr.append([aba, f"='{aba}'!G{tot}", f"=B{i}*0.03"])
wsr.append(["TOTAL", f"=SUM(B4:B{3+len(resumo_rows)})", f"=SUM(C4:C{3+len(resumo_rows)})"])
wsp = wb.create_sheet("Preços")
wsp.append(["Produto", "Preço tabela", "Custo"])
for p in PRODUTOS: wsp.append(list(p))
wb.save(out); print("ok", out)
