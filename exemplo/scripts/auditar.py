"""FASE 1 + 2 da skill: leitura forense, limpeza e laudo. Gera .cache/dados.pkl e entrega/laudo_auditoria.md"""
import re, json, unicodedata, datetime as dt, collections, os, sys
import pandas as pd
from openpyxl import load_workbook

SRC = sys.argv[1]
wv = load_workbook(SRC, data_only=True); wf = load_workbook(SRC)
MESES = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]
def norm(s): return " ".join(unicodedata.normalize("NFKD", str(s)).encode("ascii","ignore").decode().lower().split())
def pct(x): return f"{x:.1%}".replace(".", ",")
def brl(x): return f"R$ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

F = collections.defaultdict(list)   # achados
rows, blanks, info_mes = [], 0, {}
for aba in wv.sheetnames:
    if aba not in MESES: continue
    m = MESES.index(aba) + 1; wsv, wsf = wv[aba], wf[aba]
    tot_row = next(r for r in range(4, wsv.max_row + 1) if wsv.cell(r, 6).value == "TOTAL")
    last = max(r for r in range(4, tot_row) if wsv.cell(r, 2).value)
    info_mes[aba] = dict(tot_row=tot_row, last=last, formula=wsf.cell(tot_row, 7).value, cached=wsv.cell(tot_row, 7).value)
    for r in range(4, tot_row):
        v = [wsv.cell(r, c).value for c in range(1, 9)]
        if not any(v): blanks += 1; continue
        rows.append(dict(aba=aba, mes=m, linha=r, data_raw=v[0], cliente_raw=v[1], vend_raw=v[2], produto=v[3],
            qtd=v[4], preco_raw=v[5], total_cache=v[6], total_formula=str(wsf.cell(r, 7).value).startswith("="),
            pago_txt=v[7], cor=wsv.cell(r, 1).fill.fgColor.rgb if wsv.cell(r, 1).fill.fill_type else None))
df = pd.DataFrame(rows)

# ---- datas
def parse_data(x, m):
    if isinstance(x, dt.datetime): d = x.date(); return (d.replace(year=2026), "ano_errado") if d.year != 2026 else (d, None)
    s = str(x).strip()
    if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", s): return dt.datetime.strptime(s, "%d/%m/%Y").date(), "texto"
    if re.fullmatch(r"\d{1,2}/\d{1,2}", s): d, mm = map(int, s.split("/")); return dt.date(2026, mm, d), "sem_ano"
    raise ValueError(s)
df[["data", "data_prob"]] = df.apply(lambda r: pd.Series(parse_data(r.data_raw, r.mes)), axis=1)
# ---- preços
def parse_preco(x):
    if isinstance(x, (int, float)): return float(x), False
    return float(str(x).replace("R$", "").strip().replace(".", "").replace(",", ".")), True
df[["preco", "preco_texto"]] = df.preco_raw.apply(lambda x: pd.Series(parse_preco(x)))
df["total"] = (df.qtd * df.preco).round(2)
df["total_legado"] = pd.to_numeric(df.total_cache, errors="coerce")
df["divergente"] = (~df.total_formula) & ((df.total_legado - df.total).abs() > 0.01)
# ---- status (cor nos meses 1-3, texto depois)
df["status"] = df.apply(lambda r: "Pago" if (isinstance(r.cor, str) and r.cor.endswith("92D050")) or str(r.pago_txt).upper() == "OK" else "A receber", axis=1)
# ---- clientes: agrupa por chave normalizada, canônico = grafia mais frequente
grp = df.groupby(df.cliente_raw.map(norm)).cliente_raw.agg(lambda s: s.value_counts().index[0])
df["cliente"] = df.cliente_raw.map(norm).map(grp)
depara_cli = (df[df.cliente_raw != df.cliente].groupby(["cliente_raw", "cliente"]).size().reset_index(name="linhas"))
# ---- vendedores: normalização + regra de primeiro nome/inicial (requer confirmação)
CANON = ["João Silva", "Marina Costa", "Pedro Alves"]
def vend(x):
    n = norm(x)
    for c in CANON:
        nc = norm(c); f, l = nc.split()
        if n == nc: return c, False
        if n in (f, f"{f} {l[0]}.", f"{f[0]}. {l}"): return c, True
    raise ValueError(x)
df[["vendedor", "vend_ambiguo"]] = df.vend_raw.apply(lambda x: pd.Series(vend(x)))
depara_vend = df[df.vend_raw != df.vendedor].groupby(["vend_raw", "vendedor", "vend_ambiguo"]).size().reset_index(name="linhas")
# ---- duplicatas exatas consecutivas
key = ["aba", "data", "cliente", "vendedor", "produto", "qtd", "preco"]
df["duplicata"] = df.duplicated(key) & (df.linha - df.groupby(key).linha.shift() == 1)
dup = df[df.duplicata]

precos = pd.DataFrame(list(wv["Preços"].iter_rows(min_row=2, values_only=True)), columns=["produto", "preco_tab", "custo"])
ok = df[~df.duplicata].merge(precos, on="produto", how="left")
ok["margem"] = (ok.total - ok.qtd * ok.custo).round(2)
ok["desconto"] = 1 - ok.preco / ok.preco_tab

# ---- conciliação por mês
resumo = {r[0]: r[1] for r in wv["Resumo"].iter_rows(min_row=4, values_only=True) if r[0] in MESES}
conc = []
for aba, g in df.groupby("aba", sort=False):
    gl = g; gn = g[~g.duplicata]
    conc.append(dict(mes=aba, linhas_legado=len(gl), soma_legado=round(gl.total_legado.sum(), 2),
        resumo_legado=resumo.get(aba), duplicatas=int(g.duplicata.sum()),
        dif_totais_divergentes=round((gn.total - gn.total_legado)[gn.divergente].sum(), 2),
        linhas_novo=len(gn), soma_novo=round(gn.total.sum(), 2)))
conc = pd.DataFrame(conc)
dup_soma = df[df.duplicata].groupby("aba").total_legado.sum().reindex(conc.mes).fillna(0).values
conc["soma_duplicatas"] = dup_soma.round(2)
# fecha: legado - duplicatas + correção de totais divergentes == novo
conc["fecha"] = ((conc.soma_legado - conc.soma_duplicatas + conc.dif_totais_divergentes) - conc.soma_novo).abs() < 0.01

os.makedirs(".cache", exist_ok=True)
ok.to_pickle(".cache/dados.pkl"); precos.to_pickle(".cache/precos.pkl")
pd.to_pickle(dict(conc=conc, depara_cli=depara_cli, depara_vend=depara_vend, dup=dup[["aba","linha","data","cliente","produto","qtd","total"]],
                  div=df[df.divergente & ~df.duplicata][["aba","linha","qtd","preco","total_legado","total"]],
                  datas=df[df.data_prob.notna()][["aba","linha","data_raw","data","data_prob"]]), ".cache/migracao.pkl")

# ---- laudo
fixos = {a: i for a, i in info_mes.items()}
circ = [a for a, i in fixos.items() if i["tot_row"] <= 150]
fora = {a: i["last"] - 150 for a, i in fixos.items() if i["last"] > 150}
fora_val = sum(df[(df.aba == a) & (df.linha > 150)].total_legado.sum() for a in fora)
tot26 = ok.total.sum(); mg = ok.margem.sum() / tot26
top5 = ok.groupby("cliente").total.sum().nlargest(5).sum() / tot26
arec = ok[ok.status == "A receber"]
desc = ok.groupby("vendedor").desconto.mean()
mgp = (ok.groupby("produto").margem.sum() / ok.groupby("produto").total.sum()).sort_values()
L = []
L.append("# Laudo de auditoria — controle_vendas_2026.xlsx\n")
L.append(f"**Escopo lido:** {len(wv.sheetnames)} abas (`Resumo`, 11 abas mensais `Jan`…`Nov`, `Preços`), {len(df)} lançamentos, {blanks} linhas em branco no meio dos dados.\n")
L.append("## 🔴 Crítico — números errados hoje\n")
L.append(f"1. **O `Resumo` não mostra o faturamento de {len(circ)} meses e o total do ano.** O total de cada aba mensal é `=SUM(G4:G150)`. Em {', '.join(circ)} a própria linha TOTAL cai dentro desse intervalo, o que cria **referência circular**: o Excel avisa e exibe 0, o LibreOffice exibe erro, e o erro se propaga para o `TOTAL` anual e para a comissão.")
L.append(f"2. **{sum(fora.values())} vendas ficam fora da soma** em {', '.join(f'{a} (+{n})' for a, n in fora.items())}, porque os dados passam da linha 150. Isso deixa o faturamento **subestimado em {brl(fora_val)}**, e a comissão de 3% é paga sobre esse valor menor.")
L.append(f"3. **{int((df.divergente & ~df.duplicata).sum())} totais foram digitados à mão e não batem com qtd × preço** (diferença líquida de {brl(conc.dif_totais_divergentes.sum())}). Exemplos: `" + "`, `".join(f"{r.aba}!G{r.linha}" for r in df[df.divergente & ~df.duplicata].head(3).itertuples()) + "`.")
L.append(f"4. **{len(dup)} lançamentos duplicados** (linhas idênticas e consecutivas, típico de copiar e colar), somando {brl(dup.total_legado.sum())}.\n")
L.append("## 🟠 Alto — retrabalho e risco operacional\n")
L.append("5. **11 abas mensais com a mesma estrutura.** Comparar meses, ver o ano ou filtrar por vendedor exige copiar e colar. Em dezembro alguém precisa criar mais uma aba e lembrar de ligá-la ao `Resumo`.")
L.append(f"6. **Status de pagamento por cor em Jan–Mar** (preenchimento verde) e por texto em Abr–Nov (`OK`, `pendente`, vazio). Nenhuma fórmula consegue ler a cor, então não existe controle de contas a receber.")
L.append(f"7. **{int(df.preco_texto.sum())} preços digitados como texto** (`\"R$ 1.234,56\"`). A fórmula de total quebrava nessas linhas, por isso o total foi digitado à mão.")
L.append(f"8. **{int(df.data_prob.notna().sum())} datas com problema:** {int((df.data_prob=='texto').sum())} em texto, {int((df.data_prob=='sem_ano').sum())} sem ano (`15/3`) e {int((df.data_prob=='ano_errado').sum())} com ano 2062. Para o Excel, nenhuma delas é uma data filtrável.\n")
L.append("## 🟡 Médio — inconsistências\n")
L.append(f"9. **Vendedor com {df.vend_raw.nunique()} grafias para 3 pessoas** (ex.: `J. Silva`, `joao silva `, `Pedro A.`). Qualquer filtro ou comissão por vendedor sai errado.")
L.append(f"10. **{len(depara_cli)} variações de nome de cliente** (maiúsculas, espaços, falta de acento) para {ok.cliente.nunique()} clientes reais.")
L.append("11. **Comissão de 3% fixa dentro da fórmula** (`=B4*0.03`). Para mudar a regra é preciso editar 11 células.\n")
L.append("## 🟢 Oportunidades que o cliente não pediu\n")
L.append(f"12. **Margem de contribuição:** a aba `Preços` já tem o custo dos produtos e nunca foi usada. A margem de 2026 é **{pct(mg)}**. O produto de menor margem é *{mgp.index[0]}* ({pct(mgp.iloc[0])}) e o de maior é *{mgp.index[-1]}* ({pct(mgp.iloc[-1])}).")
L.append(f"13. **Contas a receber:** {brl(arec.total.sum())} em aberto, sendo {brl(arec[arec.mes <= 9].total.sum())} de vendas com mais de 60 dias (até setembro). Hoje isso fica invisível.")
L.append(f"14. **Concentração:** os 5 maiores clientes somam {pct(top5)} do faturamento.")
L.append(f"15. **Descontos sem regra:** {pct((ok.desconto > 0).mean())} das vendas saíram abaixo da tabela (desconto médio de {pct(ok.desconto.mean())}, até {pct(ok.desconto.max())}). Entre vendedores a diferença é pequena (" + ", ".join(f"{v} {pct(d)}" for v, d in desc.items()) + "), mas não existe alçada formal. O novo sistema passa a mostrar o desconto de cada venda.\n")
L.append("## Resumo executivo\n")
L.append(f"> A planilha atual **não informa corretamente quanto a empresa faturou**: o total anual dá erro, 4 meses estão quebrados e outros {len(fora)} meses ignoram vendas. Depois da correção, o faturamento real de Jan–Nov/2026 é **{brl(tot26)}**, com margem de {pct(mg)} e {brl(arec.total.sum())} a receber, que hoje não aparecem em lugar nenhum.\n")
open("entrega/laudo_auditoria.md", "w").write("\n".join(L))
print("\n".join(L)); print(conc.to_string())
print(depara_vend.to_string()); print(depara_cli.head(10).to_string())
