"""QA da skill: varre erros de fórmula no arquivo recalculado e confere KPIs contra pandas."""
import sys, re, pandas as pd
from openpyxl import load_workbook
f = sys.argv[1]
wv = load_workbook(f, data_only=True)
ERR = re.compile(r"^#(REF!|VALUE!|NAME\?|DIV/0!|N/A|NUM!|NULL!)")
for ws in wv.worksheets:
    errs = [(c.coordinate, c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str) and ERR.match(c.value)]
    if ws.title == "_CALC":  # #N/A intencional nas séries de gráfico (lacunas)
        errs = [e for e in errs if e[1] != "#N/A"]
    print(f"{ws.title:14s} erros: {len(errs)}", errs[:8])
d = pd.read_pickle(".cache/dados.pkl"); nov = d[d.mes == 11]; out = d[d.mes == 10]
k = wv["_CALC"]
calc = {r[0].value: r for r in k.iter_rows(min_row=10, max_row=21)}
last = list(k.iter_rows(min_row=22, max_row=22, values_only=True))[0]
exp = dict(fat=nov.total.sum(), margem=nov.margem.sum() / nov.total.sum(), n=len(nov), ticket=nov.total.sum() / len(nov),
           areceber=d[d.status == "A receber"].total.sum(), areceber60=d[(d.status == "A receber") & (d.mes <= 9)].total.sum())
got = dict(fat=last[1], margem=last[5], n=last[6], ticket=last[7], areceber=k["B6"].value, areceber60=k["B7"].value)
for key in exp: print(f"{key:11s} esperado {exp[key]:>14,.4f}  planilha {got[key]:>14,.4f}  {'OK' if abs(exp[key]-got[key])<1e-6*max(1,abs(exp[key])) else 'DIVERGE'}")
q = wv["_QA"]
print("QA alertas:", [(r[0].value, r[1].value) for r in q.iter_rows(min_row=4, max_row=11)])
print("Conciliação:", [r[9].value for r in q.iter_rows(min_row=17, max_row=27)])
