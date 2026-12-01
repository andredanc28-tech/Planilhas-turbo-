# Exemplo completo: Distribuidora Gelato (dados fictícios)

Execução da skill `planilhas-turbo-webapp` de ponta a ponta, na rota **Excel**, sobre uma planilha legada fictícia e propositalmente bagunçada.

| Pasta | Conteúdo |
|---|---|
| `legado/controle_vendas_2026.xlsx` | Planilha "do cliente": 11 abas mensais, `Resumo`, `Preços`. Sujeiras: totais com intervalo fixo (circular e incompleto), datas e preços em texto, status por cor, nomes com várias grafias, duplicatas e totais digitados à mão. |
| `entrega/laudo_auditoria.md` | Fases 1–2: diagnóstico quantificado por severidade. |
| `entrega/Gelato_Painel_Comercial_v1.xlsx` | Fase 4: o sistema turbinado, com o histórico já migrado. |
| `entrega/plano_migracao.md` | Fase 5: de-para, registros ajustados, conciliação mês a mês, delta e roteiro de virada. |
| `previews/` | Renderização das abas (LibreOffice, fonte Inter, locale en-US: no Excel em pt-BR aparece `R$ 46.573` e `nov/26`). |
| `scripts/` | Pipeline reproduzível: `gerar_legado.py` → `auditar.py` → `construir_excel.py` → `plano_migracao.py`, com `recalc.py` + `verificar.py` para QA. |

```bash
cd exemplo
python3 scripts/gerar_legado.py legado/raw.xlsx && python3 scripts/recalc.py legado/raw.xlsx legado/controle_vendas_2026.xlsx
python3 scripts/auditar.py legado/controle_vendas_2026.xlsx
python3 scripts/construir_excel.py entrega/Gelato_Painel_Comercial_v1.xlsx
python3 scripts/plano_migracao.py
python3 scripts/recalc.py entrega/Gelato_Painel_Comercial_v1.xlsx /tmp/check.xlsx && python3 scripts/verificar.py /tmp/check.xlsx
```

![Dashboard](previews/1_dashboard.png)
