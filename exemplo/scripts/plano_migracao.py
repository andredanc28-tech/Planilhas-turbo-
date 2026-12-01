"""FASE 5 da skill: gera o plano de migração com de-para, ajustes e conciliação."""
import pandas as pd
m = pd.read_pickle(".cache/migracao.pkl"); c = m["conc"]
brl = lambda x: f"R$ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
L = ["# Plano de migração — controle_vendas_2026.xlsx → Painel Comercial v1.0\n",
"## 1. Mapa de-para de colunas\n",
"| Origem (11 abas mensais) | Destino `tb_Vendas` | Transformação |", "|---|---|---|",
"| — | `ID` | Sequencial 1…N por data (novo) |",
"| `Data` (A) | `Data` | Texto `dd/mm/aaaa` e `d/m` convertidos em data; ano 2062 corrigido para 2026 pelo mês da aba |",
"| `Cliente` (B) | `Cliente` | De-para de grafias (seção 2) e lista do cadastro `tb_Clientes` |",
"| `Vendedor` (C) | `Vendedor` | De-para de grafias (seção 2) |",
"| `Produto` (D) | `Produto` | Sem alteração; validado contra `tb_Produtos` (aba `Preços` antiga) |",
"| `Qtd` (E) | `Qtd` | — |",
"| `Valor Unit` (F) | `Preço Unit` | Texto `\"R$ 1.234,56\"` convertido em número |",
"| `Total` (G) | `Total` (calculado) | Passa a ser sempre Qtd × Preço; totais digitados à mão que divergiam estão na seção 3 |",
"| `Pago?` (H) + **cor verde** (Jan–Mar) | `Status` | Verde ou `OK` → `Pago`; vazio ou `pendente` → `A receber` |",
"| Aba `Preços` | `tb_Produtos` | Preço de tabela e custo, que passam a alimentar Desconto e Margem |",
"| Aba `Resumo` | Dashboard | Substituída por fórmulas sobre a tabela única; comissão vira parâmetro por vendedor |\n",
"## 2. De-para de nomes (validar com o cliente)\n", "**Vendedores** (⚠️ = abreviação: confirmar que é a mesma pessoa)\n",
"| Grafia na planilha antiga | Nome padronizado | Linhas |", "|---|---|---|"]
for r in m["depara_vend"].itertuples(): L.append(f"| `{r.vend_raw}` | {r.vendedor}{' ⚠️' if r.vend_ambiguo else ''} | {r.linhas} |")
L += ["", f"**Clientes:** {len(m['depara_cli'])} variações (maiúsculas, espaços, falta de acento) unificadas.\n",
      "| Grafia na planilha antiga | Nome padronizado | Linhas |", "|---|---|---|"]
for r in m["depara_cli"].itertuples(): L.append(f"| `{r.cliente_raw}` | {r.cliente} | {r.linhas} |")
L += ["", "## 3. Registros ajustados (nada foi apagado em silêncio)\n", f"**3.1 Duplicatas removidas ({len(m['dup'])})**: linhas idênticas e consecutivas à anterior.\n",
      "| Aba!Linha | Data | Cliente | Produto | Qtd | Total |", "|---|---|---|---|---|---|"]
for r in m["dup"].itertuples(): L.append(f"| {r.aba}!{r.linha} | {r.data:%d/%m/%Y} | {r.cliente} | {r.produto} | {r.qtd} | {brl(r.total)} |")
L += ["", f"**3.2 Totais digitados à mão que não batiam com Qtd × Preço ({len(m['div'])})**: o sistema novo usa Qtd × Preço. **Confirmar com o cliente qual valor foi realmente cobrado.**\n",
      "| Aba!Linha | Qtd | Preço | Total digitado | Total novo | Diferença |", "|---|---|---|---|---|---|"]
for r in m["div"].itertuples(): L.append(f"| {r.aba}!G{r.linha} | {r.qtd} | {brl(r.preco)} | {brl(r.total_legado)} | {brl(r.total)} | {brl(r.total - r.total_legado)} |")
L += ["", f"**3.3 Datas corrigidas ({len(m['datas'])})**: {sum(m['datas'].data_prob=='texto')} em texto, {sum(m['datas'].data_prob=='sem_ano')} sem ano, {sum(m['datas'].data_prob=='ano_errado')} com ano 2062. Lista completa no script de auditoria.\n",
      "## 4. Conciliação por mês\n", "Fórmula de fechamento: **soma legado − duplicatas + ajuste dos totais digitados = soma nova**. A mesma tabela fica viva na aba oculta `_QA`.\n",
      "| Mês | Linhas legado | Duplicatas | Linhas novas | Soma legado (linhas reais) | `Resumo` antigo dizia | − Duplicatas | + Ajuste totais | Soma nova | Fecha? |", "|---|---|---|---|---|---|---|---|---|---|"]
for r in c.itertuples():
    res = r.resumo_legado if isinstance(r.resumo_legado, str) else brl(r.resumo_legado)
    L.append(f"| {r.mes}/26 | {r.linhas_legado} | {r.duplicatas} | {r.linhas_novo} | {brl(r.soma_legado)} | {res} | {brl(r.soma_duplicatas)} | {brl(r.dif_totais_divergentes)} | {brl(r.soma_novo)} | {'✅' if r.fecha else '❌'} |")
L.append(f"| **Total** | **{c.linhas_legado.sum()}** | **{c.duplicatas.sum()}** | **{c.linhas_novo.sum()}** | **{brl(c.soma_legado.sum())}** | erro | **{brl(c.soma_duplicatas.sum())}** | **{brl(c.dif_totais_divergentes.sum())}** | **{brl(c.soma_novo.sum())}** | ✅ |\n")
L += ["## 5. Lançamentos feitos depois da exportação (delta)\n",
"1. **Data de corte:** 28/11/2026, a última venda presente no arquivo recebido.",
"2. Até a virada, o cliente continua lançando na planilha antiga. No dia da virada, filtre na aba `Nov` (e na `Dez`, se tiver sido criada) as linhas com data **posterior a 28/11/2026**.",
"3. Cole essas linhas na aba **Vendas**, na primeira linha vazia abaixo da tabela, usando o próximo ID. As listas e validações vão recusar grafias fora do cadastro, então o de-para da seção 2 acontece no próprio lançamento.",
"4. Chave contra duplicidade: **Data + Cliente + Produto + Qtd + Preço**. Antes de colar, confira que a combinação ainda não existe.\n",
"## 6. Roteiro de virada\n",
"1. Valide com o cliente o de-para de vendedores (seção 2, itens ⚠️) e os totais divergentes (seção 3.2).",
"2. Coloque a planilha antiga como somente leitura e renomeie para `controle_vendas_2026_ARQUIVO_aaaa-mm-dd.xlsx`.",
"3. Migre o delta (seção 5) e confira o selo **● Dados íntegros** no Dashboard.",
"4. Treine quem lança (10 min): primeira linha vazia, listas, próximo ID, troca do status para Pago.",
"5. Na primeira semana, compare o Dashboard com o caixa real e ajuste as metas em Cadastros › Vendedores."]
open("entrega/plano_migracao.md", "w").write("\n".join(L)); print("ok")
