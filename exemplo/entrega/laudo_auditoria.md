# Laudo de auditoria — controle_vendas_2026.xlsx

**Escopo lido:** 13 abas (`Resumo`, 11 abas mensais `Jan`…`Nov`, `Preços`), 1625 lançamentos, 31 linhas em branco no meio dos dados.

## 🔴 Crítico — números errados hoje

1. **O `Resumo` não mostra o faturamento de 4 meses e o total do ano.** O total de cada aba mensal é `=SUM(G4:G150)`. Em Jan, Fev, Mar, Abr a própria linha TOTAL cai dentro desse intervalo, o que cria **referência circular**: o Excel avisa e exibe 0, o LibreOffice exibe erro, e o erro se propaga para o `TOTAL` anual e para a comissão.
2. **109 vendas ficam fora da soma** em Mai (+5), Ago (+24), Set (+16), Out (+40), Nov (+24), porque os dados passam da linha 150. Isso deixa o faturamento **subestimado em R$ 25.052,69**, e a comissão de 3% é paga sobre esse valor menor.
3. **14 totais foram digitados à mão e não batem com qtd × preço** (diferença líquida de R$ -4.378,37). Exemplos: `Fev!G81`, `Mar!G106`, `Mai!G29`.
4. **16 lançamentos duplicados** (linhas idênticas e consecutivas, típico de copiar e colar), somando R$ 3.461,28.

## 🟠 Alto — retrabalho e risco operacional

5. **11 abas mensais com a mesma estrutura.** Comparar meses, ver o ano ou filtrar por vendedor exige copiar e colar. Em dezembro alguém precisa criar mais uma aba e lembrar de ligá-la ao `Resumo`.
6. **Status de pagamento por cor em Jan–Mar** (preenchimento verde) e por texto em Abr–Nov (`OK`, `pendente`, vazio). Nenhuma fórmula consegue ler a cor, então não existe controle de contas a receber.
7. **95 preços digitados como texto** (`"R$ 1.234,56"`). A fórmula de total quebrava nessas linhas, por isso o total foi digitado à mão.
8. **110 datas com problema:** 76 em texto, 30 sem ano (`15/3`) e 4 com ano 2062. Para o Excel, nenhuma delas é uma data filtrável.

## 🟡 Médio — inconsistências

9. **Vendedor com 11 grafias para 3 pessoas** (ex.: `J. Silva`, `joao silva `, `Pedro A.`). Qualquer filtro ou comissão por vendedor sai errado.
10. **52 variações de nome de cliente** (maiúsculas, espaços, falta de acento) para 25 clientes reais.
11. **Comissão de 3% fixa dentro da fórmula** (`=B4*0.03`). Para mudar a regra é preciso editar 11 células.

## 🟢 Oportunidades que o cliente não pediu

12. **Margem de contribuição:** a aba `Preços` já tem o custo dos produtos e nunca foi usada. A margem de 2026 é **29,9%**. O produto de menor margem é *Refrigerante Cola 2L fd6* (25,0%) e o de maior é *Gelo Filtrado 5kg* (57,5%).
13. **Contas a receber:** R$ 87.934,30 em aberto, sendo R$ 31.354,41 de vendas com mais de 60 dias (até setembro). Hoje isso fica invisível.
14. **Concentração:** os 5 maiores clientes somam 35,4% do faturamento.
15. **Descontos sem regra:** 50,4% das vendas saíram abaixo da tabela (desconto médio de 2,5%, até 7,0%). Entre vendedores a diferença é pequena (João Silva 2,5%, Marina Costa 2,4%, Pedro Alves 2,4%), mas não existe alçada formal. O novo sistema passa a mostrar o desconto de cada venda.

## Resumo executivo

> A planilha atual **não informa corretamente quanto a empresa faturou**: o total anual dá erro, 4 meses estão quebrados e outros 5 meses ignoram vendas. Depois da correção, o faturamento real de Jan–Nov/2026 é **R$ 423.794,88**, com margem de 29,9% e R$ 87.934,30 a receber, que hoje não aparecem em lugar nenhum.
