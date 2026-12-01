# Plano de migração — controle_vendas_2026.xlsx → Painel Comercial v1.0

## 1. Mapa de-para de colunas

| Origem (11 abas mensais) | Destino `tb_Vendas` | Transformação |
|---|---|---|
| — | `ID` | Sequencial 1…N por data (novo) |
| `Data` (A) | `Data` | Texto `dd/mm/aaaa` e `d/m` convertidos em data; ano 2062 corrigido para 2026 pelo mês da aba |
| `Cliente` (B) | `Cliente` | De-para de grafias (seção 2) e lista do cadastro `tb_Clientes` |
| `Vendedor` (C) | `Vendedor` | De-para de grafias (seção 2) |
| `Produto` (D) | `Produto` | Sem alteração; validado contra `tb_Produtos` (aba `Preços` antiga) |
| `Qtd` (E) | `Qtd` | — |
| `Valor Unit` (F) | `Preço Unit` | Texto `"R$ 1.234,56"` convertido em número |
| `Total` (G) | `Total` (calculado) | Passa a ser sempre Qtd × Preço; totais digitados à mão que divergiam estão na seção 3 |
| `Pago?` (H) + **cor verde** (Jan–Mar) | `Status` | Verde ou `OK` → `Pago`; vazio ou `pendente` → `A receber` |
| Aba `Preços` | `tb_Produtos` | Preço de tabela e custo, que passam a alimentar Desconto e Margem |
| Aba `Resumo` | Dashboard | Substituída por fórmulas sobre a tabela única; comissão vira parâmetro por vendedor |

## 2. De-para de nomes (validar com o cliente)

**Vendedores** (⚠️ = abreviação: confirmar que é a mesma pessoa)

| Grafia na planilha antiga | Nome padronizado | Linhas |
|---|---|---|
| `J. Silva` | João Silva ⚠️ | 32 |
| `JOÃO SILVA` | João Silva | 42 |
| `MARINA COSTA` | Marina Costa | 35 |
| `Marina` | Marina Costa ⚠️ | 26 |
| `Pedro A.` | Pedro Alves ⚠️ | 27 |
| `joao silva ` | João Silva | 53 |
| `marina costa` | Marina Costa | 31 |
| `pedro alves` | Pedro Alves | 33 |

**Clientes:** 52 variações (maiúsculas, espaços, falta de acento) unificadas.

| Grafia na planilha antiga | Nome padronizado | Linhas |
|---|---|---|
| `ADEGA VINHEDO` | Adega Vinhedo | 1 |
| `BAR DO ZÉ` | Bar do Zé | 3 |
| `BAR LUA CHEIA` | Bar Lua Cheia | 2 |
| `BUFFET FESTA FELIZ` | Buffet Festa Feliz | 2 |
| `Bar Esquina 22 ` | Bar Esquina 22 | 1 |
| `Bar Lua Cheia ` | Bar Lua Cheia | 3 |
| `Bar do Ze` | Bar do Zé | 2 |
| `Boteco Central ` | Boteco Central | 1 |
| `Buffet Festa Feliz ` | Buffet Festa Feliz | 3 |
| `CAFÉ AROMA` | Café Aroma | 5 |
| `CANTINA DA NONA` | Cantina da Nona | 5 |
| `CHOPERIA ALEMÃ` | Choperia Alemã | 1 |
| `CLUBE ATLÉTICO` | Clube Atlético | 3 |
| `Cafe Aroma` | Café Aroma | 2 |
| `Café Aroma ` | Café Aroma | 2 |
| `Cantina da Nona ` | Cantina da Nona | 1 |
| `Choperia Alema` | Choperia Alemã | 1 |
| `Choperia Alemã ` | Choperia Alemã | 2 |
| `Conveniência Posto Sol ` | Conveniência Posto Sol | 1 |
| `HAMBURGUERIA BRASA` | Hamburgueria Brasa | 2 |
| `HOTEL MIRANTE` | Hotel Mirante | 2 |
| `Hamburgueria Brasa ` | Hamburgueria Brasa | 1 |
| `Hotel Mirante ` | Hotel Mirante | 1 |
| `LANCHONETE UNIVERSITÁRIA` | Lanchonete Universitária | 1 |
| `MERCADINHO SÃO JORGE` | Mercadinho São Jorge | 3 |
| `Mercadinho Sao Jorge` | Mercadinho São Jorge | 3 |
| `PADARIA TRIGO DE OURO` | Padaria Trigo de Ouro | 1 |
| `PIZZARIA BELLA NAPOLI` | Pizzaria Bella Napoli | 2 |
| `PUB IRISH ROSE` | Pub Irish Rose | 2 |
| `Pizzaria Bella Napoli ` | Pizzaria Bella Napoli | 3 |
| `Pub Irish Rose ` | Pub Irish Rose | 5 |
| `Quiosque Praia Norte ` | Quiosque Praia Norte | 4 |
| `RESTAURANTE OLIVA` | Restaurante Oliva | 1 |
| `RESTAURANTE SABOR & ARTE` | Restaurante Sabor & Arte | 1 |
| `Restaurante Oliva ` | Restaurante Oliva | 1 |
| `Restaurante Sabor & Arte ` | Restaurante Sabor & Arte | 4 |
| `SUSHI KENZO` | Sushi Kenzo | 1 |
| `Sushi Kenzo ` | Sushi Kenzo | 1 |
| `bar do zé` | Bar do Zé | 3 |
| `bar esquina 22` | Bar Esquina 22 | 1 |
| `café aroma` | Café Aroma | 1 |
| `cantina da nona` | Cantina da Nona | 4 |
| `empório gourmet` | Empório Gourmet | 1 |
| `hamburgueria brasa` | Hamburgueria Brasa | 1 |
| `hotel mirante` | Hotel Mirante | 6 |
| `mercadinho são jorge` | Mercadinho São Jorge | 4 |
| `padaria trigo de ouro` | Padaria Trigo de Ouro | 1 |
| `pizzaria bella napoli` | Pizzaria Bella Napoli | 3 |
| `pub irish rose` | Pub Irish Rose | 2 |
| `quiosque praia norte` | Quiosque Praia Norte | 3 |
| `restaurante oliva` | Restaurante Oliva | 1 |
| `sushi kenzo` | Sushi Kenzo | 6 |

## 3. Registros ajustados (nada foi apagado em silêncio)

**3.1 Duplicatas removidas (16)**: linhas idênticas e consecutivas à anterior.

| Aba!Linha | Data | Cliente | Produto | Qtd | Total |
|---|---|---|---|---|---|
| Jan!20 | 04/01/2026 | Sushi Kenzo | Água com Gás 500ml fd12 | 3 | R$ 62,70 |
| Jan!36 | 08/01/2026 | Boteco Central | Chopp Pilsen Barril 30L | 1 | R$ 407,40 |
| Fev!7 | 02/02/2026 | Pub Irish Rose | Energético 250ml fd6 | 2 | R$ 75,80 |
| Mar!93 | 22/03/2026 | Buffet Festa Feliz | Chopp Pilsen Barril 30L | 1 | R$ 407,40 |
| Mar!98 | 22/03/2026 | Buffet Festa Feliz | Água Mineral 500ml fd12 | 4 | R$ 74,00 |
| Abr!35 | 07/04/2026 | Bar Esquina 22 | Gelo Filtrado 5kg | 6 | R$ 55,26 |
| Mai!95 | 16/05/2026 | Mercadinho São Jorge | Refrigerante Cola 2L fd6 | 1 | R$ 50,22 |
| Ago!32 | 05/08/2026 | Mercadinho São Jorge | Água Mineral 500ml fd12 | 1 | R$ 18,50 |
| Ago!57 | 09/08/2026 | Lanchonete Universitária | Gelo Filtrado 5kg | 6 | R$ 56,40 |
| Ago!95 | 15/08/2026 | Hamburgueria Brasa | Cerveja IPA Long Neck cx24 | 3 | R$ 567,00 |
| Set!42 | 06/09/2026 | Bar Lua Cheia | Refrigerante Cola 2L fd6 | 3 | R$ 153,90 |
| Set!90 | 17/09/2026 | Hotel Mirante | Água com Gás 500ml fd12 | 6 | R$ 125,40 |
| Out!132 | 20/10/2026 | Lanchonete Ponto Certo | Chopp Pilsen Barril 30L | 2 | R$ 840,00 |
| Out!159 | 25/10/2026 | Bar do Zé | Chopp Pilsen Barril 30L | 1 | R$ 420,00 |
| Out!180 | 27/10/2026 | Café Aroma | Gelo Filtrado 5kg | 4 | R$ 39,60 |
| Nov!35 | 06/11/2026 | Adega Vinhedo | Água Mineral 500ml fd12 | 6 | R$ 107,70 |

**3.2 Totais digitados à mão que não batiam com Qtd × Preço (14)**: o sistema novo usa Qtd × Preço. **Confirmar com o cliente qual valor foi realmente cobrado.**

| Aba!Linha | Qtd | Preço | Total digitado | Total novo | Diferença |
|---|---|---|---|---|---|
| Fev!G81 | 1 | R$ 48,00 | R$ 4,80 | R$ 48,00 | R$ 43,20 |
| Mar!G106 | 1 | R$ 9,40 | R$ 10,34 | R$ 9,40 | R$ -0,94 |
| Mai!G29 | 2 | R$ 390,60 | R$ 78,12 | R$ 781,20 | R$ 703,08 |
| Mai!G57 | 3 | R$ 48,00 | R$ 14,40 | R$ 144,00 | R$ 129,60 |
| Mai!G148 | 8 | R$ 51,30 | R$ 451,44 | R$ 410,40 | R$ -41,04 |
| Jul!G19 | 6 | R$ 54,00 | R$ 356,40 | R$ 324,00 | R$ -32,40 |
| Jul!G23 | 2 | R$ 72,00 | R$ 1.440,00 | R$ 144,00 | R$ -1.296,00 |
| Ago!G125 | 1 | R$ 189,00 | R$ 1.890,00 | R$ 189,00 | R$ -1.701,00 |
| Ago!G155 | 1 | R$ 9,60 | R$ 10,56 | R$ 9,60 | R$ -0,96 |
| Set!G73 | 1 | R$ 66,96 | R$ 6,70 | R$ 66,96 | R$ 60,26 |
| Out!G32 | 5 | R$ 21,34 | R$ 1.067,00 | R$ 106,70 | R$ -960,30 |
| Nov!G102 | 5 | R$ 39,90 | R$ 219,45 | R$ 199,50 | R$ -19,95 |
| Nov!G166 | 2 | R$ 69,84 | R$ 1.396,80 | R$ 139,68 | R$ -1.257,12 |
| Nov!G168 | 1 | R$ 48,00 | R$ 52,80 | R$ 48,00 | R$ -4,80 |

**3.3 Datas corrigidas (110)**: 76 em texto, 30 sem ano, 4 com ano 2062. Lista completa no script de auditoria.

## 4. Conciliação por mês

Fórmula de fechamento: **soma legado − duplicatas + ajuste dos totais digitados = soma nova**. A mesma tabela fica viva na aba oculta `_QA`.

| Mês | Linhas legado | Duplicatas | Linhas novas | Soma legado (linhas reais) | `Resumo` antigo dizia | − Duplicatas | + Ajuste totais | Soma nova | Fecha? |
|---|---|---|---|---|---|---|---|---|---|
| Jan/26 | 118 | 2 | 116 | R$ 27.583,02 | #VALUE! | R$ 470,10 | R$ 0,00 | R$ 27.112,92 | ✅ |
| Fev/26 | 127 | 1 | 126 | R$ 29.117,36 | #VALUE! | R$ 75,80 | R$ 43,20 | R$ 29.084,76 | ✅ |
| Mar/26 | 120 | 2 | 118 | R$ 32.149,87 | #VALUE! | R$ 481,40 | R$ -0,94 | R$ 31.667,53 | ✅ |
| Abr/26 | 136 | 1 | 135 | R$ 37.587,42 | #VALUE! | R$ 55,26 | R$ 0,00 | R$ 37.532,16 | ✅ |
| Mai/26 | 151 | 1 | 150 | R$ 34.847,04 | R$ 32.929,29 | R$ 50,22 | R$ 791,64 | R$ 35.588,46 | ✅ |
| Jun/26 | 145 | 0 | 145 | R$ 36.502,56 | R$ 36.502,56 | R$ 0,00 | R$ 0,00 | R$ 36.502,56 | ✅ |
| Jul/26 | 145 | 0 | 145 | R$ 41.319,08 | R$ 41.319,08 | R$ 0,00 | R$ -1.328,40 | R$ 39.990,68 | ✅ |
| Ago/26 | 170 | 3 | 167 | R$ 44.145,45 | R$ 39.893,21 | R$ 641,90 | R$ -1.701,96 | R$ 41.801,59 | ✅ |
| Set/26 | 162 | 2 | 160 | R$ 51.976,30 | R$ 47.300,30 | R$ 279,30 | R$ 60,26 | R$ 51.757,26 | ✅ |
| Out/26 | 183 | 3 | 180 | R$ 48.443,39 | R$ 39.458,90 | R$ 1.299,60 | R$ -960,30 | R$ 46.183,49 | ✅ |
| Nov/26 | 168 | 1 | 167 | R$ 47.963,04 | R$ 42.740,83 | R$ 107,70 | R$ -1.281,87 | R$ 46.573,47 | ✅ |
| **Total** | **1625** | **16** | **1609** | **R$ 431.634,53** | erro | **R$ 3.461,28** | **R$ -4.378,37** | **R$ 423.794,88** | ✅ |

## 5. Lançamentos feitos depois da exportação (delta)

1. **Data de corte:** 28/11/2026, a última venda presente no arquivo recebido.
2. Até a virada, o cliente continua lançando na planilha antiga. No dia da virada, filtre na aba `Nov` (e na `Dez`, se tiver sido criada) as linhas com data **posterior a 28/11/2026**.
3. Cole essas linhas na aba **Vendas**, na primeira linha vazia abaixo da tabela, usando o próximo ID. As listas e validações vão recusar grafias fora do cadastro, então o de-para da seção 2 acontece no próprio lançamento.
4. Chave contra duplicidade: **Data + Cliente + Produto + Qtd + Preço**. Antes de colar, confira que a combinação ainda não existe.

## 6. Roteiro de virada

1. Valide com o cliente o de-para de vendedores (seção 2, itens ⚠️) e os totais divergentes (seção 3.2).
2. Coloque a planilha antiga como somente leitura e renomeie para `controle_vendas_2026_ARQUIVO_aaaa-mm-dd.xlsx`.
3. Migre o delta (seção 5) e confira o selo **● Dados íntegros** no Dashboard.
4. Treine quem lança (10 min): primeira linha vazia, listas, próximo ID, troca do status para Pago.
5. Na primeira semana, compare o Dashboard com o caixa real e ajuste as metas em Cadastros › Vendedores.