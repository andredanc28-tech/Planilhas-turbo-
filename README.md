# Planilhas Turbo — Skill do Claude

Skill que transforma a planilha legada de um cliente em um sistema gerencial com cara de WebApp executivo, no **Google Sheets** (Apps Script) ou no **Microsoft Excel** (.xlsx).

## 1. Metadados

| Campo | Valor |
|---|---|
| **Nome** | `planilhas-turbo-webapp` |
| **Arquivo** | [`planilhas-turbo-webapp/SKILL.md`](planilhas-turbo-webapp/SKILL.md) |
| **Gatilho** | Usuário anexa uma planilha de cliente (.xlsx, .xls, .csv, export do Sheets) e pede para refazer, modernizar, turbinar, transformar em dashboard/sistema/painel/app ou migrar a planilha antiga. |
| **Requisito** | Execução de código habilitada no Claude (para ler o anexo e gerar o .xlsx). |

**Como funciona (6 fases):**
1. **Leitura forense:** lê todas as abas, fórmulas × valores em cache, tipos, sujeiras e antipadrões.
2. **Laudo:** diagnóstico quantificado por severidade (🔴 crítico → 🟢 oportunidade).
3. **Blueprint adaptativo:** camadas fixas (entrada, cadastros, cálculo, apresentação, governança) com conteúdo decidido caso a caso; 4 a 6 KPIs ligados a perguntas de negócio. Pausa para aprovação (exceto em "modo direto").
4. **Construção:** Sheets → `Codigo.gs` + `Sidebar.html` + `migracao.xlsx`; Excel → `.xlsx` pronto (+ `.bas`/Office Script quando necessário).
5. **Migração:** de-para, registros excluídos com motivo, conciliação por período, delta pós-corte e roteiro de virada.
6. **Entrega:** resumo executivo, instalação para leigo, testes de aceitação, limitações e roadmap para a manutenção mensal.

## Exemplo completo

Veja [`exemplo/`](exemplo/README.md): a planilha legada fictícia, o laudo, o `.xlsx` turbinado, o plano de migração e as imagens das abas.

## 2. Instalação

Compacte a pasta `planilhas-turbo-webapp/` em `.zip` (a pasta precisa estar na raiz do zip) e faça o upload em **Configurações › Capacidades › Skills** no claude.ai.

```bash
zip -r planilhas-turbo-webapp.zip planilhas-turbo-webapp
```

## 3. Exemplos de comando de acionamento

**Completo (recomendado):**
> 📎 *controle_vendas_cliente.xlsx*
> Turbina essa planilha do meu cliente. Plataforma: **Excel 365**. Nicho: distribuidora de bebidas, 3 vendedores, lançam ~200 pedidos/mês. Cores da marca: #0B3D2E e #F2B705. Nome do sistema: "Painel Comercial Gelato".

**Google Sheets com formulário:**
> 📎 *financeiro_clinica.csv*
> Transforma em sistema no **Google Sheets**. É uma clínica odontológica; a recepcionista lança pelo celular, então quero formulário lateral. Marca: #6C4AB6.

**Modo direto (sem pausa para aprovação):**
> 📎 *estoque_2025.xls*
> **Modo direto.** Excel 2019, cores neutras. Monta tudo e me entrega o arquivo e o plano de migração.

## 4. Limitações que você precisa vender corretamente ao cliente

- **Sheets não é "1 clique":** exige colar o código, executar `instalar` e autorizar (aparece o aviso "app não verificado"). Para escalar, mantenha uma planilha-mestre instalada e envie um link `/copy`.
- **Excel:** segmentação de dados (slicers) e tabelas dinâmicas não são geradas por biblioteca Python. A skill usa filtros por lista suspensa no dashboard e oferece VBA/Office Script/passo manual para os slicers.
- **Formulário no Excel** só via VBA UserForm (desktop Windows, `.xlsm`), não roda na web nem no celular.
- **PROCX/FILTRO/LET** exigem Excel 365/2021. Para 2016/2019 a skill usa fórmulas compatíveis — informe a versão.
