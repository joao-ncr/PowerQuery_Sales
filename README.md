# Dashboard de Lucro — Superstore Sales
### Capacitação Asimov Jr · Ciência de Dados · Semana 9 — Excel Avançado (Power Query)

Mini-projeto analítico construído em cima da base pública **Superstore Sales**, com tratamento de dados via **Power Query**, indicadores calculados por medidas, tabela dinâmica estruturada e um dashboard executivo de uma página.

---

## 1. Sumário

- [Objetivo](#2-objetivo)
- [Estrutura do repositório](#3-estrutura-do-repositório)
- [Fonte de dados](#4-fonte-de-dados)
- [Ferramentas utilizadas](#5-ferramentas-utilizadas)
- [Pipeline de tratamento (Power Query)](#6-pipeline-de-tratamento-power-query)
- [Estrutura do workbook](#7-estrutura-do-workbook)
- [Indicadores (medidas)](#8-indicadores-medidas)
- [Tabela dinâmica / Análise Dinâmica](#9-tabela-dinâmica--análise-dinâmica)
- [Dashboard](#10-dashboard)
- [Instruções de instalação](#11-instruções-de-instalação)
- [Como abrir e usar o arquivo](#12-como-abrir-e-usar-o-arquivo)
- [Como reproduzir do zero](#13-como-reproduzir-do-zero)
- [Problemas conhecidos e correções aplicadas](#14-problemas-conhecidos-e-correções-aplicadas)
- [Créditos](#15-créditos)

---

## 2. Objetivo

Atender à atividade da **Semana 9** da capacitação (anexo `Semana_9_docx.pdf`), que pede um mini-projeto contendo:

1. Importação e tratamento da base no Power Query
2. Construção de indicadores com medidas
3. Tabela dinâmica estruturada
4. Mini dashboard analítico

O tema escolhido foi **rentabilidade (lucro)** da base Superstore, respondendo a perguntas como: *quanto lucramos, a margem está saudável, quais categorias/regiões dão prejuízo, o desconto está destruindo a margem, e quanto perdemos com devoluções?*

---

## 3. Estrutura do repositório

```
├── Superstore_Sales.xls              # Base de dados bruta (fonte original, 3 abas)
├── Superstore_Analise_Lucro.xlsx     # Entrega final: workbook com Power Query + indicadores + dashboard
└── README.md                         # Este arquivo
```

---

## 4. Fonte de dados

Arquivo `Superstore_Sales.xls`, com três abas nativas que **não têm nenhum relacionamento pré-feito** — o relacionamento é construído no Power Query:

| Aba | Linhas | Colunas | Papel |
|---|---|---|---|
| `Orders` | 9.994 | 21 (Row ID, Order ID, datas, cliente, geografia, produto, Sales, Quantity, Discount, Profit...) | Fato principal — uma linha por item vendido |
| `Returns` | 296 | `Returned`, `Order ID` | Lista apenas dos pedidos que **tiveram devolução** (flag "Yes") |
| `People` | 4 | `Person`, `Region` | Gerente regional responsável por cada uma das 4 regiões (South, West, Central, East) |

Período coberto: **03/01/2014 a 30/12/2017**.

---

## 5. Ferramentas utilizadas

| Ferramenta | Para quê |
|---|---|
| **Excel — Power Query (Get & Transform)** | Importação, limpeza e junção das 3 abas da base bruta em uma única tabela analítica |
| **Excel — Tabelas nomeadas** | A base tratada vira uma Tabela do Excel (`Base`), permitindo fórmulas dinâmicas |
| **Excel — Fórmulas (SUMIFS, COUNTIF, COUNTA, SUMPRODUCT)** | Camada de indicadores/medidas (aba `Indicadores`) e da tabela dinâmica manual (aba `Analise_Dinamica`) |
| **Excel — Gráficos nativos** | Visualizações do dashboard (linha, colunas, barras) |
| **LibreOffice Calc (`soffice --headless`)** | Recalculo em lote e geração de PDF para QA visual do arquivo, fora do Excel |
| **Python (pandas, openpyxl)** | Validação cruzada dos números, conferência de fórmulas e ajustes estruturais no XML do workbook (compatibilidade entre versões do Excel) |

> Observação de transparência: nesta rodada de ajustes, o arquivo `.xlsx` entregue **não contém mais a conexão viva do Power Query** (ela foi "Fechar e Carregar" como tabela estática em algum momento do processo). Isso significa que a aba `Base_Tratada` reflete o **resultado** do Power Query, mas não é mais uma query editável dentro do arquivo atual. A seção 6 abaixo descreve exatamente os passos que reproduzem esse resultado, caso você queira reabrir a conexão de dados no Editor do Power Query para a entrega (recomendado, já que o enunciado pede explicitamente o uso do Power Query).

---

## 6. Pipeline de tratamento (Power Query)

Passo a passo replicável no **Editor do Power Query** (Dados → Obter Dados → De Arquivo → Pasta de Trabalho do Excel):

1. **Importar as 3 tabelas** (`Orders`, `Returns`, `People`) do arquivo `Superstore_Sales.xls` como consultas separadas.
2. **Consulta `Orders`**
   - Verificar/ajustar tipos de dados: `Order Date` e `Ship Date` → Data; `Sales`, `Discount`, `Profit` → Decimal; `Quantity` → Número Inteiro.
   - Remover linhas totalmente em branco, se houver.
3. **Mesclar consultas — Regional Manager**
   - `Orders` + `People`, junção por `Region` = `Region` (Left Outer Join).
   - Expandir apenas a coluna `Person`, renomeando para **`Regional Manager`**.
4. **Mesclar consultas — Returned**
   - Resultado do passo anterior + `Returns`, junção por `Order ID` = `Order ID` (Left Outer Join).
   - Expandir apenas a coluna `Returned`.
   - Substituir valores nulos (pedidos sem devolução) por `"No"` — mantendo `"Yes"` para os que casaram com a tabela `Returns`.
5. **Coluna calculada — Ano**
   - Coluna Personalizada: `Ano = Date.Year([Order Date])`.
6. **Reordenar/renomear colunas** para o layout final (ver seção 7).
7. **Fechar e Carregar** como Tabela em uma nova planilha chamada **`Base_Tratada`**, criando a Tabela do Excel `Base`.

Resultado: uma tabela única e "arrumada", pronta para alimentar fórmulas e tabela dinâmica, sem nenhum `PROCV`/`ÍNDICE+CORRESP` manual espalhado pela pasta de trabalho.

---

## 7. Estrutura do workbook

O arquivo `Superstore_Analise_Lucro.xlsx` tem 4 abas:

| Aba | Conteúdo |
|---|---|
| **Dashboard** | Página única com 4 KPIs + 4 gráficos (ver seção 10) |
| **Base_Tratada** | Saída do Power Query: tabela `Base` com 24 colunas, 9.994 linhas |
| **Indicadores** | Medidas agregadas (SUM/COUNTIF sobre a tabela `Base`) que alimentam os KPIs do Dashboard |
| **Analise_Dinamica** | Agregações por Categoria×Região, Ano, Segmento, Sub-Categoria e Faixa de Desconto — usadas como fonte dos 4 gráficos |

**Colunas da tabela `Base` (Base_Tratada), na ordem:**

`Row ID · Order ID · Order Date · Ship Date · Ship Mode · Customer ID · Customer Name · Segment · Country · City · State · Postal Code · Region · Regional Manager · Product ID · Category · Sub-Category · Product Name · Sales · Quantity · Discount · Profit · Returned · Ano`

---

## 8. Indicadores (medidas)

Aba `Indicadores` — todas as fórmulas referenciam a tabela `Base`:

| Indicador | Fórmula (lógica) | Valor obtido |
|---|---|---|
| Lucro Total | `SUM(Base[Profit])` | **286.397,02** |
| Vendas Totais | `SUM(Base[Sales])` | 2.297.200,86 |
| Margem de Lucro | `Lucro Total / Vendas Totais` | **12,5%** |
| Ticket Médio (por pedido) | `Lucro Total / nº de pedidos únicos` (via `SUMPRODUCT(1/COUNTIF(...))`) | 57,18 |
| % Itens com Prejuízo | `COUNTIF(Base[Profit], "<0") / COUNTA(Base[Profit])` | **18,7%** |
| Lucro Perdido em Devoluções | `SUMIFS(Base[Profit], Base[Returned], "Yes")` | **23.232,36** |

Esses 4 destacados em negrito são os que aparecem como cartões de KPI no Dashboard.

---

## 9. Tabela dinâmica / Análise Dinâmica

A aba `Analise_Dinamica` funciona como uma tabela dinâmica "manual" (construída com `SUMIFS`, para manter compatibilidade entre versões do Excel), com 5 recortes sobre a tabela `Base`:

1. **Lucro por Categoria × Região** — matriz Category (linha) × Region (coluna)
2. **Lucro por Ano** — 2014 a 2017
3. **Lucro por Segmento** — Consumer / Corporate / Home Office
4. **Lucro por Faixa de Desconto** — 0% · 1–20% · 21–40% · 41–60% · acima de 60%
5. **Lucro por Sub-Categoria** — 17 subcategorias, ordenadas do maior para o menor lucro

> Se preferir uma **Tabela Dinâmica nativa** do Excel (Inserir → Tabela Dinâmica) em vez das fórmulas `SUMIFS`, basta apontar a origem para a tabela `Base` — a estrutura de colunas já foi pensada para isso.

---

## 10. Dashboard

Uma única página (`Dashboard`), com:

**Cartões de KPI:** Lucro Total · Margem de Lucro · % Itens com Prejuízo · Lucro Perdido em Devoluções

**Gráficos:**

| Gráfico | Tipo | Fonte |
|---|---|---|
| Evolução do Lucro (2014–2017) | Linha | `Analise_Dinamica` — lucro por ano |
| Lucro por Categoria e Região | Colunas agrupadas | `Analise_Dinamica` — matriz categoria × região |
| Lucro por Faixa de Desconto | Colunas | `Analise_Dinamica` — faixas de desconto |
| Lucro por Sub-Categoria | Barras horizontais | `Analise_Dinamica` — sub-categorias ordenadas |

**Insight de texto** (fixo, redigido a partir dos números acima): o lucro cresce ano a ano, mas descontos acima de 40% destroem a margem; Tables, Bookcases e Supplies são as únicas subcategorias deficitárias no período.

---

## 11. Instruções de instalação

### Opção A — Excel 365 / Excel 2016 ou mais recente (recomendado)
Power Query já vem nativo, na guia **Dados → Obter Dados**. Não precisa instalar nada.

### Opção B — Excel 2013 ou Excel 2010
Power Query não vem por padrão; é um add-in gratuito da Microsoft:
1. Baixar o suplemento **"Microsoft Power Query for Excel"** no site oficial da Microsoft (pesquise por "Power Query add-in Excel 2010/2013 download" — a Microsoft disponibiliza versões x86/x64 conforme o bit do seu Office).
2. Instalar e reiniciar o Excel.
3. Uma nova guia **Power Query** aparece na faixa de opções.

### Opção C — LibreOffice Calc
O Calc **não tem um Editor de Power Query equivalente** (M language não é suportado nativamente). Ele abre e recalcula o arquivo normalmente (fórmulas e gráficos funcionam), mas para editar as consultas de importação/transformação é necessário Excel. Use o LibreOffice apenas para visualizar/conferir o resultado, não para reproduzir o pipeline da seção 6.

### Opção D — Ambiente de validação (Python, opcional)
Usado apenas para QA deste projeto, não é necessário para abrir o arquivo:
```bash
pip install pandas openpyxl xlrd --break-system-packages
```

---

## 12. Como abrir e usar o arquivo

1. Baixe `Superstore_Analise_Lucro.xlsx`.
2. Abra no Excel (se aparecer "Modo de Proteção", clique em **Habilitar Edição**).
3. A aba **Dashboard** já abre selecionada — todos os KPIs e gráficos são calculados automaticamente a partir da tabela `Base`.
4. Para conferir a lógica, vá em **Indicadores** e **Analise_Dinamica** e clique nas células para ver as fórmulas `SUMIFS`/`COUNTIF`.
5. Para reabrir o pipeline de importação no Editor do Power Query, vá em **Dados → Consultas e Conexões** (se a conexão não existir mais, siga a seção 6 para recriá-la a partir do `Superstore_Sales.xls`).

---

## 13. Como reproduzir do zero

1. Abra uma pasta de trabalho em branco no Excel.
2. `Dados → Obter Dados → De Arquivo → Pasta de Trabalho do Excel` → selecione `Superstore_Sales.xls`.
3. Marque as 3 tabelas (`Orders`, `Returns`, `People`) e clique em **Transformar Dados** (abre o Editor do Power Query).
4. Siga os passos da seção 6 (tipos de dados → mesclagem com People → mesclagem com Returns → coluna Ano).
5. **Fechar e Carregar** como tabela na aba `Base_Tratada`.
6. Crie a aba `Indicadores` com as fórmulas da seção 8.
7. Crie a aba `Analise_Dinamica` com os 5 recortes da seção 9 (ou uma Tabela Dinâmica nativa).
8. Monte o `Dashboard`: 4 cartões de KPI (linkados à aba Indicadores) + 4 gráficos (linkados à aba Analise_Dinamica).

---

## 14. Problemas conhecidos e correções aplicadas

Durante o desenvolvimento, alguns problemas de compatibilidade foram identificados e corrigidos nesta versão do arquivo:

- **Fórmulas com referência estruturada entre abas** (`Base[Profit]` etc.) foram convertidas para referências de intervalo padrão (`Base_Tratada!$V$2:$V$9995`), evitando que o lucro aparecesse como `0` em versões do Excel/LibreOffice com suporte parcial a referências estruturadas entre planilhas.
- **Cache de dados desatualizado** em um dos gráficos (Lucro por Faixa de Desconto) fazia o gráfico aparecer vazio até um recálculo manual — corrigido com recálculo completo do arquivo.
- **Rótulos do eixo de categoria sobrepondo barras negativas**: gráficos com valores negativos (Furniture-Central, faixas de desconto acima de 40%, subcategorias Tables/Bookcases/Supplies) tinham o eixo configurado para cruzar no zero, jogando os rótulos por trás das barras. Corrigido fixando os rótulos na posição inferior (`tickLblPos = low`).

---

## 15. Créditos

- Base de dados: **Sample Superstore** (dataset público amplamente usado para prática de BI/analytics).
- Projeto desenvolvido como entrega da **Semana 9 — Excel Avançado (Power Query)** da capacitação **Asimov Jr — Ciência de Dados**.
