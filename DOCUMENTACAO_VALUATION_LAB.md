# Documento de Apoio — Valuation Lab

**Relatório técnico e funcional completo da aplicação**  
*Versão de referência para elaboração do relatório escrito (NotebookLM e outros materiais)*

---

## 1. Identificação do projeto

| Campo | Detalhe |
|--------|---------|
| **Nome** | Valuation Lab |
| **Tipo** | Aplicação web interativa de avaliação de equities |
| **Ficheiro principal** | `app.py` (monolito ~4 200 linhas) |
| **Framework UI** | Streamlit |
| **Linguagem** | Python 3 |
| **Bibliotecas principais** | `streamlit`, `yfinance`, `pandas`, `requests`, `openpyxl` |
| **Público-alvo** | Estudantes e analistas que precisam de estruturar uma avaliação fundamentalista de ações cotadas (principalmente mercado americano) |
| **Objetivo central** | Estimar o **valor intrínseco por ação** via **DCF sobre FCFF**, com valor terminal por **Gordon Growth** ou **Terminal Value (EV/EBITDA)** |
| **Objetivo secundário** | Automatizar recolha, organização e exportação de dados/indicadores que normalmente exigem trabalho manual disperso em várias fontes |

---

## 2. Conceito e motivação (para o relatório escrito)

A aplicação funciona como **ponto de partida (Arché)** de uma análise financeira: em vez de o analista copiar manualmente demonstrações, parâmetros de mercado e múltiplos de vários sites, a ferramenta:

1. **Recolhe** dados via APIs públicas (Yahoo Finance, Damodaran).
2. **Organiza** histórico, pressupostos e projeções num fluxo guiado.
3. **Calcula** WACC, FCFF, DCF e cenários de sensibilidade.
4. **Complementa** com contexto macro, pares, analistas, técnica e opções.
5. **Exporta** um workbook Excel com fórmulas interligadas.

A avaliação não se limita ao DCF: inclui **análise relativa (múltiplos)**, **sentimento de mercado (opções, técnica)** e **consenso de analistas**, num único painel.

---

## 3. Arquitetura e fluxo da aplicação

### 3.1 Estados da interface

A app tem **três modos de ecrã**:

1. **Ecrã inicial (Welcome)** — landing page com botão «Iniciar avaliação».
2. **Assistente (Wizard)** — 4 passos guiados antes do painel completo.
3. **Painel de análise** — 12 abas após conclusão do wizard.

### 3.2 Assistente (Wizard) — 4 passos

| Passo | Título | Conteúdo |
|-------|--------|----------|
| 1 | Empresa | Introdução do **ticker** e **número de anos** de histórico (1–4) |
| 2 | Histórico | Carregamento e visualização das demonstrações financeiras |
| 3 | Parâmetros | WACC, CAPM, valor terminal — autofill + edição |
| 4 | Projeção | Pressupostos forward e tabela FCFF projetada |

Após o passo 4, o botão **«Abrir painel de análise →»** activa o modo completo.

**Barra lateral** (só no painel completo):

- Período de análise (anos, máx. 4)
- Data de actualização
- Botão «Nova avaliação» (limpa sessão e cache)

### 3.3 Painel de análise — 12 abas (ordem)

1. Cenário Macro
2. Histórico
3. Parâmetros
4. Pressupostos e Projeção
5. DCF
6. Concorrência
7. Sensibilidade
8. Múltiplos
9. Insights de Analistas
10. Indicadores Técnicos
11. Opções
12. Exportar

---

## 4. Fontes de dados

### 4.1 Yahoo Finance (`yfinance`)

| Uso | Dados |
|-----|--------|
| Demonstrações anuais | Income statement, balance sheet, cash flow |
| Perfil empresa | Sector, industry, descrição, empregados, bolsa |
| Mercado | Market cap, beta, P/E, EV/EBITDA, preço actual |
| Preços históricos | OHLCV para indicadores técnicos |
| Pares | Peers da mesma indústria |
| Analistas | Recomendações, upgrades/downgrades, price targets |
| Notícias | Headlines com link |
| Opções | Cadeias calls/puts por expiração |
| Macro | ^TNX (Treasury 10Y), índices, ETFs sectoriais, VIX, DXY |

### 4.2 Damodaran (NYU Stern)

| Dado | Método |
|------|--------|
| **ERP (Equity Risk Premium)** | Ficheiro Excel mensal `ERPbymonth.xlsx` (primário) |
| Fallback | Scraping da homepage damodaran.com |

### 4.3 Cálculos derivados (não directos da API)

| Parâmetro | Fórmula / origem |
|-----------|------------------|
| Tax rate | Tax Provision ÷ Pretax Income |
| kD (pre-tax) | Interest Expense ÷ Total Debt |
| Margem EBIT / crescimento receita | Histórico Yahoo |
| WACC | CAPM + estrutura de capital |
| FCFF | NOPAT + D&A − CapEx − ΔNWC |
| P/E, P/B alvo | Market cap ÷ métricas do histórico |

### 4.4 Metadados de proveniência

Cada parâmetro guarda metadados: **valor, tipo** (auto / manual / sugestão / pendente), **fonte**, **URL**, **data de referência**, **nota**. A UI mostra badges e links clicáveis para a fonte original.

---

## 5. Limitações técnicas importantes

| Limitação | Impacto |
|-----------|---------|
| **Máximo 4 anos fiscais** | Yahoo Finance gratuito só fornece ~4 anos de demonstrações anuais (`ANOS_ANALISE_MAX = 4`) |
| **Acções americanas** | Optimizado para tickers US; outros mercados podem falhar |
| **Dados Yahoo em tempo quasi-real** | Market cap, múltiplos e opções reflectem o momento da consulta |
| **ERP Damodaran** | Actualização mensal; depende de conectividade |
| **Opções** | Nem todos os tickers têm opções listadas |
| **Ficheiro único** | Toda a lógica está em `app.py` — fácil de demonstrar, menos modular |

---

## 6. Histórico financeiro

### 6.1 Rubricas recolhidas (português)

**Demonstração de resultados:** Receita, Custo das Vendas, Resultado Bruto, Gastos Operacionais, EBIT, Resultado Líquido, EBITDA

**Balanço:** Caixa, Ativo Corrente, Ativos Fixos, Ativo Total, Passivo Corrente, Dívida Total, Passivo Total, Capital Próprio

**Fluxo de caixa:** CFO, CapEx, Free Cash Flow

### 6.2 Processamento

- Anos fiscais extraídos e deduplicados.
- Tabela pivot: rubricas × anos.
- Filtro «últimos N anos» (N ≤ 4).
- Valores apresentados em **USD milhões** na UI.

### 6.3 Aba Histórico

- Tabela formatada das demonstrações.
- Links para financials, balance sheet e cash flow no Yahoo Finance.

---

## 7. Parâmetros de avaliação (aba Parâmetros)

Organizados em **4 secções**:

### 7.1 Custo do Capital Próprio (CAPM)

| Parâmetro | Descrição | Fonte típica |
|-----------|-----------|--------------|
| **rf %** | Taxa sem risco | ^TNX (Treasury EUA 10 anos) |
| **ERP %** | Prémio de risco acionista | Damodaran (implied ERP) |
| **Beta** | Sensibilidade ao mercado (5Y mensal) | Yahoo Finance |

**Fórmula:** `kE = rf + β × ERP`

### 7.2 Custo da Dívida

| Parâmetro | Descrição |
|-----------|-----------|
| **kD pre-tax %** | Juros ÷ dívida total |
| **Tax rate %** | Taxa efectiva de imposto |

**Fórmula:** `kD after-tax = kD × (1 − tax rate)`

### 7.3 Estrutura de Capital

| Parâmetro | Descrição |
|-----------|-----------|
| **Market cap (USD m)** | Capitalização bolsista |
| **Debt (USD m)** | Dívida total |

**Pesos:**

- `wE = Market Cap / (Market Cap + Debt)`
- `wD = Debt / (Market Cap + Debt)`

### 7.4 Valor Terminal e Acções

| Parâmetro | Descrição |
|-----------|-----------|
| **EV/EBITDA terminal** | Múltiplo de saída (default: EV/EBITDA corrente Yahoo) |
| **g perpétuo %** | Taxa de crescimento perpétuo / inflação (default 2,5%) |
| **Acções diluídas (m)** | Número de acções |
| **Caixa (USD m)** | Caixa + equivalentes |

### 7.5 WACC (resultado calculado)

**Fórmula:** `WACC = wE × kE + wD × kD after-tax`

A UI mostra em tempo real: kE, kD after-tax, WACC, wE, wD, capital total.

---

## 8. Projeção FCFF (5 anos)

### 8.1 Horizonte

- **5 anos explícitos** (`ANOS_PROJECAO = 5`).
- Anos rotulados FY{ano}E (ex.: FY2025E … FY2029E).

### 8.2 Grelha de pressupostos (editável por ano)

| Linha | Significado |
|-------|-------------|
| Crescimento receita % | Taxa de crescimento da receita |
| Margem EBIT % | EBIT ÷ receita |
| D&A % receita | Depreciação e amortização |
| CapEx % receita | Investimento em capital |
| NWC % receita | Fundo de maneio (activo corrente − passivo corrente) sobre receita |
| Taxa de imposto % | Imposto sobre EBIT |

**Semeadura inicial:** derivada do histórico (último ano fiscal) e autofill (crescimento receita, margem, tax rate).

**Botão «Repor do histórico»** restaura defaults.

### 8.3 Rácios de referência (expander)

Mostra D&A/Receita, CapEx/Receita, NWC/Receita, Margem EBIT do ano-base.

### 8.4 Motor de projeção — fórmulas

Para cada ano *t*:

```
Receita_t = Receita_{t-1} × (1 + g_receita)
EBIT_t = Receita_t × margem_EBIT
D&A_t = Receita_t × (D&A %)
EBITDA_t = EBIT_t + D&A_t
NOPAT_t = EBIT_t × (1 − taxa_imposto)
CapEx_t = Receita_t × CapEx %
NWC_t = Receita_t × NWC %
ΔNWC_t = NWC_t − NWC_{t-1}
FCFF_t = NOPAT_t + D&A_t − CapEx_t − ΔNWC_t
Fator desconto_t = 1 / (1 + WACC)^t
VP(FCFF_t) = FCFF_t × Fator desconto_t
```

**Nota metodológica:** o NWC do primeiro ano de projeção é reexpresso ao pressuposto do ano 1 para o ΔNWC ser consistente.

### 8.5 Saída da projeção

Tabela com: Receita, EBIT, D&A, EBITDA, NOPAT, CapEx, ΔNWC, FCFF, factor de desconto, FCFF descontado — tudo em USD m.

---

## 9. DCF — Discounted Cash Flow (aba DCF)

### 9.1 Método de fluxo

- Desconta **FCFF** (Free Cash Flow to the Firm), não FCFE.
- Avalia o **Enterprise Value**, depois converte em **Equity Value**.

### 9.2 Escolha do valor terminal (radio button)

**Opção A — Perpetuidade (Gordon Growth)**

```
TV = FCFF_5 × (1 + g) / (WACC − g)
```

Condição: WACC > g. Alerta se spread WACC − g < 1,5 p.p.

**Opção B — Terminal Value (EV/EBITDA)**

```
TV = EBITDA_5 × múltiplo_EV/EBITDA
```

### 9.3 Ponte de avaliação

```
PV(FCFF explícito) = Σ VP(FCFF_t)  para t = 1…5
PV(TV) = TV / (1 + WACC)^5
EV = PV(FCFF) + PV(TV)
Dívida líquida = Dívida − Caixa
Equity Value = EV − Dívida líquida
Preço-alvo = Equity Value / Acções diluídas
Preço actual (implícito) = Market cap / Acções
Upside = Preço-alvo / Preço actual − 1
```

### 9.4 Métricas apresentadas

- Preço-alvo, preço actual, upside/downside
- VP FCFF, VP valor terminal, EV, dívida líquida, equity value
- Peso do valor terminal no EV (%)
- Mensagem automática: subavaliada / sobreavaliada
- Tabela de projeção completa

---

## 10. Análise de sensibilidade (aba Sensibilidade)

Três matrizes 5×5 de **preço por acção**, com:

- **Preço actual** ao lado de cada tabela
- Células **verdes** se preço > mercado (subavaliação)
- Células **vermelhas** se preço < mercado
- **Célula central** (caso base) destacada

### 10.1 Tabela 1 — Terminal Value × WACC

- **Linhas:** múltiplo EV/EBITDA (base ± 4, ± 2, 0, +2, +4)
- **Colunas:** WACC (base ± 2%, ± 1%, 0)
- **VT:** EBITDA₅ × múltiplo

### 10.2 Tabela 2 — Perpetuidade (Gordon) × WACC

- **Linhas:** g perpétuo (base ± 1%, ± 0,5%, 0)
- **Colunas:** WACC (base ± 2%, ± 1%, 0)
- **VT:** FCFF₅ × (1+g) / (WACC − g)

### 10.3 Tabela 3 — Inflação (g) × Taxa de juro (rf)

- **Linhas:** g / inflação (base ± 1%, ± 0,5%, 0)
- **Colunas:** rf (base ± 1%, ± 0,5%, 0)
- **WACC recalculado:** rf varia → kE = rf + β×ERP → WACC
- **Método:** Terminal Value com EBITDA ajustado: `VT = EBITDA₅ × (1 + g) × múltiplo EV/EBITDA`

---

## 11. Concorrência (aba Concorrência)

### 11.1 Identificação automática de rivais

- Yahoo Finance: peers da mesma indústria com **peso na indústria**.
- Fallback manual: lista editável de tickers (default sector consumer goods: UL, KMB, CL, CHD).

### 11.2 Tabela de comparáveis

Empresa-alvo + pares + **linha mediana**.

**Colunas:** Cap. Bolsista, EV/EBITDA, EV/Vendas, PER trailing, PER forward, P/Vendas, Margem EBITDA, Margem Líquida, Cresc. Receita, Div. Yield, Beta.

### 11.3 Insight automático

Compara EV/EBITDA da empresa vs mediana dos pares (prémio ou desconto).

---

## 12. Múltiplos (aba Múltiplos)

### 12.1 Trading multiples correntes

| Múltiplo | Empresa-alvo | Pares | Mediana |
|----------|--------------|-------|---------|
| P/E (TTM) | ✓ | ✓ | ✓ |
| EV/EBITDA | ✓ | ✓ | ✓ |
| P/B | ✓ | ✓ | ✓ |
| Cap. Bolsista | ✓ | ✓ | — |

### 12.2 Preço implícito por múltiplos

| Cenário | Fórmula |
|---------|---------|
| P/E do próprio | P/E × Lucro líquido / acções |
| P/E mediano dos pares | P/E_med × Lucro líquido / acções |
| EV/EBITDA mediano dos pares | (EV/EBITDA_med × EBITDA + caixa − dívida) / acções |

Comparação com preço actual implícito e delta %.

---

## 13. Cenário Macro (aba Cenário Macro)

### 13.1 Perfil da empresa

Setor, indústria, país, colaboradores, bolsa, moeda, descrição do negócio (longBusinessSummary).

### 13.2 Indicadores de mercado (variação no período de análise)

**Índices globais:**

- S&P 500 (^GSPC)
- Nasdaq (^IXIC)
- Dow Jones (^DJI)
- VIX (^VIX)
- Treasury 10Y (^TNX)
- Dólar DXY (DX-Y.NYB)

**ETF sectorial** (mapeamento automático por sectorKey):

| Sector | ETF |
|--------|-----|
| Technology | XLK |
| Financial Services | XLF |
| Healthcare | XLV |
| Consumer Cyclical | XLY |
| Consumer Defensive | XLP |
| Energy | XLE |
| Industrials | XLI |
| Basic Materials | XLB |
| Utilities | XLU |
| Real Estate | XLRE |
| Communication Services | XLC |

---

## 14. Insights de Analistas (aba Insights de Analistas)

### 14.1 Consenso

- Recomendação (buy/hold/sell)
- Nota média (1 = Strong Buy … 5 = Strong Sell)
- Número de analistas
- Preço actual

### 14.2 Price targets (12 meses)

Mínimo, médio, mediano, máximo + potencial vs preço actual.

### 14.3 Evolução das recomendações

Tabela + gráfico de barras empilhadas (4 meses): Strong Buy, Buy, Hold, Sell, Strong Sell, totais, % comprar, % vender.

### 14.4 Upgrades & Downgrades

Últimas 25 revisões: data, instituição, acção, nota anterior/nova, price target.

### 14.5 Manchetes

Até 15 notícias Yahoo Finance com título, fonte, data e link.

---

## 15. Indicadores Técnicos (aba Indicadores Técnicos)

### 15.1 Dados

Preços históricos Yahoo no intervalo de análise; intervalo de candles: **1d** ou **1wk**.

### 15.2 Indicadores calculados

| Indicador | Parâmetros |
|-----------|------------|
| **RSI** | 14 períodos; sinal: ≥70 sobrecomprado, ≤30 sobrevendido |
| **SMA** | 20 períodos |
| **EMA** | 20 períodos |
| **MACD** | EMA12 − EMA26; signal EMA9; histograma |
| **Bollinger Bands** | SMA20 ± 2 desvios padrão |

### 15.3 Visualização

- Métricas resumo (preço, RSI, sinal, MACD, SMA, EMA)
- Tabela de últimos valores
- Gráficos: preço + médias + Bollinger; RSI; MACD

**Nota:** complemento ao DCF fundamental; não entra no cálculo do valor intrínseco.

---

## 16. Opções (aba Opções)

### 16.1 Funcionalidades

- Selector de **data de expiração**
- Preço actual (strikes ATM)
- **Put/Call Ratio (PCR):**
  - Por **volume:** Volume puts ÷ Volume calls
  - Por **open interest:** OI puts ÷ OI calls
- Volumes e OI absolutos
- Interpretação textual (PCR > 1 defensivo; < 0,7 optimista)
- Cadeias **Calls** e **Puts** em tabs separadas

### 16.2 Colunas da cadeia

Contrato, Strike, Último, Bid, Ask, Variação %, Volume, Posições em aberto, Volatilidade implícita.

---

## 17. Exportação Excel (aba Exportar)

### 17.1 Características

- Ficheiro `.xlsx` gerado com **openpyxl**
- **11 folhas** com fórmulas Excel reais (não só valores estáticos)
- Cadeia de dependências: Parâmetros → Projeção → DCF → Sensibilidade → Resumo
- Hiperligações clicáveis para Yahoo Finance
- Nome sugerido: relatório de avaliação do ticker

### 17.2 Folhas do workbook

| Folha | Conteúdo |
|-------|----------|
| **Cenário Macro** | Perfil, indicadores mercado, links |
| **Parâmetros** | Todos os inputs, CAPM, WACC calculado |
| **Histórico** | Demonstrações por ano |
| **Concorrência** | Fundamentais absolutos dos pares |
| **Pressupostos da Projeção** | Grelha % por ano |
| **Projeção** | FCFF 5 anos com fórmulas |
| **DCF** | Ponte EV → equity → preço (Gordon + Terminal Value) |
| **Sensibilidade** | 3 tabelas 5×5 + preço actual |
| **Múltiplos** | Trading multiples + preço implícito |
| **Resumo** | Resultados DCF, intervalos sensibilidade, pressupostos-chave |
| **Opções** | PCR, cadeias calls/puts, links |

### 17.3 Folha Resumo — highlights

- Valor intrínseco/ação (Terminal Value e Gordon)
- Preço de mercado e prémio/desconto
- Cenários baixo/base/alto (sensibilidade TV e inflação×rf)
- WACC, múltiplo terminal, g, rf, receita e margem do último ano projetado

---

## 18. Stack tecnológico e padrões de implementação

| Aspecto | Detalhe |
|---------|---------|
| **Estado** | `st.session_state` (ticker, df_inputs, parâmetros, wizard, projeção) |
| **Cache** | `@st.cache_data` com TTL (900s–3600s) em fetches Yahoo/Damodaran |
| **Sincronização widgets** | Geração de sync para sliders vs valores canónicos |
| **Autofill** | `fetch_inputs_autofill` + enriquecimento do histórico |
| **Versão inputs** | `INPUTS_VERSION = 7` — reset em upgrades |
| **Formatação** | USD m, %, preços $, múltiplos «x» |
| **Testabilidade** | `main()` com `if __name__ == "__main__"` |
| **Layout** | Wide; larguras CSS por modo (welcome 58rem, wizard 54rem, análise 90rem) |

---

## 19. Metodologia financeira — resumo para o relatório

### 19.1 Tipo de avaliação

- **Absoluta:** DCF / FCFF (principal)
- **Relativa:** P/E, EV/EBITDA, P/B vs pares
- **De mercado:** consenso analistas, opções (PCR), técnica
- **Macro:** contexto sectorial e índices

### 19.2 Premissas explícitas do modelo

1. Horizonte explícito de **5 anos** + valor terminal.
2. FCFF descontado ao **WACC** (modelo APV simplificado, sem valor fiscal da dívida separado).
3. Estrutura de capital **fixa** (pesos wE/wD do momento da avaliação).
4. Taxa de imposto e rácios operacionais **controláveis** pelo utilizador.
5. Dois métodos de terminal **alternativos**, não combinados.

### 19.3 O que a app NÃO faz

- Não modela FCFE nem dividend discount model.
- Não inclui simulação Monte Carlo.
- Não ajusta beta por alavancagem (Hamada).
- Não faz auditoria às demonstrações (confia no Yahoo).
- Não substitui julgamento sobre qualidade dos earnings.

---

## 20. Glossário de siglas

| Sigla | Significado |
|-------|-------------|
| **DCF** | Discounted Cash Flow / Fluxos de Caixa Descontados |
| **FCFF** | Free Cash Flow to the Firm |
| **WACC** | Weighted Average Cost of Capital |
| **CAPM** | Capital Asset Pricing Model |
| **ERP** | Equity Risk Premium |
| **EV** | Enterprise Value |
| **EBITDA** | Earnings Before Interest, Taxes, D&A |
| **NOPAT** | Net Operating Profit After Tax |
| **NWC** | Net Working Capital / Fundo de Maneio |
| **TV / VT** | Terminal Value / Valor Terminal |
| **PCR** | Put/Call Ratio |
| **OI** | Open Interest |
| **TTM** | Trailing Twelve Months |
| **SI's** | Indicadores Técnicos (Support Indicators) |
| **ATM** | At The Money (strike ≈ preço) |

---

## 21. Sugestão de estrutura para o relatório escrito

Com base neste documento, uma estrutura lógica seria:

1. **Introdução** — Arché, problema, objetivos
2. **Enquadramento teórico** — CAPM, WACC, FCFF, Gordon, EV/EBITDA terminal
3. **Requisitos e desenho** — wizard, abas, fontes de dados
4. **Implementação** — Streamlit, yfinance, Damodaran, openpyxl
5. **Funcionalidades por módulo** — secções 6–16 deste documento
6. **Caso de estudo** — ticker escolhido (ex.: PG) com outputs
7. **Limitações e trabalho futuro** — secções 5 e 19.3
8. **Conclusão** — valor para o analista estudante

---

## 22. Nota sobre inconsistência menor na UI

O ecrã inicial menciona «5 passos», mas o wizard implementado tem **4 passos** (Empresa, Histórico, Parâmetros, Projeção). No relatório escrito, usar **4 passos** como descrição correcta.

---

*Documento gerado como apoio ao relatório académico do projecto Valuation Lab.*
