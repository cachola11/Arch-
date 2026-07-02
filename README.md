# Arché

> *ἀρχή — o princípio de que tudo procede.*

**Arché** é uma aplicação [Streamlit](https://streamlit.io/) para recolha, compilação e análise de dados financeiros de empresas cotadas em bolsa. O objetivo principal é o cálculo do **valor intrínseco** de uma ação através do método de *Discounted Cash Flows* (DCF), utilizando o Modelo de Gordon Growth e o Terminal Value com o múltiplo EV/EBITDA.

Na Grécia Antiga, Tales e Anaximandro procuravam a *Arché* do universo — a substância primordial, a origem de algo. No mesmo sentido, esta ferramenta pretende ser o **começo da análise financeira**.

## Funcionalidades

- **Assistente guiado** em 4 passos: Empresa → Histórico → Parâmetros → Projeção.
- **Recolha automática de dados** via Yahoo Finance (demonstrações financeiras, preços, múltiplos).
- **Equity Risk Premium** com base nos dados de Damodaran (NYU Stern).
- **Valuation por DCF** (FCFF a 5 anos) com WACC/CAPM e valor terminal (Gordon Growth ou EV/EBITDA).
- **Análises de sensibilidade** (ex.: Preço por ação vs. Inflação × Taxa de juro).
- **Concorrência, múltiplos de mercado, indicadores técnicos e opções** (incl. Put/Call Ratio).
- **Exportação para Excel** com fórmulas ligadas.

## Stack

- Python 3.13
- Streamlit, pandas, yfinance, openpyxl, requests

## Como correr localmente

```bash
# 1. Criar e ativar um ambiente virtual (opcional mas recomendado)
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # macOS / Linux

# 2. Instalar dependências
pip install -r requirements.txt

# 3. Arrancar a aplicação
streamlit run app.py
```

A aplicação abre em `http://localhost:8501`.

## Deploy

A aplicação está preparada para [Streamlit Community Cloud](https://streamlit.io/cloud):

1. Faz push deste repositório para o GitHub.
2. Em [share.streamlit.io](https://share.streamlit.io), liga a conta GitHub e seleciona o repositório.
3. Ficheiro principal: `app.py` · versão de Python: 3.13.
4. *Deploy*.

## Estrutura do projeto

```
.
├── app.py                        # Aplicação Streamlit (lógica completa)
├── requirements.txt              # Dependências
├── .streamlit/config.toml        # Tema visual (Arché)
├── DOCUMENTACAO_VALUATION_LAB.md # Documentação técnica detalhada
└── README.md
```

## Fontes de dados

- **Yahoo Finance** — demonstrações financeiras, cotações, múltiplos.
- **Damodaran (NYU Stern)** — Implied Equity Risk Premium.

---

*Projeto desenvolvido no âmbito de um trabalho final.*
