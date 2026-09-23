# 🟠 LIDER LIMPE — Suite de Conferência de Contracheques

App Streamlit **multi-módulo** para automação de conferências entre sistemas e folha de pagamento.

## 🧭 Módulos

### 1️⃣ 🚨 Conferência de Faltas Injustificadas
Confronta a **planilha de ocorrências** com os **contracheques em PDF** e identifica:
- 🚨 Faltas lançadas no sistema que **NÃO foram descontadas** no contracheque
- ⚠️ Contracheques que descontaram **MAIS** do que deviam
- 📂 Colaboradores que têm falta na planilha mas não têm contracheque no lote
- ℹ️ Contracheques com desconto sem lançamento correspondente

### 2️⃣ 🧪 Insalubridade — Planilha SEDU
Gera a planilha SEDU de faltas/coberturas com insalubridade preenchida:
- Entrada: **planilha geral de ocorrências** + **TODOS os contracheques do mês** (ZIP)
- Filtra apenas postos de trabalho que começam com **SEDU**
- Resolve o **MUNICÍPIO** pelo **mapa oficial embutido** (152 postos SEDU verificados, saída em MAIÚSCULAS) — com fallback para inferência por nome e opção de upload de um mapa atualizado na sidebar
- Puxa a **INSALUBRIDADE** (20%/40%) de cada contracheque, cruzando por **CPF** (fallback por nome)
- Quem não tem contracheque correspondente fica marcado **⚠️ REVISAR**

**Excel de saída — 4 abas:**
| Aba | Conteúdo |
|---|---|
| **Detalhada** | Uma linha por ocorrência: Município, Nome, CPF, Posto, Data Inicial, Data Final, Dias Corridos, INSAL., Status |
| **Resumida** | Uma linha por pessoa, com os períodos consolidados numa única célula (ex.: `01-15/10, 17-18/10, 20/10, 22/10`) |
| **A Revisar** | Pessoas sem contracheque correspondente — revisão manual |
| **Resumo** | Estatísticas do processamento |

---

## ✨ Recursos gerais

- **📊 Leitura robusta** de planilhas: `.xls` (BIFF legado), `.xlsx` e `.csv` — engines em cascata (`calamine` → `xlrd` → `openpyxl`)
- **📄 Parsing otimizado dos PDFs** com `pdfplumber` e regex pré-compilados
- **⚡ Processamento paralelo** (`ProcessPoolExecutor`) — testado com 800+ PDFs em ~50s
- **🎯 Detecção precisa** de `DIAS FALTAS`, `DIAS FALTAS DSR`, `DIAS FALTAS MES ANT` e `INSALUBRIDADE 20%/40%` (com variantes `DOENCA`, `LICNMATERN`; ignora `DIF...MES ANT`)
- **📥 Upload por ZIP ou múltiplos PDFs**
- **📈 Dashboard interativo** com KPIs, gráficos e filtros
- **🎨 Excel formatado** de saída com cores por status

---

## 🚀 Como rodar localmente

```bash
git clone https://github.com/SEU_USUARIO/SEU_REPO.git
cd SEU_REPO
python -m venv .venv
source .venv/bin/activate     # Linux/Mac | .venv\Scripts\activate no Windows
pip install -r requirements.txt
streamlit run app.py
```

---

## ☁️ Deploy no Streamlit Cloud (via GitHub)

1. Suba estes arquivos para o repositório:
   ```
   ├── app.py
   ├── batch_processor.py
   ├── comparator.py
   ├── excel_exporter.py
   ├── insalubridade_updater.py
   ├── pdf_parser.py
   ├── spreadsheet_parser.py
   ├── requirements.txt
   ├── README.md
   └── .streamlit/config.toml
   ```
2. Em [share.streamlit.io](https://share.streamlit.io/) → **New app** → aponte para `app.py`.

> ⚠️ `maxUploadSize = 500` MB já está configurado no `.streamlit/config.toml`.

---

## 📋 Padrões esperados

### Planilha geral de ocorrências (módulos 1 e 2)
| Coluna esperada       | Uso                                              |
|-----------------------|--------------------------------------------------|
| `Tipo Ocorrência:`    | Filtro FALTA INJUSTIFICADA (módulo 1)            |
| `CPF:`                | Chave de junção com o contracheque               |
| `Colaborador:`        | Nome no relatório (fallback de join no módulo 2) |
| `Data Ocorrência`     | Data inicial da ausência                         |
| `Data Fim`            | Data final (se vazia = mesmo dia)                |
| `Posto de Trabalho`   | Filtro SEDU + inferência de município (módulo 2) |
| `Empresa`             | Filtros e segmentação                            |

### Contracheques em PDF
- Nome do arquivo: **`MM-AAAA-CPF.pdf`** — ex.: `08-2026-000.758.197-16.pdf`
- O parser extrai: CPF (do nome do arquivo), nome do colaborador, `DIAS FALTAS` e `INSALUBRIDADE`

### Período de apuração (módulo 1)
Competência do contracheque → período do **dia 21 do mês anterior ao dia 20 do mês**.
No módulo 2, o filtro de período é **opcional** (checkbox na sidebar — por padrão usa todas as ocorrências SEDU da planilha).

---

## 🛠️ Estrutura do código

| Arquivo                   | Responsabilidade                                         |
|---------------------------|----------------------------------------------------------|
| `app.py`                  | UI Streamlit multi-módulo (sidebar + tabs)               |
| `spreadsheet_parser.py`   | Leitura/normalização da planilha geral de ocorrências    |
| `insalubridade_updater.py`| **Módulo 2** — filtro SEDU, inferência de município, consolidação de períodos, exportação |
| `pdf_parser.py`           | Extração de dados de um contracheque PDF                 |
| `batch_processor.py`      | Processamento paralelo em lote (ZIP ou lista de PDFs)    |
| `comparator.py`           | Cruzamento planilha × contracheques (módulo 1)           |
| `excel_exporter.py`       | Exportação XLSX colorido (módulo 1)                      |

---

## 📝 Licença

Uso interno — LIDER LIMPE LIMPEZA COMERCIAL LTDA / Ativa Terceirização.
