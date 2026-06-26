# 🟠 Conferência de Faltas Injustificadas — LIDER LIMPE

App Streamlit que **confronta a planilha de ocorrências do sistema com os contracheques em PDF** e identifica:

- 🚨 **Faltas lançadas no sistema que NÃO foram descontadas no contracheque** (caso crítico)
- ⚠️ Contracheques que descontaram MAIS do que deviam
- 📂 Colaboradores que têm falta na planilha mas não têm contracheque no lote
- ℹ️ Contracheques com desconto sem lançamento correspondente

---

## ✨ Recursos

- **📊 Leitura robusta** de planilhas: `.xls` (BIFF legado), `.xlsx` e `.csv` — engines em cascata (`calamine` → `xlrd` → `openpyxl`)
- **📄 Parsing otimizado dos PDFs** com `pdfplumber`, regex pré-compilados e cache do `pdfplumber.open`
- **⚡ Processamento paralelo** (`ProcessPoolExecutor`) para suportar **centenas/milhares de contracheques** sem travar
- **🎯 Detecção precisa** dos itens `DIAS FALTAS`, `DIAS FALTAS DSR` e `DIAS FALTAS MES ANT` no contracheque
- **🆔 CPF como chave de junção** — normalizado com zero-padding para casar números da planilha com o formato `xxx.xxx.xxx-xx` do nome do PDF
- **📥 Upload por ZIP ou múltiplos PDFs**
- **📊 Dashboard interativo** com cards KPI, gráficos e filtros
- **📈 Exportação em Excel formatado** com 4 abas:
  - **Resumo**: KPIs gerais
  - **Divergências**: somente os casos que exigem atenção
  - **Relatório Completo**: todas as conferências
  - **A Modificar**: contracheques que precisam ser corrigidos no sistema de folha

---

## 🚀 Como rodar localmente

```bash
# 1. Clone o repositório
git clone https://github.com/SEU_USUARIO/SEU_REPO.git
cd SEU_REPO

# 2. (opcional) Crie um ambiente virtual
python -m venv .venv
source .venv/bin/activate    # Linux/Mac
# .venv\Scripts\activate     # Windows

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Execute o app
streamlit run app.py
```

O app abre em `http://localhost:8501`.

---

## ☁️ Deploy no Streamlit Cloud (via GitHub)

1. Crie um repositório no GitHub e suba estes arquivos:
   ```
   ├── app.py
   ├── batch_processor.py
   ├── comparator.py
   ├── excel_exporter.py
   ├── pdf_parser.py
   ├── spreadsheet_parser.py
   ├── requirements.txt
   ├── README.md
   └── .streamlit/
       └── config.toml
   ```

2. Acesse [share.streamlit.io](https://share.streamlit.io/) e conecte sua conta GitHub.

3. Clique em **New app**, selecione o repositório, branch e indique `app.py` como arquivo principal.

4. Pronto! O Streamlit Cloud instala as dependências do `requirements.txt` e publica a URL.

> ⚠️ **Importante:** o Streamlit Cloud tem limite padrão de **200 MB de upload** por arquivo. Já configurei o `.streamlit/config.toml` com `maxUploadSize = 500` para permitir ZIPs maiores. Se mesmo assim ficar pequeno para um contrato grande, divida o ZIP em partes (o app aceita ZIP múltiplos via re-upload).

---

## 📋 Padrões esperados

### Planilha de ocorrências
O app **mapeia colunas automaticamente** pelos nomes mais comuns. Para garantir o melhor reconhecimento, mantenha:

| Coluna esperada       | Aliases aceitos                                |
|-----------------------|------------------------------------------------|
| `Tipo Ocorrência:`    | `tipo`, `tipo ocorrencia`                      |
| `CPF:`                | `CPF`, `documento`                             |
| `Colaborador:`        | `nome`, `colaborador`                          |
| `Data Ocorrência`     | `data início`, `data ocorrencia`               |
| `Data Fim`            | `data final`                                   |
| `Dias Descontado:`    | `dias descontados`                             |
| `Empresa`             | `razão social`                                 |
| `Posto de Trabalho`   | `posto`, `local de trabalho`                   |

O app **filtra automaticamente** apenas as linhas onde `Tipo Ocorrência: = FALTA INJUSTIFICADA`.

### Contracheques em PDF
- Nome do arquivo no formato **`MM-AAAA-CPF.pdf`** — ex.: `05-2026-156.410.207-61.pdf`
- O CPF no nome usa pontos e traço (formato xxx.xxx.xxx-xx)
- O parser procura no corpo do PDF a linha **`DIAS FALTAS`** (e identifica também `DIAS FALTAS DSR` e `DIAS FALTAS MES ANT` separadamente)

---

## 📅 Período de apuração

A folha de um mês recobre o período do **dia 21 do mês anterior ao dia 20 do mês de competência**. Exemplos:

| Competência (mês do contracheque) | Período de apuração      |
|-----------------------------------|--------------------------|
| Maio/2026                         | 21/04/2026 a 20/05/2026  |
| Junho/2026                        | 21/05/2026 a 20/06/2026  |
| Janeiro/2026                      | 21/12/2025 a 20/01/2026  |

O app calcula isso automaticamente — basta escolher mês e ano na barra lateral.

---

## ⚡ Performance

Em um teste real com **788 contracheques (zip de 38.79 MB)**:
- Tempo de processamento: **~45 segundos** (paralelizado em 4 cores)
- Memória: ZIP carregado em RAM, PDFs processados em paralelo, resultados em DataFrame

Para volumes ainda maiores (~700 colaboradores PMV, etc.), o app continua funcional. O gargalo é o `pdfplumber` (CPU-bound). Se necessário, dá para escalar verticalmente (mais cores na máquina do Streamlit Cloud Pro/Cloud Run).

---

## 🛠️ Estrutura do código

| Arquivo                  | Responsabilidade                                      |
|--------------------------|-------------------------------------------------------|
| `app.py`                 | Interface Streamlit, layout e orquestração            |
| `spreadsheet_parser.py`  | Leitura/normalização da planilha (engines em cascata) |
| `pdf_parser.py`          | Extração de dados de **um** contracheque PDF          |
| `batch_processor.py`     | Processamento paralelo em lote (zip ou lista)         |
| `comparator.py`          | Lógica de cruzamento planilha × contracheques         |
| `excel_exporter.py`      | Exportação em XLSX colorido                           |

---

## 🐛 Problemas comuns

**P: A planilha é `.xls` antigo (BIFF) e não abre.**
R: O app tenta `calamine` → `xlrd` → `openpyxl` em cascata. Mesmo arquivos malformados costumam abrir em pelo menos um deles. Se ainda assim falhar, salve a planilha como `.xlsx` no Excel.

**P: Um PDF foi processado, mas o nome veio errado.**
R: O parser extrai pelo padrão "Código Nome CBO Departamento Filial". Se o layout do contracheque mudar muito, o nome pode vir trunkado. O CPF (vindo do nome do arquivo) ainda é confiável para o join.

**P: Um CPF da planilha aparece como "sem contracheque".**
R: É porque o ZIP não trouxe esse colaborador (típico em lotes parciais). O relatório separa esse caso com o status `📂 Sem contracheque`.

---

## 📝 Licença

Uso interno — LIDER LIMPE LIMPEZA COMERCIAL LTDA / Ativa Terceirização.
