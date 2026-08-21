"""
Módulo que atualiza a planilha "Relatório Simplificado de Faltas e Coberturas"
preenchendo a coluna INSAL. a partir dos contracheques.

Particularidades da planilha:
  • Formato .xls (BIFF) — cabeçalho REAL fica na linha 1 (0-indexed), não na 0.
  • Colunas: NOME DO AUSENTE | INSAL. | TIPO OCORRÊNCIA | COBERTURA | ESCALA | POSTO DE TRABALHO | DATA
  • Coluna INSAL. vem VAZIA — é ela que preenchemos.
  • Não há CPF — o join é por NOME normalizado (case-insensitive, sem acento).
  • Match EXATO (por decisão do usuário) + destaque visual para os não encontrados.
"""
from __future__ import annotations

import io
import re
import unicodedata
from typing import Optional

import pandas as pd
import xlsxwriter


# ---------------------------------------------------------------------------
# Normalização de nomes (para join)
# ---------------------------------------------------------------------------
def normalize_name(name: Optional[str]) -> str:
    """
    Normaliza um nome para comparação exata:
      • Uppercase
      • Sem acentos
      • Sem espaços múltiplos
      • Sem espaços nas bordas
    """
    if not name or (isinstance(name, float) and pd.isna(name)):
        return ""
    s = str(name).strip().upper()
    # Remover acentos
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    # Colapsar espaços
    s = re.sub(r"\s+", " ", s)
    return s


# ---------------------------------------------------------------------------
# Leitura da planilha simplificada (formato peculiar)
# ---------------------------------------------------------------------------
def read_relatorio_simplificado(file_bytes: bytes) -> tuple[pd.DataFrame, str, dict]:
    """
    Lê a planilha "Relatório Simplificado de Faltas e Coberturas".

    Returns:
        (df, titulo, meta): DataFrame com as colunas nomeadas corretamente,
        título original (linha 0) e dict com meta-info extra (período, etc.).
    """
    # Tentar engines em cascata
    last_err = None
    for engine in ("xlrd", "openpyxl", "calamine"):
        try:
            # Ler SEM header — pegamos tudo raw pra achar a linha do cabeçalho
            df_raw = pd.read_excel(
                io.BytesIO(file_bytes),
                engine=engine,
                header=None,
            )
            break
        except Exception as e:
            last_err = e
            df_raw = None

    if df_raw is None:
        raise RuntimeError(f"Não foi possível ler a planilha simplificada. Erro: {last_err}")

    # Título (linha 0, coluna 0) — conversão defensiva
    def _safe_str(v):
        if v is None:
            return ""
        if isinstance(v, float) and pd.isna(v):
            return ""
        return str(v).strip()

    titulo = _safe_str(df_raw.iloc[0, 0]) if df_raw.shape[0] > 0 else ""

    # Metadados extras (ex.: "Período: 01/06/2026 até 30/06/2026")
    meta = {"titulo": titulo}
    for i in range(min(5, len(df_raw))):
        cell = _safe_str(df_raw.iloc[i, 0])
        if "Período" in cell or "PERÍODO" in cell.upper() or "PERIODO" in cell.upper():
            meta["periodo"] = cell
            break

    # Localizar a linha do cabeçalho de verdade (contém "NOME DO AUSENTE")
    # Conversão defensiva: forçar cada célula a virar string, mesmo quando
    # é NaN/None/número (varia entre engines xlrd/openpyxl/calamine).
    header_row_idx = None
    for i in range(min(10, len(df_raw))):
        row_vals = [
            ("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)).upper()
            for v in df_raw.iloc[i].tolist()
        ]
        if any("NOME DO AUSENTE" in v for v in row_vals):
            header_row_idx = i
            break
    if header_row_idx is None:
        # fallback: procurar por outras palavras-chave do layout
        for i in range(min(15, len(df_raw))):
            row_vals = [
                ("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)).upper()
                for v in df_raw.iloc[i].tolist()
            ]
            if any("INSAL" in v for v in row_vals) and any(
                ("OCORR" in v) or ("COBERTURA" in v) or ("POSTO" in v) for v in row_vals
            ):
                header_row_idx = i
                break
    if header_row_idx is None:
        # último recurso: linha 1
        header_row_idx = 1

    # Construir df com colunas nomeadas a partir da linha do cabeçalho
    header = [str(c).strip() if pd.notna(c) else f"col_{j}" for j, c in enumerate(df_raw.iloc[header_row_idx])]
    df = df_raw.iloc[header_row_idx + 1:].copy()
    df.columns = header
    df.reset_index(drop=True, inplace=True)

    # Remover linhas totalmente vazias
    df = df.dropna(how="all").reset_index(drop=True)

    # Guardar índice da linha do cabeçalho (útil na hora de reescrever)
    meta["header_row_idx"] = header_row_idx
    meta["title_row_idx"] = 0

    return df, titulo, meta


# ---------------------------------------------------------------------------
# Preenchimento da coluna INSAL.
# ---------------------------------------------------------------------------
def preencher_insalubridade(
    df: pd.DataFrame,
    contracheques: list,
) -> tuple[pd.DataFrame, dict]:
    """
    Preenche a coluna INSAL. do DataFrame usando os contracheques.

    Regras (definidas pelo usuário):
      • Repetir o mesmo % em TODAS as linhas do mesmo colaborador.
      • Considerar qualquer INSALUBRIDADE do contracheque (inclui DOENCA/ACID).
      • Não encontrado → INSAL. fica vazio, mas adicionamos coluna auxiliar
        `_status_insal` = 'NÃO ENCONTRADO' para destaque no Excel.
      • Match por nome EXATO (case-insensitive, sem acentos).

    Returns:
        (df_atualizado, resumo)
    """
    df = df.copy()

    # Identificar as colunas relevantes de forma robusta
    col_nome = None
    col_insal = None
    for c in df.columns:
        cu = str(c).strip().upper()
        if col_nome is None and ("NOME DO AUSENTE" in cu or cu == "NOME"):
            col_nome = c
        if col_insal is None and (cu == "INSAL." or cu == "INSAL" or "INSAL" in cu[:6]):
            col_insal = c

    if col_nome is None:
        raise ValueError("Coluna 'NOME DO AUSENTE' não localizada na planilha.")
    if col_insal is None:
        # Se não existir, criar depois da coluna de nome
        idx_nome = df.columns.get_loc(col_nome)
        df.insert(idx_nome + 1, "INSAL.", None)
        col_insal = "INSAL."

    # 1) Indexar contracheques por nome normalizado
    ch_by_name: dict[str, int] = {}
    ch_conflicts: dict[str, list] = {}
    for ch in contracheques:
        if ch.nome and ch.insalubridade_pct is not None:
            key = normalize_name(ch.nome)
            if key in ch_by_name and ch_by_name[key] != ch.insalubridade_pct:
                ch_conflicts.setdefault(key, [ch_by_name[key]]).append(ch.insalubridade_pct)
            ch_by_name[key] = ch.insalubridade_pct

    # 2) Percorrer linhas da planilha e preencher
    status_col = "_status_insal"
    df[status_col] = ""

    total = len(df)
    encontrados = 0
    nao_encontrados = 0
    linhas_preenchidas = 0

    nomes_nao_encontrados = set()

    for i in range(total):
        nome = df.at[i, col_nome]
        if not nome or (isinstance(nome, float) and pd.isna(nome)):
            continue
        key = normalize_name(nome)
        if not key:
            continue
        pct = ch_by_name.get(key)
        if pct is not None:
            df.at[i, col_insal] = f"{pct}%"
            df.at[i, status_col] = "OK"
            linhas_preenchidas += 1
        else:
            df.at[i, col_insal] = None
            df.at[i, status_col] = "NÃO ENCONTRADO"
            nomes_nao_encontrados.add(str(nome).strip())

    # Contagem de colaboradores únicos
    nomes_planilha = set()
    for n in df[col_nome].dropna():
        k = normalize_name(n)
        if k:
            nomes_planilha.add(k)
    encontrados = sum(1 for k in nomes_planilha if k in ch_by_name)
    nao_encontrados = len(nomes_planilha) - encontrados

    resumo = {
        "total_linhas": total,
        "linhas_preenchidas": linhas_preenchidas,
        "linhas_nao_encontradas": total - linhas_preenchidas,
        "colaboradores_unicos_planilha": len(nomes_planilha),
        "colaboradores_encontrados": encontrados,
        "colaboradores_nao_encontrados": nao_encontrados,
        "contracheques_com_insal": len(ch_by_name),
        "nomes_nao_encontrados": sorted(nomes_nao_encontrados),
        "conflitos_insal": ch_conflicts,
        "col_nome": col_nome,
        "col_insal": col_insal,
    }

    return df, resumo


# ---------------------------------------------------------------------------
# Exportação do XLS atualizado
# ---------------------------------------------------------------------------
def export_relatorio_atualizado(
    df: pd.DataFrame,
    meta: dict,
    resumo: dict,
) -> bytes:
    """
    Gera o XLSX final:
      • Aba 1: Relatório com a coluna INSAL. preenchida (mesmo layout do original).
      • Aba 2: Não Encontrados (para revisão manual).
      • Aba 3: Resumo.
    """
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "nan_inf_to_errors": True})

    # -------- Formatos --------
    fmt_title = wb.add_format({
        "bold": True, "font_size": 14, "bg_color": "#0E2A47",
        "font_color": "white", "align": "center", "valign": "vcenter", "border": 1,
    })
    fmt_period = wb.add_format({
        "italic": True, "font_size": 10, "align": "left",
        "font_color": "#0E2A47",
    })
    fmt_header = wb.add_format({
        "bold": True, "bg_color": "#BFD7EA", "font_color": "#0E2A47",
        "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True,
    })
    fmt_cell = wb.add_format({"border": 1, "valign": "vcenter"})
    fmt_cell_ok = wb.add_format({
        "border": 1, "valign": "vcenter", "bg_color": "#D9EAD3",
    })  # verde claro (encontrado)
    fmt_cell_naofound = wb.add_format({
        "border": 1, "valign": "vcenter", "bg_color": "#FFF2CC",
        "font_color": "#7A5900",
    })  # amarelo (não encontrado)
    fmt_insal_ok = wb.add_format({
        "border": 1, "valign": "vcenter", "bg_color": "#BEE5B0",
        "bold": True, "align": "center",
    })
    fmt_insal_missing = wb.add_format({
        "border": 1, "valign": "vcenter", "bg_color": "#FFC9A8",
        "align": "center", "italic": True, "font_color": "#7A3700",
    })

    # ============ Aba 1: Relatório atualizado ============
    ws = wb.add_worksheet("Relatório Atualizado")
    ws.set_zoom(90)

    # Colunas para exibir (dropar a coluna auxiliar _status_insal)
    display_cols = [c for c in df.columns if c != "_status_insal"]

    # Título (mesmo do original)
    titulo = meta.get("titulo", "FALTAS E COBERTURAS")
    n_cols = len(display_cols)
    if n_cols > 1:
        ws.merge_range(0, 0, 0, n_cols - 1, titulo, fmt_title)
    else:
        ws.write(0, 0, titulo, fmt_title)
    ws.set_row(0, 28)

    # Período
    periodo = meta.get("periodo", "")
    if periodo and n_cols > 1:
        ws.merge_range(1, 0, 1, n_cols - 1, periodo, fmt_period)
    elif periodo:
        ws.write(1, 0, periodo, fmt_period)

    # Cabeçalho (linha 2 zero-indexed, ou seja, linha 3 no Excel)
    header_row = 3
    for j, c in enumerate(display_cols):
        ws.write(header_row, j, str(c), fmt_header)
    ws.set_row(header_row, 22)

    # Localizar índice da coluna INSAL. e da coluna auxiliar de status
    insal_col_name = resumo["col_insal"]
    insal_col_idx = display_cols.index(insal_col_name) if insal_col_name in display_cols else None
    status_series = df["_status_insal"] if "_status_insal" in df.columns else None

    # Dados
    for i in range(len(df)):
        excel_row = header_row + 1 + i
        status_val = status_series.iloc[i] if status_series is not None else ""
        # Escolher formato da linha
        if status_val == "NÃO ENCONTRADO":
            row_fmt = fmt_cell_naofound
        elif status_val == "OK":
            row_fmt = fmt_cell_ok
        else:
            row_fmt = fmt_cell

        for j, c in enumerate(display_cols):
            val = df.iloc[i][c]
            if pd.isna(val):
                val = ""
            elif isinstance(val, pd.Timestamp):
                val = val.strftime("%d/%m/%Y")
            elif hasattr(val, "strftime"):
                val = val.strftime("%d/%m/%Y")

            # Destaque especial na célula da coluna INSAL.
            if insal_col_idx is not None and j == insal_col_idx:
                if status_val == "OK":
                    ws.write(excel_row, j, val, fmt_insal_ok)
                elif status_val == "NÃO ENCONTRADO":
                    ws.write(excel_row, j, "⚠️ REVISAR", fmt_insal_missing)
                else:
                    ws.write(excel_row, j, val, row_fmt)
            else:
                ws.write(excel_row, j, val, row_fmt)

    # Largura das colunas
    for j, c in enumerate(display_cols):
        max_len = max(
            len(str(c)),
            int(df[c].astype(str).str.len().clip(upper=60).max() or 10) if len(df) else 10,
        )
        ws.set_column(j, j, min(max_len + 3, 60))

    ws.freeze_panes(header_row + 1, 0)
    if len(df) > 0:
        ws.autofilter(header_row, 0, header_row + len(df), len(display_cols) - 1)

    # ============ Aba 2: Não Encontrados ============
    ws2 = wb.add_worksheet("Não Encontrados")
    ws2.set_zoom(90)
    ws2.write(0, 0, "Colaboradores sem contracheque correspondente", fmt_title)
    ws2.set_row(0, 24)
    ws2.write(2, 0, "Nome do Ausente (revisar manualmente)", fmt_header)
    ws2.set_row(2, 20)
    ws2.set_column(0, 0, 55)

    for i, nome in enumerate(resumo.get("nomes_nao_encontrados", []), start=3):
        ws2.write(i, 0, nome, fmt_cell_naofound)

    # ============ Aba 3: Resumo ============
    ws3 = wb.add_worksheet("Resumo")
    ws3.set_zoom(100)
    ws3.merge_range(0, 0, 0, 1, "Resumo da Atualização de Insalubridade", fmt_title)
    ws3.set_row(0, 28)
    ws3.set_column(2, 2, 5)  # coluna extra para o merge não reclamar
    ws3.set_column(0, 0, 50)
    ws3.set_column(1, 1, 18)

    ws3.write(2, 0, "Métrica", fmt_header)
    ws3.write(2, 1, "Valor", fmt_header)

    linhas = [
        ("Total de linhas na planilha",                resumo["total_linhas"]),
        ("Linhas com INSAL. preenchida",               resumo["linhas_preenchidas"]),
        ("Linhas sem INSAL. (não encontradas)",        resumo["linhas_nao_encontradas"]),
        ("Colaboradores únicos na planilha",           resumo["colaboradores_unicos_planilha"]),
        ("Colaboradores encontrados nos contracheques", resumo["colaboradores_encontrados"]),
        ("Colaboradores NÃO encontrados",              resumo["colaboradores_nao_encontrados"]),
        ("Contracheques com INSAL. detectada",         resumo["contracheques_com_insal"]),
    ]
    for i, (k, v) in enumerate(linhas, start=3):
        ws3.write(i, 0, k, fmt_cell)
        fmt_val = fmt_insal_missing if ("NÃO encontrados" in k and v > 0) else fmt_cell
        ws3.write(i, 1, v, fmt_val)

    wb.close()
    buf.seek(0)
    return buf.getvalue()
