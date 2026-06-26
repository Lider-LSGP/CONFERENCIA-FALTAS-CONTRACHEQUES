"""
Exporta o resultado da comparação em um Excel formatado com cores padronizadas:
  • Cabeçalho: azul claro
  • Linhas OK: verde claro
  • Linhas com divergência: amarelo
  • Faltas não descontadas (crítico): laranja claro
"""
from __future__ import annotations

import io

import pandas as pd

from comparator import (
    STATUS_OK,
    STATUS_FALTA_DESCONTAR,
    STATUS_DESCONTOU_MAIS,
    STATUS_SEM_CONTRACHEQUE,
    STATUS_SEM_PLANILHA,
)


COLS_EXPORT = [
    ("cpf",                              "CPF"),
    ("nome",                             "Nome do Colaborador"),
    ("empresa",                          "Empresa"),
    ("posto",                            "Posto de Trabalho"),
    ("faltas_planilha_qtd",              "Qtd Faltas (Planilha)"),
    ("faltas_planilha_dias_str",         "Datas das Faltas"),
    ("dias_faltas_contracheque_qtd",     "Dias Faltas Descontados (Contracheque)"),
    ("dias_faltas_contracheque_valor",   "Valor Descontado (R$)"),
    ("dias_faltas_dsr_qtd",              "Dias DSR Descontados"),
    ("dias_faltas_dsr_valor",            "Valor DSR (R$)"),
    ("diferenca_dias",                   "Diferença (Planilha - Contracheque)"),
    ("status",                           "Status"),
    ("contracheque_arquivo",             "Arquivo Contracheque"),
    ("observacoes",                      "Observação"),
]


def export_to_excel(df: pd.DataFrame, resumo: dict, mes: int, ano: int) -> bytes:
    """
    Gera um arquivo XLSX em memória com formatação.

    Returns:
        bytes do arquivo .xlsx.
    """
    if df.empty:
        df_export = pd.DataFrame(columns=[label for _, label in COLS_EXPORT])
    else:
        df_export = df[[k for k, _ in COLS_EXPORT]].copy()
        df_export.columns = [label for _, label in COLS_EXPORT]

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        wb = writer.book

        # ---------------- Aba 1: Resumo ----------------
        ws_res = wb.add_worksheet("Resumo")
        title_fmt = wb.add_format({
            "bold": True, "font_size": 14, "bg_color": "#0E2A47",
            "font_color": "white", "align": "center", "valign": "vcenter",
            "border": 1,
        })
        header_fmt = wb.add_format({
            "bold": True, "bg_color": "#BFD7EA",
            "font_color": "#0E2A47", "border": 1, "align": "center",
        })
        data_fmt = wb.add_format({"border": 1, "align": "center"})
        critical_fmt = wb.add_format({
            "border": 1, "align": "center", "bg_color": "#FFC9A8",
            "bold": True, "font_color": "#7A3700",
        })

        ws_res.set_column("A:A", 45)
        ws_res.set_column("B:B", 20)

        ws_res.merge_range("A1:B1", f"Relatório de Conferência — Competência {mes:02d}/{ano}", title_fmt)
        ws_res.set_row(0, 28)

        ws_res.write_row("A3", ["Métrica", "Valor"], header_fmt)
        linhas_res = [
            ("Colaboradores com falta na planilha (no período)", resumo["total_colaboradores_planilha"]),
            ("Contracheques processados",                        resumo["total_contracheques"]),
            ("Conferências OK",                                   resumo["ok"]),
            ("Total de divergências",                             resumo["total_divergencias"]),
            ("Faltas não descontadas (CRÍTICO)",                 resumo["faltas_nao_descontadas"]),
            ("Descontou mais do que a planilha",                 resumo["descontou_mais"]),
            ("Colaboradores sem contracheque",                   resumo["sem_contracheque"]),
            ("Descontos sem lançamento na planilha",             resumo["desconto_sem_planilha"]),
        ]
        for i, (k, v) in enumerate(linhas_res, start=4):
            ws_res.write(f"A{i}", k, data_fmt)
            fmt = critical_fmt if "CRÍTICO" in k and v > 0 else data_fmt
            ws_res.write(f"B{i}", v, fmt)

        # ---------------- Aba 2: Divergências (foco) ----------------
        df_div = df[df["status"] != STATUS_OK].copy() if not df.empty else df_export.iloc[0:0]
        if not df_div.empty:
            df_div_export = df_div[[k for k, _ in COLS_EXPORT]].copy()
            df_div_export.columns = [label for _, label in COLS_EXPORT]
        else:
            df_div_export = df_export.iloc[0:0]

        _write_styled_sheet(writer, df_div_export, "Divergências", wb)

        # ---------------- Aba 3: Relatório completo ----------------
        _write_styled_sheet(writer, df_export, "Relatório Completo", wb)

        # ---------------- Aba 4: Contracheques a Modificar ----------------
        if not df.empty:
            df_modificar = df[df["status"].isin([STATUS_FALTA_DESCONTAR, STATUS_DESCONTOU_MAIS])].copy()
            if not df_modificar.empty:
                cols_mod = ["cpf", "nome", "contracheque_arquivo",
                            "faltas_planilha_qtd", "dias_faltas_contracheque_qtd",
                            "diferenca_dias", "status", "observacoes"]
                labels_mod = ["CPF", "Nome", "Arquivo Contracheque",
                              "Qtd Faltas (Planilha)", "Qtd Faltas (Contracheque)",
                              "Diferença", "Status", "Ação Recomendada"]
                df_mod_export = df_modificar[cols_mod].copy()
                df_mod_export.columns = labels_mod
                _write_styled_sheet(writer, df_mod_export, "A Modificar", wb)

    buf.seek(0)
    return buf.getvalue()


def _write_styled_sheet(writer, df: pd.DataFrame, sheet_name: str, wb) -> None:
    """Escreve um DataFrame com formatação colorida por linha (cor por status)."""
    df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
    ws = writer.sheets[sheet_name]

    header_fmt = wb.add_format({
        "bold": True, "bg_color": "#BFD7EA",
        "font_color": "#0E2A47", "border": 1, "align": "center",
        "valign": "vcenter", "text_wrap": True,
    })

    # Formatos por status
    fmt_ok = wb.add_format({"bg_color": "#D9EAD3", "border": 1, "valign": "vcenter"})
    fmt_warn = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "valign": "vcenter"})
    fmt_critical = wb.add_format({"bg_color": "#FFD9B3", "border": 1, "valign": "vcenter", "bold": True})
    fmt_neutral = wb.add_format({"bg_color": "#E8E8E8", "border": 1, "valign": "vcenter"})
    fmt_money = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "R$ #,##0.00"})

    # Reescrever cabeçalho com estilo
    ws.set_row(0, 18, None)
    title_fmt = wb.add_format({
        "bold": True, "font_size": 12, "bg_color": "#0E2A47",
        "font_color": "white", "align": "center", "valign": "vcenter",
    })
    ws.merge_range(0, 0, 0, max(len(df.columns) - 1, 0), sheet_name, title_fmt)

    for col_idx, col_name in enumerate(df.columns):
        ws.write(1, col_idx, col_name, header_fmt)

    # Calcular larguras de coluna
    for col_idx, col_name in enumerate(df.columns):
        if df.empty:
            max_len = len(str(col_name))
        else:
            max_len = max(
                len(str(col_name)),
                int(df[col_name].astype(str).str.len().clip(upper=80).max() or 10),
            )
        ws.set_column(col_idx, col_idx, min(max_len + 3, 60))

    # Identificar coluna de status (se houver)
    status_col_idx = None
    for i, c in enumerate(df.columns):
        if c.lower() == "status":
            status_col_idx = i
            break

    # Pintar linhas
    for r in range(len(df)):
        excel_row = r + 2  # 1-based + 1 header row
        status_val = df.iloc[r, status_col_idx] if status_col_idx is not None else ""

        if status_val == STATUS_OK:
            row_fmt = fmt_ok
        elif status_val == STATUS_FALTA_DESCONTAR:
            row_fmt = fmt_critical
        elif status_val in (STATUS_DESCONTOU_MAIS, STATUS_SEM_CONTRACHEQUE):
            row_fmt = fmt_warn
        elif status_val == STATUS_SEM_PLANILHA:
            row_fmt = fmt_neutral
        else:
            row_fmt = fmt_warn

        for c in range(len(df.columns)):
            val = df.iloc[r, c]
            if pd.isna(val):
                val = ""
            ws.write(excel_row, c, val, row_fmt)

    # Congelar primeira linha de dados
    ws.freeze_panes(2, 0)
    if not df.empty:
        ws.autofilter(1, 0, len(df) + 1, len(df.columns) - 1)
