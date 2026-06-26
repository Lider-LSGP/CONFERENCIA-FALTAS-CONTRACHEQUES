"""
Módulo de comparação entre ocorrências (planilha) e descontos (contracheques).

Lógica:
  • Para cada colaborador (CPF), conta as FALTAS INJUSTIFICADAS lançadas
    na planilha dentro do período de competência (21 do mês anterior → 20 do mês).
  • Compara com a quantidade de "DIAS FALTAS" descontados no contracheque do mês.
  • Aponta divergências: faltas lançadas que não foram descontadas (ou descontadas
    a menor) e contracheques com desconto sem lastro na planilha.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

import pandas as pd

from spreadsheet_parser import (
    filter_faltas_injustificadas,
    filter_periodo,
    format_cpf,
)


# ---------------------------------------------------------------------------
# Resultado da comparação por colaborador
# ---------------------------------------------------------------------------
@dataclass
class LinhaComparacao:
    cpf_digits: str
    cpf: str
    nome: str
    empresa: Optional[str]
    posto: Optional[str]
    faltas_planilha_qtd: int
    faltas_planilha_dias: list
    faltas_planilha_dias_str: str
    dias_faltas_contracheque_qtd: float
    dias_faltas_contracheque_valor: float
    dias_faltas_dsr_qtd: float
    dias_faltas_dsr_valor: float
    diferenca_dias: float
    status: str
    contracheque_arquivo: Optional[str]
    observacoes: str


STATUS_OK = "✅ OK - Faltas batem"
STATUS_FALTA_DESCONTAR = "🚨 FALTA NÃO DESCONTADA"
STATUS_DESCONTOU_MAIS = "⚠️ Descontou MAIS do que a planilha"
STATUS_SEM_CONTRACHEQUE = "📂 Sem contracheque"
STATUS_SEM_PLANILHA = "ℹ️ Desconto sem lançamento"


# ---------------------------------------------------------------------------
# Função principal de comparação
# ---------------------------------------------------------------------------
def comparar(
    df_planilha: pd.DataFrame,
    contracheques: list,        # list[ContrachequeInfo]
    mes_competencia: int,
    ano_competencia: int,
) -> tuple[pd.DataFrame, dict]:
    """
    Compara faltas lançadas na planilha vs. faltas descontadas nos contracheques.

    Args:
        df_planilha: DataFrame já NORMALIZADO (via normalize_dataframe).
        contracheques: lista de ContrachequeInfo.
        mes_competencia: mês de referência do contracheque (1-12).
        ano_competencia: ano de referência.

    Returns:
        (df_resultado, resumo): DataFrame de divergências e dict de resumo.
    """
    # 1) Filtrar faltas injustificadas dentro do período de competência
    faltas = filter_faltas_injustificadas(df_planilha)
    faltas_periodo = filter_periodo(faltas, mes_competencia, ano_competencia)

    # 2) Agrupar por CPF — contar dias e listar datas
    grupo = (
        faltas_periodo
        .dropna(subset=["cpf_digits"])
        .groupby("cpf_digits")
        .agg(
            nome=("colaborador", "first"),
            empresa=("empresa", "first") if "empresa" in faltas_periodo.columns else ("colaborador", "first"),
            posto=("posto", "first") if "posto" in faltas_periodo.columns else ("colaborador", "first"),
            qtd_dias=("data_ocorrencia", "count"),
            datas=("data_ocorrencia", lambda x: sorted(set(x.dt.strftime("%d/%m/%Y").tolist()))),
            dias_descontado_planilha=("dias_descontado", "sum") if "dias_descontado" in faltas_periodo.columns else ("data_ocorrencia", "count"),
        )
    )

    # 3) Indexar contracheques por CPF
    ch_by_cpf = {}
    for ch in contracheques:
        if ch.cpf_digits:
            # Se houver duplicatas, manter o último parse
            ch_by_cpf[ch.cpf_digits] = ch

    # 4) Construir relatório linha a linha
    linhas = []
    cpfs_processados = set()

    # 4a) Cada colaborador com faltas na planilha
    for cpf_dig, row in grupo.iterrows():
        cpfs_processados.add(cpf_dig)
        ch = ch_by_cpf.get(cpf_dig)
        if ch is None:
            linhas.append(
                LinhaComparacao(
                    cpf_digits=cpf_dig,
                    cpf=format_cpf(cpf_dig) or cpf_dig,
                    nome=row["nome"],
                    empresa=row.get("empresa"),
                    posto=row.get("posto"),
                    faltas_planilha_qtd=int(row["qtd_dias"]),
                    faltas_planilha_dias=list(row["datas"]),
                    faltas_planilha_dias_str=", ".join(row["datas"]),
                    dias_faltas_contracheque_qtd=0.0,
                    dias_faltas_contracheque_valor=0.0,
                    dias_faltas_dsr_qtd=0.0,
                    dias_faltas_dsr_valor=0.0,
                    diferenca_dias=int(row["qtd_dias"]),
                    status=STATUS_SEM_CONTRACHEQUE,
                    contracheque_arquivo=None,
                    observacoes="Colaborador com faltas registradas mas SEM contracheque correspondente no lote.",
                )
            )
            continue

        diff = float(row["qtd_dias"]) - ch.dias_faltas_qtd
        if abs(diff) < 0.01:
            status = STATUS_OK
            obs = "Quantidade de faltas confere com o contracheque."
        elif diff > 0:
            status = STATUS_FALTA_DESCONTAR
            obs = (
                f"Planilha lançou {int(row['qtd_dias'])} falta(s), mas o contracheque "
                f"descontou apenas {ch.dias_faltas_qtd:g}. Faltam {diff:g} dia(s) a descontar."
            )
        else:
            status = STATUS_DESCONTOU_MAIS
            obs = (
                f"Contracheque descontou {ch.dias_faltas_qtd:g} dia(s), mas planilha "
                f"registra somente {int(row['qtd_dias'])}. Excesso de {abs(diff):g} dia(s)."
            )

        linhas.append(
            LinhaComparacao(
                cpf_digits=cpf_dig,
                cpf=format_cpf(cpf_dig) or cpf_dig,
                nome=ch.nome or row["nome"],
                empresa=row.get("empresa") or ch.empresa,
                posto=row.get("posto"),
                faltas_planilha_qtd=int(row["qtd_dias"]),
                faltas_planilha_dias=list(row["datas"]),
                faltas_planilha_dias_str=", ".join(row["datas"]),
                dias_faltas_contracheque_qtd=ch.dias_faltas_qtd,
                dias_faltas_contracheque_valor=ch.dias_faltas_valor,
                dias_faltas_dsr_qtd=ch.dias_faltas_dsr_qtd,
                dias_faltas_dsr_valor=ch.dias_faltas_dsr_valor,
                diferenca_dias=diff,
                status=status,
                contracheque_arquivo=ch.arquivo,
                observacoes=obs,
            )
        )

    # 4b) Contracheques que descontaram falta mas o colaborador NÃO consta na planilha
    for cpf_dig, ch in ch_by_cpf.items():
        if cpf_dig in cpfs_processados:
            continue
        if ch.dias_faltas_qtd > 0:
            linhas.append(
                LinhaComparacao(
                    cpf_digits=cpf_dig,
                    cpf=format_cpf(cpf_dig) or cpf_dig,
                    nome=ch.nome or "",
                    empresa=ch.empresa,
                    posto=None,
                    faltas_planilha_qtd=0,
                    faltas_planilha_dias=[],
                    faltas_planilha_dias_str="",
                    dias_faltas_contracheque_qtd=ch.dias_faltas_qtd,
                    dias_faltas_contracheque_valor=ch.dias_faltas_valor,
                    dias_faltas_dsr_qtd=ch.dias_faltas_dsr_qtd,
                    dias_faltas_dsr_valor=ch.dias_faltas_dsr_valor,
                    diferenca_dias=-ch.dias_faltas_qtd,
                    status=STATUS_SEM_PLANILHA,
                    contracheque_arquivo=ch.arquivo,
                    observacoes="Contracheque descontou falta sem lançamento correspondente na planilha (no período).",
                )
            )

    # 5) Montar DataFrame final
    df_out = pd.DataFrame([linha.__dict__ for linha in linhas])

    if df_out.empty:
        df_out = pd.DataFrame(columns=[
            "cpf_digits", "cpf", "nome", "empresa", "posto",
            "faltas_planilha_qtd", "faltas_planilha_dias_str",
            "dias_faltas_contracheque_qtd", "dias_faltas_contracheque_valor",
            "dias_faltas_dsr_qtd", "dias_faltas_dsr_valor",
            "diferenca_dias", "status", "contracheque_arquivo", "observacoes",
        ])

    # 6) Resumo
    resumo = {
        "total_colaboradores_planilha": int(grupo.shape[0]),
        "total_contracheques": len(contracheques),
        "total_divergencias": int((df_out["status"] != STATUS_OK).sum()) if not df_out.empty else 0,
        "faltas_nao_descontadas": int((df_out["status"] == STATUS_FALTA_DESCONTAR).sum()) if not df_out.empty else 0,
        "descontou_mais": int((df_out["status"] == STATUS_DESCONTOU_MAIS).sum()) if not df_out.empty else 0,
        "sem_contracheque": int((df_out["status"] == STATUS_SEM_CONTRACHEQUE).sum()) if not df_out.empty else 0,
        "desconto_sem_planilha": int((df_out["status"] == STATUS_SEM_PLANILHA).sum()) if not df_out.empty else 0,
        "ok": int((df_out["status"] == STATUS_OK).sum()) if not df_out.empty else 0,
    }

    return df_out, resumo
