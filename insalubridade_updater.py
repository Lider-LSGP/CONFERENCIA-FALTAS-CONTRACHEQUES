"""
Módulo 2 (v5) — Planilha SEDU de Insalubridade
===============================================

Aceita DOIS formatos de relatório de ocorrências:

  A) RELATÓRIO SINTÉTICO (23 colunas)
     ParceiroID(=matrícula) | Nome Funcionário | ... | Posto de Trabalho |
     Data Início | Dias Afastamento | Data Fim | ...
     → Join preferencial por MATRÍCULA (coluna "Código" do contracheque).

  B) RELATÓRIO SIMPLIFICADO (7 colunas)
     Nome do Ausente | INSAL. | Tipo Ocorrência | Cobertura | Escala |
     Posto de Trabalho | Data
     → Sem matrícula: join por nome; Data = início=fim (1 dia por linha),
       consolidado na aba Resumida.

O app detecta o formato automaticamente pelo cabeçalho.

Saída (Excel com 4 abas): Detalhada, Resumida, A Revisar, Resumo.
"""
from __future__ import annotations

import io
import re
import unicodedata
from typing import Optional

import pandas as pd

# Mapa oficial posto -> município (verificado). Prioridade sobre inferência.
try:
    from postos_map import POSTO_MUNICIPIO_OFICIAL
except ImportError:
    POSTO_MUNICIPIO_OFICIAL = {}


# ---------------------------------------------------------------------------
# Normalização de texto
# ---------------------------------------------------------------------------
def normalize_text(s: Optional[str]) -> str:
    """Upper, sem acento, sem espaços duplicados."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    s = str(s).strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip()


normalize_name = normalize_text


def _safe_str(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


# ---------------------------------------------------------------------------
# Municípios do Espírito Santo + bairros (fallback de inferência por nome)
# ---------------------------------------------------------------------------
_MUNICIPIOS_ES = [
    "VITORIA", "VILA VELHA", "SERRA", "CARIACICA", "VIANA", "GUARAPARI",
    "CACHOEIRO DE ITAPEMIRIM", "LINHARES", "SAO MATEUS", "COLATINA",
    "ARACRUZ", "NOVA VENECIA", "BARRA DE SAO FRANCISCO", "SANTA MARIA DE JETIBA",
    "CONCEICAO DA BARRA", "SAO GABRIEL DA PALHA", "VENDA NOVA DO IMIGRANTE",
    "JAGUARE", "MONTANHA", "MIMOSO DO SUL", "DOMINGOS MARTINS",
    "AFONSO CLAUDIO", "ANCHIETA", "PIUMA", "ITAPEMIRIM", "MARATAIZES",
    "CASTELO", "ALEGRE", "ALFREDO CHAVES", "ALTO RIO NOVO", "APIACA",
    "ATILIO VIVACQUA", "BAIXO GUANDU", "BOA ESPERANCA", "BOM JESUS DO NORTE",
    "BREJETUBA", "CONCEICAO DO CASTELO", "DIVINO DE SAO LOURENCO",
    "DORES DO RIO PRETO", "ECOPORANGA", "FUNDAO", "GOVERNADOR LINDENBERG",
    "GUACUI", "IBATIBA", "IBIRACU", "IBITIRAMA", "ICONHA", "IRUPI",
    "ITAGUACU", "ITARANA", "IUNA", "JERONIMO MONTEIRO", "JOAO NEIVA",
    "LARANJA DA TERRA", "MANTENOPOLIS", "MARECHAL FLORIANO", "MARILANDIA",
    "MUCURICI", "MUNIZ FREIRE", "MUQUI", "PANCAS", "PEDRO CANARIO",
    "PINHEIROS", "PONTO BELO", "PRESIDENTE KENNEDY", "RIO BANANAL",
    "RIO NOVO DO SUL", "SANTA LEOPOLDINA", "SANTA TERESA",
    "SAO DOMINGOS DO NORTE", "SAO JOSE DO CALCADO", "SAO ROQUE DO CANAA",
    "SOORETAMA", "VARGEM ALTA", "VILA PAVAO", "VILA VALERIO",
    "AGUA DOCE DO NORTE", "AGUIA BRANCA",
]

_BAIRROS_PARA_MUNICIPIO = {
    "CARAPINA": "SERRA", "LARANJEIRAS": "SERRA", "JACARAIPE": "SERRA",
    "NOVA ALMEIDA": "SERRA", "CIVIT": "SERRA", "MANGUINHOS": "SERRA",
    "JARDIM LIMOEIRO": "SERRA", "SERRA DOURADA": "SERRA",
    "FLEXAL": "CARIACICA", "CAMPO GRANDE": "CARIACICA", "ITACIBA": "CARIACICA",
    "PORTO DE SANTANA": "CARIACICA", "JARDIM AMERICA": "CARIACICA",
    "NOVA CARIACICA": "CARIACICA", "VILA MERLO": "CARIACICA",
    "SAO CONRADO": "CARIACICA", "NOVO HORIZONTE": "CARIACICA",
    "CAMBURI": "VITORIA", "JARDIM CAMBURI": "VITORIA", "GOIABEIRAS": "VITORIA",
    "PRAIA DO CANTO": "VITORIA", "ILHA DO BOI": "VITORIA", "MARUIPE": "VITORIA",
    "BENTO FERREIRA": "VITORIA", "SANTA MARTHA": "VITORIA",
    "PRAIA DA COSTA": "VILA VELHA", "ITAPARICA": "VILA VELHA",
    "ITAPUA": "VILA VELHA", "GLORIA": "VILA VELHA",
    "COQUEIRAL DE ITAPARICA": "VILA VELHA", "JOCKEY DE ITAPARICA": "VILA VELHA",
    "SOTECO": "VILA VELHA", "COBRILANDIA": "VILA VELHA", "BARRA DO JUCU": "VILA VELHA",
    "DIVINO ESPIRITO SANTO": "VILA VELHA", "ALEIXO": "VILA VELHA",
    "MARCILIO DE NORONHA": "VIANA", "VILA BETHANIA": "VIANA",
    "MEAIPE": "GUARAPARI", "SETEIBA": "GUARAPARI", "MUQUICABA": "GUARAPARI",
    "FERNANDES FIGUEIREDO": "CACHOEIRO DE ITAPEMIRIM",
    "ILHA DA LUZ": "CACHOEIRO DE ITAPEMIRIM",
    "REGENCIA": "LINHARES", "PONTAL DO IPIRANGA": "LINHARES",
    "VILA DO CEDRO": "LINHARES",
}

_ALIAS_MAP: dict[str, str] = {m: m for m in _MUNICIPIOS_ES}
_ALIAS_MAP.update(_BAIRROS_PARA_MUNICIPIO)
_ALIAS_REGEXES = sorted(
    ((re.compile(rf"\b{re.escape(alias)}\b"), canon) for alias, canon in _ALIAS_MAP.items()),
    key=lambda t: -len(t[1]),
)


# ---------------------------------------------------------------------------
# Leitura robusta de Excel
# ---------------------------------------------------------------------------
def _read_any_excel(file_bytes: bytes) -> pd.DataFrame:
    df = None
    for engine in ("xlrd", "openpyxl", "calamine"):
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), engine=engine, header=None)
            break
        except Exception:
            continue
    if df is None:
        raise RuntimeError("Não foi possível ler o relatório de ocorrências.")
    return df


# ---------------------------------------------------------------------------
# Leitura unificada dos DOIS formatos de relatório
# ---------------------------------------------------------------------------
def read_relatorio_ocorrencias(file_bytes: bytes) -> tuple[pd.DataFrame, dict]:
    """
    Lê o relatório de ocorrências (Sintético ou Simplificado) e devolve um
    DataFrame normalizado com colunas padronizadas:

        nome, matricula, posto, data_ini, data_fim

    Linhas sem data de fim recebem data_fim = data_ini (caso do Simplificado).

    Returns:
        (df_norm, meta)  — meta traz formato, título, período e contagens.
    """
    raw = _read_any_excel(file_bytes)

    # Localizar linha de cabeçalho procurando por marcadores dos dois formatos
    header_idx = None
    formato = None
    for i in range(min(12, len(raw))):
        vals = [normalize_text(v) for v in raw.iloc[i].tolist()]
        joined = "|".join(vals)
        if "PARCEIROID" in joined or "NOME FUNCIONARIO" in joined:
            header_idx, formato = i, "sintetico"
            break
        if "NOME DO AUSENTE" in joined:
            header_idx, formato = i, "simplificado"
            break
    if header_idx is None:
        raise ValueError(
            "Não reconheci o formato do relatório. Esperado: 'Relatório Sintético' "
            "(com PARCEIROID/NOME FUNCIONÁRIO) ou 'Simplificado' (com NOME DO AUSENTE)."
        )

    header = [normalize_text(c) or f"col_{j}" for j, c in enumerate(raw.iloc[header_idx].tolist())]
    df = raw.iloc[header_idx + 1:].copy()
    df.columns = header
    df = df.dropna(how="all").reset_index(drop=True)

    # Metadados: título e período das primeiras linhas
    meta = {"formato": formato}
    for i in range(header_idx):
        cell = _safe_str(raw.iat[i, 0])
        cu = cell.upper()
        if "FALTAS" in cu or "OCORRÊNCIAS" in cu or "OCORRENCIAS" in cu:
            meta.setdefault("titulo", cell)
        if "PERÍODO" in cu or "PERIODO" in cu:
            meta.setdefault("periodo", cell)

    def col(*cands):
        for cand in cands:
            for h in df.columns:
                if h == cand:
                    return h
            for h in df.columns:
                if cand in h:
                    return h
        return None

    if formato == "sintetico":
        c_nome = col("NOME FUNCIONARIO", "NOME DO FUNCIONARIO", "NOME")
        c_matr = col("PARCEIROID", "PARCEIRO ID", "MATRICULA")
        c_posto = col("POSTO DE TRABALHO", "POSTO TRABALHO")
        c_ini = col("DATA INICIO")
        c_fim = col("DATA FIM")
        c_oc = col("DATA OCORRENCIA")  # fallback
    else:  # simplificado
        c_nome = col("NOME DO AUSENTE", "NOME")
        c_matr = None
        c_posto = col("POSTO DE TRABALHO", "POSTO")
        c_ini = col("DATA")
        c_fim = None
        c_oc = None

    if c_nome is None or c_posto is None:
        raise ValueError("Não encontrei as colunas de Nome e Posto de Trabalho no relatório.")

    out = pd.DataFrame()
    out["nome"] = df[c_nome].apply(_safe_str)
    out["matricula"] = (
        df[c_matr].apply(lambda v: str(int(float(str(v).strip()))) if _safe_str(v).replace(".", "", 1).isdigit() else _safe_str(v))
        if c_matr else None
    )
    out["posto"] = df[c_posto].apply(_safe_str)

    def _parse_dt(v):
        v = _safe_str(v)
        if not v:
            return pd.NaT
        return pd.to_datetime(v, dayfirst=True, errors="coerce")

    out["data_ini"] = df[c_ini].apply(_parse_dt) if c_ini else df[c_oc].apply(_parse_dt)
    if c_fim:
        out["data_fim"] = df[c_fim].apply(_parse_dt)
    else:
        out["data_fim"] = pd.NaT
    out["data_fim"] = out["data_fim"].fillna(out["data_ini"])

    # Descartar linhas sem nome
    out = out[out["nome"] != ""].reset_index(drop=True)

    meta["linhas"] = len(out)
    meta["com_matricula"] = int((out["matricula"].fillna("") != "").sum())
    return out, meta


# ---------------------------------------------------------------------------
# Resolução de município
# ---------------------------------------------------------------------------
def inferir_municipio(posto: Optional[str], municipio_map: Optional[dict] = None) -> tuple[str, bool]:
    """
    Resolve o município a partir do nome do posto.

    1) Match exato no mapa oficial (embutido ou enviado via sidebar).
    2) Inferência por município/bairro no nome.

    Retorna sempre MAIÚSCULO.
    """
    norm = normalize_text(posto)
    if not norm:
        return "⚠️ REVISAR", False

    mapa = municipio_map if municipio_map is not None else POSTO_MUNICIPIO_OFICIAL
    hit = mapa.get(norm)
    if hit:
        return normalize_text(hit), True

    for rx, canon in _ALIAS_REGEXES:
        if rx.search(norm):
            return canon, True

    return "⚠️ REVISAR", False


def carregar_mapa_municipios(file_bytes: bytes) -> dict:
    """
    Lê planilha de referência (Posto -> Município) enviada pelo usuário e
    devolve {posto_normalizado: MUNICIPIO_MAIUSCULO} mesclado sobre o mapa
    oficial embutido (o upload tem prioridade).
    """
    df = _read_any_excel(file_bytes)

    col_nome = col_mun = None
    start = 0
    for i in range(min(10, len(df))):
        vals = [normalize_text(v) for v in df.iloc[i].tolist()]
        for j, v in enumerate(vals):
            if v == "NOME" or v.startswith("NOME "):
                col_nome = j
            if "MUNICIPIO" in v:
                col_mun = j
        if col_nome is not None and col_mun is not None:
            start = i + 1
            break
    if col_nome is None or col_mun is None:
        col_nome, col_mun, start = 1, 2, 1

    mapa = dict(POSTO_MUNICIPIO_OFICIAL)
    for i in range(start, len(df)):
        nome = normalize_text(df.iat[i, col_nome])
        mun = normalize_text(df.iat[i, col_mun])
        if nome and mun:
            mapa[nome] = mun
    return mapa


# ---------------------------------------------------------------------------
# Consolidação de períodos: "01-15/10, 17-18/10, 20/10"
# ---------------------------------------------------------------------------
def consolidar_periodos(datas: list[pd.Timestamp]) -> str:
    clean = sorted({pd.Timestamp(d).normalize() for d in datas if pd.notna(d)})
    if not clean:
        return ""
    grupos: list[list[pd.Timestamp]] = [[clean[0]]]
    for d in clean[1:]:
        if (d - grupos[-1][-1]).days == 1:
            grupos[-1].append(d)
        else:
            grupos.append([d])
    partes = []
    for g in grupos:
        ini, fim = g[0], g[-1]
        if ini == fim:
            partes.append(f"{ini.day:02d}/{ini.month:02d}")
        elif ini.month == fim.month and ini.year == fim.year:
            partes.append(f"{ini.day:02d}-{fim.day:02d}/{ini.month:02d}")
        else:
            partes.append(f"{ini.strftime('%d/%m')}-{fim.strftime('%d/%m')}")
    return ", ".join(partes)


# ---------------------------------------------------------------------------
# Processamento principal
# ---------------------------------------------------------------------------
def filtrar_sedu(df: pd.DataFrame) -> pd.DataFrame:
    """Mantém apenas ocorrências cujo posto comece com 'SEDU'."""
    if "posto" not in df.columns:
        raise ValueError("Coluna de Posto de Trabalho não encontrada.")
    mask = df["posto"].astype(str).apply(normalize_text).str.startswith("SEDU")
    return df[mask].copy()


def processar_ocorrencias_sedu(
    df_ocorrencias: pd.DataFrame,
    contracheques: list,
    municipio_map: Optional[dict] = None,
) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    """
    Gera as tabelas Detalhada e Resumida.

    Args:
        df_ocorrencias: DataFrame NORMALIZADO vindo de read_relatorio_ocorrencias
                        (colunas: nome, matricula, posto, data_ini, data_fim).
        contracheques: lista de ContrachequeInfo (TODOS, sem exceção).
        municipio_map: mapa opcional posto->município (override do embutido).
    """
    df_sedu = filtrar_sedu(df_ocorrencias)

    # Indexar contracheques: por MATRÍCULA (principal), nome (fallback), CPF (extra)
    ch_by_matr: dict[str, object] = {}
    ch_by_name: dict[str, object] = {}
    ch_by_cpf: dict[str, object] = {}
    for ch in contracheques:
        if ch.codigo_func:
            ch_by_matr[str(ch.codigo_func).strip()] = ch
        if ch.nome:
            ch_by_name[normalize_text(ch.nome)] = ch
        if ch.cpf_digits:
            ch_by_cpf[ch.cpf_digits] = ch

    def achar_ch(matr, nome):
        matr = str(matr).strip() if matr else ""
        if matr and matr in ch_by_matr:
            return ch_by_matr[matr], "MATRÍCULA"
        key = normalize_text(nome)
        if key in ch_by_name:
            return ch_by_name[key], "NOME"
        return None, None

    # ---- Aba Detalhada ----
    linhas = []
    for _, row in df_sedu.iterrows():
        posto = str(row.get("posto", "") or "").strip()
        municipio, _mun_ok = inferir_municipio(posto, municipio_map)
        nome = str(row.get("nome", "") or "").strip()
        matr = str(row.get("matricula", "") or "").strip()
        dt_ini, dt_fim = row.get("data_ini"), row.get("data_fim")
        if pd.isna(dt_ini):
            dt_ini = dt_fim
        if pd.isna(dt_fim):
            dt_fim = dt_ini
        dias = int((dt_fim - dt_ini).days) + 1 if pd.notna(dt_ini) and pd.notna(dt_fim) else None

        ch, via = achar_ch(matr, nome)
        if ch is not None and ch.insalubridade_pct is not None:
            insal, status = f"{ch.insalubridade_pct}%", "OK"
        elif ch is not None:
            insal, status = "—", "⚠️ REVISAR"
        else:
            insal, status = "—", "⚠️ REVISAR"

        linhas.append({
            "MUNICÍPIO": municipio,
            "NOME DO AUSENTE": nome,
            "MATRÍCULA": matr,
            "POSTO DE TRABALHO": posto,
            "DATA INICIAL": dt_ini.strftime("%d/%m/%Y") if pd.notna(dt_ini) else "",
            "DATA FINAL": dt_fim.strftime("%d/%m/%Y") if pd.notna(dt_fim) else "",
            "DIAS CORRIDOS": dias,
            "INSAL.": insal,
            "MATCH VIA": via or "—",
            "STATUS": status,
            "_dt_ini": dt_ini,
            "_dt_fim": dt_fim,
            "_mun_ok": _mun_ok,
        })

    df_det = pd.DataFrame(linhas)
    if not df_det.empty:
        df_det = df_det.sort_values(["MUNICÍPIO", "NOME DO AUSENTE", "_dt_ini"]).reset_index(drop=True)

    # ---- Aba Resumida (uma linha por pessoa) ----
    linhas_res = []
    if not df_det.empty:
        chave = ["NOME DO AUSENTE", "MATRÍCULA"]
        for (nome, matr), g in df_det.groupby(chave, dropna=False):
            datas: list[pd.Timestamp] = []
            for _, r in g.iterrows():
                if pd.notna(r["_dt_ini"]) and pd.notna(r["_dt_fim"]):
                    datas.extend(list(pd.date_range(r["_dt_ini"], r["_dt_fim"])))
            periodos = consolidar_periodos(datas)
            total_dias = len(set(datas))
            status = "OK" if (g["STATUS"] == "OK").all() else "⚠️ REVISAR"
            insal_vals = g.loc[g["INSAL."] != "—", "INSAL."].unique()
            insal = insal_vals[0] if len(insal_vals) else "—"
            vias = g["MATCH VIA"].unique().tolist()
            via = vias[0] if vias else "—"

            linhas_res.append({
                "MUNICÍPIO": g["MUNICÍPIO"].iloc[0],
                "NOME DO AUSENTE": nome,
                "MATRÍCULA": matr,
                "POSTO DE TRABALHO": g["POSTO DE TRABALHO"].iloc[0],
                "INSAL.": insal,
                "PERÍODOS": periodos,
                "TOTAL DE DIAS": total_dias,
                "MATCH VIA": via,
                "STATUS": status,
                "_mun_ok": bool(g["_mun_ok"].iloc[0]),
            })
    df_res = pd.DataFrame(linhas_res)
    if not df_res.empty:
        df_res = df_res.sort_values(["MUNICÍPIO", "NOME DO AUSENTE"]).reset_index(drop=True)

    resumo = {
        "total_ocorrencias_sedu": int(len(df_det)),
        "pessoas_unicas": int(df_res.shape[0]) if not df_res.empty else 0,
        "contracheques_total": len(contracheques),
        "contracheques_com_insal": sum(1 for c in contracheques if c.insalubridade_pct is not None),
        "pessoas_ok": int((df_res["STATUS"] == "OK").sum()) if not df_res.empty else 0,
        "pessoas_revisar": int((df_res["STATUS"] == "⚠️ REVISAR").sum()) if not df_res.empty else 0,
        "municipios_nao_identificados": int((~df_det["_mun_ok"]).sum()) if not df_det.empty else 0,
        "municipios_distintos": sorted(df_det["MUNICÍPIO"].unique().tolist()) if not df_det.empty else [],
        "match_por_matricula": int((df_det["MATCH VIA"] == "MATRÍCULA").sum()) if not df_det.empty else 0,
        "match_por_nome": int((df_det["MATCH VIA"] == "NOME").sum()) if not df_det.empty else 0,
    }
    return df_det, df_res, resumo


# ---------------------------------------------------------------------------
# Exportação Excel
# ---------------------------------------------------------------------------
def export_ocorrencias_sedu(
    df_det: pd.DataFrame,
    df_res: pd.DataFrame,
    resumo: dict,
    competencia: str = "",
) -> bytes:
    """Gera o XLSX final: Detalhada, Resumida, A Revisar, Resumo."""
    buf = io.BytesIO()
    import xlsxwriter
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "nan_inf_to_errors": True})

    fmt_title = wb.add_format({
        "bold": True, "font_size": 13, "bg_color": "#0E2A47",
        "font_color": "white", "align": "center", "valign": "vcenter",
    })
    fmt_header = wb.add_format({
        "bold": True, "bg_color": "#BFD7EA", "font_color": "#0E2A47",
        "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True,
    })
    fmt_ok = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#D9EAD3"})
    fmt_rev = wb.add_format({
        "border": 1, "valign": "vcenter", "bg_color": "#FFF2CC", "font_color": "#7A5900",
    })
    fmt_insal = wb.add_format({
        "border": 1, "valign": "vcenter", "align": "center", "bold": True, "bg_color": "#BEE5B0",
    })
    fmt_insal_rev = wb.add_format({
        "border": 1, "valign": "vcenter", "align": "center", "italic": True,
        "bg_color": "#FFC9A8", "font_color": "#7A3700",
    })
    fmt_center = wb.add_format({"border": 1, "valign": "vcenter", "align": "center"})
    fmt_center_ok = wb.add_format({"border": 1, "valign": "vcenter", "align": "center", "bg_color": "#D9EAD3"})
    fmt_center_rev = wb.add_format({"border": 1, "valign": "vcenter", "align": "center", "bg_color": "#FFF2CC", "font_color": "#7A5900"})
    fmt_mun_rev = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFC9A8", "bold": True, "font_color": "#7A3700"})

    def _write_sheet(df: pd.DataFrame, sheet: str, titulo: str, center_cols: tuple = ()):
        ws = wb.add_worksheet(sheet)
        ws.set_zoom(90)
        cols = [c for c in df.columns if not c.startswith("_")]
        n = max(len(cols) - 1, 0)
        if len(cols) > 1:
            ws.merge_range(0, 0, 0, n, titulo, fmt_title)
        else:
            ws.write(0, 0, titulo, fmt_title)
        ws.set_row(0, 26)
        for j, c in enumerate(cols):
            ws.write(2, j, c, fmt_header)
        ws.set_row(2, 22)

        idx_status = cols.index("STATUS") if "STATUS" in cols else None
        idx_insal = cols.index("INSAL.") if "INSAL." in cols else None
        idx_mun = cols.index("MUNICÍPIO") if "MUNICÍPIO" in cols else None

        for i in range(len(df)):
            er = 3 + i
            revisar = idx_status is not None and df.iloc[i, idx_status] != "OK"
            for j, c in enumerate(cols):
                val = df.iloc[i][c]
                if pd.isna(val):
                    val = ""
                base = fmt_rev if revisar else fmt_ok
                if c in center_cols:
                    base = fmt_center_rev if revisar else fmt_center_ok
                if idx_insal is not None and j == idx_insal:
                    base = fmt_insal_rev if revisar else fmt_insal
                if idx_mun is not None and j == idx_mun and val == "⚠️ REVISAR":
                    base = fmt_mun_rev
                ws.write(er, j, val, base)

        for j, c in enumerate(cols):
            max_len = max(len(str(c)), int(df[c].astype(str).str.len().clip(upper=70).max() or 10) if len(df) else 10)
            ws.set_column(j, j, min(max_len + 3, 65))
        ws.freeze_panes(3, 0)
        if len(df):
            ws.autofilter(2, 0, 2 + len(df), len(cols) - 1)

    titulo_sfx = f" — {competencia}" if competencia else ""
    _write_sheet(df_det, "Detalhada", f"FALTAS E COBERTURAS — SEDU (Detalhada){titulo_sfx}",
                 center_cols=("DATA INICIAL", "DATA FINAL", "DIAS CORRIDOS", "MATRÍCULA"))
    _write_sheet(df_res, "Resumida", f"FALTAS E COBERTURAS — SEDU (Resumida){titulo_sfx}",
                 center_cols=("MATRÍCULA", "TOTAL DE DIAS"))

    df_rev = df_res[df_res["STATUS"] != "OK"].copy() if not df_res.empty else df_res.iloc[0:0]
    _write_sheet(df_rev, "A Revisar", f"Pessoas para revisão manual{titulo_sfx}",
                 center_cols=("MATRÍCULA", "TOTAL DE DIAS"))

    ws4 = wb.add_worksheet("Resumo")
    ws4.set_column(0, 0, 52)
    ws4.set_column(1, 1, 30)
    ws4.merge_range(0, 0, 0, 1, f"Resumo do Processamento{titulo_sfx}", fmt_title)
    ws4.set_row(0, 26)
    ws4.write(2, 0, "Métrica", fmt_header)
    ws4.write(2, 1, "Valor", fmt_header)
    linhas_res = [
        ("Ocorrências SEDU", resumo["total_ocorrencias_sedu"]),
        ("Pessoas únicas (aba Resumida)", resumo["pessoas_unicas"]),
        ("Contracheques processados", resumo["contracheques_total"]),
        ("Contracheques com INSAL. detectada", resumo["contracheques_com_insal"]),
        ("Match por MATRÍCULA", resumo["match_por_matricula"]),
        ("Match por NOME", resumo["match_por_nome"]),
        ("Pessoas com INSAL. preenchida", resumo["pessoas_ok"]),
        ("Pessoas para revisar", resumo["pessoas_revisar"]),
        ("Ocorrências com município não identificado", resumo["municipios_nao_identificados"]),
        ("Municípios encontrados", ", ".join(resumo["municipios_distintos"])),
    ]
    for i, (k, v) in enumerate(linhas_res, start=3):
        ws4.write(i, 0, k, fmt_center)
        ws4.write(i, 1, v, fmt_center)
    ws4.set_row(len(linhas_res) + 2, 60)

    wb.close()
    buf.seek(0)
    return buf.getvalue()
