"""
Módulo de leitura e tratamento da planilha de ocorrências.
Suporta XLS (BIFF legado), XLSX e CSV. Usa engines em cascata para máxima robustez.
"""
from __future__ import annotations

import io
import re
import warnings
from typing import Optional, Union

import pandas as pd

warnings.filterwarnings("ignore")


# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------
# Coluna esperada (mapeamento flexível)
COL_ALIASES = {
    "id": ["id", "id ocorrência", "id ocorrencia"],
    "colaborador": ["colaborador:", "colaborador", "nome", "nome colaborador"],
    "cpf": ["cpf:", "cpf", "documento"],
    "tipo_ocorrencia": ["tipo ocorrência:", "tipo ocorrencia:", "tipo ocorrência", "tipo ocorrencia", "tipo"],
    "empresa": ["empresa", "razão social", "razao social"],
    "escala": ["escala trabalho", "escala"],
    "posto": ["posto de trabalho", "posto", "local de trabalho"],
    "medico": ["médico:", "medico:", "médico", "medico"],
    "data_ocorrencia": ["data ocorrência", "data ocorrencia", "data inicio", "data início"],
    "data_fim": ["data fim", "data final"],
    "dias_afastamento": ["dias afastamento", "dias"],
    "dias_descontado": ["dias descontado:", "dias descontado", "dias descontados"],
    "mes": ["mês", "mes"],
    "ano": ["ano"],
    "mes_ano": ["mês/ano", "mes/ano", "competência", "competencia"],
    "tipo_atestado": ["tipo/atestado", "tipo atestado", "atestado"],
}


def _normalize_col(c: str) -> str:
    """Normaliza nome de coluna (lower, sem acentos múltiplos)."""
    return str(c).strip().lower()


def _build_col_map(columns) -> dict:
    """Constrói mapa de alias → coluna real do DataFrame."""
    out = {}
    norm_cols = {_normalize_col(c): c for c in columns}
    for key, aliases in COL_ALIASES.items():
        for alias in aliases:
            if alias in norm_cols:
                out[key] = norm_cols[alias]
                break
    return out


# ---------------------------------------------------------------------------
# Leitura
# ---------------------------------------------------------------------------
def read_spreadsheet(file: Union[str, io.BytesIO, bytes], sheet_name: Optional[str] = None) -> pd.DataFrame:
    """
    Lê uma planilha em qualquer formato (xls/xlsx/csv), tentando engines em cascata.
    """
    if isinstance(file, bytes):
        buf = io.BytesIO(file)
    elif isinstance(file, io.BytesIO):
        buf = file
    else:
        buf = file

    # Detectar extensão se for path
    ext = None
    if isinstance(file, str):
        ext = file.rsplit(".", 1)[-1].lower()

    # Tentar CSV primeiro se extensão indicar
    if ext == "csv":
        if isinstance(buf, io.BytesIO):
            buf.seek(0)
        return pd.read_csv(buf, sep=None, engine="python")

    # Para Excel, tentar engines em ordem: calamine (mais rápido e robusto) → xlrd (xls antigo) → openpyxl (xlsx)
    engines = ["calamine", "xlrd", "openpyxl"]
    last_err = None
    for engine in engines:
        try:
            if isinstance(buf, io.BytesIO):
                buf.seek(0)
            kwargs = {"engine": engine}
            if sheet_name is not None:
                kwargs["sheet_name"] = sheet_name
            return pd.read_excel(buf, **kwargs)
        except Exception as e:
            last_err = e
            continue

    raise RuntimeError(f"Não foi possível abrir a planilha. Último erro: {last_err}")


# ---------------------------------------------------------------------------
# Normalização
# ---------------------------------------------------------------------------
def cpf_to_digits(value) -> Optional[str]:
    """Converte qualquer representação de CPF para apenas dígitos (11 chars, zero-pad)."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    s = re.sub(r"\D", "", str(value))
    if not s:
        return None
    return s.zfill(11)[-11:]  # pega os 11 últimos dígitos (zero-pad se vier int)


def format_cpf(digits: Optional[str]) -> Optional[str]:
    """Formata 11 dígitos como xxx.xxx.xxx-xx."""
    if not digits or len(digits) != 11:
        return digits
    return f"{digits[:3]}.{digits[3:6]}.{digits[6:9]}-{digits[9:]}"


def parse_date_br(value) -> Optional[pd.Timestamp]:
    """Faz parse de data em formato BR (dd/mm/yyyy) ou datetime."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, pd.Timestamp):
        return value
    try:
        return pd.to_datetime(value, dayfirst=True, errors="coerce")
    except Exception:
        return None


def normalize_dataframe(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """
    Normaliza o DataFrame da planilha.

    Returns:
        (df_normalizado, col_map): df com colunas padronizadas (cpf_digits, data_ocorrencia, ...).
    """
    col_map = _build_col_map(df.columns)

    df_norm = pd.DataFrame()
    # Copiar colunas conhecidas para nomes padronizados
    for key, real_col in col_map.items():
        df_norm[key] = df[real_col]

    # Normalizar CPF → digits
    if "cpf" in df_norm.columns:
        df_norm["cpf_digits"] = df_norm["cpf"].apply(cpf_to_digits)
        df_norm["cpf_fmt"] = df_norm["cpf_digits"].apply(format_cpf)

    # Normalizar datas
    for date_col in ("data_ocorrencia", "data_fim"):
        if date_col in df_norm.columns:
            df_norm[date_col] = df_norm[date_col].apply(parse_date_br)

    # Normalizar tipo de ocorrência (uppercase para comparação)
    if "tipo_ocorrencia" in df_norm.columns:
        df_norm["tipo_ocorrencia_upper"] = df_norm["tipo_ocorrencia"].astype(str).str.upper().str.strip()

    # Garantir tipos numéricos
    for num_col in ("dias_afastamento", "dias_descontado", "mes", "ano"):
        if num_col in df_norm.columns:
            df_norm[num_col] = pd.to_numeric(df_norm[num_col], errors="coerce")

    return df_norm, col_map


# ---------------------------------------------------------------------------
# Filtros
# ---------------------------------------------------------------------------
def filter_faltas_injustificadas(df_norm: pd.DataFrame) -> pd.DataFrame:
    """Filtra somente FALTA INJUSTIFICADA."""
    if "tipo_ocorrencia_upper" not in df_norm.columns:
        return df_norm.iloc[0:0]
    return df_norm[df_norm["tipo_ocorrencia_upper"] == "FALTA INJUSTIFICADA"].copy()


def get_periodo_competencia(mes: int, ano: int) -> tuple[pd.Timestamp, pd.Timestamp]:
    """
    Dado o mês/ano da competência do contracheque, retorna o período de apuração
    correspondente: do dia 21 do mês anterior até o dia 20 do próprio mês.

    Exemplo: maio/2026 → 21/04/2026 a 20/05/2026.
    """
    fim = pd.Timestamp(year=ano, month=mes, day=20)
    # Mês anterior
    if mes == 1:
        ini = pd.Timestamp(year=ano - 1, month=12, day=21)
    else:
        ini = pd.Timestamp(year=ano, month=mes - 1, day=21)
    return ini, fim


def filter_periodo(df: pd.DataFrame, mes_competencia: int, ano_competencia: int,
                   col_data: str = "data_ocorrencia") -> pd.DataFrame:
    """Filtra ocorrências dentro do período de competência (21 do mês anterior → 20 do mês)."""
    ini, fim = get_periodo_competencia(mes_competencia, ano_competencia)
    if col_data not in df.columns:
        return df.iloc[0:0]
    mask = (df[col_data] >= ini) & (df[col_data] <= fim)
    return df[mask].copy()
