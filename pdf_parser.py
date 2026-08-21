"""
Módulo de extração de informações dos contracheques em PDF.
Otimizado para processar grandes volumes (centenas/milhares de PDFs).
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field, asdict
from typing import Optional

import pdfplumber


# ---------------------------------------------------------------------------
# Regex pré-compilados (performance)
# ---------------------------------------------------------------------------
# Padrão do nome do arquivo: MM-YYYY-CPF.pdf (CPF com pontos/traço)
RE_FILENAME = re.compile(
    r"^(?P<mes>\d{2})-(?P<ano>\d{4})-(?P<cpf>\d{3}\.\d{3}\.\d{3}-\d{2})\.pdf$",
    re.IGNORECASE,
)

# Linha de funcionário: CÓDIGO NOME CBO DEPT FILIAL
# Ex.: "6491 SUELY MARCIA FERREIRA SILVA 992225 11 1"
RE_LINHA_FUNC = re.compile(
    r"^(?P<codigo>\d{2,6})\s+(?P<nome>[A-ZÁÂÃÀÉÊÍÓÔÕÚÇ ]+?)\s+\d{4,6}\s+\d+\s+\d+\s*$",
    re.MULTILINE,
)

# Linha de DIAS FALTAS (não DSR, não MES ANT) - várias formas
# Formato 1: "[código] DIAS FALTAS  referencia  desconto"
# Formato 2: "DIAS FALTAS  referencia  desconto"
# CRÍTICO: Não casar com "DIAS FALTAS DSR" ou "DIAS FALTAS MES ANT"
RE_DIAS_FALTAS = re.compile(
    r"^(?:\d+\s+)?DIAS\s+FALTAS(?!\s+(?:DSR|MES\s+ANT))\s+(?P<ref>[\d.,]+)\s+(?P<desc>[\d.,]+)\s*$",
    re.MULTILINE,
)

# Faltas do mês anterior (separado, pode ser relevante)
RE_DIAS_FALTAS_ANT = re.compile(
    r"^(?:\d+\s+)?DIAS\s+FALTAS\s+MES\s+ANT\s+(?P<ref>[\d.,]+)\s+(?P<desc>[\d.,]+)\s*$",
    re.MULTILINE,
)

# DSR (reflexo das faltas no descanso semanal remunerado)
RE_DIAS_FALTAS_DSR = re.compile(
    r"^(?:\d+\s+)?DIAS\s+FALTAS\s+DSR\s+(?P<ref>[\d.,]+)\s+(?P<desc>[\d.,]+)\s*$",
    re.MULTILINE,
)

# INSALUBRIDADE (40%, 20%, 10%). Captura também variantes 'INSALUB N% DOENCA/LICNMATERN'.
# CRÍTICO: não casar com 'DIF INSALUBRIDADE MES ANT' (diferença retroativa).
RE_INSALUBRIDADE = re.compile(
    r"^(?:\d+\s+)?INSALUB(?:RIDADE)?\s+(?P<pct>\d{1,3})%",
    re.MULTILINE,
)

# CPF no corpo do PDF (backup)
RE_CPF_CORPO = re.compile(r"\b(\d{3}\.\d{3}\.\d{3}-\d{2})\b")

# Mês de referência no PDF (ex.: "Maio de 2026")
MESES_PT = {
    "janeiro": 1, "fevereiro": 2, "março": 3, "marco": 3, "abril": 4,
    "maio": 5, "junho": 6, "julho": 7, "agosto": 8, "setembro": 9,
    "outubro": 10, "novembro": 11, "dezembro": 12,
}
RE_MES_REF = re.compile(
    r"(?:Mensalista|Mensal)\s+(?P<mes>[A-Za-zçãéê]+)\s+de\s+(?P<ano>\d{4})",
    re.IGNORECASE,
)

# Empresa (linha que termina com LTDA / S.A. / etc, com pelo menos 15 chars)
RE_EMPRESA = re.compile(
    r"^([A-Z][A-ZÁÂÃÀÉÊÍÓÔÕÚÇ&\.\- ]{14,}(?:LTDA|S\.?A\.?|EIRELI|EPP))\s*$",
    re.MULTILINE,
)


# ---------------------------------------------------------------------------
# Dataclass de resultado
# ---------------------------------------------------------------------------
@dataclass
class ContrachequeInfo:
    """Informações extraídas de um contracheque."""
    arquivo: str
    cpf: Optional[str] = None              # CPF formatado (xxx.xxx.xxx-xx)
    cpf_digits: Optional[str] = None       # Apenas dígitos (para join)
    mes_ref: Optional[int] = None          # Mês de referência (1-12)
    ano_ref: Optional[int] = None          # Ano de referência
    nome: Optional[str] = None
    codigo_func: Optional[str] = None
    empresa: Optional[str] = None
    # Faltas (descontadas)
    dias_faltas_qtd: float = 0.0           # Qtd de dias descontados (DIAS FALTAS)
    dias_faltas_valor: float = 0.0         # Valor descontado (R$)
    dias_faltas_dsr_qtd: float = 0.0       # Qtd dias DSR
    dias_faltas_dsr_valor: float = 0.0     # Valor DSR
    dias_faltas_ant_qtd: float = 0.0       # Qtd dias FALTAS MES ANT
    dias_faltas_ant_valor: float = 0.0     # Valor FALTAS MES ANT
    # Insalubridade
    insalubridade_pct: Optional[int] = None  # 20, 40, 10 (percentual)
    # Diagnóstico
    erro: Optional[str] = None
    parse_ok: bool = True

    def to_dict(self) -> dict:
        return asdict(self)


# ---------------------------------------------------------------------------
# Funções utilitárias
# ---------------------------------------------------------------------------
def br_to_float(s: str) -> float:
    """Converte string no formato brasileiro (1.234,56) para float."""
    if not s:
        return 0.0
    s = s.strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_filename(filename: str) -> dict:
    """Extrai CPF, mês e ano do nome do arquivo no padrão MM-YYYY-CPF.pdf."""
    base = filename.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    m = RE_FILENAME.match(base)
    if not m:
        # Tentar achar apenas o CPF formatado no nome
        cpf_match = re.search(r"(\d{3}\.\d{3}\.\d{3}-\d{2})", base)
        if cpf_match:
            return {
                "cpf": cpf_match.group(1),
                "cpf_digits": re.sub(r"\D", "", cpf_match.group(1)),
                "mes": None,
                "ano": None,
            }
        return {"cpf": None, "cpf_digits": None, "mes": None, "ano": None}
    return {
        "cpf": m.group("cpf"),
        "cpf_digits": re.sub(r"\D", "", m.group("cpf")),
        "mes": int(m.group("mes")),
        "ano": int(m.group("ano")),
    }


# ---------------------------------------------------------------------------
# Função principal de parsing
# ---------------------------------------------------------------------------
def parse_contracheque(pdf_bytes: bytes, filename: str) -> ContrachequeInfo:
    """
    Faz o parsing de um único contracheque em PDF.

    Args:
        pdf_bytes: conteúdo binário do PDF.
        filename: nome do arquivo (usado para extrair CPF, mês e ano).

    Returns:
        ContrachequeInfo preenchido.
    """
    info = ContrachequeInfo(arquivo=filename)

    # 1) extrair do filename (fonte primária do CPF)
    fn = parse_filename(filename)
    info.cpf = fn["cpf"]
    info.cpf_digits = fn["cpf_digits"]
    info.mes_ref = fn["mes"]
    info.ano_ref = fn["ano"]

    # 2) extrair texto do PDF
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            # Só precisamos da primeira página (a segunda é cópia)
            page = pdf.pages[0]
            text = page.extract_text() or ""
    except Exception as exc:
        info.erro = f"Erro ao abrir PDF: {exc}"
        info.parse_ok = False
        return info

    if not text.strip():
        info.erro = "PDF sem texto extraível"
        info.parse_ok = False
        return info

    # 3) CPF de backup pelo corpo (se filename não tinha)
    if not info.cpf:
        m = RE_CPF_CORPO.search(text)
        if m:
            info.cpf = m.group(1)
            info.cpf_digits = re.sub(r"\D", "", m.group(1))

    # 4) Mês/ano de referência (preferir o do texto; o do filename é redundante mas backup)
    m_mes = RE_MES_REF.search(text)
    if m_mes:
        mes_nome = m_mes.group("mes").lower()
        if mes_nome in MESES_PT:
            info.mes_ref = MESES_PT[mes_nome]
            info.ano_ref = int(m_mes.group("ano"))

    # 5) Nome do funcionário e código
    m_func = RE_LINHA_FUNC.search(text)
    if m_func:
        info.codigo_func = m_func.group("codigo")
        info.nome = m_func.group("nome").strip()

    # 6) Empresa
    m_emp = RE_EMPRESA.search(text)
    if m_emp:
        info.empresa = m_emp.group(1).strip()

    # 7) Faltas (DIAS FALTAS) - pegar a PRIMEIRA ocorrência apenas
    # O PDF tem duas cópias (canhoto + via funcionário), por isso usamos finditer e first
    m_falta = RE_DIAS_FALTAS.search(text)
    if m_falta:
        info.dias_faltas_qtd = br_to_float(m_falta.group("ref"))
        info.dias_faltas_valor = br_to_float(m_falta.group("desc"))

    m_dsr = RE_DIAS_FALTAS_DSR.search(text)
    if m_dsr:
        info.dias_faltas_dsr_qtd = br_to_float(m_dsr.group("ref"))
        info.dias_faltas_dsr_valor = br_to_float(m_dsr.group("desc"))

    m_ant = RE_DIAS_FALTAS_ANT.search(text)
    if m_ant:
        info.dias_faltas_ant_qtd = br_to_float(m_ant.group("ref"))
        info.dias_faltas_ant_valor = br_to_float(m_ant.group("desc"))

    # 8) Insalubridade (procurar por qualquer variante válida)
    # Percorrer linhas — pular explicitamente as que começam com 'DIF' (diferença
    # de mês anterior, não é a insalubridade vigente).
    for line in text.split("\n"):
        upper = line.upper().strip()
        if "INSALUB" not in upper:
            continue
        # Ignorar diferença retroativa
        if "DIF" in upper[:15] or "DIFN" in upper[:15]:
            continue
        m_ins = RE_INSALUBRIDADE.search(line)
        if m_ins:
            try:
                info.insalubridade_pct = int(m_ins.group("pct"))
                break
            except ValueError:
                pass

    return info


def parse_contracheque_from_path(pdf_path: str) -> ContrachequeInfo:
    """Helper para parsear PDF a partir do caminho."""
    import os
    with open(pdf_path, "rb") as f:
        data = f.read()
    return parse_contracheque(data, os.path.basename(pdf_path))
