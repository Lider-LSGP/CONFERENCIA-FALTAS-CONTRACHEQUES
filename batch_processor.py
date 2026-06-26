"""
Processamento em lote (paralelo) dos contracheques PDF.

Pensado para escalar até milhares de PDFs sem travar a UI do Streamlit:
  • Usa multiprocessing (Pool) para paralelizar parsing CPU-bound.
  • Lê PDFs direto do ZIP em memória — não extrai para disco.
  • Permite callback de progresso (para tqdm/streamlit progress bar).
"""
from __future__ import annotations

import io
import os
import zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from typing import Callable, Optional

from pdf_parser import ContrachequeInfo, parse_contracheque


def _worker(args):
    pdf_bytes, filename = args
    return parse_contracheque(pdf_bytes, filename)


def list_pdfs_in_zip(zip_bytes: bytes) -> list[str]:
    """Lista os PDFs dentro de um ZIP (sem extrair)."""
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        return [
            n for n in zf.namelist()
            if n.lower().endswith(".pdf") and not n.startswith("__MACOSX/")
        ]


def process_zip(
    zip_bytes: bytes,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    max_workers: Optional[int] = None,
) -> list[ContrachequeInfo]:
    """
    Processa todos os PDFs de um ZIP em paralelo.

    Args:
        zip_bytes: conteúdo binário do ZIP.
        progress_callback: função (done, total, filename) chamada a cada PDF.
        max_workers: número de processos. None → auto (até 4 para evitar overhead).

    Returns:
        lista de ContrachequeInfo.
    """
    if max_workers is None:
        # Streamlit Cloud tem CPU limitada. Usar até 4 processos.
        max_workers = min(4, os.cpu_count() or 2)

    # Carregar todos os PDFs do zip em memória primeiro (uma vez)
    items = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        for name in zf.namelist():
            if name.lower().endswith(".pdf") and not name.startswith("__MACOSX/"):
                with zf.open(name) as f:
                    items.append((f.read(), os.path.basename(name)))

    total = len(items)
    results: list[ContrachequeInfo] = []

    if total == 0:
        return results

    # Para volumes pequenos, sequencial é mais rápido (evita overhead de IPC)
    if total < 30 or max_workers <= 1:
        for i, item in enumerate(items, start=1):
            results.append(_worker(item))
            if progress_callback:
                progress_callback(i, total, item[1])
        return results

    # Paralelo
    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        # submit em lote
        future_to_name = {executor.submit(_worker, it): it[1] for it in items}
        done = 0
        for fut in as_completed(future_to_name):
            done += 1
            try:
                results.append(fut.result())
            except Exception as exc:
                fname = future_to_name[fut]
                results.append(
                    ContrachequeInfo(
                        arquivo=fname,
                        erro=f"Erro no worker: {exc}",
                        parse_ok=False,
                    )
                )
            if progress_callback:
                progress_callback(done, total, future_to_name[fut])

    return results


def process_pdf_list(
    pdf_files: list[tuple[bytes, str]],
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    max_workers: Optional[int] = None,
) -> list[ContrachequeInfo]:
    """
    Processa uma lista de PDFs (já lidos em memória).

    Args:
        pdf_files: lista de tuplas (bytes, filename).
    """
    if max_workers is None:
        max_workers = min(4, os.cpu_count() or 2)

    total = len(pdf_files)
    results: list[ContrachequeInfo] = []
    if total == 0:
        return results

    if total < 30 or max_workers <= 1:
        for i, item in enumerate(pdf_files, start=1):
            results.append(_worker(item))
            if progress_callback:
                progress_callback(i, total, item[1])
        return results

    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        future_to_name = {executor.submit(_worker, it): it[1] for it in pdf_files}
        done = 0
        for fut in as_completed(future_to_name):
            done += 1
            try:
                results.append(fut.result())
            except Exception as exc:
                fname = future_to_name[fut]
                results.append(
                    ContrachequeInfo(arquivo=fname, erro=f"Erro: {exc}", parse_ok=False)
                )
            if progress_callback:
                progress_callback(done, total, future_to_name[fut])

    return results
