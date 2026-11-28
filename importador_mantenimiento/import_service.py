"""Lógica compartida: extraer texto de PDF e insertar/actualizar en SQLite."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Callable

import pdfplumber

from db import connect, init_schema, upsert_mantenimiento
from parse_reporte import parse_report_text

LogFn = Callable[[str], None]


def default_db_path() -> Path:
    return Path(__file__).resolve().parent / "mantenimientos.db"


def list_pdf_files(folder: Path) -> list[Path]:
    """PDF en la carpeta (solo nivel superior), sin importar mayúsculas en la extensión."""
    if not folder.is_dir():
        return []
    return sorted(
        p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"
    )


def extraer_texto_pdf(ruta: Path) -> str:
    partes: list[str] = []
    with pdfplumber.open(str(ruta)) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            partes.append(t)
    return "\n".join(partes)


def procesar_archivo(conn, ruta: Path, log: LogFn | None = None) -> str:
    """Parsea un PDF y hace upsert. Devuelve el serial detectado."""
    log = log or (lambda m: print(m, flush=True))
    texto = extraer_texto_pdf(ruta)
    if not texto.strip():
        log(f"[AVISO] Sin texto extraíble: {ruta} (¿PDF escaneado?)")
    fila = parse_report_text(texto, ruta.name)
    upsert_mantenimiento(conn, fila)
    serial = fila.get("serial") or "?"
    log(f"OK  {ruta.name}  serial={serial}")
    return str(serial)


def import_pdf_to_db(pdf_path: Path, db_path: Path | None = None, log: LogFn | None = None) -> str:
    """Abre la BD, asegura esquema e importa un PDF. Devuelve serial."""
    db_path = db_path or default_db_path()
    if not pdf_path.is_file():
        raise FileNotFoundError(pdf_path)
    conn = connect(db_path)
    try:
        init_schema(conn)
        return procesar_archivo(conn, pdf_path, log=log)
    finally:
        conn.close()


def import_folder(pdf_dir: Path, db_path: Path | None = None, log: LogFn | None = None) -> None:
    db_path = db_path or default_db_path()
    if not pdf_dir.is_dir():
        raise NotADirectoryError(pdf_dir)
    conn = connect(db_path)
    try:
        init_schema(conn)
        pdfs = list_pdf_files(pdf_dir)
        if not pdfs:
            (log or print)(f"No hay PDFs en {pdf_dir}")
        for p in pdfs:
            try:
                procesar_archivo(conn, p, log=log)
            except Exception as e:
                print(f"ERROR {p.name}: {e}", file=sys.stderr)
    finally:
        conn.close()
