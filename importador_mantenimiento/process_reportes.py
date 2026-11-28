"""
Procesa todos los PDF en la carpeta 'reportes': los importa a SQLite y los mueve a 'repositorio'.

Flujo:
  1. Guarde o copie PDFs nuevos en la carpeta reportes/
  2. Ejecute: python process_reportes.py
  3. Cada archivo importado con éxito se mueve a repositorio/ (si falla, permanece en reportes/)

Uso:
  python process_reportes.py
  python process_reportes.py --reportes "D:\\...\reportes" --repositorio "D:\\...\repositorio"
"""

from __future__ import annotations

import argparse
import shutil
import sys
import uuid
from pathlib import Path

from db import connect, init_schema
from import_service import default_db_path, list_pdf_files, procesar_archivo


def _destino_unico(repositorio: Path, nombre_original: str) -> Path:
    """Evita sobrescribir si ya existe un PDF con el mismo nombre."""
    repositorio.mkdir(parents=True, exist_ok=True)
    dest = repositorio / nombre_original
    if not dest.exists():
        return dest
    p = Path(nombre_original)
    stem, suf = p.stem, p.suffix
    for i in range(1, 10_000):
        cand = repositorio / f"{stem}_{i}{suf}"
        if not cand.exists():
            return cand
    return repositorio / f"{stem}_{uuid.uuid4().hex}{suf}"


def main() -> None:
    root = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(
        description="Importar PDFs desde reportes/ a la BD y archivar en repositorio/"
    )
    ap.add_argument("--reportes", type=Path, default=root / "reportes", help="Entrada: PDFs pendientes")
    ap.add_argument(
        "--repositorio",
        type=Path,
        default=root / "repositorio",
        help="Salida: PDFs ya procesados",
    )
    ap.add_argument("--db", type=Path, default=default_db_path(), help="SQLite mantenimientos.db")
    args = ap.parse_args()

    entrada: Path = args.reportes
    repositorio_dir: Path = args.repositorio

    if entrada.resolve() == repositorio_dir.resolve():
        print(
            "Error: --reportes y --repositorio no pueden ser la misma carpeta.",
            file=sys.stderr,
            flush=True,
        )
        sys.exit(1)

    entrada.mkdir(parents=True, exist_ok=True)
    repositorio_dir.mkdir(parents=True, exist_ok=True)

    pdfs = list_pdf_files(entrada)
    if not pdfs:
        print(f"No hay PDFs en {entrada.resolve()}", flush=True)
        print(f"Base de datos: {args.db.resolve()}", flush=True)
        return

    conn = connect(args.db)
    try:
        init_schema(conn)
        ok = 0
        for pdf in pdfs:
            try:
                procesar_archivo(conn, pdf)
                dest = _destino_unico(repositorio_dir, pdf.name)
                shutil.move(str(pdf), str(dest))
                print(f"  -> movido a {dest.name}", flush=True)
                ok += 1
            except Exception as e:
                print(f"ERROR {pdf.name}: {e} (no se movió)", file=sys.stderr, flush=True)
        print(f"Procesados OK: {ok}/{len(pdfs)}", flush=True)
    finally:
        conn.close()

    print(f"Base de datos: {args.db.resolve()}", flush=True)


if __name__ == "__main__":
    main()
