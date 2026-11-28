"""
Importa PDFs de reporte de mantenimiento desde una carpeta a SQLite.

Uso:
  python main.py --carpeta "D:\\ruta\\pdfs" --db "D:\\ruta\\mantenimientos.db"
  python main.py --archivo "D:\\ruta\\reporte.pdf" --db mantenimientos.db

Automatización:
  python process_reportes.py → lee reportes/, importa a SQLite, mueve a repositorio/
  python watch_inbox.py      → vigila carpeta inbox/
  python web_upload.py       → formulario en http://127.0.0.1:8765
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from import_service import default_db_path, import_folder, import_pdf_to_db


def main() -> None:
    ap = argparse.ArgumentParser(description="Importar reportes PDF de mantenimiento a SQLite")
    ap.add_argument("--carpeta", type=Path, help="Carpeta con archivos .pdf")
    ap.add_argument("--archivo", type=Path, help="Un solo PDF")
    ap.add_argument(
        "--db",
        type=Path,
        default=default_db_path(),
        help="Ruta al archivo SQLite (se crea si no existe)",
    )
    args = ap.parse_args()

    if not args.carpeta and not args.archivo:
        ap.error("Indique --carpeta o --archivo")

    if args.archivo:
        if not args.archivo.is_file():
            sys.exit(f"No existe el archivo: {args.archivo}")
        import_pdf_to_db(args.archivo, args.db)

    if args.carpeta:
        import_folder(args.carpeta, args.db)

    print(f"Base de datos: {args.db.resolve()}")


if __name__ == "__main__":
    main()
