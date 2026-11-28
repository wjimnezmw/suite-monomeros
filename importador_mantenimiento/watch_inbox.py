"""
Vigila una carpeta y, cuando aparece un PDF nuevo (o se modifica), lo importa a SQLite.

Uso:
  python watch_inbox.py
  python watch_inbox.py --carpeta "D:\\Reportes\\inbox" --db mantenimientos.db

Deje esta ventana abierta; copie o guarde PDFs en la carpeta vigilada.
Requisito: pip install watchdog
"""

from __future__ import annotations

import argparse
import sys
import threading
import time
from pathlib import Path

try:
    from watchdog.events import FileSystemEventHandler
    from watchdog.observers import Observer
except ImportError:
    print("Instale watchdog: python -m pip install watchdog", file=sys.stderr)
    sys.exit(1)

from import_service import default_db_path, import_pdf_to_db


def _wait_file_ready(path: Path, timeout: float = 30.0) -> bool:
    """Espera a que el archivo exista y el tamaño se estabilice (copia en curso)."""
    deadline = time.monotonic() + timeout
    prev = -1
    stable = 0
    while time.monotonic() < deadline:
        if not path.is_file():
            time.sleep(0.15)
            continue
        try:
            size = path.stat().st_size
        except OSError:
            time.sleep(0.15)
            continue
        if size > 0 and size == prev:
            stable += 1
            if stable >= 2:
                return True
        else:
            stable = 0
        prev = size
        time.sleep(0.2)
    return path.is_file() and path.stat().st_size > 0


class PdfHandler(FileSystemEventHandler):
    def __init__(self, db_path: Path, inbox: Path) -> None:
        super().__init__()
        self.db_path = db_path
        self.inbox = inbox.resolve()
        self._lock = threading.Lock()
        self._recent: dict[str, float] = {}
        self._cooldown = 2.0

    def _should_process(self, path: Path) -> bool:
        if path.suffix.lower() != ".pdf":
            return False
        try:
            path.resolve().relative_to(self.inbox)
        except ValueError:
            return False
        key = str(path.resolve())
        now = time.monotonic()
        if now - self._recent.get(key, 0) < self._cooldown:
            return False
        self._recent[key] = now
        # limpiar entradas viejas
        cutoff = now - 60.0
        self._recent = {k: v for k, v in self._recent.items() if v > cutoff}
        return True

    def _run_import(self, path: Path) -> None:
        if not self._should_process(path):
            return
        with self._lock:
            if not _wait_file_ready(path):
                print(f"[watch] Archivo no listo a tiempo: {path}", flush=True)
                return
            try:
                import_pdf_to_db(path, self.db_path)
            except Exception as e:
                print(f"[watch] ERROR {path.name}: {e}", flush=True)

    def on_created(self, event):  # type: ignore[override]
        if event.is_directory:
            return
        self._run_import(Path(event.src_path))

    def on_modified(self, event):  # type: ignore[override]
        if event.is_directory:
            return
        self._run_import(Path(event.src_path))


def main() -> None:
    root = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(description="Vigilar carpeta e importar PDFs nuevos a SQLite")
    ap.add_argument(
        "--carpeta",
        type=Path,
        default=root / "inbox",
        help="Carpeta a vigilar (se crea si no existe)",
    )
    ap.add_argument("--db", type=Path, default=default_db_path(), help="Ruta a mantenimientos.db")
    args = ap.parse_args()

    inbox = args.carpeta
    inbox.mkdir(parents=True, exist_ok=True)

    handler = PdfHandler(args.db, inbox)
    observer = Observer()
    observer.schedule(handler, str(inbox), recursive=False)
    observer.start()
    print(f"Vigilando: {inbox.resolve()}", flush=True)
    print(f"Base de datos: {args.db.resolve()}", flush=True)
    print("Copie aquí los PDF de mantenimiento. Ctrl+C para salir.", flush=True)
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
    observer.join(timeout=5)


if __name__ == "__main__":
    main()
