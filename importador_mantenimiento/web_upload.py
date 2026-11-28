"""
Mini servidor web: sube un PDF y lo importa a SQLite.

Uso:
  python web_upload.py
  Abra en el navegador: http://127.0.0.1:8765

Requisito: pip install flask
"""

from __future__ import annotations

import argparse
import sys
import uuid
from pathlib import Path

try:
    from flask import Flask, flash, redirect, render_template_string, request, url_for
except ImportError:
    print("Instale flask: python -m pip install flask", file=sys.stderr)
    sys.exit(1)

from import_service import default_db_path, import_pdf_to_db

PAGE = """
<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>Importar reporte de mantenimiento</title>
  <style>
    body { font-family: system-ui, sans-serif; max-width: 520px; margin: 2rem auto; padding: 0 1rem; }
    h1 { font-size: 1.25rem; }
    .msg { padding: 0.75rem; border-radius: 8px; margin: 1rem 0; }
    .ok { background: #e8f5e9; color: #1b5e20; }
    .err { background: #ffebee; color: #b71c1c; }
    button { padding: 0.5rem 1rem; cursor: pointer; }
    code { font-size: 0.9rem; }
  </style>
</head>
<body>
  <h1>Subir PDF de mantenimiento</h1>
  <p>El archivo se guarda temporalmente, se importa a <code>mantenimientos.db</code> y se elimina.</p>
  {% with messages = get_flashed_messages(with_categories=true) %}
    {% for cat, msg in messages %}
      <div class="msg {{ cat }}">{{ msg }}</div>
    {% endfor %}
  {% endwith %}
  <form method="post" action="{{ url_for('upload') }}" enctype="multipart/form-data">
    <input type="file" name="file" accept=".pdf,application/pdf" required />
    <p><button type="submit">Importar a la base de datos</button></p>
  </form>
</body>
</html>
"""


def create_app(db_path: Path, upload_dir: Path) -> Flask:
    app = Flask(__name__)
    app.secret_key = "mantenimientos-local-" + uuid.uuid4().hex
    upload_dir.mkdir(parents=True, exist_ok=True)

    @app.get("/")
    def index():
        return render_template_string(PAGE)

    @app.post("/upload")
    def upload():
        f = request.files.get("file")
        if not f or not f.filename:
            flash("Seleccione un archivo PDF.", "err")
            return redirect(url_for("index"))
        if not f.filename.lower().endswith(".pdf"):
            flash("Solo se aceptan archivos .pdf", "err")
            return redirect(url_for("index"))
        safe = Path(f.filename).name
        tmp = upload_dir / f"{uuid.uuid4().hex}_{safe}"
        try:
            f.save(str(tmp))
            serial = import_pdf_to_db(tmp, db_path)
            flash(f"Importado correctamente. Serial: {serial}", "ok")
        except Exception as e:
            flash(f"Error al importar: {e}", "err")
        finally:
            if tmp.is_file():
                try:
                    tmp.unlink()
                except OSError:
                    pass
        return redirect(url_for("index"))

    return app


def main() -> None:
    root = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(description="Servidor web para subir PDFs a SQLite")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--db", type=Path, default=default_db_path())
    ap.add_argument(
        "--upload-temp",
        type=Path,
        default=root / "upload_tmp",
        help="Carpeta temporal para subidas",
    )
    args = ap.parse_args()

    app = create_app(args.db, args.upload_temp)
    print(f"Abra: http://{args.host}:{args.port}", flush=True)
    print(f"Base de datos: {args.db.resolve()}", flush=True)
    app.run(host=args.host, port=args.port, debug=False)


if __name__ == "__main__":
    main()
