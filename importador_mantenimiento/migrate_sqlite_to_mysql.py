"""
Copia filas desde mantenimientos.db (SQLite) hacia MySQL (base mantenimientos, tabla mantenimientos_registros).

Requisito: pip install pymysql

Ejemplo:
  python migrate_sqlite_to_mysql.py --password TU_CLAVE
"""

from __future__ import annotations

import argparse
import sqlite3
import sys
from pathlib import Path

try:
    import pymysql
except ImportError:
    print("Instale pymysql: python -m pip install pymysql", file=sys.stderr)
    sys.exit(1)

# Columnas en SQLite tabla "mantenimientos" (sin id: MySQL autogenera o se resetea)
COLS = [
    "serial",
    "nombre_archivo",
    "fecha_importacion",
    "version_formato",
    "fecha_mantenimiento",
    "operado_por",
    "operado_por_login",
    "responsable_si",
    "responsable_no",
    "responsable_equipo",
    "soporte_tecnico",
    "ciudad",
    "marca",
    "modelo",
    "nombre_equipo",
    "sistema_operativo",
    "tipo_equipo",
    "checklist_tipo_fisico",
    "checklist_tipo_logico",
    "checklist_bloque",
    "checklist_items_json",
    "diagnostico_equipo_funcional_si",
    "diagnostico_equipo_funcional_no",
    "diagnostico_estado_general",
    "recomendaciones",
    "procesador",
    "memoria_ram",
    "slots_memoria",
    "discos_fisicos",
    "smart_salud",
    "particiones",
    "bateria",
    "ultimo_reinicio",
    "observaciones_entrega",
    "certificado_serie",
    "certificado_huella",
    "certificado_vigencia",
    "texto_completo",
]


def main() -> None:
    root = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(description="SQLite -> MySQL (mantenimientos_registros)")
    ap.add_argument(
        "--sqlite",
        type=Path,
        default=root / "mantenimientos.db",
        help="Ruta al archivo SQLite",
    )
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=3306)
    ap.add_argument("--user", default="root")
    ap.add_argument("--password", default="", help="Contraseña de MySQL (root)")
    ap.add_argument("--database", default="mantenimientos")
    args = ap.parse_args()

    if not args.sqlite.is_file():
        sys.exit(f"No existe SQLite: {args.sqlite}")

    sl = sqlite3.connect(str(args.sqlite))
    sl.row_factory = sqlite3.Row
    rows = sl.execute(f"SELECT {', '.join(COLS)} FROM mantenimientos").fetchall()
    sl.close()

    if not rows:
        print("SQLite no tiene filas en mantenimientos. Importe primero con main.py")
        return

    placeholders = ", ".join(["%s"] * len(COLS))
    col_list = ", ".join(COLS)
    updates = ", ".join(
        f"{c} = new.{c}" for c in COLS if c not in ("serial", "nombre_archivo", "fecha_mantenimiento")
    )

    sql = f"""
    INSERT INTO mantenimientos_registros ({col_list})
    VALUES ({placeholders}) AS new
    ON DUPLICATE KEY UPDATE {updates}
    """

    conn = pymysql.connect(
        host=args.host,
        port=args.port,
        user=args.user,
        password=args.password or None,
        database=args.database,
        charset="utf8mb4",
        cursorclass=pymysql.cursors.Cursor,
    )
    try:
        with conn.cursor() as cur:
            for r in rows:
                cur.execute(sql, tuple(r[c] for c in COLS))
        conn.commit()
    finally:
        conn.close()

    print(f"Listo: {len(rows)} fila(s) enviada(s) a MySQL {args.database}.mantenimientos_registros")


if __name__ == "__main__":
    main()
