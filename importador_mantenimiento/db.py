"""SQLite: esquema e inserción de reportes de mantenimiento."""

from __future__ import annotations

import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


SCHEMA = """
CREATE TABLE IF NOT EXISTS mantenimientos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    serial TEXT NOT NULL,
    nombre_archivo TEXT NOT NULL,
    fecha_importacion TEXT NOT NULL,
    version_formato TEXT,
    fecha_mantenimiento TEXT,
    operado_por TEXT,
    operado_por_login TEXT,
    responsable_si TEXT,
    responsable_no TEXT,
    responsable_equipo TEXT,
    soporte_tecnico TEXT,
    ciudad TEXT,
    marca TEXT,
    modelo TEXT,
    nombre_equipo TEXT,
    sistema_operativo TEXT,
    tipo_equipo TEXT,
    checklist_tipo_fisico TEXT,
    checklist_tipo_logico TEXT,
    checklist_bloque TEXT,
    checklist_items_json TEXT,
    diagnostico_equipo_funcional_si TEXT,
    diagnostico_equipo_funcional_no TEXT,
    diagnostico_estado_general TEXT,
    recomendaciones TEXT,
    procesador TEXT,
    memoria_ram TEXT,
    slots_memoria TEXT,
    discos_fisicos TEXT,
    smart_salud TEXT,
    particiones TEXT,
    bateria TEXT,
    ultimo_reinicio TEXT,
    observaciones_entrega TEXT,
    certificado_serie TEXT,
    certificado_huella TEXT,
    certificado_vigencia TEXT,
    texto_completo TEXT,
    UNIQUE (serial, fecha_mantenimiento, nombre_archivo)
);
"""


def connect(db_path: str | Path) -> sqlite3.Connection:
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path))
    conn.row_factory = sqlite3.Row
    return conn


def init_schema(conn: sqlite3.Connection) -> None:
    conn.executescript(SCHEMA)
    cur = conn.execute("PRAGMA table_info(mantenimientos)")
    cols = {row[1] for row in cur.fetchall()}
    if cols and "checklist_items_json" not in cols:
        conn.execute("ALTER TABLE mantenimientos ADD COLUMN checklist_items_json TEXT")
    conn.commit()


def upsert_mantenimiento(conn: sqlite3.Connection, row: dict[str, Any]) -> None:
    """Inserta o actualiza por (serial, fecha_mantenimiento, nombre_archivo)."""
    now = datetime.now(timezone.utc).isoformat()
    row = {**row, "fecha_importacion": row.get("fecha_importacion") or now}
    keys = [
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
    values = {k: row.get(k) for k in keys}
    placeholders = ", ".join(f":{k}" for k in keys)
    updates = ", ".join(f"{k} = excluded.{k}" for k in keys if k not in ("serial", "nombre_archivo", "fecha_mantenimiento"))
    sql = f"""
    INSERT INTO mantenimientos ({", ".join(keys)})
    VALUES ({placeholders})
    ON CONFLICT(serial, fecha_mantenimiento, nombre_archivo) DO UPDATE SET
    {updates}
    """
    conn.execute(sql, values)
    conn.commit()
