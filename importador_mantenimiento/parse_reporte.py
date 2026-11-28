"""Extrae campos del texto plano del PDF de checklist de mantenimiento."""

from __future__ import annotations

import json
import os
import re
from typing import Any


def _between(text: str, start: str, end: str | None, flags: int = 0) -> str | None:
    i = text.find(start)
    if i < 0:
        return None
    i += len(start)
    if end is None:
        return text[i:].strip()
    j = text.find(end, i)
    if j < 0:
        return text[i:].strip()
    return text[i:j].strip()


def _first_line(s: str | None) -> str | None:
    if not s:
        return None
    line = s.splitlines()[0].strip()
    return line or None


def _normalize_ws(s: str) -> str:
    return re.sub(r"[ \t]+", " ", s).strip()


def parse_report_text(text: str, nombre_archivo: str) -> dict[str, Any]:
    """Parsea el texto extraído del PDF (formato Ver 1.2026, secciones numeradas)."""
    rec: dict[str, Any] = {"nombre_archivo": nombre_archivo, "texto_completo": text}

    m = re.search(r"Ver\s+([\d.]+)", text)
    rec["version_formato"] = m.group(1) if m else None

    m = re.search(r"Fecha del Mantenimiento:\s*(.+)", text)
    rec["fecha_mantenimiento"] = _normalize_ws(m.group(1)) if m else None

    bloque_op = _between(text, "Operado por:", "Operado por el")
    if bloque_op:
        lines = [ln.strip() for ln in bloque_op.splitlines() if ln.strip()]
        if lines:
            last = lines[-1]
            ml = re.search(r"\(([^)]+)\)\s*$", last)
            if ml:
                rec["operado_por_login"] = ml.group(1)
                surname_line = re.sub(r"\s*\([^)]+\)\s*$", "", last).strip()
                rec["operado_por"] = " ".join(lines[:-1] + [surname_line]).strip()
            else:
                rec["operado_por"] = " ".join(lines)

    m = re.search(r"Responsable:\s*SI\s*([☐☑])\s*NO\s*([☐☑])", text)
    if m:
        rec["responsable_si"] = "marcado" if m.group(1) in "☑" else "no"
        rec["responsable_no"] = "marcado" if m.group(2) in "☑" else "no"

    m = re.search(
        r"Responsable del Equipo:\s*(.*?)\s*Nombre Soporte Tecnico:\s*(.*?)\s*Ciudad:\s*(.*?)(?=\n\s*1\.\s*DATOS)",
        text,
        re.DOTALL,
    )
    if m:
        rec["responsable_equipo"] = _normalize_ws(m.group(1)) or None
        rec["soporte_tecnico"] = _normalize_ws(m.group(2)) or None
        rec["ciudad"] = _normalize_ws(m.group(3)) or None

    m = re.search(
        r"Marca:\s*(.+?)\s*\|\s*Modelo:\s*(.+?)\s*\|\s*Nombre del equipo:\s*(.+?)(?:\n|$)",
        text,
    )
    if m:
        rec["marca"] = _normalize_ws(m.group(1))
        rec["modelo"] = _normalize_ws(m.group(2))
        rec["nombre_equipo"] = _normalize_ws(m.group(3))

    m = re.search(r"Serial:\s*([^|]+?)\s*\|\s*Sistema Operativo:\s*(.+?)(?:\n|$)", text)
    if m:
        rec["serial"] = _normalize_ws(m.group(1))
        rec["sistema_operativo"] = _normalize_ws(m.group(2))
    else:
        m2 = re.search(r"Serial:\s*(\S+)", text)
        rec["serial"] = _normalize_ws(m2.group(1)) if m2 else None

    m = re.search(r"Tipo de equipo:\s*(.+?)(?:\n\s*2\.\s*CHECKLIST|\n\s*2\.)", text, re.DOTALL)
    if m:
        rec["tipo_equipo"] = _normalize_ws(re.sub(r"\s+", " ", m.group(1)))

    m = re.search(
        r"Tipo:\s*Fisico[^\n]*?\s*([☐☑])\s*Logico[^\n]*?\s*([☐☑])",
        text,
    )
    if m:
        rec["checklist_tipo_fisico"] = "marcado" if m.group(1) in "☑" else "no"
        rec["checklist_tipo_logico"] = "marcado" if m.group(2) in "☑" else "no"

    chk = _between(text, "2. CHECKLIST DE MANTENIMIENTO", "3. DIAGNOSTICO GENERAL")
    if chk:
        rec["checklist_bloque"] = chk.strip()
        items = _parse_checklist_items(chk)
        rec["checklist_items_json"] = json.dumps(items, ensure_ascii=False) if items else None
    else:
        rec["checklist_bloque"] = None
        rec["checklist_items_json"] = None

    diag = _between(text, "3. DIAGNOSTICO GENERAL", "4. RECOMENDACIONES")
    if diag:
        m = re.search(r"Estado general\s*([☐☑])\s*([☐☑])", diag)
        if m:
            rec["diagnostico_estado_general"] = "SI" if m.group(1) in "☑" else ("NO" if m.group(2) in "☑" else None)
        m = re.search(r"Equipo Funcional\s*SI\s*([☐☑])\s*NO\s*([☐☑])", diag)
        if m:
            rec["diagnostico_equipo_funcional_si"] = "marcado" if m.group(1) in "☑" else "no"
            rec["diagnostico_equipo_funcional_no"] = "marcado" if m.group(2) in "☑" else "no"

    rec["recomendaciones"] = _between(text, "4. RECOMENDACIONES DEL SOPORTE TECNICO", "5. INFORMACION GENERAL")
    if rec["recomendaciones"]:
        rec["recomendaciones"] = rec["recomendaciones"].strip()

    hw = _between(text, "5. INFORMACION GENERAL DE HARDWARE", "OBSERVACIONES (Entrega del equipo al Usuario)")
    if not hw:
        hw = _between(text, "5. INFORMACION GENERAL DE HARDWARE", "William Alexander")
    if hw:
        rec["procesador"] = _first_line(_between(hw, "Procesador:", "Memoria RAM:"))
        rec["memoria_ram"] = _first_line(_between(hw, "Memoria RAM:", "Slots de Memoria:"))
        rec["slots_memoria"] = _first_line(_between(hw, "Slots de Memoria:", "Discos Fisicos:"))
        rec["discos_fisicos"] = _first_line(_between(hw, "Discos Fisicos:", "Salud S.M.A.R.T:"))
        rec["smart_salud"] = _first_line(_between(hw, "Salud S.M.A.R.T:", "Particiones:"))
        rec["particiones"] = _first_line(_between(hw, "Particiones:", "Bateria:"))
        rec["bateria"] = _first_line(_between(hw, "Bateria:", "Ultimo reinicio:"))
        rec["ultimo_reinicio"] = _first_line(_between(hw, "Ultimo reinicio:", None))

    obs = _between(text, "OBSERVACIONES (Entrega del equipo al Usuario)", "William Alexander")
    if obs:
        rec["observaciones_entrega"] = obs.strip()
    else:
        m = re.search(
            r"OBSERVACIONES \(Entrega del equipo al Usuario\)\s*(.+?)(?=\n[A-Z][a-z]+ [A-Z]|\nFirma|\nSerie:)",
            text,
            re.DOTALL,
        )
        if m:
            rec["observaciones_entrega"] = m.group(1).strip()

    m = re.search(r"Serie:\s*(\S+)", text)
    rec["certificado_serie"] = m.group(1).strip() if m else None

    m = re.search(r"Huella:\s*([\s\S]+?)Vigencia:", text)
    if m:
        rec["certificado_huella"] = re.sub(r"\s+", "", m.group(1)).strip()

    m = re.search(r"Vigencia:\s*(.+?)(?:\n|_+)", text)
    rec["certificado_vigencia"] = _normalize_ws(m.group(1)) if m else None

    if not rec.get("serial"):
        base = os.path.splitext(nombre_archivo)[0]
        m = re.search(r"(?:ML\d+-\d+|[A-Z0-9]{6,})", base, re.I)
        rec["serial"] = m.group(0).upper() if m else "SIN_SERIAL"

    return rec


def _parse_checklist_items(check_block: str) -> list[dict[str, str | None]]:
    """Intenta extraer filas Item / Actividad / SI-NO / observaciones."""
    items: list[dict[str, str | None]] = []
    lines = [ln.rstrip() for ln in check_block.splitlines()]
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        m = re.match(r"^(\d+)\s+(.+?)\s+SI\s*([☐☑])\s*NO\s*([☐☑])\s*(.*)$", ln)
        if m:
            num, act, si_c, no_c, obs = m.groups()
            estado = "SI" if si_c in "☑" else ("NO" if no_c in "☑" else None)
            j = i + 1
            extra: list[str] = []
            while j < len(lines) and lines[j].strip() and not re.match(r"^\d+\s+", lines[j].strip()):
                extra.append(lines[j].strip())
                j += 1
            if extra:
                obs = (obs + " " + " ".join(extra)).strip()
            items.append({"item": num, "actividad": act.strip(), "estado": estado, "observaciones": obs or None})
            i = j
            continue
        i += 1
    return items
