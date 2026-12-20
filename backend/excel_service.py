import io
import re
from typing import Any, Dict, List, Tuple

import openpyxl

from backend.consolidation_service import extract_trimester_roman
from backend.word_service import build_consolidation_docx_filename

VALID_NL = ["AD", "A", "B", "C"]
SYSTEM_SHEETS = {"Generalidades", "Parametros"}


def _clean_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _parse_generalidades(ws) -> Tuple[Dict[str, str], Dict[str, str]]:
    """Extract only the relevant school metadata needed for the final report and map area codes."""
    grado = _clean_str(ws["H10"].value)
    seccion = _clean_str(ws["J10"].value)
    periodo = _clean_str(ws["D10"].value)
    clean_grado = re.sub(r"^GRUPO\s+", "", grado, flags=re.IGNORECASE).strip()
    aula = f"{clean_grado} - {seccion}" if (clean_grado and seccion) else (clean_grado or seccion)

    info = {
        "codigo_modular": _clean_str(ws["E5"].value),
        "nivel": _clean_str(ws["H5"].value),
        "institucion": _clean_str(ws["C6"].value),
        "anio": _clean_str(ws["D8"].value),
        "periodo": periodo,
        "trimestre": extract_trimester_roman(periodo),
        "consolidation_filename": build_consolidation_docx_filename(periodo),
        "grado": grado,
        "seccion": seccion,
        "aula": aula,
    }

    area_map: Dict[str, str] = {}
    in_areas = False
    for r in range(1, ws.max_row + 1):
        b_val = _clean_str(ws.cell(r, 2).value)
        c_val = _clean_str(ws.cell(r, 3).value)
        if b_val.upper().startswith("ÁREAS") or b_val.upper().startswith("AREAS"):
            in_areas = True
            continue
        if in_areas and b_val and c_val:
            code_match = re.match(r"^([A-Za-z0-9]+)\s*[:\-]", b_val)
            if code_match:
                code = code_match.group(1).strip()
                area_map[code] = c_val
            area_map[b_val] = c_val

    return info, area_map


def _resolve_full_name(sheet_name: str, area_map: Dict[str, str]) -> str:
    if sheet_name.lower() == "comentarios":
        return "COMENTARIO GENERAL"
    code_match = re.match(r"^([A-Za-z0-9]+)\s*[-:]", sheet_name)
    if code_match and code_match.group(1) in area_map:
        return area_map[code_match.group(1)]
    return sheet_name


def _parse_legend(ws, start_row: int) -> Tuple[Dict[str, str], str]:
    comp_descriptions: Dict[str, str] = {}
    extra_notes: List[str] = []

    for r in range(start_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = _clean_str(ws.cell(r, c).value)
            if not val:
                continue
            upper = val.upper()
            if upper == "LEYENDA" or upper.startswith("NL =") or upper == "COMENTARIO GENERAL":
                continue
            m = re.match(r"^(\d{1,2})\s*=\s*(.+)$", val, flags=re.DOTALL)
            if m:
                code = m.group(1).zfill(2)
                comp_descriptions[code] = re.sub(r"\s+", " ", m.group(2)).strip()
            else:
                extra_notes.append(re.sub(r"\s+", " ", val).strip())

    return comp_descriptions, " ".join(extra_notes)


def parse_workbook_bytes(raw_bytes: bytes, file_name: str = "registro.xlsx") -> Dict[str, Any]:
    """Statelessly parse any SIAGIE Excel workbook directly from bytes in memory."""
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=False)
    info: Dict[str, str] = {}
    area_map: Dict[str, str] = {}

    if "Generalidades" in wb.sheetnames:
        info, area_map = _parse_generalidades(wb["Generalidades"])

    sheets_meta: List[Dict[str, Any]] = []
    excel_values: Dict[str, Dict[str, Any]] = {}
    students_master: List[Dict[str, Any]] = []

    for name in wb.sheetnames:
        if name in SYSTEM_SHEETS:
            continue
        ws = wb[name]
        if ws.sheet_state != "visible":
            continue

        students: List[Dict[str, Any]] = []
        last_student_row = 2
        for r in range(3, ws.max_row + 1):
            id_val = ws.cell(r, 1).value
            cod_val = ws.cell(r, 2).value
            nom_val = ws.cell(r, 3).value

            if id_val is None and cod_val is None and nom_val is None:
                break
            b_str = _clean_str(cod_val).upper()
            a_str = _clean_str(id_val).upper()
            if a_str == "LEYENDA" or b_str == "LEYENDA" or b_str.startswith("NL ="):
                break
            if not _clean_str(nom_val) and not _clean_str(id_val):
                break

            students.append(
                {
                    "row": r,
                    "id": _clean_str(id_val) or f"ROW_{r}",
                    "codigo": _clean_str(cod_val),
                    "nombres": _clean_str(nom_val),
                }
            )
            last_student_row = r

        if not students:
            continue

        if not students_master:
            students_master = students

        comp_descriptions, legend_note = _parse_legend(ws, last_student_row + 1)

        is_comments = name.lower() == "comentarios" or (
            _clean_str(ws.cell(1, 4).value).lower().startswith("comentario")
        )

        full_name = _resolve_full_name(name, area_map)
        sheet_vals: Dict[str, Any] = {}

        if is_comments:
            comment_col = 4
            for st in students:
                val = _clean_str(ws.cell(st["row"], comment_col).value)
                if val:
                    sheet_vals[st["id"]] = {"comment": val}

            sheets_meta.append(
                {
                    "sheet_name": name,
                    "full_name": full_name,
                    "type": "comments",
                    "legend_note": legend_note,
                    "comment_col": comment_col,
                    "competencies": [
                        {
                            "code": "COMENTARIO",
                            "title": "Comentario General",
                            "description": legend_note
                            or "Comentario general adicional sobre el progreso del estudiante (dejar vacío si no aplica).",
                            "nl_col": None,
                            "conclusion_col": comment_col,
                        }
                    ],
                    "students": students,
                }
            )
        else:
            competencies: List[Dict[str, Any]] = []
            c = 4
            while c <= ws.max_column:
                h1 = _clean_str(ws.cell(1, c).value)
                h2 = _clean_str(ws.cell(2, c).value)
                if h2.upper() == "NL":
                    code = h1.zfill(2) if h1.isdigit() else (h1 or f"{len(competencies)+1:02d}")
                    nl_col = c
                    conc_col = c + 1 if c + 1 <= ws.max_column else None
                    desc = comp_descriptions.get(code, f"Competencia {code}")
                    competencies.append(
                        {
                            "code": code,
                            "title": f"Competencia {code}",
                            "description": desc,
                            "nl_col": nl_col,
                            "conclusion_col": conc_col,
                        }
                    )
                    c += 2
                else:
                    c += 1

            for st in students:
                st_entry: Dict[str, Any] = {}
                for comp in competencies:
                    nl_v = _clean_str(ws.cell(st["row"], comp["nl_col"]).value).upper()
                    if nl_v not in VALID_NL:
                        nl_v = ""
                    conc_v = (
                        _clean_str(ws.cell(st["row"], comp["conclusion_col"]).value)
                        if comp["conclusion_col"]
                        else ""
                    )
                    if nl_v or conc_v:
                        st_entry[comp["code"]] = {"nl": nl_v, "conclusion": conc_v}
                if st_entry:
                    sheet_vals[st["id"]] = st_entry

            sheets_meta.append(
                {
                    "sheet_name": name,
                    "full_name": full_name,
                    "type": "area",
                    "legend_note": "NL = Nivel de logro alcanzado (AD, A, B, C). Si queda vacío, no aplica.",
                    "competencies": competencies,
                    "students": students,
                }
            )

        if sheet_vals:
            excel_values[name] = sheet_vals

    wb.close()

    if not sheets_meta:
        raise ValueError(
            "El archivo Excel no contiene hojas de registro válidas con columnas ID, Cód. Estudiante y Nombres."
        )

    return {
        "file_name": file_name,
        "info": info,
        "valid_nl": VALID_NL,
        "text_limits": {"min": 10, "max": 500},
        "total_students": len(students_master),
        "students_master": students_master,
        "sheets": sheets_meta,
        "initial_values": excel_values,
    }


def compute_dashboard(schema: Dict[str, Any], values: Dict[str, Any]) -> Dict[str, Any]:
    """Compute NL counts & percentages per Area, per Competency, globally, and transversally per Student."""
    global_counts = {k: 0 for k in VALID_NL}
    global_total_slots = 0
    global_evaluated = 0
    global_conclusions = 0

    area_summaries: List[Dict[str, Any]] = []
    competency_rows: List[Dict[str, Any]] = []
    comments_summary = {"total_students": 0, "filled": 0, "not_applicable": 0, "pct": 0.0}

    students_master = schema.get("students_master") or (
        schema["sheets"][0]["students"] if schema.get("sheets") else []
    )
    student_index: Dict[str, Dict[str, Any]] = {}
    for st in students_master:
        student_index[st["id"]] = {
            "id": st["id"],
            "codigo": st["codigo"],
            "nombres": st["nombres"],
            "counts": {k: 0 for k in VALID_NL},
            "evaluated": 0,
            "not_applicable": 0,
            "total_slots": 0,
            "areas": [],
            "comment": "",
        }

    for sheet in schema["sheets"]:
        sname = sheet["sheet_name"]
        sheet_vals = values.get(sname, {})
        students = sheet["students"]
        n_students = len(students)

        if sheet["type"] == "comments":
            filled = 0
            for st in students:
                c_txt = _clean_str(sheet_vals.get(st["id"], {}).get("comment", ""))
                if c_txt:
                    filled += 1
                if st["id"] in student_index:
                    student_index[st["id"]]["comment"] = c_txt
            comments_summary = {
                "sheet_name": sname,
                "full_name": sheet["full_name"],
                "total_students": n_students,
                "filled": filled,
                "not_applicable": n_students - filled,
                "pct": round((filled / n_students) * 100, 1) if n_students else 0.0,
            }
            continue

        area_counts = {k: 0 for k in VALID_NL}
        area_slots = 0
        area_evaluated = 0
        area_conclusions = 0
        area_comps_out: List[Dict[str, Any]] = []

        per_student_area: Dict[str, Dict[str, Any]] = {}
        for st in students:
            if st["id"] not in student_index:
                student_index[st["id"]] = {
                    "id": st["id"],
                    "codigo": st["codigo"],
                    "nombres": st["nombres"],
                    "counts": {k: 0 for k in VALID_NL},
                    "evaluated": 0,
                    "not_applicable": 0,
                    "total_slots": 0,
                    "areas": [],
                    "comment": "",
                }
            per_student_area[st["id"]] = {
                "sheet_name": sname,
                "full_name": sheet["full_name"],
                "competencies": [],
                "counts": {k: 0 for k in VALID_NL},
                "evaluated": 0,
                "not_applicable": 0,
            }

        for comp in sheet["competencies"]:
            code = comp["code"]
            comp_counts = {k: 0 for k in VALID_NL}
            students_by_nl: Dict[str, List[Dict[str, str]]] = {k: [] for k in VALID_NL}
            comp_evaluated = 0
            comp_conclusions = 0

            for st in students:
                c_val = sheet_vals.get(st["id"], {}).get(code, {})
                nl = _clean_str(c_val.get("nl", "")).upper()
                conc = _clean_str(c_val.get("conclusion", ""))
                st_area = per_student_area[st["id"]]

                if nl in VALID_NL:
                    comp_counts[nl] += 1
                    comp_evaluated += 1
                    st_area["counts"][nl] += 1
                    st_area["evaluated"] += 1
                    students_by_nl[nl].append(
                        {
                            "id": st["id"],
                            "codigo": st["codigo"],
                            "nombres": st["nombres"],
                            "conclusion": conc,
                        }
                    )
                else:
                    st_area["not_applicable"] += 1

                if conc:
                    comp_conclusions += 1

                st_area["competencies"].append(
                    {
                        "code": code,
                        "description": comp["description"],
                        "nl": nl if nl in VALID_NL else "",
                        "conclusion": conc,
                    }
                )

            comp_pcts = {
                k: round((comp_counts[k] / comp_evaluated) * 100, 1)
                if comp_evaluated > 0
                else 0.0
                for k in VALID_NL
            }
            comp_item = {
                "sheet_name": sname,
                "area_full_name": sheet["full_name"],
                "code": code,
                "description": comp["description"],
                "total_students": n_students,
                "evaluated": comp_evaluated,
                "not_applicable": n_students - comp_evaluated,
                "conclusions_filled": comp_conclusions,
                "counts": comp_counts,
                "percentages": comp_pcts,
                "students_by_nl": students_by_nl,
                "completion_pct": round((comp_evaluated / n_students) * 100, 1)
                if n_students > 0
                else 0.0,
            }
            area_comps_out.append(comp_item)

            area_slots += n_students
            area_evaluated += comp_evaluated
            area_conclusions += comp_conclusions
            for k in VALID_NL:
                area_counts[k] += comp_counts[k]

        if area_evaluated == 0:
            continue

        for st in students:
            st_rec = student_index[st["id"]]
            st_area = per_student_area[st["id"]]
            st_rec["total_slots"] += len(sheet["competencies"])
            st_rec["evaluated"] += st_area["evaluated"]
            st_rec["not_applicable"] += st_area["not_applicable"]
            for k in VALID_NL:
                st_rec["counts"][k] += st_area["counts"][k]
            st_rec["areas"].append(st_area)

        competency_rows.extend(area_comps_out)

        area_pcts = {
            k: round((area_counts[k] / area_evaluated) * 100, 1)
            if area_evaluated > 0
            else 0.0
            for k in VALID_NL
        }
        area_summaries.append(
            {
                "sheet_name": sname,
                "full_name": sheet["full_name"],
                "num_competencies": len(sheet["competencies"]),
                "total_slots": area_slots,
                "evaluated": area_evaluated,
                "not_applicable": area_slots - area_evaluated,
                "conclusions_filled": area_conclusions,
                "counts": area_counts,
                "percentages": area_pcts,
                "completion_pct": round((area_evaluated / area_slots) * 100, 1)
                if area_slots > 0
                else 0.0,
                "competencies": area_comps_out,
            }
        )

        global_total_slots += area_slots
        global_evaluated += area_evaluated
        global_conclusions += area_conclusions
        for k in VALID_NL:
            global_counts[k] += area_counts[k]

    global_pcts = {
        k: round((global_counts[k] / global_evaluated) * 100, 1)
        if global_evaluated > 0
        else 0.0
        for k in VALID_NL
    }

    students_dashboard: List[Dict[str, Any]] = []
    for st_rec in student_index.values():
        ev = st_rec["evaluated"]
        st_rec["percentages"] = {
            k: round((st_rec["counts"][k] / ev) * 100, 1) if ev > 0 else 0.0
            for k in VALID_NL
        }
        items_by_nl: Dict[str, List[Dict[str, str]]] = {k: [] for k in VALID_NL}
        for area in st_rec["areas"]:
            for comp in area["competencies"]:
                nl = comp["nl"]
                if nl in items_by_nl:
                    items_by_nl[nl].append(
                        {
                            "sheet_name": area["sheet_name"],
                            "area_full_name": area["full_name"],
                            "code": comp["code"],
                            "description": comp["description"],
                            "conclusion": comp["conclusion"],
                        }
                    )
        st_rec["items_by_nl"] = items_by_nl
        students_dashboard.append(st_rec)

    return {
        "global": {
            "total_slots": global_total_slots,
            "evaluated": global_evaluated,
            "not_applicable": global_total_slots - global_evaluated,
            "conclusions_filled": global_conclusions,
            "counts": global_counts,
            "percentages": global_pcts,
            "completion_pct": round((global_evaluated / global_total_slots) * 100, 1)
            if global_total_slots > 0
            else 0.0,
        },
        "areas": area_summaries,
        "competencies": competency_rows,
        "students": students_dashboard,
        "comments": comments_summary,
    }


def export_filled_workbook_bytes(
    raw_bytes: bytes, schema: Dict[str, Any], values: Dict[str, Any]
) -> io.BytesIO:
    """Write ONLY unlocked data cells into an in-memory copy of the original Excel workbook."""
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=False)

    for sheet in schema["sheets"]:
        sname = sheet["sheet_name"]
        if sname not in wb.sheetnames:
            continue
        ws = wb[sname]
        sheet_vals = values.get(sname, {})

        if sheet["type"] == "comments":
            col = sheet["comment_col"]
            for st in sheet["students"]:
                cell = ws.cell(st["row"], col)
                if cell.protection and cell.protection.locked:
                    continue
                val = _clean_str(sheet_vals.get(st["id"], {}).get("comment", ""))
                cell.value = val if val else None
        else:
            for st in sheet["students"]:
                st_vals = sheet_vals.get(st["id"], {})
                for comp in sheet["competencies"]:
                    c_vals = st_vals.get(comp["code"], {})
                    nl_cell = ws.cell(st["row"], comp["nl_col"])
                    if not (nl_cell.protection and nl_cell.protection.locked):
                        nl_val = _clean_str(c_vals.get("nl", "")).upper()
                        nl_cell.value = nl_val if nl_val in VALID_NL else None

                    if comp["conclusion_col"]:
                        conc_cell = ws.cell(st["row"], comp["conclusion_col"])
                        if not (conc_cell.protection and conc_cell.protection.locked):
                            conc_val = _clean_str(c_vals.get("conclusion", ""))
                            conc_cell.value = conc_val if conc_val else None

    output = io.BytesIO()
    wb.save(output)
    wb.close()
    output.seek(0)
    return output


def generate_demo_data(schema: Dict[str, Any]) -> Dict[str, Any]:
    """Generate realistic Educación Inicial sample grades (AD, A, B, C) and descriptive conclusions."""
    grade_cycle = ["AD", "A", "A", "A", "B", "AD", "A", "B", "A", "AD", "C", "A", "B", "A", "AD", "A", "B", "A"]

    templates = {
        "AD": [
            "Demuestra un desempeño destacado en {comp}, participando con autonomía, iniciativa y seguridad en las actividades diarias.",
            "Logra con facilidad los propósitos de {comp}, expresando sus ideas con claridad y apoyando activamente a sus compañeros.",
        ],
        "A": [
            "Logra satisfactoriamente lo esperado en {comp}, desenvolviéndose de manera adecuada en las experiencias propuestas en el aula.",
            "Evidencia avances consistentes en {comp}, cumpliendo las actividades con entusiasmo y buena disposición para aprender.",
        ],
        "B": [
            "Se encuentra en proceso en {comp}; participa con interés y requiere acompañamiento oportuno para consolidar sus aprendizajes.",
            "Muestra progreso gradual en {comp}; con guía y ejemplos concretos logra completar las actividades planteadas.",
        ],
        "C": [
            "Se encuentra en inicio respecto a {comp}; requiere apoyo constante, motivación y refuerzo lúdico en casa y en el aula.",
            "Presenta dificultades iniciales en {comp}; se recomienda acompañamiento cercano y actividades cotidianas para fortalecer su avance.",
        ],
    }

    general_comments = [
        "Estudiante alegre y participativo(a); se recomienda continuar fortaleciendo hábitos de lectura y diálogo en familia.",
        "Muestra excelente convivencia con sus pares y autonomía en sus rutinas diarias durante el tercer trimestre.",
        "Se sugiere mantener rutinas de juego y exploración en casa para seguir afianzando su seguridad y expresión.",
        "Ha demostrado un progreso notable en su adaptación emocional y disposición para el trabajo colaborativo.",
    ]

    demo_sheets: Dict[str, Any] = {}
    for s_idx, sheet in enumerate(schema["sheets"]):
        sname = sheet["sheet_name"]
        if sname.startswith("0002"):
            continue
        s_map: Dict[str, Any] = {}
        if sheet["type"] == "comments":
            for st_idx, st in enumerate(sheet["students"]):
                s_map[st["id"]] = {
                    "comment": general_comments[(st_idx + s_idx) % len(general_comments)]
                }
        else:
            for st_idx, st in enumerate(sheet["students"]):
                st_entry: Dict[str, Any] = {}
                for c_idx, comp in enumerate(sheet["competencies"]):
                    nl = grade_cycle[(st_idx + s_idx * 3 + c_idx * 5) % len(grade_cycle)]
                    short_comp = comp["description"].strip().rstrip(".")
                    if len(short_comp) > 78:
                        short_comp = short_comp[:75].rsplit(" ", 1)[0] + "..."
                    short_comp = short_comp[0].lower() + short_comp[1:] if short_comp else "la competencia"
                    tpl_list = templates[nl]
                    conclusion = tpl_list[(st_idx + c_idx) % len(tpl_list)].format(comp=short_comp)
                    st_entry[comp["code"]] = {
                        "nl": nl,
                        "conclusion": conclusion[:500],
                    }
                s_map[st["id"]] = st_entry
        demo_sheets[sname] = s_map

    return demo_sheets
