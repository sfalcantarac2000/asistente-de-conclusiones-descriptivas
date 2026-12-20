import io
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

VALID_NL = ["AD", "A", "B", "C"]
# Order in INFORME MODELO.docx: C (Inicio), B (Proceso), A (Logrado), AD (Logro Destacado)
REPORT_NL_ORDER = ["C", "B", "A", "AD"]

# Preferred area display order matching INFORME MODELO.docx
AREA_PRIORITY = [
    "067",   # Personal Social
    "0005",  # Comunicación
    "063",   # Matemática
    "0004",  # Ciencia y Tecnología
    "0008",  # Psicomotriz
    "0006",  # TIC
    "0007",  # Gestiona su aprendizaje
    "0002",  # Castellano segunda lengua
]


def extract_trimester_roman(periodo: str) -> str:
    """Convert period string from Generalidades (e.g. 'TERCER TRIMESTRE') to Roman numeral ('III')."""
    p = (periodo or "").upper().strip()
    if any(k in p for k in ("PRIMER", "1ER", "1°", "T1", " I ", "I TRIM")):
        return "I"
    if any(k in p for k in ("SEGUND", "2DO", "2°", "T2", "II")):
        return "II"
    if any(k in p for k in ("TERCER", "3ER", "3°", "T3", "III")):
        return "III"
    if any(k in p for k in ("CUART", "4TO", "4°", "T4", "IV")):
        return "IV"
    m = re.search(r"\b([1-4])\b", p)
    if m:
        return {"1": "I", "2": "II", "3": "III", "4": "IV"}[m.group(1)]
    return "I"


def build_consolidation_filename(periodo: str) -> str:
    roman = extract_trimester_roman(periodo)
    return f"CONSOLIDACIÓN DE EVALUACIÓN {roman} TRIMESTRE.xlsx"


def _area_sort_key(sheet: Dict[str, Any]) -> Tuple[int, str]:
    sname = sheet["sheet_name"]
    for idx, prefix in enumerate(AREA_PRIORITY):
        if sname.startswith(prefix):
            return (idx, sname)
    return (99, sname)


def _format_aula(info: Dict[str, str]) -> str:
    grado = (info.get("grado") or "").strip()
    seccion = (info.get("seccion") or "").strip()
    if grado and seccion:
        # e.g. "GRUPO 5 AÑOS" + "A" -> "5 AÑOS - A"
        clean_grado = re.sub(r"^GRUPO\s+", "", grado, flags=re.IGNORECASE).strip()
        return f"{clean_grado} - {seccion}"
    return grado or seccion or ""


def _collect_report_areas(
    schema: Dict[str, Any],
    values: Optional[Dict[str, Any]],
    include_unfilled_areas: bool = False,
) -> List[Dict[str, Any]]:
    """Return ordered list of curriculum areas (excluding Comentarios) for the consolidation report.
    If values is provided and include_unfilled_areas is False, omits areas with 0 evaluated grades
    (matching the rule that unevaluated areas do not apply). If no area is evaluated yet, includes
    all standard areas (excluding 0002 if empty) so the blank canvas is complete.
    """
    area_sheets = [s for s in schema["sheets"] if s["type"] == "area"]
    area_sheets.sort(key=_area_sort_key)

    if include_unfilled_areas or values is None:
        # For blank canvas, include standard curriculum areas (excluding 0002 Castellano 2da lengua unless present/filled)
        return [s for s in area_sheets if not s["sheet_name"].startswith("0002")]

    active = []
    for s in area_sheets:
        svals = values.get(s["sheet_name"], {})
        has_any = False
        for st in s["students"]:
            st_v = svals.get(st["id"], {})
            for comp in s["competencies"]:
                if (st_v.get(comp["code"], {}).get("nl") or "").strip().upper() in VALID_NL:
                    has_any = True
                    break
            if has_any:
                break
        if has_any:
            active.append(s)

    if not active:
        return [s for s in area_sheets if not s["sheet_name"].startswith("0002")]
    return active


def generate_consolidation_workbook(
    schema: Dict[str, Any],
    values: Optional[Dict[str, Any]] = None,
    docente: str = "",
    blank_canvas: bool = False,
) -> io.BytesIO:
    """Build the professional Consolidation Excel workbook modeled after INFORME MODELO.docx /
    INFORME BASE DE DATOS.docx with 3 clean, print-ready sheets and live Excel formulas:
      1. Evaluación por Estudiante (Tabla 1 + Resumen C/B/A/AD por competencia)
      2. Resultados por Competencia (Tabla 2 cuantitativa vinculada a Tabla 1)
      3. Resultados por Área (Tabla 3 cuantitativa vinculada a Tabla 2)
    """
    wb = openpyxl.Workbook()
    info = schema.get("info", {})
    trimester = extract_trimester_roman(info.get("periodo", ""))
    anio = info.get("anio", "") or ""
    institucion = info.get("institucion", "") or ""
    aula = _format_aula(info)
    students = schema.get("students_master") or (
        schema["sheets"][0]["students"] if schema.get("sheets") else []
    )
    areas = _collect_report_areas(schema, values, include_unfilled_areas=blank_canvas)

    # Flatten competencies across selected areas (keeping area metadata)
    flat_comps: List[Dict[str, Any]] = []
    for area in areas:
        for comp in area["competencies"]:
            flat_comps.append(
                {
                    "sheet_name": area["sheet_name"],
                    "area_full_name": area["full_name"],
                    "code": comp["code"],
                    "description": comp["description"],
                }
            )

    # --- Palette (refined, executive & kindergarten-friendly) ---
    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    soft_blue_fill = PatternFill("solid", fgColor="DBEAFE")
    mid_blue_fill = PatternFill("solid", fgColor="E2EBF6")
    meta_label_fill = PatternFill("solid", fgColor="EFF6FF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    total_fill = PatternFill("solid", fgColor="E2ECF5")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    # Semantic fills for C, B, A, AD (clean, printable, high contrast)
    nl_header_fills = {
        "C": PatternFill("solid", fgColor="FECDD3"),   # Soft rose red (Inicio)
        "B": PatternFill("solid", fgColor="FED7AA"),   # Soft pastel orange (Proceso)
        "A": PatternFill("solid", fgColor="A7F3D0"),   # Soft mint green (Logrado)
        "AD": PatternFill("solid", fgColor="BFDBFE"),  # Soft sky blue (Destacado)
    }
    nl_cell_fills = {
        "C": PatternFill("solid", fgColor="FFE4E6"),
        "B": PatternFill("solid", fgColor="FFEDD5"),
        "A": PatternFill("solid", fgColor="D1FAE5"),
        "AD": PatternFill("solid", fgColor="DBEAFE"),
    }
    nl_fonts = {
        "C": Font(name="Calibri", size=10, bold=True, color="9F1239"),
        "B": Font(name="Calibri", size=10, bold=True, color="C2410C"),
        "A": Font(name="Calibri", size=10, bold=True, color="065F46"),
        "AD": Font(name="Calibri", size=10, bold=True, color="1E40AF"),
    }

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    subtitle_font = Font(name="Calibri", size=10, bold=True, color="1E3A5F")
    meta_lbl_font = Font(name="Calibri", size=9.5, bold=True, color="1E3A5F")
    meta_val_font = Font(name="Calibri", size=10, bold=False, color="0F172A")
    hdr_font = Font(name="Calibri", size=9.5, bold=True, color="1E3A5F")
    hdr_white_font = Font(name="Calibri", size=9.5, bold=True, color="FFFFFF")
    comp_hdr_font = Font(name="Calibri", size=8.5, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=9.5, color="0F172A")
    bold_font = Font(name="Calibri", size=9.5, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="1E3A5F")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_vert = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # =========================================================================
    # SHEET 1: TABLA 1 — EVALUACIÓN POR ESTUDIANTE
    # =========================================================================
    ws1 = wb.active
    ws1.title = "1. Evaluación por Estudiante"
    ws1.views.sheetView[0].showGridLines = True

    n_comps = max(len(flat_comps), 1)
    total_cols_1 = 2 + n_comps  # Col A: N°, Col B: Estudiantes, Cols C..: Competencias
    last_col_1 = get_column_letter(total_cols_1)

    # Row 1: Main Report Title
    ws1.merge_cells(f"A1:{last_col_1}1")
    ws1["A1"] = f"CONSOLIDACIÓN DE EVALUACIÓN — {trimester} TRIMESTRE {anio}".strip()
    ws1["A1"].font = title_font
    ws1["A1"].fill = navy_fill
    ws1["A1"].alignment = align_center
    ws1.row_dimensions[1].height = 30

    # Row 2: Subtitle
    ws1.merge_cells(f"A2:{last_col_1}2")
    ws1["A2"] = "TABLA 1: EVALUACIÓN POR ESTUDIANTE (TODAS LAS COMPETENCIAS)"
    ws1["A2"].font = subtitle_font
    ws1["A2"].fill = soft_blue_fill
    ws1["A2"].alignment = align_center
    ws1.row_dimensions[2].height = 22

    # Row 3: Metadata block (DOCENTE | AULA | INSTITUCIÓN EDUCATIVA | PERÍODO)
    # Place cleanly across available columns
    ws1["A3"] = "DOCENTE"
    ws1["A3"].font = meta_lbl_font
    ws1["A3"].fill = meta_label_fill
    ws1["A3"].alignment = align_center
    ws1["A3"].border = border_cell

    docente_end_col = min(4, total_cols_1)
    if docente_end_col > 2:
        ws1.merge_cells(start_row=3, start_column=2, end_row=3, end_column=docente_end_col)
    ws1.cell(3, 2, docente.strip() if docente else "").font = meta_val_font
    ws1.cell(3, 2).alignment = align_left
    for c in range(2, docente_end_col + 1):
        ws1.cell(3, c).border = border_cell

    # Put AULA and INSTITUCIÓN EDUCATIVA across remaining columns
    rem_start = docente_end_col + 1
    if total_cols_1 >= 10:
        # AULA label (1 col), AULA val (2 cols), I.E. label (2 cols), I.E. val (rest)
        c_aula_lbl = rem_start
        c_aula_val_s = c_aula_lbl + 1
        c_aula_val_e = c_aula_val_s + 1
        c_ie_lbl_s = c_aula_val_e + 1
        c_ie_lbl_e = c_ie_lbl_s + 1
        c_ie_val_s = c_ie_lbl_e + 1
        c_ie_val_e = total_cols_1

        ws1.cell(3, c_aula_lbl, "AULA").font = meta_lbl_font
        ws1.cell(3, c_aula_lbl).fill = meta_label_fill
        ws1.cell(3, c_aula_lbl).alignment = align_center

        ws1.merge_cells(start_row=3, start_column=c_aula_val_s, end_row=3, end_column=c_aula_val_e)
        ws1.cell(3, c_aula_val_s, aula).font = meta_val_font
        ws1.cell(3, c_aula_val_s).alignment = align_center

        ws1.merge_cells(start_row=3, start_column=c_ie_lbl_s, end_row=3, end_column=c_ie_lbl_e)
        ws1.cell(3, c_ie_lbl_s, "INSTITUCIÓN EDUCATIVA").font = meta_lbl_font
        ws1.cell(3, c_ie_lbl_s).fill = meta_label_fill
        ws1.cell(3, c_ie_lbl_s).alignment = align_center

        if c_ie_val_s <= c_ie_val_e:
            if c_ie_val_e > c_ie_val_s:
                ws1.merge_cells(start_row=3, start_column=c_ie_val_s, end_row=3, end_column=c_ie_val_e)
            ws1.cell(3, c_ie_val_s, institucion).font = meta_val_font
            ws1.cell(3, c_ie_val_s).alignment = align_center

        for c in range(rem_start, total_cols_1 + 1):
            ws1.cell(3, c).border = border_cell
    elif rem_start <= total_cols_1:
        ws1.merge_cells(start_row=3, start_column=rem_start, end_row=3, end_column=total_cols_1)
        ws1.cell(3, rem_start, f"AULA: {aula}  |  I.E.: {institucion}").font = meta_val_font
        ws1.cell(3, rem_start).alignment = align_center
        for c in range(rem_start, total_cols_1 + 1):
            ws1.cell(3, c).border = border_cell
    ws1.row_dimensions[3].height = 24

    # Row 5: Super-header (N° | ESTUDIANTES | COMPETENCIAS)
    ws1.merge_cells("A5:A6")
    ws1["A5"] = "N°"
    ws1["A5"].font = hdr_white_font
    ws1["A5"].fill = navy_fill
    ws1["A5"].alignment = align_center

    ws1.merge_cells("B5:B6")
    ws1["B5"] = "ESTUDIANTES"
    ws1["B5"].font = hdr_white_font
    ws1["B5"].fill = navy_fill
    ws1["B5"].alignment = align_center

    ws1.merge_cells(start_row=5, start_column=3, end_row=5, end_column=total_cols_1)
    ws1.cell(5, 3, "COMPETENCIAS").font = hdr_white_font
    ws1.cell(5, 3).fill = navy_fill
    ws1.cell(5, 3).alignment = align_center
    ws1.row_dimensions[5].height = 22

    for c in range(1, total_cols_1 + 1):
        ws1.cell(5, c).border = border_cell
        ws1.cell(6, c).border = border_cell

    # Row 6: Individual Competency names
    for idx_c, comp in enumerate(flat_comps):
        col = 3 + idx_c
        cell = ws1.cell(6, col, comp["description"])
        cell.font = comp_hdr_font
        cell.fill = mid_blue_fill
        cell.alignment = align_vert
        cell.border = border_cell
    ws1.row_dimensions[6].height = 78

    # Rows 7..(7+len(students)-1): Student rows
    first_st_row = 7
    for idx_s, st in enumerate(students):
        r = first_st_row + idx_s
        fill_row = zebra_fill if idx_s % 2 == 1 else white_fill

        c_num = ws1.cell(r, 1, idx_s + 1)
        c_num.font = bold_font
        c_num.alignment = align_center
        c_num.fill = fill_row
        c_num.border = border_cell

        c_name = ws1.cell(r, 2, st["nombres"])
        c_name.font = body_font
        c_name.alignment = align_left
        c_name.fill = fill_row
        c_name.border = border_cell

        for idx_c, comp in enumerate(flat_comps):
            col = 3 + idx_c
            nl_val = ""
            if not blank_canvas and values is not None:
                raw_nl = (
                    values.get(comp["sheet_name"], {})
                    .get(st["id"], {})
                    .get(comp["code"], {})
                    .get("nl", "")
                )
                nl_val = str(raw_nl or "").strip().upper()
                if nl_val not in VALID_NL:
                    nl_val = ""

            cell = ws1.cell(r, col, nl_val if nl_val else None)
            cell.alignment = align_center
            cell.border = border_cell
            if nl_val:
                cell.fill = nl_cell_fills[nl_val]
                cell.font = nl_fonts[nl_val]
            else:
                cell.fill = fill_row
                cell.font = body_font

        ws1.row_dimensions[r].height = 21

    last_st_row = first_st_row + len(students) - 1 if students else first_st_row

    # Summary block below students: C (N°, %), B (N°, %), A (N°, %), AD (N°, %)
    sum_start_row = last_st_row + 1
    nl_summary_rows: Dict[str, Tuple[int, int]] = {}  # grade -> (count_row, pct_row)

    for g_idx, grade in enumerate(REPORT_NL_ORDER):
        r_cnt = sum_start_row + g_idx * 2
        r_pct = r_cnt + 1
        nl_summary_rows[grade] = (r_cnt, r_pct)

        # Col A: Grade badge merged across 2 rows
        ws1.merge_cells(start_row=r_cnt, start_column=1, end_row=r_pct, end_column=1)
        ws1.cell(r_cnt, 1, grade).font = nl_fonts[grade]
        ws1.cell(r_cnt, 1).fill = nl_header_fills[grade]
        ws1.cell(r_cnt, 1).alignment = align_center
        ws1.cell(r_cnt, 1).border = border_cell
        ws1.cell(r_pct, 1).border = border_cell

        # Col B: Label N° / %
        c_b1 = ws1.cell(r_cnt, 2, f"Nivel {grade} — Cantidad (N°)")
        c_b1.font = bold_font
        c_b1.fill = nl_cell_fills[grade]
        c_b1.alignment = align_left
        c_b1.border = border_cell

        c_b2 = ws1.cell(r_pct, 2, f"Nivel {grade} — Porcentaje (%)")
        c_b2.font = body_font
        c_b2.fill = white_fill
        c_b2.alignment = align_left
        c_b2.border = border_cell

        for idx_c in range(len(flat_comps)):
            col = 3 + idx_c
            col_l = get_column_letter(col)
            data_rng = f"{col_l}{first_st_row}:{col_l}{last_st_row}"

            c_n = ws1.cell(r_cnt, col, f'=COUNTIF({data_rng},"{grade}")')
            c_n.font = bold_font
            c_n.fill = nl_cell_fills[grade]
            c_n.alignment = align_center
            c_n.border = border_cell
            c_n.number_format = "0"

            # Percentage over evaluated cells (AD+A+B+C) in that column; 0% if none evaluated
            denom_expr = (
                f'COUNTIF({data_rng},"C")+COUNTIF({data_rng},"B")'
                f'+COUNTIF({data_rng},"A")+COUNTIF({data_rng},"AD")'
            )
            c_p = ws1.cell(r_pct, col, f"=IF(({denom_expr})=0,0,{col_l}{r_cnt}/({denom_expr}))")
            c_p.font = body_font
            c_p.fill = white_fill
            c_p.alignment = align_center
            c_p.border = border_cell
            c_p.number_format = "0.0%"

        ws1.row_dimensions[r_cnt].height = 20
        ws1.row_dimensions[r_pct].height = 19

    # Legend row at bottom of Sheet 1
    leg_row = sum_start_row + len(REPORT_NL_ORDER) * 2 + 1
    legend_items = [
        ("C", "C: Nivel en inicio de alcanzar la competencia"),
        ("B", "B: Nivel en proceso de alcanzar la competencia"),
        ("A", "A: Nivel de logro esperado de la competencia"),
        ("AD", "AD: Nivel destacado de la competencia"),
    ]
    ws1.cell(leg_row, 1, "LEYENDA").font = hdr_white_font
    ws1.cell(leg_row, 1).fill = navy_fill
    ws1.cell(leg_row, 1).alignment = align_center
    ws1.cell(leg_row, 1).border = border_cell

    ws1.merge_cells(start_row=leg_row, start_column=2, end_row=leg_row, end_column=total_cols_1)
    ws1.cell(leg_row, 2, "   |   ".join(t for _, t in legend_items)).font = Font(
        name="Calibri", size=9, italic=True, color="334155"
    )
    ws1.cell(leg_row, 2).fill = zebra_fill
    ws1.cell(leg_row, 2).alignment = align_left
    for c in range(2, total_cols_1 + 1):
        ws1.cell(leg_row, c).border = border_cell
    ws1.row_dimensions[leg_row].height = 22

    # Column widths & page setup for Sheet 1
    ws1.column_dimensions["A"].width = 6
    ws1.column_dimensions["B"].width = 34
    for idx_c in range(len(flat_comps)):
        ws1.column_dimensions[get_column_letter(3 + idx_c)].width = 16
    ws1.freeze_panes = "C7"
    ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
    ws1.page_setup.fitToWidth = 1
    ws1.page_setup.fitToHeight = 1
    ws1.sheet_properties.pageSetUpPr.fitToPage = True

    # =========================================================================
    # SHEET 2: TABLA 2 — RESULTADOS CUANTITATIVOS POR COMPETENCIA
    # =========================================================================
    ws2 = wb.create_sheet(title="2. Resultados por Competencia")
    ws2.views.sheetView[0].showGridLines = True
    s1_ref = "'1. Evaluación por Estudiante'"

    ws2.merge_cells("A1:L1")
    ws2["A1"] = f"CONSOLIDACIÓN DE EVALUACIÓN — {trimester} TRIMESTRE {anio}".strip()
    ws2["A1"].font = title_font
    ws2["A1"].fill = navy_fill
    ws2["A1"].alignment = align_center
    ws2.row_dimensions[1].height = 30

    ws2.merge_cells("A2:L2")
    ws2["A2"] = f"TABLA 2: RESULTADOS CUANTITATIVOS POR COMPETENCIA  |  I.E.: {institucion}  |  AULA: {aula}"
    ws2["A2"].font = subtitle_font
    ws2["A2"].fill = soft_blue_fill
    ws2["A2"].alignment = align_center
    ws2.row_dimensions[2].height = 22

    # 3-row grouped header (rows 4, 5, 6) matching INFORME MODELO.docx
    ws2.merge_cells("A4:A6")
    ws2["A4"] = "ÁREA"
    ws2.merge_cells("B4:B6")
    ws2["B4"] = "COMPETENCIAS"
    ws2.merge_cells("C4:J4")
    ws2["C4"] = "NIVEL DE LOGRO"
    ws2.merge_cells("K4:L5")
    ws2["K4"] = "ESTUDIANTES EVALUADOS"

    for coord in ("A4", "B4", "C4", "K4"):
        ws2[coord].font = hdr_white_font
        ws2[coord].fill = navy_fill
        ws2[coord].alignment = align_center

    grade_titles = [
        ("C5:D5", "C5", "INICIO (C)", "C"),
        ("E5:F5", "E5", "PROCESO (B)", "B"),
        ("G5:H5", "G5", "LOGRADO (A)", "A"),
        ("I5:J5", "I5", "LOGRO DESTACADO (AD)", "AD"),
    ]
    for rng, tl, label, g in grade_titles:
        ws2.merge_cells(rng)
        ws2[tl] = label
        ws2[tl].font = nl_fonts[g]
        ws2[tl].fill = nl_header_fills[g]
        ws2[tl].alignment = align_center

    sub_cols_2 = [
        (3, "N°", "C"), (4, "%", "C"),
        (5, "N°", "B"), (6, "%", "B"),
        (7, "N°", "A"), (8, "%", "A"),
        (9, "N°", "AD"), (10, "%", "AD"),
        (11, "N°", None), (12, "%", None),
    ]
    for col, txt, g in sub_cols_2:
        cell = ws2.cell(6, col, txt)
        cell.alignment = align_center
        if g:
            cell.font = nl_fonts[g]
            cell.fill = nl_header_fills[g]
        else:
            cell.font = hdr_font
            cell.fill = mid_blue_fill

    for r in (4, 5, 6):
        for c in range(1, 13):
            ws2.cell(r, c).border = border_cell
    ws2.row_dimensions[4].height = 22
    ws2.row_dimensions[5].height = 22
    ws2.row_dimensions[6].height = 20

    # Populate competency rows referencing Sheet 1 via live formulas
    cur_r2 = 7
    area_row_ranges_ws2: Dict[str, Tuple[int, int]] = {}  # sheet_name -> (start_row, end_row)
    flat_idx = 0

    for area in areas:
        a_start = cur_r2
        for comp in area["competencies"]:
            s1_col = get_column_letter(3 + flat_idx)
            r_c_cnt, r_c_pct = nl_summary_rows["C"]
            r_b_cnt, r_b_pct = nl_summary_rows["B"]
            r_a_cnt, r_a_pct = nl_summary_rows["A"]
            r_ad_cnt, r_ad_pct = nl_summary_rows["AD"]

            row_fill = zebra_fill if (cur_r2 % 2 == 0) else white_fill

            ws2.cell(cur_r2, 1, area["full_name"]).font = bold_font
            ws2.cell(cur_r2, 1).alignment = align_center
            ws2.cell(cur_r2, 1).fill = meta_label_fill

            ws2.cell(cur_r2, 2, comp["description"]).font = body_font
            ws2.cell(cur_r2, 2).alignment = align_left
            ws2.cell(cur_r2, 2).fill = row_fill

            # Linked live formulas to Sheet 1 summary rows
            formula_cells = [
                (3, f"={s1_ref}!{s1_col}{r_c_cnt}", "0"),
                (4, f"={s1_ref}!{s1_col}{r_c_pct}", "0.0%"),
                (5, f"={s1_ref}!{s1_col}{r_b_cnt}", "0"),
                (6, f"={s1_ref}!{s1_col}{r_b_pct}", "0.0%"),
                (7, f"={s1_ref}!{s1_col}{r_a_cnt}", "0"),
                (8, f"={s1_ref}!{s1_col}{r_a_pct}", "0.0%"),
                (9, f"={s1_ref}!{s1_col}{r_ad_cnt}", "0"),
                (10, f"={s1_ref}!{s1_col}{r_ad_pct}", "0.0%"),
                (11, f"=C{cur_r2}+E{cur_r2}+G{cur_r2}+I{cur_r2}", "0"),
                (12, f"=IF(K{cur_r2}=0,0,1)", "0.0%"),
            ]
            for col, formula, num_fmt in formula_cells:
                cell = ws2.cell(cur_r2, col, formula)
                cell.font = bold_font if col == 11 else body_font
                cell.alignment = align_center
                cell.fill = row_fill
                cell.number_format = num_fmt

            for c in range(1, 13):
                ws2.cell(cur_r2, c).border = border_cell

            ws2.row_dimensions[cur_r2].height = 30
            cur_r2 += 1
            flat_idx += 1

        a_end = cur_r2 - 1
        area_row_ranges_ws2[area["sheet_name"]] = (a_start, a_end)
        if a_end > a_start:
            ws2.merge_cells(start_row=a_start, start_column=1, end_row=a_end, end_column=1)

    # Total Row at bottom of Table 2
    if cur_r2 > 7:
        last_comp_r2 = cur_r2 - 1
        ws2.merge_cells(start_row=cur_r2, start_column=1, end_row=cur_r2, end_column=2)
        ws2.cell(cur_r2, 1, "TOTAL GENERAL DE CALIFICACIONES").font = bold_font
        ws2.cell(cur_r2, 1).alignment = align_center

        tot_f2 = [
            (3, f"=SUM(C7:C{last_comp_r2})", "0"),
            (4, f"=IF(K{cur_r2}=0,0,C{cur_r2}/K{cur_r2})", "0.0%"),
            (5, f"=SUM(E7:E{last_comp_r2})", "0"),
            (6, f"=IF(K{cur_r2}=0,0,E{cur_r2}/K{cur_r2})", "0.0%"),
            (7, f"=SUM(G7:G{last_comp_r2})", "0"),
            (8, f"=IF(K{cur_r2}=0,0,G{cur_r2}/K{cur_r2})", "0.0%"),
            (9, f"=SUM(I7:I{last_comp_r2})", "0"),
            (10, f"=IF(K{cur_r2}=0,0,I{cur_r2}/K{cur_r2})", "0.0%"),
            (11, f"=SUM(K7:K{last_comp_r2})", "0"),
            (12, f"=IF(K{cur_r2}=0,0,1)", "0.0%"),
        ]
        for col, formula, num_fmt in tot_f2:
            cell = ws2.cell(cur_r2, col, formula)
            cell.font = bold_font
            cell.alignment = align_center
            cell.number_format = num_fmt

        for c in range(1, 13):
            ws2.cell(cur_r2, c).fill = total_fill
            ws2.cell(cur_r2, c).border = border_total
        ws2.row_dimensions[cur_r2].height = 24

    for col, w in enumerate([26, 52, 8, 9, 8, 9, 8, 9, 8, 9, 10, 10], start=1):
        ws2.column_dimensions[get_column_letter(col)].width = w
    ws2.freeze_panes = "C7"
    ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 1
    ws2.sheet_properties.pageSetUpPr.fitToPage = True

    # =========================================================================
    # SHEET 3: TABLA 3 — RESULTADOS CUANTITATIVOS POR ÁREA
    # =========================================================================
    ws3 = wb.create_sheet(title="3. Resultados por Área")
    ws3.views.sheetView[0].showGridLines = True
    s2_ref = "'2. Resultados por Competencia'"

    ws3.merge_cells("A1:K1")
    ws3["A1"] = f"CONSOLIDACIÓN DE EVALUACIÓN — {trimester} TRIMESTRE {anio}".strip()
    ws3["A1"].font = title_font
    ws3["A1"].fill = navy_fill
    ws3["A1"].alignment = align_center
    ws3.row_dimensions[1].height = 30

    ws3.merge_cells("A2:K2")
    ws3["A2"] = f"TABLA 3: RESULTADOS CUANTITATIVOS POR ÁREA  |  I.E.: {institucion}  |  AULA: {aula}"
    ws3["A2"].font = subtitle_font
    ws3["A2"].fill = soft_blue_fill
    ws3["A2"].alignment = align_center
    ws3.row_dimensions[2].height = 22

    # 3-row grouped header (rows 4, 5, 6) matching INFORME MODELO.docx Table 3
    ws3.merge_cells("A4:A6")
    ws3["A4"] = "ÁREAS"
    ws3.merge_cells("B4:I4")
    ws3["B4"] = "NIVEL DE LOGRO"
    ws3.merge_cells("J4:K5")
    ws3["J4"] = "CALIFICACIONES EVALUADAS"

    for coord in ("A4", "B4", "J4"):
        ws3[coord].font = hdr_white_font
        ws3[coord].fill = navy_fill
        ws3[coord].alignment = align_center

    grade_titles_3 = [
        ("B5:C5", "B5", "INICIO (C)", "C"),
        ("D5:E5", "D5", "PROCESO (B)", "B"),
        ("F5:G5", "F5", "LOGRADO (A)", "A"),
        ("H5:I5", "H5", "LOGRO DESTACADO (AD)", "AD"),
    ]
    for rng, tl, label, g in grade_titles_3:
        ws3.merge_cells(rng)
        ws3[tl] = label
        ws3[tl].font = nl_fonts[g]
        ws3[tl].fill = nl_header_fills[g]
        ws3[tl].alignment = align_center

    sub_cols_3 = [
        (2, "N°", "C"), (3, "%", "C"),
        (4, "N°", "B"), (5, "%", "B"),
        (6, "N°", "A"), (7, "%", "A"),
        (8, "N°", "AD"), (9, "%", "AD"),
        (10, "N°", None), (11, "%", None),
    ]
    for col, txt, g in sub_cols_3:
        cell = ws3.cell(6, col, txt)
        cell.alignment = align_center
        if g:
            cell.font = nl_fonts[g]
            cell.fill = nl_header_fills[g]
        else:
            cell.font = hdr_font
            cell.fill = mid_blue_fill

    for r in (4, 5, 6):
        for c in range(1, 12):
            ws3.cell(r, c).border = border_cell
    ws3.row_dimensions[4].height = 22
    ws3.row_dimensions[5].height = 22
    ws3.row_dimensions[6].height = 20

    # Populate one row per Area, summing its competency rows from Sheet 2 via live formulas
    cur_r3 = 7
    for idx_a, area in enumerate(areas):
        a_start, a_end = area_row_ranges_ws2[area["sheet_name"]]
        row_fill = zebra_fill if idx_a % 2 == 1 else white_fill

        c_area = ws3.cell(cur_r3, 1, area["full_name"])
        c_area.font = bold_font
        c_area.alignment = align_left
        c_area.fill = row_fill

        f_cells_3 = [
            (2, f"=SUM({s2_ref}!C{a_start}:C{a_end})", "0"),
            (3, f"=IF(J{cur_r3}=0,0,B{cur_r3}/J{cur_r3})", "0.0%"),
            (4, f"=SUM({s2_ref}!E{a_start}:E{a_end})", "0"),
            (5, f"=IF(J{cur_r3}=0,0,D{cur_r3}/J{cur_r3})", "0.0%"),
            (6, f"=SUM({s2_ref}!G{a_start}:G{a_end})", "0"),
            (7, f"=IF(J{cur_r3}=0,0,F{cur_r3}/J{cur_r3})", "0.0%"),
            (8, f"=SUM({s2_ref}!I{a_start}:I{a_end})", "0"),
            (9, f"=IF(J{cur_r3}=0,0,H{cur_r3}/J{cur_r3})", "0.0%"),
            (10, f"=B{cur_r3}+D{cur_r3}+F{cur_r3}+H{cur_r3}", "0"),
            (11, f"=IF(J{cur_r3}=0,0,1)", "0.0%"),
        ]
        for col, formula, num_fmt in f_cells_3:
            cell = ws3.cell(cur_r3, col, formula)
            cell.font = bold_font if col == 10 else body_font
            cell.alignment = align_center
            cell.fill = row_fill
            cell.number_format = num_fmt

        for c in range(1, 12):
            ws3.cell(cur_r3, c).border = border_cell

        ws3.row_dimensions[cur_r3].height = 24
        cur_r3 += 1

    # Total Row at bottom of Table 3
    if cur_r3 > 7:
        last_a_r3 = cur_r3 - 1
        ws3.cell(cur_r3, 1, "TOTAL GENERAL").font = bold_font
        ws3.cell(cur_r3, 1).alignment = align_left

        tot_f3 = [
            (2, f"=SUM(B7:B{last_a_r3})", "0"),
            (3, f"=IF(J{cur_r3}=0,0,B{cur_r3}/J{cur_r3})", "0.0%"),
            (4, f"=SUM(D7:D{last_a_r3})", "0"),
            (5, f"=IF(J{cur_r3}=0,0,D{cur_r3}/J{cur_r3})", "0.0%"),
            (6, f"=SUM(F7:F{last_a_r3})", "0"),
            (7, f"=IF(J{cur_r3}=0,0,F{cur_r3}/J{cur_r3})", "0.0%"),
            (8, f"=SUM(H7:H{last_a_r3})", "0"),
            (9, f"=IF(J{cur_r3}=0,0,H{cur_r3}/J{cur_r3})", "0.0%"),
            (10, f"=SUM(J7:J{last_a_r3})", "0"),
            (11, f"=IF(J{cur_r3}=0,0,1)", "0.0%"),
        ]
        for col, formula, num_fmt in tot_f3:
            cell = ws3.cell(cur_r3, col, formula)
            cell.font = bold_font
            cell.alignment = align_center
            cell.number_format = num_fmt

        for c in range(1, 12):
            ws3.cell(cur_r3, c).fill = total_fill
            ws3.cell(cur_r3, c).border = border_total
        ws3.row_dimensions[cur_r3].height = 25

    for col, w in enumerate([44, 9, 10, 9, 10, 9, 10, 9, 10, 11, 10], start=1):
        ws3.column_dimensions[get_column_letter(col)].width = w
    ws3.freeze_panes = "B7"
    ws3.page_setup.orientation = ws3.ORIENTATION_LANDSCAPE
    ws3.page_setup.fitToWidth = 1
    ws3.page_setup.fitToHeight = 1
    ws3.sheet_properties.pageSetUpPr.fitToPage = True

    output = io.BytesIO()
    wb.save(output)
    wb.close()
    output.seek(0)
    return output
