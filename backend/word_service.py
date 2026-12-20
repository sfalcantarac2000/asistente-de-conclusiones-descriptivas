import io
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from backend.consolidation_service import (
    REPORT_NL_ORDER,
    VALID_NL,
    _collect_report_areas,
    _format_aula,
    extract_trimester_roman,
)

ROOT_DIR = Path(__file__).resolve().parent.parent
WORD_TEMPLATE_PATH = ROOT_DIR / "templates" / "INFORME_BASE_DE_DATOS.docx"

COLOR_HDR_BLUE = "DBE5F1"
COLOR_HDR_T2 = "C6D9F1"
COLOR_NL_BG = {
    "C": "FF0000",
    "B": "FFFF00",
    "A": "92D050",
    "AD": "00B050",
}
COLOR_NL_FONT = {
    "C": RGBColor(0xFF, 0xFF, 0xFF),
    "B": RGBColor(0x00, 0x00, 0x00),
    "A": RGBColor(0x00, 0x00, 0x00),
    "AD": RGBColor(0xFF, 0xFF, 0xFF),
}


def build_consolidation_docx_filename(periodo: str) -> str:
    roman = extract_trimester_roman(periodo)
    return f"CONSOLIDACIÓN DE EVALUACIÓN {roman} TRIMESTRE.docx"


def _set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:shd")):
        tcPr.remove(existing)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=40, bottom=40, left=60, right=60):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_text_direction(cell, direction: str = "btLr"):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:textDirection")):
        tcPr.remove(existing)
    td = OxmlElement("w:textDirection")
    td.set(qn("w:val"), direction)
    tcPr.append(td)


def _set_table_borders(table, color="595959", sz="4"):
    tblPr = table._tbl.tblPr
    for existing in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_row_height(row, height_cm: float, rule: str = "atLeast"):
    trPr = row._tr.get_or_add_trPr()
    for existing in trPr.findall(qn("w:trHeight")):
        trPr.remove(existing)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(round(height_cm * 567))))
    trHeight.set(qn("w:hRule"), rule)
    trPr.append(trHeight)


def _set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def _set_cell_width_dxa(cell, dxa: int):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcW")):
        tcPr.remove(existing)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(int(dxa)))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def _set_table_col_widths(table, widths_cm: List[float]):
    tbl = table._tbl
    tblPr = tbl.tblPr
    for existing in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(existing)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    total_dxa = sum(int(round(w * 567)) for w in widths_cm)
    for existing in tblPr.findall(qn("w:tblW")):
        tblPr.remove(existing)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    for existing in tbl.findall(qn("w:tblGrid")):
        tbl.remove(existing)
    tblGrid = OxmlElement("w:tblGrid")
    for w in widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(w * 567))))
        tblGrid.append(gc)
    tblPr.addnext(tblGrid)


def _write_cell(
    cell,
    text: str,
    *,
    bold: bool = False,
    size_pt: float = 8.5,
    align=WD_ALIGN_PARAGRAPH.CENTER,
    color: Optional[RGBColor] = None,
    bg: Optional[str] = None,
    font_name: str = "Calibri",
    vertical_text: bool = False,
    margins=(35, 35, 55, 55),
):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    p.text = ""
    run = p.add_run(str(text))
    run.bold = bold
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if color is not None:
        run.font.color.rgb = color
    if bg:
        _set_cell_shading(cell, bg)
    if vertical_text:
        _set_cell_text_direction(cell, "btLr")
    _set_cell_margins(cell, *margins)


def _fmt_int2(val: int) -> str:
    return f"{val:02d}"


def _calc_pct_int(count: int, total: int) -> int:
    if total <= 0:
        return 0
    return int(round((count / total) * 100))


def _clear_document_body(doc: Document):
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def _add_section_heading(
    doc: Document,
    text: str,
    size_pt: float = 11.5,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 6,
    space_after: float = 6,
):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
    return p


def generate_consolidation_docx(
    schema: Dict[str, Any],
    values: Dict[str, Any],
    docente: str = "",
) -> io.BytesIO:
    """Generate the Consolidation Report in Word (.docx) matching INFORME MODELO.docx."""
    if WORD_TEMPLATE_PATH.exists():
        doc = Document(str(WORD_TEMPLATE_PATH))
        _clear_document_body(doc)
    else:
        doc = Document()

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(21.0)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.3)
    sec.left_margin = Cm(0.9)
    sec.right_margin = Cm(0.9)

    usable_width_cm = 27.9
    info = schema.get("info", {})
    trimester = extract_trimester_roman(info.get("periodo", ""))
    anio = info.get("anio", "") or ""
    institucion = info.get("institucion", "") or ""
    aula = _format_aula(info)

    students = schema.get("students_master") or (
        schema["sheets"][0]["students"] if schema.get("sheets") else []
    )
    areas = _collect_report_areas(schema, values, include_unfilled_areas=False)

    flat_comps: List[Dict[str, Any]] = []
    area_stats: List[Dict[str, Any]] = []

    for area in areas:
        sname = area["sheet_name"]
        svals = values.get(sname, {})
        a_counts = {g: 0 for g in REPORT_NL_ORDER}
        a_evaluated = 0
        a_comps_stats = []

        for comp in area["competencies"]:
            code = comp["code"]
            c_counts = {g: 0 for g in REPORT_NL_ORDER}
            c_evaluated = 0
            st_grades: Dict[str, str] = {}

            for st in students:
                raw_nl = svals.get(st["id"], {}).get(code, {}).get("nl", "")
                nl = str(raw_nl or "").strip().upper()
                if nl in VALID_NL:
                    st_grades[st["id"]] = nl
                    c_counts[nl] += 1
                    c_evaluated += 1
                else:
                    st_grades[st["id"]] = ""

            c_pcts = {g: _calc_pct_int(c_counts[g], c_evaluated) for g in REPORT_NL_ORDER}
            comp_stat = {
                "sheet_name": sname,
                "area_full_name": area["full_name"],
                "code": code,
                "description": comp["description"],
                "grades": st_grades,
                "counts": c_counts,
                "pcts": c_pcts,
                "evaluated": c_evaluated,
            }
            flat_comps.append(comp_stat)
            a_comps_stats.append(comp_stat)

            for g in REPORT_NL_ORDER:
                a_counts[g] += c_counts[g]
            a_evaluated += c_evaluated

        a_pcts = {g: _calc_pct_int(a_counts[g], a_evaluated) for g in REPORT_NL_ORDER}
        area_stats.append(
            {
                "sheet_name": sname,
                "full_name": area["full_name"],
                "competencies": a_comps_stats,
                "counts": a_counts,
                "pcts": a_pcts,
                "evaluated": a_evaluated,
            }
        )

    _add_section_heading(
        doc,
        f"CONSOLIDACIÓN DE EVALUACIÓN {trimester} TRIMESTRE",
        size_pt=14,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=4,
    )
    _add_section_heading(
        doc,
        "EVALUACIÓN POR ESTUDIANTE",
        size_pt=11,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        space_before=2,
        space_after=4,
    )

    t_meta = doc.add_table(rows=1, cols=6)
    t_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t_meta)
    meta_widths = [2.4, 6.2, 1.8, 3.6, 4.6, usable_width_cm - (2.4 + 6.2 + 1.8 + 3.6 + 4.6)]
    _set_table_col_widths(t_meta, meta_widths)
    _set_row_height(t_meta.rows[0], 0.65)
    meta_cells = t_meta.rows[0].cells
    meta_vals = [
        ("DOCENTE", True, COLOR_HDR_BLUE, WD_ALIGN_PARAGRAPH.CENTER),
        (docente.strip().upper() if docente.strip() else "", False, None, WD_ALIGN_PARAGRAPH.LEFT),
        ("AULA", True, COLOR_HDR_BLUE, WD_ALIGN_PARAGRAPH.CENTER),
        (aula, False, None, WD_ALIGN_PARAGRAPH.CENTER),
        ("INSTITUCIÓN EDUCATIVA", True, COLOR_HDR_BLUE, WD_ALIGN_PARAGRAPH.CENTER),
        (institucion, False, None, WD_ALIGN_PARAGRAPH.CENTER),
    ]
    for idx_m, (txt, bld, bg, al) in enumerate(meta_vals):
        _set_cell_width_dxa(meta_cells[idx_m], int(round(meta_widths[idx_m] * 567)))
        _write_cell(meta_cells[idx_m], txt, bold=bld, size_pt=9, align=al, bg=bg)

    n_comps = max(len(flat_comps), 1)
    left_w = [0.85, 5.15, 0.80]
    comp_w = round((usable_width_cm - sum(left_w)) / n_comps, 3)
    t1_widths = left_w + [comp_w] * n_comps

    n_rows_t1 = 2 + len(students) + 8 + 1
    t1 = doc.add_table(rows=n_rows_t1, cols=3 + n_comps)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t1)
    _set_table_col_widths(t1, t1_widths)

    _set_row_header(t1.rows[0])
    _set_row_header(t1.rows[1])
    _set_row_height(t1.rows[0], 0.55)
    _set_row_height(t1.rows[1], 4.2, rule="exact")

    _write_cell(t1.cell(0, 0).merge(t1.cell(1, 0)), "N°", bold=True, size_pt=8, bg=COLOR_HDR_BLUE)
    _write_cell(t1.cell(0, 1).merge(t1.cell(1, 2)), "ESTUDIANTES", bold=True, size_pt=9, bg=COLOR_HDR_BLUE)
    _write_cell(t1.cell(0, 3).merge(t1.cell(0, 2 + n_comps)), "COMPETENCIAS", bold=True, size_pt=9, bg=COLOR_HDR_BLUE)

    for idx_c, comp in enumerate(flat_comps):
        cell = t1.cell(1, 3 + idx_c)
        _set_cell_width_dxa(cell, int(round(comp_w * 567)))
        _write_cell(
            cell,
            comp["description"],
            bold=True,
            size_pt=7.2,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg=COLOR_HDR_BLUE,
            vertical_text=True,
            margins=(30, 30, 25, 25),
        )

    for idx_s, st in enumerate(students):
        r_idx = 2 + idx_s
        row = t1.rows[r_idx]
        _set_row_cant_split(row)
        _set_row_height(row, 0.45)

        _write_cell(row.cells[0], str(idx_s + 1), bold=False, size_pt=7.8)
        name_cell = row.cells[1].merge(row.cells[2])
        _write_cell(
            name_cell,
            st["nombres"],
            bold=False,
            size_pt=7.8,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            margins=(25, 25, 60, 40),
        )

        for idx_c, comp in enumerate(flat_comps):
            nl = comp["grades"].get(st["id"], "")
            cell = row.cells[3 + idx_c]
            if nl in COLOR_NL_BG:
                _write_cell(
                    cell,
                    nl,
                    bold=True,
                    size_pt=7.8,
                    color=COLOR_NL_FONT[nl],
                    bg=COLOR_NL_BG[nl],
                    margins=(20, 20, 20, 20),
                )
            else:
                _write_cell(cell, "", size_pt=7.8, margins=(20, 20, 20, 20))

    sum_start = 2 + len(students)
    label_cell = t1.cell(sum_start, 1).merge(t1.cell(sum_start + 7, 1))
    _write_cell(
        label_cell,
        f"NIVEL DE DESARROLLO DE LAS COMPETENCIAS\nPERÍODO {anio}".strip(),
        bold=True,
        size_pt=8.5,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg=COLOR_HDR_BLUE,
    )

    for g_idx, grade in enumerate(REPORT_NL_ORDER):
        r_cnt = sum_start + g_idx * 2
        r_pct = r_cnt + 1
        _set_row_cant_split(t1.rows[r_cnt])
        _set_row_cant_split(t1.rows[r_pct])
        _set_row_height(t1.rows[r_cnt], 0.40)
        _set_row_height(t1.rows[r_pct], 0.40)

        g_cell = t1.cell(r_cnt, 0).merge(t1.cell(r_pct, 0))
        _write_cell(g_cell, grade, bold=True, size_pt=8.5, color=COLOR_NL_FONT[grade], bg=COLOR_NL_BG[grade])
        _write_cell(t1.cell(r_cnt, 2), "N°", bold=True, size_pt=7.5)
        _write_cell(t1.cell(r_pct, 2), "%", bold=True, size_pt=7.5)

        for idx_c, comp in enumerate(flat_comps):
            if comp["evaluated"] > 0:
                cnt_txt = _fmt_int2(comp["counts"][grade])
                pct_txt = _fmt_int2(comp["pcts"][grade])
            else:
                cnt_txt = ""
                pct_txt = ""
            _write_cell(t1.cell(r_cnt, 3 + idx_c), cnt_txt, bold=True, size_pt=7.5)
            _write_cell(t1.cell(r_pct, 3 + idx_c), pct_txt, bold=False, size_pt=7.5)

    leg_idx = sum_start + 8
    _set_row_cant_split(t1.rows[leg_idx])
    _set_row_height(t1.rows[leg_idx], 0.65)
    total_cols_t1 = 3 + n_comps
    legend_defs = [
        ("C", "C: Nivel en inicio de alcanzar la competencia"),
        ("B", "B: Nivel en proceso de alcanzar la competencia"),
        ("A", "A: Nivel de logro esperado de la competencia"),
        ("AD", "AD: Nivel destacado de la competencia"),
    ]
    base_span = total_cols_t1 // 4
    rem = total_cols_t1 % 4
    c_cursor = 0
    for i_l, (g, l_text) in enumerate(legend_defs):
        span = base_span + (1 if i_l < rem else 0)
        end_c = c_cursor + span - 1
        m_cell = t1.cell(leg_idx, c_cursor) if span == 1 else t1.cell(leg_idx, c_cursor).merge(t1.cell(leg_idx, end_c))
        _write_cell(
            m_cell,
            l_text,
            bold=True,
            size_pt=7.5,
            color=COLOR_NL_FONT[g],
            bg=COLOR_NL_BG[g],
            margins=(30, 30, 45, 45),
        )
        c_cursor = end_c + 1

    # PAGE BREAK -> TABLE 2
    doc.add_page_break()
    _add_section_heading(doc, "RESULTADOS CUANTITATIVOS POR COMPETENCIA", size_pt=12, space_before=0, space_after=6)

    t2_widths = [4.6, 8.9, 1.44, 1.44, 1.44, 1.44, 1.44, 1.44, 1.44, 1.44, 1.44, 1.44]
    t2 = doc.add_table(rows=3 + len(flat_comps), cols=12)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t2)
    _set_table_col_widths(t2, t2_widths)

    for hr in range(3):
        _set_row_header(t2.rows[hr])
        _set_row_height(t2.rows[hr], 0.58)

    _write_cell(t2.cell(0, 0).merge(t2.cell(2, 0)), "ÁREA", bold=True, size_pt=9.5, bg=COLOR_HDR_T2)
    _write_cell(t2.cell(0, 1).merge(t2.cell(2, 1)), "COMPETENCIAS", bold=True, size_pt=9.5, bg=COLOR_HDR_T2)
    _write_cell(t2.cell(0, 2).merge(t2.cell(0, 9)), "NIVEL DE LOGRO", bold=True, size_pt=9.5, bg=COLOR_HDR_T2)
    _write_cell(t2.cell(0, 10).merge(t2.cell(1, 11)), "ESTUDIANTES\nEVALUADOS", bold=True, size_pt=9, bg=COLOR_HDR_T2)

    for col_start, title, g in ((2, "INICIO", "C"), (4, "PROCESO", "B"), (6, "LOGRADO", "A"), (8, "LOGRO DESTACADO", "AD")):
        _write_cell(t2.cell(1, col_start).merge(t2.cell(1, col_start + 1)), title, bold=True, size_pt=8.5, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])
        _write_cell(t2.cell(2, col_start), "N", bold=True, size_pt=8.5, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])
        _write_cell(t2.cell(2, col_start + 1), "%", bold=True, size_pt=8.5, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])

    _write_cell(t2.cell(2, 10), "N", bold=True, size_pt=8.5, bg=COLOR_HDR_T2)
    _write_cell(t2.cell(2, 11), "%", bold=True, size_pt=8.5, bg=COLOR_HDR_T2)

    r2_cursor = 3
    for a_stat in area_stats:
        a_start = r2_cursor
        for comp in a_stat["competencies"]:
            row = t2.rows[r2_cursor]
            _set_row_cant_split(row)
            _set_row_height(row, 0.72)
            _write_cell(row.cells[1], comp["description"], size_pt=8.8, align=WD_ALIGN_PARAGRAPH.LEFT)

            vals_row = [
                _fmt_int2(comp["counts"]["C"]),
                _fmt_int2(comp["pcts"]["C"]),
                _fmt_int2(comp["counts"]["B"]),
                _fmt_int2(comp["pcts"]["B"]),
                _fmt_int2(comp["counts"]["A"]),
                _fmt_int2(comp["pcts"]["A"]),
                _fmt_int2(comp["counts"]["AD"]),
                _fmt_int2(comp["pcts"]["AD"]),
                _fmt_int2(comp["evaluated"]),
                "100" if comp["evaluated"] > 0 else "00",
            ]
            for i_v, v_txt in enumerate(vals_row):
                _write_cell(row.cells[2 + i_v], v_txt, bold=(i_v == 8), size_pt=9)
            r2_cursor += 1

        a_end = r2_cursor - 1
        a_cell = t2.cell(a_start, 0) if a_end == a_start else t2.cell(a_start, 0).merge(t2.cell(a_end, 0))
        _write_cell(a_cell, a_stat["full_name"], bold=True, size_pt=9, align=WD_ALIGN_PARAGRAPH.CENTER)

    # PAGE BREAK -> TABLE 3
    doc.add_page_break()
    _add_section_heading(doc, "RESULTADOS CUANTITATIVOS POR ÁREA", size_pt=12, space_before=0, space_after=6)

    t3_widths = [9.9, 1.8, 1.8, 1.8, 1.8, 1.8, 1.8, 1.8, 1.8, 1.8, 1.8]
    t3 = doc.add_table(rows=3 + len(area_stats), cols=11)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(t3)
    _set_table_col_widths(t3, t3_widths)

    for hr in range(3):
        _set_row_header(t3.rows[hr])
        _set_row_height(t3.rows[hr], 0.62)

    _write_cell(t3.cell(0, 0).merge(t3.cell(2, 0)), "ÁREAS", bold=True, size_pt=10, bg=COLOR_HDR_T2)
    _write_cell(t3.cell(0, 1).merge(t3.cell(0, 8)), "NIVEL DE LOGRO", bold=True, size_pt=10, bg=COLOR_HDR_T2)
    _write_cell(t3.cell(0, 9).merge(t3.cell(1, 10)), "CALIFICACIONES\nEVALUADAS", bold=True, size_pt=9.5, bg=COLOR_HDR_T2)

    for col_start, title, g in ((1, "INICIO", "C"), (3, "PROCESO", "B"), (5, "LOGRADO", "A"), (7, "LOGRO DESTACADO", "AD")):
        _write_cell(t3.cell(1, col_start).merge(t3.cell(1, col_start + 1)), title, bold=True, size_pt=9, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])
        _write_cell(t3.cell(2, col_start), "N", bold=True, size_pt=9, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])
        _write_cell(t3.cell(2, col_start + 1), "%", bold=True, size_pt=9, color=COLOR_NL_FONT[g], bg=COLOR_NL_BG[g])

    _write_cell(t3.cell(2, 9), "N", bold=True, size_pt=9, bg=COLOR_HDR_T2)
    _write_cell(t3.cell(2, 10), "%", bold=True, size_pt=9, bg=COLOR_HDR_T2)

    for idx_a, a_stat in enumerate(area_stats):
        row = t3.rows[3 + idx_a]
        _set_row_cant_split(row)
        _set_row_height(row, 0.78)
        _write_cell(row.cells[0], a_stat["full_name"], bold=True, size_pt=9.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        vals_a = [
            _fmt_int2(a_stat["counts"]["C"]),
            _fmt_int2(a_stat["pcts"]["C"]),
            _fmt_int2(a_stat["counts"]["B"]),
            _fmt_int2(a_stat["pcts"]["B"]),
            _fmt_int2(a_stat["counts"]["A"]),
            _fmt_int2(a_stat["pcts"]["A"]),
            _fmt_int2(a_stat["counts"]["AD"]),
            _fmt_int2(a_stat["pcts"]["AD"]),
            _fmt_int2(a_stat["evaluated"]),
            "100" if a_stat["evaluated"] > 0 else "00",
        ]
        for i_v, v_txt in enumerate(vals_a):
            _write_cell(row.cells[1 + i_v], v_txt, bold=(i_v == 8), size_pt=9.5)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output
