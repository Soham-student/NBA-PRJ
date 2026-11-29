"""Excel download: the course workbook layout (colours, merges, logos) filled
with live formulas. input_sheets/input_sheet.xlsx is used as the style template.
"""
from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation

from formula_values import save_with_values

TEMPLATE = Path(__file__).resolve().parent / "input_sheets" / "input_sheet.xlsx"
BLOCKS = (14, 350, 661)  # first student row of Step-1, Step-2, Step-3 in the template
SIZE = 291               # students in each template block
COS = ["CO1", "CO2", "CO3", "CO4", "CO5"]
# static values in the sample's Table F that differ from its Table 7: (CO, PO index) -> value
TABLE_F_FIXED = {("CO5", 3): 2}  # CO5-PO4


def table_f_mapping(cfg: dict, defaults: dict) -> dict:
    """CO-PO mapping used in Table F: the form's mapping, except where the course
    workbook's own Table F differs from Table 7 and the form value is untouched."""
    result = {co: list(cfg["mapping"][co]) for co in COS}
    for (co, j), value in TABLE_F_FIXED.items():
        if cfg["mapping"][co][j] == defaults["mapping"][co][j]:
            result[co][j] = value
    return result


def _text(cell, value):
    """Write user supplied text as text, so '=...' can never become a formula."""
    cell.value = ILLEGAL_CHARACTERS_RE.sub("", str(value))
    cell.data_type = "s"


def _number(x):
    return int(x) if float(x).is_integer() else x


def _resize(ws, n: int):
    """Rebuild the attainment tab so each of the three student blocks has n rows.

    Returns a function mapping a template row (outside the blocks) to its new row.
    """
    def moved(row: int) -> int:
        return row + sum(n - SIZE for start in BLOCKS if row >= start + SIZE)

    plan, previous = [], 1  # (template row, is student row), in output order
    for start in BLOCKS:
        plan += [(r, False) for r in range(previous, start)]
        plan += [(start + min(i, SIZE - 1), True) for i in range(n)]
        previous = start + SIZE
    plan += [(r, False) for r in range(previous, ws.max_row + 1)]

    cells = {}
    for (r, c), cell in ws._cells.items():
        cells.setdefault(r, []).append((c, cell.value, cell._style))
    heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height is not None}
    merges = [CellRange(str(m)) for m in ws.merged_cells.ranges]

    ws._cells.clear()
    ws.merged_cells.ranges = set()
    ws.row_dimensions.clear()
    for new, (old, is_student) in enumerate(plan, start=1):
        for c, value, style in cells.get(old, []):
            ws.cell(new, c, None if is_student else value)._style = copy(style)
        if old in heights:
            ws.row_dimensions[new].height = heights[old]
    for m in merges:
        m.shift(row_shift=moved(m.min_row) - m.min_row)
        ws.merged_cells.add(m)  # record only: keeps each cell's template borders
    return moved


def _popup(ws, cells: str, title: str, message: str):
    """Show a small box with the formula when the cell is selected."""
    box = DataValidation(showInputMessage=True, showErrorMessage=False,
                         promptTitle=title[:32], prompt=message[:255])
    box.add(cells)
    ws.add_data_validation(box)


def build_excel(cfg: dict, students: list[dict], defaults: dict) -> bytes:
    wb = load_workbook(TEMPLATE, rich_text=True)
    t1, t2, t3, t4 = wb.worksheets
    wb._external_links = []  # template links to a file on someone's PC
    n = len(students)
    row = _resize(t3, n)
    s1, s2, s3 = (row(start - 1) + 1 for start in BLOCKS)

    def ref(ws, cell):
        return f"'{ws.title}'!{cell}"

    # ---- course details (template text is kept unless the form changed it)
    changed = lambda key: cfg[key] != defaults[key]
    if changed("course_name") or changed("course_code"):
        _text(t1["B7"], f"Course: {cfg['course_name']}({cfg['course_code']})")
        _text(t4["B2"], cfg["course_name"])
        _text(t4["B3"], cfg["course_code"])
    if changed("class_name"):
        _text(t1["H7"], f"Class: {cfg['class_name']}")
        _text(t4["D2"], cfg["class_name"])
    if changed("semester"):
        _text(t1["M7"], f"Semester: {cfg['semester']}")
        _text(t4["D3"], cfg["semester"])

    # ---- Tab 1 mapping -> Tab 2 and Table F
    for i, co in enumerate(COS):
        for j, value in enumerate(cfg["mapping"][co]):
            c = col(3 + j)
            t1[f"{c}{81 + i}"] = value
            t2[f"{c}{5 + i}"] = "=" + ref(t1, f"{c}{81 + i}")
    for j in range(15):
        c = col(3 + j)
        t1[f"{c}86"] = f'=ROUND(IF(COUNTIF({c}81:{c}85,"<>0")=0,0,AVERAGEIF({c}81:{c}85,"<>0")),2)'
        t1[f"{c}87"] = f"=ROUND({c}86*{ref(t3, f'$P${row(1000)}')}/3,2)"
    t2["F39"] = "=30*1/2"
    t2["G52"] = "=SUM(G47:G51)"

    # ---- weight table: linked to Tab 2 unless the form overrides a CO
    for i, co in enumerate(COS):
        linked = list(cfg["weights"][co]) == list(defaults["weights"][co])
        for j, w in enumerate(cfg["weights"][co]):
            t3.cell(4 + i, 5 + j).value = "=" + ref(t2, f"{col(2 + j)}{57 + i}") if linked else _number(w)
        t3.cell(4 + i, 11).value = f"=SUM(E{4 + i}:J{4 + i})"

    # ---- Step-2 header rows
    for c in range(3, 33):
        i, tool = divmod(c - 3, 6)
        t3.cell(row(348), c).value = _number(cfg["max_marks"][COS[i]][tool])
        t3.cell(row(349), c).value = f"=${col(5 + tool)}${4 + i}"

    int_f = cfg["internal_pct"] / 100
    int_s, end_s = f"{int_f:.10g}", f"{1 - int_f:.10g}"
    totals = ["M", "Q", "U", "Y", "AC"]
    step3 = list(zip("CDEFG", ["C", "I", "O", "U", "AA"], ["H", "N", "T", "Z", "AF"],
                     [("K", "L", "M"), ("O", "P", "Q"), ("S", "T", "U"), ("W", "X", "Y"), ("AA", "AB", "AC")]))

    # ---- one row per student in each step
    for k, s in enumerate(students):
        a, b, c3 = s1 + k, s2 + k, s3 + k
        sr = s["sr"]
        if isinstance(sr, (int, float)):
            t3.cell(a, 1).value = sr
        else:
            _text(t3.cell(a, 1), sr)
        _text(t3.cell(a, 2), s["name"])
        for i, co in enumerate(COS):
            for tool, mark in enumerate(s["marks"][co]):
                t3.cell(a, 3 + i * 6 + tool).value = _number(mark)
        t3[f"A{b}"], t3[f"B{b}"] = f"=A{a}", f"=B{a}"
        for c in range(3, 33):
            x = col(c)
            t3.cell(b, c).value = f"=IF({x}${row(348)}=0,0,ROUND({x}{a}*{x}${row(349)}/{x}${row(348)},2))"
        t3[f"A{c3}"], t3[f"B{c3}"] = f"=A{b}", f"=B{b}"
        t3[f"H{c3}"] = _number(s["end"])
        t3[f"I{c3}"] = f"=100*H{c3}/{cfg['end_max']:.10g}"
        for src, first, last, (internal, end, total) in step3:
            t3[f"{src}{c3}"] = f"=SUM({first}{b}:{last}{b})"
            t3[f"{internal}{c3}"] = f"=ROUND({src}{c3}*{int_s},2)"
            t3[f"{end}{c3}"] = f"=ROUND(I{c3}*{end_s},2)"
            t3[f"{total}{c3}"] = f"=SUM({internal}{c3}:{end}{c3})"

    # ---- Step-3 labels
    pct_i, pct_e = f"{cfg['internal_pct']:g}", f"{100 - cfg['internal_pct']:g}"
    t3[f"A{row(656)}"] = f"Step-3 COs through {pct_i}% Internal marks and {pct_e}% contribution of Endterm marks"
    t3[f"H{row(660)}"] = f"End Term ({cfg['end_max']:g})"
    for _, _, _, (internal, end, _) in step3:
        t3[f"{internal}{row(660)}"] = f"Internal Assessment-{pct_i}% "
        t3[f"{end}{row(660)}"] = f"End term Assessment {pct_e}%"

    # ---- averages, Table A, Table B
    l3, l2, l1 = (f"{cfg[k]:.10g}" for k in ("level3", "level2", "level1"))

    def level(cell):
        return f"=IF({cell}>={l3},3,IF({cell}>={l2},2,IF({cell}>={l1},1,0)))"

    d_f = cfg["direct_pct"] / 100
    d, ind = f"{d_f:.10g}", f"{1 - d_f:.10g}"
    custom_levels = any(changed(k) for k in ("level3", "level2", "level1"))
    avg, panel = row(980), row(981)
    for i, (co, x) in enumerate(zip(COS, totals)):
        r = row(995 + i)
        t3[f"{x}{avg}"] = f"=ROUND(AVERAGE({x}{s3}:{x}{s3 + n - 1}),2)"
        t3[f"{x}{panel}"] = level(f"{x}{avg}")
        t3[f"C{r}"] = _number(cfg["target"][co])
        if custom_levels:
            t3[f"D{r}"] = f">={l3}%"
            t3[f"E{r}"] = f"{l2}% to <{l3}%"
            t3[f"F{r}"] = f"{l1}% to <{l2}%"
        t3[f"K{r}"] = f"={x}{avg}"
        t3[f"L{r}"] = _number(cfg["indirect"][co])
        t3[f"M{r}"] = f"=ROUND({d}*K{r}+{ind}*L{r},2)"
        t3[f"N{r}"] = level(f"M{r}")
        t3[f"O{r}"] = _number(cfg["ia_level"][co])
        t3[f"P{r}"] = f"=ROUND({d}*N{r}+{ind}*O{r},2)"
        t3[f"T{r}"] = f'=IF(M{r}>=C{r},"Attained","Not attained")'
    avg_co = row(1000)
    t3[f"P{avg_co}"] = f"=ROUND(AVERAGE(P{row(995)}:P{row(999)}),2)"

    # ---- Table F
    first, last, target, actual = row(1004), row(1008), row(1009), row(1010)
    table_f = table_f_mapping(cfg, defaults)
    for j in range(15):
        c = col(3 + j)
        for i, co in enumerate(COS):
            value = table_f[co][j]
            t3[f"{c}{first + i}"] = "=" + ref(t1, f"{c}{81 + i}") if value == cfg["mapping"][co][j] else value
        t3[f"{c}{target}"] = f'=ROUND(IF(COUNTIF({c}{first}:{c}{last},"<>0")=0,0,AVERAGEIF({c}{first}:{c}{last},"<>0")),2)'
        t3[f"{c}{actual}"] = f"=ROUND(({c}{target}*$P${avg_co})/3,2)"

    # ---- formula pop-ups: exact formula on single cells, first-row example on student columns
    for start, step, columns in ((s2, "Step-2", range(1, 33)),
                                 (s3, "Step-3", [c for c in range(1, 30) if c not in (8, 10, 14, 18, 22, 26)])):
        for c in columns:
            x = col(c)
            _popup(t3, f"{x}{start}:{x}{start + n - 1}", f"{step} formula",
                   f"First row: {t3[f'{x}{start}'].value}\nThis row's formula is in the formula bar.")
    in_blocks = set(range(s2, s2 + n)) | set(range(s3, s3 + n))
    for ws in (t1, t2, t3):
        for cells in ws.iter_rows():
            for cell in cells:
                if cell.data_type == "f" and not (ws is t3 and cell.row in in_blocks):
                    _popup(ws, cell.coordinate, f"Formula in {cell.coordinate}", cell.value)

    wb.calculation.fullCalcOnLoad = True
    return save_with_values(wb)
