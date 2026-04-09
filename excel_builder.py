"""
excel_builder.py
Genera el archivo .xlsx a partir del resultado de parse_606().
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from typing import Optional
import math


# ── Paleta ──────────────────────────────────────────────────────────────────
HEADER_BG   = "1F4E79"
TITLE_BG    = "2E75B6"
SUBTOTAL_BG = "D6E4F0"
ALT_BG      = "EBF3FB"
WHITE_BG    = "FFFFFF"
HIGHLIGHT_BG    = "FFD700"   # amarillo dorado para suplidor filtrado
HIGHLIGHT_TEXT  = "7B4F00"

thin  = Side(style="thin",   color="BDD7EE")
thick = Side(style="medium", color="2E75B6")


def _bdr(lft=thin, rgt=thin, top=thin, bot=thin):
    return Border(left=lft, right=rgt, top=top, bottom=bot)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _font(bold=False, size=10, color="000000", name="Arial"):
    return Font(name=name, bold=bold, size=size, color=color)


CUR_FMT = '"RD$" #,##0.00'


# ── Helpers ──────────────────────────────────────────────────────────────────
def _write_title(ws, text: str, ncols: int, row: int, bg: str):
    last_col = get_column_letter(ncols)
    ws.merge_cells(f"A{row}:{last_col}{row}")
    c = ws.cell(row, 1, text)
    c.font   = _font(bold=True, size=13, color="FFFFFF")
    c.fill   = _fill(bg)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 28


def _write_subtitle(ws, text: str, ncols: int, row: int):
    last_col = get_column_letter(ncols)
    ws.merge_cells(f"A{row}:{last_col}{row}")
    c = ws.cell(row, 1, text)
    c.font   = _font(size=10, color="2E75B6")
    c.fill   = _fill(SUBTOTAL_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 17


def _write_header_row(ws, headers: list, row: int):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row, col, h)
        c.font   = _font(bold=True, size=10, color="FFFFFF")
        c.fill   = _fill(HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _bdr(thick, thick, thick, thick)
    ws.row_dimensions[row].height = 22


def _write_total_row(ws, row: int, ncols: int, sum_col_monto: int, sum_col_itbis: int,
                     data_start: int, data_end: int):
    last = get_column_letter(ncols)
    merge_end = get_column_letter(sum_col_monto - 1)
    ws.merge_cells(f"A{row}:{merge_end}{row}")
    c = ws.cell(row, 1, "TOTAL")
    c.font = _font(bold=True, size=11, color="1F4E79")
    c.fill = _fill(SUBTOTAL_BG)
    c.alignment = Alignment(horizontal="center")
    c.border = _bdr(thick, thick, thick, thick)

    mc = get_column_letter(sum_col_monto)
    ic = get_column_letter(sum_col_itbis)

    sm = ws.cell(row, sum_col_monto, f"=SUM({mc}{data_start}:{mc}{data_end})")
    sm.number_format = CUR_FMT
    sm.font = _font(bold=True, size=11, color="1F4E79")
    sm.fill = _fill(SUBTOTAL_BG)
    sm.alignment = Alignment(horizontal="right")
    sm.border = _bdr(thick, thick, thick, thick)

    si = ws.cell(row, sum_col_itbis, f"=SUM({ic}{data_start}:{ic}{data_end})")
    si.number_format = CUR_FMT
    si.font = _font(bold=True, size=11, color="1F4E79")
    si.fill = _fill(SUBTOTAL_BG)
    si.alignment = Alignment(horizontal="right")
    si.border = _bdr(thick, thick, thick, thick)


# ── Main builder ─────────────────────────────────────────────────────────────
def build_excel(parsed: dict, output_path: str, highlight_rnc: Optional[str] = None):
    wb = Workbook()

    # ── Hoja principal: detalle completo ────────────────────────────────────
    ws = wb.active
    ws.title = parsed["periodo_label"]

    filter_note = f"  |  Filtro suplidor: {highlight_rnc}" if highlight_rnc else ""
    _write_title(ws,
        f"{parsed['formulario']}  ·  {parsed['periodo_label']}{filter_note}",
        ncols=10, row=1, bg=TITLE_BG)
    _write_subtitle(ws,
        f"RNC Declarante: {parsed['rnc_declarante']}    |    Período: {parsed['periodo']}    "
        f"|    Facturas: {parsed['cantidad_facturas']}    |    "
        + ("★ Filas en amarillo = suplidor filtrado" if highlight_rnc else "Sin filtro de suplidor"),
        ncols=10, row=2)

    headers = [
        "#", "RNC Suplidor", "Tipo", "Tipo de Gasto",
        "NCF", "NCF Modificado", "Fecha", "Fecha Pago",
        "Monto Total (RD$)", "ITBIS (RD$)"
    ]
    _write_header_row(ws, headers, row=4)

    DATA_START = 5
    facturas = parsed["facturas"]
    for i, f in enumerate(facturas, 1):
        r = DATA_START + i - 1
        is_hl = highlight_rnc and f["rnc_suplidor"] == highlight_rnc
        row_fill   = HIGHLIGHT_BG if is_hl else (ALT_BG if i % 2 == 0 else WHITE_BG)
        row_color  = HIGHLIGHT_TEXT if is_hl else "000000"

        cells = [
            (1, i, False),
            (2, f["rnc_suplidor"], False),
            (3, f["tipo_identificacion"], False),
            (4, f["tipo_gasto"], False),
            (5, f["ncf"], False),
            (6, f["ncf_modificado"], False),
            (7, f["fecha"], False),
            (8, f["fecha_pago"], False),
            (9, f["monto_total"], True),
            (10, f["itbis"], True),
        ]
        for col, val, is_num in cells:
            c = ws.cell(r, col, val)
            c.fill   = _fill(row_fill)
            c.font   = _font(bold=is_hl, size=10, color=row_color)
            c.border = _bdr()
            if is_num:
                c.number_format = CUR_FMT
                c.alignment = Alignment(horizontal="right")
            elif col == 1:
                c.alignment = Alignment(horizontal="center")

    DATA_END = DATA_START + len(facturas) - 1
    TOTAL_ROW = DATA_END + 1
    _write_total_row(ws, TOTAL_ROW, ncols=10,
                     sum_col_monto=9, sum_col_itbis=10,
                     data_start=DATA_START, data_end=DATA_END)

    # Column widths
    col_widths = [5, 16, 8, 32, 22, 22, 12, 12, 22, 18]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"

    # ── Hoja de resumen ──────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Resumen")

    _write_title(ws2, f"Resumen · {parsed['periodo_label']}", ncols=4, row=1, bg=TITLE_BG)

    summary_data = [
        ["Campo", "Valor"],
        ["Formulario",        parsed["formulario"]],
        ["RNC Declarante",    parsed["rnc_declarante"]],
        ["Período",           parsed["periodo_label"]],
        ["Total registros en archivo", parsed.get("total_registros_archivo", "N/A")],
        ["Facturas mostradas",parsed["cantidad_facturas"]],
        ["Filtro suplidor",   parsed["filtro_suplidor"] or "Ninguno (todas las facturas)"],
        ["Total monto (RD$)", parsed["total_monto"]],
        ["Total ITBIS (RD$)", parsed["total_itbis"]],
    ]
    for ri, row in enumerate(summary_data, 3):
        is_header = ri == 3
        for ci, val in enumerate(row, 1):
            c = ws2.cell(ri, ci, val)
            c.font   = _font(bold=is_header, size=11, color="FFFFFF" if is_header else "000000")
            c.fill   = _fill(HEADER_BG if is_header else (ALT_BG if ri % 2 == 0 else WHITE_BG))
            c.border = _bdr()
            if ci == 2 and isinstance(val, float):
                c.number_format = CUR_FMT
                c.alignment = Alignment(horizontal="right")

    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 40

    # ── Si hay filtro, hoja extra solo con el suplidor ───────────────────────
    if highlight_rnc:
        ws3 = wb.create_sheet(f"Suplidor {highlight_rnc}")
        _write_title(ws3,
            f"Facturas del suplidor {highlight_rnc}  ·  {parsed['periodo_label']}",
            ncols=6, row=1, bg="7B4F00")
        _write_subtitle(ws3,
            f"RNC Declarante: {parsed['rnc_declarante']}    |    Período: {parsed['periodo']}",
            ncols=6, row=2)

        h_filt = ["#", "NCF", "NCF Modificado", "Fecha", "Monto Total (RD$)", "ITBIS (RD$)"]
        _write_header_row(ws3, h_filt, row=4)

        fil_rows = [f for f in facturas if f["rnc_suplidor"] == highlight_rnc]
        DS3 = 5
        for i, f in enumerate(fil_rows, 1):
            r = DS3 + i - 1
            vals = [i, f["ncf"], f["ncf_modificado"], f["fecha"], f["monto_total"], f["itbis"]]
            for ci, val in enumerate(vals, 1):
                c = ws3.cell(r, ci, val)
                c.fill   = _fill(HIGHLIGHT_BG)
                c.font   = _font(bold=True, size=10, color=HIGHLIGHT_TEXT)
                c.border = _bdr()
                if ci in (5, 6):
                    c.number_format = CUR_FMT
                    c.alignment = Alignment(horizontal="right")
                elif ci == 1:
                    c.alignment = Alignment(horizontal="center")

        DE3 = DS3 + len(fil_rows) - 1
        _write_total_row(ws3, DE3+1, ncols=6,
                         sum_col_monto=5, sum_col_itbis=6,
                         data_start=DS3, data_end=DE3)

        for ci, w in enumerate([5, 22, 22, 12, 22, 18], 1):
            ws3.column_dimensions[get_column_letter(ci)].width = w
        ws3.freeze_panes = "A5"

    wb.save(output_path)
