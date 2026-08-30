# -*- coding: utf-8 -*-
"""
build_dashboard.py
-------------------
Redesigns the "01_Dashboard" sheet of Personal_Finance_Dashboard - Year - Month.xlsx
into a vivid, colorful dashboard — dark page background + "floating" white KPI
cards with bold color-block headers + colorful native charts on white backgrounds,
inspired by the DashCraft-style reference image.

- Every existing formula, named range, and sheet on 02..10 is left 100% untouched,
  so the Streamlit web app keeps working exactly as before.
- Only 01_Dashboard's visual layer is rebuilt: cell fills/fonts/borders for KPI
  "cards", plus the workbook's 4 existing charts are restyled + 2 new ones added.

Usage:
    python build_dashboard.py "Personal_Finance_Dashboard - Year - Month.xlsx" "Personal_Finance_Dashboard_STYLED.xlsx"

If no arguments are given, it looks for the default filename in the current folder.
"""

import sys
import os

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, GradientFill, Border, Side, Alignment
from openpyxl.chart import DoughnutChart, BarChart, LineChart, Reference
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties

# ============================================================================
# COLOR PALETTE — vivid, colorful (matches the reference dashboard image)
# ============================================================================
BG_DARK = "0B1220"        # page background (near-black navy)
CARD_WHITE = "FFFFFF"     # KPI card body
CARD_TEXT = "1E293B"      # dark navy text on white cards
CARD_SUBTEXT = "64748B"   # muted gray-blue for sub text

TEAL = "00C9A7"
BLUE = "3B82F6"
ORANGE = "FB923C"
RED = "F87171"
PURPLE = "A78BFA"
GOLD = "FBBF24"
PINK = "F472B6"
CYAN = "22D3EE"
GREEN = "34D399"

VIVID = [TEAL, BLUE, ORANGE, RED, PURPLE, GOLD, PINK, CYAN, GREEN, "F97316"]

SH_DASH = "01_Dashboard"
SH_DEBT = "05_Debt"


# ============================================================================
# STYLE HELPERS
# ============================================================================
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def grad_fill(c1, c2, degree=90):
    return GradientFill(stop=(c1, c2), type="linear", degree=degree)


def font(size=11, bold=False, color=CARD_TEXT, italic=False):
    return Font(name="Calibri", size=size, bold=bold, color=color, italic=italic)


def thin_border(color="E2E8F0"):
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def style_page_background(ws, max_row=72, max_col=31):
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            ws.cell(row=r, column=c).fill = fill(BG_DARK)


def _shade(hex_color, amt=30):
    """Return a slightly darker shade of a hex color for a subtle gradient."""
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    r, g, b = max(r - amt, 0), max(g - amt, 0), max(b - amt, 0)
    return f"{r:02X}{g:02X}{b:02X}"


def style_card(ws, row_top, row_bottom, col_left, col_right, accent):
    """A 'floating' white card on the dark page: colorful header strip
    (row_top) + white body (rest of the block)."""
    for c in range(col_left, col_right + 1):
        cell = ws.cell(row=row_top, column=c)
        cell.fill = grad_fill(accent, _shade(accent), degree=0)
        cell.border = thin_border(accent)
    for r in range(row_top + 1, row_bottom + 1):
        for c in range(col_left, col_right + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill(CARD_WHITE)
            cell.border = thin_border("E2E8F0")


def style_label_cell(ws, row, col):
    cell = ws.cell(row=row, column=col)
    cell.font = font(size=11, bold=True, color=CARD_WHITE)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_value_cell(ws, row, col, number_format='#,##0" ₭"'):
    cell = ws.cell(row=row, column=col)
    cell.font = font(size=22, bold=True, color=CARD_TEXT)
    cell.number_format = number_format
    cell.alignment = Alignment(horizontal="left", vertical="center")


def style_sub_cell(ws, row, col):
    cell = ws.cell(row=row, column=col)
    cell.font = font(size=10, bold=False, color=CARD_SUBTEXT)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_section_header(ws, row, col, text=None):
    cell = ws.cell(row=row, column=col)
    if text:
        cell.value = text
    cell.font = font(size=16, bold=True, color=TEAL)
    cell.fill = fill(BG_DARK)


def white_chart(chart, title, height=8.5, width=15, accent=TEAL):
    """White 'floating card' chart theme: white chart/plot area, dark text,
    a thin colorful accent border so it still pops against the dark page."""
    chart.height = height
    chart.width = width
    chart.title = title
    chart.graphical_properties = GraphicalProperties(
        solidFill=CARD_WHITE, ln=LineProperties(solidFill=accent, w=19050))
    try:
        chart.plot_area.graphicalProperties = GraphicalProperties(solidFill=CARD_WHITE)
    except Exception:
        pass
    try:
        cp = CharacterProperties(sz=1300, b=True, solidFill=CARD_TEXT)
        pp = ParagraphProperties(defRPr=cp)
        chart.title.tx.rich.p[0].pPr = pp
        for r in chart.title.tx.rich.p[0].r:
            r.rPr = cp
    except Exception:
        pass
    try:
        chart.legend.textProperties = RichText(
            p=[Paragraph(pPr=ParagraphProperties(
                defRPr=CharacterProperties(sz=950, solidFill=CARD_SUBTEXT)))]
        )
    except Exception:
        pass
    for axis in (getattr(chart, "x_axis", None), getattr(chart, "y_axis", None)):
        if axis is None:
            continue
        try:
            axis.txPr = RichText(
                p=[Paragraph(pPr=ParagraphProperties(
                    defRPr=CharacterProperties(sz=900, solidFill=CARD_SUBTEXT)))]
            )
        except Exception:
            pass
    return chart


def color_doughnut_slices(series, n, colors=None):
    palette = colors or VIVID
    series.data_points = [
        DataPoint(idx=i, spPr=GraphicalProperties(solidFill=palette[i % len(palette)]))
        for i in range(n)
    ]


# ============================================================================
# MAIN BUILD FUNCTION
# ============================================================================
def build(src_path, dst_path):
    wb = load_workbook(src_path, data_only=False)
    ws = wb[SH_DASH]

    # ---- 1. Dark page background ----
    style_page_background(ws, max_row=72, max_col=31)
    for col in "ABCDEFGHIJKLMNOPQ":
        ws.column_dimensions[col].width = 12

    # ---- 2. Title banner (teal -> blue gradient) ----
    for c in range(1, 18):
        ws.cell(row=1, column=c).fill = grad_fill(TEAL, BLUE, degree=0)
    ws.row_dimensions[1].height = 30
    ws.cell(row=1, column=2).font = font(size=20, bold=True, color=CARD_WHITE)
    ws.cell(row=2, column=2).font = font(size=11, bold=False, color="B9C4D6")

    # ---- 3. Period selector panel ----
    for r in (3, 4, 5):
        for c in range(2, 9):
            ws.cell(row=r, column=c).fill = fill("16213A")
    ws.cell(row=3, column=2).font = font(size=11, bold=True, color="8FD4C7")
    ws.cell(row=4, column=2).font = font(size=11, bold=True, color="8FD4C7")
    ws.cell(row=5, column=2).font = font(size=11, bold=True, color="8FD4C7")
    ws.cell(row=3, column=4).font = font(size=13, bold=True, color=TEAL)
    ws.cell(row=4, column=4).font = font(size=13, bold=True, color=TEAL)
    ws.cell(row=4, column=5).font = font(size=11, italic=True, color="8FD4C7")
    ws.cell(row=5, column=4).font = font(size=12, bold=True, color=CARD_WHITE)

    # ---- 4. KPI Cards — Row block 1 (Income / Expense / Cash Flow / Emergency Fund) ----
    cards_row1 = [
        (2, 5, TEAL),
        (6, 9, RED),
        (10, 13, BLUE),
        (14, 17, PURPLE),
    ]
    for col_l, col_r, accent in cards_row1:
        style_card(ws, 7, 11, col_l, col_r, accent)
        style_label_cell(ws, 7, col_l)
        style_value_cell(ws, 8, col_l)
        style_sub_cell(ws, 9, col_l)
        style_sub_cell(ws, 10, col_l)

    # ---- 5. KPI Cards — Row block 2 (Debt / Assets / Net Worth / Saving+Invest) ----
    cards_row2 = [
        (2, 5, ORANGE),
        (6, 9, TEAL),
        (10, 13, GOLD),
        (14, 17, PINK),
    ]
    for col_l, col_r, accent in cards_row2:
        style_card(ws, 13, 16, col_l, col_r, accent)
        style_label_cell(ws, 13, col_l)
        style_value_cell(ws, 14, col_l)
        style_sub_cell(ws, 15, col_l)
        style_sub_cell(ws, 16, col_l)

    # ---- 6. Section header ----
    style_section_header(ws, 18, 2)
    ws.row_dimensions[18].height = 24

    # ---- 7. Helper cells for the Emergency-Fund gauge doughnut ----
    ws["AD6"] = "EF Gauge Data (auto — do not edit)"
    ws["AD6"].font = font(size=9, italic=True, color="8FD4C7")
    ws["AD7"] = "Progress"
    ws["AE7"] = "=EFProgress"
    ws["AD8"] = "Remaining"
    ws["AE8"] = "=1-EFProgress"
    for col in ("AD", "AE"):
        ws.column_dimensions[col].hidden = True

    # ---- 8. Charts ----
    # The workbook ALREADY ships with 4 native charts on 01_Dashboard, correctly
    # wired to their data. Re-creating them would duplicate/overlap — instead we
    # RESTYLE the existing ones (white card look + vivid colors), and only ADD
    # the chart types that don't already exist (EF gauge, Debt Paid vs Remaining).
    accent_cycle = [TEAL, BLUE, ORANGE, GOLD]
    for i, ch in enumerate(list(ws._charts)):
        title_text = ""
        try:
            title_text = ch.title.tx.rich.p[0].r[0].t
        except Exception:
            pass
        accent = accent_cycle[i % len(accent_cycle)]
        white_chart(ch, title_text or "Chart", height=ch.height or 9, width=ch.width or 15,
                    accent=accent)
        for j, s in enumerate(ch.series):
            try:
                if isinstance(ch, DoughnutChart):
                    try:
                        n_pts = len(list(s.val.numRef.numCache.pt))
                    except Exception:
                        n_pts = 13
                    color_doughnut_slices(s, n_pts)
                elif isinstance(ch, LineChart):
                    s.graphicalProperties = GraphicalProperties(
                        ln=LineProperties(solidFill=VIVID[j % len(VIVID)], w=28000))
                    s.smooth = True
                else:  # BarChart etc.
                    s.graphicalProperties = GraphicalProperties(
                        solidFill=VIVID[j % len(VIVID)])
            except Exception:
                pass

    # 8a. NEW — Doughnut-gauge: Emergency Fund Progress (source: helper cells AD7:AE8)
    g_cats = Reference(ws, min_col=30, min_row=7, max_row=8)
    g_vals = Reference(ws, min_col=31, min_row=6, max_row=8)
    d2 = DoughnutChart()
    d2.add_data(g_vals, titles_from_data=True)
    d2.set_categories(g_cats)
    d2.holeSize = 70
    d2.dataLabels = DataLabelList()
    d2.dataLabels.showPercent = True
    color_doughnut_slices(d2.series[0], 2, colors=[TEAL, "E2E8F0"])
    white_chart(d2, "🛟 Emergency Fund Progress", height=7.5, width=15, accent=TEAL)
    ws.add_chart(d2, "B55")

    # 8b. NEW — Horizontal Bar: Debt Paid vs Remaining (source: 05_Debt)
    debt_ws = wb[SH_DEBT]
    last_debt_row = 2
    for r in range(3, 34):
        if debt_ws.cell(row=r, column=1).value not in (None, ""):
            last_debt_row = r
    if last_debt_row >= 3:
        d_names = Reference(debt_ws, min_col=2, min_row=3, max_row=last_debt_row)
        d_paid = Reference(debt_ws, min_col=5, min_row=2, max_row=last_debt_row)
        d_remain = Reference(debt_ws, min_col=6, min_row=2, max_row=last_debt_row)
        b1 = BarChart()
        b1.type = "bar"
        b1.grouping = "stacked"
        b1.overlap = 100
        b1.add_data(d_paid, titles_from_data=True)
        b1.add_data(d_remain, titles_from_data=True)
        b1.set_categories(d_names)
        b1.series[0].graphicalProperties = GraphicalProperties(solidFill=TEAL)
        b1.series[1].graphicalProperties = GraphicalProperties(solidFill=ORANGE)
        white_chart(b1, "💳 Debt Progress (Paid vs Remaining)", height=7.5, width=15, accent=ORANGE)
        ws.add_chart(b1, "H55")

    # ---- 9. Save ----
    wb.save(dst_path)
    print(f"✅ Styled dashboard saved to: {dst_path}")


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        src, dst = sys.argv[1], sys.argv[2]
    elif len(sys.argv) == 2:
        src = sys.argv[1]
        dst = os.path.splitext(src)[0] + "_STYLED.xlsx"
    else:
        src = "Personal_Finance_Dashboard - Year - Month.xlsx"
        dst = "Personal_Finance_Dashboard_STYLED.xlsx"
    if not os.path.exists(src):
        print(f"❌ File not found: {src}\n"
              f"   Usage: python build_dashboard.py <source.xlsx> [<output.xlsx>]")
        sys.exit(1)
    build(src, dst)
