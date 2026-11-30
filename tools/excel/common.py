"""Shared styles and helpers for the Excel course workbooks."""
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
DATA = os.path.join(ROOT, "data")
OUT = os.path.join(ROOT, "workbooks")

FONT = "Arial"
BLUE, GREEN, GREY, WHITE = "0000FF", "008000", "595959", "FFFFFF"
YELLOW = PatternFill("solid", fgColor="FFFF00")
HEAD = PatternFill("solid", fgColor="1F4E78")
SUB = PatternFill("solid", fgColor="DDEBF7")
LIGHT = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def new_workbook():
    wb = Workbook()
    wb._fonts = IndexedList()                      # make Arial 10 the default font of every cell
    wb._fonts.add(Font(name=FONT, sz=10))
    wb.remove(wb.active)
    return wb


def font(bold=False, color="000000", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def put(ws, ref, value, bold=False, color="000000", size=10, italic=False, fill=None, fmt=None,
        wrap=False, align=None, border=False):
    c = ws[ref]
    c.value = value
    c.font = font(bold, color, size, italic)
    if fill is not None:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical="top" if wrap else None)
    if border:
        c.border = BOX
    return c


def inp(ws, ref, value, fmt=None):
    """A blue input value (a number the student may change)."""
    return put(ws, ref, value, color=BLUE, fmt=fmt, border=True)


def calc(ws, ref, formula, fmt=None, bold=False):
    """A black formula cell."""
    return put(ws, ref, formula, fmt=fmt, bold=bold, border=True)


def todo(ws, ref, fmt=None):
    """A yellow cell for the student to fill in."""
    return put(ws, ref, None, fill=YELLOW, fmt=fmt, border=True)


def check(ws, ref, answer_cell, correct_formula, tol=0.01):
    """Self-check: compares the student's cell with the right answer (computed by a formula)."""
    f = (f'=IF({answer_cell}="","",IF(ABS({answer_cell}-({correct_formula}))<={tol}*ABS({correct_formula})+0.001,'
         f'"Correct","Try again"))')
    return put(ws, ref, f, bold=True, color=GREEN)


def title(ws, text, ref="A1", sub=None):
    put(ws, ref, text, bold=True, size=14, color="1F4E78")
    if sub:
        col, row = ref[0], int(ref[1:])
        put(ws, f"{col}{row+1}", sub, italic=True, color=GREY)


def section(ws, ref, text, width=8):
    c = put(ws, ref, text, bold=True, color=WHITE, fill=HEAD)
    col = ws[ref].column; row = ws[ref].row
    for k in range(1, width):
        ws.cell(row=row, column=col + k).fill = HEAD
    return c


def note(ws, ref, text):
    if isinstance(text, str) and text.startswith("="):
        text = "Formula:  " + text          # otherwise Excel would treat the note as a formula
    return put(ws, ref, text, italic=True, color=GREY)


def header_row(ws, row, col, names, fill=SUB):
    for k, n in enumerate(names):
        c = ws.cell(row=row, column=col + k, value=n)
        c.font = font(True); c.fill = fill; c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def readme(wb, lesson_title, learn, steps, data_note, extra=None):
    """The first sheet of every workbook: what you learn, how to use it, colour legend."""
    ws = wb.create_sheet("Read me", 0)
    widths(ws, {"A": 3, "B": 110})
    put(ws, "B1", lesson_title, bold=True, size=16, color="1F4E78")
    put(ws, "B2", "Excel for Water Resources Engineering and Hydrology – an A to Z course", italic=True, color=GREY)
    r = 4
    put(ws, f"B{r}", "What you will learn", bold=True, size=12); r += 1
    for t in learn:
        put(ws, f"B{r}", "•  " + t, wrap=True); r += 1
    r += 1
    put(ws, f"B{r}", "How to use this workbook", bold=True, size=12); r += 1
    for i, t in enumerate(steps, 1):
        put(ws, f"B{r}", f"{i}.  {t}", wrap=True); r += 1
    r += 1
    put(ws, f"B{r}", "Colour code used in every sheet", bold=True, size=12); r += 1
    put(ws, f"B{r}", "Blue numbers are inputs. Change them and watch the formulas update.", color=BLUE); r += 1
    put(ws, f"B{r}", "Black numbers are formulas. Click one and read it in the formula bar.", ); r += 1
    put(ws, f"B{r}", "Yellow cells are for you to fill in (Practice sheets).", fill=YELLOW); r += 1
    put(ws, f"B{r}", "Green words (Correct / Try again) check your answer automatically.", color=GREEN, bold=True); r += 1
    if extra:
        r += 1
        for head, lines in extra:
            put(ws, f"B{r}", head, bold=True, size=12); r += 1
            for t in lines:
                put(ws, f"B{r}", t, wrap=True); r += 1
            r += 1
    else:
        r += 1
    put(ws, f"B{r}", "Data", bold=True, size=12); r += 1
    put(ws, f"B{r}", data_note, wrap=True)
    ws.sheet_view.showGridLines = False
    return ws


def write_frame(ws, df, row=1, col=1, fmts=None, header_fill=SUB):
    """Write a DataFrame as values with a styled header. fmts: {column name: number format}."""
    header_row(ws, row, col, list(df.columns), header_fill)
    fmts = fmts or {}
    for i, rec in enumerate(df.itertuples(index=False), start=row + 1):
        for j, v in enumerate(rec):
            if isinstance(v, float) and pd.isna(v):
                v = None
            elif hasattr(v, "to_pydatetime"):
                v = v.to_pydatetime()
            c = ws.cell(row=i, column=col + j, value=v)
            name = df.columns[j]
            if name in fmts:
                c.number_format = fmts[name]
    return row + len(df)


def tidy_chart(ch, title_text, x_title, y_title, width=18, height=9):
    ch.title = title_text
    ch.x_axis.title = x_title
    ch.y_axis.title = y_title
    ch.width, ch.height = width, height
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if ch.legend is not None:
        ch.legend.position = "b"
        ch.legend.overlay = False
    return ch


def load_basin(b, start="2000-01-01", end="2002-12-31"):
    d = pd.read_csv(os.path.join(DATA, "camels-us", f"basin-{b}.csv"), parse_dates=["Date"])
    return d[(d.Date >= start) & (d.Date <= end)].reset_index(drop=True)


def attributes():
    return pd.read_csv(os.path.join(DATA, "camels-us", "camels-us-attributes-671-basins.csv"), dtype={"gauge_id": str})


CAMELS_NOTE = ("CAMELS (USA): Newman et al. (2015) and Addor et al. (2017), Hydrology and Earth System Sciences. "
               "Daily catchment rainfall and temperature (Daymet) and USGS streamflow. CAMELS-IND for India uses the same format.")
KNMI_NOTE = ("KNMI (Royal Netherlands Meteorological Institute), station 260 De Bilt: daily rainfall and reference evaporation, "
             "1980 to 2019, via the Pastas project example data.")


def points(series, color="0072B2", size=5):
    """Show a scatter series as filled circles with no connecting line."""
    series.marker.symbol = "circle"
    series.marker.size = size
    series.marker.graphicalProperties.solidFill = color
    series.marker.graphicalProperties.line.solidFill = color
    series.graphicalProperties.line.noFill = True
    return series


def curve(series, color="D55E00", width=22000):
    """Show a scatter series as a plain line."""
    series.marker.symbol = "none"
    series.graphicalProperties.line.solidFill = color
    series.graphicalProperties.line.width = width
    series.smooth = False
    return series
