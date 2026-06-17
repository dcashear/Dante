"""Shared styling constants & helpers for the AXTI workbook build."""
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# ---- Palette (deep navy / slate / accent gold) ----
NAVY    = "1F2D3D"   # headers / banners
NAVY2   = "2E4257"   # sub-headers
SLATE   = "5B6B7B"
LIGHT   = "EAF0F6"   # light row fill
LIGHT2  = "F5F8FB"
GOLD    = "C8A04B"   # accent
GREEN   = "2E7D52"
RED     = "B3261E"
AMBER   = "B26A00"
WHITE   = "FFFFFF"
GRIDLINE= "D7DEE6"
INPUTBLUE = "0B4DA2"  # blue font = hardcoded input/assumption

# ---- Fonts ----
def F(size=10, bold=False, color="1A1A1A", italic=False, name="Calibri"):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)

TITLE   = F(22, True, WHITE)
SUBTITLE= F(11, False, "DCE3EB")
H1      = F(13, True, WHITE)
H2      = F(11, True, WHITE)
SECTION = F(10.5, True, NAVY)
LABEL   = F(10, False, "1A1A1A")
LABEL_B = F(10, True, "1A1A1A")
INPUT   = F(10, False, INPUTBLUE)        # assumptions/inputs
INPUT_B = F(10, True, INPUTBLUE)
CALC    = F(10, False, "1A1A1A")         # formulas
NOTE    = F(8.5, False, SLATE, italic=True)
NOTE_W  = F(8.5, False, "C3CCD6", italic=True)
BIGNUM  = F(20, True, NAVY)
KPI_LBL = F(9, True, "4A5563")

# ---- Fills ----
def fill(c): return PatternFill("solid", fgColor=c)
NAVY_FILL  = fill(NAVY)
NAVY2_FILL = fill(NAVY2)
GOLD_FILL  = fill(GOLD)
LIGHT_FILL = fill(LIGHT)
LIGHT2_FILL= fill(LIGHT2)
WHITE_FILL = fill(WHITE)
GREEN_FILL = fill("E3F1E9")
RED_FILL   = fill("FBE7E6")
AMBER_FILL = fill("FCEFD9")

# ---- Borders ----
thin = Side(style="thin", color=GRIDLINE)
med  = Side(style="medium", color=NAVY)
hair = Side(style="hair", color=GRIDLINE)
BOX        = Border(left=thin, right=thin, top=thin, bottom=thin)
TOPLINE    = Border(top=Side(style="thin", color=SLATE))
DBL_TOP    = Border(top=Side(style="thin", color=NAVY), bottom=Side(style="double", color=NAVY))
BOTTOM_MED = Border(bottom=med)
UNDER      = Border(bottom=Side(style="thin", color=SLATE))

# ---- Alignments ----
LEFT   = Alignment(horizontal="left", vertical="center")
RIGHT  = Alignment(horizontal="right", vertical="center")
CENTER = Alignment(horizontal="center", vertical="center")
LEFTW  = Alignment(horizontal="left", vertical="center", wrap_text=True)
LEFTT  = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTERW= Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---- Number formats ----
NF_M    = '#,##0.0;(#,##0.0)'        # $millions, 1 dp, parens for neg
NF_M0   = '#,##0;(#,##0)'
NF_USD  = '$#,##0.00;($#,##0.00)'
NF_USD0 = '$#,##0;($#,##0)'
NF_PCT  = '0.0%;(0.0%)'
NF_PCT0 = '0%'
NF_X    = '0.0"x"'
NF_X1   = '#,##0"x"'


def cell(ws, coord, value=None, font=None, fillp=None, border=None, align=None, fmt=None):
    c = ws[coord]
    if value is not None:
        c.value = value
    if font: c.font = font
    if fillp: c.fill = fillp
    if border: c.border = border
    if align: c.alignment = align
    if fmt: c.number_format = fmt
    return c


def band(ws, row, c0, c1, text, font=H2, fillp=None):
    """Merge a banner band across columns c0..c1 on a row."""
    if fillp is None: fillp = NAVY_FILL
    ws.merge_cells(f"{c0}{row}:{c1}{row}")
    cell(ws, f"{c0}{row}", text, font, fillp, align=LEFT)
    for col in cols_between(c0, c1):
        ws[f"{col}{row}"].fill = fillp
    return row


def cols_between(c0, c1):
    a, b = col_idx(c0), col_idx(c1)
    return [get_column_letter(i) for i in range(a, b + 1)]


def col_idx(letter):
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(letter)


def set_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
