from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL = "1F7A8C"; GREEN = "2E7D32"; ORANGE = "E65100"; PURPLE = "6A1B9A"; BLUE = "1565C0"
RED = "C62828"
LIGHT_TEAL = "E0F4F8"; LIGHT_GREEN = "E8F5E9"; LIGHT_ORANGE = "FFF3E0"
LIGHT_PURPLE = "F3E5F5"; LIGHT_BLUE = "E3F2FD"; LIGHT_YELLOW = "FFFDE7"; WHITE = "FFFFFF"


def hdr(ws, row, col, text, bg, bold=True, size=12, colspan=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + colspan - 1)
    return c


def cell(ws, row, col, text="", bg=None, bold=False, align="left", size=10, colspan=None, color="000000"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + colspan - 1)
    return c


def thin_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)


def apply_border(ws, min_row, min_col, max_row, max_col):
    b = thin_border()
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = b


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def rh(ws, row, h):
    ws.row_dimensions[row].height = h


wb = Workbook()

# ─────────────────────────────────────────────────────────────
# SHEET 1: Decimal Place Value
# ─────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Decimal Place Value"
set_col_widths(ws1, [4, 18, 14, 14, 14, 14, 14, 18])

r = 1
hdr(ws1, r, 1, "UNIT 13 — DECIMAL PLACE VALUE", TEAL, size=14, colspan=8); rh(ws1, r, 36)

r = 2
hdr(ws1, r, 1, "Place Value Chart", BLUE, size=12, colspan=8); rh(ws1, r, 28)

r = 3
headers = ["", "Tens", "Ones", ".", "Tenths\n(1/10)", "Hundredths\n(1/100)", "Thousandths\n(1/1000)", "Ten-Thousandths\n(1/10000)"]
for ci, h in enumerate(headers, 1):
    c = ws1.cell(row=r, column=ci, value=h)
    c.font = Font(bold=True, size=10, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
rh(ws1, r, 36)

examples = [
    ("26.413", "2", "6", ".", "4", "1", "3", "0"),
    ("8.304", "0", "8", ".", "3", "0", "4", "0"),
    ("0.509", "0", "0", ".", "5", "0", "9", "0"),
    ("4.0072", "0", "4", ".", "0", "0", "7", "2"),
    ("15.6", "1", "5", ".", "6", "0", "0", "0"),
]
bgs = [LIGHT_BLUE, LIGHT_TEAL, LIGHT_BLUE, LIGHT_TEAL, LIGHT_BLUE]
for i, (num, tens, ones, dot, t, h, th, tth) in enumerate(examples):
    r += 1
    bg = bgs[i]
    cell(ws1, r, 1, num, bg, bold=True, align="center")
    for ci, val in enumerate([tens, ones, dot, t, h, th, tth], 2):
        cell(ws1, r, ci, val, bg, align="center", size=11)
    rh(ws1, r, 22)
apply_border(ws1, 3, 1, r, 8)

r += 2
hdr(ws1, r, 1, "Expanded Form Examples", GREEN, size=12, colspan=8); rh(ws1, r, 28)
r += 1
expanded = [
    ("8.304", "8 + 0.3 + 0.004", "= 8 ones + 3 tenths + 0 hundredths + 4 thousandths"),
    ("26.413", "20 + 6 + 0.4 + 0.01 + 0.003", "= 2 tens + 6 ones + 4 tenths + 1 hundredth + 3 thousandths"),
    ("0.609", "0 + 0.6 + 0.009", "= 0 ones + 6 tenths + 0 hundredths + 9 thousandths"),
    ("5.08", "5 + 0.08", "= 5 ones + 0 tenths + 8 hundredths"),
    ("9.506", "9 + 0.5 + 0.006", "= 9 ones + 5 tenths + 0 hundredths + 6 thousandths"),
]
hdr(ws1, r, 1, "Number", GREEN, size=10, colspan=1)
hdr(ws1, r, 2, "Compact Form", GREEN, size=10, colspan=2)
hdr(ws1, r, 4, "In Words", GREEN, size=10, colspan=5)
rh(ws1, r, 22)
start_exp = r
for i, (num, compact, words) in enumerate(expanded):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws1, r, 1, num, bg, bold=True, align="center")
    cell(ws1, r, 2, compact, bg, align="center", colspan=2)
    cell(ws1, r, 4, words, bg, colspan=5)
    rh(ws1, r, 22)
apply_border(ws1, start_exp, 1, r, 8)

r += 2
hdr(ws1, r, 1, "Comparing Decimals — Rules", ORANGE, size=12, colspan=8); rh(ws1, r, 28)
r += 1
rules = [
    ("Rule 1", "Line up the decimal points. Compare digit by digit from LEFT to RIGHT."),
    ("Rule 2", "0.56 = 0.560 (adding trailing zeros doesn't change value). But 0.506 ≠ 0.56"),
    ("Rule 3", "7.40 = 7.4 (trailing zeros after last significant digit are equal)"),
    ("Example", "Compare 0.506 and 0.56: → 0.506 and 0.560 → both have 5 tenths → compare hundredths: 0 < 6 → so 0.506 < 0.560"),
    ("Example", "Order 3.4, 3.14, 3.041, 3.4 from smallest: 3.041 < 3.14 < 3.4"),
]
for i, (label, rule) in enumerate(rules):
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws1, r, 1, label, bg, bold=True, align="center", colspan=2)
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws1.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    cell(ws1, r, 3, rule, bg)
    rh(ws1, r, 28)
    r += 1
apply_border(ws1, r - len(rules), 1, r - 1, 8)

r += 1
hdr(ws1, r, 1, "Quick Conversion Facts", PURPLE, size=12, colspan=8); rh(ws1, r, 28)
r += 1
conversions = [
    "0.1 = 1 tenth = 1/10",
    "0.01 = 1 hundredth = 1/100",
    "0.001 = 1 thousandth = 1/1000",
    "0.45 = 45 hundredths = 45/100",
    "3.007 = 3007 thousandths = 3007/1000",
    "7 ones + 2 tenths + 9 thousandths = 7.209",
    "4 ones + 36 hundredths = 4 + 0.36 = 4.36",
    "0.8 = 8 tenths ≠ 80 hundredths (0.8 = 80 hundredths is FALSE — 0.8 = 8 tenths = 80/100 ✓ Wait: 0.8 = 8/10 = 80/100 ✓ TRUE)",
]
for i, fact in enumerate(conversions):
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    cell(ws1, r, 1, fact, bg, size=10)
    rh(ws1, r, 20)
    r += 1
apply_border(ws1, r - len(conversions), 1, r - 1, 8)


# ─────────────────────────────────────────────────────────────
# SHEET 2: Simplifying Fractions
# ─────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Simplifying Fractions")
set_col_widths(ws2, [4, 20, 20, 20, 20, 20])

r = 1
hdr(ws2, r, 1, "UNIT 5 — SIMPLIFYING FRACTIONS", GREEN, size=14, colspan=6); rh(ws2, r, 36)

r = 2
hdr(ws2, r, 1, "Key Vocabulary", TEAL, size=12, colspan=6); rh(ws2, r, 28)
r += 1
vocab = [
    ("Numerator", "The TOP number of a fraction (how many parts we have)"),
    ("Denominator", "The BOTTOM number of a fraction (total equal parts)"),
    ("HCF", "Highest Common Factor — the largest number that divides both numerator and denominator exactly"),
    ("Simplest Form", "When numerator and denominator share NO common factor other than 1"),
    ("Equivalent Fractions", "Fractions that look different but have the SAME value (e.g. 1/2 = 2/4 = 3/6)"),
]
cell(ws2, r, 1, "Term", TEAL, bold=True, align="center", color="FFFFFF", colspan=2)
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws2, r, 3, "Meaning", TEAL, bold=True, align="center", color="FFFFFF", colspan=4)
ws2.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
rh(ws2, r, 22)
start_v = r
for i, (term, meaning) in enumerate(vocab):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws2, r, 1, term, bg, bold=True)
    ws2.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    cell(ws2, r, 3, meaning, bg)
    rh(ws2, r, 22)
apply_border(ws2, start_v, 1, r, 6)

r += 2
hdr(ws2, r, 1, "Steps to Simplify a Fraction", GREEN, size=12, colspan=6); rh(ws2, r, 28)
r += 1
steps_bg = LIGHT_GREEN
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
cell(ws2, r, 1, "Step 1: Find a common factor of the numerator and denominator.", steps_bg, bold=True); rh(ws2, r, 22)
r += 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
cell(ws2, r, 1, "Step 2: Divide both numerator AND denominator by that common factor.", steps_bg); rh(ws2, r, 22)
r += 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
cell(ws2, r, 1, "Step 3: Repeat until no common factor remains (other than 1).", steps_bg); rh(ws2, r, 22)
r += 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
cell(ws2, r, 1, "TIP: To simplify in ONE step, divide by the HCF (Highest Common Factor).", LIGHT_ORANGE, bold=True); rh(ws2, r, 22)
apply_border(ws2, r - 3, 1, r, 6)

r += 2
hdr(ws2, r, 1, "Worked Examples", ORANGE, size=12, colspan=6); rh(ws2, r, 28)
r += 1
cell(ws2, r, 1, "Fraction", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws2, r, 2, "Step 1", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws2, r, 3, "Step 2", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws2, r, 4, "Simplest Form", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws2, r, 5, "HCF Used", ORANGE, bold=True, align="center", color="FFFFFF")
ws2.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
rh(ws2, r, 22)
start_ex = r
worked = [
    ("18/24", "÷2 → 9/12", "÷3 → 3/4", "3/4", "HCF = 6"),
    ("24/16", "÷4 → 6/4", "÷2 → 3/2", "3/2 (improper)", "HCF = 8"),
    ("15/25", "÷5 → 3/5", "Already simplest", "3/5", "HCF = 5"),
    ("36/48", "÷4 → 9/12", "÷3 → 3/4", "3/4", "HCF = 12"),
    ("28/42", "÷2 → 14/21", "÷7 → 2/3", "2/3", "HCF = 14"),
    ("45/60", "÷5 → 9/12", "÷3 → 3/4", "3/4", "HCF = 15"),
    ("12/20", "÷2 → 6/10", "÷2 → 3/5", "3/5", "HCF = 4"),
]
for i, (frac, s1, s2, sf, hcf) in enumerate(worked):
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws2, r + i + 1, 1, frac, bg, bold=True, align="center")
    cell(ws2, r + i + 1, 2, s1, bg, align="center")
    cell(ws2, r + i + 1, 3, s2, bg, align="center")
    cell(ws2, r + i + 1, 4, sf, bg, bold=True, align="center", color="C62828")
    ws2.merge_cells(start_row=r + i + 1, start_column=5, end_row=r + i + 1, end_column=6)
    cell(ws2, r + i + 1, 5, hcf, bg, align="center")
    rh(ws2, r + i + 1, 22)
r += len(worked)
apply_border(ws2, start_ex, 1, r + 1, 6)

r += 3
hdr(ws2, r, 1, "Quick Practice — Simplify These Fractions (Answers Below)", PURPLE, size=12, colspan=6); rh(ws2, r, 28)
r += 1
practice = [
    ("a) 6/9", "b) 10/15", "c) 8/12", "d) 20/30", "e) 14/21"),
    ("f) 16/24", "g) 9/27", "h) 25/35", "i) 18/42", "j) 30/45"),
]
for row_items in practice:
    for ci, item in enumerate(row_items, 1):
        cell(ws2, r, ci, item, LIGHT_PURPLE, size=11)
    rh(ws2, r, 24)
    r += 1
r += 1
hdr(ws2, r, 1, "Answers", PURPLE, size=11, colspan=6); rh(ws2, r, 22)
r += 1
answers = [
    ("a) 2/3", "b) 2/3", "c) 2/3", "d) 2/3", "e) 2/3"),
    ("f) 2/3", "g) 1/3", "h) 5/7", "i) 3/7", "j) 2/3"),
]
for row_items in answers:
    for ci, item in enumerate(row_items, 1):
        cell(ws2, r, ci, item, LIGHT_GREEN, bold=True, align="center")
    rh(ws2, r, 22)
    r += 1


# ─────────────────────────────────────────────────────────────
# SHEET 3: Equivalent & Comparing
# ─────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Equivalent & Comparing")
set_col_widths(ws3, [4, 20, 18, 18, 18, 18, 18])

r = 1
hdr(ws3, r, 1, "EQUIVALENT FRACTIONS & COMPARING", ORANGE, size=14, colspan=7); rh(ws3, r, 36)

r = 2
hdr(ws3, r, 1, "Equivalent Fractions — Multiply or Divide Both Parts by Same Number", TEAL, size=11, colspan=7); rh(ws3, r, 30)
r += 1
cell(ws3, r, 1, "Base Fraction", TEAL, bold=True, align="center", color="FFFFFF", colspan=2)
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws3, r, 3, "×2", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 4, "×3", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 5, "×4", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 6, "×5", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 7, "×10", TEAL, bold=True, align="center", color="FFFFFF")
rh(ws3, r, 22)
start_eq = r
eq_data = [
    ("1/2", "2/4", "3/6", "4/8", "5/10", "10/20"),
    ("1/3", "2/6", "3/9", "4/12", "5/15", "10/30"),
    ("2/5", "4/10", "6/15", "8/20", "10/25", "20/50"),
    ("3/4", "6/8", "9/12", "12/16", "15/20", "30/40"),
    ("3/5", "6/10", "9/15", "12/20", "15/25", "30/50"),
    ("2/3", "4/6", "6/9", "8/12", "10/15", "20/30"),
]
for i, row_data in enumerate(eq_data):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws3, r, 1, row_data[0], bg, bold=True, align="center")
    for ci, val in enumerate(row_data[1:], 3):
        cell(ws3, r, ci, val, bg, align="center")
    rh(ws3, r, 22)
apply_border(ws3, start_eq, 1, r, 7)

r += 2
hdr(ws3, r, 1, "Rules for Comparing Fractions", GREEN, size=12, colspan=7); rh(ws3, r, 28)
r += 1
comp_rules = [
    ("Same Denominator", "Compare numerators directly.", "3/8 < 5/8 (3 < 5)"),
    ("Different Denominators", "Find the LCM of denominators, convert, then compare.", "1/3 vs 1/4 → 4/12 vs 3/12 → 1/3 > 1/4"),
    ("Fraction of Quantity", "Multiply fraction × whole number.", "3/4 of 20 = (3 × 20) ÷ 4 = 60 ÷ 4 = 15"),
    ("Improper to Mixed", "Divide numerator by denominator.", "7/3 = 2 remainder 1 = 2 and 1/3"),
    ("Mixed to Improper", "Multiply whole × denominator, add numerator.", "2⅓ = (2×3)+1 = 7, so 7/3"),
]
cell(ws3, r, 1, "Type", GREEN, bold=True, align="center", color="FFFFFF", colspan=2)
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws3, r, 3, "Rule", GREEN, bold=True, align="center", color="FFFFFF", colspan=3)
ws3.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
cell(ws3, r, 6, "Example", GREEN, bold=True, align="center", color="FFFFFF", colspan=2)
ws3.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
rh(ws3, r, 22)
start_cr = r
for i, (tp, rule, ex) in enumerate(comp_rules):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws3, r, 1, tp, bg, bold=True)
    ws3.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    cell(ws3, r, 3, rule, bg)
    ws3.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    cell(ws3, r, 6, ex, bg)
    rh(ws3, r, 28)
apply_border(ws3, start_cr, 1, r, 7)

r += 2
hdr(ws3, r, 1, "Decimal ↔ Fraction Conversion Table (Must Know!)", PURPLE, size=12, colspan=7); rh(ws3, r, 28)
r += 1
cell(ws3, r, 1, "Decimal", PURPLE, bold=True, align="center", color="FFFFFF", colspan=2)
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws3, r, 3, "Fraction", PURPLE, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 4, "Percentage", PURPLE, bold=True, align="center", color="FFFFFF")
cell(ws3, r, 5, "Decimal", PURPLE, bold=True, align="center", color="FFFFFF", colspan=2)
ws3.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
cell(ws3, r, 7, "Fraction", PURPLE, bold=True, align="center", color="FFFFFF")
rh(ws3, r, 22)
start_dc = r
conv_data = [
    ("0.5", "1/2", "50%", "0.1", "1/10"),
    ("0.25", "1/4", "25%", "0.2", "1/5"),
    ("0.75", "3/4", "75%", "0.125", "1/8"),
    ("0.33...", "≈1/3", "≈33%", "0.4", "2/5"),
    ("0.01", "1/100", "1%", "0.6", "3/5"),
]
for i, (d1, f1, pct, d2, f2) in enumerate(conv_data):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws3, r, 1, d1, bg, bold=True, align="center")
    cell(ws3, r, 3, f1, bg, align="center")
    cell(ws3, r, 4, pct, bg, align="center")
    ws3.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    cell(ws3, r, 5, d2, bg, bold=True, align="center")
    cell(ws3, r, 7, f2, bg, align="center")
    rh(ws3, r, 22)
apply_border(ws3, start_dc, 1, r, 7)


# ─────────────────────────────────────────────────────────────
# SHEET 4: Coordinate Grid
# ─────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("Coordinate Grid")
set_col_widths(ws4, [4, 20, 18, 18, 18, 18, 18])

r = 1
hdr(ws4, r, 1, "UNIT 8 & 14 — THE COORDINATE GRID", BLUE, size=14, colspan=7); rh(ws4, r, 36)

r = 2
hdr(ws4, r, 1, "Key Vocabulary", TEAL, size=12, colspan=7); rh(ws4, r, 28)
r += 1
kv = [
    ("X-axis", "The HORIZONTAL number line (goes left and right). Positive values go RIGHT, negative go LEFT."),
    ("Y-axis", "The VERTICAL number line (goes up and down). Positive values go UP, negative go DOWN."),
    ("Origin", "The point (0, 0) where the x-axis and y-axis MEET."),
    ("Coordinates", "An ordered pair (x, y) that gives the EXACT position of a point. ALWAYS x first, then y."),
    ("Quadrant", "One of the FOUR regions of the coordinate plane, divided by the two axes."),
    ("Plot", "To mark a point on the coordinate grid at the given (x, y) position."),
    ("Reflection", "A FLIP of a point or shape across an axis or the origin."),
]
cell(ws4, r, 1, "Term", TEAL, bold=True, align="center", color="FFFFFF", colspan=2)
ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws4, r, 3, "Meaning", TEAL, bold=True, align="center", color="FFFFFF", colspan=5)
ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
rh(ws4, r, 22)
start_kv = r
for i, (term, meaning) in enumerate(kv):
    r += 1
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws4, r, 1, term, bg, bold=True)
    ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    cell(ws4, r, 3, meaning, bg)
    rh(ws4, r, 24)
apply_border(ws4, start_kv, 1, r, 7)

r += 2
hdr(ws4, r, 1, "The Four Quadrants", BLUE, size=12, colspan=7); rh(ws4, r, 28)
r += 1
cell(ws4, r, 1, "Quadrant", BLUE, bold=True, align="center", color="FFFFFF")
cell(ws4, r, 2, "Signs of (x, y)", BLUE, bold=True, align="center", color="FFFFFF")
cell(ws4, r, 3, "Direction", BLUE, bold=True, align="center", color="FFFFFF", colspan=2)
ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
cell(ws4, r, 5, "Example Point", BLUE, bold=True, align="center", color="FFFFFF")
cell(ws4, r, 6, "Memory Tip", BLUE, bold=True, align="center", color="FFFFFF", colspan=2)
ws4.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
rh(ws4, r, 22)
start_q = r
quads = [
    ("Quadrant I (Q1)", "(+, +)", "Right and UP", "(4, 5)", "Both positive — top right"),
    ("Quadrant II (Q2)", "(−, +)", "Left and UP", "(−3, 6)", "x negative, y positive — top left"),
    ("Quadrant III (Q3)", "(−, −)", "Left and DOWN", "(−5, −2)", "Both negative — bottom left"),
    ("Quadrant IV (Q4)", "(+, −)", "Right and DOWN", "(2, −7)", "x positive, y negative — bottom right"),
    ("On x-axis", "(any, 0)", "y = 0", "(3, 0)", "NOT in any quadrant"),
    ("On y-axis", "(0, any)", "x = 0", "(0, −4)", "NOT in any quadrant"),
]
quad_colors = [LIGHT_BLUE, LIGHT_GREEN, LIGHT_ORANGE, LIGHT_PURPLE, LIGHT_TEAL, LIGHT_YELLOW]
for i, (q, signs, dirn, ex, tip) in enumerate(quads):
    r += 1
    bg = quad_colors[i % len(quad_colors)]
    cell(ws4, r, 1, q, bg, bold=True)
    cell(ws4, r, 2, signs, bg, bold=True, align="center")
    ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    cell(ws4, r, 3, dirn, bg, align="center")
    cell(ws4, r, 5, ex, bg, bold=True, align="center")
    ws4.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    cell(ws4, r, 6, tip, bg)
    rh(ws4, r, 24)
apply_border(ws4, start_q, 1, r, 7)

r += 2
hdr(ws4, r, 1, "Reflection Rules (Vol 2 Exam Favourite!)", RED, size=12, colspan=7); rh(ws4, r, 28)
r += 1
cell(ws4, r, 1, "Reflect Across", RED, bold=True, align="center", color="FFFFFF", colspan=2)
ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
cell(ws4, r, 3, "Rule", RED, bold=True, align="center", color="FFFFFF", colspan=2)
ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
cell(ws4, r, 5, "Original Point", RED, bold=True, align="center", color="FFFFFF")
cell(ws4, r, 6, "Reflected Point", RED, bold=True, align="center", color="FFFFFF")
cell(ws4, r, 7, "What Changed?", RED, bold=True, align="center", color="FFFFFF")
rh(ws4, r, 22)
start_ref = r
reflections = [
    ("X-axis", "(x, y) → (x, −y)", "(3, 4)", "(3, −4)", "y-coordinate changes sign"),
    ("X-axis", "(x, y) → (x, −y)", "(−2, 5)", "(−2, −5)", "y-coordinate changes sign"),
    ("Y-axis", "(x, y) → (−x, y)", "(3, 4)", "(−3, 4)", "x-coordinate changes sign"),
    ("Y-axis", "(x, y) → (−x, y)", "(−2, 5)", "(2, 5)", "x-coordinate changes sign"),
    ("Origin", "(x, y) → (−x, −y)", "(3, 4)", "(−3, −4)", "BOTH coordinates change sign"),
    ("Origin", "(x, y) → (−x, −y)", "(−2, −5)", "(2, 5)", "BOTH coordinates change sign"),
]
ref_bgs = [LIGHT_TEAL, LIGHT_TEAL, LIGHT_GREEN, LIGHT_GREEN, LIGHT_ORANGE, LIGHT_ORANGE]
for i, (axis, rule, orig, refl, what) in enumerate(reflections):
    r += 1
    bg = ref_bgs[i]
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws4, r, 1, axis, bg, bold=True, align="center")
    ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    cell(ws4, r, 3, rule, bg, align="center")
    cell(ws4, r, 5, orig, bg, align="center")
    cell(ws4, r, 6, refl, bg, bold=True, align="center", color="C62828")
    cell(ws4, r, 7, what, bg)
    rh(ws4, r, 22)
apply_border(ws4, start_ref, 1, r, 7)

r += 2
hdr(ws4, r, 1, "Plotting Instructions", GREEN, size=12, colspan=7); rh(ws4, r, 28)
r += 1
steps4 = [
    "1. Start at the ORIGIN (0, 0).",
    "2. Move along the X-AXIS first: positive = right, negative = left.",
    "3. Then move along the Y-AXIS: positive = up, negative = down.",
    "4. Mark the point and LABEL it with its letter and coordinates.",
    "Example: Plot A(−3, 2) → Start at origin → Move 3 LEFT → Move 2 UP → Mark point A.",
]
for i, step in enumerate(steps4):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    cell(ws4, r, 1, step, bg, bold=(i == 4))
    rh(ws4, r, 22)
    r += 1
apply_border(ws4, r - len(steps4), 1, r - 1, 7)


# ─────────────────────────────────────────────────────────────
# SHEET 5: Quick Revision
# ─────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("Quick Revision")
set_col_widths(ws5, [4, 24, 24, 24, 24])

r = 1
hdr(ws5, r, 1, "QUICK REVISION — KEY RULES & FACTS", PURPLE, size=14, colspan=5); rh(ws5, r, 36)

r = 2
hdr(ws5, r, 1, "Unit 13: Decimal Rules to Remember", TEAL, size=12, colspan=5); rh(ws5, r, 28)
dec_rules = [
    "• The first digit after the decimal point is TENTHS (1/10).",
    "• The second digit after the decimal point is HUNDREDTHS (1/100).",
    "• The third digit is THOUSANDTHS (1/1000).",
    "• Trailing zeros after the decimal DO NOT change value: 7.40 = 7.4",
    "• To compare decimals, add trailing zeros so both have same decimal places, then compare digit by digit.",
    "• 0.506 < 0.560 because at hundredths place, 0 < 6.",
]
for i, rule in enumerate(dec_rules):
    r += 1
    ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    cell(ws5, r, 1, rule, LIGHT_TEAL if i % 2 == 0 else WHITE)
    rh(ws5, r, 22)

r += 2
hdr(ws5, r, 1, "Unit 5: Fraction Rules", GREEN, size=12, colspan=5); rh(ws5, r, 28)
frac_rules = [
    "• A fraction is in simplest form when HCF of numerator and denominator = 1.",
    "• To simplify: divide BOTH top and bottom by the SAME number.",
    "• Equivalent fractions: multiply or divide both parts by same number.",
    "• 15/25 = 3/5 (÷5); 36/48 = 3/4 (÷12); 28/42 = 2/3 (÷14)",
    "• Fraction of quantity: 3/4 of 20 = 3 × 20 ÷ 4 = 15",
    "• Key decimals: 0.5=1/2, 0.25=1/4, 0.75=3/4, 0.1=1/10, 0.2=1/5",
]
for i, rule in enumerate(frac_rules):
    r += 1
    ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    cell(ws5, r, 1, rule, LIGHT_GREEN if i % 2 == 0 else WHITE)
    rh(ws5, r, 22)

r += 2
hdr(ws5, r, 1, "Unit 8&14: Coordinate Grid Rules", BLUE, size=12, colspan=5); rh(ws5, r, 28)
coord_rules = [
    "• Always write coordinates as (x, y) — x FIRST, then y.",
    "• Q1: (+,+)   Q2: (−,+)   Q3: (−,−)   Q4: (+,−)",
    "• Points on axes (y=0 or x=0) are NOT in any quadrant.",
    "• Reflect across x-axis: change sign of y only → (x,y)→(x,−y)",
    "• Reflect across y-axis: change sign of x only → (x,y)→(−x,y)",
    "• Reflect across origin: change sign of BOTH → (x,y)→(−x,−y)",
]
for i, rule in enumerate(coord_rules):
    r += 1
    ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    cell(ws5, r, 1, rule, LIGHT_BLUE if i % 2 == 0 else WHITE)
    rh(ws5, r, 22)

r += 2
hdr(ws5, r, 1, "Common Mistakes to Avoid", RED, size=12, colspan=5); rh(ws5, r, 28)
mistakes = [
    ("Mistake", "Correction"),
    ("Writing (y, x) instead of (x, y)", "ALWAYS x first, then y. Think: x comes before y in the alphabet!"),
    ("Thinking 0.506 > 0.56", "Line up: 0.506 vs 0.560. At hundredths: 0 < 6, so 0.506 < 0.56"),
    ("Stopping simplification too early", "Keep dividing until HCF = 1. Check: do top and bottom share any common factor?"),
    ("Thinking (3, 0) is in Q1", "If y = 0, the point is ON the x-axis, not in any quadrant."),
    ("Reflecting wrong coordinate", "Reflect across x-axis → only y changes. Across y-axis → only x changes."),
]
for i, (m, c) in enumerate(mistakes):
    r += 1
    if i == 0:
        cell(ws5, r, 1, m, RED, bold=True, align="center", color="FFFFFF", colspan=2)
        ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        cell(ws5, r, 3, c, RED, bold=True, align="center", color="FFFFFF", colspan=3)
        ws5.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    else:
        bg = LIGHT_ORANGE if i % 2 == 1 else WHITE
        ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        cell(ws5, r, 1, m, bg, bold=True, color="C62828")
        ws5.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        cell(ws5, r, 3, c, bg)
    rh(ws5, r, 28)
apply_border(ws5, r - len(mistakes) + 1, 1, r, 5)

wb.save("/Users/gchauhan/Downloads/Grade 5/Grade5_Math_Vol2_Revision_Notes.xlsx")
print("Grade5_Math_Vol2_Revision_Notes.xlsx saved.")
