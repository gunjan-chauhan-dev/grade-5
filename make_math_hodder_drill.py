from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL="1F7A8C"; GREEN="2E7D32"; ORANGE="E65100"; PURPLE="6A1B9A"; BLUE="1565C0"
LIGHT_TEAL="E0F4F8"; LIGHT_GREEN="E8F5E9"; LIGHT_ORANGE="FFF3E0"
LIGHT_PURPLE="F3E5F5"; LIGHT_BLUE="E3F2FD"; LIGHT_YELLOW="FFFDE7"; WHITE="FFFFFF"

def hdr(ws, row, col, text, bg, bold=True, size=12, colspan=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+colspan-1)
    return c

def cell(ws, row, col, text="", bg=None, bold=False, align="left", size=10, colspan=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+colspan-1)
    return c

def thin_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def apply_border(ws, min_row, min_col, max_row, max_col):
    b = thin_border()
    for r in range(min_row, max_row+1):
        for c in range(min_col, max_col+1):
            ws.cell(row=r, column=c).border = b

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def rh(ws, row, h):
    ws.row_dimensions[row].height = h

wb = Workbook()

# ─────────────────────────────────────────────
# SHEET 1: Decimal Drill
# ─────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Decimal Drill"
set_col_widths(ws1, [4, 38, 20, 4])

r = 1
hdr(ws1, r, 1, "Decimals — Compose, Decompose & Place Value", TEAL, size=14, colspan=3); rh(ws1, r, 36); r+=1
cell(ws1, r, 1, "Grade 5 | Vol 2 | Math Exam: Dec 18 | Hodder-Style Drill", bg=LIGHT_TEAL, bold=False, size=10, colspan=3); rh(ws1, r, 20); r+=2

# Exercise 1
hdr(ws1, r, 1, "Exercise 1: Fill in the Blanks — Decompose 79.423", GREEN, size=11, colspan=3); rh(ws1, r, 28); r+=1
headers = ["Question", "Your Answer"]
for i, h in enumerate(headers, 2):
    cell(ws1, r, i, h, bg=LIGHT_GREEN, bold=True, align="center")
rh(ws1, r, 20); r+=1

decompose_qs = [
    ("79.423  =  79  +  ___", "0.423"),
    ("79.423  =  60  +  ___  +  0.023", "19.4"),
    ("79.423  =  79  +  0.4  +  ___", "0.023"),
    ("79.423  =  ___  tenths  and  ___  thousandths", "794 tenths and 3 thousandths"),
    ("The digit in the hundredths place of 79.423 is ___", "2"),
    ("The digit in the thousandths place of 79.423 is ___", "3"),
    ("79.423 rounded to the nearest tenth  =  ___", "79.4"),
    ("79.423 rounded to the nearest whole number  =  ___", "79"),
]
for q, ans in decompose_qs:
    cell(ws1, r, 2, q, size=10)
    cell(ws1, r, 3, "", bg=WHITE)
    rh(ws1, r, 22); r+=1
apply_border(ws1, r-8, 2, r-1, 3)
r+=1

# Exercise 2
hdr(ws1, r, 1, "Exercise 2: Compose — Write as a Decimal Number", BLUE, size=11, colspan=3); rh(ws1, r, 28); r+=1
cell(ws1, r, 2, "Expression", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws1, r, 3, "Decimal Number", bg=LIGHT_BLUE, bold=True, align="center")
rh(ws1, r, 20); r+=1

compose_qs = [
    ("20  +  4  +  0.7  +  0.06", "24.76"),
    ("40  +  2  +  0.3  +  0.07  +  0.006", "42.376"),
    ("3  +  0.6  +  0.003", "3.603"),
    ("0.5  +  0.04  +  0.002", "0.542"),
    ("100  +  50  +  7  +  0.8  +  0.04", "157.84"),
    ("0 ones  +  8 tenths  +  0 hundredths  +  5 thousandths", "0.805"),
]
for q, ans in compose_qs:
    cell(ws1, r, 2, q, size=10)
    cell(ws1, r, 3, "", bg=WHITE)
    rh(ws1, r, 22); r+=1
apply_border(ws1, r-6, 2, r-1, 3)
r+=1

# Exercise 3
hdr(ws1, r, 1, "Exercise 3: Place Value Matching — Match number to underlined digit value", PURPLE, size=11, colspan=3); rh(ws1, r, 32); r+=1
cell(ws1, r, 2, "Number (underlined digit shown with *)", bg=LIGHT_PURPLE, bold=True, align="center")
cell(ws1, r, 3, "Value of the underlined digit", bg=LIGHT_PURPLE, bold=True, align="center")
rh(ws1, r, 20); r+=1

matching = [
    ("56.7 [2] 1   (the 2 is underlined)", "0.02  (2 hundredths)"),
    ("[1] 55.217   (the 1 is underlined)", "100  (1 hundred)"),
    ("6 [5] 51.72   (the 5 is underlined)", "500  (5 hundreds)"),
    ("651. [2] 7   (the 2 is underlined)", "0.2  (2 tenths)"),
    ("515.1 [2]   (the 2 is underlined)", "0.02  (2 hundredths)"),
]
for q, ans in matching:
    cell(ws1, r, 2, q, size=10)
    cell(ws1, r, 3, "___", size=10)
    rh(ws1, r, 22); r+=1
apply_border(ws1, r-5, 2, r-1, 3)
r+=1

# Answer Key Sheet 1
hdr(ws1, r, 1, "Answer Key — Exercise 1", ORANGE, size=11, colspan=3); rh(ws1, r, 26); r+=1
ans_e1 = [
    ("79.423 = 79 + ___", "0.423"),
    ("79.423 = 60 + ___ + 0.023", "19.4"),
    ("79.423 = 79 + 0.4 + ___", "0.023"),
    ("___ tenths and ___ thousandths", "794 tenths and 3 thousandths"),
    ("Hundredths digit", "2"),
    ("Thousandths digit", "3"),
    ("Rounded to nearest tenth", "79.4"),
    ("Rounded to nearest whole number", "79"),
]
for q, a in ans_e1:
    cell(ws1, r, 2, q, bg=LIGHT_ORANGE, size=9)
    cell(ws1, r, 3, a, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws1, r, 18); r+=1
apply_border(ws1, r-8, 2, r-1, 3)
r+=1

hdr(ws1, r, 1, "Answer Key — Exercise 2", ORANGE, size=11, colspan=3); rh(ws1, r, 26); r+=1
for q, a in compose_qs:
    cell(ws1, r, 2, q, bg=LIGHT_ORANGE, size=9)
    cell(ws1, r, 3, a, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws1, r, 18); r+=1
apply_border(ws1, r-6, 2, r-1, 3)
r+=1

hdr(ws1, r, 1, "Answer Key — Exercise 3 (Matching)", ORANGE, size=11, colspan=3); rh(ws1, r, 26); r+=1
for q, a in matching:
    cell(ws1, r, 2, q, bg=LIGHT_ORANGE, size=9)
    cell(ws1, r, 3, a, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws1, r, 18); r+=1
apply_border(ws1, r-5, 2, r-1, 3)

# ─────────────────────────────────────────────
# SHEET 2: × ÷ Flowchart Drill
# ─────────────────────────────────────────────
ws2 = wb.create_sheet("x÷ Flowchart Drill")
set_col_widths(ws2, [4, 42, 20, 4])

r = 1
hdr(ws2, r, 1, "Multiplying and Dividing Decimals by 10, 100, 1000", TEAL, size=14, colspan=3); rh(ws2, r, 36); r+=1
cell(ws2, r, 1, "Grade 5 | Vol 2 | Math Exam: Dec 18 | Hodder-Style Drill", bg=LIGHT_TEAL, size=10, colspan=3); rh(ws2, r, 20); r+=2

# Rules box
hdr(ws2, r, 1, "Rules to Remember", GREEN, size=11, colspan=3); rh(ws2, r, 26); r+=1
rules = [
    "× 10   →  move decimal point 1 place to the RIGHT",
    "× 100  →  move decimal point 2 places to the RIGHT",
    "× 1000 →  move decimal point 3 places to the RIGHT",
    "÷ 10   →  move decimal point 1 place to the LEFT",
    "÷ 100  →  move decimal point 2 places to the LEFT",
    "÷ 1000 →  move decimal point 3 places to the LEFT",
]
for rule in rules:
    c = ws2.cell(row=r, column=2, value=rule)
    c.font = Font(bold=True, size=10, color="2E7D32")
    c.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws2.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    rh(ws2, r, 20); r+=1
apply_border(ws2, r-6, 2, r-1, 3)
r+=1

# Flowchart 1
hdr(ws2, r, 1, "Flowchart Exercise 1 — Starting with 672.45", BLUE, size=11, colspan=3); rh(ws2, r, 26); r+=1
cell(ws2, r, 2, "Operation", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws2, r, 3, "Result (fill in)", bg=LIGHT_BLUE, bold=True, align="center")
rh(ws2, r, 20); r+=1

fc1 = [
    ("Start: 672.45", "672.45"),
    ("÷ 10", "67.245"),
    ("× 100  (from previous step)", "6724.5"),
    ("× 1000  (from previous step)", "6724500"),
    ("÷ 100  (from previous step)", "67245"),
    ("÷ 1000  (from previous step)", "67.245"),
]
for op, ans in fc1:
    cell(ws2, r, 2, op, size=10)
    cell(ws2, r, 3, "", bg=WHITE)
    rh(ws2, r, 22); r+=1
apply_border(ws2, r-6, 2, r-1, 3)
r+=1

# Flowchart 2
hdr(ws2, r, 1, "Flowchart Exercise 2 — Starting with 3.085", PURPLE, size=11, colspan=3); rh(ws2, r, 26); r+=1
cell(ws2, r, 2, "Operation", bg=LIGHT_PURPLE, bold=True, align="center")
cell(ws2, r, 3, "Result (fill in)", bg=LIGHT_PURPLE, bold=True, align="center")
rh(ws2, r, 20); r+=1

fc2 = [
    ("Start: 3.085", "3.085"),
    ("× 10", "30.85"),
    ("× 100  (from previous step)", "3085"),
    ("÷ 10  (from previous step)", "308.5"),
    ("× 1000  (from previous step)", "308500"),
    ("÷ 1000  (from previous step)", "308.5"),
]
for op, ans in fc2:
    cell(ws2, r, 2, op, size=10)
    cell(ws2, r, 3, "", bg=WHITE)
    rh(ws2, r, 22); r+=1
apply_border(ws2, r-6, 2, r-1, 3)
r+=1

# Word Problems
hdr(ws2, r, 1, "Word Problems", ORANGE, size=11, colspan=3); rh(ws2, r, 26); r+=1
wps = [
    ("1.", "The distance between city A and city B is 199.96 km. City C to city D is 100 times as far. What is the distance between city C and city D?"),
    ("2.", "A ribbon is 456.8 cm long. It is cut into 10 equal pieces. How long is each piece?"),
    ("3.", "A box of paper clips weighs 12.5 grams. A crate holds 1,000 boxes. What is the total weight of the crate in grams?"),
]
for num, q in wps:
    cell(ws2, r, 2, num + "  " + q, size=10, colspan=2)
    rh(ws2, r, 50); r+=1
    cell(ws2, r, 2, "Working:", bold=True, size=9)
    cell(ws2, r, 3, "", bg=WHITE)
    rh(ws2, r, 20); r+=1
    cell(ws2, r, 2, "Answer:", bold=True, size=9)
    cell(ws2, r, 3, "", bg=WHITE)
    rh(ws2, r, 20); r+=1
apply_border(ws2, r-9, 2, r-1, 3)
r+=1

# Answer Key Sheet 2
hdr(ws2, r, 1, "Answer Key — Flowchart 1 (starting 672.45)", GREEN, size=11, colspan=3); rh(ws2, r, 26); r+=1
for op, ans in fc1:
    cell(ws2, r, 2, op, bg=LIGHT_GREEN, size=9)
    cell(ws2, r, 3, ans, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws2, r, 18); r+=1
apply_border(ws2, r-6, 2, r-1, 3)
r+=1

hdr(ws2, r, 1, "Answer Key — Flowchart 2 (starting 3.085)", GREEN, size=11, colspan=3); rh(ws2, r, 26); r+=1
for op, ans in fc2:
    cell(ws2, r, 2, op, bg=LIGHT_GREEN, size=9)
    cell(ws2, r, 3, ans, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws2, r, 18); r+=1
apply_border(ws2, r-6, 2, r-1, 3)
r+=1

hdr(ws2, r, 1, "Answer Key — Word Problems", GREEN, size=11, colspan=3); rh(ws2, r, 26); r+=1
wp_ans = [
    ("Q1: 199.96 × 100", "19,996 km"),
    ("Q2: 456.8 ÷ 10", "45.68 cm per piece"),
    ("Q3: 12.5 × 1000", "12,500 grams"),
]
for q, a in wp_ans:
    cell(ws2, r, 2, q, bg=LIGHT_GREEN, size=9)
    cell(ws2, r, 3, a, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws2, r, 20); r+=1
apply_border(ws2, r-3, 2, r-1, 3)

# ─────────────────────────────────────────────
# SHEET 3: Fractions Quick Drill
# ─────────────────────────────────────────────
ws3 = wb.create_sheet("Fractions Quick Drill")
set_col_widths(ws3, [4, 30, 18, 20, 4])

r = 1
hdr(ws3, r, 1, "Fractions — Simplify, Compare & Convert", TEAL, size=14, colspan=4); rh(ws3, r, 36); r+=1
cell(ws3, r, 1, "Grade 5 | Vol 2 | Math Exam: Dec 18 | Hodder-Style Drill", bg=LIGHT_TEAL, size=10, colspan=4); rh(ws3, r, 20); r+=2

# Exercise 1
hdr(ws3, r, 1, "Exercise 1: Simplify Using HCF — Show Your Working", GREEN, size=11, colspan=4); rh(ws3, r, 28); r+=1
cell(ws3, r, 2, "Fraction", bg=LIGHT_GREEN, bold=True, align="center")
cell(ws3, r, 3, "HCF = ___", bg=LIGHT_GREEN, bold=True, align="center")
cell(ws3, r, 4, "Simplified = ___", bg=LIGHT_GREEN, bold=True, align="center")
rh(ws3, r, 20); r+=1

simplify_qs = [
    ("12/16", "4", "3/4"),
    ("18/24", "6", "3/4"),
    ("15/25", "5", "3/5"),
    ("24/36", "12", "2/3"),
    ("8/20",  "4", "2/5"),
    ("14/21", "7", "2/3"),
    ("30/45", "15", "2/3"),
    ("16/40", "8", "2/5"),
]
for frac, hcf, simp in simplify_qs:
    cell(ws3, r, 2, frac, size=11, bold=True, align="center")
    cell(ws3, r, 3, "", bg=WHITE)
    cell(ws3, r, 4, "", bg=WHITE)
    rh(ws3, r, 24); r+=1
apply_border(ws3, r-8, 2, r-1, 4)
r+=1

# Exercise 2
hdr(ws3, r, 1, "Exercise 2: Compare Fractions — Write < , > or =", BLUE, size=11, colspan=4); rh(ws3, r, 28); r+=1
cell(ws3, r, 2, "Left Fraction", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws3, r, 3, "< , > or =", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws3, r, 4, "Right Fraction", bg=LIGHT_BLUE, bold=True, align="center")
rh(ws3, r, 20); r+=1

compare_qs = [
    ("3/4", ">", "5/8"),
    ("2/3", "<", "3/4"),
    ("5/6", ">", "7/9"),
    ("4/5", "=", "8/10"),
    ("2/7", ">", "3/10"),
    ("7/8", "<", "11/12"),
]
for lf, sym, rf in compare_qs:
    cell(ws3, r, 2, lf, size=11, bold=True, align="center")
    cell(ws3, r, 3, "", bg=WHITE, align="center")
    cell(ws3, r, 4, rf, size=11, bold=True, align="center")
    rh(ws3, r, 24); r+=1
apply_border(ws3, r-6, 2, r-1, 4)
r+=1

# Exercise 3
hdr(ws3, r, 1, "Exercise 3: Fraction ↔ Decimal Conversion", PURPLE, size=11, colspan=4); rh(ws3, r, 28); r+=1
cell(ws3, r, 2, "Fraction → Decimal", bg=LIGHT_PURPLE, bold=True, align="center")
cell(ws3, r, 3, "Answer", bg=LIGHT_PURPLE, bold=True, align="center")
cell(ws3, r, 4, "Decimal → Fraction", bg=LIGHT_PURPLE, bold=True, align="center")
rh(ws3, r, 20); r+=1

conversions = [
    ("1/2 = ___", "0.5", "0.75 = ___", "3/4"),
    ("1/4 = ___", "0.25", "0.4 = ___", "2/5"),
    ("3/4 = ___", "0.75", "0.125 = ___", "1/8"),
    ("1/5 = ___", "0.2", "0.6 = ___", "3/5"),
]
for fq, fa, dq, da in conversions:
    cell(ws3, r, 2, fq, size=10)
    cell(ws3, r, 3, "", bg=WHITE)
    cell(ws3, r, 4, dq, size=10)
    rh(ws3, r, 24); r+=1
apply_border(ws3, r-4, 2, r-1, 4)
r+=1

# Note about right column answers
cell(ws3, r, 2, "Note: For decimal → fraction, write as a fraction in simplest form.", size=9, colspan=3, bg=LIGHT_YELLOW)
rh(ws3, r, 20); r+=2

# Answer Key Sheet 3
hdr(ws3, r, 1, "Answer Key — Exercise 1 (Simplify)", ORANGE, size=11, colspan=4); rh(ws3, r, 26); r+=1
cell(ws3, r, 2, "Fraction", bg=LIGHT_ORANGE, bold=True, align="center")
cell(ws3, r, 3, "HCF", bg=LIGHT_ORANGE, bold=True, align="center")
cell(ws3, r, 4, "Simplified", bg=LIGHT_ORANGE, bold=True, align="center")
rh(ws3, r, 20); r+=1
for frac, hcf, simp in simplify_qs:
    cell(ws3, r, 2, frac, bg=LIGHT_YELLOW, size=9, align="center")
    cell(ws3, r, 3, hcf, bg=LIGHT_YELLOW, bold=True, size=9, align="center")
    cell(ws3, r, 4, simp, bg=LIGHT_YELLOW, bold=True, size=9, align="center")
    rh(ws3, r, 18); r+=1
apply_border(ws3, r-8, 2, r-1, 4)
r+=1

hdr(ws3, r, 1, "Answer Key — Exercise 2 (Compare)", ORANGE, size=11, colspan=4); rh(ws3, r, 26); r+=1
for lf, sym, rf in compare_qs:
    cell(ws3, r, 2, lf + "  " + sym + "  " + rf, bg=LIGHT_YELLOW, bold=True, size=9, colspan=3)
    rh(ws3, r, 18); r+=1
apply_border(ws3, r-6, 2, r-1, 4)
r+=1

hdr(ws3, r, 1, "Answer Key — Exercise 3 (Conversions)", ORANGE, size=11, colspan=4); rh(ws3, r, 26); r+=1
for fq, fa, dq, da in conversions:
    cell(ws3, r, 2, fq + "  →  " + fa, bg=LIGHT_YELLOW, bold=True, size=9)
    cell(ws3, r, 3, "")
    cell(ws3, r, 4, dq + "  →  " + da, bg=LIGHT_YELLOW, bold=True, size=9)
    rh(ws3, r, 18); r+=1
apply_border(ws3, r-4, 2, r-1, 4)

wb.save("Grade5_Math_Vol2_Hodder_Drill.xlsx")
print("Done: Grade5_Math_Vol2_Hodder_Drill.xlsx")
