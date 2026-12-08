from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ── helpers ──────────────────────────────────────────────────────────────────
BLUE   = "4472C4"
GREEN  = "70AD47"
ORANGE = "ED7D31"
PURPLE = "7030A0"
YELLOW = "FFE699"
LIGHT_BLUE = "DEEAF1"
LIGHT_GREEN = "E2EFDA"
LIGHT_ORANGE = "FCE4D6"
LIGHT_PURPLE = "EAD1DC"
WHITE  = "FFFFFF"

def hdr(ws, row, col, text, bg, bold=True, size=12):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color="FFFFFF" if bg not in (YELLOW,) else "000000")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return c

def cell(ws, row, col, text="", bg=None, bold=False, align="left", size=11, color="000000"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return c

def thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def apply_border(ws, min_row, min_col, max_row, max_col):
    for r in range(min_row, max_row+1):
        for c in range(min_col, max_col+1):
            ws.cell(r, c).border = thin_border()

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def row_height(ws, row, h):
    ws.row_dimensions[row].height = h


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 1 — Place Value
# ═════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "1. Place Value"
set_col_widths(ws1, [4, 22, 12, 12, 12, 12, 12, 12, 12, 12, 12])

row_height(ws1, 1, 40)
ws1.merge_cells("B1:K1")
hdr(ws1, 1, 2, "📍 Place Value", BLUE, size=14)

row_height(ws1, 2, 14)
ws1.merge_cells("B3:K3")
cell(ws1, 3, 2, "Each digit has a PLACE (position) and a VALUE (amount it stands for).", LIGHT_BLUE, bold=True)

# Place value chart header
places = ["Billions","Hundred\nMillions","Ten\nMillions","Millions","Hundred\nThousands","Ten\nThousands","Thousands","Hundreds","Tens","Ones"]
for i, p in enumerate(places, 2):
    hdr(ws1, 5, i, p, BLUE, size=9)
    row_height(ws1, 5, 36)

# Example numbers
examples = [
    (3_456_789, [0,0,0,3,0,4,5,6,7,8,9]),
    (27_040_500, [0,0,0,0,2,7,0,4,0,5,0]),
    (1_000_000_000, [1,0,0,0,0,0,0,0,0,0,0]),
]
for idx, (num, digits) in enumerate(examples):
    r = 6 + idx
    row_height(ws1, r, 22)
    cell(ws1, r, 2, f"{num:,}", LIGHT_BLUE if idx % 2 == 0 else WHITE, bold=True, align="right")
    for ci, d in enumerate(digits[1:], 2):
        cell(ws1, r, ci+1, d if d else "", LIGHT_BLUE if idx % 2 == 0 else WHITE, align="center")
apply_border(ws1, 5, 2, 8, 11)

# Section: Write in words
row_height(ws1, 10, 30)
ws1.merge_cells("B10:K10")
hdr(ws1, 10, 2, "✏️  Write the number in words", GREEN, size=11)

word_qs = [
    ("4,205,087", ""),
    ("900,060", ""),
    ("13,000,500", ""),
]
for idx, (n, _) in enumerate(word_qs):
    r = 11 + idx * 2
    row_height(ws1, r, 22)
    ws1.merge_cells(f"B{r}:C{r}")
    cell(ws1, r, 2, f"{idx+1}.  {n}", LIGHT_GREEN, bold=True)
    ws1.merge_cells(f"D{r}:K{r}")
    cell(ws1, r, 4, "____________________________________________________", align="left")
apply_border(ws1, 11, 2, 16, 11)

# Section: Expanded form
row_height(ws1, 18, 30)
ws1.merge_cells("B18:K18")
hdr(ws1, 18, 2, "✏️  Write in expanded form   e.g.  3,042  →  3000 + 40 + 2", ORANGE, size=11)
exp_qs = ["56,308", "7,090,021", "420,005"]
for idx, n in enumerate(exp_qs):
    r = 19 + idx * 2
    row_height(ws1, r, 22)
    ws1.merge_cells(f"B{r}:C{r}")
    cell(ws1, r, 2, f"{idx+1}.  {n}", LIGHT_ORANGE, bold=True)
    ws1.merge_cells(f"D{r}:K{r}")
    cell(ws1, r, 4, "____________________________________________________", align="left")
apply_border(ws1, 19, 2, 24, 11)


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 2 — Comparing & Ordering
# ═════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("2. Compare & Order")
set_col_widths(ws2, [4, 24, 8, 24, 10, 20, 20, 20, 20])

ws2.merge_cells("B1:I1")
hdr(ws2, 1, 2, "🔁 Comparing & Ordering Numbers", GREEN, size=14)
row_height(ws2, 1, 40)

ws2.merge_cells("B3:I3")
cell(ws2, 3, 2, "Use  >  (greater than),  <  (less than),  =  (equal to)", LIGHT_GREEN, bold=True)

# Compare section
ws2.merge_cells("B5:I5")
hdr(ws2, 5, 2, "✏️  Fill in  > , <  or  =", GREEN, size=11)
row_height(ws2, 5, 28)

cmp_qs = [
    ("3,456,789", "3,654,789"),
    ("700,000", "7 × 100,000"),
    ("10,000,000", "9,999,999"),
    ("2,050,000", "2,500,000"),
    ("45,045", "45,045"),
]
for idx, (a, b) in enumerate(cmp_qs):
    r = 6 + idx * 2
    row_height(ws2, r, 22)
    cell(ws2, r, 2, f"{idx+1}.  {a}", LIGHT_GREEN if idx%2==0 else WHITE, bold=True, align="right")
    cell(ws2, r, 3, "___", align="center")
    cell(ws2, r, 4, b, LIGHT_GREEN if idx%2==0 else WHITE, bold=True)
apply_border(ws2, 5, 2, 15, 4)

# Order section
ws2.merge_cells("B17:I17")
hdr(ws2, 17, 2, "✏️  Arrange in ASCENDING order (smallest → largest)", ORANGE, size=11)
row_height(ws2, 17, 28)

order_qs = [
    ("3,210,000  |  3,021,000  |  3,201,000  |  3,120,000",),
    ("56,789  |  5,678,900  |  567,890  |  5,678",),
    ("100,100  |  101,000  |  10,100  |  110,000",),
]
for idx, (q,) in enumerate(order_qs):
    r = 18 + idx * 3
    row_height(ws2, r, 20)
    ws2.merge_cells(f"B{r}:I{r}")
    cell(ws2, r, 2, f"{idx+1}.  {q}", LIGHT_ORANGE if idx%2==0 else WHITE, bold=True)
    r2 = r + 1
    row_height(ws2, r2, 22)
    ws2.merge_cells(f"B{r2}:I{r2}")
    cell(ws2, r2, 2, "Answer: ________________________________________________", align="left")
apply_border(ws2, 18, 2, 26, 9)


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 3 — Rounding
# ═════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("3. Rounding")
set_col_widths(ws3, [4, 24, 20, 20, 20, 20])

ws3.merge_cells("B1:F1")
hdr(ws3, 1, 2, "🔵 Rounding Numbers", ORANGE, size=14)
row_height(ws3, 1, 40)

ws3.merge_cells("B3:F3")
cell(ws3, 3, 2, "Rule: Look at the digit to the RIGHT of the rounding place.", LIGHT_ORANGE, bold=True)
ws3.merge_cells("B4:F4")
cell(ws3, 4, 2, "  ≥ 5  →  round UP  |  < 5  →  round DOWN (keep same)", LIGHT_ORANGE)

# Table header
for ci, t in enumerate(["Number", "Round to\nNearest 10", "Round to\nNearest 100", "Round to\nNearest 1,000", "Round to\nNearest 10,000"], 2):
    hdr(ws3, 6, ci, t, ORANGE, size=10)
    row_height(ws3, 6, 36)

round_nums = [4_567, 83_241, 609_875, 1_245_499, 7_500_001, 34_567_890]
for idx, n in enumerate(round_nums):
    r = 7 + idx
    row_height(ws3, r, 22)
    bg = LIGHT_ORANGE if idx % 2 == 0 else WHITE
    cell(ws3, r, 2, f"{n:,}", bg, bold=True, align="right")
    for ci in range(3, 7):
        cell(ws3, r, ci, "", bg, align="center")
apply_border(ws3, 6, 2, 12, 6)

# Word problems
ws3.merge_cells("B14:F14")
hdr(ws3, 14, 2, "✏️  Round & Solve", PURPLE, size=11)
row_height(ws3, 14, 28)

wp = [
    "A concert had 47,382 attendees. Round to the nearest thousand.",
    "A country has a population of 8,345,629. Round to the nearest million.",
    "A new stadium cost $234,567,800. Round to the nearest ten million.",
]
for idx, q in enumerate(wp):
    r = 15 + idx * 3
    row_height(ws3, r, 20)
    ws3.merge_cells(f"B{r}:F{r}")
    cell(ws3, r, 2, f"{idx+1}.  {q}", LIGHT_PURPLE if idx%2==0 else WHITE)
    r2 = r + 1
    row_height(ws3, r2, 22)
    ws3.merge_cells(f"B{r2}:F{r2}")
    cell(ws3, r2, 2, "Answer: ____________________________________", align="left")
apply_border(ws3, 15, 2, 23, 6)


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 4 — Factors & Multiples
# ═════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("4. Factors & Multiples")
set_col_widths(ws4, [4, 26, 14, 14, 14, 14, 14, 14])

ws4.merge_cells("B1:H1")
hdr(ws4, 1, 2, "✖️  Factors & Multiples", PURPLE, size=14)
row_height(ws4, 1, 40)

ws4.merge_cells("B3:H3")
cell(ws4, 3, 2, "FACTORS divide a number exactly.   MULTIPLES are the times table of a number.", LIGHT_PURPLE, bold=True)

# Factors
ws4.merge_cells("B5:H5")
hdr(ws4, 5, 2, "✏️  List ALL factors", PURPLE, size=11)
row_height(ws4, 5, 28)

factor_qs = [24, 36, 48, 100, 120]
for idx, n in enumerate(factor_qs):
    r = 6 + idx * 2
    row_height(ws4, r, 22)
    ws4.merge_cells(f"B{r}:C{r}")
    cell(ws4, r, 2, f"{idx+1}.  Factors of {n}:", LIGHT_PURPLE if idx%2==0 else WHITE, bold=True)
    ws4.merge_cells(f"D{r}:H{r}")
    cell(ws4, r, 4, "__________________________________________________", align="left")
apply_border(ws4, 5, 2, 15, 8)

# Multiples
ws4.merge_cells("B17:H17")
hdr(ws4, 17, 2, "✏️  Write the first 8 multiples", GREEN, size=11)
row_height(ws4, 17, 28)

mult_qs = [7, 9, 11, 12]
for idx, n in enumerate(mult_qs):
    r = 18 + idx * 2
    row_height(ws4, r, 22)
    ws4.merge_cells(f"B{r}:C{r}")
    cell(ws4, r, 2, f"{idx+1}.  Multiples of {n}:", LIGHT_GREEN if idx%2==0 else WHITE, bold=True)
    ws4.merge_cells(f"D{r}:H{r}")
    cell(ws4, r, 4, "____, ____, ____, ____, ____, ____, ____, ____", align="left")
apply_border(ws4, 17, 2, 25, 8)

# Prime / Composite
ws4.merge_cells("B27:H27")
hdr(ws4, 27, 2, "✏️  Prime or Composite?   Write P or C", ORANGE, size=11)
row_height(ws4, 27, 28)

pc_nums = [2, 9, 13, 15, 23, 27, 37, 51, 97, 99]
for idx, n in enumerate(pc_nums):
    r = 28 + (idx // 5) * 2
    col_base = 2 + (idx % 5) * 2 - (1 if idx % 5 > 0 else 0)
    # simpler: just list them
row_height(ws4, 28, 22)
row_height(ws4, 29, 22)
row_height(ws4, 30, 22)
for idx, n in enumerate(pc_nums):
    r = 28 + idx // 5
    col = 2 + (idx % 5) * 1
    bg = LIGHT_ORANGE if (idx // 5) % 2 == 0 else WHITE
    cell(ws4, r, col + idx % 5, f"{n}: ___", bg, align="center")

# redo cleanly
for r in range(28, 31):
    for c in range(2, 8):
        ws4.cell(r, c).value = ""

row_height(ws4, 28, 22)
items_line1 = pc_nums[:5]
items_line2 = pc_nums[5:]
for idx, n in enumerate(items_line1):
    cell(ws4, 28, 2+idx, f"  {n}: ____", LIGHT_ORANGE, align="left")
for idx, n in enumerate(items_line2):
    cell(ws4, 29, 2+idx, f"  {n}: ____", WHITE, align="left")
apply_border(ws4, 27, 2, 29, 7)


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 5 — Kinds of Numbers
# ═════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("5. Kinds of Numbers")
set_col_widths(ws5, [4, 28, 14, 14, 14, 14, 14])

ws5.merge_cells("B1:G1")
hdr(ws5, 1, 2, "🔢 Kinds of Numbers", "4472C4", size=14)
row_height(ws5, 1, 40)

# ── Reference table ──────────────────────────────────────────────────────────
kinds = [
    ("Natural Numbers",   "1, 2, 3, 4, 5 …",          "Counting numbers. Start from 1.",              LIGHT_BLUE),
    ("Whole Numbers",     "0, 1, 2, 3, 4, 5 …",        "Natural numbers PLUS zero.",                   LIGHT_GREEN),
    ("Even Numbers",      "0, 2, 4, 6, 8 …",           "Divisible by 2 (last digit 0,2,4,6,8).",       LIGHT_ORANGE),
    ("Odd Numbers",       "1, 3, 5, 7, 9 …",           "NOT divisible by 2 (last digit 1,3,5,7,9).",   LIGHT_PURPLE),
    ("Prime Numbers",     "2, 3, 5, 7, 11, 13 …",      "Exactly 2 factors: 1 and itself.",             LIGHT_BLUE),
    ("Composite Numbers", "4, 6, 8, 9, 10, 12 …",      "More than 2 factors. NOT prime.",              LIGHT_GREEN),
    ("Fractions",         "1/2, 3/4, 7/8 …",           "Part of a whole. Numerator ÷ Denominator.",    LIGHT_ORANGE),
    ("Decimals",          "0.5, 3.14, 10.75 …",        "Another way to write fractions (base 10).",    LIGHT_PURPLE),
]

for ci, t in enumerate(["Kind", "Examples", "What it means"], 2):
    hdr(ws5, 3, ci if ci < 4 else ci+2, t, BLUE, size=10)
ws5.merge_cells("D3:G3")
hdr(ws5, 3, 2, "Kind of Number", BLUE, size=10)
hdr(ws5, 3, 3, "Examples", BLUE, size=10)
ws5.merge_cells("D3:G3")
hdr(ws5, 3, 4, "What it means", BLUE, size=10)
row_height(ws5, 3, 28)

for idx, (kind, ex, meaning, bg) in enumerate(kinds):
    r = 4 + idx
    row_height(ws5, r, 24)
    cell(ws5, r, 2, kind, bg, bold=True)
    cell(ws5, r, 3, ex, bg, align="center")
    ws5.merge_cells(f"D{r}:G{r}")
    cell(ws5, r, 4, meaning, bg)
apply_border(ws5, 3, 2, 11, 7)

# ── Section: Classify numbers ─────────────────────────────────────────────────
ws5.merge_cells("B13:G13")
hdr(ws5, 13, 2, "✏️  Classify each number — tick ALL that apply", GREEN, size=11)
row_height(ws5, 13, 28)

classify_hdr = ["Number", "Natural?", "Whole?", "Even?", "Prime?", "Composite?"]
for ci, t in enumerate(classify_hdr, 2):
    hdr(ws5, 14, ci, t, GREEN, size=9)
    row_height(ws5, 14, 30)

classify_nums = [0, 1, 7, 12, 25, 36, 97, 100]
for idx, n in enumerate(classify_nums):
    r = 15 + idx
    row_height(ws5, r, 22)
    bg = LIGHT_GREEN if idx % 2 == 0 else WHITE
    cell(ws5, r, 2, str(n), bg, bold=True, align="center")
    for ci in range(3, 8):
        cell(ws5, r, ci, "", bg, align="center")
apply_border(ws5, 14, 2, 22, 7)

# ── Section: Fractions ───────────────────────────────────────────────────────
ws5.merge_cells("B24:G24")
hdr(ws5, 24, 2, "📌 Types of Fractions", ORANGE, size=12)
row_height(ws5, 24, 30)

frac_types = [
    ("Proper Fraction",   "Numerator < Denominator",  "1/3,  2/5,  7/9",   "Value is LESS than 1"),
    ("Improper Fraction", "Numerator ≥ Denominator",  "5/3,  9/4,  11/7",  "Value is 1 or MORE"),
    ("Mixed Number",      "Whole + Proper Fraction",  "1½,  2¾,  3⅕",     "Whole number + fraction"),
]
for ci, t in enumerate(["Type", "Rule", "Examples", "Think of it as …"], 2):
    hdr(ws5, 25, ci, t, ORANGE, size=9)
    row_height(ws5, 25, 28)

for idx, (t, rule, ex, tip) in enumerate(frac_types):
    r = 26 + idx
    row_height(ws5, r, 24)
    bg = LIGHT_ORANGE if idx % 2 == 0 else WHITE
    cell(ws5, r, 2, t, bg, bold=True)
    cell(ws5, r, 3, rule, bg)
    cell(ws5, r, 4, ex, bg, align="center")
    cell(ws5, r, 5, tip, bg)
apply_border(ws5, 25, 2, 28, 5)

# ── Section: Convert improper ↔ mixed ────────────────────────────────────────
ws5.merge_cells("B30:G30")
hdr(ws5, 30, 2, "✏️  Convert: Improper ↔ Mixed Number", PURPLE, size=11)
row_height(ws5, 30, 28)

ws5.merge_cells("B31:C31")
hdr(ws5, 31, 2, "Improper → Mixed", PURPLE, size=10)
ws5.merge_cells("E31:G31")
hdr(ws5, 31, 5, "Mixed → Improper", PURPLE, size=10)
row_height(ws5, 31, 26)

imp_to_mix = ["11/4", "17/5", "23/6", "31/8"]
mix_to_imp = ["3½", "2¾", "4⅓", "5⅖"]

for idx in range(4):
    r = 32 + idx
    row_height(ws5, r, 22)
    bg = LIGHT_PURPLE if idx % 2 == 0 else WHITE
    ws5.merge_cells(f"B{r}:C{r}")
    cell(ws5, r, 2, f"{idx+1}.  {imp_to_mix[idx]}  =  _______", bg, bold=True)
    cell(ws5, r, 4, "")
    ws5.merge_cells(f"E{r}:G{r}")
    cell(ws5, r, 5, f"{idx+1}.  {mix_to_imp[idx]}  =  _______", bg, bold=True)
apply_border(ws5, 31, 2, 35, 7)

# ── Section: Decimals ────────────────────────────────────────────────────────
ws5.merge_cells("B37:G37")
hdr(ws5, 37, 2, "📌 Decimals — Place Value (tenths, hundredths, thousandths)", BLUE, size=11)
row_height(ws5, 37, 28)

dec_hdr = ["Decimal", "Ones", "Tenths\n(÷10)", "Hundredths\n(÷100)", "Thousandths\n(÷1000)", "As Fraction"]
for ci, t in enumerate(dec_hdr, 2):
    hdr(ws5, 38, ci, t, BLUE, size=9)
    row_height(ws5, 38, 36)

dec_nums = ["3.5", "0.47", "2.306", "10.08", "0.750"]
for idx, d in enumerate(dec_nums):
    r = 39 + idx
    row_height(ws5, r, 22)
    bg = LIGHT_BLUE if idx % 2 == 0 else WHITE
    cell(ws5, r, 2, d, bg, bold=True, align="center")
    for ci in range(3, 8):
        cell(ws5, r, ci, "", bg, align="center")
apply_border(ws5, 38, 2, 43, 7)

# ── Section: Fraction ↔ Decimal ──────────────────────────────────────────────
ws5.merge_cells("B45:G45")
hdr(ws5, 45, 2, "✏️  Convert: Fraction ↔ Decimal", GREEN, size=11)
row_height(ws5, 45, 28)

ws5.merge_cells("B46:C46")
hdr(ws5, 46, 2, "Fraction → Decimal", GREEN, size=10)
ws5.merge_cells("E46:G46")
hdr(ws5, 46, 5, "Decimal → Fraction", GREEN, size=10)
row_height(ws5, 46, 26)

frac_dec = [("1/2", "0.5"), ("3/4", "0.75"), ("1/5", "0.2"), ("7/10", "0.7")]
dec_frac = [("0.25", "1/4"), ("0.6", "3/5"), ("0.125", "1/8"), ("0.80", "4/5")]

for idx in range(4):
    r = 47 + idx
    row_height(ws5, r, 22)
    bg = LIGHT_GREEN if idx % 2 == 0 else WHITE
    ws5.merge_cells(f"B{r}:C{r}")
    cell(ws5, r, 2, f"{idx+1}.  {frac_dec[idx][0]}  =  _______", bg, bold=True)
    cell(ws5, r, 4, "")
    ws5.merge_cells(f"E{r}:G{r}")
    cell(ws5, r, 5, f"{idx+1}.  {dec_frac[idx][0]}  =  _______", bg, bold=True)
apply_border(ws5, 46, 2, 50, 7)


# ═════════════════════════════════════════════════════════════════════════════
# SHEET 6 — Answer Key
# ═════════════════════════════════════════════════════════════════════════════
import math

def factors_of(n):
    return sorted([i for i in range(1, n+1) if n % i == 0])

def is_prime(n):
    if n < 2: return False
    for i in range(2, int(math.sqrt(n))+1):
        if n % i == 0: return False
    return True

ws6 = wb.create_sheet("Answer Key")
set_col_widths(ws6, [4, 40, 40])

ws6.merge_cells("B1:C1")
hdr(ws6, 1, 2, "🔑 Answer Key  (For Teacher / Parent Use)", "595959", size=14)
row_height(ws6, 1, 40)

answers = [
    ("Sheet 1 — Place Value", None),
    ("Write in words:", None),
    ("1.  4,205,087", "Four million, two hundred five thousand, eighty-seven"),
    ("2.  900,060", "Nine hundred thousand, sixty"),
    ("3.  13,000,500", "Thirteen million, five hundred"),
    ("Expanded form:", None),
    ("1.  56,308", "50,000 + 6,000 + 300 + 8"),
    ("2.  7,090,021", "7,000,000 + 90,000 + 21"),
    ("3.  420,005", "400,000 + 20,000 + 5"),
    ("", None),
    ("Sheet 2 — Compare & Order", None),
    ("1.  3,456,789  _  3,654,789", "<"),
    ("2.  700,000  _  7 × 100,000", "="),
    ("3.  10,000,000  _  9,999,999", ">"),
    ("4.  2,050,000  _  2,500,000", "<"),
    ("5.  45,045  _  45,045", "="),
    ("Order 1:", "3,021,000 < 3,120,000 < 3,201,000 < 3,210,000"),
    ("Order 2:", "5,678 < 56,789 < 567,890 < 5,678,900"),
    ("Order 3:", "10,100 < 100,100 < 101,000 < 110,000"),
    ("", None),
    ("Sheet 3 — Rounding", None),
    ("4,567", "Nearest 10: 4,570  |  100: 4,600  |  1,000: 5,000  |  10,000: 0"),
    ("83,241", "Nearest 10: 83,240  |  100: 83,200  |  1,000: 83,000  |  10,000: 80,000"),
    ("609,875", "Nearest 10: 609,880  |  100: 609,900  |  1,000: 610,000  |  10,000: 610,000"),
    ("1,245,499", "Nearest 10: 1,245,500  |  100: 1,245,500  |  1,000: 1,245,000  |  10,000: 1,250,000"),
    ("Word 1 (47,382):", "47,000"),
    ("Word 2 (8,345,629):", "8,000,000"),
    ("Word 3 ($234,567,800):", "$230,000,000"),
    ("", None),
    ("Sheet 4 — Factors & Multiples", None),
]
for n in [24, 36, 48, 100, 120]:
    answers.append((f"Factors of {n}:", "  ".join(str(x) for x in factors_of(n))))
for n in [7, 9, 11, 12]:
    mults = ", ".join(str(n*i) for i in range(1, 9))
    answers.append((f"First 8 multiples of {n}:", mults))
answers.append(("Prime/Composite:", None))
for n in pc_nums:
    answers.append((f"  {n}:", "Prime (P)" if is_prime(n) else "Composite (C)"))

answers += [
    ("", None),
    ("Sheet 5 — Kinds of Numbers", None),
    ("Classify (Natural / Whole / Even / Prime / Composite):", None),
    ("  0", "Whole ✓"),
    ("  1", "Natural ✓  Whole ✓  Odd"),
    ("  7", "Natural ✓  Whole ✓  Odd  Prime ✓"),
    ("  12", "Natural ✓  Whole ✓  Even ✓  Composite ✓"),
    ("  25", "Natural ✓  Whole ✓  Odd  Composite ✓"),
    ("  36", "Natural ✓  Whole ✓  Even ✓  Composite ✓"),
    ("  97", "Natural ✓  Whole ✓  Odd  Prime ✓"),
    ("  100", "Natural ✓  Whole ✓  Even ✓  Composite ✓"),
    ("Improper → Mixed:", None),
    ("  11/4", "2¾"),
    ("  17/5", "3⅖"),
    ("  23/6", "3⅚"),
    ("  31/8", "3⅞"),
    ("Mixed → Improper:", None),
    ("  3½", "7/2"),
    ("  2¾", "11/4"),
    ("  4⅓", "13/3"),
    ("  5⅖", "27/5"),
    ("Fraction → Decimal:", None),
    ("  1/2", "0.5"),
    ("  3/4", "0.75"),
    ("  1/5", "0.2"),
    ("  7/10", "0.7"),
    ("Decimal → Fraction:", None),
    ("  0.25", "1/4"),
    ("  0.6", "3/5"),
    ("  0.125", "1/8"),
    ("  0.80", "4/5  (or 8/10 simplified)"),
]

r = 3
for q, a in answers:
    row_height(ws6, r, 20)
    if a is None:
        ws6.merge_cells(f"B{r}:C{r}")
        cell(ws6, r, 2, q, LIGHT_BLUE if q else None, bold=True if q else False)
    else:
        cell(ws6, r, 2, q)
        cell(ws6, r, 3, a, YELLOW, bold=True)
        apply_border(ws6, r, 2, r, 3)
    r += 1

out = "/Users/gchauhan/Downloads/Grade 5/Grade5_Numbers_Worksheet.xlsx"
wb.save(out)
print("Saved:", out)
