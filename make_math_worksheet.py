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
# SHEET 1: Section A — MCQ (5 Marks)
# ─────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "A-MCQ 5M"
set_col_widths(ws1, [3, 6, 42, 20, 20])

r = 1
hdr(ws1, r, 1, "GRADE 5 — MATHEMATICS VOL 2 — PRACTICE WORKSHEET", TEAL, size=14, colspan=5); rh(ws1, r, 36)
r = 2
hdr(ws1, r, 1, "Name: ______________________________    Date: __________    Total: 30 Marks", BLUE, size=11, colspan=5); rh(ws1, r, 28)

r = 3
hdr(ws1, r, 1, "SECTION A — MULTIPLE CHOICE QUESTIONS                                              [5 × 1 = 5 Marks]", TEAL, size=12, colspan=5); rh(ws1, r, 30)
r += 1
cell(ws1, r, 1, "Circle the letter of the correct answer.", None, bold=True, colspan=5); rh(ws1, r, 20)
ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)

questions_mcq = [
    (
        "1.",
        "In the number 8.304, the digit 3 is in the __________ place.",
        ["A) ones", "B) tenths", "C) hundredths", "D) thousandths"],
        "B) tenths"
    ),
    (
        "2.",
        "Which decimal is EQUIVALENT to 0.560?",
        ["A) 0.506", "B) 0.56", "C) 5.60", "D) 0.0056"],
        "B) 0.56"
    ),
    (
        "3.",
        "What is the simplest form of 18/24?",
        ["A) 9/12", "B) 6/8", "C) 3/4", "D) 2/3"],
        "C) 3/4"
    ),
    (
        "4.",
        "Point (−4, 3) lies in which quadrant?",
        ["A) Q1", "B) Q2", "C) Q3", "D) Q4"],
        "B) Q2"
    ),
    (
        "5.",
        "If point P is at (5, −2) and is reflected across the x-axis, where does it land?",
        ["A) (−5, −2)", "B) (5, 2)", "C) (−5, 2)", "D) (2, 5)"],
        "B) (5, 2)"
    ),
]

for q_num, (num, question, options, _answer) in enumerate(questions_mcq):
    r += 1
    bg = LIGHT_TEAL if q_num % 2 == 0 else LIGHT_BLUE
    cell(ws1, r, 1, num, bg, bold=True, align="center")
    ws1.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    cell(ws1, r, 2, question, bg, bold=True, size=11)
    rh(ws1, r, 28)
    for opt in options:
        r += 1
        cell(ws1, r, 1, "", bg)
        ws1.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        cell(ws1, r, 2, "    " + opt, bg, size=11)
        rh(ws1, r, 20)
    r += 1
    rh(ws1, r, 8)

apply_border(ws1, 4, 1, r - 1, 5)


# ─────────────────────────────────────────────────────────────
# SHEET 2: Section B — Short Answer (8 Marks)
# ─────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("B-Short 8M")
set_col_widths(ws2, [3, 6, 50, 32])

r = 1
hdr(ws2, r, 1, "SECTION B — SHORT ANSWER QUESTIONS                                                [8 Marks]", GREEN, size=12, colspan=4); rh(ws2, r, 30)
r += 1
cell(ws2, r, 1, "Answer each question. Show all working where needed.", None, bold=True, colspan=4); rh(ws2, r, 22)
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

short_qs = [
    ("Q6.", "[1M]", "Write the number 26.413 in EXPANDED FORM.\n\nAnswer: _______________________________________________"),
    ("Q7.", "[1M]", "Write the number which has 4 ones, 0 tenths, 7 hundredths, and 2 thousandths.\n\nAnswer: _______________________________________________"),
    ("Q8.", "[2M]", "Compare using < or >:\n\n(a) 0.506  ___  0.56\n\n(b) 7.40  ___  7.4"),
    ("Q9.", "[2M]", "Simplify each fraction completely:\n\n(a) 24/36 = _______\n\n(b) 45/60 = _______"),
    ("Q10.", "[2M]", "Write the equivalent fraction:\n\n(a) 2/5 = __/20\n\n(b) 3/4 = 12/__"),
]

for i, (num, marks, question) in enumerate(short_qs):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws2, r, 1, num, bg, bold=True, align="center")
    cell(ws2, r, 2, marks, bg, bold=True, align="center", color="C62828")
    ws2.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    cell(ws2, r, 3, question, bg, size=11)
    rh(ws2, r, 72)
    r += 1
    rh(ws2, r, 8)

apply_border(ws2, 2, 1, r - 1, 4)


# ─────────────────────────────────────────────────────────────
# SHEET 3: Section C — Evaluate (9 Marks)
# ─────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("C-Evaluate 9M")
set_col_widths(ws3, [3, 6, 50, 32])

r = 1
hdr(ws3, r, 1, "SECTION C — EVALUATE / SHOW YOUR WORK                                             [9 Marks]", ORANGE, size=12, colspan=4); rh(ws3, r, 30)
r += 1
cell(ws3, r, 1, "Show full working for each question.", None, bold=True, colspan=4); rh(ws3, r, 22)
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

eval_qs = [
    ("Q11.", "[2M]",
     "Order these decimals from SMALLEST to LARGEST:\n\n3.4,   3.041,   3.14,   3.40\n\nWorking:\n\n\nAnswer: _________________________________"),
    ("Q12.", "[2M]",
     "Simplify 36/48 to its simplest form.\nShow the HCF and all division steps.\n\nHCF of 36 and 48 = _______\n\nWorking:\n\n\nSimplest Form = ___________"),
    ("Q13.", "[2M]",
     "Plot and label the following points on the coordinate grid below.\nThen write which quadrant or axis each point lies on.\n\nA(3, 4)  →  Quadrant: _____\nB(−2, 5) →  Quadrant: _____\nC(−3, −1) → Quadrant: _____\nD(0, −4) →  On axis: ______\n\n[Draw a grid in your answer booklet from −5 to 5 on both axes]"),
    ("Q14.", "[3M]",
     "Complete the reflection table:\n\nOriginal Point  |  Reflect across x-axis  |  Reflect across y-axis  |  Reflect across origin\n(4, −3)         |  ___________           |  ___________           |  ___________\n(−2, 6)         |  ___________           |  ___________           |  ___________\n(5, 5)          |  ___________           |  ___________           |  ___________"),
]

for i, (num, marks, question) in enumerate(eval_qs):
    r += 1
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws3, r, 1, num, bg, bold=True, align="center")
    cell(ws3, r, 2, marks, bg, bold=True, align="center", color="C62828")
    ws3.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    cell(ws3, r, 3, question, bg, size=11)
    rh(ws3, r, 100 if i == 3 else 80)
    r += 1
    rh(ws3, r, 8)

apply_border(ws3, 2, 1, r - 1, 4)


# ─────────────────────────────────────────────────────────────
# SHEET 4: Section D — Application (8 Marks)
# ─────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("D-Application 8M")
set_col_widths(ws4, [3, 6, 50, 32])

r = 1
hdr(ws4, r, 1, "SECTION D — APPLICATION / WORD PROBLEMS                                           [8 Marks]", PURPLE, size=12, colspan=4); rh(ws4, r, 30)
r += 1
cell(ws4, r, 1, "Read each problem carefully. Show all working clearly.", None, bold=True, colspan=4); rh(ws4, r, 22)
ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

app_qs = [
    ("Q15.", "[2M]",
     "Priya ran 8.304 km on Monday and 8.34 km on Tuesday.\n\n(a) Which day did she run FARTHER? Show your comparison.\n\nWorking:\n\n\nAnswer: _____________________________\n\n(b) By how much? (Hint: subtract the smaller from the larger.)\n\nAnswer: _____________________________"),
    ("Q16.", "[2M]",
     "A recipe uses 3/4 cup of sugar for a full batch.\n\n(a) If Rishi makes HALF a batch, how much sugar does he need?\n    Express your answer as a fraction in simplest form.\n\nWorking:\n\n\nAnswer: ___________\n\n(b) What fraction of sugar remains from a full 1-cup container after making the half batch?\n\nAnswer: ___________"),
    ("Q17.", "[2M]",
     "On a coordinate grid, triangle ABC has vertices:\n    A(2, 3),  B(5, 3),  C(5, 1)\n\n(a) Reflect the triangle across the y-axis.\n    Write the new coordinates:\n    A' = ______,   B' = ______,   C' = ______\n\n(b) In which quadrant does the reflected triangle lie? _______"),
    ("Q18.", "[2M]",
     "A school has 480 students. 3/8 of them play football.\n\n(a) How many students play football?\n\nWorking:\n\n\nAnswer: ___________\n\n(b) The remaining students are split equally into 5 clubs.\n    How many students are in each club?\n\nWorking:\n\n\nAnswer: ___________"),
]

for i, (num, marks, question) in enumerate(app_qs):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    cell(ws4, r, 1, num, bg, bold=True, align="center")
    cell(ws4, r, 2, marks, bg, bold=True, align="center", color="C62828")
    ws4.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    cell(ws4, r, 3, question, bg, size=11)
    rh(ws4, r, 110)
    r += 1
    rh(ws4, r, 8)

apply_border(ws4, 2, 1, r - 1, 4)


# ─────────────────────────────────────────────────────────────
# SHEET 5: Answer Key
# ─────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("Answer Key")
set_col_widths(ws5, [4, 10, 40, 36])

r = 1
hdr(ws5, r, 1, "ANSWER KEY — GRADE 5 MATHEMATICS VOL 2 PRACTICE WORKSHEET", RED, size=13, colspan=4); rh(ws5, r, 36)

r = 2
hdr(ws5, r, 1, "SECTION A — MCQ (5 Marks)", TEAL, size=12, colspan=4); rh(ws5, r, 28)
r += 1
cell(ws5, r, 1, "Q#", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 2, "Marks", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 3, "Answer", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 4, "Explanation", TEAL, bold=True, align="center", color="FFFFFF")
rh(ws5, r, 22)
start_a = r
mcq_ans = [
    ("Q1", "1M", "B) tenths", "In 8.304, the digit after the decimal point is in the tenths place. 8.3 → 3 is tenths."),
    ("Q2", "1M", "B) 0.56", "0.560 = 0.56 (trailing zero doesn't change value). 0.56 ≠ 0.506 (different values)."),
    ("Q3", "1M", "C) 3/4", "18/24 ÷ 6/6 = 3/4. HCF(18,24)=6. So 18÷6=3, 24÷6=4."),
    ("Q4", "1M", "B) Q2", "Q2 has x negative and y positive: (−4, 3) → x=−4 (negative), y=3 (positive) ✓"),
    ("Q5", "1M", "B) (5, 2)", "Reflect across x-axis: (x, y) → (x, −y). So (5, −2) → (5, −(−2)) = (5, 2)."),
]
for i, (q, m, ans, exp) in enumerate(mcq_ans):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws5, r, 1, q, bg, bold=True, align="center")
    cell(ws5, r, 2, m, bg, align="center")
    cell(ws5, r, 3, ans, bg, bold=True, color="C62828")
    cell(ws5, r, 4, exp, bg)
    rh(ws5, r, 28)
apply_border(ws5, start_a, 1, r, 4)

r += 2
hdr(ws5, r, 1, "SECTION B — SHORT ANSWER (8 Marks)", GREEN, size=12, colspan=4); rh(ws5, r, 28)
r += 1
cell(ws5, r, 1, "Q#", GREEN, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 2, "Marks", GREEN, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 3, "Answer", GREEN, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 4, "Working / Notes", GREEN, bold=True, align="center", color="FFFFFF")
rh(ws5, r, 22)
start_b = r
short_ans = [
    ("Q6", "1M", "20 + 6 + 0.4 + 0.01 + 0.003", "26.413 = 2 tens + 6 ones + 4 tenths + 1 hundredth + 3 thousandths"),
    ("Q7", "1M", "4.072", "4 ones + 0 tenths + 7 hundredths + 2 thousandths = 4.072"),
    ("Q8", "2M", "(a) 0.506 < 0.56     (b) 7.40 = 7.4", "0.506 vs 0.560: at hundredths 0 < 6 → <. 7.40 = 7.4 (trailing zero) → ="),
    ("Q9", "2M", "(a) 36/48 ÷ 12 = 3/4     (b) 45/60 ÷ 15 = 3/4", "HCF(36,48)=12 → 3/4. HCF(45,60)=15 → 3/4"),
    ("Q10", "2M", "(a) 2/5 = 8/20     (b) 3/4 = 12/16", "2/5: ×4 top and bottom → 8/20. 3/4: ×4 top → 12, denominator = 12÷3×4=16"),
]
for i, (q, m, ans, notes) in enumerate(short_ans):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws5, r, 1, q, bg, bold=True, align="center")
    cell(ws5, r, 2, m, bg, align="center")
    cell(ws5, r, 3, ans, bg, bold=True, color="C62828")
    cell(ws5, r, 4, notes, bg)
    rh(ws5, r, 32)
apply_border(ws5, start_b, 1, r, 4)

r += 2
hdr(ws5, r, 1, "SECTION C — EVALUATE (9 Marks)", ORANGE, size=12, colspan=4); rh(ws5, r, 28)
r += 1
cell(ws5, r, 1, "Q#", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 2, "Marks", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 3, "Answer", ORANGE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 4, "Working", ORANGE, bold=True, align="center", color="FFFFFF")
rh(ws5, r, 22)
start_c = r
eval_ans = [
    ("Q11", "2M",
     "3.041 < 3.14 < 3.4 = 3.40",
     "Line up: 3.041, 3.140, 3.400, 3.400. At tenths: 0 < 1 < 4. So order is 3.041, 3.14, 3.4 (3.40 = 3.4 same value)"),
    ("Q12", "2M",
     "HCF = 12. 36÷12=3, 48÷12=4. Simplest form = 3/4",
     "Factors of 36: 1,2,3,4,6,9,12,18,36. Factors of 48: 1,2,3,4,6,8,12,16,24,48. HCF = 12"),
    ("Q13", "2M",
     "A(3,4)→Q1; B(−2,5)→Q2; C(−3,−1)→Q3; D(0,−4)→on y-axis",
     "Q1:(+,+), Q2:(−,+), Q3:(−,−). D is at x=0 so on the y-axis, not in any quadrant."),
    ("Q14", "3M",
     "(4,−3)→(−4,−3)→(4,3)→(−4,3)\n(−2,6)→(−2,−6)→(2,6)→(2,−6)\n(5,5)→(5,−5)→(−5,5)→(−5,−5)",
     "x-axis: change y sign. y-axis: change x sign. Origin: change both signs."),
]
for i, (q, m, ans, work) in enumerate(eval_ans):
    r += 1
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws5, r, 1, q, bg, bold=True, align="center")
    cell(ws5, r, 2, m, bg, align="center")
    cell(ws5, r, 3, ans, bg, bold=True, color="C62828")
    cell(ws5, r, 4, work, bg)
    rh(ws5, r, 50)
apply_border(ws5, start_c, 1, r, 4)

r += 2
hdr(ws5, r, 1, "SECTION D — APPLICATION (8 Marks)", PURPLE, size=12, colspan=4); rh(ws5, r, 28)
r += 1
cell(ws5, r, 1, "Q#", PURPLE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 2, "Marks", PURPLE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 3, "Answer", PURPLE, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 4, "Working", PURPLE, bold=True, align="center", color="FFFFFF")
rh(ws5, r, 22)
start_d = r
app_ans = [
    ("Q15", "2M",
     "(a) Tuesday (8.34 km)\n(b) 8.340 − 8.304 = 0.036 km",
     "8.304 vs 8.340: at hundredths 0 < 4, so 8.304 < 8.340. Diff = 0.036 km"),
    ("Q16", "2M",
     "(a) 3/8 cup\n(b) 5/8 cup",
     "Half of 3/4 = 3/4 ÷ 2 = 3/8. Remaining = 1 − 3/8 = 8/8 − 3/8 = 5/8"),
    ("Q17", "2M",
     "(a) A'(−2,3), B'(−5,3), C'(−5,1)\n(b) Quadrant II (Q2)",
     "Reflect across y-axis: (x,y)→(−x,y). A(2,3)→(−2,3); B(5,3)→(−5,3); C(5,1)→(−5,1). All in Q2 (x negative, y positive)."),
    ("Q18", "2M",
     "(a) 180 students\n(b) 60 students per club",
     "(a) 3/8 × 480 = 3×480÷8 = 1440÷8 = 180. (b) Remaining = 480−180 = 300. 300÷5 = 60."),
]
for i, (q, m, ans, work) in enumerate(app_ans):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    cell(ws5, r, 1, q, bg, bold=True, align="center")
    cell(ws5, r, 2, m, bg, align="center")
    cell(ws5, r, 3, ans, bg, bold=True, color="C62828")
    cell(ws5, r, 4, work, bg)
    rh(ws5, r, 50)
apply_border(ws5, start_d, 1, r, 4)

r += 2
hdr(ws5, r, 1, "MARKING SCHEME SUMMARY", TEAL, size=12, colspan=4); rh(ws5, r, 28)
r += 1
summary = [
    ("Section A — MCQ", "Q1–Q5", "5 × 1 Mark", "5 Marks"),
    ("Section B — Short Answer", "Q6–Q10", "2+2+1+1+2 Marks", "8 Marks"),
    ("Section C — Evaluate", "Q11–Q14", "2+2+2+3 Marks", "9 Marks"),
    ("Section D — Application", "Q15–Q18", "2+2+2+2 Marks", "8 Marks"),
    ("TOTAL", "", "", "30 Marks"),
]
cell(ws5, r, 1, "Section", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 2, "Questions", TEAL, bold=True, align="center", color="FFFFFF")
ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=2)
cell(ws5, r, 3, "Breakdown", TEAL, bold=True, align="center", color="FFFFFF")
cell(ws5, r, 4, "Total", TEAL, bold=True, align="center", color="FFFFFF")
rh(ws5, r, 22)
start_s = r
for i, (sec, qs, breakdown, total) in enumerate(summary):
    r += 1
    is_total = (i == len(summary) - 1)
    bg = GREEN if is_total else (LIGHT_TEAL if i % 2 == 0 else WHITE)
    col = "FFFFFF" if is_total else "000000"
    cell(ws5, r, 1, sec, bg, bold=is_total, color=col)
    cell(ws5, r, 2, qs, bg, align="center", color=col)
    cell(ws5, r, 3, breakdown, bg, align="center", color=col)
    cell(ws5, r, 4, total, bg, bold=True, align="center", color=col)
    rh(ws5, r, 22)
apply_border(ws5, start_s, 1, r, 4)

wb.save("/Users/gchauhan/Downloads/Grade 5/Grade5_Math_Vol2_Practice_Worksheet.xlsx")
print("Grade5_Math_Vol2_Practice_Worksheet.xlsx saved.")
