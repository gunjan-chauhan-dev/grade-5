from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ── colour palette ────────────────────────────────────────────────────────────
TEAL      = "1F7A8C"
GREEN     = "2E7D32"
ORANGE    = "E65100"
PURPLE    = "6A1B9A"
RED       = "C62828"
LIGHT_TEAL   = "E0F4F8"
LIGHT_GREEN  = "E8F5E9"
LIGHT_ORANGE = "FFF3E0"
LIGHT_PURPLE = "F3E5F5"
LIGHT_RED    = "FFEBEE"
YELLOW_BG    = "FFFDE7"
WHITE        = "FFFFFF"
GREY_BG      = "F5F5F5"

def hdr(ws, row, col, text, bg, bold=True, size=12, colspan=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col+colspan-1)
    return c

def cell(ws, row, col, text="", bg=None, bold=False, align="left",
         size=11, color="000000", wrap=True, colspan=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col+colspan-1)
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

def rh(ws, row, h):
    ws.row_dimensions[row].height = h

def section_hdr(ws, row, col, label, marks, bg, colspan=8):
    merged = f"{get_column_letter(col)}{row}:{get_column_letter(col+colspan-1)}{row}"
    ws.merge_cells(merged)
    c = ws.cell(row=row, column=col,
                value=f"  {label}  [{marks} marks]")
    c.font = Font(bold=True, size=12, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws, row, 22)

def q_row(ws, row, num, text, bg=None, height=30):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=2, value=f"Q{num}. {text}")
    c.font = Font(bold=True, size=11)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, height)

def opt_row(ws, row, options, bg=None):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=2,
                value="  ".join(f"({chr(96+i+1)}) {o}" for i, o in enumerate(options)))
    c.font = Font(size=10, color="333333")
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, 20)

def ans_row(ws, row, height=35):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=2, value="Answer: _______________________"
                "_________________________________________________")
    c.font = Font(size=10, color="AAAAAA", italic=True)
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws, row, height)

def long_ans_row(ws, row, lines=3):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row+lines-1, end_column=9)
    c = ws.cell(row=row, column=2, value="Answer:")
    c.font = Font(size=10, color="AAAAAA", italic=True)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for r in range(row, row+lines):
        rh(ws, r, 22)
    return row + lines

def spacer(ws, row, height=8):
    rh(ws, row, height)
    return row + 1


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 — Section A: MCQ (10 marks)
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "A - MCQ (10M)"
set_col_widths(ws1, [3, 6, 14, 14, 14, 14, 14, 14, 14, 3])

# Title
ws1.merge_cells("B1:I1")
c = ws1.cell(row=1, column=2,
             value="Empyrean School  |  Grade 5  |  SCIENCE  |  Volume Assessment 2 Revision")
c.font = Font(bold=True, size=14, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=TEAL)
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws1, 1, 40)

ws1.merge_cells("B2:I2")
c = ws1.cell(row=2, column=2,
             value="Topics: Electrical Circuits  |  Human Reproduction  |  Circulatory System & Heart")
c.font = Font(italic=True, size=10, color="555555")
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws1, 2, 18)

row = 4
section_hdr(ws1, row, 2, "SECTION A — Tick the Correct Option", "10", TEAL); row += 1

# ── ELECTRICAL CIRCUIT questions 1-4 ─────────────────────────────────────────
ws1.merge_cells(f"B{row}:I{row}")
c = ws1.cell(row=row, column=2, value="  PHYSICS: Electrical Circuits")
c.font = Font(bold=True, size=10, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=ORANGE)
c.alignment = Alignment(horizontal="left", vertical="center")
rh(ws1, row, 18); row += 1

mcqs = [
    # (question, [options], correct_letter)
    ("The SI unit of electric current is:",
     ["Volt", "Ohm", "Ampere", "Watt"], "c"),
    ("In a series circuit, if one bulb fuses:",
     ["All bulbs go off", "Other bulbs stay on", "Current increases", "Voltage doubles"], "a"),
    ("Which statement about a parallel circuit is CORRECT?",
     ["Same current flows through all", "If one bulb fails all go off",
      "Each component has its own path to the battery", "Components are in a single loop"], "c"),
    ("A device that measures voltage in a circuit is:",
     ["Ammeter", "Voltmeter", "Galvanometer", "Ohmmeter"], "b"),
]

colors_cycle = [LIGHT_TEAL, WHITE, LIGHT_TEAL, WHITE]
for i, (q, opts, _) in enumerate(mcqs):
    bg = colors_cycle[i % 2]
    q_row(ws1, row, i+1, q, bg=bg); row += 1
    opt_row(ws1, row, opts, bg=bg); row += 1
    ans_row(ws1, row); row += 1
    row = spacer(ws1, row, 5)

# ── HUMAN REPRODUCTION questions 5-7 ─────────────────────────────────────────
ws1.merge_cells(f"B{row}:I{row}")
c = ws1.cell(row=row, column=2, value="  BIOLOGY: Human Reproduction")
c.font = Font(bold=True, size=10, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=GREEN)
c.alignment = Alignment(horizontal="left", vertical="center")
rh(ws1, row, 18); row += 1

repro_mcqs = [
    ("Asexual reproduction involves:",
     ["Two parents", "Fusion of sex cells", "Only one parent", "Fertilisation"], "c"),
    ("Puberty in girls generally starts between:",
     ["5–8 years", "8–13 years", "14–17 years", "10–15 years"], "b"),
    ("The hormone released by the testes during puberty is:",
     ["Oestrogen", "Insulin", "Testosterone", "Adrenaline"], "c"),
]

for i, (q, opts, _) in enumerate(repro_mcqs):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    q_row(ws1, row, i+5, q, bg=bg); row += 1
    opt_row(ws1, row, opts, bg=bg); row += 1
    ans_row(ws1, row); row += 1
    row = spacer(ws1, row, 5)

# ── CIRCULATORY SYSTEM questions 8-10 ────────────────────────────────────────
ws1.merge_cells(f"B{row}:I{row}")
c = ws1.cell(row=row, column=2, value="  BIOLOGY: Circulatory System & Heart")
c.font = Font(bold=True, size=10, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=RED)
c.alignment = Alignment(horizontal="left", vertical="center")
rh(ws1, row, 18); row += 1

circ_mcqs = [
    ("The upper chambers of the human heart are called:",
     ["Ventricles", "Auricles (Atria)", "Valves", "Arteries"], "b"),
    ("Which blood vessel carries blood AWAY from the heart?",
     ["Vein", "Capillary", "Artery", "Plasma vessel"], "c"),
    ("The smallest blood vessels where exchange of substances takes place are:",
     ["Arteries", "Veins", "Arterioles", "Capillaries"], "d"),
]

for i, (q, opts, _) in enumerate(circ_mcqs):
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    q_row(ws1, row, i+8, q, bg=bg); row += 1
    opt_row(ws1, row, opts, bg=bg); row += 1
    ans_row(ws1, row); row += 1
    row = spacer(ws1, row, 5)

apply_border(ws1, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 — Section B: Short Answer / Fill in the Blanks (4 marks)
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("B - Short Answer (4M)")
set_col_widths(ws2, [3, 6, 50, 14, 14, 14, 14, 14, 14, 3])

ws2.merge_cells("B1:I1")
c = ws2.cell(row=1, column=2,
             value="Empyrean School  |  Grade 5  |  SCIENCE  |  Section B — Short Answer / Fill in the Blanks")
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=TEAL)
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws2, 1, 36)

row = 3
section_hdr(ws2, row, 2, "SECTION B — Fill in the Blanks / Short Answer", "4", GREEN, colspan=8)
row += 1

blanks = [
    ("An electric circuit that has a break or gap is called a/an ____________ circuit.", LIGHT_TEAL),
    ("The measurement unit of electrical resistance is ____________ (symbol: Ω).", WHITE),
    ("____________ reproduction involves only one parent and no fusion of sex cells.", LIGHT_GREEN),
    ("The time during which a baby develops inside the mother's womb is called the ____________ period.", WHITE),
    ("The upper two chambers of the heart are called ____________, and the lower two are called ____________.", LIGHT_RED),
    ("Blood vessels that carry blood towards the heart are called ____________.", WHITE),
    ("The largest artery in the human body is the ____________.", LIGHT_RED),
    ("In a ____________ circuit, components are connected in a single path; if one fails, all fail.", LIGHT_TEAL),
]

for i, (q, bg) in enumerate(blanks):
    ws2.merge_cells(start_row=row, start_column=2,
                    end_row=row, end_column=9)
    c = ws2.cell(row=row, column=2,
                 value=f"  {i+1}.  {q}")
    c.font = Font(size=11)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws2, row, 32)
    row += 1
    row = spacer(ws2, row, 6)

apply_border(ws2, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 — Section C: Application / Picture questions (6 marks)
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("C - Application (6M)")
set_col_widths(ws3, [3, 6, 50, 14, 14, 14, 14, 14, 14, 3])

ws3.merge_cells("B1:I1")
c = ws3.cell(row=1, column=2,
             value="Empyrean School  |  Grade 5  |  SCIENCE  |  Section C — Application / Picture Questions")
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=TEAL)
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws3, 1, 36)

row = 3
section_hdr(ws3, row, 2, "SECTION C — Application Based / Picture Questions", "6", PURPLE, colspan=8)
row += 1

app_qs = [
    {
        "topic": "PHYSICS: Electrical Circuits",
        "bg_hdr": ORANGE,
        "questions": [
            ("Riya connects two bulbs, a battery, and a switch in a circuit. When she turns the switch ON, "
             "both bulbs glow brightly. When she removes one bulb, the other keeps glowing. "
             "What type of circuit has Riya made — series or parallel? Give ONE reason for your answer.",
             4, LIGHT_ORANGE),
        ]
    },
    {
        "topic": "BIOLOGY: Human Reproduction",
        "bg_hdr": GREEN,
        "questions": [
            ("Country A has clean water, good hospitals and enough food. People live up to 78 years. "
             "Country B has fewer hospitals and less clean water. People live up to 55 years.\n"
             "(a) What term is used for the average number of years people live in a country?\n"
             "(b) Which country has the higher life expectancy?\n"
             "(c) Give ONE reason why Country A has a higher life expectancy.",
             5, LIGHT_GREEN),
        ]
    },
    {
        "topic": "BIOLOGY: Circulatory System",
        "bg_hdr": RED,
        "questions": [
            ("Arjun's resting pulse rate is 75 beats per minute. After running 200 m, it rises to 148 bpm.\n"
             "(a) Why did Arjun's pulse rate increase?\n"
             "(b) Which organ is responsible for pumping blood throughout the body?\n"
             "(c) Which blood component carries oxygen to the muscles?",
             4, LIGHT_RED),
        ]
    },
]

for section in app_qs:
    ws3.merge_cells(f"B{row}:I{row}")
    c = ws3.cell(row=row, column=2, value=f"  {section['topic']}")
    c.font = Font(bold=True, size=10, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=section["bg_hdr"])
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws3, row, 18); row += 1

    for q_text, lines, bg in section["questions"]:
        ws3.merge_cells(start_row=row, start_column=2,
                        end_row=row, end_column=9)
        c = ws3.cell(row=row, column=2, value=q_text)
        c.font = Font(size=11)
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        rh(ws3, row, 70); row += 1

        for _ in range(lines):
            ws3.merge_cells(start_row=row, start_column=2,
                            end_row=row, end_column=9)
            c = ws3.cell(row=row, column=2, value="")
            c.fill = PatternFill("solid", fgColor=YELLOW_BG)
            s = Side(style="thin", color="CCCCCC")
            c.border = Border(bottom=s)
            rh(ws3, row, 22); row += 1

        row = spacer(ws3, row, 10)

apply_border(ws3, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4 — Section D: Answer in Detail (10 marks)
# ═══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("D - Detail Answer (10M)")
set_col_widths(ws4, [3, 6, 50, 14, 14, 14, 14, 14, 14, 3])

ws4.merge_cells("B1:I1")
c = ws4.cell(row=1, column=2,
             value="Empyrean School  |  Grade 5  |  SCIENCE  |  Section D — Answer in Detail")
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=TEAL)
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws4, 1, 36)

row = 3
section_hdr(ws4, row, 2, "SECTION D — Answer in Detail / Experiment Based", "10", RED, colspan=8)
row += 1

detail_qs = [
    ("Explain the difference between a series circuit and a parallel circuit. "
     "Give ONE example of where each is used in real life.",
     7, LIGHT_TEAL),
    ("What is puberty? List ANY FOUR changes that occur during puberty that are COMMON to both boys and girls.",
     6, LIGHT_GREEN),
    ("Describe the journey of blood through the human heart. "
     "Name all FOUR chambers and explain what each one does.",
     7, LIGHT_RED),
    ("A fuse blows in Riya's home when too many appliances are switched on together.\n"
     "(a) What is the function of a fuse?\n"
     "(b) Why did it blow?\n"
     "(c) What might happen if there were no fuse in the circuit?",
     6, LIGHT_ORANGE),
    ("Compare asexual reproduction and sexual reproduction. "
     "Give TWO differences and ONE example of each.",
     6, LIGHT_PURPLE),
]

for i, (q_text, lines, bg) in enumerate(detail_qs):
    ws4.merge_cells(start_row=row, start_column=2,
                    end_row=row, end_column=9)
    c = ws4.cell(row=row, column=2, value=f"Q{i+1}.  {q_text}")
    c.font = Font(bold=True, size=11)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws4, row, 60); row += 1

    for _ in range(lines):
        ws4.merge_cells(start_row=row, start_column=2,
                        end_row=row, end_column=9)
        c = ws4.cell(row=row, column=2, value="")
        c.fill = PatternFill("solid", fgColor=YELLOW_BG)
        s = Side(style="thin", color="CCCCCC")
        c.border = Border(bottom=s)
        rh(ws4, row, 22); row += 1

    row = spacer(ws4, row, 12)

apply_border(ws4, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5 — Answer Key
# ═══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Answer Key")
set_col_widths(ws5, [3, 8, 55, 25, 10, 10, 10, 10, 10, 3])

ws5.merge_cells("B1:I1")
c = ws5.cell(row=1, column=2,
             value="ANSWER KEY  |  Grade 5 Science  |  Volume 2 Revision Worksheet")
c.font = Font(bold=True, size=14, color="FFFFFF")
c.fill = PatternFill("solid", fgColor=TEAL)
c.alignment = Alignment(horizontal="center", vertical="center")
rh(ws5, 1, 40)

row = 3

def ak_hdr(ws, row, text, bg):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws, row, 20)
    return row + 1

def ak_row(ws, row, num, answer, bg=None):
    ws.merge_cells(start_row=row, start_column=2,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=2,
                value=f"  {num}.  {answer}")
    c.font = Font(size=10)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, 28)
    return row + 1

row = ak_hdr(ws5, row, "SECTION A — MCQ Answers", TEAL)
mcq_answers = [
    ("Q1", "c) Ampere"),
    ("Q2", "a) All bulbs go off"),
    ("Q3", "c) Each component has its own path to the battery"),
    ("Q4", "b) Voltmeter"),
    ("Q5", "c) Only one parent"),
    ("Q6", "b) 8–13 years"),
    ("Q7", "c) Testosterone"),
    ("Q8", "b) Auricles (Atria)"),
    ("Q9", "c) Artery"),
    ("Q10", "d) Capillaries"),
]
for q, a in mcq_answers:
    bg = LIGHT_TEAL if int(q[1:]) % 2 == 1 else WHITE
    row = ak_row(ws5, row, q, a, bg)

row += 1
row = ak_hdr(ws5, row, "SECTION B — Fill in the Blanks Answers", GREEN)
blank_answers = [
    (1, "open"),
    (2, "Ohm (Ω)"),
    (3, "Asexual"),
    (4, "gestation"),
    (5, "atria (auricles) / ventricles"),
    (6, "veins"),
    (7, "aorta"),
    (8, "series"),
]
for num, ans in blank_answers:
    bg = LIGHT_GREEN if num % 2 == 1 else WHITE
    row = ak_row(ws5, row, num, ans, bg)

row += 1
row = ak_hdr(ws5, row, "SECTION C — Application Questions (Key Points)", PURPLE)
app_answers = [
    ("C1", "Parallel circuit. Reason: When one bulb was removed, the other continued to glow — "
            "each bulb has its own independent path to the battery."),
    ("C2a", "Life expectancy"),
    ("C2b", "Country A (78 years)"),
    ("C2c", "Good hospitals / clean water / enough food (any one valid reason)"),
    ("C3a", "Muscles need more oxygen during exercise; heart beats faster to deliver it."),
    ("C3b", "Heart"),
    ("C3c", "Red blood cells (carry haemoglobin / oxygen)"),
]
for q, a in app_answers:
    bg = LIGHT_PURPLE if app_answers.index((q, a)) % 2 == 0 else WHITE
    row = ak_row(ws5, row, q, a, bg)

row += 1
row = ak_hdr(ws5, row, "SECTION D — Detail Answer Key Points", RED)
detail_answers = [
    ("D1 Series", "Components in one single loop. If one fails, all fail. Example: old-style Christmas lights."),
    ("D1 Parallel", "Components have separate paths. If one fails, others work. Example: household wiring."),
    ("D2 Puberty", "Stage when body changes from child to adult. Common changes: "
                   "increase in height/weight; growth of body hair; increased sweating; "
                   "emotional/mood changes; acne on skin."),
    ("D3 Heart journey",
     "Right atrium receives deoxygenated blood → Right ventricle pumps it to lungs → "
     "Left atrium receives oxygenated blood from lungs → Left ventricle pumps it to entire body via aorta."),
    ("D4 Fuse",
     "(a) Fuse protects the circuit by breaking it when current is too high. "
     "(b) Too many appliances → excess current melted the fuse wire. "
     "(c) Without a fuse, excess current could cause overheating, fire or damage to appliances."),
    ("D5 Reproduction",
     "Asexual: 1 parent, no fusion of sex cells. Example: potato / onion. "
     "Sexual: 2 parents, fusion of male & female sex cells. Example: humans / animals. "
     "Difference 1: number of parents. Difference 2: genetic variation (sexual) vs identical offspring (asexual)."),
]
for q, a in detail_answers:
    bg = LIGHT_RED if detail_answers.index((q, a)) % 2 == 0 else WHITE
    row = ak_row(ws5, row, q, a, bg)

apply_border(ws5, 1, 2, row-1, 9)

wb.save("/Users/gchauhan/Downloads/Grade 5/Grade5_Science_Vol2_Revision.xlsx")
print("Done: Grade5_Science_Vol2_Revision.xlsx")
