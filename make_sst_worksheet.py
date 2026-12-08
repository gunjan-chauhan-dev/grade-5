from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL = "1F7A8C"; GREEN = "2E7D32"; ORANGE = "E65100"; PURPLE = "6A1B9A"
RED = "C62828"; BLUE = "1565C0"; DARK_GREEN = "1B5E20"
LIGHT_TEAL = "E0F4F8"; LIGHT_GREEN = "E8F5E9"; LIGHT_ORANGE = "FFF3E0"
LIGHT_PURPLE = "F3E5F5"; LIGHT_BLUE = "E3F2FD"; LIGHT_YELLOW = "FFFDE7"
LIGHT_RED = "FFEBEE"; WHITE = "FFFFFF"; ANSWER_BG = "F1F8E9"

def hdr(ws, row, col, text, bg, bold=True, size=12, colspan=None, color="FFFFFF"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+colspan-1)
    return c

def cell(ws, row, col, text="", bg=None, bold=False, align="left", size=10, colspan=None, color="000000"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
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

def spacer(ws, row, height=8):
    ws.row_dimensions[row].height = height

def ans_row(ws, row, height=35):
    cell(ws, row, 2, "", bg="FAFAFA", colspan=4)
    rh(ws, row, height)
    apply_border(ws, row, 2, row, 5)

wb = Workbook()

# ─── SHEET 1: Section A — MCQ ─────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "A - MCQ (5M)"
set_col_widths(ws1, [3, 6, 44, 20, 3])

r = 1
hdr(ws1, r, 2, "GRADE 5 — SOCIAL STUDIES VOL 2 — PRACTICE WORKSHEET", TEAL, size=14, colspan=3); rh(ws1, r, 30)
r += 1
hdr(ws1, r, 2, "SECTION A: Choose the Correct Answer                        [5 Marks — 1 mark each]", TEAL, size=12, colspan=3); rh(ws1, r, 28)
r += 1; spacer(ws1, r)

mcqs = [
    ("The study of weather is called:", ["(A) Geography", "(B) Meteorology", "(C) Climatology", "(D) Ecology"], "B"),
    ("Which zone of the Earth is called the 'Hot Zone'?", ["(A) Frigid Zone", "(B) Temperate Zone", "(C) Torrid Zone", "(D) Arctic Zone"], "C"),
    ("The Amazon Rainforest is located in:", ["(A) Africa", "(B) Asia", "(C) Australia", "(D) South America"], "D"),
    ("Which of the following is NOT a greenhouse gas?", ["(A) Carbon dioxide (CO₂)", "(B) Methane (CH₄)", "(C) Nitrogen (N₂)", "(D) Nitrous oxide (N₂O)"], "C"),
    ("The Prairies are the temperate grasslands of:", ["(A) South America", "(B) South Africa", "(C) North America", "(D) Australia"], "C"),
]

for i, (q, opts, ans) in enumerate(mcqs):
    r += 1
    cell(ws1, r, 2, f"Q{i+1}.", bg=LIGHT_TEAL, bold=True, size=11, align="center")
    cell(ws1, r, 3, q, bg=LIGHT_TEAL, bold=True, size=11, colspan=2)
    rh(ws1, r, 32)
    apply_border(ws1, r, 2, r, 4)
    for j, opt in enumerate(opts):
        r += 1
        bg = WHITE if j % 2 == 0 else "F9F9F9"
        cell(ws1, r, 2, "", bg=bg)
        cell(ws1, r, 3, opt, bg=bg, size=10, colspan=2)
        rh(ws1, r, 22)
        apply_border(ws1, r, 2, r, 4)
    r += 1
    cell(ws1, r, 2, "My Answer:", bg=LIGHT_YELLOW, bold=True, size=10)
    cell(ws1, r, 3, "__________", bg=LIGHT_YELLOW, size=10, colspan=2)
    rh(ws1, r, 22)
    apply_border(ws1, r, 2, r, 4)
    r += 1; spacer(ws1, r)

# ─── SHEET 2: Section B — Short + Assertion ───────────────────────────────────
ws2 = wb.create_sheet("B - Short+Assertion (10M)")
set_col_widths(ws2, [3, 6, 54, 3])

r = 1
hdr(ws2, r, 2, "SECTION B: Answer the Following + Assertion Reason         [10 Marks]", BLUE, size=12, colspan=2); rh(ws2, r, 28)
r += 1; spacer(ws2, r)
r += 1
hdr(ws2, r, 2, "PART B1 — Answer the Following (2 marks each)", BLUE, size=11, colspan=2); rh(ws2, r, 24)

short_qs = [
    ("Q1.", "What is the difference between weather and climate? Give one example of each.  [2M]"),
    ("Q2.", "Name and explain any TWO factors that affect the climate of a place.  [2M]"),
    ("Q3.", "Explain three causes of climate change. How do greenhouse gases contribute to global warming?  [2M]"),
    ("Q4.", "Name the FOUR seasons of India. For each season, write the months it occurs and ONE key feature.  [2M]"),
    ("Q5.", "What is the Southwest Monsoon? Name its two branches and state the area where each branch gives the most rainfall.  [2M]"),
    ("Q6.", "Name ALL seven land-neighbouring countries of India and the direction from which each lies. Also name India's two island neighbours.  [2M]"),
]
for num, q in short_qs:
    r += 1
    cell(ws2, r, 2, num, bg=LIGHT_BLUE, bold=True, size=11, align="center")
    cell(ws2, r, 3, q, bg=LIGHT_BLUE, bold=True, size=11)
    rh(ws2, r, 36)
    apply_border(ws2, r, 2, r, 3)
    for _ in range(4):
        r += 1
        cell(ws2, r, 2, "", bg=WHITE)
        cell(ws2, r, 3, "", bg=WHITE)
        rh(ws2, r, 28)
        apply_border(ws2, r, 2, r, 3)
    r += 1; spacer(ws2, r)

r += 1
hdr(ws2, r, 2, "PART B2 — Assertion & Reason (2 marks each)", PURPLE, size=11, colspan=2); rh(ws2, r, 28)
r += 1
cell(ws2, r, 2, "Instructions:", bg=LIGHT_PURPLE, bold=True, size=10)
cell(ws2, r, 3, "Read each Assertion (A) and Reason (R). Select the correct option:\n(a) Both A and R are true, and R is the correct explanation of A.\n(b) Both A and R are true, but R is NOT the correct explanation of A.\n(c) A is true but R is false.   (d) A is false but R is true.", bg=LIGHT_PURPLE, size=10)
rh(ws2, r, 72)
apply_border(ws2, r, 2, r, 3)
r += 1; spacer(ws2, r)

ar_qs = [
    ("Q7.", "Assertion (A): Places near the Equator have hotter climates than places near the Poles.\nReason (R): Places near the Equator receive direct sunlight, while places near the Poles receive very slanting rays.  [2M]"),
    ("Q8.", "Assertion (A): Deforestation contributes to climate change.\nReason (R): Trees absorb carbon dioxide from the atmosphere. When forests are cut down, CO₂ levels in the air increase.  [2M]"),
]
for num, q in ar_qs:
    r += 1
    cell(ws2, r, 2, num, bg=LIGHT_PURPLE, bold=True, size=11, align="center")
    cell(ws2, r, 3, q, bg=LIGHT_PURPLE, bold=True, size=11)
    rh(ws2, r, 72)
    apply_border(ws2, r, 2, r, 3)
    r += 1
    cell(ws2, r, 2, "My Answer:", bg=LIGHT_YELLOW, bold=True, size=10)
    cell(ws2, r, 3, "(a)  /  (b)  /  (c)  /  (d)  — Circle the correct option:", bg=LIGHT_YELLOW, size=10)
    rh(ws2, r, 28)
    apply_border(ws2, r, 2, r, 3)
    r += 1; spacer(ws2, r)

# ─── SHEET 3: Section C — Map Work ────────────────────────────────────────────
ws3 = wb.create_sheet("C - Map Work (5M)")
set_col_widths(ws3, [3, 6, 54, 3])

r = 1
hdr(ws3, r, 2, "SECTION C: Map Work                                         [5 Marks]", GREEN, size=12, colspan=2); rh(ws3, r, 28)
r += 1
cell(ws3, r, 2, "Instructions:", bg=LIGHT_GREEN, bold=True, size=10)
cell(ws3, r, 3, "Answer the map work questions below. Use a world map or outline map to draw/label as instructed.", bg=LIGHT_GREEN, size=10)
rh(ws3, r, 36)
apply_border(ws3, r, 2, r, 3)
r += 1; spacer(ws3, r)

map_qs = [
    ("Q1.", "On an outline map of the world, mark and label the following lines of latitude:\n   (a) Equator   (b) Tropic of Cancer   (c) Tropic of Capricorn   (d) Arctic Circle   (e) Antarctic Circle  [1M]"),
    ("Q2.", "Shade and label the THREE temperature zones (Torrid, Temperate, Frigid) on a world map. Use different colours for each zone.  [1M]"),
    ("Q3.", "Name TWO countries that lie in each temperature zone:\n   (a) Torrid Zone: ___________________ and ___________________\n   (b) Temperate Zone: ___________________ and ___________________\n   (c) Frigid Zone: ___________________ and ___________________  [1M]"),
    ("Q4.", "On a world map, mark the location of ANY THREE of these temperate grasslands:\n   Pampas, Prairies, Velds, Steppes, Downs  [1M]"),
    ("Q5.", "India is located in which temperature zone? Name the two lines of latitude that form the boundaries of this zone.  [1M]"),
]
for num, q in map_qs:
    r += 1
    cell(ws3, r, 2, num, bg=LIGHT_GREEN, bold=True, size=11, align="center")
    cell(ws3, r, 3, q, bg=LIGHT_GREEN, bold=True, size=11)
    rh(ws3, r, 72)
    apply_border(ws3, r, 2, r, 3)
    for _ in range(3):
        r += 1
        cell(ws3, r, 2, "")
        cell(ws3, r, 3, "")
        rh(ws3, r, 28)
        apply_border(ws3, r, 2, r, 3)
    r += 1; spacer(ws3, r)

# ─── SHEET 4: Section D — Diagrams ────────────────────────────────────────────
ws4 = wb.create_sheet("D - Diagrams (6M)")
set_col_widths(ws4, [3, 6, 54, 3])

r = 1
hdr(ws4, r, 2, "SECTION D: Diagrams — Labelling & Colouring                [6 Marks]", ORANGE, size=12, colspan=2); rh(ws4, r, 28)
r += 1; spacer(ws4, r)

r += 1
hdr(ws4, r, 2, "Q1.", ORANGE, size=11, colspan=2)
rh(ws4, r, 24)
r += 1
cell(ws4, r, 2, "", bg=LIGHT_ORANGE, bold=True)
cell(ws4, r, 3, "Draw and label the THREE Major Temperature Zones on a diagram of the Earth. Show the Equator, Tropic of Cancer, Tropic of Capricorn, Arctic Circle and Antarctic Circle. Use different colours to shade each zone.  [3M]", bg=LIGHT_ORANGE, bold=True, size=11)
rh(ws4, r, 60)
apply_border(ws4, r, 2, r, 3)

r += 1
cell(ws4, r, 2, "DRAWING SPACE — Temperature Zones Diagram:", bg="FFF8E1", bold=True, size=10, colspan=2)
rh(ws4, r, 20)
for _ in range(10):
    r += 1
    cell(ws4, r, 2, "", bg="FFFEF7", colspan=2)
    rh(ws4, r, 24)
    apply_border(ws4, r, 2, r, 3)

r += 1
cell(ws4, r, 2, "Label these in your diagram:", bg=LIGHT_YELLOW, bold=True, size=10)
cell(ws4, r, 3, "[ ] Equator   [ ] Tropic of Cancer   [ ] Tropic of Capricorn   [ ] Arctic Circle   [ ] Antarctic Circle   [ ] North Pole   [ ] South Pole   [ ] Torrid Zone   [ ] Temperate Zone   [ ] Frigid Zone", bg=LIGHT_YELLOW, size=10)
rh(ws4, r, 44)
apply_border(ws4, r, 2, r, 3)

r += 1; spacer(ws4, r)

r += 1
hdr(ws4, r, 2, "Q2.", ORANGE, size=11, colspan=2)
rh(ws4, r, 24)
r += 1
cell(ws4, r, 2, "", bg=LIGHT_ORANGE, bold=True)
cell(ws4, r, 3, "Draw and label the FOUR Layers of an Equatorial Rainforest. Write the name of each layer and ONE type of animal or plant found in that layer.  [3M]", bg=LIGHT_ORANGE, bold=True, size=11)
rh(ws4, r, 52)
apply_border(ws4, r, 2, r, 3)

r += 1
cell(ws4, r, 2, "DRAWING SPACE — Rainforest Layers Diagram:", bg="F1F8E9", bold=True, size=10, colspan=2)
rh(ws4, r, 20)
layers_hint = [
    "Layer 1 (TOP): _________________________  Animal/Plant: _________________________",
    "Layer 2:        _________________________  Animal/Plant: _________________________",
    "Layer 3:        _________________________  Animal/Plant: _________________________",
    "Layer 4 (BOTTOM): _____________________  Animal/Plant: _________________________",
]
for i, hint in enumerate(layers_hint):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws4, r, 2, "", bg=bg)
    cell(ws4, r, 3, hint, bg=bg, size=10)
    rh(ws4, r, 36)
    apply_border(ws4, r, 2, r, 3)

for _ in range(6):
    r += 1
    cell(ws4, r, 2, "", bg="FAFFFE", colspan=2)
    rh(ws4, r, 24)
    apply_border(ws4, r, 2, r, 3)

# ─── SHEET 5: Section E — Case Study ──────────────────────────────────────────
ws5 = wb.create_sheet("E - Case Study (4M)")
set_col_widths(ws5, [3, 6, 54, 3])

r = 1
hdr(ws5, r, 2, "SECTION E: Case Study                                       [4 Marks]", RED, size=12, colspan=2); rh(ws5, r, 28)
r += 1; spacer(ws5, r)

r += 1
hdr(ws5, r, 2, "READ THE FOLLOWING PASSAGE CAREFULLY:", RED, size=11, colspan=2); rh(ws5, r, 24)

passage = """Kharghar, located in Navi Mumbai, Maharashtra, is a rapidly developing residential area known for its educational institutions, housing societies, parks, Central Park and surrounding hill ranges. As more people settle here, the demand for roads, houses, transport and other facilities continues to increase. Development provides people with better opportunities, but it also brings environmental challenges that require careful attention.

Recently, residents of Kharghar have raised concerns about air pollution caused by construction activities, dust, increasing traffic and ongoing infrastructure projects. Reports highlighted concerns about deteriorating air quality in Navi Mumbai, with construction and tunnelling work in the Kharghar area identified among the contributing factors. Dust in the air can make breathing uncomfortable and affect the health of people, especially children and senior citizens.

Waste management is another important concern. Sometimes, garbage and construction debris are dumped in open spaces, creating unpleasant surroundings and attracting insects. Such practices can pollute the soil, produce foul smells and make public places unhygienic.

However, every resident can contribute to improving the situation. Families can separate wet and dry waste, avoid single-use plastic, carry reusable bags and ensure that garbage is placed in designated bins. Housing societies can organise cleanliness drives, plant native trees and spread awareness about responsible waste disposal.

The situation in Kharghar reminds us that protecting the Earth begins at home, but creating a sustainable community requires everyone's participation."""

r += 1
cell(ws5, r, 2, passage, bg=LIGHT_YELLOW, size=10, colspan=2)
rh(ws5, r, 240)
apply_border(ws5, r, 2, r, 3)

r += 1; spacer(ws5, r)
r += 1
hdr(ws5, r, 2, "QUESTIONS BASED ON THE PASSAGE:", RED, size=11, colspan=2); rh(ws5, r, 24)

case_qs = [
    ("Q1.", "Identify any TWO environmental challenges faced by Kharghar as mentioned in the passage.  [1M]"),
    ("Q2.", "Explain TWO ways in which improper waste disposal can affect people and the environment.  [1M]"),
    ("Q3.", "Suggest THREE practical steps that students and their families can take to make Kharghar cleaner and greener.  [1M]"),
    ("Q4.", "\"Development should not come at the cost of nature.\" Do you agree? Give ONE reason to support your answer and suggest ONE step that local authorities can take to make Kharghar more sustainable.  [1M]"),
]
for num, q in case_qs:
    r += 1
    cell(ws5, r, 2, num, bg=LIGHT_RED, bold=True, size=11, align="center")
    cell(ws5, r, 3, q, bg=LIGHT_RED, bold=True, size=11)
    rh(ws5, r, 48)
    apply_border(ws5, r, 2, r, 3)
    for _ in range(4):
        r += 1
        cell(ws5, r, 2, "")
        cell(ws5, r, 3, "")
        rh(ws5, r, 28)
        apply_border(ws5, r, 2, r, 3)
    r += 1; spacer(ws5, r)

# ─── SHEET 6: Answer Key ──────────────────────────────────────────────────────
ws6 = wb.create_sheet("Answer Key")
set_col_widths(ws6, [3, 8, 50, 3])

r = 1
hdr(ws6, r, 2, "ANSWER KEY — SOCIAL STUDIES VOL 2 PRACTICE WORKSHEET", DARK_GREEN, size=14, colspan=2); rh(ws6, r, 30)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION A — MCQ ANSWERS", GREEN, size=12, colspan=2); rh(ws6, r, 24)
r += 1
hdr(ws6, r, 2, "Q. No.", "2E7D32", size=10); hdr(ws6, r, 3, "Correct Answer", "2E7D32", size=10); rh(ws6, r, 20)
mcq_answers = [
    ("Q1", "B — Meteorology"),
    ("Q2", "C — Torrid Zone"),
    ("Q3", "D — South America"),
    ("Q4", "C — Nitrogen (N₂) — it is NOT a greenhouse gas"),
    ("Q5", "C — North America"),
]
for i, (q, ans) in enumerate(mcq_answers):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws6, r, 2, q, bg=bg, bold=True, size=10, align="center")
    cell(ws6, r, 3, ans, bg=bg, size=10, color="1B5E20", bold=True)
    rh(ws6, r, 28)
apply_border(ws6, r-4, 2, r, 3)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION B — SHORT ANSWER GUIDANCE", BLUE, size=12, colspan=2); rh(ws6, r, 24)

b_answers = [
    ("Q1 — Weather vs Climate",
     "Weather: The condition of the atmosphere at a particular place over a SHORT period of time. Example: It is rainy today in Mumbai.\n\nClimate: The AVERAGE weather condition of a place over a LONG period of time (20–30 years). Example: Mumbai has a hot and wet climate."),
    ("Q2 — Factors affecting climate",
     "Any TWO of:\n1. Latitude — Places near the Equator are hotter (direct sunlight). Places near the Poles are colder (slanting rays).\n2. Altitude — Higher places are cooler (temperature decreases with height). Example: Shimla is cooler than Delhi.\n3. Distance from Sea — Coastal places have moderate climate; inland places have extreme climate. Example: Mumbai vs Delhi.\n4. Winds — Winds from the sea bring moisture and cause rainfall.\n5. Humidity — Amount of moisture in air; coastal areas are more humid."),
    ("Q3 — Causes of climate change",
     "Three causes:\n1. Burning fossil fuels (coal, oil, gas) → releases CO₂ → traps heat (greenhouse effect).\n2. Deforestation → fewer trees to absorb CO₂ → CO₂ levels rise.\n3. Agriculture → livestock produce methane (CH₄) → greenhouse gas.\n\nGreenhouse gases (CO₂, CH₄, N₂O) act like a blanket around Earth, trapping the Sun's heat and causing global warming."),
    ("Q4 — Four seasons of India",
     "1. Hot Weather Season (Mar–May): Very hot and dry; hot winds called 'loo'.\n2. Southwest Monsoon/Rainy Season (Jun–Sep): Heavy rainfall; most of India's annual rain; important for agriculture.\n3. Retreating Monsoon (Oct–Nov): Monsoon withdraws; rainfall decreases; cyclones on east coast.\n4. Cool/Winter Season (Dec–Feb): Cold and dry; snowfall in Himalayas; clear skies."),
    ("Q5 — Southwest Monsoon branches",
     "Southwest Monsoon: Seasonal winds that blow from the Arabian Sea and Bay of Bengal into India bringing heavy rainfall (June–September).\n\nTwo branches:\n1. Arabian Sea Branch — hits the Western Ghats → heaviest rainfall on the western coast (Mumbai, Goa, Kerala).\n2. Bay of Bengal Branch — hits northeastern India (Mawsynram = world's wettest place); moves westward across the Gangetic plains."),
    ("Q6 — India's neighbours",
     "7 LAND neighbours:\n1. Pakistan (northwest)\n2. Afghanistan (northwest)\n3. China (north/northeast)\n4. Nepal (north)\n5. Bhutan (northeast)\n6. Bangladesh (east)\n7. Myanmar (east)\n\n2 ISLAND neighbours:\n1. Sri Lanka (south) — separated by Palk Strait\n2. Maldives (southwest) — in the Indian Ocean"),
]
for title, ans in b_answers:
    r += 1
    cell(ws6, r, 2, title, bg=LIGHT_BLUE, bold=True, size=11, colspan=2)
    rh(ws6, r, 24)
    apply_border(ws6, r, 2, r, 3)
    r += 1
    cell(ws6, r, 2, "", bg=ANSWER_BG)
    cell(ws6, r, 3, ans, bg=ANSWER_BG, size=10)
    rh(ws6, r, 100)
    apply_border(ws6, r, 2, r, 3)
    r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION B — ASSERTION & REASON ANSWERS", PURPLE, size=12, colspan=2); rh(ws6, r, 24)
ar_answers = [
    ("Q7 — Assertion & Reason", "(a) — CORRECT. Both A and R are true, and R correctly explains A.\nPlaces near the Equator receive direct sunlight and are therefore hotter. This is the correct reason."),
    ("Q8 — Assertion & Reason", "(a) — CORRECT. Both A and R are true, and R correctly explains A.\nTrees do absorb CO₂; cutting them down raises CO₂ levels, contributing to climate change."),
]
for title, ans in ar_answers:
    r += 1
    cell(ws6, r, 2, title, bg=LIGHT_PURPLE, bold=True, size=11, colspan=2)
    rh(ws6, r, 24)
    apply_border(ws6, r, 2, r, 3)
    r += 1
    cell(ws6, r, 2, "", bg=ANSWER_BG)
    cell(ws6, r, 3, ans, bg=ANSWER_BG, size=10)
    rh(ws6, r, 56)
    apply_border(ws6, r, 2, r, 3)
    r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION C — MAP WORK ANSWERS", GREEN, size=12, colspan=2); rh(ws6, r, 24)
c_answers = [
    ("Q1 — Lines of latitude", "Equator: 0°; Tropic of Cancer: 23.5°N; Tropic of Capricorn: 23.5°S; Arctic Circle: 66.5°N; Antarctic Circle: 66.5°S"),
    ("Q2 — Temperature zones shading", "Torrid Zone (between Tropic of Cancer and Tropic of Capricorn) — shade RED/ORANGE\nTemperate Zone (between Tropics and Polar Circles) — shade GREEN\nFrigid Zone (beyond Polar Circles to Poles) — shade BLUE"),
    ("Q3 — Countries by zone", "Torrid Zone: India, Brazil, Kenya, Indonesia\nTemperate Zone: USA, UK, Japan, Australia (south)\nFrigid Zone: Greenland, Antarctica, northern Canada"),
    ("Q4 — Grassland locations", "Pampas: South America (Argentina); Prairies: North America (USA/Canada); Velds: South Africa; Steppes: Russia/Central Asia; Downs: Australia"),
    ("Q5 — India's zone", "India is in the TORRID ZONE (Hot Zone). It lies between the Tropic of Cancer (23.5°N) in the north and the Tropic of Capricorn (23.5°S) in the south — although only part of India lies between these two, the whole country is considered part of the Torrid Zone."),
]
for title, ans in c_answers:
    r += 1
    cell(ws6, r, 2, title, bg=LIGHT_GREEN, bold=True, size=10, colspan=2)
    rh(ws6, r, 22)
    apply_border(ws6, r, 2, r, 3)
    r += 1
    cell(ws6, r, 2, "", bg=ANSWER_BG)
    cell(ws6, r, 3, ans, bg=ANSWER_BG, size=10)
    rh(ws6, r, 56)
    apply_border(ws6, r, 2, r, 3)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION D — DIAGRAM ANSWERS", ORANGE, size=12, colspan=2); rh(ws6, r, 24)
d_answers = [
    ("Q1 — Temperature Zones (labels)", "Equator (0°) → Tropic of Cancer (23.5°N) → Arctic Circle (66.5°N) → North Pole (90°N) going upward\nTorrid Zone: between Tropic of Cancer and Tropic of Capricorn\nTemperate Zones: between Tropics and Polar Circles\nFrigid Zones: beyond Polar Circles to the Poles"),
    ("Q2 — Rainforest Layers", "Layer 1 (TOP): Emergent Layer — Eagles, bats, butterflies\nLayer 2: Canopy — Monkeys, birds, leopards, frogs\nLayer 3: Understory — Insects, tree frogs, small reptiles\nLayer 4 (BOTTOM): Forest Floor — Jaguars, gorillas, insects, fungi"),
]
for title, ans in d_answers:
    r += 1
    cell(ws6, r, 2, title, bg=LIGHT_ORANGE, bold=True, size=10, colspan=2)
    rh(ws6, r, 22)
    apply_border(ws6, r, 2, r, 3)
    r += 1
    cell(ws6, r, 2, "", bg=ANSWER_BG)
    cell(ws6, r, 3, ans, bg=ANSWER_BG, size=10)
    rh(ws6, r, 72)
    apply_border(ws6, r, 2, r, 3)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SECTION E — CASE STUDY ANSWERS", RED, size=12, colspan=2); rh(ws6, r, 24)
e_answers = [
    ("Q1 — Two environmental challenges", "1. Air pollution — caused by construction activities, dust and increasing traffic.\n2. Improper waste disposal — garbage and construction debris dumped in open spaces."),
    ("Q2 — Effects of improper waste disposal", "1. Improper waste disposal pollutes the soil and produces foul smells.\n2. It attracts insects and can spread diseases, affecting the health of residents."),
    ("Q3 — Three practical steps", "1. Separate wet and dry waste at home.\n2. Avoid single-use plastic and carry reusable bags.\n3. Participate in cleanliness drives and plant trees in the neighbourhood."),
    ("Q4 — Development vs Nature", "Yes, development should not come at the cost of nature, because:\n- Pollution harms human health, especially children and senior citizens.\n- Destruction of green spaces damages natural habitats and reduces biodiversity.\n\nMeasure: Local authorities should monitor construction sites for dust control and ensure regular waste collection and proper disposal."),
]
for title, ans in e_answers:
    r += 1
    cell(ws6, r, 2, title, bg=LIGHT_RED, bold=True, size=10, colspan=2)
    rh(ws6, r, 22)
    apply_border(ws6, r, 2, r, 3)
    r += 1
    cell(ws6, r, 2, "", bg=ANSWER_BG)
    cell(ws6, r, 3, ans, bg=ANSWER_BG, size=10)
    rh(ws6, r, 72)
    apply_border(ws6, r, 2, r, 3)

out_path = "/Users/gchauhan/Downloads/Grade 5/Grade5_SST_Vol2_Practice_Worksheet.xlsx"
wb.save(out_path)
print(f"Saved: {out_path}")
