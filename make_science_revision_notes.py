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


def build_circuits(wb):
    ws = wb.create_sheet("Electrical Circuits")
    ws.freeze_panes = "A3"
    set_col_widths(ws, [28, 20, 20, 32, 32])

    r = 1
    hdr(ws, r, 1, "ELECTRICAL CIRCUITS — Grade 5 Science Vol 2 Revision", TEAL, size=14, colspan=5); rh(ws, r, 36); r+=1
    hdr(ws, r, 1, "Exam Date: 15 December 2026", BLUE, size=11, colspan=5); rh(ws, r, 24); r+=1

    # What is an Electric Circuit
    r+=1
    hdr(ws, r, 1, "What is an Electric Circuit?", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Definition:", bg=LIGHT_TEAL, bold=True); cell(ws, r, 2, "A closed path through which electric current flows. Current flows from the negative terminal to the positive terminal of a battery.", colspan=4); rh(ws, r, 30); r+=1
    cell(ws, r, 1, "Open Circuit:", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "Circuit is broken — current CANNOT flow. (Switch is OFF)", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Closed Circuit:", bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, "Circuit is complete — current CAN flow. (Switch is ON)", colspan=4); rh(ws, r, 24); r+=1
    apply_border(ws, r-4, 1, r-1, 5)

    # Components
    r+=1
    hdr(ws, r, 1, "Circuit Components", GREEN, size=12, colspan=5); rh(ws, r, 28); r+=1
    for col, h in enumerate(["Component", "Symbol / Description", "Function"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 22); r+=1
    components = [
        ("Cell / Battery", "One cell = one unit; battery = two or more cells joined", "Source of electrical energy"),
        ("Switch", "Open (—o o—) or Closed (—o—o—)", "Opens or closes the circuit"),
        ("Bulb / LED", "Circle with filament inside", "Converts electrical energy to light"),
        ("Ammeter", "Circle with letter A", "Measures electric current in amperes (A)"),
        ("Wires / Conductors", "Lines connecting components", "Carry electric current between components"),
        ("Resistor", "Zigzag line or rectangle", "Reduces/controls the flow of current"),
    ]
    for name, symbol, func in components:
        cell(ws, r, 1, name, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, symbol); cell(ws, r, 3, func); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(components)-1, 1, r-1, 3)

    # Types of circuits
    r+=1
    hdr(ws, r, 1, "Types of Circuits — Series vs Parallel", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    for col, h in enumerate(["Feature", "Series Circuit", "Parallel Circuit"], 1):
        hdr(ws, r, col, h, ORANGE, size=10)
    rh(ws, r, 22); r+=1
    series_vs_parallel = [
        ("Path", "Single path / one loop", "Multiple paths / separate branches"),
        ("Current", "Same current through all components", "Current divides between branches"),
        ("If one component fails", "ENTIRE circuit stops", "Other branches continue working"),
        ("Brightness of bulbs", "Dimmer (current shared)", "Brighter (full voltage each)"),
        ("Example", "Old-style Christmas lights", "Home electrical wiring"),
        ("Diagram", "Battery—Switch—Bulb1—Bulb2—Battery (one loop)", "Battery—Switch—[Bulb1 || Bulb2]—Battery (branches)"),
    ]
    for feat, s, p in series_vs_parallel:
        cell(ws, r, 1, feat, bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, s, bg=LIGHT_YELLOW); cell(ws, r, 3, p, bg=LIGHT_GREEN); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(series_vs_parallel)-1, 1, r-1, 3)

    # Conductors vs Insulators
    r+=1
    hdr(ws, r, 1, "Conductors vs Insulators", BLUE, size=12, colspan=5); rh(ws, r, 28); r+=1
    hdr(ws, r, 1, "CONDUCTORS — allow current to flow", GREEN, size=10, colspan=2); hdr(ws, r, 3, "INSULATORS — do NOT allow current to flow", ORANGE, size=10, colspan=3); rh(ws, r, 24); r+=1
    cond_insul = [
        ("Copper wire", "Most common conductor in circuits", "Wood", "Poor conductor; used in handles"),
        ("Iron / Steel", "Conducts but less than copper", "Rubber", "Insulates wire covering (coating)"),
        ("Human body", "Wet bodies conduct more — DANGEROUS", "Plastic", "Used to cover electrical wires"),
        ("Graphite (pencil lead)", "Non-metal conductor", "Glass", "Used in bulb fittings, insulators"),
        ("Salt water", "Electrolyte — conducts electricity", "Dry air", "Does not conduct under normal conditions"),
    ]
    for c1, d1, c2, d2 in cond_insul:
        cell(ws, r, 1, c1, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, d1); cell(ws, r, 3, c2, bg=LIGHT_ORANGE, bold=True); cell(ws, r, 4, d2, colspan=2); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(cond_insul)-1, 1, r-1, 5)

    # Short circuit + Safety
    r+=1
    hdr(ws, r, 1, "Short Circuit & Electrical Safety", PURPLE, size=12, colspan=5); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Short Circuit:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "When +ve and -ve terminals are connected directly without any load (bulb/resistor). Causes overheating, fire, damage to appliances.", colspan=4, bg=LIGHT_ORANGE); rh(ws, r, 36); r+=1
    r+=1
    hdr(ws, r, 1, "5 Electrical Safety Rules", PURPLE, size=11, colspan=5); rh(ws, r, 24); r+=1
    safety = [
        ("1", "Never touch a switch with wet hands — water conducts electricity, risk of electrocution"),
        ("2", "Do not overload sockets — using too many appliances causes overheating and fire"),
        ("3", "Always use insulated (rubber/plastic coated) wires"),
        ("4", "Never fly kites near power lines — could cause electrocution"),
        ("5", "If someone gets an electric shock, switch off mains first — do NOT touch the person with bare hands"),
    ]
    for num, rule in safety:
        cell(ws, r, 1, num, bg=LIGHT_PURPLE, bold=True, align="center"); cell(ws, r, 2, rule, colspan=4); rh(ws, r, 30); r+=1
    apply_border(ws, r-len(safety)-1, 1, r-1, 5)

    # Exam Qs
    r+=1
    hdr(ws, r, 1, "Likely Exam Questions & Model Answers", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1
    qs = [
        ("Q1", "What is the difference between a conductor and an insulator? Give two examples of each.",
         "Conductors allow electricity to flow through them. Examples: copper, iron. Insulators do not allow electricity to flow. Examples: rubber, plastic."),
        ("Q2", "What happens to the other bulbs in a series circuit if one bulb fuses?",
         "In a series circuit, all bulbs go out when one fuses because the circuit is broken and current cannot flow through any part."),
        ("Q3", "Why is parallel circuit used in homes rather than series circuit?",
         "In parallel circuits, each appliance gets full voltage, and if one appliance fails, others continue to work. This is safer and more practical for home use."),
        ("Q4", "Name the instrument used to measure electric current. What is the unit?",
         "Ammeter is used to measure electric current. The unit of current is Ampere (A)."),
        ("Q5", "What is a short circuit? Why is it dangerous?",
         "A short circuit occurs when the positive and negative terminals of a battery are connected directly without any load. It is dangerous because it generates excessive heat, can melt wires, and cause fires."),
    ]
    for qnum, question, answer in qs:
        cell(ws, r, 1, qnum, bg=LIGHT_TEAL, bold=True, align="center"); cell(ws, r, 2, question, bold=True, colspan=2, bg=LIGHT_BLUE); cell(ws, r, 4, answer, colspan=2); rh(ws, r, 48); r+=1
    apply_border(ws, r-len(qs), 1, r-1, 5)

    set_col_widths(ws, [22, 25, 25, 30, 30])


def build_reproduction(wb):
    ws = wb.create_sheet("Reproduction")
    ws.freeze_panes = "A3"

    r = 1
    hdr(ws, r, 1, "REPRODUCTION IN PLANTS & ANIMALS — Grade 5 Science Vol 2", GREEN, size=14, colspan=5); rh(ws, r, 36); r+=1
    hdr(ws, r, 1, "Exam Date: 15 December 2026", BLUE, size=11, colspan=5); rh(ws, r, 24); r+=1

    # Plants — Sexual
    r+=1
    hdr(ws, r, 1, "REPRODUCTION IN PLANTS", GREEN, size=13, colspan=5); rh(ws, r, 28); r+=1
    hdr(ws, r, 1, "A) Sexual Reproduction (by Seeds)", GREEN, size=11, colspan=5); rh(ws, r, 24); r+=1
    sexual_steps = [
        ("Step 1 — Pollination", "Transfer of pollen grains from anther (male part) to stigma (female part)"),
        ("Step 2 — Types of Pollination", "Self-pollination: pollen lands on same flower's stigma\nCross-pollination: pollen transfers to different flower of same species"),
        ("Step 3 — Agents of Pollination", "Wind (light pollen, e.g. grass, pine), Insects (sweet-smelling, colourful, e.g. rose), Water (aquatic plants), Birds (e.g. hummingbirds pollinate tubular flowers)"),
        ("Step 4 — Fertilisation", "Pollen nucleus fuses with ovule → forms seed"),
        ("Step 5 — Seed & Fruit", "Ovule → Seed; Ovary wall → Fruit; Seed contains embryo for new plant"),
    ]
    for step, desc in sexual_steps:
        cell(ws, r, 1, step, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, desc, colspan=4); rh(ws, r, 44); r+=1
    apply_border(ws, r-len(sexual_steps), 1, r-1, 5)

    # Flower Parts (Hodder-enriched)
    r+=1
    hdr(ws, r, 1, "Flower Parts — Names, Type & Function", GREEN, size=11, colspan=5); rh(ws, r, 24); r+=1
    for col, h in enumerate(["Part", "Type (M/F/Both)", "Function"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 22); r+=1
    flower_parts_detail = [
        ("Petal",    "Both",   "Attracts insects/birds (brightly coloured, scented)"),
        ("Sepal",    "Both",   "Protects the flower bud (outer green leaf-like parts)"),
        ("Stamen",   "Male",   "Complete male reproductive part"),
        ("Anther",   "Male",   "Makes and stores pollen grains"),
        ("Filament", "Male",   "Thin stalk that holds up the anther"),
        ("Carpel",   "Female", "Complete female reproductive part"),
        ("Stigma",   "Female", "Receives pollen — sticky surface at the top"),
        ("Style",    "Female", "Tube that holds up the stigma; transports pollen to ovary"),
        ("Ovary",    "Female", "Contains ovules; develops into fruit after fertilisation"),
    ]
    for part, typ, func in flower_parts_detail:
        bg = LIGHT_GREEN if typ == "Male" else (LIGHT_PURPLE if typ == "Female" else LIGHT_YELLOW)
        cell(ws, r, 1, part, bg=bg, bold=True); cell(ws, r, 2, typ, bg=bg, align="center"); cell(ws, r, 3, func, colspan=3); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(flower_parts_detail)-1, 1, r-1, 5)

    # Wind vs Animal Pollination
    r+=1
    hdr(ws, r, 1, "Wind vs Animal Pollination — Comparison", GREEN, size=11, colspan=5); rh(ws, r, 24); r+=1
    for col, h in enumerate(["Feature", "Wind Pollinated", "Animal Pollinated"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 22); r+=1
    poll_compare = [
        ("Petals",    "Small, dull, pale",         "Large, bright, colourful"),
        ("Scent",     "None / very little",        "Strong and sweet"),
        ("Pollen",    "Light, smooth, produced in large quantities", "Sticky, heavy, produced in smaller quantities"),
        ("Examples",  "Wheat, Ragweed, Saw-tooth Oak, Grass", "Orchid, Gerbera, Jacaranda, Rose"),
    ]
    for feat, wind, animal in poll_compare:
        cell(ws, r, 1, feat, bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, wind, bg=LIGHT_BLUE); cell(ws, r, 3, animal, bg=LIGHT_GREEN, colspan=3); rh(ws, r, 36); r+=1
    apply_border(ws, r-len(poll_compare)-1, 1, r-1, 5)

    # Seed dispersal (expanded — Hodder-enriched)
    r+=1
    hdr(ws, r, 1, "Seed Dispersal — How Seeds Travel (8 Methods)", GREEN, size=11, colspan=5); rh(ws, r, 24); r+=1
    for col, h in enumerate(["Method", "Agent / Type", "Key Feature / Adaptation", "Example"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 22); r+=1
    dispersal = [
        ("Wind (glider)",       "Wind", "Stiff wing-like structures catch the breeze",        "Sycamore, Maple"),
        ("Wind (parachute)",    "Wind", "Light fluffy hair-like parts (pappus)",               "Thistle, Dandelion"),
        ("Wind (shaker)",       "Wind", "Pods with openings at top — shake in wind",           "Poppy"),
        ("Animal (eaten)",      "Animals (internal)", "Seeds enclosed in sweet, fleshy fruit",  "Strawberry, Mango, Apple"),
        ("Animal (fur/hooks)",  "Animals (external)", "Hooks or spines attach to animal fur",   "Cleaver, Burdock"),
        ("Explosion",           "Mechanical", "Seed pod dries and bursts, flinging seeds",     "Geranium, Pea, Balsam (touch-me-not)"),
        ("Drop and roll",       "Gravity", "Heavy, round seeds fall and roll away",             "Acorn, Coconut"),
        ("Water",               "Water",  "Seeds that float; outer coat is waterproof",        "Water lily, Coconut"),
    ]
    for method, agent, feat, ex in dispersal:
        cell(ws, r, 1, method, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, agent); cell(ws, r, 3, feat, colspan=2); cell(ws, r, 5, ex); rh(ws, r, 36); r+=1
    apply_border(ws, r-len(dispersal)-1, 1, r-1, 5)
    r+=1
    cell(ws, r, 1, "WHY disperse?", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "So seeds land far from the parent plant, giving the new plant enough space, light, water, and nutrients without competition.", colspan=4, bg=LIGHT_YELLOW); rh(ws, r, 36); r+=1
    apply_border(ws, r-1, 1, r-1, 5)

    # Germination
    r+=1
    hdr(ws, r, 1, "Germination — How a Seed Grows into a Plant", GREEN, size=11, colspan=5); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Definition:", bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, "Germination is when a seed sprouts and begins to grow into a new plant.", colspan=4); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Conditions needed:", bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, "WATER (to soften seed coat and activate enzymes)  +  WARMTH (temperature)  +  AIR (oxygen for respiration)", colspan=4, bold=True, bg=LIGHT_YELLOW); rh(ws, r, 36); r+=1
    cell(ws, r, 1, "⚠ EXAM TRAP:", bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, "Seeds do NOT need light to germinate — they germinate underground in the dark. Light is needed only AFTER the seedling emerges.", colspan=4, bg=LIGHT_ORANGE); rh(ws, r, 44); r+=1
    apply_border(ws, r-4, 1, r-1, 5)

    # Asexual / Vegetative
    r+=1
    hdr(ws, r, 1, "B) Asexual / Vegetative Reproduction (No Seeds)", ORANGE, size=11, colspan=5); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Budding:", bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, "New organism grows as a bud from parent. Examples: Yeast (single cell), Hydra (animal)", colspan=4); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Spores:", bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, "Tiny reproductive cells released to grow into new plants. Examples: Fungi (mushroom, bread mould), Ferns, Mosses", colspan=4); rh(ws, r, 28); r+=1
    r+=1
    hdr(ws, r, 1, "Vegetative Propagation Methods", ORANGE, size=11, colspan=5); rh(ws, r, 24); r+=1
    for col, h in enumerate(["Method", "Plant Used As Example", "Part Used", "Notes"], 1):
        hdr(ws, r, col, h, ORANGE, size=10)
    rh(ws, r, 22); r+=1
    veg_prop = [
        ("Stem Cutting", "Rose, Bougainvillea, Sugarcane", "Stem piece", "Cut stem placed in soil; roots grow"),
        ("Leaf Cutting", "Bryophyllum (Miracle Leaf), Begonia", "Leaf", "Tiny plants grow from leaf notches"),
        ("Root Tuber", "Potato, Sweet Potato", "Tuber (modified stem)", "Eye-buds of potato grow into new plants"),
        ("Bulb", "Onion, Garlic, Tulip", "Bulb (underground)", "Each clove/section can grow new plant"),
        ("Runner / Stolon", "Strawberry, Grass, Mint", "Runner (horizontal stem)", "Grows along ground, roots at nodes"),
        ("Grafting", "Mango, Apple, Rose", "Stem + Rootstock", "Stem of one plant joined to roots of another"),
        ("Layering", "Jasmine, Rose", "Stem (bent to soil)", "Stem still attached to parent while rooting"),
    ]
    for method, plant, part, note in veg_prop:
        cell(ws, r, 1, method, bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, plant); cell(ws, r, 3, part); cell(ws, r, 4, note); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(veg_prop)-1, 1, r-1, 4)

    # Animals
    r+=1
    hdr(ws, r, 1, "REPRODUCTION IN ANIMALS", BLUE, size=13, colspan=5); rh(ws, r, 28); r+=1
    hdr(ws, r, 1, "Viviparous vs Oviparous vs Ovo-viviparous", BLUE, size=11, colspan=5); rh(ws, r, 24); r+=1
    for col, h in enumerate(["Type", "Description", "Examples"], 1):
        hdr(ws, r, col, h, BLUE, size=10)
    rh(ws, r, 22); r+=1
    birth_types = [
        ("Viviparous", "Give birth to live young; nourished inside mother's womb (uterus)", "Humans, cow, dog, cat, lion, whale, bat, dolphin"),
        ("Oviparous", "Lay eggs; young develop inside egg outside mother's body", "Hen, duck, frog, snake, lizard, fish, butterfly, mosquito"),
        ("Ovo-viviparous", "Eggs hatch inside mother's body; young born live", "Some sharks, some snakes, some lizards"),
    ]
    for btype, desc, exs in birth_types:
        cell(ws, r, 1, btype, bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, desc, colspan=2); cell(ws, r, 4, exs, colspan=2); rh(ws, r, 36); r+=1
    apply_border(ws, r-3-1, 1, r-1, 5)

    # Metamorphosis
    r+=1
    hdr(ws, r, 1, "Metamorphosis — Change in Body Form During Development", PURPLE, size=12, colspan=5); rh(ws, r, 28); r+=1
    hdr(ws, r, 1, "Complete Metamorphosis (4 stages) — Holometabolous", PURPLE, size=10, colspan=5); rh(ws, r, 22); r+=1
    cell(ws, r, 1, "Stages:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "EGG  →  LARVA  →  PUPA  →  ADULT", bold=True, colspan=4, align="center"); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Examples:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "Butterfly, Moth, Mosquito, Housefly, Bee, Ant", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Butterfly stages:", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "Egg (laid on leaf) → Caterpillar/Larva (eats leaves) → Chrysalis/Pupa (dormant stage) → Adult Butterfly", colspan=4); rh(ws, r, 36); r+=1
    r+=1
    hdr(ws, r, 1, "Incomplete Metamorphosis (3 stages) — Hemimetabolous", PURPLE, size=10, colspan=5); rh(ws, r, 22); r+=1
    cell(ws, r, 1, "Stages:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "EGG  →  NYMPH  →  ADULT", bold=True, colspan=4, align="center"); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Examples:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "Grasshopper, Cockroach, Dragonfly, Praying Mantis, Termite", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Key difference:", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "No PUPA stage. Nymph looks like a small adult (similar body form, no wings yet).", colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-9, 1, r-1, 5)

    # Exam Qs
    r+=1
    hdr(ws, r, 1, "Likely Exam Questions & Model Answers", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1
    qs = [
        ("Q1", "What is the difference between viviparous and oviparous animals? Give two examples of each.",
         "Viviparous animals give birth to live young (e.g., human, cow). Oviparous animals lay eggs (e.g., hen, frog)."),
        ("Q2", "Name four agents of pollination.",
         "Wind, Insects, Water, and Birds are agents of pollination."),
        ("Q3", "What is vegetative propagation? Name three methods.",
         "Vegetative propagation is reproduction without seeds, using parts of a plant. Methods: stem cutting (Rose), leaf cutting (Bryophyllum), bulb (Onion)."),
        ("Q4", "What is metamorphosis? Differentiate between complete and incomplete metamorphosis.",
         "Metamorphosis is a series of changes in body form during an animal's development. Complete (4 stages: egg-larva-pupa-adult, e.g. butterfly). Incomplete (3 stages: egg-nymph-adult, e.g. grasshopper)."),
        ("Q5", "What is the difference between self-pollination and cross-pollination?",
         "Self-pollination: pollen from the anther falls on the stigma of the SAME flower. Cross-pollination: pollen is transferred to the stigma of a DIFFERENT flower of the same species."),
    ]
    for qnum, question, answer in qs:
        cell(ws, r, 1, qnum, bg=LIGHT_TEAL, bold=True, align="center"); cell(ws, r, 2, question, bold=True, colspan=2, bg=LIGHT_BLUE); cell(ws, r, 4, answer, colspan=2); rh(ws, r, 48); r+=1
    apply_border(ws, r-len(qs), 1, r-1, 5)

    # Exam Trap Questions (Hodder-sourced)
    r+=1
    hdr(ws, r, 1, "Exam Trap Questions — Don't Get Fooled!", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    traps = [
        ("Do seeds need light to germinate?",
         "NO. Seeds need water, warmth, and air only. Light is needed only after the seedling emerges above ground."),
        ("Why is it important for seeds to disperse away from the parent plant?",
         "So the new plant has enough room, light, water, and nutrients without competing with the parent plant."),
        ("Is Coconut dispersed by water or by gravity?",
         "BOTH — coconuts float in water (water dispersal) AND are heavy enough to drop and roll (gravity). It is usually listed under water dispersal."),
        ("What is the difference between pollination and fertilisation?",
         "Pollination = transfer of pollen from anther to stigma. Fertilisation = fusion of pollen nucleus with ovule to form a seed. Pollination must happen BEFORE fertilisation."),
        ("Name a non-flowering plant.",
         "Mosses, Ferns, Horsetails, Cycads — these reproduce by spores, not seeds."),
    ]
    for qnum, (q, a) in enumerate(traps, 1):
        cell(ws, r, 1, f"Trap Q{qnum}", bg=LIGHT_ORANGE, bold=True, align="center"); cell(ws, r, 2, q, bold=True, colspan=2, bg=LIGHT_YELLOW); cell(ws, r, 4, a, colspan=2); rh(ws, r, 54); r+=1
    apply_border(ws, r-len(traps), 1, r-1, 5)

    set_col_widths(ws, [22, 24, 22, 28, 28])


def build_circulatory(wb):
    ws = wb.create_sheet("Circulatory System")
    ws.freeze_panes = "A3"

    r = 1
    hdr(ws, r, 1, "THE CIRCULATORY SYSTEM — Grade 5 Science Vol 2", BLUE, size=14, colspan=5); rh(ws, r, 36); r+=1
    hdr(ws, r, 1, "Exam Date: 15 December 2026", TEAL, size=11, colspan=5); rh(ws, r, 24); r+=1

    # Overview
    r+=1
    hdr(ws, r, 1, "What is the Circulatory System?", BLUE, size=12, colspan=5); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Definition:", bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, "The organ system that pumps blood throughout the body, delivering oxygen and nutrients to all cells and removing waste products (CO2, urea) from tissues.", colspan=4); rh(ws, r, 36); r+=1
    cell(ws, r, 1, "Main Organs:", bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, "Heart (pump), Blood Vessels (pipes), Blood (transport medium)", colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-3, 1, r-1, 5)

    # Heart
    r+=1
    hdr(ws, r, 1, "The Heart", BLUE, size=12, colspan=5); rh(ws, r, 28); r+=1
    heart_facts = [
        ("Location", "Slightly left of centre in the chest, between the two lungs, protected by the ribcage"),
        ("Size", "Approximately the size of your clenched fist"),
        ("Rate", "Pumps 70–72 times per minute in adults; 80–100 times per minute in children"),
        ("Chambers", "4 chambers: Right Atrium (RA), Right Ventricle (RV), Left Atrium (LA), Left Ventricle (LV)"),
        ("Atria (upper)", "Receive blood coming INTO the heart. Right Atrium receives deoxygenated blood; Left Atrium receives oxygenated blood."),
        ("Ventricles (lower)", "PUMP blood OUT of the heart. Right Ventricle → lungs; Left Ventricle → body (more muscular)"),
        ("Valves", "Prevent backflow of blood: Tricuspid (RA→RV), Pulmonary (RV→lungs), Bicuspid/Mitral (LA→LV), Aortic (LV→body)"),
        ("Pericardium", "Double-walled protective sac surrounding the heart"),
    ]
    for fact, detail in heart_facts:
        cell(ws, r, 1, fact, bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, detail, colspan=4); rh(ws, r, 36); r+=1
    apply_border(ws, r-len(heart_facts), 1, r-1, 5)

    # Diagram description
    r+=1
    hdr(ws, r, 1, "Heart Structure — Labelling Guide (for diagrams)", TEAL, size=11, colspan=5); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Parts to label in an exam diagram:", bg=LIGHT_TEAL, bold=True, colspan=5); rh(ws, r, 22); r+=1
    cell(ws, r, 1, "1. Right Atrium (RA) — upper right chamber\n2. Left Atrium (LA) — upper left chamber\n3. Right Ventricle (RV) — lower right chamber (thinner walls)\n4. Left Ventricle (LV) — lower left chamber (THICKEST walls)\n5. Vena Cava — brings deoxygenated blood TO right atrium\n6. Pulmonary Artery — carries deoxygenated blood FROM right ventricle TO lungs\n7. Pulmonary Vein — brings oxygenated blood FROM lungs TO left atrium\n8. Aorta — carries oxygenated blood FROM left ventricle TO body", colspan=5); rh(ws, r, 110); r+=1
    apply_border(ws, r-3, 1, r-1, 5)

    # Blood vessels
    r+=1
    hdr(ws, r, 1, "Blood Vessels", GREEN, size=12, colspan=5); rh(ws, r, 28); r+=1
    for col, h in enumerate(["Type", "Direction of Flow", "Wall Thickness", "Blood Carried", "Valves?"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 22); r+=1
    vessels = [
        ("Arteries", "AWAY from heart", "Thick, elastic muscular walls", "Oxygenated (except Pulmonary Artery)", "No valves"),
        ("Veins", "TOWARD heart", "Thin, less muscular walls", "Deoxygenated (except Pulmonary Vein)", "Have valves (prevent backflow)"),
        ("Capillaries", "Connect arteries to veins in tissues", "Very thin — 1 cell thick", "Mixed (exchange happens here)", "No valves"),
    ]
    for name, direction, wall, blood, valves in vessels:
        cell(ws, r, 1, name, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, direction); cell(ws, r, 3, wall); cell(ws, r, 4, blood); cell(ws, r, 5, valves); rh(ws, r, 36); r+=1
    apply_border(ws, r-4, 1, r-1, 5)

    # Blood
    r+=1
    hdr(ws, r, 1, "Blood — Components and Functions", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    for col, h in enumerate(["Component", "Description", "Function"], 1):
        hdr(ws, r, col, h, ORANGE, size=10)
    rh(ws, r, 22); r+=1
    blood_components = [
        ("Red Blood Cells (RBC / Erythrocytes)", "Biconcave disc shape; NO nucleus; contain red pigment haemoglobin", "Carry oxygen from lungs to all body cells; give blood its red colour"),
        ("White Blood Cells (WBC / Leucocytes)", "Large cells WITH nucleus; fewer in number than RBC", "Defend body against infections and diseases — 'soldiers of the body'"),
        ("Platelets (Thrombocytes)", "Tiny cell fragments; no nucleus", "Help blood clot at wound sites; stop bleeding"),
        ("Plasma", "Pale yellow liquid; about 90% water; makes up ~55% of blood volume", "Carries dissolved food (glucose, amino acids), hormones, CO2, waste products, proteins, antibodies"),
    ]
    for comp, desc, func in blood_components:
        cell(ws, r, 1, comp, bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, desc, colspan=2); cell(ws, r, 4, func, colspan=2); rh(ws, r, 44); r+=1
    apply_border(ws, r-5, 1, r-1, 5)

    # Blood groups
    r+=1
    hdr(ws, r, 1, "Blood Groups (ABO System)", PURPLE, size=12, colspan=5); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Blood Groups:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "A, B, AB, O", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Universal Donor:", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "Blood Group O — can donate to ALL groups", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Universal Recipient:", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "Blood Group AB — can receive from ALL groups", colspan=4); rh(ws, r, 24); r+=1
    cell(ws, r, 1, "Rhesus Factor:", bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, "Blood can also be Rh+ or Rh- (e.g., O+, A-, AB+). Important for blood transfusions and pregnancy.", colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-5, 1, r-1, 5)

    # Double Circulation
    r+=1
    hdr(ws, r, 1, "Double Circulation — Path of Blood", BLUE, size=12, colspan=5); rh(ws, r, 28); r+=1
    cell(ws, r, 1, "Pulmonary Circulation:", bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, "Heart → Lungs → Heart\nRight Ventricle pumps deoxygenated blood to lungs via Pulmonary Artery. Blood picks up oxygen in lungs. Oxygenated blood returns to Left Atrium via Pulmonary Vein.", colspan=4); rh(ws, r, 54); r+=1
    cell(ws, r, 1, "Systemic Circulation:", bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, "Heart → Body → Heart\nLeft Ventricle pumps oxygenated blood to entire body via Aorta. Oxygen/nutrients delivered to cells. Deoxygenated blood returns to Right Atrium via Vena Cava.", colspan=4); rh(ws, r, 54); r+=1
    cell(ws, r, 1, "Why 'Double'?", bg=LIGHT_YELLOW, bold=True); cell(ws, r, 2, "Blood passes through the heart TWICE in one complete circuit — once for lung circulation and once for body circulation.", colspan=4); rh(ws, r, 36); r+=1
    apply_border(ws, r-4, 1, r-1, 5)

    # Key terms
    r+=1
    hdr(ws, r, 1, "Key Terms", TEAL, size=11, colspan=5); rh(ws, r, 24); r+=1
    terms = [
        ("Systole", "Contraction of heart muscle — pumps blood OUT"),
        ("Diastole", "Relaxation of heart muscle — fills with blood"),
        ("Pulse Rate", "Number of heartbeats per minute; felt at wrist (radial artery) or neck (carotid artery)"),
        ("Blood Pressure", "Force of blood against artery walls; measured in mmHg"),
        ("Haemoglobin", "Red pigment in RBCs that binds oxygen"),
        ("Oxygenated blood", "Blood rich in oxygen — bright red colour"),
        ("Deoxygenated blood", "Blood with low oxygen — dark red/maroon colour"),
    ]
    for term, defn in terms:
        cell(ws, r, 1, term, bg=LIGHT_TEAL, bold=True); cell(ws, r, 2, defn, colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(terms), 1, r-1, 5)

    # Exam Qs
    r+=1
    hdr(ws, r, 1, "Likely Exam Questions & Model Answers", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1
    qs = [
        ("Q1", "Name the four chambers of the heart and state the function of each.",
         "Right Atrium: receives deoxygenated blood from body. Right Ventricle: pumps it to lungs. Left Atrium: receives oxygenated blood from lungs. Left Ventricle: pumps it to body."),
        ("Q2", "What is the difference between arteries and veins?",
         "Arteries carry blood AWAY from heart (mostly oxygenated), have thick walls, no valves. Veins carry blood TOWARD heart (mostly deoxygenated), have thin walls, have valves."),
        ("Q3", "Name the four components of blood and give the function of each.",
         "RBC: carry oxygen. WBC: fight infections. Platelets: clot blood. Plasma: carry dissolved nutrients, hormones, CO2."),
        ("Q4", "What is double circulation? Why is it important?",
         "Blood passes through the heart twice per circuit — once through pulmonary (lung) circuit and once through systemic (body) circuit. It ensures oxygenated and deoxygenated blood do not mix."),
        ("Q5", "What do you mean by universal donor and universal recipient in blood groups?",
         "Universal Donor: Blood group O can donate to all blood groups. Universal Recipient: Blood group AB can receive blood from all groups."),
    ]
    for qnum, question, answer in qs:
        cell(ws, r, 1, qnum, bg=LIGHT_TEAL, bold=True, align="center"); cell(ws, r, 2, question, bold=True, colspan=2, bg=LIGHT_BLUE); cell(ws, r, 4, answer, colspan=2); rh(ws, r, 54); r+=1
    apply_border(ws, r-len(qs), 1, r-1, 5)

    set_col_widths(ws, [25, 25, 20, 28, 28])


def build_quick_revision(wb):
    ws = wb.create_sheet("Quick Revision")
    ws.freeze_panes = "A3"

    r = 1
    hdr(ws, r, 1, "QUICK REVISION — All Science Vol 2 Chapters", PURPLE, size=14, colspan=5); rh(ws, r, 36); r+=1
    hdr(ws, r, 1, "One-Page Rapid Review — Electrical Circuits | Reproduction | Circulatory System", BLUE, size=11, colspan=5); rh(ws, r, 24); r+=1

    # Key definitions
    r+=1
    hdr(ws, r, 1, "Key Definitions (Must Know)", PURPLE, size=12, colspan=5); rh(ws, r, 28); r+=1
    defs = [
        ("Electric Circuit", "A closed path through which electric current flows"),
        ("Conductor", "Material that allows electric current to flow (e.g., copper, iron)"),
        ("Insulator", "Material that does not allow electric current to flow (e.g., rubber, plastic)"),
        ("Short Circuit", "Direct connection of + and - terminals without any load; dangerous"),
        ("Pollination", "Transfer of pollen from anther to stigma"),
        ("Vegetative Propagation", "Asexual reproduction in plants using leaves, stems, or roots"),
        ("Metamorphosis", "Change in body form during animal development (complete: 4 stages; incomplete: 3 stages)"),
        ("Viviparous", "Animals that give birth to live young (e.g., humans, cow)"),
        ("Oviparous", "Animals that lay eggs (e.g., hen, frog, snake)"),
        ("Circulatory System", "System of heart, blood vessels, and blood that transports substances around the body"),
        ("Plasma", "Liquid part of blood (90% water); carries nutrients, hormones, CO2"),
        ("Double Circulation", "Blood passes through the heart twice per circuit (lung circuit + body circuit)"),
    ]
    for term, defn in defs:
        cell(ws, r, 1, term, bg=LIGHT_PURPLE, bold=True); cell(ws, r, 2, defn, colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(defs), 1, r-1, 5)

    # Compare tables
    r+=1
    hdr(ws, r, 1, "Compare & Contrast Tables", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1

    # Series vs Parallel
    hdr(ws, r, 1, "Series vs Parallel Circuits", TEAL, size=10, colspan=5); rh(ws, r, 22); r+=1
    for col, h in enumerate(["Feature", "Series", "Parallel"], 1):
        hdr(ws, r, col, h, TEAL, size=10)
    rh(ws, r, 20); r+=1
    for feat, s, p in [("Path", "One loop", "Multiple branches"), ("Current", "Same everywhere", "Divides in branches"), ("One failure", "All stop", "Others continue"), ("Home use?", "No", "Yes")]:
        cell(ws, r, 1, feat, bg=LIGHT_TEAL, bold=True); cell(ws, r, 2, s); cell(ws, r, 3, p); rh(ws, r, 22); r+=1
    apply_border(ws, r-5, 1, r-1, 3)
    r+=1

    # Arteries vs Veins
    hdr(ws, r, 1, "Arteries vs Veins", BLUE, size=10, colspan=5); rh(ws, r, 22); r+=1
    for col, h in enumerate(["Feature", "Arteries", "Veins"], 1):
        hdr(ws, r, col, h, BLUE, size=10)
    rh(ws, r, 20); r+=1
    for feat, a, v in [("Direction", "Away from heart", "Toward heart"), ("Wall", "Thick, elastic", "Thin, with valves"), ("Blood", "Oxygenated (usually)", "Deoxygenated (usually)"), ("Exception", "Pulmonary artery (deoxygenated)", "Pulmonary vein (oxygenated)")]:
        cell(ws, r, 1, feat, bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, a); cell(ws, r, 3, v); rh(ws, r, 28); r+=1
    apply_border(ws, r-5, 1, r-1, 3)
    r+=1

    # Viviparous vs Oviparous
    hdr(ws, r, 1, "Viviparous vs Oviparous", GREEN, size=10, colspan=5); rh(ws, r, 22); r+=1
    for col, h in enumerate(["Feature", "Viviparous", "Oviparous"], 1):
        hdr(ws, r, col, h, GREEN, size=10)
    rh(ws, r, 20); r+=1
    for feat, vi, ov in [("Birth", "Live young born", "Eggs laid"), ("Development", "Inside mother's womb", "Inside egg, outside body"), ("Examples", "Humans, cow, dog, whale", "Hen, frog, snake, butterfly"), ("Group", "Mostly mammals", "Birds, reptiles, fish, insects")]:
        cell(ws, r, 1, feat, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, vi); cell(ws, r, 3, ov); rh(ws, r, 28); r+=1
    apply_border(ws, r-5, 1, r-1, 3)

    # Important numbers
    r+=1
    hdr(ws, r, 1, "Important Numbers to Remember", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    numbers = [
        ("Heart rate (adults)", "70–72 beats per minute"),
        ("Heart rate (children)", "80–100 beats per minute"),
        ("Heart chambers", "4 (2 atria + 2 ventricles)"),
        ("Blood groups", "4 (A, B, AB, O)"),
        ("Complete metamorphosis stages", "4 (Egg → Larva → Pupa → Adult)"),
        ("Incomplete metamorphosis stages", "3 (Egg → Nymph → Adult)"),
        ("Agents of pollination", "4 (Wind, Insects, Water, Birds)"),
        ("Blood components", "4 (RBC, WBC, Platelets, Plasma)"),
    ]
    for item, num in numbers:
        cell(ws, r, 1, item, bg=LIGHT_ORANGE, bold=True); cell(ws, r, 2, num, colspan=4); rh(ws, r, 24); r+=1
    apply_border(ws, r-len(numbers), 1, r-1, 5)

    # Tricky questions / common mistakes
    r+=1
    hdr(ws, r, 1, "Common Mistakes — Don't Get Tricked!", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    tricks = [
        ("Pulmonary artery carries deoxygenated blood!", "Even though ARTERIES usually carry oxygenated blood, the PULMONARY artery carries deoxygenated blood TO the lungs."),
        ("Pulmonary vein carries oxygenated blood!", "Even though VEINS usually carry deoxygenated blood, the PULMONARY vein carries oxygenated blood FROM the lungs."),
        ("Potato is NOT a root — it's a modified STEM (tuber)!", "The 'eyes' on a potato are nodes of a modified stem. The root is a different structure underground."),
        ("Left Ventricle has the THICKEST walls!", "It has to pump blood all the way around the body, so it needs more muscle than the right ventricle."),
        ("Budding occurs in BOTH Yeast (plant kingdom) AND Hydra (animal kingdom)!", "Yeast is a fungus; Hydra is a simple animal. Both reproduce by budding."),
    ]
    for mistake, explanation in tricks:
        cell(ws, r, 1, "⚠ " + mistake, bg=LIGHT_ORANGE, bold=True, colspan=2); cell(ws, r, 3, explanation, colspan=3); rh(ws, r, 44); r+=1
    apply_border(ws, r-len(tricks), 1, r-1, 5)

    # Mnemonics
    r+=1
    hdr(ws, r, 1, "Memory Tips & Mnemonics", GREEN, size=12, colspan=5); rh(ws, r, 28); r+=1
    mnemonics = [
        ("Blood vessels direction", "'A' for Arteries = Away from heart. 'V' for Veins = Visits heart."),
        ("Blood groups", "A, B, AB, O — 'O' is ZERO antigens → universal donor. 'AB' has ALL → universal recipient."),
        ("Heart chambers order", "Right Atrium → Right Ventricle → Lungs → Left Atrium → Left Ventricle → Body → back to Right Atrium"),
        ("Complete metamorphosis", "'ELPA' = Egg, Larva, Pupa, Adult"),
        ("Vegetative propagation", "Think 'SCRLBG': Stem cutting, Cutting (leaf), Runner, Layering, Bulb, Grafting"),
    ]
    for tip, mnemonic in mnemonics:
        cell(ws, r, 1, tip, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, mnemonic, colspan=4); rh(ws, r, 36); r+=1
    apply_border(ws, r-len(mnemonics), 1, r-1, 5)

    set_col_widths(ws, [30, 22, 22, 22, 22])


def build_exam_tips(wb):
    ws = wb.create_sheet("Exam Tips & Diagrams")
    ws.freeze_panes = "A3"

    r = 1
    hdr(ws, r, 1, "EXAM TIPS & KEY DIAGRAM GUIDES — Science Vol 2", TEAL, size=14, colspan=5); rh(ws, r, 36); r+=1
    hdr(ws, r, 1, "Science Exam: 15 December 2026", ORANGE, size=11, colspan=5); rh(ws, r, 24); r+=1

    # Exam strategy
    r+=1
    hdr(ws, r, 1, "How to Attempt Each Question Type", TEAL, size=12, colspan=5); rh(ws, r, 28); r+=1
    strategies = [
        ("MCQ (Multiple Choice)", "Read all options before choosing. Eliminate obviously wrong answers first. Check for 'except' or 'not' in the question. Never leave blank."),
        ("True / False", "Read carefully — a half-true statement is FALSE. Watch for words like 'always', 'never', 'all' — these are often false."),
        ("Fill in the blanks", "Re-read the full sentence with your answer to check it makes sense. Use exact scientific terms."),
        ("Diagram Labelling", "Draw arrows from label to the correct part. Write labels clearly. Label ALL parts asked — partial labelling = partial marks."),
        ("Short Answer (1–2 sentences)", "Start with a definition or key term. Include one example. Keep to the point — do not write paragraphs."),
        ("Long Answer / Explain", "Use PEEL structure: Point → Evidence/Example → Explain → Link back. Use scientific vocabulary."),
        ("Compare / Differentiate", "Draw a 2-column table or use 'whereas' / 'on the other hand'. Match at least 3 points."),
    ]
    for qtype, strategy in strategies:
        cell(ws, r, 1, qtype, bg=LIGHT_TEAL, bold=True); cell(ws, r, 2, strategy, colspan=4); rh(ws, r, 44); r+=1
    apply_border(ws, r-len(strategies), 1, r-1, 5)

    # Diagram guides
    r+=1
    hdr(ws, r, 1, "Key Diagram Labelling Guides", BLUE, size=12, colspan=5); rh(ws, r, 28); r+=1

    # Heart
    hdr(ws, r, 1, "Heart Diagram — 8 Labels to Know", BLUE, size=11, colspan=5); rh(ws, r, 22); r+=1
    heart_labels = [
        ("1. Right Atrium (RA)", "Upper-right chamber; receives deoxygenated blood from Vena Cava"),
        ("2. Left Atrium (LA)", "Upper-left chamber; receives oxygenated blood from Pulmonary Vein"),
        ("3. Right Ventricle (RV)", "Lower-right chamber; pumps blood to lungs via Pulmonary Artery"),
        ("4. Left Ventricle (LV)", "Lower-left chamber; THICKEST walls; pumps blood to body via Aorta"),
        ("5. Vena Cava", "Large vein bringing deoxygenated blood from body to Right Atrium"),
        ("6. Aorta", "Largest artery; carries oxygenated blood from Left Ventricle to body"),
        ("7. Pulmonary Artery", "Carries deoxygenated blood from Right Ventricle to lungs"),
        ("8. Pulmonary Vein", "Carries oxygenated blood from lungs to Left Atrium"),
    ]
    for label, detail in heart_labels:
        cell(ws, r, 1, label, bg=LIGHT_BLUE, bold=True); cell(ws, r, 2, detail, colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-9, 1, r-1, 5)

    # Circuit symbols
    r+=1
    hdr(ws, r, 1, "Circuit Diagram Symbols", TEAL, size=11, colspan=5); rh(ws, r, 22); r+=1
    symbols = [
        ("Cell", "Long line (positive) + short thick line (negative)"),
        ("Battery", "Multiple cells in series"),
        ("Switch (open)", "Break in line with dot: —o  o—"),
        ("Switch (closed)", "Connected line: —o—o—"),
        ("Bulb / Lamp", "Circle with X inside"),
        ("Ammeter", "Circle with letter A"),
        ("Voltmeter", "Circle with letter V"),
        ("Resistor", "Rectangle or zigzag line"),
        ("Wire", "Straight connecting line"),
    ]
    for sym, desc in symbols:
        cell(ws, r, 1, sym, bg=LIGHT_TEAL, bold=True); cell(ws, r, 2, desc, colspan=4); rh(ws, r, 24); r+=1
    apply_border(ws, r-len(symbols), 1, r-1, 5)

    # Flower parts for reproduction
    r+=1
    hdr(ws, r, 1, "Flower Parts Diagram (for Reproduction)", GREEN, size=11, colspan=5); rh(ws, r, 22); r+=1
    flower_parts = [
        ("Stamen", "Male part", "Anther (holds pollen) + Filament (stalk)"),
        ("Pistil / Carpel", "Female part", "Stigma (top) + Style (tube) + Ovary (bottom, holds ovules)"),
        ("Petals", "Attract pollinators", "Brightly coloured, may be scented"),
        ("Sepals", "Protect flower bud", "Green leaf-like structures at base of flower"),
        ("Receptacle", "Base of flower", "Part of stem that supports flower organs"),
    ]
    for part, gender, detail in flower_parts:
        cell(ws, r, 1, part, bg=LIGHT_GREEN, bold=True); cell(ws, r, 2, gender); cell(ws, r, 3, detail, colspan=3); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(flower_parts)-1, 1, r-1, 5)

    # Most likely topics
    r+=1
    hdr(ws, r, 1, "Topics Most Likely to Come in the Exam", ORANGE, size=12, colspan=5); rh(ws, r, 28); r+=1
    likely = [
        ("VERY LIKELY", "Electrical Circuits", "Series vs Parallel differences; Conductors vs Insulators; Safety rules"),
        ("VERY LIKELY", "Reproduction", "Vegetative propagation methods; Viviparous vs Oviparous; Complete vs Incomplete metamorphosis"),
        ("VERY LIKELY", "Circulatory System", "4 chambers of heart and their functions; Arteries vs Veins; Blood components"),
        ("LIKELY", "Electrical Circuits", "What is a short circuit; Name circuit components"),
        ("LIKELY", "Reproduction", "Agents of pollination; Name method used by specific plant"),
        ("LIKELY", "Circulatory System", "Blood groups (universal donor/recipient); Path of blood in double circulation"),
    ]
    for prob, chapter, detail in likely:
        bg = LIGHT_ORANGE if prob == "VERY LIKELY" else LIGHT_YELLOW
        cell(ws, r, 1, prob, bg=bg, bold=True, align="center"); cell(ws, r, 2, chapter, bold=True); cell(ws, r, 3, detail, colspan=3); rh(ws, r, 36); r+=1
    apply_border(ws, r-len(likely), 1, r-1, 5)

    # Last minute checklist
    r+=1
    hdr(ws, r, 1, "Last-Minute Checklist — Night Before Exam", PURPLE, size=12, colspan=5); rh(ws, r, 28); r+=1
    checklist = [
        ("1", "Revise all KEY DEFINITIONS (circuit, conductor, pollination, metamorphosis...)"),
        ("2", "Revise the COMPARE tables: Series vs Parallel, Arteries vs Veins, Viviparous vs Oviparous"),
        ("3", "Practise labelling the HEART diagram with all 8 parts"),
        ("4", "Know the CIRCUIT SYMBOLS (especially cell, switch, bulb, ammeter)"),
        ("5", "Memorise VEGETATIVE PROPAGATION methods with 1 example plant each"),
        ("6", "Know COMPLETE (4 stages) vs INCOMPLETE (3 stages) metamorphosis with examples"),
        ("7", "Remember IMPORTANT NUMBERS: 70-72 heartbeats/min, 4 chambers, 4 blood groups"),
        ("8", "Review the TRICKY FACTS: Pulmonary artery is deoxygenated; Potato is modified stem"),
        ("9", "Know BLOOD GROUPS: O = universal donor; AB = universal recipient"),
        ("10", "Sleep well, eat breakfast, bring your geometry set and extra pen!"),
    ]
    for num, item in checklist:
        cell(ws, r, 1, num, bg=LIGHT_PURPLE, bold=True, align="center"); cell(ws, r, 2, item, colspan=4); rh(ws, r, 28); r+=1
    apply_border(ws, r-len(checklist), 1, r-1, 5)

    set_col_widths(ws, [22, 22, 24, 22, 22])


def main():
    wb = Workbook()
    wb.remove(wb.active)

    build_circuits(wb)
    build_reproduction(wb)
    build_circulatory(wb)
    build_quick_revision(wb)
    build_exam_tips(wb)

    wb.save("Grade5_Science_Vol2_Revision_Notes.xlsx")
    print("Saved: Grade5_Science_Vol2_Revision_Notes.xlsx")


if __name__ == "__main__":
    main()
