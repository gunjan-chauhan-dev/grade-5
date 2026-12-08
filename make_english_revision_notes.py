from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ── colours ───────────────────────────────────────────────────────────────────
INDIGO       = "3949AB"
PINK         = "AD1457"
GREEN        = "2E7D32"
ORANGE       = "E65100"
TEAL         = "00695C"
PURPLE       = "6A1B9A"
RED          = "B71C1C"
GOLD         = "F57F17"

L_INDIGO     = "E8EAF6"
L_PINK       = "FCE4EC"
L_GREEN      = "E8F5E9"
L_ORANGE     = "FFF3E0"
L_TEAL       = "E0F2F1"
L_PURPLE     = "F3E5F5"
L_RED        = "FFEBEE"
L_GOLD       = "FFFDE7"
WHITE        = "FFFFFF"
LIGHT_GREY   = "F5F5F5"
MID_GREY     = "EEEEEE"

def _s(style="thin", color="BFBFBF"):
    return Side(style=style, color=color)

def thin_border(color="BFBFBF"):
    s = _s(color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_border(color="CCCCCC"):
    return Border(bottom=_s(color=color))

def apply_border(ws, r1, c1, r2, c2, color="BFBFBF"):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            ws.cell(r, c).border = thin_border(color)

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def rh(ws, row, h):
    ws.row_dimensions[row].height = h

def mc(ws, r1, c1, r2, c2):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

def title_row(ws, row, text, bg, ncols=10, size=15):
    mc(ws, row, 2, row, ncols)
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(bold=True, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rh(ws, row, 42)

def section_hdr(ws, row, text, bg, ncols=10, size=11):
    mc(ws, row, 2, row, ncols)
    c = ws.cell(row=row, column=2, value=f"  {text}")
    c.font = Font(bold=True, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws, row, 22)

def colored_box(ws, r1, c1, r2, c2, text, bg, fg="000000", bold=False, size=10, align="left"):
    mc(ws, r1, c1, r2, c2)
    c = ws.cell(row=r1, column=c1, value=text)
    c.font = Font(bold=bold, size=size, color=fg)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    for r in range(r1, r2+1):
        rh(ws, r, 20)
    return r2 + 1

def label_value(ws, row, col_l, col_v, label, value, l_bg, v_bg, ncols_v=6):
    mc(ws, row, col_l, row, col_l+1)
    c = ws.cell(row=row, column=col_l, value=label)
    c.font = Font(bold=True, size=10, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=l_bg)
    c.alignment = Alignment(horizontal="left", vertical="center")

    mc(ws, row, col_v, row, col_v+ncols_v-1)
    c = ws.cell(row=row, column=col_v, value=value)
    c.font = Font(size=10)
    c.fill = PatternFill("solid", fgColor=v_bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, 22)

def spacer(ws, row, h=8):
    rh(ws, row, h)
    return row + 1

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 — Eager Story Notes
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "Eager - Story Notes"
set_col_widths(ws1, [2, 4, 18, 18, 18, 18, 18, 18, 18, 18, 2])

title_row(ws1, 1, "★  EAGER by Helen Fox  ★   Unit 4 — Science Fiction   |   Grade 5 English", INDIGO, ncols=10)

row = 3
section_hdr(ws1, row, "ABOUT THE BOOK", INDIGO); row += 1
colored_box(ws1, row, 2, row+2, 10,
    "Eager is a science fiction novel set in the future, where household robots are common. "
    "Professor Ogden Bell creates a special android robot named Eager. Unlike other robots, "
    "Eager thinks for himself, asks questions, shows kindness, and wants to understand human emotions. "
    "He is placed with the Bell family and quickly forms a friendship with Jonquil, the eldest daughter. "
    "The story explores what it truly means to be human — and whether a machine can have feelings.",
    L_INDIGO, size=11); row += 4
row = spacer(ws1, row)

section_hdr(ws1, row, "KEY CHARACTERS", PINK); row += 1

characters = [
    ("Eager",          "Main character — android robot", "Curious, ethical, asks questions, shows kindness",        L_INDIGO),
    ("Jonquil Bell",   "Teenager — befriends Eager",     "Open-minded, treats Eager as a friend, not just a robot", L_PINK),
    ("Fleur",          "Younger sister",                  "Innocent, childlike curiosity about Eager",               L_GREEN),
    ("Gavin",          "Older brother (teenager)",        "Typical teen — a bit dismissive of Eager at first",       L_ORANGE),
    ("Prof. Bell",     "Eager's creator",                 "Scientist, cares about ethics in AI",                     L_TEAL),
    ("LifeCorp robots","Advanced but limited robots",     "Programmed ONLY to serve — cannot think or question",     L_RED),
]

# header
for c_idx, (hdr_text, bg_c) in enumerate(
        [("Character", PINK), ("Role", PINK), ("Key Trait", PINK)], start=2):
    ws1.cell(row=row, column=c_idx*3-4 if c_idx > 2 else 2)
    # simple approach: 3 columns
    pass

mc(ws1, row, 2, row, 3); c = ws1.cell(row=row, column=2, value="Character")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=PINK)
c.alignment = Alignment(horizontal="center", vertical="center"); rh(ws1, row, 20)

mc(ws1, row, 4, row, 5); c = ws1.cell(row=row, column=4, value="Role")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=PINK)
c.alignment = Alignment(horizontal="center", vertical="center")

mc(ws1, row, 6, row, 10); c = ws1.cell(row=row, column=6, value="Key Trait / Why Important")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=PINK)
c.alignment = Alignment(horizontal="center", vertical="center")
row += 1

for name, role, trait, bg in characters:
    mc(ws1, row, 2, row, 3); c = ws1.cell(row=row, column=2, value=name)
    c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws1, row, 4, row, 5); c = ws1.cell(row=row, column=4, value=role)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws1, row, 6, row, 10); c = ws1.cell(row=row, column=6, value=trait)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws1, row, 24); row += 1

row = spacer(ws1, row)

# Key Themes
section_hdr(ws1, row, "★  KEY THEMES  ★", GOLD); row += 1
themes = [
    ("What makes us human?",         "Eager thinks, feels and questions — just like humans do.", L_GOLD),
    ("Can machines have feelings?",   "Eager shows care and kindness — goes beyond his programming.", L_GOLD),
    ("Importance of asking questions","Eager's curiosity makes him special; LifeCorp robots never question.", L_GOLD),
    ("Technology & Ethics",           "Prof. Bell worries about creating AI that is ethical, not just useful.", L_GOLD),
]
for theme, explain, bg in themes:
    mc(ws1, row, 2, row, 4); c = ws1.cell(row=row, column=2, value=f"★  {theme}")
    c.font = Font(bold=True, size=10, color=GOLD); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")

    mc(ws1, row, 5, row, 10); c = ws1.cell(row=row, column=5, value=explain)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws1, row, 24); row += 1

row = spacer(ws1, row)

# Science Fiction features
section_hdr(ws1, row, "SCIENCE FICTION FEATURES in Eager", TEAL); row += 1
sf_features = [
    "Robots living in family homes as household helpers",
    "Advanced AI that can think, feel and make ethical decisions",
    "LifeCorp — a corporation that mass-produces robots",
    "Futuristic technology that is part of everyday life",
    "Humans and robots interacting as near-equals",
]
for feat in sf_features:
    mc(ws1, row, 2, row, 10); c = ws1.cell(row=row, column=2, value=f"  ✓  {feat}")
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=L_TEAL)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws1, row, 22); row += 1

row = spacer(ws1, row)

# Registers
section_hdr(ws1, row, "REGISTERS IN DIALOGUE — Formal vs Informal", ORANGE); row += 1
mc(ws1, row, 2, row, 5); c = ws1.cell(row=row, column=2, value="FORMAL Register")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=ORANGE)
c.alignment = Alignment(horizontal="center", vertical="center"); rh(ws1, row, 20)

mc(ws1, row, 6, row, 10); c = ws1.cell(row=row, column=6, value="INFORMAL Register")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=GREEN)
c.alignment = Alignment(horizontal="center", vertical="center"); row += 1

rows_reg = [
    ("Used with: strangers, teachers, authority figures", "Used with: friends, family, close companions"),
    ("Polite, complete sentences, no contractions", "Casual, contractions OK, shorter sentences"),
    ('Example: "Good morning, Professor. I would be happy to assist you."', 'Example: "Hey! That\'s so cool, Eager! Can you do it again?"'),
    ('Example: "I am afraid I do not understand your request."', 'Example: "I dunno what you mean!"'),
]
for f, inf in rows_reg:
    mc(ws1, row, 2, row, 5); c = ws1.cell(row=row, column=2, value=f)
    c.font = Font(size=10, italic=("Example" in f)); c.fill = PatternFill("solid", fgColor=L_ORANGE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws1, row, 6, row, 10); c = ws1.cell(row=row, column=6, value=inf)
    c.font = Font(size=10, italic=("Example" in inf)); c.fill = PatternFill("solid", fgColor=L_GREEN)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws1, row, 28); row += 1

apply_border(ws1, 1, 2, row-1, 10)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 — Pomegranate Poem Analysis
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Pomegranate - Poem Analysis")
set_col_widths(ws2, [2, 4, 18, 18, 18, 18, 18, 18, 18, 18, 2])

title_row(ws2, 1, "★  HOW TO CUT A POMEGRANATE  by Moniza Alvi  ★   Unit 6 — Poetry", PINK, ncols=10)

row = 3
# Quick Recall box
mc(ws2, row, 2, row+3, 10)
c = ws2.cell(row=row, column=2,
    value="QUICK RECALL  ★\n"
          "• Poet: Moniza Alvi   • Theme: Memory, identity, home, heritage\n"
          "• First 2 verses = FATHER's perspective (teaching how to cut)\n"
          "• Rest of poem = NARRATOR's (poet's own) perspective\n"
          "• 'It will weep blood' = personification — juice spills like tears when cut\n"
          "• Words for RED: blood, garnet, ruby, crimson  →  all intensify beauty and value")
c.font = Font(bold=True, size=10, color=PINK)
c.fill = PatternFill("solid", fgColor=L_PINK)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for r in range(row, row+4):
    rh(ws2, r, 22)
row += 5; row = spacer(ws2, row)

section_hdr(ws2, row, "POEM SUMMARY", PINK); row += 1
colored_box(ws2, row, 2, row+2, 10,
    "The poem describes how a father teaches his daughter to cut open a pomegranate. "
    "He tells her 'Never cut a pomegranate' — meaning: open it gently, with respect. "
    "Later, the narrator (now grown) remembers cutting one herself. The juice stained her fingers and mouth. "
    "The pomegranate becomes a symbol of her cultural roots and homeland — it reminds her of 'a different home'. "
    "The poem celebrates heritage, memory and the beauty of small, everyday things.",
    L_PINK, size=11); row += 4
row = spacer(ws2, row)

# Figurative Language table
section_hdr(ws2, row, "FIGURATIVE LANGUAGE IN THE POEM", PINK); row += 1

fig_data = [
    ("METAPHOR", INDIGO, L_INDIGO, [
        '"Each seed a jewel"  →  Seeds compared to jewels; shows their preciousness',
        '"The juice tasted of gardens"  →  Juice compared to gardens; rich and lush',
        '"This is a magic fruit"  →  Fruit compared to magic; extraordinary',
        '"Separate one crystal"  →  Seed compared to a crystal; precious, clear',
        '"Inside is whole universe"  →  Inside compared to a universe; vast and wonderful',
        '"More precious than garnets"  →  Compared to gems; emphasises value',
        'Last line: pomegranate compared to home  →  Symbol of belonging and heritage',
    ]),
    ("PERSONIFICATION", PINK, L_PINK, [
        '"It will weep blood"  →  Pomegranate described as crying; juice = tears/blood',
        '"Pomegranate reminds me"  →  Human quality of remembering given to a fruit',
        '"Treat it delicately with respect"  →  Fruit treated as if it were a living being',
    ]),
    ("REPETITION", TEAL, L_TEAL, [
        '"Never cut... Never cut"  →  Repeated for emphasis and rhythm',
        '"Never... never"  →  Reinforces the instruction with urgency',
        '"Each fruit... each seed"  →  Stresses every individual part matters',
        '"More precious... more lustrous"  →  Builds up the description',
    ]),
    ("ALLITERATION", GREEN, L_GREEN, [
        '"will weep"  →  Repetition of W sound',
        '"to tumble"  →  Repetition of T sound',
        '"Just slit"  →  Repetition of S sound',
        '"My fingers and my mouth"  →  Repetition of M sound',
    ]),
    ("SIMILE", ORANGE, L_ORANGE, [
        '"lit as if from inside"  →  Seeds compared to something lit from within; glowing',
    ]),
]

for device, hdr_bg, cell_bg, examples in fig_data:
    mc(ws2, row, 2, row, 10); c = ws2.cell(row=row, column=2, value=f"  {device}")
    c.font = Font(bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=hdr_bg)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws2, row, 22); row += 1

    for ex in examples:
        mc(ws2, row, 2, row, 10); c = ws2.cell(row=row, column=2, value=f"    • {ex}")
        c.font = Font(size=10, italic=True)
        c.fill = PatternFill("solid", fgColor=cell_bg)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        rh(ws2, row, 24); row += 1
    row = spacer(ws2, row, 6)

# Words for red
section_hdr(ws2, row, "WORDS FOR 'RED' IN THE POEM", RED); row += 1
mc(ws2, row, 2, row+1, 10)
c = ws2.cell(row=row, column=2,
    value="blood  |  garnet  |  ruby  |  crimson\n"
          "These words INTENSIFY the importance, beauty and value of the colour red — making the pomegranate seem precious, alive and deeply meaningful.")
c.font = Font(bold=True, size=11, color=RED)
c.fill = PatternFill("solid", fgColor=L_RED)
c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
rh(ws2, row, 22); rh(ws2, row+1, 22); row += 3

apply_border(ws2, 1, 2, row-1, 10)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 — Figurative Language
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Figurative Language")
set_col_widths(ws3, [2, 4, 20, 20, 20, 20, 10, 2])

title_row(ws3, 1, "★  FIGURATIVE LANGUAGE  ★  Definitions, Examples & Tips", PURPLE, ncols=7)

row = 3
# Definition banner
mc(ws3, row, 2, row, 7)
c = ws3.cell(row=row, column=2,
    value="DEFINITION: Figurative language is when writers use words in a creative way "
          "to compare, exaggerate, or give human qualities to things. It makes writing more interesting and powerful.")
c.font = Font(bold=True, size=10)
c.fill = PatternFill("solid", fgColor=L_PURPLE)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws3, row, 36); row += 2

devices = [
    ("SIMILE", INDIGO, L_INDIGO,
     "A comparison using 'like' or 'as'",
     '"lit as if from inside" (Pomegranate poem)',
     '"She is as brave as a lion."',
     '"He runs like the wind."',
     "IDENTIFY TIP: Look for the words LIKE or AS in the sentence.",
     "MISTAKE: Don't call it a metaphor just because it compares two things — if it uses 'like' or 'as', it's a SIMILE."),

    ("METAPHOR", PINK, L_PINK,
     "A direct comparison WITHOUT using 'like' or 'as'",
     '"Each seed a jewel" (Pomegranate poem)',
     '"The world is a stage."',
     '"Time is money."',
     "IDENTIFY TIP: It says one thing IS another thing — no 'like' or 'as'.",
     "MISTAKE: Don't confuse with simile. Metaphor = direct. Simile = uses like/as."),

    ("PERSONIFICATION", TEAL, L_TEAL,
     "Giving human qualities to non-human things",
     '"It will weep blood" (Pomegranate poem)',
     '"The wind whispered through the trees."',
     '"The angry clouds marched across the sky."',
     "IDENTIFY TIP: Ask — is a non-human thing doing something only humans do?",
     "MISTAKE: Don't confuse with metaphor. Personification specifically gives HUMAN qualities."),

    ("ALLITERATION", GREEN, L_GREEN,
     "Repetition of the same consonant sound at the START of nearby words",
     '"will weep" / "to tumble" / "Just slit" (Pomegranate poem)',
     '"Peter Piper picked a peck of pickled peppers."',
     '"Coca-Cola" / "Dunkin\' Donuts" (brand names)',
     "IDENTIFY TIP: Say the sentence aloud — do you hear the same sound repeating?",
     "MISTAKE: It must be the STARTING sound, not just the same letter anywhere."),

    ("REPETITION", ORANGE, L_ORANGE,
     "Using the same word or phrase again deliberately for effect",
     '"Never cut... Never cut" (Pomegranate poem)',
     '"And miles to go before I sleep, / and miles to go before I sleep."',
     '"Work hard, work hard, work hard and you will succeed."',
     "IDENTIFY TIP: Look for exact words/phrases used more than once on purpose.",
     "MISTAKE: Accidental repetition is NOT a figure of speech — it must be deliberate."),
]

for device, hdr_bg, cell_bg, defn, ex_poem, ex1, ex2, tip, mistake in devices:
    mc(ws3, row, 2, row, 7); c = ws3.cell(row=row, column=2, value=f"  {device}")
    c.font = Font(bold=True, size=12, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=hdr_bg)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws3, row, 22); row += 1

    rows_data = [
        (f"Definition: {defn}", cell_bg, False),
        (f"From poem:  {ex_poem}", cell_bg, True),
        (f"Example 1:  {ex1}", cell_bg, True),
        (f"Example 2:  {ex2}", cell_bg, True),
        (f"★ {tip}", L_GOLD, False),
        (f"✗ AVOID: {mistake}", L_RED, False),
    ]
    for text, bg, italic in rows_data:
        mc(ws3, row, 2, row, 7); c = ws3.cell(row=row, column=2, value=f"    {text}")
        c.font = Font(size=10, italic=italic)
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        rh(ws3, row, 24); row += 1
    row = spacer(ws3, row, 10)

apply_border(ws3, 1, 2, row-1, 7)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4 — Compound Adjectives
# ═══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Compound Adjectives")
set_col_widths(ws4, [2, 4, 25, 25, 25, 20, 2])

title_row(ws4, 1, "★  COMPOUND ADJECTIVES  ★  Definition, Types & Rules", TEAL, ncols=6)

row = 3
# Definition
mc(ws4, row, 2, row+1, 6)
c = ws4.cell(row=row, column=2,
    value="DEFINITION: A compound adjective is an adjective made up of TWO or MORE words "
          "joined together by a HYPHEN (-) to describe a noun.\n"
          "KEY RULE: Always use a hyphen when the compound adjective comes BEFORE the noun.")
c.font = Font(bold=True, size=11)
c.fill = PatternFill("solid", fgColor=L_TEAL)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
rh(ws4, row, 22); rh(ws4, row+1, 22); row += 3; row = spacer(ws4, row)

# Types table
section_hdr(ws4, row, "THREE TYPES OF COMPOUND ADJECTIVES", TEAL, ncols=6); row += 1

# header
for col, (txt, bg) in enumerate(
        [("Type", TEAL), ("How it's formed", TEAL), ("Examples", TEAL)], start=2):
    mc(ws4, row, col*2-2, row, col*2-1) if col > 2 else None
    ws4.cell(row=row, column=[2, 4, 6][col-2], value=txt).font = Font(bold=True, size=10, color="FFFFFF")
    ws4.cell(row=row, column=[2, 4, 6][col-2]).fill = PatternFill("solid", fgColor=bg)
    ws4.cell(row=row, column=[2, 4, 6][col-2]).alignment = Alignment(horizontal="center", vertical="center")
rh(ws4, row, 20); row += 1

type_rows = [
    ("Number-based", "Number + noun or time word", "five-year-old child\ntwo-storey building\nten-minute break", L_TEAL),
    ("Participle-based", "Adverb + past/present participle", "well-dressed man\nbrightly-lit room\nquick-thinking student", L_TEAL),
    ("General / Hyphenated", "Any two words describing together", "world-famous singer\nold-fashioned dress\nkind-hearted woman", L_TEAL),
]
for t, formed, examples, bg in type_rows:
    mc(ws4, row, 2, row, 3); c = ws4.cell(row=row, column=2, value=t)
    c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws4, row, 4, row, 5); c = ws4.cell(row=row, column=4, value=formed)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws4, row, 6, row, 6); c = ws4.cell(row=row, column=6, value=examples)
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws4, row, 50); row += 1

row = spacer(ws4, row)

# More examples
section_hdr(ws4, row, "MORE EXAMPLES — Sentences", TEAL, ncols=6); row += 1
sentences = [
    "The quick-thinking boy solved the puzzle in seconds.",
    "She wore a brightly-coloured dress at the party.",
    "We saw a snow-covered mountain in Kashmir.",
    "He bought a time-saving gadget from the shop.",
    "The kind-hearted woman helped the poor children.",
]
for s in sentences:
    mc(ws4, row, 2, row, 6); c = ws4.cell(row=row, column=2, value=f"  ✓  {s}")
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=L_TEAL)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws4, row, 22); row += 1

row = spacer(ws4, row)

# Common Errors
section_hdr(ws4, row, "COMMON ERRORS — Fix with a Hyphen!", RED, ncols=6); row += 1
errors = [
    ("We went on a three day trip.  ✗", "We went on a three-day trip.  ✓"),
    ("She is a well known author.  ✗", "She is a well-known author.  ✓"),
    ("It was a last minute decision.  ✗", "It was a last-minute decision.  ✓"),
]
for wrong, right in errors:
    mc(ws4, row, 2, row, 3); c = ws4.cell(row=row, column=2, value=wrong)
    c.font = Font(size=10, color=RED); c.fill = PatternFill("solid", fgColor=L_RED)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws4, row, 24)

    mc(ws4, row, 4, row, 6); c = ws4.cell(row=row, column=4, value=right)
    c.font = Font(size=10, bold=True, color=GREEN); c.fill = PatternFill("solid", fgColor=L_GREEN)
    c.alignment = Alignment(horizontal="left", vertical="center"); row += 1

row = spacer(ws4, row)
mc(ws4, row, 2, row+1, 6)
c = ws4.cell(row=row, column=2,
    value="★ EXAM TIP: When you see two words describing a noun together — always check if they need a hyphen!\n"
          "If the compound adjective comes BEFORE the noun, use a hyphen. If it comes after, usually no hyphen needed.")
c.font = Font(bold=True, size=10, color=GOLD)
c.fill = PatternFill("solid", fgColor=L_GOLD)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
rh(ws4, row, 22); rh(ws4, row+1, 22); row += 3
apply_border(ws4, 1, 2, row-1, 6)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5 — Punctuation Rules
# ═══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Punctuation Rules")
set_col_widths(ws5, [2, 4, 10, 25, 30, 25, 2])

title_row(ws5, 1, "★  PUNCTUATION RULES  ★  The 5 Main Marks + Dialogue Rules", ORANGE, ncols=6)

row = 3
section_hdr(ws5, row, "THE 5 MAIN PUNCTUATION MARKS", ORANGE, ncols=6); row += 1

# Header row
for col, txt in [(2,"Symbol"),(3,"Name"),(4,"Use"),(5,"Example")]:
    ws5.cell(row=row, column=col, value=txt).font = Font(bold=True, size=10, color="FFFFFF")
    ws5.cell(row=row, column=col).fill = PatternFill("solid", fgColor=ORANGE)
    ws5.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")
rh(ws5, row, 20); row += 1

punct_data = [
    (".", "Full Stop", "To end a statement sentence.", "I love reading books.", L_ORANGE),
    (",", "Comma", "To separate items in a list or to pause within a sentence.", "I bought apples, bananas and mangoes.", L_ORANGE),
    ("?", "Question Mark", "To end a question.", "Where are you going?", L_ORANGE),
    ("!", "Exclamation Mark", "To show surprise, excitement or strong emotion.", "Wow! That's amazing!", L_ORANGE),
    ('"  "', "Quotation Marks", "To show the EXACT words someone said (direct speech).", 'She said, "Let\'s play outside."', L_ORANGE),
]
for sym, name, use, ex, bg in punct_data:
    ws5.cell(row=row, column=2, value=sym).font = Font(bold=True, size=14)
    ws5.cell(row=row, column=2).fill = PatternFill("solid", fgColor=bg)
    ws5.cell(row=row, column=2).alignment = Alignment(horizontal="center", vertical="center")

    ws5.cell(row=row, column=3, value=name).font = Font(bold=True, size=10)
    ws5.cell(row=row, column=3).fill = PatternFill("solid", fgColor=bg)
    ws5.cell(row=row, column=3).alignment = Alignment(horizontal="left", vertical="center")

    mc(ws5, row, 4, row, 4); c = ws5.cell(row=row, column=4, value=use)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    mc(ws5, row, 5, row, 6); c = ws5.cell(row=row, column=5, value=ex)
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws5, row, 30); row += 1

row = spacer(ws5, row)

# Dialogue rules
section_hdr(ws5, row, "DIRECT SPEECH (DIALOGUE) PUNCTUATION RULES", ORANGE, ncols=6); row += 1
dlg_rules = [
    ('1. Put the EXACT words inside quotation marks: "..."', L_ORANGE),
    ('2. Begin the spoken words with a CAPITAL letter.', L_ORANGE),
    ('3. Put a COMMA before the opening quote (if the speaker tag comes first).', L_ORANGE),
    ('4. The full stop / question mark / exclamation mark goes INSIDE the closing quote.', L_ORANGE),
    ('Correct:   The teacher said, "Please open your books."', L_GOLD),
    ('Correct:   "I am ready!" said Aarav.', L_GOLD),
    ('Correct:   "Why are you late?" asked the principal.', L_GOLD),
]
for rule, bg in dlg_rules:
    mc(ws5, row, 2, row, 6); c = ws5.cell(row=row, column=2, value=f"  {rule}")
    c.font = Font(size=10, italic=("Correct" in rule))
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws5, row, 26); row += 1

row = spacer(ws5, row)

# Grandma example
mc(ws5, row, 2, row+2, 6)
c = ws5.cell(row=row, column=2,
    value='★ FAMOUS EXAMPLE — the comma saves Grandma!\n'
          '"Let\'s eat, Grandma!"  ✓  — Grandma is invited to eat.\n'
          '"Let\'s eat Grandma!"  ✗  — We are going to eat Grandma! (Terrible!)')
c.font = Font(bold=True, size=10, color=PINK)
c.fill = PatternFill("solid", fgColor=L_PINK)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for r in range(row, row+3):
    rh(ws5, r, 22)
row += 4
apply_border(ws5, 1, 2, row-1, 6)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 6 — Homophones
# ═══════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("Homophones")
set_col_widths(ws6, [2, 4, 15, 30, 15, 30, 2])

title_row(ws6, 1, "★  HOMOPHONES  ★  Words that sound the same but mean different things", RED, ncols=6)

row = 3
mc(ws6, row, 2, row, 6)
c = ws6.cell(row=row, column=2,
    value="★ EXAM TIP: Homophones sound alike but are spelled differently and have different meanings. "
          "Always check the MEANING to choose the correct one!")
c.font = Font(bold=True, size=10, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=RED)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws6, row, 30); row += 2

# Column headers
for col, txt in [(2,"Word 1"),(3,"Example Sentence"),(4,"Word 2"),(5,"Example Sentence")]:
    ws6.cell(row=row, column=col, value=txt).font = Font(bold=True, size=10, color="FFFFFF")
    ws6.cell(row=row, column=col).fill = PatternFill("solid", fgColor=RED)
    ws6.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")
rh(ws6, row, 20); row += 1

homophones = [
    ("their","That is their house.", "there","Put the book over there.", "they're","They're going to the park."),
    ("your","Is this your pencil?", "you're","You're doing a great job!", None, None),
    ("its","The dog wagged its tail.", "it's","It's raining outside.", None, None),
    ("to","I went to school.", "too","I want to come too!", "two","I have two cats."),
    ("hear","I can hear music.", "here","Come here, please.", None, None),
    ("knew","I knew the answer.", "new","She wore a new dress.", None, None),
    ("write","Please write your name.", "right","Turn right at the corner.", None, None),
    ("where","Where is my bag?", "wear","She likes to wear red.", "were","They were happy."),
    ("know","I know the answer.", "no","No, thank you.", None, None),
    ("sea","We swam in the sea.", "see","I can see the stars.", None, None),
    ("weak","The tea is too weak.", "week","We have one week left.", None, None),
    ("sun","The sun is bright.", "son","She has a son named Arjun.", None, None),
    ("flower","The flower is pink.", "flour","Add flour to the dough.", None, None),
    ("hole","There is a hole in the wall.", "whole","I ate the whole pizza.", None, None),
    ("meet","Let's meet at noon.", "meat","He doesn't eat meat.", None, None),
]

colors_alt = [L_RED, L_PINK]
for i, row_data in enumerate(homophones):
    bg = colors_alt[i % 2]
    w1, e1, w2, e2 = row_data[0], row_data[1], row_data[2], row_data[3]
    w3, e3 = (row_data[4], row_data[5]) if len(row_data) > 4 else (None, None)

    ws6.cell(row=row, column=2, value=w1).font = Font(bold=True, size=10)
    ws6.cell(row=row, column=2).fill = PatternFill("solid", fgColor=bg)
    ws6.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="center")

    ws6.cell(row=row, column=3, value=e1).font = Font(size=10, italic=True)
    ws6.cell(row=row, column=3).fill = PatternFill("solid", fgColor=bg)
    ws6.cell(row=row, column=3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    display_w2 = w2 or ""
    display_e2 = e2 or ""
    if w3:
        display_w2 = f"{w2} / {w3}"
        display_e2 = f"{e2}  |  {e3}"

    ws6.cell(row=row, column=4, value=display_w2).font = Font(bold=True, size=10)
    ws6.cell(row=row, column=4).fill = PatternFill("solid", fgColor=bg)
    ws6.cell(row=row, column=4).alignment = Alignment(horizontal="left", vertical="center")

    ws6.cell(row=row, column=5, value=display_e2).font = Font(size=10, italic=True)
    ws6.cell(row=row, column=5).fill = PatternFill("solid", fgColor=bg)
    ws6.cell(row=row, column=5).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    rh(ws6, row, 26); row += 1

apply_border(ws6, 1, 2, row-1, 6)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 7 — Poetry Writing Tips
# ═══════════════════════════════════════════════════════════════════════════════
ws7 = wb.create_sheet("Poetry Writing Tips")
set_col_widths(ws7, [2, 4, 55, 30, 2])

title_row(ws7, 1, "★  POETRY WRITING TIPS  ★  How to Write a Great Poem", GOLD, ncols=4)

row = 3
tips_sections = [
    ("WHAT MAKES A GOOD POEM?", GOLD, [
        "✓ Strong imagery — paint a picture with words",
        "✓ Figurative language — simile, metaphor, personification, alliteration, repetition",
        "✓ Sensory language — sight, sound, taste, smell, touch",
        "✓ Emotion — make the reader FEEL something",
        "✓ Structure — organise into stanzas (verses); each stanza has one main idea",
        "✓ Word choice — use precise, interesting words (not just 'nice' or 'good')",
    ]),
    ("STRUCTURE", TEAL, [
        "• A poem is divided into STANZAS (groups of lines)",
        "• FREE VERSE poems do NOT rhyme — but still use rhythm and imagery",
        "• RHYMING poems follow a pattern (AABB, ABAB etc.)",
        "• The poem 'How to Cut a Pomegranate' is FREE VERSE — it uses imagery instead of rhyme",
        "• Your poem can be free verse — focus on figurative language, not forced rhyme",
    ]),
    ("WRITING ABOUT A FOOD — CHECKLIST", PINK, [
        "□ What does it LOOK like? (colour, shape, texture)",
        "□ What does it TASTE like? (sweet, sour, spicy, rich…)",
        "□ What does it SMELL like?",
        "□ What does it REMIND you of? (a person, a place, a memory)",
        "□ Use at least TWO metaphors",
        "□ Use ONE personification",
        "□ Use ONE alliteration or repetition",
        "□ Organise into at least 2 stanzas",
        "□ Give it an interesting title",
    ]),
]

for section_title, hdr_bg, points in tips_sections:
    section_hdr(ws7, row, section_title, hdr_bg, ncols=4); row += 1
    for pt in points:
        mc(ws7, row, 2, row, 4); c = ws7.cell(row=row, column=2, value=f"  {pt}")
        c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=L_GOLD)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws7, row, 24); row += 1
    row = spacer(ws7, row)

# Example stanza
section_hdr(ws7, row, "EXAMPLE FIRST STANZA — Poem about a Mango", ORANGE, ncols=4); row += 1
mc(ws7, row, 2, row+5, 4)
c = ws7.cell(row=row, column=2,
    value='The mango is a golden sun,\nWarm and heavy in my hand.\nIts skin, a rough-edged kingdom,\nHides a world of sweetness within.\n\nIt weeps amber tears when cut,\nReminding me of summer afternoons,\nWhen grandma\'s kitchen sang with the scent\nOf mangoes, more precious than gold.')
c.font = Font(size=11, italic=True, color=ORANGE)
c.fill = PatternFill("solid", fgColor=L_ORANGE)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for r in range(row, row+6):
    rh(ws7, r, 22)
row += 8

mc(ws7, row, 2, row+1, 4)
c = ws7.cell(row=row, column=2,
    value="SPOT THE DEVICES in the example above:\n"
          "Metaphors: 'golden sun', 'rough-edged kingdom', 'more precious than gold'   |   "
          "Personification: 'weeps amber tears', 'kitchen sang'   |   "
          "Alliteration: 'summer...sang...scent'   |   Sensory: sight, touch, taste, smell")
c.font = Font(size=10, bold=True, color=TEAL)
c.fill = PatternFill("solid", fgColor=L_TEAL)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
rh(ws7, row, 22); rh(ws7, row+1, 22); row += 3

apply_border(ws7, 1, 2, row-1, 4)

wb.save("/Users/gchauhan/Downloads/Grade 5/Grade5_English_Vol2_Revision_Notes.xlsx")
print("Done: Grade5_English_Vol2_Revision_Notes.xlsx")
