from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

INDIGO     = "3949AB"
PINK       = "AD1457"
GREEN      = "2E7D32"
ORANGE     = "E65100"
TEAL       = "00695C"
PURPLE     = "6A1B9A"
RED        = "B71C1C"
GOLD       = "F57F17"
L_INDIGO   = "E8EAF6"
L_PINK     = "FCE4EC"
L_GREEN    = "E8F5E9"
L_ORANGE   = "FFF3E0"
L_TEAL     = "E0F2F1"
L_PURPLE   = "F3E5F5"
L_GOLD     = "FFFDE7"
L_RED      = "FFEBEE"
WHITE      = "FFFFFF"

def _s(color="BFBFBF"):
    return Side(style="thin", color=color)

def thin_border():
    s = _s()
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_only():
    return Border(bottom=_s("CCCCCC"))

def apply_border(ws, r1, c1, r2, c2):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            ws.cell(r, c).border = thin_border()

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def rh(ws, row, h):
    ws.row_dimensions[row].height = h

def mc(ws, r1, c1, r2, c2):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

def title_cell(ws, row, text, bg, ncols=9, size=13):
    mc(ws, row, 2, row, ncols)
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(bold=True, size=size, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rh(ws, row, 40)

def section_hdr(ws, row, text, bg, ncols=9):
    mc(ws, row, 2, row, ncols)
    c = ws.cell(row=row, column=2, value=f"  {text}")
    c.font = Font(bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")
    rh(ws, row, 22)

def q_block(ws, row, qnum, qtext, bg, height=55, ncols=9):
    mc(ws, row, 2, row, ncols)
    c = ws.cell(row=row, column=2, value=f"Q{qnum}.  {qtext}")
    c.font = Font(bold=True, size=10)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, height)
    return row + 1

def ans_lines(ws, row, n=3, ncols=9):
    for _ in range(n):
        mc(ws, row, 2, row, ncols)
        c = ws.cell(row=row, column=2, value="")
        c.fill = PatternFill("solid", fgColor=L_GOLD)
        c.border = bottom_only()
        rh(ws, row, 22)
        row += 1
    return row

def spacer(ws, row, h=8):
    rh(ws, row, h)
    return row + 1


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 — Section A: Reading Comprehension (10M)
# ═══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "A - Reading Comp (10M)"
set_col_widths(ws1, [2, 4, 55, 20, 10, 10, 10, 10, 10, 2])

title_cell(ws1, 1,
    "Empyrean School  |  Grade 5  |  ENGLISH  |  Volume 2 Revision Worksheet", INDIGO)

row = 3
section_hdr(ws1, row, "SECTION A — Reading Comprehension  [10 Marks]", INDIGO); row += 1

# Passage
PASSAGE = (
    "NOVA AND THE LIBRARY\n\n"
    "Nova was not an ordinary library assistant. While other robots in the school simply "
    "fetched books when students asked, Nova did something unexpected — it asked questions.\n\n"
    "One morning, Nova approached Class 5B with a trolley of books. 'Good morning,' it said "
    "politely. 'I have brought the books you requested. However, I noticed that all the "
    "books are about adventures in faraway places. May I ask — are you all searching for something?'\n\n"
    "The students stared. Robots were not supposed to wonder about things. Mrs. Sharma, "
    "the librarian, looked up from her desk with raised eyebrows.\n\n"
    "Priya, who sat in the front row, was the first to respond. 'We are doing a project on "
    "journeys,' she said. 'But not just physical journeys — emotional ones too.'\n\n"
    "'Emotional journeys,' Nova repeated slowly, as if tasting the words. 'I do not fully "
    "understand feelings. But I would like to learn. Would you teach me?'\n\n"
    "The class was silent for a moment. Then, one by one, they smiled. For the first time, "
    "a robot had asked them for something — not a command, not a request, but a wish to understand."
)

mc(ws1, row, 2, row+15, 9)
c = ws1.cell(row=row, column=2, value=PASSAGE)
c.font = Font(size=10)
c.fill = PatternFill("solid", fgColor=L_INDIGO)
c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
for r in range(row, row+16):
    rh(ws1, r, 20)
row += 17; row = spacer(ws1, row)

section_hdr(ws1, row, "Answer the following questions.", INDIGO); row += 1

qs_a = [
    # (qnum, text, lines, bg)
    (1,  "What is Nova's job at the school?",                                                                          2, L_INDIGO),
    (2,  "What did Nova do that was different from other robots?",                                                     2, WHITE),
    (3,  "What was Class 5B's project about?",                                                                         2, L_INDIGO),
    (4,  "What did Nova ask the students to teach it?",                                                                2, WHITE),
    (5,  "Why do you think the students stared when Nova asked a question?",                                           3, L_INDIGO),
    (6,  "Nova said it was 'tasting the words'. What do you think this tells us about Nova?",                          3, WHITE),
    (7,  "Why do you think the class smiled at the end? What does this suggest about Nova?",                           3, L_INDIGO),
    (8,  "Find a word in the passage that means 'went towards someone'.",                                              2, WHITE),
    (9,  "What does the word 'unexpected' (paragraph 1) tell us about Nova's behaviour?",                              2, L_INDIGO),
    (10, "Suggest a suitable title for this passage other than 'Nova and the Library'. Explain your choice.",          3, WHITE),
]

for qnum, qtext, lines, bg in qs_a:
    row = q_block(ws1, row, qnum, qtext, bg)
    row = ans_lines(ws1, row, lines)
    row = spacer(ws1, row, 5)

apply_border(ws1, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 — Section B: Literature (6M)
# ═══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("B - Literature (6M)")
set_col_widths(ws2, [2, 4, 55, 20, 10, 10, 10, 10, 10, 2])

title_cell(ws2, 1,
    "Empyrean School  |  Grade 5  |  ENGLISH  |  Section B — Literature  [6 Marks]", PINK)

row = 3
section_hdr(ws2, row,
    "PART 1: How to Cut a Pomegranate  by Moniza Alvi  [3 Marks]", PINK); row += 1

poem_qs = [
    (1, 'The poem says: "It will weep blood."\n'
        '(a) What does this line mean in simple words?\n'
        '(b) Name the figure of speech used here and explain why the poet chose this image.',
        4, L_PINK),
    (2, 'The poet uses these words to describe the colour red: garnet, ruby, crimson, blood.\n'
        '(a) What do all these words have in common?\n'
        '(b) What effect does using these words create in the poem?',
        4, WHITE),
    (3, 'The poem has two different perspectives (points of view).\n'
        '(a) Whose perspective is shown in the FIRST two verses of the poem?\n'
        '(b) Whose perspective takes over in the rest of the poem? How does the tone change?',
        4, L_PINK),
]

for qnum, qtext, lines, bg in poem_qs:
    row = q_block(ws2, row, qnum, qtext, bg, height=65)
    row = ans_lines(ws2, row, lines)
    row = spacer(ws2, row, 6)

row = spacer(ws2, row)
section_hdr(ws2, row,
    "PART 2: Eager by Helen Fox  [3 Marks]", INDIGO); row += 1

eager_qs = [
    (4, 'How is Eager different from other robots like the LifeCorp models?\n'
        'Give TWO specific differences.',
        4, L_INDIGO),
    (5, 'Science fiction stories are set in a world that is different from ours.\n'
        'Identify TWO science fiction features from the story Eager.',
        3, WHITE),
    (6, 'What are "registers" in dialogue? Give ONE example of FORMAL language and ONE example '
        'of INFORMAL language that might be used in the story Eager. Explain when each is used.',
        5, L_INDIGO),
]

for qnum, qtext, lines, bg in eager_qs:
    row = q_block(ws2, row, qnum, qtext, bg, height=65)
    row = ans_lines(ws2, row, lines)
    row = spacer(ws2, row, 6)

apply_border(ws2, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 — Section C: Grammar (7M)
# ═══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("C - Grammar (7M)")
set_col_widths(ws3, [2, 4, 55, 20, 10, 10, 10, 10, 10, 2])

title_cell(ws3, 1,
    "Empyrean School  |  Grade 5  |  ENGLISH  |  Section C — Grammar  [7 Marks]", TEAL)

row = 3
section_hdr(ws3, row, "PART 1: Figurative Language  [3 Marks]", PURPLE); row += 1

# C1 — identify
mc(ws3, row, 2, row, 9)
c = ws3.cell(row=row, column=2,
    value="C1.  Identify the figure of speech in each sentence.  (1 mark each)")
c.font = Font(bold=True, size=10)
c.fill = PatternFill("solid", fgColor=L_PURPLE)
c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws3, row, 22); row += 1

id_qs = [
    ("The old door creaked as it slowly opened.",       "Personification / Onomatopoeia"),
    ("Her voice was as sweet as honey.",                "Simile"),
    ("The classroom was a zoo during the celebration.", "Metaphor"),
]
for i, (sent, _ans) in enumerate(id_qs, 1):
    mc(ws3, row, 2, row, 9)
    c = ws3.cell(row=row, column=2,
        value=f"  {i}. {sent}\n     Figure of speech: _________________________________")
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=L_PURPLE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws3, row, 36); row += 1
    row = spacer(ws3, row, 5)

row = spacer(ws3, row)

# C2 — interpret
mc(ws3, row, 2, row, 9)
c = ws3.cell(row=row, column=2,
    value="C2.  Explain the meaning of each expression. Do NOT interpret it literally.  (1 mark each)")
c.font = Font(bold=True, size=10)
c.fill = PatternFill("solid", fgColor=L_PURPLE)
c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws3, row, 22); row += 1

interp_qs = [
    ("He has a heart of gold.",            "He is very kind and generous."),
    ("The news spread like wildfire.",     "The news spread very quickly everywhere."),
]
for i, (expr, _ans) in enumerate(interp_qs, 1):
    mc(ws3, row, 2, row, 9)
    c = ws3.cell(row=row, column=2, value=f"  {i}. \"{expr}\"\n     Meaning: ________________________________________________")
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=L_PURPLE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws3, row, 38); row += 1
    row = spacer(ws3, row, 5)

row = spacer(ws3, row)
section_hdr(ws3, row, "PART 2: Compound Adjectives  [2 Marks]", TEAL); row += 1

# C3 — fill in
mc(ws3, row, 2, row, 9)
c = ws3.cell(row=row, column=2,
    value="C3.  Fill in the blank with a suitable compound adjective from the word bank.\n"
          "Word bank:  ( record-breaking  /  well-known  /  five-year-old  /  open-minded )")
c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=L_TEAL)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws3, row, 36); row += 1

fill_qs = [
    ("The _______________________ athlete won three gold medals at the Olympics.", "record-breaking"),
    ("We should be _______________________ when we listen to different opinions.",  "open-minded"),
]
for i, (sent, _ans) in enumerate(fill_qs, 1):
    mc(ws3, row, 2, row, 9)
    c = ws3.cell(row=row, column=2, value=f"  {i}. {sent}")
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=L_TEAL)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws3, row, 28); row += 1

row = spacer(ws3, row)

# C4 — correct hyphenation
mc(ws3, row, 2, row, 9)
c = ws3.cell(row=row, column=2,
    value="C4.  Rewrite each sentence with the compound adjective correctly hyphenated.")
c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=L_TEAL)
c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws3, row, 22); row += 1

hyph_qs = [
    ("We went on a three day trip to the mountains.", "three-day"),
    ("The story was full of well known characters.", "well-known"),
]
for i, (sent, _fix) in enumerate(hyph_qs, 1):
    mc(ws3, row, 2, row, 9)
    c = ws3.cell(row=row, column=2,
        value=f"  {i}. {sent}\n     Corrected: _______________________________________________")
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=L_TEAL)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws3, row, 38); row += 1
    row = spacer(ws3, row, 5)

row = spacer(ws3, row)
section_hdr(ws3, row, "PART 3: Punctuation  [2 Marks]", ORANGE); row += 1

mc(ws3, row, 2, row, 9)
c = ws3.cell(row=row, column=2,
    value="C5.  Rewrite each sentence with the correct punctuation (capital letters, full stops, "
          "commas, quotation marks, question marks, exclamation marks).")
c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=L_ORANGE)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True); rh(ws3, row, 30); row += 1

punct_qs = [
    ("the teacher said please open your books to page 24",
     'The teacher said, "Please open your books to page 24."'),
    ("we visited mumbai pune nashik and aurangabad last summer",
     "We visited Mumbai, Pune, Nashik and Aurangabad last summer."),
    ("why are you late asked the principal",
     '"Why are you late?" asked the principal.'),
]
for i, (sent, _ans) in enumerate(punct_qs, 1):
    mc(ws3, row, 2, row, 9)
    c = ws3.cell(row=row, column=2,
        value=f"  {i}. {sent}\n     Corrected: _______________________________________________")
    c.font = Font(size=10, italic=True); c.fill = PatternFill("solid", fgColor=L_ORANGE)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws3, row, 40); row += 1
    row = spacer(ws3, row, 5)

apply_border(ws3, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4 — Section D: Poetry Writing (7M)
# ═══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("D - Poetry Writing (7M)")
set_col_widths(ws4, [2, 4, 55, 20, 10, 10, 10, 10, 10, 2])

title_cell(ws4, 1,
    "Empyrean School  |  Grade 5  |  ENGLISH  |  Section D — Creative Writing: Poetry  [7 Marks]",
    PINK)

row = 3
mc(ws4, row, 2, row+5, 9)
c = ws4.cell(row=row, column=2,
    value="TASK: Write a poem of at least 8 lines about your FAVOURITE FOOD.\n\n"
          "Your poem MUST include:\n"
          "  ★  At least TWO metaphors\n"
          "  ★  ONE example of personification\n"
          "  ★  ONE example of alliteration OR repetition\n"
          "  ★  Descriptive language that appeals to the senses (sight, taste, smell, touch)\n\n"
          "Think about: What does it look like? What does it taste like? Who does it remind you of?\n"
          "Give your poem an interesting title.")
c.font = Font(size=11)
c.fill = PatternFill("solid", fgColor=L_PINK)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
for r in range(row, row+6):
    rh(ws4, r, 22)
row += 7; row = spacer(ws4, row)

# Checklist
section_hdr(ws4, row, "CHECKLIST — Tick when you have included each device:", PINK); row += 1
checklist = [
    ("□  TWO metaphors  (saying your food IS something)", L_PINK),
    ("□  ONE personification  (food doing something a human does)", L_PINK),
    ("□  ONE alliteration or repetition", L_PINK),
    ("□  Sensory language  (at least 2 senses — sight, taste, smell, touch, sound)", L_PINK),
    ("□  Organised into at least 2 stanzas (groups of lines)", L_PINK),
    ("□  Interesting title", L_PINK),
    ("□  At least 8 lines written", L_PINK),
]
for item, bg in checklist:
    mc(ws4, row, 2, row, 9); c = ws4.cell(row=row, column=2, value=f"  {item}")
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws4, row, 22); row += 1

row = spacer(ws4, row)

# Title line
mc(ws4, row, 2, row, 9)
c = ws4.cell(row=row, column=2, value="Title of my poem: _____________________________________________")
c.font = Font(bold=True, size=11)
c.fill = PatternFill("solid", fgColor=L_GOLD)
c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws4, row, 28); row += 2

# Writing lines
for _ in range(16):
    mc(ws4, row, 2, row, 9)
    c = ws4.cell(row=row, column=2, value="")
    c.fill = PatternFill("solid", fgColor=L_GOLD)
    c.border = Border(bottom=Side(style="thin", color="CCCCCC"))
    rh(ws4, row, 26); row += 1

apply_border(ws4, 1, 2, row-1, 9)


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5 — Answer Key
# ═══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("Answer Key")
set_col_widths(ws5, [2, 4, 10, 60, 10, 10, 10, 10, 10, 2])

title_cell(ws5, 1,
    "ANSWER KEY  |  Grade 5 English  |  Volume 2 Practice Worksheet", INDIGO)

row = 3

def ak_hdr(ws, row, text, bg):
    mc(ws, row, 2, row, 9)
    c = ws.cell(row=row, column=2, value=text)
    c.font = Font(bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center"); rh(ws, row, 22)
    return row + 1

def ak_row(ws, row, q, ans, bg):
    mc(ws, row, 2, row, 3); c = ws.cell(row=row, column=2, value=q)
    c.font = Font(bold=True, size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center")

    mc(ws, row, 4, row, 9); c = ws.cell(row=row, column=4, value=ans)
    c.font = Font(size=10); c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    rh(ws, row, 36)
    return row + 1

row = ak_hdr(ws5, row, "SECTION A — Reading Comprehension", INDIGO)
sec_a = [
    ("Q1", "Nova is a library assistant robot at the school."),
    ("Q2", "Nova asked questions — it wondered about things, unlike other robots who just fetched books."),
    ("Q3", "Their project was about journeys — both physical journeys and emotional ones."),
    ("Q4", "Nova asked the students to teach it about feelings / emotions."),
    ("Q5", "Robots are not supposed to wonder or ask questions — it was unexpected and surprising behaviour."),
    ("Q6", "Nova was slowly processing the words as if experiencing them — it was curious and thinking deeply."),
    ("Q7", "They smiled because for the first time, a robot wanted something from THEM. It suggests Nova was different — almost human in its curiosity and desire to understand."),
    ("Q8", "'approached'"),
    ("Q9", "It tells us that Nova's behaviour was surprising and unusual — different from what robots normally do."),
    ("Q10", "Any suitable title + explanation, e.g., 'The Robot Who Wondered' — it captures Nova's curiosity. Mark for sensible title + reason."),
]
bgs = [L_INDIGO, WHITE]
for i, (q, a) in enumerate(sec_a):
    row = ak_row(ws5, row, q, a, bgs[i%2])

row = spacer(ws5, row)
row = ak_hdr(ws5, row, "SECTION B — Literature", PINK)
sec_b = [
    ("B1a", '"It will weep blood" means that when you cut the pomegranate, red juice spills out — like tears or blood.'),
    ("B1b", "Personification. The poet gives the pomegranate a human quality (weeping/crying) to show it is precious and should be treated gently."),
    ("B2a", "They are all words for the colour red / or shades of red."),
    ("B2b", "They intensify the importance, beauty and value of the colour red — making the pomegranate seem precious, alive and deeply meaningful."),
    ("B3a", "The first two verses show the father's perspective — he is teaching his child how to cut a pomegranate."),
    ("B3b", "The rest of the poem shifts to the narrator's (poet's own) perspective. The tone becomes more personal and nostalgic — it is about memory and belonging."),
    ("B4",  "Eager thinks for himself, asks questions, shows kindness, and makes ethical choices. LifeCorp robots are programmed only to serve and obey — they cannot think or question."),
    ("B5",  "Any TWO: robots living in family homes / advanced AI that thinks and feels / LifeCorp as a corporation producing robots / futuristic everyday technology."),
    ("B6",  "Registers = levels of formality in language. Formal: polite, complete sentences, used with teachers/authority. E.g. 'Good morning, Professor. I would be happy to assist.' Informal: casual, with friends. E.g. 'Hey! That's so cool!'"),
]
for i, (q, a) in enumerate(sec_b):
    row = ak_row(ws5, row, q, a, bgs[i%2])

row = spacer(ws5, row)
row = ak_hdr(ws5, row, "SECTION C — Grammar", TEAL)
sec_c = [
    ("C1.1", "Onomatopoeia (the word 'creaked' sounds like what it describes)"),
    ("C1.2", "Simile (comparison using 'as')"),
    ("C1.3", "Metaphor (direct comparison — classroom IS a zoo)"),
    ("C2.1", "He has a heart of gold = He is very kind and generous."),
    ("C2.2", "The news spread like wildfire = The news spread very quickly."),
    ("C3.1", "record-breaking"),
    ("C3.2", "open-minded"),
    ("C4.1", 'We went on a three-day trip to the mountains.'),
    ("C4.2", 'The story was full of well-known characters.'),
    ('C5.1', 'The teacher said, "Please open your books to page 24."'),
    ('C5.2', 'We visited Mumbai, Pune, Nashik and Aurangabad last summer.'),
    ('C5.3', '"Why are you late?" asked the principal.'),
]
for i, (q, a) in enumerate(sec_c):
    row = ak_row(ws5, row, q, a, bgs[i%2])

row = spacer(ws5, row)
row = ak_hdr(ws5, row, "SECTION D — Poetry Writing Checklist", PINK)
sec_d = [
    ("Metaphors (2)", "Award 2 marks for two clear metaphors (food IS compared to something directly, without like/as)."),
    ("Personification (1)", "Award 1 mark for giving the food a human quality convincingly."),
    ("Alliteration/Repetition (1)", "Award 1 mark for a clear example of either device."),
    ("Sensory language (1)", "Award 1 mark if at least 2 senses are evoked through descriptive language."),
    ("Structure (1)", "Award 1 mark for 2+ stanzas and at least 8 lines."),
    ("Title (1)", "Award 1 mark for a creative, relevant title."),
]
for i, (q, a) in enumerate(sec_d):
    row = ak_row(ws5, row, q, a, bgs[i%2])

apply_border(ws5, 1, 2, row-1, 9)

wb.save("/Users/gchauhan/Downloads/Grade 5/Grade5_English_Vol2_Practice_Worksheet.xlsx")
print("Done: Grade5_English_Vol2_Practice_Worksheet.xlsx")
