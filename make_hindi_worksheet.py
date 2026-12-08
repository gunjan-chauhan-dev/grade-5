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

# ─────────────────────────────────────────────────────────────
# Sheet 1: Section A - अपठित गद्यांश (3M)
# ─────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Section A - अपठित गद्यांश"
set_col_widths(ws1, [5, 15, 55, 25])

hdr(ws1, 1, 1, "🌸  हिंदी अभ्यास पत्र — कक्षा 5, खंड 2  🌸", TEAL, size=14, colspan=4)
rh(ws1, 1, 40)
hdr(ws1, 2, 1, "विद्यालय: Empyrean School, Kharghar  |  परीक्षा तिथि: 22 दिसंबर 2026  |  पूर्णांक: 30", BLUE, size=11, colspan=4)
rh(ws1, 2, 28)

hdr(ws1, 3, 1, "खंड 'क' — अपठित गद्यांश  [3 अंक]", ORANGE, size=12, colspan=4)
rh(ws1, 3, 32)

cell(ws1, 4, 1, "📋", bg=LIGHT_ORANGE, align="center")
cell(ws1, 4, 2, "निर्देश:", bg=LIGHT_ORANGE, bold=True)
cell(ws1, 4, 3, "नीचे दिए गए गद्यांश को ध्यान से पढ़िए और प्रश्नों के उत्तर दीजिए।", bg=LIGHT_ORANGE, colspan=2)
rh(ws1, 4, 28)

passage = (
    "केरल का प्रसिद्ध त्योहार ओणम फसल के आगमन का उत्सव है। यह त्योहार मलयालम महीने "
    "चिंगम में मनाया जाता है। ओणम से जुड़ी एक प्राचीन कहानी है — दानवीर राजा महाबलि "
    "हर साल अपनी प्रजा से मिलने धरती पर आते हैं। उनके स्वागत में लोग घर के सामने "
    "रंग-बिरंगे फूलों से पूक्कलम (Pookalam) सजाते हैं। यह एक सुंदर फूलों की रंगोली होती है। "
    "नौका दौड़ (वल्लम काळी) ओणम का सबसे रोमांचक आयोजन है — बड़ी-बड़ी नौकाएँ नदी में "
    "दौड़ती हैं। लोग नए कपड़े पहनते हैं, ओणसद्या (Onam Sadya) यानी केले के पत्ते पर "
    "परोसा गया 26 पकवानों का भोजन करते हैं। ओणम एकता, सद्भाव और खुशी का प्रतीक है।"
)
cell(ws1, 5, 1, "📖", bg=LIGHT_YELLOW, align="center")
cell(ws1, 5, 2, "गद्यांश:", bg=LIGHT_YELLOW, bold=True)
cell(ws1, 5, 3, passage, bg=LIGHT_YELLOW, colspan=2)
rh(ws1, 5, 110)
apply_border(ws1, 5, 1, 5, 4)

r = 6
hdr(ws1, r, 1, "प्रश्न (Questions)", TEAL, size=11, colspan=4)
rh(ws1, r, 28); r += 1

questions = [
    ("Q1", "इस गद्यांश में किस त्योहार के बारे में बताया गया है? यह कहाँ मनाया जाता है?", "1 अंक"),
    ("Q2", "पूक्कलम क्या होता है और इसे क्यों बनाया जाता है?", "1 अंक"),
    ("Q3", "वल्लम काळी क्या है? इसे 'रोमांचक' क्यों कहा गया है?", "1 अंक"),
]
for q, question, marks in questions:
    cell(ws1, r, 1, q, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws1, r, 2, question, bg=LIGHT_TEAL, colspan=2)
    cell(ws1, r, 4, marks, bg=LIGHT_TEAL, bold=True, align="center")
    rh(ws1, r, 32); r += 1
    cell(ws1, r, 1, "", bg=WHITE)
    cell(ws1, r, 2, "उत्तर: _______________________________________________", bg=WHITE, colspan=3)
    rh(ws1, r, 32); r += 1

apply_border(ws1, 6, 1, r-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 2: Section B - MCQ (4M)
# ─────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Section B - MCQ")
set_col_widths(ws2, [5, 55, 20, 20])

hdr(ws2, 1, 1, "खंड 'ख' — सही विकल्प चुनिए (MCQ)  [4 अंक]", PURPLE, size=13, colspan=4)
rh(ws2, 1, 36)
hdr(ws2, 2, 1, "निर्देश: प्रत्येक प्रश्न के लिए सबसे उचित विकल्प पर सही (✓) का निशान लगाइए।  प्रत्येक प्रश्न 1 अंक का है।", BLUE, size=10, colspan=4)
rh(ws2, 2, 32)

mcq = [
    ("Q1", "'पोते का पत्र दादाजी के नाम' किसने लिखा था?",
     "(a) मानु  (b) दादाजी  (c) लेखक  (d) माँ", "उत्तर: (a) मानु"),
    ("Q2", "गोम्पा क्या है?",
     "(a) एक त्योहार  (b) एक जनजाति  (c) बौद्ध मठ  (d) एक पहाड़", "उत्तर: (c) बौद्ध मठ"),
    ("Q3", "'नीला आकाश' में 'नीला' किस प्रकार का विशेषण है?",
     "(a) संख्यावाचक  (b) गुणवाचक  (c) परिमाणवाचक  (d) सार्वनामिक", "उत्तर: (b) गुणवाचक"),
    ("Q4", "'लड़का दौड़ रहा था' — यहाँ क्रिया का प्रकार है:",
     "(a) सकर्मक  (b) अकर्मक  (c) संयुक्त  (d) प्रेरणार्थक", "उत्तर: (b) अकर्मक"),
]

r2 = 3
for q, question, options, answer in mcq:
    cell(ws2, r2, 1, q, bg=LIGHT_PURPLE, bold=True, align="center")
    cell(ws2, r2, 2, question, bg=LIGHT_PURPLE, bold=True)
    cell(ws2, r2, 3, "1 अंक", bg=LIGHT_PURPLE, align="center")
    cell(ws2, r2, 4, "", bg=LIGHT_PURPLE)
    rh(ws2, r2, 32); r2 += 1

    cell(ws2, r2, 1, "", bg=LIGHT_YELLOW)
    cell(ws2, r2, 2, options, bg=LIGHT_YELLOW)
    cell(ws2, r2, 3, "(mark here)", bg=LIGHT_YELLOW, align="center")
    cell(ws2, r2, 4, "", bg=LIGHT_YELLOW)
    rh(ws2, r2, 28); r2 += 1

    cell(ws2, r2, 1, "✅", bg=LIGHT_GREEN, align="center")
    cell(ws2, r2, 2, answer, bg=LIGHT_GREEN, bold=True)
    cell(ws2, r2, 3, "(for reference)", bg=LIGHT_GREEN, align="center")
    cell(ws2, r2, 4, "", bg=LIGHT_GREEN)
    rh(ws2, r2, 24); r2 += 1

    r2 += 1

apply_border(ws2, 1, 1, r2-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 3: Section C - व्याकरण (10M)
# ─────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Section C - व्याकरण")
set_col_widths(ws3, [5, 50, 22, 28])

hdr(ws3, 1, 1, "खंड 'ग' — व्याकरण  [10 अंक]", GREEN, size=13, colspan=4)
rh(ws3, 1, 36)

r3 = 2
# Part 1: विशेषण (4M)
hdr(ws3, r3, 1, "प्रश्न 1: निम्नलिखित वाक्यों में विशेषण छाँटकर उनके भेद लिखिए।  [4 अंक — 1 अंक प्रत्येक]", TEAL, size=11, colspan=4)
rh(ws3, r3, 36); r3 += 1
hdr(ws3, r3, 1, "क्र.", TEAL, size=10)
hdr(ws3, r3, 2, "वाक्य (Sentence)", TEAL, size=10)
hdr(ws3, r3, 3, "विशेषण (Adjective)", TEAL, size=10)
hdr(ws3, r3, 4, "भेद (Type)", TEAL, size=10)
rh(ws3, r3, 28); rv3 = r3; r3 += 1

vis_q = [
    ("(क)", "सोनम के पास तीन पुस्तकें हैं।", "________________", "________________"),
    ("(ख)", "वह बच्चा बहुत होशियार है।", "________________", "________________"),
    ("(ग)", "मुझे थोड़ा पानी चाहिए।", "________________", "________________"),
    ("(घ)", "लाल फूल बगीचे में खिले हैं।", "________________", "________________"),
]
for n, sentence, v, bhed in vis_q:
    cell(ws3, r3, 1, n, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws3, r3, 2, sentence, bg=LIGHT_TEAL)
    cell(ws3, r3, 3, v, bg=WHITE)
    cell(ws3, r3, 4, bhed, bg=WHITE)
    rh(ws3, r3, 30); r3 += 1

apply_border(ws3, rv3, 1, r3-1, 4)

r3 += 1
# Part 2: क्रिया (3M)
hdr(ws3, r3, 1, "प्रश्न 2: रेखांकित क्रियाओं के भेद लिखिए — सकर्मक या अकर्मक।  [3 अंक]", ORANGE, size=11, colspan=4)
rh(ws3, r3, 36); r3 += 1
hdr(ws3, r3, 1, "क्र.", ORANGE, size=10)
hdr(ws3, r3, 2, "वाक्य (Sentence)", ORANGE, size=10, colspan=2)
hdr(ws3, r3, 4, "भेद (Type)", ORANGE, size=10)
rh(ws3, r3, 28); rv3b = r3; r3 += 1

kriya_q = [
    ("(क)", "माँ ने खाना बनाया।  ['बनाया' रेखांकित]", "________________"),
    ("(ख)", "पक्षी आकाश में उड़ते हैं।  ['उड़ते' रेखांकित]", "________________"),
    ("(ग)", "बच्चे ने दूध पिया।  ['पिया' रेखांकित]", "________________"),
]
for n, sentence, bhed in kriya_q:
    cell(ws3, r3, 1, n, bg=LIGHT_ORANGE, bold=True, align="center")
    cell(ws3, r3, 2, sentence, bg=LIGHT_ORANGE, colspan=2)
    cell(ws3, r3, 4, bhed, bg=WHITE)
    rh(ws3, r3, 30); r3 += 1

apply_border(ws3, rv3b, 1, r3-1, 4)

r3 += 1
# Part 3: श्रुतिसम भिन्नार्थक (2M)
hdr(ws3, r3, 1, "प्रश्न 3: नीचे दिए गए श्रुतिसम भिन्नार्थक शब्दों का वाक्यों में प्रयोग कीजिए।  [2 अंक]", PURPLE, size=11, colspan=4)
rh(ws3, r3, 36); r3 += 1

shruti_q = [
    ("(क)", "दिन / दीन", "दिन: ______________________________________________\nदीन: ______________________________________________"),
    ("(ख)", "कान / काण", "कान: ______________________________________________\nकाण: ______________________________________________"),
]
for n, pair, lines in shruti_q:
    cell(ws3, r3, 1, n, bg=LIGHT_PURPLE, bold=True, align="center")
    cell(ws3, r3, 2, pair, bg=LIGHT_PURPLE, bold=True)
    cell(ws3, r3, 3, lines, bg=WHITE, colspan=2)
    rh(ws3, r3, 50); r3 += 1

apply_border(ws3, r3-2, 1, r3-1, 4)

r3 += 1
# Part 4: अनेक शब्दों के लिए एक शब्द (1M)
hdr(ws3, r3, 1, "प्रश्न 4: अनेक शब्दों के लिए एक शब्द लिखिए।  [1 अंक]", BLUE, size=11, colspan=4)
rh(ws3, r3, 32); r3 += 1
cell(ws3, r3, 1, "(क)", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws3, r3, 2, "जो कभी न मरे — ________________", bg=LIGHT_BLUE)
cell(ws3, r3, 3, "(ख)", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws3, r3, 4, "जो देखा न जा सके — ________________", bg=LIGHT_BLUE)
rh(ws3, r3, 32); r3 += 1

apply_border(ws3, 1, 1, r3-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 4: Section D & E - उत्तर प्रश्न
# ─────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("Section D & E - उत्तर")
set_col_widths(ws4, [5, 60, 20, 18])

hdr(ws4, 1, 1, "खंड 'घ' — एक वाक्य में उत्तर [4 अंक]  +  खंड 'ङ' — 30-40 शब्दों में उत्तर [9 अंक]", BLUE, size=12, colspan=4)
rh(ws4, 1, 40)

r4 = 2
hdr(ws4, r4, 1, "खंड 'घ' — एक वाक्य में उत्तर दीजिए  [4 अंक, 1 अंक प्रत्येक]", TEAL, size=11, colspan=4)
rh(ws4, r4, 32); r4 += 1

sec_d = [
    ("Q1", "तवांग किस राज्य में है?", "1 अंक"),
    ("Q2", "लोसार त्योहार कहाँ और कैसे मनाया जाता है?", "1 अंक"),
    ("Q3", "विशेषण किसे कहते हैं?", "1 अंक"),
    ("Q4", "मुंबई को भारत में क्या कहा जाता है?", "1 अंक"),
]
for q, question, marks in sec_d:
    cell(ws4, r4, 1, q, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws4, r4, 2, question, bg=LIGHT_TEAL, bold=True)
    cell(ws4, r4, 3, marks, bg=LIGHT_TEAL, align="center")
    cell(ws4, r4, 4, "", bg=LIGHT_TEAL)
    rh(ws4, r4, 28); r4 += 1
    cell(ws4, r4, 1, "", bg=WHITE)
    cell(ws4, r4, 2, "उत्तर: ________________________________________________________________", bg=WHITE, colspan=3)
    rh(ws4, r4, 32); r4 += 1

apply_border(ws4, 2, 1, r4-1, 4)

r4 += 1
hdr(ws4, r4, 1, "खंड 'ङ' — 30-40 शब्दों में उत्तर दीजिए  [9 अंक, 3 अंक प्रत्येक]", ORANGE, size=11, colspan=4)
rh(ws4, r4, 32); r4 += 1

sec_e = [
    ("Q5", "मोनपा जनजाति के घरों की विशेषताएँ बताइए।", "3 अंक"),
    ("Q6", "मुंबई को 'मायानगरी' क्यों कहते हैं? 30-40 शब्दों में उत्तर दीजिए।", "3 अंक"),
    ("Q7", "सकर्मक और अकर्मक क्रिया में अंतर उदाहरण सहित बताइए।", "3 अंक"),
]
for q, question, marks in sec_e:
    cell(ws4, r4, 1, q, bg=LIGHT_ORANGE, bold=True, align="center")
    cell(ws4, r4, 2, question, bg=LIGHT_ORANGE, bold=True)
    cell(ws4, r4, 3, marks, bg=LIGHT_ORANGE, align="center")
    cell(ws4, r4, 4, "", bg=LIGHT_ORANGE)
    rh(ws4, r4, 32); r4 += 1
    for _ in range(4):
        cell(ws4, r4, 1, "", bg=WHITE)
        cell(ws4, r4, 2, "", bg=WHITE, colspan=3)
        rh(ws4, r4, 24); r4 += 1
    r4 += 1

apply_border(ws4, r4-18, 1, r4-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 5: Answer Key
# ─────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("Answer Key")
set_col_widths(ws5, [5, 30, 65])

hdr(ws5, 1, 1, "🔑  उत्तर कुंजी (Answer Key)  🔑", PURPLE, size=14, colspan=3)
rh(ws5, 1, 40)
hdr(ws5, 2, 1, "⚠️  यह शिक्षक/माता-पिता के लिए है — परीक्षा से पहले बच्चे को न दिखाएँ।", ORANGE, size=11, colspan=3)
rh(ws5, 2, 32)

r5 = 3
hdr(ws5, r5, 1, "खंड 'क' — अपठित गद्यांश (Answers)", TEAL, size=11, colspan=3)
rh(ws5, r5, 28); r5 += 1

ans_a = [
    ("Q1", "त्योहार का नाम:", "ओणम — यह केरल राज्य का प्रसिद्ध त्योहार है।"),
    ("Q2", "पूक्कलम क्या है:", "पूक्कलम रंग-बिरंगे फूलों से बनाई जाने वाली रंगोली है। इसे राजा महाबलि के स्वागत में घर के सामने सजाया जाता है।"),
    ("Q3", "वल्लम काळी:", "वल्लम काळी एक नौका दौड़ है जिसमें बड़ी-बड़ी नौकाएँ नदी में दौड़ती हैं। इसे 'रोमांचक' इसलिए कहा है क्योंकि यह प्रतियोगिता देखने में बहुत उत्साहजनक होती है।"),
]
for q, label, ans in ans_a:
    cell(ws5, r5, 1, q, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws5, r5, 2, label, bg=LIGHT_TEAL, bold=True)
    cell(ws5, r5, 3, ans, bg=LIGHT_TEAL)
    rh(ws5, r5, 40); r5 += 1

r5 += 1
hdr(ws5, r5, 1, "खंड 'ख' — MCQ (Answers)", PURPLE, size=11, colspan=3)
rh(ws5, r5, 28); r5 += 1

ans_b = [
    ("Q1", "'पोते का पत्र' के लेखक:", "(a) मानु — पाठ में मानु नाम के बच्चे ने पत्र लिखा है।"),
    ("Q2", "गोम्पा:", "(c) बौद्ध मठ — गोम्पा तवांग का बौद्ध मठ है जहाँ लामा रहते हैं।"),
    ("Q3", "नीला (विशेषण का भेद):", "(b) गुणवाचक — 'नीला' रंग बताता है इसलिए गुणवाचक विशेषण है।"),
    ("Q4", "लड़का दौड़ रहा था (क्रिया का भेद):", "(b) अकर्मक — 'दौड़ना' क्रिया में कोई कर्म (object) नहीं है।"),
]
for q, label, ans in ans_b:
    cell(ws5, r5, 1, q, bg=LIGHT_PURPLE, bold=True, align="center")
    cell(ws5, r5, 2, label, bg=LIGHT_PURPLE, bold=True)
    cell(ws5, r5, 3, ans, bg=LIGHT_PURPLE)
    rh(ws5, r5, 36); r5 += 1

r5 += 1
hdr(ws5, r5, 1, "खंड 'ग' — व्याकरण (Answers)", GREEN, size=11, colspan=3)
rh(ws5, r5, 28); r5 += 1

ans_c = [
    ("1(क)", "तीन पुस्तकें:", "विशेषण: तीन | भेद: संख्यावाचक विशेषण"),
    ("1(ख)", "वह बच्चा:", "विशेषण: वह | भेद: सार्वनामिक विशेषण"),
    ("1(ग)", "थोड़ा पानी:", "विशेषण: थोड़ा | भेद: परिमाणवाचक विशेषण"),
    ("1(घ)", "लाल फूल:", "विशेषण: लाल | भेद: गुणवाचक विशेषण"),
    ("2(क)", "बनाया (माँ ने खाना बनाया):", "सकर्मक — 'क्या बनाया?' → खाना (कर्म है)"),
    ("2(ख)", "उड़ते (पक्षी आकाश में उड़ते हैं):", "अकर्मक — 'क्या उड़ते?' → कोई उत्तर नहीं"),
    ("2(ग)", "पिया (बच्चे ने दूध पिया):", "सकर्मक — 'क्या पिया?' → दूध (कर्म है)"),
    ("3(क)", "दिन/दीन:", "दिन: आज मेरा दिन बहुत अच्छा बीता। | दीन: उस दीन बालक की मदद करो।"),
    ("3(ख)", "कान/काण:", "कान: हाथी के कान बड़े होते हैं। | काण: (दुर्लभ प्रयोग — एक आँख से संबंधित)"),
    ("4(क)", "जो कभी न मरे:", "अमर"),
    ("4(ख)", "जो देखा न जा सके:", "अदृश्य"),
]
for q, label, ans in ans_c:
    bg = LIGHT_GREEN if ans_c.index((q, label, ans)) % 2 == 0 else WHITE
    cell(ws5, r5, 1, q, bg=bg, bold=True, align="center")
    cell(ws5, r5, 2, label, bg=bg, bold=True)
    cell(ws5, r5, 3, ans, bg=bg)
    rh(ws5, r5, 36); r5 += 1

r5 += 1
hdr(ws5, r5, 1, "खंड 'घ' — एक वाक्य में उत्तर", TEAL, size=11, colspan=3)
rh(ws5, r5, 28); r5 += 1

ans_d = [
    ("Q1", "तवांग किस राज्य में है?", "तवांग अरुणाचल प्रदेश राज्य में स्थित है।"),
    ("Q2", "लोसार त्योहार कहाँ मनाया जाता है?", "लोसार त्योहार तवांग के गोम्पे (बौद्ध मठ) में नृत्य-नाटक के साथ मनाया जाता है।"),
    ("Q3", "विशेषण किसे कहते हैं?", "जो शब्द संज्ञा या सर्वनाम की विशेषता बताते हैं, उन्हें विशेषण कहते हैं।"),
    ("Q4", "मुंबई को क्या कहा जाता है?", "मुंबई को भारत की 'आर्थिक राजधानी' और 'मायानगरी' कहा जाता है।"),
]
for q, question, ans in ans_d:
    cell(ws5, r5, 1, q, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws5, r5, 2, question, bg=LIGHT_TEAL, bold=True)
    cell(ws5, r5, 3, ans, bg=LIGHT_TEAL)
    rh(ws5, r5, 36); r5 += 1

r5 += 1
hdr(ws5, r5, 1, "खंड 'ङ' — 30-40 शब्दों में उत्तर (Model Answers)", ORANGE, size=11, colspan=3)
rh(ws5, r5, 28); r5 += 1

ans_e = [
    ("Q5", "मोनपा जनजाति के घर:",
     "मोनपा जनजाति के घर पत्थर और लकड़ी के तख्तों से बने होते हैं। उनकी छत ढलवाँ (झुकी हुई) होती है ताकि बर्फ सरक जाए। ठंड से बचने के लिए घर में अंगीठी होती है। महिलाएँ कमर में एक चौड़ा कपड़ा लपेटती हैं।"),
    ("Q6", "मुंबई को 'मायानगरी' क्यों कहते हैं:",
     "मुंबई को 'मायानगरी' इसलिए कहते हैं क्योंकि यहाँ बॉलीवुड है — हिंदी फिल्मों की दुनिया। हर कोई यहाँ सपने पूरे करने आता है। यह शहर रात को भी जगमगाता रहता है। मरीन ड्राइव की रोशनी जादुई लगती है। इसीलिए इसे सपनों का शहर भी कहते हैं।"),
    ("Q7", "सकर्मक और अकर्मक क्रिया का अंतर:",
     "सकर्मक क्रिया: जिस क्रिया में कर्म (object) होता है। जैसे — 'राम ने आम खाया।' यहाँ 'आम' कर्म है।\nअकर्मक क्रिया: जिस क्रिया में कोई कर्म नहीं होता। जैसे — 'पक्षी उड़ते हैं।' यहाँ कोई कर्म नहीं।\nपहचान: 'क्या/किसको' पूछो — उत्तर मिले तो सकर्मक, न मिले तो अकर्मक।"),
]
for q, label, ans in ans_e:
    cell(ws5, r5, 1, q, bg=LIGHT_ORANGE, bold=True, align="center")
    cell(ws5, r5, 2, label, bg=LIGHT_ORANGE, bold=True)
    cell(ws5, r5, 3, ans, bg=LIGHT_YELLOW)
    rh(ws5, r5, 70); r5 += 1

apply_border(ws5, 1, 1, r5-1, 3)

fname = "Grade5_Hindi_Vol2_Practice_Worksheet.xlsx"
wb.save(fname)
print(f"Saved: {fname}")
