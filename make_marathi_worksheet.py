from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL = "1F7A8C"; GREEN = "2E7D32"; ORANGE = "E65100"; PURPLE = "6A1B9A"; RED = "C62828"; BLUE = "1565C0"
LIGHT_TEAL = "E0F4F8"; LIGHT_GREEN = "E8F5E9"; LIGHT_ORANGE = "FFF3E0"; LIGHT_PURPLE = "F3E5F5"
LIGHT_BLUE = "E3F2FD"; LIGHT_YELLOW = "FFFDE7"; LIGHT_RED = "FFEBEE"; WHITE = "FFFFFF"

def hdr(ws, row, col, text, bg, bold=True, size=12, colspan=None, color="FFFFFF"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, size=size, color=color)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if colspan:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+colspan-1)
    return c

def cell(ws, row, col, text="", bg=None, bold=False, align="left", size=10, colspan=None, color="000000"):
    c = ws.cell(row=row, column=col, value=str(text) if text is not None else "")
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
    for r2 in range(min_row, max_row+1):
        for c2 in range(min_col, max_col+1):
            ws.cell(row=r2, column=c2).border = b

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def rh(ws, row, h):
    ws.row_dimensions[row].height = h

def ans_box(ws, row, col, colspan=5, height=36):
    cell(ws, row, col, "", bg=LIGHT_YELLOW, colspan=colspan)
    rh(ws, row, height)

wb = Workbook()

# ─────────────────────────────────────────────
# SHEET 1: विभाग-अ — गद्य आकलन (5M)
# ─────────────────────────────────────────────
ws1 = wb.active
ws1.title = "अ - गद्य आकलन (5M)"
set_col_widths(ws1, [5, 8, 55, 15])

r = 1
hdr(ws1, r, 1, "मराठी - इयत्ता ५वी | Volume Assessment 2 | सराव पत्रिका", TEAL, size=13, colspan=4); rh(ws1, r, 36); r+=1
hdr(ws1, r, 1, "विभाग-अ: वाचन व आकलन — गद्य आकलन", GREEN, size=12, colspan=4); rh(ws1, r, 30); r+=1
cell(ws1, r, 1, "एकूण गुण: ५", bg=LIGHT_GREEN, bold=True, colspan=2); cell(ws1, r, 3, "नाव: ___________________________", bold=False, bg=LIGHT_GREEN, colspan=2); rh(ws1, r, 25); r+=1

r+=1
hdr(ws1, r, 1, "उतारा वाचा आणि खालील प्रश्नांची उत्तरे लिहा:", TEAL, colspan=4, size=10); rh(ws1, r, 25); r+=1

passage = (
    "एका जंगलात एक मोठे झाड होते. त्या झाडाला खूप फांद्या होत्या आणि त्यावर अनेक पक्षी राहत होते. "
    "उन्हाळ्यात वाटसरू त्या झाडाच्या सावलीत विसावत असत. पावसाळ्यात झाडाच्या पानांमुळे पावसापासून आसरा मिळत असे. "
    "झाड कधीही थकले नाही. ते सदैव इतरांसाठी उपयुक्त होते. एक दिवस एक लाकूडतोड्या आला आणि त्याने झाड तोडायला सुरुवात केली. "
    "तेव्हा पक्षी खूप रडले. त्यांचे घर उद्ध्वस्त झाले. या प्रसंगातून आपल्याला समजते की "
    "झाडे तोडू नयेत, उलट झाडे लावावीत आणि पर्यावरण जपावे."
)
cell(ws1, r, 1, passage, bg=LIGHT_TEAL, colspan=4, size=10); rh(ws1, r, 108); r+=1
apply_border(ws1, r-1, 1, r-1, 4)

r+=1
questions = [
    ("Q1.", "या उताऱ्यात कोणत्या झाडाचे वर्णन आहे? (१ गुण)"),
    ("Q2.", "उन्हाळ्यात वाटसरू झाडाकडे का येत असत? (१ गुण)"),
    ("Q3.", "झाड तोडल्यावर पक्षांना काय वाटले? (१ गुण)"),
    ("Q4.", "या उताऱ्याचा मुख्य संदेश काय आहे? (१ गुण)"),
    ("Q5.", "झाडापासून आपण काय शिकू शकतो? एक वाक्यात सांगा. (१ गुण)"),
]
for qnum, qtext in questions:
    cell(ws1, r, 1, qnum, bg=LIGHT_GREEN, bold=True, align="center"); cell(ws1, r, 2, qtext, bg=LIGHT_GREEN, bold=True, colspan=3); rh(ws1, r, 30); r+=1
    ans_box(ws1, r, 1, colspan=4, height=36); r+=1
    r+=1  # spacer
apply_border(ws1, 7, 1, r-1, 4)

# ─────────────────────────────────────────────
# SHEET 2: विभाग-ब — व्याकरण (12M)
# ─────────────────────────────────────────────
ws2 = wb.create_sheet("ब - व्याकरण (12M)")
set_col_widths(ws2, [5, 8, 30, 20, 30])

r = 1
hdr(ws2, r, 1, "विभाग-ब: व्याकरण (Marks: 12)", PURPLE, size=13, colspan=5); rh(ws2, r, 36); r+=1
cell(ws2, r, 1, "नाव: ____________________", bg=LIGHT_PURPLE, bold=False, colspan=5); rh(ws2, r, 25); r+=1

# B1: Synonyms/Antonyms - 4M
r+=1
hdr(ws2, r, 1, "ब.१: खालील शब्दांचे समानार्थी शब्द लिहा। (२ गुण)", GREEN, colspan=5, size=10); rh(ws2, r, 28); r+=1
syn_q = ["आकाश", "पाणी", "घर", "फूल"]
for i, word in enumerate(syn_q):
    cell(ws2, r, 1, str(i+1)+".", bg=LIGHT_GREEN, align="center", bold=True); cell(ws2, r, 2, word, bg=LIGHT_GREEN, bold=True, size=11, colspan=2)
    cell(ws2, r, 4, "→", align="center"); cell(ws2, r, 5, "", bg=LIGHT_YELLOW); rh(ws2, r, 28); r+=1
apply_border(ws2, r-4, 1, r-1, 5)

r+=1
hdr(ws2, r, 1, "ब.२: खालील शब्दांचे विरुद्धार्थी शब्द लिहा। (२ गुण)", RED, colspan=5, size=10); rh(ws2, r, 28); r+=1
ant_q = ["आनंद", "दिवस", "मोठा", "चांगला"]
for i, word in enumerate(ant_q):
    cell(ws2, r, 1, str(i+1)+".", bg=LIGHT_RED, align="center", bold=True); cell(ws2, r, 2, word, bg=LIGHT_RED, bold=True, size=11, colspan=2)
    cell(ws2, r, 4, "↔", align="center"); cell(ws2, r, 5, "", bg=LIGHT_YELLOW); rh(ws2, r, 28); r+=1
apply_border(ws2, r-4, 1, r-1, 5)

# B2: Vachan/Ling - 3M
r+=1
hdr(ws2, r, 1, "ब.३: खालील शब्दांचे अनेकवचन लिहा। (१.५ गुण)", PURPLE, colspan=5, size=10); rh(ws2, r, 28); r+=1
vach_q = ["मुलगा", "झाड", "नदी"]
for i, word in enumerate(vach_q):
    cell(ws2, r, 1, str(i+1)+".", bg=LIGHT_PURPLE, align="center", bold=True); cell(ws2, r, 2, word, bg=LIGHT_PURPLE, bold=True, size=11, colspan=2)
    cell(ws2, r, 4, "→", align="center"); cell(ws2, r, 5, "", bg=LIGHT_YELLOW); rh(ws2, r, 28); r+=1
apply_border(ws2, r-3, 1, r-1, 5)

r+=1
hdr(ws2, r, 1, "ब.४: खालील शब्दांचे लिंग ओळखा। (१.५ गुण)", TEAL, colspan=5, size=10); rh(ws2, r, 28); r+=1
ling_q = [("राजा", "___________"), ("पुस्तक", "___________"), ("सिंहीण", "___________")]
for i, (word, blank) in enumerate(ling_q):
    cell(ws2, r, 1, str(i+1)+".", bg=LIGHT_TEAL, align="center", bold=True); cell(ws2, r, 2, word, bg=LIGHT_TEAL, bold=True, size=11, colspan=2)
    cell(ws2, r, 4, "लिंग:", align="center"); cell(ws2, r, 5, "", bg=LIGHT_YELLOW); rh(ws2, r, 28); r+=1
apply_border(ws2, r-3, 1, r-1, 5)

# B3: Punctuation - 2M
r+=1
hdr(ws2, r, 1, "ब.५: खालील वाक्यांत योग्य विराम चिन्ह घाला। (२ गुण)", ORANGE, colspan=5, size=10); rh(ws2, r, 28); r+=1
punct_q = [
    "राम शाळेत गेला   ___ (पूर्णविराम / प्रश्नचिन्ह)",
    "तुझे नाव काय आहे   ___ (पूर्णविराम / प्रश्नचिन्ह)",
    "अरे वा   ___ किती सुंदर दृश्य आहे (उद्गारचिन्ह)",
    "आम्ही मुंबई   ___ पुणे आणि नाशिकला गेलो (स्वल्पविराम)",
]
for i, q in enumerate(punct_q):
    cell(ws2, r, 1, str(i+1)+".", bg=LIGHT_ORANGE, align="center", bold=True); cell(ws2, r, 2, q, bg=LIGHT_ORANGE, colspan=4, size=10); rh(ws2, r, 30); r+=1
apply_border(ws2, r-4, 1, r-1, 5)

# B4: Noun types - 3M
r+=1
hdr(ws2, r, 1, "ब.६: खालील शब्दांचे नामाचे प्रकार लिहा। (३ गुण)", GREEN, colspan=5, size=10); rh(ws2, r, 28); r+=1
noun_q = ["मुंबई", "आनंद", "मुलगा", "कळप", "गंगा", "प्रेम"]
hdr(ws2, r, 1, "अ.क्र.", GREEN, size=10); hdr(ws2, r, 2, "शब्द", GREEN, size=10, colspan=2); hdr(ws2, r, 4, "नामाचा प्रकार", GREEN, size=10, colspan=2); rh(ws2, r, 25); r+=1
for i, word in enumerate(noun_q):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws2, r, 1, str(i+1)+".", bg=bg, align="center", bold=True); cell(ws2, r, 2, word, bg=bg, bold=True, size=11, colspan=2)
    cell(ws2, r, 4, "", bg=LIGHT_YELLOW, colspan=2); rh(ws2, r, 25); r+=1
apply_border(ws2, r-6, 1, r-1, 5)

# ─────────────────────────────────────────────
# SHEET 3: विभाग-क — पाठ्यपुस्तक (11M)
# ─────────────────────────────────────────────
ws3 = wb.create_sheet("क - पाठ्यपुस्तक (11M)")
set_col_widths(ws3, [5, 8, 65, 10])

r = 1
hdr(ws3, r, 1, "विभाग-क: पाठ्यपुस्तकावर आधारित (Marks: 11)", ORANGE, size=13, colspan=4); rh(ws3, r, 36); r+=1
cell(ws3, r, 1, "नाव: ____________________", bg=LIGHT_ORANGE, colspan=4); rh(ws3, r, 25); r+=1

# MCQ - 2M
r+=1
hdr(ws3, r, 1, "क.१: बहुपर्यायी प्रश्न — योग्य पर्याय निवडा। (२ गुण)", TEAL, colspan=4, size=10); rh(ws3, r, 28); r+=1

mcqs = [
    ("'कोणापासून काय शिकावे?' या कवितेत खोडरबरापासून काय शिकावे?",
     "अ) वेळपालन   ब) चुका सुधारायला   क) धैर्य   ड) उदारता", "ब"),
    ("'गमतीदार पत्र' या पाठात पत्राचा कोणता भाग आधी लिहितात?",
     "अ) मजकूर   ब) समारोप   क) तारीख   ड) सही", "क"),
]
for i, (q, opts, ans) in enumerate(mcqs):
    bg = LIGHT_TEAL if i % 2 == 0 else LIGHT_BLUE
    cell(ws3, r, 1, str(i+1)+".", bg=bg, align="center", bold=True); cell(ws3, r, 2, q, bg=bg, bold=True, colspan=3); rh(ws3, r, 36); r+=1
    cell(ws3, r, 2, opts, bg=bg, colspan=3, size=10); rh(ws3, r, 25); r+=1
    cell(ws3, r, 1, "उत्तर:", bg=LIGHT_YELLOW, bold=True); ans_box(ws3, r, 2, colspan=3, height=25); r+=1
    r+=1
apply_border(ws3, 4, 1, r-1, 4)

# "असे कोण कोणास म्हणाले" - 2M
r+=1
hdr(ws3, r, 1, "क.२: असे कोण कोणास म्हणाले? (२ गुण)", GREEN, colspan=4, size=10); rh(ws3, r, 28); r+=1
dialog_qs = [
    "\"मी तुम्हाला माझ्या सावलीत विसावा देतो.\" — असे कोण म्हणाले?",
    "\"चुका करणे स्वाभाविक आहे, पण त्या सुधारणे महत्त्वाचे आहे.\" — हे वाक्य कोणाच्या उदाहरणावर आधारित आहे?",
]
for i, q in enumerate(dialog_qs):
    cell(ws3, r, 1, str(i+1)+".", bg=LIGHT_GREEN, align="center", bold=True); cell(ws3, r, 2, q, bg=LIGHT_GREEN, bold=True, colspan=3); rh(ws3, r, 36); r+=1
    ans_box(ws3, r, 1, colspan=4, height=36); r+=1; r+=1
apply_border(ws3, r-7, 1, r-1, 4)

# Word answers - 3M
r+=1
hdr(ws3, r, 1, "क.३: शब्दात उत्तरे लिहा। (३ गुण)", PURPLE, colspan=4, size=10); rh(ws3, r, 28); r+=1
word_qs = [
    "कोणत्या ठिकाणाहून उन्हाळ्यात वाटसरू सावली घेतात?",
    "झाड कशाचे प्रतीक आहे — नाव एका शब्दात सांगा.",
    "पत्र लिहिताना शेवटी काय लिहितात?",
]
for i, q in enumerate(word_qs):
    cell(ws3, r, 1, str(i+1)+".", bg=LIGHT_PURPLE, align="center", bold=True); cell(ws3, r, 2, q, bg=LIGHT_PURPLE, bold=True, colspan=3); rh(ws3, r, 30); r+=1
    ans_box(ws3, r, 1, colspan=4, height=28); r+=1; r+=1
apply_border(ws3, r-9, 1, r-1, 4)

# One-sentence answers - 4M
r+=1
hdr(ws3, r, 1, "क.४: एका वाक्यात उत्तरे लिहा। (४ गुण)", RED, colspan=4, size=10); rh(ws3, r, 28); r+=1
sent_qs = [
    "मेणबत्तीपासून आपण कोणता गुण शिकावा?",
    "नदीपासून आपल्याला कोणता संदेश मिळतो?",
    "'गमतीदार पत्र' पाठाचे मुख्य वैशिष्ट्य काय आहे?",
    "सैनिकापासून आपण कोणते तीन गुण शिकतो?",
]
for i, q in enumerate(sent_qs):
    cell(ws3, r, 1, str(i+1)+".", bg=LIGHT_RED, align="center", bold=True); cell(ws3, r, 2, q, bg=LIGHT_RED, bold=True, colspan=3); rh(ws3, r, 30); r+=1
    ans_box(ws3, r, 1, colspan=4, height=40); r+=1; r+=1
apply_border(ws3, r-13, 1, r-1, 4)

# ─────────────────────────────────────────────
# SHEET 4: नाविन्यपूर्ण प्रश्न (2M)
# ─────────────────────────────────────────────
ws4 = wb.create_sheet("नाविन्यपूर्ण प्रश्न (2M)")
set_col_widths(ws4, [5, 8, 65, 10])

r = 1
hdr(ws4, r, 1, "नाविन्यपूर्ण प्रश्न (Innovative Question) — गुण: २", BLUE, size=13, colspan=4); rh(ws4, r, 36); r+=1
cell(ws4, r, 1, "नाव: ____________________", bg=LIGHT_BLUE, colspan=4); rh(ws4, r, 25); r+=1

r+=2
hdr(ws4, r, 1, "प्रश्न: (२ गुण)", BLUE, colspan=4, size=11); rh(ws4, r, 25); r+=1
q_text = ("तुम्हाला कोणत्याही एका गोष्टीपासून दोन महत्त्वाचे धडे लिहायचे आहेत। "
          "उदा. पेन्सिल, नदी, सूर्य किंवा इतर कोणतीही गोष्ट निवडा आणि दोन वाक्यांत "
          "त्यापासून मिळणारे जीवन-धडे लिहा।\n\n"
          "Example: पेन्सिल शिकवते की (१)... आणि (२)...")
cell(ws4, r, 1, q_text, bg=LIGHT_BLUE, colspan=4, size=11); rh(ws4, r, 90); r+=1
apply_border(ws4, r-1, 1, r-1, 4)

r+=1
hdr(ws4, r, 1, "तुमचे उत्तर (Your Answer):", BLUE, colspan=4, size=10); rh(ws4, r, 25); r+=1
cell(ws4, r, 1, "मी ______________ पासून शिकतो/शिकते:", bg=LIGHT_YELLOW, colspan=4); rh(ws4, r, 30); r+=1
cell(ws4, r, 1, "(१) _______________________________________________", bg=LIGHT_YELLOW, colspan=4); rh(ws4, r, 40); r+=1
cell(ws4, r, 1, "(२) _______________________________________________", bg=LIGHT_YELLOW, colspan=4); rh(ws4, r, 40); r+=1
apply_border(ws4, r-3, 1, r-1, 4)

r+=2
hdr(ws4, r, 1, "मूल्यांकन निकष (Marking Rubric)", BLUE, colspan=4, size=10); rh(ws4, r, 25); r+=1
rubric = [("सर्जनशील विचार (Creative thinking)", "१ गुण"),
          ("योग्य व सुंदर भाषा (Correct and beautiful language)", "१ गुण")]
for item, marks in rubric:
    cell(ws4, r, 1, "✓", bg=LIGHT_BLUE, bold=True, align="center"); cell(ws4, r, 2, item, bg=LIGHT_BLUE, colspan=2); cell(ws4, r, 4, marks, bg=LIGHT_BLUE, bold=True, align="center"); rh(ws4, r, 25); r+=1
apply_border(ws4, r-2, 1, r-1, 4)

# ─────────────────────────────────────────────
# SHEET 5: Answer Key / उत्तरे
# ─────────────────────────────────────────────
ws5 = wb.create_sheet("Answer Key - उत्तरे")
set_col_widths(ws5, [5, 10, 65, 8])

r = 1
hdr(ws5, r, 1, "उत्तरतालिका / Answer Key — Grade 5 Marathi Vol 2", RED, size=14, colspan=4); rh(ws5, r, 36); r+=1
cell(ws5, r, 1, "* Only for teacher/parent reference — do not share with student before the test *", bg=LIGHT_RED, bold=True, colspan=4, align="center", size=9); rh(ws5, r, 25); r+=1

sections = [
    ("विभाग-अ: गद्य आकलन (5M)", GREEN, [
        ("Q1", "जंगलातील एका मोठ्या झाडाचे वर्णन आहे।"),
        ("Q2", "उन्हाळ्यात सावलीसाठी वाटसरू झाडाकडे येत असत।"),
        ("Q3", "पक्षांचे घर उद्ध्वस्त झाले, ते खूप रडले।"),
        ("Q4", "झाडे तोडू नयेत, उलट झाडे लावावीत आणि पर्यावरण जपावे।"),
        ("Q5", "झाडापासून आपण उदारता आणि परोपकार शिकू शकतो।"),
    ]),
    ("विभाग-ब: व्याकरण (12M)", PURPLE, [
        ("ब.१ समानार्थी", "आकाश=गगन/नभ, पाणी=जल/नीर, घर=गृह/निवास, फूल=पुष्प/कुसुम"),
        ("ब.२ विरुद्धार्थी", "आनंद↔दुःख, दिवस↔रात्र, मोठा↔लहान, चांगला↔वाईट"),
        ("ब.३ वचन", "मुलगा→मुले, झाड→झाडे, नदी→नद्या"),
        ("ब.४ लिंग", "राजा=पुल्लिंग, पुस्तक=नपुंसकलिंग, सिंहीण=स्त्रीलिंग"),
        ("ब.५ विराम चिन्ह", "राम. / आहे? / वा! / मुंबई,"),
        ("ब.६ नाम प्रकार", "मुंबई=विशेष, आनंद=भाव, मुलगा=सामान्य, कळप=समूह, गंगा=विशेष, प्रेम=भाव"),
    ]),
    ("विभाग-क: पाठ्यपुस्तक (11M)", ORANGE, [
        ("MCQ 1", "ब) चुका सुधारायला"),
        ("MCQ 2", "क) तारीख"),
        ("कोण कोणास 1", "झाड म्हणाले (झाडाने वाटसरूंना सांगितले)"),
        ("कोण कोणास 2", "खोडरबरावर / खोडरबराच्या उदाहरणावर आधारित"),
        ("शब्दात 1", "झाडाच्या सावलीत (जंगलातील झाडाखाली)"),
        ("शब्दात 2", "उदारता (Generosity)"),
        ("शब्दात 3", "समारोप व सही / नाव"),
        ("एका वाक्यात 1", "मेणबत्तीपासून आपण परोपकार व निःस्वार्थीपणा शिकावा।"),
        ("एका वाक्यात 2", "नदी शिकवते की अडथळ्यांवर मात करून पुढे जावे।"),
        ("एका वाक्यात 3", "'गमतीदार पत्र' विनोदी व मजेशीर पत्राच्या माध्यमातून पत्रलेखनाचे नियम शिकवतो।"),
        ("एका वाक्यात 4", "सैनिकापासून आपण धैर्य, देशभक्ती आणि बलिदान शिकतो।"),
    ]),
    ("नाविन्यपूर्ण प्रश्न (2M)", BLUE, [
        ("उत्तर (नमुना)", "पेन्सिल शिकवते की (१) खूप कष्ट करा — कारण पेन्सिल वापरतानाच लहान होते व उपयुक्त ठरते। (२) चुका झाल्यास खोडरबराने सुधारा म्हणजे आपले काम चांगले होईल।"),
        ("गुण", "सर्जनशील विचार: 1M + योग्य भाषा: 1M"),
    ]),
]

for section_title, sec_color, qa_pairs in sections:
    r+=1
    hdr(ws5, r, 1, section_title, sec_color, colspan=4, size=11); rh(ws5, r, 28); r+=1
    for q, a in qa_pairs:
        cell(ws5, r, 1, q, bg=LIGHT_TEAL, bold=True, size=10, align="center");
        cell(ws5, r, 2, a, colspan=3, size=10); rh(ws5, r, 36); r+=1
    apply_border(ws5, r-len(qa_pairs), 1, r-1, 4)

OUT = "/Users/gchauhan/Downloads/Grade 5/Grade5_Marathi_Vol2_Practice_Worksheet.xlsx"
wb.save(OUT)
print(f"Saved: {OUT}")
