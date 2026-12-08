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
# SHEET 1: कोणापासून काय शिकावे?
# ─────────────────────────────────────────────
ws1 = wb.active
ws1.title = "1. कोणापासून काय शिकावे"
set_col_widths(ws1, [5, 28, 28, 38])

r = 1
hdr(ws1, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=4); rh(ws1, r, 36); r+=1
hdr(ws1, r, 1, 'पाठ ८: "कोणापासून काय घ्यावे?" — निलम माणगावे', GREEN, size=12, colspan=4); rh(ws1, r, 30); r+=1

# Full poem text
hdr(ws1, r, 1, "संपूर्ण कविता (Full Poem)", PURPLE, colspan=4, size=11); rh(ws1, r, 28); r+=1
poem_lines = (
    "सूर्यापासून रंग घेउया / चंद्रापासून शांती,\n"
    "चमचमणाऱ्या ताऱ्यापासून / दिव्य घेउया कांती.\n\n"
    "फुलापासुनी गंध घेउया / कोकिळाठाकडून गाणे,\n"
    "झुळझुळणाऱ्या झऱ्यापासुनी / घेऊ नवे तराणे.\n\n"
    "झाडापासून घेउ सावली / मातीपासून जगणे,\n"
    "गडगडणाऱ्या ढगापासुनी / घेउ जीवनगाणे.\n\n"
    "प्रभातकाळी एक शिकूया / जगवित जीव जगूया,\n"
    "संध्यासमयी एक होउनी / सारे मित्र हसूया."
)
c = ws1.cell(row=r, column=1, value=poem_lines)
c.font = Font(bold=False, size=11, italic=True)
c.fill = PatternFill("solid", fgColor=LIGHT_PURPLE)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
rh(ws1, r, 130); r+=1
apply_border(ws1, r-1, 1, r-1, 4)

# Theme box
r+=1
cell(ws1, r, 1, "मुख्य संदेश:", bg=LIGHT_GREEN, bold=True, size=10);
cell(ws1, r, 2, "निसर्गातील प्रत्येक गोष्टीपासून आपण काहीतरी घेऊ शकतो — एकत्र राहूया, आनंदाने जगूया.", bg=LIGHT_GREEN, colspan=3, size=10); rh(ws1, r, 36); r+=1

r+=1
hdr(ws1, r, 1, "अ.क्र.", GREEN, size=10, color="FFFFFF");
hdr(ws1, r, 2, "निसर्गातील घटक (From Nature)", GREEN, size=10);
hdr(ws1, r, 3, "काय घ्यावे (What to Take)", GREEN, size=10);
hdr(ws1, r, 4, "भाव / अर्थ (Meaning)", GREEN, size=10); rh(ws1, r, 30); r+=1

lessons = [
    ("१", "सूर्य (Sun)", "रंग (Colour)", "जीवनात रंग/चैतन्य आणणे"),
    ("२", "चंद्र (Moon)", "शांती (Peace)", "मनाची शांतता"),
    ("३", "तारा (Star)", "कांती/तेज (Brightness)", "तेजस्वी व चमकदार बनणे"),
    ("४", "फूल (Flower)", "गंध (Fragrance)", "सुगंध / चांगुलपणा पसरवणे"),
    ("५", "कोकीळ (Cuckoo)", "गाणे (Song)", "आनंद व सुर"),
    ("६", "झरा (Stream)", "तराणे (New Tune)", "निरंतर वाहणे, नवीन सुर"),
    ("७", "झाड (Tree)", "सावली (Shade)", "निःस्वार्थ सेवा, उदारता"),
    ("८", "माती (Soil)", "जगणे (Life)", "जमिनीशी जोडलेले राहणे"),
    ("९", "ढग (Cloud)", "जीवनगाणे (Life-song)", "गडगडाट म्हणजे जीवनाचा आवाज"),
]

bgs = [LIGHT_TEAL, LIGHT_GREEN, LIGHT_ORANGE, LIGHT_PURPLE, LIGHT_BLUE, LIGHT_YELLOW, LIGHT_RED, LIGHT_TEAL, LIGHT_GREEN]
for i, (num, who, what, value) in enumerate(lessons):
    bg = bgs[i % len(bgs)]
    cell(ws1, r, 1, num, bg=bg, align="center", bold=True);
    cell(ws1, r, 2, who, bg=bg, bold=True);
    cell(ws1, r, 3, what, bg=bg, bold=True);
    cell(ws1, r, 4, value, bg=bg); rh(ws1, r, 30); r+=1

apply_border(ws1, 7, 1, r-1, 4)

# Shabdartha
r+=1
hdr(ws1, r, 1, "शब्दार्थ (Word Meanings)", TEAL, colspan=4, size=11); rh(ws1, r, 28); r+=1
hdr(ws1, r, 1, "शब्द", TEAL, size=10); hdr(ws1, r, 2, "अर्थ", TEAL, size=10);
hdr(ws1, r, 3, "शब्द", TEAL, size=10); hdr(ws1, r, 4, "अर्थ", TEAL, size=10); rh(ws1, r, 25); r+=1
shabda = [("कांती","तेज / brightness"),("प्रभातकाळ","पहाट / dawn"),("संध्यासमयी","संध्याकाळी / at dusk"),("तराणे","नवीन सुर / new tune")]
for i in range(0, len(shabda), 2):
    bg = LIGHT_TEAL if (i//2)%2==0 else WHITE
    cell(ws1, r, 1, shabda[i][0], bg=bg, bold=True); cell(ws1, r, 2, shabda[i][1], bg=bg)
    if i+1 < len(shabda):
        cell(ws1, r, 3, shabda[i+1][0], bg=bg, bold=True); cell(ws1, r, 4, shabda[i+1][1], bg=bg)
    rh(ws1, r, 25); r+=1
apply_border(ws1, r-len(shabda)//2-1, 1, r-1, 4)

# Dvirukt shabda
r+=1
hdr(ws1, r, 1, "द्विरुक्ती शब्द (Reduplicated Words)", ORANGE, colspan=4, size=11); rh(ws1, r, 28); r+=1
cell(ws1, r, 1, "परिभाषा:", bg=LIGHT_ORANGE, bold=True);
cell(ws1, r, 2, "एकाच शब्दाची पुनरावृत्ती करून बनवलेले शब्द — उदा. चमचम, झुळझुळ", bg=LIGHT_ORANGE, colspan=3); rh(ws1, r, 28); r+=1
dvirukt = [("चमचम (sparkling)","झुळझुळ (rustling)","गडगड (rumbling)","टपटप (dripping)"),
           ("भुरभुर (drizzling)","खळखळ (gurgling)","धडधड (thudding)","फडफड (fluttering)")]
for row_data in dvirukt:
    for ci, word in enumerate(row_data, 1):
        cell(ws1, r, ci, word, bg=LIGHT_ORANGE if r%2==0 else WHITE, bold=True, size=11)
    rh(ws1, r, 28); r+=1
apply_border(ws1, r-3, 1, r-1, 4)

r+=1
hdr(ws1, r, 1, "कवितेचा सारांश (Poem Summary)", PURPLE, colspan=4, size=11); rh(ws1, r, 28); r+=1
summary = ("या कवितेत कवयित्री निलम माणगावे सांगतात की निसर्गातील प्रत्येक घटकापासून आपण काहीतरी घेऊ शकतो। "
           "सूर्यापासून रंग, चंद्रापासून शांती, ताऱ्यापासून तेज, फुलापासून गंध, कोकिळाकडून गाणे, "
           "झऱ्यापासून नवा सूर, झाडापासून सावली, मातीपासून जगणे आणि ढगापासून जीवनगाणे घ्यावे। "
           "कवितेचा संदेश: एकत्र राहूया, आनंदाने जगूया.")
cell(ws1, r, 1, summary, bg=LIGHT_PURPLE, colspan=4, size=10); rh(ws1, r, 80); r+=1
apply_border(ws1, r-1, 1, r-1, 4)

# ─────────────────────────────────────────────
# SHEET 2: गमतीदार पत्र
# ─────────────────────────────────────────────
ws2 = wb.create_sheet("2. गमतीदार पत्र")
set_col_widths(ws2, [5, 28, 25, 38])

r = 1
hdr(ws2, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=4); rh(ws2, r, 36); r+=1
hdr(ws2, r, 1, 'पाठ २०: "गमतीदार पत्र" (The Funny Letter)', ORANGE, size=12, colspan=4); rh(ws2, r, 30); r+=1

# Story summary with correct details
hdr(ws2, r, 1, "पाठाचा सारांश (Story Summary)", ORANGE, colspan=4, size=11); rh(ws2, r, 28); r+=1
summary2 = ("मायाला तिच्या काकांचे पत्र येते — पण कागद पूर्णपणे कोरा (blank) आहे! "
            "माया गोंधळते आणि मित्रीण रेश्माला दाखवते. "
            "रेश्माला युक्ती माहीत असते — ती कागद मेणबत्तीच्या ज्योतीजवळ धरते, "
            "आणि जादूने अक्षरे दिसू लागतात! "
            "काकांनी **लिंबाच्या रसाने** पत्र लिहिले होते. "
            "लिंबाचा रस सुकल्यावर दिसत नाही — पण उष्णतेने तो तपकिरी होतो आणि दिसतो.")
cell(ws2, r, 1, summary2, bg=LIGHT_ORANGE, colspan=4, size=10); rh(ws2, r, 90); r+=1
apply_border(ws2, r-1, 1, r-1, 4)

# Characters table
r+=1
hdr(ws2, r, 1, "पात्रे (Characters)", ORANGE, colspan=4, size=11); rh(ws2, r, 28); r+=1
hdr(ws2, r, 1, "पात्र", ORANGE, size=10); hdr(ws2, r, 2, "भूमिका", ORANGE, size=10);
hdr(ws2, r, 3, "पात्र", ORANGE, size=10); hdr(ws2, r, 4, "भूमिका", ORANGE, size=10); rh(ws2, r, 25); r+=1
cell(ws2, r, 1, "माया", bg=LIGHT_ORANGE, bold=True); cell(ws2, r, 2, "पत्र मिळवणारी मुलगी (receiver)", bg=LIGHT_ORANGE)
cell(ws2, r, 3, "रेश्मा", bg=LIGHT_ORANGE, bold=True); cell(ws2, r, 4, "युक्ती माहीत असलेली मित्रीण (knows the trick)", bg=LIGHT_ORANGE); rh(ws2, r, 28); r+=1
cell(ws2, r, 1, "काका", bg=WHITE, bold=True); cell(ws2, r, 2, "पत्र पाठवणारे (letter sender — used lemon juice)", bg=WHITE)
cell(ws2, r, 3, "", bg=WHITE); cell(ws2, r, 4, "", bg=WHITE); rh(ws2, r, 28); r+=1
apply_border(ws2, r-3, 1, r-1, 4)

# Exam trap box
r+=1
c = ws2.cell(row=r, column=1, value="⚠ परीक्षेतील महत्त्वाचा प्रश्न (Exam Trap):\n"
    "प्रश्न: गमतीदार पत्र मध्ये कोणती वैज्ञानिक गोष्ट आहे?\n"
    "उत्तर: लिंबाच्या रसाने लिहिलेले अक्षर उष्णतेने (मेणबत्तीच्या ज्योतीने) दिसते — कारण लिंबाचा रस सुकल्यावर अदृश्य होतो पण उष्णतेने ऑक्सिडाइझ होतो.")
c.font = Font(bold=True, size=11, color="C62828")
c.fill = PatternFill("solid", fgColor="FFF9C4")
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
rh(ws2, r, 90); r+=1
apply_border(ws2, r-1, 1, r-1, 4)

# Parts of a letter
r+=1
hdr(ws2, r, 1, "पत्राचे भाग (Parts of a Letter)", ORANGE, colspan=4, size=11); rh(ws2, r, 28); r+=1
hdr(ws2, r, 1, "अ.क्र.", ORANGE, size=10); hdr(ws2, r, 2, "भाग (Part)", ORANGE, size=10);
hdr(ws2, r, 3, "मराठी नाव", ORANGE, size=10); hdr(ws2, r, 4, "उदाहरण / स्पष्टीकरण", ORANGE, size=10); rh(ws2, r, 28); r+=1

parts = [
    ("१", "Date", "तारीख", "१५ डिसेंबर २०२६"),
    ("२", "Salutation", "संबोधन", "प्रिय मित्रा, / प्रिय आजी,"),
    ("३", "Subject (optional)", "विषय", "पत्राचा विषय थोडक्यात"),
    ("४", "Body", "मजकूर", "पत्राचा मुख्य भाग – सविस्तर माहिती"),
    ("५", "Closing", "समारोप", "तुझा / तुझी मित्र, / आपला / आपली"),
    ("६", "Signature/Name", "नाव / सही", "लेखकाचे नाव"),
]
for i, (num, eng, mar, ex) in enumerate(parts):
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws2, r, 1, num, bg=bg, align="center", bold=True); cell(ws2, r, 2, eng, bg=bg);
    cell(ws2, r, 3, mar, bg=bg, bold=True); cell(ws2, r, 4, ex, bg=bg); rh(ws2, r, 28); r+=1
apply_border(ws2, r-6, 1, r-1, 4)

r+=1
hdr(ws2, r, 1, "शब्दार्थ (Word Meanings)", ORANGE, colspan=4, size=11); rh(ws2, r, 28); r+=1
hdr(ws2, r, 1, "मराठी शब्द", ORANGE, size=10); hdr(ws2, r, 2, "अर्थ (Meaning)", ORANGE, size=10);
hdr(ws2, r, 3, "मराठी शब्द", ORANGE, size=10); hdr(ws2, r, 4, "अर्थ (Meaning)", ORANGE, size=10); rh(ws2, r, 28); r+=1

vocab = [("कोरा कागद", "Blank paper"), ("नवल", "आश्चर्य / wonder"), ("गुपित", "Secret / mystery"), ("लिंबाचा रस", "Lemon juice"),
         ("पत्र", "Letter"), ("पाकीट", "Envelope"), ("टपाल", "Post/Mail"), ("दिनांक", "Date")]
for i in range(0, len(vocab), 2):
    bg = LIGHT_ORANGE if (i//2) % 2 == 0 else WHITE
    cell(ws2, r, 1, vocab[i][0], bg=bg, bold=True); cell(ws2, r, 2, vocab[i][1], bg=bg)
    if i+1 < len(vocab):
        cell(ws2, r, 3, vocab[i+1][0], bg=bg, bold=True); cell(ws2, r, 4, vocab[i+1][1], bg=bg)
    rh(ws2, r, 25); r+=1
apply_border(ws2, r-len(vocab)//2, 1, r-1, 4)

# ─────────────────────────────────────────────
# SHEET 3: व्याकरण - शब्द (Synonyms & Antonyms)
# ─────────────────────────────────────────────
ws3 = wb.create_sheet("3. व्याकरण - शब्द")
set_col_widths(ws3, [5, 28, 48, 5, 28, 28])

r = 1
hdr(ws3, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=6); rh(ws3, r, 36); r+=1
hdr(ws3, r, 1, "व्याकरण: समानार्थी व विरुद्धार्थी शब्द", GREEN, size=12, colspan=6); rh(ws3, r, 30); r+=1

# Synonyms
r+=1
hdr(ws3, r, 1, "समानार्थी शब्द (Synonyms) — समान अर्थ असलेले शब्द", GREEN, colspan=6, size=11); rh(ws3, r, 28); r+=1
hdr(ws3, r, 1, "अ.क्र.", GREEN, size=10); hdr(ws3, r, 2, "शब्द (Word)", GREEN, size=10);
hdr(ws3, r, 3, "समानार्थी शब्द (Synonyms)", GREEN, size=10, colspan=4); rh(ws3, r, 28); r+=1

synonyms = [
    ("१", "आकाश", "गगन, नभ, अंबर"),
    ("२", "पाणी", "जल, वारि, नीर"),
    ("३", "सूर्य", "रवि, दिनकर, भास्कर"),
    ("४", "डोळा", "नयन, नेत्र, लोचन"),
    ("५", "घर", "गृह, निवास, आलय"),
    ("६", "फूल", "पुष्प, कुसुम, सुमन"),
    ("७", "रात्र", "रजनी, निशा, यामिनी"),
    ("८", "वारा", "वायू, मारुत, अनिल"),
    ("९", "मित्र", "सखा, सोबती, दोस्त"),
    ("१०", "पाऊस", "पर्जन्य, वृष्टी"),
    ("११", "राजा", "नृप, भूपाल, नरेश"),
    ("१२", "पृथ्वी", "भूमी, धरा, जमीन"),
]
for i, (num, word, syns) in enumerate(synonyms):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws3, r, 1, num, bg=bg, align="center", bold=True);
    cell(ws3, r, 2, word, bg=bg, bold=True, size=11);
    cell(ws3, r, 3, syns, bg=bg, colspan=4, size=10); rh(ws3, r, 25); r+=1
apply_border(ws3, 5, 1, r-1, 6)

# Antonyms
r+=1
hdr(ws3, r, 1, "विरुद्धार्थी शब्द (Antonyms) — विरुद्ध अर्थ असलेले शब्द", RED, colspan=6, size=11); rh(ws3, r, 28); r+=1
hdr(ws3, r, 1, "अ.क्र.", RED, size=10); hdr(ws3, r, 2, "शब्द (Word)", RED, size=10);
hdr(ws3, r, 3, "विरुद्धार्थी शब्द", RED, size=10); hdr(ws3, r, 4, "अ.क्र.", RED, size=10);
hdr(ws3, r, 5, "शब्द (Word)", RED, size=10); hdr(ws3, r, 6, "विरुद्धार्थी शब्द", RED, size=10); rh(ws3, r, 28); r+=1

antonyms_left = [("१","आनंद","दुःख"),("२","दिवस","रात्र"),("३","मोठा","लहान"),
                 ("४","चांगला","वाईट"),("५","उजवा","डावा"),("६","जड","हलके"),
                 ("७","जुना","नवा"),("८","पाप","पुण्य")]
antonyms_right = [("९","मित्र","शत्रू"),("१०","सत्य","असत्य"),("११","यश","अपयश"),
                  ("१२","थंड","उष्ण"),("१३","वेगवान","संथ"),("१४","कठीण","सोपे"),
                  ("१५","उंच","ठेंगणा"),("१६","स्वच्छ","घाणेरडे")]

for i in range(len(antonyms_left)):
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    l = antonyms_left[i]; ri = antonyms_right[i]
    cell(ws3, r, 1, l[0], bg=bg, align="center", bold=True);
    cell(ws3, r, 2, l[1], bg=bg, bold=True, size=11);
    cell(ws3, r, 3, l[2], bg=bg, bold=True, size=11, color=RED);
    cell(ws3, r, 4, ri[0], bg=bg, align="center", bold=True);
    cell(ws3, r, 5, ri[1], bg=bg, bold=True, size=11);
    cell(ws3, r, 6, ri[2], bg=bg, bold=True, size=11, color=RED); rh(ws3, r, 25); r+=1
apply_border(ws3, r-len(antonyms_left), 1, r-1, 6)

# ─────────────────────────────────────────────
# SHEET 4: व्याकरण - वचन लिंग नाम
# ─────────────────────────────────────────────
ws4 = wb.create_sheet("4. वचन, लिंग, नाम")
set_col_widths(ws4, [5, 28, 28, 5, 28, 28])

r = 1
hdr(ws4, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=6); rh(ws4, r, 36); r+=1
hdr(ws4, r, 1, "व्याकरण: वचन, लिंग, नाम", PURPLE, size=12, colspan=6); rh(ws4, r, 30); r+=1

# Vachan
r+=1
hdr(ws4, r, 1, "वचन (Vachan) — Singular → Plural", PURPLE, colspan=6, size=11); rh(ws4, r, 28); r+=1
cell(ws4, r, 1, "परिभाषा:", bg=LIGHT_PURPLE, bold=True);
cell(ws4, r, 2, "शब्दाची संख्या दर्शवणाऱ्या रूपाला 'वचन' म्हणतात।", bg=LIGHT_PURPLE, colspan=5); rh(ws4, r, 28); r+=1

hdr(ws4, r, 1, "अ.क्र.", PURPLE, size=10); hdr(ws4, r, 2, "एकवचन (Singular)", PURPLE, size=10);
hdr(ws4, r, 3, "अनेकवचन (Plural)", PURPLE, size=10);
hdr(ws4, r, 4, "अ.क्र.", PURPLE, size=10); hdr(ws4, r, 5, "एकवचन", PURPLE, size=10);
hdr(ws4, r, 6, "अनेकवचन", PURPLE, size=10); rh(ws4, r, 28); r+=1

vachan_left = [("१","मुलगा","मुले"),("२","मुलगी","मुली"),("३","झाड","झाडे"),
               ("४","पान","पाने"),("५","फूल","फुले"),("६","घर","घरे"),("७","नदी","नद्या")]
vachan_right = [("८","वही","वह्या"),("९","आई","आया"),("१०","डोळा","डोळे"),
                ("११","पुस्तक","पुस्तके"),("१२","पक्षी","पक्षी (same)"),
                ("१३","पाय","पाय (same)"),("१४","हात","हात (same)")]

for i in range(len(vachan_left)):
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    l = vachan_left[i]; ri = vachan_right[i]
    cell(ws4, r, 1, l[0], bg=bg, align="center", bold=True);
    cell(ws4, r, 2, l[1], bg=bg, bold=True, size=11);
    cell(ws4, r, 3, l[2], bg=bg, size=11, color=PURPLE);
    cell(ws4, r, 4, ri[0], bg=bg, align="center", bold=True);
    cell(ws4, r, 5, ri[1], bg=bg, bold=True, size=11);
    cell(ws4, r, 6, ri[2], bg=bg, size=11, color=PURPLE); rh(ws4, r, 25); r+=1
apply_border(ws4, 6, 1, r-1, 6)

# Ling
r+=1
hdr(ws4, r, 1, "लिंग (Ling) — Gender", TEAL, colspan=6, size=11); rh(ws4, r, 28); r+=1
cell(ws4, r, 1, "परिभाषा:", bg=LIGHT_TEAL, bold=True);
cell(ws4, r, 2, "शब्दाचे स्त्री, पुरुष किंवा नपुंसक हे भेद दर्शवणाऱ्या रूपाला 'लिंग' म्हणतात।", bg=LIGHT_TEAL, colspan=5); rh(ws4, r, 28); r+=1

hdr(ws4, r, 1, "लिंग प्रकार", TEAL, size=10); hdr(ws4, r, 2, "अर्थ", TEAL, size=10);
hdr(ws4, r, 3, "उदाहरणे", TEAL, size=10, colspan=4); rh(ws4, r, 28); r+=1
ling_data = [("पुल्लिंग (M)", "Male/Masculine", "मुलगा, राजा, देव, सिंह, घोडा, हत्ती, बैल"),
             ("स्त्रीलिंग (F)", "Female/Feminine", "मुलगी, राणी, देवी, सिंहीण, घोडी, हत्तीण, गाय"),
             ("नपुंसकलिंग (N)", "Neuter", "झाड, घर, पुस्तक, आकाश, पाणी, फूल")]
bgs2 = [LIGHT_BLUE, LIGHT_RED, LIGHT_GREEN]
for i, (ling, meaning, examples) in enumerate(ling_data):
    cell(ws4, r, 1, ling, bg=bgs2[i], bold=True, size=11);
    cell(ws4, r, 2, meaning, bg=bgs2[i]);
    cell(ws4, r, 3, examples, bg=bgs2[i], colspan=4); rh(ws4, r, 28); r+=1
apply_border(ws4, r-3, 1, r-1, 6)

# Nouns
r+=1
hdr(ws4, r, 1, "नाम आणि त्याचे प्रकार (Nouns and Types)", GREEN, colspan=6, size=11); rh(ws4, r, 28); r+=1
cell(ws4, r, 1, "परिभाषा:", bg=LIGHT_GREEN, bold=True);
cell(ws4, r, 2, "एखाद्या व्यक्ती, वस्तू, ठिकाण किंवा गुणाच्या नावाला 'नाम' म्हणतात।", bg=LIGHT_GREEN, colspan=5); rh(ws4, r, 28); r+=1

hdr(ws4, r, 1, "प्रकार (Type)", GREEN, size=10); hdr(ws4, r, 2, "इंग्रजी नाव", GREEN, size=10);
hdr(ws4, r, 3, "उदाहरणे (Examples)", GREEN, size=10, colspan=4); rh(ws4, r, 28); r+=1
nouns = [("सामान्य नाम", "Common Noun", "मुलगा, शहर, नदी, पुस्तक, झाड"),
         ("विशेष नाम", "Proper Noun", "राम, मुंबई, गंगा, रामायण, नाताळ"),
         ("भाववाचक नाम", "Abstract Noun", "आनंद, दुःख, शहाणपण, धैर्य, प्रेम"),
         ("समूहवाचक नाम", "Collective Noun", "झुंड, समूह, गर्दी, सैन्य, कळप")]
bgs3 = [LIGHT_GREEN, LIGHT_TEAL, LIGHT_ORANGE, LIGHT_PURPLE]
for i, (ntype, eng, examples) in enumerate(nouns):
    cell(ws4, r, 1, ntype, bg=bgs3[i], bold=True, size=11);
    cell(ws4, r, 2, eng, bg=bgs3[i]);
    cell(ws4, r, 3, examples, bg=bgs3[i], colspan=4); rh(ws4, r, 28); r+=1
apply_border(ws4, r-4, 1, r-1, 6)

# ─────────────────────────────────────────────
# SHEET 5: विराम चिन्ह
# ─────────────────────────────────────────────
ws5 = wb.create_sheet("5. विराम चिन्ह")
set_col_widths(ws5, [5, 32, 12, 24, 44])

r = 1
hdr(ws5, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=5); rh(ws5, r, 36); r+=1
hdr(ws5, r, 1, "विराम चिन्ह (Punctuation Marks)", ORANGE, size=12, colspan=5); rh(ws5, r, 30); r+=1
cell(ws5, r, 1, "परिभाषा:", bg=LIGHT_ORANGE, bold=True);
cell(ws5, r, 2, "लिखित भाषेत अर्थ स्पष्ट करण्यासाठी वापरल्या जाणाऱ्या चिन्हांना 'विराम चिन्ह' म्हणतात।", bg=LIGHT_ORANGE, colspan=4); rh(ws5, r, 32); r+=1

r+=1
hdr(ws5, r, 1, "चिन्हाचे नाव (Name)", ORANGE, size=10); hdr(ws5, r, 2, "चिन्ह (Symbol)", ORANGE, size=10);
hdr(ws5, r, 3, "इंग्रजी नाव", ORANGE, size=10); hdr(ws5, r, 4, "वापर (Use)", ORANGE, size=10);
hdr(ws5, r, 5, "उदाहरण (Example)", ORANGE, size=10); rh(ws5, r, 28); r+=1

punctuation = [
    ("पूर्णविराम", ".", "Full Stop", "वाक्य पूर्ण झाल्यावर", "राम शाळेत जातो."),
    ("स्वल्पविराम", ",", "Comma", "लहान थांबा / यादी", "राम, श्याम आणि मोहन खेळतात."),
    ("अर्धविराम", ";", "Semicolon", "दोन संबंधित वाक्यांमधे", "तो थकला होता; तरीही थांबला नाही."),
    ("प्रश्नचिन्ह", "?", "Question Mark", "प्रश्न विचारताना", "तुझे नाव काय आहे?"),
    ("उद्गारचिन्ह", "!", "Exclamation Mark", "आश्चर्य / भावना व्यक्त करताना", "अरे वा! किती छान!"),
    ("उद्धरण चिन्ह", '\"  \"', "Quotation Marks", "कोणाचे बोलणे / उद्धरण", "\"मेहनत केल्याशिवाय यश मिळत नाही\""),
    ("अपसारण चिन्ह", "'", "Apostrophe", "संक्षेप / possession", "राम'च्या (Ram's)"),
    ("संयोग चिन्ह", "-", "Hyphen", "दोन शब्द जोडताना", "शाळा-कॉलेज, आई-बाबा"),
]

for i, (name, sym, eng, use, example) in enumerate(punctuation):
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws5, r, 1, name, bg=bg, bold=True, size=11);
    cell(ws5, r, 2, sym, bg=bg, bold=True, size=16, align="center");
    cell(ws5, r, 3, eng, bg=bg);
    cell(ws5, r, 4, use, bg=bg);
    cell(ws5, r, 5, example, bg=bg); rh(ws5, r, 28); r+=1
apply_border(ws5, 5, 1, r-1, 5)

r+=1
hdr(ws5, r, 1, "जलद उजळणी (Quick Revision Points)", TEAL, colspan=5, size=11); rh(ws5, r, 28); r+=1
quick_pts = [
    "• समानार्थी शब्द म्हणजे समान अर्थ असलेले शब्द — उदा. आकाश = गगन = नभ",
    "• विरुद्धार्थी शब्द म्हणजे विरुद्ध अर्थ असलेले शब्द — उदा. आनंद ↔ दुःख",
    "• एकवचन = एक, अनेकवचन = एकापेक्षा जास्त — उदा. मुलगा → मुले",
    "• पुल्लिंग = पुरुषजाती, स्त्रीलिंग = स्त्रीजाती, नपुंसकलिंग = अन्य",
    "• सामान्य नाम = सर्वसाधारण नाव; विशेष नाम = एखाद्याचे खास नाव",
    "• भाववाचक नाम = गुण / भाव दर्शवते; समूहवाचक नाम = समूह दर्शवते",
    "• पत्राचे भाग: तारीख → संबोधन → विषय → मजकूर → समारोप → सही",
]
for pt in quick_pts:
    cell(ws5, r, 1, pt, bg=LIGHT_TEAL, colspan=5, size=10); rh(ws5, r, 25); r+=1
apply_border(ws5, r-len(quick_pts), 1, r-1, 5)

# ─────────────────────────────────────────────
# SHEET 6: प्रामाणिक इस्त्रीवाला
# ─────────────────────────────────────────────
ws6 = wb.create_sheet("6. प्रामाणिक इस्त्रीवाला")
set_col_widths(ws6, [5, 32, 50])

r = 1
hdr(ws6, r, 1, "मराठी - इयत्ता ५वी | Vol 2 पुनरावृत्ती", TEAL, size=14, colspan=3); rh(ws6, r, 36); r+=1
hdr(ws6, r, 1, 'पाठ २३: "प्रामाणिक इस्त्रीवाला" (The Honest Ironing Man)', GREEN, size=12, colspan=3); rh(ws6, r, 30); r+=1

cell(ws6, r, 1, "पाठाचा प्रकार:", bg=LIGHT_GREEN, bold=True);
cell(ws6, r, 2, "गोष्ट (Story)", bg=LIGHT_GREEN, colspan=2); rh(ws6, r, 25); r+=1
cell(ws6, r, 1, "मुख्य विषय:", bg=LIGHT_GREEN, bold=True);
cell(ws6, r, 2, "प्रामाणिकपणा (Honesty)", bg=LIGHT_GREEN, colspan=2, bold=True, size=11); rh(ws6, r, 25); r+=1
cell(ws6, r, 1, "📖 नोंद:", bg=LIGHT_YELLOW, bold=True);
cell(ws6, r, 2, "या पाठाचा संपूर्ण मजकूर सुलभभारती पाठ्यपुस्तक पृष्ठ ४१–४३ वरून वाचा.", bg=LIGHT_YELLOW, colspan=2); rh(ws6, r, 28); r+=1
apply_border(ws6, 3, 1, r-1, 3)

r+=1
hdr(ws6, r, 1, "महत्त्वाचे प्रश्न-उत्तरे (Expected Exam Q&A)", GREEN, colspan=3, size=11); rh(ws6, r, 28); r+=1
hdr(ws6, r, 1, "अ.क्र.", GREEN, size=10); hdr(ws6, r, 2, "प्रश्न (Question)", GREEN, size=10);
hdr(ws6, r, 3, "उत्तर (Answer)", GREEN, size=10); rh(ws6, r, 28); r+=1

qa = [
    ("१", "इस्त्रीवाला म्हणजे काय?", "कपडे इस्त्री करणारी व्यक्ती — ज्याचा व्यवसाय कपडे प्रेस करण्याचा असतो."),
    ("२", "या पाठाचा विषय (मुख्य संदेश) काय आहे?", "प्रामाणिकपणा — इस्त्रीवाल्याने प्रामाणिकपणे वागून उत्तम उदाहरण घालून दिले."),
    ("३", "प्रामाणिकपणा म्हणजे काय?", "प्रामाणिकपणा म्हणजे खरे बोलणे, खरे वागणे आणि दुसऱ्यांशी प्रामाणिक असणे — कोणतीही फसवणूक न करणे."),
    ("४", "या पाठातून आपल्याला काय संदेश मिळतो?", "प्रामाणिकपणाने वागल्यामुळे समाजात मान-सन्मान मिळतो. प्रामाणिक माणूस नेहमी यशस्वी होतो."),
    ("५", "इस्त्रीवाल्याने काय केले? (पाठ वाचल्यानंतर उत्तर द्या)", "पाठ्यपुस्तक पृष्ठ ४१–४३ वाचा आणि मुख्य प्रसंग लिहा."),
]
bgs_qa = [LIGHT_GREEN, WHITE, LIGHT_GREEN, WHITE, LIGHT_GREEN]
for i, (num, q, a) in enumerate(qa):
    bg = bgs_qa[i]
    cell(ws6, r, 1, num, bg=bg, align="center", bold=True);
    cell(ws6, r, 2, q, bg=bg, bold=True);
    cell(ws6, r, 3, a, bg=bg); rh(ws6, r, 50); r+=1
apply_border(ws6, 7, 1, r-1, 3)

r+=1
hdr(ws6, r, 1, "संबंधित शब्दसंग्रह (Related Vocabulary)", TEAL, colspan=3, size=11); rh(ws6, r, 28); r+=1
hdr(ws6, r, 1, "शब्द", TEAL, size=10); hdr(ws6, r, 2, "अर्थ", TEAL, size=10);
hdr(ws6, r, 3, "वाक्यात उपयोग", TEAL, size=10); rh(ws6, r, 25); r+=1
vocab6 = [
    ("प्रामाणिक", "Honest, Truthful", "प्रामाणिक माणूस नेहमी खरे बोलतो."),
    ("प्रामाणिकपणा", "Honesty", "प्रामाणिकपणा हा सर्वोत्तम गुण आहे."),
    ("इस्त्री", "Iron (clothes)", "त्याने कपड्यांना इस्त्री केली."),
    ("व्यवसाय", "Profession/Business", "त्याचा व्यवसाय इस्त्री करण्याचा आहे."),
    ("सन्मान", "Respect/Honor", "प्रामाणिक माणसाला सन्मान मिळतो."),
]
for i, (word, meaning, sentence) in enumerate(vocab6):
    bg = LIGHT_TEAL if i%2==0 else WHITE
    cell(ws6, r, 1, word, bg=bg, bold=True); cell(ws6, r, 2, meaning, bg=bg);
    cell(ws6, r, 3, sentence, bg=bg); rh(ws6, r, 28); r+=1
apply_border(ws6, r-5, 1, r-1, 3)

OUT = "/Users/gchauhan/Downloads/Grade 5/Grade5_Marathi_Vol2_Revision_Notes.xlsx"
wb.save(OUT)
print(f"Saved: {OUT}")
