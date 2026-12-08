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
# Sheet 1: पाठ 6 - तवांग पत्र
# ─────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "पाठ 6 - तवांग पत्र"
set_col_widths(ws1, [5, 28, 45, 28])

hdr(ws1, 1, 1, "🏔️  पाठ 6: पोते का पत्र दादाजी के नाम  🏔️", TEAL, size=14, colspan=4)
rh(ws1, 1, 40)

hdr(ws1, 2, 1, "पाठ परिचय (Summary)", BLUE, size=11, colspan=4)
rh(ws1, 2, 28)

cell(ws1, 3, 1, "📖", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws1, 3, 2, "पत्र लेखक:", bg=LIGHT_BLUE, bold=True)
cell(ws1, 3, 3, "मानु (Manu) — एक बच्चा जो तवांग में रहता है", bg=LIGHT_BLUE)
cell(ws1, 3, 4, "", bg=LIGHT_BLUE)
rh(ws1, 3, 25)

cell(ws1, 4, 1, "📬", bg=WHITE, bold=True, align="center")
cell(ws1, 4, 2, "पत्र किसको:", bg=WHITE, bold=True)
cell(ws1, 4, 3, "दादाजी को — तवांग घूमने आने का निमंत्रण देने के लिए", bg=WHITE)
cell(ws1, 4, 4, "", bg=WHITE)
rh(ws1, 4, 25)

cell(ws1, 5, 1, "🌄", bg=LIGHT_TEAL, bold=True, align="center")
cell(ws1, 5, 2, "तवांग कहाँ है:", bg=LIGHT_TEAL, bold=True)
cell(ws1, 5, 3, "अरुणाचल प्रदेश राज्य में — भारत में सबसे पहले सूर्योदय होता है यहाँ", bg=LIGHT_TEAL)
cell(ws1, 5, 4, "", bg=LIGHT_TEAL)
rh(ws1, 5, 25)

r = 6
hdr(ws1, r, 1, "⭐ तवांग के बारे में महत्वपूर्ण तथ्य (Key Facts Table)", ORANGE, size=11, colspan=4)
rh(ws1, r, 28); r += 1

headers_r = r
hdr(ws1, r, 1, "क्र.", ORANGE, size=10)
hdr(ws1, r, 2, "विषय (Topic)", ORANGE, size=10)
hdr(ws1, r, 3, "जानकारी (Information)", ORANGE, size=10)
hdr(ws1, r, 4, "मुख्य शब्द (Keywords)", ORANGE, size=10)
rh(ws1, r, 28); r += 1

facts = [
    ("1", "जनजाति (Tribe)", "मोनपा जनजाति — तवांग की मुख्य जनजाति", "मोनपा"),
    ("2", "घर (Houses)", "पत्थर और लकड़ी के तख्तों से बने, ढलवाँ छत (बर्फ के लिए)", "ढलवाँ छत, अंगीठी"),
    ("3", "त्योहार (Festival)", "लोसार — तिब्बती नव वर्ष, गोम्पे में मनाया जाता है", "लोसार"),
    ("4", "पूजास्थल (Worship)", "गोम्पा — बौद्ध मठ, बड़ी बुद्ध प्रतिमा, घी के दीप", "गोम्पा, लामा"),
    ("5", "बौद्ध भिक्षु (Monks)", "लामा — गोम्पे में पवित्र ग्रंथ पढ़ते हैं", "लामा"),
    ("6", "पहनावा (Dress)", "महिलाएँ कमर में एक चौड़ा कपड़ा लपेटती हैं", "पारंपरिक वस्त्र"),
    ("7", "खान-पान (Food)", "मक्खन वाली चाय (butter tea) पीते हैं", "मक्खन चाय"),
    ("8", "मौसम (Weather)", "दिसंबर से अप्रैल तक पहाड़ बर्फ से ढके रहते हैं", "बर्फ, ठंड"),
]

bgs = [LIGHT_TEAL, LIGHT_YELLOW, LIGHT_TEAL, LIGHT_YELLOW, LIGHT_TEAL, LIGHT_YELLOW, LIGHT_TEAL, LIGHT_YELLOW]
for i, (num, topic, info, kw) in enumerate(facts):
    bg = bgs[i]
    cell(ws1, r, 1, num, bg=bg, align="center", bold=True)
    cell(ws1, r, 2, topic, bg=bg, bold=True)
    cell(ws1, r, 3, info, bg=bg)
    cell(ws1, r, 4, kw, bg=bg)
    rh(ws1, r, 30); r += 1

apply_border(ws1, headers_r, 1, r-1, 4)

r += 1
hdr(ws1, r, 1, "📝 महत्वपूर्ण शब्दार्थ (Vocabulary)", GREEN, size=11, colspan=4)
rh(ws1, r, 28); r += 1
hdr(ws1, r, 1, "शब्द", GREEN, size=10)
hdr(ws1, r, 2, "अर्थ (Hindi)", GREEN, size=10)
hdr(ws1, r, 3, "Meaning (English)", GREEN, size=10)
hdr(ws1, r, 4, "वाक्य प्रयोग", GREEN, size=10)
rh(ws1, r, 28); rv = r; r += 1

vocab = [
    ("गोम्पा", "बौद्ध मठ", "Buddhist monastery", "गोम्पे में बड़ी बुद्ध प्रतिमा है।"),
    ("लामा", "बौद्ध भिक्षु", "Buddhist monk", "लामा गोम्पे में ग्रंथ पढ़ते हैं।"),
    ("लोसार", "तिब्बती नव वर्ष", "Tibetan New Year", "लोसार त्योहार गोम्पे में मनाया जाता है।"),
    ("अंगीठी", "आग जलाने की जगह", "Fireplace/Brazier", "ठंड में अंगीठी जलाई जाती है।"),
    ("मोनपा", "तवांग की जनजाति", "A tribe of Tawang", "मोनपा लोग पत्थर के घर बनाते हैं।"),
    ("ढलवाँ छत", "झुकी हुई छत", "Slanted/Sloping roof", "बर्फ हटाने के लिए ढलवाँ छत होती है।"),
    ("घी दीप", "घी के दीपक", "Ghee lamps", "गोम्पे में घी दीप जलते हैं।"),
    ("बौद्ध", "बुद्ध धर्म से संबंधित", "Buddhist", "तवांग में बौद्ध धर्म के लोग रहते हैं।"),
]
for i, (w, h, e, s) in enumerate(vocab):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws1, r, 1, w, bg=bg, bold=True)
    cell(ws1, r, 2, h, bg=bg)
    cell(ws1, r, 3, e, bg=bg)
    cell(ws1, r, 4, s, bg=bg)
    rh(ws1, r, 28); r += 1

apply_border(ws1, rv, 1, r-1, 4)

r += 1
hdr(ws1, r, 1, "❓ संभावित परीक्षा प्रश्न और उत्तर", PURPLE, size=11, colspan=4)
rh(ws1, r, 28); r += 1

qa = [
    ("Q1", "तवांग किस राज्य में स्थित है?", "तवांग अरुणाचल प्रदेश राज्य में स्थित है।"),
    ("Q2", "मोनपा जनजाति के घर कैसे होते हैं?", "मोनपा लोग पत्थर और लकड़ी के तख्तों से घर बनाते हैं। उनकी छत ढलवाँ होती है ताकि बर्फ सरक जाए। ठंड के लिए अंगीठी होती है।"),
    ("Q3", "गोम्पा क्या है? वहाँ क्या होता है?", "गोम्पा एक बौद्ध मठ है। वहाँ बड़ी बुद्ध प्रतिमा है, घी के दीप जलते हैं और लामा पवित्र ग्रंथ पढ़ते हैं।"),
    ("Q4", "लोसार त्योहार क्या है?", "लोसार तिब्बती नव वर्ष है। यह गोम्पे में नृत्य-नाटक के साथ मनाया जाता है।"),
    ("Q5", "मानु ने दादाजी को क्यों पत्र लिखा?", "मानु ने दादाजी को तवांग घूमने आने का निमंत्रण देने के लिए पत्र लिखा।"),
]
for q, question, answer in qa:
    cell(ws1, r, 1, q, bg=LIGHT_PURPLE, bold=True, align="center")
    cell(ws1, r, 2, question, bg=LIGHT_PURPLE, bold=True, colspan=2)
    cell(ws1, r, 4, "", bg=LIGHT_PURPLE)
    rh(ws1, r, 28); r += 1
    cell(ws1, r, 1, "✅", bg=WHITE, align="center")
    cell(ws1, r, 2, "उत्तर:", bg=WHITE, bold=True)
    cell(ws1, r, 3, answer, bg=LIGHT_YELLOW, colspan=2)
    rh(ws1, r, 40); r += 1

r += 1
hdr(ws1, r, 1, "✉️ पत्र लेखन टिप्स (Letter Writing Tips)", TEAL, size=11, colspan=4)
rh(ws1, r, 28); r += 1
tips = [
    ("1", "प्रारूप:", "बाईं ओर तारीख → प्रिय (नाम) → विषय → मुख्य भाग → आपका (नाम)"),
    ("2", "भाषा:", "सरल, स्पष्ट हिंदी; विनम्र शब्दों का प्रयोग"),
    ("3", "मुख्य बातें:", "तवांग की खूबसूरती, मोनपा लोग, गोम्पा, लोसार त्योहार का उल्लेख करें"),
    ("4", "लंबाई:", "80-100 शब्द (परीक्षा में पूछे जाने पर)"),
]
for num, t, d in tips:
    cell(ws1, r, 1, num, bg=LIGHT_TEAL, bold=True, align="center")
    cell(ws1, r, 2, t, bg=LIGHT_TEAL, bold=True)
    cell(ws1, r, 3, d, bg=LIGHT_TEAL, colspan=2)
    rh(ws1, r, 28); r += 1

apply_border(ws1, 1, 1, r-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 2: पाठ 3 - मैं हूँ मुंबई
# ─────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("पाठ 3 - मैं हूँ मुंबई")
set_col_widths(ws2, [5, 28, 45, 28])

hdr(ws2, 1, 1, "🌆  पाठ 3: मैं हूँ मुंबई  🌆", BLUE, size=14, colspan=4)
rh(ws2, 1, 40)

hdr(ws2, 2, 1, "पाठ परिचय (Summary)", TEAL, size=11, colspan=4)
rh(ws2, 2, 28)

intro_text = "इस पाठ में मुंबई शहर को मानवीय रूप (Personification) दिया गया है। मुंबई स्वयं अपनी कहानी सुनाती है। यह भारत की आर्थिक राजधानी, बॉलीवुड की जननी और 'मायानगरी' के रूप में जानी जाती है।"
cell(ws2, 3, 1, "📖", bg=LIGHT_BLUE, align="center")
cell(ws2, 3, 2, "पाठ का सार:", bg=LIGHT_BLUE, bold=True)
cell(ws2, 3, 3, intro_text, bg=LIGHT_BLUE, colspan=2)
rh(ws2, 3, 50)

r2 = 4
hdr(ws2, r2, 1, "⭐ मुंबई के बारे में महत्वपूर्ण तथ्य", ORANGE, size=11, colspan=4)
rh(ws2, r2, 28); r2 += 1
hdr(ws2, r2, 1, "क्र.", ORANGE, size=10)
hdr(ws2, r2, 2, "विषय", ORANGE, size=10)
hdr(ws2, r2, 3, "जानकारी", ORANGE, size=10)
hdr(ws2, r2, 4, "मुख्य शब्द", ORANGE, size=10)
rh(ws2, r2, 28); rv2 = r2; r2 += 1

mumbai_facts = [
    ("1", "उपनाम (Nicknames)", "आर्थिक राजधानी, मायानगरी, सपनों का शहर, बंबई", "मायानगरी"),
    ("2", "उद्योग (Industry)", "भारत का प्रमुख वित्तीय केंद्र, शेयर बाजार (BSE)", "वित्त, बॉम्बे स्टॉक"),
    ("3", "बॉलीवुड (Bollywood)", "हिंदी फिल्म उद्योग — फिल्मी दुनिया का घर", "बॉलीवुड, फिल्म"),
    ("4", "प्रसिद्ध स्थल (Landmarks)", "गेटवे ऑफ इंडिया, मरीन ड्राइव, एलिफेंटा गुफाएँ", "गेटवे, मरीन ड्राइव"),
    ("5", "समुद्र तट (Beaches)", "जुहू बीच, चौपाटी बीच — मनोरंजन के स्थान", "जुहू, चौपाटी"),
    ("6", "परिवहन (Transport)", "लोकल ट्रेन — मुंबई की जीवन रेखा (lifeline)", "लोकल ट्रेन"),
    ("7", "विविधता (Diversity)", "पूरे भारत से लोग यहाँ रहते हैं — 'सपनों का शहर'", "विविधता"),
    ("8", "नींद (Sleep)", "यह शहर कभी नहीं सोता — 24x7 सक्रिय", "नहीं सोता"),
]
for i, (n, t, info, kw) in enumerate(mumbai_facts):
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    cell(ws2, r2, 1, n, bg=bg, bold=True, align="center")
    cell(ws2, r2, 2, t, bg=bg, bold=True)
    cell(ws2, r2, 3, info, bg=bg)
    cell(ws2, r2, 4, kw, bg=bg)
    rh(ws2, r2, 28); r2 += 1

apply_border(ws2, rv2, 1, r2-1, 4)

r2 += 1
hdr(ws2, r2, 1, "📝 महत्वपूर्ण शब्दार्थ", GREEN, size=11, colspan=4)
rh(ws2, r2, 28); r2 += 1
hdr(ws2, r2, 1, "शब्द", GREEN, size=10)
hdr(ws2, r2, 2, "अर्थ", GREEN, size=10)
hdr(ws2, r2, 3, "English", GREEN, size=10)
hdr(ws2, r2, 4, "वाक्य", GREEN, size=10)
rh(ws2, r2, 28); rv2b = r2; r2 += 1

vocab2 = [
    ("मायानगरी", "जादुई शहर", "City of dreams/magic", "मुंबई को मायानगरी कहते हैं।"),
    ("जीवन रेखा", "सबसे ज़रूरी साधन", "Lifeline", "लोकल ट्रेन मुंबई की जीवन रेखा है।"),
    ("मानवीकरण", "निर्जीव को सजीव रूप", "Personification", "पाठ में मुंबई का मानवीकरण है।"),
    ("आर्थिक राजधानी", "व्यापार का केंद्र", "Financial capital", "मुंबई भारत की आर्थिक राजधानी है।"),
    ("बॉलीवुड", "हिंदी फिल्म उद्योग", "Hindi film industry", "बॉलीवुड की फिल्में पूरी दुनिया में देखी जाती हैं।"),
]
for i, (w, h, e, s) in enumerate(vocab2):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws2, r2, 1, w, bg=bg, bold=True)
    cell(ws2, r2, 2, h, bg=bg)
    cell(ws2, r2, 3, e, bg=bg)
    cell(ws2, r2, 4, s, bg=bg)
    rh(ws2, r2, 28); r2 += 1

apply_border(ws2, rv2b, 1, r2-1, 4)

r2 += 1
hdr(ws2, r2, 1, "❓ संभावित परीक्षा प्रश्न और उत्तर", PURPLE, size=11, colspan=4)
rh(ws2, r2, 28); r2 += 1

qa2 = [
    ("Q1", "मुंबई को 'मायानगरी' क्यों कहते हैं?", "मुंबई को 'मायानगरी' इसलिए कहते हैं क्योंकि यहाँ बॉलीवुड है, हर कोई अपने सपने पूरे करने आता है। यह शहर जादुई लगता है — रोशनी, दौलत और फिल्मों की दुनिया यहाँ बसती है।"),
    ("Q2", "लोकल ट्रेन को मुंबई की जीवन रेखा क्यों कहते हैं?", "लोकल ट्रेन मुंबई की जीवन रेखा है क्योंकि लाखों लोग रोज़ इसी से काम पर जाते हैं। इसके बिना मुंबई ठहर जाएगी।"),
    ("Q3", "मुंबई के प्रसिद्ध स्थलों के नाम लिखिए।", "मुंबई के प्रसिद्ध स्थल: गेटवे ऑफ इंडिया, मरीन ड्राइव (रानी का हार), एलिफेंटा गुफाएँ, जुहू बीच, चौपाटी बीच, नरीमन पॉइंट।"),
    ("Q4", "इस पाठ में कौन-सा अलंकार है? उदाहरण दीजिए।", "इस पाठ में मानवीकरण अलंकार है। मुंबई स्वयं बोलती है — 'मैं हूँ मुंबई।' निर्जीव शहर को सजीव बनाया गया है।"),
]
for q, question, answer in qa2:
    cell(ws2, r2, 1, q, bg=LIGHT_PURPLE, bold=True, align="center")
    cell(ws2, r2, 2, question, bg=LIGHT_PURPLE, bold=True, colspan=2)
    cell(ws2, r2, 4, "", bg=LIGHT_PURPLE)
    rh(ws2, r2, 28); r2 += 1
    cell(ws2, r2, 1, "✅", bg=WHITE, align="center")
    cell(ws2, r2, 2, "उत्तर:", bg=WHITE, bold=True)
    cell(ws2, r2, 3, answer, bg=LIGHT_YELLOW, colspan=2)
    rh(ws2, r2, 45); r2 += 1

apply_border(ws2, 1, 1, r2-1, 4)

# ─────────────────────────────────────────────────────────────
# Sheet 3: विशेषण
# ─────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("विशेषण")
set_col_widths(ws3, [5, 25, 20, 40, 20])

hdr(ws3, 1, 1, "📚  विशेषण (Adjectives / Visheshan)  📚", GREEN, size=14, colspan=5)
rh(ws3, 1, 40)

hdr(ws3, 2, 1, "परिभाषा (Definition)", TEAL, size=11, colspan=5)
rh(ws3, 2, 28)
cell(ws3, 3, 1, "📖", bg=LIGHT_TEAL, align="center")
cell(ws3, 3, 2, "विशेषण:", bg=LIGHT_TEAL, bold=True)
cell(ws3, 3, 3, "जो शब्द संज्ञा या सर्वनाम की विशेषता (गुण, दोष, संख्या, मात्रा) बताते हैं, वे विशेषण कहलाते हैं।", bg=LIGHT_TEAL, colspan=3)
rh(ws3, 3, 35)
cell(ws3, 4, 1, "📖", bg=LIGHT_GREEN, align="center")
cell(ws3, 4, 2, "विशेष्य:", bg=LIGHT_GREEN, bold=True)
cell(ws3, 4, 3, "जिस संज्ञा/सर्वनाम की विशेषता बताई जाए, उसे विशेष्य कहते हैं।  उदाहरण: 'नीला आकाश' में 'नीला' = विशेषण, 'आकाश' = विशेष्य", bg=LIGHT_GREEN, colspan=3)
rh(ws3, 4, 35)

r3 = 5
hdr(ws3, r3, 1, "⭐ विशेषण के चार भेद (4 Types of Adjectives)", ORANGE, size=11, colspan=5)
rh(ws3, r3, 28); r3 += 1

hdr(ws3, r3, 1, "क्र.", ORANGE, size=10)
hdr(ws3, r3, 2, "भेद (Type)", ORANGE, size=10)
hdr(ws3, r3, 3, "पहचान (How to identify)", ORANGE, size=10)
hdr(ws3, r3, 4, "उदाहरण (Examples)", ORANGE, size=10)
hdr(ws3, r3, 5, "अंग्रेज़ी नाम", ORANGE, size=10)
rh(ws3, r3, 28); rv3 = r3; r3 += 1

types_data = [
    ("1", "गुणवाचक विशेषण", "गुण, रंग, रूप, आकार बताता है", "लाल, नीला, सुंदर, गोल, दयालु, मीठा, कड़वा, मोटा, पतला, लंबा", "Qualitative Adjective"),
    ("2", "संख्यावाचक विशेषण", "संख्या बताता है — 'कितना/कितने'", "तीन, दस, कुछ, सभी, पहला, दूसरा, अनेक, थोड़े, हर", "Numeral Adjective"),
    ("3", "परिमाणवाचक विशेषण", "मात्रा/माप बताता है — 'कितना वज़न/माप'", "दो किलो, थोड़ा, बहुत, कम, ज़्यादा, थोड़ी-सी, ढेर सारा", "Quantitative Adjective"),
    ("4", "सार्वनामिक विशेषण", "सर्वनाम जब संज्ञा से पहले आए", "वह लड़का, यह किताब, कौन बच्चा, कोई काम, जो फूल", "Demonstrative Adjective"),
]
bgs3 = [LIGHT_TEAL, LIGHT_YELLOW, LIGHT_TEAL, LIGHT_YELLOW]
for i, (n, t, h, ex, e) in enumerate(types_data):
    bg = bgs3[i]
    cell(ws3, r3, 1, n, bg=bg, bold=True, align="center")
    cell(ws3, r3, 2, t, bg=bg, bold=True)
    cell(ws3, r3, 3, h, bg=bg)
    cell(ws3, r3, 4, ex, bg=bg)
    cell(ws3, r3, 5, e, bg=bg)
    rh(ws3, r3, 40); r3 += 1

apply_border(ws3, rv3, 1, r3-1, 5)

r3 += 1
hdr(ws3, r3, 1, "✏️ अभ्यास — विशेषण और उसके भेद पहचानिए", PURPLE, size=11, colspan=5)
rh(ws3, r3, 28); r3 += 1
hdr(ws3, r3, 1, "क्र.", PURPLE, size=10)
hdr(ws3, r3, 2, "वाक्य (Sentence)", PURPLE, size=10, colspan=2)
hdr(ws3, r3, 4, "विशेषण", PURPLE, size=10)
hdr(ws3, r3, 5, "भेद (Type)", PURPLE, size=10)
rh(ws3, r3, 28); rv3b = r3; r3 += 1

practice = [
    ("1", "लाल गुलाब बहुत सुंदर है।", "लाल", "गुणवाचक"),
    ("2", "तीन बच्चे खेल रहे हैं।", "तीन", "संख्यावाचक"),
    ("3", "थोड़ा पानी लाओ।", "थोड़ा", "परिमाणवाचक"),
    ("4", "वह लड़की होशियार है।", "वह", "सार्वनामिक"),
    ("5", "मुझे दो किलो आटा चाहिए।", "दो किलो", "परिमाणवाचक"),
    ("6", "यह मकान बहुत पुराना है।", "यह", "सार्वनामिक"),
]
for n, sentence, visheshan, bhed in practice:
    bg = LIGHT_PURPLE if int(n) % 2 == 1 else WHITE
    cell(ws3, r3, 1, n, bg=bg, align="center", bold=True)
    cell(ws3, r3, 2, sentence, bg=bg, colspan=2)
    cell(ws3, r3, 4, visheshan, bg=LIGHT_GREEN, bold=True)
    cell(ws3, r3, 5, bhed, bg=LIGHT_YELLOW)
    rh(ws3, r3, 28); r3 += 1

apply_border(ws3, rv3b, 1, r3-1, 5)

r3 += 1
hdr(ws3, r3, 1, "💡 पहचान की चाल (Quick Tips)", TEAL, size=11, colspan=5)
rh(ws3, r3, 28); r3 += 1
tips3 = [
    ("🎨", "गुणवाचक:", "रंग, रूप, गुण, दोष → 'कैसा/कैसी?' पूछने पर उत्तर"),
    ("🔢", "संख्यावाचक:", "नंबर या क्रम → 'कितने?' पूछने पर उत्तर"),
    ("⚖️", "परिमाणवाचक:", "वज़न या माप → 'कितना?' पूछने पर उत्तर (बिना गिनती के)"),
    ("👆", "सार्वनामिक:", "सर्वनाम जैसे वह/यह/कोई + संज्ञा = सार्वनामिक विशेषण"),
]
for icon, t, d in tips3:
    cell(ws3, r3, 1, icon, bg=LIGHT_TEAL, align="center")
    cell(ws3, r3, 2, t, bg=LIGHT_TEAL, bold=True)
    cell(ws3, r3, 3, d, bg=LIGHT_TEAL, colspan=3)
    rh(ws3, r3, 28); r3 += 1

apply_border(ws3, 1, 1, r3-1, 5)

# ─────────────────────────────────────────────────────────────
# Sheet 4: क्रिया
# ─────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("क्रिया")
set_col_widths(ws4, [5, 28, 20, 38, 18])

hdr(ws4, 1, 1, "🏃  क्रिया (Verbs / Kriya)  🏃", ORANGE, size=14, colspan=5)
rh(ws4, 1, 40)

hdr(ws4, 2, 1, "परिभाषाएँ (Definitions)", TEAL, size=11, colspan=5)
rh(ws4, 2, 28)

cell(ws4, 3, 1, "📖", bg=LIGHT_TEAL, align="center")
cell(ws4, 3, 2, "क्रिया:", bg=LIGHT_TEAL, bold=True)
cell(ws4, 3, 3, "जो शब्द किसी कार्य का करना या होना बताते हैं, उन्हें क्रिया कहते हैं।  Example: खाना, पीना, दौड़ना, लिखना, सोना", bg=LIGHT_TEAL, colspan=3)
rh(ws4, 3, 40)

cell(ws4, 4, 1, "🌱", bg=LIGHT_GREEN, align="center")
cell(ws4, 4, 2, "धातु (Root):", bg=LIGHT_GREEN, bold=True)
cell(ws4, 4, 3, "क्रिया का मूल रूप धातु कहलाता है।  धातु + ना = क्रिया का सामान्य रूप  जैसे: खा→खाना, पी→पीना, चल→चलना, दौड़→दौड़ना", bg=LIGHT_GREEN, colspan=3)
rh(ws4, 4, 50)

r4 = 5
hdr(ws4, r4, 1, "⭐ क्रिया के भेद — कर्म के आधार पर", BLUE, size=11, colspan=5)
rh(ws4, r4, 28); r4 += 1
hdr(ws4, r4, 1, "भेद", BLUE, size=10)
hdr(ws4, r4, 2, "नाम", BLUE, size=10)
hdr(ws4, r4, 3, "परिभाषा", BLUE, size=10)
hdr(ws4, r4, 4, "उदाहरण", BLUE, size=10)
hdr(ws4, r4, 5, "पहचान तरीका", BLUE, size=10)
rh(ws4, r4, 28); rv4 = r4; r4 += 1

cell(ws4, r4, 1, "1", bg=LIGHT_BLUE, bold=True, align="center")
cell(ws4, r4, 2, "सकर्मक क्रिया\n(Transitive)", bg=LIGHT_BLUE, bold=True)
cell(ws4, r4, 3, "जिस क्रिया में कर्म (object) हो", bg=LIGHT_BLUE)
cell(ws4, r4, 4, "• राम ने आम खाया।\n• उमा ने गाय को घास खिलाई।\n• माँ ने खाना बनाया।\n• सीता ने पत्र लिखा।\n• मोहन ने गीत गाया।\n• बच्चे ने दूध पिया।\n• मैंने किताब पढ़ी।\n• उसने बाज़ार जाकर सब्ज़ी खरीदी।", bg=LIGHT_BLUE)
cell(ws4, r4, 5, "क्रिया से 'क्या' या 'किसको' पूछो → उत्तर मिले = सकर्मक", bg=LIGHT_BLUE)
rh(ws4, r4, 90)
r4 += 1

cell(ws4, r4, 1, "2", bg=LIGHT_YELLOW, bold=True, align="center")
cell(ws4, r4, 2, "अकर्मक क्रिया\n(Intransitive)", bg=LIGHT_YELLOW, bold=True)
cell(ws4, r4, 3, "जिस क्रिया में कर्म (object) न हो", bg=LIGHT_YELLOW)
cell(ws4, r4, 4, "• लड़का दौड़ रहा था।\n• पक्षी उड़ते हैं।\n• बच्चा सोया।\n• वह हँसता है।\n• फूल खिला।\n• वह रोया।\n• बादल गरजे।\n• हवा चली।", bg=LIGHT_YELLOW)
cell(ws4, r4, 5, "क्रिया से 'क्या' या 'किसको' पूछो → उत्तर न मिले = अकर्मक", bg=LIGHT_YELLOW)
rh(ws4, r4, 90)
r4 += 1

apply_border(ws4, rv4, 1, r4-1, 5)

r4 += 1
hdr(ws4, r4, 1, "🔗 संयुक्त क्रिया (Compound Verb)", GREEN, size=11, colspan=5)
rh(ws4, r4, 28); r4 += 1
cell(ws4, r4, 1, "📖", bg=LIGHT_GREEN, align="center")
cell(ws4, r4, 2, "परिभाषा:", bg=LIGHT_GREEN, bold=True)
cell(ws4, r4, 3, "दो या दो से अधिक क्रियाओं के मेल से बनी क्रिया संयुक्त क्रिया कहलाती है।", bg=LIGHT_GREEN, colspan=3)
rh(ws4, r4, 35); r4 += 1

cell(ws4, r4, 1, "", bg=LIGHT_GREEN)
cell(ws4, r4, 2, "उदाहरण:", bg=LIGHT_GREEN, bold=True)
cell(ws4, r4, 3, "• वह खाने लगा। (खाना + लगना)\n• वह सो गया। (सोना + जाना)\n• मैं पढ़ सकता हूँ। (पढ़ना + सकना)\n• बच्चा रो पड़ा। (रोना + पड़ना)", bg=LIGHT_GREEN, colspan=3)
rh(ws4, r4, 60); r4 += 1

r4 += 1
hdr(ws4, r4, 1, "✏️ अभ्यास — सकर्मक या अकर्मक? (Practice)", PURPLE, size=11, colspan=5)
rh(ws4, r4, 28); r4 += 1
hdr(ws4, r4, 1, "क्र.", PURPLE, size=10)
hdr(ws4, r4, 2, "वाक्य", PURPLE, size=10, colspan=2)
hdr(ws4, r4, 4, "भेद", PURPLE, size=10)
hdr(ws4, r4, 5, "कारण", PURPLE, size=10)
rh(ws4, r4, 28); rv4b = r4; r4 += 1

kriya_practice = [
    ("1", "उमा ने गाय को घास खिलाई।", "सकर्मक", "'क्या खिलाई?' → घास (कर्म है)"),
    ("2", "लड़का दौड़ रहा था।", "अकर्मक", "'क्या दौड़ा?' → कोई उत्तर नहीं"),
    ("3", "हमें पर्यावरण बचाना चाहिए।", "सकर्मक", "'क्या बचाना?' → पर्यावरण"),
    ("4", "ठंडी-ठंडी हवा चल रही है।", "अकर्मक", "'क्या चल रही है?' → कर्म नहीं"),
    ("5", "वह बहुत अच्छा अभिनय करता है।", "अकर्मक", "'क्या करता है?' → अभिनय (भाव)"),
    ("6", "राम ने आम खाया।", "सकर्मक", "'क्या खाया?' → आम"),
]
for n, sentence, bhed, reason in kriya_practice:
    bg = LIGHT_PURPLE if int(n) % 2 == 1 else WHITE
    cell(ws4, r4, 1, n, bg=bg, align="center", bold=True)
    cell(ws4, r4, 2, sentence, bg=bg, colspan=2)
    cell(ws4, r4, 4, bhed, bg=LIGHT_GREEN if bhed == "सकर्मक" else LIGHT_ORANGE, bold=True)
    cell(ws4, r4, 5, reason, bg=bg)
    rh(ws4, r4, 28); r4 += 1

apply_border(ws4, rv4b, 1, r4-1, 5)
apply_border(ws4, 1, 1, r4-1, 5)

# ─────────────────────────────────────────────────────────────
# Sheet 5: शब्द भंडार
# ─────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("शब्द भंडार")
set_col_widths(ws5, [5, 22, 22, 38, 20])

hdr(ws5, 1, 1, "📖  शब्द भंडार (Vocabulary Bank)  📖", PURPLE, size=14, colspan=5)
rh(ws5, 1, 40)

# Section 1: श्रुतिसम भिन्नार्थक
hdr(ws5, 2, 1, "1️⃣  श्रुतिसम भिन्नार्थक शब्द (Similar Sounding, Different Meaning)", TEAL, size=11, colspan=5)
rh(ws5, 2, 28)
hdr(ws5, 3, 1, "क्र.", TEAL, size=10)
hdr(ws5, 3, 2, "शब्द 1 (अर्थ)", TEAL, size=10)
hdr(ws5, 3, 3, "शब्द 2 (अर्थ)", TEAL, size=10)
hdr(ws5, 3, 4, "वाक्य प्रयोग (Usage)", TEAL, size=10)
hdr(ws5, 3, 5, "याद करने का तरीका", TEAL, size=10)
rh(ws5, 3, 28); r5 = 4

shruti = [
    ("1", "दिन (day)", "दीन (poor/needy)", "• आज का दिन बहुत अच्छा है।\n• वह एक दीन बालक है।", "दीन में 'ई' = गरीब (ई जैसे 'ई' रोना)"),
    ("2", "कान (ear)", "काण (squinting/one-eyed)", "• उसके कान बड़े हैं।\n• वह काण आदमी है।", "काण दुर्लभ शब्द — कान ज़्यादा प्रचलित"),
    ("3", "सुत (son)", "सूत (thread/cotton)", "• वह राजा का सुत है।\n• उसने सूत से धागा बुना।", "सूत में 'ऊ' = लंबा धागा"),
    ("4", "वास (residence)", "बास (smell)", "• यह मेरा वास स्थान है।\n• उस जगह से बास आ रही थी।", "बास = बुरी बू"),
    ("5", "कुल (total/clan)", "कूल (bank/shore)", "• कुल मिलाकर दस बच्चे हैं।\n• नदी का कूल हरा-भरा था।", "कूल नदी का किनारा"),
    ("6", "नल (tap/pipe)", "नाल (navel cord)", "• नल से पानी आता है।\n• नाल बच्चे को माँ से जोड़ती है।", "नाल में 'आ' = लंबा"),
    ("7", "पल (moment)", "पाल (to nurture/sail)", "• एक पल भी न रुको।\n• माँ ने बच्चे को पाल-पोस कर बड़ा किया।", "पाल में 'आ' = लंबे समय तक"),
    ("8", "तन (body)", "तान (musical note/stretch)", "• मन और तन का स्वास्थ्य ज़रूरी है।\n• गायक ने सुंदर तान छेड़ी।", "तान = संगीत की लय"),
    ("9", "मन (mind)", "मान (respect/honor)", "• मन में बुरे विचार न लाओ।\n• बड़ों का मान करो।", "मान में 'आ' = बड़ा सम्मान"),
    ("10", "बाल (hair)", "बाला (young girl)", "• उसके बाल बहुत लंबे हैं।\n• वह एक बाला है।", "बाला = लड़की (पुराना शब्द)"),
]
for i, (n, s1, s2, usage, tip) in enumerate(shruti):
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws5, r5, 1, n, bg=bg, bold=True, align="center")
    cell(ws5, r5, 2, s1, bg=bg, bold=True)
    cell(ws5, r5, 3, s2, bg=bg, bold=True)
    cell(ws5, r5, 4, usage, bg=bg)
    cell(ws5, r5, 5, tip, bg=bg)
    rh(ws5, r5, 45); r5 += 1

apply_border(ws5, 3, 1, r5-1, 5)

r5 += 1
# Section 2: अनेक शब्दों के लिए एक शब्द
hdr(ws5, r5, 1, "2️⃣  अनेक शब्दों के लिए एक शब्द (One Word Substitution)", ORANGE, size=11, colspan=5)
rh(ws5, r5, 28); r5 += 1
hdr(ws5, r5, 1, "क्र.", ORANGE, size=10)
hdr(ws5, r5, 2, "वाक्यांश (Phrase)", ORANGE, size=10, colspan=2)
hdr(ws5, r5, 4, "एक शब्द (One Word)", ORANGE, size=10)
hdr(ws5, r5, 5, "English", ORANGE, size=10)
rh(ws5, r5, 28); rv5b = r5; r5 += 1

aneka = [
    ("1", "जो पढ़ा-लिखा न हो", "निरक्षर", "Illiterate"),
    ("2", "जो देखा न जा सके", "अदृश्य", "Invisible"),
    ("3", "जो कभी न मरे", "अमर", "Immortal"),
    ("4", "जिसका कोई शत्रु न हो", "अजातशत्रु", "One who has no enemies"),
    ("5", "जो सब कुछ जानता हो", "सर्वज्ञ", "Omniscient"),
    ("6", "जो काम समय पर करे", "समयनिष्ठ", "Punctual"),
    ("7", "जो विदेश में रहता हो", "प्रवासी", "Expatriate/NRI"),
    ("8", "आँखों के सामने होने वाला", "प्रत्यक्ष", "Evident/Direct"),
    ("9", "जो बोलना न जानता हो", "गूँगा", "Mute"),
    ("10", "जो सुन न सकता हो", "बहरा", "Deaf"),
]
for i, (n, phrase, word, eng) in enumerate(aneka):
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws5, r5, 1, n, bg=bg, bold=True, align="center")
    cell(ws5, r5, 2, phrase, bg=bg, colspan=2)
    cell(ws5, r5, 4, word, bg=bg, bold=True)
    cell(ws5, r5, 5, eng, bg=bg)
    rh(ws5, r5, 28); r5 += 1

apply_border(ws5, rv5b, 1, r5-1, 5)

r5 += 1
# Section 3: विलोम शब्द
hdr(ws5, r5, 1, "3️⃣  विलोम शब्द (Antonyms)", GREEN, size=11, colspan=5)
rh(ws5, r5, 28); r5 += 1
hdr(ws5, r5, 1, "क्र.", GREEN, size=10)
hdr(ws5, r5, 2, "शब्द (Word)", GREEN, size=10)
hdr(ws5, r5, 3, "विलोम (Antonym)", GREEN, size=10)
hdr(ws5, r5, 4, "क्र.", GREEN, size=10)
hdr(ws5, r5, 5, "शब्द → विलोम", GREEN, size=10)
rh(ws5, r5, 28); rv5c = r5; r5 += 1

vilom = [
    ("1", "सुबह", "शाम", "8", "सच ↔ झूठ"),
    ("2", "आकाश", "पाताल", "9", "मीठा ↔ कड़वा"),
    ("3", "सुख", "दुख", "10", "दिन ↔ रात"),
    ("4", "जीवन", "मृत्यु", "11", "गरम ↔ ठंडा"),
    ("5", "प्रकाश", "अंधकार", "12", "लाभ ↔ हानि"),
    ("6", "ऊपर", "नीचे", "13", "प्रश्न ↔ उत्तर"),
    ("7", "आगे", "पीछे", "14", "स्वर्ग ↔ नरक"),
]
for i, (n1, w1, v1, n2, wv2) in enumerate(vilom):
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws5, r5, 1, n1, bg=bg, bold=True, align="center")
    cell(ws5, r5, 2, w1, bg=bg, bold=True)
    cell(ws5, r5, 3, v1, bg=bg)
    cell(ws5, r5, 4, n2, bg=bg, bold=True, align="center")
    cell(ws5, r5, 5, wv2, bg=bg)
    rh(ws5, r5, 25); r5 += 1

apply_border(ws5, rv5c, 1, r5-1, 5)
apply_border(ws5, 1, 1, r5-1, 5)

# Save
fname = "Grade5_Hindi_Vol2_Revision_Notes.xlsx"
wb.save(fname)
print(f"Saved: {fname}")
