from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEAL = "1F7A8C"; GREEN = "2E7D32"; ORANGE = "E65100"; PURPLE = "6A1B9A"
RED = "C62828"; BLUE = "1565C0"; BROWN = "5D4037"; DARK_GREEN = "1B5E20"
LIGHT_TEAL = "E0F4F8"; LIGHT_GREEN = "E8F5E9"; LIGHT_ORANGE = "FFF3E0"
LIGHT_PURPLE = "F3E5F5"; LIGHT_BLUE = "E3F2FD"; LIGHT_YELLOW = "FFFDE7"
LIGHT_RED = "FFEBEE"; LIGHT_BROWN = "EFEBE9"; WHITE = "FFFFFF"
HEADER_ROW_BG = "F5F5F5"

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

wb = Workbook()

# ─── SHEET 1: Weather & Climate ───────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Weather & Climate"
set_col_widths(ws1, [3, 22, 42, 32, 3])

r = 1
hdr(ws1, r, 2, "WEATHER & CLIMATE", TEAL, size=16, colspan=3); rh(ws1, r, 36)

r += 1; spacer(ws1, r)

# ── Key Definitions ──
r += 1
hdr(ws1, r, 2, "KEY DEFINITIONS", TEAL, size=12, colspan=3); rh(ws1, r, 24)
r += 1
hdr(ws1, r, 2, "Term", "2E7D32", size=10); hdr(ws1, r, 3, "Definition", "2E7D32", size=10); hdr(ws1, r, 4, "Example", "2E7D32", size=10)
rh(ws1, r, 20)

defs = [
    ("Weather", "The condition of the atmosphere at a particular place over a SHORT period of time.", "Sunny, windy, foggy, rainy on a particular day"),
    ("Climate", "The AVERAGE weather condition of a place over a LONG period of time (20–30 years).", "Mumbai has a hot and wet climate; Delhi has extreme summers and cold winters"),
    ("Meteorology", "The study of weather.", "Weather forecasting and prediction"),
    ("Meteorologist", "A scientist who studies and predicts the weather.", "IMD (India Meteorological Department) meteorologists"),
    ("Season", "When the weather stays the same for a few months.", "Summer, Winter, Autumn, Spring, Monsoon"),
]
bgs = [LIGHT_TEAL, WHITE, LIGHT_TEAL, WHITE, LIGHT_TEAL]
for i, (term, defn, ex) in enumerate(defs):
    r += 1
    bg = bgs[i]
    cell(ws1, r, 2, term, bg=bg, bold=True, size=10); cell(ws1, r, 3, defn, bg=bg, size=10); cell(ws1, r, 4, ex, bg=bg, size=10)
    rh(ws1, r, 36)
apply_border(ws1, r-4, 2, r, 4)

r += 1; spacer(ws1, r)

# ── Weather vs Climate ──
r += 1
hdr(ws1, r, 2, "WEATHER vs CLIMATE — COMPARISON TABLE", BLUE, size=12, colspan=3); rh(ws1, r, 24)
r += 1
hdr(ws1, r, 2, "Feature", BLUE, size=10); hdr(ws1, r, 3, "Weather", BLUE, size=10); hdr(ws1, r, 4, "Climate", BLUE, size=10)
rh(ws1, r, 20)
wvc = [
    ("Time period", "Short (hours/days)", "Long (20–30 years)"),
    ("Changes", "Changes every day", "Changes very slowly"),
    ("Example", "It is raining today in Mumbai", "Mumbai has a wet climate"),
    ("Measured by", "Thermometer, rain gauge, barometer", "Weather records over many years"),
    ("Caused by", "Daily atmospheric conditions", "Long-term patterns"),
]
for i, (feat, w, cl) in enumerate(wvc):
    r += 1
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    cell(ws1, r, 2, feat, bg=bg, bold=True, size=10); cell(ws1, r, 3, w, bg=bg, size=10); cell(ws1, r, 4, cl, bg=bg, size=10)
    rh(ws1, r, 28)
apply_border(ws1, r-4, 2, r, 4)

r += 1; spacer(ws1, r)

# ── Factors affecting climate ──
r += 1
hdr(ws1, r, 2, "5 FACTORS AFFECTING CLIMATE", ORANGE, size=12, colspan=3); rh(ws1, r, 24)
r += 1
hdr(ws1, r, 2, "Factor", ORANGE, size=10); hdr(ws1, r, 3, "How it affects climate", ORANGE, size=10); hdr(ws1, r, 4, "Example", ORANGE, size=10)
rh(ws1, r, 20)
factors = [
    ("1. Latitude\n(Distance from Equator)", "Places near the Equator are HOTTER (direct sunlight).\nPlaces near the Poles are COLDER (slanting rays, less heat).", "India (near Equator) is hot; Greenland (near North Pole) is cold."),
    ("2. Altitude\n(Height above sea level)", "Higher places are COOLER. Temperature decreases as we go higher.", "Shimla is cooler than Delhi because Shimla is at a higher altitude."),
    ("3. Distance from the Sea", "Places NEAR the sea have moderate climate (not too hot, not too cold).\nPlaces FAR from sea have extreme climate.", "Mumbai (coastal) = moderate; Delhi (inland) = very hot summers, cold winters"),
    ("4. Winds", "Winds from the sea carry moisture → bring rainfall.\nIn cold places, moisture causes snowfall.", "Monsoon winds from the Indian Ocean bring heavy rain to India."),
    ("5. Humidity", "Humidity = amount of moisture/water vapour in air.\nCoastal areas are more humid than inland areas.", "Mumbai is more humid than Jaipur."),
]
fbgs = [LIGHT_ORANGE, WHITE, LIGHT_ORANGE, WHITE, LIGHT_ORANGE]
for i, (fac, how, ex) in enumerate(factors):
    r += 1
    bg = fbgs[i]
    cell(ws1, r, 2, fac, bg=bg, bold=True, size=10); cell(ws1, r, 3, how, bg=bg, size=10); cell(ws1, r, 4, ex, bg=bg, size=10)
    rh(ws1, r, 56)
apply_border(ws1, r-4, 2, r, 4)

r += 1; spacer(ws1, r)

# ── Types of Climate ──
r += 1
hdr(ws1, r, 2, "TYPES OF CLIMATE", PURPLE, size=12, colspan=3); rh(ws1, r, 24)
r += 1
hdr(ws1, r, 2, "Type", PURPLE, size=10); hdr(ws1, r, 3, "Description", PURPLE, size=10); hdr(ws1, r, 4, "Where found", PURPLE, size=10)
rh(ws1, r, 20)
types = [
    ("Hot and Wet", "Very hot temperatures with heavy rainfall", "Equatorial regions — Amazon, Congo Basin"),
    ("Hot and Dry", "Very hot with very little rainfall", "Deserts — Sahara, Thar Desert"),
    ("Cold", "Very cold temperatures, often snowy", "Polar regions — Arctic, Antarctica"),
    ("Moderate", "Neither too hot nor too cold, with seasonal changes", "Temperate regions — Europe, Japan, USA"),
]
for i, (t, d, w) in enumerate(types):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    cell(ws1, r, 2, t, bg=bg, bold=True, size=10); cell(ws1, r, 3, d, bg=bg, size=10); cell(ws1, r, 4, w, bg=bg, size=10)
    rh(ws1, r, 36)
apply_border(ws1, r-3, 2, r, 4)

r += 1; spacer(ws1, r)

# ── Key Facts ──
r += 1
hdr(ws1, r, 2, "IMPORTANT FACTS TO REMEMBER", RED, size=12, colspan=3); rh(ws1, r, 24)
facts = [
    "Weather changes EVERY DAY; Climate changes over 20–30 years.",
    "Seasons are caused by the REVOLUTION of the Earth around the Sun.",
    "The coldest place on Earth is ANTARCTICA.",
    "The 4 main seasons are: Summer, Winter, Autumn, Spring. Some countries also have Monsoon.",
    "IPCC = Intergovernmental Panel on Climate Change (international body for climate science).",
    "India's agency for environment = MoEFCC (Ministry of Environment, Forest and Climate Change).",
]
for i, f in enumerate(facts):
    r += 1
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    cell(ws1, r, 2, f"★  {f}", bg=bg, bold=False, size=10, colspan=3)
    rh(ws1, r, 32)
apply_border(ws1, r-5, 2, r, 4)

# ─── SHEET 2: Temperature Zones ───────────────────────────────────────────────
ws2 = wb.create_sheet("Temperature Zones")
set_col_widths(ws2, [3, 20, 24, 20, 20, 20, 3])

r = 1
hdr(ws2, r, 2, "THE MAJOR TEMPERATURE ZONES", ORANGE, size=16, colspan=5); rh(ws2, r, 36)

r += 1; spacer(ws2, r)

r += 1
hdr(ws2, r, 2, "TEMPERATURE ZONE OVERVIEW", ORANGE, size=12, colspan=5); rh(ws2, r, 24)
r += 1
for col, label in [(2,"Zone Name"), (3,"Location (Between)"), (4,"Sunlight"), (5,"Temperature"), (6,"Examples")]:
    hdr(ws2, r, col, label, "E65100", size=10)
rh(ws2, r, 20)

zones = [
    ("TORRID ZONE\n(Hot Zone)", "Tropic of Cancer (23.5°N)\nand\nTropic of Capricorn (23.5°S)", "DIRECT sunlight\nall year round", "HOTTEST part\nof the Earth", "India, Brazil,\nKenya, Indonesia"),
    ("NORTH TEMPERATE ZONE\n(Moderate Zone)", "Tropic of Cancer (23.5°N)\nand\nArctic Circle (66.5°N)", "SLANTING rays\n(not direct)", "Neither too hot\nnor too cold;\n4 seasons", "USA, Europe,\nChina, Japan"),
    ("SOUTH TEMPERATE ZONE\n(Moderate Zone)", "Tropic of Capricorn (23.5°S)\nand\nAntarctic Circle (66.5°S)", "SLANTING rays\n(not direct)", "Neither too hot\nnor too cold;\n4 seasons", "Southern\nAustralia,\nSouth Africa"),
    ("NORTH FRIGID ZONE\n(Cold Zone)", "Arctic Circle (66.5°N)\nand\nNorth Pole (90°N)", "VERY slanting rays\n(very little heat)", "EXTREMELY cold;\npermanently frozen", "Greenland,\nnorthern Canada,\nnorthern Russia"),
    ("SOUTH FRIGID ZONE\n(Cold Zone)", "Antarctic Circle (66.5°S)\nand\nSouth Pole (90°S)", "VERY slanting rays\n(very little heat)", "EXTREMELY cold;\npermanently frozen", "Antarctica"),
]
zone_bgs = [LIGHT_ORANGE, LIGHT_GREEN, LIGHT_GREEN, LIGHT_BLUE, LIGHT_BLUE]
for i, z in enumerate(zones):
    r += 1
    bg = zone_bgs[i]
    for col, val in enumerate(z, 2):
        cell(ws2, r, col, val, bg=bg, size=10, bold=(col==2))
    rh(ws2, r, 60)
apply_border(ws2, r-4, 2, r, 6)

r += 1; spacer(ws2, r)

# ── Important lines ──
r += 1
hdr(ws2, r, 2, "IMPORTANT LINES OF LATITUDE", BLUE, size=12, colspan=5); rh(ws2, r, 24)
r += 1
hdr(ws2, r, 2, "Line", BLUE, size=10); hdr(ws2, r, 3, "Latitude", BLUE, size=10); hdr(ws2, r, 4, "Also called", BLUE, size=10)
hdr(ws2, r, 5, "Significance", BLUE, size=10, colspan=2)
rh(ws2, r, 20)
lines = [
    ("Equator", "0°", "—", "Divides Earth into Northern and Southern hemispheres"),
    ("Tropic of Cancer", "23.5° N", "Northern Tropic", "Northern boundary of Torrid Zone"),
    ("Tropic of Capricorn", "23.5° S", "Southern Tropic", "Southern boundary of Torrid Zone"),
    ("Arctic Circle", "66.5° N", "—", "Northern boundary of North Temperate Zone; edge of Frigid Zone"),
    ("Antarctic Circle", "66.5° S", "—", "Southern boundary of South Temperate Zone; edge of Frigid Zone"),
    ("North Pole", "90° N", "—", "Northernmost point of Earth"),
    ("South Pole", "90° S", "—", "Southernmost point of Earth"),
]
for i, (line, lat, also, sig) in enumerate(lines):
    r += 1
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    cell(ws2, r, 2, line, bg=bg, bold=True, size=10)
    cell(ws2, r, 3, lat, bg=bg, size=10, align="center")
    cell(ws2, r, 4, also, bg=bg, size=10)
    cell(ws2, r, 5, sig, bg=bg, size=10, colspan=2)
    rh(ws2, r, 32)
apply_border(ws2, r-6, 2, r, 6)

r += 1; spacer(ws2, r)

# ── Temperate Grasslands ──
r += 1
hdr(ws2, r, 2, "TEMPERATE GRASSLANDS — NAMES BY REGION", GREEN, size=12, colspan=5); rh(ws2, r, 24)
r += 1
hdr(ws2, r, 2, "Grassland Name", "2E7D32", size=10); hdr(ws2, r, 3, "Continent / Region", "2E7D32", size=10)
hdr(ws2, r, 4, "Country Example", "2E7D32", size=10, colspan=3)
rh(ws2, r, 20)
grasslands = [
    ("Pampas", "South America", "Argentina, Uruguay"),
    ("Prairies", "North America", "USA, Canada"),
    ("Velds", "South Africa", "South Africa"),
    ("Steppes", "Asia and Europe", "Russia, Mongolia, Central Asia"),
    ("Downs", "Australia", "Australia"),
]
for i, (name, cont, cty) in enumerate(grasslands):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws2, r, 2, name, bg=bg, bold=True, size=10)
    cell(ws2, r, 3, cont, bg=bg, size=10)
    cell(ws2, r, 4, cty, bg=bg, size=10, colspan=3)
    rh(ws2, r, 28)
apply_border(ws2, r-4, 2, r, 6)

r += 1; spacer(ws2, r)

# ── Vegetation ──
r += 1
hdr(ws2, r, 2, "VEGETATION IN EACH ZONE", PURPLE, size=12, colspan=5); rh(ws2, r, 24)
r += 1
hdr(ws2, r, 2, "Zone", PURPLE, size=10); hdr(ws2, r, 3, "Vegetation Type", PURPLE, size=10)
hdr(ws2, r, 4, "Features", PURPLE, size=10, colspan=3)
rh(ws2, r, 20)
veg = [
    ("Torrid Zone", "Tropical Rainforests & Savanna", "Dense, tall trees; thick vegetation; Amazon Rainforest in South America, Congo in Africa"),
    ("Temperate Zone", "Temperate Grasslands & Deciduous Forests", "Grass-covered plains; trees shed leaves in autumn; Pampas, Prairies, Velds, Steppes, Downs"),
    ("Frigid Zone", "Tundra / Polar Ice", "Very few plants; mosses and lichens; permafrost; hardly any trees"),
]
for i, (z, vt, f) in enumerate(veg):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    cell(ws2, r, 2, z, bg=bg, bold=True, size=10)
    cell(ws2, r, 3, vt, bg=bg, size=10)
    cell(ws2, r, 4, f, bg=bg, size=10, colspan=3)
    rh(ws2, r, 48)
apply_border(ws2, r-2, 2, r, 6)

# ─── SHEET 3: Climate Change ───────────────────────────────────────────────────
ws3 = wb.create_sheet("Climate Change")
set_col_widths(ws3, [3, 24, 32, 28, 3])

r = 1
hdr(ws3, r, 2, "CLIMATE CHANGE", RED, size=16, colspan=3); rh(ws3, r, 36)

r += 1; spacer(ws3, r)

r += 1
hdr(ws3, r, 2, "CAUSES OF CLIMATE CHANGE", RED, size=12, colspan=3); rh(ws3, r, 24)
r += 1
hdr(ws3, r, 2, "Cause", "C62828", size=10); hdr(ws3, r, 3, "How it contributes", "C62828", size=10); hdr(ws3, r, 4, "Example", "C62828", size=10)
rh(ws3, r, 20)
causes = [
    ("Burning Fossil Fuels", "Burning coal, oil and gas releases CO2 and other greenhouse gases into the atmosphere, trapping heat.", "Vehicles, power plants, factories"),
    ("Deforestation", "Cutting down forests reduces the number of trees that absorb CO2. This increases CO2 levels in the air.", "Amazon rainforest deforestation in Brazil"),
    ("Agriculture", "Livestock (cows, sheep) produce methane gas (CH4) through digestion. Rice fields also release methane.", "Cattle farming, paddy fields"),
    ("Industry & Transportation", "Factories and vehicles emit large amounts of greenhouse gases during manufacturing and travel.", "Cars, aeroplanes, steel mills"),
]
for i, (cause, how, ex) in enumerate(causes):
    r += 1
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    cell(ws3, r, 2, cause, bg=bg, bold=True, size=10)
    cell(ws3, r, 3, how, bg=bg, size=10)
    cell(ws3, r, 4, ex, bg=bg, size=10)
    rh(ws3, r, 48)
apply_border(ws3, r-3, 2, r, 4)

r += 1; spacer(ws3, r)

r += 1
hdr(ws3, r, 2, "GREENHOUSE GASES", ORANGE, size=12, colspan=3); rh(ws3, r, 24)
r += 1
hdr(ws3, r, 2, "Gas", ORANGE, size=10); hdr(ws3, r, 3, "Chemical Symbol", ORANGE, size=10); hdr(ws3, r, 4, "Main Source", ORANGE, size=10)
rh(ws3, r, 20)
gases = [
    ("Carbon Dioxide", "CO₂", "Burning fossil fuels, deforestation"),
    ("Methane", "CH₄", "Livestock (cows), paddy fields, landfills"),
    ("Nitrous Oxide", "N₂O", "Fertilisers, burning biomass"),
]
for i, (g, sym, src) in enumerate(gases):
    r += 1
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws3, r, 2, g, bg=bg, bold=True, size=10)
    cell(ws3, r, 3, sym, bg=bg, size=10, align="center")
    cell(ws3, r, 4, src, bg=bg, size=10)
    rh(ws3, r, 32)
apply_border(ws3, r-2, 2, r, 4)

r += 1
cell(ws3, r, 2, "HOW GREENHOUSE EFFECT WORKS: Greenhouse gases act like a blanket around the Earth. They trap heat from the Sun and prevent it from escaping into space. This warms up the Earth — just like a greenhouse warms plants inside it.", bg=LIGHT_YELLOW, size=10, colspan=3)
rh(ws3, r, 48)
apply_border(ws3, r, 2, r, 4)

r += 1; spacer(ws3, r)

r += 1
hdr(ws3, r, 2, "IMPACTS OF CLIMATE CHANGE", BLUE, size=12, colspan=3); rh(ws3, r, 24)
r += 1
hdr(ws3, r, 2, "Impact", BLUE, size=10); hdr(ws3, r, 3, "Description", BLUE, size=10); hdr(ws3, r, 4, "Who is affected", BLUE, size=10)
rh(ws3, r, 20)
impacts = [
    ("Melting Polar Ice & Glaciers", "Rising temperatures cause ice caps and glaciers to melt, raising sea levels. Coastal areas may flood.", "Islands, coastal cities (Mumbai, Bangladesh)"),
    ("Disruption of Ecosystems", "Habitat changes put many species at risk of extinction. Flora and fauna are threatened.", "Polar bears, coral reefs, forest animals"),
    ("Climate-related Diseases", "Warmer temperatures help spread diseases like malaria, dengue and cholera to new areas.", "Humans, especially in tropical regions"),
    ("Impact on Agriculture & Food", "Unpredictable rainfall and extreme heat reduce crop yields, threatening food security.", "Farmers, poor communities worldwide"),
    ("Extreme Weather Events", "More frequent floods, droughts, cyclones and heatwaves.", "Everyone, especially in vulnerable regions"),
]
for i, (imp, desc, aff) in enumerate(impacts):
    r += 1
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    cell(ws3, r, 2, imp, bg=bg, bold=True, size=10)
    cell(ws3, r, 3, desc, bg=bg, size=10)
    cell(ws3, r, 4, aff, bg=bg, size=10)
    rh(ws3, r, 48)
apply_border(ws3, r-4, 2, r, 4)

r += 1; spacer(ws3, r)

r += 1
hdr(ws3, r, 2, "CLIMATE CHANGE ORGANISATIONS", GREEN, size=12, colspan=3); rh(ws3, r, 24)
r += 1
hdr(ws3, r, 2, "Organisation", "2E7D32", size=10); hdr(ws3, r, 3, "Full Form", "2E7D32", size=10); hdr(ws3, r, 4, "Purpose", "2E7D32", size=10)
rh(ws3, r, 20)
orgs = [
    ("IPCC", "Intergovernmental Panel on Climate Change", "International body that assesses climate science and reports on climate change worldwide."),
    ("MoEFCC", "Ministry of Environment, Forest and Climate Change", "India's government ministry responsible for environment and climate policy."),
    ("UNEP", "United Nations Environment Programme", "United Nations body for environmental protection and sustainability."),
]
for i, (org, full, purpose) in enumerate(orgs):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws3, r, 2, org, bg=bg, bold=True, size=10)
    cell(ws3, r, 3, full, bg=bg, size=10)
    cell(ws3, r, 4, purpose, bg=bg, size=10)
    rh(ws3, r, 44)
apply_border(ws3, r-2, 2, r, 4)

r += 1; spacer(ws3, r)

r += 1
hdr(ws3, r, 2, "SOLUTIONS TO CLIMATE CHANGE", TEAL, size=12, colspan=3); rh(ws3, r, 24)
solutions = [
    "Plant more trees (afforestation) to absorb CO₂.",
    "Use renewable energy sources — solar, wind, hydro — instead of fossil fuels.",
    "Use public transport, cycle or walk to reduce vehicle emissions.",
    "Reduce, Reuse, Recycle — minimise waste going to landfills.",
    "Avoid single-use plastics; carry reusable bags.",
    "Save electricity at home — switch off lights and fans when not in use.",
    "Governments must enforce strict pollution control laws.",
]
for i, s in enumerate(solutions):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws3, r, 2, f"✓  {s}", bg=bg, size=10, colspan=3)
    rh(ws3, r, 28)
apply_border(ws3, r-6, 2, r, 4)

# ─── SHEET 4: Grasslands & Rainforests ────────────────────────────────────────
ws4 = wb.create_sheet("Grasslands & Rainforests")
set_col_widths(ws4, [3, 22, 32, 28, 3])

r = 1
hdr(ws4, r, 2, "GRASSLANDS & RAINFORESTS", DARK_GREEN, size=16, colspan=3); rh(ws4, r, 36)

r += 1; spacer(ws4, r)

r += 1
hdr(ws4, r, 2, "EQUATORIAL RAINFOREST — LAYERS (TORRID ZONE)", DARK_GREEN, size=12, colspan=3); rh(ws4, r, 24)
r += 1
hdr(ws4, r, 2, "Layer (from top)", "1B5E20", size=10); hdr(ws4, r, 3, "Description", "1B5E20", size=10); hdr(ws4, r, 4, "What lives here", "1B5E20", size=10)
rh(ws4, r, 20)
layers = [
    ("1. Emergent Layer\n(Topmost)", "Very tall trees that stick out above the rest of the forest (up to 60 m tall).", "Eagles, bats, butterflies, howler monkeys"),
    ("2. Canopy Layer", "Roof-like layer formed by the spread of treetops. Very thick layer of leaves blocking sunlight.", "Most birds, frogs, snakes, monkeys, leopards"),
    ("3. Understory Layer", "Small trees, shrubs, ferns and creepers. Very little sunlight reaches here.", "Many insects, tree frogs, small reptiles"),
    ("4. Forest Floor\n(Bottom)", "Dark and damp. Covered with fallen leaves, fruits and decaying matter.", "Jaguars, gorillas, insects, fungi, forest elephants"),
]
layer_bgs = [LIGHT_GREEN, "DCEDC8", LIGHT_TEAL, LIGHT_BROWN]
for i, (lyr, desc, life) in enumerate(layers):
    r += 1
    bg = layer_bgs[i % len(layer_bgs)]
    cell(ws4, r, 2, lyr, bg=bg, bold=True, size=10)
    cell(ws4, r, 3, desc, bg=bg, size=10)
    cell(ws4, r, 4, life, bg=bg, size=10)
    rh(ws4, r, 52)
apply_border(ws4, r-3, 2, r, 4)

r += 1
cell(ws4, r, 2, "Example of Equatorial Rainforest: AMAZON RAINFOREST — South America (mainly Brazil). It is the world's largest tropical rainforest and home to millions of species.", bg=LIGHT_GREEN, size=10, colspan=3, bold=False)
rh(ws4, r, 44)
apply_border(ws4, r, 2, r, 4)

r += 1; spacer(ws4, r)

r += 1
hdr(ws4, r, 2, "TEMPERATE GRASSLANDS — DETAILED TABLE", GREEN, size=12, colspan=3); rh(ws4, r, 24)
r += 1
hdr(ws4, r, 2, "Grassland Name", "2E7D32", size=10); hdr(ws4, r, 3, "Location / Continent", "2E7D32", size=10); hdr(ws4, r, 4, "Features", "2E7D32", size=10)
rh(ws4, r, 20)
tg = [
    ("Pampas", "South America (Argentina, Uruguay)", "Flat, fertile grasslands; important for cattle farming; temperate climate"),
    ("Prairies", "North America (USA, Canada)", "Known as 'breadbasket of the world'; major wheat farming region"),
    ("Velds", "South Africa", "High plateau grasslands; important for mining and agriculture"),
    ("Steppes", "Asia and Europe (Russia, Mongolia, Central Asia)", "Large treeless plains; cold winters and hot summers; some farming"),
    ("Downs", "Australia (southeastern)", "Gently rolling grasslands; sheep and cattle farming; mild climate"),
]
for i, (name, loc, feat) in enumerate(tg):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws4, r, 2, name, bg=bg, bold=True, size=10)
    cell(ws4, r, 3, loc, bg=bg, size=10)
    cell(ws4, r, 4, feat, bg=bg, size=10)
    rh(ws4, r, 44)
apply_border(ws4, r-4, 2, r, 4)

r += 1; spacer(ws4, r)

r += 1
hdr(ws4, r, 2, "COMPARING RAINFORESTS AND GRASSLANDS", TEAL, size=12, colspan=3); rh(ws4, r, 24)
r += 1
hdr(ws4, r, 2, "Feature", TEAL, size=10); hdr(ws4, r, 3, "Equatorial Rainforest", TEAL, size=10); hdr(ws4, r, 4, "Temperate Grassland", TEAL, size=10)
rh(ws4, r, 20)
comp = [
    ("Climate Zone", "Torrid Zone (near Equator)", "Temperate Zone"),
    ("Temperature", "Hot and wet all year", "Moderate; cold winters, warm summers"),
    ("Rainfall", "Very heavy (over 2000 mm per year)", "Moderate (250–750 mm per year)"),
    ("Vegetation", "Dense, multi-layered forest", "Open grassland, few trees"),
    ("Examples", "Amazon (Brazil), Congo (Africa)", "Pampas, Prairies, Velds, Steppes, Downs"),
]
for i, (feat, rf, gr) in enumerate(comp):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws4, r, 2, feat, bg=bg, bold=True, size=10)
    cell(ws4, r, 3, rf, bg=bg, size=10)
    cell(ws4, r, 4, gr, bg=bg, size=10)
    rh(ws4, r, 32)
apply_border(ws4, r-4, 2, r, 4)

# ─── SHEET 5: Quick Revision ───────────────────────────────────────────────────
ws5 = wb.create_sheet("Quick Revision")
set_col_widths(ws5, [3, 50, 36, 3])

r = 1
hdr(ws5, r, 2, "QUICK REVISION — GRADE 5 SOCIAL STUDIES VOL 2", "1A237E", size=16, colspan=2); rh(ws5, r, 36)

r += 1; spacer(ws5, r)

r += 1
hdr(ws5, r, 2, "GLOSSARY OF KEY TERMS", TEAL, size=13, colspan=2); rh(ws5, r, 24)
glossary = [
    ("Meteorology", "The study of weather."),
    ("Meteorologist", "A scientist who studies and predicts weather."),
    ("Temperature Zone", "A broad region of Earth classified by its climate and heat received from the Sun."),
    ("Torrid Zone", "The hottest zone, between Tropic of Cancer and Tropic of Capricorn."),
    ("Temperate Zone", "A moderate zone between the Tropics and Polar Circles."),
    ("Frigid Zone", "The coldest zone, near the North and South Poles."),
    ("Greenhouse Effect", "The trapping of heat in Earth's atmosphere by greenhouse gases."),
    ("Greenhouse Gases", "Gases (CO₂, CH₄, N₂O) that trap heat in the atmosphere."),
    ("Deforestation", "Cutting down forests, which reduces CO₂ absorption."),
    ("Sustainable Development", "Development that meets current needs without harming future generations or the environment."),
    ("Pampas", "Temperate grasslands of South America (Argentina, Uruguay)."),
    ("Prairies", "Temperate grasslands of North America (USA, Canada)."),
    ("Velds", "Temperate grasslands of South Africa."),
    ("Steppes", "Temperate grasslands of Asia and Europe."),
    ("Downs", "Temperate grasslands of Australia."),
    ("Canopy", "The roof-like layer of a rainforest formed by the tops of tall trees."),
    ("IPCC", "Intergovernmental Panel on Climate Change — international climate body."),
    ("MoEFCC", "Ministry of Environment, Forest and Climate Change — India's environment ministry."),
]
for i, (term, defn) in enumerate(glossary):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws5, r, 2, term, bg=bg, bold=True, size=10)
    cell(ws5, r, 3, defn, bg=bg, size=10)
    rh(ws5, r, 28)
apply_border(ws5, r-len(glossary)+1, 2, r, 3)

r += 1; spacer(ws5, r)

r += 1
hdr(ws5, r, 2, "FILL IN THE BLANKS — PRACTICE", PURPLE, size=13, colspan=2); rh(ws5, r, 24)
fibs = [
    ("1.", "The study of weather is called ______________________.", "meteorology"),
    ("2.", "The seasons are caused by the ______________________ of the Earth.", "revolution"),
    ("3.", "The coldest place on Earth is ______________________.", "Antarctica"),
    ("4.", "The Torrid Zone lies between the Tropic of Cancer and the ______________________.", "Tropic of Capricorn"),
    ("5.", "Prairies are the temperate grasslands of ______________________.", "North America (USA/Canada)"),
    ("6.", "The ______________________ is the topmost layer of a rainforest.", "Emergent Layer"),
    ("7.", "CO₂, CH₄ and N₂O are examples of ______________________ gases.", "greenhouse"),
    ("8.", "The Amazon Rainforest is located in ______________________.", "South America (Brazil)"),
    ("9.", "IPCC stands for ______________________.", "Intergovernmental Panel on Climate Change"),
    ("10.", "Pampas are found in ______________________.", "South America (Argentina)"),
]
r += 1
hdr(ws5, r, 2, "Question", PURPLE, size=10); hdr(ws5, r, 3, "Answer", PURPLE, size=10); rh(ws5, r, 20)
for num, q, ans in fibs:
    r += 1
    bg = LIGHT_PURPLE if int(num.strip('.')) % 2 == 1 else WHITE
    cell(ws5, r, 2, f"{num}  {q}", bg=bg, size=10)
    cell(ws5, r, 3, ans, bg=bg, size=10, color="1B5E20", bold=True)
    rh(ws5, r, 32)
apply_border(ws5, r-9, 2, r, 3)

r += 1; spacer(ws5, r)

r += 1
hdr(ws5, r, 2, "10 FACTS YOU MUST KNOW FOR THE EXAM", RED, size=13, colspan=2); rh(ws5, r, 24)
must_know = [
    "Weather changes daily; climate is measured over 20–30 years.",
    "Seasons are caused by the REVOLUTION of the Earth around the Sun.",
    "Coldest place on Earth = Antarctica (South Frigid Zone).",
    "Torrid Zone gets DIRECT sunlight → hottest zone. India is in the Torrid Zone.",
    "Temperate Zone gets SLANTING rays → 4 seasons. USA, Europe, Japan are in Temperate Zone.",
    "Frigid Zone (near Poles) gets VERY SLANTING rays → permanently frozen.",
    "5 Temperate Grasslands: Pampas, Prairies, Velds, Steppes, Downs.",
    "4 Rainforest Layers (top to bottom): Emergent → Canopy → Understory → Forest Floor.",
    "Main Greenhouse Gases: CO₂ (carbon dioxide), CH₄ (methane), N₂O (nitrous oxide).",
    "IPCC = international climate body; MoEFCC = India's environment ministry.",
]
for i, f in enumerate(must_know):
    r += 1
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    cell(ws5, r, 2, f"{i+1}.  {f}", bg=bg, size=10, colspan=2)
    rh(ws5, r, 32)
apply_border(ws5, r-9, 2, r, 3)

# ─── SHEET 6: Climate of India ────────────────────────────────────────────────
ws6 = wb.create_sheet("Climate of India")
set_col_widths(ws6, [3, 22, 36, 28, 3])

r = 1
hdr(ws6, r, 2, "CLIMATE OF INDIA (Chapter 13)", BLUE, size=16, colspan=3); rh(ws6, r, 36)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "INDIA'S TYPE OF CLIMATE", BLUE, size=12, colspan=3); rh(ws6, r, 24)
r += 1
cell(ws6, r, 2, "India has a MONSOON type of climate. The word 'Monsoon' comes from the Arabic word 'Mausim' meaning season. The monsoon winds bring heavy rainfall to most parts of India between June and September.", bg=LIGHT_BLUE, size=11, bold=False, colspan=3)
rh(ws6, r, 56)
apply_border(ws6, r, 2, r, 4)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "FOUR SEASONS OF INDIA", TEAL, size=12, colspan=3); rh(ws6, r, 24)
r += 1
hdr(ws6, r, 2, "Season", TEAL, size=10); hdr(ws6, r, 3, "Months", TEAL, size=10); hdr(ws6, r, 4, "Features", TEAL, size=10)
rh(ws6, r, 20)
seasons = [
    ("1. Hot Weather Season\n(Summer)", "March – May", "Very hot and dry. Temperature rises sharply. Dust storms in north India. Hot dry winds called 'loo' blow in northern plains."),
    ("2. Southwest Monsoon Season\n(Rainy Season)", "June – September", "Wet winds blow from Arabian Sea and Bay of Bengal. Heavy rainfall. Most of India's annual rainfall occurs in these months. Very important for agriculture."),
    ("3. Season of Retreating Monsoon\n(Post-Monsoon)", "October – November", "Monsoon winds start to withdraw. Rainfall decreases. Bay of Bengal branch retreats → cyclones in coastal Tamil Nadu/Andhra Pradesh."),
    ("4. Cool/Dry Season\n(Winter)", "December – February", "Cold and dry. Clear skies. Western Himalayas get snowfall. North India gets cold winds. South India remains relatively warm."),
]
sbgs = [LIGHT_ORANGE, LIGHT_TEAL, LIGHT_BLUE, LIGHT_PURPLE]
for i, (s, m, f) in enumerate(seasons):
    r += 1
    bg = sbgs[i]
    cell(ws6, r, 2, s, bg=bg, bold=True, size=10)
    cell(ws6, r, 3, m, bg=bg, size=10, align="center")
    cell(ws6, r, 4, f, bg=bg, size=10)
    rh(ws6, r, 64)
apply_border(ws6, r-3, 2, r, 4)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "SOUTHWEST MONSOON — TWO BRANCHES", ORANGE, size=12, colspan=3); rh(ws6, r, 24)
r += 1
hdr(ws6, r, 2, "Branch", ORANGE, size=10); hdr(ws6, r, 3, "Path / Direction", ORANGE, size=10); hdr(ws6, r, 4, "Areas of heavy rainfall", ORANGE, size=10)
rh(ws6, r, 20)
branches = [
    ("Arabian Sea Branch", "Blows from the Arabian Sea towards the west coast of India. Hits the Western Ghats mountains first.", "Western Ghats (Mumbai, Goa, Kerala coast) — very heavy rainfall. Western Ghats block moisture → less rain on eastern side (rain shadow area)."),
    ("Bay of Bengal Branch", "Blows from the Bay of Bengal towards northeastern India and then moves westward.", "Northeast India (Mawsynram, Cherrapunji), West Bengal, Bihar, then moves towards the Gangetic plains."),
]
for i, (b, path, areas) in enumerate(branches):
    r += 1
    bg = LIGHT_ORANGE if i == 0 else LIGHT_TEAL
    cell(ws6, r, 2, b, bg=bg, bold=True, size=10)
    cell(ws6, r, 3, path, bg=bg, size=10)
    cell(ws6, r, 4, areas, bg=bg, size=10)
    rh(ws6, r, 64)
apply_border(ws6, r-1, 2, r, 4)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "FACTORS AFFECTING INDIA'S CLIMATE", GREEN, size=12, colspan=3); rh(ws6, r, 24)
r += 1
hdr(ws6, r, 2, "Factor", "2E7D32", size=10); hdr(ws6, r, 3, "How it affects India's climate", "2E7D32", size=10); hdr(ws6, r, 4, "Effect", "2E7D32", size=10)
rh(ws6, r, 20)
india_factors = [
    ("Location near Tropic of Cancer", "India lies between 8°N and 37°N. Southern India is in the Torrid Zone (south of Tropic of Cancer); northern India is partly in the Temperate Zone.", "South India is hotter all year; North India has seasonal variations."),
    ("Himalayan Mountain Barrier", "The Himalayas in the north block cold winds coming from Central Asia (Siberia).", "India does not get as cold as other countries at the same latitude. Also, Himalayas force monsoon winds to give heavy rainfall."),
    ("Thar Desert (Northwest)", "The hot Thar Desert in Rajasthan creates low pressure in summer, which draws in monsoon winds.", "Helps pull monsoon winds into India. But Rajasthan itself gets very little rainfall."),
    ("Distance from Sea", "Coastal areas (Mumbai, Chennai) have moderate climate. Inland areas (Delhi, Nagpur) have extreme temperature ranges.", "Coastal areas: moderate (maritime climate). Inland: extreme (continental climate)."),
    ("Altitude", "Places at higher altitude (Himalayas, Shimla, Ooty) are cooler than plains at the same latitude.", "Shimla (hill station) is cooler than Delhi even though both are in northern India."),
]
for i, (fac, how, eff) in enumerate(india_factors):
    r += 1
    bg = LIGHT_GREEN if i % 2 == 0 else WHITE
    cell(ws6, r, 2, fac, bg=bg, bold=True, size=10)
    cell(ws6, r, 3, how, bg=bg, size=10)
    cell(ws6, r, 4, eff, bg=bg, size=10)
    rh(ws6, r, 56)
apply_border(ws6, r-4, 2, r, 4)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "RAINFALL DISTRIBUTION IN INDIA", PURPLE, size=12, colspan=3); rh(ws6, r, 24)
r += 1
hdr(ws6, r, 2, "Region", PURPLE, size=10); hdr(ws6, r, 3, "Rainfall", PURPLE, size=10); hdr(ws6, r, 4, "Reason", PURPLE, size=10)
rh(ws6, r, 20)
rainfall = [
    ("Northeast India\n(Mawsynram, Meghalaya)", "HIGHEST — world's wettest place\n(over 11,000 mm per year)", "Bay of Bengal branch of monsoon hits hills of Meghalaya; moisture-laden winds are forced to rise and give heavy rainfall."),
    ("Western Ghats\n(Mumbai, Goa, Kerala)", "Very heavy rainfall\n(2000–4000 mm per year)", "Arabian Sea branch of monsoon hits the Western Ghats; forced to rise → heavy rainfall on the windward side."),
    ("Indo-Gangetic Plains\n(Delhi, UP, Bihar)", "Moderate rainfall\n(600–1200 mm per year)", "Receives weakened monsoon winds; also some winter rain from western disturbances."),
    ("Rajasthan\n(Thar Desert)", "LOWEST rainfall in India\n(less than 150 mm per year)", "Lies in the rain shadow of Aravalli hills; monsoon winds do not bring moisture here. Hot and dry desert climate."),
]
for i, (reg, rain, reason) in enumerate(rainfall):
    r += 1
    bg = LIGHT_PURPLE if i % 2 == 0 else WHITE
    cell(ws6, r, 2, reg, bg=bg, bold=True, size=10)
    cell(ws6, r, 3, rain, bg=bg, size=10)
    cell(ws6, r, 4, reason, bg=bg, size=10)
    rh(ws6, r, 64)
apply_border(ws6, r-3, 2, r, 4)

r += 1; spacer(ws6, r)

r += 1
hdr(ws6, r, 2, "KEY FACTS — CLIMATE OF INDIA", RED, size=12, colspan=3); rh(ws6, r, 24)
climate_facts = [
    "India has a MONSOON type of climate.",
    "The 4 seasons of India: Hot Weather (Mar–May), Monsoon/Rainy (Jun–Sep), Retreating Monsoon (Oct–Nov), Cool/Winter (Dec–Feb).",
    "Southwest Monsoon has TWO branches: Arabian Sea Branch and Bay of Bengal Branch.",
    "MAWSYNRAM in Meghalaya is the WORLD'S WETTEST PLACE.",
    "RAJASTHAN (Thar Desert) receives the LEAST rainfall in India.",
    "The Himalayas PROTECT India from cold Arctic winds from the north.",
    "India lies mostly in the TORRID ZONE (south of Tropic of Cancer) and partly in the TEMPERATE ZONE (north of Tropic of Cancer).",
]
for i, f in enumerate(climate_facts):
    r += 1
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    cell(ws6, r, 2, f"★  {f}", bg=bg, size=10, bold=False, colspan=3)
    rh(ws6, r, 32)
apply_border(ws6, r-6, 2, r, 4)

# ─── SHEET 7: India & Neighbours ──────────────────────────────────────────────
ws7 = wb.create_sheet("India & Neighbours")
set_col_widths(ws7, [3, 22, 24, 24, 16, 3])

r = 1
hdr(ws7, r, 2, "INDIA AND ITS NEIGHBOURS (Chapter 12 — Map Work)", GREEN, size=16, colspan=4); rh(ws7, r, 36)

r += 1; spacer(ws7, r)

r += 1
hdr(ws7, r, 2, "INDIA'S LAND NEIGHBOURS (7 countries)", GREEN, size=12, colspan=4); rh(ws7, r, 24)
r += 1
hdr(ws7, r, 2, "Country", "2E7D32", size=10); hdr(ws7, r, 3, "Direction from India", "2E7D32", size=10)
hdr(ws7, r, 4, "Important states/region of India sharing border", "2E7D32", size=10)
hdr(ws7, r, 5, "Capital of neighbour", "2E7D32", size=10)
rh(ws7, r, 32)
neighbours = [
    ("Pakistan", "Northwest", "Jammu & Kashmir, Punjab, Rajasthan, Gujarat", "Islamabad"),
    ("Afghanistan", "Northwest (very short border)", "Jammu & Kashmir (PoK area)", "Kabul"),
    ("China", "North and Northeast", "Ladakh, Himachal Pradesh, Uttarakhand, Sikkim, Arunachal Pradesh", "Beijing"),
    ("Nepal", "North", "Uttar Pradesh, Bihar, West Bengal, Sikkim, Uttarakhand", "Kathmandu"),
    ("Bhutan", "Northeast", "Sikkim, Arunachal Pradesh, West Bengal, Assam", "Thimphu"),
    ("Bangladesh", "East", "West Bengal, Assam, Meghalaya, Tripura, Mizoram", "Dhaka"),
    ("Myanmar", "East", "Arunachal Pradesh, Nagaland, Manipur, Mizoram", "Naypyidaw"),
]
nbgs = [LIGHT_TEAL, WHITE, LIGHT_TEAL, WHITE, LIGHT_TEAL, WHITE, LIGHT_TEAL]
for i, (cty, dir, states, cap) in enumerate(neighbours):
    r += 1
    bg = nbgs[i]
    cell(ws7, r, 2, cty, bg=bg, bold=True, size=10)
    cell(ws7, r, 3, dir, bg=bg, size=10, align="center")
    cell(ws7, r, 4, states, bg=bg, size=10)
    cell(ws7, r, 5, cap, bg=bg, size=10)
    rh(ws7, r, 40)
apply_border(ws7, r-6, 2, r, 5)

r += 1; spacer(ws7, r)

r += 1
hdr(ws7, r, 2, "INDIA'S ISLAND NEIGHBOURS (2 countries)", BLUE, size=12, colspan=4); rh(ws7, r, 24)
r += 1
hdr(ws7, r, 2, "Country", BLUE, size=10); hdr(ws7, r, 3, "Direction", BLUE, size=10)
hdr(ws7, r, 4, "How separated from India", BLUE, size=10)
hdr(ws7, r, 5, "Capital", BLUE, size=10)
rh(ws7, r, 24)
island_nbrs = [
    ("Sri Lanka", "South", "Separated from India by the PALK STRAIT (narrow strip of sea)", "Colombo / Sri Jayawardenepura Kotte"),
    ("Maldives", "Southwest", "Located in the Indian Ocean, southwest of India's southern tip", "Male"),
]
for i, (cty, dir, sep, cap) in enumerate(island_nbrs):
    r += 1
    bg = LIGHT_BLUE if i == 0 else WHITE
    cell(ws7, r, 2, cty, bg=bg, bold=True, size=10)
    cell(ws7, r, 3, dir, bg=bg, size=10, align="center")
    cell(ws7, r, 4, sep, bg=bg, size=10)
    cell(ws7, r, 5, cap, bg=bg, size=10)
    rh(ws7, r, 40)
apply_border(ws7, r-1, 2, r, 5)

r += 1; spacer(ws7, r)

r += 1
hdr(ws7, r, 2, "WATER BODIES SURROUNDING INDIA", TEAL, size=12, colspan=4); rh(ws7, r, 24)
r += 1
hdr(ws7, r, 2, "Water Body", TEAL, size=10); hdr(ws7, r, 3, "Direction", TEAL, size=10)
hdr(ws7, r, 4, "Significance", TEAL, size=10, colspan=2)
rh(ws7, r, 20)
water = [
    ("Arabian Sea", "West", "India's west coast (Goa, Kerala, Mumbai) faces the Arabian Sea; source of Arabian Sea branch of monsoon"),
    ("Bay of Bengal", "East", "India's east coast faces Bay of Bengal; source of Bay of Bengal branch of monsoon; cyclones form here"),
    ("Indian Ocean", "South", "The southern tip of India (Kanyakumari) meets the Indian Ocean; connects Arabian Sea and Bay of Bengal"),
]
for i, (wb_name, dir, sig) in enumerate(water):
    r += 1
    bg = LIGHT_TEAL if i % 2 == 0 else WHITE
    cell(ws7, r, 2, wb_name, bg=bg, bold=True, size=10)
    cell(ws7, r, 3, dir, bg=bg, size=10, align="center")
    cell(ws7, r, 4, sig, bg=bg, size=10, colspan=2)
    rh(ws7, r, 44)
apply_border(ws7, r-2, 2, r, 5)

r += 1; spacer(ws7, r)

r += 1
hdr(ws7, r, 2, "INDIA — QUICK GEOGRAPHY FACTS", ORANGE, size=12, colspan=4); rh(ws7, r, 24)
geo_facts = [
    "India is located on the INDIAN SUBCONTINENT in South Asia.",
    "India has 7 LAND neighbours: Pakistan, Afghanistan, China, Nepal, Bhutan, Bangladesh, Myanmar.",
    "India has 2 ISLAND neighbours: Sri Lanka (south) and Maldives (southwest).",
    "Sri Lanka is separated from India by the PALK STRAIT.",
    "The ARABIAN SEA is to India's WEST; the BAY OF BENGAL is to India's EAST.",
    "The INDIAN OCEAN is to India's SOUTH.",
    "India's southernmost point (Kanyakumari) is where all three water bodies meet.",
    "India shares the longest border with BANGLADESH.",
]
for i, f in enumerate(geo_facts):
    r += 1
    bg = LIGHT_ORANGE if i % 2 == 0 else WHITE
    cell(ws7, r, 2, f"★  {f}", bg=bg, size=10, bold=False, colspan=4)
    rh(ws7, r, 30)
apply_border(ws7, r-7, 2, r, 5)

r += 1; spacer(ws7, r)

r += 1
hdr(ws7, r, 2, "MAP WORK CHECKLIST — What to practise on the map", RED, size=12, colspan=4); rh(ws7, r, 24)
map_items = [
    "[ ] Mark and label all 7 land-neighbouring countries of India.",
    "[ ] Mark and label Sri Lanka and Maldives (island neighbours).",
    "[ ] Show and label the Arabian Sea, Bay of Bengal, and Indian Ocean.",
    "[ ] Mark the Palk Strait between India and Sri Lanka.",
    "[ ] Label the direction (N/S/E/W) of each neighbour.",
    "[ ] Mark the Himalayan range in the north.",
    "[ ] Mark the Thar Desert in northwest India (Rajasthan).",
]
for i, item in enumerate(map_items):
    r += 1
    bg = LIGHT_RED if i % 2 == 0 else WHITE
    cell(ws7, r, 2, item, bg=bg, size=10, bold=False, colspan=4)
    rh(ws7, r, 28)
apply_border(ws7, r-6, 2, r, 5)

out_path = "/Users/gchauhan/Downloads/Grade 5/Grade5_SST_Vol2_Revision_Notes.xlsx"
wb.save(out_path)
print(f"Saved: {out_path}")
