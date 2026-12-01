"""Build a moving-comparison workbook for walkable Midwest and East Coast cities."""

from openpyxl import Workbook
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import date

OUT = r"C:\Users\impat\OneDrive\Desktop\GitHhub Repository\neocities-taystarlingtech\Walkable_Cities_Midwest_East_Coast.xlsx"

# Colors
NAVY = "1B365D"
TEAL = "2A6F7F"
GOLD = "C4A35A"
CREAM = "F7F3EA"
WHITE = "FFFFFF"
SLATE = "334155"
MUTED = "64748B"
ROW_ALT = "F1F5F9"
GREEN = "166534"
RED = "9F1239"
LIGHT_GREEN = "DCFCE7"
LIGHT_RED = "FEE2E2"
LIGHT_AMBER = "FEF3C7"
BORDER_C = "CBD5E1"

thin = Border(
    left=Side(style="thin", color=BORDER_C),
    right=Side(style="thin", color=BORDER_C),
    top=Side(style="thin", color=BORDER_C),
    bottom=Side(style="thin", color=BORDER_C),
)


def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def header_font():
    return Font(name="Calibri", bold=True, color=WHITE, size=11)


def title_font(size=18):
    return Font(name="Calibri", bold=True, color=NAVY, size=size)


def wrap():
    return Alignment(wrap_text=True, vertical="center", horizontal="left")


def center():
    return Alignment(wrap_text=True, vertical="center", horizontal="center")


wb = Workbook()

# ---------------------------------------------------------------------------
# README
# ---------------------------------------------------------------------------
ws = wb.active
ws.title = "How to use"

ws.merge_cells("A1:G1")
ws["A1"] = "Walkable Midwest & East Coast cities — moving comparison"
ws["A1"].font = title_font(20)
ws["A1"].alignment = Alignment(vertical="center")
ws.row_dimensions[1].height = 32

ws.merge_cells("A2:G2")
ws["A2"] = (
    f"Compiled {date.today().isoformat()} for Taylor. Numbers are metro-level starting points, not a quote for a specific street. "
    "Upload this file to Google Drive → Open with Google Sheets if you prefer Sheets."
)
ws["A2"].font = Font(name="Calibri", italic=True, color=MUTED, size=11)
ws["A2"].alignment = wrap()
ws.row_dimensions[2].height = 36

intro = [
    ("What's in this workbook", ""),
    ("Cities", "15 walkable cities on the East Coast or in the Midwest, ranked by Walk Score. Florida and West Coast cities are excluded."),
    ("Nearby suburbs", "Inner-ring towns that stay reasonably walkable and/or have rail into the core. Walk Scores for suburbs are citywide averages unless noted as downtown-only."),
    ("Compare view", "A slimmer table for sorting and filtering (cost, snow, tax, transit)."),
    ("Sources", "Every figure has a source and as-of date. OTP (on-time) definitions differ by transit agency — use the reliability rating, not a raw OTP horse race."),
    ("", ""),
    ("How the columns work", ""),
    ("Walk / Transit / Bike Score", "Walk Score (Redfin), 0–100. 90+ walker’s paradise; 70–89 very walkable; 50–69 somewhat walkable. Citywide averages hide huge neighborhood gaps."),
    ("Cost of living (US=100)", "BEA Regional Price Parities, 2024 (released Feb 2026). 110 means prices ~10% above the US average. Housing RPP is rents, not purchase prices."),
    ("Typical rent / home value", "Zillow ZORI (asking rent, all home types) and ZHVI (typical mid-market home) for the metro, October 2026. City cores and luxury neighborhoods cost more; outer suburbs less."),
    ("State income tax", "Tax Foundation rates as of 1 Jan 2026. Local wage taxes (NYC, Philly, Pittsburgh, Cleveland, St. Louis, Maryland counties) are called out separately — they matter."),
    ("Snowfall", "NOAA 1991–2020 climate normals at the primary city station. Lake-effect cities (Buffalo, Cleveland) vary a lot by neighborhood."),
    ("Transit reliability", "A 1–5 judgment from published OTP, network coverage, and 2025–26 agency reports. 5 = you can live without a car on most days; 1 = a car is the default."),
    ("", ""),
    ("Quick takeaways", ""),
    ("Best car-free daily life", "New York / Jersey City, Boston (plus Cambridge–Somerville), DC–Arlington, Chicago, Philadelphia."),
    ("Best value among walkable cores", "Pittsburgh, Cleveland, Buffalo, St. Louis, Milwaukee. Walkable downtowns and cheap housing; transit is usable but not NYC-class."),
    ("Snow belt tradeoff", "Minneapolis, Buffalo, Cleveland, Milwaukee, Boston, Pittsburgh get 40–95 inches a year. DC, Baltimore, St. Louis, Philly are the mild-winter walkable options."),
    ("Tax traps", "NYC stacks state + city tax. Philly and Pittsburgh add local wage tax on top of PA’s low 3.07% flat rate. Maryland counties add ~2.25–3.2% on top of state tax. Illinois is a simple 4.95% with no city income tax. Ohio’s state rate is only 2.75%, but Cleveland (and most Ohio cities) levy a local income tax."),
    ("Suburb strategy", "If you want a yard but still walk to coffee and a train: Oak Park / Evanston (Chicago); Brookline / Cambridge / Somerville / Quincy (Boston); Arlington / Alexandria / Bethesda / Silver Spring (DC); Narberth / Collingswood / Media (Philly); Hoboken / Jersey City (NYC, more “inner city” than suburb); Mt. Lebanon / Dormont (Pittsburgh); Hopkins / St. Paul (Twin Cities)."),
    ("", ""),
    ("Limitations", "Walk Score city rankings last fully published in 2021 (scores on city pages are still used by Redfin). Rents move monthly. Crime, schools, and flood/insurance are not in this sheet — check those before you tour. This is research, not tax, legal, or real-estate advice."),
]

ws["A4"] = "Section"
ws["B4"] = "Notes"
ws["A4"].font = header_font()
ws["B4"].font = header_font()
ws["A4"].fill = fill(NAVY)
ws["B4"].fill = fill(NAVY)
ws.merge_cells("B4:G4")

r = 5
for section, note in intro:
    ws.cell(r, 1, section).font = Font(name="Calibri", bold=bool(section), color=NAVY, size=11)
    ws.cell(r, 1).alignment = wrap()
    ws.cell(r, 1).fill = fill(CREAM if section and not note else WHITE)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws.cell(r, 2, note).alignment = wrap()
    ws.cell(r, 2).font = Font(name="Calibri", size=11, color=SLATE)
    ws.row_dimensions[r].height = 48 if note else 22
    r += 1

ws.column_dimensions["A"].width = 28
for col in "BCDEFG":
    ws.column_dimensions[col].width = 18
ws.freeze_panes = "A5"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "1:4"

# ---------------------------------------------------------------------------
# CITIES
# ---------------------------------------------------------------------------
cities_ws = wb.create_sheet("Cities")

city_headers = [
    "Rank (Walk Score)",
    "City",
    "State / DC",
    "Region",
    "Walk Score",
    "Walk rating",
    "Transit Score",
    "Bike Score",
    "Cost of living (US=100)",
    "Housing prices (rents, US=100)",
    "Typical rent (metro, $/mo)",
    "Typical home value (metro)",
    "Price-to-rent (years)",
    "Metro unemployment (Sep 2026)",
    "State income tax (2026)",
    "Top state rate",
    "Local income / wage tax",
    "Avg annual snowfall (in)",
    "Days with 1 in+ snow",
    "Winter burden",
    "Primary transit agency",
    "Transit reliability (1-5)",
    "Published on-time snapshot",
    "Car-free realistic?",
    "Best nearby walkable suburbs",
    "Housing & lifestyle notes",
    "Why it made the list",
]

# Data rows. Sources documented on Sources sheet.
# Winter burden: High 45+, Moderate 25-44, Mild <25
cities = [
    [
        1, "Jersey City", "NJ", "East Coast",
        86.6, "Very walkable", 70.5, 63.9,
        112.6, 148.6, 3450, 730098, 17.6, 0.045,
        "1.40%–10.75% (graduated; 8.97% over $500k single)", 0.1075,
        "None at city level",
        31.5, 7.1, "Moderate",
        "PATH, NJ Transit, Hudson-Bergen Light Rail, NYC subway via PATH",
        5, "PATH is frequent into Manhattan; NJ Transit rail OTP is generally strong. Treat as NYC-class access with PATH crowding at rush hour.",
        "Yes — among the few US cities where a car is a liability",
        "Hoboken (Walk 97), West New York (94), Union City, Weehawken, Montclair (rail village), Maplewood",
        "Uses NYC-metro Zillow figures. Jersey City itself is usually cheaper than Manhattan, still expensive vs the Midwest. Very dense, PATH to World Trade Center / 33rd St.",
        "Highest Walk Score in this set after NYC; full NYC job market without Manhattan rent.",
    ],
    [
        2, "New York City", "NY", "East Coast",
        88.0, "Very walkable", 88.6, 69.3,
        112.6, 148.6, 3450, 730098, 17.6, 0.045,
        "3.90%–10.90% (6.85% over ~$215k single)", 0.1090,
        "NYC resident tax ~3.078%–3.876% on top of state tax",
        29.8, 7.0, "Moderate",
        "MTA subway/bus, LIRR, Metro-North, PATH, NJ Transit",
        5, "Subway weekday OTP 83.7% in 2025 (record excluding pandemic). LIRR >96%. Metro-North 97.8%. Density and frequency beat OTP.",
        "Yes — the US benchmark",
        "Hoboken & Jersey City (NJ); Brooklyn/Queens neighborhoods if you want city not suburb; White Plains, Yonkers, New Rochelle (Metro-North); Maplewood, Montclair, South Orange (NJ Transit)",
        "Metro Zillow mixes NYC + NJ + Long Island. Manhattan 1-beds are far above $3,450. Outer-borough homes can be below the metro typical value. City income tax is a real line item.",
        "Best transit and walkability in the country. Cost and tax are the tradeoff.",
    ],
    [
        3, "Boston", "MA", "East Coast",
        82.8, "Very walkable", 72.4, 69.4,
        108.3, 148.4, 2945, 724414, 20.5, 0.039,
        "5% flat on most income; 9% over $1,083,150", 0.09,
        "None",
        49.2, 11.1, "High",
        "MBTA subway, bus, ferry, commuter rail",
        4, "Heavy rail reliability improved in 2025 after track/vehicle work. Bus reliability still below the MBTA’s 70% target. Commuter rail late-train share rose to 10.2% on the NEC in FY25.",
        "Yes in core + inner streetcar suburbs; harder beyond the T",
        "Cambridge (Walk 90), Somerville (89), Brookline (81), Malden (73), Quincy (63), Newton, Medford, Watertown",
        "Highest typical home value in this set after (tied with) NYC. Price-to-rent 20.5 leans rent-vs-buy. Independent towns around Boston are unusually walkable — they function like neighborhoods.",
        "East Coast’s most complete walkable region outside NYC, with a deep suburb bench on the T.",
    ],
    [
        4, "Chicago", "IL", "Midwest",
        77.2, "Very walkable", 65.0, 72.2,
        103.6, 112.0, 2123, 355724, 14.0, 0.044,
        "4.95% flat", 0.0495,
        "None (no city income tax)",
        38.4, 11.4, "Moderate",
        "CTA 'L' and bus, Metra, Pace",
        4, "CTA publishes delays and trip delivery, not a simple OTP %. Network coverage is excellent on the North/West Side 'L'. Metra is typically ~95% on time. Bus bunching and slow zones remain the weak spots.",
        "Yes along the 'L'; a car helps on the far South/Northwest Side",
        "Oak Park (Walk 78, Transit 61), Evanston (76 / 51), Berwyn, Forest Park, Skokie, La Grange (BNSF downtown), Downers Grove",
        "Best Midwest combination of walkability, jobs, and housing cost. ZHVI ~$356k. Illinois flat tax is simple. Winter is real but milder than Minneapolis or Buffalo.",
        "Most walkable large Midwest city. Strong food, transit, and relatively affordable housing.",
    ],
    [
        5, "Washington", "DC", "East Coast",
        76.7, "Very walkable", 68.7, 69.5,
        108.9, 151.1, 2379, 568080, 19.9, 0.037,
        "4.00%–10.75% (8.50% over $60k; 10.75% over $1M)", 0.1075,
        "DC tax is the local tax (no separate city layer). VA suburbs use VA tax; MD suburbs add county piggyback.",
        13.7, 3.7, "Mild",
        "WMATA Metrorail and Metrobus, MARC, VRE, DC Streetcar",
        4, "Metrorail OTP 88.3% FY2025 and 88.9% Q1 FY2026 (target 91%). Metrobus ~76.5% OTP. Automatic train operation is rolling out. Coverage into inner MD/VA suburbs is a superpower.",
        "Yes in DC, Arlington, Alexandria, and Metro-adjacent Bethesda/Silver Spring",
        "Arlington, VA (Walk 71, Transit 59); Alexandria; Bethesda; Silver Spring; Falls Church; Takoma Park; College Park",
        "Highest housing RPP in this set (151). Federal/contractor job market. Living in Arlington or Alexandria swaps DC’s high brackets for VA’s 5.75% top rate with no millionaire surcharge.",
        "Walkable capital with the best winter among East Coast walkable cities and a deep Metro-suburb map.",
    ],
    [
        6, "Providence", "RI", "East Coast",
        76.0, "Very walkable", None, None,
        101.8, 103.9, 2145, 519666, 20.2, 0.035,
        "3.75% / 4.75% / 5.99% (top over $186,450)", 0.0599,
        "None",
        41.5, 10.8, "Moderate",
        "RIPTA buses; MBTA Providence/Stoughton Line and Amtrak to Boston",
        3, "Local transit is bus-first (RIPTA). The win is the rail commute to Boston (~35–45 min). Citywide Transit Score is not published on Walk Score’s large-city table; downtown is well served, outer neighborhoods less so.",
        "Mostly yes downtown / East Side; Boston commute works by rail",
        "Pawtucket, Central Falls, Cranston (pockets), Newport (further), Attleboro MA (MBTA)",
        "Walk Score 76 with 178k people — a compact New England city. Housing is cheaper than Boston but the metro typical home is still ~$520k. Good if you want Boston access without Boston rent.",
        "Most walkable mid-size New England city; Boston is a train ride away.",
    ],
    [
        7, "Philadelphia", "PA", "East Coast",
        74.8, "Very walkable", 67.0, 66.7,
        102.6, 113.1, 1884, 384753, 17.0, 0.036,
        "3.07% flat", 0.0307,
        "Philadelphia resident wage tax 3.75% (nonresident 3.44% as of recent years — verify). That more than doubles the state bite for city residents.",
        23.1, 5.2, "Mild",
        "SEPTA subway, trolley, bus, Regional Rail; PATCO to South Jersey; NJ Transit",
        4, "Coverage is excellent in Center City and along Regional Rail / PATCO. SEPTA’s NEC late-train share rose 3.3 points in FY25 and cancellations increased — Regional Rail reliability is the sore spot. Subway/trolley remain the daily workhorses.",
        "Yes in Center City, University City, many inner neighborhoods; mixed in far Northeast",
        "Narberth, Ardmore, Media, Collingswood NJ (Walk downtown 74, PATCO), Haddonfield NJ, Jenkintown, Ambler, Doylestown (downtown scores 90+)",
        "State tax is low; city wage tax is not. Metro home values ~$385k hide a cheap city proper vs expensive Main Line. Mild winters vs New England.",
        "Walkable, historic, and cheaper than NYC/Boston/DC with real rail into the suburbs.",
    ],
    [
        8, "Minneapolis", "MN", "Midwest",
        71.4, "Very walkable", 55.0, 83.5,
        104.8, 111.8, 1733, 383170, 18.4, 0.045,
        "5.35% / 6.80% / 7.85% / 9.85% (9.85% over $203k single)", 0.0985,
        "None",
        51.2, 14.6, "High",
        "Metro Transit buses, Blue/Green light rail, bus rapid transit",
        3, "2025: Blue Line 90% OTP, Green Line 71%, buses 74%. Best-in-class biking (Bike Score 83.5). Winter walking is the constraint, not the network map.",
        "Yes in dense south Minneapolis / Uptown / downtown in warm months; winter favors a car or excellent gear",
        "St. Paul (Walk 60, Transit 46), Hopkins (76 local walkability index), Richfield, Columbia Heights, St. Louis Park, Edina (more car-oriented)",
        "COL near national average despite a high state income tax. Outstanding lakes/parks/bike trails. Plan for 50+ inches of snow and serious cold.",
        "Most bikeable US city; walkable core with Twin Cities job market and reasonable housing.",
    ],
    [
        9, "Arlington", "VA", "East Coast",
        71.2, "Very walkable", 58.6, 72.3,
        108.9, 151.1, 2379, 568080, 19.9, 0.037,
        "2.00%–5.75% (top rate starts at $17,000 taxable)", 0.0575,
        "No extra city tax (Arlington is a county). Uses Virginia rates, not DC.",
        13.7, 3.7, "Mild",
        "WMATA Metro (Orange/Silver/Blue), ART buses, Capital Bikeshare",
        5, "Same WMATA rail OTP as DC (~89%). Multiple Metro stations (Rosslyn, Court House, Clarendon, Ballston, Pentagon, Crystal City, National Landing). This is the model “walkable suburb.”",
        "Yes along the Metro corridors (Clarendon, Ballston, Crystal City, National Landing)",
        "Alexandria, Falls Church, Bethesda MD, DC neighborhoods, Fairfax (Orange Line)",
        "Counted as a city because Walk Score ranks it separately (pop ~208k). Housing costs track the expensive DC metro. Tax is meaningfully lower than living in DC proper.",
        "Walkable inner suburb with Metro in the commercial corridors and milder taxes than DC.",
    ],
    [
        10, "Buffalo", "NY", "East Coast",
        66.6, "Somewhat walkable", 47.5, 62.8,
        95.8, 81.0, 1444, 284125, 16.4, 0.042,
        "3.90%–10.90% (same NY brackets; no NYC city tax)", 0.1090,
        "No NYC-style city income tax. Some local taxes/fees exist; far below NYC.",
        95.4, 25.6, "High",
        "NFTA Metro Rail (above-ground light rail) and buses",
        3, "A useful north–south Metro Rail spine downtown to the university area; most of the region is bus. Frequency is not NYC. Snow operations are a core competency — and a necessity.",
        "Yes in downtown, Elmwood Village, Allentown, Hertel; no elsewhere",
        "Amherst, Tonawanda, Kenmore, Hamburg, Niagara Falls (own metro character)",
        "Cheapest East Coast walkable city in this set on COL (95.8) and housing RPP (81). Lake-effect snow is the lifestyle filter: ~95 inches a year, ~26 days with 1\"+.",
        "Genuinely walkable neighborhoods at Midwest prices, if you accept lake-effect winter.",
    ],
    [
        11, "St. Louis", "MO", "Midwest",
        65.7, "Somewhat walkable", 42.6, 57.7,
        95.1, 79.0, 1416, 272313, 16.0, 0.034,
        "2.00%–4.70% (top 4.70% over $9,436)", 0.0470,
        "St. Louis City earnings tax 1% of wages (city residents and people who work in the city)",
        16.6, 5.1, "Mild",
        "Metro Transit MetroLink light rail and buses (Bi-State)",
        3, "MetroLink is a simple two-line system (airport, downtown, Illinois suburbs). Coverage is limited compared with Chicago. Fine if you live near a station; a car is common otherwise.",
        "In pocket neighborhoods (Central West End, Soulard, The Grove, downtown) — not citywide",
        "Clayton, Maplewood, Kirkwood, University City, Ferguson (uneven), Belleville IL (MetroLink)",
        "Lowest housing RPP in this set (79) with a mild winter. City/county split and local 1% earnings tax are the planning details. Crime and school variation are neighborhood-specific — tour, don’t average.",
        "Walkable historic core, cheap housing, light rail, and the mildest Midwest winter here.",
    ],
    [
        12, "Baltimore", "MD", "East Coast",
        64.3, "Somewhat walkable", 53.2, 53.4,
        104.5, 118.2, 1916, 395589, 17.2, 0.035,
        "2.00%–6.50% (6.50% over $1M); most filers 4.75%–5.75%", 0.0650,
        "Maryland county piggyback. Baltimore City rate is among the higher local add-ons (~3.2% historically — confirm current city rate). Combined state+local often ~8%+.",
        19.3, 4.6, "Mild",
        "MTA Maryland (Metro SubwayLink, Light RailLink, buses, MARC to DC)",
        3, "Metro Subway and Light Rail exist but are limited compared with DC. MARC Penn Line to DC is the regional superpower. Bus reliability has been a chronic complaint; the network is being redesigned.",
        "In Fells Point, Federal Hill, Mount Vernon, Charles Village; MARC makes a DC job viable",
        "Towson, Catonsville, Ellicott City (downtown), Columbia, Silver Spring (toward DC), Annapolis (further)",
        "Cheaper than DC with a MARC commute option. Local income tax is easy to underestimate. Neighborhood quality varies sharply — same advice as St. Louis: pick a few blocks, not a metro average.",
        "Walkable harbor neighborhoods, MARC to DC, milder winter, lower housing than the capital.",
    ],
    [
        13, "Pittsburgh", "PA", "East Coast / Midwest edge",
        62.4, "Somewhat walkable", 55.2, 54.9,
        94.7, 72.0, 1478, 225658, 12.7, 0.030,
        "3.07% flat", 0.0307,
        "Pittsburgh earned income tax 3% (city). Combined with state, residents often pay ~6% on wages.",
        44.1, 14.5, "Moderate",
        "Pittsburgh Regional Transit buses, 'T' light rail, inclines",
        3, "FY2025: light rail OTP 84%; bus OTP often misses the 75% route standard (78 routes below it). Missed trips improved to 0.3% after operator hiring. Hills make walking and bus OTP harder.",
        "Yes in Lawrenceville, Shadyside, Squirrel Hill, downtown, South Side; the T helps the South Hills",
        "Dormont, Mt. Lebanon (on the T), Carnegie, Edgewood, Swissvale, Sewickley, Aspinwall",
        "Cheapest typical home value in this set (~$226k) and the lowest price-to-rent (12.7, buy-leaning). Hills + snow + 3% city wage tax are the tradeoffs. Strong universities and hospitals.",
        "Most affordable walkable large city in the East, with a light-rail suburb option in the South Hills.",
    ],
    [
        14, "Milwaukee", "WI", "Midwest",
        61.5, "Somewhat walkable", 48.7, 57.6,
        96.9, 97.1, 1501, 382089, 21.2, 0.032,
        "3.50%–7.65% (5.30% over ~$52k; 7.65% over $332k single)", 0.0765,
        "None",
        48.7, 13.6, "High",
        "MCTS buses (The Hop streetcar is a downtown circulator, not a metro system)",
        3, "MCTS reported 80% bus OTP in 2025. No heavy rail. The Hop is downtown-only. Walkable east side / downtown; most of the county is a car city.",
        "In downtown, East Side, Walker’s Point, Bay View — not metro-wide",
        "Wauwatosa (Walk 60), West Allis (60), Shorewood, Whitefish Bay, Racine (further)",
        "Home values are higher than rents would suggest (price-to-rent 21.2). Third Coast lakefront living with Chicago ~90 minutes by train/car. Snow similar to Boston.",
        "Walkable lakefront city at below-average COL, with inner streetcar-era suburbs.",
    ],
    [
        15, "Cleveland", "OH", "Midwest",
        57.1, "Somewhat walkable", 43.9, 52.3,
        93.9, 79.4, 1417, 249000, 14.6, 0.016,
        "2.75% flat on nonbusiness income over $26,050 (2026)", 0.0275,
        "Cleveland municipal income tax 2.5% (typical Ohio city tax). State + city is still moderate.",
        63.8, 19.5, "High",
        "GCRTA Rapid (Red/Blue/Green rail) and buses, HealthLine BRT",
        3, "The Red Line to the airport and Blue/Green lines to the east side are useful if you live near them. Much of the city is bus + car. Lake-effect snow hits the east side harder.",
        "In Ohio City, Tremont, downtown, University Circle, Lakewood; otherwise no",
        "Lakewood (often cited as the walkable inner-ring), Cleveland Heights, Shaker Heights (on the Rapid), Lakewood Park, Rocky River",
        "Lowest COL in this set (93.9) with a 2.75% state rate. Unemployment print in the Zillow table (1.6%) is unusually low — treat as a snapshot, not a structural fact. Housing is cheap; winter and industrial-era vacancy are the filters.",
        "Walkable pockets, Rapid to the airport, cheap housing, low state tax, serious lake-effect snow.",
    ],
]

cities_ws.merge_cells("A1:AA1")
cities_ws["A1"] = "Walkable cities — Midwest & East Coast (citywide scores; metro housing and prices)"
cities_ws["A1"].font = title_font(16)
cities_ws["A1"].alignment = Alignment(vertical="center")
cities_ws.row_dimensions[1].height = 28

cities_ws.merge_cells("A2:AA2")
cities_ws["A2"] = (
    "Filter/sort the header row. Green Walk Score = easier without a car. Red snowfall = heavier winter. Rent and home value are Zillow metro typicals (Oct 2026), not neighborhood medians."
)
cities_ws["A2"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)
cities_ws.row_dimensions[2].height = 22

for c, h in enumerate(city_headers, 1):
    cell = cities_ws.cell(3, c, h)
    cell.font = header_font()
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = thin
cities_ws.row_dimensions[3].height = 42
cities_ws.auto_filter.ref = f"A3:AA{3 + len(cities)}"
cities_ws.freeze_panes = "C4"

for i, row in enumerate(cities):
    r = 4 + i
    bg = CREAM if i % 2 == 0 else WHITE
    for c, val in enumerate(row, 1):
        cell = cities_ws.cell(r, c, val)
        cell.font = Font(name="Calibri", size=10, color=SLATE)
        cell.fill = fill(bg)
        cell.border = thin
        cell.alignment = wrap()
    cities_ws.row_dimensions[r].height = 78
    # number formats
    cities_ws.cell(r, 11).number_format = '"$"#,##0'
    cities_ws.cell(r, 12).number_format = '"$"#,##0'
    cities_ws.cell(r, 13).number_format = "0.0"
    cities_ws.cell(r, 14).number_format = "0.0%"
    cities_ws.cell(r, 16).number_format = "0.00%"
    cities_ws.cell(r, 18).number_format = "0.0"
    cities_ws.cell(r, 19).number_format = "0.0"
    cities_ws.cell(r, 5).number_format = "0.0"
    cities_ws.cell(r, 7).number_format = "0.0"
    cities_ws.cell(r, 8).number_format = "0.0"
    cities_ws.cell(r, 9).number_format = "0.0"
    cities_ws.cell(r, 10).number_format = "0.0"

last_city = 3 + len(cities)

# Walk Score color scale
cities_ws.conditional_formatting.add(
    f"E4:E{last_city}",
    ColorScaleRule(start_type="num", start_value=55, start_color="FECACA",
                   mid_type="num", mid_value=72, mid_color="FDE68A",
                   end_type="num", end_value=90, end_color="86EFAC"),
)
cities_ws.conditional_formatting.add(
    f"I4:I{last_city}",
    ColorScaleRule(start_type="num", start_value=93, start_color="86EFAC",
                   mid_type="num", mid_value=104, mid_color="FDE68A",
                   end_type="num", end_value=113, end_color="FECACA"),
)
cities_ws.conditional_formatting.add(
    f"K4:K{last_city}",
    ColorScaleRule(start_type="min", start_color="86EFAC",
                   mid_type="percentile", mid_value=50, mid_color="FDE68A",
                   end_type="max", end_color="FECACA"),
)
cities_ws.conditional_formatting.add(
    f"R4:R{last_city}",
    ColorScaleRule(start_type="num", start_value=10, start_color="DBEAFE",
                   mid_type="num", mid_value=40, mid_color="FDE68A",
                   end_type="num", end_value=95, end_color="93C5FD"),
)
cities_ws.conditional_formatting.add(
    f"V4:V{last_city}",
    ColorScaleRule(start_type="num", start_value=2, start_color="FECACA",
                   mid_type="num", mid_value=3.5, mid_color="FDE68A",
                   end_type="num", end_value=5, end_color="86EFAC"),
)

widths = {
    "A": 12, "B": 16, "C": 12, "D": 22, "E": 12, "F": 16, "G": 12, "H": 12,
    "I": 14, "J": 16, "K": 16, "L": 18, "M": 14, "N": 14, "O": 28, "P": 12,
    "Q": 28, "R": 14, "S": 14, "T": 12, "U": 28, "V": 14, "W": 36, "X": 28,
    "Y": 36, "Z": 36, "AA": 28,
}
for col, w in widths.items():
    cities_ws.column_dimensions[col].width = w

cities_ws.auto_filter.ref = f"A3:{get_column_letter(len(city_headers))}{last_city}"
cities_ws.sheet_view.showGridLines = False
cities_ws.page_setup.orientation = "landscape"
cities_ws.page_setup.fitToPage = True
cities_ws.page_setup.fitToWidth = 1
cities_ws.page_setup.fitToHeight = 0
cities_ws.sheet_properties.pageSetUpPr.fitToPage = True
cities_ws.print_title_rows = "1:3"
cities_ws.page_setup.paperSize = cities_ws.PAPERSIZE_TABLOID

# ---------------------------------------------------------------------------
# COMPARE (sorted helper + chart data)
# ---------------------------------------------------------------------------
cmp_ws = wb.create_sheet("Compare")
cmp_headers = [
    "City", "Region", "Walk Score", "Transit Score", "COL index",
    "Typical rent", "Typical home", "Top state tax", "Local wage tax?",
    "Snow (in)", "Transit reliability", "Car-free?",
]
cmp_ws.merge_cells("A1:L1")
cmp_ws["A1"] = "Sortable snapshot — click a header to sort in Excel or Google Sheets"
cmp_ws["A1"].font = title_font(14)
cmp_ws.row_dimensions[1].height = 24

for c, h in enumerate(cmp_headers, 1):
    cell = cmp_ws.cell(2, c, h)
    cell.font = header_font()
    cell.fill = fill(TEAL)
    cell.alignment = center()
    cell.border = thin

# Pull via formulas so Compare stays in sync if someone edits Cities
# Cities data starts row 4; columns: B city, D region, E walk, G transit, I COL, K rent, L home, P top tax, Q local, R snow, V rel, X carfree
formula_map = [
    ("B", "A"),  # city -> A
    ("D", "B"),
    ("E", "C"),
    ("G", "D"),
    ("I", "E"),
    ("K", "F"),
    ("L", "G"),
    ("P", "H"),
    ("Q", "I"),
    ("R", "J"),
    ("V", "K"),
    ("X", "L"),
]

for i in range(len(cities)):
    src = 4 + i
    dest = 3 + i
    bg = CREAM if i % 2 == 0 else WHITE
    for src_col, dest_col in formula_map:
        cell = cmp_ws.cell(dest, ord(dest_col) - 64)
        cell.value = f"=Cities!{src_col}{src}"
        cell.fill = fill(bg)
        cell.border = thin
        cell.font = Font(name="Calibri", size=11, color=SLATE)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    cmp_ws.cell(dest, 6).number_format = '"$"#,##0'
    cmp_ws.cell(dest, 7).number_format = '"$"#,##0'
    cmp_ws.cell(dest, 8).number_format = "0.00%"
    cmp_ws.row_dimensions[dest].height = 22

cmp_last = 2 + len(cities)
cmp_ws.auto_filter.ref = f"A2:L{cmp_last}"
cmp_ws.freeze_panes = "B3"
cmp_ws.conditional_formatting.add(
    f"C3:C{cmp_last}",
    ColorScaleRule(start_type="min", start_color="FECACA",
                   mid_type="percentile", mid_value=50, mid_color="FDE68A",
                   end_type="max", end_color="86EFAC"),
)
cmp_ws.conditional_formatting.add(
    f"F3:F{cmp_last}",
    ColorScaleRule(start_type="min", start_color="86EFAC",
                   mid_type="percentile", mid_value=50, mid_color="FDE68A",
                   end_type="max", end_color="FECACA"),
)

for col, w in zip("ABCDEFGHIJKL", [16, 22, 12, 14, 12, 14, 16, 14, 18, 12, 16, 22]):
    cmp_ws.column_dimensions[col].width = w

# Chart: Walk Score vs rent — need numeric cache so chart works; use values not formulas for chart source
# Excel charts can use formula cells. Add a bar chart of Walk Score.
chart = BarChart()
chart.type = "bar"
chart.title = "Walk Score (higher is better)"
chart.y_axis.title = None
chart.x_axis.title = "Walk Score"
data = Reference(cmp_ws, min_col=3, min_row=2, max_row=cmp_last)
cats = Reference(cmp_ws, min_col=1, min_row=3, max_row=cmp_last)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.shape = 4
chart.legend = None
chart.style = 10
chart.height = 10
chart.width = 15
cmp_ws.add_chart(chart, "A20")

chart2 = BarChart()
chart2.type = "bar"
chart2.title = "Typical metro rent (Oct 2026)"
data2 = Reference(cmp_ws, min_col=6, min_row=2, max_row=cmp_last)
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(cats)
chart2.legend = None
chart2.style = 11
chart2.height = 10
chart2.width = 15
cmp_ws.add_chart(chart2, "G20")

cmp_ws["A36"] = "Tip: In Google Sheets, charts may need to be recreated; the tables and filters transfer cleanly."
cmp_ws["A36"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)

# ---------------------------------------------------------------------------
# SUBURBS
# ---------------------------------------------------------------------------
sub_ws = wb.create_sheet("Nearby suburbs")
sub_headers = [
    "Metro / core city",
    "Suburb or inner city",
    "State",
    "Type",
    "Walk Score (citywide unless noted)",
    "Transit Score",
    "Commute mode to core",
    "Rough commute",
    "Housing vs core",
    "Notes for movers",
]

suburbs = [
    ["New York / Jersey City", "Hoboken", "NJ", "Inner city / PATH town", 97, 74, "PATH, ferry, Hudson-Bergen Light Rail", "10–20 min to Midtown/WTC", "Similar to JC; still very expensive", "Walk Score 97 — errands without a car. Tiny lots, high rents, PATH crowding."],
    ["New York / Jersey City", "West New York / Union City", "NJ", "Hudson County dense town", 94, 72, "Bus, light rail, NY Waterway", "25–40 min", "Cheaper than Hoboken/JC", "Extremely dense. Spanish-speaking communities, bus-heavy, great skyline access."],
    ["New York / Jersey City", "Montclair", "NJ", "Rail village", None, None, "NJ Transit Midtown Direct", "35–50 min to Penn", "Cheaper than Manhattan; family housing", "Walkable downtown around the stations; hills and a car still common off-downtown."],
    ["New York / Jersey City", "Maplewood / South Orange", "NJ", "Rail village", None, None, "NJ Transit", "35–45 min to Penn", "Family housing, below Manhattan", "Classic commuter villages with small walkable downtowns."],
    ["New York / Jersey City", "White Plains", "NY", "Metro-North city", None, None, "Metro-North Harlem", "35–45 min to Grand Central", "Expensive for NY suburbs", "More of a small city. Car-optional downtown, car-typical elsewhere."],
    ["Boston", "Cambridge", "MA", "Independent inner city", 90, 70, "Red Line, buses, bike", "10–25 min to downtown Boston", "At or above Boston", "Walk 90 / Bike 96. Harvard/MIT. Often more expensive than Boston proper."],
    ["Boston", "Somerville", "MA", "Independent inner city", 89, 62, "Green Line Extension, Red Line (Davis/Porter)", "15–30 min", "High, slightly below Cambridge", "Dense triple-deckers, restaurants, GLX. One of the best US 'suburbs' for car-free living."],
    ["Boston", "Brookline", "MA", "Streetcar suburb / town", 81, 67, "Green Line C/D, buses", "15–30 min", "Very high", "Excellent schools (town-dependent), apartments + single family, Green Line spine."],
    ["Boston", "Malden", "MA", "Orange Line suburb", 73, 53, "Orange Line", "20–30 min", "More affordable than Cambridge", "Increasingly a value play on rapid transit."],
    ["Boston", "Quincy", "MA", "Red Line suburb", 63, 47, "Red Line, ferry", "20–35 min", "More affordable", "Wollaston/North Quincy more walkable than South Quincy."],
    ["Boston", "Newton", "MA", "Streetcar / commuter-rail city", 57, 40, "Green Line D, commuter rail", "20–40 min", "Very expensive single family", "Village centers (Newton Centre, West Newton) are walkable; most of Newton is not."],
    ["Chicago", "Oak Park", "IL", "El + historic village", 78, 61, "Green/Blue Line, Metra", "20–30 min to Loop", "Higher than city median", "Frank Lloyd Wright, apartments + greystones, real downtown. Top Chicago suburb for car-light living."],
    ["Chicago", "Evanston", "IL", "Purple Line college city", 76, 51, "Purple Line, Metra", "25–40 min", "Higher ($481k-class medians in local roundups)", "Northwestern, lakefront, downtown Evanston. Bike Score 89."],
    ["Chicago", "Berwyn", "IL", "Inner bungalow suburb", None, None, "CTA buses, nearby Pink/Blue, BNSF", "25–40 min", "More affordable", "Dense housing, growing restaurant strip on 31st/Cermak. Less 'downtown' than Oak Park."],
    ["Chicago", "Forest Park", "IL", "Blue Line terminus village", None, None, "Blue Line", "25–35 min", "Mid", "Small, walkable core at the end of the Blue Line."],
    ["Chicago", "La Grange", "IL", "BNSF Metra town", None, None, "BNSF Metra (fast downtown)", "25–30 min express", "Higher", "Textbook walkable Metra downtown; residential blocks still assume a car."],
    ["Washington", "Arlington (Clarendon–Ballston–Crystal City)", "VA", "Urban county / Metro corridor", 71, 59, "Orange/Silver/Blue Metro", "10–25 min to downtown DC", "Similar to DC", "Live on the corridors. Interior Arlington is garden apartments + cars."],
    ["Washington", "Alexandria (Old Town / Eisenhower)", "VA", "Historic city + Metro", None, None, "Blue/Yellow Metro, VRE, Amtrak", "15–30 min", "High", "Old Town is walkable and expensive. Eisenhower Ave and Potomac Yard are newer Metro-oriented."],
    ["Washington", "Bethesda", "MD", "Red Line downtown", None, None, "Red Line", "20–30 min", "Very high", "Downtown Bethesda is walkable; most of Bethesda is not. Montgomery County local income tax applies."],
    ["Washington", "Silver Spring", "MD", "Red Line downtown", None, None, "Red Line, MARC, buses", "20–30 min", "High but below Bethesda", "One of the more urban MD downtowns. County piggyback tax."],
    ["Washington", "Falls Church", "VA", "Orange Line small city", None, None, "Orange Line", "25–35 min", "High", "Tiny independent city. East Falls Church station is the transit play."],
    ["Philadelphia", "Narberth", "PA", "Main Line borough", 90, None, "SEPTA Paoli/Thorndale Regional Rail", "20–25 min to Center City", "High for its size", "Downtown Walk Score ~90. Tiny, expensive, extremely convenient."],
    ["Philadelphia", "Ardmore", "PA", "Main Line", None, None, "Regional Rail, Norristown High Speed Line nearby", "20–30 min", "High", "Suburban Square + walkable Lancaster Ave. Classic Main Line."],
    ["Philadelphia", "Media", "PA", "Trolley + rail borough", 94, None, "Route 101 trolley, Regional Rail", "30–40 min", "Mid-high", "Downtown Walk Score 94. County seat with a real main street."],
    ["Philadelphia", "Collingswood", "NJ", "PATCO town", 74, None, "PATCO Speedline", "15–20 min to Center City", "More affordable than Main Line", "Haddon Ave restaurants, farmers market, PATCO. Strong value if you can live in NJ."],
    ["Philadelphia", "Haddonfield", "NJ", "PATCO town", 91, None, "PATCO", "20 min", "Higher than Collingswood", "Historic downtown Walk Score 91. Family-oriented, pricey."],
    ["Philadelphia", "Jenkintown / Ambler", "PA", "Regional Rail boroughs", None, None, "SEPTA Regional Rail", "30–45 min", "Mid-high", "Walkable downtowns around the station; surrounding townships are car suburbs."],
    ["Minneapolis", "St. Paul", "MN", "Twin City (not a suburb)", 60, 46, "Green Line, buses", "25–40 min between downtowns", "Slightly cheaper than Minneapolis", "Own downtown and walkable neighborhoods (Cathedral Hill, Mac-Groveland). Treat as a second core."],
    ["Minneapolis", "Hopkins", "MN", "Green Line Extension / streetcar suburb", 76, None, "Green Line Extension (when in service), buses", "25–35 min", "Mid", "Local walkability indexes put Hopkins near the top of Twin Cities suburbs. Confirm current light-rail opening status."],
    ["Minneapolis", "Richfield", "MN", "Inner-ring", None, None, "Buses, Orange Line BRT, proximity to airport", "15–25 min", "More affordable", "Postwar, increasingly bike/BRT connected. Not a 19th-century downtown."],
    ["Minneapolis", "St. Louis Park", "MN", "Inner-ring", None, None, "Buses, future/near rapid transit", "15–25 min", "Mid-high", "Restaurants along Excelsior/36th. Mix of walkable nodes and strip retail."],
    ["Pittsburgh", "Mt. Lebanon", "PA", "South Hills T suburb", None, None, "Red Line 'T'", "20–30 min downtown", "Higher than city typical", "The model Pittsburgh streetcar suburb: Uptown business district + the T."],
    ["Pittsburgh", "Dormont", "PA", "T borough", None, None, "Red Line 'T'", "15–25 min", "More affordable than Mt. Lebanon", "Denser, smaller, very transit-oriented."],
    ["Pittsburgh", "Edgewood / Swissvale", "PA", "East busway towns", None, None, "East Busway (Martin Luther King Jr. East Busway)", "15–25 min", "Mid", "Busway is closer to BRT than a normal bus. Good if you work downtown/Oakland."],
    ["Pittsburgh", "Sewickley", "PA", "Ohio River town", None, None, "Bus, car, limited rail", "25–40 min", "High", "Walkable village core; most residents still drive."],
    ["Milwaukee", "Wauwatosa", "WI", "Inner-ring", 60, 43, "MCTS buses, The Hop does not reach here", "15–25 min", "Higher", "Village of Wauwatosa is walkable; much of Tosa is not. No regional rail."],
    ["Milwaukee", "West Allis", "WI", "Inner-ring", 60, 43, "MCTS", "15–25 min", "More affordable", "Older street grid, improving downtown nodes."],
    ["Milwaukee", "Shorewood / Whitefish Bay", "WI", "North Shore villages", None, None, "MCTS, bike along the lake", "15–25 min", "High", "Lakefront, walkable commercial streets, limited transit frequency."],
    ["Cleveland", "Lakewood", "OH", "Inner-ring city", None, None, "RTA buses, Cleveland Clinic / downtown buses", "20–30 min", "Higher than Cleveland typical, still Midwestern", "Often ranked the most walkable Cleveland suburb. Detroit Ave commercial strip."],
    ["Cleveland", "Cleveland Heights / Shaker Heights", "OH", "East Rapid suburbs", None, None, "Blue/Green Rapid", "20–35 min to downtown / University Circle", "Mid-high", "Shaker was built around the Rapid. University Circle jobs are closer than downtown for many."],
    ["Cleveland", "Ohio City / Tremont", "OH", "In-city neighborhoods (not suburbs)", None, None, "Red Line (Ohio City), buses, bike", "10–20 min downtown", "City prices", "Listed because many movers want 'suburb feel' and actually want these neighborhoods instead."],
    ["St. Louis", "Clayton", "MO", "Job-center inner suburb", None, None, "MetroLink nearby, buses, car", "15–25 min", "Much higher than city", "County seat, offices, walkable core. St. Louis County (no city earnings tax if you live and work in the county — verify your commute)."],
    ["St. Louis", "Maplewood / The Loop (U. City)", "MO", "Inner-ring / in-city edge", None, None, "MetroLink (U. City), buses", "15–25 min", "Mid", "Delmar Loop is one of the region’s walkable strips. Maplewood has a small downtown."],
    ["St. Louis", "Kirkwood", "MO", "Rail suburb", None, None, "Amtrak / possible future, mostly car today", "25–35 min", "High", "Strong small-city downtown. Transit to jobs is the weak link."],
    ["Baltimore", "Towson", "MD", "County seat", None, None, "Buses, light rail not in the core", "25–40 min", "Higher", "Walkable downtown pocket; most of Towson is arterial. Baltimore County local tax."],
    ["Baltimore", "Catonsville / Ellicott City (downtown)", "MD", "Historic downtowns", None, None, "MARC (nearby), buses, car", "30–45 min", "High in Ellicott City", "Ellicott City historic district is walkable and flood-prone — check insurance."],
    ["Baltimore", "Columbia", "MD", "Planned city", None, None, "Buses to DC/Baltimore, car", "30–50 min", "High", "Village centers, not a 19th-century grid. Between Baltimore and DC."],
    ["Providence", "Pawtucket", "RI", "Inner city", None, None, "RIPTA, MBTA (Pawtucket/Central Falls station)", "10–20 min", "More affordable", "New MBTA station is the story. Gritty + improving."],
    ["Providence", "Newport", "RI", "Separate city", None, None, "Seasonal ferry, car, limited bus", "45–75 min", "High / tourist", "Extremely walkable historic core; not a practical Providence suburb for daily commuting."],
    ["Buffalo", "Kenmore / Tonawanda", "NY", "Inner-ring", None, None, "NFTA buses", "15–25 min", "Mid", "Street grid, local commercial streets. Metro Rail does not reach most of it."],
    ["Buffalo", "Amherst (UB area)", "NY", "University suburb", None, None, "Metro Rail to South Campus, buses", "20–35 min", "Mid", "Metro Rail’s northern end. Campus-oriented more than a historic downtown."],
]

sub_ws.merge_cells("A1:J1")
sub_ws["A1"] = "Nearby suburbs and inner towns — walkable or rail-served"
sub_ws["A1"].font = title_font(16)
sub_ws.merge_cells("A2:J2")
sub_ws["A2"] = (
    "Walk Scores with a number are Walk Score citywide figures. Downtown-only scores (Narberth, Media, Haddonfield) are labeled in notes and are not comparable to citywide averages. Blank scores mean no reliable citywide figure — visit and walk a grocery trip before you bid."
)
sub_ws["A2"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)
sub_ws.row_dimensions[1].height = 26
sub_ws.row_dimensions[2].height = 36

for c, h in enumerate(sub_headers, 1):
    cell = sub_ws.cell(3, c, h)
    cell.font = header_font()
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = thin
sub_ws.row_dimensions[3].height = 36

for i, row in enumerate(suburbs):
    r = 4 + i
    bg = CREAM if i % 2 == 0 else WHITE
    for c, val in enumerate(row, 1):
        cell = sub_ws.cell(r, c, val)
        cell.font = Font(name="Calibri", size=10, color=SLATE)
        cell.fill = fill(bg)
        cell.border = thin
        cell.alignment = wrap()
    sub_ws.row_dimensions[r].height = 48

sub_last = 3 + len(suburbs)
sub_ws.auto_filter.ref = f"A3:J{sub_last}"
sub_ws.freeze_panes = "B4"
sub_ws.conditional_formatting.add(
    f"E4:E{sub_last}",
    ColorScaleRule(start_type="num", start_value=50, start_color="FECACA",
                   mid_type="num", mid_value=75, mid_color="FDE68A",
                   end_type="num", end_value=97, end_color="86EFAC"),
)

for col, w in zip("ABCDEFGHIJ", [26, 42, 8, 28, 18, 14, 36, 22, 28, 48]):
    sub_ws.column_dimensions[col].width = w
sub_ws.sheet_view.showGridLines = False
sub_ws.page_setup.orientation = "landscape"
sub_ws.print_title_rows = "1:3"

# ---------------------------------------------------------------------------
# TAX DETAIL
# ---------------------------------------------------------------------------
tax_ws = wb.create_sheet("Taxes")
tax_ws.merge_cells("A1:F1")
tax_ws["A1"] = "Income tax detail (Tax Foundation, as of 1 Jan 2026) plus common local add-ons"
tax_ws["A1"].font = title_font(14)

tax_headers = ["Jurisdiction", "Applies to", "Structure", "Rates (single filer)", "Watch-outs", "Source"]
for c, h in enumerate(tax_headers, 1):
    cell = tax_ws.cell(3, c, h)
    cell.font = header_font()
    cell.fill = fill(TEAL)
    cell.alignment = center()
    cell.border = thin

tax_rows = [
    ["New York State", "NYC, Buffalo, and NY suburbs", "Graduated", "3.90% > $0; 4.40% > $8.5k; 5.15% > $11.7k; 5.40% > $13.9k; 5.90% > $80.7k; 6.85% > $215.4k; 9.65% > $1.08M; 10.30% > $5M; 10.90% > $25M", "Most professionals live in the 5.90%–6.85% bands. Millionaire rates are real in NYC finance.", "Tax Foundation 2026"],
    ["New York City", "NYC residents only", "Graduated city tax", "~3.078%–3.876% on top of state", "Jersey City / Hoboken residents do not pay this. Commuting into NYC from NJ has its own nonresident rules — get a CPA.", "NYC Dept. of Finance / Tax Foundation local-tax note"],
    ["New Jersey", "Jersey City, Hoboken, Collingswood, Haddonfield", "Graduated", "1.40% > $0; 1.75% > $20k; 3.50% > $35k; 5.53% > $40k; 6.37% > $75k; 8.97% > $500k; 10.75% > $1M", "Property taxes are the NJ killer, not the first income-tax brackets.", "Tax Foundation 2026"],
    ["Massachusetts", "Boston, Cambridge, Somerville, Brookline", "Two-rate", "5% on most income; 9% over $1,083,150 (2026 threshold)", "No local income tax. High housing and 5% on ordinary income.", "Tax Foundation 2026"],
    ["Washington, DC", "DC proper", "Graduated", "4% > $0; 6% > $10k; 6.5% > $40k; 8.5% > $60k; 9.25% > $250k; 9.75% > $500k; 10.75% > $1M", "8.5% starts at $60k — a middle-income rate, not a millionaire rate.", "Tax Foundation 2026"],
    ["Virginia", "Arlington, Alexandria, Falls Church", "Graduated, top rate early", "2% / 3% / 5% / 5.75% over $17,000", "Almost everyone pays 5.75%. No local income tax. Often cheaper than DC for the same Metro commute.", "Tax Foundation 2026"],
    ["Maryland", "Baltimore City and MD suburbs of DC/Baltimore", "Graduated state + county piggyback", "State 2.00%–6.50% (4.75% over $3k; 5.75% over $250k; 6.50% over $1M) plus county/city local tax", "Local add-on historically ~2.25–3.2% depending on county. Baltimore City is on the high end. Always add state+local.", "Tax Foundation 2026; Maryland Comptroller"],
    ["Pennsylvania", "Statewide", "Flat", "3.07%", "Looks cheap until you add city earned-income tax.", "Tax Foundation 2026"],
    ["Philadelphia", "City residents (and nonresident workers at a lower rate)", "Resident wage tax", "3.75% resident / ~3.44% nonresident (verify current year)", "State 3.07% + resident 3.75% ≈ 6.8% on wages. Moving to Collingswood NJ or Narberth PA changes this a lot.", "City of Philadelphia"],
    ["Pittsburgh", "City residents", "Earned income tax", "3% city (typical combined municipal + school — confirm your exact millage/EIT)", "State 3.07% + ~3% local. Still often cheaper all-in than NYC/DC because housing is so low.", "City of Pittsburgh / PA EIT"],
    ["Rhode Island", "Providence", "Graduated", "3.75% > $0; 4.75% > $82,050; 5.99% > $186,450", "No local income tax. Sales tax is high (7%).", "Tax Foundation 2026"],
    ["Illinois", "Chicago and IL suburbs", "Flat", "4.95%", "No city income tax. Property taxes in Cook County are high. Simple paycheck math.", "Tax Foundation 2026"],
    ["Minnesota", "Minneapolis / St. Paul", "Graduated", "5.35% > $0; 6.80% > $33,310; 7.85% > $109,430; 9.85% > $203,150", "Top rate is among the highest in this set and hits at ~$203k single. No local income tax.", "Tax Foundation 2026"],
    ["Wisconsin", "Milwaukee", "Graduated", "3.50% > $0; 4.40% > $15,110; 5.30% > $51,950; 7.65% > $332,720", "Most professionals are in the 5.30% band. No city income tax.", "Tax Foundation 2026"],
    ["Ohio", "Cleveland and most OH cities", "Flat state (2026) + municipal", "State 2.75% over $26,050. Cleveland city tax 2.5%.", "Ohio cities almost all have a local income tax. Credit for tax paid to the work city varies. Budget 5%+ combined in Cleveland.", "Tax Foundation 2026; City of Cleveland"],
    ["Missouri", "St. Louis", "Graduated state + city earnings tax", "State 2.00%–4.70% (top over $9,436). City earnings tax 1% if you live or work in the city.", "Living in Clayton and working in Clayton can avoid the city 1%. Living in the city does not.", "Tax Foundation 2026; City of St. Louis"],
]

for i, row in enumerate(tax_rows):
    r = 4 + i
    bg = CREAM if i % 2 == 0 else WHITE
    for c, val in enumerate(row, 1):
        cell = tax_ws.cell(r, c, val)
        cell.font = Font(name="Calibri", size=10, color=SLATE)
        cell.fill = fill(bg)
        cell.border = thin
        cell.alignment = wrap()
    tax_ws.row_dimensions[r].height = 56

tax_ws.row_dimensions[3].height = 22
for col, w in zip("ABCDEF", [22, 36, 22, 70, 48, 36]):
    tax_ws.column_dimensions[col].width = w
tax_ws.freeze_panes = "A4"
tax_ws.sheet_view.showGridLines = False
tax_ws.merge_cells("A21:F21")
tax_ws["A21"] = "Rates change. Confirm with a current paycheck estimator before you accept an offer. This is not tax advice."
tax_ws["A21"].font = Font(name="Calibri", italic=True, color=RED, size=10)

# ---------------------------------------------------------------------------
# SOURCES
# ---------------------------------------------------------------------------
src_ws = wb.create_sheet("Sources")
src_ws.merge_cells("A1:E1")
src_ws["A1"] = "Sources and as-of dates"
src_ws["A1"].font = title_font(16)

src_headers = ["Field", "Source", "As of", "URL", "Caveat"]
for c, h in enumerate(src_headers, 1):
    cell = src_ws.cell(3, c, h)
    cell.font = header_font()
    cell.fill = fill(NAVY)
    cell.alignment = center()
    cell.border = thin

sources = [
    ["Walk Score, Transit Score, Bike Score (cities)", "Walk Score / Redfin city rankings", "Published ranking 2021; city pages still used commercially 2025–26", "https://www.walkscore.com/cities-and-neighborhoods/", "Citywide average. A 62 Pittsburgh hides 90+ neighborhoods. Jersey City 86.6 is from the same table as NYC 88.0."],
    ["Walk Score (suburbs)", "Walk Score state city lists (MA, NJ, IL, WI, MN) and Philadelphia magazine downtown scores", "Walk Score city lists undated/current pages; Philly Mag downtown list March 2022", "https://www.walkscore.com/MA/ and https://www.phillymag.com/property/walkable-suburbs-neighborhoods-philadelphia/", "Philly suburb scores in the magazine feature are downtown scores, not township-wide."],
    ["Cost of living / housing RPP", "BEA Regional Price Parities, all-items and housing services", "2024 (BEA release 19 Feb 2026)", "https://www.bea.gov/data/prices-inflation/regional-price-parities-state-and-metro-area", "US = 100. Metro-level. Housing RPP is rental equivalent, not sale prices."],
    ["Typical rent (ZORI) and home value (ZHVI)", "Zillow Research via Main St Landlord metro table", "October 2026", "https://www.mainstlandlord.com/data/markets", "Metro typical, all home types. Not a 1-bedroom asking rent downtown."],
    ["Price-to-rent and unemployment", "Same Zillow table; unemployment from BLS LAUS", "ZHVI/ZORI Oct 2026; unemployment Sep 2026", "https://www.bls.gov/lau/", "Cleveland 1.6% looks like a data quirk or a tight month — verify on BLS before weighting it."],
    ["State income tax rates", "Tax Foundation, State Individual Income Tax Rates and Brackets 2026", "1 Jan 2026 (page as of Feb 2026)", "https://taxfoundation.org/data/all/state/state-income-tax-rates-2026/", "Excludes local taxes unless noted."],
    ["Local income / wage taxes", "Tax Foundation local-tax footnote; city revenue departments", "2023–2026 mix", "https://taxfoundation.org/local-income-taxes-2023/", "Philly, Pittsburgh, Cleveland, St. Louis, NYC, and Maryland counties change. Verify before a move."],
    ["Snowfall and snow days", "NOAA NCEI US Climate Normals 1991–2020 (city station)", "1991–2020 normals", "https://earthmapped.com/us-snowfall-map/", "Station snow ≠ your block. Buffalo lake-effect varies by miles."],
    ["MTA subway / LIRR / Metro-North OTP", "MTA / NY Governor press summary of 2025 performance", "Calendar 2025", "https://www.mta.info/press-release/icymi-governor-hochul-highlights-record-breaking", "OTP definitions differ from bus agencies."],
    ["WMATA OTP", "WMATA FY2025 Q4 and FY2026 Q1 Service Excellence reports", "FY2025 and Q1 FY2026", "https://www.wmata.com/", "Rail ~88–89%; bus ~76%."],
    ["MBTA reliability", "MBTA Fall 2025 Service Delivery Policy Annual Report; NEC Commission FY2025", "Fall 2025 / FY2025", "https://cdn.mbta.com/sites/default/files/2026-07/2026-07-14-service-delivery-policy-2025-annual-report.pdf", "Bus below 70% target. Heavy rail improved. NEC commuter-rail late share 10.2%."],
    ["SEPTA NEC punctuality", "Northeast Corridor Commission FY2025 Annual Report", "FY2025", "https://nec-commission.com/wp-content/uploads/FY_2025_NEC_Annual_Report_Final.pdf", "Largest PTL increase among NEC operators (+3.3 points). Not the same as subway OTP."],
    ["Metro Transit (Minneapolis) OTP", "Metro Transit Facts through 31 Dec 2025", "2025", "https://www.metrotransit.org/media/bv0nld13/2025-fact-book.pdf", "Blue 90 / Green 71 / bus 74."],
    ["Pittsburgh Regional Transit", "PRT Annual Service Report FY2025", "FY2025 (published Nov 2025)", "https://www.rideprt.org/globalassets/documents/reports-and-audits/2025-annual-service-report.pdf", "Light rail 84% OTP; many bus routes below 75% standard; 0.3% missed trips."],
    ["MCTS Milwaukee OTP", "MCTS Annual Report 2025", "2025", "https://www.ridemcts.com/RideMCTS/media/Files/about-us/Annual-Report_2025_Final.pdf", "80% bus OTP. Bus-only system."],
    ["CTA reliability", "CTA performance dashboard / RTA certification materials", "Dashboard current; simple OTP % not published for 2025", "https://www.transitchicago.com/performance/", "Do not invent a CTA OTP %. Use coverage + Metra punctuality + rider reports."],
    ["Suburb qualitative picks", "Walk Score lists; Philadelphia magazine; resident roundups of streetcar suburbs", "2022–2026", "Various", "Not a scientific ranking of 'best suburbs.' Biased toward rail + a real downtown."],
    ["Providence Walk Score", "Walk Score city page", "Current page (city average 76)", "https://www.walkscore.com/RI/Providence", "Transit Score not published as a single city number on the large-city table."],
]

for i, row in enumerate(sources):
    r = 4 + i
    bg = CREAM if i % 2 == 0 else WHITE
    for c, val in enumerate(row, 1):
        cell = src_ws.cell(r, c, val)
        cell.font = Font(name="Calibri", size=10, color=SLATE)
        cell.fill = fill(bg)
        cell.border = thin
        cell.alignment = wrap()
        if c == 4 and isinstance(val, str) and val.startswith("http"):
            cell.hyperlink = val
            cell.font = Font(name="Calibri", size=10, color="1D4ED8", underline="single")
    src_ws.row_dimensions[r].height = 48

for col, w in zip("ABCDE", [36, 42, 36, 70, 48]):
    src_ws.column_dimensions[col].width = w
src_ws.freeze_panes = "A4"
src_ws.sheet_view.showGridLines = False
src_ws.row_dimensions[3].height = 22

# ---------------------------------------------------------------------------
# SCORECARD (decision helper)
# ---------------------------------------------------------------------------
sc = wb.create_sheet("Your scorecard")
sc.merge_cells("A1:G1")
sc["A1"] = "Personal scorecard — weight what matters, then rank"
sc["A1"].font = title_font(16)
sc.merge_cells("A2:G2")
sc["A2"] = (
    "Edit the yellow weights so they add to 100. Scores 1–5 are already filled from the research (5 = better for a typical car-light mover). Change any score if your job, kids, or weather tolerance disagree. Weighted total is computed for you."
)
sc["A2"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)
sc.row_dimensions[2].height = 36

sc["A4"] = "Criterion"
sc["B4"] = "Weight %"
sc["A4"].font = header_font()
sc["B4"].font = header_font()
sc["A4"].fill = fill(NAVY)
sc["B4"].fill = fill(NAVY)

criteria = [
    ("Walkability / daily errands on foot", 20, "Higher Walk Score"),
    ("Transit reliability & coverage", 20, "Can you skip the car?"),
    ("Housing cost (rent + buy)", 20, "Lower rent/home = higher score"),
    ("Income tax burden (state + local)", 10, "Lower combined tax"),
    ("Winter / snowfall", 10, "Less snow = higher if you dislike winter"),
    ("Suburb options (rail + downtown)", 10, "Can you leave the core later?"),
    ("Overall cost of living", 10, "BEA RPP"),
]
for i, (name, wt, note) in enumerate(criteria):
    r = 5 + i
    sc.cell(r, 1, name).font = Font(name="Calibri", size=11)
    sc.cell(r, 2, wt).fill = fill(LIGHT_AMBER)
    sc.cell(r, 2).number_format = "0"
    sc.cell(r, 2).alignment = center()
    sc.cell(r, 3, note).font = Font(name="Calibri", italic=True, color=MUTED, size=10)
    sc.cell(r, 1).border = thin
    sc.cell(r, 2).border = thin
sc["A12"] = "Weight total (should be 100)"
sc["B12"] = "=SUM(B5:B11)"
sc["B12"].font = Font(name="Calibri", bold=True)
sc["B12"].number_format = "0"
sc.conditional_formatting.add(
    "B12",
    FormulaRule(formula=['B12<>100'], fill=fill(LIGHT_RED)),
)
sc.conditional_formatting.add(
    "B12",
    FormulaRule(formula=['B12=100'], fill=fill(LIGHT_GREEN)),
)

# City score matrix — 1-5 from research
# Criteria: walk, transit, housing cheap, tax, winter (mild=high), suburbs, COL cheap
score_headers = ["City"] + [c[0] for c in criteria] + ["Weighted score ( /5 )"]
sc["A14"] = "City scores (1 = weak for that criterion, 5 = strong). Yellow cells are editable."
sc["A14"].font = Font(name="Calibri", bold=True, color=NAVY)
sc.merge_cells("A14:I14")

for c, h in enumerate(score_headers, 1):
    cell = sc.cell(15, c, h)
    cell.font = header_font()
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = thin
sc.row_dimensions[15].height = 40

# walk, transit, housing, tax, winter, suburbs, COL
city_scores = {
    "Jersey City": (5, 5, 1, 3, 3, 4, 1),
    "New York City": (5, 5, 1, 1, 3, 4, 1),
    "Boston": (5, 4, 1, 3, 2, 5, 2),
    "Chicago": (4, 4, 4, 4, 3, 4, 3),
    "Washington": (4, 4, 2, 2, 5, 5, 2),
    "Providence": (4, 3, 2, 4, 3, 3, 3),
    "Philadelphia": (4, 4, 3, 3, 4, 5, 3),
    "Minneapolis": (4, 3, 3, 2, 2, 3, 3),
    "Arlington": (4, 5, 2, 3, 5, 5, 2),
    "Buffalo": (3, 3, 5, 3, 1, 2, 5),
    "St. Louis": (3, 3, 5, 4, 5, 3, 5),
    "Baltimore": (3, 3, 3, 2, 4, 3, 3),
    "Pittsburgh": (3, 3, 5, 3, 3, 4, 5),
    "Milwaukee": (3, 2, 4, 3, 2, 3, 4),
    "Cleveland": (3, 3, 5, 4, 1, 4, 5),
}

for i, (city, scores) in enumerate(city_scores.items()):
    r = 16 + i
    sc.cell(r, 1, city).font = Font(name="Calibri", bold=True, size=11)
    sc.cell(r, 1).border = thin
    for j, s in enumerate(scores):
        cell = sc.cell(r, 2 + j, s)
        cell.fill = fill(LIGHT_AMBER)
        cell.alignment = center()
        cell.border = thin
        cell.font = Font(name="Calibri", size=11)
    # weighted: sum(score * weight) / 100
    # weights B5:B11 map to columns B-H of scores
    parts = [f"B{16+i+0}"]  # dummy
    formula = (
        f"=($B$5*B{r}+$B$6*C{r}+$B$7*D{r}+$B$8*E{r}+$B$9*F{r}+$B$10*G{r}+$B$11*H{r})/100"
    )
    cell = sc.cell(r, 9, formula)
    cell.number_format = "0.00"
    cell.font = Font(name="Calibri", bold=True)
    cell.alignment = center()
    cell.border = thin
    sc.row_dimensions[r].height = 20

sc_last = 15 + len(city_scores)
sc.conditional_formatting.add(
    f"I16:I{sc_last}",
    ColorScaleRule(start_type="min", start_color="FECACA",
                   mid_type="percentile", mid_value=50, mid_color="FDE68A",
                   end_type="max", end_color="86EFAC"),
)
sc.conditional_formatting.add(
    f"B16:H{sc_last}",
    ColorScaleRule(start_type="num", start_value=1, start_color="FECACA",
                   mid_type="num", mid_value=3, mid_color="FDE68A",
                   end_type="num", end_value=5, end_color="86EFAC"),
)

sc["A32"] = "Highest weighted score (auto)"
sc["B32"] = f"=MAX(I16:I{sc_last})"
sc["B32"].number_format = "0.00"
sc["C32"] = f'=INDEX(A16:A{sc_last},MATCH(B32,I16:I{sc_last},0))'
sc["A32"].font = Font(name="Calibri", bold=True, color=NAVY)
sc["C32"].font = Font(name="Calibri", bold=True, size=14, color=TEAL)

sc["A34"] = "How to read this"
sc["A34"].font = Font(name="Calibri", bold=True, color=NAVY)
sc.merge_cells("A35:I37")
sc["A35"] = (
    "A city can 'win' for you without winning overall. If you hate snow, raise the winter weight and Buffalo/Cleveland/Minneapolis will drop. "
    "If you will not own a car, raise walkability and transit and NYC/Jersey City/Boston/Arlington will jump. "
    "Housing scores reward cheaper metros, not nicer kitchens — Boston scores poorly on housing because it is expensive, not because the housing is bad. "
    "Yellow cells are yours to overwrite after tours."
)
sc["A35"].alignment = wrap()
sc["A35"].font = Font(name="Calibri", size=11, color=SLATE)

for col, w in zip("ABCDEFGHI", [28, 14, 16, 16, 16, 14, 16, 16, 18]):
    sc.column_dimensions[col].width = w
sc.freeze_panes = "B16"
sc.sheet_view.showGridLines = False

# print settings
for sheet in wb.worksheets:
    sheet.page_setup.orientation = "landscape"
    sheet.sheet_properties.tabColor = NAVY
    sheet.oddFooter.left.text = "Walkable Midwest & East Coast cities — research snapshot, not advice"
    sheet.oddFooter.right.text = "Page &P of &N"

wb["How to use"].sheet_properties.tabColor = GOLD
cities_ws.sheet_properties.tabColor = NAVY
cmp_ws.sheet_properties.tabColor = TEAL
sub_ws.sheet_properties.tabColor = GOLD
tax_ws.sheet_properties.tabColor = "7F1D1D"
src_ws.sheet_properties.tabColor = MUTED
sc.sheet_properties.tabColor = GREEN

wb.save(OUT)
print(OUT)
print(f"cities={len(cities)} suburbs={len(suburbs)}")
