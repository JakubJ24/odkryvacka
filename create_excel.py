"""Generates vyzva_kolo_beh.xlsx – fitness challenge tracker."""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule, DataBarRule
from datetime import date, timedelta

wb = openpyxl.Workbook()

# ---------- helpers ----------
def fill(color):
    return PatternFill("solid", fgColor=color)

def border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

C_NAVY   = "1F4E79"
C_BLUE   = "2E75B6"
C_ALT    = "F5F5F5"
C_GREEN_BG = "C6EFCE"; C_GREEN_FG = "276221"
C_YELLOW_BG = "FFEB9C"; C_YELLOW_FG = "9C6500"
C_RUN_BG = "EBF5E1"
C_BIKE_BG = "FEF0E6"

LOG_ROWS = 500   # max log entries


# ═══════════════════════════════════════
#  SHEET 1 – Záznamy (input)
# ═══════════════════════════════════════
ws = wb.active
ws.title = "Záznamy"

for col, w in zip("ABCDEF", [14, 14, 16, 10, 8, 35]):
    ws.column_dimensions[col].width = w

# Row 1 – title
ws.merge_cells("A1:F1")
c = ws["A1"]
c.value = "VÝZVA KOLO & BĚH  –  ZÁZNAM AKTIVIT"
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = fill(C_NAVY)
c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 32

# Row 2 – subtitle / rule reminder
ws.merge_cells("A2:F2")
c = ws["A2"]
c.value = "Pravidlo: 20 km běhu  NEBO  40 km kola za týden (lze kombinovat)  |  vzorec: Běh÷20 + Kolo÷40 ≥ 1"
c.font = Font(italic=True, size=10, color="FFFFFF")
c.fill = fill(C_BLUE)
c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[2].height = 20

# Row 3 – column headers
HEADERS_LOG = ["Datum", "Typ", "Vzdálenost (km)", "Týden #", "Rok", "Poznámka"]
for i, h in enumerate(HEADERS_LOG, 1):
    c = ws.cell(row=3, column=i, value=h)
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = fill(C_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border()
ws.row_dimensions[3].height = 20

# Rows 4 … 4+LOG_ROWS-1 – data + auto-formulas
for r in range(4, 4 + LOG_ROWS):
    ws.cell(row=r, column=1).number_format = "DD.MM.YYYY"

    ws.cell(row=r, column=3).number_format = "0.0"
    ws.cell(row=r, column=3).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")

    c4 = ws.cell(row=r, column=4)
    c4.value = f'=IF(A{r}="","",ISOWEEKNUM(A{r}))'
    c4.alignment = Alignment(horizontal="center")

    c5 = ws.cell(row=r, column=5)
    c5.value = f'=IF(A{r}="","",YEAR(A{r}))'
    c5.alignment = Alignment(horizontal="center")

    if r % 2 == 0:
        for col in range(1, 7):
            ws.cell(row=r, column=col).fill = fill(C_ALT)

# Sample row
sample_row = 4
ws.cell(row=sample_row, column=1).value = date(2026, 5, 10)
ws.cell(row=sample_row, column=2).value = "Běh"
ws.cell(row=sample_row, column=3).value = 8.5
ws.cell(row=sample_row, column=6).value = "Ukázkový záznam – smažte ho"

# Dropdown validation for Typ
dv = DataValidation(
    type="list", formula1='"Běh,Kolo"', allow_blank=True,
    showErrorMessage=True,
    error="Vyberte Běh nebo Kolo ze seznamu", errorTitle="Chyba",
    showInputMessage=True,
    prompt="Vyberte typ aktivity", promptTitle="Typ aktivity",
)
ws.add_data_validation(dv)
dv.sqref = f"B4:B{3 + LOG_ROWS}"

# Conditional row colours by type
ws.conditional_formatting.add(
    f"A4:F{3 + LOG_ROWS}",
    FormulaRule(formula=['$B4="Běh"'], fill=fill(C_RUN_BG)),
)
ws.conditional_formatting.add(
    f"A4:F{3 + LOG_ROWS}",
    FormulaRule(formula=['$B4="Kolo"'], fill=fill(C_BIKE_BG)),
)

ws.freeze_panes = "A4"


# ═══════════════════════════════════════
#  SHEET 2 – Týdenní přehled
# ═══════════════════════════════════════
ww = wb.create_sheet("Týdenní přehled")

for col, w in zip("ABCDEFGHI", [10, 8, 14, 14, 14, 14, 12, 16, 30]):
    ww.column_dimensions[col].width = w

# Row 1 – title
ww.merge_cells("A1:I1")
c = ww["A1"]
c.value = "TÝDENNÍ PŘEHLED VÝZVY"
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = fill(C_NAVY)
c.alignment = Alignment(horizontal="center", vertical="center")
ww.row_dimensions[1].height = 32

# Row 2 – formula explanation
ww.merge_cells("A2:I2")
c = ww["A2"]
c.value = "Splněno = (Běh km ÷ 20) + (Kolo km ÷ 40) ≥ 100 %   |   Řádek se zeleně vybarví po splnění"
c.font = Font(italic=True, size=10, color="FFFFFF")
c.fill = fill(C_BLUE)
c.alignment = Alignment(horizontal="center", vertical="center")
ww.row_dimensions[2].height = 20

# Row 3 – column headers
HEADERS_W = ["Týden", "Rok", "Od (Po)", "Do (Ne)", "Běh (km)", "Kolo (km)", "Plnění %", "Status", "Zbývá do splnění"]
for i, h in enumerate(HEADERS_W, 1):
    c = ww.cell(row=3, column=i, value=h)
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = fill(C_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border()
ww.row_dimensions[3].height = 20


def iso_week_monday(year, week):
    jan4 = date(year, 1, 4)
    return jan4 - timedelta(days=jan4.weekday()) + timedelta(weeks=week - 1)


def iso_weeks_in_year(year):
    return date(year, 12, 28).isocalendar()[1]


data_start = 4
row = data_start
for year in [2025, 2026]:
    for week in range(1, iso_weeks_in_year(year) + 1):
        monday = iso_week_monday(year, week)
        sunday = monday + timedelta(days=6)

        ww.cell(row=row, column=1, value=week).alignment = Alignment(horizontal="center")
        ww.cell(row=row, column=2, value=year).alignment = Alignment(horizontal="center")

        c = ww.cell(row=row, column=3, value=monday)
        c.number_format = "DD.MM.YYYY"; c.alignment = Alignment(horizontal="center")

        c = ww.cell(row=row, column=4, value=sunday)
        c.number_format = "DD.MM.YYYY"; c.alignment = Alignment(horizontal="center")

        # Running km (SUMPRODUCT across log sheet)
        run_f = (
            f'=IFERROR(SUMPRODUCT((Záznamy!$B$4:$B${3+LOG_ROWS}="Běh")'
            f'*(Záznamy!$D$4:$D${3+LOG_ROWS}=A{row})'
            f'*(Záznamy!$E$4:$E${3+LOG_ROWS}=B{row})'
            f'*Záznamy!$C$4:$C${3+LOG_ROWS}),0)'
        )
        c = ww.cell(row=row, column=5, value=run_f)
        c.number_format = "0.0"; c.alignment = Alignment(horizontal="center")

        # Cycling km
        bike_f = (
            f'=IFERROR(SUMPRODUCT((Záznamy!$B$4:$B${3+LOG_ROWS}="Kolo")'
            f'*(Záznamy!$D$4:$D${3+LOG_ROWS}=A{row})'
            f'*(Záznamy!$E$4:$E${3+LOG_ROWS}=B{row})'
            f'*Záznamy!$C$4:$C${3+LOG_ROWS}),0)'
        )
        c = ww.cell(row=row, column=6, value=bike_f)
        c.number_format = "0.0"; c.alignment = Alignment(horizontal="center")

        # Completion % = (run/20 + bike/40)*100
        c = ww.cell(row=row, column=7, value=f"=(E{row}/20+F{row}/40)*100")
        c.number_format = "0.0"; c.alignment = Alignment(horizontal="center")

        # Status label
        c = ww.cell(row=row, column=8,
                    value=f'=IF(G{row}>=100,"✓ Splněno",IF(G{row}>0,"⏳ Probíhá",""))')
        c.alignment = Alignment(horizontal="center")

        # What remains – how many km of run or bike to finish
        remain = (
            f'=IF(G{row}>=100,"Výzva splněna!",'
            f'IF(G{row}=0,"",'
            f'TEXT((1-G{row}/100)*20,"0.0")&" km běhu  nebo  "'
            f'&TEXT((1-G{row}/100)*40,"0.0")&" km kola"))'
        )
        ww.cell(row=row, column=9, value=remain).alignment = Alignment(horizontal="left")

        row += 1

last_w = row - 1

# Conditional formatting – full row green when done
ww.conditional_formatting.add(
    f"A{data_start}:I{last_w}",
    FormulaRule(formula=[f"$G{data_start}>=100"],
                fill=fill(C_GREEN_BG), font=Font(color=C_GREEN_FG)),
)
# Yellow when in progress
ww.conditional_formatting.add(
    f"A{data_start}:I{last_w}",
    FormulaRule(formula=[f"AND($G{data_start}>0,$G{data_start}<100)"],
                fill=fill(C_YELLOW_BG), font=Font(color=C_YELLOW_FG)),
)
# Data bar on % column
ww.conditional_formatting.add(
    f"G{data_start}:G{last_w}",
    DataBarRule(start_type="num", start_value=0,
                end_type="num", end_value=100, color="4472C4"),
)

ww.freeze_panes = "A4"


# ═══════════════════════════════════════
#  SHEET 3 – Statistiky
# ═══════════════════════════════════════
ws3 = wb.create_sheet("Statistiky")

for col, w in zip("ABCD", [36, 16, 16, 16]):
    ws3.column_dimensions[col].width = w

ws3.merge_cells("A1:D1")
c = ws3["A1"]
c.value = "CELKOVÉ STATISTIKY"
c.font = Font(bold=True, size=13, color="FFFFFF")
c.fill = fill(C_NAVY)
c.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 32

for i, h in enumerate(["Ukazatel", "2025", "2026", "Celkem"], 1):
    c = ws3.cell(row=2, column=i, value=h)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = fill(C_BLUE)
    c.alignment = Alignment(horizontal="center")
ws3.row_dimensions[2].height = 20

L = 3 + LOG_ROWS  # last log row ref

STATS = [
    ("Celkem uběhnuto (km)",
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2025)*(Záznamy!$B$4:$B${L}="Běh")*Záznamy!$C$4:$C${L})',
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2026)*(Záznamy!$B$4:$B${L}="Běh")*Záznamy!$C$4:$C${L})',
     "=B3+C3"),
    ("Celkem ujeté na kole (km)",
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2025)*(Záznamy!$B$4:$B${L}="Kolo")*Záznamy!$C$4:$C${L})',
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2026)*(Záznamy!$B$4:$B${L}="Kolo")*Záznamy!$C$4:$C${L})',
     "=B4+C4"),
    ("Počet aktivit",
     f'=COUNTIF(Záznamy!$E$4:$E${L},2025)',
     f'=COUNTIF(Záznamy!$E$4:$E${L},2026)',
     "=B5+C5"),
    ("z toho běhů",
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2025)*(Záznamy!$B$4:$B${L}="Běh"))',
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2026)*(Záznamy!$B$4:$B${L}="Běh"))',
     "=B6+C6"),
    ("z toho výjezdů na kole",
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2025)*(Záznamy!$B$4:$B${L}="Kolo"))',
     f'=SUMPRODUCT((Záznamy!$E$4:$E${L}=2026)*(Záznamy!$B$4:$B${L}="Kolo"))',
     "=B7+C7"),
    ("Splněných týdnů",
     f"=SUMPRODUCT(('Týdenní přehled'!$B$4:$B${last_w}=2025)*('Týdenní přehled'!$G$4:$G${last_w}>=100))",
     f"=SUMPRODUCT(('Týdenní přehled'!$B$4:$B${last_w}=2026)*('Týdenní přehled'!$G$4:$G${last_w}>=100))",
     "=B8+C8"),
    ("Nesplněných týdnů (jen s aktivitou)",
     f"=SUMPRODUCT(('Týdenní přehled'!$B$4:$B${last_w}=2025)*('Týdenní přehled'!$G$4:$G${last_w}>0)*('Týdenní přehled'!$G$4:$G${last_w}<100))",
     f"=SUMPRODUCT(('Týdenní přehled'!$B$4:$B${last_w}=2026)*('Týdenní přehled'!$G$4:$G${last_w}>0)*('Týdenní přehled'!$G$4:$G${last_w}<100))",
     "=B9+C9"),
    ("Průměrná vzdálenost / aktivita (km)",
     f'=IFERROR(SUMPRODUCT((Záznamy!$E$4:$E${L}=2025)*Záznamy!$C$4:$C${L})/COUNTIF(Záznamy!$E$4:$E${L},2025),0)',
     f'=IFERROR(SUMPRODUCT((Záznamy!$E$4:$E${L}=2026)*Záznamy!$C$4:$C${L})/COUNTIF(Záznamy!$E$4:$E${L},2026),0)',
     '=IFERROR((B3+B4+C3+C4)/(B5+C5),0)'),
]

for r, (label, f25, f26, ftot) in enumerate(STATS, 3):
    ws3.cell(row=r, column=1, value=label).font = Font(bold=True)
    for col, val in enumerate([f25, f26, ftot], 2):
        c = ws3.cell(row=r, column=col, value=val)
        c.number_format = "0.0"
        c.alignment = Alignment(horizontal="center")
    if r % 2 == 0:
        for col in range(1, 5):
            ws3.cell(row=r, column=col).fill = fill(C_ALT)

# ───── save ─────
OUTPUT = "/home/user/odkryvacka/vyzva_kolo_beh.xlsx"
wb.save(OUTPUT)
print(f"Saved → {OUTPUT}")
