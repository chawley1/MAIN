"""Script to generate a pay calculator Excel template."""
import openpyxl
from openpyxl.styles import (
    Font, Fill, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_CURRENCY_USD_SIMPLE

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Pay Calculator"

# ── Styles ──────────────────────────────────────────────────────────────────
def side():
    return Side(style="thin", color="AAAAAA")

def border():
    s = side()
    return Border(left=s, right=s, top=s, bottom=s)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

header_font   = Font(bold=True, color="FFFFFF", size=11)
label_font    = Font(bold=True, size=10)
normal_font   = Font(size=10)
result_font   = Font(bold=True, size=10, color="1F4E79")
section_font  = Font(bold=True, size=11, color="FFFFFF")

header_fill  = fill("1F4E79")   # dark blue
section_fill = fill("2E75B6")   # mid blue
input_fill   = fill("EBF3FB")   # light blue  (editable cells)
result_fill  = fill("D6E4F0")   # slightly darker blue (calculated)
pre_fill     = fill("E2EFDA")   # light green  (pre-tax)
post_fill    = fill("FCE4D6")   # light orange (post-tax)

def fmt(ws, cell, num_fmt="$#,##0.00"):
    ws[cell].number_format = num_fmt

def header_cell(ws, cell, value):
    ws[cell] = value
    ws[cell].font    = header_font
    ws[cell].fill    = header_fill
    ws[cell].border  = border()
    ws[cell].alignment = Alignment(horizontal="center", vertical="center")

def section_cell(ws, cell, value):
    ws[cell] = value
    ws[cell].font    = section_font
    ws[cell].fill    = section_fill
    ws[cell].border  = border()
    ws[cell].alignment = Alignment(horizontal="left", vertical="center")

def label_cell(ws, cell, value):
    ws[cell] = value
    ws[cell].font    = label_font
    ws[cell].alignment = Alignment(horizontal="left", vertical="center")
    ws[cell].border  = border()

def input_cell(ws, cell, value="", num_fmt="$#,##0.00"):
    ws[cell] = value
    ws[cell].fill    = input_fill
    ws[cell].font    = normal_font
    ws[cell].border  = border()
    ws[cell].number_format = num_fmt
    ws[cell].alignment = Alignment(horizontal="right", vertical="center")

def result_cell(ws, cell, formula, num_fmt="$#,##0.00", bg=None):
    ws[cell] = formula
    ws[cell].font    = result_font
    ws[cell].fill    = bg or result_fill
    ws[cell].border  = border()
    ws[cell].number_format = num_fmt
    ws[cell].alignment = Alignment(horizontal="right", vertical="center")

def pct_cell(ws, cell, value="", is_input=True):
    ws[cell] = value
    ws[cell].fill    = input_fill if is_input else result_fill
    ws[cell].font    = normal_font if is_input else result_font
    ws[cell].border  = border()
    ws[cell].number_format = "0.00%"
    ws[cell].alignment = Alignment(horizontal="right", vertical="center")

# ── Column widths ────────────────────────────────────────────────────────────
ws.column_dimensions["A"].width = 32
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 6
ws.column_dimensions["E"].width = 32
ws.column_dimensions["F"].width = 18
ws.column_dimensions["G"].width = 18

# ── Title ────────────────────────────────────────────────────────────────────
ws.merge_cells("A1:G1")
ws["A1"] = "TAKE-HOME PAY CALCULATOR"
ws["A1"].font      = Font(bold=True, size=16, color="FFFFFF")
ws["A1"].fill      = header_fill
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

ws.merge_cells("A2:G2")
ws["A2"] = "Fill in the yellow/blue cells. All other cells are calculated automatically."
ws["A2"].font      = Font(italic=True, size=9, color="595959")
ws["A2"].alignment = Alignment(horizontal="center")

# ── LEFT COLUMN: Gross Income & Pre-Tax Deductions ──────────────────────────
r = 4
ws.merge_cells(f"A{r}:C{r}")
section_cell(ws, f"A{r}", "GROSS INCOME")
ws.row_dimensions[r].height = 20

r = 5
label_cell(ws, f"A{r}", "Pay Frequency")
ws[f"B{r}"] = "Biweekly"       # user changes this
ws[f"B{r}"].fill      = input_fill
ws[f"B{r}"].font      = normal_font
ws[f"B{r}"].border    = border()
ws[f"B{r}"].alignment = Alignment(horizontal="right")
ws.merge_cells(f"C{r}:C{r}")   # note cell
ws[f"C{r}"] = "(Weekly / Biweekly / Semimonthly / Monthly / Annual)"
ws[f"C{r}"].font      = Font(italic=True, size=8, color="595959")

r = 6
label_cell(ws, f"A{r}", "Annual Gross Salary")
input_cell(ws, f"B{r}", 75000)
ws[f"C{r}"] = "← enter your annual salary"
ws[f"C{r}"].font = Font(italic=True, size=8, color="595959")

r = 7
label_cell(ws, f"A{r}", "Pay Periods Per Year")
result_cell(ws, f"B{r}",
    '=IF(B5="Weekly",52,IF(B5="Biweekly",26,IF(B5="Semimonthly",24,IF(B5="Monthly",12,IF(B5="Annual",1,26)))))',
    num_fmt="0")

r = 8
label_cell(ws, f"A{r}", "Gross Pay Per Period")
result_cell(ws, f"B{r}", "=B6/B7")

# Blank spacer
ws.row_dimensions[9].height = 6

# ── Pre-Tax Deductions ───────────────────────────────────────────────────────
r = 10
ws.merge_cells(f"A{r}:C{r}")
section_cell(ws, f"A{r}", "PRE-TAX DEDUCTIONS  (reduce taxable income)")
ws[f"A{r}"].fill = fill("375623")
ws.row_dimensions[r].height = 20

PRE_TAX_ROWS = [
    ("401(k) / 403(b) Contribution", 0.06, "6% of gross — adjust as needed"),
    ("Health Insurance Premium",     200,  "per-period dollar amount"),
    ("HSA Contribution",               0,  ""),
    ("FSA Contribution",               0,  ""),
    ("Dental & Vision Premium",        0,  ""),
    ("Traditional IRA",                0,  ""),
    ("Other Pre-Tax Deduction 1",      0,  ""),
    ("Other Pre-Tax Deduction 2",      0,  ""),
]

pre_start = 11
for i, (name, default, note) in enumerate(PRE_TAX_ROWS):
    r = pre_start + i
    label_cell(ws, f"A{r}", name)
    ws[f"A{r}"].fill = fill("EAF4E3")

    if isinstance(default, float):          # percentage of gross
        ws[f"B{r}"] = default
        ws[f"B{r}"].fill   = input_fill
        ws[f"B{r}"].font   = normal_font
        ws[f"B{r}"].border = border()
        ws[f"B{r}"].number_format = "0.00%"
        ws[f"B{r}"].alignment = Alignment(horizontal="right")
        # computed dollar amount
        result_cell(ws, f"C{r}", f"=B{r}*B8", bg=fill("EAF4E3"))
    else:
        input_cell(ws, f"B{r}", default)    # dollar amount per period
        ws[f"C{r}"] = "="  + f"B{r}"       # mirror
        ws[f"C{r}"].number_format = "$#,##0.00"
        ws[f"C{r}"].font   = normal_font
        ws[f"C{r}"].fill   = fill("EAF4E3")
        ws[f"C{r}"].border = border()
        ws[f"C{r}"].alignment = Alignment(horizontal="right")

    if note:
        ws[f"C{r}"]  # already set — add note inline if space allows

pre_end = pre_start + len(PRE_TAX_ROWS) - 1

# Total Pre-Tax
r = pre_end + 1
ws.merge_cells(f"A{r}:B{r}")
ws[f"A{r}"] = "Total Pre-Tax Deductions"
ws[f"A{r}"].font   = Font(bold=True, size=10)
ws[f"A{r}"].fill   = fill("C6EFCE")
ws[f"A{r}"].border = border()
ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
result_cell(ws, f"C{r}", f"=SUM(C{pre_start}:C{pre_end})", bg=fill("C6EFCE"))
TOTAL_PRE_ROW = r

# Taxable Income row
r = TOTAL_PRE_ROW + 1
ws.merge_cells(f"A{r}:B{r}")
ws[f"A{r}"] = "Taxable Income Per Period"
ws[f"A{r}"].font   = Font(bold=True, size=10, color="1F4E79")
ws[f"A{r}"].fill   = result_fill
ws[f"A{r}"].border = border()
ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
result_cell(ws, f"C{r}", f"=B8-C{TOTAL_PRE_ROW}")
TAXABLE_ROW = r

# ── RIGHT COLUMN: Taxes ──────────────────────────────────────────────────────
r = 4
ws.merge_cells(f"E{r}:G{r}")
section_cell(ws, f"E{r}", "TAXES  (estimated)")
ws[f"E{r}"].fill = fill("7B2C2C")
ws.row_dimensions[r].height = 20

TAX_ROWS = [
    ("Federal Income Tax Rate",  0.22),
    ("State Income Tax Rate",    0.05),
    ("Local / City Tax Rate",    0.00),
    ("Social Security (6.2%)",   0.062),
    ("Medicare (1.45%)",         0.0145),
]

tax_start = 5
for i, (name, rate) in enumerate(TAX_ROWS):
    r = tax_start + i
    label_cell(ws, f"E{r}", name)
    ws[f"E{r}"].fill = fill("FDECEA")

    # Rate column
    ws[f"F{r}"] = rate
    ws[f"F{r}"].fill   = input_fill
    ws[f"F{r}"].font   = normal_font
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].number_format = "0.00%"
    ws[f"F{r}"].alignment = Alignment(horizontal="right")

    # Dollar amount — uses taxable income from left side
    result_cell(ws, f"G{r}", f"=F{r}*C{TAXABLE_ROW}", bg=fill("FDECEA"))

tax_end = tax_start + len(TAX_ROWS) - 1

# Total Taxes
r = tax_end + 1
ws.merge_cells(f"E{r}:F{r}")
ws[f"E{r}"] = "Total Taxes"
ws[f"E{r}"].font   = Font(bold=True, size=10)
ws[f"E{r}"].fill   = fill("F4CCCC")
ws[f"E{r}"].border = border()
ws[f"E{r}"].alignment = Alignment(horizontal="left", vertical="center")
result_cell(ws, f"G{r}", f"=SUM(G{tax_start}:G{tax_end})", bg=fill("F4CCCC"))
TOTAL_TAX_ROW = r

# ── Post-Tax Deductions (right column, continues below taxes) ────────────────
r = TOTAL_TAX_ROW + 2
ws.merge_cells(f"E{r}:G{r}")
section_cell(ws, f"E{r}", "POST-TAX DEDUCTIONS  (do NOT reduce taxable income)")
ws[f"E{r}"].fill = fill("974706")
POST_SEC_ROW = r
ws.row_dimensions[r].height = 20

POST_TAX_ROWS = [
    "Roth 401(k) Contribution",
    "Life Insurance",
    "Disability Insurance",
    "Garnishment / Child Support",
    "Union Dues",
    "Other Post-Tax Deduction 1",
    "Other Post-Tax Deduction 2",
]

post_start = POST_SEC_ROW + 1
for i, name in enumerate(POST_TAX_ROWS):
    r = post_start + i
    label_cell(ws, f"E{r}", name)
    ws[f"E{r}"].fill = fill("FDE9D9")
    ws.merge_cells(f"F{r}:F{r}")
    ws[f"F{r}"] = ""
    ws[f"F{r}"].fill   = fill("FDE9D9")
    ws[f"F{r}"].border = border()
    input_cell(ws, f"G{r}", 0)
    ws[f"G{r}"].fill = input_fill

post_end = post_start + len(POST_TAX_ROWS) - 1

# Total Post-Tax
r = post_end + 1
ws.merge_cells(f"E{r}:F{r}")
ws[f"E{r}"] = "Total Post-Tax Deductions"
ws[f"E{r}"].font   = Font(bold=True, size=10)
ws[f"E{r}"].fill   = fill("F9C9A0")
ws[f"E{r}"].border = border()
ws[f"E{r}"].alignment = Alignment(horizontal="left", vertical="center")
result_cell(ws, f"G{r}", f"=SUM(G{post_start}:G{post_end})", bg=fill("F9C9A0"))
TOTAL_POST_ROW = r

# ── Summary ──────────────────────────────────────────────────────────────────
# Find the max row used so far and add summary below
summary_r = max(TOTAL_PRE_ROW, TOTAL_POST_ROW) + 3

ws.merge_cells(f"A{summary_r}:G{summary_r}")
ws[f"A{summary_r}"] = "SUMMARY"
ws[f"A{summary_r}"].font      = Font(bold=True, size=13, color="FFFFFF")
ws[f"A{summary_r}"].fill      = header_fill
ws[f"A{summary_r}"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[summary_r].height = 24

SUMMARY_LABELS = [
    ("Gross Pay Per Period",          f"=B8"),
    ("Less: Pre-Tax Deductions",      f"=-C{TOTAL_PRE_ROW}"),
    ("Taxable Income Per Period",     f"=C{TAXABLE_ROW}"),
    ("Less: Total Taxes",             f"=-G{TOTAL_TAX_ROW}"),
    ("Less: Post-Tax Deductions",     f"=-G{TOTAL_POST_ROW}"),
]

TAKE_HOME_FORMULA_PARTS = [
    f"B8", f"-C{TOTAL_PRE_ROW}", f"-G{TOTAL_TAX_ROW}", f"-G{TOTAL_POST_ROW}"
]
TAKE_HOME_FORMULA = "=" + "+".join(TAKE_HOME_FORMULA_PARTS)

row_colors = ["D9E1F2", "D9E1F2", "BDD7EE", "D9E1F2", "D9E1F2"]

for i, (lbl, formula) in enumerate(SUMMARY_LABELS):
    r = summary_r + 1 + i
    ws.merge_cells(f"A{r}:E{r}")
    ws[f"A{r}"] = lbl
    ws[f"A{r}"].font      = Font(bold=True, size=10)
    ws[f"A{r}"].fill      = fill(row_colors[i])
    ws[f"A{r}"].border    = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(f"F{r}:G{r}")
    ws[f"F{r}"] = formula
    ws[f"F{r}"].number_format = "$#,##0.00"
    ws[f"F{r}"].font   = Font(bold=True, size=10, color="1F4E79")
    ws[f"F{r}"].fill   = fill(row_colors[i])
    ws[f"F{r}"].border = border()
    ws[f"F{r}"].alignment = Alignment(horizontal="right", vertical="center")

# ── TAKE HOME PAY ────────────────────────────────────────────────────────────
r = summary_r + 1 + len(SUMMARY_LABELS)
ws.merge_cells(f"A{r}:E{r}")
ws[f"A{r}"] = "NET TAKE-HOME PAY (per period)"
ws[f"A{r}"].font      = Font(bold=True, size=12, color="FFFFFF")
ws[f"A{r}"].fill      = fill("1F4E79")
ws[f"A{r}"].border    = border()
ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[r].height = 28
ws.merge_cells(f"F{r}:G{r}")
ws[f"F{r}"] = TAKE_HOME_FORMULA
ws[f"F{r}"].number_format = "$#,##0.00"
ws[f"F{r}"].font   = Font(bold=True, size=14, color="FFFFFF")
ws[f"F{r}"].fill   = fill("375623")
ws[f"F{r}"].border = border()
ws[f"F{r}"].alignment = Alignment(horizontal="right", vertical="center")
TAKE_HOME_ROW = r

# Annual take-home
r = TAKE_HOME_ROW + 1
ws.merge_cells(f"A{r}:E{r}")
ws[f"A{r}"] = "Annual Take-Home Pay"
ws[f"A{r}"].font      = Font(bold=True, size=10)
ws[f"A{r}"].fill      = result_fill
ws[f"A{r}"].border    = border()
ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
ws.merge_cells(f"F{r}:G{r}")
ws[f"F{r}"] = f"=F{TAKE_HOME_ROW}*B7"
ws[f"F{r}"].number_format = "$#,##0.00"
ws[f"F{r}"].font   = Font(bold=True, size=10, color="1F4E79")
ws[f"F{r}"].fill   = result_fill
ws[f"F{r}"].border = border()
ws[f"F{r}"].alignment = Alignment(horizontal="right", vertical="center")

# Effective tax rate
r += 1
ws.merge_cells(f"A{r}:E{r}")
ws[f"A{r}"] = "Effective Total Deduction Rate (taxes + all deductions)"
ws[f"A{r}"].font      = Font(bold=True, size=10)
ws[f"A{r}"].fill      = result_fill
ws[f"A{r}"].border    = border()
ws[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
ws.merge_cells(f"F{r}:G{r}")
ws[f"F{r}"] = f"=(B8-F{TAKE_HOME_ROW})/B8"
ws[f"F{r}"].number_format = "0.0%"
ws[f"F{r}"].font   = Font(bold=True, size=10, color="1F4E79")
ws[f"F{r}"].fill   = result_fill
ws[f"F{r}"].border = border()
ws[f"F{r}"].alignment = Alignment(horizontal="right", vertical="center")

# ── Legend ───────────────────────────────────────────────────────────────────
r += 2
ws[f"A{r}"] = "Legend:"
ws[f"A{r}"].font = Font(bold=True, size=9)
for col, clr, lbl in [
    ("B", "EBF3FB", "Enter your values here"),
    ("D", "EAF4E3", "Pre-tax deductions"),
    ("F", "FDECEA", "Tax rows"),
]:
    ws[f"{col}{r}"] = lbl
    ws[f"{col}{r}"].fill   = fill(clr)
    ws[f"{col}{r}"].font   = Font(size=9)
    ws[f"{col}{r}"].border = border()

wb.save("/home/user/MAIN/pay_calculator.xlsx")
print("Saved: pay_calculator.xlsx")
