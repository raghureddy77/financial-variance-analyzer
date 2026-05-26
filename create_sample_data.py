"""Run once to generate sample_data/budget_vs_actuals.xlsx"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Budget vs Actuals"

# ── headers ──────────────────────────────────────────────────────────────────
headers = ["Category", "Sub-Category", "Budget ($)", "Actuals ($)", "Variance ($)", "Variance (%)"]
header_fill = PatternFill("solid", start_color="1E2761")
header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
for col, h in enumerate(headers, 1):
    cell = ws.cell(1, col, h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center")

# ── data ─────────────────────────────────────────────────────────────────────
rows = [
    ("Revenue", "Product Sales",      850000, 920000),
    ("Revenue", "Service Revenue",    200000, 185000),
    ("Revenue", "Subscription",       150000, 162000),
    ("Revenue", "Other Income",        50000,  43000),
    ("COGS",    "Raw Materials",      280000, 310000),
    ("COGS",    "Manufacturing",      120000, 115000),
    ("COGS",    "Logistics",           80000,  92000),
    ("OpEx",    "Salaries",           350000, 365000),
    ("OpEx",    "Marketing",          100000,  88000),
    ("OpEx",    "R&D",                 90000,  97000),
    ("OpEx",    "Admin & Overhead",    60000,  63000),
    ("OpEx",    "Software & Tools",    30000,  28000),
    ("CapEx",   "Equipment",           75000,  70000),
    ("CapEx",   "Infrastructure",      50000,  68000),
]

thin = Side(style="thin", color="CCCCCC")
border = Border(bottom=Border(bottom=thin).bottom)

cat_fills = {
    "Revenue": "E8F5E9",
    "COGS":    "FFF3E0",
    "OpEx":    "E3F2FD",
    "CapEx":   "F3E5F5",
}

for r, (cat, sub, budget, actual) in enumerate(rows, 2):
    variance      = actual - budget
    variance_pct  = variance / budget if budget else 0

    ws.cell(r, 1, cat)
    ws.cell(r, 2, sub)
    ws.cell(r, 3, budget)
    ws.cell(r, 4, actual)
    ws.cell(r, 5, variance)
    ws.cell(r, 6, variance_pct)

    fill = PatternFill("solid", start_color=cat_fills.get(cat, "FFFFFF"))
    for col in range(1, 7):
        cell = ws.cell(r, col)
        cell.fill = fill
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(horizontal="center" if col > 2 else "left")

    # currency / percent format
    ws.cell(r, 3).number_format = '#,##0'
    ws.cell(r, 4).number_format = '#,##0'
    ws.cell(r, 5).number_format = '#,##0;(#,##0);-'
    ws.cell(r, 6).number_format = '0.0%;(0.0%);-'

# column widths
widths = [14, 22, 14, 14, 14, 14]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = "A2"

wb.save("sample_data/budget_vs_actuals.xlsx")
print("✅  sample_data/budget_vs_actuals.xlsx created")
