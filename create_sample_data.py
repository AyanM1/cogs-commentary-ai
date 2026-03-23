"""
Creates a realistic sample COGS variance Excel workbook for demo purposes.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

BLUE   = "FF0070C0"
GREEN  = "FF00B050"
RED    = "FFFF0000"
GREY   = "FFF2F2F2"
DARK   = "FF1F3864"
WHITE  = "FFFFFFFF"
AMBER  = "FFFFC000"

def border(style="thin"):
    s = Side(style=style, color="FFD9D9D9")
    return Border(left=s, right=s, top=s, bottom=s)

def create_sample():
    wb = Workbook()
    ws = wb.active
    ws.title = "COGS Variance"

    # ── Title ──────────────────────────────────────────────────────────────────
    ws.merge_cells("A1:H1")
    ws["A1"] = "COGS Variance Analysis — Q1 FY2025  (₹ Lakhs)"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color=WHITE)
    ws["A1"].fill = PatternFill("solid", start_color=DARK)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # ── Sub-header ─────────────────────────────────────────────────────────────
    headers = ["Cost Category", "Budget (₹L)", "Actual (₹L)",
               "Variance (₹L)", "Var %", "Prior Q (₹L)", "YoY Var (₹L)", "YoY Var %"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = Font(name="Arial", bold=True, size=10, color=WHITE)
        cell.fill = PatternFill("solid", start_color=BLUE)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = border()
    ws.row_dimensions[2].height = 28

    # ── Data rows ──────────────────────────────────────────────────────────────
    rows = [
        ("Raw Materials",         480.00, 512.40,  None, None, 465.20, None, None),
        ("Direct Labour",         120.00, 115.60,  None, None, 118.40, None, None),
        ("Manufacturing Overhead", 95.00,  108.75, None, None,  92.10, None, None),
        ("Packaging & Logistics",  60.00,   72.30, None, None,  58.80, None, None),
        ("Quality Control",        25.00,   23.50, None, None,  24.60, None, None),
        ("Depreciation",           30.00,   30.00, None, None,  30.00, None, None),
        ("Other COGS",             18.00,   21.80, None, None,  16.90, None, None),
    ]

    num_fmt_inr = '#,##0.00'
    pct_fmt     = '0.0%'
    col_widths  = [26, 14, 14, 14, 10, 14, 14, 10]

    data_start = 3
    for r_idx, row in enumerate(rows, data_start):
        cat, budget, actual, _, _, prior, _, _ = row
        ws.cell(r_idx, 1, cat).font   = Font(name="Arial", size=10)
        ws.cell(r_idx, 2, budget).number_format = num_fmt_inr
        ws.cell(r_idx, 3, actual).number_format = num_fmt_inr
        ws.cell(r_idx, 2).font = Font(name="Arial", size=10, color="000000")
        ws.cell(r_idx, 3).font = Font(name="Arial", size=10, color="000000")

        # Variance = Actual - Budget  (formula)
        ws.cell(r_idx, 4, f"=C{r_idx}-B{r_idx}").number_format = num_fmt_inr
        ws.cell(r_idx, 5, f"=IF(B{r_idx}=0,\"\",D{r_idx}/B{r_idx})").number_format = pct_fmt

        ws.cell(r_idx, 6, prior).number_format = num_fmt_inr
        ws.cell(r_idx, 6).font = Font(name="Arial", size=10, color="000000")

        # YoY variance
        ws.cell(r_idx, 7, f"=C{r_idx}-F{r_idx}").number_format = num_fmt_inr
        ws.cell(r_idx, 8, f"=IF(F{r_idx}=0,\"\",G{r_idx}/F{r_idx})").number_format = pct_fmt

        fill = PatternFill("solid", start_color="FFFFFFFF") if r_idx % 2 == 0 else PatternFill("solid", start_color=GREY)
        for col in range(1, 9):
            c = ws.cell(r_idx, col)
            c.fill  = fill
            c.border = border()
            if col in (1,):
                c.alignment = Alignment(horizontal="left", indent=1)
            else:
                c.alignment = Alignment(horizontal="right")

    # ── Totals row ─────────────────────────────────────────────────────────────
    t = data_start + len(rows)
    ws.cell(t, 1, "TOTAL COGS").font = Font(name="Arial", bold=True, size=10)
    for col, formula in [
        (2, f"=SUM(B{data_start}:B{t-1})"),
        (3, f"=SUM(C{data_start}:C{t-1})"),
        (4, f"=C{t}-B{t}"),
        (5, f"=IF(B{t}=0,\"\",D{t}/B{t})"),
        (6, f"=SUM(F{data_start}:F{t-1})"),
        (7, f"=C{t}-F{t}"),
        (8, f"=IF(F{t}=0,\"\",G{t}/F{t})"),
    ]:
        c = ws.cell(t, col, formula)
        c.font         = Font(name="Arial", bold=True, size=10, color=WHITE)
        c.fill         = PatternFill("solid", start_color=DARK)
        c.border       = border()
        c.number_format = pct_fmt if col in (5, 8) else num_fmt_inr
        c.alignment    = Alignment(horizontal="right")
    ws.cell(t, 1).fill      = PatternFill("solid", start_color=DARK)
    ws.cell(t, 1).font      = Font(name="Arial", bold=True, size=10, color=WHITE)
    ws.cell(t, 1).alignment = Alignment(horizontal="left", indent=1)
    ws.cell(t, 1).border    = border()

    # ── Column widths ──────────────────────────────────────────────────────────
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Freeze panes ───────────────────────────────────────────────────────────
    ws.freeze_panes = "A3"

    path = "/home/claude/cogs-commentary-ai/sample_data/COGS_Variance_Q1FY25.xlsx"
    wb.save(path)
    print(f"Saved: {path}")

if __name__ == "__main__":
    create_sample()
