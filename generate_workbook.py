"""
generate_workbook.py
====================
Generates SicknessTracker.xlsx — a professional sickness & absence tracker
for a retail company with stores 215, 358, 1045 and 1685.

Sheets
------
  Master Overview  — live cross-store summary, Top 30 table, auto weekly log
  Store 215        — absence register
  Store 358        — absence register
  Store 1045       — absence register
  Store 1685       — absence register

Requirements: openpyxl>=3.1.2  (pip install -r requirements.txt)
Usage:        python generate_workbook.py
Output:       SicknessTracker.xlsx

Notes
-----
* The weekly absence tables use FILTER / VSTACK / HSTACK / CHOOSECOLS which
  require Microsoft 365 (Excel 2021+).  A note is displayed in-sheet.
* Sheet protection locks formula columns F, M, N on every store tab.
  No password is set so SharePoint admins can remove it if needed.
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, Protection,
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
STORES     = [215, 358, 1045, 1685]
DATA_START = 3       # first data row on store tabs
DATA_END   = 1002    # last  data row on store tabs  (1 000 rows)
DS         = DATA_START
DE         = DATA_END

# ---------------------------------------------------------------------------
# Colour palette
# ---------------------------------------------------------------------------
C_NAVY_DARK  = "1F3864"
C_NAVY_MID   = "2E4A7A"
C_WHITE      = "FFFFFF"
C_GREY_ROW   = "F2F2F2"
C_BLUE_ROW   = "EEF2F8"   # alternate overview row tint

C_GREEN      = "92D050"   # No Trigger
C_AMBER      = "FFC000"   # Informal Meeting       (3–4 occasions)
C_ORANGE     = "FF6600"   # First Formal Meeting   (5–6)
C_DARKRED    = "C00000"   # Second Formal Meeting  (7–8)
C_RED        = "FF0000"   # Further Formal Meeting (9+)

C_TXT_GREEN  = "375623"
C_TXT_AMBER  = "7F6000"
C_TXT_LIGHT  = "FFFFFF"

# ---------------------------------------------------------------------------
# Store tab columns  (A = col 1 … O = col 15)
# ---------------------------------------------------------------------------
STORE_HEADERS = [
    "Employee ID",            # A  1
    "Full Name",              # B  2
    "Employment\nStart Date", # C  3
    "Absence\nStart Date",    # D  4
    "Absence\nEnd Date",      # E  5
    "Total Days\nAbsent",     # F  6  ← formula
    "Reason for Absence",     # G  7
    "Reported\nCorrectly?",   # H  8
    "If No — How\nReported?", # I  9
    "Fit Note\nRequired?",    # J  10
    "Fit Note Details",       # K  11
    "RTW Conversation\nDone?",# L  12
    "Rolling 12-Month\nOccasions", # M  13  ← formula
    "Trigger Status",         # N  14  ← formula
    "Current Discipline\nStage",   # O  15
]

STORE_COL_WIDTHS = [
    14,  # A  Employee ID
    26,  # B  Full Name
    14,  # C  Employment Start
    14,  # D  Absence Start
    14,  # E  Absence End
    10,  # F  Total Days
    24,  # G  Reason
    12,  # H  Reported
    22,  # I  How Reported
    12,  # J  Fit Note
    24,  # K  Fit Note Details
    14,  # L  RTW Done
    12,  # M  Occasions
    24,  # N  Trigger Status
    26,  # O  Discipline Stage
]

NUM_COLS     = len(STORE_HEADERS)           # 15
FORMULA_COLS = {6, 13, 14}                  # F, M, N  (1-indexed)
INPUT_COLS   = set(range(1, NUM_COLS + 1)) - FORMULA_COLS

# ---------------------------------------------------------------------------
# Dropdown option strings  (must stay ≤255 chars for inline Excel lists)
# ---------------------------------------------------------------------------
REASONS_LIST = (
    "Cold / Flu,"
    "Back Pain / Musculoskeletal,"
    "Mental Health / Stress / Anxiety,"
    "Gastrointestinal,"
    "Headache / Migraine,"
    "COVID-19 / Respiratory,"
    "Hospital / Surgery,"
    "Dental,"
    "Injury (Non-Work),"
    "Pregnancy Related,"
    "Other"
)   # 192 chars — safely under the 255-char Excel DV limit

REPORTED_DV    = '"Yes,No"'
FIT_NOTE_DV    = '"Yes,No,N/A"'
RTW_DV         = '"Yes,No,Pending"'
DISCIPLINE_DV  = (
    '"No Action,'
    'Informal Meeting Held,'
    'First Written Warning Issued,'
    'Final Written Warning Issued,'
    'Dismissal Proceedings"'
)

# ---------------------------------------------------------------------------
# Low-level style helpers
# ---------------------------------------------------------------------------
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color,
                       fill_type="solid")

def _font(hex_color: str = C_NAVY_DARK, bold: bool = False,
          size: int = 10, italic: bool = False) -> Font:
    return Font(color=hex_color, bold=bold, size=size,
                italic=italic, name="Calibri")

def _align(h: str = "left", v: str = "center",
           wrap: bool = False, indent: int = 0) -> Alignment:
    return Alignment(horizontal=h, vertical=v,
                     wrap_text=wrap, indent=indent)

def _thin_border(hex_color: str = "D9D9D9") -> Border:
    s = Side(style="thin", color=hex_color)
    return Border(left=s, right=s, top=s, bottom=s)

def _bottom_border(hex_color: str = "D9D9D9") -> Border:
    return Border(bottom=Side(style="thin", color=hex_color))

# ---------------------------------------------------------------------------
# Shared section-level helpers
# ---------------------------------------------------------------------------
def _title_bar(ws, row: int, num_cols: int, text: str,
               fill_hex: str = C_NAVY_DARK, fsize: int = 14) -> None:
    last = get_column_letter(num_cols)
    ws.merge_cells(f"A{row}:{last}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.fill      = _fill(fill_hex)
    c.font      = _font(C_WHITE, bold=True, size=fsize)
    c.alignment = _align("center", "center")


def _section_header(ws, row: int, num_cols: int, text: str) -> None:
    last = get_column_letter(num_cols)
    ws.merge_cells(f"A{row}:{last}{row}")
    c = ws[f"A{row}"]
    c.value     = text
    c.fill      = _fill(C_NAVY_DARK)
    c.font      = _font(C_WHITE, bold=True, size=10)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[row].height = 26


def _header_cell(ws, row: int, col: int, text: str) -> None:
    c = ws.cell(row=row, column=col)
    c.value     = text
    c.fill      = _fill(C_NAVY_MID)
    c.font      = _font(C_WHITE, bold=True, size=9)
    c.alignment = _align("center", "center", wrap=True)
    c.border    = _thin_border()


# ===========================================================================
#  STORE TAB
# ===========================================================================
def create_store_sheet(wb: openpyxl.Workbook, store_id: int) -> None:
    ws = wb.create_sheet(f"Store {store_id}")
    ws.sheet_view.showGridLines = False

    _store_title_row(ws, store_id)
    _store_header_row(ws)
    _store_data_area(ws)
    _store_formulas(ws)
    _store_dropdowns(ws)
    _store_conditional_formatting(ws)
    _store_column_widths(ws)
    _store_protection(ws)

    # Freeze rows 1–2 and column A
    ws.freeze_panes = "B3"


def _store_title_row(ws, store_id: int) -> None:
    _title_bar(ws, 1, NUM_COLS,
               f"STORE {store_id}  —  SICKNESS & ABSENCE REGISTER",
               C_NAVY_DARK, 14)
    ws.row_dimensions[1].height = 34


def _store_header_row(ws) -> None:
    for col_idx, header in enumerate(STORE_HEADERS, start=1):
        _header_cell(ws, 2, col_idx, header)
    ws.row_dimensions[2].height = 40


def _store_data_area(ws) -> None:
    grey  = _fill(C_GREY_ROW)
    white = _fill(C_WHITE)
    for row in range(DS, DE + 1):
        bg = grey if row % 2 == 1 else white
        ws.row_dimensions[row].height = 18
        for col in range(1, NUM_COLS + 1):
            c = ws.cell(row=row, column=col)
            c.fill      = bg
            c.font      = _font(C_NAVY_DARK, size=10)
            c.alignment = _align("left", "center")
            c.border    = _bottom_border()


def _store_formulas(ws) -> None:
    for r in range(DS, DE + 1):
        # F — Total Days Absent (calendar days, inclusive)
        ws[f"F{r}"].value = (
            f'=IF(AND(D{r}<>"",E{r}<>""),E{r}-D{r}+1,"")'
        )
        ws[f"F{r}"].alignment = _align("center", "center")
        ws[f"F{r}"].number_format = "0"

        # M — Rolling 12-month occasions (by Employee ID, not name)
        ws[f"M{r}"].value = (
            f'=IF(A{r}="","",COUNTIFS($A${DS}:$A${DE},A{r},'
            f'$D${DS}:$D${DE},">="&(TODAY()-365),'
            f'$D${DS}:$D${DE},"<="&TODAY()))'
        )
        ws[f"M{r}"].alignment = _align("center", "center")

        # N — Trigger Status
        ws[f"N{r}"].value = (
            f'=IF(M{r}="","",IF(M{r}>=9,"Further Formal Meeting",'
            f'IF(M{r}>=7,"Second Formal Meeting",'
            f'IF(M{r}>=5,"First Formal Meeting",'
            f'IF(M{r}>=3,"Informal Meeting","No Trigger")))))'
        )
        ws[f"N{r}"].alignment = _align("center", "center")

        # Date format for C, D, E
        for col_letter in ("C", "D", "E"):
            ws[f"{col_letter}{r}"].number_format = "DD/MM/YYYY"


def _store_dropdowns(ws) -> None:
    def _dv(formula1: str, sqref: str) -> None:
        dv = DataValidation(type="list", formula1=formula1,
                            allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(dv)
        dv.add(sqref)

    _dv(f'"{REASONS_LIST}"', f"G{DS}:G{DE}")
    _dv(REPORTED_DV,          f"H{DS}:H{DE}")
    _dv(FIT_NOTE_DV,          f"J{DS}:J{DE}")
    _dv(RTW_DV,               f"L{DS}:L{DE}")
    _dv(DISCIPLINE_DV,        f"O{DS}:O{DE}")


def _store_conditional_formatting(ws) -> None:
    cf_range = f"N{DS}:N{DE}"

    # Rules listed in ASCENDING priority order — add highest-priority last
    # so it lands at the top of Excel's CF rule list.
    trigger_rules = [
        # (text,                    fill_hex,   font_hex,    bold)
        ("No Trigger",              C_GREEN,    C_TXT_GREEN, True),
        ("Informal Meeting",        C_AMBER,    C_TXT_AMBER, True),
        ("First Formal Meeting",    C_ORANGE,   C_TXT_LIGHT, True),
        ("Second Formal Meeting",   C_DARKRED,  C_TXT_LIGHT, True),
        ("Further Formal Meeting",  C_RED,      C_TXT_LIGHT, True),
    ]

    for text, fill_hex, font_hex, bold in trigger_rules:
        dxf  = DifferentialStyle(
            fill=_fill(fill_hex),
            font=Font(color=font_hex, bold=bold, name="Calibri"),
        )
        rule         = Rule(type="containsText", operator="containsText",
                            text=text, dxf=dxf)
        rule.formula = [f'NOT(ISERROR(SEARCH("{text}",N{DS})))']
        ws.conditional_formatting.add(cf_range, rule)


def _store_column_widths(ws) -> None:
    for idx, w in enumerate(STORE_COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w


def _store_protection(ws) -> None:
    # Step 1 — unlock every cell in the usable area
    for row in range(1, DE + 1):
        for col in range(1, NUM_COLS + 1):
            ws.cell(row=row, column=col).protection = Protection(locked=False)

    # Step 2 — re-lock header rows so they can't be edited
    for row in (1, 2):
        for col in range(1, NUM_COLS + 1):
            ws.cell(row=row, column=col).protection = Protection(locked=True)

    # Step 3 — lock formula columns in data rows
    for row in range(DS, DE + 1):
        for col in FORMULA_COLS:
            ws.cell(row=row, column=col).protection = Protection(locked=True)

    # Step 4 — enable sheet protection (no password)
    ws.protection.sheet             = True
    ws.protection.selectLockedCells = False   # False = selection IS allowed
    ws.protection.selectUnlockedCells = False
    ws.protection.sort              = False   # sorting allowed
    ws.protection.autoFilter        = False   # filtering allowed
    ws.protection.insertRows        = False   # inserting rows allowed


# ===========================================================================
#  MASTER OVERVIEW
# ===========================================================================
def create_overview_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Master Overview")
    ws.sheet_view.showGridLines = False

    row = 1
    row = _ov_title(ws, row)
    row = _ov_store_summary(ws, row)
    row = _ov_top30(ws, row)
    row = _ov_weekly_sections(ws, row)

    _ov_column_widths(ws)
    ws.freeze_panes = "A3"   # freeze the title/subtitle rows

    # Move to first tab position
    wb.move_sheet("Master Overview", offset=-(len(wb.sheetnames) - 1))


# ------------------------------------------------------------------
def _ov_title(ws, row: int) -> int:
    _title_bar(ws, row, 12,
               "SICKNESS & ABSENCE TRACKER  —  MASTER OVERVIEW",
               C_NAVY_DARK, 14)
    ws.row_dimensions[row].height = 38
    row += 1

    ws.merge_cells(f"A{row}:L{row}")
    c = ws[f"A{row}"]
    c.value     = (
        "Live read-only overview — updates automatically when any store tab is edited.  "
        "All data entry is performed on the individual store tabs."
    )
    c.fill      = _fill(C_NAVY_MID)
    c.font      = _font(C_WHITE, italic=True, size=9)
    c.alignment = _align("center", "center")
    ws.row_dimensions[row].height = 20
    row += 1

    ws.row_dimensions[row].height = 8   # spacer
    row += 1
    return row


# ------------------------------------------------------------------
def _ov_store_summary(ws, row: int) -> int:
    _section_header(ws, row, 10, "STORE SUMMARY")
    row += 1

    summary_headers = [
        "Store",
        "Total\nRecords",
        "Active Trigger\nEmployees",
        "Informal\nStage",
        "1st Written\nWarning",
        "Final\nWarning",
        "Dismissal\nProceedings",
        "Absences\nThis Week",
        "Avg Days /\nAbsence",
        "Store Status",
    ]
    for col_idx, h in enumerate(summary_headers, start=1):
        _header_cell(ws, row, col_idx, h)
    ws.row_dimensions[row].height = 38
    row += 1

    status_rows = []
    for i, store_id in enumerate(STORES):
        sn  = f"Store {store_id}"
        bg  = _fill(C_BLUE_ROW) if i % 2 == 0 else _fill(C_WHITE)
        col = 1

        def _cell(value, *, fmt=None, bold=False, align_h="center"):
            nonlocal col
            c = ws.cell(row=row, column=col)
            c.value     = value
            c.fill      = bg
            c.font      = _font(C_NAVY_DARK, bold=bold, size=10)
            c.alignment = _align(align_h, "center")
            c.border    = _thin_border()
            if fmt:
                c.number_format = fmt
            col += 1
            return c

        # A — Store name
        _cell(sn, bold=True)

        # B — Total records
        _cell(f"=COUNTA('{sn}'!$A${DS}:$A${DE})")

        # C — Active trigger employees (unique employees with occasions ≥ 3)
        _cell(
            f"=SUMPRODUCT(IF('{sn}'!$A${DS}:$A${DE}<>\"\","
            f"IF(COUNTIFS('{sn}'!$A${DS}:$A${DE},'{sn}'!$A${DS}:$A${DE},"
            f"'{sn}'!$M${DS}:$M${DE},\">=\"&3)>0,"
            f"1/COUNTIFS('{sn}'!$A${DS}:$A${DE},'{sn}'!$A${DS}:$A${DE},"
            f"'{sn}'!$M${DS}:$M${DE},\">=\"&3),0),0))"
        )

        # D — Informal Meeting Held
        _cell(f'=COUNTIF(\'{sn}\'!$O${DS}:$O${DE},"Informal Meeting Held")')

        # E — First Written Warning
        _cell(f'=COUNTIF(\'{sn}\'!$O${DS}:$O${DE},"First Written Warning Issued")')

        # F — Final Written Warning
        _cell(f'=COUNTIF(\'{sn}\'!$O${DS}:$O${DE},"Final Written Warning Issued")')

        # G — Dismissal Proceedings
        _cell(f'=COUNTIF(\'{sn}\'!$O${DS}:$O${DE},"Dismissal Proceedings")')

        # H — Absences started this week (Mon–Sun rolling)
        _cell(
            f"=COUNTIFS('{sn}'!$D${DS}:$D${DE},"
            f"\">=\"&(TODAY()-WEEKDAY(TODAY(),2)+1),"
            f"'{sn}'!$D${DS}:$D${DE},"
            f"\"<=\"&(TODAY()-WEEKDAY(TODAY(),2)+7))"
        )

        # I — Average days per absence (excludes blanks/zeros)
        _cell(
            f'=IFERROR(AVERAGEIF(\'{sn}\'!$F${DS}:$F${DE},">0"),"N/A")',
            fmt="0.0"
        )

        # J — Store Status
        status_col_letter = get_column_letter(col)
        _cell(
            f"=IF(COUNTIFS('{sn}'!$A${DS}:$A${DE},\"<>\","
            f"'{sn}'!$O${DS}:$O${DE},\"\")>0,"
            f"\"Action Required\",\"Up to Date\")",
            bold=True
        )

        status_rows.append(row)
        ws.row_dimensions[row].height = 22
        row += 1

    # Conditional formatting for Store Status column (col J = 10)
    for sr in status_rows:
        cf_range = f"J{sr}:J{sr}"
        for text, fill_hex, font_hex in [
            ("Action Required", C_RED,   C_TXT_LIGHT),
            ("Up to Date",      C_GREEN, C_TXT_GREEN),
        ]:
            dxf  = DifferentialStyle(
                fill=_fill(fill_hex),
                font=Font(color=font_hex, bold=True, name="Calibri"),
            )
            rule         = Rule(type="containsText", operator="containsText",
                                text=text, dxf=dxf)
            rule.formula = [f'NOT(ISERROR(SEARCH("{text}",J{sr})))']
            ws.conditional_formatting.add(cf_range, rule)

    row += 1   # spacer
    return row


# ------------------------------------------------------------------
def _ov_top30(ws, row: int) -> int:
    _section_header(ws, row, 7,
        "TOP 30 — HIGHEST ABSENCE OCCASIONS   |   Updated manually by HR each week")
    row += 1

    # Last-updated row
    ws.cell(row=row, column=1).value = "Last updated by HR:"
    ws.cell(row=row, column=1).font  = _font(C_NAVY_DARK, italic=True, size=9)
    ws.cell(row=row, column=2).number_format = "DD/MM/YYYY"
    ws.cell(row=row, column=2).font          = _font(C_NAVY_DARK, bold=True)
    ws.cell(row=row, column=2).border        = _bottom_border(C_NAVY_DARK)
    ws.row_dimensions[row].height = 18
    row += 1

    top30_hdrs = ["Rank", "Employee ID", "Full Name", "Store",
                  "12-Month Occasions", "Discipline Stage", "Notes"]
    for col_idx, h in enumerate(top30_hdrs, start=1):
        _header_cell(ws, row, col_idx, h)
    ws.row_dimensions[row].height = 26
    row += 1

    for rank in range(1, 31):
        bg = _fill(C_GREY_ROW) if rank % 2 == 1 else _fill(C_WHITE)
        ws.cell(row=row, column=1).value     = rank
        ws.cell(row=row, column=1).alignment = _align("center", "center")
        ws.cell(row=row, column=1).font      = _font(C_NAVY_DARK)
        for col_idx in range(1, 8):
            c = ws.cell(row=row, column=col_idx)
            c.fill   = bg
            c.border = _bottom_border()
            if col_idx == 1:
                c.font      = _font(C_NAVY_DARK, bold=True)
                c.alignment = _align("center", "center")
            else:
                c.font      = _font(C_NAVY_DARK)
                c.alignment = _align(
                    "center" if col_idx in (4, 5, 6) else "left", "center"
                )
        ws.row_dimensions[row].height = 18
        row += 1

    row += 1   # spacer
    return row


# ------------------------------------------------------------------
def _ov_weekly_sections(ws, row: int) -> int:
    # -- Date helper row ---------------------------------------------------
    ws.cell(row=row, column=1).value = "DATE HELPERS (auto-calculated — do not edit):"
    ws.cell(row=row, column=1).font  = _font("888888", italic=True, size=8)
    ws.cell(row=row, column=1).fill  = _fill("F7F7F7")

    helpers = [
        ("This Week Mon", "=TODAY()-WEEKDAY(TODAY(),2)+1"),
        ("This Week Sun", "=TODAY()-WEEKDAY(TODAY(),2)+7"),
        ("Last Week Mon", "=TODAY()-WEEKDAY(TODAY(),2)-6"),
        ("Last Week Sun", "=TODAY()-WEEKDAY(TODAY(),2)"),
    ]
    base_col = 2
    for label, formula in helpers:
        lc = ws.cell(row=row, column=base_col)
        lc.value = f"{label}:"
        lc.font  = _font("888888", italic=True, size=8)
        lc.fill  = _fill("F7F7F7")
        fc = ws.cell(row=row, column=base_col + 1)
        fc.value         = formula
        fc.number_format = "DD/MM/YYYY"
        fc.font          = _font(C_NAVY_DARK, bold=True, size=8)
        fc.fill          = _fill("F7F7F7")
        base_col += 2

    # Cell addresses for formula references
    tw_start = f"C{row}"   # This Week Mon
    tw_end   = f"E{row}"   # This Week Sun
    lw_start = f"G{row}"   # Last Week Mon
    lw_end   = f"I{row}"   # Last Week Sun

    ws.row_dimensions[row].height = 16
    row += 1

    # -- This week ---------------------------------------------------------
    row = _ov_weekly_table(
        ws, row,
        title="THIS WEEK'S ABSENCES",
        start_ref=tw_start,
        end_ref=tw_end,
    )

    row += 2   # spacer

    # -- Last week ---------------------------------------------------------
    row = _ov_weekly_table(
        ws, row,
        title="LAST WEEK'S REPORT",
        start_ref=lw_start,
        end_ref=lw_end,
    )
    return row


def _ov_weekly_table(ws, row: int, title: str,
                     start_ref: str, end_ref: str) -> int:
    _section_header(ws, row, 13, title)
    row += 1

    # Subtitle showing date range
    ws.merge_cells(f"A{row}:M{row}")
    c = ws[f"A{row}"]
    c.value = (
        f'=CONCATENATE("Absence start dates: ",'
        f'TEXT({start_ref},"DD/MM/YYYY")," to ",'
        f'TEXT({end_ref},"DD/MM/YYYY"))'
    )
    c.font      = _font(C_NAVY_DARK, italic=True, size=9)
    c.alignment = _align("center", "center")
    c.fill      = _fill(C_BLUE_ROW)
    ws.row_dimensions[row].height = 18
    row += 1

    # M365 note
    ws.merge_cells(f"A{row}:M{row}")
    c = ws[f"A{row}"]
    c.value     = (
        "Requires Microsoft 365 (Excel 2021+).  "
        "Auto-populates from all store tabs.  "
        "If formula errors appear, contact IT."
    )
    c.font      = _font("888888", italic=True, size=8)
    c.alignment = _align("center", "center")
    ws.row_dimensions[row].height = 14
    row += 1

    # Column headers
    weekly_hdrs = [
        "Store", "Employee ID", "Full Name",
        "Absence Start", "Absence End", "Total Days",
        "Reason", "Reported?", "Fit Note?", "RTW Done?",
        "12-Month\nOccasions", "Trigger Status", "Discipline Stage",
    ]
    for col_idx, h in enumerate(weekly_hdrs, start=1):
        _header_cell(ws, row, col_idx, h)
    ws.row_dimensions[row].height = 28
    row += 1

    # VSTACK + FILTER formula  (spills downward automatically in Excel 365)
    formula_cell = ws.cell(row=row, column=1)
    formula_cell.value = _build_weekly_formula(start_ref, end_ref)
    formula_cell.font  = _font(C_NAVY_DARK, size=10)
    ws.row_dimensions[row].height = 18

    # Pre-format date columns (D=col4, E=col5) in the spill area
    for spill_row in range(row, row + 100):
        ws.cell(spill_row, 4).number_format = "DD/MM/YYYY"
        ws.cell(spill_row, 5).number_format = "DD/MM/YYYY"

    row += 100   # reserve spill space
    return row


def _build_weekly_formula(start_ref: str, end_ref: str) -> str:
    """
    Returns a VSTACK+FILTER formula that pulls selected columns from all
    four store tabs where the absence start date falls within the given
    date range.

    Columns selected from each store tab (A:O, 1-indexed):
        1  A  Employee ID
        2  B  Full Name
        4  D  Absence Start Date
        5  E  Absence End Date
        6  F  Total Days
        7  G  Reason
        8  H  Reported Correctly?
       10  J  Fit Note Required?
       12  L  RTW Done?
       13  M  Rolling 12-Month Occasions
       14  N  Trigger Status
       15  O  Discipline Stage
    → 12 columns, then HSTACK prepends Store name = 13 columns total.

    Each store's FILTER is wrapped in IFERROR with a 13-column blank-row
    fallback so that stores with no matching records don't break the VSTACK.
    """
    fallback = '{"","","","","","","","","","","","",""}'   # 13 empty cols
    parts = []
    for store_id in STORES:
        sn   = f"Store {store_id}"
        cond = (
            f"('{sn}'!$D${DS}:$D${DE}>={start_ref})"
            f"*('{sn}'!$D${DS}:$D${DE}<={end_ref})"
            f"*('{sn}'!$A${DS}:$A${DE}<>\"\")"
        )
        filtered = (
            f"FILTER("
            f"HSTACK(IF(ROW('{sn}'!$A${DS}:$A${DE})>0,\"{sn}\",\"\"),"
            f"CHOOSECOLS('{sn}'!$A${DS}:$O${DE},1,2,4,5,6,7,8,10,12,13,14,15)),"
            f"{cond}"
            f")"
        )
        parts.append(f"IFERROR({filtered},{fallback})")

    return (
        f"=IFERROR(VSTACK({','.join(parts)})"
        f',\"No absences recorded for this period\")'
    )


# ------------------------------------------------------------------
def _ov_column_widths(ws) -> None:
    widths = {
        "A": 20, "B": 14, "C": 26, "D": 14,
        "E": 14, "F": 10, "G": 24, "H": 12,
        "I": 12, "J": 12, "K": 26, "L": 26,
        "M": 26,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ===========================================================================
#  POST-PROCESSING: add ca="1" to dynamic array formula cells
# ===========================================================================
def _fix_dynamic_arrays(xlsx_path: str) -> None:
    """
    openpyxl has no API to set ca='1' on formula cells.  Excel 365 requires
    this attribute on <f> elements that use dynamic array functions (VSTACK,
    FILTER, HSTACK, CHOOSECOLS, etc.) so it recognises them as spill formulas
    rather than removing them during file repair/validation.
    """
    import zipfile
    import os
    import re

    DYNAMIC = re.compile(
        r'\b(VSTACK|FILTER|HSTACK|CHOOSECOLS|SORT|UNIQUE|SEQUENCE)\b'
    )
    tmp = xlsx_path + ".tmp"

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if (item.filename.startswith("xl/worksheets/")
                        and item.filename.endswith(".xml")):
                    text = data.decode("utf-8")

                    def _patch(m: re.Match) -> str:
                        body = m.group(1)
                        # [^<]+ matches formula body safely because all </>
                        # chars inside formulas are XML-escaped as &lt;/&gt;
                        return (
                            f'<f ca="1">{body}'
                            if DYNAMIC.search(body)
                            else m.group(0)
                        )

                    text = re.sub(r"<f>([^<]+)", _patch, text)
                    data = text.encode("utf-8")
                zout.writestr(item, data)

    os.replace(tmp, xlsx_path)
    print("Dynamic array formulas patched (ca='1' added).")


# ===========================================================================
#  ENTRY POINT
# ===========================================================================
def main() -> None:
    wb = openpyxl.Workbook()
    # Remove the default blank sheet created by openpyxl
    for name in list(wb.sheetnames):
        del wb[name]

    # Create the four store tabs first (overview references them by name)
    for store_id in STORES:
        create_store_sheet(wb, store_id)

    # Create Master Overview and move it to position 0
    create_overview_sheet(wb)

    out_path = "SicknessTracker.xlsx"
    wb.save(out_path)
    print(f"Workbook saved: {out_path}")
    print(f"Sheets:         {wb.sheetnames}")

    # Post-process: inject ca="1" on dynamic array formula cells
    _fix_dynamic_arrays(out_path)


if __name__ == "__main__":
    main()
