"""
excel_reporter.py - Genereert een professioneel Excel-rapport met grafieken.

Sheets:
  1. Dashboard       – Samenvatting KPIs met kleurcodering
  2. Winst_Verlies   – Winst & Verliesrekening
  3. Balans          – Balansoverzicht
  4. Cashflow        – Kasstroomoverzicht
  5. Horiz_Analyse   – Horizontale analyse (YoY groei %)
  6. Vert_Analyse    – Verticale analyse (% van omzet)
  7. Ratio_Analyse   – Ratio-overzicht met benchmarks
  8. Grafieken       – Ingebedde grafieken
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from datetime import datetime


# ─── Taal-labels ─────────────────────────────────────────────────────────────

XLSX_LABELS = {
    "nl": {
        # Sheet names
        "sheet_horiz": "Horiz_Analyse", "sheet_vert": "Vert_Analyse",
        "sheet_income": "Winst_Verlies", "sheet_balance": "Balans",
        # Titles
        "horiz_title": "HORIZONTALE ANALYSE", "vert_title": "VERTICALE ANALYSE (% van omzet)",
        # Column headers
        "description": "Omschrijving", "basis": "(basis)", "index_lbl": "Index",
        "abs_value": "Absoluut", "pct_revenue": "% omzet",
        # Sections
        "sec_income": "WINST & VERLIES", "sec_balance": "BALANS",
        "sec_cashflow": "CASHFLOW", "sec_opex": "OPERATIONELE KOSTENSTRUCTUUR",
        "sec_activa": "ACTIVA", "sec_passiva": "PASSIVA",
        # Income rows
        "revenue": "Omzet", "cogs": "Kostprijs verkopen",
        "gross_profit": "Brutowinst",
        "selling_general_admin": "  Alg. & Adm. kosten (SG&A)",
        "research_development": "  R&D kosten",
        "selling_marketing": "  Marketing & Verkoopkosten",
        "operating_income": "Bedrijfsresultaat (EBIT)", "ebitda": "EBITDA",
        "interest_expense": "Rentelasten", "net_income": "Nettoresultaat",
        "depreciation": "Afschrijvingen (D&A)", "pretax_income": "Resultaat v. belasting",
        "tax": "Belastingen",
        # Balance rows
        "total_assets": "Totaal activa", "current_assets": "Vlottende activa",
        "cash": "Liquide middelen", "inventory": "Voorraden",
        "receivables": "Handelsvorderingen", "total_liabilities": "Totaal vreemd vermogen",
        "current_liabilities": "Kortlopende schulden", "total_debt": "Totale schuld",
        "long_term_debt": "Langlopende schuld", "equity": "Eigen vermogen",
        # Cashflow rows
        "operating_cf": "Operationele kasstroom", "investing_cf": "Investeringskasstroom",
        "financing_cf": "Financieringskasstroom", "capex": "Investeringen (CapEx)",
        "free_cf": "Vrije kasstroom (FCF)",
        # Dashboard
        "report_title": "FINANCIEEL ANALYSE RAPPORT",
        "kpi_title": "KERNCIJFERS", "ratio_title": "SLEUTELRATIO'S (meest recente jaar)",
        "ratio_col": "Ratio", "value_col": "Waarde", "bench_col": "Benchmark",
        "status_good": "GOED", "status_attention": "AANDACHT", "status_na": "n.b.",
        "amounts_lbl": "Bedragen", "generated_lbl": "Gegenereerd op",
        "ticker_lbl": "Ticker", "currency_lbl": "Valuta",
    },
    "en": {
        # Sheet names
        "sheet_horiz": "Horiz_Analysis", "sheet_vert": "Vert_Analysis",
        "sheet_income": "Income_Stmt", "sheet_balance": "Balance_Sheet",
        # Titles
        "horiz_title": "HORIZONTAL ANALYSIS", "vert_title": "VERTICAL ANALYSIS (% of revenue)",
        # Column headers
        "description": "Description", "basis": "(base)", "index_lbl": "Index",
        "abs_value": "Absolute", "pct_revenue": "% revenue",
        # Sections
        "sec_income": "INCOME STATEMENT", "sec_balance": "BALANCE SHEET",
        "sec_cashflow": "CASH FLOW", "sec_opex": "OPERATING COST BREAKDOWN",
        "sec_activa": "ASSETS", "sec_passiva": "LIABILITIES & EQUITY",
        # Income rows
        "revenue": "Revenue", "cogs": "Cost of Goods Sold",
        "gross_profit": "Gross Profit",
        "selling_general_admin": "  General & Admin. (SG&A)",
        "research_development": "  Research & Development",
        "selling_marketing": "  Marketing & Selling",
        "operating_income": "Operating Income (EBIT)", "ebitda": "EBITDA",
        "interest_expense": "Interest Expense", "net_income": "Net Income",
        "depreciation": "Depreciation & Amortization", "pretax_income": "Income Before Tax",
        "tax": "Tax Provision",
        # Balance rows
        "total_assets": "Total Assets", "current_assets": "Current Assets",
        "cash": "Cash & Equivalents", "inventory": "Inventory",
        "receivables": "Accounts Receivable", "total_liabilities": "Total Liabilities",
        "current_liabilities": "Current Liabilities", "total_debt": "Total Debt",
        "long_term_debt": "Long-Term Debt", "equity": "Shareholders' Equity",
        # Cashflow rows
        "operating_cf": "Operating Cash Flow", "investing_cf": "Investing Cash Flow",
        "financing_cf": "Financing Cash Flow", "capex": "Capital Expenditure (CapEx)",
        "free_cf": "Free Cash Flow (FCF)",
        # Dashboard
        "report_title": "FINANCIAL ANALYSIS REPORT",
        "kpi_title": "KEY FIGURES", "ratio_title": "KEY RATIOS (most recent year)",
        "ratio_col": "Ratio", "value_col": "Value", "bench_col": "Benchmark",
        "status_good": "GOOD", "status_attention": "ATTENTION", "status_na": "n/a",
        "amounts_lbl": "Amounts", "generated_lbl": "Generated on",
        "ticker_lbl": "Ticker", "currency_lbl": "Currency",
    },
}


# ─── Kleurpalet ─────────────────────────────────────────────────────────────
C_DARK_BLUE   = "1F3864"
C_MED_BLUE    = "2E5EA3"
C_LIGHT_BLUE  = "BDD7EE"
C_HEADER_TXT  = "FFFFFF"
C_DARK_GREEN  = "375623"
C_LIGHT_GREEN = "E2EFDA"
C_DARK_RED    = "9C0006"
C_LIGHT_RED   = "FFC7CE"
C_YELLOW      = "FFEB9C"
C_DARK_YELLOW = "9C6500"
C_GREY_LIGHT  = "F2F2F2"
C_GREY_MED    = "D9D9D9"
C_WHITE       = "FFFFFF"

THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)
BOTTOM_BORDER = Border(bottom=Side(style="medium", color="2E5EA3"))


# ─── Publieke API ────────────────────────────────────────────────────────────

def create_excel_report(data: dict, analysis: dict, output_path: str, lang: str = "nl"):
    """Maak het volledige Excel-rapport aan en sla op."""
    wb = Workbook()
    L = XLSX_LABELS.get(lang, XLSX_LABELS["nl"])

    scale, unit_label = analysis["scale"]

    _create_dashboard(wb, data, analysis, unit_label, L)
    ws_is = _create_income_statement(wb, data, analysis, scale, unit_label, L)
    ws_bs = _create_balance_sheet(wb, data, analysis, scale, unit_label, L)
    ws_cf = _create_cashflow(wb, data, analysis, scale, unit_label, L)
    _create_horizontal_analysis(wb, data, analysis, scale, L)
    _create_vertical_analysis(wb, data, analysis, scale, L)
    ws_rat = _create_ratio_analysis(wb, data, analysis, L)
    _create_charts(wb, data, analysis, scale)

    wb.save(output_path)


# ─── Stijlhulpfuncties ───────────────────────────────────────────────────────

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _font(bold=False, color=None, size=11, italic=False) -> Font:
    return Font(bold=bold, color=color or "000000", size=size, italic=italic)


def _align(h="left", v="center", wrap=False) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _write_title(ws, row: int, col: int, text: str, span_cols: int = 1,
                 bg=C_DARK_BLUE, fg=C_HEADER_TXT, size=13):
    c = ws.cell(row, col, text)
    c.font = Font(bold=True, color=fg, size=size)
    c.fill = _fill(bg)
    c.alignment = _align("center")
    if span_cols > 1:
        ws.merge_cells(
            start_row=row, start_column=col,
            end_row=row, end_column=col + span_cols - 1
        )
    ws.row_dimensions[row].height = 22


def _write_col_headers(ws, row: int, start_col: int, headers: list,
                       bg=C_MED_BLUE, fg=C_HEADER_TXT):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = Font(bold=True, color=fg, size=10)
        c.fill = _fill(bg)
        c.alignment = _align("center")
        c.border = THIN_BORDER
    ws.row_dimensions[row].height = 18


def _write_label(ws, row: int, col: int, text: str,
                 bold=False, indent=0, bg=None):
    c = ws.cell(row, col, ("  " * indent) + text)
    c.font = Font(bold=bold, size=10)
    if bg:
        c.fill = _fill(bg)
    c.alignment = _align("left")
    c.border = THIN_BORDER


def _write_number(ws, row: int, col: int, value,
                  num_fmt="#,##0", bg=None, bold=False, color=None):
    if value is None:
        c = ws.cell(row, col, "N/A")
        c.font = Font(size=10, color="AAAAAA", italic=True)
    else:
        c = ws.cell(row, col, value)
        c.font = Font(bold=bold, size=10, color=color or "000000")
        c.number_format = num_fmt
    if bg:
        c.fill = _fill(bg)
    c.alignment = _align("right")
    c.border = THIN_BORDER


def _write_percent(ws, row: int, col: int, value, bg=None,
                   traffic_light=False, reverse=False):
    """Schrijf een percentagewaarde; optioneel met kleurcodering."""
    c = ws.cell(row, col, value / 100 if value is not None else "")
    c.font = Font(size=10)
    if value is not None:
        c.number_format = "0.0%"
        if traffic_light:
            # Groene kleur voor positief, rood voor negatief (of omgekeerd)
            good = value >= 0 if not reverse else value <= 0
            if good:
                c.font = Font(size=10, color=C_DARK_GREEN, bold=True)
                c.fill = _fill(C_LIGHT_GREEN)
            else:
                c.font = Font(size=10, color=C_DARK_RED, bold=True)
                c.fill = _fill(C_LIGHT_RED)
        elif bg:
            c.fill = _fill(bg)
    elif bg:
        c.fill = _fill(bg)
    c.alignment = _align("center")
    c.border = THIN_BORDER


def _set_col_widths(ws, widths: dict):
    """widths: {kolomletter_of_index: breedte}"""
    for col, w in widths.items():
        if isinstance(col, int):
            col = get_column_letter(col)
        ws.column_dimensions[col].width = w


def _scale_val(v, scale: float):
    return round(v / scale, 2) if v is not None else None


def _scaled_list(values: list, scale: float) -> list:
    return [_scale_val(v, scale) for v in values]


# ─── 1. Dashboard ────────────────────────────────────────────────────────────

def _create_dashboard(wb: Workbook, data: dict, analysis: dict, unit_label: str, L: dict):
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False
    _set_col_widths(ws, {1: 35, 2: 18, 3: 18, 4: 18, 5: 18, 6: 5, 7: 30, 8: 18})

    years = data["years"]
    n = len(years)
    is_ = data["income_statement"]
    bs  = data["balance_sheet"]
    rat = analysis["ratios"]
    scale, _ = analysis["scale"]

    # ─ Bedrijfsheader
    ws.merge_cells("A1:H1")
    ws["A1"] = f"  {L['report_title']}  –  {data['company'].upper()}"
    ws["A1"].font = Font(bold=True, color=C_HEADER_TXT, size=16)
    ws["A1"].fill = _fill(C_DARK_BLUE)
    ws["A1"].alignment = _align("left", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:H2")
    ws["A2"] = (
        f"  {L['ticker_lbl']}: {data['ticker']}   |   {L['currency_lbl']}: {data['currency']}   |   "
        f"{L['amounts_lbl']} {unit_label}   |   {L['generated_lbl']}: {datetime.now():%d-%m-%Y %H:%M}"
    )
    ws["A2"].font = Font(italic=True, size=10, color="595959")
    ws["A2"].fill = _fill(C_GREY_LIGHT)
    ws["A2"].alignment = _align("left", "center")
    ws.row_dimensions[2].height = 16

    # ─ KPI-tabel
    _write_title(ws, 4, 1, L["kpi_title"], span_cols=5)

    headers = [L["ratio_col"]] + [str(y) for y in years]
    _write_col_headers(ws, 5, 1, headers)

    kpi_rows = [
        (L["revenue"],          is_["revenue"],          "#,##0.0", False),
        (L["gross_profit"],     is_["gross_profit"],      "#,##0.0", False),
        (L["operating_income"], is_["operating_income"],  "#,##0.0", False),
        (L["net_income"],       is_["net_income"],        "#,##0.0", False),
        (L["ebitda"],           is_["ebitda"],            "#,##0.0", False),
        (L["total_assets"],     bs["total_assets"],       "#,##0.0", False),
        (L["equity"],           bs["equity"],             "#,##0.0", False),
    ]

    for r_off, (lbl, vals, fmt, _) in enumerate(kpi_rows):
        row = 6 + r_off
        bg = C_GREY_LIGHT if r_off % 2 == 0 else C_WHITE
        _write_label(ws, row, 1, lbl, bg=bg)
        for c_off, v in enumerate(vals[:n]):
            _write_number(ws, row, 2 + c_off, _scale_val(v, scale), fmt, bg=bg)

    # ─ Ratio-samenvatting
    row_start = 6 + len(kpi_rows) + 2
    _write_title(ws, row_start, 1, L["ratio_title"], span_cols=5)
    _write_col_headers(ws, row_start + 1, 1,
                       [L["ratio_col"], L["value_col"], L["bench_col"], L["status_good"] + "/" + L["status_attention"]])

    last = -1  # Index meest recente jaar

    def last_ratio(key):
        vals = rat.get(key, [None] * n)
        return next((v for v in reversed(vals) if v is not None), None)

    ratio_display = [
        ("Current Ratio",       last_ratio("current_ratio"),   "> 1.5",  1.5, False),
        ("Quick Ratio",         last_ratio("quick_ratio"),     "> 1.0",  1.0, False),
        ("Bruto Marge (%)",     last_ratio("gross_margin"),    "> 30%",  30,  False),
        ("Netto Marge (%)",     last_ratio("net_margin"),      "> 5%",   5,   False),
        ("ROE (%)",             last_ratio("roe"),             "> 10%",  10,  False),
        ("ROA (%)",             last_ratio("roa"),             "> 5%",   5,   False),
        ("Debt/Equity",         last_ratio("debt_to_equity"),  "< 2.0",  2.0, True),
        ("Interest Coverage",   last_ratio("interest_coverage"), "> 3.0", 3.0, False),
        ("Netto Schuld/EBITDA", last_ratio("net_debt_to_ebitda"), "< 3.0", 3.0, True),
        ("FCF Marge (%)",       last_ratio("fcf_margin"),     "> 5%",   5,   False),
    ]

    for r_off, (name, val, bench_txt, bench_num, lower_is_better) in enumerate(ratio_display):
        row = row_start + 2 + r_off
        bg = C_GREY_LIGHT if r_off % 2 == 0 else C_WHITE
        _write_label(ws, row, 1, name, bg=bg)

        is_pct = "%" in bench_txt
        if val is not None:
            if is_pct:
                c = ws.cell(row, 2, val / 100)
                c.number_format = "0.00%"
            else:
                c = ws.cell(row, 2, val)
                c.number_format = "0.00"
            c.font = Font(size=10)
            c.fill = _fill(bg)
            c.alignment = _align("center")
            c.border = THIN_BORDER
        else:
            ws.cell(row, 2, "n.b.").border = THIN_BORDER

        bench_c = ws.cell(row, 3, bench_txt)
        bench_c.font = Font(size=10, italic=True, color="595959")
        bench_c.fill = _fill(bg)
        bench_c.alignment = _align("center")
        bench_c.border = THIN_BORDER

        # Status-cel
        if val is not None:
            good = (val >= bench_num) if not lower_is_better else (val <= bench_num)
            status = L["status_good"] if good else L["status_attention"]
            s_c = ws.cell(row, 4, status)
            if good:
                s_c.font = Font(bold=True, size=10, color=C_DARK_GREEN)
                s_c.fill = _fill(C_LIGHT_GREEN)
            else:
                s_c.font = Font(bold=True, size=10, color=C_DARK_RED)
                s_c.fill = _fill(C_LIGHT_RED)
        else:
            s_c = ws.cell(row, 4, L["status_na"])
            s_c.fill = _fill(bg)
        s_c.alignment = _align("center")
        s_c.border = THIN_BORDER


# ─── 2. Winst & Verlies ──────────────────────────────────────────────────────

def _create_income_statement(wb, data, analysis, scale, unit_label, L):
    ws = wb.create_sheet(L.get("sheet_income", "Winst_Verlies"))
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    is_ = data["income_statement"]

    _set_col_widths(ws, {1: 38, **{i: 16 for i in range(2, 2 + n)}})

    _write_title(ws, 1, 1, f"{L['sec_income']}  –  {data['company']}", n + 1)
    ws["B2"] = f"{L['amounts_lbl']} {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")

    _write_col_headers(ws, 3, 1, [L["description"]] + [str(y) for y in years])

    rows = [
        (L["revenue"],           is_["revenue"],          True,  False),
        (L["cogs"],              is_["cogs"],              False, True),
        (L["gross_profit"],      is_["gross_profit"],      True,  False),
        ("",                     None,                     False, False),
        (L["operating_income"],  is_["operating_income"],  True,  False),
        (L["ebitda"],            is_["ebitda"],            False, False),
        (L["interest_expense"],  is_["interest_expense"],  False, True),
        (L["pretax_income"],     is_["pretax_income"],     False, False),
        (L["tax"],               is_["tax"],               False, True),
        (L["net_income"],        is_["net_income"],        True,  False),
        ("",                     None,                     False, False),
        (L["depreciation"],      is_["depreciation"],      False, False),
    ]

    for r_off, (lbl, vals, bold, _is_cost) in enumerate(rows):
        row = 4 + r_off
        bg = C_LIGHT_BLUE if bold else (C_GREY_LIGHT if r_off % 2 == 0 else C_WHITE)
        if lbl == "":
            for col in range(1, n + 2):
                ws.cell(row, col, "").fill = _fill(C_WHITE)
            continue
        indent = 0 if bold else 1
        _write_label(ws, row, 1, lbl, bold=bold, indent=indent, bg=bg)
        if vals:
            for c_off, v in enumerate(vals[:n]):
                _write_number(ws, row, 2 + c_off, _scale_val(v, scale), "#,##0.0", bg=bg, bold=bold)
    return ws


# ─── 3. Balans ───────────────────────────────────────────────────────────────

def _create_balance_sheet(wb, data, analysis, scale, unit_label, L):
    ws = wb.create_sheet(L.get("sheet_balance", "Balans"))
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    bs = data["balance_sheet"]

    _set_col_widths(ws, {1: 38, **{i: 16 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1, f"{L['sec_balance']}  –  {data['company']}", n + 1)
    ws["B2"] = f"{L['amounts_lbl']} {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")
    _write_col_headers(ws, 3, 1, [L["description"]] + [str(y) for y in years])

    sections = [
        (L["sec_activa"],                       None,  True,  C_DARK_BLUE),
        (L["total_assets"],                     bs["total_assets"],       True,  C_LIGHT_BLUE),
        ("  " + L["current_assets"],            bs["current_assets"],     False, C_GREY_LIGHT),
        ("    " + L["cash"],                    bs["cash"],               False, C_WHITE),
        ("    " + L["inventory"],               bs["inventory"],          False, C_GREY_LIGHT),
        ("    " + L["receivables"],             bs["receivables"],        False, C_WHITE),
        ("",                                   None,  False, C_WHITE),
        (L["sec_passiva"],                      None,  True,  C_DARK_BLUE),
        (L["total_liabilities"],               bs["total_liabilities"],  True,  C_LIGHT_BLUE),
        ("  " + L["current_liabilities"],      bs["current_liabilities"],False, C_GREY_LIGHT),
        ("  " + L["total_debt"],               bs["total_debt"],         False, C_WHITE),
        ("  " + L["long_term_debt"],           bs["long_term_debt"],     False, C_GREY_LIGHT),
        (L["equity"],                          bs["equity"],             True,  C_LIGHT_BLUE),
    ]

    for r_off, (lbl, vals, bold, bg) in enumerate(sections):
        row = 4 + r_off
        if lbl == "":
            for col in range(1, n + 2):
                ws.cell(row, col, "").fill = _fill(C_WHITE)
            continue

        is_section_hdr = vals is None and bold
        if is_section_hdr:
            _write_title(ws, row, 1, f"  {lbl}", span_cols=n + 1,
                         bg=C_DARK_BLUE, fg=C_HEADER_TXT, size=11)
        else:
            _write_label(ws, row, 1, lbl, bold=bold, bg=bg)
            if vals:
                for c_off, v in enumerate(vals[:n]):
                    _write_number(ws, row, 2 + c_off, _scale_val(v, scale),
                                  "#,##0.0", bg=bg, bold=bold)
    return ws


# ─── 4. Cashflow ─────────────────────────────────────────────────────────────

def _create_cashflow(wb, data, analysis, scale, unit_label, L):
    ws = wb.create_sheet("Cashflow")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    cf = data["cash_flow"]

    _set_col_widths(ws, {1: 45, **{i: 16 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1, f"{L['sec_cashflow']}  –  {data['company']}", n + 1)
    ws["B2"] = f"{L['amounts_lbl']} {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")
    _write_col_headers(ws, 3, 1, [L["description"]] + [str(y) for y in years])

    rows = [
        (L["operating_cf"], cf["operating_cf"], True),
        (L["investing_cf"], cf["investing_cf"], False),
        (L["financing_cf"], cf["financing_cf"], False),
        ("",                None,               False),
        (L["capex"],        cf["capex"],        False),
        (L["free_cf"],      cf["free_cf"],      True),
    ]

    for r_off, (lbl, vals, bold) in enumerate(rows):
        row = 4 + r_off
        bg = C_LIGHT_BLUE if bold else (C_GREY_LIGHT if r_off % 2 == 0 else C_WHITE)
        if lbl == "":
            for col in range(1, n + 2):
                ws.cell(row, col, "").fill = _fill(C_WHITE)
            continue
        _write_label(ws, row, 1, lbl, bold=bold, bg=bg)
        if vals:
            for c_off, v in enumerate(vals[:n]):
                _write_number(ws, row, 2 + c_off, _scale_val(v, scale), "#,##0.0", bg=bg, bold=bold)
    return ws


# ─── 5. Horizontale analyse ──────────────────────────────────────────────────

def _create_horizontal_analysis(wb, data, analysis, scale, L):
    """
    Kolom-formaat: Label | Jaar0 (abs) | Jaar1 (abs) | YoY% '1 | Jaar2 (abs) | YoY% '2 | ...
    Daarna: Index kolommen (basis = eerste jaar = 100)
    """
    ws = wb.create_sheet(L["sheet_horiz"])
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    horiz = analysis["horizontal"]

    # Kolom-layout:
    # abs_col(i=0) = 2 ; abs_col(i>0) = 2 + 2*i - 1 ; yoy_col(i>0) = abs_col + 1
    # Index start = 2*n + 2 (col 2*n+1 is separator), n index cols
    def abs_col(i): return 2 if i == 0 else 1 + 2 * i
    def yoy_col(i): return 2 + 2 * i  # alleen voor i > 0
    idx_start = 2 * n + 2

    # Kolombreedtes
    widths = {1: 44}
    for i in range(n):
        widths[abs_col(i)] = 14
        if i > 0:
            widths[yoy_col(i)] = 11
    widths[2 * n + 1] = 3  # separator
    for i in range(n):
        widths[idx_start + i] = 12
    _set_col_widths(ws, widths)

    total_span = idx_start + n - 1
    _write_title(ws, 1, 1, f"{L['horiz_title']}  –  {data['company']}", total_span)

    # Kolomkoppen
    header_row = 2
    ws.row_dimensions[header_row].height = 32
    _write_label(ws, header_row, 1, L["description"], bold=True, bg=C_MED_BLUE)
    ws.cell(header_row, 1).font = Font(bold=True, color=C_HEADER_TXT, size=10)
    ws.cell(header_row, 1).fill = _fill(C_MED_BLUE)

    for i, yr in enumerate(years):
        short = str(yr)[2:]
        c = ws.cell(header_row, abs_col(i),
                    f"{yr}\n{L['basis']}" if i == 0 else str(yr))
        c.font = Font(bold=True, color=C_HEADER_TXT, size=10)
        c.fill = _fill(C_MED_BLUE)
        c.alignment = _align("center", wrap=True)
        c.border = THIN_BORDER
        if i > 0:
            c2 = ws.cell(header_row, yoy_col(i), f"YoY%\n'{short}")
            c2.font = Font(bold=True, color=C_HEADER_TXT, size=10)
            c2.fill = _fill("3D6FA8")
            c2.alignment = _align("center", wrap=True)
            c2.border = THIN_BORDER

    # Separator header
    ws.cell(header_row, 2 * n + 1, "").fill = _fill("E8EDF5")

    # Index headers
    idx_hdr = ws.cell(header_row, idx_start, L["index_lbl"])
    idx_hdr.font = Font(bold=True, color=C_HEADER_TXT, size=10)
    idx_hdr.fill = _fill("5C7A9F")
    idx_hdr.alignment = _align("center")
    idx_hdr.border = THIN_BORDER
    if n > 1:
        ws.merge_cells(start_row=header_row, start_column=idx_start,
                       end_row=header_row, end_column=idx_start + n - 1)
    for i, yr in enumerate(years):
        c = ws.cell(header_row + 0, idx_start + i)
        # De merge zorgt voor de titel, zet subkopjes in row 3
    # Subrow voor index jaren (als extra header)
    sub_row = 3
    ws.row_dimensions[sub_row].height = 16
    ws.cell(sub_row, 1, "").fill = _fill(C_GREY_LIGHT)
    for i in range(n):
        ws.cell(sub_row, abs_col(i), "").fill = _fill(C_GREY_LIGHT)
        if i > 0:
            ws.cell(sub_row, yoy_col(i), "").fill = _fill("E8F0F8")
    ws.cell(sub_row, 2 * n + 1, "").fill = _fill("E8EDF5")
    for i, yr in enumerate(years):
        c = ws.cell(sub_row, idx_start + i, str(yr))
        c.font = Font(bold=True, color=C_HEADER_TXT, size=9)
        c.fill = _fill("5C7A9F")
        c.alignment = _align("center")
        c.border = THIN_BORDER

    def _calc_index(abs_vals):
        base = next((v for v in abs_vals if v is not None), None)
        if base is None or base == 0:
            return [None] * len(abs_vals)
        return [round(v / base * 100, 1) if v is not None else None for v in abs_vals]

    IS_ITEMS = [
        (L["revenue"],          "income_statement", "revenue"),
        (L["gross_profit"],     "income_statement", "gross_profit"),
        (L["operating_income"], "income_statement", "operating_income"),
        (L["ebitda"],           "income_statement", "ebitda"),
        (L["net_income"],       "income_statement", "net_income"),
    ]
    BS_ITEMS = [
        (L["total_assets"],  "balance_sheet", "total_assets"),
        (L["equity"],        "balance_sheet", "equity"),
        (L["total_debt"],    "balance_sheet", "total_debt"),
    ]
    CF_ITEMS = [
        (L["operating_cf"],  "cash_flow", "operating_cf"),
        (L["free_cf"],       "cash_flow", "free_cf"),
    ]

    row = 4
    for section_title, items in [
        (L["sec_income"],   IS_ITEMS),
        (L["sec_balance"],  BS_ITEMS),
        (L["sec_cashflow"], CF_ITEMS),
    ]:
        _write_title(ws, row, 1, f"  {section_title}", span_cols=total_span,
                     bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
        row += 1
        for lbl, cat, field in items:
            abs_vals = data[cat].get(field, [None] * n)
            yoy_vals = horiz.get(cat, {}).get(field, [None] * n)
            idx_vals = _calc_index(abs_vals)
            bg = C_GREY_LIGHT if row % 2 == 0 else C_WHITE
            _write_label(ws, row, 1, lbl, bg=bg)
            for i in range(n):
                _write_number(ws, row, abs_col(i), _scale_val(abs_vals[i], scale),
                              "#,##0.0", bg=bg)
                if i > 0:
                    _write_percent(ws, row, yoy_col(i), yoy_vals[i],
                                   bg=bg, traffic_light=True)
            # Separator cel
            ws.cell(row, 2 * n + 1, "").fill = _fill("E8EDF5")
            ws.cell(row, 2 * n + 1).border = THIN_BORDER
            # Index cellen
            for i in range(n):
                v = idx_vals[i]
                c = ws.cell(row, idx_start + i)
                if v is not None:
                    c.value = v
                    c.number_format = "0.0"
                    c.font = Font(size=10,
                                  color=C_DARK_GREEN if v > 100 else (C_DARK_RED if v < 100 else "000000"))
                else:
                    c.value = "–"
                    c.font = Font(size=10, color="AAAAAA")
                c.fill = _fill("EFF4FB" if i % 2 == 0 else "E4EDF8")
                c.alignment = _align("center")
                c.border = THIN_BORDER
            row += 1
        row += 1  # lege rij


# ─── 6. Verticale analyse ────────────────────────────────────────────────────

def _create_vertical_analysis(wb, data, analysis, scale, L):
    """
    Kolom-formaat per jaar: absoluut bedrag + % van omzet
    Layout: Label | 2021 abs | 2021% | 2022 abs | 2022% | ...
    W&V sectie bevat ook kostenuitsplitsing (indien beschikbaar).
    """
    ws = wb.create_sheet(L["sheet_vert"])
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    vert = analysis["vertical"]
    is_ = data["income_statement"]

    # 2 kolommen per jaar (abs + %)
    def abs_col(i): return 2 + 2 * i
    def pct_col(i): return 3 + 2 * i
    total_cols = 1 + 2 * n

    widths = {1: 44}
    for i in range(n):
        widths[abs_col(i)] = 14
        widths[pct_col(i)] = 10
    _set_col_widths(ws, widths)

    _write_title(ws, 1, 1, f"{L['vert_title']}  –  {data['company']}", total_cols)

    # Kolomkoppen: jaar-blokken met abs + %
    header_row = 2
    ws.row_dimensions[header_row].height = 28
    _write_label(ws, header_row, 1, L["description"], bold=True, bg=C_MED_BLUE)
    ws.cell(header_row, 1).font = Font(bold=True, color=C_HEADER_TXT, size=10)
    ws.cell(header_row, 1).fill = _fill(C_MED_BLUE)

    for i, yr in enumerate(years):
        # Merge de twee kolommen voor het jaar als titel
        ws.merge_cells(start_row=header_row, start_column=abs_col(i),
                       end_row=header_row, end_column=pct_col(i))
        c = ws.cell(header_row, abs_col(i), str(yr))
        c.font = Font(bold=True, color=C_HEADER_TXT, size=10)
        c.fill = _fill(C_MED_BLUE)
        c.alignment = _align("center")
        c.border = THIN_BORDER

    # Sub-headers: Absoluut / %
    sub_row = 3
    ws.row_dimensions[sub_row].height = 16
    ws.cell(sub_row, 1, "").fill = _fill(C_GREY_LIGHT)
    for i in range(n):
        c1 = ws.cell(sub_row, abs_col(i), L["abs_value"])
        c1.font = Font(bold=True, color=C_HEADER_TXT, size=9)
        c1.fill = _fill(C_MED_BLUE)
        c1.alignment = _align("center")
        c1.border = THIN_BORDER

        c2 = ws.cell(sub_row, pct_col(i), L["pct_revenue"])
        c2.font = Font(bold=True, color=C_HEADER_TXT, size=9)
        c2.fill = _fill("3D6FA8")
        c2.alignment = _align("center")
        c2.border = THIN_BORDER

    def write_row(row, lbl, cat, field, bold=False):
        abs_vals = data[cat].get(field, [None] * n)
        pct_vals = vert.get(cat, {}).get(field, [None] * n)
        bg = C_LIGHT_BLUE if bold else (C_GREY_LIGHT if row % 2 == 0 else C_WHITE)
        _write_label(ws, row, 1, lbl, bold=bold, bg=bg)
        for i in range(n):
            _write_number(ws, row, abs_col(i), _scale_val(abs_vals[i], scale), "#,##0.0", bg=bg, bold=bold)
            _write_percent(ws, row, pct_col(i), pct_vals[i], bg=bg)
        return row + 1

    def write_opex_row(row, lbl, field):
        """Schrijf een optionele kostenpost (alleen als data beschikbaar)."""
        abs_vals = is_.get(field, [None] * n)
        if not any(v is not None for v in abs_vals):
            return row  # Sla over als geen data
        pct_vals = vert.get("income_statement", {}).get(field, [None] * n)
        bg = C_WHITE if row % 2 == 0 else C_GREY_LIGHT
        _write_label(ws, row, 1, lbl, bg=bg, indent=1)
        for i in range(n):
            _write_number(ws, row, abs_col(i), _scale_val(abs_vals[i], scale), "#,##0.0", bg=bg)
            _write_percent(ws, row, pct_col(i), pct_vals[i], bg=bg)
        return row + 1

    # ── Sectie W&V
    row = 4
    _write_title(ws, row, 1, f"  {L['sec_income']}", span_cols=total_cols,
                 bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
    row += 1
    row = write_row(row, L["revenue"],         "income_statement", "revenue",          bold=True)
    row = write_row(row, L["cogs"],            "income_statement", "cogs")
    row = write_row(row, L["gross_profit"],    "income_statement", "gross_profit",     bold=True)

    # Kostenuitsplitsing (alleen als er data is)
    has_opex = any(
        any(v is not None for v in is_.get(f, []))
        for f in ["selling_general_admin", "research_development", "selling_marketing"]
    )
    if has_opex:
        _write_title(ws, row, 1, f"    {L['sec_opex']}", span_cols=total_cols,
                     bg="4A7FB5", fg=C_HEADER_TXT, size=10)
        row += 1
        row = write_opex_row(row, L["selling_general_admin"], "selling_general_admin")
        row = write_opex_row(row, L["research_development"],  "research_development")
        row = write_opex_row(row, L["selling_marketing"],     "selling_marketing")

    row = write_row(row, L["operating_income"], "income_statement", "operating_income", bold=True)
    row = write_row(row, L["ebitda"],           "income_statement", "ebitda")
    row = write_row(row, L["interest_expense"], "income_statement", "interest_expense")
    row = write_row(row, L["net_income"],       "income_statement", "net_income",       bold=True)
    row += 1

    # ── Sectie Balans
    _write_title(ws, row, 1, f"  {L['sec_balance']}", span_cols=total_cols,
                 bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
    row += 1
    for lbl, field in [
        (L["total_assets"],     "total_assets"),
        (L["current_assets"],   "current_assets"),
        (L["cash"],             "cash"),
        (L["equity"],           "equity"),
        (L["total_debt"],       "total_debt"),
    ]:
        row = write_row(row, lbl, "balance_sheet", field)
    row += 1

    # ── Sectie Cashflow
    _write_title(ws, row, 1, f"  {L['sec_cashflow']}", span_cols=total_cols,
                 bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
    row += 1
    for lbl, field in [
        (L["operating_cf"], "operating_cf"),
        (L["free_cf"],      "free_cf"),
        (L["capex"],        "capex"),
    ]:
        row = write_row(row, lbl, "cash_flow", field)


# ─── 7. Ratio-analyse ────────────────────────────────────────────────────────

def _create_ratio_analysis(wb, data, analysis, L):
    ws = wb.create_sheet("Ratio_Analyse")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    rat = analysis["ratios"]

    _set_col_widths(ws, {1: 38, **{i: 14 for i in range(2, 2 + n)},
                         n + 2: 22, n + 3: 40})
    _write_title(ws, 1, 1, f"RATIO-ANALYSE  –  {data['company']}", n + 3)
    _write_col_headers(ws, 2, 1,
                       [L["ratio_col"]] + [str(y) for y in years] + [L["bench_col"], "Toelichting"])

    ratio_specs = [
        ("LIQUIDITEIT", [
            ("Current Ratio",       "current_ratio",     "getal", "> 1.5", False,
             "Vlottende activa / kortlopende schulden"),
            ("Quick Ratio",         "quick_ratio",       "getal", "> 1.0", False,
             "(Vlottende activa - voorraden) / kortl. schulden"),
            ("Cash Ratio",          "cash_ratio",        "getal", "> 0.3", False,
             "Liquide middelen / kortlopende schulden"),
        ]),
        ("RENTABILITEIT", [
            ("Bruto Marge",         "gross_margin",      "pct",   "> 30%",  False,
             "Brutowinst / omzet"),
            ("Operationele Marge",  "operating_margin",  "pct",   "> 10%",  False,
             "EBIT / omzet"),
            ("Netto Marge",         "net_margin",        "pct",   "> 5%",   False,
             "Nettoresultaat / omzet"),
            ("EBITDA Marge",        "ebitda_margin",     "pct",   "> 15%",  False,
             "EBITDA / omzet"),
            ("ROE",                 "roe",               "pct",   "> 10%",  False,
             "Nettoresultaat / eigen vermogen"),
            ("ROA",                 "roa",               "pct",   "> 5%",   False,
             "Nettoresultaat / totaal activa"),
            ("ROIC",                "roic",              "pct",   "> 8%",   False,
             "EBIT / (eigen vermogen + schuld)"),
        ]),
        ("SOLVABILITEIT", [
            ("Debt/Equity",         "debt_to_equity",    "getal", "< 2.0",  True,
             "Totale schuld / eigen vermogen"),
            ("Debt/Assets",         "debt_to_assets",    "getal", "< 0.6",  True,
             "Totale schuld / totaal activa"),
            ("Equity Ratio",        "equity_ratio",      "pct",   "> 30%",  False,
             "Eigen vermogen / totaal activa"),
            ("Interest Coverage",   "interest_coverage", "getal", "> 3.0",  False,
             "EBIT / rentelasten"),
            ("Netto Schuld/EBITDA", "net_debt_to_ebitda","getal", "< 3.0",  True,
             "Netto schuld / EBITDA"),
        ]),
        ("CASHFLOW & EFFICIENCY", [
            ("FCF Marge",           "fcf_margin",        "pct",   "> 5%",   False,
             "Vrije kasstroom / omzet"),
            ("CF / Nettoresultaat", "cf_to_net_income",  "getal", "> 1.0",  False,
             "Kwaliteit van winst: hogere waarde = beter"),
            ("Asset Turnover",      "asset_turnover",    "getal", "> 0.5",  False,
             "Omzet / totaal activa"),
        ]),
    ]

    row = 3
    for section_title, specs in ratio_specs:
        _write_title(ws, row, 1, f"  {section_title}", span_cols=n + 3,
                     bg=C_MED_BLUE, size=11)
        row += 1
        for lbl, key, fmt, bench, lower_is_better, desc in specs:
            vals = rat.get(key, [None] * n)
            bg = C_GREY_LIGHT if row % 2 == 0 else C_WHITE
            _write_label(ws, row, 1, lbl, bg=bg)
            for c_off, v in enumerate(vals[:n]):
                if fmt == "pct":
                    _write_percent(ws, row, 2 + c_off, v, bg=bg)
                else:
                    _write_number(ws, row, 2 + c_off, v, "0.00", bg=bg)
            # Benchmark
            bench_c = ws.cell(row, 2 + n, bench)
            bench_c.font = Font(italic=True, size=10, color="595959")
            bench_c.fill = _fill(bg)
            bench_c.alignment = _align("center")
            bench_c.border = THIN_BORDER
            # Toelichting
            desc_c = ws.cell(row, 3 + n, desc)
            desc_c.font = Font(size=9, color="595959")
            desc_c.fill = _fill(bg)
            desc_c.alignment = _align("left", wrap=True)
            desc_c.border = THIN_BORDER
            row += 1
        row += 1
    return ws


# ─── 8. Grafieken ────────────────────────────────────────────────────────────

def _create_charts(wb, data, analysis, scale):
    ws = wb.create_sheet("Grafieken")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2

    years = data["years"]
    n = len(years)
    is_ = data["income_statement"]
    cf  = data["cash_flow"]
    rat = analysis["ratios"]
    _, unit_label = analysis["scale"]

    # Schrijf data-tabellen op dit tabblad (worden door grafieken gebruikt)
    # ── Data-tabel 1: Omzet & Nettoresultaat ────────────────────────────────
    dt1_row = 1
    ws.cell(dt1_row, 1, "Jaar")
    ws.cell(dt1_row, 2, "Omzet")
    ws.cell(dt1_row, 3, "Nettoresultaat")
    ws.cell(dt1_row, 4, "EBITDA")
    for i, yr in enumerate(years):
        r = dt1_row + 1 + i
        ws.cell(r, 1, yr)
        ws.cell(r, 2, _scale_val(is_["revenue"][i], scale))
        ws.cell(r, 3, _scale_val(is_["net_income"][i], scale))
        ws.cell(r, 4, _scale_val(is_["ebitda"][i], scale))

    # ── Data-tabel 2: Marges ─────────────────────────────────────────────────
    dt2_row = dt1_row + n + 2
    ws.cell(dt2_row, 1, "Jaar")
    ws.cell(dt2_row, 2, "Bruto Marge %")
    ws.cell(dt2_row, 3, "Operationele Marge %")
    ws.cell(dt2_row, 4, "Netto Marge %")
    ws.cell(dt2_row, 5, "EBITDA Marge %")
    for i, yr in enumerate(years):
        r = dt2_row + 1 + i
        ws.cell(r, 1, yr)
        ws.cell(r, 2, rat["gross_margin"][i])
        ws.cell(r, 3, rat["operating_margin"][i])
        ws.cell(r, 4, rat["net_margin"][i])
        ws.cell(r, 5, rat["ebitda_margin"][i])

    # ── Data-tabel 3: Liquiditeitsratio's ────────────────────────────────────
    dt3_row = dt2_row + n + 2
    ws.cell(dt3_row, 1, "Jaar")
    ws.cell(dt3_row, 2, "Current Ratio")
    ws.cell(dt3_row, 3, "Quick Ratio")
    ws.cell(dt3_row, 4, "Cash Ratio")
    for i, yr in enumerate(years):
        r = dt3_row + 1 + i
        ws.cell(r, 1, yr)
        ws.cell(r, 2, rat["current_ratio"][i])
        ws.cell(r, 3, rat["quick_ratio"][i])
        ws.cell(r, 4, rat["cash_ratio"][i])

    # ── Data-tabel 4: Solvabiliteit ──────────────────────────────────────────
    dt4_row = dt3_row + n + 2
    ws.cell(dt4_row, 1, "Jaar")
    ws.cell(dt4_row, 2, "Debt/Equity")
    ws.cell(dt4_row, 3, "Equity Ratio %")
    ws.cell(dt4_row, 4, "Netto Schuld/EBITDA")
    for i, yr in enumerate(years):
        r = dt4_row + 1 + i
        ws.cell(r, 1, yr)
        ws.cell(r, 2, rat["debt_to_equity"][i])
        ws.cell(r, 3, rat["equity_ratio"][i])
        ws.cell(r, 4, rat["net_debt_to_ebitda"][i])

    # ── Data-tabel 5: Kasstromen ──────────────────────────────────────────────
    dt5_row = dt4_row + n + 2
    ws.cell(dt5_row, 1, "Jaar")
    ws.cell(dt5_row, 2, "Operationele CF")
    ws.cell(dt5_row, 3, "Investeringskasstroom")
    ws.cell(dt5_row, 4, "Vrije Kasstroom")
    for i, yr in enumerate(years):
        r = dt5_row + 1 + i
        ws.cell(r, 1, yr)
        ws.cell(r, 2, _scale_val(cf["operating_cf"][i], scale))
        ws.cell(r, 3, _scale_val(cf["investing_cf"][i], scale))
        ws.cell(r, 4, _scale_val(cf["free_cf"][i], scale))

    # ── Grafiek 1: Omzet & Nettoresultaat (staaf) ───────────────────────────
    chart1 = BarChart()
    chart1.type = "col"
    chart1.grouping = "clustered"
    chart1.title = f"Omzet & Nettoresultaat ({unit_label})"
    chart1.y_axis.title = unit_label
    chart1.x_axis.title = "Jaar"
    chart1.style = 10
    chart1.width = 18
    chart1.height = 12

    data_ref1 = Reference(ws, min_col=2, max_col=3,
                          min_row=dt1_row, max_row=dt1_row + n)
    cats1 = Reference(ws, min_col=1, min_row=dt1_row + 1, max_row=dt1_row + n)
    chart1.add_data(data_ref1, titles_from_data=True)
    chart1.set_categories(cats1)
    ws.add_chart(chart1, "G1")

    # ── Grafiek 2: Winstmarges (lijn) ────────────────────────────────────────
    chart2 = LineChart()
    chart2.title = "Winstmarges (%)"
    chart2.y_axis.title = "%"
    chart2.x_axis.title = "Jaar"
    chart2.style = 10
    chart2.width = 18
    chart2.height = 12

    data_ref2 = Reference(ws, min_col=2, max_col=5,
                          min_row=dt2_row, max_row=dt2_row + n)
    cats2 = Reference(ws, min_col=1, min_row=dt2_row + 1, max_row=dt2_row + n)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats2)
    ws.add_chart(chart2, "R1")

    # ── Grafiek 3: Liquiditeitsratio's (staaf) ───────────────────────────────
    chart3 = BarChart()
    chart3.type = "col"
    chart3.grouping = "clustered"
    chart3.title = "Liquiditeitsratio's"
    chart3.y_axis.title = "Ratio"
    chart3.x_axis.title = "Jaar"
    chart3.style = 10
    chart3.width = 18
    chart3.height = 12

    data_ref3 = Reference(ws, min_col=2, max_col=4,
                          min_row=dt3_row, max_row=dt3_row + n)
    cats3 = Reference(ws, min_col=1, min_row=dt3_row + 1, max_row=dt3_row + n)
    chart3.add_data(data_ref3, titles_from_data=True)
    chart3.set_categories(cats3)
    ws.add_chart(chart3, "G23")

    # ── Grafiek 4: Solvabiliteitsratio's (lijn) ──────────────────────────────
    chart4 = LineChart()
    chart4.title = "Solvabiliteitsratio's"
    chart4.y_axis.title = "Ratio / %"
    chart4.x_axis.title = "Jaar"
    chart4.style = 10
    chart4.width = 18
    chart4.height = 12

    data_ref4 = Reference(ws, min_col=2, max_col=4,
                          min_row=dt4_row, max_row=dt4_row + n)
    cats4 = Reference(ws, min_col=1, min_row=dt4_row + 1, max_row=dt4_row + n)
    chart4.add_data(data_ref4, titles_from_data=True)
    chart4.set_categories(cats4)
    ws.add_chart(chart4, "R23")

    # ── Grafiek 5: Kasstromen (staaf) ────────────────────────────────────────
    chart5 = BarChart()
    chart5.type = "col"
    chart5.grouping = "clustered"
    chart5.title = f"Kasstromen ({unit_label})"
    chart5.y_axis.title = unit_label
    chart5.x_axis.title = "Jaar"
    chart5.style = 10
    chart5.width = 18
    chart5.height = 12

    data_ref5 = Reference(ws, min_col=2, max_col=4,
                          min_row=dt5_row, max_row=dt5_row + n)
    cats5 = Reference(ws, min_col=1, min_row=dt5_row + 1, max_row=dt5_row + n)
    chart5.add_data(data_ref5, titles_from_data=True)
    chart5.set_categories(cats5)
    ws.add_chart(chart5, "G45")
