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

def create_excel_report(data: dict, analysis: dict, output_path: str):
    """Maak het volledige Excel-rapport aan en sla op."""
    wb = Workbook()

    scale, unit_label = analysis["scale"]

    _create_dashboard(wb, data, analysis, unit_label)
    ws_is = _create_income_statement(wb, data, analysis, scale, unit_label)
    ws_bs = _create_balance_sheet(wb, data, analysis, scale, unit_label)
    ws_cf = _create_cashflow(wb, data, analysis, scale, unit_label)
    _create_horizontal_analysis(wb, data, analysis)
    _create_vertical_analysis(wb, data, analysis)
    ws_rat = _create_ratio_analysis(wb, data, analysis)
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

def _create_dashboard(wb: Workbook, data: dict, analysis: dict, unit_label: str):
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
    ws["A1"] = f"  FINANCIEEL ANALYSE RAPPORT  –  {data['company'].upper()}"
    ws["A1"].font = Font(bold=True, color=C_HEADER_TXT, size=16)
    ws["A1"].fill = _fill(C_DARK_BLUE)
    ws["A1"].alignment = _align("left", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:H2")
    ws["A2"] = (
        f"  Ticker: {data['ticker']}   |   Valuta: {data['currency']}   |   "
        f"Bedragen {unit_label}   |   Gegenereerd op: {datetime.now():%d-%m-%Y %H:%M}"
    )
    ws["A2"].font = Font(italic=True, size=10, color="595959")
    ws["A2"].fill = _fill(C_GREY_LIGHT)
    ws["A2"].alignment = _align("left", "center")
    ws.row_dimensions[2].height = 16

    # ─ KPI-tabel
    _write_title(ws, 4, 1, "KERNCIJFERS", span_cols=5)

    headers = ["Metric"] + [str(y) for y in years]
    _write_col_headers(ws, 5, 1, headers)

    kpi_rows = [
        ("Omzet",               is_["revenue"],          "#,##0.0", False),
        ("Brutowinst",          is_["gross_profit"],      "#,##0.0", False),
        ("Bedrijfsresultaat",   is_["operating_income"],  "#,##0.0", False),
        ("Nettoresultaat",      is_["net_income"],        "#,##0.0", False),
        ("EBITDA",              is_["ebitda"],            "#,##0.0", False),
        ("Totaal activa",       bs["total_assets"],       "#,##0.0", False),
        ("Eigen vermogen",      bs["equity"],             "#,##0.0", False),
    ]

    for r_off, (lbl, vals, fmt, _) in enumerate(kpi_rows):
        row = 6 + r_off
        bg = C_GREY_LIGHT if r_off % 2 == 0 else C_WHITE
        _write_label(ws, row, 1, lbl, bg=bg)
        for c_off, v in enumerate(vals[:n]):
            _write_number(ws, row, 2 + c_off, _scale_val(v, scale), fmt, bg=bg)

    # ─ Ratio-samenvatting
    row_start = 6 + len(kpi_rows) + 2
    _write_title(ws, row_start, 1, "SLEUTELRATIO'S  (meest recente jaar)", span_cols=5)
    _write_col_headers(ws, row_start + 1, 1,
                       ["Ratio", "Waarde", "Benchmark", "Status"])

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
            status = "GOED" if good else "AANDACHT"
            s_c = ws.cell(row, 4, status)
            if good:
                s_c.font = Font(bold=True, size=10, color=C_DARK_GREEN)
                s_c.fill = _fill(C_LIGHT_GREEN)
            else:
                s_c.font = Font(bold=True, size=10, color=C_DARK_RED)
                s_c.fill = _fill(C_LIGHT_RED)
        else:
            s_c = ws.cell(row, 4, "n.b.")
            s_c.fill = _fill(bg)
        s_c.alignment = _align("center")
        s_c.border = THIN_BORDER


# ─── 2. Winst & Verlies ──────────────────────────────────────────────────────

def _create_income_statement(wb, data, analysis, scale, unit_label):
    ws = wb.create_sheet("Winst_Verlies")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    is_ = data["income_statement"]

    _set_col_widths(ws, {1: 38, **{i: 16 for i in range(2, 2 + n)}})

    _write_title(ws, 1, 1, f"WINST & VERLIESREKENING  –  {data['company']}", n + 1)
    ws["B2"] = f"Bedragen {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")

    _write_col_headers(ws, 3, 1, ["Omschrijving"] + [str(y) for y in years])

    rows = [
        ("Omzet (Revenue)",                    is_["revenue"],          True,  False),
        ("Kostprijs verkopen (COGS)",           is_["cogs"],             False, True),
        ("Brutowinst",                          is_["gross_profit"],     True,  False),
        ("",                                   None,                    False, False),
        ("Bedrijfsresultaat (EBIT)",            is_["operating_income"], True,  False),
        ("EBITDA",                              is_["ebitda"],           False, False),
        ("Rentelasten",                         is_["interest_expense"], False, True),
        ("Resultaat voor belasting",            is_["pretax_income"],    False, False),
        ("Belastingen",                         is_["tax"],              False, True),
        ("Nettoresultaat",                      is_["net_income"],       True,  False),
        ("",                                   None,                    False, False),
        ("Afschrijvingen (D&A)",               is_["depreciation"],     False, False),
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

def _create_balance_sheet(wb, data, analysis, scale, unit_label):
    ws = wb.create_sheet("Balans")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    bs = data["balance_sheet"]

    _set_col_widths(ws, {1: 38, **{i: 16 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1, f"BALANSOVERZICHT  –  {data['company']}", n + 1)
    ws["B2"] = f"Bedragen {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")
    _write_col_headers(ws, 3, 1, ["Omschrijving"] + [str(y) for y in years])

    sections = [
        ("ACTIVA",                              None,  True,  C_DARK_BLUE),
        ("Totaal activa",                       bs["total_assets"],       True,  C_LIGHT_BLUE),
        ("  Vlottende activa",                  bs["current_assets"],     False, C_GREY_LIGHT),
        ("    Liquide middelen",                bs["cash"],               False, C_WHITE),
        ("    Voorraden",                       bs["inventory"],          False, C_GREY_LIGHT),
        ("    Handelsvorderingen",              bs["receivables"],        False, C_WHITE),
        ("",                                   None,  False, C_WHITE),
        ("PASSIVA",                             None,  True,  C_DARK_BLUE),
        ("Totaal vreemd vermogen",              bs["total_liabilities"],  True,  C_LIGHT_BLUE),
        ("  Kortlopende schulden",              bs["current_liabilities"],False, C_GREY_LIGHT),
        ("  Totale schuld",                     bs["total_debt"],         False, C_WHITE),
        ("  Langlopende schuld",                bs["long_term_debt"],     False, C_GREY_LIGHT),
        ("Eigen vermogen",                      bs["equity"],             True,  C_LIGHT_BLUE),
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

def _create_cashflow(wb, data, analysis, scale, unit_label):
    ws = wb.create_sheet("Cashflow")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    cf = data["cash_flow"]

    _set_col_widths(ws, {1: 45, **{i: 16 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1, f"KASSTROOMOVERZICHT  –  {data['company']}", n + 1)
    ws["B2"] = f"Bedragen {unit_label}"
    ws["B2"].font = Font(italic=True, size=9, color="595959")
    _write_col_headers(ws, 3, 1, ["Omschrijving"] + [str(y) for y in years])

    rows = [
        ("Kasstroom bedrijfsactiviteiten",        cf["operating_cf"], True),
        ("Kasstroom investeringsactiviteiten",     cf["investing_cf"], False),
        ("Kasstroom financieringsactiviteiten",    cf["financing_cf"], False),
        ("",                                      None,               False),
        ("Investeringen (CapEx)",                 cf["capex"],        False),
        ("Vrije kasstroom (Free Cash Flow)",      cf["free_cf"],      True),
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

def _create_horizontal_analysis(wb, data, analysis):
    ws = wb.create_sheet("Horiz_Analyse")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    horiz = analysis["horizontal"]

    _set_col_widths(ws, {1: 42, **{i: 14 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1,
                 f"HORIZONTALE ANALYSE (jaar-op-jaar groei %)  –  {data['company']}",
                 n + 1)
    _write_col_headers(ws, 2, 1, ["Omschrijving"] + [str(y) for y in years])

    IS_ITEMS = [
        ("Omzet",             "income_statement", "revenue"),
        ("Brutowinst",        "income_statement", "gross_profit"),
        ("Bedrijfsresultaat", "income_statement", "operating_income"),
        ("EBITDA",            "income_statement", "ebitda"),
        ("Nettoresultaat",    "income_statement", "net_income"),
    ]
    BS_ITEMS = [
        ("Totaal activa",     "balance_sheet", "total_assets"),
        ("Eigen vermogen",    "balance_sheet", "equity"),
        ("Totale schuld",     "balance_sheet", "total_debt"),
    ]
    CF_ITEMS = [
        ("Operationele CF",   "cash_flow", "operating_cf"),
        ("Vrije kasstroom",   "cash_flow", "free_cf"),
    ]

    row = 3
    for section_title, items in [
        ("WINST & VERLIES",   IS_ITEMS),
        ("BALANS",            BS_ITEMS),
        ("CASHFLOW",          CF_ITEMS),
    ]:
        _write_title(ws, row, 1, f"  {section_title}", span_cols=n + 1,
                     bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
        row += 1
        for lbl, cat, field in items:
            vals = horiz.get(cat, {}).get(field, [None] * n)
            bg = C_GREY_LIGHT if row % 2 == 0 else C_WHITE
            _write_label(ws, row, 1, lbl, bg=bg)
            for c_off, v in enumerate(vals[:n]):
                _write_percent(ws, row, 2 + c_off, v, bg=bg, traffic_light=True)
            row += 1
        row += 1  # lege rij tussen secties


# ─── 6. Verticale analyse ────────────────────────────────────────────────────

def _create_vertical_analysis(wb, data, analysis):
    ws = wb.create_sheet("Vert_Analyse")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    vert = analysis["vertical"]

    _set_col_widths(ws, {1: 42, **{i: 14 for i in range(2, 2 + n)}})
    _write_title(ws, 1, 1,
                 f"VERTICALE ANALYSE (% van omzet)  –  {data['company']}",
                 n + 1)
    _write_col_headers(ws, 2, 1, ["Omschrijving"] + [str(y) for y in years])

    items = [
        ("WINST & VERLIES", [
            ("Omzet",             "income_statement", "revenue"),
            ("Kostprijs verkopen","income_statement", "cogs"),
            ("Brutowinst",        "income_statement", "gross_profit"),
            ("Bedrijfsresultaat", "income_statement", "operating_income"),
            ("EBITDA",            "income_statement", "ebitda"),
            ("Rentelasten",       "income_statement", "interest_expense"),
            ("Nettoresultaat",    "income_statement", "net_income"),
        ]),
        ("BALANS", [
            ("Totaal activa",     "balance_sheet", "total_assets"),
            ("Vlottende activa",  "balance_sheet", "current_assets"),
            ("Liquide middelen",  "balance_sheet", "cash"),
            ("Eigen vermogen",    "balance_sheet", "equity"),
            ("Totale schuld",     "balance_sheet", "total_debt"),
        ]),
        ("CASHFLOW", [
            ("Operationele CF",   "cash_flow", "operating_cf"),
            ("Vrije kasstroom",   "cash_flow", "free_cf"),
            ("CapEx",             "cash_flow", "capex"),
        ]),
    ]

    row = 3
    for section_title, section_items in items:
        _write_title(ws, row, 1, f"  {section_title}", span_cols=n + 1,
                     bg=C_MED_BLUE, fg=C_HEADER_TXT, size=11)
        row += 1
        for lbl, cat, field in section_items:
            vals = vert.get(cat, {}).get(field, [None] * n)
            bg = C_GREY_LIGHT if row % 2 == 0 else C_WHITE
            _write_label(ws, row, 1, lbl, bg=bg)
            for c_off, v in enumerate(vals[:n]):
                _write_percent(ws, row, 2 + c_off, v, bg=bg)
            row += 1
        row += 1


# ─── 7. Ratio-analyse ────────────────────────────────────────────────────────

def _create_ratio_analysis(wb, data, analysis):
    ws = wb.create_sheet("Ratio_Analyse")
    ws.sheet_view.showGridLines = False
    years = data["years"]
    n = len(years)
    rat = analysis["ratios"]

    _set_col_widths(ws, {1: 38, **{i: 14 for i in range(2, 2 + n)},
                         n + 2: 22, n + 3: 40})
    _write_title(ws, 1, 1, f"RATIO-ANALYSE  –  {data['company']}", n + 3)
    _write_col_headers(ws, 2, 1,
                       ["Ratio"] + [str(y) for y in years] + ["Benchmark", "Toelichting"])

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
