"""
manual_import.py - Handmatige invoer via Excel-sjabloon, PDF of directe invoer.
"""

import os


# ─── Rijposities in het sjabloon ────────────────────────────────────────────
IS_ROWS = {
    "revenue":          3,
    "cogs":             4,
    "gross_profit":     5,
    "operating_income": 6,
    "ebitda":           7,
    "interest_expense": 8,
    "pretax_income":    9,
    "tax":              10,
    "net_income":       11,
    "depreciation":     12,
}

BS_ROWS = {
    "total_assets":        3,
    "current_assets":      4,
    "cash":                5,
    "inventory":           6,
    "receivables":         7,
    "total_liabilities":   8,
    "current_liabilities": 9,
    "total_debt":          10,
    "long_term_debt":      11,
    "equity":              12,
}

CF_ROWS = {
    "operating_cf": 3,
    "investing_cf": 4,
    "financing_cf": 5,
    "capex":        6,
    "free_cf":      7,
}

IS_LABELS = [
    "Omzet (Revenue)",
    "Kostprijs verkopen (COGS)",
    "Brutowinst (Gross Profit)",
    "Bedrijfsresultaat (EBIT / Operating Income)",
    "EBITDA",
    "Rentelasten (Interest Expense)",
    "Resultaat voor belasting (Pretax Income)",
    "Belastingen (Tax)",
    "Nettoresultaat (Net Income)",
    "Afschrijvingen (Depreciation & Amortization)",
]

BS_LABELS = [
    "Totaal activa (Total Assets)",
    "Vlottende activa (Current Assets)",
    "Liquide middelen (Cash & Equivalents)",
    "Voorraden (Inventory)",
    "Handelsvorderingen (Receivables)",
    "Totaal vreemd vermogen (Total Liabilities)",
    "Kortlopende schulden (Current Liabilities)",
    "Totale schuld (Total Debt)",
    "Langlopende schuld (Long-term Debt)",
    "Eigen vermogen (Equity / Shareholders Equity)",
]

CF_LABELS = [
    "Kasstroom bedrijfsactiviteiten (Operating CF)",
    "Kasstroom investeringsactiviteiten (Investing CF)",
    "Kasstroom financieringsactiviteiten (Financing CF)",
    "Investeringen (Capital Expenditure / CapEx)  [negatief]",
    "Vrije kasstroom (Free Cash Flow)",
]


# ─── Sjabloon aanmaken ───────────────────────────────────────────────────────

def create_template(output_path: str):
    """Maak een invulbaar Excel-sjabloon aan voor handmatige invoer."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()

    # ── Info-tabblad ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Info"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 45

    _hdr_style(ws, "A1", "BEDRIJFSINFORMATIE")
    ws.merge_cells("A1:B1")

    info_rows = [
        ("Bedrijfsnaam", ""),
        ("Ticker (optioneel)", ""),
        ("Valuta", "EUR"),
    ]
    for r, (lbl, val) in enumerate(info_rows, 2):
        ws.cell(r, 1, lbl).font = Font(bold=True)
        c = ws.cell(r, 2, val)
        c.fill = PatternFill("solid", fgColor="FFFACD")

    ws.cell(6, 1, "INSTRUCTIES").font = Font(bold=True, size=12)
    instrs = [
        "1. Vul bovenstaande bedrijfsinformatie in.",
        "2. Ga naar elk tabblad en vul de gele cellen in.",
        "3. Alle bedragen in de BASISVALUTA (geen duizendtallen).",
        "4. CapEx invullen als NEGATIEF getal (bijv. -5000000).",
        "5. Laat een cel leeg als de data niet beschikbaar is.",
        "6. Pas de jarenrij (rij 2) aan als jij andere jaren hebt.",
    ]
    for i, txt in enumerate(instrs, 7):
        ws.cell(i, 1, txt)

    # ── Financiële tabbladen ──────────────────────────────────────────────
    ws_is = wb.create_sheet("Winst_Verlies")
    _build_template_sheet(ws_is, "WINST & VERLIESREKENING", IS_LABELS)

    ws_bs = wb.create_sheet("Balans")
    _build_template_sheet(ws_bs, "BALANS", BS_LABELS)

    ws_cf = wb.create_sheet("Cashflow")
    _build_template_sheet(ws_cf, "KASSTROOMOVERZICHT", CF_LABELS)

    wb.save(output_path)


def _hdr_style(ws, cell_ref, value):
    from openpyxl.styles import Font, PatternFill, Alignment
    c = ws[cell_ref]
    c.value = value
    c.font = Font(bold=True, color="FFFFFF", size=13)
    c.fill = PatternFill("solid", fgColor="1F3864")
    c.alignment = Alignment(horizontal="center", vertical="center")
    return c


def _build_template_sheet(ws, title: str, labels: list):
    from openpyxl.styles import Font, PatternFill, Alignment

    default_years = [2020, 2021, 2022, 2023]
    yellow = PatternFill("solid", fgColor="FFFACD")
    col_hdr_fill = PatternFill("solid", fgColor="2E5EA3")

    # Titel
    ws.merge_cells("A1:E1")
    _hdr_style(ws, "A1", title)
    ws.row_dimensions[1].height = 22

    # Kolomkoppen: jaar
    ws.cell(2, 1, "Omschrijving").font = Font(bold=True, color="FFFFFF")
    ws.cell(2, 1).fill = col_hdr_fill
    ws.cell(2, 1).alignment = Alignment(horizontal="left")
    for col, yr in enumerate(default_years, 2):
        c = ws.cell(2, col, yr)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = col_hdr_fill
        c.alignment = Alignment(horizontal="center")

    # Data-rijen
    for row_i, lbl in enumerate(labels, 3):
        ws.cell(row_i, 1, lbl).font = Font(bold=False)
        for col in range(2, 6):
            c = ws.cell(row_i, col)
            c.fill = yellow
            c.number_format = "#,##0"

    # Kolombreedtes
    ws.column_dimensions["A"].width = 50
    for col_ltr in ["B", "C", "D", "E"]:
        ws.column_dimensions[col_ltr].width = 18


# ─── Excel importeren ────────────────────────────────────────────────────────

def import_excel(path: str) -> dict:
    """Importeer financiële data uit een Excel-bestand (eigen sjabloon of generiek)."""
    from openpyxl import load_workbook

    print(f"\n  Excel-bestand laden: {os.path.basename(path)}")
    wb = load_workbook(path, data_only=True)

    if "Info" in wb.sheetnames and "Winst_Verlies" in wb.sheetnames:
        return _read_template(wb)
    else:
        print("  Geen sjabloonformaat herkend. Probeer generiek te lezen...")
        return _read_generic_excel(wb)


def _read_template(wb) -> dict:
    """Lees ons eigen sjabloonformaat."""
    ws_info = wb["Info"]
    company = ws_info["B2"].value or "Onbekend bedrijf"
    ticker_val = ws_info["B3"].value or str(company)
    currency = ws_info["B4"].value or "EUR"

    ws_is = wb["Winst_Verlies"]
    # Jaren uit rij 2, kolommen B-E
    years = []
    for col in range(2, 6):
        v = ws_is.cell(2, col).value
        if v is not None:
            try:
                years.append(int(v))
            except (ValueError, TypeError):
                pass
    if not years:
        years = [2020, 2021, 2022, 2023]
    n = len(years)

    def read_sheet_rows(ws, row_map: dict) -> dict:
        result = {}
        for field, row_i in row_map.items():
            vals = []
            for col in range(2, 2 + n):
                raw = ws.cell(row_i, col).value
                vals.append(float(raw) if raw not in (None, "") else None)
            result[field] = vals
        return result

    ws_bs = wb.get("Balans") or wb.get("balans")
    ws_cf = wb.get("Cashflow") or wb.get("cashflow")

    return {
        "company": str(company),
        "ticker": str(ticker_val),
        "currency": str(currency),
        "years": years,
        "income_statement": read_sheet_rows(ws_is, IS_ROWS),
        "balance_sheet":    read_sheet_rows(ws_bs, BS_ROWS) if ws_bs else _empty_cat(BS_ROWS, n),
        "cash_flow":        read_sheet_rows(ws_cf, CF_ROWS) if ws_cf else _empty_cat(CF_ROWS, n),
    }


def _empty_cat(row_map: dict, n: int) -> dict:
    return {field: [None] * n for field in row_map}


def _read_generic_excel(wb) -> dict:
    """Beste-poging om een willekeurig Excel-bestand te lezen (eerste sheet)."""
    import pandas as pd

    sheet = wb.worksheets[0]
    print(f"  Tabbladen gevonden: {wb.sheetnames}")
    print("  Generieke import: verwacht een tabel met rijen = posten, kolommen = jaren.")

    # Lees alle waarden
    rows = list(sheet.values)
    if not rows:
        raise ValueError("Het Excel-bestand lijkt leeg te zijn.")

    # Eerste rij als headers (jaren)
    headers = [str(h) for h in rows[0]]
    data_rows = rows[1:]

    print(f"\n  Gevonden kolommen: {headers}")
    print(f"  Aantal rijen: {len(data_rows)}")
    print("\n  Dit formaat wordt niet volledig automatisch ondersteund.")
    print("  Gebruik het sjabloon (optie 3 in het menu) voor betrouwbaarste resultaten.")

    use_manual = input("\n  Doorgaan met handmatige invoer? (j/n): ").strip().lower()
    if use_manual == "j":
        return manual_entry()
    return None


# ─── PDF importeren ──────────────────────────────────────────────────────────

def import_pdf(path: str) -> dict:
    """Importeer financiële data uit een PDF jaarverslag (beste-poging)."""
    try:
        import pdfplumber
    except ImportError:
        print("  pdfplumber niet gevonden. Installeer met: pip install pdfplumber")
        return None

    print(f"\n  PDF analyseren: {os.path.basename(path)}")

    all_tables = []
    with pdfplumber.open(path) as pdf:
        total_pages = len(pdf.pages)
        print(f"  {total_pages} pagina's gevonden. Tabellen zoeken...")
        for page in pdf.pages:
            tbls = page.extract_tables()
            for tbl in (tbls or []):
                if len(tbl) >= 3 and len(tbl[0]) >= 2:
                    all_tables.append({"page": page.page_number, "data": tbl})

    print(f"  {len(all_tables)} tabellen gevonden.")

    if not all_tables:
        print("  Geen geschikte tabellen gevonden.")
        return _fallback_to_manual()

    # Toon tabellen met relevante zoekwoorden
    income_kws  = {"revenue", "omzet", "turnover", "sales", "income", "profit", "winst"}
    balance_kws = {"assets", "activa", "liabilities", "passiva", "equity", "balans"}
    cf_kws      = {"cash flow", "kasstroom", "operating", "investing", "financing"}

    def score_table(tbl, keywords):
        text = " ".join(
            str(cell).lower()
            for row in tbl["data"][:5]
            for cell in row
            if cell
        )
        return sum(1 for kw in keywords if kw in text)

    # Probeer tabellen automatisch te herkennen
    best_is  = max(all_tables, key=lambda t: score_table(t, income_kws),  default=None)
    best_bs  = max(all_tables, key=lambda t: score_table(t, balance_kws), default=None)
    best_cf  = max(all_tables, key=lambda t: score_table(t, cf_kws),      default=None)

    print("\n  Meest waarschijnlijke tabellen:")
    if best_is:
        print(f"  - Winst & Verlies: pagina {best_is['page']}")
        _print_table_preview(best_is["data"])
    if best_bs:
        print(f"  - Balans: pagina {best_bs['page']}")
        _print_table_preview(best_bs["data"])
    if best_cf:
        print(f"  - Cashflow: pagina {best_cf['page']}")
        _print_table_preview(best_cf["data"])

    print("\n  Automatische PDF-extractie is beperkt door wisselende opmaak van jaarverslagen.")
    print("  Voor nauwkeurige analyse raden we aan het Excel-sjabloon te gebruiken.")
    return _fallback_to_manual()


def _print_table_preview(table_data: list, max_rows: int = 4):
    for row in table_data[:max_rows]:
        cells = [str(c or "").strip()[:20] for c in row if c]
        if cells:
            print("    " + "  |  ".join(cells))


def _fallback_to_manual() -> dict:
    choice = input("\n  Doorgaan met handmatige invoer? (j/n): ").strip().lower()
    return manual_entry() if choice == "j" else None


# ─── Handmatige invoer ───────────────────────────────────────────────────────

def manual_entry() -> dict:
    """Interactieve handmatige invoer van financiële gegevens via de terminal."""
    print("\n" + "=" * 55)
    print("  HANDMATIGE INVOER")
    print("=" * 55)

    company  = input("Bedrijfsnaam: ").strip() or "Onbekend bedrijf"
    ticker   = input("Ticker (optioneel, Enter overslaan): ").strip() or company
    currency = input("Valuta (bijv. EUR, USD) [standaard: EUR]: ").strip() or "EUR"

    print("\nVoer de jaren in, gescheiden door spaties (bijv. 2020 2021 2022 2023):")
    while True:
        raw = input("Jaren: ").strip()
        try:
            years = [int(y) for y in raw.split()]
            if len(years) >= 2:
                break
            print("  Voer minimaal 2 jaren in.")
        except ValueError:
            print("  Ongeldige invoer. Gebruik bijv.: 2020 2021 2022 2023")

    n = len(years)
    print(f"\nBedragen invoeren in {currency} (volledig getal, bijv. 10500000).")
    print("Laat een cel leeg als de waarde niet bekend is.\n")

    def ask(label: str) -> list:
        """Vraag waarden voor elk jaar op."""
        vals = []
        for yr in years:
            while True:
                raw_val = input(f"  {label} ({yr}): ").strip().replace(",", ".")
                if raw_val == "":
                    vals.append(None)
                    break
                try:
                    vals.append(float(raw_val))
                    break
                except ValueError:
                    print("    Ongeldige waarde. Probeer opnieuw (bijv. 1500000).")
        return vals

    print("─" * 40)
    print("WINST & VERLIESREKENING")
    print("─" * 40)
    revenue          = ask("Omzet (Revenue)")
    cogs             = ask("Kostprijs verkopen (COGS)")
    gross_profit     = ask("Brutowinst (Gross Profit)")
    operating_income = ask("Bedrijfsresultaat (EBIT / Operating Income)")
    ebitda           = ask("EBITDA")
    interest_expense = ask("Rentelasten (Interest Expense)")
    pretax_income    = ask("Resultaat voor belasting (Pretax Income)")
    tax              = ask("Belastingen (Tax)")
    net_income       = ask("Nettoresultaat (Net Income)")
    depreciation     = ask("Afschrijvingen (Depreciation & Amortization)")

    print("\n" + "─" * 40)
    print("BALANS")
    print("─" * 40)
    total_assets       = ask("Totaal activa (Total Assets)")
    current_assets     = ask("Vlottende activa (Current Assets)")
    cash               = ask("Liquide middelen (Cash)")
    inventory          = ask("Voorraden (Inventory)")
    receivables        = ask("Handelsvorderingen (Receivables)")
    total_liabilities  = ask("Totaal vreemd vermogen (Total Liabilities)")
    current_liabilities= ask("Kortlopende schulden (Current Liabilities)")
    total_debt         = ask("Totale schuld (Total Debt)")
    long_term_debt     = ask("Langlopende schuld (Long-term Debt)")
    equity             = ask("Eigen vermogen (Equity)")

    print("\n" + "─" * 40)
    print("KASSTROOMOVERZICHT")
    print("─" * 40)
    operating_cf = ask("Kasstroom bedrijfsactiviteiten (Operating CF)")
    investing_cf = ask("Kasstroom investeringsactiviteiten (Investing CF)")
    financing_cf = ask("Kasstroom financieringsactiviteiten (Financing CF)")
    capex        = ask("Investeringen CapEx [negatief invoeren]")
    free_cf      = ask("Vrije kasstroom (Free Cash Flow)")

    return {
        "company":  company,
        "ticker":   ticker,
        "currency": currency,
        "years":    years,
        "income_statement": {
            "revenue":          revenue,
            "cogs":             cogs,
            "gross_profit":     gross_profit,
            "operating_income": operating_income,
            "ebitda":           ebitda,
            "interest_expense": interest_expense,
            "pretax_income":    pretax_income,
            "tax":              tax,
            "net_income":       net_income,
            "depreciation":     depreciation,
        },
        "balance_sheet": {
            "total_assets":        total_assets,
            "current_assets":      current_assets,
            "cash":                cash,
            "inventory":           inventory,
            "receivables":         receivables,
            "total_liabilities":   total_liabilities,
            "current_liabilities": current_liabilities,
            "total_debt":          total_debt,
            "long_term_debt":      long_term_debt,
            "equity":              equity,
        },
        "cash_flow": {
            "operating_cf": operating_cf,
            "investing_cf": investing_cf,
            "financing_cf": financing_cf,
            "capex":        capex,
            "free_cf":      free_cf,
        },
    }
