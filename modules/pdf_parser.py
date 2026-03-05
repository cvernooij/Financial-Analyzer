"""
pdf_parser.py – Verbeterde PDF-parser voor complexe financiële jaarverslagen.

Drie extractiestrategieën worden gecombineerd:
  1. Word-positie clustering  – reconstrueert tabellen via x/y-coördinaten
  2. Tabelextractie           – pdfplumber's ingebouwde detectie (alle tabellen)
  3. Tekst-regelanalyse       – regex op ruwe tekst als fallback

Alle resultaten worden gemergd: per veld wint de meest gevulde versie.
"""

import re
from collections import defaultdict

# ─── Constanten ──────────────────────────────────────────────────────────────
YEAR_RE          = re.compile(r"\b(20\d{2})\b")
VALID_YEARS      = set(range(2010, 2030))
ROW_TOLERANCE    = 4    # max y-afstand (pt) om woorden in één rij te groeperen
COL_TOLERANCE    = 55   # max x-afstand (pt) om waarde aan jaar te koppelen
MIN_QUALITY      = 3    # minimum non-null velden voor geldig resultaat

# ─── Veld-trefwoorden ────────────────────────────────────────────────────────
FIELDS: dict[str, list[str]] = {
    "revenue": [
        "revenue", "revenues", "turnover", "net revenue", "total revenue",
        "net sales", "sales", "omzet", "total net revenue", "gross revenue",
        "total sales", "total income", "gross sales",
    ],
    "cogs": [
        "cost of goods sold", "cost of sales", "cost of revenue",
        "cost of products sold", "costprijs", "cost of products",
        "cost of merchandise", "cost of trade goods",
    ],
    "gross_profit": [
        "gross profit", "gross margin", "brutowinst", "gross income",
    ],
    "operating_income": [
        "operating profit", "operating income", "ebit",
        "profit from operations", "operating result", "income from operations",
        "profit before interest and tax", "results from operating activities",
        "operating profit/(loss)", "trading profit", "operating earnings",
        "profit/(loss) from operations",
    ],
    "ebitda": [
        "ebitda", "adjusted ebitda", "underlying ebitda", "normalised ebitda",
    ],
    "net_income": [
        "net income", "net profit", "profit for the year", "profit for the period",
        "net earnings", "profit after tax", "nettoresultaat",
        "profit/(loss) for the year", "profit / (loss) for the year",
        "profit attributable to shareholders", "net profit for the year",
        "profit for financial year", "net profit/(loss)",
        "profit after taxation", "net result",
    ],
    "interest_expense": [
        "interest expense", "finance costs", "interest costs",
        "net interest", "finance charges", "interest payable", "rentelasten",
        "net finance costs", "finance income and costs", "net financing costs",
        "interest and finance charges",
    ],
    "depreciation": [
        "depreciation", "amortisation", "amortization",
        "depreciation and amortisation", "d&a", "afschrijvingen",
        "depreciation, amortisation", "depreciation & amortisation",
        "depreciation and amortization",
    ],
    "pretax_income": [
        "profit before tax", "profit before taxation", "pre-tax profit",
        "income before tax", "earnings before tax", "ebt",
        "resultaat voor belasting", "profit before income tax",
        "profit/(loss) before tax", "profit before income taxes",
    ],
    "tax": [
        "income tax", "tax expense", "taxation", "tax charge",
        "belastingen", "income taxes", "tax on profit", "income tax expense",
    ],
    "total_assets": [
        "total assets", "totaal activa", "balanstotaal", "assets total",
        "total assets employed", "total assets and liabilities",
    ],
    "current_assets": [
        "current assets", "total current assets", "vlottende activa",
    ],
    "cash": [
        "cash and cash equivalents", "cash and equivalents", "liquide middelen",
        "cash at bank", "cash and bank balances", "cash and short-term investments",
        "cash and cash equivalents at end", "cash and cash equivalents at year",
        "cash, cash equivalents",
    ],
    "inventory": [
        "inventories", "inventory", "stock", "voorraden", "trade inventories",
        "finished goods", "merchandise",
    ],
    "receivables": [
        "trade receivables", "trade and other receivables",
        "accounts receivable", "handelsvorderingen", "net receivables",
        "trade debtors",
    ],
    "total_liabilities": [
        "total liabilities", "totaal vreemd vermogen", "liabilities total",
        "total liabilities and equity",
    ],
    "current_liabilities": [
        "current liabilities", "total current liabilities", "kortlopende schulden",
    ],
    "total_debt": [
        "total debt", "total borrowings", "totale schuld",
        "borrowings", "loans and borrowings", "total financial debt",
        "net debt", "total loans",
    ],
    "long_term_debt": [
        "long-term debt", "long term debt", "non-current borrowings",
        "langlopende schuld", "non-current debt", "long-term borrowings",
    ],
    "equity": [
        "total equity", "shareholders' equity", "stockholders' equity",
        "shareholders equity", "total shareholders equity",
        "eigen vermogen", "equity attributable", "net assets",
        "total equity attributable to", "total shareholders' equity",
        "equity attributable to shareholders",
        "equity attributable to equity holders",
    ],
    "operating_cf": [
        "cash flows from operating activities", "operating cash flow",
        "cash generated from operations", "net cash from operating activities",
        "net cash generated from operating", "kasstroom bedrijfsactiviteiten",
        "cash inflow from operations", "net cash inflow from operating",
        "operating activities",
    ],
    "investing_cf": [
        "cash flows from investing activities", "investing cash flow",
        "net cash used in investing activities", "net cash from investing",
        "kasstroom investeringsactiviteiten", "investing activities",
        "net cash outflow from investing",
    ],
    "financing_cf": [
        "cash flows from financing activities", "financing cash flow",
        "net cash from financing activities", "net cash used in financing",
        "kasstroom financieringsactiviteiten", "financing activities",
        "net cash outflow from financing",
    ],
    "capex": [
        "capital expenditure", "capex", "purchase of property",
        "purchases of property, plant", "acquisition of property",
        "purchase of property, plant and equipment", "investeringen",
        "capital expenditures", "purchases of fixed assets",
        "purchase of tangible", "additions to property",
        "purchase of right-of-use",
    ],
    "free_cf": ["free cash flow", "vrije kasstroom"],
}


# ─── Hoofdfunctie ─────────────────────────────────────────────────────────────

def parse_pdf(path: str) -> dict | None:
    """
    Extraheert financiële data uit een PDF-jaarverslag.
    Combineert drie strategieën voor maximale dekking.
    Retourneert None als de kwaliteitsscore te laag is.
    """
    try:
        import pdfplumber
    except ImportError:
        raise ValueError("pdfplumber is niet geïnstalleerd.")

    with pdfplumber.open(path) as pdf:
        pages = list(pdf.pages)

        page_words = [
            (i, page.extract_words(x_tolerance=3, y_tolerance=3,
                                   keep_blank_chars=False) or [])
            for i, page in enumerate(pages)
        ]
        page_text = [
            (i, page.extract_text(x_tolerance=3, y_tolerance=3) or "")
            for i, page in enumerate(pages)
        ]

        # Bepaal dominante jaren op basis van de volledige tekst en gebruik
        # als filter in alle strategieën (voorkomt dat toekomstige jaren zoals
        # duurzaamheidsdoelen de financiële kolommen verdringen).
        full_text = "\n".join(t for _, t in page_text)
        allowed_years = set(_doc_years(full_text)) or None

        r_words  = _strategy_words(page_words, allowed_years)
        r_tables = _strategy_tables(pages, allowed_years)
        r_text   = _strategy_text(page_text)

    candidates = [r for r in [r_words, r_tables, r_text] if r]
    if not candidates:
        return None

    merged = _merge_all(candidates)
    return merged if _quality_score(merged) >= MIN_QUALITY else None


# ─── Strategie 1: Word-positie clustering ─────────────────────────────────────

def _strategy_words(page_words: list, allowed_years: set | None = None) -> dict | None:
    """
    Reconstrueert tabellen via x/y-coördinaten van woorden.
    Werkt uitstekend voor complex opgemaakte PDFs.
    """
    all_extracted: dict[str, list] = {}
    doc_years: list[int] | None = None

    for _page_num, words in page_words:
        if len(words) < 6:
            continue

        rows = _cluster_rows(words)
        if len(rows) < 3:
            continue

        year_info = _find_year_row(rows, allowed_years)
        if not year_info:
            continue

        yr_row_idx, year_cols = year_info   # year_cols: [(year, center_x)]

        if doc_years is None:
            doc_years = [yr for yr, _ in year_cols]

        # Grens label/waarde = net links van de eerste jaarkolom
        label_boundary = min(x for _, x in year_cols) - 5

        for row in rows[yr_row_idx + 1:]:
            label_words = [w for w in row if w["x1"] <= label_boundary + 10]
            value_words = [w for w in row if w["x0"] > label_boundary - 10]

            if not label_words:
                continue

            label = _clean(" ".join(w["text"] for w in label_words))
            field = _match(label)
            if not field:
                continue

            values = []
            for _, yr_x in year_cols:
                best_val, best_dist = None, COL_TOLERANCE
                for w in value_words:
                    dist = abs((w["x0"] + w["x1"]) / 2 - yr_x)
                    if dist < best_dist:
                        v = _num(w["text"])
                        if v is not None:
                            best_val, best_dist = v, dist
                values.append(best_val)

            _update(all_extracted, field, values)

    if not all_extracted or doc_years is None:
        return None
    return _build(all_extracted, doc_years)


# ─── Strategie 2: Tabelextractie (alle tabellen) ──────────────────────────────

def _strategy_tables(pages: list, allowed_years: set | None = None) -> dict | None:
    """
    Verwerkt ALLE pdfplumber-tabellen op elke pagina.
    Combineert resultaten van IS, BS en CF (zelfs als in aparte tabellen).
    """
    all_extracted: dict[str, list] = {}
    doc_years: list[int] | None = None

    table_settings = [
        {"vertical_strategy": "lines",  "horizontal_strategy": "lines"},
        {"vertical_strategy": "text",   "horizontal_strategy": "text"},
        {"vertical_strategy": "lines",  "horizontal_strategy": "text"},
        {"vertical_strategy": "text",   "horizontal_strategy": "lines"},
        {},
    ]

    for page in pages:
        tables_found = []
        for settings in table_settings:
            try:
                tbls = page.find_tables(table_settings=settings) if settings else page.find_tables()
                if tbls:
                    tables_found = tbls
                    break
            except Exception:
                continue

        for tbl_obj in tables_found:
            try:
                rows = tbl_obj.extract()
            except Exception:
                continue
            if not rows or len(rows) < 3:
                continue

            years, col_map = _years_from_table(rows, allowed_years)
            if len(years) < 2:
                continue

            if doc_years is None:
                doc_years = years

            # Verwerk ALLE rijen van ELKE tabel
            for row in rows:
                if not row:
                    continue
                label = _clean(str(row[0] or ""))
                if len(label) < 3:
                    continue
                field = _match(label)
                if not field:
                    continue

                values = []
                for yr in years:
                    ci = col_map.get(yr)
                    cell = str(row[ci] or "") if ci is not None and ci < len(row) else ""
                    values.append(_num(cell))

                _update(all_extracted, field, values)

    if not all_extracted or doc_years is None:
        return None
    return _build(all_extracted, doc_years)


# ─── Strategie 3: Tekst-regelanalyse ──────────────────────────────────────────

def _strategy_text(page_text: list) -> dict | None:
    """
    Scant ruwe tekstregels met regex.
    Vangt data op die door tabel/word-strategieën gemist wordt.
    """
    full_text = "\n".join(t for _, t in page_text)
    doc_years = _doc_years(full_text)
    if len(doc_years) < 2:
        return None

    n = len(doc_years)
    all_extracted: dict[str, list] = {}

    # Getal-patroon: ook negatief-in-haakjes, streepjes als nul
    num_pat = r"(?:\([\d,\.\s]+\)|[-−–][\d,\.]+|[\d,\.]+)"

    for _, text in page_text:
        lines = text.split("\n")
        for line in lines:
            line = line.strip()
            if len(line) < 5:
                continue

            # Sla voetnoot-regels over
            if re.match(r"^\d+\s+[A-Z]", line) or re.match(r"^Note\s+\d", line, re.I):
                continue

            nums_found = re.findall(num_pat, line)
            if len(nums_found) < 2:
                continue

            # Label = alles vóór het eerste getal
            first = re.search(num_pat, line)
            if not first:
                continue
            label = _clean(line[: first.start()])
            if len(label) < 3:
                continue

            field = _match(label)
            if not field:
                continue

            values = [_num(v) for v in nums_found[:n]]
            while len(values) < n:
                values.append(None)

            _update(all_extracted, field, values[:n])

    if not all_extracted:
        return None
    return _build(all_extracted, doc_years)


# ─── Hulpfuncties ─────────────────────────────────────────────────────────────

def _cluster_rows(words: list) -> list[list]:
    """Groepeert woorden in rijen via y-positie (top)."""
    if not words:
        return []
    # Kwantiseer top op ROW_TOLERANCE om micro-variaties te negeren
    by_row: dict[int, list] = defaultdict(list)
    for w in words:
        key = round(w["top"] / ROW_TOLERANCE)
        by_row[key].append(w)
    rows = [
        sorted(v, key=lambda w: w["x0"])
        for k, v in sorted(by_row.items())
    ]
    return rows


def _find_year_row(rows: list, allowed_years: set | None = None) -> tuple | None:
    """Zoekt een rij met ≥2 geldige jaren. Geeft (index, [(year, center_x)]) terug."""
    for i, row in enumerate(rows):
        years_found = []
        for w in row:
            m = YEAR_RE.search(w["text"])
            if m:
                yr = int(m.group(1))
                if yr in VALID_YEARS and (allowed_years is None or yr in allowed_years):
                    cx = (w["x0"] + w["x1"]) / 2
                    years_found.append((yr, cx))
        if len(years_found) >= 2:
            years_found.sort(key=lambda x: x[0])
            return i, years_found[-4:]    # max 4 meest recente jaren
    return None


def _years_from_table(rows: list, allowed_years: set | None = None) -> tuple[list, dict]:
    """Detecteert jaren in de eerste 3 rijen van een tabel."""
    year_cols: dict[int, int] = {}   # year → col_index
    for row in rows[:3]:
        if not row:
            continue
        for ci, cell in enumerate(row):
            if not cell:
                continue
            m = YEAR_RE.search(str(cell))
            if m:
                yr = int(m.group(1))
                if yr in VALID_YEARS and (allowed_years is None or yr in allowed_years) and yr not in year_cols:
                    year_cols[yr] = ci
    if not year_cols:
        return [], {}
    # Neem max 4 meest recente jaren
    items = sorted(year_cols.items(), key=lambda x: x[0])[-4:]
    years   = [yr for yr, _ in items]
    col_map = {yr: ci for yr, ci in items}
    return years, col_map


def _doc_years(text: str) -> list[int]:
    """
    Bepaalt de dominante financiële jaren in het document via frequentie.
    Negeert toekomstige jaren (duurzaamheidsdoelen, plannen) door:
      1. Alleen jaren ≤ huidig jaar te accepteren.
      2. De 4 meest frequente jaren te nemen binnen een venster van 5 jaar
         rondom het meest genoemde jaar.
    """
    import datetime
    max_year = datetime.date.today().year
    counts: dict[int, int] = defaultdict(int)
    for m in YEAR_RE.finditer(text):
        yr = int(m.group(1))
        if yr in VALID_YEARS and yr <= max_year:
            counts[yr] += 1
    # Sorteer op frequentie (meest voorkomend eerst)
    ranked = sorted(
        ((yr, cnt) for yr, cnt in counts.items() if cnt >= 3),
        key=lambda x: -x[1],
    )
    if not ranked:
        return []
    # Neem jaren binnen 5 jaar van het meest genoemde jaar
    top_yr = ranked[0][0]
    in_window = [yr for yr, _ in ranked if abs(yr - top_yr) <= 5]
    return sorted(in_window[:4])


def _clean(label: str) -> str:
    """Verwijdert voetnootmarkers en overbodige witruimte."""
    label = re.sub(r"[*†‡§¹²³⁴⁵⁶⁷⁸⁹⁰ᵃᵇᶜ\u00b9\u00b2\u00b3]", "", label)
    label = re.sub(r"\s+", " ", label)
    label = re.sub(r"[_\-]{3,}", "", label)
    return label.strip().lower()


def _match(label: str) -> str | None:
    """Koppelt een label aan een financieel veld via keyword-matching."""
    if not label or len(label) < 3:
        return None
    best_field, best_score = None, 0
    for field, keywords in FIELDS.items():
        for kw in keywords:
            if kw in label:
                score = len(kw)
                if label == kw:
                    score += 200
                elif label.startswith(kw):
                    score += 30
                if score > best_score:
                    best_score, best_field = score, field
    return best_field if best_score >= 4 else None


def _num(s: str) -> float | None:
    """
    Parseert financieel getal uit diverse formaten:
    • "1,234.5"   → 1234.5
    • "(1,234.5)" → -1234.5   (negatief tussen haakjes)
    • "1.234,5"   → 1234.5    (Europees)
    • "£1,234"    → 1234.0
    • "-"  / "–"  → 0.0       (nul/streepje)
    """
    if not s:
        return None
    s = str(s).strip()

    # Verwijder valutasymbolen
    s = re.sub(r"[£€$¥₹\u20ac\xa3\xa5]", "", s)
    # Verwijder voetnootmarkers
    s = re.sub(r"[*†‡§¹²³⁴⁵ᵃᵇᶜ]", "", s)
    # Niet-brekende spatie + gewone spaties
    s = s.replace("\xa0", "").replace(" ", "")
    # Eenheidssuffixen verwijderen (m, k, bn)
    s = re.sub(r"(?<=[0-9])[mk]$", "", s, flags=re.IGNORECASE)
    s = s.strip()

    if not s:
        return None

    # Streepje als nul
    if s in ("-", "–", "—", "−"):
        return 0.0

    # Negatief: haakjes
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1].strip()

    # Negatief: min-tekens (incl. Unicode)
    elif re.match(r"^[-−–—]", s):
        negative = True
        s = re.sub(r"^[-−–—]+", "", s).strip()

    if not s:
        return None

    dots   = s.count(".")
    commas = s.count(",")

    try:
        if dots == 0 and commas == 0:
            val = float(s)
        elif dots == 1 and commas == 0:
            val = float(s)                          # 1234.5
        elif dots == 0 and commas == 1:
            after = s.split(",")[1]
            # ≥3 cijfers na komma → duizendtal-scheider
            val = float(s.replace(",", "")) if len(after) >= 3 \
                  else float(s.replace(",", "."))
        elif dots > 1 and commas == 0:
            val = float(s.replace(".", ""))         # 1.234.567 (Europees)
        elif commas > 1 and dots == 0:
            val = float(s.replace(",", ""))         # 1,234,567 (Amerikaans)
        else:
            # Gemengd: degene die het verst rechts staat is de decimaalscheider
            if s.rfind(".") > s.rfind(","):
                val = float(s.replace(",", ""))     # 1,234.5
            else:
                val = float(s.replace(".", "").replace(",", "."))  # 1.234,5
    except (ValueError, IndexError):
        return None

    # Onrealistische waarden negeren
    if abs(val) > 1e15 or (val != 0 and abs(val) < 1e-6):
        return None

    return -val if negative else val


def _update(store: dict, field: str, values: list):
    """Slaat waarden op; overschrijft alleen als er meer non-null waarden zijn."""
    if field not in store or _filled(values) > _filled(store[field]):
        store[field] = values


def _filled(lst: list) -> int:
    return sum(1 for v in lst if v is not None)


def _build(extracted: dict, years: list) -> dict:
    """Bouwt het standaard data-dict op uit de geëxtraheerde velden."""
    n = len(years)

    def get(field):
        vals = extracted.get(field, [None] * n)
        if len(vals) < n:
            vals = list(vals) + [None] * (n - len(vals))
        return vals[:n]

    return {
        "company":  "Geïmporteerd uit PDF",
        "ticker":   "N/A",
        "currency": "EUR",
        "years":    years,
        "income_statement": {
            "revenue":          get("revenue"),
            "cogs":             get("cogs"),
            "gross_profit":     get("gross_profit"),
            "operating_income": get("operating_income"),
            "ebitda":           get("ebitda"),
            "interest_expense": get("interest_expense"),
            "pretax_income":    get("pretax_income"),
            "tax":              get("tax"),
            "net_income":       get("net_income"),
            "depreciation":     get("depreciation"),
        },
        "balance_sheet": {
            "total_assets":        get("total_assets"),
            "current_assets":      get("current_assets"),
            "cash":                get("cash"),
            "inventory":           get("inventory"),
            "receivables":         get("receivables"),
            "total_liabilities":   get("total_liabilities"),
            "current_liabilities": get("current_liabilities"),
            "total_debt":          get("total_debt"),
            "long_term_debt":      get("long_term_debt"),
            "equity":              get("equity"),
        },
        "cash_flow": {
            "operating_cf": get("operating_cf"),
            "investing_cf": get("investing_cf"),
            "financing_cf": get("financing_cf"),
            "capex":        get("capex"),
            "free_cf":      get("free_cf"),
        },
    }


def _merge_all(results: list) -> dict:
    """
    Samenvoegt resultaten van alle strategieën.
    Per veld en per jaar wint de eerste non-null waarde.
    Gebruikt de jaren van het hoogst scorende resultaat.
    """
    best = max(results, key=_quality_score)
    years = best["years"]
    n = len(years)

    cats = ["income_statement", "balance_sheet", "cash_flow"]
    merged: dict[str, dict] = {cat: {} for cat in cats}

    for result in results:
        for cat in cats:
            for field, vals in result.get(cat, {}).items():
                if field not in merged[cat]:
                    merged[cat][field] = [None] * n
                for i in range(min(n, len(vals))):
                    if merged[cat][field][i] is None and vals[i] is not None:
                        merged[cat][field][i] = vals[i]

    flat = {}
    for cat in cats:
        flat.update(merged[cat])

    return _build(flat, years)


def _quality_score(result: dict | None) -> int:
    """Kwaliteitsscore = gewogen som van non-null waarden voor sleutelvelden."""
    if not result:
        return 0
    weights = {
        "revenue": 4, "net_income": 4, "gross_profit": 3,
        "total_assets": 3, "equity": 3, "operating_cf": 3,
        "operating_income": 2, "current_assets": 2,
    }
    score = 0
    for cat in ["income_statement", "balance_sheet", "cash_flow"]:
        for field, vals in result.get(cat, {}).items():
            w = weights.get(field, 1)
            score += sum(w for v in vals if v is not None)
    return score
