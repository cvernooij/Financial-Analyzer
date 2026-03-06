"""
analyzer.py - Financiële analyse: horizontaal, verticaal en ratio-analyse.
"""


CATEGORIES = ["income_statement", "balance_sheet", "cash_flow"]


def run_analysis(data: dict) -> dict:
    """Voer alle analyses uit en retourneer gecombineerd resultaat."""
    ratios = ratio_analysis(data)
    return {
        "horizontal":  horizontal_analysis(data),
        "vertical":    vertical_analysis(data),
        "ratios":      ratios,
        "scale":       _detect_scale(data),
        "commentary":  generate_commentary(data, ratios),
    }


# ─── Horizontale analyse ────────────────────────────────────────────────────

def horizontal_analysis(data: dict) -> dict:
    """
    Berekent jaar-op-jaar groei (%) voor alle posten.
    Eerste jaar heeft geen groeipercentage (None).
    """
    result = {}
    for cat in CATEGORIES:
        result[cat] = {}
        for field, values in data[cat].items():
            growth = [None]  # Eerste jaar: geen vergelijkingsbasis
            for i in range(1, len(values)):
                prev, curr = values[i - 1], values[i]
                if prev is not None and curr is not None and prev != 0:
                    pct = (curr - prev) / abs(prev) * 100
                    growth.append(round(pct, 2))
                else:
                    growth.append(None)
            result[cat][field] = growth
    return result


# ─── Verticale analyse ──────────────────────────────────────────────────────

def vertical_analysis(data: dict) -> dict:
    """
    Drukt alle posten uit als % van de omzet (Revenue).
    Balans- en cashflowposten worden ook uitgedrukt als % van omzet
    (common-size analyse).
    """
    revenue = data["income_statement"]["revenue"]
    result = {}
    for cat in CATEGORIES:
        result[cat] = {}
        for field, values in data[cat].items():
            pcts = []
            for i, v in enumerate(values):
                rev = revenue[i] if i < len(revenue) else None
                if v is not None and rev and rev != 0:
                    pcts.append(round(v / rev * 100, 2))
                else:
                    pcts.append(None)
            result[cat][field] = pcts
    return result


# ─── Ratio-analyse ──────────────────────────────────────────────────────────

def ratio_analysis(data: dict) -> dict:
    """
    Berekent liquiditeits-, rentabiliteits- en solvabiliteitsratio's
    voor elk beschikbaar jaar.
    """
    bs  = data["balance_sheet"]
    is_ = data["income_statement"]
    cf  = data["cash_flow"]
    n   = len(data["years"])

    def safe_div(num_list, den_list, scale=1.0) -> list:
        """Deel twee lijsten element voor element; None bij 0 of ontbrekend."""
        result = []
        for a, b in zip(num_list, den_list):
            if a is not None and b is not None and b != 0:
                result.append(round(a / b * scale, 4))
            else:
                result.append(None)
        return result

    def sub_lists(a_list, b_list) -> list:
        """Aftrekken van twee lijsten element voor element."""
        return [
            (a - b) if a is not None and b is not None else None
            for a, b in zip(a_list, b_list)
        ]

    def abs_list(lst) -> list:
        return [abs(v) if v is not None else None for v in lst]

    ratios = {}

    # ── Liquiditeit ─────────────────────────────────────────────────────────
    # Current Ratio = vlottende activa / kortlopende schulden
    ratios["current_ratio"] = safe_div(bs["current_assets"], bs["current_liabilities"])

    # Quick Ratio = (vlottende activa - voorraden) / kortlopende schulden
    quick_assets = sub_lists(bs["current_assets"], bs["inventory"])
    ratios["quick_ratio"] = safe_div(quick_assets, bs["current_liabilities"])

    # Cash Ratio = liquide middelen / kortlopende schulden
    ratios["cash_ratio"] = safe_div(bs["cash"], bs["current_liabilities"])

    # ── Rentabiliteit ────────────────────────────────────────────────────────
    # Marges (%)
    ratios["gross_margin"]     = safe_div(is_["gross_profit"],     is_["revenue"], 100)
    ratios["operating_margin"] = safe_div(is_["operating_income"], is_["revenue"], 100)
    ratios["net_margin"]       = safe_div(is_["net_income"],       is_["revenue"], 100)
    ratios["ebitda_margin"]    = safe_div(is_["ebitda"],           is_["revenue"], 100)

    # Return on Equity (ROE) = nettoresultaat / eigen vermogen × 100
    ratios["roe"] = safe_div(is_["net_income"], bs["equity"], 100)

    # Return on Assets (ROA) = nettoresultaat / totaal activa × 100
    ratios["roa"] = safe_div(is_["net_income"], bs["total_assets"], 100)

    # Return on Invested Capital (ROIC) = EBIT / (eigen vermogen + totale schuld) × 100
    invested_capital = [
        (e + d) if e is not None and d is not None else None
        for e, d in zip(bs["equity"], bs["total_debt"])
    ]
    ratios["roic"] = safe_div(is_["operating_income"], invested_capital, 100)

    # ── Solvabiliteit ────────────────────────────────────────────────────────
    # Debt/Equity = totale schuld / eigen vermogen
    ratios["debt_to_equity"] = safe_div(bs["total_debt"], bs["equity"])

    # Debt/Assets = totale schuld / totaal activa
    ratios["debt_to_assets"] = safe_div(bs["total_debt"], bs["total_assets"])

    # Equity Ratio (%) = eigen vermogen / totaal activa × 100
    ratios["equity_ratio"] = safe_div(bs["equity"], bs["total_assets"], 100)

    # Interest Coverage = EBIT / |rentelasten|
    abs_interest = abs_list(is_["interest_expense"])
    ratios["interest_coverage"] = safe_div(is_["operating_income"], abs_interest)

    # Netto schuld / EBITDA  (Netto schuld = totale schuld - cash)
    net_debt = sub_lists(bs["total_debt"], bs["cash"])
    ratios["net_debt_to_ebitda"] = safe_div(net_debt, is_["ebitda"])

    # ── Cashflow-ratio's ─────────────────────────────────────────────────────
    # FCF-marge (%) = vrije kasstroom / omzet × 100
    ratios["fcf_margin"] = safe_div(cf["free_cf"], is_["revenue"], 100)

    # Operating CF / Net Income (kwaliteit van winst)
    ratios["cf_to_net_income"] = safe_div(cf["operating_cf"], is_["net_income"])

    # Asset Turnover = omzet / totaal activa
    ratios["asset_turnover"] = safe_div(is_["revenue"], bs["total_assets"])

    return ratios


# ─── Automatisch commentaar ──────────────────────────────────────────────────

def generate_commentary(data: dict, ratios: dict) -> list[dict]:
    """
    Genereert automatisch tekstcommentaar bij opvallende financiële indicatoren.
    Retourneert lijst van {type, text} dicts. Type: 'good' | 'warning' | 'danger'.
    """
    comments = []
    years = data["years"]
    n = len(years)
    revenue = data["income_statement"]["revenue"]

    def get(key):
        return ratios.get(key, [None] * n)

    cr_vals    = get("current_ratio")
    nm_vals    = get("net_margin")
    gm_vals    = get("gross_margin")
    de_vals    = get("debt_to_equity")
    ic_vals    = get("interest_coverage")
    fcf_vals   = get("fcf_margin")
    roe_vals   = get("roe")
    ebitda_vals= get("ebitda_margin")

    for i, yr in enumerate(years):
        cr    = cr_vals[i]
        nm    = nm_vals[i]
        gm    = gm_vals[i]
        de    = de_vals[i]
        ic    = ic_vals[i]
        fcf   = fcf_vals[i]
        roe   = roe_vals[i]
        ebitda= ebitda_vals[i]

        if cr is not None and cr < 1.0:
            comments.append({"year": yr, "type": "danger",
                "nl": f"Liquiditeit kritisch laag in {yr} — Current Ratio {cr:.2f} (norm > 1.5)",
                "en": f"Critically low liquidity in {yr} — Current Ratio {cr:.2f} (norm > 1.5)"})
        elif cr is not None and cr < 1.5:
            comments.append({"year": yr, "type": "warning",
                "nl": f"Liquiditeit onder norm in {yr} — Current Ratio {cr:.2f}",
                "en": f"Liquidity below norm in {yr} — Current Ratio {cr:.2f}"})

        if nm is not None and nm < 0:
            comments.append({"year": yr, "type": "danger",
                "nl": f"Verliesjaar in {yr}: nettomarge {nm:.1f}%",
                "en": f"Loss year in {yr}: net margin {nm:.1f}%"})

        if gm is not None and gm < 15:
            comments.append({"year": yr, "type": "warning",
                "nl": f"Zeer lage bruto marge in {yr} ({gm:.1f}%) — hoge kostprijsdruk",
                "en": f"Very low gross margin in {yr} ({gm:.1f}%) — high cost of goods pressure"})

        if de is not None and de > 3.0:
            comments.append({"year": yr, "type": "warning",
                "nl": f"Hoge schuldenlast in {yr}: D/E ratio {de:.2f}",
                "en": f"High leverage in {yr}: D/E ratio {de:.2f}"})

        if ic is not None and 0 < ic < 2.0:
            comments.append({"year": yr, "type": "danger",
                "nl": f"Rentedekkingsgraad zorgwekkend laag in {yr} ({ic:.2f}x, norm > 3)",
                "en": f"Interest coverage dangerously low in {yr} ({ic:.2f}x, norm > 3)"})

        if fcf is not None and fcf < 0:
            comments.append({"year": yr, "type": "warning",
                "nl": f"Vrije kasstroom negatief in {yr} ({fcf:.1f}% van omzet)",
                "en": f"Free cash flow negative in {yr} ({fcf:.1f}% of revenue)"})

        if roe is not None and roe > 20:
            comments.append({"year": yr, "type": "good",
                "nl": f"Uitstekend rendement op eigen vermogen in {yr}: ROE {roe:.1f}%",
                "en": f"Excellent return on equity in {yr}: ROE {roe:.1f}%"})

        if ebitda is not None and ebitda > 25:
            comments.append({"year": yr, "type": "good",
                "nl": f"Sterke EBITDA marge in {yr}: {ebitda:.1f}%",
                "en": f"Strong EBITDA margin in {yr}: {ebitda:.1f}%"})

        if i > 0:
            prev, curr = revenue[i - 1], revenue[i]
            if prev and curr and prev != 0:
                g = (curr - prev) / abs(prev) * 100
                if g < -10:
                    comments.append({"year": yr, "type": "warning",
                        "nl": f"Sterke omzetdaling in {yr}: {g:.1f}% t.o.v. {years[i-1]}",
                        "en": f"Sharp revenue decline in {yr}: {g:.1f}% vs. {years[i-1]}"})
                elif g > 20:
                    comments.append({"year": yr, "type": "good",
                        "nl": f"Sterke omzetgroei in {yr}: +{g:.1f}% t.o.v. {years[i-1]}",
                        "en": f"Strong revenue growth in {yr}: +{g:.1f}% vs. {years[i-1]}"})

    return comments


# ─── Hulpfuncties ────────────────────────────────────────────────────────────

def _detect_scale(data: dict) -> tuple[float, str]:
    """
    Detecteer de grootte-orde van de data en retourneer
    een schaalfactor en een eenheidsomschrijving.
    """
    max_val = 0.0
    for cat in CATEGORIES:
        for values in data[cat].values():
            for v in values:
                if v is not None:
                    max_val = max(max_val, abs(v))

    currency = data.get("currency", "")
    if max_val >= 1_000_000_000:
        return 1_000_000.0, f"in miljoen {currency}"
    elif max_val >= 1_000_000:
        return 1_000.0, f"in duizend {currency}"
    else:
        return 1.0, f"in {currency}"
