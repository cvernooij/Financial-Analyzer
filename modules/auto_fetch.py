"""
auto_fetch.py - Yahoo Finance data ophalen
Zoekt bedrijven op naam/ticker en haalt financiële data op voor de laatste 4 jaar.
"""

import yfinance as yf
import pandas as pd
import requests


def search_company(query: str) -> list[dict]:
    """Zoek bedrijven op naam of ticker via Yahoo Finance autocomplete API."""
    url = "https://query1.finance.yahoo.com/v1/finance/search"
    params = {
        "q": query,
        "quotesCount": 10,
        "newsCount": 0,
        "enableFuzzyQuery": True,
        "enableEnhancedTrivialQuery": True,
    }
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }
    try:
        resp = requests.get(url, params=params, headers=headers, timeout=10)
        resp.raise_for_status()
        quotes = resp.json().get("quotes", [])
        results = []
        for q in quotes:
            if "symbol" not in q:
                continue
            quote_type = q.get("quoteType", "")
            if quote_type not in ("EQUITY", "ETF", "MUTUALFUND", ""):
                continue
            name = q.get("longname") or q.get("shortname") or q["symbol"]
            results.append({
                "symbol": q["symbol"],
                "name": name,
                "exchange": q.get("exchange", ""),
                "type": quote_type,
            })
        return results
    except Exception as e:
        print(f"  Zoekfout: {e}")
        return []


def _get_field(df: pd.DataFrame, candidates: list[str]):
    """Haal een veld op uit DataFrame met meerdere mogelijke rijlabels (fallback)."""
    if df is None or df.empty:
        return None
    for name in candidates:
        if name in df.index:
            return df.loc[name]
    return None


def _safe_list(series, n: int) -> list:
    """Converteer een pandas Series naar een lijst, None voor ontbrekende waarden."""
    if series is None:
        return [None] * n
    return [float(v) if pd.notna(v) else None for v in series.values[:n]]


def fetch_available_years(ticker_symbol: str) -> list[int]:
    """Haalt de beschikbare boekjaren op voor een ticker (snelle lookup)."""
    ticker = yf.Ticker(ticker_symbol)
    income_stmt = ticker.financials
    if income_stmt is None or income_stmt.empty:
        raise ValueError(
            f"Geen financiële data gevonden voor '{ticker_symbol}'. "
            "Controleer of de ticker correct is."
        )
    return sorted([int(col.year) for col in income_stmt.columns])


def fetch_financial_data(ticker_symbol: str, selected_years: list[int] | None = None) -> dict:
    """
    Haalt balans, winst & verlies en cashflow op via yfinance.
    Als selected_years opgegeven is, worden alleen die jaren teruggegeven.
    Anders worden alle beschikbare jaren teruggegeven.
    """
    print(f"\n  Verbinding maken met Yahoo Finance ({ticker_symbol})...")
    ticker = yf.Ticker(ticker_symbol)

    # Bedrijfsinformatie
    try:
        info = ticker.info
    except Exception:
        info = {}
    company_name = info.get("longName") or info.get("shortName") or ticker_symbol
    currency = info.get("financialCurrency") or info.get("currency") or "USD"

    # Financiële overzichten ophalen
    print("  Winst & Verlies ophalen...")
    income_stmt = ticker.financials
    print("  Balans ophalen...")
    balance_sheet = ticker.balance_sheet
    print("  Kasstroomoverzicht ophalen...")
    cash_flow = ticker.cashflow

    if income_stmt is None or income_stmt.empty:
        raise ValueError(
            f"Geen financiële data gevonden voor '{ticker_symbol}'. "
            "Controleer of de ticker correct is."
        )

    # Sorteer kolommen chronologisch (oudste jaar links)
    def sort_cols(df):
        if df is None or df.empty:
            return pd.DataFrame()
        return df.sort_index(axis=1)

    income_stmt = sort_cols(income_stmt)
    balance_sheet = sort_cols(balance_sheet)
    cash_flow = sort_cols(cash_flow)

    # Filter op geselecteerde jaren of gebruik alle beschikbare jaren
    if selected_years:
        sel = set(selected_years)
        inc_cols = [col for col in income_stmt.columns if int(col.year) in sel]
        if inc_cols:
            income_stmt = income_stmt[inc_cols]
        bs_cols = [col for col in balance_sheet.columns if int(col.year) in sel] if not balance_sheet.empty else []
        if bs_cols:
            balance_sheet = balance_sheet[bs_cols]
        cf_cols = [col for col in cash_flow.columns if int(col.year) in sel] if not cash_flow.empty else []
        if cf_cols:
            cash_flow = cash_flow[cf_cols]

    n = income_stmt.shape[1]
    years = [int(col.year) for col in income_stmt.columns]

    # --- Winst & Verlies ---
    revenue = _get_field(income_stmt, ["Total Revenue", "Revenue"])
    cogs = _get_field(income_stmt, ["Cost Of Revenue", "Cost of Revenue", "Cost Of Goods Sold"])
    gross_profit = _get_field(income_stmt, ["Gross Profit"])
    op_income = _get_field(income_stmt, [
        "Operating Income", "EBIT", "Operating Revenue",
        "Total Operating Income As Reported",
    ])
    ebitda = _get_field(income_stmt, ["EBITDA", "Normalized EBITDA"])
    interest_exp = _get_field(income_stmt, [
        "Interest Expense", "Interest Expense Non Operating",
        "Net Interest Income",
    ])
    pretax = _get_field(income_stmt, ["Pretax Income", "Income Before Tax"])
    tax = _get_field(income_stmt, ["Tax Provision", "Income Tax Expense"])
    net_income = _get_field(income_stmt, [
        "Net Income", "Net Income Common Stockholders",
        "Net Income From Continuing Operations",
    ])
    depreciation = _get_field(income_stmt, [
        "Reconciled Depreciation", "Depreciation And Amortization",
        "Depreciation", "Amortization",
    ])

    # Operationele kostenposten (beschikbaar voor sommige bedrijven)
    selling_general_admin = _get_field(income_stmt, [
        "Selling General And Administration",
        "Selling General Administrative",
        "General And Administrative Expense",
        "General And Administrative",
    ])
    research_development = _get_field(income_stmt, [
        "Research And Development",
        "Research Development",
    ])
    selling_marketing = _get_field(income_stmt, [
        "Selling And Marketing Expense",
        "Selling Expense",
        "Marketing Expense",
    ])

    # Afleiden indien ontbrekend
    if gross_profit is None and revenue is not None and cogs is not None:
        gross_profit = revenue - cogs
    if ebitda is None and op_income is not None and depreciation is not None:
        ebitda = op_income + depreciation

    # --- Balans ---
    total_assets = _get_field(balance_sheet, ["Total Assets"])
    current_assets = _get_field(balance_sheet, [
        "Current Assets", "Total Current Assets",
    ])
    cash = _get_field(balance_sheet, [
        "Cash And Cash Equivalents", "Cash",
        "Cash And Short Term Investments",
    ])
    inventory = _get_field(balance_sheet, ["Inventory"])
    receivables = _get_field(balance_sheet, [
        "Accounts Receivable", "Net Receivables", "Receivables",
    ])
    total_liab = _get_field(balance_sheet, [
        "Total Liabilities Net Minority Interest", "Total Liabilities",
    ])
    current_liab = _get_field(balance_sheet, [
        "Current Liabilities", "Total Current Liabilities",
    ])
    total_debt = _get_field(balance_sheet, ["Total Debt"])
    lt_debt = _get_field(balance_sheet, [
        "Long Term Debt", "Long Term Debt And Capital Lease Obligation",
    ])
    equity = _get_field(balance_sheet, [
        "Stockholders Equity", "Common Stock Equity",
        "Total Equity Gross Minority Interest",
    ])

    # --- Kasstroomoverzicht ---
    op_cf = _get_field(cash_flow, [
        "Operating Cash Flow", "Cash Flow From Continuing Operating Activities",
    ])
    inv_cf = _get_field(cash_flow, [
        "Investing Cash Flow", "Cash Flow From Continuing Investing Activities",
    ])
    fin_cf = _get_field(cash_flow, [
        "Financing Cash Flow", "Cash Flow From Continuing Financing Activities",
    ])
    capex = _get_field(cash_flow, [
        "Capital Expenditure", "Purchase Of Property Plant And Equipment",
    ])
    free_cf = _get_field(cash_flow, ["Free Cash Flow"])
    if free_cf is None and op_cf is not None and capex is not None:
        # CapEx is doorgaans negatief in yfinance
        free_cf = op_cf + capex

    print(f"  Data opgehaald: {company_name} | {n} jaar | valuta: {currency}")

    return {
        "company": company_name,
        "ticker": ticker_symbol,
        "currency": currency,
        "years": years,
        "income_statement": {
            "revenue":              _safe_list(revenue, n),
            "cogs":                 _safe_list(cogs, n),
            "gross_profit":         _safe_list(gross_profit, n),
            "selling_general_admin":_safe_list(selling_general_admin, n),
            "research_development": _safe_list(research_development, n),
            "selling_marketing":    _safe_list(selling_marketing, n),
            "operating_income":     _safe_list(op_income, n),
            "ebitda":               _safe_list(ebitda, n),
            "interest_expense":     _safe_list(interest_exp, n),
            "pretax_income":        _safe_list(pretax, n),
            "tax":                  _safe_list(tax, n),
            "net_income":           _safe_list(net_income, n),
            "depreciation":         _safe_list(depreciation, n),
        },
        "balance_sheet": {
            "total_assets":       _safe_list(total_assets, n),
            "current_assets":     _safe_list(current_assets, n),
            "cash":               _safe_list(cash, n),
            "inventory":          _safe_list(inventory, n),
            "receivables":        _safe_list(receivables, n),
            "total_liabilities":  _safe_list(total_liab, n),
            "current_liabilities": _safe_list(current_liab, n),
            "total_debt":         _safe_list(total_debt, n),
            "long_term_debt":     _safe_list(lt_debt, n),
            "equity":             _safe_list(equity, n),
        },
        "cash_flow": {
            "operating_cf":  _safe_list(op_cf, n),
            "investing_cf":  _safe_list(inv_cf, n),
            "financing_cf":  _safe_list(fin_cf, n),
            "capex":         _safe_list(capex, n),
            "free_cf":       _safe_list(free_cf, n),
        },
    }
