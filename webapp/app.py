"""
FastAPI web application – Financieel Analyse Tool
"""
import os, sys, uuid, re, tempfile
from pathlib import Path
from datetime import datetime

from fastapi import FastAPI, UploadFile, File, HTTPException, Query
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse, FileResponse
from pydantic import BaseModel

# Voeg de parent-map toe zodat modules vindbaar zijn
sys.path.insert(0, str(Path(__file__).parent.parent))

from modules.auto_fetch import search_company, fetch_financial_data, fetch_available_years
from modules.analyzer import run_analysis, CATEGORIES
from modules.excel_reporter import create_excel_report
from modules.manual_import import create_template

app = FastAPI(title="Financieel Analyse Tool")

BASE_DIR = Path(__file__).parent
TEMP_DIR = Path(tempfile.gettempdir()) / "finanalyse"
TEMP_DIR.mkdir(exist_ok=True)

app.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")

# In-memory sessies (ticker → analyse-resultaat)
sessions: dict[str, dict] = {}


# ─── Endpoints ───────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def index():
    return (BASE_DIR / "templates" / "index.html").read_text(encoding="utf-8")


@app.get("/api/search")
async def search(q: str = Query(..., min_length=2)):
    results = search_company(q)
    return {"results": results[:8]}


@app.get("/api/years/{ticker}")
async def get_years(ticker: str):
    """Haalt de beschikbare boekjaren op voor een ticker, zonder volledige analyse."""
    try:
        years = _resolve_years(ticker.strip())
        return {"years": years}
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(500, f"Fout bij ophalen jaren: {e}")


def _resolve_years(query: str) -> list[int]:
    try:
        return fetch_available_years(query)
    except ValueError:
        results = search_company(query)
        if not results:
            raise ValueError(
                f"Geen data gevonden voor '{query}'. "
                "Controleer de naam of ticker, of gebruik de dropdown."
            )
        return fetch_available_years(results[0]["symbol"])


class TickerRequest(BaseModel):
    ticker: str
    years: list[int] | None = None


@app.post("/api/analyze/ticker")
async def analyze_ticker(req: TickerRequest):
    ticker = req.ticker.strip()
    try:
        data = _resolve_and_fetch(ticker, req.years)
        analysis = run_analysis(data)
        sid = str(uuid.uuid4())
        sessions[sid] = {"data": data, "analysis": analysis}
        return {"session_id": sid, **_fmt(data, analysis)}
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(500, f"Fout bij ophalen data: {e}")


def _resolve_and_fetch(query: str, selected_years: list[int] | None = None) -> dict:
    """
    Probeert data op te halen. Als de query geen geldige ticker is,
    wordt eerst gezocht via de autocomplete-API en het eerste resultaat gebruikt.
    """
    try:
        return fetch_financial_data(query, selected_years)
    except ValueError:
        # Query werkt niet als ticker — probeer via zoekfunctie te resolven
        results = search_company(query)
        if not results:
            raise ValueError(
                f"Geen data gevonden voor '{query}'. "
                "Controleer de naam of ticker, of gebruik de dropdown."
            )
        symbol = results[0]["symbol"]
        return fetch_financial_data(symbol, selected_years)


@app.post("/api/analyze/file")
async def analyze_file(file: UploadFile = File(...)):
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in (".xlsx", ".xls", ".pdf"):
        raise HTTPException(400, "Alleen .xlsx, .xls of .pdf bestanden zijn toegestaan.")

    tmp = TEMP_DIR / f"{uuid.uuid4()}{suffix}"
    try:
        tmp.write_bytes(await file.read())
        data = _web_import_pdf(str(tmp)) if suffix == ".pdf" else _web_import_excel(str(tmp))
        analysis = run_analysis(data)
        sid = str(uuid.uuid4())
        sessions[sid] = {"data": data, "analysis": analysis}
        return {"session_id": sid, **_fmt(data, analysis)}
    except HTTPException:
        raise
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(500, f"Fout bij verwerken bestand: {e}")
    finally:
        tmp.unlink(missing_ok=True)


@app.get("/api/export/{session_id}/print", response_class=HTMLResponse)
async def print_report(session_id: str):
    if session_id not in sessions:
        raise HTTPException(404, "Sessie verlopen. Voer de analyse opnieuw uit.")
    sess = sessions[session_id]
    data, analysis = sess["data"], sess["analysis"]
    return _generate_print_html(data, analysis)


@app.get("/api/template")
async def download_template():
    path = TEMP_DIR / "financieel_sjabloon.xlsx"
    create_template(str(path))
    return FileResponse(
        str(path),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="financieel_sjabloon.xlsx",
    )


@app.get("/api/export/{session_id}")
async def export_excel(session_id: str):
    if session_id not in sessions:
        raise HTTPException(404, "Sessie verlopen. Voer de analyse opnieuw uit.")
    sess = sessions[session_id]
    data, analysis = sess["data"], sess["analysis"]
    safe = "".join(c for c in data["company"] if c.isalnum() or c in " -_").strip().replace(" ", "_")
    out = TEMP_DIR / f"Analyse_{safe}_{session_id[:8]}.xlsx"
    create_excel_report(data, analysis, str(out))
    return FileResponse(
        str(out),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=f"Analyse_{safe}.xlsx",
    )


# ─── Response formatter ──────────────────────────────────────────────────────

def _fmt(data: dict, analysis: dict) -> dict:
    scale, unit_label = analysis["scale"]

    def sc(lst):
        return [round(v / scale, 2) if v is not None else None for v in lst]

    return {
        "company":    data["company"],
        "ticker":     data["ticker"],
        "currency":   data["currency"],
        "years":      data["years"],
        "unit_label": unit_label,
        "income_statement": {k: sc(v) for k, v in data["income_statement"].items()},
        "balance_sheet":    {k: sc(v) for k, v in data["balance_sheet"].items()},
        "cash_flow":        {k: sc(v) for k, v in data["cash_flow"].items()},
        "horizontal":  {cat: dict(analysis["horizontal"].get(cat, {})) for cat in CATEGORIES},
        "vertical":    {cat: dict(analysis["vertical"].get(cat, {}))   for cat in CATEGORIES},
        "ratios":      dict(analysis["ratios"]),
        "commentary":  analysis.get("commentary", []),
    }


# ─── Web import helpers ──────────────────────────────────────────────────────

def _web_import_excel(path: str) -> dict:
    from openpyxl import load_workbook
    from modules.manual_import import _read_template
    wb = load_workbook(path, data_only=True)
    if "Info" in wb.sheetnames and "Winst_Verlies" in wb.sheetnames:
        return _read_template(wb)
    raise ValueError(
        "Het Excel-bestand heeft niet het verwachte sjabloonformaat. "
        "Download het sjabloon via de knop 'Sjabloon downloaden' en vul dat in."
    )


def _web_import_pdf(path: str) -> dict:
    try:
        import pdfplumber  # noqa: F401 – controleer beschikbaarheid
    except ImportError:
        raise ValueError("PDF-verwerking niet beschikbaar op de server.")

    from modules.pdf_parser import parse_pdf
    result = parse_pdf(path)
    if result:
        return result

    raise ValueError(
        "Het PDF-bestand kon niet automatisch worden verwerkt. "
        "Gebruik het Excel-sjabloon (knop 'Sjabloon downloaden') voor nauwkeurige analyse."
    )


def _generate_print_html(data: dict, analysis: dict) -> str:
    """Genereert een print-geoptimaliseerde HTML pagina voor PDF-export via browser."""
    scale, unit_label = analysis["scale"]
    years = data["years"]
    is_ = data["income_statement"]
    bs  = data["balance_sheet"]
    cf  = data["cash_flow"]
    rat = analysis["ratios"]

    def sc(v):
        return f"{round(v/scale, 1):,.1f}".replace(",", "X").replace(".", ",").replace("X", ".") if v is not None else "N/A"

    def pct(v):
        return f"{v:.1f}%" if v is not None else "N/A"

    def num(v):
        return f"{v:.2f}" if v is not None else "N/A"

    yr_headers = "".join(f"<th>{y}</th>" for y in years)

    def trow(label, vals, bold=False):
        cells = "".join(f"<td>{sc(v)}</td>" for v in vals[:len(years)])
        style = "font-weight:700;background:#f0f4ff" if bold else ""
        return f'<tr style="{style}"><td>{label}</td>{cells}</tr>'

    def trow_pct(label, vals):
        cells = "".join(f"<td>{pct(v)}</td>" for v in vals[:len(years)])
        return f'<tr><td>{label}</td>{cells}</tr>'

    def trow_num(label, vals):
        cells = "".join(f"<td>{num(v)}</td>" for v in vals[:len(years)])
        return f'<tr><td>{label}</td>{cells}</tr>'

    is_rows = (
        trow("Omzet", is_["revenue"], bold=True) +
        trow("Kostprijs (COGS)", is_["cogs"]) +
        trow("Brutowinst", is_["gross_profit"], bold=True) +
        trow("Bedrijfsresultaat (EBIT)", is_["operating_income"]) +
        trow("EBITDA", is_["ebitda"]) +
        trow("Rentelasten", is_["interest_expense"]) +
        trow("Resultaat v. belasting", is_["pretax_income"]) +
        trow("Belastingen", is_["tax"]) +
        trow("Nettoresultaat", is_["net_income"], bold=True)
    )
    bs_rows = (
        trow("Totaal activa", bs["total_assets"], bold=True) +
        trow("Vlottende activa", bs["current_assets"]) +
        trow("Liquide middelen", bs["cash"]) +
        trow("Voorraden", bs["inventory"]) +
        trow("Totale schuld", bs["total_debt"]) +
        trow("Eigen vermogen", bs["equity"], bold=True)
    )
    cf_rows = (
        trow("Kasstroom bedrijfsactiviteiten", cf["operating_cf"], bold=True) +
        trow("Kasstroom investeringen", cf["investing_cf"]) +
        trow("Kasstroom financiering", cf["financing_cf"]) +
        trow("CapEx", cf["capex"]) +
        trow("Vrije kasstroom (FCF)", cf["free_cf"], bold=True)
    )
    rat_rows = (
        trow_num("Current Ratio", rat.get("current_ratio", [])) +
        trow_pct("Bruto Marge", rat.get("gross_margin", [])) +
        trow_pct("Netto Marge", rat.get("net_margin", [])) +
        trow_pct("EBITDA Marge", rat.get("ebitda_margin", [])) +
        trow_pct("ROE", rat.get("roe", [])) +
        trow_num("Debt / Equity", rat.get("debt_to_equity", [])) +
        trow_pct("FCF Marge", rat.get("fcf_margin", []))
    )

    table_style = """
        width:100%;border-collapse:collapse;font-size:11px;margin-bottom:24px;
    """
    th_style = "background:#1e3a5f;color:#fff;padding:8px 12px;text-align:right;white-space:nowrap;"
    th_l_style = "background:#1e3a5f;color:#fff;padding:8px 12px;text-align:left;min-width:220px;"
    td_style_js = "padding:7px 12px;border-bottom:1px solid #e2e8f0;text-align:right;"

    def table(title, rows):
        return f"""
        <h3 style="font-size:13px;font-weight:700;color:#1e3a5f;margin:20px 0 6px;
                   border-bottom:2px solid #1e3a5f;padding-bottom:4px;">{title}</h3>
        <table style="{table_style}">
          <thead><tr>
            <th style="{th_l_style}">Omschrijving</th>{yr_headers}
          </tr></thead>
          <tbody>{rows}</tbody>
        </table>"""

    return f"""<!DOCTYPE html>
<html lang="nl">
<head>
  <meta charset="UTF-8">
  <title>Financieel Rapport – {data['company']}</title>
  <style>
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{ font-family: 'Segoe UI', Arial, sans-serif; color: #1a1a2e; background: #fff; padding: 32px; }}
    table td {{ padding: 7px 12px; border-bottom: 1px solid #e2e8f0; text-align: right; }}
    table td:first-child {{ text-align: left; }}
    @media print {{
      body {{ padding: 16px; }}
      .no-print {{ display: none; }}
    }}
  </style>
</head>
<body>
  <div class="no-print" style="margin-bottom:20px;">
    <button onclick="window.print()" style="padding:10px 24px;background:#2563eb;color:#fff;border:none;
      border-radius:6px;font-size:14px;cursor:pointer;">⬇ Afdrukken / Opslaan als PDF</button>
    <button onclick="window.close()" style="padding:10px 18px;background:#f1f5f9;border:1px solid #cbd5e1;
      border-radius:6px;font-size:14px;cursor:pointer;margin-left:8px;">Sluiten</button>
  </div>

  <div style="background:#1e3a5f;color:#fff;padding:16px 20px;border-radius:8px;margin-bottom:24px;">
    <div style="font-size:20px;font-weight:800;">{data['company']}</div>
    <div style="font-size:12px;opacity:.7;margin-top:4px;">
      Ticker: {data['ticker']} &nbsp;|&nbsp; Valuta: {data['currency']} &nbsp;|&nbsp;
      Bedragen {unit_label} &nbsp;|&nbsp; Gegenereerd: {datetime.now():%d-%m-%Y %H:%M}
    </div>
  </div>

  {table('Winst & Verliesrekening', is_rows)}
  {table('Balans', bs_rows)}
  {table('Kasstroomoverzicht', cf_rows)}
  {table("Sleutelratio's", rat_rows)}

  <p style="font-size:10px;color:#94a3b8;margin-top:32px;border-top:1px solid #e2e8f0;padding-top:12px;">
    Data via Yahoo Finance · Alleen voor educatieve doeleinden · Geen beleggingsadvies
  </p>
  <script>setTimeout(() => window.print(), 400);</script>
</body>
</html>"""


def _parse_pdf_tables(tables: list) -> dict | None:
    yr_re = re.compile(r"\b(20\d{2})\b")

    # Zoek tabellen met jarenkoppen
    candidates = []
    for tbl in tables:
        header = [str(c or "") for c in tbl[0]]
        yr_cols = {}
        for ci, cell in enumerate(header):
            m = yr_re.search(cell)
            if m:
                yr_cols[int(m.group(1))] = ci
        if len(yr_cols) >= 2:
            candidates.append((tbl, yr_cols))

    if not candidates:
        return None

    best_tbl, yr_cols = max(candidates, key=lambda x: len(x[0]) * len(x[1]))
    years = sorted(yr_cols)[-4:]
    yr_cols = {y: yr_cols[y] for y in years}
    n = len(years)

    label_map = {
        "revenue":          ["omzet", "revenue", "turnover", "net revenue", "total revenue", "sales"],
        "gross_profit":     ["brutowinst", "gross profit"],
        "operating_income": ["ebit", "operating profit", "bedrijfsresultaat", "operating income"],
        "ebitda":           ["ebitda"],
        "net_income":       ["nettoresultaat", "net income", "net profit", "profit for the year"],
        "interest_expense": ["rentelasten", "interest expense", "finance costs"],
        "depreciation":     ["afschrijvingen", "depreciation", "amortization"],
        "total_assets":     ["totaal activa", "total assets", "balanstotaal"],
        "current_assets":   ["vlottende activa", "current assets"],
        "cash":             ["liquide middelen", "cash and cash equivalents"],
        "equity":           ["eigen vermogen", "equity", "shareholders equity"],
        "total_debt":       ["totale schuld", "total debt", "borrowings"],
        "current_liabilities": ["kortlopende schulden", "current liabilities"],
        "operating_cf":     ["kasstroom bedrijfsactiviteiten", "operating cash flow", "cash from operations"],
        "free_cf":          ["vrije kasstroom", "free cash flow"],
        "capex":            ["investeringen", "capex", "capital expenditure"],
    }

    def parse_cell(row, ci):
        try:
            s = str(row[ci] or "").strip().replace(".", "").replace(",", ".").replace("€", "").replace(" ", "")
            if s.startswith("(") and s.endswith(")"):
                s = "-" + s[1:-1]
            return float(s) if s else None
        except Exception:
            return None

    extracted = {f: [None] * n for f in label_map}

    for row in best_tbl[1:]:
        if not row:
            continue
        lbl = str(row[0] or "").strip().lower()
        for field, kws in label_map.items():
            if any(kw in lbl for kw in kws):
                for yi, yr in enumerate(years):
                    ci = yr_cols.get(yr)
                    if ci is not None and ci < len(row):
                        v = parse_cell(row, ci)
                        if v is not None and extracted[field][yi] is None:
                            extracted[field][yi] = v

    if not any(v is not None for v in extracted["revenue"]):
        return None

    return {
        "company": "Geïmporteerd uit PDF",
        "ticker": "N/A",
        "currency": "EUR",
        "years": years,
        "income_statement": {
            "revenue": extracted["revenue"], "cogs": [None] * n,
            "gross_profit": extracted["gross_profit"],
            "operating_income": extracted["operating_income"],
            "ebitda": extracted["ebitda"],
            "interest_expense": extracted["interest_expense"],
            "pretax_income": [None] * n, "tax": [None] * n,
            "net_income": extracted["net_income"],
            "depreciation": extracted["depreciation"],
        },
        "balance_sheet": {
            "total_assets": extracted["total_assets"],
            "current_assets": extracted["current_assets"],
            "cash": extracted["cash"],
            "inventory": [None] * n, "receivables": [None] * n,
            "total_liabilities": [None] * n,
            "current_liabilities": extracted["current_liabilities"],
            "total_debt": extracted["total_debt"],
            "long_term_debt": [None] * n,
            "equity": extracted["equity"],
        },
        "cash_flow": {
            "operating_cf": extracted["operating_cf"],
            "investing_cf": [None] * n, "financing_cf": [None] * n,
            "capex": extracted["capex"],
            "free_cf": extracted["free_cf"],
        },
    }
