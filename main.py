#!/usr/bin/env python3
"""
Financieel Analyse Tool
=======================
Analyseert bedrijfsfinanciën via Yahoo Finance (automatisch) of via
een zelf geüpload PDF- of Excel-bestand (handmatig).

Gebruik:
    python main.py

Vereisten:
    pip install -r requirements.txt
"""

import os
import sys
from datetime import datetime

# Zorg dat de 'modules'-map vindbaar is
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from modules.auto_fetch import search_company, fetch_financial_data
from modules.manual_import import import_excel, import_pdf, create_template, manual_entry
from modules.analyzer import run_analysis
from modules.excel_reporter import create_excel_report


# ─── UI-hulpfuncties ─────────────────────────────────────────────────────────

def clear():
    os.system("cls" if os.name == "nt" else "clear")


def banner():
    print("╔══════════════════════════════════════════════════════════╗")
    print("║          FINANCIEEL ANALYSE TOOL  v1.0                  ║")
    print("║  Horizontale  │  Verticale  │  Ratio-analyse            ║")
    print("║  Exporteert naar Excel met grafieken                    ║")
    print("╚══════════════════════════════════════════════════════════╝")
    print()


def pause(msg="Druk op Enter om verder te gaan..."):
    input(f"\n{msg}")


def separator(char="─", width=60):
    print(char * width)


# ─── Modus 1: Automatisch (Yahoo Finance) ────────────────────────────────────

def auto_mode() -> dict | None:
    separator()
    print("  AUTOMATISCHE MODUS  –  Yahoo Finance")
    separator()
    print("Voer een bedrijfsnaam of ticker in.")
    print("Voorbeelden: 'Zalando', 'Apple', 'ASML', 'MSFT', 'ZAL.DE'\n")

    while True:
        query = input("Bedrijfsnaam / Ticker: ").strip()
        if not query:
            print("Voer een geldige naam of ticker in.")
            continue

        print(f"\nZoeken naar '{query}'...")
        results = search_company(query)

        if not results:
            print("Geen resultaten gevonden.")
            keuze = input("Opnieuw proberen? (j/n): ").strip().lower()
            if keuze != "j":
                return None
            continue

        # Toon zoekresultaten
        print(f"\nGevonden bedrijven:\n")
        print(f"  {'Nr':>3}  {'Ticker':<14}  {'Naam':<40}  {'Beurs'}")
        separator()
        for i, r in enumerate(results[:10], 1):
            print(f"  {i:>3}  {r['symbol']:<14}  {r['name']:<40}  {r['exchange']}")

        # Keuze
        while True:
            keuze = input(
                f"\nKies nummer (1-{min(len(results), 10)})"
                f"  of  'n' = nieuwe zoekopdracht"
                f"  of  't' = ticker direct invoeren: "
            ).strip().lower()

            if keuze == "n":
                break  # Terug naar zoeklus

            if keuze == "t":
                ticker = input("Voer ticker direct in (bijv. AAPL): ").strip().upper()
                if ticker:
                    return _fetch_data(ticker)
                continue

            try:
                idx = int(keuze) - 1
                if 0 <= idx < min(len(results), 10):
                    selected = results[idx]
                    print(f"\nGeselecteerd: {selected['name']} ({selected['symbol']})")
                    return _fetch_data(selected["symbol"])
                else:
                    print(f"  Voer een getal in tussen 1 en {min(len(results), 10)}.")
            except ValueError:
                print("  Ongeldige invoer.")


def _fetch_data(ticker: str) -> dict | None:
    """Haal data op en toon foutmelding bij mislukking."""
    try:
        return fetch_financial_data(ticker)
    except Exception as e:
        print(f"\n  FOUT: {e}")
        keuze = input("  Ander bedrijf proberen? (j/n): ").strip().lower()
        return None


# ─── Modus 2: Handmatig ──────────────────────────────────────────────────────

def manual_mode() -> dict | None:
    separator()
    print("  HANDMATIGE MODUS")
    separator()
    print("""
  1. Excel-bestand importeren     (eigen invulbestand of sjabloon)
  2. PDF-bestand importeren       (jaarverslag, beste-poging extractie)
  3. Excel-sjabloon aanmaken      (lege invultemplate downloaden)
  4. Handmatig invoeren           (gegevens via terminal typen)
  0. Terug naar hoofdmenu
""")
    keuze = input("Keuze: ").strip()

    if keuze == "1":
        pad = input("\nPad naar Excel-bestand: ").strip().strip('"')
        if not os.path.isfile(pad):
            print(f"  Bestand niet gevonden: {pad}")
            return None
        try:
            return import_excel(pad)
        except Exception as e:
            print(f"  FOUT bij importeren: {e}")
            return None

    elif keuze == "2":
        pad = input("\nPad naar PDF-bestand: ").strip().strip('"')
        if not os.path.isfile(pad):
            print(f"  Bestand niet gevonden: {pad}")
            return None
        try:
            return import_pdf(pad)
        except Exception as e:
            print(f"  FOUT bij importeren: {e}")
            return None

    elif keuze == "3":
        output = input(
            "\nBestandsnaam voor sjabloon [financieel_sjabloon.xlsx]: "
        ).strip().strip('"') or "financieel_sjabloon.xlsx"
        if not output.endswith(".xlsx"):
            output += ".xlsx"
        try:
            create_template(output)
            abs_path = os.path.abspath(output)
            print(f"\n  Sjabloon aangemaakt: {abs_path}")
            print("  Vul het sjabloon in en importeer het daarna via optie 1.")

            # Optioneel: direct openen
            if input("\n  Sjabloon direct openen? (j/n): ").strip().lower() == "j":
                _open_file(abs_path)
        except Exception as e:
            print(f"  FOUT: {e}")
        return None  # Nog geen data om te analyseren

    elif keuze == "4":
        try:
            return manual_entry()
        except KeyboardInterrupt:
            print("\n  Invoer afgebroken.")
            return None

    return None


# ─── Analyse & Export ────────────────────────────────────────────────────────

def analyse_en_exporteer(data: dict):
    """Voer analyse uit en sla Excel-rapport op."""
    if not data:
        return

    print(f"\n  Analyse uitvoeren voor: {data['company']} ({data['ticker']})")
    print(f"  Jaren: {data['years']}")
    print(f"  Valuta: {data['currency']}")
    separator("·")

    # Voer analyse uit
    try:
        analysis = run_analysis(data)
    except Exception as e:
        print(f"  FOUT tijdens analyse: {e}")
        import traceback
        traceback.print_exc()
        return

    # Bepaal outputbestandsnaam
    safe_name = "".join(
        c for c in data["company"]
        if c.isalnum() or c in " -_"
    ).strip().replace(" ", "_")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    default_output = f"Analyse_{safe_name}_{timestamp}.xlsx"

    print(f"\n  Standaard bestandsnaam: {default_output}")
    custom = input("  Andere bestandsnaam? (Enter = standaard): ").strip().strip('"')
    output_path = custom if custom else default_output
    if not output_path.endswith(".xlsx"):
        output_path += ".xlsx"

    # Rapport genereren
    print(f"\n  Rapport aanmaken...")
    try:
        create_excel_report(data, analysis, output_path)
        abs_path = os.path.abspath(output_path)
        print(f"\n  ✓ Rapport opgeslagen: {abs_path}")

        if input("\n  Rapport direct openen? (j/n): ").strip().lower() == "j":
            _open_file(abs_path)

    except Exception as e:
        print(f"\n  FOUT bij aanmaken rapport: {e}")
        import traceback
        traceback.print_exc()


def _open_file(path: str):
    """Open een bestand met de standaard applicatie van het OS."""
    try:
        if os.name == "nt":
            os.startfile(path)
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')
    except Exception as e:
        print(f"  Kan bestand niet openen: {e}")


# ─── Hoofdmenu ───────────────────────────────────────────────────────────────

def main():
    clear()
    banner()

    while True:
        print("HOOFDMENU")
        separator()
        print("  1.  Automatisch  – bedrijfsnaam of ticker → Yahoo Finance")
        print("  2.  Handmatig    – PDF of Excel uploaden / zelf invoeren")
        print("  0.  Afsluiten")
        separator()

        keuze = input("Keuze: ").strip()

        if keuze == "1":
            data = auto_mode()
            if data:
                analyse_en_exporteer(data)
            pause()
            clear()
            banner()

        elif keuze == "2":
            data = manual_mode()
            if data:
                analyse_en_exporteer(data)
            pause()
            clear()
            banner()

        elif keuze == "0":
            print("\nTot ziens!\n")
            break

        else:
            print("  Ongeldige keuze. Kies 1, 2 of 0.\n")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nAfgesloten door gebruiker.\n")
        sys.exit(0)
