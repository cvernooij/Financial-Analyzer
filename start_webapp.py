#!/usr/bin/env python3
"""
Start de FinAnalyse webapp.
Gebruik: python start_webapp.py
"""
import os
import sys
import subprocess
import webbrowser
import time
from pathlib import Path

PORT = 8000
URL  = f"http://localhost:{PORT}"

def main():
    print("=" * 50)
    print("  FinAnalyse – Financieel Analyse Tool")
    print("=" * 50)
    print(f"\n  Webapp starten op {URL} ...\n")

    # Controleer of uvicorn beschikbaar is
    try:
        import uvicorn
    except ImportError:
        print("  uvicorn niet gevonden. Installeer met:")
        print("  pip install fastapi uvicorn[standard] python-multipart\n")
        sys.exit(1)

    # Open browser na korte vertraging
    def open_browser():
        time.sleep(1.5)
        webbrowser.open(URL)

    import threading
    threading.Thread(target=open_browser, daemon=True).start()

    # Start server vanuit de webapp-map, met root op sys.path
    root_dir = Path(__file__).parent
    app_dir  = root_dir / "webapp"
    sys.path.insert(0, str(root_dir))
    os.chdir(str(app_dir))

    uvicorn.run(
        "webapp.app:app",
        host="0.0.0.0",
        port=PORT,
        reload=False,
        log_level="info",
        app_dir=str(root_dir),
    )

if __name__ == "__main__":
    main()
