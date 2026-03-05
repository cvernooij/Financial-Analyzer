"""
Vercel entry point – exporteert de FastAPI app.
"""
import sys
from pathlib import Path

# Voeg project root toe zodat 'modules' en 'webapp' vindbaar zijn
sys.path.insert(0, str(Path(__file__).parent.parent))

from webapp.app import app  # noqa: F401  – Vercel zoekt 'app' in dit bestand
