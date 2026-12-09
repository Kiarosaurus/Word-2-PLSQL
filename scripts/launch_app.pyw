"""Abre la ventana de trabajo (junto a Word) sin instalar el paquete.

La usa «Abrir compilador.bat». Requiere Python 3.12+ con python-docx y pywebview,
que el .bat prepara en .venv.
"""

from pathlib import Path
import sys


PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from corporate_report_compiler.app import main  # noqa: E402


if __name__ == "__main__":
    raise SystemExit(main())
