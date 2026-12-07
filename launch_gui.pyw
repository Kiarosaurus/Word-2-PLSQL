"""Abre la interfaz gráfica del compilador sin instalar el paquete.

Es la ventana clásica (Tkinter). «Abrir compilador.bat» abre la ventana de trabajo
(launch_app.pyw); esta se abre a mano con el Python de .venv, que el .bat prepara.
"""

from pathlib import Path
import sys


PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from corporate_report_compiler.gui import main  # noqa: E402


if __name__ == "__main__":
    raise SystemExit(main())
