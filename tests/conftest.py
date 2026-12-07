"""Configuración común de pytest.

En Windows, cuando la salida va a una tubería (VS Code, otra herramienta), Python escribe con la
página ANSI (cp1252) y quien la lee como UTF-8 ve «�» en lugar de las tildes. Aquí la salida de
pytest pasa a UTF-8, como la del CLI (cli._configure_streams). Equivale a PYTHONUTF8=1.
"""

import sys


def pytest_configure(config):
    for stream in (sys.__stdout__, sys.__stderr__):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try:
                reconfigure(encoding="utf-8", errors="backslashreplace")
            except (OSError, ValueError):
                pass
