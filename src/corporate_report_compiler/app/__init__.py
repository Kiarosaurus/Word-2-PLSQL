"""Ventana de trabajo junto a Word: biblioteca de proyectos, SQL, problemas y versiones.

``service`` y ``watcher`` no dependen de la ventana; ``bridge`` la abre con pywebview.
"""

from __future__ import annotations


def main(argv: list[str] | None = None) -> int:
    from .bridge import main as open_window

    return open_window(argv)


__all__ = ["main"]
