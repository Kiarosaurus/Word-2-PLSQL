"""Identificadores y marcadores sin completar ({{COLUMN:}}, {{FIELD:}}…)."""

from __future__ import annotations

import re

from .diagnostics import Diagnostics
from .markers import EMPTY_MARKER_PATTERN


IDENTIFIER_PATTERN = re.compile(r"^[A-Z][A-Z0-9_$#]{0,29}$")


def report_empty_marker(
    raw: str, inner: str, diagnostics: Diagnostics, location: str, code: str
) -> bool:
    """Informa un marcador sin completar; devuelve True si lo era."""

    match = EMPTY_MARKER_PATTERN.match(inner)
    if match is None:
        return False
    kind = match.group(1).upper()
    example = "NOMBRE" if kind == "AUTO" else "CONSULTA.COLUMNA"
    diagnostics.error(
        code,
        f"Marcador sin completar: {raw}.",
        location=location,
        suggestion=f"Escriba el nombre después de los dos puntos, por ejemplo {{{{{kind}:{example}}}}}.",
    )
    return True


