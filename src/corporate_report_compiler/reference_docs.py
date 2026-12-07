"""Documentos de referencia generados desde el código, para que nunca se desactualicen.

- ``diagnostics_markdown()``: el catálogo de diagnósticos, desde ``diagnostic_codes`` (D-04).
- ``markers_markdown()``: los marcadores en una página, desde ``markers.CATALOG`` (D-06).

``tools/build_documentation.py`` los escribe en ``tools/doc_sources`` y los convierte a Word; una prueba
falla si el Markdown guardado no coincide con lo que generan estas funciones.
"""

from __future__ import annotations

from .diagnostic_codes import CODES, FAMILIES
from .markers import CATALOG, MarkerSpec, argument_help, zone_text

MARKER_ORDER = ("valor", "total", "fila", "grupo", "página", "sistema", "región", "visibilidad", "columnas")

GENERATED_NOTE = ("*Documento generado desde el código del compilador (`tools/build_documentation.py`): "
                  "no lo edite a mano.*")


def _cell(text: str | None) -> str:
    return (text or "").replace("\n", " ").replace("|", "\\|").strip()


def diagnostics_markdown() -> str:
    lines = [
        "# Catálogo de diagnósticos",
        "",
        GENERATED_NOTE,
        "",
        "Cada problema que informa el compilador tiene un código. Aquí está qué significa cada uno y qué "
        "hacer. El mensaje concreto dice además dónde está el problema y con qué nombre. Desde la línea de "
        "comandos, `apex-report-compiler diagnostico CODIGO` muestra la misma información, y "
        "`apex-report-compiler diagnostico --buscar texto` busca por palabras.",
        "",
        "La columna «Manual» es la sección del Manual de uso que lo explica con más detalle.",
        "",
    ]
    for family in FAMILIES:
        codes = [info for info in CODES.values() if info.family is family]
        if not codes:
            continue
        lines += [f"## {family.prefix}: {family.title}", ""]
        if family.action:
            lines += [f"Si el código no indica otra cosa: {family.action}", ""]
        lines += ["| Código | Qué significa | Qué hacer | Manual |", "|---|---|---|---|"]
        for info in sorted(codes, key=lambda item: item.code):
            action = info.action if info.action != family.action else "Lo que indica el mensaje."
            lines.append(f"| {info.code} | {_cell(info.title)} | {_cell(action or 'Lo que indica el mensaje.')} "
                         f"| {info.section or ''} |")
        lines.append("")
    return "\n".join(lines)


GROUP_ROWS = (
    ("Una fila que se imprime al cambiar el grupo", "{{GROUP:Q.C}}"),
    ("… y que se repita si el grupo sigue en otra hoja", "{{GROUP_REPEAT:Q.C}}"),
    ("Una fila que sale al comenzar el grupo, sin repetirse nunca", "{{GROUP_HEADER:Q.C}}"),
    ("Títulos de la tabla solo al inicio", "{{TABLE_HEADER:Q}}"),
    ("Títulos de la tabla en cada hoja", "{{PAGE_HEADER:Q}} o {{TABLE_HEADER_REPEAT:Q}}"),
    ("Cerrar el grupo y seguir en la misma hoja", "{{GROUP_END_NO_BREAK:Q.C}}"),
    ("Cerrar el grupo y empezar el siguiente en una hoja nueva", "{{GROUP_END:Q.C}} o {{GROUP_END_BREAK:Q.C}}"),
    ("Cerrar grupos anidados", "{{GROUP_END_N1:…}} (el más interno), {{GROUP_END_N2:…}}…"),
)


def _code(text: str) -> str:
    return "`" + _cell(text) + "`"


def _markers_in(text: str) -> str:
    """Cada {{…}} del texto como código; el resto, texto normal."""

    import re

    return re.sub(r"\{\{[^}]*\}\}", lambda match: _code(match.group(0)), text)


def _marker_row(spec: MarkerSpec) -> str:
    where = zone_text(spec) or "En cualquier lugar del Word."
    after = argument_help(spec) or ("No lleva." if spec.mask == "no" else "")
    modes = "ambos" if {"layout", "simple"} <= set(spec.modes) else "layout"
    return f"| {_code(spec.example)} | {_cell(spec.summary)} | {_cell(where)} | {_cell(after)} | {modes} |"


def markers_markdown() -> str:
    lines = [
        "# Marcadores en una página",
        "",
        GENERATED_NOTE,
        "",
        "Los marcadores se escriben en el Word entre dos llaves, sin espacios: `{{COLUMN:CONSULTA.COLUMNA}}`. "
        "La pestaña Insertar de la ventana los escribe por usted. «Q» es la consulta y «C» la columna.",
        "",
        "## ¿Qué fila de grupo uso?",
        "",
        "| Quiero… | Uso |",
        "|---|---|",
        *(f"| {_cell(want)} | {_markers_in(use)} |" for want, use in GROUP_ROWS),
        "",
    ]
    by_category: dict[str, list[MarkerSpec]] = {}
    for spec in CATALOG:
        if not spec.hidden:
            by_category.setdefault(spec.category, []).append(spec)
    order = [name for name in MARKER_ORDER if name in by_category] + \
        [name for name in by_category if name not in MARKER_ORDER]
    for category in order:
        lines += [f"## {category[:1].upper()}{category[1:]}", "",
                  "| Marcador | Qué hace | Dónde va | Después de `:` o `\\|` | Modo |", "|---|---|---|---|---|"]
        lines += [_marker_row(spec) for spec in by_category[category]]
        lines.append("")
    hidden = [spec for spec in CATALOG if spec.hidden]
    if hidden:
        lines += ["## Sinónimos antiguos", "",
                  "Se siguen aceptando, pero la paleta ya no los ofrece:", ""]
        lines += [f"- {_code(spec.example)}: {_cell(spec.summary)}" for spec in hidden]
        lines.append("")
    return "\n".join(lines)


__all__ = ["diagnostics_markdown", "markers_markdown"]
