"""Catálogo único de los marcadores que se escriben en el Word.

Es la única declaración de la gramática de los marcadores: el lector del Word
(modo simple y modo layout), la vista previa y la interfaz (paleta para
insertar marcadores) leen de aquí. Para agregar o cambiar un marcador se edita
este archivo; los patrones de reconocimiento se derivan de él.

Cada marcador indica:

- ``argument``: qué va después de los dos puntos.
    ``none``       sin argumento: ``{{PAGE}}``.
    ``name``       un nombre o CONSULTA.COLUMNA: ``{{FIELD:NOMBRE}}``, ``{{FIELD:Q.COL}}``.
    ``qualified``  CONSULTA.COLUMNA (con el RDF cargado, también el nombre del campo de Reports).
    ``query``      CONSULTA (o CONSULTA.COLUMNA): ``{{TABLE_HEADER:Q}}``.
    ``condition``, ``columns``, ``widths``, ``table``: sintaxis propia de la directiva.
- ``mask``: si admite formato después de ``|`` (``no``, ``optional``, ``required``).
- ``zones``: dónde se admite en modo layout (``None``: en cualquier lugar). Las zonas son las
  del lector: ``page`` (encabezado/pie de Word), ``body`` (párrafo del cuerpo), ``cell``
  (tabla sin fila de detalle), ``data-header``, ``data-group``, ``data-body`` (fila que se
  repite), ``data-footer`` y ``group-bottom`` (tabla {{GROUP_BOTTOM:...}}).
- ``printed``: si imprime un valor o es una directiva que no se imprime.
"""

from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Any


IDENT = r"[A-Z][A-Z0-9_$#]{0,29}"
# Cualquier {{...}} del texto.
TOKEN_PATTERN = re.compile(r"\{\{(.*?)\}\}", re.DOTALL)

SIMPLE = frozenset({"simple"})
LAYOUT = frozenset({"layout"})
BOTH = frozenset({"simple", "layout"})

# Zonas del modo layout (ver el docstring del módulo).
_DATA_STATIC = frozenset({"data-header", "data-group", "data-footer"})


@dataclass(frozen=True, slots=True)
class MarkerSpec:
    kind: str
    category: str
    summary: str
    example: str
    argument: str = "none"
    mask: str = "no"
    zones: frozenset[str] | None = None
    modes: frozenset[str] = LAYOUT
    printed: bool = True
    base: str | None = None              # tipo con que se valida (AVG -> SUM); None: el propio
    regex: str | None = None             # fragmento del patrón; None: el propio nombre
    grammar: str = "marker"              # marker: {{TIPO[:NOMBRE][|FORMATO]}}; directive: sintaxis propia; variant: cubierto por otro
    reports_name: bool = False           # con el RDF, admite el nombre del campo de Reports sin la consulta
    value: bool = False                  # dato que se imprime y necesita un nombre (marcador sin completar)
    row_directive: bool = False          # marca de fila de tabla de datos que no se imprime
    pair: str | None = None              # marca que cierra la región (KEEP -> KEEP_END)

    @property
    def validation_kind(self) -> str:
        return self.base or self.kind

    def to_dict(self) -> dict[str, Any]:
        """Descripción para la interfaz (paleta) y la documentación."""

        return {
            "kind": self.kind, "category": self.category, "summary": self.summary, "example": self.example,
            "argument": self.argument, "mask": self.mask,
            "zones": sorted(self.zones) if self.zones is not None else None,
            "modes": sorted(self.modes), "printed": self.printed, "pair": self.pair, "grammar": self.grammar,
        }


# El orden es el de reconocimiento del patrón general (MARKER_PATTERN).
CATALOG: tuple[MarkerSpec, ...] = (
    MarkerSpec("PAGE", "página", "Número de la página actual.", "{{PAGE}}", zones=frozenset({"page"})),
    MarkerSpec("PAGES", "página", "Cantidad total de páginas.", "{{PAGE}} DE {{PAGES}}", zones=frozenset({"page"})),
    MarkerSpec("REPORT_TITLE", "sistema", "Título del reporte (title del proyecto).", "{{REPORT_TITLE}}",
               modes=BOTH),
    MarkerSpec("APP_USER", "sistema", "Usuario de APEX que genera el reporte.", "{{APP_USER}}", modes=BOTH),
    MarkerSpec("GENERATED_AT", "sistema", "Fecha y hora de generación.", "{{GENERATED_AT|DD/MM/YYYY}}",
               mask="optional", modes=BOTH),
    MarkerSpec("AUTO", "valor", "Campo del RDF: el compilador decide si es FIELD, COLUMN o SUM según la fila.",
               "{{AUTO:F_NOMBRE}}", argument="name", mask="optional", reports_name=True, value=True),
    MarkerSpec("FIELD", "valor", "Un valor aislado: parámetro, constante o primera fila de una consulta.",
               "{{FIELD:CONSULTA.COLUMNA}}", argument="name", mask="optional", modes=BOTH,
               reports_name=True, value=True),
    MarkerSpec("LABEL", "valor", "Rótulo que solo aparece si la columna tiene valor.",
               "{{LABEL:CONSULTA.COLUMNA|Observación:}}", argument="name", mask="required"),
    MarkerSpec("COLUMN", "valor", "Valor de cada registro: la fila que lo contiene se repite por registro.",
               "{{COLUMN:CONSULTA.COLUMNA}}", argument="qualified", mask="optional",
               zones=frozenset({"data-body", "data-group"}), modes=BOTH, reports_name=True, value=True),
    MarkerSpec("SUM", "total", "Suma de la columna en la tabla, el grupo que se abre o el que se cierra.",
               "{{SUM:CONSULTA.COLUMNA|FM999G999G990D00}}", argument="qualified", mask="optional",
               zones=_DATA_STATIC, reports_name=True, value=True),
    MarkerSpec("AVG", "total", "Promedio de los valores no nulos (mismo ámbito que SUM).",
               "{{AVG:CONSULTA.COLUMNA|990.00}}", argument="qualified", mask="optional",
               zones=_DATA_STATIC, base="SUM", reports_name=True, value=True),
    MarkerSpec("COUNT", "total", "Cantidad de valores no nulos (mismo ámbito que SUM).",
               "{{COUNT:CONSULTA.COLUMNA}}", argument="qualified", mask="optional",
               zones=_DATA_STATIC, base="SUM", reports_name=True, value=True),
    MarkerSpec("TABLE_HEADER", "fila", "Fila de títulos que solo se imprime al inicio de la tabla.",
               "{{TABLE_HEADER:CONSULTA}}", argument="query", zones=_DATA_STATIC, printed=False,
               row_directive=True),
    MarkerSpec("PAGE_HEADER", "fila", "Fila de títulos que se repite en cada página donde continúa la tabla.",
               "{{PAGE_HEADER:CONSULTA}}", argument="query", zones=_DATA_STATIC, printed=False,
               row_directive=True),
    MarkerSpec("GROUP_HEADER", "fila", "Fila que se imprime al comenzar cada grupo y no se repite al continuar.",
               "{{GROUP_HEADER:CONSULTA.COLUMNA}}", argument="qualified", zones=_DATA_STATIC, printed=False,
               row_directive=True),
    MarkerSpec("GROUP_REPEAT", "grupo", "Fila de grupo que además se repite al continuar el grupo en otra página.",
               "{{GROUP_REPEAT:CONSULTA.COLUMNA}}", argument="qualified", zones=frozenset({"data-group"}),
               printed=False, base="GROUP", reports_name=True, row_directive=True),
    MarkerSpec("GROUP_BOTTOM", "grupo", "Tabla que va al pie de la hoja en cada cierre de grupo.",
               "{{GROUP_BOTTOM:CONSULTA.COLUMNA}}", argument="qualified", zones=frozenset({"group-bottom"}),
               printed=False, reports_name=True, row_directive=True),
    MarkerSpec("KEEP_BOTTOM", "grupo", "Sinónimo de GROUP_BOTTOM.", "{{KEEP_BOTTOM:CONSULTA.COLUMNA}}",
               argument="qualified", zones=frozenset({"group-bottom"}), printed=False, base="GROUP_BOTTOM",
               reports_name=True, row_directive=True),
    MarkerSpec("WRAP", "región", "La celda ajusta su texto en varias líneas.", "{{WRAP}}", printed=False),
    MarkerSpec("REPORT_BOTTOM", "región", "Desde este párrafo, el contenido va al pie de la última hoja (firmas).",
               "{{REPORT_BOTTOM}}", zones=frozenset({"body"}), printed=False),
    MarkerSpec("KEEP_END", "región", "Cierra el bloque que se imprime en una sola hoja.", "{{KEEP_END}}",
               zones=frozenset({"body", "cell"}) | _DATA_STATIC, printed=False),
    MarkerSpec("KEEP", "región", "Abre un bloque que se imprime completo en una misma hoja.", "{{KEEP}}",
               zones=frozenset({"body", "cell"}) | _DATA_STATIC, printed=False, pair="KEEP_END"),
    MarkerSpec("GROUP_END", "grupo", "Cierre de grupo: estas filas se imprimen al terminar cada grupo; "
               "el siguiente grupo empieza en una hoja nueva.", "{{GROUP_END:CONSULTA.COLUMNA}}",
               argument="qualified", zones=frozenset({"data-footer", "body"}), printed=False,
               regex="GROUP_END(?:_N[1-9][0-9]*|_NO_BREAK)?", reports_name=True, row_directive=True),
    MarkerSpec("GROUP", "grupo", "Fila de grupo: se imprime cada vez que cambia el valor (ruptura).",
               "{{GROUP:CONSULTA.COLUMNA}}", argument="qualified", zones=frozenset({"data-group"}),
               printed=False, reports_name=True, row_directive=True, pair="GROUP_END"),
    # Variantes de GROUP_END (el patrón de GROUP_END ya las reconoce).
    MarkerSpec("GROUP_END_NO_BREAK", "grupo", "Cierre de grupo sin salto de página.",
               "{{GROUP_END_NO_BREAK:CONSULTA.COLUMNA}}", argument="qualified",
               zones=frozenset({"data-footer", "body"}), printed=False, base="GROUP_END", grammar="variant",
               reports_name=True, row_directive=True),
    MarkerSpec("GROUP_END_N", "grupo", "Cierre de grupos anidados: N1 es el más interno; cada número mayor, "
               "uno más externo.", "{{GROUP_END_N1:CONSULTA.COLUMNA}}", argument="qualified",
               zones=frozenset({"data-footer", "body"}), printed=False, base="GROUP_END", grammar="variant",
               reports_name=True, row_directive=True),
    # Directivas con sintaxis propia (no pasan por MARKER_PATTERN).
    MarkerSpec("SHOW_IF", "visibilidad", "La fila (o el grupo) se imprime si alguna columna es distinta de 0.",
               "{{SHOW_IF:CONSULTA.COL1, CONSULTA.COL2}}", argument="columns",
               zones=frozenset({"data-body", "data-group"}), printed=False, grammar="directive"),
    MarkerSpec("HIDE_EMPTY", "visibilidad", "El grupo no se imprime si no le quedan filas visibles.",
               "{{HIDE_EMPTY}}", zones=frozenset({"data-group"}), printed=False, grammar="directive"),
    MarkerSpec("SHOW_EMPTY", "visibilidad", "El grupo padre se imprime aunque el detalle no tenga filas.",
               "{{SHOW_EMPTY}}", zones=frozenset({"data-group"}), printed=False, grammar="directive"),
    MarkerSpec("ROW_IF", "visibilidad", "La fila estática se imprime solo si el parámetro tiene ese valor.",
               "{{ROW_IF:MES='12'}}", argument="condition", zones=frozenset({"cell"}), printed=False,
               grammar="directive"),
    MarkerSpec("COLUMNS", "columnas", "Abre tablas lado a lado: anchos en mm y separación.",
               "{{COLUMNS:80,80|6}}", argument="widths", zones=frozenset({"body"}), printed=False,
               grammar="directive", pair="COLUMNS_END"),
    MarkerSpec("COLUMNS_END", "columnas", "Cierra las tablas lado a lado.", "{{COLUMNS_END}}",
               zones=frozenset({"body"}), printed=False, grammar="directive"),
    MarkerSpec("TABLE", "columnas", "Nombra la tabla siguiente y elige su columna.", "{{TABLE:A|1}}",
               argument="table", zones=frozenset({"body"}), printed=False, grammar="directive"),
    MarkerSpec("AFTER", "columnas", "La tabla espera además al final de otra tabla vecina.",
               "{{TABLE:C|2}}{{AFTER:A}}", argument="table", zones=frozenset({"body"}), printed=False,
               grammar="directive"),
)

SPECS: dict[str, MarkerSpec] = {spec.kind: spec for spec in CATALOG}


def _alternation(specs: list[MarkerSpec]) -> str:
    return "|".join(spec.regex or spec.kind for spec in specs)


def _kinds(predicate) -> list[MarkerSpec]:
    return [spec for spec in CATALOG if spec.grammar == "marker" and predicate(spec)]


# {{TIPO[:NOMBRE][|FORMATO]}} del modo layout (sobre el texto interior, en mayúsculas).
MARKER_PATTERN = re.compile(
    rf"^(?P<kind>{_alternation(_kinds(lambda spec: 'layout' in spec.modes))})"
    rf"(?::(?P<name>{IDENT}(?:\.{IDENT})?))?(?:\|(?P<mask>[^{{}}|]{{1,60}}))?$"
)
# Con el RDF: el nombre del campo de Reports sin la consulta ({{COLUMN:F_115}}).
UNQUALIFIED_PATTERN = re.compile(
    rf"^\s*(?P<kind>{_alternation(_kinds(lambda spec: spec.reports_name))})\s*:\s*(?P<name>[^|.\s][^|.]*?)\s*"
    rf"(?:\|(?P<mask>[^{{}}|]{{1,60}}))?$",
    re.IGNORECASE,
)
# Marca de fila de una tabla de datos (vincula la fila a un grupo o la marca como encabezado):
# se quita del texto, no se imprime.
ROW_DIRECTIVE_PATTERN = re.compile(
    rf"\{{\{{\s*(?:{_alternation(_kinds(lambda spec: spec.row_directive))})\s*:\s*{IDENT}(?:\.{IDENT})?\s*\}}\}}",
    re.IGNORECASE,
)
# Marcador con el tipo pero sin nombre (plantillas generadas por IA): {{COLUMN:}}.
EMPTY_MARKER_PATTERN = re.compile(
    rf"^\s*({_alternation(_kinds(lambda spec: spec.value))})\s*:\s*(\|.*)?$", re.IGNORECASE | re.DOTALL
)
# Valor ya compilado en el texto del layout: {{COLUMN:Q.COL|FORMATO}} (vista previa).
VALUE_PATTERN = re.compile(
    rf"\{{\{{({_alternation(_kinds(lambda spec: spec.value))}):"
    rf"([A-Z][A-Z0-9_$#]*(?:\.[A-Z][A-Z0-9_$#]*)?)(?:\|([^{{}}]+))?\}}\}}"
)
# Marcadores sin argumento del modo simple ({{REPORT_TITLE}}, {{APP_USER}}, {{GENERATED_AT}}).
SIMPLE_BUILTINS = frozenset(spec.kind for spec in CATALOG
                            if "simple" in spec.modes and spec.argument == "none")

# Directivas con sintaxis propia.
#   {{SHOW_IF:Q.A, Q.B}} en la fila de detalle: la fila se imprime si alguna columna es <> 0.
#   {{SHOW_IF:Q.A, Q.B}} en una fila {{GROUP:}}: el grupo se imprime si alguna SUMA del grupo es <> 0.
SHOW_IF_PATTERN = re.compile(r"\{\{\s*SHOW_IF\s*:\s*([^{}]*?)\s*\}\}", re.IGNORECASE)
# {{ROW_IF:MES='12'}} en una celda condiciona toda la fila estática a un parámetro de texto.
ROW_IF_PATTERN = re.compile(r"\{\{\s*ROW_IF\s*:\s*([A-Z][A-Z0-9_$#]*)\s*=\s*'((?:[^'{}\r\n]|'')+)'\s*\}\}", re.IGNORECASE)
#   {{HIDE_EMPTY}} en una fila {{GROUP:}}: el grupo no se imprime si no le quedan filas visibles.
HIDE_EMPTY_PATTERN = re.compile(r"\{\{\s*HIDE_EMPTY\s*\}\}", re.IGNORECASE)
#   {{SHOW_EMPTY}} en la fila {{GROUP:}} de la consulta padre (Data Link): el grupo se imprime aunque
#   la consulta del detalle no tenga filas para él (como un marco padre de Reports sin hijos).
SHOW_EMPTY_PATTERN = re.compile(r"\{\{\s*SHOW_EMPTY\s*\}\}", re.IGNORECASE)
# Directivas de disposición lateral: párrafos propios fuera de tablas.
SIDE_DIRECTIVE = re.compile(r"\{\{\s*(?:COLUMNS(?:_END)?|TABLE|AFTER)\b", re.IGNORECASE)


def spec_for(kind: str) -> MarkerSpec | None:
    """La definición de un tipo tal como se escribe (GROUP_END_N2 -> la variante GROUP_END_N)."""

    kind = kind.upper()
    if re.fullmatch(r"GROUP_END_N[1-9][0-9]*", kind):
        return SPECS["GROUP_END_N"]
    return SPECS.get(kind)


def base_kind(kind: str) -> str:
    """Tipo con que se valida un marcador: AVG/COUNT -> SUM, GROUP_REPEAT -> GROUP, KEEP_BOTTOM ->
    GROUP_BOTTOM, GROUP_END_N1 y GROUP_END_NO_BREAK -> GROUP_END."""

    spec = spec_for(kind)
    return spec.validation_kind if spec is not None else kind.upper()


def zones_for(kind: str) -> frozenset[str] | None:
    """Zonas donde se admite el tipo (de validación); None si se admite en cualquier lugar."""

    spec = SPECS.get(base_kind(kind))
    return spec.zones if spec is not None else None


def needs_name(kind: str) -> bool:
    spec = SPECS.get(base_kind(kind))
    return spec is not None and spec.argument != "none"


def format_marker(kind: str, name: str | None = None, mask: str | None = None) -> str:
    """El marcador como se escribe en el Word: format_marker("SUM", "Q.MONTO", "990.00")."""

    kind = kind.upper()
    spec = spec_for(kind)
    if spec is None or spec.grammar == "directive":
        raise ValueError(f"{kind} no es un marcador de la forma {{{{TIPO:NOMBRE}}}}.")
    if (spec.argument == "none") != (name is None):
        raise ValueError(f"{kind} " + ("no lleva nombre." if spec.argument == "none" else "requiere un nombre."))
    if mask is not None and spec.mask == "no":
        raise ValueError(f"{kind} no admite formato.")
    if mask is None and spec.mask == "required":
        raise ValueError(f"{kind} requiere el texto después de |.")
    if name is not None and not re.fullmatch(rf"{IDENT}(?:\.{IDENT})?", name.upper()):
        raise ValueError(f"Nombre no válido: {name!r}.")
    text = kind + (f":{name.upper()}" if name is not None else "") + (f"|{mask}" if mask is not None else "")
    if not MARKER_PATTERN.match(text):
        raise ValueError(f"Marcador no válido: {{{{{text}}}}}.")
    return "{{" + text + "}}"


def catalog(mode: str = "layout") -> list[dict[str, Any]]:
    """Los marcadores de un modo, para la paleta de la interfaz y la documentación."""

    return [spec.to_dict() for spec in CATALOG if mode in spec.modes]
