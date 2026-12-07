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
import difflib
import re
from typing import Any


IDENT = r"[A-Z][A-Z0-9_$#]{0,29}"
# Cualquier {{...}} del texto.
TOKEN_PATTERN = re.compile(r"\{\{(.*?)\}\}", re.DOTALL)

# Comillas que Word pone al escribir (autocorrección) y su forma ASCII: dentro de un marcador
# {{ROW_IF:MES=’12’}} vale lo mismo que {{ROW_IF:MES='12'}}.
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201a": "'", "\u2032": "'",
                        "\u201c": '"', "\u201d": '"', "\u201e": '"', "\u2033": '"'})


def straight_quotes(text: str) -> str:
    """Las comillas tipográficas de dentro de cada {{...}} pasan a ser comillas rectas."""

    if text.isascii() or "{{" not in text:
        return text
    return TOKEN_PATTERN.sub(lambda match: "{{" + match.group(1).translate(QUOTES) + "}}", text)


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
    hidden: bool = False                 # se acepta, pero la paleta no lo ofrece (sinónimos viejos)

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
            "hidden": self.hidden, "row_directive": self.row_directive,
            "argument_help": argument_help(self), "zone_text": zone_text(self),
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
               argument="qualified", zones=frozenset({"group-bottom"}), printed=False, base="GROUP_BOTTOM", hidden=True,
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

# Alias explícitos (C-05): dicen en el nombre lo que el original hace sin decirlo. El lector los
# reescribe a su nombre de siempre antes de leer el Word; las plantillas existentes no cambian.
MARKER_ALIASES = {"GROUP_END_BREAK": "GROUP_END", "TABLE_HEADER_REPEAT": "PAGE_HEADER"}
ALIAS_PATTERN = re.compile(r"\{\{\s*(" + "|".join(MARKER_ALIASES) + r")(?=\s*[:|}])", re.IGNORECASE)
CATALOG += (
    MarkerSpec("GROUP_END_BREAK", "grupo", "Cierre de grupo con salto de página: igual que GROUP_END, pero lo "
               "dice en el nombre (el grupo siguiente empieza en una hoja nueva).", "{{GROUP_END_BREAK:CONSULTA.COLUMNA}}",
               argument="qualified", zones=frozenset({"data-footer", "body"}), printed=False, base="GROUP_END",
               grammar="variant", reports_name=True, row_directive=True),
    MarkerSpec("TABLE_HEADER_REPEAT", "fila", "Fila de títulos que se repite en cada página donde sigue la tabla "
               "(el mismo efecto que PAGE_HEADER, que no es el encabezado de página de Word).",
               "{{TABLE_HEADER_REPEAT:CONSULTA}}", argument="query", zones=_DATA_STATIC, printed=False,
               base="PAGE_HEADER", grammar="variant", row_directive=True),
)

SPECS: dict[str, MarkerSpec] = {spec.kind: spec for spec in CATALOG}

# Dónde va cada marcador, dicho para quien edita el Word.
_ZONE_TEXT = {
    "page": "el encabezado o el pie de Word", "body": "un párrafo del cuerpo",
    "cell": "una celda de una tabla de maquetación", "data-header": "la fila de títulos de una tabla de datos",
    "data-body": "la fila que se repite (detalle)", "data-group": "la fila de grupo",
    "data-footer": "una fila de totales o de cierre", "group-bottom": "la tabla al pie de la hoja del grupo",
}
_ZONE_ORDER = tuple(_ZONE_TEXT)


def zone_text(spec: MarkerSpec) -> str | None:
    if spec.zones is None:
        return None
    places = [_ZONE_TEXT[zone] for zone in _ZONE_ORDER if zone in spec.zones]
    return ("Solo en " + (", ".join(places[:-1]) + " o " + places[-1] if len(places) > 1 else places[0]) + "."
            if places else None)


def argument_help(spec: MarkerSpec) -> str | None:
    """Qué va después de : y de | en este marcador (| significa cosas distintas según el marcador)."""

    special = {
        "LABEL": "Después de | va el rótulo, que solo se imprime si la columna tiene valor.",
        "COLUMNS": "Anchos de cada tabla en mm, separados por comas; después de |, la separación entre ellas en mm.",
        "TABLE": "Nombre de la tabla; después de |, el número de columna (1, 2…).",
        "AFTER": "Nombre de la tabla vecina que esta espera.",
        "ROW_IF": "PARAMETRO='valor': un parámetro VARCHAR2 del proyecto y el valor entre comillas simples.",
        "SHOW_IF": "Columnas de la consulta de la tabla, separadas por comas.",
    }
    if spec.kind in special:
        return special[spec.kind]
    if spec.mask == "optional":
        return "Opcional: después de | va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas)."
    return None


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


# ------------------------------------------------------------------ marcadores mal escritos
# Tipos escritos en español o abreviados: el error más común de quien empieza.
SPANISH_KINDS = {
    "COLUMNA": "COLUMN", "COLUMNAS": "COLUMN", "COLUM": "COLUMN", "COL": "COLUMN",
    "SUMA": "SUM", "TOTAL": "SUM", "CAMPO": "FIELD", "VALOR": "FIELD", "DATO": "FIELD",
    "GRUPO": "GROUP", "FIN_GRUPO": "GROUP_END", "PROMEDIO": "AVG", "MEDIA": "AVG",
    "CONTAR": "COUNT", "CUENTA": "COUNT", "CANTIDAD": "COUNT", "PAGINA": "PAGE", "PAGINAS": "PAGES",
    "TITULO": "REPORT_TITLE", "USUARIO": "APP_USER", "FECHA": "GENERATED_AT", "ETIQUETA": "LABEL",
    "ROTULO": "LABEL", "MANTENER": "KEEP", "FIN_MANTENER": "KEEP_END", "AJUSTAR": "WRAP",
}


@dataclass(frozen=True, slots=True)
class MarkerHint:
    """Qué está mal en un marcador que no se reconoce y, si es inequívoco, cómo queda corregido."""

    message: str
    fix: str | None = None               # el texto interior corregido (sin las llaves)
    suggestion: str | None = None


def _known_kinds() -> list[str]:
    return [spec.kind for spec in CATALOG if spec.kind != "GROUP_END_N"]


def diagnose_marker(inner: str) -> MarkerHint:
    """Motivo de un {{...}} que no se reconoce: espacios de más, formato vacío, tipo mal escrito
    («¿Quiso decir…?»), nombre que falta, que sobra o que no es válido."""

    text = inner.strip()
    head, bar, mask = text.partition("|")
    compact = re.sub(r"\s*([:.])\s*", r"\1", head.strip())
    empty_mask = bool(bar) and not mask.strip()
    candidate = compact + (bar + mask if bar and not empty_mask else "")
    head_spec = spec_for(compact.partition(":")[0].strip().upper())
    if empty_mask and head_spec is not None and head_spec.mask == "required":
        return MarkerHint(f"{head_spec.kind} debe incluir el rótulo después de |. Ejemplo: {head_spec.example}.")
    if candidate != text and MARKER_PATTERN.match(candidate.upper()):
        if empty_mask:
            return MarkerHint("Después de | va un formato (por ejemplo 999,990.00 o DD/MM/YYYY) o nada.", candidate)
        return MarkerHint("Sobran espacios dentro del marcador: se escribe todo junto.", candidate)
    kind_text, colon, rest = candidate.partition(":")
    kind = kind_text.strip().upper()
    if len(kind) > 40:
        kind = kind[:40] + "…"
    if re.fullmatch(r"GROUP_END_N0+", kind):
        return MarkerHint("Los niveles de GROUP_END_N empiezan en 1: N1 es el grupo más interno.",
                          "GROUP_END_N1" + colon + rest)
    if spec_for(kind) is None:
        options = []
        if kind in SPANISH_KINDS:
            options = [SPANISH_KINDS[kind]]
        else:
            squeezed = {name.replace("_", ""): name for name in _known_kinds()}
            options = ([squeezed[kind.replace("_", "")]] if kind.replace("_", "") in squeezed
                       else difflib.get_close_matches(kind, _known_kinds(), n=3, cutoff=0.7))
        valid = [option for option in options
                 if MARKER_PATTERN.match((MARKER_ALIASES.get(option, option) + colon + rest).upper())]
        if len(valid) == 1:
            return MarkerHint(f"El tipo {kind} no existe. ¿Quiso decir {valid[0]}?", valid[0] + colon + rest)
        if options:
            return MarkerHint(f"El tipo {kind} no existe. ¿Quiso decir {' o '.join(options)}?",
                              suggestion="Use un tipo de la pestaña Insertar de la ventana.")
        return MarkerHint(f"El tipo {kind or '(vacío)'} no existe.",
                          suggestion="Use un tipo de la pestaña Insertar de la ventana, por ejemplo "
                                     "{{COLUMN:CONSULTA.COLUMNA}} o {{FIELD:NOMBRE}}.")
    spec = spec_for(kind)
    name = rest.partition("|")[0] if colon else ""
    if spec.grammar == "directive":
        return MarkerHint(f"{kind} está mal escrito. Ejemplo: {spec.example}.")
    if needs_name(kind) and not (colon and name):
        return MarkerHint(f"A {kind} le falta el nombre. Ejemplo: {spec.example}.")
    if not needs_name(kind) and colon:
        fixed = kind + (bar + mask if bar and not empty_mask else "")
        return MarkerHint(f"{kind} no lleva nombre: se escribe {{{{{kind}}}}}.",
                          fixed if MARKER_PATTERN.match(fixed.upper()) else None)
    if name and not re.fullmatch(rf"{IDENT}(?:\.{IDENT})?", name.strip().upper()):
        return MarkerHint(f"El nombre «{name}» no es válido.",
                          suggestion="Use CONSULTA.COLUMNA o NOMBRE: letras sin tildes, números y _, empezando "
                                     "por una letra y de hasta 30 caracteres cada parte.")
    if spec.mask == "required" and not (bar and mask.strip()):
        return MarkerHint(f"{kind} debe incluir el rótulo después de |. Ejemplo: {spec.example}.")
    if bar and spec.mask == "no":
        fixed = kind + colon + rest.partition("|")[0]
        return MarkerHint(f"{kind} no admite formato después de |.",
                          fixed if MARKER_PATTERN.match(fixed.upper()) else None)
    return MarkerHint("El formato después de | no es válido (hasta 60 caracteres, sin llaves ni otra |).")
