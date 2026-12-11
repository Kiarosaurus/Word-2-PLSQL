"""Lectura de plantillas Word en modo layout (varias tablas, maquetación libre).

El modo layout traduce el documento completo a una descripción JSON que el
intérprete PL/SQL ``RPT_LAYOUT`` dibuja con ``RPT_PDF``:

- párrafos (bloque ``P``) con varias líneas y estilos por fragmento;
- tablas de maquetación (``G``): bordes por celda (visibles, blancos o sin
  borde), rellenos, celdas combinadas en horizontal y marcadores escalares;
- tablas de datos (``D``): la fila con ``{{COLUMN:CONSULTA.COLUMNA}}`` se repite
  por cada registro; las filas anteriores son cabecera (se repite en cada
  página) y las posteriores, totales con ``{{SUM:CONSULTA.COLUMNA}}``;
  ``{{GROUP:CONSULTA.COLUMNA}}`` vincula una fila estática a una ruptura de grupo;
- encabezado y pie de Word, que admiten ``{{PAGE}}`` y ``{{PAGES}}``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from copy import deepcopy
from hashlib import sha256
from pathlib import Path
import re
from typing import Any

from docx import Document
from docx.enum.text import WD_UNDERLINE, WD_LINE_SPACING
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .messages import explain_error
from .diagnostics import Diagnostics
from .layout_images import PictureError, alt_text, read_picture
from .markers import (
    GROUP_OPENERS,
    HIDE_EMPTY_PATTERN,
    IDENT,
    MARKER_PATTERN,
    QUOTES,
    ROW_DIRECTIVE_PATTERN,
    SHOW_EMPTY_PATTERN,
    SHOW_IF_NONZERO_PATTERN,
    SHOW_IF_PARAM_PATTERN,
    SIDE_DIRECTIVE,
    TOKEN_PATTERN,
    UNQUALIFIED_PATTERN,
    base_kind,
    diagnose_marker,
    needs_name as marker_needs_name,
    straight_quotes,
    zones_for,
)
from .docx_reader import (
    FONT_MAP,
    MARKERS,
    _effective_bold,
    _effective_color,
    _effective_font_name,
    _effective_size,
    _scan_prohibited_elements,
    _validate_page_size,
)
from .placeholders import report_empty_marker
from . import reports_names
from .reports_model import ascii_name
from .security import inspect_docx_zip
from .source_map import SourceLocator, build_source_map


TWIP_MM = 25.4 / 1440
PT_MM = 25.4 / 72
# Gramática de los marcadores: ver markers.py (catálogo único).
# Marcador escrito con una sola llave por lado: {KEEP}, {FIELD:Q.X}.
SINGLE_BRACE_PATTERN = re.compile(r"(?<!\{)\{([^{}\r\n]{1,120})\}(?!\})")

FONT_STYLE = {(False, False): 1, (True, False): 2, (False, True): 3, (True, True): 4}
BORDER_STYLES = {"single", "thick", "dotted", "dashed", "dashSmallGap", "dotDash", "dotDotDash", "double", "triple"}


def ascii_markers(text: str) -> str:
    """Nombres de los marcadores sin tildes ni eñes (la máscara tras «|» no se toca).

    {{FIELD:CAJA.CF_CONCLUSIÓN}} -> {{FIELD:CAJA.CF_CONCLUSION}}: el modelo de Reports usa
    nombres internos ASCII, y el nombre original del .rdf sigue siendo válido en el Word.
    """

    if text.isascii() or "{{" not in text:
        return text

    def replace(match: re.Match) -> str:
        inner = match.group(1)
        name, bar, mask = inner.partition("|")
        return "{{" + ascii_name(name.translate(QUOTES)) + bar + mask + "}}"

    return TOKEN_PATTERN.sub(replace, text)


def _base_marker_kind(kind: str) -> str:
    """AVG/COUNT -> SUM, GROUP_REPEAT -> GROUP, GROUP_END_NO_BREAK -> GROUP_END_BREAK (cierres de grupo)."""

    return base_kind(kind)


# Zonas fuera de las tablas de datos donde {{SHOW_IF_NONZERO}} condiciona un párrafo (layout: "si").
STATIC_SHOW_IF = frozenset({"body", "cell"})


@dataclass(slots=True)
class LayoutTemplate:
    source_path: Path
    source_sha256: str
    layout: dict[str, Any]
    queries: dict[str, set[str]] = field(default_factory=dict)   # consulta -> columnas usadas
    fields: set[str] = field(default_factory=set)                # {{FIELD:NOMBRE}} sin consulta
    data_tables: list[str] = field(default_factory=list)
    pending: list[str] = field(default_factory=list)             # trabajo manual detectado con Reports
    # Lugar en el Word de cada nodo leído, por id del nodo (source_map.py). No va a layout.json.
    origins: dict[int, tuple[dict[str, Any], dict[str, Any]]] = field(default_factory=dict)
    # "QUERY:CAJA" / "FIELD:FIRMANTE" -> (origen, ubicación) del primer marcador que los usa.
    places: dict[str, tuple[dict[str, Any] | None, str]] = field(default_factory=dict)
    # Párrafos fuera de las tablas de datos (cuerpo y celdas): sus FIELD (como se escribieron y
    # resueltos), sus LABEL_IF, su texto fijo y su {{SHOW_IF_NONZERO}}. Con ellos se comparan los disparadores
    # de campos y textos del RDF (layout_compiler._object_triggers). No va a layout.json.
    paragraphs: list[dict[str, Any]] = field(default_factory=list)

    def copy_origin(self, original: dict[str, Any], copy: dict[str, Any]) -> None:
        """Un nodo copiado al compilar (por ejemplo, con «bottom_only») conserva el lugar del original."""

        record = self.origins.get(id(original))
        if record is not None and record[0] is original:
            self.origins[id(copy)] = (copy, record[1])

    @property
    def source_map(self) -> dict[str, dict[str, Any]]:
        """Ruta de cada nodo del layout actual -> su lugar en el Word."""

        return build_source_map(self.layout, self.origins)


def _word_columns(section: Any, content_width: float) -> dict[str, Any] | None:
    """Anchos y orígenes de las columnas nativas, en mm y de izquierda a derecha."""
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        return None
    children = list(cols.findall(qn("w:col")))
    count = int(cols.get(qn("w:num"), str(len(children) or 1)))
    if count == 1:
        return None
    if count not in {2, 3}:
        raise ValueError("Solo se admiten dos o tres columnas de Word.")
    if cols.get(qn("w:rtl"), "0") not in {"0", "false", "off"}:
        raise ValueError("Las columnas de Word deben ordenarse de izquierda a derecha.")
    if cols.get(qn("w:sep"), "0") not in {"0", "false", "off"}:
        raise ValueError("Desactive la línea separadora de las columnas de Word.")
    gap = int(cols.get(qn("w:space"), "720")) * TWIP_MM
    if cols.get(qn("w:equalWidth"), "1") in {"0", "false", "off"}:
        if len(children) != count:
            raise ValueError("Faltan anchos de las columnas desiguales de Word.")
        widths = [int(col.get(qn("w:w"), "0")) * TWIP_MM for col in children]
        gaps = [int(col.get(qn("w:space"), str(round(gap / TWIP_MM)))) * TWIP_MM
                for col in children[:-1]]
    else:
        widths = [(content_width - gap * (count - 1)) / count] * count
        gaps = [gap] * (count - 1)
    if any(w <= 0 for w in widths) or any(g < 0 for g in gaps) or sum(widths) + sum(gaps) > content_width + 0.05:
        raise ValueError("Los anchos y separaciones de las columnas de Word deben ser positivos y caber entre los márgenes (se admite separación cero).")
    offsets = [sum(widths[:i]) + sum(gaps[:i]) for i in range(count)]
    return {"widths": widths, "gap": 0, "offsets": offsets, "native": True}


def _native_column_items(document: Any, diagnostics: Diagnostics, content_width: float
                         ) -> tuple[list[Any], dict[Any, dict[str, Any]], dict[Any, int]]:
    """Normaliza secciones/saltos a los mismos grupos laterales, sin modificar el XML original.

    Los párrafos y tablas originales se mantienen para conservar los índices de revisión.
    Solo las directivas de apertura/cierre son nodos sintéticos que nunca se imprimen.
    """
    sections = list(document.sections)
    configs = []
    for index, section in enumerate(sections, 1):
        try:
            configs.append(_word_columns(section, content_width))
        except (ValueError, TypeError, OverflowError) as exc:
            diagnostics.error("LAYOUT-SIDE-002", f"Columnas de Word inválidas: {exc}", location=f"Sección {index}")
            configs.append(None)
    items = list(document.element.body.iterchildren())
    if not any(configs):
        if len(sections) != 1:
            diagnostics.error("DOCX-STRUCT-002", "Varias secciones solo se admiten para distribuir tablas en columnas de Word.")
        return items, {}, {}

    first = sections[0]
    properties = ("page_width", "page_height", "orientation", "left_margin", "right_margin", "top_margin", "bottom_margin",
                  "header_distance", "footer_distance", "gutter")
    references = {(node.tag, node.get(qn("w:type"))): node.get(qn("r:id"))
                  for node in first._sectPr if node.tag in {qn("w:headerReference"), qn("w:footerReference")}}
    for index, section in enumerate(sections):
        if any(getattr(section, name) != getattr(first, name) for name in properties):
            diagnostics.error("DOCX-STRUCT-002", "Las secciones de columnas deben conservar papel, orientación, márgenes y distancias de encabezado/pie.", location=f"Sección {index + 1}")
        if index and section.start_type != WD_SECTION_START.CONTINUOUS:
            diagnostics.error("DOCX-STRUCT-002", "Use saltos de sección continuos para entrar y salir de las columnas de Word.", location=f"Sección {index + 1}")
        if section.different_first_page_header_footer:
            diagnostics.error("DOCX-STRUCT-003", "No se admite encabezado o pie diferente en la primera página.")
        for node in section._sectPr:
            if node.tag in {qn("w:headerReference"), qn("w:footerReference")} and references.get((node.tag, node.get(qn("w:type")))) != node.get(qn("r:id")):
                diagnostics.error("DOCX-STRUCT-002", "Mantenga los encabezados y pies vinculados entre las secciones de columnas.", location=f"Sección {index + 1}")

    def directive(text: str) -> Any:
        p = OxmlElement("w:p")
        run = OxmlElement("w:r")
        node = OxmlElement("w:t")
        node.text = text
        run.append(node)
        p.append(run)
        return p

    output: list[Any] = []
    openings: dict[Any, dict[str, Any]] = {}
    lanes: dict[Any, int] = {}
    section_index = 0
    lane = 1
    at_start = True
    for child in items:
        config = configs[section_index]
        if at_start and config:
            opening = directive("{{COLUMNS:" + ",".join(f"{w:.8f}" for w in config["widths"]) + "|0}}")
            openings[opening] = config
            output.append(opening)
        at_start = False
        boundary = child.tag == qn("w:sectPr") or (child.tag == qn("w:p") and child.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None)
        raw = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip() if child.tag == qn("w:p") else ""
        breaks = [br for br in child.iter(qn("w:br")) if br.get(qn("w:type")) in {"column", "page"}]
        if config and re.search(r"\{\{\s*COLUMNS(?:_END)?\b", raw, re.IGNORECASE):
            diagnostics.error("LAYOUT-SIDE-002", "No mezcle COLUMNS/COLUMNS_END con una sección de columnas nativas de Word.")
        if config and breaks:
            if child.tag != qn("w:p") or raw or len(breaks) != 1 or breaks[0].get(qn("w:type")) != "column":
                diagnostics.error("LAYOUT-SIDE-002", "Use un salto de columna en un párrafo propio, fuera de tablas; no use saltos de página dentro del grupo.")
            else:
                lane += 1
                if lane > len(config["widths"]):
                    diagnostics.error("LAYOUT-SIDE-002", "Hay más saltos de columna que columnas disponibles en la sección.")
        elif not (boundary and not raw):
            output.append(child)
            if config:
                lanes[child] = lane
        if boundary:
            if config:
                output.append(directive("{{COLUMNS_END}}"))
            section_index += 1
            at_start, lane = True, 1
    return output, openings, lanes


def _line_has_content(line: list[dict[str, Any]]) -> bool:
    return any("img" in run or run.get("t", "").strip() for run in line)


def _paragraph_has_content(block: dict[str, Any]) -> bool:
    """Texto visible o imágenes (en línea o flotantes ancladas al párrafo)."""

    return bool(block.get("im")) or any(_line_has_content(line) for line in block.get("ln", []))


def _paragraph_has_images(block: dict[str, Any]) -> bool:
    return bool(block.get("im")) or any("img" in run for line in block.get("ln", []) for run in line)




class _Reader:
    def __init__(self, document: Any, diagnostics: Diagnostics, template: LayoutTemplate, model: Any = None) -> None:
        self.document = document
        self.diagnostics = diagnostics
        self.template = template
        self.model = model          # ReportsModel opcional: resuelve nombres de Oracle Reports
        self._border_cache: dict[Any, list[Any] | None] = {}
        self._native_items: list[Any] | None = None
        self._native_openings: dict[Any, dict[str, Any]] = {}
        self._native_lanes: dict[Any, int] = {}
        self._cell_fields: dict[Any, set[str]] = {}   # celda de Word -> campos de Reports que contenía
        self._origins: dict[str, str] = {}             # marcador reescrito -> como está escrito (párrafo actual)
        self._cell_origins: dict[Any, dict[str, str]] = {}  # celda -> sus marcadores reescritos y originales
        self._context: str | None = None               # texto (original) del párrafo que se revisa
        self._current_paragraph: Any = None            # párrafo de Word que se revisa (para la copia de revisión)
        self.explicit = False                          # "explicit": true: las inferencias de tabla son errores
        self._current_token: str | None = None         # marcador que se revisa (reescrito)
        self._p_index: dict[Any, dict[Any, int]] = {}  # raíz XML -> posición de cada párrafo
        self._pictures: dict[Any, dict[str, Any] | None] = {}  # w:drawing leído -> su imagen (None: con error)
        # Mapa de origen (source_map.py): lugar del Word de cada nodo leído, por id del nodo.
        self.locator = SourceLocator()
        self._group_levels: dict[tuple[int | None, int, str], int] = {}
        self.diagnostics.group_levels = self._group_levels
        self._footer_levels: dict[int, int] = {}
        self._node_origins: dict[int, tuple[dict[str, Any], dict[str, Any]]] = {}
        # Marcadores con nombres del SQL que se leen con su nombre de Reports (reports_names.py):
        # párrafo -> {como se leen: como están escritos en el Word}.
        self._annotated: dict[Any, dict[str, str]] = {}
        self._locations: dict[Any, tuple[str, int]] = {}   # párrafo -> (parte, posición) en el archivo
        normal = document.styles["Normal"].font
        self.default_size = float(normal.size.pt) if normal.size is not None else 11.0

    # ------------------------------------------------------------- marcadores
    def resolve_text(self, text: str, location: str,
                     auto_kind: str | dict[str, str] | None = "FIELD", *, collect: bool = True) -> str:
        """Con el Modelo de Datos de Reports, completa la consulta de los marcadores.

        {{COLUMN:F_115}} o {{COLUMN:INTERES2}} -> {{COLUMN:AMORTIZACIONES.INTERES2|99,999.00}}

        ``collect``: anotar cada cambio en Diagnostics.reports_names (para «Ver nombres del SQL»);
        False si el texto no es el del párrafo (nombres de SHOW_IF_NONZERO, imágenes).
        """

        original_text = text
        text = ascii_markers(text)
        if self.model is None or "{{" not in text:
            self._remember_origins(original_text, text)
            return text

        changed: dict[int, dict[str, Any]] = {}
        positions = iter(range(1 << 30))

        def replace(match: re.Match) -> str:
            position = next(positions)
            unqualified = UNQUALIFIED_PATTERN.match(match.group(1))
            if unqualified is None:
                return match.group(0)
            marker_kind = unqualified.group("kind").upper()
            kind = _base_marker_kind(marker_kind)
            name = unqualified.group("name").strip()
            if kind == "AUTO":
                inferred = auto_kind.get(name.upper()) if isinstance(auto_kind, dict) else auto_kind
                if inferred is None:
                    return match.group(0)
                kind = inferred
                marker_kind = inferred
            resolution = self.model.resolve(kind, name)
            if resolution is None:
                if kind != "FIELD":
                    suggestions = self.model.suggestions(name)
                    self._error(
                        "LAYOUT-TOKEN-009",
                        f"{match.group(0)}: {name} no existe en el Modelo de Datos de Reports.",
                        location=location,
                        suggestion=("¿Quiso decir " + ", ".join(suggestions) + "?") if suggestions else None,
                        token=match.group(0),
                    )
                return match.group(0)
            if resolution.pending and resolution.pending not in self.template.pending:
                self.template.pending.append(resolution.pending)
                self.diagnostics.warning("LAYOUT-REPORTS-010", resolution.pending, location=location)
            if kind in {"GROUP", "GROUP_END_BREAK", "GROUP_BOTTOM"} and unqualified.group("mask") is not None:
                self._error("LAYOUT-TOKEN-002", f"{match.group(0)} no admite formato.", location=location,
                            token=match.group(0))
                return match.group(0)
            mask = None if kind in {"GROUP", "GROUP_END_BREAK", "GROUP_BOTTOM"} else unqualified.group("mask") or resolution.mask
            if resolution.marker != name.upper():
                changed[position] = {"kind": marker_kind, "auto": unqualified.group("kind").upper() == "AUTO",
                                     "name": name.upper(), "marker": resolution.marker, "mask": mask,
                                     "explicit": unqualified.group("mask") is not None}
            return "{{" + f"{marker_kind}:{resolution.marker}" + (f"|{mask}" if mask else "") + "}}"

        resolved = TOKEN_PATTERN.sub(replace, text)
        self._remember_origins(original_text, resolved)
        place = self._locations.get(self._current_paragraph)
        if changed and collect and place is not None:
            written = [m.group(0) for m in TOKEN_PATTERN.finditer(original_text)]
            already = self._annotated.get(self._current_paragraph, {})
            if len(written) == next(positions):
                for position, change in sorted(changed.items()):
                    if written[position] not in already:      # ya escrito con nombres del SQL
                        self.diagnostics.reports_names.append(
                            {"part": place[0], "paragraph": place[1], "written": written[position], **change})
        return resolved

    def _written(self, token: str, paragraph: Any = None, origins: dict[str, str] | None = None) -> str:
        """El marcador como está escrito en el Word (con nombres del SQL, aunque se lea con los de Reports)."""

        written = (self._origins if origins is None else origins).get(token, token)
        own = self._annotated.get(self._current_paragraph if paragraph is None else paragraph, {})
        return own.get(written, written)

    def _error(self, code: str, message: str, *, location: str | None = None,
               suggestion: str | None = None, token: str | None = None, fix: str | None = None) -> None:
        """Error de un marcador: además del mensaje, queda ubicado para la copia de revisión.

        ``fix`` es el marcador corregido (como debería escribirse en el Word) cuando la
        corrección es inequívoca; si no, el problema queda pendiente (amarillo).
        """

        token = token or self._current_token
        written = self._written(token) if token else None
        if fix is not None:
            suggestion = ((suggestion + " ") if suggestion else "") + f"Corrección propuesta: {fix}."
        self.diagnostics.error(code, message, location=location, suggestion=suggestion)
        paragraph = self._current_paragraph
        if paragraph is None or written is None:
            return
        root = paragraph.getroottree().getroot()
        index = self._p_index.get(root)
        if index is None:
            index = self._p_index[root] = {p: i for i, p in enumerate(root.iter(qn("w:p")))}
        self.diagnostics.marker_issues.append({
            "docx": str(self.template.source_path), "part": root.tag.rsplit("}", 1)[-1],
            "paragraph": index.get(paragraph), "written": written, "code": code,
            "message": message, "location": location, "suggestion": suggestion, "fix": fix, "severity": "ERROR",
        })

    def _fixed_kind(self, kind: str) -> str | None:
        """Marcador escrito con otro tipo: {{SUM:X}} -> {{COLUMN:X}} (conserva nombre y formato)."""

        written = self._written(self._current_token or "")
        fixed = re.sub(r"^\{\{\s*[A-Z_0-9]+\s*:", "{{" + kind + ":", written, count=1, flags=re.IGNORECASE)
        return fixed if fixed != written else None

    def _remember_origins(self, before: str, after: str) -> None:
        old = [m.group(0) for m in TOKEN_PATTERN.finditer(before)]
        new = [m.group(0) for m in TOKEN_PATTERN.finditer(after)]
        if len(old) == len(new):
            for written, rewritten in zip(old, new):
                if written != rewritten:
                    self._origins.setdefault(rewritten, self._origins.get(written, written))

    def original_text(self, text: str) -> str:
        """El texto con cada marcador tal como está escrito en el Word."""

        return TOKEN_PATTERN.sub(lambda m: self._written(m.group(0)), text)

    def _show(self, token: str) -> str:
        """Marcador para un mensaje: como está en el Word y, si cambió, cómo se interpretó."""

        written = self._written(token)
        if written and written != token:
            return f"{written} (el compilador lo interpretó como {token})"
        return token

    def check_markers(self, text: str, *, zone: str, location: str, query: str | None = None,
                      braces: bool = True) -> None:
        """zone: page (encabezado/pie), body, cell, data-header, data-body, data-footer.

        ``braces``: comprobar aquí las llaves (False si ya se comprobaron en el párrafo entero).
        """

        if self._context:
            location = f"{location} · texto en Word: «{self._context}»"
        if braces and text.count("{{") != text.count("}}"):
            self._error("LAYOUT-TOKEN-001", "Hay llaves de marcador sin cerrar.", location=location)
        for match in SINGLE_BRACE_PATTERN.finditer(text):
            # {KEEP} en vez de {{KEEP}}: se imprimiría tal cual y la marca no tendría efecto.
            if MARKER_PATTERN.match(match.group(1).strip().upper()):
                written = match.group(0)
                self._error(
                    "LAYOUT-TOKEN-011",
                    f"{written} está escrito con una sola llave: no es un marcador y se imprimiría como texto.",
                    location=location, token=written, fix="{" + written + "}",
                    suggestion="Los marcadores van entre dos llaves.",
                )
        for match in TOKEN_PATTERN.finditer(text):
            shown = self._show(match.group(0))
            self._current_token = match.group(0)
            inner = match.group(1).strip(" ").upper()
            if report_empty_marker(match.group(0), inner, self.diagnostics, location, "LAYOUT-TOKEN-008"):
                continue
            parsed = MARKER_PATTERN.match(inner)
            if parsed is None:
                hint = diagnose_marker(match.group(1))
                self._error(
                    "LAYOUT-TOKEN-002", f"Marcador mal escrito: {shown}. {hint.message}", location=location,
                    suggestion=hint.suggestion, fix="{{" + hint.fix + "}}" if hint.fix else None,
                )
                continue
            kind, name = _base_marker_kind(parsed.group("kind")), parsed.group("name")
            if name:
                # Primer lugar del Word donde se usa cada consulta y cada FIELD sin consulta: lo citan
                # los errores del proyecto (consulta o constante que falta, LAYOUT-PROJECT-040/042).
                key = f"QUERY:{name.split('.', 1)[0]}" if "." in name else f"FIELD:{name}"
                self.template.places.setdefault(key, (self.diagnostics.origin, location))
            if kind == "AUTO":
                self._error(
                    "LAYOUT-TOKEN-010",
                    f"No se pudo decidir automáticamente si {shown} es FIELD, COLUMN o SUM.",
                    location=location,
                    suggestion=("Cargue el Word junto con su RDF/XML y use el nombre del campo de Reports."
                                if self.model is None else
                                "Use COLUMN en la fila que se repite, SUM en una fila de totales o FIELD para un valor aislado."),
                )
                continue
            if marker_needs_name(kind) != (name is not None):
                hint = diagnose_marker(match.group(1))
                self._error("LAYOUT-TOKEN-002", f"Marcador mal escrito: {shown}. {hint.message}", location=location,
                            suggestion=hint.suggestion, fix="{{" + hint.fix + "}}" if hint.fix else None)
                continue
            if kind in {"PAGE", "PAGES"} and zone not in zones_for(kind):
                self._error(
                    "LAYOUT-TOKEN-003",
                    f"{shown} solo se admite en el encabezado o el pie de página de Word.",
                    location=location,
                )
            if kind in {"TABLE_HEADER", "TABLE_HEADER_REPEAT"}:
                if zone not in zones_for(kind):
                    self._error("LAYOUT-TOKEN-005", f"Se encontró {shown} fuera de una fila de encabezado de tabla.", location=location)
                    continue
                table_query = name.split(".", 1)[0].upper()
                if query is not None and table_query != query:
                    self._error("LAYOUT-TOKEN-006", f"{shown} no pertenece a la consulta {query} de esta tabla.", location=location)
                self.template.queries.setdefault(table_query, set())
                continue
            if kind in {"COLUMN", "SUM", "GROUP", "GROUP_END_BREAK", "GROUP_BOTTOM"}:
                if "." not in name:
                    self._error(
                        "LAYOUT-TOKEN-004",
                        f"{shown} debe indicar CONSULTA.COLUMNA.",
                        location=location,
                    )
                    continue
                expected = zones_for(kind)
                if kind in {"GROUP", "GROUP_END_BREAK", "GROUP_BOTTOM"} and parsed.group("mask") is not None:
                    self._error("LAYOUT-TOKEN-002", f"{shown} no admite formato.", location=location)
                if zone not in expected:
                    where = ("la fila que se repite o en una fila de grupo de una tabla de datos" if kind == "COLUMN"
                             else "una fila de grupo de una tabla de datos" if kind == "GROUP"
                             else "las filas que no se repiten de una tabla de datos")
                    found = {
                        "page": "el encabezado o pie de página", "body": "un párrafo del cuerpo",
                        "cell": "una tabla sin fila de detalle", "data-header": "una fila de títulos",
                        "data-body": "la fila de detalle", "data-footer": "una fila de totales",
                    }.get(zone, "otra zona del documento")
                    own_column = (kind == "SUM" and zone == "data-body" and query is not None
                                  and name.split(".", 1)[0] == query
                                  and not (self.model is not None and (self.model.columns.get(name.split(".", 1)[1])
                                                                       or None) is not None
                                           and self.model.columns[name.split(".", 1)[1]].kind == "summary"))
                    self._error(
                        "LAYOUT-TOKEN-005",
                        f"Se encontró {shown} en {found}; se esperaba en {where}.",
                        location=location,
                        # SUM en la fila que se repite: solo puede ser el valor de cada fila.
                        fix=self._fixed_kind("COLUMN") if own_column else None,
                        suggestion=("En la fila que se repite, el valor de cada registro se escribe con COLUMN."
                                    if own_column else
                                    "Mueva el marcador a la fila que corresponde a cada registro de la consulta."
                                    if kind == "COLUMN" else
                                    "Coloque GROUP en una fila anterior al detalle de la tabla de datos."
                                    if kind == "GROUP" else
                                    "Mueva el total a un título o a una fila de totales de su tabla."),
                    )
                    continue
                table_query, column = name.split(".", 1)
                translated_group = (kind in {"GROUP", "GROUP_END_BREAK", "GROUP_BOTTOM"} and query is not None
                                    and self._group_keys_for_query(table_query, column, query) is not None)
                if query is not None and table_query != query and not translated_group:
                    reports_value = (kind in {"SUM", "COLUMN"} and self.model is not None
                                     and column in self.model.columns
                                     and self.model.columns[column].kind in {"summary", "formula", "placeholder"})
                    self._error(
                        "LAYOUT-TOKEN-006",
                        f"{shown} no pertenece a la consulta {query} de esta tabla.",
                        location=location,
                        suggestion=("Es un total o una fórmula de Reports de otra consulta: se imprime con FIELD, "
                                    "que el motor calcula como en Reports." if reports_value else None),
                        # Total/fórmula de Reports de otra consulta: su valor se muestra con FIELD.
                        fix=self._fixed_kind("FIELD") if reports_value else None,
                    )
                self.template.queries.setdefault(table_query, set()).add(column)
            elif kind in {"FIELD", "LABEL_IF"}:
                if kind == "LABEL_IF" and not parsed.group("mask"):
                    self._error("LAYOUT-TOKEN-002", f"{shown} debe incluir el rótulo después de |.", location=location)
                if "." in name:
                    source, column = name.split(".", 1)
                    self.template.queries.setdefault(source, set()).add(column)
                else:
                    self.template.fields.add(name)

    # ------------------------------------------------------------- texto
    def run_style(self, run: Any, paragraph: Paragraph, location: str) -> dict[str, Any]:
        family = _effective_font_name(run, paragraph)
        if family and FONT_MAP.get(family.casefold()) not in {None, "HELVETICA"}:
            self.diagnostics.warning(
                "LAYOUT-STYLE-001",
                f"La fuente {family} se imprime como Helvetica en el modo layout.",
                location=location,
            )
        elif family and family.casefold() not in FONT_MAP:
            self.diagnostics.warning(
                "LAYOUT-STYLE-001", f"Fuente no reconocida {family}; se imprime como Helvetica.", location=location
            )
        underline = run.underline
        if underline is None and paragraph.style is not None:
            underline = paragraph.style.font.underline
        strike = run.font.strike
        if strike is None and paragraph.style is not None:
            strike = paragraph.style.font.strike
        italic = run.italic
        if italic is None and paragraph.style is not None:
            italic = paragraph.style.font.italic
        bold = _effective_bold(run, paragraph, False)
        style = {
            "f": FONT_STYLE[(bool(bold), bool(italic))],
            "s": _effective_size(run, paragraph, self.default_size),
            "c": _effective_color(run, "#000000").lstrip("#"),
        }
        if underline not in (None, False, WD_UNDERLINE.NONE):
            style["u"] = 1                      # subrayado (cualquier tipo se imprime como línea simple)
        if strike:
            style["x"] = 1                      # tachado
        return style

    # ------------------------------------------------------------- mapa de origen
    def _record(self, node: Any, origin: dict[str, Any] | None) -> None:
        """Anota el lugar del Word de un nodo del layout (o de cada bloque, si es una lista)."""

        if origin is None:
            return
        for item in node if isinstance(node, list) else [node]:
            if isinstance(item, dict):
                self._node_origins[id(item)] = (item, origin)

    def _origin_of(self, node: Any) -> dict[str, Any] | None:
        record = self._node_origins.get(id(node))
        return record[1] if record is not None and record[0] is node else None

    def _copy_origins(self, original: Any, copy: Any) -> Any:
        """Una copia (deepcopy) de nodos ya leídos conserva el lugar del Word de cada original."""

        if isinstance(original, dict) and isinstance(copy, dict):
            self._record(copy, self._origin_of(original))
            for key, value in original.items():
                if key in copy:
                    self._copy_origins(value, copy[key])
        elif isinstance(original, list) and isinstance(copy, list):
            for first, second in zip(original, copy):
                self._copy_origins(first, second)
        return copy

    def paragraph(self, element: Any, parent: Any, *, zone: str, location: str,
                  query: str | None = None, auto_kind: str | dict[str, str] | None = "FIELD") -> dict[str, Any]:
        origin = self.locator.locate(element)
        with self.diagnostics.at(origin):
            block = self._read_paragraph(element, parent, zone=zone, location=location, query=query,
                                         auto_kind=auto_kind)
        self._record(block, origin)
        return block

    def _read_paragraph(self, element: Any, parent: Any, *, zone: str, location: str,
                        query: str | None = None, auto_kind: str | dict[str, str] | None = "FIELD") -> dict[str, Any]:
        paragraph = Paragraph(element, parent)
        report_bottom = False
        group_ends: list[tuple[str, str, str]] = []   # {{GROUP_END_…:Q.COL}} en un párrafo del cuerpo
        row_conditions: list[tuple[str, str]] = []
        keep_flags: set[str] = set()
        show_if: list[str] = []         # {{SHOW_IF_NONZERO:...}} (texto de cada marca)
        hide_empty = False              # {{HIDE_EMPTY}}
        show_empty = False              # {{SHOW_EMPTY}}
        lines: list[list[dict[str, Any]]] = [[]]
        floats: list[dict[str, Any]] = []   # imágenes «Delante/Detrás del texto» ancladas a este párrafo
        for run in paragraph.runs:
            style = self.run_style(run, paragraph, location)
            for part in self._run_parts(run, paragraph):
                if not isinstance(part, str):
                    picture = self._picture(part, location)
                    if picture is not None and "z" in picture:
                        floats.append(picture)
                    elif picture is not None:
                        lines[-1].append({"t": "", **picture})
                    continue
                for index, piece in enumerate(part.replace("\t", "    ").split("\n")):
                    if index:
                        lines.append([])
                    if not piece:
                        continue
                    line = lines[-1]
                    if line and all(line[-1].get(key) == style.get(key) for key in ("f", "s", "c", "u", "x")):
                        line[-1]["t"] += piece
                    else:
                        line.append({"t": piece, **style})
        self._current_paragraph = element
        # Marcadores ya reescritos al leer la tabla: se recuerda cómo estaban escritos en esta celda.
        cell = next(element.iterancestors(qn("w:tc")), None)
        self._origins = dict(self._cell_origins.get(cell, {})) if cell is not None else {}
        # Texto del párrafo tal como lo ve quien edita el Word (para ubicar los mensajes).
        written = re.sub(r"\s+", " ", self.original_text("".join(r.text for r in paragraph.runs))).strip()
        if SIDE_DIRECTIVE.search(written):
            self.diagnostics.error(
                "LAYOUT-SIDE-001", "Las directivas COLUMNS, TABLE y AFTER deben estar en párrafos propios del cuerpo, fuera de tablas.",
                location=location)
        self._context = (written[:87] + "...") if len(written) > 90 else (written or None)
        for picture in [run for line in lines for run in line if "img" in run] + floats:
            picture["img"] = self._image_name(picture["img"], zone=zone, location=location, query=query,
                                              auto_kind=auto_kind)
        # Las llaves se cuentan en el párrafo entero: un marcador partido en dos formatos tiene sus llaves
        # completas (formato mixto, TOKEN-007); si faltan en el párrafo, es una llave sin cerrar (TOKEN-001).
        # Un solo mensaje por párrafo, sin los dos a la vez.
        whole = "".join(run.get("t", "") for line in lines for run in line if "img" not in run)
        braces_ok = whole.count("{{") == whole.count("}}")
        written_at = f"{location} · texto en Word: «{self._context}»" if self._context else location
        if not braces_ok:
            self._current_token = None
            self._error("LAYOUT-TOKEN-001", "Hay llaves de marcador sin cerrar.", location=written_at,
                        suggestion="Cada marcador lleva dos llaves a cada lado, sin espacios entre ellas: "
                                   "{{COLUMN:CONSULTA.COLUMNA}}.")
        mixed_reported = False
        for line in lines:
            for run in line:
                if "img" in run:
                    continue
                had_directive = False
                straight = straight_quotes(run["t"])        # Word cambia ' por ’ al escribir
                conditions = SHOW_IF_PARAM_PATTERN.findall(straight)
                if conditions:
                    run["t"] = straight
                    if zone == "cell":
                        row_conditions.extend((name.upper(), value.replace("''", "'")) for name, value in conditions)
                    else:
                        self.diagnostics.error("LAYOUT-ROW-IF-001", "{{SHOW_IF_PARAM:...}} requiere una fila estática del cuerpo.",
                                               location=location)
                    visible_text = SHOW_IF_PARAM_PATTERN.sub("", run["t"])
                    run["t"] = visible_text if visible_text.strip() else ""
                for match in SHOW_IF_NONZERO_PATTERN.finditer(run["t"]):
                    show_if.append(match.group(1))
                    had_directive = True
                if HIDE_EMPTY_PATTERN.search(run["t"]):
                    hide_empty = had_directive = True
                if SHOW_EMPTY_PATTERN.search(run["t"]):
                    show_empty = had_directive = True
                if had_directive:
                    run["t"] = SHOW_EMPTY_PATTERN.sub("", HIDE_EMPTY_PATTERN.sub("", SHOW_IF_NONZERO_PATTERN.sub("", run["t"])))
                    if not zone.startswith("data-") and (hide_empty or show_empty or zone not in STATIC_SHOW_IF):
                        self.diagnostics.error(
                            "LAYOUT-SHOWIF-001",
                            "{{HIDE_EMPTY}} y {{SHOW_EMPTY}} solo se admiten en una fila {{GROUP:...}} de una tabla de "
                            "datos; {{SHOW_IF_NONZERO:...}}, en una tabla de datos (fila de detalle o de grupo), en un párrafo "
                            "del cuerpo o en una celda de una tabla fija.",
                            location=location)
                run["t"] = self.resolve_text(run["t"], location, auto_kind=auto_kind)
                if zone == "data-body" and query and re.search(
                        r"\{\{\s*FIELD\s*:\s*" + re.escape(query) + r"\.", run["t"], re.IGNORECASE):
                    # Fila que se repite: un FIELD de su propia consulta solo puede ser el valor de
                    # cada registro (FIELD imprimiría siempre la primera fila).
                    run["t"] = re.sub(r"\{\{\s*FIELD\s*:\s*" + re.escape(query) + r"\.", "{{COLUMN:" + query + ".",
                                      run["t"], flags=re.IGNORECASE)
                if zone == "data-group" and query:
                    # Fila de grupo: sus datos cambian con cada grupo, como una columna.
                    run["t"] = re.sub(r"\{\{\s*FIELD\s*:\s*" + re.escape(query) + r"\.", "{{COLUMN:" + query + ".",
                                      run["t"], flags=re.IGNORECASE)
                    if self.model is not None:
                        def group_total(match: re.Match[str]) -> str:
                            name = match.group(1).upper()
                            column = self.model.columns.get(name)
                            if column is None or column.kind != "summary" or column.function not in (None, "sum"):
                                return match.group(0)
                            source = self.model.columns.get(column.source or "")
                            if source is None or source.query != query:
                                return match.group(0)
                            return "{{SUM:" + query + "." + source.name + (match.group(2) or "") + "}}"

                        run["t"] = re.sub(
                            r"\{\{COLUMN:" + re.escape(query) + r"\.([A-Z][A-Z0-9_$#]*)(\|[^{}|]+)?\}\}",
                            group_total, run["t"], flags=re.IGNORECASE,
                        )
                if braces_ok and not mixed_reported and run["t"].count("{{") != run["t"].count("}}"):
                    mixed_reported = True
                    self.diagnostics.error(
                        "LAYOUT-TOKEN-007",
                        "Un marcador {{...}} tiene formato mixto (por ejemplo, una parte en negrita); aplique el "
                        "mismo estilo a todo el marcador.",
                        location=written_at,
                        suggestion="Corrección: seleccione el marcador completo en Word y aplíquele un solo formato "
                                   "(Ctrl+Espacio quita el formato de carácter).",
                    )
                self.check_markers(run["t"], zone=zone, location=location, query=query, braces=False)
                before_directives = run["t"]
                # {{WRAP}}: la celda ajusta su texto aunque el campo de Reports sea de alto fijo.
                run["t"] = re.sub(r"\{\{\s*WRAP\s*\}\}", "", run["t"], flags=re.IGNORECASE)
                # {{REPORT_BOTTOM}}: desde este párrafo, el cuerpo va al pie de la última hoja.
                if re.search(r"\{\{\s*REPORT_BOTTOM\s*\}\}", run["t"], re.IGNORECASE):
                    if zone not in zones_for("REPORT_BOTTOM"):
                        self.diagnostics.error("LAYOUT-TOKEN-005",
                                               "{{REPORT_BOTTOM}} solo se admite en un párrafo del cuerpo.",
                                               location=location)
                    report_bottom = True
                    run["t"] = re.sub(r"\{\{\s*REPORT_BOTTOM\s*\}\}", "", run["t"], flags=re.IGNORECASE)
                # {{GROUP_END_…:Q.COL}} fuera de la tabla: ahí termina lo que se repite con el cierre del grupo.
                if zone == "body":
                    group_end = (r"\{\{\s*(GROUP_END_(?:NO_)?BREAK)\s*:\s*(" + IDENT + r")\.("
                                 + IDENT + r")\s*\}\}")
                    group_ends += [(kind.upper(), source.upper(), column.upper())
                                   for kind, source, column in re.findall(group_end, run["t"], re.IGNORECASE)]
                    run["t"] = re.sub(group_end, "", run["t"], flags=re.IGNORECASE)
                # {{KEEP}} ... {{KEEP_END}}: el bloque entre ambas marcas se dibuja en una sola hoja.
                # En una celda de una tabla estática del cuerpo la marca vale para toda la tabla;
                # en una tabla de datos, para su fila (encabezado, cierre de grupo o pie).
                for marker, flag in (("KEEP", "_ks"), ("KEEP_END", "_ke")):
                    pattern = r"\{\{\s*" + marker + r"\s*\}\}"
                    if re.search(pattern, run["t"], re.IGNORECASE):
                        if zone == "data-body":
                            self.diagnostics.error(
                                "LAYOUT-KEEP-001",
                                f"{{{{{marker}}}}} no se admite en la fila de detalle de una tabla de datos.",
                                location=location,
                                suggestion="Escriba la marca en las filas del encabezado, del cierre de grupo o del pie.")
                        elif zone not in zones_for(marker):
                            self.diagnostics.error(
                                "LAYOUT-KEEP-001",
                                f"{{{{{marker}}}}} solo se admite en el cuerpo: en un párrafo o en una celda de una "
                                "tabla (no en el encabezado/pie de página ni en la tabla {{GROUP_BOTTOM:...}}).",
                                location=location,
                                suggestion="Escriba la marca en un párrafo propio, antes o después de la tabla.")
                        keep_flags.add(flag)
                        run["t"] = re.sub(pattern, "", run["t"], flags=re.IGNORECASE)
                if zone in {"data-header", "data-group", "data-footer", "group-bottom"}:
                    # Directiva de Word: vincula una fila estática a un grupo (o la marca como
                    # encabezado de página/tabla) sin imprimirla.
                    run["t"] = ROW_DIRECTIVE_PATTERN.sub("", run["t"])
                # Un fragmento que solo tenía directivas no se imprime: tampoco debe dar
                # alto a la línea con su tamaño de letra (desalinearía la fila).
                run["_drop"] = (before_directives != "" or had_directive or conditions) and run["t"] == ""
        lines = [[run for run in line if not run.pop("_drop", False)] for line in lines]
        self._context = None
        fmt = paragraph.paragraph_format
        style_fmt = paragraph.style.paragraph_format if paragraph.style is not None else None
        before = fmt.space_before if fmt.space_before is not None else (style_fmt.space_before if style_fmt else None)
        after = fmt.space_after if fmt.space_after is not None else (style_fmt.space_after if style_fmt else None)
        alignment = paragraph.alignment
        if alignment is None and paragraph.style is not None:
            alignment = paragraph.style.paragraph_format.alignment
        mark_size = self.default_size
        mark = element.find(qn("w:pPr"))
        if mark is not None and mark.find(qn("w:rPr")) is not None:
            size = mark.find(qn("w:rPr")).find(qn("w:sz"))
            if size is not None and size.get(qn("w:val"), "").isdigit():
                mark_size = int(size.get(qn("w:val"))) / 2
        indent = self._indent(element, paragraph)
        static_show_if = (self._static_show_if(show_if, zone=zone, location=location)
                          if show_if and zone in STATIC_SHOW_IF else None)
        if static_show_if is not None:
            show_if = []
        block = {
            "k": "P",
            "al": {1: "C", 2: "R", 3: "L"}.get(int(alignment) if alignment is not None else 0, "L"),
            **indent,
            "bf": round(before.pt * PT_MM, 2) if before is not None else 0,
            "af": round(after.pt * PT_MM, 2) if after is not None else 0,
            "es": mark_size,
            "ln": lines,
            **({"rb": True} if report_bottom else {}),
            **({"_row_if": row_conditions} if row_conditions else {}),
            **{flag: True for flag in sorted(keep_flags)},
            **({"_si": show_if} if show_if else {}),
            **({"_hx": True} if hide_empty else {}),
            **({"_se": True} if show_empty else {}),
            **({"im": floats} if floats else {}),
            # Párrafo que solo contenía {{KEEP}}/{{KEEP_END}}: se quita del cuerpo.
            **({"_ko": True} if keep_flags and not group_ends and not report_bottom
               and not _paragraph_has_content({"ln": lines, "im": floats}) else {}),
            **({"_ge": group_ends} if group_ends else {}),
            # Párrafo que solo contenía {{GROUP_END_…:...}}: marca el final y se quita del cuerpo.
            **({"_geo": True} if group_ends and not report_bottom
               and not _paragraph_has_content({"ln": lines, "im": floats}) else {}),
            **({"si": static_show_if} if static_show_if else {}),
        }
        if zone in STATIC_SHOW_IF:
            self._note_static_paragraph(block, zone=zone, location=location)
        return block

    def _static_show_if(self, texts: list[str], *, zone: str, location: str) -> list[str]:
        """Columnas de {{SHOW_IF_NONZERO:...}} en un párrafo fuera de las tablas de datos.

        Cada nombre se lee como {{FIELD:}} (CONSULTA.COLUMNA, o con el RDF el campo o la columna de
        Reports) y se valida igual; el motor imprime el párrafo si alguna tiene valor distinto de 0.
        """

        columns: list[str] = []
        for text in texts:
            for raw in [part.strip() for part in text.split(",") if part.strip()]:
                resolved = self.resolve_text("{{FIELD:" + raw + "}}", location, auto_kind="FIELD", collect=False)
                match = re.fullmatch(r"\{\{FIELD:(" + IDENT + r")\.(" + IDENT + r")(?:\|[^{}]*)?\}\}", resolved,
                                     re.IGNORECASE)
                if match is None:
                    self.diagnostics.error(
                        "LAYOUT-SHOWIF-002", f"{{{{SHOW_IF_NONZERO:{text}}}}}: «{raw}» no es una columna de una consulta.",
                        location=location,
                        suggestion="Escriba CONSULTA.COLUMNA (o, con el RDF, el nombre del campo o de la columna).")
                    continue
                self.check_markers(resolved, zone=zone, location=location, braces=False)
                name = f"{match.group(1).upper()}.{match.group(2).upper()}"
                if name not in columns:
                    columns.append(name)
        if not columns and texts:
            self.diagnostics.error("LAYOUT-SHOWIF-002", "{{SHOW_IF_NONZERO}} no indica ninguna columna válida.",
                                   location=location)
        return columns

    def _note_static_paragraph(self, block: dict[str, Any], *, zone: str, location: str) -> None:
        """Anota lo que contiene un párrafo fijo (ver LayoutTemplate.paragraphs)."""

        text = "".join(run.get("t", "") for line in block.get("ln", []) for run in line if "img" not in run)
        fields: list[tuple[str, str]] = []
        labels: list[tuple[str, str]] = []
        for match in TOKEN_PATTERN.finditer(text):
            token = match.group(0)
            parsed = re.fullmatch(r"\{\{(FIELD|LABEL_IF):(" + IDENT + r")\.(" + IDENT + r")(?:\|([^{}]*))?\}\}", token,
                                  re.IGNORECASE)
            if parsed is None:
                continue
            column = f"{parsed.group(2).upper()}.{parsed.group(3).upper()}"
            if parsed.group(1).upper() == "LABEL_IF":
                labels.append((column, (parsed.group(4) or "").strip()))
            else:
                written = self._origins.get(token, token)
                name = re.match(r"\{\{\s*[A-Z_]*\s*:?\s*([^|}]*)", written, re.IGNORECASE)
                fields.append(((name.group(1).strip().upper() if name else column), column))
        plain = re.sub(r"\s+", " ", TOKEN_PATTERN.sub(" ", text)).strip()
        if fields or labels or plain or block.get("si"):
            self.template.paragraphs.append({"block": block, "fields": fields, "labels": labels, "text": plain,
                                             "zone": zone, "location": location,
                                             "origin": self.locator.locate(self._current_paragraph)
                                             if self._current_paragraph is not None else None})

    @staticmethod
    def _run_parts(run: Any, paragraph: Paragraph) -> list[Any]:
        """Texto e imágenes de un fragmento de Word, en su orden: str o el elemento ``w:drawing``."""

        element = run._element
        if element.find(qn("w:drawing")) is None:
            return [run.text]
        parts: list[Any] = []
        segment: list[Any] = []

        def flush() -> None:
            if segment:
                copy = deepcopy(element)
                for child in list(copy):
                    if child.tag != qn("w:rPr"):
                        copy.remove(child)
                for child in segment:
                    copy.append(deepcopy(child))
                parts.append(Run(copy, paragraph).text)
                segment.clear()

        for child in element:
            if child.tag == qn("w:rPr"):
                continue
            if child.tag == qn("w:drawing"):
                flush()
                parts.append(child)
            else:
                segment.append(child)
        flush()
        return parts

    def _picture(self, drawing: Any, location: str) -> dict[str, Any] | None:
        """Tamaño y posición de una imagen del Word; None (con error) si no se puede usar."""

        if drawing in self._pictures:                       # párrafo leído otra vez: sin repetir el error
            cached = self._pictures[drawing]
            return deepcopy(cached) if cached is not None else None
        try:
            picture = read_picture(drawing, in_cell=next(drawing.iterancestors(qn("w:tc")), None) is not None)
        except PictureError as exc:
            written = alt_text(drawing)
            self.diagnostics.error(
                "LAYOUT-IMAGE-001",
                (f"La imagen «{written}» " if written else "Una imagen ") + f"{exc}.",
                location=location)
            picture = None
        self._pictures[drawing] = picture
        return deepcopy(picture) if picture is not None else None

    def _image_name(self, name: str, *, zone: str, location: str, query: str | None,
                    auto_kind: str | dict[str, str] | None) -> str:
        """Nombre del archivo de Static Application Files; admite {{FIELD:...}} (y {{COLUMN:...}} en filas de datos)."""

        name = self.resolve_text(name, location, auto_kind=auto_kind, collect=False)
        if query and zone in {"data-body", "data-group"}:
            # Como en el texto: en una fila que se repite, un campo de su consulta es el valor de cada fila.
            name = re.sub(r"\{\{\s*FIELD\s*:\s*" + re.escape(query) + r"\.", "{{COLUMN:" + query + ".",
                          name, flags=re.IGNORECASE)
        kinds = {kind.upper() for kind in re.findall(r"\{\{\s*([A-Za-z_]+)", name)}
        if kinds - {"FIELD", "COLUMN"} or name.count("{{") != name.count("}}"):
            self.diagnostics.error(
                "LAYOUT-IMAGE-002",
                f"El nombre de archivo de la imagen «static:{self.original_text(name)}» solo admite texto y "
                "marcadores {{FIELD:...}} (o {{COLUMN:...}} en una fila de una tabla de datos).",
                location=location)
            return name
        self.check_markers(name, zone=zone, location=location, query=query)
        return name

    @staticmethod
    def _indent(element: Any, paragraph: Paragraph) -> dict[str, float]:
        """Sangría del párrafo en mm: li (antes del texto), ri (después), fi (primera línea; negativa = francesa).

        Se lee el w:ind del párrafo; lo que no declara se hereda de su estilo (y de los
        estilos base). Word acepta valores negativos: el texto entra en el margen de la celda.
        """

        def read(node: Any) -> dict[str, float]:
            values: dict[str, float] = {}
            ind = node.find(qn("w:ind")) if node is not None else None
            if ind is None:
                return values

            def twips(*names: str) -> float | None:
                for name in names:
                    raw = ind.get(qn(f"w:{name}"))
                    if raw is not None and raw.lstrip("-").isdigit():
                        return int(raw) * TWIP_MM
                return None

            left, right = twips("left", "start"), twips("right", "end")
            first, hanging = twips("firstLine"), twips("hanging")
            if left is not None:
                values["li"] = left
            if right is not None:
                values["ri"] = right
            if hanging is not None:
                values["fi"] = -hanging
            elif first is not None:
                values["fi"] = first
            return values

        chain = []
        style = paragraph.style
        while style is not None:
            chain.append(style.element.find(qn("w:pPr")))
            style = style.base_style
        values: dict[str, float] = {}
        for node in reversed(chain):                  # del estilo base al párrafo
            values.update(read(node))
        values.update(read(element.find(qn("w:pPr"))))
        return {key: round(value, 2) for key, value in values.items() if round(value, 2) != 0}

    # ------------------------------------------------------------- tablas
    @staticmethod
    def _twips(element: Any, attribute: str = "w:w", default: float = 0.0) -> float:
        if element is None:
            return default
        value = element.get(qn(attribute))
        return round(int(value) * TWIP_MM, 2) if value and value.lstrip("-").isdigit() else default

    def _border(self, element: Any, location: str) -> list[Any] | None:
        if element is None or element.get(qn("w:val"), "nil") in {"nil", "none"}:
            return None
        if element in self._border_cache:
            return self._border_cache[element]
        style = element.get(qn("w:val"), "single")
        if style not in BORDER_STYLES:
            self.diagnostics.warning("LAYOUT-BORDER-001",
                                     f"El borde de Word {style!r} no está admitido; se imprime continuo con su grosor y color.",
                                     location=location)
            style = "single"
        size = element.get(qn("w:sz"))
        color = element.get(qn("w:color"))
        width = round(int(size) / 8, 2) if size and size.isdigit() else 0.5
        color = color.upper() if color and color.casefold() != "auto" else "000000"
        if not re.fullmatch(r"[0-9A-F]{6}", color):
            self.diagnostics.warning("LAYOUT-BORDER-002", "Color de borde inválido; se usa negro.", location=location)
            color = "000000"
        # Mantener el contrato histórico de dos elementos para líneas continuas.
        result = [max(width, 0.25), color] + ([style] if style not in {"single", "thick"} else [])
        self._border_cache[element] = result
        return result

    def _table_borders(self, tbl: Any) -> Any:
        props = tbl.find(qn("w:tblPr"))
        borders = props.find(qn("w:tblBorders")) if props is not None else None
        if borders is not None:
            return borders
        style = props.find(qn("w:tblStyle")) if props is not None else None
        if style is not None:
            for candidate in self.document.styles.element.iter(qn("w:style")):
                if candidate.get(qn("w:styleId")) == style.get(qn("w:val")):
                    style_props = candidate.find(qn("w:tblPr"))
                    if style_props is not None:
                        return style_props.find(qn("w:tblBorders"))
        return None

    def _resolve_auto_table(self, rows_xml: list[Any], location: str) -> None:
        """Convierte AUTO antes de decidir qué fila de la tabla se repite.

        El nombre del RDF identifica el dato, pero la fila de Word identifica su uso.
        Una fila con varios datos de la misma consulta (o la única fila candidata de
        esa consulta) es detalle; una fila con SUM explícito es total. Los resúmenes
        del RDF se tratan como SUM solo cuando la tabla también tiene detalle.
        """

        if self.model is None:
            return

        rows: list[dict[str, Any]] = []
        ordinary_rows: dict[str, set[int]] = {}
        for index, row in enumerate(rows_xml):
            text = "".join(node.text or "" for node in row.iter(qn("w:t")))
            entries = []
            for match in TOKEN_PATTERN.finditer(text):
                parsed = UNQUALIFIED_PATTERN.match(match.group(1))
                if parsed is None or parsed.group("kind").upper() != "AUTO":
                    continue
                name = parsed.group("name").strip().upper()
                source = self.model.fields.get(name, (name, None))[0]
                column = self.model.columns.get(source)
                parameter = name in self.model.parameters
                entries.append((name, column, parameter))
                if column is not None and column.kind != "summary":
                    ordinary_rows.setdefault(column.query, set()).add(index)
            refs = self._marker_refs(text)
            explicit = {kind for kind, _query, _column in refs}
            rows.append({"entries": entries, "explicit": explicit, "refs": refs})

        inferred: list[dict[str, str]] = [{} for _row in rows]
        detail_queries = {query for row in rows for kind, query, _column in row["refs"]
                          if kind == "COLUMN" and query}
        # Primero se identifican las filas de detalle con columnas ordinarias.
        for index, row in enumerate(rows):
            counts: dict[str, int] = {}
            for _name, column, _parameter in row["entries"]:
                if column is not None and column.kind != "summary":
                    counts[column.query] = counts.get(column.query, 0) + 1
            for name, column, parameter in row["entries"]:
                if parameter:
                    inferred[index][name] = "FIELD"
                    continue
                if column is None or column.kind == "summary":
                    continue
                if "COLUMN" in row["explicit"]:
                    kind = "COLUMN"
                elif "SUM" in row["explicit"]:
                    kind = "SUM"
                elif len(rows_xml) == 1:
                    kind = "FIELD"
                elif (counts.get(column.query, 0) >= 2 or
                      (len(ordinary_rows.get(column.query, ())) == 1 and len(rows_xml) > 1 and index > 0)):
                    kind = "COLUMN"
                else:
                    continue
                inferred[index][name] = kind
                if kind == "COLUMN":
                    detail_queries.add(column.query)

        # Después se distinguen los resúmenes: junto a detalle son totales; aislados son campos.
        for index, row in enumerate(rows):
            for name, column, parameter in row["entries"]:
                if name in inferred[index] or parameter or column is None:
                    continue
                if "COLUMN" in row["explicit"]:
                    inferred[index][name] = "COLUMN"
                elif "SUM" in row["explicit"]:
                    inferred[index][name] = "SUM"
                elif column.kind == "summary":
                    inferred[index][name] = "SUM" if column.query in detail_queries else "FIELD"

        for index, row in enumerate(rows_xml):
            row_location = f"{location}, fila {index + 1}"
            for node in row.iter(qn("w:t")):
                if node.text and "{{" in node.text:
                    # Los campos de Reports (F_x) se recuerdan por celda antes de reescribirlos
                    # como CONSULTA.COLUMNA: su diseño (alto fijo, «allPage») se lee del RDF.
                    cell = next((a for a in node.iterancestors(qn("w:tc"))), None)
                    if cell is not None:
                        self._cell_fields.setdefault(cell, set()).update(self._field_names(node.text))
                        self._origins = self._cell_origins.setdefault(cell, {})
                    self._current_paragraph = next(node.iterancestors(qn("w:p")), None)
                    with self.diagnostics.at(self.locator.locate(self._current_paragraph)):
                        node.text = self.resolve_text(node.text, row_location, auto_kind=inferred[index])

    def table(self, tbl: Any, parent: Any, *, zone: str, content_width: float, location: str) -> dict[str, Any] | None:
        origin = self.locator.locate(tbl)
        with self.diagnostics.at(origin):
            block = self._read_table(tbl, parent, zone=zone, content_width=content_width, location=location)
        self._record(block, origin)
        return block

    def _read_table(self, tbl: Any, parent: Any, *, zone: str, content_width: float, location: str) -> dict[str, Any] | None:
        table_origin = self.diagnostics.origin
        props = tbl.find(qn("w:tblPr"))
        widths = [self._twips(col) for col in tbl.find(qn("w:tblGrid")).iter(qn("w:gridCol"))]
        total = sum(widths)
        x = 0.0
        if props is not None:
            jc = props.find(qn("w:jc"))
            align = jc.get(qn("w:val")) if jc is not None else None
            if align == "center":
                x = round((content_width - total) / 2, 2)
            elif align in {"right", "end"}:
                x = round(content_width - total, 2)
            else:
                x = self._twips(props.find(qn("w:tblInd")))
        margins = props.find(qn("w:tblCellMar")) if props is not None else None

        def margin(side: str, alt: str, default: float) -> float:
            if margins is None:
                return default
            node = margins.find(qn(f"w:{side}"))
            if node is None:
                node = margins.find(qn(f"w:{alt}"))
            return self._twips(node, default=default)

        pad = [margin("left", "start", 1.9), margin("top", "top", 0.0), margin("right", "end", 1.9), margin("bottom", "bottom", 0.0)]
        table_borders = self._table_borders(tbl)

        def table_side(name: str) -> list[Any] | None:
            return self._border(table_borders.find(qn(f"w:{name}")), location) if table_borders is not None else None

        rows_xml = list(tbl.iter(qn("w:tr")))
        nested = next((inner for inner in tbl.iter(qn("w:tbl")) if inner is not tbl), None)
        if nested is not None:
            # El lugar es la celda que contiene la tabla interior (fila y columna), no solo la tabla.
            holder = next(nested.iterancestors(qn("w:tc")), None)
            origin = self.locator.locate(holder) if holder is not None else None
            where = location
            if origin and origin.get("row") and origin.get("column"):
                where = f"{location}, fila {origin['row']}, columna {origin['column']}"
            self.diagnostics.error(
                "LAYOUT-TABLE-001", "Se encontró una tabla dentro de otra; el diseño admite tablas separadas.",
                location=where, origin=origin,
                suggestion="Saque la tabla interior de la celda y colóquela después de la tabla exterior.",
            )
            return None
        floating = props.find(qn("w:tblpPr")) if props is not None else None
        if floating is not None:
            # Word la dibuja desplazada (tblpX/tblpY) y con el texto alrededor; el motor, en su lugar del texto.
            self.diagnostics.warning(
                "LAYOUT-TABLE-006",
                "La tabla es flotante en Word (ajuste de texto «Alrededor»): Word la muestra desplazada, pero "
                "el PDF la dibuja donde está en el documento, después del bloque anterior.",
                location=location,
                suggestion="En Word: clic derecho en la tabla > Propiedades de tabla > Ajuste del texto: Ninguno; "
                           "luego córtela y péguela en el lugar del documento donde debe aparecer.",
            )
        self._resolve_auto_table(rows_xml, location)
        text = "".join(t.text or "" for t in tbl.iter(qn("w:t")))
        is_data = "{{COLUMN:" in re.sub(r"\s", "", text).upper()
        bottom_positions = [(index, ref) for index, row in enumerate(rows_xml)
                            for ref in self._marker_refs("".join(t.text or "" for t in row.iter(qn("w:t"))))
                            if _base_marker_kind(ref[0]) == "GROUP_BOTTOM"] if not is_data else []
        bottom_markers = [ref for _index, ref in bottom_positions]
        if bottom_markers and (zone != "body" or len(bottom_markers) != 1 or bottom_markers[0][1] is None):
            self.diagnostics.error("LAYOUT-TABLE-008", "La tabla de cierre necesita un solo GROUP_BOTTOM:CONSULTA.COLUMNA.", location=location)
            return None
        plan = self._data_sections(rows_xml, location) if is_data else None
        if is_data and plan is None:
            return None

        rows: list[dict[str, Any]] = []
        last_row = len(rows_xml) - 1
        for row_index, row in enumerate(rows_xml):
            row_location = f"{location}, fila {row_index + 1}"
            row_origin = self.locator.locate(row) or table_origin
            self.diagnostics.origin = row_origin
            query = None
            if is_data:
                section, row_zone = plan["rows"][row_index]
                query = plan["queries"][section]
            else:
                row_zone = zone
            tr_props = row.find(qn("w:trPr"))
            height = tr_props.find(qn("w:trHeight")) if tr_props is not None else None
            # Fila más corta que la tabla (Word: se arrastró su borde): columnas vacías antes
            # (gridBefore) o después (gridAfter) de sus celdas. Se dejan en blanco, sin bordes.
            def grid_gap(name: str) -> int:
                node = tr_props.find(qn(f"w:{name}")) if tr_props is not None else None
                try:
                    return max(int(node.get(qn("w:val"), "0")), 0) if node is not None else 0
                except ValueError:
                    return 0

            cells: list[dict[str, Any]] = []
            column = grid_gap("gridBefore")
            cells_xml = [child for child in row if child.tag == qn("w:tc")]
            for cell in cells_xml:
                cell_location = f"{row_location}, columna {column + 1}"
                tc_props = cell.find(qn("w:tcPr"))
                span_node = tc_props.find(qn("w:gridSpan")) if tc_props is not None else None
                span = int(span_node.get(qn("w:val"), "1")) if span_node is not None else 1
                merge_node = tc_props.find(qn("w:vMerge")) if tc_props is not None else None
                vertical = merge_node.get(qn("w:val"), "continue") if merge_node is not None else None
                cell_borders = tc_props.find(qn("w:tcBorders")) if tc_props is not None else None

                def cell_side(names: tuple[str, ...], fallback: str) -> list[Any] | None:
                    if cell_borders is not None:
                        for name in names:
                            node = cell_borders.find(qn(f"w:{name}"))
                            if node is not None:
                                return self._border(node, cell_location)
                    return table_side(fallback)

                borders = {
                    "t": cell_side(("top",), "top" if row_index == 0 else "insideH"),
                    "b": cell_side(("bottom",), "bottom" if row_index == last_row else "insideH"),
                    "l": cell_side(("left", "start"), "left" if column == 0 else "insideV"),
                    "r": cell_side(("right", "end"), "right" if column + span >= len(widths) else "insideV"),
                }
                shading = tc_props.find(qn("w:shd")) if tc_props is not None else None
                fill = shading.get(qn("w:fill")) if shading is not None else None
                fill = fill.upper() if fill and fill.casefold() != "auto" else None
                valign = tc_props.find(qn("w:vAlign")) if tc_props is not None else None
                valign = {"center": "C", "bottom": "B"}.get(valign.get(qn("w:val")) if valign is not None else "", "T")
                no_wrap = tc_props.find(qn("w:noWrap")) if tc_props is not None else None
                clip = no_wrap is not None and no_wrap.get(qn("w:val"), "1").lower() not in {"0", "false", "off"}
                if not clip and is_data:
                    clip = self._clips_like_reports(cell)
                paragraphs = [
                    self.paragraph(p, parent, zone=row_zone if is_data else
                                   ("group-bottom" if bottom_markers and row_index >= bottom_positions[0][0]
                                    else "page" if zone == "page" else "cell"),
                                   location=cell_location, query=query, auto_kind=None)
                    for p in cell if p.tag == qn("w:p")
                ]
                cells.append({"c": column, "sp": span, "fl": fill, "va": valign,
                              "b": {key: value for key, value in borders.items() if value}, "ps": paragraphs,
                              **({"clip": True} if clip else {}),
                              **({"_vm": vertical} if vertical is not None else {})})
                self._record(cells[-1], self.locator.locate(cell))
                column += span
            column += grid_gap("gridAfter")
            if column != len(widths):
                self.diagnostics.error(
                    "LAYOUT-TABLE-005",
                    f"La fila ocupa {column} de {len(widths)} columnas de la tabla.",
                    location=row_location,
                    suggestion="Revise las celdas combinadas y los huecos de la fila para que coincidan con la cuadrícula de Word.",
                )
            rule = height.get(qn("w:hRule"), "atLeast") if height is not None else "auto"
            rows.append({"h": self._twips(height, "w:val"), "hr": rule if rule in {"exact", "atLeast"} else "auto", "cs": cells})
            self._record(rows[-1], row_origin)
        self.diagnostics.origin = table_origin
        # {{KEEP}}/{{KEEP_END}} escritos en una celda. En una tabla estática la marca es de la
        # tabla entera; en una tabla de datos, de su fila (las filas entre ambas van juntas).
        # Un párrafo de la celda que solo tenía la marca se quita (si la celda tiene otros), y
        # una fila que solo tenía la marca tampoco se imprime ("_km").
        keep_flags: set[str] = set()
        for row in rows:
            row_flags: set[str] = set()
            marker_row = False
            for cell in row["cs"]:
                marker_only = []
                for paragraph in cell["ps"]:
                    row_flags.update(flag for flag in ("_ks", "_ke") if paragraph.pop(flag, False))
                    if paragraph.pop("_ko", False):
                        marker_only.append(paragraph)
                if marker_only:
                    marker_row = True
                    others = [p for p in cell["ps"] if all(p is not m for m in marker_only)]
                    cell["ps"] = others or cell["ps"][:1]
            keep_flags |= row_flags
            if is_data:
                row.update({flag: True for flag in row_flags})
            if (marker_row and not any("_vm" in cell for cell in row["cs"])
                    and not any(_paragraph_has_content(para) for cell in row["cs"] for para in cell["ps"])):
                row["_km"] = True
        if keep_flags and bottom_markers:
            self.diagnostics.error(
                "LAYOUT-KEEP-001",
                "{{KEEP}}/{{KEEP_END}} no se admiten en la tabla de cierre {{GROUP_BOTTOM:...}}.",
                location=location,
                suggestion="Escriba la marca en un párrafo propio, antes o después de la tabla.")

        # Word codifica una combinación vertical con una celda inicial y una
        # continuación en cada fila siguiente. El layout conserva solo la inicial.
        by_position = [{(cell["c"], cell["sp"]): cell for cell in row["cs"]} for row in rows]
        consumed: set[tuple[int, int, int]] = set()
        for row_index, row in enumerate(rows):
            for cell in row["cs"]:
                if cell.get("_vm") != "restart":
                    continue
                key = (cell["c"], cell["sp"])
                end = row_index + 1
                while end < len(rows) and by_position[end].get(key, {}).get("_vm") == "continue":
                    continuation = by_position[end][key]
                    if any(_paragraph_has_content(para) for para in continuation["ps"]):
                        self.diagnostics.error("LAYOUT-TABLE-004", "La continuación de una celda vertical contiene texto o imágenes.",
                                               location=f"{location}, fila {end + 1}, columna {cell['c'] + 1}",
                                               origin=self.locator.locate_cell(rows_xml[end], cell["c"]))
                    consumed.add((end, *key))
                    end += 1
                if end == row_index + 1:
                    continue
                if is_data:
                    owner, kind = plan["rows"][row_index]
                    same_zone = all(plan["rows"][i] == (owner, kind) for i in range(row_index + 1, end))
                    same_group = (kind == "data-group" and all(
                        plan["groups"].get(i) == plan["groups"].get(row_index)
                        and (i in plan["group_titles"]) == (row_index in plan["group_titles"])
                        for i in range(row_index + 1, end)
                    ))
                    if not same_zone or (kind not in {"data-header", "data-footer"} and not same_group):
                        self.diagnostics.error(
                            "LAYOUT-TABLE-004",
                            "La combinación vertical debe quedar en filas estáticas o en títulos "
                            "contiguos del mismo grupo de una consulta.",
                            location=f"{location}, fila {row_index + 1}, columna {cell['c'] + 1}",
                            origin=self.locator.locate_cell(rows_xml[row_index], cell["c"]),
                        )
                cell["rs"] = end - row_index
                bottom = by_position[end - 1][key]["b"].get("b")
                if bottom is None:
                    cell["b"].pop("b", None)
                else:
                    cell["b"]["b"] = bottom
        for row_index, row in enumerate(rows):
            row_conditions = [condition for cell in row["cs"] for paragraph in cell["ps"]
                              for condition in paragraph.pop("_row_if", [])]
            if row_conditions:
                row_location = f"{location}, fila {row_index + 1}"
                if len(row_conditions) > 1 or bottom_markers or any("_vm" in cell for cell in row["cs"]):
                    self.diagnostics.error("LAYOUT-ROW-IF-002",
                                           "Use un solo SHOW_IF_PARAM por fila, sin combinación vertical ni GROUP_BOTTOM.",
                                           location=row_location, origin=self.locator.locate(rows_xml[row_index]))
                row["row_if"] = row_conditions[0]
            kept = []
            for cell in row["cs"]:
                vertical = cell.pop("_vm", None)
                key = (row_index, cell["c"], cell["sp"])
                if vertical == "continue" and key not in consumed:
                    self.diagnostics.error("LAYOUT-TABLE-004", "Celda vertical sin inicio en la fila anterior.",
                                           location=f"{location}, fila {row_index + 1}, columna {cell['c'] + 1}",
                                           origin=self._origin_of(cell))
                elif vertical not in {None, "restart", "continue"}:
                    self.diagnostics.error("LAYOUT-TABLE-004", "Valor de combinación vertical no válido.",
                                           location=f"{location}, fila {row_index + 1}, columna {cell['c'] + 1}",
                                           origin=self._origin_of(cell))
                if key not in consumed:
                    kept.append(cell)
            row["cs"] = kept

        block = {"x": x, "w": widths, "pd": pad}
        if not is_data:
            if bottom_markers:
                start = bottom_positions[0][0]
                before_rows, bottom_rows = rows[:start], rows[start:]
                marker_row = rows[start]
                # Una fila de una sola celda puede dividirse por línea: lo
                # escrito antes de la marca sigue en el flujo del grupo.
                if len(marker_row["cs"]) == 1:
                    cell = marker_row["cs"][0]
                    source_cell = next(child for child in rows_xml[start] if child.tag == qn("w:tc"))
                    marker_location = next((
                        (p_index, Paragraph(p, parent).text[:match.start()].count("\n"))
                        for p_index, p in enumerate(child for child in source_cell if child.tag == qn("w:p"))
                        if (match := re.search(r"\{\{\s*(?:GROUP|KEEP)_BOTTOM\s*:", Paragraph(p, parent).text, re.IGNORECASE))
                    ), None)
                    if marker_location is not None:
                        p_index, line_index = marker_location
                        before_cell, bottom_cell = deepcopy(cell), deepcopy(cell)
                        self._record(before_cell, self._origin_of(cell))
                        self._record(bottom_cell, self._origin_of(cell))
                        before_cell["ps"] = self._copy_origins(cell["ps"][:p_index], deepcopy(cell["ps"][:p_index]))
                        bottom_cell["ps"] = self._copy_origins(cell["ps"][p_index + 1:],
                                                               deepcopy(cell["ps"][p_index + 1:]))
                        marker_para = cell["ps"][p_index]
                        if line_index:
                            prefix_para = self._copy_origins(marker_para, deepcopy(marker_para))
                            prefix_para["ln"] = marker_para["ln"][:line_index]
                            prefix_para.pop("im", None)     # las flotantes quedan con la marca (cierre)
                            before_cell["ps"].append(prefix_para)
                        suffix_lines = marker_para["ln"][line_index:]
                        if marker_para.get("im") and not (suffix_lines and _line_has_content(suffix_lines[0])) \
                                and len(suffix_lines) <= 1:
                            self.diagnostics.error(
                                "LAYOUT-IMAGE-003",
                                "Una imagen flotante está anclada al párrafo que solo tiene {{GROUP_BOTTOM:...}}.",
                                location=location,
                                suggestion="Ancle la imagen (arrastrando su ancla) a un párrafo con contenido de la tabla de cierre.")
                        if suffix_lines and _line_has_content(suffix_lines[0]):
                            suffix_para = self._copy_origins(marker_para, deepcopy(marker_para))
                            suffix_para["ln"] = suffix_lines
                            bottom_cell["ps"].insert(0, suffix_para)
                        elif len(suffix_lines) > 1:
                            suffix_para = self._copy_origins(marker_para, deepcopy(marker_para))
                            suffix_para["ln"] = suffix_lines[1:]
                            bottom_cell["ps"].insert(0, suffix_para)
                        if before_cell["ps"]:
                            split_row = {**marker_row, "h": 0, "hr": "auto", "cs": [before_cell]}
                            self._record(split_row, self._origin_of(marker_row))
                            before_rows = before_rows + [split_row]
                        if bottom_cell["ps"]:
                            split_row = {**marker_row, "h": 0, "hr": "auto", "cs": [bottom_cell]}
                            self._record(split_row, self._origin_of(marker_row))
                            bottom_rows = [split_row] + rows[start + 1:]
                        else:
                            bottom_rows = rows[start + 1:]
            marker_rows = [row for row in rows if row.pop("_km", False)]
            if marker_rows and not bottom_markers and len(marker_rows) < len(rows):
                rows = [row for row in rows if all(row is not marker for marker in marker_rows)]
            return {"k": "G", **block, "rs": rows,
                    **{flag: True for flag in sorted(keep_flags) if not bottom_markers},
                    **({"gb": list(bottom_markers[0][1:]), "gb_before": before_rows, "gb_rows": bottom_rows}
                       if bottom_markers else {})}
        if zone == "page":
            self.diagnostics.error(
                "LAYOUT-TABLE-006", "Las tablas de datos no se admiten en el encabezado o el pie.", location=location
            )
            return None

        def sums_in(selected: list[dict[str, Any]]) -> set[str]:
            return {
                match.group(2)
                for row in selected
                for cell in row["cs"]
                for para in cell["ps"]
                for line in para["ln"]
                for run in line
                for match in re.finditer(r"\{\{\s*(?:SUM|AVG|COUNT)\s*:\s*(" + IDENT + r")\.(" + IDENT + r")", run["t"].upper())
            }

        # Una tabla de Word puede tener varias secciones de datos (una por consulta), una
        # debajo de otra, como los marcos de Oracle Reports: cada una se dibuja como tabla propia.
        blocks = []
        for section, query in enumerate(plan["queries"]):
            indexes = [i for i, (owner, _zone) in enumerate(plan["rows"]) if owner == section]
            first_group = next((i for i in indexes if plan["rows"][i][1] == "data-group"), None)
            if first_group is not None:
                # Las filas de ancho completo contiguas antes del primer encabezado
                # pertenecen a ese grupo, sea cual sea el texto o símbolo que contienen.
                for index in reversed([i for i in indexes if i < first_group]):
                    cells = rows[index]["cs"]
                    if (index in plan["explicit"] or plan["rows"][index][1] != "data-header" or len(cells) != 1
                            or cells[0]["c"] != 0 or cells[0]["sp"] != len(widths)):
                        break
                    plan["rows"][index] = (section, "data-group")
                    plan["groups"][index] = list(plan["groups"][first_group])
                    plan["group_titles"].add(index)
            header = [rows[i] for i in indexes if plan["rows"][i][1] in {"data-header", "data-group"}]
            for i in indexes:
                if plan["rows"][i][1] == "data-group":
                    rows[i]["g"] = plan["groups"][i]
                    row_text = "".join(t.text or "" for t in rows_xml[i].iter(qn("w:t")))
                    if re.search(r"\{\{\s*GROUP_REPEAT\s*:", row_text, re.IGNORECASE):
                        rows[i]["gh"] = True       # marca explícita: se repite en cada página del grupo
                        rows[i]["gr"] = True       # ... también en una hoja que solo tiene su cierre
                    elif re.search(r"\{\{\s*GROUP\s*:", row_text, re.IGNORECASE):
                        pass                       # marca explícita: solo al comenzar el grupo
                    elif i in plan["group_titles"] or self._repeats_on_each_page(rows_xml[i]):
                        rows[i]["gh"] = True       # fila deducida (sin marca)
                header_kind = plan["explicit"].get(i, (None,))[0]
                if header_kind == "TABLE_HEADER":
                    rows[i]["ho"] = True
                elif header_kind == "TABLE_HEADER_REPEAT" and first_group is not None and i < first_group:
                    rows[i]["hrep"] = True
            body = next(rows[i] for i in indexes if plan["rows"][i][1] == "data-body")
            footer_indexes = [i for i in indexes if plan["rows"][i][1] == "data-footer"]
            group_footer = []
            footer = [rows[i] for i in footer_indexes]
            end_markers: list[tuple[int, str, list[str]]] = []
            no_break_rows: set[int] = set()     # {{GROUP_END_NO_BREAK:...}}: el grupo siguiente sigue en la misma hoja
            for i in footer_indexes:
                for kind, source_query, column in self._marker_refs(
                        "".join(t.text or "" for t in rows_xml[i].iter(qn("w:t")))):
                    if _base_marker_kind(kind) != "GROUP_END_BREAK" or source_query is None or column is None:
                        continue
                    group_keys = self._group_keys_for_query(source_query, column, query)
                    # El cierre de un grupo anidado lleva también las claves de sus grupos
                    # padre, como la fila {{GROUP:...}} que abre ese mismo nivel.
                    opener = next((row["g"] for row in header if row.get("g")
                                   and group_keys and row["g"][-len(group_keys):] == group_keys
                                   and len(row["g"]) > len(group_keys)), None)
                    group_keys = list(opener) if opener else group_keys
                    if group_keys is not None:
                        end_markers.append((i, kind, group_keys))
                        if kind.upper() == "GROUP_END_NO_BREAK":
                            no_break_rows.add(i)
            # Varios cierres (grupos anidados): el nivel sale de las claves de cada grupo; van de
            # adentro hacia afuera. Una fila sin marca debajo del último cierre es el total del
            # reporte: se imprime una vez y lo que sigue a la tabla no se repite con los grupos.
            report_close = False
            invalid_closes: set[int] = set()
            if len(end_markers) > 1:
                for (previous_row, _, previous), (row, _, keys) in zip(end_markers, end_markers[1:]):
                    if row == previous_row:
                        invalid_closes.add(row)
                        self.diagnostics.error("LAYOUT-TABLE-007", "Cada fila admite un solo cierre de grupo.",
                                               location=location, origin=self.locator.locate(rows_xml[row]))
                    elif len(keys) >= len(previous) or previous[:len(keys)] != keys:
                        invalid_closes.add(row)
                        self.diagnostics.error(
                            "LAYOUT-TABLE-007",
                            "Los cierres de grupos anidados van de adentro hacia afuera: primero el del grupo más "
                            "interno y debajo el de cada grupo que lo contiene, uno por grupo.",
                            location=location, origin=self.locator.locate(rows_xml[row]),
                        )
                report_close = any(i > end_markers[-1][0] for i in footer_indexes)
            if end_markers:
                first, first_kind, group_keys = end_markers[0]
                if len(end_markers) == 1:
                    # GROUP_END_NO_BREAK: como con varios cierres, la primera fila con contenido debajo
                    # del cierre y las que siguen son el total del reporte (una vez, al final). Las filas
                    # vacías justo debajo del cierre son la separación entre grupos: van con cada cierre.
                    # GROUP_END_BREAK: el cierre y todas las filas de abajo se imprimen en cada grupo.
                    report_rows: set[int] = set()
                    if first_kind.upper() == "GROUP_END_NO_BREAK":
                        below = [i for i in footer_indexes if i > first]
                        while below and self._empty_row(rows_xml[below[0]]):
                            below.pop(0)
                        report_rows = set(below)
                    report_close = bool(report_rows)
                    group_footer = [rows[i] for i in footer_indexes if i >= first and i not in report_rows]
                    footer = [rows[i] for i in footer_indexes if i < first or i in report_rows]
                else:
                    marked_rows = {i for i, _, _keys in end_markers}
                    footer = [rows[i] for i in footer_indexes if i not in marked_rows]
                # Una fila de totales entre el detalle y el cierre no es el subtotal de cada grupo: se
                # imprime una sola vez, al final de la tabla. Con un solo GROUP_END_BREAK no hay otro
                # lugar para el total del reporte (lo de abajo se repite con cada grupo): no se avisa.
                if len(end_markers) > 1 or first_kind.upper() == "GROUP_END_NO_BREAK":
                    for i in footer_indexes:
                        if i < first and sums_in([rows[i]]):
                            self.diagnostics.warning(
                                "LAYOUT-TABLE-010",
                                "Esta fila de totales está entre el detalle y el cierre del grupo: se imprime una sola "
                                "vez, al final de la tabla, con el total del reporte; no en cada grupo.",
                                location=location, origin=self.locator.locate(rows_xml[i]),
                                suggestion="Si es el total del reporte, muévala debajo de la fila {{GROUP_END_…}}; "
                                           "si es el subtotal de cada grupo, escriba en ella el marcador de cierre.")
            data = {"k": "D", "q": query, **block, "hd": header, "bd": body, "ft": footer,
                    "sm": sorted(sums_in(header + footer + group_footer)),
                    **({"_rc": True} if report_close else {})}
            if group_footer:
                # GROUP_END_BREAK: cada grupo empieza en una hoja nueva (comprobantes con firmas);
                # GROUP_END_NO_BREAK cierra el grupo sin saltar de página.
                data["gf"] = {"g": group_keys, "rs": group_footer, **({"nb": True} if first in no_break_rows else {})}
            elif len(end_markers) > 1:
                data["gfs"] = [{"g": keys, "rs": [rows[i]], **({"br": True} if i not in no_break_rows else {})}
                               for i, _, keys in end_markers]
                data["sm"] = sorted(sums_in(header + footer + [rows[i] for i, _, _keys in end_markers]))
            openings = {i: rows[i]["g"] for i in indexes if rows[i].get("g")}
            depths = sorted({len(keys) for keys in openings.values()} | {len(keys) for _, _, keys in end_markers})
            for i, keys in openings.items():
                origin = self.locator.locate(rows_xml[i])
                if origin and origin.get("part") == "body":
                    for kind in GROUP_OPENERS:
                        self._group_levels[origin["table"], origin["row"], kind] = depths.index(len(keys))
            footers = [data["gf"]] if "gf" in data else data.get("gfs", [])
            for (i, kind, keys), closing in zip(end_markers, footers):
                origin = self.locator.locate(rows_xml[i])
                if (origin and origin.get("part") == "body" and i not in invalid_closes
                        and any(opened[:len(keys)] == keys for opened in openings.values())):
                    self._group_levels[origin["table"], origin["row"], kind] = depths.index(len(keys))
                    self._footer_levels[id(closing)] = depths.index(len(keys))
            if sums_in([rows[i] for i in indexes if plan["rows"][i][1] == "data-header"]):
                data["hs"] = True              # totales arriba de las filas: se calculan antes de dibujarlas
            if self.model is not None:
                data["he"] = True              # como un marco de Reports: sin filas, la sección no se imprime
                group_rules = self.model.group_visibility.get(query, [])
                if group_rules:
                    data["gt"] = [{key: rule[key] for key in ("g", "s", "op", "v")}
                                  for rule in group_rules]
                    data["vg"] = True           # no imprimir títulos de grupos ocultos
                display = self.model.row_display.get(query, [])
                if display:
                    data["vis"] = [list(columns) for columns in display]   # disparador del marco de filas
                    data["vg"] = True
                row_rules = self.model.row_visibility.get(query, [])
                if row_rules:
                    data["rf"] = [{key: rule[key] for key in ("s", "op", "v", "trunc")}
                                  for rule in row_rules]
            self._apply_visibility_directives(data, query, [(rows[i], plan["rows"][i][1]) for i in indexes],
                                              location)
            for key in ("_ks", "_ke", "_km"):       # fila de detalle: la marca ya se informó como error
                body.pop(key, None)
            data["hd"] = self._keep_rows(data["hd"], f"{location}, encabezado")
            data["ft"] = self._keep_rows(data["ft"], f"{location}, pie")
            if "gf" in data:
                data["gf"]["rs"] = self._keep_rows(data["gf"]["rs"], f"{location}, cierre de grupo")
            for closing in data.get("gfs", []):
                closing["rs"] = self._keep_rows(closing["rs"], f"{location}, cierre de grupo")
            self.template.data_tables.append(query)
            blocks.append(data)
        return blocks

    def _show_if_columns(self, text: str, query: str, location: str) -> list[str]:
        """Columnas de {{SHOW_IF_NONZERO:Q.A, B, F_X}}: de la consulta de la tabla (nombres del RDF admitidos)."""

        columns: list[str] = []
        for raw in [part.strip() for part in text.split(",") if part.strip()]:
            name = raw.upper()
            if "." not in name and self.model is not None:
                resolution = self.model.resolve("COLUMN", name)
                name = resolution.marker.upper() if resolution is not None else name
            owner, _dot, column = name.rpartition(".")
            if not re.fullmatch(IDENT, column) or (owner and not re.fullmatch(IDENT, owner)):
                self.diagnostics.error("LAYOUT-SHOWIF-002", f"{{{{SHOW_IF_NONZERO:{text}}}}}: «{raw}» no es un nombre válido.",
                                       location=location, suggestion="Escriba CONSULTA.COLUMNA separadas por comas.")
                continue
            if owner and owner != query:
                self.diagnostics.error(
                    "LAYOUT-SHOWIF-002",
                    f"{{{{SHOW_IF_NONZERO:{text}}}}}: {raw} es de la consulta {owner}, pero la tabla recorre {query}.",
                    location=location,
                    suggestion="Use columnas de la consulta de la tabla; un total de otra consulta puede calcularse en el SQL.")
                continue
            columns.append(column)
            self.template.queries.setdefault(query, set()).add(column)
        if not columns:
            self.diagnostics.error("LAYOUT-SHOWIF-002", f"{{{{SHOW_IF_NONZERO:{text}}}}} no indica ninguna columna.",
                                   location=location)
        return columns

    def _show_empty_parent(self, query: str, keys: list[str] | None, location: str) -> str | None:
        """Consulta padre directa cuya fila de grupo lleva {{SHOW_EMPTY}} (o None con un error).

        La fila {{GROUP:}} debe agrupar exactamente por las columnas que unen la consulta del
        detalle con su padre (Data Links de igualdad): así cada fila padre es un grupo.
        """

        def fail(message: str) -> None:
            self.diagnostics.error(
                "LAYOUT-SHOWIF-003", message, location=location,
                suggestion=("Ponga {{SHOW_EMPTY}} en la fila {{GROUP:...}} de la consulta padre directa del detalle "
                            "(la que agrupa por todas las columnas de sus Data Links)."))

        if keys is None:
            fail("{{SHOW_EMPTY}} va en una fila {{GROUP:...}}.")
            return None
        if self.model is None:
            fail("{{SHOW_EMPTY}} necesita el RDF/XML cargado para conocer los Data Links.")
            return None
        links = [link for link in self.model.links if (link.get("childQuery") or "").upper() == query
                 and (link.get("condition") or "eq").lower() == "eq"]
        parents = {owner.query for link in links
                   if (owner := self.model.columns.get((link.get("parentColumn") or "").upper())) is not None}
        children = {(link.get("childColumn") or "").upper() for link in links}
        if len(parents) != 1 or set(keys) != children:
            fail(f"{{{{SHOW_EMPTY}}}}: la fila agrupa por {', '.join(keys)}, pero {query} se une a su consulta "
                 f"padre por {', '.join(sorted(children)) or 'ningún Data Link'}.")
            return None
        return parents.pop()

    def _apply_visibility_directives(self, data: dict[str, Any], query: str,
                                     rows: list[tuple[dict[str, Any], str]], location: str) -> None:
        """{{SHOW_IF_NONZERO}} y {{HIDE_EMPTY}} de las filas de una tabla de datos.

        Detalle: SHOW_IF_NONZERO agrega una regla 'vis' (alguna columna <> 0). Grupo: SHOW_IF_NONZERO agrega
        una regla 'gt' con 'ss' (alguna suma del grupo <> 0) y oculta el grupo como HIDE_EMPTY.
        Un grupo oculto oculta también sus subgrupos y sus cierres (GROUP_END_…).
        """

        hidden: list[list[str]] = []
        for row, zone in rows:
            texts: list[str] = []
            hide = False
            show_empty = False
            for cell in row["cs"]:
                for paragraph in cell["ps"]:
                    texts += paragraph.pop("_si", [])
                    hide = paragraph.pop("_hx", False) or hide
                    show_empty = paragraph.pop("_se", False) or show_empty
            if show_empty:
                parent = self._show_empty_parent(query, row.get("g") if zone == "data-group" else None, location)
                if parent is not None:
                    if hide or texts:
                        self.diagnostics.error(
                            "LAYOUT-SHOWIF-003",
                            "{{SHOW_EMPTY}} no se combina con {{HIDE_EMPTY}} ni {{SHOW_IF_NONZERO}} en la misma fila de grupo.",
                            location=location)
                    else:
                        row["se"] = parent
                        data["vb"] = True       # el motor lee la consulta padre para sumar sus filas sin hijos
                continue
            if not texts and not hide:
                continue
            if zone == "data-body" and not hide:
                for text in texts:
                    columns = self._show_if_columns(text, query, location)
                    if columns:
                        data.setdefault("vis", []).append(columns)
                continue
            if zone != "data-group" or not row.get("g"):
                self.diagnostics.error(
                    "LAYOUT-SHOWIF-001",
                    ("{{HIDE_EMPTY}} va en una fila {{GROUP:...}}." if hide and zone == "data-body" else
                     "{{SHOW_IF_NONZERO:...}} y {{HIDE_EMPTY}} van en la fila de detalle o en una fila {{GROUP:...}}."),
                    location=location,
                    suggestion="Muévalo a la fila {{GROUP:...}} del grupo que debe ocultarse.")
                continue
            for text in texts:
                columns = self._show_if_columns(text, query, location)
                if columns:
                    data.setdefault("gt", []).append({"g": list(row["g"]), "ss": columns})
            hidden.append(list(row["g"]))
        if not hidden:
            return
        data["vh"] = True                       # el motor cuenta filas visibles por grupo y cierre

        def inside(keys: list[str]) -> bool:
            return any(keys[:len(outer)] == outer for outer in hidden)

        for row, _zone in rows:
            if row.get("g") and inside(row["g"]):
                row["hx"] = True
        for footer in ([data["gf"]] if "gf" in data else []) + data.get("gfs", []):
            if inside(footer["g"]):
                footer["hx"] = True

    def _field_names(self, text: str) -> list[str]:
        """Nombres tal como se escribieron en FIELD/COLUMN/SUM/GROUP (campos F_x de Reports)."""

        names = []
        for match in TOKEN_PATTERN.finditer(ascii_markers(text)):
            parsed = re.match(r"^\s*(?:FIELD|COLUMN|SUM|AVG|COUNT|GROUP_REPEAT|GROUP)\s*:\s*([^|.]+?)\s*(?:\|.*)?$",
                              match.group(1), re.IGNORECASE | re.DOTALL)
            if parsed:
                names.append(parsed.group(1).strip().upper())
        return names

    @staticmethod
    def _empty_row(row_xml: Any) -> bool:
        """Fila sin texto ni imágenes (una separación): bordes y sombreado no cuentan como contenido."""

        return (not "".join(t.text or "" for t in row_xml.iter(qn("w:t"))).strip()
                and next(row_xml.iter(qn("w:drawing")), None) is None
                and next(row_xml.iter(qn("w:pict")), None) is None)

    def _repeats_on_each_page(self, row_xml: Any) -> bool:
        """Fila de grupo cuyos campos Reports imprime en cada página del grupo («allPage»)."""

        if self.model is None or not self.model.repeat_fields:
            return False
        names = {name for cell in row_xml.iter(qn("w:tc")) for name in self._cell_fields.get(cell, ())}
        names |= set(self._field_names("".join(t.text or "" for t in row_xml.iter(qn("w:t")))))
        return any(name in self.model.repeat_fields for name in names)

    def _clips_like_reports(self, cell: Any) -> bool:
        """Celda con campos de texto de Reports de alto fijo: Reports corta el texto.

        Solo texto: un número o una fecha nunca se corta (Reports no imprime un monto
        a medias); si no cabe en la celda de Word, hay que ensanchar la celda.
        """

        text = "".join(t.text or "" for t in cell.iter(qn("w:t")))
        if self.model is None or re.search(r"\{\{\s*WRAP\s*\}\}", text, re.IGNORECASE):
            return False
        raw = self._cell_fields.get(cell, set()) | set(self._field_names(text))
        names = [name for name in raw if name in self.model.fields]

        def is_text(name: str) -> bool:
            source = self.model.columns.get(self.model.fields[name][0])
            return source is not None and source.kind != "summary" and source.datatype == "T"

        return bool(names) and all(name in self.model.fixed_fields and is_text(name) for name in names)

    def _marker_refs(self, text: str) -> list[tuple[str, str | None, str | None]]:
        """(tipo, consulta, columna) de cada marcador de datos o grupo del texto."""

        refs = []
        for match in TOKEN_PATTERN.finditer(text):
            parsed = re.match(r"^\s*(FIELD|COLUMN|SUM|AVG|COUNT|TABLE_HEADER_REPEAT|TABLE_HEADER|GROUP_REPEAT|GROUP_BOTTOM|GROUP_END_(?:NO_)?BREAK|GROUP)\s*:\s*([^|]+?)\s*(?:\|.*)?$", match.group(1), re.IGNORECASE | re.DOTALL)
            if parsed is None:
                continue
            kind, name = parsed.group(1).upper(), parsed.group(2).strip()
            if kind in {"AVG", "COUNT"}:
                kind = "SUM"           # para clasificar la fila, un promedio o conteo es un total
            if "." in name:
                query, column = name.upper().split(".", 1)
            elif kind in {"TABLE_HEADER", "TABLE_HEADER_REPEAT"}:
                query, column = name.upper(), None
            elif self.model is not None and (resolution := self.model.resolve(_base_marker_kind(kind), name)) and "." in resolution.marker:
                query, column = resolution.marker.split(".", 1)
            else:
                query = column = None
            refs.append((kind, query, column))
        return refs

    def _group_keys_for_query(self, source_query: str, column: str,
                              target_query: str) -> list[str] | None:
        """Traduce una ruptura de un grupo padre a las columnas de la consulta detalle.

        Oracle Reports expresa, por ejemplo, la cuenta en Q01 (CTA2, COD_NIV),
        mientras que la tabla que se imprime recorre Q1 (CTA3, COD_NIV2). Los
        Data Links son la correspondencia inequívoca entre ambos niveles.
        """

        source_query, column, target_query = source_query.upper(), column.upper(), target_query.upper()
        if self.model is None:
            return [column] if source_query == target_query else None
        owner = self.model.columns.get(column)
        group = (owner.group or "").upper() if owner is not None and owner.query == source_query else ""
        source_keys = list(self.model.groups.get(group, [column])) if group else [column]
        order = self.model.group_order.get(source_query, [])
        if source_query == target_query and order and group == order[-1]:
            # La columna está en el grupo de detalle (en el RDF no es una ruptura): la
            # marca {{GROUP:Q.COLUMNA}} pide romper solo por esa columna. Así se replican en
            # una tabla las consultas padre de Data Links (Q0 > Q1 > Q2).
            source_keys = [column]

        def translate(query: str, key: str, seen: set[tuple[str, str]]) -> str | None:
            if query == target_query:
                return key
            state = (query, key)
            if state in seen:
                return None
            seen = {*seen, state}
            for link in self.model.links:
                parent = (link.get("parentColumn") or "").upper()
                child_query = (link.get("childQuery") or "").upper()
                child = (link.get("childColumn") or "").upper()
                parent_owner = self.model.columns.get(parent)
                if parent != key or parent_owner is None or parent_owner.query != query or not child_query or not child:
                    continue
                resolved = translate(child_query, child, seen)
                if resolved is not None:
                    return resolved
            return None

        translated = [translate(source_query, key, set()) for key in source_keys]
        if all(key is None for key in translated):
            return None
        # Las columnas del grupo padre sin Data Link (NOMBRE, descripciones) dependen de las
        # que sí lo tienen: la ruptura se hace por las columnas de enlace.
        return list(dict.fromkeys(key for key in translated if key is not None))

    def _data_sections(self, rows_xml: list[Any], location: str) -> dict[str, Any] | None:
        """Reparte las filas de una tabla de datos en secciones (una por fila {{COLUMN:...}}).

        Cada fila que no se repite va con la sección cuya consulta usa; si no usa ninguna,
        con la sección siguiente (título o encabezados) o, al final, con la última (totales).
        Dentro de una sección, las filas de encabezado que muestran datos de su consulta son
        filas de grupo. Las filas estáticas que siguen a un grupo (por ejemplo, títulos de
        columnas) pertenecen al mismo grupo y conservan su posición delante del detalle.
        """

        refs = [self._marker_refs("".join(t.text or "" for t in row.iter(qn("w:t")))) for row in rows_xml]
        bodies: list[int] = []
        queries: list[str | None] = []
        for index, row in enumerate(rows_xml):
            row_text = re.sub(r"\s", "", "".join(t.text or "" for t in row.iter(qn("w:t")))).upper()
            if "{{COLUMN:" not in row_text:
                continue
            # Consulta de la sección: la de su primer {{COLUMN:}} conocido. Si la fila mezcla
            # consultas, la revisión de marcadores lo informa (LAYOUT-TOKEN-006).
            bodies.append(index)
            queries.append(next((query for kind, query, _c in refs[index] if kind == "COLUMN" and query), None))
        inferred_groups: dict[int, list[str]] = {}
        inferred_rows: dict[int, tuple[str, list[str], list[str]]] = {}   # fila de grupo deducida (C-05)
        if self.model is not None and len(bodies) > 1 and len(set(queries)) == 1 and queries[0]:
            # Oracle Reports coloca una fila por nivel (G_CTA2, G_CTA3, ...)
            # antes del detalle. Son rupturas de grupo, no cuatro recorridos de Q_1.
            levels: list[str] = []
            group_order = list(self.model.groups)
            for index in bodies:
                primary = next((column for kind, _query, column in refs[index]
                                if kind == "COLUMN" and column in self.model.columns
                                and self.model.columns[column].kind != "summary"), None)
                levels.append(self.model.columns[primary].group.upper() if primary and self.model.columns[primary].group else None)
            positions = [group_order.index(group) if group in group_order else -1 for group in levels]
            if all(position >= 0 for position in positions) and positions == sorted(set(positions)):
                keys: list[str] = []
                for index, group in zip(bodies[:-1], levels[:-1]):
                    keys.extend(key for key in self.model.groups[group] if key not in keys)
                    inferred_groups[index] = list(keys)
                bodies = bodies[-1:]
                queries = queries[-1:]
        assignment: list[tuple[int, str]] = []
        for index, row_refs in enumerate(refs):
            if index in bodies:
                assignment.append((bodies.index(index), "data-body"))
                continue
            following = next((k for k, body in enumerate(bodies) if body > index), None)
            previous = following - 1 if following is not None else len(bodies) - 1
            used = {query for _kind, query, _column in row_refs}
            if following is None:
                section = previous
            elif previous >= 0 and queries[previous] in used and queries[following] not in used:
                section = previous
            else:
                section = following
            assignment.append((section, "data-header" if index < bodies[section] else "data-footer"))
        explicit: dict[int, tuple[str, str, str | None]] = {}
        for index, row_refs in enumerate(refs):
            for kind, query, column in row_refs:
                if kind not in {"TABLE_HEADER", "TABLE_HEADER_REPEAT"} or query is None:
                    continue
                section = next((i for i, candidate in enumerate(queries) if candidate == query), None)
                if section is None:
                    self.diagnostics.error("LAYOUT-TABLE-009", f"{kind} usa una consulta sin detalle en esta tabla.",
                                           location=f"{location}, fila {index + 1}", origin=self.locator.locate(rows_xml[index]))
                    continue
                explicit[index] = (kind, query, column)
                assignment[index] = (section, "data-header")
        # Una marca TABLE_HEADER_REPEAT en una fila se extiende a las filas de encabezado
        # contiguas siguientes, incluidas las continuaciones de celdas verticales.
        for index, (kind, query, _column) in list(explicit.items()):
            if kind != "TABLE_HEADER_REPEAT":
                continue
            section = next(i for i, candidate in enumerate(queries) if candidate == query)
            stop = next((body for body in bodies if body > index), len(refs))
            for follower in range(index + 1, stop):
                if follower in explicit or any(kind in GROUP_OPENERS for kind, _, _ in refs[follower]):
                    break
                explicit[follower] = (kind, query, None)
                assignment[follower] = (section, "data-header")
        for index in range(1, len(assignment)):
            if assignment[index][0] < assignment[index - 1][0]:
                previous_query = queries[assignment[index - 1][0]]
                current_query = queries[assignment[index][0]]
                self.diagnostics.error(
                    "LAYOUT-TABLE-002",
                    f"Esta fila pertenece a {current_query}, pero aparece después de una fila de "
                    f"{previous_query}. Se esperaban las filas de cada consulta juntas.",
                    location=f"{location}, fila {index + 1}", origin=self.locator.locate(rows_xml[index]),
                    suggestion="Coloque los totales debajo del detalle de su consulta y, después, "
                               "los títulos y el detalle de la siguiente consulta.",
                )
                return None
        groups: dict[int, list[str]] = {}
        group_titles: set[int] = set()
        for section, query in enumerate(queries):
            keys: list[str] = []
            header = [i for i, (owner, zone) in enumerate(assignment) if owner == section and zone == "data-header"]
            seen_group = False
            for index in header:
                if index in explicit:
                    continue
                if index in inferred_groups:
                    seen_group = True
                    assignment[index] = (section, "data-group")
                    groups[index] = inferred_groups[index]
                    continue
                group_refs = [(q, column) for kind, q, column in refs[index]
                              if _base_marker_kind(kind) == "GROUP" and q and column]
                own = [column for kind, q, column in refs[index]
                       if kind in {"FIELD", "COLUMN"} and q == query and column]
                if group_refs:
                    seen_group = True
                    for source_query, column in group_refs:
                        translated = self._group_keys_for_query(source_query, column, query)
                        if translated is not None:
                            keys.extend(name for name in translated if name not in keys)
                    assignment[index] = (section, "data-group")
                    groups[index] = list(keys)
                    continue
                if own:
                    seen_group = True
                    inferred_rows[index] = (query, own, list(keys))
                    keys += [column for column in own if column not in keys]
                    assignment[index] = (section, "data-group")
                    groups[index] = list(keys)
                elif seen_group:
                    # Un título después del valor de grupo debe aparecer tras él cada vez
                    # que cambie el grupo, no junto a los encabezados generales de página.
                    assignment[index] = (section, "data-group")
                    groups[index] = list(keys)
                    group_titles.add(index)
        self._explain_inferences(rows_xml, location, queries, assignment, explicit, inferred_rows)
        return {"queries": queries, "rows": assignment, "groups": groups,
                "group_titles": group_titles, "explicit": explicit}

    # ------------------------------------------------------------- inferencias (C-05)
    def _explain_inferences(self, rows_xml: list[Any], location: str, queries: list[str | None],
                            assignment: list[tuple[int, str]], explicit: dict[int, Any],
                            inferred_rows: dict[int, tuple[str, list[str], list[str]]]) -> None:
        """Lo que la tabla dedujo sin marcador queda dicho, con la marca que lo deja escrito.

        LAYOUT-INFER-001: fila de grupo deducida porque tiene valores de la consulta antes del
        detalle. LAYOUT-INFER-002: filas de títulos que se repiten en cada hoja sin marca.
        La corrección propuesta solo se ofrece si la marca produce exactamente lo mismo.
        Con "explicit": true en el .report.json son errores.
        """

        for index, (query, own, before) in inferred_rows.items():
            repeat = self._repeats_on_each_page(rows_xml[index])
            kind = "GROUP_REPEAT" if repeat else "GROUP"
            markers = self._group_fix(query, own, before, kind)
            token = self._row_token(rows_xml[index], query, own[0])
            columns = ", ".join(f"{query}.{column}" for column in dict.fromkeys(own))
            example = "".join(markers) if markers else "{{" + f"{kind}:{query}.{own[0]}" + "}}"
            behavior = ("se repite cuando el grupo sigue en otra hoja" if repeat
                        else "sale una vez cada vez que cambia el valor")
            self._infer_notice(
                "LAYOUT-INFER-001",
                f"La fila {index + 1} de la tabla {query} no tiene marca: se tomó como título de grupo de "
                f"{columns} ({behavior}). El reporte sale bien; solo falta "
                "dejarlo escrito en el Word.",
                location=f"{location}, fila {index + 1}",
                suggestion=(f"Si es lo que quiere, agregue {example} al inicio de la fila." if markers else
                            f"Si quiere dejarlo escrito, agregue {example} al inicio de la fila y compruebe en la "
                            "vista previa que agrupa igual."),
                token=token, fix=(example + token[1]) if markers and token else None, row=rows_xml[index])
        sections_with_groups = {owner for owner, zone in assignment if zone == "data-group"}
        for section, query in enumerate(queries):
            if query is None or section in sections_with_groups:
                continue
            if next((i for i, candidate in enumerate(queries) if candidate == query), None) != section:
                continue
            body = next(i for i, (owner, zone) in enumerate(assignment) if owner == section and zone == "data-body")
            header = [i for i, (owner, zone) in enumerate(assignment) if owner == section and zone == "data-header"]
            # Solo el caso limpio: títulos contiguos justo antes del detalle, todos sin marca.
            if not header or any(i in explicit for i in header) or header != list(range(header[0], body)):
                continue
            token = self._row_token(rows_xml[header[0]], None, None)
            marker = "{{TABLE_HEADER_REPEAT:" + query + "}}"
            if len(header) == 1:
                rows = f"La fila {header[0] + 1} de la tabla {query} no tiene marca: se tomó como títulos"
            else:
                joined = " y " if len(header) == 2 else " a "
                rows = (f"Las filas {header[0] + 1}{joined}{header[-1] + 1} de la tabla {query} no tienen marca: "
                        "se tomaron como títulos")
            self._infer_notice(
                "LAYOUT-INFER-002",
                f"{rows} que se repiten arriba de cada hoja. El reporte sale bien; solo falta dejarlo "
                "escrito en el Word.",
                location=f"{location}, fila {header[0] + 1}",
                suggestion=(f"Si es lo que quiere, agregue {marker} al inicio de la fila {header[0] + 1}. "
                            "Si los títulos deben salir una sola vez, use {{TABLE_HEADER:" + query + "}}."),
                token=token, fix=(marker + token[1]) if token else None, row=rows_xml[header[0]])

    def _group_fix(self, query: str, own: list[str], before: list[str], kind: str) -> list[str] | None:
        """Marcas {{GROUP:...}} que agrupan exactamente igual que lo deducido, o None."""

        target = [column for column in own if column not in before]
        for chosen in ([own[0]], list(dict.fromkeys(own))):
            keys = list(before)
            for column in chosen:
                translated = self._group_keys_for_query(query, column, query)
                if translated is None:
                    break
                keys.extend(name for name in translated if name not in keys)
            else:
                if keys[len(before):] == target:
                    return ["{{" + f"{kind}:{query}.{column}" + "}}" for column in chosen]
        return None

    def _row_token(self, row: Any, query: str | None, column: str | None) -> tuple[Any, str] | None:
        """(párrafo, texto como está en el Word) donde poner la marca: el valor de la columna o,
        en una fila de títulos, el primer texto de la fila."""

        for paragraph in row.iter(qn("w:p")):
            text = "".join(node.text or "" for node in paragraph.iter(qn("w:t")))
            if query is None:
                if text.strip() and "{{" not in text:
                    return paragraph, text.strip()
                continue
            for match in TOKEN_PATTERN.finditer(text):
                refs = self._marker_refs(match.group(0))
                if refs and refs[0][0] in {"FIELD", "COLUMN"} and refs[0][1] == query and refs[0][2] == column:
                    cell = next(paragraph.iterancestors(qn("w:tc")), None)
                    return paragraph, self._written(match.group(0), paragraph, self._cell_origins.get(cell, {}))
        return None

    def _infer_notice(self, code: str, message: str, *, location: str, suggestion: str,
                      token: tuple[Any, str] | None, fix: str | None, row: Any) -> None:
        if fix is not None:
            suggestion += f" Corrección propuesta: {fix}."
        report = self.diagnostics.error if self.explicit else self.diagnostics.warning
        report(code, message, location=location, suggestion=suggestion, origin=self.locator.locate(row))
        if token is None or fix is None:
            return
        paragraph, written = token
        root = paragraph.getroottree().getroot()
        index = self._p_index.get(root)
        if index is None:
            index = self._p_index[root] = {p: i for i, p in enumerate(root.iter(qn("w:p")))}
        issue = {"docx": str(self.template.source_path), "part": root.tag.rsplit("}", 1)[-1],
                 "paragraph": index.get(paragraph), "written": written, "code": code, "message": message,
                 "location": location, "suggestion": suggestion, "fix": fix,
                 "severity": "ERROR" if self.explicit else "WARNING"}
        if issue not in self.diagnostics.marker_issues:
            self.diagnostics.marker_issues.append(issue)

    # ------------------------------------------------------------- zonas
    def blocks(self, container: Any, parent: Any, *, zone: str, content_width: float, label: str) -> list[dict[str, Any]]:
        result: list[dict[str, Any]] = []
        tables = 0
        side: dict[str, Any] | None = None
        pending: dict[str, Any] | None = None
        side_blocks: list[dict[str, Any]] = []

        current: list[Any] = [None]        # elemento del Word que se revisa (ubica los errores)

        def side_error(message: str) -> None:
            self.diagnostics.error("LAYOUT-SIDE-001", message, location=label,
                                   origin=self.locator.locate(current[0]))

        items = self._native_items if zone == "body" and self._native_items is not None else container.iterchildren()
        for child in items:
            current[0] = child
            if child.tag == qn("w:p"):
                raw = "".join(node.text or "" for node in child.iter(qn("w:t"))).strip()
                if SIDE_DIRECTIVE.search(raw):
                    if zone != "body":
                        side_error("La disposición lateral solo se admite en el cuerpo.")
                        continue
                    opening = re.fullmatch(r"\{\{COLUMNS:([0-9.,]+)\|([0-9.]+)\}\}", raw, re.IGNORECASE)
                    table_tag = re.fullmatch(rf"\{{\{{TABLE:({IDENT})(?:\|([1-3]))?\}}\}}(?:\s*\{{\{{AFTER:({IDENT})\}}\}})?", raw, re.IGNORECASE)
                    if opening:
                        if side is not None:
                            side_error("No se pueden anidar grupos COLUMNS.")
                            continue
                        try:
                            widths = [float(value) for value in opening[1].split(",")]
                            gap = float(opening[2])
                        except ValueError:
                            side_error("COLUMNS requiere anchos y separación válidos en milímetros.")
                            continue
                        if (len(widths) not in {2, 3} or any(w <= 0 for w in widths)
                                or gap < 0 or sum(widths) + gap * (len(widths) - 1) > content_width + 0.05):
                            side_error("COLUMNS requiere 2 o 3 anchos positivos y una separación no negativa que quepan entre los márgenes.")
                            continue
                        side = {"widths": widths, "gap": gap, **self._native_openings.get(child, {}), "latest": {}, "ids": set(), "spaces": {}, "lane": 1}
                        side_blocks = []
                        opened_at = child
                    elif raw.upper() == "{{COLUMNS_END}}":
                        if side is None:
                            side_error("COLUMNS_END no tiene un COLUMNS abierto.")
                            continue
                        if pending is not None:
                            side_error("TABLE debe ir seguido de su tabla antes de cerrar el grupo de columnas.")
                        if not side_blocks:
                            side_error("El grupo de columnas no contiene tablas.")
                        else:
                            for lane, space in side["spaces"].items():
                                last = next((b for b in reversed(side_blocks) if b["side"]["lane"] == lane), None)
                                if last is not None:
                                    last["side"]["tail"] = round(space, 4)
                            side_blocks[0]["side"]["start"] = True
                            side_blocks[-1]["side"]["end"] = True
                        side, pending = None, None
                    elif table_tag:
                        if side is None:
                            side_error("TABLE solo se admite dentro de COLUMNS.")
                            continue
                        if pending is not None:
                            side_error("Falta la tabla de la directiva TABLE anterior.")
                        native_lane = self._native_lanes.get(child) if side.get("native") else None
                        if table_tag[2] is None and native_lane is None:
                            side_error("TABLE requiere |COLUMNA salvo dentro de las columnas nativas de Word.")
                            continue
                        name, lane, after = table_tag[1].upper(), int(table_tag[2] or native_lane), (table_tag[3] or "").upper()
                        if native_lane is not None and lane != native_lane:
                            side_error("La columna de TABLE contradice los saltos de columna de Word; añada o corrija el salto explícito.")
                            continue
                        if lane > len(side["widths"]):
                            side_error("La columna de TABLE no existe en este grupo de columnas.")
                            continue
                        if name in side["ids"]:
                            side_error(f"Identificador TABLE duplicado: {name}.")
                        if after and not any(previous == after and abs(column - lane) == 1
                                             for column, previous in side["latest"].items()):
                            side_error(f"AFTER:{after} debe referirse a la última tabla ya declarada de una columna inmediatamente vecina.")
                        pending = {"id": name, "lane": lane, "width": side["widths"][lane - 1],
                                   "x": (side["offsets"][lane - 1] if "offsets" in side
                                         else sum(side["widths"][:lane - 1]) + side["gap"] * (lane - 1))}
                        side["lane"] = lane
                        if after:
                            pending["after"] = after
                    else:
                        side_error("Directiva lateral inválida. Use COLUMNS:80,80|6, TABLE:A|1 con AFTER opcional, o COLUMNS_END, en párrafos propios.")
                    continue
                if side is not None:
                    if raw:
                        side_error("Dentro de un grupo de columnas solo se admiten tablas con TABLE, directivas y párrafos vacíos.")
                    else:
                        # Word determina la columna; con tags explícitos se usa la última TABLE
                        # (o la pendiente). Los saltos estructurales ya se retiraron en _native_body.
                        lane = self._native_lanes.get(child, side["lane"])
                        para = self.paragraph(child, parent, zone=zone, location=f"{label}, espacio en columna {lane}")
                        if _paragraph_has_images(para):
                            self.diagnostics.error(
                                "LAYOUT-IMAGE-004",
                                "Una imagen está en un párrafo de espacio entre columnas laterales (COLUMNS).",
                                location=f"{label}, espacio en columna {lane}",
                                suggestion="Póngala dentro de una de las tablas de las columnas.")
                        fmt = Paragraph(child, parent).paragraph_format
                        style_fmt = Paragraph(child, parent).style.paragraph_format
                        spacing = fmt.line_spacing if fmt.line_spacing is not None else style_fmt.line_spacing
                        rule = fmt.line_spacing_rule if fmt.line_spacing_rule is not None else style_fmt.line_spacing_rule
                        height = para["es"] * 1.2 * PT_MM
                        if spacing is not None:
                            if hasattr(spacing, "pt"):
                                height = max(height, spacing.pt * PT_MM) if rule == WD_LINE_SPACING.AT_LEAST else spacing.pt * PT_MM
                            else:
                                height *= float(spacing)
                        height = height * len(para["ln"]) + para["bf"] + para["af"]
                        side["spaces"][lane] = side["spaces"].get(lane, 0) + height
                    continue
                result.append(self.paragraph(child, parent, zone=zone, location=f"{label}, párrafo {len(result) + 1}"))
            elif child.tag == qn("w:tbl"):
                tables += 1
                if side is not None and pending is None:
                    side_error("Cada tabla lateral debe estar precedida por TABLE:ID en columnas de Word, o TABLE:ID|COLUMNA con COLUMNS.")
                if side is not None and side.get("native") and pending is not None and self._native_lanes.get(child) != pending["lane"]:
                    side_error("TABLE y su tabla deben estar en la misma columna de Word; escriba TABLE después del salto de columna.")
                block = self.table(child, parent, zone=zone,
                                   content_width=pending["width"] if side is not None and pending else content_width,
                                   location=f"{label}, tabla {tables}")
                if side is not None and pending is not None:
                    if isinstance(block, list) and len(block) == 1:
                        block = block[0]
                    if not isinstance(block, dict) or block.get("gb") or block.get("group_only"):
                        side_error("Cada TABLE lateral debe producir un único bloque; separe las consultas y los cierres GROUP_BOTTOM en grupos normales.")
                    else:
                        if block.get("x", 0) < -0.05 or block.get("x", 0) + sum(block["w"]) > pending["width"] + 0.05:
                            side_error(f"La tabla {pending['id']} excede el ancho de su columna; reduzca su ancho o sangría en Word.")
                        block["side"] = pending
                        space = side["spaces"].pop(pending["lane"], 0)
                        if space:
                            pending["before"] = round(space, 4)
                        side_blocks.append(block)
                        side["ids"].add(pending["id"])
                        side["latest"][pending["lane"]] = pending["id"]
                    pending = None
                if isinstance(block, list):
                    result.extend(block)
                elif block is not None:
                    result.append(block)
            elif child.tag == qn("w:sectPr") or child.tag in MARKERS:
                continue
            else:
                self.diagnostics.error(
                    "LAYOUT-STRUCT-001",
                    "Estructura de Word no admitida.",
                    location=f"{label}: {str(child.tag).rsplit('}', 1)[-1]}",
                )
        if side is not None:
            current[0] = opened_at
            side_error("COLUMNS sin su COLUMNS_END.")
        current[0] = None
        # Párrafos vacíos al final del encabezado/pie no ocupan espacio útil.
        while zone == "page" and result and result[-1]["k"] == "P" and not any(result[-1]["ln"]) \
                and not result[-1].get("im"):
            result.pop()
        if zone == "body":
            def has_visible_paragraph(block: dict[str, Any]) -> bool:
                return _paragraph_has_content(block)

            outer_origin = self.diagnostics.origin
            for index, block in enumerate(result):
                if "gb" not in block:
                    continue
                self.diagnostics.origin = self._origin_of(block) or outer_origin
                query, column = block.pop("gb")
                before_rows = block.pop("gb_before")
                bottom_rows = block.pop("gb_rows")
                # Entre la tabla de datos y la de cierre puede haber párrafos y tablas estáticas:
                # también son del cierre del grupo (ver _group_sections).
                previous_index = next((i for i in range(index - 1, -1, -1) if result[i]["k"] == "D"), None)
                previous = result[previous_index] if previous_index is not None else None
                if previous is not None and ("side" in previous
                                             or any("side" in item for item in result[previous_index + 1:index])):
                    side_error("GROUP_BOTTOM no puede cerrar una tabla de un grupo de columnas laterales.")
                    continue
                if previous is None or previous["q"] != query or "gf" not in previous:
                    self.diagnostics.error("LAYOUT-TABLE-008", "La tabla de cierre debe seguir a una tabla de datos con un solo cierre (GROUP_END_BREAK o GROUP_END_NO_BREAK) del mismo grupo.", location=label)
                    continue
                if any("gb" in item or item.get("group_only") for item in result[previous_index + 1:index]):
                    self.diagnostics.error("LAYOUT-TABLE-008", "Un grupo admite una sola tabla de cierre GROUP_BOTTOM.", location=label)
                    continue
                if any("_ge" in item for item in result[previous_index + 1:index]):
                    self.diagnostics.error(
                        "LAYOUT-TABLE-008", "La tabla GROUP_BOTTOM está después del cierre {{GROUP_END_…}} que termina el grupo.",
                        location=label, suggestion="Mueva el párrafo {{GROUP_END_…:...}} debajo de la tabla GROUP_BOTTOM.")
                    continue
                model_column = self.model.columns.get(column) if self.model is not None else None
                group_names = ([model_column.reset, model_column.group]
                               if model_column is not None and model_column.query == query else [])
                inferred = any(self.model.groups.get(name.upper()) == previous["gf"]["g"]
                               for name in group_names if name and name.upper() != "REPORT") if self.model is not None else False
                if column not in previous["gf"]["g"] and not inferred:
                    self.diagnostics.error("LAYOUT-TABLE-008", "La tabla de cierre usa otro grupo.", location=label)
                    continue
                if not bottom_rows:
                    self.diagnostics.error("LAYOUT-TABLE-008", "GROUP_BOTTOM no tiene contenido debajo de la marca.", location=label)
                    continue
                origin = self._origin_of(block)
                level = self._footer_levels.get(id(previous["gf"]))
                if level is not None and origin and origin.get("table") is not None:
                    self._group_levels[origin["table"], 0, "GROUP_BOTTOM"] = level
                if before_rows:
                    previous["gf"]["before_bottom"] = {
                        key: (before_rows if key == "rs" else value)
                        for key, value in block.items() if key != "k"
                    }
                previous["gf"]["tb"] = {
                    key: (bottom_rows if key == "rs" else value)
                    for key, value in block.items() if key != "k"
                }
                previous["gf"]["bottom"] = True
                block["group_only"] = True
                for paragraph in reversed(result[previous_index + 1:index]):
                    if paragraph["k"] != "P" or has_visible_paragraph(paragraph):
                        break
                    paragraph["group_only"] = True
                for paragraph in result[index + 1:]:
                    if paragraph["k"] != "P" or has_visible_paragraph(paragraph):
                        break
                    paragraph["group_only"] = True
            self.diagnostics.origin = outer_origin
            result = self._keep_groups(result, label)
            result = self._group_sections(result, label)
        for block in result:
            block.pop("_rc", None)
        return result

    def _group_sections(self, blocks: list[dict[str, Any]], label: str) -> list[dict[str, Any]]:
        """Lo que sigue a una tabla de datos con cierre de grupo también es del cierre del grupo.

        Igual que las filas debajo de {{GROUP_END_…}} en la tabla: los párrafos y tablas estáticas
        que siguen se dibujan en cada cierre del grupo, después de sus filas (``bl`` del cierre).
        Terminan en un párrafo con el mismo {{GROUP_END_…:...}} de la tabla, en la siguiente tabla
        de datos, en {{REPORT_BOTTOM}} o al final del cuerpo. Con cierres anidados van al más
        externo; si la tabla termina con una fila sin marca debajo de los cierres (total del
        reporte), lo que sigue se imprime una sola vez.
        """

        def visible(block: dict[str, Any]) -> bool:
            return block["k"] != "P" or _paragraph_has_content(block)

        used_ends: set[int] = set()
        outer_origin = self.diagnostics.origin
        for index, block in enumerate(blocks):
            if block["k"] != "D" or "side" in block:
                continue
            self.diagnostics.origin = self._origin_of(block) or outer_origin
            closes = [block["gf"]] if "gf" in block else block.get("gfs", [])[-1:]
            end = index + 1
            while (end < len(blocks) and blocks[end]["k"] != "D" and not blocks[end].get("rb")
                   and "_ge" not in blocks[end]):
                end += 1
            location = f"{label}, después de la tabla de datos {block['q']}"
            if end < len(blocks) and "_ge" in blocks[end]:
                used_ends.add(end)
                if closes and block.get("_rc"):
                    self.diagnostics.error(
                        "LAYOUT-TABLE-008",
                        "El {{GROUP_END_…:...}} fuera de la tabla sobra: la tabla de datos anterior termina con el "
                        "total del reporte (una fila con contenido debajo del cierre), así que lo que sigue a la tabla "
                        "ya se imprime una sola vez.", location=location, origin=self._origin_of(blocks[end]),
                        suggestion="Borre ese párrafo. Si lo de después de la tabla debe repetirse con cada grupo, "
                                   "suba la fila del total del reporte encima de la fila {{GROUP_END_…}}.")
                    continue
                if not closes:
                    self.diagnostics.error(
                        "LAYOUT-TABLE-008",
                        "El {{GROUP_END_…:...}} fuera de la tabla no cierra nada: la tabla de datos anterior no tiene "
                        "un cierre de grupo que se repita.", location=location, origin=self._origin_of(blocks[end]))
                    continue
                with_break = "nb" not in closes[-1] if "gf" in block else "br" in closes[-1]
                expected = "GROUP_END_BREAK" if with_break else "GROUP_END_NO_BREAK"
                matches = True
                for kind, source, column in blocks[end]["_ge"]:
                    keys = self._group_keys_for_query(source, column, block["q"]) or [column]
                    if kind != expected or closes[-1]["g"][-len(keys):] != keys:
                        matches = False
                if not matches or len(blocks[end]["_ge"]) != 1:
                    self.diagnostics.error(
                        "LAYOUT-TABLE-008",
                        "El {{GROUP_END_…:...}} fuera de la tabla debe ser el mismo marcador que cierra el grupo en la "
                        f"tabla de datos {block['q']}.",
                        location=location, origin=self._origin_of(blocks[end]),
                        suggestion=f"Copie el marcador {expected} de la tabla, con la misma columna, en un párrafo propio.")
                    continue
                origin = self._origin_of(blocks[end])
                level = self._footer_levels.get(id(closes[-1]))
                if level is not None and origin and origin.get("paragraph") is not None:
                    self._group_levels[None, origin["paragraph"], expected] = level
            if block.get("_rc") or not closes:
                continue
            region = blocks[index + 1:end]
            while region and region[-1]["k"] == "P" and not visible(region[-1]):
                region.pop()        # el párrafo vacío que Word exige al final no es del grupo
            if not any(visible(item) and not item.get("group_only") for item in region):
                continue
            if any("side" in item for item in region):
                self.diagnostics.error("LAYOUT-SIDE-001",
                                       "Un grupo de columnas laterales no puede ir en el cierre de un grupo.",
                                       location=location)
                continue
            if any("row_if" in row for item in region if item["k"] == "G" for row in item["rs"]):
                self.diagnostics.error(
                    "LAYOUT-ROW-IF-002", "SHOW_IF_PARAM no se admite en tablas que se repiten con el cierre de un grupo.",
                    location=location,
                    suggestion="Mueva la tabla con SHOW_IF_PARAM debajo del {{GROUP_END_…:...}} que termina el grupo.")
                continue
            if any(offset + item.get("kg", 1) > end - index - 1 for offset, item in enumerate(region)):
                self.diagnostics.error(
                    "LAYOUT-KEEP-002",
                    "Un bloque {{KEEP}} ... {{KEEP_END}} empieza en el cierre del grupo y termina fuera de él.",
                    location=location, suggestion="Cierre el bloque antes del final del grupo.")
                continue
            bottom = next((i for i, item in enumerate(region) if item["k"] == "G" and item.get("group_only")
                           and closes[-1].get("tb") is not None), None)
            if bottom is not None and any(visible(item) and not item.get("group_only") for item in region[bottom + 1:]):
                self.diagnostics.error(
                    "LAYOUT-TABLE-008",
                    "Después de la tabla GROUP_BOTTOM no puede haber contenido del grupo: el cierre termina al pie de la hoja.",
                    location=location,
                    suggestion="Ponga ese contenido antes de la tabla GROUP_BOTTOM, o escriba el {{GROUP_END_…:...}} de la "
                               "tabla en un párrafo después de la tabla GROUP_BOTTOM para imprimirlo una sola vez.")
                continue
            closes[-1]["bl"] = self._copy_origins(region, deepcopy(region))
            for item in region:
                item["group_only"] = True
        self.diagnostics.origin = outer_origin
        for index, block in enumerate(blocks):
            if "_ge" in block and index not in used_ends:
                self.diagnostics.error(
                    "LAYOUT-TABLE-008",
                    "{{GROUP_END_…:...}} fuera de una tabla solo se admite después de la tabla de datos que cierra ese grupo.",
                    location=label, origin=self._origin_of(block))
            block.pop("_ge", None)
        # Un párrafo que solo tenía {{GROUP_END_…:...}} no se imprime.
        return [block for block in blocks if not block.pop("_geo", False)]

    def _keep_rows(self, rows: list[dict[str, Any]], label: str) -> list[dict[str, Any]]:
        """{{KEEP}} ... {{KEEP_END}} en filas de una tabla de datos: la primera fila lleva ``kr``.

        ``kr`` = cantidad de filas que van juntas. El motor las mide antes de dibujarlas; si no
        caben en lo que queda de la hoja (y sí en una hoja vacía), salta de página una vez.
        Ambas marcas deben quedar en la misma sección (encabezado, cierre de grupo o pie).
        """

        result: list[dict[str, Any]] = []
        start: int | None = None
        start_row: dict[str, Any] | None = None
        outer_origin = self.diagnostics.origin
        for row in rows:
            self.diagnostics.origin = self._origin_of(row) or outer_origin
            if row.get("_ks"):
                start_row = row
            opens, closes, only = row.pop("_ks", False), row.pop("_ke", False), row.pop("_km", False)
            if opens:
                if start is not None:
                    self.diagnostics.error("LAYOUT-KEEP-002", "{{KEEP}} sin cerrar el {{KEEP}} anterior: no se admiten anidados.",
                                           location=label, suggestion="Agregue {{KEEP_END}} antes del siguiente {{KEEP}}.")
                start = len(result)
            if not only:
                result.append(row)
            if closes:
                if start is None:
                    self.diagnostics.error(
                        "LAYOUT-KEEP-002", "{{KEEP_END}} sin un {{KEEP}} anterior en la misma sección de la tabla.",
                        location=label,
                        suggestion="{{KEEP}} y {{KEEP_END}} deben quedar ambos en el encabezado, ambos en las filas "
                                   "del cierre de grupo o ambos en el pie de la tabla.")
                elif len(result) == start:
                    self.diagnostics.warning("LAYOUT-KEEP-004", "El bloque {{KEEP}} ... {{KEEP_END}} está vacío.", location=label)
                else:
                    result[start]["kr"] = len(result) - start
                start = None
        self.diagnostics.origin = outer_origin
        if start is not None:
            self.diagnostics.error(
                "LAYOUT-KEEP-002", "{{KEEP}} sin su {{KEEP_END}} en la misma sección de la tabla.", location=label,
                origin=self._origin_of(start_row),
                suggestion="{{KEEP}} y {{KEEP_END}} deben quedar ambos en el encabezado, ambos en las filas "
                           "del cierre de grupo o ambos en el pie de la tabla.")
        return result or rows[:1]

    def _keep_groups(self, blocks: list[dict[str, Any]], label: str) -> list[dict[str, Any]]:
        """{{KEEP}} ... {{KEEP_END}}: el primer bloque lleva ``kg`` = cantidad de bloques del grupo.

        El motor mide esos bloques antes de dibujarlos; si no caben en lo que queda de
        la hoja (y sí en una hoja vacía), salta de página una vez y los dibuja juntos.
        """

        result: list[dict[str, Any]] = []
        start: int | None = None
        start_block: dict[str, Any] | None = None
        outer_origin = self.diagnostics.origin
        for block in blocks:
            self.diagnostics.origin = self._origin_of(block) or outer_origin
            if block.get("_ks"):
                start_block = block
            opens, closes, only = block.pop("_ks", False), block.pop("_ke", False), block.pop("_ko", False)
            if opens:
                if start is not None:
                    self.diagnostics.error("LAYOUT-KEEP-002", "{{KEEP}} sin cerrar el {{KEEP}} anterior: no se admiten anidados.",
                                           location=label, suggestion="Agregue {{KEEP_END}} antes del siguiente {{KEEP}}.")
                start = len(result)
            if not only:
                result.append(block)
            if closes:
                if start is None:
                    self.diagnostics.error("LAYOUT-KEEP-002", "{{KEEP_END}} sin un {{KEEP}} anterior.", location=label)
                    continue
                group = result[start:]
                if any("side" in item for item in group):
                    self.diagnostics.error("LAYOUT-SIDE-001", "KEEP no puede contener un grupo de columnas laterales.", location=label)
                elif any(item["k"] == "D" for item in group):
                    self.diagnostics.error(
                        "LAYOUT-KEEP-003",
                        "Un bloque {{KEEP}} solo admite párrafos y tablas estáticas, no tablas de datos {{COLUMN:...}}.",
                        location=label,
                        suggestion="Mueva {{KEEP}}/{{KEEP_END}} para que la tabla de datos quede fuera del bloque.")
                elif not group:
                    self.diagnostics.warning("LAYOUT-KEEP-004", "El bloque {{KEEP}} ... {{KEEP_END}} está vacío.", location=label)
                else:
                    group[0]["kg"] = len(group)
                start = None
        self.diagnostics.origin = outer_origin
        if start is not None:
            self.diagnostics.error("LAYOUT-KEEP-002", "{{KEEP}} sin su {{KEEP_END}}.", location=label,
                                   origin=self._origin_of(start_block),
                                   suggestion="Escriba {{KEEP_END}} al final del bloque que debe ir junto.")
        return result


def read_layout_template(path: Path, diagnostics: Diagnostics, model: Any = None, *,
                         explicit: bool = False) -> LayoutTemplate | None:
    if inspect_docx_zip(path, diagnostics, allow_images=True) is None:
        return None
    try:
        document = Document(str(path))
    except Exception as exc:
        diagnostics.error("DOCX-STRUCT-001", f"No se pudo abrir la plantilla. {explain_error(exc, path)}", location=str(path))
        return None
    _scan_prohibited_elements(document, diagnostics, allowed=frozenset({"drawing"}))
    # Nombres del SQL anotados (o de sql_names): se leen con su nombre de Reports, como antes de cambiarlos.
    locations = reports_names.locations(document)
    annotated = reports_names.revert_in_memory(document, model)
    if not document.sections or document.element.body.find(qn("w:sectPr")) is None:
        diagnostics.error("DOCX-STRUCT-002", "Faltan las propiedades de la sección final de Word.")
        return None
    section = document.sections[0]
    if section.different_first_page_header_footer:
        diagnostics.error("DOCX-STRUCT-003", "No se admite un encabezado o pie diferente en la primera página.")
    _validate_page_size(section, diagnostics)
    if diagnostics.has_errors:
        return None

    width = round(section.page_width.mm, 2)
    height = round(section.page_height.mm, 2)
    page = {
        "w": width,
        "h": height,
        "mt": round(section.top_margin.mm, 2),
        "mb": round(section.bottom_margin.mm, 2),
        "ml": round(section.left_margin.mm, 2),
        "mr": round(section.right_margin.mm, 2),
        "hd": round(section.header_distance.mm, 2),
        "fd": round(section.footer_distance.mm, 2),
    }
    content_width = width - page["ml"] - page["mr"]
    template = LayoutTemplate(path, sha256(path.read_bytes()).hexdigest(), {})
    reader = _Reader(document, diagnostics, template, model)
    reader.explicit = explicit
    reader._annotated, reader._locations = annotated, locations
    reader._native_items, reader._native_openings, reader._native_lanes = _native_column_items(document, diagnostics, content_width)
    if diagnostics.has_errors:
        return None
    header = [] if section.header.is_linked_to_previous else reader.blocks(
        section.header._element, section.header, zone="page", content_width=content_width, label="Encabezado")
    footer = [] if section.footer.is_linked_to_previous else reader.blocks(
        section.footer._element, section.footer, zone="page", content_width=content_width, label="Pie")
    body = reader.blocks(document.element.body, document._body, zone="body", content_width=content_width, label="Cuerpo")
    # Toda imagen del Word debe haberse leído: una que quede fuera (en un hipervínculo, un campo o
    # un contenido alternativo de Word) no se imprimiría.
    roots = [document.element.body] + [zone._element for zone in (section.header, section.footer)
                                       if not zone.is_linked_to_previous]
    for root in roots:
        for drawing in root.iter(qn("w:drawing")):
            if drawing not in reader._pictures:
                written = alt_text(drawing)
                diagnostics.error(
                    "LAYOUT-IMAGE-005",
                    (f"La imagen «{written}»" if written else "Una imagen")
                    + " está en un lugar que el modo layout no lee (por ejemplo, dentro de un hipervínculo).",
                    suggestion="Muévala a un párrafo o a una celda de tabla, fuera de hipervínculos y campos.",
                    origin=reader.locator.locate(next(drawing.iterancestors(qn("w:p")), None)))
    if not template.data_tables and document.tables:
        diagnostics.warning("LAYOUT-STRUCT-002", "La plantilla no tiene ninguna tabla de datos {{COLUMN:...}}.")
    if diagnostics.has_errors:
        return None
    template.layout = {"page": page, "header": header, "body": body, "footer": footer}
    template.origins = reader._node_origins
    return template
