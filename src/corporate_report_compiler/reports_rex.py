"""Lectura de un ``.rex`` de Oracle Reports 6i.

Reports 6i (``RWCON60``) no exporta XML: convierte un ``.rdf`` a ``.rex``, un
texto con las tablas internas del reporte. Este módulo lee ese texto y escribe
el XML mínimo, con la forma del que da ``rwconverter`` de Reports 12c, que lee
:func:`reports_model.load_reports_model`. Solo se escriben los elementos y
atributos que ese módulo usa; el resto del compilador no distingue el origen.

Forma del ``.rex``::

    DESCRIBE  TABLA            (campos de cada tabla interna; no se usan)
    BEGIN ... END
    DEFINE  TABLA              (un registro por objeto)
    BEGIN
       CLAVE = valor
    END

Valores: número; ``NULLP`` o ``(TIPO) NULLP``; ``<<"texto">>`` (puede ocupar
varias líneas, sin escapar comillas); ``(TLONG)`` seguido en la línea siguiente
de ``<<"...">>``; ``(BINARY)``/``(BLONG)`` seguido de ``<<"hex">>``; y ``N``
seguido en la línea siguiente, con sangría, de ``<<"texto">>`` (texto con su
largo). Las cadenas son bytes cp1252.

Lo que el ``.rex`` codifica con números que no conocemos (otra función de
resumen, otra condición de Data Link, matrices, otras fuentes del sistema) no
se adivina: da un aviso REPORTS-007 y queda como pendiente al crear el proyecto.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from xml.etree import ElementTree as ET

from .diagnostics import Diagnostics
from .messages import explain_error


class RexError(ValueError):
    """El .rex está dañado: ``line`` es la línea (desde 1) donde se notó."""

    def __init__(self, line: int, message: str) -> None:
        super().__init__(f"línea {line}: {message}")
        self.line = line
        self.message = message


@dataclass(slots=True)
class Record:
    table: str
    line: int                                    # línea del DEFINE
    values: dict[str, object] = field(default_factory=dict)
    lines: dict[str, int] = field(default_factory=dict)   # clave -> línea

    def get(self, key: str, default: object = None) -> object:
        return self.values.get(key, default)

    def int(self, key: str) -> int:
        """Valor numérico obligatorio de ``key``."""

        if key not in self.values:
            raise RexError(self.line, f"al registro {self.table} le falta {key}.")
        value = self.values[key]
        if not isinstance(value, int):
            raise RexError(self.lines.get(key, self.line), f"{self.table}.{key} debe ser un número.")
        return value

    def text(self, key: str) -> str | None:
        value = self.values.get(key)
        if value is not None and not isinstance(value, str):
            raise RexError(self.lines.get(key, self.line), f"{self.table}.{key} debe ser un texto.")
        return value


# ------------------------------------------------------------------ lectura del texto
_KEY = re.compile(r"^   (\w+) = (.*)$")
_TYPED = re.compile(r"^\((\w+)\)\s*(.*)$")
_NUMBER = re.compile(r"-?\d+")
_HEX = re.compile(r"[0-9A-Fa-f]*")
BINARY_TYPES = {"BINARY", "BLONG"}


def _text(raw: str) -> str:
    """Texto leído como latin-1 -> el texto cp1252 que escribió Reports."""

    try:
        return raw.encode("latin-1").decode("cp1252")
    except UnicodeError:                         # byte sin carácter en cp1252: se deja como está
        return raw


def parse_rex(data: bytes) -> list[Record]:
    """Registros ``DEFINE`` del .rex, en orden. Lanza :class:`RexError` si está dañado."""

    # latin-1 nunca falla y conserva cada byte: las cadenas se pasan a cp1252 una a una.
    lines = data.decode("latin-1").split("\n")
    lines = [line[:-1] if line.endswith("\r") else line for line in lines]
    while lines and not lines[-1].strip():                 # el salto de línea final no es una línea más
        lines.pop()
    n = len(lines)
    records: list[Record] = []
    i = 0

    def read_string(start: int, body: str, opener_line: int) -> tuple[str, int]:
        """Texto desde ``body`` (lo que sigue a ``<<"``) hasta la línea que termina en ``">>``."""

        parts: list[str] = []
        index = start
        while not body.endswith('">>'):
            parts.append(body)
            if index >= n:
                raise RexError(opener_line, 'texto <<"..." sin cerrar: falta «">>».')
            body = lines[index]
            index += 1
        parts.append(body[:-3])
        return "\n".join(parts), index

    while i < n:
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        if stripped.startswith("/*"):                       # comentario de cabecera
            while i < n and "*/" not in lines[i]:
                i += 1
            if i >= n:
                raise RexError(len(lines), "comentario /* sin cerrar.")
            i += 1
            continue
        words = line.split()
        if words[0] not in ("DESCRIBE", "DEFINE") or len(words) != 2:
            raise RexError(i + 1, f"se esperaba DESCRIBE o DEFINE y se encontró {line[:60]!r}.")
        kind, table, start_line = words[0], words[1], i + 1
        i += 1
        if i >= n or lines[i].strip() != "BEGIN":
            raise RexError(i + 1, f"falta BEGIN después de {kind} {table}.")
        i += 1
        if kind == "DESCRIBE":
            while i < n and lines[i].strip() != "END":
                i += 1
            if i >= n:
                raise RexError(start_line, f"falta END en DESCRIBE {table}.")
            i += 1
            continue
        record = Record(table, start_line)
        while True:
            if i >= n:
                raise RexError(start_line, f"falta END en DEFINE {table}.")
            line = lines[i]
            if line == "END":
                i += 1
                break
            match = _KEY.match(line)
            if match is None:
                raise RexError(i + 1, f"se esperaba «CLAVE = valor» en {table} y se encontró {line[:60]!r}.")
            key, rest = match.groups()
            key_line = i + 1
            i += 1
            value_type = None
            typed = _TYPED.match(rest)
            if typed:
                value_type, rest = typed.groups()
            if rest == "NULLP":
                value: object = None
            elif rest.startswith('<<"'):
                value, i = read_string(i, rest[3:], key_line)
            elif rest == "" and value_type is not None:
                # (TLONG), (BINARY) o (BLONG): el texto empieza en la línea siguiente.
                if i >= n or not lines[i].startswith('<<"'):
                    raise RexError(i + 1, f'{table}.{key} ({value_type}) debe seguir con <<"...">>.')
                value, i = read_string(i + 1, lines[i][3:], i + 1)
            elif _NUMBER.fullmatch(rest):
                if i < n and lines[i].startswith("     ") and lines[i].lstrip().startswith('<<"'):
                    # N y en la línea siguiente, con sangría, el texto de largo N.
                    opener = lines[i].lstrip()
                    value, i = read_string(i + 1, opener[3:], i + 1)
                else:
                    value = int(rest)
            else:
                raise RexError(key_line, f"valor no reconocido en {table}.{key}: {rest[:60]!r}.")
            if isinstance(value, str):
                if value_type in BINARY_TYPES:
                    digits = "".join(value.split())
                    if len(digits) % 2 or not _HEX.fullmatch(digits):
                        raise RexError(key_line, f"{table}.{key} ({value_type}) no es hexadecimal.")
                    value = bytes.fromhex(digits)
                else:
                    value = _text(value)
            record.values[key] = value
            record.lines[key] = key_line
        records.append(record)
    return records


# ------------------------------------------------------------------ XML de 12c
DATATYPES = {0: "character", 1: "number", 2: "date", 7: "character"}
ORACLE_DATATYPES = {2: "number", 12: "date", 96: "aFixedChar"}
SUMMARY_FUNCTIONS = {1: "sum", 5: "maximum", 6: "count"}
LINK_CONDITIONS = {2: "eq"}
LINK_CLAUSES = {1: "where"}
SYSTEM_SOURCES = {3: "CurrentDate", 10: "PageNumber", 12: "PhysicalPageNumber", 13: "TotalPages",
                  15: "TotalPhysicalPages"}
# Valor predeterminado de los parámetros del sistema: 12c no escribe initialValue si es este.
SYSTEM_DEFAULTS = {"BACKGROUND": "No", "COPIES": "1", "DESFORMAT": "dflt", "DESTYPE": "Screen", "PRINTJOB": "Yes"}
REPORT_LEVEL = (0, 1)                      # GROUP_ID / RESET_ID del nivel de reporte

# SRW2_COLUMN.SOURCE
COLUMN, COMPUTED, SYSTEM_PARAMETER, USER_PARAMETER, PLACEHOLDER = 0, 1, 2, 3, 4
# TOOL_PLSQL.TYPE
PLSQL_GROUP_FILTER, PLSQL_FORMULA, PLSQL_FORMAT_TRIGGER = 2, 4, 5
# FORMATFLAG
FLAG_VARIABLE, FLAG_ALL_PAGES, FLAG_MARGIN = 1 << 2, 1 << 10, 1 << 15
# SRW2_COLUMN.FLAGS
FLAG_BREAK, FLAG_DESCENDING, FLAG_HIDDEN_SYSTEM = 1, 2, 128


class _Builder:
    def __init__(self, records: list[Record], diagnostics: Diagnostics, location: str) -> None:
        self.diagnostics = diagnostics
        self.location = location
        self.by: dict[str, list[Record]] = {}
        for record in records:
            self.by.setdefault(record.table, []).append(record)
        self.items = {record.values["ITEMID"]: record for record in records
                      if isinstance(record.values.get("ITEMID"), int)}
        self.columns = self.by.get("SRW2_COLUMN", [])
        self.column_names = {column.int("ITEMID"): self.name(column) for column in self.columns}
        self.groups = {group.int("ITEMID"): group for group in self.by.get("SRW2_GROUP", [])}
        self.queries = {query.int("ITEMID"): query for query in self.by.get("SRW2_QUERY", [])}
        self.elements = {element.int("ITEMID"): element for element in self.by.get("SRW2_ELEMENT", [])}
        self.plsql: dict[int, list[Record]] = {}
        for unit in self.by.get("TOOL_PLSQL", []):
            self.plsql.setdefault(unit.int("OBJECT_ID"), []).append(unit)

    # ------------------------------------------------------------ ayudas
    @staticmethod
    def name(record: Record) -> str:
        value = record.text("NAME")
        if not value:
            raise RexError(record.line, f"al registro {record.table} le falta NAME.")
        return value

    def warn(self, record: Record, message: str) -> None:
        self.diagnostics.warning(
            "REPORTS-007", message, location=f"{self.location}:{record.line}",
            suggestion="El .rex usa un código de Reports 6i que el compilador no conoce: no se adivina. "
                       "Revise ese objeto en Reports Builder y complete a mano lo que el proyecto deje pendiente.")

    def unit(self, owner: int, kind: int) -> str | None:
        return next((self.name(unit) for unit in self.plsql.get(owner, []) if unit.int("TYPE") == kind), None)

    def group_name(self, group_id: int, record: Record) -> str | None:
        group = self.groups.get(group_id)
        if group is None:
            self.warn(record, f"{record.table} {record.get('NAME')!r} apunta al grupo {group_id}, que no existe.")
            return None
        return self.name(group)

    # ------------------------------------------------------------ modelo de datos
    def build(self) -> ET.ElementTree:
        modules = self.by.get("TOOL_MODULE")
        if not modules:
            raise RexError(1, "no es un .rex de Oracle Reports: falta el registro TOOL_MODULE.")
        if "SRW2_DATA_MODEL" not in self.by:
            raise RexError(modules[0].line, "no es un .rex de un reporte: falta el registro SRW2_DATA_MODEL.")
        for table in sorted(self.by):
            if "MATRIX" in table or "CROSS" in table:
                self.warn(self.by[table][0], f"el reporte tiene una matriz ({table}): no se convierte.")
        report = ET.Element("report", name=modules[0].text("MODNAME") or "")
        data = ET.SubElement(report, "data")
        self.parameters(data)
        for query in sorted(self.queries.values(), key=lambda q: q.int("DISP_ORDER")):
            self.query(data, query)
        for group in self.groups.values():
            if group.int("QUERY_ID") not in self.queries:
                self.warn(group, f"el grupo {self.name(group)} no pertenece a ninguna consulta "
                                 "(grupo de producto cruzado de una matriz): no se convierte.")
        for column in sorted((c for c in self.columns if c.int("GROUP_ID") in REPORT_LEVEL
                              and c.int("SOURCE") in (COMPUTED, PLACEHOLDER)),
                             key=lambda c: c.int("DISP_ORDER")):
            self.column(data, column)
        for column in self.columns:
            group = column.int("GROUP_ID")
            source = column.int("SOURCE")
            if source not in (COLUMN, COMPUTED, SYSTEM_PARAMETER, USER_PARAMETER, PLACEHOLDER):
                self.warn(column, f"la columna {self.name(column)} tiene un origen desconocido (SOURCE={source}).")
            elif (source in (COLUMN, COMPUTED, PLACEHOLDER) and group not in REPORT_LEVEL
                  and group not in self.groups):
                self.warn(column, f"la columna {self.name(column)} está en el grupo {group}, que no existe.")
        for link in self.by.get("SRW2_LINK", []):
            self.link(data, link)
        self.layout(report)
        units = ET.SubElement(report, "programUnits")
        for unit in self.by.get("TOOL_PLSQL", []):
            function = ET.SubElement(units, "function", name=self.name(unit))
            code = unit.get("PLSLFID_ST")
            ET.SubElement(function, "textSource").text = code if isinstance(code, str) else ""
        return ET.ElementTree(report)

    def parameters(self, data: ET.Element) -> None:
        by_id = lambda column: column.int("ITEMID")
        for column in sorted((c for c in self.columns if c.int("SOURCE") == USER_PARAMETER), key=by_id):
            attributes = {"name": self.name(column), "datatype": self.datatype(column)}
            initial = column.text("NULL_VALUE")
            if initial is not None:
                attributes["initialValue"] = initial
            ET.SubElement(data, "userParameter", attributes)
        for column in sorted((c for c in self.columns if c.int("SOURCE") == SYSTEM_PARAMETER), key=by_id):
            # 12c lista los parámetros del sistema visibles, los que cambian su valor y MODE/ORIENTATION.
            name = self.name(column)
            value = column.text("NULL_VALUE")
            changed = value is not None and SYSTEM_DEFAULTS.get(name.upper()) != value
            if name.upper() in ("MODE", "ORIENTATION") or changed or not column.int("FLAGS") & FLAG_HIDDEN_SYSTEM:
                attributes = {"name": name}
                if changed:
                    attributes["initialValue"] = value
                ET.SubElement(data, "systemParameter", attributes)

    def datatype(self, column: Record) -> str:
        code = column.int("DATA_TYPE")
        if code not in DATATYPES:
            self.warn(column, f"la columna {self.name(column)} tiene un tipo de dato desconocido "
                              f"(DATA_TYPE={code}): se lee como texto.")
        return DATATYPES.get(code, "character")

    def query(self, data: ET.Element, query: Record) -> None:
        source = ET.SubElement(data, "dataSource", name=self.name(query))
        sql = query.get("QUERYLFID")
        ET.SubElement(source, "select").text = sql if isinstance(sql, str) else ""
        query_id = query.int("ITEMID")
        own = [group for group in self.groups.values() if group.int("QUERY_ID") == query_id]
        ids = {group.int("ITEMID") for group in own}
        chain = [group for group in own if group.int("PARENT_ID") not in ids][:1]
        while chain:
            children = [group for group in own if group.int("PARENT_ID") == chain[-1].int("ITEMID")]
            if len(children) > 1:
                self.warn(children[1], f"la consulta {self.name(query)} tiene grupos hermanos: "
                                       "solo se sigue la primera cadena de grupos.")
            if not children or children[0] in chain:
                break
            chain.append(children[0])
        for group in own:
            if group not in chain:
                self.warn(group, f"el grupo {self.name(group)} queda fuera de la cadena de grupos de "
                                 f"{self.name(query)}: se agrega al final.")
                chain.append(group)
        for group in chain:
            element = ET.SubElement(source, "group", name=self.name(group))
            group_id = group.int("ITEMID")
            for column in sorted((c for c in self.columns if c.int("GROUP_ID") == group_id),
                                 key=lambda c: c.int("DISP_ORDER")):
                self.column(element, column)
            filter_type = group.int("GLF_TYPE")
            if filter_type == 1:
                function = self.unit(group_id, PLSQL_GROUP_FILTER)
                if function:
                    ET.SubElement(element, "filter", type="plsql", plsqlFilter=function)
            elif filter_type != 0:
                self.warn(group, f"el grupo {self.name(group)} tiene un filtro de tipo desconocido "
                                 f"(GLF_TYPE={filter_type}): no se aplica.")

    def column(self, parent: ET.Element, column: Record) -> None:
        source = column.int("SOURCE")
        name = self.column_names[column.int("ITEMID")]
        attributes = {"name": name}
        null_value = column.text("NULL_VALUE")
        if null_value is not None:
            attributes["valueIfNull"] = null_value
        if source == COLUMN:
            element = self.elements.get(column.int("SOURCE_ID"))
            oracle = ORACLE_DATATYPES.get(element.int("ODATA_TYPE")) if element is not None else None
            oracle = oracle or {1: "number", 2: "date"}.get(column.int("DATA_TYPE"))
            if oracle:
                attributes["oracleDatatype"] = oracle
            flags = column.int("FLAGS")
            if not flags & FLAG_BREAK:
                attributes["breakOrder"] = "none"
            elif flags & FLAG_DESCENDING:
                attributes["breakOrder"] = "descending"
            item = ET.SubElement(parent, "dataItem", attributes)
            ET.SubElement(item, "dataDescriptor",
                          {"order": str(element.int("SEL_ORDER"))} if element is not None else {})
        elif source == COMPUTED and column.int("OPERATOR"):
            operator = column.int("OPERATOR")
            function = SUMMARY_FUNCTIONS.get(operator)
            if function is None:
                function = f"desconocida_6i_{operator}"
                self.warn(column, f"el total {name} usa una función de resumen desconocida "
                                  f"(OPERATOR={operator}): queda pendiente.")
            summed = self.column_names.get(column.int("SOURCE_ID"))
            if summed is None:
                self.warn(column, f"el total {name} resume la columna {column.int('SOURCE_ID')}, que no existe.")
            reset = column.int("RESET_ID")
            attributes.update(source=summed or "", function=function,
                              reset="report" if reset in REPORT_LEVEL else (self.group_name(reset, column) or "report"))
            ET.SubElement(parent, "summary", attributes)
        elif source == COMPUTED:
            function = self.unit(column.int("ITEMID"), PLSQL_FORMULA)
            if function:
                attributes["source"] = function
            attributes["datatype"] = self.datatype(column)
            ET.SubElement(parent, "formula", attributes)
        elif source == PLACEHOLDER:
            attributes["datatype"] = self.datatype(column)
            ET.SubElement(parent, "placeholder", attributes)

    def link(self, data: ET.Element, link: Record) -> None:
        operator, clause = link.int("OPERATOR"), link.int("CLAUSE")
        condition = LINK_CONDITIONS.get(operator)
        sql_clause = LINK_CLAUSES.get(clause)
        child = self.groups.get(link.int("CHILD_ID"))
        child_query = self.queries.get(child.int("QUERY_ID")) if child is not None else None
        if condition is None or sql_clause is None:
            self.warn(link, f"un Data Link usa una condición o cláusula desconocida (OPERATOR={operator}, "
                            f"CLAUSE={clause}): queda pendiente.")
            # Fuera de las condiciones conocidas: la conversión lo deja como pendiente a mano.
            condition = f"desconocida_6i_{operator}_{clause}"
        if child_query is None:
            self.warn(link, f"un Data Link apunta al grupo {link.int('CHILD_ID')}, que no tiene consulta.")
        parent = link.int("PARENT_ID")
        ET.SubElement(data, "link", {
            "parentGroup": self.name(self.groups[parent]) if parent in self.groups else "",
            "parentColumn": self.column_names.get(link.int("P_COLUMN"), ""),
            "childQuery": self.name(child_query) if child_query is not None else "",
            "childColumn": self.column_names.get(link.int("C_COLUMN"), ""),
            "condition": condition,
            "sqlClause": sql_clause or f"desconocida_6i_{clause}",
        })

    # ------------------------------------------------------------ diseño
    def layout(self, report: ET.Element) -> None:
        section = ET.SubElement(ET.SubElement(report, "layout"), "section", name="main")
        regions = {"body": ET.SubElement(section, "body"), "margin": ET.SubElement(section, "margin")}
        objects = [record for table in ("SRW2_FRAME", "SRW2_FIELD", "SRW2_BOILERPLATE")
                   for record in self.by.get(table, [])]
        frames = [record for record in objects if record.table == "SRW2_FRAME"]

        def region(record: Record) -> str:
            return "margin" if record.int("FORMATFLAG") & FLAG_MARGIN else "body"

        def box(record: Record) -> tuple[int, int, int, int]:
            return record.int("X"), record.int("Y"), record.int("WD"), record.int("HT")

        def contains(outer: Record, inner: Record) -> bool:
            ox, oy, ow, oh = box(outer)
            ix, iy, iw, ih = box(inner)
            return ox <= ix and oy <= iy and ix + iw <= ox + ow and iy + ih <= oy + oh

        # Qué objeto va dentro de cuál solo se deduce por geometría: el marco más chico que lo
        # contiene en la misma región. Con dos marcos del mismo tamaño, el de menor DISP_ORDER es el de afuera.
        parents: dict[int, Record | None] = {}
        for record in objects:
            candidates = [frame for frame in frames
                          if frame is not record and region(frame) == region(record) and contains(frame, record)
                          and not (box(frame)[2:] == box(record)[2:]
                                   and frame.int("DISP_ORDER") > record.int("DISP_ORDER"))]
            parents[record.int("ITEMID")] = (min(candidates, key=lambda f: box(f)[2] * box(f)[3])
                                             if candidates else None)
        segments: dict[int, list[Record]] = {}
        for segment in self.by.get("SRW2_TEXT_SEGMENT", []):
            segments.setdefault(segment.int("ITEMID"), []).append(segment)
        strings = {(record.int("groupid"), record.int("stringid")): record.get("str")
                   for record in self.by.get("ROSSTRINGS", [])}
        tags = {tag.int("ITEMID"): tag for tag in self.by.get("SRW2_DISPLAY_TAG", [])}
        made: dict[int, ET.Element] = {}
        visiting: set[int] = set()

        def emit(record: Record) -> ET.Element:
            item_id = record.int("ITEMID")
            if item_id in made:
                return made[item_id]
            parent = parents[item_id]
            if parent is not None and parent.int("ITEMID") in visiting:
                parent = None                      # ciclo imposible en un .rex sano: se deja en la región
            visiting.add(item_id)
            holder = emit(parent) if parent is not None else regions[region(record)]
            visiting.discard(item_id)
            name = self.name(record)
            if record.table == "SRW2_FRAME":
                group_id = record.int("GROUP_ID")
                if group_id:
                    element = ET.SubElement(holder, "repeatingFrame", name=name,
                                            source=self.group_name(group_id, record) or "")
                else:
                    element = ET.SubElement(holder, "frame", name=name)
            elif record.table == "SRW2_FIELD":
                source_id = record.int("SOURCE_ID")
                source = self.column_names.get(source_id) or SYSTEM_SOURCES.get(source_id)
                attributes = {"name": name}
                if source:
                    attributes["source"] = source
                elif source_id:
                    self.warn(record, f"el campo {name} muestra una fuente del sistema desconocida "
                                      f"(SOURCE_ID={source_id}): queda sin origen.")
                mask = record.text("MASK")
                if mask:
                    attributes["formatMask"] = mask
                element = ET.SubElement(holder, "field", attributes)
            elif record.int("TYPE") != 0:
                element = ET.SubElement(holder, "graphic", name=name)
            else:
                element = ET.SubElement(holder, "text", name=name)
                for segment in sorted(segments.get(item_id, []), key=lambda s: s.int("SEG_ORDER")):
                    node = ET.SubElement(element, "textSegment")
                    tag = tags.get(segment.int("TAG"))
                    font = {}
                    if tag is not None and tag.int("FONTWEIGHT") >= 7:
                        font["bold"] = "yes"
                    if tag is not None and tag.int("FONTSTYLE") & 4:
                        font["underline"] = "yes"
                    ET.SubElement(node, "font", font)
                    raw = strings.get((item_id, segment.int("SEG_ORDER")))
                    raw = raw if isinstance(raw, bytes) else b""
                    ET.SubElement(node, "string").text = raw.rstrip(b"\0").decode("cp1252", "replace")
            flags = record.int("FORMATFLAG")
            if flags & FLAG_VARIABLE:
                ET.SubElement(element, "generalLayout", verticalElasticity="variable")
            advanced = {}
            if flags & FLAG_ALL_PAGES:
                advanced["printObjectOnPage"] = "allPage"
            trigger = self.unit(item_id, PLSQL_FORMAT_TRIGGER)
            if trigger:
                advanced["formatTrigger"] = trigger
            if advanced:
                ET.SubElement(element, "advancedLayout", advanced)
            made[item_id] = element
            return element

        for record in sorted(objects, key=lambda r: r.int("DISP_ORDER")):
            emit(record)


def rex_to_xml(rex: Path, destination: Path, diagnostics: Diagnostics) -> Path | None:
    """Escribe en ``destination`` el XML del Modelo de Datos del ``.rex``; None si no se pudo."""

    rex = Path(rex)
    try:
        data = rex.read_bytes()
    except OSError as exc:
        diagnostics.error("REPORTS-003", f"No se pudo leer el .rex. {explain_error(exc, rex)}", location=str(rex))
        return None
    try:
        tree = _Builder(parse_rex(data), diagnostics, str(rex)).build()
    except RexError as exc:
        diagnostics.error(
            "REPORTS-006", f"El .rex está dañado en la línea {exc.line}: {exc.message}",
            location=f"{rex}:{exc.line}",
            suggestion="Vuelva a convertir el .rdf a .rex con Reports 6i (RWCON60) y no lo edite a mano.")
        return None
    try:
        ET.indent(tree)
        tree.write(destination, encoding="utf-8", xml_declaration=True)
    except OSError as exc:
        diagnostics.error("REPORTS-002", f"No se pudo escribir el XML convertido del .rex. "
                                         f"{explain_error(exc, destination)}", location=str(destination))
        return None
    return destination
