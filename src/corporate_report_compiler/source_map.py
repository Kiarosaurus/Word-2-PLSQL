"""Mapa de origen: de dónde del Word sale cada diagnóstico y cada nodo del layout.

Un *origen* es un diccionario con el lugar exacto en el documento:

- ``part``: ``body`` (cuerpo), ``header`` (encabezado) o ``footer`` (pie de Word).
- ``paragraph``: posición del párrafo en la parte, contando desde 0 todos los párrafos en el
  orden del documento, incluidos los de las celdas (la misma cuenta que la copia de revisión).
- ``table``: número de la tabla en la parte (desde 1, solo tablas de primer nivel).
- ``row``: número de fila en la tabla (desde 1).
- ``cell``: número de celda en la fila, como la cuenta Word (desde 1; una celda combinada
  horizontalmente es una sola).
- ``column``: columna de la cuadrícula donde empieza la celda (desde 1), como en los
  mensajes «fila 3, columna 2».
- ``text``: el texto del párrafo (o de la celda), abreviado, para reconocerlo.

Solo se incluyen las claves que corresponden. El origen se calcula a partir del XML del
propio elemento: no depende del texto de los mensajes ni cambia los artefactos compilados.
"""

from __future__ import annotations

from typing import Any

from docx.oxml.ns import qn


PARTS = {"document": "body", "hdr": "header", "ftr": "footer"}
TEXT_LIMIT = 80


def _local(tag: Any) -> str:
    return str(tag).rsplit("}", 1)[-1]


def _text(element: Any) -> str:
    text = " ".join("".join(node.text or "" for node in element.iter(qn("w:t"))).split())
    return text if len(text) <= TEXT_LIMIT else text[:TEXT_LIMIT - 3] + "..."


class SourceLocator:
    """Calcula orígenes con índices en caché por documento (cada parte se recorre una sola vez)."""

    def __init__(self) -> None:
        self._paragraphs: dict[Any, dict[Any, int]] = {}    # raíz -> {w:p: posición}
        self._tables: dict[Any, dict[Any, int]] = {}        # contenedor -> {w:tbl: número}

    def paragraph_index(self, paragraph: Any) -> int | None:
        root = paragraph.getroottree().getroot()
        index = self._paragraphs.get(root)
        if index is None:
            index = self._paragraphs[root] = {p: i for i, p in enumerate(root.iter(qn("w:p")))}
        return index.get(paragraph)

    def _table_number(self, table: Any) -> int | None:
        container = table.getparent()
        if container is None:
            return None
        numbers = self._tables.get(container)
        if numbers is None:
            numbers = self._tables[container] = {
                child: n for n, child in enumerate((c for c in container if c.tag == qn("w:tbl")), 1)}
        return numbers.get(table)

    def locate(self, element: Any) -> dict[str, Any] | None:
        """Origen de un párrafo (w:p), celda (w:tc), fila (w:tr) o tabla (w:tbl) del Word.

        None si el elemento no pertenece al documento (por ejemplo, un párrafo sintético).
        """

        if element is None:
            return None
        root = element.getroottree().getroot()
        part = PARTS.get(_local(root.tag))
        if part is None:
            return None
        origin: dict[str, Any] = {"part": part}
        paragraph = element if element.tag == qn("w:p") else None
        if paragraph is None and element.tag == qn("w:tc"):
            # La celda se ubica por su primer párrafo (así Word puede llevar el cursor ahí).
            paragraph = next((child for child in element if child.tag == qn("w:p")), None)
        if paragraph is not None:
            index = self.paragraph_index(paragraph)
            if index is not None:
                origin["paragraph"] = index
        cell = element if element.tag == qn("w:tc") else next(element.iterancestors(qn("w:tc")), None)
        row = element if element.tag == qn("w:tr") else next(element.iterancestors(qn("w:tr")), None)
        tables = ([element] if element.tag == qn("w:tbl") else []) + list(element.iterancestors(qn("w:tbl")))
        if tables:
            number = self._table_number(tables[-1])            # la tabla de primer nivel
            if number is not None:
                origin["table"] = number
        if row is not None:
            table = row.getparent()
            origin["row"] = [child for child in table if child.tag == qn("w:tr")].index(row) + 1
        if cell is not None and row is not None:
            cells = [child for child in row if child.tag == qn("w:tc")]
            origin["cell"] = cells.index(cell) + 1
            origin["column"] = _grid_start(row, cell) + 1
        text_source = paragraph if element.tag == qn("w:p") else (cell if cell is not None else None)
        if text_source is not None:
            text = _text(text_source)
            if text:
                origin["text"] = text
        return origin

    def locate_cell(self, row: Any, column: int) -> dict[str, Any] | None:
        """Origen de la celda de ``row`` (w:tr) que empieza en la columna de cuadrícula ``column`` (desde 0)."""

        for cell in (child for child in row if child.tag == qn("w:tc")):
            if _grid_start(row, cell) == column:
                return self.locate(cell)
        origin = self.locate(row)
        if origin is not None:
            origin["column"] = column + 1
        return origin


def _grid_start(row: Any, cell: Any) -> int:
    """Columna de la cuadrícula (desde 0) donde empieza la celda: gridBefore + anchos anteriores."""

    def value(node: Any, default: int) -> int:
        try:
            return max(int(node.get(qn("w:val"), str(default))), 0) if node is not None else default
        except ValueError:
            return default

    props = row.find(qn("w:trPr"))
    column = value(props.find(qn("w:gridBefore")), 0) if props is not None else 0
    for child in row:
        if child is cell:
            return column
        if child.tag == qn("w:tc"):
            tc_props = child.find(qn("w:tcPr"))
            column += value(tc_props.find(qn("w:gridSpan")) if tc_props is not None else None, 1)
    return column


def build_source_map(layout: dict[str, Any], records: dict[int, tuple[Any, dict[str, Any]]]) -> dict[str, dict[str, Any]]:
    """Ruta de cada nodo del layout -> su origen en el Word.

    ``records``: ``id(nodo) -> (nodo, origen)`` anotado al leer. Las rutas son de estilo
    JSON Pointer sobre el layout compilado: ``/body/3/rs/0/cs/1/ps/0`` es el primer
    párrafo de la segunda celda de la primera fila del cuarto bloque del cuerpo. Un nodo
    copiado después de leerlo (por ejemplo, al dividir una tabla GROUP_BOTTOM) no figura.
    """

    result: dict[str, dict[str, Any]] = {}

    def walk(value: Any, path: str) -> None:
        if isinstance(value, dict):
            record = records.get(id(value))
            if record is not None and record[0] is value:
                result[path] = dict(record[1])
            for key, child in value.items():
                if isinstance(child, (dict, list)):
                    walk(child, f"{path}/{key}")
        elif isinstance(value, list):
            for index, child in enumerate(value):
                if isinstance(child, (dict, list)):
                    walk(child, f"{path}/{index}")

    walk(layout, "")
    return result


PART_NAMES = {"body": "Cuerpo", "header": "Encabezado", "footer": "Pie de página"}


def describe_origin(origin: dict[str, Any] | None) -> str:
    """El origen en palabras, para mostrarlo al usuario: «Word · Cuerpo · tabla 2, fila 3, celda 1 · «Total»»."""

    if not origin:
        return ""
    if origin.get("file"):
        return f"SQL · {str(origin['file']).replace(chr(92), '/').rsplit('/', 1)[-1]}"
    parts = ["Word", PART_NAMES.get(str(origin.get("part")), str(origin.get("part") or "documento"))]
    place = []
    if origin.get("table"):
        place.append(f"tabla {origin['table']}")
    if origin.get("row"):
        place.append(f"fila {origin['row']}")
    if origin.get("cell"):
        place.append(f"celda {origin['cell']}")
    if place:
        parts.append(", ".join(place))
    if origin.get("text"):
        parts.append(f"«{origin['text']}»")
    return " · ".join(parts)
