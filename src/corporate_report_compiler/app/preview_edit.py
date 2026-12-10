"""Ediciones pequeñas del Word originadas en los controles de Vista previa."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ..markers import TOKEN_PATTERN
from ..review import _replace, _segments


class PreviewEditError(ValueError):
    pass


# ------------------------ UBICACIÓN Y PÁRRAFOS ------------------------
def _root(document: Any, part: str) -> Any:
    if part == "body":
        return document.element.body
    if part == "header":
        return document.sections[0].header._element
    if part == "footer":
        return document.sections[0].footer._element
    raise PreviewEditError("La zona del Word no se puede editar desde la Vista previa.")


def _direct(element: Any, tag: str) -> list[Any]:
    return [child for child in element if child.tag == qn(tag)]


def _place(document: Any, origin: dict[str, Any]) -> tuple[Any, Any | None, Any | None]:
    root = _root(document, str(origin.get("part") or ""))
    tables = _direct(root, "w:tbl")
    number = int(origin.get("table") or 0)
    if number < 1 or number > len(tables):
        raise PreviewEditError("La tabla cambió desde la última validación; vuelva a validar.")
    table = tables[number - 1]
    row = cell = None
    if origin.get("row"):
        rows = _direct(table, "w:tr")
        index = int(origin["row"])
        if index < 1 or index > len(rows):
            raise PreviewEditError("La fila cambió desde la última validación; vuelva a validar.")
        row = rows[index - 1]
        if origin.get("cell"):
            cells = _direct(row, "w:tc")
            index = int(origin["cell"])
            if index < 1 or index > len(cells):
                raise PreviewEditError("La celda cambió desde la última validación; vuelva a validar.")
            cell = cells[index - 1]
    return table, row, cell


def _paragraph(text: str, sample: Any | None = None) -> Any:
    p, run, node = OxmlElement("w:p"), OxmlElement("w:r"), OxmlElement("w:t")
    if sample is not None:
        props = sample.find(qn("w:pPr"))
        if props is not None:
            p.append(deepcopy(props))
        sample_run = next(sample.iter(qn("w:r")), None)
        if sample_run is not None and sample_run.find(qn("w:rPr")) is not None:
            run.append(deepcopy(sample_run.find(qn("w:rPr"))))
    node.text = text
    node.set(qn("xml:space"), "preserve")
    run.append(node)
    p.append(run)
    return p


def _row_markers(row: Any, group: bool) -> list[tuple[Any, tuple[int, int], str]]:
    kinds = {"GROUP", "GROUP_REPEAT"} if group else {"TABLE_HEADER", "TABLE_HEADER_REPEAT"}
    found = []
    for paragraph in row.iter(qn("w:p")):
        text, _ = _segments(paragraph)
        for match in TOKEN_PATTERN.finditer(text):
            kind = match.group(1).split(":", 1)[0].strip().upper()
            if kind in kinds:
                found.append((paragraph, match.span(), match.group(0)))
    return found


# ------------------------ CAMBIOS EN TABLAS ------------------------
def _set_row_mode(row: Any, payload: dict[str, Any]) -> None:
    group = bool(payload["group"])
    kind = "GROUP" if group else "TABLE_HEADER"
    if payload["repeat"]:
        kind += "_REPEAT"
    existing = _row_markers(row, group)
    if existing:
        for paragraph, span, old in reversed(existing):
            argument = old[2:-2].split(":", 1)[1]
            _replace(paragraph, span, f"{{{{{kind}:{argument}}}}}")
        return
    names = (payload.get("names") or [payload["name"]]) if group else [payload["name"]]
    markers = "".join(f"{{{{{kind}:{name}}}}}" for name in names)
    first = _direct(row, "w:tc")[0]
    first.insert(1 if first.find(qn("w:tcPr")) is not None else 0, _paragraph(markers))


def _add_label(cell: Any, payload: dict[str, Any]) -> None:
    text = payload["text"]
    if payload.get("condition"):
        text = f"{{{{LABEL_IF:{payload['condition']}|{text}}}}}"
    cell.append(_paragraph(text))


def _edit_label(document: Any, cell: Any, origin: dict[str, Any], payload: dict[str, Any]) -> None:
    root = _root(document, str(origin["part"]))
    paragraphs = list(root.iter(qn("w:p")))
    index = int(origin["paragraph"])
    if index < 0 or index >= len(paragraphs) or paragraphs[index] not in list(cell.iter(qn("w:p"))):
        raise PreviewEditError("El rótulo cambió desde la última validación; vuelva a validar.")
    paragraph = paragraphs[index]
    old, _ = _segments(paragraph)
    if "{{" in old or old != payload["old"]:
        raise PreviewEditError("El rótulo cambió desde la última validación; vuelva a validar.")
    _replace(paragraph, (0, len(old)), payload["text"])


def _header_cell(entry: dict[str, Any], index: int, widths: list[int], sample_cells: list[Any],
                 count: int, payload: dict[str, Any]) -> Any:
    width = sum(widths[entry["c"]:entry["c"] + entry["sp"]])
    cell, props = OxmlElement("w:tc"), OxmlElement("w:tcPr")
    if len(sample_cells) == count:
        old_props = sample_cells[index].find(qn("w:tcPr"))
        if old_props is not None:
            props = deepcopy(old_props)
            for tag in ("w:vMerge", "w:gridSpan"):
                for node in props.findall(qn(tag)):
                    props.remove(node)
    if entry["sp"] > 1:
        span = OxmlElement("w:gridSpan")
        span.set(qn("w:val"), str(entry["sp"]))
        props.append(span)
    tc_width = props.find(qn("w:tcW"))
    if tc_width is None:
        tc_width = OxmlElement("w:tcW")
        props.insert(0, tc_width)
    tc_width.set(qn("w:w"), str(width))
    tc_width.set(qn("w:type"), "dxa")
    cell.append(props)
    if index == 0:
        kind = "TABLE_HEADER_REPEAT" if payload["repeat"] else "TABLE_HEADER"
        cell.append(_paragraph(f"{{{{{kind}:{payload['query']}}}}}"))
    sample = next(sample_cells[index].iter(qn("w:p")), None) if len(sample_cells) == count else None
    cell.append(_paragraph(entry["text"], sample))
    return cell


def _add_header(table: Any, payload: dict[str, Any]) -> None:
    grid = table.find(qn("w:tblGrid"))
    if grid is None:
        raise PreviewEditError("La tabla del Word no define sus columnas; vuelva a validarla.")
    widths = [int(node.get(qn("w:w"), "0")) for node in grid if node.tag == qn("w:gridCol")]
    cells = payload["cells"]
    if any(cell["c"] < 0 or cell["sp"] < 1 or cell["c"] + cell["sp"] > len(widths) for cell in cells):
        raise PreviewEditError("Las celdas de la fila no coinciden con el Word.")
    rows = _direct(table, "w:tr")
    before, format_at = int(payload["before_row"]), int(payload["format_row"])
    if before < 1 or before > len(rows) or format_at < 1 or format_at > len(rows):
        raise PreviewEditError("La fila de referencia cambió; vuelva a validar el Word.")
    sample_row = rows[format_at - 1]
    sample_cells = _direct(sample_row, "w:tc")
    new_row = OxmlElement("w:tr")
    row_props = sample_row.find(qn("w:trPr"))
    if row_props is not None:
        new_row.append(deepcopy(row_props))
    for index, entry in enumerate(cells):
        new_row.append(_header_cell(entry, index, widths, sample_cells, len(cells), payload))
    table.insert(list(table).index(rows[before - 1]), new_row)


# ------------------------ EDICIÓN DEL DOCUMENTO ------------------------
def apply_docx_edit(path: Path, origin: dict[str, Any], action: str, payload: dict[str, Any]) -> None:
    """Aplica una acción al .docx cerrado, conservando los demás elementos de la tabla."""

    document = Document(str(path))
    table, row, cell = _place(document, origin)
    if action == "row_mode":
        if row is None:
            raise PreviewEditError("Seleccione una fila del Word.")
        _set_row_mode(row, payload)
    elif action == "add_label":
        if cell is None:
            raise PreviewEditError("Seleccione una celda del Word.")
        _add_label(cell, payload)
    elif action == "edit_label":
        if cell is None or "paragraph" not in origin:
            raise PreviewEditError("Seleccione un rótulo de una celda.")
        _edit_label(document, cell, origin, payload)
    elif action == "add_header":
        _add_header(table, payload)
    else:
        raise PreviewEditError("Acción de diseño desconocida.")
    document.save(str(path))


# ------------------------ BORDES (modo «Bordes» de la Vista previa) ------------------------
# Orden de los hijos según el esquema de Word: tcBorders va después de estos y antes del resto.
_BEFORE_BORDERS = ("w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge")
_SIDE_TAGS = {"t": ("top",), "l": ("left", "start"), "b": ("bottom",), "r": ("right", "end")}
_SIDE_ORDER = ("top", "left", "start", "bottom", "right", "end", "insideH", "insideV", "tl2br", "tr2bl")


def _cell_of(document: Any, origin: dict[str, Any]) -> Any:
    """La celda (w:tc) del origen, comprobando que sigue siendo la misma (su primer párrafo).

    Una celda de una tabla dentro de otra tiene la fila y la celda de la tabla interna: no coincide
    con su párrafo y se rechaza en lugar de cambiar otra celda.
    """

    _table, _row, cell = _place(document, origin)
    if cell is None:
        raise PreviewEditError("Seleccione una celda del Word.")
    first = next((child for child in cell if child.tag == qn("w:p")), None)
    root = _root(document, str(origin.get("part") or ""))
    root = root.getroottree().getroot()
    index = next((i for i, p in enumerate(root.iter(qn("w:p"))) if p is first), None)
    if "paragraph" in origin and index != origin["paragraph"]:
        raise PreviewEditError("Esa celda está dentro de otra tabla o cambió desde la última validación: "
                               "cambie su borde directamente en Word.")
    return cell


def check_cells(path: Path, origins: list[dict[str, Any]]) -> None:
    """Comprueba en el .docx guardado que todas las celdas siguen donde dice su origen."""

    document = Document(str(path))
    for origin in origins:
        _cell_of(document, origin)


def _set_border(cell: Any, side: str, border: list[Any] | None) -> None:
    props = cell.find(qn("w:tcPr"))
    if props is None:
        props = OxmlElement("w:tcPr")
        cell.insert(0, props)
    borders = props.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        anchor = None
        for child in props:
            if child.tag in {qn(tag) for tag in _BEFORE_BORDERS}:
                anchor = child
        if anchor is None:
            props.insert(0, borders)
        else:
            anchor.addnext(borders)
    names = _SIDE_TAGS[side]
    for old in [child for child in borders if child.tag in {qn(f"w:{name}") for name in names}]:
        borders.remove(old)
    node = OxmlElement(f"w:{names[0]}")
    if border is None:
        node.set(qn("w:val"), "nil")
    else:
        node.set(qn("w:val"), border[2] if len(border) == 3 else "single")
        node.set(qn("w:sz"), str(round(float(border[0]) * 8)))
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), str(border[1]).upper())
    position = _SIDE_ORDER.index(names[0])
    after = next((child for child in borders if child.tag.rsplit("}", 1)[-1] in _SIDE_ORDER
                  and _SIDE_ORDER.index(child.tag.rsplit("}", 1)[-1]) > position), None)
    if after is None:
        borders.append(node)
    else:
        after.addprevious(node)


def apply_docx_borders(path: Path, edits: list[dict[str, Any]]) -> None:
    """Escribe en el .docx cerrado los bordes de celdas de tablas fijas: ``{origin, side, border}``."""

    document = Document(str(path))
    cells = [(_cell_of(document, edit["origin"]), edit) for edit in edits]
    for cell, edit in cells:
        _set_border(cell, edit["side"], edit["border"])
    document.save(str(path))
