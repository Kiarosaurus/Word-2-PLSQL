"""Ejemplos de la paleta: cómo se ve un marcador en el Word y cómo sale en el PDF.

Cada ejemplo es un fragmento de Word (una tabla) que se arma con python-docx, se lee con el lector
real (``layout_reader``) y se dibuja con el motor de la vista previa (``preview``), así que muestra
exactamente lo que imprime el reporte. Los datos son propios de estos ejemplos y realistas (una
cuenta académica: carreras, alumnos y cuotas); la vista previa del proyecto sigue con sus datos
ficticios.

El resultado es un recorte de lo relevante, no la hoja entera: las filas que importan llevan una
banda de color y una llamada numerada (①, ②) que se repite en el Word y en el PDF. Los marcadores
que cambian de hoja se muestran con dos recortes: el final de la hoja 1 y el inicio de la hoja 2.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
import html
import re
import tempfile
from pathlib import Path
from typing import Any

from .diagnostics import Diagnostics
from .preview import ALL, CELL, _Engine, _num

# Datos realistas de la cuenta académica (ordenados por carrera, como los pide el reporte).
_QUERY = "CUOTAS"
_ROWS: list[dict[str, Any]] = [
    {"CARRERA": "Administración", "CODIGO": "2026-0142", "ALUMNO": "Lucía Fernández Rojas",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 450.00},
    {"CARRERA": "Administración", "CODIGO": "2026-0142", "ALUMNO": "Lucía Fernández Rojas",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1280.00},
    {"CARRERA": "Administración", "CODIGO": "2026-0187", "ALUMNO": "Mateo Quispe Huamán",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 450.00},
    {"CARRERA": "Ingeniería Civil", "CODIGO": "2026-0203", "ALUMNO": "Valeria Torres Medina",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 520.00},
    {"CARRERA": "Ingeniería Civil", "CODIGO": "2026-0203", "ALUMNO": "Valeria Torres Medina",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1490.00},
    {"CARRERA": "Ingeniería Civil", "CODIGO": "2026-0219", "ALUMNO": "Diego Salazar Paredes",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1490.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0251", "ALUMNO": "Camila Rojas Villanueva",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 450.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0251", "ALUMNO": "Camila Rojas Villanueva",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1150.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0266", "ALUMNO": "Sebastián Chávez Ramos",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 450.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0266", "ALUMNO": "Sebastián Chávez Ramos",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1150.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0274", "ALUMNO": "Andrea Mendoza Lazo",
     "CONCEPTO": "Matrícula 2026-I", "VENCE": date(2026, 3, 13), "MONTO": 450.00},
    {"CARRERA": "Psicología", "CODIGO": "2026-0274", "ALUMNO": "Andrea Mendoza Lazo",
     "CONCEPTO": "Cuota 1", "VENCE": date(2026, 4, 15), "MONTO": 1150.00},
]

# Colores de las llamadas: el de los grupos es el mismo amarillo con que el compilador resalta
# GROUP y sus cierres en el Word (primer nivel); los demás marcadores usan el azul de la ventana.
_GROUP = "#f5c518"
_ACCENT = "#24508f"
_HEADER_FILL = "E9EDF3"


def _ink(color: str) -> str:
    """Color del número sobre la llamada: oscuro sobre el amarillo de los grupos."""

    return "#3d3100" if color == _GROUP else "#ffffff"

_BORDER = "B9C0CA"

_HEADER = ["Código", "Alumno", "Concepto", "Monto S/"]
_DETAIL = ["{{COLUMN:CUOTAS.CODIGO}}", "{{COLUMN:CUOTAS.ALUMNO}}", "{{COLUMN:CUOTAS.CONCEPTO}}",
           "{{COLUMN:CUOTAS.MONTO|999,990.00}}"]
_WIDTHS = [27.0, 46.0, 33.0, 24.0]


@dataclass(frozen=True)
class Callout:
    """Fila del Word que se resalta, con su llamada numerada."""

    row: int                  # fila del fragmento de Word
    needle: str               # texto de esa fila que la identifica en el layout leído
    text: str                 # leyenda de la llamada
    color: str = _ACCENT


@dataclass(frozen=True)
class Example:
    kind: str
    title: str
    description: str
    use: str
    mistake: str
    rows: list[list[str]]               # texto de cada celda; "" en una celda unida a la anterior
    spans: dict[int, list[int]]         # fila -> cuántas columnas ocupa cada celda (si no son todas 1)
    header_rows: frozenset[int]
    focus: frozenset[str]               # tipos de marcador que se destacan en el Word
    callouts: list[Callout]
    data: int                           # cuántas filas de datos se usan
    split: bool = False                 # True: final de la hoja 1 e inicio de la hoja 2
    numeric: frozenset[str] = field(default_factory=lambda: frozenset({"MONTO"}))


_EXAMPLES: dict[str, Example] = {}


def _add(example: Example) -> None:
    _EXAMPLES[example.kind] = example


_add(Example(
    kind="COLUMN",
    title="COLUMN · valor de cada registro",
    description="Imprime el valor de una columna de la consulta. La fila de la tabla que lo contiene se repite "
                "una vez por cada registro.",
    use="En la fila de detalle de una tabla de datos: una celda por columna.",
    mistake="Usarlo en una fila de títulos o de totales: ahí va FIELD (un valor aislado) o SUM (un total).",
    rows=[_HEADER, _DETAIL],
    spans={}, header_rows=frozenset({0}), focus=frozenset({"COLUMN"}),
    callouts=[Callout(1, "{{COLUMN:CUOTAS.CODIGO", "La fila con COLUMN se imprime una vez por cada registro de la consulta.")],
    data=4,
))

_add(Example(
    kind="GROUP",
    title="GROUP · fila de grupo",
    description="Marca la fila que se imprime cada vez que cambia el valor de la columna indicada (una ruptura). "
                "Sale una sola vez por grupo; no se repite si el grupo continúa en otra hoja.",
    use="En una fila antes del detalle, con el título del grupo. Ciérrelo con GROUP_END_NO_BREAK (sigue en la "
        "misma hoja) o GROUP_END_BREAK (cada grupo en hoja nueva) para imprimir subtotales.",
    mistake="Ordenar la consulta por otra columna: si los registros de un grupo no vienen juntos, el grupo se "
            "abre varias veces. Ordene el SQL por la columna del grupo.",
    rows=[_HEADER,
          ["{{GROUP:CUOTAS.CARRERA}}Carrera: {{FIELD:CUOTAS.CARRERA}}", "", "", ""],
          _DETAIL,
          ["{{GROUP_END_NO_BREAK:CUOTAS.CARRERA}}Subtotal de la carrera", "", "", "{{SUM:CUOTAS.MONTO|999,990.00}}"]],
    spans={1: [4], 3: [3, 1]}, header_rows=frozenset({0}), focus=frozenset({"GROUP", "GROUP_END_NO_BREAK"}),
    callouts=[Callout(1, "Carrera:", "GROUP: se imprime al empezar cada carrera.", _GROUP),
              Callout(3, "Subtotal de la carrera", "GROUP_END_NO_BREAK: cierra la carrera con su subtotal; "
                                                   "la siguiente sigue en la misma hoja.", _GROUP)],
    data=6,
))

_add(Example(
    kind="TABLE_HEADER_REPEAT",
    title="TABLE_HEADER_REPEAT · títulos en cada hoja",
    description="Marca la fila de títulos de una tabla de datos. Se imprime al inicio de la tabla y otra vez "
                "arriba de cada hoja donde la tabla continúa.",
    use="En la primera celda de la fila de títulos, con el nombre de la consulta: {{TABLE_HEADER_REPEAT:CUOTAS}}.",
    mistake="Confundirla con el encabezado de página de Word: ese se imprime en todas las hojas, aunque la tabla "
            "ya haya terminado. Si los títulos deben salir una sola vez, use TABLE_HEADER.",
    rows=[["{{TABLE_HEADER_REPEAT:CUOTAS}}" + _HEADER[0], *_HEADER[1:]], _DETAIL],
    spans={}, header_rows=frozenset({0}), focus=frozenset({"TABLE_HEADER_REPEAT"}),
    callouts=[Callout(0, "Código", "Los títulos vuelven a salir arriba de la hoja 2, donde sigue la tabla.")],
    data=12, split=True,
))


def kinds() -> list[str]:
    """Marcadores que tienen ejemplo."""

    return list(_EXAMPLES)


# ------------------------------------------------------------------ fragmento de Word
def _build_docx(example: Example, path: Path) -> None:
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    document = Document()
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    for name in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, name, Mm(15))
    table = document.add_table(rows=len(example.rows), cols=len(_WIDTHS))
    table.autofit = False
    margins = OxmlElement("w:tblCellMar")          # 0,6 mm arriba y abajo, 1,5 mm a los lados
    for side, twips in (("top", 34), ("left", 85), ("bottom", 34), ("right", 85)):
        margin = OxmlElement(f"w:{side}")
        margin.set(qn("w:w"), str(twips))
        margin.set(qn("w:type"), "dxa")
        margins.append(margin)
    table._tbl.tblPr.append(margins)
    for grid, width in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), _WIDTHS):
        grid.set(qn("w:w"), str(round(width / 25.4 * 1440)))          # el lector toma los anchos de la grilla
    for r, texts in enumerate(example.rows):
        row = table.rows[r]
        cells = row.cells
        spans = example.spans.get(r, [1] * len(_WIDTHS))
        column = 0
        for span in spans:
            cell = cells[column].merge(cells[column + span - 1]) if span > 1 else cells[column]
            cell.width = Mm(sum(_WIDTHS[column:column + span]))
            text = texts[column]
            paragraph = cell.paragraphs[0]
            paragraph.add_run(text).bold = r in example.header_rows or bool(re.search(r"\{\{GROUP", text))
            if re.search(r"\{\{(SUM|COLUMN:CUOTAS\.MONTO)", text) or (r in example.header_rows and column == 3):
                paragraph.alignment = 2                              # derecha
            properties = cell._tc.get_or_add_tcPr()
            borders = OxmlElement("w:tcBorders")
            for side in ("top", "left", "bottom", "right"):
                border = OxmlElement(f"w:{side}")
                border.set(qn("w:val"), "single")
                border.set(qn("w:sz"), "4")
                border.set(qn("w:color"), _BORDER)
                borders.append(border)
            properties.append(borders)
            if r in example.header_rows:
                shading = OxmlElement("w:shd")
                shading.set(qn("w:val"), "clear")
                shading.set(qn("w:fill"), _HEADER_FILL)
                properties.append(shading)
            column += span
    document.add_paragraph()
    document.save(str(path))


def _row_text(row: dict[str, Any]) -> str:
    return "".join(run.get("t", "") for cell in row.get("cs", []) for para in cell.get("ps", [])
                   for line in para.get("ln", []) for run in line)


def _data_rows(table: dict[str, Any]) -> list[dict[str, Any]]:
    rows = list(table.get("hd", [])) + ([table["bd"]] if isinstance(table.get("bd"), dict) else [])
    rows += list(table.get("ft", []))
    for close in ([table["gf"]] if isinstance(table.get("gf"), dict) else []) + list(table.get("gfs", [])):
        rows += list(close.get("rs", []))
    return rows


def _read(example: Example) -> dict[str, Any]:
    from .layout_reader import read_layout_template

    with tempfile.TemporaryDirectory(prefix="print-ejemplo-") as folder:
        path = Path(folder) / f"{example.kind.lower()}.docx"
        _build_docx(example, path)
        diagnostics = Diagnostics()
        template = read_layout_template(path, diagnostics)
    errors = [item.message for item in diagnostics.items if item.severity == "ERROR"]
    if template is None or errors:
        raise ValueError(f"El ejemplo de {example.kind} no se pudo leer: " + "; ".join(errors))
    layout = template.layout
    for block in layout.get("body", []):
        if block.get("k") != "D":
            continue
        for row in _data_rows(block):
            text = _row_text(row)
            for number, callout in enumerate(example.callouts, 1):
                if callout.needle in text:
                    row["_mark"] = number
    return layout


# ------------------------------------------------------------------ dibujo con el motor
class _Rows:
    """Las filas realistas en el formato que pide el motor (``Sample``)."""

    def __init__(self, count: int) -> None:
        self.rows = count
        self.levels: list[list[str]] = []

    def value(self, row: int, column: str) -> Any:
        return _ROWS[row].get(column.upper()) if 0 <= row < self.rows else None


class _ExampleEngine(_Engine):
    def __init__(self, definition: dict[str, Any], count: int) -> None:
        super().__init__(definition, "normal")
        self._rows = _Rows(count)
        self.bands: list[tuple[int, int, float, float, float, float]] = []   # hoja, llamada, x, y, w, h
        self.lines: list[tuple[int, float, float]] = []                      # hoja, y, alto de cada fila

    def sample(self, query: str, levels: list[list[str]] | None = None) -> Any:
        return self._rows

    def table_row(self, table: dict[str, Any], row: dict[str, Any] | None, y: float, draw: bool,
                  fixed: float | None = None, mode: int = ALL, cell: dict[str, Any] | None = None) -> float:
        total = super().table_row(table, row, y, draw, fixed, mode, cell)
        if draw and mode != CELL:
            self.lines.append((self.current, y, total))
        if draw and mode != CELL and row is not None and row.get("_mark"):
            width = sum(_num(value) for value in table.get("w") or [])
            self.bands.append((self.current, int(row["_mark"]), self.cell_x(table, 0), y, width, total))
        return total


def _merged(bands: list[tuple[int, int, float, float, float, float]]) -> list[list[float]]:
    """Filas resaltadas seguidas de la misma llamada, en una sola banda."""

    merged: list[list[float]] = []
    for page, number, x, y, w, h in sorted(bands, key=lambda band: (band[0], band[3])):
        last = merged[-1] if merged else None
        if last and last[0] == page and last[1] == number and abs(last[3] + last[5] - y) < 0.05:
            last[5] += h
        else:
            merged.append([page, number, x, y, w, h])
    return merged


_SHOWN = 3              # filas de cada lado del salto en los ejemplos con salto
_MARGIN = 9.0          # mm a la izquierda del recorte (lugar de la llamada)
_PAD = 3.0             # mm alrededor del recorte


def _crops(example: Example, engine: _ExampleEngine, result: dict[str, Any]) -> list[tuple[int, str, float, float, float, float]]:
    """(hoja, rótulo, x, y, ancho, alto) de cada recorte."""

    boxes: dict[int, list[float]] = {}
    for (page, _table), (x, top, width, bottom, _t) in engine.extents.items():
        box = boxes.setdefault(page, [x, top, x + width, bottom])
        box[0], box[1], box[2], box[3] = min(box[0], x), min(box[1], top), max(box[2], x + width), max(box[3], bottom)
    if example.split:
        # Filas enteras: las últimas de la hoja 1 y las primeras de la hoja 2.
        first = [(y, h) for page, y, h in engine.lines if page == 0][-_SHOWN:]
        second = [(y, h) for page, y, h in engine.lines if page == 1][:_SHOWN + 1]
        crops = []
        for page, label, lines in ((0, "Final de la hoja 1", first), (1, "Inicio de la hoja 2", second)):
            x, _top, right, _bottom = boxes[page]
            top, bottom = lines[0][0], lines[-1][0] + lines[-1][1]
            crops.append((page, label, x - _MARGIN, top - _PAD, right - x + _MARGIN + _PAD, bottom - top + 2 * _PAD))
        return crops
    x, top, right, bottom = boxes[0]
    return [(0, "", x - _MARGIN, top - _PAD, right - x + _MARGIN + _PAD, bottom - top + 2 * _PAD)]


_NUMBERS = "123456"


_ROWS_PER_PAGE = 6.5      # filas de detalle que caben en la hoja 1 de los ejemplos con salto


def _draw(example: Example, layout: dict[str, Any], height: float) -> tuple[_ExampleEngine, dict[str, Any]]:
    page = {"w": 160.0, "h": height, "ml": 15.0, "mr": 15.0, "mt": 6.0, "mb": 6.0, "hd": 0.0, "fd": 0.0}
    engine = _ExampleEngine({"layout": dict(layout, header=[], footer=[], page=page), "parameters": [],
                             "constants": {}}, example.data)
    return engine, engine.render()


def _pdf_html(example: Example, layout: dict[str, Any]) -> str:
    engine, result = _draw(example, layout, 400.0)
    if example.split:
        # Hoja corta: la tabla se corta después de unas pocas filas, como al final de una hoja real.
        _x, top, _w, bottom, _t = next(iter(engine.extents.values()))
        row = (bottom - top) / (example.data + 1)
        engine, result = _draw(example, layout, 12.0 + row * (1 + _ROWS_PER_PAGE))
    if engine.errors:
        raise ValueError(f"El ejemplo de {example.kind} no se pudo dibujar: " + "; ".join(engine.errors))
    sheets = []
    for page_no, label, x, y, w, h in _crops(example, engine, result):
        items = "".join(result["pages"][page_no])
        bands = ""
        for band_page, number, bx, by, bw, bh in _merged(engine.bands):
            if band_page != page_no:
                continue
            color = example.callouts[number - 1].color
            bands += (f'<div class="band" style="left:{bx - 0.6:.3f}mm;top:{by:.3f}mm;width:{bw + 1.2:.3f}mm;'
                      f'height:{bh:.3f}mm;--c:{color};--t:{_ink(color)}"></div>'
                      f'<div class="call" style="left:{bx - 6.4:.3f}mm;top:{by + bh / 2 - 2.2:.3f}mm;--c:{color};--t:{_ink(color)}">'
                      f'{_NUMBERS[number - 1]}</div>')
        caption = f'<div class="cap">{html.escape(label)}</div>' if label else ""
        if sheets:
            caption = '<div class="break">salto de hoja</div>' + caption
        cut = (" cut-top" if page_no == 0 else " cut-bottom") if example.split else ""
        sheets.append(f'{caption}<div class="crop{cut}" style="width:{w:.3f}mm;height:{h:.3f}mm">'
                      f'<div class="inner" style="left:{-x:.3f}mm;top:{-y:.3f}mm">{items}{bands}</div></div>')
    return "".join(sheets)


# ------------------------------------------------------------------ el Word, dibujado en HTML
def _split_tokens(text: str) -> list[Any]:
    """Texto partido en trozos sueltos y marcadores ``{{...}}`` (como objetos Match)."""

    parts: list[Any] = []
    position = 0
    for match in re.finditer(r"\{\{[^{}]*\}\}", text):
        if match.start() > position:
            parts.append(text[position:match.start()])
        parts.append(match)
        position = match.end()
    if position < len(text):
        parts.append(text[position:])
    return parts


def _breakable(text: str) -> str:
    """Marcador escapado que se parte después de «:», «.» y «|», no a mitad de palabra."""

    return re.sub(r"([:.|])", r"\1<wbr>", html.escape(text))


def _word_html(example: Example) -> str:
    def token(match: re.Match) -> str:
        text = match.group(0)
        kind = re.match(r"\{\{\s*([A-Z_]+)", text).group(1)
        if kind in example.focus:
            group = kind.startswith("GROUP")
            return f'<span class="tok focus{" group" if group else ""}">{_breakable(text)}</span>'
        return f'<span class="tok">{_breakable(text)}</span>'

    marks = {callout.row: (number, callout.color) for number, callout in enumerate(example.callouts, 1)}
    body = []
    for r, texts in enumerate(example.rows):
        spans = example.spans.get(r, [1] * len(_WIDTHS))
        cells, column = [], 0
        for span in spans:
            text = texts[column]
            content = "".join(token(part) if isinstance(part, re.Match) else html.escape(part)
                              for part in _split_tokens(text))
            right = bool(re.search(r"\{\{(SUM|COLUMN:CUOTAS\.MONTO)", text)) or (r in example.header_rows and column == 3)
            classes = " ".join(filter(None, ["head" if r in example.header_rows else "", "right" if right else ""]))
            cells.append(f'<td colspan="{span}" class="{classes}">{content}</td>')
            column += span
        mark = marks.get(r)
        gutter = (f'<td class="gut"><span class="call" style="--c:{mark[1]};--t:{_ink(mark[1])}">{_NUMBERS[mark[0] - 1]}</span></td>'
                  if mark else '<td class="gut"></td>')
        row_class = ' class="marked"' if mark else ""
        style = f' style="--c:{mark[1]};--t:{_ink(mark[1])}"' if mark else ""
        body.append(f"<tr{row_class}{style}>{gutter}{''.join(cells)}</tr>")
    cols = "".join(f'<col style="width:{width}mm">' for width in [_MARGIN - 1, *_WIDTHS])
    return f'<table class="word" style="width:{_MARGIN - 1 + sum(_WIDTHS):.1f}mm"><colgroup>{cols}</colgroup>{"".join(body)}</table>'


# Fragmento para una raíz Shadow DOM: sus estilos no tocan la ventana ni los de la ventana lo tocan.
# La ventana ajusta la escala de los dos lados (.fit) al ancho disponible.
_STAGE = """<style>
  * { box-sizing: border-box; }
  :host { display: block; font: 12px/1.45 "Segoe UI", Arial, sans-serif; color: #1f2329; }
  .panel { padding: 10px 14px 14px; background: #fff; border: 1px solid #dfe3e8; border-radius: 6px; }
  .label { display: flex; align-items: center; gap: 8px; margin: 0 0 10px; font: 600 10.5px "Segoe UI", sans-serif;
           letter-spacing: .08em; text-transform: uppercase; color: #6b7380; }
  .label::after { content: ""; flex: 1; border-top: 1px solid #edf0f3; }
  .then { display: flex; align-items: center; justify-content: center; gap: 6px; height: 26px;
          font-size: 11px; color: #8a919b; }
  .then::before { content: "↓"; font-size: 14px; color: #a7aeb7; }
  .fit { width: max-content; }
  /* El Word */
  table.word { border-collapse: collapse; table-layout: fixed; font: 9pt Arial, sans-serif; color: #000; }
  table.word td { border: 1px solid #b9c0ca; padding: .8mm 1.2mm; vertical-align: top; overflow-wrap: break-word; }
  table.word td.gut { border: 0; padding: 0 1.6mm 0 0; vertical-align: middle; }
  table.word td.head { background: #e9edf3; font-weight: bold; }
  table.word td.right { text-align: right; }
  table.word tr.marked td:not(.gut) { background-image: linear-gradient(color-mix(in srgb, var(--c) 10%, transparent),
                                                                          color-mix(in srgb, var(--c) 10%, transparent)); }
  table.word td.head:not(.gut) { background-color: #e9edf3; }
  .tok { font: 6.8pt/1.25 Consolas, "Cascadia Mono", monospace; color: #9aa1aa; font-weight: normal; }
  .tok.focus { color: #12305c; background: #dbe6f5; border-radius: 2px; padding: 0 1px; font-weight: 600; }
  .tok.focus.group { color: #3d3100; background: #ffe45c; }
  /* El PDF */
  .cap { margin: 0 0 4px; font: 600 10px "Segoe UI", sans-serif; color: #8a919b; }
  .crop { position: relative; overflow: hidden; background: #fff; border: 1px solid #e6e9ed; border-radius: 3px;
          box-shadow: 0 1px 3px rgba(20, 30, 45, .08); font-family: Helvetica, Arial, sans-serif; }
  /* La tabla sigue más allá del recorte: el borde cortado se desvanece. */
  .crop.cut-top { -webkit-mask-image: linear-gradient(to bottom, transparent 0, #000 7mm); }
  .crop.cut-bottom { -webkit-mask-image: linear-gradient(to top, transparent 0, #000 7mm); }
  .break { display: flex; align-items: center; gap: 8px; margin: 8px 0; font-size: 10.5px; color: #8a919b; }
  .break::before, .break::after { content: ""; flex: 1; border-top: 1px dashed #c3c9d1; }
  .inner { position: absolute; }
  .t { position: absolute; white-space: pre; line-height: 1; color: #000; }
  .rule, .fill { position: absolute; }
  .band { position: absolute; background: color-mix(in srgb, var(--c) 11%, transparent); border-left: .8mm solid var(--c);
          mix-blend-mode: multiply; }
  .call { position: absolute; width: 4.2mm; height: 4.2mm; display: flex; align-items: center; justify-content: center;
          border-radius: 50%; background: var(--c); color: var(--t); font: 700 8px "Segoe UI", sans-serif; line-height: 1; }
  td.gut .call { position: static; margin-left: auto; }
  .legend { margin: 12px 0 0; padding: 0; list-style: none; display: grid; gap: 6px; }
  .legend li { display: grid; grid-template-columns: 18px 1fr; gap: 8px; align-items: start; }
  .legend .call { position: static; width: 17px; height: 17px; font-size: 9.5px; margin-top: 1px; }
</style>
<section class="panel"><p class="label">En el Word</p><div class="fit">__WORD__</div></section>
<div class="then">al ejecutar el reporte en APEX</div>
<section class="panel"><p class="label">En el PDF</p><div class="fit">__PDF__</div></section>
<ul class="legend">__LEGEND__</ul>"""


_CACHE: dict[str, dict[str, str]] = {}


def example(kind: str) -> dict[str, str]:
    """Título, textos y el HTML (Word arriba, PDF abajo) del ejemplo de un marcador."""

    kind = kind.upper()
    if kind in _CACHE:
        return _CACHE[kind]
    spec = _EXAMPLES.get(kind)
    if spec is None:
        raise KeyError(kind)
    layout = _read(spec)
    legend = "".join(f'<li><span class="call" style="--c:{callout.color};--t:{_ink(callout.color)}">{_NUMBERS[number - 1]}</span>'
                     f"<span>{html.escape(callout.text)}</span></li>"
                     for number, callout in enumerate(spec.callouts, 1))
    stage = (_STAGE.replace("__WORD__", _word_html(spec)).replace("__PDF__", _pdf_html(spec, layout))
             .replace("__LEGEND__", legend))
    _CACHE[kind] = {"kind": kind, "title": spec.title, "description": spec.description, "use": spec.use,
                    "mistake": spec.mistake, "html": stage}
    return _CACHE[kind]
