"""Construye el manual ilustrado de Word desde su Markdown vigente.

El estilo es el de un libro de divulgación «para principiantes»: portada, partes, aperturas de
capítulo con «En este capítulo», íconos al margen de los recuadros y una hoja de trucos al final.
Todo sale de ``docs/Manual_de_uso.md``. Además del Markdown habitual se leen estas marcas, que un
visor de Markdown no muestra:

- ``<!-- word:indice -->`` … ``<!-- /word:indice -->``: el índice.
- ``<!-- word:pagina -->``: el siguiente título empieza en una hoja nueva.
- ``<!-- word:iconos -->``: la tabla «Íconos de este manual» (sale de ``CALLOUTS``).
- ``<!-- word:parte N · Título · Descripción -->``: banda de una parte del manual.
- ``<!-- word:capitulo uno | dos | tres -->``: lo que se aprende en el capítulo (va tras el título).
- ``> **ETIQUETA ·** texto``: recuadro con ícono (RECUERDA, CONSEJO, ANTES DE SEGUIR, OJO, DATO TÉCNICO).
"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "docs" / "Manual_de_uso.md"
DESTINATION = ROOT / "docs" / "Manual_de_uso.docx"
INK = RGBColor(35, 44, 54)
BLUE_HEX = "164D75"
BLUE = RGBColor.from_string(BLUE_HEX)
SKY = "EAF2F8"                         # azul muy claro: fondos de apoyo
TEXT_WIDTH = 7.0                       # ancho útil de la hoja Carta con márgenes de 0,75"
WHITE = RGBColor(255, 255, 255)

# Recuadros: ícono, color fuerte (franja con el ícono), color suave (fondo) y para qué sirve.
CALLOUTS = {
    "RECUERDA": ("📌", BLUE_HEX, SKY, "Lo importante, para que no se te pase."),
    "CONSEJO": ("💡", "2D6A3E", "EAF4EC", "Un atajo o una forma más cómoda de hacerlo."),
    "ANTES DE SEGUIR": ("✋", "B9770E", "FDF3E1", "Un paso que tienes que hacer sí o sí antes de continuar."),
    "OJO": ("👁", "B3261E", "FCECEA", "Algo que puede salir mal si no le prestas atención."),
    "DATO TÉCNICO": ("⚙", "5B4B8A", "F1EEF8", "Detalles para curiosos. Si tienes prisa, sáltalos."),
}


# ------------------------------------------------------------------ piezas de Word
def shade(cell, color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    fill = OxmlElement("w:shd")
    fill.set(qn("w:val"), "clear")
    fill.set(qn("w:fill"), color)
    tc_pr.append(fill)


def cell_margins(cell, top: int, start: int, bottom: int, end: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    margins = OxmlElement("w:tcMar")
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        margins.append(node)
    tc_pr.append(margins)


def cell_borders(cell, color: str, edges: dict[str, int]) -> None:
    """Bordes de una celda: {lado: grosor en octavos de punto}."""
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        node = OxmlElement(f"w:{edge}")
        if edge in edges:
            node.set(qn("w:val"), "single")
            node.set(qn("w:sz"), str(edges[edge]))
            node.set(qn("w:color"), color)
        else:
            node.set(qn("w:val"), "nil")
        borders.append(node)
    cell._tc.get_or_add_tcPr().append(borders)


def no_borders(table) -> None:
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "nil")
        borders.append(node)
    table._tbl.tblPr.append(borders)


def fixed_widths(table, widths: list[float]) -> None:
    """Anchos de verdad: Word usa el de cada celda (tcW), no solo el de la columna."""
    table.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Inches(width)


def centered_cell(cell) -> None:
    """Todo lo de una tabla va centrado en vertical, sin el espacio de párrafo que lo descentra."""
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)


def keep_row(row) -> None:
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def box(document, widths: list[float], *, align_center: bool = True):
    """Tabla sin bordes de una fila, con anchos fijos y que no se parte entre hojas."""
    table = document.add_table(rows=1, cols=len(widths))
    if align_center:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
    no_borders(table)
    fixed_widths(table, widths)
    keep_row(table.rows[0])
    return table


def spacer(document, points: float = 4, *, keep: bool = False):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = Pt(points)
    paragraph.paragraph_format.keep_with_next = keep
    return paragraph


def symbol_run(paragraph, text: str, size: float, color: RGBColor | str):
    run = paragraph.add_run(text)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color) if isinstance(color, str) else color
    fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
    for attribute in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attribute), "Segoe UI Symbol")
    return run


def spaced(run, twentieths: int) -> None:
    """Letras separadas (rótulos en mayúsculas)."""
    node = OxmlElement("w:spacing")
    node.set(qn("w:val"), str(twentieths))
    run._r.get_or_add_rPr().append(node)


def bottom_rule(paragraph, color: str = BLUE_HEX, size: int = 18) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    p_pr.append(borders)


def add_inline(paragraph, value: str) -> None:
    """Escribe énfasis y código corto sin perder el texto del Markdown."""
    pieces = re.split(r"(\*\*[^*]+\*\*|`[^`]+`|\[[^]]+\]\([^)]+\)|\*[^*]+\*)", value)
    for piece in pieces:
        if not piece:
            continue
        if piece.startswith("**") and piece.endswith("**"):
            paragraph.add_run(piece[2:-2]).bold = True
        elif piece.startswith("`") and piece.endswith("`"):
            run = paragraph.add_run(piece[1:-1])
            run.font.name = "Consolas"
            run.font.size = Pt(9)
            run.font.color.rgb = BLUE
        elif piece.startswith("[") and "](" in piece:
            label = piece[1:piece.index("](")]
            run = paragraph.add_run(label)
            run.font.color.rgb = BLUE
            run.underline = True
        elif piece.startswith("*") and piece.endswith("*"):
            paragraph.add_run(piece[1:-1]).italic = True
        else:
            paragraph.add_run(piece)


def make_styles(document) -> None:
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True          # la portada va sin número
    for name in ("Normal", "Title", "Heading 1", "Heading 2", "Heading 3"):
        style = document.styles[name]
        style.font.name = "Aptos"
        style.font.color.rgb = INK
    normal = document.styles["Normal"]
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15
    for name, size, before in (("Heading 1", 24, 2), ("Heading 2", 14, 14), ("Heading 3", 11.5, 10)):
        style = document.styles[name]
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLUE
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.keep_with_next = True
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = footer.add_run("Manual de uso  •  ")
    run.font.color.rgb = BLUE
    run.font.size = Pt(9)
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)


# ------------------------------------------------------------------ bloques del manual
def add_cover(document, title: str, tagline: str, parts: list[tuple[str, str, str]]) -> None:
    """Portada: una banda azul grande con el título, la promesa del manual y sus partes."""
    spacer(document, 60)
    band = box(document, [TEXT_WIDTH])
    cell = band.rows[0].cells[0]
    shade(cell, BLUE_HEX)
    cell_margins(cell, 500, 420, 500, 420)
    kicker = cell.paragraphs[0]
    run = kicker.add_run("COMPILADOR DE REPORTES APEX")
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor.from_string("BFD7EA")
    spaced(run, 40)
    name = cell.add_paragraph()
    run = name.add_run(title)
    run.bold = True
    run.font.size = Pt(44)
    run.font.color.rgb = WHITE
    promise = cell.add_paragraph()
    run = promise.add_run(tagline)
    run.font.size = Pt(13)
    run.font.color.rgb = WHITE
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_after = Pt(8)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    spacer(document, 28)
    heading = document.add_paragraph()
    run = heading.add_run("LO QUE VAS A ENCONTRAR")
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = BLUE
    spaced(run, 30)
    for number, name, description in parts:
        row = box(document, [0.85, TEXT_WIDTH - 0.85])
        badge, text = row.rows[0].cells
        shade(badge, BLUE_HEX)
        shade(text, SKY)
        cell_margins(badge, 90, 60, 90, 60)
        cell_margins(text, 90, 180, 90, 120)
        label = badge.paragraphs[0]
        label.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = label.add_run("PARTE")
        run.bold = True
        run.font.size = Pt(7)
        run.font.color.rgb = WHITE
        spaced(run, 20)
        digit = badge.add_paragraph()
        digit.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = digit.add_run(number)
        run.bold = True
        run.font.size = Pt(20)
        run.font.color.rgb = WHITE
        line = text.paragraphs[0]
        run = line.add_run(name)
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = BLUE
        detail = text.add_paragraph()
        run = detail.add_run(description)
        run.font.size = Pt(10)
        centered_cell(badge)
        centered_cell(text)
        spacer(document, 5)
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def add_icons(document) -> None:
    """«Íconos de este manual»: cada recuadro con su ícono y para qué sirve."""
    document.add_paragraph("Íconos de este manual", style="Heading 2")
    intro = document.add_paragraph("A lo largo del manual verás estos íconos al costado de algunos recuadros. "
                                   "Así sabes de un vistazo qué tipo de nota es.")
    intro.paragraph_format.space_after = Pt(8)
    for label, (icon, strong, soft, meaning) in CALLOUTS.items():
        row = box(document, [1.05, TEXT_WIDTH - 1.05])
        badge, text = row.rows[0].cells
        _badge(badge, label, icon, strong)
        shade(text, soft)
        cell_margins(text, 80, 200, 80, 120)
        add_inline(text.paragraphs[0], meaning)
        centered_cell(text)
        spacer(document, 4)
    spacer(document, 6)


def _badge(cell, label: str, icon: str, strong: str) -> None:
    shade(cell, strong)
    cell_margins(cell, 100, 60, 100, 60)
    mark = cell.paragraphs[0]
    mark.alignment = WD_ALIGN_PARAGRAPH.CENTER
    symbol_run(mark, icon, 22, WHITE)
    name = cell.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = name.add_run(label)
    run.bold = True
    run.font.size = Pt(7.5 if len(label) > 8 else 8.5)
    run.font.color.rgb = WHITE
    centered_cell(cell)


def add_callout(document, line: str) -> None:
    """Recuadro llamativo: franja de color con ícono y etiqueta, y el texto a su lado."""
    text = line.removeprefix("> ")
    label, _, detail = text.partition(" ·** ")
    label = label.removeprefix("**").strip().upper()
    icon, strong, soft, _meaning = CALLOUTS.get(label, CALLOUTS["RECUERDA"])
    spacer(document, 6, keep=True)
    table = box(document, [1.05, TEXT_WIDTH - 1.05])
    badge, body = table.rows[0].cells
    _badge(badge, label, icon, strong)
    shade(body, soft)
    cell_margins(body, 130, 200, 130, 180)
    add_inline(body.paragraphs[0], detail)
    cell_borders(body, strong, {"top": 8, "bottom": 8, "right": 8})
    centered_cell(body)
    spacer(document, 10)


def add_part(document, marker: str) -> None:
    """Banda de una parte: «PARTE 2» y su título en una franja azul, con lo que trae."""
    number, title, description = (piece.strip() for piece in marker.split("·", 2))
    band = box(document, [1.2, TEXT_WIDTH - 1.2])
    left, right = band.rows[0].cells
    shade(left, "0F3A59")
    shade(right, BLUE_HEX)
    cell_margins(left, 120, 80, 120, 80)
    cell_margins(right, 160, 240, 160, 200)
    label = left.paragraphs[0]
    label.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = label.add_run("PARTE")
    run.bold = True
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor.from_string("BFD7EA")
    spaced(run, 30)
    digit = left.add_paragraph()
    digit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = digit.add_run(number)
    run.bold = True
    run.font.size = Pt(30)
    run.font.color.rgb = WHITE
    name = right.paragraphs[0]
    run = name.add_run(title)
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = WHITE
    about = right.add_paragraph()
    run = about.add_run(description)
    run.font.size = Pt(10.5)
    run.font.color.rgb = RGBColor.from_string("DCE9F3")
    centered_cell(left)
    centered_cell(right)
    for paragraph in left.paragraphs + right.paragraphs:
        paragraph.paragraph_format.keep_with_next = True
    spacer(document, 14, keep=True)


def add_chapter(document, text: str, page_break: bool) -> None:
    """Apertura de capítulo: «CAPÍTULO 3» en pequeño y el título grande con una raya azul."""
    match = re.match(r"(\d+)\s*·\s*(.+)", text)
    label = document.add_paragraph()
    label.paragraph_format.page_break_before = page_break
    label.paragraph_format.keep_with_next = True
    label.paragraph_format.space_after = Pt(0)
    run = label.add_run(f"CAPÍTULO {int(match.group(1))}" if match else "PARA TENER A MANO")
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor.from_string("4F7FA6")
    spaced(run, 40)
    heading = document.add_paragraph(style="Heading 1")
    add_inline(heading, match.group(2) if match else text)
    bottom_rule(heading)
    heading.paragraph_format.space_after = Pt(10)


def add_learn(document, marker: str) -> None:
    """«En este capítulo»: lo que se aprende, con marcas de verificación."""
    items = [item.strip() for item in marker.split("|") if item.strip()]
    table = box(document, [TEXT_WIDTH])
    cell = table.rows[0].cells[0]
    shade(cell, SKY)
    cell_borders(cell, BLUE_HEX, {"left": 36})
    cell_margins(cell, 120, 240, 120, 200)
    title = cell.paragraphs[0]
    run = title.add_run("EN ESTE CAPÍTULO")
    run.bold = True
    run.font.size = Pt(9)
    run.font.color.rgb = BLUE
    spaced(run, 30)
    for item in items:
        paragraph = cell.add_paragraph()
        symbol_run(paragraph, "✔  ", 10, BLUE)
        add_inline(paragraph, item)
    centered_cell(cell)
    for paragraph in cell.paragraphs[1:]:
        paragraph.paragraph_format.space_before = Pt(3)
    spacer(document, 12)


def add_index_entry(document, text: str, level: int) -> None:
    label = re.sub(r"\[([^]]+)\]\([^)]+\)", r"\1", text)
    match = re.match(r"([\d.A-Z]+)\s*·\s*(.+)", label)
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(1 if level else 3)
    paragraph.paragraph_format.left_indent = Inches(0.55 if level else 0.05)
    if match:
        number = paragraph.add_run(f"{match.group(1)}   ")
        number.bold = True
        number.font.color.rgb = BLUE
        number.font.size = Pt(9.5 if level else 11)
        name = paragraph.add_run(match.group(2))
        name.font.size = Pt(9.5 if level else 11)
        if level:
            name.font.color.rgb = RGBColor(95, 105, 115)
    else:
        add_inline(paragraph, label)


def picture_border(shape, color: str = BLUE_HEX, width_pt: float = 1.5) -> None:
    """Marco azul (el de los títulos) para distinguir la captura del texto del Word."""
    line = OxmlElement("a:ln")
    line.set("w", str(int(width_pt * 12700)))
    fill = OxmlElement("a:solidFill")
    rgb = OxmlElement("a:srgbClr")
    rgb.set("val", color)
    fill.append(rgb)
    line.append(fill)
    shape._inline.graphic.graphicData.pic.spPr.append(line)


def add_figure(document, relative: str, caption: str) -> None:
    path = SOURCE.parent / relative
    with Image.open(path) as image:
        width, height = image.size
    max_width = {"sql.png": 5.2, "insertar.png": 5.4}.get(path.name, 6.8)
    max_height = {"ruta-nueva.png": 2.7}.get(path.name, 3.3)      # pulgadas, para no dejar hojas casi vacías
    display_width = min(max_width, max_height * width / height)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.keep_with_next = True
    shape = paragraph.add_run().add_picture(str(path), width=Inches(display_width))
    shape._inline.docPr.set("descr", caption)
    picture_border(shape)


def add_caption(document, line: str) -> None:
    """«Figura 4.» en azul y negrita; el resto, en cursiva."""
    text = line.strip("*")
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(10)
    match = re.match(r"(Figura \d+\.)\s*(.*)", text)
    if match:
        run = paragraph.add_run(match.group(1) + " ")
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = BLUE
        text = match.group(2)
    run = paragraph.add_run(text)
    run.italic = True
    run.font.size = Pt(9)


def add_table(document, rows: list[str]) -> None:
    cells = [[part.strip() for part in re.split(r"(?<!\\)\|", row.strip().strip("|"))] for row in rows]
    cells = [row for row in cells if not all(re.fullmatch(r":?-{3,}:?", item) for item in row)]
    table = document.add_table(rows=0, cols=len(cells[0]))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for index, values in enumerate(cells):
        row = table.add_row()
        keep_row(row)
        for cell, value in zip(row.cells, values):
            cell_margins(cell, 70, 110, 70, 110)
            add_inline(cell.paragraphs[0], value.replace("\\|", "|"))
            centered_cell(cell)
            if index == 0:
                shade(cell, BLUE_HEX)
                for run in cell.paragraphs[0].runs:
                    run.bold = True
                    run.font.color.rgb = WHITE
            elif index % 2 == 0:
                shade(cell, "EFF5F8")
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    spacer(document, 10)


def add_code(document, code: list[str]) -> None:
    """Código o texto para copiar: caja gris con una franja azul a la izquierda."""
    table = box(document, [TEXT_WIDTH])
    cell = table.rows[0].cells[0]
    shade(cell, "F4F6F8")
    cell_borders(cell, BLUE_HEX, {"left": 24})
    cell_margins(cell, 120, 200, 120, 160)
    first = True
    for item in code:
        paragraph = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        run = paragraph.add_run(item or " ")
        run.font.name = "Consolas"
        run.font.size = Pt(8.5)
    centered_cell(cell)
    spacer(document, 10)


def add_step(document, number: str, text: str) -> None:
    """Paso numerado: el número grande y azul, el texto con sangría colgante."""
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(0.42)
    paragraph.paragraph_format.first_line_indent = Inches(-0.42)
    paragraph.paragraph_format.space_after = Pt(7)
    paragraph.paragraph_format.tab_stops.add_tab_stop(Inches(0.42))
    run = paragraph.add_run(number)
    run.bold = True
    run.font.size = Pt(15)
    run.font.color.rgb = BLUE
    paragraph.add_run("\t")
    add_inline(paragraph, text)


def add_paragraph(document, line: str) -> None:
    paragraph = document.add_paragraph()
    if line.startswith("**Siguiente paso.**"):
        symbol_run(paragraph, "➜ ", 12, BLUE)
        run = paragraph.add_run("Siguiente paso.")
        run.bold = True
        run.font.color.rgb = BLUE
        add_inline(paragraph, line.removeprefix("**Siguiente paso.**"))
        return
    add_inline(paragraph, line)


# ------------------------------------------------------------------ lectura del Markdown
MARK = re.compile(r"<!--\s*word:(?P<kind>[a-z]+)\s*(?P<value>.*?)\s*-->")


def build() -> None:
    document = Document()
    make_styles(document)
    lines = SOURCE.read_text(encoding="utf-8").splitlines()
    parts = [tuple(piece.strip() for piece in mark.group("value").split("·", 2))
             for line in lines if (mark := MARK.fullmatch(line.strip())) and mark.group("kind") == "parte"]
    index = 0
    in_index = False
    pending_page = False
    while index < len(lines):
        line = lines[index].strip()
        index += 1
        if not line:
            continue
        mark = MARK.fullmatch(line)
        if line == "<!-- /word:indice -->":
            in_index = False
            spacer(document, 8)
            continue
        if mark:
            kind, value = mark.group("kind"), mark.group("value")
            if kind == "indice":
                in_index = True
            elif kind == "pagina":
                pending_page = True
            elif kind == "iconos":
                add_icons(document)
            elif kind == "parte":
                paragraph = spacer(document, 2, keep=True)
                paragraph.paragraph_format.page_break_before = True
                pending_page = False
                add_part(document, value)
            elif kind == "capitulo":
                add_learn(document, value)
            continue
        if line.startswith("<!--"):
            continue
        if line.startswith("# "):
            tagline = ""
            while index < len(lines) and not lines[index].strip():
                index += 1
            if index < len(lines) and not lines[index].startswith(("<!--", "#")):
                tagline = lines[index].strip()
                index += 1
            add_cover(document, line[2:], tagline, parts)
            continue
        if line.startswith("## "):
            if in_index:
                heading = document.add_paragraph(style="Heading 1")
                heading.paragraph_format.page_break_before = pending_page
                pending_page = False
                add_inline(heading, line[3:])
                bottom_rule(heading)
                continue
            add_chapter(document, line[3:], pending_page)
            pending_page = False
            continue
        if line.startswith("### "):
            paragraph = document.add_paragraph(style="Heading 2")
            paragraph.paragraph_format.page_break_before = pending_page
            pending_page = False
            add_inline(paragraph, line[4:])
            continue
        if line.startswith("!["):
            caption = line[2:line.index("](")]
            add_figure(document, line.split("](", 1)[1][:-1], caption)
            continue
        if line.startswith("|"):
            rows = [line]
            while index < len(lines) and lines[index].startswith("|"):
                rows.append(lines[index])
                index += 1
            add_table(document, rows)
            continue
        if line.startswith("```mermaid"):
            while index < len(lines) and lines[index].strip() != "```":
                index += 1
            index += 1
            add_table(document, [
                "| Si partes de... | Prepara | Después |",
                "|---|---|---|",
                "| Oracle Reports | Capturas, Word y RDF o XML | Carga el Word, revisa el SQL y compila |",
                "| Una idea nueva | Objetivo, filtros, Word y consultas | Carga el Word, revisa el SQL y compila |",
            ])
            continue
        if line.startswith("```"):
            code = []
            while index < len(lines) and lines[index].strip() != "```":
                code.append(lines[index])
                index += 1
            index += 1
            add_code(document, code)
            continue
        if line.startswith("> "):
            add_callout(document, line)
            continue
        if re.match(r"^\d+\. ", line):
            number, rest = line.split(". ", 1)
            add_step(document, number, rest)
            continue
        if in_index and re.match(r"^\s*- ", lines[index - 1]):
            level = 1 if lines[index - 1].startswith("  ") else 0
            add_index_entry(document, line[2:], level)
            continue
        if line.startswith("- "):
            paragraph = document.add_paragraph(style="List Bullet")
            add_inline(paragraph, line[2:])
            continue
        if line.startswith("*Figura "):
            add_caption(document, line)
            continue
        add_paragraph(document, line)
    DESTINATION.parent.mkdir(parents=True, exist_ok=True)
    document.save(DESTINATION)
    print(DESTINATION)


if __name__ == "__main__":
    build()
