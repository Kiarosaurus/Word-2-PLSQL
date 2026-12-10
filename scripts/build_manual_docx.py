"""Construye el manual ilustrado de Word desde su Markdown vigente."""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "docs" / "Manual_de_uso.md"
DESTINATION = ROOT / "docs" / "Manual_de_uso.docx"
INK = RGBColor(35, 44, 54)
BLUE = RGBColor(22, 77, 117)


def shade(cell, color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    fill = OxmlElement("w:shd")
    fill.set(qn("w:fill"), color)
    tc_pr.append(fill)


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
    for name in ("Normal", "Title", "Heading 1", "Heading 2", "Heading 3"):
        style = document.styles[name]
        style.font.name = "Aptos"
        style.font.color.rgb = INK
    normal = document.styles["Normal"]
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.12
    title = document.styles["Title"]
    title.font.size = Pt(26)
    title.font.bold = True
    title.font.color.rgb = BLUE
    title.paragraph_format.space_after = Pt(10)
    for name, size in (("Heading 1", 17), ("Heading 2", 12), ("Heading 3", 11)):
        style = document.styles[name]
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLUE
        style.paragraph_format.space_before = Pt(13)
        style.paragraph_format.space_after = Pt(5)
        style.paragraph_format.keep_with_next = True
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.add_run("Manual de uso  •  ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)


def add_figure(document, relative: str) -> None:
    path = SOURCE.parent / relative
    with Image.open(path) as image:
        width, height = image.size
    max_width = {"sql.png": 5.2, "insertar.png": 5.4}.get(path.name, 6.8)
    display_width = min(max_width, 3.55 * width / height)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.add_run().add_picture(str(path), width=Inches(display_width))


def add_table(document, rows: list[str]) -> None:
    cells = [[part.strip() for part in row.strip().strip("|").split("|")] for row in rows]
    cells = [row for row in cells if not all(re.fullmatch(r":?-{3,}:?", item) for item in row)]
    table = document.add_table(rows=0, cols=len(cells[0]))
    table.style = "Table Grid"
    for index, values in enumerate(cells):
        row = table.add_row()
        for cell, value in zip(row.cells, values):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            add_inline(paragraph, value)
            if index == 0:
                shade(cell, "164D75")
                for run in paragraph.runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
            elif index % 2 == 0:
                shade(cell, "EFF5F8")
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def add_callout(document, line: str) -> None:
    text = line.removeprefix("> ")
    label, _, detail = text.partition(" ·** ")
    label = label.removeprefix("**")
    table = document.add_table(rows=1, cols=2)
    table.autofit = False
    table.columns[0].width = Inches(1.32)
    table.columns[1].width = Inches(5.58)
    left, right = table.rows[0].cells
    shade(left, "F5DEAA")
    shade(right, "FFF8EA")
    left.paragraphs[0].add_run(label).bold = True
    add_inline(right.paragraphs[0], detail)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def build() -> None:
    document = Document()
    make_styles(document)
    lines = SOURCE.read_text(encoding="utf-8").splitlines()
    index = 0
    in_index = False
    pending_page = False
    while index < len(lines):
        line = lines[index].strip()
        index += 1
        if not line:
            continue
        if line == "<!-- word:indice -->":
            in_index = True
            continue
        if line == "<!-- /word:indice -->":
            in_index = False
            continue
        if line == "<!-- word:pagina -->":
            pending_page = True
            continue
        if line.startswith("# "):
            add_inline(document.add_paragraph(style="Title"), line[2:])
            continue
        if line.startswith("## "):
            paragraph = document.add_paragraph(style="Heading 1")
            paragraph.paragraph_format.page_break_before = pending_page
            pending_page = False
            add_inline(paragraph, line[3:])
            continue
        if line.startswith("### "):
            paragraph = document.add_paragraph(style="Heading 2")
            paragraph.paragraph_format.page_break_before = pending_page
            pending_page = False
            add_inline(paragraph, line[4:])
            continue
        if line.startswith("!["):
            add_figure(document, line.split("](", 1)[1][:-1])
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
                "| Si parte de... | Prepare | Después |",
                "|---|---|---|",
                "| Oracle Reports | Capturas, Word y RDF o XML | Cargue el Word, revise SQL y compile |",
                "| Una idea nueva | Objetivo, filtros, Word y consultas | Cargue el Word, revise SQL y compile |",
            ])
            continue
        if line.startswith("```"):
            code = []
            while index < len(lines) and lines[index].strip() != "```":
                code.append(lines[index])
                index += 1
            index += 1
            for item in code:
                paragraph = document.add_paragraph()
                paragraph.paragraph_format.space_after = Pt(0)
                run = paragraph.add_run(item or " ")
                run.font.name = "Consolas"
                run.font.size = Pt(8)
            continue
        if line.startswith("> "):
            add_callout(document, line)
            continue
        if re.match(r"^\d+\. ", line):
            number, rest = line.split(". ", 1)
            paragraph = document.add_paragraph()
            paragraph.paragraph_format.left_indent = Inches(0.3)
            paragraph.paragraph_format.first_line_indent = Inches(-0.25)
            paragraph.add_run(number + ". ").bold = True
            add_inline(paragraph, rest)
            continue
        if line.startswith("- "):
            paragraph = document.add_paragraph(style="List Bullet")
            if in_index:
                paragraph.paragraph_format.space_after = Pt(1)
            add_inline(paragraph, line[2:])
            continue
        if line.startswith("*Figura "):
            paragraph = document.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_after = Pt(8)
            add_inline(paragraph, line)
            continue
        add_inline(document.add_paragraph(), line)
    DESTINATION.parent.mkdir(parents=True, exist_ok=True)
    document.save(DESTINATION)
    print(DESTINATION)


if __name__ == "__main__":
    build()
