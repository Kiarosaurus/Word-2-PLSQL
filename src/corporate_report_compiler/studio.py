"""Local report studio: safe project creation and inspectable sample preview.

The preview consumes the *validated compiler definition*. It deliberately labels
features that require the Oracle PL/SQL renderer instead of claiming PDF parity.
"""
from __future__ import annotations

import json
from pathlib import Path
import re
import tempfile
from typing import Any
from zipfile import ZipFile, ZIP_DEFLATED

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from .compiler import validate_project
from .workspace import import_docx


BIND = re.compile(r"(?<!:):([A-Za-z][A-Za-z0-9_$#]*)")


def _save_word(doc: Document, path: Path) -> None:
    """Remove python-docx's stock custom XML parts, forbidden by this compiler."""
    raw = path.with_suffix(".raw.docx")
    doc.save(raw)
    with ZipFile(raw) as source, ZipFile(path, "w", ZIP_DEFLATED) as target:
        for item in source.infolist():
            if item.filename.startswith("customXml/"):
                continue
            content = source.read(item.filename)
            if item.filename == "word/_rels/document.xml.rels":
                content = re.sub(rb'<Relationship\b[^>]*customXml[^>]*/>', b'', content)
            elif item.filename == "[Content_Types].xml":
                content = re.sub(rb'<Override\b[^>]*PartName="/customXml/[^>]*/>', b'', content)
            target.writestr(item, content)
    raw.unlink()


def _font(run: Any, size: float, *, bold: bool = False, italic: bool = False) -> None:
    run.font.name = "Arial"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:ascii"), "Arial")
    fonts.set(qn("w:hAnsi"), "Arial")


def _cell_fill(cell: Any, color: str = "FFFFFF") -> None:
    props = cell._tc.get_or_add_tcPr()
    shading = props.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        props.append(shading)
    shading.set(qn("w:fill"), color)


def _cell_borders(cell: Any, *, color: str = "808080", size: str = "4", visible: bool = True) -> None:
    props = cell._tc.get_or_add_tcPr()
    borders = props.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        props.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        node.set(qn("w:val"), "single" if visible else "nil")
        if visible:
            node.set(qn("w:sz"), size)
            node.set(qn("w:color"), color)


def _cell_margins(cell: Any, value: int = 40) -> None:
    props = cell._tc.get_or_add_tcPr()
    margins = props.find(qn("w:tcMar"))
    if margins is None:
        margins = OxmlElement("w:tcMar")
        props.append(margins)
    for side in ("top", "start", "bottom", "end"):
        node = margins.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def _cell_text(cell: Any, text: str, *, size: float = 7, bold: bool = False,
               italic: bool = False, align: Any = WD_ALIGN_PARAGRAPH.LEFT) -> None:
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    paragraph = cell.paragraphs[0]
    paragraph.alignment = align
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1
    _font(paragraph.add_run(text), size, bold=bold, italic=italic)


def _column_weight(name: str) -> float:
    if re.search(r"NOMBRE|DESCRIP|DETALLE|OBS|DIREC|MOTIVO", name):
        return 2.2
    if re.search(r"FECHA|MES|ANO|AÑO|NRO|NUM|COD|ID|TIPO|ESTADO", name):
        return 0.9
    return 1.2


def _word(name: str, queries: dict[str, list[str]], groups: dict[str, list[str]] | None = None,
          summaries: dict[str, list[str]] | None = None, *, landscape: bool | None = None) -> Document:
    """Crea el Word inicial con el lenguaje visual de los reportes operativos."""

    doc = Document()
    section = doc.sections[0]
    wide = any(len(columns) > 8 for columns in queries.values()) if landscape is None else landscape
    section.orientation = WD_ORIENT.LANDSCAPE if wide else WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = ((Mm(297), Mm(210)) if wide else (Mm(210), Mm(297)))
    section.left_margin = section.right_margin = Mm(15)
    section.top_margin = Mm(18 if wide else 25)
    section.bottom_margin = Mm(20 if wide else 30)
    section.header_distance = Mm(6)
    section.footer_distance = Mm(10)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(7)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    fonts = normal._element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:ascii"), "Arial")
    fonts.set(qn("w:hAnsi"), "Arial")

    display_title = name.replace("_", " ").strip().upper()
    usable_width = section.page_width - section.left_margin - section.right_margin
    header = section.header
    header_table = header.add_table(rows=1, cols=3, width=usable_width)
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_table.autofit = False
    for cell, ratio in zip(header_table.rows[0].cells, (0.22, 0.56, 0.22)):
        cell.width = int(usable_width * ratio)
        _cell_borders(cell, visible=False)
        _cell_margins(cell, 20)
    _cell_text(header_table.cell(0, 0), f"SISTEMA\nReportes\n{name}", size=6)
    center = header_table.cell(0, 1)
    center.text = ""
    center.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    center_paragraph = center.paragraphs[0]
    center_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    center_paragraph.paragraph_format.space_after = Pt(0)
    first = center_paragraph.add_run("Organización\nÁrea responsable\n")
    _font(first, 6)
    _font(center_paragraph.add_run(display_title), 9, bold=True)
    _cell_text(header_table.cell(0, 2), "Página : {{PAGE}} de {{PAGES}}\nFecha  : {{GENERATED_AT}}",
               size=6, align=WD_ALIGN_PARAGRAPH.RIGHT)
    header.paragraphs[0].paragraph_format.space_after = Pt(0)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.LEFT
    footer.paragraph_format.space_before = Pt(0)
    footer.paragraph_format.space_after = Pt(0)
    _font(footer.add_run("Generado por {{APP_USER}}"), 6)

    for query, columns in queries.items():
        if not columns:
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_after = Pt(2)
            _font(paragraph.add_run(f"{query}: consulta sin columnas identificables; complete el Word."),
                  7, bold=True)
            continue
        chosen = columns[:12]
        group_columns = (groups or {}).get(query, [])
        totals = list(dict.fromkeys(col for col in (summaries or {}).get(query, []) if col in chosen))
        table = doc.add_table(rows=3 + bool(group_columns) + bool(totals), cols=len(chosen))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        weights = [_column_weight(column) for column in chosen]
        widths = [int(usable_width * weight / sum(weights)) for weight in weights]
        for row in table.rows:
            for cell, width in zip(row.cells, widths):
                cell.width = width
        index = 0
        section_cell = table.rows[index].cells[0].merge(table.rows[index].cells[-1])
        _cell_text(section_cell, f"{query.replace('_', ' ')}  {{{{TABLE_HEADER:{query}}}}}",
                   size=7, bold=True)
        _cell_fill(section_cell, "D9D9D9")
        _cell_borders(section_cell, color="606060")
        index += 1
        if group_columns:
            group_cell = table.rows[index].cells[0].merge(table.rows[index].cells[-1])
            _cell_text(group_cell, "{{GROUP:%s.%s}}" % (query, group_columns[0]), size=6, bold=True)
            _cell_borders(group_cell, color="808080")
            index += 1
        for col, cell in zip(chosen, table.rows[index].cells):
            _cell_text(cell, col.replace("_", " "), size=6.5, bold=True, italic=True,
                       align=WD_ALIGN_PARAGRAPH.CENTER)
            _cell_fill(cell, "D9D9D9")
            _cell_borders(cell, color="606060")
            _cell_margins(cell, 35)
        repeat = OxmlElement("w:tblHeader")
        repeat.set(qn("w:val"), "true")
        table.rows[index]._tr.get_or_add_trPr().append(repeat)
        index += 1
        for col, cell in zip(chosen, table.rows[index].cells):
            align = (WD_ALIGN_PARAGRAPH.CENTER if re.search(r"FECHA|MES|ANO|AÑO|NRO|NUM|COD|ID", col)
                     else WD_ALIGN_PARAGRAPH.LEFT)
            _cell_text(cell, "{{COLUMN:%s.%s}}" % (query, col), size=6, align=align)
            _cell_borders(cell, color="B7B7B7", size="2")
            _cell_margins(cell, 30)
        if totals:
            total_row = table.rows[-1]
            for cell in total_row.cells:
                _cell_text(cell, "", size=6)
                _cell_borders(cell, color="606060")
                _cell_fill(cell, "E7E6E6")
                _cell_margins(cell, 30)
            _cell_text(total_row.cells[0], "Total", size=6.5, bold=True)
            for col in totals[:3]:
                position = chosen.index(col)
                marker = "{{SUM:%s.%s}}" % (query, col)
                _cell_text(total_row.cells[position], ("Total  " + marker) if position == 0 else marker,
                           size=6, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_after = Pt(2)
        _font(spacer.add_run(""), 3)
    return doc


def _sql_columns(sql: str) -> list[str]:
    """Conservative SELECT list extraction; ambiguous expressions get a visible warning."""
    match = re.search(r"\bselect\b(.*?)\bfrom\b", sql, re.I | re.S)
    if not match:
        return []
    source = match.group(1)
    parts, start, depth, quote = [], 0, 0, False
    for i, char in enumerate(source):
        if char == "'":
            quote = not quote
        elif not quote:
            depth += (char == "(") - (char == ")")
            if char == "," and depth == 0:
                parts.append(source[start:i]); start = i + 1
    parts.append(source[start:])
    columns = []
    for part in parts:
        alias = re.search(r"(?:\bas\s+|\s+)([A-Za-z][A-Za-z0-9_$#]*)\s*$", part, re.I)
        bare = re.fullmatch(r"\s*(?:[A-Za-z][\w$#]*\.)?([A-Za-z][\w$#]*)\s*", part)
        name = (alias or bare)
        if name and name.group(1).upper() not in columns:
            columns.append(name.group(1).upper())
    return columns


def create_from_queries(name: str, query_files: dict[str, Path], projects_dir: Path,
                        *, page: str = "1") -> dict[str, Any]:
    if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,29}", name):
        raise ValueError("Nombre de proyecto inválido.")
    target = Path(projects_dir).resolve() / name
    if target.exists():
        raise FileExistsError(f"El proyecto ya existe: {target}")
    sql = {q.upper(): Path(path).read_text(encoding="utf-8-sig") for q, path in query_files.items()}
    columns = {q: _sql_columns(code) for q, code in sql.items()}
    findings = [f"{q}: no se pudo extraer una lista de columnas; defina aliases explícitos." for q, cols in columns.items() if not cols]
    doc = _word(name, columns)
    with tempfile.TemporaryDirectory() as temporary:
        word = Path(temporary) / f"{name}.docx"
        _save_word(doc, word)
        result = import_docx(word, projects_root=projects_dir, page=page)
    if not result.written or not result.paths:
        return {"project": None, "diagnostics": result.diagnostics.to_dict()["diagnostics"], "findings": findings}
    project = result.paths.project
    raw = json.loads(project.read_text(encoding="utf-8"))
    for q, code in sql.items():
        path = result.paths.generated_dir / f"q_{q.lower()}.sql"
        path.write_text(code, encoding="utf-8")
        raw["queries"][q] = path.name
    binds = sorted({bind.upper() for code in sql.values() for bind in BIND.findall(code)})
    raw["parameters"] = [{"name": bind, "item": f"P{page}_{bind}"[:128], "type": "VARCHAR2", "required": False} for bind in binds]
    project.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return {"project": str(project), "word": str(result.paths.docx), "diagnostics": [], "findings": findings}


def preview_project(project: Path, output: Path, mode: str = "normal") -> dict[str, Any]:
    """Vista previa HTML desde el layout compilado (ver preview.py), con datos ficticios."""

    from .preview import element_count, render

    result = validate_project(project, strict=False)
    definition = result.definition
    if definition is None:
        return {"valid": False, "diagnostics": result.diagnostics.to_dict()["diagnostics"]}
    page = render(definition, mode, title=f"Vista previa {Path(project).stem}")
    diagnostics = result.diagnostics.to_dict()["diagnostics"]
    findings_path = Path(project).parent / "studio_findings.json"
    findings = json.loads(findings_path.read_text(encoding="utf-8")).get("findings", []) if findings_path.exists() else []
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(page, encoding="utf-8")
    return {"valid": result.valid, "preview": str(output), "elements": element_count(page), "diagnostics": diagnostics,
            "findings": findings}
