"""Local report studio: safe project creation and inspectable sample preview.

The preview consumes the *validated compiler definition*. It deliberately labels
features that require the Oracle PL/SQL renderer instead of claiming PDF parity.
"""
from __future__ import annotations

import html
import json
from pathlib import Path
import re
import tempfile
from typing import Any
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from .compiler import validate_project
from .diagnostics import Diagnostics
from .reports_model import load_reports_model, reports_xml
from .workspace import import_docx


TOKEN = re.compile(r"\{\{(FIELD|COLUMN|SUM|AVG|COUNT|GROUP|GROUP_END(?:_N[1-9][0-9]*|_NO_BREAK)?):([A-Z][A-Z0-9_$#]*(?:\.[A-Z][A-Z0-9_$#]*)?)(?:\|[^{}]+)?\}\}")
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


def _column_weight(name: str, datatype: str | None) -> float:
    if re.search(r"NOMBRE|DESCRIP|DETALLE|OBS|DIREC|MOTIVO", name):
        return 2.2
    if re.search(r"FECHA|MES|ANO|AÑO|NRO|NUM|COD|ID|TIPO|ESTADO", name):
        return 0.9
    return 1.05 if datatype == "N" else 1.2


def _word(name: str, queries: dict[str, list[str]], groups: dict[str, list[str]] | None = None,
          summaries: dict[str, list[str]] | None = None, *, title: str | None = None,
          landscape: bool | None = None, datatypes: dict[str, dict[str, str]] | None = None) -> Document:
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

    display_title = (title or name.replace("_", " ")).strip().upper()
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
        types = (datatypes or {}).get(query, {})
        weights = [_column_weight(column, types.get(column)) for column in chosen]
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
            align = (WD_ALIGN_PARAGRAPH.RIGHT if types.get(col) == "N" else
                     WD_ALIGN_PARAGRAPH.CENTER if re.search(r"FECHA|MES|ANO|AÑO|NRO|NUM|COD|ID", col)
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


def _reports_landscape(root: ET.Element) -> bool | None:
    section = next((item for item in root.findall(".//section")
                    if (item.get("name") or "").lower() == "main"), None)
    try:
        if section is None:
            return None
        width = section.get("width")
        if width is None and section.find("body") is not None:
            width = section.find("body").get("width")
        return float(width) > 8.5 if width is not None else None
    except (TypeError, ValueError):
        return None


def create_from_rdf(source: Path, projects_dir: Path, *, page: str = "1") -> dict[str, Any]:
    source, projects_dir = Path(source).resolve(), Path(projects_dir).resolve()
    if source.suffix.lower() not in {".rdf", ".xml"} or not source.is_file():
        raise ValueError("Seleccione un archivo .rdf existente (o .xml para pruebas de regresión).")
    stem = source.stem.removesuffix(".reports")
    target = projects_dir / stem
    if target.exists():
        raise FileExistsError(f"El proyecto ya existe: {target}")
    diagnostics = Diagnostics(strict=True)
    xml = reports_xml(source, diagnostics)
    model = load_reports_model(xml, diagnostics) if xml else None
    if model is None:
        return {"project": None, "diagnostics": diagnostics.to_dict()["diagnostics"]}
    groups: dict[str, list[str]] = {}
    totals: dict[str, list[str]] = {}
    for col in model.columns.values():
        if col.kind == "summary" and col.source and col.source in model.columns:
            totals.setdefault(model.columns[col.source].query, []).append(col.source)
    for link in model.links:
        parent = model.columns.get((link.get("parentColumn") or "").upper())
        if parent:
            groups.setdefault(parent.query, []).append(parent.name)
    unsupported = [f"{q}.{c}: identificador fuera del alfabeto de marcadores Word; agréguelo con alias ASCII en SQL."
                   for q, info in model.queries.items() for c in info["columns"]
                   if c and not re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,29}", c)]
    for q, info in model.queries.items():
        usable = [c for c in info["columns"] if c and re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,29}", c)]
        unsupported += [f"{q}.{c}: columna fuera de las primeras 12 del Word inicial; agréguela en la tabla de detalle."
                        for c in usable[12:]]
    root = ET.parse(xml).getroot()
    for tag in ("repeatingFrame", "frame", "formatTrigger", "anchor", "pageBreak", "pageProtect"):
        elements = list(root.iter(tag))
        if elements:
            names = [e.get("name") for e in elements if e.get("name")]
            unsupported.append(f"{tag}: {len(elements)} elemento(s) en RDF; no se trasladan al Word inicial. "
                               + ("Identificadores: " + ", ".join(names[:15]) + "." if names else ""))
    datatypes = {query: {name: column.datatype for name, column in model.columns.items()
                         if column.query == query}
                 for query in model.queries}
    doc = _word(stem, {q: [c for c in info["columns"] if c and
                                re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,29}", c)]
                             for q, info in model.queries.items()}, groups, totals,
                title=model.title, landscape=_reports_landscape(root), datatypes=datatypes)
    with tempfile.TemporaryDirectory() as temporary:
        word = Path(temporary) / f"{stem}.docx"
        _save_word(doc, word)
        result = import_docx(word, projects_root=projects_dir, page=page, reports=source)
    notes = unsupported + list(result.notes) + list(result.skipped)
    # The data model omits much of the Reports paper layout. Preserve this as a
    # first-class conversion finding beside the project, never a silent loss.
    notes.append("El Word inicial reconstruye consultas, filas y grupos inferidos; geometría de marcos, anclajes, "
                 "condiciones de formato y saltos del layout RDF requieren revisión manual.")
    if result.paths and result.written:
        structure = {"queries": {q: {"columns": info["columns"], "sql": info["sql"]}
                                 for q, info in model.queries.items()},
                     "groups": model.groups, "links": model.links,
                     "columns": {name: {"query": col.query, "group": col.group, "kind": col.kind,
                                        "source": col.source, "function": col.function, "reset": col.reset,
                                        "formula_code": col.formula_code}
                                 for name, col in model.columns.items()}}
        (result.paths.generated_dir / "studio_model.json").write_text(
            json.dumps(structure, ensure_ascii=False, indent=2), encoding="utf-8")
        (result.paths.generated_dir / "studio_findings.json").write_text(
            json.dumps({"source": str(source), "findings": notes}, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"project": str(result.paths.project) if result.written and result.paths else None,
            "word": str(result.paths.docx) if result.written and result.paths else None,
            "diagnostics": result.diagnostics.to_dict()["diagnostics"], "findings": notes}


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


def _tokens(value: str, query: str | None, queries: dict[str, Any], sample: dict[str, dict[str, Any]],
            inspector: dict[str, Any], reports: dict[str, Any]) -> str:
    output, previous = [], 0
    for match in TOKEN.finditer(value):
        output.append(html.escape(value[previous:match.start()]))
        kind, name = match.groups()
        owner, _, column = name.partition(".")
        if not column:
            owner, column = query or "", owner
        data = queries.get(owner, {})
        column_model = reports.get("model", {})
        formula = column_model.get("formulas", {}).get(column)
        summary = column_model.get("summaries", {}).get(column)
        key = f"{kind}:{owner}.{column}"
        inspector[key] = {"tipo": kind, "consulta": owner, "columna": column,
                          "sql": data.get("sql", ""), "parámetros": data.get("binds", []),
                          "fórmula": formula, "total": summary,
                          "ámbito": "grupo" if kind.startswith("GROUP") else ("consulta" if kind in {"SUM", "AVG", "COUNT"} else "fila de detalle"),
                          "repetición": "una vez por cambio de grupo" if kind.startswith("GROUP") else
                          ("una vez al cerrar la tabla" if kind in {"SUM", "AVG", "COUNT"} else "una vez por fila de la consulta"),
                          "sin_filas": "no se imprime la fila de detalle", "salto_de_página": "la cabecera de tabla puede repetirse; verifique en Oracle"}
        actual = sample.get(owner, {}).get(column)
        if kind in {"SUM", "AVG", "COUNT"}:
            actual = {"SUM": "Σ 42.00", "AVG": "x̄ 14.00", "COUNT": "# 3"}[kind] if summary or column else "—"
        output.append(f'<span class="token inspectable" tabindex="0" data-key="{html.escape(key)}">{html.escape(str(actual if actual is not None else "∅"))}</span>')
        previous = match.end()
    output.append(html.escape(value[previous:]))
    return "".join(output)


def _paragraph(node: dict[str, Any], query: str | None, queries: dict[str, Any],
               sample: dict[str, dict[str, Any]], inspector: dict[str, Any], reports: dict[str, Any]) -> str:
    lines = node.get("ln", []) + ([node["im"]] if node.get("im") else [])   # flotantes: al final del párrafo

    def fragment_text(fragment: dict[str, Any]) -> str:
        # Imagen de Static Application Files: la vista previa muestra su nombre.
        return f"[imagen static:{fragment['img']}]" if "img" in fragment else fragment.get("t", "")

    return "<p>" + "<br>".join(_tokens("".join(fragment_text(fragment) for fragment in line), query, queries, sample, inspector, reports)
                                for line in lines) + "</p>"


def _blocks(nodes: list[dict[str, Any]], queries: dict[str, Any], sample: dict[str, dict[str, Any]],
            inspector: dict[str, Any], reports: dict[str, Any]) -> str:
    out = []
    for node in nodes:
        kind = node.get("k")
        if kind == "P":
            out.append(_paragraph(node, None, queries, sample, inspector, reports))
        elif kind in {"D", "G"}:
            side = node.get("side")
            if side and side.get("start"):
                out.append('<div class="side-group">')
            query = node.get("q")
            table_key = f"TABLE:{query or 'LAYOUT'}:{len(inspector)}"
            info = queries.get(query or "", {})
            inspector[table_key] = {"tipo": "tabla de datos" if kind == "D" else "tabla de maquetación",
                                    "consulta": query, "sql": info.get("sql", ""), "parámetros": info.get("binds", []),
                                    "repetición": "una fila por registro" if kind == "D" else "una vez por bloque",
                                    "ámbito": "consulta" if kind == "D" else "reporte",
                                    "sin_filas": "no imprime detalle" if kind == "D" else "se mantiene",
                                    "salto_de_página": "el motor Oracle decide el corte y repite cabeceras configuradas",
                                    "filtros_registro_RDF": node.get("rf", []),
                                    "filtros_grupo_RDF": node.get("gt", []),
                                    "disposición_lateral": side,
                                    "previsualización": "Los filtros basados en fórmulas PL/SQL se aplican al PDF en Oracle; los datos ficticios no los evalúan."}
            placement = ""
            if side:
                placement = (f' data-side-id="{html.escape(side["id"])}" data-side-lane="{side["lane"]}"'
                             f' data-side-after="{html.escape(side.get("after", ""))}"'
                             f' style="position:absolute;left:{side["x"]}mm;width:{side["width"]}mm;'
                             f'padding-top:{side.get("before", 0)}mm;padding-bottom:{side.get("tail", 0)}mm;box-sizing:border-box"')
            out.append(f'<section class="table inspectable" data-key="{html.escape(table_key)}" data-query="{html.escape(query or "")}"{placement}>')
            out.append(f'<h3>{html.escape(query or "Tabla")}</h3><table>')
            rows = [(row, 0) for row in node.get("hd", [])]
            if node.get("bd"):
                rows += [(node["bd"], i) for i in range(1, 7)]
            rows += [(row, 0) for row in node.get("ft", [])]
            if not rows:
                rows = [(row, 0) for row in node.get("rs", node.get("rows", []))]
            for row, number in rows:
                if number and query:
                    names = list(sample.get(query, {}))
                    sample[query] = {name: (None if number == 4 and i % 3 == 0 else
                                            (round(12.5 * number * (i + 1), 2) if re.search(r"SALDO|MONTO|TOTAL|IMPORTE|IMP_|DOL_", name)
                                             else f"{name} {1 if number < 4 else 2}-{number}"))
                                     for i, name in enumerate(names)}
                out.append("<tr>")
                for cell in row.get("cs", []):
                    css = ["border:none"]
                    for side_name, border in cell.get("b", {}).items():
                        direction = {"t": "top", "b": "bottom", "l": "left", "r": "right"}.get(side_name)
                        if direction and isinstance(border, list) and len(border) in {2, 3}:
                            style = border[2] if len(border) == 3 else "single"
                            css_style = {"single": "solid", "thick": "solid", "dotted": "dotted", "dashed": "dashed",
                                         "dashSmallGap": "dashed", "dotDash": "dashed", "dotDotDash": "dashed",
                                         "double": "double", "triple": "double"}.get(style, "solid")
                            color = str(border[1])
                            if re.fullmatch(r"[0-9A-Fa-f]{6}", color):
                                css.append(f"border-{direction}:{float(border[0]):g}pt {css_style} #{color}")
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", str(cell.get("fl", ""))):
                        css.append(f"background-color:#{cell['fl']}")
                    attrs = f' style="{html.escape(";".join(css))}"'
                    if cell.get("sp", 1) > 1:
                        attrs += f' colspan="{int(cell["sp"])}"'
                    if cell.get("rs", 1) > 1:
                        attrs += f' rowspan="{int(cell["rs"])}"'
                    out.append("<td" + attrs + ">" + "".join(_paragraph(p, query, queries, sample, inspector, reports) for p in cell.get("ps", [])) + "</td>")
                out.append("</tr>")
            out.append("</table></section>")
            if side and side.get("end"):
                out.append('</div>')
    return "".join(out)


def preview_project(project: Path, output: Path) -> dict[str, Any]:
    result = validate_project(project, strict=False)
    definition = result.definition
    if definition is None:
        return {"valid": False, "diagnostics": result.diagnostics.to_dict()["diagnostics"]}
    queries = definition.get("queries", {})
    reports = definition.get("reports", {})
    sample: dict[str, dict[str, Any]] = {}
    for query, info in queries.items():
        names = info.get("columns") or _sql_columns(info.get("sql", ""))
        sample[query] = {name: (None if i % 5 == 4 else (12.5 * (i + 1) if re.search(r"SALDO|MONTO|TOTAL|IMPORTE", name) else f"{name} 1"))
                         for i, name in enumerate(names)}
    inspector: dict[str, Any] = {}
    layout = definition.get("layout", {})
    body = _blocks(layout.get("body", []), queries, sample, inspector, reports)
    header = _blocks(layout.get("header", []), queries, sample, inspector, reports)
    footer = _blocks(layout.get("footer", []), queries, sample, inspector, reports)
    if "query" in definition:
        info = definition["query"]
        columns = definition.get("columns", [])
        labels = "".join("<th>" + html.escape(col.get("heading", col["name"])) + "</th>" for col in columns)
        rows = []
        for number in range(1, 7):
            cells = []
            for index, col in enumerate(columns):
                name = col["name"]
                key = f"COLUMN:MAIN.{name}"
                inspector[key] = {"tipo": "COLUMN", "consulta": "MAIN", "columna": name,
                                  "sql": info["sql"], "parámetros": info.get("bindings", []),
                                  "ámbito": "fila de detalle", "repetición": "una vez por fila SQL",
                                  "sin_filas": "tabla sin filas", "salto_de_página": "APEX_DATA_EXPORT decide el salto"}
                value = "∅" if number == 4 and index % 3 == 0 else f"{name} {number}"
                cells.append(f'<td><span class="token inspectable" data-key="{html.escape(key)}">{html.escape(value)}</span></td>')
            rows.append("<tr>" + "".join(cells) + "</tr>")
        header = "<h1>" + html.escape(definition["report"].get("title_value", "Reporte")) + "</h1>"
        body = "<table><tr>" + labels + "</tr>" + "".join(rows) + "</table>"
        footer = html.escape(definition["report"].get("footer_template", ""))
    diagnostics = result.diagnostics.to_dict()["diagnostics"]
    findings_path = Path(project).parent / "studio_findings.json"
    findings = json.loads(findings_path.read_text(encoding="utf-8")).get("findings", []) if findings_path.exists() else []
    structure_path = Path(project).parent / "studio_model.json"
    if structure_path.exists():
        structure = json.loads(structure_path.read_text(encoding="utf-8"))
        for key, item in inspector.items():
            column = structure.get("columns", {}).get(item.get("columna"), {})
            item["grupo"] = column.get("group")
            item["fórmula_original"] = column.get("formula_code")
            item["reinicio_total"] = column.get("reset")
            item["relaciones"] = [link for link in structure.get("links", [])
                                 if link.get("childQuery", "").upper() == item.get("consulta")]
    payload = {"inspector": inspector, "diagnostics": diagnostics, "findings": findings}
    script = "const model=" + json.dumps(payload, ensure_ascii=False).replace("</", "<\\/") + ";" + """
document.querySelectorAll('.inspectable').forEach(el=>el.addEventListener('click',event=>{
 event.stopPropagation();
 const item=model.inspector[el.dataset.key]; document.querySelector('#inspector').textContent=JSON.stringify(item,null,2);
 document.querySelectorAll('.active').forEach(x=>x.classList.remove('active'));el.classList.add('active');
}));
document.querySelector('#diagnostics').textContent=JSON.stringify({diagnósticos:model.diagnostics,hallazgos:model.findings},null,2);
function placeSideGroups(){
 document.querySelectorAll('.side-group').forEach(group=>{
  const lanes={},ends={};let bottom=0;
  Array.from(group.children).forEach(table=>{
   const top=Math.max(lanes[table.dataset.sideLane]||0,ends[table.dataset.sideAfter]||0);
   table.style.top=top+'px';
   const end=top+table.getBoundingClientRect().height;
   lanes[table.dataset.sideLane]=end;ends[table.dataset.sideId]=end;bottom=Math.max(bottom,end);
  });group.style.height=bottom+'px';
 });
}
placeSideGroups();window.addEventListener('resize',placeSideGroups);
"""
    page = f"""<!doctype html><html lang="es"><meta charset="utf-8"><title>Vista previa {html.escape(Path(project).stem)}</title>
<style>body{{font:14px Arial;margin:0;background:#e7eaf0;display:grid;grid-template-columns:minmax(0,1fr) 390px;height:100vh}}
main{{overflow:auto;padding:24px}}aside{{overflow:auto;background:#fff;padding:18px;border-left:1px solid #bbc}}
.paper{{background:white;max-width:850px;min-height:1100px;margin:auto;padding:55px;box-shadow:0 2px 12px #aaa;box-sizing:border-box}}
table{{border-collapse:collapse;width:100%;font-size:10px}}td{{border:1px solid #bbb;padding:3px;vertical-align:top}}td p{{margin:0}}
.table{{overflow-x:auto}}.side-group{{position:relative}}.token{{background:#d9edff;cursor:pointer;border-bottom:1px solid #3985bb}}.active{{background:#ffda78}}
pre{{white-space:pre-wrap;overflow-wrap:anywhere;font-size:12px}}.note{{background:#fff4d5;padding:10px;margin-bottom:16px}}</style>
<main><div class="note">Datos ficticios deterministas. Vista estructural del layout compilado; el ajuste de líneas, fórmulas PL/SQL, patrones compuestos de bordes y saltos reales requieren RPT_LAYOUT en Oracle/APEX.</div>
<div class="paper">{header}{body}{footer}</div></main><aside><h2>Inspector</h2><p>Seleccione un dato azul.</p><pre id="inspector"></pre><h2>Diagnósticos</h2><pre id="diagnostics"></pre></aside>
<script>{script}</script></html>"""
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(page, encoding="utf-8")
    return {"valid": result.valid, "preview": str(output), "elements": len(inspector), "diagnostics": diagnostics, "findings": findings}
