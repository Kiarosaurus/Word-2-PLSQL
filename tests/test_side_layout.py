"""Disposición lateral explícita y dependencias entre tablas vecinas."""
from __future__ import annotations

import json
import re

import pytest
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from corporate_report_compiler.compiler import compile_project, validate_project
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.layout_reader import read_layout_template
from corporate_report_compiler.studio import preview_project
from corporate_report_compiler.workspace import import_docx
from tests.test_layout import base_document, save, tool


def table(doc, name, lane, after=None, *, width=65, marker=None):
    tag = f"{{{{TABLE:{name}|{lane}}}}}"
    if after:
        tag += f"{{{{AFTER:{after}}}}}"
    # Las directivas pueden estar repartidas entre runs de Word.
    p = doc.add_paragraph()
    p.add_run(tag[:5])
    p.add_run(tag[5:])
    t = tool.new_table(doc, 2 if marker else 1, [width])
    tool.text_cell(t.rows[0].cells[0], name)
    if marker:
        tool.text_cell(t.rows[1].cells[0], marker)
    return t


def read(doc, tmp_path):
    diagnostics = Diagnostics(strict=True)
    path = save(doc, tmp_path / "side.docx")
    return read_layout_template(path, diagnostics), diagnostics


def example():
    doc = base_document()
    doc.add_paragraph("Antes")
    doc.add_paragraph("{{COLUMNS:70,70|5}}")
    table(doc, "A", 1, marker="{{COLUMN:QA.N}}")
    doc.add_paragraph()
    table(doc, "B", 2)
    table(doc, "C", 2, "A")
    doc.add_paragraph("{{COLUMNS_END}}")
    doc.add_paragraph("Después")
    return doc


def test_side_group_retains_data_tables_names_and_own_lane(tmp_path):
    template, diagnostics = read(example(), tmp_path)
    assert template is not None, diagnostics.to_dict()
    blocks = template.layout["body"]
    assert [b["k"] for b in blocks] == ["P", "D", "G", "G", "P"]
    assert template.data_tables == ["QA"]
    assert template.queries == {"QA": {"N"}}
    assert [b["side"]["id"] for b in blocks[1:4]] == ["A", "B", "C"]
    assert blocks[1]["side"]["start"] is True
    assert blocks[3]["side"]["end"] is True
    assert blocks[3]["side"]["after"] == "A"
    assert blocks[3]["side"]["lane"] == 2
    assert blocks[3]["side"]["x"] == 75
    assert "COLUMNS" not in json.dumps(blocks)


def test_three_columns_and_centering_are_relative_to_lane(tmp_path):
    doc = base_document()
    doc.add_paragraph("{{COLUMNS:40,40,40|5}}")
    for lane in (1, 2, 3):
        t = table(doc, f"T{lane}", lane, f"T{lane - 1}" if lane > 1 else None, width=30)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
    doc.add_paragraph("{{COLUMNS_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    blocks = template.layout["body"]
    assert [b["side"]["x"] for b in blocks] == [0, 45, 90]
    assert all(abs(b["x"] - 5) < .05 for b in blocks)


def test_separate_groups_can_reuse_ids_and_preserve_spaces_without_extra_blocks(tmp_path):
    doc = base_document()
    for _ in range(2):
        doc.add_paragraph("{{COLUMNS:70,70|5}}")
        table(doc, "A", 1)
        doc.add_paragraph()
        table(doc, "B", 2, "A")
        doc.add_paragraph("{{COLUMNS_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    assert len(template.layout["body"]) == 4
    assert template.layout["body"][0]["side"]["tail"] > 0
    assert [b["side"].get("start", False) for b in template.layout["body"]] == [True, False, True, False]


@pytest.mark.parametrize("opening", ["{{COLUMNS:70|5}}", "{{COLUMNS:70,70,70,70|5}}",
    "{{COLUMNS:0,70|5}}", "{{COLUMNS:100,100|5}}", "{{COLUMNS:70,70|-1}}",
    "{{COLUMNS:70,,70|5}}", "{{COLUMNS:1e9,70|5}}", "{{COLUMNS:70,70|NaN}}"])
def test_invalid_column_dimensions_rejected(tmp_path, opening):
    doc = base_document()
    doc.add_paragraph(opening)
    template, diagnostics = read(doc, tmp_path)
    assert template is None
    assert any(d.code == "LAYOUT-SIDE-001" for d in diagnostics.items)


@pytest.mark.parametrize("case", ["forward", "duplicate", "stale", "not_neighbor", "same_lane", "lane_missing",
    "unclosed", "empty", "nested", "no_group", "no_table", "unlabelled", "text", "wide", "cell", "header",
    "keep", "multiple_queries"])
def test_invalid_side_placement_and_dependencies_rejected(tmp_path, case):
    doc = base_document()
    if case == "keep":
        doc.add_paragraph("{{KEEP}}")
    doc.add_paragraph("{{COLUMNS:40,40,40|5}}")
    if case == "empty":
        pass
    elif case == "unlabelled":
        tool.new_table(doc, 1, [30])
    elif case == "no_table":
        doc.add_paragraph("{{TABLE:A|1}}")
    else:
        table(doc, "A", 1, width=30)
        if case == "forward":
            table(doc, "B", 2, "C", width=30)
        elif case == "duplicate":
            table(doc, "A", 2, width=30)
        elif case == "stale":
            table(doc, "A2", 1, width=30)
            table(doc, "B", 2, "A", width=30)
        elif case in {"not_neighbor", "same_lane"}:
            table(doc, "B", 3 if case == "not_neighbor" else 1, "A", width=30)
        elif case == "lane_missing":
            doc.add_paragraph("{{TABLE:B|4}}")
        elif case == "nested":
            doc.add_paragraph("{{COLUMNS:40,40|5}}")
        elif case == "text":
            doc.add_paragraph("Texto sin tabla")
        elif case == "wide":
            table(doc, "B", 2, width=50)
        elif case == "cell":
            table(doc, "B", 2, width=30).rows[0].cells[0].text = "{{AFTER:A}}"
        elif case == "header":
            doc.sections[0].header.paragraphs[0].text = "{{COLUMNS:40,40|5}}"
        elif case == "multiple_queries":
            t = table(doc, "B", 2, width=30, marker="{{COLUMN:Q1.N}}")
            t.add_row().cells[0].text = "{{COLUMN:Q2.N}}"
    if case != "unclosed":
        doc.add_paragraph("{{COLUMNS_END}}")
    if case == "no_group":
        doc.add_paragraph("{{TABLE:C|1}}")
    if case == "keep":
        doc.add_paragraph("{{KEEP_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is None, case
    assert any(d.code == "LAYOUT-SIDE-001" for d in diagnostics.items), diagnostics.to_dict()


def project_for(doc, tmp_path):
    save(doc, tmp_path / "side.docx")
    (tmp_path / "qa.sql").write_text("select 1 as N from dual", encoding="utf-8")
    path = tmp_path / "side.report.json"
    path.write_text(json.dumps({"schema": "corporate-layout-project/1.0",
        "report_id": "SIDE", "title": "Tablas laterales", "template": "side.docx", "package": "RPT_SIDE",
        "queries": {"QA": "qa.sql"}, "parameters": [], "constants": {}}), encoding="utf-8")
    return path


def test_compiled_artifacts_keep_side_instructions(tmp_path):
    project = project_for(example(), tmp_path)
    result = compile_project(project, tmp_path / "out", strict=False)
    assert result.valid, result.diagnostics.to_dict()
    body = result.definition["layout"]["body"]
    assert body[3]["side"]["after"] == "A"
    package = (tmp_path / "out" / "rpt_side.sql").read_text(encoding="utf-8")
    assert '"side"' in package and re.search(r'"after"\s*:\s*"A"', package)


def test_report_bottom_cannot_include_side_group(tmp_path):
    doc = example()
    doc.paragraphs[0].text = "{{REPORT_BOTTOM}}"
    result = validate_project(project_for(doc, tmp_path), strict=False)
    assert not result.valid
    assert any(d.code == "LAYOUT-SIDE-001" for d in result.diagnostics.items)


def test_single_static_side_table_is_detected_as_layout(tmp_path):
    doc = base_document()
    doc.add_paragraph("{{COLUMNS:70,70|5}}")
    table(doc, "A", 1)
    doc.add_paragraph("{{COLUMNS_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None and not diagnostics.has_errors, diagnostics.to_dict()
    assert any("side" in block for block in template.layout["body"])


def test_preview_includes_lateral_columns_and_dependencies(tmp_path):
    project = project_for(example(), tmp_path)
    output = tmp_path / "preview.html"
    viewed = preview_project(project, output)
    assert viewed["valid"], viewed
    page = output.read_text(encoding="utf-8")
    spans = [(float(left), float(top), re.sub(r"<[^>]+>", "", text)) for left, top, text in
             re.findall(r'<span class="t" style="left:([\d.]+)mm;top:([\d.]+)mm;[^"]*">(.*?)</span>(?=<|$)', page)]
    first = {text: (left, top) for left, top, text in reversed(spans)}
    # B empieza a la altura de A, 75 mm más a la derecha; C (AFTER:A) va debajo de la última fila de A.
    assert abs(first["B"][1] - first["A"][1]) < 0.01
    assert abs(first["B"][0] - first["A"][0] - 75) < 0.01
    assert abs(first["C"][0] - first["B"][0]) < 0.01
    lane_a = [top for left, top, text in spans if abs(left - first["A"][0]) < 0.01 and top >= first["A"][1]]
    assert first["C"][1] > max(lane_a)
    assert first["Después"][1] > first["C"][1]


def word_columns(section, count=2, *, widths=None, gaps=None):
    cols = section._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        section._sectPr.append(cols)
    cols.clear()
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(Mm(5).twips))
    if widths:
        cols.set(qn("w:equalWidth"), "0")
        for index, width in enumerate(widths):
            col = OxmlElement("w:col")
            col.set(qn("w:w"), str(Mm(width).twips))
            if gaps and index < len(gaps):
                col.set(qn("w:space"), str(Mm(gaps[index]).twips))
            cols.append(col)
    return cols


def native_table(doc, name, after=None, *, width=60, lane=None, marker=None):
    t = table(doc, name, lane or 1, after, width=width, marker=marker)
    if lane is None:
        doc.paragraphs[-1].text = "{{TABLE:" + name + "}}" + ("{{AFTER:" + after + "}}" if after else "")
    return t


def column_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.COLUMN)


@pytest.mark.parametrize("native", [False, True])
@pytest.mark.parametrize("count", [2, 3])
def test_blank_lines_keep_their_lane_and_word_spacing(tmp_path, native, count):
    doc = base_document()
    if native:
        word_columns(doc.sections[0], count, widths=[40] * count, gaps=[5] * (count - 1))
    else:
        doc.add_paragraph("{{COLUMNS:" + ",".join(["40"] * count) + "|5}}")
    table(doc, "A", 1, width=35)
    if native:
        column_break(doc)
    table(doc, "B", 2, width=35)
    for _ in range(2):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = Pt(12)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(3)
    table(doc, "C", 2, "A", width=35)
    # Espacio después de TABLE y antes de su tabla: pertenece a la tabla pendiente.
    tag = doc.tables[-1]._tbl.getprevious()
    p = OxmlElement("w:p")
    tag.addnext(p)
    if not native:
        doc.add_paragraph("{{COLUMNS_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    a, b, c = template.layout["body"]
    assert "before" not in a["side"] and "before" not in b["side"]
    assert c["side"]["before"] > 34 * 25.4 / 72  # dos líneas de 17 pt más otra línea vacía
    assert c["side"]["lane"] == 2 and c["side"]["after"] == "A"
    assert "tail" not in a["side"]


def native_example(*, width=65):
    doc = base_document()
    doc.add_paragraph("Antes")
    doc.add_section(WD_SECTION_START.CONTINUOUS)
    word_columns(doc.sections[-1], widths=[70, 70], gaps=[5])
    native_table(doc, "A", width=width, marker="{{COLUMN:QA.N}}")
    doc.add_paragraph()
    column_break(doc)
    native_table(doc, "B", width=width)
    native_table(doc, "C", "A", width=width)
    doc.add_section(WD_SECTION_START.CONTINUOUS)
    word_columns(doc.sections[-1], 1)
    doc.add_paragraph("Después")
    return doc


def test_word_columns_match_explicit_groups_without_changing_xml(tmp_path):
    doc = native_example()
    before = doc.element.xml
    template, diagnostics = read(doc, tmp_path)
    assert doc.element.xml == before
    assert template is not None, diagnostics.to_dict()
    explicit, _ = read(example(), tmp_path)
    assert [b["k"] for b in template.layout["body"]] == ["P", "D", "G", "G", "P"]
    for native, tagged in zip(template.layout["body"][1:4], explicit.layout["body"][1:4]):
        assert native["side"]["id"] == tagged["side"]["id"]
        assert native["side"]["lane"] == tagged["side"]["lane"]
        assert native["side"]["x"] == pytest.approx(tagged["side"]["x"], abs=.03)
        assert native["side"]["width"] == pytest.approx(tagged["side"]["width"], abs=.03)
        assert native["side"].get("after") == tagged["side"].get("after")
        assert native["side"].get("start") == tagged["side"].get("start")
        assert native["side"].get("end") == tagged["side"].get("end")


def test_word_three_unequal_columns_and_gaps(tmp_path):
    doc = base_document()
    word_columns(doc.sections[0], 3, widths=[30, 40, 50], gaps=[4, 8])
    for lane in range(1, 4):
        if lane > 1:
            column_break(doc)
        native_table(doc, f"T{lane}", f"T{lane - 1}" if lane > 1 else None, width=25, lane=lane)
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    sides = [b["side"] for b in template.layout["body"]]
    assert [s["width"] for s in sides] == pytest.approx([30, 40, 50], abs=.03)
    assert [s["x"] for s in sides] == pytest.approx([0, 34, 82], abs=.03)
    assert [s["lane"] for s in sides] == [1, 2, 3]


def test_word_equal_columns_default_gap_and_single_table_detection(tmp_path):
    doc = base_document()
    cols = word_columns(doc.sections[0])
    cols.attrib.pop(qn("w:space"))
    native_table(doc, "A", width=20)
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    page = template.layout["page"]
    expected = (page["w"] - page["ml"] - page["mr"] - 12.7) / 2
    assert template.layout["body"][0]["side"]["width"] == pytest.approx(expected, abs=.02)


@pytest.mark.parametrize("case", ["missing_table", "mismatched_lane", "extra_break", "break_in_table", "break_with_text",
    "page_break", "mixed_commands", "wide", "separator", "rtl", "bad_width", "missing_width", "four_columns",
    "negative_gap", "too_wide", "page_section", "different_margin", "different_header", "break_between_tag_and_table"])
def test_word_columns_reject_ambiguous_or_unsupported_designs(tmp_path, case):
    doc = base_document()
    cols = word_columns(doc.sections[0], widths=[70, 70], gaps=[5])
    t = native_table(doc, "A", width=65)
    if case == "missing_table":
        doc.paragraphs[-1].text = ""
    elif case == "mismatched_lane":
        native_table(doc, "B", lane=2)
    elif case == "break_between_tag_and_table":
        paragraph = doc.add_paragraph()
        paragraph.add_run().add_break(WD_BREAK.COLUMN)
        t._tbl.addprevious(paragraph._p)
    elif case == "extra_break":
        column_break(doc)
        column_break(doc)
    elif case == "break_in_table":
        t.rows[0].cells[0].paragraphs[0].add_run().add_break(WD_BREAK.COLUMN)
    elif case == "break_with_text":
        doc.add_paragraph("Texto").add_run().add_break(WD_BREAK.COLUMN)
    elif case == "page_break":
        doc.add_page_break()
    elif case == "mixed_commands":
        doc.add_paragraph("{{COLUMNS_END}}")
    elif case == "wide":
        native_table(doc, "B", width=90)
    elif case in {"separator", "rtl"}:
        cols.set(qn("w:sep" if case == "separator" else "w:rtl"), "1")
    elif case == "bad_width":
        cols[0].set(qn("w:w"), "not-a-number")
    elif case == "missing_width":
        cols.remove(cols[0])
    elif case == "four_columns":
        cols.set(qn("w:num"), "4")
    elif case == "negative_gap":
        cols[0].set(qn("w:space"), "-10")
    elif case == "too_wide":
        cols[0].set(qn("w:w"), str(Mm(200).twips))
    else:
        doc.add_section(WD_SECTION_START.NEW_PAGE if case == "page_section" else WD_SECTION_START.CONTINUOUS)
        word_columns(doc.sections[-1], 1)
        if case == "different_margin":
            doc.sections[-1].left_margin = Mm(5)
        elif case == "different_header":
            doc.sections[-1].header.is_linked_to_previous = False
            doc.sections[-1].header.paragraphs[0].text = "Distinto"
    template, diagnostics = read(doc, tmp_path)
    assert template is None, case
    assert any(d.code in {"LAYOUT-SIDE-001", "LAYOUT-SIDE-002", "DOCX-STRUCT-002"} for d in diagnostics.items), diagnostics.to_dict()


def test_native_columns_compile_and_preview_with_same_side_metadata(tmp_path):
    project = project_for(native_example(), tmp_path)
    result = compile_project(project, tmp_path / "out", strict=False)
    assert result.valid, result.diagnostics.to_dict()
    assert result.definition["layout"]["body"][3]["side"]["after"] == "A"
    assert preview_project(project, tmp_path / "native.html")["valid"]


def test_native_column_data_marker_review_retains_original_paragraph_index(tmp_path):
    doc = base_document()
    word_columns(doc.sections[0])
    t = native_table(doc, "A", marker="{{SUM:Q.N}}")
    # Force a data table with SUM incorrectly in its detail row.
    t.rows[1].cells[0].text = "{{COLUMN:Q.N}} {{SUM:Q.N}}"
    _, diagnostics = read(doc, tmp_path)
    issue = next(i for i in diagnostics.marker_issues if i["written"] == "{{SUM:Q.N}}")
    paragraphs = list(doc.element.iter(qn("w:p")))
    assert issue["part"] == "document"
    assert issue["paragraph"] == paragraphs.index(t.rows[1].cells[0].paragraphs[0]._p)


def test_native_word_import_keeps_sections_and_compiles_as_layout(tmp_path):
    source = save(native_example(), tmp_path / "native.docx")
    imported = import_docx(source, projects_root=tmp_path / "projects", page="42")
    assert imported.written, imported.diagnostics.to_dict()
    assert not imported.diagnostics.has_errors, imported.diagnostics.to_dict()
    assert len(Document(imported.paths.docx).sections) == 3
    compiled = compile_project(imported.paths.project, tmp_path / "compiled", strict=False)
    assert compiled.valid, compiled.diagnostics.to_dict()
    assert compiled.kind == "layout"
    assert compiled.definition["layout"]["body"][3]["side"]["after"] == "A"


def test_missing_final_section_properties_is_a_controlled_error(tmp_path):
    doc = native_example()
    doc.element.body.remove(doc.sections[-1]._sectPr)
    template, diagnostics = read(doc, tmp_path)
    assert template is None
    assert any(d.code == "DOCX-STRUCT-002" for d in diagnostics.items)
