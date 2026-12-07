"""Bordes de Word: estilo por lado, herencia, compilación y vista previa."""
from __future__ import annotations

import re

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from corporate_report_compiler.compiler import compile_project
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.docx_reader import read_template
from corporate_report_compiler.studio import preview_project
from tests.support import build_valid_docx
from tests.test_layout import base_document, data_table, save, tool
from tests.test_side_layout import project_for, read


STYLES = ["single", "thick", "dotted", "dashed", "dashSmallGap", "dotDash", "dotDotDash", "double", "triple"]


def border(parent, side, style, *, size=12, color="123ABC"):
    node = OxmlElement("w:" + side)
    node.set(qn("w:val"), style)
    node.set(qn("w:sz"), str(size))
    node.set(qn("w:color"), color)
    parent.append(node)
    return node


def cell_borders(cell):
    props = cell._tc.get_or_add_tcPr()
    current = props.find(qn("w:tcBorders"))
    if current is not None:
        props.remove(current)
    node = OxmlElement("w:tcBorders")
    props.append(node)
    return node


@pytest.mark.parametrize("style", STYLES)
def test_each_word_border_style_is_retained_on_every_side(tmp_path, style):
    doc = base_document()
    t = tool.new_table(doc, 1, [30])
    borders = cell_borders(t.cell(0, 0))
    for side in ("top", "bottom", "left", "right"):
        border(borders, side, style)
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    expected = [1.5, "123ABC"] + ([style] if style not in {"single", "thick"} else [])
    assert template.layout["body"][0]["rs"][0]["cs"][0]["b"] == dict.fromkeys("tblr", expected)


def test_table_internal_borders_and_cell_overrides(tmp_path):
    doc = base_document()
    t = tool.new_table(doc, 2, [30, 30])
    borders = t._tbl.tblPr.find(qn("w:tblBorders"))
    borders.clear()
    border(borders, "top", "double")
    border(borders, "bottom", "triple")
    border(borders, "insideH", "dotted")
    border(borders, "insideV", "dashSmallGap")
    override = cell_borders(t.cell(0, 0))
    border(override, "right", "nil")
    border(override, "bottom", "dotDash", color="ff0000")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    rows = template.layout["body"][0]["rs"]
    assert rows[0]["cs"][0]["b"] == {"t": [1.5, "123ABC", "double"], "b": [1.5, "FF0000", "dotDash"]}
    assert rows[1]["cs"][0]["b"]["t"][2] == "dotted"
    assert rows[1]["cs"][0]["b"]["r"][2] == "dashSmallGap"
    assert rows[1]["cs"][1]["b"]["b"][2] == "triple"


def test_base_table_style_borders_are_inherited(tmp_path):
    doc = base_document()
    style = doc.styles.add_style("BorderTest", WD_STYLE_TYPE.TABLE)
    props = OxmlElement("w:tblPr")
    borders = OxmlElement("w:tblBorders")
    border(borders, "bottom", "dotDotDash")
    props.append(borders)
    style.element.append(props)
    t = tool.new_table(doc, 1, [30])
    t._tbl.tblPr.remove(t._tbl.tblPr.find(qn("w:tblBorders")))
    t.style = style
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    assert template.layout["body"][0]["rs"][0]["cs"][0]["b"]["b"] == [1.5, "123ABC", "dotDotDash"]


@pytest.mark.parametrize("style", ["none", "nil"])
def test_absent_borders_remain_absent(tmp_path, style):
    doc = base_document()
    t = tool.new_table(doc, 1, [30])
    border(cell_borders(t.cell(0, 0)), "bottom", style)
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    assert template.layout["body"][0]["rs"][0]["cs"][0]["b"] == {}


def test_unsupported_style_warns_once_per_source_border_and_falls_back(tmp_path):
    doc = base_document()
    t = tool.new_table(doc, 12, [30, 30])
    borders = t._tbl.tblPr.find(qn("w:tblBorders"))
    borders.clear()
    border(borders, "insideH", "wave")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    assert sum(d.code == "LAYOUT-BORDER-001" for d in diagnostics.items) == 1
    assert template.layout["body"][0]["rs"][1]["cs"][0]["b"]["t"] == [1.5, "123ABC"]


def test_invalid_border_color_is_safe_black(tmp_path):
    doc = base_document()
    t = tool.new_table(doc, 1, [30])
    border(cell_borders(t.cell(0, 0)), "bottom", "dotted", color="bad;color")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    assert any(d.code == "LAYOUT-BORDER-002" for d in diagnostics.items)
    assert template.layout["body"][0]["rs"][0]["cs"][0]["b"]["b"] == [1.5, "000000", "dotted"]


def test_style_survives_compilation_and_preview(tmp_path):
    doc = base_document()
    data_table(doc, ["{{COLUMN:QA.N}}"])
    t = doc.tables[0]
    for row in t.rows:
        node = cell_borders(row.cells[0])
        border(node, "bottom", "dotted")
        border(node, "left", "double")
    project = project_for(doc, tmp_path)
    result = compile_project(project, tmp_path / "out", strict=False)
    assert result.valid, result.diagnostics.to_dict()
    assert result.definition["layout"]["body"][0]["bd"]["cs"][0]["b"]["b"][2] == "dotted"
    sql = (tmp_path / "out" / "rpt_side.sql").read_text(encoding="utf-8")
    assert re.search(r'\[1\.5,"123ABC","dotted"\]', sql)
    viewed = preview_project(project, tmp_path / "border.html")
    assert viewed["valid"], viewed
    html = (tmp_path / "border.html").read_text(encoding="utf-8")
    assert 'border-top:1.5pt dotted #123ABC' in html       # el borde inferior es una línea horizontal
    assert 'border-left:1.5pt double #123ABC' in html


def test_simple_mode_reports_its_border_style_limit(tmp_path):
    path = build_valid_docx(tmp_path / "simple.docx")
    doc = Document(path)
    t = doc.tables[0]
    for row in t.rows:
        for cell in row.cells:
            for node in cell._tc.tcPr.find(qn("w:tcBorders")):
                node.set(qn("w:val"), "dotted")
    save(doc, path)
    diagnostics = Diagnostics()
    assert read_template(path, diagnostics) is not None, diagnostics.to_dict()
    assert any(d.code == "DOCX-STYLE-015" for d in diagnostics.items)
