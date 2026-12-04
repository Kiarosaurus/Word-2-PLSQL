"""Pruebas del PDF real; requieren RPT_PDF/RPT_LAYOUT actualizados en un esquema de pruebas.

PRINT_ORACLE_DSN, PRINT_ORACLE_USER y PRINT_ORACLE_PASSWORD habilitan la conexión.
Estas pruebas no instalan ni modifican objetos; solo llaman al motor con datos de DUAL.
"""
from __future__ import annotations

import json
import os
import re
import zlib

import pytest
from docx.shared import Mm

from tests.test_side_layout import base_document, example, native_example, read, table


@pytest.fixture
def oracle():
    values = [os.environ.get(f"PRINT_ORACLE_{key}") for key in ("DSN", "USER", "PASSWORD")]
    if not all(values):
        pytest.skip("Sin conexión Oracle de pruebas configurada")
    driver = pytest.importorskip("oracledb")
    with driver.connect(dsn=values[0], user=values[1], password=values[2]) as connection:
        yield connection


def render(connection, template, queries=None):
    import oracledb

    with connection.cursor() as cursor:
        cursor.setinputsizes(layout=oracledb.DB_TYPE_CLOB, queries=oracledb.DB_TYPE_CLOB)
        cursor.execute("select rpt_layout.render(:layout, :queries, '{}', rpt_layout.t_binds()) from dual",
                       layout=json.dumps(template.layout), queries=json.dumps(queries or {}))
        return plain_pdf(cursor.fetchone()[0].read())


def plain_pdf(pdf):
    """El PDF con sus hojas /FlateDecode descomprimidas, para buscar en su contenido."""
    header = re.compile(rb"<< /Length (\d+) /Filter /FlateDecode >>\nstream\n")
    out, pos = bytearray(), 0
    while (match := header.search(pdf, pos)):
        start, length = match.end(), int(match.group(1))
        data = zlib.decompress(pdf[start:start + length])
        out += pdf[pos:match.start()] + b"<< /Length %d >>\nstream\n" % len(data) + data
        pos = start + length
    return bytes(out + pdf[pos:])


def positions(pdf):
    """Coordenadas de los textos del PDF sin compresión de RPT_PDF (Y crece hacia arriba)."""
    streams = re.findall(rb"\nstream\r?\n(.*?)\r?\nendstream", pdf, re.S)
    result = {}
    for page, stream in enumerate(streams, 1):
        for x, y, text in re.findall(rb"([-\d.]+) ([-\d.]+) Td \(([^()]*)\) Tj", stream):
            result.setdefault(text.decode("latin1"), []).append((page, float(x), float(y)))
    return result


@pytest.mark.parametrize("a_rows,b_rows,wait", [(3, 1, True), (1, 3, True), (18, 2, True),
    (2, 18, True), (18, 18, False), (18, 2, False)])
def test_pdf_waits_for_both_tables_and_reuses_pages(tmp_path, oracle, a_rows, b_rows, wait):
    doc = base_document()
    doc.add_paragraph("{{COLUMNS:70,70|5}}")
    for name, lane, count in (("A", 1, a_rows), ("B", 2, b_rows)):
        t = table(doc, name, lane)
        for _ in range(count - 1):
            t.add_row()
        for index, row in enumerate(t.rows):
            row.height = Mm(20)
            row.cells[0].text = f"{name}{index:02}"
    table(doc, "C", 2, "A" if wait else None).rows[0].cells[0].text = "C_START"
    doc.add_paragraph("{{COLUMNS_END}}")
    doc.add_paragraph("AFTER_GROUP")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    pdf = render(oracle, template)
    coords = positions(pdf)
    a, b, c = coords[f"A{a_rows - 1:02}"][0], coords[f"B{b_rows - 1:02}"][0], coords["C_START"][0]
    order = lambda position: (position[0], -position[2])
    assert order(c) > order(b)
    if wait:
        assert order(c) > order(a)
    elif a_rows > b_rows:
        assert order(c) < order(a)
    assert coords["A00"][0][0] == coords["B00"][0][0] == 1
    assert coords["A00"][0][2] == pytest.approx(coords["B00"][0][2], abs=.1)
    assert c[1] == pytest.approx(b[1], abs=.1)
    assert b[1] > a[1]
    assert order(coords["AFTER_GROUP"][0]) > max(order(a), order(b), order(c))
    assert max(p[0] for entries in coords.values() for p in entries) <= 3


def test_pdf_data_headers_totals_and_third_column(tmp_path, oracle):
    doc = base_document()
    doc.sections[0].header.paragraphs[0].text = "PAGE {{PAGE}} OF {{PAGES}}"
    doc.add_paragraph("{{COLUMNS:40,40,40|5}}")
    for lane, name in enumerate(("A", "B", "C"), 1):
        t = table(doc, name, lane, width=35, marker="{{COLUMN:Q.N}}")
        t.rows[0].cells[0].text = name + "_HEADER"
        t.rows[1].height = Mm(10)
        t.add_row().cells[0].text = "TOTAL {{SUM:Q.N}}"
    doc.add_paragraph("{{COLUMNS_END}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    pdf = render(oracle, template, {"Q": {"sql": "select level as N from dual connect by level <= 40",
                                         "columns": ["N"], "binds": []}})
    coords = positions(pdf)
    assert len(coords["A_HEADER"]) == len(coords["B_HEADER"]) == len(coords["C_HEADER"]) == 2
    assert coords["A_HEADER"][0][0] == coords["B_HEADER"][0][0] == coords["C_HEADER"][0][0] == 1
    assert len(coords["TOTAL 820"]) == 3
    assert b"PAGE 1 OF 2" in pdf and b"PAGE 2 OF 2" in pdf


def test_native_word_columns_produce_same_pdf_positions_as_commands(tmp_path, oracle):
    queries = {"QA": {"sql": "select level as N from dual connect by level <= 30", "columns": ["N"], "binds": []}}
    native, diagnostics = read(native_example(), tmp_path)
    assert native is not None, diagnostics.to_dict()
    explicit, diagnostics = read(example(), tmp_path)
    assert explicit is not None, diagnostics.to_dict()
    native_positions = positions(render(oracle, native, queries))
    explicit_positions = positions(render(oracle, explicit, queries))
    for label in ("A", "B", "C"):
        assert len(native_positions[label]) == len(explicit_positions[label])
        for got, expected in zip(native_positions[label], explicit_positions[label]):
            assert got == pytest.approx(expected, abs=.1)


def test_blank_paragraph_moves_only_its_column_after_dependencies(tmp_path, oracle):
    from docx.shared import Pt

    def document(space):
        doc = base_document()
        doc.add_paragraph("{{COLUMNS:70,70|5}}")
        table(doc, "A", 1)
        table(doc, "B", 2)
        if space:
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = Pt(12)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(3)
        table(doc, "C", 2, "A")
        doc.add_paragraph("{{COLUMNS_END}}")
        return doc

    plain, diagnostics = read(document(False), tmp_path)
    assert plain is not None, diagnostics.to_dict()
    spaced, diagnostics = read(document(True), tmp_path)
    assert spaced is not None, diagnostics.to_dict()
    before, after = positions(render(oracle, plain)), positions(render(oracle, spaced))
    assert after["A"] == before["A"] and after["B"] == before["B"]
    assert before["C"][0][2] - after["C"][0][2] == pytest.approx(17, abs=.1)


@pytest.mark.parametrize("boundary", ["day", "voucher", "detail"])
def test_nested_group_page_break_repeats_month_and_current_day(tmp_path, oracle, boundary):
    from tests.test_layout import tool

    doc = base_document()
    table = tool.new_table(doc, 6, [60, 60])
    table.cell(0, 0).merge(table.cell(0, 1))
    labels = [
        "{{GROUP_REPEAT:Q.MONTH}}MONTH {{FIELD:Q.MONTH}}",
        "COLUMNS",
        "{{GROUP_HEADER:Q.DAY}}",  # separación: solo al abrir cada día
        "{{GROUP_REPEAT:Q.DAY}}DAY {{FIELD:Q.DAY}}",
        "{{GROUP_HEADER:Q.VOUCHER}}VOUCHER {{FIELD:Q.VOUCHER}}",
        "{{COLUMN:Q.SEQ}}",
    ]
    for row, label in zip(table.rows, labels):
        tool.text_cell(row.cells[0], label)
        row.height = Mm(10)
    table.rows[2].height = Mm(6)
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    template.layout["page"].update(h=90, mt=10, mb=10, hd=0, fd=0)
    if boundary == "detail":
        sql = "select 1 as month, 1 as day, 1 as voucher, level as seq from dual connect by level <= 4"
    else:
        sql = ("select 1 as month, " + ("level" if boundary == "day" else "1") +
               " as day, level as voucher, level as seq from dual connect by level <= 2")
    coords = positions(render(oracle, template, {
        "Q": {"sql": sql, "columns": ["MONTH", "DAY", "VOUCHER", "SEQ"], "binds": []},
    }))
    assert [p[0] for p in coords["MONTH 1"]] == [1, 2]
    assert [p[0] for p in coords["COLUMNS"]] == [1, 2]
    if boundary == "day":
        assert [p[0] for p in coords["DAY 1"]] == [1]
        assert [p[0] for p in coords["DAY 2"]] == [2]
    else:
        assert [p[0] for p in coords["DAY 1"]] == [1, 2]
    if boundary == "detail":
        assert [p[0] for p in coords["VOUCHER 1"]] == [1]
    else:
        assert [p[0] for p in coords["VOUCHER 2"]] == [2]
    assert coords["MONTH 1"][1][2] > coords["COLUMNS"][1][2]
    current_day = "DAY 2" if boundary == "day" else "DAY 1"
    assert coords["COLUMNS"][1][2] > coords[current_day][-1][2]
