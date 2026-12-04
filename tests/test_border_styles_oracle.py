"""Patrones y trazos del PDF real; misma conexión opcional que las pruebas laterales."""
from __future__ import annotations

import re

import pytest

from tests.test_border_styles import border, cell_borders
from tests.test_layout import base_document, tool
from tests.test_side_layout import read
from tests.test_side_layout_oracle import oracle, plain_pdf, render  # noqa: F401 (fixture compartida)


@pytest.mark.parametrize("style,pattern,strokes", [
    ("single", [], 1), ("dotted", [0, 4.5], 1), ("dashed", [6, 4.5], 1),
    ("dashSmallGap", [6, 1.5], 1), ("dotDash", [6, 3, 1.5, 3], 1),
    ("dotDotDash", [6, 3, 1.5, 3, 1.5, 3], 1), ("double", [], 2), ("triple", [], 3),
])
def test_pdf_line_patterns_multiple_strokes_and_legacy_calls(oracle, style, pattern, strokes):
    import oracledb

    with oracle.cursor() as cursor:
        output = cursor.var(oracledb.DB_TYPE_BLOB)
        cursor.execute("""begin
            rpt_pdf.new_document;
            rpt_pdf.line(20, 30, 100, 30, 1.5, '123ABC', :style);
            rpt_pdf.line(20, 40, 20, 100, 1.5, '123ABC', :style);
            rpt_pdf.line(20, 110, 100, 110);
            :pdf := rpt_pdf.get_pdf;
        end;""", style=style, pdf=output)
        pdf = plain_pdf(output.getvalue().read())
    paths = [line for line in pdf.splitlines() if b' m ' in line and b' l S Q' in line]
    assert len(paths) == 2 * strokes + 1
    for path in paths[:2 * strokes]:
        match = re.search(rb'\[([^]]*)\] 0 d', path)
        assert match is not None
        assert [float(n) for n in match[1].split()] == pattern
    assert b'0 J [] 0 d' in paths[-1]  # el patrón no contamina la línea continua siguiente
    if style == "dotted":
        assert b'1 J [0 ' in paths[0]
    if strokes > 1:
        geometry = [tuple(map(float, re.search(rb'([-\d.]+) ([-\d.]+) m ([-\d.]+) ([-\d.]+) l', p).groups()))
                    for p in paths[:2 * strokes]]
        assert len({g[1] for g in geometry[:strokes]}) == strokes
        assert len({g[0] for g in geometry[strokes:]}) == strokes


def test_layout_draws_styled_and_legacy_border_arrays(tmp_path, oracle):
    doc = base_document()
    t = tool.new_table(doc, 1, [40])
    borders = cell_borders(t.cell(0, 0))
    border(borders, "bottom", "dotted")
    border(borders, "left", "double")
    border(borders, "top", "single")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    pdf = render(oracle, template)
    assert b'1 J [0 ' in pdf
    assert len([line for line in pdf.splitlines() if b' m ' in line and b' l S Q' in line]) == 4
