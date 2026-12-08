from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
import re
import unittest

from corporate_report_compiler.compiler import validate_project
from corporate_report_compiler.preview import (MODES, PT_TO_MM, WIDTHS_BOLD, WIDTHS_REGULAR, Sample, _Engine, _format,
                                               _levels, element_count, render, text_width_mm)

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "fixtures" / "academico" / "cuenta_academica" / "generado" / "cuenta_academica.report.json"
RPT_PDF = ROOT / "sql" / "modo_layout" / "rpt_pdf.pkb"


def para(text: str, size: float = 8, **extra) -> dict:
    return {"k": "P", "al": "L", "bf": 0, "af": 0, "es": size, "ln": [[{"t": text, "f": 1, "s": size, "c": "000000"}]],
            **extra}


def cell(text: str, c: int = 0) -> dict:
    return {"c": c, "sp": 1, "ps": [para(text)]}


def row(*texts: str, **extra) -> dict:
    return {"h": 0, "hr": "auto", "cs": [cell(text, index) for index, text in enumerate(texts)], **extra}


def grouped_definition(**group_end) -> dict:
    """Una tabla de datos con un grupo (CTA): título, detalle y cierre con total."""

    table = {"k": "D", "q": "MOV", "x": 0, "w": [40, 40], "pd": [1.9, 0, 1.9, 0],
             "hd": [row("Cuenta", "Monto"), row("{{FIELD:MOV.CTA}}", "", g=["CTA"], gh=True)],
             "bd": row("{{COLUMN:MOV.DETALLE}}", "{{COLUMN:MOV.MONTO|999,990.00}}"),
             "ft": [row("Total", "{{SUM:MOV.MONTO|999,990.00}}")],
             "gf": {"g": ["CTA"], "rs": [row("Subtotal", "{{SUM:MOV.MONTO|999,990.00}}")], **group_end}}
    page = {"w": 210, "h": 297, "mt": 20, "mb": 20, "ml": 15, "mr": 15, "hd": 8, "fd": 8}
    title = {"k": "P", "al": "C", "bf": 0, "af": 2, "es": 12,
             "ln": [[{"t": "{{REPORT_TITLE}} · Página {{PAGE}} de {{PAGES}}", "f": 2, "s": 12, "c": "000000"}]]}
    return {"report": {"title": "MOVIMIENTOS"}, "parameters": [], "queries": {"MOV": {"file": "q_mov.sql", "sql": ""}},
            "layout": {"page": page, "header": [title], "footer": [], "body": [table]}}


def page_layout(body: list, *, h: float = 297) -> dict:
    page = {"w": 210, "h": h, "mt": 20, "mb": 20, "ml": 15, "mr": 15, "hd": 8, "fd": 8}
    return {"report": {"title": "R"}, "parameters": [], "layout": {"page": page, "header": [], "footer": [], "body": body}}


def texts(page: str) -> list[str]:
    return [re.sub(r"<[^>]+>", "", item) for item in re.findall(r'<span class="t"[^>]*>(.*?)</span>(?=<|$)', page)]


class MetricsTests(unittest.TestCase):
    def test_widths_are_the_ones_of_rpt_pdf(self) -> None:
        source = RPT_PDF.read_text(encoding="utf-8")
        for name, widths in (("c_widths_regular", WIDTHS_REGULAR), ("c_widths_bold", WIDTHS_BOLD)):
            block = source.split(f"{name} CONSTANT VARCHAR2(1000) :=", 1)[1].split(";", 1)[0]
            expected = tuple(int(value) for value in "".join(re.findall(r"'([^']*)'", block)).split(","))
            self.assertEqual(widths, expected, name)

    def test_text_width_like_rpt_pdf(self) -> None:
        self.assertAlmostEqual(text_width_mm("A", False, 10), 667 * 10 / 1000 * PT_TO_MM)
        self.assertGreater(text_width_mm("Año", True, 10), text_width_mm("Año", False, 10))
        self.assertEqual(text_width_mm("\x01\x02", False, 10), 0)                  # marcas internas: sin ancho
        self.assertAlmostEqual(text_width_mm("€", False, 10), 556 * 10 / 1000 * PT_TO_MM)


class FormatTests(unittest.TestCase):
    def test_oracle_masks(self) -> None:
        self.assertEqual(_format(1234.5, "999,990.00"), "1,234.50")
        self.assertEqual(_format(1234.5, "FM999G990D0"), "1,234.5")
        self.assertEqual(_format(-7, "9990"), "-7")
        self.assertEqual(_format(12345, "999"), "####")                            # no entra en la máscara
        self.assertEqual(_format(0, "999.99"), ".00")
        self.assertEqual(_format(1.5, "FM999.99"), "1.5")
        self.assertEqual(_format(date(2026, 3, 9), "DD/MM/YYYY"), "09/03/2026")
        self.assertEqual(_format(datetime(2026, 3, 9, 14, 5, 7), "HH24:MI:SS"), "14:05:07")
        self.assertEqual(_format(None, "999"), "")
        self.assertEqual(_format(date(2026, 3, 9), None), "09/03/2026")

    def test_without_mask_like_tm9(self) -> None:
        self.assertEqual(_format(1234.5, None), "1234.5")
        self.assertEqual(_format(0.5, None), ".5")
        self.assertEqual(_format(-0.25, None), "-.25")
        self.assertEqual(_format(12.0, None), "12")


class SampleTests(unittest.TestCase):
    def test_groups_change_every_few_rows_and_values_are_stable(self) -> None:
        sample = Sample("Q", "normal", 12, [["CTA"], ["SUB"]])
        ctas = [sample.value(row, "CTA") for row in range(12)]
        self.assertEqual(len(set(ctas)), 2)                          # 8 filas por grupo externo
        self.assertEqual(ctas[0], ctas[7])
        self.assertNotEqual(sample.value(0, "SUB"), sample.value(4, "SUB"))
        self.assertEqual(sample.value(3, "MONTO"), Sample("Q", "normal", 12).value(3, "MONTO"))
        self.assertIsInstance(sample.value(1, "IMP_TOTAL"), float)
        self.assertIsInstance(sample.value(1, "FEC_PAGO"), date)

    def test_stress_and_extreme_data(self) -> None:
        stress = Sample("Q", "estres", 60)
        self.assertGreater(len(str(stress.value(0, "DESCRIPCION"))), 60)
        self.assertGreater(abs(stress.value(0, "MONTO")), 1e9)
        extreme = Sample("Q", "extremo", 200, [["GRUPO"], ["SUBGRUPO"]])
        self.assertNotIn(" ", extreme.value(0, "GRUPO"))               # palabras que no se pueden partir
        self.assertNotEqual(extreme.value(0, "SUBGRUPO"), extreme.value(1, "SUBGRUPO"))   # grupos de una fila
        self.assertEqual(abs(extreme.value(0, "MONTO")), 99_999_999_999_999.99)

    def test_levels_from_group_titles_and_closings(self) -> None:
        block = {"hd": [{"g": ["A"]}, {"g": ["A", "B"]}], "gfs": [{"g": ["A", "B", "C"]}]}
        self.assertEqual(_levels(block), [["A"], ["B"], ["C"]])


class EngineTests(unittest.TestCase):
    """Las reglas de RPT_LAYOUT que cambian lo que se ve: cortes de línea, altos y saltos de hoja."""

    def engine(self, definition: dict | None = None) -> _Engine:
        engine = _Engine(definition or page_layout([]), "normal")
        engine.new_page()
        engine.left, engine.width, engine.top, engine.limit, engine.y = 15, 180, 20, 277, 20
        return engine

    def test_lines_break_by_words_with_helvetica_widths(self) -> None:
        engine = self.engine()
        line = 8 * 1.2 * PT_TO_MM
        words = "uno dos tres cuatro cinco seis"
        one_line = text_width_mm(words, False, 8)
        self.assertAlmostEqual(engine.paragraph(para(words), 0, 0, one_line + 0.01, False), line)
        self.assertAlmostEqual(engine.paragraph(para(words), 0, 0, one_line - 0.01, False), 2 * line)
        # Una palabra sin espacios se parte letra por letra; una celda «clip» la recorta en un renglón.
        self.assertAlmostEqual(engine.paragraph(para("W" * 30), 0, 0, text_width_mm("W" * 10, False, 8), False), 3 * line)
        self.assertAlmostEqual(engine.paragraph(para("W" * 30), 0, 0, 10, False, clip=True), line)

    def test_paragraph_of_empty_markers_takes_no_height(self) -> None:
        engine = self.engine({"report": {}, "parameters": [{"name": "VACIO", "default": ""}], "layout": {}})
        self.assertEqual(engine.paragraph(para("{{FIELD:VACIO}}"), 0, 0, 100, False), 0)
        self.assertGreater(engine.paragraph(para(""), 0, 0, 100, False), 0)       # un párrafo en blanco sí ocupa

    def test_exact_row_grows_when_the_text_does_not_fit(self) -> None:
        engine = self.engine()
        table = {"w": [20], "pd": [0, 0, 0, 0]}
        tall = dict(row("palabra " * 20), h=4, hr="exact")
        self.assertGreater(engine.table_row(table, tall, 0, False), 4)
        self.assertEqual(engine.table_row(table, dict(row("x"), h=9, hr="exact"), 0, False), 9)

    def test_single_group_end_opens_a_page_per_group(self) -> None:
        breaking = render(grouped_definition(), "normal")
        self.assertEqual(breaking.count('class="sheet"'), 2)                # 12 filas en grupos de 8: 2 grupos
        self.assertIn("MOVIMIENTOS · Página 2 de 2", texts(breaking))
        joined = render(grouped_definition(nb=True), "normal")             # GROUP_END_NO_BREAK
        self.assertEqual(joined.count('class="sheet"'), 1)
        self.assertEqual(texts(joined).count("Cuenta"), 1)
        self.assertEqual(texts(breaking).count("Cuenta"), 2)                # la cabecera se repite en la hoja nueva

    def test_nested_closures_choose_page_breaks_independently(self) -> None:
        definition = grouped_definition()
        table = definition["layout"]["body"][0]
        table["hd"].append(row("Grupo interno", "", g=["CTA", "MES"]))
        outer = table.pop("gf")
        inner = {"g": ["CTA", "MES"], "rs": [row("Cierre interno", "")]}
        table["gfs"] = [inner, outer]

        self.assertEqual(render(definition).count('class="sheet"'), 1)
        outer["br"] = True
        self.assertEqual(render(definition).count('class="sheet"'), 2)
        inner["br"] = True
        pages = render(definition)
        self.assertEqual(pages.count('class="sheet"'), 3)  # dos cierres simultáneos generan un solo salto
        self.assertEqual(texts(pages).count("Grupo interno"), 3)

    def test_subtotals_and_total(self) -> None:
        page = render(grouped_definition(nb=True), "normal")
        sample = Sample("MOV", "normal", 12, [["CTA"]], {"MONTO"})
        first = round(sum(sample.value(row, "MONTO") for row in range(8)), 2)
        total = round(sum(sample.value(row, "MONTO") for row in range(12)), 2)
        shown = texts(page)
        self.assertIn(_format(first, "999,990.00"), shown)
        self.assertIn(_format(total, "999,990.00"), shown)
        self.assertEqual(shown.count("Subtotal"), 2)

    def test_long_table_repeats_its_header_on_each_page(self) -> None:
        table = {"k": "D", "q": "MOV", "x": 0, "w": [90], "pd": [1, 0, 1, 0],
                 "hd": [row("Encabezado")], "bd": row("{{COLUMN:MOV.DETALLE}}")}
        page = render(page_layout([table], h=60), "estres")                # 60 filas en hojas pequeñas
        sheets = page.count('class="sheet"')
        self.assertGreater(sheets, 3)
        self.assertEqual(texts(page).count("Encabezado"), sheets)

    def test_tables_are_boxed_with_the_problem_list_names(self) -> None:
        table = {"k": "D", "q": "MOV", "x": 0, "w": [90], "pd": [1, 0, 1, 0],
                 "hd": [row("Encabezado")], "bd": row("{{COLUMN:MOV.DETALLE}}")}
        wide = {"k": "G", "x": -10, "w": [200], "pd": [0, 0, 0, 0], "rs": [row("Ancha")]}
        page = render(page_layout([wide, table], h=60), "estres")
        sheets = page.count('class="sheet"')
        self.assertEqual(page.count("Cuerpo, tabla 2 · datos MOV"), sheets)     # un recuadro por hoja
        self.assertEqual(page.count("Cuerpo, tabla 1<"), 1)
        self.assertIn("1 tabla se sale del margen", page)
        self.assertIn('id="tables"', page)

    def test_every_mode_renders(self) -> None:
        for mode in MODES:
            with self.subTest(mode):
                page = render(grouped_definition(), mode)
                self.assertGreater(element_count(page), 0)
                self.assertNotIn("{{", page)
        with self.assertRaises(ValueError):
            render(grouped_definition(), "otro")

    def test_demo_project(self) -> None:
        if not DEMO.exists():
            self.skipTest("Falta el proyecto demo")
        definition = validate_project(DEMO, strict=True).definition
        for mode in MODES:
            page = render(definition, mode)
            self.assertIn("ESTADO DE CUENTA DEL ALUMNO", "".join(texts(page)))
            self.assertNotIn("{{", page)
            self.assertNotIn("En APEX el reporte fallaría", page)


if __name__ == "__main__":
    unittest.main()
