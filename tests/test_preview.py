from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
import re
import unittest

from corporate_report_compiler.compiler import validate_project
from corporate_report_compiler.preview import MODES, Sample, _format, _levels, element_count, render

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "proyectos" / "demo" / "estado_cuenta" / "generado" / "estado_cuenta.report.json"


def grouped_definition() -> dict:
    """Una tabla de datos con un grupo (CTA): título, detalle y cierre con total."""

    def cell(text: str, c: int = 0) -> dict:
        return {"c": c, "sp": 1, "ps": [{"k": "P", "al": "L", "bf": 0, "af": 0, "es": 8,
                                         "ln": [[{"t": text, "f": 0, "s": 8, "c": "000000"}]]}]}

    def row(*texts: str, **extra) -> dict:
        return {"h": 0, "hr": "auto", "cs": [cell(text, index) for index, text in enumerate(texts)], **extra}

    table = {"k": "D", "q": "MOV", "x": 0, "w": [40, 40], "pd": [1.9, 0, 1.9, 0],
             "hd": [row("Cuenta", "Monto"), row("{{FIELD:MOV.CTA}}", "", g=["CTA"], gh=True)],
             "bd": row("{{COLUMN:MOV.DETALLE}}", "{{COLUMN:MOV.MONTO|999,990.00}}"),
             "ft": [row("Total", "{{SUM:MOV.MONTO|999,990.00}}")],
             "gf": {"g": ["CTA"], "rs": [row("Subtotal", "{{SUM:MOV.MONTO|999,990.00}}")]}}
    page = {"w": 210, "h": 297, "mt": 20, "mb": 20, "ml": 15, "mr": 15, "hd": 8, "fd": 8}
    title = {"k": "P", "al": "C", "bf": 0, "af": 2, "es": 12,
             "ln": [[{"t": "{{REPORT_TITLE}} · Página {{PAGE}} de {{PAGES}}", "f": 1, "s": 12, "c": "000000"}]]}
    return {"report": {"title": "MOVIMIENTOS"}, "parameters": [], "queries": {"MOV": {"file": "q_mov.sql", "sql": ""}},
            "layout": {"page": page, "header": [title], "footer": [], "body": [table]}}


class FormatTests(unittest.TestCase):
    def test_oracle_masks(self) -> None:
        self.assertEqual(_format(1234.5, "999,990.00"), "1,234.50")
        self.assertEqual(_format(1234.5, "FM999G990D0"), "1,234.5")
        self.assertEqual(_format(-7, "9990"), "-7")
        self.assertEqual(_format(date(2026, 3, 9), "DD/MM/YYYY"), "09/03/2026")
        self.assertEqual(_format(datetime(2026, 3, 9, 14, 5, 7), "HH24:MI:SS"), "14:05:07")
        self.assertEqual(_format(None, "999"), "")
        self.assertEqual(_format(date(2026, 3, 9), None), "09/03/2026")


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


class RenderTests(unittest.TestCase):
    def test_groups_closings_and_totals(self) -> None:
        page = render(grouped_definition(), "normal", title="Prueba")
        rows = re.findall(r'<tr data-role="(\w+)"', page)
        self.assertEqual(rows.count("head"), 1)
        self.assertEqual(rows.count("group"), 2)                     # 12 filas, grupos de 8
        self.assertEqual(rows.count("detail"), 12)
        self.assertEqual(rows.count("groupfoot"), 2)
        self.assertEqual(rows.count("foot"), 1)
        self.assertIn('class="repeat"', page)                         # la cabecera se repite en cada hoja
        self.assertIn('data-level="0" class="grouprepeat"', page)
        sample = Sample("MOV", "normal", 12, [["CTA"]], {"MONTO"})
        first = sum(sample.value(row, "MONTO") for row in range(8))
        self.assertIn(_format(round(first, 2), "999,990.00"), page)  # subtotal del primer grupo
        self.assertIn("MOVIMIENTOS", page)
        self.assertIn('data-builtin="PAGES"', page)
        self.assertIn('"w": 210.0', page)

    def test_every_mode_renders(self) -> None:
        for mode in MODES:
            with self.subTest(mode):
                page = render(grouped_definition(), mode)
                self.assertGreater(element_count(page), 0)
        with self.assertRaises(ValueError):
            render(grouped_definition(), "otro")

    def test_simple_mode_report(self) -> None:
        definition = {"report": {"title": "LISTA"}, "query": {"sql": ""},
                      "columns": [{"name": "NOMBRE", "heading": "Nombre"}, {"name": "MONTO", "heading": "Monto"}]}
        page = render(definition, "normal")
        self.assertIn("<th>Nombre</th>", page)
        self.assertEqual(page.count('data-role="detail"'), 8)

    def test_demo_project(self) -> None:
        if not DEMO.exists():
            self.skipTest("Falta el proyecto demo")
        definition = validate_project(DEMO, strict=True).definition
        for mode in MODES:
            page = render(definition, mode)
            self.assertIn("ESTADO DE CUENTA DEL ALUMNO", page)
            self.assertNotIn("{{", page.split('<div id="source">')[1].split("<script>")[0])   # sin marcadores


if __name__ == "__main__":
    unittest.main()
