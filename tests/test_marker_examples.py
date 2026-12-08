"""Ejemplos de la paleta (?): fragmento de Word leído por el lector real y dibujado por la vista previa."""

from __future__ import annotations

import re
import unittest

from corporate_report_compiler import marker_examples
from corporate_report_compiler.markers import catalog


class MarkerExampleTests(unittest.TestCase):
    def test_every_example_renders_word_and_pdf(self) -> None:
        known = {spec["kind"] for spec in catalog()}
        for kind in marker_examples.kinds():
            with self.subTest(kind=kind):
                self.assertIn(kind, known)
                data = marker_examples.example(kind)
                for key in ("title", "description", "use", "mistake"):
                    self.assertTrue(data[key].strip(), key)
                self.assertIn("En el Word", data["html"])
                self.assertIn("En el PDF", data["html"])
                self.assertIn('class="band"', data["html"])           # lo relevante está destacado
                self.assertIn('class="tok focus', data["html"])       # y su marcador, en el Word
                self.assertNotIn("<script", data["html"])

    def test_pdf_uses_realistic_data(self) -> None:
        html = marker_examples.example("COLUMN")["html"]
        self.assertIn("Lucía Fernández Rojas", html)
        self.assertIn("1,280.00", html)
        self.assertNotIn("Alumno 1", html)

    def test_group_subtotals_are_computed_by_the_engine(self) -> None:
        html = marker_examples.example("GROUP")["html"]
        self.assertEqual(html.count("Subtotal de la carrera"), 3)    # Word + dos carreras en el PDF
        self.assertIn("2,180.00", html)
        self.assertIn("3,500.00", html)

    def test_repeated_header_shows_both_sides_of_the_page_break(self) -> None:
        html = marker_examples.example("TABLE_HEADER_REPEAT")["html"]
        pdf = html[html.index("En el PDF"):]
        self.assertIn("Final de la hoja 1", pdf)
        self.assertIn("Inicio de la hoja 2", pdf)
        self.assertIn("salto de hoja", pdf)
        second = pdf[pdf.index("Inicio de la hoja 2"):]
        self.assertEqual(len(re.findall(r">Código<", second)), 1)    # la hoja 2 empieza con los títulos

    def test_unknown_marker(self) -> None:
        with self.assertRaises(KeyError):
            marker_examples.example("NO_EXISTE")


if __name__ == "__main__":
    unittest.main()
