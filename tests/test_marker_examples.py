"""Ejemplos de la paleta (?): documento de Word leído por el lector real y dibujado por el motor de la vista previa."""

from __future__ import annotations

import re
import unittest

from corporate_report_compiler import marker_examples
from corporate_report_compiler.markers import catalog

# Sin ejemplo: AUTO solo existe con el modelo de Oracle Reports; SHOW_EMPTY necesita una consulta padre
# con Data Link, que el ejemplo no tiene.
WITHOUT_EXAMPLE = {"AUTO", "SHOW_EMPTY"}


def pdf_part(html: str) -> str:
    start = html.index('class="panel pdf"')
    return html[start:html.index("</section>", start)]          # sin la leyenda


def cases(html: str) -> list[str]:
    """El PDF de cada variante (con y sin el marcador, por ejemplo)."""

    return pdf_part(html).split('<div class="case">')[1:]


class MarkerExampleTests(unittest.TestCase):
    def test_every_palette_marker_has_an_example(self) -> None:
        palette = {spec["kind"] for spec in catalog() if not spec.get("hidden")}
        self.assertEqual(palette - set(marker_examples.kinds()), WITHOUT_EXAMPLE)

    def test_every_example_renders_word_and_pdf(self) -> None:
        known = {spec["kind"] for spec in catalog()}
        for kind in marker_examples.kinds():
            with self.subTest(kind=kind):
                self.assertIn(kind, known)
                data = marker_examples.example(kind)
                for key in ("title", "description", "use", "mistake"):
                    self.assertTrue(data[key].strip(), key)
                html = data["html"]
                self.assertIn('class="panel word"', html)
                self.assertIn('class="panel pdf"', html)
                self.assertIn('class="band"', pdf_part(html))        # lo relevante está destacado en el PDF
                self.assertIn('class="tok focus', html)              # y su marcador, en el Word
                self.assertNotIn("<script", html)
                for other in data["related"]:
                    self.assertIn(other, marker_examples.kinds())

    def test_pdf_uses_realistic_data(self) -> None:
        html = marker_examples.example("COLUMN")["html"]
        self.assertIn("Lucía Fernández Rojas", html)
        self.assertIn("1,280.00", html)
        self.assertNotIn("Alumno 1", html)

    def test_group_subtotals_are_computed_by_the_engine(self) -> None:
        pdf = pdf_part(marker_examples.example("GROUP")["html"])
        self.assertEqual(pdf.count("Subtotal de la carrera"), 2)
        self.assertIn("3,460.00", pdf)                          # Administración: 450 + 1,280 + 450 + 1,280
        self.assertIn("2,530.00", pdf)                          # Ingeniería Civil: 520 + 1,490 + 520

    def test_page_breaks_show_both_sides(self) -> None:
        for kind in ("TABLE_HEADER_REPEAT", "TABLE_HEADER", "GROUP_REPEAT", "GROUP_END_BREAK", "KEEP"):
            with self.subTest(kind=kind):
                pdf = pdf_part(marker_examples.example(kind)["html"])
                self.assertIn("Final de la hoja 1", pdf)
                self.assertIn("Inicio de la hoja 2", pdf)
                self.assertIn("salto de hoja", pdf)

    def test_repeated_header_starts_sheet_two_and_single_header_does_not(self) -> None:
        repeated = pdf_part(marker_examples.example("TABLE_HEADER_REPEAT")["html"])
        single = pdf_part(marker_examples.example("TABLE_HEADER")["html"])
        self.assertEqual(len(re.findall(r">Código<", repeated[repeated.index("Inicio de la hoja 2"):])), 1)
        self.assertEqual(len(re.findall(r">Código<", single[single.index("Inicio de la hoja 2"):])), 0)

    def test_page_numbers_in_each_footer(self) -> None:
        pdf = pdf_part(marker_examples.example("PAGE")["html"])
        self.assertIn("Página 1 de 2", pdf)
        self.assertIn("Página 2 de 2", pdf)

    def test_conditions_are_evaluated(self) -> None:
        without, with_ = cases(marker_examples.example("SHOW_IF_NONZERO")["html"])
        self.assertIn("Mora cuota 1", without)
        self.assertNotIn("Mora cuota 1", with_)
        without, with_ = cases(marker_examples.example("HIDE_EMPTY")["html"])
        self.assertIn("Arte y Diseño", without)
        self.assertNotIn("Arte y Diseño", with_)
        december, june = cases(marker_examples.example("SHOW_IF_PARAM")["html"])
        self.assertIn("Cierre anual", december)
        self.assertNotIn("Cierre anual", june)
        scholarship, none = cases(marker_examples.example("LABEL_IF")["html"])
        self.assertIn("Beca:", scholarship)
        self.assertNotIn("Beca:", none)

    def test_unknown_marker(self) -> None:
        with self.assertRaises(KeyError):
            marker_examples.example("NO_EXISTE")


if __name__ == "__main__":
    unittest.main()
