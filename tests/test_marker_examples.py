"""Ejemplos de la paleta (?): documento de Word leído por el lector real y dibujado por el motor de la vista previa."""

from __future__ import annotations

from pathlib import Path
import re
import unittest

from corporate_report_compiler import marker_examples
from corporate_report_compiler.markers import catalog

# Sin ejemplo: AUTO solo existe con el modelo de Oracle Reports; SHOW_EMPTY necesita una consulta padre
# con Data Link, que el ejemplo no tiene.
WITHOUT_EXAMPLE = {"AUTO", "SHOW_EMPTY"}
DEMO = Path(__file__).resolve().parents[1] / "fixtures" / "academico" / "cuenta_academica"


def pdf_part(html: str) -> str:
    start = html.index('class="panel pdf"')
    return html[start:html.index("</section>", start)]          # sin la leyenda


def cases(html: str) -> list[str]:
    """El texto del PDF de cada variante (con y sin el marcador, por ejemplo)."""

    return [text(part) for part in pdf_part(html).split('<div class="case">')[1:]]


def text(html: str) -> str:
    """Lo que se lee en el HTML: el motor dibuja cada palabra en su propio elemento."""

    return " ".join(re.sub(r"<[^>]+>", " ", html).split())


def pdf_text(kind: str) -> str:
    return text(pdf_part(marker_examples.example(kind)["html"]))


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

    def test_examples_are_cut_from_the_demo(self) -> None:
        """Los datos de los ejemplos son los de la demo cuenta_academica (datos_prueba.sql)."""

        demo = (DEMO / "datos_prueba.sql").read_text(encoding="utf-8")
        field = pdf_text("FIELD")
        for value in ("A20240157", "CARLA ANDREA MARTINEZ ROJAS", "Campus Norte"):
            self.assertIn(value, demo)
            self.assertIn(value, field)
        column = pdf_text("COLUMN")
        self.assertIn("B001-001201", column)                    # boletas de las 4 cuotas pagadas en caja
        self.assertIn("225.00", column)                         # pensión 187.50 + servicios 37.50

    def test_totals_are_computed_by_the_engine(self) -> None:
        self.assertIn("900.00", pdf_text("SUM"))
        self.assertIn("Cuotas pagadas: 4", pdf_text("COUNT"))
        self.assertIn("220.00", pdf_text("AVG"))   # (4 × 225 + 2 × 210) / 6

    def test_group_subtotals_are_computed_by_the_engine(self) -> None:
        pdf = pdf_text("GROUP")
        self.assertIn("Subtotal 2024 : 5 cuotas", pdf)            # el motor dibuja «2024» y «:» aparte
        self.assertIn("1,125.00", pdf)                          # 5 × 225.00
        self.assertIn("Subtotal 2025 : 3 cuotas", pdf)
        self.assertIn("675.00", pdf)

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
        self.assertEqual(len(re.findall(r">N° Cuota<", repeated[repeated.index("Inicio de la hoja 2"):])), 1)
        self.assertEqual(len(re.findall(r">N° Cuota<", single[single.index("Inicio de la hoja 2"):])), 0)

    def test_page_numbers_in_each_footer(self) -> None:
        pdf = pdf_part(marker_examples.example("PAGE")["html"])
        self.assertIn("Página 1 de 2", pdf)
        self.assertIn("Página 2 de 2", pdf)

    def test_conditions_are_evaluated(self) -> None:
        without, with_ = cases(marker_examples.example("SHOW_IF_NONZERO")["html"])
        self.assertIn(" 0.00", without)                        # junio: regularizado por la transferencia
        self.assertNotIn(" 0.00", with_)
        without, with_ = cases(marker_examples.example("HIDE_EMPTY")["html"])
        self.assertIn("Año 2024", without)
        self.assertNotIn("Año 2024", with_)
        self.assertIn("Año 2025", with_)
        with_charge, without_charge = cases(marker_examples.example("SHOW_IF_PARAM")["html"])
        self.assertIn("Recargo por mora", with_charge)
        self.assertNotIn("Recargo por mora", without_charge)
        noted, plain = cases(marker_examples.example("LABEL_IF")["html"])
        self.assertIn("Observación:", noted)
        self.assertNotIn("Observación:", plain)

    def test_unknown_marker(self) -> None:
        with self.assertRaises(KeyError):
            marker_examples.example("NO_EXISTE")


if __name__ == "__main__":
    unittest.main()
