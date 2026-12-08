"""Mapa de origen: cada diagnóstico y cada nodo del layout sabe de dónde del Word salió."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from corporate_report_compiler.compiler import validate_project
from corporate_report_compiler.diagnostics import Diagnostic, Diagnostics
from corporate_report_compiler.layout_reader import read_layout_template
from tests.test_layout import DEMO, base_document, data_table, save, tool


def word_paragraph(path: Path, part: str, index: int) -> str:
    document = Document(str(path))
    roots = {"body": document.element, "header": document.sections[0].header._element,
             "footer": document.sections[0].footer._element}
    paragraph = list(roots[part].iter(qn("w:p")))[index]
    return "".join(node.text or "" for node in paragraph.iter(qn("w:t")))


class SourceMapTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def read(self, document: Document):
        diagnostics = Diagnostics(strict=True)
        path = save(document, self.root / "t.docx")
        return path, read_layout_template(path, diagnostics), diagnostics

    def only(self, diagnostics: Diagnostics, code: str) -> Diagnostic:
        found = [item for item in diagnostics.items if item.code == code]
        self.assertEqual(len(found), 1, diagnostics.to_dict())
        return found[0]

    def test_marker_error_in_a_table_cell(self) -> None:
        document = base_document()
        document.add_paragraph("Título")
        data_table(document, ["{{COLUMN:Q.A}}", "{{COLUMN:Q.B}} {{PAGE}}"])
        path, _template, diagnostics = self.read(document)
        origin = self.only(diagnostics, "LAYOUT-TOKEN-003").origin
        self.assertEqual({key: origin[key] for key in ("part", "table", "row", "cell", "column")},
                         {"part": "body", "table": 1, "row": 2, "cell": 2, "column": 2})
        self.assertIn("{{PAGE}}", origin["text"])
        self.assertIn("{{PAGE}}", word_paragraph(path, "body", origin["paragraph"]))

    def test_marker_error_in_a_body_paragraph_and_in_the_header(self) -> None:
        document = base_document()
        document.add_paragraph("Primero")
        document.add_paragraph("Valor {{COLUMN:Q.A}} suelto")
        document.sections[0].header.paragraphs[0].text = "Encabezado {{SUM:Q.A}}"
        data_table(document, ["{{COLUMN:Q.A}}"])
        path, _template, diagnostics = self.read(document)
        origins = {item.origin["part"]: item.origin for item in diagnostics.items if item.code == "LAYOUT-TOKEN-005"}
        self.assertEqual(set(origins), {"body", "header"}, diagnostics.to_dict())
        self.assertNotIn("table", origins["body"])
        self.assertEqual(word_paragraph(path, "body", origins["body"]["paragraph"]), "Valor {{COLUMN:Q.A}} suelto")
        self.assertEqual(word_paragraph(path, "header", origins["header"]["paragraph"]), "Encabezado {{SUM:Q.A}}")

    def test_unclosed_keep_points_to_its_paragraph(self) -> None:
        document = base_document()
        document.add_paragraph("Antes")
        document.add_paragraph("{{KEEP}}")
        document.add_paragraph("Firma")
        data_table(document, ["{{COLUMN:Q.A}}"])
        path, _template, diagnostics = self.read(document)
        origin = self.only(diagnostics, "LAYOUT-KEEP-002").origin
        self.assertEqual(word_paragraph(path, "body", origin["paragraph"]), "{{KEEP}}")

    def test_layout_nodes_have_their_place_in_word(self) -> None:
        document = base_document()
        document.add_paragraph("Título")
        data_table(document, ["{{COLUMN:Q.A}}", "{{COLUMN:Q.B}}"], ["Total", "{{SUM:Q.B}}"])
        path, template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        source = template.source_map
        self.assertEqual(source["/body/0"]["text"], "Título")
        table_path = next(path for path, origin in source.items()
                          if origin.get("table") == 1 and "row" not in origin)
        self.assertEqual(template.layout["body"][int(table_path.rsplit("/", 1)[1])]["k"], "D")
        cells = [origin for origin in source.values() if origin.get("row") == 3 and "cell" in origin]
        self.assertIn({"part": "body", "table": 1, "row": 3, "cell": 2, "column": 2}.items(), [
            {key: origin[key] for key in ("part", "table", "row", "cell", "column")}.items() for origin in cells])

    def test_origin_does_not_change_validation_output(self) -> None:
        diagnostics = Diagnostics()
        with diagnostics.at({"part": "body", "paragraph": 3}):
            diagnostics.error("E-1", "mensaje", location="Cuerpo, párrafo 4")
        diagnostics.error("E-2", "otro", origin={"file": "q_datos.sql"})
        self.assertIsNone(diagnostics.origin)
        plain = diagnostics.to_dict()
        self.assertNotIn("origin", plain["diagnostics"][0])
        detailed = diagnostics.to_dict(origins=True)["diagnostics"]
        self.assertEqual(detailed[0]["origin"], {"part": "body", "paragraph": 3})
        self.assertEqual(detailed[1]["origin"], {"file": "q_datos.sql"})
        self.assertEqual(Diagnostic("E", "ERROR", "m", origin={"a": 1}), Diagnostic("E", "ERROR", "m"))

    def test_demo_project_maps_every_paragraph(self) -> None:
        result = validate_project(DEMO / "generado" / "cuenta_academica.report.json")
        self.assertTrue(result.valid, result.diagnostics.to_dict())

        def paragraphs(value, path=""):
            if isinstance(value, dict):
                if value.get("k") == "P":
                    yield path
                for key, child in value.items():
                    yield from paragraphs(child, f"{path}/{key}")
            elif isinstance(value, list):
                for index, child in enumerate(value):
                    yield from paragraphs(child, f"{path}/{index}")

        missing = [path for path in paragraphs(result.definition["layout"]) if path not in result.source_map]
        self.assertEqual(missing, [])


if __name__ == "__main__":
    unittest.main()
