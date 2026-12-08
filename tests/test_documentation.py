"""Verifica los puntos de entrada y la estructura del manual ilustrado."""

from __future__ import annotations

from pathlib import Path
import unittest

from docx import Document
from docx.oxml.ns import qn


ROOT = Path(__file__).resolve().parents[1]
MANUAL = ROOT / "deliverables" / "Manual_de_uso.docx"


def document_text(path: Path) -> str:
    document = Document(str(path))
    return "\n".join(node.text or "" for node in document.element.body.iter(qn("w:t")))


class DeliverableDocumentationTests(unittest.TestCase):
    def test_manual_guides_both_routes_through_apex(self) -> None:
        text = document_text(MANUAL)
        for phrase in ("Migre un reporte de Oracle Reports", "Cree un reporte desde una idea",
                       "Nuevo desde Word", "Page Items", "Ajuste el Word en la misma conversación",
                       "Paso a paso para APEX", "Reload on Submit", "Always", "Submit Page",
                       "When Button Pressed", "Ajax Callback", "RPT_LAYOUT", "Figura 1."):
            with self.subTest(phrase=phrase):
                self.assertIn(phrase, text)

    def test_index_targets_exist_and_screenshots_have_descriptions(self) -> None:
        document = Document(str(MANUAL))
        body = document.element.body
        links = {node.get(qn("w:anchor")) for node in body.iter(qn("w:hyperlink"))}
        bookmarks = {node.get(qn("w:name")) for node in body.iter(qn("w:bookmarkStart"))}
        self.assertEqual(links, bookmarks)
        self.assertEqual(len(bookmarks), 11)
        self.assertGreaterEqual(len(document.inline_shapes), 9)
        self.assertTrue(all(shape._inline.docPr.get("descr") for shape in document.inline_shapes))

    def test_readme_links_to_both_deliverables_and_prompts(self) -> None:
        text = (ROOT / "README.md").read_text(encoding="utf-8")
        for name in ("deliverables/Manual_de_uso.docx", "docs/Guia_IA.md",
                     "docs/PROMPT_IA_PLANTILLA.txt", "docs/PROMPT_IA_NUEVO_REPORTE.txt"):
            with self.subTest(path=name):
                self.assertIn(name, text)
                self.assertTrue((ROOT / name).is_file())

    def test_reference_templates_use_every_marker_kind(self) -> None:
        for path in (ROOT / "templates" / "cuenta_academica_layout.docx",
                     ROOT / "fixtures" / "academico" / "cuenta_academica" / "cuenta_academica.docx"):
            document = Document(str(path))
            nodes = [document.element.body]
            for section in document.sections:
                nodes.extend((section.header._element, section.footer._element))
            text = "\n".join(t.text or "" for node in nodes for t in node.iter(qn("w:t")))
            for marker in ("{{REPORT_TITLE}}", "{{FIELD:", "{{COLUMN:", "{{SUM:",
                           "{{PAGE}}", "{{PAGES}}", "{{APP_USER}}", "{{GENERATED_AT"):
                with self.subTest(path=path, marker=marker):
                    self.assertIn(marker, text)


if __name__ == "__main__":
    unittest.main()
