"""Verifica los puntos de entrada y la estructura del manual ilustrado (Markdown y su versión Word)."""

from __future__ import annotations

from pathlib import Path
import re
import sys
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn


ROOT = Path(__file__).resolve().parents[1]
MANUAL = ROOT / "docs" / "Manual_de_uso.md"
IMAGE = re.compile(r"^!\[(?P<caption>[^\]]+)\]\((?P<file>[^)]+)\)$", re.M)


def anchor(heading: str) -> str:
    """Ancla de un título como la calculan los visores de Markdown (GitHub, VS Code)."""

    return re.sub(r"[^\w\- ]", "", heading.strip().lower()).replace(" ", "-")


class ManualTests(unittest.TestCase):
    def setUp(self) -> None:
        self.text = MANUAL.read_text(encoding="utf-8")

    def test_manual_guides_both_routes_through_apex(self) -> None:
        for phrase in ("Migre un reporte de Oracle Reports", "Cree un reporte desde una idea",
                       "Nuevo desde Word", "Page Items", "Ajuste el Word en la misma conversación",
                       "Paso a paso para APEX", "Reload on Submit", "Always", "Submit Page",
                       "When Button Pressed", "Ajax Callback", "RPT_LAYOUT", "Figura 1.", "```mermaid"):
            with self.subTest(phrase=phrase):
                self.assertIn(phrase, self.text)

    def test_index_links_reach_every_section(self) -> None:
        sections = re.findall(r"^## (\d.*)$", self.text, re.M)
        links = re.findall(r"^\d+\. \[[^\]]+\]\(#([^)]+)\)$", self.text, re.M)
        self.assertEqual(len(sections), 11)
        self.assertEqual(links, [anchor(section) for section in sections])

    def test_screenshots_exist_and_have_captions(self) -> None:
        images = IMAGE.findall(self.text)
        self.assertGreaterEqual(len(images), 9)
        for caption, file in images:
            with self.subTest(file=file):
                self.assertTrue((MANUAL.parent / file).is_file())
                self.assertTrue(caption.startswith("Figura "))

    def test_word_version_keeps_index_and_pictures(self) -> None:
        sys.path.insert(0, str(ROOT / "tools"))
        try:
            from build_documentation import markdown_to_docx
        finally:
            sys.path.pop(0)
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "manual.docx"
            markdown_to_docx(MANUAL, target, "Manual de uso", "Prueba")
            document = Document(str(target))
        body = document.element.body
        links = {node.get(qn("w:anchor")) for node in body.iter(qn("w:hyperlink"))}
        bookmarks = {node.get(qn("w:name")) for node in body.iter(qn("w:bookmarkStart"))}
        self.assertEqual(links, bookmarks)
        self.assertEqual(len(bookmarks), 11)
        self.assertGreaterEqual(len(document.inline_shapes), 9)
        self.assertTrue(all(shape._inline.docPr.get("descr") for shape in document.inline_shapes))
        text = "\n".join(node.text or "" for node in body.iter(qn("w:t")))
        self.assertNotIn("word:", text)
        self.assertNotIn("mermaid", text)


class ReadmeTests(unittest.TestCase):
    def test_readme_links_to_manual_guide_and_prompts(self) -> None:
        text = (ROOT / "README.md").read_text(encoding="utf-8")
        for name in ("docs/Manual_de_uso.md", "docs/Guia_IA.md", "sql/README.md",
                     "docs/PROMPT_IA_PLANTILLA.txt", "docs/PROMPT_IA_NUEVO_REPORTE.txt"):
            with self.subTest(path=name):
                self.assertIn(name, text)
                self.assertTrue((ROOT / name).is_file())

    def test_every_readme_is_markdown(self) -> None:
        for folder in ("", "sql", "fixtures/academico", "tools/doc_sources"):
            with self.subTest(folder=folder):
                self.assertTrue((ROOT / folder / "README.md").is_file())
        tracked = [path for path in ROOT.rglob("README*.docx")
                   if not {".git", ".venv", "tmp", "proyectos"} & set(path.relative_to(ROOT).parts)]
        self.assertEqual(tracked, [])

    def test_markdown_links_resolve(self) -> None:
        for path in (ROOT / "README.md", ROOT / "sql" / "README.md", ROOT / "fixtures" / "academico" / "README.md",
                     ROOT / "tools" / "doc_sources" / "README.md", MANUAL, ROOT / "docs" / "Guia_IA.md"):
            for target in re.findall(r"\]\(([^)\s]+)\)", path.read_text(encoding="utf-8")):
                if re.match(r"https?://|#", target):
                    continue
                with self.subTest(path=path.name, target=target):
                    self.assertTrue((path.parent / target.split("#")[0]).exists())


class TemplateTests(unittest.TestCase):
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
