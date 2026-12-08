from __future__ import annotations

import os
from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn

from corporate_report_compiler.app.service import ServiceError, Workbench
from corporate_report_compiler.app.word_link import WordError, WordLink, _shorter, search_target
from corporate_report_compiler.source_map import SourceLocator

ROOT = Path(__file__).resolve().parents[1]


class FakeWord:
    """Lo que recibe Word, sin Word."""

    def __init__(self) -> None:
        self.calls: list[tuple] = []
        self.fail: str | None = None

    def _record(self, *call):
        if self.fail:
            raise WordError(self.fail)
        self.calls.append(call)
        return {"ok": True}

    def go_to(self, path, origin, text, skip=0):
        return self._record("go_to", Path(path).name, origin, text, skip)

    def insert_text(self, path, text):
        return self._record("insert_text", Path(path).name, text)

    def cursor_zone(self, path):
        if self.fail:
            raise WordError(self.fail)
        return {"zone": "table"}

    def insert_file(self, path, source):
        names = [t for t in Document(str(source)).element.body.iter(qn("w:t"))]
        return self._record("insert_file", Path(path).name, "".join(node.text or "" for node in names))


class SearchTargetTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.docx = Path(self._tmp.name) / "prueba.docx"
        document = Document()
        document.add_paragraph("Total general")
        document.add_paragraph("Otro párrafo")
        document.add_paragraph("Total general")                        # el mismo texto, más abajo
        run = document.add_paragraph("Nombre").add_run()
        run.add_tab()
        run.add_text("{{FIELD:Q.NOMBRE}}")
        document.save(str(self.docx))

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_repeated_text_is_found_by_its_occurrence(self) -> None:
        self.assertEqual(search_target(self.docx, {"part": "body", "paragraph": 0}), ("Total general", 0))
        self.assertEqual(search_target(self.docx, {"part": "body", "paragraph": 2}), ("Total general", 1))

    def test_the_search_stops_at_a_tab(self) -> None:
        self.assertEqual(search_target(self.docx, {"part": "body", "paragraph": 3}), ("Nombre", 0))

    def test_header_and_unknown_places_use_the_text(self) -> None:
        self.assertEqual(search_target(self.docx, {"part": "header", "paragraph": 2, "text": "Página {{PAGE}}"}),
                         ("Página {{PAGE}}", 0))
        self.assertEqual(search_target(self.docx, {"part": "body", "paragraph": 99}), (None, 0))
        self.assertEqual(search_target(self.docx, {"part": "body", "text": "Algo largo..."}), ("Algo largo", 0))

    def test_header_text_keeps_its_spaces(self) -> None:
        # El origen abrevia los espacios («MES {{FIELD:MES}} DE»); Word busca el texto tal como está.
        document = Document(str(self.docx))
        document.sections[0].header.paragraphs[0].text = "MES   {{FIELD:MES}}   DE"
        document.save(str(self.docx))
        origin = SourceLocator().locate(Document(str(self.docx)).sections[0].header.paragraphs[0]._p)
        self.assertEqual(origin["text"], "MES {{FIELD:MES}} DE")
        self.assertEqual(search_target(self.docx, origin), ("MES   {{FIELD:MES}}   DE", 0))

    def test_shorter_searches_when_the_word_changed(self) -> None:
        self.assertEqual(_shorter("MES   {{FIELD:MES}}   DE"), ["{{FIELD:MES}}"])
        self.assertIn("Total cuenta", _shorter("Total cuenta del periodo {{SUM:Q.MONTO}} y mucho texto más largo"))


class ServiceWordTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        shutil.copytree(ROOT / "fixtures" / "academico", self.root / "demo",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)
        self.word = FakeWord()
        self.bench.word = self.word
        self.bench.open("demo/cuenta_academica")

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_palette_lists_the_markers_and_the_columns_of_each_query(self) -> None:
        palette = self.bench.marker_palette()
        kinds = {spec["kind"] for spec in palette["catalog"]}
        self.assertTrue({"COLUMN", "SUM", "GROUP", "KEEP"} <= kinds)
        self.assertIn("NOMBRE", palette["queries"]["ALUMNO"])

    def test_marker_text_follows_the_marker_rules(self) -> None:
        text = self.bench.marker_text
        self.assertEqual(text("SUM", "ALUMNO", "COSTO_PROGRAMA", "999,990.00"), "{{SUM:ALUMNO.COSTO_PROGRAMA|999,990.00}}")
        self.assertEqual(text("PAGE"), "{{PAGE}}")
        self.assertEqual(text("PAGE", mask="99"), "{{PAGE}}")                 # PAGE no lleva formato
        self.assertEqual(text("TABLE_HEADER", "ALUMNO"), "{{TABLE_HEADER:ALUMNO}}")
        self.assertEqual(text("LABEL_IF", "ALUMNO", "SEDE"), "{{LABEL_IF:ALUMNO.SEDE|Rótulo:}}")
        self.assertEqual(text("GROUP_END_BREAK", "ALUMNO", "SEDE"), "{{GROUP_END_BREAK:ALUMNO.SEDE}}")
        self.assertEqual(text("COLUMNS"), "{{COLUMNS:80,80|6}}")              # se completa a mano
        with self.assertRaises(ServiceError):
            text("COLUMN", "ALUMNO")
        with self.assertRaises(ServiceError):
            text("NADA")

    def test_insert_marker_and_go_to_a_problem(self) -> None:
        self.bench.word_insert_marker("COLUMN", "ALUMNO", "NOMBRE")
        self.assertEqual(self.word.calls[-1], ("insert_text", "cuenta_academica.docx", "{{COLUMN:ALUMNO.NOMBRE}}"))
        docx = self.root / "demo" / "cuenta_academica" / "cuenta_academica.docx"
        paragraph = next(p for p in Document(str(docx)).element.body.iter(qn("w:p"))
                         if "".join(t.text or "" for t in p.iter(qn("w:t"))).strip())
        origin = SourceLocator().locate(paragraph)
        self.bench.word_go(origin)
        call = self.word.calls[-1]
        self.assertEqual((call[0], call[1], call[2]), ("go_to", "cuenta_academica.docx", origin))
        self.assertTrue(call[3])
        with self.assertRaises(ServiceError):
            self.bench.word_go({"file": "q_alumno.sql"})                      # un problema del SQL: no está en Word
        self.word.fail = "Haga clic en cuenta_academica.docx donde quiere insertar y vuelva a intentarlo."
        with self.assertRaises(ServiceError) as raised:
            self.bench.word_insert_marker("PAGE")
        self.assertIn("Haga clic", str(raised.exception))

    def test_block_is_a_studio_table_of_the_query(self) -> None:
        self.bench.word_insert_block("CAJA", group="ANIO", totals=True)
        call = self.word.calls[-1]
        self.assertEqual(call[0], "insert_file")
        self.assertIn("{{GROUP:CAJA.ANIO}}", call[2])
        self.assertIn("{{COLUMN:CAJA.PENSION}}", call[2])
        self.assertIn("{{SUM:CAJA.TOTAL}}", call[2])
        self.assertNotIn("{{COLUMN:CAJA.ANIO}}", call[2])                     # la columna del grupo va en el título
        with self.assertRaises(ServiceError):
            self.bench.word_insert_block("CAJA", group="NO_EXISTE")
        with self.assertRaises(ServiceError):
            self.bench.word_insert_block("NO_EXISTE")


class ComDocument:
    def __init__(self, path: Path, saved: bool) -> None:
        self.FullName, self.Saved, self.closed = str(path), saved, None

    def Save(self) -> None:
        self.Saved = True

    def Close(self, option) -> None:
        self.closed = option


class ComDocuments:
    def __init__(self, documents) -> None:
        self.items = documents

    @property
    def Count(self) -> int:
        return len(self.items)

    def __call__(self, number):
        return self.items[number - 1]


class ComWord:
    def __init__(self, *documents) -> None:
        self.Documents = ComDocuments(list(documents))


class WordStateTests(unittest.TestCase):
    """Saber si el Word del proyecto está abierto y sin guardar, guardarlo y cerrarlo, sin abrir Word."""

    def test_state_save_and_close(self) -> None:
        path = Path(tempfile.gettempdir()) / "proyecto.docx"
        other = ComDocument(Path(tempfile.gettempdir()) / "otro.docx", False)
        document = ComDocument(path, False)
        opened = []
        link = WordLink(connect=lambda: ComWord(other, document), opener=lambda *a: opened.append(a), same_thread=True)
        self.assertEqual(link.state(path), {"open": True, "unsaved": True})
        self.assertEqual(link.save(path), {"saved": True})
        self.assertEqual(link.state(path), {"open": True, "unsaved": False})
        self.assertFalse(other.Saved)                                   # el otro documento no se toca
        self.assertEqual(link.close(path, save=False), {"closed": True})
        self.assertEqual(document.closed, 0)
        closed = WordLink(connect=lambda: None, opener=lambda *a: opened.append(a), same_thread=True)
        self.assertEqual(closed.state(path), {"open": False, "unsaved": False})     # Word cerrado
        self.assertEqual(closed.close(path, save=True), {"closed": False})
        self.assertEqual(opened, [])                                    # nunca abre Word para preguntar


@unittest.skipUnless(os.environ.get("RUN_WORD_TESTS") == "1", "Prueba con Word real: RUN_WORD_TESTS=1")
class RealWordTests(unittest.TestCase):
    """Abre un Word oculto aparte (no toca el que esté usando la persona)."""

    def test_group_highlights_save_once_and_keep_other_markers_uncolored(self) -> None:
        import pythoncom
        import win32com.client

        from corporate_report_compiler.app.watcher import signature
        from corporate_report_compiler.app.word_link import GROUP_COLORS, GROUP_ERROR_COLOR
        from corporate_report_compiler.diagnostics import Diagnostics
        from corporate_report_compiler.layout_reader import read_layout_template

        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        try:
            with tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / "grupos.docx"
                source = Document()
                opening = source.add_table(rows=5, cols=1)
                samples = ["{{GROUP_REPEAT:Q.A}}", "{{GROUP:Q.B}}", "{{COLUMN:Q.V}}",
                           "{{GROUP_END_NO_BREAK:Q.B}}", "{{GROUP_END_BREAK:Q.A}}"]
                for index, text in enumerate(samples):
                    opening.cell(index, 0).text = text
                wrong = "{{GROUP_END_NO_BREAK:Q.C}}"
                source.add_paragraph(wrong)
                source.save(path)
                diagnostics = Diagnostics()
                read_layout_template(path, diagnostics)
                link = WordLink(connect=lambda: app, same_thread=True)
                document = app.Documents.Open(str(path))
                saved = link.highlight_groups(path, diagnostics.group_levels, signature(path))
                self.assertIsNotNone(saved)
                expected = [GROUP_COLORS[0], GROUP_COLORS[1], 0, GROUP_COLORS[1], GROUP_COLORS[0], GROUP_ERROR_COLOR]
                actual = [link._find(document.Content, text, 0).HighlightColorIndex for text in [*samples, wrong]]
                self.assertEqual(actual, expected)
                self.assertIsNone(link.highlight_groups(path, diagnostics.group_levels, saved))
                self.assertEqual(signature(path), saved)
                document.Close(0)
        finally:
            app.Quit(0)

    def test_go_to_every_paragraph_and_insert(self) -> None:
        import pythoncom
        import win32com.client

        import corporate_report_compiler.app.word_link as word_link

        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        original = word_link._foreground
        word_link._foreground = lambda window, application: None
        try:
            with tempfile.TemporaryDirectory() as folder:
                docx = Path(folder) / "cuenta_academica.docx"
                shutil.copy(ROOT / "fixtures" / "academico" / "cuenta_academica" / "cuenta_academica.docx", docx)
                document = app.Documents.Open(str(docx))
                link = WordLink(connect=lambda: app, same_thread=True)
                locator = SourceLocator()
                body = Document(str(docx)).element.body
                origins = [o for o in (locator.locate(p) for p in body.iter(qn("w:p"))) if o and o.get("text")]
                for origin in origins[:40]:
                    text, skip = search_target(docx, origin)
                    link.go_to(docx, origin, text, skip)
                    self.assertIn(" ".join((text or "").split())[:20], " ".join(app.Selection.Range.Text.split()))
                tables = list(body.iter(qn("w:tbl")))
                for element in tables[:2] + [row for row in tables[0] if row.tag == qn("w:tr")][:2]:
                    origin = locator.locate(element)                     # avisos de una fila o tabla entera
                    self.assertIn(link.go_to(docx, origin, *search_target(docx, origin))["found"], {"row", "table"})
                origin = origins[5]
                text, skip = search_target(docx, origin)
                document.Content.Find.Execute(FindText=text, ReplaceWith=text[:3] + "XX" + text[3:], Replace=1)
                self.assertIn(link.go_to(docx, origin, text, skip)["found"], {"approx", "text"})   # Word sin guardar
                document.Undo()
                end = document.Content
                end.Collapse(0)
                end.Select()
                self.assertEqual(link.state(docx), {"open": True, "unsaved": False})
                link.insert_text(docx, "{{PAGE}}")
                self.assertIn("{{PAGE}}", document.Content.Text)
                self.assertEqual(link.state(docx), {"open": True, "unsaved": True})    # el aviso al cerrar
                self.assertEqual(link.close(docx, save=False), {"closed": True})
                self.assertEqual(link.state(docx), {"open": False, "unsaved": False})
        finally:
            word_link._foreground = original
            app.Quit(0)


class Pywin32NamesTests(unittest.TestCase):
    """Las pruebas usan un Word falso: esto comprueba que cada función de pywin32 que llama el
    código existe de verdad (win32gui no tiene IsZoomed, por ejemplo)."""

    def test_every_pywin32_name_used_exists(self) -> None:
        import importlib
        import re

        try:
            modules = {name: importlib.import_module(name) for name in ("win32api", "win32con", "win32gui")}
        except ImportError:
            self.skipTest("pywin32 no está instalado")
        pattern = re.compile(r"\b(win32api|win32con|win32gui)\.([A-Za-z_][A-Za-z0-9_]*)")
        missing = set()
        for path in (ROOT / "src").rglob("*.py"):
            for module, name in pattern.findall(path.read_text(encoding="utf-8")):
                if not hasattr(modules[module], name):
                    missing.add(f"{path.name}: {module}.{name}")
        self.assertEqual(missing, set())


if __name__ == "__main__":
    unittest.main()
