from __future__ import annotations

import contextlib
import io
import json
from pathlib import Path
import shutil
import tempfile
import threading
import time
import unittest

from corporate_report_compiler.app.bridge import Api
from corporate_report_compiler.app.service import ServiceError, Workbench
from corporate_report_compiler.cli import main as cli_main
from corporate_report_compiler.project_names import (
    ProjectNameError, clean_description, find_folder, folder_name, parse_folder, rename_folder,
)
from corporate_report_compiler.workspace import folder_renames, import_docx

ROOT = Path(__file__).resolve().parents[1]
PLANTILLA = ROOT / "templates" / "cuenta_academica_layout.docx"


def declare_item(report: Path, item: str) -> None:
    """Declara un parámetro con su Page Item: de ahí sale la página del nombre de la carpeta."""

    raw = json.loads(Path(report).read_text(encoding="utf-8"))
    raw["parameters"] = [{"name": "P_COD", "item": item, "type": "VARCHAR2"}]
    Path(report).write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")


class NamesTests(unittest.TestCase):
    def test_the_name_has_page_code_and_an_optional_description(self) -> None:
        self.assertEqual(folder_name("EJ_MATERIALES", "39", "CONTROL DE MATERIALES"),
                         "P39 - EJ_MATERIALES - CONTROL DE MATERIALES")
        self.assertEqual(folder_name("EJ_MATERIALES", "39"), "P39 - EJ_MATERIALES")
        self.assertEqual(folder_name("EJ_MATERIALES", "XX", "Saldos"), "EJ_MATERIALES - Saldos")    # sin página todavía
        self.assertEqual(folder_name("EJ_MATERIALES", None, "  "), "EJ_MATERIALES")
        self.assertEqual(folder_name("EJ_MATERIALES", "P40", ""), "P40 - EJ_MATERIALES")

    def test_the_description_only_keeps_what_a_folder_name_allows(self) -> None:
        self.assertEqual(clean_description('Saldos: "A/B" <mes>?'), "Saldos A B mes")
        self.assertEqual(clean_description("Cierre mensual..."), "Cierre mensual")
        self.assertLessEqual(len(clean_description("X" * 300)), 80)

    def test_parse_starts_from_the_known_code(self) -> None:
        parsed = parse_folder("P39 - EJ_MATERIALES - SITUACIÓN DE SALDOS - 2026", "EJ_MATERIALES")
        self.assertEqual((parsed.page, parsed.description), ("39", "SITUACIÓN DE SALDOS - 2026"))
        self.assertEqual(parse_folder("EJ_INSUMOS - USO DE INSUMOS", "EJ_INSUMOS").description, "USO DE INSUMOS")
        self.assertEqual(parse_folder("P66 - EJ_INSUMOS", "EJ_INSUMOS").page, "66")
        self.assertEqual(parse_folder("A - B - C", "A - B").description, "C")      # código con « - »
        self.assertIsNone(parse_folder("EJ_INSUMOS0", "EJ_INSUMOS"))
        self.assertIsNone(parse_folder("otra carpeta", "EJ_INSUMOS"))
        self.assertIsNone(parse_folder("P39 - EJ_INSUMOS0", "EJ_INSUMOS"))


class FolderTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        self.root.mkdir()

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_find_folder_finds_the_report_with_or_without_page_and_description(self) -> None:
        self.assertEqual(find_folder(self.root, "EJ_INSUMOS"), self.root / "EJ_INSUMOS")      # todavía no existe
        (self.root / "EJ_INSUMOS0").mkdir()
        (self.root / "P66 - EJ_INSUMOS - USO DE INSUMOS").mkdir()
        self.assertEqual(find_folder(self.root, "EJ_INSUMOS"), self.root / "P66 - EJ_INSUMOS - USO DE INSUMOS")
        self.assertEqual(find_folder(self.root, "ej_insumos").name, "P66 - EJ_INSUMOS - USO DE INSUMOS")

    def test_rename_refuses_a_name_in_use(self) -> None:
        first, second = self.root / "A", self.root / "B"
        first.mkdir()
        second.mkdir()
        with self.assertRaises(ProjectNameError):
            rename_folder(first, "B")
        with self.assertRaises(ProjectNameError):
            rename_folder(first, "CON")
        self.assertEqual(rename_folder(first, "P1 - A"), self.root / "P1 - A")
        self.assertTrue((self.root / "P1 - A").is_dir())

    def test_loading_the_word_again_reuses_the_renamed_folder(self) -> None:
        source = Path(self._tmp.name) / "ventas.docx"
        shutil.copy2(PLANTILLA, source)
        first = import_docx(source, projects_root=self.root, page="42")
        self.assertTrue(first.written)
        renamed = rename_folder(first.paths.project_dir, "P42 - ventas - Ventas del mes")
        again = import_docx(source, projects_root=self.root, page="42", replace=True)
        self.assertTrue(again.written)
        self.assertEqual(again.paths.project_dir, renamed)
        self.assertEqual(sorted(path.name for path in self.root.iterdir()), ["P42 - ventas - Ventas del mes"])

    def test_folder_renames_and_the_command(self) -> None:
        source = Path(self._tmp.name) / "ventas.docx"
        shutil.copy2(PLANTILLA, source)
        loaded = import_docx(source, projects_root=self.root, page="42")
        declare_item(loaded.paths.project, "P42_COD")
        rename_folder(loaded.paths.project_dir, "ventas - Ventas del mes")
        pending = folder_renames(self.root)
        self.assertEqual([(folder.name, name) for folder, name in pending],
                         [("ventas - Ventas del mes", "P42 - ventas - Ventas del mes")])
        with contextlib.redirect_stdout(io.StringIO()) as listed:
            self.assertEqual(cli_main(["nombres", "--projects-dir", str(self.root)]), 0)
        self.assertIn("P42 - ventas - Ventas del mes", listed.getvalue())
        self.assertTrue((self.root / "ventas - Ventas del mes").is_dir())            # solo lista
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cli_main(["nombres", "--projects-dir", str(self.root), "--excluir", "VENTAS - Ventas del mes",
                                       "--aplicar"]), 0)
        self.assertTrue((self.root / "ventas - Ventas del mes").is_dir())            # excluida
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cli_main(["nombres", "--projects-dir", str(self.root), "--aplicar"]), 0)
        self.assertEqual(folder_renames(self.root), [])
        self.assertTrue((self.root / "P42 - ventas - Ventas del mes" / "generado" / "ventas.report.json").exists())


class WordStub:
    """El Word del proyecto, sin Word: abierto o no, con cambios sin guardar o no."""

    def __init__(self, open_: bool = False, unsaved: bool = False) -> None:
        self.open, self.unsaved = open_, unsaved
        self.calls: list[tuple] = []

    def state(self, path, *, timeout: float = 4):
        return {"open": self.open, "unsaved": self.unsaved}

    def save(self, path):
        self.calls.append(("save", Path(path).name))
        self.unsaved = False
        return {"saved": True}

    def close(self, path, *, save: bool):
        self.calls.append(("close", Path(path).name, save))
        self.open = self.unsaved = False
        return {"closed": True}


class ServiceNamingTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        self.root.mkdir()
        self.bench = Workbench(self.root)
        self.word = WordStub()
        self.bench.word = self.word
        self.source = Path(self._tmp.name) / "ventas.docx"
        shutil.copy2(PLANTILLA, self.source)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_a_new_project_gets_page_code_and_description_in_its_folder(self) -> None:
        created = self.bench.new_from_docx(str(self.source), "42", description="Ventas del mes")
        self.assertTrue(created["created"], created["items"])
        self.assertEqual(created["project"]["id"], "P42 - ventas - Ventas del mes")
        self.assertEqual((created["project"]["code"], created["project"]["page"], created["project"]["description"]),
                         ("ventas", "42", "Ventas del mes"))
        self.assertEqual(self.bench.suggested_description(str(self.source)), "Ventas del mes")
        again = self.bench.new_from_docx(str(self.source), "42", replace=True)          # se conserva la descripción
        self.assertEqual(again["project"]["id"], "P42 - ventas - Ventas del mes")
        item = self.bench.library()["projects"][0]
        self.assertEqual((item["page"], item["code"], item["description"], item["standard"]),
                         ("42", "ventas", "Ventas del mes", True))

    def test_without_description_or_page(self) -> None:
        self.assertEqual(self.bench.new_from_docx(str(self.source), "42", description="")["project"]["id"],
                         "P42 - ventas")
        shutil.rmtree(self.root / "P42 - ventas")
        self.assertEqual(self.bench.new_from_docx(str(self.source), "")["project"]["id"], "ventas")   # PXX: sin página

    def test_rename_closes_the_word_first_and_says_to_reopen_it(self) -> None:
        self.bench.new_from_docx(str(self.source), "42")
        self.assertEqual(self.bench.project_name("Ventas: del mes"), "P42 - ventas - Ventas del mes")
        self.word.open, self.word.unsaved = True, True
        renamed = self.bench.rename_project("Ventas del mes", close_word=True, save_word=True)
        self.assertEqual(self.word.calls, [("close", "ventas.docx", True)])
        self.assertEqual((renamed["renamed"], renamed["reopen"]), (True, True))
        self.assertEqual(renamed["details"]["id"], "P42 - ventas - Ventas del mes")
        self.assertEqual(self.bench.current.folder, self.root / "P42 - ventas - Ventas del mes")
        self.assertEqual(self.bench.rename_project("Ventas del mes")["renamed"], False)   # ya se llama así
        self.assertEqual(self.bench.rename_project("")["details"]["id"], "P42 - ventas")

    def test_rename_fails_with_a_message_when_the_folder_is_busy(self) -> None:
        self.bench.new_from_docx(str(self.source), "42")
        (self.root / "P42 - ventas - Otra").mkdir()
        with self.assertRaises(ServiceError) as raised:
            self.bench.rename_project("Otra")
        self.assertIn("Ya existe otra carpeta", str(raised.exception))

    def test_word_state_never_fails(self) -> None:
        self.bench.new_from_docx(str(self.source), "42")
        self.word.open, self.word.unsaved = True, True
        self.assertEqual(self.bench.word_state(), {"open": True, "unsaved": True, "name": "ventas.docx"})

        class Broken(WordStub):
            def state(self, path, *, timeout: float = 4):
                raise OSError("COM caído")

        self.bench.word = Broken()
        self.assertEqual(self.bench.word_state()["unsaved"], None)


class FakeWindow:
    def __init__(self) -> None:
        self.events: list[dict] = []
        self.destroyed = threading.Event()

    def destroy(self) -> None:
        self.destroyed.set()

    def evaluate_js(self, script: str) -> None:
        import json

        prefix = "window.app && window.app.receive("
        self.events.append(json.loads(script[len(prefix):-1]))


class ClosingTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        shutil.copytree(ROOT / "fixtures" / "academico", self.root / "demo",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)
        self.word = WordStub()
        self.bench.word = self.word
        self.api = Api(self.bench)
        self.window = FakeWindow()
        self.api._attach(self.window)
        self.api.open_project("demo/cuenta_academica")

    def tearDown(self) -> None:
        self.api._unwatch()
        deadline = time.monotonic() + 60
        while (self.api._validation.running or self.api._review.running) and time.monotonic() < deadline:
            time.sleep(0.05)
        self._tmp.cleanup()

    def closing_event(self) -> dict:
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            found = [event for event in self.window.events if event["type"] == "closing"]
            if found:
                return found[-1]
            time.sleep(0.02)
        raise AssertionError("La página no recibió el aviso de cierre.")

    def test_the_word_with_unsaved_changes_stops_the_closing(self) -> None:
        self.word.open = True
        self.assertTrue(self.api._closing())                          # abierto pero guardado: cierra
        self.word.unsaved = True
        self.assertFalse(self.api._closing())
        self.assertEqual(self.closing_event(), {"type": "closing", "file": None, "word": "cuenta_academica.docx"})
        self.assertEqual(self.api.word_save(), {"saved": True})
        self.api.close_window()
        self.assertTrue(self.window.destroyed.wait(5))
        self.assertTrue(self.api._closing())

    def test_sql_and_word_together(self) -> None:
        self.word.open = self.word.unsaved = True
        self.api.set_unsaved("q_alumno.sql")
        self.assertFalse(self.api._closing())
        self.assertEqual(self.closing_event()["file"], "q_alumno.sql")
        self.assertEqual(self.closing_event()["word"], "cuenta_academica.docx")

    def test_rename_through_the_api_keeps_watching_the_new_folder(self) -> None:
        reopened = []
        self.bench.open_word = lambda opener=None: reopened.append(self.bench.current.docx.name)
        result = self.api.rename_project("Estado de cuenta")
        self.assertTrue(result["renamed"], result)
        self.assertTrue(result["details"]["id"].startswith("demo/"))
        self.assertIn("cuenta_academica - Estado de cuenta", result["details"]["id"])
        self.assertIsNotNone(self.api._watcher)
        self.assertEqual(reopened, [])                                # el Word no estaba abierto
        self.word.open = True
        again = self.api.rename_project("", True, False)
        self.assertTrue(again["reopen"])
        self.assertEqual(reopened, ["cuenta_academica.docx"])


if __name__ == "__main__":
    unittest.main()
