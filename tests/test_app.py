from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import tempfile
import threading
import time
import unittest

from corporate_report_compiler.app.bridge import Api
from corporate_report_compiler.app.service import (
    ServiceError, Workbench, diagnostics_payload, editable_sql, find_projects,
)
from corporate_report_compiler.app.watcher import Coalescer, FileWatcher, signature
from corporate_report_compiler.compiler import CompilationResult
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.source_map import describe_origin
from corporate_report_compiler.versions import list_versions, save_version

ROOT = Path(__file__).resolve().parents[1]


def wait_for(condition, timeout: float = 60.0) -> None:
    deadline = time.monotonic() + timeout
    while not condition():
        if time.monotonic() > deadline:
            raise AssertionError("No terminó a tiempo.")
        time.sleep(0.05)


class AppTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        shutil.copytree(ROOT / "fixtures" / "academico", self.root / "demo",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)

    def tearDown(self) -> None:
        self._tmp.cleanup()


class ServiceTests(AppTestCase):
    def test_library_lists_projects_and_skips_versions_and_temporary_folders(self) -> None:
        save_version(self.root / "demo" / "cuenta_academica", "manual")
        (self.root / "_temporal" / "x" / "generado").mkdir(parents=True)
        (self.root / "_temporal" / "x" / "generado" / "x.report.json").write_text("{}", encoding="utf-8")
        ids = [project.id for project in find_projects(self.root)]
        self.assertEqual(ids, ["demo/cuenta_academica"])
        library = {item["id"]: item for item in self.bench.library()["projects"]}
        self.assertNotIn("mode", library["demo/cuenta_academica"])
        self.assertEqual(library["demo/cuenta_academica"]["state"], "new")
        self.assertTrue(library["demo/cuenta_academica"]["has_word"])

    def test_open_lists_only_the_sql_the_user_writes(self) -> None:
        details = self.bench.open("demo/cuenta_academica")
        names = [item["path"] for item in details["sql"]]
        self.assertIn("q_cuotas.sql", names)
        self.assertTrue(all(not name.startswith("rpt_") for name in names))
        self.assertEqual(details["docx_name"], "cuenta_academica.docx")
        self.assertEqual({path.name for path in self.bench.watched_files()},
                         {"cuenta_academica.docx", "cuenta_academica.report.json", *(Path(n).name for n in names)})
        with self.assertRaises(ServiceError):
            self.bench.open("no/existe")

    def test_compile_saves_a_valid_version_and_the_library_notices_later_changes(self) -> None:
        self.bench.open("demo/cuenta_academica")
        validated = self.bench.validate()
        self.assertTrue(validated["valid"], validated["items"])
        self.assertEqual(validated["project"], "demo/cuenta_academica")
        compiled = self.bench.compile()
        self.assertTrue(compiled["compiled"], compiled["items"])
        self.assertTrue(compiled["version"]["valid"])
        self.assertIn("apex_process.sql", " ".join(compiled["artifacts"]))
        self.assertIn("BEGIN", self.bench.process_text().upper())
        state = {item["id"]: item["state"] for item in self.bench.library()["projects"]}
        self.assertEqual(state["demo/cuenta_academica"], "valid")
        query = editable_sql(self.bench.current)[0]
        future = time.time() + 10
        os.utime(query, (future, future))
        state = {item["id"]: item["state"] for item in self.bench.library()["projects"]}
        self.assertEqual(state["demo/cuenta_academica"], "changed")

    def test_sql_is_saved_with_its_line_endings_and_detects_outside_changes(self) -> None:
        self.bench.open("demo/cuenta_academica")
        path = self.root / "demo" / "cuenta_academica" / "generado" / "q_caja.sql"
        path.write_bytes(path.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n"))
        opened = self.bench.read_sql("q_caja.sql")
        self.assertTrue(opened["crlf"])
        self.assertNotIn("\r", opened["text"])
        saved = self.bench.save_sql("q_caja.sql", opened["text"] + "-- nota\n", opened["stamp"])
        self.assertFalse(saved["conflict"])
        self.assertTrue(path.read_bytes().endswith(b"-- nota\r\n"))
        self.assertNotIn(b"\r\r", path.read_bytes())
        conflict = self.bench.save_sql("q_caja.sql", "select 1 from dual", opened["stamp"])
        self.assertTrue(conflict["conflict"])
        self.assertTrue(path.read_bytes().endswith(b"-- nota\r\n"))
        forced = self.bench.save_sql("q_caja.sql", "select 1 from dual", opened["stamp"], force=True)
        self.assertFalse(forced["conflict"])

    def test_only_editable_sql_of_the_open_project_can_be_read_or_written(self) -> None:
        self.bench.open("demo/cuenta_academica")
        for name in ("../cuenta_academica.docx", "../../otro/generado/q_otro.sql", "layout.json",
                     "../rpt_cuenta_academica.sql"):
            with self.assertRaises(ServiceError, msg=name):
                self.bench.read_sql(name)
            with self.assertRaises(ServiceError, msg=name):
                self.bench.save_sql(name, "x")

    def test_versions_can_be_saved_compared_and_restored(self) -> None:
        self.bench.open("demo/cuenta_academica")
        saved = self.bench.save_version("  antes del cambio ")
        self.assertEqual(saved["version"]["note"], "antes del cambio")
        text = self.bench.read_sql("q_caja.sql")
        self.bench.save_sql("q_caja.sql", text["text"] + "-- cambio\n")
        changes = self.bench.compare(saved["version"]["id"])["changes"]
        self.assertEqual([change["path"] for change in changes], ["generado/q_caja.sql"])
        self.assertIn("+-- cambio", self.bench.diff(saved["version"]["id"], "generado/q_caja.sql")["diff"])
        restored = self.bench.restore(saved["version"]["id"])
        self.assertEqual(restored["written"], ["generado/q_caja.sql"])
        self.assertEqual(self.bench.read_sql("q_caja.sql")["text"], text["text"])
        self.assertEqual(len(restored["versions"]), 2)

    def test_new_project_from_word_opens_it_and_refuses_a_bad_page(self) -> None:
        with self.assertRaises(ServiceError):
            self.bench.new_from_docx(str(ROOT / "templates" / "cuenta_academica_layout.docx"), "4x")
        source = Path(self._tmp.name) / "ventas.docx"
        shutil.copy2(ROOT / "templates" / "cuenta_academica_layout.docx", source)
        created = self.bench.new_from_docx(str(source), "42")
        self.assertTrue(created["created"], created["items"])
        self.assertEqual(created["project"]["id"], "P42 - ventas")          # la carpeta lleva la página
        self.assertEqual(self.bench.suggested_page(str(source)), "42")
        self.assertTrue(self.bench.replaced_by(str(source)))
        again = self.bench.new_from_docx(str(source), "42", replace=True)
        self.assertTrue(again["created"])
        self.assertEqual(again["project"]["id"], "P42 - ventas")            # la misma carpeta
        self.assertEqual(len(list_versions(self.root / "P42 - ventas")), 1)

    def test_sql_review_of_the_project_and_of_unsaved_text(self) -> None:
        from corporate_report_compiler import sql_review

        if not sql_review.available():
            self.skipTest("sqlfluff no está instalado")
        self.bench.open("demo/cuenta_academica")
        self.bench.validate()                                         # de aquí sale qué columnas usa el Word
        self.assertEqual(self.bench.review()["files"], [])
        text = self.bench.read_sql("q_alumno.sql")["text"]
        live = self.bench.review_sql("q_alumno.sql", text.replace("a.nombre,", "a.nombre_completo,"))
        self.assertEqual([issue["code"] for issue in live["issues"]], ["SQL-REV-010"])
        typo = self.bench.review_sql("q_alumno.sql", text.replace("  from ", "  frmo "))["issues"]
        self.assertEqual(typo[0]["suggestion"], "¿Quiso decir FROM?")
        self.bench.save_sql("q_alumno.sql", text.replace("  from ", "  frmo "))
        review = self.bench.review()
        self.assertEqual((review["errors"], review["files"][0]["path"]), (1, "q_alumno.sql"))
        with self.assertRaises(ServiceError):
            self.bench.review_sql("../../otro.sql", "select 1 from dual")

    def test_preview_comes_from_the_last_valid_layout(self) -> None:
        shutil.copytree(self.root / "demo" / "cuenta_academica", self.root / "demo" / "otro")
        self.bench.open("demo/cuenta_academica")
        page = self.bench.preview("normal")                          # sin validar todavía: valida primero
        self.assertEqual((page["project"], page["mode"], page["stale"]), ("demo/cuenta_academica", "normal", False))
        self.assertIn("ESTADO DE CUENTA DEL ALUMNO", page["html"])
        sheet = self.bench.validate()["page"]                          # la hoja que se dibuja en el encabezado
        self.assertEqual((sheet["name"], sheet["landscape"]), ("A4", False))
        self.assertIn("estrés", self.bench.preview("estres")["html"].lower())
        broken = (self.root / "demo" / "cuenta_academica" / "cuenta_academica.docx")
        broken.write_bytes(b"no es un docx")
        self.bench.validate()
        stale = self.bench.preview("normal")
        self.assertTrue(stale["stale"])                               # se sigue viendo la última correcta
        self.assertIn("ESTADO DE CUENTA DEL ALUMNO", stale["html"])
        with self.assertRaises(ServiceError):
            self.bench.preview("otro")
        self.bench.open("demo/otro")
        self.assertEqual(self.bench.preview("normal")["project"], "demo/otro")

    def test_base_version_of_migrated_sql(self) -> None:
        from corporate_report_compiler.studio import create_from_rdf

        created = create_from_rdf(ROOT / "tests" / "fixtures" / "reports_demo.xml", self.root)
        project_id = Path(created["project"]).parent.parent.relative_to(self.root).as_posix()
        details = self.bench.open(project_id)
        self.assertIsNotNone(details["base"])
        name = details["sql"][0]["path"]
        self.assertIn(name, details["base"]["files"])
        text = self.bench.read_sql(name)["text"]
        self.bench.save_sql(name, text + "-- mío\n")
        self.assertIn("+-- mío", self.bench.diff_base(name)["diff"])
        self.assertEqual([change["path"] for change in self.bench.compare_base()["changes"]], [f"generado/{name}"])
        restored = self.bench.restore_base(name)
        self.assertEqual(restored["written"], [name])
        self.assertEqual(self.bench.read_sql(name)["text"], text)
        with self.assertRaises(ServiceError):
            self.bench.diff_base("../../otro.sql")
        shutil.rmtree(self.root / project_id / ".versiones" / "base")      # migrado antes de existir la base
        rebuilt = self.bench.open(project_id)["base"]
        self.assertIn("reconstruido", rebuilt["reason"])
        self.assertIn(name, rebuilt["files"])

    def test_projects_not_migrated_from_reports_have_no_base(self) -> None:
        self.assertIsNone(self.bench.open("demo/cuenta_academica")["base"])
        self.assertFalse((self.root / "demo" / "cuenta_academica" / ".versiones").exists())

    def test_diagnostics_carry_their_place_and_the_safe_fix(self) -> None:
        diagnostics = Diagnostics()
        diagnostics.error("LAYOUT-TOKEN-005", "SUM en la fila de detalle.", location="r.docx",
                          origin={"part": "body", "table": 2, "row": 3, "cell": 1, "text": "S/. {{SUM:Q.MONTO}}"})
        diagnostics.marker_issues.append({"code": "LAYOUT-TOKEN-005", "message": "SUM en la fila de detalle.",
                                          "location": "r.docx", "written": "{{SUM:Q.MONTO}}",
                                          "fix": "{{COLUMN:Q.MONTO}}", "part": "document", "paragraph": 7})
        diagnostics.error("SQL-001", "Consulta inválida.", origin={"file": "q_a.sql"})
        payload = diagnostics_payload(CompilationResult(Path("x.report.json"), diagnostics))
        first, second = sorted(payload["items"], key=lambda item: item["code"])
        self.assertEqual(first["where"], "Word · Cuerpo · tabla 2, fila 3, celda 1 · «S/. {{SUM:Q.MONTO}}»")
        self.assertEqual((first["written"], first["fix"]), ("{{SUM:Q.MONTO}}", "{{COLUMN:Q.MONTO}}"))
        self.assertEqual(second["where"], "SQL · q_a.sql")
        self.assertNotIn("fix", second)

    def test_describe_origin(self) -> None:
        self.assertEqual(describe_origin(None), "")
        self.assertEqual(describe_origin({"part": "header", "paragraph": 2, "text": "Título"}),
                         "Word · Encabezado · «Título»")
        self.assertEqual(describe_origin({"file": "C:\\p\\generado\\q_b.sql"}), "SQL · q_b.sql")


class WatcherTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.file = Path(self._tmp.name) / "plantilla.docx"
        self.file.write_bytes(b"uno")
        self.seen: list[list[Path]] = []
        self.watcher = FileWatcher(lambda: [self.file], self.seen.append, settle=2)

    def tearDown(self) -> None:
        self.watcher.stop()
        self._tmp.cleanup()

    def touch(self, content: bytes) -> None:
        self.file.write_bytes(content)
        stamp = time.time() + len(self.seen) + len(content)
        os.utime(self.file, (stamp, stamp))

    def test_a_change_is_reported_once_after_the_file_settles(self) -> None:
        self.assertEqual(self.watcher.check(), [])
        self.touch(b"dos")
        self.assertEqual(self.watcher.check(), [])           # recién cambió: puede seguir escribiéndose
        self.assertEqual(self.watcher.check(), [self.file])
        self.assertEqual(self.watcher.check(), [])
        self.assertEqual(self.seen, [[self.file]])

    def test_a_file_that_keeps_changing_or_disappears_while_saving_waits(self) -> None:
        self.touch(b"a")
        self.watcher.check()
        self.touch(b"ab")
        self.assertEqual(self.watcher.check(), [])           # cambió otra vez: vuelve a esperar
        self.file.unlink()                                   # Word reemplaza el archivo al guardar
        self.assertEqual(self.watcher.check(), [])
        self.assertEqual(self.watcher.check(), [])
        self.touch(b"abc")
        self.watcher.check()
        self.assertEqual(self.watcher.check(), [self.file])

    def test_rebase_accepts_own_changes_silently(self) -> None:
        self.touch(b"guardado desde la ventana")
        self.watcher.rebase()
        self.assertEqual(self.watcher.check(), [])
        self.assertEqual(self.watcher.check(), [])
        self.assertEqual(self.seen, [])

    def test_accepting_highlight_save_preserves_a_concurrent_sql_change(self) -> None:
        sql = self.file.with_suffix(".sql")
        sql.write_text("select 1 from dual", encoding="utf-8")
        watcher = FileWatcher(lambda: [self.file, sql], self.seen.append, settle=1)
        self.touch(b"guardado por la persona")
        self.assertEqual(watcher.check(), [self.file])
        self.touch(b"guardado con colores")
        sql.write_text("select 22 from dual", encoding="utf-8")
        watcher.accept_saved(self.file, signature(self.file))
        self.assertEqual(watcher.check(), [sql])
        self.assertEqual(watcher.check(), [])


class CoalescerTests(unittest.TestCase):
    def test_requests_while_running_collapse_into_one_more_run(self) -> None:
        gate, runs, results = threading.Event(), [], []

        def task():
            runs.append(len(runs))
            gate.wait(5)
            return len(runs)

        coalescer = Coalescer(task, results.append)
        coalescer.request()
        wait_for(lambda: runs)
        for _ in range(5):
            coalescer.request()
        gate.set()
        wait_for(lambda: results)
        wait_for(lambda: not coalescer.running)
        self.assertEqual(len(runs), 2)
        self.assertEqual(results, [2])                       # solo se informa el último resultado

    def test_a_failing_task_is_reported_as_its_exception(self) -> None:
        results = []
        coalescer = Coalescer(lambda: 1 / 0, results.append)
        coalescer.request()
        wait_for(lambda: results)
        self.assertIsInstance(results[0], ZeroDivisionError)


class FakeWindow:
    def __init__(self) -> None:
        self.events: list[dict] = []
        self.destroyed = threading.Event()

    def destroy(self) -> None:
        self.destroyed.set()

    def evaluate_js(self, script: str) -> None:
        prefix = "window.app && window.app.receive("
        assert script.startswith(prefix) and script.endswith(")")
        self.events.append(json.loads(script[len(prefix):-1]))


class ApiTests(AppTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.api = Api(self.bench)
        self.window = FakeWindow()
        self.api._attach(self.window)

    def tearDown(self) -> None:
        self.api._unwatch()
        wait_for(lambda: not self.api._validation.running and not self.api._review.running)   # nada leyendo la carpeta
        super().tearDown()

    def events(self, kind: str) -> list[dict]:
        return [event for event in self.window.events if event["type"] == kind]

    def test_page_errors_come_back_as_messages(self) -> None:
        self.assertIn("No existe el proyecto", self.api.open_project("nada")["error"])
        self.assertIn("Abra un proyecto", self.api.read_sql("q.sql")["error"])

    def test_saving_sql_or_the_word_revalidates_in_the_background(self) -> None:
        details = self.api.open_project("demo/cuenta_academica")
        self.assertEqual(details["id"], "demo/cuenta_academica")
        self.api.validate()
        wait_for(lambda: self.events("validated"))
        self.assertTrue(self.events("validated")[0]["result"]["valid"])
        self.assertEqual(self.events("validating")[0]["project"], "demo/cuenta_academica")

        sql = self.api.read_sql("q_caja.sql")
        self.api.save_sql("q_caja.sql", sql["text"] + "\n-- revisado\n", sql["stamp"])
        wait_for(lambda: len(self.events("validated")) == 2)
        self.assertEqual(self.events("changed"), [])         # lo guardó la ventana: no es un cambio externo

        self.api._watcher.interval = 0.05
        docx = self.root / "demo" / "cuenta_academica" / "cuenta_academica.docx"
        stamp = time.time() + 30
        os.utime(docx, (stamp, stamp))                       # como si Word lo guardara
        wait_for(lambda: self.events("changed"))
        self.assertEqual(self.events("changed")[0]["files"], ["cuenta_academica.docx"])
        self.assertTrue(self.events("changed")[0]["word"])
        wait_for(lambda: len(self.events("validated")) == 3)

    def test_the_sql_review_follows_each_validation(self) -> None:
        self.api.open_project("demo/cuenta_academica")
        self.api.validate()
        wait_for(lambda: self.events("reviewed"))
        reviewed = self.events("reviewed")[-1]
        self.assertEqual(reviewed["project"], "demo/cuenta_academica")
        self.assertIn("available", reviewed["result"])
        self.assertIn("issues", self.api.review_sql("q_alumno.sql", "select 1 from dual"))

    def test_the_big_preview_window_follows_each_validation(self) -> None:
        class PreviewWindow:
            pages: list[str] = []

            def load_html(self, page: str) -> None:
                self.pages.append(page)

            def destroy(self) -> None:
                self.pages.append("cerrada")

        self.api.open_project("demo/cuenta_academica")
        self.assertIn("<html", self.api.preview("estres")["html"])
        self.assertIn("desconocido", self.api.preview("otro")["error"])
        big = PreviewWindow()
        self.api._preview_window, self.api._preview_mode = big, "extremo"
        self.api.validate()
        wait_for(lambda: big.pages)
        self.assertIn("Extremo", big.pages[0])
        self.api._close_preview()
        self.assertEqual((big.pages[-1], self.api._preview_window), ("cerrada", None))

    def test_closing_with_unsaved_sql_asks_the_page_first(self) -> None:
        self.assertTrue(self.api._closing())                       # nada sin guardar: cierra
        self.api.set_unsaved("q_caja.sql")
        self.assertFalse(self.api._closing())                      # cancela y pregunta en la página
        wait_for(lambda: self.events("closing"))
        self.assertEqual(self.events("closing")[0]["file"], "q_caja.sql")
        self.api.close_window()                                    # la página resolvió: cerrar de verdad
        self.assertTrue(self.window.destroyed.wait(5))
        self.assertTrue(self.api._closing())

    def test_compile_and_restore_go_through_the_api(self) -> None:
        self.api.open_project("demo/cuenta_academica")
        compiled = self.api.compile()
        self.assertTrue(compiled["compiled"], compiled)
        versions = self.api.versions()["versions"]
        self.assertEqual(len(versions), 1)
        restored = self.api.restore(versions[0]["id"])
        self.assertEqual(restored["written"], [])
        self.assertIn("sql", restored["details"])


if __name__ == "__main__":
    unittest.main()


class DemoLibraryTests(unittest.TestCase):
    """El ejemplo de referencia siempre aparece en la biblioteca real, como copia de trabajo."""

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        self.root.mkdir()

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_demo_is_copied_once_and_flagged(self) -> None:
        workbench = Workbench(self.root, demo=True)
        projects = workbench.library()["projects"]
        self.assertEqual([item["id"] for item in projects if item["demo"]], ["demo/cuenta_academica"])
        note = self.root / "demo" / "cuenta_academica" / "nota.txt"
        note.write_text("cambio del usuario", encoding="utf-8")
        workbench.library()                                   # no se vuelve a copiar encima
        self.assertTrue(note.exists())
        self.assertFalse((self.root / "demo" / "cuenta_academica" / ".versiones").exists())

    def test_demo_is_recreated_if_deleted(self) -> None:
        workbench = Workbench(self.root, demo=True)
        workbench.library()
        shutil.rmtree(self.root / "demo")
        self.assertTrue(any(item["demo"] for item in workbench.library()["projects"]))

    def test_an_untouched_copy_of_an_older_demo_is_renewed(self) -> None:
        from corporate_report_compiler.app.service import DEMO_MARK, demo_fingerprint

        Workbench(self.root, demo=True).library()
        folder = self.root / "demo" / "cuenta_academica"
        query = folder / "generado" / "q_caja.sql"
        query.write_text("-- versión anterior de la demo\nselect 1 from dual\n", encoding="utf-8")
        (folder / DEMO_MARK).write_text(demo_fingerprint(folder), encoding="utf-8")    # se copió así
        Workbench(self.root, demo=True).library()
        self.assertNotIn("versión anterior", query.read_text(encoding="utf-8"))

    def test_a_demo_changed_by_the_user_is_kept(self) -> None:
        Workbench(self.root, demo=True).library()
        query = self.root / "demo" / "cuenta_academica" / "generado" / "q_caja.sql"
        query.write_text("-- mi cambio\nselect 1 from dual\n", encoding="utf-8")
        Workbench(self.root, demo=True).library()
        self.assertIn("mi cambio", query.read_text(encoding="utf-8"))

    def test_other_roots_do_not_get_the_demo(self) -> None:
        self.assertEqual(Workbench(self.root).library()["projects"], [])
