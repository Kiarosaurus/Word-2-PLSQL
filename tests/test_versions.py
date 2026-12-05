from __future__ import annotations

from datetime import datetime, timedelta
import json
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from docx import Document

from corporate_report_compiler import versions
from corporate_report_compiler.versions import (
    MAX_VERSIONS, VersionError, compare_version, fingerprint, is_generated, list_versions, project_files,
    project_folder, record_compilation, restore_version, save_version, text_diff, update_note,
)

T0 = datetime(2026, 12, 5, 10, 0, 0)
GENERATED_HEADER = "-- Generado por apex-word-report-compiler 1.0.0\n"


class VersionsTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self._tmp.name) / "proyectos" / "boleta"
        self.generated = self.folder / "generado"
        self.generated.mkdir(parents=True)
        document = Document()
        document.add_paragraph("Boleta {{FIELD:Q.NRO}}")
        document.save(str(self.folder / "boleta.docx"))
        self.project = self.generated / "boleta.report.json"
        self.project.write_text(json.dumps({"name": "boleta"}), encoding="utf-8")
        self.query = self.generated / "q_q.sql"
        self.query.write_text("select 1 nro from dual\n", encoding="utf-8")
        (self.generated / "layout.json").write_text("{}", encoding="utf-8")
        self.package = self.generated / "rpt_boleta.sql"
        self.package.write_text(GENERATED_HEADER + "create or replace package rpt_boleta is end;\n", encoding="utf-8")

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def at(self, minutes: int) -> datetime:
        return T0 + timedelta(minutes=minutes)

    def test_project_files_skip_versions_backups_and_word_lock_files(self) -> None:
        save_version(self.folder, "manual", now=self.at(0))
        (self.generated / "q_q.sql.bak").write_text("viejo", encoding="utf-8")
        (self.folder / "~$boleta.docx").write_bytes(b"lock")
        (self.folder / ".generado-abcd1234").mkdir()
        (self.folder / ".generado-abcd1234" / "x.sql").write_text("x", encoding="utf-8")
        names = sorted(path.relative_to(self.folder).as_posix() for path in project_files(self.folder))
        self.assertEqual(names, ["boleta.docx", "generado/boleta.report.json", "generado/layout.json",
                                 "generado/q_q.sql", "generado/rpt_boleta.sql"])

    def test_project_folder_from_folder_report_json_or_word(self) -> None:
        for path in (self.folder, self.project, self.folder / "boleta.docx"):
            self.assertEqual(project_folder(path), self.folder.resolve())
        self.assertIsNone(project_folder(Path(self._tmp.name)))

    def test_generated_files_do_not_change_the_fingerprint(self) -> None:
        self.assertTrue(is_generated(self.package) and is_generated(self.generated / "layout.json"))
        self.assertFalse(is_generated(self.query) or is_generated(self.project))
        before = fingerprint(self.folder)
        self.package.write_text(GENERATED_HEADER + "-- otra compilación\n", encoding="utf-8")
        (self.generated / "layout.json").write_text('{"x": 1}', encoding="utf-8")
        self.assertEqual(fingerprint(self.folder), before)
        self.query.write_text("select 2 nro from dual\n", encoding="utf-8")
        self.assertNotEqual(fingerprint(self.folder), before)

    def test_same_sources_update_the_latest_version_instead_of_adding_one(self) -> None:
        first = save_version(self.project, "antes de actualizar el Word", now=self.at(0))
        self.package.write_text(GENERATED_HEADER + "-- recompilado\n", encoding="utf-8")
        again = save_version(self.project, "compilación válida", valid=True, now=self.at(1))
        self.assertEqual(again.id, first.id)
        self.assertTrue(again.valid)
        self.assertEqual(again.reason, "compilación válida")
        self.assertIn("recompilado", again.file("generado/rpt_boleta.sql").read_text(encoding="utf-8"))
        self.assertEqual(len(list_versions(self.folder)), 1)

    def test_keeps_three_versions_but_never_drops_the_latest_valid_one(self) -> None:
        valid = save_version(self.folder, "compilación válida", valid=True, now=self.at(0))
        for minute in range(1, 5):
            self.query.write_text(f"select {minute} nro from dual\n", encoding="utf-8")
            save_version(self.folder, f"cambio {minute}", now=self.at(minute))
        kept = list_versions(self.folder)
        self.assertEqual(len(kept), MAX_VERSIONS)
        self.assertEqual([version.reason for version in kept], ["cambio 4", "cambio 3", "compilación válida"])
        self.assertIn(valid.id, {version.id for version in kept})

    def test_restore_brings_back_the_whole_project_and_saves_the_current_state(self) -> None:
        old = save_version(self.folder, "manual", note="antes del cambio", now=self.at(0))
        self.query.write_text("select 99 nro from dual\n", encoding="utf-8")
        (self.generated / "q_nueva.sql").write_text("select 1 from dual\n", encoding="utf-8")
        mine = self.folder / "diagnostico.sql"
        mine.write_text("-- mío\n", encoding="utf-8")

        result = restore_version(self.folder, old.id)

        self.assertIsNone(result.error)
        self.assertEqual(self.query.read_text(encoding="utf-8"), "select 1 nro from dual\n")
        self.assertFalse((self.generated / "q_nueva.sql").exists())          # de generado/: no estaba en la versión
        self.assertTrue(mine.exists())                                         # archivo propio fuera de generado/
        self.assertEqual(result.written, ["generado/q_q.sql"])
        self.assertEqual(result.removed, ["generado/q_nueva.sql"])
        self.assertIsNotNone(result.saved)
        self.assertEqual(result.saved.file("generado/q_q.sql").read_text(encoding="utf-8"),
                         "select 99 nro from dual\n")
        self.assertEqual(len(list_versions(self.folder)), 2)

    def test_restore_refuses_while_a_changed_file_is_open(self) -> None:
        old = save_version(self.folder, "manual", now=self.at(0))
        self.query.write_text("select 2 nro from dual\n", encoding="utf-8")
        with mock.patch.object(versions, "locked_files", return_value=[self.query]):
            result = restore_version(self.folder, old.id)
        self.assertIn("generado/q_q.sql", result.error)
        self.assertEqual(self.query.read_text(encoding="utf-8"), "select 2 nro from dual\n")
        self.assertEqual(len(list_versions(self.folder)), 1)

    def test_failed_restore_puts_the_project_back(self) -> None:
        old = save_version(self.folder, "manual", now=self.at(0))
        self.query.write_text("select 2 nro from dual\n", encoding="utf-8")
        self.project.write_text(json.dumps({"name": "boleta", "x": 1}), encoding="utf-8")
        real_replace = versions.os.replace
        calls = {"n": 0}

        def flaky(source, target):                     # falla la 2.ª escritura en el proyecto (no en .versiones)
            if ".versiones" not in Path(target).parts:
                calls["n"] += 1
                if calls["n"] == 2:
                    raise OSError("disco lleno")
            return real_replace(source, target)

        with mock.patch.object(versions.os, "replace", side_effect=flaky):
            result = restore_version(self.folder, old.id)
        self.assertIn("disco lleno", result.error)
        self.assertIn("quedó como estaba", result.error)
        self.assertEqual(self.query.read_text(encoding="utf-8"), "select 2 nro from dual\n")
        self.assertIn('"x": 1', self.project.read_text(encoding="utf-8"))
        self.assertEqual(list(self.folder.rglob("*.restaurando")), [])

    def test_save_error_is_reported_and_leaves_no_partial_version(self) -> None:
        with mock.patch.object(versions.shutil, "copy2", side_effect=OSError("sin permiso")):
            with self.assertRaises(VersionError):
                save_version(self.folder, "manual", now=self.at(0))
        self.assertEqual(list_versions(self.folder), [])
        self.assertEqual(list((self.folder / ".versiones").iterdir()), [])

    def test_compare_and_diff_show_sql_and_word_text(self) -> None:
        old = save_version(self.folder, "manual", now=self.at(0))
        self.query.write_text("select 2 nro from dual\n", encoding="utf-8")
        document = Document(str(self.folder / "boleta.docx"))
        document.add_paragraph("Total {{SUM:Q.MONTO}}")
        document.save(str(self.folder / "boleta.docx"))
        changes = {change.path: change.status for change in compare_version(self.folder, old.id)}
        self.assertEqual(changes, {"boleta.docx": "cambiado", "generado/q_q.sql": "cambiado"})
        self.assertIn("+select 2 nro from dual", text_diff(self.folder, old.id, "generado/q_q.sql"))
        self.assertIn("+[Cuerpo] Total {{SUM:Q.MONTO}}", text_diff(self.folder, old.id, "boleta.docx"))

    def test_note_can_be_changed_later(self) -> None:
        old = save_version(self.folder, "manual", now=self.at(0))
        update_note(self.folder, old.id, "  versión entregada  ")
        self.assertEqual(list_versions(self.folder)[0].note, "versión entregada")

    def test_valid_compilation_is_recorded_only_when_it_produced_artifacts(self) -> None:
        result = type("R", (), {"valid": True, "artifacts": (self.package,), "project_path": self.project})()
        version, warning = record_compilation(result)
        self.assertIsNone(warning)
        self.assertTrue(version.valid)
        failed = type("R", (), {"valid": False, "artifacts": (), "project_path": self.project})()
        self.assertEqual(record_compilation(failed), (None, None))

    def test_tools_that_change_the_project_save_a_version_first(self) -> None:
        from corporate_report_compiler.workspace import rename_items

        self.project.write_text(json.dumps({"name": "boleta", "parameters": [{"item": "P10_NRO"}]}),
                                encoding="utf-8")
        self.query.write_text("select 1 nro from dual where x = :P10_NRO\n", encoding="utf-8")
        change = rename_items(self.project, {"P10_NRO": "P20_NRO"})
        self.assertIsNone(change.error)
        self.assertIsNotNone(change.version)
        self.assertIn(":P10_NRO", change.version.file("generado/q_q.sql").read_text(encoding="utf-8"))
        self.assertIn(":P20_NRO", self.query.read_text(encoding="utf-8"))
        version_files = self.folder / ".versiones" / change.version.id / "archivos" / "generado" / "q_q.sql"
        self.assertIn(":P10_NRO", version_files.read_text(encoding="utf-8"))   # el renombre no entra en .versiones


if __name__ == "__main__":
    unittest.main()
