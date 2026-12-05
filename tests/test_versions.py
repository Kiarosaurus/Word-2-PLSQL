from __future__ import annotations

from datetime import datetime, timedelta
import json
import shutil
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


class BaseVersionTests(unittest.TestCase):
    """Versión base: el SQL migrado queda intacto, fuera de la rotación de 3 versiones."""

    def setUp(self) -> None:
        from corporate_report_compiler.studio import create_from_rdf

        self._tmp = tempfile.TemporaryDirectory()
        self.projects = Path(self._tmp.name) / "proyectos"
        fixture = Path(__file__).resolve().parent / "fixtures" / "reports_demo.xml"
        created = create_from_rdf(fixture, self.projects)
        self.assertTrue(created["project"], created)
        self.folder = Path(created["project"]).parent.parent
        self.query = sorted((self.folder / "generado").glob("q_*.sql"))[0]
        self.relative = f"generado/{self.query.name}"

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_migration_saves_the_sql_as_base_once(self) -> None:
        base = versions.base_version(self.folder)
        self.assertIsNotNone(base)
        self.assertIn("Oracle Reports", base.reason)
        self.assertIn(self.relative, base.files)
        self.assertTrue(all(path.endswith(".sql") for path in base.files))
        self.assertEqual(list_versions(self.folder), [])                 # no es una de las 3
        with self.assertRaises(VersionError):
            versions.save_base(self.folder, "otra vez", {self.relative: "select 1 from dual"})

    def test_base_survives_rotation_and_reloading_the_word(self) -> None:
        from corporate_report_compiler.workspace import import_docx

        original = versions.base_version(self.folder)
        for minute in range(5):
            self.query.write_text(f"select {minute} from dual\n", encoding="utf-8")
            save_version(self.folder, f"cambio {minute}", now=T0 + timedelta(minutes=minute))
        self.assertEqual(len(list_versions(self.folder)), MAX_VERSIONS)
        docx = next(self.folder.glob("*.docx"))
        source = Path(self._tmp.name) / docx.name
        source.write_bytes(docx.read_bytes())
        xml = next((self.folder / "generado").glob("*.reports.xml"))
        reloaded = import_docx(source, projects_root=self.projects, reports=xml, replace=True)
        self.assertFalse(reloaded.diagnostics.has_errors, reloaded.diagnostics.to_dict())
        self.assertIsNone(reloaded.base)                                 # ya existía: no se reemplaza
        kept = versions.base_version(self.folder)
        self.assertEqual((kept.created, kept.files), (original.created, original.files))
        self.assertNotIn("select 4 from dual", kept.file(self.relative).read_text(encoding="utf-8"))

    def test_compare_and_go_back_to_the_base_file_by_file(self) -> None:
        migrated = self.query.read_text(encoding="utf-8")
        self.query.write_text(migrated + "-- ajuste del usuario\n", encoding="utf-8")
        extra = self.folder / "generado" / "q_nueva.sql"
        extra.write_text("select 1 from dual\n", encoding="utf-8")
        changes = {change.path: change.status for change in compare_version(self.folder, versions.BASE_ID)}
        self.assertEqual(changes, {self.relative: "cambiado", "generado/q_nueva.sql": "solo ahora"})
        self.assertIn("+-- ajuste del usuario", text_diff(self.folder, versions.BASE_ID, self.relative))

        result = versions.restore_from_base(self.folder, [self.relative])
        self.assertIsNone(result.error)
        self.assertEqual(result.written, [self.relative])
        self.assertEqual(self.query.read_text(encoding="utf-8"), migrated)
        self.assertTrue(extra.exists())                                  # lo nuevo no se toca
        self.assertIn("-- ajuste del usuario",
                      result.saved.file(self.relative).read_text(encoding="utf-8"))
        self.assertIn("generado/q_nueva.sql", versions.restore_from_base(self.folder, ["generado/q_nueva.sql"]).error)
        again = restore_version(self.folder, versions.BASE_ID)           # todo el SQL: ya está como la base
        self.assertEqual((again.error, again.written), (None, []))

    def test_projects_migrated_before_rebuild_their_base_from_the_reports_model(self) -> None:
        from corporate_report_compiler.workspace import ensure_migration_base, migration_sql

        migrated = self.query.read_text(encoding="utf-8")
        shutil.rmtree(self.folder / ".versiones" / versions.BASE_ID)
        self.query.write_text(migrated.replace("pruebap_alumno", "BDATOS.pruebap_alumno@DL_11G"), encoding="utf-8")
        report = next((self.folder / "generado").glob("*.report.json"))
        self.assertEqual(migration_sql(report)[self.relative], migrated)   # lo que deja la migración, no lo editado
        rebuilt = ensure_migration_base(report)
        self.assertIn("reconstruido", rebuilt.reason)
        self.assertEqual(rebuilt.file(self.relative).read_text(encoding="utf-8"), migrated)
        self.assertEqual(ensure_migration_base(report).created, rebuilt.created)   # ya existe: no se rehace
        self.assertIn("BDATOS.pruebap_alumno@DL_11G", text_diff(self.folder, versions.BASE_ID, self.relative))

    def test_back_to_base_removes_formula_adjustments_made_after_the_migration(self) -> None:
        adjustment = self.folder / "generado" / "codigo_reports" / "cf_ajustada.sql"
        adjustment.parent.mkdir(exist_ok=True)
        adjustment.write_text("-- cf_ajustada: función con el origen de sus tablas ajustado\nreturn 1;\n",
                              encoding="utf-8")
        changes = {change.path: change.status for change in compare_version(self.folder, versions.BASE_ID)}
        self.assertEqual(changes["generado/codigo_reports/cf_ajustada.sql"], "solo ahora")
        result = versions.restore_from_base(self.folder)
        self.assertIsNone(result.error)
        self.assertEqual(result.removed, ["generado/codigo_reports/cf_ajustada.sql"])
        self.assertFalse(adjustment.exists())
        self.assertTrue(result.saved.file("generado/codigo_reports/cf_ajustada.sql").is_file())


if __name__ == "__main__":
    unittest.main()
