"""Línea de comandos reorganizada (C-01): nombres en español, alias y comandos nuevos."""

from __future__ import annotations

import contextlib
import io
import json
from pathlib import Path
import shutil
import tempfile
import unittest

from corporate_report_compiler.cli import EXIT_INVALID, EXIT_OK, EXIT_USAGE, main
from corporate_report_compiler.versions import list_versions

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "fixtures" / "academico" / "cuenta_academica"


def run(*argv) -> tuple[int, str, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        try:
            code = main([str(value) for value in argv])
        except SystemExit as exc:
            code = exc.code
    return code, out.getvalue(), err.getvalue()


class DemoProject(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.projects = Path(self.temporary.name) / "proyectos"
        self.folder = self.projects / "P71 - cuenta_academica"
        shutil.copytree(DEMO, self.folder, ignore=shutil.ignore_patterns(".versiones"))
        self.report = self.folder / "generado" / "cuenta_academica.report.json"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def folder_now(self) -> Path:
        return next(self.projects.glob("P*cuenta_academica*"))


class NameTests(DemoProject):
    def test_spanish_names_and_english_aliases_do_the_same(self) -> None:
        for command in ("validar", "validate"):
            with self.subTest(command=command):
                code, out, _ = run(command, "--project", self.folder, "--json")
                self.assertEqual(code, EXIT_OK)
                self.assertTrue(json.loads(out)["valid"])
        for command, option in (("compilar", "--salida"), ("compile", "--output")):
            with self.subTest(command=command):
                target = Path(self.temporary.name) / command
                code, out, _ = run(command, "--project", self.folder, option, target)
                self.assertEqual(code, EXIT_OK, out)
                self.assertTrue((target / "apex_process.sql").is_file())

    def test_help_lists_the_new_names_and_says_the_old_ones_still_work(self) -> None:
        code, out, _ = run("--help")
        self.assertEqual(code, 0)
        for name in ("validar (validate)", "compilar (compile)", "proyecto", "items", "origenes", "vista-previa",
                     "marcadores", "diagnostico", "studio-rdf"):
            self.assertIn(name, out)


class ProjectCommandTests(DemoProject):
    def test_create_needs_a_source(self) -> None:
        self.assertEqual(run("proyecto", "crear")[0], EXIT_USAGE)
        self.assertEqual(run("proyecto", "crear", "--word", "x.docx", "--nombre", "x")[0], EXIT_USAGE)

    def test_create_from_a_word_is_the_same_as_new(self) -> None:
        docx = Path(self.temporary.name) / "ventas_demo.docx"
        shutil.copy(self.folder / "cuenta_academica.docx", docx)
        code, out, _ = run("proyecto", "crear", "--word", docx, "--pagina", "12", "--carpeta-proyectos",
                           self.projects, "--json")
        self.assertEqual(code, EXIT_OK, out)
        self.assertTrue((self.projects / "P12 - ventas_demo").is_dir())

    def test_rename_takes_the_page_of_the_items(self) -> None:
        code, _, _ = run("proyecto", "renombrar", "--project", self.folder, "--descripcion", "Estado de cuenta")
        self.assertEqual(code, EXIT_OK)
        self.assertEqual(self.folder_now().name, "P71 - cuenta_academica - Estado de cuenta")


class ItemsTests(DemoProject):
    def test_lists_the_items(self) -> None:
        code, out, _ = run("items", "--project", self.folder, "--json")
        self.assertEqual(code, EXIT_OK)
        self.assertEqual([item["item"] for item in json.loads(out)["data"]["items"]], ["P71_COD_ALUMNO", "P71_CON_MORA"])

    def test_changing_the_page_renames_items_and_folder_and_recompiles(self) -> None:
        code, out, _ = run("items", "--project", self.folder, "--pagina", "72", "--json")
        self.assertEqual(code, EXIT_OK, out)
        data = json.loads(out)["data"]
        self.assertEqual(data["renamed"], {"P71_COD_ALUMNO": "P72_COD_ALUMNO", "P71_CON_MORA": "P72_CON_MORA"})
        self.assertTrue(data["compiled"])
        folder = self.folder_now()
        self.assertEqual(folder.name, "P72 - cuenta_academica")
        self.assertIn("P72_COD_ALUMNO", (folder / "apex_process.sql").read_text(encoding="utf-8"))
        self.assertTrue(list_versions(folder))

    def test_a_bad_page_or_item_is_a_usage_error(self) -> None:
        self.assertEqual(run("items", "--project", self.folder, "--pagina", "4O")[0], EXIT_USAGE)
        self.assertEqual(run("items", "--project", self.folder, "--cambiar", "P99_X=P71_Y")[0], EXIT_USAGE)
        self.assertEqual(run("items", "--project", self.folder, "--cambiar", "P71_COD_ALUMNO")[0], EXIT_USAGE)


class OriginsTests(DemoProject):
    def test_tables_are_listed_and_unknown_ones_rejected(self) -> None:
        code, out, _ = run("origenes", "tablas", "--project", self.folder, "--json")
        self.assertEqual(code, EXIT_OK)
        names = [entry["name"] for entry in json.loads(out)["data"]["tablas"]]
        self.assertIn("PRUEBAP_ALUMNO_CUOTA", names)
        code, _, err = run("origenes", "tablas", "--project", self.folder, "--tabla", "NOEXISTE", "--dblink", "L")
        self.assertEqual(code, EXIT_USAGE)
        self.assertIn("PRUEBAP_ALUMNO_CUOTA", err)

    def test_a_table_gets_schema_and_link_and_loses_them(self) -> None:
        code, out, _ = run("origenes", "tablas", "--project", self.folder, "--tabla", "PRUEBAP_ALUMNO_CUOTA",
                           "--esquema", "BDATOS", "--dblink", "DL_11G", "--json")
        self.assertIn(code, (EXIT_OK, EXIT_INVALID), out)
        sql = (self.folder_now() / "generado" / "q_caja.sql").read_text(encoding="utf-8")
        self.assertIn("BDATOS.PRUEBAP_ALUMNO_CUOTA@DL_11G", sql.upper())
        run("origenes", "tablas", "--project", self.folder_now(), "--tabla", "PRUEBAP_ALUMNO_CUOTA", "--quitar")
        sql = (self.folder_now() / "generado" / "q_caja.sql").read_text(encoding="utf-8")
        self.assertNotIn("@DL_11G", sql.upper())

    def test_local_objects_are_added_and_removed(self) -> None:
        code, _, _ = run("origenes", "locales", "--project", self.folder, "--agregar", "saca_nombre")
        self.assertEqual(code, EXIT_OK)
        self.assertEqual(json.loads(self.report.read_text(encoding="utf-8"))["local_objects"], ["SACA_NOMBRE"])
        run("origenes", "locales", "--project", self.folder, "--quitar", "SACA_NOMBRE")
        self.assertNotIn("local_objects", json.loads(self.report.read_text(encoding="utf-8")))
        self.assertEqual(run("origenes", "locales", "--project", self.folder, "--agregar", "1X")[0], EXIT_USAGE)


class VersionsTests(DemoProject):
    def test_positional_actions_work_like_the_options(self) -> None:
        code, out, _ = run("versiones", "guardar", "nota", "--project", self.folder, "--json")
        self.assertEqual(code, EXIT_OK, out)
        self.assertEqual(json.loads(out)["data"]["version"]["note"], "nota")
        self.assertEqual(run("versiones", "comparar", "--project", self.folder)[0], EXIT_USAGE)
        self.assertEqual(run("versiones", "listar", "x", "--project", self.folder)[0], EXIT_USAGE)
        self.assertEqual(run("versiones", "guardar", "--guardar", "y", "--project", self.folder)[0], EXIT_USAGE)


class ReferenceCommandTests(DemoProject):
    def test_diagnostic_explains_a_code_and_suggests_close_ones(self) -> None:
        code, out, _ = run("diagnostico", "layout-token-007")
        self.assertEqual(code, EXIT_OK)
        self.assertIn("Qué hacer", out)
        code, _, err = run("diagnostico", "LAYOUT-TOKN-007")
        self.assertEqual(code, EXIT_USAGE)
        self.assertIn("LAYOUT-TOKEN-007", err)
        code, out, _ = run("diagnostico", "--buscar", "db link", "--json")
        self.assertIn("LAYOUT-DBLINK-001", [item["code"] for item in json.loads(out)["data"]["codes"]])

    def test_markers_prints_the_catalog(self) -> None:
        code, out, _ = run("marcadores")
        self.assertEqual(code, EXIT_OK)
        self.assertIn("{{COLUMN:CONSULTA.COLUMNA}}", out)
        self.assertIn("{{GROUP_BOTTOM:CONSULTA.COLUMNA}}", out)
        code, out, _ = run("marcadores", "--json")
        kinds = {spec["kind"] for spec in json.loads(out)["data"]["markers"]}
        self.assertLessEqual({"COLUMN", "SUM", "GROUP", "GROUP_BOTTOM"}, kinds)

    def test_preview_writes_the_html(self) -> None:
        target = Path(self.temporary.name) / "vista.html"
        code, out, _ = run("vista-previa", "--project", self.folder, "--salida", target, "--json")
        self.assertEqual(code, EXIT_OK, out)
        self.assertTrue(target.is_file())


if __name__ == "__main__":
    unittest.main()
