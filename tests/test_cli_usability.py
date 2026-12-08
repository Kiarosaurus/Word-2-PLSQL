"""Usabilidad de la línea de comandos y mensajes (revisión de experiencia, tanda 1)."""

from __future__ import annotations

import contextlib
import io
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest import mock

from docx import Document

from corporate_report_compiler.cli import EXIT_INVALID, EXIT_OK, EXIT_USAGE, main
from corporate_report_compiler.compiler import validate_project
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.messages import explain_oserror
from corporate_report_compiler.review import make_revision
from corporate_report_compiler.workspace import find_project_file

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "fixtures" / "academico" / "cuenta_academica"
RIGHT_QUOTE = chr(0x2019)       # ’, la comilla que Word pone al escribir '


def run(argv: list[str]) -> tuple[int, str, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(argv)
    return code, out.getvalue(), err.getvalue()


class DemoCopy(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.folder = Path(self.temporary.name) / "cuenta_academica"
        shutil.copytree(DEMO, self.folder, ignore=shutil.ignore_patterns(".versiones"))
        self.report = self.folder / "generado" / "cuenta_academica.report.json"
        self.docx = self.folder / "cuenta_academica.docx"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def edit(self, change) -> None:
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        change(raw)
        self.report.write_text(json.dumps(raw), encoding="utf-8")


class ProjectArgumentTests(DemoCopy):
    def test_the_project_is_found_from_its_folder_its_word_or_its_json(self) -> None:
        for given in (self.folder, self.folder / "generado", self.docx, self.report):
            self.assertEqual(find_project_file(given), self.report.resolve(), given)
        self.assertIsNone(find_project_file(self.folder / "no_existe"))

    def test_validate_accepts_the_folder_and_says_clearly_when_there_is_no_project(self) -> None:
        self.assertEqual(run(["validate", "--project", str(self.folder)])[0], EXIT_OK)
        code, _, err = run(["validate", "--project", str(self.folder / "no_existe")])
        self.assertEqual(code, EXIT_USAGE)
        self.assertIn("No se encontró el proyecto", err)

    def test_json_with_comments_gets_a_spanish_message_with_line_and_column(self) -> None:
        self.report.write_text('{\n  "schema": "x", // comentario\n}\n', encoding="utf-8")
        result = validate_project(self.report)
        message = next(item for item in result.diagnostics.items if item.code == "PROJECT-002")
        self.assertIn("Línea 2", message.message)
        self.assertIn("comentarios", message.message)
        self.assertNotIn("Expecting", message.message)

    def test_unknown_version_is_a_usage_error_that_lists_the_known_ones(self) -> None:
        code, _, err = run(["versiones", "--project", str(self.folder), "--comparar", "no-existe"])
        self.assertEqual(code, EXIT_USAGE)
        self.assertIn("No existe la versión «no-existe»", err)

    def test_sql_review_says_when_it_could_not_check_coherence(self) -> None:
        self.edit(lambda raw: raw["queries"].clear())
        code, _, err = run(["revisar-sql", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_INVALID)
        self.assertIn("No se revisó la coherencia con el Word", err)


class StudioCommandTests(unittest.TestCase):
    def test_studio_commands_report_bad_input_without_a_traceback(self) -> None:
        code, _, err = run(["studio-queries", "--name", "X", "--query", "sin_igual"])
        self.assertEqual(code, EXIT_USAGE)
        self.assertIn("NOMBRE=ruta.sql", err)
        code, _, err = run(["studio-rdf", "--rdf", "no_existe.rdf"])
        self.assertEqual(code, EXIT_USAGE)
        self.assertNotIn("Traceback", err)

    def test_help_is_in_spanish_with_examples_and_exit_codes(self) -> None:
        out = io.StringIO()
        with contextlib.redirect_stdout(out), self.assertRaises(SystemExit):
            main(["compile", "--help"])
        text = out.getvalue()
        for phrase in ("uso:", "opciones:", "Ejemplos:", "Códigos de salida"):
            self.assertIn(phrase, text)
        self.assertNotIn("show this help", text)


class RowIfQuotesTests(DemoCopy):
    def test_word_curly_quotes_inside_row_if_work_like_straight_quotes(self) -> None:
        document = Document(self.docx)
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = f"RESULTADO {{{{SHOW_IF_PARAM:MES={RIGHT_QUOTE}12{RIGHT_QUOTE}}}}}"
        table.cell(0, 1).text = "20.00"
        table.cell(1, 0).text = "UTILIDAD NETA"
        document.save(self.docx)
        self.edit(lambda raw: raw["parameters"].append({"name": "MES", "item": "P1_MES", "type": "VARCHAR2"}))
        result = validate_project(self.report)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        rows = [block["rs"] for block in result.definition["layout"]["body"]           # la tabla agregada al final
                if block["k"] == "G" and any("row_if" in row for row in block["rs"])][-1]
        self.assertEqual([row.get("row_if") for row in rows], [("MES", "12"), None])
        self.assertNotIn(RIGHT_QUOTE, json.dumps(rows, ensure_ascii=False))


class RevisionTests(DemoCopy):
    def test_no_revision_copy_is_left_when_nothing_can_be_fixed(self) -> None:
        issues = [{"docx": str(self.docx), "part": "body", "paragraph": 0, "written": "{{X}}",
                   "code": "LAYOUT-TOKEN-002"}]
        made = make_revision(self.docx, issues)
        self.assertEqual(made.fixed, [])
        self.assertFalse(made.path.exists())


class NamesTests(unittest.TestCase):
    def test_two_folders_that_would_get_the_same_name_are_left_alone(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            first, second = root / "VENTAS", root / "ventas_viejo"
            pending = [(first, "P42 - VENTAS"), (second, "P42 - VENTAS")]
            with mock.patch("corporate_report_compiler.workspace.folder_renames", return_value=pending), \
                    mock.patch("corporate_report_compiler.project_names.rename_folder") as rename:
                code, _, err = run(["nombres", "--projects-dir", str(root), "--aplicar"])
            self.assertEqual(code, EXIT_OK)
            rename.assert_not_called()
            self.assertIn("son del mismo reporte", err)


class MessageTests(unittest.TestCase):
    def test_a_locked_file_is_explained_without_the_windows_text(self) -> None:
        error = PermissionError(13, "Permission denied", r"C:\proyectos\P1 - X\X.docx")
        message = explain_oserror(error)
        self.assertIn("«X.docx» está abierto en otro programa", message)
        self.assertNotIn("Permission denied", message)

    def test_diagnostics_follow_the_order_of_the_document(self) -> None:
        diagnostics = Diagnostics()
        diagnostics.error("Z-001", "tercero", origin={"part": "body", "paragraph": 9})
        diagnostics.error("A-001", "sin lugar")
        diagnostics.error("Z-002", "primero", origin={"part": "header", "paragraph": 30})
        diagnostics.error("B-001", "segundo", origin={"part": "body", "paragraph": 2})
        diagnostics.warning("A-000", "aviso", origin={"part": "body", "paragraph": 0})
        messages = [item["message"] for item in diagnostics.to_dict()["diagnostics"]]
        self.assertEqual(messages, ["primero", "segundo", "tercero", "sin lugar", "aviso"])


if __name__ == "__main__":
    unittest.main()
