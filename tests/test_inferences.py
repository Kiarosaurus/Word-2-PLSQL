"""C-05: lo que una tabla deduce sin marca se avisa (LAYOUT-INFER-001/002) y --corregir lo deja escrito."""

from __future__ import annotations

import contextlib
from copy import deepcopy
import io
import json
import re
from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn

from corporate_report_compiler.cli import main
from corporate_report_compiler.compiler import compile_project, validate_project

ROOT = Path(__file__).resolve().parents[1]


def quiet(*argv) -> int:
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        return main([str(value) for value in argv])


def unmark_headers(docx: Path) -> None:
    """Quita {{TABLE_HEADER…}} de la demo: sus títulos quedan sin marca, como en un Word sin revisar."""

    document = Document(str(docx))
    for node in document.element.body.iter(qn("w:t")):
        if node.text and "TABLE_HEADER" in node.text:
            node.text = re.sub(r"\{\{TABLE_HEADER(?:_REPEAT)?:[A-Z_]+\}\}", "", node.text)
    document.save(str(docx))


class InferenceTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self._tmp.name) / "proyectos" / "P71 - cuenta_academica"
        shutil.copytree(ROOT / "fixtures" / "academico" / "cuenta_academica", self.folder,
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.report = self.folder / "generado" / "cuenta_academica.report.json"
        self.docx = self.folder / "cuenta_academica.docx"
        unmark_headers(self.docx)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def infer(self, result=None) -> list:
        result = result or validate_project(self.report, strict=True, check_sql=False)
        return [item for item in result.diagnostics.items if item.code.startswith("LAYOUT-INFER")]

    def add_group_row(self) -> None:
        """Una fila «Año {{FIELD:CAJA.ANIO}}» antes del detalle de CAJA, sin {{GROUP:...}}."""

        document = Document(str(self.docx))
        table = document.tables[1]._tbl
        rows = table.findall(qn("w:tr"))
        row = deepcopy(rows[1])
        for index, node in enumerate(row.iter(qn("w:t"))):
            node.text = "Año {{FIELD:CAJA.ANIO}}" if index == 0 else ""
        rows[2].addprevious(row)
        document.save(str(self.docx))

    def compile_to(self, name: str) -> dict:
        target = Path(self._tmp.name) / name
        result = compile_project(self.report, target, strict=True)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        # El hash del Word cambia (tiene las marcas nuevas); lo demás debe quedar igual.
        return {path.name: re.sub(r"[0-9a-f]{64}", "<sha256>", path.read_text(encoding="utf-8"))
                for path in target.iterdir() if path.name != "validation.json"}

    def test_header_rows_are_reported_with_an_exact_fix(self) -> None:
        found = self.infer()
        # CAJA y TRANSFERENCIAS; CUOTAS y ATRASOS tienen fila de grupo marcada (no reciben este aviso).
        self.assertEqual([item.code for item in found], ["LAYOUT-INFER-002"] * 2)
        self.assertEqual(found[0].severity, "WARNING")
        self.assertIn("Las filas 1 y 2 de la tabla CAJA no tienen marca: se tomaron como títulos", found[0].message)
        self.assertIn("Corrección propuesta: {{TABLE_HEADER_REPEAT:CAJA}}PAGOS REGISTRADOS EN CAJA.", found[0].suggestion)

    def test_an_inferred_group_row_is_reported(self) -> None:
        self.add_group_row()
        found = self.infer()
        groups = [item for item in found if item.code == "LAYOUT-INFER-001"]
        self.assertEqual(len(groups), 1)
        self.assertIn("título de grupo de CAJA.ANIO", groups[0].message)
        self.assertIn("{{GROUP:CAJA.ANIO}}{{FIELD:CAJA.ANIO}}", groups[0].suggestion)
        # La tabla con grupo no recibe además el aviso de títulos.
        self.assertNotIn("Cuerpo, tabla 2, fila 1", [item.location for item in found if item.code == "LAYOUT-INFER-002"])

    def test_corregir_writes_the_markers_and_the_output_does_not_change(self) -> None:
        self.add_group_row()
        before = self.compile_to("antes")
        self.assertEqual(quiet("validar", "--project", self.folder, "--corregir"), 0)
        self.assertEqual(self.infer(), [])
        text = "\n".join(node.text or "" for node in Document(str(self.docx)).element.body.iter(qn("w:t")))
        self.assertIn("{{GROUP:CAJA.ANIO}}", text)
        self.assertIn("{{TABLE_HEADER_REPEAT:TRANSFERENCIAS}}", text)
        self.assertEqual(self.compile_to("despues"), before)

    def test_explicit_turns_them_into_errors(self) -> None:
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        raw["explicit"] = True
        self.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")
        result = validate_project(self.report, strict=True, check_sql=False)
        self.assertFalse(result.valid)
        self.assertEqual({item.severity for item in self.infer(result)}, {"ERROR"})
        self.assertEqual(quiet("validar", "--project", self.folder, "--corregir"), 0)
        self.assertTrue(validate_project(self.report, strict=True, check_sql=False).valid)

    def test_explicit_must_be_a_boolean(self) -> None:
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        raw["explicit"] = "si"
        self.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")
        result = validate_project(self.report, strict=True, check_sql=False)
        self.assertIn("LAYOUT-PROJECT-071", [item.code for item in result.diagnostics.items])


class ProposalTests(unittest.TestCase):
    """Los avisos no abren la ventana de propuestas y la corrección se dice en palabras."""

    def test_warnings_do_not_block_and_the_change_is_described(self) -> None:
        from corporate_report_compiler.review import blocking, describe_fix

        with tempfile.TemporaryDirectory() as folder:
            copy = Path(folder) / "cuenta_academica"
            shutil.copytree(ROOT / "fixtures" / "academico" / "cuenta_academica", copy,
                            ignore=shutil.ignore_patterns(".versiones", "*.bak"))
            unmark_headers(copy / "cuenta_academica.docx")
            report = copy / "generado" / "cuenta_academica.report.json"
            issues = validate_project(report, strict=True, check_sql=False).diagnostics.marker_issues
        self.assertTrue(issues)
        self.assertEqual({issue["severity"] for issue in issues}, {"WARNING"})
        self.assertEqual(blocking(issues), [])
        self.assertEqual(blocking([{"code": "X"}]), [{"code": "X"}])               # sin severidad: error
        self.assertEqual(describe_fix("A", "{{TABLE_HEADER_REPEAT:QA}}A"), "agregue {{TABLE_HEADER_REPEAT:QA}} justo antes de «A»")
        self.assertEqual(describe_fix("{{SUM:Q.X}}", "{{COLUMN:Q.X}}"), "cambie {{SUM:Q.X}} por {{COLUMN:Q.X}}")


if __name__ == "__main__":
    unittest.main()
