from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from corporate_report_compiler.compiler import compile_project, validate_project

from tests.support import make_valid_project


EXPECTED_ARTIFACTS = ("apex_process.sql", "layout.json", "rpt_personas.sql", "validation.json")


class CompilerIntegrationTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def test_complete_project_compiles_to_verified_apex_artifacts(self) -> None:
        project_path = make_valid_project(self.root / "project")
        output = self.root / "compiled"

        result = compile_project(project_path, output)

        self.assertTrue(result.success, result.diagnostics.to_dict())
        self.assertEqual(tuple(sorted(path.name for path in result.output_files)), EXPECTED_ARTIFACTS)
        self.assertEqual(tuple(sorted(path.name for path in output.iterdir())), EXPECTED_ARTIFACTS)

        definition = json.loads((output / "layout.json").read_text(encoding="utf-8"))
        validation = json.loads((output / "validation.json").read_text(encoding="utf-8"))
        process = (output / "apex_process.sql").read_text(encoding="utf-8").lower()
        package = (output / "rpt_personas.sql").read_text(encoding="utf-8").lower()

        self.assertEqual(definition["report"]["id"], "PERSONAS")
        self.assertEqual(definition["report"]["package"], "RPT_PERSONAS")
        self.assertEqual(definition["parameters"][0]["name"], "P_DNI")
        self.assertEqual(definition["constants"], {"OFFICE_NAME": "Oficina central"})
        self.assertEqual(list(definition["queries"]), ["Q"])
        self.assertTrue(validation["valid"])
        self.assertEqual(validation["errors"], 0)

        self.assertIn("rpt_personas.build", process)
        self.assertIn(":p42_dni", process)
        self.assertNotIn("pkg_corporate_reports", process)
        self.assertIn("package rpt_personas", package)

    def test_compilation_is_byte_for_byte_deterministic(self) -> None:
        project_path = make_valid_project(self.root / "project")
        first = self.root / "first"
        second = self.root / "second"

        first_result = compile_project(project_path, first)
        second_result = compile_project(project_path, second)

        self.assertTrue(first_result.success, first_result.diagnostics.to_dict())
        self.assertTrue(second_result.success, second_result.diagnostics.to_dict())
        for name in EXPECTED_ARTIFACTS:
            with self.subTest(artifact=name):
                self.assertEqual((first / name).read_bytes(), (second / name).read_bytes())

    def test_validation_never_writes_and_invalid_compile_leaves_no_partial_output(self) -> None:
        project_path = make_valid_project(self.root / "project", project_overrides={"no_existe": True})
        output = self.root / "must-not-exist"

        validation = validate_project(project_path)
        compilation = compile_project(project_path, output)

        self.assertFalse(validation.valid)
        self.assertFalse(compilation.success)
        self.assertEqual(validation.artifacts, ())
        self.assertEqual(compilation.artifacts, ())
        self.assertFalse(output.exists(), "Una compilación inválida no debe crear la salida.")

    def test_invalid_recompile_preserves_last_known_good_output(self) -> None:
        project_path = make_valid_project(self.root / "project")
        output = self.root / "compiled"
        first = compile_project(project_path, output)
        self.assertTrue(first.success, first.diagnostics.to_dict())
        before = {name: (output / name).read_bytes() for name in EXPECTED_ARTIFACTS}

        payload = json.loads(project_path.read_text(encoding="utf-8"))
        payload["no_existe"] = True
        project_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        second = compile_project(project_path, output)

        self.assertFalse(second.success)
        self.assertEqual(second.artifacts, ())
        self.assertEqual({name: (output / name).read_bytes() for name in EXPECTED_ARTIFACTS}, before)


if __name__ == "__main__":
    unittest.main()
