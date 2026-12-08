"""Los prompts de IA: el de reporte nuevo está al día y su ejemplo produce un proyecto válido."""

from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

_spec = importlib.util.spec_from_file_location("build_prompts", ROOT / "tools" / "build_prompts.py")
build_prompts = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(build_prompts)

from corporate_report_compiler.app.service import Workbench  # noqa: E402

try:
    import docx  # noqa: F401
    HAS_DOCX = True
except ImportError:  # pragma: no cover
    HAS_DOCX = False


def _prompt(path: Path) -> str:
    return path.read_bytes().decode("utf-8").replace("\r\n", "\n")


class NewReportPromptTests(unittest.TestCase):
    def test_the_new_report_prompt_is_built_from_the_template_prompt(self) -> None:
        self.assertEqual(build_prompts.NUEVO.read_bytes().decode("utf-8"), build_prompts.build(),
                         "Ejecute: python tools/build_prompts.py")

    def test_both_prompts_share_the_marker_rules_and_the_script_helpers(self) -> None:
        plantilla, nuevo = _prompt(build_prompts.PLANTILLA), _prompt(build_prompts.NUEVO)
        for start, end in build_prompts.CHUNKS.values():
            self.assertIn(build_prompts.chunk(plantilla, start, end), nuevo)
        for marker in ("TABLE_HEADER", "GROUP_REPEAT", "TABLE_HEADER_REPEAT", "GROUP_END_NO_BREAK", "GROUP_END_BREAK",
                       "GROUP_BOTTOM", "SHOW_IF_NONZERO", "HIDE_EMPTY", "SHOW_EMPTY", "SHOW_IF_PARAM", "LABEL_IF", "KEEP_END",
                       "REPORT_BOTTOM", "WRAP", "COLUMNS_END", "AFTER", "GENERATED_AT", "APP_USER", "PAGES"):
            self.assertIn(marker, nuevo)

    @unittest.skipUnless(HAS_DOCX, "requiere python-docx")
    def test_the_example_of_the_new_report_prompt_gives_a_valid_project(self) -> None:
        text = _prompt(build_prompts.NUEVO)
        script = text[text.index('"""Genera una plantilla Word'):text.index('print("Generado:", SALIDA)')]
        script += 'print("Generado:", SALIDA)\n'
        sql = text[text.index("-- q_cabecera.sql"):text.index("\n\n", text.index("-- q_movimientos.sql"))]
        cabecera, movimientos = sql.split("-- q_movimientos.sql")
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "plantilla.py").write_text(script.replace('SALIDA = "REPORTE.docx"', 'SALIDA = "CXC_MOV01.docx"'),
                                                 encoding="utf-8")
            subprocess.run([sys.executable, "plantilla.py"], cwd=folder, check=True, capture_output=True)
            bench = Workbench(folder / "proyectos")
            created = bench.new_from_docx(str(folder / "CXC_MOV01.docx"), "42")     # «Nuevo desde Word…»
            self.assertTrue(created["created"], created["items"])
            report = bench.current.report
            generated = report.parent
            raw = json.loads(report.read_text(encoding="utf-8"))
            self.assertEqual(sorted(raw["queries"]), ["CABECERA", "MOVIMIENTOS"])
            self.assertEqual(raw["disposition"], "viewer")
            # La persona copia los q_*.sql de la IA en generado/ y la ventana declara los filtros.
            (generated / "q_cabecera.sql").write_text(cabecera.replace("-- q_cabecera.sql\n", ""), encoding="utf-8")
            (generated / "q_movimientos.sql").write_text(movimientos.lstrip("\n"), encoding="utf-8")
            synced = bench.sync_sql()
            self.assertEqual(sorted(item["item"] for item in synced["parameters"]),
                             ["P42_CLIENTE", "P42_FECHA_FIN", "P42_FECHA_INI"])
            result = bench.validate()
            errors = [item for item in result["items"] if item["severity"] == "ERROR"]
            self.assertEqual(errors, [])
            raw = json.loads(report.read_text(encoding="utf-8"))
            self.assertEqual(raw["constants"], {})          # P_FECHA_INI/FIN dejaron de ser constantes
            self.assertFalse(re.search(r"tabla_origen", (generated / "q_movimientos.sql").read_text(encoding="utf-8")))


if __name__ == "__main__":
    unittest.main()
