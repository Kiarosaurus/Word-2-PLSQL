"""Pestaña Proyecto de la ventana (X-09): Page Items, orígenes, objetos locales, guía APEX y correcciones."""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn

from corporate_report_compiler.app.service import ServiceError, Workbench
from corporate_report_compiler.versions import list_versions

ROOT = Path(__file__).resolve().parents[1]


class AdminTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        shutil.copytree(ROOT / "proyectos" / "demo" / "estado_cuenta", self.root / "P71 - estado_cuenta",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)
        self.bench.open("P71 - estado_cuenta")

    def tearDown(self) -> None:
        self._tmp.cleanup()

    @property
    def report(self) -> Path:
        return self.bench.current.report

    def test_page_items_are_listed(self) -> None:
        data = self.bench.page_items()
        self.assertEqual(data["page"], "71")
        self.assertEqual([item["item"] for item in data["items"]], ["P71_COD_ALUMNO"])

    def test_changing_the_page_renames_items_and_folder(self) -> None:
        result = self.bench.change_items("72")
        self.assertEqual(result["renamed"], {"P71_COD_ALUMNO": "P72_COD_ALUMNO"})
        self.assertEqual(result["folder"], "P72 - estado_cuenta")
        self.assertEqual(self.bench.current.name, "P72 - estado_cuenta")
        self.assertTrue(result["version"])
        with self.assertRaises(ServiceError):
            self.bench.change_items("4O")

    def test_renaming_one_item(self) -> None:
        result = self.bench.change_items("", {"P71_COD_ALUMNO": "P71_ALUMNO"})
        self.assertEqual(result["renamed"], {"P71_COD_ALUMNO": "P71_ALUMNO"})
        self.assertIsNone(result["folder"])
        with self.assertRaises(ServiceError):
            self.bench.change_items("", {"P71_COD_ALUMNO": "P71_COD_ALUMNO"})

    def test_sources_set_and_remove_schema_and_link(self) -> None:
        data = self.bench.sources()
        self.assertIn("PRUEBAP_ALUMNO_CUOTA", [entry["name"] for entry in data["tables"]])
        result = self.bench.set_sources("tables", ["PRUEBAP_ALUMNO_CUOTA"], "BDATOS", "DL_11G")
        self.assertTrue(result["files"])
        sql = (self.report.parent / "q_caja.sql").read_text(encoding="utf-8").upper()
        self.assertIn("BDATOS.PRUEBAP_ALUMNO_CUOTA@DL_11G", sql)
        self.bench.set_sources("tables", ["PRUEBAP_ALUMNO_CUOTA"], action="remove")
        self.assertNotIn("@DL_11G", (self.report.parent / "q_caja.sql").read_text(encoding="utf-8").upper())
        with self.assertRaises(ServiceError):
            self.bench.set_sources("tables", ["PRUEBAP_ALUMNO_CUOTA"], action="restore")

    def test_sources_apply_to_all_at_once(self) -> None:
        """«Aplicar a todas»: la ventana manda todos los nombres de la lista (menos los locales) en una llamada."""
        data = self.bench.sources()
        for kind in ("tables", "functions"):
            names = [entry["name"] for entry in data[kind] if entry["name"] not in data["local"]]
            if not names:
                continue
            with self.subTest(kind):
                result = self.bench.set_sources(kind, names, "BDATOS", "DL_11G")
                self.assertTrue(result["files"])
                after = {entry["name"]: entry["forms"] for entry in self.bench.sources()[kind]}
                for name in names:
                    self.assertEqual(list(after[name]), [f"BDATOS.{name}@DL_11G"], name)

    def test_local_objects(self) -> None:
        result = self.bench.set_local_objects(["saca_nombre"], [])
        self.assertEqual(result["local"], ["SACA_NOMBRE"])
        self.assertEqual(self.bench.sources()["local"], ["SACA_NOMBRE"])
        self.assertIsNone(self.bench.set_local_objects(["SACA_NOMBRE"], [])["version"])
        self.bench.set_local_objects([], ["SACA_NOMBRE"])
        self.assertNotIn("local_objects", json.loads(self.report.read_text(encoding="utf-8")))
        with self.assertRaises(ServiceError):
            self.bench.set_local_objects(["1X"], [])

    def test_apex_guide(self) -> None:
        self.assertIn("P71_COD_ALUMNO", self.bench.apex_guide())

    def test_all_fixes_are_applied_to_the_word(self) -> None:
        docx = self.bench.current.docx
        document = Document(str(docx))
        node = next(node for node in document.element.body.iter(qn("w:t")) if "{{FIELD:" in (node.text or ""))
        node.text = node.text.replace("{{FIELD:", "{{CAMPO:", 1)
        document.save(str(docx))
        self.assertTrue(self.bench.fixes())
        result = self.bench.apply_fixes()
        self.assertTrue(result["fixed"])
        self.assertTrue(result["version"])
        self.assertEqual(self.bench.fixes(), [])
        self.assertTrue(self.bench.validate()["errors"] == 0)
        self.assertTrue(list_versions(self.bench.current.folder))


class WebCacheTests(unittest.TestCase):
    def test_opening_the_window_clears_the_page_cache_and_keeps_local_storage(self) -> None:
        from corporate_report_compiler.app.bridge import clear_web_cache

        with tempfile.TemporaryDirectory() as tmp:
            profile = Path(tmp) / "EBWebView" / "Default"
            for name in ("Cache/Cache_Data", "Code Cache/js", "Local Storage/leveldb"):
                (profile / name).mkdir(parents=True)
                (profile / name / "f_000001").write_text("app.js anterior", encoding="utf-8")
            clear_web_cache(Path(tmp))
            self.assertFalse((profile / "Cache").exists())
            self.assertFalse((profile / "Code Cache").exists())
            self.assertTrue((profile / "Local Storage" / "leveldb" / "f_000001").exists())
            clear_web_cache(Path(tmp) / "no-existe")          # sin perfil todavía: no falla


if __name__ == "__main__":
    unittest.main()
