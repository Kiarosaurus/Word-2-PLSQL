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
        shutil.copytree(ROOT / "fixtures" / "academico" / "cuenta_academica", self.root / "P71 - cuenta_academica",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)
        self.bench.open("P71 - cuenta_academica")

    def tearDown(self) -> None:
        self._tmp.cleanup()

    @property
    def report(self) -> Path:
        return self.bench.current.report

    def test_page_items_are_listed(self) -> None:
        data = self.bench.page_items()
        self.assertEqual(data["page"], "71")
        self.assertEqual([item["item"] for item in data["items"]], ["P71_COD_ALUMNO", "P71_CON_MORA"])

    def test_changing_the_page_renames_items_and_folder(self) -> None:
        result = self.bench.change_items("72")
        self.assertEqual(result["renamed"], {"P71_COD_ALUMNO": "P72_COD_ALUMNO", "P71_CON_MORA": "P72_CON_MORA"})
        self.assertEqual(result["folder"], "P72 - cuenta_academica")
        self.assertEqual(self.bench.current.name, "P72 - cuenta_academica")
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

    def test_review_trigger_writes_and_removes_its_entry(self) -> None:
        result = self.bench.review_trigger("r_5", "0123456789ab", "  filtrado en   q_q_3.sql ")
        self.assertTrue(result["reviewed"])
        self.assertTrue(result["version"])                                 # versión antes de cambiar
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        self.assertEqual(raw["reviewed_triggers"], {"R_5": {"code": "0123456789ab", "reason": "filtrado en q_q_3.sql"}})
        self.assertIsNone(self.bench.review_trigger("R_5", "0123456789ab", "filtrado en q_q_3.sql")["version"])
        self.assertFalse(self.bench.review_trigger("R_5", "0123456789ab", "")["reviewed"])   # sin motivo: lo quita
        self.assertNotIn("reviewed_triggers", json.loads(self.report.read_text(encoding="utf-8")))
        with self.assertRaises(ServiceError):
            self.bench.review_trigger("R_5", "no-es-huella", "x")

    def test_palette_columns_follow_the_sql_on_disk_even_with_errors(self) -> None:
        self.assertIn("SEDE", self.bench.marker_palette()["queries"]["ALUMNO"])
        sql = self.report.parent / "q_alumno.sql"
        sql.write_text(sql.read_text(encoding="utf-8").replace("a.sede,", "a.sede as sede_nueva,"),
                       encoding="utf-8")
        self.bench.validate()                                  # el Word sigue usando ALUMNO.SEDE: hay errores
        palette = self.bench.marker_palette()
        self.assertIn("SEDE_NUEVA", palette["queries"]["ALUMNO"])
        self.assertNotIn("SEDE", palette["queries"]["ALUMNO"])

    def test_a_new_q_sql_in_generado_is_added_to_the_project(self) -> None:
        folder = self.report.parent
        (folder / "q_becas.sql").write_text("select codigo, monto from becas\n", encoding="utf-8")
        (folder / "borrador.sql").write_text("select 1 from dual\n", encoding="utf-8")       # no es q_: se ignora
        (folder / "codigo_reports").mkdir()
        (folder / "codigo_reports" / "q_formula.sql").write_text("return 1;\n", encoding="utf-8")  # subcarpeta
        added = self.bench.register_new_queries()
        self.assertEqual(added, [{"name": "BECAS", "file": "q_becas.sql"}])
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        self.assertEqual(raw["queries"]["BECAS"], "q_becas.sql")
        self.assertNotIn("BORRADOR", raw["queries"])
        self.assertTrue(list_versions(self.bench.current.folder))          # antes de escribir, una versión
        self.assertEqual(self.bench.marker_palette()["queries"]["BECAS"], ["CODIGO", "MONTO"])
        self.assertIn("LAYOUT-PROJECT-041", [item["code"] for item in self.bench.validate()["items"]])
        self.assertEqual(self.bench.register_new_queries(), [])          # ya registrada: nada más

    def test_a_new_bind_in_a_report_made_from_scratch_becomes_a_filter(self) -> None:
        # El {{FIELD:P_SEDE}} del Word que imprime el filtro llegó como constante provisional.
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        raw.pop("reports_model", None)
        raw["constants"] = {**raw.get("constants", {}), "P_SEDE": "P_SEDE"}
        self.report.write_text(json.dumps(raw), encoding="utf-8")
        sql = self.report.parent / "q_alumno.sql"
        text = sql.read_text(encoding="utf-8")
        sql.write_text(text.rstrip().rstrip(";") + "\n   and (:P_SEDE is null or a.sede = :P_SEDE)\n", encoding="utf-8")
        synced = self.bench.sync_sql()
        self.assertEqual([(item["name"], item["item"]) for item in synced["parameters"]], [("P_SEDE", "P71_SEDE")])
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        self.assertIn({"name": "P_SEDE", "item": "P71_SEDE", "type": "VARCHAR2", "required": False}, raw["parameters"])
        self.assertNotIn("P_SEDE", raw["constants"])
        self.assertNotIn("LAYOUT-PROJECT-022", [item["code"] for item in self.bench.validate()["items"]])
        self.assertEqual(self.bench.sync_sql(), {"queries": [], "parameters": []})
        # Con el .rdf no se declaran solos: un :BIND desconocido suele ser una columna de otro grupo.
        raw["reports_model"] = "modelo.reports.xml"
        self.report.write_text(json.dumps(raw), encoding="utf-8")
        sql.write_text(sql.read_text(encoding="utf-8") + "   and :P_OTRO is not null\n", encoding="utf-8")
        self.assertEqual(self.bench.sync_sql()["parameters"], [])

    def test_apex_guide(self) -> None:
        self.assertIn("P71_COD_ALUMNO", self.bench.apex_guide())

    def test_apex_steps_carry_what_to_copy_and_change_when_the_package_changes(self) -> None:
        data = self.bench.apex_steps()
        steps = {step["id"]: step for step in data["steps"]}
        self.assertEqual(list(steps), ["engine", "package", "page", "items", "button", "process", "test"])
        self.assertEqual(data["page"], "71")
        self.assertIn("P71_COD_ALUMNO", next(c["text"] for c in steps["items"]["copy"]))
        process = next(c["text"] for c in steps["process"]["copy"] if c["label"] == "Copiar el proceso")
        self.assertTrue(process.rstrip().endswith("end;"))
        self.assertEqual(steps["engine"]["scope"], "schema")
        self.assertIn("RPT_LAYOUT", steps["engine"]["check"])
        # Recompilar sin cambios da el mismo package: nada que repetir en APEX.
        self.bench.compile()
        steps = {step["id"]: step for step in self.bench.apex_steps()["steps"]}
        self.bench.compile()
        self.assertEqual(self.bench.apex_steps()["steps"][1]["key"], steps["package"]["key"])
        # Con un cambio real, la huella del package cambia y el paso marcado vuelve a pendiente en la ventana.
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        raw["title"] = raw.get("title", "") + " (2)"
        self.report.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
        self.bench.compile()
        after = {step["id"]: step for step in self.bench.apex_steps()["steps"]}
        self.assertNotEqual(after["package"]["key"], steps["package"]["key"])
        self.assertEqual(after["engine"]["key"], steps["engine"]["key"])
        self.assertEqual(after["page"]["key"], steps["page"]["key"])
        # Ver en una pestaña: visor (una vez por esquema), botón VER con JavaScript y proceso Ajax Callback.
        result = self.bench.set_disposition("viewer")
        self.assertTrue(result["version"])
        self.assertEqual(json.loads(self.report.read_text(encoding="utf-8"))["disposition"], "viewer")
        viewer = self.bench.apex_steps()
        steps = {step["id"]: step for step in viewer["steps"]}
        self.assertEqual(viewer["disposition"], "viewer")
        self.assertEqual(steps["visor"]["scope"], "schema")
        self.assertIn("Ajax Callback", " ".join(steps["process"]["do"]))
        self.assertIn("apex.server.process", next(c["text"] for c in steps["button"]["copy"]))
        self.assertIsNone(self.bench.set_disposition("viewer")["version"])      # sin cambios, sin versión
        with self.assertRaises(ServiceError):
            self.bench.set_disposition("abrir")
        opened = []
        self.bench.open_sql_folder("engine", opener=opened.append)
        self.assertTrue(opened[0].endswith("modo_layout"))
        with self.assertRaises(ServiceError):
            self.bench.open_sql_folder("otra", opener=opened.append)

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
