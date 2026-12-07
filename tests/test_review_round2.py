"""Revisión de experiencia, tanda 2: SQL al compilar, valores provisionales, marcadores y paleta."""

from __future__ import annotations

import contextlib
import copy
import io
import json
from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document

from corporate_report_compiler import markers
from corporate_report_compiler.app.service import ServiceError, Workbench
from corporate_report_compiler.cli import EXIT_INVALID, EXIT_OK, main
from corporate_report_compiler.markers import diagnose_marker
from corporate_report_compiler.project import skeleton_sql
from corporate_report_compiler.versions import list_versions

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "proyectos" / "demo" / "estado_cuenta"


def run(argv: list[str]) -> tuple[int, str, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(argv)
    return code, out.getvalue(), err.getvalue()


class DemoCopy(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.folder = Path(self.temporary.name) / "estado_cuenta"
        shutil.copytree(DEMO, self.folder, ignore=shutil.ignore_patterns(".versiones"))
        self.report = self.folder / "generado" / "estado_cuenta.report.json"
        self.docx = self.folder / "estado_cuenta.docx"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def edit(self, change) -> None:
        raw = json.loads(self.report.read_text(encoding="utf-8"))
        change(raw)
        self.report.write_text(json.dumps(raw), encoding="utf-8")


def codes(output: str) -> list[str]:
    return [item["code"] for item in json.loads(output)["diagnostics"]]


class SqlCoherenceTests(DemoCopy):
    """B-01: la consulta que no devuelve una columna del Word bloquea la compilación, salvo que se acepte."""

    def break_sql(self) -> None:
        sql = self.folder / "generado" / "q_caja.sql"
        sql.write_text(sql.read_text(encoding="utf-8").replace("c.boleta,", "c.boleta as boletta,"),
                       encoding="utf-8")

    def test_a_missing_column_blocks_the_compilation_and_says_how_to_accept_it(self) -> None:
        self.break_sql()
        code, out, _ = run(["compile", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_INVALID)
        found = [item for item in json.loads(out)["diagnostics"] if item["code"] == "SQL-REV-010"]
        self.assertTrue(found)
        self.assertEqual(found[0]["severity"], "ERROR")
        self.assertIn("--aceptar-sql", found[0]["message"] + (found[0].get("suggestion") or ""))
        self.assertEqual(Path(found[0]["origin"]["file"]).name, "q_caja.sql")
        self.assertTrue(found[0]["origin"]["line"])
        self.assertFalse(list_versions(self.folder))

    def test_accepting_the_sql_compiles_with_warnings_and_a_version_that_is_not_valid(self) -> None:
        self.break_sql()
        code, out, _ = run(["compile", "--json", "--aceptar-sql", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK, out)
        found = [item for item in json.loads(out)["diagnostics"] if item["code"] == "SQL-REV-010"]
        self.assertEqual(found[0]["severity"], "WARNING")
        versions = list_versions(self.folder)
        self.assertTrue(versions)
        self.assertFalse(versions[0].valid)

    def test_a_correct_sql_still_compiles_into_a_valid_version(self) -> None:
        self.assertEqual(run(["compile", "--project", str(self.folder)])[0], EXIT_OK)
        self.assertTrue(list_versions(self.folder)[0].valid)


class ProvisionalValueTests(DemoCopy):
    """B-02: el SQL esqueleto y la constante con su propio nombre se avisan y no dan una versión válida."""

    def test_skeleton_sql_is_recognized_outside_comments(self) -> None:
        self.assertTrue(skeleton_sql("select a as anio\n  from tabla_origen"))
        self.assertTrue(skeleton_sql("SELECT A FROM TABLA_ORIGEN WHERE 1 = 1"))
        self.assertFalse(skeleton_sql("-- antes: from tabla_origen\nselect a from cuotas"))
        self.assertFalse(skeleton_sql("select a from tabla_origen_2"))

    def test_a_constant_equal_to_its_name_is_a_warning_and_the_version_is_not_valid(self) -> None:
        self.edit(lambda raw: raw["constants"].update(SISTEMA="SISTEMA"))
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK)
        self.assertIn("LAYOUT-PROJECT-111", codes(out))
        self.assertEqual(run(["compile", "--project", str(self.folder)])[0], EXIT_OK)
        self.assertFalse(list_versions(self.folder)[0].valid)

    def test_a_constant_no_longer_in_the_word_is_reported_as_leftover_not_as_provisional(self) -> None:
        # Recargar el Word solo agrega constantes: una que se quitó del Word queda en el proyecto.
        self.edit(lambda raw: raw["constants"].update(F_3="F_3", F_4="Hora"))
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK)
        found = [item for item in json.loads(out)["diagnostics"] if item["code"] == "LAYOUT-PROJECT-112"]
        self.assertEqual(sorted(item["message"].split()[2] for item in found), ["F_3", "F_4"])
        self.assertNotIn("LAYOUT-PROJECT-111", codes(out))     # F_3 vale su nombre, pero no se imprime
        self.assertEqual(run(["compile", "--project", str(self.folder)])[0], EXIT_OK)
        self.assertTrue(list_versions(self.folder)[0].valid)    # una constante sobrante no invalida la versión

    def test_skeleton_query_is_a_warning(self) -> None:
        sql = self.folder / "generado" / "q_caja.sql"
        sql.write_text(sql.read_text(encoding="utf-8").replace("from pruebap_alumno_cuota c", "from tabla_origen c"),
                       encoding="utf-8")
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK)
        self.assertIn("LAYOUT-PROJECT-110", codes(out))


class SplitMarkerTests(DemoCopy):
    """B-05: un marcador partido por formato mixto da un solo error claro (TOKEN-007), no también TOKEN-001."""

    def test_a_marker_with_mixed_formatting_gives_one_error(self) -> None:
        from docx.oxml.ns import qn
        from docx.text.run import Run

        document = Document(str(self.docx))
        node = next(node for node in document.element.body.iter(qn("w:r"))
                    if (text := "".join(t.text or "" for t in node.iter(qn("w:t")))).count("{{") == 1
                    and "}}" in text and "{{FIELD:" in text)
        run_ = Run(node, None)
        text = run_.text
        cut = text.index("{{") + 5
        tail = copy.deepcopy(node)
        node.addnext(tail)
        run_.text = text[:cut]
        bold = Run(tail, None)
        bold.text = text[cut:]
        bold.bold = not bool(run_.bold)
        document.save(str(self.docx))
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_INVALID)
        found = codes(out)
        self.assertEqual(found.count("LAYOUT-TOKEN-007"), 1, found)
        self.assertNotIn("LAYOUT-TOKEN-001", found)


class DiagnoseMarkerTests(unittest.TestCase):
    """B-06/C-04: los marcadores mal escritos llevan su corrección."""

    def test_spanish_kinds_spaces_and_missing_underscores_are_corrected(self) -> None:
        cases = {
            " COLUMN : CAJA.ANIO ": "COLUMN:CAJA.ANIO",
            "COLUMNA:CAJA.ANIO": "COLUMN:CAJA.ANIO",
            "SUMA:CAJA.TOTAL": "SUM:CAJA.TOTAL",
            "REPORTBOTTOM": "REPORT_BOTTOM",
            "GROUP_END_NOBREAK:CAJA.ANIO": "GROUP_END_NO_BREAK:CAJA.ANIO",
        }
        for inner, fix in cases.items():
            with self.subTest(inner=inner):
                self.assertEqual(diagnose_marker(inner).fix, fix)

    def test_edge_cases_give_the_right_reason(self) -> None:
        self.assertIn("rótulo", diagnose_marker("LABEL:CAJA.ANIO").message)
        empty_label = diagnose_marker("LABEL:CAJA.ANIO|")
        self.assertIn("rótulo", empty_label.message)
        self.assertIsNone(empty_label.fix)                      # sin rótulo no hay corrección válida
        self.assertEqual(diagnose_marker("GROUP_END_N0:Q.A").fix, "GROUP_END_N1:Q.A")
        self.assertLess(len(diagnose_marker("X" * 300).message), 80)
        for inner in ("", " ", "|"):
            self.assertIsNone(diagnose_marker(inner).fix)

    def test_a_missing_name_has_no_fix_but_explains_what_goes(self) -> None:
        hint = diagnose_marker("COLUMN:")
        self.assertIsNone(hint.fix)
        self.assertTrue(hint.message)


class AliasAndPaletteCatalogTests(unittest.TestCase):
    """C-05/C-06: alias explícitos, sinónimos ocultos y ayuda de cada marcador."""

    def test_aliases_are_rewritten_to_their_usual_name(self) -> None:
        def rewrite(text: str) -> str:
            return markers.ALIAS_PATTERN.sub(lambda m: "{{" + markers.MARKER_ALIASES[m.group(1).upper()], text)

        self.assertEqual(rewrite("{{GROUP_END_BREAK:Q.A}}"), "{{GROUP_END:Q.A}}")
        self.assertEqual(rewrite("{{ table_header_repeat :Q}}"), "{{PAGE_HEADER :Q}}")
        self.assertEqual(rewrite("{{GROUP_END_BREAKS:Q.A}}"), "{{GROUP_END_BREAKS:Q.A}}")

    def test_catalog_says_where_each_marker_goes_and_what_follows_the_bar(self) -> None:
        catalog = {spec["kind"]: spec for spec in markers.catalog("layout")}
        self.assertTrue(catalog["KEEP_BOTTOM"]["hidden"])
        self.assertIn("detalle", catalog["COLUMN"]["zone_text"])
        self.assertIn("rótulo", catalog["LABEL"]["argument_help"])
        self.assertIn("formato", catalog["SUM"]["argument_help"])
        self.assertIn("GROUP_END_BREAK", catalog)


class FakeWord:
    def __init__(self, zone: str = "body") -> None:
        self.zone = zone
        self.inserted: list[str] = []

    def cursor_zone(self, path: Path) -> dict:
        return {"zone": self.zone}

    def insert_text(self, path: Path, text: str) -> dict:
        self.inserted.append(text)
        return {"inserted": text}

    def insert_pair(self, path: Path, opening: str, closing: str) -> dict:
        self.inserted += [opening, closing]
        return {"inserted": f"{opening} … {closing}"}


class WindowTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name) / "proyectos"
        shutil.copytree(ROOT / "proyectos" / "demo", self.root / "demo",
                        ignore=shutil.ignore_patterns(".versiones", "*.bak"))
        self.bench = Workbench(self.root)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_palette_hides_old_synonyms_and_auto_without_the_reports_model(self) -> None:
        self.bench.open("demo/estado_cuenta")
        kinds = {spec["kind"]: spec for spec in self.bench.marker_palette()["catalog"]}
        self.assertNotIn("KEEP_BOTTOM", kinds)
        self.assertNotIn("AUTO", kinds)
        self.assertTrue(kinds["KEEP"]["insert_pair"])
        self.assertFalse(kinds["GROUP"]["insert_pair"])

    def test_inserting_where_the_marker_does_not_go_asks_first(self) -> None:
        self.bench.open("demo/estado_cuenta")
        self.bench.word = FakeWord(zone="page")
        result = self.bench.word_insert_marker("COLUMN", "CAJA", "ANIO")
        self.assertIsNone(result["inserted"])
        self.assertIn("encabezado", result["warning"])
        self.assertEqual(self.bench.word.inserted, [])
        forced = self.bench.word_insert_marker("COLUMN", "CAJA", "ANIO", force=True)
        self.assertEqual(forced["inserted"], "{{COLUMN:CAJA.ANIO}}")
        self.bench.word = FakeWord(zone="table")
        self.assertEqual(self.bench.word_insert_marker("COLUMN", "CAJA", "ANIO")["inserted"], "{{COLUMN:CAJA.ANIO}}")

    def test_pairs_are_inserted_together(self) -> None:
        self.bench.open("demo/estado_cuenta")
        self.bench.word = FakeWord()
        self.bench.word_insert_pair("KEEP")
        self.assertEqual(self.bench.word.inserted, ["{{KEEP}}", "{{KEEP_END}}"])
        with self.assertRaises(ServiceError):
            self.bench.word_insert_pair("GROUP")

    def test_palette_folds_group_end_variants_into_a_popup_and_opens_before_closing(self) -> None:
        self.bench.open("demo/estado_cuenta")
        catalog = self.bench.marker_palette()["catalog"]
        kinds = [spec["kind"] for spec in catalog]
        popups = {spec["kind"]: spec.get("popup") for spec in catalog}
        for folded in ("GROUP_END_NO_BREAK", "GROUP_END_N", "GROUP_END_BREAK"):
            self.assertNotIn(folded, kinds)
        self.assertEqual(popups["GROUP_END"], "group_end")
        self.assertEqual(popups["GENERATED_AT"], "generated_at")
        self.assertIsNone(popups["GROUP"])
        for opening, closing in (("GROUP", "GROUP_END"), ("KEEP", "KEEP_END"), ("COLUMNS", "COLUMNS_END"),
                                 ("TABLE", "AFTER")):
            self.assertLess(kinds.index(opening), kinds.index(closing))

    def test_group_end_and_generated_at_are_built_in_their_popups(self) -> None:
        self.bench.open("demo/estado_cuenta")
        build = self.bench.group_end_text
        self.assertEqual(build("caja.anio", "no_break"), "{{GROUP_END_NO_BREAK:CAJA.ANIO}}")
        self.assertEqual(build("CAJA.ANIO", "break"), "{{GROUP_END:CAJA.ANIO}}")
        self.assertEqual(build("CAJA.ANIO", "level", "2"), "{{GROUP_END_N2:CAJA.ANIO}}")
        self.assertEqual(build("F_tip_com", "level", 1), "{{GROUP_END_N1:F_TIP_COM}}")
        for name, mode, level in (("", "no_break", 1), ("CAJA.ANIO", "level", 0), ("CAJA.ANIO", "otro", 1)):
            with self.assertRaises(ServiceError):
                build(name, mode, level)
        self.assertEqual(self.bench.generated_at_text(""), "{{GENERATED_AT}}")
        self.assertEqual(self.bench.generated_at_text(" HH24:MI "), "{{GENERATED_AT|HH24:MI}}")
        with self.assertRaises(ServiceError):
            self.bench.generated_at_text("DD|MM")

    def test_group_end_popup_lists_the_groups_already_in_the_word(self) -> None:
        self.bench.open("demo/estado_cuenta")
        document = Document()
        one = document.add_table(rows=3, cols=2)
        one.cell(0, 0).text = "{{GROUP:Q.CTA}}Cuenta {{FIELD:Q.CTA}}"
        one.cell(1, 0).text = "{{COLUMN:Q.IMP}}"
        two = document.add_table(rows=5, cols=1)
        two.cell(0, 0).text = "{{GROUP:R.ANIO}}"
        two.cell(1, 0).text = "{{GROUP_REPEAT:R.MES}}"
        two.cell(2, 0).text = "{{COLUMN:R.IMP}}"
        two.cell(3, 0).text = "{{GROUP_END_N1:R.MES}}Total mes"
        document.add_table(rows=1, cols=1).cell(0, 0).text = "Sin grupos"
        document.save(str(self.root / "demo" / "estado_cuenta" / "estado_cuenta.docx"))
        tables = self.bench.group_end_options()["tables"]
        self.assertEqual([table["table"] for table in tables], [1, 2])
        self.assertEqual(tables[0]["suggested"], ["{{GROUP_END_NO_BREAK:Q.CTA}}", "{{GROUP_END:Q.CTA}}"])
        self.assertEqual([end["text"] for end in tables[1]["ends"]], ["{{GROUP_END_N1:R.MES}}"])
        self.assertEqual(tables[1]["suggested"], ["{{GROUP_END_N2:R.ANIO}}"])     # N1 ya está en el Word

    def test_popup_markers_are_inserted_with_the_cursor_check(self) -> None:
        self.bench.open("demo/estado_cuenta")
        self.bench.word = FakeWord(zone="page")
        warned = self.bench.word_insert_text("{{GROUP_END_N2:CAJA.ANIO}}")
        self.assertIsNone(warned["inserted"])
        self.assertIn("GROUP_END_N2", warned["warning"])
        self.assertEqual(self.bench.word_insert_text("{{GENERATED_AT|HH24:MI}}")["inserted"], "{{GENERATED_AT|HH24:MI}}")
        with self.assertRaises(ServiceError):
            self.bench.word_insert_text("{{GROUP_END_N1_NO_BREAK:CAJA.ANIO}}")

    def test_library_warns_when_the_folder_page_is_not_the_page_items_page(self) -> None:
        (self.root / "demo" / "estado_cuenta").rename(self.root / "demo" / "P70 - estado_cuenta")
        entry = next(item for item in self.bench.library()["projects"] if item["code"] == "estado_cuenta")
        self.assertIn("P70", entry["page_mismatch"])
        self.assertIn("P71", entry["page_mismatch"])

    def test_sync_adds_the_constants_the_word_asks_for(self) -> None:
        report = self.root / "demo" / "estado_cuenta" / "generado" / "estado_cuenta.report.json"
        raw = json.loads(report.read_text(encoding="utf-8"))
        del raw["constants"]["SISTEMA"]
        report.write_text(json.dumps(raw), encoding="utf-8")
        self.bench.open("demo/estado_cuenta")
        result = self.bench.sync_project()
        self.assertTrue(result["changed"])
        self.assertIn("SISTEMA", json.loads(report.read_text(encoding="utf-8"))["constants"])

    def test_reloading_a_word_without_a_project_does_not_ask_to_close_anything(self) -> None:
        state = self.bench.target_word_state(str(Path(self._tmp.name) / "nuevo_reporte.docx"))
        self.assertFalse(state["open"])


class SyncAndJsonCommandTests(DemoCopy):
    def test_sync_command_adds_what_the_word_asks_for_and_answers_in_json(self) -> None:
        self.edit(lambda raw: raw["constants"].pop("SISTEMA"))
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_INVALID)
        self.assertIn("LAYOUT-PROJECT-042", codes(out))
        code, out, _ = run(["sincronizar", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK, out)
        envelope = json.loads(out)
        self.assertEqual(set(envelope) >= {"ok", "exit", "diagnostics", "data", "messages", "warnings"}, True)
        self.assertTrue(envelope["ok"])
        code, out, _ = run(["validate", "--json", "--project", str(self.folder)])
        self.assertEqual(code, EXIT_OK)
        self.assertIn("LAYOUT-PROJECT-111", codes(out))

    def test_sync_without_the_word_says_so(self) -> None:
        self.docx.unlink()
        code, out, _ = run(["sincronizar", "--json", "--project", str(self.folder)])
        self.assertNotEqual(code, EXIT_OK)
        self.assertIn("No se encontró el Word", json.loads(out)["diagnostics"][0]["message"])

    def test_a_usage_error_with_json_still_answers_in_json(self) -> None:
        code, out, err = run(["validate", "--json"])
        self.assertEqual(code, 2)
        self.assertEqual(json.loads(out)["exit"], 2)
        self.assertIn("--project", err)

    def test_every_json_command_uses_the_same_envelope(self) -> None:
        for argv in (["versiones", "--json", "--project", str(self.folder)],
                     ["revisar-sql", "--json", "--project", str(self.folder)],
                     ["validate", "--json", "--project", str(self.folder)]):
            with self.subTest(command=argv[0]):
                code, out, _ = run(argv)
                envelope = json.loads(out)
                self.assertEqual(envelope["exit"], code)
                self.assertEqual(envelope["ok"], code == EXIT_OK)
                for key in ("diagnostics", "data", "messages", "warnings"):
                    self.assertIn(key, envelope)


if __name__ == "__main__":
    unittest.main()
