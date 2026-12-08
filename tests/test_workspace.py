"""Organización proyectos/<nombre>/ con la carpeta generado/."""

from __future__ import annotations

import json
import shutil
import tempfile
import unittest
from pathlib import Path

from tests.support import private_project, private_project_test

from corporate_report_compiler.cli import main
from corporate_report_compiler.compiler import compile_project, validate_project
from corporate_report_compiler.gui import default_output
from corporate_report_compiler.workspace import (
    change_page,
    current_page,
    existing_page,
    files_to_replace,
    import_docx,
    page_items,
    page_placeholder_locations,
    rename_items,
    remove_temporary,
    temporary_files,
    workspace_outputs,
)


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "templates" / "estado_cuenta_layout.docx"
DEMO = ROOT / "proyectos" / "demo" / "estado_cuenta"
EXAMPLE = DEMO / "generado" / "estado_cuenta.report.json"


def add_parameters(project: Path, *entries: dict) -> None:
    """Agrega parámetros al .report.json, como lo haría la persona al declarar un filtro."""

    raw = json.loads(project.read_text(encoding="utf-8"))
    raw["parameters"] = list(raw.get("parameters") or []) + list(entries)
    project.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


class ImportDocxTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.base = Path(self.temporary.name)
        self.projects = self.base / "proyectos"
        self.source = self.base / "otra_carpeta" / "ventas.docx"
        self.source.parent.mkdir()
        shutil.copyfile(TEMPLATE, self.source)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def demo_copy(self) -> Path:
        """Copia de la demo estado_cuenta (parámetro P_COD_ALUMNO en el Page Item P71_COD_ALUMNO)."""

        folder = self.projects / "estado_cuenta"
        shutil.copytree(DEMO, folder)
        return folder / "generado" / "estado_cuenta.report.json"

    def test_reimport_proposes_previous_page_and_lists_pending_placeholders(self) -> None:
        self.assertIsNone(existing_page(self.source, self.projects))
        result = import_docx(self.source, projects_root=self.projects)
        project = result.paths.project
        add_parameters(project, {"name": "P_COD", "item": "PXX_COD", "type": "VARCHAR2"})
        found = page_placeholder_locations(result.paths.project_dir)
        self.assertTrue(found)
        self.assertTrue(all(path.name == "ventas.report.json" for path, _line, _items in found), found)
        self.assertTrue(all(item.startswith("PXX_") for _path, _line, items in found for item in items))

        self.assertIsNone(change_page(project, "42").error)
        self.assertEqual(existing_page(self.source, self.projects), "42")
        self.assertEqual(page_placeholder_locations(result.paths.project_dir), [])

    def test_change_page_renames_declared_items_everywhere(self) -> None:
        project = self.demo_copy()
        compiled = compile_project(project, project.parent, process_directory=project.parent.parent)
        self.assertTrue(compiled.valid, compiled.diagnostics.to_dict())
        process = project.parent.parent / "apex_process.sql"
        self.assertIn("P71_", process.read_text(encoding="utf-8"))
        self.assertEqual(current_page(project), "71")
        add_parameters(project, {"name": "P_EMPRESA", "item": "P0_EMPRESA", "type": "VARCHAR2"})  # página global

        change = change_page(project, "40")
        self.assertIsNone(change.error)
        self.assertEqual(change.old, "71")
        self.assertTrue(all(new.startswith("P40_") for new in change.renamed.values()))
        self.assertEqual(current_page(project), "40")
        for path in (project, process):
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("P71_", text)
            self.assertIn("P40_", text)
        self.assertIn("P0_EMPRESA", project.read_text(encoding="utf-8"))
        self.assertTrue(validate_project(project).valid)

        self.assertIsNotNone(change_page(project, "40").error)                         # ya está en 40
        self.assertIsNotNone(change_page(project, "abc").error)

    def test_rename_items_one_by_one(self) -> None:
        project = self.demo_copy()
        add_parameters(project, {"name": "P_ANIO", "item": "P71_ANIO", "type": "NUMBER"})
        items = page_items(project)
        self.assertEqual([item.item for item in items], ["P71_COD_ALUMNO", "P71_ANIO"])
        self.assertEqual(items[0].use, ":P_COD_ALUMNO (VARCHAR2)")

        change = rename_items(project, {"P71_COD_ALUMNO": "p71_alumno", "P71_ANIO": "P72_ANIO"})
        self.assertIsNone(change.error)
        self.assertEqual(change.renamed, {"P71_COD_ALUMNO": "P71_ALUMNO", "P71_ANIO": "P72_ANIO"})
        text = project.read_text(encoding="utf-8")
        self.assertIn('"P71_ALUMNO"', text)
        self.assertIn('"P72_ANIO"', text)
        self.assertNotIn("P71_COD_ALUMNO", text)
        self.assertTrue(validate_project(project).valid)

        swap = rename_items(project, {"P71_ALUMNO": "P72_ANIO", "P72_ANIO": "P71_ALUMNO"})   # intercambio
        self.assertIsNone(swap.error)
        self.assertIn('"P72_ANIO"', project.read_text(encoding="utf-8"))

        self.assertIn("mismo nombre", rename_items(project, {"P71_ALUMNO": "P72_ANIO"}).error)
        self.assertIn("no es un nombre", rename_items(project, {"P71_ALUMNO": "71_DNI"}).error)
        self.assertIn("no es un Page Item", rename_items(project, {"P99_NADA": "P99_X"}).error)
        self.assertIn("No hay cambios", rename_items(project, {"P71_ALUMNO": "P71_ALUMNO"}).error)

    def test_page_items_explain_project_defaults_and_rdf_initial_values(self) -> None:
        generated = self.projects / "valores" / "generado"
        generated.mkdir(parents=True)
        project = generated / "valores.report.json"
        project.write_text(json.dumps({
            "reports_model": "valores.reports.xml",
            "parameters": [
                {"name": "FONDO", "item": "P66_FONDO", "type": "VARCHAR2"},
                {"name": "CANTIDAD", "item": "P66_CANTIDAD", "type": "NUMBER", "default": 3},
            ],
        }), encoding="utf-8")
        (generated / "valores.reports.xml").write_text(
            """<report name="R"><data>
            <userParameter name="FONDO" datatype="character" initialValue="5"/>
            <userParameter name="CANTIDAD" datatype="number" initialValue="2"/>
            </data></report>""",
            encoding="utf-8",
        )

        notes = {item.item: item.note for item in page_items(project)}
        self.assertEqual(
            notes["P66_FONDO"],
            "RDF: inicial '5' (no se aplica si el item llega nulo)",
        )
        self.assertEqual(notes["P66_CANTIDAD"], "Compilador: predeterminado 3")

    def test_change_page_from_placeholder(self) -> None:
        result = import_docx(self.source, projects_root=self.projects)
        add_parameters(result.paths.project, {"name": "P_COD", "item": "PXX_COD", "type": "VARCHAR2"})
        self.assertEqual(current_page(result.paths.project), "XX")
        change = change_page(result.paths.project, "42")
        self.assertIsNone(change.error)
        self.assertEqual(current_page(result.paths.project), "42")
        self.assertEqual(page_placeholder_locations(result.paths.project_dir), [])

    def test_temporary_files_are_listed_and_removed(self) -> None:
        import_docx(self.source, projects_root=self.projects)
        import_docx(self.source, projects_root=self.projects, page="42", replace=True)    # guarda una versión
        folder = self.projects / "ventas"
        (folder / "generado" / "q_alumno.sql.bak").write_text("--", encoding="utf-8")    # de la herramienta anterior
        (folder / ".generado-abcd1234").mkdir()                                          # compilación cortada
        (folder / ".versiones" / ".nueva-abcd1234").mkdir()                              # versión cortada
        conversion = self.projects / "_temporal" / "rwconverter" / "pfr-xyz"
        conversion.mkdir(parents=True)
        (conversion / "pfr.xml").write_text("<report/>", encoding="utf-8")
        system_temp = self.base / "temp"
        (system_temp / "reports-xml-old").mkdir(parents=True)
        (system_temp / "otra-cosa").mkdir()

        items = temporary_files(self.projects, system_temp=system_temp)
        paths = {item.path for item in items}
        self.assertIn(conversion, paths)
        self.assertIn(folder / ".generado-abcd1234", paths)
        self.assertIn(folder / ".versiones" / ".nueva-abcd1234", paths)
        self.assertFalse(any(".versiones" in path.parts and not path.name.startswith(".nueva-") for path in paths))
        self.assertIn(system_temp / "reports-xml-old", paths)
        self.assertTrue(any(path.suffix == ".bak" for path in paths))
        self.assertNotIn(system_temp / "otra-cosa", paths)

        self.assertEqual(remove_temporary(items), [])
        self.assertEqual(temporary_files(self.projects, system_temp=system_temp), [])
        self.assertTrue((folder / "generado" / "ventas.report.json").is_file())          # el proyecto sigue
        self.assertEqual(len([path for path in (folder / ".versiones").iterdir()]), 1)   # y su versión también
        self.assertTrue((system_temp / "otra-cosa").is_dir())

    def test_docx_is_copied_into_folder_with_its_name(self) -> None:
        result = import_docx(self.source, projects_root=self.projects, page="42")

        self.assertFalse(result.diagnostics.has_errors, result.diagnostics.to_dict())
        folder = result.paths.project_dir
        self.assertEqual((folder / "ventas.docx").read_bytes(), self.source.read_bytes())
        project = json.loads(result.paths.project.read_text(encoding="utf-8"))
        self.assertEqual(project["schema"], "corporate-layout-project/1.0")
        self.assertEqual(project["template"], "../ventas.docx")
        self.assertEqual(project["queries"]["ALUMNO"], "q_alumno.sql")
        self.assertTrue((folder / "generado" / "q_alumno.sql").is_file())
        self.assertIn("SISTEMA", project["constants"])
        self.assertTrue(validate_project(result.paths.project).valid)

    def test_compile_splits_upload_file_from_generated_files(self) -> None:
        result = import_docx(self.source, projects_root=self.projects, page="42")
        project = result.paths.project
        output, process_directory = workspace_outputs(project)

        compiled = compile_project(project, output, process_directory=process_directory)

        self.assertTrue(compiled.valid, compiled.diagnostics.to_dict())
        folder = result.paths.project_dir
        self.assertEqual(
            {path.relative_to(folder).as_posix() for path in compiled.artifacts},
            {"apex_process.sql", "rpt_ventas.sql", "generado/layout.json", "generado/validation.json"},
        )

    def test_reupload_requires_replace_saves_a_version_and_keeps_other_files(self) -> None:
        first = import_docx(self.source, projects_root=self.projects, page="42")
        folder = first.paths.project_dir
        sql = folder / "generado" / "q_alumno.sql"
        sql.write_text("select edited from dual\n", encoding="utf-8")
        notes = folder / "notas.txt"
        notes.write_text("no tocar", encoding="utf-8")
        extra = folder / "generado" / "otro.txt"
        extra.write_text("tampoco", encoding="utf-8")

        refused = import_docx(self.source, projects_root=self.projects, page="42")
        self.assertIn("GUIDE-002", {item.code for item in refused.diagnostics.items})
        self.assertEqual(sql.read_text(encoding="utf-8"), "select edited from dual\n")

        result = import_docx(self.source, projects_root=self.projects, page="42", replace=True)

        self.assertFalse(result.diagnostics.has_errors, result.diagnostics.to_dict())
        version = result.version
        self.assertIsNotNone(version)
        self.assertEqual(version.file("generado/q_alumno.sql").read_text(encoding="utf-8"),
                         "select edited from dual\n")
        self.assertTrue(version.file("generado/ventas.report.json").is_file())
        self.assertTrue(version.file("ventas.docx").is_file())
        self.assertEqual(list(folder.rglob("*.bak")), [])
        self.assertEqual(notes.read_text(encoding="utf-8"), "no tocar")
        self.assertEqual(extra.read_text(encoding="utf-8"), "tampoco")

    def test_reimporting_the_copy_in_place_does_not_back_up_the_docx(self) -> None:
        first = import_docx(self.source, projects_root=self.projects)
        in_place = first.paths.docx

        self.assertNotIn(in_place, files_to_replace(in_place, self.projects))
        result = import_docx(in_place, projects_root=self.projects, replace=True)

        self.assertFalse(result.diagnostics.has_errors, result.diagnostics.to_dict())
        self.assertFalse((first.paths.generated_dir / "ventas.docx.bak").exists())
        self.assertTrue(in_place.is_file())

    @private_project_test
    def test_reports_filters_and_project_settings_survive_reimport(self) -> None:
        original = private_project("FCR118_E")
        source = self.source.parent / "FCR118_E.docx"
        shutil.copyfile(original / "FCR118_E.docx", source)
        xml = original / "generado" / "FCR118_E.reports.xml"

        first = import_docx(source, projects_root=self.projects, reports=xml, page="69")
        self.assertFalse(first.diagnostics.has_errors, first.diagnostics.to_dict())
        project = self.projects / "FCR118_E" / "generado" / "FCR118_E.report.json"
        raw = json.loads(project.read_text(encoding="utf-8"))
        self.assertEqual(raw["visibility"]["Q_1"]["all_any"], [
            ["MOV_CAR", "MOV_ABO", "CF_ACU_CAR_ANT", "CF_ACU_ABO_ANT"],
            ["CF_SALDO_INI8", "CF_SALDO_FIN8"],
        ])
        self.assertEqual({p["name"]: p["default"] for p in raw["parameters"] if "default" in p},
                         {"NUMERO1": 303, "NUMERO2": 306, "NUMERO3": 63})
        raw["visibility"]["Q_1"]["hide_empty_groups"] = False
        project.write_text(json.dumps(raw), encoding="utf-8")

        second = import_docx(source, projects_root=self.projects, replace=True)
        self.assertFalse(second.diagnostics.has_errors, second.diagnostics.to_dict())
        updated = json.loads(project.read_text(encoding="utf-8"))
        self.assertFalse(updated["visibility"]["Q_1"]["hide_empty_groups"])
        self.assertEqual(next(p["item"] for p in updated["parameters"] if p["name"] == "NUMERO1"),
                         "P69_NUMERO1")
        self.assertTrue((project.parent / "FCR118_E.reports.xml").is_file())

    def test_reports_visibility_requires_a_data_table(self) -> None:
        original = private_project("PFR201_3")
        source = self.source.parent / "PFR201_3.docx"
        shutil.copyfile(original / "PFR201_3.docx", source)
        xml = original / "generado" / "PFR201_3.reports.xml"

        result = import_docx(source, projects_root=self.projects, reports=xml, page="75")

        self.assertFalse(result.diagnostics.has_errors, result.diagnostics.to_dict())
        project = self.projects / "PFR201_3" / "generado" / "PFR201_3.report.json"
        raw = json.loads(project.read_text(encoding="utf-8"))
        self.assertNotIn("PRINCIPAL", raw["visibility"])

    def test_invalid_docx_changes_nothing(self) -> None:
        broken = self.base / "roto.docx"
        broken.write_bytes(b"no es un zip")

        result = import_docx(broken, projects_root=self.projects)

        self.assertTrue(result.diagnostics.has_errors)
        self.assertFalse((self.projects / "roto").exists())

    def test_cli_new_and_compile_without_output(self) -> None:
        self.assertEqual(main(["new", "--docx", str(self.source), "--projects-dir", str(self.projects), "--page", "42"]), 0)
        self.assertEqual(main(["new", "--docx", str(self.source), "--projects-dir", str(self.projects)]), 1)
        folder = self.projects / "P42 - ventas"                       # la carpeta lleva la página
        project = folder / "generado" / "ventas.report.json"
        self.assertEqual(main(["compile", "--project", str(project)]), 0)
        self.assertTrue((folder / "apex_process.sql").is_file())


class ReportsNamesTests(unittest.TestCase):
    def test_import_plans_the_formulas_that_only_the_visibility_uses(self) -> None:
        """Como al validar: una fórmula que solo usa el filtro de filas (y sus parámetros) entra al proyecto."""

        from types import SimpleNamespace

        from corporate_report_compiler.workspace import _reports_names

        column = lambda name: SimpleNamespace(query="Q", group="G_DET")       # noqa: E731
        model = SimpleNamespace(
            groups={"G_DET": ["MONTO", "TOT_ANT"]},
            columns={"MONTO": column("MONTO"), "TOT_ANT": column("TOT_ANT")},
            program_units={"g_detgroupfilter": "function G_DETGroupFilter return boolean is begin "
                                               "IF :TOT_ANT = 0 THEN RETURN (FALSE); END IF; return (TRUE); end;"},
            group_visibility={"G_CAB": [{"s": "CS_TOTAL"}]}, row_visibility={}, links=[])
        template = SimpleNamespace(queries={"Q": {"MONTO"}}, data_tables={"Q": object()})
        self.assertEqual(_reports_names(template, model), {"MONTO", "TOT_ANT", "CS_TOTAL"})


class LayoutTests(unittest.TestCase):
    def test_example_project_uses_the_layout(self) -> None:
        for name in ("estado_cuenta.docx", "apex_process.sql", "datos_prueba.sql", "rpt_estado_cuenta.sql"):
            self.assertTrue((DEMO / name).is_file(), name)
        # La guía de la demo vive en proyectos/demo/.
        self.assertTrue((DEMO.parent / "README.docx").is_file())
        for name in ("estado_cuenta.report.json", "layout.json", "validation.json"):
            self.assertTrue((EXAMPLE.parent / name).is_file(), name)

    def test_example_outputs_match_a_fresh_compilation(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            copy = Path(directory) / "estado_cuenta"
            shutil.copytree(DEMO, copy)
            project = copy / "generado" / "estado_cuenta.report.json"
            output, process_directory = workspace_outputs(project)
            result = compile_project(project, output, process_directory=process_directory)
            self.assertTrue(result.valid, result.diagnostics.to_dict())
            for relative in ("apex_process.sql", "rpt_estado_cuenta.sql", "generado/layout.json",
                             "generado/validation.json"):
                self.assertEqual((copy / relative).read_bytes(), (DEMO / relative).read_bytes(), relative)

    def test_default_output_inside_generated_folder(self) -> None:
        self.assertEqual(default_output(EXAMPLE), EXAMPLE.parent)

    def test_paths_cannot_escape_the_project_folder(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            copy = Path(directory) / "proyectos" / "estado_cuenta"
            shutil.copytree(DEMO, copy)
            shutil.copyfile(copy / "estado_cuenta.docx", Path(directory) / "proyectos" / "fuera.docx")
            project = copy / "generado" / "estado_cuenta.report.json"
            raw = json.loads(project.read_text(encoding="utf-8"))
            raw["template"] = "../../fuera.docx"
            project.write_text(json.dumps(raw), encoding="utf-8")
            result = validate_project(project)
            self.assertIn("PROJECT-005", {item.code for item in result.diagnostics.items})


class BoldLinesTests(unittest.TestCase):
    def test_errors_and_where_to_fix_them_are_bold(self) -> None:
        from corporate_report_compiler.gui import bold_lines

        text = "\n".join([
            "Página elegida: XX",                                   # 1
            "Reemplace XX por el número de página en:",             # 2 negrita
            "  generado/x.report.json:11  PXX_CHQ",                 # 3 negrita
            "  (apex_process.sql se rehace al Compilar.)",          # 4 nota
            "Page Items que deben existir en APEX:",                # 5
            "ERROR LAYOUT-PROJECT-014 — generado/x.report.json:11", # 6 negrita
            "parameters[1].item no es un Page Item válido.",        # 7 negrita
            "Solución: use P42_CHQ",                                # 8 negrita
            "",                                                     # 9
            "WARNING LAYOUT-REPORTS-014",                           # 10
            "Las fórmulas llaman a funciones.",                     # 11
            "",                                                     # 12
            "No válido: 1 error(es), 1 advertencia(s).",            # 13 negrita
        ])
        self.assertEqual(bold_lines(text), [2, 3, 6, 7, 8, 13])


if __name__ == "__main__":
    unittest.main()
