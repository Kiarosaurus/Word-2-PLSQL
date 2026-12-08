"""Importación del Modelo de Datos de Oracle Reports (XML de rwconverter)."""

from __future__ import annotations

import importlib.util
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.shared import Mm

from corporate_report_compiler.compiler import compile_project, validate_project
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.gui import _format_result
from corporate_report_compiler.layout_reader import read_layout_template
from corporate_report_compiler.reports_convert import convert_unit, plan_conversion
from corporate_report_compiler.reports_model import (
    ReportsColumn,
    ReportsModel,
    _configured_rwconverter_batch,
    _report_mask,
    _rwconverter_environment,
    load_reports_model,
    reports_xml,
)
from corporate_report_compiler.workspace import format_import, import_docx, workspace_outputs


ROOT = Path(__file__).resolve().parents[1]
FIXTURE = ROOT / "tests" / "fixtures" / "reports_demo.xml"
_spec = importlib.util.spec_from_file_location("layout_template_tool_r", ROOT / "tools" / "generate_layout_template.py")
tool = importlib.util.module_from_spec(_spec)
sys.modules[_spec.name] = tool
_spec.loader.exec_module(tool)


def build_docx(path: Path, cells: list[str], header: str = "{{FIELD:F_NOMBRE}}", total: str = "{{SUM:F_TOTAL_PEN}}") -> Path:
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    tool.run(tool.tight(document.add_paragraph(), "C"), "{{REPORT_TITLE}}")
    grid = tool.new_table(document, 1, [40, 60])
    tool.text_cell(grid.rows[0].cells[0], "Alumno :")
    tool.text_cell(grid.rows[0].cells[1], header)
    tool.spacer(document)
    tool.data_table(document, title="CUOTAS", title_span=2, headings=["N°", "Pensión", "Servicios"],
                    cells=cells, widths=[20, 30, 30], aligns=["C", "R", "R"], totals={1: total})
    raw = path.with_suffix(".raw.docx")
    document.save(raw)
    tool._normalize_docx_archive(raw, path)
    raw.unlink()
    return path


def build_sections_docx(path: Path) -> Path:
    """Una tabla de Word con dos secciones de datos, como un marco de Oracle Reports:
    título subrayado, total arriba de las filas, fila de grupo con subtotal, numeración
    por fila y una segunda consulta sin filas (se oculta)."""

    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    tool.run(tool.tight(document.add_paragraph(), "C"), "{{REPORT_TITLE}}")
    table = tool.new_table(document, 7, [20, 40, 30, 30])
    rows = table.rows
    title = rows[0].cells[0].merge(rows[0].cells[1])
    tool.text_cell(title, "CUOTAS PENDIENTES:", bold=True).runs[0].underline = True
    tool.text_cell(rows[0].cells[2], "Total:")
    tool.text_cell(rows[0].cells[3], "{{SUM:F_TOTAL_PEN}}", align="R")
    for cell, heading in zip(rows[1].cells, ["N°", "Ciclo", "Pensión", "Total cuota"]):
        tool.text_cell(cell, heading, bold=True)
    tool.text_cell(rows[2].cells[0], "{{FIELD:Q_CUOTAS.CICLO}}", bold=True)     # fila de grupo
    tool.text_cell(rows[2].cells[2], "{{SUM:F_TOTAL_PEN}}", align="R", bold=True)
    for cell, marker in zip(rows[3].cells, ["{{COLUMN:F_FILA}}", "{{COLUMN:Q_CUOTAS.CICLO}}", "{{COLUMN:F_PEN}}",
                                            "{{COLUMN:F_TOT_CUOTA}}"]):
        tool.text_cell(cell, marker, align="R")
    tool.text_cell(rows[4].cells[0], "Sin datos")
    tool.text_cell(rows[5].cells[0], "{{COLUMN:NRO_CUOTA2}}")
    tool.text_cell(rows[5].cells[2], "{{COLUMN:PENSION3}}")
    tool.text_cell(rows[6].cells[2], "{{SUM:PENSION3}}")
    raw = path.with_suffix(".raw.docx")
    document.save(raw)
    tool._normalize_docx_archive(raw, path)
    raw.unlink()
    return path


class RwConverterEnvironmentTests(unittest.TestCase):
    def test_reports_12c_domain_environment_is_loaded(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            home = Path(directory) / "FR_Home"
            tool = home / "bin" / "rwconverter.exe"
            domain = home / "user_projects" / "domains" / "base_domain"
            launcher = domain / "reports" / "bin" / "rwconverter.bat"
            reports_bat = domain / "reports" / "bin" / "reports.bat"
            tool.parent.mkdir(parents=True)
            launcher.parent.mkdir(parents=True)
            tool.touch()
            reports_bat.write_text("set ORACLE_HOME=ignored\n", encoding="utf-8")
            launcher.write_text(
                f"set DOMAIN_HOME={domain}\n"
                "set COMPONENT_NAME=reptools1\n"
                "set COMPONENT_CONFIG_PATH=%DOMAIN_HOME%\\config\\fmwconfig\\components\\ReportsToolsComponent\\%COMPONENT_NAME%\n"
                "set REPORTS_INSTANCE=%COMPONENT_CONFIG_PATH%\n"
                "set CA_GPREFS=%COMPONENT_CONFIG_PATH%\\tools\\admin\n",
                encoding="utf-8",
            )
            captured = {"ORACLE_HOME": str(home), "PATH": "reports-path"}
            with patch.dict(os.environ, {}, clear=True), patch(
                "corporate_report_compiler.reports_model._capture_batch_environment",
                return_value=captured,
            ) as capture:
                environment, found = _rwconverter_environment(tool)

            self.assertEqual(found, launcher)
            capture.assert_called_once()
            self.assertEqual(environment["REPORTS_INSTANCE"],
                             str(domain / "config" / "fmwconfig" / "components"
                                 / "ReportsToolsComponent" / "reptools1"))
            self.assertEqual(environment["CA_GPREFS"],
                             str(domain / "config" / "fmwconfig" / "components"
                                 / "ReportsToolsComponent" / "reptools1" / "tools" / "admin"))

    def test_unconfigured_generic_launcher_is_ignored(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            home = Path(directory) / "FR_Home"
            tool = home / "bin" / "rwconverter.exe"
            generic = home / "rwconverter.bat"
            tool.parent.mkdir(parents=True)
            tool.touch()
            generic.write_text("set DOMAIN_HOME=$$domain_home$$\nset COMPONENT_NAME=$$component_name$$\n",
                               encoding="utf-8")
            with patch.dict(os.environ, {"RWCONVERTER_BATCH": str(generic)}, clear=True):
                self.assertIsNone(_configured_rwconverter_batch(tool))


class ReportsModelTests(unittest.TestCase):
    def setUp(self) -> None:
        self.model = load_reports_model(FIXTURE, Diagnostics())

    def test_queries_keep_reports_names_in_select_order(self) -> None:
        self.assertEqual(self.model.queries["Q_ALUMNO"]["columns"], ["COD_ALUMNO", "NOMBRE1", "COSTO"])
        self.assertEqual(self.model.queries["Q_CUOTAS"]["columns"], ["NRO_CUOTA", "PENSION2", "SERVICIOS", "COD_ALUMNO1"])
        self.assertIn("P_COD", self.model.parameters)
        self.assertEqual(self.model.links[0]["childQuery"], "Q_CUOTAS")

    def test_field_names_and_origins_resolve_to_query_column(self) -> None:
        self.assertEqual(self.model.resolve("FIELD", "F_NOMBRE").marker, "Q_ALUMNO.NOMBRE1")
        self.assertEqual(self.model.resolve("FIELD", "nombre1").marker, "Q_ALUMNO.NOMBRE1")
        costo = self.model.resolve("FIELD", "F_COSTO")
        self.assertEqual((costo.marker, costo.mask), ("Q_ALUMNO.COSTO", "999,990.99"))   # N -> 9
        self.assertEqual(self.model.resolve("COLUMN", "F_PEN").marker, "Q_CUOTAS.PENSION2")
        self.assertEqual(self.model.resolve("FIELD", "P_COD").marker, "P_COD")

    def test_formula_and_placeholder_with_same_name_are_both_kept(self) -> None:
        xml = """<report name="R"><data><dataSource name="Q">
          <select>select 1 a, 2 b from dual</select>
          <group name="G"><dataItem name="a"/><dataItem name="b"/>
            <summary name="sa" source="a" function="sum" reset="G"/>
            <placeholder name="saldo" source="saldoformula" datatype="number"/>
            <formula name="saldo1" source="saldo1formula" datatype="character"/>
            <placeholder name="saldo1" source="saldo1formula0198" datatype="number"/>
          </group></dataSource></data><programUnits>
          <function name="saldo1formula"><textSource>function saldo1Formula return Char is
begin
SRW.REFERENCE(:sa);
SRW.DO_SQL('select nvl(:sa,0) into :saldo from dual');
COMMIT;
RETURN('');
end;</textSource></function>
          </programUnits></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            model = load_reports_model(path, Diagnostics())
            self.assertEqual(model.columns["SALDO1"].kind, "placeholder")
            self.assertEqual(model.columns["SALDO1$F"].kind, "formula")
            plan = plan_conversion(model, {"SALDO"})
            self.assertEqual(plan.placeholders["SALDO"]["by"], ["SALDO1$F"])
            self.assertEqual(plan.formulas["SALDO1$F"]["f"], "saldo1formula")

    def test_summaries_carry_the_query_of_their_reset_group(self) -> None:
        xml = """<report name="R"><data>
          <dataSource name="P"><select>select 1 k from dual</select>
            <group name="G_P"><dataItem name="k"/>
              <summary name="tot_p" source="v" function="sum" reset="G_P"/></group></dataSource>
          <dataSource name="Q"><select>select 1 k2, 5 v from dual</select>
            <group name="G_Q"><dataItem name="k2"/><dataItem name="v"/></group></dataSource>
          <summary name="tot_r" source="v" function="sum" reset="report"/>
          <link parentGroup="G_P" parentColumn="k" childQuery="Q" childColumn="k2" condition="eq"/>
          </data></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            plan = plan_conversion(load_reports_model(path, Diagnostics()), {"TOT_P", "TOT_R"})
            self.assertEqual(plan.summaries["TOT_P"], {"q": "Q", "s": "V", "f": "sum", "rq": "P"})
            self.assertEqual(plan.summaries["TOT_R"], {"q": "Q", "s": "V", "f": "sum", "rq": None})

    def test_accented_reports_names_get_ascii_internal_names(self) -> None:
        xml = """<report name="R"><data>
          <dataSource name="DEMOSTRACIÓN"><select>select 'AÑO' a, 1 b from dual</select>
            <group name="G_DEMO"><dataItem name="a"/><dataItem name="b"/>
              <formula name="CF_CONCLUSIÓN" source="cf_conclusiónformula" datatype="character"/>
            </group></dataSource></data><programUnits>
          <function name="cf_conclusiónformula"><textSource>function CF_CONCLUSIÓNFormula return Char is
  -- comentario con tilde: canción
begin
  return(:A || 'Conclusión');
end;</textSource></function></programUnits></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            model = load_reports_model(path, Diagnostics())
            self.assertEqual(list(model.queries), ["DEMOSTRACION"])
            self.assertEqual(model.columns["CF_CONCLUSION"].unit, "cf_conclusionformula")
            code = model.program_units["cf_conclusionformula"]
            self.assertIn("function CF_CONCLUSIONFormula", code)
            self.assertIn("'Conclusión'", code)              # los textos no se tocan
            self.assertIn("canción", code)                   # ni los comentarios
            self.assertIn("'AÑO'", model.queries["DEMOSTRACION"]["sql"])
            self.assertEqual(model.resolve("FIELD", "CF_CONCLUSION").marker, "DEMOSTRACION.CF_CONCLUSION")

    def test_break_groups_format_triggers_and_null_values_come_from_the_rdf(self) -> None:
        from corporate_report_compiler.reports_convert import with_break_order
        xml = """<report name="R"><data><dataSource name="D">
          <select>select a, b, c, v from t group by a, b, c, v</select>
          <group name="G_A"><dataItem name="a"/>
            <summary name="CS_A" source="v" function="sum" reset="G_A" valueIfNull="0"/></group>
          <group name="G_B"><dataItem name="b" breakOrder="descending"/>
            <summary name="CS_B" source="v" function="sum" reset="G_B"/></group>
          <group name="G_C"><dataItem name="c"/><dataItem name="v" oracleDatatype="number" valueIfNull="0.00"/></group>
          </dataSource></data>
          <layout><section name="main"><body>
            <repeatingFrame name="R_B" source="G_B"><advancedLayout formatTrigger="r_bformattrigger"/></repeatingFrame>
            <repeatingFrame name="R_C" source="G_C"><advancedLayout formatTrigger="r_cformattrigger"/></repeatingFrame>
          </body></section></layout>
          <programUnits>
          <function name="r_bformattrigger"><textSource>function R_BFormatTrigger return boolean is
begin
  if nvl(:cs_b,0) &lt;&gt; 0 then return (TRUE); else return (FALSE); end if;
  RETURN NULL;
end;</textSource></function>
          <function name="r_cformattrigger"><textSource>function R_CFormatTrigger return boolean is
begin
  if nvl(:v,0) = 0 then return (FALSE); else return (TRUE); end if;
end;</textSource></function></programUnits></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            model = load_reports_model(path, Diagnostics())
        # Grupos de ruptura: todos menos el último; sin breakOrder = ascendente.
        self.assertEqual(model.break_order, {"D": [("A", False), ("B", True)]})
        self.assertEqual(with_break_order("select a,b from t", [(1, False), (2, True)]),
                         "select a,b from t\nORDER BY 1, 2 DESC")
        self.assertEqual(with_break_order("select a from t order by x -- fin", [(1, False)]),
                         "select a from t order by 1, x -- fin")
        # Disparadores: total del grupo (con su grupo padre en la clave) y filas en 0.
        self.assertEqual(model.group_visibility["D"][0]["g"], ["A", "B"])
        self.assertEqual((model.group_visibility["D"][0]["op"], model.group_visibility["D"][0]["v"]), ("<>", 0))
        self.assertEqual(model.row_display, {"D": [["V"]]})
        # «Valor si es nulo».
        self.assertEqual(model.null_values, {"CS_A": "0", "V": "0.00"})

    def test_reports_numeric_sign_tokens_are_valid_to_char_masks(self) -> None:
        self.assertEqual(_report_mask("-NNNN,NNN,NN0.00"), "9999,999,990.00")
        self.assertEqual(_report_mask("-$NNNN.NN"), "$9999.99")
        self.assertEqual(_report_mask("+NNNN"), "S9999")
        self.assertEqual(_report_mask("DD-MM-YYYY"), "DD-MM-YYYY")

    def test_summaries_and_formulas(self) -> None:
        total = self.model.resolve("SUM", "F_TOTAL_PEN")
        self.assertEqual(total.marker, "Q_CUOTAS.PENSION2")       # total sum -> la tabla suma la columna origen
        self.assertEqual(self.model.resolve("SUM", "F_CANT").marker, "Q_CUOTAS.CS_CUOTAS")   # count: lo calcula el motor
        self.assertEqual(self.model.resolve("FIELD", "F_DOBLE").marker, "Q_ALUMNO.CF_DOBLE")
        self.assertEqual(self.model.resolve("FIELD", "F_ETIQ").marker, "Q_ALUMNO.CP_ETIQUETA")
        self.assertIn("doble(:costo)", self.model.columns["CF_DOBLE"].formula_code)
        self.assertEqual((self.model.columns["COSTO"].datatype, self.model.columns["CF_ETIQUETA"].datatype), ("N", "T"))

    def test_unknown_names(self) -> None:
        self.assertIsNone(self.model.resolve("COLUMN", "NO_EXISTE"))
        self.assertIn("F_NOMBRE", self.model.suggestions("F_NOMBR"))

    def test_orphan_group_filter_is_inferred_only_by_exact_group_convention(self) -> None:
        xml = """<report name="R"><data><dataSource name="Q">
          <select>select 1 saldo from dual</select>
          <group name="G"><formula name="CF_SALDO" source="cf_saldoformula" datatype="number"/></group>
          </dataSource></data><programUnits>
          <function name="ggroupfilter"><textSource>function GGroupFilter return boolean is
begin
  if trunc(:CF_SALDO) > 0 then
    return (TRUE);
  else
    return (FALSE);
  end if;
end;</textSource></function>
          </programUnits></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            model = load_reports_model(path, Diagnostics())
            self.assertEqual(model.row_visibility, {
                "Q": [{"s": "CF_SALDO", "op": ">", "v": 0, "trunc": True, "group": "G"}],
            })

            # El nombre XML por sí solo no basta: la función declarada también
            # debe pertenecer exactamente al grupo.
            path.write_text(xml.replace("function GGroupFilter", "function OtherGroupFilter"), encoding="utf-8")
            self.assertEqual(load_reports_model(path, Diagnostics()).row_visibility, {})

    def test_xml_is_used_directly_and_other_files_are_rejected(self) -> None:
        self.assertEqual(reports_xml(FIXTURE, Diagnostics()), FIXTURE)
        diagnostics = Diagnostics()
        self.assertIsNone(reports_xml(Path("reporte.txt"), diagnostics))
        self.assertIn("REPORTS-003", {item.code for item in diagnostics.items})


class ReportsConvertTests(unittest.TestCase):
    def test_non_detail_formulas_keep_all_parent_group_keys(self) -> None:
        model = ReportsModel("GROUPS")
        model.group_order["Q"] = ["G_YEAR", "G_MONTH", "G_DETAIL"]
        model.groups.update({"G_YEAR": ["YR"], "G_MONTH": ["MO"], "G_DETAIL": ["SEQ"]})
        for name, group in [("YR", "G_YEAR"), ("MO", "G_MONTH"), ("SEQ", "G_DETAIL")]:
            model.columns[name] = ReportsColumn(name, "Q", group, "column")
        for name, group, source in [("CF_MONTH", "G_MONTH", "MO"), ("CF_ROW", "G_DETAIL", "SEQ")]:
            unit = name.lower()
            model.columns[name] = ReportsColumn(name, "Q", group, "formula", unit=unit)
            model.program_units[unit] = f"function {unit} return varchar2 is begin return :{source}; end;"
        model.queries["Q"] = {"sql": "select 1 YR, '01' MO, 1 SEQ from dual", "columns": ["YR", "MO", "SEQ"]}
        plan = plan_conversion(model, {"CF_MONTH", "CF_ROW"})
        self.assertEqual(plan.formulas["CF_MONTH"]["g"], ["YR", "MO"])
        self.assertNotIn("g", plan.formulas["CF_ROW"])

    def setUp(self) -> None:
        self.model = load_reports_model(FIXTURE, Diagnostics())

    def test_report_summary_of_summary_is_not_multiplied_by_row_count(self) -> None:
        self.model.columns["CS_INNER"] = ReportsColumn(
            "CS_INNER", "Q_CUOTAS", None, "summary", source="NRO_CUOTA",
            function="sum", datatype="N", reset="REPORT")
        self.model.columns["CS_OUTER"] = ReportsColumn(
            "CS_OUTER", "Q_CUOTAS", None, "summary", source="CS_INNER",
            function="sum", datatype="N", reset="REPORT")
        plan = plan_conversion(self.model, {"CS_OUTER"})
        self.assertEqual(plan.summaries["CS_OUTER"],
                         {"q": "Q_CUOTAS", "s": "NRO_CUOTA", "f": "sum", "rq": None})

    def test_report_summary_of_group_summary_is_not_multiplied_by_row_count(self) -> None:
        # FCR119: CS_SALDO (reset report) = sum(CS_saldo2D), y CS_saldo2D = sum(SALDO8)
        # con reset en el grupo demo2. Reports suma una vez por instancia de demo2.
        query = "Q_CUOTAS"
        order = self.model.group_order.setdefault(query, [])
        order[:] = ["G_PADRE", "G_HIJO"]
        self.model.columns["CS_GRUPO"] = ReportsColumn(
            "CS_GRUPO", query, "G_PADRE", "summary", source="NRO_CUOTA",
            function="sum", datatype="N", reset="G_PADRE")
        self.model.columns["CS_REPORTE"] = ReportsColumn(
            "CS_REPORTE", query, None, "summary", source="CS_GRUPO",
            function="sum", datatype="N", reset="REPORT")
        self.model.columns["CS_NIETO"] = ReportsColumn(
            "CS_NIETO", query, "G_HIJO", "summary", source="CS_GRUPO",
            function="sum", datatype="N", reset="G_HIJO")
        plan = plan_conversion(self.model, {"CS_REPORTE", "CS_NIETO"})
        self.assertEqual(plan.summaries["CS_REPORTE"]["s"], "NRO_CUOTA")
        # Un ámbito interior al del total interno no se reduce.
        self.assertEqual(plan.summaries["CS_NIETO"]["s"], "CS_GRUPO")

    def test_plan_converts_formulas_placeholders_summaries_and_links(self) -> None:
        plan = plan_conversion(self.model, {"NOMBRE1", "CF_DOBLE", "CP_ETIQUETA", "CF_TOTAL_CUOTA", "CS_CUOTAS"})
        self.assertEqual(plan.formulas["CF_DOBLE"], {"q": "Q_ALUMNO", "t": "N", "f": "cf_dobleformula"})
        self.assertEqual(plan.placeholders["CP_ETIQUETA"], {"t": "T", "by": ["CF_ETIQUETA"]})
        self.assertEqual(plan.summaries["CS_CUOTAS"], {"q": "Q_CUOTAS", "s": "NRO_CUOTA", "f": "count", "rq": None})
        self.assertEqual(plan.filters, {"Q_CUOTAS": [{"c": "COD_ALUMNO1", "op": "eq", "p": "COD_ALUMNO"}]})
        self.assertEqual(plan.query_formulas, {"Q_ALUMNO": ["CF_DOBLE", "CF_ETIQUETA"], "Q_CUOTAS": ["CF_TOTAL_CUOTA"]})
        self.assertEqual(plan.queries, {"Q_ALUMNO", "Q_CUOTAS"})
        self.assertEqual(plan.pending, [])
        units = {unit.name: unit for unit in plan.units}
        self.assertEqual(set(units), {"cf_dobleformula", "doble", "cf_etiquetaformula", "cf_total_cuotaformula"})
        self.assertEqual(units["doble"].spec, "function doble(p_valor in number) return number;")
        self.assertIn("rr_costo NUMBER := rpt_layout.num('COSTO');", units["cf_dobleformula"].body)
        self.assertIn("return doble(rr_costo);", units["cf_dobleformula"].body)
        body = units["cf_etiquetaformula"].body
        self.assertIn("rr_cp_etiqueta VARCHAR2(4000);", body)                  # solo se asigna: sin leerlo
        self.assertIn("rr_cp_etiqueta := 'Alumno: ' || rr_nombre1; rpt_layout.set_txt('CP_ETIQUETA', rr_cp_etiqueta);", body)

    def test_unconvertible_code_becomes_a_stub(self) -> None:
        plan = plan_conversion(self.model, {"CF_AVISO"})
        unit = plan.units[0]
        self.assertIn("SRW", unit.stub)
        self.assertIn("RETURN NULL;", unit.body)
        self.assertIn("--     srw.message(100, 'aviso');", unit.body)
        self.assertIn("codigo_reports/cf_avisoformula.sql", plan.pending[0])

    def test_into_lists_strings_and_comments(self) -> None:
        code = """function CF_XFormula return Char is
  x varchar2(10);
begin
  select 'a:b', nombre into x, :CP_ETIQUETA from t where c = :P_COD; -- :NOMBRE1 no
  return x || ':COSTO';
end;"""
        result = convert_unit("cf_xformula", code, self.model)
        body = result.unit.body
        self.assertIn("into x, rr_cp_etiqueta from t where c = rr_p_cod; rpt_layout.set_txt('CP_ETIQUETA', rr_cp_etiqueta);", body)
        self.assertIn("-- :NOMBRE1 no", body)
        self.assertIn("':COSTO'", body)
        self.assertEqual((result.reads, result.assigns), ({"P_COD"}, {"CP_ETIQUETA"}))

    def test_safe_srw_select_into_assigns_placeholder(self) -> None:
        self.model.parameters["MES"] = {"datatype": "character"}
        self.model.columns["MESS"] = ReportsColumn(
            "MESS", "Q_ALUMNO", None, "placeholder", datatype="T")
        code = """function mess1Formula return Char is
begin
  SRW.REFERENCE(:MES);
  SRW.DO_SQL('select nom_mes into :MESS from meses where num_mes=:MES');
  COMMIT;
  RETURN('');
end;"""
        result = convert_unit("mess1formula", code, self.model)
        self.assertIsNone(result.unit.stub)
        self.assertEqual((result.reads, result.assigns), ({"MES"}, {"MESS"}))
        self.assertIn("select nom_mes into rr_mess from meses where num_mes=rr_mes;", result.unit.body)
        self.assertIn("rpt_layout.set_txt('MESS', rr_mess);", result.unit.body)
        self.assertNotIn("COMMIT", result.unit.body.upper())
        self.assertNotIn("SRW", result.unit.body.upper())


    def test_srw_select_into_rule_is_general_not_per_placeholder(self) -> None:
        self.model.parameters["FONDO"] = {"datatype": "character"}
        for name in ("TITULO", "SALDO_A", "SALDO_B"):
            self.model.columns[name] = ReportsColumn(name, "Q_ALUMNO", None, "placeholder", datatype="T")
        # Mayúsculas, comillas escapadas, varias líneas y dos destinos.
        code = """function f1 return Char is
begin
  SRW.DO_SQL('SELECT DECODE(:FONDO,''1'',''EJERCITO'',''OTRO'')
              INTO :TITULO FROM DUAL');
  srw.do_sql ( 'select 1, 2 into :saldo_a, :saldo_b from dual;' ) ;
  RETURN('');
end;"""
        result = convert_unit("f1", code, self.model)
        self.assertIsNone(result.unit.stub)
        self.assertEqual(result.assigns, {"TITULO", "SALDO_A", "SALDO_B"})
        self.assertIn("'1','EJERCITO','OTRO'", result.unit.body)
        self.assertNotIn("SRW", result.unit.body.upper())

    def test_comment_after_final_end_keeps_the_semicolon_before_it(self) -> None:
        # FCR200_A: código viejo comentado después del END; antes salía «*/;» (PLS-00103).
        for tail, expected in (("end;\n/*\nbegin\n  RETURN(:P_COD);\nend;\n*/", "end;\n/*"),
                               ("end\n/* viejo */", "end;\n/* viejo */"),
                               ("end\n-- viejo", "end;\n-- viejo")):
            code = f"function f4 return Char is\nbegin\n  RETURN(:P_COD);\n{tail}"
            body = convert_unit("f4", code, self.model).unit.body
            self.assertIn(expected, body)
            self.assertNotIn("*/;", body)
            self.assertFalse(body.rstrip().endswith("-- viejo;"))

    def test_srw_reference_alone_is_only_a_dependency(self) -> None:
        code = """function f2 return Char is
begin
  SRW.REFERENCE(:P_COD);
  RETURN(:P_COD);
end;"""
        result = convert_unit("f2", code, self.model)
        self.assertIsNone(result.unit.stub)
        self.assertEqual(result.reads, {"P_COD"})

    def test_dynamic_or_non_select_srw_do_sql_stays_pending(self) -> None:
        for statement in ("SRW.DO_SQL('delete from t where c = 1');",
                          "SRW.DO_SQL('select 1 into :CP_ETIQUETA from ' || :P_COD);"):
            code = f"function f3 return Char is\nbegin\n  {statement}\n  RETURN('');\nend;"
            self.assertIsNotNone(convert_unit("f3", code, self.model).unit.stub, statement)


class ReportsSectionsTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.model = load_reports_model(FIXTURE, Diagnostics())

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def test_parent_column_binds_are_taken_from_the_parent_row(self) -> None:
        plan = plan_conversion(self.model, {"NRO_CUOTA2"})
        self.assertEqual(plan.query_refs, {"Q_VACIA": ["COD_ALUMNO"]})
        self.assertIn("Q_ALUMNO", plan.queries)                              # la consulta padre entra al proyecto

    def test_running_summary_is_detected(self) -> None:
        plan = plan_conversion(self.model, {"CS_FILA", "CS_CUOTAS"})
        self.assertEqual(plan.summaries["CS_FILA"], {"q": "Q_CUOTAS", "s": "NRO_CUOTA", "f": "count", "rq": None, "run": True})
        self.assertNotIn("run", plan.summaries["CS_CUOTAS"])               # total a nivel de reporte

    def test_one_word_table_with_several_queries_groups_and_totals_on_top(self) -> None:
        diagnostics = Diagnostics()
        template = read_layout_template(build_sections_docx(self.root / "s.docx"), diagnostics, self.model)
        self.assertIsNotNone(template, diagnostics.to_dict())
        self.assertNotIn("LAYOUT-STYLE-002", {item.code for item in diagnostics.items})
        blocks = [block for block in template.layout["body"] if block["k"] == "D"]
        self.assertEqual([block["q"] for block in blocks], ["Q_CUOTAS", "Q_VACIA"])
        cuotas, vacia = blocks
        self.assertEqual([row.get("g") for row in cuotas["hd"]], [None, None, ["CICLO"]])   # fila de grupo
        self.assertEqual(cuotas["sm"], ["PENSION2"])
        self.assertTrue(cuotas["hs"] and cuotas["he"])                        # total arriba; se oculta si vacía
        self.assertEqual(len(vacia["hd"]), 1)                                 # «Sin datos» es su título
        self.assertEqual(len(vacia["ft"]), 1)
        text = json.dumps(cuotas, ensure_ascii=False)
        self.assertIn('"t": "CUOTAS PENDIENTES:", "f": 2, "s": 7.0, "c": "000000", "u": 1', text)
        self.assertIn("{{COLUMN:Q_CUOTAS.CS_FILA}}", text)

    def test_column_titles_can_follow_a_group_row(self) -> None:
        document = Document()
        document.sections[0].page_width, document.sections[0].page_height = Mm(210), Mm(297)
        table = tool.new_table(document, 3, [40, 40])
        tool.text_cell(table.rows[0].cells[0], "{{FIELD:Q_CUOTAS.NRO_CUOTA}}")
        tool.text_cell(table.rows[1].cells[0], "Encabezado")
        tool.text_cell(table.rows[2].cells[0], "{{COLUMN:F_PEN}}")
        path = self.root / "g.docx"
        document.save(self.root / "g.raw.docx")
        tool._normalize_docx_archive(self.root / "g.raw.docx", path)
        diagnostics = Diagnostics()
        template = read_layout_template(path, diagnostics, self.model)
        self.assertIsNotNone(template, diagnostics.to_dict())
        table = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertEqual([row.get("g") for row in table["hd"]], [["NRO_CUOTA"], ["NRO_CUOTA"]])
        self.assertEqual([row.get("gh") for row in table["hd"]], [None, True])


class ReportsImportTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def test_reader_rewrites_markers_and_reports_unknown_columns(self) -> None:
        model = load_reports_model(FIXTURE, Diagnostics())
        docx = build_docx(self.root / "r.docx", ["{{COLUMN:NRO_CUOTA}}", "{{COLUMN:F_PEN}}", "{{COLUMN:NO_EXISTE}}"])
        diagnostics = Diagnostics()
        self.assertIsNone(read_layout_template(docx, diagnostics, model))
        error = next(item for item in diagnostics.items if item.code == "LAYOUT-TOKEN-009")
        self.assertIn("NO_EXISTE", error.message)

        docx = build_docx(self.root / "ok.docx", ["{{COLUMN:NRO_CUOTA}}", "{{COLUMN:F_PEN}}", "{{COLUMN:SERVICIOS|FM990D00}}"])
        diagnostics = Diagnostics()
        template = read_layout_template(docx, diagnostics, model)
        self.assertIsNotNone(template, diagnostics.to_dict())
        self.assertEqual(template.data_tables, ["Q_CUOTAS"])
        text = json.dumps(template.layout, ensure_ascii=False)
        self.assertIn("{{COLUMN:Q_CUOTAS.PENSION2|999,990.99}}", text)        # máscara tomada de Reports
        self.assertIn("{{COLUMN:Q_CUOTAS.SERVICIOS|FM990D00}}", text)         # la máscara escrita prevalece
        self.assertIn("{{SUM:Q_CUOTAS.PENSION2|999,990.00}}", text)
        self.assertIn("{{FIELD:Q_ALUMNO.NOMBRE1}}", text)

    def test_auto_markers_infer_field_detail_and_total_from_rdf_context(self) -> None:
        model = load_reports_model(FIXTURE, Diagnostics())
        docx = build_docx(
            self.root / "auto.docx",
            ["{{AUTO:NRO_CUOTA}}", "{{AUTO:F_PEN}}", "{{AUTO:SERVICIOS|FM990D00}}"],
            header="{{AUTO:F_NOMBRE}}",
            total="{{AUTO:F_TOTAL_PEN}}",
        )
        diagnostics = Diagnostics()
        template = read_layout_template(docx, diagnostics, model)
        self.assertIsNotNone(template, diagnostics.to_dict())
        text = json.dumps(template.layout, ensure_ascii=False)
        self.assertIn("{{FIELD:Q_ALUMNO.NOMBRE1}}", text)
        self.assertIn("{{COLUMN:Q_CUOTAS.NRO_CUOTA}}", text)
        self.assertIn("{{COLUMN:Q_CUOTAS.PENSION2|999,990.99}}", text)
        self.assertIn("{{COLUMN:Q_CUOTAS.SERVICIOS|FM990D00}}", text)
        self.assertIn("{{SUM:Q_CUOTAS.PENSION2|999,990.00}}", text)
        self.assertNotIn("{{AUTO:", text)

    def test_auto_marker_without_rdf_or_with_ambiguous_rows_requires_override(self) -> None:
        without_model = build_docx(
            self.root / "without-model.docx",
            ["{{AUTO:NRO_CUOTA}}", "{{AUTO:F_PEN}}", "{{AUTO:SERVICIOS}}"],
        )
        diagnostics = Diagnostics()
        self.assertIsNone(read_layout_template(without_model, diagnostics))
        self.assertIn("LAYOUT-TOKEN-010", {item.code for item in diagnostics.items})

        document = Document()
        document.sections[0].page_width, document.sections[0].page_height = Mm(210), Mm(297)
        table = tool.new_table(document, 2, [40, 40])
        tool.text_cell(table.rows[0].cells[0], "{{AUTO:NRO_CUOTA}}")
        tool.text_cell(table.rows[1].cells[0], "{{AUTO:F_PEN}}")
        raw, path = self.root / "ambiguous.raw.docx", self.root / "ambiguous.docx"
        document.save(raw)
        tool._normalize_docx_archive(raw, path)
        raw.unlink()
        diagnostics = Diagnostics()
        self.assertIsNone(read_layout_template(path, diagnostics, load_reports_model(FIXTURE, Diagnostics())))
        self.assertIn("LAYOUT-TOKEN-010", {item.code for item in diagnostics.items})

    def test_import_creates_queries_with_reports_sql_and_compiles(self) -> None:
        docx = build_docx(self.root / "boleta.docx", ["{{COLUMN:NRO_CUOTA}}", "{{COLUMN:F_PEN}}", "{{COLUMN:F_TOT_CUOTA}}"],
                          header="{{FIELD:F_ETIQ}} {{FIELD:F_DOBLE}}", total="{{SUM:F_CANT}}")
        result = import_docx(docx, projects_root=self.root / "proyectos", page="71", reports=FIXTURE)
        self.assertFalse(result.diagnostics.has_errors, result.diagnostics.to_dict())
        self.assertEqual(result.notes, ())                                     # nada pendiente a mano
        self.assertEqual(len(result.skipped), 1)                               # Q_VACIA: nadie la usa
        self.assertTrue(result.skipped[0].startswith("Q_VACIA: "), result.skipped)
        self.assertIn("no se imprime en el reporte original", result.skipped[0])
        self.assertIn("NO SE COPIARON", format_import(result, "71"))
        generated = self.root / "proyectos" / "boleta" / "generado"
        query = (generated / "q_q_cuotas.sql").read_text(encoding="utf-8")
        self.assertIn("c.pension pen", query)                                  # SQL real de Reports
        self.assertIn("COD_ALUMNO1 eq COD_ALUMNO", query)                      # Data Link: lo aplica el motor
        self.assertTrue((generated / "boleta.reports.xml").is_file())
        project = json.loads((generated / "boleta.report.json").read_text(encoding="utf-8"))
        self.assertEqual(project["reports_model"], "boleta.reports.xml")
        self.assertNotIn("reports_code", project)
        self.assertEqual(project["queries"], {"Q_ALUMNO": "q_q_alumno.sql", "Q_CUOTAS": "q_q_cuotas.sql"})
        self.assertEqual(project["parameters"], [{"name": "P_COD", "item": "P71_COD", "type": "VARCHAR2", "required": False}])

        report = generated / "boleta.report.json"
        output, process_directory = workspace_outputs(report)
        compiled = compile_project(report, output, process_directory=process_directory)
        self.assertTrue(compiled.valid, compiled.diagnostics.to_dict())
        package = (self.root / "proyectos" / "boleta" / "rpt_boleta.sql").read_text(encoding="utf-8")
        self.assertIn("l_names.append('PENSION2');", package)
        self.assertIn("l_query.put('columns', l_names);", package)
        spec = package[:package.index("CREATE OR REPLACE PACKAGE BODY")]
        self.assertIn("    function CF_DOBLEFormula return Number;", spec)
        self.assertIn("    function doble(p_valor in number) return number;", spec)
        self.assertIn("rr_costo NUMBER := rpt_layout.num('COSTO');", package)
        self.assertIn("""l_query.put('filters', JSON_ARRAY_T.parse(q'~[{"c":"COD_ALUMNO1","op":"eq","p":"COD_ALUMNO"}]~'));""", package)
        self.assertIn("""l_query.put('formulas', JSON_ARRAY_T.parse(q'~["CF_TOTAL_CUOTA"]~'));""", package)
        self.assertIn("p_model   => ", package)
        layout = json.loads((generated / "layout.json").read_text(encoding="utf-8"))
        self.assertEqual(layout["reports"]["model"]["package"], "RPT_BOLETA")
        self.assertIn("{{SUM:Q_CUOTAS.CS_CUOTAS}}", json.dumps(layout["layout"]))

    def test_unconvertible_formula_gets_a_file_to_fix(self) -> None:
        docx = build_docx(self.root / "f.docx", ["{{COLUMN:NRO_CUOTA}}", "{{COLUMN:F_PEN}}", "{{COLUMN:SERVICIOS}}"],
                          header="{{FIELD:CF_AVISO}}")
        result = import_docx(docx, projects_root=self.root / "proyectos", page="71", reports=FIXTURE)
        self.assertTrue(any("codigo_reports/cf_avisoformula.sql" in note for note in result.notes), result.notes)
        generated = self.root / "proyectos" / "f" / "generado"
        fix = generated / "codigo_reports" / "cf_avisoformula.sql"
        self.assertIn("srw.message(100, 'aviso');", fix.read_text(encoding="utf-8"))
        project = generated / "f.report.json"
        self.assertEqual(json.loads(project.read_text(encoding="utf-8"))["reports_code"], "codigo_reports")
        validated = validate_project(project)
        self.assertTrue(validated.valid, validated.diagnostics.to_dict())
        self.assertIn("LAYOUT-REPORTS-011", {item.code for item in validated.diagnostics.items})
        summary = _format_result(validated)                                    # lo que muestra la GUI
        self.assertTrue(summary.startswith("PÁGINA APEX Y PAGE ITEMS\n" + "=" * 24 + "\nPágina elegida: 71\n"))
        self.assertIn("  P71_COD  VARCHAR2  -> :P_COD", summary)                     # recordatorio de Page Items
        self.assertIn("CÓDIGO DE ORACLE REPORTS", summary)
        self.assertIn("FALTA INSERTAR O REVISAR:", summary)
        self.assertIn("codigo_reports/cf_avisoformula.sql", summary)

        # El usuario corrige la función con la sintaxis de Reports: deja de estar pendiente.
        fix.write_text(fix.read_text(encoding="utf-8").replace("srw.message(100, 'aviso');", "null;"),
                       encoding="utf-8")
        validated = validate_project(project)
        self.assertNotIn("LAYOUT-REPORTS-011", {item.code for item in validated.diagnostics.items})
        self.assertIn("Nada pendiente a mano.", _format_result(validated))
        unit = next(u for u in validated.definition["reports"]["units"] if u["name"] == "cf_avisoformula")
        self.assertIn("null;", unit["body"])
        # Volver a cargar el Word conserva la corrección.
        import_docx(docx, projects_root=self.root / "proyectos", page="71", reports=FIXTURE, replace=True)
        self.assertIn("null;", fix.read_text(encoding="utf-8"))


class ReportsTitleTests(unittest.TestCase):
    def test_title_is_the_emphasized_margin_text(self) -> None:
        xml = """<report name="R"><data><dataSource name="Q"><select>select 1 a from dual</select>
          <group name="G"><dataItem name="A"><dataDescriptor order="1"/></dataItem></group></dataSource></data>
          <layout><section name="main"><margin>
            <text name="B_1"><textSegment><font face="Arial" size="8"/><string>PÁG. DE TOTAL</string></textSegment></text>
            <text name="B_2"><textSegment><font face="Arial" size="8" bold="yes" underline="yes"/>
              <string>DETALLE DEL PRÉSTAMO OTORGADO</string></textSegment></text>
          </margin></section></layout></report>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "r.xml"
            path.write_text(xml, encoding="utf-8")
            self.assertEqual(load_reports_model(path, Diagnostics()).title, "DETALLE DEL PRÉSTAMO OTORGADO")
        self.assertIsNone(load_reports_model(FIXTURE, Diagnostics()).title)


class LayoutEngineStaticTests(unittest.TestCase):
    def test_nested_group_page_break_restores_only_repeating_ancestors(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        table = body[body.index("PROCEDURE data_table("):body.index("END data_table;")]
        continued = table[table.index("FUNCTION continued_header("):table.index("END continued_header;")]
        self.assertIn("0 .. p_before - 1", continued)  # excluye el grupo que se abrirá
        self.assertIn("g_trows(l_title).gh", continued)
        self.assertIn("NOT g_trows(l_title).ho", continued)
        self.assertIn("l_vcounts.EXISTS", continued)  # respeta grupos ocultos
        boundary = table[table.index("l_continued := continued_header(l_j);"):]
        self.assertLess(boundary.index("next_flow_page;"), boundary.index("draw_rows(p_table, l_continued);"))
        self.assertLess(boundary.index("draw_rows(p_table, l_continued);"), boundary.index("draw_rows(p_table, l_cluster);"))

    def test_draw_rows_keeps_kr_rows_together_before_drawing(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        draw = body[body.index("p_flow IN BOOLEAN DEFAULT TRUE) IS"):body.index("END draw_rows;")]
        keep = draw.index("g_trows(l_row).kr")
        self.assertLess(keep, draw.index("table_row(p_table, l_row, g_y, TRUE, l_heights(i), p_mode => c_row_plain)"))
        self.assertIn("IF l_keep_h <= g_limit - g_top THEN", draw)
        self.assertIn("ensure(l_keep_h);", draw)

    def test_group_close_page_break_repeats_only_group_repeat_titles(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        # draw_rows se usa en next_flow_page, antes de su definición.
        self.assertLess(body.index("PROCEDURE draw_rows(p_table IN PLS_INTEGER, p_rows IN t_list, "
                                   "p_flow IN BOOLEAN DEFAULT TRUE);"), body.index("PROCEDURE next_flow_page IS"))
        page = body[body.index("PROCEDURE next_flow_page IS"):body.index("END next_flow_page;")]
        self.assertLess(page.index("g_repeat_rows.DELETE;"), page.index("draw_rows(l_table, l_rows);"))
        table = body[body.index("PROCEDURE data_table("):body.index("END data_table;")]
        start = table.index("g_repeat_rows := close_titles(l_page_header, g_footers(l_gfooter_def).g);")
        titles = body[body.index("FUNCTION close_titles("):body.index("END close_titles;")]
        self.assertIn("CONTINUE WHEN NOT g_trows(l_row).gr", titles)   # solo GROUP_REPEAT, no títulos de columna
        self.assertLess(start, table.index("draw_rows(p_table, g_footers(l_gfooter_def).rs);"))
        self.assertLess(table.index("draw_rows(l_gbottom, g_tables(l_gbottom).rs, FALSE);"),
                        table.index("g_repeat_rows.DELETE;", start))
        init = body[body.index("g_fresh.DELETE;"):]
        self.assertLess(init.index("g_repeat_rows.DELETE;"), init.index("g_formula_calls := 0;"))

    def test_group_close_draws_the_blocks_that_follow_the_table(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        # blocks se usa dentro de data_table, antes de su definición: necesita declaración previa.
        self.assertLess(body.index("PROCEDURE blocks(p_list IN PLS_INTEGER, p_flow IN BOOLEAN);"),
                        body.index("PROCEDURE data_table("))
        table = body[body.index("PROCEDURE data_table("):body.index("END data_table;")]
        rows = table.index("draw_rows(p_table, g_footers(l_gfooter_def).rs);")
        section = table.index("blocks(g_footers(l_gfooter_def).bln, TRUE);")
        self.assertLess(rows, section)
        self.assertLess(section, table.index("draw_rows(l_gbottom, g_tables(l_gbottom).rs, FALSE);"))

    def test_running_totals_are_available_before_eager_row_formulas(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        table = body[body.index("PROCEDURE data_table("):body.index("END data_table;")]
        scan = table[table.index("WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP"):]
        self.assertLess(scan.index("remember(l_query, g_row);"), scan.index("advance_running;"))
        self.assertLess(scan.index("advance_running;"), scan.index("on_row(l_query, g_row, p_remember => FALSE);"))
        self.assertIn("l_accs := l_saved_accs;", scan)
        self.assertNotIn("accumulate(", table[table.index("PROCEDURE take_row IS"):table.index("END take_row;")])

    def test_scalar_row_formulas_load_their_row_before_measurement_and_drawing(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql/modo_layout/rpt_layout.pkb").read_text(encoding="utf-8")
        resolver = body[body.index("FUNCTION resolve("):body.index("END resolve;")]
        # FIELD y LABEL cargan las fórmulas de fila, pero no las globales ni los totales.
        self.assertEqual(resolver.count("OR is_row_formula("), 2)
        classification = body[body.index("FUNCTION is_row_formula("):body.index("END is_row_formula;")]
        self.assertIn("get_string('q') = p_query", classification)
        loader = body[body.index("PROCEDURE load_scalar_query("):body.index("END load_scalar_query;")]
        self.assertLess(loader.index("g_row := l_row;"), loader.index("on_row(p_name, l_row);"))
        self.assertEqual(loader.count("g_row := l_saved_row;"), 2)  # éxito y excepción
        formula = body[body.index("FUNCTION eval_formula("):body.index("END eval_formula;")]
        self.assertLess(formula.index("g_empty.EXISTS"), formula.index("DBMS_SQL.EXECUTE(l_cursor)"))

    def test_engine_reuses_measurements_resolved_texts_and_formula_cursors(self) -> None:
        root = Path(__file__).resolve().parents[1] / "sql" / "modo_layout"
        body = (root / "rpt_layout.pkb").read_text(encoding="utf-8")
        # Una fila de detalle se mide una vez: data_row reutiliza la medición si no saltó de hoja.
        data_row = body[body.index("PROCEDURE data_row("):body.index("END data_row;")]
        self.assertLess(data_row.index("l_measured := FALSE;"), data_row.index("p_measured => l_measured"))
        row = body[body.index("FUNCTION table_row("):body.index("END table_row;")]
        self.assertIn("l_heights := g_measured_cells;", row)
        self.assertIn("l_content := l_heights(i);", row)
        self.assertEqual(row.count("paragraphs_height("), 1)
        # Los párrafos medidos por la fila se dibujan sin resolver ni medir otra vez.
        self.assertLess(row.index("g_plays.DELETE;"), row.index("g_record := TRUE;"))
        self.assertLess(row.index("g_record := TRUE;"), row.index("paragraphs_height("))
        self.assertLess(row.index("paragraphs_height("), row.index("g_record := FALSE;"))
        self.assertLess(row.index("g_replay := TRUE;"), row.index("FOR pass IN 1 .. 3 LOOP"))
        self.assertIn("g_replay := FALSE;\n        RETURN l_h;", row)
        para = body[body.index("    FUNCTION paragraph("):body.index("END paragraph;")]
        replay = para[para.index("IF p_draw AND g_replay AND g_plays.EXISTS(p_para) THEN"):]
        self.assertLess(replay.index("IF l_play.w = p_w AND l_play.clip = NVL(p_clip, FALSE) THEN"),
                        replay.index("finish_line;"))
        self.assertLess(replay.index("finish_line;"), replay.index("resolve("))
        self.assertEqual(para.count("keep_play(TRUE);"), 2)          # SHOW_IF del párrafo y marcadores vacíos
        self.assertLess(para.index("NOT para_shown(g_paras(p_para).si)"), para.index("IF NOT l_visible AND l_markers"))
        self.assertEqual(para.count("keep_play(FALSE);"), 1)
        clear = body[body.index("PROCEDURE clear_layout IS"):body.index("END clear_layout;")]
        for reset in ("g_plays.DELETE;", "g_record := FALSE;", "g_replay := FALSE;"):
            self.assertIn(reset, clear)
        # Cada texto del párrafo se resuelve una vez.
        para = body[body.index("FUNCTION paragraph("):body.index("END paragraph;")]
        self.assertEqual(para.count("resolve(g_runs(l_run).t)"), 2)   # revisión y respaldo
        self.assertIn("l_text := l_resolved(i * 10000 + j);", para)
        # Las fórmulas se preparan una vez y los cursores se cierran al empezar y al terminar.
        formula = body[body.index("FUNCTION eval_formula("):body.index("END eval_formula;")]
        self.assertNotIn("EXECUTE IMMEDIATE", formula)
        self.assertLess(formula.index("g_fcursors.EXISTS(p_name)"), formula.index("DBMS_SQL.PARSE("))
        render = body[body.index("    FUNCTION render("):body.index("END render;")]
        self.assertEqual(render.count("close_formula_cursors;"), 3)
        # El PDF se escribe por bloques y los anchos medidos se guardan.
        pdf = (root / "rpt_pdf.pkb").read_text(encoding="utf-8")
        out = pdf[pdf.index("PROCEDURE out("):pdf.index("END out;")]
        self.assertIn("g_buffer := g_buffer || p_text || CHR(10);", out)
        get_pdf = pdf[pdf.index("FUNCTION get_pdf"):pdf.index("END get_pdf;")]
        self.assertLess(get_pdf.index("flush_buffer;"), get_pdf.index("DBMS_LOB.CREATETEMPORARY"))
        self.assertIn("g_buffer := NULL;", pdf[pdf.index("PROCEDURE new_document("):pdf.index("END new_document;")])
        # Las hojas se comprimen con la clase Java RptZlib; sin ella, el PDF sale sin comprimir.
        self.assertIn("AS LANGUAGE JAVA NAME 'RptZlib.deflate(oracle.sql.BLOB, int) return oracle.sql.BLOB';", pdf)
        self.assertIn("' /Filter /FlateDecode >>'", get_pdf)
        self.assertLess(get_pdf.index("l_zip := zlib_deflate(p_page, c_deflate_level);"),
                        get_pdf.index("g_compress_err := SUBSTR(SQLERRM, 1, 4000);"))
        self.assertIn("DBMS_LOB.FREETEMPORARY(l_zip);", get_pdf)
        spec = (root / "rpt_pdf.pks").read_text(encoding="utf-8")
        self.assertIn("PROCEDURE set_compression(p_on IN BOOLEAN);", spec)
        self.assertIn("FUNCTION  compression_error RETURN VARCHAR2;", spec)
        zlib_source = (root / "rpt_zlib.sql").read_text(encoding="utf-8")
        self.assertIn('CREATE OR REPLACE AND COMPILE JAVA SOURCE NAMED "RptZlib"', zlib_source)
        self.assertIn("public static BLOB deflate(BLOB src, int level)", zlib_source)
        # SQL*Plus: ni '&' (sustitución) ni líneas que sean solo '/' dentro del Java.
        java = zlib_source[zlib_source.index("q'~"):zlib_source.index("~';")]
        self.assertNotIn("&", java)
        self.assertNotIn("\n/\n", java)
        install = (root / "install.sql").read_text(encoding="utf-8")
        self.assertLess(install.index("@@rpt_zlib.sql"), install.index("@@rpt_pdf.pks"))
        width = pdf[pdf.index("FUNCTION text_width_mm"):pdf.index("END text_width_mm;")]
        self.assertLess(width.index("g_width_cache.EXISTS(l_key)"), width.index("to_ansi(p_text)"))
        # Los colores convertidos se guardan; el cálculo queda en rgb_calc.
        rgb = pdf[pdf.index("    FUNCTION rgb("):pdf.index("END rgb;")]
        self.assertLess(rgb.index("g_rgb_cache.EXISTS(p_hex)"), rgb.index("l_rgb := rgb_calc(p_hex);"))
        self.assertNotIn("TO_NUMBER", rgb)
        # Al recortar, el texto que entra completo se mide una sola vez (no letra por letra).
        layout = (root / "rpt_layout.pkb").read_text(encoding="utf-8")
        para = layout[layout.index("    FUNCTION paragraph("):layout.index("END paragraph;")]
        clip = para[para.index("IF p_clip THEN"):para.index("l_pos := 1;")]
        self.assertLess(clip.index("l_piece_w := width_of(l_run, l_text);"),
                        clip.index("FOR k IN 1 .. LENGTH(l_text) LOOP"))
        self.assertIn("IF l_w + l_piece_w <= l_limit - c_clip_margin THEN", clip)

    def test_detail_table_inherits_parent_rows_through_data_links(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql" / "modo_layout" / "rpt_layout.pkb").read_text(
            encoding="utf-8")
        table = body[body.index("PROCEDURE data_table("):body.index("END data_table;")]
        # La tabla recorre toda su consulta; cada fila fija (y valida) su fila padre.
        self.assertIn("CONTINUE WHEN NOT inherit_links(l_query, g_row);", table)
        self.assertGreaterEqual(table.count("l_linked := inherit_links(l_query, g_row);"), 2)
        self.assertGreaterEqual(table.count("end_links;"), 3)
        inherit = body[body.index("FUNCTION inherit_links("):body.index("END inherit_links;")]
        self.assertIn("forget_query(l_query);", inherit)
        self.assertIn("-- fila de detalle sin fila padre", inherit)
        loader = body[body.index("PROCEDURE load_scalar_query("):body.index("END load_scalar_query;")]
        self.assertIn("matches_link(p_name, l_row)", loader)
        # Los totales de Reports respetan el grupo donde vuelven a cero.
        summary = body[body.index("FUNCTION summary("):body.index("END summary;")]
        self.assertIn("in_scope(l_query, g_row, l_reset)", summary)
        self.assertIn("g_link_sig(l_reset)", summary)
        # Rendimiento: los totales con ámbito se calculan en una sola lectura de su consulta
        # y las filas padre heredadas se leen una vez a memoria (no por cada grupo).
        self.assertIn("build_scoped(l_query);", summary)
        self.assertIn("current_key(g_sumcols(p_name))", summary)
        self.assertIn("IF NOT g_qcached.EXISTS(p_name) THEN", loader)
        # Una consulta escalar con Data Links no se relee si el padre no cambió. Un FIELD de
        # fórmula global o total no abre esa consulta; una fórmula de fila sí carga su origen.
        self.assertIn("g_scalar_sig(p_name) = l_sig", loader)
        resolver = body[body.index("FUNCTION resolve("):body.index("END resolve;")]
        self.assertEqual(resolver.count("NOT is_computed(SUBSTR(l_name, l_dot + 1))"), 2)
        # Orden de Reports: el detalle se ordena por la posición de sus filas padre.
        self.assertIn("g_link_pos(p_name) := i;", loader)
        self.assertIn("l_sortkey(l_n) := l_okey || LPAD(l_n, 9, '0');", table)
        self.assertIn("l_perm(l_perm.COUNT + 1) := l_order(l_okey);", table)
        # Memoria: las filas se guardan por columna (r_store) y se vuelven a armar al dibujar.
        self.assertIn("store_row(l_store, l_n, g_row);", table)
        self.assertIn("g_row := row_at(l_store, row_pos(r));", table)
        self.assertNotIn("l_rows(", table)

    def test_blank_word_paragraphs_null_values_and_group_trigger_operators(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql" / "modo_layout" / "rpt_layout.pkb").read_text(
            encoding="utf-8")
        # Un párrafo en blanco del Word conserva su alto; solo colapsa el de marcadores vacíos.
        self.assertIn("IF NOT l_visible AND l_markers THEN", body)
        # «Valor si es nulo» al leer filas y al imprimir.
        self.assertIn("null_default(UPPER(p_desc(i).col_name)", body)
        resolver = body[body.index("FUNCTION resolve("):body.index("END resolve;")]
        self.assertEqual(resolver.count("null_default("), 5)        # FIELD, LABEL, COLUMN, SUM y AVG
        # LABEL ve el «Valor si es nulo» como FIELD: el rótulo sale si el campo imprime algo.
        label = resolver[resolver.index("ELSIF l_token LIKE 'LABEL:%' THEN"):resolver.index("ELSIF l_token LIKE 'COLUMN:%'")]
        self.assertIn("null_default(SUBSTR(l_name, l_dot + 1)", label)
        # {{AVG:}} / {{COUNT:}}: el conteo de no nulos viaja junto a la suma (tabla, grupos y cierres).
        self.assertIn("ELSIF l_token LIKE 'AVG:%' OR l_token LIKE 'COUNT:%' THEN", resolver)
        self.assertIn("add_total(l_key || c_cnt, CASE WHEN value_is_null(g_row(l_key)) THEN 0 ELSE 1 END);", body)
        # GROUP_END_NO_BREAK no salta de página; con grupos ocultos, sus cierres tampoco se imprimen.
        self.assertIn("IF l_gfooter IS NOT NULL AND NOT g_footers(l_gfooter).nb AND r > 1 AND", body)
        # {{SHOW_IF}} de grupo (alguna suma <> 0) y {{HIDE_EMPTY}} por fila de grupo ('hx').
        self.assertIn("IF l_gt_rule.has('ss') THEN", body)
        self.assertIn("IF NOT (l_vg OR g_trows(l_row).hx) OR l_vcounts.EXISTS(l_j || CHR(2) || l_gkey) THEN", body)
        self.assertIn("IF g_tables(p_table).vg OR g_tables(p_table).vh THEN", body)
        # {{SHOW_EMPTY}}: filas padre sin hijas como filas fantasma, ordenadas en su lugar.
        self.assertIn("cache_query_rows(l_ph_q);", body)
        self.assertIn("CONTINUE WHEN NOT inherit_links(l_query, g_row);   -- su propio padre debe existir", body)
        self.assertIn("IF l_visible(r) OR row_has(l_store, row_pos(r), c_ph) THEN", body)
        # Sangría de Word: el ancho útil y la posición de cada línea la respetan.
        self.assertIn("l_limit       NUMBER := GREATEST(NVL(p_w, 0) - l_li - l_ri - l_fi, 0.1);", body)
        self.assertIn("ELSE p_x + l_li + CASE WHEN l_first THEN l_fi ELSE 0 END", body)
        self.assertLess(body.index("cache_query_rows(l_ph_q);"),
                        body.index("IF l_buffer AND l_sortkey.COUNT = l_n AND l_n > 1 THEN"))
        self.assertIn("OR l_vcounts.EXISTS('F' || f || CHR(2) || group_key(g_row, g_footers(l_gfooter_def).g)))", body)
        # Disparador de grupo con cualquier operador.
        self.assertIn("WHEN '<>' THEN l_gt_values(l_gt_key) <> l_gt_rule.get_number('v')", body)

    def test_layout_is_loaded_once_into_records_before_drawing(self) -> None:
        # Rendimiento: el layout JSON se convierte en registros una vez por render.
        root = Path(__file__).resolve().parents[1] / "sql" / "modo_layout"
        body = (root / "rpt_layout.pkb").read_text(encoding="utf-8")
        render = body[body.index("    FUNCTION render("):body.index("END render;")]
        self.assertLess(render.index("clear_layout;"), render.index("l_body_list   := load_blocks("))
        self.assertLess(render.index("l_header_list := load_blocks(l_header);"),
                        render.index("l_header_h := blocks_height(l_header_list);"))
        self.assertIn("blocks(l_body_list, TRUE);", render)
        self.assertEqual(render.count("clear_layout;"), 3)       # al empezar, al terminar y si falla
        # La firma pública no cambia: los packages de reportes instalados siguen funcionando.
        spec = (root / "rpt_layout.pks").read_text(encoding="utf-8")
        self.assertIn("FUNCTION render(\n        p_layout  IN CLOB,\n        p_queries IN CLOB,\n"
                      "        p_values  IN CLOB,\n        p_binds   IN t_binds,\n"
                      "        p_model   IN CLOB DEFAULT NULL\n    ) RETURN BLOB;", spec)

    def test_measuring_and_drawing_do_not_call_json_methods(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql" / "modo_layout" / "rpt_layout.pkb").read_text(
            encoding="utf-8")

        def section(start: str, end: str) -> str:
            return body[body.index(start):body.index(end)]

        hot = {
            "line_height": section("FUNCTION line_height(", "END line_height;"),
            "paragraph": section("FUNCTION paragraph(", "END paragraph;"),
            "paragraphs_height": section("FUNCTION paragraphs_height(", "END paragraphs_height;"),
            "cell_x": section("FUNCTION cell_x(", "END cell_x;"),
            "cell_w": section("FUNCTION cell_w(", "END cell_w;"),
            "border": section("PROCEDURE border(", "END border;"),
            "table_row": section("FUNCTION table_row(", "END table_row;"),
            "next_flow_page": section("PROCEDURE next_flow_page IS", "END next_flow_page;"),
            "measure_rows": section("PROCEDURE measure_rows(", "END measure_rows;"),
            "draw_rows": section("PROCEDURE draw_rows(p_table IN PLS_INTEGER, p_rows IN t_list, "
                                 "p_flow IN BOOLEAN DEFAULT TRUE) IS", "END draw_rows;"),
            "close_titles": section("FUNCTION close_titles(", "END close_titles;"),
            "data_row": section("PROCEDURE data_row(", "END data_row;"),
            "range_height": section("FUNCTION range_height(", "END range_height;"),
            "blocks": section("PROCEDURE blocks(p_list IN PLS_INTEGER, p_flow IN BOOLEAN) IS", "END blocks;"),
            "blocks_height": section("FUNCTION blocks_height(", "END blocks_height;"),
        }
        for name, code in hot.items():
            for json_call in ("JSON_", "TREAT(", ".get(", ".get_number(", ".get_string(", ".get_array(",
                              ".get_object(", ".get_size", ".has("):
                self.assertNotIn(json_call, code, f"{name} usa {json_call}")
        # La tabla de datos: claves de grupo de cada fila una sola vez y combinaciones verticales
        # de las filas de grupo calculadas al dibujar la primera fila.
        table = section("PROCEDURE data_table(", "END data_table;")
        self.assertIn("l_row_gkeys(j) := group_key(g_row, g_trows(l_groups(j)).g);", table)
        self.assertIn("l_akey := j || CHR(2) || p_key || CHR(2) || l_row_gkeys(j);", table)
        self.assertLess(table.index("IF r = 1 THEN"), table.index("l_cluster_end(l_j) := l_last;"))
        self.assertIn("l_last := l_cluster_end(l_j);", table)
        self.assertNotIn("get_array('cs')", table)
        self.assertNotIn("get_array('g'))", table.replace("l_gt_rule.get_array('g'))", ""))
        # Como el arreglo JSON recibido por referencia: 'gf' se agrega a la lista 'gfs' de la tabla
        # y los títulos anteriores al primer grupo quedan marcados como del grupo.
        self.assertIn("g_tables(p_table).gfs(g_tables(p_table).gfs.COUNT) := l_gfooter;", table)
        self.assertIn("g_trows(l_row).g := l_first_keys;", table)

    def test_layout_loader_reads_each_value_like_the_old_json_code(self) -> None:
        body = (Path(__file__).resolve().parents[1] / "sql" / "modo_layout" / "rpt_layout.pkb").read_text(
            encoding="utf-8")
        loader = body[body.index("FUNCTION to_keys("):body.index("END clear_layout;")]
        # Mismo método JSON y misma regla que antes al medir y dibujar (NULL incluido).
        for expected in (
            "l.li := CASE WHEN p_para.has('li') THEN p_para.get_number('li') ELSE 0 END;",
            "l.bf := p_para.get_number('bf');",
            "l.fl   := p_cell.has('fl') AND NOT p_cell.get('fl').is_null;",
            "l.ok := l_spec IS NOT NULL AND l_spec.get_size IN (2, 3);",
            "l.st := CASE WHEN l_spec.get_size = 3 THEN l_spec.get_string(2) ELSE 'single' END;",
            "l.u := l_item.has('u');",
            "l.skip := p_block.has('bottom_only') OR p_block.has('group_only');",
            "l.vis := CASE WHEN p_table.has('vis') THEN p_table.get_array('vis') END;",
        ):
            self.assertIn(expected.replace("l.u :=", "l_run.u :="), loader)
        # Fuera del arreglo de anchos, NULL como get_number(i).
        self.assertIn("CASE WHEN g_tables(p_table).w.EXISTS(i) THEN g_tables(p_table).w(i) END", body)
        # Una sola lógica de dibujo: no quedan versiones JSON de las vistas de filas.
        for removed in ("FUNCTION plain_row(", "FUNCTION single_cell_row(", "JSON_OBJECT_T, p_rows IN JSON_ARRAY_T"):
            self.assertNotIn(removed, body)

    def test_formulas_of_a_master_group_without_rows_are_not_computed(self) -> None:
        # Como Reports: sin filas en la consulta maestra, sus fórmulas no fallan con columnas NULL.
        body = (Path(__file__).resolve().parents[1] / "sql" / "modo_layout" / "rpt_layout.pkb").read_text(
            encoding="utf-8")
        self.assertIn("g_empty(p_name) := TRUE;", body)
        self.assertIn("g_empty.DELETE(p_name);", body)
        self.assertIn("g_empty.DELETE;", body)
        handler = body[body.index("FUNCTION eval_formula"):body.index("END eval_formula")]
        self.assertLess(handler.index("g_empty.EXISTS(l_formula.get_string('q'))"),
                        handler.index("RAISE_APPLICATION_ERROR(-20736"))


if __name__ == "__main__":
    unittest.main()
