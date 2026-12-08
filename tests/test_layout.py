"""Modo layout: varias tablas, maquetación, totales y número de página."""

from __future__ import annotations

import importlib.util
import json
import shutil
import re
import sys
import tempfile
import unittest
from pathlib import Path

from tests.support import private_project, private_project_test, private_report, private_word, private_xml

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm

from corporate_report_compiler.compiler import compile_project, validate_project
from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.layout_compiler import _layout_sql_json
from corporate_report_compiler.layout_reader import read_layout_template
from corporate_report_compiler.reports_model import load_reports_model
from corporate_report_compiler.workspace import import_docx, workspace_outputs


ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "fixtures" / "academico" / "cuenta_academica"
_spec = importlib.util.spec_from_file_location("layout_template_tool", ROOT / "tools" / "generate_layout_template.py")
tool = importlib.util.module_from_spec(_spec)
sys.modules[_spec.name] = tool
_spec.loader.exec_module(tool)


def save(document: Document, path: Path) -> Path:
    raw = path.with_suffix(".raw.docx")
    document.save(raw)
    tool._normalize_docx_archive(raw, path)
    raw.unlink()
    return path


def base_document() -> Document:
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    return document


def data_table(document: Document, body: list[str], footer: list[str] | None = None) -> None:
    table = tool.new_table(document, 3 if footer else 2, [30] * len(body))
    for index, marker in enumerate(body):
        tool.text_cell(table.rows[0].cells[index], f"Col {index}")
        tool.text_cell(table.rows[1].cells[index], marker)
        if footer:
            tool.text_cell(table.rows[2].cells[index], footer[index])


def codes(diagnostics: Diagnostics) -> set[str]:
    return {item.code for item in diagnostics.items}


class LayoutReaderTests(unittest.TestCase):
    def test_layout_sql_keeps_each_cell_on_one_editable_line(self) -> None:
        layout = {"body": [{"k": "D", "q": "Q_8", "bd": {"cs": [
            {"c": 5, "b": {"b": [0.5, "000000"]},
             "ps": [{"ln": [[{"t": "{{COLUMN:Q_8.NINT_FUT}}"}]]}]},
        ]}}]}
        rendered = _layout_sql_json(layout)
        self.assertEqual(json.loads(rendered), layout)
        self.assertIn('"b":{"b":[0.5,"000000"]}', rendered)
        self.assertLess(len(rendered.splitlines()), 20)

    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def read(self, document: Document) -> tuple[object, Diagnostics]:
        diagnostics = Diagnostics(strict=True)
        path = save(document, self.root / "t.docx")
        return read_layout_template(path, diagnostics), diagnostics

    def test_demo_template_structure(self) -> None:
        diagnostics = Diagnostics(strict=True)
        template = read_layout_template(DEMO / "cuenta_academica.docx", diagnostics)
        self.assertIsNotNone(template, diagnostics.to_dict())
        self.assertEqual(template.data_tables, ["CAJA", "CUOTAS", "TRANSFERENCIAS", "ATRASOS"])
        self.assertEqual({"SISTEMA", "MODULO", "CODIGO"}, template.fields)
        layout = template.layout
        self.assertEqual([block["k"] for block in layout["header"]], ["G", "P"])
        self.assertEqual([block["k"] for block in layout["footer"]], ["G"])
        cuotas = next(block for block in layout["body"] if block.get("q") == "CUOTAS")
        self.assertEqual(cuotas["sm"], ["NRO_CUOTA", "PENSION", "SERVICIOS", "TOTAL"])
        self.assertEqual(len(cuotas["hd"]), 3)          # banda, títulos y año: se repiten por página
        grid = layout["body"][0]
        self.assertEqual(grid["k"], "G")
        band = grid["rs"][0]["cs"][0]
        self.assertEqual((band["sp"], band["fl"]), (8, "D9D9D9"))
        # Bordes blancos (invisibles) y lados sin borde coexisten en la cuadrícula.
        label = grid["rs"][1]["cs"][0]
        self.assertEqual(label["b"]["r"][1], "FFFFFF")
        self.assertNotIn("t", label["b"])

    def test_demo_uses_every_marker_of_a_word_report(self) -> None:
        """La demo es la referencia de los ejemplos (?) de la paleta: usa todos los marcadores.

        Salvo los que solo tienen sentido en un reporte importado de Oracle Reports: AUTO y SHOW_EMPTY
        (necesitan el RDF) y WRAP (los campos de alto fijo de Reports).
        """

        from corporate_report_compiler.markers import catalog

        document = Document(DEMO / "cuenta_academica.docx")
        parts = [document.element.body] + [part._element for section in document.sections
                                           for part in (section.header, section.footer)]
        text = "".join(node.text or "" for part in parts for node in part.iter(qn("w:t")))
        used = set(re.findall(r"\{\{\s*([A-Z_]+)", text))
        expected = {spec["kind"] for spec in catalog()} - {"AUTO", "SHOW_EMPTY", "WRAP"}
        self.assertEqual(expected - used, set())

    @private_project_test
    def test_reports_hierarchy_uses_one_detail_pass_and_group_subtotals(self) -> None:
        project_dir = private_project("jerarquia")
        project = private_report(project_dir)
        result = validate_project(project)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        tables = [block for block in result.definition["layout"]["body"] if block["k"] == "D"]
        self.assertEqual(len(tables), 1)
        table = tables[0]
        self.assertEqual([block["k"] for block in result.definition["layout"]["header"]], ["G"])
        self.assertEqual(len(result.definition["layout"]["header"][0]["rs"]), 6)
        self.assertEqual(table["vis"], [
            ["MOV_CAR", "MOV_ABO", "CF_ACU_CAR_ANT", "CF_ACU_ABO_ANT"],
            ["CF_SALDO_INI8", "CF_SALDO_FIN8"],
        ])
        self.assertTrue(table["vg"])
        self.assertEqual(
            [row["g"] for row in table["hd"]],
            [
                ["NORDEN", "CTA2"],
                ["NORDEN", "CTA2"],
                ["NORDEN", "CTA2", "CTA3"],
                ["NORDEN", "CTA2", "CTA3", "CTA4"],
            ],
        )
        separator = table["hd"][0]
        self.assertEqual(separator["cs"][0]["sp"], 14)
        separator_text = "".join(run["t"] for para in separator["cs"][0]["ps"]
                                 for line in para["ln"] for run in line)
        self.assertGreater(separator_text.count("="), 100)
        self.assertNotIn("GROUP:", separator_text)
        for row in table["hd"][1:]:
            subtotal = row["cs"][1]["ps"][0]["ln"][0][0]["t"]
            self.assertEqual(subtotal, "{{SUM:Q_1.CF_ACU_CAR_ANT|999,999,999.99}}")
        self.assertEqual(table["bd"]["cs"][0]["sp"], 1)
        detail_text = "".join(run["t"] for run in table["bd"]["cs"][0]["ps"][0]["ln"][0])
        self.assertIn("{{COLUMN:Q_1.CTA8}}", detail_text)
        self.assertIn("{{COLUMN:Q_1.CF_CTA8}}", detail_text)
        self.assertTrue(table["bd"]["cs"][0]["clip"])
        self.assertTrue(all(row["cs"][0]["clip"] for row in table["hd"]))
        self.assertIn("{{FIELD:Q_1.CF_UTI_PAS", str(result.definition["layout"]["body"]))
        self.assertNotIn("CS_UTI_PAS", result.definition["constants"])
        self.assertEqual(
            {p["name"]: p["default"] for p in result.definition["parameters"] if "default" in p},
            {"ANO": "2021", "MES": "12", "NUMERO1": 303, "NUMERO2": 306, "NUMERO3": 63},
        )
        self.assertIn("CF_SALDO_INI8", result.definition["reports"]["model"]["formulas"])
        self.assertIn("CF_SALDO_FIN8", result.definition["reports"]["model"]["formulas"])

    @private_project_test
    def test_reports_paid_planilla_frame_uses_group_balance_trigger(self) -> None:
        project_dir = private_project("filtros")
        project = private_report(project_dir)
        result = validate_project(project, strict=False)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        table = next(block for block in result.definition["layout"]["body"]
                     if block.get("q") == "Q_LINEA")
        self.assertEqual(table["gt"], [
            {"g": ["PLANILLA"], "s": "CF_SALDO_ACTUAL1", "op": ">", "v": 0},
        ])
        self.assertEqual(table["rf"], [
            {"s": "CF_SALDO_ACTUAL", "op": ">", "v": 0, "trunc": True},
        ])
        self.assertEqual(result.definition["queries"]["Q_LINEA"]["rf"], table["rf"])
        self.assertTrue(table["vg"])
        self.assertIn("CF_SALDO_ACTUAL1", result.definition["queries"]["Q_LINEA"]["formulas"])

    @private_project_test
    def test_reports_decree_and_observations_are_one_bottom_block(self) -> None:
        project_dir = private_project("filtros")
        project = private_report(project_dir)
        result = validate_project(project, strict=False)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        layout = result.definition["layout"]
        self.assertEqual([block["k"] for block in layout["bottom"]], ["P", "G"])
        self.assertIn("DECRETO", str(layout["bottom"][0]))
        self.assertIn("Observaciones Jefe de la", str(layout["bottom"][1]))
        self.assertIn("'t': 'OEE'", str(layout["bottom"][1]))
        self.assertEqual(layout["body"][-3]["q"], "Q_BLOQUEOS")
        self.assertEqual([block.get("bottom_only") for block in layout["body"][-2:]], [True, True])
        promo = next(block for block in result.definition["layout"]["body"]
                     if block.get("q") == "Q_4")
        self.assertEqual(promo["rf"], [
            {"s": "CF_SALDO_ACTUAL11", "op": ">", "v": 0, "trunc": True},
        ])
        self.assertEqual(result.definition["queries"]["Q_4"]["rf"], promo["rf"])
        built = compile_project(project, self.root / "compilado", strict=False)
        self.assertTrue(built.valid, built.diagnostics.to_dict())
        package = next(path for path in built.artifacts if path.name.startswith("rpt_")).read_text(encoding="utf-8")
        self.assertEqual(package.count("l_query.put('rf'"), 2)

    def test_field_of_the_table_query_in_the_detail_row_is_the_value_of_each_row(self) -> None:
        document = base_document()
        data_table(document, ["{{COLUMN:Q.A}}", "{{FIELD:Q.B}}"])
        diagnostics = Diagnostics(strict=True)
        template = read_layout_template(save(document, self.root / "fieldbody.docx"), diagnostics)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertIn("{{COLUMN:Q.B}}", str(block["bd"]))       # no la primera fila de Q

    def test_accented_marker_names_match_the_ascii_reports_model(self) -> None:
        from corporate_report_compiler.layout_reader import ascii_markers
        self.assertEqual(ascii_markers("Total {{FIELD:CAJA.CF_CONCLUSIÓN|Día}} fin"),
                         "Total {{FIELD:CAJA.CF_CONCLUSION|Día}} fin")   # la máscara no se toca
        self.assertEqual(ascii_markers("Año sin marcas"), "Año sin marcas")

    @private_project_test
    def test_report_bottom_marker_puts_signatures_at_the_bottom_of_the_last_page(self) -> None:
        import shutil
        source = private_project("formato")
        target = self.root / "formato"
        shutil.copytree(source, target, ignore=shutil.ignore_patterns("~$*", "*.bak", "__pycache__"))
        document = Document(private_word(target))
        document.add_paragraph("{{REPORT_BOTTOM}}Firmas")
        document.add_paragraph("Jefe de Contabilidad")
        document.save(private_word(target))
        result = validate_project(private_report(target))
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        layout = result.definition["layout"]
        texts = ["".join(r["t"] for line in b["ln"] for r in line) for b in layout["bottom"]]
        self.assertEqual(texts, ["Firmas", "Jefe de Contabilidad"])
        self.assertTrue(all(b.get("bottom_only") for b in layout["body"] if b.get("rb")))

    @private_project_test
    def test_reports_rdf_initial_values_make_process_arguments_commentable(self) -> None:
        project = private_report(private_project("formato"))
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            result = compile_project(project, output, process_directory=output)
            self.assertTrue(result.valid, result.diagnostics.to_dict())
            defaults = {p["name"]: p.get("default") for p in result.definition["parameters"]}
            self.assertEqual(defaults, {"ANO": "2017", "FONDO": "5", "MES": "01"})

            package = next(path for path in result.artifacts if path.name.startswith("rpt_")).read_text(encoding="utf-8")
            self.assertIn("p_ano IN VARCHAR2 DEFAULT '2017'", package)
            self.assertIn("p_fondo IN VARCHAR2 DEFAULT '5'", package)
            self.assertIn("p_mes IN VARCHAR2 DEFAULT '01'", package)
            self.assertIn("{{COLUMN:Q1.IMP_CAR|9999,999,990.00}}", package)
            self.assertNotIn("|-9999", package)

            process = (output / "apex_process.sql").read_text(encoding="utf-8")
            self.assertIn("p_ano => :P66_ANO,", process)
            self.assertIn("-- comentable. Valor default: '2017'", process)
            self.assertIn("p_fondo => :P66_FONDO,", process)
            self.assertIn("-- comentable. Valor default: '5'", process)
            self.assertIn("p_mes => :P66_MES,", process)
            self.assertIn("-- comentable. Valor default: '01'", process)

    def test_word_group_marker_repeats_static_row_without_printing_marker(self) -> None:
        document = base_document()
        table = tool.new_table(document, 2, [100])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:Q.A}}====================")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q.A}}")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["hd"][0]["g"], ["A"])
        runs = block["hd"][0]["cs"][0]["ps"][0]["ln"][0]
        self.assertEqual("".join(run["t"] for run in runs), "====================")

    @staticmethod
    def linked_model():
        """Q0 > Q1 > Q2 por Data Links (cuenta de 2, de 3 dígitos y detalle)."""
        from corporate_report_compiler.reports_model import ReportsColumn, ReportsModel

        model = ReportsModel("R")
        # DES3: columna del grupo padre sin Data Link (descripción); no separa grupos.
        layout = {"Q0": {"G_Q0": ["CTA_CON2"]}, "Q1": {"G_Q1": ["CTA_CON22", "CTA_CON3", "DES3"]},
                  "Q2": {"G_Q2": ["CTA_CON23", "CTA_CON32", "CTA_CON4", "TOT"]}}
        for query, groups in layout.items():
            model.queries[query] = {"name": query, "sql": "select 1 from dual", "columns": []}
            model.group_order[query] = list(groups)
            for group, columns in groups.items():
                model.groups[group] = columns
                for column in columns:
                    model.columns[column] = ReportsColumn(column, query, group, "column",
                                                          datatype="N" if column == "TOT" else "T")
                model.queries[query]["columns"] += columns
        model.links = [
            {"parentGroup": "G_Q0", "parentColumn": "CTA_CON2", "childQuery": "Q1", "childColumn": "CTA_CON22"},
            {"parentGroup": "G_Q1", "parentColumn": "CTA_CON22", "childQuery": "Q2", "childColumn": "CTA_CON23"},
            {"parentGroup": "G_Q1", "parentColumn": "CTA_CON3", "childQuery": "Q2", "childColumn": "CTA_CON32"},
        ]
        return model

    def test_linked_parent_queries_become_group_rows_of_one_table(self) -> None:
        for outer, inner, end in (("Q0.CTA_CON2", "Q1.CTA_CON3", "Q1.CTA_CON3"),         # campos de los padres
                                  ("Q2.CTA_CON23", "Q2.CTA_CON32", "Q2.CTA_CON32")):     # columnas del detalle
            with self.subTest(outer=outer):
                document = base_document()
                table = tool.new_table(document, 4, [40, 40])
                tool.text_cell(table.rows[0].cells[0], f"{{{{GROUP:{outer}}}}}{{{{FIELD:Q0.CTA_CON2}}}}")
                tool.text_cell(table.rows[1].cells[0], f"{{{{GROUP:{inner}}}}}{{{{FIELD:Q1.CTA_CON3}}}}")
                tool.text_cell(table.rows[2].cells[0], "{{COLUMN:Q2.CTA_CON4}}")
                tool.text_cell(table.rows[2].cells[1], "{{COLUMN:Q2.TOT}}")
                tool.text_cell(table.rows[3].cells[0], f"{{{{GROUP_END_BREAK:{end}}}}}")
                tool.text_cell(table.rows[3].cells[1], "{{SUM:Q2.TOT}}")
                diagnostics = Diagnostics(strict=True)
                template = read_layout_template(save(document, self.root / "linked.docx"), diagnostics,
                                                self.linked_model())
                self.assertIsNotNone(template, diagnostics.to_dict())
                tables = [block for block in template.layout["body"] if block["k"] == "D"]
                self.assertEqual([block["q"] for block in tables], ["Q2"])          # una sola tabla
                self.assertEqual([row["g"] for row in tables[0]["hd"]],
                                 [["CTA_CON23"], ["CTA_CON23", "CTA_CON32"]])
                # El subtotal cierra la cuenta de 3 dígitos, con la clave de su grupo padre.
                self.assertEqual(tables[0]["gf"]["g"], ["CTA_CON23", "CTA_CON32"])

    def test_avg_and_count_close_each_group_like_sum(self) -> None:
        # Notas por aula y alumno: promedio y cantidad de cursos al cerrar cada alumno.
        document = base_document()
        table = tool.new_table(document, 5, [40, 40, 40])
        rows = [
            ["{{GROUP:NOTAS.AULA}}Aula {{FIELD:NOTAS.AULA}}", "", ""],
            ["{{GROUP:NOTAS.ALUMNO}}{{FIELD:NOTAS.ALUMNO}}", "", ""],
            ["{{COLUMN:NOTAS.CURSO}}", "{{COLUMN:NOTAS.NOTA}}", ""],
            ["{{GROUP_END_NO_BREAK:NOTAS.ALUMNO}}Promedio", "{{AVG:NOTAS.NOTA|990.00}}", "{{COUNT:NOTAS.CURSO}} cursos"],
            ["{{GROUP_END_NO_BREAK:NOTAS.AULA}}Promedio del aula", "{{AVG:NOTAS.NOTA|990.00}}", "{{SUM:NOTAS.NOTA}}"],
        ]
        for index, cells in enumerate(rows):
            for column, text in enumerate(cells):
                tool.text_cell(table.rows[index].cells[column], text)
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["sm"], ["CURSO", "NOTA"])                 # suma y conteo de ambas
        self.assertEqual([row["g"] for row in block["hd"]], [["AULA"], ["AULA", "ALUMNO"]])
        closes = [(item["g"], json.dumps(item["rs"], ensure_ascii=False)) for item in block["gfs"]]
        self.assertEqual([keys for keys, _rows in closes], [["AULA", "ALUMNO"], ["AULA"]])
        self.assertIn("{{AVG:NOTAS.NOTA|990.00}}", closes[0][1])
        self.assertIn("{{COUNT:NOTAS.CURSO}}", closes[0][1])
        self.assertIn("{{SUM:NOTAS.NOTA}}", closes[1][1])

        # Como SUM: en la fila de detalle no tiene sentido (cada fila es un solo valor).
        document = base_document()
        table = tool.new_table(document, 2, [40, 40])
        tool.text_cell(table.rows[0].cells[0], "Curso")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:NOTAS.CURSO}}")
        tool.text_cell(table.rows[1].cells[1], "{{AVG:NOTAS.NOTA}}")
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertTrue(codes(diagnostics) & {"LAYOUT-TOKEN-005", "LAYOUT-TOKEN-006"}, diagnostics.to_dict())

    def test_group_end_no_break_keeps_next_group_on_the_same_page(self) -> None:
        for marker, expected in (("GROUP_END_BREAK", None), ("GROUP_END_NO_BREAK", True)):
            with self.subTest(marker=marker):
                document = base_document()
                table = tool.new_table(document, 3, [40, 40])
                tool.text_cell(table.rows[0].cells[0], "{{GROUP:NOTAS.ALUMNO}}{{FIELD:NOTAS.ALUMNO}}")
                tool.text_cell(table.rows[1].cells[0], "{{COLUMN:NOTAS.CURSO}}")
                tool.text_cell(table.rows[1].cells[1], "{{COLUMN:NOTAS.NOTA}}")
                tool.text_cell(table.rows[2].cells[0], f"{{{{{marker}:NOTAS.ALUMNO}}}}Promedio")
                tool.text_cell(table.rows[2].cells[1], "{{AVG:NOTAS.NOTA}}")
                template, diagnostics = self.read(document)
                self.assertIsNotNone(template, diagnostics.to_dict())
                block = next(item for item in template.layout["body"] if item["k"] == "D")
                self.assertEqual(block["gf"]["g"], ["ALUMNO"])
                self.assertEqual(block["gf"].get("nb"), expected)    # sin nb: cada grupo en hoja nueva
                self.assertNotIn("GROUP_END_BREAK", json.dumps(block["gf"]["rs"]))   # la marca no se imprime

    def notas_table(self, rows: list[list[str]]):
        document = base_document()
        table = tool.new_table(document, len(rows), [40, 40, 40])
        for index, cells in enumerate(rows):
            for column, text in enumerate(cells):
                tool.text_cell(table.rows[index].cells[column], text)
        return self.read(document)

    def test_show_if_and_hide_empty_declare_visibility_group_by_group(self) -> None:
        template, diagnostics = self.notas_table([
            ["{{GROUP:NOTAS.AULA}}{{HIDE_EMPTY}}Aula {{FIELD:NOTAS.AULA}}", "", ""],
            ["{{GROUP:NOTAS.ALUMNO}}{{SHOW_IF_NONZERO:NOTAS.NOTA, NOTAS.EXTRA}}{{FIELD:NOTAS.ALUMNO}}", "", ""],
            ["{{SHOW_IF_NONZERO:NOTAS.NOTA}}{{COLUMN:NOTAS.CURSO}}", "{{COLUMN:NOTAS.NOTA}}", ""],
            ["{{GROUP_END_NO_BREAK:NOTAS.ALUMNO}}Promedio", "{{AVG:NOTAS.NOTA}}", ""],
            ["{{GROUP_END_NO_BREAK:NOTAS.AULA}}Total aula", "{{SUM:NOTAS.NOTA}}", ""],
        ])
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["vis"], [["NOTA"]])                       # fila: NOTA <> 0
        self.assertEqual(block["gt"], [{"g": ["AULA", "ALUMNO"], "ss": ["NOTA", "EXTRA"]}])   # alumno: alguna suma <> 0
        self.assertTrue(block["vh"])
        self.assertNotIn("vg", block)                                    # no es para toda la tabla
        # HIDE_EMPTY del aula alcanza al alumno (subgrupo) y a ambos cierres.
        self.assertEqual([row.get("hx") for row in block["hd"]], [True, True])
        self.assertEqual([item.get("hx") for item in block["gfs"]], [True, True])
        self.assertNotIn("SHOW_IF_NONZERO", json.dumps(block))
        self.assertNotIn("HIDE_EMPTY", json.dumps(block))
        self.assertNotIn('"_si"', json.dumps(block))

        # Solo el grupo interno: el aula se imprime siempre.
        template, diagnostics = self.notas_table([
            ["{{GROUP:NOTAS.AULA}}Aula {{FIELD:NOTAS.AULA}}", "", ""],
            ["{{GROUP:NOTAS.ALUMNO}}{{HIDE_EMPTY}}{{FIELD:NOTAS.ALUMNO}}", "", ""],
            ["{{SHOW_IF_NONZERO:NOTAS.NOTA}}{{COLUMN:NOTAS.CURSO}}", "{{COLUMN:NOTAS.NOTA}}", ""],
        ])
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual([row.get("hx") for row in block["hd"]], [None, True])

    def test_show_if_and_hide_empty_errors(self) -> None:
        cases = [
            ([["{{GROUP:NOTAS.AULA}}x", "", ""], ["{{HIDE_EMPTY}}{{COLUMN:NOTAS.CURSO}}", "", ""]], "LAYOUT-SHOWIF-001"),
            ([["{{COLUMN:NOTAS.CURSO}}", "{{SHOW_IF_NONZERO:OTRA.X}}", ""]], "LAYOUT-SHOWIF-002"),
            ([["{{COLUMN:NOTAS.CURSO}}", "{{SHOW_IF_NONZERO: }}", ""]], "LAYOUT-SHOWIF-002"),
        ]
        for rows, code in cases:
            with self.subTest(code=code, rows=rows):
                template, diagnostics = self.notas_table(rows)
                self.assertIsNone(template)
                self.assertIn(code, codes(diagnostics))
        # Fuera de una tabla de datos: SHOW_IF_NONZERO condiciona el párrafo; HIDE_EMPTY sigue siendo un error.
        document = base_document()
        tool.run(document.add_paragraph(), "{{SHOW_IF_NONZERO:NOTAS.NOTA}}Fuera de tabla")
        tool.run(document.add_paragraph(), "{{HIDE_EMPTY}}Otro")
        data_table(document, ["{{COLUMN:NOTAS.CURSO}}"])
        template, diagnostics = self.read(document)
        self.assertEqual([item.code for item in diagnostics.items if item.code.startswith("LAYOUT-SHOWIF")],
                         ["LAYOUT-SHOWIF-001"])

    def test_show_empty_marks_the_direct_parent_group_of_linked_queries(self) -> None:
        def read(first: str, second: str, model=None):
            document = base_document()
            table = tool.new_table(document, 3, [40, 40])
            tool.text_cell(table.rows[0].cells[0], first)
            tool.text_cell(table.rows[1].cells[0], second)
            tool.text_cell(table.rows[2].cells[0], "{{COLUMN:Q2.CTA_CON4}}")
            tool.text_cell(table.rows[2].cells[1], "{{COLUMN:Q2.TOT}}")
            diagnostics = Diagnostics(strict=True)
            template = read_layout_template(save(document, self.root / f"se{abs(hash((first, second)))}.docx"),
                                            diagnostics, model)
            return template, diagnostics

        template, diagnostics = read("{{GROUP:Q0.CTA_CON2}}{{FIELD:Q0.CTA_CON2}}",
                                     "{{GROUP:Q1.CTA_CON3}}{{SHOW_EMPTY}}{{FIELD:Q1.CTA_CON3}}", self.linked_model())
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual([row.get("se") for row in block["hd"]], [None, "Q1"])   # padre directo de Q2
        self.assertTrue(block["vb"])
        self.assertNotIn("SHOW_EMPTY", json.dumps(block))

        for first, second, model in (
                ("{{GROUP:Q0.CTA_CON2}}{{SHOW_EMPTY}}x", "{{GROUP:Q1.CTA_CON3}}y", self.linked_model()),  # no es el padre directo
                ("{{GROUP:Q1.CTA_CON3}}{{SHOW_EMPTY}}{{HIDE_EMPTY}}x", "z", self.linked_model()),       # contradictorio
                ("{{GROUP:Q2.CTA_CON23}}{{SHOW_EMPTY}}x", "z", None)):                                # sin RDF
            with self.subTest(first=first):
                template, diagnostics = read(first, second, model)
                self.assertIsNone(template)
                self.assertIn("LAYOUT-SHOWIF-003", codes(diagnostics))

    def test_every_rdf_trigger_that_hides_data_is_reported_as_converted_or_pending(self) -> None:
        from types import SimpleNamespace
        from corporate_report_compiler.layout_compiler import _report_triggers

        model = self.linked_model()
        model.frame_triggers = {
            "G_Q2": "function f return boolean is begin if :TOT = 0 then return (FALSE); else return (TRUE); end if; end;",
            "G_Q1": "function g return boolean is begin if :CF_DEUDA > 0 then return (TRUE); else return(false); end if; end;",
            "G_Q0": "function h return boolean is begin srw.set_text_color('red'); return (TRUE); end;",   # no oculta
        }
        model.frame_names = {"G_Q2": "R_Q2", "G_Q1": "R_Q1", "G_Q0": "R_Q0"}
        template = SimpleNamespace(layout={"body": [{"k": "D", "q": "Q2", "vis": [["TOT"]], "hd": []}]})
        diagnostics = Diagnostics()
        triggers = _report_triggers(model, template, {"Q2"}, diagnostics)
        self.assertEqual([(item["name"], item["status"]) for item in triggers],
                         [("R_Q1", "pendiente"), ("R_Q2", "convertido")])
        self.assertIn("TOT <> 0", triggers[1]["rule"])
        warning = next(item for item in diagnostics.items if item.code == "LAYOUT-REPORTS-020")
        self.assertIn("R_Q1", warning.message)
        self.assertIn(":CF_DEUDA > 0", warning.message)                  # su código, para trasladarlo a mano
        self.assertIn("{{SHOW_IF_NONZERO", warning.suggestion)
        self.assertEqual(warning.detail["scope"], "otro")                  # CF_DEUDA no está en el modelo
        self.assertIn("no está en el Modelo de Datos", warning.detail["references"][0]["text"])

    def trigger_model(self):
        """Q_3 (grupos SUM_NOPROCE > NO_PROCE) y Q_10 con su total de reporte."""
        from corporate_report_compiler.reports_model import ReportsColumn as C

        model = self.linked_model()
        model.parameters = {"COD": {"datatype": "character"}, "PRESTAMO": {"datatype": "character"}}
        for query, groups in {"Q_3": {"SUM_NOPROCE": ["CHE"], "NO_PROCE": ["MONTO"]},
                              "Q_10": {"G_GRACIA": ["NRO"], "G_DET": ["IMPORTE1"]}}.items():
            model.queries[query] = {"name": query, "sql": "select 1 from dual", "columns": []}
            model.group_order[query] = list(groups)
            for group, columns in groups.items():
                model.groups[group] = columns
                for column in columns:
                    model.columns[column] = C(column, query, group, "column", datatype="N")
        model.columns["CS_IMP"] = C("CS_IMP", "Q_10", "G_GRACIA", "summary", source="IMPORTE1", function="sum",
                                    datatype="N", reset="G_GRACIA")
        model.columns["CS_TOT"] = C("CS_TOT", "Q_10", None, "summary", source="CS_IMP", function="sum",
                                    datatype="N", reset="REPORT")
        model.columns["CF_DEUDA"] = C("CF_DEUDA", "Q_0", None, "formula", datatype="N", unit="cf_deudaformula",
                                      formula_code="function CF_deudaFormula return Number is begin "
                                                   "return(pkg.saldo(:cod, :prestamo) - f_cuo(:cod)); end;")
        model.frame_names = {"SUM_NOPROCE": "R_5", "G_GRACIA": "GRACIA", "NO_PROCE": "R_ROW"}
        return model

    def test_unconverted_triggers_carry_their_references_rules_and_scope_options(self) -> None:
        from types import SimpleNamespace
        from corporate_report_compiler.layout_compiler import _report_triggers
        from corporate_report_compiler.trigger_detail import detail_lines

        model = self.trigger_model()
        hide = "function {0} return boolean is begin if {1} then return (TRUE); else return (FALSE); end if; end;"
        model.frame_triggers = {"SUM_NOPROCE": hide.format("r5", ":cf_deuda>0"),
                                "G_GRACIA": hide.format("g", "NVL(:CS_TOT,0)>0"),
                                "NO_PROCE": hide.format("r", ":MONTO > 100 and :COD = '1'")}
        template = SimpleNamespace(layout={"body": [{"k": "D", "q": "Q_3", "he": True, "hd": []},
                                                    {"k": "D", "q": "Q_10", "he": True, "hd": []}]})
        diagnostics = Diagnostics()
        _report_triggers(model, template, {"Q_3", "Q_10"}, diagnostics)
        details = {item.detail["object"]: item.detail for item in diagnostics.items}
        constant, total, row = details["marco R_5"], details["marco GRACIA"], details["marco R_ROW"]
        self.assertEqual((constant["scope"], total["scope"], row["scope"]), ("constante", "total", "fila"))
        # Referencias resueltas: la fórmula con su código y lo que usa; la cadena de totales.
        self.assertEqual([(ref["depth"], ref["name"]) for ref in constant["references"]],
                         [(0, "CF_DEUDA"), (1, "COD"), (1, "PRESTAMO")])
        self.assertIn("pkg.saldo", constant["references"][0]["code"])
        self.assertEqual(constant["externals"], ["F_CUO", "PKG.SALDO"])
        self.assertEqual([ref["name"] for ref in total["references"]], ["CS_TOT", "CS_IMP", "IMPORTE1"])
        self.assertIn("reset reporte", total["references"][0]["text"])
        # Lo que ya aplica la tabla y las opciones del alcance (texto fijo, con la consulta).
        self.assertIn("Q_3: sin filas → la tabla no se imprime", constant["applied"])
        self.assertIn("WHERE de Q_3", constant["options"][0])
        self.assertIn("SUM(col) OVER ()", " ".join(total["options"]))
        self.assertIn("{{SHOW_IF_NONZERO:Q_3.COL}}", row["options"][0])
        self.assertTrue(all("Marcar revisado" in detail["options"][-1] for detail in details.values()))
        text = "\n".join(detail_lines(constant))
        for part in ("Disparador (RDF):", "Referencias:", "Lo que el compilador aplica hoy:", "Opciones"):
            self.assertIn(part, text)

    def test_reviewed_triggers_silence_the_warning_until_the_code_changes(self) -> None:
        from types import SimpleNamespace
        from corporate_report_compiler.layout_compiler import _report_triggers, _reviewed_triggers
        from corporate_report_compiler.trigger_detail import fingerprint

        model = self.trigger_model()
        code = "function r5 return boolean is begin if :cf_deuda>0 then return (TRUE); else return (FALSE); end if; end;"
        model.frame_triggers = {"SUM_NOPROCE": code}
        template = SimpleNamespace(layout={"body": [{"k": "D", "q": "Q_3", "he": True, "hd": []}]})
        reviewed = {"R_5": {"code": fingerprint(code.upper()), "reason": "filtrado en q_q_3.sql"}}   # huella sin mayúsculas
        diagnostics = Diagnostics()
        triggers = _report_triggers(model, template, {"Q_3"}, diagnostics, reviewed)
        self.assertEqual([(item["status"], item.get("reason")) for item in triggers], [("revisado", "filtrado en q_q_3.sql")])
        self.assertNotIn("LAYOUT-REPORTS-020", codes(diagnostics))
        model.frame_triggers["SUM_NOPROCE"] = code.replace(">0", ">10")      # el RDF cambió: el aviso vuelve
        diagnostics = Diagnostics()
        _report_triggers(model, template, {"Q_3"}, diagnostics, reviewed)
        warning = next(item for item in diagnostics.items if item.code == "LAYOUT-REPORTS-020")
        self.assertEqual(warning.detail["previous_review"], "filtrado en q_q_3.sql")
        for wrong in ([], {"R_5": {"code": "x"}}, {"R_5": "texto"}):
            with self.subTest(wrong=wrong):
                diagnostics = Diagnostics()
                self.assertEqual(_reviewed_triggers({"reviewed_triggers": wrong}, diagnostics), {})
                self.assertIn("LAYOUT-PROJECT-072", codes(diagnostics))

    def test_paragraph_indentation_before_after_and_first_line(self) -> None:
        from docx.shared import Mm, Pt

        document = base_document()
        document.styles["Normal"].paragraph_format.left_indent = Mm(2)        # heredado del estilo
        table = tool.new_table(document, 2, [60])
        tool.text_cell(table.rows[0].cells[0], "Título")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q.A}}")
        title = table.rows[0].cells[0].paragraphs[0].paragraph_format
        title.left_indent, title.right_indent, title.first_line_indent = Mm(5), Mm(3), Mm(-2)   # francesa
        title.space_before = Pt(6)
        detail = table.rows[1].cells[0].paragraphs[0].paragraph_format
        detail.left_indent = Mm(0)                                            # anula el estilo: sin clave
        plain = document.add_paragraph("Texto")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        para = block["hd"][0]["cs"][0]["ps"][0]
        for key, expected in (("li", 5.0), ("ri", 3.0), ("fi", -2.0), ("bf", 2.12)):   # Word guarda twips
            self.assertAlmostEqual(para[key], expected, delta=0.02)
        self.assertNotIn("li", block["bd"]["cs"][0]["ps"][0])
        body_text = next(b for b in template.layout["body"] if b["k"] == "P" and "Texto" in json.dumps(b))
        self.assertAlmostEqual(body_text["li"], 2.0, delta=0.02)
        self.assertIsNotNone(plain)

    def test_parent_frame_zero_trigger_hides_empty_groups_of_the_child_table(self) -> None:
        from types import SimpleNamespace
        from corporate_report_compiler.workspace import _parent_frame_hides_zeros

        trigger = ("function G_q1_BDFormatTrigger return boolean is begin\n"
                   "  if :suma2 = 0 and :suma = 0 then return (FALSE); else return (TRUE); end if;\n"
                   "RETURN NULL; end;")
        model = SimpleNamespace(
            links=[{"parentGroup": "G_q1", "parentColumn": "CTA_CON3", "childQuery": "q2"},
                   {"parentGroup": "G_q0", "parentColumn": "CTA_CON2", "childQuery": "q1"}],
            columns={"CTA_CON3": SimpleNamespace(query="Q1"), "CTA_CON2": SimpleNamespace(query="Q0")},
            frame_triggers={"G_Q1": trigger})
        self.assertTrue(_parent_frame_hides_zeros(model, "Q2"))
        self.assertFalse(_parent_frame_hides_zeros(model, "Q1"))        # su padre G_Q0 no tiene disparador
        model.frame_triggers["G_Q1"] = trigger.replace(":suma = 0", ":suma > 10")   # otra condición: no se adivina
        self.assertFalse(_parent_frame_hides_zeros(model, "Q2"))

    def keep_document(self, *, close: bool = True, data_inside: bool = False) -> Document:
        document = base_document()
        data_table(document, ["{{COLUMN:Q.A}}"])
        document.add_paragraph("Antes")
        document.add_paragraph("{{KEEP}}")
        document.add_paragraph("Título del bloque")
        if data_inside:
            data_table(document, ["{{COLUMN:Q.B}}"])
        static = tool.new_table(document, 2, [100])
        tool.text_cell(static.rows[0].cells[0], "Firma")
        tool.text_cell(static.rows[1].cells[0], "Cargo")
        document.add_paragraph("Nota final{{KEEP_END}}" if close else "Nota final")
        document.add_paragraph("Después")
        return document

    def test_keep_marks_the_block_that_moves_to_the_next_page_together(self) -> None:
        template, diagnostics = self.read(self.keep_document())
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        texts = ["".join(r["t"] for line in b["ln"] for r in line) if b["k"] == "P" else b["k"] for b in body]
        # El párrafo que solo tenía {{KEEP}} desaparece; el texto junto a {{KEEP_END}} se conserva.
        self.assertEqual(texts[1:], ["Antes", "Título del bloque", "G", "Nota final", "Después"])
        self.assertEqual([b.get("kg") for b in body[1:]], [None, 3, None, None, None])
        self.assertNotIn("_ks", str(body))

    def test_keep_errors(self) -> None:
        template, diagnostics = self.read(self.keep_document(close=False))
        self.assertIsNone(template)
        self.assertIn("LAYOUT-KEEP-002", codes(diagnostics))

        template, diagnostics = self.read(self.keep_document(data_inside=True))
        self.assertIsNone(template)
        self.assertIn("LAYOUT-KEEP-003", codes(diagnostics))

        # En una tabla de datos la marca no se admite (el bloque no puede contener la tabla).
        document = base_document()
        data_table(document, ["{{KEEP}}{{COLUMN:Q.A}}{{KEEP_END}}"])
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertIn("LAYOUT-KEEP-001", codes(diagnostics))

    def test_keep_markers_inside_static_table_cells_mark_the_whole_table(self) -> None:
        document = base_document()
        data_table(document, ["{{COLUMN:Q.A}}"])
        document.add_paragraph("Antes")
        firmas = tool.new_table(document, 2, [50, 50])
        tool.text_cell(firmas.rows[0].cells[0], "Firma{{KEEP}}")
        tool.text_cell(firmas.rows[0].cells[1], "Firma 2")
        tool.text_cell(firmas.rows[1].cells[0], "Cargo")
        tool.text_cell(firmas.rows[1].cells[1], "Cargo 2")
        # Párrafo propio de la celda con solo la marca: se quita, la celda conserva su texto.
        firmas.rows[1].cells[1].add_paragraph("{{KEEP_END}}")
        document.add_paragraph("Después")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        table = next(block for block in body if block["k"] == "G")
        self.assertEqual(table.get("kg"), 1)
        self.assertNotIn("_ks", str(body))
        self.assertNotIn("_ke", str(body))
        self.assertNotIn("_ko", str(body))
        self.assertNotIn("KEEP", str(body))
        cell = table["rs"][1]["cs"][1]
        self.assertEqual(len(cell["ps"]), 1)
        self.assertEqual(cell["ps"][0]["ln"][0][0]["t"], "Cargo 2")

    def test_keep_paragraph_can_close_inside_a_later_table_cell(self) -> None:
        document = base_document()
        data_table(document, ["{{COLUMN:Q.A}}"])
        document.add_paragraph("{{KEEP}}")
        document.add_paragraph("Título")
        static = tool.new_table(document, 1, [100])
        tool.text_cell(static.rows[0].cells[0], "{{KEEP_END}}")
        document.add_paragraph("Después")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        start = next(i for i, b in enumerate(body) if b.get("kg"))
        self.assertEqual(body[start]["kg"], 2)
        self.assertEqual(body[start + 1]["k"], "G")
        # Celda que solo tenía la marca: se conserva vacía (la celda necesita un párrafo).
        self.assertEqual(len(body[start + 1]["rs"][0]["cs"][0]["ps"]), 1)

    def test_keep_rows_inside_a_data_table_group_footer(self) -> None:
        document = base_document()
        table = tool.new_table(document, 8, [50, 50])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:Q.MES}}")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(table.rows[2].cells[0], "{{GROUP_END_BREAK:Q.MES}}")
        tool.text_cell(table.rows[2].cells[1], "{{SUM:Q.A}}")
        tool.text_cell(table.rows[3].cells[0], "{{KEEP}}")            # fila solo con la marca
        tool.text_cell(table.rows[4].cells[0], "Firma 1")
        tool.text_cell(table.rows[5].cells[0], "Cargo 1")
        tool.text_cell(table.rows[6].cells[0], "Fecha{{KEEP_END}}")   # la marca junto a texto
        tool.text_cell(table.rows[7].cells[0], "Fin del grupo")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(b for b in template.layout["body"] if b["k"] == "D")
        rows = block["gf"]["rs"]
        texts = [rows[i]["cs"][0]["ps"][0]["ln"][0][0]["t"] if rows[i]["cs"][0]["ps"][0]["ln"][0] else ""
                 for i in range(len(rows))]
        self.assertEqual(texts, ["", "Firma 1", "Cargo 1", "Fecha", "Fin del grupo"])
        self.assertEqual([row.get("kr") for row in rows], [None, 3, None, None, None])
        self.assertNotIn("_k", json.dumps(template.layout))
        self.assertNotIn("KEEP", json.dumps(template.layout))

    def test_keep_rows_must_open_and_close_in_the_same_table_section(self) -> None:
        document = base_document()
        table = tool.new_table(document, 3, [50, 50])
        tool.text_cell(table.rows[0].cells[0], "Título{{KEEP}}")      # encabezado
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(table.rows[2].cells[0], "Total{{KEEP_END}}")   # pie
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertIn("LAYOUT-KEEP-002", codes(diagnostics))

    def test_single_brace_marker_is_reported_with_its_fix(self) -> None:
        document = base_document()
        data_table(document, ["{{COLUMN:Q.A}}"])
        document.add_paragraph("{KEEP}")
        document.add_paragraph("Texto {no es marcador}")
        static = tool.new_table(document, 1, [100])
        tool.text_cell(static.rows[0].cells[0], "{KEEP_END}")
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        found = [item for item in diagnostics.items if item.code == "LAYOUT-TOKEN-011"]
        self.assertEqual(len(found), 2, diagnostics.to_dict())
        fixes = {issue["written"]: issue["fix"] for issue in diagnostics.marker_issues
                 if issue["code"] == "LAYOUT-TOKEN-011"}
        self.assertEqual(fixes, {"{KEEP}": "{{KEEP}}", "{KEEP_END}": "{{KEEP_END}}"})

    @private_project_test
    def test_group_marker_resolves_reports_field_name(self) -> None:
        project_dir = private_project("jerarquia")
        diagnostics = Diagnostics(strict=True)
        model = load_reports_model(private_xml(project_dir), diagnostics)
        self.assertIsNotNone(model, diagnostics.to_dict())
        document = base_document()
        table = tool.new_table(document, 2, [100])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:F_cta22}}~~~~~~~~")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q_1.CTA8}}")

        path = save(document, self.root / "group_alias.docx")
        template = read_layout_template(path, diagnostics, model)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["hd"][0]["g"], ["NORDEN", "CTA2"])
        runs = block["hd"][0]["cs"][0]["ps"][0]["ln"][0]
        self.assertEqual("".join(run["t"] for run in runs), "~~~~~~~~")

    def test_full_width_row_before_group_repeats_independent_of_symbols(self) -> None:
        document = base_document()
        table = tool.new_table(document, 3, [100])
        tool.text_cell(table.rows[0].cells[0], "•••• sección ••••")
        tool.text_cell(table.rows[1].cells[0], "{{GROUP:Q.A}}Cuenta {{FIELD:Q.A}}")
        tool.text_cell(table.rows[2].cells[0], "{{COLUMN:Q.A}}")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual([row["g"] for row in block["hd"]], [["A"], ["A"]])
        self.assertTrue(block["hd"][0]["gh"])
        text = "".join(run["t"] for para in block["hd"][0]["cs"][0]["ps"]
                       for line in para["ln"] for run in line)
        self.assertEqual(text, "•••• sección ••••")

    def test_group_end_keeps_totals_and_signatures_with_each_group(self) -> None:
        document = base_document()
        table = tool.new_table(document, 4, [100])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:Q.A}}Comprobante {{FIELD:Q.A}}")
        tool.text_cell(table.rows[1].cells[0], "{{COLUMN:Q.A}} {{COLUMN:Q.V}}")
        tool.text_cell(table.rows[2].cells[0], "{{GROUP_END_BREAK:Q.A}}Total {{SUM:Q.V}}")
        tool.text_cell(table.rows[3].cells[0], "Firma {{FIELD:Q.SIGNATURE}}")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["gf"]["g"], ["A"])
        self.assertEqual(len(block["gf"]["rs"]), 2)
        self.assertEqual(block["ft"], [])
        self.assertEqual(block["sm"], ["V"])
        self.assertNotIn("GROUP_END_BREAK", str(block))

    def test_nested_group_end_keeps_inner_outer_and_report_totals_separate(self) -> None:
        document = base_document()
        table = tool.new_table(document, 6, [100])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:Q.PREFIX}}Prefijo {{FIELD:Q.PREFIX}}")
        tool.text_cell(table.rows[1].cells[0], "{{GROUP:Q.ACCOUNT}}Cuenta {{FIELD:Q.ACCOUNT}}")
        tool.text_cell(table.rows[2].cells[0], "{{COLUMN:Q.PREFIX}} {{COLUMN:Q.ACCOUNT}} {{COLUMN:Q.VALUE}}")
        tool.text_cell(table.rows[3].cells[0], "{{GROUP_END_NO_BREAK:Q.ACCOUNT}}Total cuenta {{SUM:Q.VALUE}}")
        tool.text_cell(table.rows[4].cells[0], "{{GROUP_END_BREAK:Q.PREFIX}}Total prefijo {{SUM:Q.VALUE}}")
        tool.text_cell(table.rows[5].cells[0], "Total general {{SUM:Q.VALUE}}")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertNotIn("gf", block)
        self.assertEqual([footer["g"] for footer in block["gfs"]], [["PREFIX", "ACCOUNT"], ["PREFIX"]])
        self.assertEqual([footer.get("br", False) for footer in block["gfs"]], [False, True])
        self.assertEqual([len(footer["rs"]) for footer in block["gfs"]], [1, 1])
        self.assertEqual(len(block["ft"]), 1)
        self.assertNotIn("GROUP_END_BREAK", str(block))
        self.assertEqual(block["sm"], ["VALUE"])

    def test_separate_group_bottom_table_stays_with_group_footer(self) -> None:
        document = base_document()
        detail = tool.new_table(document, 3, [100])
        tool.text_cell(detail.rows[0].cells[0], "{{GROUP:Q.A}}Comprobante {{FIELD:Q.A}}")
        tool.text_cell(detail.rows[1].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(detail.rows[2].cells[0], "{{GROUP_END_BREAK:Q.A}}Total")
        signatures = tool.new_table(document, 2, [50, 50])
        tool.text_cell(signatures.rows[0].cells[0], "{{GROUP_BOTTOM:Q.A}}")
        tool.text_cell(signatures.rows[1].cells[0], "Firma")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        detail_block = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertTrue(detail_block["gf"]["bottom"])
        self.assertEqual(len(detail_block["gf"]["tb"]["w"]), 2)
        self.assertAlmostEqual(detail_block["gf"]["tb"]["w"][0], 50, delta=0.02)
        self.assertEqual(len(detail_block["gf"]["tb"]["rs"]), 2)
        self.assertTrue(template.layout["body"][-1]["group_only"])
        self.assertNotIn("GROUP_BOTTOM", str(template.layout))

    def test_group_bottom_requires_explicit_word_marker(self) -> None:
        document = base_document()
        detail = tool.new_table(document, 2, [100])
        tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.A}}Total")
        signatures = tool.new_table(document, 1, [100])
        tool.text_cell(signatures.rows[0].cells[0], "Firma")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        detail_block = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertNotIn("bottom", detail_block["gf"])
        self.assertNotIn("tb", detail_block["gf"])
        # Sin GROUP_BOTTOM no va al pie de la hoja: sigue al cierre del grupo, en el flujo.
        self.assertEqual([block["k"] for block in detail_block["gf"]["bl"]], ["G"])
        self.assertTrue(template.layout["body"][-1].get("group_only"))

    def group_section_document(self, *, report_close: bool = False, report_bottom: bool = False) -> Document:
        document = base_document()
        detail = tool.new_table(document, 6 if report_close else 2, [100])
        if report_close:
            tool.text_cell(detail.rows[0].cells[0], "{{GROUP:Q.ANIO}}Año")
            tool.text_cell(detail.rows[1].cells[0], "{{GROUP:Q.MES}}Mes")
            tool.text_cell(detail.rows[2].cells[0], "{{COLUMN:Q.A}}")
            tool.text_cell(detail.rows[3].cells[0], "{{GROUP_END_NO_BREAK:Q.MES}}Total mes")
            tool.text_cell(detail.rows[4].cells[0], "{{GROUP_END_NO_BREAK:Q.ANIO}}Total año")
            tool.text_cell(detail.rows[5].cells[0], "Total general")
        else:
            tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
            tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.MES}}Total mes")
        document.add_paragraph("")
        document.add_paragraph("{{KEEP}}")
        document.add_paragraph("Firmas del mes")
        signatures = tool.new_table(document, 1, [100])
        tool.text_cell(signatures.rows[0].cells[0], "Firma{{KEEP_END}}")
        if report_bottom:
            document.add_paragraph("{{REPORT_BOTTOM}}Pie final")
        return document

    def test_content_after_a_group_close_repeats_with_each_group(self) -> None:
        template, diagnostics = self.read(self.group_section_document())
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        detail = next(block for block in body if block["k"] == "D")
        section = detail["gf"]["bl"]
        self.assertEqual([block["k"] for block in section], ["P", "P", "G"])
        self.assertEqual(section[1].get("kg"), 2)                    # KEEP sigue valiendo dentro
        self.assertTrue(all(block.get("group_only") for block in body[body.index(detail) + 1:]
                            if block["k"] != "P" or any(block["ln"][0])))
        self.assertNotIn("group_only", json.dumps(section))
        self.assertNotIn("_rc", json.dumps(template.layout))

    def test_report_close_and_report_bottom_end_the_group_section(self) -> None:
        template, diagnostics = self.read(self.group_section_document(report_close=True))
        self.assertIsNotNone(template, diagnostics.to_dict())
        detail = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertNotIn("bl", json.dumps(detail))
        self.assertFalse(any(block.get("group_only") for block in template.layout["body"]))

        template, diagnostics = self.read(self.group_section_document(report_bottom=True))
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        detail = next(block for block in body if block["k"] == "D")
        self.assertEqual([block["k"] for block in detail["gf"]["bl"]], ["P", "P", "G"])
        self.assertFalse(body[-1].get("group_only"))
        self.assertTrue(body[-1].get("rb"))

    def test_group_bottom_admits_content_before_it_but_not_after(self) -> None:
        def document_with(after: bool) -> Document:
            document = base_document()
            detail = tool.new_table(document, 2, [100])
            tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
            tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.A}}Total")
            document.add_paragraph("Observaciones del grupo")
            closing = tool.new_table(document, 1, [100])
            tool.text_cell(closing.rows[0].cells[0], "{{GROUP_BOTTOM:Q.A}}Firma")
            if after:
                document.add_paragraph("Texto después del pie")
            return document

        template, diagnostics = self.read(document_with(after=False))
        self.assertIsNotNone(template, diagnostics.to_dict())
        detail = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertIn("tb", detail["gf"])
        visible = [block for block in detail["gf"]["bl"] if not block.get("group_only")]
        self.assertEqual([block["k"] for block in visible], ["P"])

        template, diagnostics = self.read(document_with(after=True))
        self.assertIsNone(template)
        self.assertIn("LAYOUT-TABLE-008", codes(diagnostics))

    def test_only_explicit_group_repeat_rows_repeat_over_a_close_only_page(self) -> None:
        document = base_document()
        table = tool.new_table(document, 5, [50, 50])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP_REPEAT:Q.MES}}{{FIELD:Q.TITULO}}")
        tool.text_cell(table.rows[1].cells[0], "{{GROUP:Q.MES}}Saldo anterior")
        tool.text_cell(table.rows[2].cells[0], "Día")
        tool.text_cell(table.rows[3].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(table.rows[4].cells[0], "{{GROUP_END_BREAK:Q.MES}}Total")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        header = next(block for block in template.layout["body"] if block["k"] == "D")["hd"]
        self.assertTrue(header[0].get("gr"))                       # el título explícito
        self.assertEqual([row.get("gr") for row in header[1:]], [None] * (len(header) - 1))

    def test_group_end_paragraph_ends_the_content_that_repeats_with_the_group(self) -> None:
        def document_with(end_marker: str | None) -> Document:
            document = base_document()
            detail = tool.new_table(document, 2, [100])
            tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
            tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_NO_BREAK:Q.MES}}Total mes")
            document.add_paragraph("Nota de cada mes")
            if end_marker:
                document.add_paragraph(end_marker)
            document.add_paragraph("Firmas una sola vez")
            return document

        template, diagnostics = self.read(document_with("{{GROUP_END_NO_BREAK:Q.MES}}"))
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        detail = next(block for block in body if block["k"] == "D")
        texts = lambda blocks: ["".join(r["t"] for line in b["ln"] for r in line) for b in blocks
                                if b["k"] == "P" and not b.get("group_only")]
        self.assertEqual(texts(detail["gf"]["bl"]), ["Nota de cada mes"])
        self.assertEqual(texts(body), ["Firmas una sola vez"])     # el párrafo de la marca no se imprime
        self.assertNotIn("_ge", json.dumps(template.layout))

        # Debe ser el mismo marcador de la tabla (tipo y columna).
        for wrong in ("{{GROUP_END_BREAK:Q.MES}}", "{{GROUP_END_NO_BREAK:Q.OTRA}}"):
            template, diagnostics = self.read(document_with(wrong))
            self.assertIsNone(template)
            self.assertIn("LAYOUT-TABLE-008", codes(diagnostics))

        # Sin tabla de datos antes no cierra nada.
        document = base_document()
        document.add_paragraph("{{GROUP_END_BREAK:Q.MES}}")
        data_table(document, ["{{COLUMN:Q.A}}"])
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertIn("LAYOUT-TABLE-008", codes(diagnostics))

    def test_group_end_paragraph_allows_content_after_group_bottom(self) -> None:
        document = base_document()
        detail = tool.new_table(document, 2, [100])
        tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.A}}Total")
        closing = tool.new_table(document, 1, [100])
        tool.text_cell(closing.rows[0].cells[0], "{{GROUP_BOTTOM:Q.A}}Firma")
        document.add_paragraph("{{GROUP_END_BREAK:Q.A}}")
        document.add_paragraph("Resumen final")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        body = template.layout["body"]
        self.assertTrue(body[-1].get("k") == "P" and not body[-1].get("group_only"))

    def test_group_bottom_starts_at_marker_row(self) -> None:
        document = base_document()
        detail = tool.new_table(document, 2, [100])
        tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.A}}Totales :")
        signatures = tool.new_table(document, 3, [100])
        tool.text_cell(signatures.rows[0].cells[0], "Antes de la marca")
        tool.text_cell(signatures.rows[1].cells[0], "{{GROUP_BOTTOM:Q.A}}")
        tool.text_cell(signatures.rows[2].cells[0], "Firma")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        footer = next(block for block in template.layout["body"] if block["k"] == "D")["gf"]
        self.assertEqual(len(footer["rs"]), 1)
        self.assertEqual(len(footer["before_bottom"]["rs"]), 1)
        self.assertEqual(len(footer["tb"]["rs"]), 1)
        self.assertIn("Totales :", str(footer["rs"]))
        self.assertIn("Antes de la marca", str(footer["before_bottom"]))
        self.assertIn("Firma", str(footer["tb"]))

    def test_group_bottom_splits_lines_inside_a_single_cell(self) -> None:
        document = base_document()
        detail = tool.new_table(document, 2, [100])
        tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q.A}}")
        tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q.A}}Total")
        signatures = tool.new_table(document, 1, [100])
        tool.text_cell(signatures.rows[0].cells[0], "Antes\n{{GROUP_BOTTOM:Q.A}}\nFirma")

        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        footer = next(block for block in template.layout["body"] if block["k"] == "D")["gf"]
        self.assertIn("Antes", str(footer["before_bottom"]))
        self.assertNotIn("Firma", str(footer["before_bottom"]))
        self.assertIn("Firma", str(footer["tb"]))
        self.assertNotIn("Antes", str(footer["tb"]))

    def test_explicit_header_scope_markers_override_inference(self) -> None:
        document = base_document()
        table = tool.new_table(document, 5, [100])
        tool.text_cell(table.rows[0].cells[0], "{{GROUP:Q.A}}Tipo")
        tool.text_cell(table.rows[1].cells[0], "{{TABLE_HEADER_REPEAT:Q.A}}N°")
        tool.text_cell(table.rows[2].cells[0], "Continuación")
        tool.text_cell(table.rows[3].cells[0], "{{TABLE_HEADER:Q.A}}Solo inicio")
        tool.text_cell(table.rows[4].cells[0], "{{COLUMN:Q.A}}")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        block = next(item for item in template.layout["body"] if item["k"] == "D")
        self.assertEqual(block["hd"][0]["g"], ["A"])
        self.assertNotIn("g", block["hd"][1])
        self.assertNotIn("g", block["hd"][2])
        self.assertTrue(block["hd"][3]["ho"])
        # Las marcas no llegan al PDF (el motor rechaza una marca que no conoce).
        printed = json.dumps(block["hd"], ensure_ascii=False)
        for marker in ("GROUP", "TABLE_HEADER_REPEAT", "TABLE_HEADER"):
            self.assertNotIn(marker, printed)
        self.assertIn("N°", printed)
        self.assertIn("Solo inicio", printed)

    @private_project_test
    def test_group_bottom_infers_reports_group_from_field_or_summary(self) -> None:
        diagnostics = Diagnostics(strict=True)
        model = load_reports_model(private_xml(private_project("cierres")), diagnostics)
        self.assertIsNotNone(model, diagnostics.to_dict())
        for name in ("F_tip_com", "CS_imp_car"):
            with self.subTest(name=name):
                document = base_document()
                detail = tool.new_table(document, 2, [100])
                tool.text_cell(detail.rows[0].cells[0], "{{COLUMN:Q_1.NRO_COM}}")
                tool.text_cell(detail.rows[1].cells[0], "{{GROUP_END_BREAK:Q_1.NRO_COM}}Total")
                signatures = tool.new_table(document, 1, [100])
                tool.text_cell(signatures.rows[0].cells[0], "{{GROUP_BOTTOM:" + name + "}}Firma")
                local = Diagnostics(strict=True)
                template = read_layout_template(save(document, self.root / f"{name}.docx"), local, model)
                self.assertIsNotNone(template, local.to_dict())
                block = next(item for item in template.layout["body"] if item["k"] == "D")
                self.assertEqual(block["gf"]["g"], model.groups["CABECERA"])
                self.assertTrue(block["gf"]["bottom"])
                self.assertNotIn("GROUP_BOTTOM", str(block))

    @private_project_test
    def test_reports_page_repeat_and_fixed_height_come_from_the_rdf(self) -> None:
        model = load_reports_model(private_xml(private_project("formato")),
                                   Diagnostics())
        self.assertIsNotNone(model)
        # El marco del encabezado de cuenta es «allPage»; los campos no declaran elasticidad (fija).
        self.assertEqual(model.repeat_fields, {"CTA_CON1", "DES_CTA2"})
        self.assertIn("CONC1", model.fixed_fields)

        def read(group_marker: str, body_second: str) -> dict:
            document = base_document()
            table = tool.new_table(document, 2, [40, 60])
            tool.text_cell(table.rows[0].cells[0], group_marker + "{{FIELD:CTA_CON1}}")
            tool.text_cell(table.rows[0].cells[1], "{{FIELD:des_cta2}}")
            tool.text_cell(table.rows[1].cells[0], "{{COLUMN:CONC1}}")
            tool.text_cell(table.rows[1].cells[1], body_second)
            local = Diagnostics(strict=True)
            name = f"r{abs(hash((group_marker, body_second)))}.docx"
            template = read_layout_template(save(document, self.root / name), local, model)
            self.assertIsNotNone(template, local.to_dict())
            return next(item for item in template.layout["body"] if item["k"] == "D")

        block = read("{{GROUP:CTA_CON1}}", "{{COLUMN:NOMBRE1}}{{WRAP}}")
        self.assertNotIn("gh", block["hd"][0])                      # GROUP solo abre el grupo
        self.assertTrue(block["bd"]["cs"][0].get("clip"))           # Reports corta el texto
        self.assertNotIn("clip", block["bd"]["cs"][1])              # {{WRAP}}: ajusta el texto
        self.assertNotIn("WRAP", str(block))
        explicit = read("{{GROUP:Q1.CTA_CON2}}", "{{COLUMN:NOMBRE1}}")
        self.assertNotIn("gh", explicit["hd"][0])                   # marca explícita: solo al comenzar
        self.assertTrue(explicit["bd"]["cs"][1].get("clip"))
        repeat = read("{{GROUP_REPEAT:CTA_CON1}}", "{{COLUMN:NOMBRE1}}")
        self.assertTrue(repeat["hd"][0]["gh"])                      # marca explícita, campo del RDF
        self.assertEqual(repeat["hd"][0]["g"], ["CTA3", "CTA_CON2"])  # claves traducidas por Data Links
        # La directiva no se imprime ni da alto a la línea: no deja fragmentos vacíos.
        self.assertTrue(all(run["t"] for p in repeat["hd"][0]["cs"][0]["ps"] for line in p["ln"] for run in line))
        amounts = read("{{GROUP:CTA_CON1}}", "{{COLUMN:IMP_CAR1}}")
        self.assertNotIn("clip", amounts["bd"]["cs"][1])            # un monto nunca se corta

    def test_group_end_orders_imported_query_before_detail_order(self) -> None:
        from types import SimpleNamespace
        from corporate_report_compiler.workspace import _reports_query_file

        model = SimpleNamespace(name="TEST", queries={"Q": {"name": "Q", "sql": "select A, B from T order by B",
                                                            "columns": ["A", "B"]}})
        plan = SimpleNamespace(query_formulas={}, filters={}, pending=[])
        template = SimpleNamespace(layout={"body": [{"k": "D", "q": "Q", "gf": {"g": ["A"]}}]})
        sql = _reports_query_file("Q", model, plan, template)
        self.assertIn("order by 1, B", sql)

        # Reports llama CTA_CON23/CTA_CON32 a columnas cuyo alias SQL es cta_con2/cta_con3.
        # Ordenar por esos nombres daba ORA-00904; por posición es válido (también con DISTINCT).
        model.queries["Q"] = {"name": "Q", "columns": ["CTA_CON23", "CTA_CON32", "CTA_CON4"],
                              "sql": "select distinct substr(c,1,2) cta_con2, substr(c,1,3) cta_con3, c cta_con4\n"
                                     "from T\nORDER BY substr(c,1,2), c"}
        template.layout["body"][0]["gf"]["g"] = ["CTA_CON23", "CTA_CON32"]
        sql = _reports_query_file("Q", model, plan, template)
        self.assertIn("ORDER BY 1, 2, substr(c,1,2), c", sql)
        self.assertNotIn("BY CTA_CON23", sql)

        # Clave que no está en el SELECT: no se adivina, queda una nota pendiente.
        template.layout["body"][0]["gf"]["g"] = ["OTRA"]
        sql = _reports_query_file("Q", model, plan, template)
        self.assertIn("PENDIENTE GROUP_END_BREAK", sql)
        self.assertIn("ORDER BY substr(c,1,2), c", sql)

    def test_page_number_only_in_header_or_footer(self) -> None:
        document = base_document()
        tool.run(document.add_paragraph(), "Página {{PAGE}}")
        data_table(document, ["{{COLUMN:Q.A}}"])
        _template, diagnostics = self.read(document)
        self.assertIn("LAYOUT-TOKEN-003", codes(diagnostics))

    def test_column_marker_rules(self) -> None:
        document = base_document()
        tool.run(document.add_paragraph(), "{{COLUMN:Q.A}}")
        data_table(document, ["{{COLUMN:Q.A}}", "{{COLUMN:OTRA.B}}"], ["{{SUM:Q.A}}", "{{SUM:OTRA.B}}"])
        _template, diagnostics = self.read(document)
        self.assertIn("LAYOUT-TOKEN-005", codes(diagnostics))      # COLUMN fuera de una tabla de datos
        self.assertIn("LAYOUT-TOKEN-006", codes(diagnostics))      # dos consultas en la misma tabla
        misplaced = next(item for item in diagnostics.items if item.code == "LAYOUT-TOKEN-005")
        self.assertIn("Se encontró", misplaced.message)
        self.assertIn("se esperaba", misplaced.message)
        self.assertIsNotNone(misplaced.suggestion)

    def test_vertical_merge_in_layout_table(self) -> None:
        document = base_document()
        table = tool.new_table(document, 2, [30, 30])
        tool.text_cell(table.cell(0, 0), "Etiqueta")
        tool.text_cell(table.cell(0, 1), "Primero")
        tool.text_cell(table.cell(1, 1), "Segundo")
        table.cell(0, 0).merge(table.cell(1, 0))
        data_table(document, ["{{COLUMN:Q.A}}"])
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        rows = template.layout["body"][0]["rs"]
        self.assertEqual(rows[0]["cs"][0]["rs"], 2)
        self.assertEqual([cell["c"] for cell in rows[1]["cs"]], [1])
        self.assertEqual(rows[0]["cs"][0]["ps"][0]["ln"][0][0]["t"], "Etiqueta")

    def test_vertical_merge_across_data_detail_is_rejected(self) -> None:
        document = base_document()
        table = tool.new_table(document, 3, [30, 30])
        tool.text_cell(table.cell(0, 0), "Etiqueta")
        tool.text_cell(table.cell(1, 1), "{{COLUMN:Q.A}}")
        table.cell(0, 0).merge(table.cell(1, 0))
        _template, diagnostics = self.read(document)
        self.assertIn("LAYOUT-TABLE-004", codes(diagnostics))

    def test_vertical_merge_in_static_data_header(self) -> None:
        document = base_document()
        table = tool.new_table(document, 3, [30, 30])
        tool.text_cell(table.cell(0, 0), "Cabecera")
        tool.text_cell(table.cell(0, 1), "Primera línea")
        tool.text_cell(table.cell(1, 1), "Segunda línea")
        tool.text_cell(table.cell(2, 0), "{{COLUMN:Q.A}}")
        tool.text_cell(table.cell(2, 1), "{{COLUMN:Q.B}}")
        table.cell(0, 0).merge(table.cell(1, 0))
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        data = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertEqual(data["hd"][0]["cs"][0]["rs"], 2)
        self.assertEqual([cell["c"] for cell in data["hd"][1]["cs"]], [1])

    def test_vertical_merge_in_adjacent_group_titles(self) -> None:
        document = base_document()
        table = tool.new_table(document, 4, [30, 30])
        tool.text_cell(table.cell(0, 0), "{{FIELD:Q.K}}")
        tool.text_cell(table.cell(1, 0), "Cuenta")
        tool.text_cell(table.cell(1, 1), "Importe")
        tool.text_cell(table.cell(2, 1), "S/")
        tool.text_cell(table.cell(3, 0), "{{COLUMN:Q.K}}")
        tool.text_cell(table.cell(3, 1), "{{COLUMN:Q.V}}")
        table.cell(1, 0).merge(table.cell(2, 0))
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        data = next(block for block in template.layout["body"] if block["k"] == "D")
        self.assertEqual(data["hd"][1]["cs"][0]["rs"], 2)
        self.assertEqual(data["hd"][1]["g"], data["hd"][2]["g"])
        self.assertTrue(data["hd"][1]["gh"] and data["hd"][2]["gh"])

    def test_rectangular_merge_has_both_spans(self) -> None:
        document = base_document()
        table = tool.new_table(document, 2, [20, 20, 20])
        tool.text_cell(table.cell(0, 0), "Bloque")
        table.cell(0, 0).merge(table.cell(1, 1))
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        rows = template.layout["body"][0]["rs"]
        self.assertEqual((rows[0]["cs"][0]["sp"], rows[0]["cs"][0]["rs"]), (2, 2))
        self.assertEqual([cell["c"] for cell in rows[1]["cs"]], [2])

    def test_rows_shorter_than_the_table_are_accepted(self) -> None:
        # Word: fila acortada arrastrando su borde -> columnas vacías gridBefore/gridAfter.
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        document = base_document()
        table = tool.new_table(document, 2, [20, 20, 20])
        rows = table._tbl.findall(qn("w:tr"))
        for row, (name, keep) in zip(rows, (("w:gridAfter", 0), ("w:gridBefore", 2))):
            cells = row.findall(qn("w:tc"))
            for index, cell in enumerate(cells):
                if index != keep:
                    row.remove(cell)
            props = row.find(qn("w:trPr"))
            if props is None:
                props = OxmlElement("w:trPr")
                row.insert(0, props)
            gap = OxmlElement(name)
            gap.set(qn("w:val"), "2")
            props.append(gap)
        data_table(document, ["{{COLUMN:Q.A}}"])
        template, diagnostics = self.read(document)
        self.assertNotIn("LAYOUT-TABLE-005", codes(diagnostics))
        self.assertNotIn("LAYOUT-TABLE-003", codes(diagnostics))
        grid = next(block for block in template.layout["body"] if block.get("k") == "G")
        self.assertEqual([cell["c"] for cell in grid["rs"][0]["cs"]], [0])        # hueco al final
        self.assertEqual([cell["c"] for cell in grid["rs"][1]["cs"]], [2])        # hueco al inicio

    def test_floating_table_is_warned(self) -> None:
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        document = base_document()
        table = tool.new_table(document, 1, [30, 30])
        position = OxmlElement("w:tblpPr")
        position.set(qn("w:vertAnchor"), "text")
        position.set(qn("w:tblpY"), "-4283")
        table._tbl.tblPr.append(position)
        data_table(document, ["{{COLUMN:Q.A}}"])
        _template, diagnostics = self.read(document)
        warning = next(item for item in diagnostics.items if item.code == "LAYOUT-TABLE-006")
        self.assertEqual(warning.severity, "WARNING")
        self.assertIn("Ajuste del texto: Ninguno", warning.suggestion)

    def test_empty_markers_from_ai_are_listed_as_pending(self) -> None:
        document = base_document()
        tool.new_table(document, 1, [30, 30])
        tool.text_cell(document.tables[0].rows[0].cells[0], "Código : {{FIELD:}}")
        data_table(document, ["{{COLUMN:}}", "{{COLUMN:}}"], ["", "{{SUM:}}"])
        path = save(document, self.root / "ia.docx")

        diagnostics = Diagnostics(strict=True)
        self.assertIsNone(read_layout_template(path, diagnostics))
        pending = [item for item in diagnostics.items if item.code == "LAYOUT-TOKEN-008"]
        self.assertEqual(len(pending), 4)
        self.assertEqual(codes(diagnostics), {"LAYOUT-TOKEN-008"})
        self.assertIn("CONSULTA.COLUMNA", pending[0].suggestion)


class LayoutProjectTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.copy = Path(self.temporary.name) / "cuenta_academica"
        shutil.copytree(DEMO, self.copy)
        self.project = self.copy / "generado" / "cuenta_academica.report.json"

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def edit(self, change) -> None:
        raw = json.loads(self.project.read_text(encoding="utf-8"))
        change(raw)
        self.project.write_text(json.dumps(raw), encoding="utf-8")

    def test_demo_project_validates(self) -> None:
        result = validate_project(self.project)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        self.assertEqual(result.kind, "layout")

    def test_undeclared_bind_missing_query_and_unknown_field(self) -> None:
        def change(raw: dict) -> None:
            raw["parameters"] = []
            del raw["queries"]["ATRASOS"]
            del raw["constants"]["SISTEMA"]
        self.edit(change)
        found = codes(validate_project(self.project).diagnostics)
        self.assertIn("LAYOUT-PROJECT-022", found)
        self.assertIn("LAYOUT-PROJECT-040", found)
        self.assertIn("LAYOUT-PROJECT-042", found)

    def test_compile_places_upload_files_next_to_docx(self) -> None:
        output, process_directory = workspace_outputs(self.project)
        result = compile_project(self.project, output, process_directory=process_directory)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        names = {path.relative_to(self.copy).as_posix() for path in result.artifacts}
        self.assertEqual(names, {"apex_process.sql", "rpt_cuenta_academica.sql", "generado/layout.json", "generado/validation.json"})
        package = (self.copy / "rpt_cuenta_academica.sql").read_text(encoding="utf-8")
        self.assertIn("FUNCTION build(", package)
        self.assertIn("p_cod_alumno IN VARCHAR2", package)
        self.assertIn("FUNCTION q_cuotas RETURN CLOB", package)
        self.assertIn("rpt_layout.render(", package)
        self.assertIn("Estilo editable: cada borde usa", package)
        self.assertIn('"body": [\n', package)
        self.assertIn(":P71_COD_ALUMNO", (self.copy / "apex_process.sql").read_text(encoding="utf-8"))

    def test_committed_demo_outputs_match_a_fresh_compilation(self) -> None:
        output, process_directory = workspace_outputs(self.project)
        compile_project(self.project, output, process_directory=process_directory)
        for relative in ("apex_process.sql", "rpt_cuenta_academica.sql", "generado/layout.json"):
            self.assertEqual((self.copy / relative).read_bytes(), (DEMO / relative).read_bytes(), relative)

    def test_static_row_conditions_compile_with_null_guard_and_reverse_removal_order(self) -> None:
        source = self.copy / "cuenta_academica.docx"
        document = Document(source)
        table = document.add_table(rows=3, cols=2)
        table.cell(0, 0).text = "RESULTADO {{SHOW_IF_PARAM:MES='12'}}"
        table.cell(0, 1).text = "20.00"
        table.cell(1, 0).text = "RESERVA {{SHOW_IF_PARAM:MES='12'}}"
        table.cell(1, 1).text = "5.00"
        table.cell(2, 0).text = "UTILIDAD NETA"
        save(document, source)
        self.assertIn("LAYOUT-ROW-IF-003", codes(validate_project(self.project).diagnostics))
        self.edit(lambda raw: raw["parameters"].append({"name": "MES", "item": "P1_MES", "type": "VARCHAR2"}))

        generated, process_directory = workspace_outputs(self.project)
        result = compile_project(self.project, generated, process_directory=process_directory)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        rows = [block["rs"] for block in result.definition["layout"]["body"]           # la tabla agregada al final
                if block["k"] == "G" and any("row_if" in row for row in block["rs"])][-1]
        self.assertEqual([row.get("row_if") for row in rows], [("MES", "12"), ("MES", "12"), None])
        self.assertNotIn("{{SHOW_IF_PARAM:", json.dumps(rows))
        package = (process_directory / "rpt_cuenta_academica.sql").read_text(encoding="utf-8")
        self.assertEqual(package.count("IF p_mes IS NULL OR p_mes <> '12' THEN"), 2)
        self.assertLess(package.index("l_rows.remove(1)"), package.index("l_rows.remove(0)"))
        self.assertIn("p_layout  => l_layout.to_clob,", package)

    def test_pdf_is_downloaded_by_default_and_can_open_inline(self) -> None:
        from corporate_report_compiler.apex_guide import process_code

        self.assertIn("Content-Disposition: attachment; filename=\"cuenta_academica.pdf\"",
                      process_code(validate_project(self.project)))
        raw = json.loads(self.project.read_text(encoding="utf-8"))
        raw["disposition"] = "inline"
        self.project.write_text(json.dumps(raw), encoding="utf-8")
        self.assertIn("Content-Disposition: inline;", process_code(validate_project(self.project)))
        raw["disposition"] = "abrir"
        self.project.write_text(json.dumps(raw), encoding="utf-8")
        self.assertIn("LAYOUT-PROJECT-007", {item.code for item in validate_project(self.project).diagnostics.items})

    def test_viewer_saves_the_pdf_with_rpt_visor_and_opens_a_tab(self) -> None:
        from corporate_report_compiler.apex_guide import (build_detailed_instructions, build_paste_instructions,
                                                          process_code)

        raw = json.loads(self.project.read_text(encoding="utf-8"))
        raw["disposition"] = "viewer"
        self.project.write_text(json.dumps(raw), encoding="utf-8")
        result = validate_project(self.project)
        self.assertTrue(result.valid)
        code = process_code(result)
        report = result.definition["report"]
        name = f"VER_{report['id']}"
        items = ",".join(f"#{p['item']}" for p in result.definition["parameters"])
        # Ajax Callback: genera, guarda con RPT_VISOR y devuelve la dirección; sin descarga directa.
        self.assertIn(f"Processing > Ajax Callback, con el nombre {name}", code)
        self.assertIn(f"l_url := rpt_visor.guardar(l_pdf, '{report['file_name']}', :APP_USER);", code)
        self.assertIn("apex_json.write('url', l_url);", code)
        self.assertIn("apex_json.write('mensaje', sqlerrm);", code)
        self.assertNotIn("wpg_docload", code)
        self.assertNotIn("Content-Disposition", code)
        # El JavaScript abre la pestaña antes de la llamada y envía los filtros.
        script = code[code.index("/*"):code.index("*/")]
        self.assertLess(script.index('window.open("", "_blank")'), script.index("apex.server.process("))
        self.assertIn(f'apex.server.process("{name}", {{pageItems: "{items}"}}, {{dataType: "json"}})', script)
        self.assertEqual(code.count("*/"), 1)
        # Nada después de end;: con un comentario al final APEX agrega un «;» y responde PLS-00103.
        self.assertTrue(code.rstrip().endswith("end;"))
        self.assertLess(code.index("*/"), code.index("declare"))
        for guide in (build_paste_instructions(result, code), build_detailed_instructions(result)):
            self.assertIn("Ajax Callback", guide)
            self.assertIn(f"Name: {name}", guide)
            self.assertIn("Defined by Dynamic Action", guide)
            self.assertIn("rpt_visor.sql", guide)
            self.assertNotIn("Reload on Submit: Always", guide)

    def test_rpt_visor_keeps_pdfs_ten_minutes_behind_random_tokens(self) -> None:
        source = (ROOT / "sql" / "modo_layout" / "rpt_visor.sql").read_text(encoding="utf-8")
        self.assertIn("c_vida_minutos CONSTANT PLS_INTEGER := 10;", source)
        self.assertIn("repeat_interval => 'FREQ=MINUTELY;INTERVAL=10'", source)
        self.assertIn("SYS.DBMS_CRYPTO.RANDOMBYTES(32)", source)
        self.assertIn("REGEXP_LIKE(p_token, '^[0-9A-F]{64}$')", source)
        self.assertIn("PRAGMA AUTONOMOUS_TRANSACTION;", source)
        # Se entrega solo si no venció, con su nombre y sin caché; la pestaña avisa al cerrarse.
        pdf = source[source.index("    PROCEDURE pdf(p_token"):source.index("END pdf;")]
        self.assertIn("WHERE  token = p_token AND creado > l_vence;", pdf)
        # Una función privada del body no se puede usar dentro de SQL (PLS-00231).
        self.assertNotRegex(source, r"creado\s*[<>]=?\s*vence")
        self.assertIn("Content-Disposition: inline; filename=\"' || l_archivo || '.pdf\"", pdf)
        self.assertIn("Cache-Control: no-store", pdf)
        page = source[source.index("    PROCEDURE pagina(p_token"):source.index("END pagina;")]
        self.assertIn('<iframe src="../pdf/', page)
        self.assertIn('navigator.sendBeacon("../borrar/', page)
        for pattern in ("ver/:token", "pdf/:token/:archivo", "borrar/:token"):
            self.assertIn(f"p_pattern     => '{pattern}'", source)

    def test_plain_ticket_without_table_uses_word_page_size(self) -> None:
        document = Document()
        section = document.sections[0]
        section.page_width = Mm(79)
        section.page_height = Mm(44)
        section.top_margin = section.bottom_margin = Mm(3)
        section.left_margin = section.right_margin = Mm(3)
        document.add_paragraph("Turno {{FIELD:TICKET}}")
        source = self.copy.parent / "ticket.docx"
        save(document, source)

        imported = import_docx(source, projects_root=self.copy.parent / "tickets", page="5")
        self.assertTrue(imported.written, imported.diagnostics.to_dict())
        project = imported.paths.project
        raw = json.loads(project.read_text(encoding="utf-8"))
        self.assertEqual(raw["queries"], {})
        self.assertEqual(raw["disposition"], "viewer")      # el PDF se ve en una pestaña (RPT_VISOR)
        self.assertEqual(raw["parameters"][0]["item"], "P5_TICKET")

        generated, process_directory = workspace_outputs(project)
        result = compile_project(project, generated, process_directory=process_directory)
        self.assertTrue(result.valid, result.diagnostics.to_dict())
        self.assertEqual(result.definition["layout"]["page"]["w"], 79)
        self.assertAlmostEqual(result.definition["layout"]["page"]["h"], 44, delta=0.02)
        self.assertIn("p_ticket => :P5_TICKET", (process_directory / "apex_process.sql").read_text(encoding="utf-8"))

    def test_single_cell_ticket_is_imported_as_layout(self) -> None:
        document = Document()
        document.sections[0].page_width = Mm(80)
        document.sections[0].page_height = Mm(50)
        document.sections[0].top_margin = document.sections[0].bottom_margin = Mm(3)
        document.sections[0].left_margin = document.sections[0].right_margin = Mm(3)
        document.add_table(rows=1, cols=1).cell(0, 0).text = "{{FIELD:TICKET}}"
        source = save(document, self.copy.parent / "celda.docx")
        imported = import_docx(source, projects_root=self.copy.parent / "tickets", page="5")
        self.assertTrue(imported.written, imported.diagnostics.to_dict())
        self.assertEqual(json.loads(imported.paths.project.read_text(encoding="utf-8"))["parameters"][0]["item"],
                         "P5_TICKET")


if __name__ == "__main__":
    unittest.main()
