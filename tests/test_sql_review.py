from __future__ import annotations

from pathlib import Path
import shutil
import tempfile
import unittest

from corporate_report_compiler import sql_review
from corporate_report_compiler.compiler import validate_project
from corporate_report_compiler.sql_review import (
    QueryExpectation, analyze_select, check_against_report, check_syntax, expectations, review_project, review_text,
)

ROOT = Path(__file__).resolve().parents[1]
HAS_SQLFLUFF = sql_review.available()

QUERY = """select a.cod_adm, nvl(sum(b.monto), 0) total, decode(a.tip, 'T', 'Titular', 'Otro') tipo
from bdatos.socios@dl_11g a, movs b
where a.cod_adm = b.cod_adm(+) and a.ano = :p70_año
group by a.cod_adm, a.tip
order by 1"""


def first(text: str):
    issues = check_syntax(text)
    return issues[0] if issues else None


@unittest.skipUnless(HAS_SQLFLUFF, "sqlfluff no está instalado")
class SyntaxTests(unittest.TestCase):
    """Errores típicos al escribir SQL: línea, columna, mensaje en español y sugerencia."""

    def test_valid_oracle_sql_has_no_issues(self) -> None:
        self.assertEqual(check_syntax(QUERY), [])               # (+), @dblink, :bind con ñ, decode

    def test_misspelled_keywords_suggest_the_right_one(self) -> None:
        cases = {"selec": ("select", "selec", "SELECT"), "frmo": ("from", "frmo", "FROM"),
                 "wher": ("where", "wher", "WHERE"), "byy": ("order by", "order byy", "BY")}
        for name, (old, new, keyword) in cases.items():
            with self.subTest(name):
                issue = first(QUERY.replace(old, new, 1))
                self.assertEqual(issue.severity, "error")
                self.assertEqual(issue.suggestion, f"¿Quiso decir {keyword}?")
                line = QUERY.replace(old, new, 1).split("\n")[issue.line - 1]
                self.assertEqual(line[issue.column - 1:issue.column - 1 + issue.length].lower(), name)

    def test_misspelled_from_read_as_an_alias_is_still_found(self) -> None:
        issue = first("select a.x, b.y\n  frmo tabla a")
        self.assertEqual((issue.line, issue.column, issue.length, issue.suggestion), (2, 3, 4, "¿Quiso decir FROM?"))

    def test_brackets_quotes_commas_and_repeated_words(self) -> None:
        self.assertEqual(first(QUERY.replace("nvl(sum(b.monto), 0)", "nvl(sum(b.monto, 0)")).message,
                         "Este paréntesis no se cierra.")
        self.assertIn("Paréntesis de más", first(QUERY.replace("0) total", "0)) total")).message)
        quote = check_syntax(QUERY.replace("'Otro')", "'Otro)"))
        self.assertEqual([issue.code for issue in quote], ["SQL-REV-004"])     # solo la causa
        self.assertIn("coma", first(QUERY.replace("total, decode", "total decode")).suggestion)
        self.assertEqual(first(QUERY.replace(" and a.ano", " and and a.ano")).suggestion, "«AND» está repetido.")
        self.assertEqual(first(QUERY.replace("group by", "group")).suggestion, "Falta BY: GROUP BY …")

    def test_messages_show_the_text_as_written(self) -> None:
        issue = first(QUERY.replace(" and a.ano", " and and a.ano"))
        self.assertIn(":p70_año", issue.message)

    def test_db_link_on_a_column(self) -> None:
        issue = first("select a.x from t@dl a, u@dl c\nwhere a.k = c.k@DL (+)")
        self.assertEqual(issue.code, "SQL-REV-005")
        self.assertEqual((issue.line, issue.column), (2, 13))
        self.assertIn("c.k@DL", issue.message)

    def test_reports_formula_plsql(self) -> None:
        formula = """function CF_1Formula return Char is
  x varchar2(10);
begin
  select nom into x from bdatos.meses@dl_11g where num_mes = :mes;
  return (x);
end;"""
        self.assertEqual(check_syntax(formula), [])
        # El analizador marca el comienzo del bloque: la palabra mal escrita se busca adentro.
        for old, new, keyword, line in [("begin", "begni", "BEGIN", 3), (" into x", " inot x", "INTO", 4),
                                        ("end;", "edn;", "END", 6)]:
            with self.subTest(new):
                issue = first(formula.replace(old, new))
                self.assertEqual((issue.line, issue.suggestion), (line, f"¿Quiso decir {keyword}?"))

    def test_select_columns_and_order(self) -> None:
        info = analyze_select('select a.cod, nvl(b,0) total, c "Tipo", d + 1, t.* from t order by total, 1, nvl(a,0)')
        self.assertEqual(info.names, ["COD", "TOTAL", "Tipo", None, "*"])
        self.assertTrue(info.star)
        self.assertEqual([item.position for item in info.order], [2, 1, None])
        self.assertIsNone(analyze_select("select from"))


class OwnRulesTests(unittest.TestCase):
    def test_trailing_comma_before_from_even_without_sqlfluff(self) -> None:
        original = sql_review._linter
        sql_review._linter = lambda: None
        try:
            issues = check_syntax("select a,\n       b,\n  from t")
        finally:
            sql_review._linter = original
        self.assertEqual([(issue.line, issue.column, issue.code) for issue in issues], [(2, 9, "SQL-REV-002")])


@unittest.skipUnless(HAS_SQLFLUFF, "sqlfluff no está instalado")
class ReportCoherenceTests(unittest.TestCase):
    def test_word_column_missing_from_the_select(self) -> None:
        expected = QueryExpectation("ALUMNO", "q_alumno.sql", used=["COD", "NOMBRE"])
        issues = review_text("select a.cod, a.nombres from t a", "q_alumno.sql", expected)
        self.assertEqual([issue.code for issue in issues], ["SQL-REV-010"])
        self.assertIn("ALUMNO.NOMBRE", issues[0].message)
        self.assertIn("NOMBRES", issues[0].suggestion)
        self.assertEqual(review_text("select a.cod, x.nom as nombre from t a", "q_alumno.sql", expected), [])

    def test_migrated_columns_go_by_position(self) -> None:
        expected = QueryExpectation("Q", "q_q.sql", columns=["COD", "NOM", "MONTO"], used=["MONTO"])
        missing = review_text("select cod, nom from t", "q_q.sql", expected)
        self.assertEqual([issue.code for issue in missing], ["SQL-REV-011"])
        self.assertIn("MONTO", missing[0].message)
        shifted = review_text("select nom, cod, monto from t", "q_q.sql", expected)
        self.assertEqual([issue.code for issue in shifted], ["SQL-REV-012", "SQL-REV-012"])
        renamed = review_text("select cod, nombre_x, monto, extra from t", "q_q.sql", expected)
        self.assertEqual(renamed, [])           # otro nombre en su lugar o columnas al final: está bien

    def test_order_by_must_keep_the_word_groups_together(self) -> None:
        expected = QueryExpectation("Q", "q_q.sql", groups=["CTA"])
        self.assertEqual(review_text("select cta, monto from t order by cta, monto", "q_q.sql", expected), [])
        self.assertEqual(review_text("select cta, monto from t order by 1", "q_q.sql", expected), [])
        late = review_text("select cta, monto from t order by monto, cta", "q_q.sql", expected)
        self.assertEqual([issue.code for issue in late], ["SQL-REV-021"])
        none = review_text("select cta, monto from t", "q_q.sql", expected)
        self.assertEqual([issue.code for issue in none], ["SQL-REV-020"])
        unknown = review_text("select cta, monto from t order by nvl(monto, 0)", "q_q.sql", expected)
        self.assertEqual(unknown, [])          # una expresión que no se ubica: no se opina
        migrated = QueryExpectation("Q", "q_q.sql", columns=["CTA", "MONTO"], groups=["CTA"])
        self.assertEqual(check_against_report(analyze_select("select cta, monto from t"), migrated), [])

    def test_expectations_come_from_the_compiled_layout(self) -> None:
        report = ROOT / "fixtures" / "academico" / "cuenta_academica" / "generado" / "cuenta_academica.report.json"
        if not report.exists():
            self.skipTest("Falta el proyecto demo")
        found = expectations(validate_project(report, strict=True).definition)
        self.assertIn("NOMBRE", found["q_alumno.sql"].used)
        self.assertIsNone(found["q_alumno.sql"].columns)


@unittest.skipUnless(HAS_SQLFLUFF, "sqlfluff no está instalado")
class ProjectReviewTests(unittest.TestCase):
    def setUp(self) -> None:
        from corporate_report_compiler.studio import create_from_rdf

        self._tmp = tempfile.TemporaryDirectory()
        created = create_from_rdf(ROOT / "tests" / "fixtures" / "reports_demo.xml", Path(self._tmp.name) / "proyectos")
        self.report = Path(created["project"])

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_migrated_project_is_clean_until_the_sql_breaks(self) -> None:
        self.assertEqual(review_project(self.report), [])
        query = sorted(self.report.parent.glob("q_*.sql"))[0]
        query.write_text(query.read_text(encoding="utf-8").replace("from", "frmo", 1), encoding="utf-8")
        found = dict(review_project(self.report))
        self.assertEqual([issue.suggestion for issue in found[query.name]], ["¿Quiso decir FROM?"])

    def test_cli(self) -> None:
        import contextlib
        import io

        from corporate_report_compiler.cli import main

        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            self.assertEqual(main(["revisar-sql", "--project", str(self.report)]), 0)
        self.assertIn("sin observaciones", output.getvalue())


if __name__ == "__main__":
    unittest.main()
