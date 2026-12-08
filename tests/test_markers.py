"""Catálogo único de marcadores (markers.py): los patrones derivados no cambian el lenguaje."""

from __future__ import annotations

import unittest

from corporate_report_compiler import markers
from corporate_report_compiler.markers import (
    CATALOG, MARKER_PATTERN, ROW_DIRECTIVE_PATTERN, UNQUALIFIED_PATTERN,
    VALUE_PATTERN, base_kind, catalog, format_marker, needs_name, zones_for,
)


class CatalogPatternTests(unittest.TestCase):
    def test_structural_markers_use_a_name_and_are_removed_from_text(self) -> None:
        for kind in ("TABLE_HEADER_REPEAT", "GROUP", "GROUP_REPEAT", "GROUP_END_BREAK",
                     "GROUP_END_NO_BREAK", "GROUP_BOTTOM"):
            with self.subTest(kind=kind):
                self.assertIsNotNone(MARKER_PATTERN.fullmatch(f"{kind}:Q.COL"))
                self.assertEqual(ROW_DIRECTIVE_PATTERN.sub("", f"{{{{{kind}:Q.COL}}}}Texto"), "Texto")
                if kind != "TABLE_HEADER_REPEAT":
                    self.assertIsNotNone(UNQUALIFIED_PATTERN.fullmatch(f"{kind}:F_COL"))

    def test_empty_values_report_the_missing_name(self) -> None:
        self.assertIsNotNone(markers.EMPTY_MARKER_PATTERN.fullmatch("COLUMN:"))
        self.assertIsNone(markers.EMPTY_MARKER_PATTERN.fullmatch("WRAP:"))


class CatalogTests(unittest.TestCase):
    def test_base_kinds(self) -> None:
        self.assertEqual(base_kind("avg"), "SUM")
        self.assertEqual(base_kind("COUNT"), "SUM")
        self.assertEqual(base_kind("GROUP_REPEAT"), "GROUP")
        self.assertEqual(base_kind("GROUP_END_NO_BREAK"), "GROUP_END_BREAK")
        self.assertEqual(base_kind("FIELD"), "FIELD")

    def test_zones_and_names(self) -> None:
        self.assertEqual(zones_for("COLUMN"), {"data-body", "data-group"})
        self.assertEqual(zones_for("AVG"), {"data-header", "data-group", "data-footer"})
        self.assertEqual(zones_for("GROUP_END_NO_BREAK"), {"data-footer", "body"})
        self.assertEqual(zones_for("PAGES"), {"page"})
        self.assertIsNone(zones_for("FIELD"))
        self.assertTrue(needs_name("TABLE_HEADER"))
        self.assertTrue(needs_name("GROUP_BOTTOM"))
        self.assertFalse(needs_name("KEEP"))
        self.assertFalse(needs_name("GENERATED_AT"))

    def test_every_example_is_recognized(self) -> None:
        directives = {
            "SHOW_IF_NONZERO": markers.SHOW_IF_NONZERO_PATTERN, "HIDE_EMPTY": markers.HIDE_EMPTY_PATTERN,
            "SHOW_EMPTY": markers.SHOW_EMPTY_PATTERN, "SHOW_IF_PARAM": markers.SHOW_IF_PARAM_PATTERN,
            "COLUMNS": markers.SIDE_DIRECTIVE, "COLUMNS_END": markers.SIDE_DIRECTIVE,
            "TABLE": markers.SIDE_DIRECTIVE, "AFTER": markers.SIDE_DIRECTIVE,
        }
        for spec in CATALOG:
            with self.subTest(kind=spec.kind):
                if spec.grammar == "directive":
                    self.assertRegex(spec.example, directives[spec.kind])
                    continue
                inners = [m.group(1) for m in markers.TOKEN_PATTERN.finditer(spec.example)]
                self.assertTrue(inners)
                self.assertTrue(any(MARKER_PATTERN.match(inner) for inner in inners), spec.example)

    def test_format_marker(self) -> None:
        self.assertEqual(format_marker("SUM", "q.monto", "990.00"), "{{SUM:Q.MONTO|990.00}}")
        self.assertEqual(format_marker("PAGE"), "{{PAGE}}")
        self.assertEqual(format_marker("GROUP_END_NO_BREAK", "Q.CTA"), "{{GROUP_END_NO_BREAK:Q.CTA}}")
        self.assertEqual(format_marker("LABEL_IF", "Q.OBS", "Observación:"), "{{LABEL_IF:Q.OBS|Observación:}}")
        for args in (("PAGE", "X"), ("FIELD",), ("GROUP", "Q.A", "9"), ("LABEL_IF", "Q.A"), ("SHOW_IF_NONZERO", "Q.A"),
                     ("NOPE", "X"), ("FIELD", "1X"), ("SUM", "Q.A", "a|b"), ("DESCONOCIDO", "Q.A")):
            with self.subTest(args=args), self.assertRaises(ValueError):
                format_marker(*args)

    def test_catalog_for_interface(self) -> None:
        layout = {item["kind"] for item in catalog()}
        self.assertLessEqual({"COLUMN", "SUM", "GROUP", "KEEP", "SHOW_IF_NONZERO", "COLUMNS"}, layout)
        keep = next(item for item in catalog() if item["kind"] == "KEEP")
        self.assertEqual(keep["pair"], "KEEP_END")
        self.assertFalse(keep["printed"])

    def test_value_pattern_reads_compiled_text(self) -> None:
        found = [(m.group(1), m.group(2), m.group(3)) for m in VALUE_PATTERN.finditer(
            "Total {{SUM:Q.MONTO|990.00}} de {{FIELD:CLIENTE}} y {{PAGE}}")]
        self.assertEqual(found, [("SUM", "Q.MONTO", "990.00"), ("FIELD", "CLIENTE", None)])


if __name__ == "__main__":
    unittest.main()
