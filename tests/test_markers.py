"""Catálogo único de marcadores (markers.py): los patrones derivados no cambian el lenguaje."""

from __future__ import annotations

import itertools
import re
import unittest

from corporate_report_compiler import markers
from corporate_report_compiler.markers import (
    CATALOG,
    MARKER_PATTERN,
    ROW_DIRECTIVE_PATTERN,
    SPECS,
    UNQUALIFIED_PATTERN,
    VALUE_PATTERN,
    base_kind,
    catalog,
    format_marker,
    needs_name,
    spec_for,
    zones_for,
)

IDENT = r"[A-Z][A-Z0-9_$#]{0,29}"
# Patrones tal como estaban escritos antes del catálogo: el lenguaje del Word no debe cambiar.
HISTORICAL_MARKER = (
    r"^(?P<kind>PAGE|PAGES|REPORT_TITLE|APP_USER|GENERATED_AT|AUTO|FIELD|LABEL|COLUMN|SUM|AVG|COUNT|TABLE_HEADER|"
    r"PAGE_HEADER|GROUP_HEADER|GROUP_REPEAT|GROUP_BOTTOM|KEEP_BOTTOM|WRAP|REPORT_BOTTOM|KEEP_END|KEEP|"
    r"GROUP_END(?:_N[1-9][0-9]*|_NO_BREAK)?|GROUP)"
    rf"(?::(?P<name>{IDENT}(?:\.{IDENT})?))?(?:\|(?P<mask>[^{{}}|]{{1,60}}))?$"
)
HISTORICAL_UNQUALIFIED = re.compile(
    r"^\s*(?P<kind>AUTO|FIELD|COLUMN|SUM|AVG|COUNT|GROUP_BOTTOM|KEEP_BOTTOM|GROUP_REPEAT|"
    r"GROUP_END(?:_N[1-9][0-9]*|_NO_BREAK)?|GROUP)\s*:\s*(?P<name>[^|.\s][^|.]*?)\s*(?:\|(?P<mask>[^{}|]{1,60}))?$",
    re.IGNORECASE,
)
HISTORICAL_ROW_DIRECTIVE = re.compile(
    r"\{\{\s*(?:TABLE_HEADER|PAGE_HEADER|GROUP_HEADER|GROUP_REPEAT|GROUP_END(?:_N[1-9][0-9]*|_NO_BREAK)?|"
    r"GROUP_BOTTOM|KEEP_BOTTOM|GROUP)\s*:\s*" + IDENT + r"(?:\." + IDENT + r")?\s*\}\}",
    re.IGNORECASE,
)


class CatalogPatternTests(unittest.TestCase):
    def test_general_pattern_is_unchanged(self) -> None:
        self.assertEqual(MARKER_PATTERN.pattern, HISTORICAL_MARKER)

    def test_empty_marker_and_builtins_are_unchanged(self) -> None:
        self.assertEqual(markers.EMPTY_MARKER_PATTERN.pattern, r"^\s*(AUTO|FIELD|COLUMN|SUM|AVG|COUNT)\s*:\s*(\|.*)?$")
        self.assertEqual(markers.SIMPLE_BUILTINS, {"REPORT_TITLE", "APP_USER", "GENERATED_AT"})

    def test_derived_patterns_accept_exactly_the_same_text(self) -> None:
        kinds = [spec.kind for spec in CATALOG] + ["GROUP_END_N1", "GROUP_END_N12", "GROUP_END_N0", "GROUPX",
                                                   "Group_End_n2", "keep"]
        names = ["", ":X", ":Q.COL", ":F_115", ": f x ", ":Q.", ":Q.C.D"]
        masks = ["", "|990.00", "|", "|a|b"]
        for kind, name, mask, pad in itertools.product(kinds, names, masks, ["", " "]):
            for inner in (pad + kind + name + mask, kind + pad + name + mask):
                with self.subTest(inner=inner):
                    old, new = HISTORICAL_UNQUALIFIED.match(inner), UNQUALIFIED_PATTERN.match(inner)
                    self.assertEqual(old and old.groupdict(), new and new.groupdict())
                    text = "{{" + inner + "}}"
                    self.assertEqual(HISTORICAL_ROW_DIRECTIVE.sub("", text), ROW_DIRECTIVE_PATTERN.sub("", text))


class CatalogTests(unittest.TestCase):
    def test_base_kinds(self) -> None:
        self.assertEqual(base_kind("avg"), "SUM")
        self.assertEqual(base_kind("COUNT"), "SUM")
        self.assertEqual(base_kind("GROUP_REPEAT"), "GROUP")
        self.assertEqual(base_kind("KEEP_BOTTOM"), "GROUP_BOTTOM")
        self.assertEqual(base_kind("GROUP_END_N3"), "GROUP_END")
        self.assertEqual(base_kind("GROUP_END_NO_BREAK"), "GROUP_END")
        self.assertEqual(base_kind("FIELD"), "FIELD")
        self.assertEqual(spec_for("GROUP_END_N7"), SPECS["GROUP_END_N"])

    def test_zones_and_names(self) -> None:
        self.assertEqual(zones_for("COLUMN"), {"data-body", "data-group"})
        self.assertEqual(zones_for("AVG"), {"data-header", "data-group", "data-footer"})
        self.assertEqual(zones_for("GROUP_END_N2"), {"data-footer", "body"})
        self.assertEqual(zones_for("PAGES"), {"page"})
        self.assertIsNone(zones_for("FIELD"))
        self.assertTrue(needs_name("TABLE_HEADER"))
        self.assertTrue(needs_name("KEEP_BOTTOM"))
        self.assertFalse(needs_name("KEEP"))
        self.assertFalse(needs_name("GENERATED_AT"))

    def test_every_example_is_recognized(self) -> None:
        directives = {
            "SHOW_IF": markers.SHOW_IF_PATTERN, "HIDE_EMPTY": markers.HIDE_EMPTY_PATTERN,
            "SHOW_EMPTY": markers.SHOW_EMPTY_PATTERN, "ROW_IF": markers.ROW_IF_PATTERN,
            "COLUMNS": markers.SIDE_DIRECTIVE, "COLUMNS_END": markers.SIDE_DIRECTIVE,
            "TABLE": markers.SIDE_DIRECTIVE, "AFTER": markers.SIDE_DIRECTIVE,
        }
        for spec in CATALOG:
            with self.subTest(kind=spec.kind):
                if spec.grammar == "directive":
                    self.assertRegex(spec.example, directives[spec.kind])
                    continue
                # Los alias ({{GROUP_END_BREAK:…}}) se reescriben a su nombre de siempre antes de leer el Word.
                example = markers.ALIAS_PATTERN.sub(lambda m: "{{" + markers.MARKER_ALIASES[m.group(1).upper()],
                                                    spec.example)
                inners = [m.group(1) for m in markers.TOKEN_PATTERN.finditer(example)]
                self.assertTrue(inners)
                self.assertTrue(any(MARKER_PATTERN.match(inner) for inner in inners), spec.example)

    def test_format_marker(self) -> None:
        self.assertEqual(format_marker("SUM", "q.monto", "990.00"), "{{SUM:Q.MONTO|990.00}}")
        self.assertEqual(format_marker("PAGE"), "{{PAGE}}")
        self.assertEqual(format_marker("GROUP_END_N2", "Q.CTA"), "{{GROUP_END_N2:Q.CTA}}")
        self.assertEqual(format_marker("LABEL", "Q.OBS", "Observación:"), "{{LABEL:Q.OBS|Observación:}}")
        for args in (("PAGE", "X"), ("FIELD",), ("GROUP", "Q.A", "9"), ("LABEL", "Q.A"), ("SHOW_IF", "Q.A"),
                     ("NOPE", "X"), ("FIELD", "1X"), ("SUM", "Q.A", "a|b"), ("GROUP_END_N", "Q.A")):
            with self.subTest(args=args), self.assertRaises(ValueError):
                format_marker(*args)

    def test_catalog_for_interface(self) -> None:
        layout = {item["kind"] for item in catalog("layout")}
        simple = {item["kind"] for item in catalog("simple")}
        self.assertEqual(simple, {"REPORT_TITLE", "APP_USER", "GENERATED_AT", "FIELD", "COLUMN"})
        self.assertLessEqual({"COLUMN", "SUM", "GROUP", "KEEP", "SHOW_IF", "COLUMNS"}, layout)
        keep = next(item for item in catalog() if item["kind"] == "KEEP")
        self.assertEqual(keep["pair"], "KEEP_END")
        self.assertFalse(keep["printed"])

    def test_value_pattern_reads_compiled_text(self) -> None:
        found = [(m.group(1), m.group(2), m.group(3)) for m in VALUE_PATTERN.finditer(
            "Total {{SUM:Q.MONTO|990.00}} de {{FIELD:CLIENTE}} y {{PAGE}}")]
        self.assertEqual(found, [("SUM", "Q.MONTO", "990.00"), ("FIELD", "CLIENTE", None)])


if __name__ == "__main__":
    unittest.main()
