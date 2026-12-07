"""Registro único de códigos de diagnóstico (X-06, D-04)."""

from __future__ import annotations

import ast
from pathlib import Path
import re
import unittest

from corporate_report_compiler.diagnostic_codes import CODES, FAMILIES, default_action, lookup, search
from corporate_report_compiler.diagnostics import Diagnostics

SRC = Path(__file__).resolve().parents[1] / "src" / "corporate_report_compiler"
CODE = re.compile(r"[A-Z]+(?:-[A-Z]+)*-\d{3}")


def emitted_codes() -> dict[str, str]:
    """Cada literal con forma de código en el paquete, con el primer lugar donde aparece."""

    found: dict[str, str] = {}
    for path in sorted(SRC.rglob("*.py")):
        if path.name == "diagnostic_codes.py":
            continue
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Constant) and isinstance(node.value, str) and CODE.fullmatch(node.value):
                found.setdefault(node.value, f"{path.relative_to(SRC)}:{node.lineno}")
    return found


class RegistryTests(unittest.TestCase):
    def test_every_emitted_code_is_registered(self) -> None:
        missing = {code: where for code, where in emitted_codes().items() if code not in CODES}
        self.assertEqual(missing, {}, "Agregue estos códigos a diagnostic_codes.py (título, acción y sección).")

    def test_every_registered_code_is_still_emitted(self) -> None:
        unused = sorted(set(CODES) - set(emitted_codes()))
        self.assertEqual(unused, [], "Estos códigos ya no se emiten: quítelos del registro.")

    def test_every_code_has_a_title_and_a_manual_section(self) -> None:
        for info in CODES.values():
            with self.subTest(code=info.code):
                self.assertTrue(info.title.strip())
                self.assertTrue(info.title.endswith((".", "?")), info.title)
                self.assertTrue(info.section)

    def test_families_cover_every_prefix(self) -> None:
        prefixes = {family.prefix for family in FAMILIES}
        for code in CODES:
            self.assertIn(code.rsplit("-", 1)[0], prefixes)

    def test_lookup_and_search(self) -> None:
        self.assertEqual(lookup("layout-token-007").code, "LAYOUT-TOKEN-007")
        self.assertIsNone(lookup("NADA-001"))
        self.assertIn("LAYOUT-TOKEN-007", [info.code for info in search("formato mixto")])
        self.assertIn("SQL-REV-010", [info.code for info in search("columna que la consulta")])

    def test_family_action_is_the_default(self) -> None:
        self.assertEqual(default_action("PROJECT-071"), CODES["PROJECT-071"].family.action)


class DefaultSuggestionTests(unittest.TestCase):
    def test_a_diagnostic_without_suggestion_gets_the_registry_action(self) -> None:
        diagnostics = Diagnostics()
        diagnostics.error("LAYOUT-TOKEN-007", "Marcador con formato mixto.")
        self.assertEqual(diagnostics.items[0].suggestion, default_action("LAYOUT-TOKEN-007"))

    def test_an_own_suggestion_wins(self) -> None:
        diagnostics = Diagnostics()
        diagnostics.error("LAYOUT-TOKEN-007", "Marcador con formato mixto.", suggestion="Otra cosa.")
        self.assertEqual(diagnostics.items[0].suggestion, "Otra cosa.")

    def test_unknown_codes_are_left_alone(self) -> None:
        diagnostics = Diagnostics()
        diagnostics.warning("X-001", "Prueba.")
        self.assertIsNone(diagnostics.items[0].suggestion)


if __name__ == "__main__":
    unittest.main()
