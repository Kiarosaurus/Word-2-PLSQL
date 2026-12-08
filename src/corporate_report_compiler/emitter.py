"""Utilidades de emisión: JSON canónico, literales Oracle seguros y escritura de archivos."""

from __future__ import annotations

import json
from pathlib import Path


COMPILER_NAME = "apex-word-report-compiler"
_Q_DELIMITERS = (("~", "~"), ("!", "!"), ("^", "^"), ("[", "]"), ("{", "}"), ("(", ")"), ("<", ">"), ("#", "#"), ("/", "/"))


def canonical_json(value: object) -> str:
    return json.dumps(
        value,
        ensure_ascii=False,
        indent=2,
        separators=(",", ": "),
        allow_nan=False,
    ) + "\n"


def compact_json(value: object) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def _utf8_chunks(value: str, maximum_bytes: int = 8_000) -> list[str]:
    if not value:
        return [""]
    chunks: list[str] = []
    current: list[str] = []
    size = 0
    has_newlines = "\n" in value
    for character in value:
        encoded_size = len(character.encode("utf-8"))
        if current and size + encoded_size > maximum_bytes:
            fragment = "".join(current)
            line_end = fragment.rfind("\n") if has_newlines else -1
            if line_end >= 0:
                chunks.append(fragment[:line_end + 1])
                current = list(fragment[line_end + 1:])
                size = len(fragment[line_end + 1:].encode("utf-8"))
            else:
                chunks.append(fragment)
                current = []
                size = 0
        current.append(character)
        size += encoded_size
    if current:
        chunks.append("".join(current))
    return chunks


def oracle_q_literal(value: str) -> str:
    for opening, closing in _Q_DELIMITERS:
        terminator = f"{closing}'"
        if terminator not in value:
            return f"q'{opening}{value}{closing}'"
    return "'" + value.replace("'", "''") + "'"


def _literal_parts(chunk: str) -> list[str]:
    """Literales de un fragmento sin ``&`` crudo.

    APEX aplica sustituciones ``&ITEM.`` al código del proceso antes de
    ejecutarlo. Emitir cada ``&`` como ``chr(38)`` garantiza que ningún valor
    de sesión se incruste en el SQL, títulos o JSON generados.
    """

    pieces = chunk.split("&")
    parts: list[str] = []
    for index, piece in enumerate(pieces):
        if index:
            parts.append("chr(38)")
        if piece or len(pieces) == 1:
            parts.append(oracle_q_literal(piece))
    return parts


def oracle_expression(value: str, *, clob: bool) -> str:
    chunks = _utf8_chunks(value)
    literals = [part for chunk in chunks for part in _literal_parts(chunk)]
    if not clob:
        return " ||\n        ".join(literals)
    return " ||\n        ".join(
        [f"to_clob({literals[0]})", *literals[1:]]
    )


def write_text(path: Path, content: str) -> None:
    path.write_text(content, encoding="utf-8", newline="\n")
