"""Revisión del SQL que escribe el usuario, como en un IDE: sintaxis y coherencia con el reporte.

Es una ayuda aparte del compilador: no cambia layout.json ni validation.json y nunca impide
compilar (la palabra final la tiene Oracle al instalar el package). Dos niveles:

* Sintaxis: la gramática de Oracle de sqlfluff, sin conexión a ninguna base. Si sqlfluff no está
  instalado, solo quedan las reglas propias (por ejemplo, la coma de más antes de FROM).
* Coherencia con el reporte: columnas que el Word usa y el SELECT no devuelve, columnas
  desplazadas respecto de lo que espera el modelo de Reports y (en proyectos no migrados) un
  ORDER BY que no junta las filas de los grupos del Word.

No se revisa si las tablas o columnas existen en la base: eso requeriría conectarse a ella.
"""

from __future__ import annotations

import difflib
import json
import logging
import re
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .diagnostics import Diagnostics
from .sql_reader import _mask_literals_and_comments


ERROR = "error"
WARNING = "aviso"

# Palabras con las que se compara una palabra mal escrita (¿Quiso decir…?).
KEYWORDS = (
    "SELECT", "FROM", "WHERE", "GROUP", "ORDER", "BY", "HAVING", "UNION", "ALL", "MINUS", "INTERSECT",
    "DISTINCT", "AND", "OR", "NOT", "NULL", "IS", "IN", "EXISTS", "BETWEEN", "LIKE", "CASE", "WHEN",
    "THEN", "ELSE", "END", "AS", "ON", "JOIN", "LEFT", "RIGHT", "INNER", "OUTER", "FULL", "CROSS",
    "WITH", "CONNECT", "START", "PRIOR", "ASC", "DESC", "NULLS", "FIRST", "LAST", "OVER", "PARTITION",
    "NVL", "DECODE", "TO_CHAR", "TO_DATE", "TO_NUMBER", "SUBSTR", "TRUNC", "ROUND", "SUM", "COUNT",
    "MAX", "MIN", "AVG", "BEGIN", "DECLARE", "RETURN", "FUNCTION", "IF", "ELSIF", "LOOP", "INTO",
    "EXCEPTION", "VARCHAR2", "NUMBER", "DATE",
)
_CLAUSES = r"FROM|WHERE|GROUP|ORDER|HAVING|UNION|MINUS|INTERSECT|CONNECT|START"
# Palabras que dan forma a la sentencia: dentro de un tramo no válido se busca una de estas mal escrita.
_STRUCTURE = ("SELECT", "FROM", "WHERE", "GROUP", "ORDER", "HAVING", "UNION", "BEGIN", "END", "RETURN", "INTO",
              "THEN", "ELSE", "ELSIF", "LOOP", "DECLARE", "EXCEPTION", "WHEN", "CASE")


def _suspect(word: str, candidates: tuple[str, ...] = KEYWORDS, cutoff: float = 0.75) -> str | None:
    """La palabra de SQL que ``word`` parece mal escrita (letras cambiadas o una de más o de menos)."""

    upper = word.upper()
    if upper in KEYWORDS or len(upper) < 3:
        return None
    for keyword in candidates:
        if len(keyword) == len(upper) and sorted(keyword) == sorted(upper):
            return keyword                       # inot -> INTO, frmo -> FROM, edn -> END
    close = difflib.get_close_matches(upper, candidates, n=1, cutoff=cutoff)
    return close[0] if close else None
_MAX_ISSUES = 20


@dataclass(frozen=True, slots=True)
class SqlIssue:
    line: int                      # desde 1
    column: int                    # desde 1
    length: int
    severity: str                  # ERROR o WARNING
    code: str
    message: str
    suggestion: str | None = None

    def to_dict(self) -> dict[str, Any]:
        values = {"line": self.line, "column": self.column, "length": self.length, "severity": self.severity,
                  "code": self.code, "message": self.message, "suggestion": self.suggestion}
        return {key: value for key, value in values.items() if value is not None}


# ---------------------------------------------------------------- sqlfluff
_LOCK = threading.Lock()
_LINTER: Any = None
_MISSING = False


def _linter() -> Any:
    """El analizador de sqlfluff (Oracle), creado una vez. None si sqlfluff no está instalado."""

    global _LINTER, _MISSING
    with _LOCK:
        if _LINTER is None and not _MISSING:
            try:
                from sqlfluff.core import FluffConfig, Linter
            except ImportError:
                _MISSING = True
                return None
            logging.getLogger("sqlfluff").setLevel(logging.ERROR)
            config = FluffConfig(overrides={"dialect": "oracle", "templater": "raw"}, ignore_local_config=True)
            _LINTER = Linter(config=config)
        return _LINTER


def available() -> bool:
    """¿Se puede revisar la sintaxis? (sqlfluff instalado)."""

    return _linter() is not None


def _parse(text: str) -> Any:
    linter = _linter()
    if linter is None:
        return None
    with _LOCK:                                   # el analizador no es seguro entre hilos
        return linter.parse_string(text)


def _prepare(text: str) -> str:
    """Mismo texto, mismas posiciones: saltos de línea \\n y binds con tildes o ñ (:año) en ASCII."""

    text = text.lstrip("﻿").replace("\r\n", "\n").replace("\r", "\n")
    return re.sub(r"(?<![:\w]):([^\W\d][\w$#]*)",
                  lambda match: ":" + "".join(char if char.isascii() else "x" for char in match.group(1)), text)


# ---------------------------------------------------------------- sintaxis
def check_syntax(text: str, parsed: Any = None) -> list[SqlIssue]:
    """Errores de sintaxis con su línea y columna (consulta SELECT o código PL/SQL de una fórmula)."""

    prepared = _prepare(text)
    lines = _lines(text)                        # el texto original: :año se muestra como se escribió
    issues: list[SqlIssue] = []
    parsed = parsed if parsed is not None else _parse(prepared)
    if parsed is not None:
        for violation in parsed.violations:
            issue = _translate(violation, lines)
            if issue is not None:
                issues.append(issue)
    quote = next((issue for issue in issues if issue.code == "SQL-REV-004"), None)
    if quote is not None:
        issues = [quote]                        # una comilla sin cerrar desordena todo lo demás
    seen = {issue.line for issue in issues}
    issues += [issue for issue in _own_rules(prepared) if issue.line not in seen]
    issues.sort(key=lambda issue: (issue.line, issue.column))
    return issues[:_MAX_ISSUES]


def _lines(text: str) -> list[str]:
    return text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n").split("\n")


def _own_rules(text: str) -> list[SqlIssue]:
    masked = _mask_literals_and_comments(text, Diagnostics(strict=False))
    issues = []
    for match in re.finditer(rf",(\s*)({_CLAUSES})(?![\w$#])", masked, flags=re.IGNORECASE):
        line, column = _line_column(text, match.start())
        issues.append(SqlIssue(line, column, 1, ERROR, "SQL-REV-002",
                               f"Coma de más antes de {match.group(2).upper()}.",
                               "Quite la coma después de la última columna."))
    return issues


def _translate(violation: Any, lines: list[str]) -> SqlIssue | None:
    line = getattr(violation, "line_no", None) or 1
    column = getattr(violation, "line_pos", None) or 1
    description = violation.desc() if hasattr(violation, "desc") else str(violation)
    segment = getattr(violation, "segment", None)
    raw = getattr(segment, "raw", None) or ""
    text_line = lines[line - 1] if 0 < line <= len(lines) else ""
    if "closing bracket" in description.lower():
        return SqlIssue(line, column, 1, ERROR, "SQL-REV-003", "Este paréntesis no se cierra.",
                        "Revise que cada «(» tenga su «)».")
    lex = re.search(r"Unable to lex characters: ['\"](.*)", description, re.DOTALL)
    if lex is not None:
        shown = lex.group(1)[:1]
        if shown in "'\"":
            return SqlIssue(line, column, 1, ERROR, "SQL-REV-004",
                            "Comilla sin cerrar: el texto sigue hasta el final del archivo.",
                            "Cierre el texto con otra comilla simple.")
        return SqlIssue(line, column, 1, ERROR, "SQL-REV-004", f"Carácter no válido en SQL: «{shown}».")
    if "unparsable section" not in description.lower():
        return SqlIssue(line, column, 1, ERROR, "SQL-REV-001", f"Error de sintaxis: {description}")

    if raw:                                    # el texto original en el mismo lugar (sin el :axo de _prepare)
        raw = _slice(lines, line, column, len(raw)) or raw
    else:
        quoted = re.search(r"unparsable section: (['\"])(.*)", description, re.DOTALL | re.IGNORECASE)
        raw = quoted.group(2) if quoted else text_line[column - 1:]
    shown = " ".join(raw.split())
    shown = shown if len(shown) <= 40 else shown[:40] + "…"
    first = re.match(r"[\w$#]+|\S", raw.lstrip())
    length = len(first.group()) if first else 1
    if raw.lstrip().startswith("@"):
        before = re.search(r"([A-Za-z_][\w$#]*(?:\.[A-Za-z_][\w$#]*)*)\s*$", text_line[:column - 1])
        link = re.match(r"@\s*[\w$#.]+", raw.lstrip())
        if before is not None and link is not None:
            return SqlIssue(line, before.start(1) + 1, column - 1 - before.start(1) + len(link.group()), ERROR,
                            "SQL-REV-005", f"DB link pegado a una columna: «{before.group(1)}{link.group()}».",
                            "El @DBLINK va después de la tabla en el FROM (ESQUEMA.TABLA@DBLINK alias), "
                            "no después de una columna. Quítelo de aquí.")
    if raw.lstrip().startswith(")"):
        return SqlIssue(line, column, 1, ERROR, "SQL-REV-003", "Paréntesis de más: cierra algo que no se abrió.",
                        "Quite este «)» o agregue el «(» que falta.")
    message = f"SQL no válido desde aquí: «{shown}»."
    words = list(re.finditer(r"[A-Za-z_][\w$#]*", raw))[:2]
    suggestion = None
    for index, word in enumerate(words):
        upper = word.group().upper()
        if index == 1 and upper == words[0].group().upper() and upper in KEYWORDS:
            suggestion = f"«{upper}» está repetido."
            break
        if index == 0 and upper in {"GROUP", "ORDER"} and (
                len(words) < 2 or not difflib.get_close_matches(words[1].group().upper(), ["BY"], cutoff=0.6)):
            suggestion = f"Falta BY: {upper} BY …"
            break
        if upper in KEYWORDS:
            continue
        close = _suspect(upper)
        if close:
            suggestion = f"¿Quiso decir {close}?"
            if index:                              # subrayar la palabra mal escrita, no la anterior
                before = raw[:word.start()]
                if "\n" not in before:
                    column += len(before) - (len(raw) - len(raw.lstrip()))
                length = len(word.group())
            break
    if suggestion is None:
        # «select a, b frmo t»: la palabra mal escrita se leyó como alias y el error cae en la siguiente.
        before = re.search(r"([A-Za-z_][\w$#]*)\s*$", text_line[:column - 1])
        close = _suspect(before.group(1)) if before is not None else None
        if close:
            return SqlIssue(line, before.start(1) + 1, len(before.group(1)), ERROR, "SQL-REV-001",
                            f"SQL no válido: «{before.group(1)}» no es una palabra de SQL.", f"¿Quiso decir {close}?")
        # Tramo largo (PL/SQL): el analizador marca el comienzo del bloque; se busca adentro la palabra mal escrita.
        for word in list(re.finditer(r"[A-Za-z_][\w$#]*", raw))[2:200]:
            close = _suspect(word.group(), _STRUCTURE, cutoff=0.8)
            if close and (len(word.group()) >= 4 or sorted(close) == sorted(word.group().upper())):
                inner_line = line + raw.count("\n", 0, word.start())
                start = raw.rfind("\n", 0, word.start())
                inner_column = (column + word.start()) if start < 0 else word.start() - start
                return SqlIssue(inner_line, inner_column, len(word.group()), ERROR, "SQL-REV-001",
                                f"SQL no válido: «{word.group()}» no es una palabra de SQL.", f"¿Quiso decir {close}?")
    if suggestion is None and words and words[0].start() == len(raw) - len(raw.lstrip()):
        previous = text_line[:column - 1].rstrip()
        if previous and (previous[-1].isalnum() or previous[-1] in "_$#)'\""):
            suggestion = f"¿Falta una coma o un operador antes de «{words[0].group()}»?"
    return SqlIssue(line, column, max(length, 1), ERROR, "SQL-REV-001", message, suggestion)


def _slice(lines: list[str], line: int, column: int, length: int) -> str:
    text = "\n".join(lines[line - 1:]) if 0 < line <= len(lines) else ""
    return text[column - 1:column - 1 + length]


def _line_column(text: str, offset: int) -> tuple[int, int]:
    line = text.count("\n", 0, offset) + 1
    return line, offset - (text.rfind("\n", 0, offset) + 1) + 1


# ---------------------------------------------------------------- estructura del SELECT
@dataclass(frozen=True, slots=True)
class SelectItem:
    name: str | None               # nombre de la columna que devuelve (None: expresión sin alias)
    line: int
    column: int
    length: int
    star: bool = False


@dataclass(frozen=True, slots=True)
class OrderItem:
    position: int | None           # posición en el SELECT (desde 1), si se sabe
    text: str


@dataclass(slots=True)
class SelectInfo:
    items: list[SelectItem]
    order: list[OrderItem] | None  # None: sin ORDER BY de nivel superior
    order_line: int
    last_line: int
    first_line: int = 1

    @property
    def names(self) -> list[str | None]:
        return [item.name for item in self.items]

    @property
    def star(self) -> bool:
        return any(item.star for item in self.items)

    def position(self, name: str) -> int | None:
        names = self.names
        return names.index(name) + 1 if names.count(name) == 1 else None


def analyze_select(text: str, parsed: Any = None) -> SelectInfo | None:
    """Columnas que devuelve la consulta y su ORDER BY. None si no se puede analizar."""

    prepared = _prepare(text)
    parsed = parsed if parsed is not None else _parse(prepared)
    if parsed is None or parsed.violations or parsed.tree is None:
        return None
    statement = next(parsed.tree.recursive_crawl("statement"), None)
    if statement is None:
        return None
    main = _main_query(statement)
    if main is None:
        return None
    first = main if main.type == "select_statement" else _child(main, "select_statement")
    clause = _child(first, "select_clause") if first is not None else None
    if clause is None:
        return None
    items = [_select_item(element) for element in clause.segments if element.type == "select_clause_element"]
    order_clause = _child(main, "orderby_clause")
    order = None
    order_line = prepared.count("\n") + 1
    if order_clause is not None:
        order_line = order_clause.pos_marker.line_no
        order = [_order_item(segment, items) for segment in _order_terms(order_clause)]
    return SelectInfo(items=items, order=order, order_line=order_line, last_line=prepared.count("\n") + 1,
                      first_line=clause.pos_marker.line_no)


def _child(segment: Any, *types: str) -> Any:
    return next((child for child in segment.segments if child.type in types), None)


def _main_query(statement: Any) -> Any:
    segment = statement
    for _depth in range(4):
        found = _child(segment, "select_statement", "set_expression")
        if found is not None:
            return found
        wrapper = _child(segment, "with_compound_statement", "bracketed")
        if wrapper is None:
            return None
        segment = wrapper
    return None


def _identifier(segment: Any) -> str | None:
    raw = segment.raw.strip()
    if raw.startswith('"') and raw.endswith('"') and len(raw) > 1:
        return raw[1:-1]                       # "Tipo": Oracle respeta mayúsculas y minúsculas
    return raw.upper()


def _select_item(element: Any) -> SelectItem:
    marker = element.pos_marker
    base = SelectItem(None, marker.line_no, marker.line_pos, len(element.raw.split("\n")[0]))
    alias = _child(element, "alias_expression")
    if alias is not None:
        names = [seg for seg in alias.recursive_crawl("naked_identifier", "quoted_identifier", "identifier")]
        if names:
            return SelectItem(_identifier(names[-1]), *_where(base))
    meaningful = _meaningful(element)
    if len(meaningful) == 1 and meaningful[0].type == "wildcard_expression":
        return SelectItem("*", *_where(base), star=True)
    if len(meaningful) == 1 and meaningful[0].type == "column_reference":
        parts = [seg for seg in meaningful[0].segments if seg.type in ("naked_identifier", "quoted_identifier",
                                                                       "identifier")]
        if parts:
            return SelectItem(_identifier(parts[-1]), *_where(base))
    return base


def _where(item: SelectItem) -> tuple[int, int, int]:
    return item.line, item.column, item.length


def _meaningful(segment: Any) -> list[Any]:
    return [seg for seg in segment.segments
            if not (seg.is_whitespace or seg.is_comment or seg.is_meta) and seg.raw.strip()]


def _order_terms(clause: Any) -> list[Any]:
    return [segment for segment in _meaningful(clause) if segment.type not in {"keyword", "comma"} and segment.raw != ","]


def _order_item(segment: Any, items: list[SelectItem]) -> OrderItem:
    while segment.type == "expression":
        meaningful = _meaningful(segment)
        if len(meaningful) != 1:
            break
        segment = meaningful[0]
    raw = " ".join(segment.raw.split())
    if segment.type in {"literal", "numeric_literal"} and raw.isdigit():
        position = int(raw)
        return OrderItem(position if 0 < position <= len(items) else None, raw)
    if segment.type == "column_reference":
        parts = [seg for seg in segment.segments if seg.type in ("naked_identifier", "quoted_identifier",
                                                                "identifier")]
        if parts:
            name = _identifier(parts[-1])
            names = [item.name for item in items]
            if names.count(name) == 1:
                return OrderItem(names.index(name) + 1, raw)
    return OrderItem(None, raw)


# ---------------------------------------------------------------- coherencia con el reporte
@dataclass(slots=True)
class QueryExpectation:
    """Lo que el reporte espera de una consulta (sale del layout compilado y del modelo de Reports)."""

    query: str
    file: str                                  # relativo a generado/ (q_x.sql)
    columns: list[str] | None = None           # proyecto migrado: columnas de Reports, por posición
    used: list[str] = field(default_factory=list)       # columnas que usa el Word
    groups: list[str] = field(default_factory=list)     # columnas por las que agrupa el Word


def expectations(definition: dict[str, Any] | None) -> dict[str, QueryExpectation]:
    """Por archivo de consulta: columnas que usa el Word, grupos y (si es migrado) columnas de Reports."""

    if not definition:
        return {}
    layout = definition.get("layout") or {}
    dump = json.dumps(layout, ensure_ascii=False)
    groups: dict[str, list[str]] = {}

    def walk(value: Any, query: str | None) -> None:
        if isinstance(value, dict):
            query = value.get("q") if value.get("k") == "D" and isinstance(value.get("q"), str) else query
            keys = value.get("g")
            if query and isinstance(keys, list):
                for key in keys:
                    if isinstance(key, str) and key.upper() not in groups.setdefault(query.upper(), []):
                        groups[query.upper()].append(key.upper())
            for child in value.values():
                walk(child, query)
        elif isinstance(value, list):
            for child in value:
                walk(child, query)

    walk(layout, None)
    # Fórmulas, totales y cálculos del proyecto: los calcula el motor, no salen del SELECT.
    model = ((definition.get("reports") or {}).get("model") or {})
    computed = {str(name).upper() for key in ("formulas", "placeholders", "summaries")
                for name in (model.get(key) or {})}
    found: dict[str, QueryExpectation] = {}
    for name, query in (definition.get("queries") or {}).items():
        upper = str(name).upper()
        used = []
        for match in re.finditer(rf"(?<![A-Z0-9_$#.]){re.escape(upper)}\.([A-Z][A-Z0-9_$#]*)", dump):
            if match.group(1) not in used:
                used.append(match.group(1))
        columns = [str(column or "").upper() for column in query.get("columns") or []] or None
        if columns is not None:
            used = [column for column in used if column in columns]   # fórmulas y resúmenes no salen del SQL
        used = [column for column in used if column not in computed]
        found[str(query.get("file"))] = QueryExpectation(upper, str(query.get("file")), columns, used,
                                                          groups.get(upper, []))
    return found


def check_against_report(info: SelectInfo, expected: QueryExpectation) -> list[SqlIssue]:
    if info.star:
        return []                                # SELECT *: no se sabe qué columnas devuelve
    issues: list[SqlIssue] = []
    names = info.names
    first = info.items[0] if info.items else SelectItem(None, info.first_line, 1, 6)
    if expected.columns is not None:
        issues += _migrated_columns(info, expected)
    else:
        for column in expected.used:
            if column in names:
                continue
            close = difflib.get_close_matches(column, [name for name in names if name], n=1, cutoff=0.7)
            issues.append(SqlIssue(
                first.line, first.column, first.length, ERROR, "SQL-REV-010",
                f"El Word usa {expected.query}.{column}, pero la consulta no devuelve una columna {column}.",
                f"¿Es {close[0]}? Use el mismo nombre (o un alias: … AS {column})." if close
                else f"Agregue la columna al SELECT (con alias AS {column} si es una expresión), o créela "
                     "como columna calculada (pestaña SQL › + Cálculo)."))
    issues += _order_issues(info, expected)
    return issues


def _migrated_columns(info: SelectInfo, expected: QueryExpectation) -> list[SqlIssue]:
    columns = expected.columns or []
    names = info.names
    issues: list[SqlIssue] = []
    if len(names) < len(columns):
        missing = columns[len(names):]
        used = [column for column in missing if column in expected.used]
        last = info.items[-1] if info.items else SelectItem(None, info.first_line, 1, 6)
        listed = ", ".join(missing[:6]) + ("…" if len(missing) > 6 else "")
        issues.append(SqlIssue(
            last.line, last.column, last.length, ERROR, "SQL-REV-011",
            f"La consulta devuelve {len(names)} columnas y el reporte espera {len(columns)}: faltan {listed}"
            + (f" (el Word usa {', '.join(used[:4])})." if used else "."),
            "El reporte toma las columnas por su posición: agregue las que faltan en el mismo orden."))
    shifted = 0
    for index, name in enumerate(names[:len(columns)]):
        if not name or name == columns[index] or names.count(name) != 1 or columns.count(name) != 1:
            continue
        if columns[index] in names:
            target = columns.index(name)
            item = info.items[index]
            shifted += 1
            if shifted <= 3:
                issues.append(SqlIssue(
                    item.line, item.column, item.length, WARNING, "SQL-REV-012",
                    f"{name} está en la posición {index + 1}, pero el reporte la espera en la {target + 1} "
                    f"(en la {index + 1} espera {columns[index]}).",
                    "El reporte toma las columnas por su posición: los campos del Word mostrarían otra "
                    "columna. Vuelva al orden original o agregue las columnas nuevas al final."))
    return issues


def _order_issues(info: SelectInfo, expected: QueryExpectation) -> list[SqlIssue]:
    """Solo en proyectos no migrados: en los de Reports el compilador ya ordena por sus rupturas y los
    grupos de un Data Link los filtra el motor por la columna del padre (no necesitan venir juntos)."""

    if expected.columns is not None:
        return []

    needed = {}
    for name in expected.groups:
        place = info.position(name)
        if place is None:
            return []                            # un grupo que no se ubica: no se puede opinar
        needed[place] = name
    if not needed:
        return []
    shown = ", ".join(needed.values())
    if info.order is None:
        return [SqlIssue(info.last_line, 1, 1, WARNING, "SQL-REV-020",
                         f"El Word agrupa por {shown}, pero la consulta no tiene ORDER BY: las filas de un "
                         "mismo grupo podrían salir separadas.", f"Agregue ORDER BY {shown}, …")]
    pending = dict(needed)
    for item in info.order:
        if not pending:
            return []
        if item.position is None:
            return []                            # expresión que no se ubica: no se puede opinar
        if item.position in pending:
            del pending[item.position]
        else:
            return [SqlIssue(info.order_line, 1, 1, WARNING, "SQL-REV-021",
                             f"El ORDER BY ordena por {item.text} antes que por {', '.join(pending.values())}, "
                             "por las que agrupa el Word: las filas de un mismo grupo podrían salir separadas.",
                             f"Ponga primero {', '.join(pending.values())} en el ORDER BY.")]
    if pending:
        return [SqlIssue(info.order_line, 1, 1, WARNING, "SQL-REV-021",
                         f"El ORDER BY no incluye {', '.join(pending.values())}, por las que agrupa el Word.",
                         "Agréguelas al comienzo del ORDER BY.")]
    return []


# ---------------------------------------------------------------- un archivo / un proyecto
def review_text(text: str, relative: str, expected: QueryExpectation | None = None) -> list[SqlIssue]:
    """Revisión de un SQL del proyecto (``relative``: ruta en generado/, como q_x.sql)."""

    from .calculations import CALC_DIR

    if relative.replace("\\", "/").startswith(f"{CALC_DIR}/"):
        return []           # cálculo: una cuenta o un bloque PL/SQL, no un SELECT (lo revisa la validación)
    parsed = _parse(_prepare(text))
    issues = check_syntax(text, parsed)
    if expected is not None and not any(issue.severity == ERROR for issue in issues):
        info = analyze_select(text, parsed)
        if info is not None:
            issues += check_against_report(info, expected)
    issues.sort(key=lambda issue: (issue.line, issue.column))
    return issues[:_MAX_ISSUES]


def review_project(report: Path) -> list[tuple[str, list[SqlIssue]]]:
    """Revisión de todos los SQL editables de un proyecto: (ruta en generado/, observaciones)."""

    return review_project_coherence(report)[0]


def review_project_coherence(report: Path) -> tuple[list[tuple[str, list[SqlIssue]]], bool]:
    """Como ``review_project``, y además si se pudo revisar la coherencia con el Word.

    La coherencia sale de la validación del proyecto: si la plantilla tiene errores no hay
    definición y solo se revisa la sintaxis (el segundo valor es False).
    """

    from .compiler import validate_project
    from .versions import user_sql_files

    report = Path(report)
    definition = validate_project(report, strict=True, check_sql=False).definition
    expected = expectations(definition)
    found = []
    for sql in user_sql_files(report.parent.parent):
        relative = sql.relative_to(report.parent).as_posix()
        try:
            content = sql.read_text(encoding="utf-8-sig")
        except (OSError, UnicodeError):
            continue
        issues = review_text(content, relative, expected.get(relative))
        if issues:
            found.append((relative, issues))
    return found, definition is not None


# ---------------------------------------------------------------- dentro de validate / compile
# Columna inexistente o desplazada: el reporte falla en APEX con seguridad. Bloquean la compilación
# salvo que la persona acepte el SQL tal como está (--aceptar-sql, «Compilar de todos modos»).
BLOCKING = frozenset({"SQL-REV-010", "SQL-REV-011"})
ACCEPT_HINT = ("Si el SQL es correcto (la revisión no ejecuta la consulta y puede equivocarse), compile de todos "
               "modos: en la ventana, «Compilar de todos modos»; en la línea de comandos, --aceptar-sql.")


def report_coherence(project_path: Path, definition: dict[str, Any] | None, diagnostics: Diagnostics,
                     *, accept: bool = False) -> None:
    """Coherencia del SQL con el Word (SQL-REV-010/011/012/020/021) como diagnósticos de la compilación.

    Solo lee el texto de cada consulta: no hay conexión ni base de datos. Sin sqlfluff, o con un SQL
    que no se puede analizar, no se opina (la revisión de sintaxis lo informa aparte).
    ``accept``: los errores pasan a advertencias que dicen que se aceptaron.
    """

    expected = expectations(definition)
    if not expected:
        return
    base = Path(project_path).parent
    for relative, expectation in expected.items():
        try:
            text = (base / relative).read_text(encoding="utf-8-sig")
        except (OSError, UnicodeError):
            continue
        info = analyze_select(text)
        if info is None:
            continue
        for issue in check_against_report(info, expectation):
            location = f"{relative}, línea {issue.line}"
            origin = {"file": relative, "line": issue.line, "column": issue.column}
            if issue.severity == ERROR and issue.code in BLOCKING and not accept:
                suggestion = " ".join(part for part in (issue.suggestion, ACCEPT_HINT) if part)
                diagnostics.error(issue.code, issue.message, location=location, suggestion=suggestion, origin=origin)
            elif issue.severity == ERROR:
                diagnostics.warning(issue.code, issue.message + " Se compiló de todos modos: el error se aceptó.",
                                    location=location, suggestion=issue.suggestion, origin=origin)
            else:
                diagnostics.warning(issue.code, issue.message, location=location, suggestion=issue.suggestion,
                                    origin=origin)
