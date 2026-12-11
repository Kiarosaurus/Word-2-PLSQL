"""Cálculos del proyecto: columnas calculadas, datos del reporte y totales con nombre.

Sirven en cualquier proyecto, venga o no de Oracle Reports. En el Word se usan como una
columna más (``{{COLUMN:CUOTAS.SALDO}}``, ``{{FIELD:REPORTE.TOTAL_EN_LETRAS}}``) y en el
``.report.json`` se declaran así::

    "calculated": {
      "CUOTAS.SALDO":            {"file": "calculos/cuotas.saldo.sql", "type": "NUMBER"},
      "REPORTE.TOTAL_EN_LETRAS": {"file": "calculos/reporte.total_en_letras.sql", "type": "VARCHAR2"}
    },
    "totals": {
      "CUOTAS.TOTAL_PAGADO": {"function": "SUM", "column": "PAGADO"},
      "CUOTAS.ACUMULADO":    {"function": "SUM", "column": "MONTO", "running": true, "restart": ["ANIO"]}
    }

- **Columna calculada** (``CONSULTA.NOMBRE``): se calcula una vez por cada fila de la consulta con
  el código de su archivo. El archivo tiene solo la cuenta (``NVL(:MONTO, 0) - NVL(:PAGADO, 0)``)
  o un bloque ``BEGIN … RETURN …; END;`` con sus variables antes del ``BEGIN``.
- **Dato del reporte** (``REPORTE.NOMBRE``): igual, pero se calcula una sola vez para todo el
  reporte; lee parámetros, constantes, totales y otros datos del reporte, no columnas.
- **Total con nombre** (``CONSULTA.NOMBRE``): suma, cuenta, promedia, o toma el mínimo o el máximo de
  una columna. Acumulado, da el valor fila a fila y puede volver a cero cuando cambian columnas.

Por dentro son lo mismo que las fórmulas (CF_), los marcadores de posición y los totales (CS_) de
Oracle Reports: se agregan al Modelo de Datos y el plan de ``reports_convert`` los convierte con la
misma maquinaria, así el motor RPT_LAYOUT recibe las mismas estructuras que ya calcula.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import hashlib
from pathlib import Path
import re
from typing import Any

from .diagnostics import Diagnostics
from .messages import explain_error
from .reports_model import ReportsColumn, ReportsModel


REPORT_SCOPE = "REPORTE"            # dueño de los datos que se calculan una vez para todo el reporte
CALC_DIR = "calculos"               # generado/calculos/<consulta>.<nombre>.sql
UNIT_PREFIX = "calc_"
TYPES = {"NUMBER": "N", "VARCHAR2": "T", "DATE": "D"}
TYPE_WORDS = {"NUMBER": "número", "VARCHAR2": "texto", "DATE": "fecha"}
# Función del total -> nombre que usa el motor (el mismo de Reports).
FUNCTIONS = {"SUM": "sum", "COUNT": "count", "AVG": "average", "MIN": "minimum", "MAX": "maximum"}
FUNCTION_WORDS = {"SUM": "suma", "COUNT": "cantidad", "AVG": "promedio", "MIN": "mínimo", "MAX": "máximo"}
IDENT = re.compile(r"[A-Z][A-Z0-9_$#]{0,29}")
NAME = re.compile(r"([A-Za-z][A-Za-z0-9_$#]*)\.([A-Za-z][A-Za-z0-9_$#]*)")
_TOKEN = re.compile(r"""(?P<comment>--[^\n]*|/\*.*?\*/)|(?P<string>'(?:[^']|'')*')|(?P<quoted>"[^"]*")"""
                    r"""|(?P<bind>:[A-Za-z][A-Za-z0-9_$#]*)|(?P<ident>[A-Za-z][A-Za-z0-9_$#]*)|(?P<other>.)""",
                    re.S)
_SAMPLE = {
    "NUMBER": "NVL(:MONTO, 0) - NVL(:PAGADO, 0)",
    "VARCHAR2": "INITCAP(:NOMBRE) || ' (' || :CODIGO || ')'",
    "DATE": ":FECHA_VENCE + 30",
}


@dataclass(slots=True)
class Calculation:
    owner: str                       # consulta, o REPORTE
    name: str
    kind: str                        # "formula" o "total"
    type: str = "NUMBER"             # formula: NUMBER, VARCHAR2 o DATE
    file: str | None = None          # formula: relativo a generado/
    path: Path | None = None
    code: str = ""                   # formula: el archivo tal como lo escribió la persona
    body: str = ""                   # formula: la función PL/SQL que se arma con él
    function: str = "SUM"            # total
    column: str = ""                 # total: columna que acumula
    running: bool = False            # total: acumulado fila a fila
    restart: list[str] = field(default_factory=list)   # total acumulado: vuelve a cero al cambiar estas columnas

    @property
    def key(self) -> str:
        return f"{self.owner}.{self.name}"

    @property
    def report_level(self) -> bool:
        return self.owner == REPORT_SCOPE

    @property
    def unit(self) -> str:
        return unit_name(self.owner, self.name)

    def describe(self) -> str:
        if self.kind == "total":
            text = f"{FUNCTION_WORDS[self.function]} de {self.owner}.{self.column}"
            if self.running:
                text += " acumulada fila a fila" if self.function == "SUM" else " acumulado fila a fila"
                if self.restart:
                    text += ", vuelve a cero al cambiar " + ", ".join(self.restart)
            return text
        scope = "una vez para todo el reporte" if self.report_level else f"en cada fila de {self.owner}"
        return f"{TYPE_WORDS[self.type]}, se calcula {scope}"


def unit_name(owner: str, name: str) -> str:
    """Nombre de la función en el package (hasta 30 caracteres, estable entre compilaciones)."""

    plain = f"{UNIT_PREFIX}{owner}_{name}".lower()
    if len(plain) <= 30:
        return plain
    digest = hashlib.sha1(f"{owner}.{name}".encode()).hexdigest()[:6]
    return f"{plain[:23]}_{digest}"


def calc_file(owner: str, name: str) -> str:
    return f"{CALC_DIR}/{owner.lower()}.{name.lower()}.sql"


def tokens(code: str) -> list[tuple[str, str]]:
    return [(match.lastgroup or "other", match.group()) for match in _TOKEN.finditer(code)]


def has_declarations(raw: dict[str, Any]) -> bool:
    return bool(raw.get("calculated") or raw.get("totals"))


# ------------------------------------------------------------------ lectura del .report.json
def read_calculations(raw: dict[str, Any], base: Path, root: Path, diagnostics: Diagnostics) -> list[Calculation]:
    """Los cálculos declarados (con el código de cada archivo). Los errores van a ``diagnostics``."""

    found: list[Calculation] = []
    for section, kind in (("calculated", "formula"), ("totals", "total")):
        value = raw.get(section)
        if value is None:
            continue
        if not isinstance(value, dict):
            diagnostics.error("LAYOUT-CALC-001", f"'{section}' debe ser un objeto: \"CONSULTA.NOMBRE\": {{…}}.")
            continue
        for key, entry in value.items():
            match = NAME.fullmatch(str(key).strip())
            if match is None or not IDENT.fullmatch(match.group(1).upper()) or not IDENT.fullmatch(match.group(2).upper()):
                diagnostics.error("LAYOUT-CALC-002", f"{section}: «{key}» no es CONSULTA.NOMBRE (letras, números y _, "
                                  "hasta 30, empezando con letra).")
                continue
            owner, name = match.group(1).upper(), match.group(2).upper()
            if not isinstance(entry, dict):
                diagnostics.error("LAYOUT-CALC-001", f"{section}.{key} debe ser un objeto.")
                continue
            calc = Calculation(owner, name, kind)
            if kind == "formula":
                calc.type = str(entry.get("type") or "NUMBER").strip().upper()
                if calc.type not in TYPES:
                    diagnostics.error("LAYOUT-CALC-003", f"{key}: el tipo debe ser NUMBER (número), VARCHAR2 (texto) "
                                      f"o DATE (fecha), no {entry.get('type')!r}.")
                    continue
                calc.file = str(entry.get("file") or calc_file(owner, name))
                calc.path = (base / calc.file).resolve()
                try:
                    calc.path.relative_to(root.resolve())
                except ValueError:
                    diagnostics.error("PROJECT-005", f"El archivo de {key} debe estar dentro de la carpeta del proyecto.",
                                      location=calc.file)
                    continue
                try:
                    calc.code = calc.path.read_text(encoding="utf-8-sig")
                except (OSError, UnicodeError) as exc:
                    diagnostics.error("LAYOUT-CALC-004", f"No se pudo leer el código de {key}. "
                                      f"{explain_error(exc, calc.path)}", location=calc.file,
                                      suggestion="Créelo de nuevo desde la ventana (pestaña SQL › + Cálculo) o "
                                                 "quite la entrada de \"calculated\" en el .report.json.")
                    continue
            else:
                if owner == REPORT_SCOPE:
                    diagnostics.error("LAYOUT-CALC-005", f"{key}: un total recorre las filas de una consulta; "
                                      f"use CONSULTA.{name}.",
                                      suggestion="Un total de todo el reporte es un total de la consulta, sin volver a cero.")
                    continue
                calc.function = str(entry.get("function") or "SUM").strip().upper()
                if calc.function not in FUNCTIONS:
                    diagnostics.error("LAYOUT-CALC-006", f"{key}: la función debe ser SUM (suma), COUNT (cantidad), "
                                      f"AVG (promedio), MIN (mínimo) o MAX (máximo), no {entry.get('function')!r}.")
                    continue
                calc.column = str(entry.get("column") or "").strip().upper()
                calc.running = entry.get("running") is True
                restart = entry.get("restart") or []
                if isinstance(restart, str):
                    restart = [restart]
                if not isinstance(restart, list) or any(not isinstance(item, str) for item in restart):
                    diagnostics.error("LAYOUT-CALC-001", f"{key}: 'restart' debe ser una lista de columnas.")
                    continue
                calc.restart = [item.strip().upper() for item in restart if item.strip()]
                if calc.restart and not calc.running:
                    diagnostics.error("LAYOUT-CALC-007", f"{key}: solo un total acumulado vuelve a cero al cambiar "
                                      "columnas.",
                                      suggestion="Agregue \"running\": true, o quite 'restart' (un total normal ya "
                                                 "toma el grupo de la fila donde está en el Word).")
                    continue
            found.append(calc)
    return found


# ------------------------------------------------------------------ código de las columnas calculadas
def function_code(calc: Calculation) -> tuple[str | None, str | None]:
    """(código PL/SQL de la función, problema). El archivo trae solo la cuenta o un bloque BEGIN … END."""

    items = tokens(calc.code)
    words = [(index, text.lower()) for index, (kind, text) in enumerate(items) if kind == "ident"]
    meaningful = [text for kind, text in items if kind not in {"comment"} and text.strip()]
    if not meaningful:
        return None, "está vacío: escriba la cuenta, por ejemplo " + _SAMPLE[calc.type]
    if any(word == "srw" for _index, word in words):
        return None, "usa SRW, que es de Oracle Reports y no existe en APEX"
    header = f"FUNCTION {calc.unit} RETURN {calc.type} IS"
    first = words[0][1] if words else ""
    body_items = items
    if first in {"function", "procedure"}:
        if first == "procedure":
            return None, "es un PROCEDURE: un cálculo devuelve un valor (FUNCTION o solo la cuenta)"
        # Función completa pegada (por ejemplo, desde Reports): se usa su cuerpo, desde el IS/AS.
        depth, cut = 0, None
        for index, (kind, text) in enumerate(items):
            if text == "(":
                depth += 1
            elif text == ")":
                depth -= 1
            elif kind == "ident" and depth == 0 and text.lower() in {"is", "as"}:
                cut = index
                break
        if cut is None:
            return None, "empieza con FUNCTION pero no tiene «IS»"
        body_items = items[cut + 1:]
    elif first == "declare":
        body_items = items[words[0][0] + 1:]
    body = "".join(text for _kind, text in body_items).strip()
    if any(word == "begin" for _index, word in words):
        return f"{header}\n{body}\n", None
    # Solo la cuenta: sin los comentarios del archivo (explican qué escribir).
    expression = "".join(text for kind, text in body_items if kind != "comment").strip()
    expression = expression.rstrip(";").strip()
    if expression.lower().startswith("return "):
        expression = expression[7:].strip()
    return f"{header}\nBEGIN\n    RETURN {expression};\nEND;\n", None


def reads(calc: Calculation) -> list[str]:
    """Los :NOMBRE que lee el código (sin repetir, en orden)."""

    return list(dict.fromkeys(text[1:].upper() for kind, text in tokens(calc.code) if kind == "bind"))


def starter(owner: str, name: str, type_: str, columns: list[str] | None = None) -> str:
    """Contenido inicial del archivo: explica qué escribir y trae un ejemplo."""

    columns = columns or []
    word = TYPE_WORDS[type_]
    if owner == REPORT_SCOPE:
        where = ("Se calcula una sola vez para todo el reporte. Puede leer parámetros (:P_…), constantes,\n"
                 "-- totales con nombre y otros datos del reporte (REPORTE.…), escritos con dos puntos.")
        example = {"NUMBER": "ROUND(:TOTAL_PAGADO * 100 / NULLIF(:TOTAL_DEUDA, 0), 2)",
                   "VARCHAR2": "'Periodo ' || :P_ANIO",
                   "DATE": "LAST_DAY(SYSDATE)"}[type_]
    else:
        listed = ", ".join(columns[:8]) + ("…" if len(columns) > 8 else "")
        where = (f"Se calcula en cada fila de {owner}. Lea sus columnas con dos puntos (:MONTO)"
                 + (f";\n-- {owner} tiene: {listed}." if listed else ".")
                 + "\n-- También puede leer parámetros (:P_…), constantes, totales con nombre y otras columnas"
                   "\n-- calculadas de la misma consulta.")
        example = _SAMPLE[type_]
    return "\n".join([
        f"-- {owner}.{name}: {word}.",
        f"-- {where}",
        "--",
        "-- Escriba solo la cuenta, sin SELECT ni punto y coma; por ejemplo:",
        f"--     {example}",
        "-- Si necesita varios pasos, escriba un bloque PL/SQL que termine con RETURN:",
        "--     l_dias NUMBER;",
        "--   BEGIN",
        "--     l_dias := SYSDATE - :FECHA_VENCE;",
        "--     RETURN CASE WHEN l_dias > 0 THEN l_dias END;",
        "--   END;",
        "",
        "NULL",
        "",
    ])


# ------------------------------------------------------------------ columnas del SELECT
_TEXT_FUNCTIONS = {"to_char", "upper", "lower", "initcap", "substr", "trim", "ltrim", "rtrim", "lpad", "rpad",
                   "replace", "concat", "translate", "listagg", "regexp_substr", "regexp_replace", "chr"}
_DATE_FUNCTIONS = {"to_date", "sysdate", "add_months", "last_day", "current_date", "next_day", "to_timestamp",
                   "systimestamp", "trunc_date"}
_NUMBER_FUNCTIONS = {"to_number", "sum", "count", "avg", "round", "abs", "mod", "length", "instr", "ceil",
                     "floor", "power", "sign", "months_between", "row_number", "rank", "dense_rank", "extract"}


def select_columns(sql: str) -> list[tuple[str, str]]:
    """(nombre, tipo N/T/D) de cada columna del SELECT principal; tipo T si no es evidente.

    Solo se usa para el tipo con que un cálculo lee la columna (rpt_layout.num, txt o dat): ante la
    duda, texto, que Oracle convierte solo si la cuenta es numérica.
    """

    return [(name, kind) for name, kind in _select_items(sql) if name is not None]


def select_names(sql: str) -> list[str | None]:
    """Nombre de cada columna del SELECT principal en su posición; None si no tiene un nombre claro.

    Lista vacía si no se reconoce el SELECT.
    """

    return [name for name, _kind in _select_items(sql)]


def _select_items(sql: str) -> list[tuple[str | None, str]]:
    items = tokens(sql)
    depth, start, end = 0, None, None
    for index, (kind, text) in enumerate(items):
        if text == "(":
            depth += 1
        elif text == ")":
            depth -= 1
        elif kind == "ident" and depth == 0:
            word = text.lower()
            if word == "select" and start is None:
                start = index + 1
            elif word == "from" and start is not None:
                end = index
                break
    if start is None or end is None:
        return []
    parts: list[list[tuple[str, str]]] = [[]]
    depth = 0
    for kind, text in items[start:end]:
        if text == "(":
            depth += 1
        elif text == ")":
            depth -= 1
        if text == "," and depth == 0:
            parts.append([])
        elif kind != "comment":
            parts[-1].append((kind, text))
    found: list[tuple[str | None, str]] = []
    for part in parts:
        significant = [(kind, text) for kind, text in part if text.strip()]
        if significant and significant[0][1].lower() in {"distinct", "unique", "all"}:
            significant = significant[1:]
        if not significant:
            continue
        last_kind, last = significant[-1]
        if last_kind == "quoted":
            name = last[1:-1]
        elif last_kind == "ident":
            name = last.upper()
        else:
            found.append((None, "T"))                      # expresión sin alias: ocupa su posición
            continue
        expression = significant[:-1]
        if expression and expression[-1][1].lower() == "as":
            expression = expression[:-1]
        if not expression:
            expression = significant                       # columna sin alias: tabla.columna o columna
        found.append((name, _guess_type(expression)))
    return found


def _guess_type(expression: list[tuple[str, str]]) -> str:
    words = [text.lower() for kind, text in expression if kind == "ident"]
    first = words[0] if words else ""
    if len(expression) == 1 and expression[0][0] == "string":
        return "T"
    if len(expression) == 1 and re.fullmatch(r"\d+(\.\d+)?", expression[0][1]):
        return "N"
    if first in _TEXT_FUNCTIONS or any(text == "|" for _kind, text in expression):
        return "T"
    if first in _DATE_FUNCTIONS:
        return "D"
    if first in _NUMBER_FUNCTIONS:
        return "N"
    return "T"


# ------------------------------------------------------------------ Modelo de Datos
@dataclass(slots=True)
class CalcContext:
    """Lo que el proyecto ya tiene, para comprobar los cálculos y armar su modelo."""

    queries: dict[str, list[tuple[str, str]]]        # consulta -> [(columna, tipo)]
    parameters: dict[str, str]                       # parámetro -> NUMBER/VARCHAR2/DATE
    constants: set[str]
    order: list[str]                                 # consultas en el orden del proyecto


def add_to_model(model: ReportsModel | None, calcs: list[Calculation], context: CalcContext,
                 diagnostics: Diagnostics, *, origins: dict[str, str] | None = None) -> tuple[ReportsModel | None, set[str]]:
    """Agrega los cálculos al Modelo de Datos (uno vacío si el proyecto no viene de Reports).

    Devuelve el modelo y los nombres de los cálculos válidos. Cada problema es un error con el
    archivo o la entrada del .report.json que lo causa.
    """

    if not calcs:
        return model, set()
    imported = model is not None
    model = model if model is not None else ReportsModel(name="calculos")
    origins = origins or {}
    first_query = context.order[0] if context.order else None
    column_owner: dict[str, list[str]] = {}
    for query, columns in context.queries.items():
        for column, _type in columns:
            column_owner.setdefault(column, []).append(query)
    by_key = {calc.key: calc for calc in calcs}
    names: dict[str, Calculation] = {}
    valid: list[Calculation] = []

    def problem(calc: Calculation, code: str, message: str, suggestion: str | None = None) -> None:
        location = calc.file if calc.kind == "formula" else f"totals.{calc.key}"
        diagnostics.error(code, f"{calc.key}: {message}", location=location, suggestion=suggestion,
                          origin={"file": calc.file} if calc.file else None)

    for calc in calcs:
        if calc.owner != REPORT_SCOPE and calc.owner not in context.queries:
            problem(calc, "LAYOUT-CALC-010", f"la consulta {calc.owner} no está en el proyecto.",
                    "Use una consulta de la pestaña SQL, o REPORTE para un dato que se calcula una sola vez.")
            continue
        if calc.report_level and first_query is None:
            problem(calc, "LAYOUT-CALC-010", "un dato del reporte necesita al menos una consulta en el proyecto.")
            continue
        if calc.name in names:
            other = names[calc.name]
            problem(calc, "LAYOUT-CALC-011", f"ya existe {other.key}: cada cálculo necesita un nombre propio en "
                    "todo el reporte.", "Cambie uno de los dos nombres.")
            continue
        if calc.name in column_owner:
            problem(calc, "LAYOUT-CALC-011",
                    f"{calc.name} ya es una columna del SELECT de {', '.join(column_owner[calc.name])}.",
                    f"Cambie el nombre del cálculo (por ejemplo {calc.name}_CALC) o quite la columna del SELECT.")
            continue
        if calc.name in context.parameters or calc.name in context.constants:
            problem(calc, "LAYOUT-CALC-011", f"{calc.name} ya es un parámetro o una constante del proyecto.",
                    "Cambie el nombre del cálculo.")
            continue
        if imported and (calc.name in model.columns or calc.name in model.fields):
            problem(calc, "LAYOUT-CALC-011", f"{calc.name} ya es un nombre del Modelo de Datos de Reports.",
                    "Cambie el nombre del cálculo.")
            continue
        names[calc.name] = calc
        valid.append(calc)

    def kind_of(name: str) -> str | None:
        if name in names:
            return "calc"
        if name in context.parameters or name in context.constants:
            return "parameter"
        if name in column_owner:
            return "column"
        return None

    accepted: list[Calculation] = []
    for calc in valid:
        if calc.kind == "total":
            source = names.get(calc.column)
            if not calc.column:
                problem(calc, "LAYOUT-CALC-012", "falta la columna que el total acumula ('column').")
                continue
            in_query = calc.owner in column_owner.get(calc.column, [])
            if not in_query and not (source is not None and source.owner == calc.owner and source.kind == "formula"):
                problem(calc, "LAYOUT-CALC-012", f"{calc.column} no es una columna de {calc.owner}.",
                        f"Elija una columna del SELECT de {calc.owner} o una de sus columnas calculadas.")
                continue
            missing = [name for name in calc.restart if calc.owner not in column_owner.get(name, [])]
            if missing:
                problem(calc, "LAYOUT-CALC-012", f"vuelve a cero al cambiar {', '.join(missing)}, que no "
                        f"{'es columna' if len(missing) == 1 else 'son columnas'} de {calc.owner}.")
                continue
            accepted.append(calc)
            continue
        code, trouble = function_code(calc)
        if trouble:
            problem(calc, "LAYOUT-CALC-014", f"el archivo {trouble}.")
            continue
        bad = False
        for ref in reads(calc):
            kind = kind_of(ref)
            if kind is None:
                close = _close(ref, list(names) + list(column_owner) + list(context.parameters) + list(context.constants))
                problem(calc, "LAYOUT-CALC-015", f"lee :{ref}, que no es una columna, un parámetro, una constante "
                        "ni otro cálculo del proyecto.", f"¿Quiso decir :{close}?" if close else None)
                bad = True
            elif kind == "column" and calc.report_level:
                problem(calc, "LAYOUT-CALC-016", f"lee :{ref}, una columna; un dato del reporte se calcula una "
                        "sola vez y no tiene una fila de dónde leerla.",
                        f"Use un total con nombre de esa columna (por ejemplo SUM de {ref}), o convierta el dato "
                        "en columna calculada de su consulta.")
                bad = True
            elif kind == "column" and calc.owner not in column_owner[ref]:
                problem(calc, "LAYOUT-CALC-016", f"lee :{ref}, que es de {', '.join(column_owner[ref])}; una columna "
                        f"calculada de {calc.owner} solo lee la fila de {calc.owner}.",
                        "Traiga ese dato al SELECT de la consulta (con un JOIN o una subconsulta).")
                bad = True
            elif kind == "calc":
                other = names[ref]
                if other is calc:
                    problem(calc, "LAYOUT-CALC-017", f"se lee a sí mismo (:{ref}).")
                    bad = True
                elif not other.report_level and other.owner != calc.owner and other.kind == "formula":
                    problem(calc, "LAYOUT-CALC-016", f"lee :{ref}, columna calculada de {other.owner}; solo se leen "
                            f"las de {calc.owner} y los datos del reporte.")
                    bad = True
                elif calc.report_level and other.kind == "formula" and not other.report_level:
                    problem(calc, "LAYOUT-CALC-016", f"lee :{ref}, una columna calculada; un dato del reporte no "
                            "tiene una fila de dónde leerla.", f"Haga un total con nombre de {ref}.")
                    bad = True
        if not bad:
            calc.body = code or ""
            accepted.append(calc)

    # Ciclos entre cálculos (A lee B y B lee A): el motor no sabría cuál calcular primero.
    graph = {calc.name: [ref for ref in reads(calc) if ref in names] if calc.kind == "formula"
             else ([calc.column] if calc.column in names else []) for calc in accepted}
    for calc in list(accepted):
        if _cycle(calc.name, graph):
            problem(calc, "LAYOUT-CALC-017", "forma un ciclo con otros cálculos (uno lee al otro y viceversa).",
                    "Haga que uno de ellos se calcule sin leer al otro.")
            accepted.remove(calc)

    # Al modelo: columnas del SELECT que leen los cálculos, parámetros y constantes, y los cálculos.
    # Un mismo nombre en varias consultas es válido: el motor lee la columna de la fila de la consulta
    # del cálculo (una columna calculada de CUOTAS lee :TOTAL de CUOTAS aunque CAJA también lo tenga).
    for query, columns in context.queries.items():
        for column, type_ in columns:
            if column in model.columns:
                if model.columns[column].kind == "column" and model.columns[column].datatype != type_:
                    model.columns[column] = ReportsColumn(column, model.columns[column].query, None, "column")
                continue
            model.columns[column] = ReportsColumn(column, query, None, "column", datatype=type_)
    for name, type_ in context.parameters.items():
        model.parameters.setdefault(name, {"datatype": type_.lower()})
    for name in context.constants:
        model.parameters.setdefault(name, {"datatype": "varchar2"})
    for calc in accepted:
        if calc.kind == "formula":
            query = first_query if calc.report_level else calc.owner
            # Con grupo, el motor la calcula en cada fila de su consulta; sin grupo, una vez.
            group = None if calc.report_level else f"G_{calc.owner}"
            model.columns[calc.name] = ReportsColumn(calc.name, query, group, "formula", formula_code=calc.body,
                                                     datatype=TYPES[calc.type], unit=calc.unit)
            model.program_units[calc.unit] = calc.body
        else:
            model.columns[calc.name] = ReportsColumn(calc.name, calc.owner, None, "summary", source=calc.column,
                                                     function=FUNCTIONS[calc.function], datatype="N",
                                                     reset="REPORT")
    return model, {calc.name for calc in accepted}


def adjust_plan(plan: Any, calcs: list[Calculation], accepted: set[str]) -> None:
    """Lo que el plan de Reports no deduce de un total con nombre: acumulado y cuándo vuelve a cero."""

    for calc in calcs:
        if calc.name not in accepted:
            continue
        if calc.kind == "total" and calc.name in plan.summaries:
            entry = plan.summaries[calc.name]
            # La columna puede repetirse en otras consultas: el total recorre siempre la suya.
            entry["q"] = calc.owner
            if calc.column not in {other.name for other in calcs if other.kind == "formula"}:
                entry["s"] = calc.column
            entry.pop("run", None), entry.pop("each", None), entry.pop("rk", None)
            if calc.running:
                entry["run"] = True
                if calc.restart:
                    entry["rk"] = list(calc.restart)
        elif calc.kind == "formula":
            plan.calculated.add(calc.unit)


def rewrite_report_scope(layout: Any, first_query: str) -> Any:
    """REPORTE.X -> <primera consulta>.X en los marcadores, como los datos de nivel reporte de Reports."""

    pattern = re.compile(r"(\{\{[^{}]*?)(?<=[:,\s])" + REPORT_SCOPE + r"\.([A-Za-z][A-Za-z0-9_$#]*)", re.I)

    def fix(text: str) -> str:
        previous = None
        while previous != text:
            previous, text = text, pattern.sub(lambda m: f"{m.group(1)}{first_query}.{m.group(2).upper()}", text)
        return text

    def walk(value: Any) -> Any:
        if isinstance(value, dict):
            for key, item in value.items():
                value[key] = walk(item)
            return value
        if isinstance(value, list):
            for index, item in enumerate(value):
                value[index] = walk(item)
            return value
        if isinstance(value, str) and REPORT_SCOPE in value.upper() and "{{" in value:
            return fix(value)
        return value

    return walk(layout)


# ------------------------------------------------------------------ auxiliares
def _close(name: str, pool: list[str]) -> str | None:
    import difflib

    found = difflib.get_close_matches(name, pool, n=1, cutoff=0.7)
    return found[0] if found else None


def _cycle(start: str, graph: dict[str, list[str]]) -> bool:
    seen: set[str] = set()
    pending = list(graph.get(start, []))
    while pending:
        name = pending.pop()
        if name == start:
            return True
        if name in seen:
            continue
        seen.add(name)
        pending.extend(graph.get(name, []))
    return False
