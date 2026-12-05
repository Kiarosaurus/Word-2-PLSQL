"""Tablas de las consultas y fórmulas de un proyecto (modo layout) y su origen.

El SQL copiado de Oracle Reports nombra las tablas como las veía el usuario
de Reports (``PGPAGO``). En APEX el parsing schema puede necesitarlas con su
esquema y su DB link (``BDATOS.PGPAGO@DL_11G``). Este módulo encuentra cada
tabla de los FROM/JOIN de:

- ``generado/q_*.sql`` (consultas del reporte), y
- las funciones de Oracle Reports que usan las fórmulas; al cambiarlas se
  escribe su versión corregida en ``generado/codigo_reports/<función>.sql``,
  que reemplaza a la del .rdf al compilar.

y la reescribe, una tabla a la vez, con el esquema y el DB link elegidos.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import json
from pathlib import Path
import re

from .diagnostics import Diagnostics
from .reports_convert import BUILTINS, CODE_DIR, tokens
from .reports_model import load_reports_model
from .versions import Version, VersionError, save_version


# Palabras que terminan la lista de tablas de un FROM (o que no pueden ser un alias).
CLAUSE_END = set("""
where group order connect start union intersect minus having join left right inner full cross natural
on using partition for window model fetch offset into values set returning pivot unpivot sample
when then else end loop is as select and or not
""".split())
# FROM dentro de estas funciones no es el de una consulta: EXTRACT(YEAR FROM f), TRIM(LEADING '0' FROM c).
FROM_FUNCTIONS = {"extract", "trim"}
IGNORED_TABLES = {"DUAL"}
NAME = re.compile(r"^[A-Za-z][A-Za-z0-9_$#]{0,127}$")
LINK = re.compile(r"^[A-Za-z][A-Za-z0-9_$#.]{0,127}$")


@dataclass(frozen=True, slots=True)
class TableSpan:
    start: int
    end: int
    text: str          # tal como está escrito: PGPAGO, bdatos.pgpago@DL_11G...
    table: str         # solo el nombre de la tabla, en mayúsculas


@dataclass(frozen=True, slots=True)
class FunctionSpan:
    start: int
    end: int
    text: str
    function: str


@dataclass(slots=True)
class TableUse:
    label: str         # q_principal.sql, fórmula cf_finalformula
    text: str          # forma actual


@dataclass(slots=True)
class ProjectTable:
    table: str
    uses: list[TableUse] = field(default_factory=list)

    @property
    def forms(self) -> dict[str, int]:
        """Formas actuales y cuántas veces aparece cada una."""

        counts: dict[str, int] = {}
        for use in self.uses:
            counts[use.text] = counts.get(use.text, 0) + 1
        return counts

    @property
    def places(self) -> list[str]:
        return list(dict.fromkeys(use.label for use in self.uses))


@dataclass(slots=True)
class ProjectFunction:
    function: str
    uses: list[TableUse] = field(default_factory=list)

    @property
    def forms(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for use in self.uses:
            counts[use.text] = counts.get(use.text, 0) + 1
        return counts

    @property
    def places(self) -> list[str]:
        return list(dict.fromkeys(use.label for use in self.uses))


def _with_offsets(code: str) -> list[tuple[str, str, int]]:
    items, position = [], 0
    for kind, text in tokens(code):
        items.append((kind, text, position))
        position += len(text)
    return items


def table_spans(code: str) -> list[TableSpan]:
    """Tablas de los FROM y JOIN de un SQL o PL/SQL (sin subconsultas, funciones de tabla ni DUAL)."""

    items = [item for item in _with_offsets(code) if item[0] not in {"ws", "comment"}]
    found: list[TableSpan] = []
    openers: list[str] = []          # identificador antes de cada «(» abierto

    def word(index: int) -> str:
        return items[index][1].lower() if 0 <= index < len(items) and items[index][0] == "ident" else ""

    def text(index: int) -> str:
        return items[index][1] if 0 <= index < len(items) else ""

    def table_ref(index: int) -> int:
        """Lee una tabla desde ``index``; devuelve el índice siguiente (tras el alias)."""

        if items[index][0] != "ident" or word(index) in CLAUSE_END:
            return index
        start, last, table = index, index, items[index][1]
        while text(last + 1) == "." and last + 2 < len(items) and items[last + 2][0] == "ident":
            last += 2
            table = items[last][1]
        if text(last + 1) == "@" and last + 2 < len(items) and items[last + 2][0] == "ident":
            last += 2
            while text(last + 1) == "." and last + 2 < len(items) and items[last + 2][0] == "ident":
                last += 2
        if text(last + 1) == "(":    # TABLE(...) u otra función de tabla
            return last + 1
        end = items[last][2] + len(items[last][1])
        if table.upper() not in IGNORED_TABLES:
            found.append(TableSpan(items[start][2], end, code[items[start][2]:end], table.upper()))
        following = last + 1
        if word(following) and word(following) not in CLAUSE_END:     # alias
            following += 1
        return following

    index = 0
    while index < len(items):
        kind, value, _ = items[index]
        if value == "(":
            openers.append(word(index - 1))
        elif value == ")" and openers:
            openers.pop()
        if kind == "string" and text(index - 1) == "(" and word(index - 2) == "do_sql" \
                and text(index - 3) == "." and word(index - 4) == "srw":
            # SRW.DO_SQL('select ... from TABLA'): el compilador lo convierte en SQL
            # estático, así que sus tablas también necesitan esquema y DB link.
            inner = items[index][2] + 1
            found.extend(TableSpan(span.start + inner, span.end + inner, span.text, span.table)
                         for span in table_spans(value[1:-1]))
            index += 1
            continue
        lowered = value.lower() if kind == "ident" else ""
        if lowered == "from" and not (openers and openers[-1] in FROM_FUNCTIONS):
            following = table_ref(index + 1)
            while text(following) == ",":
                following = table_ref(following + 1)
            index = max(index + 1, following)
            continue
        if lowered == "join":
            index = max(index + 1, table_ref(index + 1))
            continue
        index += 1
    return found


def function_spans(code: str, internal: set[str] | None = None) -> list[FunctionSpan]:
    """Llamadas externas de PL/SQL de Reports, sin comentarios ni literales.

    Reconoce FUNCIÓN(...), PREFIJO.FUNCIÓN(...), ESQUEMA.PAQUETE.FUNCIÓN(...)
    y sus variantes con DB link.
    No reescribe declaraciones ni funciones locales del reporte.
    """

    items = [item for item in _with_offsets(code) if item[0] not in {"ws", "comment", "string"}]
    excluded = {name.upper() for name in internal or set()} | {name.upper() for name in BUILTINS}
    # SRW es el paquete interno de Oracle Reports: el compilador convierte SRW.DO_SQL y
    # SRW.REFERENCE; con un DB link pegado (SRW.DO_SQL@LINK) dejaría de reconocerlos.
    excluded |= {"RPT_LAYOUT", "DBMS_OUTPUT", "SQLERRM", "SQLCODE", "SRW"}
    found: list[FunctionSpan] = []

    def value(index: int) -> str:
        return items[index][1] if 0 <= index < len(items) else ""

    index = 0
    while index < len(items):
        kind, name, start = items[index]
        if kind != "ident" or value(index - 1) == ".":
            index += 1
            continue
        last, base = index, name
        while (value(last + 1) == "." and last + 2 < len(items)
               and items[last + 2][0] == "ident" and last - index < 4):
            last += 2
            base = items[last][1]
        if value(last + 1) == "@" and last + 2 < len(items) and items[last + 2][0] == "ident":
            last += 2
            while value(last + 1) == "." and last + 2 < len(items) and items[last + 2][0] == "ident":
                last += 2
        outer_join = value(last + 2) == "+" and value(last + 3) == ")"   # columna(+): no es una llamada
        if (value(last + 1) == "(" and not outer_join and base.upper() not in excluded
                and name.upper() not in excluded
                and value(index - 1).lower() not in {"function", "procedure"}):
            end = items[last][2] + len(items[last][1])
            found.append(FunctionSpan(start, end, code[start:end], base.upper()))
            index = last + 1
        else:
            index += 1
    return found


SRW_WITH_LINK = re.compile(r"\bSRW\s*\.\s*([A-Za-z_][A-Za-z0-9_$#]*)\s*@\s*([A-Za-z][A-Za-z0-9_$#.]*)", re.IGNORECASE)


ORACLE_LOCAL = ("APEX_", "DBMS_", "UTL_", "OWA", "HTP", "HTF", "SYS", "ALL_", "USER_", "DBA_", "V$", "WWV_")


@dataclass(frozen=True, slots=True)
class LinkProblem:
    kind: str          # "table", "function" o "srw"
    name: str          # TABLA, FUNCIÓN o SRW.DO_SQL
    text: str          # forma escrita
    label: str         # q_q0.sql, fórmula mess1formula


def _link_of(text: str) -> str:
    return text.split("@", 1)[1].strip().upper() if "@" in text else ""


def db_link_problems(sources: list[tuple[str, str]], internal: set[str] | None = None,
                     allowed: set[str] | None = None) -> tuple[set[str], list[LinkProblem]]:
    """DB links que usa el código y las tablas/funciones externas que no llevan ninguno.

    ``sources``: (dónde, código) tal como entra al package. Si el código no usa ningún DB
    link no hay nada que exigir. ``allowed``: objetos locales declarados (sin DB link a
    propósito). Las llamadas SRW.xxx@LINK siempre son un problema: SRW es de Reports.
    """

    allowed = {name.upper() for name in allowed or set()}
    found: list[tuple[str, str, str, str]] = []
    problems: list[LinkProblem] = []
    for label, code in sources:
        clean = "".join(text for kind, text in tokens(code) if kind not in {"comment", "string"})
        for match in SRW_WITH_LINK.finditer(clean):
            problems.append(LinkProblem("srw", f"SRW.{match.group(1).upper()}", match.group(0), label))
        for span in table_spans(code):
            found.append(("table", span.table, span.text, label))
        for span in function_spans(code, internal):
            found.append(("function", span.function, span.text, label))
    links = {_link_of(text) for _kind, _name, text, _label in found if _link_of(text)}
    if links:
        seen: set[tuple[str, str, str]] = set()
        for kind, name, text, label in found:
            owner = text.split("@", 1)[0].split(".", 1)[0].strip().upper()
            if owner.startswith(ORACLE_LOCAL) or name.startswith(ORACLE_LOCAL):
                continue          # diccionario de Oracle y APEX: siempre del esquema local
            if not _link_of(text) and name not in allowed and (kind, name, label) not in seen:
                seen.add((kind, name, label))
                problems.append(LinkProblem(kind, name, text, label))
    return links, problems


def qualified(table: str, schema: str = "", link: str = "") -> str:
    schema, link = schema.strip().upper(), link.strip().upper()
    return (f"{schema}." if schema else "") + table.upper() + (f"@{link}" if link else "")


# ------------------------------------------------------------------ proyecto
@dataclass(slots=True)
class _Source:
    label: str
    path: Path                 # archivo que se reescribe
    code: str                  # código actual (de ese archivo o del .rdf)
    unit: str | None = None    # función de Reports, si es una fórmula


def _project_parts(project_path: Path) -> tuple[dict, Path] | None:
    try:
        raw = json.loads(Path(project_path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return None
    return (raw, Path(project_path).parent) if isinstance(raw, dict) else None


def _used_units(project_path: Path) -> set[str] | None:
    """Funciones de Reports que el package usa (None si no se puede saber).

    Se leen del layout.json de la última compilación (rápido); si no hay, se valida el proyecto.
    """

    compiled = Path(project_path).parent / "layout.json"
    try:
        reports = json.loads(compiled.read_text(encoding="utf-8")).get("reports")
        if reports is not None:
            return {unit["name"] for unit in reports["units"]}
    except (OSError, ValueError, AttributeError, KeyError, TypeError):
        pass
    from .compiler import validate_project

    result = validate_project(Path(project_path))
    reports = (result.definition or {}).get("reports")
    return {unit["name"] for unit in reports["units"]} if reports else None


def _sources(project_path: Path) -> list[_Source]:
    parts = _project_parts(project_path)
    if parts is None:
        return []
    raw, folder = parts
    sources: list[_Source] = []
    files = list((raw.get("queries") or {}).values()) + ([raw["query_file"]] if raw.get("query_file") else [])
    for name in sorted(map(str, files)):
        path = folder / str(name)
        try:
            sources.append(_Source(path.name, path, path.read_text(encoding="utf-8-sig")))
        except OSError:
            continue
    if raw.get("reports_model"):
        model = load_reports_model(folder / str(raw["reports_model"]), Diagnostics())
        if model is not None:
            code_dir = folder / str(raw.get("reports_code") or CODE_DIR)
            used = _used_units(project_path)
            for unit in sorted(model.program_units):
                override = code_dir / f"{unit}.sql"
                if used is not None and unit not in used and not override.exists():
                    continue
                code = override.read_text(encoding="utf-8-sig") if override.exists() else model.program_units[unit]
                sources.append(_Source(f"fórmula {unit}", override, code, unit))
    return sources


def project_tables(project_path: Path) -> list[ProjectTable]:
    """Tablas que usan las consultas y fórmulas del proyecto, con dónde y cómo aparecen."""

    tables: dict[str, ProjectTable] = {}
    for source in _sources(project_path):
        for span in table_spans(source.code):
            tables.setdefault(span.table, ProjectTable(span.table)).uses.append(TableUse(source.label, span.text))
    return [tables[name] for name in sorted(tables)]


def project_functions(project_path: Path) -> list[ProjectFunction]:
    """Funciones externas llamadas por las consultas y fórmulas del proyecto."""

    sources = _sources(Path(project_path))
    internal = {source.unit.upper() for source in sources if source.unit}
    functions: dict[str, ProjectFunction] = {}
    for source in sources:
        for span in function_spans(source.code, internal):
            functions.setdefault(span.function, ProjectFunction(span.function)).uses.append(
                TableUse(source.label, span.text))
    return [functions[name] for name in sorted(functions)]


@dataclass(slots=True)
class SourceChange:
    tables: list[str] = field(default_factory=list)
    files: list[tuple[Path, int]] = field(default_factory=list)   # archivo, reemplazos
    error: str | None = None
    version: Version | None = None          # el proyecto antes del cambio
    saved: bool = field(default=False, repr=False)


@dataclass(slots=True)
class FunctionChange:
    functions: list[str] = field(default_factory=list)
    files: list[tuple[Path, int]] = field(default_factory=list)
    replacements: list[tuple[str, str]] = field(default_factory=list)  # forma actual -> forma nueva
    error: str | None = None
    version: Version | None = None          # el proyecto antes del cambio
    saved: bool = field(default=False, repr=False)


def _save_before_writing(change: SourceChange | FunctionChange, project_path: Path, reason: str) -> None:
    """Guarda una versión del proyecto una sola vez, justo antes de la primera escritura."""

    if not change.saved:
        change.version = save_version(project_path, reason)
        change.saved = True


def _formula_file(unit: str, code: str) -> str:
    return "\n".join([
        f"-- {unit}: función de Oracle Reports con el origen de sus tablas ajustado",
        "-- («Administrar items y tablas»). Este archivo reemplaza a la función del .rdf al compilar.",
        "-- Sintaxis de Reports: :NOMBRE para columnas, parámetros y fórmulas.",
        "",
        code.strip(),
        "",
    ])


def _function_file(unit: str, code: str) -> str:
    return "\n".join([
        f"-- {unit}: función de Oracle Reports con llamadas externas calificadas",
        "-- ORIGEN_FUNCIONES_EXTERNAS: administrado por el compilador",
        "-- Este archivo reemplaza el código del .rdf al compilar.",
        "-- Sintaxis de Reports: :NOMBRE para columnas, parámetros y fórmulas.",
        "",
        code.strip(),
        "",
    ])


def _function_target(current: str, schema: str, link: str, role: str) -> str:
    """Resuelve el prefijo sin confundir esquema y paquete.

    Con solo un DB link nuevo, el prefijo existente se conserva: es seguro
    tanto si se trata de un esquema como si se trata de un paquete.
    """

    name = current.split("@", 1)[0].upper()
    parts = name.split(".")
    if len(parts) == 1:
        target = ([schema] if schema else []) + parts
    elif len(parts) == 2:
        if role == "auto" and (not schema or schema == parts[0]):
            # Tanto al poner como al quitar el DB link, conservar el prefijo.
            # No se puede deducir si es un esquema o un paquete a partir de
            # un marcador genérico escrito en una edición anterior. Si el
            # esquema escrito coincide literalmente con el prefijo, conservarlo
            # también es seguro e idempotente.
            target = parts
        else:
            if role == "schema":
                target = ([schema] if schema else []) + [parts[-1]]
            elif role == "package":
                target = ([schema] if schema else []) + parts
            else:
                raise ValueError(f"{current}: indique si el prefijo {parts[0]} es esquema o paquete.")
    elif len(parts) == 3:
        # En modo automático solo se modifica el link. Para quitar o cambiar
        # el esquema se debe elegir explícitamente cómo interpretar el prefijo.
        target = parts if role == "auto" and not schema else ([schema] if schema else []) + parts[1:]
    else:
        raise ValueError(f"{current}: llamada con más de tres componentes; edítela en codigo_reports.")
    return ".".join(target) + (f"@{link}" if link else "")


def set_function_source(project_path: Path, functions: list[str] | None,
                        schema: str = "", link: str = "", prefix_role: str = "auto") -> FunctionChange:
    """Califica llamadas de consultas y fórmulas como ESQUEMA.FUNCIÓN@DBLINK."""

    change = FunctionChange()
    schema, link = schema.strip().upper(), link.strip().upper()
    if prefix_role not in {"auto", "schema", "package"}:
        change.error = "El prefijo debe interpretarse como esquema, paquete o automático."
        return change
    if schema and not NAME.fullmatch(schema):
        change.error = f"«{schema}» no es un nombre de esquema válido (letras, números, _, $ o #)."
        return change
    if link and not LINK.fullmatch(link):
        change.error = f"«{link}» no es un nombre de DB link válido (letras, números, _, $, # o puntos)."
        return change
    parts = _project_parts(Path(project_path))
    if parts is None:
        change.error = "No se pudo leer el .report.json."
        return change
    raw, _folder = parts
    sources = _sources(Path(project_path))
    internal = {source.unit.upper() for source in sources if source.unit}
    wanted = {name.upper() for name in functions} if functions is not None else None
    selected: list[tuple[_Source, list[tuple[FunctionSpan, str]]]] = []
    for source in sources:
        spans = [span for span in function_spans(source.code, internal)
                 if wanted is None or span.function in wanted]
        try:
            targets = [(span, _function_target(span.text, schema, link, prefix_role))
                       for span in spans]
        except ValueError as exc:
            change.error = f"{source.label}: {exc}"
            return change
        selected.append((source, targets))
    wrote_formula = False
    for source, targets in selected:
        new_code, count = source.code, 0
        for span, target in sorted(targets, key=lambda item: item[0].start, reverse=True):
            if span.text.upper() != target:
                new_code = new_code[:span.start] + target + new_code[span.end:]
                count += 1
                change.functions.append(span.function)
                change.replacements.append((span.text, target))
        if not count:
            continue
        try:
            source.path.parent.mkdir(parents=True, exist_ok=True)
            if source.unit is None:
                content = new_code
            else:
                two_part_prefix = any(len(span.text.split("@", 1)[0].split(".")) == 2
                                      for span, _target in targets)
                if prefix_role == "package" and two_part_prefix:
                    new_code = re.sub(r"(?m)^-- ORIGEN_FUNCIONES_EXTERNAS_ROL=(?:PAQUETE|ESQUEMA)\s*\n", "", new_code)
                    new_code = "-- ORIGEN_FUNCIONES_EXTERNAS_ROL=PAQUETE\n" + new_code
                elif prefix_role == "schema" and two_part_prefix:
                    new_code = re.sub(r"(?m)^-- ORIGEN_FUNCIONES_EXTERNAS_ROL=(?:PAQUETE|ESQUEMA)\s*\n", "", new_code)
                    new_code = "-- ORIGEN_FUNCIONES_EXTERNAS_ROL=ESQUEMA\n" + new_code
                if source.path.exists():
                    content = new_code if "ORIGEN_FUNCIONES_EXTERNAS" in new_code else (
                        "-- ORIGEN_FUNCIONES_EXTERNAS: administrado por el compilador\n" + new_code)
                else:
                    content = _function_file(source.unit, new_code)
            _save_before_writing(change, project_path, "antes de cambiar el origen de funciones")
            source.path.write_text(content, encoding="utf-8", newline="\n")
        except (OSError, VersionError) as exc:
            change.error = f"No se pudo escribir {source.path}: {exc}"
            return change
        change.files.append((source.path, count))
        wrote_formula = wrote_formula or source.unit is not None
    if wrote_formula and not raw.get("reports_code"):
        raw["reports_code"] = CODE_DIR
        Path(project_path).write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n",
                                      encoding="utf-8", newline="\n")
    change.functions = sorted(set(change.functions))
    if not change.files and change.error is None:
        change.error = "No hay cambios: esas funciones ya tienen ese origen."
    return change


def restore_function_sources(project_path: Path, functions: list[str] | None) -> FunctionChange:
    """Restaura referencias de funciones desde el RDF/XML sin reemplazar el SQL.

    Solo cambia el nombre de la llamada. Conserva el resto del código manual y
    deja una copia del override antes de escribir. Si las llamadas actuales no
    se pueden emparejar con las originales, no modifica ningún archivo.
    """

    change = FunctionChange()
    parts = _project_parts(Path(project_path))
    if parts is None:
        change.error = "No se pudo leer el .report.json."
        return change
    raw, folder = parts
    model_file = raw.get("reports_model")
    if not isinstance(model_file, str) or not model_file:
        change.error = "Este proyecto no conserva un Modelo de Datos RDF/XML para restaurar las funciones."
        return change
    diagnostics = Diagnostics()
    model = load_reports_model(folder / model_file, diagnostics)
    if model is None:
        change.error = "No se pudo leer el Modelo de Datos original del RDF/XML."
        return change
    sources = _sources(Path(project_path))
    internal = {source.unit.upper() for source in sources if source.unit}
    wanted = {name.upper() for name in functions} if functions is not None else None
    planned: list[tuple[_Source, str, list[tuple[str, str]]]] = []
    seen: set[str] = set()
    for source in sources:
        current = function_spans(source.code, internal)
        selected = {span.function for span in current if wanted is None or span.function in wanted}
        if not selected:
            continue
        seen |= selected
        if source.unit is None:
            query_name = next((name for name, file in (raw.get("queries") or {}).items()
                               if folder / str(file) == source.path), None)
            query = model.queries.get(query_name) if query_name else None
            original_code = query.get("sql") if query else None
        else:
            original_code = model.program_units.get(source.unit)
        if original_code is None:
            change.error = f"{source.label}: la función no existe en el Modelo de Datos original."
            return change
        original = function_spans(original_code, internal)
        replacements: list[tuple[FunctionSpan, str]] = []
        for function in sorted(selected):
            now = [span for span in current if span.function == function]
            before = [span for span in original if span.function == function]
            if len(now) != len(before) or not before:
                change.error = (f"{source.label}: {function} tiene {len(now)} llamada(s) actuales y "
                                f"{len(before)} en el RDF/XML. No se puede restaurar sin elegir cada llamada.")
                return change
            if len({span.text.upper() for span in before}) > 1:
                change.error = (f"{source.label}: {function} tiene varias formas originales distintas. "
                                "Revise esta fórmula manualmente para no intercambiarlas.")
                return change
            replacements.extend((span, original_span.text) for span, original_span in zip(now, before))
        new_code = source.code
        changed: list[tuple[str, str]] = []
        for span, original_text in sorted(replacements, key=lambda pair: pair[0].start, reverse=True):
            if span.text != original_text:
                new_code = new_code[:span.start] + original_text + new_code[span.end:]
                changed.append((span.text, original_text))
        if changed:
            planned.append((source, new_code, changed))
    missing = wanted - seen if wanted is not None else set()
    if missing:
        change.error = "No se encontraron llamadas actuales para: " + ", ".join(sorted(missing)) + "."
        return change
    if not planned:
        change.error = "Las funciones seleccionadas ya coinciden con las llamadas del RDF/XML."
        return change
    for source, code, replacements in planned:
        try:
            _save_before_writing(change, project_path, "antes de restaurar funciones desde el RDF")
            source.path.write_text(code, encoding="utf-8", newline="\n")
        except (OSError, VersionError) as exc:
            change.error = f"No se pudo restaurar {source.path}: {exc}"
            return change
        change.files.append((source.path, len(replacements)))
        change.replacements.extend(replacements)
    change.functions = sorted(seen)
    return change


def set_table_source(project_path: Path, tables: list[str] | None, schema: str = "", link: str = "") -> SourceChange:
    """Escribe ``ESQUEMA.TABLA@DBLINK`` (o solo TABLA si ambos están vacíos) en cada uso de ``tables``.

    ``tables`` None = todas las tablas del proyecto.
    """

    change = SourceChange()
    schema, link = schema.strip().upper(), link.strip().upper()
    if schema and not NAME.fullmatch(schema):
        change.error = f"«{schema}» no es un nombre de esquema válido (letras, números, _, $ o #)."
        return change
    if link and not LINK.fullmatch(link):
        change.error = f"«{link}» no es un nombre de DB link válido (letras, números, _, $, # o puntos)."
        return change
    wanted = {table.upper() for table in tables} if tables is not None else None
    project = Path(project_path)
    parts = _project_parts(project)
    if parts is None:
        change.error = "No se pudo leer el .report.json."
        return change
    raw, _folder = parts
    wrote_formula = False
    for source in _sources(project):
        spans = [span for span in table_spans(source.code) if wanted is None or span.table in wanted]
        new_code, count, changed = source.code, 0, []
        for span in sorted(spans, key=lambda item: item.start, reverse=True):
            target = qualified(span.table, schema, link)
            if span.text != target:
                new_code = new_code[:span.start] + target + new_code[span.end:]
                count += 1
                changed.append(span.table)
        if not count:
            continue
        try:
            _save_before_writing(change, project, "antes de cambiar el origen de tablas")
            if source.unit is None:
                source.path.write_text(new_code, encoding="utf-8", newline="\n")
            else:
                source.path.parent.mkdir(parents=True, exist_ok=True)
                content = new_code if source.path.exists() else _formula_file(source.unit, new_code)
                source.path.write_text(content, encoding="utf-8", newline="\n")
                wrote_formula = True
        except (OSError, VersionError) as exc:
            change.error = f"No se pudo escribir {source.path}: {exc}"
            return change
        change.files.append((source.path, count))
        change.tables.extend(changed)
    if wrote_formula and not raw.get("reports_code"):
        raw["reports_code"] = CODE_DIR
        project.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    change.tables = sorted(set(change.tables))
    if not change.files and change.error is None:
        change.error = "No hay cambios: esas tablas ya tienen ese origen."
    return change


def common_source(project_path: Path, tables: list[ProjectTable] | None = None) -> tuple[str, str]:
    """(esquema, DB link) que ya usa la mayoría de las tablas calificadas, para proponerlos."""

    counts: dict[tuple[str, str], int] = {}
    for table in tables if tables is not None else project_tables(project_path):
        for use in table.uses:
            match = re.fullmatch(r"(?:(\w[\w$#]*)\.)?\w[\w$#]*(?:@([\w$#.]+))?", use.text)
            if match and (match.group(1) or match.group(2)):
                key = ((match.group(1) or "").upper(), (match.group(2) or "").upper())
                counts[key] = counts.get(key, 0) + 1
    return max(counts, key=counts.get) if counts else ("", "")
