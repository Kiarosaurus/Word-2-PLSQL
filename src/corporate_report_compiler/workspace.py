"""Organización de los reportes en ``proyectos/<nombre>/``.

Cada plantilla Word tiene una carpeta con su mismo nombre::

    proyectos/
      <nombre>/
        <nombre>.docx          plantilla (copia del DOCX cargado)
        apex_process.sql       proceso que se pega en APEX
        rpt_<nombre>.sql       package del reporte (se instala en el parsing schema)
        generado/
          <nombre>.report.json proyecto: parámetros, consultas, constantes
          q_<consulta>.sql     una consulta por archivo
          layout.json          definición compilada
          validation.json      diagnósticos de la compilación

Cargar de nuevo un DOCX con el mismo nombre solo reemplaza esos archivos; cada
uno que existía queda guardado antes en una versión del proyecto (``.versiones``). Cualquier otro
archivo de la carpeta (documentación, notas) no se toca.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import json
import os
from pathlib import Path
import re
import shutil
import tempfile
from typing import Any

from .diagnostics import Diagnostics
from .messages import explain_oserror
from .layout_reader import read_layout_template
from .reports_convert import without_comments
from .reports_convert import CODE_DIR as REPORTS_CODE_DIR, plan_conversion, with_break_order
from .reports_model import LEGACY_TEMP_PREFIX, TEMP_DIR, discard_conversion, load_reports_model, reports_xml
from .project import GENERATED_DIRNAME
from .project_names import find_folder, folder_name, page_part, parse_folder, rename_folder
from .versions import (
    VERSIONS_DIRNAME, Version, VersionError, base_version, project_folder, save_base, save_version,
)


PROJECTS_DIRNAME = "proyectos"
PROCESS_NAME = "apex_process.sql"
PAGE_PLACEHOLDER = "XX"                 # página APEX aún sin elegir: los Page Items quedan PXX_<nombre>


def _io_message(exc: BaseException) -> str:
    """Error de archivos explicado para la persona (archivo abierto en Word, JSON mal escrito...)."""

    if isinstance(exc, (OSError, ValueError)):
        return explain_oserror(exc)
    return str(exc)


def _snapshot_files(paths: set[Path]) -> tuple[Path, dict[Path, Path | None]]:
    """Guarda los destinos antes de una actualización de varios archivos."""

    backup = Path(tempfile.mkdtemp(prefix="report-workspace-backup-"))
    saved: dict[Path, Path | None] = {}
    try:
        for index, path in enumerate(sorted(paths)):
            copy = backup / str(index) if path.exists() else None
            if copy is not None:
                shutil.copy2(path, copy)
            saved[path] = copy
    except OSError:
        shutil.rmtree(backup, ignore_errors=True)
        raise
    return backup, saved


def _restore_files(backup: Path, saved: dict[Path, Path | None]) -> None:
    """Revierte una actualización fallida; conserva el respaldo si falla la reversión."""

    try:
        for path, copy in reversed(list(saved.items())):
            if copy is None:
                path.unlink(missing_ok=True)
            else:
                path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(copy, path)
    except OSError as exc:
        raise OSError(f"No se pudo restaurar el proyecto; respaldo conservado en {backup}: {exc}") from exc
    shutil.rmtree(backup, ignore_errors=True)


def _reports_code_directory(generated: Path, value: str) -> Path:
    """Resuelve la carpeta persistida sin permitir escrituras fuera del proyecto."""

    relative = Path(value)
    root = generated.parent.resolve()
    directory = (generated / relative).resolve()
    if relative.is_absolute() or directory == root or root not in directory.parents:
        raise ValueError("'reports_code' debe quedar dentro de la carpeta del proyecto.")
    return directory


def row_if_parameters(layout: Any) -> set[str]:
    """Parámetros de los {{SHOW_IF_PARAM:NOMBRE='valor'}} del Word: el proyecto los declara como VARCHAR2."""

    found: set[str] = set()
    if isinstance(layout, dict):
        condition = layout.get("row_if")
        if isinstance(condition, (list, tuple)) and condition:
            found.add(str(condition[0]).upper())
        for value in layout.values():
            found |= row_if_parameters(value)
    elif isinstance(layout, list):
        for item in layout:
            found |= row_if_parameters(item)
    return found


def default_projects_root() -> Path:
    """``proyectos/`` en la raíz de esta instalación (junto a ``src/``)."""

    return Path(__file__).resolve().parents[2] / PROJECTS_DIRNAME


PROJECT_SUFFIX = ".report.json"


def find_project_file(path: str | Path) -> Path | None:
    """El .report.json de un proyecto a partir de su carpeta, su carpeta generado, su .report.json o su Word.

    None si no se encuentra. Un .json que no está en proyectos/ (pruebas, otra carpeta) se usa tal cual.
    """

    path = Path(path).expanduser()
    if path.suffix.casefold() == ".json":
        return path.resolve() if path.is_file() else None
    if not path.exists():
        return None
    if path.is_dir() and path.name.casefold() == GENERATED_DIRNAME:
        path = path.parent
    folder = project_folder(path)
    if folder is None:
        return None
    reports = sorted((folder / GENERATED_DIRNAME).glob(f"*{PROJECT_SUFFIX}"))
    if path.suffix.casefold() == ".docx":                 # el Word: el proyecto que lleva su nombre
        same = [report for report in reports
                if report.name[:-len(PROJECT_SUFFIX)].casefold() == path.stem.removesuffix(".revision").casefold()]
        reports = same or reports
    return reports[0].resolve() if reports else None


def is_workspace_project(project_path: Path) -> bool:
    return Path(project_path).parent.name.casefold() == GENERATED_DIRNAME


def workspace_outputs(project_path: Path) -> tuple[Path, Path] | None:
    """(carpeta de layout.json/validation.json, carpeta de apex_process.sql y del package)."""

    path = Path(project_path)
    if not is_workspace_project(path):
        return None
    return path.parent, path.parent.parent


PLACEHOLDER_ITEM = re.compile(rf"\bP{PAGE_PLACEHOLDER}_[A-Za-z0-9_$#]+", re.IGNORECASE)
PAGE_ITEM = re.compile(r"\bP([1-9][0-9]{0,5})_[A-Za-z0-9_$#]+")
SCANNED_SUFFIXES = {".json", ".sql", ".txt"}


def page_placeholder_locations(project_dir: Path) -> list[tuple[Path, int, list[str]]]:
    """(archivo, línea, items) de cada Page Item P{XX}_ que falta numerar en la carpeta del proyecto.

    Se omiten las copias .bak, las versiones guardadas (.versiones) y los archivos
    generados (layout.json, validation.json): Compilar los rehace desde
    el .report.json.
    """

    found = []
    folder = Path(project_dir)
    if not folder.is_dir():
        return found
    skip = {"layout.json", "validation.json"}
    for path in sorted(folder.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in SCANNED_SUFFIXES or path.name in skip \
                or VERSIONS_DIRNAME in path.relative_to(folder).parts:
            continue
        try:
            text = path.read_text(encoding="utf-8-sig", errors="replace")
        except OSError:
            continue
        for number, line in enumerate(text.splitlines(), 1):
            items = list(dict.fromkeys(match.upper() for match in PLACEHOLDER_ITEM.findall(line)))
            if items:
                found.append((path, number, items))
    return found


def existing_page(docx_path: Path, projects_root: Path | None = None) -> str | None:
    """Página APEX que ya usa el proyecto de este DOCX (la más frecuente en sus Page Items o, sin ellos,
    la del nombre de su carpeta), o None."""

    source = Path(docx_path).resolve()
    project = WorkspacePaths.for_name((projects_root or default_projects_root()).resolve(), source.stem).project
    try:
        text = project.read_text(encoding="utf-8-sig")
    except OSError:
        return None
    pages = [page for page in PAGE_ITEM.findall(text) if page != "0"]
    if pages:
        return max(sorted(set(pages)), key=pages.count)
    parsed = parse_folder(project.parent.parent.name, source.stem)      # sin Page Items: la del nombre
    return parsed.page if parsed else None


PAGE_NUMBER = re.compile(r"0|[1-9][0-9]{0,5}")
ITEM_PAGE = re.compile(rf"^P([0-9]+|{PAGE_PLACEHOLDER})_[A-Z0-9_$#]+$")


@dataclass(frozen=True, slots=True)
class PageItem:
    item: str          # nombre actual, en mayúsculas
    use: str           # para qué sirve: ":CHQ (VARCHAR2)"
    note: str | None = None  # valor ya configurado en el proyecto o valor inicial informativo del RDF


def _read_project(project_path: Path) -> dict | None:
    try:
        raw = json.loads(Path(project_path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return None
    return raw if isinstance(raw, dict) else None


def page_items(project_path: Path, *, notes: bool = True) -> list[PageItem]:
    """Page Items que declara un .report.json (sus parámetros).

    Con ``notes=False`` no se lee el Modelo de Datos de Reports (los valores iniciales informativos).
    """

    raw = _read_project(project_path)
    if raw is None:
        return []
    rdf_initials: dict[str, str] = {}
    reports_model = raw.get("reports_model")
    if notes and isinstance(reports_model, str) and reports_model.strip():
        diagnostics = Diagnostics()
        model = load_reports_model(Path(project_path).parent / reports_model, diagnostics)
        if model is not None:
            rdf_initials = {
                name: str(config["initial"]).strip()
                for name, config in model.parameters.items()
                if not config.get("system") and config.get("initial") is not None
                and str(config["initial"]).strip()
            }
    items: list[PageItem] = []
    for entry in raw.get("parameters") or []:
        if isinstance(entry, dict) and isinstance(entry.get("item"), str):
            name = str(entry.get("name") or "").upper()
            kind = str(entry.get("type") or "VARCHAR2").upper()
            if entry.get("default") is not None:
                note = f"Compilador: predeterminado {entry['default']}"
            elif name in rdf_initials:
                note = f"RDF: inicial {rdf_initials[name]!r} (no se aplica si el item llega nulo)"
            else:
                note = None
            items.append(PageItem(entry["item"].upper(), f":{name} ({kind})", note))
    return items


def current_page(project_path: Path) -> str | None:
    """Página de los Page Items del proyecto (número o XX; la más frecuente, sin contar la 0)."""

    pages = [match.group(1) for item in page_items(project_path, notes=False)
             if (match := ITEM_PAGE.match(item.item))]
    pages = [page for page in pages if page != "0"]
    return max(sorted(set(pages)), key=pages.count) if pages else None


def project_folder_name(folder: Path, code: str, page: str | None = None, description: str | None = None) -> str:
    """El nombre «P<página> - <código> - <descripción>» de la carpeta de un proyecto.

    Sin ``page``, la de los Page Items del proyecto (o, si no declara ninguno, la que ya tiene la
    carpeta); sin ``description`` (None), la que ya tiene la carpeta.
    """

    folder = Path(folder)
    parsed = parse_folder(folder.name, code)
    if description is None:
        description = parsed.description if parsed else ""
    if not page_part(page):
        page = current_page(folder / GENERATED_DIRNAME / f"{code}.report.json") or (parsed.page if parsed else None)
    return folder_name(code, page, description)


def name_project_folder(folder: Path, code: str, page: str | None = None, description: str | None = None) -> Path:
    """Renombra la carpeta del proyecto a ``project_folder_name`` y devuelve la nueva ruta.

    Falla con ``ProjectNameError`` (mensaje para la persona) si algún archivo está abierto.
    """

    return rename_folder(Path(folder), project_folder_name(folder, code, page, description))


def folder_renames(projects_root: Path | None = None) -> list[tuple[Path, str]]:
    """(carpeta, nombre nuevo) de cada proyecto de la carpeta principal cuyo nombre no sigue el formato
    «P<página> - <código> - <descripción>» con la página de sus Page Items (la descripción se conserva).

    Solo los proyectos sueltos en ``proyectos/``: los que están dentro de una subcarpeta
    se dejan como están.
    """

    root = Path(projects_root or default_projects_root()).resolve()
    found = []
    for folder in sorted(path for path in root.iterdir() if path.is_dir()) if root.is_dir() else []:
        if folder.name.startswith(".") or folder.name.casefold() == "_temporal":
            continue
        generated = folder / GENERATED_DIRNAME
        reports = sorted(generated.glob("*.report.json")) if generated.is_dir() else []
        if len(reports) != 1:
            continue
        code = reports[0].name[:-len(".report.json")]
        name = project_folder_name(folder, code)
        if name != folder.name:
            found.append((folder, name))
    return found


@dataclass(slots=True)
class PageChange:
    old: str | None
    new: str
    renamed: dict[str, str] = field(default_factory=dict)       # item anterior -> item nuevo
    files: list[tuple[Path, int]] = field(default_factory=list)  # archivo, reemplazos
    error: str | None = None
    version: Version | None = None          # el estado anterior al cambio


VALID_ITEM = re.compile(rf"^P(?:0|[1-9][0-9]{{0,5}}|{PAGE_PLACEHOLDER})_[A-Z][A-Z0-9_]{{0,119}}$")


def rename_items(project_path: Path, mapping: dict[str, str]) -> PageChange:
    """Renombra Page Items del proyecto, cada uno a su nuevo nombre (``{"P30_CHQ": "P40_CHEQUE"}``).

    Solo se aceptan items que declara el .report.json. Se reemplazan, a la vez
    (sirve para intercambiar nombres), en todos los .json/.sql/.txt de la
    carpeta del proyecto: .report.json, q_*.sql, apex_process.sql, package...
    """

    path = Path(project_path)
    change = PageChange(current_page(path), "")
    declared = list(dict.fromkeys(item.item for item in page_items(path)))
    renamed = {}
    for old, new in mapping.items():
        old, new = old.strip().upper(), new.strip().upper()
        if old not in declared:
            change.error = f"{old} no es un Page Item del proyecto."
            return change
        if not VALID_ITEM.fullmatch(new):
            change.error = (f"{new or '(vacío)'} no es un nombre de Page Item válido: debe ser P<página>_<NOMBRE> "
                            f"(por ejemplo P40_CHQ, o P{PAGE_PLACEHOLDER}_CHQ), con letras, números y _.")
            return change
        if new != old:
            renamed[old] = new
    final = [renamed.get(item, item) for item in declared]
    repeated = sorted({item for item in final if final.count(item) > 1})
    if repeated:
        change.error = "Dos Page Items quedarían con el mismo nombre: " + ", ".join(repeated) + "."
        return change
    if not renamed:
        change.error = "No hay cambios: los Page Items ya tienen esos nombres."
        return change
    change.renamed = renamed
    try:
        change.version = save_version(path, "antes de cambiar Page Items: " + ", ".join(
            f"{old} -> {new}" for old, new in renamed.items()))
    except VersionError as exc:
        change.error = str(exc)
        return change
    pattern = re.compile(r"(?<![\w$#])(" + "|".join(map(re.escape, renamed)) + r")(?![\w$#])", re.IGNORECASE)
    layout = workspace_outputs(path)
    folder = layout[1] if layout is not None else path.parent
    candidates = {path, *(item for item in folder.rglob("*")
                          if item.is_file() and item.suffix.lower() in SCANNED_SUFFIXES
                          and VERSIONS_DIRNAME not in item.relative_to(folder).parts)}
    for target in sorted(candidates):
        try:
            data = target.read_bytes()
        except OSError:
            continue
        bom = data.startswith(b"\xef\xbb\xbf")
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            continue
        updated, count = pattern.subn(lambda match: renamed[match.group(1).upper()], text)
        if count:
            try:
                target.write_bytes((b"\xef\xbb\xbf" if bom else b"") + updated.encode("utf-8"))
            except OSError as exc:
                change.error = f"No se pudo escribir {target}: {exc}"
                return change
            change.files.append((target, count))
    change.new = current_page(path) or ""
    return change


def change_page(project_path: Path, new_page: str) -> PageChange:
    """Cambia la página de los Page Items del proyecto (P30_X -> P40_X, o PXX_X -> P40_X).

    Los items de la página 0 (formato, orientación) no se tocan.
    """

    path = Path(project_path)
    new_page = str(new_page).strip().upper()
    change = PageChange(current_page(path), new_page)
    if not PAGE_NUMBER.fullmatch(new_page) or new_page == "0":
        change.error = "El número de página debe ser numérico y distinto de 0 (por ejemplo 40)."
        return change
    if change.old is None:
        change.error = "El proyecto no tiene Page Items con número de página que cambiar."
        return change
    if change.old == new_page:
        change.error = f"Los Page Items ya usan la página {new_page}."
        return change
    prefix = f"P{change.old}_"
    result = rename_items(path, {item.item: f"P{new_page}_{item.item[len(prefix):]}"
                                 for item in page_items(path) if item.item.startswith(prefix)})
    result.old, result.new = change.old, new_page
    return result


@dataclass(frozen=True, slots=True)
class WorkspacePaths:
    project_dir: Path
    generated_dir: Path
    docx: Path
    project: Path

    @classmethod
    def for_name(cls, root: Path, name: str) -> "WorkspacePaths":
        project_dir = find_folder(root, name)          # «P31 - <nombre> - <descripción>» si ya existe así
        generated = project_dir / GENERATED_DIRNAME
        return cls(
            project_dir=project_dir,
            generated_dir=generated,
            docx=project_dir / f"{name}.docx",
            project=generated / f"{name}.report.json",
        )


@dataclass(slots=True)
class ImportResult:
    diagnostics: Diagnostics
    paths: WorkspacePaths | None = None
    written: tuple[Path, ...] = ()
    version: Version | None = None          # versión con el proyecto anterior a esta carga
    base: Version | None = None             # versión base del SQL migrado, si esta carga la creó
    notes: tuple[str, ...] = ()
    skipped: tuple[str, ...] = ()      # consultas del Modelo de Datos que no se copiaron, con el motivo


def _same_file(first: Path, second: Path) -> bool:
    try:
        return first.exists() and second.exists() and os.path.samefile(first, second)
    except OSError:
        return False


def _layout_identifier(stem: str) -> str:
    identifier = re.sub(r"[^A-Z0-9_]", "_", stem.upper()).strip("_") or "REPORTE"
    if not identifier[0].isalpha():
        identifier = f"R_{identifier}"
    return identifier[:26]


def _layout_managed(paths: WorkspacePaths, queries: set[str]) -> tuple[Path, ...]:
    identifier = _layout_identifier(paths.docx.stem)
    return (
        paths.docx,
        paths.project_dir / PROCESS_NAME,
        paths.project_dir / f"rpt_{identifier.lower()}.sql",
        paths.project,
        paths.generated_dir / "layout.json",
        paths.generated_dir / "validation.json",
        paths.generated_dir / f"{paths.docx.stem}.reports.xml",
        *(paths.generated_dir / f"q_{query.lower()}.sql" for query in sorted(queries)),
    )


def _reports_model(reports: Path | None, diagnostics: Diagnostics):
    """(modelo, xml) del Oracle Reports original, o (None, None)."""

    if reports is None:
        return None, None
    xml_path = reports_xml(Path(reports).expanduser().resolve(), diagnostics)
    model = load_reports_model(xml_path, diagnostics) if xml_path is not None else None
    return model, xml_path


def _project_queries(template, model) -> tuple[set[str], object]:
    """Consultas del proyecto: las del Word y las que necesitan las fórmulas, totales y Data Links."""

    from .calculations import REPORT_SCOPE

    # REPORTE.X es un dato calculado del reporte (pestaña SQL › + Cálculo), no una consulta.
    used = set(template.queries) - {REPORT_SCOPE}
    if model is None:
        return used, None
    plan = plan_conversion(model, _reports_names(template, model))
    return used | {query for query in plan.queries if query in model.queries}, plan


def _reports_names(template, model) -> set[str]:
    """Los nombres de Reports que necesita el proyecto, igual que al validar (layout_compiler): los del
    Word, los de la visibilidad que se copia del RDF y los de sus filtros de grupo y de fila.

    Sin los de la visibilidad, una fórmula que solo usa un filtro (y sus parámetros) quedaba fuera del
    proyecto creado y la validación fallaba (LAYOUT-REPORTS-013).
    """

    used = {column for columns in template.queries.values() for column in columns}
    visibility = _reports_visibility(model, set(getattr(template, "data_tables", ()) or ()))
    used.update(name for config in visibility.values() for group in config["all_any"] for name in group)
    used.update(rule["s"] for rules in model.group_visibility.values() for rule in rules)
    used.update(rule["s"] for rules in model.row_visibility.values() for rule in rules)
    return used


def files_to_replace(docx_path: Path, projects_root: Path | None = None, reports: Path | None = None,
                     name: str | None = None) -> tuple[Path, ...]:
    """Archivos existentes que una carga de ``docx_path`` reemplazaría."""

    source = Path(docx_path).resolve()
    paths = WorkspacePaths.for_name((projects_root or default_projects_root()).resolve(), name or source.stem)
    model, _xml = _reports_model(reports, Diagnostics(strict=True))
    template = read_layout_template(source, Diagnostics(strict=True), model)
    managed = _layout_managed(paths, _project_queries(template, model)[0] if template else set())
    return tuple(
        path
        for path in managed
        if path.exists() and not (path == paths.docx and _same_file(path, source))
    )


def _layout_query_skeleton(name: str, columns: set[str]) -> str:
    lines = [
        f"-- Consulta {name}: pegue aquí el SQL de la Query del reporte original y conserve",
        "-- como alias los nombres de columna que usa la plantilla. Parámetros: :P_NOMBRE.",
    ]
    ordered = sorted(columns)
    select = [f'       t."{column}" as "{column}"' for column in ordered] or ["       1 as dummy"]
    select[0] = "select " + select[0].lstrip()
    lines += [line + ("," if index < len(select) - 1 else "") for index, line in enumerate(select)]
    lines.append("  from tabla_origen t")
    return "\n".join(lines) + "\n"


def _skipped_queries(model, query_names: set[str]) -> list[str]:
    """Consultas del .rdf que el proyecto no copia y por qué (el reporte no las necesita)."""

    lines = []
    for name in sorted(set(model.queries) - set(query_names)):
        columns = {column.name for column in model.columns.values() if column.query == name}
        shown = sorted(field for field, (source, _mask) in model.fields.items() if source in columns)
        if shown:
            reason = ("el Word no usa ninguna de sus columnas, pero el diseño del .rdf SÍ las muestra en "
                      + ", ".join(shown[:6]) + (" ..." if len(shown) > 6 else "")
                      + ": agregue esos marcadores al Word si los necesita")
        else:
            reason = ("ni el Word, ni las fórmulas, totales o Data Links que usa la necesitan; tampoco "
                      "tiene campos en el diseño del .rdf (no se imprime en el reporte original)")
        lines.append(f"{model.queries[name]['name']}: {reason}.")
    return lines


def _commented(text: str) -> list[str]:
    return ["--   " + line.rstrip() for line in text.strip().splitlines()]


def _reports_query_file(name: str, model, plan, template=None) -> str:
    """q_<consulta>.sql con el SQL real de Oracle Reports y lo que el motor hace con él."""

    query = model.queries[name]
    lines = [
        f"-- Consulta {query['name']} copiada del Modelo de Datos de Oracle Reports ({model.name}).",
        "-- Los nombres de columna de Reports se asignan por posición: NO cambie el orden del SELECT.",
        "-- Para agregar columnas, agréguelas AL FINAL del SELECT con su alias.",
    ]
    formulas = plan.query_formulas.get(name, [])
    if formulas:
        lines += ["--", "-- Fórmulas de este grupo (convertidas al package del reporte; se calculan por fila):",
                  *(f"--   {formula}" for formula in formulas)]
    for item in plan.filters.get(name, []):
        lines += ["--", f"-- Data Link de Reports: cada fila se filtra con {item['c']} {item['op']} {item['p']} "
                        "(columna del grupo padre). Lo hace el motor: no lo agregue al SQL."]
    for note in plan.pending:
        if f"q_{name.lower()}.sql" in note:
            lines += ["--", f"-- PENDIENTE: {note}"]
    sql = query["sql"].rstrip()
    group_keys = next((block["gf"]["g"] for block in (template.layout.get("body", []) if template else [])
                       if block.get("k") == "D" and block.get("q") == name and "gf" in block), None)
    if group_keys:
        # Las claves son nombres de columna de Reports (COD_NIV23), que pueden no existir en el
        # SQL (alias cod_niv2): Reports nombra las columnas por posición. Se ordena por posición.
        columns = [str(column or "").upper() for column in query.get("columns", [])]
        positions = [(columns.index(key) + 1, False) for key in group_keys if key in columns]
        if len(positions) == len(group_keys):
            sql = with_break_order(sql, positions)
            lines.append("-- GROUP_END_BREAK: los comprobantes se ordenan antes del detalle para imprimir sus totales y firmas "
                         "juntos (ORDER BY " + ", ".join(str(position) for position, _desc in positions)
                         + " = " + ", ".join(group_keys) + ").")
        else:
            lines.append("-- PENDIENTE GROUP_END_BREAK: ordene esta consulta por " + ", ".join(group_keys)
                         + " antes del ORDER BY actual para que cada grupo salga junto.")
    return "\n".join(lines) + "\n" + sql + "\n"


def _reports_code_file(unit, model) -> str:
    """Función de Reports que no se pudo convertir: el usuario la corrige aquí (se convierte al compilar)."""

    owner = next((c.name for c in model.columns.values() if c.unit == unit.name), unit.name)
    return "\n".join([
        f"-- {owner}: función de Oracle Reports que no se pudo convertir sola.",
        f"-- Motivo: {unit.stub}.",
        "-- Corríjala aquí con la sintaxis de Reports (:NOMBRE para columnas, parámetros y fórmulas)",
        "-- y vuelva a compilar: este archivo reemplaza a la función del .rdf. Si la deja así,",
        "-- la fórmula devuelve NULL.",
        "",
        model.program_units.get(unit.name, "").strip(),
        "",
    ])


PARAMETER_TYPES_FROM_REPORTS = {"number": "NUMBER", "date": "DATE"}


def _reports_visibility(model, query_names: set[str]) -> dict[str, dict]:
    """Recognize simple Oracle Reports filters that hide rows when values are all zero.

    Only the deepest group and its matching format trigger affect detail visibility;
    parent group filters are handled by hide_empty_groups after the detail rows.
    Complex PL/SQL conditions remain a manual project setting.
    """

    result: dict[str, dict] = {}
    zero = re.compile(r"(?:NVL\s*\(\s*:([A-Z][A-Z0-9_$#]*)\s*,\s*0\s*\)|:([A-Z][A-Z0-9_$#]*))\s*=\s*0", re.I)
    false_if = re.compile(r"\bIF\s+(.+?)\s+THEN\s+RETURN\s*\(?\s*FALSE\s*\)?\s*;", re.I | re.S)
    for query in sorted(query_names):
        groups = [name for name, names in model.groups.items()
                  if any(name_ in model.columns and model.columns[name_].query == query for name_ in names)]
        if not groups:
            continue
        deepest = groups[-1]
        tests: list[list[str]] = []
        for unit, source in model.program_units.items():
            if unit != deepest.lower() + "groupfilter" and not unit.endswith("formattrigger"):
                continue
            match = false_if.search(without_comments(source))
            if match is None:
                continue
            condition = match.group(1)
            names = [((item.group(1) or item.group(2)).upper()) for item in zero.finditer(condition)]
            rest = zero.sub("", condition)
            if not names or re.sub(r"\bAND\b|[\s()]", "", rest, flags=re.I):
                continue
            if any(name not in model.columns or model.columns[name].query != query
                   or (model.columns[name].group or "").upper() != deepest for name in names):
                continue
            if names not in tests:
                tests.append(names)
        if tests:
            result[query] = {"all_any": tests,
                             "hide_empty_groups": len(groups) > 1 or _parent_frame_hides_zeros(model, query)}
    return result


def _parent_frame_hides_zeros(model, query: str) -> bool:
    """Algún grupo padre (por Data Links) se oculta en Reports cuando sus totales valen 0.

    Por ejemplo, los marcos de Q0 y Q1 tienen «if :CS_suma1 = 0 and :CS_suma2 = 0 then return
    (FALSE)». Si sus filas se imprimen como filas de grupo de la tabla de la consulta hija,
    un grupo sin filas visibles tampoco debe imprimirse (hide_empty_groups).
    """

    zero = re.compile(r"(?:NVL\s*\(\s*:[A-Z][A-Z0-9_$#]*\s*,\s*0\s*\)|:[A-Z][A-Z0-9_$#]*)\s*=\s*0", re.I)
    false_if = re.compile(r"\bIF\s+(.+?)\s+THEN\s+RETURN\s*\(?\s*FALSE\s*\)?\s*;", re.I | re.S)
    seen: set[str] = set()
    pending = [query.upper()]
    while pending:
        child = pending.pop()
        for link in model.links:
            if (link.get("childQuery") or "").upper() != child:
                continue
            group = (link.get("parentGroup") or "").upper()
            if group in seen:
                continue
            seen.add(group)
            match = false_if.search(without_comments(getattr(model, "frame_triggers", {}).get(group, "")))
            if match and zero.search(match.group(1)) and not re.sub(
                    r"\bAND\b|[\s()]", "", zero.sub("", match.group(1)), flags=re.I):
                return True
            parent = model.columns.get((link.get("parentColumn") or "").upper())
            if parent is not None:
                pending.append(parent.query.upper())
    return False


def _import_layout_docx(source: Path, root: Path, *, replace: bool, page: str = PAGE_PLACEHOLDER,
                        reports: Path | None = None, name: str | None = None) -> ImportResult:
    diagnostics = Diagnostics(strict=True)
    stem = name or source.stem                 # nombre del proyecto (no cambia con un Word .revision)
    paths = WorkspacePaths.for_name(root, stem)
    prior: dict = {}
    if paths.project.exists():
        try:
            prior = json.loads(paths.project.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError):
            pass
    inherited_xml = paths.generated_dir / f"{stem}.reports.xml"
    model, xml_path = _reports_model(reports or (inherited_xml if inherited_xml.is_file() else None), diagnostics)
    if reports is not None and model is None:
        return ImportResult(diagnostics)
    template = read_layout_template(source, diagnostics, model)
    if template is None:
        return ImportResult(diagnostics)
    existing = files_to_replace(source, root, reports)
    if existing and not replace:
        for path in existing:
            diagnostics.error(
                "GUIDE-002",
                "Ya existe. Para reemplazarlo: en la ventana, «Volver a cargar el Word»; en la línea de comandos, "
                "--replace (antes se guarda una versión del proyecto).",
                location=str(path),
            )
        return ImportResult(diagnostics, paths=paths)
    identifier = _layout_identifier(stem)
    query_names, plan = _project_queries(template, model)
    notes: list[str] = []
    skipped = _skipped_queries(model, query_names) if model is not None else []
    files: dict[str, str] = {}
    code_files: dict[str, str] = {}
    parameter_names: set[str] = set()
    for name in sorted(query_names):
        if model is not None and name in model.queries:
            files[name] = _reports_query_file(name, model, plan, template)
            for bind in re.findall(r":([A-Za-z][A-Za-z0-9_$#]*)", model.queries[name]["sql"]):
                if bind.upper() in model.parameters:
                    parameter_names.add(bind.upper())
        else:
            files[name] = _layout_query_skeleton(name, template.queries.get(name, set()))
    if plan is not None:
        parameter_names |= plan.parameters
        for unit in plan.units:
            if unit.stub:
                code_files[unit.name] = _reports_code_file(unit, model)
        notes += plan.pending
        if plan.externals:
            notes.append("Funciones de la base de datos que usan las fórmulas (deben existir en el parsing schema): "
                         + ", ".join(sorted(plan.externals)) + ".")
    parameter_names |= row_if_parameters(template.layout)
    constants = {}
    plain_document = not template.data_tables and not query_names
    for name in sorted(template.fields):
        if model is not None and name in model.parameters:
            parameter_names.add(name)
        elif plain_document:
            parameter_names.add(name)
        else:
            constants[name] = name
    page_label = page.strip().upper() or PAGE_PLACEHOLDER
    parameters = []
    for name in sorted(parameter_names):
        kind = (PARAMETER_TYPES_FROM_REPORTS.get((model.parameters[name]["datatype"] or "").lower(), "VARCHAR2")
                if model is not None and name in model.parameters else "VARCHAR2")
        item_name = name[2:] if name.startswith("P_") and len(name) > 2 else name
        entry = {"name": name, "item": f"P{page_label}_{item_name}"[:128], "type": kind, "required": False}
        if kind == "DATE":
            entry["format_mask"] = "DD/MM/YYYY"
        if kind == "NUMBER" and model is not None:
            initial = (model.parameters[name].get("initial") or "").strip()
            if re.fullmatch(r"[+-]?\d+", initial):
                entry["default"] = int(initial)
            elif re.fullmatch(r"[+-]?\d+\.\d+", initial):
                entry["default"] = float(initial)
        parameters.append(entry)
    project = {
        "schema": "corporate-layout-project/1.0",
        "report_id": identifier,
        "template": f"../{paths.docx.name}",
        "title": (model.title if model is not None and model.title else None)
                 or re.sub(r"\s+", " ", stem.replace("_", " ")).strip() or "Reporte",
        "file_name": re.sub(r"[^A-Za-z0-9_-]+", "_", stem).strip("_") or "reporte",
        **({"reports_model": f"{paths.docx.stem}.reports.xml"} if model is not None else {}),
        **({"reports_code": prior.get("reports_code") or REPORTS_CODE_DIR}
           if code_files or prior.get("reports_code") else {}),
        "parameters": parameters,
        "queries": {name: f"q_{name.lower()}.sql" for name in sorted(query_names)},
        "constants": constants,
        # El PDF se ve en una pestaña (Ajax Callback + RPT_VISOR): la forma que usan los reportes migrados.
        "disposition": "viewer",
    }
    if model is not None:
        project["visibility"] = _reports_visibility(model, set(template.data_tables))
    if isinstance(prior.get("visibility"), dict):
        project["visibility"] = {name: config for name, config in prior["visibility"].items()
                                 if name in template.data_tables}
    old_parameters = {p.get("name"): p for p in prior.get("parameters", []) if isinstance(p, dict)}
    for parameter in project["parameters"]:
        old = old_parameters.get(parameter["name"])
        if old:
            for key in ("item", "required", "default", "format_mask"):
                if key in old and (key != "default" or parameter["type"] == "NUMBER"):
                    parameter[key] = old[key]
    for key in ("title", "file_name", "package", "disposition", "bottom_anchor"):
        if key in prior:
            project[key] = prior[key]
    if isinstance(prior.get("constants"), dict):
        for name in project["constants"]:
            if name in prior["constants"]:
                project["constants"][name] = prior["constants"][name]
    version = None
    written: list[Path] = []
    xml_copy_source = xml_path
    try:
        code_dir = _reports_code_directory(paths.generated_dir, str(project.get("reports_code") or REPORTS_CODE_DIR))
    except ValueError as exc:
        diagnostics.error("IO-010", str(exc), location=str(paths.project))
        return ImportResult(diagnostics, paths=paths)
    backup: Path | None = None
    saved: dict[Path, Path | None] = {}
    try:
        if existing:
            version = save_version(paths.project_dir, f"antes de volver a cargar el Word {source.name}")
        targets = {paths.docx, paths.project, *existing}
        targets.update(paths.generated_dir / f"q_{name.lower()}.sql" for name in files)
        targets.update(code_dir / f"{name}.sql" for name in code_files)
        if xml_copy_source is not None:
            targets.add(paths.generated_dir / f"{paths.docx.stem}.reports.xml")
        backup, saved = _snapshot_files(targets)
        paths.generated_dir.mkdir(parents=True, exist_ok=True)
        for path in existing:
            if version is not None and xml_copy_source is not None and path.resolve() == xml_copy_source.resolve():
                xml_copy_source = version.file(path.relative_to(paths.project_dir).as_posix())
            path.unlink()
        if not _same_file(paths.docx, source):
            shutil.copyfile(source, paths.docx)
        written.append(paths.docx)
        if xml_copy_source is not None:
            target = paths.generated_dir / f"{paths.docx.stem}.reports.xml"
            if not _same_file(xml_copy_source, target):
                shutil.copyfile(xml_copy_source, target)
            written.append(target)
        for name, content in files.items():
            query_path = paths.generated_dir / f"q_{name.lower()}.sql"
            query_path.write_text(content, encoding="utf-8", newline="\n")
            written.append(query_path)
        for name, content in code_files.items():
            # Las correcciones del usuario se conservan al volver a cargar el Word.
            code_path = code_dir / f"{name}.sql"
            if not code_path.exists():
                code_path.parent.mkdir(parents=True, exist_ok=True)
                code_path.write_text(content, encoding="utf-8", newline="\n")
                written.append(code_path)
        paths.project.write_text(json.dumps(project, ensure_ascii=False, indent=2) + "\n",
                                 encoding="utf-8", newline="\n")
        written.append(paths.project)
    except (OSError, VersionError) as exc:
        if backup is not None:
            try:
                _restore_files(backup, saved)
            except OSError as restore_exc:
                exc = restore_exc
        diagnostics.error("IO-010", f"No se pudo preparar la carpeta del proyecto. {_io_message(exc)}",
                          location=str(paths.project_dir))
        return ImportResult(diagnostics, paths=paths, version=version)
    else:
        if backup is not None:
            shutil.rmtree(backup, ignore_errors=True)
    base = None
    if model is not None and base_version(paths.project_dir) is None:
        # Lo que deja la migración de Oracle Reports queda intacto como versión base (una sola vez).
        # Se guarda lo generado, no lo que hay en disco: una fórmula ya ajustada se conserva al recargar.
        origin = (reports or xml_path or source).name
        migrated = {f"{GENERATED_DIRNAME}/q_{name.lower()}.sql": content for name, content in files.items()
                    if name in model.queries}
        migrated |= {f"{GENERATED_DIRNAME}/{project.get('reports_code') or REPORTS_CODE_DIR}/{name}.sql": content
                     for name, content in code_files.items()}
        try:
            base = save_base(paths.project_dir, f"SQL migrado de Oracle Reports ({origin})", migrated)
        except VersionError as exc:
            diagnostics.warning("IO-012", f"No se guardó la versión base del SQL migrado: {exc}",
                                location=str(paths.project_dir))
    return ImportResult(diagnostics, paths=paths, written=tuple(written), version=version, base=base,
                        notes=tuple(notes), skipped=tuple(skipped))


def migration_sql(project_path: Path) -> dict[str, str] | None:
    """El SQL tal como lo deja la migración desde Oracle Reports: ruta en el proyecto -> texto.

    Se reconstruye con las mismas funciones de la carga (``_reports_query_file`` y
    ``_reports_code_file``), el modelo de Reports guardado en el proyecto y su Word. None si el
    proyecto no se migró de Oracle Reports o su modelo o su Word no se pueden leer.
    """

    from .project import project_template

    project = Path(project_path)
    raw = _read_project(project)
    xml_name = raw.get("reports_model") if raw else None
    if not isinstance(xml_name, str) or not (project.parent / xml_name).is_file():
        return None
    diagnostics = Diagnostics(strict=True)
    model = load_reports_model(project.parent / xml_name, diagnostics)
    template_path = project_template(project, Diagnostics(strict=True))
    template = read_layout_template(template_path, diagnostics, model) if model and template_path else None
    if model is None or template is None:
        return None
    query_names, plan = _project_queries(template, model)
    declared = raw.get("queries") if isinstance(raw.get("queries"), dict) else {}
    files = {f"{GENERATED_DIRNAME}/{declared.get(name) or f'q_{name.lower()}.sql'}":
             _reports_query_file(name, model, plan, template)
             for name in sorted(query_names) if name in model.queries}
    code_dir = raw.get("reports_code") or REPORTS_CODE_DIR
    for unit in plan.units if plan is not None else ():
        if unit.stub:
            files[f"{GENERATED_DIRNAME}/{code_dir}/{unit.name}.sql"] = _reports_code_file(unit, model)
    return files


def ensure_migration_base(project_path: Path) -> Version | None:
    """La versión base de un proyecto migrado; si aún no la tiene, la reconstruye desde su modelo de Reports.

    None si el proyecto no se migró de Oracle Reports (o no se pudo reconstruir).
    """

    existing = base_version(project_path)
    if existing is not None:
        return existing
    contents = migration_sql(project_path)
    if not contents:
        return None
    raw = _read_project(Path(project_path)) or {}
    return save_base(project_path, f"SQL de la migración de Oracle Reports ({raw.get('reports_model')}), "
                                   "reconstruido desde el modelo del proyecto", contents)


def import_docx(
    docx_path: str | Path,
    *,
    projects_root: str | Path | None = None,
    page: str = PAGE_PLACEHOLDER,
    replace: bool = False,
    reports: str | Path | None = None,
    name: str | None = None,
) -> ImportResult:
    """Copia el DOCX a ``proyectos/<nombre>/`` y genera el proyecto inicial.

    El DOCX se valida antes de tocar ningún archivo. Si la carpeta ya tiene
    archivos de una carga anterior, se exige ``replace=True``; entonces antes de
    reemplazarlos se guarda una versión del proyecto (``.versiones``). Con
    ``reports`` (el .rdf o .xml del Oracle Reports original), los marcadores se
    resuelven con su Modelo de Datos y cada consulta se crea con su SQL real.
    """

    source = Path(docx_path).expanduser().resolve()
    root = Path(projects_root or default_projects_root()).expanduser().resolve()
    result = None
    try:
        result = _import_layout_docx(source, root, replace=replace, page=page,
                                     reports=Path(reports) if reports is not None else None, name=name)
        return result
    finally:
        # El XML ya quedó en generado/<nombre>.reports.xml: la conversión temporal sobra. Si hay
        # correcciones propuestas al Word, se conserva para volver a cargar la revisión sin
        # convertir otra vez el .rdf (quien llama la descarta si se rechazan).
        proposals = result is not None and not result.written and any(
            issue.get("fix") for issue in result.diagnostics.marker_issues)
        if not proposals:
            discard_conversion(Path(reports).expanduser() if reports is not None else None)


def format_import(result: ImportResult, page: str) -> str:
    paths = result.paths
    assert paths is not None
    lines = ["PROYECTO PREPARADO DESDE EL DOCX", "=" * 32, "", f"Carpeta: {paths.project_dir}", ""]
    lines += [f"  {path.relative_to(paths.project_dir).as_posix()}" for path in result.written]
    if result.version is not None:
        lines += ["", f"El proyecto anterior quedó guardado en la versión del {result.version.label}."]
    if result.base is not None:
        lines += ["", f"El SQL migrado quedó como versión base ({len(result.base.files)} archivo(s)): "
                      "no se borra y sirve para comparar o volver a lo migrado."]
    if any(path.name.endswith(".reports.xml") for path in result.written):
        lines += ["", "Convertido de Oracle Reports automáticamente: el SQL de cada consulta, las fórmulas,",
                  "los marcadores de posición, los totales y los Data Links que usa el Word."]
        if result.skipped:
            lines += ["", "CONSULTAS DEL MODELO DE DATOS QUE NO SE COPIARON:"]
            lines += [f"  - {note}" for note in result.skipped]
        lines += ["", "PENDIENTE A MANO:"] + ([f"  - {note}" for note in result.notes] or ["  Nada."])
        lines += [
            "",
            "Siguientes pasos:",
            "1. Resuelva los pendientes de arriba, si hay.",
            "2. Revise 'parameters' (Page Item y tipo de cada parámetro de Reports) y el título.",
            "3. Valide y luego compile: la validación vuelve a listar lo que falte.",
        ]
        return "\n".join(lines)
    if result.notes:
        lines += ["", "Pendiente a mano:"]
        lines += [f"  - {note}" for note in result.notes]
    lines += [
        "",
        "Siguientes pasos:",
        "1. En cada generado/q_<consulta>.sql pegue el SQL de la Query del reporte original,",
        "   con alias iguales a las columnas que usa la plantilla.",
        "2. Declare en 'parameters' cada :P_NOMBRE que usen las consultas (Page Item y tipo).",
        "3. Revise 'constants' (valores de los {{FIELD:NOMBRE}} sin consulta) y el título.",
        "4. Valide y luego compile.",
    ]
    return "\n".join(lines)


# ------------------------ ARCHIVOS TEMPORALES ------------------------
STAGING_DIR = re.compile(r"^\..+-[a-z0-9_]{8}$")     # tempfile.mkdtemp(prefix=".<nombre>-") del compilador


@dataclass(frozen=True, slots=True)
class TemporaryItem:
    path: Path
    kind: str          # descripción para el usuario
    size: int          # bytes


def _size(path: Path) -> int:
    try:
        if path.is_file():
            return path.stat().st_size
        return sum(item.stat().st_size for item in path.rglob("*") if item.is_file())
    except OSError:
        return 0


def temporary_files(projects_root: Path | None = None, *, system_temp: Path | None = None) -> list[TemporaryItem]:
    """Archivos que la herramienta deja y se pueden borrar sin perder ningún proyecto.

    - ``proyectos/_temporal/``: conversiones de rwconverter (.rdf -> .xml) que quedaron
      a medias (el XML útil ya está en ``generado/<nombre>.reports.xml``).
    - ``*.bak``: copias que dejaban versiones anteriores de la herramienta al recargar un DOCX.
    - Carpetas ``.<nombre>-xxxxxxxx`` que deja una compilación interrumpida, o una versión
      que no se terminó de guardar (``.versiones/.nueva-xxxxxxxx``).

    Las versiones del proyecto (``.versiones/<fecha>``) no son temporales y no se listan.
    - ``%TEMP%/reports-xml-*``: conversiones de versiones anteriores de la herramienta.
    """

    import tempfile

    root = Path(projects_root or default_projects_root())
    temp_dir = TEMP_DIR if projects_root is None else root / TEMP_DIR.name
    found: list[TemporaryItem] = []
    if temp_dir.is_dir():
        for path in sorted(temp_dir.rglob("*.xml")):
            found.append(TemporaryItem(path.parent if path.parent != temp_dir else path,
                                       "conversión temporal de rwconverter", _size(path)))
    if root.is_dir():
        for path in sorted(root.rglob("*")):
            if temp_dir in path.parents or path == temp_dir:
                continue
            if VERSIONS_DIRNAME in path.relative_to(root).parts:
                if path.is_dir() and path.parent.name == VERSIONS_DIRNAME and STAGING_DIR.match(path.name):
                    found.append(TemporaryItem(path, "versión que no se terminó de guardar", _size(path)))
                continue
            if path.is_file() and path.suffix.lower() == ".bak":
                found.append(TemporaryItem(path, "copia .bak de una versión anterior de la herramienta", _size(path)))
            elif path.is_dir() and STAGING_DIR.match(path.name):
                found.append(TemporaryItem(path, "carpeta de una compilación interrumpida", _size(path)))
    legacy = Path(system_temp or tempfile.gettempdir())
    if legacy.is_dir():
        for path in sorted(legacy.glob(f"{LEGACY_TEMP_PREFIX}*")):
            if path.is_dir():
                found.append(TemporaryItem(path, "conversión de rwconverter de una versión anterior (en %TEMP%)",
                                           _size(path)))
    unique = {item.path: item for item in found}               # una carpeta con varios .xml: una sola vez
    return list(unique.values())


def remove_temporary(items: list[TemporaryItem]) -> list[str]:
    """Borra los temporales indicados; devuelve los errores (vacío si todo se borró)."""

    errors = []
    for item in items:
        try:
            if item.path.is_dir():
                shutil.rmtree(item.path)
            elif item.path.exists():
                item.path.unlink()
        except OSError as exc:
            errors.append(f"{item.path}: {exc}")
    return errors


def format_size(size: int) -> str:
    for unit in ("bytes", "KB", "MB"):
        if size < 1024 or unit == "MB":
            return f"{size} {unit}" if unit == "bytes" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size} bytes"


# ------------------------ ACTUALIZACIÓN DEL WORD ------------------------
@dataclass(slots=True)
class DocxUpdate:
    diagnostics: Diagnostics
    docx: Path | None = None
    version: Version | None = None          # el proyecto antes de actualizar el Word
    added_queries: list[str] = field(default_factory=list)      # q_*.sql nuevos
    added_parameters: list[str] = field(default_factory=list)   # Page Items nuevos
    added_constants: list[str] = field(default_factory=list)
    unused_queries: list[str] = field(default_factory=list)     # el Word ya no las usa (se conservan)
    qualified_tables: list[str] = field(default_factory=list)   # tablas nuevas con el esquema/DB link del resto
    code_files: list[Path] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def update_docx(project_path: Path, docx_path: Path) -> DocxUpdate:
    """Reemplaza solo la plantilla Word del proyecto, conservando todo lo ajustado a mano.

    No toca el .report.json (Page Items, título, constantes...), los q_*.sql ni
    generado/codigo_reports. Si el Word nuevo usa datos que el proyecto aún no
    tenía, agrega lo que falte: las consultas nuevas (con el SQL de Reports y, en
    sus tablas, el mismo esquema/DB link que ya usa el resto del proyecto), los
    parámetros nuevos como Page Items de la misma página y las constantes.
    """

    from .layout_compiler import is_layout_project
    from .sources import project_tables, set_table_source

    diagnostics = Diagnostics(strict=True)
    project = Path(project_path)
    source = Path(docx_path).expanduser().resolve()
    result = DocxUpdate(diagnostics)
    try:
        raw = json.loads(project.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as exc:
        diagnostics.error("IO-011", f"No se pudo leer el proyecto. {_io_message(exc)}", location=str(project))
        return result
    target = (project.parent / str(raw.get("template") or "")).resolve()
    if not raw.get("template") or target.suffix.lower() != ".docx":
        diagnostics.error("IO-011", "El proyecto no indica su plantilla .docx ('template').", location=str(project))
        return result
    if not source.is_file() or source.suffix.lower() != ".docx":
        diagnostics.error("IO-011", "Elija un archivo .docx.", location=str(source))
        return result
    if not is_layout_project(project):
        diagnostics.error("LAYOUT-PROJECT-001", "El proyecto no es del modo layout: el modo simple se retiró.",
                          location=str(project), suggestion="Vuelva a cargar el Word: se crea como proyecto layout.")
        return result
    model = None
    try:
        code_dir = _reports_code_directory(project.parent, str(raw.get("reports_code") or REPORTS_CODE_DIR))
    except ValueError as exc:
        diagnostics.error("IO-011", str(exc), location=str(project))
        return result
    if raw.get("reports_model"):
        model = load_reports_model(project.parent / str(raw["reports_model"]), diagnostics)
        if model is None:
            return result
        try:
            for unit in sorted(code_dir.glob("*.sql")) if code_dir.is_dir() else []:
                model.program_units[unit.stem.lower()] = unit.read_text(encoding="utf-8-sig")
        except OSError as exc:
            diagnostics.error("IO-011", f"No se pudo leer el código de Reports. {_io_message(exc)}",
                              location=str(code_dir))
            return result
        from .reports_names import attach

        attach(model, raw, diagnostics, calculations=[
            key for section in ("calculated", "totals") if isinstance(raw.get(section), dict) for key in raw[section]])
    template = read_layout_template(source, diagnostics, model)
    if template is None or diagnostics.has_errors:
        return result                      # el Word nuevo tiene errores: no se toca nada

    # Lo que el Word nuevo necesita y el proyecto no tiene.
    files: dict[str, str] = {}
    code_files: dict[str, str] = {}
    queries = dict(raw.get("queries") or {})
    needed, plan = _project_queries(template, model)
    parameter_names: set[str] = set(plan.parameters) if plan is not None else set()
    for name in sorted(needed - set(queries)):
        if model is not None and name in model.queries:
            files[name] = _reports_query_file(name, model, plan, template)
            parameter_names |= {bind.upper() for bind in re.findall(r":([A-Za-z][A-Za-z0-9_$#]*)",
                                                                   model.queries[name]["sql"])
                                if bind.upper() in model.parameters}
        else:
            # Las columnas que ya son cálculos del proyecto no van al SELECT.
            calculated = {str(key).split(".", 1)[-1].upper() for section in ("calculated", "totals")
                          for key in (raw.get(section) or {}) if str(key).upper().startswith(f"{name}.")}
            files[name] = _layout_query_skeleton(name, template.queries.get(name, set()) - calculated)
    result.unused_queries = sorted(set(queries) - needed)
    if plan is not None:
        for unit in plan.units:
            if unit.stub and not (code_dir / f"{unit.name}.sql").exists():
                code_files[unit.name] = _reports_code_file(unit, model)
        result.notes += plan.pending
    constants = dict(raw.get("constants") or {})
    for name in sorted(template.fields):
        if model is not None and name in model.parameters:
            parameter_names.add(name)
        elif name not in constants:
            constants[name] = name
            result.added_constants.append(name)
    parameter_names |= row_if_parameters(template.layout)
    declared = {str(entry.get("name", "")).upper() for entry in raw.get("parameters") or []
                if isinstance(entry, dict)}
    page = current_page(project) or PAGE_PLACEHOLDER
    parameters = list(raw.get("parameters") or [])
    for name in sorted(parameter_names - declared):
        kind = (PARAMETER_TYPES_FROM_REPORTS.get((model.parameters[name]["datatype"] or "").lower(), "VARCHAR2")
                if model is not None and name in model.parameters else "VARCHAR2")
        item = name[2:] if name.startswith("P_") and len(name) > 2 else name
        entry = {"name": name, "item": f"P{page}_{item}"[:128], "type": kind, "required": False}
        if kind == "DATE":
            entry["format_mask"] = "DD/MM/YYYY"
        parameters.append(entry)
        result.added_parameters.append(entry["item"])
    for name in files:
        queries[name] = f"q_{name.lower()}.sql"
    raw["queries"] = dict(sorted(queries.items()))
    raw["parameters"] = parameters
    raw["constants"] = constants
    if code_files:
        raw.setdefault("reports_code", REPORTS_CODE_DIR)

    # Esquema/DB link que ya usa cada tabla en el resto del proyecto (antes de agregar las consultas nuevas).
    known_forms = {table.table: table.forms for table in project_tables(project)} if files else {}

    replaces_word = target.exists() and not _same_file(target, source)
    changes_project = bool(files or code_files or result.added_parameters or result.added_constants)
    backup: Path | None = None
    saved: dict[Path, Path | None] = {}
    temporary: Path | None = None
    try:
        if replaces_word or changes_project:
            result.version = save_version(project, f"antes de actualizar el Word con {source.name}")
        targets = {target, project}
        targets.update(project.parent / f"q_{name.lower()}.sql" for name in files)
        targets.update(code_dir / f"{name}.sql" for name in code_files)
        backup, saved = _snapshot_files(targets)
        if replaces_word:
            temporary = target.with_name(f".{target.name}.nuevo")
            shutil.copyfile(source, temporary)
            os.replace(temporary, target)
        if not target.exists():
            shutil.copyfile(source, target)
        for name, content in files.items():
            path = project.parent / f"q_{name.lower()}.sql"
            if not path.exists():
                path.write_text(content, encoding="utf-8", newline="\n")
            result.added_queries.append(path.name)
        for name, content in code_files.items():
            path = code_dir / f"{name}.sql"
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(content, encoding="utf-8", newline="\n")
            result.code_files.append(path)
        if files or result.added_parameters or result.added_constants or code_files:
            project.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    except (OSError, VersionError) as exc:
        if temporary is not None:
            try:
                temporary.unlink(missing_ok=True)
            except OSError:
                pass
        if backup is not None:
            try:
                _restore_files(backup, saved)
            except OSError as restore_exc:
                exc = restore_exc
        result.added_queries.clear()
        result.added_parameters.clear()
        result.added_constants.clear()
        result.code_files.clear()
        diagnostics.error("IO-010", f"No se pudo actualizar el proyecto. {_io_message(exc)}", location=str(project.parent))
        return result
    else:
        if backup is not None:
            shutil.rmtree(backup, ignore_errors=True)
    result.docx = target

    # Tablas de las consultas nuevas: el mismo origen que ya tienen en el resto del proyecto, si es uno solo.
    for table, forms in sorted(known_forms.items()):
        qualified_forms = {form.upper() for form in forms if form.upper() != table}
        if len(qualified_forms) == 1 and len(forms) == 1:
            match = re.fullmatch(r"(?:([^.@]+)\.)?[^.@]+(?:@(.+))?", qualified_forms.pop())
            if match and set_table_source(project, [table], match.group(1) or "", match.group(2) or "").files:
                result.qualified_tables.append(table)
    return result


def sync_project(project_path: Path) -> DocxUpdate:
    """Agrega al proyecto lo que pide su propio Word y aún no tiene (consultas, constantes, Page Items).

    Es «Actualizar Word» con el mismo Word: no reemplaza la plantilla ni cambia lo ya ajustado.
    """

    project = Path(project_path)
    try:
        raw = json.loads(project.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as exc:
        result = DocxUpdate(Diagnostics(strict=True))
        result.diagnostics.error("IO-011", f"No se pudo leer el proyecto. {_io_message(exc)}", location=str(project))
        return result
    template = project.parent / str(raw.get("template") or "")
    if not raw.get("template") or not template.is_file():
        result = DocxUpdate(Diagnostics(strict=True))
        result.diagnostics.error("IO-011", f"No se encontró el Word del proyecto ({template.name or 'sin «template»'}).",
                                 location=str(template),
                                 suggestion="Vuelva a ponerlo en la carpeta del proyecto con el mismo nombre, o "
                                            "restaure una versión.")
        return result
    return update_docx(project, template)


def format_update(result: DocxUpdate) -> list[str]:
    lines = ["WORD ACTUALIZADO", "=" * 16, f"Plantilla: {result.docx}"]
    if result.version is not None:
        lines.append(f"El proyecto anterior quedó guardado en la versión del {result.version.label}.")
    lines.append("Se conservaron el .report.json (Page Items, título...), los q_*.sql y generado/codigo_reports.")
    if result.added_queries:
        lines += ["", "Consultas nuevas que usa el Word (con el SQL de Oracle Reports):",
                  *(f"  generado/{name}" for name in result.added_queries)]
    if result.qualified_tables:
        lines += ["  Con el mismo esquema/DB link que ya tenían en el proyecto: " + ", ".join(result.qualified_tables)]
    if result.added_queries:
        lines.append("  Revise el origen de sus tablas en la pestaña Proyecto › Tablas y funciones (o con «origenes tablas»).")
    if result.added_parameters:
        lines += ["", "Page Items nuevos (créelos en APEX):", *(f"  {item}" for item in result.added_parameters)]
    if result.added_constants:
        lines += ["", "Constantes nuevas en el .report.json (revise su valor):",
                  *(f"  {name}" for name in result.added_constants)]
    if result.code_files:
        lines += ["", "Fórmulas que no se pudieron convertir (corríjalas aquí):",
                  *(f"  {path}" for path in result.code_files)]
    if result.unused_queries:
        lines += ["", "Consultas que el Word ya no usa (se conservan; puede quitarlas del .report.json):",
                  *(f"  {name}" for name in result.unused_queries)]
    if not (result.added_queries or result.added_parameters or result.added_constants or result.code_files):
        lines += ["", "El Word nuevo no necesita datos nuevos: solo cambió la plantilla."]
    return lines + ["", "Siguiente: pulse Compilar y vuelva a ejecutar el package del reporte en la base.", "", ""]
