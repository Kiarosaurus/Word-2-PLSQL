"""Proyecto y compilación del modo layout (varias tablas, motor PDF en PL/SQL).

Archivo de proyecto ``<nombre>.report.json`` con ``schema`` igual a
``corporate-layout-project/1.0``::

    {
      "schema": "corporate-layout-project/1.0",
      "report_id": "CUENTA_ACADEMICA",
      "template": "../cuenta_academica.docx",
      "title": "Estado de cuenta del alumno",
      "file_name": "cuenta_academica",
      "parameters": [{"name": "P_COD_ALUMNO", "item": "P71_COD_ALUMNO",
                      "type": "VARCHAR2", "required": true}],
      "queries": {"ALUMNO": "q_alumno.sql", "CUOTAS": "q_cuotas.sql"},
      "constants": {"SISTEMA": "ACADEMIA DEMO"}
    }

Si el reporte viene de Oracle Reports, ``reports_model`` apunta al XML de su
Modelo de Datos y ``reports_code`` (opcional) a una carpeta con funciones de
Reports corregidas a mano (``<función>.sql``), que reemplazan a las del XML.

Cada consulta es un archivo .sql propio (como una Query del Data Model de
Oracle Reports) y usa los parámetros como binds (``:P_COD_ALUMNO``).

``calculated`` y ``totals`` declaran los cálculos del proyecto (columnas calculadas, datos del
reporte y totales con nombre): ver ``calculations.py``.
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from pathlib import Path
import json
import re
import shutil
import tempfile
from typing import Any

from . import __version__, border_overrides, calculations
from .diagnostics import Diagnostics
from .messages import explain_error, explain_oserror
from .emitter import COMPILER_NAME, canonical_json, oracle_expression, write_text
from .layout_reader import LayoutTemplate, read_layout_template
from .reports_convert import ReportsPlan, can_hide, plan_conversion, with_break_order, without_comments
from . import reports_names
from .reports_model import load_reports_model, reports_xml
from .project import (
    ITEM_PATTERN,
    RESERVED_BIND_NAMES,
    SKELETON_HINT,
    _load_json,
    _safe_relative_file,
    project_root,
    read_sql,
    skeleton_sql,
)


LAYOUT_SCHEMA = "corporate-layout-project/1.0"
# Lo que el Word pide y el proyecto no tiene: lo agrega update_docx con el mismo Word.
SYNC_HINT = ("Agréguelo con «Agregar al proyecto lo que pide el Word» en la ventana, o con "
             "apex-report-compiler sincronizar --project …: crea {what}.")
IDENT = re.compile(r"^[A-Z][A-Z0-9_$#]{0,29}$")
PARAMETER_TYPES = {"VARCHAR2", "NUMBER", "DATE"}
_MISSING = object()
ALLOWED_KEYS = {"schema", "report_id", "template", "title", "file_name", "package", "parameters", "queries", "constants", "visibility", "show_empty_tables",
                "reports_model", "reports_code", "disposition", "bottom_anchor", "local_objects", "calculated", "totals", "sql_names",
                "explicit", "reviewed_triggers", "custom_queries", "disabled_queries", "preview_fields",
                "border_overrides"}
# Cómo entrega APEX el PDF: attachment = se descarga con su nombre; inline = se abre en el navegador
# (Chrome guarda entonces «wwv_flow.accept» en vez del nombre, porque la página vino de un submit);
# viewer = se abre en una pestaña desde RPT_VISOR (ORDS), con su nombre, y se borra al cerrarla.
DISPOSITIONS = ("attachment", "inline", "viewer")
LAYOUT_ARTIFACTS = ("layout.json", "validation.json", "apex_process.sql")
BUTTON_FILE = "apex_button.js"            # JavaScript del botón VER (solo en el modo viewer), junto al proceso


@dataclass(slots=True)
class LayoutProject:
    path: Path
    report_id: str
    template_path: Path
    title: str
    file_name: str
    package: str
    parameters: list[dict[str, Any]]
    queries: dict[str, dict[str, Any]]           # nombre -> {file, path, sql, binds}
    constants: dict[str, str] = field(default_factory=dict)
    visibility: dict[str, dict[str, Any]] = field(default_factory=dict)
    reports: ReportsPlan | None = None           # código convertido de Oracle Reports
    disposition: str = "attachment"

    @property
    def package_file(self) -> str:
        return f"{self.package.lower()}.sql"


def is_layout_project(path: Path) -> bool:
    try:
        return f'"{LAYOUT_SCHEMA}"' in Path(path).read_text(encoding="utf-8-sig")[:2000]
    except (OSError, UnicodeError):
        return False


def _ident(value: object, label: str, diagnostics: Diagnostics, code: str) -> str | None:
    text = str(value or "").strip().upper()
    if not IDENT.fullmatch(text):
        diagnostics.error(code, f"{label} no es un identificador válido: {value!r}.")
        return None
    return text


def load_layout_project(path: Path, diagnostics: Diagnostics) -> tuple[LayoutProject | None, LayoutTemplate | None]:
    raw = _load_json(path, diagnostics)
    if raw is None:
        return None, None
    if raw.get("schema") != LAYOUT_SCHEMA:
        diagnostics.error("LAYOUT-PROJECT-001", f"'schema' debe ser {LAYOUT_SCHEMA}.",
                          suggestion="Si el proyecto es del antiguo modo simple (ya retirado), vuelva a cargar su Word: "
                                     "se crea como proyecto layout.")
        return None, None
    for key in sorted(set(raw) - ALLOWED_KEYS):
        diagnostics.error("LAYOUT-PROJECT-002", f"Propiedad desconocida: {key}.")
    if "explicit" in raw and not isinstance(raw["explicit"], bool):
        diagnostics.error("LAYOUT-PROJECT-071", "'explicit' debe ser true o false.",
                          suggestion='Con "explicit": true, las filas de tabla deducidas sin marca son errores.')
    root = project_root(path)
    report_id = _ident(raw.get("report_id"), "report_id", diagnostics, "LAYOUT-PROJECT-003")
    template_path = _safe_relative_file(path.parent, raw.get("template"), label="la plantilla",
                                        diagnostics=diagnostics, root=root)
    model = None
    if raw.get("reports_model"):
        # Modelo de Datos de Oracle Reports (XML de rwconverter): resuelve {{COLUMN:F_115}} etc.
        model_path = _safe_relative_file(path.parent, raw.get("reports_model"), label="el modelo de Reports",
                                         diagnostics=diagnostics, root=root)
        xml_path = reports_xml(model_path, diagnostics) if model_path is not None else None
        model = load_reports_model(xml_path, diagnostics) if xml_path is not None else None
    if model is not None and raw.get("reports_code"):
        # Funciones de Reports corregidas a mano: reemplazan a las del .rdf.
        code_dir = (path.parent / str(raw["reports_code"])).resolve()
        try:
            code_dir.relative_to(root.resolve())
        except ValueError:
            diagnostics.error("PROJECT-005", "El código de Reports debe estar dentro de la carpeta del proyecto.",
                              location=str(raw["reports_code"]))
            code_dir = None
        if code_dir is not None and code_dir.is_dir():
            from .sources import function_spans

            for unit in sorted(code_dir.glob("*.sql")):
                try:
                    unit.resolve().relative_to(root.resolve())
                except ValueError:
                    diagnostics.error("PROJECT-005", "El código de Reports debe estar dentro de la carpeta del proyecto.",
                                      location=str(unit))
                    continue
                name = unit.stem.lower()
                try:
                    override = unit.read_text(encoding="utf-8-sig")
                except (OSError, UnicodeError) as exc:
                    diagnostics.error("FILE-020", f"No se pudo leer el código de Reports. {explain_error(exc, unit)}",
                                      location=str(unit))
                    continue
                original = model.program_units.get(name, "")
                qualified_before = {span.function for span in function_spans(original) if "." in span.text}
                bare_after = {span.function for span in function_spans(override) if "." not in span.text}
                for function in sorted(qualified_before & bare_after):
                    diagnostics.warning(
                        "LAYOUT-REPORTS-016",
                        f"La función {function} tenía prefijo de paquete o esquema en el RDF y aparece "
                        f"sin él en {unit.name}. Verifique si se perdió al editar su DB link.",
                        location=str(unit),
                    )
                model.program_units[name] = override
    # Nombres del SQL de fórmulas, totales y columnas renombradas («Word › Ver nombres del SQL»).
    reports_names.attach(model, raw, diagnostics, calculations=[
        key for section in ("calculated", "totals") if isinstance(raw.get(section), dict) for key in raw[section]])
    title = raw.get("title")
    if not isinstance(title, str) or not title.strip() or len(title.encode("utf-8")) > 255:
        diagnostics.error("LAYOUT-PROJECT-004", "'title' es obligatorio y admite hasta 255 bytes UTF-8.")
        title = ""
    file_name = raw.get("file_name") or (report_id or "reporte").lower()
    if not isinstance(file_name, str) or not re.fullmatch(r"[A-Za-z0-9_-]{1,180}", file_name):
        diagnostics.error("LAYOUT-PROJECT-005", "'file_name' admite letras, números, _ o -, hasta 180.")
    disposition = raw.get("disposition") or "attachment"
    if disposition not in DISPOSITIONS:
        diagnostics.error("LAYOUT-PROJECT-007", "'disposition' debe ser \"attachment\" (descargar el PDF), "
                          "\"inline\" (abrirlo en el navegador) o \"viewer\" (verlo en una pestaña "
                          "con RPT_VISOR, sin descargarlo).")
    package = _ident(raw.get("package") or f"RPT_{report_id or 'REPORTE'}"[:30], "package", diagnostics,
                     "LAYOUT-PROJECT-006")

    parameters: list[dict[str, Any]] = []
    raw_parameters = raw.get("parameters") or []
    if not isinstance(raw_parameters, list):
        diagnostics.error("LAYOUT-PROJECT-010", "'parameters' debe ser un array.")
        raw_parameters = []
    for index, entry in enumerate(raw_parameters, start=1):
        if not isinstance(entry, dict):
            diagnostics.error("LAYOUT-PROJECT-011", f"parameters[{index}] debe ser un objeto.")
            continue
        name = _ident(entry.get("name"), f"parameters[{index}].name", diagnostics, "LAYOUT-PROJECT-012")
        if name in RESERVED_BIND_NAMES:
            diagnostics.error("LAYOUT-PROJECT-013", f"{name} es un nombre reservado de APEX.")
        item = str(entry.get("item") or "").strip().upper()
        if not ITEM_PATTERN.fullmatch(item):
            diagnostics.error("LAYOUT-PROJECT-014", f"parameters[{index}].item no es un Page Item válido: {item!r}.")
        kind = str(entry.get("type") or "VARCHAR2").strip().upper()
        if kind not in PARAMETER_TYPES:
            diagnostics.error("LAYOUT-PROJECT-015", f"Tipo no admitido en parameters[{index}]: {kind}.")
        mask = entry.get("format_mask")
        if kind == "DATE" and not mask:
            diagnostics.error("LAYOUT-PROJECT-016", f"parameters[{index}] es DATE y requiere format_mask.")
        if name:
            default = entry.get("default", _MISSING)
            default_source = "project"
            if default is None:
                default = _MISSING
            if default is _MISSING and model is not None and name in model.parameters:
                initial = model.parameters[name].get("initial")
                # &date y otras sustituciones pertenecen al runtime de Reports;
                # convertirlas en texto fijo cambiaría su significado.
                if initial is not None and str(initial).strip() and not str(initial).strip().startswith("&"):
                    default = str(initial).strip()
                    default_source = "rdf"
            if default is not _MISSING and kind == "NUMBER":
                if default_source == "rdf" and re.fullmatch(r"[+-]?\d+", str(default)):
                    default = int(str(default))
                elif default_source == "rdf" and re.fullmatch(r"[+-]?\d+\.\d+", str(default)):
                    default = float(str(default))
                elif isinstance(default, bool) or not isinstance(default, (int, float)):
                    if default_source == "project":
                        diagnostics.error("LAYOUT-PROJECT-017", f"parameters[{index}].default debe ser numérico.")
                    default = _MISSING
            elif default is not _MISSING and kind in {"VARCHAR2", "DATE"} and not isinstance(default, str):
                if default_source == "project":
                    diagnostics.error("LAYOUT-PROJECT-017", f"parameters[{index}].default debe ser texto para {kind}.")
                default = _MISSING
            parameters.append({"name": name, "item": item, "type": kind, "format_mask": mask,
                               "required": bool(entry.get("required", False)),
                               **({"default": default, "default_source": default_source}
                                  if default is not _MISSING else {})})
    parameter_names = {entry["name"] for entry in parameters}

    queries: dict[str, dict[str, Any]] = {}
    raw_queries = raw.get("queries") or {}
    if not isinstance(raw_queries, dict):
        diagnostics.error("LAYOUT-PROJECT-020", "'queries' debe ser un objeto.")
        raw_queries = {}
    for raw_name, file in raw_queries.items():
        name = _ident(raw_name, f"La consulta {raw_name!r}", diagnostics, "LAYOUT-PROJECT-021")
        if name == calculations.REPORT_SCOPE:
            diagnostics.error("LAYOUT-CALC-018", f"Una consulta no puede llamarse {name}: REPORTE.NOMBRE es un dato "
                              "calculado una sola vez para todo el reporte.", suggestion="Cambie el nombre de la consulta.")
            name = None
        query_path = _safe_relative_file(path.parent, file, label=f"la consulta {raw_name}",
                                         diagnostics=diagnostics, root=root)
        if name is None or query_path is None:
            continue
        query_diagnostics = Diagnostics(strict=diagnostics.strict)
        sql, binds = read_sql(query_path, query_diagnostics)
        for item in query_diagnostics.items:
            location = f"{file}" + (f" — {item.location}" if item.location else "")
            (diagnostics.error if item.severity == "ERROR" else diagnostics.warning)(
                item.code, item.message, location=location, origin={"file": file})
        for bind in binds:
            if model is not None and bind not in model.parameters and bind in model.columns \
                    and model.columns[bind].query != name:
                continue                  # :COLUMNA de otro grupo de Reports: la toma el motor de la fila padre
            if bind not in parameter_names:
                origin = model.columns.get(bind) if model is not None else None
                diagnostics.error(
                    "LAYOUT-PROJECT-022",
                    f"La consulta {name} usa :{bind}, que no está declarado en 'parameters'.",
                    location=str(file),
                    suggestion=(f"En Reports, :{bind} es la columna {origin.name} de la consulta {origin.query} "
                                "(un Data Link o una referencia a otro grupo). Reemplácela por un parámetro "
                                "o únala con un JOIN en esta consulta.") if origin else None,
                )
        if model is not None and name in model.queries and model.break_order.get(name):
            # Grupos de ruptura del RDF: Reports los ordena por sus columnas antes del ORDER BY.
            columns = [str(column or "").upper() for column in model.queries[name]["columns"]]
            positions = [(columns.index(column) + 1, desc) for column, desc in model.break_order[name]
                         if column in columns]
            sql = with_break_order(sql, positions)
        if skeleton_sql(sql):
            diagnostics.warning(
                "LAYOUT-PROJECT-110",
                f"{file} todavía es el esqueleto que crea la carga del Word (from tabla_origen): el package "
                "consultaría una tabla que no existe.",
                location=str(file), suggestion=SKELETON_HINT, origin={"file": str(file)})
        queries[name] = {"file": str(file), "path": query_path, "sql": sql, "binds": list(binds)}
        if model is not None and name in model.queries:
            # Reports nombra columnas que el SQL no nombra igual (NRO_SOL1, expresiones sin alias):
            # el motor usa estos nombres por posición; las columnas agregadas al final conservan su alias.
            queries[name]["columns"] = model.queries[name]["columns"]
            if model.row_visibility.get(name):
                queries[name]["rf"] = [{key: rule[key] for key in ("s", "op", "v", "trunc")}
                                       for rule in model.row_visibility[name]]

    constants: dict[str, str] = {}
    raw_constants = raw.get("constants") or {}
    if not isinstance(raw_constants, dict):
        diagnostics.error("LAYOUT-PROJECT-030", "'constants' debe ser un objeto.")
        raw_constants = {}
    for raw_name, value in raw_constants.items():
        name = _ident(raw_name, f"La constante {raw_name!r}", diagnostics, "LAYOUT-PROJECT-031")
        if name in {"REPORT_TITLE", "APP_USER", "GENERATED_AT", "PAGE", "PAGES"} or name in parameter_names:
            diagnostics.error("LAYOUT-PROJECT-032", f"La constante {name} usa un nombre reservado o de parámetro.")
        elif name:
            constants[name] = str(value)      # el valor provisional y las que sobran se avisan con la plantilla

    template = None
    reports_plan = None
    if template_path is not None:
        # Diagnóstico propio: los errores del proyecto no deben ocultar los de la plantilla.
        template_diagnostics = Diagnostics(strict=diagnostics.strict)
        template = read_layout_template(template_path, template_diagnostics, model,
                                        explicit=raw.get("explicit") is True)
        for item in template_diagnostics.items:
            (diagnostics.error if item.severity == "ERROR" else diagnostics.warning)(
                item.code, item.message, location=item.location, suggestion=item.suggestion, origin=item.origin)
        diagnostics.marker_issues.extend(template_diagnostics.marker_issues)
        diagnostics.group_levels = template_diagnostics.group_levels
        if template is not None and raw.get("border_overrides") is not None:
            # Bordes elegidos en la Vista previa (modo «Bordes») para las tablas de datos.
            entries = border_overrides.parse(raw["border_overrides"], lambda message: diagnostics.warning(
                "LAYOUT-BORDER-004", message, location=str(path),
                suggestion="Corríjalo o vuelva a elegir el borde en la Vista previa (modo «Bordes»)."))
            border_overrides.apply(entries, template.origins, lambda message, origin: diagnostics.warning(
                "LAYOUT-BORDER-003", message, origin=origin,
                suggestion="Elija de nuevo el borde en la Vista previa (modo «Bordes»); el ajuste viejo se "
                           "quita con «Como en el Word» o editando border_overrides en el .report.json."))
    visibility: dict[str, dict[str, Any]] = {}
    raw_visibility = raw.get("visibility") or {}
    if not isinstance(raw_visibility, dict):
        diagnostics.error("LAYOUT-PROJECT-050", "'visibility' debe ser un objeto por consulta.")
        raw_visibility = {}
    for raw_query, config in raw_visibility.items():
        query = str(raw_query).upper()
        if model is None:
            diagnostics.error("LAYOUT-PROJECT-050", "'visibility' requiere reports_model para calcular sus columnas.")
            break
        groups = config.get("all_any") if isinstance(config, dict) else None
        if query not in queries or not isinstance(groups, list) or not groups or any(
                not isinstance(group, list) or not group for group in groups):
            diagnostics.error("LAYOUT-PROJECT-050", f"visibility.{raw_query} requiere all_any con grupos de columnas.")
            continue
        normalized: list[list[str]] = []
        for group in groups:
            names = [str(name).upper() for name in group]
            for name in names:
                if not IDENT.fullmatch(name) or (model is not None and
                    (name not in model.columns or model.columns[name].query != query)):
                    diagnostics.error("LAYOUT-PROJECT-051", f"visibility.{raw_query}: columna desconocida {name}.")
            normalized.append(names)
        visibility[query] = {"all_any": normalized, "hide_empty_groups": bool(config.get("hide_empty_groups", False))}
        if template is not None:
            tables = [block for block in template.layout["body"] if block.get("k") == "D" and block.get("q") == query]
            if not tables:
                diagnostics.error("LAYOUT-PROJECT-052", f"visibility.{raw_query} no tiene tabla de datos.")
            for block in tables:
                block["vis"] = [rule for rule in block.get("vis", []) if rule not in normalized] + normalized
                if visibility[query]["hide_empty_groups"]:
                    block["vg"] = True
    show_empty_tables = raw.get("show_empty_tables") or []
    if not isinstance(show_empty_tables, list) or any(not isinstance(name, str) for name in show_empty_tables):
        diagnostics.error("LAYOUT-PROJECT-053", "'show_empty_tables' debe ser una lista de consultas.")
    elif template is not None:
        for raw_query in show_empty_tables:
            query = raw_query.strip().upper()
            tables = [block for block in template.layout["body"] if block.get("k") == "D" and block.get("q") == query]
            if not tables:
                diagnostics.error("LAYOUT-PROJECT-054", f"show_empty_tables: {raw_query} no tiene tabla de datos.")
            for block in tables:
                block.pop("he", None)
    plan_model, calcs, accepted = model, [], set()
    if calculations.has_declarations(raw):
        calcs = calculations.read_calculations(raw, path.parent, root, diagnostics)
        context = calculations.CalcContext(
            queries={name: calculations.select_columns(query["sql"]) for name, query in queries.items()},
            parameters={entry["name"]: entry["type"] for entry in parameters},
            constants=set(constants), order=list(queries))
        plan_model, accepted = calculations.add_to_model(model, calcs, context, diagnostics)
    if template is not None:
        _report_scope(template, queries, calcs, accepted, diagnostics)
    if template is not None and plan_model is not None:
        used = {c for columns in template.queries.values() for c in columns}
        used.update(name for config in visibility.values() for group in config["all_any"] for name in group)
        used.update(rule["s"] for rules in plan_model.group_visibility.values() for rule in rules)
        used.update(rule["s"] for rules in plan_model.row_visibility.values() for rule in rules)
        reports_plan = plan_conversion(plan_model, used)
        calculations.adjust_plan(reports_plan, calcs, accepted)
        for calc in calcs:
            if calc.name in accepted and calc.name not in used and not any(
                    calc.name in unit_reads for unit_reads in _calc_reads(calcs)):
                diagnostics.warning("LAYOUT-CALC-020", f"{calc.key} no se usa en el Word ni en otro cálculo.",
                                    location=calc.file or f"totals.{calc.key}",
                                    suggestion=f"Insértelo en el Word ({{{{FIELD:{calc.key}}}}} o, en una tabla de "
                                               f"{calc.owner}, {{{{COLUMN:{calc.key}}}}}) o quítelo.")
        _check_reports_plan(reports_plan, template, queries, parameter_names | set(constants), diagnostics)
    _check_constants(constants, template, reports_plan, diagnostics)
    _check_db_links(raw, queries, model, reports_plan, diagnostics)
    reviewed = _reviewed_triggers(raw, diagnostics)
    if model is not None and reports_plan is not None and template is not None:
        from .object_triggers import object_triggers

        reports_plan.triggers = _report_triggers(model, template, set(queries), diagnostics, reviewed)
        reports_plan.triggers += object_triggers(model, template.paragraphs, diagnostics, reviewed=reviewed,
                                                 explicit=raw.get("explicit") is True, used=template.queries)
    if template is not None:
        anchor = raw.get("bottom_anchor")
        body = template.layout["body"]

        def paragraph_text(block: dict[str, Any]) -> str:
            return "".join(run["t"] for line in block.get("ln", []) for run in line).strip()

        def has_images(block: dict[str, Any]) -> bool:
            return bool(block.get("im")) or any("img" in run for line in block.get("ln", []) for run in line)

        marked = [i for i, block in enumerate(body) if block.get("rb")]
        start = None
        if len(marked) > 1:
            diagnostics.error("LAYOUT-PROJECT-063", "{{REPORT_BOTTOM}} debe aparecer una sola vez en el cuerpo.")
        elif marked:
            start = marked[0]                     # marca explícita en el Word
        elif anchor is not None:
            if not isinstance(anchor, str) or not anchor.strip():
                diagnostics.error("LAYOUT-PROJECT-060", "'bottom_anchor' debe ser el texto de un párrafo del cuerpo.")
            else:
                matches = [i for i, block in enumerate(body)
                           if block.get("k") == "P" and paragraph_text(block) == anchor.strip()]
                if len(matches) != 1:
                    diagnostics.error("LAYOUT-PROJECT-061", f"bottom_anchor {anchor!r} debe identificar un único párrafo.")
                elif body[matches[0]].get("group_only"):
                    diagnostics.error(
                        "LAYOUT-PROJECT-061",
                        f"bottom_anchor {anchor!r} está en el cierre de un grupo (después de una tabla con cierre de grupo).",
                        suggestion="Use {{REPORT_BOTTOM}} en el Word: ahí termina el contenido que se repite con el grupo.")
                else:
                    start = matches[0]
        if start is not None:
            before = body[:start]
            anchored = body[start:]
            while before and before[-1].get("k") == "P" and not paragraph_text(before[-1]) and not has_images(before[-1]):
                before.pop()
            while anchored and anchored[-1].get("k") == "P" and not paragraph_text(anchored[-1]) and not has_images(anchored[-1]):
                anchored.pop()
            for index, block in enumerate(before):
                if index + block.get("kg", 1) > start:
                    diagnostics.error("LAYOUT-KEEP-005",
                                      "Un bloque {{KEEP}} ... {{KEEP_END}} no puede continuar después de {{REPORT_BOTTOM}}.",
                                      suggestion="Cierre el bloque con {{KEEP_END}} antes de {{REPORT_BOTTOM}}.")
                elif "kg" in block:
                    # Los párrafos vacíos quitados al final del cuerpo ya no cuentan.
                    block["kg"] = min(block["kg"], len(before) - index)
            if any("side" in block for block in anchored):
                diagnostics.error("LAYOUT-SIDE-001", "Un grupo de columnas laterales no puede formar parte del bloque REPORT_BOTTOM/bottom_anchor.")
            elif any(block.get("k") not in {"P", "G"} for block in anchored):
                diagnostics.error("LAYOUT-PROJECT-062", "El bloque inferior solo admite párrafos y tablas estáticas.")
            else:
                # El motor anterior ignora 'bottom': conserva el bloque en el cuerpo
                # para que siga visible hasta que se instale RPT_LAYOUT actualizado.
                copies = [{**block, "bottom_only": True} for block in anchored]
                for block, copy in zip(anchored, copies):
                    template.copy_origin(block, copy)
                template.layout["body"] = before + copies
                template.layout["bottom"] = anchored
        if template.data_tables and not queries:
            diagnostics.error("LAYOUT-PROJECT-020", "Una plantilla con tabla de datos necesita una consulta.")
        needed = reports_plan.queries if reports_plan is not None else set()
        for query in sorted(template.queries):
            if query not in queries:
                origin, location = template.places.get(f"QUERY:{query}", (None, None))
                diagnostics.error("LAYOUT-PROJECT-040", f"La plantilla usa la consulta {query}, que no está en 'queries'.",
                                  location=location, origin=origin,
                                  suggestion=SYNC_HINT.format(what=f"q_{query.lower()}.sql"))
        for query in sorted(set(queries) - set(template.queries) - needed):
            diagnostics.warning("LAYOUT-PROJECT-041", f"La consulta {query} no se usa en la plantilla.")
        for name in sorted(template.fields - parameter_names - set(constants)):
            origin, location = template.places.get(f"FIELD:{name}", (None, None))
            diagnostics.error(
                "LAYOUT-PROJECT-042",
                f"{{{{FIELD:{name}}}}} no es un parámetro ni una constante; use FIELD:CONSULTA.COLUMNA para datos.",
                location=location, origin=origin,
                suggestion=SYNC_HINT.format(what=f"la constante {name}") + " Después escriba su texto en \"constants\".",
            )
        text_parameters = {p["name"] for p in parameters if p["type"] == "VARCHAR2"}
        for _section, _index, conditions in _conditional_rows(template.layout):
            for _row, (name, _value) in conditions:
                if name not in text_parameters:
                    diagnostics.error("LAYOUT-ROW-IF-003", f"SHOW_IF_PARAM requiere un parámetro VARCHAR2 declarado en el proyecto: {name}.")
    if diagnostics.has_errors or report_id is None or template_path is None or package is None:
        return None, template
    return LayoutProject(path, report_id, template_path, title, file_name, package, parameters, queries, constants,
                         visibility, reports_plan, disposition), template


def _calc_reads(calcs: list[Any]) -> list[set[str]]:
    """Lo que lee cada cálculo (para saber si uno sin uso en el Word lo usa otro cálculo)."""

    return [set(calculations.reads(calc)) if calc.kind == "formula" else {calc.column} for calc in calcs]


def _report_scope(template: LayoutTemplate, queries: dict[str, Any], calcs: list[Any], accepted: set[str],
                  diagnostics: Diagnostics) -> None:
    """REPORTE.X del Word: un dato del reporte. Se imprime como lo hace el motor con los de Reports:
    como columna de la primera consulta (el motor lo calcula una sola vez)."""

    names = template.queries.pop(calculations.REPORT_SCOPE, None)
    if names is None:
        return
    origin, location = template.places.pop(f"QUERY:{calculations.REPORT_SCOPE}", (None, None))
    known = {calc.name for calc in calcs if calc.report_level and calc.name in accepted}
    declared = {calc.name for calc in calcs if calc.report_level}
    for name in sorted(names - declared):
        diagnostics.error(
            "LAYOUT-CALC-019",
            f"El Word usa REPORTE.{name}, pero el proyecto no tiene ese dato del reporte.",
            location=location, origin=origin,
            suggestion=f"Créelo en la pestaña SQL con «+ Cálculo» (pertenece a REPORTE), o corrija el nombre del marcador.")
    if not queries or not (names & known):
        return
    first = next(iter(queries))
    calculations.rewrite_report_scope(template.layout, first)
    template.queries.setdefault(first, set()).update(names & known)


_ZERO_TEST = re.compile(r"(?:NVL\s*\(\s*:([A-Z][A-Z0-9_$#]*)\s*,\s*0\s*\)|:([A-Z][A-Z0-9_$#]*))\s*=\s*0", re.I)
_FALSE_IF = re.compile(r"\bIF\s+(.+?)\s+THEN\s+RETURN\s*\(?\s*FALSE\s*\)?\s*;", re.I | re.S)


def _zero_names(code: str) -> list[str] | None:
    """[A, B] si el disparador es «if :A = 0 and :B = 0 then return (FALSE)»; si no, None."""

    match = _FALSE_IF.search(without_comments(code))
    if match is None:
        return None
    names = [(item.group(1) or item.group(2)).upper() for item in _ZERO_TEST.finditer(match.group(1))]
    rest = re.sub(r"\bAND\b|[\s()]", "", _ZERO_TEST.sub("", match.group(1)), flags=re.I)
    return names if names and not rest else None


def _reviewed_triggers(raw: dict[str, Any], diagnostics: Diagnostics) -> dict[str, dict[str, str]]:
    """reviewed_triggers: disparadores pendientes que el desarrollador ya revisó.

    {"R_5": {"code": "<huella>", "reason": "Filtrado en q_q_3.sql"}}: la huella es la del código
    del disparador al revisarlo; si el RDF trae otro código, el aviso vuelve.
    """

    value = raw.get("reviewed_triggers")
    if value is None:
        return {}
    valid = isinstance(value, dict) and all(
        isinstance(name, str) and name.strip() and isinstance(entry, dict)
        and isinstance(entry.get("code"), str) and entry["code"].strip()
        and isinstance(entry.get("reason"), str) and entry["reason"].strip()
        for name, entry in value.items())
    if not valid:
        diagnostics.error("LAYOUT-PROJECT-072",
                          "'reviewed_triggers' debe ser un objeto: marco -> {\"code\": huella, \"reason\": motivo}.",
                          suggestion="Use «Marcar revisado» en el detalle del aviso LAYOUT-REPORTS-020: "
                                     "escribe la entrada con su huella.")
        return {}
    return {name.strip().upper(): {"code": entry["code"].strip(), "reason": entry["reason"].strip()}
            for name, entry in value.items()}


def _report_triggers(model: Any, template: Any, used_queries: set[str], diagnostics: Diagnostics,
                     reviewed: dict[str, dict[str, str]] | None = None) -> list[dict]:
    """Cada disparador del RDF que puede ocultar filas o grupos: convertido o pendiente.

    Un disparador que nunca devuelve FALSE (por ejemplo, solo cambia colores) no oculta nada
    y no se informa. Los pendientes son avisos LAYOUT-REPORTS-020 con su código PL/SQL, para
    declararlos en el Word ({{SHOW_IF_NONZERO}}, {{HIDE_EMPTY}}) o en el SQL. Cada aviso lleva su detalle
    (trigger_detail): código, referencias resueltas, reglas que ya aplica la tabla y opciones por
    alcance. Los que figuran en ``reviewed`` con la misma huella quedan «revisado», sin aviso.
    """

    from .trigger_detail import describe_trigger, fingerprint

    reviewed = reviewed or {}

    tables = [block for block in template.layout.get("body", []) if block.get("k") == "D"]
    by_query = {block["q"]: block for block in tables}
    group_query = {group: next((column.query for name in names
                                if (column := model.columns.get(name)) is not None), None)
                   for group, names in model.groups.items()}

    def descendants(query: str) -> set[str]:
        found, pending = set(), [query]
        while pending:
            parent = pending.pop()
            for link in model.links:
                owner = model.columns.get((link.get("parentColumn") or "").upper())
                child = (link.get("childQuery") or "").upper()
                if owner is not None and owner.query == parent and child and child not in found:
                    found.add(child)
                    pending.append(child)
        return found

    result: list[dict] = []
    sources = [("marco", group, code) for group, code in model.frame_triggers.items()]
    sources += [("filtro de grupo", group, code) for group, code in model.group_filters.items()]
    for kind, group, code in sorted(sources):
        if not can_hide(code):
            continue                                      # nunca oculta: no hay nada que trasladar
        query = group_query.get(group)
        if query is None or (query not in used_queries and not (descendants(query) & used_queries)):
            continue                                      # consulta que el reporte no imprime
        name = model.frame_names.get(group, group) if kind == "marco" else group
        rule = None
        block = by_query.get(query)
        if kind == "filtro de grupo" and any(item.get("group") == group
                                             for item in model.row_visibility.get(query, [])):
            rule = "oculta las filas (filtro trunc(...) > 0)"
        elif kind == "marco" and any(item.get("frame") == name for item in model.group_visibility.get(query, [])):
            rule = "oculta el grupo según su total"
        elif block is not None and block.get("vis") and model.group_order.get(query, [None])[-1] == group:
            rule = "oculta las filas: " + " o ".join("/".join(columns) for columns in block["vis"]) + " <> 0"
        else:
            names = _zero_names(code)
            children = descendants(query)
            sums = [rule["ss"] for child in children for rule in by_query.get(child, {}).get("gt", []) if "ss" in rule]
            if names and sums:
                rule = ("oculta el grupo si las sumas de " + " / ".join(sorted({c for cols in sums for c in cols}))
                        + " son 0 ({{SHOW_IF_NONZERO}} en la fila de grupo)")
            elif names and any(by_query.get(child, {}).get("vg") or any(row.get("hx") for row in
                                                                         by_query.get(child, {}).get("hd", []))
                             for child in children):
                rule = "oculta los grupos sin filas visibles (hide_empty_groups / {{HIDE_EMPTY}})"
            elif names and block is not None and (block.get("vg") or block.get("gt")):
                rule = "oculta el grupo (" + ", ".join(names) + " = 0)"
        entry = {"kind": kind, "name": name, "group": group, "query": query,
                 "status": "convertido" if rule else "pendiente", **({"rule": rule} if rule else {})}
        result.append(entry)
        if rule is not None:
            continue
        review = reviewed.get(name.upper())
        if review is not None and review["code"] == fingerprint(code):
            entry.update(status="revisado", reason=review["reason"])
            continue
        detail = describe_trigger(model, by_query, kind=kind, name=name, group=group, query=query, code=code,
                                  descendants=descendants(query))
        if review is not None:
            detail["previous_review"] = review["reason"]
        diagnostics.warning(
            "LAYOUT-REPORTS-020",
            f"El {kind} {name} ({query}) tiene un disparador que oculta datos y no se convirtió "
            f"(alcance: {detail['scope_text']}).",
            location=f"RDF: {name}",
            suggestion=detail["options"][0],
            detail=detail,
        )
    return result


def _check_db_links(raw: dict[str, Any], queries: dict[str, Any], model: Any, plan: ReportsPlan | None,
                    diagnostics: Diagnostics) -> None:
    """Tablas y funciones del package sin el DB link que usa el resto del reporte.

    Revisa el código tal como entra al package: el SQL de cada consulta y cada función
    de Reports convertida. Si ninguna usa DB link, no se exige nada.
    """

    from .sources import db_link_problems

    local = raw.get("local_objects") or []
    if not isinstance(local, list) or any(not isinstance(name, str) or not name.strip() for name in local):
        diagnostics.error("LAYOUT-PROJECT-070", "'local_objects' debe ser una lista de nombres de tablas o funciones.")
        local = []
    sources = [(str(query["file"]), query["sql"]) for _name, query in sorted(queries.items())]
    units = list(plan.units) if plan is not None else []
    internal = {unit.name.upper() for unit in units}
    if model is not None:
        internal |= {name.upper() for name in model.program_units}
    for unit in units:
        sources.append((f"fórmula {unit.name}", unit.body))
        original = model.program_units.get(unit.name, "") if model is not None else ""
        if unit.stub and original:
            sources.append((f"fórmula {unit.name}", original))   # sin convertir: revisar el código de Reports
    links, problems = db_link_problems(sources, internal, {name.strip() for name in local})
    problems = [problem for problem in problems if problem.kind != "srw"]
    if model is not None:
        # SRW.xxx@LINK rompe la conversión, y entonces la fórmula ni siquiera llega al
        # package (nadie la necesita): se revisan todas las funciones del reporte.
        _links, every = db_link_problems([(f"fórmula {name}", code) for name, code in sorted(model.program_units.items())],
                                         internal)
        problems = [problem for problem in every if problem.kind == "srw"] + problems
    shown = " o ".join(f"@{link}" for link in sorted(links))
    for problem in problems:
        if problem.kind == "srw":
            diagnostics.error(
                "LAYOUT-DBLINK-003",
                f"{problem.text}: {problem.name} es del paquete SRW de Oracle Reports y no lleva DB link; "
                "con él, el compilador no lo convierte y lo que asigna queda vacío.",
                location=problem.label,
                suggestion=f"Quite el @... de {problem.name} en generado/codigo_reports y vuelva a compilar.",
            )
            continue
        what = "La tabla" if problem.kind == "table" else "La función"
        diagnostics.error(
            "LAYOUT-DBLINK-001" if problem.kind == "table" else "LAYOUT-DBLINK-002",
            f"{what} {problem.name} se usa sin DB link («{problem.text}»), pero el reporte usa {shown}. "
            "En APEX se buscaría en el esquema local.",
            location=problem.label,
            suggestion=(f"Asígnele {shown} en la pestaña Proyecto de la ventana (Tablas y funciones) o con "
                        f"«origenes {'tablas' if problem.kind == 'table' else 'funciones'}». Si es un objeto local "
                        f"a propósito, agréguelo a los objetos locales (botón de esta tarjeta, o «origenes locales "
                        f"--agregar {problem.name}»)."),
        )


def _check_constants(constants: dict[str, str], template: LayoutTemplate | None, plan: ReportsPlan | None,
                     diagnostics: Diagnostics) -> None:
    """Constantes con el valor provisional (su propio nombre) y constantes que ya nada usa.

    Recargar o sincronizar el Word solo agrega constantes: si después se quita {{FIELD:F_3}} del Word,
    F_3 queda en 'constants'. Esa no se imprime, así que no se avisa como provisional sino como sobrante.
    Sin plantilla legible no se sabe qué se usa: solo se avisa el valor provisional."""

    used = None
    if template is not None:
        used = set(template.fields) | (set(plan.parameters) if plan is not None else set())
    for name, value in constants.items():
        if used is not None and name not in used:
            diagnostics.warning(
                "LAYOUT-PROJECT-112",
                f"La constante {name} ya no se usa en el Word"
                + (" ni en el código de Reports" if plan is not None else "") + ": sobra en el proyecto.",
                suggestion=f'Bórrela de "constants" en el .report.json ("{name}": "{value}").')
        elif value.strip().upper() == name:
            diagnostics.warning(
                "LAYOUT-PROJECT-111",
                f"La constante {name} vale «{value}», su propio nombre: es el valor provisional que pone la "
                "carga del Word y se imprimiría tal cual.",
                suggestion=f'Escriba el texto real en "constants" del .report.json: "{name}": "…".')


def _check_reports_plan(plan: ReportsPlan, template: LayoutTemplate, queries: dict[str, Any], known: set[str],
                        diagnostics: Diagnostics) -> None:
    """Lo que el código de Oracle Reports necesita y aún falta (lo que la GUI muestra como pendiente)."""

    for item in plan.pending:
        diagnostics.warning("LAYOUT-REPORTS-011", item)
    for query in sorted(plan.queries - set(queries) - set(template.queries)):
        diagnostics.error(
            "LAYOUT-REPORTS-012",
            f"Las fórmulas, totales o Data Links usan la consulta {query}, que no está en 'queries'.",
            suggestion=f"Agréguela con su SQL de Reports: \"{query}\": \"q_{query.lower()}.sql\" "
                       "(al volver a cargar el Word con el .rdf se crea sola).",
        )
    for name in sorted(plan.parameters - known):
        diagnostics.error(
            "LAYOUT-REPORTS-013",
            f"El código de Reports usa el parámetro :{name}, que no está en 'parameters' ni en 'constants'.",
            suggestion="Declárelo en 'parameters' con su Page Item, o como constante si es fijo.",
        )
    if plan.externals:
        diagnostics.warning(
            "LAYOUT-REPORTS-014",
            "Las fórmulas llaman a funciones de la base de datos: " + ", ".join(sorted(plan.externals))
            + ". Deben existir en el parsing schema de APEX (o tener sinónimo y permiso EXECUTE).",
        )
    reserved = {"build", "layout", *(f"q_{query.lower()}" for query in queries)}
    for unit in plan.units:
        if unit.name in reserved:
            diagnostics.error("LAYOUT-REPORTS-015",
                              f"La función de Reports {unit.name} choca con un nombre del package generado.")


# ------------------------ EMISIÓN ------------------------
def build_layout_definition(project: LayoutProject, template: LayoutTemplate) -> dict[str, Any]:
    return {
        "schema_version": "layout/1.0",
        "compiler": {"name": COMPILER_NAME, "version": __version__},
        "source": {"file_name": template.source_path.name, "sha256": template.source_sha256},
        "report": {"id": project.report_id, "title": project.title, "file_name": project.file_name,
                   "package": project.package, "disposition": project.disposition},
        "parameters": project.parameters,
        "queries": {name: {"file": q["file"], "sql": q["sql"], "binds": q["binds"],
                           **({"columns": q["columns"]} if q.get("columns") else {}),
                           **({"rf": q["rf"]} if q.get("rf") else {}),
                           **_reports_query_entries(project.reports, name)}
                    for name, q in sorted(project.queries.items())},
        "constants": project.constants,
        **({"reports": _reports_definition(project.reports, project.package)}
           if project.reports is not None and not project.reports.empty else {}),
        "layout": template.layout,
    }


def _reports_query_entries(plan: ReportsPlan | None, query: str) -> dict[str, Any]:
    if plan is None:
        return {}
    entries: dict[str, Any] = {}
    if plan.query_formulas.get(query):
        entries["formulas"] = plan.query_formulas[query]
    if plan.filters.get(query):
        entries["filters"] = plan.filters[query]
    if plan.query_refs.get(query):
        entries["refs"] = plan.query_refs[query]
    return entries


def _reports_definition(plan: ReportsPlan, package: str) -> dict[str, Any]:
    return {
        "model": plan.engine_model(package),
        "units": [{"name": unit.name, "spec": unit.spec, "body": unit.body,
                   **({"calc": True} if unit.name in plan.calculated else {})} for unit in plan.units],
        "pending": plan.pending,
        "externals": sorted(plan.externals),
        **({"triggers": plan.triggers} if plan.triggers else {}),
    }


def _literal(value: str | None) -> str:
    return oracle_expression(value, clob=False) if value else "NULL"


def _param_name(name: str) -> str:
    return name.lower() if name.startswith("P_") else f"p_{name.lower()}"


def _scalar_literal(value: str) -> str:
    """Literal VARCHAR2 corto y legible para firmas y comentarios PL/SQL."""

    return "'" + value.replace("'", "''") + "'"


def _parameter_default_expression(parameter: dict[str, Any]) -> str:
    """Literal PL/SQL seguro para el DEFAULT de un argumento del package."""

    value = parameter["default"]
    if parameter["type"] == "NUMBER":
        return str(value)
    if parameter["type"] == "DATE":
        return f"TO_DATE({_scalar_literal(str(value))}, {_scalar_literal(parameter['format_mask'])})"
    return _scalar_literal(str(value))


def _parameter_default_label(parameter: dict[str, Any]) -> str:
    """Texto breve del valor para el comentario editable de apex_process.sql."""

    value = parameter["default"]
    return str(value) if parameter["type"] == "NUMBER" else _scalar_literal(str(value))


def _layout_sql_json(value: Any, depth: int = 0) -> str:
    """One line per layout cell; keep its border and marker together for SQL edits."""
    if depth >= 5 or not isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    margin = " " * depth
    child_margin = " " * (depth + 1)
    if isinstance(value, list):
        if not value:
            return "[]"
        items = (child_margin + _layout_sql_json(item, depth + 1) for item in value)
        return "[\n" + ",\n".join(items) + "\n" + margin + "]"
    if not value:
        return "{}"
    items = (child_margin + json.dumps(key, ensure_ascii=False) + ": "
             + _layout_sql_json(item, depth + 1) for key, item in value.items())
    return "{\n" + ",\n".join(items) + "\n" + margin + "}"


def _conditional_rows(layout: dict[str, Any]):
    for section in ("body", "bottom"):
        for index, block in enumerate(layout.get(section, [])):
            if block.get("k") != "G" or block.get("bottom_only"):
                continue
            conditions = [(row_index, row["row_if"]) for row_index, row in enumerate(block["rs"])
                          if "row_if" in row]
            if conditions:
                yield section, index, conditions


def build_package(definition: dict[str, Any]) -> str:
    from .emitter import compact_json

    report = definition["report"]
    package = report["package"].lower()
    parameters = definition["parameters"]
    conditional_rows = list(_conditional_rows(definition["layout"]))
    signature = ",\n".join(
        f"        {_param_name(p['name'])} IN {p['type']}"
        + (f" DEFAULT {_parameter_default_expression(p)}" if "default" in p else "")
        for p in parameters
    )
    signature = (signature + ",\n" if signature else "") + "        p_app_user IN VARCHAR2 DEFAULT USER"
    reports = definition.get("reports")
    units = reports["units"] if reports else []
    lines = [
        f"-- Generado por {COMPILER_NAME} {__version__} desde {definition['source']['file_name']}.",
        "-- No lo edite a mano: cambie la plantilla Word, las consultas o el proyecto y recompile.",
        *(["-- Disposición COLUMNS/AFTER: instale sql/rpt_layout.pkb actualizado antes de ejecutar."]
          if any("side" in block for block in definition.get("layout", {}).get("body", [])) else []),
        f"CREATE OR REPLACE PACKAGE {package} AUTHID CURRENT_USER AS",
        "    FUNCTION build(",
        signature,
        "    ) RETURN BLOB;",
        *(["",
           ("    -- Cálculos del proyecto y funciones de Oracle Reports. Las llama RPT_LAYOUT al dibujar;"
            if any(unit.get("calc") for unit in units) else
            "    -- Fórmulas y funciones convertidas de Oracle Reports. Las llama RPT_LAYOUT al dibujar;"),
           "    -- son públicas solo para eso."] if units else []),
        *(f"    {unit['spec']}" for unit in units),
        f"END {package};",
        "/",
        "",
        f"CREATE OR REPLACE PACKAGE BODY {package} AS",
        "",
    ]
    for unit in units:
        lines += [("    -- Cálculo del proyecto (generado/calculos); las referencias :NOMBRE se leen con rpt_layout."
                   if unit.get("calc") else
                   "    -- Convertida de Oracle Reports (las referencias :NOMBRE se leen con rpt_layout)."),
                  *(("    " + line).rstrip() for line in unit["body"].splitlines()), ""]
    for name, query in definition["queries"].items():
        lines += [
            f"    -- Consulta {name} ({query['file']})",
            f"    FUNCTION q_{name.lower()} RETURN CLOB IS",
            "    BEGIN",
            f"        RETURN {oracle_expression(query['sql'], clob=True)};",
            f"    END q_{name.lower()};",
            "",
        ]
    lines += [
        "    -- Layout compilado desde la plantilla Word.",
        "    -- Estilo editable: cada borde usa [grosor_pt, color_RGB_hex, estilo_opcional].",
        "    -- Sin estilo = single; dotted, dashed, dashSmallGap, dotDash, dotDotDash, double o triple.",
        "    -- En body, busque la consulta (por ejemplo Q_8); bd.cs contiene la fila",
        "    -- repetida y b.b es su borde inferior. D9D9D9 = gris claro.",
        "    FUNCTION layout RETURN CLOB IS",
        "    BEGIN",
        f"        RETURN {oracle_expression(_layout_sql_json(definition['layout']), clob=True)};",
        "    END layout;",
        "",
        "    FUNCTION build(",
        signature,
        "    ) RETURN BLOB IS",
        "        l_queries JSON_OBJECT_T := JSON_OBJECT_T();",
        "        l_values  JSON_OBJECT_T := JSON_OBJECT_T();",
        "        l_query   JSON_OBJECT_T;",
        "        l_binds   JSON_ARRAY_T;",
        *(["        l_names   JSON_ARRAY_T;"]
          if any(q.get("columns") for q in definition["queries"].values()) else []),
        *(["        l_layout  JSON_OBJECT_T;", "        l_blocks  JSON_ARRAY_T;",
           "        l_table   JSON_OBJECT_T;", "        l_rows    JSON_ARRAY_T;"] if conditional_rows else []),
        "    BEGIN",
    ]
    for p in parameters:
        if p["required"]:
            lines += [
                f"        IF {_param_name(p['name'])} IS NULL THEN",
                f"            RAISE_APPLICATION_ERROR(-20740, 'Falta el parámetro obligatorio {p['name']}.');",
                "        END IF;",
            ]
    for name, query in definition["queries"].items():
        lines += [
            "        l_query := JSON_OBJECT_T();",
            f"        l_query.put('sql', q_{name.lower()});",
            "        l_binds := JSON_ARRAY_T();",
            *[f"        l_binds.append('{bind}');" for bind in query["binds"]],
            "        l_query.put('binds', l_binds);",
            *([
                "        l_names := JSON_ARRAY_T();",
                *[(f"        l_names.append('{column}');" if column else "        l_names.append_null;")
                  for column in query["columns"]],
                "        l_query.put('columns', l_names);",
            ] if query.get("columns") else []),
            *([f"        l_query.put('formulas', JSON_ARRAY_T.parse({_literal(compact_json(query['formulas']))}));"]
              if query.get("formulas") else []),
            *([f"        l_query.put('filters', JSON_ARRAY_T.parse({_literal(compact_json(query['filters']))}));"]
              if query.get("filters") else []),
            *([f"        l_query.put('rf', JSON_ARRAY_T.parse({_literal(compact_json(query['rf']))}));"]
              if query.get("rf") else []),
            *([f"        l_query.put('refs', JSON_ARRAY_T.parse({_literal(compact_json(query['refs']))}));"]
              if query.get("refs") else []),
            f"        l_queries.put('{name}', l_query);",
        ]
    lines.append(f"        l_values.put('REPORT_TITLE', {_literal(report['title'])});")
    lines.append("        l_values.put('APP_USER', p_app_user);")
    for name, value in sorted(definition["constants"].items()):
        lines.append(f"        l_values.put('{name}', {_literal(value)});")
    binds = []
    bind_values = {}
    for p in parameters:
        function = {"VARCHAR2": "bind_text", "NUMBER": "bind_number", "DATE": "bind_date"}[p["type"]]
        value = _param_name(p['name'])
        if "default" in p and p.get("default_source") != "rdf":
            value = f"NVL({value}, {_parameter_default_expression(p)})"
        binds.append(f"rpt_layout.{function}('{p['name']}', {value})")
        bind_values[p["name"]] = value
    if conditional_rows:
        lines += ["        -- SHOW_IF_PARAM: se retira la fila completa cuando su condición no se cumple.",
                  "        l_layout := JSON_OBJECT_T.parse(layout);"]
        for section, index, conditions in conditional_rows:
            lines += [f"        l_blocks := l_layout.get_array('{section}');",
                      f"        l_table := TREAT(l_blocks.get({index}) AS JSON_OBJECT_T);",
                      "        l_rows := l_table.get_array('rs');"]
            for row, (name, expected) in reversed(conditions):
                value = bind_values[name]
                lines += [f"        IF {value} IS NULL OR {value} <> {_scalar_literal(expected)} THEN",
                          f"            l_rows.remove({row});", "        END IF;"]
            lines += ["        l_table.put('rs', l_rows);",
                      f"        l_blocks.put({index}, l_table, TRUE);",
                      f"        l_layout.put('{section}', l_blocks);"]
    bind_list = ",\n                ".join(binds)
    lines += [
        "        RETURN rpt_layout.render(",
        "            p_layout  => " + ("l_layout.to_clob," if conditional_rows else "layout,"),
        "            p_queries => l_queries.to_clob,",
        "            p_values  => l_values.to_clob,",
        "            p_binds   => rpt_layout.t_binds(" + (f"\n                {bind_list}\n            " if binds else "") + ")"
        + (",\n            p_model   => " + oracle_expression(compact_json(reports["model"]), clob=True) if reports else ""),
        "        );",
        "    END build;",
        "",
        f"END {package};",
        "/",
        "",
    ]
    return "\n".join(lines)


def build_layout_process(definition: dict[str, Any]) -> str:
    report = definition["report"]
    raw_arguments: list[tuple[str, str | None]] = []
    for p in definition["parameters"]:
        item = f":{p['item']}"
        if p["type"] == "NUMBER":
            value = f"to_number({item})"
        elif p["type"] == "DATE":
            value = f"to_date({item}, {_literal(p['format_mask'])})"
        else:
            value = item
        argument = f"        {_param_name(p['name'])} => {value},"
        comment = (f"-- comentable. Valor default: {_parameter_default_label(p)}"
                   if "default" in p else None)
        raw_arguments.append((argument, comment))
    width = max((len(argument) for argument, _comment in raw_arguments), default=0) + 4
    arguments = [argument.ljust(width) + comment if comment else argument
                 for argument, comment in raw_arguments]
    arguments.append("        p_app_user => :APP_USER")
    file_name = report["file_name"]
    if report.get("disposition") == "viewer":
        return _viewer_process(definition, arguments)
    return "\n".join([
        f"-- Proceso APEX generado por {COMPILER_NAME} {__version__} para {report['id']}.",
        "-- Requiere RPT_PDF, RPT_LAYOUT y el package del reporte instalados en el parsing schema.",
        "declare",
        "    l_pdf blob;",
        "begin",
        f"    l_pdf := {report['package'].lower()}.build(",
        *arguments,
        "    );",
        "    sys.htp.init;",
        "    sys.owa_util.mime_header('application/pdf', false);",
        "    sys.htp.p('Content-Length: ' || dbms_lob.getlength(l_pdf));",
        f"    sys.htp.p('Content-Disposition: {report.get('disposition', 'attachment')}; filename=\"{file_name}.pdf\"');",
        "    sys.owa_util.http_header_close;",
        "    sys.wpg_docload.download_file(l_pdf);",
        "    apex_application.stop_apex_engine;",
        "end;",
        "",
    ])


def viewer_process_name(report: dict[str, Any]) -> str:
    """Nombre del proceso Ajax Callback que llama el botón en el modo viewer."""

    return f"VER_{report['id']}"


def viewer_button_js(definition: dict[str, Any]) -> str:
    """JavaScript del botón del modo viewer (Dynamic Action > Execute JavaScript Code).

    Abre la pestaña antes de la llamada (así el navegador no la bloquea) y la lleva al visor cuando
    el PDF está listo; si falla, muestra en la pestaña el motivo que devolvió el servidor."""

    report = definition["report"]
    name = viewer_process_name(report)
    items = ",".join(f"#{p['item']}" for p in definition["parameters"])
    data = f'{{pageItems: "{items}"}}' if items else "{}"
    return "\n".join([
        'var ventana = window.open("", "_blank");',
        "function mostrar(texto) {",
        "    if (ventana && !ventana.closed) {",
        f'        ventana.document.title = "{report["file_name"]}";',
        '        ventana.document.body.style.fontFamily = "sans-serif";',
        "        ventana.document.body.textContent = texto;",
        "    } else {",
        "        apex.message.alert(texto);",
        "    }",
        "}",
        'mostrar("Generando el reporte, espere...");',
        f'apex.server.process("{name}", {data}, {{dataType: "json"}})',
        "    .done(function (respuesta) {",
        "        if (respuesta && respuesta.url) {",
        "            var url = new URL(respuesta.url, window.location.href).href;",
        "            if (ventana && !ventana.closed) {",
        "                ventana.location.href = url;",
        "            } else {",
        "                window.location.assign(url);",
        "            }",
        "        } else {",
        '            mostrar((respuesta && respuesta.mensaje) || "No se pudo generar el reporte.");',
        "        }",
        "    })",
        "    .fail(function (jqXHR, estado, error) {",
        '        mostrar("No se pudo generar el reporte: " + (jqXHR.responseText || error || estado));',
        "    });",
    ])


def viewer_button_file(definition: dict[str, Any]) -> str:
    """apex_button.js: el JavaScript del botón VER, con un encabezado de comentarios para saber dónde va."""

    report = definition["report"]
    return "\n".join([
        f"// JavaScript generado por {COMPILER_NAME} {__version__} para {report['id']}: botón VER.",
        "// Va en la Dynamic Action del botón: Event: Click > Action: Execute JavaScript Code > Settings > Code.",
        f"// Llama al proceso Ajax Callback {viewer_process_name(report)} (apex_process.sql).",
        "",
        viewer_button_js(definition),
        "",
    ])


def _viewer_process(definition: dict[str, Any], arguments: list[str]) -> str:
    """Ajax Callback que genera el PDF, lo guarda con RPT_VISOR y devuelve la dirección del visor.

    El JavaScript del botón va aparte, en apex_button.js. El bloque debe terminar en end; (con un
    comentario después, APEX agrega un «;» suelto y responde PLS-00103)."""

    report = definition["report"]
    name = viewer_process_name(report)
    return "\n".join([
        f"-- Proceso APEX generado por {COMPILER_NAME} {__version__} para {report['id']}: ver el PDF en una pestaña.",
        f"-- Va en Processing > Ajax Callback, con el nombre {name} (el JavaScript de abajo lo llama así).",
        "-- Requiere RPT_PDF, RPT_LAYOUT, RPT_VISOR (sql/rpt_visor.sql) y el package del reporte.",
        f"-- El JavaScript del botón VER está en {BUTTON_FILE}, en esta misma carpeta.",
        "declare",
        "    l_pdf blob;",
        "    l_url varchar2(4000);",
        "begin",
        f"    l_pdf := {report['package'].lower()}.build(",
        *arguments,
        "    );",
        # file_name solo admite letras, números, _ y -: va entre comillas simples sin escapar.
        f"    l_url := rpt_visor.guardar(l_pdf, '{report['file_name']}', :APP_USER);",
        "    apex_json.open_object;",
        "    apex_json.write('url', l_url);",
        "    apex_json.close_object;",
        "exception",
        "    when others then",
        "        apex_json.open_object;",
        "        apex_json.write('mensaje', sqlerrm);",
        "        apex_json.close_object;",
        "end;",
        "",
    ])


# ------------------------ COMPILACIÓN ------------------------
def validate_layout_project(project_path: Path, *, strict: bool = True, check_sql: bool = True,
                            accept_sql: bool = False):
    """``check_sql``: revisa además la coherencia del SQL con el Word (SQL-REV-010/011 bloquean,
    salvo ``accept_sql``: la persona decidió compilar de todos modos)."""

    from .compiler import CompilationResult

    path = Path(project_path).expanduser().resolve()
    diagnostics = Diagnostics(strict=strict)
    project, template = load_layout_project(path, diagnostics)
    definition = build_layout_definition(project, template) if project and template and not diagnostics.has_errors else None
    if definition is not None and check_sql:
        from .sql_review import report_coherence
        report_coherence(path, definition, diagnostics, accept=accept_sql)
        if diagnostics.has_errors:
            definition = None
    return CompilationResult(project_path=path, diagnostics=diagnostics, definition=definition, kind="layout",
                             source_map=template.source_map if definition is not None else None)


def compile_layout_project(project_path: Path, output_directory: Path, *, strict: bool = True,
                           process_directory: Path | None = None, accept_sql: bool = False):
    from .compiler import _commit_artifacts

    result = validate_layout_project(project_path, strict=strict, accept_sql=accept_sql)
    if not result.valid:
        return result
    definition = result.definition
    output = Path(output_directory).expanduser().resolve()
    upload_dir = Path(process_directory).expanduser().resolve() if process_directory else output
    package_file = f"{definition['report']['package'].lower()}.sql"
    destinations = {"apex_process.sql": upload_dir, package_file: upload_dir, BUTTON_FILE: upload_dir}
    viewer = definition["report"].get("disposition") == "viewer"
    sources = {result.project_path.resolve()}
    sources |= {Path(project_path).parent.joinpath(q["file"]).resolve() for q in definition["queries"].values()}
    if output.exists() and not output.is_dir():
        result.diagnostics.error("IO-001", "La ruta de salida existe y no es una carpeta.", location=str(output))
        return replace(result, definition=None)
    for name in (*LAYOUT_ARTIFACTS, package_file, *((BUTTON_FILE,) if viewer else ())):
        destination = destinations.get(name, output) / name
        if destination.resolve() in sources:
            result.diagnostics.error("IO-003", f"La salida sobrescribiría un archivo fuente: {name}.")
        elif destination.exists() and not destination.is_file():
            # Sin esta comprobación, la publicación movería la carpeta al respaldo y la borraría.
            result.diagnostics.error("IO-001", f"La ruta de salida {name} existe y no es un archivo.",
                                     location=str(destination))
    if result.diagnostics.has_errors:
        return replace(result, definition=None)
    staging = None
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        staging = Path(tempfile.mkdtemp(prefix=f".{output.name or 'compiled'}-", dir=output.parent))
        write_text(staging / "layout.json", canonical_json(definition))
        write_text(staging / package_file, build_package(definition))
        write_text(staging / "apex_process.sql", build_layout_process(definition))
        write_text(staging / "validation.json", canonical_json(result.diagnostics.to_dict()))
        names = ["layout.json", "validation.json", package_file, "apex_process.sql"]
        if viewer:
            write_text(staging / BUTTON_FILE, viewer_button_file(definition))
            names.append(BUTTON_FILE)
        artifacts = _commit_artifacts(tuple(staging / name for name in names), output, destinations)
        if not viewer:
            _drop_stale_button(upload_dir / BUTTON_FILE)
        return replace(result, artifacts=artifacts)
    except OSError as exc:
        result.diagnostics.error("IO-002", f"No se pudieron escribir los artefactos. {explain_oserror(exc)}", location=str(output))
        return replace(result, definition=None, artifacts=())
    finally:
        if staging is not None:
            shutil.rmtree(staging, ignore_errors=True)


def _drop_stale_button(path: Path) -> None:
    """Sin el modo viewer, el apex_button.js de una compilación anterior ya no sirve: se borra si es nuestro."""

    try:
        with path.open("r", encoding="utf-8", errors="replace") as handle:
            ours = f"generado por {COMPILER_NAME}".casefold() in handle.readline().casefold()
        if ours:
            path.unlink()
    except OSError:
        pass


def build_layout_guide(result: Any) -> str:
    definition = result.definition
    if not result.valid or definition is None:
        return ""
    report = definition["report"]
    from .apex_guide import expected_artifact

    package_path = expected_artifact(result, f"{report['package'].lower()}.sql")
    process_path = expected_artifact(result, "apex_process.sql")
    lines = [
        "QUÉ SUBIR A APEX Y DÓNDE (MODO LAYOUT)",
        "=" * 38,
        "",
        "1. Una sola vez por parsing schema: el motor PDF",
        "   sql/install.sql (o, en SQL Workshop, rpt_zlib.sql, rpt_pdf.pks,",
        "   rpt_pdf.pkb, rpt_layout.pks y rpt_layout.pkb en ese orden). Deben quedar VALID.",
        "   rpt_zlib.sql (Java) comprime el PDF y es obligatorio para imágenes PNG; sin Java, use JPG.",
        "",
        "2. Package del reporte (cada vez que recompile):",
        f"   {package_path or report['package'].lower() + '.sql'}",
        "   SQL Workshop > SQL Scripts > Upload > Run. Debe quedar VALID.",
        "",
        "3. Page Items de la página:",
    ]
    for p in definition["parameters"]:
        lines.append(f"   {p['item']:<28} {p['type']}{' (obligatorio)' if p['required'] else ''}  -> :{p['name']}")
    if not definition["parameters"]:
        lines.append("   Ninguno.")
    if report.get("disposition") == "viewer":
        name = viewer_process_name(report)
        lines += [
            "",
            "4. Botón Ver (Action: Defined by Dynamic Action) con una Dynamic Action Click >",
            "   Execute JavaScript Code: pegue el contenido de",
            f"   {expected_artifact(result, BUTTON_FILE) or BUTTON_FILE}.",
            f"5. Proceso en Processing > Ajax Callback, con el nombre {name} (Execute Code, PL/SQL):",
            f"   pegue {process_path or 'apex_process.sql'} completo.",
            "   Una sola vez por parsing schema: sql/rpt_visor.sql (tabla, RPT_VISOR,",
            "   servicio ORDS y job que borra los PDF a los 10 minutos). Requiere ORDS en el esquema.",
            "",
        ]
    else:
        lines += [
            "",
            "4. Botón Descargar (Action: Submit Page) y en la página Reload on Submit: Always.",
            "5. Proceso en Processing (Execute Code, PL/SQL), When Button Pressed = el botón:",
            f"   pegue {process_path or 'apex_process.sql'}",
            "   Si hay varios reportes en la página, cree un proceso por reporte y",
            "   seleccione en cada proceso solo su botón en When Button Pressed.",
            "",
        ]
    lines += [
        "Solo informativo — consultas del reporte (generado/q_*.sql):",
        "   Ya van dentro del package del paso 2: no se pegan en APEX ni se ejecutan aparte.",
        "   Edítelas solo para cambiar el SQL; después Compile y vuelva a ejecutar el package.",
        "   De dónde sale el valor de cada :BIND:",
    ]
    items = {p["name"].upper(): p["item"] for p in definition["parameters"]}
    owners = {column.upper(): name for name, query in definition["queries"].items()
              for column in query.get("columns", []) if column}
    width = max((len(query["file"]) for query in definition["queries"].values()), default=0)
    for query in definition["queries"].values():
        sources = []
        for bind in query["binds"]:
            if bind.upper() in items:
                sources.append(f":{bind} = Page Item {items[bind.upper()]}")
            elif bind in query.get("refs", []):
                owner = owners.get(bind.upper())
                sources.append(f":{bind} = columna de {owner or 'otra consulta'} (fila actual; lo pone el motor)")
            else:
                sources.append(f":{bind}")
        lines.append(f"   {query['file']:<{width}}  " + ("; ".join(sources) or "sin binds"))
    return "\n".join(lines)
