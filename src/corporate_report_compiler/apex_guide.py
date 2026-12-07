"""Instrucciones de publicación en APEX y esqueletos de proyecto.

Este módulo no amplía el contrato: solo describe, a partir de un resultado ya
validado, qué archivo va a cada lugar de APEX, y genera un proyecto inicial
(``.report.json`` + ``.sql``) a partir de los marcadores de un DOCX.
"""

from __future__ import annotations

from dataclasses import dataclass
import json
from pathlib import Path
import re

from .compiler import CompilationResult
from .diagnostics import Diagnostics
from .docx_reader import read_template
from .model import TemplateModel
from .project import PROJECT_SCHEMA


PAGE_PLACEHOLDER = "XX"
ITEM_TYPES = {
    "VARCHAR2": "Text Field (o Select List si el filtro usa un LOV)",
    "NUMBER": "Number Field (o Select List: el return value del LOV)",
    "DATE": "Date Picker; misma máscara que format_mask",
    "TIMESTAMP": "Date Picker con hora; misma máscara que format_mask",
}


def _page_of(item: str) -> str:
    match = re.match(r"^P([0-9]+|XX)_", item)
    if match is None:
        return "?"
    page = match.group(1)
    return "0 (Global Page)" if page == "0" else page


def _table(rows: list[tuple[str, ...]]) -> list[str]:
    widths = [max(len(row[index]) for row in rows) for index in range(len(rows[0]))]
    lines = []
    for position, row in enumerate(rows):
        lines.append("  " + " | ".join(value.ljust(widths[index]) for index, value in enumerate(row)).rstrip())
        if position == 0:
            lines.append("  " + "-+-".join("-" * width for width in widths))
    return lines


def page_item_rows(result: CompilationResult) -> list[tuple[str, ...]]:
    """Filas (item, página, tipo APEX, uso, detalle) de los Page Items requeridos."""

    project = result.project
    if project is None:
        return []
    rows: list[tuple[str, ...]] = []
    for binding in project.bindings:
        detail = "obligatorio" if binding["required"] else "opcional"
        if binding.get("format_mask"):
            detail += f"; máscara {binding['format_mask']}"
        rows.append(
            (
                binding["item"],
                _page_of(binding["item"]),
                ITEM_TYPES.get(binding["type"], binding["type"]),
                f"bind :{binding['bind']} ({binding['type']})",
                detail,
            )
        )
    for field in project.fields:
        if field["source"] == "ITEM":
            rows.append(
                (
                    field["item"],
                    _page_of(field["item"]),
                    ITEM_TYPES.get(field["type"], field["type"]),
                    f"{{{{FIELD:{field['name']}}}}} del DOCX",
                    "texto del encabezado o pie",
                )
            )
    if project.format_item:
        rows.append(
            (
                project.format_item,
                _page_of(project.format_item),
                "Select List o Radio Group",
                "formato de salida",
                "valores de retorno exactos: PDF, XLSX (por defecto PDF)",
            )
        )
    if project.orientation_item:
        rows.append(
            (
                project.orientation_item,
                _page_of(project.orientation_item),
                "Select List o Radio Group",
                "orientación del papel del Word",
                "valores de retorno exactos: AUTO, PORTRAIT, LANDSCAPE",
            )
        )
    return rows


def expected_artifact(result: CompilationResult, name: str) -> Path | None:
    """Ruta de un archivo generado: la real si ya se compiló, o la que tendrá al compilar."""

    found = next((path for path in result.artifacts if path.name == name), None)
    if found is not None:
        return found
    from .workspace import workspace_outputs

    folders = workspace_outputs(result.project_path)
    if folders is None:
        return None
    generated, project_dir = folders
    return (project_dir if name == "apex_process.sql" or name.startswith("rpt_") else generated) / name


def process_code(result: CompilationResult) -> str | None:
    """Bloque PL/SQL del proceso APEX, generado en memoria (sirve también tras Validar)."""

    if not result.valid or result.definition is None:
        return None
    if result.kind == "layout":
        from .layout_compiler import build_layout_process

        return build_layout_process(result.definition)
    if result.project is None:
        return None
    from .emitter import build_apex_process

    return build_apex_process(result.definition, result.project)


def _project_items(result: CompilationResult) -> list[dict]:
    """Page Items del .report.json (aunque el proyecto tenga errores)."""

    try:
        raw = json.loads(Path(result.project_path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return []
    items = []
    for entry in raw.get("parameters") or raw.get("bindings") or []:
        if isinstance(entry, dict) and entry.get("item"):
            items.append({"item": str(entry["item"]).upper(), "type": str(entry.get("type") or "VARCHAR2").upper(),
                          "bind": str(entry.get("name") or entry.get("bind") or "").upper(),
                          "required": bool(entry.get("required")), "mask": entry.get("format_mask")})
    for field in raw.get("fields") or []:
        if isinstance(field, dict) and str(field.get("source", "")).upper() == "ITEM" and field.get("item"):
            items.append({"item": str(field["item"]).upper(), "type": str(field.get("type") or "VARCHAR2").upper(),
                          "bind": f"{{{{FIELD:{field.get('name')}}}}}", "required": False,
                          "mask": field.get("format_mask")})
    for key, values in (("format_item", "PDF, XLSX"), ("orientation_item", "AUTO, PORTRAIT, LANDSCAPE")):
        if raw.get(key):
            items.append({"item": str(raw[key]).upper(), "type": "LIST", "bind": key, "required": False,
                          "mask": values})
    return items


def _process_steps(button: str, process: Path | None) -> list[str]:
    """Botón, Reload on Submit y proceso donde se pega el código APEX."""

    return [
        f"  Botón: en la región de filtros, clic derecho > Create Button. Button Name: {button};",
        "    Behavior > Action: Submit Page. (No use Dynamic Action ni «Execute Server-side Code».)",
        "  Página: clic en el nombre de la página (raíz del árbol) > Advanced > Reload on Submit: Always.",
        "    Con «Only for Success» la descarga falla (el navegador espera JSON).",
        "  Proceso: pestaña Processing > Processes > clic derecho > Create Process.",
        "    Identification > Type: Execute Code; Source > Location: Local Database; Language: PL/SQL.",
        "    Source > PL/SQL Code: pegue el bloque completo (botón «Copiar código APEX») o el",
        f"    contenido de {process or 'apex_process.sql'}.",
        f"    Server-side Condition > When Button Pressed: {button}.",
        "    Si hay varios botones de descarga en la página, cree un proceso por reporte y",
        "    seleccione en cada proceso solo su botón en When Button Pressed.",
        "    Security > Authorization Scheme: el mismo de la página.",
        "  No agregue Branches después del proceso: la descarga termina la petición.",
    ]


def _viewer_name(result: CompilationResult) -> str | None:
    """Nombre del Ajax Callback si el reporte se ve en una pestaña (disposition viewer)."""

    report = (result.definition or {}).get("report", {})
    if result.kind != "layout" or report.get("disposition") != "viewer":
        return None
    from .layout_compiler import viewer_process_name

    return viewer_process_name(report)


def _viewer_steps(name: str, process: Path | None) -> list[str]:
    """Botón con Dynamic Action y proceso Ajax Callback del modo viewer (RPT_VISOR)."""

    source = process or "apex_process.sql"
    return [
        "  Una sola vez por parsing schema: sql\\modo_layout\\rpt_visor.sql en SQL Scripts (tabla,",
        "    paquete RPT_VISOR, servicio ORDS y job que borra los PDF a los 10 minutos).",
        "    Requiere ORDS habilitado en el esquema.",
        "  Botón: en la región de filtros, clic derecho > Create Button. Button Name: VER;",
        "    Behavior > Action: Defined by Dynamic Action.",
        "  Dynamic Action: clic derecho en el botón > Create Dynamic Action (Event: Click).",
        "    En su acción (True): Action: Execute JavaScript Code; Settings > Code: pegue el JavaScript",
        f"    del inicio de {source}: lo que está entre /* y */, sin esas marcas.",
        "  Proceso: pestaña Processing > Ajax Callback > clic derecho > Create Process.",
        f"    Name: {name} (exactamente: el JavaScript lo llama por ese nombre).",
        "    Identification > Type: Execute Code; Source > Language: PL/SQL; PL/SQL Code: pegue el",
        f"    bloque completo (botón «Copiar código APEX») o el contenido de {source}.",
        "    Security > Authorization Scheme: el mismo de la página.",
        "  No hace falta Submit ni Reload on Submit: la página no se recarga.",
    ]


def _viewer_result() -> str:
    return ("se abre una pestaña con el PDF; al guardarlo propone su nombre. Al cerrar la pestaña "
            "se borra del servidor.")


def _troubleshooting(layout: bool) -> list[str]:
    """Errores típicos al pulsar el botón y cómo resolverlos en APEX."""

    lines = [
        "SI FALLA AL PULSAR EL BOTÓN",
        "-" * 27,
        "  «Session state protection violation ... protected page item P<n>_X»",
        "  (APEX.SESSION_STATE.ITEM_VALUE_PROTECTION):",
        "    Submit Page envía TODOS los items de la página, no solo los del reporte. APEX rechaza el envío",
        "    (antes de ejecutar el proceso) si un item protegido cambió de valor en el navegador después de",
        "    cargar la página: Dynamic Action, Set Value, JavaScript, cascada de LOV... Según el tipo del item:",
        "    - Hidden: Settings > Value Protected: Off.",
        "    - Display Only: Settings > Send on Page Submit: No (si el servidor no necesita su valor).",
        "    - Otros (Text Field, Select List...): Security > Session State Protection: Unrestricted.",
        "    Repítalo con cada item que nombre el error. Si el valor sirve para restringir datos (por",
        "    ejemplo, el código del usuario), no quite la protección: calcúlelo en el servidor",
        "    (Computation o proceso Before Header) para que no cambie en el navegador.",
    ]
    if layout:
        lines += [
            "  «PLS-00302: component 'TXT' (o NUM, SET_NUM...) must be declared» al instalar el package:",
            "    RPT_LAYOUT instalado es anterior a esta versión de la herramienta. Vuelva a ejecutar",
            "    sql\\modo_layout (rpt_pdf.pks, rpt_pdf.pkb, rpt_layout.pks, rpt_layout.pkb) y luego el package.",
            "  «PLS-00201: identifier ... must be declared» al pulsar el botón o al instalar el package:",
            "    falta el package del reporte o una función de la base de datos que usan las fórmulas.",
            "  «No se pudo generar el reporte: sqlerrm:ORA-06550 ... PLS-...» (botón VER):",
            "    el código del proceso Ajax Callback no compila. Vuelva a copiarlo completo desde la ventana",
            "    (debe terminar en end;, sin nada después) y revise que el package esté VALID.",
        ]
    return lines


def _download_button(result: CompilationResult) -> str:
    report = (result.definition or {}).get("report", {})
    return "DESCARGAR" if result.kind == "layout" else f"DOWNLOAD_{report.get('id') or 'REPORTE'}"


def build_paste_instructions(result: CompilationResult, code: str) -> str:
    """Qué hacer con el código recién copiado: dónde pegarlo en APEX y qué debe existir antes."""

    layout = result.kind == "layout"
    package = ((result.definition or {}).get("report", {}).get("package") or "rpt_<reporte>").lower()
    process = expected_artifact(result, "apex_process.sql")
    items = [item for item in _project_items(result) if not item["item"].startswith("P0_")]
    pages = sorted({_page_of(item["item"]) for item in items})
    page = ", ".join(pages) if pages else "<la página del reporte>"
    button = _download_button(result)
    viewer = _viewer_name(result)
    lines = [
        "CÓDIGO APEX COPIADO AL PORTAPAPELES",
        "=" * 35,
        f"Proyecto: {result.project_path}",
        f"Se copió el bloque PL/SQL del proceso ({len(code.splitlines())} líneas). Va en un Process de la "
        f"página {page}.",
        "",
        "ANTES DE PEGARLO (si aún no lo hizo)",
        "-" * 36,
    ]
    if layout:
        package_file = expected_artifact(result, f"{package}.sql")
        lines += [
            "  1. Motor común RPT_PDF y RPT_LAYOUT instalados en el parsing schema (una sola vez):",
            "     @sql\\modo_layout\\install.sql, o los 4 archivos de sql\\modo_layout en SQL Scripts.",
            f"  2. Package del reporte {package.upper()} instalado y VALID. Ejecútelo cada vez que compile:",
            f"     {package_file or package + '.sql'}",
            "     (SQL Workshop > SQL Scripts > Upload > Run, o F5 en SQL Developer). El proceso lo llama:",
            "     sin él, APEX muestra «PLS-00201: identifier must be declared».",
            "     El package se genera al pulsar Compilar, no con Validar.",
        ]
    else:
        lines += [
            "  1. Package común PKG_CORPORATE_REPORTS instalado en el parsing schema (una sola vez):",
            "     sql\\modo_simple\\pkg_corporate_reports.sql en SQL Workshop > SQL Scripts > Upload > Run.",
        ]
    lines.append(f"  {3 if layout else 2}. Page Items creados en la página {page} con estos nombres exactos:")
    lines += [f"       {item['item']}" for item in items] or ["       (ninguno: el reporte no tiene filtros)"]
    global_items = [item for item in _project_items(result) if item["item"].startswith("P0_")]
    if global_items:
        lines.append(f"  {4 if layout else 3}. En la Global Page (página 0), listas de selección:")
        lines += [f"       {item['item']}  (valores {item['mask']})" for item in global_items]
    lines += [
        "",
        f"DÓNDE PEGARLO (Page Designer de la página {page})",
        "-" * 46,
        *(_viewer_steps(viewer, process) if viewer else _process_steps(button, process)),
        "",
        "PROBAR",
        "-" * 6,
        "  Ejecute la página, complete los filtros y pulse el botón: "
        + (_viewer_result() if viewer else "debe descargarse el "
           + ("PDF." if layout else "PDF (o el XLSX si eligió ese formato).")),
        "  Si cambia el Word o el proyecto: Compilar, "
        + ("volver a ejecutar el package y " if layout else "")
        + "volver a copiar y pegar este código.",
        "",
        *_troubleshooting(layout),
        "",
        "La guía completa (Global Page, tipos de item, verificación): botón «Instrucciones APEX detalladas» de arriba.",
    ]
    return "\n".join(lines)


def build_detailed_instructions(result: CompilationResult) -> str:
    """Instrucciones detalladas para publicar el reporte en APEX 24.2, según el modo."""

    layout = result.kind == "layout"
    definition = result.definition or {}
    report = definition.get("report", {})
    package = (report.get("package") or "rpt_<reporte>").lower()
    process = expected_artifact(result, "apex_process.sql")
    package_file = expected_artifact(result, f"{package}.sql") if layout else None
    items = _project_items(result)
    global_items = [item for item in items if item["item"].startswith("P0_")]
    page_items = [item for item in items if not item["item"].startswith("P0_")]
    pages = sorted({_page_of(item["item"]) for item in page_items}) or ["<su página>"]
    page = pages[0]
    button = "DESCARGAR" if layout else f"DOWNLOAD_{report.get('id') or definition.get('report', {}).get('id', 'REPORTE')}"
    mode = ("LAYOUT (motor PDF en PL/SQL: RPT_PDF + RPT_LAYOUT + package del reporte; solo PDF)" if layout
            else "SIMPLE (APEX_DATA_EXPORT con PKG_CORPORATE_REPORTS; PDF y XLSX)")

    lines = [
        "INSTRUCCIONES DETALLADAS PARA APEX 24.2",
        "=" * 39,
        f"Proyecto: {result.project_path}",
        f"Modo: {mode}",
        "",
    ]
    if not result.valid:
        lines += ["ATENCIÓN: el proyecto tiene errores. Corríjalos y pulse Validar o Compilar; mientras tanto",
                  "estas instrucciones son orientativas.", ""]
    lines += [
        "DÓNDE SE EJECUTA CADA SQL",
        "-" * 25,
        "Todo se ejecuta conectado al PARSING SCHEMA de la aplicación APEX (el esquema dueño de las tablas",
        "que usa el reporte; en APEX: Shared Components > Security Attributes > Parsing Schema).",
        "  - SQL Workshop > SQL Scripts > Upload > (elegir archivo) > Run: recomendado; admite archivos con",
        "    varios bloques terminados en «/». Revise el resultado: «Statements Processed» sin errores.",
        "  - SQL Developer: abra el archivo y use «Run Script» (F5), no «Run Statement» (Ctrl+Enter).",
        "  - SQL*Plus o SQLcl: @ruta\\archivo.sql (los install.sql están pensados para esto).",
        "  - NO use SQL Workshop > SQL Commands: ejecuta una sola sentencia y no sirve para packages.",
        "Después de instalar, verifique en SQL Commands:",
    ]
    objects = "'RPT_PDF','RPT_LAYOUT','" + package.upper() + "'" if layout else "'PKG_CORPORATE_REPORTS'"
    lines += [
        f"  select object_name, object_type, status from user_objects where object_name in ({objects});",
        "  (todos VALID; si alguno queda INVALID: select * from user_errors order by name, sequence;)",
        "",
        "PASO 1. UNA SOLA VEZ POR PARSING SCHEMA: el motor común",
        "-" * 54,
    ]
    if layout:
        lines += [
            "  En SQL Scripts suba y ejecute, EN ESTE ORDEN:",
            "    sql\\modo_layout\\rpt_zlib.sql   (Java: comprime el PDF; sin Java, omítalo)",
            "    sql\\modo_layout\\rpt_pdf.pks",
            "    sql\\modo_layout\\rpt_pdf.pkb",
            "    sql\\modo_layout\\rpt_layout.pks",
            "    sql\\modo_layout\\rpt_layout.pkb",
            "  o, en SQL*Plus/SQLcl/SQL Developer (F5): @sql\\modo_layout\\install.sql",
            "  Vuelva a hacerlo solo cuando se actualice la herramienta (cambian esos archivos).",
            "",
            "PASO 2. CADA VEZ QUE COMPILE: el package del reporte",
            "-" * 52,
            f"  Archivo: {package_file or package + '.sql'}",
            "  Súbalo y ejecútelo en SQL Scripts (o F5 en SQL Developer). Debe quedar VALID.",
            "  Si las fórmulas convertidas de Oracle Reports llaman a funciones de la base de datos, esas",
            "  funciones deben existir en el parsing schema (o tener sinónimo y permiso EXECUTE).",
        ]
    else:
        lines += [
            "  Archivo: sql\\modo_simple\\pkg_corporate_reports.sql",
            "  Súbalo y ejecútelo en SQL Scripts (o @sql\\modo_simple\\install.sql en SQL*Plus/SQLcl).",
            "",
            "PASO 2. CADA VEZ QUE COMPILE",
            "-" * 27,
            "  No hay SQL que instalar: todo va dentro del proceso (paso 5).",
        ]
    lines += ["", "PASO 3. PAGE GLOBAL (página 0)", "-" * 30]
    if global_items:
        lines += [
            "  Si la aplicación no tiene Global Page: Create Page > Global Page (queda como página 0).",
            "  En Page Designer de la página 0: Rendering > Body > clic derecho > Create Region",
            "  (Type: Static Content, por ejemplo «Opciones del reporte»). Para que solo aparezca en las",
            f"  páginas de reportes: Server-side Condition > Current Page Is Contained Within Expression 1 = {page}.",
            "  Dentro de esa región cree (clic derecho en la región > Create Page Item):",
        ]
        for item in global_items:
            pairs = ("PDF / PDF, Excel / XLSX" if item["bind"] == "format_item"
                     else "Automática / AUTO, Vertical / PORTRAIT, Horizontal / LANDSCAPE")
            lines += [f"    {item['item']}: Identification > Type: Select List;",
                      f"      List of Values > Type: Static Values; pares Display Value / Return Value: {pairs}",
                      f"      (los Return Value deben ser exactamente {item['mask']})."]
    else:
        lines.append("  No se necesita nada en la página 0" + (" (el modo layout solo genera PDF)." if layout else "."))
    title = f"PASO 4. PÁGINA {page}: los filtros (Page Items)"
    lines += ["", title, "-" * len(title)]
    if page_items:
        lines += [
            f"  En Page Designer de la página {page}: Rendering > Body > clic derecho > Create Region",
            "  (Type: Static Content, por ejemplo «Filtros»). Dentro, clic derecho > Create Page Item:",
        ]
        for item in page_items:
            kind = ITEM_TYPES.get(item["type"], item["type"])
            extra = []
            if item["required"]:
                extra.append("Validation > Value Required: On")
            if item["mask"]:
                extra.append(f"Appearance > Format Mask: {item['mask']}")
            lines.append(f"    {item['item']}  ({kind})  -> {':' + item['bind'] if not item['bind'].startswith('{') else item['bind']}")
            if extra:
                lines.append("      " + "; ".join(extra))
        lines.append("  El nombre del item debe ser EXACTAMENTE el indicado: el proceso lo lee por nombre.")
    else:
        lines.append("  Ninguno: el reporte no tiene filtros.")
    viewer = _viewer_name(result)
    lines += ["", "PASO 5. BOTÓN Y PROCESO (misma página)", "-" * 38]
    lines += _viewer_steps(viewer, process) if viewer else _process_steps(button, process)
    lines += [
        "",
        "PASO 6. PROBAR",
        "-" * 14,
        "  Ejecute la página, complete los filtros y pulse el botón: "
        + (_viewer_result() if viewer else "debe descargarse el "
           + ("PDF." if layout else "PDF (y el XLSX si eligió formato).")),
        "  Pruebe filtros vacíos, uno que no devuelva filas y un usuario sin permiso.",
        "",
        *_troubleshooting(layout),
        "",
        "LO QUE NO SE SUBE A APEX",
        "-" * 24,
        "  El .docx, el .report.json, los q_*.sql / .sql fuente, layout.json o template.json,",
        "  validation.json y el XML de Reports: quedan en la carpeta del proyecto.",
    ]
    return "\n".join(lines)


def build_apex_guide(result: CompilationResult) -> str:
    """Guía paso a paso para publicar un reporte compilado en APEX 24.2."""

    if result.kind == "layout":
        from .layout_compiler import build_layout_guide

        return build_layout_guide(result)
    project = result.project
    if not result.valid or project is None or result.definition is None:
        return ""
    process = expected_artifact(result, "apex_process.sql")
    request = f"DOWNLOAD_{project.report_id}"[:255]
    lines = [
        "QUÉ SUBIR A APEX Y DÓNDE",
        "=" * 24,
        "",
        "1. Una sola vez por parsing schema: instalar el package común",
        "   Archivo: sql/modo_simple/pkg_corporate_reports.sql (de este proyecto).",
        "   Dónde: SQL Workshop > SQL Scripts > Upload > Run, conectado al parsing",
        "   schema de la aplicación (o @sql/modo_simple/install.sql desde SQLcl/SQL*Plus).",
        "   Verifique: PKG_CORPORATE_REPORTS y su body en estado VALID y sin filas en",
        "   USER_ERRORS. Si ya instaló este mismo archivo, omita este paso.",
        "",
        "2. Page Items que debe crear en la página (Page Designer > Items):",
    ]
    rows = page_item_rows(result)
    if rows:
        lines.extend(_table([("Page Item", "Página", "Tipo sugerido", "Uso", "Detalle"), *rows]))
        lines.append("   Active Session State Protection en los items de filtro cuando corresponda.")
    else:
        lines.append("   Ninguno: la consulta no usa binds ni campos ITEM.")
    lines += [
        "",
        "3. Columnas de la plantilla (deben existir como alias en el SELECT):",
    ]
    column_rows = [("Encabezado Word", "Alias SQL", "Ancho", "Impresa")]
    excluded = set(result.definition["excluded_columns"])
    for column in result.definition["columns"]:
        width = column["width"]
        width_text = width["mode"] + (f" {width['value']:g}" if "value" in width else "")
        column_rows.append((column["heading"], column["name"], width_text, "no" if column["name"] in excluded else "sí"))
    lines.extend(_table(column_rows))
    lines += [
        "",
        "4. Botón de descarga (Page Designer > Region > Create Button):",
        f"   Nombre: {request}; Action: Submit Page. No use una Dynamic Action Ajax:",
        "   la descarga necesita un envío completo de la página.",
        "   En los atributos de la página: Advanced > Reload on Submit: Always.",
        "   Con «Only for Success» el navegador espera JSON y la descarga falla.",
        "",
        "5. Proceso de descarga (Page Designer > Processing > Create Process):",
        "   Type: Execute Code; Language: PL/SQL.",
        "   Source > PL/SQL Code: pegue el contenido COMPLETO de:",
        f"     {process if process is not None else 'apex_process.sql (carpeta de salida)'}",
        "   (el bloque declare ... end; tal cual, sin editarlo a mano).",
        "   Execution > Point: Processing.",
        f"   Server-side Condition: When Button Pressed = {request}.",
        "   Si hay varios reportes en la página, cada uno necesita su propio proceso",
        "   condicionado con When Button Pressed = su botón de descarga.",
        "   Security > Authorization Scheme: el mismo que protege la página.",
        "",
        "6. Lo que NO se sube a APEX:",
        "   el .docx, el .report.json, el .sql fuente, template.json y validation.json.",
        "   Se conservan versionados en el repositorio de Informática.",
        "",
        "7. Antes de producción: esta validación es local. Pruebe en APEX 24.2 PDF y XLSX,",
        "   filtros vacíos y obligatorios, cero y muchas filas, y un usuario sin permiso",
        "   (ver Manual de uso, sección de pruebas obligatorias).",
    ]
    return "\n".join(lines)


@dataclass(frozen=True, slots=True)
class ProjectSkeleton:
    project: dict
    sql: str
    mapping: list[tuple[str, ...]]


def _unique(candidate: str, used: set[str], limit: int) -> str:
    value = candidate[:limit]
    counter = 2
    while value in used:
        suffix = f"_{counter}"
        value = candidate[: limit - len(suffix)] + suffix
        counter += 1
    used.add(value)
    return value


def _item_name(page: str, name: str, used: set[str]) -> str:
    return _unique(f"P{page}_{re.sub(r'[^A-Z0-9_]', '_', name.upper())}", used, 128)


def _bind_name(name: str, used: set[str]) -> str:
    # Prefijo F_: evita palabras reservadas de Oracle y nombres reservados de APEX.
    return _unique(f"F_{name.upper()}", used, 30)


def build_skeleton(template: TemplateModel, *, page: str = PAGE_PLACEHOLDER, report_id: str | None = None) -> ProjectSkeleton:
    """Proyecto inicial con un filtro opcional PXX_<ALIAS> por columna del DOCX."""

    page = page.strip().upper() or PAGE_PLACEHOLDER
    stem = template.source_path.stem
    identifier = report_id or re.sub(r"[^A-Z0-9_]", "_", stem.upper()).strip("_")
    if not identifier or not identifier[0].isalpha():
        identifier = f"R_{identifier}"
    identifier = identifier[:30]

    select_lines = []
    filters = []
    bindings = []
    used_items: set[str] = set()
    used_binds: set[str] = set()
    mapping: list[tuple[str, ...]] = [("Marcador DOCX", "Alias / bind SQL", "Page Item", "Uso")]
    for column in template.columns:
        # Alias y columna entre comillas: válidos aunque coincidan con una
        # palabra reservada (DATE, LEVEL, SELECT…). Reemplace t."X" por la
        # columna real de la tabla.
        source_column = f't."{column.name}"'
        select_lines.append(f'       {source_column} as "{column.name}"')
        item = _item_name(page, column.name, used_items)
        bind = _bind_name(column.name, used_binds)
        filters.append(f"(:{bind} is null or {source_column} = :{bind})")
        bindings.append({"bind": bind, "item": item, "type": "VARCHAR2", "required": False})
        mapping.append((f"{{{{COLUMN:{column.name}}}}} ({column.heading})", f":{bind}", item, "filtro opcional"))

    fields = []
    for name in template.fields:
        item = _item_name(page, name, used_items)
        fields.append({"name": name, "source": "ITEM", "item": item, "type": "VARCHAR2"})
        mapping.append((f"{{{{FIELD:{name}}}}}", "-", item, "texto en encabezado/pie"))

    sql_lines = ["select " + select_lines[0].strip() + ("," if len(select_lines) > 1 else "")]
    for index, line in enumerate(select_lines[1:], start=1):
        sql_lines.append(line + ("," if index < len(select_lines) - 1 else ""))
    sql_lines.append("  from tabla_origen t")
    for index, condition in enumerate(filters):
        sql_lines.append((" where " if index == 0 else "   and ") + condition)
    sql = "\n".join(sql_lines) + "\n"

    project = {
        "schema": PROJECT_SCHEMA,
        "report_id": identifier,
        "template": template.source_path.name,
        "query_file": f"{stem}.sql",
        "title": re.sub(r"\s+", " ", stem.replace("_", " ")).strip() or "Reporte",
        "file_name": re.sub(r"[^A-Za-z0-9_-]+", "_", stem).strip("_") or "reporte",
        "orientation": "AUTO",
        "bindings": bindings,
        "fields": fields,
        "excluded_columns": [],
        "column_widths": [],
    }
    return ProjectSkeleton(project=project, sql=sql, mapping=mapping)


def write_skeleton(docx_path: Path, *, page: str = PAGE_PLACEHOLDER) -> tuple[Diagnostics, ProjectSkeleton | None, tuple[Path, ...]]:
    """Lee el DOCX y escribe ``<nombre>.report.json`` y ``<nombre>.sql`` a su lado.

    Nunca sobrescribe archivos existentes: devuelve un diagnóstico si ya están.
    """

    diagnostics = Diagnostics(strict=True)
    template = read_template(Path(docx_path).resolve(), diagnostics)
    if template is None:
        return diagnostics, None, ()
    skeleton = build_skeleton(template, page=page)
    project_path = template.source_path.with_name(f"{template.source_path.stem}.report.json")
    sql_path = template.source_path.with_name(skeleton.project["query_file"])
    existing = [path for path in (project_path, sql_path) if path.exists()]
    if existing:
        for path in existing:
            diagnostics.error("GUIDE-001", "El archivo ya existe; no se sobrescribe.", location=str(path))
        return diagnostics, skeleton, ()
    sql_path.write_text(skeleton.sql, encoding="utf-8", newline="\n")
    project_path.write_text(
        json.dumps(skeleton.project, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    return diagnostics, skeleton, (project_path, sql_path)


def format_skeleton(skeleton: ProjectSkeleton, files: tuple[Path, ...], page: str) -> str:
    lines = ["PROYECTO INICIAL GENERADO DESDE EL DOCX", "=" * 39, ""]
    lines += [f"  {path}" for path in files]
    lines += ["", "Mapeo de marcadores del DOCX a Page Items:"]
    lines += _table(skeleton.mapping)
    lines += [""]
    if page.strip().upper() in {"", PAGE_PLACEHOLDER}:
        lines += [
            f"Los items usan el prefijo P{PAGE_PLACEHOLDER}_: reemplace {PAGE_PLACEHOLDER} por el número de",
            "página APEX en el .report.json (por ejemplo P42_). Hasta entonces la",
            "validación lo informará como Page Item no válido.",
        ]
    lines += [
        "Siguientes pasos:",
        '1. En el .sql, reemplace tabla_origen y las columnas t."ALIAS" por las reales;',
        "   para LOV, haga JOIN y devuelva el display value con el alias del DOCX.",
        "2. Elimine los filtros y bindings que no necesite (deben coincidir 1 a 1).",
        "3. Ajuste título, file_name y column_widths en el .report.json.",
        "4. Valide y luego compile.",
    ]
    return "\n".join(lines)


# ------------------------------------------------------------------ paso a paso (ventana)
SQL_ROOT = Path(__file__).resolve().parents[2] / "sql"
SCOPES = {
    "schema": "Una vez por esquema",
    "page": "Una vez por página",
    "compile": "Se repite si cambia al compilar",
    "change": "Si cambian los filtros",
}


def _fingerprint(*parts: object) -> str:
    """Huella corta de lo que el paso instala o pega: si cambia, el paso marcado vuelve a quedar pendiente."""

    import hashlib

    digest = hashlib.sha256()
    for part in parts:
        if isinstance(part, Path):
            try:
                digest.update(part.read_bytes())
            except OSError:
                digest.update(b"<sin archivo>")
        else:
            digest.update(json.dumps(part, ensure_ascii=False, sort_keys=True, default=str).encode("utf-8"))
        digest.update(b"\x00")
    return digest.hexdigest()[:16]


def _verify_sql(names: list[str]) -> str:
    listed = ", ".join(f"'{name}'" for name in names)
    return (f"select object_name, object_type, status\n  from user_objects\n where object_name in ({listed})\n"
            " order by object_name, object_type;")


def _step(identifier: str, title: str, scope: str, why: str, do: list[str], key: str, *,
          check: str | None = None, copy: list[tuple[str, str]] | None = None,
          open_folder: str | None = None) -> dict:
    return {"id": identifier, "title": title, "scope": scope, "scope_text": SCOPES[scope], "why": why, "do": do,
            "check": check, "copy": [{"label": label, "text": text} for label, text in (copy or []) if text],
            "open": open_folder, "key": key}


def build_apex_steps(result: CompilationResult) -> dict:
    """Los pasos para llevar el reporte a APEX 24.2, con lo que se copia en cada uno.

    Cada paso tiene una huella (``key``) de lo que instala o pega: la ventana guarda qué pasos se
    marcaron con qué huella, y un paso marcado vuelve a pendiente cuando su contenido cambia
    (por ejemplo, el package después de recompilar)."""

    code = process_code(result)
    if code is None:
        return {"steps": []}
    layout = result.kind == "layout"
    definition = result.definition or {}
    report = definition.get("report", {})
    viewer = _viewer_name(result)
    items = _project_items(result)
    page_items = [item for item in items if not item["item"].startswith("P0_")]
    global_items = [item for item in items if item["item"].startswith("P0_")]
    pages = sorted({_page_of(item["item"]) for item in page_items} - {"?"})
    page = pages[0] if pages else None
    page_text = f"la página {page}" if page else "la página del reporte"
    steps: list[dict] = []

    # 1. Motor común (una vez por esquema).
    if layout:
        engine = SQL_ROOT / "modo_layout"
        files = ["rpt_zlib.sql", "rpt_pdf.pks", "rpt_pdf.pkb", "rpt_layout.pks", "rpt_layout.pkb"]
        steps.append(_step(
            "engine", "Instalar el motor PDF", "schema",
            "Los reportes en modo layout dibujan el PDF con los packages RPT_PDF y RPT_LAYOUT. "
            "Se instalan una sola vez en el parsing schema de la aplicación (el esquema dueño de las tablas; "
            "en APEX: Shared Components > Security Attributes > Parsing Schema).",
            ["En APEX: SQL Workshop > SQL Scripts > Upload. Suba y ejecute (Run), en este orden:",
             *[f"   {name}" for name in files],
             "rpt_zlib.sql es Java (comprime el PDF): si la base no tiene Java, omítalo.",
             "Alternativa: en SQL Developer abra install.sql y ejecútelo con F5 (Run Script).",
             "Si ya lo instaló para otro reporte, márquelo hecho: solo se repite al actualizar la herramienta."],
            _fingerprint(*(engine / name for name in files)),
            check=_verify_sql(["RPT_PDF", "RPT_LAYOUT"]),
            copy=[("Copiar la ruta de la carpeta", str(engine))], open_folder="engine"))
        if viewer:
            steps.append(_step(
                "visor", "Instalar el visor de PDF", "schema",
                "Para ver el PDF en una pestaña, el servidor lo guarda unos minutos y lo entrega por ORDS. "
                "Requiere ORDS habilitado en el esquema (SQL Workshop > RESTful Services).",
                ["SQL Workshop > SQL Scripts > Upload: suba rpt_visor.sql y ejecútelo (Run).",
                 "Crea la tabla, el package RPT_VISOR, el servicio ORDS y un job que borra los PDF a los 10 minutos."],
                _fingerprint(engine / "rpt_visor.sql"),
                check=_verify_sql(["RPT_VISOR"]),
                copy=[("Copiar la ruta de rpt_visor.sql", str(engine / "rpt_visor.sql"))], open_folder="engine"))
    else:
        engine_file = SQL_ROOT / "modo_simple" / "pkg_corporate_reports.sql"
        steps.append(_step(
            "engine", "Instalar el package común", "schema",
            "Los reportes en modo tabla usan PKG_CORPORATE_REPORTS (APEX_DATA_EXPORT). "
            "Se instala una sola vez en el parsing schema de la aplicación.",
            ["SQL Workshop > SQL Scripts > Upload: suba pkg_corporate_reports.sql y ejecútelo (Run).",
             "Si ya lo instaló para otro reporte, márquelo hecho."],
            _fingerprint(engine_file), check=_verify_sql(["PKG_CORPORATE_REPORTS"]),
            copy=[("Copiar la ruta del archivo", str(engine_file))], open_folder="engine"))

    # 2. Package del reporte (cada compilación).
    if layout:
        package = (report.get("package") or "rpt_reporte").lower()
        package_file = expected_artifact(result, f"{package}.sql")
        exists = package_file is not None and package_file.exists()
        steps.append(_step(
            "package", f"Instalar el package {package.upper()}", "compile",
            "Contiene las consultas y el diseño de este reporte. Cada vez que compile cambia: vuelva a "
            "ejecutarlo para que APEX use la versión nueva.",
            ["SQL Workshop > SQL Scripts > Upload: suba este archivo y ejecútelo (Run):",
             f"   {package_file or package + '.sql'}",
             "En el resultado debe decir «Statements Processed» sin errores."
             + ("" if exists else " (Aún no existe: se genera al pulsar Compilar.)")],
            _fingerprint(package_file) if package_file else "pendiente",
            check=_verify_sql([package.upper()]) + "\n-- Si sale INVALID: select * from user_errors order by name, sequence;",
            copy=[("Copiar la ruta del archivo", str(package_file) if package_file else "")], open_folder="project"))

    # 3. La página.
    steps.append(_step(
        "page", f"Tener {page_text}", "page",
        "Los nombres de los Page Items llevan el número de la página (P" + (page or "N") + "_…): el reporte "
        "lee los filtros de esa página.",
        ["Si la página no existe: App Builder > su aplicación > Create Page > Blank Page; "
         + (f"Page Number: {page}." if page else "use el número que llevan los Page Items."),
         "Si ya existe, ábrala en Page Designer.",
         "Si usa otro número de página, cambie los nombres en Proyecto > Page Items (en esta ventana) "
         "de esta ventana y vuelva a compilar."],
        _fingerprint(page)))

    # 4. Page Items.
    if page_items or global_items:
        lines = [f"En Page Designer de {page_text}: Rendering > Body > clic derecho > Create Region "
                 "(Type: Static Content, por ejemplo «Filtros»).",
                 "Dentro de la región, clic derecho > Create Page Item, uno por fila (el nombre debe ser exacto):"]
        for item in page_items:
            detail = ITEM_TYPES.get(item["type"], item["type"])
            extras = []
            if item["required"]:
                extras.append("Value Required: On")
            if item["mask"]:
                extras.append(f"Format Mask: {item['mask']}")
            lines.append(f"   {item['item']} — {detail}" + (f" ({'; '.join(extras)})" if extras else ""))
        for item in global_items:
            lines.append(f"   {item['item']} — en la Global Page (página 0): Select List con valores {item['mask']}")
        steps.append(_step(
            "items", "Crear los filtros (Page Items)", "change",
            "El reporte toma el valor de cada filtro desde estos campos de la página.",
            lines, _fingerprint(items),
            copy=[("Copiar los nombres", "\n".join(item["item"] for item in items))]))

    # 5. Botón (y Dynamic Action en el modo viewer).
    if viewer:
        from .layout_compiler import viewer_button_js

        steps.append(_step(
            "button", "Crear el botón VER y su acción", "page",
            "El botón abre una pestaña y le pide el PDF al servidor sin recargar la página.",
            ["En la región de filtros: clic derecho > Create Button. Button Name: VER.",
             "Behavior > Action: Defined by Dynamic Action.",
             "Clic derecho en el botón > Create Dynamic Action (Event: Click).",
             "En la acción True: Action: Execute JavaScript Code; Settings > Code: pegue el JavaScript "
             "(botón «Copiar el JavaScript»)."],
            _fingerprint(viewer_button_js(definition)),
            copy=[("Copiar el JavaScript", viewer_button_js(definition)), ("Copiar «VER»", "VER")]))
    else:
        button = _download_button(result)
        steps.append(_step(
            "button", f"Crear el botón {button}", "page",
            "El botón envía la página; el proceso del paso siguiente responde con el archivo.",
            [f"En la región de filtros: clic derecho > Create Button. Button Name: {button}.",
             "Behavior > Action: Submit Page (no use Dynamic Action).",
             "Clic en el nombre de la página (raíz del árbol) > Advanced > Reload on Submit: Always.",
             "Con «Only for Success» la descarga falla: el navegador espera JSON."],
            _fingerprint(button), copy=[("Copiar el nombre", button)]))

    # 6. Proceso.
    if viewer:
        steps.append(_step(
            "process", f"Crear el proceso {viewer}", "compile",
            "Genera el PDF en el servidor. El JavaScript del botón lo llama por su nombre: debe ser exacto.",
            ["Pestaña Processing (segundo ícono del panel izquierdo) > Ajax Callback > clic derecho > Create Process.",
             f"Name: {viewer}. Type: Execute Code; Language: PL/SQL.",
             "PL/SQL Code: pegue el proceso completo (botón «Copiar el proceso»).",
             "Security > Authorization Scheme: el mismo de la página.",
             "Si ya existe, reemplace todo el código: cambia al compilar."],
            _fingerprint(code), copy=[("Copiar el proceso", code), ("Copiar el nombre", viewer)]))
    else:
        button = _download_button(result)
        steps.append(_step(
            "process", "Crear el proceso de descarga", "compile",
            "Genera el archivo en el servidor y lo envía al navegador cuando se pulsa el botón.",
            ["Pestaña Processing > Processes > clic derecho > Create Process.",
             "Type: Execute Code; Language: PL/SQL. PL/SQL Code: pegue el proceso (botón «Copiar el proceso»).",
             f"Server-side Condition > When Button Pressed: {button}.",
             "Security > Authorization Scheme: el mismo de la página.",
             "No agregue Branches después del proceso. Si ya existe, reemplace todo el código: cambia al compilar."],
            _fingerprint(code), copy=[("Copiar el proceso", code)]))

    # 7. Probar.
    steps.append(_step(
        "test", "Probar el reporte", "compile",
        "Confirma que todo lo anterior quedó bien conectado.",
        ["Ejecute la página (Run), complete los filtros y pulse el botón: "
         + (_viewer_result() if viewer else "debe descargarse el " + ("PDF." if layout else "archivo.")),
         "Pruebe también filtros vacíos, uno que no devuelva filas y un usuario sin permiso.",
         "Si falla, vea «Si algo falla» al final de esta ventana."],
        _fingerprint(code, *([expected_artifact(result, f"{(report.get('package') or '').lower()}.sql")]
                             if layout else []))))
    return {"steps": steps, "page": page, "viewer": bool(viewer), "layout": layout,
            "disposition": report.get("disposition", "attachment") if layout else None,
            "troubleshooting": _troubleshooting(layout)[2:], "guide": build_apex_guide(result)}
