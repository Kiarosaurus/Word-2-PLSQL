from __future__ import annotations

import argparse
from contextlib import contextmanager
import json
from pathlib import Path
import re
import sys
import traceback
from typing import Iterator, Sequence

from . import __version__
from .compiler import CompilationResult, compile_project, validate_project
from .workspace import (
    PAGE_PLACEHOLDER,
    find_project_file,
    format_import,
    format_size,
    import_docx,
    remove_temporary,
    temporary_files,
    workspace_outputs,
)


# Códigos de salida (los mismos en todos los comandos; ver el Manual de uso, sección 13).
EXIT_OK = 0                 # correcto
EXIT_INVALID = 1            # la plantilla, el proyecto o el SQL tienen errores
EXIT_USAGE = 2              # uso incorrecto: opción mal escrita, proyecto o versión inexistente
EXIT_IO = 3                 # no se pudo leer o escribir un archivo (por ejemplo, el Word está abierto)
EXIT_INTERNAL = 4           # error interno: repetir con --debug

EXIT_CODES = (
    "Códigos de salida: 0 correcto · 1 la plantilla, el proyecto o el SQL tienen errores · "
    "2 uso incorrecto, proyecto o versión inexistente · 3 no se pudo leer o escribir un archivo "
    "(por ejemplo, el Word está abierto) · 4 error interno (repita con --debug)."
)
PROJECT_HELP = ("Carpeta del proyecto, su .report.json o su Word. "
                "Ejemplo: --project \"proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS\".")
PROJECTS_DIR_HELP = "Carpeta de proyectos (por defecto proyectos\\ del compilador)."
JSON_HELP = "Imprime un único objeto JSON en la salida estándar (ok, exit, diagnostics, data)."
DEBUG_HELP = "Muestra el detalle técnico (traceback) ante un error interno."

# Textos de argparse en español (encabezados de la ayuda y errores de uso).
_ARGPARSE_ES = {
    "usage: ": "uso: ",
    "positional arguments": "argumentos",
    "options": "opciones",
    "show this help message and exit": "muestra esta ayuda y termina",
    "show program's version number and exit": "muestra la versión y termina",
    "%(prog)s: error: %(message)s\n": "%(prog)s: error: %(message)s\n",
    "the following arguments are required: %s": "faltan estas opciones obligatorias: %s",
    "unrecognized arguments: %s": "opciones desconocidas: %s",
    "invalid choice: %(value)r (choose from %(choices)s)": "valor no válido: %(value)r (elija entre %(choices)s)",
    "argument %(argument_name)s: %(message)s": "opción %(argument_name)s: %(message)s",
    "expected one argument": "falta el valor",
    "expected at most one argument": "admite a lo sumo un valor",
    "expected at least one argument": "falta al menos un valor",
    "not allowed with argument %s": "no se puede usar junto con %s",
    "one of the arguments %s is required": "falta una de estas opciones: %s",
    "ambiguous option: %(option)s could match %(matches)s": "opción ambigua: %(option)s puede ser %(matches)s",
    "invalid %(type)s value: %(value)r": "valor no válido: %(value)r",
    "ignored explicit argument %r": "no admite valor: %r",
}


@contextmanager
def _spanish_argparse() -> Iterator[None]:
    """Mientras se arma y se lee la línea de comandos, argparse habla en español."""

    original, original_plural = argparse._, argparse.ngettext
    argparse._ = lambda text: _ARGPARSE_ES.get(text, text)
    argparse.ngettext = lambda one, many, count: _ARGPARSE_ES.get(one if count == 1 else many,
                                                                  one if count == 1 else many)
    try:
        yield
    finally:
        argparse._, argparse.ngettext = original, original_plural


def _command(commands, name: str, help_text: str, examples: str, *,
             aliases: Sequence[str] = ()) -> argparse.ArgumentParser:
    return commands.add_parser(
        name, aliases=list(aliases), help=help_text, description=help_text,
        epilog=f"Ejemplos:\n{examples}\n\n{EXIT_CODES}",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )


def _add_debug(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--debug", action="store_true", help=DEBUG_HELP)


def _add_validation_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--strict",
        dest="strict",
        action="store_true",
        default=True,
        help="Rechaza formato no representable (predeterminado).",
    )
    mode.add_argument(
        "--compatible",
        dest="strict",
        action="store_false",
        help="Acepta aproximaciones documentadas como advertencias.",
    )
    parser.add_argument("--json", action="store_true", help="Imprime el resultado y los diagnósticos como JSON.")
    _add_debug(parser)
    parser.add_argument("--aceptar-sql", action="store_true",
                        help="Compila aunque la revisión diga que el SQL no devuelve una columna que usa el Word "
                             "(SQL-REV-010/011): los errores quedan como advertencias y la versión no cuenta como válida.")
    parser.add_argument("--revision", action="store_true",
                        help="Si el Word tiene marcadores con problemas, crea <plantilla>.revision.docx "
                             "(amarillo: pendiente; verde: corregido en la copia) con un comentario en cada uno.")
    parser.add_argument("--corregir", action="store_true",
                        help="Crea <plantilla>.revision.docx con las correcciones inequívocas, lo usa como "
                             "plantilla del proyecto (antes se guarda una versión) y vuelve a validar o compilar.")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="apex-report-compiler",
        description="Compila plantillas Word restringidas para reportes Oracle APEX.",
        epilog=(EXIT_CODES + "\n\nLos nombres en inglés (validate, compile, new) y los anteriores (nombres, "
                "sincronizar, studio-*) siguen funcionando."),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", required=True, metavar="COMANDO", title="comandos")

    validate = _command(
        commands, "validar", "Valida el Word, el SQL y el proyecto sin escribir archivos.",
        '  apex-report-compiler validar --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        "  apex-report-compiler validar --project … --json > diagnosticos.json", aliases=["validate"])
    _add_validation_options(validate)

    compile_command = _command(
        commands, "compilar", "Valida y genera los archivos para APEX.",
        '  apex-report-compiler compilar --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        "  apex-report-compiler compilar --project … --salida build\\ventas_demo", aliases=["compile"])
    _add_validation_options(compile_command)
    compile_command.add_argument(
        "--salida", "--output", dest="output", type=Path, metavar="CARPETA",
        help=("Carpeta de salida. Opcional si el proyecto está en proyectos\\<carpeta>\\generado\\: "
              "entonces apex_process.sql va a proyectos\\<carpeta>\\ y el resto a generado\\."))

    # ------------------------------------------------------------ proyecto
    project = _command(
        commands, "proyecto", "Crea, renombra o sincroniza proyectos.",
        "  apex-report-compiler proyecto crear --word C:\\Descargas\\VENTAS_DEMO.docx --reports C:\\rdf\\VENTAS_DEMO.rdf "
        "--pagina 42\n"
        '  apex-report-compiler proyecto sincronizar --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        "  apex-report-compiler proyecto nombres --aplicar")
    actions = project.add_subparsers(dest="action", required=True, metavar="ACCION", title="acciones")
    create = _command(
        actions, "crear", "Crea un proyecto desde un Word, desde un .rdf o desde archivos SQL (o vuelve a cargar su Word).",
        '  apex-report-compiler proyecto crear --word C:\\Descargas\\ventas.docx --pagina 42 --descripcion "Ventas"\n'
        "  apex-report-compiler proyecto crear --word C:\\Descargas\\VENTAS_DEMO.docx --reports C:\\rdf\\VENTAS_DEMO.rdf --pagina 42\n"
        "  apex-report-compiler proyecto crear --reports C:\\rdf\\VENTAS_DEMO.rdf --pagina 42   (sin --word: crea el Word inicial)\n"
        "  apex-report-compiler proyecto crear --nombre ventas --consulta VENTAS=C:\\sql\\ventas.sql --pagina 42\n"
        "  apex-report-compiler proyecto crear --word C:\\Descargas\\ventas.docx --reemplazar")
    create.add_argument("--word", "--docx", dest="docx", type=Path, metavar="DOCX", help="Plantilla Word.")
    create.add_argument("--reports", type=Path, metavar="RDF",
                        help="Reporte original de Oracle Reports (.rdf o .xml). Con --word resuelve sus marcadores; "
                             "sin --word crea también el Word inicial.")
    create.add_argument("--nombre", "--name", dest="name", metavar="CODIGO",
                        help="Código del reporte, para crearlo desde archivos SQL (con --consulta).")
    create.add_argument("--consulta", "--query", dest="query", action="append", metavar="NOMBRE=RUTA.sql",
                        help="Consulta y su archivo SQL (con --nombre); repita la opción por cada consulta.")
    _add_project_options(create)
    create.add_argument("--reemplazar", "--replace", dest="replace", action="store_true",
                        help="Vuelve a cargar el Word de un proyecto que ya existe; antes se guarda una versión.")
    _add_review_options(create)
    create.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(create)

    rename = _command(
        actions, "renombrar", "Renombra la carpeta a «P<página> - <código> - <descripción>» (la página, la de "
        "los Page Items).",
        '  apex-report-compiler proyecto renombrar --project "proyectos\\P42 - VENTAS_DEMO" --descripcion "Resumen de ventas"')
    rename.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    rename.add_argument("--descripcion", default=None, help="Descripción nueva; sin ella se conserva la actual.")
    rename.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(rename)

    _names_options(_command(
        actions, "nombres", "Lista las carpetas de proyecto que no se llaman «P<página> - <código> - <descripción>».",
        "  apex-report-compiler proyecto nombres\n  apex-report-compiler proyecto nombres --aplicar --excluir ticket"))

    _sync_options(_command(
        actions, "sincronizar", SYNC_DESCRIPTION,
        '  apex-report-compiler proyecto sincronizar --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        '  apex-report-compiler proyecto sincronizar --project … --word C:\\Descargas\\VENTAS_DEMO_v2.docx'))

    # ------------------------------------------------------------ Page Items y orígenes
    items = _command(
        commands, "items", "Lista los Page Items del proyecto, les cambia la página o los renombra (y recompila).",
        '  apex-report-compiler items --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        "  apex-report-compiler items --project … --pagina 40\n"
        "  apex-report-compiler items --project … --cambiar P42_CLIENTE=P42_CLIENTE_ID")
    items.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    change = items.add_mutually_exclusive_group()
    change.add_argument("--pagina", metavar="N", help="Página nueva de los Page Items (la carpeta se renombra igual).")
    change.add_argument("--cambiar", action="append", metavar="ITEM=NUEVO",
                        help="Renombra un Page Item; repetible (P30_X=P40_X).")
    items.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(items)

    sources = _command(
        commands, "origenes", "Esquema y DB link de las tablas y funciones del SQL, y objetos locales (sin DB link).",
        "  apex-report-compiler origenes tablas --project … --esquema ORIGEN --dblink DL_ORIGEN --tabla VENTAS_DEMO\n"
        "  apex-report-compiler origenes funciones --project … --dblink DL_ORIGEN --funcion OBTENER_NOMBRE\n"
        "  apex-report-compiler origenes locales --project … --agregar OBTENER_NOMBRE")
    kinds = sources.add_subparsers(dest="action", required=True, metavar="TIPO", title="tipos")
    tables = _command(
        kinds, "tablas", "Lista las tablas del SQL o les pone (o quita) esquema y DB link; después recompila.",
        "  apex-report-compiler origenes tablas --project …\n"
        "  apex-report-compiler origenes tablas --project … --esquema ORIGEN --dblink DL_ORIGEN --tabla VENTAS_DEMO\n"
        "  apex-report-compiler origenes tablas --project … --quitar --tabla VENTAS_DEMO")
    _source_options(tables, "--tabla", "TABLA", "Tabla que se cambia; repetible. Sin --tabla, todas.")
    functions = _command(
        kinds, "funciones", "Lista las funciones del SQL y de las fórmulas, o les pone (o quita) esquema y DB link.",
        "  apex-report-compiler origenes funciones --project …\n"
        "  apex-report-compiler origenes funciones --project … --dblink DL_ORIGEN --funcion OBTENER_NOMBRE\n"
        "  apex-report-compiler origenes funciones --project … --restaurar-rdf --funcion OBTENER_NOMBRE")
    _source_options(functions, "--funcion", "FUNCION", "Función que se cambia; repetible. Sin --funcion, todas.")
    functions.add_argument("--prefijo", choices=("auto", "esquema", "paquete"), default="auto",
                           help="Cómo se lee un prefijo que ya tiene la llamada (PAQ.FUNCION): automático, como "
                                "esquema o como paquete.")
    functions.add_argument("--restaurar-rdf", action="store_true",
                           help="Vuelve a escribir la llamada como estaba en el .rdf (conserva el resto del código).")
    local = _command(
        kinds, "locales", "Objetos locales a propósito (local_objects): el compilador no les exige DB link.",
        "  apex-report-compiler origenes locales --project …\n"
        "  apex-report-compiler origenes locales --project … --agregar OBTENER_NOMBRE --quitar VENTAS_DEMO")
    local.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    local.add_argument("--agregar", action="append", default=[], metavar="OBJETO", help="Repetible.")
    local.add_argument("--quitar", action="append", default=[], metavar="OBJETO", help="Repetible.")
    local.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(local)

    # ------------------------------------------------------------ versiones, revisión, vista previa
    versions = _command(
        commands, "versiones", "Lista, guarda, compara o restaura las versiones locales de un proyecto (hasta 3).",
        '  apex-report-compiler versiones --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"\n'
        '  apex-report-compiler versiones guardar "antes de cambiar los totales" --project …\n'
        "  apex-report-compiler versiones comparar base --project …\n"
        "  apex-report-compiler versiones restaurar 2026-12-05_150339 --project …\n"
        "  (también: --guardar NOTA, --comparar VERSION, --restaurar VERSION)")
    versions.add_argument("accion", nargs="?", choices=("listar", "guardar", "comparar", "restaurar"),
                          metavar="ACCION", help="listar (predeterminado), guardar, comparar o restaurar.")
    versions.add_argument("valor", nargs="?", metavar="VERSION_O_NOTA",
                          help="La versión (comparar, restaurar) o la nota (guardar).")
    versions.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    action = versions.add_mutually_exclusive_group()
    action.add_argument("--guardar", metavar="NOTA", nargs="?", const="",
                        help="Guarda el estado actual como versión, con una nota opcional.")
    action.add_argument("--comparar", metavar="VERSION",
                        help="Muestra qué cambió desde esa versión («base»: el SQL migrado).")
    action.add_argument("--restaurar", metavar="VERSION",
                        help="Vuelve el proyecto a esa versión (antes guarda el estado actual); "
                             "«base» vuelve solo el SQL a lo migrado.")
    versions.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(versions)

    review = _command(
        commands, "revisar-sql", "Revisa la sintaxis del SQL del proyecto y su coherencia con el Word (sin conexión).",
        '  apex-report-compiler revisar-sql --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"')
    review.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    _add_debug(review)
    review.add_argument("--json", action="store_true", help=JSON_HELP)

    preview = _command(
        commands, "vista-previa", "Genera la vista previa en HTML con datos de ejemplo.",
        '  apex-report-compiler vista-previa --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS" --abrir\n'
        "  apex-report-compiler vista-previa --project … --salida vista.html --modo estres")
    preview.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    preview.add_argument("--salida", dest="output", type=Path, metavar="HTML",
                         help="Archivo .html que se crea (por defecto, en la carpeta temporal).")
    _preview_mode(preview)
    preview.add_argument("--abrir", action="store_true", help="Abre la vista previa en el navegador.")
    preview.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(preview)

    markers_command = _command(
        commands, "marcadores", "Muestra el catálogo de marcadores: qué hace cada uno, dónde va y qué va después de |.",
        "  apex-report-compiler marcadores\n  apex-report-compiler marcadores --json")
    markers_command.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(markers_command)

    explain = _command(
        commands, "diagnostico", "Explica un código de diagnóstico: qué significa, qué hacer y dónde está en el manual.",
        "  apex-report-compiler diagnostico LAYOUT-TOKEN-007\n  apex-report-compiler diagnostico --buscar \"formato mixto\"")
    explain.add_argument("codigo", nargs="?", metavar="CODIGO", help="Código, por ejemplo SQL-REV-010.")
    explain.add_argument("--buscar", metavar="TEXTO", help="Busca códigos por palabras de su título.")
    explain.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(explain)

    temporary = _command(
        commands, "temporales", "Lista los archivos temporales de la herramienta (rwconverter, .bak, compilaciones).",
        "  apex-report-compiler temporales\n  apex-report-compiler temporales --borrar")
    temporary.add_argument("--carpeta-proyectos", "--projects-dir", dest="projects_dir", type=Path,
                           metavar="CARPETA", help=PROJECTS_DIR_HELP)
    temporary.add_argument("--borrar", action="store_true", help="Borra todo lo listado.")
    temporary.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(temporary)

    # ------------------------------------------------------------ nombres anteriores (siguen funcionando)
    new = _command(
        commands, "new", "Nombre anterior de «proyecto crear --word»: copia un Word a proyectos\\ y crea su proyecto.",
        '  apex-report-compiler new --docx C:\\Descargas\\ventas.docx --page 42 --descripcion "Ventas del mes"\n'
        "  apex-report-compiler new --docx C:\\Descargas\\VENTAS_DEMO.docx --reports C:\\rdf\\VENTAS_DEMO.rdf --page 42\n"
        "  apex-report-compiler new --docx C:\\Descargas\\ventas.docx --replace")
    new.add_argument("--docx", "--word", dest="docx", required=True, type=Path, help="Plantilla Word.")
    _add_project_options(new)
    new.add_argument("--replace", "--reemplazar", dest="replace", action="store_true",
                     help="Vuelve a cargar el Word de un proyecto que ya existe; antes se guarda una versión.")
    new.add_argument("--reports", type=Path,
                     help="Reporte original de Oracle Reports (.rdf o .xml): resuelve los marcadores con su Modelo "
                          "de Datos.")
    new.add_argument("--json", action="store_true", help="Imprime el resultado y los diagnósticos como JSON.")
    _add_debug(new)
    _add_review_options(new)

    _names_options(_command(
        commands, "nombres", "Nombre anterior de «proyecto nombres».",
        "  apex-report-compiler nombres\n  apex-report-compiler nombres --aplicar --excluir ticket"))
    _sync_options(_command(
        commands, "sincronizar", "Nombre anterior de «proyecto sincronizar». " + SYNC_DESCRIPTION,
        '  apex-report-compiler sincronizar --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS"'))

    rdf = _command(
        commands, "studio-rdf", "Nombre anterior de «proyecto crear --reports» (responde siempre en JSON).",
        '  apex-report-compiler studio-rdf --rdf C:\\rdf\\VENTAS_DEMO.rdf --page 42 --descripcion "Resumen de ventas"')
    rdf.add_argument("--rdf", required=True, type=Path, help="Reporte de Oracle Reports (.rdf, o .xml ya convertido).")
    _add_project_options(rdf)
    _add_debug(rdf)

    queries = _command(
        commands, "studio-queries", "Nombre anterior de «proyecto crear --nombre … --consulta …» (responde en JSON).",
        "  apex-report-compiler studio-queries --name ventas --query VENTAS=C:\\sql\\ventas.sql "
        "--query CLIENTE=C:\\sql\\cliente.sql --page 42")
    queries.add_argument("--name", "--nombre", dest="name", required=True,
                         help="Código del reporte (nombre del Word y de la carpeta).")
    queries.add_argument("--query", "--consulta", dest="query", action="append", required=True,
                         metavar="NOMBRE=RUTA.sql", help="Consulta y su archivo SQL; repita la opción por cada consulta.")
    queries.add_argument("--projects-dir", "--carpeta-proyectos", dest="projects_dir", type=Path, help=PROJECTS_DIR_HELP)
    queries.add_argument("--page", "--pagina", dest="page", default=PAGE_PLACEHOLDER,
                         help="Número de página APEX de los Page Items (por defecto XX).")
    _add_debug(queries)

    old_preview = _command(
        commands, "studio-preview", "Nombre anterior de «vista-previa» (responde siempre en JSON).",
        '  apex-report-compiler studio-preview --project "proyectos\\P42 - VENTAS_DEMO - RESUMEN DE VENTAS" '
        "--output vista.html --modo estres")
    old_preview.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    old_preview.add_argument("--output", "--salida", dest="output", required=True, type=Path,
                             help="Archivo .html que se crea.")
    _preview_mode(old_preview)
    _add_debug(old_preview)
    return parser


SYNC_DESCRIPTION = ("Agrega al proyecto lo que pide su Word y aún no tiene: consultas (q_<consulta>.sql), constantes "
                    "y Page Items. Antes guarda una versión; no cambia lo ya ajustado.")


def _add_project_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--pagina", "--page", dest="page", default=PAGE_PLACEHOLDER,
                        help="Número de página APEX de los Page Items (por defecto XX).")
    parser.add_argument("--descripcion", default=None,
                        help="Descripción para el nombre de la carpeta: «P<página> - <código> - <descripción>». "
                             "Sin ella se conserva la que ya tenga la carpeta.")
    parser.add_argument("--carpeta-proyectos", "--projects-dir", dest="projects_dir", type=Path, metavar="CARPETA",
                        help=PROJECTS_DIR_HELP)


def _add_review_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--revision", action="store_true",
                        help="Si el Word tiene marcadores con problemas, crea <plantilla>.revision.docx con colores y "
                             "comentarios.")
    parser.add_argument("--corregir", action="store_true",
                        help="Crea <plantilla>.revision.docx con las correcciones inequívocas y vuelve a crear el "
                             "proyecto con ese Word (mismo nombre de proyecto; el Word original no cambia).")


def _names_options(names: argparse.ArgumentParser) -> None:
    names.add_argument("--carpeta-proyectos", "--projects-dir", dest="projects_dir", type=Path, metavar="CARPETA",
                       help=PROJECTS_DIR_HELP)
    names.add_argument("--aplicar", action="store_true", help="Renombra las carpetas listadas.")
    names.add_argument("--excluir", action="append", default=[], metavar="CARPETA",
                       help="Carpeta que no se renombra (por ejemplo una con scripts instalados); repetible.")
    names.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(names)


def _sync_options(sync: argparse.ArgumentParser) -> None:
    sync.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    sync.add_argument("--word", type=Path, metavar="DOCX",
                      help="Otro Word para el mismo proyecto («Actualizar Word»): reemplaza la plantilla y agrega "
                           "lo que pida.")
    sync.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(sync)


def _source_options(parser: argparse.ArgumentParser, option: str, metavar: str, help_text: str) -> None:
    parser.add_argument("--project", required=True, type=Path, help=PROJECT_HELP)
    parser.add_argument("--esquema", default="", metavar="ESQUEMA", help="Esquema (vacío: sin esquema).")
    parser.add_argument("--dblink", default="", metavar="DBLINK", help="DB link (vacío: sin DB link).")
    parser.add_argument(option, dest="names", action="append", metavar=metavar, help=help_text)
    parser.add_argument("--quitar", "--quitar-dblink", dest="remove", action="store_true",
                        help="Quita el esquema y el DB link (vuelve al nombre solo).")
    parser.add_argument("--json", action="store_true", help=JSON_HELP)
    _add_debug(parser)


def _preview_mode(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--modo", choices=("normal", "estres", "extremo"), default="normal",
                        help="Datos de ejemplo: normal, estres (textos largos, muchas filas) o extremo (ultra "
                             "compresión).")


class Output:
    """Dónde va cada cosa.

    Sin --json: el resultado y los mensajes informativos a la salida estándar; los diagnósticos y
    los avisos a la salida de error. Con --json: un único objeto JSON en la salida estándar,
    {"ok", "exit", "diagnostics", "data", "messages", "warnings"} (más las claves de antes en
    validate, compile y new, para no romper los scripts que ya las leen).
    """

    def __init__(self, json_mode: bool) -> None:
        self.json = json_mode
        self.messages: list[str] = []
        self.warnings: list[str] = []

    def info(self, message: str) -> None:
        if self.json:
            self.messages.append(message)
        else:
            print(message)

    def warn(self, message: str) -> None:
        if self.json:
            self.warnings.append(message)
        else:
            print(message, file=sys.stderr)

    def emit(self, code: int, data: dict, diagnostics: list[dict] | None = None, **compatible) -> int:
        if self.json:
            payload = {**compatible, "ok": code == EXIT_OK, "exit": code, "diagnostics": diagnostics or [],
                       "data": data, "messages": self.messages, "warnings": self.warnings}
            print(json.dumps(payload, ensure_ascii=False, indent=2))
        return code


def _version_data(version) -> dict | None:
    if version is None:
        return None
    return {"id": version.id, "label": version.label, "reason": version.reason, "note": version.note,
            "valid": version.valid, "description": version.describe()}


def _project_not_found(path: Path, out: Output) -> int:
    message = f"No se encontró el proyecto en «{path}». Indique la carpeta del proyecto, su .report.json o su Word."
    out.warn(message)
    diagnostic = {"code": "PROJECT-001", "severity": "ERROR", "message": message, "location": str(path)}
    return out.emit(EXIT_USAGE, {}, [diagnostic], valid=False, errors=1, warnings=0, artifacts=[])


def _usage_error(message: str, out: Output) -> int:
    out.warn(message)
    return out.emit(EXIT_USAGE, {})


def _names(arguments: argparse.Namespace, out: Output) -> int:
    from .project_names import ProjectNameError, rename_folder
    from .workspace import folder_renames

    excluded = {name.casefold() for name in arguments.excluir}
    pending = [(folder, name) for folder, name in folder_renames(arguments.projects_dir)
               if folder.name.casefold() not in excluded]
    data: dict = {"renames": [], "repeated": [], "failed": [], "applied": bool(arguments.aplicar)}
    if not pending:
        out.info("Todas las carpetas ya siguen el formato «P<página> - <código> - <descripción>».")
        return out.emit(EXIT_OK, data)
    # Dos carpetas del mismo reporte (por ejemplo, una copia vieja) llegarían al mismo nombre:
    # no se renombra ninguna de las dos, para no elegir por orden alfabético cuál es la buena.
    targets: dict[str, list[Path]] = {}
    for folder, name in pending:
        targets.setdefault(name.casefold(), []).append(folder)
    repeated = {key for key, folders in targets.items() if len(folders) > 1}
    for folder, name in pending:
        if name.casefold() in repeated:
            continue
        if not arguments.aplicar:
            data["renames"].append({"folder": str(folder), "name": name})
            out.info(f"{folder.name}\n  -> {name}")
            continue
        try:
            rename_folder(folder, name)
            data["renames"].append({"folder": str(folder), "name": name})
            out.info(f"{folder.name}\n  -> {name}")
        except ProjectNameError as exc:
            data["failed"].append({"folder": str(folder), "name": name, "error": str(exc)})
            out.warn(f"{folder.name}: {exc}")
    for key in sorted(repeated):
        folders = targets[key]
        target = next(name for folder, name in pending if folder == folders[0])
        data["repeated"].append({"folders": [str(folder) for folder in folders], "name": target})
        listed = " y ".join(f"«{folder.name}»" for folder in folders)
        out.warn(f"{listed} son del mismo reporte y quedarían como «{target}»: no se renombran. "
                 "Deje una sola carpeta o excluya las demás con --excluir.")
    if not arguments.aplicar:
        out.info(f"\n{len(data['renames'])} carpeta(s) por renombrar. Use --aplicar para renombrarlas.")
    return out.emit(EXIT_IO if data["failed"] else EXIT_OK, data)


def _review_sql(arguments: argparse.Namespace, out: Output) -> int:
    from .sql_review import available, review_project_coherence

    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    if not available():
        out.warn("La revisión de sintaxis no está disponible (falta sqlfluff): solo se revisa la coherencia con el Word.")
    found, coherent = review_project_coherence(report)
    errors = warnings = 0
    for relative, issues in found:
        for issue in issues:
            errors += issue.severity == "error"
            warnings += issue.severity != "error"
            out.info(f"{relative}:{issue.line}:{issue.column}: {issue.severity} {issue.code} {issue.message}")
            if issue.suggestion:
                out.info(f"    Sugerencia: {issue.suggestion}")
    out.info(f"Revisión del SQL: {errors} error(es), {warnings} aviso(s)." if found
             else "Revisión del SQL: sin observaciones.")
    if not coherent:
        out.warn("No se revisó la coherencia con el Word porque la plantilla o el proyecto tienen errores: "
                 "corríjalos (validate los lista) y repita. La sintaxis sí se revisó.")
    data = {"files": [{"path": relative, "issues": [issue.to_dict() for issue in issues]} for relative, issues in found],
            "errors": errors, "warnings": warnings, "coherence": coherent, "syntax": available()}
    return out.emit(EXIT_INVALID if errors or not coherent else EXIT_OK, data)


def _versions(arguments: argparse.Namespace, out: Output) -> int:
    from .versions import (
        VersionError, compare_version, find_version, list_versions, project_folder, restore_version, save_version,
        text_diff,
    )
    from .workspace import ensure_migration_base

    folder = project_folder(arguments.project)
    if folder is None:
        return _project_not_found(arguments.project, out)
    # «versiones guardar NOTA», «versiones comparar V», «versiones restaurar V» = --guardar/--comparar/--restaurar.
    if arguments.accion not in (None, "listar"):
        if arguments.guardar is not None or arguments.comparar or arguments.restaurar:
            return _usage_error(f"Use «versiones {arguments.accion}» o la opción --{arguments.accion}, no ambas.", out)
        if arguments.accion == "guardar":
            arguments.guardar = arguments.valor or ""
        elif not arguments.valor:
            return _usage_error(f"Indique la versión: versiones {arguments.accion} VERSION --project …", out)
        else:
            setattr(arguments, arguments.accion, arguments.valor)
    elif arguments.valor:
        return _usage_error(f"«{arguments.valor}» sobra: «listar» no lleva valor.", out)
    if arguments.guardar is not None:
        try:
            version = save_version(arguments.project, "guardada a mano", note=arguments.guardar)
        except VersionError as exc:
            out.warn(str(exc))
            return out.emit(EXIT_IO, {})
        out.info(f"Versión guardada: {version.id}  {version.describe()}" if version else "El proyecto no tiene archivos.")
        return out.emit(EXIT_OK, {"version": _version_data(version)})
    report = next(iter(sorted((folder / "generado").glob("*.report.json"))), None)
    try:                                      # un proyecto migrado antes reconstruye su versión base
        base = ensure_migration_base(report) if report is not None else None
    except VersionError as exc:
        base = None
        out.warn(str(exc))
    wanted = arguments.comparar or arguments.restaurar
    if wanted and find_version(arguments.project, wanted) is None:
        known = [version.id for version in list_versions(arguments.project)] + (["base"] if base is not None else [])
        return _usage_error(f"No existe la versión «{wanted}». "
                            + (f"Versiones del proyecto: {', '.join(known)}." if known
                               else "El proyecto aún no tiene versiones."), out)
    if arguments.comparar:
        changes = compare_version(arguments.project, arguments.comparar)
        if not changes:
            out.info("Sin diferencias: el proyecto está igual que en esa versión.")
        listed = []
        for change in changes:
            entry = {"status": change.status, "path": change.path, "generated": change.generated}
            out.info(f"{change.status}: {change.path}" + (" (generado)" if change.generated else ""))
            if change.status == "cambiado" and not change.generated:
                entry["diff"] = text_diff(arguments.project, arguments.comparar, change.path)
                out.info(entry["diff"])
            listed.append(entry)
        return out.emit(EXIT_OK, {"changes": listed})
    if arguments.restaurar:
        restored = restore_version(arguments.project, arguments.restaurar)
        if restored.error:
            out.warn(restored.error)
            return out.emit(EXIT_IO, {})
        data = {"version": _version_data(restored.version), "saved": _version_data(restored.saved),
                "written": list(restored.written), "removed": list(restored.removed)}
        if not restored.written and not restored.removed:
            out.info("El proyecto ya estaba igual a esa versión: no se cambió nada.")
            return out.emit(EXIT_OK, data)
        if restored.saved is not None and restored.saved.id != restored.version.id:
            out.info(f"El estado anterior quedó en la versión {restored.saved.id}.")
        out.info(f"Restaurada la versión {restored.version.id}: {len(restored.written)} archivo(s) escrito(s), "
                 f"{len(restored.removed)} quitado(s). Vuelva a compilar.")
        return out.emit(EXIT_OK, data)
    found = list_versions(arguments.project)
    if base is not None:
        out.info(f"base  {base.label} — {base.reason} ({len(base.files)} SQL; no se borra)")
    if not found:
        out.info("El proyecto aún no tiene versiones.")
    for version in found:
        out.info(f"{version.id}  {version.describe()}")
    return out.emit(EXIT_OK, {"base": _version_data(base), "versions": [_version_data(version) for version in found]})


def _temporary(arguments: argparse.Namespace, out: Output) -> int:
    items = temporary_files(arguments.projects_dir)
    data: dict = {"items": [{"path": str(item.path), "kind": item.kind, "size": item.size} for item in items],
                  "removed": False, "errors": []}
    if not items:
        out.info("No hay archivos temporales.")
        return out.emit(EXIT_OK, data)
    for item in items:
        out.info(f"{item.path}\n    {item.kind}, {format_size(item.size)}")
    out.info(f"Total: {len(items)} ({format_size(sum(item.size for item in items))}).")
    if not arguments.borrar:
        out.info("Use --borrar para eliminarlos.")
        return out.emit(EXIT_OK, data)
    errors = remove_temporary(items)
    data.update(removed=True, errors=[str(error) for error in errors])
    for error in errors:
        out.warn(f"No se pudo borrar {error}")
    out.info("Borrados." if not errors else "Algunos no se pudieron borrar.")
    return out.emit(EXIT_IO if errors else EXIT_OK, data)


def _sync(arguments: argparse.Namespace, out: Output) -> int:
    from .workspace import format_update, sync_project

    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    if arguments.word is not None:
        from .workspace import update_docx

        if not arguments.word.is_file():
            return _usage_error(f"No se encontró el Word «{arguments.word}».", out)
        update = update_docx(report, arguments.word)
    else:
        update = sync_project(report)
    diagnostics = update.diagnostics.to_dict(origins=True)["diagnostics"]
    if not out.json:
        _print_diagnostics(diagnostics)
    data = {"queries": list(update.added_queries), "constants": list(update.added_constants),
            "parameters": list(update.added_parameters), "code_files": [str(path) for path in update.code_files],
            "version": _version_data(update.version)}
    if update.docx is None:
        out.warn("No se cambió el proyecto: corrija primero los errores del Word.")
        code = EXIT_IO if any(item.code.startswith("IO-") for item in update.diagnostics.items) else EXIT_INVALID
        return out.emit(code, data, diagnostics)
    if not (update.added_queries or update.added_constants or update.added_parameters or update.code_files):
        out.info("El proyecto ya tiene todo lo que pide el Word: no se cambió nada.")
    else:
        for line in format_update(update):
            out.info(line)
        if update.added_constants:
            out.info("Escriba el texto real de las constantes nuevas en \"constants\" del .report.json: "
                     "hasta entonces valen su propio nombre.")
    return out.emit(EXIT_OK, data, diagnostics)


def _print_diagnostics(items: list[dict]) -> None:
    for item in items:
        location = f" — {item['location']}" if "location" in item else ""
        print(f"{item['severity']} {item['code']}{location}\n{item['message']}", file=sys.stderr)
        if "suggestion" in item:
            print(f"Solución: {item['suggestion']}", file=sys.stderr)
        if item.get("detail"):
            from .trigger_detail import detail_lines

            for line in detail_lines(item["detail"]):
                print("  " + line, file=sys.stderr)


def _print_human(result: CompilationResult, *, command: str) -> None:
    _print_diagnostics(result.diagnostics.to_dict()["diagnostics"])
    warnings = result.diagnostics.warning_count
    tail = f", con {warnings} advertencia(s): revíselas arriba" if warnings else ""
    if result.valid:
        if command == "compilar":
            print(f"Compilación correcta{tail}.")
            for artifact in result.artifacts:
                print(f"  {artifact}")
        else:
            print(f"Validación correcta{tail}; no se escribió ningún artefacto.")
    else:
        print(
            f"No válido: {result.diagnostics.error_count} error(es), "
            f"{result.diagnostics.warning_count} advertencia(s).",
            file=sys.stderr,
        )


def _exit_code(result: CompilationResult) -> int:
    if result.valid:
        return EXIT_OK
    if any(item.code.startswith(("IO-", "EMIT-")) for item in result.diagnostics.items):
        return EXIT_IO
    return EXIT_INVALID


def _new_project(arguments: argparse.Namespace, out: Output) -> int:
    page = str(arguments.page).strip().upper() or PAGE_PLACEHOLDER
    if page != PAGE_PLACEHOLDER and not re.fullmatch(r"0|[1-9][0-9]{0,5}", page):
        return _usage_error(f"El número de página debe ser numérico (por ejemplo 42) o XX. "
                            f"Recibido: «{arguments.page}».", out)
    if not arguments.docx.is_file():
        return _usage_error(f"No se encontró el Word «{arguments.docx}».", out)

    def run(docx: Path):
        return import_docx(
            docx,
            projects_root=arguments.projects_dir,
            page=page,
            replace=arguments.replace,
            reports=arguments.reports,
            name=arguments.docx.stem,          # el proyecto conserva su nombre con un Word .revision
        )

    result = run(arguments.docx)
    issues = result.diagnostics.marker_issues
    if arguments.corregir and issues and not result.written:
        revision = _revision(issues, out)
        if revision is not None:
            result = run(revision)
            issues = result.diagnostics.marker_issues
    if arguments.revision and issues:
        from .review import write_review
        review = write_review(Path(issues[0]["docx"]), issues)
        out.info(f"Copia de revisión: {review.path} ({len(review.pending)} pendiente(s) en amarillo, "
                 f"{len(review.fixed)} corregido(s) en verde)")
    # La carpeta toma su nombre «P<página> - <código> - <descripción>» antes de mostrar el resumen,
    # para que la ruta que se imprime sea la final.
    folder = None
    if result.written and result.paths is not None:
        from .project_names import ProjectNameError
        from .workspace import WorkspacePaths, name_project_folder
        try:
            folder = name_project_folder(result.paths.project_dir, result.paths.docx.stem, page, arguments.descripcion)
        except ProjectNameError as exc:
            out.warn(f"La carpeta quedó como {result.paths.project_dir.name}: {exc}")
        if folder is not None and folder != result.paths.project_dir:
            old = result.paths.project_dir
            result.paths = WorkspacePaths.for_name(folder.parent, result.paths.docx.stem)
            result.written = tuple(folder / path.relative_to(old) for path in result.written)
    payload = result.diagnostics.to_dict(origins=True)
    files = [str(path) for path in result.written]
    project_dir = str(result.paths.project_dir) if result.written and result.paths is not None else None
    version = result.version.id if result.version is not None else None
    if not out.json:
        _print_diagnostics(result.diagnostics.to_dict()["diagnostics"])
        if result.written:
            print(format_import(result, page))
    if not result.written:
        code = EXIT_IO if any(item.code.startswith("IO-") for item in result.diagnostics.items) else EXIT_INVALID
    else:
        code = EXIT_OK
    return out.emit(code, {"files": files, "folder": project_dir, "version": version}, payload["diagnostics"],
                    valid=payload["valid"], errors=payload["errors"], warnings=payload["warnings"],
                    files=files, folder=project_dir, version=version)


def _revision(issues: list[dict], out: Output) -> Path | None:
    """Crea <plantilla>.revision.docx con las correcciones inequívocas (el Word original no cambia)."""

    from .review import make_revision
    made = make_revision(Path(issues[0]["docx"]), issues)
    for issue in made.fixed:
        out.info(f"Corregido en {made.path.name}: {issue['written']} -> {issue['fix']}")
    if not made.fixed:
        out.warn("Ningún problema tiene una corrección automática segura: no se creó la copia corregida. "
                 "Use --revision para ver cada uno marcado en una copia del Word.")
        return None
    return made.path


def _configure_streams() -> None:
    """Evita fallos de codificación al redirigir la salida en Windows.

    Con una tubería, Python usa la página ANSI (cp1252) y un carácter fuera de
    ella interrumpía la CLI después de escribir los artefactos.
    """

    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try:
                reconfigure(encoding="utf-8", errors="backslashreplace")
            except (OSError, ValueError):
                pass


class _UsageProblem(Exception):
    """Un dato de entrada incorrecto, con el mensaje para la persona (código de salida 2)."""


def _rdf_payload(rdf: Path, projects_dir: Path | None, page: str, description: str | None) -> dict:
    from .studio import create_from_rdf
    from .workspace import default_projects_root, name_project_folder

    try:
        payload = create_from_rdf(rdf, projects_dir or default_projects_root(), page=page)
    except (ValueError, FileExistsError) as exc:
        raise _UsageProblem(str(exc)) from exc
    if payload.get("project"):
        report = Path(payload["project"])
        folder = name_project_folder(report.parent.parent, report.name[:-len(".report.json")], page, description)
        payload["project"] = str(folder / report.parent.name / report.name)
        payload["word"] = str(folder / Path(payload["word"]).name) if payload.get("word") else None
    return payload


def _queries_payload(name: str, queries: list[str], projects_dir: Path | None, page: str) -> dict:
    from .studio import create_from_queries
    from .workspace import default_projects_root

    wrong = [entry for entry in queries if "=" not in entry or not entry.split("=", 1)[0].strip()]
    if wrong:
        raise _UsageProblem(f"--consulta debe tener la forma NOMBRE=ruta.sql (por ejemplo CAJA=q_caja.sql). "
                            f"Recibido: «{wrong[0]}».")
    entries = dict(entry.split("=", 1) for entry in queries)
    missing = [path for path in entries.values() if not Path(path).is_file()]
    if missing:
        raise _UsageProblem(f"No se encontró el archivo SQL «{missing[0]}».")
    try:
        return create_from_queries(name, {key.strip(): Path(path) for key, path in entries.items()},
                                   projects_dir or default_projects_root(), page=page)
    except (ValueError, FileExistsError) as exc:
        raise _UsageProblem(str(exc)) from exc


def _studio(arguments: argparse.Namespace) -> int:
    """Nombres anteriores (studio-*): siempre responden en JSON, con "ok" y "exit" agregados."""

    from .studio import preview_project

    out = Output(True)
    try:
        if arguments.command == "studio-rdf":
            payload = _rdf_payload(arguments.rdf, arguments.projects_dir, arguments.page, arguments.descripcion)
        elif arguments.command == "studio-queries":
            payload = _queries_payload(arguments.name, arguments.query, arguments.projects_dir, arguments.page)
        else:
            report = find_project_file(arguments.project)
            if report is None:
                raise _UsageProblem(f"No se encontró el proyecto en «{arguments.project}». Indique la carpeta del "
                                    "proyecto, su .report.json o su Word.")
            payload = preview_project(report, arguments.output, arguments.modo)
    except _UsageProblem as exc:
        print(exc, file=sys.stderr)
        return out.emit(EXIT_USAGE, {})
    code = EXIT_OK if payload.get("project") or payload.get("valid") else EXIT_INVALID
    payload.update(ok=code == EXIT_OK, exit=code)
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return code


# ---------------------------------------------------------------- proyecto
def _project(arguments: argparse.Namespace, out: Output) -> int:
    handlers = {"crear": _create, "nombres": _names, "sincronizar": _sync, "renombrar": _rename}
    return handlers[arguments.action](arguments, out)


def _create(arguments: argparse.Namespace, out: Output) -> int:
    if arguments.docx is not None:
        if arguments.name or arguments.query:
            return _usage_error("Use --word (con --reports opcional) o --nombre con --consulta, no ambos.", out)
        return _new_project(arguments, out)
    if arguments.replace or arguments.revision or arguments.corregir:
        return _usage_error("--reemplazar, --revision y --corregir son para crear desde un Word (--word).", out)
    try:
        if arguments.reports is not None:
            if arguments.name or arguments.query:
                return _usage_error("Con --reports sin --word el código sale del .rdf: quite --nombre y --consulta.",
                                    out)
            payload = _rdf_payload(arguments.reports, arguments.projects_dir, arguments.page, arguments.descripcion)
        elif arguments.name and arguments.query:
            payload = _queries_payload(arguments.name, arguments.query, arguments.projects_dir, arguments.page)
        else:
            return _usage_error("Indique de dónde se crea el proyecto: --word, --reports, o --nombre con --consulta.",
                                out)
    except _UsageProblem as exc:
        return _usage_error(str(exc), out)
    diagnostics = payload.get("diagnostics") or []
    if not out.json:
        _print_diagnostics(diagnostics)
    if not payload.get("project"):
        out.warn("No se creó el proyecto.")
        return out.emit(EXIT_INVALID, payload, diagnostics)
    out.info(f"Proyecto creado: {payload['project']}")
    if payload.get("word"):
        out.info(f"Word inicial: {payload['word']}")
    if payload.get("findings"):
        out.info("Revise a mano:")
        for finding in payload["findings"]:
            out.info(f"  - {finding}")
    return out.emit(EXIT_OK, payload, diagnostics)


def _rename(arguments: argparse.Namespace, out: Output) -> int:
    from .project_names import ProjectNameError
    from .workspace import name_project_folder

    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    folder = report.parent.parent
    try:
        renamed = name_project_folder(folder, report.name[:-len(".report.json")], None, arguments.descripcion)
    except ProjectNameError as exc:
        out.warn(str(exc))
        return out.emit(EXIT_IO, {"folder": str(folder)})
    if renamed == folder:
        out.info(f"La carpeta ya se llama «{folder.name}».")
    else:
        out.info(f"«{folder.name}» -> «{renamed.name}»")
    return out.emit(EXIT_OK, {"folder": str(renamed), "renamed": renamed != folder})


def _rename_to_page(report: Path, out: Output) -> Path:
    """Después de cambiar la página: la carpeta toma la de los Page Items. Devuelve el .report.json."""

    from .project_names import ProjectNameError
    from .workspace import name_project_folder

    folder = report.parent.parent
    try:
        renamed = name_project_folder(folder, report.name[:-len(".report.json")])
    except ProjectNameError as exc:
        out.warn(f"La carpeta no se renombró: {exc}")
        return report
    if renamed != folder:
        out.info(f"La carpeta pasa a llamarse «{renamed.name}».")
    return renamed / report.parent.name / report.name


def _recompile(report: Path, out: Output) -> tuple[int, dict]:
    """Después de cambiar el proyecto: compila de nuevo (como la ventana) y resume el resultado."""

    outputs = workspace_outputs(report)
    if outputs is None:
        result = validate_project(report)
        compiled = False
    else:
        from .versions import record_compilation

        result = compile_project(report, outputs[0], process_directory=outputs[1])
        record_compilation(result)
        compiled = True
    if result.valid:
        out.info("Recompilado: correcto. Recuerde volver a pegar apex_process.sql en APEX." if compiled
                 else "Validado: correcto.")
    else:
        out.warn(f"El proyecto quedó con {result.diagnostics.error_count} error(es): ejecute «validar» para verlos.")
    return _exit_code(result), {"valid": result.valid, "compiled": compiled,
                                "diagnostics": result.diagnostics.to_dict(origins=True)["diagnostics"]}


# ---------------------------------------------------------------- Page Items
def _items(arguments: argparse.Namespace, out: Output) -> int:
    from .workspace import change_page, current_page, page_items, rename_items

    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    if arguments.pagina is None and not arguments.cambiar:
        found = page_items(report)
        for item in found:
            out.info(f"{item.item:<24} {item.use}" + (f"  ({item.note})" if item.note else ""))
        if not found:
            out.info("El proyecto no declara Page Items.")
        return out.emit(EXIT_OK, {"page": current_page(report),
                                  "items": [{"item": item.item, "use": item.use, "note": item.note} for item in found]})
    if arguments.pagina is not None:
        page = str(arguments.pagina).strip().upper().removeprefix("P")
        if not re.fullmatch(r"0|[1-9][0-9]{0,5}", page):
            return _usage_error(f"La página debe ser un número (por ejemplo 40). Recibido: «{arguments.pagina}».", out)
        change = change_page(report, page)
    else:
        wrong = [entry for entry in arguments.cambiar if "=" not in entry]
        if wrong:
            return _usage_error(f"--cambiar debe tener la forma ITEM=NUEVO (P30_X=P40_X). Recibido: «{wrong[0]}».", out)
        change = rename_items(report, dict(entry.split("=", 1) for entry in arguments.cambiar))
    if change.error:
        return _usage_error(change.error, out)
    if not change.renamed:
        out.info("Los Page Items ya tenían esos nombres: no se cambió nada.")
        return out.emit(EXIT_OK, {"renamed": {}})
    for old, new in change.renamed.items():
        out.info(f"{old:<24} -> {new}")
    if change.version is not None:
        out.info(f"Versión guardada antes de cambiar: {change.version.id}.")
    report = _rename_to_page(report, out)
    code, compiled = _recompile(report, out)
    out.info("Cree o renombre esos Page Items en la página de APEX.")
    return out.emit(code, {"renamed": change.renamed, "files": [str(path) for path, _ in change.files],
                           "version": _version_data(change.version), "project": str(report), **compiled},
                    compiled["diagnostics"])


# ---------------------------------------------------------------- orígenes
def _origins(arguments: argparse.Namespace, out: Output) -> int:
    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    if arguments.action == "locales":
        return _local_objects(report, arguments, out)
    from .sources import (
        project_functions, project_tables, restore_function_sources, set_function_source, set_table_source,
    )

    tables = arguments.action == "tablas"
    found = project_tables(report) if tables else project_functions(report)
    names = {(entry.table if tables else entry.function).upper(): entry for entry in found}
    what = "tablas" if tables else "funciones"
    restore = not tables and arguments.restaurar_rdf
    if not (arguments.esquema or arguments.dblink or arguments.remove or restore):
        for name, entry in names.items():
            forms = ", ".join(f"{form} ({count})" for form, count in entry.forms.items())
            out.info(f"{name}: {forms}\n    en {', '.join(entry.places)}")
        if not names:
            out.info(f"El proyecto no usa {what}.")
        return out.emit(EXIT_OK, {what: [{"name": name, "forms": entry.forms, "places": entry.places}
                                         for name, entry in names.items()]})
    if (arguments.esquema or arguments.dblink) and (arguments.remove or restore):
        return _usage_error("Use --esquema/--dblink, --quitar o --restaurar-rdf, uno solo a la vez.", out)
    chosen = [name.strip().upper() for name in arguments.names or []]
    unknown = [name for name in chosen if name not in names]
    if unknown:
        listed = ", ".join(sorted(names)) or "ninguna"
        return _usage_error(f"{unknown[0]} no aparece en el proyecto. {what.capitalize()} del proyecto: {listed}.", out)
    schema, link = ("", "") if arguments.remove else (arguments.esquema, arguments.dblink)
    if tables:
        change = set_table_source(report, chosen or None, schema, link)
    elif restore:
        change = restore_function_sources(report, chosen or None)
    else:
        role = {"auto": "auto", "esquema": "schema", "paquete": "package"}[arguments.prefijo]
        change = set_function_source(report, chosen or None, schema, link, prefix_role=role)
    if change.error:
        return _usage_error(change.error, out)
    if not change.files:
        out.info("No había nada que cambiar.")
        return out.emit(EXIT_OK, {"files": []})
    for path, count in change.files:
        out.info(f"{Path(path).name}: {count} cambio(s)")
    if change.version is not None:
        out.info(f"Versión guardada antes de cambiar: {change.version.id}.")
    code, compiled = _recompile(report, out)
    return out.emit(code, {"files": [{"path": str(path), "changes": count} for path, count in change.files],
                           "version": _version_data(change.version), **compiled}, compiled["diagnostics"])


def _local_objects(report: Path, arguments: argparse.Namespace, out: Output) -> int:
    from .versions import VersionError, save_version

    try:
        raw = json.loads(report.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as exc:
        from .messages import explain_error
        out.warn(f"No se pudo leer el proyecto. {explain_error(exc, report)}")
        return out.emit(EXIT_IO, {})
    current = [str(name).upper() for name in raw.get("local_objects") or []]
    add = [name.strip().upper() for name in arguments.agregar]
    remove = {name.strip().upper() for name in arguments.quitar}
    wrong = [name for name in add if not re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,127}", name)]
    if wrong:
        return _usage_error(f"«{wrong[0]}» no es un nombre de tabla o función válido.", out)
    updated = [name for name in dict.fromkeys(current + add) if name not in remove]
    if not add and not remove:
        out.info("Objetos locales: " + (", ".join(current) if current else "ninguno."))
        return out.emit(EXIT_OK, {"local_objects": current})
    if updated == current:
        out.info("No había nada que cambiar.")
        return out.emit(EXIT_OK, {"local_objects": current})
    try:
        version = save_version(report, "antes de cambiar local_objects")
    except VersionError as exc:
        out.warn(str(exc))
        return out.emit(EXIT_IO, {})
    if updated:
        raw["local_objects"] = updated
    else:
        raw.pop("local_objects", None)
    report.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    for name in add:
        if name not in current:
            out.info(f"{name} agregado a local_objects: el compilador ya no le exige DB link.")
    for name in remove & set(current):
        out.info(f"{name} quitado de local_objects.")
    code, compiled = _recompile(report, out)
    return out.emit(code, {"local_objects": updated, "version": _version_data(version), **compiled},
                    compiled["diagnostics"])


# ---------------------------------------------------------------- vista previa, marcadores, diagnósticos
def _preview(arguments: argparse.Namespace, out: Output) -> int:
    import os
    import tempfile

    from .studio import preview_project

    report = find_project_file(arguments.project)
    if report is None:
        return _project_not_found(arguments.project, out)
    output = arguments.output
    if output is None:
        folder = Path(tempfile.gettempdir()) / "compilador-vista-previa"
        folder.mkdir(parents=True, exist_ok=True)
        output = folder / f"{report.name[:-len('.report.json')]}.html"
    payload = preview_project(report, output, arguments.modo)
    diagnostics = payload.get("diagnostics") or []
    if not out.json:
        _print_diagnostics(diagnostics)
    if not payload.get("valid"):
        out.warn("No hay vista previa: el proyecto tiene errores.")
        return out.emit(EXIT_INVALID, payload, diagnostics)
    opened = False
    if arguments.abrir and hasattr(os, "startfile"):
        os.startfile(str(output))
        opened = True
    out.info(f"Vista previa: {output}" + (" (abierta en el navegador)" if opened else ""))
    return out.emit(EXIT_OK, dict(payload, opened=opened), diagnostics)


def _markers(arguments: argparse.Namespace, out: Output) -> int:
    from .markers import catalog
    from .markers import MARKER_ORDER

    specs = catalog()
    shown = [spec for spec in specs if not spec["hidden"]]
    order = {name: index for index, name in enumerate(MARKER_ORDER)}
    category = None
    for spec in sorted(shown, key=lambda item: order.get(item["category"], 99)):
        if spec["category"] != category:
            category = spec["category"]
            out.info(f"\n{category.upper()}")
        out.info(f"  {spec['example']}\n      {spec['summary']}")
        for note in (spec["zone_text"], spec["argument_help"]):
            if note:
                out.info(f"      {note}")
    return out.emit(EXIT_OK, {"markers": specs})


def _diagnostic(arguments: argparse.Namespace, out: Output) -> int:
    import difflib

    from .diagnostic_codes import CODES, lookup, search

    if arguments.buscar:
        found = search(arguments.buscar)
        for info in found:
            out.info(f"{info.code:<20} {info.title}")
        if not found:
            out.info(f"Ningún código habla de «{arguments.buscar}».")
        return out.emit(EXIT_OK, {"codes": [info.to_dict() for info in found]})
    if not arguments.codigo:
        return _usage_error("Indique un código (por ejemplo SQL-REV-010) o --buscar TEXTO.", out)
    info = lookup(arguments.codigo)
    if info is None:
        close = difflib.get_close_matches(arguments.codigo.strip().upper(), list(CODES), n=3, cutoff=0.6)
        return _usage_error(f"No existe el código «{arguments.codigo}»." +
                            (f" ¿Quiso decir {' o '.join(close)}?" if close else ""), out)
    out.info(f"{info.code} — {info.title}")
    out.info(f"Familia: {info.family.title}")
    if info.action:
        out.info(f"Qué hacer: {info.action}")
    if info.section:
        out.info(f"Más detalle: {info.section}.")
    return out.emit(EXIT_OK, info.to_dict())


# Nombres en inglés que se conservan para siempre.
ALIASES = {"validate": "validar", "compile": "compilar"}


def main(argv: Sequence[str] | None = None) -> int:
    _configure_streams()
    with _spanish_argparse():
        parser = build_parser()
        try:
            arguments = parser.parse_args(argv)
        except SystemExit as exc:
            # Con --json, también un error de uso deja un objeto JSON en la salida estándar.
            given = list(sys.argv[1:] if argv is None else argv)
            if exc.code not in (0, None) and "--json" in given:
                out = Output(True)
                out.warnings.append("Opciones incorrectas: el detalle está en la salida de error.")
                return out.emit(EXIT_USAGE, {})
            raise
    arguments.command = ALIASES.get(arguments.command, arguments.command)
    out = Output(bool(getattr(arguments, "json", False)))
    try:
        if arguments.command.startswith("studio-"):
            return _studio(arguments)
        commands = {"new": _new_project, "temporales": _temporary, "versiones": _versions,
                    "revisar-sql": _review_sql, "nombres": _names, "sincronizar": _sync, "proyecto": _project,
                    "items": _items, "origenes": _origins, "vista-previa": _preview, "marcadores": _markers,
                    "diagnostico": _diagnostic}
        if arguments.command in commands:
            return commands[arguments.command](arguments, out)
        report = find_project_file(arguments.project)
        if report is None:
            return _project_not_found(arguments.project, out)
        arguments.project = report
        if arguments.command == "compilar" and arguments.output is None and workspace_outputs(report) is None:
            return _usage_error("--salida es obligatorio si el proyecto no está en proyectos\\<carpeta>\\generado\\.",
                                out)
        result, version = _run_project(arguments, out)
        if arguments.corregir and result.diagnostics.marker_issues:
            revision = _revision(result.diagnostics.marker_issues, out)
            if revision is not None:
                # La revisión pasa a ser la plantilla del proyecto (antes se guarda una versión).
                from .workspace import update_docx
                update = update_docx(arguments.project, revision)
                if update.docx is not None:
                    result, version = _run_project(arguments, out)
        if arguments.revision and result.diagnostics.marker_issues:
            from .review import write_review
            docx = Path(result.diagnostics.marker_issues[0]["docx"])
            review = write_review(docx, result.diagnostics.marker_issues)
            out.info(f"Copia de revisión: {review.path} ({len(review.pending)} pendiente(s) en amarillo, "
                     f"{len(review.fixed)} corregido(s) en verde)")
    except Exception as exc:  # pragma: no cover - última barrera de la CLI
        if getattr(arguments, "debug", False):
            traceback.print_exc()
        else:
            print(f"Error interno inesperado: {exc}. Repita con --debug para ver el detalle.", file=sys.stderr)
        return out.emit(EXIT_INTERNAL, {"error": str(exc)})

    code = _exit_code(result)
    if not out.json:
        _print_human(result, command=arguments.command)
        return code
    payload = result.diagnostics.to_dict(origins=True)
    artifacts = [str(path) for path in result.artifacts]
    return out.emit(code, {"artifacts": artifacts, "version": _version_data(version)}, payload["diagnostics"],
                    valid=payload["valid"], errors=payload["errors"], warnings=payload["warnings"],
                    artifacts=artifacts)


def _run_project(arguments: argparse.Namespace, out: Output):
    """(resultado, versión guardada o None)."""

    version = None
    if arguments.command == "validar":
        result = validate_project(arguments.project, strict=arguments.strict, accept_sql=arguments.aceptar_sql)
    else:
        output, process_directory = arguments.output, None
        if output is None:
            output, process_directory = workspace_outputs(arguments.project)
        result = compile_project(
            arguments.project,
            output,
            strict=arguments.strict,
            process_directory=process_directory,
            accept_sql=arguments.aceptar_sql,
        )
        if process_directory is not None:          # proyecto de proyectos/: queda su versión
            from .versions import record_compilation

            version, warning = record_compilation(result)
            if warning:
                out.warn(warning)
            elif version is not None:
                out.info(f"Versión guardada: {version.id} ({version.describe()}).")
    return result, version


if __name__ == "__main__":
    raise SystemExit(main())
