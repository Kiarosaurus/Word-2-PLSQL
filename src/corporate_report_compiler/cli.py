from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import sys
import traceback
from typing import Sequence

from . import __version__
from .apex_guide import PAGE_PLACEHOLDER
from .compiler import CompilationResult, compile_project, validate_project
from .workspace import (
    format_import,
    format_size,
    import_docx,
    remove_temporary,
    temporary_files,
    workspace_outputs,
)


def _add_validation_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--project", required=True, type=Path, help="Archivo .report.json del proyecto.")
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
    parser.add_argument("--json", action="store_true", help="Imprime diagnósticos como JSON.")
    parser.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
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
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", required=True)

    validate = commands.add_parser("validate", help="Valida sin escribir artefactos.")
    _add_validation_options(validate)

    compile_command = commands.add_parser("compile", help="Valida y genera los artefactos APEX.")
    _add_validation_options(compile_command)
    compile_command.add_argument(
        "--output",
        type=Path,
        help=(
            "Carpeta de salida. Opcional si el proyecto está en proyectos/<nombre>/generado/: "
            "entonces apex_process.sql va a proyectos/<nombre>/ y el resto a generado/."
        ),
    )

    new = commands.add_parser("new", help="Copia un DOCX a proyectos/<nombre>/ y crea su proyecto inicial.")
    new.add_argument("--docx", required=True, type=Path, help="Plantilla Word.")
    new.add_argument("--page", default=PAGE_PLACEHOLDER, help="Número de página APEX de los filtros (por defecto XX).")
    new.add_argument("--projects-dir", type=Path, help="Carpeta de proyectos (por defecto proyectos/ del compilador).")
    new.add_argument(
        "--replace",
        action="store_true",
        help="Reemplaza los archivos de una carga anterior; antes se guarda una versión del proyecto (.versiones).",
    )
    new.add_argument(
        "--reports",
        type=Path,
        help="Reporte original de Oracle Reports (.rdf o .xml): resuelve los marcadores con su Modelo de Datos.",
    )
    new.add_argument("--descripcion", default=None,
                     help="Descripción para el nombre de la carpeta: «P<página> - <nombre> - <descripción>». "
                          "Sin ella se conserva la que ya tenga la carpeta.")
    new.add_argument("--json", action="store_true", help="Imprime diagnósticos como JSON.")
    new.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
    new.add_argument("--revision", action="store_true",
                     help="Si el Word tiene marcadores con problemas, crea <plantilla>.revision.docx con colores y comentarios.")
    new.add_argument("--corregir", action="store_true",
                     help="Crea <plantilla>.revision.docx con las correcciones inequívocas y vuelve a crear el proyecto "
                          "con ese Word (mismo nombre de proyecto; el Word original no cambia).")

    temporary = commands.add_parser(
        "temporales", help="Lista los archivos temporales de la herramienta (rwconverter, .bak, compilaciones)."
    )
    temporary.add_argument("--projects-dir", type=Path, help="Carpeta de proyectos (por defecto proyectos/ del compilador).")
    temporary.add_argument("--borrar", action="store_true", help="Borra todo lo listado.")
    temporary.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
    rdf = commands.add_parser("studio-rdf", help="Crea proyecto y Word inicial desde un RDF.")
    rdf.add_argument("--rdf", required=True, type=Path)
    rdf.add_argument("--projects-dir", type=Path, default=Path("proyectos"))
    rdf.add_argument("--page", default="1")
    rdf.add_argument("--descripcion", default=None, help="Descripción para el nombre de la carpeta.")
    queries = commands.add_parser("studio-queries", help="Crea proyecto y Word desde consultas SQL.")
    queries.add_argument("--name", required=True)
    queries.add_argument("--query", action="append", required=True, help="NOMBRE=ruta.sql; repetible")
    queries.add_argument("--projects-dir", type=Path, default=Path("proyectos"))
    queries.add_argument("--page", default="1")
    preview = commands.add_parser("studio-preview", help="Genera HTML inspeccionable con datos ficticios.")
    preview.add_argument("--project", required=True, type=Path)
    preview.add_argument("--output", required=True, type=Path)
    preview.add_argument("--modo", choices=("normal", "estres", "extremo"), default="normal",
                         help="Datos de ejemplo: normal, estres (textos largos, muchas filas) o extremo (ultra compresión).")
    versions = commands.add_parser(
        "versiones", help="Lista, guarda, compara o restaura las versiones locales de un proyecto (hasta 3).")
    versions.add_argument("--project", required=True, type=Path,
                          help="Carpeta proyectos/<nombre>, su .report.json o su Word.")
    action = versions.add_mutually_exclusive_group()
    action.add_argument("--guardar", metavar="NOTA", nargs="?", const="",
                        help="Guarda el estado actual como versión, con una nota opcional.")
    action.add_argument("--comparar", metavar="VERSION",
                        help="Muestra qué cambió desde esa versión («base»: el SQL migrado).")
    action.add_argument("--restaurar", metavar="VERSION",
                        help="Vuelve el proyecto a esa versión (antes guarda el estado actual); "
                             "«base» vuelve solo el SQL a lo migrado.")
    versions.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
    names = commands.add_parser(
        "nombres", help="Lista las carpetas de proyecto que no se llaman «P<página> - <nombre> - <descripción>».")
    names.add_argument("--projects-dir", type=Path, help="Carpeta de proyectos (por defecto proyectos/ del compilador).")
    names.add_argument("--aplicar", action="store_true", help="Renombra las carpetas listadas.")
    names.add_argument("--excluir", action="append", default=[], metavar="CARPETA",
                       help="Carpeta que no se renombra (por ejemplo una con scripts instalados); repetible.")
    names.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
    review = commands.add_parser(
        "revisar-sql", help="Revisa la sintaxis del SQL del proyecto y su coherencia con el Word (sin conexión).")
    review.add_argument("--project", required=True, type=Path,
                        help="Carpeta proyectos/<nombre>, su .report.json o su Word.")
    review.add_argument("--debug", action="store_true", help="Muestra traceback ante un fallo interno.")
    return parser


def _names(arguments: argparse.Namespace) -> int:
    from .project_names import ProjectNameError, rename_folder
    from .workspace import folder_renames

    excluded = {name.casefold() for name in arguments.excluir}
    pending = [(folder, name) for folder, name in folder_renames(arguments.projects_dir)
               if folder.name.casefold() not in excluded]
    if not pending:
        print("Todas las carpetas ya siguen el formato «P<página> - <nombre> - <descripción>».")
        return 0
    failed = 0
    for folder, name in pending:
        if not arguments.aplicar:
            print(f"{folder.name}\n  -> {name}")
            continue
        try:
            rename_folder(folder, name)
            print(f"{folder.name}\n  -> {name}")
        except ProjectNameError as exc:
            failed += 1
            print(f"{folder.name}: {exc}", file=sys.stderr)
    if not arguments.aplicar:
        print(f"\n{len(pending)} carpeta(s) por renombrar. Use --aplicar para renombrarlas.")
    return 1 if failed else 0


def _review_sql(arguments: argparse.Namespace) -> int:
    from .sql_review import available, review_project
    from .versions import project_folder

    folder = project_folder(arguments.project)
    report = next(iter(sorted((folder / "generado").glob("*.report.json"))), None) if folder else None
    if report is None:
        print("No es un proyecto de proyectos/<nombre>/ (falta su .report.json).", file=sys.stderr)
        return 2
    if not available():
        print("La revisión de sintaxis no está disponible (falta sqlfluff): solo se revisa la coherencia con el Word.",
              file=sys.stderr)
    found = review_project(report)
    errors = warnings = 0
    for relative, issues in found:
        for issue in issues:
            errors += issue.severity == "error"
            warnings += issue.severity != "error"
            print(f"{relative}:{issue.line}:{issue.column}: {issue.severity} {issue.code} {issue.message}")
            if issue.suggestion:
                print(f"    Sugerencia: {issue.suggestion}")
    print(f"Revisión del SQL: {errors} error(es), {warnings} aviso(s)." if found else "Revisión del SQL: sin observaciones.")
    return 1 if errors else 0


def _versions(arguments: argparse.Namespace) -> int:
    from .versions import (
        VersionError, compare_version, list_versions, project_folder, restore_version, save_version, text_diff,
    )
    from .workspace import ensure_migration_base

    if project_folder(arguments.project) is None:
        print("No es un proyecto de proyectos/<nombre>/ (falta su carpeta generado).", file=sys.stderr)
        return 2
    if arguments.guardar is not None:
        try:
            version = save_version(arguments.project, "guardada a mano", note=arguments.guardar)
        except VersionError as exc:
            print(exc, file=sys.stderr)
            return 3
        print(f"Versión guardada: {version.id}  {version.describe()}" if version else "El proyecto no tiene archivos.")
        return 0
    folder = project_folder(arguments.project)
    report = next(iter(sorted((folder / "generado").glob("*.report.json"))), None)
    try:                                      # un proyecto migrado antes reconstruye su versión base
        base = ensure_migration_base(report) if report is not None else None
    except VersionError as exc:
        base = None
        print(exc, file=sys.stderr)
    if arguments.comparar:
        changes = compare_version(arguments.project, arguments.comparar)
        if not changes:
            print("Sin diferencias (o la versión no existe).")
        for change in changes:
            print(f"{change.status}: {change.path}" + (" (generado)" if change.generated else ""))
            if change.status == "cambiado" and not change.generated:
                print(text_diff(arguments.project, arguments.comparar, change.path))
        return 0
    if arguments.restaurar:
        restored = restore_version(arguments.project, arguments.restaurar)
        if restored.error:
            print(restored.error, file=sys.stderr)
            return 3
        if restored.saved is not None:
            print(f"El estado anterior quedó en la versión {restored.saved.id}.")
        print(f"Restaurada la versión {restored.version.id}: {len(restored.written)} archivo(s) escrito(s), "
              f"{len(restored.removed)} quitado(s). Vuelva a compilar.")
        return 0
    found = list_versions(arguments.project)
    if base is not None:
        print(f"base  {base.label} — {base.reason} ({len(base.files)} SQL; no se borra)")
    if not found:
        print("El proyecto aún no tiene versiones.")
    for version in found:
        print(f"{version.id}  {version.describe()}")
    return 0


def _temporary(arguments: argparse.Namespace) -> int:
    items = temporary_files(arguments.projects_dir)
    if not items:
        print("No hay archivos temporales.")
        return 0
    for item in items:
        print(f"{item.path}\n    {item.kind}, {format_size(item.size)}")
    print(f"Total: {len(items)} ({format_size(sum(item.size for item in items))}).")
    if not arguments.borrar:
        print("Use --borrar para eliminarlos.")
        return 0
    errors = remove_temporary(items)
    for error in errors:
        print(f"No se pudo borrar {error}", file=sys.stderr)
    print("Borrados." if not errors else "Algunos no se pudieron borrar.")
    return 3 if errors else 0


def _print_human(result: CompilationResult, *, command: str) -> None:
    for item in result.diagnostics.to_dict()["diagnostics"]:
        location = f" — {item['location']}" if "location" in item else ""
        print(
            f"{item['severity']} {item['code']}{location}\n{item['message']}",
            file=sys.stderr,
        )
        if "suggestion" in item:
            print(f"Solución: {item['suggestion']}", file=sys.stderr)

    if result.valid:
        if command == "compile":
            print("Compilación correcta.")
            for artifact in result.artifacts:
                print(f"  {artifact}")
        else:
            print("Validación correcta; no se escribió ningún artefacto.")
    else:
        print(
            f"No válido: {result.diagnostics.error_count} error(es), "
            f"{result.diagnostics.warning_count} advertencia(s).",
            file=sys.stderr,
        )


def _print_json(result: CompilationResult) -> None:
    payload = result.diagnostics.to_dict()
    payload["artifacts"] = [str(path) for path in result.artifacts]
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def _exit_code(result: CompilationResult) -> int:
    if result.valid:
        return 0
    if any(item.code.startswith(("IO-", "EMIT-")) for item in result.diagnostics.items):
        return 3
    return 1


def _new_project(arguments: argparse.Namespace) -> int:
    page = str(arguments.page).strip().upper() or PAGE_PLACEHOLDER
    if page != PAGE_PLACEHOLDER and not re.fullmatch(r"0|[1-9][0-9]{0,5}", page):
        print("El número de página debe ser numérico (por ejemplo 42) o XX.", file=sys.stderr)
        return 2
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
        revision = _revision(issues)
        if revision is not None:
            result = run(revision)
            issues = result.diagnostics.marker_issues
    if arguments.revision and issues:
        from .review import write_review
        review = write_review(Path(issues[0]["docx"]), issues)
        print(f"Copia de revisión: {review.path} ({len(review.pending)} pendiente(s) en amarillo, "
              f"{len(review.fixed)} corregido(s) en verde)", file=sys.stderr)
    if arguments.json:
        payload = result.diagnostics.to_dict()
        payload["files"] = [str(path) for path in result.written]
        payload["version"] = result.version.id if result.version is not None else None
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        for item in result.diagnostics.to_dict()["diagnostics"]:
            location = f" — {item['location']}" if "location" in item else ""
            print(f"{item['severity']} {item['code']}{location}\n{item['message']}", file=sys.stderr)
            if "suggestion" in item:
                print(f"Solución: {item['suggestion']}", file=sys.stderr)
        if result.written:
            print(format_import(result, page))
    if result.written and result.paths is not None:
        from .project_names import ProjectNameError
        from .workspace import name_project_folder
        try:
            folder = name_project_folder(result.paths.project_dir, result.paths.docx.stem, page, arguments.descripcion)
            if folder != result.paths.project_dir:
                print(f"Carpeta del proyecto: {folder}", file=sys.stderr)
        except ProjectNameError as exc:
            print(f"La carpeta quedó como {result.paths.project_dir.name}: {exc}", file=sys.stderr)
    if not result.written:
        return 3 if any(item.code.startswith("IO-") for item in result.diagnostics.items) else 1
    return 0


def _revision(issues: list[dict]) -> Path | None:
    """Crea <plantilla>.revision.docx con las correcciones inequívocas (el Word original no cambia)."""

    from .review import make_revision
    made = make_revision(Path(issues[0]["docx"]), issues)
    for issue in made.fixed:
        print(f"Corregido en {made.path.name}: {issue['written']} -> {issue['fix']}", file=sys.stderr)
    return made.path if made.fixed else None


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


def main(argv: Sequence[str] | None = None) -> int:
    _configure_streams()
    parser = build_parser()
    arguments = parser.parse_args(argv)
    try:
        if arguments.command.startswith("studio-"):
            from .studio import create_from_rdf, create_from_queries, preview_project
            if arguments.command == "studio-rdf":
                payload = create_from_rdf(arguments.rdf, arguments.projects_dir, page=arguments.page)
                if payload.get("project"):
                    from .workspace import name_project_folder
                    report = Path(payload["project"])
                    folder = name_project_folder(report.parent.parent, report.name[:-len(".report.json")],
                                                 arguments.page, arguments.descripcion)
                    payload["project"] = str(folder / report.parent.name / report.name)
                    payload["word"] = str(folder / Path(payload["word"]).name) if payload.get("word") else None
            elif arguments.command == "studio-queries":
                entries = dict(entry.split("=", 1) for entry in arguments.query)
                payload = create_from_queries(arguments.name, {name: Path(path) for name, path in entries.items()},
                                              arguments.projects_dir, page=arguments.page)
            else:
                payload = preview_project(arguments.project, arguments.output, arguments.modo)
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return 0 if payload.get("project") or payload.get("valid") else 1
        if arguments.command == "new":
            return _new_project(arguments)
        if arguments.command == "temporales":
            return _temporary(arguments)
        if arguments.command == "versiones":
            return _versions(arguments)
        if arguments.command == "revisar-sql":
            return _review_sql(arguments)
        if arguments.command == "nombres":
            return _names(arguments)
        result = _run_project(arguments, parser)
        if arguments.corregir and result.diagnostics.marker_issues:
            revision = _revision(result.diagnostics.marker_issues)
            if revision is not None:
                # La revisión pasa a ser la plantilla del proyecto (antes se guarda una versión).
                from .workspace import update_docx
                update = update_docx(arguments.project.resolve(), revision)
                if update.docx is not None:
                    result = _run_project(arguments, parser)
        if arguments.revision and result.diagnostics.marker_issues:
            from .review import write_review
            docx = Path(result.diagnostics.marker_issues[0]["docx"])
            review = write_review(docx, result.diagnostics.marker_issues)
            print(f"Copia de revisión: {review.path} ({len(review.pending)} pendiente(s) en amarillo, "
                  f"{len(review.fixed)} corregido(s) en verde)", file=sys.stderr)
    except Exception as exc:  # pragma: no cover - última barrera de la CLI
        if arguments.debug:
            traceback.print_exc()
        else:
            print(f"Error interno inesperado: {exc}", file=sys.stderr)
        return 4

    if arguments.json:
        _print_json(result)
    else:
        _print_human(result, command=arguments.command)
    return _exit_code(result)


def _run_project(arguments: argparse.Namespace, parser: argparse.ArgumentParser) -> CompilationResult:
    if arguments.command == "validate":
        result = validate_project(arguments.project, strict=arguments.strict)
    else:
        output, process_directory = arguments.output, None
        if output is None:
            layout = workspace_outputs(arguments.project.resolve())
            if layout is None:
                parser.error("--output es obligatorio fuera de proyectos/<nombre>/generado/.")
            output, process_directory = layout
        result = compile_project(
            arguments.project,
            output,
            strict=arguments.strict,
            process_directory=process_directory,
        )
        if process_directory is not None:          # proyecto de proyectos/: queda su versión válida
            from .versions import record_compilation

            version, warning = record_compilation(result)
            if warning:
                print(warning, file=sys.stderr)
            elif version is not None:
                print(f"Versión guardada: {version.id} ({version.label}).", file=sys.stderr)
    return result


if __name__ == "__main__":
    raise SystemExit(main())
