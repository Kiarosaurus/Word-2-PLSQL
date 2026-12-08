"""Validación y compilación de un proyecto (modo layout: motor PDF en PL/SQL).

Fachada estable que comparten la API, la CLI y las ventanas; el trabajo lo hace
``layout_compiler``.
"""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import shutil
import tempfile
from typing import Any

from .diagnostics import Diagnostics


@dataclass(frozen=True, slots=True)
class CompilationResult:
    """Resultado estable compartido por la API, la CLI y la GUI.

    ``validate_project`` nunca escribe archivos. ``compile_project`` solo
    completa ``artifacts`` después de que los artefactos hayan sido
    generados, verificados y trasladados al destino.
    """

    project_path: Path
    diagnostics: Diagnostics
    definition: dict[str, Any] | None = None
    artifacts: tuple[Path, ...] = ()
    kind: str = "layout"
    # Ruta de cada nodo de definition["layout"] -> su lugar en el Word (source_map.py).
    source_map: dict[str, dict[str, Any]] | None = None

    @property
    def valid(self) -> bool:
        return not self.diagnostics.has_errors

    @property
    def success(self) -> bool:
        """Alias cómodo para consumidores que tratan la compilación como tarea."""

        return self.valid

    @property
    def output_files(self) -> tuple[Path, ...]:
        """Alias compatible y explícito de :attr:`artifacts`."""

        return self.artifacts


def validate_project(
    project_path: str | Path,
    *,
    strict: bool = True,
    check_sql: bool = True,
    accept_sql: bool = False,
) -> CompilationResult:
    """Valida un proyecto completo sin crear ni modificar archivos de salida.

    ``check_sql``: revisa además la coherencia del SQL con el Word; sus errores
    (columna inexistente o desplazada) bloquean salvo ``accept_sql`` (compilar de todos modos).
    """

    from .layout_compiler import validate_layout_project

    return validate_layout_project(Path(project_path), strict=strict, check_sql=check_sql, accept_sql=accept_sql)


def _commit_artifacts(
    staging_files: tuple[Path, ...],
    output: Path,
    destinations: dict[str, Path] | None = None,
) -> tuple[Path, ...]:
    """Publica los archivos con rollback si falla una sustitución.

    ``destinations`` permite enviar un artefacto a otra carpeta (por ejemplo,
    ``apex_process.sql`` a la carpeta del proyecto); el resto va a ``output``.
    Las carpetas destino pueden contener otros archivos: solo se sustituyen los
    tres nombres contractuales. Los archivos anteriores se conservan en un
    respaldo temporal hasta completar toda la operación. Si una restauración
    falla, el respaldo no se elimina y su ruta se incluye en el error.
    """

    targets = {path.name: (destinations or {}).get(path.name, output) / path.name for path in staging_files}
    for target in targets.values():
        target.parent.mkdir(parents=True, exist_ok=True)
    backup = Path(tempfile.mkdtemp(prefix=".report-compiler-backup-", dir=output.parent))
    installed: list[Path] = []
    saved: list[tuple[Path, Path]] = []
    keep_backup = False
    try:
        for source in staging_files:
            destination = targets[source.name]
            if destination.exists():
                backup_path = backup / source.name
                os.replace(destination, backup_path)
                saved.append((backup_path, destination))
            os.replace(source, destination)
            installed.append(destination)
    except BaseException:
        for destination in reversed(installed):
            try:
                destination.unlink(missing_ok=True)
            except OSError:
                pass
        for backup_path, destination in reversed(saved):
            try:
                if backup_path.exists():
                    os.replace(backup_path, destination)
            except OSError:
                keep_backup = True
        if keep_backup:
            raise OSError(f"No se pudo restaurar la salida anterior; respaldo conservado en {backup}")
        raise
    finally:
        if not keep_backup:
            shutil.rmtree(backup, ignore_errors=True)
    return tuple(targets[path.name] for path in staging_files)


def compile_project(
    project_path: str | Path,
    output_directory: str | Path,
    *,
    strict: bool = True,
    process_directory: str | Path | None = None,
    accept_sql: bool = False,
) -> CompilationResult:
    """Valida y compila atómicamente un proyecto.

    Una validación fallida no crea el directorio de salida ni altera una
    compilación anterior. Los errores de E/S se convierten en diagnósticos
    controlados; la CLI decide el código de salida correspondiente.

    Con ``process_directory``, ``apex_process.sql`` y el package del reporte (lo que se
    sube a APEX) se publican allí y ``layout.json``/``validation.json`` en ``output_directory``.
    """

    from .layout_compiler import compile_layout_project

    return compile_layout_project(
        Path(project_path),
        Path(output_directory),
        strict=strict,
        process_directory=Path(process_directory) if process_directory is not None else None,
        accept_sql=accept_sql,
    )
