"""Versiones locales de un proyecto en ``proyectos/<nombre>/.versiones``.

Una versión guarda el proyecto completo (el Word, ``generado/`` con el .report.json,
los q_*.sql, el modelo de Reports y las fórmulas, y lo que se compiló), para que
restaurarla nunca deje el Word desalineado de su SQL. Todo es local: no hay red
ni control de versiones externo.

Una versión se guarda solo cuando el usuario la pide («Guardar versión» en la ventana o
``versiones --guardar`` en la consola), con una nota opcional. La herramienta no crea
versiones por su cuenta: ni al compilar, ni antes de cambiar archivos, ni al restaurar.
Los cambios de varios archivos se protegen con una copia temporal fuera de
``.versiones`` que se borra al terminar (ver ``restore_version``).

Al compilar sin errores, si la última versión tiene exactamente las mismas fuentes,
queda marcada como válida (no se crea otra). Se conservan las 3 versiones no
permanentes más recientes, las marcadas como permanentes y la última válida.

Los archivos generados (layout.json, validation.json, apex_process.sql
y el package) se guardan con la versión, pero no cuentan para decidir si el
proyecto cambió: se rehacen al compilar.

Aparte está la *versión base* (``.versiones/base``): el SQL tal como lo deja la
migración desde Oracle Reports (consultas q_*.sql y fórmulas de codigo_reports).
Se guarda una sola vez, no rota con las otras y nunca se reemplaza: sirve para
comparar lo modificado y volver a lo migrado, archivo por archivo. En un proyecto
migrado antes de existir, se reconstruye desde su modelo de Reports
(``workspace.ensure_migration_base``), no desde el SQL ya editado.
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import datetime, timedelta
import difflib
import hashlib
import json
import os
from pathlib import Path
import shutil
import tempfile
from typing import Iterable

from .emitter import COMPILER_NAME


VERSIONS_DIRNAME = ".versiones"
GENERATED_DIRNAME = "generado"
FILES_DIRNAME = "archivos"
METADATA_NAME = "version.json"
MAX_VERSIONS = 3
BASE_ID = "base"                           # .versiones/base: el SQL migrado, intacto
GENERATED_NAMES = {"layout.json", "validation.json"}
TEXT_SUFFIXES = {".sql", ".json", ".txt", ".xml", ".md", ".csv"}


class VersionError(Exception):
    """No se pudo guardar o restaurar una versión; el proyecto no cambió."""


@dataclass(frozen=True, slots=True)
class Version:
    id: str
    path: Path
    created: datetime
    reason: str
    note: str = ""
    valid: bool | None = None
    fingerprint: str = ""
    files: tuple[str, ...] = ()            # rutas relativas a la carpeta del proyecto (con /)
    permanent: bool = False

    @property
    def label(self) -> str:
        return self.created.strftime("%d/%m/%Y %H:%M:%S")

    def file(self, relative: str) -> Path:
        return self.path / FILES_DIRNAME / Path(relative)

    def describe(self) -> str:
        state = {True: "válida", False: "con errores", None: "sin compilar"}[self.valid]
        return f"{self.label} — {self.reason}" + (f" — «{self.note}»" if self.note else "") + f" ({state})"


@dataclass(slots=True)
class RestoreResult:
    version: Version | None = None
    kept_copy: Path | None = None          # copia temporal conservada si no se pudo deshacer un fallo
    written: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)
    error: str | None = None


@dataclass(frozen=True, slots=True)
class FileChange:
    path: str
    status: str                            # "cambiado", "solo en la versión", "solo ahora"
    generated: bool


# ------------------------ ARCHIVOS DEL PROYECTO ------------------------
def project_folder(path: Path) -> Path | None:
    """Carpeta ``proyectos/<nombre>`` de un proyecto, a partir de la carpeta, el .report.json o su Word."""

    path = Path(path).expanduser().resolve()
    if path.is_dir():
        return path if (path / GENERATED_DIRNAME).is_dir() else None
    if path.parent.name.casefold() == GENERATED_DIRNAME:
        return path.parent.parent
    if (path.parent / GENERATED_DIRNAME).is_dir():
        return path.parent
    return None


def _ignored(relative: Path) -> bool:
    parts = relative.parts
    if any(part.startswith(".") or part == "__pycache__" for part in parts):
        return True                        # .versiones, carpetas temporales de compilación
    name = parts[-1]
    lower = name.casefold()
    return (lower.endswith((".bak", ".tmp")) or name.startswith("~$")      # ~$: archivo de bloqueo de Word
            or lower in {"thumbs.db", "desktop.ini"})


def project_files(folder: Path) -> list[Path]:
    """Archivos que forman el proyecto (sin versiones, copias .bak ni archivos de bloqueo de Word)."""

    folder = Path(folder)
    if not folder.is_dir():
        return []
    return sorted(path for path in folder.rglob("*")
                  if path.is_file() and not _ignored(path.relative_to(folder)))


def user_sql_files(folder: Path) -> list[Path]:
    """SQL que escribe el usuario en generado/: consultas y fórmulas de Reports (no los generados).

    Primero los de generado/ (q_*.sql antes que los demás), después los de subcarpetas.
    """

    folder = Path(folder)
    generated = folder / GENERATED_DIRNAME
    if not generated.is_dir():
        return []
    files = [path for path in generated.rglob("*.sql")
             if not _ignored(path.relative_to(folder)) and not is_generated(path)]
    return sorted(files, key=lambda path: (len(path.relative_to(generated).parts),
                                           not path.name.casefold().startswith("q_"), path.name.casefold()))


def is_generated(path: Path) -> bool:
    """Archivo que el compilador rehace: no cuenta para saber si el proyecto cambió."""

    path = Path(path)
    if path.name.casefold() in GENERATED_NAMES:
        return True
    if path.suffix.casefold() not in {".sql", ".js"}:
        return False
    try:
        with path.open("r", encoding="utf-8-sig", errors="replace") as handle:
            first = handle.readline()
    except OSError:
        return False
    return f"generado por {COMPILER_NAME}" in first.casefold()


def _digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def _relative(folder: Path, path: Path) -> str:
    return path.relative_to(folder).as_posix()


def fingerprint(folder: Path, files: Iterable[Path] | None = None) -> str:
    """Huella de los archivos fuente (sin los generados): igual huella = mismo proyecto."""

    folder = Path(folder)
    digest = hashlib.sha256()
    for path in files if files is not None else project_files(folder):
        if not is_generated(path):
            digest.update(f"{_relative(folder, path)}\0{_digest(path)}\n".encode("utf-8"))
    return digest.hexdigest()


# ------------------------ VERSIONES ------------------------
def _versions_dir(folder: Path) -> Path:
    return Path(folder) / VERSIONS_DIRNAME


def _read_version(path: Path) -> Version | None:
    try:
        raw = json.loads((path / METADATA_NAME).read_text(encoding="utf-8"))
        return Version(
            id=path.name, path=path, created=datetime.fromisoformat(raw["created"]), reason=str(raw["reason"]),
            note=str(raw.get("note") or ""), valid=raw.get("valid"), fingerprint=str(raw.get("fingerprint") or ""),
            files=tuple(str(item["path"]) for item in raw.get("files", [])),
            permanent=path.name == BASE_ID or raw.get("permanent") is True,
        )
    except (OSError, ValueError, KeyError, TypeError):
        return None


def list_versions(project: Path) -> list[Version]:
    """Versiones del proyecto, de la más reciente a la más antigua."""

    folder = project_folder(project)
    directory = _versions_dir(folder) if folder is not None else None
    if directory is None or not directory.is_dir():
        return []
    found = [version for path in directory.iterdir()
             if path.is_dir() and not path.name.startswith(".") and path.name != BASE_ID
             and (version := _read_version(path)) is not None]
    return sorted(found, key=lambda version: (version.created, version.id), reverse=True)


def version_size(version: Version) -> int:
    """Bytes de los archivos realmente guardados en la carpeta de la versión."""

    try:
        return sum(path.stat().st_size for path in version.path.rglob("*") if path.is_file())
    except OSError:
        return 0


def _write_metadata(path: Path, version: Version, files: list[Path], folder: Path) -> None:
    from . import __version__

    payload = {
        "created": version.created.isoformat(timespec="seconds"),
        "reason": version.reason, "note": version.note, "valid": version.valid,
        "permanent": version.permanent,
        "fingerprint": version.fingerprint, "tool": f"{COMPILER_NAME} {__version__}",
        "files": [{"path": _relative(folder, item), "size": item.stat().st_size,
                   "generated": is_generated(item)} for item in files],
    }
    temporary = path / (METADATA_NAME + ".tmp")
    temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(temporary, path / METADATA_NAME)


def _new_id(directory: Path, when: datetime) -> str:
    base = when.strftime("%Y-%m-%d_%H%M%S")
    candidate, number = base, 2
    while (directory / candidate).exists():
        candidate, number = f"{base}-{number}", number + 1
    return candidate


def _prune(folder: Path, protect: set[str]) -> None:
    """Deja las MAX_VERSIONS recientes no permanentes, la última válida y las protegidas."""

    versions = list_versions(folder)
    keep = {version.id for version in versions if version.permanent}
    keep.update(version.id for version in [v for v in versions if not v.permanent][:MAX_VERSIONS])
    keep.update(protect)
    latest_valid = next((version for version in versions if version.valid), None)
    if latest_valid is not None:
        keep.add(latest_valid.id)
    for version in versions:
        if version.id not in keep:
            shutil.rmtree(version.path, ignore_errors=True)


def _refresh(version: Version, folder: Path, files: list[Path], *, reason: str, valid: bool | None,
             note: str) -> Version:
    """La última versión ya tiene estas fuentes: se actualizan su estado y sus archivos generados."""

    for relative in version.files:
        stored = version.file(relative)
        if is_generated(stored) and stored.exists():
            stored.unlink()
    for path in files:
        if is_generated(path):
            target = version.file(_relative(folder, path))
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(path, target)
    updated = Version(
        id=version.id, path=version.path, created=version.created,
        reason=version.reason if valid is None or version.valid == valid else reason,
        note=note or version.note, valid=version.valid if valid is None else valid,
        fingerprint=version.fingerprint, files=tuple(_relative(folder, path) for path in files),
        permanent=version.permanent,
    )
    _write_metadata(version.path, updated, files, folder)
    return updated


def save_version(project: Path, reason: str, *, note: str = "", valid: bool | None = None,
                 protect: Iterable[str] = (), now: datetime | None = None,
                 manual: bool = False) -> Version | None:
    """Guarda el estado actual del proyecto si lo pidió el usuario (``manual=True``).

    Las llamadas de la herramienta antes de cambiar archivos (sin ``manual``) no crean
    versiones: devuelven None, igual que si no fuera un proyecto o aún no tuviera archivos.
    Un guardado manual siempre crea una versión nueva.

    Lanza VersionError si no se pudo guardar.
    """

    if not manual:
        return None
    folder = project_folder(project)
    if folder is None:
        return None
    files = project_files(folder)
    if not files:
        return None
    try:
        current_print = fingerprint(folder, files)
        versions = list_versions(folder)
        directory = _versions_dir(folder)
        directory.mkdir(parents=True, exist_ok=True)
        when = (now or datetime.now()).replace(microsecond=0)
        if versions and when <= versions[0].created:
            when = versions[0].created + timedelta(seconds=1)
        staging = Path(tempfile.mkdtemp(prefix=".nueva-", dir=directory))
        try:
            for path in files:
                target = staging / FILES_DIRNAME / path.relative_to(folder)
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, target)
            version = Version(id=_new_id(directory, when), path=directory, created=when, reason=reason,
                              note=note, valid=valid, fingerprint=current_print,
                              files=tuple(_relative(folder, path) for path in files))
            final = directory / version.id
            version = replace(version, path=final)
            _write_metadata(staging, version, files, folder)
            os.replace(staging, final)
        except BaseException:
            shutil.rmtree(staging, ignore_errors=True)
            raise
        _prune(folder, {*protect, version.id})
        return version
    except OSError as exc:
        raise VersionError(f"No se pudo guardar una versión del proyecto en {_versions_dir(folder)}: {exc}") from exc


# Advertencias con las que una compilación no cuenta como «válida»: el SQL todavía es el esqueleto,
# una constante conserva su valor provisional o se aceptaron errores del SQL.
SKELETON_CODES = frozenset({"PROJECT-110", "LAYOUT-PROJECT-110", "LAYOUT-PROJECT-111"})
ACCEPTED_SQL_CODES = frozenset({"SQL-REV-010", "SQL-REV-011"})


def pending_reason(diagnostics) -> str | None:
    codes = {item.code for item in getattr(diagnostics, "items", ())}
    if codes & ACCEPTED_SQL_CODES:
        return "compilada con errores del SQL aceptados"
    if codes & SKELETON_CODES:
        return "compilada con el SQL o las constantes provisionales"
    return None


def record_compilation(result) -> tuple[Version | None, str | None]:
    """Tras compilar sin errores, marca si la última versión guardada compila.

    No crea versiones: solo si la última tiene exactamente las fuentes compiladas, queda
    marcada como válida (o como no válida, si el SQL o las constantes son provisionales) y
    guarda los archivos generados. Devuelve (versión marcada o None, aviso). Un fallo al
    marcarla no deshace la compilación: se avisa.
    """

    if not getattr(result, "valid", False) or not getattr(result, "artifacts", ()):
        return None, None
    folder = project_folder(getattr(result, "project_path", None) or Path("."))
    if folder is None:
        return None, None
    try:
        versions = list_versions(folder)
        files = project_files(folder)
        if not versions or not files or versions[0].fingerprint != fingerprint(folder, files):
            return None, None
        valid = pending_reason(getattr(result, "diagnostics", None)) is None
        return _refresh(versions[0], folder, files, reason=versions[0].reason, valid=valid, note=""), None
    except OSError as exc:
        return None, f"La compilación es correcta, pero no se pudo marcar la última versión: {exc}"


def find_version(project: Path, version_id: str) -> Version | None:
    if version_id == BASE_ID:
        return base_version(project)
    return next((version for version in list_versions(project) if version.id == version_id), None)


def set_version_permanent(project: Path, version_id: str, permanent: bool) -> Version:
    """Protege o desprotege una copia normal sin modificar sus archivos."""

    if version_id == BASE_ID:
        raise VersionError("La versión base siempre es permanente.")
    version = find_version(project, version_id)
    if version is None:
        raise VersionError("No se encontró la versión seleccionada.")
    if version.permanent == permanent:
        return version
    metadata = version.path / METADATA_NAME
    temporary: Path | None = None
    try:
        raw = json.loads(metadata.read_text(encoding="utf-8"))
        raw["permanent"] = permanent
        with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=version.path,
                                         prefix=".version-", suffix=".tmp", delete=False) as handle:
            temporary = Path(handle.name)
            json.dump(raw, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        os.replace(temporary, metadata)
    except (OSError, ValueError) as exc:
        raise VersionError(f"No se pudo actualizar la protección de la versión: {exc}") from exc
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return replace(version, permanent=permanent)


def update_note(project: Path, version_id: str, note: str) -> Version | None:
    """Actualiza la descripción de una versión normal o de la versión base."""

    version = find_version(project, version_id)
    folder = project_folder(project)
    if version is None or folder is None:
        return None
    updated = replace(version, note=note.strip())
    metadata = version.path / METADATA_NAME
    temporary: Path | None = None
    try:
        raw = json.loads(metadata.read_text(encoding="utf-8"))
        raw["note"] = updated.note
        with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=version.path,
                                         prefix=".version-", suffix=".tmp", delete=False) as handle:
            temporary = Path(handle.name)
            json.dump(raw, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        os.replace(temporary, metadata)
    except (OSError, ValueError) as exc:
        raise VersionError(f"No se pudo guardar la descripción de la versión: {exc}") from exc
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return updated


def delete_version(project: Path, version_id: str) -> int:
    """Borra una copia normal no permanente y devuelve el espacio que ocupaba."""

    folder = project_folder(project)
    if folder is None or version_id == BASE_ID:
        raise VersionError("La versión base no se puede eliminar.")
    version = find_version(folder, version_id)
    if version is None:
        raise VersionError("No se encontró la versión seleccionada.")
    if version.permanent:
        raise VersionError("Quite primero la marca Permanente de esta versión.")
    directory = _versions_dir(folder).resolve()
    target = version.path.resolve()
    if version.path.is_symlink() or target.parent != directory:
        raise VersionError("La carpeta de la versión está fuera del proyecto.")
    size = version_size(version)
    try:
        shutil.rmtree(target)
    except OSError as exc:
        raise VersionError(f"No se pudo eliminar la versión: {exc}") from exc
    return size


# ------------------------ VERSIÓN BASE DEL SQL MIGRADO ------------------------
def base_version(project: Path) -> Version | None:
    """La versión base del SQL (la migración), o None si el proyecto no la tiene."""

    folder = project_folder(project)
    path = _versions_dir(folder) / BASE_ID if folder is not None else None
    return _read_version(path) if path is not None and path.is_dir() else None


def save_base(project: Path, reason: str, contents: dict[str, str], *, now: datetime | None = None) -> Version:
    """Guarda la versión base: ``contents`` es ruta en el proyecto (``generado/q_x.sql``) -> texto migrado.

    Solo una vez: si ya existe, no se reemplaza.
    """

    folder = project_folder(project)
    if folder is None:
        raise VersionError("No es un proyecto de proyectos/<nombre>/ (falta su carpeta generado).")
    if base_version(folder) is not None:
        raise VersionError("El proyecto ya tiene su versión base; no se reemplaza.")
    if not contents:
        raise VersionError("La migración no dejó SQL para guardar como versión base.")
    directory = _versions_dir(folder)
    final = directory / BASE_ID
    try:
        directory.mkdir(parents=True, exist_ok=True)
        staging = Path(tempfile.mkdtemp(prefix=".nueva-", dir=directory))
        try:
            stored = staging / FILES_DIRNAME
            files = []
            for relative, text in sorted(contents.items()):
                target = stored / Path(relative)
                if stored.resolve() not in target.resolve().parents:
                    raise VersionError(f"Ruta fuera del proyecto en la versión base: {relative}")
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(text.encode("utf-8"))
                files.append(target)
            version = Version(id=BASE_ID, path=final, created=(now or datetime.now()).replace(microsecond=0),
                              reason=reason, fingerprint=fingerprint(stored, files),
                              files=tuple(_relative(stored, path) for path in files))
            _write_metadata(staging, version, files, stored)
            os.rename(staging, final)                    # falla si otra ventana la creó a la vez
        except BaseException:
            shutil.rmtree(staging, ignore_errors=True)
            raise
    except OSError as exc:
        raise VersionError(f"No se pudo guardar la versión base en {final}: {exc}") from exc
    return version


def restore_from_base(project: Path, files: Iterable[str] | None = None) -> RestoreResult:
    """Vuelve SQL a como están en la versión base (todos, o los indicados con su ruta en el proyecto).

    No guarda una versión del estado actual. Un ajuste de fórmula hecho después de la migración
    (``generado/codigo_reports/x.sql`` que la base no tiene) se quita: vuelve a usarse la función
    del .rdf. Las consultas q_*.sql agregadas después no se tocan.
    """

    result = RestoreResult()
    folder = project_folder(project)
    base = base_version(project) if folder is not None else None
    if folder is None or base is None:
        result.error = "El proyecto no tiene versión base."
        return result
    result.version = base
    adjustments = [relative for relative in (_relative(folder, path) for path in user_sql_files(folder))
                   if relative not in base.files and _is_formula_adjustment(relative)]
    wanted = list(base.files) + adjustments if files is None else [relative for relative in files]
    outside = [relative for relative in wanted if relative not in base.files and relative not in adjustments]
    if outside:
        result.error = "La versión base no tiene " + ", ".join(outside) + "."
        return result
    missing = [relative for relative in wanted if relative in base.files and not base.file(relative).is_file()]
    if missing:
        result.error = "La versión base está incompleta (faltan " + ", ".join(missing) + "); no se restauró."
        return result
    removals = [relative for relative in wanted if relative in adjustments]
    changing = [relative for relative in wanted if relative in base.files and (
        not (folder / Path(relative)).is_file() or _digest(folder / Path(relative)) != _digest(base.file(relative)))]
    if not changing and not removals:
        return result
    busy = locked_files([folder / Path(relative) for relative in changing + removals])
    if busy:
        result.error = ("Cierre estos archivos y vuelva a intentar: "
                        + ", ".join(_relative(folder, path) for path in busy) + ".")
        return result
    touched = changing + removals
    names = ", ".join(Path(relative).name for relative in touched[:3]) + ("…" if len(touched) > 3 else "")
    try:
        safety = _safety_copy(folder)
    except OSError as exc:
        result.error = f"No se pudo preparar la copia de seguridad temporal: {exc}."
        return result
    try:
        _apply(folder, replace(base, files=tuple(changing)), removals, result)
    except OSError as exc:
        result.error = f"No se pudo volver a la versión base: {exc}."
        _rollback_restore(folder, result, safety)
    _drop_safety(safety, result)
    return result


def _is_formula_adjustment(relative: str) -> bool:
    """generado/<carpeta>/x.sql: fórmula de Reports ajustada (las consultas q_*.sql van en generado/)."""

    parts = relative.split("/")
    return len(parts) >= 3 and parts[0].casefold() == GENERATED_DIRNAME


# ------------------------ RESTAURACIÓN ------------------------
def locked_files(paths: Iterable[Path]) -> list[Path]:
    """Archivos que otro programa tiene abiertos para escribir (por ejemplo, el Word abierto)."""

    busy = []
    for path in paths:
        if not Path(path).exists():
            continue
        try:
            with Path(path).open("r+b"):
                pass
        except PermissionError:
            busy.append(Path(path))
        except OSError:
            pass
    return busy


def _restorable_removal(relative: str, path: Path) -> bool:
    """Al restaurar se quitan los archivos de generado/ y los generados que la versión no tenía.

    Los demás archivos propios de la carpeta (por ejemplo, un script de diagnóstico) se conservan.
    """

    return relative.split("/", 1)[0].casefold() == GENERATED_DIRNAME or is_generated(path)


def restore_version(project: Path, version_id: str) -> RestoreResult:
    """Vuelve el proyecto a una versión. El estado actual no se guarda como versión.

    Mientras se copian los archivos, una copia temporal del proyecto (fuera de .versiones)
    permite deshacer lo aplicado si algo falla; al terminar se borra.
    """

    if version_id == BASE_ID:
        return restore_from_base(project)
    result = RestoreResult()
    folder = project_folder(project)
    version = find_version(project, version_id) if folder is not None else None
    if folder is None or version is None:
        result.error = "No existe esa versión del proyecto."
        return result
    result.version = version
    missing = [relative for relative in version.files if not version.file(relative).is_file()]
    if missing:
        result.error = "La versión está incompleta (faltan " + ", ".join(missing) + "); no se restauró."
        return result
    current = {_relative(folder, path): path for path in project_files(folder)}
    removals = [relative for relative, path in current.items()
                if relative not in version.files and _restorable_removal(relative, path)]
    changing = [folder / relative for relative in version.files
                if relative in current and _digest(current[relative]) != _digest(version.file(relative))]
    busy = locked_files(changing + [current[relative] for relative in removals])
    if busy:
        result.error = ("Cierre estos archivos (probablemente están abiertos en Word) y vuelva a intentar: "
                        + ", ".join(_relative(folder, path) for path in busy) + ".")
        return result
    try:
        safety = _safety_copy(folder)
    except OSError as exc:
        result.error = f"No se pudo preparar la copia de seguridad temporal: {exc}."
        return result
    try:
        _apply(folder, version, removals, result)
    except OSError as exc:
        result.error = f"No se pudo restaurar la versión: {exc}."
        _rollback_restore(folder, result, safety)
    _drop_safety(safety, result)
    return result


def _safety_copy(folder: Path) -> Version:
    """Copia temporal del proyecto, fuera de .versiones, para deshacer una restauración fallida."""

    files = project_files(folder)
    directory = Path(tempfile.mkdtemp(prefix="restaurar-"))
    try:
        for path in files:
            target = directory / FILES_DIRNAME / path.relative_to(folder)
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(path, target)
    except BaseException:
        shutil.rmtree(directory, ignore_errors=True)
        raise
    return Version(id="copia-temporal", path=directory, created=datetime.now().replace(microsecond=0),
                   reason="copia temporal", files=tuple(_relative(folder, path) for path in files))


def _drop_safety(safety: Version, result: RestoreResult) -> None:
    """Borra la copia temporal, salvo que haga falta para recuperar el proyecto a mano."""

    if result.kept_copy is None:
        shutil.rmtree(safety.path, ignore_errors=True)


def _apply(folder: Path, version: Version, removals: list[str], result: RestoreResult) -> None:
    for relative in version.files:
        source, target = version.file(relative), folder / Path(relative)
        if target.is_file() and _digest(target) == _digest(source):
            continue
        target.parent.mkdir(parents=True, exist_ok=True)
        temporary = target.with_name(f".{target.name}.restaurando")
        try:
            shutil.copy2(source, temporary)
            os.replace(temporary, target)
        finally:
            temporary.unlink(missing_ok=True)
        result.written.append(relative)
    for relative in removals:
        path = folder / Path(relative)
        if path.exists():
            path.unlink()
            result.removed.append(relative)


def _rollback_restore(folder: Path, result: RestoreResult, safety: Version) -> None:
    """Revierte los archivos aplicados; si no puede, conserva la copia temporal y dice dónde está."""

    try:
        rollback = RestoreResult()
        _apply(folder, safety, [relative for relative in result.written
                                if relative not in safety.files], rollback)
        result.error += " El proyecto quedó como estaba antes de restaurar."
    except OSError:
        result.kept_copy = safety.path / FILES_DIRNAME
        result.error += f" Recupere el estado anterior desde la copia en {result.kept_copy}."


# ------------------------ COMPARACIÓN DE VERSIONES ------------------------
def compare_version(project: Path, version_id: str) -> list[FileChange]:
    """Qué cambió entre una versión y el proyecto actual (solo archivos distintos)."""

    folder = project_folder(project)
    version = find_version(project, version_id) if folder is not None else None
    if folder is None or version is None:
        return []
    scope = user_sql_files(folder) if version.id == BASE_ID else project_files(folder)
    current = {_relative(folder, path): path for path in scope}
    changes = []
    for relative in sorted(set(current) | set(version.files)):
        stored = version.file(relative)
        if relative not in current:
            changes.append(FileChange(relative, "solo en la versión", is_generated(stored)))
        elif relative not in version.files:
            changes.append(FileChange(relative, "solo ahora", is_generated(current[relative])))
        elif _digest(stored) != _digest(current[relative]):
            changes.append(FileChange(relative, "cambiado", is_generated(current[relative])))
    return changes


def _readable_lines(path: Path) -> list[str]:
    if not path.is_file():
        return []
    if path.suffix.casefold() == ".docx":
        return docx_text(path)
    if path.suffix.casefold() in TEXT_SUFFIXES:
        return path.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    return [f"(archivo binario, {path.stat().st_size} bytes)"]


def docx_text(path: Path) -> list[str]:
    """El texto del Word, un renglón por párrafo (encabezado, cuerpo y pie), para comparar versiones."""

    from docx import Document
    from docx.oxml.ns import qn

    document = Document(str(path))
    lines: list[str] = []
    zones = [("Encabezado", section.header._element) for section in document.sections[:1]]
    zones += [("Cuerpo", document.element.body)]
    zones += [("Pie", section.footer._element) for section in document.sections[:1]]
    for label, root in zones:
        for paragraph in root.iter(qn("w:p")):
            text = "".join(node.text or "" for node in paragraph.iter(qn("w:t"))).strip()
            if text:
                lines.append(f"[{label}] {text}")
    return lines


def text_diff(project: Path, version_id: str, relative: str) -> str:
    """Diferencias de un archivo entre la versión y el proyecto actual (el Word, por su texto)."""

    folder = project_folder(project)
    version = find_version(project, version_id) if folder is not None else None
    if folder is None or version is None:
        return ""
    before = _readable_lines(version.file(relative)) if relative in version.files else []
    after = _readable_lines(folder / Path(relative))
    source = "versión base" if version.id == BASE_ID else f"versión {version.label}"
    return "\n".join(difflib.unified_diff(before, after, fromfile=f"{source}/{relative}",
                                          tofile=f"actual/{relative}", lineterm=""))
