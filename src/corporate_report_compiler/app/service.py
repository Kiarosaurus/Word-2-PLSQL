"""Lo que pide la ventana de trabajo, resuelto con las funciones del compilador.

Aquí no se reimplementa ninguna regla: se valida y compila con ``validate_project`` /
``compile_project``, se crean proyectos con ``import_docx`` / ``create_from_rdf``, se
guardan versiones con ``versions`` y cada diagnóstico llega con su lugar en el Word
(``source_map``). Todo devuelve diccionarios simples, listos para enviarse como JSON.
Este módulo no depende de la ventana: se prueba sin abrirla.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import json
import os
from pathlib import Path
import re
import time
from typing import Any, Callable

from ..apex_guide import process_code
from ..compiler import CompilationResult, compile_project, validate_project
from ..diagnostics import Diagnostics
from ..layout_compiler import is_layout_project, load_layout_project
from ..project import project_template
from ..preview import MODES as PREVIEW_MODES, render as render_preview
from ..project_names import ProjectNameError, find_folder, page_part, parse_folder, rename_folder
from ..markers import catalog as marker_catalog, format_marker, spec_for, zone_text
from ..marker_examples import example as marker_example, kinds as example_kinds
from ..source_map import describe_origin
from ..review import describe_fix
from ..sql_review import (
    BLOCKING as SQL_BLOCKING, QueryExpectation, available as review_available, expectations, review_text,
)
from ..versions import (
    BASE_ID, VersionError, compare_version, list_versions, pending_reason, record_compilation, restore_from_base,
    is_generated, restore_version, save_version, text_diff, user_sql_files,
)
from ..workspace import (
    PAGE_PLACEHOLDER, current_page, default_projects_root, ensure_migration_base, existing_page, files_to_replace,
    format_import,
    import_docx, name_project_folder, project_folder_name, workspace_outputs, WorkspacePaths,
)
from .watcher import Signature, signature

PROJECT_SUFFIX = ".report.json"
PAGE_NUMBER = re.compile(r"0|[1-9][0-9]{0,5}")


class ServiceError(Exception):
    """Pedido que no se puede atender; el mensaje es para el usuario."""


@dataclass(frozen=True, slots=True)
class ProjectRef:
    id: str                    # carpeta del proyecto relativa a proyectos/, con «/»
    folder: Path
    report: Path               # generado/<nombre>.report.json
    docx: Path | None

    @property
    def name(self) -> str:
        return self.folder.name

    @property
    def code(self) -> str:
        """El código del reporte: el nombre del Word y de los archivos de generado/ (no cambia)."""

        return self.report.name[:-len(PROJECT_SUFFIX)]

    def naming(self) -> dict[str, Any]:
        """Código, página y descripción según el nombre de la carpeta («P39 - EJ_MATERIALES - …»)."""

        parsed = parse_folder(self.name, self.code)
        return {"code": self.code, "page": parsed.page if parsed else None,
                "description": parsed.description if parsed else "", "standard": parsed is not None}

    @property
    def generated(self) -> Path:
        return self.report.parent


def _skipped(relative: Path) -> bool:
    return any(part.startswith(".") or part.casefold() == "_temporal" for part in relative.parts)


def project_docx(report: Path) -> Path | None:
    """El Word del proyecto, según su .report.json (con las mismas reglas de ruta del compilador)."""

    return project_template(report, Diagnostics())


# Ejemplo de referencia: la ventana lo copia a proyectos/demo/ si falta, para que se pueda abrir y
# modificar sin tocar el original (que usan las pruebas y la documentación).
DEMO_ID = "demo/cuenta_academica"
DEMO_SOURCE = Path(__file__).resolve().parents[3] / "fixtures" / "academico" / "cuenta_academica"


DEMO_MARK = ".demo"        # huella de lo que se copió: si la copia sigue igual, se puede renovar
# Copias de una demo anterior hechas antes de que existiera la huella (sin modificar por el usuario).
_OLD_DEMOS = {"94b4470e0ed2730782373afb2e489ca5cfa04fad932cfb80311fbd4d9ef5d533"}


def demo_fingerprint(folder: Path) -> str:
    """Huella de lo que el usuario edita en la demo: el Word, el proyecto y sus consultas.

    No incluye lo que escribe la compilación (layout.json, el package, el Process), y los finales de
    línea no cuentan: Git los puede cambiar al copiar.
    """

    import hashlib

    digest = hashlib.sha256()
    sources = [folder / "cuenta_academica.docx", *sorted((folder / "generado").glob("*.report.json")),
               *sorted((folder / "generado").glob("q_*.sql"))]
    for path in sources:
        if not path.is_file():
            continue
        data = path.read_bytes()
        if path.suffix != ".docx":
            data = data.replace(b"\r\n", b"\n")
        digest.update(path.relative_to(folder).as_posix().encode("utf-8") + b"\0")
        digest.update(hashlib.sha256(data).digest())
    return digest.hexdigest()


def ensure_demo(root: Path) -> None:
    """Deja en ``root/demo/`` una copia de trabajo del ejemplo de referencia.

    La crea si falta. Si existe y el usuario no la modificó (su huella es la de lo que se copió), la
    renueva cuando el ejemplo cambió; si la modificó, no la toca.
    """

    import shutil

    if not DEMO_SOURCE.is_dir():
        return
    target = Path(root) / DEMO_ID
    current = demo_fingerprint(DEMO_SOURCE)
    if (target / "generado").is_dir():
        mark = target / DEMO_MARK
        copied = mark.read_text(encoding="utf-8").strip() if mark.is_file() else None
        mine = demo_fingerprint(target)
        if mine == current:
            if copied != current:
                mark.write_text(current, encoding="utf-8")
            return
        if mine != copied and not (copied is None and mine in _OLD_DEMOS):
            return                                  # el usuario la cambió: es suya
    shutil.copytree(DEMO_SOURCE, target, dirs_exist_ok=True,
                    ignore=shutil.ignore_patterns(".versiones", "_temporal", "__pycache__"))
    (target / DEMO_MARK).write_text(current, encoding="utf-8")


def find_projects(root: Path) -> list[ProjectRef]:
    """Proyectos de ``proyectos/``: cada ``<carpeta>/generado/<nombre>.report.json``."""

    root = Path(root).resolve()
    if not root.is_dir():
        return []
    found = []
    for report in sorted(root.rglob("*" + PROJECT_SUFFIX)):
        relative = report.relative_to(root)
        if report.parent.name.casefold() != "generado" or _skipped(relative.parent):
            continue
        folder = report.parent.parent
        found.append(ProjectRef(folder.relative_to(root).as_posix(), folder, report, project_docx(report)))
    return found


def editable_sql(project: ProjectRef) -> list[Path]:
    """SQL que escribe el usuario: las consultas y las fórmulas de Reports (no los generados)."""

    return user_sql_files(project.folder)


def _stamp(moment: float | datetime | None) -> str | None:
    if moment is None:
        return None
    value = moment if isinstance(moment, datetime) else datetime.fromtimestamp(moment)
    return value.strftime("%d/%m/%Y %H:%M")


def _version_dict(version) -> dict[str, Any]:
    return {"id": version.id, "label": version.label, "reason": version.reason, "note": version.note,
            "valid": version.valid, "description": version.describe()}


def diagnostics_payload(result: CompilationResult, project: ProjectRef | None = None) -> dict[str, Any]:
    """Los diagnósticos para la ventana, cada uno con su lugar en palabras y su archivo SQL si lo tiene."""

    data = result.diagnostics.to_dict(origins=True)
    fixes = {(issue.get("code"), issue.get("message"), issue.get("location")): issue
             for issue in result.diagnostics.marker_issues if issue.get("fix")}
    items = []
    for item in data["diagnostics"]:
        origin = item.get("origin")
        entry = dict(item, where=describe_origin(origin))
        issue = fixes.get((item.get("code"), item.get("message"), item.get("location")))
        if item.get("detail"):                      # disparador del RDF: el mismo texto que la terminal
            from ..trigger_detail import detail_lines

            entry["detail_text"] = "\n".join(detail_lines(item["detail"]))
        if issue is not None:                       # corrección inequívoca del marcador (como la copia de revisión)
            entry.update(written=issue["written"], fix=issue["fix"], change=describe_fix(issue["written"], issue["fix"]))
        file = (origin or {}).get("file")
        location = str(item.get("location") or "")
        if not file and location.casefold().endswith(".sql"):
            file = location                         # diagnóstico de una consulta sin origen: su archivo
            entry["where"] = describe_origin({"file": file})
        if file and project is not None:
            path = Path(file)
            path = path if path.is_absolute() else project.generated / path
            try:
                entry["file"] = path.resolve().relative_to(project.generated.resolve()).as_posix()
            except ValueError:
                pass
        items.append(entry)
    return {"valid": data["valid"], "errors": data["errors"], "warnings": data["warnings"],
            "items": items, "kind": result.kind}


class Workbench:
    """Estado de la ventana: la carpeta de proyectos y el proyecto abierto."""

    def __init__(self, root: Path | None = None, *, demo: bool | None = None) -> None:
        self.root = Path(root or default_projects_root()).resolve()
        self.demo = root is None if demo is None else demo     # la carpeta real siempre muestra el ejemplo
        self.current: ProjectRef | None = None
        # Revisión del SQL: lo que el reporte espera de cada consulta (de la última validación
        # correcta) y lo ya revisado por archivo, para no volver a leer lo que no cambió.
        self._expected: dict[str, QueryExpectation] = {}
        self._reviewed: dict[str, tuple[Any, list[dict[str, Any]]]] = {}
        # Vista previa: el layout de la última validación correcta (y si la última falló).
        self._definition: dict[str, Any] | None = None
        self._definition_at = ""
        self._definition_stale = False
        self.word = None                    # enlace con Word (WordLink); se crea al primer uso

    # ------------------------------------------------------------ biblioteca
    def library(self) -> dict[str, Any]:
        if self.demo:
            try:
                ensure_demo(self.root)
            except OSError:
                pass                                # sin permiso de escritura: la biblioteca sigue sin el ejemplo
        projects = []
        for project in find_projects(self.root):
            versions = list_versions(project.folder)
            valid = next((version for version in versions if version.valid), None)
            sources = [path for path in [project.docx, project.report, *editable_sql(project)]
                       if path is not None and path.exists()]
            modified = max((path.stat().st_mtime for path in sources), default=None)
            if valid is None:
                state, text = "new", "Sin compilación válida guardada"
            elif modified is not None and modified > valid.created.timestamp() + 1:
                state, text = "changed", f"Cambios desde la versión válida del {_stamp(valid.created)}"
            else:
                state, text = "valid", f"Compilado sin errores el {_stamp(valid.created)}"
            naming = project.naming()
            # La página de la carpeta sale de los Page Items: si se cambiaron y la carpeta no, se avisa.
            items_page = page_part(current_page(project.report))
            mismatch = None
            if naming["standard"] and items_page and naming["page"] and naming["page"] != items_page:
                mismatch = (f"La carpeta dice P{naming['page']} y los Page Items P{items_page}: abra el proyecto "
                            "y pulse «Cambiar el nombre».")
            projects.append({
                "id": project.id, "name": project.name, "group": str(Path(project.id).parent.as_posix()),
                **naming, "page_mismatch": mismatch,
                "state": state, "state_text": text, "modified": _stamp(modified),
                "modified_ts": modified or 0, "has_word": project.docx is not None and project.docx.exists(),
                "demo": project.id == DEMO_ID,
            })
        return {"root": str(self.root), "projects": projects}

    def _project(self, project_id: str) -> ProjectRef:
        project = next((item for item in find_projects(self.root) if item.id == project_id), None)
        if project is None:
            raise ServiceError(f"No existe el proyecto «{project_id}» en {self.root}.")
        return project

    def _require(self) -> ProjectRef:
        if self.current is None:
            raise ServiceError("Abra un proyecto primero.")
        return self.current

    # ------------------------------------------------------------ proyecto
    def open(self, project_id: str) -> dict[str, Any]:
        self.current = self._project(project_id)
        self._expected, self._reviewed = {}, {}
        self._definition, self._definition_at, self._definition_stale = None, "", False
        return self.details()

    def details(self) -> dict[str, Any]:
        project = self._require()
        return {
            "id": project.id, "name": project.name, "folder": str(project.folder), **project.naming(),
            "items_page": page_part(current_page(project.report)),
            "docx": str(project.docx) if project.docx else None,
            "docx_name": project.docx.name if project.docx else None,
            "sql": [self._sql_entry(project, path) for path in editable_sql(project)],
            "versions": self.versions()["versions"],
            "base": self.base()["base"],
        }

    @staticmethod
    def _sql_entry(project: ProjectRef, path: Path) -> dict[str, Any]:
        relative = path.relative_to(project.generated).as_posix()
        return {"path": relative, "name": path.name, "formula": "/" in relative}

    def watched_files(self) -> list[Path]:
        """Lo que escribe el usuario: el Word, el .report.json y sus SQL (no los generados)."""

        if self.current is None:
            return []
        project = self.current
        return [path for path in [project.docx, project.report, *editable_sql(project)] if path is not None]

    def validate(self, project: ProjectRef | None = None) -> dict[str, Any]:
        project = project or self._require()
        started = time.perf_counter()
        # La coherencia del SQL con el Word la muestra la revisión del SQL (en segundo plano);
        # al compilar sí se comprueba y, si falla, la persona decide si compila de todos modos.
        result = validate_project(project.report, strict=True, check_sql=False)
        self._remember(project, result)
        payload = diagnostics_payload(result, project)
        payload["elapsed"] = round(time.perf_counter() - started, 2)
        payload["at"] = datetime.now().strftime("%H:%M:%S")
        payload["process"] = bool(process_code(result))
        payload["project"] = project.id
        payload["page"] = _page_of(result.definition)
        return payload

    def compile(self, accept_sql: bool = False) -> dict[str, Any]:
        project = self._require()
        output, process_directory = workspace_outputs(project.report)
        started = time.perf_counter()
        result = compile_project(project.report, output, strict=True, process_directory=process_directory,
                                 accept_sql=accept_sql)
        self._remember(project, result)
        version, warning = record_compilation(result)
        payload = diagnostics_payload(result, project)
        payload.update(
            elapsed=round(time.perf_counter() - started, 2), at=datetime.now().strftime("%H:%M:%S"),
            compiled=result.valid and bool(result.artifacts),
            artifacts=[_relative_to(project.folder, path) for path in result.artifacts],
            version=_version_dict(version) if version is not None else None, version_warning=warning,
            process=bool(process_code(result)), project=project.id, page=_page_of(result.definition),
            # Solo lo detiene el SQL (columna inexistente o desplazada): se puede compilar de todos modos.
            sql_blocked=not result.valid and all(item.code in SQL_BLOCKING for item in result.diagnostics.items
                                                 if item.severity == "ERROR"),
            accepted_sql=accept_sql and any(item.code in SQL_BLOCKING for item in result.diagnostics.items),
            pending=pending_reason(result.diagnostics) if result.valid else None,
        )
        return payload

    # ------------------------------------------------------------ revisión del SQL
    def _remember(self, project: ProjectRef, result: CompilationResult) -> None:
        if self.current is None or self.current.id != project.id:
            return
        if result.definition is not None:
            self._expected = expectations(result.definition)
            self._definition = result.definition
            self._definition_at = datetime.now().strftime("%H:%M:%S")
        self._definition_stale = result.definition is None

    # ------------------------------------------------------------ vista previa
    def preview(self, mode: str = "normal") -> dict[str, Any]:
        """HTML de la vista previa desde el layout compilado de la última validación correcta."""

        project = self._require()
        if mode not in PREVIEW_MODES:
            raise ServiceError(f"Modo de vista previa desconocido: {mode}")
        if self._definition is None:
            self.validate(project)
        if self._definition is None:
            raise ServiceError("El proyecto tiene errores: corríjalos para ver la vista previa.")
        return {"project": project.id, "mode": mode, "at": self._definition_at, "stale": self._definition_stale,
                "html": render_preview(self._definition, mode, title=f"Vista previa · {project.name}")}

    def review(self) -> dict[str, Any]:
        """Revisión de todos los SQL editables del proyecto (sintaxis y coherencia con el reporte)."""

        project = self._require()
        files = []
        for path in editable_sql(project):
            relative = path.relative_to(project.generated).as_posix()
            expected = self._expected.get(relative)
            try:
                stat = path.stat()
            except OSError:
                continue
            key = (stat.st_mtime_ns, stat.st_size, repr(expected))
            cached = self._reviewed.get(relative)
            if cached is not None and cached[0] == key:
                issues = cached[1]
            else:
                try:
                    text = path.read_text(encoding="utf-8-sig")
                except (OSError, UnicodeError):
                    continue
                issues = [issue.to_dict() for issue in review_text(text, relative, expected)]
                self._reviewed[relative] = (key, issues)
            if issues:
                files.append({"path": relative, "issues": issues})
        every = [issue for entry in files for issue in entry["issues"]]
        # La coherencia con el Word sale de la última validación correcta: sin ninguna no se revisa,
        # y con la plantilla con errores se revisa contra la última versión que validó.
        coherence = "none" if self._definition is None else ("stale" if self._definition_stale else "current")
        return {"project": project.id, "available": review_available(), "files": files, "coherence": coherence,
                "errors": sum(issue["severity"] == "error" for issue in every),
                "warnings": sum(issue["severity"] != "error" for issue in every)}

    def review_sql(self, relative: str, text: str) -> dict[str, Any]:
        """Revisión del texto que se está escribiendo (aún sin guardar)."""

        self._sql_path(relative)                       # solo SQL editables del proyecto
        issues = review_text(text, relative, self._expected.get(relative))
        return {"path": relative, "available": review_available(), "issues": [issue.to_dict() for issue in issues]}

    def process_text(self) -> str:
        """El bloque PL/SQL del proceso APEX (se genera en memoria, como «Copiar código APEX»)."""

        project = self._require()
        code = process_code(validate_project(project.report, strict=True, check_sql=False))
        if not code:
            raise ServiceError("El proyecto tiene errores: corríjalos para obtener el proceso APEX.")
        return code

    # ------------------------------------------------------------ SQL
    def _sql_path(self, relative: str) -> Path:
        project = self._require()
        path = (project.generated / relative).resolve()
        allowed = {item.resolve() for item in editable_sql(project)}
        if path not in allowed:
            raise ServiceError(f"«{relative}» no es un SQL editable de este proyecto.")
        return path

    def read_sql(self, relative: str) -> dict[str, Any]:
        path = self._sql_path(relative)
        raw = path.read_bytes()
        text = raw.decode("utf-8-sig", errors="replace")
        # El sello va como texto: en JavaScript un entero de 19 cifras pierde precisión.
        return {"path": relative, "text": text.replace("\r\n", "\n"), "stamp": str(path.stat().st_mtime_ns),
                "crlf": b"\r\n" in raw}

    def save_sql(self, relative: str, text: str, stamp: str | int | None = None, *,
                 force: bool = False) -> dict[str, Any]:
        """Guarda un SQL editado en la ventana. Si otro programa lo cambió desde que se leyó, avisa."""

        path = self._sql_path(relative)
        current = path.stat().st_mtime_ns
        if stamp is not None and str(current) != str(stamp) and not force:
            return {"conflict": True, "path": relative,
                    "message": f"{path.name} cambió fuera de esta ventana desde que lo abrió."}
        raw = path.read_bytes()
        newline = "\r\n" if b"\r\n" in raw else "\n"
        content = text.replace("\r\n", "\n")
        if newline != "\n":
            content = content.replace("\n", newline)
        temporary = path.with_name(f".{path.name}.guardando")
        try:
            temporary.write_bytes(content.encode("utf-8"))
            os.replace(temporary, path)
        finally:
            temporary.unlink(missing_ok=True)
        return {"conflict": False, "path": relative, "stamp": str(path.stat().st_mtime_ns)}

    # ------------------------------------------------------------ versiones
    def versions(self) -> dict[str, Any]:
        project = self._require()
        return {"versions": [_version_dict(version) for version in list_versions(project.folder)]}

    def save_version(self, note: str = "") -> dict[str, Any]:
        project = self._require()
        try:
            version = save_version(project.folder, "guardada a mano", note=note.strip())
        except VersionError as exc:
            raise ServiceError(str(exc)) from exc
        return {"version": _version_dict(version) if version else None, **self.versions()}

    def compare(self, version_id: str) -> dict[str, Any]:
        project = self._require()
        changes = compare_version(project.folder, version_id)
        return {"changes": [{"path": change.path, "status": change.status, "generated": change.generated}
                            for change in changes]}

    def diff(self, version_id: str, relative: str) -> dict[str, Any]:
        project = self._require()
        return {"path": relative, "diff": text_diff(project.folder, version_id, relative)}

    def restore(self, version_id: str) -> dict[str, Any]:
        project = self._require()
        result = restore_version(project.folder, version_id)
        if result.error:
            raise ServiceError(result.error)
        return {"written": result.written, "removed": result.removed,
                "saved": _version_dict(result.saved) if result.saved else None,
                "restored": _version_dict(result.version), **self.versions()}

    # ------------------------------------------------------------ versión base del SQL
    @staticmethod
    def _in_project(relative: str) -> str:
        """Ruta de un SQL relativa a generado/ (la de la ventana) -> relativa a la carpeta del proyecto."""

        return f"generado/{relative}"

    def base(self) -> dict[str, Any]:
        """La versión base del SQL migrado (si el proyecto se migró y aún no la tenía, se reconstruye)."""

        project = self._require()
        try:
            base = ensure_migration_base(project.report)
        except VersionError as exc:
            return {"base": None, "base_error": str(exc)}
        if base is None:
            return {"base": None}
        prefix = "generado/"
        return {"base": {**_version_dict(base), "files": [path.removeprefix(prefix) for path in base.files]}}

    def compare_base(self) -> dict[str, Any]:
        return self.compare(BASE_ID)

    def diff_base(self, relative: str) -> dict[str, Any]:
        if relative not in self._base_files():
            raise ServiceError(f"La versión base no tiene {relative}.")
        return self.diff(BASE_ID, self._in_project(relative))

    def _base_files(self) -> list[str]:
        base = self.base()["base"]
        return base["files"] if base else []

    def restore_base(self, relative: str | None = None) -> dict[str, Any]:
        """Vuelve un SQL (o todo el SQL) a la versión base; antes guarda una versión."""

        project = self._require()
        files = None if relative is None else [self._in_project(relative)]
        result = restore_from_base(project.folder, files)
        if result.error:
            raise ServiceError(result.error)
        return {"written": [path.removeprefix("generado/") for path in result.written],
                "removed": [path.removeprefix("generado/") for path in result.removed],
                "saved": _version_dict(result.saved) if result.saved else None, **self.versions()}

    # ------------------------------------------------------------ crear proyectos
    @staticmethod
    def _page(page: str) -> str:
        page = (page or "").strip().upper() or PAGE_PLACEHOLDER
        if page != PAGE_PLACEHOLDER and not PAGE_NUMBER.fullmatch(page):
            raise ServiceError("El número de página debe ser numérico (por ejemplo 42) o XX.")
        return page

    def suggested_page(self, docx: str) -> str:
        return existing_page(Path(docx), self.root) or ""

    def suggested_description(self, source: str) -> str:
        """La descripción que ya tiene la carpeta del mismo reporte (al volver a cargar su Word)."""

        code = Path(source).stem.removesuffix(".reports")
        folder = find_folder(self.root, code)
        parsed = parse_folder(folder.name, code) if folder.exists() else None
        return parsed.description if parsed else ""

    def _name_folder(self, folder: Path, code: str, page: str, description: str | None) -> tuple[Path, str]:
        """Pone a la carpeta recién creada (o recargada) su nombre «P<página> - <código> - <descripción>».

        Si no se puede (un archivo abierto), el proyecto queda creado igual con el nombre que tenía.
        """

        try:
            return name_project_folder(folder, code, page, description), ""
        except ProjectNameError as exc:
            return folder, f"La carpeta quedó como «{folder.name}»: {exc}"

    def replaced_by(self, docx: str) -> list[str]:
        """Archivos de un proyecto existente que reemplazaría cargar este Word."""

        return [_relative_to(self.root, path) for path in files_to_replace(Path(docx), self.root)]

    def new_from_docx(self, docx: str, page: str = "", *, replace: bool = False,
                      description: str | None = None, reports: str | None = None) -> dict[str, Any]:
        page = self._page(page)
        result = import_docx(Path(docx), projects_root=self.root, page=page, replace=replace,
                             reports=Path(reports) if reports else None)
        data = result.diagnostics.to_dict(origins=True)
        items = [dict(item, where=describe_origin(item.get("origin"))) for item in data["diagnostics"]]
        created = bool(result.written) and result.paths is not None
        payload: dict[str, Any] = {"created": created, "items": items, "errors": data["errors"],
                                   "summary": format_import(result, page) if created else ""}
        if created:
            folder, payload["note"] = self._name_folder(result.paths.project_dir.resolve(), result.paths.docx.stem,
                                                        page, description)
            payload["project"] = self.open(folder.relative_to(self.root).as_posix())
        return payload

    def new_from_rdf(self, rdf: str, page: str = "", description: str | None = None) -> dict[str, Any]:
        from ..studio import create_from_rdf

        page = self._page(page)
        source = Path(rdf)
        target = find_folder(self.root, source.stem.removesuffix(".reports"))
        if target.exists():
            raise ServiceError(f"Ya existe el proyecto «{target.name}». Ábralo desde la biblioteca.")
        try:
            created = create_from_rdf(source, self.root, page=page)
        except (ValueError, FileExistsError) as exc:
            raise ServiceError(str(exc)) from exc
        items = [dict(item, where=describe_origin(item.get("origin"))) for item in created.get("diagnostics", [])]
        payload: dict[str, Any] = {"created": bool(created.get("project")), "items": items,
                                   "findings": created.get("findings") or []}
        if created.get("project"):
            report = Path(created["project"]).resolve()
            folder, payload["note"] = self._name_folder(report.parent.parent, report.name[:-len(PROJECT_SUFFIX)],
                                                        page, description)
            payload["project"] = self.open(folder.relative_to(self.root).as_posix())
        return payload

    # ------------------------------------------------------------ nombre de la carpeta
    def project_name(self, description: str | None = None) -> str:
        """El nombre que tendría la carpeta: la página de los Page Items, el código y la descripción."""

        project = self._require()
        return project_folder_name(project.folder, project.code, None, description)

    def sync_project(self) -> dict[str, Any]:
        """Agrega al proyecto lo que pide su Word y aún no tiene (consultas, constantes, Page Items)."""

        from ..workspace import format_update, sync_project

        project = self._require()
        update = sync_project(project.report)
        errors = [item.message for item in update.diagnostics.items if item.severity == "ERROR"]
        if update.docx is None:
            raise ServiceError("No se cambió el proyecto: " + (errors[0] if errors else "corrija primero el Word."))
        changed = bool(update.added_queries or update.added_constants or update.added_parameters or update.code_files)
        return {"changed": changed, "lines": format_update(update) if changed else [],
                "constants": list(update.added_constants), "queries": list(update.added_queries)}

    def rename_project(self, description: str = "", *, close_word: bool = False,
                       save_word: bool = False) -> dict[str, Any]:
        """Renombra la carpeta a «P<página> - <código> - <descripción>» (la página, la de los Page Items).

        Con el Word del proyecto abierto no se puede: con ``close_word`` se cierra antes (guardándolo si
        ``save_word``) y la respuesta dice si hay que volver a abrirlo.
        """

        project = self._require()
        name = self.project_name(description)
        if name == project.name:
            return {"renamed": False, "reopen": False, "details": self.details()}
        reopen = False
        if close_word and project.docx is not None:
            state = self.word_state()
            if state.get("open"):
                self._in_word(lambda: self._word().close(project.docx, save=save_word))
                reopen = True
        try:
            folder = rename_folder(project.folder, name)
        except ProjectNameError as exc:
            raise ServiceError(str(exc)) from exc
        details = self.open(folder.relative_to(self.root).as_posix())
        return {"renamed": True, "reopen": reopen, "details": details}

    # ------------------------------------------------------------ administrar (lo que antes era de la ventana clásica)
    def page_items(self) -> dict[str, Any]:
        from ..workspace import page_items

        project = self._require()
        return {"page": page_part(current_page(project.report)) or current_page(project.report),
                "items": [{"item": item.item, "use": item.use, "note": item.note}
                          for item in page_items(project.report)]}

    def change_items(self, page: str = "", renames: dict[str, str] | None = None, *,
                     close_word: bool = False, save_word: bool = False) -> dict[str, Any]:
        """Cambia la página de los Page Items (y el nombre de la carpeta) o renombra algunos."""

        from ..workspace import change_page, rename_items

        project = self._require()
        page = str(page or "").strip().upper().removeprefix("P")
        if page:
            if not PAGE_NUMBER.fullmatch(page):
                raise ServiceError(f"La página debe ser un número (por ejemplo 40). Recibido: «{page}».")
            change = change_page(project.report, page)
        else:
            renames = {str(old): str(new) for old, new in (renames or {}).items() if str(new).strip()
                       and str(new).strip().upper() != str(old).strip().upper()}
            if not renames:
                raise ServiceError("No hay Page Items con un nombre nuevo.")
            change = rename_items(project.report, renames)
        if change.error:
            raise ServiceError(change.error)
        payload: dict[str, Any] = {"renamed": change.renamed,
                                   "version": change.version.id if change.version else None,
                                   "files": [Path(path).name for path, _ in change.files], "folder": None,
                                   "reopen": False}
        name = self.project_name(None)
        if change.renamed and name != project.name:
            # La carpeta toma la página nueva; con el Word abierto no se puede renombrar.
            try:
                renamed = self.rename_project(project.naming().get("description") or "",
                                              close_word=close_word, save_word=save_word)
                payload.update(folder=renamed["details"]["name"], reopen=renamed["reopen"])
            except ServiceError as exc:
                payload["folder_error"] = str(exc)
        payload["details"] = self.details()
        return payload

    def sources(self) -> dict[str, Any]:
        """Tablas y funciones del SQL y de las fórmulas, con su forma actual, y los objetos locales."""

        from ..sources import common_source, project_functions, project_tables

        project = self._require()
        tables = project_tables(project.report)
        schema, link = common_source(project.report, tables)

        def entries(found: list[Any], attribute: str) -> list[dict[str, Any]]:
            return [{"name": getattr(entry, attribute).upper(), "forms": entry.forms, "places": entry.places}
                    for entry in found]

        return {"tables": entries(tables, "table"),
                "functions": entries(project_functions(project.report), "function"),
                "local": _local_objects(project.report), "schema": schema, "link": link}

    def set_sources(self, kind: str, names: list[str] | None = None, schema: str = "", link: str = "",
                    action: str = "set", prefix: str = "auto") -> dict[str, Any]:
        """Esquema y DB link de tablas («tables») o funciones («functions»); action: set, remove o restore."""

        from ..sources import restore_function_sources, set_function_source, set_table_source

        project = self._require()
        chosen = [str(name).upper() for name in names or []] or None
        if action == "remove":
            schema = link = ""
        if kind == "tables":
            if action == "restore":
                raise ServiceError("Solo las funciones se restauran desde el RDF.")
            change = set_table_source(project.report, chosen, schema, link)
        elif kind == "functions":
            change = (restore_function_sources(project.report, chosen) if action == "restore" else
                      set_function_source(project.report, chosen, schema, link, prefix_role=prefix))
        else:
            raise ServiceError(f"Tipo desconocido: {kind}")
        if change.error:
            raise ServiceError(change.error)
        return {"files": [{"name": Path(path).name, "changes": count} for path, count in change.files],
                "version": change.version.id if change.version else None}

    def set_local_objects(self, add: list[str] | None = None, remove: list[str] | None = None) -> dict[str, Any]:
        """Agrega o quita objetos de local_objects (tablas o funciones locales a propósito: sin DB link)."""

        project = self._require()
        try:
            raw = json.loads(project.report.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            from ..messages import explain_error

            raise ServiceError(f"No se pudo leer el proyecto. {explain_error(exc, project.report)}") from exc
        current = [str(name).upper() for name in raw.get("local_objects") or []]
        add = [str(name).strip().upper() for name in add or [] if str(name).strip()]
        drop = {str(name).strip().upper() for name in remove or []}
        wrong = [name for name in add if not re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,127}", name)]
        if wrong:
            raise ServiceError(f"«{wrong[0]}» no es un nombre de tabla o función válido.")
        updated = [name for name in dict.fromkeys(current + add) if name not in drop]
        if updated == current:
            return {"local": current, "version": None}
        version = save_version(project.folder, "antes de cambiar local_objects")
        if updated:
            raw["local_objects"] = updated
        else:
            raw.pop("local_objects", None)
        project.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8",
                                  newline="\n")
        return {"local": updated, "version": version.id if version else None}

    def review_trigger(self, name: str, code: str, reason: str = "") -> dict[str, Any]:
        """Marca revisado un disparador del RDF (LAYOUT-REPORTS-020), o lo desmarca si no hay motivo.

        Guarda la huella del código del disparador: si el RDF cambia, el aviso vuelve.
        """

        name = str(name or "").strip().upper()
        code = str(code or "").strip()
        reason = " ".join(str(reason or "").split())
        if not name or not re.fullmatch(r"[0-9a-f]{12}", code):
            raise ServiceError("Falta el disparador o su huella: vuelva a validar y abra de nuevo el detalle.")
        project = self._require()
        try:
            raw = json.loads(project.report.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            from ..messages import explain_error

            raise ServiceError(f"No se pudo leer el proyecto. {explain_error(exc, project.report)}") from exc
        if not str(raw.get("schema", "")).startswith("corporate-layout-project"):
            raise ServiceError("El proyecto es del antiguo modo simple, ya retirado: vuelva a cargar su Word.")
        current = raw.get("reviewed_triggers")
        reviewed = dict(current) if isinstance(current, dict) else {}
        if reason:
            entry = {"code": code, "reason": reason}
            if reviewed.get(name) == entry:
                return {"reviewed": True, "version": None}
            note = f"antes de marcar revisado el disparador {name}"
            reviewed[name] = entry
        else:
            if name not in reviewed:
                return {"reviewed": False, "version": None}
            note = f"antes de quitar la revisión del disparador {name}"
            reviewed.pop(name)
        version = save_version(project.folder, note)
        if reviewed:
            raw["reviewed_triggers"] = reviewed
        else:
            raw.pop("reviewed_triggers", None)
        project.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8",
                                  newline="\n")
        return {"reviewed": bool(reason), "version": version.id if version else None}

    def set_disposition(self, value: str) -> dict[str, Any]:
        """Qué hace el botón en APEX: ver el PDF en una pestaña (viewer), descargarlo o abrirlo en el navegador."""

        from ..layout_compiler import DISPOSITIONS

        if value not in DISPOSITIONS:
            raise ServiceError(f"«{value}» no es una forma de entregar el PDF.")
        project = self._require()
        try:
            raw = json.loads(project.report.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            from ..messages import explain_error

            raise ServiceError(f"No se pudo leer el proyecto. {explain_error(exc, project.report)}") from exc
        if not str(raw.get("schema", "")).startswith("corporate-layout-project"):
            raise ServiceError("El proyecto es del antiguo modo simple, ya retirado: vuelva a cargar su Word.")
        if (raw.get("disposition") or "attachment") == value:
            return {"disposition": value, "version": None}
        version = save_version(project.folder, "antes de cambiar cómo se entrega el PDF")
        raw["disposition"] = value
        project.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8",
                                  newline="\n")
        return {"disposition": value, "version": version.id if version else None}

    def apex_guide(self) -> str:
        """Las instrucciones detalladas para llevar el reporte a APEX (las de la ventana clásica)."""

        from ..apex_guide import build_apex_guide

        project = self._require()
        result = validate_project(project.report, strict=True, check_sql=False)
        if not result.valid:
            raise ServiceError("El proyecto tiene errores: corríjalos para ver las instrucciones de APEX.")
        return build_apex_guide(result)

    def apex_steps(self) -> dict[str, Any]:
        """Los pasos para llevar el reporte a APEX, con lo que se copia en cada uno (ventana «Paso a paso»)."""

        from ..apex_guide import build_apex_steps

        project = self._require()
        result = validate_project(project.report, strict=True, check_sql=False)
        if not result.valid:
            raise ServiceError("El proyecto tiene errores: corríjalos para ver los pasos de APEX.")
        steps = build_apex_steps(result)
        steps["project"] = project.id
        return steps

    def open_sql_folder(self, which: str, opener: Callable[[str], Any] | None = None) -> None:
        """Abre la carpeta del motor (sql/modo_layout) o la del proyecto."""

        from ..apex_guide import SQL_ROOT

        project = self._require()
        if which == "project":
            folder = project.folder
        elif which == "engine":
            folder = SQL_ROOT / "modo_layout"
        else:
            raise ServiceError(f"Carpeta desconocida: {which}.")
        if not folder.is_dir():
            raise ServiceError(f"No existe la carpeta {folder}.")
        (opener or os.startfile)(str(folder))

    @staticmethod
    def ai_prompt(kind: str) -> str:
        """El texto de un prompt de IA: «rdf» (Word a partir de capturas de Oracle Reports) o «nuevo»."""

        files = {"rdf": "PROMPT_IA_PLANTILLA.txt", "nuevo": "PROMPT_IA_NUEVO_REPORTE.txt"}
        if kind not in files:
            raise ServiceError(f"Prompt desconocido: {kind}.")
        path = DOCS_DIR / files[kind]
        try:
            return path.read_bytes().decode("utf-8").replace("\r\n", "\n")
        except OSError as exc:
            raise ServiceError(f"No se encontró el prompt ({path}).") from exc

    def fixes(self) -> list[dict[str, str]]:
        """Las correcciones inequívocas de los marcadores del Word (las «verdes» de la copia de revisión)."""

        project = self._require()
        result = validate_project(project.report, strict=True, check_sql=False)
        return [{"written": str(issue.get("written") or ""), "fix": str(issue["fix"])}
                for issue in result.diagnostics.marker_issues if issue.get("fix")]

    def apply_fixes(self, *, close_word: bool = False, save_word: bool = False) -> dict[str, Any]:
        """Aplica al Word del proyecto todas las correcciones inequívocas (antes guarda una versión)."""

        from ..review import make_revision
        from ..workspace import update_docx

        project = self._require()
        result = validate_project(project.report, strict=True, check_sql=False)
        issues = [issue for issue in result.diagnostics.marker_issues if issue.get("docx")]
        if not any(issue.get("fix") for issue in issues):
            return {"fixed": [], "reopen": False}
        reopen = False
        if close_word and project.docx is not None and self.word_state().get("open"):
            self._in_word(lambda: self._word().close(project.docx, save=save_word))
            reopen = True
            result = validate_project(project.report, strict=True, check_sql=False)   # el Word recién guardado
            issues = [issue for issue in result.diagnostics.marker_issues if issue.get("docx")]
        made = make_revision(Path(issues[0]["docx"]), issues)
        if not made.fixed:
            return {"fixed": [], "reopen": reopen}
        try:
            update = update_docx(project.report, made.path)
        finally:
            if made.path != project.docx:
                Path(made.path).unlink(missing_ok=True)
        if update.docx is None:
            errors = [item.message for item in update.diagnostics.items if item.severity == "ERROR"]
            raise ServiceError("No se aplicaron las correcciones: " + (errors[0] if errors else "el Word tiene errores."))
        return {"fixed": [{"written": issue.get("written"), "fix": issue.get("fix"),
                           "change": describe_fix(issue.get("written"), issue.get("fix"))} for issue in made.fixed],
                "version": update.version.id if update.version else None, "reopen": reopen}

    # ------------------------------------------------------------ Word: ir al error, marcadores y bloques
    def _word(self) -> Any:
        if self.word is None:
            from .word_link import WordLink

            self.word = WordLink()
        return self.word

    def _docx(self) -> Path:
        project = self._require()
        if project.docx is None or not project.docx.exists():
            raise ServiceError("El proyecto no tiene su Word en la carpeta.")
        return project.docx

    def _in_word(self, action: Callable[[], dict[str, Any]]) -> dict[str, Any]:
        from .word_link import WordError

        try:
            return action()
        except WordError as exc:
            raise ServiceError(str(exc)) from exc

    def word_state(self, timeout: float = 4) -> dict[str, Any]:
        """Si el Word del proyecto está abierto y si tiene cambios sin guardar (sin abrir Word).

        Si no se puede saber (sin pywin32, Word sin responder), ``open`` y ``unsaved`` son None.
        """

        from .word_link import WordError

        project = self._require()
        if project.docx is None or not project.docx.exists():
            return {"open": False, "unsaved": False, "name": None}
        try:
            state = self._word().state(project.docx, timeout=timeout)
        except WordError:
            state = {"open": None, "unsaved": None}
        except Exception:                           # COM caído: no impide cerrar ni compilar
            state = {"open": None, "unsaved": None}
        return dict(state, name=project.docx.name)

    def _target_docx(self, docx: str) -> Path:
        """El Word que reemplazaría una carga de ``docx`` (el del proyecto con ese código)."""

        return WorkspacePaths.for_name(self.root, Path(docx).stem).docx

    def target_word_state(self, docx: str, timeout: float = 4) -> dict[str, Any]:
        """Antes de volver a cargar un Word: si el del proyecto que se reemplaza está abierto en Word."""

        target = self._target_docx(docx)
        if not target.exists():
            return {"open": False, "unsaved": False, "name": target.name}
        try:
            state = self._word().state(target, timeout=timeout)
        except Exception:                           # sin Word o sin respuesta: la carga avisará si falla
            state = {"open": None, "unsaved": None}
        return dict(state, name=target.name)

    def close_target_word(self, docx: str, save: bool = False) -> dict[str, Any]:
        target = self._target_docx(docx)
        return self._in_word(lambda: self._word().close(target, save=save))

    def word_save(self) -> dict[str, Any]:
        return self._in_word(lambda: self._word().save(self._docx()))

    def highlight_saved_word(self, project: ProjectRef) -> Signature:
        path = project.docx
        if path is None or (saved := signature(path)) is None:
            return None
        word = self._word()
        state = word.state(path)
        if not state["open"] or state["unsaved"]:
            return None
        diagnostics = Diagnostics(strict=True)
        load_layout_project(project.report, diagnostics)
        if diagnostics.group_levels is None:
            return None
        return word.highlight_groups(path, diagnostics.group_levels, saved)

    def word_close(self, save: bool = False) -> dict[str, Any]:
        return self._in_word(lambda: self._word().close(self._docx(), save=save))

    def word_go(self, origin: dict[str, Any]) -> dict[str, Any]:
        """Lleva el cursor de Word al lugar de un problema (párrafo, celda o texto)."""

        from .word_link import search_target

        docx = self._docx()
        if not isinstance(origin, dict) or origin.get("part") not in {"body", "header", "footer"}:
            raise ServiceError("Ese problema no tiene un lugar en el Word.")
        text, skip = search_target(docx, origin)
        return self._in_word(lambda: self._word().go_to(docx, origin, text, skip))

    def word_dock(self, panel_hwnd: int, wait: float = 0) -> dict[str, Any]:
        """Word a la izquierda de la ventana del compilador (si el Word del proyecto está abierto)."""

        docx = self._docx()
        return self._in_word(lambda: self._word().dock(docx, panel_hwnd, wait))

    def marker_palette(self) -> dict[str, Any]:
        """Los marcadores y las columnas de cada consulta."""

        project = self._require()
        if self._definition is None:
            self.validate(project)
        # AUTO solo sirve con el modelo de Reports.
        model = _has_reports_model(project.report)
        catalog = [spec for spec in marker_catalog()
                   if not spec.get("hidden") and (spec["kind"] != "AUTO" or model)
                   and spec["kind"] not in _FOLDED]
        examples = set(example_kinds())
        for spec in catalog:
            spec["insert_pair"] = _pairable(spec)
            spec["has_example"] = spec["kind"] in examples
            if spec["kind"] in _POPUPS:
                spec["popup"] = _POPUPS[spec["kind"]]
        # Lo que abre va antes de lo que cierra (GROUP … GROUP_END_BREAK, KEEP … KEEP_END).
        catalog.sort(key=lambda spec: _PALETTE_RANK.get(spec["kind"], len(_PALETTE_RANK)))
        return {"project": project.id, "catalog": catalog, "queries": self._query_columns()}

    @staticmethod
    def marker_example(kind: str) -> dict[str, Any]:
        """Ejemplo de un marcador: el fragmento de Word y el recorte del PDF, con su descripción."""

        try:
            return marker_example(kind)
        except KeyError:
            raise ServiceError(f"El marcador {kind} todavía no tiene ejemplo.") from None

    def group_end_options(self) -> dict[str, Any]:
        """Grupos y cierres que ya están en las tablas del Word guardado, con los cierres que les corresponden."""

        from docx import Document
        from docx.oxml.ns import qn

        from ..markers import straight_quotes

        tables = []
        body = Document(str(self._docx())).element.body
        for number, table in enumerate(body.iter(qn("w:tbl")), start=1):
            opens: list[dict[str, str]] = []
            ends: list[dict[str, str]] = []
            first = ""
            for row in table.iter(qn("w:tr")):
                text = straight_quotes(" ".join(
                    "".join(t.text or "" for t in paragraph.iter(qn("w:t")))
                    for paragraph in row.iter(qn("w:p"))))
                if not first and text.strip():
                    first = _BRACES.sub("", text).strip()
                for match in _GROUP_MARKS.finditer(text):
                    kind, name = match.group(1).upper(), match.group(2).strip().upper()
                    entry = {"kind": kind, "name": name, "text": f"{{{{{kind}:{name}}}}}"}
                    (ends if kind in {"GROUP_END_BREAK", "GROUP_END_NO_BREAK"} else opens).append(entry)
            if not opens and not ends:
                continue
            keys = list(dict.fromkeys(entry["name"] for entry in opens))
            closed = {entry["name"] for entry in ends}      # cada grupo lleva un solo cierre
            suggested = [f"{{{{{kind}:{key}}}}}"
                         for key in reversed(keys) if key not in closed
                         for kind in ("GROUP_END_NO_BREAK", "GROUP_END_BREAK")]
            tables.append({"table": number, "title": " ".join(first.split())[:60], "groups": opens, "ends": ends,
                           "suggested": suggested})
        return {"tables": tables}

    def group_end_text(self, name: str, mode: str = "no_break") -> str:
        """Arma el cierre de grupo con la opción de salto elegida."""

        name = str(name or "").strip().upper()
        if not re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,29}(?:\.[A-Z][A-Z0-9_$#]{0,29})?", name):
            raise ServiceError("Elija el grupo que se cierra: CONSULTA.COLUMNA o el nombre del campo de Reports.")
        kinds = {"no_break": "GROUP_END_NO_BREAK", "break": "GROUP_END_BREAK"}
        if mode not in kinds:
            raise ServiceError(f"Tipo de cierre desconocido: {mode}")
        return f"{{{{{kinds[mode]}:{name}}}}}"

    def generated_at_text(self, mask: str = "") -> str:
        mask = str(mask or "").strip()
        try:
            return format_marker("GENERATED_AT", None, mask or None)
        except ValueError as exc:
            raise ServiceError(str(exc)) from exc

    def word_insert_text(self, text: str, force: bool = False) -> dict[str, Any]:
        """Inserta un marcador ya armado (ventanas «Ver más»); avisa si el cursor está donde no vale."""

        text = str(text or "").strip()
        match = re.fullmatch(r"\{\{(.+)\}\}", text, re.DOTALL)
        inner = match.group(1).upper() if match else ""
        from ..markers import MARKER_PATTERN, UNQUALIFIED_PATTERN

        if not (MARKER_PATTERN.match(inner) or UNQUALIFIED_PATTERN.match(inner)):
            raise ServiceError(f"No es un marcador válido: {text}")
        kind = re.split(r"[:|]", inner, maxsplit=1)[0]
        return self._insert_checked(text, kind, force)

    def _insert_checked(self, text: str, kind: str, force: bool) -> dict[str, Any]:
        from ..markers import zones_for

        docx = self._docx()
        zones = zones_for(kind)
        if not force and zones is not None:
            zone = self._in_word(lambda: self._word().cursor_zone(docx))["zone"]
            if not _zone_fits(zone, zones):
                spec = spec_for(kind)
                return {"inserted": None, "zone": zone, "warning": (
                    f"El cursor está en {_CURSOR_TEXT[zone]}, y {{{{{kind}}}}} va en otro lugar. "
                    + ((zone_text(spec) if spec else None) or ""))}
        return self._in_word(lambda: self._word().insert_text(docx, text))

    def _query_columns(self) -> dict[str, list[str]]:
        """Las columnas de cada consulta, leídas de los .sql tal como están en disco
        (aunque el proyecto tenga errores mientras se editan)."""

        from ..sql_review import analyze_select
        from ..studio import _sql_columns

        def columns_of(sql: str) -> list[str]:
            info = analyze_select(sql) if sql else None
            columns = [column for column in (info.names if info else []) if column] or _sql_columns(sql)
            return list(dict.fromkeys(str(column).upper() for column in columns))

        project = self.current
        if project is None:
            return {}
        from ..project import read_sql

        queries: dict[str, list[str]] = {}
        for name, path in self._query_files(project).items():
            try:
                sql, _binds = read_sql(path, Diagnostics(strict=False))
            except Exception:                          # un SQL a medio escribir no debe romper la paleta
                sql = ""
            queries[name] = columns_of(sql)
        return queries

    @staticmethod
    def _query_files(project: ProjectRef) -> dict[str, Path]:
        """Consulta -> archivo, según "queries" del .report.json (solo los que existen)."""

        try:
            raw = json.loads(project.report.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError):
            return {}
        found: dict[str, Path] = {}
        mapping = raw.get("queries") if isinstance(raw.get("queries"), dict) else {}
        for name, file in mapping.items():
            path = (project.report.parent / str(file)).resolve()
            if path.is_file():
                found[str(name).strip().upper()] = path
        return found

    def register_new_queries(self) -> list[dict[str, str]]:
        """Solo las consultas nuevas de :meth:`sync_sql` (compatibilidad)."""

        return self.sync_sql()["queries"]

    def sync_sql(self) -> dict[str, list[dict[str, str]]]:
        """Lo que piden los .sql de generado/ y el proyecto aún no tiene (modo layout).

        - Cada generado/q_<nombre>.sql que no está en "queries" se agrega como consulta <NOMBRE>.
        - En un reporte sin .rdf (hecho desde cero), cada :BIND de las consultas que no es un parámetro
          se declara como filtro VARCHAR2 con su Page Item; si era una constante (el {{FIELD:P_X}} del
          Word que imprime el filtro), deja de serlo. Con el .rdf no: un :BIND desconocido suele ser una
          columna de otro grupo de Reports y el compilador lo explica (LAYOUT-PROJECT-022).

        Así, un SQL que se crea o se edita junto a los demás se reconoce solo: aparece en la paleta de
        Insertar, en Tablas y funciones, en Page Items y en la compilación. Antes de escribir, una versión."""

        nothing: dict[str, list[dict[str, str]]] = {"queries": [], "parameters": []}
        project = self.current
        if project is None or not is_layout_project(project.report):
            return nothing
        try:
            raw = json.loads(project.report.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError):
            return nothing
        mapping = raw.get("queries")
        if mapping is None:
            mapping = {}
        if not isinstance(mapping, dict):
            return nothing
        folder = project.report.parent
        known_files = {(folder / str(file)).resolve() for file in mapping.values()}
        known_names = {str(name).strip().upper() for name in mapping}
        added: list[dict[str, str]] = []
        for path in sorted(folder.glob("*.sql"), key=lambda item: item.name.casefold()):
            if path.resolve() in known_files or is_generated(path) or not path.name.casefold().startswith("q_"):
                continue
            name = path.stem[2:].upper()
            if not re.fullmatch(r"[A-Z][A-Z0-9_]{0,29}", name) or name in known_names:
                continue
            added.append({"name": name, "file": path.name})
            known_names.add(name)
        filters = [] if raw.get("reports_model") else self._new_filters(raw, mapping, folder, project)
        if not added and not filters:
            return nothing
        what = [item["file"] for item in added] + [f":{item['name']}" for item in filters]
        save_version(project.folder, "antes de agregar " + ", ".join(what))
        for item in added:
            mapping[item["name"]] = item["file"]
        raw["queries"] = mapping
        if filters:
            parameters = raw.get("parameters") if isinstance(raw.get("parameters"), list) else []
            constants = raw.get("constants") if isinstance(raw.get("constants"), dict) else {}
            for item in filters:
                parameters.append({"name": item["name"], "item": item["item"], "type": "VARCHAR2", "required": False})
                constants.pop(item["name"], None)
            raw["parameters"] = parameters
            raw["constants"] = constants
        project.report.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8",
                                  newline="\n")
        return {"queries": added, "parameters": filters}

    @staticmethod
    def _new_filters(raw: dict[str, Any], mapping: dict[str, Any], folder: Path,
                     project: ProjectRef) -> list[dict[str, str]]:
        """Los :BIND de las consultas que aún no son parámetros, con el Page Item que tendrían."""

        from ..project import read_sql

        parameters = raw.get("parameters") if isinstance(raw.get("parameters"), list) else []
        declared = {str(entry.get("name", "")).upper() for entry in parameters if isinstance(entry, dict)}
        items = [str(entry.get("item", "")) for entry in parameters if isinstance(entry, dict)]
        page = next((match.group(1) for match in (re.match(r"^P(\d+|XX)_", item, re.I) for item in items) if match),
                    None)
        if page is None:
            match = re.match(r"^P(\d+)\s", project.folder.name)
            page = match.group(1) if match else PAGE_PLACEHOLDER
        found: list[dict[str, str]] = []
        for file in mapping.values():
            path = (folder / str(file)).resolve()
            if not path.is_file():
                continue
            try:
                _sql, binds = read_sql(path, Diagnostics(strict=False))
            except Exception:                       # un SQL a medio escribir no debe romper la vigilancia
                continue
            for bind in binds:
                name = str(bind).upper()
                if name in declared or name in {"APP_USER", "APP_ID", "APP_SESSION"}:
                    continue
                declared.add(name)
                item = name[2:] if name.startswith("P_") and len(name) > 2 else name
                found.append({"name": name, "item": f"P{page.upper()}_{item}"[:128], "file": path.name})
        return found

    def marker_text(self, kind: str, query: str = "", column: str = "", mask: str = "") -> str:
        spec = spec_for(str(kind or "").upper())
        if spec is None:
            raise ServiceError(f"Marcador desconocido: {kind}")
        query, column, mask = (str(value or "").strip() for value in (query, column, mask))
        argument = spec.argument
        if argument in {"qualified", "name"} and not (query and column) and not (argument == "name" and column):
            raise ServiceError("Elija la consulta y la columna arriba de la lista.")
        if argument == "query" and not query:
            raise ServiceError("Elija la consulta arriba de la lista.")
        name = {"none": None, "query": query, "qualified": f"{query}.{column}",
                "name": f"{query}.{column}" if query else column}.get(argument, "")
        if name == "" or spec.grammar == "directive":
            return spec.example                          # se completa a mano (anchos, condiciones, tablas)
        try:
            text = None if spec.mask == "no" else (mask or ("Rótulo:" if spec.mask == "required" else None))
            return format_marker(spec.kind, name, text)
        except ValueError as exc:
            raise ServiceError(str(exc)) from exc

    def word_insert_marker(self, kind: str, query: str = "", column: str = "", mask: str = "",
                           force: bool = False) -> dict[str, Any]:
        """Inserta el marcador en el cursor de Word; si el cursor está donde el marcador no vale, primero avisa."""

        text = self.marker_text(kind, query, column, mask)
        return self._insert_checked(text, spec_for(str(kind).upper()).kind, force)

    def word_insert_pair(self, kind: str) -> dict[str, Any]:
        """Apertura y cierre de una región de párrafos ({{KEEP}} … {{KEEP_END}}), con el cursor en el medio."""

        spec = spec_for(str(kind or "").upper())
        if spec is None or not _pairable(spec.to_dict()):
            raise ServiceError(f"{kind} no tiene un par que se inserte en párrafos.")
        closing = spec_for(spec.pair)
        docx = self._docx()
        return self._in_word(lambda: self._word().insert_pair(docx, spec.example, closing.example))

    def block_document(self, query: str, group: str = "", totals: bool = False) -> Path:
        """Arma con studio el Word de una tabla de datos (títulos, grupo, detalle y totales) en un temporal."""

        import tempfile

        from ..preview import _INTEGER, _NUMERIC
        from ..studio import _word

        query = str(query or "").upper()
        if self._definition is None:
            self.validate()
        columns = self._query_columns().get(query)
        if not columns:
            raise ServiceError(f"No se conocen las columnas de {query}: valide el proyecto con el SQL correcto.")
        group = str(group or "").upper()
        if group and group not in columns:
            raise ServiceError(f"{group} no es una columna de {query}.")
        detail = [column for column in columns if column != group] or columns
        # Importes (no números de cuota, códigos ni años); los totales suelen ser las últimas columnas.
        numbers = [column for column in detail if _NUMERIC.search(column) and not _INTEGER.search(column)][-3:]             if totals else []
        page = _page_of(self._definition) or {}
        document = _word(self._require().name, {query: detail}, {query: [group]} if group else None,
                         {query: numbers} if numbers else None, landscape=bool(page.get("landscape")))
        handle, name = tempfile.mkstemp(prefix="bloque_", suffix=".docx")
        os.close(handle)
        document.save(name)
        return Path(name)

    def word_insert_block(self, query: str, group: str = "", totals: bool = False) -> dict[str, Any]:
        docx = self._docx()
        block = self.block_document(query, group, totals)
        try:
            return self._in_word(lambda: self._word().insert_file(docx, block))
        finally:
            block.unlink(missing_ok=True)

    # ------------------------------------------------------------ abrir en Windows
    def open_word(self, opener: Callable[[str], Any] | None = None) -> None:
        project = self._require()
        if project.docx is None or not project.docx.exists():
            raise ServiceError("El proyecto no tiene su Word en la carpeta.")
        (opener or os.startfile)(str(project.docx))

    def open_folder(self, opener: Callable[[str], Any] | None = None) -> None:
        (opener or os.startfile)(str(self._require().folder))


# Los prompts de IA y demás documentos de la instalación (junto a src/).
DOCS_DIR = Path(__file__).resolve().parents[3] / "docs"

# Zonas del catálogo según dónde puede estar el cursor de Word.
_CURSOR_ZONES = {"page": {"page"}, "body": {"body"},
                 "table": {"cell", "data-header", "data-body", "data-group", "data-footer", "group-bottom"}}
_CURSOR_TEXT = {"page": "el encabezado o el pie de Word", "body": "un párrafo del cuerpo", "table": "una tabla"}

# Paleta: variantes que se arman en la ventana de su marcador y marcadores que abren una ventana.
_FOLDED = frozenset({"GROUP_END_NO_BREAK"})
_POPUPS = {"GROUP_END_BREAK": "group_end", "GENERATED_AT": "generated_at"}
# Orden dentro de cada categoría: lo que abre antes de lo que cierra, como se escribe en el Word.
_PALETTE_RANK = {kind: rank for rank, kind in enumerate((
    "TABLE_HEADER_REPEAT", "TABLE_HEADER",
    "GROUP", "GROUP_REPEAT", "GROUP_END_BREAK", "GROUP_BOTTOM",
    "KEEP", "KEEP_END", "REPORT_BOTTOM", "WRAP",
    "COLUMNS", "TABLE", "AFTER", "COLUMNS_END",
))}
# Aperturas y cierres de grupo escritos en el Word.
_GROUP_MARKS = re.compile(
    r"\{\{\s*(GROUP(?:_REPEAT)?|GROUP_END_(?:NO_)?BREAK)\s*:\s*([^{}|]+?)\s*\}\}",
    re.IGNORECASE)
_BRACES = re.compile(r"\{\{.*?\}\}", re.DOTALL)


def _zone_fits(zone: str, zones: frozenset[str]) -> bool:
    return bool(_CURSOR_ZONES.get(zone, set()) & set(zones))


def _pairable(spec: dict[str, Any]) -> bool:
    """Pares que se insertan como párrafos (KEEP, COLUMNS); los grupos van en filas distintas de una tabla."""

    return bool(spec.get("pair")) and not spec.get("row_directive")


def _local_objects(report: Path) -> list[str]:
    try:
        raw = json.loads(Path(report).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return []
    return [str(name).upper() for name in raw.get("local_objects") or []] if isinstance(raw, dict) else []


def _has_reports_model(report: Path) -> bool:
    try:
        return bool(json.loads(Path(report).read_text(encoding="utf-8")).get("reports_model"))
    except (OSError, ValueError, AttributeError):
        return False


def _relative_to(base: Path, path: Path) -> str:
    try:
        return Path(path).resolve().relative_to(Path(base).resolve()).as_posix()
    except ValueError:
        return str(path)


__all__ = ["ProjectRef", "ServiceError", "Workbench", "diagnostics_payload", "editable_sql", "find_projects"]


_PAPERS = (("A4", 210, 297), ("A3", 297, 420), ("A5", 148, 210), ("Carta", 215.9, 279.4),
           ("Oficio", 215.9, 330.2), ("Legal", 215.9, 355.6))


def _page_of(definition: dict[str, Any] | None) -> dict[str, Any] | None:
    """Tamaño de hoja del layout (mm), con su nombre si es uno conocido: para el dibujo del encabezado."""

    page = ((definition or {}).get("layout") or {}).get("page")
    if not page:
        return None
    width, height = float(page.get("w", 0)), float(page.get("h", 0))
    if width <= 0 or height <= 0:
        return None
    short, long = sorted((width, height))
    name = next((paper for paper, a, b in _PAPERS if abs(short - a) <= 2 and abs(long - b) <= 2), None)
    margins = {key: float(page.get(key, 0) or 0) for key in ("mt", "mb", "ml", "mr")}
    return {"w": width, "h": height, "name": name, "landscape": width > height, **margins}
