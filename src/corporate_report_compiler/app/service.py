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
import os
from pathlib import Path
import re
import time
from typing import Any, Callable

from ..apex_guide import PAGE_PLACEHOLDER, process_code
from ..compiler import CompilationResult, compile_project, validate_project
from ..diagnostics import Diagnostics
from ..layout_compiler import is_layout_project
from ..project import locate_project_inputs
from ..preview import MODES as PREVIEW_MODES, render as render_preview
from ..project_names import ProjectNameError, find_folder, page_part, parse_folder, rename_folder
from ..markers import catalog as marker_catalog, format_marker, spec_for
from ..source_map import describe_origin
from ..sql_review import QueryExpectation, available as review_available, expectations, review_text
from ..versions import (
    BASE_ID, VersionError, compare_version, list_versions, record_compilation, restore_from_base,
    restore_version, save_version, text_diff, user_sql_files,
)
from ..workspace import (
    current_page, default_projects_root, ensure_migration_base, existing_page, files_to_replace, format_import,
    import_docx, name_project_folder, project_folder_name, workspace_outputs,
)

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
        """Código, página y descripción según el nombre de la carpeta («P39 - PSR308Y - …»)."""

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

    _raw, template, _query = locate_project_inputs(report, Diagnostics())
    return template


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
        if issue is not None:                       # corrección inequívoca del marcador (como la copia de revisión)
            entry.update(written=issue["written"], fix=issue["fix"])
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

    def __init__(self, root: Path | None = None) -> None:
        self.root = Path(root or default_projects_root()).resolve()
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
            projects.append({
                "id": project.id, "name": project.name, "group": str(Path(project.id).parent.as_posix()),
                **project.naming(),
                "mode": "layout" if is_layout_project(project.report) else "simple",
                "state": state, "state_text": text, "modified": _stamp(modified),
                "modified_ts": modified or 0, "has_word": project.docx is not None and project.docx.exists(),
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
            "mode": "layout" if is_layout_project(project.report) else "simple",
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
        result = validate_project(project.report, strict=True)
        self._remember(project, result)
        payload = diagnostics_payload(result, project)
        payload["elapsed"] = round(time.perf_counter() - started, 2)
        payload["at"] = datetime.now().strftime("%H:%M:%S")
        payload["process"] = bool(process_code(result))
        payload["project"] = project.id
        payload["page"] = _page_of(result.definition)
        return payload

    def compile(self) -> dict[str, Any]:
        project = self._require()
        output, process_directory = workspace_outputs(project.report)
        started = time.perf_counter()
        result = compile_project(project.report, output, strict=True, process_directory=process_directory)
        self._remember(project, result)
        version, warning = record_compilation(result)
        payload = diagnostics_payload(result, project)
        payload.update(
            elapsed=round(time.perf_counter() - started, 2), at=datetime.now().strftime("%H:%M:%S"),
            compiled=result.valid and bool(result.artifacts),
            artifacts=[_relative_to(project.folder, path) for path in result.artifacts],
            version=_version_dict(version) if version is not None else None, version_warning=warning,
            process=bool(process_code(result)), project=project.id, page=_page_of(result.definition),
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
        return {"project": project.id, "available": review_available(), "files": files,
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
        code = process_code(validate_project(project.report, strict=True))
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
                      description: str | None = None) -> dict[str, Any]:
        page = self._page(page)
        result = import_docx(Path(docx), projects_root=self.root, page=page, replace=replace)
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

    def word_save(self) -> dict[str, Any]:
        return self._in_word(lambda: self._word().save(self._docx()))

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

    def marker_palette(self) -> dict[str, Any]:
        """Los marcadores del modo del proyecto y las columnas de cada consulta (de la última validación)."""

        project = self._require()
        mode = "layout" if is_layout_project(project.report) else "simple"
        if self._definition is None:
            self.validate(project)
        return {"project": project.id, "mode": mode, "catalog": marker_catalog(mode),
                "queries": self._query_columns(), "stale": self._definition is None}

    def _query_columns(self) -> dict[str, list[str]]:
        from ..sql_review import analyze_select
        from ..studio import _sql_columns

        definition = self._definition or {}
        queries: dict[str, list[str]] = {}
        for name, query in (definition.get("queries") or {}).items():
            sql = str((query or {}).get("sql") or "")
            info = analyze_select(sql) if sql else None
            columns = [column for column in (info.names if info else []) if column] or _sql_columns(sql)
            queries[str(name).upper()] = list(dict.fromkeys(str(column).upper() for column in columns))
        return queries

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
        if spec.grammar != "marker":                     # variantes: GROUP_END_N1, GROUP_END_NO_BREAK
            return spec.example.replace("CONSULTA.COLUMNA", name) if name else spec.example
        try:
            text = None if spec.mask == "no" else (mask or ("Rótulo:" if spec.mask == "required" else None))
            return format_marker(spec.kind, name, text)
        except ValueError as exc:
            raise ServiceError(str(exc)) from exc

    def word_insert_marker(self, kind: str, query: str = "", column: str = "", mask: str = "") -> dict[str, Any]:
        text = self.marker_text(kind, query, column, mask)
        docx = self._docx()
        return self._in_word(lambda: self._word().insert_text(docx, text))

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
