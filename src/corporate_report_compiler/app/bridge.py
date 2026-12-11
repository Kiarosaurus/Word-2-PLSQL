"""La ventana de trabajo (pywebview + WebView2): API para la página y arranque.

Cada método público de ``Api`` lo llama la página (``window.pywebview.api``) y devuelve
JSON; los errores para el usuario llegan como ``{"error": "..."}``. Los avisos que no
pide la página (validando, validado, archivos cambiados) se envían con ``app.receive``.
"""

from __future__ import annotations

import ctypes
from datetime import datetime
import json
import logging
import os
from pathlib import Path
import sys
import subprocess
import tempfile
import threading
import traceback
from typing import Any, Callable

from .service import ServiceError, Workbench, cleanup_preview_temp
from .watcher import Coalescer, FileWatcher

WEB_DIR = Path(__file__).resolve().parent / "web"
TITLE = "Compilador de reportes APEX"
LOG_PATH = Path(tempfile.gettempdir()) / "compilador-reportes-ventana.log"
PANEL_WIDTH = 600
# Niveles de zoom de Ctrl+ y Ctrl−, como los de Edge.
ZOOM_LEVELS = (0.5, 0.67, 0.75, 0.8, 0.9, 1.0, 1.1, 1.25, 1.5, 1.75, 2.0)


def next_zoom(current: float, step: int | None, factor: float | None = None) -> float:
    """El zoom que sigue: ``factor`` fijo, ``step`` 0 vuelve al 100 %, ±1 pasa al nivel siguiente o anterior."""

    if factor is not None:
        return min(max(float(factor), ZOOM_LEVELS[0]), ZOOM_LEVELS[-1])
    if step is None:
        return current
    if step == 0:
        return 1.0
    if step > 0:
        return next((level for level in ZOOM_LEVELS if level > current + 0.001), ZOOM_LEVELS[-1])
    return next((level for level in reversed(ZOOM_LEVELS) if level < current - 0.001), ZOOM_LEVELS[0])
log = logging.getLogger("corporate_report_compiler.app")


def _guard(method: Callable[..., Any]) -> Callable[..., Any]:
    def wrapper(self: "Api", *args: Any, **kwargs: Any) -> Any:
        try:
            return method(self, *args, **kwargs)
        except ServiceError as exc:
            return {"error": str(exc)}
        except Exception as exc:  # pragma: no cover - se registra para diagnóstico
            log.error("Fallo en %s:\n%s", method.__name__, traceback.format_exc())
            return {"error": f"Error interno inesperado: {exc}. Detalle en {LOG_PATH}."}

    wrapper.__name__ = method.__name__
    wrapper.__doc__ = method.__doc__
    return wrapper


class Api:
    """Métodos que la página puede llamar. Los atributos privados no se exponen."""

    def __init__(self, workbench: Workbench | None = None) -> None:
        self._workbench = workbench or Workbench()
        self._window = None
        self._watcher: FileWatcher | None = None
        self._unsaved: str | None = None                  # SQL con cambios sin guardar en la página
        self._may_close = False
        self._busy = threading.Lock()                     # validar y compilar nunca a la vez
        self._validation = Coalescer(self._validate_current, self._validated, started=self._validating,
                                     lock=self._busy)
        self._review = Coalescer(self._review_current, self._reviewed)   # revisión del SQL, aparte
        self._preview_window: Any = None                  # vista previa en grande (segunda ventana)
        self._preview_mode = "normal"
        self._image_directory = ""                         # última carpeta de imágenes elegida
        self._exported: str | None = None                  # último .sql de «Exportar todos los packages»

    # ------------------------ AVISOS A LA PÁGINA ------------------------
    def _attach(self, window) -> None:
        self._window = window

    def _send(self, event: dict[str, Any]) -> None:
        if self._window is None:
            return
        try:
            self._window.evaluate_js(f"window.app && window.app.receive({json.dumps(event, ensure_ascii=True)})")
        except Exception:  # pragma: no cover - ventana cerrándose
            log.debug("No se pudo avisar a la ventana", exc_info=True)

    def _project_id(self) -> str | None:
        return self._workbench.current.id if self._workbench.current is not None else None

    def _validate_current(self) -> dict[str, Any]:
        project = self._workbench.current
        if project is None:
            raise ServiceError("No hay un proyecto abierto.")
        return self._workbench.validate(project)

    def _validating(self) -> None:
        self._send({"type": "validating", "project": self._project_id()})

    def _validated(self, outcome: object) -> None:
        if isinstance(outcome, ServiceError):
            self._send({"type": "error", "message": str(outcome), "project": self._project_id()})
        elif isinstance(outcome, BaseException):
            log.error("Fallo al validar: %r", outcome)
            self._send({"type": "error", "message": f"No se pudo validar: {outcome}", "project": self._project_id()})
        else:
            self._send({"type": "validated", "result": outcome, "project": outcome.get("project")})
            self._review.request()
            self._refresh_preview_window()

    def _review_current(self) -> dict[str, Any]:
        return self._workbench.review()

    def _reviewed(self, outcome: object) -> None:
        if isinstance(outcome, BaseException):
            log.error("Fallo al revisar el SQL: %r", outcome)
            self._send({"type": "review-failed", "project": self._project_id(),
                        "message": f"No se pudo revisar el SQL ({outcome}). Detalle en {LOG_PATH}."})
            return
        self._send({"type": "reviewed", "result": outcome, "project": outcome.get("project")})

    def _files_changed(self, paths: list[Path]) -> None:
        project = self._workbench.current
        watcher = self._watcher
        if project is not None and project.docx in paths and watcher is not None:
            try:
                saved = self._workbench.highlight_saved_word(project)
                watcher.accept_saved(project.docx, saved)
            except Exception:  # Word ocupado o cerrado durante el resaltado. Se vuelve a intentar al guardar.
                log.debug("No se pudo resaltar el Word al guardar", exc_info=True)
        registered: list[dict[str, str]] = []
        filters: list[dict[str, str]] = []
        if any(path.suffix.casefold() == ".sql" for path in paths):
            try:
                with self._busy:
                    synced = self._workbench.sync_sql()
                registered, filters = synced["queries"], synced["parameters"]
            except Exception:                              # la vigilancia nunca debe detener la ventana
                log.exception("No se pudieron registrar las consultas nuevas")
            if (registered or filters) and project is not None:
                paths = [*paths, project.report]
                self._rebase()                             # el .report.json lo escribió la ventana: no volver a avisar
        relative = []
        for path in paths:
            try:
                relative.append(path.relative_to(project.generated).as_posix() if project else path.name)
            except ValueError:
                relative.append(path.name)
        self._send({"type": "changed", "files": relative, "project": self._project_id(),
                    "word": any(path.suffix.casefold() == ".docx" for path in paths), "registered": registered,
                    "filters": filters})
        self._validation.request()

    def _watch(self) -> None:
        self._unwatch()
        self._watcher = FileWatcher(self._workbench.watched_files, self._files_changed)
        self._watcher.start()                  # la primera validación la pide la página, ya con el proyecto a la vista

    def _unwatch(self) -> None:
        if self._watcher is not None:
            self._watcher.stop()
            self._watcher = None

    def _rebase(self) -> None:
        if self._watcher is not None:
            self._watcher.rebase()

    # ------------------------ ZOOM ------------------------
    def zoom(self, step: int | None = None, which: str = "main", factor: float | None = None) -> dict[str, Any]:
        """Ctrl+, Ctrl− y Ctrl+0 de la ventana (o de la vista previa en grande).

        La ventana web no atiende esos atajos fuera del modo de depuración (pywebview apaga las teclas
        del navegador), así que la página los captura y aquí se cambia el ZoomFactor del control WebView2.
        Ctrl+rueda del mouse ya lo cambia el control; sin ``step`` ni ``factor`` solo se lee el actual.
        """

        window = self._preview_window if which == "preview" else self._window
        form = getattr(window, "native", None)
        view = getattr(form, "webview", None)
        if view is None:
            return {"zoom": None}
        done: dict[str, float] = {}

        def apply() -> None:
            new = next_zoom(float(view.ZoomFactor), step, factor)
            if abs(new - float(view.ZoomFactor)) > 0.001:
                view.ZoomFactor = new
            done["zoom"] = new

        try:
            from System import Func, Type          # pythonnet: solo existe con la ventana de Windows

            form.Invoke(Func[Type](apply)) if form.InvokeRequired else apply()
        except Exception:  # pragma: no cover - depende de la ventana real
            log.debug("No se pudo cambiar el zoom", exc_info=True)
            return {"zoom": None}
        return {"zoom": round(done.get("zoom", 1.0) * 100)}

    # ------------------------ CIERRE DE LA VENTANA ------------------------
    def _closing(self) -> bool:
        """Al cerrar con un SQL sin guardar, o con el Word del proyecto abierto y sin guardar, se cancela
        el cierre y la página pregunta qué hacer."""

        if not self._may_close:
            word = self._word_unsaved()
            if self._unsaved or word:
                threading.Thread(target=self._send, args=({"type": "closing", "file": self._unsaved,
                                                           "word": word},), daemon=True).start()
                return False
        self._unwatch()
        return True

    def _word_unsaved(self) -> str | None:
        """El nombre del Word del proyecto si está abierto con cambios sin guardar (si no se sabe, None)."""

        if self._workbench.current is None:
            return None
        try:
            state = self._workbench.word_state(timeout=2)
        except Exception:                                   # nunca impedir cerrar por esto
            logging.exception("No se pudo consultar el Word al cerrar")
            return None
        return state.get("name") if state.get("unsaved") else None

    @_guard
    def set_unsaved(self, path: str | None = None) -> dict[str, Any]:
        self._unsaved = path or None
        return {}

    @_guard
    def close_window(self) -> dict[str, Any]:
        """La página ya resolvió los cambios sin guardar: cerrar de verdad."""

        self._may_close = True
        threading.Thread(target=self._window.destroy, daemon=True).start()
        return {}

    # ------------------------ BIBLIOTECA Y PROYECTO ------------------------
    @_guard
    def library(self) -> dict[str, Any]:
        return self._workbench.library()

    @_guard
    def open_project(self, project_id: str) -> dict[str, Any]:
        details = self._workbench.open(project_id)
        self._watch()
        return details

    @_guard
    def close_project(self) -> dict[str, Any]:
        self._unwatch()
        self._workbench.clear_preview_cache()
        self._workbench.current = None
        return {}

    @_guard
    def details(self) -> dict[str, Any]:
        return self._workbench.details()

    @_guard
    def validate(self) -> dict[str, Any]:
        self._validation.request()
        return {"queued": True}

    @_guard
    def sync_project(self) -> dict[str, Any]:
        with self._busy:
            result = self._workbench.sync_project()
        self._validation.request()
        return result

    # ------------------------ ADMINISTRACIÓN ------------------------
    @_guard
    def page_items(self) -> dict[str, Any]:
        return self._workbench.page_items()

    @_guard
    def change_items(self, page: str = "", renames: dict[str, str] | None = None, close_word: bool = False,
                     save_word: bool = False) -> dict[str, Any]:
        self._unwatch()                                     # la carpeta puede cambiar de nombre
        try:
            with self._busy:
                result = self._workbench.change_items(page, renames, close_word=bool(close_word),
                                                      save_word=bool(save_word))
        finally:
            self._watch()
        self._validation.request()
        return result

    @_guard
    def sources(self) -> dict[str, Any]:
        return self._workbench.sources()

    @_guard
    def set_sources(self, kind: str, names: list[str] | None = None, schema: str = "", link: str = "",
                    action: str = "set", prefix: str = "auto") -> dict[str, Any]:
        with self._busy:
            result = self._workbench.set_sources(kind, names, schema, link, action, prefix)
        self._validation.request()
        return result

    @_guard
    def set_local_objects(self, add: list[str] | None = None, remove: list[str] | None = None) -> dict[str, Any]:
        with self._busy:
            result = self._workbench.set_local_objects(add, remove)
        self._validation.request()
        return result

    @_guard
    def review_trigger(self, name: str, code: str, reason: str = "") -> dict[str, Any]:
        with self._busy:
            result = self._workbench.review_trigger(name, code, reason)
        self._validation.request()
        return result

    @_guard
    def set_disposition(self, value: str) -> dict[str, Any]:
        with self._busy:
            result = self._workbench.set_disposition(value)
        self._validation.request()
        return result

    @_guard
    def apex_guide(self) -> dict[str, Any]:
        return {"text": self._workbench.apex_guide()}

    @_guard
    def open_url(self, url: str) -> dict[str, Any]:
        """Abre en el navegador una página de la documentación de Oracle (la ayuda enlaza ahí)."""

        import webbrowser

        if not str(url).startswith("https://docs.oracle.com/"):
            raise ServiceError("Solo se abren páginas de la documentación de Oracle.")
        webbrowser.open(str(url))
        return {}

    @_guard
    def ai_prompt(self, kind: str) -> dict[str, Any]:
        return {"text": self._workbench.ai_prompt(kind)}

    @_guard
    def open_documentation(self, kind: str) -> dict[str, Any]:
        files = {"manual": "docs/Manual_de_uso.md", "ia": "docs/Guia_IA.md"}
        relative = files.get(kind)
        if relative is None:
            raise ServiceError("Documento de ayuda desconocido.")
        path = Path(__file__).resolve().parents[3] / relative
        if not path.is_file():
            raise ServiceError(f"No se encontró {relative} en la instalación.")
        os.startfile(str(path))
        return {}

    @_guard
    def apex_steps(self) -> dict[str, Any]:
        return self._workbench.apex_steps()

    @_guard
    def open_sql_folder(self, which: str) -> dict[str, Any]:
        self._workbench.open_sql_folder(which)
        return {}

    @_guard
    def fixes(self) -> dict[str, Any]:
        return {"fixes": self._workbench.fixes()}

    @_guard
    def apply_fixes(self, close_word: bool = False, save_word: bool = False) -> dict[str, Any]:
        with self._busy:
            result = self._workbench.apply_fixes(close_word=bool(close_word), save_word=bool(save_word))
        self._validation.request()
        return result

    @_guard
    def names_view(self) -> dict[str, Any]:
        return self._workbench.names_view()

    @_guard
    def switch_names(self, target: str, close_word: bool = False, save_word: bool = False) -> dict[str, Any]:
        with self._busy:
            result = self._workbench.switch_names(str(target), close_word=bool(close_word), save_word=bool(save_word))
        self._rebase()
        self._validation.request()
        return result

    @_guard
    def compile(self, accept_sql: bool = False) -> dict[str, Any]:
        with self._busy:
            compiled = self._workbench.compile(bool(accept_sql))
        self._review.request()
        return compiled

    @_guard
    def process_text(self) -> dict[str, Any]:
        with self._busy:
            return {"text": self._workbench.process_text()}

    # ------------------------ SQL Y WORD ------------------------
    @_guard
    def word_go(self, origin: dict[str, Any]) -> dict[str, Any]:
        return self._workbench.word_go(origin)

    @_guard
    def word_dock(self, wait: float = 0) -> dict[str, Any]:
        """Pone el Word a la izquierda de esta ventana; ``wait``: segundos para que Word termine de abrir."""

        hwnd = _panel_hwnd()
        if hwnd is None:
            return {"docked": False}
        return self._workbench.word_dock(hwnd, min(max(float(wait or 0), 0), 30))

    @_guard
    def preview_window_mode(self, expanded: bool, docked: bool = False) -> dict[str, Any]:
        """Amplía Vista previa y recupera el acoplamiento de Word al salir."""

        if self._workbench.current is None:
            return {"expanded": False, "docked": False}
        hwnd = _panel_hwnd()
        if hwnd is None:
            return {"expanded": False, "docked": False}
        if expanded:
            if not docked and self._workbench.word_state(timeout=2).get("open") is not True:
                return {"expanded": False, "docked": False}
            import win32con
            import win32gui

            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
            return {"expanded": True, "docked": False}
        result = self._workbench.word_dock(hwnd)
        return {"expanded": False, **result}

    @_guard
    def word_state(self) -> dict[str, Any]:
        return self._workbench.word_state()

    @_guard
    def word_save(self) -> dict[str, Any]:
        return self._workbench.word_save()

    @_guard
    def word_close(self, save: bool = False) -> dict[str, Any]:
        return self._workbench.word_close(bool(save))

    @_guard
    def project_name(self, description: str | None = None) -> dict[str, Any]:
        return {"name": self._workbench.project_name(description)}

    @_guard
    def rename_project(self, description: str = "", close_word: bool = False,
                       save_word: bool = False) -> dict[str, Any]:
        self._unwatch()                                     # nada del proyecto abierto mientras se renombra
        try:
            with self._busy:
                result = self._workbench.rename_project(description, close_word=bool(close_word),
                                                        save_word=bool(save_word))
        finally:
            self._watch()
        if result.get("reopen"):
            self._workbench.open_word()
        return result

    @_guard
    def delete_info(self, project_id: str) -> dict[str, Any]:
        return self._workbench.delete_info(project_id)

    @_guard
    def delete_project(self, project_id: str, close_word: bool = False) -> dict[str, Any]:
        """Borra un proyecto; si es el abierto, antes se deja de vigilar y se cierra su vista previa."""

        current = self._workbench.current
        if current is not None and current.id == project_id:
            self._unwatch()
            self._close_preview()
        try:
            with self._busy:
                result = self._workbench.delete_project(project_id, close_word=bool(close_word))
        finally:
            if self._workbench.current is not None and self._watcher is None:
                self._watch()                               # no se borró: el proyecto sigue abierto
        if self._workbench.current is None:
            self._unsaved = None
        return result

    @_guard
    def marker_palette(self) -> dict[str, Any]:
        return self._workbench.marker_palette()

    @_guard
    def marker_example(self, kind: str) -> dict[str, Any]:
        return self._workbench.marker_example(kind)

    @_guard
    def word_marker(self, kind: str, query: str = "", column: str = "", mask: str = "",
                    force: bool = False) -> dict[str, Any]:
        return self._workbench.word_insert_marker(kind, query, column, mask, force=bool(force))

    @_guard
    def image_catalog(self, previews: bool = True) -> dict[str, Any]:
        return self._workbench.image_catalog(bool(previews))

    def _pick_images(self, multiple: bool) -> list[str]:
        import webview

        chosen = self._window.create_file_dialog(
            webview.FileDialog.OPEN, directory=self._image_directory or str(Path.home()),
            allow_multiple=multiple, file_types=("Imagen JPG o PNG (*.jpg;*.jpeg;*.png)", "Todos los archivos (*.*)"))
        paths = [str(path) for path in chosen or []]
        if paths:
            self._image_directory = str(Path(paths[0]).parent)
        return paths

    @_guard
    def image_add(self) -> dict[str, Any]:
        """Elige imágenes en el Explorador y las agrega; ``paths`` vuelve para reemplazar las que ya estaban."""

        paths = self._pick_images(True)
        return {**self._workbench.image_add(paths), "paths": paths} if paths else {"paths": []}

    @_guard
    def image_add_again(self, paths: list[str]) -> dict[str, Any]:
        return self._workbench.image_add(list(paths or []), replace=True)

    @_guard
    def image_replace(self, name: str) -> dict[str, Any]:
        paths = self._pick_images(False)
        return self._workbench.image_replace(name, paths[0]) if paths else {"replaced": None}

    @_guard
    def image_rename(self, name: str, new_name: str) -> dict[str, Any]:
        return self._workbench.image_rename(name, new_name)

    @_guard
    def image_delete(self, name: str) -> dict[str, Any]:
        return self._workbench.image_delete(name)

    @_guard
    def image_edit(self, name: str) -> None:
        self._workbench.image_edit(name)

    @_guard
    def word_image(self, name: str, width: float, height: float, wrap: str = "inline",
                   reference: str = "") -> dict[str, Any]:
        return self._workbench.word_insert_image(name, width, height, wrap, reference or "")

    @_guard
    def word_text(self, text: str, force: bool = False) -> dict[str, Any]:
        return self._workbench.word_insert_text(text, force=bool(force))

    @_guard
    def group_end_options(self) -> dict[str, Any]:
        return self._workbench.group_end_options()

    @_guard
    def group_end_text(self, name: str, mode: str = "no_break") -> dict[str, Any]:
        return {"text": self._workbench.group_end_text(name, mode)}

    @_guard
    def generated_at_text(self, mask: str = "") -> dict[str, Any]:
        return {"text": self._workbench.generated_at_text(mask)}

    @_guard
    def word_pair(self, kind: str) -> dict[str, Any]:
        return self._workbench.word_insert_pair(kind)

    @_guard
    def marker_text(self, kind: str, query: str = "", column: str = "", mask: str = "") -> dict[str, Any]:
        return {"text": self._workbench.marker_text(kind, query, column, mask)}

    @_guard
    def word_block(self, query: str, group: str = "", totals: bool = False) -> dict[str, Any]:
        return self._workbench.word_insert_block(query, group, totals)

    # ------------------------ VISTA PREVIA ------------------------
    @_guard
    def preview(self, mode: str = "normal", visibility: list[int] | None = None) -> dict[str, Any]:
        return self._workbench.preview(mode, visibility)

    @_guard
    def set_preview_field(self, field: str, kind: str, text_style: str,
                          number_style: str = "original", date_style: str = "original") -> dict[str, str]:
        return self._workbench.set_preview_field(field, kind, text_style, number_style, date_style)

    @_guard
    def edit_preview_layout(self, path: str, action: str, payload: dict[str, Any],
                            revision: int) -> dict[str, Any]:
        with self._busy:
            edited = self._workbench.edit_preview_layout(path, action, payload, revision)
            self._rebase()
            validated = self._workbench.validate()
        self._validated(validated)
        return edited

    @_guard
    def set_borders(self, edits: list[dict[str, Any]], revision: int) -> dict[str, Any]:
        with self._busy:
            changed = self._workbench.set_borders(edits, revision)
            self._rebase()
            validated = self._workbench.validate()
        self._validated(validated)
        return changed

    @_guard
    def open_preview(self, mode: str = "normal") -> dict[str, Any]:
        """La vista previa en una ventana grande, a la izquierda (donde suele estar Word)."""

        import webview

        page = self._workbench.preview(mode)
        self._preview_mode = mode
        if self._preview_window is not None:
            self._load_preview_html(self._preview_window, page["html"])
            self._preview_window.show()
            return {"opened": True}
        area = _work_area() or (0, 0, 1366, 728)
        width = max(640, min(1100, area[2] - min(PANEL_WIDTH, max(460, area[2] // 3)) - 20))
        window = webview.create_window(f"Vista previa · {self._workbench.current.name}", html=page["html"], js_api=self,
                                       width=width, height=area[3], x=area[0], y=area[1], min_size=(480, 400),
                                       background_color="#E9E7E2")
        window.events.closed += self._preview_closed
        self._preview_window = window
        return {"opened": True}

    def _preview_closed(self) -> None:
        self._preview_window = None

    def _refresh_preview_window(self) -> None:
        window = self._preview_window
        if window is None or self._workbench.current is None:
            return
        try:
            self._load_preview_html(window, self._workbench.preview(self._preview_mode)["html"])
        except ServiceError:  # pragma: no cover - proyecto con errores: queda la vista anterior
            log.debug("No se pudo actualizar la vista previa", exc_info=True)
        except Exception:  # pragma: no cover - ventana cerrándose u error inesperado
            log.warning("No se pudo actualizar la vista previa", exc_info=True)

    @staticmethod
    def _load_preview_html(window: Any, page: str) -> None:
        """Recarga la ventana grande en el mismo punto del reporte."""

        try:
            position = window.evaluate_js("window.capturePreviewPosition?.()")
        except Exception:
            position = None
        if isinstance(position, dict) and isinstance(position.get("scroll"), (int, float)):
            saved = json.dumps(position, ensure_ascii=True)
            restore = ("<script>window.addEventListener('load', () => "
                       f"window.restorePreviewPosition?.({saved}), {{once:true}});</script>")
            page = page.replace("</body>", restore + "</body>")
        window.load_html(page)

    def _close_preview(self) -> None:
        window, self._preview_window = self._preview_window, None
        if window is not None:
            try:
                window.destroy()
            except Exception:  # pragma: no cover
                log.debug("No se pudo cerrar la vista previa", exc_info=True)

    @_guard
    def review_sql(self, path: str, text: str) -> dict[str, Any]:
        return self._workbench.review_sql(path, text)

    @_guard
    def read_sql(self, path: str) -> dict[str, Any]:
        return self._workbench.read_sql(path)

    @_guard
    def save_sql(self, path: str, text: str, stamp: str | None = None, force: bool = False) -> dict[str, Any]:
        saved = self._workbench.save_sql(path, text, stamp, force=force)
        if not saved.get("conflict"):
            self._rebase()
            self._validation.request()
        return saved

    @_guard
    def create_query(self, name: str) -> dict[str, Any]:
        result = self._workbench.create_query(name)
        self._rebase()
        self._validation.request()
        return result

    @_guard
    def remove_query(self, path: str) -> dict[str, Any]:
        result = self._workbench.remove_query(path)
        self._rebase()
        self._validation.request()
        return result

    @_guard
    def activate_query(self, name: str) -> dict[str, Any]:
        result = self._workbench.activate_query(name)
        self._rebase()
        self._validation.request()
        return result

    # ------------------------ CÁLCULOS ------------------------
    @_guard
    def calculations(self) -> dict[str, Any]:
        return self._workbench.calculations()

    @_guard
    def create_calculation(self, spec: dict[str, Any]) -> dict[str, Any]:
        result = self._workbench.create_calculation(spec)
        self._rebase()
        self._validation.request()
        return result

    @_guard
    def update_total(self, key: str, spec: dict[str, Any]) -> dict[str, Any]:
        result = self._workbench.update_total(key, spec)
        self._rebase()
        self._validation.request()
        return result

    @_guard
    def remove_calculation(self, key: str) -> dict[str, Any]:
        result = self._workbench.remove_calculation(key)
        self._rebase()
        self._validation.request()
        return result

    # ------------------------ VERSIONES ------------------------
    @_guard
    def versions(self) -> dict[str, Any]:
        return self._workbench.versions()

    @_guard
    def save_version(self, note: str = "") -> dict[str, Any]:
        return self._workbench.save_version(note)

    @_guard
    def mark_version_permanent(self, version_id: str, permanent: bool) -> dict[str, Any]:
        return self._workbench.mark_version_permanent(version_id, permanent)

    @_guard
    def delete_saved_version(self, version_id: str) -> dict[str, Any]:
        return self._workbench.delete_saved_version(version_id)

    @_guard
    def describe_version(self, version_id: str, description: str) -> dict[str, Any]:
        return self._workbench.describe_version(version_id, description)

    @_guard
    def compare(self, version_id: str) -> dict[str, Any]:
        return self._workbench.compare(version_id)

    @_guard
    def diff(self, version_id: str, path: str) -> dict[str, Any]:
        return self._workbench.diff(version_id, path)

    @_guard
    def restore(self, version_id: str) -> dict[str, Any]:
        with self._busy:
            restored = self._workbench.restore(version_id)
        self._rebase()
        self._validation.request()
        restored["details"] = self._workbench.details()
        return restored

    @_guard
    def base(self) -> dict[str, Any]:
        return self._workbench.base()

    @_guard
    def compare_base(self) -> dict[str, Any]:
        return self._workbench.compare_base()

    @_guard
    def diff_base(self, path: str) -> dict[str, Any]:
        return self._workbench.diff_base(path)

    @_guard
    def restore_base(self, path: str | None = None) -> dict[str, Any]:
        with self._busy:
            restored = self._workbench.restore_base(path)
        self._rebase()
        self._validation.request()
        return restored

    # ------------------------ EXPORTAR TODOS LOS PACKAGES ------------------------
    @_guard
    def check_exports(self) -> dict[str, Any]:
        """Primer paso: revisa todos los proyectos y dice cuáles entrarían en el .sql."""

        def progress(done: int, total: int, name: str) -> None:
            self._send({"type": "export-progress", "done": done, "total": total, "name": name})

        with self._busy:
            return self._workbench.check_exports(progress)

    @_guard
    def save_exports(self, directory: str | None = None) -> dict[str, Any]:
        """Segundo paso, tras «Aceptar»: pide dónde guardar y escribe el .sql revisado."""

        import webview

        initial = directory if directory and os.path.isdir(directory) else str(self._workbench.root.parent)
        chosen = self._window.create_file_dialog(
            webview.FileDialog.SAVE, directory=initial,
            save_filename=f"reportes_{datetime.now():%Y%m%d}.sql", file_types=("Script SQL (*.sql)",))
        if isinstance(chosen, (list, tuple)):
            chosen = chosen[0] if chosen else None
        if not chosen:
            return {"cancelled": True}
        with self._busy:
            result = self._workbench.save_exports(str(chosen))
        self._exported = result["path"]
        return {**result, "directory": str(Path(result["path"]).parent)}

    @_guard
    def show_export(self) -> None:
        """Abre el Explorador con el último .sql exportado seleccionado."""

        if not self._exported or not os.path.isfile(self._exported):
            raise ServiceError("El archivo exportado ya no existe.")
        subprocess.Popen(f'explorer /select,"{os.path.normpath(self._exported)}"')

    # ------------------------ CREACIÓN DE PROYECTOS ------------------------
    def _pick(self, types: tuple[str, ...], directory: str | None) -> str | None:
        import webview

        initial = directory if directory and os.path.isdir(directory) else str(self._workbench.root)
        chosen = self._window.create_file_dialog(webview.FileDialog.OPEN, directory=initial,
                                                 file_types=types)
        return str(chosen[0]) if chosen else None

    @_guard
    def pick_docx(self, directory: str | None = None) -> dict[str, Any]:
        path = self._pick(("Documento de Word (*.docx)", "Todos los archivos (*.*)"), directory)
        if path is None:
            return {"path": None}
        source = Path(path)
        return {"path": path, "name": source.name, "directory": str(source.parent),
                "page": self._workbench.suggested_page(path),
                "description": self._workbench.suggested_description(path),
                "replaces": self._workbench.replaced_by(path)}

    @_guard
    def pick_rdf(self, directory: str | None = None) -> dict[str, Any]:
        path = self._pick(("Oracle Reports (*.rdf;*.RDF;*.xml)", "Todos los archivos (*.*)"), directory)
        if path is None:
            return {"path": None, "name": None}
        source = Path(path)
        return {"path": path, "name": source.name, "directory": str(source.parent)}

    @_guard
    def target_word_state(self, path: str) -> dict[str, Any]:
        return self._workbench.target_word_state(path)

    @_guard
    def close_target_word(self, path: str, save: bool = False) -> dict[str, Any]:
        return self._workbench.close_target_word(path, bool(save))

    @_guard
    def new_from_docx(self, path: str, page: str = "", replace: bool = False,
                      description: str | None = None, reports: str | None = None) -> dict[str, Any]:
        self._unwatch()                                     # la carpeta puede cambiar de nombre
        try:
            with self._busy:
                created = self._workbench.new_from_docx(path, page, replace=replace, description=description,
                                                        reports=reports or None)
        finally:
            # Si la importación falla, el proyecto anterior sigue necesitando vigilancia.
            if self._workbench.current is not None:
                self._watch()
        return created

    @_guard
    def replace_word(self, path: str, close_word: bool = False, save_word: bool = False) -> dict[str, Any]:
        self._unwatch()
        try:
            with self._busy:
                result = self._workbench.replace_word(path, close_word=bool(close_word), save_word=bool(save_word))
        finally:
            self._watch()
        if result.get("reopen"):
            try:
                self._workbench.open_word()
            except (OSError, ServiceError):
                result["reopen_warning"] = "No se pudo volver a abrir Word automáticamente; use «Abrir Word»."
        return result

    # ------------------------ WINDOWS ------------------------
    @_guard
    def open_word(self) -> dict[str, Any]:
        self._workbench.open_word()
        return {}

    @_guard
    def open_folder(self) -> dict[str, Any]:
        self._workbench.open_folder()
        return {}


def _panel_hwnd() -> int | None:
    """La ventana principal del compilador (de este proceso, con su título)."""

    if sys.platform != "win32":
        return None
    try:
        import win32gui
        import win32process
    except ImportError:  # pragma: no cover - sin pywin32
        return None
    found: list[int] = []

    def visit(hwnd: int, _extra: Any) -> bool:
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd) == TITLE \
                and win32process.GetWindowThreadProcessId(hwnd)[1] == os.getpid():
            found.append(hwnd)
        return True

    win32gui.EnumWindows(visit, None)
    return found[0] if found else None


def _work_area() -> tuple[int, int, int, int] | None:
    """Área de trabajo del monitor principal (sin la barra de tareas), en píxeles lógicos."""

    if sys.platform != "win32":
        return None

    class Rect(ctypes.Structure):
        _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                    ("right", ctypes.c_long), ("bottom", ctypes.c_long)]

    rect = Rect()
    if not ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):   # SPI_GETWORKAREA
        return None
    try:
        scale = ctypes.windll.shcore.GetScaleFactorForDevice(0) / 100 or 1
    except (AttributeError, OSError):
        scale = 1
    if ctypes.windll.user32.IsProcessDPIAware():
        return (round(rect.left / scale), round(rect.top / scale),
                round((rect.right - rect.left) / scale), round((rect.bottom - rect.top) / scale))
    return rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top


STORAGE_PATH = Path(tempfile.gettempdir()) / "compilador-reportes-webview"
# Cachés de WebView2 que guardan copias de app.js, app.css e index.html.
_WEB_CACHES = ("Cache", "Code Cache", "GPUCache", "Service Worker")


def clear_web_cache(storage: Path = STORAGE_PATH) -> None:
    """Borra las copias en caché de la página antes de abrir la ventana.

    El perfil de WebView2 es persistente (guarda en localStorage el último proyecto y la
    preferencia de acoplar Word), pero su caché HTTP seguía sirviendo un app.js anterior después
    de actualizar el compilador. Se borra solo la caché; localStorage se conserva."""

    import shutil

    for profile in (storage / "EBWebView").glob("*"):
        for name in _WEB_CACHES:
            target = profile / name
            if target.is_dir():
                shutil.rmtree(target, ignore_errors=True)   # otra ventana abierta: se borra lo que se pueda


def main(argv: list[str] | None = None) -> int:
    """Abre la ventana maximizada; al abrir Word (y con «Word a la izquierda») pasa al borde derecho,
    con Word a su izquierda. El tamaño y la posición son los de la ventana al dejar de estar maximizada."""

    import webview

    logging.basicConfig(filename=LOG_PATH, level=logging.INFO, encoding="utf-8",
                        format="%(asctime)s %(levelname)s %(message)s")
    cleanup_preview_temp()
    api = Api()
    area = _work_area() or (0, 0, 1366, 728)
    width = min(PANEL_WIDTH, max(460, area[2] // 3))
    window = webview.create_window(
        TITLE, url=str(WEB_DIR / "index.html"), js_api=api, width=width, height=area[3],
        x=area[0] + area[2] - width, y=area[1], min_size=(440, 520), text_select=True,
        background_color="#F6F5F2", maximized=True,
    )
    api._attach(window)
    window.events.closing += api._closing
    window.events.closed += api._unwatch
    window.events.closed += api._close_preview          # sin la ventana principal, la vista previa se cierra
    clear_web_cache()
    try:
        webview.start(gui="edgechromium", debug="--debug" in (argv if argv is not None else sys.argv[1:]),
                      private_mode=False, storage_path=str(STORAGE_PATH))
    except Exception as exc:  # pragma: no cover - depende del equipo (WebView2 ausente o dañado)
        # Con pythonw no hay consola: sin este aviso la ventana simplemente no aparece.
        log.exception("No se pudo abrir la ventana")
        _show_error(f"No se pudo abrir la ventana ({exc}).\n\n¿Está instalado Microsoft Edge WebView2 Runtime? "
                    f"Mientras tanto puede usar la línea de comandos (apex-report-compiler).\n\nDetalle en {LOG_PATH}.")
        return 1
    finally:
        api._workbench.close_preview_cache()
    return 0


def _show_error(message: str) -> None:
    """Cuadro de mensaje de Windows (funciona sin consola y sin la ventana web)."""

    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, message, TITLE, 0x10)
    except Exception:  # pragma: no cover - fuera de Windows
        print(message, file=sys.stderr)
