"""Enlace con Word por COM (pywin32), sin red: llevar el cursor al lugar de un error e insertar
marcadores o bloques prearmados donde está el cursor.

Todo pasa por un único hilo con COM inicializado (los objetos COM no se comparten entre hilos).
Se usa el Word que ya está abierto; si el documento no está abierto, se abre. Nunca se guarda el
documento: lo guarda la persona con Ctrl+S y la ventana vuelve a validar sola.

Lo que depende del archivo (.docx) se calcula aparte, en ``search_target``: qué texto buscar y cuántas
veces aparece antes, para encontrar el párrafo correcto aunque el texto se repita.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
import threading
from typing import Any, Callable
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree


class WordError(Exception):
    """El pedido no se pudo hacer en Word; el mensaje es para la persona."""


# Historias de Word (WdStoryType) por parte del documento.
STORIES = {"body": (1,), "header": (7, 10, 6), "footer": (9, 11, 8)}
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
WD_WITHIN_TABLE = 12
WD_AUTOFIT_WINDOW = 2
WD_MINIMIZED = 2
WD_NORMAL = 0
SEARCH_LIMIT = 120
# Lo que corta el texto buscable de un párrafo: en Word no es texto plano igual al del XML.
_BREAKS = {qn("w:tab"), qn("w:br"), qn("w:cr"), qn("w:fldChar"), qn("w:instrText"), qn("w:sym"),
           qn("w:noBreakHyphen"), qn("w:softHyphen"), qn("w:drawing"), qn("w:pict"), qn("w:object")}


# --------------------------------------------------------------------------- qué buscar
def _chunk(paragraph: Any) -> str:
    """El primer tramo de texto continuo del párrafo, tal como Word lo puede buscar."""

    text = ""
    for node in paragraph.iter():
        if node.tag in _BREAKS:
            if text.strip():
                break
            text = ""
            continue
        if node.tag == qn("w:t") and node.text:
            text += node.text
            if len(text) >= SEARCH_LIMIT:
                break
    return text.strip()[:SEARCH_LIMIT].strip()


def _plain(paragraph: Any) -> str:
    return "".join(node.text or "" for node in paragraph.iter(qn("w:t")))


def search_target(docx: Path, origin: dict[str, Any]) -> tuple[str | None, int]:
    """(texto a buscar, cuántas veces aparece antes en la misma parte) para el párrafo del origen.

    Solo el cuerpo se ubica por posición; en encabezados y pies se busca la primera aparición.
    """

    index = origin.get("paragraph")
    if index is None:
        text = str(origin.get("text") or "").removesuffix("...").strip()
        return (text[:SEARCH_LIMIT] or None), 0
    if origin.get("part", "body") != "body":
        text = str(origin.get("text") or "").removesuffix("...").strip()
        return (text.split("  ")[0][:SEARCH_LIMIT] or None), 0
    with ZipFile(docx) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    paragraphs = list(root.iter(qn("w:p")))
    if not 0 <= int(index) < len(paragraphs):
        return None, 0
    target = _chunk(paragraphs[int(index)])
    if len(target) < 2:
        return None, 0
    before = sum(_plain(paragraph).count(target) for paragraph in paragraphs[:int(index)])
    return target, before


# --------------------------------------------------------------------------- COM
def _initialize() -> None:
    import pythoncom

    pythoncom.CoInitialize()


_executor: ThreadPoolExecutor | None = None
_executor_lock = threading.Lock()


def _on_com_thread(function: Callable[..., Any], *args: Any, timeout: float = 120) -> Any:
    global _executor
    with _executor_lock:
        if _executor is None:
            _executor = ThreadPoolExecutor(1, thread_name_prefix="word-com", initializer=_initialize)
    return _executor.submit(function, *args).result(timeout=timeout)


def _running_word() -> Any:
    try:
        import win32com.client
    except ImportError as exc:  # pragma: no cover - sin pywin32
        raise WordError("Falta pywin32: vuelva a abrir con «Abrir compilador.bat» para instalarlo.") from exc
    try:
        return win32com.client.GetActiveObject("Word.Application")
    except Exception:  # Word cerrado
        return None


def _open_word(path: Path, app: Any) -> Any:
    import win32com.client

    if app is None:
        try:
            app = win32com.client.Dispatch("Word.Application")
        except Exception as exc:
            raise WordError("No se pudo abrir Word en este equipo.") from exc
    app.Visible = True
    try:
        return app.Documents.Open(str(path))
    except Exception as exc:
        raise WordError(f"Word no pudo abrir {path.name}: ¿está abierto en otro programa?") from exc


def _same_file(left: str, right: Path) -> bool:
    return os.path.normcase(os.path.abspath(left)) == os.path.normcase(os.path.abspath(str(right)))


def _foreground(window: Any, app: Any) -> None:
    try:
        if window.WindowState == WD_MINIMIZED:
            window.WindowState = WD_NORMAL
        import win32gui

        win32gui.SetForegroundWindow(int(window.Hwnd))
    except Exception:  # pragma: no cover - Windows puede negar el primer plano; queda activo en la barra
        try:
            app.Activate()
        except Exception:
            pass


class WordLink:
    """Operaciones en Word. ``connect`` y ``opener`` se reemplazan en las pruebas."""

    def __init__(self, connect: Callable[[], Any] | None = None,
                 opener: Callable[[Path, Any], Any] | None = None, *, same_thread: bool = False) -> None:
        self._connect = connect or _running_word
        self._opener = opener or _open_word
        self._same_thread = same_thread

    def _call(self, function: Callable[..., Any], *args: Any, timeout: float = 120) -> Any:
        return function(*args) if self._same_thread else _on_com_thread(function, *args, timeout=timeout)

    # ------------------------------------------------------------ documento
    def _open_document(self, path: Path) -> Any | None:
        """El documento si ya está abierto en Word; None si no (no abre Word ni el documento)."""

        app = self._connect()
        if app is None:
            return None
        for number in range(1, int(app.Documents.Count) + 1):
            document = app.Documents(number)
            if _same_file(str(document.FullName), path):
                return document
        return None

    def state(self, path: Path, *, timeout: float = 4) -> dict[str, Any]:
        """{"open": ¿está abierto en Word?, "unsaved": ¿tiene cambios sin guardar?}. Si Word no responde
        a tiempo (un diálogo abierto, por ejemplo), {"open": None, "unsaved": None}: no se sabe."""

        try:
            return self._call(self._state, Path(path), timeout=timeout)
        except TimeoutError:
            return {"open": None, "unsaved": None}

    def _state(self, path: Path) -> dict[str, Any]:
        document = self._open_document(path)
        if document is None:
            return {"open": False, "unsaved": False}
        return {"open": True, "unsaved": not bool(document.Saved)}

    def save(self, path: Path) -> dict[str, Any]:
        """Guarda el Word (solo cuando la persona lo pide en un aviso)."""

        return self._call(self._save, Path(path))

    def _save(self, path: Path) -> dict[str, Any]:
        document = self._open_document(path)
        if document is None:
            return {"saved": False}
        try:
            document.Save()
        except Exception as exc:
            raise WordError(f"Word no pudo guardar {path.name}: guárdelo en Word (Ctrl+S) y vuelva a intentarlo.") from exc
        return {"saved": True}

    def close(self, path: Path, *, save: bool) -> dict[str, Any]:
        """Cierra el documento en Word (guardándolo o no); Word sigue abierto con lo demás."""

        return self._call(self._close, Path(path), save)

    def _close(self, path: Path, save: bool) -> dict[str, Any]:
        document = self._open_document(path)
        if document is None:
            return {"closed": False}
        try:
            if save:
                document.Save()
            document.Close(0)                  # wdDoNotSaveChanges: lo que había que guardar ya se guardó
        except Exception as exc:
            raise WordError(f"Word no pudo cerrar {path.name}: ciérrelo en Word y vuelva a intentarlo.") from exc
        return {"closed": True}

    def _document(self, path: Path) -> Any:
        app = self._connect()
        if app is not None:
            for number in range(1, int(app.Documents.Count) + 1):
                document = app.Documents(number)
                if _same_file(str(document.FullName), path):
                    return document
        return self._opener(path, app)

    @staticmethod
    def _stories(document: Any, part: str) -> list[Any]:
        found = []
        for kind in STORIES.get(part, STORIES["body"]):
            try:
                story = document.StoryRanges(kind)
            except Exception:  # esa historia no existe en el documento
                continue
            while story is not None:
                found.append(story)
                story = story.NextStoryRange
        return found

    @staticmethod
    def _find(scope: Any, text: str, skip: int) -> Any:
        found = scope.Duplicate
        search = found.Find
        search.ClearFormatting()
        search.Text = text.replace("^", "^^")
        search.Forward = True
        search.Wrap = WD_FIND_STOP
        search.MatchCase = True
        search.MatchWildcards = False
        seen = 0
        while search.Execute():
            if seen == skip:
                return found
            seen += 1
            found.Collapse(WD_COLLAPSE_END)
        return None

    def _show(self, document: Any, target: Any) -> None:
        app = document.Application
        app.Visible = True
        document.Activate()
        target.Select()
        window = document.Windows(1)
        try:
            window.ScrollIntoView(target, True)
        except Exception:  # pragma: no cover - algunas vistas no desplazan
            pass
        _foreground(window, app)

    # ------------------------------------------------------------ ir al error
    def go_to(self, path: Path, origin: dict[str, Any], text: str | None, skip: int = 0) -> dict[str, Any]:
        return self._call(self._go_to, Path(path), dict(origin), text, skip)

    def _go_to(self, path: Path, origin: dict[str, Any], text: str | None, skip: int) -> dict[str, Any]:
        document = self._document(path)
        stories = self._stories(document, str(origin.get("part") or "body"))
        target, how = None, ""
        if origin.get("table") and origin.get("row") and origin.get("cell"):
            for story in stories:
                try:
                    cell = story.Tables(int(origin["table"])).Cell(int(origin["row"]), int(origin["cell"]))
                except Exception:  # la tabla no está en esta historia (o cambió)
                    continue
                target, how = cell.Range, "cell"
                if text:
                    inside = self._find(cell.Range, text, 0)
                    if inside is not None:
                        target, how = inside, "text"
                break
        if target is None and text:
            remaining = skip
            for story in stories:
                found = self._find(story, text, remaining)
                if found is not None:
                    target, how = found, "text"
                    break
                remaining = max(0, remaining - self._count(story, text))
        if target is None:
            _foreground(document.Windows(1), document.Application)
            raise WordError("No se encontró el lugar en el Word: puede haber cambiado desde que se guardó. "
                            "Guarde el Word (Ctrl+S) y vuelva a intentarlo.")
        self._show(document, target)
        return {"found": how}

    def _count(self, story: Any, text: str) -> int:
        found = story.Duplicate
        search = found.Find
        search.ClearFormatting()
        search.Text = text.replace("^", "^^")
        search.Forward = True
        search.Wrap = WD_FIND_STOP
        search.MatchCase = True
        count = 0
        while search.Execute():
            count += 1
            found.Collapse(WD_COLLAPSE_END)
        return count

    # ------------------------------------------------------------ insertar
    def insert_text(self, path: Path, text: str) -> dict[str, Any]:
        return self._call(self._insert_text, Path(path), text)

    def _cursor(self, path: Path) -> tuple[Any, Any]:
        document = self._document(path)
        app = document.Application
        app.Visible = True
        document.Activate()
        selection = app.Selection
        if not _same_file(str(selection.Document.FullName), path):
            raise WordError(f"Haga clic en {path.name} donde quiere insertar y vuelva a intentarlo.")
        return document, selection

    def _insert_text(self, path: Path, text: str) -> dict[str, Any]:
        document, selection = self._cursor(path)
        place = selection.Range
        place.Text = text
        place.Collapse(WD_COLLAPSE_END)
        place.Select()
        _foreground(document.Windows(1), document.Application)
        return {"inserted": text}

    def insert_file(self, path: Path, source: Path) -> dict[str, Any]:
        return self._call(self._insert_file, Path(path), Path(source))

    def _insert_file(self, path: Path, source: Path) -> dict[str, Any]:
        document, selection = self._cursor(path)
        if selection.Information(WD_WITHIN_TABLE):
            raise WordError("El cursor está dentro de una tabla: póngalo en un párrafo vacío fuera de las tablas.")
        start = selection.Start
        selection.InsertFile(str(source))
        added = document.Range(start, selection.End)
        tables = int(added.Tables.Count)
        for number in range(1, tables + 1):
            added.Tables(number).AutoFitBehavior(WD_AUTOFIT_WINDOW)     # al ancho de la hoja de este Word
        _foreground(document.Windows(1), document.Application)
        return {"tables": tables}


__all__ = ["WordError", "WordLink", "search_target"]
