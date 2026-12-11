"""Enlace con Word por COM (pywin32), sin red: llevar el cursor al lugar de un error e insertar
marcadores o bloques prearmados donde está el cursor.

Todo pasa por un único hilo con COM inicializado (los objetos COM no se comparten entre hilos).
Se usa el Word que ya está abierto. El resaltado de grupos guarda el documento si cambia después
de un guardado de la persona.

Lo que depende del archivo (.docx) se calcula aparte, en ``search_target``: qué texto buscar y cuántas
veces aparece antes, para encontrar el párrafo correcto aunque el texto se repita.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
import re
import threading
from typing import Any, Callable
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree

from ..markers import GROUP_CLOSERS, GROUP_OPENERS, IDENT, TOKEN_PATTERN
from ..source_map import SourceLocator
from .watcher import Signature, signature


class WordError(Exception):
    """El pedido no se pudo hacer en Word; el mensaje es para la persona."""


# Historias de Word (WdStoryType) por parte del documento (5: cuadros de texto del cuerpo).
STORIES = {"body": (1, 5), "header": (7, 10, 6), "footer": (9, 11, 8)}
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
WD_WITHIN_TABLE = 12
WD_IN_HEADER_FOOTER = 28
WD_AUTOFIT_WINDOW = 2
WD_SELECTION_INLINE_SHAPE = 7
WD_SELECTION_SHAPE = 8
WD_WRAP_FRONT = 3                   # «Delante del texto» (wdWrapNone)
WD_WRAP_BEHIND = 5
WD_RELATIVE_COLUMN = 2              # horizontal respecto de la columna
WD_RELATIVE_PARAGRAPH = 2           # vertical respecto del párrafo
WD_SHAPE_CENTER = -999995
POINTS_PER_MM = 72 / 25.4
WD_MINIMIZED = 2
WD_NORMAL = 0
SEARCH_LIMIT = 120
# WdColorIndex. El rojo (6) indica errores de estructura.
GROUP_COLORS = (7, 4, 3, 5, 11, 14, 15)
GROUP_ERROR_COLOR = 6
GROUP_MARKERS = GROUP_OPENERS | GROUP_CLOSERS | {"GROUP_BOTTOM"}
GROUP_NAME = re.compile(rf"{IDENT}(?:\.{IDENT})?", re.IGNORECASE)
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


def _squeezed(text: str) -> str:
    return " ".join(str(text or "").removesuffix("...").split())


_ASIDE = {qn("w:txbxContent"), "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"}


def _aside(paragraph: Any) -> bool:
    """Párrafo de un cuadro de texto (otra historia de Word) o de la copia de compatibilidad."""

    return any(ancestor.tag in _ASIDE for ancestor in paragraph.iterancestors())


def _origin_text(origin: dict[str, Any]) -> str | None:
    text = str(origin.get("text") or "").removesuffix("...").strip()
    return text.split("  ")[0][:SEARCH_LIMIT] or None


def search_target(docx: Path, origin: dict[str, Any]) -> tuple[str | None, int]:
    """(texto a buscar, cuántas veces aparece antes en la misma parte) para el párrafo del origen.

    El texto sale del propio Word (con sus espacios y tabulaciones), no del texto abreviado del
    origen. El cuerpo se ubica por posición; en encabezados y pies se busca la primera aparición.
    """

    index = origin.get("paragraph")
    if index is None:
        return _origin_text(origin), 0
    try:
        with ZipFile(docx) as archive:
            if origin.get("part", "body") != "body":
                prefix = "word/header" if origin.get("part") == "header" else "word/footer"
                wanted = _squeezed(str(origin.get("text") or ""))
                for name in sorted(name for name in archive.namelist() if name.startswith(prefix)):
                    paragraphs = list(etree.fromstring(archive.read(name)).iter(qn("w:p")))
                    if 0 <= int(index) < len(paragraphs):
                        found = _squeezed(" ".join(_plain(paragraphs[int(index)]).split()))
                        if wanted and found.startswith(wanted):
                            target = _chunk(paragraphs[int(index)])
                            if len(target) >= 2:
                                return target, 0
                return _origin_text(origin), 0
            root = etree.fromstring(archive.read("word/document.xml"))
    except (OSError, KeyError, etree.XMLSyntaxError):
        return _origin_text(origin), 0
    paragraphs = list(root.iter(qn("w:p")))
    if not 0 <= int(index) < len(paragraphs):
        return _origin_text(origin), 0
    paragraph = paragraphs[int(index)]
    target = _chunk(paragraph)
    if len(target) < 2:
        return _origin_text(origin), 0
    if _aside(paragraph):
        return target, 0
    # Word busca en el cuerpo sin los cuadros de texto: tampoco se cuentan aquí.
    before = sum(_plain(item).count(target) for item in paragraphs[:int(index)] if not _aside(item))
    return target, before


def _shorter(text: str) -> list[str]:
    """Búsquedas de repuesto si el texto exacto ya no está (el Word cambió desde que se guardó)."""

    import re

    found: list[str] = []
    marker = re.search(r"\{\{[^{}]{1,100}\}\}", text)
    if marker:
        found.append(marker.group(0))
    if len(text) > 40:
        found.append(text[:40].strip())
    words = [word for word in text.split() if len(word) >= 4 and "{{" not in word]
    if words:
        found.append(" ".join(words[:2]) if len(words) > 1 and f"{words[0]} {words[1]}" in text else words[0])
    return [item for item in dict.fromkeys(found) if len(item) >= 3 and item != text]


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


# --------------------------------------------------------------------------- Word a la izquierda
Rect = tuple[int, int, int, int]          # izquierda, arriba, derecha, abajo (píxeles de pantalla)
PANEL_MIN = 460


def side_by_side(work: Rect, panel: Rect) -> tuple[Rect, Rect]:
    """(ventana del compilador, Word): el compilador pegado al borde derecho del área de trabajo y
    Word ocupando todo lo que queda a su izquierda, sin hueco ni encimarse.

    Si el compilador ocupa más de 60 % del ancho (o está maximizado) vuelve a un tercio.
    """

    left, top, right, bottom = work
    width = panel[2] - panel[0]
    if width > (right - left) * 0.6 or width < PANEL_MIN:
        width = max(PANEL_MIN, (right - left) // 3)
    width = min(width, right - left - 200)
    panel_rect = (right - width, top, right, bottom)
    return panel_rect, (left, top, right - width, bottom)


def _frame_margins(hwnd: int) -> Rect:
    """Bordes invisibles de Windows 10/11 (los de cambiar el tamaño): GetWindowRect los incluye y
    se notarían como un hueco entre las dos ventanas."""

    import ctypes
    from ctypes import wintypes

    import win32gui

    outer = win32gui.GetWindowRect(hwnd)
    frame = wintypes.RECT()
    try:
        ctypes.windll.dwmapi.DwmGetWindowAttribute(wintypes.HWND(hwnd), 9, ctypes.byref(frame),
                                                   ctypes.sizeof(frame))          # DWMWA_EXTENDED_FRAME_BOUNDS
    except (AttributeError, OSError):
        return 0, 0, 0, 0
    if frame.right <= frame.left:
        return 0, 0, 0, 0
    return frame.left - outer[0], frame.top - outer[1], outer[2] - frame.right, outer[3] - frame.bottom


def _place(hwnd: int, visible: Rect) -> None:
    """Mueve la ventana para que su parte visible quede exactamente en ``visible``."""

    import win32con
    import win32gui

    if win32gui.IsIconic(hwnd) or _is_maximized(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    left, top, right, bottom = _frame_margins(hwnd)
    x, y = visible[0] - left, visible[1] - top
    width = visible[2] - visible[0] + left + right
    height = visible[3] - visible[1] + top + bottom
    win32gui.SetWindowPos(hwnd, 0, x, y, width, height, win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)


def arrange(word_hwnd: int, panel_hwnd: int) -> dict[str, Any]:
    """Word a la izquierda del compilador, en el monitor donde está el compilador.

    Se mide en píxeles reales (consciente del DPI de cada monitor): así las medidas de Windows, de
    Word y de esta ventana coinciden aunque la pantalla esté escalada al 125 % o 150 %."""

    import ctypes

    user32 = ctypes.windll.user32
    setter = getattr(user32, "SetThreadDpiAwarenessContext", None)
    previous = None
    if setter is not None:
        setter.restype = ctypes.c_void_p
        setter.argtypes = [ctypes.c_void_p]
        previous = setter(ctypes.c_void_p(-4))                 # DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2
    try:
        return _arrange(word_hwnd, panel_hwnd)
    finally:
        if setter is not None and previous:
            setter(ctypes.c_void_p(previous))


def _is_maximized(hwnd: int) -> bool:
    # pywin32 no expone IsZoomed en win32gui: se llama directo a user32.
    import ctypes

    return bool(ctypes.windll.user32.IsZoomed(hwnd))


def _arrange(word_hwnd: int, panel_hwnd: int) -> dict[str, Any]:
    import win32api
    import win32con
    import win32gui

    word_hwnd = win32gui.GetAncestor(int(word_hwnd), win32con.GA_ROOT) or int(word_hwnd)
    monitor = win32api.MonitorFromWindow(int(panel_hwnd), win32con.MONITOR_DEFAULTTONEAREST)
    work = tuple(win32api.GetMonitorInfo(monitor)["Work"])
    margins = _frame_margins(int(panel_hwnd))
    outer = win32gui.GetWindowRect(int(panel_hwnd))
    panel = (outer[0] + margins[0], outer[1] + margins[1], outer[2] - margins[2], outer[3] - margins[3])
    if _is_maximized(int(panel_hwnd)):
        panel = (work[0], work[1], work[2], work[3])
    panel_rect, word_rect = side_by_side(work, panel)     # type: ignore[arg-type]
    if panel_rect != panel:
        _place(int(panel_hwnd), panel_rect)
    _place(word_hwnd, word_rect)
    return {"docked": True, "word": list(word_rect), "panel": list(panel_rect)}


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

    def highlight_groups(self, path: Path, levels: dict[tuple[int | None, int, str], int],
                         saved: Signature) -> Signature:
        """Resalta las marcas del documento guardado que coinciden con el Word abierto."""

        from docx import Document

        if saved is None or signature(path) != saved:
            return None
        body = Document(str(path)).element.body
        locator = SourceLocator()
        occurrences: dict[str, int] = {}
        marks: list[tuple[str, int, int]] = []
        for paragraph in body.iter(qn("w:p")):
            text = "".join(node.text or "" for node in paragraph.iter(qn("w:t")))
            for token in TOKEN_PATTERN.finditer(text):
                head, _, name = token.group(1).partition(":")
                kind = head.strip().upper()
                raw = token.group(0)
                if kind not in GROUP_MARKERS or len(raw) > 255:
                    continue
                origin = locator.locate(paragraph)
                table = origin.get("table")
                position = origin.get("row", origin["paragraph"])
                if kind == "GROUP_BOTTOM":
                    position = 0
                level = levels.get((table, position, kind))
                color = GROUP_ERROR_COLOR
                if level is not None and GROUP_NAME.fullmatch(name):
                    color = GROUP_COLORS[level % len(GROUP_COLORS)]
                skip = occurrences.get(raw, 0)
                marks.append((raw, skip, color))
                occurrences[raw] = skip + 1
        if marks:
            return self._call(self._highlight_groups, path, marks, saved)
        return None

    def _highlight_groups(self, path: Path, marks: list[tuple[str, int, int]], saved: Signature) -> Signature:
        document = self._open_document(path)
        if document is None or document.ReadOnly or not document.Saved or signature(path) != saved:
            return None
        original_text = document.Content.Text
        changes = []
        for text, skip, color in marks:
            target = self._find(document.Content, text, skip)
            if target is not None and target.Text == text and target.HighlightColorIndex != color:
                changes.append((target, color))
        if not changes or not document.Saved or signature(path) != saved:
            return None
        for target, color in changes:
            target.HighlightColorIndex = color
        if document.Content.Text != original_text or signature(path) != saved:
            return None
        document.Save()
        return signature(path)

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
    def _search(scope: Any, text: str) -> tuple[Any, Any]:
        """Rango y búsqueda con todas las opciones fijadas: Word recuerda las del cuadro «Buscar» de
        la persona (comodines, palabra completa, ignorar espacios…) y cambiarían el resultado."""

        found = scope.Duplicate
        search = found.Find
        search.ClearFormatting()
        search.Text = text.replace("^", "^^")
        search.Forward = True
        search.Wrap = WD_FIND_STOP
        search.Format = False
        search.MatchCase = True
        for option in ("MatchWildcards", "MatchWholeWord", "MatchSoundsLike", "MatchAllWordForms",
                       "MatchPrefix", "MatchSuffix", "IgnorePunct", "IgnoreSpace"):
            try:
                setattr(search, option, False)
            except Exception:  # pragma: no cover - opción que esta versión de Word no tiene
                pass
        return found, search

    @classmethod
    def _find(cls, scope: Any, text: str, skip: int, *, last: bool = False) -> Any:
        """La aparición número ``skip``; con ``last``, la última si hay menos apariciones."""

        found, search = cls._search(scope, text)
        seen, previous = 0, None
        while search.Execute():
            if seen == skip:
                return found
            seen += 1
            previous = found.Duplicate
            found.Collapse(WD_COLLAPSE_END)
        return previous if last else None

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

    # ------------------------------------------------------------ acomodar
    def dock(self, path: Path, panel_hwnd: int, wait: float = 0) -> dict[str, Any]:
        """Pone el Word del proyecto a la izquierda de la ventana del compilador.

        ``wait``: segundos que se espera a que el documento aparezca en Word (recién abierto)."""

        return self._call(self._dock, Path(path), int(panel_hwnd), float(wait), timeout=max(30.0, wait + 15))

    def _dock(self, path: Path, panel_hwnd: int, wait: float) -> dict[str, Any]:
        import time

        deadline = time.monotonic() + wait
        while True:
            document = self._open_document(path)
            if document is not None:
                break
            if time.monotonic() >= deadline:
                return {"docked": False}
            time.sleep(0.5)
        window = document.Windows(1)
        if window.WindowState != WD_NORMAL:
            window.WindowState = WD_NORMAL
        return arrange(int(window.Hwnd), panel_hwnd)

    # ------------------------------------------------------------ ir al error
    def go_to(self, path: Path, origin: dict[str, Any], text: str | None, skip: int = 0) -> dict[str, Any]:
        return self._call(self._go_to, Path(path), dict(origin), text, skip)

    @staticmethod
    def _table_place(stories: list[Any], origin: dict[str, Any]) -> tuple[Any, Any, str]:
        """(tabla, rango, cómo) del origen: la celda, la fila o la tabla entera; (None, None, "") si no está."""

        for story in stories:
            try:
                table = story.Tables(int(origin["table"]))
            except Exception:  # la tabla no está en esta historia (o cambió)
                continue
            row = int(origin.get("row") or 0)
            if row and origin.get("cell"):
                try:
                    return table, table.Cell(row, int(origin["cell"])).Range, "cell"
                except Exception:  # celdas combinadas: Word las numera distinto
                    pass
            if row:
                try:
                    return table, table.Rows(row).Range, "row"
                except Exception:  # filas con combinación vertical: se marca su primera celda
                    try:
                        return table, table.Cell(row, 1).Range, "row"
                    except Exception:
                        pass
            return table, table.Range, "table"
        return None, None, ""

    def _go_to(self, path: Path, origin: dict[str, Any], text: str | None, skip: int) -> dict[str, Any]:
        document = self._document(path)
        stories = self._stories(document, str(origin.get("part") or "body"))
        target, how = None, ""
        place, place_how = None, ""
        if origin.get("table"):
            table, place, place_how = self._table_place(stories, origin)
            if place is not None and text:
                inside = self._find(place, text, 0)
                if inside is not None:
                    target, how = inside, "text"
            if target is None and place is not None and (not text or place_how != "cell"):
                target, how = place, place_how
        if target is None and text:
            target = self._find_in(stories, text, skip)
            how = "text" if target is not None else ""
            if target is None:                       # el Word cambió: la última aparición o un trozo del texto
                target = self._find_in(stories, text, skip, last=True)
                for shorter in ([] if target is not None else _shorter(text)):
                    target = self._find_in(stories, shorter, 0)
                    if target is not None:
                        break
                how = "approx" if target is not None else ""
        if target is None and place is not None:
            target, how = place, "approx"
        if target is None:
            _foreground(document.Windows(1), document.Application)
            unsaved = not bool(getattr(document, "Saved", True))
            raise WordError("No se encontró ese lugar en el Word: el texto cambió desde la última validación "
                            "(¿ya lo corrigió?). " + ("Guarde el Word (Ctrl+S): la ventana valida de nuevo y "
                                                       "actualiza la lista." if unsaved else
                                                       "Valide de nuevo para actualizar la lista."))
        self._show(document, target)
        return {"found": how}

    def _find_in(self, stories: list[Any], text: str, skip: int, *, last: bool = False) -> Any:
        remaining, previous = skip, None
        for story in stories:
            found = self._find(story, text, remaining)
            if found is not None:
                return found
            if last:
                candidate = self._find(story, text, 10 ** 6, last=True)
                previous = candidate if candidate is not None else previous
            remaining = max(0, remaining - self._count(story, text))
        return previous if last else None

    def _count(self, story: Any, text: str) -> int:
        found, search = self._search(story, text)
        count = 0
        while search.Execute():
            count += 1
            found.Collapse(WD_COLLAPSE_END)
        return count

    # ------------------------------------------------------------ insertar
    def insert_text(self, path: Path, text: str) -> dict[str, Any]:
        return self._call(self._insert_text, Path(path), text)

    def edit_preview(self, path: Path, origin: dict[str, Any], action: str,
                     payload: dict[str, Any]) -> dict[str, Any]:
        """Aplica en el Word abierto el cambio hecho en la Vista previa y lo guarda."""

        return self._call(self._edit_preview, Path(path), origin, action, payload)

    def _edit_preview(self, path: Path, origin: dict[str, Any], action: str,
                      payload: dict[str, Any]) -> dict[str, Any]:
        document = self._open_document(path)
        if document is None:
            raise WordError("El Word se cerró; vuelva a intentar el cambio.")
        if document.ReadOnly:
            raise WordError("El Word está abierto en modo de solo lectura.")
        stories = self._stories(document, str(origin.get("part") or "body"))
        table = next((story.Tables(int(origin["table"])) for story in stories
                      if int(story.Tables.Count) >= int(origin["table"])), None)
        if table is None:
            raise WordError("La tabla cambió desde la última validación; guarde y valide el Word.")
        row_number = int(origin.get("row") or 0)
        cell_number = int(origin.get("cell") or 0)
        try:
            if action == "row_mode":
                row = table.Rows(row_number)
                group = bool(payload["group"])
                kind = ("GROUP_REPEAT" if payload["repeat"] else "GROUP") if group else (
                    "TABLE_HEADER_REPEAT" if payload["repeat"] else "TABLE_HEADER")
                marker = "{{" + kind + ":" + payload["name"] + "}}"
                pattern = r"\{\{\s*(?:GROUP(?:_REPEAT)?|TABLE_HEADER(?:_REPEAT)?)\s*:[^{}]*\}\}"
                existing = [match.group(0) for match in re.finditer(pattern, str(row.Range.Text), re.I)
                            if bool(re.match(r"\{\{\s*GROUP", match.group(0), re.I)) == group]
                if existing:
                    for old in existing:
                        target = self._find(row.Range, old, 0)
                        if target is None:
                            raise WordError("La marca de la fila cambió; guarde y valide el Word.")
                        target.Text = marker.split(":", 1)[0] + ":" + old[2:-2].split(":", 1)[1] + "}}"
                else:
                    if group:
                        marker = "".join("{{" + kind + ":" + name + "}}"
                                         for name in payload.get("names") or [payload["name"]])
                    table.Cell(row_number, 1).Range.Paragraphs(1).Range.InsertBefore(marker)
            elif action == "add_label":
                value = payload["text"]
                if payload.get("condition"):
                    value = "{{LABEL_IF:" + payload["condition"] + "|" + value + "}}"
                table.Cell(row_number, cell_number).Range.Paragraphs(1).Range.InsertBefore(value + "\r")
            elif action == "edit_label":
                target = self._find(table.Cell(row_number, cell_number).Range, payload["old"], 0)
                if target is None:
                    raise WordError("El rótulo cambió; guarde y valide el Word.")
                target.Text = payload["text"]
            elif action == "add_header":
                new_row = table.Rows.Add(table.Rows(int(payload["before_row"])))
                kind = "TABLE_HEADER_REPEAT" if payload["repeat"] else "TABLE_HEADER"
                cells = payload["cells"]
                grid_count = max(cell["c"] + cell["sp"] for cell in cells)
                if int(new_row.Cells.Count) > 1:
                    new_row.Cells(1).Merge(new_row.Cells(int(new_row.Cells.Count)))
                new_row.Cells(1).Split(1, grid_count)
                for cell in reversed(cells):
                    if cell["sp"] > 1:
                        new_row.Cells(cell["c"] + 1).Merge(new_row.Cells(cell["c"] + cell["sp"]))
                if int(new_row.Cells.Count) != len(cells):
                    raise WordError("Word no pudo formar las celdas de la fila de títulos.")
                for index, cell in enumerate(cells, 1):
                    new_row.Cells(index).Range.Text = (("{{" + kind + ":" + payload["query"] + "}}\r")
                                                       if index == 1 else "") + cell["text"]
            else:
                raise WordError("Acción de diseño desconocida.")
            document.Save()
        except WordError:
            raise
        except Exception as exc:
            raise WordError(f"Word no pudo aplicar el cambio: {exc}") from exc
        return {"saved": True}

    def edit_borders(self, path: Path, edits: list[dict[str, Any]]) -> dict[str, Any]:
        """Escribe en el Word abierto los bordes elegidos en la Vista previa (tablas fijas) y lo guarda."""

        return self._call(self._edit_borders, Path(path), edits)

    def _edit_borders(self, path: Path, edits: list[dict[str, Any]]) -> dict[str, Any]:
        document = self._open_document(path)
        if document is None:
            raise WordError("El Word se cerró; vuelva a intentar el cambio.")
        if document.ReadOnly:
            raise WordError("El Word está abierto en modo de solo lectura.")
        # wdBorderTop/Left/Bottom/Right y wdLineStyle…; el ancho va en octavos de punto (wdLineWidth…).
        sides = {"t": -1, "l": -2, "b": -3, "r": -4}
        styles = {"single": 1, "dotted": 2, "dashSmallGap": 3, "dashed": 4, "dotDash": 5, "dotDotDash": 6,
                  "double": 7, "triple": 8}
        try:
            for edit in edits:
                origin = edit["origin"]
                stories = self._stories(document, str(origin.get("part") or "body"))
                table = next((story.Tables(int(origin["table"])) for story in stories
                              if int(story.Tables.Count) >= int(origin["table"])), None)
                if table is None:
                    raise WordError("La tabla cambió desde la última validación; guarde y valide el Word.")
                line = table.Cell(int(origin["row"]), int(origin["cell"])).Borders(sides[edit["side"]])
                border = edit["border"]
                if border is None:
                    line.LineStyle = 0
                else:
                    color = str(border[1])
                    line.LineStyle = styles.get(border[2] if len(border) == 3 else "single", 1)
                    line.LineWidth = round(float(border[0]) * 8)
                    line.Color = int(color[0:2], 16) + int(color[2:4], 16) * 256 + int(color[4:6], 16) * 65536
            document.Save()
        except WordError:
            raise
        except Exception as exc:
            raise WordError(f"Word no pudo cambiar el borde: {exc}") from exc
        return {"saved": True}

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

    def cursor_zone(self, path: Path) -> dict[str, Any]:
        """Dónde está el cursor: «page» (encabezado o pie), «table» (dentro de una tabla) o «body»."""

        return self._call(self._cursor_zone, Path(path))

    def _cursor_zone(self, path: Path) -> dict[str, Any]:
        _document, selection = self._cursor(path)
        if selection.Information(WD_IN_HEADER_FOOTER):
            return {"zone": "page"}
        return {"zone": "table" if selection.Information(WD_WITHIN_TABLE) else "body"}

    def insert_pair(self, path: Path, opening: str, closing: str) -> dict[str, Any]:
        """Apertura, un párrafo vacío y el cierre ({{KEEP}} … {{KEEP_END}}); el cursor queda en el medio."""

        return self._call(self._insert_pair, Path(path), opening, closing)

    def _insert_pair(self, path: Path, opening: str, closing: str) -> dict[str, Any]:
        document, selection = self._cursor(path)
        place = selection.Range
        start = place.Start
        place.Text = f"{opening}\r\r{closing}"
        middle = start + len(opening) + 1
        document.Range(middle, middle).Select()
        _foreground(document.Windows(1), document.Application)
        return {"inserted": f"{opening} … {closing}"}

    def insert_picture(self, path: Path, picture: Path, alt: str, width_mm: float, height_mm: float,
                       wrap: str = "inline") -> dict[str, Any]:
        """Imagen en el cursor con su Texto alternativo; si hay una imagen seleccionada, solo le pone el texto.

        ``wrap``: ``inline`` (en línea con el texto), ``front`` (delante) o ``behind`` (detrás). Las
        flotantes quedan centradas en la columna y arriba de su párrafo, que es lo que el PDF admite.
        """

        return self._call(self._insert_picture, Path(path), Path(picture), alt, float(width_mm),
                          float(height_mm), wrap)

    def _insert_picture(self, path: Path, picture: Path, alt: str, width_mm: float, height_mm: float,
                        wrap: str) -> dict[str, Any]:
        document, selection = self._cursor(path)
        kind = int(selection.Type)
        if kind == WD_SELECTION_INLINE_SHAPE and int(selection.InlineShapes.Count) == 1:
            selection.InlineShapes(1).AlternativeText = alt
            _foreground(document.Windows(1), document.Application)
            return {"named": alt}
        if kind == WD_SELECTION_SHAPE and int(selection.ShapeRange.Count) == 1:
            selection.ShapeRange(1).AlternativeText = alt
            _foreground(document.Windows(1), document.Application)
            return {"named": alt}
        place = selection.Range
        place.Collapse(WD_COLLAPSE_END)
        image = document.InlineShapes.AddPicture(str(picture), False, True, place)
        image.LockAspectRatio = False
        image.Width = round(width_mm * POINTS_PER_MM, 2)
        image.Height = round(height_mm * POINTS_PER_MM, 2)
        image.LockAspectRatio = True
        image.AlternativeText = alt
        if wrap in {"front", "behind"}:
            shape = image.ConvertToShape()
            shape.WrapFormat.Type = WD_WRAP_BEHIND if wrap == "behind" else WD_WRAP_FRONT
            shape.LayoutInCell = True
            shape.RelativeHorizontalPosition = WD_RELATIVE_COLUMN
            shape.RelativeVerticalPosition = WD_RELATIVE_PARAGRAPH
            shape.Left = WD_SHAPE_CENTER
            shape.Top = 0
            shape.AlternativeText = alt
            shape.Select()
        else:
            image.Select()
        _foreground(document.Windows(1), document.Application)
        return {"inserted": alt}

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


__all__ = ["WordError", "WordLink", "arrange", "search_target", "side_by_side"]
