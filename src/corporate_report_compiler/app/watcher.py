"""Vigilancia de los archivos del proyecto abierto y validación en segundo plano.

Word guarda en varios pasos (archivo temporal, renombre), así que un cambio se avisa
recién cuando el archivo deja de cambiar durante ``settle`` revisiones seguidas y se
puede leer. Nada de esto conoce el compilador: recibe qué vigilar y a quién avisar.
"""

from __future__ import annotations

import logging
from pathlib import Path
import threading
from typing import Callable

Signature = tuple[int, int] | None          # (mtime_ns, tamaño); None si no existe o no se puede leer
log = logging.getLogger(__name__)


def signature(path: Path) -> Signature:
    try:
        stat = path.stat()
        with path.open("rb"):               # mientras Word guarda, el archivo puede no poder abrirse
            pass
        return stat.st_mtime_ns, stat.st_size
    except OSError:
        return None


class FileWatcher:
    """Revisa los archivos cada ``interval`` segundos y avisa los que cambiaron, ya estables."""

    def __init__(self, files: Callable[[], list[Path]], on_change: Callable[[list[Path]], None], *,
                 interval: float = 0.7, settle: int = 2) -> None:
        self._files = files
        self._on_change = on_change
        self.interval = interval
        self.settle = max(1, settle)
        self._baseline = self.snapshot()
        self._pending: dict[Path, Signature] | None = None
        self._seen = 0
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()

    def snapshot(self) -> dict[Path, Signature]:
        return {Path(path): signature(Path(path)) for path in self._files()}

    def rebase(self) -> None:
        """Acepta el estado actual sin avisar (por ejemplo, después de guardar desde la ventana)."""

        with self._lock:
            self._baseline = self.snapshot()
            self._pending, self._seen = None, 0

    def accept_saved(self, path: Path, saved: Signature) -> None:
        """Acepta el guardado propio de un archivo sin ocultar cambios en otros."""

        with self._lock:
            if path in self._baseline and saved is not None:
                self._baseline[path] = saved

    def check(self) -> list[Path]:
        """Una revisión. Devuelve (y avisa) los archivos cambiados que ya están estables."""

        with self._lock:
            current = self.snapshot()
            if current == self._baseline:
                self._pending, self._seen = None, 0
                return []
            if any(value is None for path, value in current.items() if self._baseline.get(path) is not None):
                self._pending, self._seen = None, 0          # se está escribiendo: esperar
                return []
            if current != self._pending:
                self._pending, self._seen = current, 1
            else:
                self._seen += 1
            if self._seen < self.settle:
                return []
            changed = sorted(path for path in set(current) | set(self._baseline)
                             if current.get(path) != self._baseline.get(path))
            self._baseline, self._pending, self._seen = current, None, 0
        if changed:
            self._on_change(changed)
        return changed

    def start(self) -> None:
        if self._thread is not None:
            return
        self._thread = threading.Thread(target=self._run, name="vigilancia", daemon=True)
        self._thread.start()

    def _run(self) -> None:
        while not self._stop.wait(self.interval):
            try:
                self.check()
            except Exception:  # pragma: no cover - la vigilancia nunca debe detener la ventana
                log.exception("Falló la vigilancia de archivos")

    def stop(self) -> None:
        self._stop.set()
        if self._thread is not None and self._thread is not threading.current_thread():
            self._thread.join(timeout=2)
        self._thread = None


class Coalescer:
    """Ejecuta una tarea en un hilo; los pedidos que llegan mientras corre se juntan en una sola repetición."""

    def __init__(self, task: Callable[[], object], done: Callable[[object], None],
                 started: Callable[[], None] | None = None, lock: threading.Lock | None = None) -> None:
        self._task, self._done, self._started = task, done, started
        self.lock = lock or threading.Lock()          # compartido con otras tareas que no deben solaparse
        self._state = threading.Lock()
        self._running = False
        self._again = False

    def request(self) -> None:
        with self._state:
            if self._running:
                self._again = True
                return
            self._running = True
        threading.Thread(target=self._loop, name="validacion", daemon=True).start()

    def _loop(self) -> None:
        while True:
            if self._started is not None:
                self._started()
            try:
                with self.lock:
                    outcome = self._task()
            except Exception as exc:  # el error se informa a la ventana como resultado
                outcome = exc
            with self._state:
                again, self._again = self._again, False
                if not again:
                    self._running = False
            if not again:
                self._done(outcome)
                return

    @property
    def running(self) -> bool:
        with self._state:
            return self._running
