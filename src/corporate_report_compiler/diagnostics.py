from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Any, Iterable, Iterator, Literal

from .diagnostic_codes import default_action


Severity = Literal["ERROR", "WARNING"]


@dataclass(frozen=True, slots=True)
class Diagnostic:
    code: str
    severity: Severity
    message: str
    location: str | None = None
    suggestion: str | None = None
    # Lugar exacto en el Word (parte, párrafo, tabla, fila, columna...): ver source_map.py.
    # No forma parte de validation.json; lo usa la interfaz para ir al lugar del error.
    origin: dict[str, Any] | None = field(default=None, compare=False, hash=False)
    # Contexto estructurado para quien corrige (por ejemplo, el disparador del RDF con sus
    # referencias resueltas): va en validation.json y la ventana lo muestra en «Ver detalle».
    detail: dict[str, Any] | None = field(default=None, compare=False, hash=False)

    def to_dict(self, *, origin: bool = False) -> dict[str, Any]:
        values = {"code": self.code, "severity": self.severity, "message": self.message,
                  "location": self.location, "suggestion": self.suggestion, "detail": self.detail}
        if origin and self.origin is not None:
            values["origin"] = dict(self.origin)
        return {key: value for key, value in values.items() if value is not None}


def _suggestion(code: str, own: str | None) -> str | None:
    """La sugerencia propia del emisor; si no trae, la acción por defecto del registro de códigos."""

    return own if own is not None else default_action(code)


_PARTS = {"header": 0, "body": 1, "footer": 2}


def _reading_order(item: Diagnostic) -> tuple:
    """Errores antes que advertencias; dentro de cada grupo, en el orden en que se leen en el Word.

    Los diagnósticos sin lugar en el Word (proyecto, SQL) van después, ordenados por código.
    """

    origin = item.origin or {}
    placed = origin.get("part") in _PARTS
    # Una fila o tabla sin párrafo propio queda después de los párrafos de su parte.
    position = tuple(origin.get(key) if isinstance(origin.get(key), int) else 10**9
                     for key in ("paragraph", "table", "row", "column")) if placed else (0, 0, 0, 0)
    return (
        0 if item.severity == "ERROR" else 1,
        0 if placed else 1,
        _PARTS.get(origin.get("part"), 3),
        *position,
        item.code,
        item.location or "",
        item.message,
    )


class Diagnostics:
    def __init__(self, *, strict: bool = True) -> None:
        self.strict = strict
        self._items: list[Diagnostic] = []
        self._seen: set[Diagnostic] = set()
        # Problemas de marcadores del Word con su párrafo exacto (copia de revisión).
        self.marker_issues: list[dict] = []
        # Marcadores escritos con nombres de Reports y el dato que resolvió el compilador (reports_names.py).
        self.reports_names: list[dict] = []
        # Nivel de un marcador estructural del cuerpo, por tabla/fila o párrafo.
        self.group_levels: dict[tuple[int | None, int, str], int] | None = None
        # Lugar del Word que se está leyendo: lo recibe cada diagnóstico que no indique el suyo.
        self.origin: dict[str, Any] | None = None

    @contextmanager
    def at(self, origin: dict[str, Any] | None) -> Iterator[None]:
        """Los diagnósticos emitidos dentro del bloque quedan ubicados en ``origin``."""

        previous = self.origin
        self.origin = origin if origin is not None else previous
        try:
            yield
        finally:
            self.origin = previous

    @property
    def items(self) -> tuple[Diagnostic, ...]:
        return tuple(self._items)

    @property
    def has_errors(self) -> bool:
        return any(item.severity == "ERROR" for item in self._items)

    @property
    def error_count(self) -> int:
        return sum(item.severity == "ERROR" for item in self._items)

    @property
    def warning_count(self) -> int:
        return sum(item.severity == "WARNING" for item in self._items)

    def error(
        self,
        code: str,
        message: str,
        *,
        location: str | None = None,
        suggestion: str | None = None,
        origin: dict[str, Any] | None = None,
    ) -> None:
        self._add(Diagnostic(code, "ERROR", message, location, _suggestion(code, suggestion),
                             origin or self.origin))

    def warning(
        self,
        code: str,
        message: str,
        *,
        location: str | None = None,
        suggestion: str | None = None,
        strict_error: bool = False,
        origin: dict[str, Any] | None = None,
        detail: dict[str, Any] | None = None,
    ) -> None:
        severity: Severity = "ERROR" if strict_error and self.strict else "WARNING"
        self._add(Diagnostic(code, severity, message, location, _suggestion(code, suggestion),
                             origin or self.origin, detail))

    def _add(self, item: Diagnostic) -> None:
        # El mismo problema en el mismo lugar se informa una vez (un marcador partido en varios
        # fragmentos del Word, una fila leída dos veces).
        if item not in self._seen:
            self._seen.add(item)
            self._items.append(item)

    def extend(self, values: Iterable[Diagnostic]) -> None:
        for value in values:
            self._add(value)

    def to_dict(self, *, origins: bool = False) -> dict[str, object]:
        """``origins``: incluye el lugar exacto en el Word de cada diagnóstico (para la interfaz)."""

        ordered = sorted(self._items, key=_reading_order)
        return {
            "valid": not self.has_errors,
            "errors": self.error_count,
            "warnings": self.warning_count,
            "diagnostics": [item.to_dict(origin=origins) for item in ordered],
        }


class CompilationError(Exception):
    """Error controlado cuya explicación ya está en Diagnostics."""
