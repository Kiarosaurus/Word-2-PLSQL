from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Any, Iterable, Iterator, Literal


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

    def to_dict(self, *, origin: bool = False) -> dict[str, Any]:
        values = {"code": self.code, "severity": self.severity, "message": self.message,
                  "location": self.location, "suggestion": self.suggestion}
        if origin and self.origin is not None:
            values["origin"] = dict(self.origin)
        return {key: value for key, value in values.items() if value is not None}


class Diagnostics:
    def __init__(self, *, strict: bool = True) -> None:
        self.strict = strict
        self._items: list[Diagnostic] = []
        # Problemas de marcadores del Word con su párrafo exacto (copia de revisión).
        self.marker_issues: list[dict] = []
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
        self._items.append(Diagnostic(code, "ERROR", message, location, suggestion, origin or self.origin))

    def warning(
        self,
        code: str,
        message: str,
        *,
        location: str | None = None,
        suggestion: str | None = None,
        strict_error: bool = False,
        origin: dict[str, Any] | None = None,
    ) -> None:
        severity: Severity = "ERROR" if strict_error and self.strict else "WARNING"
        self._items.append(Diagnostic(code, severity, message, location, suggestion, origin or self.origin))

    def extend(self, values: Iterable[Diagnostic]) -> None:
        self._items.extend(values)

    def to_dict(self, *, origins: bool = False) -> dict[str, object]:
        """``origins``: incluye el lugar exacto en el Word de cada diagnóstico (para la interfaz)."""

        ordered = sorted(
            self._items,
            key=lambda item: (
                0 if item.severity == "ERROR" else 1,
                item.code,
                item.location or "",
                item.message,
            ),
        )
        return {
            "valid": not self.has_errors,
            "errors": self.error_count,
            "warnings": self.warning_count,
            "diagnostics": [item.to_dict(origin=origins) for item in ordered],
        }


class CompilationError(Exception):
    """Error controlado cuya explicación ya está en Diagnostics."""
