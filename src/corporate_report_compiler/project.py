"""Archivo de proyecto: lectura del JSON, rutas confinadas a la carpeta y lectura del SQL.

Lo comparten el modo layout (``layout_compiler``), la carga del Word (``workspace``) y la ventana.
"""

from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any

from .diagnostics import Diagnostics
from .messages import explain_error, explain_oserror
from .sql_reader import validate_sql


ITEM_PATTERN = re.compile(r"^P(?:0|[1-9][0-9]*)_[A-Z][A-Z0-9_]{0,119}$")
# Nombres que APEX reserva para valores de contexto. Como bind lógico tomarían
# el valor de un Page Item modificable y no el del contexto autenticado.
RESERVED_BIND_NAMES = {
    "APP_USER", "APP_ID", "APP_PAGE_ID", "APP_SESSION", "APP_ALIAS",
    "APP_PAGE_ALIAS", "APP_BUILDER_SESSION", "SESSION", "REQUEST", "DEBUG",
    "WORKSPACE_ID", "APP_REQUEST_DATA_HASH", "APP_SESSION_VISIBLE",
}


_SKELETON = re.compile(r"\bfrom\s+tabla_origen\b", re.IGNORECASE)


def skeleton_sql(sql: str | None) -> bool:
    """El SQL todavía es el esqueleto que crea la carga del Word («from tabla_origen»), sin comentarios."""

    if not sql:
        return False
    without_comments = re.sub(r"--[^\n]*|/\*.*?\*/", " ", sql, flags=re.DOTALL)
    return bool(_SKELETON.search(without_comments))


SKELETON_HINT = ("Pegue el SELECT de la consulta original (o escriba el real) y conserve como alias las columnas "
                 "que usa el Word.")


def _reject_json_constant(value: str) -> None:
    raise ValueError(f"Constante JSON no permitida: {value}")


def _reject_duplicate_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"Clave JSON duplicada: {key!r}")
        result[key] = value
    return result



def _load_json(path: Path, diagnostics: Diagnostics) -> dict[str, Any] | None:
    if not path.is_file():
        diagnostics.error("PROJECT-001", "No existe el archivo de proyecto.", location=str(path))
        return None
    try:
        with path.open("r", encoding="utf-8-sig") as stream:
            value = json.load(
                stream,
                parse_constant=_reject_json_constant,
                object_pairs_hook=_reject_duplicate_keys,
            )
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        diagnostics.error("PROJECT-002", f"No se pudo leer el proyecto JSON. {explain_oserror(exc, path)}",
                          location=str(path),
                          suggestion=None if isinstance(exc, (OSError, UnicodeError)) else
                          "Quite los comentarios // y las comas después del último elemento.")
        return None
    except (ValueError, RecursionError) as exc:
        diagnostics.error("PROJECT-002", f"No se pudo leer el proyecto JSON: {exc}", location=str(path))
        return None
    if not isinstance(value, dict):
        diagnostics.error("PROJECT-003", "La raíz del proyecto debe ser un objeto JSON.", location=str(path))
        return None
    return value


GENERATED_DIRNAME = "generado"


def project_root(project_path: Path) -> Path:
    """Carpeta que confina las rutas del proyecto.

    En la organización por proyectos el ``.report.json`` vive en
    ``<proyecto>/generado/`` y la plantilla en ``<proyecto>/``; la raíz es
    entonces la carpeta del proyecto. En cualquier otro caso, la carpeta del
    propio ``.report.json``.
    """

    parent = Path(project_path).parent
    return parent.parent if parent.name.casefold() == GENERATED_DIRNAME else parent


def _safe_relative_file(
    base: Path,
    value: object,
    *,
    label: str,
    diagnostics: Diagnostics,
    root: Path | None = None,
) -> Path | None:
    if not isinstance(value, str) or not value.strip():
        diagnostics.error("PROJECT-004", f"Falta {label}.")
        return None
    candidate = (base / value).resolve()
    try:
        candidate.relative_to((root or base).resolve())
    except ValueError:
        diagnostics.error(
            "PROJECT-005",
            f"{label} debe estar dentro de la carpeta del proyecto.",
            location=value,
        )
        return None
    if not candidate.is_file():
        diagnostics.error("PROJECT-006", f"No existe {label}: {value}.", location=value)
        return None
    return candidate


def project_template(path: Path, diagnostics: Diagnostics) -> Path | None:
    """La plantilla .docx que indica el proyecto ('template'), confinada a su carpeta."""

    raw = _load_json(path, diagnostics)
    if raw is None:
        return None
    return _safe_relative_file(path.parent, raw.get("template"), label="la plantilla",
                               diagnostics=diagnostics, root=project_root(path))


def read_sql(path: Path, diagnostics: Diagnostics) -> tuple[str, tuple[str, ...]]:
    try:
        sql = path.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeError) as exc:
        diagnostics.error("FILE-020", f"No se pudo leer la consulta SQL. {explain_error(exc, path)}", location=str(path))
        return "", ()
    sql = sql.strip()
    return sql, validate_sql(sql, diagnostics)
