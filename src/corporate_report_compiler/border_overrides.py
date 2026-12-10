"""Bordes ajustados desde la Vista previa (modo «Bordes»).

En las tablas de datos, la línea entre dos filas que se repiten no existe en el Word: la persona
la elige en la Vista previa y el ajuste se guarda en el ``.report.json`` como ``border_overrides``.
El compilador lo aplica al layout leído del Word, así que llega igual a la Vista previa y al PDF
de APEX (el motor usa los mismos bordes ``[ancho, color(, estilo)]`` de siempre).

Cada ajuste apunta a una celda del Word con su origen (``source_map.py``) y el texto que tenía::

    {"cell": {"part": "body", "table": 2, "row": 4, "cell": 1, "paragraph": 57, "text": "{{SUM:...}}"},
     "t": [0.5, "808080"], "b": null}

Un lado con ``null`` va sin línea (transparente); un lado ausente queda como en el Word. Sin
``border_overrides`` el layout es exactamente el del Word. Las tablas fijas no usan esto: sus
bordes se escriben en el propio Word (``app/preview_edit.py``).
"""

from __future__ import annotations

import re
from typing import Any

SIDES = ("t", "b", "l", "r")
OPPOSITE = {"t": "b", "b": "t", "l": "r", "r": "l"}
# Los anchos que Word ofrece (y admite por automatización), en puntos.
WIDTHS = (0.25, 0.5, 0.75, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0)
STYLES = ("single", "dotted", "dashed", "dashSmallGap", "dotDash", "dotDotDash", "double", "triple")
CELL_KEYS = ("part", "table", "row", "cell", "paragraph", "text")


def normalize_border(value: Any) -> list[Any] | None:
    """``[ancho, "RRGGBB", estilo?]`` válido, en la forma del layout; ValueError si no lo es."""

    if not isinstance(value, list) or len(value) not in (2, 3):
        raise ValueError("un borde es [ancho, color] o [ancho, color, estilo]")
    width, color = value[0], value[1]
    style = value[2] if len(value) == 3 else "single"
    if isinstance(width, bool) or not isinstance(width, (int, float)) or float(width) not in WIDTHS:
        raise ValueError(f"ancho de borde no admitido: {width!r}")
    if not isinstance(color, str) or not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
        raise ValueError(f"color de borde inválido: {color!r}")
    if style not in STYLES:
        raise ValueError(f"estilo de borde no admitido: {style!r}")
    return [float(width), color.upper()] + ([] if style == "single" else [style])


def cell_key(origin: dict[str, Any]) -> dict[str, Any]:
    """Lo que identifica una celda del Word en un ajuste (su origen, sin la columna)."""

    return {key: origin[key] for key in CELL_KEYS if key in origin}


def same_cell(origin: dict[str, Any], key: dict[str, Any]) -> bool:
    """La celda del ajuste es esta: mismo texto y, o el mismo párrafo, o la misma tabla, fila y celda.

    Así sobrevive a un párrafo agregado antes de la tabla o a una tabla agregada antes, pero no a
    una celda que cambió de texto (el ajuste queda sin aplicar y se avisa).
    """

    if origin.get("part") != key.get("part") or origin.get("text", "") != key.get("text", ""):
        return False
    if "paragraph" in key and origin.get("paragraph") == key["paragraph"]:
        return True
    return all(origin.get(name) == key.get(name) for name in ("table", "row", "cell")) and "table" in key


def parse(raw: Any, warn: Any = None) -> list[dict[str, Any]]:
    """Ajustes válidos de ``border_overrides``; ``warn(mensaje)`` recibe los que se descartan."""

    if raw is None:
        return []
    if not isinstance(raw, list):
        if warn:
            warn("'border_overrides' debe ser una lista de ajustes por celda.")
        return []
    result = []
    for index, entry in enumerate(raw, 1):
        try:
            if not isinstance(entry, dict) or not isinstance(entry.get("cell"), dict):
                raise ValueError("falta la celda del Word")
            cell = entry["cell"]
            if cell.get("part") not in {"body", "header", "footer"} or not (
                    isinstance(cell.get("paragraph"), int) or isinstance(cell.get("table"), int)):
                raise ValueError("la celda del Word no tiene ubicación")
            sides = {}
            for side in SIDES:
                if side in entry:
                    sides[side] = None if entry[side] is None else normalize_border(entry[side])
            unknown = set(entry) - {"cell", *SIDES}
            if unknown:
                raise ValueError(f"propiedades desconocidas: {', '.join(sorted(unknown))}")
            if sides:
                result.append({"cell": cell_key(cell), **sides})
        except ValueError as exc:
            if warn:
                warn(f"El ajuste de bordes n.º {index} no se aplica: {exc}.")
    return result


def is_cell(node: Any) -> bool:
    return isinstance(node, dict) and "ps" in node and "sp" in node and "c" in node


def apply(entries: list[dict[str, Any]], origins: dict[int, tuple[dict[str, Any], dict[str, Any]]],
          warn: Any = None) -> int:
    """Aplica los ajustes a las celdas leídas del Word (``LayoutTemplate.origins``).

    Devuelve cuántos ajustes encontraron su celda; ``warn(mensaje, origen)`` recibe los que no.
    Una celda copiada al leer (por ejemplo, la de un cierre partido) recibe el mismo ajuste.
    """

    cells = [(node, origin) for node, origin in origins.values() if is_cell(node) and origin.get("cell")]
    found = 0
    for entry in entries:
        targets = [node for node, origin in cells if same_cell(origin, entry["cell"])]
        if not targets:
            if warn:
                text = entry["cell"].get("text") or "vacía"
                warn(f"Un ajuste de bordes de la Vista previa ya no encuentra su celda del Word ({text}): "
                     "la celda cambió de texto o de lugar.", entry["cell"])
            continue
        found += 1
        for node in targets:
            borders = dict(node.get("b") or {})
            for side in SIDES:
                if side in entry:
                    if entry[side] is None:
                        borders.pop(side, None)
                    else:
                        borders[side] = list(entry[side])
            node["b"] = borders
    return found


def merge(entries: list[dict[str, Any]], origin: dict[str, Any], side: str, border: Any) -> None:
    """Escribe en ``entries`` el lado de una celda: un borde, None (sin línea) o "word" (quitar el ajuste)."""

    key = cell_key(origin)
    entry = next((item for item in entries if same_cell(origin, item["cell"])), None)
    if entry is None:
        if border == "word":
            return
        entry = {"cell": key}
        entries.append(entry)
    else:
        entry["cell"] = key                       # la ubicación de hoy, por si la celda se movió
    if border == "word":
        entry.pop(side, None)
    else:
        entry[side] = border
    if not any(side in entry for side in SIDES):
        entries.remove(entry)


def in_data_table(layout: dict[str, Any], path: str) -> bool:
    """La ruta del layout (``/body/3/bd/cs/1``) está dentro de una tabla de datos."""

    node: Any = layout
    for part in path.strip("/").split("/"):
        try:
            node = node[int(part)] if isinstance(node, list) else node[part]
        except (KeyError, IndexError, ValueError, TypeError):
            return False
        if isinstance(node, dict) and node.get("k") == "D":
            return True
    return False


def overridden_paths(entries: list[dict[str, Any]], source_map: dict[str, dict[str, Any]]) -> dict[str, list[str]]:
    """Ruta de cada celda ajustada -> sus lados ajustados (para marcarlas en la Vista previa)."""

    result: dict[str, list[str]] = {}
    for path, origin in source_map.items():
        if not origin.get("cell") or "/cs/" not in path or path.rsplit("/", 2)[-2] != "cs":
            continue
        for entry in entries:
            if same_cell(origin, entry["cell"]):
                result.setdefault(path, [])
                result[path] = sorted(set(result[path]) | {side for side in SIDES if side in entry})
    return result
