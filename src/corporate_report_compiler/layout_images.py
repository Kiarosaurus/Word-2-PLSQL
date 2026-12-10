"""Imágenes del modo layout: el Word marca el lugar y Static Application Files pone el archivo.

Una imagen del Word se admite solo si su Texto alternativo empieza con ``static:`` y nombra un
archivo de Shared Components > Static Application Files de la aplicación APEX. Del Word se toman
el tamaño y la posición; los bytes que el Word guarda en ``word/media`` nunca se leen ni pasan al
paquete: al generar el PDF, el package lee el archivo de APEX.

Formato en la definición del layout (mm):

- en línea con el texto, un fragmento más del renglón: ``{"t": "", "img": "logo.jpg", "w": 30, "h": 12}``;
- flotante, en la lista ``"im"`` de su párrafo de anclaje: además ``"z"`` (``F`` delante del texto,
  ``B`` detrás), ``"hr"``/``"vr"`` (respecto de qué se ubica) y ``"hx"``/``"vy"`` (desplazamiento)
  o ``"ha"``/``"va"`` (alineación).
"""

from __future__ import annotations

import re
from typing import Any

WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"

EMU_PER_MM = 36000
STATIC_PREFIX = "static:"
MAX_NAME_LENGTH = 255

# Respecto de qué se mide la posición de una imagen flotante.
# C: columna (el ancho de texto del párrafo: la celda, si está en una tabla), M: margen, G: página.
# P: párrafo de anclaje (la imagen se mueve con él).
HORIZONTAL_FRAMES = {"column": "C", "margin": "M", "page": "G"}
VERTICAL_FRAMES = {"paragraph": "P", "margin": "M", "page": "G"}
HORIZONTAL_ALIGN = {"left": "L", "center": "C", "right": "R"}
VERTICAL_ALIGN = {"top": "T", "center": "C", "bottom": "B"}
TRUE_VALUES = {"1", "true", "on"}


class PictureError(ValueError):
    """La imagen del Word no se puede usar tal como está; el texto completa la frase «La imagen ...»."""


def _tag(namespace: str, name: str) -> str:
    return f"{{{namespace}}}{name}"


def _children(element: Any) -> list[Any]:
    return [child for child in element if isinstance(child.tag, str)]


def alt_text(drawing: Any) -> str:
    """Texto alternativo que Word guarda en ``wp:docPr/@descr``."""

    doc_pr = next(drawing.iter(_tag(WP, "docPr")), None)
    return (doc_pr.get("descr") or "").strip() if doc_pr is not None else ""


def _emu_mm(value: str | None, what: str) -> float:
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError):
        raise PictureError(f"no indica su {what}") from None
    return round(number / EMU_PER_MM, 2)


def _flag(element: Any, name: str) -> bool:
    return (element.get(name) or "").strip().casefold() in TRUE_VALUES


def _position(frame: Any, axis: str, frames: dict[str, str], aligns: dict[str, str],
              offset_key: str, align_key: str, frame_key: str) -> dict[str, Any]:
    label = "horizontal" if axis == "H" else "vertical"
    node = frame.find(_tag(WP, f"position{axis}"))
    if node is None:
        raise PictureError(f"no indica su posición {label}")
    relative = node.get("relativeFrom") or ""
    if relative not in frames:
        allowed = "Columna, Margen o Página" if axis == "H" else "Párrafo, Margen o Página"
        raise PictureError(
            f"tiene la posición {label} relativa a «{relative}»; en Diseño > Posición use {allowed}")
    offset = node.find(_tag(WP, "posOffset"))
    align = node.find(_tag(WP, "align"))
    if offset is not None:
        return {frame_key: frames[relative], offset_key: _emu_mm(offset.text, f"posición {label}")}
    value = (align.text or "").strip() if align is not None else ""
    if value not in aligns:
        raise PictureError(
            f"usa una posición {label} que no se admite"
            + (f" («{value}»)" if value else "")
            + "; use una posición absoluta o una alineación "
            + ("izquierda, centrada o derecha" if axis == "H" else "superior, centrada o inferior"))
    return {frame_key: frames[relative], align_key: aligns[value]}


def read_picture(drawing: Any, *, in_cell: bool = False) -> dict[str, Any]:
    """Lee una imagen de Word (``w:drawing``) y devuelve su entrada en el layout.

    ``img`` queda con el nombre tal como está escrito después de ``static:`` (puede contener
    marcadores ``{{FIELD:...}}``, que resuelve el lector del layout).
    """

    frames = _children(drawing)
    if len(frames) != 1 or frames[0].tag not in {_tag(WP, "inline"), _tag(WP, "anchor")}:
        raise PictureError("es una forma o un dibujo que no se admite; solo se admiten imágenes")
    frame = frames[0]
    data = frame.find(f"{_tag(A, 'graphic')}/{_tag(A, 'graphicData')}")
    pic = data.find(_tag(PIC, "pic")) if data is not None and data.get("uri") == PIC else None
    if pic is None:
        raise PictureError("es una forma, un gráfico o un SmartArt; solo se admiten imágenes")
    text = alt_text(drawing)
    if not text.casefold().startswith(STATIC_PREFIX):
        raise PictureError(
            "no indica su archivo: escriba en su Texto alternativo static: seguido del nombre del "
            "archivo en Shared Components > Static Application Files (por ejemplo, static:logo.jpg)")
    name = text[len(STATIC_PREFIX):].strip()
    if not name:
        raise PictureError("tiene el Texto alternativo static: sin el nombre del archivo")
    if len(name) > MAX_NAME_LENGTH or re.search(r"[\x00-\x1f\x7f]", name):
        raise PictureError("tiene un nombre de archivo demasiado largo o con saltos de línea")
    if "{{" not in name and not re.search(r"\.(?:jpe?g|png)$", name, re.IGNORECASE):
        raise PictureError("debe usar un archivo JPG o PNG de Static Application Files")
    extent = frame.find(_tag(WP, "extent"))
    if extent is None:
        raise PictureError("no indica su tamaño")
    width = _emu_mm(extent.get("cx"), "ancho")
    height = _emu_mm(extent.get("cy"), "alto")
    if width <= 0 or height <= 0:
        raise PictureError("tiene ancho o alto cero")
    xfrm = pic.find(f"{_tag(PIC, 'spPr')}/{_tag(A, 'xfrm')}")
    if xfrm is not None:
        try:
            rotated = int(xfrm.get("rot") or 0) % 21600000 != 0
        except ValueError:
            rotated = True
        if rotated or _flag(xfrm, "flipH") or _flag(xfrm, "flipV"):
            raise PictureError("está girada o volteada en Word; gire el archivo de Static Application Files")
    crop = pic.find(f"{_tag(PIC, 'blipFill')}/{_tag(A, 'srcRect')}")
    if crop is not None:
        try:
            cropped = any(int(crop.get(side) or 0) for side in ("l", "t", "r", "b"))
        except ValueError:
            cropped = True
        if cropped:
            raise PictureError("está recortada en Word; recorte el archivo de Static Application Files")

    picture: dict[str, Any] = {"img": name, "w": width, "h": height}
    if frame.tag == _tag(WP, "inline"):
        return picture

    if _flag(frame, "simplePos"):
        raise PictureError("usa una posición simple de Word; ubíquela con Diseño > Posición")
    wraps = [child.tag.rsplit("}", 1)[-1] for child in _children(frame)
             if child.tag.startswith("{" + WP + "}wrap")]
    if wraps != ["wrapNone"]:
        raise PictureError(
            "tiene un ajuste de texto que no se admite; en Opciones de diseño elija «En línea con el "
            "texto», «Delante del texto» o «Detrás del texto»")
    picture["z"] = "B" if _flag(frame, "behindDoc") else "F"
    picture.update(_position(frame, "H", HORIZONTAL_FRAMES, HORIZONTAL_ALIGN, "hx", "ha", "hr"))
    picture.update(_position(frame, "V", VERTICAL_FRAMES, VERTICAL_ALIGN, "vy", "va", "vr"))
    # En una celda, «Diseño en celda de tabla» desmarcado mide la columna fuera de la tabla.
    if in_cell and picture["hr"] == "C" and (frame.get("layoutInCell") or "1").strip().casefold() in {"0", "false", "off"}:
        picture["hr"] = "M"
    return picture
