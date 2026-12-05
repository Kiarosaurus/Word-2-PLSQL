"""Nombre de la carpeta de un proyecto: ``P<página> - <código> - <descripción>``.

El código es el nombre del reporte (``PSR308Y``): el del Word (``PSR308Y.docx``) y el de los archivos
de ``generado/``, y no cambia. La página (la de los Page Items en APEX) y la descripción solo están en
el nombre de la carpeta, para reconocer el reporte en la lista; los dos son opcionales::

    P39 - PSR308Y - SITUACIÓN DE SALDOS DE PRÉSTAMOS GARANTIZADOS POR
    P39 - PSR308Y
    PSR308Y - SITUACIÓN DE SALDOS DE PRÉSTAMOS GARANTIZADOS POR
    PSR308Y

Compilar no usa el nombre de la carpeta: renombrarla no cambia nada de lo generado.
"""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import re

SEPARATOR = " - "
DESCRIPTION_LIMIT = 80                       # la ruta completa (con .versiones/...) debe caber en Windows
_PAGE = re.compile(r"P([1-9][0-9]{0,5}|XX)", re.IGNORECASE)
_FORBIDDEN = re.compile(r'[<>:"/\\|?*\x00-\x1f]')       # no van en un nombre de carpeta de Windows
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{n}" for n in range(1, 10)), *(f"LPT{n}" for n in range(1, 10))}


class ProjectNameError(ValueError):
    """El nombre pedido no sirve para la carpeta; el mensaje es para la persona."""


@dataclass(frozen=True, slots=True)
class FolderName:
    code: str
    page: str | None = None                  # "39"; None si la carpeta no la dice
    description: str = ""

    @property
    def text(self) -> str:
        return folder_name(self.code, self.page, self.description)


def clean_description(text: str | None) -> str:
    """La descripción como puede ir en el nombre de una carpeta (sin \\ / : * ? " < > |)."""

    text = _FORBIDDEN.sub(" ", str(text or ""))
    text = " ".join(text.split())
    text = text[:DESCRIPTION_LIMIT].rstrip(" .-")
    return text


def page_part(page: str | None) -> str | None:
    """La página para el nombre ("39"), o None si no es un número de página de APEX."""

    page = str(page or "").strip().upper().removeprefix("P")
    return page if re.fullmatch(r"[1-9][0-9]{0,5}", page) else None


def folder_name(code: str, page: str | None = None, description: str | None = "") -> str:
    parts = []
    if page_part(page):
        parts.append(f"P{page_part(page)}")
    parts.append(code)
    description = clean_description(description)
    if description:
        parts.append(description)
    return SEPARATOR.join(parts)


def parse_folder(name: str, code: str) -> FolderName | None:
    """Página y descripción de una carpeta del reporte ``code``; None si la carpeta no sigue el formato.

    Se parte del código conocido (el del Word), así un código con espacios o guiones no se confunde.
    """

    rest, page = name, None
    head, separator, tail = name.partition(SEPARATOR)
    if separator and _PAGE.fullmatch(head) and (tail.casefold() == code.casefold()
                                                  or tail.casefold().startswith((code + SEPARATOR).casefold())):
        page, rest = head[1:].upper(), tail
    if rest.casefold() == code.casefold():
        return FolderName(code, page if page != "XX" else None, "")
    if rest.casefold().startswith((code + SEPARATOR).casefold()):
        return FolderName(code, page if page != "XX" else None, rest[len(code) + len(SEPARATOR):].strip())
    return None


def is_folder_of(name: str, code: str) -> bool:
    return parse_folder(name, code) is not None


def find_folder(root: Path, code: str) -> Path:
    """La carpeta del reporte ``code`` en ``root`` (con o sin página y descripción); si no hay, ``root/code``.

    Si hay más de una, se prefiere la que ya tiene el proyecto (``generado/<código>.report.json``).
    """

    root = Path(root)
    exact = root / code
    candidates = []
    try:
        entries = sorted(root.iterdir())
    except OSError:
        entries = []
    for entry in entries:
        if entry.is_dir() and is_folder_of(entry.name, code):
            candidates.append(entry)
    if not candidates:
        return exact
    with_project = [entry for entry in candidates
                    if (entry / "generado" / f"{code}.report.json").exists() or (entry / f"{code}.docx").exists()]
    pool = with_project or candidates
    return exact if exact in pool else pool[0]


def check_folder_name(name: str) -> None:
    if not name or name != name.strip() or name.endswith("."):
        raise ProjectNameError(f"«{name}» no sirve como nombre de carpeta.")
    if name.split(".")[0].upper() in _RESERVED or _FORBIDDEN.search(name):
        raise ProjectNameError(f"«{name}» no sirve como nombre de carpeta en Windows.")


def rename_folder(folder: Path, name: str) -> Path:
    """Renombra la carpeta del proyecto (en la misma carpeta de arriba) y devuelve la nueva ruta."""

    folder = Path(folder)
    check_folder_name(name)
    target = folder.with_name(name)
    if target == folder:
        return folder
    if target.exists() and not _same(target, folder):
        raise ProjectNameError(f"Ya existe otra carpeta «{name}». Use otra descripción.")
    try:
        folder.rename(target)
    except OSError as exc:
        raise ProjectNameError(
            f"No se pudo renombrar la carpeta: algún archivo del proyecto está abierto (el Word, el Explorador "
            f"en esa carpeta, un editor de SQL). Ciérrelo y vuelva a intentarlo. ({exc.strerror or exc})") from exc
    return target


def _same(first: Path, second: Path) -> bool:
    try:
        return os.path.samefile(first, second)
    except OSError:
        return False


__all__ = ["DESCRIPTION_LIMIT", "FolderName", "ProjectNameError", "SEPARATOR", "check_folder_name",
           "clean_description", "find_folder", "folder_name", "is_folder_of", "page_part", "parse_folder",
           "rename_folder"]
