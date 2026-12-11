"""Catálogo local de imágenes de APEX: copias de los archivos de Static Application Files.

Sirven solo para ver: en el Word (la imagen que marca el lugar) y en la Vista previa. El PDF
siempre usa el archivo de APEX con el mismo nombre; estas copias nunca pasan al paquete.

Se guardan en ``<proyectos>/.imagenes/``: cada archivo con un nombre interno y ``catalogo.json``
con el nombre exacto que tiene en APEX (con espacios, mayúsculas y carpetas, como
``icons/app-icon-512.png``).
"""

from __future__ import annotations

import base64
from datetime import datetime
import json
import os
from pathlib import Path
import shutil
import tempfile
import uuid
from typing import Any

from ..layout_images import image_pixels, name_problem

FOLDER = ".imagenes"
INDEX = "catalogo.json"
MAX_BYTES = 10 * 1024 * 1024
MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png"}


class CatalogError(ValueError):
    """Pedido que el catálogo no puede cumplir; el texto se muestra tal cual."""


def _extension(name: str) -> str:
    return os.path.splitext(name)[1].lower()


class ImageCatalog:
    def __init__(self, root: Path) -> None:
        self.folder = Path(root) / FOLDER

    # ------------------------------------------------------------ índice
    def _read(self) -> list[dict[str, Any]]:
        try:
            data = json.loads((self.folder / INDEX).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return []
        entries = data.get("images") if isinstance(data, dict) else None
        return [entry for entry in entries or [] if isinstance(entry, dict)
                and isinstance(entry.get("name"), str) and isinstance(entry.get("file"), str)
                and (self.folder / entry["file"]).is_file()]

    def _write(self, entries: list[dict[str, Any]]) -> None:
        self.folder.mkdir(parents=True, exist_ok=True)
        entries = sorted(entries, key=lambda entry: entry["name"].casefold())
        handle, temporary = tempfile.mkstemp(prefix=".catalogo-", suffix=".json", dir=self.folder)
        with os.fdopen(handle, "w", encoding="utf-8") as stream:
            json.dump({"images": entries}, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
        os.replace(temporary, self.folder / INDEX)

    def _find(self, entries: list[dict[str, Any]], name: str) -> dict[str, Any] | None:
        return next((entry for entry in entries if entry["name"] == name), None)

    # ------------------------------------------------------------ consultas
    def path(self, name: str) -> Path | None:
        """La copia local del archivo de APEX ``name`` (el nombre exacto), o None."""

        entry = self._find(self._read(), str(name or ""))
        return self.folder / entry["file"] if entry else None

    def entries(self, *, previews: bool = True) -> list[dict[str, Any]]:
        result = []
        for entry in self._read():
            path = self.folder / entry["file"]
            try:
                width, height = image_pixels(path)
                stat = path.stat()
            except (OSError, ValueError):
                continue
            item = {"name": entry["name"], "path": str(path), "pixels": [width, height], "bytes": stat.st_size,
                    "changed": str(stat.st_mtime_ns), "added": entry.get("added", "")}
            if previews:
                item["url"] = self.data_url(path)
            result.append(item)
        return result

    @staticmethod
    def data_url(path: Path) -> str:
        return f"data:{MIME.get(_extension(path.name), 'image/png')};base64," + base64.b64encode(path.read_bytes()).decode("ascii")

    def urls(self, names: set[str]) -> dict[str, str]:
        """Imagen de cada nombre que está en el catálogo (para la Vista previa)."""

        found = {}
        for entry in self._read():
            if entry["name"] in names:
                try:
                    found[entry["name"]] = self.data_url(self.folder / entry["file"])
                except OSError:
                    continue
        return found

    # ------------------------------------------------------------ cambios
    @staticmethod
    def check_name(name: str) -> str:
        name = str(name or "").strip()
        if "{{" in name:
            raise CatalogError("En el catálogo va el nombre exacto de un archivo de APEX, sin marcadores {{…}}.")
        problem = name_problem(name)
        if problem:
            raise CatalogError(problem)
        return name

    @staticmethod
    def _check_source(source: Path) -> None:
        if not source.is_file():
            raise CatalogError(f"No se encuentra {source.name}.")
        if _extension(source.name) not in MIME:
            raise CatalogError(f"{source.name} no es JPG ni PNG.")
        if source.stat().st_size > MAX_BYTES:
            raise CatalogError(f"{source.name} pesa más de 10 MB.")
        try:
            image_pixels(source)
        except (OSError, ValueError):
            raise CatalogError(f"{source.name} no es un JPG o PNG que se pueda leer.") from None

    def _store(self, source: Path, name: str) -> str:
        self.folder.mkdir(parents=True, exist_ok=True)
        file = f"{uuid.uuid4().hex[:12]}{_extension(name) if _extension(name) in MIME else _extension(source.name)}"
        shutil.copyfile(source, self.folder / file)
        return file

    def _drop(self, file: str) -> None:
        try:
            (self.folder / file).unlink()
        except OSError:
            pass

    def add(self, source: Path, name: str | None = None, *, replace: bool = False) -> dict[str, Any]:
        """Agrega la copia de ``source`` como ``name`` (por omisión, su nombre de archivo)."""

        source = Path(source)
        self._check_source(source)
        name = self.check_name(name if name is not None else source.name)
        if _extension(name) != _extension(source.name) and {_extension(name), _extension(source.name)} != {".jpg", ".jpeg"}:
            raise CatalogError(f"{name} y {source.name} no son del mismo tipo (JPG o PNG).")
        entries = self._read()
        same = [entry for entry in entries if entry["name"].casefold() == name.casefold()]
        if same and not replace:
            return {"exists": same[0]["name"]}
        file = self._store(source, name)
        for entry in same:
            entries.remove(entry)
            self._drop(entry["file"])
        entries.append({"name": name, "file": file, "added": datetime.now().isoformat(timespec="seconds")})
        self._write(entries)
        return {"added": name}

    def replace(self, name: str, source: Path) -> dict[str, Any]:
        """Cambia la imagen de ``name`` por otra copia; el nombre de APEX se queda."""

        entries = self._read()
        entry = self._find(entries, name)
        if entry is None:
            raise CatalogError(f"{name} ya no está en el catálogo.")
        source = Path(source)
        self._check_source(source)
        if {_extension(name), _extension(source.name)} - {".jpg", ".jpeg"} and _extension(name) != _extension(source.name):
            raise CatalogError(f"{name} es {_extension(name)[1:].upper()}: elija un archivo del mismo tipo.")
        old = entry["file"]
        entry["file"] = self._store(source, name)
        self._write(entries)
        self._drop(old)
        return {"replaced": name}

    def rename(self, name: str, new_name: str) -> dict[str, Any]:
        entries = self._read()
        entry = self._find(entries, name)
        if entry is None:
            raise CatalogError(f"{name} ya no está en el catálogo.")
        new_name = self.check_name(new_name)
        if _extension(new_name) != _extension(name) and {_extension(new_name), _extension(name)} != {".jpg", ".jpeg"}:
            raise CatalogError(f"Mantenga el tipo del archivo: {name} es {_extension(name)[1:].upper()}.")
        if any(other is not entry and other["name"].casefold() == new_name.casefold() for other in entries):
            raise CatalogError(f"Ya hay una imagen llamada {new_name} en el catálogo.")
        entry["name"] = new_name
        self._write(entries)
        return {"renamed": new_name}

    def delete(self, name: str) -> dict[str, Any]:
        entries = self._read()
        entry = self._find(entries, name)
        if entry is None:
            return {"deleted": None}
        entries.remove(entry)
        self._write(entries)
        self._drop(entry["file"])
        return {"deleted": name}


__all__ = ["CatalogError", "ImageCatalog"]
