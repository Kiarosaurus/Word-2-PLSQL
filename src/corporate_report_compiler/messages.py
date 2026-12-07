"""Mensajes para la persona a partir de errores de Python, Windows o JSON.

Los diagnósticos no deben mostrar el texto en inglés de una excepción («Expecting
property name…», «[WinError 32]…»): estas funciones dicen qué pasó y qué hacer.
"""

from __future__ import annotations

import json
from pathlib import Path

# WinError: 5 acceso denegado, 32 archivo en uso, 33 parte bloqueada.
_LOCKED = {5, 32, 33}


def explain_oserror(exc: BaseException, path: str | Path | None = None) -> str:
    """Un error del sistema de archivos explicado, con lo que hay que hacer."""

    target = Path(getattr(exc, "filename", None) or path or "").name
    where = f"«{target}»" if target else "Un archivo del proyecto"
    if isinstance(exc, PermissionError) or getattr(exc, "winerror", None) in _LOCKED:
        return (f"{where} está abierto en otro programa (Word, el Explorador, un editor de SQL) o es de solo "
                "lectura. Ciérrelo y vuelva a intentarlo.")
    if isinstance(exc, FileNotFoundError):
        return f"No se encontró {where}."
    if isinstance(exc, UnicodeDecodeError):
        return f"{where} no es un archivo de texto UTF-8. ¿Eligió el Word en lugar del .report.json o del .sql?"
    if isinstance(exc, json.JSONDecodeError):
        return explain_json_error(exc)
    detail = getattr(exc, "strerror", None) or str(exc)
    return f"{where}: {detail}"


_JSON_HINTS = (
    ("Expecting property name enclosed in double quotes",
     "se esperaba un nombre entre comillas dobles"),
    ("Illegal trailing comma", "sobra la coma después del último elemento"),
    ("Expecting value", "se esperaba un valor"),
    ("Expecting ',' delimiter", "falta una coma entre dos elementos"),
    ("Expecting ':' delimiter", "faltan los dos puntos entre el nombre y el valor"),
    ("Unterminated string", "hay un texto sin la comilla de cierre"),
    ("Extra data", "hay texto después del final del JSON"),
    ("Invalid control character", "hay un salto de línea o tabulador dentro de un texto"),
    ("Invalid \\escape", "hay una barra invertida \\ sin duplicar (escriba \\\\)"),
)


def explain_json_error(exc: json.JSONDecodeError) -> str:
    """Un JSON mal escrito: línea, columna, qué se esperaba y las causas más comunes."""

    what = next((text for english, text in _JSON_HINTS if exc.msg.startswith(english)), exc.msg)
    return (f"Línea {exc.lineno}, columna {exc.colno}: {what}. El .report.json es JSON estricto: no admite "
            "comentarios (//) ni una coma después del último elemento, y los textos van entre comillas dobles.")


def explain_error(exc: BaseException, path: str | Path | None = None) -> str:
    """Cualquier error al leer un archivo, en español: sistema de archivos, JSON, XML, ZIP o codificación.

    Lo que no se reconoce se muestra con su texto, que puede estar en inglés, sin el nombre de la clase.
    """

    import zipfile
    from xml.etree.ElementTree import ParseError

    if isinstance(exc, (OSError, UnicodeError, json.JSONDecodeError)):
        return explain_oserror(exc, path)
    target = Path(path).name if path else ""
    where = f"«{target}»" if target else "El archivo"
    if isinstance(exc, zipfile.BadZipFile):
        return (f"{where} no es un documento .docx válido: puede estar dañado, ser un .doc antiguo o un archivo "
                "renombrado. Ábralo en Word y guárdelo como «Documento de Word (.docx)».")
    if isinstance(exc, ParseError) or type(exc).__name__ == "XMLSyntaxError":
        position = getattr(exc, "position", None) or (getattr(exc, "lineno", None), None)
        line = position[0] if position else None
        return f"{where} tiene XML dañado" + (f" (línea {line})." if line else ".")
    if isinstance(exc, KeyError):
        return f"A {where} le falta una parte obligatoria ({str(exc).strip(chr(39))})."
    return f"{where}: {exc}"


__all__ = ["explain_error", "explain_json_error", "explain_oserror"]
