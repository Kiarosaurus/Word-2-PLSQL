"""Arma docs/PROMPT_IA_NUEVO_REPORTE.txt a partir de docs/PROMPT_IA_PLANTILLA.txt.

Las reglas de los marcadores, la traducción de las indicaciones del usuario y las funciones del
script de referencia son las mismas en ambos prompts: se copian del prompt de plantillas (la única
fuente) en los lugares @@...@@ de tools/doc_sources/PROMPT_NUEVO_REPORTE.base.txt. Así, al cambiar
una regla en un prompt, el otro no queda atrasado. Los tests comprueban que el archivo esté al día.

Uso:  python tools/build_prompts.py
"""

from __future__ import annotations

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
PLANTILLA = ROOT / "docs" / "PROMPT_IA_PLANTILLA.txt"
BASE = ROOT / "tools" / "doc_sources" / "PROMPT_NUEVO_REPORTE.base.txt"
NUEVO = ROOT / "docs" / "PROMPT_IA_NUEVO_REPORTE.txt"

SECTION_RULE = "-" * 69

# Lugar -> (desde, hasta): el texto de PROMPT_IA_PLANTILLA.txt desde «desde» (incluido) hasta «hasta» (excluido).
CHUNKS = {
    "ZONAS": ("Página y zonas:\n", "Marcadores de datos (imprimen un valor; SIEMPRE con nombre):"),
    "INTEGRADOS": ("Marcadores integrados (van completos", "\n" + SECTION_RULE + "\n2. CÓMO TRADUCIR"),
    "INDICACIONES": ('- "Los títulos de columna se repiten', "\n\n- Si una indicación no tiene"),
    "AYUDAS": ('"""Genera una plantilla Word', "# ------------------------------------------------------------ DISEÑO"),
}


def _read(path: Path) -> str:
    return path.read_bytes().decode("utf-8").replace("\r\n", "\n")


def chunk(source: str, start: str, end: str) -> str:
    begin = source.find(start)
    if begin < 0:
        raise ValueError(f"No se encontró en el prompt de plantillas: {start!r}")
    finish = source.find(end, begin)
    if finish < 0:
        raise ValueError(f"No se encontró en el prompt de plantillas: {end!r}")
    return source[begin:finish].rstrip("\n")


def build() -> str:
    """El texto del prompt de reporte nuevo (con saltos de línea de Windows, como el de plantillas)."""

    source = _read(PLANTILLA)
    text = _read(BASE)
    for name, (start, end) in CHUNKS.items():
        placeholder = f"@@{name}@@"
        if text.count(placeholder) != 1:
            raise ValueError(f"{BASE.name} debe tener una vez {placeholder}")
        text = text.replace(placeholder, chunk(source, start, end))
    if "@@" in text:
        raise ValueError("Quedó un @@...@@ sin reemplazar")
    return text.replace("\n", "\r\n")


def main() -> int:
    content = build()
    NUEVO.write_bytes(content.encode("utf-8"))
    print(f"Generado: {NUEVO.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
