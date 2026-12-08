"""Auxiliares de lectura del Word que usa ``layout_reader``: fuentes, estilos efectivos y contenido prohibido."""

from __future__ import annotations

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .diagnostics import Diagnostics


FONT_MAP = {
    "arial": "HELVETICA",
    "aptos": "HELVETICA",
    "aptos display": "HELVETICA",
    "aptos narrow": "HELVETICA",
    "calibri": "HELVETICA",
    "helvetica": "HELVETICA",
    "liberation sans": "HELVETICA",
    "times new roman": "TIMES",
    "cambria": "TIMES",
    "georgia": "TIMES",
    "liberation serif": "TIMES",
    "courier new": "COURIER",
    "consolas": "COURIER",
    "liberation mono": "COURIER",
}

PROHIBITED_TAGS = {
    "drawing": "imagen, forma o gráfico",
    "pict": "imagen o forma heredada",
    "object": "objeto OLE",
    "altChunk": "contenido externo insertado",
    "fldChar": "campo de Word",
    "instrText": "instrucción de campo de Word",
    "fldSimple": "campo simple de Word",
    "sdt": "control de contenido de Word",
    "ins": "cambio controlado pendiente",
    "del": "cambio controlado pendiente",
    "moveFrom": "cambio controlado pendiente",
    "moveTo": "cambio controlado pendiente",
    "txbxContent": "cuadro de texto",
    # Envoltorios cuyo texto Word muestra pero python-docx no expone en
    # ``Paragraph.text``: aceptarlos haría que la salida difiera del diseño.
    "smartTag": "etiqueta inteligente de Word",
    "customXml": "XML personalizado en línea",
    "dir": "bloque de dirección de texto",
    "bdo": "bloque de dirección de texto",
    "ruby": "texto ruby",
    # Revisiones de formato pendientes.
    "rPrChange": "cambio controlado pendiente",
    "pPrChange": "cambio controlado pendiente",
    "sectPrChange": "cambio controlado pendiente",
    "tblPrChange": "cambio controlado pendiente",
    "tblPrExChange": "cambio controlado pendiente",
    "trPrChange": "cambio controlado pendiente",
    "tcPrChange": "cambio controlado pendiente",
    "tblGridChange": "cambio controlado pendiente",
    "numberingChange": "cambio controlado pendiente",
    "cellIns": "cambio controlado pendiente",
    "cellDel": "cambio controlado pendiente",
    "cellMerge": "cambio controlado pendiente",
    "moveFromRangeStart": "cambio controlado pendiente",
    "moveToRangeStart": "cambio controlado pendiente",
    # Notas y comentarios.
    "footnoteReference": "nota al pie",
    "endnoteReference": "nota al final",
    "commentReference": "comentario",
    "commentRangeStart": "comentario",
    "commentRangeEnd": "comentario",
    # Texto oculto: Word no lo muestra, pero llegaría al reporte APEX.
    "vanish": "texto oculto",
    "specVanish": "texto oculto",
    "webHidden": "texto oculto",
    # Contenido visible en Word que python-docx no incluye en el texto.
    "sym": "símbolo insertado",
    "pgNum": "número de página de Word",
    "subDoc": "subdocumento",
}
HIDDEN_TEXT_TAGS = {"vanish", "specVanish", "webHidden"}
FALSE_VALUES = {"0", "false", "off"}
MC_ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
MATH_NAMESPACE = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
MARKERS = {
    qn("w:bookmarkStart"),
    qn("w:bookmarkEnd"),
    qn("w:proofErr"),
    qn("w:permStart"),
    qn("w:permEnd"),
}


def _effective_font_name(run: Run, paragraph: Paragraph) -> str | None:
    candidates = [
        run.font.name,
        getattr(getattr(run, "style", None), "font", None).name if getattr(run, "style", None) else None,
        paragraph.style.font.name if paragraph.style is not None else None,
    ]
    for candidate in candidates:
        if candidate:
            return str(candidate)
    return None


def _effective_size(run: Run, paragraph: Paragraph, default: float) -> float:
    value = run.font.size
    if value is None and getattr(run, "style", None) is not None:
        value = run.style.font.size
    if value is None and paragraph.style is not None:
        value = paragraph.style.font.size
    return round(float(value.pt), 2) if value is not None else default


def _effective_bold(run: Run, paragraph: Paragraph, default: bool) -> bool:
    value = run.bold
    if value is None and getattr(run, "style", None) is not None:
        value = run.style.font.bold
    if value is None and paragraph.style is not None:
        value = paragraph.style.font.bold
    return default if value is None else bool(value)


def _effective_color(run: Run, default: str) -> str:
    rgb = run.font.color.rgb
    return f"#{rgb}".upper() if rgb is not None else default


def _validate_page_size(section: object, diagnostics: Diagnostics) -> None:
    if section.page_width is None or section.page_height is None:
        diagnostics.error(
            "DOCX-STYLE-010",
            "La plantilla debe declarar el ancho y alto de página.",
            location="Configuración de página",
        )
        return
    width = float(section.page_width.mm)
    height = float(section.page_height.mm)
    if not (10 <= width <= 1000 and 10 <= height <= 1000):
        diagnostics.error(
            "DOCX-STYLE-010",
            "El ancho y alto de página deben estar entre 10 y 1000 mm.",
            location="Configuración de página",
        )
    if (section.left_margin is not None and section.right_margin is not None
            and section.left_margin + section.right_margin >= section.page_width) or (
            section.top_margin is not None and section.bottom_margin is not None
            and section.top_margin + section.bottom_margin >= section.page_height):
        diagnostics.error(
            "DOCX-STYLE-011",
            "Los márgenes deben dejar un área imprimible positiva.",
            location="Configuración de página",
        )


def _scan_prohibited_elements(document: object, diagnostics: Diagnostics, *,
                               allowed: frozenset[str] = frozenset()) -> None:
    """``allowed``: etiquetas que otro lector valida una por una (modo layout: ``drawing``)."""

    roots: list[object] = [document.element]
    for section in document.sections:
        roots.extend([section.header._element, section.footer._element])
    # Un estilo con texto oculto lo aplica a todo párrafo que lo use.
    roots.append(document.styles.element)
    reported: set[str] = set()
    for root in roots:
        for local_name, label in PROHIBITED_TAGS.items():
            if label in reported or local_name in allowed:
                continue
            elements = root.iter(qn(f"w:{local_name}"))
            if local_name in HIDDEN_TEXT_TAGS:
                # <w:vanish w:val="0"/> desactiva el texto oculto heredado.
                elements = (
                    element for element in elements
                    if (element.get(qn("w:val")) or "true").casefold() not in FALSE_VALUES
                )
            if any(True for _ in elements):
                reported.add(label)
                diagnostics.error("OOXML-020", f"La plantilla contiene {label}, que no está permitido.")
        if "ecuación" not in reported and any(
            str(element.tag).startswith(MATH_NAMESPACE) for element in root.iter()
        ):
            reported.add("ecuación")
            diagnostics.error("OOXML-020", "La plantilla contiene una ecuación, que no está permitida.")
        if "contenido alternativo" not in reported and any(True for _ in root.iter(MC_ALTERNATE_CONTENT)):
            reported.add("contenido alternativo")
            diagnostics.error(
                "OOXML-020",
                "La plantilla contiene contenido alternativo de compatibilidad, que no está permitido.",
            )


