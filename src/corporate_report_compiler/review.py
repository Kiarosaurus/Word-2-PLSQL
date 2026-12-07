"""Copia de revisión del Word y aplicación de correcciones seguras de marcadores.

Cuando la plantilla tiene marcadores con problemas, el compilador registra cada uno
con su párrafo exacto (``Diagnostics.marker_issues``). Este módulo:

- ``write_review``: crea ``<plantilla>.revision.docx`` con cada marcador resaltado
  (amarillo: pendiente; verde: corregido en la copia) y un comentario de Word con el
  mensaje, el motivo y la corrección. La plantilla original no se modifica.
- ``apply_fixes``: aplica a la plantilla solo las correcciones inequívocas (por ejemplo
  ``{{SUM:X}}`` en la fila de detalle -> ``{{COLUMN:X}}``), sin colores ni comentarios,
  después de guardar una versión del proyecto (o una copia ``.bak`` si el Word no es de
  un proyecto de ``proyectos/``).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import shutil
from typing import Any

from .versions import Version, project_folder, save_version

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

AUTHOR = "Compilador de reportes"
# Orden de w:rPr (ECMA-376): w:highlight va antes de estos elementos.
AFTER_HIGHLIGHT = {qn(f"w:{name}") for name in (
    "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath")}


@dataclass(slots=True)
class ReviewResult:
    path: Path | None = None
    fixed: list[dict] = field(default_factory=list)       # corregidos (verde / aplicados)
    pending: list[dict] = field(default_factory=list)     # pendientes (amarillo)
    not_found: list[dict] = field(default_factory=list)   # no se ubicó el texto en el Word
    version: Version | None = None                        # el proyecto antes de aplicar las correcciones


def review_path(docx: Path) -> Path:
    return docx.with_name(f"{docx.stem}.revision.docx")


def _roots(document: Any) -> dict[str, Any]:
    section = document.sections[0]
    return {"document": document.element, "hdr": section.header._element, "ftr": section.footer._element}


def _segments(paragraph: Any) -> tuple[str, list[tuple[Any, int, int]]]:
    """Texto del párrafo y, por cada w:t, su tramo [inicio, fin)."""

    text, spans, position = [], [], 0
    for node in paragraph.iter(qn("w:t")):
        value = node.text or ""
        spans.append((node, position, position + len(value)))
        text.append(value)
        position += len(value)
    return "".join(text), spans


def _locate(paragraph: Any, written: str) -> tuple[int, int] | None:
    text, _spans = _segments(paragraph)
    start = text.find(written)
    return (start, start + len(written)) if start >= 0 else None


def _replace(paragraph: Any, span: tuple[int, int], replacement: str) -> None:
    """Reemplaza el texto del tramo, aunque Word lo haya partido en varios fragmentos."""

    start, end = span
    _text, spans = _segments(paragraph)
    first = True
    for node, a, b in spans:
        if b <= start or a >= end:
            continue
        value = node.text or ""
        before = value[:max(start - a, 0)]
        after = value[min(end - a, len(value)):]
        node.text = before + (replacement if first else "") + after
        node.set(qn("xml:space"), "preserve")
        first = False


def _runs_in(paragraph: Any, span: tuple[int, int]) -> list[Any]:
    start, end = span
    _text, spans = _segments(paragraph)
    runs = []
    for node, a, b in spans:
        if b > start and a < end:
            run = node.getparent()
            if run.tag == qn("w:r") and run not in runs:
                runs.append(run)
    return runs


def _highlight(run: Any, color: str) -> None:
    r_pr = run.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        run.insert(0, r_pr)
    for old in r_pr.findall(qn("w:highlight")):
        r_pr.remove(old)
    mark = OxmlElement("w:highlight")
    mark.set(qn("w:val"), color)
    after = next((child for child in r_pr if child.tag in AFTER_HIGHLIGHT), None)
    if after is not None:
        after.addprevious(mark)
    else:
        r_pr.append(mark)


def describe_fix(written: str, fix: str) -> str:
    """El cambio en palabras: «agregue X antes de «Y»» se entiende mejor que «cambie Y por XY»."""

    written, fix = str(written or ""), str(fix or "")
    if written and fix.endswith(written) and len(fix) > len(written):
        return f"agregue {fix[:-len(written)]} justo antes de «{written}»"
    if written and fix.startswith(written) and len(fix) > len(written):
        return f"agregue {fix[len(written):]} justo después de «{written}»"
    return f"cambie {written} por {fix}"


def blocking(issues: list[dict]) -> list[dict]:
    """Los problemas de marcadores que impiden compilar (los avisos no detienen nada)."""

    return [issue for issue in issues if issue.get("severity", "ERROR") == "ERROR"]


def _comment_text(issue: dict, fixed: bool) -> str:
    lines = [f"{issue['code']}: {issue['message']}"]
    if issue.get("suggestion"):
        lines.append(issue["suggestion"])
    if fixed:
        lines.append(f"Corregido en esta copia: {describe_fix(issue['written'], issue['fix'])}.")
    else:
        lines.append("Pendiente: corríjalo en la plantilla original.")
    return "\n".join(lines)


def _issues_for(docx: Path, issues: list[dict]) -> list[dict]:
    target = str(Path(docx).resolve()).lower()
    seen, unique = set(), []
    for issue in issues:
        if issue.get("paragraph") is None or str(Path(issue["docx"]).resolve()).lower() != target:
            continue
        key = (issue["part"], issue["paragraph"], issue["written"], issue["code"])
        if key not in seen:
            seen.add(key)
            unique.append(issue)
    return unique


def write_review(docx: Path, issues: list[dict], target: Path | None = None) -> ReviewResult:
    """Copia del Word con cada problema resaltado y comentado; aplica en la copia lo seguro."""

    docx = Path(docx)
    document = Document(str(docx))
    roots = _roots(document)
    result = ReviewResult(Path(target) if target else review_path(docx))
    for issue in _issues_for(docx, issues):
        root = roots.get(issue["part"])
        paragraphs = list(root.iter(qn("w:p"))) if root is not None else []
        if issue["paragraph"] >= len(paragraphs):
            result.not_found.append(issue)
            continue
        paragraph = paragraphs[issue["paragraph"]]
        span = _locate(paragraph, issue["written"])
        if span is None:
            result.not_found.append(issue)
            continue
        fixed = bool(issue.get("fix"))
        if fixed:
            _replace(paragraph, span, issue["fix"])
            span = (span[0], span[0] + len(issue["fix"]))
        runs = _runs_in(paragraph, span)
        for run in runs:
            _highlight(run, "green" if fixed else "yellow")
        (result.fixed if fixed else result.pending).append(issue)
        if issue["part"] == "document" and runs:
            owner = Paragraph(paragraph, document._body)
            document.add_comment([Run(run, owner) for run in runs], text=_comment_text(issue, fixed),
                                 author=AUTHOR, initials="CR")
    document.save(str(result.path))
    return result


def revision_target(docx: Path) -> Path:
    """<plantilla>.revision.docx junto a la plantilla (una revisión de una revisión la reemplaza)."""

    docx = Path(docx)
    return docx if docx.stem.lower().endswith(".revision") else docx.with_name(f"{docx.stem}.revision.docx")


def make_revision(docx: Path, issues: list[dict]) -> ReviewResult:
    """Crea <plantilla>.revision.docx con las correcciones inequívocas, sin colores ni comentarios.

    La plantilla original no se modifica; la revisión es la que se vuelve a cargar.
    """

    docx = Path(docx)
    target = revision_target(docx)
    if not any(issue.get("fix") for issue in _issues_for(docx, issues)):
        empty = ReviewResult(docx)              # nada que corregir solo: no se crea la copia
        empty.path = target
        return empty
    existed = target.exists()
    if target == docx:
        shutil.copy2(docx, docx.with_name(docx.name + ".bak"))
    else:
        shutil.copy2(docx, target)
    issues = [dict(issue, docx=str(target)) for issue in _issues_for(docx, issues)]
    applied = apply_fixes(target, issues, backup=False)
    applied.path = target
    if not applied.fixed and target != docx and not existed:
        target.unlink(missing_ok=True)          # ninguna corrección se pudo ubicar: no queda una copia igual
    return applied


def apply_fixes(docx: Path, issues: list[dict], *, backup: bool = True) -> ReviewResult:
    """Aplica a la plantilla las correcciones inequívocas.

    Antes guarda una versión del proyecto; si el Word no es de un proyecto, una copia <plantilla>.bak.
    Si no se puede guardar la versión, lanza VersionError y la plantilla no cambia.
    """

    docx = Path(docx)
    safe = [issue for issue in _issues_for(docx, issues) if issue.get("fix")]
    result = ReviewResult(docx)
    if not safe:
        return result
    document = Document(str(docx))
    roots = _roots(document)
    for issue in safe:
        root = roots.get(issue["part"])
        paragraphs = list(root.iter(qn("w:p"))) if root is not None else []
        paragraph = paragraphs[issue["paragraph"]] if issue["paragraph"] < len(paragraphs) else None
        span = _locate(paragraph, issue["written"]) if paragraph is not None else None
        if span is None:
            result.not_found.append(issue)
            continue
        _replace(paragraph, span, issue["fix"])
        result.fixed.append(issue)
    if result.fixed:
        if backup:
            result.version = (save_version(docx, "antes de aplicar correcciones al Word")
                              if project_folder(docx) is not None else None)
            if result.version is None:
                shutil.copy2(docx, docx.with_name(docx.name + ".bak"))
        document.save(str(docx))
    return result
