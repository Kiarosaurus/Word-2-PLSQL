"""Nombres del SQL y de Reports en el Word: «Word › Ver nombres del SQL / Ver nombres de Reports».

Un Word migrado de Oracle Reports usa los nombres del diseño del RDF: campos (``{{FIELD:F_96}}``),
columnas sin consulta (``{{COLUMN:INTERES2}}``), fórmulas (``CF_SALDO``), totales (``CS_TOTAL``) y
columnas que Reports nombra distinto que el SELECT (``NRO_SOL1``). «Ver nombres del SQL» los cambia
por su equivalente del proyecto, siempre ``CONSULTA.NOMBRE``:

- un campo o una columna -> la columna del SELECT (``CUOTAS.NRO_CUOTA``), con su formato escrito;
- una fórmula, un marcador de posición o un total -> un nombre propio bajo su consulta
  (``CUOTAS.SALDO``) o, si se calcula una sola vez para todo el reporte, bajo ``REPORTE``
  (``REPORTE.PERIODO``). Esos nombres quedan en ``sql_names`` del .report.json y valen en
  cualquier marcador, también en los que se escriban después.

Cada marcador cambiado queda dentro de un marcador oculto de Word (bookmark ``_rn…``) que recuerda
su nombre de Reports. Al compilar, ``revert_in_memory`` devuelve esos marcadores a su nombre de
Reports solo en memoria: el compilador aplica lo mismo que antes (repetir en cada página, cortar el
texto, los disparadores del campo) y el reporte sale idéntico. «Ver nombres de Reports» hace lo
mismo en el archivo y quita las anotaciones; lo que se escribió nuevo con nombres del SQL se queda así.

Nombre del bookmark: ``_rn<número><señas>_<NOMBRE>``. Señas: ``a`` + ``c``/``f``/``s`` si el
marcador era ``AUTO`` (y el tipo que el compilador dedujo), ``m`` si el formato era el del campo de
Reports y no estaba escrito.
"""

from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
import re
from typing import Any, Iterable

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .markers import CATALOG, TOKEN_PATTERN, base_kind
from .reports_model import ascii_name
from .review import _replace, _segments

KEY = "sql_names"
REPORT_SCOPE = "REPORTE"
BOOKMARK = re.compile(r"^_rn(\d+)([acfsm]*)_([A-Za-z][A-Za-z0-9_]{0,29})$")
MAX_BOOKMARK = 40                      # Word no admite nombres más largos
IDENT = re.compile(r"^[A-Z][A-Z0-9_$#]{0,29}$")
INNER = re.compile(r"^\s*(?P<kind>[A-Za-z_]+)\s*:\s*(?P<name>[^|{}]+?)\s*(?:\|(?P<mask>[^{}|]*))?$", re.DOTALL)
REPORTS_KINDS = frozenset(spec.kind for spec in CATALOG if spec.reports_name)
MASKED = frozenset(spec.kind for spec in CATALOG if spec.mask != "no" and spec.kind != "LABEL_IF")
AUTO_LETTER = {"COLUMN": "c", "FIELD": "f", "SUM": "s"}
SUFFIX = {"formula": "_CALC", "placeholder": "_VALOR", "summary": "_TOTAL"}
SHOW_IF = re.compile(r"^\{\{\s*SHOW_IF_NONZERO\s*:(?P<names>[^{}|]*)\}\}$", re.IGNORECASE)


@dataclass(slots=True)
class Switch:
    changed: int = 0                                         # marcadores cambiados
    kept: list[str] = field(default_factory=list)            # se quedaron como estaban (y por qué)
    aliases: dict[str, str] = field(default_factory=dict)    # nombres nuevos para sql_names


# ------------------------------------------------------------------ marcadores
def parse(token: str, kinds: Iterable[str] = REPORTS_KINDS) -> tuple[str, str, str | None] | None:
    """(TIPO, nombre, formato) de un marcador con nombre de dato; None si no es de esos tipos."""

    if not (token.startswith("{{") and token.endswith("}}")):
        return None
    match = INNER.match(token[2:-2])
    if match is None or match.group("kind").upper() not in kinds:
        return None
    return match.group("kind").upper(), match.group("name").strip(), match.group("mask")


def marker(kind: str, name: str, mask: str | None) -> str:
    return "{{" + f"{kind}:{name}" + (f"|{mask}" if mask else "") + "}}"


def _ascii(name: str) -> str:
    return ".".join(ascii_name(part.strip()).upper() for part in name.split("."))


def canonical(model: Any, kind: str, name: str) -> str | None:
    """El dato del Modelo de Datos al que apunta un nombre escrito (CONSULTA.COLUMNA de Reports)."""

    key = _ascii(name)
    if "." in key:
        return renamed(model, key) or key
    resolution = model.resolve(_kind(kind), key)
    return resolution.marker if resolution is not None else None


def renamed(model: Any, name: str) -> str | None:
    """CONSULTA.NOMBRE de sql_names -> CONSULTA.COLUMNA del Modelo de Datos; None si no es un nombre de sql_names.

    Es solo otro nombre de la misma columna: {{SUM:CUOTAS.SALDO}} suma la columna, como {{SUM:CUOTAS.CF_SALDO}}.
    """

    target = model.aliases.get(_ascii(name))
    column = model.columns.get(target) if target else None
    return f"{column.query}.{target}" if column is not None else None


def _kind(kind: str) -> str:
    return "FIELD" if kind in {"AUTO", "LABEL_IF"} else base_kind(kind)


def attach(model: Any, raw: dict[str, Any], diagnostics: Any, *, calculations: Iterable[str] = ()) -> None:
    """Lee ``sql_names`` del proyecto en ``model.aliases`` (con sus errores)."""

    value = raw.get(KEY)
    if value is None:
        return
    if model is None:
        diagnostics.error("LAYOUT-NAMES-001", "'sql_names' solo se usa con el Modelo de Datos de Reports (reports_model).")
        return
    if not isinstance(value, dict):
        diagnostics.error("LAYOUT-NAMES-001", "'sql_names' debe ser un objeto: CONSULTA.NOMBRE -> nombre de Reports.")
        return
    calculated = {str(name).upper() for name in calculations}
    own = {f"{column.query}.{name}" for name, column in model.columns.items()}
    for key, target in value.items():
        name = str(key).strip().upper()
        parts = name.split(".")
        if not isinstance(target, str) or len(parts) != 2 or not all(IDENT.match(part) for part in parts):
            diagnostics.error("LAYOUT-NAMES-001", f"sql_names: {key!r} debe ser CONSULTA.NOMBRE y apuntar a un "
                                                  "nombre de Reports (texto).")
            continue
        query = parts[0]
        reports = target.strip().upper()
        column = model.columns.get(reports)
        if column is None or (query != REPORT_SCOPE and column.query != query) or (
                query == REPORT_SCOPE and column.group is not None):
            where = "del reporte (sin grupo)" if query == REPORT_SCOPE else f"de la consulta {query}"
            diagnostics.error("LAYOUT-NAMES-002", f"sql_names: {name} apunta a {reports}, que no es un dato {where} "
                                                  "en el Modelo de Datos de Reports.")
            continue
        if name in own or name in calculated:
            diagnostics.error("LAYOUT-NAMES-003", f"sql_names: {name} ya es "
                              + ("un cálculo del proyecto." if name in calculated else "una columna del reporte."))
            continue
        model.aliases[name] = reports


# ------------------------------------------------------------------ partes del Word
def parts(document: Any) -> dict[str, Any]:
    """Raíz de cada parte del Word que lee el compilador (sin crear encabezados que no existen)."""

    found = {"document": document.element}
    if document.sections:
        section = document.sections[0]
        for key, zone in (("hdr", section.header), ("ftr", section.footer)):
            if not zone.is_linked_to_previous:
                found[key] = zone._element
    return found


def locations(document: Any) -> dict[Any, tuple[str, int]]:
    """Cada párrafo (w:p) -> (parte, posición), como los ubica review.py en el archivo."""

    return {paragraph: (part, index) for part, root in parts(document).items()
            for index, paragraph in enumerate(root.iter(qn("w:p")))}


def bookmarks(paragraph: Any) -> list[tuple[str, int, int]]:
    """(nombre, inicio, fin) de las anotaciones _rn… del párrafo, en posiciones de su texto."""

    position, opened, found = 0, {}, []
    for node in paragraph.iter():
        if node.tag == qn("w:t"):
            position += len(node.text or "")
        elif node.tag == qn("w:bookmarkStart"):
            name = node.get(qn("w:name")) or ""
            if BOOKMARK.match(name):
                opened[node.get(qn("w:id"))] = (name, position)
        elif node.tag == qn("w:bookmarkEnd"):
            start = opened.pop(node.get(qn("w:id")), None)
            if start is not None:
                found.append((start[0], start[1], position))
    return found


# ------------------------------------------------------------------ de nombres del SQL a Reports
def to_reports(model: Any, token: str, bookmark: str) -> str | None:
    """El marcador con su nombre de Reports, si la anotación sigue valiendo para lo escrito."""

    parsed = parse(token)
    match = BOOKMARK.match(bookmark)
    if parsed is None or match is None:
        return None
    kind, name, mask = parsed
    flags, reports = match.group(2), match.group(3)
    target = model.resolve(_kind(kind), reports)
    if target is None or canonical(model, kind, name) != target.marker:
        return None                    # el marcador ya no es el mismo dato: se queda con su nombre
    if "a" in flags and AUTO_LETTER.get(kind, "-") in flags:
        kind = "AUTO"
    if "m" in flags and (mask or None) == target.mask:
        mask = None
    return marker(kind, reports, mask)


def _reverts(paragraph: Any, model: Any, *, aliases: bool) -> list[tuple[int, int, str, str]]:
    text, _spans = _segments(paragraph)
    if "{{" not in text:
        return []
    marks = bookmarks(paragraph)
    edits = []
    for match in TOKEN_PATTERN.finditer(text):
        token, new = match.group(0), None
        for name, start, end in marks:
            if start <= match.start() and match.end() <= end:
                new = to_reports(model, token, name)
                if new is not None:
                    break
        if new is None and aliases and model.aliases:
            new = _alias(model, token)
        if new is not None and new != token:
            edits.append((match.start(), match.end(), new, token))
    return edits


def _alias(model: Any, token: str) -> str | None:
    """Un nombre de sql_names escrito en cualquier marcador -> su dato de Reports."""

    # Se escribe como CONSULTA.COLUMNA del Modelo de Datos (lo mismo que el compilador obtiene de un
    # nombre de Reports): el nombre solo, sin consulta, podría ser también un campo del diseño.
    parsed = parse(token, REPORTS_KINDS | {"LABEL_IF"})
    if parsed is not None:
        kind, name, mask = parsed
        resolved = renamed(model, name)
        return marker(kind, resolved, mask) if resolved else None
    show = SHOW_IF.match(token)
    if show is None:
        return None
    names = [part.strip() for part in show.group("names").split(",")]
    mapped = [renamed(model, name) or name for name in names]
    return token if mapped == names else "{{SHOW_IF_NONZERO:" + ", ".join(mapped) + "}}"


def revert_in_memory(document: Any, model: Any) -> dict[Any, dict[str, str]]:
    """Devuelve a su nombre de Reports, en memoria, los marcadores anotados y los de sql_names.

    Resultado: párrafo -> {marcador como queda en memoria: marcador como está escrito en el Word},
    para que los mensajes muestren lo que se ve en el Word.
    """

    written: dict[Any, dict[str, str]] = {}
    if model is None:
        return written
    for root in parts(document).values():
        for paragraph in root.iter(qn("w:p")):
            for start, end, new, old in reversed(_reverts(paragraph, model, aliases=True)):
                _replace(paragraph, (start, end), new)
                written.setdefault(paragraph, {})[new] = old
    return written


def back_to_reports(document: Any, model: Any) -> Switch:
    """«Ver nombres de Reports»: cada marcador anotado vuelve a su nombre de Reports; se quitan las anotaciones."""

    result = Switch()
    for root in parts(document).values():
        for paragraph in root.iter(qn("w:p")):
            edits = _reverts(paragraph, model, aliases=False)
            for start, end, new, _old in reversed(edits):
                _replace(paragraph, (start, end), new)
            result.changed += len(edits)
            stale = len(bookmarks(paragraph)) - len(edits)
            if stale > 0:
                result.kept.append(f"{stale} marcador(es) cambiado(s) a mano en el Word")
        ids = {node.get(qn("w:id")) for node in root.iter(qn("w:bookmarkStart"))
               if BOOKMARK.match(node.get(qn("w:name")) or "")}
        for node in list(root.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"))):
            if node.get(qn("w:id")) in ids:
                node.getparent().remove(node)
    return result


# ------------------------------------------------------------------ de Reports a nombres del SQL
class Namer:
    """El nombre del SQL de cada dato del Modelo de Datos (CONSULTA.COLUMNA de Reports)."""

    def __init__(self, model: Any, selects: dict[str, list[str | None]], taken: Iterable[str] = ()) -> None:
        self.model = model
        self.selects = selects
        self.new: dict[str, str] = {}
        self.reverse: dict[str, str] = {}
        for sql in sorted(model.aliases):
            qualified = renamed(model, sql)
            if qualified is not None:
                self.reverse.setdefault(qualified, sql)
        self.own = {f"{column.query}.{name}" for name, column in model.columns.items()}
        self.taken = {str(name).upper() for name in taken} | set(model.aliases) | self.own
        for query, names in selects.items():
            self.taken.update(f"{query}.{name}" for name in names if name)

    def name(self, qualified: str) -> str:
        if "." not in qualified or qualified in self.reverse:
            return self.reverse.get(qualified, qualified)
        query, name = qualified.split(".", 1)
        column = self.model.columns.get(name)
        if column is None or column.query != query:
            return qualified
        if column.kind == "column":
            # Reports lee el SELECT por posición: su nombre puede no ser el alias del SQL (NRO_SOL1).
            order = [str(item or "").upper() for item in self.model.queries.get(query, {}).get("columns", [])]
            names = self.selects.get(query) or []
            if name in order and len(names) >= len(order):
                alias = names[order.index(name)]
                if alias and alias != name and IDENT.match(alias) and f"{query}.{alias}" not in self.own:
                    return self._register(f"{query}.{alias}", name, qualified)
            return qualified
        scope = REPORT_SCOPE if column.group is None and column.kind != "summary" else query
        base = re.sub(r"^C[FPS]_", "", name) or name
        for candidate in (base, (base + SUFFIX.get(column.kind, "_CALC"))[:30], name):
            if candidate == name and scope == query:
                return qualified               # su propio nombre bajo su consulta ya es válido
            key = f"{scope}.{candidate}"
            if IDENT.match(candidate) and key not in self.taken:
                return self._register(key, name, qualified)
        return qualified

    def _register(self, key: str, target: str, qualified: str) -> str:
        self.taken.add(key)
        self.new[key] = target
        self.reverse[qualified] = key
        return key


def _isolate(paragraph: Any, start: int, end: int) -> Any:
    """Deja el tramo [start, end) en un fragmento (w:r) propio, con el mismo formato; None si no puede."""

    _text, spans = _segments(paragraph)
    node = next((node for node, a, b in spans if a <= start and end <= b), None)
    run = node.getparent() if node is not None else None
    if run is None or run.tag != qn("w:r"):
        return None
    a = next(a for item, a, _b in spans if item is node)
    value = node.text or ""
    before, token, after = value[:start - a], value[start - a:end - a], value[end - a:]
    properties = run.find(qn("w:rPr"))
    children = [child for child in run if child is not properties]
    index = children.index(node)
    head, tail = children[:index], children[index + 1:]

    def text(value: str) -> Any:
        element = OxmlElement("w:t")
        element.text = value
        element.set(qn("xml:space"), "preserve")
        return element

    def make(kids: list[Any]) -> Any:
        element = deepcopy(run)
        for child in list(element):
            element.remove(child)
        if properties is not None:
            element.append(deepcopy(properties))
        for kid in kids:
            element.append(kid)
        return element

    if before:
        head.append(text(before))
    if after:
        tail.insert(0, text(after))
    pieces = ([make(head)] if head else []) + [make([text(token)])] + ([make(tail)] if tail else [])
    for piece in pieces:
        run.addprevious(piece)
    run.getparent().remove(run)
    return pieces[1] if head else pieces[0]


def _numbers(roots: Iterable[Any]) -> tuple[int, int]:
    """Siguiente w:id libre de los bookmarks y siguiente número de anotación."""

    ids, numbers = [0], [0]
    for root in roots:
        for node in root.iter(qn("w:bookmarkStart")):
            value = node.get(qn("w:id")) or ""
            if value.isdigit():
                ids.append(int(value))
            match = BOOKMARK.match(node.get(qn("w:name")) or "")
            if match:
                numbers.append(int(match.group(1)))
    return max(ids) + 1, max(numbers) + 1


def to_sql(document: Any, entries: list[dict[str, Any]], model: Any, namer: Namer) -> Switch:
    """«Ver nombres del SQL»: cambia en el Word los marcadores que el compilador resolvió con el RDF.

    ``entries``: Diagnostics.reports_names de leer este mismo Word (párrafo, texto escrito, tipo, dato).
    """

    result = Switch()
    roots = parts(document)
    paragraphs = {part: list(root.iter(qn("w:p"))) for part, root in roots.items()}
    next_id, number = _numbers(roots.values())
    by_paragraph: dict[tuple[str, int], list[dict[str, Any]]] = {}
    for entry in entries:
        by_paragraph.setdefault((entry["part"], entry["paragraph"]), []).append(entry)
    for (part, index), items in by_paragraph.items():
        found = paragraphs.get(part, [])
        paragraph = found[index] if index < len(found) else None
        text = _segments(paragraph)[0] if paragraph is not None else ""
        placed: list[tuple[int, dict[str, Any]]] = []
        claimed: set[int] = set()
        for item in items:
            start = text.find(item["written"])
            while start >= 0 and start in claimed:
                start = text.find(item["written"], start + 1)
            if start < 0:
                result.kept.append(f"{item['written']}: no se ubicó en el Word")
                continue
            claimed.add(start)
            placed.append((start, item))
        # De atrás hacia adelante: cada cambio no mueve la posición de los anteriores.
        for start, item in sorted(placed, key=lambda pair: pair[0], reverse=True):
            kind = item["kind"]
            flags = (("a" + AUTO_LETTER[kind]) if item["auto"] and kind in AUTO_LETTER else "") + \
                    ("m" if item["mask"] and not item["explicit"] else "")
            written = parse(item["written"])
            name = written[1] if written and re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", written[1]) else item["name"]
            bookmark = f"_rn{number}{flags}_{name}"
            if not BOOKMARK.match(bookmark) or len(bookmark) > MAX_BOOKMARK:
                result.kept.append(f"{item['written']}: el nombre {item['name']} no se puede anotar en Word")
                continue
            new = marker(kind, namer.name(item["marker"]), item["mask"] if kind in MASKED else None)
            _replace(paragraph, (start, start + len(item["written"])), new)
            run = _isolate(paragraph, start, start + len(new))
            if run is None:
                _replace(paragraph, (start, start + len(new)), item["written"])
                result.kept.append(f"{item['written']}: está en un lugar del Word que no se puede anotar")
                continue
            begin = OxmlElement("w:bookmarkStart")
            begin.set(qn("w:id"), str(next_id))
            begin.set(qn("w:name"), bookmark)
            finish = OxmlElement("w:bookmarkEnd")
            finish.set(qn("w:id"), str(next_id))
            run.addprevious(begin)
            run.addnext(finish)
            next_id += 1
            number += 1
            result.changed += 1
    # {{SHOW_IF_NONZERO:F_96}}: solo nombra columnas; se cambia sin anotación (vale igual con ambos nombres).
    for root in roots.values():
        for paragraph in root.iter(qn("w:p")):
            text = _segments(paragraph)[0]
            for match in reversed(list(TOKEN_PATTERN.finditer(text))):
                show = SHOW_IF.match(match.group(0))
                if show is None:
                    continue
                names = [part.strip() for part in show.group("names").split(",")]
                mapped = []
                for name in names:
                    resolution = model.resolve("FIELD", _ascii(name)) if name and "." not in name else None
                    mapped.append(namer.name(resolution.marker) if resolution is not None and "." in resolution.marker
                                  else name)
                if mapped != names:
                    _replace(paragraph, (match.start(), match.end()),
                             "{{SHOW_IF_NONZERO:" + ", ".join(mapped) + "}}")
                    result.changed += 1
    result.aliases = dict(namer.new)
    return result


def state(document: Any, model: Any) -> dict[str, int]:
    """Cuántos marcadores usan nombres de Reports y cuántos están anotados con nombres del SQL."""

    reports = sql = 0
    for root in parts(document).values():
        for paragraph in root.iter(qn("w:p")):
            text = _segments(paragraph)[0]
            if "{{" not in text:
                continue
            marks = bookmarks(paragraph)
            sql += len(marks)
            for match in TOKEN_PATTERN.finditer(text):
                if any(start <= match.start() and match.end() <= end for _n, start, end in marks):
                    continue
                parsed = parse(match.group(0))
                if parsed is None or "." in parsed[1]:
                    continue
                name = _ascii(parsed[1])
                resolution = model.resolve(base_kind(parsed[0]) if parsed[0] != "AUTO" else "FIELD", name)
                if resolution is not None and resolution.marker != name:
                    reports += 1
    return {"reports": reports, "sql": sql}


# ------------------------------------------------------------------ el interruptor completo
class NamesError(ValueError):
    """No se cambiaron los nombres; el mensaje dice por qué (el Word y el proyecto no cambian)."""


@dataclass(slots=True)
class Outcome:
    changed: int = 0
    kept: list[str] = field(default_factory=list)
    added: dict[str, str] = field(default_factory=dict)      # nombres nuevos en sql_names
    version: Any = None                                      # el proyecto antes del cambio


def _project_model(project: Any, raw: dict[str, Any], aliases: dict[str, str] | None) -> Any:
    from .diagnostics import Diagnostics
    from .reports_model import load_reports_model

    diagnostics = Diagnostics(strict=True)
    model = load_reports_model(project.parent / str(raw["reports_model"]), diagnostics)
    if model is None:
        raise NamesError("No se pudo leer el Modelo de Datos de Reports del proyecto.")
    attach(model, {**raw, KEY: aliases} if aliases is not None else raw, diagnostics, calculations=_calculations(raw))
    errors = [item.message for item in diagnostics.items if item.severity == "ERROR"]
    if errors:
        raise NamesError(errors[0])
    return model


def _calculations(raw: dict[str, Any]) -> list[str]:
    return [str(key).upper() for section in ("calculated", "totals")
            if isinstance(raw.get(section), dict) for key in raw[section]]


def _reading(template: Any, diagnostics: Any) -> str:
    """Lo que el compilador obtiene del Word: si coincide, el reporte sale igual."""

    import json

    return json.dumps({"layout": template.layout,
                       "queries": {name: sorted(columns) for name, columns in template.queries.items()},
                       "fields": sorted(template.fields),
                       "codes": sorted(f"{item.severity}:{item.code}" for item in diagnostics.items)},
                      sort_keys=True, default=str, ensure_ascii=False)


def available(project_path: Any) -> dict[str, Any]:
    """Para el menú de Word: si el proyecto viene de Reports y cuántos marcadores hay de cada forma."""

    import json
    from pathlib import Path

    from docx import Document

    project = Path(project_path)
    raw = json.loads(project.read_text(encoding="utf-8-sig"))
    if not raw.get("reports_model"):
        return {"available": False, "reports": 0, "sql": 0}
    docx = (project.parent / str(raw.get("template") or "")).resolve()
    model = _project_model(project, raw, None)
    return {"available": True, **state(Document(str(docx)), model)}


def switch(project_path: Any, target: str) -> Outcome:
    """Cambia el Word del proyecto a nombres del SQL (target "sql") o de Reports ("reports").

    Lee el Word como lo compila, lo convierte en una copia y comprueba que la copia se lea igual
    (mismo diseño, mismas consultas, mismos avisos). Solo entonces guarda una versión del proyecto,
    actualiza sql_names y reemplaza el Word. Si algo no coincide, lanza NamesError y nada cambia.
    """

    import json
    import os
    from pathlib import Path

    from docx import Document

    from .calculations import select_names
    from .diagnostics import Diagnostics
    from .layout_reader import read_layout_template
    from .versions import save_version

    project = Path(project_path)
    raw = json.loads(project.read_text(encoding="utf-8-sig"))
    if not raw.get("reports_model"):
        raise NamesError("El proyecto no viene de Oracle Reports: su Word ya usa los nombres del SQL.")
    docx = (project.parent / str(raw.get("template") or "")).resolve()
    explicit = raw.get("explicit") is True
    model = _project_model(project, raw, None)
    before = Diagnostics(strict=True)
    old = read_layout_template(docx, before, model, explicit=explicit)
    if old is None:
        first = next((item for item in before.items if item.severity == "ERROR"), None)
        raise NamesError("Primero corrija los errores del Word" + (f": {first.message}" if first else "."))
    document = Document(str(docx))
    aliases = dict(raw.get(KEY) or {})
    if target == "sql":
        selects: dict[str, list[str | None]] = {}
        for name, file in (raw.get("queries") or {}).items():
            try:
                selects[str(name).upper()] = select_names((project.parent / str(file)).read_text(encoding="utf-8-sig"))
            except OSError:
                selects[str(name).upper()] = []
        result = to_sql(document, before.reports_names, model, Namer(model, selects, _calculations(raw)))
        aliases.update(result.aliases)
    elif target == "reports":
        result = back_to_reports(document, model)
    else:
        raise NamesError(f"Destino desconocido: {target}.")
    outcome = Outcome(result.changed, result.kept, dict(result.aliases))
    if not result.changed:
        return outcome
    temporary = docx.with_name(f".{docx.stem}.nombres.docx")
    document.save(str(temporary))
    try:
        after = Diagnostics(strict=True)
        new = read_layout_template(temporary, after, _project_model(project, raw, aliases), explicit=explicit)
        if new is None or _reading(new, after) != _reading(old, before):
            raise NamesError("No se cambiaron los nombres: el Word cambiado no daría exactamente el mismo reporte. "
                             "El Word y el proyecto quedan como estaban.")
        label = "ver los nombres del SQL" if target == "sql" else "ver los nombres de Reports"
        outcome.version = save_version(project, f"antes de {label} en el Word")
        if aliases != (raw.get(KEY) or {}):
            raw[KEY] = dict(sorted(aliases.items()))
            project.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
        os.replace(temporary, docx)
    finally:
        temporary.unlink(missing_ok=True)
    return outcome
