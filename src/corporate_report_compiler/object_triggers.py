"""Disparadores de formato de campos y textos fijos del RDF frente al Word.

Reports oculta un campo (F_x) o un texto fijo (B_x) con un disparador de formato. El compilador
no dibuja objetos de Reports sino el Word, así que cada disparador se compara con lo que el Word
ya declara en el párrafo donde está ese campo o ese texto:

- el propio {{FIELD}} (un valor nulo no imprime nada),
- un {{LABEL_IF:Q.X|texto}} (el texto sale si Q.X tiene valor),
- un {{SHOW_IF_NONZERO:Q.X}} en el párrafo (sale si Q.X tiene valor distinto de 0).

Solo se reconocen condiciones de una columna con las formas que usan los RDF reales
(«IS NULL», «NVL(:X,0)=0», «:X > 0»...). Lo que coincide no se informa; un campo cuyo párrafo
solo tiene marcadores recibe el {{SHOW_IF_NONZERO}} equivalente (LAYOUT-INFER-003, salvo "explicit");
lo demás es LAYOUT-REPORTS-021 con su detalle. Los textos fijos nunca se completan solos: el
Word no los nombra (solo trae el texto, que puede repetirse), así que solo se verifican.
"""

from __future__ import annotations

from dataclasses import dataclass
import re
import unicodedata
from typing import Any

from .reports_convert import can_hide, without_comments
from .trigger_detail import OTHER, ROW, SCOPE_TEXT, _Resolver, _binds, _REVIEWED, fingerprint

# Qué imprime el objeto: «value» si la columna tiene valor; «nonzero» si además es distinta de 0;
# «positive» si es mayor que 0.
VALUE, NONZERO, POSITIVE = "value", "nonzero", "positive"
_TEST_TEXT = {VALUE: "tiene valor", NONZERO: "tiene valor distinto de 0", POSITIVE: "es mayor que 0"}

_BODY = re.compile(
    r"^function\s+[\w$#]+\s+return\s+boolean\s+is\s+begin\s+if\s+(?P<cond>.+?)\s+then\s+"
    r"return\s*\(?\s*(?P<a>true|false)\s*\)?\s*;\s*else\s+return\s*\(?\s*(?P<b>true|false)\s*\)?\s*;\s*"
    r"end\s+if\s*;\s*(?:return\s*\(?\s*\w+\s*\)?\s*;\s*)?end(?:\s+[\w$#]+)?\s*;?$")
_ATOM = re.compile(
    r"^(?:(?P<nvl>nvl\(\s*:(?P<n>[\w$#]+)\s*,\s*0\s*\))|:(?P<c>[\w$#]+))\s*"
    r"(?:(?P<null>is\s+(?P<not>not\s+)?null)|(?P<op><>|!=|<=|>=|=|<|>)\s*(?P<v>-?\d+(?:\.\d+)?))$")


@dataclass(frozen=True)
class ShowRule:
    """El objeto se imprime si ``column`` cumple ``test`` (VALUE, NONZERO o POSITIVE)."""

    column: str
    test: str

    def text(self) -> str:
        return f":{self.column} {_TEST_TEXT[self.test]}"


def _plain(code: str) -> str:
    return " ".join(without_comments(code).lower().split())


def show_rule(code: str) -> ShowRule | None:
    """La condición de un disparador de una columna, o None si tiene otra forma."""

    match = _BODY.match(_plain(code))
    if match is None or match.group("a") == match.group("b"):
        return None
    shown_when_true = match.group("a") == "true"
    joiner = " or " if " or " in match.group("cond") else " and "
    if " or " in match.group("cond") and " and " in match.group("cond"):
        return None
    atoms = []
    for part in match.group("cond").split(joiner):
        atom = _ATOM.match(part.strip().strip("()").strip())
        if atom is None:
            return None
        atoms.append(atom)
    columns = {(atom.group("n") or atom.group("c")).upper() for atom in atoms}
    if len(columns) != 1:
        return None
    column = columns.pop()

    def kind(atom: re.Match) -> str:
        if atom.group("null"):
            return "notnull" if atom.group("not") else "null"
        op, value = atom.group("op"), float(atom.group("v"))
        nvl = bool(atom.group("nvl"))
        if value != 0:
            return "?"
        return {("=", True): "nvl=0", ("=", False): "=0", ("<>", True): "nvl<>0", ("<>", False): "<>0",
                ("!=", True): "nvl<>0", ("!=", False): "<>0", (">", True): ">0", (">", False): ">0",
                ("<=", True): "nvl<=0"}.get((op, nvl), "?")

    kinds = frozenset(kind(atom) for atom in atoms)
    hidden = {frozenset({"null"}): VALUE, frozenset({"nvl=0"}): NONZERO, frozenset({"null", "=0"}): NONZERO,
              frozenset({"nvl<=0"}): POSITIVE}
    shown = {frozenset({"notnull"}): VALUE, frozenset({"<>0"}): NONZERO, frozenset({"nvl<>0"}): NONZERO,
             frozenset({">0"}): POSITIVE}
    if len(atoms) > 1 and joiner == " and " and not shown_when_true:
        return None                       # «oculto si A y B»: no es una prueba de una sola condición
    if len(atoms) > 1 and joiner == " or " and shown_when_true:
        return None
    test = (shown if shown_when_true else hidden).get(kinds)
    return ShowRule(column, test) if test else None


def _norm(text: str | None) -> str:
    """Texto comparable: sin tildes, mayúsculas, espacios ni «:» final."""

    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(char for char in text if not unicodedata.combining(char) and char not in "�")
    return re.sub(r"[\s:]+", "", text).casefold()


def _datatype(model: Any, column: str) -> str:
    item = model.columns.get(column)
    if item is not None:
        return item.datatype
    return "N" if (model.parameters.get(column, {}).get("datatype") == "number") else "T"


def _qualified(model: Any, column: str) -> str | None:
    item = model.columns.get(column)
    return f"{item.query}.{column}" if item is not None and item.query else None


def _covers(model: Any, rule: ShowRule, *, label: str | None = None, show_if: list[str] | None = None,
            own: str | None = None) -> bool:
    """¿Lo que declara el Word imprime lo mismo que la regla del RDF?"""

    numeric = _datatype(model, rule.column) == "N"
    nulls = model.null_values.get(rule.column)
    if own is not None and own == rule.column:
        # El propio FIELD: sin valor no imprime nada (con «Valor si es nulo», imprime ese valor,
        # igual que Reports, que también lo ve como valor).
        return rule.test == VALUE or (rule.test != VALUE and not numeric)
    if label is not None and label == rule.column:
        return rule.test == VALUE or not numeric
    if show_if and rule.column in [name.rsplit(".", 1)[-1] for name in show_if]:
        if rule.test == VALUE:
            return not numeric or (nulls is not None and str(nulls).strip() not in ("", "0"))
        return True                       # POSITIVE ≈ NONZERO: difieren solo con negativos
    return False


def _where(entry: dict[str, Any]) -> str:
    conditions = []
    if entry["block"].get("si"):
        conditions.append("{{SHOW_IF_NONZERO:" + ", ".join(entry["block"]["si"]) + "}}")
    conditions += [f"{{{{LABEL_IF:{column}|{text}}}}}" for column, text in entry["labels"]]
    shown = " ".join(conditions) or "sin condición"
    return f"{entry['location']}: {shown}"


def _options(model: Any, rule: ShowRule | None, *, text: bool) -> list[str]:
    if rule is None:
        return [
            "Revise la condición del código original. Si puede expresarla con una columna del SELECT, agregue "
            "CASE WHEN <condición> THEN 1 ELSE 0 END AS MOSTRAR al final del SELECT y coloque "
            "{{SHOW_IF_NONZERO:Q.MOSTRAR}} al inicio del párrafo correspondiente.",
            "Si es un rótulo que depende solo de si un campo tiene valor, use {{LABEL_IF:Q.COL|texto}}. "
            "Este marcador también muestra el rótulo cuando el valor es 0.",
            _REVIEWED,
        ]
    target = _qualified(model, rule.column) or f"CONSULTA.{rule.column}"
    numeric = _datatype(model, rule.column) == "N"
    column = model.columns.get(rule.column)
    formula = column is not None and column.kind in {"formula", "placeholder"}
    marker = f"{{{{SHOW_IF_NONZERO:{target}}}}}"
    if rule.test == POSITIVE and numeric:
        exact = (f"Reproduzca el cálculo de :{rule.column} en el SQL de {target.rsplit('.', 1)[0]} "
                 "y cree una columna MOSTRAR que valga 1 solo cuando el resultado sea mayor que 0."
                 if formula else
                 f"Agregue al final del SELECT CASE WHEN {rule.column} > 0 THEN 1 ELSE 0 END AS MOSTRAR.")
        options = [f"Para conservar la condición «mayor que 0», {exact} Use "
                   f"{{{{SHOW_IF_NONZERO:{target.rsplit('.', 1)[0]}.MOSTRAR}}}} en el párrafo del Word.",
                   f"{marker} sirve si el valor nunca es negativo; con negativos mostraría contenido que Reports ocultaba."]
    elif rule.test == VALUE and numeric:
        exact = (f"Reproduzca el cálculo de :{rule.column} en el SQL de {target.rsplit('.', 1)[0]} "
                 "y cree una columna MOSTRAR que valga 1 cuando el resultado tenga valor."
                 if formula else
                 f"Agregue al final del SELECT CASE WHEN {rule.column} IS NOT NULL THEN 1 ELSE 0 END AS MOSTRAR.")
        options = [f"Para mostrarlo también cuando vale 0, {exact} Use "
                   f"{{{{SHOW_IF_NONZERO:{target.rsplit('.', 1)[0]}.MOSTRAR}}}} en el párrafo del Word.",
                   f"{marker} también oculta el valor 0; úselo solo si esa diferencia es aceptable."]
    else:
        options = [f"Coloque {marker} al inicio del párrafo del Word para mostrarlo cuando "
                   f"{target} tenga valor distinto de 0 (o texto no vacío). Si otros datos del párrafo "
                   "deben seguir visibles, separe este contenido en otro párrafo o celda."]
    if text:
        options.append(f"{{{{LABEL_IF:{target}|texto}}}} muestra solo el rótulo cuando {target} tiene valor, "
                       "incluido el 0." + ("" if rule.test == VALUE or not numeric else
                                         " Si la condición exige un valor distinto de 0, este marcador no la reproduce."))
    options.append(_REVIEWED)
    return options


def _detail(model: Any, *, kind: str, name: str, code: str, rule: ShowRule | None, places: list[str],
            ignored: str, text: bool) -> dict[str, Any]:
    column = rule.column if rule else None
    item = model.columns.get(column) if column else None
    query = item.query if item is not None else "—"
    resolver = _Resolver(model, query)
    scope = resolver.scope_of(_binds(code), 0)
    if rule is not None and scope != OTHER:
        scope = ROW                       # el valor del párrafo: la fila que imprime el campo
    return {
        "object": f"{kind} {name}", "group": item.group if item is not None and item.group else "—",
        "query": query, "scope": scope, "scope_text": SCOPE_TEXT[scope],
        "code": (code or "").strip(), "references": resolver.lines, "externals": sorted(resolver.externals),
        "applied": places if places else ["No se encontró en el Word."],
        "ignored": ignored, "options": _options(model, rule, text=text), "fingerprint": fingerprint(code),
    }


def object_triggers(model: Any, paragraphs: list[dict[str, Any]], diagnostics: Any, *,
                    reviewed: dict[str, dict[str, str]], explicit: bool,
                    used: dict[str, set[str]] | None = None) -> list[dict[str, Any]]:
    """Compara los disparadores de campos y textos del RDF con el Word; devuelve cómo quedó cada uno.

    ``used``: columnas que el Word ya usa por consulta. Un SHOW_IF_NONZERO solo se aplica solo sobre una
    columna del SELECT o sobre una fórmula ya usada (las demás no se convierten al package).
    """

    used = used if used is not None else {}

    def usable(column: str) -> bool:
        item = model.columns.get(column)
        return item is not None and (item.kind == "column" or column in used.get(item.query, set()))

    result: list[dict[str, Any]] = []
    sources: dict[str, int] = {}
    for _name, (source, _mask) in model.fields.items():
        sources[source] = sources.get(source, 0) + 1
    by_text: dict[str, list[tuple[str, dict[str, Any]]]] = {}
    for name, info in sorted(model.object_triggers.items()):
        if not can_hide(info["code"]):
            continue                                       # nunca oculta (colores, srw.set_*)
        if info["kind"] == "text":
            by_text.setdefault(_norm(info["text"]), []).append((name, info))
            continue
        source = info["source"]
        places = [entry for entry in paragraphs for written, _column in entry["fields"] if written == name]
        if not places and sources.get(source or "", 0) == 1:
            column = _qualified(model, source or "")
            places = [entry for entry in paragraphs for _written, resolved in entry["fields"] if resolved == column]
        if not places:
            continue                                       # el campo no se imprime en el Word
        rule = show_rule(info["code"])
        entry = {"kind": "campo", "name": name, "query": (_qualified(model, source or "") or "—").split(".")[0]}
        done: list[str] = []
        missing: list[dict[str, Any]] = []
        for place in places:
            own = next((resolved.rsplit(".", 1)[-1] for written, resolved in place["fields"]
                        if written == name or resolved == _qualified(model, source or "")), None)
            if rule is not None and (_covers(model, rule, own=own) or _covers(model, rule, show_if=place["block"].get("si"))):
                done.append("equivalente" if _covers(model, rule, own=own) else "SHOW_IF_NONZERO del Word")
            else:
                missing.append(place)
        if not missing:
            result.append({**entry, "status": "convertido", "rule": f"{rule.text()} ({done[0]})"})
            continue
        if _reviewed(reviewed, name, info["code"], entry, result):
            continue
        target = _qualified(model, rule.column) if rule else None
        only_markers = all(not place["text"] and not place["block"].get("si") for place in missing)
        if rule is not None and target and only_markers and not explicit and usable(rule.column) and \
                (rule.test != VALUE or _datatype(model, rule.column) != "N"):
            used.setdefault(target.split(".")[0], set()).add(rule.column)
            for place in missing:
                place["block"]["si"] = [target]
                diagnostics.warning(
                    "LAYOUT-INFER-003",
                    f"El campo {name} del RDF se oculta si no cumple «{rule.text()}» (disparador de formato): se "
                    f"aplicó {{{{SHOW_IF_NONZERO:{target}}}}} a su párrafo. El reporte sale como en Reports; solo falta "
                    "dejarlo escrito en el Word.",
                    location=place["location"], origin=place.get("origin"),
                    suggestion=f"Agregue {{{{SHOW_IF_NONZERO:{target}}}}} al inicio del párrafo del campo."
                               + (" Diferencia: SHOW_IF_NONZERO imprime también los negativos." if rule.test == POSITIVE else ""))
            result.append({**entry, "status": "convertido", "rule": f"{rule.text()} (SHOW_IF_NONZERO aplicado)"})
            continue
        why = ("su condición no tiene una forma reconocible" if rule is None else
               "su párrafo tiene otro texto o datos, y la condición ocultaría todo el párrafo" if not only_markers else
               'el proyecto está en modo explícito ("explicit": true)' if explicit else
               f"{rule.column} no es una columna del SELECT ni una fórmula que el Word ya use"
               if not target or not usable(rule.column) else
               "SHOW_IF_NONZERO ocultaría también el 0, que Reports imprimía")
        _warn(diagnostics, "campo", name, info["code"], rule, [_where(place) for place in missing],
              f"El Word no aplica automáticamente esta condición porque {why}.", missing[0], model, text=False)
        result.append({**entry, "status": "pendiente"})
    for key, items in sorted(by_text.items()):
        occurrences = [entry for entry in paragraphs
                       if key and (_norm(entry["text"]) == key or any(_norm(text) == key for _c, text in entry["labels"]))]
        if not occurrences:
            continue                                       # el texto no está en el Word
        used: set[int] = set()
        for position, (name, info) in enumerate(items):
            rule = show_rule(info["code"])
            entry = {"kind": "texto", "name": name, "query": "—"}
            match = None
            for index, place in enumerate(occurrences):
                if index in used or rule is None:
                    continue
                labels = [column.rsplit(".", 1)[-1] for column, text in place["labels"] if _norm(text) == key]
                if any(_covers(model, rule, label=label) for label in labels) or (
                        _covers(model, rule, show_if=place["block"].get("si"))):
                    match = index
                    break
            if match is not None:
                used.add(match)
                result.append({**entry, "status": "convertido", "rule": f"{rule.text()} (LABEL_IF o SHOW_IF_NONZERO del Word)"})
                continue
            if _reviewed(reviewed, name, info["code"], entry, result):
                continue
            _warn(diagnostics, "texto", f"{name} «{info['text']}»", info["code"], rule,
                  [_where(place) for place in occurrences],
                  "El Word contiene este texto, pero ninguna aparición usa la misma condición que en Reports. "
                  "Puede haber varias apariciones iguales; revise cuál corresponde a este objeto.",
                  # Textos repetidos: la n-ésima aparición en el Word (orden de lectura) para ubicar el aviso.
                  occurrences[min(position, len(occurrences) - 1)], model,
                  text=True, reviewed_name=name)
            result.append({**entry, "status": "pendiente"})
    return result


def _reviewed(reviewed: dict[str, dict[str, str]], name: str, code: str, entry: dict[str, Any],
              result: list[dict[str, Any]]) -> bool:
    review = reviewed.get(name.upper())
    if review is not None and review["code"] == fingerprint(code):
        result.append({**entry, "status": "revisado", "reason": review["reason"]})
        return True
    return False


def _warn(diagnostics: Any, kind: str, name: str, code: str, rule: ShowRule | None, places: list[str],
          ignored: str, place: dict[str, Any], model: Any, *, text: bool, reviewed_name: str | None = None) -> None:
    detail = _detail(model, kind=kind, name=name, code=code, rule=rule, places=places, ignored=ignored, text=text)
    detail["review_name"] = reviewed_name or name
    condition = rule.text() if rule else "condición sin forma reconocible"
    diagnostics.warning(
        "LAYOUT-REPORTS-021",
        f"El {kind} {name} se oculta en Reports si no cumple «{condition}», y el Word no declara esa condición.",
        location=place["location"], origin=place.get("origin"),
        suggestion=detail["options"][0],
        detail=detail,
    )
