"""Contexto de un disparador del RDF que oculta datos y no se convirtió (LAYOUT-REPORTS-020).

No traduce el disparador ni redacta un texto para cada reporte: reúne lo que el desarrollador
tendría que buscar a mano en el RDF y en el layout, siempre con la misma forma:

- **Código**: el PL/SQL original del disparador.
- **Referencias**: cada :NOMBRE resuelto en el Modelo de Datos (parámetro, columna, total con su
  reset, fórmula con su código), recursivamente, y las funciones de la base que llama.
- **Alcance**: de qué depende la condición (fila, grupo, total de la consulta, constante de la
  ejecución u otro). Se deduce de las referencias, no del texto del disparador.
- **Lo que se aplica hoy**: las reglas de la tabla en el layout (sin filas, SHOW_IF_NONZERO, grupos).
- **Lo que se ignora** y las **opciones**: un texto fijo por alcance.
"""

from __future__ import annotations

import hashlib
import re
from typing import Any

from .reports_convert import convert_unit, tokens
from .reports_model import FORMULA_ALIAS

# Alcance de la condición, de menor a mayor detalle; «otro» no se compara.
CONSTANT, TOTAL, GROUP, ROW, OTHER = "constante", "total", "grupo", "fila", "otro"
_RANK = {CONSTANT: 0, TOTAL: 1, GROUP: 2, ROW: 3}
SCOPE_TEXT = {
    CONSTANT: "constante de la ejecución",
    TOTAL: "total de la consulta",
    GROUP: "grupo",
    ROW: "fila",
    OTHER: "no determinado",
}
_MAX_DEPTH = 6

_IGNORED = {
    CONSTANT: "La condición no depende de las filas: vale lo mismo en toda la ejecución.",
    TOTAL: "La condición depende de un total de toda la consulta.",
    GROUP: ("La condición depende de valores del grupo. Reports ocultaba el grupo, pero lo seguía "
            "contando en los totales de nivel superior."),
    ROW: ("La condición depende de valores de la fila. Reports ocultaba la fila, pero la seguía "
          "contando en los totales."),
    OTHER: "La condición usa referencias sin equivalente directo (ver Referencias).",
}

_SHOW_IF_LIMIT = ("{{{{SHOW_IF_NONZERO}}}} solo comprueba si una columna de {query} es distinta de 0. "
                  "Si necesita otra comparación, agregue al final del SELECT una columna "
                  "CASE WHEN <condición> THEN 1 ELSE 0 END y aplique SHOW_IF_NONZERO a esa columna.")
_OPTIONS = {
    CONSTANT: [
        "Filtrar en el WHERE de {query} con una condición equivalente (parámetros, funciones de la base, "
        "o una subconsulta si usa totales de otra consulta). {empty}",
        "Las funciones de la base van con el mismo DB link que el resto de la consulta.",
        "{{{{SHOW_IF_NONZERO}}}} no aplica: la condición no es una columna de {query}.",
    ],
    TOTAL: [
        "{empty_total}",
        "Para conservar la condición aun cuando la consulta tenga filas, calcule el total en el SQL de "
        "{query} con SUM(col) OVER () en una columna nueva y filtre por ella en una consulta exterior. "
        "Lleve el ORDER BY a la consulta exterior.",
    ],
    GROUP: [
        "{{{{SHOW_IF_NONZERO:{query}.COL}}}} en la fila {{{{GROUP:...}}}}: el grupo se imprime si alguna SUMA del "
        "grupo es <> 0.",
        "{{{{HIDE_EMPTY}}}} en la fila de grupo: el grupo no se imprime si no le quedan filas visibles.",
        "Otra comparación: columna CASE al final del SELECT con el total del grupo como función analítica "
        "(SUM(col) OVER (PARTITION BY <claves del grupo>)) y SHOW_IF_NONZERO sobre ella.",
        "Filtrar en el SQL excluye las filas también de los totales (Reports no las excluía).",
    ],
    ROW: [
        "{{{{SHOW_IF_NONZERO:{query}.COL}}}} en la fila de detalle: la fila se imprime si alguna columna es <> 0; "
        "los totales no cambian (como en Reports).",
        _SHOW_IF_LIMIT,
        "Filtrar en el WHERE de {query} excluye las filas también de los totales (Reports no las excluía).",
    ],
    OTHER: [
        "{{{{SHOW_IF_NONZERO:{query}.COL}}}} en la fila de detalle (fila) o en la fila {{{{GROUP:...}}}} (grupo).",
        _SHOW_IF_LIMIT,
        "{{{{HIDE_EMPTY}}}} en la fila de grupo: el grupo no se imprime si no le quedan filas visibles.",
        "Filtrar en el SQL de {query}. {empty}",
        "Marcadores de posición, columnas de otras consultas y llamadas SRW dependen del orden en que "
        "Reports formatea: revise el código antes de elegir.",
    ],
}
_REVIEWED = ("Si ya resolvió esta diferencia o comprobó que no afecta al reporte, puede marcar el aviso "
             "como revisado y escribir el motivo. Volverá a aparecer si cambia el disparador del RDF.")


def fingerprint(code: str) -> str:
    """Huella del disparador: cambia si cambia su código (sin contar espacios ni mayúsculas)."""

    return hashlib.sha1(" ".join((code or "").lower().split()).encode("utf-8")).hexdigest()[:12]


def _binds(code: str) -> list[str]:
    """Las :REFERENCIAS del código, en orden y sin repetir (fuera de textos y comentarios)."""

    return list(dict.fromkeys(text[1:].upper() for kind, text in tokens(code or "") if kind == "bind"))


def _uses_srw(code: str) -> bool:
    items = [(kind, text) for kind, text in tokens(code or "") if kind not in {"ws", "comment"}]
    return any(kind == "ident" and text.lower() == "srw" and index + 1 < len(items) and items[index + 1][1] == "."
               for index, (kind, text) in enumerate(items))


def _externals(name: str, code: str, model: Any) -> list[str]:
    try:
        return sorted(convert_unit(name, code, model, datatype="N").externals)
    except Exception:  # pragma: no cover - el código raro no debe impedir el aviso
        return []


def _level_of_group(model: Any, query: str, group: str | None) -> str:
    order = model.group_order.get(query, [])
    return ROW if group and order and order[-1] == group else GROUP


class _Resolver:
    """Resuelve las referencias del disparador, recursivamente, contra el Modelo de Datos."""

    def __init__(self, model: Any, query: str) -> None:
        self.model = model
        self.query = query
        self.lines: list[dict[str, Any]] = []
        self.externals: set[str] = set()
        self.seen: set[str] = set()
        self.known: dict[str, str] = {}      # referencia -> alcance ya calculado

    def scope_of(self, names: list[str], depth: int) -> str:
        scopes = [self.resolve(name, depth) for name in names]
        if OTHER in scopes:
            return OTHER
        return max(scopes, key=_RANK.__getitem__, default=CONSTANT)

    def _add(self, depth: int, name: str, text: str, code: str | None = None) -> None:
        self.lines.append({"depth": depth, "name": name, "text": text, **({"code": code.strip()} if code else {})})

    def _summary_text(self, column: Any) -> str:
        function = (column.function or "?").upper()
        reset = "reporte" if (column.reset or "REPORT") == "REPORT" else column.reset
        where = f"grupo {column.group}" if column.group else "nivel reporte"
        return f"total {function}({column.source or '?'}) · reset {reset} · {where} · consulta {column.query}"

    def resolve(self, name: str, depth: int) -> str:
        model = self.model
        if name in self.seen:
            self._add(depth, name, "(ya descrito arriba)")
            return self.known.get(name, OTHER)
        if depth > _MAX_DEPTH:
            self._add(depth, name, "(demasiados niveles: revise en el RDF)")
            return OTHER
        self.seen.add(name)
        column = model.columns.get(name)
        formula = model.columns.get(name + FORMULA_ALIAS) if column is not None and column.kind == "placeholder" else None
        if column is None and name in model.parameters:
            info = model.parameters[name]
            kind = "parámetro del sistema" if info.get("system") else "parámetro"
            self._add(depth, name, f"{kind} ({info.get('datatype') or 'character'})")
            scope = CONSTANT
        elif column is None:
            self._add(depth, name, "no está en el Modelo de Datos")
            scope = OTHER
        elif column.kind == "column":
            if column.query == self.query:
                scope = _level_of_group(model, self.query, column.group)
                self._add(depth, name, f"columna de {column.query} · grupo {column.group}")
            else:
                scope = OTHER
                self._add(depth, name, f"columna de otra consulta ({column.query}) · grupo {column.group}")
        elif column.kind == "summary":
            self._add(depth, name, self._summary_text(column))
            source = model.columns.get(column.source or "")
            reset = column.reset or "REPORT"
            if source is not None and column.source:
                self.resolve(column.source, depth + 1)
            if reset == "REPORT":
                scope = TOTAL if source is not None and source.query == self.query else CONSTANT
            elif column.query == self.query:
                scope = GROUP if reset != (model.group_order.get(self.query) or [None])[-1] else ROW
            else:
                scope = OTHER
        elif column.kind == "formula" or formula is not None:
            unit = formula or column
            code = unit.formula_code or ""
            where = f"grupo {unit.group} de {unit.query}" if unit.group else "nivel reporte"
            references = [ref for ref in _binds(code) if ref != name]
            depends = ", ".join(f":{ref}" for ref in references) or "ninguna referencia"
            holder = " (con marcador de posición del mismo nombre)" if formula is not None else ""
            self._add(depth, name, f"fórmula{holder} · {where} · depende de {depends}", code)
            self.externals.update(_externals(unit.unit or name.lower(), code, model))
            inner = self.scope_of(references, depth + 1)
            if unit.group is None:
                scope = inner
            elif unit.query == self.query:
                own = _level_of_group(model, self.query, unit.group)
                scope = OTHER if inner == OTHER else max(own, inner, key=_RANK.__getitem__)
            else:
                scope = OTHER
            if _uses_srw(code):
                scope = OTHER
        else:   # marcador de posición: lo asigna otro código, según el orden en que Reports formatea
            self._add(depth, name, f"marcador de posición · {'grupo ' + column.group if column.group else 'nivel reporte'}"
                                   " · lo asigna otro código del reporte")
            scope = OTHER
        self.known[name] = scope
        return scope


def _table_rules(block: dict[str, Any]) -> list[str]:
    rules = [("Si no hay filas, la tabla no se imprime." if block.get("he") else
              "Si no hay filas, la tabla se imprime vacía (show_empty_tables).")]
    for columns in block.get("vis", []):
        rules.append("Cada fila se imprime si alguna de estas columnas es distinta de 0: "
                     + ", ".join(columns) + " (SHOW_IF_NONZERO / visibility).")
    for rule in block.get("gt", []):
        keys = ", ".join(rule.get("g", [])) or "?"
        if "ss" in rule:
            rules.append(f"El grupo ({keys}) se imprime si alguna de estas sumas es distinta de 0: "
                         + ", ".join(rule["ss"]) + " (SHOW_IF_NONZERO).")
        else:
            rules.append(f"El grupo ({keys}) se imprime si SUM({rule.get('s')}) {rule.get('op')} {rule.get('v')} "
                         "(disparador ya convertido).")
    if block.get("vg"):
        rules.append("Los grupos sin filas visibles no se imprimen (HIDE_EMPTY / hide_empty_groups).")
    if not block.get("vis") and not block.get("gt"):
        rules.append("No hay condiciones SHOW_IF_NONZERO ni reglas de grupo.")
    return rules


def describe_trigger(model: Any, tables: dict[str, dict[str, Any]], *, kind: str, name: str, group: str,
                     query: str, code: str, descendants: set[str]) -> dict[str, Any]:
    """El detalle del aviso LAYOUT-REPORTS-020 (datos; el texto lo arma ``detail_lines``)."""

    resolver = _Resolver(model, query)
    scope = resolver.scope_of(_binds(code), 0)
    if _uses_srw(code):
        scope = OTHER
        resolver._add(0, "SRW", "el disparador llama al paquete SRW de Oracle Reports")
    applied: list[str] = []
    shown = [query] if query in tables else sorted(descendants & set(tables))
    if query not in tables:
        applied.append(f"{query} no tiene tabla propia en el Word; el marco oculta también lo que imprimen "
                       + (", ".join(shown) if shown else "sus consultas hijas") + ".")
    for table in shown:
        applied += [f"{table}: {rule}" for rule in _table_rules(tables[table])]
    empty = all(tables[table].get("he") for table in shown) if shown else False
    target = shown[0] if len(shown) == 1 else query
    ignored = "El Word no evalúa este disparador de Reports. " + _IGNORED[scope]
    if scope in (CONSTANT, TOTAL):
        ignored += (" Coincide con Reports cuando la consulta no devuelve filas; difiere cuando devuelve "
                    "filas y la condición es falsa." if empty else
                    " La tabla se imprime aunque la condición sea falsa.")
    values = {
        "query": query,
        "empty": (f"Sin filas, {target} no se imprime." if empty else
                  f"Para que sin filas no se imprima, quite {target} de show_empty_tables."),
        "empty_total": (f"Sin filas, {target} ya no se imprime: solo falta el caso con filas y la condición falsa."
                        if empty else f"Quite {target} de show_empty_tables: sin filas no se imprimirá."),
    }
    options = [text.format(**values) for text in _OPTIONS[scope]] + [_REVIEWED]
    return {
        "object": f"{kind} {name}", "group": group, "query": query,
        "scope": scope, "scope_text": SCOPE_TEXT[scope],
        "code": (code or "").strip(),
        "references": resolver.lines,
        "externals": sorted(resolver.externals),
        "applied": applied,
        "ignored": ignored,
        "options": options,
        "fingerprint": fingerprint(code),
    }


def detail_lines(detail: dict[str, Any], indent: str = "  ") -> list[str]:
    """El detalle en texto, para la terminal."""

    lines = [f"{detail['object']} · grupo {detail['group']} · consulta {detail['query']} · "
             f"alcance: {detail['scope_text']}"]
    if detail.get("previous_review"):
        lines.append(f"Revisado antes con otro código («{detail['previous_review']}»): el disparador cambió.")
    lines.append("Disparador (RDF):")
    lines += [indent + line for line in detail["code"].splitlines() if line.strip()]
    lines.append("Referencias:")
    for item in detail["references"] or [{"depth": 0, "name": "—", "text": "no usa referencias :X"}]:
        pad = indent * (item["depth"] + 1)
        lines.append(f"{pad}:{item['name']}  {item['text']}")
        lines += [pad + indent + line for line in item.get("code", "").splitlines() if line.strip()]
    if detail["externals"]:
        lines.append(f"{indent}Funciones de la base: " + ", ".join(detail["externals"]))
    lines.append("Reglas y apariciones en el Word:")
    lines += [indent + "· " + text for text in detail["applied"]]
    lines.append("Qué puede cambiar en el PDF: " + detail["ignored"])
    lines.append("Qué puede hacer:")
    lines += [indent + "· " + text for text in detail["options"]]
    return lines
