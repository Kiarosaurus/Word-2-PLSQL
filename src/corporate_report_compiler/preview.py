"""Vista previa del reporte a partir del layout compilado, con datos de ejemplo.

No vuelve a leer el Word ni repite reglas del compilador: dibuja el ``layout.json`` que el
compilador ya produjo (el mismo que recibe RPT_LAYOUT en Oracle) con sus medidas en mm y pt,
la fuente Helvetica (Arial) e interlineado 1,2. Las páginas se arman en el navegador: encabezado
y pie en cada hoja, tablas que se parten por filas repitiendo su cabecera y {{PAGE}}/{{PAGES}}.

Tres juegos de datos ficticios y deterministas:

* ``normal``: pocas filas, textos cortos y grupos que cambian cada pocas filas.
* ``estres``: muchas filas, textos largos (Lorem Ipsum), números enormes y valores vacíos, para
  ver qué se corta, qué se desborda y cuántas páginas salen.
* ``extremo`` (ultra compresión): 200 filas, palabras sin espacios que no se pueden partir,
  números con todos sus dígitos y grupos de una sola fila (cada fila abre y cierra su grupo).

Es una aproximación: las condiciones (SHOW_IF, ROW_IF, filtros y fórmulas PL/SQL de Reports) no se
evalúan y el corte exacto de líneas y páginas lo decide RPT_LAYOUT; el PDF final se revisa en APEX.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
import html
import json
import re
from typing import Any

from .markers import VALUE_PATTERN


MODES = ("normal", "estres", "extremo")
LOREM = ("Lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore "
         "et dolore magna aliqua Ut enim ad minim veniam quis nostrud exercitation ullamco laboris nisi ut "
         "aliquip ex ea commodo consequat Duis aute irure dolor in reprehenderit in voluptate velit esse "
         "cillum dolore eu fugiat nulla pariatur").split()
_NUMERIC = re.compile(r"(^|_)(IMP|MONTO|MTO|SALDO|SAL|TOTAL|TOT|DOL|CANT|CANTIDAD|VALOR|PRECIO|IMPORTE|CUOTA|"
                      r"COSTO|DEUDA|INTERES|MORA|PAGO|ABONO|CARGO|DEBE|HABER|TASA|PORC|PCT|SUMA|NETO|BRUTO|"
                      r"CAPITAL|DESCUENTO|DSCTO|INGRESO|EGRESO|CS|MONEDA)(_|\d|$)|^CS_|^SUM_")
_INTEGER = re.compile(r"(^|_)(NRO|NUM|NUMERO|ANO|ANIO|MES|DIA|COD|ID|SEC|ITEM|ORDEN|CTA|CUENTA)(_|\d|$)")
_DATE = re.compile(r"(^|_)(FEC|FECHA|DATE|FCH)(_|\d|$)")
_DATE_MASK = re.compile(r"DD|MM|YY|RR|MON|HH|MI|SS", re.IGNORECASE)


# ---------------------------------------------------------------- datos de ejemplo
@dataclass
class Sample:
    """Filas ficticias de una consulta: los valores se calculan al pedirlos (por nombre de columna)."""

    query: str
    mode: str
    rows: int
    levels: list[list[str]] = field(default_factory=list)     # columnas de grupo, de afuera hacia adentro
    numeric: set[str] = field(default_factory=set)

    def __post_init__(self) -> None:
        sizes = {"normal": [8, 4, 2], "estres": [18, 7, 3], "extremo": [5, 1, 1]}[self.mode]
        self._level: dict[str, int] = {}
        for index, keys in enumerate(self.levels):
            for key in keys:
                self._level.setdefault(key, index)
        self._sizes = [sizes[min(index, len(sizes) - 1)] for index in range(len(self.levels))]

    def value(self, row: int, column: str) -> Any:
        column = column.upper()
        if self.mode == "extremo":
            return self._extreme(row, column)
        stress = self.mode == "estres"
        seed = sum(ord(char) for char in column)
        if column in self._level:
            group = row // self._sizes[self._level[column]] + 1
            if column in self.numeric or _INTEGER.search(column):
                return group * (10 ** (self._level[column] + 1)) + seed % 7
            return (f"{column.title()} {group} — " + " ".join(LOREM[(seed + group) % 20:][:12])) if stress \
                else f"{column.replace('_', ' ').title()} {group}"
        if stress and (row + seed) % 9 == 4:
            return None                                     # valores vacíos
        if column not in self.numeric and _DATE.search(column):          # FEC_PAGO es fecha, no importe
            return date(2026, 1, 1) + timedelta(days=(row * 9 + seed) % 360)
        if column in self.numeric or _NUMERIC.search(column):
            base = ((seed * 37 + row * 113) % 9000) / 7
            if stress:
                return round((9_876_543_210.99 - row * 1_234_567.25) * (-1 if row % 11 == 5 else 1), 2)
            return round(base + 10 * (row + 1), 2)
        if _DATE.search(column):
            return date(2026, 1, 1) + timedelta(days=(row * 9 + seed) % 360)
        if _INTEGER.search(column):
            return (row + 1) * (999_999 if stress else 1) + (seed % 50 if not stress else 0)
        if stress:
            start = (row * 7 + seed) % len(LOREM)
            words = (LOREM[start:] + LOREM)[:14 + (row * 5 + seed) % 22]
            return " ".join(words).capitalize()
        if row % 7 == 6 and seed % 3 == 0:
            return None
        return " ".join((LOREM[(seed + row) % 30:] + LOREM)[:2]).capitalize() + f" {row + 1}"


    def _extreme(self, row: int, column: str) -> Any:
        seed = sum(ord(char) for char in column)
        if column in self._level:
            group = row // self._sizes[self._level[column]] + 1
            if column in self.numeric or _INTEGER.search(column):
                return 10 ** 9 + group
            return f"{column}_{group:06d}_" + "X" * 40           # sin espacios: no se puede partir
        if row % 13 == 7:
            return None
        if column not in self.numeric and _DATE.search(column):
            return date(2026, 12, 31)
        if column in self.numeric or _NUMERIC.search(column):
            return -99_999_999_999_999.99 if row % 2 else 99_999_999_999_999.99
        if _DATE.search(column):
            return date(2026, 12, 31)
        if _INTEGER.search(column):
            return 9_999_999_999
        return ("W" * 60) if (row + seed) % 2 else ("MMMMMMMMMM" + "".join(LOREM[(seed + row) % 30:][:3]).upper() * 3)


def _levels(block: dict[str, Any]) -> list[list[str]]:
    """Columnas de grupo de una tabla de datos, de la más externa a la más interna."""

    found: list[list[str]] = []
    for row in block.get("hd", []):
        if row.get("g"):
            found.append([str(key).upper() for key in row["g"]])
    for footer in ([block["gf"]] if "gf" in block else []) + list(block.get("gfs", [])):
        found.append([str(key).upper() for key in footer.get("g", [])])
    levels: list[list[str]] = []
    for keys in sorted(found, key=len):
        new = [key for key in keys if all(key not in level for level in levels)]
        if new:
            levels.append(new)
    return levels


def _numeric_columns(definition: dict[str, Any]) -> dict[str, set[str]]:
    """Columnas que el layout suma, promedia o muestra con máscara numérica (deben ser números)."""

    found: dict[str, set[str]] = {}
    dump = json.dumps(definition.get("layout", {}), ensure_ascii=False)
    for match in VALUE_PATTERN.finditer(dump):
        kind, name, mask = match.group(1), match.group(2), match.group(3) or ""
        if "." not in name:
            continue
        query, column = name.split(".", 1)
        if kind in {"SUM", "AVG"} or (mask and re.search(r"[90]", mask) and not _DATE_MASK.search(mask)):
            found.setdefault(query, set()).add(column)
    return found


# ---------------------------------------------------------------- formato
def _format(value: Any, mask: str | None) -> str:
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        if mask and _DATE_MASK.search(mask):
            text = mask.upper().replace("FM", "")
            moment = value if isinstance(value, datetime) else datetime(value.year, value.month, value.day)
            for token, part in (("HH24", f"{moment.hour:02d}"), ("HH12", f"{(moment.hour % 12) or 12:02d}"),
                                ("HH", f"{(moment.hour % 12) or 12:02d}"), ("MI", f"{moment.minute:02d}"),
                                ("SS", f"{moment.second:02d}"), ("AM", "AM" if moment.hour < 12 else "PM"),
                                ("PM", "AM" if moment.hour < 12 else "PM"),
                                ("YYYY", f"{value.year:04d}"), ("RRRR", f"{value.year:04d}"),
                                ("MON", ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT",
                                         "NOV", "DIC"][value.month - 1]),
                                ("YY", f"{value.year % 100:02d}"), ("MM", f"{value.month:02d}"),
                                ("DD", f"{value.day:02d}")):
                text = text.replace(token, part)
            return text
        return value.strftime("%d/%m/%Y")
    if isinstance(value, (int, float)):
        if mask and re.search(r"[90]", mask):
            upper = mask.upper().replace("FM", "")
            parts = re.split(r"[.D]", upper, maxsplit=1)
            decimals = len(re.sub(r"[^90]", "", parts[1])) if len(parts) > 1 else 0
            grouped = "," in upper or "G" in upper
            text = f"{value:{',' if grouped else ''}.{decimals}f}"
            return text
        if isinstance(value, float) and not value.is_integer():
            return f"{value:.2f}"
        return str(int(value)) if isinstance(value, float) else str(value)
    return str(value)


# ---------------------------------------------------------------- dibujo
class _Renderer:
    def __init__(self, definition: dict[str, Any], mode: str) -> None:
        self.definition = definition
        self.mode = mode
        self.numeric = _numeric_columns(definition)
        self.samples: dict[str, Sample] = {}
        self.parameters = {str(p.get("name", "")).upper(): p for p in definition.get("parameters", [])}
        self.constants = {str(k).upper(): v for k, v in (definition.get("constants") or {}).items()}
        self.tokens = 0

    def sample(self, query: str, levels: list[list[str]] | None = None) -> Sample:
        query = query.upper()
        if query not in self.samples or (levels and not self.samples[query].levels):
            rows = {"normal": 12 if levels else 8, "estres": 60, "extremo": 200}[self.mode]
            self.samples[query] = Sample(query, self.mode, rows, levels or [], self.numeric.get(query, set()))
        return self.samples[query]

    # ---- texto
    def text(self, value: str, scope: dict[str, Any]) -> str:
        output, previous = [], 0
        for match in re.finditer(r"\{\{\s*([A-Z_]+)\s*(?::\s*([^{}|]*?))?\s*(?:\|([^{}]*))?\}\}", value):
            output.append(html.escape(value[previous:match.start()]))
            previous = match.end()
            output.append(self.token(match.group(1), (match.group(2) or "").strip().upper(), match.group(3), scope))
        output.append(html.escape(value[previous:]))
        return "".join(output)

    def token(self, kind: str, name: str, mask: str | None, scope: dict[str, Any]) -> str:
        self.tokens += 1
        title = f' title="{html.escape(kind + (":" + name if name else ""))}"'
        if kind in {"PAGE", "PAGES"}:
            return f'<span class="builtin" data-builtin="{kind}">1</span>'
        if kind == "REPORT_TITLE":
            return html.escape(str(self.definition.get("report", {}).get("title", "")))
        if kind == "APP_USER":
            return "USUARIO"
        if kind == "GENERATED_AT":
            return html.escape(_format(datetime(2026, 12, 5, 9, 30), mask or "DD/MM/YYYY"))
        if kind == "LABEL":
            return ""                                        # rótulo condicional: el texto ya está en la línea
        if "." in name:
            query, column = name.split(".", 1)
        elif name in self.parameters:
            default = self.parameters[name].get("default")
            shown = default if default is not None else f"«{name}»"
            return f'<span class="value"{title}>{html.escape(_format(shown, mask))}</span>'
        elif name in self.constants:
            return html.escape(str(self.constants[name]))
        else:
            query, column = scope.get("query") or "", name
        if kind in {"SUM", "AVG", "COUNT"}:
            rows = scope.get("rows") if scope.get("query") == query and scope.get("rows") is not None \
                else range(self.sample(query).rows)
            sample = self.sample(query)
            values = [sample.value(row, column) for row in rows]
            values = [value for value in values if isinstance(value, (int, float))]
            result: Any = (len(values) if kind == "COUNT" else
                           round(sum(values), 2) if kind == "SUM" else
                           round(sum(values) / len(values), 2) if values else None)
            return f'<span class="value"{title}>{html.escape(_format(result, mask))}</span>'
        row = scope.get("row", 0) if scope.get("query") == query else 0
        value = self.sample(query).value(row, column)
        return f'<span class="value"{title}>{html.escape(_format(value, mask))}</span>'

    def paragraph(self, node: dict[str, Any], scope: dict[str, Any]) -> str:
        style = [f"text-align:{ {'C': 'center', 'R': 'right', 'J': 'justify'}.get(node.get('al'), 'left') }",
                 f"margin:{node.get('bf', 0)}mm {node.get('ri', 0)}mm {node.get('af', 0)}mm {node.get('li', 0)}mm"]
        if node.get("fi"):
            style.append(f"text-indent:{node['fi']}mm")
        lines = []
        for line in node.get("ln", []):
            if not line or not any((run.get("t") or run.get("img")) for run in line):
                lines.append(f'<div class="ln" style="font-size:{node.get("es", 10)}pt">&#8203;</div>')
                continue
            runs = []
            size = max([float(run.get("s") or node.get("es") or 10) for run in line if "img" not in run] or [10])
            for run in line:
                if "img" in run:
                    runs.append(f'<span class="image">imagen {html.escape(str(run["img"]))}</span>')
                    continue
                css = [f"font-size:{run.get('s', 10)}pt"]
                flags = int(run.get("f") or 0)
                if flags & 1:
                    css.append("font-weight:bold")
                if flags & 2:
                    css.append("font-style:italic")
                if re.fullmatch(r"[0-9A-Fa-f]{6}", str(run.get("c") or "")):
                    css.append(f"color:#{run['c']}")
                decoration = " ".join(name for key, name in (("u", "underline"), ("x", "line-through")) if run.get(key))
                if decoration:
                    css.append(f"text-decoration:{decoration}")
                runs.append(f'<span style="{";".join(css)}">{self.text(run.get("t", ""), scope)}</span>')
            lines.append(f'<div class="ln" style="font-size:{size}pt">' + "".join(runs) + "</div>")
        if node.get("im"):
            lines.append('<div class="ln"><span class="image">imagen flotante</span></div>')
        return f'<div class="p" style="{";".join(style)}">' + "".join(lines) + "</div>"

    # ---- tablas
    @staticmethod
    def _border(cell: dict[str, Any]) -> list[str]:
        css = []
        for side_name, border in (cell.get("b") or {}).items():
            direction = {"t": "top", "b": "bottom", "l": "left", "r": "right"}.get(side_name)
            if not direction or not isinstance(border, list) or len(border) not in {2, 3}:
                continue
            style = border[2] if len(border) == 3 else "single"
            css_style = {"dotted": "dotted", "dashed": "dashed", "dashSmallGap": "dashed", "dotDash": "dashed",
                         "dotDotDash": "dashed", "double": "double", "triple": "double"}.get(style, "solid")
            color = str(border[1])
            if re.fullmatch(r"[0-9A-Fa-f]{6}", color):
                css.append(f"border-{direction}:{float(border[0]):g}pt {css_style} #{color}")
        return css

    def row(self, row: dict[str, Any], block: dict[str, Any], scope: dict[str, Any], role: str,
            level: int | None = None) -> str:
        widths = block.get("w") or []
        pad = (block.get("pd") or [1.9, 0, 1.9, 0]) + [0, 0, 0, 0]
        height = row.get("h") or 0
        rule = row.get("hr", "auto")
        cells = []
        for cell in row.get("cs", []):
            start, span = int(cell.get("c", 0)), int(cell.get("sp", 1) or 1)
            width = sum(widths[start:start + span]) if widths else 0
            css = [f"width:{width:.2f}mm", f"padding:{pad[1]}mm {pad[2]}mm {pad[3]}mm {pad[0]}mm",
                   f"vertical-align:{ {'C': 'middle', 'B': 'bottom'}.get(cell.get('va'), 'top') }"]
            css += self._border(cell)
            if re.fullmatch(r"[0-9A-Fa-f]{6}", str(cell.get("fl") or "")):
                css.append(f"background-color:#{cell['fl']}")
            if height and rule in {"exact", "atLeast"}:
                css.append(f"height:{height}mm")
            inner = "".join(self.paragraph(p, scope) for p in cell.get("ps", []))
            if rule == "exact" or cell.get("clip"):
                inner = f'<div class="clip" style="{f"max-height:{height}mm;" if rule == "exact" and height else ""}">{inner}</div>'
            attrs = f' colspan="{span}"' if span > 1 else ""
            if cell.get("rs"):
                attrs += f' rowspan="{int(cell["rs"])}"'
            cells.append(f'<td{attrs} style="{html.escape(";".join(css))}">{inner}</td>')
        flags = " ".join(flag for flag, on in (("repeat", role == "head" and not row.get("ho")),
                                                ("grouprepeat", role == "group" and row.get("gh"))) if on)
        level_attr = f' data-level="{level}"' if level is not None else ""
        if row.get("kr"):
            level_attr += f' data-keep="{int(row["kr"])}"'                # {{KEEP}} entre filas
        return f'<tr data-role="{role}"{level_attr} class="{flags}">' + "".join(cells) + "</tr>"

    def table(self, block: dict[str, Any]) -> str:
        widths = block.get("w") or []
        total = sum(widths)
        cols = "".join(f'<col style="width:{width:.2f}mm">' for width in widths)
        rows: list[str] = []
        query = (block.get("q") or "").upper()
        if block.get("k") == "D" and query:
            levels = _levels(block)
            sample = self.sample(query, levels)
            headers = [row for row in block.get("hd", []) if not row.get("g")]
            groups = [row for row in block.get("hd", []) if row.get("g")]
            footers = ([block["gf"]] if "gf" in block else []) + list(block.get("gfs", []))
            footers.sort(key=lambda footer: -len(footer.get("g", [])))      # del más interno al más externo
            everything = list(range(sample.rows))
            rows += [self.row(row, block, {"query": query, "row": 0, "rows": everything}, "head") for row in headers]

            def key(row_index: int, keys: list[str]) -> tuple:
                return tuple(sample.value(row_index, column) for column in keys)

            for index in everything:
                scope = {"query": query, "row": index}
                for level, group in enumerate(groups):
                    keys = [str(column).upper() for column in group["g"]]
                    if index == 0 or key(index, keys) != key(index - 1, keys):
                        rows.append(self.row(group, block, scope, "group", level))
                if block.get("bd"):
                    rows.append(self.row(block["bd"], block, scope, "detail"))
                for footer in footers:
                    keys = [str(column).upper() for column in footer.get("g", [])]
                    if index + 1 == sample.rows or key(index + 1, keys) != key(index, keys):
                        first = index
                        while first > 0 and key(first - 1, keys) == key(index, keys):
                            first -= 1
                        members = list(range(first, index + 1))
                        rows += [self.row(row, block, {"query": query, "row": index, "rows": members}, "groupfoot")
                                 for row in footer.get("rs", [])]
            rows += [self.row(row, block, {"query": query, "row": sample.rows - 1, "rows": everything}, "foot")
                     for row in block.get("ft", [])]
        else:
            rows += [self.row(row, block, {"query": query or None, "row": 0}, "layout")
                     for row in block.get("rs", block.get("rows", []))]
        kind = "data" if block.get("k") == "D" else "grid"
        title = f' title="Tabla de datos {html.escape(query)}"' if kind == "data" else ""
        return (f'<table class="{kind}" style="margin-left:{block.get("x", 0)}mm;width:{total:.2f}mm"{title}>'
                f"<colgroup>{cols}</colgroup><tbody>{''.join(rows)}</tbody></table>")

    def blocks(self, nodes: list[dict[str, Any]]) -> str:
        out = []
        open_side = False
        for node in nodes:
            side = node.get("side")
            if side and side.get("start"):
                out.append('<div class="block side">')
                open_side = True
            if node.get("k") == "P":
                content = self.paragraph(node, {})
            elif node.get("k") in {"D", "G"}:
                content = self.table(node)
            else:
                continue
            if open_side and side:
                out.append(f'<div class="lane" data-side-id="{html.escape(str(side.get("id", "")))}" '
                           f'data-side-lane="{side.get("lane", 0)}" data-side-after="{html.escape(str(side.get("after", "")))}" '
                           f'data-x="{side.get("x", 0)}" data-w="{side.get("width", 0)}" '
                           f'data-before="{side.get("before", 0) or 0}" data-tail="{side.get("tail", 0) or 0}">{content}</div>')
            elif open_side:
                out.append(f'<div class="lane">{content}</div>')
            else:
                keep = f' data-keep="{int(node["kg"])}"' if node.get("kg") else ""     # {{KEEP}} entre bloques
                out.append(f'<div class="block{" data" if node.get("k") == "D" else ""}"{keep}>{content}</div>')
            if side and side.get("end"):
                out.append("</div>")
                open_side = False
        if open_side:
            out.append("</div>")
        return "".join(out)


def _simple(definition: dict[str, Any], mode: str) -> str:
    """Modo tabla (APEX_DATA_EXPORT): título, columnas y filas de ejemplo."""

    columns = definition.get("columns", [])
    sample = Sample("MAIN", mode, {"normal": 8, "estres": 60, "extremo": 200}[mode])
    head = "".join(f"<th>{html.escape(str(col.get('heading', col.get('name', ''))))}</th>" for col in columns)
    body = "".join("<tr>" + "".join(f"<td>{html.escape(_format(sample.value(row, col.get('name', '')), None))}</td>"
                                    for col in columns) + "</tr>" for row in range(sample.rows))
    title = html.escape(str(definition.get("report", {}).get("title_value") or definition.get("report", {}).get("title", "")))
    return (f'<div class="block"><h1 class="simple-title">{title}</h1></div>'
            f'<div class="block data"><table class="data simple"><tbody><tr data-role="head" class="repeat">{head}</tr>'
            + body.replace("<tr>", '<tr data-role="detail">') + "</tbody></table></div>")


def render(definition: dict[str, Any], mode: str = "normal", *, title: str = "") -> str:
    """HTML completo de la vista previa (sin recursos externos)."""

    if mode not in MODES:
        raise ValueError(f"Modo de vista previa desconocido: {mode}")
    layout = definition.get("layout")
    renderer = _Renderer(definition, mode)
    if layout:
        page = layout.get("page") or {}
        header = renderer.blocks(layout.get("header", []))
        footer = renderer.blocks(layout.get("footer", []))
        body = renderer.blocks(layout.get("body", []))
        bottom = renderer.blocks(layout.get("bottom", [])) if layout.get("bottom") else ""
    else:
        page = {"w": 297.0, "h": 210.0, "mt": 15, "mb": 15, "ml": 15, "mr": 15, "hd": 8, "fd": 8}
        header, footer, body, bottom = "", "", _simple(definition, mode), ""
    geometry = {key: float(page.get(key, default)) for key, default in
                (("w", 210), ("h", 297), ("mt", 25), ("mb", 25), ("ml", 15), ("mr", 15), ("hd", 12), ("fd", 12))}
    label = {"normal": "Datos normales", "estres": "Estrés: textos largos, números enormes, muchas filas",
             "extremo": "Extremo: 200 filas, palabras sin espacios, máximos dígitos, grupos de una fila"}[mode]
    return _PAGE.replace("__TITLE__", html.escape(title or "Vista previa")) \
        .replace("__GEOMETRY__", json.dumps(geometry)) \
        .replace("__MODE__", html.escape(label)) \
        .replace("__HEADER__", header).replace("__FOOTER__", footer) \
        .replace("__BODY__", body).replace("__BOTTOM__", bottom)


def element_count(html_text: str) -> int:
    return html_text.count('class="value"') + html_text.count("<table")


_PAGE = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><title>__TITLE__</title>
<style>
  * { box-sizing: border-box; }
  html, body { margin: 0; background: #eceef1; font-family: Arial, Helvetica, sans-serif; color: #000; }
  .bar { position: sticky; top: 0; z-index: 2; display: flex; flex-wrap: wrap; gap: 2px 12px; align-items: baseline;
         padding: 7px 12px; font: 12px "Segoe UI", Arial, sans-serif; color: #5d646d; background: #fff;
         border-bottom: 1px solid #d6dade; }
  .bar b { font: 600 13px Bahnschrift, "Segoe UI", sans-serif; color: #1f1f1f; }
  #summary { color: #1f1f1f; }
  #pages { padding: 14px 0 30px; transform-origin: top left; }
  .sheet { position: relative; background: #fff; margin: 0 auto 14px; box-shadow: 0 1px 4px rgba(0,0,0,.18); overflow: hidden; }
  .sheet .num { position: absolute; right: 2mm; bottom: 1mm; font: 8pt Arial; color: #b9b5ad; }
  .zone { position: absolute; }
  .zone.body { overflow: visible; }
  .overflow { outline: 2px dashed #b3261e; outline-offset: -1px; }
  #source, #measure { position: absolute; left: -10000px; top: 0; visibility: hidden; }
  .p { line-height: 1.2; }
  .ln { line-height: 1.2; min-height: 1.2em; white-space: pre-wrap; overflow-wrap: anywhere; }
  table { border-collapse: collapse; table-layout: fixed; }
  td { overflow-wrap: anywhere; }
  .clip { overflow: hidden; white-space: nowrap; }
  .clip .ln { white-space: nowrap; }
  .value { background: rgba(36, 80, 143, .07); }
  .image { display: inline-block; padding: 2mm 3mm; border: 1px dashed #8a8f96; color: #6b7076; font-size: 7pt; }
  .piece { position: absolute; display: flow-root; }
  #measure { display: flow-root; }
  .note { flex-basis: 100%; font: 11px "Segoe UI", Arial, sans-serif; color: #8b929b; }
</style></head>
<body>
<div class="bar"><b>__MODE__</b><span id="summary"></span>
  <span class="note">Aproximación: condiciones y fórmulas PL/SQL no se evalúan; el PDF final se revisa en APEX.</span></div>
<div id="pages"></div>
<div id="source">
  <div id="src-header">__HEADER__</div>
  <div id="src-footer">__FOOTER__</div>
  <div id="src-body">__BODY__</div>
  <div id="src-bottom">__BOTTOM__</div>
</div>
<div id="measure"></div>
<script>
(function () {
  const G = __GEOMETRY__;
  const probe = document.createElement("div");
  probe.style.height = "100mm";
  document.getElementById("measure").append(probe);
  const PX = probe.getBoundingClientRect().height / 100;          // px por mm
  probe.remove();
  const mm = (value) => value * PX;
  const width = G.w - G.ml - G.mr;

  function measure(html) {
    const box = document.getElementById("measure");
    box.style.width = mm(width) + "px";
    box.innerHTML = html;
    const height = box.getBoundingClientRect().height / PX;
    box.innerHTML = "";
    return height;
  }

  const headerHtml = document.getElementById("src-header").innerHTML;
  const footerHtml = document.getElementById("src-footer").innerHTML;
  const headerH = headerHtml.trim() ? measure(headerHtml) : 0;
  const footerH = footerHtml.trim() ? measure(footerHtml) : 0;
  const top = Math.max(G.mt, G.hd + headerH);
  const limit = Math.min(G.h - G.mb, G.h - G.fd - footerH);
  const usable = limit - top;
  const pages = document.getElementById("pages");
  const sheets = [];

  function newSheet() {
    const sheet = document.createElement("div");
    sheet.className = "sheet";
    sheet.style.width = mm(G.w) + "px";
    sheet.style.height = mm(G.h) + "px";
    const zone = (cls, y, h, html) => {
      const el = document.createElement("div");
      el.className = "zone " + cls;
      el.style.left = mm(G.ml) + "px";
      el.style.width = mm(width) + "px";
      el.style.top = mm(y) + "px";
      if (h !== null) el.style.height = mm(h) + "px";
      if (html) el.innerHTML = html;
      sheet.append(el);
      return el;
    };
    zone("header", G.hd, null, headerHtml);
    zone("footer", G.h - G.fd - footerH, null, footerHtml);
    const body = zone("body", top, usable, "");
    const num = document.createElement("div");
    num.className = "num";
    sheet.append(num);
    pages.append(sheet);
    sheets.push(sheet);
    return body;
  }

  // Mismo recorrido que RPT_LAYOUT: un cursor (hoja, y); cada fila o bloque pide su alto con ensure()
  // y salta de hoja si no cabe y la hoja ya tiene algo. Las columnas laterales vuelven a la hoja y altura
  // donde empieza su carril (o termina la tabla AFTER) y el grupo sigue donde termina la más larga.
  const bodies = [newSheet()];
  const box = document.getElementById("measure");
  const SLACK = 0.2;
  let page = 0, y = 0;

  function nextPage() {
    page += 1;
    if (page >= bodies.length) bodies.push(newSheet());
    y = 0;
  }
  function ensure(h) { if (y + h > usable + SLACK && y > 0.01) nextPage(); }
  function heightOf(el, w) {                         // alto en mm, con márgenes
    box.style.width = mm(w) + "px";
    box.replaceChildren(el);
    const h = box.getBoundingClientRect().height / PX;
    box.replaceChildren();
    return h;
  }
  function piece(el, x, w) {
    const div = document.createElement("div");
    div.className = "piece";
    div.style.left = mm(x) + "px";
    div.style.width = mm(w) + "px";
    div.style.top = mm(y) + "px";
    div.append(el);
    bodies[page].append(div);
    return div;
  }

  function drawTable(table, x, w) {
    const rows = Array.from(table.tBodies[0].rows);
    box.style.width = mm(w) + "px";
    box.replaceChildren(table);                      // una sola medición para todas las filas
    const heights = rows.map((row) => row.getBoundingClientRect().height / PX);
    const frame = Math.max(0, table.getBoundingClientRect().height / PX - heights.reduce((a, b) => a + b, 0));
    box.replaceChildren();
    const at = new Map(rows.map((row, index) => [row, index]));
    const repeat = rows.filter((row) => row.dataset.role === "head" && row.classList.contains("repeat"));
    const groupRepeat = {};                          // nivel -> último título de grupo que se repite
    let tbody, holder, placed = 0, pastHead = false;

    const begin = (repeats) => {
      const shell = table.cloneNode(false);
      const cols = table.querySelector("colgroup");
      if (cols) shell.append(cols.cloneNode(true));
      tbody = document.createElement("tbody");
      shell.append(tbody);
      holder = piece(shell, x, w);
      y += frame;
      placed = 0;
      if (!repeats) return;
      const again = repeat.concat(Object.keys(groupRepeat).map(Number).sort((a, b) => a - b)
        .filter((key) => key < repeats).map((key) => groupRepeat[key]));
      for (const row of again) { tbody.append(row.cloneNode(true)); y += heights[at.get(row)]; }
    };
    const breakPage = (level) => {
      if (!tbody.rows.length) holder.remove();
      nextPage();
      begin(pastHead ? level : 0);
    };

    begin(0);
    for (let first = 0; first < rows.length;) {
      let last = first;                              // las combinaciones verticales van juntas
      for (let j = first; j <= last && j < rows.length; j++) {
        for (const cell of rows[j].cells) if (cell.rowSpan > 1) last = Math.max(last, j + cell.rowSpan - 1);
      }
      last = Math.min(last, rows.length - 1);
      const lead = rows[first];
      const level = lead.dataset.role === "group" ? Number(lead.dataset.level) : Infinity;
      if (level !== Infinity) {
        for (const key of Object.keys(groupRepeat)) if (Number(key) >= level) delete groupRepeat[key];
      }
      let h = 0;
      for (let j = first; j <= last; j++) h += heights[j];
      const canBreak = () => placed > 0 || (tbody.rows.length === 0 && Number.parseFloat(holder.style.top) > 0.01);
      if (lead.dataset.keep) {                       // {{KEEP}}: si caben en una hoja vacía, saltan juntas
        let keep = 0;
        for (let j = first; j < Math.min(rows.length, first + Number(lead.dataset.keep)); j++) keep += heights[j];
        if (keep <= usable && y + keep > usable + SLACK && canBreak()) breakPage(level);
      }
      if (y + h > usable + SLACK && canBreak()) breakPage(level);
      for (let j = first; j <= last; j++) tbody.append(rows[j]);
      if (y + h > usable + SLACK) holder.classList.add("overflow");      // no cabe ni en una hoja
      y += h;
      if (lead.dataset.role !== "head") { placed += 1; pastHead = true; }
      if (level !== Infinity && lead.classList.contains("grouprepeat")) groupRepeat[level] = lead;
      first = last + 1;
    }
  }

  function drawContent(el, x, w) {
    const table = el.tagName === "TABLE" ? el : el.querySelector(":scope > table");
    if (table) { drawTable(table, x, w); return; }
    const h = heightOf(el, w);
    ensure(h);
    const holder = piece(el, x, w);
    if (y + h > usable + SLACK) holder.classList.add("overflow");
    y += h;
  }

  function drawSide(group) {
    const later = (a, b) => (a.page > b.page || (a.page === b.page && a.y >= b.y)) ? a : b;
    const origin = { page, y };
    const lanes = {}, ends = {};
    let furthest = origin;
    for (const lane of Array.from(group.children)) {
      let start = origin;
      if (lanes[lane.dataset.sideLane]) start = later(start, lanes[lane.dataset.sideLane]);
      if (lane.dataset.sideAfter && ends[lane.dataset.sideAfter]) start = later(start, ends[lane.dataset.sideAfter]);
      page = start.page;
      y = start.y;
      const before = Number(lane.dataset.before || 0), tail = Number(lane.dataset.tail || 0);
      ensure(before);
      y += before;
      const content = lane.firstElementChild;
      if (content) drawContent(content, Number(lane.dataset.x || 0), Number(lane.dataset.w || width));
      ensure(tail);
      y += tail;
      const finish = { page, y };
      lanes[lane.dataset.sideLane] = finish;
      ends[lane.dataset.sideId] = finish;
      furthest = later(furthest, finish);
    }
    page = furthest.page;
    y = furthest.y;
  }

  const source = Array.from(document.getElementById("src-body").children);
  source.forEach((block, index) => {
    if (block.dataset.keep) {
      const group = source.slice(index, index + Number(block.dataset.keep));
      const h = group.reduce((sum, item) => sum + heightOf(item.cloneNode(true), width), 0);
      if (h <= usable) ensure(h);
    }
    if (block.classList.contains("side")) drawSide(block);
    else drawContent(block, 0, width);
  });
  const bottom = document.getElementById("src-bottom");
  if (bottom.children.length) {                      // {{REPORT_BOTTOM}}: al pie de la última hoja
    const wrap = document.createElement("div");
    for (const block of Array.from(bottom.children)) wrap.append(block);
    const h = heightOf(wrap, width);
    if (y + h > usable + SLACK) nextPage();
    y = Math.max(0, usable - h);
    piece(wrap, 0, width);
  }

  const total = sheets.length;
  sheets.forEach((sheet, index) => {
    for (const span of sheet.querySelectorAll('[data-builtin="PAGE"]')) span.textContent = index + 1;
    for (const span of sheet.querySelectorAll('[data-builtin="PAGES"]')) span.textContent = total;
    sheet.querySelector(".num").textContent = `${index + 1} / ${total}`;
  });
  const overflow = document.querySelectorAll("#pages .overflow").length;
  document.getElementById("summary").textContent = `${total} ${total === 1 ? "página" : "páginas"}` +
    (overflow ? ` · ${overflow} ${overflow === 1 ? "bloque no cabe" : "bloques no caben"} en una hoja (borde rojo)` : "");
  document.getElementById("source").remove();

  function fit() {                                   // ajustar al ancho de la ventana
    const scale = Math.min(1, (window.innerWidth - 16) / (mm(G.w) + 16));
    pages.style.zoom = scale;
  }
  fit();
  window.addEventListener("resize", fit);
})();
</script>
</body></html>
"""
