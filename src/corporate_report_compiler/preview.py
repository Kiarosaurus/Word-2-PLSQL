"""Vista previa del reporte a partir del layout compilado, con datos de ejemplo.

No vuelve a leer el Word ni repite reglas del compilador: dibuja el ``layout.json`` que el
compilador ya produjo (el mismo que recibe RPT_LAYOUT en Oracle) **con el mismo algoritmo que
RPT_LAYOUT usa en APEX** (``sql/modo_layout/rpt_layout.pkb``):

* los anchos de Helvetica de RPT_PDF (WinAnsi, en milésimas de em) para cortar las líneas
  palabra por palabra, las palabras sin espacios letra por letra y recortar las celdas «clip»;
* interlineado 1,2 del tamaño mayor del renglón, márgenes de celda, alineación vertical y
  filas de alto exacto que crecen si el dato no entra (el PDF no recorta texto);
* un párrafo de solo marcadores que quedan vacíos no ocupa alto;
* el recorrido del cuerpo: cada fila o bloque pide su alto y salta de hoja si no cabe; las
  cabeceras se repiten, el título del grupo viaja con su primer detalle, GROUP_END_BREAK en uno o varios niveles
  abre hoja nueva por grupo, los cierres repiten los títulos GROUP_REPEAT, GROUP_BOTTOM va al pie,
  {{KEEP}}, columnas laterales, {{REPORT_BOTTOM}} y {{PAGE}}/{{PAGES}} en encabezado y pie;
* los números con TO_CHAR de Oracle (``TM9`` sin máscara, ``###`` si no entran en la máscara).

Cada hoja se dibuja como el PDF: cada texto en su posición (mm), sin que el navegador vuelva a
partir líneas. Una prueba compara la tabla de anchos con la de ``rpt_pdf.pkb``.

Tres juegos de datos ficticios y deterministas:

* ``normal``: pocas filas, textos cortos y grupos que cambian cada pocas filas.
* ``estres``: muchas filas, textos largos (Lorem Ipsum), números enormes y valores vacíos, para
  ver qué se corta, qué se desborda y cuántas páginas salen.
* ``extremo`` (ultra compresión): 200 filas, palabras sin espacios que no se pueden partir,
  números con todos sus dígitos y grupos de una sola fila (cada fila abre y cierra su grupo).

Lo que no se puede saber sin la base: los datos reales, las condiciones (SHOW_IF_NONZERO, SHOW_IF_PARAM, filtros)
y las fórmulas PL/SQL de Reports; esas filas se muestran siempre.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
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

# ---------------------------------------------------------------- medidas de RPT_PDF / RPT_LAYOUT
PT_TO_MM = 25.4 / 72
CLIP_MARGIN = 0.000001
SLACK = 0.01                       # como «g_y > g_top + 0.01» de RPT_LAYOUT
# Anchos de Helvetica / Helvetica-Bold (WinAnsi 32..255, milésimas de em): los de rpt_pdf.pkb.
# La cursiva usa los mismos anchos que su variante recta.
WIDTHS_REGULAR = tuple(int(value) for value in (
    "278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,"
    "556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,"
    "778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,"
    "222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,0,556,0,222,556,"
    "333,1000,556,556,333,1000,667,333,1000,0,611,0,0,222,222,333,333,350,556,1000,333,1000,500,333,944,"
    "0,500,667,278,333,556,556,556,556,260,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,"
    "537,333,333,333,365,556,834,834,834,611,667,667,667,667,667,667,1000,722,667,667,667,667,278,278,"
    "278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,"
    "500,556,556,556,556,278,278,278,278,556,556,556,556,556,556,556,549,611,556,556,556,556,500,556,500"
).split(","))
WIDTHS_BOLD = tuple(int(value) for value in (
    "278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,"
    "556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,"
    "722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,"
    "556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584,0,556,0,278,556,500,"
    "1000,556,556,333,1000,667,333,1000,0,611,0,0,278,278,500,500,350,556,1000,333,1000,556,333,944,0,"
    "500,667,278,333,556,556,556,556,280,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,556,"
    "333,333,333,365,556,834,834,834,611,722,722,722,722,722,722,1000,722,667,667,667,667,278,278,278,"
    "278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,556,"
    "556,556,556,556,278,278,278,278,611,611,611,611,611,611,611,549,611,611,611,611,611,556,611,556"
).split(","))
# Marcas invisibles (código < 32: RPT_PDF no les da ancho) que rodean cada dato, para resaltarlo.
_OPEN, _CLOSE = "\x01", "\x02"


def text_width_mm(text: str, bold: bool, size: float) -> float:
    """Como RPT_PDF.TEXT_WIDTH_MM: WinAnsi (lo que no existe es «?») y la tabla de anchos."""

    if not text:
        return 0.0
    table = WIDTHS_BOLD if bold else WIDTHS_REGULAR
    total = sum(table[code - 32] for code in text.encode("cp1252", errors="replace") if code >= 32)
    return total * size / 1000 * PT_TO_MM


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


# ---------------------------------------------------------------- formato (TO_CHAR de Oracle)
_MONTHS = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]


def _number_mask(value: float, mask: str) -> str | None:
    """TRIM(TO_CHAR(n, mask)) con separadores «.,»; None si la máscara usa algo que no se imita."""

    upper = mask.upper()
    fm = "FM" in upper
    pattern = upper.replace("FM", "").replace("G", ",").replace("D", ".")
    if re.search(r"[^90,.$\s]", pattern):
        return None
    integer_part, _, decimal_part = pattern.partition(".")
    decimals = sum(1 for char in decimal_part if char in "90")
    amount = Decimal(repr(float(value))).copy_abs().quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    whole, _, fraction = f"{amount:f}".partition(".")
    digits = whole.lstrip("0")
    positions = [index for index, char in enumerate(integer_part) if char in "90"]
    if len(digits) > len(positions):
        return "#" * (len(pattern) + 1)
    forced = next((len(positions) - n for n, index in enumerate(positions) if integer_part[index] == "0"), 0)
    shown = max(len(digits), forced)
    if not shown and not decimals and "." not in pattern:
        shown, digits = 1, "0"
    digits = digits.rjust(shown, "0")
    text, used = "", 0
    for char in reversed(integer_part):
        if used >= shown:
            if char not in "90,":
                text = char + text
            continue
        if char in "90":
            text = digits[len(digits) - 1 - used] + text
            used += 1
        else:
            text = char + text
    if "." in pattern:
        fraction = fraction.ljust(decimals, "0")
        if fm:
            nines = [char for char in decimal_part if char in "90"]
            while fraction and nines and nines[-1] == "9" and fraction[-1] == "0":
                fraction, nines = fraction[:-1], nines[:-1]
        text += "." + fraction
    return ("-" if value < 0 and amount != 0 else "") + text.strip()


def _tm9(value: float | int) -> str:
    """TO_CHAR(n, 'TM9'): sin ceros de más; 0,5 se escribe «.5»."""

    text = f"{Decimal(repr(value)).normalize():f}" if isinstance(value, float) else str(value)
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    if text.startswith("0."):
        text = text[1:]
    elif text.startswith("-0."):
        text = "-" + text[2:]
    return text


def _format(value: Any, mask: str | None) -> str:
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        text = (mask or "DD/MM/YYYY").upper().replace("FM", "")
        moment = value if isinstance(value, datetime) else datetime(value.year, value.month, value.day)
        for token, part in (("HH24", f"{moment.hour:02d}"), ("HH12", f"{(moment.hour % 12) or 12:02d}"),
                            ("HH", f"{(moment.hour % 12) or 12:02d}"), ("MI", f"{moment.minute:02d}"),
                            ("SS", f"{moment.second:02d}"), ("AM", "AM" if moment.hour < 12 else "PM"),
                            ("PM", "AM" if moment.hour < 12 else "PM"),
                            ("YYYY", f"{value.year:04d}"), ("RRRR", f"{value.year:04d}"),
                            ("MON", _MONTHS[value.month - 1]),
                            ("YY", f"{value.year % 100:02d}"), ("RR", f"{value.year % 100:02d}"),
                            ("MM", f"{value.month:02d}"), ("DD", f"{value.day:02d}")):
            text = text.replace(token, part)
        return text
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        if mask and re.search(r"[90]", mask):
            shown = _number_mask(value, mask)
            if shown is not None:
                return shown
        return _tm9(value)
    return str(value)


# ---------------------------------------------------------------- RPT_LAYOUT
class _RuntimeError(Exception):
    """Lo que en APEX detiene el reporte (RAISE_APPLICATION_ERROR de RPT_LAYOUT)."""


ALL, PLAIN, CELL = 0, 1, 2          # c_row_all, c_row_plain, c_row_cell


def _has(item: dict[str, Any], key: str) -> bool:
    return isinstance(item, dict) and key in item


def _num(value: Any, default: float = 0.0) -> float:
    try:
        return float(value) if value is not None else default
    except (TypeError, ValueError):
        return default


class _Engine:
    """Lo mismo que RPT_LAYOUT.RENDER, con las filas de ``Sample`` en lugar de las consultas."""

    def __init__(self, definition: dict[str, Any], mode: str) -> None:
        self.definition = definition
        self.mode = mode
        self.numeric = _numeric_columns(definition)
        self.samples: dict[str, Sample] = {}
        self.parameters = {str(p.get("name", "")).upper(): p for p in definition.get("parameters", [])}
        self.constants = {str(k).upper(): v for k, v in (definition.get("constants") or {}).items()}
        layout = definition.get("layout") or {}
        self.page_def = layout.get("page") or {}
        self.pages: list[list[str]] = []
        self.current = 0
        # Recuadro de cada tabla en cada hoja: (hoja, tabla) -> [x, y_arriba, ancho, y_abajo, tabla].
        self.extents: dict[tuple[int, int], list[Any]] = {}
        self.y = self.top = self.limit = 0.0
        self.left = self.width = 0.0
        self.page_no: int | None = None
        self.page_total: int | None = None
        self.repeat_table: dict[str, Any] | None = None
        self.repeat_rows: list[dict[str, Any]] = []
        # Fila que se está dibujando: consulta, número de fila y filas que suman SUM/AVG/COUNT.
        self.query: str | None = None
        self.row = 0
        self.sum_rows: list[int] | None = None
        self.errors: list[str] = []
        self.overflows = 0
        self.images = 0
        self.texts = 0
        self.values = 0

    # ------------------------------------------------------------ datos
    def sample(self, query: str, levels: list[list[str]] | None = None) -> Sample:
        query = query.upper()
        if query not in self.samples or (levels and not self.samples[query].levels):
            rows = {"normal": 12 if levels else 8, "estres": 60, "extremo": 200}[self.mode]
            self.samples[query] = Sample(query, self.mode, rows, levels or [], self.numeric.get(query, set()))
        return self.samples[query]

    def _value(self, name: str) -> Any:
        if "." in name:
            query, column = name.split(".", 1)
        elif name in self.parameters:
            default = self.parameters[name].get("default")
            return default if default is not None else f"«{name}»"
        elif name in self.constants:
            return self.constants[name]
        else:
            query, column = self.query or "", name
        if not query:
            return None
        row = self.row if self.query == query else 0          # otra consulta: su primera fila
        return self.sample(query).value(row, column)

    def _aggregate(self, kind: str, name: str) -> Any:
        query, _, column = name.rpartition(".")
        query = query or self.query or ""
        if not query:
            return None
        sample = self.sample(query)
        rows = self.sum_rows if self.query == query and self.sum_rows is not None else range(sample.rows)
        values = [sample.value(row, column) for row in rows]
        present = [value for value in values if value is not None]
        numbers = [value for value in present if isinstance(value, (int, float)) and not isinstance(value, bool)]
        if kind == "COUNT":
            return len(present)
        if kind == "SUM":
            return round(sum(numbers), 2)
        return round(sum(numbers) / len(present), 2) if present else None

    def _shown(self, text: str) -> str:
        if not text:
            return ""
        self.values += 1
        return _OPEN + text + _CLOSE

    def resolve(self, text: str) -> str:
        """Como RESOLVE de RPT_LAYOUT: reemplaza cada {{...}} por su valor ya formateado."""

        if not text or "{{" not in text:
            return text or ""
        result, position = [], 0
        while True:
            start = text.find("{{", position)
            if start < 0:
                break
            end = text.find("}}", start)
            if end < 0:
                break
            result.append(text[position:start])
            token, bar, mask = text[start + 2:end].partition("|")
            mask = mask if bar else None
            token = token.strip().upper()
            kind, _, name = token.partition(":")
            if token == "PAGE":
                result.append("" if self.page_no is None else str(self.page_no))
            elif token == "PAGES":
                result.append("" if self.page_total is None else str(self.page_total))
            elif token == "GENERATED_AT":
                result.append(_format(datetime(2026, 12, 5, 9, 30), mask or "DD/MM/YYYY HH24:MI"))
            elif token == "REPORT_TITLE":
                result.append(str(self.definition.get("report", {}).get("title", "")))
            elif token == "APP_USER":
                result.append("USUARIO")
            elif kind in {"FIELD", "COLUMN"}:
                result.append(self._shown(_format(self._value(name), mask)))
            elif kind == "LABEL_IF":
                if _format(self._value(name), None).strip(" "):
                    result.append(mask or "")
            elif kind in {"SUM", "AVG", "COUNT"}:
                result.append(self._shown(_format(self._aggregate(kind, name), mask)))
            else:
                self._fail(f"marca desconocida {{{{{token}}}}}")
            position = end + 2
        result.append(text[position:])
        return "".join(result)

    def _fail(self, message: str) -> None:
        if message not in self.errors:
            self.errors.append(message)

    # ------------------------------------------------------------ hojas
    def _emit(self, html_text: str) -> None:
        self.pages[self.current].append(html_text)

    def new_page(self) -> None:
        self.pages.append([])
        self.current = len(self.pages) - 1

    def next_flow_page(self) -> None:
        table, rows = self.repeat_table, self.repeat_rows
        if self.current + 1 < len(self.pages):
            self.current += 1
        else:
            self.new_page()
        self.y = self.top
        if rows and table is not None:
            # Cierre de grupo partido: la hoja nueva repite los títulos GROUP_REPEAT del grupo.
            self.repeat_table, self.repeat_rows = None, []
            self.draw_rows(table, rows)
            self.repeat_table, self.repeat_rows = table, rows

    def ensure(self, height: float) -> None:
        if self.y + height > self.limit and self.y > self.top + SLACK:
            self.next_flow_page()

    def _check_overflow(self) -> None:
        if self.y > self.limit + SLACK:
            self.overflows += 1
            self._emit(f'<div class="overflow" style="left:{self.left:.3f}mm;top:{self.limit:.3f}mm;'
                       f'width:{self.width:.3f}mm"></div>')

    # ------------------------------------------------------------ texto
    def paragraph(self, para: dict[str, Any], x: float, y: float, w: float, draw: bool, clip: bool = False) -> float:
        lines = para.get("ln") or []
        li, ri, fi = _num(para.get("li")), _num(para.get("ri")), _num(para.get("fi"))
        limit = max(_num(w) - li - ri - fi, 0.1)
        cursor = y + _num(para.get("bf"))
        resolved: dict[tuple[int, int], str] = {}
        visible = markers = False
        if para.get("si") and not self._para_shown(para["si"]):
            if draw and self.query is None:     # como el motor: no ocupa alto; con «Resaltar datos», una marca
                self._collapsed(x, y, w, "SHOW_IF_NONZERO: " + ", ".join(para["si"]) + " vacías o en 0")
            return 0.0
        for i, line in enumerate(lines):
            for j, run in enumerate(line):
                raw = str(run.get("t") or "")
                if "{{" in raw:
                    markers = True
                resolved[i, j] = self.resolve(raw)
                if resolved[i, j].replace(_OPEN, "").replace(_CLOSE, "").strip(" "):
                    visible = True
                    break
            if visible:
                break
        if not visible and markers:
            if draw and self.query is None:     # fuera de las filas de datos (ahí sería ruido)
                self._collapsed(x, y, w, "sus marcadores quedaron vacíos")
            return 0.0                      # un campo sin dato no deja un hueco
        state = {"first": True, "limit": limit, "y": cursor}
        for i, line in enumerate(lines):
            height = max((_num(run.get("s")) for run in line), default=0.0) or _num(para.get("es"), 8) or 8
            height *= 1.2 * PT_TO_MM
            pieces: list[list[Any]] = []    # [texto, índice del fragmento, ancho]
            used = [0.0]
            pending: str | None = None
            pending_run: int | None = None

            def add(text: str, index: int, width: float) -> None:
                if not text:
                    return
                if pieces and pieces[-1][1] == index:
                    pieces[-1][0] += text
                    pieces[-1][2] += width
                else:
                    pieces.append([text, index, width])
                used[0] += width

            def finish() -> None:
                if draw and pieces:
                    align = para.get("al")
                    first_indent = fi if state["first"] else 0
                    if align == "R":
                        left = x + w - ri - used[0]
                    elif align == "C":
                        left = x + li + first_indent + (state["limit"] - used[0]) / 2
                    else:
                        left = x + li + first_indent
                    for text, index, width in pieces:
                        self._text(left, state["y"], height, text, line[index], width)
                        left += width
                state["y"] += height
                pieces.clear()
                used[0] = 0.0
                if state["first"]:
                    state["first"] = False
                    state["limit"] = max(_num(w) - li - ri, 0.1)

            def measure(index: int, text: str) -> float:
                run = line[index]
                return text_width_mm(text, int(_num(run.get("f"), 1)) in (2, 4), _num(run.get("s")))

            full = False
            for j, run in enumerate(line):
                if "img" in run:
                    self.images += 1
                    if draw:
                        self._image(x + li, state["y"], run)
                text = resolved[i, j] if (i, j) in resolved else self.resolve(str(run.get("t") or ""))
                if clip:
                    if text:
                        width = measure(j, text)
                        if used[0] + width <= state["limit"] - CLIP_MARGIN:
                            add(text, j, width)
                            continue
                        for char in text:
                            width = measure(j, char)
                            if used[0] + width > state["limit"]:
                                full = True
                                break
                            add(char, j, width)
                    if full:
                        break
                    continue
                for piece in re.findall(r"[ \t]+|[^ \t]+", text):
                    if piece[0] in " \t":
                        pending = (pending or "") + piece.replace("\t", "    ")
                        pending_run = j
                        continue
                    width = measure(j, piece)
                    gap = 0.0
                    if used[0] > 0 and pending is not None and pending_run is not None:
                        gap = measure(pending_run, pending)
                    if used[0] > 0 and used[0] + gap + width > state["limit"]:
                        finish()
                        gap = 0.0
                    if gap > 0 and pending is not None and pending_run is not None:
                        add(pending, pending_run, gap)
                    if width <= state["limit"]:
                        add(piece, j, width)
                    else:                   # una palabra sin espacios también queda dentro de la celda
                        for char in piece:
                            char_width = measure(j, char)
                            if used[0] > 0 and used[0] + char_width > state["limit"]:
                                finish()
                            add(char, j, char_width)
                    pending = pending_run = None
            finish()
        return state["y"] + _num(para.get("af")) - y

    def _para_shown(self, names: list[str]) -> bool:
        """{{SHOW_IF_NONZERO}} de un párrafo, como el motor: alguna columna con valor distinto de 0."""

        for name in names:
            value = self._value(name)
            if isinstance(value, bool) or value is None:
                continue
            if isinstance(value, (int, float, Decimal)):
                if value != 0:
                    return True
            elif str(value).strip():
                return True
        return False

    def _collapsed(self, x: float, y: float, w: float, reason: str) -> None:
        """Párrafo que no se imprime: con «Resaltar datos» se ve una línea punteada y el motivo."""

        self._emit(f'<div class="cx" title="No se imprime: {html.escape(reason)}" '
                   f'style="left:{x:.3f}mm;top:{y:.3f}mm;width:{max(_num(w), 1):.3f}mm"></div>')

    def _text(self, x: float, y: float, height: float, text: str, run: dict[str, Any], width: float) -> None:
        size = _num(run.get("s"), 10)
        baseline = y + height * 0.78
        style = int(_num(run.get("f"), 1))
        color = str(run.get("c") or "000000")
        css = [f"left:{x:.3f}mm", f"top:{baseline - 0.8465 * size * PT_TO_MM:.3f}mm", f"font-size:{size:g}pt"]
        if style in (2, 4):
            css.append("font-weight:bold")
        if style in (3, 4):
            css.append("font-style:italic")
        if re.fullmatch(r"[0-9A-Fa-f]{6}", color) and color != "000000":
            css.append(f"color:#{color}")
        self.texts += 1
        self._emit(f'<span class="t" style="{";".join(css)}">{_marked(text)}</span>')
        for key, offset in (("u", 0.12), ("x", -0.3)):
            if key in run and width > 0:
                line_y = baseline + size * offset * PT_TO_MM
                self.line(x, line_y, x + width, line_y, size / 16, color, "single")

    def _image(self, x: float, y: float, run: dict[str, Any]) -> None:
        name = html.escape(str(run.get("img")))
        self._emit(f'<div class="image" title="{name}: RPT_LAYOUT todavía no dibuja imágenes" style="left:{x:.3f}mm;'
                   f'top:{y:.3f}mm;width:{_num(run.get("w"), 20):.3f}mm;height:{_num(run.get("h"), 10):.3f}mm">'
                   f"{name}</div>")

    def line(self, x1: float, y1: float, x2: float, y2: float, width_pt: float, color: str, style: str) -> None:
        style = (style or "single").lower()
        if style in {"none", "nil"} or (x1 == x2 and y1 == y2) or width_pt <= 0:
            return
        css_style = {"dotted": "dotted", "dashed": "dashed", "dashsmallgap": "dashed", "dotdash": "dashed",
                     "dotdotdash": "dashed", "double": "double", "triple": "double"}.get(style, "solid")
        color = color if re.fullmatch(r"[0-9A-Fa-f]{6}", str(color)) else "000000"
        thick = width_pt * PT_TO_MM
        if abs(y1 - y2) < 1e-9:
            box = (min(x1, x2), y1 - thick / 2, abs(x2 - x1), thick, "top")
        else:
            box = (x1 - thick / 2, min(y1, y2), thick, abs(y2 - y1), "left")
        left, top, width, height, side = box
        self._emit(f'<div class="rule" style="left:{left:.3f}mm;top:{top:.3f}mm;width:{width:.3f}mm;'
                   f'height:{height:.3f}mm;border-{side}:{width_pt:g}pt {css_style} #{color}"></div>')

    def rect(self, x: float, y: float, w: float, h: float, color: str) -> None:
        if re.fullmatch(r"[0-9A-Fa-f]{6}", str(color)):
            self._emit(f'<div class="fill" style="left:{x:.3f}mm;top:{y:.3f}mm;width:{w:.3f}mm;height:{h:.3f}mm;'
                       f'background:#{color}"></div>')

    # ------------------------------------------------------------ tablas
    @staticmethod
    def _pad(table: dict[str, Any]) -> list[float]:
        pad = table.get("pd") or []
        return [_num(pad[i]) if i < len(pad) else 0.0 for i in range(4)]

    def cell_x(self, table: dict[str, Any], column: int) -> float:
        widths = table.get("w") or []
        return self.left + _num(table.get("x")) + sum(_num(value) for value in widths[:column])

    @staticmethod
    def cell_w(table: dict[str, Any], column: int, span: int) -> float:
        widths = table.get("w") or []
        return sum(_num(value) for value in widths[column:column + span])

    def table_row(self, table: dict[str, Any], row: dict[str, Any] | None, y: float, draw: bool,
                  fixed: float | None = None, mode: int = ALL, cell: dict[str, Any] | None = None) -> float:
        pad = self._pad(table)
        if mode == CELL:
            cells, rule = [cell or {}], "auto"
        else:
            cells = [item for item in (row or {}).get("cs", []) if mode == ALL or "rs" not in item]
            rule = (row or {}).get("hr") or "auto"
        heights, total = [], 0.0
        for item in cells:
            width = self.cell_w(table, int(_num(item.get("c"))), int(_num(item.get("sp"), 1) or 1)) - pad[0] - pad[2]
            content = sum(self.paragraph(para, 0, 0, width, False, "clip" in item) for para in item.get("ps", []))
            heights.append(content)
            total = max(total, content + pad[1] + pad[3])
        if rule in {"exact", "atLeast"}:
            total = max(total, _num((row or {}).get("h")))   # incluso exacta crece si el dato no entra
        if fixed is not None:
            total = fixed
        if not draw:
            return total
        if mode != CELL:
            self._extent(table, y, total)
        places = [(self.cell_x(table, int(_num(item.get("c")))),
                   self.cell_w(table, int(_num(item.get("c"))), int(_num(item.get("sp"), 1) or 1))) for item in cells]
        for item, (left, width) in zip(cells, places):                     # 1: rellenos
            if item.get("fl") is not None and "fl" in item:
                self.rect(left, y, width, total, str(item["fl"]))
        for item, (left, width), content in zip(cells, places, heights):   # 2: textos
            top = y + pad[1]
            if item.get("va") == "C":
                top = y + (total - content) / 2
            elif item.get("va") == "B":
                top = y + total - pad[3] - content
            for para in item.get("ps", []):
                top += self.paragraph(para, left + pad[0], top, width - pad[0] - pad[2], True, "clip" in item)
        for item, (left, width) in zip(cells, places):                     # 3: bordes
            borders = item.get("b") if "b" in item else None
            if not isinstance(borders, dict):
                continue
            for key, (x1, y1, x2, y2) in (("t", (left, y, left + width, y)), ("b", (left, y + total, left + width, y + total)),
                                          ("l", (left, y, left, y + total)), ("r", (left + width, y, left + width, y + total))):
                spec = borders.get(key)
                if isinstance(spec, list) and len(spec) in (2, 3):
                    self.line(x1, y1, x2, y2, _num(spec[0], 0.5), str(spec[1]), spec[2] if len(spec) == 3 else "single")
        return total

    def _extent(self, table: dict[str, Any], y: float, height: float) -> None:
        key = (self.current, id(table))
        box = self.extents.get(key)
        if box is None:
            width = sum(_num(value) for value in table.get("w") or [])
            self.extents[key] = [self.cell_x(table, 0), y, width, y + height, table]
        else:
            box[1], box[3] = min(box[1], y), max(box[3], y + height)

    def table_boxes(self) -> tuple[list[list[str]], int]:
        """Recuadros de «Resaltar tablas» por hoja y cuántas tablas se salen de los márgenes izquierdo o derecho."""

        boxes: list[list[str]] = [[] for _ in self.pages]
        names = self._table_names()
        outside: set[int] = set()
        page_w = _num(self.page_def.get("w"), 210)
        left_m, right_m = _num(self.page_def.get("ml"), 15), page_w - _num(self.page_def.get("mr"), 15)
        for (page, ident), (x, top, width, bottom, table) in self.extents.items():
            data = table.get("k") == "D"
            name = names.get(ident, "Tabla al pie del grupo")
            if data and table.get("q"):
                name += f" · datos {table.get('q')}"
            if x < left_m - 0.5 or x + width > right_m + 0.5:
                outside.add(ident)
            label = html.escape(name)
            boxes[page].append(f'<div class="tbox{" data" if data else ""}" style="left:{x:.3f}mm;top:{top:.3f}mm;'
                               f'width:{width:.3f}mm;height:{max(bottom - top, 0.1):.3f}mm"><span>{label}</span></div>')
        return boxes, len(outside)

    def _table_names(self) -> dict[int, str]:
        """Las tablas con el mismo nombre que usa la lista de problemas: «Cuerpo, tabla 2», «Encabezado, tabla 1»."""

        layout = self.definition.get("layout") or {}
        names: dict[int, str] = {}
        for part, label in (("header", "Encabezado"), ("body", "Cuerpo"), ("footer", "Pie")):
            blocks = list(layout.get(part) or [])
            if part == "body":
                blocks += list(layout.get("bottom") or [])
            number = 0
            for block in blocks:
                if isinstance(block, dict) and block.get("k") in {"G", "D"}:
                    number += 1
                    names[id(block)] = f"{label}, tabla {number}"
        return names

    def measure_rows(self, table: dict[str, Any], rows: list[dict[str, Any]]) -> list[float]:
        heights = [max(self.table_row(table, row, 0, False, mode=PLAIN), 0.5) for row in rows]
        for i, row in enumerate(rows):
            for item in row.get("cs", []):
                if "rs" not in item:
                    continue
                span = int(_num(item.get("rs")))
                if span < 2 or i + span > len(rows):
                    self._fail("combinación vertical fuera de la tabla")
                    continue
                needed = self.table_row(table, None, 0, False, mode=CELL, cell=item)
                have = sum(heights[i:i + span])
                if needed > have:
                    for k in range(i, i + span):
                        heights[k] += (needed - have) / span
        return heights

    def rows_height(self, table: dict[str, Any], rows: list[dict[str, Any]]) -> float:
        return sum(self.measure_rows(table, rows)) if rows else 0.0

    def draw_rows(self, table: dict[str, Any], rows: list[dict[str, Any]], flow: bool = True) -> None:
        if not rows:
            return
        heights = self.measure_rows(table, rows)
        first = 0
        while first < len(rows):
            if flow and "kr" in rows[first]:            # {{KEEP}} entre filas
                keep = sum(heights[first:first + int(_num(rows[first].get("kr")))])
                if keep <= self.limit - self.top:
                    self.ensure(keep)
            last = scan = first
            while scan <= last and scan < len(rows):
                for item in rows[scan].get("cs", []):
                    if "rs" in item:
                        last = max(last, scan + int(_num(item.get("rs"))) - 1)
                scan += 1
            last = min(last, len(rows) - 1)
            cluster = sum(heights[first:last + 1])
            if flow:
                if last > first and cluster > self.limit - self.top:
                    self._fail("combinación vertical más alta que una página")
                self.ensure(cluster)
            for i in range(first, last + 1):
                self.table_row(table, rows[i], self.y, True, heights[i], mode=PLAIN)
                for item in rows[i].get("cs", []):
                    if "rs" in item:
                        span_h = sum(heights[i:i + int(_num(item.get("rs")))])
                        self.table_row(table, None, self.y, True, span_h, mode=CELL, cell=item)
                self.y += heights[i]
                if flow:
                    self._check_overflow()
            first = last + 1

    def data_row(self, table: dict[str, Any], row: dict[str, Any], header: list[dict[str, Any]]) -> None:
        height = self.table_row(table, row, self.y, False)
        if self.y + height > self.limit and self.y > self.top + SLACK:
            self.next_flow_page()
            self.y = self.top
            self.draw_rows(table, header)
        self.y += self.table_row(table, row, self.y, True)
        self._check_overflow()

    def _key(self, sample: Sample, row: int, columns: list[Any]) -> tuple:
        return tuple(sample.value(row, str(column)) for column in columns)

    def data_table(self, table: dict[str, Any]) -> None:
        query = str(table.get("q") or "").upper()
        rows_all = [dict(row) for row in table.get("hd", [])]
        body = table.get("bd")
        footer_rows = list(table.get("ft") or [])
        group_end = table.get("gf") if isinstance(table.get("gf"), dict) else None
        closings = [item for item in (table.get("gfs") or []) if isinstance(item, dict)]
        if group_end is not None:
            closings.append(group_end)
        bottom = group_end.get("tb") if group_end else None
        before_bottom = group_end.get("before_bottom") if group_end else None
        # Filas de ancho completo inmediatamente anteriores al primer grupo: títulos de ese grupo.
        first_group = next((i for i, row in enumerate(rows_all) if "g" in row), None)
        if first_group:
            start = first_group
            for i in range(first_group - 1, -1, -1):
                cells = rows_all[i].get("cs", [])
                if ("ho" in rows_all[i] or "hrep" in rows_all[i] or len(cells) != 1
                        or int(_num(cells[0].get("c"), -1)) != 0
                        or int(_num(cells[0].get("sp"), 1)) != len(table.get("w") or [])):
                    break
                start = i
            for i in range(start, first_group):
                rows_all[i] = dict(rows_all[i], g=rows_all[first_group]["g"], gh=True)
        header = [row for row in rows_all if "g" not in row]
        groups = [row for row in rows_all if "g" in row]
        page_header = [row for row in rows_all if ("g" in row and "gh" in row) or ("g" not in row and "ho" not in row)]
        levels = _levels(dict(table, hd=rows_all))
        sample = self.sample(query, levels) if query else Sample("", self.mode, 0)
        count = sample.rows
        everything = list(range(count))
        saved = (self.query, self.row, self.sum_rows)
        self.query, self.row, self.sum_rows = query, 0, everything

        def same(columns: list[Any], row: int) -> list[int]:
            key = self._key(sample, row, columns)
            return [other for other in everything if self._key(sample, other, columns) == key]

        def continued(before: int) -> list[dict[str, Any]]:
            return [row for row in header if "ho" not in row] + [row for row in groups[:before] if "gh" in row]

        def close_titles(keys: list[Any]) -> list[dict[str, Any]]:
            wanted = [str(key).upper() for key in keys]
            return [row for row in page_header if "gr" in row and "g" in row and len(row["g"]) <= len(wanted)
                    and all(str(a).upper() == b for a, b in zip(row["g"], wanted))]

        body_h = self.table_row(table, body, 0, False) if body else 0.0
        self.ensure(self.rows_height(table, header) + self.rows_height(table, groups) + body_h)
        self.draw_rows(table, header)
        cluster_end: dict[int, int] = {}
        j = 0
        while j < len(groups):
            last = scan = j
            while scan <= last and scan < len(groups):
                for item in groups[scan].get("cs", []):
                    if "rs" in item:
                        last = max(last, scan + int(_num(item.get("rs"))) - 1)
                scan += 1
            if last >= len(groups):
                self._fail("combinación vertical fuera del grupo")
                last = len(groups) - 1
            cluster_end[j] = last
            j = last + 1
        previous: dict[int, tuple] = {}
        for r in everything:
            self.row, self.sum_rows = r, everything
            if r > 0 and any(
                (closing.get("br") or (closing is group_end and "nb" not in closing))
                and self._key(sample, r - 1, closing["g"]) != self._key(sample, r, closing["g"])
                for closing in closings
            ):
                first_changed = next((j for j, row in enumerate(groups)
                                      if self._key(sample, r - 1, row["g"]) != self._key(sample, r, row["g"])),
                                     len(groups))
                self.next_flow_page()
                self.y = self.top
                self.draw_rows(table, continued(first_changed))
            new = False
            j = 0
            while j < len(groups):
                last = cluster_end[j]
                key = self._key(sample, r, groups[j].get("g", []))
                if new or previous.get(j) != key:
                    new = True
                    for k in range(j, last + 1):
                        previous[k] = self._key(sample, r, groups[k].get("g", []))
                    self.sum_rows = same(groups[j].get("g", []), r)
                    cluster = groups[j:last + 1]
                    follow = body_h + self.rows_height(table, groups[last + 1:])
                    if self.y + self.rows_height(table, cluster) + follow > self.limit and self.y > self.top + SLACK:
                        titles = continued(j)
                        self.next_flow_page()
                        self.y = self.top
                        self.draw_rows(table, titles)
                    self.draw_rows(table, cluster)
                    self.sum_rows = everything
                j = last + 1
            if body:
                self.data_row(table, body, page_header)
            for f, closing in enumerate(closings):
                keys = closing.get("g", [])
                if r == count - 1 or self._key(sample, r, keys) != self._key(sample, r + 1, keys):
                    self.sum_rows = same(keys, r)
                    self.repeat_table, self.repeat_rows = table, close_titles(keys)
                    self.draw_rows(table, closing.get("rs", []))
                    if closing.get("bl"):
                        self.blocks(closing["bl"], True)
                    if group_end is not None and f == 0:
                        if isinstance(before_bottom, dict):
                            self.draw_rows(before_bottom, before_bottom.get("rs", []))
                        if isinstance(bottom, dict):
                            height = self.rows_height(bottom, bottom.get("rs", []))
                            if height > self.limit - self.top:
                                self._fail("el bloque GROUP_BOTTOM no cabe en una página")
                            if self.y + height > self.limit:
                                self.next_flow_page()
                                self.y = self.top
                            self.y = self.limit - height
                            self.draw_rows(bottom, bottom.get("rs", []), False)
                    self.repeat_table, self.repeat_rows = None, []
                    self.sum_rows = everything
        self.sum_rows = everything
        self.draw_rows(table, footer_rows)
        self.query, self.row, self.sum_rows = saved

    # ------------------------------------------------------------ bloques
    def range_height(self, blocks: list[dict[str, Any]], first: int, last: int) -> float:
        total = 0.0
        for block in blocks[first:last + 1]:
            if "bottom_only" in block or "group_only" in block:
                continue
            if block.get("k") == "P":
                total += self.paragraph(block, 0, 0, self.width, False)
            elif block.get("k") == "G":
                total += self.rows_height(block, block.get("rs", []))
        return total

    def blocks_height(self, blocks: list[dict[str, Any]]) -> float:
        total = 0.0
        for block in blocks:
            if block.get("k") == "P":
                total += self.paragraph(block, 0, 0, self.width, False)
            elif block.get("k") == "G":
                total += self.rows_height(block, block.get("rs", []))
        return total

    def blocks(self, blocks: list[dict[str, Any]], flow: bool) -> None:
        tables: dict[str, tuple[int, float]] = {}
        lanes: dict[Any, tuple[int, float]] = {}
        origin = furthest = (self.current, self.y)
        left, width = self.left, self.width
        active = False
        for index, block in enumerate(blocks):
            if "bottom_only" in block or "group_only" in block:
                continue
            side = block.get("side") if isinstance(block.get("side"), dict) else None
            if side is not None:
                if "start" in side:
                    active, tables, lanes = True, {}, {}
                    left, width = self.left, self.width
                    origin = furthest = (self.current, self.y)
                start = origin
                lane = side.get("lane")
                if lane in lanes:
                    start = max(start, lanes[lane])
                after = side.get("after")
                if after:
                    if after in tables:
                        start = max(start, tables[after])
                    else:
                        self._fail("dependencia AFTER inexistente")
                self.current, self.y = start
                self.left = left + _num(side.get("x"))
                self.width = _num(side.get("width"), width)
                before = _num(side.get("before"))
                self.ensure(before)
                self.y += before
            if flow and "kg" in block:                      # {{KEEP}} entre bloques
                height = self.range_height(blocks, index, index + int(_num(block.get("kg"))) - 1)
                if height <= self.limit - self.top:
                    self.ensure(height)
            kind = block.get("k")
            if kind == "P":
                height = self.paragraph(block, self.left, 0, self.width, False)
                if flow:
                    self.ensure(height)
                self.y += self.paragraph(block, self.left, self.y, self.width, True)
                if flow:
                    self._check_overflow()
            elif kind == "G":
                self.draw_rows(block, block.get("rs", []), flow)
            elif kind == "D":
                self.data_table(block)
            if side is not None:
                tail = _num(side.get("tail"))
                self.ensure(tail)
                self.y += tail
                finish = (self.current, self.y)
                tables[str(side.get("id"))] = finish
                lanes[side.get("lane")] = finish
                furthest = max(furthest, finish)
                self.left, self.width = left, width
                if "end" in side:
                    self.current, self.y = furthest
                    active = False
        if active:
            self._fail("grupo lateral sin cierre")

    # ------------------------------------------------------------ entrada
    def render(self) -> dict[str, Any]:
        layout = self.definition.get("layout") or {}
        page = self.page_def
        height = _num(page.get("h"), 297)
        self.left = _num(page.get("ml"), 15)
        self.width = _num(page.get("w"), 210) - self.left - _num(page.get("mr"), 15)
        header, footer = layout.get("header") or [], layout.get("footer") or []
        body, bottom = layout.get("body") or [], layout.get("bottom")
        self.new_page()
        header_h = self.blocks_height(header)
        footer_h = self.blocks_height(footer)
        self.top = max(_num(page.get("mt"), 25), _num(page.get("hd"), 12) + header_h)
        self.limit = min(height - _num(page.get("mb"), 25), height - _num(page.get("fd"), 12) - footer_h)
        if self.limit - self.top < 5:
            self._fail("el encabezado y el pie no dejan lugar para el cuerpo")
        self.y = self.top
        self.blocks(body, True)
        if bottom:
            bottom_h = self.blocks_height(bottom)
            if bottom_h > self.limit - self.top:
                self._fail("el bloque inferior ({{REPORT_BOTTOM}}) no cabe en una página")
            if self.y + bottom_h > self.limit:
                self.next_flow_page()
                self.y = self.top
            self.y = self.limit - bottom_h
            self.blocks(bottom, False)
        self.page_total = len(self.pages)
        for number in range(self.page_total):
            self.current, self.page_no = number, number + 1
            self.y = _num(page.get("hd"), 12)
            self.blocks(header, False)
            self.y = height - _num(page.get("fd"), 12) - footer_h
            self.blocks(footer, False)
        return {"pages": self.pages, "top": self.top, "limit": self.limit}


def _marked(text: str) -> str:
    """Texto de un fragmento con los datos resaltables; equilibra las marcas cortadas entre renglones."""

    out = html.escape(text)
    opens = out.count(_OPEN) - out.count(_CLOSE)
    if out.find(_CLOSE) != -1 and (out.find(_OPEN) == -1 or out.find(_CLOSE) < out.find(_OPEN)):
        out = _OPEN + out                                   # el dato empezó en el renglón anterior
        opens += 1
    out += _CLOSE * max(opens, 0)
    return out.replace(_OPEN, '<span class="v">').replace(_CLOSE, "</span>")


def render(definition: dict[str, Any], mode: str = "normal", *, title: str = "") -> str:
    """HTML completo de la vista previa (sin recursos externos)."""

    if mode not in MODES:
        raise ValueError(f"Modo de vista previa desconocido: {mode}")
    label = {"normal": "Datos normales", "estres": "Estrés: textos largos, números enormes, muchas filas",
             "extremo": "Extremo: 200 filas, palabras sin espacios, máximos dígitos, grupos de una fila"}[mode]
    if not definition.get("layout"):
        raise ValueError("La definición no tiene layout: compile el proyecto para ver la vista previa.")
    engine = _Engine(definition, mode)
    try:
        result = engine.render()
    except RecursionError:                                    # pragma: no cover - layout circular
        raise ValueError("El layout no se puede dibujar (anidación sin fin).") from None
    page = engine.page_def
    width, height = _num(page.get("w"), 210), _num(page.get("h"), 297)
    left = _num(page.get("ml"), 15)
    body_w = width - left - _num(page.get("mr"), 15)
    boxes, outside = engine.table_boxes()
    sheets = []
    total = len(result["pages"])
    area = (f'<div class="area" style="left:{left:.3f}mm;top:{result["top"]:.3f}mm;width:{body_w:.3f}mm;'
            f'height:{max(result["limit"] - result["top"], 0):.3f}mm"></div>')
    for number, items in enumerate(result["pages"], 1):
        sheets.append(f'<div class="sheet" style="width:{width:.3f}mm;height:{height:.3f}mm">{area}'
                      + "".join(items) + "".join(boxes[number - 1])
                      + f'<div class="num">{number} / {total}</div></div>')
    summary = f"{total} {'página' if total == 1 else 'páginas'}"
    margins = (f"Márgenes del Word: superior {_num(page.get('mt'), 25):g}, inferior {_num(page.get('mb'), 25):g}, "
               f"izquierdo {left:g}, derecho {_num(page.get('mr'), 15):g} mm. El cuerpo va de {result['top']:.1f} a "
               f"{result['limit']:.1f} mm desde arriba: el margen, o más si el encabezado o el pie no caben en él.")
    if outside:
        margins += (f" {outside} {'tabla se sale' if outside == 1 else 'tablas se salen'} del margen izquierdo o "
                    "derecho, como en el Word (sangría o ancho de la tabla): en el PDF también.")
    if engine.overflows:
        summary += (f" · {engine.overflows} {'fila o párrafo no cabe' if engine.overflows == 1 else 'filas o párrafos no caben'}"
                    " en una hoja (línea roja): en el PDF se sale por debajo")
    if engine.images:
        summary += f" · {engine.images} imagen(es): RPT_LAYOUT todavía no las dibuja"
    errors = "".join(f"<div class=\"error\">En APEX el reporte fallaría: {html.escape(message)}.</div>"
                     for message in engine.errors)
    return (_PAGE.replace("__TITLE__", html.escape(title or "Vista previa")).replace("__MODE__", html.escape(label))
            .replace("__SUMMARY__", html.escape(summary))
            .replace("__NOTE__", "Calculada como RPT_LAYOUT en APEX: misma fuente (Helvetica), mismos cortes de línea "
                                 "y de hoja. Los datos son ficticios; las condiciones (SHOW_IF_NONZERO, SHOW_IF_PARAM) y las fórmulas "
                                 "PL/SQL no se evalúan: esas filas se muestran siempre.")
            .replace("__ERRORS__", errors).replace("__MARGINS__", html.escape(margins))
            .replace("__WIDTH__", f"{width:.3f}")
            .replace("__SHEETS__", "".join(sheets)))


def element_count(html_text: str) -> int:
    return html_text.count('class="t"') + html_text.count('class="v"') + html_text.count("<table")


_PAGE = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><title>__TITLE__</title>
<style>
  * { box-sizing: border-box; }
  html, body { margin: 0; background: #eceef1; color: #000; }
  .bar { position: sticky; top: 0; z-index: 2; display: flex; flex-wrap: wrap; gap: 2px 14px; align-items: baseline;
         padding: 7px 12px; font: 12px "Segoe UI", Arial, sans-serif; color: #5d646d; background: #fff;
         border-bottom: 1px solid #d6dade; }
  .bar b { font: 600 13px Bahnschrift, "Segoe UI", sans-serif; color: #1f1f1f; }
  .bar label { display: inline-flex; gap: 4px; align-items: center; cursor: pointer; }
  #summary { color: #1f1f1f; }
  .note { flex-basis: 100%; font: 11px "Segoe UI", Arial, sans-serif; color: #8b929b; }
  .error { flex-basis: 100%; font: 600 12px "Segoe UI", Arial, sans-serif; color: #b3261e; }
  #pages { padding: 14px 0 30px; }
  .sheet { position: relative; background: #fff; margin: 0 auto 14px; box-shadow: 0 1px 4px rgba(0,0,0,.18);
           overflow: hidden; font-family: Helvetica, Arial, "Liberation Sans", sans-serif; }
  .sheet .num { position: absolute; right: 2mm; bottom: 1mm; font: 8pt Arial; color: #b9b5ad; }
  .t { position: absolute; white-space: pre; line-height: 1; }
  .rule, .fill, .image, .area, .overflow { position: absolute; }
  .area { display: none; outline: 1px dashed #9fc0e6; }
  body.guides .area { display: block; }
  .margins { display: none; flex-basis: 100%; font: 11px "Segoe UI", Arial, sans-serif; color: #2f6fb5; }
  body.guides .margins { display: block; }
  .tbox { position: absolute; display: none; outline: 1.5px solid rgba(214, 120, 0, .85); background: rgba(214, 120, 0, .05);
          pointer-events: none; }
  .tbox.data { outline-color: rgba(28, 135, 75, .9); background: rgba(28, 135, 75, .05); }
  .tbox span { position: absolute; left: 0; top: 0; transform: translateY(-100%); padding: 0 3px; white-space: nowrap;
               font: 600 7pt "Segoe UI", Arial, sans-serif; color: #fff; background: rgba(214, 120, 0, .85); }
  .tbox.data span { background: rgba(28, 135, 75, .9); }
  body.tables .tbox { display: block; }
  .v { background: transparent; }
  body.marks .v { background: rgba(36, 80, 143, .14); }
  .cx { position: absolute; display: none; height: 0; border-top: 1.5px dotted rgba(179, 38, 30, .8); }
  body.marks .cx { display: block; }
  .overflow { border-top: 2px solid #b3261e; }
  .image { border: 1px dashed #8a8f96; color: #6b7076; font: 7pt Arial; padding: 1mm; overflow: hidden; }
</style></head>
<body>
<div class="bar"><b>__MODE__</b><span id="summary">__SUMMARY__</span>
  <label><input type="checkbox" id="marks"> Resaltar datos</label>
  <label title="Los márgenes de la hoja del Word; arriba y abajo, donde empieza y termina el cuerpo entre el encabezado y el pie"><input type="checkbox" id="guides"> Márgenes</label>
  <label title="Recuadra cada tabla: verde las de datos (con su consulta), naranja las fijas"><input type="checkbox" id="tables"> Resaltar tablas</label>
  <span class="margins">__MARGINS__</span>
  __ERRORS__<span class="note">__NOTE__</span></div>
<div id="pages">__SHEETS__</div>
<script>
(function () {
  const pages = document.getElementById("pages");
  // Las casillas se recuerdan: la vista previa se rehace cada vez que se guarda el Word.
  const store = (() => { try { return window.localStorage; } catch (error) { return null; } })();
  for (const id of ["marks", "guides", "tables"]) {
    const box = document.getElementById(id);
    const apply = () => document.body.classList.toggle(id, box.checked);
    try { box.checked = store !== null && store.getItem("preview." + id) === "1"; } catch (error) { /* sin almacenamiento */ }
    apply();
    box.addEventListener("change", () => {
      apply();
      try { if (store !== null) store.setItem("preview." + id, box.checked ? "1" : "0"); } catch (error) { /* sin almacenamiento */ }
    });
  }
  const probe = document.createElement("div");
  probe.style.width = "__WIDTH__mm";
  probe.style.position = "absolute";
  document.body.append(probe);
  const sheet = probe.getBoundingClientRect().width;
  probe.remove();
  function fit() { pages.style.zoom = Math.min(1, (window.innerWidth - 16) / (sheet + 16)); }
  fit();
  window.addEventListener("resize", fit);
})();
</script>
</body></html>
"""
