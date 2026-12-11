"""Vista previa del reporte a partir del layout compilado, con datos de ejemplo.

No vuelve a leer el Word ni repite reglas del compilador: dibuja el ``layout.json`` que el
compilador ya produjo (el mismo que recibe RPT_LAYOUT en Oracle) **con el mismo algoritmo que
RPT_LAYOUT usa en APEX** (``sql/rpt_layout.pkb``):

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
* ``estres``: 100 filas; los textos se acercan al ancho disponible y los importes respetan su máscara.
* ``extremo``: 200 filas; los textos alcanzan aproximadamente dos líneas por celda.

Los controles de visibilidad prueban escenarios ficticios de las reglas del diseño. Los datos reales,
los filtros SQL y las fórmulas PL/SQL de Reports requieren Oracle.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
import html
import json
import re
from typing import Any

from .border_overrides import in_data_table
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
    space: dict[str, tuple[float, float, bool]] = field(default_factory=dict)
    masks: dict[str, list[tuple[str, bool]]] = field(default_factory=dict)
    conditional: set[str] = field(default_factory=set)
    group_conditional: set[str] = field(default_factory=set)
    static_conditional: set[str] = field(default_factory=set)
    kinds: dict[str, str] = field(default_factory=dict)
    styles: dict[str, str] = field(default_factory=dict)
    number_styles: dict[str, str] = field(default_factory=dict)
    date_styles: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        # Con varios niveles, cada bloque exterior debe contener varios grupos interiores,
        # incluso el último bloque de la muestra. Los tamaños dividen exactamente las filas
        # de los tres modos habituales (12, 100 y 200).
        sizes = ({"normal": [8], "estres": [24], "extremo": [40]}[self.mode]
                 if len(self.levels) == 1 else
                 {"normal": [6, 2, 1], "estres": [20, 4, 1], "extremo": [40, 8, 2]}[self.mode])
        if len(self.levels) > 3:
            divisor = 2 ** len(self.levels)
            self.rows = max(divisor, ((self.rows + divisor - 1) // divisor) * divisor)
            sizes = [max(1, self.rows // (2 ** (index + 1))) for index in range(len(self.levels))]
        self._level: dict[str, int] = {}
        for index, keys in enumerate(self.levels):
            for key in keys:
                self._level.setdefault(key, index)
        self._sizes = [sizes[min(index, len(sizes) - 1)] for index in range(len(self.levels))]
        self._value_cache: dict[tuple[int, str], Any] = {}

    def value(self, row: int, column: str) -> Any:
        column = column.upper()
        key = (row, column)
        if key not in self._value_cache:
            self._value_cache[key] = self._generate_value(row, column)
        return self._value_cache[key]

    def _generate_value(self, row: int, column: str) -> Any:
        kind = self._kind(column)
        if column in self.conditional:
            return 0 if kind in {"number", "integer"} else None
        if column in self.static_conditional and row == 0 and self.mode == "estres":
            return None
        if self.mode == "extremo":
            return self._extreme(row, column)
        stress = self.mode == "estres"
        seed = sum(ord(char) for char in column)
        if column in self._level:
            group = row // self._sizes[self._level[column]] + 1
            if kind in {"number", "integer"}:
                return self._number(column, (group - 1) * self._sizes[self._level[column]], group)
            if kind == "date":
                return self._date(column, (group - 1) * self._sizes[self._level[column]], (group * 9 + seed) % 360)
            group_row = (group - 1) * self._sizes[self._level[column]]
            return self._words(column, group_row, f"{column.replace('_', ' ').title()} {group}")
        if kind == "number":
            base = ((seed * 37 + row * 113) % 9000) / 7
            amount = base + 10 * (row + 1)
            if stress:
                amount *= 4
            return self._number(column, row, round(amount * (-1 if row % 11 == 5 else 1), 2))
        if kind == "date":
            return self._date(column, row, (row * 9 + seed) % 360)
        if kind == "integer":
            return self._number(column, row, row + 1 + seed % 50)
        return self._words(column, row)

    def _extreme(self, row: int, column: str) -> Any:
        seed = sum(ord(char) for char in column)
        kind = self._kind(column)
        if column in self._level:
            group = row // self._sizes[self._level[column]] + 1
            if kind in {"number", "integer"}:
                return self._number(column, (group - 1) * self._sizes[self._level[column]], group)
            if kind == "date":
                return self._date(column, (group - 1) * self._sizes[self._level[column]], group % 360)
            group_row = (group - 1) * self._sizes[self._level[column]]
            return self._words(column, group_row, f"{column.replace('_', ' ').title()} {group}")
        if kind == "number":
            return self._number(column, row, round((row % 23 + 1) * 137.45 * (-1 if row % 11 == 5 else 1), 2))
        if kind == "date":
            return self._date(column, row, 364)
        if kind == "integer":
            return self._number(column, row, row + 1 + seed % 50)
        return self._words(column, row)

    def _kind(self, column: str) -> str:
        chosen = self.kinds.get(column, "auto")
        if chosen != "auto":
            return chosen
        return self.inferred_kind(column)

    def inferred_kind(self, column: str) -> str:
        if column in self.numeric:
            return "number"
        if _DATE.search(column):
            return "date"
        if _NUMERIC.search(column):
            return "number"
        if _INTEGER.search(column):
            return "integer"
        return "text"

    def _number(self, column: str, row: int, amount: float | int) -> float | int:
        style = self.number_styles.get(column, "original")
        if style == "integer" or (style == "mixed" and row % 2 == 0):
            amount = int(round(amount))
        elif style == "decimal" or (style == "mixed" and row % 2 == 1):
            amount = round(float(amount) + 0.37, 2)
        return self._fit_number(column, amount)

    def _date(self, column: str, row: int, days: int) -> date | datetime:
        day = date(2026, 1, 1) + timedelta(days=days)
        if self.date_styles.get(column) == "datetime":
            return datetime(day.year, day.month, day.day, 8 + row % 12, (row * 7) % 60)
        return day

    def _words(self, column: str, row: int, prefix: str = "") -> str:
        width, size, bold = self.space.get(column, (38.0, 8.0, False))
        target = width * {"normal": 0.45, "estres": 0.9, "extremo": 1.7}[self.mode]
        if self.mode == "normal":
            target = min(target, 25.0)
        if prefix and text_width_mm(prefix, bold, size) > target:
            prefix = str(row // self._sizes[self._level[column]] + 1) if column in self._level else str(row + 1)
        start = (row * 7 + sum(map(ord, column))) % len(LOREM)
        words = [prefix] if prefix else []
        wide = self.styles.get(column) == "wide"
        source = (["WMWM", "WWMM", "MWMW", "WWWM"] * 12 if wide
                  else LOREM[start:] + LOREM + LOREM)
        for word in source:
            candidate = " ".join([*words, word])
            if not wide:
                candidate = candidate.capitalize()
            measured = text_width_mm(candidate, bold, size)
            if measured > target:
                continue
            words.append(word)
            if target - measured < size * PT_TO_MM:
                break
        result = " ".join(words)
        if not result:
            return "W" if wide else "a"
        return result if wide else result.capitalize()

    def _fit_number(self, column: str, value: float | int) -> float | int:
        specs = self.masks.get(column, [])
        width, size, bold = self.space.get(column, (38.0, 8.0, False))
        amount = value
        for _ in range(16):
            if all("#" not in _format(amount * (self.rows if total else 1), mask)
                   and text_width_mm(_format(amount, mask), bold, size) <= width for mask, total in specs) \
                    and (specs or text_width_mm(_format(amount, None), bold, size) <= width):
                return amount
            amount = round(amount / 10, 2) if isinstance(value, float) else int(amount / 10)
        return amount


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


def _sample_specs(definition: dict[str, Any]) -> tuple[dict[str, dict[str, tuple[float, float, bool]]],
                                                        dict[str, dict[str, list[tuple[str, bool]]]]]:
    """Ancho y máscaras de cada campo según las celdas donde aparece en el Word."""

    spaces: dict[str, dict[str, tuple[float, float, bool]]] = {}
    masks: dict[str, dict[str, list[tuple[str, bool]]]] = {}

    def visit(value: Any, table: dict[str, Any] | None = None) -> None:
        if isinstance(value, list):
            for item in value:
                visit(item, table)
            return
        if not isinstance(value, dict):
            return
        if "w" in value and "pd" in value and any(key in value for key in ("hd", "bd", "rs")):
            table = value
        if table and "cs" in value:
            for cell in value["cs"]:
                pads = table.get("pd") or [0, 0, 0, 0]
                widths = table.get("w") or []
                start, span = int(_num(cell.get("c"))), int(_num(cell.get("sp"), 1))
                width = max(sum(_num(part) for part in widths[start:start + span])
                            - _num(pads[0]) - _num(pads[2]), 1.0)
                for para in cell.get("ps", []):
                    runs = [run for line in para.get("ln", []) for run in line]
                    field_count = sum(len(VALUE_PATTERN.findall(str(run.get("t") or ""))) for run in runs)
                    static_width = sum(text_width_mm(VALUE_PATTERN.sub("", str(run.get("t") or "")),
                                                     int(_num(run.get("f"), 1)) in (2, 4), _num(run.get("s"), 8))
                                       for run in runs)
                    available = max((width - _num(para.get("li")) - _num(para.get("ri"))
                                     - max(_num(para.get("fi")), 0) - static_width) / max(field_count, 1), 1.0)
                    for line in para.get("ln", []):
                        for run in line:
                            size = _num(run.get("s"), 8)
                            bold = int(_num(run.get("f"), 1)) in (2, 4)
                            for match in VALUE_PATTERN.finditer(str(run.get("t") or "")):
                                kind, name, mask = match.group(1), match.group(2), match.group(3) or ""
                                if "." not in name:
                                    continue
                                query, column = name.split(".", 1)
                                previous = spaces.setdefault(query, {}).get(column)
                                if previous is None or available < previous[0]:
                                    spaces[query][column] = (available, size, bold)
                                if mask and re.search(r"[90]", mask) and not _DATE_MASK.search(mask):
                                    entry = (mask, kind == "SUM")
                                    found = masks.setdefault(query, {}).setdefault(column, [])
                                    if entry not in found:
                                        found.append(entry)
        for child in value.values():
            visit(child, table)

    visit(definition.get("layout") or {})
    return spaces, masks


def _visibility_fields(definition: dict[str, Any], active_tables: set[int]) -> tuple[dict[str, set[str]],
                                                                                     dict[str, set[str]],
                                                                                     dict[str, set[str]],
                                                                                     dict[str, set[str]]]:
    """Solo las columnas citadas por reglas de visibilidad reciben vacíos ficticios."""

    conditional: dict[str, set[str]] = {}
    group: dict[str, set[str]] = {}
    static: dict[str, set[str]] = {}
    numeric: dict[str, set[str]] = {}

    def add(name: str, target: dict[str, set[str]], query: str = "") -> None:
        owner, dot, column = str(name).upper().partition(".")
        if not dot:
            owner, column = query, owner
        if owner and column:
            target.setdefault(owner, set()).add(column)

    def visit(value: Any, table: dict[str, Any] | None = None) -> None:
        if isinstance(value, list):
            for item in value:
                visit(item, table)
            return
        if not isinstance(value, dict):
            return
        if value.get("k") in {"D", "G"}:
            table = value
        if table is not None and id(table) not in active_tables:
            return
        query = str(table.get("q") or "").upper() if table else ""
        if value is table and query:
            for names in value.get("vis", []):
                for name in names:
                    add(name, conditional, query)
                    add(name, numeric, query)
            for rule in value.get("gt", []):
                for name in rule.get("ss", []):
                    add(name, conditional, query)
                    add(name, group, query)
                    add(name, numeric, query)
        if "si" in value:
            for name in value["si"]:
                add(name, conditional if table else static, query)
        if "ln" in value:
            for line in value["ln"]:
                for run in line:
                    for match in VALUE_PATTERN.finditer(str(run.get("t") or "")):
                        if match.group(1) == "LABEL_IF":
                            add(match.group(2), conditional if table else static, query)
        for child in value.values():
            visit(child, table)

    visit(definition.get("layout") or {})
    return conditional, group, static, numeric


def _visibility_tables(layout: dict[str, Any]) -> list[dict[str, Any]]:
    """Tablas que tienen una regla con efecto visible, en orden estable del layout."""

    found: list[dict[str, Any]] = []

    def has_rule(value: Any) -> bool:
        if isinstance(value, list):
            return any(has_rule(item) for item in value)
        if not isinstance(value, dict):
            return False
        if "vis" in value or "row_if" in value or "si" in value:
            return True
        if any(isinstance(rule, dict) and rule.get("ss") for rule in value.get("gt", [])):
            return True
        return any(has_rule(child) for child in value.values())

    def visit(value: Any) -> None:
        if isinstance(value, list):
            for item in value:
                visit(item)
        elif isinstance(value, dict):
            if value.get("k") in {"D", "G"} and has_rule(value):
                found.append(value)
            for child in value.values():
                visit(child)

    visit(layout)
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


def _nonzero(value: Any) -> bool:
    """La regla numérica de visible_row: NULL y texto no numérico equivalen a cero."""

    return _num(value) != 0


class _Engine:
    """Lo mismo que RPT_LAYOUT.RENDER, con las filas de ``Sample`` en lugar de las consultas."""

    def __init__(self, definition: dict[str, Any], mode: str, active_visibility: set[int] | None = None,
                 fields: dict[str, Any] | None = None, source_map: dict[str, dict[str, Any]] | None = None) -> None:
        self.definition = definition
        self.mode = mode
        self.source_map = source_map or {}
        self.node_paths: dict[int, str] = {}
        def paths(value: Any, path: str = "") -> None:
            if isinstance(value, dict):
                if path in self.source_map:
                    self.node_paths[id(value)] = path
                for key, child in value.items():
                    if isinstance(child, (dict, list)):
                        paths(child, f"{path}/{key}")
            elif isinstance(value, list):
                for index, child in enumerate(value):
                    if isinstance(child, (dict, list)):
                        paths(child, f"{path}/{index}")
        paths(definition.get("layout") or {})
        # Modo «Bordes»: cada celda dibujada, con sus vecinas en la hoja (la misma línea).
        self.cell_hits: list[dict[str, Any]] = []
        self.path_index: dict[str, int] = {}
        self._table_index: dict[int, int] = {}
        self._data_paths: dict[str, bool] = {}
        self._row_tail: dict[tuple[int, int], tuple[float, list[int]]] = {}
        self.visibility_tables = _visibility_tables(definition.get("layout") or {})
        self.picture_urls: dict[str, str] = {}          # nombre de APEX -> copia del catálogo (data URL)
        self.picture_classes: dict[str, str] = {}
        self.table_ids = {id(table): index for index, table in enumerate(self.visibility_tables)}
        self.active_visibility = active_visibility or set()
        self.field_options: dict[str, dict[str, dict[str, str]]] = {}
        for name, option in (fields if isinstance(fields, dict) else {}).items():
            if not isinstance(name, str) or "." not in name or not isinstance(option, dict):
                continue
            query, column = name.upper().split(".", 1)
            if not re.fullmatch(r"[A-Z][A-Z0-9_$#]{0,29}", query) or not re.fullmatch(
                    r"[A-Z][A-Z0-9_$#]{0,29}", column):
                continue
            kind, style = option.get("type", "auto"), option.get("text", "lorem")
            number = option.get("number", "original")
            date_style = option.get("date", "original")
            if (kind in {"auto", "text", "number", "date"} and style in {"lorem", "wide"}
                    and number in {"original", "integer", "decimal", "mixed"}
                    and date_style in {"original", "dmy", "iso", "datetime"}):
                self.field_options.setdefault(query, {})[column] = {
                    "type": kind, "text": style, "number": number, "date": date_style}
        self.numeric = _numeric_columns(definition)
        self.sample_space, self.sample_masks = _sample_specs(definition)
        (self.conditional, self.group_conditional, self.static_conditional,
         visibility_numeric) = _visibility_fields(
             definition, {id(self.visibility_tables[index]) for index in self.active_visibility
                          if 0 <= index < len(self.visibility_tables)})
        for query, columns in visibility_numeric.items():
            self.numeric.setdefault(query, set()).update(columns)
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
        self.paragraph_seq = 0
        self.hidden_rows = 0
        self.logical_regions: dict[tuple[Any, ...], list[Any]] = {}
        self.logical_keys: list[list[str]] = []
        self.logical_sample: Sample | None = None

    # ------------------------------------------------------------ datos
    def sample(self, query: str, levels: list[list[str]] | None = None) -> Sample:
        query = query.upper()
        if query not in self.samples or (levels and not self.samples[query].levels):
            rows = {"normal": 12 if levels else 8, "estres": 100, "extremo": 200}[self.mode]
            self.samples[query] = Sample(query, self.mode, rows, levels or [], self.numeric.get(query, set()),
                                         self.sample_space.get(query, {}), self.sample_masks.get(query, {}),
                                         self.conditional.get(query, set()), self.group_conditional.get(query, set()),
                                         self.static_conditional.get(query, set()),
                                         {col: option["type"] for col, option in self.field_options.get(query, {}).items()},
                                         {col: option["text"] for col, option in self.field_options.get(query, {}).items()},
                                         {col: option["number"] for col, option in self.field_options.get(query, {}).items()},
                                         {col: option["date"] for col, option in self.field_options.get(query, {}).items()})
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

    def _sample_format(self, name: str, value: Any, mask: str | None) -> str:
        if "." in name:
            query, column = name.upper().split(".", 1)
            option = self.field_options.get(query, {}).get(column, {})
            kind = option.get("type", "auto")
            if kind == "date" and mask and not _DATE_MASK.search(mask):
                mask = None
            date_style = option.get("date", "original")
            if isinstance(value, (date, datetime)) and date_style != "original":
                mask = {"dmy": "DD/MM/YYYY", "iso": "YYYY-MM-DD",
                        "datetime": "DD/MM/YYYY HH24:MI"}[date_style]
        return _format(value, mask)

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
                result.append(self._shown("" if self.page_no is None else str(self.page_no)))
            elif token == "PAGES":
                result.append(self._shown("" if self.page_total is None else str(self.page_total)))
            elif token == "GENERATED_AT":
                result.append(self._shown(_format(datetime(2026, 12, 5, 9, 30), mask or "DD/MM/YYYY HH24:MI")))
            elif token == "REPORT_TITLE":
                result.append(self._shown(str(self.definition.get("report", {}).get("title", ""))))
            elif token == "APP_USER":
                result.append(self._shown("USUARIO"))
            elif kind in {"FIELD", "COLUMN"}:
                result.append(self._shown(self._sample_format(name, self._value(name), mask)))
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
        label_path = self.node_paths.get(id(para), "")
        if (not label_path or "cell" not in self.source_map.get(label_path, {})
                or any("{{" in str(run.get("t") or "") for line in lines for run in line)):
            label_path = ""
        label_original = "".join(str(run.get("t") or "") for line in lines for run in line) if label_path else ""
        li, ri, fi = _num(para.get("li")), _num(para.get("ri")), _num(para.get("fi"))
        limit = max(_num(w) - li - ri - fi, 0.1)
        cursor = y + _num(para.get("bf"))
        resolved: dict[tuple[int, int], str] = {}
        visible = bool(para.get("im"))
        markers = False
        if para.get("si") and not self._para_shown(para["si"]):
            if draw and self.query is None:     # como el motor: no ocupa alto; con «Resaltar datos», una marca
                self._collapsed(x, y, w, "SHOW_IF_NONZERO: " + ", ".join(para["si"]) + " vacías o en 0")
            return 0.0
        for i, line in enumerate(lines):
            for j, run in enumerate(line):
                raw = str(run.get("t") or "")
                if "img" in run:
                    visible = True
                    break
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
        if draw:
            self.paragraph_seq += 1
        paragraph_id = self.paragraph_seq
        marker_states: dict[tuple[int, int], list[Any]] = {}
        for i, line in enumerate(lines):
            height = max((_num(run.get("s")) for run in line), default=0.0) or _num(para.get("es"), 8) or 8
            height = max(height * 1.2 * PT_TO_MM, max((_num(run.get("h")) for run in line if "img" in run), default=0.0))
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
                        if "img" in line[index]:
                            self._image(left, state["y"] + max(height - _num(line[index].get("h")), 0), line[index])
                        else:
                            marker_state = marker_states.setdefault((i, index), [-1, False])
                            self._text(left, state["y"], height, text, line[index], width,
                                       f"{paragraph_id}-{i}-{index}", marker_state, label_path, label_original)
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
                    if draw:
                        self.images += 1
                    image_w = _num(run.get("w"))
                    if used[0] > 0 and used[0] + image_w > state["limit"]:
                        finish()
                    pieces.append([None, j, image_w])
                    used[0] += image_w
                    continue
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
        if draw:
            self._floating_images(para, x, y, w, state["y"] - y)
        return state["y"] + _num(para.get("af")) - y

    def _floating_images(self, para: dict[str, Any], x: float, y: float, w: float, h: float) -> None:
        """Sitúa el contorno de las imágenes flotantes con las referencias del Word."""

        page_w = _num(self.page_def.get("w"), 210)
        page_h = _num(self.page_def.get("h"), 297)
        mt, mb = _num(self.page_def.get("mt")), _num(self.page_def.get("mb"))
        for image in para.get("im") or []:
            self.images += 1
            x_base, x_span = {"C": (x, w), "M": (self.left, self.width), "G": (0, page_w)}.get(
                image.get("hr"), (x, w))
            y_base, y_span = {"P": (y, h), "M": (mt, page_h - mt - mb), "G": (0, page_h)}.get(
                image.get("vr"), (y, h))

            def coordinate(base: float, span: float, size: float, offset: str, align: str) -> float:
                if offset in image:
                    return base + _num(image[offset])
                return base + {"C": (span - size) / 2, "R": span - size, "B": span - size}.get(
                    image.get(align), 0)

            self._image(coordinate(x_base, x_span, _num(image.get("w")), "hx", "ha"),
                        coordinate(y_base, y_span, _num(image.get("h")), "vy", "va"), image)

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

    def _text(self, x: float, y: float, height: float, text: str, run: dict[str, Any], width: float,
              marker_prefix: str, marker_state: list[Any], label_path: str = "", label_original: str = "") -> None:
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
        names = list(dict.fromkeys(match.group(2) for match in VALUE_PATTERN.finditer(str(run.get("t") or ""))
                                   if "." in match.group(2)))
        field_attr = (f' data-field="{html.escape(names[0])}"' if len(names) == 1 else
                      f' data-fields="{html.escape(",".join(names))}"' if names else "")
        if field_attr:
            field_attr += f' data-row="{self.row}"'
        if label_path:
            field_attr += (f' data-layout-label="{html.escape(label_path)}"'
                           f' data-label-original="{html.escape(label_original)}"')
            row_path = label_path.split("/cs/", 1)[0]
            if "/hd/" in row_path and row_path in self.source_map:
                row = self._node_at(row_path)
                if isinstance(row, dict):
                    field_attr += self._row_attributes(row_path, row)
        self.texts += 1
        self._emit(f'<span class="t" style="{";".join(css)}"{field_attr}>'
                   f'{_marked(text, marker_prefix, marker_state)}</span>')
        for key, offset in (("u", 0.12), ("x", -0.3)):
            if key in run and width > 0:
                line_y = baseline + size * offset * PT_TO_MM
                self.line(x, line_y, x + width, line_y, size / 16, color, "single")

    def _image(self, x: float, y: float, run: dict[str, Any]) -> None:
        name = html.escape(str(run.get("img")))
        box = (f'left:{x:.3f}mm;top:{y:.3f}mm;width:{_num(run.get("w"), 20):.3f}mm;'
               f'height:{_num(run.get("h"), 10):.3f}mm')
        key = str(run.get("img"))
        if key in self.picture_urls:
            # La copia del catálogo, ajustada a su caja sin deformarse; cada imagen se define una sola vez.
            css = self.picture_classes.setdefault(key, f"pic{len(self.picture_classes)}")
            self._emit(f'<div class="image picture {css}" role="img" aria-label="{name}" title="{name}: copia '
                       f'local; el PDF usa el archivo de APEX" style="{box}"></div>')
        else:
            self._emit(f'<div class="image" title="{name}: archivo estático de APEX; el PDF usa la imagen real" '
                       f'style="{box}">{name}</div>')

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

    def _node_at(self, path: str) -> Any:
        node: Any = self.definition.get("layout") or {}
        for part in path.strip("/").split("/"):
            node = node[int(part)] if isinstance(node, list) else node[part]
        return node

    def _row_attributes(self, path: str, row: dict[str, Any]) -> str:
        role = "grupo" if row.get("g") else "títulos"
        repeat = bool(row.get("gh") if row.get("g") else not row.get("ho"))
        cells = [index for index, _ in enumerate(row.get("cs") or [])
                 if f"{path}/cs/{index}" in self.source_map]
        token = "GROUP" if row.get("g") else "TABLE_HEADER"
        inferred = not any(token in str(run.get("t") or "").upper()
                           for cell in row.get("cs") or [] for para in cell.get("ps") or []
                           for line in para.get("ln") or [] for run in line)
        return (f' data-layout-row="{html.escape(path)}" data-role="{role}"'
                f' data-repeat="{str(repeat).lower()}" data-inferred="{str(inferred).lower()}"'
                f' data-cells="{html.escape(json.dumps(cells))}"')

    def cell_x(self, table: dict[str, Any], column: int) -> float:
        widths = table.get("w") or []
        return self.left + _num(table.get("x")) + sum(_num(value) for value in widths[:column])

    @staticmethod
    def cell_w(table: dict[str, Any], column: int, span: int) -> float:
        widths = table.get("w") or []
        return sum(_num(value) for value in widths[column:column + span])

    def _row_control(self, table: dict[str, Any], row: dict[str, Any] | None,
                     y: float, height: float) -> None:
        if row is None or height <= 0:
            return
        path = row.get("_preview_path") or self.node_paths.get(id(row))
        if not path or path not in self.source_map:
            return
        if table.get("k") == "D" and "/hd/" not in path:
            return
        role = "grupo" if row.get("g") else ("títulos" if table.get("k") == "D" else "fila fija")
        cells = [index for index, _ in enumerate(row.get("cs") or [])
                 if f"{path}/cs/{index}" in self.source_map]
        if not cells:
            return
        left = self.cell_x(table, 0) + sum(_num(value) for value in table.get("w") or []) - 2.5
        attrs = self._row_attributes(path, row) if role != "fila fija" else (
            f' data-layout-row="{html.escape(path)}" data-role="{role}"'
            f' data-cells="{html.escape(json.dumps(cells))}"')
        self._emit(f'<button type="button" class="layout-row-control{" static" if role == "fila fija" else ""}"{attrs} '
                   f'title="Editar {role} del Word" '
                   f'style="left:{left:.3f}mm;top:{max(y - 1.7, 0):.3f}mm">✎</button>')

    def _touch_logical(self, table: dict[str, Any], row: dict[str, Any] | None,
                       y: float, height: float) -> None:
        if (table.get("k") != "D" or row is None or self.logical_sample is None
                or not self.logical_keys or ("g" not in row and row is not table.get("bd"))):
            return
        depth = len(row["g"]) if "g" in row else len(self.logical_keys)
        x = self.cell_x(table, 0)
        width = sum(_num(value) for value in table.get("w") or [])
        for level, keys in enumerate(self.logical_keys, 1):
            if level > depth:
                break
            value = tuple(self.logical_sample.value(self.row, key) for key in keys)
            ident = (self.current, id(table), level, value)
            region = self.logical_regions.get(ident)
            if region is None:
                self.logical_regions[ident] = [x, y, width, y + height, table]
            else:
                region[1], region[3] = min(region[1], y), max(region[3], y + height)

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
            self._touch_logical(table, row, y, total)
            self._row_control(table, row, y, total)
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
        self._hit_cells(table, cells, places, y, total, mode != CELL)
        return total

    def _hit_cells(self, table: dict[str, Any], cells: list[dict[str, Any]], places: list[tuple[float, float]],
                   y: float, height: float, stacked: bool) -> None:
        """Anota las celdas dibujadas para el modo «Bordes»: lugar, bordes y vecinas que comparten línea."""

        ids: list[int] = []
        table_number = self._table_index.setdefault(id(table), len(self._table_index))
        for item, (left, width) in zip(cells, places):
            path = self.node_paths.get(id(item))
            if not path:
                continue
            if path not in self._data_paths:
                self._data_paths[path] = in_data_table(self.definition.get("layout") or {}, path)
            borders = item.get("b") if isinstance(item.get("b"), dict) else {}
            ids.append(len(self.cell_hits))
            self.cell_hits.append({"p": self.current, "x": round(left, 3), "y": round(y, 3), "w": round(width, 3),
                                   "h": round(height, 3), "i": self.path_index.setdefault(path, len(self.path_index)),
                                   "tb": table_number, "c": int(_num(item.get("c"))),
                                   "d": int(self._data_paths[path]),
                                   "b": {side: borders[side] for side in "tblr" if borders.get(side)},
                                   "n": {"t": [], "b": [], "l": [], "r": []}})
        ordered = sorted(ids, key=lambda index: self.cell_hits[index]["x"])
        for first, second in zip(ordered, ordered[1:]):
            a, b = self.cell_hits[first], self.cell_hits[second]
            if abs(a["x"] + a["w"] - b["x"]) < 0.05:
                a["n"]["r"].append(second)
                b["n"]["l"].append(first)
        if not stacked:
            return
        key = (self.current, table_number)
        tail = self._row_tail.get(key)
        if tail is not None and abs(tail[0] - y) < 0.05:
            for upper in tail[1]:
                a = self.cell_hits[upper]
                for lower in ids:
                    b = self.cell_hits[lower]
                    if min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]) > 0.1:
                        a["n"]["b"].append(lower)
                        b["n"]["t"].append(upper)
        if ids:
            self._row_tail[key] = (y + height, ids)

    def border_cells(self) -> dict[str, Any]:
        """Lo que necesita el modo «Bordes» de la página: rutas y celdas dibujadas."""

        paths = sorted(self.path_index, key=self.path_index.__getitem__)
        return {"paths": paths, "cells": self.cell_hits}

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
            visibility_id = self.table_ids.get(ident)
            marker = f' data-visibility="{visibility_id}"' if visibility_id is not None else ""
            boxes[page].append(f'<div class="tbox{" data" if data else ""}" style="left:{x:.3f}mm;top:{top:.3f}mm;'
                               f'width:{width:.3f}mm;height:{max(bottom - top, 0.1):.3f}mm"{marker}><span>{label}</span></div>')
            table_path = self.node_paths.get(ident)
            if data and table_path and table_path in self.source_map:
                _template_row, heading_cells = header_template(table)
                boxes[page].append(
                    f'<button type="button" class="layout-table-control" data-layout-table="{html.escape(table_path)}" '
                    f'data-query="{html.escape(str(table.get("q") or ""))}" '
                    f'data-grid="{len(table.get("w") or [])}" '
                    f'data-headings="{html.escape(json.dumps(heading_cells, ensure_ascii=False), quote=True)}" '
                    f'title="Crear fila de títulos en esta tabla" '
                    f'style="left:{max(x + width - 8.5, 0):.3f}mm;top:{max(top - 2.5, 0):.3f}mm">＋</button>')
            if visibility_id is not None:
                pressed = visibility_id in self.active_visibility
                eye = ('<svg viewBox="0 0 24 24" aria-hidden="true">'
                       '<path d="M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6S2 12 2 12Z" '
                       'fill="none" stroke="currentColor" stroke-width="2"/>'
                       '<circle cx="12" cy="12" r="3" fill="currentColor"/>'
                       + ('<path d="M3 3 21 21" stroke="currentColor" stroke-width="2.5"/>'
                          if pressed else '') + '</svg>')
                boxes[page].append(
                    f'<button type="button" class="vis-icon{" data" if data else ""}{" active" if pressed else ""}" '
                    f'data-visibility="{visibility_id}" aria-pressed="{str(pressed).lower()}" '
                    f'aria-label="{("Mostrar tabla completa" if pressed else "Probar regla de visibilidad")}: {label}" '
                    f'title="{label}: {"volver a todos los datos" if pressed else "probar la regla de visibilidad"}" '
                    f'style="left:{max(x - 2.5, 0.5):.3f}mm;top:{max(top - 2.5, 0.5):.3f}mm">{eye}</button>')
        return boxes, len(outside)

    def logical_boxes(self) -> list[list[str]]:
        """Límites de la consulta y de cada subgrupo, separados de las tablas físicas del Word."""

        boxes: list[list[str]] = [[] for _ in self.pages]
        for (page, ident), (x, top, width, bottom, table) in self.extents.items():
            if table.get("k") != "D":
                continue
            query = html.escape(str(table.get("q") or "Datos"))
            boxes[page].append(f'<div class="lbox table-level" style="left:{x:.3f}mm;top:{top:.3f}mm;'
                               f'width:{width:.3f}mm;height:{max(bottom-top, .1):.3f}mm">'
                               f'<span>Consulta {query}</span></div>')
        for (page, _ident, level, value), (x, top, width, bottom, _table) in self.logical_regions.items():
            inset = min((level - 1) * 2, width / 4)
            shown = html.escape(" · ".join(str(item) for item in value))
            boxes[page].append(f'<div class="lbox group-level level-{min(level, 4)}" '
                               f'style="left:{x + inset:.3f}mm;top:{top:.3f}mm;'
                               f'width:{max(width - inset, .1):.3f}mm;height:{max(bottom-top, .1):.3f}mm">'
                               f'<span>Nivel {level}: {shown}</span></div>')
        return boxes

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

    def _static_rows(self, table: dict[str, Any]) -> list[dict[str, Any]]:
        rows = list(table.get("rs", []))
        if self.table_ids.get(id(table)) in self.active_visibility:
            return [row for row in rows if "row_if" not in row]
        return rows

    def data_table(self, table: dict[str, Any]) -> None:
        query = str(table.get("q") or "").upper()
        apply_visibility = self.table_ids.get(id(table)) in self.active_visibility
        rows_all = [dict(row, _preview_path=self.node_paths.get(id(row))) for row in table.get("hd", [])]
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
        saved_logical = (self.logical_sample, self.logical_keys)
        self.logical_sample = sample
        self.logical_keys = []
        for keys in levels:
            self.logical_keys.append([*(self.logical_keys[-1] if self.logical_keys else []), *keys])
        count = sample.rows
        everything = list(range(count))
        saved = (self.query, self.row, self.sum_rows)
        self.query, self.row, self.sum_rows = query, 0, everything

        def same(columns: list[Any], row: int) -> list[int]:
            key = self._key(sample, row, columns)
            return [other for other in everything if self._key(sample, other, columns) == key]

        visible = [all(any(_nonzero(sample.value(row, str(column))) for column in rule)
                       for rule in (table.get("vis", []) if apply_visibility else [])) for row in everything]
        for rule in (table.get("gt", []) if apply_visibility else []):
            if "ss" not in rule:
                continue                              # fórmulas de Reports: no se calculan sin Oracle
            keys = rule.get("g", [])
            for row in everything:
                if visible[row] and not any(sum(_num(sample.value(other, str(column)))
                                                for other in same(keys, row)) != 0 for column in rule["ss"]):
                    visible[row] = False

        if apply_visibility:
            self.hidden_rows += count - sum(visible)
            if not any(visible) and table.get("he"):
                self._extent(table, self.y, 0.1)  # deja el ojo disponible para restaurar la tabla
                self.query, self.row, self.sum_rows = saved
                self.logical_sample, self.logical_keys = saved_logical
                return

        def group_visible(columns: list[Any], row: int) -> bool:
            return any(visible[other] for other in same(columns, row))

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
                and (not (apply_visibility and (table.get("vg") or table.get("vh") or closing.get("hx")))
                     or group_visible(closing["g"], r))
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
                    if apply_visibility and (table.get("vg") or table.get("vh") or groups[j].get("hx")) and not group_visible(groups[j]["g"], r):
                        j = last + 1
                        continue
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
            if body and visible[r]:
                self.data_row(table, body, page_header)
            for f, closing in enumerate(closings):
                keys = closing.get("g", [])
                if r == count - 1 or self._key(sample, r, keys) != self._key(sample, r + 1, keys):
                    if apply_visibility and (table.get("vg") or table.get("vh") or closing.get("hx")) and not group_visible(keys, r):
                        continue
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
        self.logical_sample, self.logical_keys = saved_logical

    # ------------------------------------------------------------ bloques
    def range_height(self, blocks: list[dict[str, Any]], first: int, last: int) -> float:
        total = 0.0
        for block in blocks[first:last + 1]:
            if "bottom_only" in block or "group_only" in block:
                continue
            if block.get("k") == "P":
                total += self.paragraph(block, 0, 0, self.width, False)
            elif block.get("k") == "G":
                total += self.rows_height(block, self._static_rows(block))
        return total

    def blocks_height(self, blocks: list[dict[str, Any]]) -> float:
        total = 0.0
        for block in blocks:
            if block.get("k") == "P":
                total += self.paragraph(block, 0, 0, self.width, False)
            elif block.get("k") == "G":
                total += self.rows_height(block, self._static_rows(block))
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
                rows = self._static_rows(block)
                if self.table_ids.get(id(block)) in self.active_visibility:
                    self.hidden_rows += len(block.get("rs", [])) - len(rows)
                if not rows and id(block) in self.table_ids:
                    self._extent(block, self.y, 0.1)  # conserva el control para restaurar la tabla
                self.draw_rows(block, rows, flow)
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


def _marked(text: str, prefix: str, state: list[Any]) -> str:
    """Conserva la identidad de un dato aunque el motor lo dibuje en varios renglones."""

    ordinal, active = state
    out: list[str] = []
    if active:
        out.append(f'<span class="v" data-value-id="{prefix}-{ordinal}">')
    for part in re.split(f"([{_OPEN}{_CLOSE}])", text):
        if part == _OPEN:
            if active:
                out.append("</span>")
            ordinal += 1
            active = True
            out.append(f'<span class="v" data-value-id="{prefix}-{ordinal}">')
        elif part == _CLOSE:
            if active:
                out.append("</span>")
                active = False
        else:
            out.append(html.escape(part))
    if active:
        out.append("</span>")
    state[:] = [ordinal, active]
    return "".join(out)


def header_template(table: dict[str, Any]) -> tuple[int, list[dict[str, Any]]]:
    """Fila existente que mejor describe las celdas visibles de un encabezado."""

    candidates = list(enumerate(table.get("hd") or []))
    if not candidates and isinstance(table.get("bd"), dict):
        candidates = [(-1, table["bd"])]
    ranked: list[tuple[tuple[int, int], int, list[dict[str, Any]]]] = []
    for row_index, row in candidates:
        cells = []
        for cell in row.get("cs") or []:
            raw = " ".join(str(run.get("t") or "") for para in cell.get("ps") or []
                           for line in para.get("ln") or [] for run in line)
            label = re.sub(r"\{\{[^{}]*\}\}", "", raw).strip()
            cells.append({"c": int(_num(cell.get("c"))), "sp": int(_num(cell.get("sp"), 1)),
                          "text": label[:80]})
        if cells:
            ranked.append(((sum(bool(cell["text"]) for cell in cells), len(cells)), row_index, cells))
    if not ranked:
        return -1, [{"c": index, "sp": 1, "text": ""} for index in range(len(table.get("w") or []))]
    _score, row_index, cells = max(ranked, key=lambda item: item[0])
    return row_index, cells


def render(definition: dict[str, Any], mode: str = "normal", *, title: str = "",
           visibility: list[int] | None = None, fields: dict[str, Any] | None = None,
           editor_key: str = "", source_map: dict[str, dict[str, Any]] | None = None,
           layout_revision: int = 0, border_paths: dict[str, list[str]] | None = None,
           images: dict[str, str] | None = None) -> str:
    """HTML completo de la vista previa (sin recursos externos)."""

    if mode not in MODES:
        raise ValueError(f"Modo de vista previa desconocido: {mode}")
    label = {"normal": "", "estres": "Estrés: 100 filas y textos cerca del ancho disponible",
             "extremo": "Extremo: 200 filas y textos de hasta dos líneas"}[mode]
    if not definition.get("layout"):
        raise ValueError("La definición no tiene layout: compile el proyecto para ver la vista previa.")
    active = {int(index) for index in (visibility or []) if isinstance(index, int) and not isinstance(index, bool)}
    engine = _Engine(definition, mode, active, fields, source_map)
    engine.picture_urls = dict(images or {})
    try:
        result = engine.render()
    except RecursionError:                                    # pragma: no cover - layout circular
        raise ValueError("El layout no se puede dibujar (anidación sin fin).") from None
    if mode in {"estres", "extremo"} and engine.samples:
        largest = max(sample.rows for sample in engine.samples.values())
        expected = 100 if mode == "estres" else 200
        if largest > expected:
            label = label.replace(f"{expected} filas", f"hasta {largest} filas")
    page = engine.page_def
    width, height = _num(page.get("w"), 210), _num(page.get("h"), 297)
    left = _num(page.get("ml"), 15)
    body_w = width - left - _num(page.get("mr"), 15)
    boxes, outside = engine.table_boxes()
    logical_boxes = engine.logical_boxes()
    sheets = []
    total = len(result["pages"])
    area = (f'<div class="area" style="left:{left:.3f}mm;top:{result["top"]:.3f}mm;width:{body_w:.3f}mm;'
            f'height:{max(result["limit"] - result["top"], 0):.3f}mm"></div>')
    for number, items in enumerate(result["pages"], 1):
        sheets.append(f'<div class="sheet" style="width:{width:.3f}mm;height:{height:.3f}mm">{area}'
                      + "".join(items) + "".join(boxes[number - 1]) + "".join(logical_boxes[number - 1])
                      + f'<div class="num">{number} / {total}</div></div>')
    summary = f"{total} {'página' if total == 1 else 'páginas'}"
    if engine.hidden_rows:
        summary += f" · {engine.hidden_rows} {'fila omitida' if engine.hidden_rows == 1 else 'filas omitidas'} por visibilidad"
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
        summary += f" · {engine.images} imagen(es)"
    errors = "".join(f"<div class=\"error\">En APEX el reporte fallaría: {html.escape(message)}.</div>"
                     for message in engine.errors)
    field_names = {match.group(2).upper() for match in VALUE_PATTERN.finditer(
        json.dumps(definition.get("layout", {}), ensure_ascii=False)) if "." in match.group(2)}
    inferred = {}
    for name in field_names:
        query, column = name.split(".", 1)
        sample = engine.samples.get(query)
        if sample:
            kind = sample.inferred_kind(column)
            inferred[name] = "number" if kind == "integer" else kind
    return (_PAGE.replace("__TITLE__", html.escape(title or "Vista previa")).replace("__MODE__", f"<b>{html.escape(label)}</b>" if label else "")
            .replace("__SUMMARY__", html.escape(summary))
            .replace("__NOTE__", "✎ edita filas y rótulos del Word; ＋ crea títulos. "
                                 '<svg class="note-eye" viewBox="0 0 24 24" role="img" aria-label="Ojo abierto">'
                                 '<path d="M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6S2 12 2 12Z" '
                                 'fill="none" stroke="currentColor" stroke-width="2"/>'
                                 '<circle cx="12" cy="12" r="3" fill="currentColor"/></svg>'
                                 " prueba reglas de visibilidad.")
            .replace("__ERRORS__", errors).replace("__MARGINS__", html.escape(margins))
            .replace("__WIDTH__", f"{width:.3f}")
            .replace("__MODE_KEY__", mode).replace("__VISIBILITY__", json.dumps(sorted(active)))
            .replace("__LAYOUT_REVISION__", str(int(layout_revision)))
            .replace("__FIELD_OPTIONS__", json.dumps({f"{query}.{column}": option
                                                        for query, columns in engine.field_options.items()
                                                        for column, option in columns.items()}))
            .replace("__INFERRED_TYPES__", json.dumps(inferred))
            .replace("__BORDER_CELLS__", json.dumps({**engine.border_cells(), "set": border_paths or {}},
                                                    ensure_ascii=False, separators=(",", ":"))
                     .replace("<", "\\u003c"))
            .replace("__PROJECT_KEY__", json.dumps(editor_key or title or "Vista previa", ensure_ascii=False)
                     .replace("<", "\\u003c"))
            .replace("__SHEETS__", "".join(sheets))
            .replace("</head>", "".join(
                f'<style>.{css} {{ background: url("{engine.picture_urls[name]}") center / contain no-repeat; }}</style>'
                for name, css in engine.picture_classes.items()) + "</head>", 1))


def element_count(html_text: str) -> int:
    return html_text.count('class="t"') + html_text.count('class="v"') + html_text.count("<table")


_PAGE = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><title>__TITLE__</title>
<style>
  * { box-sizing: border-box; }
  html, body { margin: 0; background: #eceef1; color: #000; }
  .bar { position: sticky; top: 0; z-index: 4; display: flex; flex-wrap: wrap; gap: 2px 14px; align-items: baseline;
         padding: 7px 12px; font: 12px "Segoe UI", Arial, sans-serif; color: #5d646d; background: #fff;
         border-bottom: 1px solid #d6dade; }
  .bar b { font: 600 13px Bahnschrift, "Segoe UI", sans-serif; color: #1f1f1f; }
  .bar label { display: inline-flex; gap: 4px; align-items: center; cursor: pointer; }
  #summary { color: #1f1f1f; }
  .note { flex-basis: 100%; font: 11px "Segoe UI", Arial, sans-serif; color: #8b929b; }
  .note-eye { display: inline-block; width: 13px; height: 13px; color: #a65e00; vertical-align: -2px; }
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
  .tbox.focus { display: block; outline-width: 2px; }
  .lbox { position: absolute; display: none; z-index: 1; border: 1.4px dashed #6550a8;
          background: rgba(101, 80, 168, .035); pointer-events: none; }
  .lbox span { position: absolute; right: 0; top: 0; padding: 0 3px; background: #6550a8; color: #fff;
               font: 600 7pt "Segoe UI", Arial, sans-serif; white-space: nowrap; }
  .lbox.table-level { border-color: #315f9a; background: rgba(49, 95, 154, .025); }
  .lbox.table-level span { background: #315f9a; }
  .lbox.level-2 { border-color: #9b5a2d; }
  .lbox.level-2 span { background: #9b5a2d; }
  .lbox.level-3, .lbox.level-4 { border-color: #9a3c70; }
  .lbox.level-3 span, .lbox.level-4 span { background: #9a3c70; }
  body.logical .lbox { display: block; }
  .layout-row-control, .layout-table-control { position: absolute; z-index: 2; width: 5mm; height: 5mm;
       border: 1px solid #496083; border-radius: 50%; background: #f3f7ff; color: #304b74;
       box-shadow: 0 2px 5px rgba(0,0,0,.24); padding: 0; font: 700 10pt Arial; cursor: pointer; }
  .layout-row-control { opacity: .22; }
  .layout-row-control:hover, .layout-row-control:focus-visible,
  .layout-table-control:hover { background: #496083; color: #fff; opacity: 1; }
  .layout-row-control.static { display: none; }
  body.logical .layout-row-control.static { display: block; opacity: 0; }
  body.logical .layout-row-control.static:hover, body.logical .layout-row-control.static:focus-visible { opacity: 1; }
  .layout-row-control.layout-selected, .layout-table-control.layout-selected, .t.layout-selected {
       outline: 2px solid #496083; outline-offset: 1px; opacity: 1; }
  .layout-table-control { border-color: #17804a; background: #ecfff2; color: #08683a; }
  .layout-table-control:hover { background: #1c874b; }
  .t[data-layout-label] { cursor: pointer; }
  .t[data-layout-label]:hover { background: #e7eaff; outline: 1px solid #6550a8; }
  .vis-icon { position: absolute; z-index: 1; width: 5.4mm; height: 5.4mm; padding: 0; border: 1.5px solid #a65e00;
              border-radius: 50%; background: #fff8e8; color: #8f5400; box-shadow: 0 2px 5px rgba(0,0,0,.3);
              font: 700 10pt Arial, sans-serif; line-height: 1; cursor: pointer; }
  .vis-icon.data { border-color: #17804a; background: #ecfff2; color: #08683a; }
  .vis-icon svg { width: 3.7mm; height: 3.7mm; display: block; margin: auto; }
  .vis-icon:hover, .vis-icon:focus-visible, .vis-icon.active { background: #f2aa3e; color: #fff; }
  .vis-icon.data:hover, .vis-icon.data:focus-visible, .vis-icon.data.active { background: #1c874b; color: #fff; }
  .v { background: transparent; }
  body.marks .v { background: rgba(36, 80, 143, .14); }
  .v.hovered, body.marks .v.hovered { background: #ffe4a8; outline: 1px solid #bd791b; outline-offset: 1px; }
  .t[data-field] .v, .t[data-fields] .v { cursor: pointer; }
  .v.selected, body.marks .v.selected { background: #ffe4a8; outline: 1.5px solid #bd791b; outline-offset: 1px; }
  #field-link, #layout-link { position: fixed; inset: 0; width: 100vw; height: 100vh; z-index: 5; pointer-events: none; }
  #field-editor, #layout-editor { position: fixed; z-index: 6; width: 252px; padding: 0 12px 12px; border: 1px solid #bdc7d2;
                  border-radius: 9px; background: #fff; box-shadow: 0 7px 22px rgba(22, 36, 52, .25);
                  font: 12px "Segoe UI", Arial, sans-serif; color: #253443; overflow: auto; }
  #layout-editor { width: 290px; max-height: calc(100vh - 16px); }
  #field-editor[hidden], #field-link[hidden], #layout-editor[hidden], #layout-link[hidden] { display: none; }
  #field-editor [hidden], #layout-editor [hidden] { display: none; }
  #field-drag, #layout-drag { display: flex; align-items: center; gap: 6px; margin: 0 -12px 10px; padding: 9px 12px;
                border-bottom: 1px solid #e2e6eb; cursor: move; user-select: none; font-weight: 700; }
  #field-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  #field-close { margin-left: auto; border: 0; background: transparent; color: #5a6877; cursor: pointer; font-size: 18px; }
  #field-editor label, #layout-editor label { display: block; margin: 8px 0; }
  #field-editor select, #layout-editor select, #layout-editor input { display: block; width: 100%; margin-top: 4px; padding: 6px; border: 1px solid #adb8c4;
                         border-radius: 4px; background: #fff; color: inherit; }
  #layout-editor button:not(#layout-close) { margin: 6px 0; padding: 6px 8px; border: 1px solid #adb8c4;
      border-radius: 4px; background: #f7f9fb; color: inherit; cursor: pointer; }
  #layout-editor button.primary { background: #304b74; color: #fff; border-color: #304b74; }
  #layout-editor details { border-top: 1px solid #e2e6eb; margin-top: 10px; padding-top: 8px; }
  #layout-editor details summary { color: #304b74; font-weight: 600; cursor: pointer; }
  #layout-editor details[open] summary { margin-bottom: 6px; }
  #layout-editor .layout-hint { color: #687684; margin: 5px 0; }
  #layout-close { margin-left: auto; border: 0; background: transparent; color: #5a6877; cursor: pointer; font-size: 18px; }
  #layout-editor hr { border: 0; border-top: 1px solid #e2e6eb; margin: 10px 0; }
  .borders-toggle span { color: #a65e00; font-weight: 600; margin-left: 3px; }
  body.borders .sheet { cursor: crosshair; }
  body.borders .layout-row-control, body.borders .layout-table-control, body.borders .vis-icon { display: none; }
  .bhit { position: absolute; z-index: 2; pointer-events: none; box-sizing: border-box; }
  .bhit.hover { outline: 1px dashed #2f6fb2; background: rgba(47, 111, 178, .06); }
  .bhit.sel { outline: 1.5px solid #2f6fb2; background: rgba(47, 111, 178, .12); }
  .bhit.set { outline: 1px dotted #c27c0e; }
  .bside { position: absolute; z-index: 3; pointer-events: none; background: #f08c00; opacity: .85; }
  #border-editor { position: fixed; z-index: 6; right: 12px; top: 84px; width: 270px; max-height: calc(100vh - 96px);
                   overflow: auto; padding: 0 12px 12px; border: 1px solid #bdc7d2; border-radius: 9px; background: #fff;
                   box-shadow: 0 7px 22px rgba(22, 36, 52, .25); font: 12px "Segoe UI", Arial, sans-serif; color: #26323d; }
  #border-editor[hidden], #border-editor [hidden] { display: none; }
  #border-editor .be-head { display: flex; align-items: center; margin: 0 -12px 8px; padding: 9px 12px;
                            border-bottom: 1px solid #e2e6eb; font-weight: 700; }
  #border-close { margin-left: auto; border: 0; background: transparent; color: #5a6877; cursor: pointer; font-size: 18px; }
  #border-editor label { display: block; margin: 7px 0; }
  #border-editor label.check { display: flex; gap: 6px; align-items: flex-start; }
  #border-editor select { display: block; width: 100%; margin-top: 4px; padding: 5px; border: 1px solid #adb8c4; border-radius: 4px; }
  #border-editor .be-sides { display: grid; grid-template-columns: 1fr 1fr; gap: 0 8px; }
  #border-editor .be-sides label { margin: 3px 0; }
  #border-editor .be-row { display: flex; gap: 6px; flex-wrap: wrap; }
  #border-editor button:not(#border-close) { margin: 4px 0; padding: 5px 8px; border: 1px solid #adb8c4; border-radius: 4px;
                                             background: #f7f9fb; color: inherit; cursor: pointer; }
  #border-editor button.primary:not(#border-close) { background: #304b74; color: #fff; border-color: #304b74; width: 100%;
                                                    font-weight: 600; padding: 7px 8px; }
  #border-editor button.primary:not(#border-close):disabled { background: #e8edf2; color: #7b8794; border-color: #c9d2db; }
  #border-editor button:disabled { opacity: .5; cursor: default; }
  #border-editor .be-colors { display: flex; gap: 4px; align-items: center; margin-top: 4px; }
  #border-editor .be-colors button { width: 22px; height: 22px; padding: 0 !important; margin: 0 !important; }
  #border-editor input[type=color] { width: 34px; height: 24px; padding: 0; border: 1px solid #adb8c4; }
  #border-editor .hint { color: #687684; margin: 6px 0; line-height: 1.35; }
  #border-current { white-space: pre-line; }
  #field-reset { margin-top: 6px; padding: 6px 8px; border: 1px solid #adb8c4; border-radius: 4px;
                 background: #f7f9fb; color: inherit; cursor: pointer; }
  #field-editor small { display: block; margin-top: 8px; color: #687684; }
  .cx { position: absolute; display: none; height: 0; border-top: 1px dashed rgba(81, 104, 126, .75); }
  body.marks .cx { display: block; }
  .overflow { border-top: 2px solid #b3261e; }
  .image { border: 1px dashed #8a8f96; color: #6b7076; font: 7pt Arial; padding: 1mm; overflow: hidden; }
  .image.picture { border: 0; padding: 0; }
</style></head>
<body>
<div class="bar">__MODE__<span id="summary">__SUMMARY__</span>
  <label><input type="checkbox" id="marks"> Resaltar datos</label>
  <label title="Los márgenes de la hoja del Word; arriba y abajo, donde empieza y termina el cuerpo entre el encabezado y el pie"><input type="checkbox" id="guides"> Márgenes</label>
  <label title="Recuadra cada tabla física del Word: verde las de datos, naranja las fijas"><input type="checkbox" id="tables"> Resaltar tablas (Word)</label>
  <label title="Muestra las consultas y sus grupos anidados, independientemente de los bordes del Word"><input type="checkbox" id="logical"> Resaltar tablas (lógico)</label>
  <label class="borders-toggle" title="Elija ancho, tipo y color de las líneas de las tablas. En las tablas de datos se guarda en el proyecto; en las fijas, en el Word"><input type="checkbox" id="borders-mode"> Bordes<span id="borders-count"></span></label>
  <span class="margins">__MARGINS__</span>
  __ERRORS__<span class="note">__NOTE__</span></div>
<div id="pages">__SHEETS__</div>
<svg id="field-link" hidden aria-hidden="true"><line stroke="#ae761e" stroke-width="1.5" stroke-dasharray="4 4"/></svg>
<svg id="layout-link" hidden aria-hidden="true"><line stroke="#496083" stroke-width="1.5" stroke-dasharray="4 4"/></svg>
<aside id="field-editor" hidden aria-label="Editar dato ficticio">
  <div id="field-drag"><span>Muestra:</span><span id="field-name"></span><button id="field-close" type="button" aria-label="Cerrar">×</button></div>
  <label id="field-choice-wrap" hidden>Campo<select id="field-choice"></select></label>
  <label>Tipo de dato<select id="field-type"><option value="auto">Automático</option><option value="text">Texto</option>
    <option value="number">Número</option><option value="date">Fecha</option></select></label>
  <label id="field-text-wrap" hidden>Texto de ejemplo<select id="field-text"><option value="lorem">Lorem ipsum</option>
    <option value="wide">Letras anchas (W/M)</option></select></label>
  <label id="field-number-wrap" hidden>Valores numéricos<select id="field-number">
    <option value="original">Original del documento</option><option value="integer">Enteros</option>
    <option value="decimal">Decimales</option><option value="mixed">Enteros y decimales</option></select></label>
  <label id="field-date-wrap" hidden>Formato de fecha<select id="field-date">
    <option value="original">Original del documento</option><option value="dmy">DD/MM/AAAA</option>
    <option value="iso">AAAA-MM-DD</option><option value="datetime">DD/MM/AAAA HH:MM</option></select></label>
  <button id="field-reset" type="button">Restaurar formato original</button>
  <small>Preferencia de la Vista previa. No modifica el PDF compilado.</small>
</aside>
<aside id="layout-editor" hidden aria-label="Editar diseño del Word">
  <div id="layout-drag"><strong id="layout-title">Diseño del Word</strong><button id="layout-close" type="button" aria-label="Cerrar">×</button></div>
  <div id="layout-row-pane" hidden>
    <p id="layout-inferred" hidden>El compilador ya trata esta fila como título o grupo. Al aplicar el cambio, se escribirá el marcador en el Word.</p>
    <label id="layout-repeat-label">Comportamiento<select id="layout-repeat">
      <option value="repeat">Repetir al continuar en otra página</option><option value="once">Solo al inicio</option>
    </select></label>
    <button id="layout-apply-row" class="primary" type="button">Aplicar al Word</button>
  </div>
  <div id="layout-label-pane" hidden>
    <label>Rótulo existente<input id="layout-label-edit" maxlength="120"></label>
    <button id="layout-save-label" class="primary" type="button">Guardar en el Word</button>
  </div>
  <div id="layout-table-pane" hidden>
    <strong>Rótulos existentes de esta tabla</strong>
    <label>Rótulo<select id="layout-existing-label"></select></label>
    <button id="layout-edit-selected-label" type="button">Editar rótulo</button>
    <p id="layout-no-labels" class="layout-hint" hidden>No hay rótulos fijos visibles en esta tabla.</p>
    <details id="layout-new-header-pane"><summary>Crear otra fila de títulos</summary>
      <p id="layout-heading-note" class="layout-hint"></p><div id="layout-headings"></div>
      <label>Comportamiento<select id="layout-new-repeat">
        <option value="repeat">Repetir en cada página</option><option value="once">Solo al inicio</option>
      </select></label>
      <button id="layout-create-header" class="primary" type="button">Crear en el Word</button>
    </details>
  </div>
  <small>El cambio se escribe en el Word y actualiza la Vista previa.</small>
  <details id="layout-add-label-pane" hidden><summary>Añadir rótulo en una celda de esta fila</summary>
    <label>Celda<select id="layout-cell"></select></label>
    <label>Texto del rótulo<input id="layout-label-new" maxlength="120"></label>
    <label>Mostrar solo si tiene valor (opcional)<input id="layout-condition" placeholder="CONSULTA.COLUMNA"></label>
    <button id="layout-add-label" type="button">Añadir rótulo al Word</button>
  </details>
</aside>
<aside id="border-editor" hidden aria-label="Bordes de las tablas">
  <div class="be-head">Bordes<button id="border-close" type="button" aria-label="Salir del modo Bordes">×</button></div>
  <p id="border-help" class="hint">Haga clic en una celda; cerca de un lado elige solo ese lado. Ctrl+clic agrega celdas.</p>
  <div id="border-body" hidden>
    <p id="border-where" class="hint"></p>
    <p id="border-current" class="hint"></p>
    <div class="be-sides">
      <label><input type="checkbox" data-side="t"> Arriba</label><label><input type="checkbox" data-side="b"> Abajo</label>
      <label><input type="checkbox" data-side="l"> Izquierda</label><label><input type="checkbox" data-side="r"> Derecha</label>
    </div>
    <div class="be-row"><button id="border-box" type="button">Contorno</button><button id="border-row" type="button">Toda la fila</button>
      <button id="border-col" type="button">Toda la columna</button></div>
    <label>Ancho<select id="border-width"><option value="0">0 pt (sin línea)</option><option value="0.25">0,25 pt</option><option value="0.5">0,5 pt</option>
      <option value="0.75">0,75 pt</option><option value="1">1 pt</option><option value="1.5">1,5 pt</option>
      <option value="2.25">2,25 pt</option><option value="3">3 pt</option><option value="4.5">4,5 pt</option><option value="6">6 pt</option></select></label>
    <label>Tipo<select id="border-style"><option value="single">Continuo</option><option value="dotted">Punteado</option>
      <option value="dashSmallGap">Guiones cortos</option><option value="dashed">Guiones</option><option value="dotDash">Raya y punto</option>
      <option value="dotDotDash">Raya y dos puntos</option><option value="double">Doble</option><option value="triple">Triple</option></select></label>
    <label>Color<span class="be-colors"><input type="color" id="border-color" value="#000000">
      <button type="button" data-color="000000" title="Negro" style="background:#000"></button>
      <button type="button" data-color="808080" title="Gris" style="background:#808080"></button>
      <button type="button" data-color="BFBFBF" title="Gris claro" style="background:#bfbfbf"></button>
      <button type="button" data-color="D9D9D9" title="Gris muy claro" style="background:#d9d9d9"></button>
      <button type="button" data-color="FFFFFF" title="Blanco" style="background:#fff"></button></span></label>
    <label class="check"><input type="checkbox" id="border-shared" checked> También la celda vecina que comparte la línea</label>
    <p class="hint">Cada cambio se aplica al momento.</p>
    <button id="border-word" class="primary" type="button" title="Vuelve los lados marcados al borde que tienen en el Word">Revertir cambio</button>
    <div class="be-row"><button id="border-copy" type="button">Copiar bordes</button><button id="border-paste" type="button">Pegar bordes</button></div>
    <p id="border-note" class="hint"></p>
  </div>
</aside>
<script type="application/json" id="border-cells">__BORDER_CELLS__</script>
<script>
(function () {
  const pages = document.getElementById("pages");
  const activeVisibility = new Set(__VISIBILITY__);
  const previewMode = "__MODE_KEY__";
  const fieldOptions = __FIELD_OPTIONS__;
  const inferredTypes = __INFERRED_TYPES__;
  const layoutRevision = __LAYOUT_REVISION__;
  const editorKey = "preview.editor." + __PROJECT_KEY__;
  const icon = node => node instanceof Element ? node.closest(".vis-icon") : null;
  // Ctrl+ / Ctrl− / Ctrl+0: dentro de la ventana de trabajo, el zoom es el de la ventana; en la vista
  // previa en grande, el de esa ventana. Abierta en un navegador, el navegador hace su propio zoom.
  document.addEventListener("keydown", event => {
    if (!(event.ctrlKey || event.metaKey) || event.altKey) return;
    const step = event.key === "+" || event.key === "=" || event.code === "NumpadAdd" ? 1
      : event.key === "-" || event.code === "NumpadSubtract" ? -1
      : event.key === "0" || event.code === "Numpad0" ? 0 : null;
    if (step === null) return;
    if (window.parent !== window && typeof window.parent.changeZoom === "function") {
      event.preventDefault();
      window.parent.run(() => window.parent.changeZoom(step));
    } else if (window.pywebview?.api?.zoom) {
      event.preventDefault();
      window.pywebview.api.zoom(step, "preview");
    }
  });
  const value = node => node instanceof Element ? node.closest(".v[data-value-id]") : null;
  const valueGroups = new Map();
  for (const part of document.querySelectorAll(".v[data-value-id]")) {
    const group = valueGroups.get(part.dataset.valueId) || [];
    group.push(part); valueGroups.set(part.dataset.valueId, group);
  }
  const partsOf = part => part ? (valueGroups.get(part.dataset.valueId) || [part]) : [];
  function markValue(part, className, on) {
    for (const item of partsOf(part)) item.classList.toggle(className, on);
  }
  function valueRect(part) {
    const rects = partsOf(part).map(item => item.getBoundingClientRect());
    return {left: Math.min(...rects.map(rect => rect.left)), right: Math.max(...rects.map(rect => rect.right)),
            top: Math.min(...rects.map(rect => rect.top)), bottom: Math.max(...rects.map(rect => rect.bottom))};
  }
  document.addEventListener("pointerover", event => {
    const part = value(event.target), previous = value(event.relatedTarget);
    if (part && part.dataset.valueId !== previous?.dataset.valueId) markValue(part, "hovered", true);
  });
  document.addEventListener("pointerout", event => {
    const part = value(event.target), next = value(event.relatedTarget);
    if (part && part.dataset.valueId !== next?.dataset.valueId) markValue(part, "hovered", false);
  });
  function focusTable(button, focused) {
    if (!button) return;
    const sheet = button.closest(".sheet");
    for (const box of sheet.querySelectorAll('.tbox[data-visibility="' + button.dataset.visibility + '"]')) {
      box.classList.toggle("focus", focused);
    }
  }
  document.addEventListener("pointerover", event => {
    const button = icon(event.target);
    if (button && !(event.relatedTarget instanceof Node && button.contains(event.relatedTarget))) focusTable(button, true);
  });
  document.addEventListener("pointerout", event => {
    const button = icon(event.target);
    if (button && !(event.relatedTarget instanceof Node && button.contains(event.relatedTarget))) focusTable(button, false);
  });
  document.addEventListener("focusin", event => focusTable(icon(event.target), true));
  document.addEventListener("focusout", event => focusTable(icon(event.target), false));
  document.addEventListener("click", async event => {
    const button = icon(event.target);
    if (!button) return;
    const id = Number(button.dataset.visibility);
    if (activeVisibility.has(id)) activeVisibility.delete(id); else activeVisibility.add(id);
    const next = [...activeVisibility].sort((a, b) => a - b);
    if (window.parent !== window) {
      window.parent.postMessage({ type: "preview-visibility", mode: previewMode, visibility: next,
                                  scroll: window.scrollY }, "*");
    } else if (window.pywebview && window.pywebview.api) {
      const result = await window.pywebview.api.preview(previewMode, next);
      if (result.error) { window.alert(result.error); return; }
      const scroll = window.scrollY;
      document.open(); document.write(result.html); document.close();
      window.requestAnimationFrame(() => window.scrollTo(0, scroll));
    }
  });
  const editor = document.getElementById("field-editor");
  const link = document.querySelector("#field-link line");
  const choice = document.getElementById("field-choice");
  const fieldType = document.getElementById("field-type");
  const fieldText = document.getElementById("field-text");
  const fieldNumber = document.getElementById("field-number");
  const fieldDate = document.getElementById("field-date");
  let anchor = null;
  let selectedField = null;
  let dragging = null;
  let moved = false;
  const savedEditor = (() => { try { return JSON.parse(sessionStorage.getItem(editorKey)); } catch (_) { return null; } })();
  const clamp = (value, low, high) => Math.min(Math.max(value, low), Math.max(low, high));
  function saveEditor() {
    if (!selectedField || !anchor) return;
    try { sessionStorage.setItem(editorKey, JSON.stringify({field: selectedField,
      row: anchor.closest(".t").dataset.row})); }
    catch (_) { /* almacenamiento no disponible */ }
  }
  function updateLink() {
    if (!anchor || editor.hidden) return;
    const word = valueRect(anchor);
    const box = editor.getBoundingClientRect();
    const wx = (word.left + word.right) / 2, wy = (word.top + word.bottom) / 2;
    const px = clamp(wx, box.left, box.right), py = clamp(wy, box.top, box.bottom);
    link.setAttribute("x1", wx); link.setAttribute("y1", wy);
    link.setAttribute("x2", px); link.setAttribute("y2", py);
  }
  function placeEditor(wantedX, wantedY, avoidWord = false) {
    if (!anchor) return;
    const word = valueRect(anchor);
    if (avoidWord) editor.style.maxHeight = "";
    const w = editor.offsetWidth, h = editor.offsetHeight, gap = 12;
    let x = clamp(wantedX, 8, innerWidth - w - 8);
    let y = clamp(wantedY, 8, innerHeight - h - 8);
    const overlaps = (left, top) => left < word.right + gap && left + w > word.left - gap &&
                                    top < word.bottom + gap && top + h > word.top - gap;
    if (avoidWord && overlaps(x, y)) {
      const candidates = [[word.right + gap, y], [word.left - w - gap, y],
                          [x, word.bottom + gap], [x, word.top - h - gap]]
        .filter(([left, top]) => left >= 8 && top >= 8 && left + w <= innerWidth - 8 && top + h <= innerHeight - 8);
      candidates.sort((a, b) => Math.hypot(a[0] - x, a[1] - y) - Math.hypot(b[0] - x, b[1] - y));
      if (candidates.length) [x, y] = candidates[0];
      else {
        const above = word.top - gap - 8, below = innerHeight - word.bottom - gap - 8;
        if (above >= below) { editor.style.maxHeight = Math.max(above, 70) + "px"; y = 8; }
        else { editor.style.maxHeight = Math.max(below, 70) + "px"; y = word.bottom + gap; }
      }
    }
    editor.style.left = x + "px"; editor.style.top = y + "px";
    updateLink();
  }
  function updateTypeOptions() {
    const inferred = inferredTypes[selectedField] || "text";
    const effective = fieldType.value === "auto" ? inferred : fieldType.value;
    fieldType.options[0].textContent = "Automático (" + ({text: "texto", number: "número", date: "fecha"}[inferred]) + ")";
    document.getElementById("field-text-wrap").hidden = effective !== "text";
    document.getElementById("field-number-wrap").hidden = effective !== "number";
    document.getElementById("field-date-wrap").hidden = effective !== "date";
  }
  function showEditor(word, field) {
    closeLayoutEditor();
    if (anchor) markValue(anchor, "selected", false);
    anchor = word; selectedField = field;
    markValue(anchor, "selected", true);
    const host = word.closest(".t");
    const fields = host.dataset.field ? [host.dataset.field] : (host.dataset.fields || "").split(",");
    choice.replaceChildren(...fields.map(name => new Option(name, name)));
    choice.value = field;
    document.getElementById("field-choice-wrap").hidden = fields.length <= 1;
    document.getElementById("field-name").textContent = field;
    fieldType.value = fieldOptions[field]?.type || "auto";
    fieldText.value = fieldOptions[field]?.text || "lorem";
    fieldNumber.value = fieldOptions[field]?.number || "original";
    fieldDate.value = fieldOptions[field]?.date || "original";
    updateTypeOptions();
    editor.hidden = false;
    document.getElementById("field-link").hidden = false;
    const rect = valueRect(word);
    moved = false;
    placeEditor(rect.right + 16, rect.top, true);
    saveEditor();
  }
  function closeEditor() {
    if (anchor) markValue(anchor, "selected", false);
    anchor = null; selectedField = null; editor.hidden = true;
    document.getElementById("field-link").hidden = true;
    try { sessionStorage.removeItem(editorKey); } catch (_) { /* sin almacenamiento */ }
  }
  document.addEventListener("click", event => {
    const word = value(event.target);
    const host = word?.closest(".t");
    const fields = host?.dataset.field ? [host.dataset.field] : (host?.dataset.fields || "").split(",").filter(Boolean);
    if (fields.length) showEditor(word, fields[0]);
  });
  choice.addEventListener("change", () => showEditor(anchor, choice.value));
  document.getElementById("field-close").addEventListener("click", closeEditor);
  async function changeField() {
    if (!selectedField) return;
    const kind = fieldType.value, textStyle = fieldText.value;
    const numberStyle = fieldNumber.value, dateStyle = fieldDate.value;
    fieldOptions[selectedField] = {type: kind, text: textStyle, number: numberStyle, date: dateStyle};
    saveEditor();
    const position = capturePreviewPosition();
    pages.style.opacity = ".62";
    if (window.parent !== window) {
      window.parent.postMessage({type: "preview-field", field: selectedField, kind, textStyle,
                                  numberStyle, dateStyle,
                                  position}, "*");
    } else if (window.pywebview && window.pywebview.api) {
      const saved = await window.pywebview.api.set_preview_field(selectedField, kind, textStyle,
                                                                  numberStyle, dateStyle);
      if (saved.error) { window.alert(saved.error); pages.style.opacity = "1"; return; }
      const next = await window.pywebview.api.preview(previewMode, [...activeVisibility]);
      if (next.error) { window.alert(next.error); pages.style.opacity = "1"; return; }
      document.open(); document.write(next.html); document.close();
      window.requestAnimationFrame(() => window.restorePreviewPosition?.(position));
    }
  }
  fieldType.addEventListener("change", () => { updateTypeOptions(); changeField(); });
  fieldText.addEventListener("change", changeField);
  fieldNumber.addEventListener("change", changeField);
  fieldDate.addEventListener("change", changeField);
  document.getElementById("field-reset").addEventListener("click", () => {
    fieldType.value = "auto"; fieldText.value = "lorem";
    fieldNumber.value = "original"; fieldDate.value = "original";
    updateTypeOptions(); changeField();
  });
  const handle = document.getElementById("field-drag");
  handle.addEventListener("pointerdown", event => {
    if (event.target.closest("button")) return;
    dragging = {id: event.pointerId, x: event.clientX - editor.offsetLeft, y: event.clientY - editor.offsetTop};
    handle.setPointerCapture(event.pointerId);
  });
  handle.addEventListener("pointermove", event => {
    if (dragging?.id === event.pointerId) placeEditor(event.clientX - dragging.x, event.clientY - dragging.y);
  });
  handle.addEventListener("pointerup", event => {
    if (dragging?.id === event.pointerId) { dragging = null; moved = true; }
  });
  handle.addEventListener("pointercancel", () => { dragging = null; });
  window.addEventListener("scroll", () => {
    if (!anchor) return;
    if (moved) updateLink();
    else { const rect = valueRect(anchor); placeEditor(rect.right + 16, rect.top, true); }
  }, {passive: true});
  window.addEventListener("resize", () => {
    if (!anchor) return;
    const rect = valueRect(anchor);
    placeEditor(moved ? parseFloat(editor.style.left) : rect.right + 16,
                moved ? parseFloat(editor.style.top) : rect.top, !moved);
  });
  const layoutEditor = document.getElementById("layout-editor");
  const layoutLine = document.querySelector("#layout-link line");
  let layoutAnchor = null, layoutMoved = false, layoutDrag = null;
  const layoutLabelTargets = new Map();
  function capturePreviewPosition() {
    const node = layoutAnchor || anchor;
    if (!node) return {scroll: window.scrollY};
    const rect = layoutAnchor ? layoutRect() : valueRect(anchor);
    return {scroll: window.scrollY, top: rect.top,
      valueId: node.dataset.valueId || "",
      field: selectedField || "", row: node.closest(".t")?.dataset.row || "",
      label: node.dataset.layoutLabel || "", layoutRow: node.dataset.layoutRow || "",
      table: node.dataset.layoutTable || "", query: node.dataset.query || ""};
  }
  window.capturePreviewPosition = capturePreviewPosition;
  window.restorePreviewPosition = saved => {
    if (!saved || !Number.isFinite(saved.scroll)) return;
    const find = (selector, key, value) => value ? [...document.querySelectorAll(selector)]
      .find(node => node.dataset[key] === value) : null;
    const valueNode = find(".v[data-value-id]", "valueId", saved.valueId);
    const sameField = item => item && item.closest(".t")?.dataset.row === saved.row &&
      (item.closest(".t")?.dataset.field === saved.field ||
       (item.closest(".t")?.dataset.fields || "").split(",").includes(saved.field));
    const node = (sameField(valueNode) ? valueNode : null) ||
      find(".t[data-layout-label]", "layoutLabel", saved.label) ||
      find("[data-layout-row]", "layoutRow", saved.layoutRow) ||
      find("[data-layout-table]", "layoutTable", saved.table) ||
      find("[data-query]", "query", saved.query) ||
      [...document.querySelectorAll(".t")].find(item =>
        item.dataset.row === saved.row &&
        (item.dataset.field === saved.field || (item.dataset.fields || "").split(",").includes(saved.field)));
    const adjust = () => {
      if (node && Number.isFinite(saved.top)) {
        window.scrollTo(0, window.scrollY + node.getBoundingClientRect().top - saved.top);
      } else window.scrollTo(0, saved.scroll);
    };
    window.scrollTo(0, saved.scroll);
    requestAnimationFrame(() => { adjust(); requestAnimationFrame(adjust); });
  };
  function layoutRect() {
    if (!layoutAnchor) return null;
    const path = layoutAnchor.dataset.layoutLabel;
    const nodes = path ? [...layoutAnchor.closest(".sheet").querySelectorAll(".t[data-layout-label]")]
                         .filter(node => node.dataset.layoutLabel === path) : [layoutAnchor];
    const rects = nodes.map(node => node.getBoundingClientRect());
    return {left: Math.min(...rects.map(rect => rect.left)), right: Math.max(...rects.map(rect => rect.right)),
            top: Math.min(...rects.map(rect => rect.top)), bottom: Math.max(...rects.map(rect => rect.bottom))};
  }
  function updateLayoutLine() {
    if (!layoutAnchor || layoutEditor.hidden) return;
    const source = layoutRect(), box = layoutEditor.getBoundingClientRect();
    const x = (source.left + source.right) / 2, y = (source.top + source.bottom) / 2;
    layoutLine.setAttribute("x1", x); layoutLine.setAttribute("y1", y);
    layoutLine.setAttribute("x2", clamp(x, box.left, box.right));
    layoutLine.setAttribute("y2", clamp(y, box.top, box.bottom));
  }
  function placeLayout(x, y, avoid = false) {
    const source = layoutRect(), w = layoutEditor.offsetWidth, h = layoutEditor.offsetHeight, gap = 12;
    x = clamp(x, 8, innerWidth - w - 8); y = clamp(y, 8, innerHeight - h - 8);
    if (avoid && x < source.right + gap && x + w > source.left - gap &&
                 y < source.bottom + gap && y + h > source.top - gap) {
      const spots = [[source.right + gap, y], [source.left - w - gap, y],
                     [x, source.bottom + gap], [x, source.top - h - gap]];
      const fits = spots.filter(([left, top]) => left >= 8 && top >= 8 &&
        left + w <= innerWidth - 8 && top + h <= innerHeight - 8);
      if (fits.length) [x, y] = fits[0];
      else {
        const candidates = spots.map(([left, top]) =>
          [clamp(left, 8, innerWidth - w - 8), clamp(top, 8, innerHeight - h - 8)]);
        const overlap = ([left, top]) => Math.max(0, Math.min(left + w, source.right) -
          Math.max(left, source.left)) * Math.max(0, Math.min(top + h, source.bottom) -
          Math.max(top, source.top));
        candidates.sort((a, b) => overlap(a) - overlap(b));
        [x, y] = candidates[0];
      }
    }
    layoutEditor.style.left = x + "px"; layoutEditor.style.top = y + "px";
    updateLayoutLine();
  }
  function closeLayoutEditor() {
    if (layoutAnchor) layoutAnchor.classList.remove("layout-selected");
    layoutAnchor = null; layoutEditor.hidden = true;
    document.getElementById("layout-link").hidden = true;
  }
  function openLayoutEditor(node) {
    closeEditor(); closeLayoutEditor();
    layoutAnchor = node; node.classList.add("layout-selected");
    const row = node.dataset.layoutRow, table = node.dataset.layoutTable, label = node.dataset.layoutLabel;
    document.getElementById("layout-row-pane").hidden = !row;
    document.getElementById("layout-table-pane").hidden = !table;
    document.getElementById("layout-label-pane").hidden = !label;
    document.getElementById("layout-add-label-pane").hidden = !row;
    document.getElementById("layout-title").textContent = label ? "Rótulo del Word" :
      row ? "Fila del Word · " + node.dataset.role : "Tabla " + node.dataset.query;
    if (row) {
      document.getElementById("layout-add-label-pane").open = false;
      const repeat = document.getElementById("layout-repeat");
      repeat.value = node.dataset.repeat === "true" ? "repeat" : "once";
      document.getElementById("layout-inferred").hidden = node.dataset.inferred !== "true";
      const staticRow = node.dataset.role === "fila fija";
      document.getElementById("layout-repeat-label").hidden = staticRow;
      document.getElementById("layout-apply-row").hidden = staticRow;
      const cells = JSON.parse(node.dataset.cells || "[]");
      document.getElementById("layout-cell").replaceChildren(...cells.map(index =>
        new Option("Celda " + (index + 1), String(index))));
      document.getElementById("layout-label-new").value = "";
      document.getElementById("layout-condition").value = "";
    }
    if (table) {
      document.getElementById("layout-new-header-pane").open = false;
      layoutLabelTargets.clear();
      for (const text of document.querySelectorAll(".t[data-layout-label]")) {
        const path = text.dataset.layoutLabel || "";
        if (path.startsWith(table + "/") && text.dataset.labelOriginal?.trim() && !layoutLabelTargets.has(path)) {
          layoutLabelTargets.set(path, text);
        }
      }
      const labels = document.getElementById("layout-existing-label");
      labels.replaceChildren(...[...layoutLabelTargets].map(([path, text]) => {
        const rowIndex = path.match(/\\/(?:hd|gt|ft)\\/(\\d+)/);
        const suffix = rowIndex ? " · fila " + (Number(rowIndex[1]) + 1) : "";
        return new Option(text.dataset.labelOriginal.trim().slice(0, 80) + suffix, path);
      }));
      labels.disabled = !layoutLabelTargets.size;
      document.getElementById("layout-edit-selected-label").disabled = !layoutLabelTargets.size;
      document.getElementById("layout-no-labels").hidden = Boolean(layoutLabelTargets.size);
      const headings = document.getElementById("layout-headings"); headings.replaceChildren();
      const cells = JSON.parse(node.dataset.headings || "[]");
      document.getElementById("layout-heading-note").textContent =
        "Se usa la fila con más títulos de columna (" + cells.length + " celdas visibles, " +
        node.dataset.grid + " divisiones de Word). Los rótulos de sección existentes se editan arriba. " +
        "La fila original permanece.";
      for (let index = 0; index < cells.length; index++) {
        const cell = cells[index];
        const wrapper = document.createElement("label");
        wrapper.textContent = "Celda " + (index + 1) +
          (cell.sp > 1 ? " · divisiones " + (cell.c + 1) + "–" + (cell.c + cell.sp) : "");
        const input = document.createElement("input"); input.maxLength = 80;
        input.value = cell.text || "";
        wrapper.append(input); headings.append(wrapper);
      }
    }
    if (label) document.getElementById("layout-label-edit").value = node.dataset.labelOriginal || "";
    layoutEditor.hidden = false;
    document.getElementById("layout-link").hidden = false;
    layoutMoved = false;
    const rect = layoutRect(); placeLayout(rect.right + 16, rect.top, true);
  }
  document.addEventListener("click", event => {
    const node = event.target instanceof Element ? event.target.closest(
      ".layout-row-control, .layout-table-control, .t[data-layout-label]") : null;
    if (node) openLayoutEditor(node);
  });
  document.getElementById("layout-close").addEventListener("click", closeLayoutEditor);
  async function submitLayout(action, path, payload) {
    if (!path) return;
    const position = capturePreviewPosition();
    pages.style.opacity = ".6";
    if (window.parent !== window) {
      window.parent.postMessage({type: "preview-layout-edit", path, action, payload,
                                 revision: layoutRevision, position}, "*");
    } else if (window.pywebview?.api) {
      const changed = await window.pywebview.api.edit_preview_layout(path, action, payload, layoutRevision);
      if (changed.error) { alert(changed.error); pages.style.opacity = "1"; return; }
      const next = await window.pywebview.api.preview(previewMode, [...activeVisibility]);
      if (next.error) { alert(next.error); pages.style.opacity = "1"; return; }
      document.open(); document.write(next.html); document.close();
      requestAnimationFrame(() => window.restorePreviewPosition?.(position));
    }
  }
  document.getElementById("layout-apply-row").addEventListener("click", () => submitLayout(
    "row_mode", layoutAnchor?.dataset.layoutRow,
    {repeat: document.getElementById("layout-repeat").value === "repeat"}));
  document.getElementById("layout-add-label").addEventListener("click", () => submitLayout(
    "add_label", layoutAnchor?.dataset.layoutRow + "/cs/" + document.getElementById("layout-cell").value,
    {text: document.getElementById("layout-label-new").value,
     condition: document.getElementById("layout-condition").value}));
  document.getElementById("layout-edit-selected-label").addEventListener("click", () => {
    const selected = layoutLabelTargets.get(document.getElementById("layout-existing-label").value);
    if (selected) openLayoutEditor(selected);
  });
  document.getElementById("layout-save-label").addEventListener("click", () => submitLayout(
    "edit_label", layoutAnchor?.dataset.layoutLabel,
    {text: document.getElementById("layout-label-edit").value}));
  document.getElementById("layout-create-header").addEventListener("click", () => submitLayout(
    "add_header", layoutAnchor?.dataset.layoutTable,
    {labels: [...document.querySelectorAll("#layout-headings input")].map(input => input.value),
     repeat: document.getElementById("layout-new-repeat").value === "repeat"}));
  const layoutHandle = document.getElementById("layout-drag");
  layoutHandle.addEventListener("pointerdown", event => {
    if (event.target.closest("button")) return;
    layoutDrag = {id: event.pointerId, x: event.clientX - layoutEditor.offsetLeft,
                  y: event.clientY - layoutEditor.offsetTop};
    layoutHandle.setPointerCapture(event.pointerId);
  });
  layoutHandle.addEventListener("pointermove", event => {
    if (layoutDrag?.id === event.pointerId) placeLayout(event.clientX - layoutDrag.x, event.clientY - layoutDrag.y);
  });
  layoutHandle.addEventListener("pointerup", event => {
    if (layoutDrag?.id === event.pointerId) { layoutDrag = null; layoutMoved = true; }
  });
  layoutHandle.addEventListener("pointercancel", () => { layoutDrag = null; });
  window.addEventListener("scroll", () => {
    if (!layoutAnchor) return;
    if (layoutMoved) updateLayoutLine();
    else { const rect = layoutRect(); placeLayout(rect.right + 16, rect.top, true); }
  }, {passive: true});
  window.addEventListener("resize", () => {
    if (!layoutAnchor) return;
    const rect = layoutRect();
    placeLayout(layoutMoved ? parseFloat(layoutEditor.style.left) : rect.right + 16,
                layoutMoved ? parseFloat(layoutEditor.style.top) : rect.top, !layoutMoved);
  });
  if (savedEditor?.field) {
    const word = [...document.querySelectorAll(".t .v")].find(node => {
      const host = node.closest(".t");
      return host.dataset.row === String(savedEditor.row) &&
        (host.dataset.field === savedEditor.field || (host.dataset.fields || "").split(",").includes(savedEditor.field));
    });
    if (word) showEditor(word, savedEditor.field);
  }
  // ------------------------ MODO «BORDES» ------------------------
  const borderData = JSON.parse(document.getElementById("border-cells").textContent || "{}");
  const bPaths = borderData.paths || [], bCells = borderData.cells || [], bSet = borderData.set || {};
  const sheets = [...document.querySelectorAll(".sheet")];
  const borderEditor = document.getElementById("border-editor");
  const bModeBox = document.getElementById("borders-mode");
  const OPPOSITE = {t: "b", b: "t", l: "r", r: "l"};
  const SIDE_NAMES = {t: "Arriba", b: "Abajo", l: "Izquierda", r: "Derecha"};
  const STYLE_NAMES = {single: "continuo", dotted: "punteado", dashSmallGap: "guiones cortos", dashed: "guiones",
                       dotDash: "raya y punto", dotDotDash: "raya y dos puntos", double: "doble", triple: "triple"};
  const bStore = (() => { try { return window.localStorage; } catch (error) { return null; } })();
  const bKey = editorKey + ".borders";
  let bSelected = [], bHover = null;
  const setCount = Object.keys(bSet).length;
  if (setCount) document.getElementById("borders-count").textContent = "(" + setCount + ")";
  function bRead(key) { try { return JSON.parse(bStore?.getItem(key) || "null"); } catch (error) { return null; } }
  function bWrite(key, value) { try { bStore?.setItem(key, JSON.stringify(value)); } catch (error) { /* sin almacenamiento */ } }
  function bPoint(event) {
    const sheet = event.target instanceof Element ? event.target.closest(".sheet") : null;
    if (!sheet) return null;
    const rect = sheet.getBoundingClientRect(), mm = rect.width / parseFloat(sheet.style.width);   // px por mm, con zoom
    return {p: sheets.indexOf(sheet), x: (event.clientX - rect.left) / mm, y: (event.clientY - rect.top) / mm, mm};
  }
  function bAt(point) {
    let best = null;
    bCells.forEach((cell, index) => {
      if (cell.p !== point.p || point.x < cell.x || point.x > cell.x + cell.w || point.y < cell.y || point.y > cell.y + cell.h) return;
      if (best === null || cell.w * cell.h < bCells[best].w * bCells[best].h) best = index;
    });
    return best;
  }
  function bBox(index, cls) {
    const cell = bCells[index], node = document.createElement("div");
    node.className = "bhit " + cls;
    Object.assign(node.style, {left: cell.x + "mm", top: cell.y + "mm", width: cell.w + "mm", height: cell.h + "mm"});
    sheets[cell.p]?.append(node);
  }
  function bSideBar(index, side) {
    const cell = bCells[index], node = document.createElement("div"), t = .7;
    node.className = "bside";
    const box = {t: [cell.x, cell.y - t / 2, cell.w, t], b: [cell.x, cell.y + cell.h - t / 2, cell.w, t],
                 l: [cell.x - t / 2, cell.y, t, cell.h], r: [cell.x + cell.w - t / 2, cell.y, t, cell.h]}[side];
    Object.assign(node.style, {left: box[0] + "mm", top: box[1] + "mm", width: box[2] + "mm", height: box[3] + "mm"});
    sheets[cell.p]?.append(node);
  }
  const bSides = () => [...borderEditor.querySelectorAll("[data-side]")].filter(box => box.checked).map(box => box.dataset.side);
  function bDraw() {
    for (const node of document.querySelectorAll(".bhit, .bside")) node.remove();
    if (!document.body.classList.contains("borders")) return;
    bCells.forEach((cell, index) => { if (bSet[bPaths[cell.i]]) bBox(index, "set"); });
    if (bHover !== null && !bSelected.includes(bHover)) bBox(bHover, "hover");
    const sides = bSides();
    for (const index of bSelected) { bBox(index, "sel"); for (const side of sides) bSideBar(index, side); }
  }
  const bDescribe = spec => !spec ? "sin línea" : `${String(spec[0]).replace(".", ",")} pt ${STYLE_NAMES[spec[2] || "single"] || spec[2]} #${spec[1]}`;
  function bPanel() {
    const body = document.getElementById("border-body");
    body.hidden = bSelected.length === 0;
    document.getElementById("border-help").hidden = bSelected.length > 0;
    if (!bSelected.length) { bDraw(); return; }
    const data = bSelected.filter(index => bCells[index].d).length, fixed = bSelected.length - data;
    document.getElementById("border-where").textContent =
      (bSelected.length === 1 ? "1 celda" : bSelected.length + " celdas") + " · " +
      (fixed && data ? "tablas de datos (se guarda en el proyecto) y fijas (se escribe en el Word)"
       : fixed ? "tabla fija: el cambio se escribe en el Word" : "tabla de datos: el cambio se guarda en el proyecto, no en el Word");
    const first = bCells[bSelected[0]], adjusted = bSet[bPaths[first.i]] || [];
    document.getElementById("border-current").textContent = bSelected.length > 1 ? "" :
      ["t", "b", "l", "r"].map(side => `${SIDE_NAMES[side]}: ${bDescribe(first.b[side])}${adjusted.includes(side) ? " (ajustado)" : ""}`).join("\\n");
    // «Revertir cambio» quita los ajustes de las tablas de datos; en las fijas el cambio ya está en el Word.
    const revert = document.getElementById("border-word");
    revert.disabled = !bSelected.some(index => bCells[index].d && (bSet[bPaths[bCells[index].i]] || []).length);
    revert.title = data ? "Vuelve los lados marcados al borde que tienen en el Word"
                        : "En las tablas fijas el cambio ya está en el Word: deshágalo en Word o con Versiones";
    document.getElementById("border-paste").disabled = !bRead("preview.borderClipboard");
    document.getElementById("border-note").textContent = fixed
      ? "Se escribe en el Word."
      : "Se guarda en el proyecto.";
    const spec = first.b[bSides()[0] || "t"];
    document.getElementById("border-width").value = spec ? String(spec[0]) : "0";
    if (spec) {
      document.getElementById("border-style").value = spec[2] || "single";
      document.getElementById("border-color").value = "#" + spec[1].toLowerCase();
    }
    bDraw();
  }
  function bChooseSides(sides) {
    for (const box of borderEditor.querySelectorAll("[data-side]")) box.checked = sides.includes(box.dataset.side);
  }
  function bMode(on) {
    document.body.classList.toggle("borders", on);
    borderEditor.hidden = !on;
    bModeBox.checked = on;
    try { bStore?.setItem("preview.bordersMode", on ? "1" : "0"); } catch (error) { /* sin almacenamiento */ }
    if (on) { closeLayoutEditor(); closeEditor(); }
    bPanel();
  }
  bModeBox.addEventListener("change", () => bMode(bModeBox.checked));
  document.getElementById("border-close").addEventListener("click", () => bMode(false));
  pages.addEventListener("mousemove", event => {
    if (!document.body.classList.contains("borders")) return;
    const point = bPoint(event), index = point ? bAt(point) : null;
    if (index !== bHover) { bHover = index; bDraw(); }
  });
  pages.addEventListener("click", event => {
    if (!document.body.classList.contains("borders")) return;
    event.preventDefault(); event.stopPropagation();
    const point = bPoint(event), index = point ? bAt(point) : null;
    if (index === null) return;
    if (event.ctrlKey || event.shiftKey || event.metaKey) {
      bSelected = bSelected.includes(index) ? bSelected.filter(item => item !== index) : [...bSelected, index];
    } else {
      bSelected = [index];
      const cell = bCells[index], near = 1.3;
      const gaps = {t: point.y - cell.y, b: cell.y + cell.h - point.y, l: point.x - cell.x, r: cell.x + cell.w - point.x};
      const side = Object.keys(gaps).sort((a, b) => gaps[a] - gaps[b])[0];
      bChooseSides(gaps[side] <= near ? [side] : ["t", "b", "l", "r"]);
    }
    bPanel();
  }, true);
  for (const box of borderEditor.querySelectorAll("[data-side]")) box.addEventListener("change", bPanel);
  document.getElementById("border-box").addEventListener("click", () => { bChooseSides(["t", "b", "l", "r"]); bPanel(); });
  function bExtend(same) {
    if (!bSelected.length) return;
    const pick = bCells[bSelected[0]];
    bSelected = bCells.map((cell, index) => [cell, index]).filter(([cell]) => same(pick, cell)).map(([, index]) => index);
    bPanel();
  }
  document.getElementById("border-row").addEventListener("click", () => bExtend(
    (a, b) => a.p === b.p && a.tb === b.tb && Math.abs(a.y - b.y) < .05));
  document.getElementById("border-col").addEventListener("click", () => bExtend(
    (a, b) => a.p === b.p && a.tb === b.tb && a.c === b.c && Math.abs(a.w - b.w) < .05));
  for (const swatch of borderEditor.querySelectorAll("[data-color]")) swatch.addEventListener("click", () => {
    document.getElementById("border-color").value = "#" + swatch.dataset.color.toLowerCase();
    bAuto(true);
  });
  function bEdits(values) {
    // Primero las vecinas y después las celdas elegidas: si chocan, manda la celda elegida.
    const edits = new Map(), shared = document.getElementById("border-shared").checked;
    const put = (index, side, border) => {
      const path = bPaths[bCells[index].i];
      edits.set(path + "|" + side, {path, side, border});
    };
    if (shared) for (const index of bSelected) for (const [side, border] of Object.entries(values))
      for (const other of bCells[index].n[side]) put(other, OPPOSITE[side], border);
    for (const index of bSelected) for (const [side, border] of Object.entries(values)) put(index, side, border);
    return [...edits.values()];
  }
  let bBusy = false, bTimer = null;
  async function bSubmit(edits) {
    if (!edits.length || bBusy) return;
    bBusy = true;
    bWrite(bKey, {cells: bSelected.map(index => ({path: bPaths[bCells[index].i], p: bCells[index].p, y: bCells[index].y})),
                  sides: bSides()});
    const position = capturePreviewPosition();
    pages.style.opacity = ".6";
    if (window.parent !== window) {
      window.parent.postMessage({type: "preview-borders", edits, revision: layoutRevision, position}, "*");
    } else if (window.pywebview?.api) {
      const changed = await window.pywebview.api.set_borders(edits, layoutRevision);
      if (changed.error) { alert(changed.error); pages.style.opacity = "1"; bBusy = false; return; }
      const next = await window.pywebview.api.preview(previewMode, [...activeVisibility]);
      if (next.error) { alert(next.error); pages.style.opacity = "1"; bBusy = false; return; }
      document.open(); document.write(next.html); document.close();
      requestAnimationFrame(() => window.restorePreviewPosition?.(position));
    }
  }
  function bChosen() {
    const width = parseFloat(document.getElementById("border-width").value);
    if (!width) return null;                                   // 0 pt: sin línea
    return [width, document.getElementById("border-color").value.slice(1).toUpperCase(),
            document.getElementById("border-style").value];
  }
  function bAuto(wantsLine = false) {
    // Elegir un tipo o un color con 0 pt quiere decir «quiero una línea»: se usa 0,5 pt.
    const width = document.getElementById("border-width");
    if (wantsLine && width.value === "0") width.value = "0.5";
    const sides = bSides();
    if (!bSelected.length) return;
    if (!sides.length) { document.getElementById("border-note").textContent = "Marque al menos un lado."; return; }
    clearTimeout(bTimer);
    bTimer = setTimeout(() => bSubmit(bEdits(Object.fromEntries(sides.map(side => [side, bChosen()])))), 250);
  }
  document.getElementById("border-width").addEventListener("change", () => bAuto(false));
  document.getElementById("border-style").addEventListener("change", () => bAuto(true));
  document.getElementById("border-color").addEventListener("change", () => bAuto(true));

  document.getElementById("border-word").addEventListener("click", () => {
    const sides = bSides().length ? bSides() : ["t", "b", "l", "r"];
    bSubmit(bEdits(Object.fromEntries(sides.map(side => [side, "word"]))).filter(edit =>
      bCells.some(cell => cell.d && bPaths[cell.i] === edit.path)));
  });
  document.getElementById("border-copy").addEventListener("click", () => {
    if (!bSelected.length) return;
    const cell = bCells[bSelected[0]];
    bWrite("preview.borderClipboard", Object.fromEntries(["t", "b", "l", "r"].map(side => [side, cell.b[side] || null])));
    document.getElementById("border-paste").disabled = false;
    document.getElementById("border-note").textContent = "Bordes copiados: elija otras celdas y pulse «Pegar bordes».";
  });
  document.getElementById("border-paste").addEventListener("click", () => {
    const copied = bRead("preview.borderClipboard");
    if (!copied || !bSelected.length) return;
    const sides = bSides().length ? bSides() : ["t", "b", "l", "r"];
    bSubmit(bEdits(Object.fromEntries(sides.map(side => [side, copied[side] ?? null]))));
  });
  const bSaved = bRead(bKey);
  if (bSaved?.cells?.length) {
    bSelected = bSaved.cells.map(saved => {
      const matches = bCells.map((cell, index) => [cell, index]).filter(([cell]) => bPaths[cell.i] === saved.path);
      const same = matches.find(([cell]) => cell.p === saved.p && Math.abs(cell.y - saved.y) < .05) || matches[0];
      return same ? same[1] : null;
    }).filter(index => index !== null);
    bChooseSides(bSaved.sides || []);
  }
  bMode((() => { try { return bStore?.getItem("preview.bordersMode") === "1"; } catch (error) { return false; } })());

  // Las casillas se recuerdan: la vista previa se rehace cada vez que se guarda el Word.
  const store = (() => { try { return window.localStorage; } catch (error) { return null; } })();
  for (const id of ["marks", "guides", "tables", "logical"]) {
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
