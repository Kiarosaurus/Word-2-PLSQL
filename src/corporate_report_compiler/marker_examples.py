"""Ejemplos de la paleta (?): cómo se escribe un marcador en el Word y cómo sale en el PDF.

Cada ejemplo es un documento de Word pequeño que se arma con python-docx, se lee con el lector real
(``layout_reader``) y se dibuja con el motor de la vista previa (``preview``): el PDF del ejemplo es
lo que imprime el reporte. Los datos son propios de estos ejemplos y realistas (una cuenta
académica: carreras, alumnos y cuotas); la vista previa del proyecto sigue con sus datos ficticios.

Se muestra un recorte de lo relevante, no la hoja entera: las filas o párrafos que importan llevan una
banda de color y una llamada numerada que se repite en el Word, en el PDF y en la leyenda. Según el
marcador, el recorte es el cuerpo, el encabezado, el pie de cada hoja, los dos lados de un salto de
hoja o el pie de la hoja; los que dependen de un dato o parámetro se muestran en dos variantes.

La vista previa no evalúa SHOW_IF_NONZERO en las filas de datos, SHOW_IF_PARAM ni HIDE_EMPTY (allí
no hay datos reales); el motor de los ejemplos sí, con la misma regla que RPT_LAYOUT.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import html
import re
import tempfile
from pathlib import Path
from typing import Any, Union

from .diagnostics import Diagnostics
from .preview import ALL, CELL, _Engine, _num


# ------------------------------------------------------------------ datos de la demo (cuenta_academica)
# Los mismos de demo/datos_prueba.sql: una alumna con 48 cuotas desde abril de
# 2024 (las 4 primeras pagadas en caja), una transferencia que regulariza los 6 meses atrasados más antiguos
# y 15 meses con pago atrasado. Así cada ejemplo es un recorte de la demo, con sus montos reales.
def _periodo(numero: int) -> tuple[int, int]:
    index = 3 + numero - 1                      # la cuota 1 es abril de 2024
    return 2024 + index // 12, index % 12 + 1


def _cuota(numero: int) -> dict[str, Any]:
    anio, mes = _periodo(numero)
    pension, servicios = (187.50, 37.50) if numero <= 40 else (175.00, 35.00)
    pagada = numero <= 4
    return {"ANIO": anio, "MES": f"{mes:02d}", "NRO_CUOTA": numero, "PENSION": pension, "SERVICIOS": servicios,
            "TOTAL": pension + servicios, "CAJA": "C01" if pagada else None,
            "BOLETA": f"B001-{1200 + numero:06d}" if pagada else None}


_CUOTAS = [_cuota(numero) for numero in range(1, 49)]
_CAJA = _CUOTAS[:4]
_POR_PAGAR = _CUOTAS[4:]


def _anio(*anios: int) -> list[dict[str, Any]]:
    return [row for row in _POR_PAGAR if row["ANIO"] in anios]


_ATRASOS = [{"ANIO": anio, "MES": f"{mes:02d}", "NRO": numero, "IMPORTE": 225.00,
             "PENDIENTE": 0.00 if numero <= 6 else 225.00, "CONCEPTO": "Pensión y servicios del mes"}
            for numero, (anio, mes) in enumerate([(2024, mes) for mes in range(8, 13)]
                                                 + [(2025, mes) for mes in range(6, 13)]
                                                 + [(2026, mes) for mes in range(1, 4)], 1)]
_ALUMNO = {"COD_ALUMNO": "A20240157", "NOMBRE": "CARLA ANDREA MARTINEZ ROJAS", "CARRERA": "ING-SIS",
           "MODALIDAD": "Presencial", "SEDE": "Campus Norte", "BECA": 450.00,
           "OBSERVACION": "Beca parcial por rendimiento académico, aplicada a la pensión."}
_OTRO_ALUMNO = dict(_ALUMNO, COD_ALUMNO="A20240212", NOMBRE="DIEGO ALONSO PAREDES QUISPE", BECA=None,
                    OBSERVACION=None)
_RESUMEN = {"COSTO_TOTAL": 10800.00, "PAGOS_CAJA": 900.00, "BECAS": 450.00, "PAGOS_TRANSFERENCIA": 1350.00,
            "SALDO": 8100.00, "MORA_PROYECTADA": 42.19}
_CONSTANTS = {"SISTEMA": "ACADEMIA DEMO", "MODULO": "Tesorería", "CODIGO": "EDU-CTA-01"}
_TITLE = "ESTADO DE CUENTA DEL ALUMNO"
_APP_USER = "MQUISPE"

# ------------------------------------------------------------------ colores
# Llamadas de grupo: el amarillo con que el compilador resalta GROUP y sus cierres en el Word (primer
# nivel). Las demás: azul. Los títulos de las tablas van en gris, para no competir con las llamadas.
_GROUP = "#f5c518"
_ACCENT = "#2f62b5"
_HEAD_FILL = "EDEDED"
_BORDER = "B9C0CA"


def _ink(color: str) -> str:
    """Color del número sobre la llamada: oscuro sobre el amarillo de los grupos."""

    return "#3d3100" if color == _GROUP else "#ffffff"


def _style(color: str) -> str:
    return f"--c:{color};--t:{_ink(color)}"


# ------------------------------------------------------------------ documento del ejemplo
@dataclass(frozen=True)
class Para:
    text: str
    bold: bool = False
    align: str = "L"            # L, C, R
    size: float = 8.0


@dataclass(frozen=True)
class Table:
    rows: list[list[str]]                       # texto de cada celda; "" en las celdas unidas a la anterior
    widths: list[float]
    spans: dict[int, list[int]] = field(default_factory=dict)
    heads: frozenset[int] = frozenset()         # filas de títulos (relleno gris, negrita)
    bold: frozenset[int] = frozenset()
    right: frozenset[int] = frozenset()         # columnas alineadas a la derecha
    borders: bool = True
    nowrap: frozenset[tuple[int, int]] = frozenset()   # celdas (fila, columna) que no ajustan el texto


Block = Union[Para, Table]


@dataclass(frozen=True)
class Doc:
    body: list[Block]
    header: list[Block] = field(default_factory=list)
    footer: list[Block] = field(default_factory=list)


@dataclass(frozen=True)
class Callout:
    needle: str                         # texto visible de la fila o párrafo (en el Word y en el PDF)
    text: str
    color: str = _ACCENT
    nth: tuple[int, ...] = ()           # solo estas apariciones en el PDF (1 = la primera); vacío: todas
    variants: tuple[int, ...] = ()      # solo en estas variantes (0, 1, ...); vacío: en todas
    word: bool = True                   # numerar la fila también en el Word
    page: int | None = None             # solo en esta hoja del PDF (0 = la primera)
    also: tuple[str, ...] = ()          # otras filas o párrafos de la misma llamada (un bloque)

    def matches(self, text: str) -> bool:
        return any(needle in text for needle in (self.needle, *self.also))


@dataclass(frozen=True)
class Variant:
    label: str
    doc: Doc | None = None              # None: el del ejemplo
    data: dict[str, list[dict[str, Any]]] | None = None
    params: dict[str, str] | None = None


@dataclass(frozen=True)
class Example:
    kind: str
    title: str
    description: str
    use: str
    mistake: str
    doc: Doc
    focus: frozenset[str]
    callouts: list[Callout]
    data: dict[str, list[dict[str, Any]]]
    view: str = "body"                  # body, split, split_limit, header, footers, bottom
    page: float = 400.0                 # alto de la hoja del ejemplo (mm)
    variants: list[Variant] = field(default_factory=lambda: [Variant("")])
    params: dict[str, str] = field(default_factory=dict)
    title_text: str = _TITLE
    constants: dict[str, str] = field(default_factory=lambda: dict(_CONSTANTS))


# ------------------------------------------------------------------ piezas comunes
# Recortes de las tablas de la demo: pocas columnas, las que explican el marcador, a todo el ancho (130 mm).
_MONEY = "999,990.00"
_W4 = [24.0, 30.0, 38.0, 38.0]


def _money(column: str, kind: str = "COLUMN") -> str:
    return f"{{{{{kind}:{column}|{_MONEY}}}}}"


def _table(rows: list[list[str]], widths: list[float] = _W4, *, heads: frozenset[int] = frozenset({0}),
           bold: frozenset[int] = frozenset(), right: frozenset[int] | None = None,
           nowrap: frozenset[tuple[int, int]] = frozenset(), borders: bool = True) -> Table:
    """Cada celda con texto ocupa también las vacías que la siguen (filas de grupo, de cierre y de totales)."""

    spans: dict[int, list[int]] = {}
    for index, row in enumerate(rows):
        widths_of: list[int] = []
        for text in row:
            if text or not widths_of:
                widths_of.append(1)
            else:
                widths_of[-1] += 1
        if len(widths_of) != len(row):
            spans[index] = widths_of
    right = frozenset({len(widths) - 2, len(widths) - 1}) if right is None else right
    return Table(rows, widths, spans, heads, bold, right, borders, nowrap)


_CAJA_HEAD = ["N° Cuota", "Mes", "Boleta", "Total S/"]
_CAJA_ROW = ["{{COLUMN:CAJA.NRO_CUOTA}}", "{{COLUMN:CAJA.MES}}", "{{COLUMN:CAJA.BOLETA}}", _money("CAJA.TOTAL")]


def _caja(*extra: list[str], head: str = "") -> Table:
    return _table([[head + _CAJA_HEAD[0], *_CAJA_HEAD[1:]], _CAJA_ROW, *extra],
                  bold=frozenset(range(2, 2 + len(extra))), right=frozenset({3}))


_CUOTA_HEAD = ["Mes", "N° Cuota", "Pensión", "Total S/"]
_CUOTA_ROW = ["{{COLUMN:CUOTAS.MES}}", "{{COLUMN:CUOTAS.NRO_CUOTA}}", _money("CUOTAS.PENSION"),
              _money("CUOTAS.TOTAL")]


def _cuotas(*, head: str = "", group: str = "", close: str = "", extra: list[list[str]] | None = None) -> Table:
    rows = [[head + _CUOTA_HEAD[0], *_CUOTA_HEAD[1:]]]
    bold = set()
    if group:
        rows.append([f"{group}Año {{{{FIELD:CUOTAS.ANIO}}}}", "", "", ""])
        bold.add(len(rows) - 1)
    rows.append(_CUOTA_ROW)
    if close:
        rows.append([f"{close}Subtotal {{{{FIELD:CUOTAS.ANIO}}}}: {{{{COUNT:CUOTAS.NRO_CUOTA}}}} cuotas", "", "",
                     _money("CUOTAS.TOTAL", "SUM")])
        bold.add(len(rows) - 1)
    for row in extra or []:
        rows.append(row)
        bold.add(len(rows) - 1)
    return _table(rows, bold=frozenset(bold))


_ATRASO_HEAD = ["Mes", "N° Atraso", "Importe", "Pendiente"]


def _atrasos(*, head: str = "", group: str = "", detail: str = "", close: str = "") -> Table:
    rows = [[head + _ATRASO_HEAD[0], *_ATRASO_HEAD[1:]]]
    bold = set()
    if group:
        rows.append([f"{group}Año {{{{FIELD:ATRASOS.ANIO}}}}", "", "", ""])
        bold.add(len(rows) - 1)
    rows.append([detail + "{{COLUMN:ATRASOS.MES}}", "{{COLUMN:ATRASOS.NRO}}", _money("ATRASOS.IMPORTE"),
                 _money("ATRASOS.PENDIENTE")])
    if close:
        rows.append([f"{close}Pendiente del año {{{{FIELD:ATRASOS.ANIO}}}}", "", _money("ATRASOS.IMPORTE", "SUM"),
                     _money("ATRASOS.PENDIENTE", "SUM")])
        bold.add(len(rows) - 1)
    return _table(rows, bold=frozenset(bold))


def _resumen(*extra: list[str], keep: bool = False) -> list[Block]:
    rows = [["RESUMEN DE LA CUENTA", ""],
            ["Costo total del programa", _money("RESUMEN.COSTO_TOTAL", "FIELD")],
            ["Pagos registrados en caja", _money("RESUMEN.PAGOS_CAJA", "FIELD")],
            ["Pagos por transferencia bancaria", _money("RESUMEN.PAGOS_TRANSFERENCIA", "FIELD")],
            ["Saldo pendiente", _money("RESUMEN.SALDO", "FIELD")], *extra]
    table = _table(rows, [86.0, 44.0], bold=frozenset({4}), right=frozenset({1}))
    if not keep:
        return [table]
    return [Para("{{KEEP}}"), table, Para("{{KEEP_END}}")]


def _signatures(left: str, right: str, marker: str = "") -> Table:
    return _table([[f"{marker}" + "_" * 26, " ", "_" * 26], [left, " ", right]], [57.0, 16.0, 57.0], heads=frozenset(),
                  right=frozenset(), borders=False)


# ------------------------------------------------------------------ catálogo de ejemplos
_EXAMPLES: dict[str, Example] = {}


def _add(example: Example) -> None:
    _EXAMPLES[example.kind] = example


_ALUMNO_BAND = _table([["Alumno: {{FIELD:ALUMNO.COD_ALUMNO}}  ·  {{FIELD:ALUMNO.NOMBRE}}", ""],
                       ["Sede:", "{{FIELD:ALUMNO.SEDE}}"], ["Modalidad:", "{{FIELD:ALUMNO.MODALIDAD}}"]],
                      [34.0, 96.0], right=frozenset())

# Valores ------------------------------------------------------------------
_add(Example(
    kind="FIELD", title="FIELD · un valor aislado",
    description="Imprime un solo valor: un parámetro, una constante o una columna de la primera fila de una "
                "consulta. No repite nada: el párrafo o la celda sale una vez.",
    use="En párrafos y celdas fijas: los datos del alumno, encima de las tablas de pagos.",
    mistake="Usarlo en la fila de detalle de una tabla de datos: ahí cada registro necesita COLUMN.",
    doc=Doc([_ALUMNO_BAND]),
    focus=frozenset({"FIELD"}),
    callouts=[Callout("Alumno:", "Varios FIELD en la misma celda, con texto fijo entre ellos."),
              Callout("Sede:", "Cada FIELD imprime una vez el valor de la consulta ALUMNO, que tiene una sola fila.",
                      also=("Modalidad:",))],
    data={"ALUMNO": [_ALUMNO]},
))

_add(Example(
    kind="COLUMN", title="COLUMN · valor de cada registro",
    description="Imprime el valor de una columna de la consulta. La fila de la tabla que lo contiene se repite "
                "una vez por cada registro.",
    use="En la fila de detalle de una tabla de datos: una celda por columna.",
    mistake="Usarlo en una fila de títulos o de totales: ahí va texto fijo, FIELD (un valor aislado) o SUM.",
    doc=Doc([_caja()]),
    focus=frozenset({"COLUMN"}),
    callouts=[Callout("{{COLUMN:CAJA.NRO_CUOTA", "La fila con COLUMN se imprime una vez por cada pago en caja: "
                                                 "4 cuotas.")],
    data={"CAJA": _CAJA},
))

# Totales ------------------------------------------------------------------
_add(Example(
    kind="SUM", title="SUM · total de una columna",
    description="Suma la columna en su ámbito: toda la tabla en la fila de totales, el grupo en la fila de "
                "cierre de un grupo.",
    use="En la fila de totales (debajo del detalle) o en la fila de cierre del grupo, con la máscara del monto.",
    mistake="Ponerlo en la fila de detalle: ahí suma una sola fila. Para el valor de cada registro use COLUMN.",
    doc=Doc([_caja(["Total pagado en caja", "", "", _money("CAJA.TOTAL", "SUM")])]),
    focus=frozenset({"SUM"}),
    callouts=[Callout("Total pagado", "SUM: 4 cuotas de 225.00 suman 900.00.")],
    data={"CAJA": _CAJA},
))

_add(Example(
    kind="COUNT", title="COUNT · cantidad de registros",
    description="Cuenta los valores no vacíos de la columna, en el mismo ámbito que SUM (tabla o grupo).",
    use="En la fila de totales o en el cierre de un grupo: «Cuotas pagadas: 4», «Subtotal 2025: 12 cuotas».",
    mistake="Contar una columna que puede venir vacía: no cuenta esos registros. Cuente una columna obligatoria, "
            "como el número de cuota.",
    doc=Doc([_caja(["Cuotas pagadas: {{COUNT:CAJA.NRO_CUOTA}}", "", "", _money("CAJA.TOTAL", "SUM")])]),
    focus=frozenset({"COUNT"}),
    callouts=[Callout("Cuotas pagadas", "COUNT cuenta las cuotas que tienen número: 4.")],
    data={"CAJA": _CAJA},
))

_add(Example(
    kind="AVG", title="AVG · promedio de una columna",
    description="Promedio de los valores no vacíos de la columna, en el mismo ámbito que SUM (tabla o grupo).",
    use="En la fila de totales o en el cierre de un grupo, junto a SUM: la cuota promedio del año.",
    mistake="Esperar que cuente los vacíos como cero: AVG los ignora, igual que Oracle.",
    doc=Doc([_cuotas(extra=[["Cuota promedio", "", "", _money("CUOTAS.TOTAL", "AVG")]])]),
    focus=frozenset({"AVG"}),
    callouts=[Callout("Cuota promedio", "AVG: (4 × 225.00 + 2 × 210.00) / 6 cuotas = 220.00.")],
    data={"CUOTAS": _CUOTAS[36:42]},
))

# Filas de títulos -----------------------------------------------------------
_add(Example(
    kind="TABLE_HEADER_REPEAT", title="TABLE_HEADER_REPEAT · títulos en cada hoja",
    description="Marca la fila de títulos de una tabla de datos. Se imprime al inicio de la tabla y otra vez "
                "arriba de cada hoja donde la tabla continúa.",
    use="En la primera celda de la fila de títulos, con el nombre de la consulta: {{TABLE_HEADER_REPEAT:CUOTAS}}.",
    mistake="Confundirla con el encabezado de página de Word: ese se imprime en todas las hojas, aunque la tabla "
            "ya haya terminado. Si los títulos deben salir una sola vez, use TABLE_HEADER.",
    doc=Doc([_cuotas(head="{{TABLE_HEADER_REPEAT:CUOTAS}}")]),
    focus=frozenset({"TABLE_HEADER_REPEAT"}),
    callouts=[Callout("N° Cuota", "Los títulos vuelven a salir arriba de la hoja 2, donde siguen las cuotas.")],
    data={"CUOTAS": _anio(2025)}, view="split", page=52.0,
))

_add(Example(
    kind="TABLE_HEADER", title="TABLE_HEADER · títulos una sola vez",
    description="Marca la fila de títulos que se imprime solo al inicio de la tabla. Si la tabla sigue en otra "
                "hoja, allí continúa directamente con los registros.",
    use="En tablas cortas, como los pagos en caja, o cuando el encabezado de página ya muestra los títulos.",
    mistake="Usarla en tablas de varias hojas que se leen sueltas: sin títulos, la hoja 2 no se entiende. Ahí va "
            "TABLE_HEADER_REPEAT.",
    doc=Doc([_caja(head="{{TABLE_HEADER:CAJA}}")]),
    focus=frozenset({"TABLE_HEADER"}),
    callouts=[Callout("N° Cuota", "Los títulos salen una sola vez, al inicio de la tabla."),
              Callout("{{COLUMN:CAJA.BOLETA", "La hoja 2 sigue directamente con los pagos, sin títulos.",
                      page=1, word=False)],
    data={"CAJA": _CAJA}, view="split", page=32.0,
))

# Grupos -------------------------------------------------------------------
_add(Example(
    kind="GROUP", title="GROUP · fila de grupo",
    description="Marca la fila que se imprime cada vez que cambia el valor de la columna indicada (una ruptura). "
                "Sale una sola vez por grupo; no se repite si el grupo continúa en otra hoja.",
    use="En una fila antes del detalle, con el título del grupo. Ciérrelo con GROUP_END_NO_BREAK o "
        "GROUP_END_BREAK para imprimir subtotales.",
    mistake="Ordenar la consulta por otra columna: si los registros de un grupo no vienen juntos, el grupo se abre "
            "varias veces. Ordene el SQL primero por la columna del grupo (ORDER BY anio, nro_cuota).",
    doc=Doc([_cuotas(group="{{GROUP:CUOTAS.ANIO}}", close="{{GROUP_END_NO_BREAK:CUOTAS.ANIO}}")]),
    focus=frozenset({"GROUP"}),
    callouts=[Callout("Año ", "GROUP: se imprime al empezar cada año, con el año.", _GROUP)],
    data={"CUOTAS": _POR_PAGAR[:8]},
))

_add(Example(
    kind="GROUP_REPEAT", title="GROUP_REPEAT · fila de grupo que se repite",
    description="Como GROUP, pero si el grupo continúa en otra hoja, la fila de grupo vuelve a salir arriba "
                "de esa hoja, debajo de los títulos de la tabla.",
    use="En grupos largos que ocupan varias hojas, para que cada hoja diga a qué grupo pertenece.",
    mistake="Usarlo en grupos cortos que nunca se parten: no cambia nada y la intención queda menos clara que GROUP.",
    doc=Doc([_cuotas(head="{{TABLE_HEADER_REPEAT:CUOTAS}}", group="{{GROUP_REPEAT:CUOTAS.ANIO}}")]),
    focus=frozenset({"GROUP_REPEAT"}),
    callouts=[Callout("Año ", "El año vuelve a salir arriba de la hoja 2, donde continúa.", _GROUP, page=1)],
    data={"CUOTAS": _anio(2025)}, view="split", page=58.0,
))

_add(Example(
    kind="GROUP_END_NO_BREAK", title="GROUP_END_NO_BREAK · cierre sin salto de hoja",
    description="Marca la fila de cierre del grupo: se imprime al terminar cada grupo, con sus subtotales, y el "
                "grupo siguiente continúa a continuación, en la misma hoja.",
    use="Para listados con subtotales por grupo que se leen de corrido, como las cuotas por año. El total "
        "general del listado va en una fila sin marca debajo del cierre: sale una vez, al final.",
    mistake="Esperar que cada grupo empiece en una hoja nueva: para eso es GROUP_END_BREAK.",
    doc=Doc([_cuotas(group="{{GROUP:CUOTAS.ANIO}}", close="{{GROUP_END_NO_BREAK:CUOTAS.ANIO}}")]),
    focus=frozenset({"GROUP_END_NO_BREAK"}),
    callouts=[Callout("Subtotal", "Cierre de 2024: sus 5 cuotas y el subtotal.", _GROUP, nth=(1,)),
              Callout("Año ", "Sin salto: 2025 empieza justo debajo, en la misma hoja.",
                      _GROUP, nth=(2,), word=False)],
    data={"CUOTAS": _POR_PAGAR[:8]},
))

_BREAK_TABLE = _atrasos(head="{{TABLE_HEADER_REPEAT:ATRASOS}}", group="{{GROUP:ATRASOS.ANIO}}",
                        close="{{GROUP_END_BREAK:ATRASOS.ANIO}}")
_add(Example(
    kind="GROUP_END_BREAK", title="GROUP_END_BREAK · cierre con salto de hoja",
    description="Marca la fila de cierre del grupo: se imprime al terminar cada grupo, con sus subtotales, y el "
                "grupo siguiente empieza en una hoja nueva.",
    use="Cuando cada grupo es un documento aparte: una notificación por año, una hoja por alumno.",
    mistake="Esperar que el grupo siguiente siga en la misma hoja: para eso es GROUP_END_NO_BREAK.",
    doc=Doc([_BREAK_TABLE]),
    focus=frozenset({"GROUP_END_BREAK"}),
    callouts=[Callout("Pendiente del año", "Cierre de 2025, con su total: la hoja termina ahí.", _GROUP, nth=(1,)),
              Callout("Año ", "2026 empieza en la hoja siguiente.", _GROUP, nth=(2,), word=False)],
    data={"ATRASOS": _ATRASOS[6:]}, view="split_limit", page=72.0,
))

_add(Example(
    kind="GROUP_BOTTOM", title="GROUP_BOTTOM · bloque al pie de la hoja del grupo",
    description="Marca una tabla que se imprime al pie de la hoja cada vez que se cierra un grupo: firmas, "
                "sellos o notas de cada documento.",
    use="En la primera celda de una tabla fija, después de la tabla de datos cuyo grupo se cierra con "
        "GROUP_END_BREAK (una hoja por grupo).",
    mistake="Poner contenido del grupo después de esa tabla: GROUP_BOTTOM cierra la hoja del grupo.",
    doc=Doc([_BREAK_TABLE, _signatures("Recibí la notificación", "Tesorería", "{{GROUP_BOTTOM:ATRASOS.ANIO}}")]),
    focus=frozenset({"GROUP_BOTTOM"}),
    callouts=[Callout("Recibí la notificación", "Las firmas salen al pie de la hoja de cada año, no debajo de la "
                                               "tabla.", _GROUP, also=("______",))],
    data={"ATRASOS": _ATRASOS[6:]}, view="bottom", page=78.0,
))

# Página y sistema -----------------------------------------------------------
_FOOTER = [_table([["Generado por {{APP_USER}}", "Página {{PAGE}} de {{PAGES}}"]], [80.0, 50.0], heads=frozenset(),
                  right=frozenset({1}), borders=False)]
_PAGE_DOC = Doc([_cuotas(head="{{TABLE_HEADER_REPEAT:CUOTAS}}")], footer=_FOOTER)

_add(Example(
    kind="PAGE", title="PAGE · número de página",
    description="Número de la hoja actual. Va en el encabezado o el pie de página de Word, que se imprime en "
                "cada hoja.",
    use="En el pie: «Página {{PAGE}} de {{PAGES}}».",
    mistake="Ponerlo en el cuerpo del documento: ahí no se repite en cada hoja.",
    doc=_PAGE_DOC, focus=frozenset({"PAGE"}),
    callouts=[Callout("Página", "Cada hoja imprime su propio número.")],
    data={"CUOTAS": _anio(2025)}, view="footers", page=66.0,
))

_add(Example(
    kind="PAGES", title="PAGES · total de páginas",
    description="Cantidad total de hojas del reporte. Junto con PAGE forma «Página 1 de 2».",
    use="En el encabezado o el pie de página de Word, después de PAGE.",
    mistake="Usarlo para numerar: PAGES es el mismo número en todas las hojas.",
    doc=_PAGE_DOC, focus=frozenset({"PAGES"}),
    callouts=[Callout("Página", "El total es el mismo en todas las hojas: 2.")],
    data={"CUOTAS": _anio(2025)}, view="footers", page=66.0,
))

_HEADER_DOC = Doc(
    [Para("Alumno: {{FIELD:ALUMNO.COD_ALUMNO}}  ·  {{FIELD:ALUMNO.NOMBRE}}", bold=True)],
    header=[_table([["{{FIELD:SISTEMA}}\n{{FIELD:MODULO}}", "{{GENERATED_AT|DD/MM/YYYY HH24:MI}}\n{{APP_USER}}"]],
                   [65.0, 65.0], heads=frozenset(), right=frozenset({1}), borders=False),
            Para("{{REPORT_TITLE}}", bold=True, align="C", size=10.0)])


def _header_example(kind: str, title: str, description: str, use: str, mistake: str, needle: str,
                    text: str) -> None:
    _add(Example(kind=kind, title=title, description=description, use=use, mistake=mistake, doc=_HEADER_DOC,
                 focus=frozenset({kind}), callouts=[Callout(needle, text)], data={"ALUMNO": [_ALUMNO]},
                 view="header", page=60.0))


_header_example("REPORT_TITLE", "REPORT_TITLE · título del reporte",
                "Imprime el título del reporte, el que se definió en el proyecto. Si cambia el título, no hay que "
                "tocar el Word.",
                "En el encabezado de página o en la primera línea del cuerpo.",
                "Escribir el título a mano en el Word: queda distinto del que se ve en APEX.",
                "{{REPORT_TITLE", "El título del proyecto: «Estado de cuenta del alumno».")
_header_example("APP_USER", "APP_USER · usuario que genera el reporte",
                "Imprime el usuario de APEX que pidió el reporte, para saber quién lo emitió.",
                "En el encabezado o el pie, junto a la fecha de emisión.",
                "Usarlo como dato del alumno o del cliente: es el usuario de la sesión, no el del documento.",
                "{{GENERATED_AT", "Debajo de la fecha: el usuario de la sesión de APEX que generó el PDF.")
_header_example("GENERATED_AT", "GENERATED_AT · fecha y hora de emisión",
                "Fecha y hora en que se generó el PDF, con la máscara de Oracle que se indique.",
                "En el encabezado o el pie: {{GENERATED_AT|DD/MM/YYYY HH24:MI}}.",
                "Confundirla con una fecha de los datos (vencimiento, pago): esas van con FIELD o COLUMN.",
                "{{GENERATED_AT", "Fecha y hora de emisión, con la máscara DD/MM/YYYY HH24:MI.")

# Regiones -------------------------------------------------------------------
_KEEP_DOC = Doc([_cuotas(), *_resumen(keep=True)])
_KEEP_CALLOUTS = [Callout("RESUMEN DE LA CUENTA", "Del KEEP al KEEP_END, el resumen no entraba completo al final "
                                                 "de la hoja 1: pasa entero a la hoja 2.",
                          also=("Costo total", "Pagos registrados", "Pagos por transferencia", "Saldo pendiente",
                                "{{KEEP"))]
_add(Example(
    kind="KEEP", title="KEEP · bloque que no se parte",
    description="Abre un bloque que se imprime completo en una misma hoja: si no entra en lo que queda de la hoja, "
                "pasa entero a la siguiente. Se cierra con KEEP_END.",
    use="En resúmenes, cuadros de firmas o notas que no se deben cortar entre dos hojas.",
    mistake="Encerrar un bloque más alto que una hoja: no puede ir entero en ninguna y se imprime partido.",
    doc=_KEEP_DOC, focus=frozenset({"KEEP", "KEEP_END"}), callouts=_KEEP_CALLOUTS,
    data={"CUOTAS": _anio(2028), "RESUMEN": [_RESUMEN]}, view="split_limit", page=52.0,
))
_add(Example(
    kind="KEEP_END", title="KEEP_END · cierre del bloque que no se parte",
    description="Cierra el bloque abierto con KEEP. Todo lo que está entre los dos se imprime en una misma hoja.",
    use="Al final del último párrafo o tabla del bloque; puede ir solo en un párrafo.",
    mistake="Olvidarlo: el compilador lo informa, porque el bloque llegaría hasta el final del documento.",
    doc=_KEEP_DOC, focus=frozenset({"KEEP", "KEEP_END"}), callouts=_KEEP_CALLOUTS,
    data={"CUOTAS": _anio(2028), "RESUMEN": [_RESUMEN]}, view="split_limit", page=52.0,
))

_add(Example(
    kind="REPORT_BOTTOM", title="REPORT_BOTTOM · contenido al pie de la última hoja",
    description="Desde el párrafo que lo lleva, el contenido se imprime al pie de la última hoja, sin importar "
                "cuánto ocupe lo anterior: firmas, sellos, notas legales.",
    use="En el primer párrafo del bloque final del documento.",
    mistake="Esperar que salga en todas las hojas: para eso está el pie de página de Word. Por grupo, GROUP_BOTTOM.",
    doc=Doc([_cuotas(),
             Para("{{REPORT_BOTTOM}}Declaro haber recibido este estado de cuenta y estar conforme con los importes."),
             _signatures("Firma del alumno", "Tesorería")]),
    focus=frozenset({"REPORT_BOTTOM"}),
    callouts=[Callout("Declaro haber recibido", "Desde REPORT_BOTTOM, todo va al pie de la última hoja, pegado al "
                                               "margen inferior.", also=("______", "Firma del alumno"))],
    data={"CUOTAS": _anio(2028)}, view="bottom", page=62.0,
))

# Formato --------------------------------------------------------------------
_LONG = [dict(row, CONCEPTO="Pensión y servicios del mes, con recargo por mora") for row in _ATRASOS[6:9]]
_WRAP_W = [22.0, 22.0, 54.0, 32.0]
_WRAP_HEAD = ["Mes", "N° Atraso", "Concepto", "Importe"]
_WRAP_ROW = ["{{COLUMN:ATRASOS.MES}}", "{{COLUMN:ATRASOS.NRO}}", "{{COLUMN:ATRASOS.CONCEPTO}}",
             _money("ATRASOS.IMPORTE")]
_add(Example(
    kind="WRAP", title="WRAP · la celda ajusta el texto",
    description="La celda parte su texto en varias líneas aunque el campo original de Oracle Reports fuera de alto "
                "fijo, que corta lo que no entra.",
    use="En reportes importados de Oracle Reports, en celdas cuyo texto se veía cortado.",
    mistake="Agregarlo en reportes creados desde cero en Word: ahí las celdas ya ajustan su texto.",
    doc=Doc([_table([_WRAP_HEAD, [_WRAP_ROW[0], _WRAP_ROW[1], "{{WRAP}}" + _WRAP_ROW[2], _WRAP_ROW[3]]], _WRAP_W,
                    right=frozenset({3}))]),
    focus=frozenset({"WRAP"}),
    callouts=[Callout("{{COLUMN:ATRASOS.NRO", "Sin WRAP, el campo de alto fijo corta el concepto.", variants=(0,),
                      word=False),
              Callout("{{COLUMN:ATRASOS.NRO", "Con WRAP, el concepto completo, en dos líneas.", variants=(1,))],
    data={"ATRASOS": _LONG},
    variants=[Variant("Campo de alto fijo de Reports, sin WRAP",
                      Doc([_table([_WRAP_HEAD, _WRAP_ROW], _WRAP_W, right=frozenset({3}),
                                  nowrap=frozenset({(1, 2)}))])),
              Variant("Con WRAP")],
))

# Visibilidad ----------------------------------------------------------------
_add(Example(
    kind="LABEL_IF", title="LABEL_IF · rótulo solo si hay valor",
    description="Texto fijo que se imprime solo si la columna tiene valor. No imprime el valor: va antes de un "
                "FIELD o COLUMN de la misma columna.",
    use="Para rótulos de datos opcionales: «Observación:», «Beca:», «Referencia:».",
    mistake="Esperar que imprima el valor: hace falta además el FIELD o COLUMN.",
    doc=Doc([Para("Alumno: {{FIELD:ALUMNO.COD_ALUMNO}}  ·  {{FIELD:ALUMNO.NOMBRE}}", bold=True),
             Para("{{LABEL_IF:ALUMNO.OBSERVACION|Observación:}} {{FIELD:ALUMNO.OBSERVACION}}")]),
    focus=frozenset({"LABEL_IF"}),
    callouts=[Callout("{{LABEL_IF", "Con observación: el rótulo «Observación:» y el texto.", variants=(0,)),
              Callout("Alumno:", "Sin observación: ni el rótulo ni el valor; debajo del nombre no queda nada.",
                      variants=(1,), word=False)],
    data={"ALUMNO": [_ALUMNO]},
    variants=[Variant("Alumna con beca (tiene observación)"),
              Variant("Alumno sin beca (sin observación)", data={"ALUMNO": [_OTRO_ALUMNO]})],
))

_add(Example(
    kind="SHOW_IF_NONZERO", title="SHOW_IF_NONZERO · solo si hay importe",
    description="La fila de detalle (o el grupo, o un párrafo) se imprime solo si alguna de las columnas indicadas "
                "es distinta de 0.",
    use="Para no listar conceptos en cero: meses ya regularizados, descuentos o moras que no aplican.",
    mistake="Esperar que oculte textos vacíos: compara con 0. Para un rótulo sin valor use LABEL_IF.",
    doc=Doc([_atrasos(detail="{{SHOW_IF_NONZERO:ATRASOS.PENDIENTE}}")]), focus=frozenset({"SHOW_IF_NONZERO"}),
    callouts=[Callout("{{COLUMN:ATRASOS.NRO", "Sin la directiva, junio (regularizado: pendiente 0.00) también se "
                                              "imprime.", nth=(1,), variants=(0,), word=False),
              Callout("{{COLUMN:ATRASOS.NRO", "Con SHOW_IF_NONZERO, junio no se imprime: la lista empieza en julio.",
                      nth=(1,), variants=(1,))],
    data={"ATRASOS": _ATRASOS[5:9]},
    variants=[Variant("Sin SHOW_IF_NONZERO", Doc([_atrasos()])), Variant("Con SHOW_IF_NONZERO")],
))

_HIDE_DETAIL = "{{SHOW_IF_NONZERO:ATRASOS.PENDIENTE}}"
_add(Example(
    kind="HIDE_EMPTY", title="HIDE_EMPTY · ocultar grupos vacíos",
    description="En la fila GROUP: el grupo no se imprime si, por SHOW_IF_NONZERO, no le queda ninguna fila "
                "visible. Tampoco su cierre.",
    use="Junto con SHOW_IF_NONZERO en el detalle, para que no queden títulos de grupo sin filas debajo.",
    mistake="Ponerlo en la fila de detalle: va en la fila GROUP del grupo que debe ocultarse.",
    doc=Doc([_atrasos(group="{{GROUP:ATRASOS.ANIO}}{{HIDE_EMPTY}}", detail=_HIDE_DETAIL,
                      close="{{GROUP_END_NO_BREAK:ATRASOS.ANIO}}")]),
    focus=frozenset({"HIDE_EMPTY"}),
    callouts=[Callout("Año ", "Sin HIDE_EMPTY: 2024, ya regularizado, queda con su título y un pendiente de "
                                     "0.00.", _GROUP, nth=(1,), variants=(0,), word=False),
              Callout("Año ", "Con HIDE_EMPTY: 2024 no se imprime; la notificación empieza en 2025.",
                      _GROUP, nth=(1,), variants=(1,))],
    data={"ATRASOS": _ATRASOS[:9]},
    variants=[Variant("Sin HIDE_EMPTY", Doc([_atrasos(group="{{GROUP:ATRASOS.ANIO}}", detail=_HIDE_DETAIL,
                                                      close="{{GROUP_END_NO_BREAK:ATRASOS.ANIO}}")])),
              Variant("Con HIDE_EMPTY")],
))

_add(Example(
    kind="SHOW_IF_PARAM", title="SHOW_IF_PARAM · fila según un parámetro",
    description="La fila de una tabla fija se imprime solo si el parámetro del reporte tiene el valor indicado.",
    use="Para filas que se piden al emitir el reporte: el recargo proyectado, una versión para auditoría.",
    mistake="Ponerlo en una tabla de datos: solo va en tablas fijas, sin COLUMN. Una sola condición por fila.",
    doc=Doc(_resumen(["{{SHOW_IF_PARAM:P_CON_MORA='S'}}Recargo por mora proyectado",
                      _money("RESUMEN.MORA_PROYECTADA", "FIELD")])),
    focus=frozenset({"SHOW_IF_PARAM"}),
    callouts=[Callout("Recargo por mora", "Con P_CON_MORA = S se imprime la fila del recargo.", variants=(0,)),
              Callout("Saldo pendiente", "Con P_CON_MORA = N, el resumen termina en el saldo.", variants=(1,),
                      word=False)],
    data={"RESUMEN": [_RESUMEN]}, params={"P_CON_MORA": "S"},
    variants=[Variant("Emitido con P_CON_MORA = S"), Variant("Emitido con P_CON_MORA = N", params={"P_CON_MORA": "N"})],
))

# Tablas lado a lado -----------------------------------------------------------
_PAY = _table([["DÓNDE PAGAR"], ["Caja de la sede: lunes a viernes, de 8:00 a 18:00."],
               ["Transferencia a la cuenta recaudadora 000-1234567-0-89."]], [62.0], right=frozenset())
_BEFORE = _table([["ANTES DE PAGAR"], ["Indique su código de alumno como referencia."],
                  ["Las cuotas vencen el día 15 de cada mes."],
                  ["Desde el día 16 se aplica el recargo por mora."]], [62.0], right=frozenset())
_NOTE = _table([["Conserve sus comprobantes hasta el final del programa."]], [62.0], heads=frozenset(),
               right=frozenset())
_SIDE_DOC = Doc([Para("{{COLUMNS:62,62|6}}"), Para("{{TABLE:A|1}}"), _PAY, Para("{{TABLE:B|2}}"), _BEFORE,
                 Para("{{TABLE:C|1}}{{AFTER:B}}"), _NOTE, Para("{{COLUMNS_END}}"), Para(""),
                 Para("Declaro haber recibido este estado de cuenta y estar conforme con los importes.")])


def _side_example(kind: str, title: str, description: str, use: str, mistake: str,
                  callouts: list[Callout]) -> None:
    _add(Example(kind=kind, title=title, description=description, use=use, mistake=mistake, doc=_SIDE_DOC,
                 focus=frozenset({kind}), callouts=callouts, data={}))


_side_example("COLUMNS", "COLUMNS · abre tablas lado a lado",
              "Abre una zona de tablas lado a lado: indica el ancho de cada columna (mm) y la separación entre ellas.",
              "En un párrafo propio antes de las tablas: {{COLUMNS:62,62|6}} son dos columnas de 62 mm separadas 6 mm.",
              "Anchos que no entran: columnas y separaciones deben caber en el ancho del cuerpo.",
              [Callout("DÓNDE PAGAR", "Columna 1: 62 mm."),
               Callout("ANTES DE PAGAR", "Columna 2: 62 mm, a 6 mm de la primera.")])
_side_example("TABLE", "TABLE · nombre y columna de una tabla",
              "Nombra la tabla siguiente y elige en qué columna de la zona va. Las tablas de una misma columna se "
              "apilan.",
              "En un párrafo justo antes de cada tabla de la zona: {{TABLE:A|1}} es la tabla A en la columna 1.",
              "Repetir el nombre de una tabla en la misma zona: cada nombre identifica una sola tabla.",
              [Callout("DÓNDE PAGAR", "TABLE:A|1: la tabla A, en la columna 1."),
               Callout("ANTES DE PAGAR", "TABLE:B|2: la tabla B, en la columna 2.")])
_side_example("AFTER", "AFTER · esperar el final de otra tabla",
              "La tabla empieza recién cuando termina otra tabla vecina, aunque esté en otra columna. Sirve para "
              "alinear lo que sigue con la tabla más larga.",
              "Junto al TABLE de la tabla que espera: {{TABLE:C|1}}{{AFTER:B}}.",
              "Encadenar tablas en círculo (A espera a B y B a A): el compilador lo informa.",
              [Callout("ANTES DE PAGAR", "La tabla B, de 4 filas, termina más abajo que la A."),
               Callout("Conserve sus comprobantes", "La nota C, en la columna 1, espera el final de B.")])
_side_example("COLUMNS_END", "COLUMNS_END · cierra las tablas lado a lado",
              "Cierra la zona de tablas lado a lado. Lo que sigue continúa a todo el ancho, debajo de la tabla más "
              "larga de la zona.",
              "En un párrafo propio, después de la última tabla de la zona.",
              "Olvidarlo: el resto del documento quedaría dentro de la última columna.",
              [Callout("Declaro haber recibido", "Después de COLUMNS_END, el texto vuelve al ancho completo.")])


def kinds() -> list[str]:
    """Marcadores que tienen ejemplo."""

    return list(_EXAMPLES)


# Marcadores que se confunden o se usan juntos: cada ejemplo ofrece «Ver también» los de su familia.
_FAMILIES = [
    ("FIELD", "COLUMN"), ("SUM", "AVG", "COUNT"), ("TABLE_HEADER_REPEAT", "TABLE_HEADER"),
    ("GROUP", "GROUP_REPEAT", "GROUP_END_NO_BREAK", "GROUP_END_BREAK", "GROUP_BOTTOM"),
    ("PAGE", "PAGES"), ("REPORT_TITLE", "APP_USER", "GENERATED_AT"), ("KEEP", "KEEP_END", "REPORT_BOTTOM"),
    ("SHOW_IF_NONZERO", "HIDE_EMPTY", "LABEL_IF", "SHOW_IF_PARAM"), ("COLUMNS", "TABLE", "AFTER", "COLUMNS_END"),
]


def related(kind: str) -> list[str]:
    """Otros marcadores de la familia de ``kind`` que tienen ejemplo."""

    kind = kind.upper()
    return [other for family in _FAMILIES if kind in family for other in family
            if other != kind and other in _EXAMPLES]


# ------------------------------------------------------------------ documento de Word
def _cell_borders(cell: Any, on: bool) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        border = OxmlElement(f"w:{side}")
        border.set(qn("w:val"), "single" if on else "nil")
        if on:
            border.set(qn("w:sz"), "4")
            border.set(qn("w:color"), _BORDER)
        borders.append(border)
    cell._tc.get_or_add_tcPr().append(borders)


def _add_table(container: Any, spec: Table, in_section: bool) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm

    if in_section:
        table = container.add_table(rows=len(spec.rows), cols=len(spec.widths), width=Mm(sum(spec.widths)))
    else:
        table = container.add_table(rows=len(spec.rows), cols=len(spec.widths))
    table.autofit = False
    margins = OxmlElement("w:tblCellMar")          # 0,6 mm arriba y abajo, 1,5 mm a los lados
    for side, twips in (("top", 34), ("left", 85), ("bottom", 34), ("right", 85)):
        margin = OxmlElement(f"w:{side}")
        margin.set(qn("w:w"), str(twips))
        margin.set(qn("w:type"), "dxa")
        margins.append(margin)
    table._tbl.tblPr.append(margins)
    for grid, width in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), spec.widths):
        grid.set(qn("w:w"), str(round(width / 25.4 * 1440)))          # el lector toma los anchos de la grilla
    for r, texts in enumerate(spec.rows):
        cells = table.rows[r].cells
        column = 0
        for span in spec.spans.get(r, [1] * len(spec.widths)):
            cell = cells[column].merge(cells[column + span - 1]) if span > 1 else cells[column]
            cell.width = Mm(sum(spec.widths[column:column + span]))
            paragraph = cell.paragraphs[0]
            paragraph.add_run(texts[column]).bold = r in spec.heads or r in spec.bold
            if column in spec.right and span == 1:
                paragraph.alignment = 2
            _cell_borders(cell, spec.borders)
            properties = cell._tc.get_or_add_tcPr()
            if r in spec.heads:
                shading = OxmlElement("w:shd")
                shading.set(qn("w:val"), "clear")
                shading.set(qn("w:fill"), _HEAD_FILL)
                properties.append(shading)
            if (r, column) in spec.nowrap:
                properties.append(OxmlElement("w:noWrap"))
            column += span


def _add_blocks(container: Any, blocks: list[Block], *, in_section: bool) -> None:
    from docx.shared import Pt

    first = in_section            # el encabezado y el pie ya traen un párrafo vacío: se usa
    for block in blocks:
        if isinstance(block, Para):
            paragraph = container.paragraphs[0] if first else container.add_paragraph()
            run = paragraph.add_run(block.text)
            run.bold = block.bold
            run.font.size = Pt(block.size)
            paragraph.alignment = {"L": 0, "C": 1, "R": 2}[block.align]
        else:
            _add_table(container, block, in_section)
        first = False


def _build_docx(doc: Doc, path: Path) -> None:
    from docx import Document
    from docx.shared import Mm, Pt

    document = Document()
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(8)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    for name in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, name, Mm(15))
    if doc.header:
        _add_blocks(section.header, doc.header, in_section=True)
    if doc.footer:
        _add_blocks(section.footer, doc.footer, in_section=True)
    _add_blocks(document, doc.body, in_section=False)
    document.add_paragraph()
    document.save(str(path))


# ------------------------------------------------------------------ lectura y marcas
def _text_of(node: dict[str, Any]) -> str:
    if "cs" in node:
        return "".join(_text_of(paragraph) for cell in node.get("cs", []) for paragraph in cell.get("ps", []))
    return "".join(str(run.get("t", "")) for line in node.get("ln", []) for run in line)


def _mark(node: Any, callouts: list[tuple[int, Callout]]) -> None:
    """Numera las filas y párrafos del layout que contienen el texto de alguna llamada."""

    if isinstance(node, list):
        for item in node:
            _mark(item, callouts)
        return
    if not isinstance(node, dict):
        return
    if "cs" in node or node.get("k") == "P":
        text = _text_of(node)
        for number, callout in callouts:
            if callout.matches(text):
                node["_mark"] = number
                break
    for key, value in node.items():
        if key not in {"ps", "ln"}:
            _mark(value, callouts)


def _read(doc: Doc, kind: str) -> dict[str, Any]:
    from .layout_reader import read_layout_template

    with tempfile.TemporaryDirectory(prefix="print-ejemplo-") as folder:
        path = Path(folder) / f"{kind.lower()}.docx"
        _build_docx(doc, path)
        diagnostics = Diagnostics()
        template = read_layout_template(path, diagnostics)
    errors = [item.message for item in diagnostics.items if item.severity == "ERROR"]
    if template is None or errors:
        raise ValueError(f"El ejemplo de {kind} no se pudo leer: " + "; ".join(errors))
    return template.layout


# ------------------------------------------------------------------ motor
class _Rows:
    """Filas realistas en el formato que pide el motor (``Sample``)."""

    def __init__(self, rows: list[dict[str, Any]]) -> None:
        self.records = rows
        self.rows = len(rows)
        self.levels: list[list[str]] = []

    def value(self, row: int, column: str) -> Any:
        return self.records[row].get(column.upper()) if 0 <= row < self.rows else None


def _nonzero(value: Any) -> bool:
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return value != 0
    return bool(str(value).strip())


_Line = tuple[int, str, float, float, float, float]               # hoja, zona, x, y, ancho, alto


class _ExampleEngine(_Engine):
    """El motor de la vista previa con los datos del ejemplo; anota dónde dibuja cada fila y párrafo."""

    def __init__(self, definition: dict[str, Any], data: dict[str, list[dict[str, Any]]]) -> None:
        super().__init__(definition, "normal")
        self.data = {query.upper(): rows for query, rows in data.items()}
        self.bands: list[tuple[int, str, int, float, float, float, float]] = []   # hoja, zona, llamada, x, y, w, h
        self.lines: list[_Line] = []

    def sample(self, query: str, levels: list[list[str]] | None = None) -> Any:
        return _Rows(self.data.get(query.upper(), []))

    def resolve(self, text: str) -> str:
        return super().resolve(re.sub(r"\{\{\s*APP_USER\s*\}\}", _APP_USER, text or ""))

    def _note(self, node: dict[str, Any] | None, x: float, y: float, w: float, h: float) -> None:
        zone = "body" if self.page_no is None else ("header" if y < self.top else "footer")
        self.lines.append((self.current, zone, x, y, w, h))
        if node is not None and node.get("_mark"):
            self.bands.append((self.current, zone, int(node["_mark"]), x, y, w, h))

    # Condiciones que la vista previa no evalúa (RPT_LAYOUT sí).
    @staticmethod
    def _visible(rules: list[list[str]], record: dict[str, Any]) -> bool:
        return all(any(_nonzero(record.get(str(name).split(".")[-1].upper())) for name in rule) for rule in rules)

    def data_table(self, table: dict[str, Any]) -> None:
        query = str(table.get("q") or "").upper()
        rules = table.get("vis") or []
        if table.get("vh") and rules and query in self.data:      # HIDE_EMPTY: el grupo sin filas visibles no sale
            saved = self.data[query]
            self.data[query] = [record for record in saved if self._visible(rules, record)]
            try:
                super().data_table(table)
            finally:
                self.data[query] = saved
            return
        super().data_table(table)

    def data_row(self, table: dict[str, Any], row: dict[str, Any], header: list[dict[str, Any]]) -> None:
        rules = table.get("vis") or []
        records = self.data.get(str(self.query or "").upper(), [])
        if rules and 0 <= self.row < len(records) and not self._visible(rules, records[self.row]):
            return                                                  # SHOW_IF_NONZERO del detalle
        super().data_row(table, row, header)

    def table_row(self, table: dict[str, Any], row: dict[str, Any] | None, y: float, draw: bool,
                  fixed: float | None = None, mode: int = ALL, cell: dict[str, Any] | None = None) -> float:
        condition = (row or {}).get("row_if")
        if condition:                                               # SHOW_IF_PARAM
            name, value = str(condition[0]).upper(), str(condition[1])
            if str((self.parameters.get(name) or {}).get("default")) != value:
                return 0.0
        total = super().table_row(table, row, y, draw, fixed, mode, cell)
        if draw and mode != CELL and total > 0:
            width = sum(_num(value) for value in table.get("w") or [])
            self._note(row, self.cell_x(table, 0), y, width, total)
        return total

    def paragraph(self, para: dict[str, Any], x: float, y: float, w: float, draw: bool, clip: bool = False) -> float:
        height = super().paragraph(para, x, y, w, draw, clip)
        top_level = abs(x - self.left) < 1e-6 and abs(w - self.width) < 1e-6      # no los de una celda
        if draw and top_level and height > 0 and _text_of(para).strip():
            self._note(para, x, y, w, height)
        return height


# ------------------------------------------------------------------ recortes
_MARGIN = 9.0          # mm a la izquierda del recorte (lugar de la llamada)
_PAD = 2.5             # mm alrededor del recorte
_SHOWN = 3             # filas a cada lado de un salto de hoja


@dataclass
class _Crop:
    page: int
    label: str
    x: float
    y: float
    w: float
    h: float
    cut: str = ""       # cut-top, cut-bottom: el borde por donde la hoja sigue


def _box(lines: list[_Line]) -> tuple[float, float, float, float]:
    return (min(line[2] for line in lines), min(line[3] for line in lines),
            max(line[2] + line[4] for line in lines), max(line[3] + line[5] for line in lines))


def _crop(page: int, label: str, box: tuple[float, float, float, float], cut: str = "",
          bottom: float | None = None) -> _Crop:
    left, top, right, low = box
    low = low if bottom is None else bottom
    return _Crop(page, label, left - _MARGIN, top - _PAD, right - left + _MARGIN + _PAD, low - top + 2 * _PAD, cut)


def _crops(example: Example, engine: _ExampleEngine) -> list[_Crop]:
    body = [line for line in engine.lines if line[1] == "body"]
    left, _top, right, _bottom = _box(body)
    view = example.view
    if view in {"split", "split_limit"} and len({line[0] for line in body}) > 1:
        page_one = [line for line in body if line[0] == 0]
        first = page_one[-_SHOWN:]
        # Si una llamada señala una fila poco antes del corte (los títulos de una tabla corta), se incluye.
        marked = [index for index, line in enumerate(page_one)
                  if any(band[0] == 0 and band[1] == "body" and abs(band[4] - line[3]) < 0.01 for band in engine.bands)]
        if marked and len(page_one) - marked[0] <= _SHOWN + 2:
            first = page_one[marked[0]:]
        second = [line for line in body if line[0] == 1][:_SHOWN + 1]
        one, two = _box(first), _box(second)
        # La hoja 2 se muestra al menos hasta el final de lo que señalan las llamadas (un bloque KEEP entero).
        low = max([two[3]] + [band[4] + band[6] for band in engine.bands if band[0] == 1 and band[1] == "body"])
        last = [line for line in body if line[0] == 1][-1]
        limit = engine.limit if view == "split_limit" else None
        return [_crop(0, "Final de la hoja 1", (left, one[1], right, one[3]), "cut-top", limit),
                _crop(1, "Inicio de la hoja 2", (left, two[1], right, low),
                      "" if low >= last[3] + last[5] - 0.01 else "cut-bottom")]
    if view == "header":
        mine = [line for line in engine.lines if line[0] == 0 and line[1] == "header"]
        crop = _crop(0, "Encabezado de la hoja", _box(mine))
        crop.h -= _PAD - 0.6                   # el cuerpo empieza justo debajo
        return [crop]
    if view == "footers":
        footers = [line for line in engine.lines if line[1] == "footer"]
        crops = []
        for page in sorted({line[0] for line in footers}):
            box = _box([line for line in footers if line[0] == page])
            above = [line for line in body if line[0] == page][-2:]
            top = above[0][3] if above else box[1]
            crops.append(_crop(page, f"Pie de la hoja {page + 1}", (left, top, right, box[3]), "cut-top"))
        return crops
    if view == "bottom":
        crops = []
        pages = sorted({band[0] for band in engine.bands})
        for page in pages:
            mine = [line for line in body if line[0] == page]
            starts = [band[4] for band in engine.bands if band[0] == page]
            before = [line for line in mine if line[3] + line[5] <= min(starts) + 0.01]
            top = before[-2][3] if len(before) >= 2 else (before[-1][3] if before else min(starts))
            label = f"Pie de la hoja {page + 1}" if len(pages) > 1 else "Pie de la última hoja"
            crops.append(_crop(page, label, (left, top, right, _box(mine)[3]), "cut-top" if len(before) > 2 else ""))
        return crops
    return [_crop(0, "", _box([line for line in body if line[0] == 0]))]


def _bands(engine: _ExampleEngine, callouts: list[Callout], variant: int) -> list[list[Any]]:
    """Bandas de las llamadas en el PDF, ya filtradas por aparición, variante y hoja."""

    merged: list[list[Any]] = []
    for page, _zone, number, x, y, w, h in sorted(engine.bands, key=lambda band: (band[0], band[4])):
        last = merged[-1] if merged else None
        # Las filas seguidas de una llamada forman un bloque, salvo si la llamada señala una aparición (nth).
        if (last and last[0] == page and last[1] == number and abs(last[3] + last[5] - y) < 0.05
                and not callouts[number - 1].nth):
            last[5] += h
        else:
            merged.append([page, number, x, y, w, h])
    seen: dict[int, int] = {}
    kept = []
    for band in merged:
        seen[band[1]] = seen.get(band[1], 0) + 1
        callout = callouts[band[1] - 1]
        if ((callout.nth and seen[band[1]] not in callout.nth) or (callout.variants and variant not in callout.variants)
                or (callout.page is not None and band[0] != callout.page)):
            continue
        kept.append(band)
    return kept


def _render_variant(example: Example, index: int, variant: Variant) -> str:
    layout = _read(variant.doc or example.doc, example.kind)
    _mark(layout, [(number, callout) for number, callout in enumerate(example.callouts, 1)
                   if not callout.variants or index in callout.variants])
    page = {"w": 160.0, "h": example.page, "ml": 15.0, "mr": 15.0, "mt": 6.0, "mb": 6.0, "hd": 4.0, "fd": 4.0}
    params = dict(example.params, **(variant.params or {}))
    definition = {"layout": dict(layout, page=page), "constants": example.constants, "report": {"title": example.title_text},
                  "parameters": [{"name": name, "default": value} for name, value in params.items()]}
    engine = _ExampleEngine(definition, variant.data if variant.data is not None else example.data)
    result = engine.render()
    if engine.errors:
        raise ValueError(f"El ejemplo de {example.kind} no se pudo dibujar: " + "; ".join(engine.errors))
    bands = _bands(engine, example.callouts, index)
    out = []
    for position, crop in enumerate(_crops(example, engine)):
        marks = ""
        for page_no, number, x, y, w, h in bands:
            if page_no != crop.page or y + h < crop.y or y > crop.y + crop.h:
                continue
            color = example.callouts[number - 1].color
            marks += (f'<div class="band" style="left:{x - 0.6:.3f}mm;top:{y:.3f}mm;width:{w + 1.2:.3f}mm;'
                      f'height:{h:.3f}mm;{_style(color)}"></div>'
                      f'<div class="call" style="left:{x - 6.6:.3f}mm;top:{y + h / 2 - 2.1:.3f}mm;{_style(color)}">'
                      f"{number}</div>")
        caption = f'<div class="cap">{html.escape(crop.label)}</div>' if crop.label else ""
        if position and example.view in {"split", "split_limit"}:
            caption = '<div class="break">salto de hoja</div>' + caption
        out.append(f'{caption}<div class="crop {crop.cut}" style="width:{crop.w:.3f}mm;height:{crop.h:.3f}mm">'
                   f'<div class="inner" style="left:{-crop.x:.3f}mm;top:{-crop.y:.3f}mm">'
                   f'{"".join(result["pages"][crop.page])}{marks}</div></div>')
    return "".join(out)


def _pdf_html(example: Example) -> str:
    parts = []
    for index, variant in enumerate(example.variants):
        label = f'<div class="variant">{html.escape(variant.label)}</div>' if variant.label else ""
        parts.append(f'<div class="case">{label}{_render_variant(example, index, variant)}</div>')
    return "".join(parts)


# ------------------------------------------------------------------ el Word, dibujado en HTML
def _breakable(text: str) -> str:
    """Marcador escapado que se parte después de «:», «.», «|» y «,», no a mitad de palabra."""

    return re.sub(r"([:.|,])", r"\1<wbr>", html.escape(text))


def _word_text(text: str, focus: frozenset[str]) -> str:
    out, position = [], 0
    for match in re.finditer(r"\{\{[^{}]*\}\}", text):
        out.append(html.escape(text[position:match.start()]))
        token = match.group(0)
        kind = re.match(r"\{\{\s*([A-Z_]*)", token).group(1)
        if kind in focus:
            group = kind.startswith("GROUP") or kind == "HIDE_EMPTY"
            out.append(f'<span class="tok focus{" group" if group else ""}">{_breakable(token)}</span>')
        else:
            out.append(f'<span class="tok">{_breakable(token)}</span>')
        position = match.end()
    out.append(html.escape(text[position:]))
    return "".join(out).replace("\n", "<br>")


def _gutter(text: str, callouts: list[Callout], shown: set[int]) -> tuple[str, str]:
    """Celda de la llamada de una fila del Word (el número, solo en su primera fila) y los atributos de la fila."""

    for number, callout in enumerate(callouts, 1):
        if callout.word and callout.matches(text):
            mark = "" if number in shown else (f'<span class="call" style="{_style(callout.color)}">{number}</span>')
            shown.add(number)
            return f'<td class="gut">{mark}</td>', f' class="marked" style="{_style(callout.color)}"'
    return '<td class="gut"></td>', ""


_ALIGN = {"L": "left", "C": "center", "R": "right"}


def _word_blocks(blocks: list[Block], example: Example, shown: set[int]) -> str:
    out = []
    for block in blocks:
        if isinstance(block, Para):
            gutter, marked = _gutter(block.text, example.callouts, shown)
            style = (f'font-size:{block.size:g}pt;text-align:{_ALIGN[block.align]};'
                     f'font-weight:{"bold" if block.bold else "normal"}')
            out.append(f'<table class="word para" style="width:{_MARGIN - 1 + 130:.1f}mm"><colgroup>'
                       f'<col style="width:{_MARGIN - 1}mm"><col style="width:130mm"></colgroup><tr{marked}>{gutter}'
                       f'<td style="{style}">{_word_text(block.text, example.focus) or "&nbsp;"}</td></tr></table>')
            continue
        rows = []
        for r, texts in enumerate(block.rows):
            cells, column = [], 0
            for span in block.spans.get(r, [1] * len(block.widths)):
                classes = " ".join(filter(None, [
                    "head" if r in block.heads else "", "bold" if r in block.bold else "",
                    "right" if column in block.right and span == 1 else "",
                    "nowrap" if (r, column) in block.nowrap else ""]))
                cells.append(f'<td colspan="{span}" class="{classes}">'
                             f'{_word_text(texts[column], example.focus) or "&nbsp;"}</td>')
                column += span
            gutter, marked = _gutter("".join(texts), example.callouts, shown)
            rows.append(f"<tr{marked}>{gutter}{''.join(cells)}</tr>")
        # El ancho de cada columna sale de su contenido (los marcadores son más largos que los datos);
        # solo la columna de las llamadas es fija.
        cols = f'<col style="width:{_MARGIN - 1}mm">' + "<col>" * len(block.widths)
        out.append(f'<table class="word{"" if block.borders else " plain"}" '
                   f'style="width:{_MARGIN - 1 + sum(block.widths):.1f}mm"><colgroup>{cols}</colgroup>'
                   f'{"".join(rows)}</table>')
    return "".join(out)


def _word_html(example: Example) -> str:
    doc = example.doc
    parts: list[str] = []
    shown: set[int] = set()
    if doc.header:
        parts.append(f'<div class="zone"><span>Encabezado</span>{_word_blocks(doc.header, example, shown)}</div>')
    parts.append(_word_blocks(doc.body, example, shown))
    if doc.footer:
        parts.append(f'<div class="zone foot"><span>Pie de página</span>{_word_blocks(doc.footer, example, shown)}</div>')
    return f'<div class="doc">{"".join(parts)}</div>'


# Íconos genéricos, no logotipos: una hoja azul con «W» para el Word y una roja con «PDF».
_WORD_ICON = ('<svg viewBox="0 0 20 24" aria-hidden="true"><path d="M3 1h10l5 5v16a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V2'
              'a1 1 0 0 1 1-1z" fill="#fff" stroke="#2b579a" stroke-width="1.4"/><path d="M13 1v5h5" fill="none" '
              'stroke="#2b579a" stroke-width="1.4"/><rect x="0" y="9" width="13" height="10" rx="1.5" fill="#2b579a"/>'
              '<text x="6.5" y="17.2" text-anchor="middle" font-family="Segoe UI, Arial" font-size="8" '
              'font-weight="700" fill="#fff">W</text></svg>')
_PDF_ICON = ('<svg viewBox="0 0 20 24" aria-hidden="true"><path d="M3 1h10l5 5v16a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V2'
             'a1 1 0 0 1 1-1z" fill="#fff" stroke="#c4161c" stroke-width="1.4"/><path d="M13 1v5h5" fill="none" '
             'stroke="#c4161c" stroke-width="1.4"/><rect x="0" y="10" width="17" height="8" rx="1.5" fill="#c4161c"/>'
             '<text x="8.5" y="16.4" text-anchor="middle" font-family="Segoe UI, Arial" font-size="6" '
             'font-weight="700" fill="#fff">PDF</text></svg>')

# Fragmento para una raíz Shadow DOM: sus estilos no tocan la ventana ni los de la ventana lo tocan.
# La ventana ajusta la escala de los dos lados (.fit) al ancho disponible.
_STAGE = """<style>
  * { box-sizing: border-box; }
  :host { display: block; font: 12px/1.45 "Segoe UI", Arial, sans-serif; color: #1f2329; }
  .panel { padding: 0 14px 14px; background: #fff; border: 1px solid #dfe3e8; border-top: 3px solid var(--brand);
           border-radius: 6px; overflow: hidden; }
  .panel.word { --brand: #2b579a; --wash: #eef3fa; }
  .panel.pdf { --brand: #c4161c; --wash: #fbf0f0; }
  .label { display: flex; align-items: center; gap: 8px; margin: 0 -14px 12px; padding: 7px 14px;
           background: var(--wash); border-bottom: 1px solid #e6e9ed; }
  .label svg { width: 17px; height: 20px; flex: none; }
  .label b { font: 600 12px "Segoe UI", sans-serif; color: var(--brand); }
  .label span { font-size: 11px; color: #6b7380; }
  .then { display: flex; align-items: center; justify-content: center; gap: 6px; height: 26px;
          font-size: 11px; color: #8a919b; }
  .then::before { content: "↓"; font-size: 14px; color: #a7aeb7; }
  .fit { width: max-content; }
  /* El Word */
  .doc { display: flex; flex-direction: column; gap: 1.4mm; }
  .zone { position: relative; padding: 1mm 0 2mm; border-bottom: 1px dashed #9db4d6; }
  .zone.foot { border-bottom: 0; border-top: 1px dashed #9db4d6; padding: 2mm 0 1mm; }
  .zone > span { position: absolute; right: 0; bottom: -2.1mm; padding: 0 1.2mm; font: 600 6.5pt "Segoe UI", sans-serif;
                 color: #2b579a; background: #e6eef9; border-radius: 2px; }
  .zone.foot > span { bottom: auto; top: -2.1mm; }
  table.word { border-collapse: collapse; table-layout: auto; font: 8pt Arial, sans-serif; color: #000; }
  table.word td { border: 1px solid #b9c0ca; padding: .6mm 1.5mm; vertical-align: top; overflow-wrap: break-word; }
  table.word.plain td, table.word.para td { border-color: transparent; }
  table.word.para td { padding: .3mm 0; }
  table.word td.gut { border-color: transparent; padding: 0 1.6mm 0 0; vertical-align: middle; }
  table.word td.head { background: #ededed; font-weight: bold; }
  table.word td.bold { font-weight: bold; }
  table.word td.right { text-align: right; }
  table.word td.nowrap { white-space: nowrap; overflow: hidden; }
  table.word tr.marked td:not(.gut) { background-color: color-mix(in srgb, var(--c) 24%, white) !important;
    box-shadow: inset 0 1.5px 0 var(--c), inset 0 -1.5px 0 var(--c); }
  .tok { font: 6.4pt/1.3 Consolas, "Cascadia Mono", monospace; color: #9aa1aa; font-weight: normal; }
  .tok.focus { color: #fff; background: #184b96; border-radius: 2px; padding: 1px 2px; font-weight: 700;
    -webkit-box-decoration-break: clone; box-decoration-break: clone; box-shadow: 0 0 0 1px #fff; }
  .tok.focus.group { color: #fff; background: #765000; }
  /* El PDF */
  .case + .case { margin-top: 12px; padding-top: 10px; border-top: 1px solid #edf0f3; }
  .variant { display: inline-block; margin: 0 0 6px; padding: 1px 9px; font: 600 10.5px "Segoe UI", sans-serif;
             color: #3b424c; background: #f1f3f6; border-radius: 10px; }
  .cap { margin: 0 0 4px; font: 600 10px "Segoe UI", sans-serif; color: #8a919b; }
  .crop + .cap { margin-top: 8px; }
  .crop + .crop { margin-top: 8px; }
  .crop { position: relative; overflow: hidden; background: #fff; border: 1px solid #e6e9ed; border-radius: 3px;
          box-shadow: 0 1px 3px rgba(20, 30, 45, .08); font-family: Helvetica, Arial, sans-serif; }
  /* La hoja sigue más allá del recorte: el borde cortado se desvanece. */
  .crop.cut-top { -webkit-mask-image: linear-gradient(to bottom, transparent 0, #000 6mm); }
  .crop.cut-bottom { -webkit-mask-image: linear-gradient(to top, transparent 0, #000 6mm); }
  .break { display: flex; align-items: center; gap: 8px; margin: 8px 0; font-size: 10.5px; color: #8a919b; }
  .break::before, .break::after { content: ""; flex: 1; border-top: 1px dashed #c3c9d1; }
  .inner { position: absolute; }
  .t { position: absolute; white-space: pre; line-height: 1; color: #000; }
  .rule, .fill, .image { position: absolute; }
  .cx, .overflow, .area { display: none; }
  .band { position: absolute; background: color-mix(in srgb, var(--c) 20%, transparent); border-left: .8mm solid var(--c);
          box-shadow: inset 0 0 0 1px var(--c); pointer-events: none; }
  .call { position: absolute; width: 4.2mm; height: 4.2mm; display: flex; align-items: center; justify-content: center;
          border-radius: 50%; background: var(--c); color: var(--t); font: 700 8px "Segoe UI", sans-serif; line-height: 1; }
  td.gut .call { position: static; margin-left: auto; }
  .legend { margin: 12px 0 0; padding: 0; list-style: none; display: grid; gap: 6px; }
  .legend li { display: grid; grid-template-columns: 18px 1fr; gap: 8px; align-items: start; }
  .legend .call { position: static; width: 17px; height: 17px; font-size: 9.5px; margin-top: 1px; }
</style>
<section class="panel word"><p class="label">__WORD_ICON__<b>Word</b><span>la plantilla, como se escribe</span></p>
<div class="fit">__WORD__</div></section>
<div class="then">al ejecutar el reporte en APEX</div>
<section class="panel pdf"><p class="label">__PDF_ICON__<b>PDF</b><span>lo que imprime el reporte</span></p>
<div class="fit">__PDF__</div></section>
<ul class="legend">__LEGEND__</ul>"""


_CACHE: dict[str, dict[str, Any]] = {}


def example(kind: str) -> dict[str, Any]:
    """Título, textos y el HTML (Word arriba, PDF abajo) del ejemplo de un marcador."""

    kind = kind.upper()
    if kind in _CACHE:
        return _CACHE[kind]
    spec = _EXAMPLES.get(kind)
    if spec is None:
        raise KeyError(kind)
    legend = "".join(f'<li><span class="call" style="{_style(callout.color)}">{number}</span>'
                     f"<span>{html.escape(callout.text)}</span></li>"
                     for number, callout in enumerate(spec.callouts, 1))
    stage = (_STAGE.replace("__WORD_ICON__", _WORD_ICON).replace("__PDF_ICON__", _PDF_ICON)
             .replace("__WORD__", _word_html(spec)).replace("__PDF__", _pdf_html(spec))
             .replace("__LEGEND__", legend))
    _CACHE[kind] = {"kind": kind, "title": spec.title, "description": spec.description, "use": spec.use,
                    "mistake": spec.mistake, "html": stage, "related": related(kind)}
    return _CACHE[kind]
