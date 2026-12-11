"""Lectura del Modelo de Datos de un reporte de Oracle Reports.

``rwconverter`` (incluido en Reports Builder) convierte un ``.rdf`` a XML con
todo el Modelo de Datos: consultas con su SQL, grupos, columnas, fórmulas,
resúmenes, parámetros, Data Links y los campos del diseño con su Origen. Con
eso, en el Word basta escribir el nombre que se ve en Reports
(``{{FIELD:F_96}}``, ``{{COLUMN:INTERES2}}``, ``{{SUM:F_108}}``) y el
compilador averigua a qué consulta pertenece cada dato.

Reports 6i (``RWCON60``) no exporta XML, solo ``.rex``: un ``.rex`` se lee con
:mod:`reports_rex`, que escribe el mismo XML. Sin el ``rwconverter`` de 12c, un
``.rdf`` se convierte a ``.rex`` con ``RWCON60`` y sigue ese camino.
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
import difflib
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unicodedata
from xml.etree import ElementTree as ET

from .messages import explain_error
from .diagnostics import Diagnostics


# Reports admite letras con tilde o «ñ» en los nombres (AÑO2); Oracle también.
IDENT = re.compile(r"^[^\W\d_][\w$#]{0,29}$")
RWCONVERTER_CANDIDATES = (
    r"D:\oracle\Middleware\FR_Home\bin\rwconverter.exe",
    r"C:\oracle\Middleware\FR_Home\bin\rwconverter.exe",
    r"D:\oracle\Middleware\Oracle_Home\bin\rwconverter.exe",
    r"C:\oracle\Middleware\Oracle_Home\bin\rwconverter.exe",
)
RWCONVERTER_TIMEOUT = 300
# Reports 6i: RWCON60 convierte un .rdf a .rex en un segundo, sin conexión ni ventanas (batch=yes).
RWCON60_CANDIDATES = (
    r"C:\orant\BIN\RWCON60.EXE",
    r"D:\orant\BIN\RWCON60.EXE",
)
RWCON60_TIMEOUT = 120


@dataclass(frozen=True, slots=True)
class ReportsColumn:
    name: str            # nombre en el Modelo de Datos, en mayúsculas
    query: str           # consulta a la que pertenece
    group: str | None
    kind: str            # column, formula, summary, placeholder
    source: str | None = None       # resumen: columna que acumula
    function: str | None = None     # resumen: sum, count...
    formula_code: str | None = None # fórmula: PL/SQL original
    datatype: str = "T"             # N número, D fecha, T texto
    unit: str | None = None         # fórmula: nombre de su función (program unit), en minúsculas
    reset: str | None = None        # resumen: grupo en el que vuelve a cero (o "report")


@dataclass(frozen=True, slots=True)
class Resolution:
    marker: str                  # CONSULTA.COLUMNA, o NOMBRE si es un parámetro
    mask: str | None = None      # máscara de formato del campo en Reports
    pending: str | None = None   # trabajo manual pendiente (fórmulas, resúmenes sueltos)


@dataclass(slots=True)
class ReportsModel:
    name: str
    queries: dict[str, dict] = field(default_factory=dict)      # CONSULTA -> {name, sql, columns}
    columns: dict[str, ReportsColumn] = field(default_factory=dict)
    fields: dict[str, tuple[str, str | None]] = field(default_factory=dict)  # F_x -> (origen, máscara)
    parameters: dict[str, dict] = field(default_factory=dict)
    links: list[dict] = field(default_factory=list)
    program_units: dict[str, str] = field(default_factory=dict)  # nombre (minúsculas) -> PL/SQL
    groups: dict[str, list[str]] = field(default_factory=dict)    # grupo (mayúsculas) -> columnas propias
    group_visibility: dict[str, list[dict]] = field(default_factory=dict)  # consulta -> total de grupo exigido por marco RDF
    row_visibility: dict[str, list[dict]] = field(default_factory=dict)    # consulta -> filtro PL/SQL simple del grupo RDF
    title: str | None = None     # texto del título en el margen del diseño (DETALLE DEL PRÉSTAMO...)
    # Campos (F_x) que Reports vuelve a imprimir en cada página que ocupa su grupo:
    # el campo o un marco que lo contiene, dentro de su marco repetitivo, es «allPage».
    repeat_fields: set[str] = field(default_factory=set)
    # Campos con elasticidad vertical fija (la predeterminada): Reports corta el texto
    # que no cabe en su alto, no lo continúa en otra línea.
    fixed_fields: set[str] = field(default_factory=set)
    # Orden de los grupos de ruptura de cada consulta: Reports ordena por las columnas de
    # todos sus grupos menos el último (breakOrder; omitido = ascendente) antes del ORDER BY.
    break_order: dict[str, list[tuple[str, bool]]] = field(default_factory=dict)  # consulta -> [(columna, desc)]
    group_order: dict[str, list[str]] = field(default_factory=dict)   # consulta -> sus grupos, de afuera hacia adentro
    # «Valor si es nulo» de columnas, totales y fórmulas: Reports lo usa en lugar de NULL.
    null_values: dict[str, str] = field(default_factory=dict)
    # Disparadores de formato de un marco de filas (la fila se imprime si la columna es distinta de 0).
    row_display: dict[str, list[list[str]]] = field(default_factory=dict)  # consulta -> [[columna]]
    # Código del disparador de formato del marco repetitivo de cada grupo (grupo -> PL/SQL).
    frame_triggers: dict[str, str] = field(default_factory=dict)
    frame_names: dict[str, str] = field(default_factory=dict)      # grupo -> marco repetitivo (G_q1_BD)
    group_filters: dict[str, str] = field(default_factory=dict)    # grupo -> PL/SQL de su filtro de grupo
    # Disparadores de formato de campos y textos fijos del diseño (no de marcos):
    # F_x / B_x -> {"kind": "field"|"text", "source": COLUMNA|None, "text": texto|None, "code": PL/SQL}.
    object_triggers: dict[str, dict] = field(default_factory=dict)
    # Nombres del SQL que el proyecto da a datos de Reports sin columna propia en el SELECT
    # (fórmulas, totales, columnas renombradas): CUOTAS.SALDO -> CF_SALDO (reports_names.py).
    aliases: dict[str, str] = field(default_factory=dict)

    # ------------------------------------------------------------ resolución
    def suggestions(self, name: str) -> list[str]:
        pool = list(self.fields) + list(self.columns) + list(self.parameters)
        return difflib.get_close_matches(name.upper(), pool, n=3, cutoff=0.6)

    def resolve(self, kind: str, name: str, *, fields: bool = True) -> Resolution | None:
        """kind: FIELD, COLUMN o SUM. Devuelve None si el nombre no existe en Reports.

        ``fields=False``: el nombre es de una columna del Modelo de Datos, aunque un campo del
        diseño se llame igual (F_DOC1 puede ser columna de una consulta y campo de otra).
        """

        key = name.strip().upper()
        mask = None
        if fields and key in self.fields:
            key, mask = self.fields[key]
        if key in self.parameters and kind == "FIELD":
            return Resolution(key, mask)
        column = self.columns.get(key)
        if column is None:
            return None
        if kind == "SUM":
            if column.kind == "summary":
                summed = self.columns.get(column.source or "")
                if column.function in (None, "sum") and summed is not None:
                    # El total de la tabla suma la columna origen mientras recorre las filas.
                    return Resolution(f"{summed.query}.{column.source}", mask)
                # Otras funciones (count, maximum...): el motor calcula el total CS_ directamente.
                return Resolution(f"{summed.query if summed else column.query}.{column.name}", mask)
            return Resolution(f"{column.query}.{column.name}", mask)
        # Fórmulas, marcadores de posición y totales los calcula el motor con el código
        # convertido (reports_convert); lo que no se pueda convertir se informa al compilar.
        return Resolution(f"{column.query}.{column.name}", mask)

    def query_of(self, name: str) -> str | None:
        resolution = self.resolve("COLUMN", name)
        return resolution.marker.split(".", 1)[0] if resolution and "." in resolution.marker else None


# ------------------------------------------------------------------ conversión
def find_rwconverter() -> Path | None:
    configured = os.environ.get("RWCONVERTER")
    candidates = ([configured] if configured else []) + list(RWCONVERTER_CANDIDATES)
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return Path(candidate)
    found = shutil.which("rwconverter")
    return Path(found) if found else None


def _registry_oracle_homes() -> list[Path]:
    """ORACLE_HOME de las instalaciones registradas en Windows (Reports 6i vive en HOME0)."""

    try:
        import winreg
    except ImportError:                     # fuera de Windows no hay registro
        return []
    homes: list[Path] = []
    for base in (r"SOFTWARE\WOW6432Node\ORACLE", r"SOFTWARE\ORACLE"):
        try:
            root = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, base)
        except OSError:
            continue
        with root:
            keys = [base]
            index = 0
            while True:
                try:
                    keys.append(f"{base}\\{winreg.EnumKey(root, index)}")
                except OSError:
                    break
                index += 1
        for name in keys:
            try:
                with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, name) as key:
                    value, _kind = winreg.QueryValueEx(key, "ORACLE_HOME")
            except OSError:
                continue
            if value and Path(value) not in homes:
                homes.append(Path(value))
    return homes


def find_rwcon60() -> Path | None:
    """RWCON60.EXE de Reports 6i: variable RWCON60, ORACLE_HOME del registro, C:\\orant o el PATH."""

    configured = os.environ.get("RWCON60")
    candidates = ([Path(configured)] if configured else [])
    candidates += [home / "BIN" / "RWCON60.EXE" for home in _registry_oracle_homes()]
    candidates += [Path(candidate) for candidate in RWCON60_CANDIDATES]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    found = shutil.which("rwcon60")
    return Path(found) if found else None


def _missing_converter(diagnostics: Diagnostics) -> None:
    diagnostics.error(
        "REPORTS-001",
        "No se encontró rwconverter.exe (Reports 12c) ni RWCON60.EXE (Reports 6i) para leer el .rdf.",
        suggestion="Defina la variable RWCONVERTER o RWCON60 con la ruta del programa. Sin ellos, convierta el "
                   ".rdf en Reports Builder y use el archivo convertido: en 12c a .xml (Archivo > Convertir); "
                   "en 6i a .rex, porque Reports 6i no convierte a XML (Archivo > Administración > Convertir, "
                   "destino REX, o por consola: RWCON60 stype=rdffile source=x.rdf dtype=rexfile dest=x.rex "
                   "batch=yes).",
    )


def convert_rdf_6i(rdf: Path, work_dir: Path, diagnostics: Diagnostics, tool: Path | None = None) -> Path | None:
    """Convierte un .rdf a .rex con RWCON60 (Reports 6i) dentro de ``work_dir``.

    RWCON60 no pide conexión, no abre ventanas con ``batch=yes`` y tarda alrededor de un segundo.
    Si falla, termina con código distinto de 0 y escribe el error (REP-xxxx) en ``reports.log``
    de su carpeta de trabajo: por eso corre en ``work_dir``. El .rdf se copia allí con un nombre
    ASCII, porque RWCON60 es un programa ANSI y no lee rutas con caracteres fuera de cp1252.
    """

    tool = tool or find_rwcon60()
    if tool is None:
        _missing_converter(diagnostics)
        return None
    source, destination, log = work_dir / "origen.rdf", work_dir / "origen.rex", work_dir / "reports.log"
    try:
        for stale in (destination, log):               # de una conversión anterior en la misma carpeta
            stale.unlink(missing_ok=True)
        shutil.copyfile(rdf, source)
    except OSError as exc:
        diagnostics.error("REPORTS-002", f"No se pudo copiar el .rdf para convertirlo. {explain_error(exc, rdf)}",
                          location=str(rdf))
        return None
    try:
        completed = subprocess.run(
            [str(tool), "stype=rdffile", f"source={source}", "dtype=rexfile", f"dest={destination}",
             "batch=yes", "overwrite=yes"],
            check=False,
            capture_output=True,
            text=True,
            errors="replace",
            timeout=RWCON60_TIMEOUT,
            cwd=str(work_dir),
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except subprocess.TimeoutExpired:
        diagnostics.error(
            "REPORTS-002",
            f"RWCON60 (Reports 6i) excedió el límite de {RWCON60_TIMEOUT} "
            "segundos al convertir el .rdf a .rex.",
            location=str(rdf),
            suggestion=_REX_BY_HAND,
        )
        return None
    except OSError as exc:
        diagnostics.error("REPORTS-002", f"No se pudo ejecutar RWCON60 (Reports 6i). {explain_error(exc)}",
                          location=str(rdf), suggestion=_REX_BY_HAND)
        return None
    finally:
        source.unlink(missing_ok=True)
    if not destination.is_file() or destination.stat().st_size == 0:
        try:
            detail = " ".join(log.read_text(encoding="cp1252", errors="replace").split())
        except OSError:
            detail = ""
        detail = detail or " ".join((completed.stderr or completed.stdout or "").split())
        detail = detail.replace(str(source), str(rdf))      # el usuario reconoce su .rdf, no la copia
        diagnostics.error(
            "REPORTS-002",
            f"RWCON60 (Reports 6i) terminó con código {completed.returncode} y no generó el .rex"
            + (f": {detail[-800:]}" if detail else "."),
            location=str(rdf),
            suggestion=_REX_BY_HAND,
        )
        return None
    return destination


_REX_BY_HAND = ("Abra el .rdf en Reports Builder 6i para comprobar que no esté dañado, conviértalo a .rex "
                "(Archivo > Administración > Convertir, destino REX) y elija ese .rex como reporte original.")


def _env_get(environment: dict[str, str], name: str) -> str | None:
    """Lee una variable como Windows: sus nombres no distinguen mayúsculas."""

    upper = name.upper()
    return next((value for key, value in environment.items() if key.upper() == upper), None)


def _env_set(environment: dict[str, str], name: str, value: str) -> None:
    """Escribe una variable sin dejar dos variantes de mayúsculas en las pruebas."""

    upper = name.upper()
    for key in [key for key in environment if key.upper() == upper and key != name]:
        del environment[key]
    environment[name] = value


def _expand_batch_value(value: str, environment: dict[str, str]) -> str:
    """Expande las referencias ``%VARIABLE%`` usadas por los .bat de Reports."""

    def replacement(match: re.Match[str]) -> str:
        return _env_get(environment, match.group(1)) or match.group(0)

    return re.sub(r"%([^%]+)%", replacement, value)


def _apply_batch_assignments(batch: Path, environment: dict[str, str]) -> dict[str, str]:
    """Aplica los ``set`` simples del lanzador de rwconverter a una copia del entorno."""

    result = dict(environment)
    try:
        lines = batch.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return result
    for line in lines:
        match = re.match(r'(?i)^\s*set\s+(?:"(?P<quoted>[^"=]+)=(?P<qvalue>.*)"|(?P<name>[^=\s]+)=(?P<value>.*))\s*$', line)
        if match is None:
            continue
        name = (match.group("quoted") or match.group("name")).strip()
        value = match.group("qvalue") if match.group("quoted") is not None else match.group("value")
        expanded = _expand_batch_value(value.strip(), result)
        if "$$" not in expanded:                       # plantilla genérica aún no configurada
            _env_set(result, name, expanded)
    return result


def _configured_rwconverter_batch(tool: Path) -> Path | None:
    """Encuentra el lanzador configurado de un Reports Tools Component.

    El ``bin/rwconverter.bat`` genérico de una instalación 12c contiene valores
    ``$$...$$`` y no sirve. El válido vive dentro del dominio y nombra tanto su
    ``DOMAIN_HOME`` como el componente (por ejemplo, ``reptools1``).
    """

    candidates: list[Path] = []
    configured = os.environ.get("RWCONVERTER_BATCH")
    if configured:
        candidates.append(Path(configured))
    domain_home = os.environ.get("REPORTS_DOMAIN_HOME") or os.environ.get("DOMAIN_HOME")
    if domain_home:
        candidates.append(Path(domain_home) / "reports" / "bin" / "rwconverter.bat")
    oracle_home = tool.resolve().parent.parent
    domains = oracle_home / "user_projects" / "domains"
    if domains.is_dir():
        candidates.extend(sorted(domains.glob("*/reports/bin/rwconverter.bat")))

    seen: set[str] = set()
    base = dict(os.environ)
    _env_set(base, "ORACLE_HOME", str(oracle_home))
    for candidate in candidates:
        key = str(candidate.resolve()).lower()
        if key in seen or not candidate.is_file():
            continue
        seen.add(key)
        configured_env = _apply_batch_assignments(candidate, base)
        domain = _env_get(configured_env, "DOMAIN_HOME")
        component = _env_get(configured_env, "COMPONENT_NAME")
        if domain and component and "$$" not in domain + component:
            reports_bat = Path(domain) / "reports" / "bin" / "reports.bat"
            if reports_bat.is_file():
                return candidate
    return None


def _capture_batch_environment(batch: Path, environment: dict[str, str]) -> dict[str, str]:
    """Ejecuta la inicialización oficial de Reports y recupera su entorno."""

    command = f'call "{batch}" >nul && set'
    completed = subprocess.run(
        command,
        shell=True,
        check=False,
        capture_output=True,
        text=True,
        errors="replace",
        timeout=30,
        env=environment,
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise OSError(f"{batch} terminó con código {completed.returncode}" + (f": {detail}" if detail else ""))
    result = dict(environment)
    for line in completed.stdout.splitlines():
        if "=" not in line:
            continue
        name, value = line.split("=", 1)
        if name:
            _env_set(result, name, value)
    return result


def _rwconverter_environment(tool: Path) -> tuple[dict[str, str], Path | None]:
    """Entorno de ejecución y lanzador de dominio del conversor encontrado."""

    environment = dict(os.environ)
    # Una instalación antigua puede funcionar sin dominio. En Reports 12c se
    # carga reports.bat y después se aplican las variables de su componente.
    batch = _configured_rwconverter_batch(tool)
    if batch is None:
        return environment, None
    launcher_environment = _apply_batch_assignments(batch, environment)
    domain_home = _env_get(launcher_environment, "DOMAIN_HOME")
    if not domain_home:
        raise OSError(f"{batch} no define DOMAIN_HOME")
    reports_bat = Path(domain_home) / "reports" / "bin" / "reports.bat"
    environment = _capture_batch_environment(reports_bat, launcher_environment)
    environment = _apply_batch_assignments(batch, environment)
    return environment, batch


def _conversion_failure(completed: subprocess.CompletedProcess[str]) -> str:
    detail = (completed.stderr or completed.stdout or "").strip()
    if len(detail) > 800:
        detail = detail[-800:]
    message = f"rwconverter terminó con código {completed.returncode} y no generó el XML"
    return message + (f": {detail}" if detail else ".")


def convert_rdf(rdf: Path, destination: Path, diagnostics: Diagnostics) -> Path | None:
    """Convierte un .rdf a XML con rwconverter (Reports Builder)."""

    tool = find_rwconverter()
    if tool is None:
        _missing_converter(diagnostics)
        return None
    try:
        environment, launcher = _rwconverter_environment(tool)
        completed = subprocess.run(
            [str(tool), f"source={rdf}", f"dest={destination}", "stype=rdffile", "dtype=xmlfile",
             "batch=yes", "overwrite=yes"],
            check=False,
            capture_output=True,
            text=True,
            errors="replace",
            timeout=RWCONVERTER_TIMEOUT,
            env=environment,
            cwd=str(tool.parent),
        )
    except subprocess.TimeoutExpired:
        diagnostics.error(
            "REPORTS-002",
            f"rwconverter excedió el límite de {RWCONVERTER_TIMEOUT} segundos al convertir el .rdf.",
            location=str(rdf),
            suggestion="Compruebe que exista un Reports Tools Component configurado o defina "
                       "RWCONVERTER_BATCH con la ruta de su rwconverter.bat de dominio.",
        )
        return None
    except OSError as exc:
        diagnostics.error(
            "REPORTS-002",
            f"No se pudo preparar o ejecutar rwconverter. {explain_error(exc)}",
            location=str(rdf),
            suggestion="Defina RWCONVERTER_BATCH con el rwconverter.bat configurado dentro del dominio de Reports.",
        )
        return None
    if not destination.is_file() or destination.stat().st_size == 0:
        context = f" (entorno cargado desde {launcher})" if launcher else ""
        diagnostics.error("REPORTS-002", _conversion_failure(completed) + context, location=str(rdf))
        return None
    return destination


_CONVERTED: dict[tuple[str, int, int], Path] = {}
# Conversiones de rwconverter: dentro de la instalación (proyectos/_temporal), no en %TEMP%,
# para que el usuario vea dónde quedan y pueda borrarlas desde la herramienta.
TEMP_DIR = Path(__file__).resolve().parents[2] / "proyectos" / "_temporal"
RWCONVERTER_DIR = TEMP_DIR / "rwconverter"
LEGACY_TEMP_PREFIX = "reports-xml-"     # versiones anteriores convertían en %TEMP%\reports-xml-*


def discard_conversion(path: Path | None) -> None:
    """Borra el XML temporal convertido de ``path`` (.rdf o .rex) una vez copiado al proyecto."""

    if path is None:
        return
    resolved = str(Path(path).resolve()).lower()
    for key in [key for key in _CONVERTED if key[0] == resolved]:
        folder = _CONVERTED.pop(key).parent
        if folder.parent == RWCONVERTER_DIR:
            shutil.rmtree(folder, ignore_errors=True)


def _convert(path: Path, target_dir: Path, diagnostics: Diagnostics) -> Path | None:
    """XML del Modelo de Datos de un .rdf o .rex, escrito en ``target_dir``."""

    from .reports_rex import rex_to_xml

    destination = target_dir / f"{path.stem}.xml"
    if path.suffix.lower() == ".rex":
        return rex_to_xml(path, destination, diagnostics)
    if find_rwconverter() is not None:                  # Reports 12c da el XML directamente
        return convert_rdf(path, destination, diagnostics)
    rwcon60 = find_rwcon60()
    if rwcon60 is None:
        _missing_converter(diagnostics)
        return None
    # Reports 6i no convierte a XML: .rdf -> .rex con RWCON60, y el .rex se lee como si lo hubieran elegido.
    rex = convert_rdf_6i(path, target_dir, diagnostics, rwcon60)
    return rex_to_xml(rex, destination, diagnostics) if rex is not None else None


def reports_xml(path: Path, diagnostics: Diagnostics, work_dir: Path | None = None) -> Path | None:
    """Ruta a un XML del Modelo de Datos: el mismo archivo si es .xml, o el convertido si es .rdf o .rex.

    El .rdf (con rwconverter de 12c, o con RWCON60 de 6i pasando por .rex) y el .rex se convierten
    en ``proyectos/_temporal/rwconverter/<nombre>-xxxx/`` (o en ``work_dir``); quien copie el XML
    al proyecto debe llamar a :func:`discard_conversion`.
    """

    path = Path(path)
    if path.suffix.lower() == ".xml":
        return path if path.is_file() else None
    if path.suffix.lower() not in (".rdf", ".rex"):
        diagnostics.error("REPORTS-003", "El reporte de Oracle debe ser un .rdf, un .rex o un .xml.",
                          location=str(path))
        return None
    if not path.is_file():
        diagnostics.error("REPORTS-003", "No existe el archivo del reporte de Oracle.", location=str(path))
        return None
    # rwconverter tarda varios segundos: se reutiliza la conversión del mismo archivo sin cambios.
    stat = path.stat()
    key = (str(path.resolve()).lower(), stat.st_mtime_ns, stat.st_size)
    cached = _CONVERTED.get(key)
    if cached is not None and cached.is_file():
        return cached
    try:
        RWCONVERTER_DIR.mkdir(parents=True, exist_ok=True)
        target_dir = Path(work_dir) if work_dir else Path(tempfile.mkdtemp(prefix=f"{path.stem}-", dir=RWCONVERTER_DIR))
    except OSError as exc:
        diagnostics.error("REPORTS-002", f"No se pudo crear la carpeta temporal de la conversión: {exc}",
                          location=str(RWCONVERTER_DIR))
        return None
    converted = _convert(path, target_dir, diagnostics)
    if converted is not None:
        _CONVERTED[key] = converted
    elif not work_dir:
        shutil.rmtree(target_dir, ignore_errors=True)
    return converted


# ------------------------------------------------------------------ lectura
# Atributos del XML de Reports que nombran objetos (consultas, columnas, grupos, funciones).
IDENTIFIER_ATTRIBUTES = {"name", "source", "parentGroup", "parentColumn", "childQuery", "childColumn",
                         "formatTrigger", "plsqlFilter", "parentObjectName", "reset"}


def ascii_name(name: str) -> str:
    """Nombre interno sin tildes ni eñes: DEMOSTRACIÓN -> DEMOSTRACION.

    Oracle Reports admite letras acentuadas en sus nombres, pero el package PL/SQL
    generado, los archivos q_<consulta>.sql y los marcadores del Word usan
    identificadores ASCII. El nombre original sigue siendo válido en el Word.
    """

    return unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode("ascii")


def ascii_identifiers(code: str) -> str:
    """Quita tildes de los identificadores de un PL/SQL, sin tocar textos ni comentarios."""

    if code.isascii():
        return code
    out: list[str] = []
    i, n = 0, len(code)
    while i < n:
        ch = code[i]
        if ch == "'":                                   # literal: se copia tal cual
            j = i + 1
            while j < n:
                if code[j] == "'" and j + 1 < n and code[j + 1] == "'":
                    j += 2
                    continue
                if code[j] == "'":
                    break
                j += 1
            out.append(code[i:j + 1]); i = j + 1
        elif code.startswith("--", i):
            j = code.find("\n", i)
            j = n if j < 0 else j
            out.append(code[i:j]); i = j
        elif code.startswith("/*", i):
            j = code.find("*/", i + 2)
            j = n if j < 0 else j + 2
            out.append(code[i:j]); i = j
        elif ch == '"':                                 # identificador entre comillas: se respeta
            j = code.find('"', i + 1)
            j = n if j < 0 else j + 1
            out.append(code[i:j]); i = j
        else:
            out.append(ascii_name(ch) if not ch.isascii() and ch.isalpha() else ch)
            i += 1
    return "".join(out)


def _ascii_model_xml(root: ET.Element) -> None:
    """Normaliza a ASCII los nombres de objetos y el código PL/SQL del XML de Reports."""

    for element in root.iter():
        for attribute in IDENTIFIER_ATTRIBUTES & set(element.attrib):
            value = element.attrib[attribute]
            if not value.isascii():
                element.attrib[attribute] = ascii_name(value)
        if element.tag == "textSource" and element.text and not element.text.isascii():
            element.text = ascii_identifiers(element.text)


_DISPLAY_INVERSE = {">": "<=", ">=": "<", "<": ">=", "<=": ">", "=": "<>", "<>": "="}


def _display_condition(code: str) -> tuple[str, str, float] | None:
    """(columna, operador, valor) de un disparador de formato que solo compara un número."""

    match = re.fullmatch(
        r"(?is)\s*function\s+\w+\s+return\s+boolean\s+is\s+begin\s+"
        r"if\s*\(?\s*(?:nvl\s*\(\s*:(?P<n1>[A-Za-z][A-Za-z0-9_$#]*)\s*,\s*0\s*\)|:(?P<n2>[A-Za-z][A-Za-z0-9_$#]*))"
        r"\s*(?P<op>>=|<=|<>|!=|=|>|<)\s*(?P<v>-?\d+(?:\.\d+)?)\s*\)?\s*then\s+"
        r"return\s*\(?\s*(?P<a>true|false)\s*\)?\s*;\s*else\s+"
        r"return\s*\(?\s*(?P<b>true|false)\s*\)?\s*;\s*end\s+if\s*;\s*"
        r"(?:return\s*\(?\s*null\s*\)?\s*;\s*)?end\s*;?\s*",
        code or "",
    )
    if match is None or match.group("a").lower() == match.group("b").lower():
        return None
    op = "<>" if match.group("op") == "!=" else match.group("op")
    if match.group("a").lower() == "false":
        op = _DISPLAY_INVERSE[op]
    value = float(match.group("v"))
    return (match.group("n1") or match.group("n2")).upper(), op, int(value) if value.is_integer() else value


def _ident(name: str | None) -> str | None:
    if not name:
        return None
    value = name.strip().upper()
    return value if IDENT.fullmatch(value) else None


def _datatype(value: str | None) -> str:
    value = (value or "").lower()
    if "number" in value or value in {"integer", "float"}:
        return "N"
    if "date" in value:
        return "D"
    return "T"


def _report_mask(mask: str | None) -> str | None:
    """Máscara de Reports -> máscara TO_CHAR.

    Reports usa ``-`` al inicio para mostrar el signo solo en negativos. En
    ``TO_CHAR`` ese signo ya es implícito; conservar el guion produce una
    máscara inválida. El ``+`` de Reports sí necesita convertirse a ``S``
    para conservar el signo tanto en positivos como en negativos.
    """

    if not mask:
        return None
    if re.fullmatch(r"[+-]?[N90,.$]+", mask):
        sign, body = (mask[0], mask[1:]) if mask[0] in "+-" else ("", mask)
        converted = body.replace("N", "9")
        return f"S{converted}" if sign == "+" else converted
    if re.fullmatch(r"[A-Za-z0-9/:. \-]+", mask):
        return mask
    return None


FORMULA_ALIAS = "$F"


def _add_column(model: ReportsModel, column: ReportsColumn) -> None:
    """Registra una columna sin perder una fórmula homónima de un marcador de posición.

    Algunos .rdf exportados contienen una fórmula y un placeholder con el mismo
    nombre (por ejemplo ``tot_saldo1``). El valor público es el del placeholder;
    la fórmula solo interesa por su efecto (``SELECT ... INTO :OTRO``), así que
    conserva su código bajo un alias interno ``NOMBRE$F``.
    """

    previous = model.columns.get(column.name)
    kinds = {column.kind, previous.kind} if previous is not None else set()
    if kinds == {"formula", "placeholder"}:
        formula, holder = (column, previous) if column.kind == "formula" else (previous, column)
        formula = replace(formula, name=formula.name + FORMULA_ALIAS)
        model.columns[formula.name] = formula
        model.columns[holder.name] = holder
        return
    model.columns[column.name] = column


def load_reports_model(xml_path: Path, diagnostics: Diagnostics) -> ReportsModel | None:
    try:
        root = ET.parse(xml_path).getroot()
    except (OSError, ET.ParseError) as exc:
        diagnostics.error("REPORTS-004", f"No se pudo leer el XML de Reports. {explain_error(exc, xml_path)}", location=str(xml_path))
        return None
    if root.tag != "report" or root.find("data") is None:
        diagnostics.error("REPORTS-004", "El XML no es un reporte de Oracle Reports.", location=str(xml_path))
        return None

    _ascii_model_xml(root)
    model = ReportsModel(root.get("name") or Path(xml_path).stem)
    functions = {
        (fn.get("name") or "").lower(): (fn.findtext("textSource") or "").strip()
        for fn in root.iter("function")
    }
    model.program_units = dict(functions)
    data = root.find("data")
    for source in data.findall("dataSource"):
        query = _ident(source.get("name"))
        if query is None:
            diagnostics.warning("REPORTS-005", f"Consulta con nombre no utilizable: {source.get('name')!r}.")
            continue
        items = []
        for group in source.iter("group"):
            group_name = group.get("name")
            model.groups[(group_name or "").upper()] = [
                _ident(child.get("name")) for child in group if child.tag == "dataItem" and _ident(child.get("name"))
            ]
            for child in group:
                name = _ident(child.get("name"))
                if child.tag == "dataItem":
                    # La posición se conserva aunque el nombre no sea utilizable (por ejemplo
                    # con «ñ»): el motor nombra las columnas por posición en el SELECT.
                    descriptor = child.find("dataDescriptor")
                    order = int(descriptor.get("order")) if descriptor is not None and descriptor.get("order") else 0
                    items.append((order, name))
                if name is None:
                    continue
                if child.tag == "dataItem":
                    descriptor = child.find("dataDescriptor")
                    kind = child.get("oracleDatatype") or (descriptor.get("oracleDatatype") if descriptor is not None else None)
                    model.columns[name] = ReportsColumn(name, query, group_name, "column", datatype=_datatype(kind))
                elif child.tag == "formula":
                    code = functions.get((child.get("source") or "").lower())
                    _add_column(model, ReportsColumn(name, query, group_name, "formula", formula_code=code,
                                                     datatype=_datatype(child.get("datatype")),
                                                     unit=(child.get("source") or "").lower() or None))
                elif child.tag == "placeholder":
                    _add_column(model, ReportsColumn(name, query, group_name, "placeholder",
                                                     datatype=_datatype(child.get("datatype"))))
                elif child.tag == "summary":
                    model.columns[name] = ReportsColumn(
                        name, query, group_name, "summary", datatype="N",
                        source=_ident(child.get("source")), function=(child.get("function") or "").lower() or None,
                        reset=(child.get("reset") or "report").upper())
        groups = list(source.iter("group"))
        model.group_order[query] = [(group.get("name") or "").upper() for group in groups]
        for group in groups[:-1]:
            for child in group:
                order = (child.get("breakOrder") or "ascending").lower()
                name = _ident(child.get("name"))
                if child.tag == "dataItem" and name and order in {"ascending", "descending"}:
                    model.break_order.setdefault(query, []).append((name, order == "descending"))
        model.queries[query] = {
            "name": source.get("name"),
            "sql": (source.findtext("select") or "").strip(),
            "columns": [name for _order, name in sorted(items)],
        }
    # Resúmenes y fórmulas a nivel de reporte: pertenecen a la consulta de su columna origen.
    for child in data:
        name = _ident(child.get("name"))
        if name is None or child.tag not in {"summary", "formula", "placeholder"}:
            continue
        summed = _ident(child.get("source")) if child.tag == "summary" else None
        owner = model.columns.get(summed or "")
        query = owner.query if owner else next(iter(model.queries), "REPORTE")
        _add_column(model, ReportsColumn(
            name, query, None, child.tag, source=summed,
            function=(child.get("function") or "").lower() or None,
            formula_code=functions.get((child.get("source") or "").lower()) if child.tag == "formula" else None,
            datatype="N" if child.tag == "summary" else _datatype(child.get("datatype")),
            unit=(child.get("source") or "").lower() or None if child.tag == "formula" else None,
            reset=(child.get("reset") or "report").upper() if child.tag == "summary" else None))
    for parameter in data.findall("userParameter"):
        name = _ident(parameter.get("name"))
        if name:
            model.parameters[name] = {"datatype": parameter.get("datatype") or "character",
                                      "initial": parameter.get("initialValue")}
    for parameter in data.findall("systemParameter"):
        name = _ident(parameter.get("name"))
        if name and name not in model.parameters:
            model.parameters[name] = {"datatype": "character", "initial": parameter.get("initialValue"),
                                      "system": True}
    for link in data.findall("link"):
        model.links.append({key: link.get(key) for key in ("parentGroup", "parentColumn", "childQuery", "childColumn",
                                                            "condition", "sqlClause")})
    for item in root.iter():
        if item.tag in {"dataItem", "summary", "formula", "placeholder"} and item.get("valueIfNull") is not None:
            name = _ident(item.get("name"))
            if name:
                model.null_values[name] = item.get("valueIfNull")
    parents = {child: parent for parent in root.iter() for child in parent}
    for item in root.iter("field"):
        name, source = _ident(item.get("name")), _ident(item.get("source"))
        if name and source:
            model.fields[name] = (source, _report_mask(item.get("formatMask")))
            general = item.find("generalLayout")
            if (general.get("verticalElasticity") if general is not None else None) in (None, "fixed"):
                model.fixed_fields.add(name)
            node = item
            while node is not None and node.tag != "repeatingFrame":
                advanced = node.find("advancedLayout")
                if advanced is not None and advanced.get("printObjectOnPage") == "allPage":
                    model.repeat_fields.add(name)
                    break
                node = parents.get(node)
    for item in root.iter():
        if item.tag not in ("field", "text"):
            continue
        layout = item.find("advancedLayout")
        trigger_name = (layout.get("formatTrigger") or "").lower() if layout is not None else ""
        name = _ident(item.get("name"))
        if not trigger_name or name is None or not functions.get(trigger_name):
            continue
        text = (" ".join("".join(part.text or "" for part in item.iter("string")).split())
                if item.tag == "text" else None)
        model.object_triggers[name] = {"kind": item.tag, "source": _ident(item.get("source")),
                                       "text": text or None, "code": functions[trigger_name]}
    for frame in root.iter("repeatingFrame"):
        group_name = (frame.get("source") or "").upper()
        layout = frame.find("advancedLayout")
        trigger_name = (layout.get("formatTrigger") or "").lower() if layout is not None else ""
        code = functions.get(trigger_name, "")
        if code and group_name:
            model.frame_triggers[group_name] = code
            model.frame_names[group_name] = frame.get("name") or group_name
        # Disparador de formato que oculta el marco según un valor numérico:
        #   if [nvl(]:X[,0)] OP número then return (TRUE); else return (FALSE); end if; [RETURN NULL;]
        # (también con TRUE/FALSE invertidos). Solo se convierte esta forma inequívoca.
        trigger = _display_condition(code)
        if trigger is None:
            continue
        name, op, value = trigger
        target = model.columns.get(name)
        query = next((q for q, order in model.group_order.items() if group_name in order), None)
        if target is None or query is None:
            continue
        order = model.group_order[query]
        position = order.index(group_name)
        # Clave del grupo en la tabla aplanada: sus columnas y las de sus grupos padres.
        keys = [key for group in order[:position + 1] for key in model.groups.get(group, [])]
        if target.kind == "summary":
            source = model.columns.get(target.source or "")
            if (target.function == "sum" and target.group and target.group.upper() == group_name
                    and target.reset == group_name and source is not None and source.datatype == "N"
                    and source.query == target.query == query and keys):
                model.group_visibility.setdefault(query, []).append({
                    "g": keys, "s": source.name, "op": op, "v": value,
                    "summary": target.name, "frame": frame.get("name")})
        elif (target.kind == "column" and target.query == query and target.datatype == "N"
              and position == len(order) - 1 and op == "<>" and value == 0):
            # Marco de las filas: la fila no se imprime si el valor es 0 (los totales no cambian).
            model.row_display.setdefault(query, []).append([target.name])
    for data_source in data.findall("dataSource"):
        query = _ident(data_source.get("name"))
        if query is None:
            continue
        for group in data_source.iter("group"):
            group_name = (group.get("name") or "").upper()
            filter_node = group.find("filter")
            trigger_name = (filter_node.get("plsqlFilter") or "").lower() if filter_node is not None else ""
            inferred_trigger = False
            if not trigger_name and IDENT.fullmatch(group_name):
                # Algunos RDF conservan la unidad G_xGroupFilter pero pierden el
                # enlace <filter plsqlFilter="...">. Solo se recupera la
                # convención inequívoca del propio grupo; no se buscan funciones
                # parecidas ni se conectan filtros de otros grupos.
                conventional_name = f"{group_name.lower()}groupfilter"
                if conventional_name in functions:
                    trigger_name = conventional_name
                    inferred_trigger = True
            code = functions.get(trigger_name, "")
            if code:
                model.group_filters[group_name] = code
            match = re.fullmatch(
                r"(?is)\s*function\s+(?P<function>\w+)\s+return\s+boolean\s+is\s+begin\s+"
                r"if\s+trunc\s*\(\s*:(?P<column>[A-Za-z][A-Za-z0-9_$#]*)\s*\)\s*>\s*0\s+then\s+"
                r"return\s*\(?\s*true\s*\)?\s*;\s+else\s+"
                r"return\s*\(?\s*false\s*\)?\s*;\s+end\s+if\s*;\s*end\s*;\s*",
                code,
            )
            if inferred_trigger and match is not None \
                    and match.group("function").upper() != f"{group_name}GROUPFILTER":
                match = None
            column = model.columns.get(match.group("column").upper()) if match else None
            if column is not None and column.kind == "formula" and column.group \
                    and column.group.upper() == group_name and column.query == query and column.datatype == "N":
                model.row_visibility.setdefault(query, []).append(
                    {"s": column.name, "op": ">", "v": 0, "trunc": True, "group": group_name})
    model.title = _margin_title(root)
    return model


def _margin_title(root: ET.Element) -> str | None:
    """Título del reporte: el texto del margen con varias palabras, preferido si está en negrita o subrayado."""

    candidates: list[tuple[int, int, str]] = []
    for margin in root.iter("margin"):
        for order, text in enumerate(margin.iter("text")):
            value = " ".join("".join(text.itertext()).split())
            if len(value.split()) < 3 or len(value) > 255:
                continue
            font = text.find(".//font")
            emphasis = sum(font is not None and font.get(key) == "yes" for key in ("bold", "underline"))
            candidates.append((-emphasis, order, value))
    return min(candidates)[2] if candidates else None
