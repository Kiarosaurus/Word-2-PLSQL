"""Registro único de los códigos de diagnóstico.

Cada código tiene **una idea** (``title``), **qué hacer** por defecto (``action``) y dónde se
explica (la sección de la Guía para IA o del Manual de uso de su familia). Los emisores siguen
pasando el mensaje con los datos concretos; si no traen una sugerencia propia, ``Diagnostics``
agrega la acción de este registro. El comando ``diagnostico CODIGO`` sale de aquí.

Una prueba falla si el código emite un código que no está en el registro.
"""

from __future__ import annotations

from dataclasses import dataclass
import re


@dataclass(frozen=True)
class Family:
    prefix: str
    title: str
    action: str | None
    section: str | None


@dataclass(frozen=True)
class CodeInfo:
    code: str
    title: str
    action: str | None
    section: str | None
    family: Family

    def to_dict(self) -> dict[str, str | None]:
        return {"code": self.code, "title": self.title, "action": self.action, "section": self.section,
                "family": self.family.title}


_JSON = "Corrija esa propiedad en el .report.json (el mensaje dice cuál y qué valor admite)."
_WORD_AGAIN = ("Abra el Word, guárdelo de nuevo como «Documento de Word (.docx)» (Archivo › Guardar como) "
               "y vuelva a validar.")

# Dónde se explica cada familia (títulos de docs/Guia_IA.md y docs/Manual_de_uso.md).
_SEC_WORD = "Guía para IA › Contrato práctico de la plantilla Word"
_SEC_SPECIAL = "Guía para IA › Casos especiales"
_SEC_PROJECT = "Guía para IA › Archivos del proyecto"
_SEC_REPORTS = "Guía para IA › Migración desde Oracle Reports"
_SEC_SQL = "Guía para IA › SQL que acompaña al Word"
_SEC_FILES = "Manual de uso › 03 · Carga el Word y abre el proyecto"
_SEC_CALC = "Guía para IA › Cálculos: columnas calculadas, datos del reporte y totales"
_SEC_NAMES = "Guía para IA › Nombres del SQL y de Reports en el Word"

# Del prefijo más largo al más corto: LAYOUT-TOKEN antes que LAYOUT.
FAMILIES: tuple[Family, ...] = (
    Family("LAYOUT-TOKEN", "Marcadores del Word",
           "Corrija el marcador en el Word; la pestaña Insertar de la ventana los escribe bien.", _SEC_WORD),
    Family("LAYOUT-PROJECT", "Proyecto (.report.json)", _JSON, _SEC_PROJECT),
    Family("LAYOUT-CALC", "Cálculos del proyecto",
           "Corrija el cálculo en la pestaña SQL (archivo generado/calculos/…) o en «+ Cálculo».", _SEC_CALC),
    Family("LAYOUT-NAMES", "Nombres del SQL y de Reports",
           "Corrija sql_names en el .report.json o vuelva a usar Word › Ver nombres del SQL.", _SEC_NAMES),
    Family("LAYOUT-REPORTS", "Código y modelo de Oracle Reports", None, _SEC_REPORTS),
    Family("LAYOUT-DBLINK", "Esquemas y DB links", None, _SEC_REPORTS),
    Family("LAYOUT-TABLE", "Tablas del Word", None, _SEC_WORD),
    Family("LAYOUT-INFER", "Lo que una tabla dedujo sin marca", "Agregue la marca propuesta (o use --corregir).",
           _SEC_WORD),
    Family("LAYOUT-KEEP", "Bloques en una sola hoja (KEEP)", None, _SEC_WORD),
    Family("LAYOUT-SHOWIF", "Qué se muestra y qué se oculta", None, _SEC_WORD),
    Family("LAYOUT-ROW-IF", "Filas condicionales (SHOW_IF_PARAM)", None, _SEC_WORD),
    Family("LAYOUT-SIDE", "Tablas lado a lado (COLUMNS)", None, _SEC_SPECIAL),
    Family("LAYOUT-IMAGE", "Imágenes", None, _SEC_SPECIAL),
    Family("LAYOUT-BORDER", "Bordes", None, _SEC_SPECIAL),
    Family("LAYOUT-STYLE", "Fuentes y formato", None, _SEC_WORD),
    Family("LAYOUT-STRUCT", "Estructura del Word (contenido)", None, _SEC_WORD),
    Family("DOCX-STRUCT", "Estructura del Word", None, _SEC_WORD),
    Family("DOCX-STYLE", "Formato del Word", None, _SEC_WORD),
    Family("SQL-REV", "Revisión del SQL", None, _SEC_SQL),
    Family("SQL", "Consulta SQL", "Corrija la consulta en su archivo .sql (pestaña SQL de la ventana).", _SEC_SQL),
    Family("PROJECT", "Archivo de proyecto (.report.json)", _JSON, _SEC_PROJECT),
    Family("OOXML", "Contenido no admitido en el Word", _WORD_AGAIN, _SEC_WORD),
    Family("ZIP", "Archivo .docx dañado o inseguro", _WORD_AGAIN, _SEC_WORD),
    Family("FILE", "Archivos de entrada", None, _SEC_FILES),
    Family("IO", "Lectura y escritura de archivos",
           "Cierre el Word y cualquier programa que tenga abierto el archivo, y repita.", _SEC_FILES),
    Family("GUIDE", "Crear o volver a cargar un proyecto", None, _SEC_FILES),
    Family("REPORTS", "Lectura del .rdf, .rex o .xml de Oracle Reports", None, _SEC_REPORTS),
)

_CODE = re.compile(r"[A-Z]+(?:-[A-Z]+)*-\d{3}")


def _family(code: str) -> Family:
    prefix = code.rsplit("-", 1)[0]
    for family in FAMILIES:
        if prefix == family.prefix:
            return family
    raise KeyError(f"{code}: familia desconocida")


# (código, qué significa, qué hacer o None para la acción de la familia, sección o None para la de la familia)
_ENTRIES: tuple[tuple[str, str, str | None, str | None], ...] = (
    # ---------------------------------------------------------------- Word
    ("DOCX-STRUCT-001", "Word no pudo abrir la plantilla.", _WORD_AGAIN, None),
    ("DOCX-STRUCT-002", "La plantilla no tiene una sola sección de Word o le faltan sus propiedades.",
     "Quite los saltos de sección (Disposición › Saltos) para que quede una sola sección.", None),
    ("DOCX-STRUCT-003", "Encabezado o pie distinto en la primera página.",
     "Desmarque «Primera página diferente» en Encabezado y pie de página.", None),
    ("DOCX-STYLE-010", "Falta el tamaño de página o está fuera de 10 a 1000 mm.",
     "Revise Disposición › Tamaño en Word.", None),
    ("DOCX-STYLE-011", "Tamaño de fuente o márgenes fuera de lo admitido.", None, None),
    # ---------------------------------------------------------------- generación
    ("FILE-001", "La plantilla no es un .docx.", "Guárdela como «Documento de Word (.docx)».", None),
    ("FILE-002", "No existe la plantilla .docx.",
     "Revise «template» en el .report.json o vuelva a poner el Word en la carpeta.", None),
    ("FILE-003", "No se pudo leer la plantilla.", "Cierre el Word si lo tiene abierto con bloqueo y repita.", None),
    ("FILE-020", "No se pudo leer el archivo de la consulta SQL.", None, None),
    ("GUIDE-002", "Ya existe un proyecto con ese nombre.",
     "Confirme en la ventana («Volver a cargar el Word») o use --replace.", None),
    ("IO-001", "La ruta de salida existe con otro tipo (archivo en lugar de carpeta, o al revés).",
     "Elija otra ruta de salida.", None),
    ("IO-002", "No se pudieron escribir los archivos generados.", None, None),
    ("IO-003", "La salida sobrescribiría el SQL o el proyecto.", "Elija otra carpeta de salida.", None),
    ("IO-010", "No se pudo preparar o actualizar la carpeta del proyecto.", None, None),
    ("IO-011", "Falta el Word del proyecto o no se pudo leer.",
     "Ponga el Word en la carpeta del proyecto con el nombre que indica «template».", None),
    ("IO-012", "No se guardó la versión base del SQL migrado.", None, None),
    # ---------------------------------------------------------------- layout: bordes, links, imágenes
    ("LAYOUT-BORDER-001", "Estilo de borde no admitido; se imprime continuo.", None, None),
    ("LAYOUT-BORDER-002", "Color de borde inválido; se imprime negro.", None, None),
    ("LAYOUT-BORDER-003", "Un borde ajustado en la Vista previa ya no encuentra su celda del Word: no se aplica.",
     "Elija de nuevo el borde en la Vista previa, modo «Bordes».", None),
    ("LAYOUT-BORDER-004", "Ajuste de bordes inválido en el .report.json: no se aplica.",
     "Vuelva a elegir el borde en la Vista previa, modo «Bordes».", None),
    ("LAYOUT-DBLINK-001", "Una tabla se usa sin DB link mientras el resto del reporte usa uno.",
     "Asígnele el DB link en la pestaña Proyecto › Tablas y funciones, o agréguela a los objetos locales "
     "si es local a propósito.", None),
    ("LAYOUT-DBLINK-002", "Una función se usa sin DB link mientras el resto del reporte usa uno.",
     "Asígnele el DB link, o agréguela a local_objects si es local a propósito.", None),
    ("LAYOUT-DBLINK-003", "Una llamada SRW tiene DB link.",
     "Quite el @… en generado/codigo_reports: SRW es de Oracle Reports y el compilador lo convierte.", None),
    ("LAYOUT-IMAGE-001", "Imagen no admitida.", None, None),
    ("LAYOUT-IMAGE-002", "El nombre de la imagen usa algo más que texto y marcadores FIELD o COLUMN.", None, None),
    ("LAYOUT-IMAGE-003", "Imagen anclada al párrafo de GROUP_BOTTOM.", None, None),
    ("LAYOUT-IMAGE-004", "Imagen en el espacio entre tablas laterales.", None, None),
    ("LAYOUT-IMAGE-005", "Imagen en un lugar que el modo layout no lee.", None, None),
    # ---------------------------------------------------------------- layout: KEEP
    ("LAYOUT-KEEP-001", "KEEP o KEEP_END en un lugar donde no se admite.", None, None),
    ("LAYOUT-KEEP-002", "KEEP y KEEP_END no forman pareja.",
     "Cada {{KEEP}} necesita su {{KEEP_END}} en la misma parte del documento.", None),
    ("LAYOUT-KEEP-003", "Un bloque KEEP contiene una tabla de datos.", None, None),
    ("LAYOUT-KEEP-004", "Bloque KEEP vacío.", "Quite el par {{KEEP}} … {{KEEP_END}} o ponga contenido dentro.", None),
    ("LAYOUT-KEEP-005", "Un bloque KEEP sigue después de REPORT_BOTTOM.", None, None),
    # ---------------------------------------------------------------- layout: proyecto
    ("LAYOUT-PROJECT-001", "Versión de esquema del .report.json no admitida.", None, None),
    ("LAYOUT-PROJECT-002", "Propiedad desconocida en el .report.json.",
     "Quítela o corrija su nombre (mire mayúsculas y guiones bajos).", None),
    ("LAYOUT-PROJECT-003", "report_id no es un identificador válido.", None, None),
    ("LAYOUT-PROJECT-004", "Falta el título o supera 255 bytes.", None, None),
    ("LAYOUT-PROJECT-005", "file_name con caracteres no admitidos.", None, None),
    ("LAYOUT-PROJECT-006", "package no es un identificador válido.", None, None),
    ("LAYOUT-PROJECT-007", "disposition no admitida.", None, None),
    ("LAYOUT-PROJECT-010", "'parameters' no es una lista.", None, None),
    ("LAYOUT-PROJECT-011", "Un parámetro no es un objeto.", None, None),
    ("LAYOUT-PROJECT-012", "Nombre de parámetro inválido.", None, None),
    ("LAYOUT-PROJECT-013", "Parámetro con un nombre reservado de APEX.", "Renómbrelo.", None),
    ("LAYOUT-PROJECT-014", "El Page Item de un parámetro no es válido.", "Use P<página>_NOMBRE o P0_NOMBRE.", None),
    ("LAYOUT-PROJECT-015", "Tipo de parámetro no admitido.", None, None),
    ("LAYOUT-PROJECT-016", "Parámetro DATE sin format_mask.", "Agregue \"format_mask\": \"DD/MM/YYYY\".", None),
    ("LAYOUT-PROJECT-017", "El valor por defecto de un parámetro no es del tipo correcto.", None, None),
    ("LAYOUT-PROJECT-020", "Faltan las consultas o 'queries' no es un objeto.", None, None),
    ("LAYOUT-PROJECT-021", "Nombre de consulta inválido.", None, None),
    ("LAYOUT-PROJECT-022", "Una consulta usa un bind que no está en 'parameters'.",
     "Declárelo en 'parameters' con su Page Item.", None),
    ("LAYOUT-PROJECT-030", "'constants' no es un objeto.", None, None),
    ("LAYOUT-PROJECT-031", "Nombre de constante inválido.", None, None),
    ("LAYOUT-PROJECT-032", "Constante con un nombre reservado o de parámetro.", "Renómbrela.", None),
    ("LAYOUT-PROJECT-040", "El Word usa una consulta que no está en 'queries'.",
     "«Agregar al proyecto lo que pide el Word» en la ventana, o el comando sincronizar.", None),
    ("LAYOUT-PROJECT-041", "Una consulta del proyecto no se usa en el Word.",
     "Quítela de 'queries' si ya no hace falta.", None),
    ("LAYOUT-PROJECT-042", "{{FIELD:NOMBRE}} no es un parámetro ni una constante.",
     "Si es un dato, use {{FIELD:CONSULTA.COLUMNA}}; si es texto fijo, «Agregar al proyecto lo que pide el "
     "Word» o sincronizar.", None),
    ("LAYOUT-PROJECT-050", "'visibility' mal declarada o sin modelo de Reports.", None, None),
    ("LAYOUT-PROJECT-051", "'visibility' usa una columna que no existe.", None, None),
    ("LAYOUT-PROJECT-052", "'visibility' nombra una consulta sin tabla de datos.", None, None),
    ("LAYOUT-PROJECT-053", "'show_empty_tables' no es una lista de consultas.", None, None),
    ("LAYOUT-PROJECT-054", "'show_empty_tables' nombra una consulta sin tabla de datos.", None, None),
    ("LAYOUT-PROJECT-060", "'bottom_anchor' no es el texto de un párrafo.", None, None),
    ("LAYOUT-PROJECT-061", "'bottom_anchor' no identifica un único párrafo válido.", None, None),
    ("LAYOUT-PROJECT-062", "El bloque inferior tiene algo más que párrafos y tablas estáticas.", None, None),
    ("LAYOUT-PROJECT-063", "{{REPORT_BOTTOM}} aparece más de una vez.", "Deje uno solo.", None),
    ("LAYOUT-PROJECT-070", "'local_objects' no es una lista de nombres.", None, None),
    ("LAYOUT-PROJECT-071", "'explicit' no es true o false.", None, None),
    ("LAYOUT-PROJECT-072", "'reviewed_triggers' mal declarado.",
     "Use «Marcar revisado» en el detalle del aviso LAYOUT-REPORTS-020.", None),
    ("LAYOUT-INFER-001", "Una fila se interpretó como fila de grupo sin marca de grupo.", None, None),
    ("LAYOUT-INFER-002", "Unas filas se interpretaron como títulos que se repiten en cada hoja, sin marca.", None,
     None),
    ("LAYOUT-INFER-003", "Se aplicó la condición de un disparador de campo del RDF sin marca en el Word.",
     "Escriba el {{SHOW_IF_NONZERO:...}} que indica el mensaje al inicio del párrafo: así queda explícito.", None),
    ("LAYOUT-PROJECT-110", "La consulta sigue siendo el esqueleto que crea la carga del Word.",
     "Pegue el SELECT real y conserve como alias las columnas que usa el Word.", None),
    ("LAYOUT-PROJECT-111", "Una constante vale su propio nombre (el valor provisional).",
     "Escriba el texto real en 'constants'.", None),
    ("LAYOUT-PROJECT-112", "Una constante ya no se usa en el Word ni en el código de Reports.",
     "Bórrela de 'constants' en el .report.json.", None),
    # ---------------------------------------------------------------- layout: Reports
    ("LAYOUT-REPORTS-010", "Un marcador del Modelo de Datos de Reports quedó pendiente de revisar.", None, None),
    ("LAYOUT-REPORTS-011", "Código de Reports que no se pudo convertir.",
     "Corrija el archivo que indica el mensaje (generado/codigo_reports) y recompile.", None),
    ("LAYOUT-REPORTS-012", "Una fórmula, total o Data Link usa una consulta que no está en 'queries'.",
     "Vuelva a cargar el Word con el .rdf o agregue la consulta.", None),
    ("LAYOUT-REPORTS-013", "El código de Reports usa un parámetro no declarado.",
     "Declárelo en 'parameters' o en 'constants'.", None),
    ("LAYOUT-REPORTS-014", "Las fórmulas llaman a funciones de la base de datos.",
     "Verifique que existan en el parsing schema de APEX.", None),
    ("LAYOUT-REPORTS-015", "Una función de Reports choca con un nombre del package generado.", "Renómbrela.", None),
    ("LAYOUT-REPORTS-016", "Una función perdió su prefijo de paquete o esquema.",
     "Revise el override: al quitar solo el DB link debe conservarse el prefijo.", None),
    # ---------------------------------------------------------------- layout: cálculos del proyecto
    ("LAYOUT-CALC-001", "'calculated' o 'totals' no tiene la forma esperada.", _JSON, None),
    ("LAYOUT-CALC-002", "El nombre de un cálculo no es CONSULTA.NOMBRE.", _JSON, None),
    ("LAYOUT-CALC-003", "El tipo de una columna calculada no es NUMBER, VARCHAR2 ni DATE.", None, None),
    ("LAYOUT-CALC-004", "No se pudo leer el archivo de una columna calculada.", None, None),
    ("LAYOUT-CALC-005", "Un total con nombre pertenece a REPORTE.", "Use CONSULTA.NOMBRE para el total.", None),
    ("LAYOUT-CALC-006", "La función de un total no es SUM, COUNT, AVG, MIN ni MAX.", None, None),
    ("LAYOUT-CALC-007", "Un total que no es acumulado indica cuándo vuelve a cero.", None, None),
    ("LAYOUT-CALC-010", "Un cálculo pertenece a una consulta que no está en el proyecto.", None, None),
    ("LAYOUT-CALC-011", "El nombre de un cálculo ya se usa en el reporte.", "Cambie el nombre del cálculo.", None),
    ("LAYOUT-CALC-012", "El total no tiene una columna válida para acumular o para volver a cero.", None, None),
    ("LAYOUT-CALC-014", "El archivo de una columna calculada está vacío o no es una cuenta válida.", None, None),
    ("LAYOUT-CALC-015", "Un cálculo lee un nombre que el proyecto no tiene.", None, None),
    ("LAYOUT-CALC-016", "Un cálculo lee una columna que no está en su fila.", None, None),
    ("LAYOUT-CALC-017", "Un cálculo se lee a sí mismo o forma un ciclo con otros.", None, None),
    ("LAYOUT-CALC-018", "Una consulta se llama REPORTE, el nombre de los datos del reporte.",
     "Cambie el nombre de la consulta.", None),
    ("LAYOUT-CALC-019", "El Word usa un dato del reporte (REPORTE.NOMBRE) que no existe.",
     "Créelo con «+ Cálculo» o corrija el marcador.", None),
    ("LAYOUT-CALC-020", "Un cálculo no se usa en el Word ni en otro cálculo.", "Insértelo en el Word o quítelo.", None),
    ("LAYOUT-NAMES-001", "'sql_names' no es un objeto CONSULTA.NOMBRE -> nombre de Reports.", None, None),
    ("LAYOUT-NAMES-002", "Un nombre del SQL apunta a un dato que no está en el Modelo de Datos de Reports.", None, None),
    ("LAYOUT-NAMES-003", "Un nombre del SQL ya es una columna, un cálculo u otro nombre del reporte.",
     "Quítelo de sql_names o cámbiele el nombre.", None),
    ("LAYOUT-REPORTS-020", "Un disparador del RDF que oculta datos no se convirtió.",
     "Vea el detalle: referencias, reglas que ya aplica la tabla y opciones según el alcance.", None),
    ("LAYOUT-REPORTS-021", "Un disparador de campo o texto fijo del RDF no coincide con el Word.",
     "Vea el detalle: condición del RDF, lo que hace hoy el Word y cómo declararla con {{SHOW_IF_NONZERO}} o {{LABEL_IF}}.", None),
    ("LAYOUT-ROW-IF-001", "SHOW_IF_PARAM fuera de una fila estática del cuerpo.", None, None),
    ("LAYOUT-ROW-IF-002", "SHOW_IF_PARAM en un lugar no admitido o más de uno por fila.", None, None),
    ("LAYOUT-ROW-IF-003", "SHOW_IF_PARAM usa un parámetro que no es VARCHAR2 o no existe.", None, None),
    ("LAYOUT-SHOWIF-001", "SHOW_IF_NONZERO, HIDE_EMPTY o SHOW_EMPTY fuera de su lugar.",
     "SHOW_IF_NONZERO: fila de detalle, fila {{GROUP:...}}, párrafo del cuerpo o celda fija; HIDE_EMPTY y SHOW_EMPTY: "
     "fila {{GROUP:...}}.", None),
    ("LAYOUT-SHOWIF-002", "SHOW_IF_NONZERO sin columnas o con un nombre inválido.",
     "Use CONSULTA.COLUMNA separadas por comas (en una tabla de datos, de su consulta).", None),
    ("LAYOUT-SHOWIF-003", "SHOW_EMPTY mal ubicado o combinado.", None, None),
    ("LAYOUT-SIDE-001", "COLUMNS, TABLE o AFTER en un lugar no admitido.", None, None),
    ("LAYOUT-SIDE-002", "Columnas de Word inválidas o mezcladas con COLUMNS.", None, None),
    ("LAYOUT-STRUCT-001", "Estructura de Word no admitida.", None, None),
    ("LAYOUT-STRUCT-002", "La plantilla no tiene ninguna tabla de datos.", None, None),
    ("LAYOUT-STYLE-001", "Fuente no reconocida; se imprime como Helvetica.", None, None),
    # ---------------------------------------------------------------- layout: tablas
    ("LAYOUT-TABLE-001", "Tabla dentro de otra tabla.", "Saque la tabla interior de la celda.", None),
    ("LAYOUT-TABLE-002", "Las filas de una consulta no están juntas en la tabla.", None, None),
    ("LAYOUT-TABLE-004", "Celda combinada verticalmente mal formada.", None, None),
    ("LAYOUT-TABLE-005", "Una fila no ocupa todas las columnas de la tabla.", None, None),
    ("LAYOUT-TABLE-006", "Tabla flotante o tabla de datos en el encabezado o el pie.", None, None),
    ("LAYOUT-TABLE-007", "Cierres de grupo anidados mal combinados.", None, None),
    ("LAYOUT-TABLE-008", "Tabla de cierre GROUP_BOTTOM mal formada.", None, None),
    ("LAYOUT-TABLE-009", "Un marcador usa una consulta sin detalle en esta tabla.", None, None),
    ("LAYOUT-TABLE-010", "Fila de totales entre el detalle y el cierre del grupo: se imprime una vez, al final.",
     "Si es el total del reporte, muévala debajo de la fila {{GROUP_END_…}}; si es el subtotal de cada grupo, "
     "escriba en ella el marcador de cierre.", None),
    # ---------------------------------------------------------------- layout: marcadores
    ("LAYOUT-TOKEN-001", "Llaves de marcador sin cerrar.",
     "Escriba dos llaves a cada lado, sin espacios entre ellas: {{COLUMN:CONSULTA.COLUMNA}}.", None),
    ("LAYOUT-TOKEN-002", "Marcador mal escrito.", None, None),
    ("LAYOUT-TOKEN-003", "Marcador que solo va en el encabezado o el pie de Word.", None, None),
    ("LAYOUT-TOKEN-004", "El marcador debe indicar CONSULTA.COLUMNA.", None, None),
    ("LAYOUT-TOKEN-005", "Marcador en una fila donde no corresponde.", None, None),
    ("LAYOUT-TOKEN-006", "La columna no pertenece a la consulta de la tabla.", None, None),
    ("LAYOUT-TOKEN-007", "Marcador con formato mixto.",
     "Seleccione el marcador completo y dele un solo formato (Ctrl+Espacio).", None),
    ("LAYOUT-TOKEN-008", "Marcador sin completar ({{FIELD:}}, {{COLUMN:}}…).",
     "Escriba el nombre; con RDF puede usar {{AUTO:NOMBRE}}.", None),
    ("LAYOUT-TOKEN-009", "El nombre no existe en el Modelo de Datos de Reports.",
     "Corrija el nombre; el mensaje sugiere el más parecido.", None),
    ("LAYOUT-TOKEN-010", "AUTO no pudo decidir si es FIELD, COLUMN o SUM.",
     "Escriba FIELD, COLUMN o SUM en lugar de AUTO.", None),
    ("LAYOUT-TOKEN-011", "Marcador escrito con una sola llave.", "Escríbalo con dos llaves a cada lado.", None),
    # ---------------------------------------------------------------- OOXML y ZIP
    ("OOXML-001", "Elemento de Word no permitido.", None, None),
    ("OOXML-002", "DTD o entidades XML en el documento.", None, None),
    ("OOXML-003", "XML del documento dañado o con un tipo inesperado.", None, None),
    ("OOXML-004", "Relación externa (vínculo a otro archivo o sitio).", "Quite los vínculos e imágenes vinculadas.", None),
    ("OOXML-005", "El documento declara macros.", "Guárdelo como .docx sin macros.", None),
    ("OOXML-006", "Falta una parte obligatoria del documento.", None, None),
    ("OOXML-007", "La parte principal no es word/document.xml.", None, None),
    ("OOXML-020", "Ecuación o contenido alternativo no permitido.", "Quite la ecuación o el objeto.", None),
    ("ZIP-001", "El .docx es demasiado grande.", "Reduzca o quite imágenes.", None),
    ("ZIP-002", "El .docx tiene demasiadas partes.", None, None),
    ("ZIP-003", "El .docx contiene una ruta insegura.", None, None),
    ("ZIP-004", "El .docx contiene una parte duplicada.", None, None),
    ("ZIP-005", "El .docx contiene una parte cifrada.", "Quite la protección con contraseña.", None),
    ("ZIP-006", "Una parte del .docx es demasiado grande.", None, None),
    ("ZIP-007", "El .docx descomprimido es demasiado grande.", None, None),
    ("ZIP-008", "Relación de compresión inválida.", None, None),
    ("ZIP-009", "Posible bomba ZIP.", None, None),
    ("ZIP-010", "El archivo no es un .docx válido.", None, None),
    ("ZIP-011", "Método de compresión no admitido.", None, None),
    # ---------------------------------------------------------------- proyecto
    ("PROJECT-001", "No existe el archivo de proyecto.",
     "Indique la carpeta del proyecto, su .report.json o su Word.", None),
    ("PROJECT-002", "No se pudo leer el .report.json.",
     "Ciérrelo en otros programas, o corrija la coma o comilla que indica el mensaje.", None),
    ("PROJECT-003", "El .report.json no es un objeto JSON.", None, None),
    ("PROJECT-004", "Falta una propiedad obligatoria.", None, None),
    ("PROJECT-005", "Una ruta sale de la carpeta del proyecto.",
     "Mantenga la plantilla en ../<nombre>.docx y el SQL en generado\\.", None),
    ("PROJECT-006", "No existe un archivo que indica el proyecto.", None, None),
    ("PROJECT-110", "La consulta sigue siendo el esqueleto que crea la carga del Word.",
     "Pegue el SELECT real y conserve como alias las columnas que usa el Word.", None),
    # ---------------------------------------------------------------- Oracle Reports
    ("REPORTS-001", "No se encontró rwconverter.exe (Reports 12c) ni RWCON60.EXE (Reports 6i).",
     "Defina la variable RWCONVERTER o RWCON60, o convierta el .rdf en Reports Builder: a .xml en 12c, "
     "a .rex en 6i (Reports 6i no convierte a XML).", None),
    ("REPORTS-002", "rwconverter o RWCON60 no pudo convertir el .rdf.",
     "Convierta el .rdf en Reports Builder (a .xml en 12c, a .rex en 6i) y use ese archivo.", None),
    ("REPORTS-003", "El reporte de Oracle no existe o no es .rdf, .rex ni .xml.", None, None),
    ("REPORTS-004", "El XML no es un reporte de Oracle Reports o no se pudo leer.", None, None),
    ("REPORTS-005", "Una consulta del reporte no tiene un nombre utilizable.", None, None),
    ("REPORTS-006", "El .rex está dañado.",
     "Vuelva a convertir el .rdf a .rex con Reports 6i y no lo edite a mano; el mensaje indica la línea.", None),
    ("REPORTS-007", "El .rex usa un código de Reports 6i que el compilador no conoce.",
     "No se adivina: revise ese objeto en Reports Builder y complete a mano lo que quede pendiente.", None),
    # ---------------------------------------------------------------- SQL
    ("SQL-001", "La consulta está vacía.", None, None),
    ("SQL-002", "La consulta es demasiado larga.", None, None),
    ("SQL-003", "Texto entre comillas sin cerrar.", None, None),
    ("SQL-004", "Identificador entre comillas dobles sin cerrar.", None, None),
    ("SQL-005", "Comentario /* sin cerrar.", None, None),
    ("SQL-006", "La consulta no empieza con SELECT o WITH.",
     "Si hay un comentario inicial, revise que no haya un espacio no ASCII antes del SELECT.", None),
    ("SQL-007", "Punto y coma o varias sentencias.", "Deje un solo SELECT, sin ; al final.", None),
    ("SQL-008", "Literal q'[…]' mal cerrado.", None, None),
    ("SQL-009", "Carácter NUL en la consulta.", None, None),
    ("SQL-010", "Terminador / de SQL*Plus.", "Quite la / final.", None),
    ("SQL-011", "Bind con nombre inválido.", None, None),
    ("SQL-012", "Bind que no empieza con una letra.", None, None),
    ("SQL-013", "Sustitución &ITEM. de APEX.", "Reemplácela por un bind :NOMBRE mapeado.", None),
    ("SQL-014", "INTO o FOR UPDATE en la consulta.", None, None),
    ("SQL-015", "&NOMBRE. dentro de un literal o comentario se imprime tal cual.", None, None),
    ("SQL-REV-001", "Error de sintaxis que Oracle rechazaría.", "El mensaje señala la palabra o la coma que falta.", None),
    ("SQL-REV-002", "Coma de más antes de FROM, WHERE u otra cláusula.", "Quite la coma después de la última columna.", None),
    ("SQL-REV-003", "Paréntesis sin cerrar o de más.", "Revise que cada «(» tenga su «)».", None),
    ("SQL-REV-004", "Comilla sin cerrar o carácter no válido en SQL.", None, None),
    ("SQL-REV-005", "DB link pegado a una columna.",
     "El @DBLINK va después de la tabla en el FROM (ESQUEMA.TABLA@DBLINK alias).", None),
    ("SQL-REV-010", "El Word usa una columna que la consulta no devuelve.",
     "Corrija el nombre o agregue el alias (… AS COLUMNA); si el SQL es correcto, compile con --aceptar-sql "
     "o «Compilar de todos modos».", None),
    ("SQL-REV-011", "La consulta devuelve menos columnas de las que espera el reporte.",
     "Agregue las que faltan; si el SQL es correcto, --aceptar-sql o «Compilar de todos modos».", None),
    ("SQL-REV-012", "Una columna cambió de posición respecto del reporte original.",
     "Ordene el SELECT como el original si el reporte depende de la posición.", None),
    ("SQL-REV-020", "El Word agrupa, pero la consulta no tiene ORDER BY.",
     "Agregue ORDER BY con las columnas de los grupos, de afuera hacia adentro.", None),
    ("SQL-REV-021", "El ORDER BY no empieza por las columnas por las que agrupa el Word.",
     "Ponga primero en el ORDER BY las columnas de los grupos.", None),
)


def _build() -> dict[str, CodeInfo]:
    registry: dict[str, CodeInfo] = {}
    for code, title, action, section in _ENTRIES:
        if code in registry:
            raise ValueError(f"{code} está repetido en el registro")
        if not _CODE.fullmatch(code):
            raise ValueError(f"{code} no tiene la forma FAMILIA-NNN")
        family = _family(code)
        registry[code] = CodeInfo(code, title, action or family.action, section or family.section, family)
    return registry


CODES: dict[str, CodeInfo] = _build()


def lookup(code: str) -> CodeInfo | None:
    return CODES.get(str(code or "").strip().upper())


def default_action(code: str) -> str | None:
    info = CODES.get(code)
    return info.action if info else None


def search(text: str) -> list[CodeInfo]:
    """Códigos cuyo código o título contienen ``text`` (sin distinguir mayúsculas ni tildes)."""

    import unicodedata

    def plain(value: str) -> str:
        return "".join(c for c in unicodedata.normalize("NFD", value.casefold()) if unicodedata.category(c) != "Mn")

    wanted = plain(text)
    return [info for info in CODES.values() if wanted in plain(info.code) or wanted in plain(info.title)]


__all__ = ["CODES", "CodeInfo", "FAMILIES", "Family", "default_action", "lookup", "search"]
