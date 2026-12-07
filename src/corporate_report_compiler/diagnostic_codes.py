"""Registro único de los códigos de diagnóstico.

Cada código tiene **una idea** (``title``), **qué hacer** por defecto (``action``) y la sección del
manual que lo explica. Los emisores siguen pasando el mensaje con los datos concretos; si no traen
una sugerencia propia, ``Diagnostics`` agrega la acción de este registro. El catálogo de la
documentación (DIAGNOSTICOS.md) y el comando ``diagnostico CODIGO`` salen de aquí.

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

# Del prefijo más largo al más corto: LAYOUT-TOKEN antes que LAYOUT.
FAMILIES: tuple[Family, ...] = (
    Family("LAYOUT-TOKEN", "Marcadores del Word (modo layout)",
           "Corrija el marcador en el Word; la pestaña Insertar de la ventana los escribe bien.", "13.5"),
    Family("LAYOUT-PROJECT", "Proyecto en modo layout (.report.json)", _JSON, "13.2"),
    Family("LAYOUT-REPORTS", "Código y modelo de Oracle Reports", None, "13.4"),
    Family("LAYOUT-DBLINK", "Esquemas y DB links", None, "13.4"),
    Family("LAYOUT-TABLE", "Tablas del Word (modo layout)", None, "13.5.3"),
    Family("LAYOUT-INFER", "Lo que una tabla dedujo sin marca", "Agregue la marca propuesta (o use --corregir).",
           "13.5.3"),
    Family("LAYOUT-KEEP", "Bloques en una sola hoja (KEEP)", None, "13.5.6"),
    Family("LAYOUT-SHOWIF", "Qué se muestra y qué se oculta", None, "13.5.5"),
    Family("LAYOUT-ROW-IF", "Filas condicionales (ROW_IF)", None, "13.5.5"),
    Family("LAYOUT-SIDE", "Tablas lado a lado (COLUMNS)", None, "13.6"),
    Family("LAYOUT-IMAGE", "Imágenes", None, "13.9"),
    Family("LAYOUT-BORDER", "Bordes", None, "13.8"),
    Family("LAYOUT-STYLE", "Fuentes y formato (modo layout)", None, "13.1"),
    Family("LAYOUT-STRUCT", "Estructura del Word (modo layout)", None, "13.1"),
    Family("DOCX-STRUCT", "Estructura del Word (modo simple)", None, "4.1"),
    Family("DOCX-STYLE", "Formato del Word", None, "4.3"),
    Family("DOCX-TABLE", "Tabla del Word (modo simple)", None, "4.1"),
    Family("SQL-REV", "Revisión del SQL", None, "3.3.1"),
    Family("SQL", "Consulta SQL", "Corrija la consulta en su archivo .sql (pestaña SQL de la ventana).", "5"),
    Family("TOKEN", "Marcadores del Word (modo simple)", "Corrija el marcador en el Word.", "4.2"),
    Family("PROJECT", "Archivo de proyecto (.report.json)", _JSON, "6"),
    Family("OOXML", "Contenido no admitido en el Word", _WORD_AGAIN, "4.4"),
    Family("ZIP", "Archivo .docx dañado o inseguro", _WORD_AGAIN, "4.4"),
    Family("FILE", "Archivos de entrada", None, "7"),
    Family("IO", "Lectura y escritura de archivos",
           "Cierre el Word y cualquier programa que tenga abierto el archivo, y repita.", "7"),
    Family("EMIT", "Verificación de lo generado",
           "Es un error interno del compilador: repita con --debug y guarde la salida.", "7"),
    Family("GUIDE", "Crear o volver a cargar un proyecto", None, "7"),
    Family("REPORTS", "Lectura del .rdf o .xml de Oracle Reports", None, "13.4"),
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
    # ---------------------------------------------------------------- Word (modo simple)
    ("DOCX-STRUCT-001", "Word no pudo abrir la plantilla.", _WORD_AGAIN, None),
    ("DOCX-STRUCT-002", "La plantilla no tiene una sola sección de Word o le faltan sus propiedades.",
     "Quite los saltos de sección (Disposición › Saltos) para que quede una sola sección.", None),
    ("DOCX-STRUCT-003", "Encabezado o pie distinto en la primera página.",
     "Desmarque «Primera página diferente» en Encabezado y pie de página.", None),
    ("DOCX-STRUCT-004", "Encabezado o pie distinto en las páginas pares.",
     "Desmarque «Páginas pares e impares diferentes».", None),
    ("DOCX-STRUCT-005", "El encabezado de Word tiene contenido en el modo simple.",
     "Deje vacío el encabezado de Word y escriba el título en el párrafo anterior a la tabla.", None),
    ("DOCX-STRUCT-006", "El modo simple necesita exactamente una tabla principal.",
     "Deje una sola tabla, o use el modo layout para varias tablas.", "13"),
    ("DOCX-STRUCT-007", "Falta el párrafo de encabezado antes de la tabla, o hay más de uno.", None, None),
    ("DOCX-STRUCT-008", "Hay contenido después de la tabla en el modo simple.",
     "Quite ese contenido o use el modo layout.", "13"),
    ("DOCX-STRUCT-009", "El pie de página tiene más de un párrafo con contenido.", None, None),
    ("DOCX-STRUCT-010", "El encabezado supera 4000 bytes.", "Acorte el texto del encabezado.", None),
    ("DOCX-STRUCT-011", "El pie supera 4000 bytes.", "Acorte el texto del pie.", None),
    ("DOCX-STRUCT-012", "Estructura no admitida en el cuerpo, el encabezado o el pie.", None, None),
    ("DOCX-STYLE-001", "No se pudo saber la fuente del texto; se imprime con Helvetica.", None, None),
    ("DOCX-STYLE-002", "Fuente no compatible; se imprime con Helvetica.",
     "Use Arial, Helvetica, Times o Courier si quiere controlar cómo se ve.", None),
    ("DOCX-STYLE-003", "Un formato del Word no se puede reproducir y se ignora.", None, None),
    ("DOCX-STYLE-004", "Formato mixto en una zona que APEX imprime con un solo estilo.",
     "Aplique un solo formato a toda la zona.", None),
    ("DOCX-STYLE-005", "Estilos mixtos en una zona que APEX imprime con un solo estilo.",
     "Aplique un solo formato a toda la zona.", None),
    ("DOCX-STYLE-006", "Los fondos de la tabla no son uniformes.", None, None),
    ("DOCX-STYLE-010", "Falta el tamaño de página o está fuera de 10 a 1000 mm.",
     "Revise Disposición › Tamaño en Word.", None),
    ("DOCX-STYLE-011", "Tamaño de fuente o márgenes fuera de lo admitido.", None, None),
    ("DOCX-STYLE-012", "Relleno con un color de tema.", "Elija un color RGB en «Más colores…».", None),
    ("DOCX-STYLE-013", "Borde con un color de tema.", "Elija un color RGB en «Más colores…».", None),
    ("DOCX-STYLE-014", "Los bordes de la tabla no usan el mismo grosor y color.", None, None),
    ("DOCX-STYLE-015", "El modo simple imprime los bordes continuos.",
     "Si necesita bordes punteados o dobles, use el modo layout.", "13.8"),
    ("DOCX-TABLE-001", "La tabla del modo simple no tiene exactamente dos filas.",
     "Deje una fila de títulos y una fila con {{COLUMN:...}}.", None),
    ("DOCX-TABLE-002", "Las dos filas de la tabla no tienen la misma cantidad de celdas.", None, None),
    ("DOCX-TABLE-003", "Celdas combinadas en el modo simple.", "Separe las celdas o use el modo layout.", None),
    ("DOCX-TABLE-004", "La celda de datos tiene algo más que {{COLUMN:ALIAS}}.", None, None),
    ("DOCX-TABLE-005", "Tabla dentro de otra tabla.", "Saque la tabla interior.", None),
    ("DOCX-TABLE-006", "Una celda tiene más de un párrafo con contenido.", None, None),
    ("DOCX-TABLE-007", "El título de una columna no es texto literal.", None, None),
    ("DOCX-TABLE-008", "Una columna está repetida.", None, None),
    ("DOCX-TABLE-009", "El título de una columna supera 255 bytes.", None, None),
    ("DOCX-TABLE-010", "La tabla tiene más de 50 columnas.", None, None),
    ("DOCX-TABLE-011", "Un título de columna está vacío.", None, None),
    # ---------------------------------------------------------------- generación
    ("EMIT-001", "Un archivo generado quedó incompleto.", None, None),
    ("EMIT-002", "No se pudo verificar lo generado.", None, None),
    ("EMIT-003", "template.json no coincide con lo compilado.", None, None),
    ("EMIT-004", "validation.json no confirmó la compilación.", None, None),
    ("EMIT-005", "apex_process.sql no llama a DOWNLOAD_QUERY.", None, None),
    ("FILE-001", "La plantilla no es un .docx.", "Guárdela como «Documento de Word (.docx)».", None),
    ("FILE-002", "No existe la plantilla .docx.",
     "Revise «template» en el .report.json o vuelva a poner el Word en la carpeta.", None),
    ("FILE-003", "No se pudo leer la plantilla.", "Cierre el Word si lo tiene abierto con bloqueo y repita.", None),
    ("FILE-020", "No se pudo leer el archivo de la consulta SQL.", None, None),
    ("GUIDE-001", "El archivo ya existe y no se sobrescribe.", None, None),
    ("GUIDE-002", "Ya existe un proyecto con ese nombre.",
     "Confirme en la ventana («Volver a cargar el Word») o use --replace; antes se guarda una versión.", "11"),
    ("IO-001", "La ruta de salida existe con otro tipo (archivo en lugar de carpeta, o al revés).",
     "Elija otra ruta de salida.", None),
    ("IO-002", "No se pudieron escribir los archivos generados.", None, None),
    ("IO-003", "La salida sobrescribiría el SQL o el proyecto.", "Elija otra carpeta de salida.", "11"),
    ("IO-010", "No se pudo preparar o actualizar la carpeta del proyecto.", None, "11"),
    ("IO-011", "Falta el Word del proyecto o no se pudo leer.",
     "Ponga el Word en la carpeta del proyecto con el nombre que indica «template».", None),
    ("IO-012", "No se guardó la versión base del SQL migrado.", None, "3.3.1"),
    # ---------------------------------------------------------------- layout: bordes, links, imágenes
    ("LAYOUT-BORDER-001", "Estilo de borde no admitido; se imprime continuo.", None, None),
    ("LAYOUT-BORDER-002", "Color de borde inválido; se imprime negro.", None, None),
    ("LAYOUT-DBLINK-001", "Una tabla se usa sin DB link mientras el resto del reporte usa uno.",
     "Asígnele el DB link en la pestaña Proyecto › Tablas y funciones, o agréguela a los objetos locales "
     "si es local a propósito.", "11"),
    ("LAYOUT-DBLINK-002", "Una función se usa sin DB link mientras el resto del reporte usa uno.",
     "Asígnele el DB link, o agréguela a local_objects si es local a propósito.", "11"),
    ("LAYOUT-DBLINK-003", "Una llamada SRW tiene DB link.",
     "Quite el @… en generado/codigo_reports: SRW es de Oracle Reports y el compilador lo convierte.", "11"),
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
    ("LAYOUT-PROJECT-014", "El Page Item de un parámetro no es válido.", "Use P<página>_NOMBRE o P0_NOMBRE.", "9.1"),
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
     "«Agregar al proyecto lo que pide el Word» en la ventana, o el comando sincronizar.", "11"),
    ("LAYOUT-PROJECT-041", "Una consulta del proyecto no se usa en el Word.",
     "Quítela de 'queries' si ya no hace falta.", None),
    ("LAYOUT-PROJECT-042", "{{FIELD:NOMBRE}} no es un parámetro ni una constante.",
     "Si es un dato, use {{FIELD:CONSULTA.COLUMNA}}; si es texto fijo, «Agregar al proyecto lo que pide el "
     "Word» o sincronizar.", "11"),
    ("LAYOUT-PROJECT-050", "'visibility' mal declarada o sin modelo de Reports.", None, "13.5.5"),
    ("LAYOUT-PROJECT-051", "'visibility' usa una columna que no existe.", None, "13.5.5"),
    ("LAYOUT-PROJECT-052", "'visibility' nombra una consulta sin tabla de datos.", None, "13.5.5"),
    ("LAYOUT-PROJECT-053", "'show_empty_tables' no es una lista de consultas.", None, "13.5.5"),
    ("LAYOUT-PROJECT-054", "'show_empty_tables' nombra una consulta sin tabla de datos.", None, "13.5.5"),
    ("LAYOUT-PROJECT-060", "'bottom_anchor' no es el texto de un párrafo.", None, "13.5.6"),
    ("LAYOUT-PROJECT-061", "'bottom_anchor' no identifica un único párrafo válido.", None, "13.5.6"),
    ("LAYOUT-PROJECT-062", "El bloque inferior tiene algo más que párrafos y tablas estáticas.", None, "13.5.6"),
    ("LAYOUT-PROJECT-063", "{{REPORT_BOTTOM}} aparece más de una vez.", "Deje uno solo.", "13.5.6"),
    ("LAYOUT-PROJECT-070", "'local_objects' no es una lista de nombres.", None, None),
    ("LAYOUT-PROJECT-071", "'explicit' no es true o false.", None, "13.5.3"),
    ("LAYOUT-INFER-001", "Una fila se interpretó como fila de grupo sin marca de grupo.", None, None),
    ("LAYOUT-INFER-002", "Unas filas se interpretaron como títulos que se repiten en cada hoja, sin marca.", None,
     None),
    ("LAYOUT-PROJECT-110", "La consulta sigue siendo el esqueleto que crea la carga del Word.",
     "Pegue el SELECT real y conserve como alias las columnas que usa el Word.", "7"),
    ("LAYOUT-PROJECT-111", "Una constante vale su propio nombre (el valor provisional).",
     "Escriba el texto real en 'constants'.", "7"),
    ("LAYOUT-PROJECT-112", "Una constante ya no se usa en el Word ni en el código de Reports.",
     "Bórrela de 'constants' en el .report.json.", "7"),
    # ---------------------------------------------------------------- layout: Reports
    ("LAYOUT-REPORTS-010", "Un marcador del Modelo de Datos de Reports quedó pendiente de revisar.", None, None),
    ("LAYOUT-REPORTS-011", "Código de Reports que no se pudo convertir.",
     "Corrija el archivo que indica el mensaje (generado/codigo_reports) y recompile.", "11"),
    ("LAYOUT-REPORTS-012", "Una fórmula, total o Data Link usa una consulta que no está en 'queries'.",
     "Vuelva a cargar el Word con el .rdf o agregue la consulta.", "11"),
    ("LAYOUT-REPORTS-013", "El código de Reports usa un parámetro no declarado.",
     "Declárelo en 'parameters' o en 'constants'.", "11"),
    ("LAYOUT-REPORTS-014", "Las fórmulas llaman a funciones de la base de datos.",
     "Verifique que existan en el parsing schema de APEX.", "11"),
    ("LAYOUT-REPORTS-015", "Una función de Reports choca con un nombre del package generado.", "Renómbrela.", None),
    ("LAYOUT-REPORTS-016", "Una función perdió su prefijo de paquete o esquema.",
     "Revise el override: al quitar solo el DB link debe conservarse el prefijo.", "11"),
    ("LAYOUT-REPORTS-020", "Un disparador del RDF que oculta datos no se convirtió.",
     "Traslade la condición con {{SHOW_IF}}/{{HIDE_EMPTY}} o al SQL.", "11"),
    ("LAYOUT-ROW-IF-001", "ROW_IF fuera de una fila estática del cuerpo.", None, None),
    ("LAYOUT-ROW-IF-002", "ROW_IF en un lugar no admitido o más de uno por fila.", None, None),
    ("LAYOUT-ROW-IF-003", "ROW_IF usa un parámetro que no es VARCHAR2 o no existe.", None, None),
    ("LAYOUT-SHOWIF-001", "SHOW_IF, HIDE_EMPTY o SHOW_EMPTY fuera de su fila.",
     "Muévala a la fila de detalle (SHOW_IF) o a la fila {{GROUP:...}} del grupo.", "11"),
    ("LAYOUT-SHOWIF-002", "SHOW_IF sin columnas o con un nombre inválido.",
     "Use CONSULTA.COLUMNA de la consulta de la tabla, separadas por comas.", "11"),
    ("LAYOUT-SHOWIF-003", "SHOW_EMPTY mal ubicado o combinado.", None, "11"),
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
    ("LAYOUT-TABLE-007", "Cierres de grupo anidados mal combinados.", None, "13.5.3"),
    ("LAYOUT-TABLE-008", "Tabla de cierre GROUP_BOTTOM mal formada.", None, "13.5.3"),
    ("LAYOUT-TABLE-009", "Un marcador usa una consulta sin detalle en esta tabla.", None, None),
    # ---------------------------------------------------------------- layout: marcadores
    ("LAYOUT-TOKEN-001", "Llaves de marcador sin cerrar.",
     "Escriba dos llaves a cada lado, sin espacios entre ellas: {{COLUMN:CONSULTA.COLUMNA}}.", "11"),
    ("LAYOUT-TOKEN-002", "Marcador mal escrito.", None, "11"),
    ("LAYOUT-TOKEN-003", "Marcador que solo va en el encabezado o el pie de Word.", None, None),
    ("LAYOUT-TOKEN-004", "El marcador debe indicar CONSULTA.COLUMNA.", None, None),
    ("LAYOUT-TOKEN-005", "Marcador en una fila donde no corresponde.", None, None),
    ("LAYOUT-TOKEN-006", "La columna no pertenece a la consulta de la tabla.", None, None),
    ("LAYOUT-TOKEN-007", "Marcador con formato mixto.",
     "Seleccione el marcador completo y dele un solo formato (Ctrl+Espacio).", "11"),
    ("LAYOUT-TOKEN-008", "Marcador sin completar ({{FIELD:}}, {{COLUMN:}}…).",
     "Escriba el nombre; con RDF puede usar {{AUTO:NOMBRE}}.", "11"),
    ("LAYOUT-TOKEN-009", "El nombre no existe en el Modelo de Datos de Reports.",
     "Corrija el nombre; el mensaje sugiere el más parecido.", "11"),
    ("LAYOUT-TOKEN-010", "AUTO no pudo decidir si es FIELD, COLUMN o SUM.",
     "Escriba FIELD, COLUMN o SUM en lugar de AUTO.", "11"),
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
    # ---------------------------------------------------------------- proyecto (modo simple)
    ("PROJECT-001", "No existe el archivo de proyecto.",
     "Indique la carpeta del proyecto, su .report.json o su Word.", None),
    ("PROJECT-002", "No se pudo leer el .report.json.",
     "Ciérrelo en otros programas, o corrija la coma o comilla que indica el mensaje.", "11"),
    ("PROJECT-003", "El .report.json no es un objeto JSON.", None, None),
    ("PROJECT-004", "Falta una propiedad obligatoria.", None, None),
    ("PROJECT-005", "Una ruta sale de la carpeta del proyecto.",
     "Mantenga la plantilla en ../<nombre>.docx y el SQL en generado\\.", "11"),
    ("PROJECT-006", "No existe un archivo que indica el proyecto.", None, None),
    ("PROJECT-010", "'bindings' no es una lista.", None, "6.1"),
    ("PROJECT-011", "Un bind no es un objeto.", None, "6.1"),
    ("PROJECT-012", "Bind repetido.", None, "6.1"),
    ("PROJECT-013", "Page Item de un bind inválido.", "Use P<página>_NOMBRE o P0_NOMBRE.", "6.1"),
    ("PROJECT-014", "Tipo de bind no admitido.", None, "6.1"),
    ("PROJECT-015", "Bind sin format_mask.", None, "6.1"),
    ("PROJECT-016", "'required' no es true o false.", None, "6.1"),
    ("PROJECT-017", "Bind con nombre reservado de APEX.", "Renombre el bind o use {{APP_USER}}.", "11"),
    ("PROJECT-030", "'fields' no es una lista.", None, "6.2"),
    ("PROJECT-031", "Un campo no es un objeto.", None, "6.2"),
    ("PROJECT-032", "Campo reservado mapeado.", None, "6.2"),
    ("PROJECT-033", "Campo repetido.", None, "6.2"),
    ("PROJECT-034", "Origen de campo no admitido.", None, "6.2"),
    ("PROJECT-035", "Page Item de un campo inválido.", None, "6.2"),
    ("PROJECT-036", "Tipo de campo no admitido.", None, "6.2"),
    ("PROJECT-037", "Contexto de campo no admitido.", None, "6.2"),
    ("PROJECT-038", "Campo de sistema no admitido.", None, "6.2"),
    ("PROJECT-039", "El valor constante no es texto ni número.", None, "6.2"),
    ("PROJECT-040", "'excluded_columns' no es una lista.", None, "6.3"),
    ("PROJECT-041", "Exclusión de columna inválida.", None, "6.3"),
    ("PROJECT-042", "Se excluye una columna que la plantilla no tiene.", None, "6.3"),
    ("PROJECT-043", "Se excluyen todas las columnas.", None, "6.3"),
    ("PROJECT-044", "'columns' no es una lista.", None, None),
    ("PROJECT-045", "Una configuración de columna no es un objeto.", None, None),
    ("PROJECT-046", "La columna no existe en la plantilla.", None, None),
    ("PROJECT-047", "Configuración de columna repetida.", None, None),
    ("PROJECT-048", "Alineación no admitida.", None, None),
    ("PROJECT-049", "format_mask no es texto ni null.", None, None),
    ("PROJECT-050", "'column_widths' no es una lista.", None, "6.4"),
    ("PROJECT-051", "Un ancho no es un objeto.", None, "6.4"),
    ("PROJECT-052", "Ancho de una columna que no existe.", None, "6.4"),
    ("PROJECT-053", "Ancho repetido.", None, "6.4"),
    ("PROJECT-054", "Modo de ancho no admitido.", None, "6.4"),
    ("PROJECT-055", "AUTO con 'value'.", None, "6.4"),
    ("PROJECT-056", "El ancho no es un número.", None, "6.4"),
    ("PROJECT-057", "FIXED_PERCENT fuera de 1 a 95.", None, "6.4"),
    ("PROJECT-058", "WEIGHT fuera de rango.", None, "6.4"),
    ("PROJECT-059", "Más de una columna AUTO.", None, "6.4"),
    ("PROJECT-060", "Los FIXED_PERCENT suman 99 o más.", None, "6.4"),
    ("PROJECT-070", "Versión de esquema no compatible.", None, None),
    ("PROJECT-071", "Título vacío.", None, None),
    ("PROJECT-072", "file_name con caracteres no admitidos.", None, None),
    ("PROJECT-073", "'max_rows' ya no se usa.", "Quítelo del .report.json.", None),
    ("PROJECT-074", "orientation no admitida.", None, None),
    ("PROJECT-075", "Page Item inválido.", None, None),
    ("PROJECT-076", "'paper_size' no forma parte del contrato.", "Quítelo: el tamaño sale del Word.", None),
    ("PROJECT-077", "'auto_reserve_pct' no forma parte del contrato.", "Quítelo.", None),
    ("PROJECT-078", "'binds' está obsoleto.", "Renómbrelo a 'bindings'.", None),
    ("PROJECT-079", "'exclude_columns' está obsoleto.", "Renómbrelo a 'excluded_columns'.", None),
    ("PROJECT-080", "'style_overrides' no es un objeto.", None, None),
    ("PROJECT-081", "Zona de estilo no admitida.", None, None),
    ("PROJECT-082", "Un estilo no es un objeto.", None, None),
    ("PROJECT-083", "Propiedad de estilo no admitida.", None, None),
    ("PROJECT-084", "Color de estilo inválido.", None, None),
    ("PROJECT-085", "Fuente de estilo no admitida.", None, None),
    ("PROJECT-086", "Peso de fuente no admitido.", None, None),
    ("PROJECT-087", "Alineación de estilo no admitida.", None, None),
    ("PROJECT-088", "Valor de estilo no numérico.", None, None),
    ("PROJECT-089", "Borde fuera de 0 a 5 puntos.", None, None),
    ("PROJECT-090", "Tamaño de fuente fuera de rango.", None, None),
    ("PROJECT-092", "Propiedad de proyecto no admitida.", None, None),
    ("PROJECT-093", "El título no está centrado.", None, None),
    ("PROJECT-094", "Una propiedad de un bind no es texto.", None, "6.1"),
    ("PROJECT-095", "Una propiedad de un campo no es texto.", None, "6.2"),
    ("PROJECT-096", "Una exclusión no es texto.", None, "6.3"),
    ("PROJECT-097", "Una propiedad de columna no es texto.", None, None),
    ("PROJECT-098", "Una propiedad de ancho no es texto.", None, "6.4"),
    ("PROJECT-099", "Una propiedad de estilo no es texto.", None, None),
    ("PROJECT-100", "El título supera 255 bytes.", None, None),
    ("PROJECT-101", "file_name supera 180 caracteres.", None, None),
    ("PROJECT-102", "orientation reemplaza la orientación del Word.", None, None),
    ("PROJECT-103", "Una propiedad no es texto.", None, None),
    ("PROJECT-104", "El encabezado con el título supera 4000 bytes.", None, None),
    ("PROJECT-105", "Se usan a la vez una propiedad y su alias obsoleto.", "Deje solo la propiedad actual.", None),
    ("PROJECT-106", "Se usan a la vez una propiedad y su alias obsoleto.", "Deje solo la propiedad actual.", None),
    ("PROJECT-107", "Se usan a la vez style_overrides.title y 'header'.", "Deje solo 'title'.", None),
    ("PROJECT-108", "style_overrides.header está obsoleto.", "Renómbrelo a 'title'.", None),
    ("PROJECT-109", "style_overrides.table_body.alignment no tiene efecto.", "Use 'columns'.", None),
    ("PROJECT-110", "La consulta sigue siendo el esqueleto que crea la carga del Word.",
     "Pegue el SELECT real y conserve como alias las columnas que usa el Word.", "7"),
    # ---------------------------------------------------------------- Oracle Reports
    ("REPORTS-001", "No se encontró rwconverter.exe.",
     "Defina la variable RWCONVERTER o convierta el .rdf a .xml en Reports Builder.", "11"),
    ("REPORTS-002", "rwconverter no pudo convertir el .rdf.",
     "Convierta el .rdf a .xml en Reports Builder y use el .xml.", None),
    ("REPORTS-003", "El reporte de Oracle no existe o no es .rdf ni .xml.", None, None),
    ("REPORTS-004", "El XML no es un reporte de Oracle Reports o no se pudo leer.", None, None),
    ("REPORTS-005", "Una consulta del reporte no tiene un nombre utilizable.", None, None),
    # ---------------------------------------------------------------- SQL
    ("SQL-001", "La consulta está vacía.", None, None),
    ("SQL-002", "La consulta es demasiado larga.", None, None),
    ("SQL-003", "Texto entre comillas sin cerrar.", None, None),
    ("SQL-004", "Identificador entre comillas dobles sin cerrar.", None, None),
    ("SQL-005", "Comentario /* sin cerrar.", None, None),
    ("SQL-006", "La consulta no empieza con SELECT o WITH.",
     "Si hay un comentario inicial, revise que no haya un espacio no ASCII antes del SELECT.", "11"),
    ("SQL-007", "Punto y coma o varias sentencias.", "Deje un solo SELECT, sin ; al final.", None),
    ("SQL-008", "Literal q'[…]' mal cerrado.", None, None),
    ("SQL-009", "Carácter NUL en la consulta.", None, None),
    ("SQL-010", "Terminador / de SQL*Plus.", "Quite la / final.", None),
    ("SQL-011", "Bind con nombre inválido.", None, None),
    ("SQL-012", "Bind que no empieza con una letra.", None, None),
    ("SQL-013", "Sustitución &ITEM. de APEX.", "Reemplácela por un bind :NOMBRE mapeado.", "11"),
    ("SQL-014", "INTO o FOR UPDATE en la consulta.", None, None),
    ("SQL-015", "&NOMBRE. dentro de un literal o comentario se imprime tal cual.", None, None),
    ("SQL-020", "Bind sin mapeo en 'bindings'.", "Agréguelo a 'bindings'.", "6.1"),
    ("SQL-021", "Mapeo de un bind que la consulta no usa.", "Quítelo de 'bindings'.", "6.1"),
    ("SQL-REV-001", "Error de sintaxis que Oracle rechazaría.", "El mensaje señala la palabra o la coma que falta.", None),
    ("SQL-REV-002", "Coma de más antes de FROM, WHERE u otra cláusula.", "Quite la coma después de la última columna.", None),
    ("SQL-REV-003", "Paréntesis sin cerrar o de más.", "Revise que cada «(» tenga su «)».", None),
    ("SQL-REV-004", "Comilla sin cerrar o carácter no válido en SQL.", None, None),
    ("SQL-REV-005", "DB link pegado a una columna.",
     "El @DBLINK va después de la tabla en el FROM (ESQUEMA.TABLA@DBLINK alias).", None),
    ("SQL-REV-010", "El Word usa una columna que la consulta no devuelve.",
     "Corrija el nombre o agregue el alias (… AS COLUMNA); si el SQL es correcto, compile con --aceptar-sql "
     "o «Compilar de todos modos».", "11"),
    ("SQL-REV-011", "La consulta devuelve menos columnas de las que espera el reporte.",
     "Agregue las que faltan; si el SQL es correcto, --aceptar-sql o «Compilar de todos modos».", "11"),
    ("SQL-REV-012", "Una columna cambió de posición respecto del reporte original.",
     "Ordene el SELECT como el original si el reporte depende de la posición.", "11"),
    ("SQL-REV-020", "El Word agrupa, pero la consulta no tiene ORDER BY.",
     "Agregue ORDER BY con las columnas de los grupos, de afuera hacia adentro.", None),
    ("SQL-REV-021", "El ORDER BY no empieza por las columnas por las que agrupa el Word.",
     "Ponga primero en el ORDER BY las columnas de los grupos.", None),
    # ---------------------------------------------------------------- marcadores (modo simple)
    ("TOKEN-001", "Nombre de marcador inválido.", None, None),
    ("TOKEN-002", "Marcador no permitido en ese lugar.", None, None),
    ("TOKEN-003", "Marcador desconocido o mal formado.", None, None),
    ("TOKEN-004", "Llaves de marcador sin cerrar o sobrantes.", None, None),
    ("TOKEN-005", "FIELD con un nombre reservado.", "Escriba {{APP_USER}} (u otro reservado) sin FIELD:.", "11"),
    ("TOKEN-006", "Marcador sin completar.", "Escriba el nombre después de los dos puntos.", "11"),
    ("TOKEN-010", "El encabezado no tiene {{REPORT_TITLE}} exactamente una vez.", None, None),
    ("TOKEN-020", "{{FIELD:NOMBRE}} sin entrada en 'fields'.", "Agregue la entrada en 'fields'.", "11"),
    ("TOKEN-021", "Entrada de 'fields' que el Word ya no usa.", "Quítela de 'fields'.", "11"),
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
