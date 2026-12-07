# Catálogo de diagnósticos

*Documento generado desde el código del compilador (`tools/build_documentation.py`): no lo edite a mano.*

Cada problema que informa el compilador tiene un código. Aquí está qué significa cada uno y qué hacer. El mensaje concreto dice además dónde está el problema y con qué nombre. Desde la línea de comandos, `apex-report-compiler diagnostico CODIGO` muestra la misma información, y `apex-report-compiler diagnostico --buscar texto` busca por palabras.

La columna «Manual» es la sección del Manual de uso que lo explica con más detalle.

## LAYOUT-TOKEN: Marcadores del Word (modo layout)

Si el código no indica otra cosa: Corrija el marcador en el Word; la pestaña Insertar de la ventana los escribe bien.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-TOKEN-001 | Llaves de marcador sin cerrar. | Escriba dos llaves a cada lado, sin espacios entre ellas: {{COLUMN:CONSULTA.COLUMNA}}. | 11 |
| LAYOUT-TOKEN-002 | Marcador mal escrito. | Lo que indica el mensaje. | 11 |
| LAYOUT-TOKEN-003 | Marcador que solo va en el encabezado o el pie de Word. | Lo que indica el mensaje. | 13.5 |
| LAYOUT-TOKEN-004 | El marcador debe indicar CONSULTA.COLUMNA. | Lo que indica el mensaje. | 13.5 |
| LAYOUT-TOKEN-005 | Marcador en una fila donde no corresponde. | Lo que indica el mensaje. | 13.5 |
| LAYOUT-TOKEN-006 | La columna no pertenece a la consulta de la tabla. | Lo que indica el mensaje. | 13.5 |
| LAYOUT-TOKEN-007 | Marcador con formato mixto. | Seleccione el marcador completo y dele un solo formato (Ctrl+Espacio). | 11 |
| LAYOUT-TOKEN-008 | Marcador sin completar ({{FIELD:}}, {{COLUMN:}}…). | Escriba el nombre; con RDF puede usar {{AUTO:NOMBRE}}. | 11 |
| LAYOUT-TOKEN-009 | El nombre no existe en el Modelo de Datos de Reports. | Corrija el nombre; el mensaje sugiere el más parecido. | 11 |
| LAYOUT-TOKEN-010 | AUTO no pudo decidir si es FIELD, COLUMN o SUM. | Escriba FIELD, COLUMN o SUM en lugar de AUTO. | 11 |
| LAYOUT-TOKEN-011 | Marcador escrito con una sola llave. | Escríbalo con dos llaves a cada lado. | 13.5 |

## LAYOUT-PROJECT: Proyecto en modo layout (.report.json)

Si el código no indica otra cosa: Corrija esa propiedad en el .report.json (el mensaje dice cuál y qué valor admite).

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-PROJECT-001 | Versión de esquema del .report.json no admitida. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-002 | Propiedad desconocida en el .report.json. | Quítela o corrija su nombre (mire mayúsculas y guiones bajos). | 13.2 |
| LAYOUT-PROJECT-003 | report_id no es un identificador válido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-004 | Falta el título o supera 255 bytes. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-005 | file_name con caracteres no admitidos. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-006 | package no es un identificador válido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-007 | disposition no admitida. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-010 | 'parameters' no es una lista. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-011 | Un parámetro no es un objeto. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-012 | Nombre de parámetro inválido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-013 | Parámetro con un nombre reservado de APEX. | Renómbrelo. | 13.2 |
| LAYOUT-PROJECT-014 | El Page Item de un parámetro no es válido. | Use P<página>_NOMBRE o P0_NOMBRE. | 9.1 |
| LAYOUT-PROJECT-015 | Tipo de parámetro no admitido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-016 | Parámetro DATE sin format_mask. | Agregue "format_mask": "DD/MM/YYYY". | 13.2 |
| LAYOUT-PROJECT-017 | El valor por defecto de un parámetro no es del tipo correcto. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-020 | Faltan las consultas o 'queries' no es un objeto. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-021 | Nombre de consulta inválido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-022 | Una consulta usa un bind que no está en 'parameters'. | Declárelo en 'parameters' con su Page Item. | 13.2 |
| LAYOUT-PROJECT-030 | 'constants' no es un objeto. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-031 | Nombre de constante inválido. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-032 | Constante con un nombre reservado o de parámetro. | Renómbrela. | 13.2 |
| LAYOUT-PROJECT-040 | El Word usa una consulta que no está en 'queries'. | «Agregar al proyecto lo que pide el Word» en la ventana, o el comando sincronizar. | 11 |
| LAYOUT-PROJECT-041 | Una consulta del proyecto no se usa en el Word. | Quítela de 'queries' si ya no hace falta. | 13.2 |
| LAYOUT-PROJECT-042 | {{FIELD:NOMBRE}} no es un parámetro ni una constante. | Si es un dato, use {{FIELD:CONSULTA.COLUMNA}}; si es texto fijo, «Agregar al proyecto lo que pide el Word» o sincronizar. | 11 |
| LAYOUT-PROJECT-050 | 'visibility' mal declarada o sin modelo de Reports. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-PROJECT-051 | 'visibility' usa una columna que no existe. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-PROJECT-052 | 'visibility' nombra una consulta sin tabla de datos. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-PROJECT-053 | 'show_empty_tables' no es una lista de consultas. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-PROJECT-054 | 'show_empty_tables' nombra una consulta sin tabla de datos. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-PROJECT-060 | 'bottom_anchor' no es el texto de un párrafo. | Lo que indica el mensaje. | 13.5.6 |
| LAYOUT-PROJECT-061 | 'bottom_anchor' no identifica un único párrafo válido. | Lo que indica el mensaje. | 13.5.6 |
| LAYOUT-PROJECT-062 | El bloque inferior tiene algo más que párrafos y tablas estáticas. | Lo que indica el mensaje. | 13.5.6 |
| LAYOUT-PROJECT-063 | {{REPORT_BOTTOM}} aparece más de una vez. | Deje uno solo. | 13.5.6 |
| LAYOUT-PROJECT-070 | 'local_objects' no es una lista de nombres. | Lo que indica el mensaje. | 13.2 |
| LAYOUT-PROJECT-071 | 'explicit' no es true o false. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-PROJECT-110 | La consulta sigue siendo el esqueleto que crea la carga del Word. | Pegue el SELECT real y conserve como alias las columnas que usa el Word. | 7 |
| LAYOUT-PROJECT-111 | Una constante vale su propio nombre (el valor provisional). | Escriba el texto real en 'constants'. | 7 |
| LAYOUT-PROJECT-112 | Una constante ya no se usa en el Word ni en el código de Reports. | Bórrela de 'constants' en el .report.json. | 7 |

## LAYOUT-REPORTS: Código y modelo de Oracle Reports

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-REPORTS-010 | Un marcador del Modelo de Datos de Reports quedó pendiente de revisar. | Lo que indica el mensaje. | 13.4 |
| LAYOUT-REPORTS-011 | Código de Reports que no se pudo convertir. | Corrija el archivo que indica el mensaje (generado/codigo_reports) y recompile. | 11 |
| LAYOUT-REPORTS-012 | Una fórmula, total o Data Link usa una consulta que no está en 'queries'. | Vuelva a cargar el Word con el .rdf o agregue la consulta. | 11 |
| LAYOUT-REPORTS-013 | El código de Reports usa un parámetro no declarado. | Declárelo en 'parameters' o en 'constants'. | 11 |
| LAYOUT-REPORTS-014 | Las fórmulas llaman a funciones de la base de datos. | Verifique que existan en el parsing schema de APEX. | 11 |
| LAYOUT-REPORTS-015 | Una función de Reports choca con un nombre del package generado. | Renómbrela. | 13.4 |
| LAYOUT-REPORTS-016 | Una función perdió su prefijo de paquete o esquema. | Revise el override: al quitar solo el DB link debe conservarse el prefijo. | 11 |
| LAYOUT-REPORTS-020 | Un disparador del RDF que oculta datos no se convirtió. | Traslade la condición con {{SHOW_IF}}/{{HIDE_EMPTY}} o al SQL. | 11 |

## LAYOUT-DBLINK: Esquemas y DB links

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-DBLINK-001 | Una tabla se usa sin DB link mientras el resto del reporte usa uno. | Asígnele el DB link en la pestaña Proyecto › Tablas y funciones, o agréguela a los objetos locales si es local a propósito. | 11 |
| LAYOUT-DBLINK-002 | Una función se usa sin DB link mientras el resto del reporte usa uno. | Asígnele el DB link, o agréguela a local_objects si es local a propósito. | 11 |
| LAYOUT-DBLINK-003 | Una llamada SRW tiene DB link. | Quite el @… en generado/codigo_reports: SRW es de Oracle Reports y el compilador lo convierte. | 11 |

## LAYOUT-TABLE: Tablas del Word (modo layout)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-TABLE-001 | Tabla dentro de otra tabla. | Saque la tabla interior de la celda. | 13.5.3 |
| LAYOUT-TABLE-002 | Las filas de una consulta no están juntas en la tabla. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-004 | Celda combinada verticalmente mal formada. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-005 | Una fila no ocupa todas las columnas de la tabla. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-006 | Tabla flotante o tabla de datos en el encabezado o el pie. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-007 | Cierres de grupo anidados mal combinados. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-008 | Tabla de cierre GROUP_BOTTOM mal formada. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-TABLE-009 | Un marcador usa una consulta sin detalle en esta tabla. | Lo que indica el mensaje. | 13.5.3 |

## LAYOUT-INFER: Lo que una tabla dedujo sin marca

Si el código no indica otra cosa: Agregue la marca propuesta (o use --corregir).

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-INFER-001 | Una fila se interpretó como fila de grupo sin marca de grupo. | Lo que indica el mensaje. | 13.5.3 |
| LAYOUT-INFER-002 | Unas filas se interpretaron como títulos que se repiten en cada hoja, sin marca. | Lo que indica el mensaje. | 13.5.3 |

## LAYOUT-KEEP: Bloques en una sola hoja (KEEP)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-KEEP-001 | KEEP o KEEP_END en un lugar donde no se admite. | Lo que indica el mensaje. | 13.5.6 |
| LAYOUT-KEEP-002 | KEEP y KEEP_END no forman pareja. | Cada {{KEEP}} necesita su {{KEEP_END}} en la misma parte del documento. | 13.5.6 |
| LAYOUT-KEEP-003 | Un bloque KEEP contiene una tabla de datos. | Lo que indica el mensaje. | 13.5.6 |
| LAYOUT-KEEP-004 | Bloque KEEP vacío. | Quite el par {{KEEP}} … {{KEEP_END}} o ponga contenido dentro. | 13.5.6 |
| LAYOUT-KEEP-005 | Un bloque KEEP sigue después de REPORT_BOTTOM. | Lo que indica el mensaje. | 13.5.6 |

## LAYOUT-SHOWIF: Qué se muestra y qué se oculta

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-SHOWIF-001 | SHOW_IF, HIDE_EMPTY o SHOW_EMPTY fuera de su fila. | Muévala a la fila de detalle (SHOW_IF) o a la fila {{GROUP:...}} del grupo. | 11 |
| LAYOUT-SHOWIF-002 | SHOW_IF sin columnas o con un nombre inválido. | Use CONSULTA.COLUMNA de la consulta de la tabla, separadas por comas. | 11 |
| LAYOUT-SHOWIF-003 | SHOW_EMPTY mal ubicado o combinado. | Lo que indica el mensaje. | 11 |

## LAYOUT-ROW-IF: Filas condicionales (ROW_IF)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-ROW-IF-001 | ROW_IF fuera de una fila estática del cuerpo. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-ROW-IF-002 | ROW_IF en un lugar no admitido o más de uno por fila. | Lo que indica el mensaje. | 13.5.5 |
| LAYOUT-ROW-IF-003 | ROW_IF usa un parámetro que no es VARCHAR2 o no existe. | Lo que indica el mensaje. | 13.5.5 |

## LAYOUT-SIDE: Tablas lado a lado (COLUMNS)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-SIDE-001 | COLUMNS, TABLE o AFTER en un lugar no admitido. | Lo que indica el mensaje. | 13.6 |
| LAYOUT-SIDE-002 | Columnas de Word inválidas o mezcladas con COLUMNS. | Lo que indica el mensaje. | 13.6 |

## LAYOUT-IMAGE: Imágenes

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-IMAGE-001 | Imagen no admitida. | Lo que indica el mensaje. | 13.9 |
| LAYOUT-IMAGE-002 | El nombre de la imagen usa algo más que texto y marcadores FIELD o COLUMN. | Lo que indica el mensaje. | 13.9 |
| LAYOUT-IMAGE-003 | Imagen anclada al párrafo de GROUP_BOTTOM. | Lo que indica el mensaje. | 13.9 |
| LAYOUT-IMAGE-004 | Imagen en el espacio entre tablas laterales. | Lo que indica el mensaje. | 13.9 |
| LAYOUT-IMAGE-005 | Imagen en un lugar que el modo layout no lee. | Lo que indica el mensaje. | 13.9 |

## LAYOUT-BORDER: Bordes

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-BORDER-001 | Estilo de borde no admitido; se imprime continuo. | Lo que indica el mensaje. | 13.8 |
| LAYOUT-BORDER-002 | Color de borde inválido; se imprime negro. | Lo que indica el mensaje. | 13.8 |

## LAYOUT-STYLE: Fuentes y formato (modo layout)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-STYLE-001 | Fuente no reconocida; se imprime como Helvetica. | Lo que indica el mensaje. | 13.1 |

## LAYOUT-STRUCT: Estructura del Word (modo layout)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| LAYOUT-STRUCT-001 | Estructura de Word no admitida. | Lo que indica el mensaje. | 13.1 |
| LAYOUT-STRUCT-002 | La plantilla no tiene ninguna tabla de datos. | Lo que indica el mensaje. | 13.1 |

## DOCX-STRUCT: Estructura del Word (modo simple)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| DOCX-STRUCT-001 | Word no pudo abrir la plantilla. | Abra el Word, guárdelo de nuevo como «Documento de Word (.docx)» (Archivo › Guardar como) y vuelva a validar. | 4.1 |
| DOCX-STRUCT-002 | La plantilla no tiene una sola sección de Word o le faltan sus propiedades. | Quite los saltos de sección (Disposición › Saltos) para que quede una sola sección. | 4.1 |
| DOCX-STRUCT-003 | Encabezado o pie distinto en la primera página. | Desmarque «Primera página diferente» en Encabezado y pie de página. | 4.1 |
| DOCX-STRUCT-004 | Encabezado o pie distinto en las páginas pares. | Desmarque «Páginas pares e impares diferentes». | 4.1 |
| DOCX-STRUCT-005 | El encabezado de Word tiene contenido en el modo simple. | Deje vacío el encabezado de Word y escriba el título en el párrafo anterior a la tabla. | 4.1 |
| DOCX-STRUCT-006 | El modo simple necesita exactamente una tabla principal. | Deje una sola tabla, o use el modo layout para varias tablas. | 13 |
| DOCX-STRUCT-007 | Falta el párrafo de encabezado antes de la tabla, o hay más de uno. | Lo que indica el mensaje. | 4.1 |
| DOCX-STRUCT-008 | Hay contenido después de la tabla en el modo simple. | Quite ese contenido o use el modo layout. | 13 |
| DOCX-STRUCT-009 | El pie de página tiene más de un párrafo con contenido. | Lo que indica el mensaje. | 4.1 |
| DOCX-STRUCT-010 | El encabezado supera 4000 bytes. | Acorte el texto del encabezado. | 4.1 |
| DOCX-STRUCT-011 | El pie supera 4000 bytes. | Acorte el texto del pie. | 4.1 |
| DOCX-STRUCT-012 | Estructura no admitida en el cuerpo, el encabezado o el pie. | Lo que indica el mensaje. | 4.1 |

## DOCX-STYLE: Formato del Word

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| DOCX-STYLE-001 | No se pudo saber la fuente del texto; se imprime con Helvetica. | Lo que indica el mensaje. | 4.3 |
| DOCX-STYLE-002 | Fuente no compatible; se imprime con Helvetica. | Use Arial, Helvetica, Times o Courier si quiere controlar cómo se ve. | 4.3 |
| DOCX-STYLE-003 | Un formato del Word no se puede reproducir y se ignora. | Lo que indica el mensaje. | 4.3 |
| DOCX-STYLE-004 | Formato mixto en una zona que APEX imprime con un solo estilo. | Aplique un solo formato a toda la zona. | 4.3 |
| DOCX-STYLE-005 | Estilos mixtos en una zona que APEX imprime con un solo estilo. | Aplique un solo formato a toda la zona. | 4.3 |
| DOCX-STYLE-006 | Los fondos de la tabla no son uniformes. | Lo que indica el mensaje. | 4.3 |
| DOCX-STYLE-010 | Falta el tamaño de página o está fuera de 10 a 1000 mm. | Revise Disposición › Tamaño en Word. | 4.3 |
| DOCX-STYLE-011 | Tamaño de fuente o márgenes fuera de lo admitido. | Lo que indica el mensaje. | 4.3 |
| DOCX-STYLE-012 | Relleno con un color de tema. | Elija un color RGB en «Más colores…». | 4.3 |
| DOCX-STYLE-013 | Borde con un color de tema. | Elija un color RGB en «Más colores…». | 4.3 |
| DOCX-STYLE-014 | Los bordes de la tabla no usan el mismo grosor y color. | Lo que indica el mensaje. | 4.3 |
| DOCX-STYLE-015 | El modo simple imprime los bordes continuos. | Si necesita bordes punteados o dobles, use el modo layout. | 13.8 |

## DOCX-TABLE: Tabla del Word (modo simple)

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| DOCX-TABLE-001 | La tabla del modo simple no tiene exactamente dos filas. | Deje una fila de títulos y una fila con {{COLUMN:...}}. | 4.1 |
| DOCX-TABLE-002 | Las dos filas de la tabla no tienen la misma cantidad de celdas. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-003 | Celdas combinadas en el modo simple. | Separe las celdas o use el modo layout. | 4.1 |
| DOCX-TABLE-004 | La celda de datos tiene algo más que {{COLUMN:ALIAS}}. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-005 | Tabla dentro de otra tabla. | Saque la tabla interior. | 4.1 |
| DOCX-TABLE-006 | Una celda tiene más de un párrafo con contenido. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-007 | El título de una columna no es texto literal. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-008 | Una columna está repetida. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-009 | El título de una columna supera 255 bytes. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-010 | La tabla tiene más de 50 columnas. | Lo que indica el mensaje. | 4.1 |
| DOCX-TABLE-011 | Un título de columna está vacío. | Lo que indica el mensaje. | 4.1 |

## SQL-REV: Revisión del SQL

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| SQL-REV-001 | Error de sintaxis que Oracle rechazaría. | El mensaje señala la palabra o la coma que falta. | 3.3.1 |
| SQL-REV-002 | Coma de más antes de FROM, WHERE u otra cláusula. | Quite la coma después de la última columna. | 3.3.1 |
| SQL-REV-003 | Paréntesis sin cerrar o de más. | Revise que cada «(» tenga su «)». | 3.3.1 |
| SQL-REV-004 | Comilla sin cerrar o carácter no válido en SQL. | Lo que indica el mensaje. | 3.3.1 |
| SQL-REV-005 | DB link pegado a una columna. | El @DBLINK va después de la tabla en el FROM (ESQUEMA.TABLA@DBLINK alias). | 3.3.1 |
| SQL-REV-010 | El Word usa una columna que la consulta no devuelve. | Corrija el nombre o agregue el alias (… AS COLUMNA); si el SQL es correcto, compile con --aceptar-sql o «Compilar de todos modos». | 11 |
| SQL-REV-011 | La consulta devuelve menos columnas de las que espera el reporte. | Agregue las que faltan; si el SQL es correcto, --aceptar-sql o «Compilar de todos modos». | 11 |
| SQL-REV-012 | Una columna cambió de posición respecto del reporte original. | Ordene el SELECT como el original si el reporte depende de la posición. | 11 |
| SQL-REV-020 | El Word agrupa, pero la consulta no tiene ORDER BY. | Agregue ORDER BY con las columnas de los grupos, de afuera hacia adentro. | 3.3.1 |
| SQL-REV-021 | El ORDER BY no empieza por las columnas por las que agrupa el Word. | Ponga primero en el ORDER BY las columnas de los grupos. | 3.3.1 |

## SQL: Consulta SQL

Si el código no indica otra cosa: Corrija la consulta en su archivo .sql (pestaña SQL de la ventana).

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| SQL-001 | La consulta está vacía. | Lo que indica el mensaje. | 5 |
| SQL-002 | La consulta es demasiado larga. | Lo que indica el mensaje. | 5 |
| SQL-003 | Texto entre comillas sin cerrar. | Lo que indica el mensaje. | 5 |
| SQL-004 | Identificador entre comillas dobles sin cerrar. | Lo que indica el mensaje. | 5 |
| SQL-005 | Comentario /* sin cerrar. | Lo que indica el mensaje. | 5 |
| SQL-006 | La consulta no empieza con SELECT o WITH. | Si hay un comentario inicial, revise que no haya un espacio no ASCII antes del SELECT. | 11 |
| SQL-007 | Punto y coma o varias sentencias. | Deje un solo SELECT, sin ; al final. | 5 |
| SQL-008 | Literal q'[…]' mal cerrado. | Lo que indica el mensaje. | 5 |
| SQL-009 | Carácter NUL en la consulta. | Lo que indica el mensaje. | 5 |
| SQL-010 | Terminador / de SQL*Plus. | Quite la / final. | 5 |
| SQL-011 | Bind con nombre inválido. | Lo que indica el mensaje. | 5 |
| SQL-012 | Bind que no empieza con una letra. | Lo que indica el mensaje. | 5 |
| SQL-013 | Sustitución &ITEM. de APEX. | Reemplácela por un bind :NOMBRE mapeado. | 11 |
| SQL-014 | INTO o FOR UPDATE en la consulta. | Lo que indica el mensaje. | 5 |
| SQL-015 | &NOMBRE. dentro de un literal o comentario se imprime tal cual. | Lo que indica el mensaje. | 5 |
| SQL-020 | Bind sin mapeo en 'bindings'. | Agréguelo a 'bindings'. | 6.1 |
| SQL-021 | Mapeo de un bind que la consulta no usa. | Quítelo de 'bindings'. | 6.1 |

## TOKEN: Marcadores del Word (modo simple)

Si el código no indica otra cosa: Corrija el marcador en el Word.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| TOKEN-001 | Nombre de marcador inválido. | Lo que indica el mensaje. | 4.2 |
| TOKEN-002 | Marcador no permitido en ese lugar. | Lo que indica el mensaje. | 4.2 |
| TOKEN-003 | Marcador desconocido o mal formado. | Lo que indica el mensaje. | 4.2 |
| TOKEN-004 | Llaves de marcador sin cerrar o sobrantes. | Lo que indica el mensaje. | 4.2 |
| TOKEN-005 | FIELD con un nombre reservado. | Escriba {{APP_USER}} (u otro reservado) sin FIELD:. | 11 |
| TOKEN-006 | Marcador sin completar. | Escriba el nombre después de los dos puntos. | 11 |
| TOKEN-010 | El encabezado no tiene {{REPORT_TITLE}} exactamente una vez. | Lo que indica el mensaje. | 4.2 |
| TOKEN-020 | {{FIELD:NOMBRE}} sin entrada en 'fields'. | Agregue la entrada en 'fields'. | 11 |
| TOKEN-021 | Entrada de 'fields' que el Word ya no usa. | Quítela de 'fields'. | 11 |

## PROJECT: Archivo de proyecto (.report.json)

Si el código no indica otra cosa: Corrija esa propiedad en el .report.json (el mensaje dice cuál y qué valor admite).

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| PROJECT-001 | No existe el archivo de proyecto. | Indique la carpeta del proyecto, su .report.json o su Word. | 6 |
| PROJECT-002 | No se pudo leer el .report.json. | Ciérrelo en otros programas, o corrija la coma o comilla que indica el mensaje. | 11 |
| PROJECT-003 | El .report.json no es un objeto JSON. | Lo que indica el mensaje. | 6 |
| PROJECT-004 | Falta una propiedad obligatoria. | Lo que indica el mensaje. | 6 |
| PROJECT-005 | Una ruta sale de la carpeta del proyecto. | Mantenga la plantilla en ../<nombre>.docx y el SQL en generado\. | 11 |
| PROJECT-006 | No existe un archivo que indica el proyecto. | Lo que indica el mensaje. | 6 |
| PROJECT-010 | 'bindings' no es una lista. | Lo que indica el mensaje. | 6.1 |
| PROJECT-011 | Un bind no es un objeto. | Lo que indica el mensaje. | 6.1 |
| PROJECT-012 | Bind repetido. | Lo que indica el mensaje. | 6.1 |
| PROJECT-013 | Page Item de un bind inválido. | Use P<página>_NOMBRE o P0_NOMBRE. | 6.1 |
| PROJECT-014 | Tipo de bind no admitido. | Lo que indica el mensaje. | 6.1 |
| PROJECT-015 | Bind sin format_mask. | Lo que indica el mensaje. | 6.1 |
| PROJECT-016 | 'required' no es true o false. | Lo que indica el mensaje. | 6.1 |
| PROJECT-017 | Bind con nombre reservado de APEX. | Renombre el bind o use {{APP_USER}}. | 11 |
| PROJECT-030 | 'fields' no es una lista. | Lo que indica el mensaje. | 6.2 |
| PROJECT-031 | Un campo no es un objeto. | Lo que indica el mensaje. | 6.2 |
| PROJECT-032 | Campo reservado mapeado. | Lo que indica el mensaje. | 6.2 |
| PROJECT-033 | Campo repetido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-034 | Origen de campo no admitido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-035 | Page Item de un campo inválido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-036 | Tipo de campo no admitido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-037 | Contexto de campo no admitido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-038 | Campo de sistema no admitido. | Lo que indica el mensaje. | 6.2 |
| PROJECT-039 | El valor constante no es texto ni número. | Lo que indica el mensaje. | 6.2 |
| PROJECT-040 | 'excluded_columns' no es una lista. | Lo que indica el mensaje. | 6.3 |
| PROJECT-041 | Exclusión de columna inválida. | Lo que indica el mensaje. | 6.3 |
| PROJECT-042 | Se excluye una columna que la plantilla no tiene. | Lo que indica el mensaje. | 6.3 |
| PROJECT-043 | Se excluyen todas las columnas. | Lo que indica el mensaje. | 6.3 |
| PROJECT-044 | 'columns' no es una lista. | Lo que indica el mensaje. | 6 |
| PROJECT-045 | Una configuración de columna no es un objeto. | Lo que indica el mensaje. | 6 |
| PROJECT-046 | La columna no existe en la plantilla. | Lo que indica el mensaje. | 6 |
| PROJECT-047 | Configuración de columna repetida. | Lo que indica el mensaje. | 6 |
| PROJECT-048 | Alineación no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-049 | format_mask no es texto ni null. | Lo que indica el mensaje. | 6 |
| PROJECT-050 | 'column_widths' no es una lista. | Lo que indica el mensaje. | 6.4 |
| PROJECT-051 | Un ancho no es un objeto. | Lo que indica el mensaje. | 6.4 |
| PROJECT-052 | Ancho de una columna que no existe. | Lo que indica el mensaje. | 6.4 |
| PROJECT-053 | Ancho repetido. | Lo que indica el mensaje. | 6.4 |
| PROJECT-054 | Modo de ancho no admitido. | Lo que indica el mensaje. | 6.4 |
| PROJECT-055 | AUTO con 'value'. | Lo que indica el mensaje. | 6.4 |
| PROJECT-056 | El ancho no es un número. | Lo que indica el mensaje. | 6.4 |
| PROJECT-057 | FIXED_PERCENT fuera de 1 a 95. | Lo que indica el mensaje. | 6.4 |
| PROJECT-058 | WEIGHT fuera de rango. | Lo que indica el mensaje. | 6.4 |
| PROJECT-059 | Más de una columna AUTO. | Lo que indica el mensaje. | 6.4 |
| PROJECT-060 | Los FIXED_PERCENT suman 99 o más. | Lo que indica el mensaje. | 6.4 |
| PROJECT-070 | Versión de esquema no compatible. | Lo que indica el mensaje. | 6 |
| PROJECT-071 | Título vacío. | Lo que indica el mensaje. | 6 |
| PROJECT-072 | file_name con caracteres no admitidos. | Lo que indica el mensaje. | 6 |
| PROJECT-073 | 'max_rows' ya no se usa. | Quítelo del .report.json. | 6 |
| PROJECT-074 | orientation no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-075 | Page Item inválido. | Lo que indica el mensaje. | 6 |
| PROJECT-076 | 'paper_size' no forma parte del contrato. | Quítelo: el tamaño sale del Word. | 6 |
| PROJECT-077 | 'auto_reserve_pct' no forma parte del contrato. | Quítelo. | 6 |
| PROJECT-078 | 'binds' está obsoleto. | Renómbrelo a 'bindings'. | 6 |
| PROJECT-079 | 'exclude_columns' está obsoleto. | Renómbrelo a 'excluded_columns'. | 6 |
| PROJECT-080 | 'style_overrides' no es un objeto. | Lo que indica el mensaje. | 6 |
| PROJECT-081 | Zona de estilo no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-082 | Un estilo no es un objeto. | Lo que indica el mensaje. | 6 |
| PROJECT-083 | Propiedad de estilo no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-084 | Color de estilo inválido. | Lo que indica el mensaje. | 6 |
| PROJECT-085 | Fuente de estilo no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-086 | Peso de fuente no admitido. | Lo que indica el mensaje. | 6 |
| PROJECT-087 | Alineación de estilo no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-088 | Valor de estilo no numérico. | Lo que indica el mensaje. | 6 |
| PROJECT-089 | Borde fuera de 0 a 5 puntos. | Lo que indica el mensaje. | 6 |
| PROJECT-090 | Tamaño de fuente fuera de rango. | Lo que indica el mensaje. | 6 |
| PROJECT-092 | Propiedad de proyecto no admitida. | Lo que indica el mensaje. | 6 |
| PROJECT-093 | El título no está centrado. | Lo que indica el mensaje. | 6 |
| PROJECT-094 | Una propiedad de un bind no es texto. | Lo que indica el mensaje. | 6.1 |
| PROJECT-095 | Una propiedad de un campo no es texto. | Lo que indica el mensaje. | 6.2 |
| PROJECT-096 | Una exclusión no es texto. | Lo que indica el mensaje. | 6.3 |
| PROJECT-097 | Una propiedad de columna no es texto. | Lo que indica el mensaje. | 6 |
| PROJECT-098 | Una propiedad de ancho no es texto. | Lo que indica el mensaje. | 6.4 |
| PROJECT-099 | Una propiedad de estilo no es texto. | Lo que indica el mensaje. | 6 |
| PROJECT-100 | El título supera 255 bytes. | Lo que indica el mensaje. | 6 |
| PROJECT-101 | file_name supera 180 caracteres. | Lo que indica el mensaje. | 6 |
| PROJECT-102 | orientation reemplaza la orientación del Word. | Lo que indica el mensaje. | 6 |
| PROJECT-103 | Una propiedad no es texto. | Lo que indica el mensaje. | 6 |
| PROJECT-104 | El encabezado con el título supera 4000 bytes. | Lo que indica el mensaje. | 6 |
| PROJECT-105 | Se usan a la vez una propiedad y su alias obsoleto. | Deje solo la propiedad actual. | 6 |
| PROJECT-106 | Se usan a la vez una propiedad y su alias obsoleto. | Deje solo la propiedad actual. | 6 |
| PROJECT-107 | Se usan a la vez style_overrides.title y 'header'. | Deje solo 'title'. | 6 |
| PROJECT-108 | style_overrides.header está obsoleto. | Renómbrelo a 'title'. | 6 |
| PROJECT-109 | style_overrides.table_body.alignment no tiene efecto. | Use 'columns'. | 6 |
| PROJECT-110 | La consulta sigue siendo el esqueleto que crea la carga del Word. | Pegue el SELECT real y conserve como alias las columnas que usa el Word. | 7 |

## OOXML: Contenido no admitido en el Word

Si el código no indica otra cosa: Abra el Word, guárdelo de nuevo como «Documento de Word (.docx)» (Archivo › Guardar como) y vuelva a validar.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| OOXML-001 | Elemento de Word no permitido. | Lo que indica el mensaje. | 4.4 |
| OOXML-002 | DTD o entidades XML en el documento. | Lo que indica el mensaje. | 4.4 |
| OOXML-003 | XML del documento dañado o con un tipo inesperado. | Lo que indica el mensaje. | 4.4 |
| OOXML-004 | Relación externa (vínculo a otro archivo o sitio). | Quite los vínculos e imágenes vinculadas. | 4.4 |
| OOXML-005 | El documento declara macros. | Guárdelo como .docx sin macros. | 4.4 |
| OOXML-006 | Falta una parte obligatoria del documento. | Lo que indica el mensaje. | 4.4 |
| OOXML-007 | La parte principal no es word/document.xml. | Lo que indica el mensaje. | 4.4 |
| OOXML-020 | Ecuación o contenido alternativo no permitido. | Quite la ecuación o el objeto. | 4.4 |

## ZIP: Archivo .docx dañado o inseguro

Si el código no indica otra cosa: Abra el Word, guárdelo de nuevo como «Documento de Word (.docx)» (Archivo › Guardar como) y vuelva a validar.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| ZIP-001 | El .docx es demasiado grande. | Reduzca o quite imágenes. | 4.4 |
| ZIP-002 | El .docx tiene demasiadas partes. | Lo que indica el mensaje. | 4.4 |
| ZIP-003 | El .docx contiene una ruta insegura. | Lo que indica el mensaje. | 4.4 |
| ZIP-004 | El .docx contiene una parte duplicada. | Lo que indica el mensaje. | 4.4 |
| ZIP-005 | El .docx contiene una parte cifrada. | Quite la protección con contraseña. | 4.4 |
| ZIP-006 | Una parte del .docx es demasiado grande. | Lo que indica el mensaje. | 4.4 |
| ZIP-007 | El .docx descomprimido es demasiado grande. | Lo que indica el mensaje. | 4.4 |
| ZIP-008 | Relación de compresión inválida. | Lo que indica el mensaje. | 4.4 |
| ZIP-009 | Posible bomba ZIP. | Lo que indica el mensaje. | 4.4 |
| ZIP-010 | El archivo no es un .docx válido. | Lo que indica el mensaje. | 4.4 |
| ZIP-011 | Método de compresión no admitido. | Lo que indica el mensaje. | 4.4 |

## FILE: Archivos de entrada

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| FILE-001 | La plantilla no es un .docx. | Guárdela como «Documento de Word (.docx)». | 7 |
| FILE-002 | No existe la plantilla .docx. | Revise «template» en el .report.json o vuelva a poner el Word en la carpeta. | 7 |
| FILE-003 | No se pudo leer la plantilla. | Cierre el Word si lo tiene abierto con bloqueo y repita. | 7 |
| FILE-020 | No se pudo leer el archivo de la consulta SQL. | Lo que indica el mensaje. | 7 |

## IO: Lectura y escritura de archivos

Si el código no indica otra cosa: Cierre el Word y cualquier programa que tenga abierto el archivo, y repita.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| IO-001 | La ruta de salida existe con otro tipo (archivo en lugar de carpeta, o al revés). | Elija otra ruta de salida. | 7 |
| IO-002 | No se pudieron escribir los archivos generados. | Lo que indica el mensaje. | 7 |
| IO-003 | La salida sobrescribiría el SQL o el proyecto. | Elija otra carpeta de salida. | 11 |
| IO-010 | No se pudo preparar o actualizar la carpeta del proyecto. | Lo que indica el mensaje. | 11 |
| IO-011 | Falta el Word del proyecto o no se pudo leer. | Ponga el Word en la carpeta del proyecto con el nombre que indica «template». | 7 |
| IO-012 | No se guardó la versión base del SQL migrado. | Lo que indica el mensaje. | 3.3.1 |

## EMIT: Verificación de lo generado

Si el código no indica otra cosa: Es un error interno del compilador: repita con --debug y guarde la salida.

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| EMIT-001 | Un archivo generado quedó incompleto. | Lo que indica el mensaje. | 7 |
| EMIT-002 | No se pudo verificar lo generado. | Lo que indica el mensaje. | 7 |
| EMIT-003 | template.json no coincide con lo compilado. | Lo que indica el mensaje. | 7 |
| EMIT-004 | validation.json no confirmó la compilación. | Lo que indica el mensaje. | 7 |
| EMIT-005 | apex_process.sql no llama a DOWNLOAD_QUERY. | Lo que indica el mensaje. | 7 |

## GUIDE: Crear o volver a cargar un proyecto

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| GUIDE-001 | El archivo ya existe y no se sobrescribe. | Lo que indica el mensaje. | 7 |
| GUIDE-002 | Ya existe un proyecto con ese nombre. | Confirme en la ventana («Volver a cargar el Word») o use --replace; antes se guarda una versión. | 11 |

## REPORTS: Lectura del .rdf o .xml de Oracle Reports

| Código | Qué significa | Qué hacer | Manual |
|---|---|---|---|
| REPORTS-001 | No se encontró rwconverter.exe. | Defina la variable RWCONVERTER o convierta el .rdf a .xml en Reports Builder. | 11 |
| REPORTS-002 | rwconverter no pudo convertir el .rdf. | Convierta el .rdf a .xml en Reports Builder y use el .xml. | 13.4 |
| REPORTS-003 | El reporte de Oracle no existe o no es .rdf ni .xml. | Lo que indica el mensaje. | 13.4 |
| REPORTS-004 | El XML no es un reporte de Oracle Reports o no se pudo leer. | Lo que indica el mensaje. | 13.4 |
| REPORTS-005 | Una consulta del reporte no tiene un nombre utilizable. | Lo que indica el mensaje. | 13.4 |

