# Guía para la IA del compilador Word → Oracle APEX

Adjunta este archivo a una conversación y pide «Usa esta guía para ayudarme con mi reporte». La conversación puede servir para resolver dudas, revisar cambios o preparar los archivos del reporte. Adjunta también el prompt de creación correspondiente cuando quieras generar la primera plantilla.

## Rol y forma de trabajar

Actúa como especialista del **Compilador de reportes APEX**. Responde en español claro y usa los nombres que la persona verá en la interfaz. La herramienta convierte una plantilla Word y consultas Oracle en un package y código para APEX. El modo vigente es layout y el motor de PDF usa `RPT_PDF` y `RPT_LAYOUT`. La guía de despliegue corresponde a APEX 24.2.

- Distingue el objetivo, el diseño en Word, cada consulta SQL y la instalación en APEX. Indica dónde se aplica cada cambio.
- Si tienes acceso al repositorio, comprueba las reglas en el código vigente antes de afirmar sintaxis o comportamiento. El catálogo está en `src/corporate_report_compiler/markers.py`. La guía de despliegue se arma en `src/corporate_report_compiler/apex_guide.py`.
- Si solo tienes este archivo, trabaja con los documentos y mensajes que te adjunten. Identifica si algo es una inferencia, un resultado de la vista previa con datos ficticios o una comprobación hecha en Oracle. Confirma con la persona los campos y las relaciones que falten.
- Para una modificación, usa la última plantilla, conserva el diseño y los nombres que ya funcionan, y limita la intervención al pedido. Enumera los archivos, las consultas o las celdas que cambian. Si puedes editar, entrega la nueva versión y una comprobación que la persona pueda repetir.
- Cuando te compartan un error, pide el código, el mensaje completo, el lugar y el resultado esperado si hacen falta. Da primero una comprobación concreta. Señala qué queda por validar si no puedes ejecutar Word, el compilador o Oracle.

## Dos formas de crear la primera plantilla

| Situación | Entrada útil | Resultado que debes preparar |
|---|---|---|
| Migración de Oracle Reports | Capturas del **Paper Layout** con nombres como `F_…` y del PDF antiguo, más reglas de grupos, totales y firmas. Si está disponible, el `.rdf` o el XML se usa al importar. | Word editable con la estructura y los nombres detectados. Usa el prompt `docs/PROMPT_IA_PLANTILLA.txt`. El compilador puede importar consultas, fórmulas, parámetros y máscaras del modelo. |
| Reporte nuevo | Objetivo, público, filtros, tablas y columnas con sus relaciones, formato y muestras ficticias. | Presenta un plan con las consultas y el aspecto del reporte. Tras acordarlo, entrega el Word y un `q_<consulta>.sql` por consulta. Usa `docs/PROMPT_IA_NUEVO_REPORTE.txt`. |

Para migraciones, el prompt marca la confianza del nombre con color de fuente. Verde es alta, amarillo media y violeta baja. Revisa nombres contra el diseño original. En las plantillas, el valor impreso puede heredar el color de fuente, así que normaliza los marcadores revisados según el diseño final. El **resaltado rojo** del compilador se reserva para errores de estructura de grupos.

El flujo es **Nuevo desde Word… → SQL → Problemas → Vista previa → Compilar → Paso a paso para APEX**. Si ya hay un proyecto abierto y solo cambia la plantilla, usa **Reemplazar Word**: valida el archivo nuevo y conserva el SQL y los ajustes existentes.

## Contrato práctico de la plantilla Word

Mantén un `.docx` con encabezado, cuerpo y pie. Usa tablas nativas de Word para la maquetación y para las filas de datos. Escribe las llaves y el tipo completos con sintaxis `{{TIPO:CONSULTA.COLUMNA}}`. Con un modelo de Reports cargado, algunos marcadores admiten el nombre del campo del RDF, como `F_…`. Comprueba su resolución en el compilador.

| Necesidad | Marcador y alcance |
|---|---|
| Valor único | `{{FIELD:Q.COLUMNA}}` lee la primera fila de Q. Una forma sin consulta como `{{FIELD:P_FILTRO}}` sirve para un parámetro o constante declarado. |
| Detalle | `{{COLUMN:Q.COLUMNA}}` identifica la fila que se repite por cada registro. Una sola fila de detalle por sección. |
| Total | `{{SUM:Q.IMPORTE}}`, `{{AVG:Q.IMPORTE}}` y `{{COUNT:Q.COLUMNA}}` se usan en filas de totales o grupo. Revisa si el alcance es el grupo o toda la tabla. |
| Formato del dato | Agrega la máscara Oracle tras `\|`, por ejemplo `{{COLUMN:Q.FECHA\|DD/MM/YYYY}}`. Si migras, la máscara del RDF puede completar la del campo. |
| Rótulo condicional | `{{LABEL_IF:Q.OBSERVACION\|Observación:}}` imprime el rótulo cuando la columna tiene valor. Agrega un `FIELD` junto a él si también debe salir el valor. |
| Títulos de una tabla | `{{TABLE_HEADER:Q}}` sale una vez al comienzo. `{{TABLE_HEADER_REPEAT:Q}}` se repite arriba cuando la tabla continúa. |
| Aperturas de grupo | `{{GROUP:Q.CATEGORIA}}` abre el grupo una vez. `{{GROUP_REPEAT:Q.CATEGORIA}}` repite su título al continuar en otra hoja. Las aperturas van del grupo externo al interno. Las filas de títulos sin marca que siguen a la apertura salen en cada grupo y se repiten al continuar; una fila con `{{GROUP:Q.CATEGORIA}}` sale solo al abrirlo. Cada fila decide por sí misma. |
| Cierres de grupo | `{{GROUP_END_BREAK:Q.CATEGORIA}}` abre el siguiente grupo en otra hoja. `{{GROUP_END_NO_BREAK:Q.CATEGORIA}}` continúa en la misma hoja según el espacio. Cierra del grupo interno al externo y elige el salto en cada nivel. El total general va en una fila sin marca debajo del último cierre y se imprime una vez, al final; una fila vacía justo debajo de `GROUP_END_NO_BREAK` es la separación entre grupos. Con un solo `GROUP_END_BREAK`, lo de abajo se repite en cada grupo: ahí el total general va entre el detalle y el cierre. Si una fila de totales queda entre el detalle y el cierre, **Problemas** avisa con `LAYOUT-TABLE-010`. |
| Pie por grupo o por reporte | `{{GROUP_BOTTOM:Q.CATEGORIA}}` ubica la tabla de pie asociada a un cierre de grupo. `{{REPORT_BOTTOM}}` desde un párrafo del cuerpo ubica el bloque al pie de la última hoja. |
| Mostrar u ocultar | `{{SHOW_IF_NONZERO:Q.A, Q.B}}` condiciona según los valores de columnas. En una fila de grupo se consideran sus sumas. `{{SHOW_IF_PARAM:MES='12'}}` condiciona una fila fija por un parámetro de texto. `{{HIDE_EMPTY}}` y `{{SHOW_EMPTY}}` se aplican a filas de grupo con las reglas del catálogo. |
| Paginación y encabezado | `{{PAGE}}` y `{{PAGES}}` van en encabezado o pie. `{{REPORT_TITLE}}`, `{{APP_USER}}` y `{{GENERATED_AT}}` rellenan el título, usuario y momento de generación. |
| Mantener contenido unido | Rodea el bloque con `{{KEEP}}` y `{{KEEP_END}}`. Consulta la ayuda de Insertar para tablas con columnas laterales y sus restricciones. |

Ejemplo de la demo. `demo/generado/q_cuotas.sql` devuelve `NRO_CUOTA`; una celda de detalle usa `{{COLUMN:CUOTAS.NRO_CUOTA}}`. Para diseños complejos, usa **Insertar → Ver más** y verifica la ubicación de cada marcador. La vista previa local no prueba los valores de fórmulas o condiciones Oracle.

## SQL que acompaña al Word

1. Nombra la consulta y el archivo de manera consistente. En la demo, `CUOTAS` corresponde a `q_cuotas.sql`. Los alias del `SELECT` deben coincidir con las columnas que menciona Word. En el proyecto, revisa la sección `queries` del `.report.json` y el archivo que indica.
2. Escribe una sola consulta `SELECT` o `WITH … SELECT` por archivo. Da alias a las expresiones, aplica filtros con binds y agrega `ORDER BY` cuando importe la secuencia. Antes de sumar, comprueba que un join no duplique el nivel de detalle.
3. Un filtro como el `:P_COD_ALUMNO` de la demo debe corresponder a un parámetro del proyecto y a un **Page Item** como `P71_COD_ALUMNO`. Confirma nombre, tipo y obligatoriedad. Si el filtro es opcional, contempla el nulo. Usa formatos explícitos al convertir fechas.
4. Cambia las consultas en **SQL** o en `generado/q_*.sql`. **+ Consulta** crea una nueva; **Eliminar** quita una creada después y borra su SQL; **Desactivar** conserva el SQL de una consulta importada del `.rdf` para recuperarla con **Reactivar**. El compilador también puede reconocer archivos `q_*.sql` y binds nuevos al guardar. Confirma los filtros detectados en **Proyecto → Page Items**.
5. En una migración, compara el SQL actual con la versión base (el SQL tal como se importó del `.rdf`) antes de tocar joins o totales. Algunas fórmulas o disparadores de Reports necesitan ajuste. Lee el detalle de la tarjeta y conserva el comportamiento esperado antes de aceptar una corrección.
6. Verifica que las tablas y funciones estén disponibles en el esquema que ejecuta la app. Ajusta origen o declara un objeto local solo si corresponde. Para revisar la consulta fuera del compilador, usa valores de prueba en el entorno autorizado.

Fragmento de la consulta `CUOTAS` de la demo:

```sql
SELECT c.nro_cuota,
       c.pension,
       c.servicios,
       c.pension + c.servicios AS total
  FROM pruebap_alumno_cuota c
 WHERE c.cod_alumno = :P_COD_ALUMNO
   AND c.estado = 'P'
 ORDER BY c.anio, c.nro_cuota
```

## Cálculos: columnas calculadas, datos del reporte y totales

Cuando una cuenta no conviene en el SQL, el proyecto la declara como cálculo. En el Word se usa como cualquier columna, siempre con la forma `CONSULTA.NOMBRE`. Se crean con **SQL → + Cálculo** o en **Proyecto → Cálculos**, y sirven en cualquier reporte, venga o no de Oracle Reports.

| Necesidad | Cálculo | En el Word |
|---|---|---|
| Una cuenta con los datos de cada fila (saldo = total − pagado) | **Columna calculada** de la consulta: se calcula en cada fila | `{{COLUMN:CUOTAS.SALDO}}` en la fila que se repite, o `{{FIELD:CUOTAS.SALDO}}` |
| Un valor que se calcula una sola vez (un porcentaje general, un texto con parámetros) | **Dato del reporte**, dueño `REPORTE` | `{{FIELD:REPORTE.PERIODO}}` |
| Sumar, contar, promediar, mínimo o máximo de una columna, para usarlo en otra cuenta | **Total con nombre** | `{{FIELD:CUOTAS.TOTAL_PAGADO}}` |
| Un saldo que va sumando fila a fila, que puede volver a cero cuando cambia una columna | **Total con nombre, acumulado** | `{{COLUMN:CUOTAS.ACUMULADO}}` |

- Si solo necesitas el total al pie de una tabla, no hace falta un cálculo: `{{SUM:CUOTAS.MONTO}}` basta.
- Cada columna calculada o dato del reporte tiene su archivo en `generado\calculos\` (por ejemplo `cuotas.saldo.sql`). Lleva solo la cuenta en PL/SQL, sin `SELECT` ni punto y coma: `NVL(:TOTAL, 0) - NVL(:PAGADO, 0)`. Si necesita varios pasos, escribe un bloque con sus variables antes de `BEGIN` y un `RETURN`. El compilador arma la función.
- Los nombres se leen con dos puntos. Una columna calculada lee las columnas de su fila, los parámetros, las constantes, los totales con nombre y los otros cálculos de su consulta o del reporte. Un dato del reporte no lee columnas, porque no tiene fila: usa un total con nombre.
- El nombre del cálculo no puede repetir una columna del `SELECT`, un parámetro, una constante ni otro cálculo. Una consulta no puede llamarse `REPORTE`.
- Sin acumular, un total con nombre vale lo de la tabla o el grupo donde está en el Word, como `SUM`.
- Los errores salen en **Problemas** con códigos `LAYOUT-CALC-…`: dicen qué nombre falta o no se puede leer y qué hacer.
- En las columnas que lee, el cálculo recibe como texto lo que no es claramente número o fecha en el `SELECT`. Oracle lo convierte solo en una cuenta numérica; si necesitas otra cosa, usa `TO_NUMBER` o `TO_DATE`.
- La vista previa local muestra datos inventados en los cálculos: el valor real se prueba en APEX.

## Archivos del proyecto

Cada reporte vive en su carpeta de trabajo; la demo se abre en `proyectos\demo\cuenta_academica\`. Allí están el Word y, después de compilar, `rpt_cuenta_academica.sql` y `apex_process.sql`. En `generado\` están `cuenta_academica.report.json`, un `q_*.sql` por consulta y los resultados de compilación (`layout.json`, `validation.json`). En una migración puede existir `codigo_reports\` con fórmulas convertidas; los cálculos del proyecto van en `calculos\`. `.versiones\` conserva las tres copias no permanentes más recientes, las permanentes y la última válida; una restauración crea una copia nueva del estado restaurado.

El `.report.json` se crea solo al cargar el Word y es JSON estricto: sin comentarios ni coma final. Sus claves:

| Clave | Contenido |
|---|---|
| `title` | Título del reporte (`{{REPORT_TITLE}}`), hasta 255 bytes |
| `file_name` | Nombre del PDF: letras, números, `_` o `-` |
| `queries` | Cada consulta y su archivo; en la demo, `"CUOTAS": "q_cuotas.sql"` |
| `parameters` | Un filtro por cada `:BIND` que no es columna de otra consulta: `name`, `item` (Page Item `P<página>_NOMBRE`), `type` (`VARCHAR2`, `NUMBER` o `DATE`), `required`, `format_mask` (obligatoria en `DATE`) y `default` |
| `constants` | Textos fijos de `{{FIELD:NOMBRE}}` que no son parámetro ni columna; en la demo, `"SISTEMA": "ACADEMIA DEMO"`. No declares `APP_USER` ni `GENERATED_AT` |
| `calculated` y `totals` | Los cálculos del proyecto (ver «Cálculos»). `calculated`: `"CUOTAS.SALDO": {"file": "calculos/cuotas.saldo.sql", "type": "NUMBER"}` (`NUMBER`, `VARCHAR2` o `DATE`). `totals`: `"CUOTAS.ACUMULADO": {"function": "SUM", "column": "MONTO", "running": true, "restart": ["ANIO"]}` (`SUM`, `COUNT`, `AVG`, `MIN` o `MAX`). Se crean y cambian desde la ventana. |
| `sql_names` | Solo en proyectos migrados: los nombres del SQL que el proyecto da a fórmulas, totales y columnas que Reports llama distinto que el `SELECT` (ver «Nombres del SQL y de Reports en el Word»); por ejemplo, `"CUOTAS.SALDO": "CF_SALDO"`. Los escribe **Word → Nombres del SQL**. |
| `custom_queries` y `disabled_queries` | Consultas creadas desde la aplicación y consultas importadas del `.rdf` que se desactivaron, respectivamente. Para editarlas, usa **SQL**. |
| `preview_fields` | Preferencias de datos ficticios de Vista previa. No cambian el SQL ni el PDF compilado. |
| `border_overrides` | Bordes de celdas de tablas de datos elegidos en **Vista previa → Bordes** (`null` = sin línea). Sí llegan al PDF. Cada ajuste apunta a una celda del Word por su ubicación y su texto; si la celda cambia, no se aplica y sale `LAYOUT-BORDER-003`. |
| `disposition` | Cómo entrega APEX el PDF: `attachment` (descarga), `inline` (misma pestaña) o `viewer` (pestaña nueva con `RPT_VISOR`) |
| `local_objects` | Tablas o funciones que están en el esquema de APEX a propósito: no se les exige el DB link del resto |
| `explicit` | Con `true`, una fila de tabla que el compilador tendría que deducir sin marca es un error en vez de un aviso |

No hay límite de filas: el volumen se controla con los filtros. Pruebe el reporte con los filtros vacíos antes de publicarlo. Un LOV no se lee de la página: la consulta debe devolver el texto que se imprime (`s.descripcion AS sede`), y el ID solo sirve para filtrar.

## Migración desde Oracle Reports

Al crear el proyecto con **Nuevo desde Word…**, adjunta el `.rdf`, el `.rex` de Reports 6i o el XML exportado en **Reporte original** para importar el Modelo de Datos, que contiene consultas, grupos, fórmulas, resúmenes, parámetros y máscaras.

- **Reports 6i.** Reports 6i no exporta XML, solo `.rex`. Si el equipo no tiene el `rwconverter` de Reports 12c pero sí `RWCON60` (Reports 6i), el compilador convierte el `.rdf` a `.rex` por su cuenta y lo lee. Si no encuentra ninguno de los dos (`REPORTS-001`), convierta el `.rdf` a `.rex` en Reports Builder 6i (**Archivo › Administración › Convertir**, destino REX) y elija el `.rex`. Un `.rex` dañado da `REPORTS-006` con la línea. Un código de Reports 6i que el compilador no conoce (otra función de resumen, otra condición de Data Link, una matriz) da `REPORTS-007` y queda pendiente: no se adivina.

- `{{AUTO:F_CAMPO}}` usa el nombre del campo del Paper Layout (o su origen) y el compilador elige el marcador según el modelo y la posición: fuera del detalle, `FIELD`; en la fila que se repite, `COLUMN`; bajo el detalle, un resumen pasa a `SUM`. Si hay más de una lectura posible, avisa con `LAYOUT-TOKEN-010` y no adivina: escriba el marcador explícito, que siempre tiene prioridad.
- Las fórmulas PL/SQL se convierten y quedan en `generado\codigo_reports\`. Lo que no se pudo convertir solo (por ejemplo, llamadas `SRW` que no tienen equivalente) aparece en **Problemas** (`LAYOUT-REPORTS-…`) con el archivo que hay que revisar.
- Los filtros de grupo simples (`TRUNC(:FORMULA) > 0`) y los marcos condicionados a un total de grupo (`:CS_TOTAL > 0`) se trasladan al PDF. La vista previa no los aplica, porque no ejecuta fórmulas: compruébelos en APEX.
- Los disparadores de campos y textos del RDF se comparan con el Word; la tarjeta de **Problemas** muestra el código original, lo que el compilador aplica y las opciones.
- Un `initialValue` literal del `.rdf` vuelve opcional el argumento del package; `apex_process.sql` marca esa línea con `-- comentable. Valor default: …`.
- Los nombres con tildes o eñes (`DEMOSTRACIÓN`) pasan a nombres internos sin ellas (`DEMOSTRACION`). En el Word sirven las dos formas.
- **DB links.** Si una tabla o función del reporte usa un DB link, todas las demás externas deben usarlo también (`LAYOUT-DBLINK-…`), salvo las declaradas en `local_objects`. En **Proyecto → Tablas y funciones**, marca los objetos concretos o usa **Seleccionar todas** (omite objetos locales), escribe esquema y DB link y pulsa **Aplicar a seleccionadas**. Deja vacío el componente que quieras quitar. **Restaurar desde el RDF** devuelve una función a su nombre original.

## Nombres del SQL y de Reports en el Word

Un Word migrado usa los nombres del diseño de Reports (`{{FIELD:F_96}}`, `{{COLUMN:CF_SALDO}}`). Con **Word → Nombres del SQL** (o, con la ventana angosta, **Word ▾ → Ver nombres del SQL**), cada marcador pasa a la forma `CONSULTA.NOMBRE` de las consultas del proyecto, la misma que usa un reporte hecho desde cero:

| En Reports | Con nombres del SQL |
|---|---|
| Campo o columna: `{{FIELD:F_96}}` | La columna del `SELECT`, con el formato del campo escrito: `{{FIELD:CUOTAS.NRO_CUOTA\|999,990.00}}` |
| Columna que Reports llama distinto que el `SELECT` (`NRO_SOL1`) | El alias del `SELECT`: `{{COLUMN:PRESTAMOS.NRO_SOL}}` |
| Fórmula, marcador de posición o total: `CF_SALDO`, `CP_TOTAL`, `CS_PAGOS` | Un nombre propio bajo su consulta, sin el prefijo: `CUOTAS.SALDO`, `CUOTAS.TOTAL`, `CUOTAS.PAGOS` |
| Fórmula que Reports calcula una sola vez para todo el reporte | Bajo `REPORTE`: `{{FIELD:REPORTE.PERIODO}}` |

- El reporte no cambia. Cada marcador cambiado guarda su nombre de Reports en una anotación oculta del Word, y el compilador sigue aplicando lo de su campo: repetirse en cada hoja, cortar el texto que no cabe y sus disparadores de formato. Antes de tocar el Word, comprueba que el resultado sea el mismo; si no lo es, no cambia nada.
- Los nombres nuevos de fórmulas, totales y columnas renombradas quedan en `sql_names` del `.report.json`. Valen en cualquier marcador, también en los que escribas después; **Insertar** los muestra con su nombre de Reports al lado. Si un nombre ya existe (una columna del `SELECT`, un cálculo), se agrega `_CALC`, `_TOTAL` o `_VALOR`.
- **Word → Nombres de Reports** devuelve cada marcador anotado a su nombre de Reports. Lo que escribiste nuevo con nombres del SQL se queda así, y también un marcador anotado que cambiaste por otro dato.
- `{{SHOW_IF_NONZERO:…}}` también pasa a nombres del SQL, pero no vuelve: con los dos nombres hace lo mismo.
- Si el Word tiene errores, primero corrígelos: el cambio necesita leerlo completo. Si el Word está abierto, la ventana pide guardarlo o descartar los cambios.
- Los problemas de `sql_names` salen con códigos `LAYOUT-NAMES-…`.

## Casos especiales

**Tablas lado a lado.** En párrafos propios, fuera de tablas: `{{COLUMNS:80,80|6}}` abre dos columnas de 80 mm separadas por 6 mm; `{{TABLE:A|1}}` dice que la siguiente tabla se llama A y va en la columna 1; `{{TABLE:C|2}}{{AFTER:A}}` pone C en la columna 2 y la hace esperar además al final de A (solo una tabla ya declarada de una columna vecina); `{{COLUMNS_END}}` cierra el grupo y lo que sigue espera a todas sus tablas. Las medidas van en milímetros, deben caber entre los márgenes y cada tabla debe caber en su columna: el motor no la achica. También sirven las columnas nativas de Word con saltos de columna. No use tablas flotantes ni anidadas.

**Imágenes.** Logos, firmas, sellos y fondos se guardan en APEX, en **Shared Components → Static Application Files**. En el Word, una imagen del tamaño deseado lleva en su **Texto alternativo** `static:` y el nombre exacto del archivo (`static:logo.png`); la ventana la pone con **Insertar → Imagen estática de APEX → Insertar…**, que muestra el catálogo de **Ajustes → Imágenes de APEX** (copias locales para ver la imagen en Word y en la vista previa; nunca pasan al PDF). A una imagen seleccionada solo le asigna el archivo. Se admiten JPG/JPEG y PNG; PNG necesita Oracle JVM y `rpt_zlib.sql` para conservar la transparencia. La imagen de Word solo define el lugar: el PDF toma el archivo de APEX. «En línea con el texto» ocupa su lugar en el párrafo; «Delante del texto» flota sobre el contenido; «Detrás del texto» queda de fondo. Para centrarla en una celda, centre el párrafo horizontalmente y la celda verticalmente; para una imagen flotante, alinéela al centro respecto de **Columna** y **Párrafo**. Obedece las mismas marcas que su párrafo (encabezado, `REPORT_BOTTOM`, `KEEP`, `GROUP_BOTTOM`, filas condicionales). El nombre puede contener `{{FIELD:...}}`, o `{{COLUMN:...}}` en una fila de datos. Si APEX no tiene el archivo, el PDF muestra su nombre en un recuadro gris punteado en su lugar. Para cambiar un logo, reemplace el archivo estático de APEX sin recompilar el reporte. La vista previa local muestra la copia del catálogo, o el nombre si no está; pruebe la imagen real en el PDF de APEX.

**Bordes.** Se conservan tipo, grosor y color de cada lado de cada celda (Diseño de tabla → Bordes y sombreado): continuo, puntos, guiones, punto y raya, doble y triple. Los estilos decorativos (ondas, relieves) se aproximan a continuo con `LAYOUT-BORDER-001`, y un color inválido pasa a negro con `LAYOUT-BORDER-002`. Para dobles y triples use al menos 1,5 y 2,5 pt. La vista previa aproxima algunos patrones: revíselos en el PDF de Oracle. La línea entre dos filas que se repiten no se ve en el Word (junta el borde de abajo de una fila con el de arriba de la siguiente): se elige en **Vista previa → Bordes**. En tablas de datos se guarda en `border_overrides`; en tablas fijas se escribe en el Word.

## Diagnósticos

Cada mensaje tiene un código `FAMILIA-NNN`. Los **errores** detienen la compilación; los **avisos** (por ejemplo `LAYOUT-INFER-…`, una fila que el compilador interpretó sin marca) no. La tarjeta de **Problemas** dice qué pasa, dónde y qué hacer; si la corrección es inequívoca, la propone. En la terminal, `diagnostico CODIGO` explica un código y `diagnostico --buscar "db link"` busca por texto.

| Familia | Tema | Dónde se explica |
|---|---|---|
| `LAYOUT-TOKEN`, `LAYOUT-TABLE`, `LAYOUT-INFER`, `LAYOUT-KEEP`, `LAYOUT-SHOWIF`, `LAYOUT-ROW-IF`, `LAYOUT-STYLE`, `LAYOUT-STRUCT`, `DOCX-…`, `OOXML`, `ZIP` | Marcadores, tablas, formato y estructura del Word | Contrato práctico de la plantilla Word |
| `LAYOUT-SIDE`, `LAYOUT-IMAGE`, `LAYOUT-BORDER` | Tablas laterales, imágenes y bordes | Casos especiales |
| `SQL`, `SQL-REV` | Consultas y su revisión | SQL que acompaña al Word |
| `PROJECT`, `LAYOUT-PROJECT` | El `.report.json` | Archivos del proyecto |
| `REPORTS`, `LAYOUT-REPORTS`, `LAYOUT-DBLINK` | Modelo de Oracle Reports y DB links | Migración desde Oracle Reports |
| `FILE`, `IO`, `GUIDE` | Archivos abiertos, permisos y carga del Word | [Manual de uso, paso 03](Manual_de_uso.md#03--carga-el-word-y-abre-el-proyecto) |

## Dónde actuar en el programa

- **Problemas** reúne diagnósticos del Word y observaciones de SQL. Usa **Ir al lugar en Word** cuando la tarjeta tenga origen. Revisa una propuesta antes de aplicarla.
- **SQL** permite seleccionar la consulta o el cálculo, editarlo, guardar con **Ctrl+S** y leer observaciones. **+ Cálculo** crea una columna calculada, un dato del reporte o un total con nombre. Los proyectos migrados pueden mostrar comparación con la versión base (el SQL importado del `.rdf`).
- **Vista previa** enseña datos ficticios en **Normal**, **Estrés** y **Extremo**. Permite resaltar datos, márgenes, tablas físicas del Word y tablas lógicas; simular reglas de visibilidad; cambiar la muestra de un campo; editar filas o rótulos del Word desde sus controles; y, con **Bordes**, elegir ancho, tipo y color (o quitar) las líneas de las celdas, copiarlas y pegarlas. Para verificar datos, filtros y fórmulas usa Oracle/APEX. Si Word está abierto y la opción está activada en **Ajustes**, la ventana se maximiza al entrar.
- **Insertar** muestra marcadores según la consulta y columna; los cálculos aparecen como columnas de su consulta (o de `REPORTE`), con su tipo entre paréntesis. Elige **Tipo de formato** y una máscara predefinida o **Personalizado**. Puedes copiar, insertar en el cursor de Word y preparar una tabla de datos. **Imagen estática de APEX → Insertar…** abre el catálogo de imágenes para poner un logo, firma, sello o fondo. Los grupos se resaltan por nivel al guardar con Word abierto.
- **Versiones** permite guardar, describir, comparar, restaurar, marcar como permanente o eliminar una copia no permanente. Las versiones solo se crean con **Guardar versión**: la herramienta no guarda ninguna por su cuenta, tampoco al restaurar. Antes de una modificación grande, guarda una versión con descripción. Para sustituir solo la plantilla del proyecto abierto, usa **Reemplazar Word**. En un proyecto migrado, **Nombres del SQL** y **Nombres de Reports** cambian los nombres de los marcadores del Word sin cambiar el reporte.
- **Proyecto** administra nombre, **Page Items**, **Cálculos**, fuentes y objetos del SQL según el proyecto. En **Archivos y APEX** están la carpeta y el asistente de publicación. **Ajustes** guarda en este equipo la disposición de Word, la maximización de Vista previa y su modo inicial. **Abrir la librería de imágenes…** muestra en una ventana las copias de Static Application Files: se agregan desde el Explorador y se renombran, editan en Paint, reemplazan o eliminan. **Exportar todos los packages…** primero valida cada proyecto (sin escribir en ellos) y muestra cuáles quedarían fuera, con su motivo y un botón para abrirlos; al aceptar, guarda en un solo `.sql` el package de los que compilan. No incluye la demo ni los `apex_process.sql`.

Los selectores de **Nuevo desde Word…**, **Reporte original** (RDF, REX o XML) y **Reemplazar Word** recuerdan carpetas independientes. Si la persona pregunta por un archivo que no aparece en el diálogo, indica primero qué selector está usando.

## Cómo resolver una duda

1. Identifica si la persona está preparando el Word, editando SQL, revisando **Problemas**, mirando **Vista previa**, usando **Versiones** o instalando en APEX. Da el botón o archivo concreto donde debe actuar.
2. Para una duda de sintaxis, consulta la tabla de marcadores de esta guía y, si tienes el repositorio, `markers.py` y el diagnóstico correspondiente. Para un resultado visual, pide el Word o una captura con datos ficticios y distingue lo que se observa de lo que solo se supone.
3. Si pregunta por datos reales, totales, filtros, permisos o errores de Oracle, pide el SQL, los Page Items y el mensaje exacto. La Vista previa usa datos ficticios; la comprobación final de esos puntos se hace en APEX.
4. Si la duda es sobre volver atrás, explica qué versión se guardó, qué archivos contiene y si es permanente. Al restaurar no se guarda el estado actual: recomienda guardar una versión antes. La de origen permanece.
5. Cierra con una acción que la persona pueda repetir y el resultado esperado. Si faltan datos, pregunta solo por los que cambian la respuesta.

Usa exclusivamente la demo `cuenta_academica` al dar ejemplos para documentación. Mantén los nombres y datos de otros proyectos fuera de archivos compartidos, capturas y respuestas destinadas a publicarse.

## Iterar en la conversación

Pide o utiliza estos cuatro datos en cada vuelta:

1. La última versión del Word que está validando la persona.
2. Qué esperaba que se imprimiera y qué ocurre ahora, con una captura o el lugar si es posible.
3. El mensaje exacto del compilador y el `SELECT` pertinente si intervienen aliases, filtros o sumas.
4. Qué puede cambiar la IA y qué debe preservar, por ejemplo títulos, ancho de columnas, totales y orden.

Si el fallo es de maquetación, devuelve primero una propuesta localizada en Word. Si el alias realmente debe cambiar, enumera el archivo SQL y los marcadores afectados. Después de cada ajuste, indica que se guarde el Word, se mire **Problemas**, se compruebe la vista previa y se vuelva a compilar cuando corresponda. Verifica totales y filtros con al menos un resultado normal y uno sin filas en APEX.

## Publicar y diagnosticar en APEX

- **Compilar** genera `rpt_<reporte>.sql` y `apex_process.sql`, además de `generado/layout.json` y `generado/validation.json`. El compilador local no instala objetos ni ejecuta la página.
- Abre **Paso a paso para APEX**. Instala `RPT_PDF` y `RPT_LAYOUT` en el *parsing schema* según la guía del esquema, y ejecuta el package del reporte cada vez que se regenere. Revisa que package y body queden **VALID**. `rpt_zlib.sql` aporta compresión y es obligatorio para imágenes PNG.
- **Ver en otra pestaña** usa `RPT_VISOR`, un servicio ORDS, la acción JavaScript del botón y un **Ajax Callback** con el nombre exacto. Copia los fragmentos del asistente.
- **Descargar** usa **Submit Page**, **Reload on Submit → Always** y un proceso PL/SQL asociado con **When Button Pressed**. Revisa el esquema de autorización para el proceso.
- Si el package queda **INVALID**, consulta `USER_ERRORS`. Si se abre la página sin datos, revisa los **Page Items** y la consulta con los mismos filtros. Si el botón no llama al callback, compara los nombres y las instrucciones del asistente. Si se pierde una modificación tras recompilar, reinstala el package y actualiza los fragmentos APEX que hayan cambiado.

Referencias de Oracle APEX 24.2. [Cargar scripts SQL](https://docs.oracle.com/en/database/oracle/apex/24.2/aeutl/creating-sql-script.html) y [Ajax con apex.server.process](https://docs.oracle.com/en/database/oracle/apex/24.2/aexjs/apex.server.html).
