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

El camino común es **Nuevo desde Word… → SQL → Problemas → Vista previa → Compilar → Paso a paso para APEX**. **Nuevo desde Oracle Reports…** puede crear un Word inicial desde el modelo, que luego se ajusta en Word.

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
| Aperturas de grupo | `{{GROUP:Q.CATEGORIA}}` abre el grupo una vez. `{{GROUP_REPEAT:Q.CATEGORIA}}` repite su título al continuar en otra hoja. Las aperturas van del grupo externo al interno. |
| Cierres de grupo | `{{GROUP_END_BREAK:Q.CATEGORIA}}` abre el siguiente grupo en otra hoja. `{{GROUP_END_NO_BREAK:Q.CATEGORIA}}` continúa en la misma hoja según el espacio. Cierra del grupo interno al externo y elige el salto en cada nivel. |
| Pie por grupo o por reporte | `{{GROUP_BOTTOM:Q.CATEGORIA}}` ubica la tabla de pie asociada a un cierre de grupo. `{{REPORT_BOTTOM}}` desde un párrafo del cuerpo ubica el bloque al pie de la última hoja. |
| Mostrar u ocultar | `{{SHOW_IF_NONZERO:Q.A, Q.B}}` condiciona según los valores de columnas. En una fila de grupo se consideran sus sumas. `{{SHOW_IF_PARAM:MES='12'}}` condiciona una fila fija por un parámetro de texto. `{{HIDE_EMPTY}}` y `{{SHOW_EMPTY}}` se aplican a filas de grupo con las reglas del catálogo. |
| Paginación y encabezado | `{{PAGE}}` y `{{PAGES}}` van en encabezado o pie. `{{REPORT_TITLE}}`, `{{APP_USER}}` y `{{GENERATED_AT}}` rellenan el título, usuario y momento de generación. |
| Mantener contenido unido | Rodea el bloque con `{{KEEP}}` y `{{KEEP_END}}`. Consulta la ayuda de Insertar para tablas con columnas laterales y sus restricciones. |

Ejemplo de correspondencia. `q_materiales.sql` devuelve el alias `ARTICULO`. La celda de detalle usa `{{COLUMN:MATERIALES.ARTICULO}}`. Para diseños complejos, usa **Insertar → Ver más** y verifica la ubicación de cada marcador. La vista previa local no prueba los valores de fórmulas o condiciones Oracle.

## SQL que acompaña al Word

1. Nombra la consulta y el archivo de manera consistente. `MATERIALES` corresponde a `q_materiales.sql`. Los alias del `SELECT` deben coincidir con las columnas que menciona Word. En el proyecto, revisa la sección `queries` del `.report.json` y el archivo que indica.
2. Escribe una sola consulta `SELECT` o `WITH … SELECT` por archivo. Da alias a las expresiones, aplica filtros con binds y agrega `ORDER BY` cuando importe la secuencia. Antes de sumar, comprueba que un join no duplique el nivel de detalle.
3. Un filtro como `:P_CATEGORIA` debe corresponder a un parámetro del proyecto y a un **Page Item** como `P42_CATEGORIA`. Confirma nombre, tipo y obligatoriedad. Si el filtro es opcional, contempla el nulo. Usa formatos explícitos al convertir fechas.
4. Cambia las consultas en la pestaña **SQL** o en `generado/q_*.sql`. El compilador puede reconocer consultas y binds nuevos al guardar. Confirma lo que detectó en **Proyecto → Page Items**.
5. En una migración, compara el SQL importado con el original antes de tocar joins o totales. Algunas fórmulas o disparadores de Reports necesitan ajuste. Lee el detalle de la tarjeta y conserva el comportamiento esperado antes de aceptar una corrección.
6. Verifica que las tablas y funciones estén disponibles en el esquema que ejecuta la app. Ajusta origen o declara un objeto local solo si corresponde. Para revisar la consulta fuera del compilador, usa valores de prueba en el entorno autorizado.

Patrón de consulta para una estructura hipotética:

```sql
SELECT m.articulo AS articulo,
       m.categoria AS categoria,
       m.unidades AS unidades
  FROM materiales m
 WHERE (:P_CATEGORIA IS NULL OR m.categoria = :P_CATEGORIA)
 ORDER BY m.categoria, m.articulo
```

## Dónde actuar en el programa

- **Problemas** reúne diagnósticos del Word y observaciones de SQL. Usa **Ir al lugar en Word** cuando la tarjeta tenga origen. Revisa una propuesta antes de aplicarla.
- **SQL** permite seleccionar la consulta, editarla, guardar con **Ctrl+S** y leer observaciones. Los proyectos migrados pueden mostrar comparación con la base.
- **Vista previa** enseña el diseño con datos inventados en **Normal**, **Estrés** y **Extremo**. Úsala para márgenes, textos largos, títulos y saltos de página. Para verificar datos, filtros y fórmulas usa Oracle/APEX.
- **Insertar** muestra marcadores según la consulta, columna y formato. Puede copiar, insertar en el cursor de Word y preparar una tabla de datos. Los grupos se resaltan por nivel al guardar con Word abierto.
- **Versiones** guarda un punto de retorno y permite comparar o restaurar. Guarda una nota antes de una modificación grande. Para reemplazar la plantilla completa, usa **Nuevo desde Word…** con el mismo nombre y revisa qué archivos se reemplazarán.
- **Proyecto** administra nombre, **Page Items**, fuentes y objetos del SQL según el proyecto. En **Archivos y APEX** se encuentran la carpeta y el asistente de publicación.

## Iterar en la conversación

Pide o utiliza estos cuatro datos en cada vuelta:

1. La última versión del Word que está validando la persona.
2. Qué esperaba que se imprimiera y qué ocurre ahora, con una captura o el lugar si es posible.
3. El mensaje exacto del compilador y el `SELECT` pertinente si intervienen aliases, filtros o sumas.
4. Qué puede cambiar la IA y qué debe preservar, por ejemplo títulos, ancho de columnas, totales y orden.

Si el fallo es de maquetación, devuelve primero una propuesta localizada en Word. Si el alias realmente debe cambiar, enumera el archivo SQL y los marcadores afectados. Después de cada ajuste, indica que se guarde el Word, se mire **Problemas**, se compruebe la vista previa y se vuelva a compilar cuando corresponda. Verifica totales y filtros con al menos un resultado normal y uno sin filas en APEX.

## Publicar y diagnosticar en APEX

- **Compilar** genera `rpt_<reporte>.sql` y `apex_process.sql`, además de `generado/layout.json` y `generado/validation.json`. El compilador local no instala objetos ni ejecuta la página.
- Abre **Paso a paso para APEX**. Instala `RPT_PDF` y `RPT_LAYOUT` en el *parsing schema* según la guía del esquema, y ejecuta el package del reporte cada vez que se regenere. Revisa que package y body queden **VALID**. `rpt_zlib.sql` aporta compresión cuando hay Java.
- **Ver en otra pestaña** usa `RPT_VISOR`, un servicio ORDS, la acción JavaScript del botón y un **Ajax Callback** con el nombre exacto. Copia los fragmentos del asistente.
- **Descargar** usa **Submit Page**, **Reload on Submit → Always** y un proceso PL/SQL asociado con **When Button Pressed**. Revisa el esquema de autorización para el proceso.
- Si el package queda **INVALID**, consulta `USER_ERRORS`. Si se abre la página sin datos, revisa los **Page Items** y la consulta con los mismos filtros. Si el botón no llama al callback, compara los nombres y las instrucciones del asistente. Si se pierde una modificación tras recompilar, reinstala el package y actualiza los fragmentos APEX que hayan cambiado.

Referencias de Oracle APEX 24.2. [Cargar scripts SQL](https://docs.oracle.com/en/database/oracle/apex/24.2/aeutl/creating-sql-script.html) y [Ajax con apex.server.process](https://docs.oracle.com/en/database/oracle/apex/24.2/aexjs/apex.server.html).
