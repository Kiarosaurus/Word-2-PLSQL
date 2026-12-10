# Manual de uso

Convierta un diseño en Word en un reporte PDF que se pueda ejecutar desde Oracle APEX 24.2. Si es la primera vez, siga el mapa de la sección 01. Si ya tiene el proyecto abierto, use el índice para ir directo a su tarea.

<!-- word:indice -->
## Índice

- [01 · Elija por dónde empezar](#01--elija-por-dónde-empezar)
- [02 · Prepare la plantilla Word](#02--prepare-la-plantilla-word)
  - [02.A · Migre un reporte de Oracle Reports](#02a--migre-un-reporte-de-oracle-reports)
  - [02.B · Cree un reporte desde una idea](#02b--cree-un-reporte-desde-una-idea)
- [03 · Cargue el Word y abra el proyecto](#03--cargue-el-word-y-abra-el-proyecto)
- [04 · Escriba o ajuste las consultas SQL](#04--escriba-o-ajuste-las-consultas-sql)
  - [04.A · Ajuste las consultas importadas](#04a--ajuste-las-consultas-importadas)
  - [04.B · Agregue las consultas nuevas](#04b--agregue-las-consultas-nuevas)
- [05 · Ajuste el Word en la misma conversación](#05--ajuste-el-word-en-la-misma-conversación)
- [06 · Revise Problemas y Vista previa](#06--revise-problemas-y-vista-previa)
- [07 · Use Insertar para colocar marcadores](#07--use-insertar-para-colocar-marcadores)
- [08 · Use Versiones y Proyecto](#08--use-versiones-y-proyecto)
- [09 · Compile y prepare la instalación](#09--compile-y-prepare-la-instalación)
- [10 · Ejecute el reporte en APEX](#10--ejecute-el-reporte-en-apex)
  - [10.A · Vea el PDF en una pestaña nueva](#10a--vea-el-pdf-en-una-pestaña-nueva)
  - [10.B · Descargue el PDF como archivo](#10b--descargue-el-pdf-como-archivo)
  - [10.C · Abra el PDF en la misma pestaña](#10c--abra-el-pdf-en-la-misma-pestaña)
- [11 · Instale el compilador en otro equipo](#11--instale-el-compilador-en-otro-equipo)
  - [11.A · Instale con Internet](#11a--instale-con-internet)
  - [11.B · Instale sin Internet](#11b--instale-sin-internet)
- [12 · Use la línea de comandos (opcional)](#12--use-la-línea-de-comandos-opcional)
- [13 · Si se quedó atascado](#13--si-se-quedó-atascado)

<!-- /word:indice -->

Las capturas de la biblioteca y del proyecto se tomaron con la demo ficticia de una cuenta académica. Los nombres y colores que aparezcan en su pantalla dependen de su plantilla y de la validación.

¿Quiere consultar a una IA sobre el compilador? Adjunte `docs/Guia_IA.md`. Para pedirle que genere un Word, use además el prompt de su ruta.

<!-- word:pagina -->
## 01 · Elija por dónde empezar

Abra `Abrir compilador.bat` desde la carpeta de la herramienta. En la biblioteca **Proyectos**, pulse **?** junto a **Nuevo desde Word…** para abrir la ayuda y copiar el prompt adecuado.

```mermaid
flowchart TD
    A["02.A · Migrar Oracle Reports<br/>Capturas del diseño y del PDF<br/>Prompt de plantilla"] --> A2["Word + RDF o XML<br/>si está disponible"]
    B["02.B · Crear desde una idea<br/>Objetivo, filtros y esquema<br/>Prompt de reporte nuevo"] --> B2["Word + consultas<br/>q_&lt;consulta&gt;.sql"]
    A2 --> C["03 · Nuevo desde Word<br/>Crear el proyecto"]
    B2 --> C
    C --> D["Completar o revisar SQL<br/>Corregir problemas<br/>Revisar vista previa"]
    D --> E["Compilar<br/>Paso a paso para APEX<br/>Ejecutar la página"]
```

*Figura 1. Las dos rutas llegan al mismo proyecto y siguen juntas hasta APEX.*

![Figura 2. El botón ? abre los dos caminos. Nuevo desde Word crea el proyecto cuando ya tiene el .docx.](capturas_manual/biblioteca.png)

*Figura 2. El botón ? abre los dos caminos. Nuevo desde Word crea el proyecto cuando ya tiene el .docx.*

**Si ya tiene su Word**, vaya a [03 · Cargue el Word](#03--cargue-el-word-y-abra-el-proyecto). Si va a retocar un proyecto, empiece en [05 · Ajuste el Word en la misma conversación](#05--ajuste-el-word-en-la-misma-conversación).

<!-- word:pagina -->
## 02 · Prepare la plantilla Word

### 02.A · Migre un reporte de Oracle Reports

![Figura 3. En la ayuda, elija Tengo el reporte en Oracle Reports.](capturas_manual/ayuda.png)

*Figura 3. En la ayuda, elija Tengo el reporte en Oracle Reports.*

1. En Reports Builder, abra el `.rdf` y entre a **Paper Layout**. Capture los encabezados, el detalle y los totales con zoom suficiente para leer los nombres técnicos, como `F_CODIGO`. Tome varias capturas si el diseño ocupa más de una pantalla.
2. Ejecute el reporte antiguo o abra su PDF y capture cómo queda impreso con datos. Incluya la primera página, una continuación y la página de firmas si cambian entre sí. Tape los datos que la IA no necesita ver.
3. En el compilador, pulse **Copiar el prompt** en esa ruta. Péguelo en una conversación que pueda leer imágenes y generar archivos. Adjunte las capturas e indique los detalles de impresión que importan, como una página por grupo, títulos repetidos o dónde van las firmas.
4. Descargue y abra el `.docx`. Contraste los nombres con el diseño de Reports. El color de fuente indica la confianza de la IA en el nombre. Verde es alta, amarillo media y violeta baja. Cuando termine la revisión, ponga en negro los marcadores que deban imprimirse en negro.

**Siguiente paso.** Pulse **Nuevo desde Word…** e importe el `.docx`. En **Reporte original**, elija el `.rdf` o el XML exportado para reutilizar consultas, parámetros, fórmulas y máscaras.

> **RECUERDE ·** Las capturas ayudan a reconstruir el diseño, pero el `.rdf` o XML permite importar la lógica del reporte. Revise siempre los nombres y los resultados antes de usar el Word generado.

<!-- word:pagina -->
### 02.B · Cree un reporte desde una idea

![Figura 4. Es un reporte nuevo incluye un prompt que le pide a la IA aclarar el objetivo antes de generar archivos.](capturas_manual/ruta-nueva.png)

*Figura 4. Es un reporte nuevo incluye un prompt que le pide a la IA aclarar el objetivo antes de generar archivos.*

1. Prepare el objetivo en una frase, quién lo usará, los filtros, las columnas, el orden y las sumas. Comparta la estructura de las tablas, un `DESCRIBE` o un `SELECT` de ejemplo. Puede añadir un boceto de la hoja o un ejemplo con datos ficticios.
2. Pulse **Copiar el prompt** de **Es un reporte nuevo**. Péguelo y añada su pedido al final. Puede practicar con la demo: «Quiero un estado de cuenta de alumnos con cuotas, importes y el filtro de código de alumno».
3. Revise el plan que la IA propone antes de pedirle el archivo. Compruebe la consulta que leerá cada tabla, los alias, los filtros y los totales. Conteste las preguntas que falten o corrija el alcance en esa misma conversación.
4. Pida el `.docx` y un `q_<consulta>.sql` por cada consulta. Si hará el SQL usted, pídale el Word y la lista exacta de alias y parámetros que espera.

**Siguiente paso.** Cargue el Word y complete las consultas en el proyecto.

<!-- word:pagina -->
## 03 · Cargue el Word y abra el proyecto

1. En **Proyectos**, pulse **Nuevo desde Word…** y seleccione el `.docx`.
2. En la ficha de creación, indique el número de página de APEX si ya lo conoce y, si quiere, una descripción. La página ayuda a nombrar los filtros; en la demo, el filtro `:P_COD_ALUMNO` corresponde a `P71_COD_ALUMNO`.
3. En **Reporte original**, elija el `.rdf` o `.xml` si está migrando. Déjelo vacío para un reporte nuevo. Pulse **Crear**.
4. Pulse **Abrir Word** para editar la plantilla del proyecto. Guarde con **Ctrl+S** y revise **Problemas**. Para encontrar un marcador de una tarjeta, use **Ir al lugar en Word**, cuando esté disponible.

Para sustituir la plantilla de un proyecto abierto, pulse **Reemplazar Word** y elija el `.docx` nuevo. El compilador lo revisa antes de reemplazar el anterior y guarda una versión para poder volver atrás. Conserva las consultas SQL, los Page Items y los ajustes del proyecto. Si el Word está abierto, la ventana le pide guardarlo o descartarlo antes del cambio. En la ventana plegada, **Abrir Word**, **Reemplazar Word** y **Acomodar Word** están dentro del menú **Word**; **Compilar** permanece visible.

El compilador recuerda por separado las últimas carpetas usadas para **Nuevo desde Word…**, **Reporte original** (RDF o XML) y **Reemplazar Word**. Cada selector vuelve a abrir en su propia carpeta.

> **ANTES DE SEGUIR ·** Guarde y cierre el Word que va a reemplazar. Así puede elegir con claridad qué versión conservar cuando aparezca el aviso.

![Figura 5. La parte superior muestra el estado, las pestañas y las acciones de Word y compilación.](capturas_manual/proyecto.png)

*Figura 5. La parte superior muestra el estado, las pestañas y las acciones de Word y compilación.*

La carpeta del proyecto contiene el Word y, después de compilar, el package del reporte y `apex_process.sql`. En `generado/` están el `.report.json` y los `q_*.sql` editables, además de los archivos que genera el compilador.

<!-- word:pagina -->
## 04 · Escriba o ajuste las consultas SQL

Abra **SQL**, elija el `q_*.sql` de la lista y edite su `SELECT`. Pulse **Guardar** o **Ctrl+S** dentro del editor.

### 04.A · Ajuste las consultas importadas

Parta de las consultas de Oracle Reports. Compruebe joins, filtros, parámetros y orden. Use la comparación con la base de migración cuando esté disponible.

### 04.B · Agregue las consultas nuevas

Pulse **+ Consulta**, escriba un nombre y edite el SQL en la misma ventana. La consulta aparece en el selector y en la paleta **Insertar**. Reemplace el ejemplo provisional por su `SELECT` y guárdelo. También puede copiar archivos `q_*.sql` a `generado/` desde **Proyecto → Abrir la carpeta**.

Para quitar una consulta creada después, selecciónela y pulse **Eliminar**. Para una consulta original, el botón dice **Desactivar**: se retira del reporte, pero conserva su SQL. Puede recuperarla con **Reactivar** en la lista de consultas desactivadas. Cada operación guarda antes una versión del proyecto.

### Compruebe las consultas

Revise las observaciones del editor y **Problemas**. Pruebe la consulta en Oracle con filtros de ejemplo y revise cuántas filas devuelve y a qué nivel corresponde cada fila.

![Figura 6. La pestaña SQL permite elegir, añadir, desactivar y editar consultas sin salir de la aplicación.](capturas_manual/sql.png)

*Figura 6. La pestaña SQL permite elegir, añadir, desactivar y editar consultas sin salir de la aplicación.*

**Del alias al Word.** En la demo, `q_cuotas.sql` corresponde a `CUOTAS`. Si el SQL devuelve `NRO_CUOTA`, una celda de detalle usa `{{COLUMN:CUOTAS.NRO_CUOTA}}`. Conserve el mismo nombre en el SQL y en Word. Mantenga un `SELECT` o `WITH … SELECT` por archivo, con `ORDER BY` si importa el orden. Confirme los filtros en **Proyecto → Page Items**.

> **RECUERDE ·** Si cambia un alias en SQL, busque y actualice el marcador correspondiente en Word antes de compilar.

Este fragmento de `q_cuotas.sql` muestra cómo la demo filtra por el alumno y ordena las cuotas:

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

<!-- word:pagina -->
## 05 · Ajuste el Word en la misma conversación

1. En **Versiones**, escriba una descripción breve y pulse **Guardar versión** antes de cambiar el diseño. En **Problemas**, copie el código y mensaje de la tarjeta, el texto del párrafo y una captura si ayuda a entender el fallo.
2. Vuelva al chat que generó el reporte. Adjunte el Word más reciente que esté usando y, si el problema afecta a datos, solo la consulta pertinente y sus alias. Incluya el resultado que esperaba ver y dónde aparece el fallo.
3. Pida un cambio concreto y un nuevo `.docx`. Si el cambio es pequeño, pulse **Abrir Word** y edite allí. Si recibe un archivo completo, abra el proyecto y pulse **Reemplazar Word**; seleccione el `.docx` nuevo y revise el resultado de la validación. El programa guarda una versión y conserva las consultas SQL, los Page Items y los ajustes.
4. Guarde, revise **Problemas** y compare **Vista previa** en **Normal** y **Estrés**. Si el resultado se desvió, compare versiones o recupere la anterior. Repita con un solo objetivo por vuelta hasta que el diseño y los nombres estén correctos.

### Un mensaje que puede reutilizar

```
Usa el último Word adjunto y conserva el diseño y los alias que ya validamos.
En Problemas aparece: [código, mensaje y lugar].
Ahora se ve: [resultado actual]. Debería verse: [resultado deseado].
Corrige solo esta parte. Si un alias debe cambiar, dime qué marcador
y qué archivo SQL corresponden. Entrega el Word revisado para validarlo.
```

**Para darlo por bueno**, revise que abra sin errores, que los encabezados y los cortes de hoja tengan sentido, y que las sumas y los filtros den el resultado esperado en APEX.

<!-- word:pagina -->
## 06 · Revise Problemas y Vista previa

![Figura 7. Vista previa de la demo con los tres modos y las opciones para resaltar datos, márgenes y tablas.](capturas_manual/vista-previa.png)

*Figura 7. Vista previa de la demo con los tres modos y las opciones para resaltar datos, márgenes y tablas.*

**Problemas** reúne los errores del Word y la revisión del SQL. Abra el detalle de una tarjeta para ver qué se detectó, dónde y qué puede corregir. Un aviso de inferencia indica una decisión que el lector dedujo. Una propuesta de corrección se aplica cuando usted la acepta.

Para revisar el diseño sin ejecutar Oracle:

1. Abra **Vista previa**. **Normal** muestra pocas filas; **Estrés**, 100 filas por consulta y textos largos; **Extremo**, 200 filas y textos de unas dos líneas. Cambie entre los tres botones y mire si caben los títulos, los importes y las tablas.
2. Marque **Márgenes** para ver el espacio disponible. **Resaltar tablas (Word)** señala las tablas físicas del documento; **Resaltar tablas (lógico)** separa las consultas y los grupos aunque compartan una tabla. Use **Abrir en grande** si necesita más espacio.
3. Marque **Resaltar datos** y pulse un valor ficticio. En el recuadro puede cambiar su muestra si el texto, número o fecha que se inventó no ayuda a revisar el formato. La preferencia se guarda para los tres modos. **Restaurar formato original** la quita. No cambia el SQL ni el PDF compilado.
4. Si una tabla tiene un botón con un ojo, púlselo para simular que su regla de visibilidad oculta datos. El resumen indica cuántas filas se omitieron. Púlselo de nuevo para recuperar la muestra completa.

Si Word está abierto y en **Ajustes** está activada la maximización, el compilador se amplía al entrar en Vista previa y vuelve junto a Word al salir. Los importes ficticios respetan las máscaras numéricas para evitar cifras irreales y `####`.

![Figura 8. Contornos de las tablas lógicas y editor de una fila existente.](capturas_manual/vista-previa-logica.png)

*Figura 8. Los contornos punteados separan los grupos lógicos; el recuadro permite editar la fila seleccionada.*

**Editar desde Vista previa.** Pulse el lápiz de una fila de títulos o de grupo para elegir si se repite al continuar en otra página. También puede pulsar un título fijo para cambiar su texto, o desplegar **Añadir rótulo en una celda de esta fila**. El botón **+** de una tabla de datos permite elegir un rótulo existente o abrir **Crear otra fila de títulos**. Revise las celdas propuestas, cambie sus textos y elija si la fila se repite. Al pulsar **Aplicar al Word**, se guarda una versión, se modifica el documento y se actualiza la Vista previa. Si el documento está abierto, el cambio también aparece allí.

La sangría del Word se aplica en Vista previa y en el PDF generado por el `RPT_LAYOUT` de esta versión. Para comparar con un PDF descargado de APEX, compruebe que ese motor esté actualizado en el esquema. El navegador puede dibujar la tipografía con pequeñas diferencias.

Los datos, las fórmulas, las condiciones y los permisos reales se verifican al ejecutar el reporte en Oracle APEX.

> **OJO ·** Vista previa usa datos ficticios. Un diseño correcto aquí todavía necesita la prueba con datos y permisos reales en APEX.

<!-- word:pagina -->
## 07 · Use Insertar para colocar marcadores

![Figura 9. Elija consulta y columna. Cada tarjeta presenta el marcador, dónde va y qué hace.](capturas_manual/insertar.png)

*Figura 9. Elija consulta y columna. Cada tarjeta presenta el marcador, dónde va y qué hace.*

1. Pulse **Abrir Word** y ponga el cursor en el párrafo o la celda donde irá el marcador. En **Insertar**, elija **Consulta** y **Columna**. Si necesita una máscara, elija el **Tipo de formato** (número, fecha o fecha y hora) y después una de sus opciones. **Personalizado** permite escribir una máscara propia.
2. Pulse **Insertar** o **Copiar**. `FIELD` sirve para un valor aislado y `COLUMN` para la fila de detalle que se repite. Abra la ayuda de la categoría si duda sobre el lugar o el alcance.
3. Para crear una tabla de datos, prepare un párrafo en blanco fuera de las tablas. Use **Insertar la tabla en Word** al pie de la pestaña.
4. Cuando tenga grupos anidados, abra **Cierres de grupo**. Coloque una fila de cierre por nivel, del interno al externo, y elija el salto en cada uno. Al guardar se resaltan las marcas de grupo por nivel. El rojo señala problemas de estructura.

### Coloque un logo, firma o sello desde APEX

1. En su aplicación APEX, abra **Shared Components → Static Application Files** y suba el archivo JPG o PNG. Anote el nombre exacto, incluidas las mayúsculas, los espacios y la extensión. Para usar PNG, el esquema necesita Oracle JVM y `sql/rpt_zlib.sql` instalado.
2. En Word, sitúe el cursor en la celda o el párrafo y use **Insertar → Imágenes**. Elija una imagen de referencia y déle el tamaño que debe ocupar en el PDF. Si la quiere centrada en una celda, centre el párrafo horizontalmente y, en la alineación de la celda, elija **Centro** vertical.
3. Abra el **Texto alternativo** de la imagen. En la pestaña **Insertar** del compilador, busque **Imagen estática de APEX**, escriba el nombre del archivo y pulse **Copiar texto alternativo**. Péguelo en Word: por ejemplo, `static:logo.png`. Pulse **?** junto al título si necesita ver las opciones de posición.
4. Si la imagen va delante o detrás del texto, elija esa opción en Word y alinéela respecto de **Columna** y **Párrafo**. Guarde el Word, compile e instale los motores actualizados. La Vista previa local muestra el lugar reservado; compruebe la imagen real al abrir el PDF desde APEX.

> **RECUERDE ·** El PDF lee el archivo de la aplicación APEX activa. Si cambia el logo en Static Application Files y conserva el mismo nombre, el próximo PDF usará el nuevo archivo sin recompilar el reporte.

<!-- word:pagina -->
## 08 · Use Versiones y Proyecto

![Figura 10. Revise el tamaño y la descripción de cada versión; puede conservarla permanentemente o eliminarla.](capturas_manual/versiones.png)

*Figura 10. Revise el tamaño y la descripción de cada versión; puede conservarla permanentemente o eliminarla.*

**Versiones.** Guarde un punto de retorno antes de cambiar el Word o los filtros. Cada copia muestra su tamaño y admite una descripción editable para reconocerla. Puede marcar una copia como **Permanente** para conservarla fuera de la rotación, o eliminar una copia no permanente tras revisar la confirmación. Al restaurar una versión anterior, el estado restaurado se guarda como una versión nueva con la fecha actual; la copia de origen no cambia. El compilador también guarda versiones en operaciones que reemplazan archivos y al compilar sin errores. Los proyectos migrados pueden tener una versión base permanente para comparar el SQL y añadirle una descripción.

![Figura 11. En Proyecto puede cambiar la descripción y revisar los Page Items del reporte.](capturas_manual/configuracion.png)

*Figura 11. En Proyecto puede cambiar la descripción y revisar los Page Items del reporte.*

**Proyecto.** Confirme el nombre de la carpeta, la página asociada a los filtros y sus **Page Items**. Las secciones de tablas, funciones, objetos locales y disparadores aparecen según lo que se encuentre en el proyecto. En **Tablas y funciones**, escriba el esquema y el DB link deseados, marque los objetos o use **Seleccionar todas** y pulse **Aplicar a seleccionadas**. Dejar uno de los campos vacío aplica el nombre sin esa parte; la confirmación muestra un ejemplo antes de cambiar el SQL. **Seleccionar todas** omite los objetos locales, que puede marcar individualmente. En **Archivos y APEX** puede abrir la carpeta, copiar el proceso o volver a la guía de despliegue.

![Figura 12. Ajustes reúne la disposición de ventanas, el modo inicial de Vista previa y los datos de contacto.](capturas_manual/ajustes.png)

*Figura 12. Ajustes reúne la disposición de ventanas, el modo inicial de Vista previa y los datos de contacto.*

**Ajustes.** Decida si Word se acomoda junto al compilador, si Vista previa se maximiza cuando Word está abierto y qué modo de datos ficticios se carga al abrir un proyecto. Estos ajustes se guardan en este equipo. Aquí también encontrará los datos de contacto para consultas.

<!-- word:pagina -->
## 09 · Compile y prepare la instalación

1. Guarde los cambios en Word y en SQL. Revise **Problemas** y pulse **Compilar**.
2. Confirme **Compilado sin errores**. El archivo `rpt_<reporte>.sql` lleva el diseño y las consultas que se ejecutan en Oracle. `apex_process.sql` lleva el código de la página. La compilación local prepara ambos archivos.
3. Pulse **Paso a paso para APEX**. El asistente muestra qué instalar, qué copiar y qué verificar para ese proyecto.

![Figura 13. El resultado de compilación lista los archivos y abre la guía específica de APEX.](capturas_manual/compilar.png)

*Figura 13. El resultado de compilación lista los archivos y abre la guía específica de APEX.*

**Prepare el esquema una sola vez.** Confirme con quien administra APEX el *parsing schema* de la aplicación. Instale allí `RPT_PDF` y `RPT_LAYOUT` en el orden de la guía. Con SQLcl o SQL Developer puede usar `sql/install.sql`. En **SQL Workshop → SQL Scripts**, suba y ejecute los archivos que la guía enumera. `rpt_zlib.sql` necesita Oracle JVM: es obligatorio si el reporte usa imágenes PNG; sin él, los PDF sin PNG siguen funcionando. Para abrir el PDF en otra pestaña, la guía también pide `rpt_visor.sql` y ORDS habilitado.

> **ANTES DE SEGUIR ·** Instale los objetos en el mismo esquema que usa la aplicación APEX. Después ejecute el package de este reporte y compruebe que quede **VALID**.

**Cada vez que cambie el reporte**, ejecute el nuevo `rpt_<reporte>.sql` en el esquema correcto y confirme que el package y el body estén **VALID**. Si cambió el código del proceso o del botón, copie también su versión nueva.

<!-- word:pagina -->
## 10 · Ejecute el reporte en APEX

![Figura 14. El selector del asistente cambia las instrucciones según cómo se abrirá o descargará el PDF.](capturas_manual/apex.png)

*Figura 14. El selector del asistente cambia las instrucciones según cómo se abrirá o descargará el PDF.*

Abra la página en **Page Designer** y cree los **Page Items** que enumera el asistente con los nombres exactos. Verifique los permisos de la página y del proceso. Elija en el asistente cómo se entregará el PDF.

### 10.A · Vea el PDF en una pestaña nueva

Cree el botón **VER** con **Defined by Dynamic Action**. En su acción **Click** use **Execute JavaScript Code** y copie el JavaScript de la guía. En **Processing → Ajax Callback**, cree un proceso **Execute Code** en PL/SQL con el nombre y el código que indica el asistente.

### 10.B · Descargue el PDF como archivo

Cree el botón **DESCARGAR** con **Submit Page**. En la página configure **Reload on Submit → Always**. Cree el proceso PL/SQL en **Processing → Processes**, asócielo al botón con **When Button Pressed** y pegue el código de descarga que indica el asistente.

### 10.C · Abra el PDF en la misma pestaña

Use **Submit Page** y **Reload on Submit → Always**. Cree el proceso PL/SQL en **Processing → Processes**, asócielo al botón con **When Button Pressed** y pegue el código que indica el asistente para esta opción.

### Pruebe el resultado

Ejecute la página, pruebe una combinación de filtros que devuelva datos y otra sin filas. Abra el PDF y compruebe los totales, encabezados y firmas. Pruebe además el acceso con un usuario sin permiso.

Si el botón falla, vuelva al asistente y abra **Si algo falla**. Un objeto **INVALID**, un *Page Item* mal nombrado y un Ajax Callback cuyo nombre difiere del JavaScript se corrigen en lugares distintos. La guía del proyecto muestra el nombre y el código esperados.

<!-- word:pagina -->
## 11 · Instale el compilador en otro equipo

Necesita Windows 10 u 11 con Microsoft Word y Python 3.12 o superior de 64 bits (al instalarlo, marque «Add python.exe to PATH»). Descargue y extraiga el ZIP de la rama del compilador en GitHub, o prepare un ZIP de los archivos del commit actual con `git archive --format=zip --output=../compilador-apex.zip HEAD`. Los proyectos de trabajo y los registros locales quedan en el equipo de origen.

### 11.A · Instale con Internet

Abra `Abrir compilador.bat` en la copia limpia. La primera vez crea la carpeta `.venv` e instala lo que necesita. Las siguientes abre la ventana directamente.

### 11.B · Instale sin Internet

En un equipo con conexión y con la **misma versión de Python**, ejecute `scripts\Preparar dependencias.bat` en la copia limpia. Guarda las dependencias en `vendor\wheels` y anota la versión usada en `vendor\wheels\PYTHON_VERSION.txt`. Transfiera esa copia y su carpeta `vendor\wheels` al equipo sin conexión. `Abrir compilador.bat` instala desde ahí sin usar la red.

### Si la ventana no se abre

La ventana usa Microsoft Edge WebView2, que viene con Windows actualizado. Si falta, un aviso lo dice y puede usar la [línea de comandos](#12--use-la-línea-de-comandos-opcional).

<!-- word:pagina -->
## 12 · Use la línea de comandos (opcional)

Todo lo de la ventana también se puede hacer desde la terminal, por ejemplo para automatizar. Desde la carpeta del compilador:

```
.venv\Scripts\python.exe scripts\launch_compiler.py validar --project "demo\generado\cuenta_academica.report.json"
.venv\Scripts\python.exe scripts\launch_compiler.py compilar --help
```

`--project` acepta la carpeta del proyecto, su `.report.json` o su Word. Cada comando explica sus opciones con `--help`.

| Comando | Para qué |
|---|---|
| `validar` | Revisa el Word, el SQL y el proyecto sin escribir nada. `--compatible` acepta aproximaciones como avisos; `--corregir` crea `<plantilla>.revision.docx` con las correcciones inequívocas y la usa como plantilla (antes guarda una versión) |
| `compilar` | Genera el package y `apex_process.sql`. `--salida CARPETA` los deja en otra carpeta; `--aceptar-sql` compila aunque la revisión del SQL marque columnas que no encuentra |
| `proyecto crear` | Crea un proyecto desde un Word (`--word`, con `--reports` opcional para importar el RDF o XML) o desde archivos SQL |
| `proyecto sincronizar` | Agrega al proyecto lo que pide el Word y falta |
| `items` | Lista los Page Items; `--pagina 71` cambia la página de todos, como en la demo |
| `origenes tablas` / `origenes funciones` | Esquema y DB link de cada tabla o función |
| `versiones` | Lista, guarda, compara o restaura versiones |
| `revisar-sql` | Revisa el SQL contra las columnas que usa el Word |
| `vista-previa` | Escribe la vista previa en HTML (`--abrir`) |
| `marcadores` | Lista los marcadores con su uso |
| `diagnostico` | Explica un código (`diagnostico LAYOUT-TOKEN-007`) o busca por texto (`--buscar`) |
| `temporales` | Lista los archivos temporales; `--borrar` los elimina |

Con `--json`, la salida es un único objeto JSON con `ok`, `exit`, `diagnostics` y `data`. El código de salida es 0 si todo salió bien, 1 si hay errores en la plantilla, el proyecto o el SQL, 2 si el comando está mal escrito, 3 si no se pudo leer o escribir un archivo (por ejemplo, el Word abierto) y 4 ante un error interno (repita con `--debug`).

<!-- word:pagina -->
## 13 · Si se quedó atascado

| Lo que ve | Vaya a | Primer paso |
|---|---|---|
| Todavía no tiene un Word | [02 · Prepare la plantilla](#02--prepare-la-plantilla-word) | Elija la ruta de migración o la de reporte nuevo en la ayuda **?**. |
| Ya tiene un Word y no sabe dónde cargarlo | [03 · Cargue el Word](#03--cargue-el-word-y-abra-el-proyecto) | Pulse **Nuevo desde Word…** en **Proyectos**. |
| Cambió un Word completo de un proyecto abierto | [05 · Ajuste el Word](#05--ajuste-el-word-en-la-misma-conversación) | Pulse **Reemplazar Word**. El selector recuerda su propia carpeta. |
| Aparece un error o un aviso | [06 · Revise Problemas](#06--revise-problemas-y-vista-previa) | Abra la tarjeta y lea el lugar y la acción sugerida. |
| El diseño no cabe en la hoja | [06 · Revise Vista previa](#06--revise-problemas-y-vista-previa) | Pruebe **Estrés**, **Márgenes** y **Resaltar tablas (Word)**. |
| Falta un dato o una consulta | [04 · Ajuste el SQL](#04--escriba-o-ajuste-las-consultas-sql) | Compare el alias del `SELECT` con el marcador del Word. |
| Ya compiló y el PDF de APEX no cambia | [09 · Prepare la instalación](#09--compile-y-prepare-la-instalación) | Ejecute de nuevo `rpt_<reporte>.sql` en el esquema correcto. |

Si la tarjeta no basta, adjunte a una IA [Guía para IA](Guia_IA.md), el código del problema y el Word o SQL pertinente. Use datos ficticios al compartir ejemplos.
