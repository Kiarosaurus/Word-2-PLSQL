# Manual de uso

Con esta herramienta conviertes un diseño hecho en Word en un reporte PDF que se abre desde Oracle APEX 24.2. ¿Es tu primera vez? Sigue el mapa de la [sección 01](#01--elige-por-dónde-empezar). ¿Ya tienes un proyecto abierto? Salta directo a lo que necesitas con el índice.

### Antes de empezar

Las capturas usan la demo de una cuenta académica, con datos inventados. En tu pantalla verás los nombres y colores de tu propia plantilla.

¿Quieres preguntarle algo a una IA sobre el compilador? Adjúntale `docs/Guia_IA.md`. Si además quieres que te arme un Word, pásale también el prompt de tu ruta.

<!-- word:iconos -->

<!-- word:pagina -->
<!-- word:indice -->
## Índice

- [01 · Elige por dónde empezar](#01--elige-por-dónde-empezar)
- [02 · Prepara la plantilla Word](#02--prepara-la-plantilla-word)
  - [02.A · Migra un reporte de Oracle Reports](#02a--migra-un-reporte-de-oracle-reports)
  - [02.B · Crea un reporte desde una idea](#02b--crea-un-reporte-desde-una-idea)
- [03 · Carga el Word y abre el proyecto](#03--carga-el-word-y-abre-el-proyecto)
- [04 · Escribe o ajusta las consultas SQL](#04--escribe-o-ajusta-las-consultas-sql)
  - [04.A · Ajusta las consultas importadas](#04a--ajusta-las-consultas-importadas)
  - [04.B · Agrega consultas nuevas](#04b--agrega-consultas-nuevas)
  - [04.C · Haz cuentas con cálculos](#04c--haz-cuentas-con-cálculos)
- [05 · Ajusta el Word en la misma conversación](#05--ajusta-el-word-en-la-misma-conversación)
- [06 · Revisa Problemas y Vista previa](#06--revisa-problemas-y-vista-previa)
- [07 · Usa Insertar para colocar marcadores](#07--usa-insertar-para-colocar-marcadores)
- [08 · Usa Versiones y Proyecto](#08--usa-versiones-y-proyecto)
- [09 · Compila y prepara la instalación](#09--compila-y-prepara-la-instalación)
- [10 · Ejecuta el reporte en APEX](#10--ejecuta-el-reporte-en-apex)
  - [10.A · Ver el PDF en una pestaña nueva](#10a--ver-el-pdf-en-una-pestaña-nueva)
  - [10.B · Descargar el PDF como archivo](#10b--descargar-el-pdf-como-archivo)
  - [10.C · Abrir el PDF en la misma pestaña](#10c--abrir-el-pdf-en-la-misma-pestaña)
- [11 · Instala el compilador en otro equipo](#11--instala-el-compilador-en-otro-equipo)
  - [11.A · Con Internet](#11a--con-internet)
  - [11.B · Sin Internet](#11b--sin-internet)
- [12 · Usa la línea de comandos (opcional)](#12--usa-la-línea-de-comandos-opcional)
- [13 · ¿Te quedaste atascado?](#13--te-quedaste-atascado)
- [Hoja de trucos](#hoja-de-trucos)

<!-- /word:indice -->

<!-- word:pagina -->
<!-- word:parte 1 · Empieza aquí · Elige tu camino y consigue tu plantilla Word. -->
## 01 · Elige por dónde empezar

<!-- word:capitulo Saber qué hay en la carpeta de la herramienta | Abrir el compilador con `Abrir compilador.bat` | Elegir entre migrar un reporte o crear uno nuevo -->

**Desde dónde partes.** Todo empieza en la **carpeta de la herramienta**: la carpeta que te pasaron y que copiaste o descomprimiste en tu equipo, por ejemplo `D:\Compilador`. Ahí está el archivo que abre el compilador y ahí se guardan tus reportes. No hay que instalar un programa aparte.

![Figura 1. La carpeta de la herramienta: empiezas por Abrir compilador.bat y tus reportes quedan en proyectos, uno por carpeta.](capturas_manual/carpeta-herramienta.png)

*Figura 1. Empiezas por Abrir compilador.bat. Tus reportes se guardan en proyectos, cada uno en su carpeta; lo gris es interno y no se toca.*

**Abre el compilador.**

1. Abre la carpeta de la herramienta en el Explorador de archivos de Windows.
2. Haz doble clic en `Abrir compilador.bat`. Es el archivo con ícono de engranaje y tipo «Archivo por lotes de Windows». Si tu Windows oculta las extensiones, lo ves como `Abrir compilador`. No lo abras con el Bloc de notas ni con **Editar**: así solo verías su texto.
3. La primera vez en un equipo se abre una ventana negra que dice «Preparando el compilador en este equipo (solo la primera vez)...». Espera: instala lo que hace falta y puede tardar unos minutos. Si avisa que falta Python, sigue [11 · Instala el compilador en otro equipo](#11--instala-el-compilador-en-otro-equipo). Las siguientes veces la ventana del compilador se abre directo.
4. Se abre la ventana **Proyectos**. Pulsa **?** al lado de **Nuevo desde Word…**: ahí está la ayuda y el prompt que te toca copiar.

> **OJO ·** Tus reportes no se guardan donde tenías el Word ni el `.rdf`. Con **Nuevo desde Word…** el compilador copia el Word a `proyectos`, en una carpeta nueva, e importa las consultas del `.rdf` si lo eliges. Desde ahí trabajas siempre en esa copia.

```mermaid
flowchart TD
    A["02.A · Migrar Oracle Reports<br/>Capturas del diseño y del PDF<br/>Prompt de plantilla"] --> A2["Word + RDF o XML<br/>si está disponible"]
    B["02.B · Crear desde una idea<br/>Objetivo, filtros y esquema<br/>Prompt de reporte nuevo"] --> B2["Word + consultas<br/>q_&lt;consulta&gt;.sql"]
    A2 --> C["03 · Nuevo desde Word<br/>Crear el proyecto"]
    B2 --> C
    C --> D["Completar o revisar SQL<br/>Corregir problemas<br/>Revisar vista previa"]
    D --> E["Compilar<br/>Paso a paso para APEX<br/>Ejecutar la página"]
```

*Figura 2. Los dos caminos llegan al mismo proyecto y de ahí siguen juntos hasta APEX.*

![Figura 3. El botón ? te muestra los dos caminos. Con Nuevo desde Word creas el proyecto cuando ya tienes el .docx.](capturas_manual/biblioteca.png)

*Figura 3. El botón ? te muestra los dos caminos. Con Nuevo desde Word creas el proyecto cuando ya tienes el .docx.*

**¿Ya tienes tu Word?** Ve a [03 · Carga el Word](#03--carga-el-word-y-abre-el-proyecto). ¿Vas a retocar un proyecto que ya existe? Empieza en [05 · Ajusta el Word en la misma conversación](#05--ajusta-el-word-en-la-misma-conversación).

<!-- word:pagina -->
## 02 · Prepara la plantilla Word

<!-- word:capitulo Pedirle a una IA el Word de un reporte de Oracle Reports | Armar un reporte nuevo desde una idea | Revisar lo que te entrega la IA -->

### 02.A · Migra un reporte de Oracle Reports

![Figura 4. En la ayuda, elige Tengo el reporte en Oracle Reports.](capturas_manual/ayuda.png)

*Figura 4. En la ayuda, elige Tengo el reporte en Oracle Reports.*

1. En Reports Builder, abre el `.rdf` y entra a **Paper Layout**. Toma capturas de los encabezados, el detalle y los totales, con zoom suficiente para leer los nombres técnicos (como `F_CODIGO`). Si el diseño no entra en una pantalla, toma varias.
2. Ejecuta el reporte antiguo o abre su PDF y captura cómo sale impreso con datos: la primera página, una de continuación y la de firmas, si cambian. Tapa los datos que la IA no necesita ver.
3. En el compilador, pulsa **Copiar el prompt** de esa ruta. Pégalo en un chat que lea imágenes y genere archivos, adjunta las capturas y cuéntale lo importante de la impresión: una página por grupo, títulos que se repiten o dónde van las firmas.
4. Descarga el `.docx` y ábrelo. Compara los nombres con el diseño de Reports. El color de cada marcador te dice qué tan segura está la IA del nombre: verde es alta, amarillo media y violeta baja. Al terminar de revisar, pon en negro los marcadores que se deban imprimir en negro.

**Siguiente paso.** Pulsa **Nuevo desde Word…** y elige el `.docx`. En **Reporte original**, elige el `.rdf`, el `.rex` de Reports 6i o el XML exportado: así el compilador aprovecha sus consultas, parámetros, fórmulas y máscaras.

> **RECUERDA ·** Las capturas sirven para dibujar el diseño, pero la lógica del reporte sale del `.rdf`, del `.rex` o del XML. Revisa siempre los nombres y los resultados antes de usar el Word que te dio la IA.

### 02.B · Crea un reporte desde una idea

![Figura 5. Es un reporte nuevo trae un prompt que hace que la IA aclare el objetivo antes de generar archivos.](capturas_manual/ruta-nueva.png)

*Figura 5. Es un reporte nuevo trae un prompt que hace que la IA aclare el objetivo antes de generar archivos.*

1. Ten listo el objetivo en una frase, quién lo va a usar, los filtros, las columnas, el orden y las sumas. Comparte la estructura de las tablas: un `DESCRIBE` o un `SELECT` de ejemplo. Si tienes un boceto de la hoja o un ejemplo con datos inventados, súmalo.
2. Pulsa **Copiar el prompt** de **Es un reporte nuevo**, pégalo y escribe tu pedido al final. Para practicar con la demo: «Quiero un estado de cuenta de alumnos con cuotas, importes y el filtro de código de alumno».
3. Antes de pedir el archivo, revisa el plan que te propone la IA: qué consulta lee cada tabla, los alias, los filtros y los totales. Responde lo que te pregunte o corrige el alcance en el mismo chat.
4. Pide el `.docx` y un `q_<consulta>.sql` por cada consulta. Si el SQL lo vas a escribir tú, pídele solo el Word y la lista exacta de alias y parámetros que espera.

**Siguiente paso.** Carga el Word y completa las consultas en el proyecto.

> **CONSEJO ·** Un plan bien revisado te ahorra varias vueltas. Si algo del plan no te convence, corrígelo antes de pedir el Word.

<!-- word:pagina -->
<!-- word:parte 2 · Arma tu reporte · Carga el Word, escribe el SQL y deja el diseño a punto. -->
## 03 · Carga el Word y abre el proyecto

<!-- word:capitulo Crear el proyecto desde tu `.docx` | Reemplazar el Word sin perder tu SQL | Ordenar y borrar proyectos -->

1. En **Proyectos**, pulsa **Nuevo desde Word…** y elige el `.docx`.
2. En la ficha de creación, escribe el número de página de APEX si ya lo sabes y, si quieres, una descripción. La página ayuda a nombrar los filtros: en la demo, el filtro `:P_COD_ALUMNO` es `P71_COD_ALUMNO`.
3. En **Reporte original**, elige el `.rdf`, `.rex` o `.xml` si estás migrando. Si es un reporte nuevo, déjalo vacío. Pulsa **Crear**.
4. Pulsa **Abrir Word** para editar la plantilla. Guarda con **Ctrl+S** y mira **Problemas**. Para llegar al lugar de un problema en el Word, usa **Ir al lugar en Word** (cuando aparezca).

> **DATO TÉCNICO ·** Reports 6i no convierte a XML. Si tu equipo solo tiene Reports 6i, elige igual el `.rdf`: el compilador lo convierte a `.rex` con RWCON60. Si no encuentra RWCON60, conviértelo tú en Reports Builder 6i (**Archivo › Administración › Convertir**, destino REX) y elige el `.rex`.

**¿Te llegó un Word nuevo para un proyecto que ya tienes?** Ábrelo y pulsa **Reemplazar Word**. El compilador revisa el archivo nuevo antes de cambiarlo. Si quieres poder volver atrás, guarda antes una versión en **Versiones**. Tus consultas SQL, Page Items y ajustes se quedan como estaban. Si el Word está abierto, la ventana te pregunta si lo guardas o descartas los cambios. Con la ventana angosta, **Abrir Word**, **Reemplazar Word** y **Acomodar Word** están dentro del menú **Word**; **Compilar** siempre queda a la vista.

Cada selector recuerda su última carpeta: **Nuevo desde Word…**, **Reporte original** (RDF, REX o XML) y **Reemplazar Word** abren cada uno donde lo dejaste.

**Ordenar la lista.** En **Proyectos**, **Ordenar por** ordena los proyectos de cada carpeta por página, nombre (código del reporte), última modificación o estado. El botón de al lado le da la vuelta al orden: **A → Z** o **Z → A**, **Más recientes primero** o **Más antiguos primero**. La ventana recuerda lo que elijas.

**Borrar un proyecto.** Pulsa el botón rojo **Borrar**, entre **Word** y **Compilar**. También puedes hacerlo desde la lista: pasa el ratón por la fila del proyecto y pulsa **Borrar**. La ventana te pide confirmarlo dos veces: primero te muestra lo que se va (el Word, el SQL, los archivos generados y las versiones) y luego te pide escribir el código del reporte. La carpeta va a la Papelera de reciclaje de Windows, así que puedes recuperarla de ahí. Si el Word del proyecto está abierto, se cierra sin guardar. El ejemplo de referencia no se puede borrar: ahí el botón también aparece, pero solo te avisa que es la demo.

> **ANTES DE SEGUIR ·** Guarda y cierra el Word que vas a reemplazar. Así, cuando salga el aviso, eliges con calma qué versión te quedas.

![Figura 6. Arriba ves el estado, las pestañas y los botones de Word y de compilación.](capturas_manual/proyecto.png)

*Figura 6. Arriba ves el estado, las pestañas y los botones de Word y de compilación.*

En la carpeta del proyecto está el Word y, cuando compilas, el package del reporte y `apex_process.sql` (y `apex_button.js`, el JavaScript del botón, si el PDF se ve en una pestaña). Dentro de `generado/` están el `.report.json`, los `q_*.sql` que puedes editar y los archivos que arma el compilador.

<!-- word:pagina -->
## 04 · Escribe o ajusta las consultas SQL

<!-- word:capitulo Ajustar las consultas importadas del `.rdf` | Agregar, desactivar y recuperar consultas | Hacer cuentas con cálculos | Unir cada alias del SQL con su marcador del Word -->

Abre **SQL**, elige un `q_*.sql` de la lista y edita su `SELECT`. Para guardar, pulsa **Guardar** o **Ctrl+S** dentro del editor.

### 04.A · Ajusta las consultas importadas

Si migras, el compilador ya importó las consultas del `.rdf` (o del `.rex` o el XML exportado) que elegiste en **Reporte original** al crear el proyecto: son los `q_*.sql` que ves en la lista. Revisa joins, filtros, parámetros y orden. Si está disponible, compáralas con la versión base: el SQL tal como salió del `.rdf`.

### 04.B · Agrega consultas nuevas

Pulsa **+ Consulta**, ponle un nombre y escribe el SQL en la misma ventana. La consulta aparece en el selector y en la paleta **Insertar**. Cambia el ejemplo provisional por tu `SELECT` y guárdalo. También puedes copiar archivos `q_*.sql` a `generado/` desde **Proyecto → Abrir la carpeta**.

¿Quieres quitar una consulta que agregaste? Selecciónala y pulsa **Eliminar**. En una consulta importada del `.rdf` el botón dice **Desactivar**: la saca del reporte pero guarda su SQL, y la recuperas con **Reactivar** en la lista de consultas desactivadas. Antes de cada cambio, el compilador guarda una versión del proyecto.

### 04.C · Haz cuentas con cálculos

¿Necesitas una cuenta que no quieres o no puedes escribir en el SQL, como un saldo, un total que va acumulando o un texto armado con los filtros? Créala como **cálculo**. Pulsa **+ Cálculo** en **SQL** (o **+ Nuevo cálculo** en **Proyecto → Cálculos**) y elige qué quieres:

- **Una cuenta propia.** Elige dónde se calcula. En una consulta, como `CUOTAS`, es una **columna calculada**: se calcula en cada fila. En `REPORTE` es un **dato del reporte**: se calcula una sola vez. Al crearla se abre su archivo con un ejemplo. Cambia `NULL` por la cuenta, sin `SELECT` ni punto y coma, y lee las columnas de la fila con dos puntos: `NVL(:PENSION, 0) + NVL(:SERVICIOS, 0)`. Guarda con **Ctrl+S**.
- **Un total con nombre.** Elige la función (suma, cantidad, promedio, mínimo o máximo) y la columna. Marca **Acumulado** si quieres que cada fila muestre lo que lleva hasta ahí, y elige cuándo vuelve a cero.

![Figura 7. Con + Cálculo eliges si escribes la cuenta o haces un total, dónde se calcula y cómo se llama; abajo ves cómo se escribe en el Word.](capturas_manual/calculo.png)

*Figura 7. Con + Cálculo eliges si escribes la cuenta o haces un total, dónde se calcula y cómo se llama; abajo ves cómo se escribe en el Word.*

En el Word, un cálculo se usa como cualquier columna: `{{COLUMN:CUOTAS.NETO}}` en la fila que se repite, o `{{FIELD:REPORTE.PERIODO}}` en cualquier lugar. En **Insertar** aparece en la lista de columnas, con su tipo entre paréntesis. Si algo no cuadra (un nombre que no existe, una columna de otra consulta), **Problemas** te dice qué cambiar.

> **CONSEJO ·** ¿Solo quieres el total al pie de una tabla? No necesitas un cálculo: escribe `{{SUM:CUOTAS.TOTAL}}` en la fila de totales.

### Prueba tus consultas

Mira las observaciones del editor y **Problemas**. Prueba la consulta en Oracle con filtros de ejemplo: fíjate cuántas filas devuelve y a qué nivel pertenece cada una.

![Figura 8. En la pestaña SQL eliges, agregas, desactivas y editas consultas sin salir de la aplicación.](capturas_manual/sql.png)

*Figura 8. En la pestaña SQL eliges, agregas, desactivas y editas consultas sin salir de la aplicación.*

**Del alias al Word.** En la demo, `q_cuotas.sql` es la consulta `CUOTAS`. Si el SQL devuelve `NRO_CUOTA`, la celda del detalle lleva `{{COLUMN:CUOTAS.NRO_CUOTA}}`. El nombre tiene que ser el mismo en el SQL y en el Word. Deja un solo `SELECT` (o `WITH … SELECT`) por archivo, con `ORDER BY` si el orden importa. Los filtros los confirmas en **Proyecto → Page Items**.

> **RECUERDA ·** Si cambias un alias en el SQL, cambia también su marcador en el Word antes de compilar.

Este pedazo de `q_cuotas.sql` muestra cómo la demo filtra por alumno y ordena las cuotas:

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
## 05 · Ajusta el Word en la misma conversación

<!-- word:capitulo Pedirle cambios a la IA sin perder lo que ya funciona | Probar un cambio a la vez | Un mensaje listo para copiar -->

1. Antes de tocar el diseño, ve a **Versiones**, escribe una descripción corta y pulsa **Guardar versión**. En **Problemas**, copia el código y el mensaje de la tarjeta, el texto del párrafo y, si ayuda, una captura.
2. Vuelve al chat donde se creó el reporte. Adjunta el Word más reciente y, si el problema tiene que ver con datos, solo la consulta que corresponde y sus alias. Cuenta qué esperabas ver y dónde está el fallo.
3. Pide un cambio concreto y un `.docx` nuevo. Si el cambio es chico, pulsa **Abrir Word** y hazlo tú mismo. Si te llega un archivo completo, pulsa **Reemplazar Word**, elige el `.docx` nuevo y revisa lo que dice la validación. El compilador mantiene tus consultas SQL, Page Items y ajustes.
4. Guarda, mira **Problemas** y compara **Vista previa** en **Normal** y **Estrés**. Si algo salió peor, compara versiones o vuelve a la anterior. Repite, con un solo objetivo por vuelta, hasta que el diseño y los nombres queden bien.

> **CONSEJO ·** Un cambio por vuelta. Si pides tres cosas a la vez y algo se rompe, no sabrás cuál fue.

### Un mensaje que puedes reutilizar

```
Usa el último Word adjunto y conserva el diseño y los alias que ya validamos.
En Problemas aparece: [código, mensaje y lugar].
Ahora se ve: [resultado actual]. Debería verse: [resultado deseado].
Corrige solo esta parte. Si un alias debe cambiar, dime qué marcador
y qué archivo SQL corresponden. Entrega el Word revisado para validarlo.
```

**¿Cuándo está listo?** Cuando abre sin errores, los encabezados y los cortes de hoja tienen sentido, y las sumas y los filtros dan lo que esperas en APEX.

<!-- word:pagina -->
## 06 · Revisa Problemas y Vista previa

<!-- word:capitulo Leer las tarjetas de Problemas | Probar el diseño con datos inventados | Editar títulos y bordes desde la Vista previa -->

![Figura 9. Vista previa de la demo con los tres modos, las opciones para resaltar datos, márgenes y tablas, y el modo Bordes.](capturas_manual/vista-previa.png)

*Figura 9. Vista previa de la demo con los tres modos, las opciones para resaltar datos, márgenes y tablas, y el modo Bordes.*

**Problemas** junta los errores del Word y la revisión del SQL. Abre el detalle de una tarjeta para ver qué encontró, dónde y cómo arreglarlo. Un aviso de inferencia te cuenta algo que el compilador dedujo por su cuenta. Las correcciones propuestas solo se aplican si tú las aceptas.

Para revisar el diseño sin pasar por Oracle:

1. Abre **Vista previa**. **Normal** muestra pocas filas; **Estrés**, 100 filas por consulta y textos largos; **Extremo**, 200 filas y textos de unas dos líneas. Pasa por los tres y fíjate si entran los títulos, los importes y las tablas.
2. Marca **Márgenes** para ver el espacio que tienes. **Resaltar tablas (Word)** marca las tablas tal como están en el documento; **Resaltar tablas (lógico)** separa las consultas y los grupos aunque compartan tabla. Si te falta espacio, usa **Abrir en grande**.
3. Marca **Resaltar datos** y pulsa un valor inventado. En el recuadro puedes cambiar ese ejemplo si no te sirve para revisar el formato; el cambio vale para los tres modos y **Restaurar formato original** lo deshace. Esto no toca el SQL ni el PDF compilado.
4. Si una tabla tiene un botón con un ojo, púlsalo para ver cómo queda cuando su regla de visibilidad oculta datos. El resumen te dice cuántas filas se omitieron. Púlsalo otra vez para ver todo de nuevo.

Si Word está abierto y en **Ajustes** activaste la maximización, el compilador se agranda al entrar a Vista previa y vuelve junto a Word al salir. Los importes inventados respetan las máscaras numéricas, así no ves cifras raras ni `####`.

![Figura 10. Contornos de las tablas lógicas y editor de una fila existente.](capturas_manual/vista-previa-logica.png)

*Figura 10. Los contornos punteados separan los grupos lógicos; en el recuadro editas la fila seleccionada.*

**Editar desde Vista previa.** Pulsa el lápiz de una fila de títulos o de grupo para elegir si se repite cuando la tabla sigue en otra página. También puedes pulsar un título fijo para cambiar su texto, o abrir **Añadir rótulo en una celda de esta fila**. Con el botón **+** de una tabla de datos eliges un rótulo existente o abres **Crear otra fila de títulos**: revisa las celdas propuestas, cambia sus textos y decide si la fila se repite. Al pulsar **Aplicar al Word**, se cambia el documento y se actualiza la Vista previa. Si tienes el Word abierto, ahí también ves el cambio.

**Ajustar bordes.** Cuando una fila se repite, la línea entre dos repeticiones no existe en el Word: sale de juntar el borde de abajo de una fila con el de arriba de la siguiente. Para elegirla tú, marca **Bordes** en la barra de Vista previa:

1. Pulsa una celda. Si haces clic cerca de un lado, se marca solo ese lado; si haces clic en el centro, los cuatro. Con **Ctrl+clic** agregas más celdas, y **Toda la fila** o **Toda la columna** las eligen de una vez.
2. Elige el ancho, el tipo o el color. El cambio se aplica al momento y la Vista previa se actualiza sola. Con **0 pt** la línea desaparece.
3. Deja marcado **También la celda vecina que comparte la línea**: así la línea desaparece o cambia de verdad, y no queda la de la celda de al lado.
4. ¿No te convenció? Pulsa **Revertir cambio**: los lados marcados vuelven a ser como en el Word.

![Figura 11. Modo Bordes: la línea entre las filas de la columna Pensión ya está ajustada y Revertir cambio la devuelve a la del Word.](capturas_manual/vista-previa-bordes.png)

*Figura 11. La celda elegida se marca en azul y su lado en naranja; las celdas ajustadas llevan un punteado naranja.*

Con **Copiar bordes** guardas los de una celda y con **Pegar bordes** los pones en otras.

En las tablas de datos, el ajuste se guarda en el proyecto, no en el Word, y llega igual al PDF de APEX. El número junto a **Bordes** dice cuántas celdas ajustadas hay. En las tablas fijas (encabezados, firmas), el cambio se escribe directamente en el Word: ahí **Revertir cambio** no está disponible, y para deshacerlo usas Word o **Versiones**. Antes del primer cambio de una tanda se guarda una versión del proyecto.

> **OJO ·** Si cambias el texto de una celda ajustada en el Word, el ajuste ya no la encuentra: no se aplica y **Problemas** te avisa. Vuelve a elegir el borde en Vista previa.

> **DATO TÉCNICO ·** La sangría del Word se respeta en Vista previa y en el PDF que genera el `RPT_LAYOUT` de esta versión. Si comparas con un PDF bajado de APEX, revisa que ese motor esté actualizado en el esquema. El navegador puede dibujar la letra con pequeñas diferencias.

Los datos, las fórmulas, las condiciones y los permisos reales se prueban al ejecutar el reporte en Oracle APEX.

> **OJO ·** Vista previa usa datos inventados. Si aquí se ve bien, igual falta probarlo con datos y permisos reales en APEX.

<!-- word:pagina -->
## 07 · Usa Insertar para colocar marcadores

<!-- word:capitulo Poner marcadores sin escribirlos a mano | Cerrar grupos y ubicar el total general | Ver los nombres de tus consultas en un Word migrado | Agregar logos, firmas y sellos -->

![Figura 12. Elige consulta y columna. Cada tarjeta te muestra el marcador, dónde va y qué hace.](capturas_manual/insertar.png)

*Figura 12. Elige consulta y columna. Cada tarjeta te muestra el marcador, dónde va y qué hace.*

1. Pulsa **Abrir Word** y pon el cursor en el párrafo o la celda donde irá el marcador. En **Insertar**, elige **Consulta** y **Columna**. Si necesitas una máscara, elige el **Tipo de formato** (número, fecha o fecha y hora) y luego una opción. Con **Personalizado** escribes tu propia máscara.
2. Pulsa **Insertar** o **Copiar**. `FIELD` es para un valor suelto y `COLUMN` para la fila de detalle que se repite. Si tienes dudas sobre dónde va o qué abarca, abre la ayuda de la categoría.
3. Para crear una tabla de datos, deja un párrafo en blanco fuera de las tablas y usa **Insertar la tabla en Word**, al final de la pestaña.
4. Si tienes grupos dentro de grupos, abre **Cierres de grupo**. Pon una fila de cierre por nivel, del más interno al más externo, y elige el salto en cada una. El total general va en una fila sin marca, debajo de los cierres. Al guardar, las marcas de grupo se pintan por nivel; el rojo avisa de problemas de estructura.

> **CONSEJO ·** ¿El total general sale repetido o no sale al final? Revisa dónde está su fila: va debajo de la fila `{{GROUP_END_…}}`, no entre el detalle y el cierre. **Problemas** te avisa si lo ve mal puesto.

### Usa los nombres de tus consultas en un Word migrado

Un Word que viene de Oracle Reports trae los nombres de su diseño, como `{{FIELD:F_96}}`. Para verlos como en **SQL**, guarda el Word y pulsa **Nombres del SQL**, junto a **Reemplazar Word** (o **Word ▾ → Ver nombres del SQL** si la ventana es angosta). Solo aparece en reportes migrados.

1. Cada marcador pasa a `CONSULTA.NOMBRE` con su formato escrito: `{{FIELD:CUOTAS.NRO_CUOTA|999,990.00}}`. Las fórmulas y los totales pierden el prefijo (`CF_SALDO` pasa a `CUOTAS.SALDO`) o van bajo `REPORTE` si se calculan una sola vez; **Insertar** los muestra con su nombre de Reports.
2. El PDF sale igual: el compilador lo comprueba antes de tocar el Word.
3. Para volver, pulsa **Nombres de Reports**. Lo que escribiste nuevo con nombres del SQL se queda así y sigue funcionando.

### Pon un logo, firma o sello desde APEX

1. En tu aplicación APEX, abre **Shared Components → Static Application Files** y sube el JPG o PNG. Anota el nombre exacto, con mayúsculas, espacios y extensión. Para PNG, el esquema necesita Oracle JVM y `sql/rpt_zlib.sql` instalado.
2. En **Ajustes → Imágenes de APEX**, pulsa **Abrir la librería de imágenes…**, luego **Agregar imágenes…**, y elige tu copia del mismo archivo. Si no se llama igual que en APEX, usa **Renombrar**. Así ves la imagen real en Word y en Vista previa; el PDF siempre usa la de APEX.
3. En Word, pon el cursor en la celda o el párrafo. En **Insertar**, busca **Imagen estática de APEX** y pulsa **Insertar…**. Elige la imagen del catálogo (con doble clic se inserta al momento), su tamaño en milímetros y la **Ubicación**: **En línea con el texto** para logos y firmas, **Delante del texto** para un sello sobre la firma y **Detrás del texto** para un fondo. Pulsa **Insertar en Word**.
4. Si la imagen no está en el catálogo, escribe su nombre: en Word queda un recuadro gris y en Vista previa ves el nombre. Si ya está en el Word, selecciónala antes de **Insertar en Word** y solo se le asigna el archivo. Luego guarda, compila e instala los motores actualizados.

> **RECUERDA ·** El PDF toma el archivo de la aplicación APEX en uso. Si cambias el logo en Static Application Files y mantienes el nombre, el próximo PDF ya sale con el logo nuevo, sin recompilar. Si APEX no tiene ese archivo, el PDF muestra su nombre en un recuadro gris punteado: revisa que se llame igual.

<!-- word:pagina -->
## 08 · Usa Versiones y Proyecto

<!-- word:capitulo Guardar puntos de regreso | Revisar Page Items, cálculos, tablas y funciones | Dejar la ventana a tu gusto -->

![Figura 13. Mira el tamaño y la descripción de cada versión; puedes dejarla como permanente o eliminarla.](capturas_manual/versiones.png)

*Figura 13. Mira el tamaño y la descripción de cada versión; puedes dejarla como permanente o eliminarla.*

**Versiones.** Guarda un punto de regreso antes de cambiar el Word o los filtros. Cada copia muestra su tamaño y una descripción que puedes editar para reconocerla. Si marcas una copia como **Permanente**, nunca se borra sola; las demás las puedes eliminar después de confirmar. Las versiones solo se crean cuando pulsas **Guardar versión**: el compilador no guarda ninguna por su cuenta. Cuando restauras una versión, el estado actual no se guarda, así que guárdalo antes si lo quieres conservar; la copia restaurada no cambia. Si compilas sin errores y no cambiaste nada desde la última versión, esa versión queda marcada como válida. Los proyectos migrados tienen una versión base permanente con el SQL importado del `.rdf`, para comparar.

![Figura 14. En Proyecto cambias la descripción, revisas los Page Items y ves los cálculos del reporte.](capturas_manual/configuracion.png)

*Figura 14. En Proyecto cambias la descripción, revisas los Page Items y ves los cálculos del reporte.*

**Proyecto.** Aquí confirmas el nombre de la carpeta, la página de los filtros y sus **Page Items**. En **Cálculos** ves las cuentas del proyecto (columnas calculadas, datos del reporte y totales con nombre): las cambias o las quitas, y creas otras con **+ Nuevo cálculo**. Las secciones de tablas, funciones, objetos locales y disparadores aparecen según lo que tenga tu proyecto. En **Tablas y funciones**, escribe el esquema y el DB link, marca los objetos (o pulsa **Seleccionar todas**) y luego **Aplicar a seleccionadas**. Si dejas un campo vacío, el nombre queda sin esa parte; antes de cambiar el SQL te muestra un ejemplo. **Seleccionar todas** salta los objetos locales; esos los marcas uno por uno. En **Archivos y APEX** abres la carpeta, copias el proceso o vuelves a la guía para APEX.

![Figura 15. En Ajustes eliges cómo se acomodan las ventanas, guardas tus imágenes de APEX y exportas todos los packages.](capturas_manual/ajustes.png)

*Figura 15. En Ajustes eliges cómo se acomodan las ventanas, guardas tus imágenes de APEX y exportas todos los packages.*

**Ajustes.** Decide si Word se acomoda al lado del compilador, si Vista previa se agranda cuando Word está abierto y con qué datos inventados abre cada proyecto. En **Imágenes de APEX**, **Abrir la librería de imágenes…** muestra tus logos, firmas y sellos para verlos en Word y en Vista previa. Ahí los agregas, y cada uno se puede renombrar, editar en Paint, reemplazar o eliminar; su nombre debe ser el mismo que en APEX. Estos ajustes se guardan en tu equipo. Aquí también están los datos de contacto por si tienes dudas.

**Exportar todos los packages.** Pulsa **Exportar todos los packages…**: se revisan tus proyectos sin tocar sus archivos (la demo no entra) y ves cuáles no se exportarían y por qué; con **Abrir** vas a cada uno. Con **Aceptar** eliges dónde guardar un solo `.sql` con los demás.

<!-- word:pagina -->
<!-- word:parte 3 · Llévalo a APEX · Compila, instala y abre tu PDF desde la aplicación. -->
## 09 · Compila y prepara la instalación

<!-- word:capitulo Compilar sin errores | Preparar el esquema de Oracle (una sola vez) | Qué volver a ejecutar cuando cambias el reporte -->

1. Guarda tus cambios en Word y en SQL. Mira **Problemas** y pulsa **Compilar**.
2. Confirma que diga **Compilado sin errores**. El archivo `rpt_<reporte>.sql` lleva el diseño y las consultas que corren en Oracle; `apex_process.sql`, el código de la página. Los dos se arman en tu equipo.
3. Pulsa **Paso a paso para APEX**. El asistente te dice qué instalar, qué copiar y qué revisar para ese proyecto.

![Figura 16. Al compilar ves la lista de archivos y el acceso a la guía de APEX de ese proyecto.](capturas_manual/compilar.png)

*Figura 16. Al compilar ves la lista de archivos y el acceso a la guía de APEX de ese proyecto.*

**Prepara el esquema (solo la primera vez).** Pregúntale a quien administra APEX cuál es el *parsing schema* de la aplicación. Instala ahí `RPT_PDF` y `RPT_LAYOUT` en el orden de la guía. Con SQLcl o SQL Developer puedes usar `sql/install.sql`. En **SQL Workshop → SQL Scripts**, sube y ejecuta los archivos que te indica la guía. Para abrir el PDF en otra pestaña, la guía también te pide `rpt_visor.sql` y ORDS habilitado.

> **DATO TÉCNICO ·** `rpt_zlib.sql` necesita Oracle JVM y solo es obligatorio si el reporte usa imágenes PNG. Sin él, los PDF sin PNG funcionan igual.

> **ANTES DE SEGUIR ·** Instala los objetos en el mismo esquema que usa la aplicación APEX. Luego ejecuta el package de este reporte y revisa que quede **VALID**.

**Cada vez que cambies el reporte**, ejecuta el `rpt_<reporte>.sql` nuevo en el esquema correcto y confirma que el package y el body queden **VALID**. Si cambió el código del proceso o del botón, copia también la versión nueva.

> **CONSEJO ·** ¿Vas a instalar o actualizar muchos reportes a la vez? En **Ajustes → Exportar todos los packages…** obtienes un solo `.sql` con todos los que compilan. Al final trae una consulta que lista si cada package quedó **VALID**.

<!-- word:pagina -->
## 10 · Ejecuta el reporte en APEX

<!-- word:capitulo Crear los Page Items y el botón | Elegir cómo se entrega el PDF | Probar el resultado -->

![Figura 17. El selector del asistente cambia las instrucciones según cómo se abrirá o descargará el PDF.](capturas_manual/apex.png)

*Figura 17. El selector del asistente cambia las instrucciones según cómo se abrirá o descargará el PDF.*

Abre la página en **Page Designer** y crea los **Page Items** que te lista el asistente, con los nombres exactos. Revisa los permisos de la página y del proceso. Luego elige en el asistente cómo quieres entregar el PDF.

### 10.A · Ver el PDF en una pestaña nueva

Crea el botón **VER** con **Defined by Dynamic Action**. En su acción **Click**, usa **Execute JavaScript Code** y copia el JavaScript de la guía (también está en `apex_button.js`, en la carpeta del proyecto). En **Processing → Ajax Callback**, crea un proceso **Execute Code** en PL/SQL con el nombre y el código que te da el asistente.

### 10.B · Descargar el PDF como archivo

Crea el botón **DESCARGAR** con **Submit Page**. En la página, pon **Reload on Submit → Always**. Crea el proceso PL/SQL en **Processing → Processes**, únelo al botón con **When Button Pressed** y pega el código de descarga del asistente.

### 10.C · Abrir el PDF en la misma pestaña

Usa **Submit Page** y **Reload on Submit → Always**. Crea el proceso PL/SQL en **Processing → Processes**, únelo al botón con **When Button Pressed** y pega el código que el asistente te da para esta opción.

### Prueba el resultado

Ejecuta la página y prueba dos casos: unos filtros que devuelvan datos y otros que no devuelvan nada. Abre el PDF y revisa totales, encabezados y firmas. Prueba también con un usuario sin permiso.

Si el botón falla, vuelve al asistente y abre **Si algo falla**. Un objeto **INVALID**, un *Page Item* mal nombrado o un Ajax Callback con otro nombre que el del JavaScript se arreglan en lugares distintos; la guía del proyecto te muestra el nombre y el código correctos.

<!-- word:pagina -->
<!-- word:parte 4 · Extras · Otro equipo, la terminal y cómo salir de apuros. -->
## 11 · Instala el compilador en otro equipo

<!-- word:capitulo Instalar con Internet o sin Internet | Qué hacer si la ventana no se abre -->

Necesitas Windows 10 u 11 con Microsoft Word y Python 3.12 o superior de 64 bits (al instalarlo, marca «Add python.exe to PATH»). Descarga y descomprime el ZIP de la rama del compilador en GitHub, o arma un ZIP del commit actual con `git archive --format=zip --output=../compilador-apex.zip HEAD`. Tus proyectos y registros locales se quedan en el equipo de origen.

### 11.A · Con Internet

Abre `Abrir compilador.bat` en la copia limpia. La primera vez crea la carpeta `.venv` e instala lo que hace falta. Las siguientes veces abre la ventana de frente.

### 11.B · Sin Internet

En un equipo con conexión y con la **misma versión de Python**, ejecuta `scripts\Preparar dependencias.bat` en la copia limpia. Eso guarda las dependencias en `vendor\wheels` y anota la versión de Python en `vendor\wheels\PYTHON_VERSION.txt`. Lleva esa copia, con su carpeta `vendor\wheels`, al equipo sin conexión. `Abrir compilador.bat` instala desde ahí, sin usar la red.

### Si la ventana no se abre

La ventana usa Microsoft Edge WebView2, que ya viene con Windows actualizado. Si falta, un aviso te lo dice y puedes usar la [línea de comandos](#12--usa-la-línea-de-comandos-opcional).

<!-- word:pagina -->
## 12 · Usa la línea de comandos (opcional)

<!-- word:capitulo Validar y compilar desde la terminal | Los comandos más útiles -->

Todo lo que haces en la ventana también se puede hacer desde la terminal, por ejemplo para automatizar. Desde la carpeta del compilador:

```
.venv\Scripts\python.exe scripts\launch_compiler.py validar --project "demo\generado\cuenta_academica.report.json"
.venv\Scripts\python.exe scripts\launch_compiler.py compilar --help
```

`--project` acepta la carpeta del proyecto, su `.report.json` o su Word. Cada comando te explica sus opciones con `--help`.

| Comando | Para qué sirve |
|---|---|
| `validar` | Revisa el Word, el SQL y el proyecto sin escribir nada. `--compatible` acepta aproximaciones como avisos; `--corregir` crea `<plantilla>.revision.docx` con las correcciones seguras y la usa como plantilla |
| `compilar` | Genera el package y `apex_process.sql`. `--salida CARPETA` los deja en otra carpeta; `--aceptar-sql` compila aunque la revisión del SQL marque columnas que no encuentra |
| `proyecto crear` | Crea un proyecto desde un Word (`--word`, con `--reports` opcional para importar el RDF o XML) o desde archivos SQL |
| `proyecto sincronizar` | Agrega al proyecto lo que pide el Word y falta |
| `items` | Lista los Page Items; `--pagina 71` cambia la página de todos, como en la demo |
| `origenes tablas` / `origenes funciones` | Esquema y DB link de cada tabla o función |
| `versiones` | Lista, guarda, compara o restaura versiones |
| `revisar-sql` | Revisa el SQL contra las columnas que usa el Word |
| `vista-previa` | Escribe la vista previa en HTML (`--abrir`) |
| `marcadores` | Lista los marcadores y para qué sirve cada uno |
| `diagnostico` | Explica un código (`diagnostico LAYOUT-TOKEN-007`) o busca por texto (`--buscar`) |
| `temporales` | Lista los archivos temporales; `--borrar` los elimina |

> **DATO TÉCNICO ·** Con `--json`, la salida es un solo objeto JSON con `ok`, `exit`, `diagnostics` y `data`. El código de salida es 0 si todo salió bien, 1 si hay errores en la plantilla, el proyecto o el SQL, 2 si el comando está mal escrito, 3 si no se pudo leer o escribir un archivo (por ejemplo, porque el Word está abierto) y 4 si hubo un error interno (repítelo con `--debug`).

<!-- word:pagina -->
## 13 · ¿Te quedaste atascado?

<!-- word:capitulo Una tabla para salir de los apuros más comunes -->

| Lo que te pasa | Ve a | Primer paso |
|---|---|---|
| Todavía no tienes un Word | [02 · Prepara la plantilla](#02--prepara-la-plantilla-word) | En la ayuda **?**, elige migrar un reporte o crear uno nuevo. |
| Tienes un Word y no sabes dónde cargarlo | [03 · Carga el Word](#03--carga-el-word-y-abre-el-proyecto) | Pulsa **Nuevo desde Word…** en **Proyectos**. |
| Te llegó un Word completo nuevo para un proyecto abierto | [05 · Ajusta el Word](#05--ajusta-el-word-en-la-misma-conversación) | Pulsa **Reemplazar Word**. El selector recuerda su carpeta. |
| Aparece un error o un aviso | [06 · Revisa Problemas](#06--revisa-problemas-y-vista-previa) | Abre la tarjeta y lee dónde está y qué te sugiere. |
| El diseño no entra en la hoja | [06 · Revisa Vista previa](#06--revisa-problemas-y-vista-previa) | Prueba **Estrés**, **Márgenes** y **Resaltar tablas (Word)**. |
| Sale una línea que no quieres entre filas, o en celdas vacías | [06 · Revisa Vista previa](#06--revisa-problemas-y-vista-previa) | Marca **Bordes**, pulsa la celda y elige **0 pt** en **Ancho**. |
| El total general se repite en cada grupo | [07 · Usa Insertar](#07--usa-insertar-para-colocar-marcadores) | Mueve su fila debajo de la fila `{{GROUP_END_…}}`. |
| Falta un dato o una consulta | [04 · Ajusta el SQL](#04--escribe-o-ajusta-las-consultas-sql) | Compara el alias del `SELECT` con el marcador del Word. |
| En el PDF sale un recuadro punteado con el nombre de una imagen | [07 · Usa Insertar](#07--usa-insertar-para-colocar-marcadores) | APEX no tiene ese archivo: súbelo a Static Application Files o corrige el nombre en la imagen del Word. |
| Ya compilaste y el PDF de APEX no cambia | [09 · Prepara la instalación](#09--compila-y-prepara-la-instalación) | Vuelve a ejecutar `rpt_<reporte>.sql` en el esquema correcto. |

Si la tarjeta no te alcanza, adjúntale a una IA la [Guía para IA](Guia_IA.md), el código del problema y el Word o SQL que corresponda. Cuando compartas ejemplos, usa datos inventados.

<!-- word:pagina -->
## Hoja de trucos

Lo esencial en una hoja. Imprímela o tenla a mano mientras trabajas.

| Quiero… | Haz esto |
|---|---|
| Empezar un reporte | **Proyectos** → **?** → copia el prompt de tu ruta |
| Crear el proyecto | **Nuevo desde Word…** → elige el `.docx` (y el `.rdf` si migras) |
| Cambiar el diseño | **Abrir Word** → edita → **Ctrl+S** |
| Saber si algo está mal | Pestaña **Problemas** |
| Probar con muchas filas | **Vista previa** → **Estrés** o **Extremo** |
| Poner un marcador | **Insertar** → **Consulta** → **Columna** → **Insertar** |
| Hacer una cuenta que no está en el SQL | **SQL** → **+ Cálculo** → escribe la cuenta → **Ctrl+S** |
| Ver `CUOTAS.NRO_CUOTA` en vez de `F_96` (Word migrado) | Guarda el Word → **Nombres del SQL** (vuelve con **Nombres de Reports**) |
| Guardar un punto de regreso | **Versiones** → **Guardar versión** |
| Generar el package | **Compilar** → **Paso a paso para APEX** |
| Borrar un proyecto | Botón rojo **Borrar** (pide confirmarlo dos veces) |
| Instalar todos los reportes de una vez | **Ajustes** → **Exportar todos los packages…** |
| Poner un logo, firma o sello | **Ajustes** → **Abrir la librería de imágenes…** → **Agregar imágenes…**; luego **Insertar** → **Insertar…** |
| Quitar o cambiar una línea de una tabla | **Vista previa** → **Bordes** → clic en la celda → elige ancho, tipo o color (se aplica solo) |

| Marcador | Para qué | Ejemplo |
|---|---|---|
| `FIELD` | Un valor suelto | `{{FIELD:CUOTAS.ANIO}}` |
| `COLUMN` | La fila de detalle que se repite | `{{COLUMN:CUOTAS.NRO_CUOTA}}` |
| `SUM` | Un total (del grupo o de la tabla, según la fila) | `{{SUM:CUOTAS.TOTAL}}` |
| `GROUP` | Abre un grupo (cuando cambia el valor) | `{{GROUP:CUOTAS.ANIO}}` |
| `GROUP_END_NO_BREAK` | Cierra el grupo con sus subtotales | `{{GROUP_END_NO_BREAK:CUOTAS.ANIO}}` |

> **RECUERDA ·** El orden de las filas de una tabla con grupos es: títulos, grupo, detalle, cierre del grupo y, al final, el total general.
