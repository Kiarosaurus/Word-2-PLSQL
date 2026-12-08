# Informe de rendimiento del motor PDF

## Resumen

Entre el 3 y el 4 de diciembre de 2026 se midió y optimizó el motor del modo layout (`RPT_LAYOUT` y `RPT_PDF`). Se usó como referencia el reporte más pesado: Carga extensa del año 2024, con 80.344 filas y 1.550 hojas. Cada cambio se instaló en la base de pruebas, se midió y se comparó con el PDF anterior. Solo se quedaron los cambios que dejaban el PDF igual y mejoraban el tiempo, la memoria o el tamaño.

| Carga extensa | Al empezar | Ahora | Cambio |
|---|---|---|---|
| Tiempo de generación, sin comprimir (job) | 301,5 s | 226,4 s | −25 % |
| Tiempo con compresión (estimado) | — | ~236 s | −22 % |
| Memoria máxima de la sesión (PGA) | 1.296,8 MB | 236,7 MB | −82 % |
| Tamaño del PDF | 151,2 MB | 12,2 MB | −92 % |
| Contenido del PDF | — | Igual: solo cambian la fecha y la hora impresas | — |

El tiempo con compresión es una estimación: 226,4 s más los ~10 s que cuesta comprimir, medidos aparte. La corrida completa con compresión tardó 290,1 s, pero coincidió con carga del servidor (ver «Compresión»).

**Qué se quedó:** filas guardadas por columna, caché de colores, medir una vez el texto recortado, medir cada celda una sola vez y compresión de las hojas con Java.

**Qué se descartó:** leer la consulta por lotes, `num` sin máscara con posiciones en caché, compilación nativa y compresión sin el control Adler-32.

**Pendiente:** etapa 6 (estimada en ~10 s) y la verificación del visor en el navegador.

## Cómo se midió

- **Tiempo de los 7 reportes:** `rpt_ref_run`, en un job de `DBMS_SCHEDULER`, genera cada reporte con los mismos parámetros. Guarda los segundos y el PDF en la tabla `rpt_ref` con una etiqueta por etapa. Está en `sql/modo_layout/verificacion/comparar_pdf.sql`.
- **Tiempo y memoria en APEX:** `rpt_perf_run` genera carga extensa en la sesión de SQL Commands. La memoria es `session pga memory max` de `v$mystat`. En los jobs no se puede leer, porque el permiso llega por un rol.
- **Dónde se va el tiempo:** `DBMS_PROFILER`. El perfilador casi duplica el tiempo y exagera las funciones pequeñas que se llaman millones de veces, así que sus cifras se leen como peso relativo.
- **Mismo PDF:** se usaron tres comprobaciones.
  - `DBMS_LOB.COMPARE` compara el PDF completo.
  - `rpt_pdf_diff_resto` recorre todo el PDF y cuenta las diferencias que no son la fecha o la hora impresas. En todas las etapas aceptadas dio 0.
  - Para la compresión, `rpt_pdf_zlib_check` descomprime cada hoja y la compara con la misma hoja sin comprimir.
- **Ruido:** la carga del servidor cambia entre 5 % y 28 % de una corrida a otra. Cuando una diferencia era dudosa, se repitió con corridas alternadas dentro del mismo job.
- **Unidades:** los tamaños de PDF están en MB de 1.000.000 de bytes. La memoria está en MB de 1.048.576 bytes, como la informa Oracle.

## Punto de partida

Antes de esta etapa, carga extensa tardaba unos 1.500 s. Los commits `b957674` y `5b26350` (motor de registros) lo dejaron en unos 289 s. Oracle Reports genera el mismo reporte en unos 60 s.

| Motor anterior (tabla `rpt_perf`) | Segundos |
|---|---|
| Original, compilación interpretada | 1.500,3 |
| Original, compilación nativa | 1.544,2 |
| Motor de registros | 289,4 |

La compilación nativa no ayudó, así que los paquetes siguen en `INTERPRETED` con `PLSQL_OPTIMIZE_LEVEL 2`.

### Dónde se iba el tiempo (perfil 1, motor de registros)

| Parte | Segundos perfilados | Peso |
|---|---|---|
| Dibujo | 243,2 | 76 % |
| Lectura: bucle, filas y fórmulas | 45,8 | 14 % |
| Usadas por ambas | 30,3 | 10 % |

Las causas principales eran dos:

- `paragraph` medía letra por letra el texto recortado: 9,5 de los 10,4 millones de llamadas a `text_width_mm`.
- `rpt_pdf.rgb` convertía el color en cada uso: 4,5 millones de veces, con muy pocos colores distintos.

### Lectura por lotes: descartada

| Prueba (80.344 filas) | Corrida 1 | Corrida 2 |
|---|---|---|
| Solo la consulta | 1,10 s | 1,11 s |
| Armar las filas de a una (FILA) | 5,18 s | 4,93 s |
| Armar las filas por lotes de 500 (LOTE) | 4,07 s | 3,86 s |
| Llamar 78.640 veces a una fórmula | 7,10 s | 5,42 s |

Leer por lotes ahorraba 1,1 s de 290 s (0,4 %), por debajo del 3 % que se fijó como mínimo. Se descartó.

### Memoria: el problema

| Medición en APEX | PGA máxima |
|---|---|
| Sesión sin reporte | 19,4 MB |
| Leer las filas sin guardarlas (FILA) | 38,7 MB |
| Leer y guardar las filas como el motor (GUARDAR) | 1.295,2 MB |
| carga extensa completo | 1.296,8 MB |

Las filas guardadas ocupaban unos 1.256 MB, el 97 % del pico: unos 15,6 KB por fila. Cada fila era un mapa con el nombre de cada valor. El límite de la instancia (`pga_aggregate_limit`) es 8 GB. Con 4 usuarios a la vez el reporte usaba 5,2 GB, el 63 % del límite. Con 6 a la vez llegaría a 7,8 GB, sin contar el resto de las sesiones; al pasar el límite, Oracle corta sesiones con ORA-04036.

## Cronología de los experimentos

| Etapa | Qué se probó | Commit | Efecto en carga extensa | Decisión |
|---|---|---|---|---|
| Evaluación | Leer la consulta por lotes | — | −1,1 s (0,4 %) | Descartado |
| Encabezados | Repetir los encabezados de los grupos padre en cada hoja (cambio funcional) | `bab1c04` | 1.538 → 1.550 hojas | Aceptado |
| Memoria | Guardar las filas por columna | `5bfa500` | PGA 1.296,8 → 236,7 MB; tiempo sin cambio | Aceptado |
| 1 | Guardar los colores ya convertidos | `e7b582f` | 301,5 → 292,4 s (−3 %) | Aceptado |
| 2 | Medir una vez el texto recortado que entra completo | `4c798ce` | 292,4 → 250,0 s (−14 %) | Aceptado |
| 3 | Volver a perfilar | — | Código propio: 320 → 252 s perfilados | Guía de 4 y 5 |
| 4 | `num` sin máscara y posiciones de columnas en caché | — | 250,0 → 256,9 s | Descartado |
| 5 | Medir cada celda una sola vez | `ad6f26f` | 250,0 → 226,4 s (−9 %) | Aceptado |
| Compresión | Comprimir las hojas con FlateDecode (Java) | `e99d8ab` | 151,2 → 12,2 MB; ~10 s más | Aceptado |
| Visor | Ver el PDF en una pestaña y borrarlo al cerrarla | `ba5f898`, `cab889e` | No cambia la generación | Por verificar |

### Memoria: filas por columna (`5bfa500`)

Antes de cambiar el motor se midió la idea con la prueba COLUMNAS: guardar las filas por columna ocupó 220 MB en vez de 1.256 MB, y volver a armar las 80.344 filas tardó 4,47 s. En el motor, cada columna es una lista, con un solo mapa compartido de nombre a posición. La fila se vuelve a armar al dibujarla, así que el orden de lectura y de dibujo no cambia.

| Resultado | Antes | Después |
|---|---|---|
| PGA máxima de carga extensa | 1.296,8 MB | 236,7 MB |
| 4 usuarios a la vez | 5,2 GB (63 % del límite) | ~0,95 GB (12 %) |
| Tiempo en el job | 299,5 s | 301,5 s |
| PDF | — | carga media alta y carga extensa idénticos byte a byte; el resto solo cambia en la fecha y la hora |

### Etapa 1: caché de colores (`e7b582f`)

`rpt_pdf.rgb` convertía el color hexadecimal con 3 llamadas a `num` cada vez. Ahora guarda cada color convertido, hasta 1.000 distintos: cada color se convierte una sola vez, en vez de 4,5 millones de conversiones. carga extensa pasó de 301,5 a 292,4 s y carga media alta de 73,9 a 70,0 s.

### Etapa 2: texto recortado (`4c798ce`)

En el modo recorte, `paragraph` medía el texto letra por letra. Ahora mide el texto entero una vez y, si entra en el ancho, lo agrega de una vez. Si no entra, sigue letra por letra como antes. Las llamadas a `text_width_mm` bajaron de 10,4 a 1,8 millones.

| Reporte | Etapa 1 | Etapa 2 | Ahorro |
|---|---|---|---|
| carga extensa, job | 292,4 s | 250,0 s | −14 % |
| carga media alta, job | 70,0 s | 59,7 s | −15 % |
| carga extensa, APEX | 319,7 s | 263,5 s | −18 % |

### Etapa 3: perfil 2

| | Perfil 1 (motor de registros) | Perfil 2 (después de la etapa 2) |
|---|---|---|
| Tiempo con perfilador | 606,9 s | 478,6 s |
| Código propio | 320,0 s | 252,3 s |
| Sin atribuir (SQL, LOB y conversiones de Oracle) | 286,8 s | 226,3 s |
| Llamadas a `text_width_mm` | 10,36 millones | 1,77 millones |
| Conversiones de color | 4,47 millones | Una por color distinto |
| Llamadas a `num` | 16,47 millones | 9,78 millones |

Lo más caro que quedaba: los párrafos de las celdas (~68 s perfilados), porque cada celda se resolvía y medía dos veces, una para el alto de la fila y otra para dibujarla. Después venían rearmar la fila guardada (~30 s), los números del PDF (~21 s), las posiciones de las celdas (~18 s) y los bordes (~13 s).

### Etapa 4: números y posiciones (descartada)

`num` armaba el texto con aritmética en vez de `TO_CHAR` con máscara, y las posiciones de las columnas se calculaban una vez por tabla. Los PDF salieron iguales, pero no más rápidos: carga extensa pasó de 250,0 a 256,9 s en el job, y de 263,5 a 260,5 s en APEX.

La prueba aislada, con 2 millones de números, lo confirmó: la máscara tardó 2,36 s y la aritmética 2,79 s, con 0 resultados distintos. La versión nueva era más lenta, así que se descartó.

### Etapa 5: medir cada celda una sola vez (`ad6f26f`)

Al medir una fila para ver si cabe en la hoja, el motor guarda cómo quedaron sus párrafos: líneas, fragmentos y anchos. Al dibujar esa misma fila, con el mismo ancho, usa lo guardado. Las posiciones se siguen calculando con el código de siempre. Si la fila salta de hoja, se vuelve a medir como antes.

| Reporte | Etapa 2 | Etapa 5 | Ahorro |
|---|---|---|---|
| carga extensa, job | 250,0 s | 226,4 s | −9 % |
| carga extensa, APEX | 263,5 s | 232,9 s | −12 % |
| carga media alta, job | 59,7 s | 57,0 s | −5 % |

## Tiempos por reporte

Segundos en el job de `rpt_ref_run`, con la etiqueta de cada etapa.

| Reporte | Inicio | Encab. | Col. | E1 | E2 | E4 | E5 | Zlib |
|---|---|---|---|---|---|---|---|---|
| Carga corta | 2,43 | 2,82 | 2,71 | 2,58 | 2,15 | 2,65 | 2,32 | 2,98 |
| Carga de detalle | 11,47 | 14,05 | 12,22 | 11,47 | 10,44 | 10,80 | 9,76 | 12,18 |
| Carga mediana | 10,73 | 14,14 | 11,11 | 11,29 | 10,92 | 11,52 | 10,13 | 13,27 |
| Carga mínima A | 0,33 | 0,46 | 0,32 | 0,30 | 0,23 | 0,42 | 0,26 | 0,39 |
| Carga mínima B | 0,23 | 0,49 | 0,24 | 0,24 | 0,26 | 0,26 | 0,23 | 0,35 |
| carga media alta (anual) | 72,57 | 86,35 | 73,90 | 69,98 | 59,66 | 65,23 | 57,00 | 71,09 |
| carga extensa (anual) | 286,32 | 299,54 | 301,54 | 292,37 | 249,95 | 256,87 | 226,42 | 290,12 |

- **Columnas y etiquetas en rpt_ref:** Inicio = motor de registros, `despues` (ids 17–23); Encab. = encabezados continuados, `continuado` (24–30); Col. = filas por columna, `columnas` (31–37); E1 = etapa 1, `colores` (38–44); E2 = etapa 2, `recorte` (45–51); E4 = etapa 4, descartada, `numeros` (52–58); E5 = etapa 5, `unavez` (59–65); Zlib = compresión, `zlib` (66–79, junto con `zlib_plano`).
- **Encab. y Zlib:** las corridas coincidieron con carga del servidor. Todos los reportes salieron entre 15 % y 40 % más lentos, también los que no cambiaron.
- **Reportes de menos de 1 s:** sus diferencias son ruido.
- **Hojas:** están en la tabla de tamaños. carga extensa tenía 1.538 hojas antes del cambio de encabezados.

carga extensa en APEX (`rpt_perf_run`, sesión interactiva):

| Momento | Segundos | PGA máxima |
|---|---|---|
| Motor de registros | 288,33 | 1.296,8 MB |
| Filas por columna | 314,36 | 236,7 MB |
| Etapa 1 | 319,68 | — |
| Etapa 2 | 263,52 | — |
| Etapa 4 (descartada) | 260,53 | — |
| Etapa 5 | 232,90 | — |
| Con compresión, servidor cargado | 281,14 | — |

## Compresión (`e99d8ab`)

### Por qué

Sin comprimir, carga extensa pesa 151 MB. Para verlo en el navegador hay que transferirlo entero, y eso tarda. Las hojas son texto de dibujo muy repetitivo, así que se comprimen bien.

### El formato

Un PDF comprime cada hoja con `/FlateDecode`, que exige el formato **zlib**: 2 bytes de encabezado, los datos comprimidos y un control Adler-32 al final. Oracle trae `UTL_COMPRESS`, pero genera **gzip**: la misma compresión con otro envoltorio, de 10 bytes de encabezado (`1F8B0800000000000003`) y 8 de cola. Para convertir gzip en zlib hay que calcular el Adler-32 de los datos originales. En PL/SQL, recorriendo los 151 MB byte a byte, eso costaría entre 20 s y 2 minutos.

### Opciones medidas

Prueba con los primeros 30 MB de carga extensa, en hojas de 98 KB. Copiar las hojas tardó 0,58 s; ese tiempo ya está restado.

| Método | 30 MB | Proyección a carga extensa | Tamaño final |
|---|---|---|---|
| `UTL_COMPRESS` nivel 6 | 1,86 s | ~9 s | 8 % |
| Java `Deflater` nivel 6 | 2,68 s | ~13 s | 8 % |
| Java `Deflater` nivel 1 | 1,20 s | ~6 s | 11,3 % |
| Solo Adler-32 en Java | ~0 s | ~0 s | — |

| Opción | Problema | Decisión |
|---|---|---|
| A. Java `Deflater` nivel 6 (clase `RptZlib`) | Requiere Oracle JVM (la base tiene Java 1.8.0_201) | **Elegida** |
| A'. Java nivel 1 | El archivo queda ~40 % más grande (11,3 % contra 8 %) | No; `c_deflate_level` permite cambiarlo |
| B. `UTL_COMPRESS` sin Adler-32 | El PDF no cumple la norma; algún programa podría rechazarlo | Descartada |
| C. `UTL_COMPRESS` + Adler-32 en Java | Igual necesita Java, y hay que recortar el encabezado y la cola de gzip | No compensa ~3–4 s |
| D. Adler-32 en PL/SQL | 20 s a 2 minutos más | Descartada |

**Por qué la opción A.** Su costo real, de unos 10 s, es aceptable a cambio de pasar de 151 a 12 MB. La opción C ahorraría unos 3–4 s, pero no evita depender de Java y agrega la cirugía de bytes sobre gzip. Además, la misma clase Java descomprime, y eso permitió comprobar dentro de Oracle que cada hoja comprimida es idéntica a la original.

**Si la base no tiene Java,** no se instala `rpt_zlib.sql`. `RPT_PDF` compila igual y entrega el PDF sin comprimir, y `rpt_pdf.compression_error` dice por qué. `rpt_pdf.set_compression(FALSE)` apaga la compresión en la sesión.

### Costo medido

Se generó carga extensa una vez y se armó el PDF dos veces de cada forma en la misma sesión:

| `get_pdf` | Corrida 1 | Corrida 2 | Bytes |
|---|---|---|---|
| Sin comprimir | 1,23 s | 0,94 s | 151.242.749 |
| Comprimido | 11,87 s | 9,96 s | 12.179.365 |

Comprimir cuesta unos 10 s, alrededor del 4 % de carga extensa, como predijo la prueba aislada.

### La lentitud del job era el servidor

El job con compresión salió un 25–28 % más lento en todos los reportes. Pasó también en carga corta, que tiene 6 hojas y casi nada que comprimir, así que se investigó aparte:

- **Compilación:** todos los paquetes tienen `PLSQL_OPTIMIZE_LEVEL 2`, `INTERPRETED` y `PLSQL_DEBUG FALSE`, sin cambios.
- **¿Usar Java hace lenta la sesión?** Se corrió carga media alta cuatro veces seguidas en un mismo job:

| Prueba A/B | Segundos | Prueba de orden | Segundos |
|---|---|---|---|
| 1, sin comprimir | 72,00 | 1, sin comprimir | 56,24 |
| 2, comprimido | 90,99 | 2, sin comprimir | 56,26 |
| 3, sin comprimir | 86,89 | 3, comprimido | 53,20 |
| 4, comprimido | 83,73 | 4, sin comprimir | 58,44 |

En la prueba de orden las cuatro corridas tardaron casi lo mismo, y la comprimida fue la más rápida. Java no vuelve lenta la sesión. La diferencia de la prueba A/B y del job fue carga del servidor.

### Tamaños

| Reporte | Hojas | Sin comprimir | Comprimido | % del original |
|---|---|---|---|---|
| Carga extensa | 1.550 | 151.242.749 | 12.179.365 | 8,1 % |
| Carga media alta | 281 | 45.868.628 | 2.870.009 | 6,3 % |
| Carga mediana | 82 | 5.613.420 | 539.503 | 9,6 % |
| Carga de detalle | 36 | 5.518.915 | 422.880 | 7,7 % |
| Carga corta | 6 | 381.467 | 37.015 | 9,7 % |
| Carga mínima A | 1 | 16.363 | 3.955 | 24,2 % |
| Carga mínima B | 1 | 8.625 | 2.567 | 29,8 % |

Las 1.957 hojas, descomprimidas, son idénticas a las del PDF sin comprimir. El PDF comprimido de carga extensa se abrió bien en el navegador.

Cada hoja se comprime por separado al armar el PDF, así que no hace falta un búfer del tamaño del PDF completo. El BLOB que se entrega pasa de 151 a 12 MB. No se midió la PGA con compresión.

## Visor en el navegador (`ba5f898`, `cab889e`)

Con `"disposition": "viewer"`, el reporte se abre en una pestaña. El PDF se guarda en la tabla `RPT_VISOR_PDF` y ORDS lo sirve en una dirección que termina en `<nombre>.pdf`. Se borra al cerrar la pestaña, o a los 10 minutos como máximo. Lo instala `sql/modo_layout/rpt_visor.sql`.

**Efecto esperado:**
- **Generación:** el tiempo no cambia.
- **Transferencia:** el navegador recibe 12 MB en vez de 151 MB.
- **Servidor:** guarda cada PDF hasta 10 minutos; carga extensa ocupa 12 MB.
- **Página de APEX:** no se recarga mientras se genera el reporte.

Está pendiente de verificar en la base.

## Lecciones

- **Lo que ganó tiempo fue quitar llamadas.** Las etapas 1, 2 y 5 eliminaron millones de llamadas. La etapa 4 solo abarataba cada llamada y no se notó. El perfilador exagera las funciones pequeñas que se llaman millones de veces: sirve para encontrar dónde mirar, no para estimar la ganancia.
- **La memoria se midió antes de decidir.** Las filas guardadas eran el 97 % del pico, y la prueba COLUMNAS anticipó el resultado (220 MB) antes de tocar el motor.
- **El servidor cambia entre 5 % y 28 % de una corrida a otra.** Si todos los reportes cambian en la misma proporción, aunque no tengan nada en común con el cambio, es carga del servidor. Para separarla sirven las corridas alternadas en un mismo job.
- **Comparar el PDF completo permitió aceptar cada etapa sin revisar hojas a mano.** Solo se aceptaron diferencias de fecha y hora impresas.

## Pendiente

- **Etapa 6:** que `value_of` lea los valores directamente de las columnas guardadas, sin rearmar la fila completa. Estimación: unos 10 s menos en carga extensa, con riesgo medio.
- **Distancia con Oracle Reports:** carga extensa tarda 226 s; Reports, unos 60 s.
- **Visor:** instalar `rpt_visor.sql`, probarlo y decidir qué reportes lo usan.
- **Limpieza:** al terminar las pruebas, borrar de la base los objetos de verificación (`rpt_ref`, `rpt_ref_run`, `rpt_pdf_diff_resto`, `rpt_ref_zlib_run`, `rpt_pdf_zlib_check`, `rpt_zlib_inflate`, `rpt_perf`, `rpt_medicion`).
