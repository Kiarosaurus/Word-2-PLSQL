# Preguntas frecuentes de la migración desde Oracle Reports

## 1. ¿Dónde quedó mi Formula Column?

En `generado\codigo_reports\<fórmula>.sql`, convertida a PL/SQL del package del reporte. Se edita en la pestaña SQL de la ventana. El archivo reemplaza a la función del `.rdf` al compilar; el `.rdf` no cambia. Si la fórmula usa algo del paquete SRW que no se convierte, o un nombre que no existe en el Modelo de Datos, el compilador lo marca (LAYOUT-REPORTS-011) y el archivo trae el código original para corregirlo (Manual, sección 13.4).

## 2. ¿Y los Summary Column?

Un total de la tabla se escribe en el Word como `{{SUM:CONSULTA.COLUMNA}}` en la fila de totales (o `{{AVG:…}}`, `{{COUNT:…}}`…). Con el RDF cargado, `{{FIELD:CS_TOTAL}}` también funciona: el compilador traduce el nombre del Summary Column a su consulta y columna.

## 3. ¿Cómo se traduce un Format Trigger que oculta un marco?

Los disparadores simples que ocultan datos (por ejemplo `:CS_TOTAL > 0`) se convierten solos. Los de marcos que no, aparecen como `LAYOUT-REPORTS-020`; los de campos y textos fijos que el Word no declara, como `LAYOUT-REPORTS-021`. «Ver detalle» muestra el código, sus referencias y las opciones; trasládelos con `{{SHOW_IF:…}}` (también en un párrafo o una celda fija), `{{LABEL:…}}`, `{{HIDE_EMPTY}}` o el `WHERE` de la consulta (Manual, sección 13.5.5). Los disparadores que solo cambian el aspecto no se convierten: el aspecto lo define el Word.

## 4. ¿Por qué el SQL tiene un ORDER BY que no puse?

Para que los grupos funcionen, las filas deben llegar ordenadas por las columnas de cada grupo: Oracle Reports las ordenaba solo, según el «Break Order» de cada grupo. El compilador antepone ese orden (por la posición de cada columna) al ORDER BY de la consulta en el package. Si cambia el ORDER BY a mano, no hace falta repetir las columnas de los grupos.

## 5. ¿Qué hago con SRW.DO_SQL, SRW.REFERENCE y &date?

`SRW.DO_SQL('select … into :X from …')` con `SRW.REFERENCE` se convierte en un SELECT INTO estático, sin el COMMIT. Las demás llamadas SRW quedan marcadas para corregirlas en `generado\codigo_reports\`. La sustitución `&ITEM` no existe en APEX: use `:ITEM` como bind (SQL-013).

## 6. Los DB links: ¿por qué me exige ponerlos en todas las tablas?

Porque en APEX el package corre en otro esquema. Si una tabla usa `@DL_11G` y otra no, esa otra se buscaría en el esquema de APEX y el reporte fallaría o daría otros datos (`LAYOUT-DBLINK-001` y `002`). Póngaselo en la pestaña Proyecto › Tablas y funciones, o con `origenes tablas --tabla X --esquema BDATOS --dblink DL_11G`. Si el objeto está en el esquema de APEX a propósito, agréguelo a los objetos locales («Es local a propósito» o `origenes locales --agregar X`).

## 7. ¿Por qué cada grupo empieza en una hoja nueva?

`{{GROUP_END:…}}` cierra el grupo **y salta de hoja**, como el «Page Break After» de Reports. Para seguir en la misma hoja use `{{GROUP_END_NO_BREAK:…}}`. `{{GROUP_END_BREAK:…}}` es un sinónimo de `GROUP_END` que dice en el nombre que salta.

## 8. ¿Cómo pongo las firmas al pie de la última hoja?

Escriba `{{REPORT_BOTTOM}}` al comienzo del párrafo de las firmas: ese párrafo y lo que sigue van a la última hoja, pegados al pie. Para que un bloque no se parta entre dos hojas, enciérrelo entre `{{KEEP}}` y `{{KEEP_END}}` (Manual, sección 13.5.6).

## 9. ¿Qué es la versión base y cuándo vuelvo a ella?

Es el SQL tal como salió de la migración, guardado en `.versiones\base\`. No cuenta entre las 3 versiones y no se borra. Sirve para ver qué cambió desde la migración o para volver al SQL original de una consulta si una edición salió mal: «Comparar con la base» y «Volver a la base», arriba del editor en la pestaña SQL.

## 10. ¿Puedo cambiar el orden de las columnas del SELECT?

En un proyecto nuevo, sí: el Word usa las columnas por nombre. En uno migrado, la revisión avisa si una columna cambió de posición (`SQL-REV-012`, advertencia), porque alguna fórmula o el código convertido podría depender del orden original. Si no depende, ignore el aviso.
