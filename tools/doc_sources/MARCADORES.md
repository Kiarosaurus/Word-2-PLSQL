# Marcadores en una página

*Documento generado desde el código del compilador (`tools/build_documentation.py`): no lo edite a mano.*

Los marcadores se escriben en el Word entre dos llaves, sin espacios: `{{COLUMN:CONSULTA.COLUMNA}}`. La pestaña Insertar de la ventana los escribe por usted. «Q» es la consulta y «C» la columna.

## ¿Qué fila de grupo uso?

| Quiero… | Uso |
|---|---|
| Una fila que se imprime al cambiar el grupo | `{{GROUP:Q.C}}` |
| … y que se repita si el grupo sigue en otra hoja | `{{GROUP_REPEAT:Q.C}}` |
| Títulos de la tabla solo al inicio | `{{TABLE_HEADER:Q}}` |
| Títulos de la tabla en cada hoja | `{{TABLE_HEADER_REPEAT:Q}}` |
| Cerrar el grupo y seguir en la misma hoja | `{{GROUP_END_NO_BREAK:Q.C}}` |
| Cerrar el grupo y empezar el siguiente en una hoja nueva | `{{GROUP_END_BREAK:Q.C}}` |
| Cerrar grupos anidados | Una fila por nivel, del interno al externo |

## Valor

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{AUTO:F_NOMBRE}}` | Campo del RDF: el compilador decide si es FIELD, COLUMN o SUM según la fila. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |
| `{{FIELD:CONSULTA.COLUMNA}}` | Un valor aislado: parámetro, constante o primera fila de una consulta. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |
| `{{COLUMN:CONSULTA.COLUMNA}}` | Valor de cada registro: la fila que lo contiene se repite por registro. | Solo en la fila que se repite (detalle) o la fila de grupo. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |

## Total

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{SUM:CONSULTA.COLUMNA\|FM999G999G990D00}}` | Suma de la columna en la tabla, el grupo que se abre o el que se cierra. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |
| `{{AVG:CONSULTA.COLUMNA\|990.00}}` | Promedio de los valores no nulos (mismo ámbito que SUM). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |
| `{{COUNT:CONSULTA.COLUMNA}}` | Cantidad de valores no nulos (mismo ámbito que SUM). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |

## Fila

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{TABLE_HEADER_REPEAT:CONSULTA}}` | Fila de títulos que se imprime al inicio de la tabla y arriba de cada hoja donde la tabla sigue (no es el encabezado de página de Word). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. |
| `{{TABLE_HEADER:CONSULTA}}` | Fila de títulos que solo se imprime una vez, al inicio de la tabla. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. |

## Grupo

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{GROUP_REPEAT:CONSULTA.COLUMNA}}` | Fila de grupo que además se repite arriba de cada hoja donde sigue el grupo. | Solo en la fila de grupo. | No lleva. |
| `{{GROUP_BOTTOM:CONSULTA.COLUMNA}}` | Tabla que va al pie de la hoja en cada cierre de grupo. | Solo en la tabla al pie de la hoja del grupo. | No lleva. |
| `{{GROUP_END_BREAK:CONSULTA.COLUMNA}}` | Cierre de grupo: sus filas se imprimen al terminar cada grupo y el grupo siguiente empieza en una hoja nueva. | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. |
| `{{GROUP_END_NO_BREAK:CONSULTA.COLUMNA}}` | Cierre de grupo: sus filas se imprimen al terminar cada grupo y el grupo siguiente sigue en la misma hoja. | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. |
| `{{GROUP:CONSULTA.COLUMNA}}` | Fila de grupo: se imprime una vez cada vez que cambia el valor; no se repite al continuar el grupo en otra hoja. | Solo en la fila de grupo. | No lleva. |

## Página

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{PAGE}}` | Número de la página actual. | Solo en el encabezado o el pie de Word. | No lleva. |
| `{{PAGE}} DE {{PAGES}}` | Cantidad total de páginas. | Solo en el encabezado o el pie de Word. | No lleva. |

## Sistema

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{REPORT_TITLE}}` | Título del reporte (title del proyecto). | En cualquier lugar del Word. | No lleva. |
| `{{APP_USER}}` | Usuario de APEX que genera el reporte. | En cualquier lugar del Word. | No lleva. |
| `{{GENERATED_AT\|DD/MM/YYYY}}` | Fecha y hora de generación. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). |

## Región

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{REPORT_BOTTOM}}` | Desde este párrafo, el contenido va al pie de la última hoja (firmas). | Solo en un párrafo del cuerpo. | No lleva. |
| `{{KEEP_END}}` | Cierra el bloque que se imprime en una sola hoja. | Solo en un párrafo del cuerpo, una celda de una tabla de maquetación, la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. |
| `{{KEEP}}` | Abre un bloque que se imprime completo en una misma hoja. | Solo en un párrafo del cuerpo, una celda de una tabla de maquetación, la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. |

## Visibilidad

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{LABEL_IF:CONSULTA.COLUMNA\|Observación:}}` | Texto fijo que solo se imprime si la columna tiene valor (no imprime el valor: póngalo antes de un FIELD). | En cualquier lugar del Word. | Después de \| va el texto, que solo se imprime si la columna tiene valor. |
| `{{SHOW_IF_NONZERO:CONSULTA.COL1, CONSULTA.COL2}}` | La fila (o el grupo, o el párrafo fuera de las tablas de datos) se imprime si alguna columna tiene valor distinto de 0. | Solo en un párrafo del cuerpo, una celda de una tabla de maquetación, la fila que se repite (detalle) o la fila de grupo. | Columnas separadas por comas: en una tabla de datos, de su consulta; en un párrafo o una celda fija, CONSULTA.COLUMNA leída como {{FIELD:}} (texto no vacío, número distinto de 0). |
| `{{HIDE_EMPTY}}` | El grupo no se imprime si no le quedan filas visibles. | Solo en la fila de grupo. | No lleva. |
| `{{SHOW_EMPTY}}` | El grupo padre se imprime aunque el detalle no tenga filas. | Solo en la fila de grupo. | No lleva. |
| `{{SHOW_IF_PARAM:MES='12'}}` | La fila fija (tabla sin detalle) se imprime solo si el parámetro tiene ese valor. | Solo en una celda de una tabla de maquetación. | PARAMETRO='valor': un parámetro VARCHAR2 del proyecto y el valor entre comillas simples. |

## Columnas

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{COLUMNS:80,80\|6}}` | Abre tablas lado a lado: anchos en mm y separación. | Solo en un párrafo del cuerpo. | Anchos de cada tabla en mm, separados por comas; después de \|, la separación entre ellas en mm. |
| `{{COLUMNS_END}}` | Cierra las tablas lado a lado. | Solo en un párrafo del cuerpo. | No lleva. |
| `{{TABLE:A\|1}}` | Nombra la tabla siguiente y elige su columna. | Solo en un párrafo del cuerpo. | Nombre de la tabla; después de \|, el número de columna (1, 2…). |
| `{{TABLE:C\|2}}{{AFTER:A}}` | La tabla espera además al final de otra tabla vecina. | Solo en un párrafo del cuerpo. | Nombre de la tabla vecina que esta espera. |

## Formato

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` |
|---|---|---|---|
| `{{WRAP}}` | La celda ajusta su texto en varias líneas. | En cualquier lugar del Word. | No lleva. |

