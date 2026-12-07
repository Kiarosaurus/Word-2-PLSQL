# Marcadores en una página

*Documento generado desde el código del compilador (`tools/build_documentation.py`): no lo edite a mano.*

Los marcadores se escriben en el Word entre dos llaves, sin espacios: `{{COLUMN:CONSULTA.COLUMNA}}`. La pestaña Insertar de la ventana los escribe por usted. «Q» es la consulta y «C» la columna.

## ¿Qué fila de grupo uso?

| Quiero… | Uso |
|---|---|
| Una fila que se imprime al cambiar el grupo | `{{GROUP:Q.C}}` |
| … y que se repita si el grupo sigue en otra hoja | `{{GROUP_REPEAT:Q.C}}` |
| Una fila que sale al comenzar el grupo, sin repetirse nunca | `{{GROUP_HEADER:Q.C}}` |
| Títulos de la tabla solo al inicio | `{{TABLE_HEADER:Q}}` |
| Títulos de la tabla en cada hoja | `{{PAGE_HEADER:Q}}` o `{{TABLE_HEADER_REPEAT:Q}}` |
| Cerrar el grupo y seguir en la misma hoja | `{{GROUP_END_NO_BREAK:Q.C}}` |
| Cerrar el grupo y empezar el siguiente en una hoja nueva | `{{GROUP_END:Q.C}}` o `{{GROUP_END_BREAK:Q.C}}` |
| Cerrar grupos anidados | `{{GROUP_END_N1:…}}` (el más interno), `{{GROUP_END_N2:…}}`… |

## Valor

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{AUTO:F_NOMBRE}}` | Campo del RDF: el compilador decide si es FIELD, COLUMN o SUM según la fila. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | layout |
| `{{FIELD:CONSULTA.COLUMNA}}` | Un valor aislado: parámetro, constante o primera fila de una consulta. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | ambos |
| `{{LABEL:CONSULTA.COLUMNA\|Observación:}}` | Rótulo que solo aparece si la columna tiene valor. | En cualquier lugar del Word. | Después de \| va el rótulo, que solo se imprime si la columna tiene valor. | layout |
| `{{COLUMN:CONSULTA.COLUMNA}}` | Valor de cada registro: la fila que lo contiene se repite por registro. | Solo en la fila que se repite (detalle) o la fila de grupo. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | ambos |

## Total

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{SUM:CONSULTA.COLUMNA\|FM999G999G990D00}}` | Suma de la columna en la tabla, el grupo que se abre o el que se cierra. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | layout |
| `{{AVG:CONSULTA.COLUMNA\|990.00}}` | Promedio de los valores no nulos (mismo ámbito que SUM). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | layout |
| `{{COUNT:CONSULTA.COLUMNA}}` | Cantidad de valores no nulos (mismo ámbito que SUM). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | layout |

## Fila

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{TABLE_HEADER:CONSULTA}}` | Fila de títulos que solo se imprime al inicio de la tabla. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |
| `{{PAGE_HEADER:CONSULTA}}` | Fila de títulos que se repite en cada página donde continúa la tabla. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |
| `{{GROUP_HEADER:CONSULTA.COLUMNA}}` | Fila que se imprime al comenzar cada grupo y no se repite al continuar. | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |
| `{{TABLE_HEADER_REPEAT:CONSULTA}}` | Fila de títulos que se repite en cada página donde sigue la tabla (el mismo efecto que PAGE_HEADER, que no es el encabezado de página de Word). | Solo en la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |

## Grupo

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{GROUP_REPEAT:CONSULTA.COLUMNA}}` | Fila de grupo que además se repite al continuar el grupo en otra página. | Solo en la fila de grupo. | No lleva. | layout |
| `{{GROUP_BOTTOM:CONSULTA.COLUMNA}}` | Tabla que va al pie de la hoja en cada cierre de grupo. | Solo en la tabla al pie de la hoja del grupo. | No lleva. | layout |
| `{{GROUP_END:CONSULTA.COLUMNA}}` | Cierre de grupo: estas filas se imprimen al terminar cada grupo; el siguiente grupo empieza en una hoja nueva. | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. | layout |
| `{{GROUP:CONSULTA.COLUMNA}}` | Fila de grupo: se imprime cada vez que cambia el valor (ruptura). | Solo en la fila de grupo. | No lleva. | layout |
| `{{GROUP_END_NO_BREAK:CONSULTA.COLUMNA}}` | Cierre de grupo sin salto de página. | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. | layout |
| `{{GROUP_END_N1:CONSULTA.COLUMNA}}` | Cierre de grupos anidados: N1 es el más interno; cada número mayor, uno más externo. | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. | layout |
| `{{GROUP_END_BREAK:CONSULTA.COLUMNA}}` | Cierre de grupo con salto de página: igual que GROUP_END, pero lo dice en el nombre (el grupo siguiente empieza en una hoja nueva). | Solo en un párrafo del cuerpo o una fila de totales o de cierre. | No lleva. | layout |

## Página

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{PAGE}}` | Número de la página actual. | Solo en el encabezado o el pie de Word. | No lleva. | layout |
| `{{PAGE}} DE {{PAGES}}` | Cantidad total de páginas. | Solo en el encabezado o el pie de Word. | No lleva. | layout |

## Sistema

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{REPORT_TITLE}}` | Título del reporte (title del proyecto). | En cualquier lugar del Word. | No lleva. | ambos |
| `{{APP_USER}}` | Usuario de APEX que genera el reporte. | En cualquier lugar del Word. | No lleva. | ambos |
| `{{GENERATED_AT\|DD/MM/YYYY}}` | Fecha y hora de generación. | En cualquier lugar del Word. | Opcional: después de \| va el formato, por ejemplo 999,990.00 (números) o DD/MM/YYYY (fechas). | ambos |

## Región

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{WRAP}}` | La celda ajusta su texto en varias líneas. | En cualquier lugar del Word. | No lleva. | layout |
| `{{REPORT_BOTTOM}}` | Desde este párrafo, el contenido va al pie de la última hoja (firmas). | Solo en un párrafo del cuerpo. | No lleva. | layout |
| `{{KEEP_END}}` | Cierra el bloque que se imprime en una sola hoja. | Solo en un párrafo del cuerpo, una celda de una tabla de maquetación, la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |
| `{{KEEP}}` | Abre un bloque que se imprime completo en una misma hoja. | Solo en un párrafo del cuerpo, una celda de una tabla de maquetación, la fila de títulos de una tabla de datos, la fila de grupo o una fila de totales o de cierre. | No lleva. | layout |

## Visibilidad

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{SHOW_IF:CONSULTA.COL1, CONSULTA.COL2}}` | La fila (o el grupo) se imprime si alguna columna es distinta de 0. | Solo en la fila que se repite (detalle) o la fila de grupo. | Columnas de la consulta de la tabla, separadas por comas. | layout |
| `{{HIDE_EMPTY}}` | El grupo no se imprime si no le quedan filas visibles. | Solo en la fila de grupo. | No lleva. | layout |
| `{{SHOW_EMPTY}}` | El grupo padre se imprime aunque el detalle no tenga filas. | Solo en la fila de grupo. | No lleva. | layout |
| `{{ROW_IF:MES='12'}}` | La fila estática se imprime solo si el parámetro tiene ese valor. | Solo en una celda de una tabla de maquetación. | PARAMETRO='valor': un parámetro VARCHAR2 del proyecto y el valor entre comillas simples. | layout |

## Columnas

| Marcador | Qué hace | Dónde va | Después de `:` o `\|` | Modo |
|---|---|---|---|---|
| `{{COLUMNS:80,80\|6}}` | Abre tablas lado a lado: anchos en mm y separación. | Solo en un párrafo del cuerpo. | Anchos de cada tabla en mm, separados por comas; después de \|, la separación entre ellas en mm. | layout |
| `{{COLUMNS_END}}` | Cierra las tablas lado a lado. | Solo en un párrafo del cuerpo. | No lleva. | layout |
| `{{TABLE:A\|1}}` | Nombra la tabla siguiente y elige su columna. | Solo en un párrafo del cuerpo. | Nombre de la tabla; después de \|, el número de columna (1, 2…). | layout |
| `{{TABLE:C\|2}}{{AFTER:A}}` | La tabla espera además al final de otra tabla vecina. | Solo en un párrafo del cuerpo. | Nombre de la tabla vecina que esta espera. | layout |

## Sinónimos antiguos

Se siguen aceptando, pero la paleta ya no los ofrece:

- `{{KEEP_BOTTOM:CONSULTA.COLUMNA}}`: Sinónimo de GROUP_BOTTOM.

