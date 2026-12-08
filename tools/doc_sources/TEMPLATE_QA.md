# Control de calidad de las plantillas

## Propósito

Esta lista verifica que `templates\cuenta_academica_layout.docx` (la misma plantilla de `fixtures\academico\cuenta_academica\cuenta_academica.docx`) sea un ejemplo válido del contrato 1.0 y que su apariencia siga siendo estable al cambiar el generador. La plantilla es un dato de prueba del compilador, no un documento que se carga en Oracle APEX.

## Generación reproducible

```flujo
# Figura 1. Ciclo de control de calidad de la plantilla
Informática | Ejecutar el generador | tools\generate_layout_template.py
? QA | ¿git status sin cambios en los dos .docx? | No: el generador cambió; revisar si fue intencional
QA | Inspección estructural | encabezado y pie, tablas de maquetación, tablas de datos con totales
QA | Compilar la demo | layout.json, rpt_cuenta_academica.sql y apex_process.sql se generan automáticamente
QA | Vista previa e inspección | normal, estrés y extremo
? QA | ¿Todos los puntos conformes? | No: corregir el generador y repetir el ciclo completo
QA | Confirmar los cambios | plantilla, demo recompilada y documentación
```

1. Desde la raíz del proyecto, con el entorno `.venv` preparado:

```
# Escribe fixtures\academico\cuenta_academica\cuenta_academica.docx y templates\cuenta_academica_layout.docx
.\.venv\Scripts\python.exe tools\generate_layout_template.py
```

2. Confirmar con `git status` que ninguno de los dos `.docx` cambió: el generador fija fechas y orden del ZIP para que el resultado sea idéntico byte a byte.
3. `fixtures\academico\cuenta_academica\cuenta_academica.docx` debe ser idéntico a `templates\cuenta_academica_layout.docx`.
4. Solo si se cambió el generador a propósito, confirmar los nuevos `.docx`, recompilar la demo y repetir esta lista completa.

## Inspección estructural

Comprobar con el lector del propio compilador y, cuando sea necesario, inspeccionando el OOXML:

- el archivo es `.docx`, no `.docm`;
- el encabezado de Word contiene `{{FIELD:SISTEMA}}`, `{{REPORT_TITLE}}` y `{{GENERATED_AT|…}}`;
- el pie de Word contiene `{{APP_USER}}`, `{{PAGE}}` y `{{PAGES}}`;
- la cabecera del alumno usa `{{FIELD:ALUMNO.…}}` en tablas de maquetación con bordes visibles y blancos;
- cada tabla de datos (`CUOTAS`, `CAJA`, `TRANSFERENCIAS`, `ATRASOS`) tiene títulos, una fila con `{{COLUMN:CONSULTA.COLUMNA}}` y una fila de totales con `{{SUM:…}}`;
- el recuadro de resumen usa `{{FIELD:RESUMEN.…}}`;
- no hay relaciones externas, macros, formas, objetos OLE, campos Word, comentarios, cambios controlados ni tablas anidadas.

## Compilación esperada

Compilar `fixtures\academico\cuenta_academica` y verificar:

- el diagnóstico no contiene errores;
- `git status` no muestra cambios en `rpt_cuenta_academica.sql`, `apex_process.sql`, `generado\layout.json` ni `generado\validation.json` (la prueba `test_example_outputs_match_a_fresh_compilation` lo comprueba);
- el papel, los márgenes y la orientación de `layout.json` coinciden con el Word;
- repetir la compilación produce JSON y SQL idénticos.

## Vista previa e inspección visual

Abrir la vista previa de la demo (pestaña Vista previa o `vista-previa --project fixtures\academico\cuenta_academica --abrir`) en los modos normal, estrés y extremo. Confirmar:

- tamaño de página y márgenes correctos;
- encabezado y pie en cada hoja, con el número de página;
- títulos de las tablas de datos repetidos al continuar en otra hoja;
- ningún texto cortado, superpuesto o pegado al borde;
- bordes visibles y blancos donde el Word los tiene;
- totales debajo de cada tabla;
- ninguna página en blanco adicional.

La aceptación final del PDF se hace en Oracle con `datos_prueba.sql` instalado (`README.md`).

## Disposición lateral

El compilador admite dos o tres columnas explícitas mediante COLUMNS, TABLE, AFTER y COLUMNS_END. Consulte la sección 13.6 del Manual de uso.

- Comprobar que los anchos y separaciones caben entre márgenes y cada tabla cabe en su columna, incluida su sangría.
- Probar C debajo de B con AFTER:A: con A larga y B corta debe quedar espacio debajo de B; con B más larga, C debe esperar a B. Sin AFTER, C debe continuar apenas termine B.
- Probar tablas que ocupan varias páginas: las columnas comparten las hojas, sin páginas adicionales por dibujar una columna después de otra. El contenido posterior espera al final más tardío del conjunto.
- Probar tres columnas, tablas estáticas, tablas de datos, cero filas, encabezados repetidos, grupos y totales. Confirmar el número total de páginas en encabezado y pie.
- En una tabla con mes, día contable y comprobante, provocar saltos al abrir otro día, al abrir otro comprobante y dentro del detalle. Confirmar que el mes y los títulos de columna reaparecen, y que `GROUP_REPEAT` conserva el día vigente sin duplicar el grupo nuevo. Una fila separadora con `GROUP` y altura mínima debe separar cada nuevo día, sin reaparecer cuando continúa el mismo día. Verificar también una hoja con solo el cierre: conserva únicamente los títulos `GROUP_REPEAT` de los grupos que contienen ese cierre.
- Rechazar identificadores duplicados, referencias adelantadas o no vecinas, referencias a una tabla que ya no es la última de su columna, grupos sin cerrar, tablas sin TABLE, anchos excesivos y combinaciones incompatibles con KEEP, REPORT_BOTTOM o GROUP_BOTTOM.
- Ejecutar `tests/test_side_layout.py` localmente y `tests/test_side_layout_oracle.py` contra Oracle de pruebas con el body RPT_LAYOUT actualizado. La vista previa HTML no sustituye la comprobación del PDF real.
- Repetir con columnas nativas de Word: anchos iguales y distintos, separaciones distintas y saltos explícitos. Comprobar las transiciones continuas desde y hacia contenido de ancho completo, con encabezados/pies vinculados y geometría constante.
- Confirmar que TABLE sigue siendo obligatorio y AFTER explícito. Sin número de columna, TABLE debe seguir los saltos de Word; con número, rechazar contradicciones. Rechazar saltos dentro de tablas, junto a texto, excesivos, saltos de página, mezclas con COLUMNS, líneas separadoras y cambios de geometría o encabezado entre secciones. Comparar las posiciones del PDF con una plantilla equivalente que use COLUMNS.

## Bordes

- Probar single/thick, dotted, dashed, dashSmallGap, dotDash, dotDotDash, double y triple en lados horizontales y verticales, tanto en tablas estáticas como de datos y de encabezado/pie.
- Comprobar grosor en puntos y color RGB, bordes internos, herencia del estilo base, precedencia del borde de celda y eliminación explícita con nil/none. Double/triple deben conservar su ancho total y sus líneas separadas.
- Confirmar que los estilos no admitidos producen LAYOUT-BORDER-001 y salen continuos; los colores inválidos deben avisar con LAYOUT-BORDER-002 y usar negro.
- Verificar que los bordes JSON antiguos de dos elementos siguen funcionando y que los puntos/guiones no afectan a una línea continua dibujada después.
- Ejecutar `tests/test_border_styles.py` y, con los paquetes actualizados y conexión de pruebas, `tests/test_border_styles_oracle.py`. La vista previa aproxima patrones compuestos; la aceptación del PDF debe hacerse en Oracle.
