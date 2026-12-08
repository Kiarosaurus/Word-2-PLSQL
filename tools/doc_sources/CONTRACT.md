# Contrato funcional y técnico

## Compilador Word restringido para reportes Oracle APEX

**Versión del contrato:** 1.0  
**APEX objetivo:** 24.2  
**Motor de salida en el servidor:** `RPT_PDF` y `RPT_LAYOUT` (PL/SQL), más un package `RPT_<CÓDIGO>` por reporte  
**Herramienta de autoría:** Microsoft Word, usada únicamente por personal de Informática  
**Dependencias de ejecución adicionales en el servidor:** ninguna fuera de la base de datos

## 1. Objetivo y frontera del producto

El producto permite que personal de Informática diseñe en Word un reporte, lo compile localmente y lo publique en APEX como un package PL/SQL más un proceso breve. En ejecución, el package consulta Oracle con SQL enlazado y `RPT_LAYOUT` dibuja el PDF con `RPT_PDF`.

El DOCX es un artefacto de diseño local. **No se carga, interpreta ni almacena en el servidor APEX.** El compilador produce una definición JSON, el package del reporte y un bloque PL/SQL. Por ello, Word y Python no son dependencias del ambiente productivo.

La versión 1.0 admite:

- textos, tablas de maquetación y tablas de datos, con celdas combinadas;
- una o varias consultas SQL de solo lectura (`SELECT` o `WITH`), enlazadas por sus columnas;
- grupos con cabecera y cierre, totales `SUM`, `AVG` y `COUNT`, y saltos de página;
- encabezado y pie de Word con número de página;
- columnas laterales, bordes con estilo e imágenes de Static Application Files;
- tipografía, tamaño, negrita, cursiva, subrayado, color, fondos, bordes, alineación, papel y márgenes del Word;
- parámetros tipados enlazados a Page Items y constantes del proyecto.

No es un conversor general de Word ni un reemplazo completo de Oracle Reports, BI Publisher o AOP.

## 2. Flujo contractual

1. Informática diseña el DOCX con marcadores `{{...}}`.
2. «Nuevo desde Word» crea **automáticamente** el proyecto: `generado/<nombre>.report.json` y un `generado/q_<consulta>.sql` por consulta.
3. Informática completa las consultas, los parámetros y las constantes; puede editar esos archivos a mano en cualquier momento.
4. El compilador valida y genera **automáticamente**:
  - `layout.json`, definición canónica y versionada;
  - `validation.json`, diagnósticos reproducibles;
  - `rpt_<nombre>.sql`, el package del reporte con sus consultas y su layout;
  - `apex_process.sql`, llamada mínima a `RPT_<CÓDIGO>.BUILD`.
5. Informática instala el package y pega el proceso en APEX.
6. En ejecución, el package:
  - recibe los valores de los Page Items como parámetros tipados;
  - abre las consultas con esos valores como binds;
  - recorre el layout, calcula grupos, totales y saltos;
  - devuelve el PDF, que el proceso entrega al navegador.

```flujo
# Figura 1. Flujo contractual: fase local y fase de ejecución
Informática | Plantilla Word | marcadores {{...}} en textos y tablas
Compilador | Nuevo desde Word | .report.json y q_*.sql creados automáticamente
Informática | Completar consultas y proyecto | edición directa permitida
Compilador | Validación | DOCX, SQL, proyecto y coherencia entre ellos
Compilador | Emisión automática | layout.json, validation.json, rpt_<nombre>.sql y apex_process.sql
APEX | Proceso de descarga | contiene apex_process.sql
RPT_<CÓDIGO> | BUILD | Page Items → parámetros tipados → consultas con binds
RPT_LAYOUT + RPT_PDF | PDF | descarga, en línea o en una pestaña (RPT_VISOR)
```

## 3. Lenguaje DOCX permitido

### 3.1 Estructura

El Word define el papel, los márgenes, el encabezado y el pie, y un cuerpo de párrafos y tablas. Las tablas sin `{{COLUMN:...}}` se dibujan tal cual (maquetación). Una tabla con una fila de `{{COLUMN:CONSULTA.COLUMNA}}` es una tabla de datos: esa fila se repite por cada registro; las filas anteriores son cabecera y las posteriores, totales y cierres. El Manual de uso, sección 13.1, describe cada elemento.

### 3.2 Placeholders

Los marcadores se escriben con dos llaves, en mayúsculas o minúsculas, sin espacios no ASCII. Consulte el [catálogo de marcadores](MARCADORES.md) para ver dónde va cada uno y qué admite después de la barra.

| Marcador | Significado |
|---|---|
| `{{REPORT_TITLE}}` | `title` del proyecto |
| `{{FIELD:CONSULTA.COLUMNA}}` | Valor de la primera fila de la consulta |
| `{{FIELD:NOMBRE}}` | Parámetro o constante del proyecto |
| `{{COLUMN:CONSULTA.COLUMNA}}` | Valor de la fila actual en una tabla de datos |
| `{{SUM:…}}`, `{{AVG:…}}`, `{{COUNT:…}}` | Totales de la tabla o del grupo |
| `{{GROUP:…}}`, `{{GROUP_END_BREAK:…}}` | Apertura y cierre de grupo |
| `{{APP_USER}}`, `{{GENERATED_AT}}` | Usuario de APEX y fecha de generación |
| `{{PAGE}}`, `{{PAGES}}` | Página y total de páginas (encabezado o pie) |

Un formato se indica después de una barra vertical: `{{COLUMN:CUOTAS.TOTAL|FM999G999G990D00}}`. Se convierte con `TO_CHAR`.

### 3.3 Formato admitido

Se toman del Word el tamaño y los márgenes de la página, las fuentes (impresas como Helvetica, con negrita, cursiva, subrayado y tachado), tamaños, colores, fondos, alineación, sangrías, espaciado, alto de fila y bordes por lado de celda. Los textos se ajustan al ancho de su celda después de sustituir los marcadores. Todo se extrae **automáticamente** en cada compilación.

### 3.4 Elementos prohibidos

La compilación falla si detecta:

- WordArt, cuadros de texto, formas, gráficos o SmartArt; imágenes que no indiquen un archivo de Static Application Files;
- tablas anidadas;
- campos de Word, macros o documentos `.docm`;
- comentarios, notas al pie o al final, o cambios controlados pendientes (incluidos los cambios de formato);
- texto oculto (`w:vanish`), en el documento o en un estilo;
- envoltorios cuyo texto Word muestra pero el compilador no puede interpretar con seguridad: etiquetas inteligentes, XML personalizado, texto ruby, bloques de dirección de texto y contenido alternativo de compatibilidad;
- símbolos insertados, ecuaciones y subdocumentos;
- relaciones externas, objetos incrustados y rutas que salgan del paquete ZIP;
- marcadores desconocidos con forma `{{...}}`, o con espacios no ASCII (por ejemplo, un espacio de no separación) dentro de las llaves.

## 4. Consulta SQL y parámetros

### 4.1 SQL admitido

Cada consulta es una sola sentencia SQL de hasta 32 767 bytes UTF-8 cuyo primer token efectivo es `SELECT` o `WITH`. Antes de ese token solo se admiten comentarios y espacios, tabuladores o saltos de línea ASCII. No se admite punto y coma terminal, SQL*Plus, bloque PL/SQL, DML, DDL, `SELECT ... INTO` ni `FOR UPDATE`.

Tampoco se admite la sintaxis de sustitución de APEX `&ITEM.` fuera de literales y comentarios: APEX la reemplazaría por el valor de sesión antes de ejecutar el proceso, lo que equivale a concatenar. Para impedirlo en cualquier caso, el código generado emite cada carácter `&` de cualquier literal como `chr(38)`; por eso un `&ITEM.` dentro de un literal o comentario se conserva como texto y solo produce una advertencia.

Las variables `:NOMBRE` de las consultas son parámetros del proyecto o, en reportes migrados desde Oracle Reports, columnas de otra consulta (Data Links). Nunca se concatenan valores en el SQL. La validación es léxica y conservadora: no sustituye los privilegios de Oracle.

### 4.2 Parámetros y Page Items

Cada parámetro se declara en `parameters` con `name` (el bind), `item` (el Page Item), `type` (`VARCHAR2`, `NUMBER` o `DATE`), `required` y, para `DATE`, `format_mask`. Los Page Items siguen el patrón `P<número>_NOMBRE` o `P0_NOMBRE`. No pueden usarse como parámetros los nombres reservados de APEX (`APP_USER`, `APP_ID`, `REQUEST`…). El proceso generado pasa cada Page Item al argumento del mismo nombre de `BUILD`; un parámetro requerido vacío detiene el reporte con -20740.

### 4.3 Constantes

Un `{{FIELD:NOMBRE}}` que no es parámetro ni columna se declara en `constants` como texto fijo. Los nombres de constantes no pueden repetir un parámetro ni ser nombres reservados.

### 4.4 Valores LOV

El compilador no lee la configuración de un LOV de la página. La consulta debe devolver el *display value* con un `JOIN` o una vista de dominio.

## 5. Proyecto `.report.json`

| Propiedad | Obligatoria | Contenido |
|---|---|---|
| schema | sí | exactamente corporate-layout-project/1.0 |
| report_id | sí | identificador; nombra el package `RPT_<REPORT_ID>` |
| template | sí | ruta relativa del DOCX, dentro de la carpeta del proyecto |
| title | sí | hasta 255 bytes UTF-8; reemplaza `{{REPORT_TITLE}}` |
| file_name | no | nombre del PDF, sin extensión: letras, números, `_` o `-`, hasta 180 |
| package | no | nombre del package si no es `RPT_<REPORT_ID>` |
| parameters | no | sección 4.2 |
| queries | no | consulta → archivo `q_<consulta>.sql`; un documento sin datos puede no tener consultas |
| constants | no | sección 4.3 |
| disposition | no | `attachment` (predeterminado), `inline` o `viewer` |
| visibility, show_empty_tables, bottom_anchor | no | visibilidad y anclaje al pie (Manual, sección 13.5) |
| reports_model, reports_code, local_objects | no | migración desde Oracle Reports (Manual, sección 13.4) |

El archivo es JSON estricto, sin claves desconocidas ni duplicadas. Las rutas no pueden salir de la carpeta del proyecto.

## 6. Definición JSON compilada

`layout.json` se genera **automáticamente** en cada compilación; nunca es una entrada. Contiene `schema_version` (`layout/1.0`), `compiler`, `source` (nombre y SHA-256 del DOCX), `report`, `parameters`, `queries` (archivo, SQL y binds de cada consulta), `constants` y `layout` (`page`, `header`, `body`, `footer`). Es la definición auditable: el package del reporte incrusta ese mismo layout.

| Archivo | Dónde | Cuándo |
|---|---|---|
| rpt_<nombre>.sql, apex_process.sql | proyectos/<nombre>/ | compilación |
| layout.json, validation.json | proyectos/<nombre>/generado/ | compilación |

## 7. Package del reporte

`rpt_<nombre>.sql` crea `RPT_<CÓDIGO>` con `AUTHID CURRENT_USER`. Su especificación expone una sola función:

```
FUNCTION build(
    p_<parámetro> IN <tipo>,          -- uno por cada entrada de parameters
    p_app_user    IN VARCHAR2 DEFAULT USER
) RETURN BLOB;                         -- el PDF
```

El cuerpo contiene las consultas, el layout y el código convertido de Oracle Reports, si lo hay. `apex_process.sql` llama a `BUILD` con los Page Items y entrega el BLOB según `disposition`.

## 8. Instalación

Los motores comunes se instalan una vez por esquema con `sql/modo_layout/install.sql`, que detiene la ejecución ante un error, consulta `USER_ERRORS` y comprueba que los objetos queden `VALID`. Cada reporte se instala ejecutando su `rpt_<nombre>.sql` en el mismo parsing schema, después de cada compilación. `tools/doc_sources/SQL_README.md` describe el detalle.

## 9. Seguridad

### 9.1 Confianza y autoría

- Solo Informática puede crear DOCX, manifiestos, packages y procesos de reporte.
- Los usuarios finales solo proporcionan valores mediante Page Items controlados.
- La herramienta local no requiere credenciales de Oracle ni conexión a la base de datos.
- El DOCX no llega al servidor.

### 9.2 SQL

- solo `SELECT`/`WITH`;
- binds obligatorios, nunca concatenación;
- parámetros declarados con tipo; nombres reservados de APEX rechazados;
- parsing schema con privilegio mínimo;
- vistas de negocio preferidas para ocultar tablas sensibles;
- sin límite de filas: se imprimen todas las filas de la consulta; el volumen se controla con filtros revisados por Informática;
- tiempo y costo de consultas controlados por políticas Oracle, no por el compilador;
- no se acepta SQL enviado por el navegador.

La validación textual no puede demostrar que una función invocada por un `SELECT` carezca de efectos laterales. La defensa real es restringir quién instala reportes, los privilegios del parsing schema y las funciones ejecutables.

### 9.3 Salida

- nombres de archivo saneados;
- título limitado en bytes UTF-8;
- todo `&` emitido como `chr(38)`;
- mensajes funcionales sin valores sensibles;
- no registrar SQL con valores ni contenido sensible en mensajes de usuario.

## 10. Errores y advertencias

Un **error** impide compilar o descargar. Ejemplos:

- estructura DOCX no admitida o marcador desconocido;
- consulta o columna que el Word usa y el proyecto no tiene;
- JSON inválido o clave desconocida;
- SQL que no comienza con `SELECT`/`WITH`;
- parámetro requerido vacío o con tipo inválido;
- sustitución `&ITEM.`, `INTO` o `FOR UPDATE` en el SQL;
- parámetro con nombre reservado de APEX;
- carpeta de salida que sobrescribiría un archivo fuente del proyecto.

Una **advertencia** permite continuar, pero queda en el diagnóstico. Ejemplos:

- fila interpretada como grupo o títulos sin marca explícita (`LAYOUT-INFER`);
- estilo de borde no admitido, dibujado continuo;
- consulta o constante todavía provisional.

Consulte el [catálogo de diagnósticos](DIAGNOSTICOS.md).

## 11. Criterios de aceptación

### 11.1 Compilador local

1. Validación sin errores de la demo `fixtures/academico/cuenta_academica`.
2. Compilación determinista: dos compilaciones producen archivos idénticos byte a byte.
3. Compilación transaccional: un error conserva intacta la última salida válida.
4. Los archivos generados se regeneran **automáticamente** al cambiar el Word.

### 11.2 Packages PL/SQL

1. `RPT_PDF`, `RPT_LAYOUT` y `RPT_<CÓDIGO>` compilan sin errores en el parsing schema.
2. Las pruebas `tests/*_oracle.py` pasan contra un esquema de pruebas, cuando hay conexión.

### 11.3 Prueba manual APEX a cargo del integrador

1. Publicar la demo en la página 71 (`README.md`).
2. Descargar el PDF y compararlo con `ejemplo_cuenta_academica.pdf` (si no está, guardarlo con ese nombre como referencia).
3. Probar cero filas, muchas filas, filtros vacíos y requeridos, y un usuario no autorizado.

## 12. Limitaciones conocidas

- La salida no es una reproducción pixel-perfect del DOCX.
- No hay gráficos, formas ni tablas anidadas o flotantes.
- No hay resolución genérica de LOV; la consulta debe devolver el display value.
- El compilador no verifica contra Oracle que la consulta compile; esa prueba se realiza al instalar el package.
- La salida es solo PDF.
- La seguridad de la consulta depende también del parsing schema, vistas, funciones ejecutables y gobierno de cambios.

Estas limitaciones son parte del contrato y no defectos de la versión 1.0.

## 13. Tablas laterales

RPT_LAYOUT admite grupos explícitos de dos o tres columnas de tablas de maquetación o de datos.

El grupo se abre con un párrafo `{{COLUMNS:80,80|6}}` (anchos y separación en milímetros), cada tabla se declara con `{{TABLE:A|1}}` (identificador y columna), y se cierra con `{{COLUMNS_END}}`. Cada tabla espera a la predecesora en su propia columna. `{{TABLE:C|2}}{{AFTER:A}}`, en un mismo párrafo, conserva C en la columna 2 y la inicia después de A y de su predecesora en la columna 2, el final más tardío. El espacio resultante se conserva. Después del cierre, el flujo normal espera a todas las tablas.

Los identificadores son únicos por grupo, de hasta 30 caracteres. AFTER solo referencia la última tabla ya declarada de una columna inmediatamente vecina del mismo grupo. Se rechazan referencias adelantadas, circulares o no vecinas; anchos o sangrías fuera de la columna; grupos sin cerrar; y tablas sin identificar. Cada tabla lateral tiene como máximo una consulta de detalle. Las directivas solo se admiten en párrafos propios del cuerpo. No se admite anidar grupos ni combinarlos con KEEP, REPORT_BOTTOM/bottom_anchor o cierres externos GROUP_BOTTOM. Las tablas anidadas y flotantes no sustituyen este contrato.

El JSON conserva los bloques G/D existentes y agrega `side` a cada tabla lateral: `id`, `lane`, `width`, `x`, `after` opcional y banderas `start`/`end` en las tablas que delimitan el grupo. Las coordenadas horizontales son relativas al margen izquierdo del grupo; la posición vertical se calcula con los finales efectivos de tabla, comparando página y altura. La paginación de una columna reutiliza las hojas ya creadas por otra, con las reglas existentes de encabezados, grupos y totales. Las plantillas sin `side` conservan su flujo anterior.

Requiere instalar los paquetes actualizados de `sql/modo_layout`; la entrega actual amplía también los bordes de RPT_PDF (sección 14). La validación usa LAYOUT-SIDE-001 y los errores defensivos del motor usan -20737. Las pruebas locales están en `tests/test_side_layout.py`; las pruebas de posiciones del PDF real en `tests/test_side_layout_oracle.py` requieren un esquema Oracle de pruebas configurado. El manual, sección 13.6, describe el uso y la instalación.

### Columnas nativas de Word como alternativa de autoría

El lector también admite secciones de dos o tres columnas de Word, con anchos iguales o distintos y separaciones por columna. Los saltos de columna explícitos, en párrafos propios fuera de tablas, determinan la pertenencia de cada tabla a una columna. TABLE continúa siendo obligatorio; dentro de esas secciones se admite `{{TABLE:A}}` o el formato con número, si coincide con los saltos. AFTER conserva sus reglas. El inicio y final de sección sustituyen COLUMNS/COLUMNS_END, que no se pueden mezclar con columnas nativas en un mismo grupo.

Se permiten varias secciones únicamente para esta disposición, con transiciones continuas, papel, orientación, márgenes y distancias constantes y encabezados/pies vinculados. Se rechazan los saltos de columna con texto, dentro de tablas o excesivos, los saltos de página dentro del grupo, la línea separadora y el orden de derecha a izquierda. No se infiere la columna del desbordamiento automático de Word. La normalización conserva los nodos originales para ubicar las revisiones de marcadores y produce el mismo JSON `side`, sin cambios adicionales en la API del motor PDF. LAYOUT-SIDE-002 informa los errores de configuración nativa. Véase el Manual de uso, sección 13.7.

## 14. Estilos de borde

Los bordes de tabla/celda admiten single y thick con el grosor declarado, dotted, dashed, dashSmallGap, dotDash, dotDotDash, double y triple. Nil y none eliminan el lado. Se conservan los bordes externos, internos y del estilo base de tabla, con precedencia del borde directo de celda. El grosor del JSON está en puntos, no en milímetros; para double/triple incluye trazos y espacios. Los patrones escalan con ese grosor.

El par histórico `[grosor_pt,color_RGB_hex]` conserva el borde continuo; los estilos adicionales usan `[grosor_pt,color_RGB_hex,estilo]`. RPT_LAYOUT transmite el estilo al parámetro opcional p_style de RPT_PDF.LINE, que restaura el estado gráfico tras cada trazo. No se añaden formas ni bordes de página/párrafo o diagonales. Los estilos no admitidos pasan a continuo con LAYOUT-BORDER-001; un color inválido pasa a negro con LAYOUT-BORDER-002.

La vista previa aproxima patrones compuestos. Actualice `rpt_pdf.pks`, `rpt_pdf.pkb` y `rpt_layout.pkb`, en ese orden. Las pruebas están en `tests/test_border_styles.py` y `tests/test_border_styles_oracle.py`; estas últimas requieren Oracle. El Manual, sección 13.8, detalla el uso y la instalación.
