# Objetos de base de datos

## Qué hay en esta carpeta

La carpeta `sql` contiene solo los **motores comunes**: se instalan **una vez por parsing schema** y los usan **todos** los reportes de su modo. Nada de lo que hay aquí pertenece a una página concreta.

```
sql\
  modo_simple\                 motor del modo simple (APEX_DATA_EXPORT)
    install.sql                instalador para SQLcl o SQL*Plus
    pkg_corporate_reports.sql  PKG_CORPORATE_REPORTS
  modo_layout\                 motor del modo layout (PDF en PL/SQL)
    install.sql                instalador para SQLcl o SQL*Plus
    rpt_zlib.sql                       RptZlib (Java): comprime las hojas del PDF
    rpt_visor.sql                      RPT_VISOR: ver el PDF en una pestaña (disposition viewer)
    rpt_pdf.pks / rpt_pdf.pkb          RPT_PDF: dibuja el PDF
    rpt_layout.pks / rpt_layout.pkb    RPT_LAYOUT: interpreta el layout del Word
```

Lo que pertenece a **un solo reporte** vive en su carpeta `proyectos\<nombre>\`:

| Archivo | Qué es | Cuándo se instala |
|---|---|---|
| apex_process.sql | Código del proceso de descarga de la página | Se pega en APEX al publicar o recompilar el reporte |
| rpt_<nombre>.sql | Package del reporte (solo modo layout) | En SQL Workshop cada vez que se recompila |
| datos_prueba.sql | Tablas PRUEBAP_ de los ejemplos (solo entidades y estado_cuenta) | Una vez, solo en el ambiente de pruebas |

Los archivos `.pks` y `.pkb` son las dos mitades de un package de Oracle: la especificación (lo que ofrece) y el cuerpo (el código). Se instala primero el `.pks` y después su `.pkb`.

```flujo
# Figura 1. Qué se instala una vez y qué por reporte
Una vez por esquema | sql\modo_simple\ | PKG_CORPORATE_REPORTS: lo usan todos los reportes del modo simple
Una vez por esquema | sql\modo_layout\ | RPT_PDF y RPT_LAYOUT: los usan todos los reportes del modo layout
Por reporte (layout) | proyectos\<nombre>\rpt_<nombre>.sql | package con las consultas y el layout de ese reporte
Por reporte | proyectos\<nombre>\apex_process.sql | se pega en el proceso de descarga de su página
```

## Modo simple: PKG_CORPORATE_REPORTS

### Requisitos

- Oracle APEX 24.2.
- Una aplicación con impresión nativa disponible mediante `APEX_DATA_EXPORT`.
- Acceso al *parsing schema* de la aplicación para crear un package.
- Privilegios directos de lectura sobre los objetos consultados. No dependa de privilegios recibidos mediante roles para el código almacenado.

No se necesita Word, Python, LibreOffice ni un contenedor en el servidor. Esas herramientas solo intervienen localmente al compilar una plantilla.

### Instalación con SQLcl o SQL*Plus

Conéctese como el *parsing schema*, cambie a esta carpeta y ejecute:

```
-- Ejemplo con SQLcl, conectado como el parsing schema de la aplicación
sql APP_SCHEMA@//servidor:1521/servicio
cd sql/modo_simple           -- carpeta del motor del modo simple
@install.sql                 -- crea package y body, verifica USER_ERRORS y VALID
```

El instalador detiene la ejecución ante un error, consulta `USER_ERRORS` y exige que el package y su body figuren como `VALID` en `USER_OBJECTS`, para evitar aceptar silenciosamente un package inválido. Al iniciar muestra la versión del compilador con la que se distribuye (1.0.0); el package no expone su versión en ejecución, así que reinstálelo cuando cambie este archivo.

```flujo
# Figura 2. Instalación y verificación de PKG_CORPORATE_REPORTS
DBA / Informática | Conectarse como el parsing schema | nunca como SYS ni con un usuario distinto del de la aplicación
? Instalación | ¿Se dispone de SQLcl o SQL*Plus? | No: SQL Workshop > SQL Scripts y ejecutar pkg_corporate_reports.sql
Instalación | Ejecutar @install.sql | CREATE OR REPLACE PACKAGE y PACKAGE BODY
? Verificación | ¿Package y body VALID, sin filas en USER_ERRORS? | No: revisar privilegios directos y la versión de APEX; reinstalar
Seguridad | Mantener AUTHID CURRENT_USER y no conceder EXECUTE a PUBLIC | una sola instalación sirve a todos los reportes
APEX | Pegar en cada página el apex_process.sql generado | se genera automáticamente al compilar cada reporte
```

### Instalación desde SQL Workshop

`install.sql` usa la directiva `@@`, propia de SQLcl/SQL*Plus. En SQL Workshop:

1. abra **SQL Workshop > SQL Scripts**;
2. cargue `pkg_corporate_reports.sql`;
3. ejecute el script completo;
4. confirme que tanto el package como su body figuren como `VALID`;
5. revise los errores con:

```
-- Errores de compilación: no debe devolver filas
select type, line, position, text
from user_errors
where name = 'PKG_CORPORATE_REPORTS'
order by sequence;

-- Estado: deben aparecer PACKAGE y PACKAGE BODY con status VALID
select object_type, status
from user_objects
where object_name = 'PKG_CORPORATE_REPORTS';
```

### Controles de seguridad obligatorios

- El package usa `AUTHID CURRENT_USER`; no lo cambie a derechos del definidor.
- No conceda `EXECUTE` sobre el package a `PUBLIC`.
- `p_sql_query`, los JSON de columnas/estilos y los mapeos son configuración de Informática. Nunca los reciba desde un Page Item, URL, JavaScript o archivo aportado por un usuario final.
- Los valores variables deben llegar mediante `p_bindings_json`; el package los añade con `APEX_EXEC.ADD_PARAMETER`. No concatene valores de sesión en el SQL ni use la sustitución `&ITEM.`: el compilador la rechaza y emite cada `&` como `chr(38)`.
- Los nombres reservados de APEX (`APP_USER`, `APP_ID`, `REQUEST`…) no pueden usarse como binds lógicos; el package los rechaza con -20173. Para filtrar por el usuario autenticado use `SYS_CONTEXT('APEX$SESSION', 'APP_USER')`.
- La validación `SELECT/WITH` reduce errores, pero no convierte SQL arbitrario en una barrera de autorización. Una consulta `SELECT` puede invocar funciones de base de datos. Revise el SQL generado antes de instalarlo.
- Otorgue al *parsing schema* solo los privilegios de lectura indispensables y use vistas controladas cuando el reporte abarque datos sensibles.
- El paquete no limita la cantidad de filas: exporta todo lo que devuelve la consulta. Revise los filtros de cada reporte antes de publicarlo.
- Mantenga el proceso de descarga protegido por la autorización de página o componente correspondiente.

### API pública

`DOWNLOAD_QUERY` ejecuta una única consulta declarativa con parámetros, columnas y estilos compilados desde Word. Es la operación que invoca el `apex_process.sql` que el compilador genera automáticamente para cada reporte; no hace falta escribir la llamada a mano. Extracto comentado de un proceso generado:

```
declare
    l_sql clob := to_clob(q'~select ... where (:DNI is null or e.vdni = :DNI)~');
    -- l_bindings_json, l_fields_json, l_columns_json, l_style_json, ...
    -- se generan desde el .report.json y la plantilla Word
begin
    pkg_corporate_reports.download_query(
        p_sql_query       => l_sql,
        p_bindings_json   => l_bindings_json,   -- :DNI <- P42_DNI (VARCHAR2)
        p_header_template => q'~{{REPORT_TITLE}}
Unidad: {{FIELD:UNIDAD}}~',                     -- párrafo de título del Word
        p_footer_template => q'~Usuario: {{APP_USER}} | Fecha: {{GENERATED_AT}}~',
        p_format          => coalesce(:P0_REPORT_FORMAT, 'PDF'),
        ...
    );
end;
```

`DOWNLOAD_QUERY` usa siempre papel `A4` y admite orientación `AUTO`, `PORTRAIT` o `LANDSCAPE`. Si existe una única columna `AUTO`, el package aplica internamente una reserva heurística fija de 20 % al distribuir el ancho restante. El tamaño de papel y esa reserva no forman parte de la API pública.

### Comprobaciones que requieren APEX

La revisión local no puede compilar contra las especificaciones instaladas de APEX ni generar un PDF real. Antes de promover a producción, pruebe en APEX 24.2:

1. compilación del package y body sin filas en `USER_ERRORS`;
2. descarga PDF y XLSX desde el proceso descrito en el Manual de uso, sección 9 (botón *Submit Page*, *Reload on Submit: Always* y proceso en *Processing*), y desde un proceso **Before Header** si la aplicación usa ese patrón;
3. Page Items `VARCHAR2`, `NUMBER`, `DATE` y `TIMESTAMP`;
4. consulta sin filas, con el máximo permitido y con conversión inválida;
5. papel A4 en orientación `AUTO`, `PORTRAIT` y `LANDSCAPE`;
6. una columna `AUTO`, columnas fijas y ponderadas, y columnas excluidas;
7. cierre correcto de la petición después de `APEX_DATA_EXPORT.DOWNLOAD`.

## Modo layout: RPT_PDF y RPT_LAYOUT

Requisitos: Oracle Database 18c o superior (usa `JSON_OBJECT_T`) y el mismo parsing schema que los reportes. No necesita Java, servidores de impresión ni licencias.

Con SQLcl o SQL*Plus:

```
cd sql/modo_layout
@install.sql                 -- RPT_PDF y RPT_LAYOUT, y muestra su estado
```

Desde SQL Workshop > SQL Scripts, suba y ejecute en este orden: `rpt_zlib.sql`, `rpt_pdf.pks`, `rpt_pdf.pkb`, `rpt_layout.pks` y `rpt_layout.pkb`. Compruebe en Object Browser que los dos packages están VALID y que la clase Java `RptZlib` también lo está.

`rpt_zlib.sql` crea la clase Java que comprime cada hoja del PDF (`/FlateDecode`): un reporte grande pesa una décima parte o menos. Requiere Java en la base (Oracle JVM). Sin ella, omita ese archivo: RPT_PDF compila igual y entrega los PDF sin comprimir; `rpt_pdf.compression_error` indica el motivo.

`rpt_visor.sql` solo hace falta si algún reporte usa `"disposition": "viewer"`. Crea la tabla `RPT_VISOR_PDF`, el paquete `RPT_VISOR`, el módulo ORDS `rpt_visor` y el job `RPT_VISOR_PURGA`, que corre cada 10 minutos. Requiere ORDS habilitado en el esquema y se ejecuta una sola vez, después de los paquetes. Los PDF se ven durante 10 minutos como máximo y se borran al cerrar su pestaña.

Después, por cada reporte del modo layout, ejecute su `proyectos\<nombre>\rpt_<nombre>.sql` y pegue su `apex_process.sql` en la página (Manual de uso, sección 13.3).

### Actualización para columnas laterales

Las etiquetas COLUMNS, TABLE, AFTER y COLUMNS_END requieren RPT_LAYOUT actualizado. La entrega actual amplía también RPT_PDF para estilos de borde: ejecute el instalador del modo layout o actualice `rpt_pdf.pks`, `rpt_pdf.pkb` y `rpt_layout.pkb`, en ese orden. Compruebe que los paquetes estén VALID y sin entradas en USER_ERRORS. Después recompile e instale cada reporte cuyo Word use esas etiquetas. Un body antiguo apilaría las tablas e ignoraría la disposición lateral.

El motor calcula cada final como página y altura, conserva las posiciones horizontales y reutiliza las páginas ya creadas al continuar otra columna. C con AFTER:A espera tanto a A como a su predecesora en su propia columna; el contenido posterior al grupo espera a todas las tablas. Las plantillas sin etiquetas laterales conservan su flujo. Consulte el Manual de uso, sección 13.6, para sintaxis y restricciones.

El lector también puede tomar anchos y separaciones de las columnas nativas de Word, con saltos de columna explícitos, secciones continuas y TABLE/AFTER. Se traducen al mismo JSON lateral, sin otra modificación de RPT_PDF ni de RPT_LAYOUT. El número de columna de TABLE puede omitirse en esas secciones; si se indica, debe coincidir con los saltos. La sección 13.7 del Manual describe los pasos y las validaciones. El PDF se pagina con los datos reales, independientemente del desbordamiento automático de Word.

Los párrafos vacíos conservan altura de línea y espaciado en su columna, incluidos los espacios al final de ella. En columnas nativas se usa la columna de Word; con COLUMNS se usa la última columna indicada por TABLE, o la primera al inicio. Para separar una tabla de otra columna, coloque el párrafo vacío después de su etiqueta TABLE. TABLE, AFTER y los saltos estructurales de columna/sección no ocupan altura. El espacio anterior se aplica después de esperar las dependencias AFTER. Esta corrección requiere recompilar e instalar el reporte para incluir los valores `side.before` y `side.tail`, además de actualizar `rpt_layout.pkb`; el proceso APEX conserva su firma.

Para la aceptación del PDF real, instale los paquetes en un esquema de pruebas y ejecute `python -m pytest tests/test_side_layout_oracle.py -q` con oracledb y las variables de entorno PRINT_ORACLE_DSN, PRINT_ORACLE_USER y PRINT_ORACLE_PASSWORD. Las pruebas solo ejecutan consultas a DUAL y llaman a RPT_LAYOUT; no instalan objetos. Sin conexión configurada se omiten. Verifique también la distribución y los saltos con datos representativos desde APEX.

### Imágenes de Static Application Files

RPT_PDF dibuja imágenes JPEG. RPT_LAYOUT las tomará de Static Application Files de la aplicación de la sesión APEX (Manual de uso, sección 13.9):

| Llamada | Qué hace |
|---|---|
| `rpt_pdf.add_image(p_data)` | Registra un JPEG después de `new_document` y devuelve su número (1, 2...). Lee del archivo el tamaño en píxeles y el espacio de color, sin decodificarlo |
| `rpt_pdf.image_width_px(n)`, `rpt_pdf.image_height_px(n)` | Tamaño en píxeles, para respetar las proporciones |
| `rpt_pdf.image(n, x, y, ancho, alto, modo)` | Dibuja la imagen en el rectángulo (mm, esquina superior izquierda) |

Modos de `image`:

- `N`: normal, en el orden de dibujo.
- `M`: modo Multiplicar (`/BM /Multiply`, PDF 1.4). El blanco del archivo no tapa lo de abajo; es el modo de las imágenes «Delante del texto».
- `B`: capa de fondo de la hoja. Se escribe antes que el resto del contenido, así queda debajo aunque se dibuje al final, como el encabezado de Word; es el modo de las imágenes «Detrás del texto».

Cada archivo es un objeto `/XObject /Image /DCTDecode` que se escribe una vez en el PDF y que todas las hojas reutilizan. Los objetos de imagen van después de las hojas, y los recursos `/XObject` y `/ExtGState` solo se agregan si el documento tiene imágenes. Un PDF sin imágenes sale idéntico byte a byte al de la versión anterior.

Se admiten JPEG de base, extendidos y progresivos, de 8 bits, en grises, RGB o CMYK; el CMYK de Adobe se invierte con `/Decode`. Errores:

- `-20710`: el archivo no es un JPEG admitido (PNG u otro formato, compresión sin pérdida o aritmética, otra profundidad de color, archivo dañado, o rotación EXIF, que el PDF no aplica).
- `-20711`: número de imagen o modo inexistente.
- `-20712`: más de 500 archivos distintos en un documento.

Para actualizar, ejecute `rpt_pdf.pks` y `rpt_pdf.pkb`, y después `ALTER PACKAGE rpt_layout COMPILE;`. Compruebe que no queden objetos inválidos. No hace falta recompilar ni reinstalar los reportes. La verificación está en `verificacion/probar_imagenes.sql`:

1. Los mismos 7 reportes antes y después de instalar deben salir idénticos.
2. Lectura de JPEG de prueba incluidos en el script.
3. Lectura de los JPEG reales de la aplicación.
4. Un PDF de prueba con logo, sellos (modos `M` y `N`) y fondo (modo `B`), que se abre en el navegador con RPT_VISOR.

### Estilos de borde del modo layout

RPT_PDF.LINE recibe p_style opcional, con valor predeterminado single. Admite dotted, dashed, dashSmallGap, dotDash, dotDotDash, double y triple; thick utiliza el grosor indicado. Cada trazo conserva y restaura el estado gráfico PDF para no trasladar los puntos o guiones a las líneas posteriores. Double y triple dibujan trazos paralelos horizontales o verticales dentro del grosor total solicitado.

RPT_LAYOUT admite bordes JSON de dos elementos, `[grosor_pt,color_RGB]`, y de tres, `[grosor_pt,color_RGB,estilo]`. Las llamadas antiguas a LINE y los bordes continuos de proyectos anteriores siguen siendo válidos. Para activar la ampliación se debe instalar también la nueva especificación de RPT_PDF; no basta con cambiar solo el body de RPT_LAYOUT. El Manual, sección 13.8, describe los estilos, las aproximaciones de la vista previa y los límites frente al modo simple.

Con la misma conexión Oracle de pruebas ejecute `python -m pytest tests/test_border_styles_oracle.py -q`. Estas pruebas verifican patrones PDF, puntos redondos, líneas dobles/triples en ambas orientaciones y que un patrón no contamine una línea continua posterior. No instalan objetos. Sin conexión se omiten.

### Fórmulas de fila en FIELD y LABEL

RPT_LAYOUT carga primero la consulta de una fórmula de fila usada con FIELD o LABEL y la calcula con sus columnas; después restaura el contexto anterior. Así evita descripciones vacías entre la medición y el dibujo o valores tomados de otro detalle. Actualice `rpt_layout.pkb`; no requiere modificar el proceso APEX. La regresión `tests/test_scalar_formulas_oracle.py` usa datos ficticios y crea/elimina un paquete temporal en el esquema de pruebas (requiere CREATE PROCEDURE).

Las fórmulas de detalle que utilizan resúmenes acumulativos leen el acumulado hasta su fila, antes de medir o dibujar esa fila. El motor prepara el contexto, actualiza los acumulados y después calcula las fórmulas, conservando los resultados para evitar evaluaciones duplicadas. Si el filtro del grupo rechaza la fila, restaura los acumulados anteriores. La corrección es general, requiere actualizar solo `rpt_layout.pkb` y conserva los reinicios por grupo y por fila. La regresión Oracle del mismo archivo cubre datos ficticios con importes calculados por fórmula, reinicios de grupo, filas rechazadas y procesamiento directo o con filas almacenadas antes del dibujo.

### Fórmulas de grupos y seguimiento de ejecución

El compilador conserva las claves de los grupos anteriores al detalle en `formulas.<nombre>.g`, incluidas las de sus grupos padre. RPT_LAYOUT reutiliza el valor de cada fórmula y los marcadores que asignó mientras esas claves no cambien; las fórmulas de detalle siguen calculándose por fila. La caché se reinicia en cada generación y su contexto se restaura al terminar los recorridos auxiliares de totales. Esto evita repetir consultas de saldos y firmas mensuales por cada movimiento. Para activarlo, actualice `rpt_layout.pkb`, recompile el reporte con el compilador actual e instale su `rpt_*.sql`; no cambia la especificación `.pks` ni la firma del proceso APEX.

Durante la generación, CLIENT_INFO de V$SESSION muestra `RPT_LAYOUT`, la fase y, al ejecutar fórmulas, su nombre y un contador de evaluaciones. Consulte desde otra sesión (requiere acceso a V$SESSION): `select sid, client_info, event, state, sql_id from v$session where client_info like 'RPT_LAYOUT %' and status='ACTIVE'`. Compare los tiempos con los mismos filtros y verifique el PDF; reducir consultas repetidas no elimina el coste de las fórmulas de detalle ni de la consulta principal. Las pruebas Oracle con datos ficticios comprueban el número de evaluaciones, claves nulas, cambios de grupo padre y marcadores de posición; requieren la conexión de pruebas documentada arriba.
