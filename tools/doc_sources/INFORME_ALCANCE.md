# Informe de alcance y limitaciones

## Compilador local Word → reportes Oracle APEX 24.2

**Versión evaluada:** 1.0  
**Decisión técnica:** Word como editor local del diseño; un motor PDF en PL/SQL (RPT_PDF/RPT_LAYOUT) dentro de la base  
**Dependencias nuevas en el servidor:** ninguna fuera de la base de datos

## 1. Resumen ejecutivo

El proyecto proporciona una alternativa interna para generar reportes corporativos sin adquirir licencias de AOP o BI Publisher y sin instalar Microsoft Word, LibreOffice, Python ni Docker en la VM de APEX/ORDS.

Microsoft Word se usa únicamente para dibujar la plantilla. Un compilador local inspecciona el DOCX, valida su seguridad y traduce los elementos compatibles a un layout declarativo. En producción, el package del reporte (`RPT_<CÓDIGO>`) ejecuta las consultas SQL revisadas y el motor común `RPT_LAYOUT` dibuja el PDF con `RPT_PDF`.

La solución no convierte Word a PDF: interpreta un subconjunto amplio pero cerrado del Word (tablas, grupos, totales, columnas laterales, imágenes, bordes) y lo reproduce con el motor propio. Esta frontera reduce dependencias, superficie de ataque y mantenimiento, a cambio de no reproducir documentos Word arbitrarios.

## 2. Objetivos alcanzados

- Autoría visual en Word para personal de Informática.
- Un compilador local con CLI e interfaz gráfica, abrible con un acceso directo portable, que indica tras compilar qué instalar, dónde pegar el proceso y qué Page Items crear, y que genera un proyecto inicial desde el DOCX.
- Consultas SQL de solo lectura con parámetros tipados enlazados a Page Items.
- Varias consultas por reporte, enlazadas por sus columnas, con grupos, totales y saltos de página.
- PDF generado en la base de datos, como descarga o en una pestaña del navegador.
- Resolución explícita de display values de LOV mediante SQL.
- Generación automática del proyecto inicial (`.report.json` y `q_*.sql`) desde los marcadores del DOCX, y de los artefactos en cada compilación.
- Validación defensiva de DOCX, SQL, configuración y consistencia de columnas.
- Generación determinista y transaccional de artefactos.

## 3. Arquitectura final

### 3.1 Diseño local

Informática administra por reporte la plantilla DOCX, las consultas SQL y el archivo `.report.json`. El compilador produce:

| Artefacto | Propósito |
|---|---|
| layout.json | Definición canónica del layout, consultas y parámetros |
| validation.json | Errores, advertencias y trazabilidad de validación |
| rpt_<código>.sql | Package del reporte: consultas y layout compilados |
| apex_process.sql | Bloque mínimo que llama al package del reporte |

El DOCX nunca se interpreta en APEX. El compilador no ejecuta las consultas y no necesita conectarse a Oracle.

```flujo
# Figura 1. Arquitectura: fase local (equipo de Informática) y fase de ejecución (APEX)
Equipo local | Plantilla Word (.docx) | única fuente del diseño
Equipo local | Proyecto .report.json y consultas q_*.sql | creados automáticamente desde el DOCX; editables a mano
Equipo local | Compilador | valida y genera automáticamente layout.json, validation.json, rpt_<código>.sql y apex_process.sql
Repositorio | Versionado de fuentes y artefactos | el DOCX no sale del repositorio
Base de datos | RPT_PDF y RPT_LAYOUT | instalados una vez por esquema
Base de datos | RPT_<CÓDIGO> | uno por reporte, se reinstala al recompilar
APEX | Proceso de descarga | contiene apex_process.sql
```

La automatización cubre todo lo que se deduce de la plantilla: al cambiar el Word basta recompilar para que el layout, el package y el proceso de APEX se regeneren. El manifiesto y las consultas pueden editarse directamente en cualquier momento; el manifiesto solo necesita cambios cuando la plantilla incorpora información que no está en el documento, como un parámetro nuevo.

### 3.2 Ejecución en APEX

1. La página somete los filtros autorizados al estado de sesión.
2. El proceso invoca `RPT_<CÓDIGO>.BUILD` con los Page Items declarados.
3. El package abre las consultas con esos valores como binds.
4. `RPT_LAYOUT` recorre el layout, calcula grupos, totales y saltos, y dibuja cada hoja con `RPT_PDF`.
5. El proceso entrega el PDF como descarga, en línea o, con `"disposition": "viewer"`, en una pestaña servida por `RPT_VISOR`.

El papel, los márgenes y la orientación salen del Word.

## 4. Alcance funcional

### 4.1 Incluido

- Una o varias consultas `SELECT` o `WITH ... SELECT` por reporte.
- Textos, tablas estáticas y tablas de datos, con celdas combinadas.
- Grupos con cabecera y pie, totales `SUM`, `AVG` y `COUNT`, y saltos de página.
- Columnas laterales (COLUMNS/TABLE/AFTER) o columnas nativas de Word.
- Encabezado y pie de página de Word, con `{{PAGE}}` y `{{PAGES}}`.
- Imágenes JPEG tomadas de Static Application Files.
- Fuentes equivalentes a Helvetica, Times y Courier; tamaños, negrita, colores, fondos, alineación y bordes con estilo.
- Parámetros `VARCHAR2`, `NUMBER` y `DATE` desde Page Items globales o de página.
- Modo estricto y modo compatible del compilador.

### 4.2 Excluido

- Conversión fiel de DOCX a PDF.
- Word o LibreOffice automatizado en servidor.
- Gráficos, formas, WordArt y cuadros de texto.
- Tablas anidadas y tablas flotantes.
- Macros, VBA, campos ejecutables y expresiones dentro de Word.
- PL/SQL arbitrario como fuente de datos.
- DML, DDL o SQL construido desde texto aportado por usuarios.
- Compatibilidad completa con Oracle Reports, BI Publisher o AOP.
- Deducción automática del display value de LOV desde metadatos de la página APEX.
- Edición de plantillas por usuarios finales.
- Salida XLSX.

## 5. Contrato de autoría Word

La plantilla usa marcadores `{{...}}` en textos y celdas. No existe lenguaje de programación en el DOCX. La plantilla de referencia `templates/cuenta_academica_layout.docx` muestra los más usados:

```
{{REPORT_TITLE}}                                       <- título del reporte
Alumno: {{FIELD:ALUMNO.NOMBRE}}                        <- un valor de una consulta de una fila
{{COLUMN:CUOTAS.NRO_CUOTA}} | {{COLUMN:CUOTAS.TOTAL}}  <- fila de detalle de una tabla
Total: {{SUM:CUOTAS.TOTAL|FM999G999G990D00}}           <- total de la columna
Usuario: {{APP_USER}} | Página {{PAGE}} de {{PAGES}}   <- pie de página
```

El catálogo completo está en el Manual de uso. El compilador rechaza contenido OOXML peligroso o ambiguo, incluidos macros, relaciones externas, `customXml`, objetos incrustados, campos Word y traversal de rutas dentro del ZIP.

## 6. Contrato de datos

El SQL es código administrado por Informática y queda compilado dentro del package del reporte. Los valores variables no alteran el texto SQL: llegan como binds desde los Page Items declarados en `parameters` del `.report.json`.

```
"parameters": [
  {"name": "P_COD_ALUMNO", "item": "P71_COD_ALUMNO", "type": "VARCHAR2", "required": true}
]
```

El usuario se obtiene del contexto de APEX. El título admite hasta 255 bytes UTF-8.

## 7. LOV y valores mostrados

Una consulta SQL independiente no conoce cómo la página muestra un LOV. El proyecto evita depender de metadatos internos de APEX: el SQL debe hacer el `JOIN` o consultar una vista de dominio y devolver el texto que se desea imprimir.

```
select a.cod_alumno,
       s.descripcion as sede
  from alumno a
  join sede s on s.id = a.sede_id
```

Este enfoque es explícito, comprobable en SQL Workshop y estable ante cambios de la interfaz. La plantilla referencia `SEDE`, no el ID.

## 8. Medidas y anchos

Los anchos de las columnas, la altura de las filas, los márgenes y el papel se toman del Word. Las columnas laterales pueden definirse con `{{COLUMNS:…}}` o con columnas nativas de Word. El motor pagina con los datos reales: una tabla de datos crece hacia abajo y continúa en la hoja siguiente, repitiendo sus filas de cabecera.

## 9. Modelo de seguridad

### 9.1 Fronteras de confianza

- DOCX, SQL y JSON son artefactos administrados por Informática.
- El usuario final solo aporta valores mediante Page Items autorizados.
- Ningún usuario final puede suministrar el texto SQL, el layout ni la plantilla.

### 9.2 Controles incorporados

- Inspección defensiva del contenedor ZIP/OOXML antes de analizar Word.
- Rechazo de macros, contenido externo y estructuras no admitidas.
- SQL limitado a consultas de lectura.
- Valores enlazados, nunca concatenados.
- Validación de nombres de parámetros, items, columnas, tipos y formatos.
- Rechazo de la sustitución `&ITEM.` en el SQL y emisión de `&` como `chr(38)`, para que APEX no incruste valores de sesión en el código del proceso.
- Rechazo de nombres reservados de APEX como parámetros.
- Límites de longitud medidos en bytes UTF-8.
- Saneamiento del nombre de archivo.
- `AUTHID CURRENT_USER` en RPT_PDF, RPT_LAYOUT y cada package de reporte.
- Errores funcionales que evitan revelar valores sensibles.

### 9.3 Riesgo residual

Una consulta `SELECT` puede ser costosa o acceder a datos que el esquema puede leer. La validación sintáctica no sustituye privilegios mínimos, vistas seguras, revisión por pares, autorización APEX, índices y pruebas de rendimiento. Los packages no deben exponerse a `PUBLIC`.

## 10. Limitaciones técnicas

### 10.1 Fidelidad visual

RPT_PDF no es Word. La herramienta traduce un conjunto limitado de propiedades y puede aproximar medidas, por ejemplo el ajuste de línea de un texto largo. La vista previa local ayuda, pero el resultado debe validarse en APEX con datos reales.

### 10.2 Estado de sesión

Un valor visible en el navegador que no se haya enviado al servidor no está disponible para un bind. La página debe someter los items antes de iniciar la descarga.

### 10.3 Validación de base de datos

La compilación local valida contrato y coherencia, pero no comprueba objetos, sinónimos ni permisos. Esa verificación requiere instalar el package en el ambiente APEX 24.2.

### 10.4 Volumen

Los límites reales dependen de Oracle, ORDS, memoria, complejidad SQL y configuración de la aplicación. Cada reporte debe tener filtros adecuados, consultas indexables y pruebas con volumen representativo. No existe límite de filas: el reporte imprime todas las filas que devuelve la consulta. El documento `RENDIMIENTO` describe cómo medir y acelerar un reporte.

## 11. Operación y mantenimiento

- Instalar RPT_PDF y RPT_LAYOUT una vez por esquema.
- Versionar plantilla, SQL, configuración y resultados compilados.
- Revisar cada cambio de SQL y manifest como código.
- Recompilar después de cualquier cambio de diseño y reinstalar el `rpt_<código>.sql`; los artefactos se regeneran automáticamente.
- Conservar el último resultado válido; la compilación fallida no lo sustituye.
- Distribuir juntos el compilador y los motores de una misma entrega.

Cada reporte tiene su package `RPT_<CÓDIGO>`, que usa los motores comunes `RPT_PDF` y `RPT_LAYOUT`: la lógica de dibujo y seguridad vive una sola vez en los motores.

## 12. Verificación realizada y pendiente

La verificación local incluye pruebas unitarias e integrales del compilador, casos de seguridad OOXML, parsing SQL, determinismo, preservación de la última salida válida y la vista previa. La plantilla de ejemplo se genera de forma reproducible y se revisa visualmente. Las pruebas `*_oracle.py` verifican el PDF real cuando hay una conexión Oracle de pruebas.

Quedan necesariamente a cargo del ambiente APEX:

- compilar los packages contra la base real;
- generar PDF reales;
- validar cero filas, volúmenes grandes y conversiones erróneas;
- confirmar saltos de página y totales con datos representativos;
- confirmar session state y autorizaciones.

## 13. Criterios de aceptación en APEX

| Área | Criterio |
|---|---|
| Instalación | RPT_PDF, RPT_LAYOUT y el package del reporte VALID, sin filas en USER_ERRORS |
| Seguridad | Usuario no autorizado no puede ejecutar la descarga |
| Datos | Filtros tipados funcionan sin concatenación |
| LOV | PDF muestra display value, no return value |
| Diseño | El PDF coincide con el Word: textos, tablas, grupos, totales, encabezado y pie |
| Volumen | Se imprimen todas las filas de la consulta; la entrada inválida produce error controlado |

## 14. Conclusión

La arquitectura satisface el objetivo de reportes corporativos con una experiencia de autoría accesible para Informática, sin incorporar un motor de documentos externo al servidor ni pagar una licencia de impresión. Su sostenibilidad depende de respetar la frontera: Word define la plantilla, SQL define los datos, el compilador traduce y los motores comunes controlan la ejecución y el dibujo.

Para documentos con gráficos, formas o fidelidad exacta a Word, será necesario evaluar un motor de documentos especializado.

## 15. Tablas laterales

El reporte admite varias tablas en dos o tres columnas. El Manual, secciones 13.6 y 13.7, detalla el uso y las pruebas; la aceptación del PDF real requiere Oracle.

La etiqueta TABLE identifica cada tabla y su columna. AFTER permite que una tabla espere a la última tabla declarada de una columna inmediatamente vecina, además de esperar siempre a su predecesora de la propia columna. Por ejemplo, C puede permanecer debajo de B y esperar al final de A; si B termina antes que A, se deja el espacio correspondiente. El flujo normal continúa cuando termina todo el grupo. Cada columna puede extenderse sobre varias páginas, compartiendo las hojas del PDF.

Puede definir anchos con COLUMNS/COLUMNS_END o con columnas nativas de Word y saltos de columna explícitos, manteniendo TABLE/AFTER. La alternativa visual admite secciones continuas con papel, márgenes y encabezados/pies constantes; TABLE puede omitir el número de columna si se deduce de los saltos. Se normaliza al mismo JSON lateral y usa el mismo motor PDF. La vista previa HTML representa la distribución con datos ficticios.

La disposición es restringida: sin tablas flotantes, posiciones libres, grupos laterales anidados, referencias futuras, tablas más anchas que su columna, varias consultas de detalle por tabla, KEEP alrededor, REPORT_BOTTOM ni cierres externos GROUP_BOTTOM. No se deduce la columna del desbordamiento automático de Word ni se permiten cambios de página o encabezado entre secciones.

## 16. Estilos de borde

El reporte admite bordes punteados, guiones, guiones de separación corta, punto-raya, dos puntos y raya, dobles y triples, además de continuos con su grosor y color. Se aplican por lado de celda a tablas estáticas, de datos y de encabezado/pie. Los patrones escalan con el grosor en puntos; en líneas múltiples el grosor incluye trazos y espacios. No se añaden formas, bordes de página/párrafo ni diagonales. Los estilos decorativos no admitidos avisan y se aproximan a continuo; la vista previa aproxima los patrones compuestos.

Se conservan los bordes JSON anteriores y las llamadas a RPT_PDF.LINE, cuyo nuevo parámetro p_style es opcional. La actualización requiere la especificación y body de RPT_PDF y el body de RPT_LAYOUT, en ese orden. Las pruebas locales verifican lectura, herencia, compilación y vista previa; las pruebas de patrones y geometría del PDF real requieren Oracle. Consulte el Manual, sección 13.8.
