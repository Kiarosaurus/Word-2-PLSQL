# Compilador local Word → reportes Oracle APEX

Este proyecto permite que Informática diseñe un reporte en Microsoft Word, lo valide localmente y genere lo que Oracle APEX 24.2 necesita para descargar el PDF: un package PL/SQL por reporte y el bloque del proceso de descarga.

Word y Python se usan solamente en la computadora del desarrollador. En el servidor no se requieren Word, LibreOffice, Python, Docker ni un motor de impresión adicional. En Oracle se instalan una sola vez los motores comunes `RPT_PDF` y `RPT_LAYOUT` (`sql/modo_layout/`).

## Alcance de la versión 1.0

- una o varias consultas SQL `SELECT` o `WITH` por reporte, enlazadas por sus columnas;
- una plantilla DOCX con el tamaño de página, márgenes, fuentes, bordes e imágenes del Word;
- varias tablas, celdas combinadas, grupos con cabecera y pie, totales y saltos de página;
- marcadores `{{COLUMN:CONSULTA.COLUMNA}}`, `{{FIELD:CONSULTA.COLUMNA}}`, `{{SUM:…}}`, `{{GROUP:…}}`, `{{PAGE}}`, `{{PAGES}}` y los demás del catálogo de marcadores;
- parámetros tipados desde Page Items, sin concatenar valores en el SQL;
- salida PDF, como descarga o en una pestaña del navegador.

El SQL debe devolver el texto que se desea imprimir. Para un LOV, use un `JOIN` y seleccione el *display value* con el alias que usa el Word.

El reporte admite grupos de dos o tres columnas y etiquetas TABLE/AFTER para indicar qué tabla debe terminar antes de continuar otra. Puede definir anchos con COLUMNS o diseñar las columnas directamente en Word, con saltos de columna explícitos y secciones continuas, manteniendo TABLE y AFTER. El Manual de uso, secciones 13.6 y 13.7, explica ambas alternativas. El prompt `docs/PROMPT_IA_PLANTILLA.txt` ofrece ambas opciones al generar plantillas desde capturas y propone nombres de campos con colores de confianza para revisión de Informática.

También admite bordes punteados, guiones, punto-raya, dobles y triples, con grosor y color por lado; el Manual, sección 13.8, detalla los estilos y la instalación.

La plantilla de referencia (`templates/estado_cuenta_layout.docx` y `proyectos/demo/estado_cuenta/estado_cuenta.docx`) muestra los marcadores más usados:

```
{{REPORT_TITLE}}                                   <- título del reporte
Alumno: {{FIELD:ALUMNO.NOMBRE}}                    <- un valor de una consulta de una fila

Cuota            Mes                      Total    <- fila de encabezados literales
{{COLUMN:CUOTAS.NRO_CUOTA}} ... {{COLUMN:CUOTAS.TOTAL|FM999G999G990D00}}   <- fila de detalle
Total            {{SUM:CUOTAS.TOTAL|FM999G999G990D00}}   <- total de la columna

Usuario: {{APP_USER}} | Página {{PAGE}} de {{PAGES}}   <- pie de página de Word
```

## Flujo de trabajo

```flujo
# Figura 1. Del Word a la descarga en APEX
Informática | Diseñar la plantilla Word | tablas, grupos y textos con marcadores {{...}}
Compilador | Nuevo desde Word | copia el Word a proyectos\<nombre>\ y crea automáticamente generado\q_*.sql y el .report.json
Informática | Ajustar SQL y proyecto | tablas reales, filtros y parámetros; editables a mano en cualquier momento
Compilador | Validar | revisa DOCX, SQL y proyecto sin escribir archivos
? Compilador | ¿Sin errores? | No: corregir según el código de diagnóstico y validar otra vez
Compilador | Compilar | genera automáticamente rpt_<nombre>.sql y apex_process.sql junto al DOCX, y layout.json y validation.json en generado
Base de datos | Ejecutar rpt_<nombre>.sql | el package del reporte; RPT_PDF y RPT_LAYOUT se instalan una sola vez por esquema
APEX | Pegar apex_process.sql en el proceso de descarga | botón Submit Page y proceso en Processing
Usuario final | Descargar el PDF | RPT_LAYOUT lo genera en el servidor
```

Cada vez que cambia la plantilla Word basta con volver a compilar: `rpt_<nombre>.sql`, `apex_process.sql` y `layout.json` se regeneran automáticamente a partir del DOCX, los SQL y el `.report.json`. El `.report.json` y los `.sql` son archivos de texto que el usuario puede editar directamente en cualquier momento.

## Inicio rápido en Windows

Haga doble clic en **Compilador de reportes APEX** (acceso directo de esta carpeta) o en **Abrir compilador.bat**. La primera vez prepara `.venv` automáticamente; requiere Python 3.12 o superior. Se abre la ventana de trabajo, acoplada a la derecha para usarla junto a Word: valida sola cada vez que guarda el Word o un SQL, edita el SQL con colores, guarda versiones locales y conserva intacta la versión base del SQL migrado. El acceso directo sigue funcionando si la carpeta se mueve o se entrega comprimida.

Instalación manual equivalente:

```
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e .
```

Validar el ejemplo sin escribir artefactos:

```
# Revisa DOCX + SQL + proyecto; no escribe nada en disco
apex-report-compiler validar `
  --project .\proyectos\demo\estado_cuenta\generado\estado_cuenta.report.json
```

Compilarlo:

```
# rpt_estado_cuenta.sql y apex_process.sql -> proyectos\demo\estado_cuenta\ ; layout.json y validation.json -> generado\
apex-report-compiler compilar `
  --project .\proyectos\demo\estado_cuenta\generado\estado_cuenta.report.json
```

Cargar un Word propio (se copia a `proyectos\P<página> - <código> - <descripción>\`):

```
# Crea proyectos\P42 - ventas\ventas.docx y generado\ (con --descripcion "…" la carpeta suma la descripción)
apex-report-compiler proyecto crear --word C:\Descargas\ventas.docx --pagina 42
```

Interfaz gráfica:

```
apex-report-compiler-app   # ventana de trabajo, junto a Word (la habitual)
apex-report-compiler-gui   # ventana clásica
```

La interfaz puede crear un proyecto inicial desde un DOCX en `proyectos\<nombre>\` (una consulta `q_*.sql` por cada consulta que usa el Word) y, al compilar, muestra exactamente qué archivos instalar, dónde pegar el proceso y qué Page Items crear.

También puede ejecutar la CLI sin instalar el paquete editable:

```
# Mismo comando validate usando el código de src\, sin instalar el paquete
python .\launch_compiler.py validate `
  --project .\proyectos\demo\estado_cuenta\generado\estado_cuenta.report.json
```

## Artefactos generados

```
proyectos\ventas\
  ventas.docx            <- plantilla
  rpt_ventas.sql         <- package del reporte, se ejecuta en SQL Workshop
  apex_process.sql       <- proceso PL/SQL listo para revisar y copiar en APEX
  generado\
    q_ventas.sql         <- una consulta por cada consulta que usa el Word
    ventas.report.json   <- proyecto: consultas, parámetros, constantes
    layout.json          <- interpretación canónica de la plantilla y configuración
    validation.json      <- diagnósticos reproducibles
```

Se generan automáticamente en cada compilación; no hay que escribirlos a mano. Pueden editarse directamente si hace falta, pero la siguiente compilación los reemplaza: los cambios permanentes se hacen en el DOCX, los `.sql` o el `.report.json`.

La compilación es transaccional: si la validación falla, se conserva intacta la última salida válida.

## Instalación en Oracle APEX

1. Lea `sql/README.docx`.
2. Instale una vez `sql/modo_layout/install.sql` (RPT_PDF y RPT_LAYOUT) en el *parsing schema*.
3. Confirme que los packages y sus bodies estén `VALID`.
4. Compile localmente el proyecto del reporte y ejecute su `rpt_<nombre>.sql`.
5. Revise y copie `apex_process.sql` en un proceso de descarga de APEX.
6. Pruebe el PDF, la seguridad, los Page Items y datos reales en APEX 24.2 antes de promover a producción.

El proceso generado llama a `RPT_<CÓDIGO>.BUILD`, que arma el PDF con `RPT_LAYOUT`.

## Documentación

- `deliverables/Manual_de_uso.docx`: guía completa para diseñadores y desarrolladores APEX.
- `deliverables/Informe_de_alcance_y_limitaciones.docx`: alcance aprobado, arquitectura, seguridad y límites.
- `docs/CONTRACT.docx`: contrato técnico normativo.
- `docs/TEMPLATE_QA.docx`: control de calidad de las plantillas de referencia.
- `docs/RELEASE_REVIEW.docx`: evidencia y veredicto de la revisión de liberación.
- `sql/README.docx`: qué contiene `sql/` (los motores comunes), instalación y seguridad.
- `proyectos/`: una carpeta por reporte, llamada `P<página> - <código> - <descripción>` (el código es el nombre del Word). Junto al DOCX quedan `rpt_<código>.sql` y `apex_process.sql` (lo que se instala y se pega en APEX); el material de trabajo va en `generado/`. Volver a cargar un DOCX con el mismo nombre reemplaza solo esos archivos y antes guarda una versión del proyecto en `.versiones/` (hasta 3, locales; `apex-report-compiler versiones`); nada más se borra.
- `proyectos/demo/`: el proyecto de demostración ejecutable `estado_cuenta` (página 71). Su guía es `proyectos/demo/README.docx`.
- `templates/`: plantilla Word de referencia.
- `tools/doc_sources/`: fuentes de esta documentación; `python tools\build_documentation.py` regenera todos los Word.
- `tests/`: pruebas automáticas del compilador.

## Límite de validación local

La suite local verifica el compilador, la seguridad del DOCX y la generación determinista. No reemplaza la compilación real de los packages en Oracle ni una descarga PDF en APEX; esas pruebas finales deben realizarse en la aplicación APEX 24.2.
