# Proyecto de demostración

La carpeta `proyectos/demo/` contiene un proyecto completo, `estado_cuenta`, que el compilador puede validar y compilar sin mover archivos. Sigue la misma organización que tendrá cualquier reporte nuevo y usa tablas de prueba con el prefijo `pruebap_`. Es el único proyecto que incluye esta documentación.

| | estado_cuenta |
|---|---|
| Página APEX de prueba | 71 |
| Qué demuestra | Cabecera en cuadrícula con bordes visibles, blancos y sin borde, cuatro tablas de datos con totales, recuadro de resumen y «X DE Y» |
| Consultas | Seis (q_alumno.sql, q_caja.sql…) |
| Salida | PDF |

```
proyectos/demo/
  README.docx                    <- esta documentación
  estado_cuenta/                 <- página 71
    estado_cuenta.docx
    apex_process.sql             <- se pega en el proceso de la página 71
    rpt_estado_cuenta.sql        <- package de este reporte
    datos_prueba.sql             <- tablas PRUEBAP_ALUMNO* (datos ficticios)
    ejemplo_estado_cuenta.pdf    <- resultado esperado
    generado/
      q_*.sql (una por consulta), estado_cuenta.report.json, layout.json, validation.json
```

Los motores comunes no están aquí: viven en `sql/modo_layout/` y se instalan una sola vez por esquema (ver `sql/README.docx`).

## Preparar la base de datos

Conectado como el *parsing schema* (SQL Workshop > SQL Scripts, Upload y Run):

| Orden | Archivo | Para |
|---|---|---|
| 1 | sql/modo_layout/rpt_pdf.pks, rpt_pdf.pkb, rpt_layout.pks, rpt_layout.pkb | Todo reporte (una vez por esquema) |
| 2 | proyectos/demo/estado_cuenta/datos_prueba.sql | Demo estado_cuenta |
| 3 | proyectos/demo/estado_cuenta/rpt_estado_cuenta.sql | Demo estado_cuenta |

`estado_cuenta/datos_prueba.sql` es idempotente: crea las tablas solo si no existen y nunca borra datos.

## estado_cuenta (página 71)

Estado de cuenta ficticio de un alumno de una academia de demostración, con la apariencia típica de un reporte de Oracle Reports. Todos los nombres, códigos y montos son inventados.

### Tablas de prueba

`estado_cuenta/datos_prueba.sql` crea `PRUEBAP_ALUMNO`, `PRUEBAP_ALUMNO_CUOTA`, `PRUEBAP_ALUMNO_TRANSFERENCIA` y `PRUEBAP_ALUMNO_ATRASO` con un alumno (código `A20240157`), 48 cuotas, una transferencia y 15 meses atrasados. Es idempotente: se puede ejecutar varias veces.

### Qué demuestra la plantilla

| Zona del Word | Contenido | Qué demuestra |
|---|---|---|
| Encabezado de Word | Tabla invisible de 3 celdas y {{REPORT_TITLE}} | Tablas sin borde; se repite en cada página; constantes {{FIELD:SISTEMA}} y fechas con máscara |
| Cabecera del alumno | Cuadrícula de 8 columnas con banda gris combinada | {{FIELD:ALUMNO.COLUMNA}}; bordes negros, BLANCOS y sin borde; recuadros sobre un solo valor |
| Pagos en caja, Cuotas por pagar, Transferencias, Atrasos | Cuatro tablas de datos | {{COLUMN:...}} por registro, banda y títulos repetidos al saltar de página, totales {{SUM:...}}, columnas vacías como separación |
| Resumen | Tabla centrada con borde exterior | Valores de una consulta de resumen y una raya antes del saldo |
| Pie de Word | Usuario y {{PAGE}} DE {{PAGES}} en casillas | Número de página |

### Consultas y parámetros

Cada consulta es un archivo de `generado/`, como una Query del Data Model de Oracle Reports, y todas usan el mismo parámetro `:P_COD_ALUMNO`, enlazado al Page Item `P71_COD_ALUMNO`.

| Consulta | Archivo | Uso en el Word |
|---|---|---|
| ALUMNO | q_alumno.sql | Cabecera (una fila; incluye columnas de fórmula) |
| CAJA | q_caja.sql | Tabla «Pagos registrados en caja» |
| CUOTAS | q_cuotas.sql | Tabla «Cuotas por pagar» |
| TRANSFERENCIAS | q_transferencias.sql | Tabla «Pagos por transferencia bancaria» |
| ATRASOS | q_atrasos.sql | Tabla «Meses con pago atrasado» |
| RESUMEN | q_resumen.sql | Recuadro de resumen y saldo |

Las constantes `SISTEMA`, `MODULO` y `CODIGO` del encabezado están en `constants` de `estado_cuenta.report.json`.

### Página 71 en APEX

1. Instale los objetos de la sección «Preparar la base de datos».
2. *Create Page > Blank Page*, número 71, con una región *Static Content*.
3. Page Item `P71_COD_ALUMNO` (Text Field, valor por defecto `A20240157`).
4. Botón `DESCARGAR` con *Action: Submit Page*; en la página, *Reload on Submit: Always*.
5. Proceso *Execute Code* en *Processing* con el contenido de `estado_cuenta/apex_process.sql` y *When Button Pressed* = DESCARGAR.
6. Descargue: debe obtener un PDF de 2 páginas igual a `ejemplo_estado_cuenta.pdf` (saldo pendiente 8,100.00).

La plantilla se regenera con `python tools\generate_layout_template.py`; deja una copia en `templates\estado_cuenta_layout.docx`.

## Validar y compilar la demo

Desde la raíz del proyecto, con el entorno virtual activado:

```
# 1. Validar: no escribe archivos
python -m corporate_report_compiler validate `
  --project .\proyectos\demo\estado_cuenta\generado\estado_cuenta.report.json

# 2. Compilar: sin --output, lo que se sube a APEX queda junto al DOCX
#    y el material de trabajo en generado\
python -m corporate_report_compiler compile `
  --project .\proyectos\demo\estado_cuenta\generado\estado_cuenta.report.json
```

Los archivos compilados que acompañan a la demo son también la referencia que detecta regresiones: tras compilar, `git status` no debe mostrar cambios en `proyectos\demo`. Las pruebas automáticas `tests\test_workspace.py` y `tests\test_layout.py` compilan una copia de la demo y la comparan byte a byte.

En Linux o macOS:

```
PYTHONPATH=src python -m corporate_report_compiler compile \
  --project proyectos/demo/estado_cuenta/generado/estado_cuenta.report.json
git status --short proyectos/demo     # sin salida = idéntico a la referencia
```

| Lo que se sube a APEX (junto al DOCX) | Material de trabajo (generado/) |
|---|---|
| apex_process.sql, rpt_<nombre>.sql | q_*.sql, <nombre>.report.json, layout.json, validation.json |

## Cargar de nuevo un DOCX con el mismo nombre

«Nuevo desde Word» (o `apex-report-compiler proyecto crear --word ...`) copia el Word a `proyectos/<nombre>/`. Si esa carpeta ya existe, pide confirmación y reemplaza únicamente sus archivos conocidos: el DOCX, lo que se sube a APEX y los archivos de `generado/` que crea la carga. Antes de reemplazarlos guarda una versión del proyecto completo en `proyectos/<nombre>/.versiones/` (se conservan las 3 más recientes). Cualquier otro archivo que haya puesto en la carpeta (documentación, notas, capturas, datos de prueba) no se toca.

```
# Primera carga desde cualquier carpeta
apex-report-compiler proyecto crear --word C:\Descargas\ventas.docx --pagina 42

# Nueva versión del Word con el mismo nombre: sin --replace se detiene (GUIDE-002)
apex-report-compiler proyecto crear --word C:\Descargas\ventas.docx --pagina 42 --reemplazar
#   proyectos\ventas\.versiones\<fecha>\archivos\   <- el proyecto anterior completo
#   (vea y restaure versiones con: apex-report-compiler versiones --project proyectos\ventas)
```

Después de reemplazar, compare con la versión anterior (`versiones --comparar <versión>`) para recuperar lo que había editado a mano (tablas reales, filtros, constantes) y vuelva a compilar. Si prefiere volver atrás, `versiones --restaurar <versión>`. Para cambiar solo el Word y conservar todo lo demás, use «Actualizar Word…» o `proyecto sincronizar --word`.

## De la demo a un reporte real

```flujo
# Figura 1. De estado_cuenta a un reporte real
Informática | Diseñar el Word copiando estado_cuenta.docx o con el prompt de IA | docs\PROMPT_IA_PLANTILLA.txt genera la primera versión
Compilador | Nuevo desde Word | crea generado\q_<consulta>.sql por cada consulta y el .report.json
Informática | Pegar en cada q_<consulta>.sql la Query del reporte original | declarar los parámetros :P_NOMBRE en 'parameters'
Compilador | Validar y compilar | rpt_<nombre>.sql y apex_process.sql quedan junto al DOCX
APEX | Instalar rpt_<nombre>.sql y pegar apex_process.sql | Manual de uso, sección 13
```

1. Cambiar las tablas y joins del SQL manteniendo las columnas que usa el Word.
2. Declarar los Page Items de la página en `parameters`.
3. Si se añade o quita una columna en Word, añadir o quitar su alias en el `SELECT` de su consulta. Los textos, estilos y el orden se toman automáticamente del DOCX al recompilar.
4. Ajustar título, nombre de archivo y constantes directamente en el `.report.json`.
5. Validar y compilar localmente.
6. Revisar los archivos generados.
7. Publicar en APEX y probarlo allí. Una validación local correcta no equivale a aceptación en APEX.

El SQL, el JSON y el proceso son artefactos administrados por Informática. No deben recibirse desde el navegador ni ser editables por el usuario final.
