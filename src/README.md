# El código del compilador, para principiantes

Aquí vive todo el código Python del compilador. Si algo falla y quieres saber **por dónde empezar a mirar**, esta hoja es tu mapa.

> 📌 **RECUERDA ·** `src/` solo es la caja. El paquete de verdad es `corporate_report_compiler/`: ese nombre es el que se usa en cada `import` (`from corporate_report_compiler import …`). Por eso no hay archivos sueltos en `src/`.

## Íconos de esta hoja

| Ícono | Qué significa |
|---|---|
| 📌 RECUERDA | Lo importante, para que no se te pase. |
| 💡 CONSEJO | Un atajo para encontrar el problema más rápido. |
| 👁 OJO | Algo que puede confundirte. |
| ⚙ DATO TÉCNICO | Detalles para curiosos. Si tienes prisa, sáltalos. |

## El viaje de un reporte en 30 segundos

Todo el compilador hace un solo viaje: **del Word al PDF de APEX**. Si sabes en qué parada se rompió, sabes qué archivo abrir.

| Parada | Qué pasa | Archivo principal |
|---|---|---|
| 1. Revisar el Word | Se abre el `.docx` y se comprueba que sea seguro (tamaño, contenido raro). | `security.py` |
| 2. Leer el Word | Tablas, celdas, bordes, letras y marcadores se convierten en el *layout* (un JSON con el diseño). | `layout_reader.py` |
| 3. Leer el proyecto | El `.report.json`, los parámetros, las consultas SQL y, si se migró, el modelo de Oracle Reports. | `layout_compiler.py`, `project.py` |
| 4. Revisar todo | Cada problema se anota con un código (`LAYOUT-TABLE-010`…) y el lugar exacto del Word. | `diagnostics.py`, `diagnostic_codes.py` |
| 5. Escribir los resultados | `layout.json`, el package `rpt_<reporte>.sql` y el `apex_process.sql`. | `layout_compiler.py`, `emitter.py` |
| 6. Dibujar el PDF | **No es Python:** lo hace Oracle con `RPT_LAYOUT` y `RPT_PDF`, en la carpeta `sql/` de la raíz. | `../sql/` |

La **Vista previa** (`preview.py`) repite la parada 6 en Python, con datos inventados, siguiendo las mismas reglas que `RPT_LAYOUT`.

> 👁 **OJO ·** Si la Vista previa y el PDF de APEX no coinciden, el problema está en una de las dos copias de las reglas: `preview.py` o `sql/rpt_layout.pkb`. Compara las dos.

## El mapa de archivos

### La puerta de entrada

| Archivo | Para qué sirve |
|---|---|
| `__init__.py` | Lo que el paquete ofrece hacia afuera (su API pública). |
| `__main__.py` | Permite `python -m corporate_report_compiler …`: llama a la línea de comandos. |
| `cli.py` | La línea de comandos: `validar`, `compilar`, `vista-previa`, `revisar-sql`, `versiones`, `proyecto`… |
| `compiler.py` | `validate_project` y `compile_project`: el botón **Compilar** y el comando `compilar` terminan aquí. |

### Leer el Word

| Archivo | Para qué sirve |
|---|---|
| `security.py` | Revisa el `.docx` antes de abrirlo: tamaño, cantidad de piezas, compresión sospechosa. |
| `layout_reader.py` | **El corazón.** Convierte el Word en el layout: tablas de datos y fijas, filas de títulos, detalle, cierres de grupo, totales, bordes, alineación. |
| `docx_reader.py` | Ayudantes de `layout_reader`: fuentes, estilos reales de cada texto y contenido que no se admite. |
| `markers.py` | El catálogo de marcadores (`{{FIELD:…}}`, `{{COLUMN:…}}`, `{{SUM:…}}`, `{{GROUP_END_…}}`…). |
| `placeholders.py` | Reconoce marcadores sin completar (`{{COLUMN:}}`). |
| `layout_images.py` | Logos, firmas y sellos: el Word marca el lugar y APEX pone la imagen (Texto alternativo `static:archivo`). También el recuadro gris que marca el lugar al insertar. |
| `source_map.py` | Recuerda de qué tabla, fila y celda del Word sale cada cosa. Así cada error dice «fila 3, columna 2». |
| `border_overrides.py` | Los bordes elegidos en **Vista previa → Bordes** para tablas de datos (`border_overrides` del `.report.json`). |

### Armar el reporte

| Archivo | Para qué sirve |
|---|---|
| `layout_compiler.py` | Lee el `.report.json`, junta Word + SQL + Reports y escribe los archivos de salida. |
| `project.py` | Lee el JSON del proyecto y sus SQL, sin dejar salir las rutas de la carpeta. |
| `emitter.py` | Escribe JSON ordenado y textos seguros para Oracle. |
| `apex_guide.py` | El **Paso a paso para APEX** que ves después de compilar. |
| `sources.py` | De qué tablas y funciones lee cada consulta (pestaña **Proyecto → Tablas y funciones**). |
| `calculations.py` | Los cálculos del proyecto (`calculated` y `totals`): columnas calculadas, datos de `REPORTE` y totales con nombre, que se vuelven funciones del package. |

### SQL

| Archivo | Para qué sirve |
|---|---|
| `sql_reader.py` | Reglas básicas de cada consulta: no vacía, empieza con `SELECT` o `WITH`, sin `;` ni varias sentencias. |
| `sql_review.py` | La revisión «como en un IDE»: sintaxis y si el SQL coincide con los marcadores del Word. |

### Migrar desde Oracle Reports

| Archivo | Para qué sirve |
|---|---|
| `reports_model.py` | Lee el modelo de datos del `.rdf` o su XML: consultas, grupos, fórmulas. |
| `reports_convert.py` | Pasa el código de Reports (fórmulas, filtros) al package del reporte. |
| `object_triggers.py` | Compara los disparadores de formato del RDF con el Word. |
| `trigger_detail.py` | Explica un disparador que oculta datos y no se pudo convertir. |
| `reports_names.py` | **Word → Nombres del SQL / de Reports**: cambia los marcadores entre `F_96` y `CONSULTA.NOMBRE`, con una anotación oculta por marcador y los alias de `sql_names`. Al compilar, los devuelve en memoria a su nombre de Reports. |

### Mensajes y errores

| Archivo | Para qué sirve |
|---|---|
| `diagnostics.py` | La lista de problemas de una validación: errores, avisos y su orden. |
| `diagnostic_codes.py` | **El registro de todos los códigos** (`LAYOUT-…`, `SQL-…`), con su texto y su sugerencia. |
| `messages.py` | Convierte errores de Python o de Windows en frases que se entienden. |
| `review.py` | La copia de revisión del Word y las correcciones seguras de marcadores. |

### Proyectos, versiones y ayuda

| Archivo | Para qué sirve |
|---|---|
| `workspace.py` | Crea y organiza `proyectos/<nombre>/`: cargar o reemplazar el Word, sincronizar. |
| `project_names.py` | El nombre de las carpetas: `P<página> - <código> - <descripción>`. |
| `versions.py` | Las versiones guardadas en `.versiones` (guardar, comparar, restaurar). |
| `preview.py` | La Vista previa en HTML: dibuja las hojas con datos inventados. Incluye la página con sus controles (lápiz, ojo, modo «Bordes»). |
| `marker_examples.py` | Los ejemplos de la ayuda **?** de la pestaña **Insertar**. |
| `studio.py` | Utilidades antiguas que todavía usa la ventana para armar el Word de una tabla nueva. |

### `app/`: la ventana

| Archivo | Para qué sirve |
|---|---|
| `app/bridge.py` | Arranca la ventana (pywebview) y expone las funciones que llama la página. |
| `app/service.py` | **Lo que hace cada botón**, sin interfaz: abrir, validar, compilar, borrar, Vista previa… Clase `Workbench`. |
| `app/watcher.py` | Vigila el Word y los SQL: al guardar, vuelve a validar solo. |
| `app/word_link.py` | Habla con Word por COM: llevar el cursor a un error, insertar marcadores e imágenes, cerrar o guardar. |
| `app/image_catalog.py` | La librería de imágenes de **Ajustes**: copias de Static Application Files en `proyectos/.imagenes/` para verlas en Word y en Vista previa. |
| `app/preview_edit.py` | Cambios en el Word hechos desde la Vista previa (rótulos, filas de títulos, bordes de tablas fijas). |
| `app/web/` | La página de la ventana: `index.html`, `app.js` y `app.css`. |

> ⚙ **DATO TÉCNICO ·** Un botón de la ventana sigue siempre el mismo camino: `app.js` → `call("nombre")` → `Api.nombre` en `bridge.py` → `Workbench.nombre` en `service.py` → las funciones del compilador. Si un botón falla, busca su nombre en esos cuatro archivos.

## ¿Dónde busco si…?

| Lo que pasa | Empieza en |
|---|---|
| Un marcador del Word no se reconoce | `markers.py`, luego `layout_reader.py` |
| Una tabla sale en otro orden, o un total se repite | `layout_reader.py` (busca `gf`, `ft`, `GROUP_END`) |
| Un borde, color o alineación no sale como en el Word | `layout_reader.py` (`_border`, celdas) y `border_overrides.py` |
| La Vista previa se ve distinta del Word | `preview.py` |
| El PDF de APEX se ve distinto de la Vista previa | `sql/rpt_layout.pkb` frente a `preview.py` |
| Un aviso tiene un texto confuso | Busca su código en `diagnostic_codes.py` y luego dónde se emite (`grep "LAYOUT-…"`) |
| Falla al compilar o escribir archivos | `compiler.py`, `layout_compiler.py` |
| El SQL da un aviso que no entiendes | `sql_review.py` |
| Algo de una migración de Reports | `reports_model.py`, `reports_convert.py` |
| Un botón de la ventana no responde | `app/web/app.js` → `app/bridge.py` → `app/service.py` |
| Word no reacciona (insertar, ir al lugar) | `app/word_link.py` |
| Una versión no se guarda o no se restaura | `versions.py` |
| Un cálculo no compila o da otro valor | `calculations.py` y su archivo en `generado/calculos/` |
| Un marcador cambia de nombre al pasar a nombres del SQL | `reports_names.py` (`Namer`, `switch`) |
| Una imagen no sale, o sale el recuadro con su nombre | `layout_images.py`; en el PDF, `draw_image` de `sql/rpt_layout.pkb` |

> 💡 **CONSEJO ·** Cada mensaje de **Problemas** trae un código. Búscalo en todo el código y llegarás directo a la línea que lo produjo: `grep -rn "LAYOUT-TABLE-010" src`.

## Hoja de trucos para depurar

Desde la raíz del repositorio:

```
python scripts\launch_compiler.py validar --project "proyectos\P42 - VENTAS - Resumen" --debug
python scripts\launch_compiler.py compilar --project "proyectos\P42 - VENTAS - Resumen"
python scripts\launch_compiler.py vista-previa --project "proyectos\P42 - VENTAS - Resumen" --abrir
python -m pytest tests -q
```

- `--debug` muestra el error completo de Python, no solo el mensaje amable.
- `--json` devuelve el resultado en JSON, útil para comparar dos validaciones.
- Si la ventana se cierra o falla sin explicación, mira el registro en `%TEMP%\compilador-reportes-ventana.log`.

> 👁 **OJO ·** `validar` no escribe nada. `compilar` sí reemplaza `generado/layout.json`, el `rpt_<reporte>.sql` y el `apex_process.sql` del proyecto. Para probar sin tocar un proyecto real, cópialo antes a otra carpeta.

> 📌 **RECUERDA ·** Si agregas un código de diagnóstico nuevo, regístralo en `diagnostic_codes.py`: una prueba revisa que no falte ninguno.
