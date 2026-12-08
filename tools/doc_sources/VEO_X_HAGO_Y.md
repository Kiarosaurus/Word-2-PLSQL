# Veo X → hago Y

Síntomas frecuentes, por qué ocurren y qué hacer. Para un código de diagnóstico que no esté aquí, use `apex-report-compiler diagnostico <CÓDIGO>` o el «Catálogo de diagnósticos».

## En la ventana

| Lo que veo | Por qué | Qué hago |
|---|---|---|
| La ventana no muestra mis cambios del Word | La ventana valida lo **guardado** | Guarde el Word con Ctrl+S |
| «Formato mixto» en un marcador (LAYOUT-TOKEN-007) | Una parte del marcador tiene otra fuente, negrita o color | Seleccione el marcador completo y dele un solo formato (Ctrl+Espacio) |
| «¿Quiso decir …?» en un marcador | El tipo está mal escrito, por ejemplo `{{COLUMNA:…}}` | «Copiar la corrección» o «Aplicar todas al Word» |
| La carpeta dice P39 y los Page Items P40 | La página de la carpeta sale de los Page Items | Pestaña Proyecto › «Cambiar el nombre» |
| Quiero pasar el reporte a otra página | Los Page Items llevan la página en el nombre | Pestaña Proyecto › Page Items › «Cambiar la página» (o `items --pagina 40`) |
| «La tabla X se usa sin DB link» (LAYOUT-DBLINK-001/002) | El resto del reporte usa un DB link y esa tabla no | «Poner @…» en la tarjeta, o «Es local a propósito» si está en el esquema de APEX |
| «La fila … no tiene marca: se tomó como …» (LAYOUT-INFER-001/002) | La tabla dedujo algo que el Word no dice | Nada urgente: el reporte sale bien. Para dejarlo escrito, «Aplicar todas al Word» |
| «Ir al lugar en Word» dice que no encontró el lugar | El texto cambió desde la última validación (quizá ya lo corrigió) | Guarde el Word (Ctrl+S): la lista se actualiza sola |
| «Lugar aproximado» al ir a Word | El Word tiene cambios sin guardar que movieron el texto | Revise el lugar señalado y guarde para actualizar la lista |
| Word queda encima o lejos de la ventana | Se movieron las ventanas | Botón «⇤ Word»: Word a la izquierda, sin hueco |
| No sé si poner GROUP_END_BREAK o GROUP_END_NO_BREAK | Uno salta de hoja en cada grupo y el otro no | Pestaña Insertar › «¿Qué cierre de grupo uso?», y mire la vista previa |
| El Word pide una consulta o una constante que el proyecto no tiene (LAYOUT-PROJECT-040/042) | Se agregó al Word después de crear el proyecto | «Agregar al proyecto lo que pide el Word» en la tarjeta |
| Compilar dice que una columna del Word no está en el SQL (SQL-REV-010) | El SELECT no devuelve esa columna, o tiene otro alias | Corrija el SQL; si está seguro de que es correcto, «Compilar de todos modos» |
| La vista previa corta un texto | La celda del Word es angosta para ese dato | Ensanche la columna en Word; pruebe con «Estrés» |
| No puedo renombrar la carpeta o restaurar una versión | El Word del proyecto está abierto | Deje que la ventana cierre el Word: pregunta si guardarlo y lo vuelve a abrir al terminar |

## En APEX

| Lo que veo | Por qué | Qué hago |
|---|---|---|
| La ventana dice «Compilado», pero APEX da ORA-00904 | Una columna del Word no está en el SELECT | Ejecute `apex-report-compiler revisar-sql --project …` y corrija la consulta |
| ORA-04063 o «package body … has errors» | El package del reporte o los motores no están instalados o están desactualizados | Ejecute `rpt_<código>.sql` y, si se pidió, `sql\modo_layout\install.sql` |
| ORA-00942 «table or view does not exist» | Falta el esquema o el DB link de una tabla | Pestaña Proyecto › Tablas y funciones; compile y reinstale el package |
| El botón no hace nada | El proceso no está donde dice `apex_process.sql`, o el nombre del Ajax Callback no coincide | Revise las primeras líneas del proceso (Manual, sección 13.3) |
| Chrome guarda el PDF como «wwv_flow.accept» | El reporte usa `"disposition": "inline"` | Use `"viewer"` o `"attachment"` en el `.report.json` y vuelva a compilar |
| Cada grupo empieza en una hoja nueva | `{{GROUP_END_BREAK:…}}` salta de hoja | Use `{{GROUP_END_NO_BREAK:…}}` |
| Los títulos de la tabla no se repiten en cada hoja | La fila de títulos está marcada como `{{TABLE_HEADER:…}}` | Use `{{TABLE_HEADER_REPEAT:…}}` |

## En la línea de comandos

| Lo que veo | Por qué | Qué hago |
|---|---|---|
| Código de salida 2 | Opción mal escrita, o un proyecto o una versión que no existe | Lea el mensaje: dice qué falta y lista lo que existe |
| Código de salida 3 | No se pudo leer o escribir un archivo | Cierre el Word o el Explorador que lo tiene abierto y repita |
| Código de salida 4 | Error interno | Repita con `--debug` y guarde la salida |
| Tildes raras en PowerShell 5.1 | La consola no usa UTF-8 | `[Console]::OutputEncoding = [Text.Encoding]::UTF8` (o `chcp 65001` en cmd) |
| PowerShell muestra «NativeCommandError» en rojo | PowerShell 5.1 pinta así la salida de error | Mire `$LASTEXITCODE`: 0 es correcto |
