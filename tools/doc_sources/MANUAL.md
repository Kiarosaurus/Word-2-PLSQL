# Manual de uso

## Compilador local Word → reportes Oracle APEX 24.2

**Versión:** 1.0  
**Destinatarios:** personal de Informática que diseña reportes y desarrolladores Oracle APEX  
**Salida:** PDF o XLSX mediante `APEX_DATA_EXPORT`

## 1. Qué resuelve esta herramienta

La herramienta permite diseñar en Microsoft Word un reporte tabular corporativo, validar la plantilla en una computadora local y generar el bloque PL/SQL mínimo que se copiará en APEX. Word no genera el PDF y el DOCX no se carga al servidor: la apariencia compatible se traduce a configuración declarativa y el paquete común `PKG_CORPORATE_REPORTS` genera la descarga con APIs nativas de APEX.

En la VM de APEX/ORDS no se instalan Word, LibreOffice, Python, Docker ni un motor de impresión. Python y Word se usan únicamente en el equipo del diseñador.

El flujo está pensado para reportes de una consulta SQL, un título, una tabla y un pie. No es un conversor general de Word ni reproduce diseños libres de Oracle Reports.

```flujo
# Figura 1. Flujo completo de un reporte
Informática | Diseñar la plantilla Word | sección 4: título, tabla de dos filas y pie con marcadores {{...}}
Compilador | Nuevo proyecto desde DOCX | copia el Word a proyectos\<nombre>\ y crea automáticamente generado\<nombre>.sql y .report.json (sección 2.2)
Informática | Completar SQL y proyecto | secciones 5 y 6; ambos archivos se pueden editar a mano en cualquier momento
Compilador | Validar | revisa DOCX, SQL y proyecto sin escribir archivos (sección 7)
? Compilador | ¿Sin errores? | No: corregir según el código del diagnóstico (sección 11) y validar otra vez
Compilador | Compilar | genera automáticamente apex_process.sql junto al DOCX, y template.json y validation.json en generado\
APEX | Instalar el package (una vez) y pegar apex_process.sql | secciones 8 y 9
Usuario final | Pulsar Descargar | APEX_DATA_EXPORT entrega el PDF o el XLSX
```

## 2. Conceptos esenciales

| Elemento | Dónde vive | Responsabilidad |
|---|---|---|
| Plantilla .docx | Equipo local y repositorio de Informática | Define título, columnas y estilos admitidos |
| Consulta .sql | Proyecto del reporte | Devuelve los datos y los textos que se imprimirán |
| Proyecto .report.json | Proyecto del reporte | Une plantilla, SQL, Page Items, exclusiones y anchos |
| Compilador | Equipo local | Valida y genera template.json, validation.json y apex_process.sql |
| PKG_CORPORATE_REPORTS | Base de datos de APEX | Ejecuta el SQL con binds y descarga PDF/XLSX |
| Page Items | Página APEX | Proporcionan filtros mediante estado de sesión |

### 2.1 Qué se genera automáticamente y qué se edita a mano

La herramienta automatiza todo lo que puede deducirse de la plantilla Word. Ningún archivo queda bloqueado: el usuario siempre puede abrir y editar directamente el `.report.json` y el `.sql` con un editor de texto.

| Archivo | Cómo se crea | Cuándo se actualiza | Edición directa |
|---|---|---|---|
| <nombre>.docx | A mano en Word; «Nuevo proyecto desde DOCX» lo copia a proyectos\<nombre>\ | Cuando el diseñador la cambia o se vuelve a cargar | Sí: es la fuente del diseño |
| generado\<nombre>.report.json | **Automáticamente** con «Nuevo proyecto desde DOCX», a partir de los marcadores del Word | Al cargar el DOCX; después se ajusta a mano | Sí, en cualquier momento |
| generado\<nombre>.sql | **Automáticamente** (esqueleto con un filtro por columna) con «Nuevo proyecto desde DOCX» | Al cargar el DOCX; después se ajusta a mano | Sí, en cualquier momento |
| generado\template.json | **Automáticamente** en cada compilación, leyendo el DOCX, el SQL y el proyecto | En cada compilación | Posible, pero la siguiente compilación lo reemplaza |
| generado\validation.json | **Automáticamente** en cada compilación | En cada compilación | No tiene sentido editarlo |
| apex_process.sql | **Automáticamente** en cada compilación, junto al DOCX | En cada compilación | Posible antes de pegarlo en APEX, pero la siguiente compilación lo reemplaza |

Al cambiar la plantilla Word **no hace falta rehacer ningún JSON a mano**: basta con volver a compilar y `template.json` y `apex_process.sql` se regeneran solos con las nuevas etiquetas, estilos, orden de columnas, título, pie y orientación. Solo se toca el proyecto o el SQL cuando el cambio de Word introduce algo que no puede deducirse del documento:

| Cambio en la plantilla Word | Qué hacer |
|---|---|
| Etiquetas de la fila 1, fuentes, tamaños, colores, fondos, bordes, orientación, textos fijos del título o del pie, orden de columnas | Nada: recompilar. Todo se toma automáticamente del DOCX |
| Nueva columna {{COLUMN:ALIAS}} | Añadir ALIAS al SELECT del .sql; opcionalmente su ancho en column_widths |
| Columna eliminada | Quitar su alias de column_widths (si no, PROJECT-052) y de excluded_columns (si no, advertencia PROJECT-042) |
| Nuevo {{FIELD:NOMBRE}} | Añadir su entrada en fields (sección 6.2) |
| {{FIELD:NOMBRE}} eliminado | Quitar su entrada de fields |
| Plantilla rehecha por completo | Volver a usar «Nuevo proyecto desde DOCX» con el mismo nombre: regenera el proyecto y guarda antes una versión del anterior (sección 2.2) |

El validador local indica qué falta en el proyecto (por ejemplo `TOKEN-020` para un `{{FIELD:...}}` sin entrada en `fields`, o `PROJECT-052` para un ancho de una columna que ya no está en el Word). El compilador no ejecuta el SQL: un alias de `{{COLUMN:...}}` ausente en el `SELECT` lo detecta el package al descargar, con un error controlado. Por eso conviene probar el SQL en SQL Workshop después de añadir columnas.

Si se desea un estilo distinto del que tiene el Word sin abrir Word, puede escribirse directamente en `style_overrides` del `.report.json` (sección 6); ese valor prevalece sobre el extraído automáticamente del DOCX.

### 2.2 Carpeta de proyectos

Cada reporte vive en su carpeta de `proyectos\`. El nombre del reporte (su **código**) es el nombre del DOCX: `ventas.docx` es el reporte `ventas`. La carpeta se llama `P<página> - <código> - <descripción>`:

- `P42 - ventas - Ventas del mes`, con descripción, o `P42 - ventas`, sin ella.
- **Página.** Es la de los Page Items del proyecto en APEX (`P42_…`). Mientras los Page Items no tengan número (`PXX_…`), la carpeta va sin página: `ventas - Ventas del mes`.
- **Descripción.** Es opcional. Se escribe al crear el proyecto o después, en la pestaña «Proyecto» de la ventana de trabajo.
- **Qué no cambia.** El código no cambia: es el nombre del Word y de los archivos de `generado\`. Por eso cambiar la página o la descripción no cambia nada de lo que se compila.

En la carpeta del reporte queda solo lo que se mira o se sube; el material de trabajo va en la subcarpeta `generado\`, que existe siempre:

```
proyectos\
  P42 - ventas - Ventas del mes\
    ventas.docx               <- plantilla (se edita en Word)
    apex_process.sql          <- lo único que se pega en APEX
    generado\                 <- no se sube a APEX
      ventas.sql              <- consulta fuente; su texto se incrusta en apex_process.sql
      ventas.report.json      <- binds, campos, anchos, estilos
      template.json           <- definición compilada
      validation.json         <- diagnósticos
```

El `.sql` no se sube a APEX como archivo: al compilar, la consulta se copia dentro de `apex_process.sql`. El package común `sql\modo_simple\pkg_corporate_reports.sql` se instala aparte, una sola vez por esquema (sección 8).

Reglas de la carpeta:

- Si el DOCX elegido está en otra carpeta (Descargas, correo, red), se **copia** a la carpeta del reporte con su nombre (`ventas.docx`). Si ya está allí, se usa en su sitio.
- Al volver a cargar un Word, se usa la carpeta que ya tiene ese reporte, se llame como se llame (`ventas`, `P42 - ventas` o `P42 - ventas - Ventas del mes`): no se crea otra.
- **Renombrar las carpetas existentes.** Para pasar las carpetas de la carpeta principal al formato, desde la línea de comandos: `nombres` lista las que no lo siguen y cómo quedarían; `nombres --aplicar` las renombra. Las de subcarpetas como `demo\` no se tocan. Excluya con `--excluir <carpeta>` las que tengan scripts instalados con su ruta, como `ticket`. Si un archivo del proyecto está abierto (el Word), esa carpeta no se renombra y se avisa.
- Si se vuelve a cargar un DOCX con el **mismo nombre**, la herramienta pide confirmación y reemplaza solo sus archivos conocidos: el DOCX, `apex_process.sql` y los cuatro de `generado\`. Antes guarda una versión del proyecto completo en `proyectos\<nombre>\.versiones\` (se conservan las 3 más recientes).
- **Versiones del proyecto.** Una versión es una copia del proyecto completo (Word, `generado\` y `apex_process.sql`), en `proyectos\<nombre>\.versiones\`. Se guarda sola antes de que la herramienta reemplace o modifique archivos (volver a cargar o actualizar el Word, cambiar Page Items, esquemas o DB links, aplicar correcciones, restaurar) y al compilar sin errores (queda marcada como *válida*). Si nada cambió desde la última, no se crea otra. Se conservan las 3 más recientes, pero nunca se borra la última válida. Todo es local: no usa red ni Git. Desde la línea de comandos: `versiones --project <carpeta>` las lista; `--guardar "nota"`, `--comparar <versión>` y `--restaurar <versión>` (que guarda antes el estado actual). Para restaurar, cierre el Word del proyecto.
- Cualquier **otro archivo** que se guarde en la carpeta del reporte o en `generado\` (notas, capturas, documentación) no se toca nunca.
- La compilación reemplaza únicamente `apex_process.sql`, `generado\template.json` y `generado\validation.json`.
- Las rutas del `.report.json` no pueden salir de `proyectos\<nombre>\` (`PROJECT-005`).

Los proyectos de demostración `proyectos\demo\entidades\` (modo simple) y `proyectos\demo\estado_cuenta\` (modo layout) siguen la misma organización; su documentación común es `proyectos\demo\README.docx`.

```flujo
# Figura 2. Cargar un DOCX en la carpeta de proyectos
Usuario | Elegir el .docx | desde cualquier carpeta
Compilador | Validar la plantilla | si no es válida, se informa y no se toca ningún archivo
? Compilador | ¿proyectos\<nombre>\ está vacío o no existe? | No: pedir confirmación; si se acepta, guardar una versión del proyecto y reemplazar cada archivo conocido
Compilador | Copiar el Word a proyectos\<nombre>\<nombre>.docx | se omite si el DOCX ya estaba allí
Compilador | Escribir generado\<nombre>.sql y generado\<nombre>.report.json | esqueleto: un alias y un filtro opcional por columna; un campo por {{FIELD:…}}
Usuario | Ajustar SQL y proyecto, validar y compilar | apex_process.sql aparece junto al DOCX
```

## 3. Requisitos locales

- Windows 10/11 o un sistema con Python compatible.
- Python 3.12 o superior.
- Microsoft Word para editar plantillas. Word no es necesario para ejecutar el compilador.
- Acceso al proyecto del compilador.
- Un editor de texto para SQL y JSON.

### 3.1 Forma rápida: acceso directo

En la carpeta raíz del proyecto haga doble clic en **Compilador de reportes APEX** (acceso directo) o en **Abrir compilador.bat**. La primera vez en un equipo nuevo, el lanzador crea la carpeta `.venv` e instala `python-docx`, `pywebview`, `sqlfluff` y `pywin32` (requiere Python 3.12 o superior y conexión a Internet); las siguientes veces abre la ventana de trabajo directamente (sección 3.3). En equipos sin conexión: en un equipo con Internet ejecute una vez `tools\preparar_dependencias.bat`, que deja las dependencias en `vendor\wheels`, y copie la carpeta completa; el lanzador las instala desde ahí sin usar la red.

El acceso directo funciona aunque la carpeta se mueva, se renombre o se entregue comprimida a otra persona: no guarda ninguna ruta absoluta. Abre PowerShell de Windows, que localiza la carpeta del propio acceso directo y ejecuta **Abrir compilador.bat** que está a su lado. Si una política corporativa bloquea PowerShell, use directamente **Abrir compilador.bat**. El acceso directo debe permanecer en la carpeta raíz junto a ese archivo: no lo copie al Escritorio y extraiga el ZIP antes de abrirlo. Para regenerar el acceso directo:

```
# Vuelve a crear «Compilador de reportes APEX.lnk» en la carpeta raíz
powershell -ExecutionPolicy Bypass -File .\tools\crear_acceso_directo.ps1
```

### 3.2 Instalación manual

Instalación inicial en PowerShell, desde la raíz del proyecto:

```
py -3.13 -m venv .venv                 # 1. crea el entorno virtual
.\.venv\Scripts\Activate.ps1           # 2. lo activa en esta ventana
python -m pip install --upgrade pip    # 3. actualiza pip
python -m pip install -e .             # 4. instala el compilador, python-docx y pywebview
```

Si PowerShell bloquea `Activate.ps1` por la directiva de ejecución, use `Set-ExecutionPolicy -Scope Process Bypass` en esa ventana o invoque directamente `.\.venv\Scripts\apex-report-compiler.exe`.

Para confirmar la instalación:

```
apex-report-compiler --version         # debe imprimir: apex-report-compiler 1.0.0
```

La ventana de trabajo y la ventana clásica también pueden abrirse con:

```
apex-report-compiler-app               # ventana de trabajo, junto a Word
apex-report-compiler-gui               # ventana clásica
```

### 3.3 La ventana de trabajo junto a Word

La ventana se abre acoplada al borde derecho de la pantalla, para trabajar con Word abierto a su lado todo el tiempo: no hace falta cerrar ni volver a abrir Word. Funciona sin red (usa el WebView2 de Windows) y no se conecta a ninguna base de datos.

- **Proyectos.** Lista los proyectos de `proyectos\` ordenados por página, con su página, su código y su descripción, y su estado: compilado sin errores, cambios desde la última compilación válida, o sin compilar. El filtro busca también en la descripción. Desde aquí se crean proyectos desde un Word o desde Oracle Reports; el diálogo pide la página y, opcional, la descripción para el nombre de la carpeta (sección 2.2).
- **Validación al guardar.** Con un proyecto abierto, la ventana vigila su Word, su `.report.json` y sus SQL. Cada vez que guarda el Word (Ctrl+S) o un SQL, valida sola en segundo plano y muestra el resultado: no hay que pulsar «Actualizar Word» ni «Validar».
- **Problemas.** Cada error indica dónde está: en el Word (cuerpo, encabezado o pie; tabla, fila y celda; y el texto del párrafo), o el archivo SQL, que se abre con un clic. «Ir al lugar en Word» selecciona ese párrafo o celda en el Word abierto (sección 3.3.3). Si el marcador tiene una corrección inequívoca, la muestra («en el Word cambie `{{SUM:X}}` por `{{COLUMN:X}}`»). «Copiar el texto» copia el párrafo para buscarlo en Word con Ctrl+B.
- **SQL.** Editor de las consultas `q_*.sql` y de las fórmulas de Reports, con colores de sintaxis (palabras reservadas, funciones, textos, `:parámetros`, `@dblink`, comentarios) y revisión mientras se escribe (sección 3.3.1). Ctrl+S guarda y valida. Si el archivo cambió fuera de la ventana, avisa antes de sobrescribirlo. Antes de cambiar de archivo, de proyecto o de cerrar la ventana con cambios sin guardar, pregunta si guardarlos o descartarlos.
- **Vista previa.** Dibuja el reporte con datos de ejemplo, desde lo que dejó la última validación (sección 3.3.2).
- **Insertar.** Marcadores y tablas de datos listas para poner en el Word donde está el cursor (sección 3.3.3).
- **Versiones.** Lista las versiones del proyecto (sección 2.2), permite guardar una con nota, ver qué cambió (el Word se compara por su texto) y restaurarla.
- **Compilar.** Genera los archivos, guarda la versión válida y deja a mano «Copiar el proceso APEX» y «Abrir la carpeta».
- **Proyecto.** Muestra el código del reporte y permite escribir o cambiar la descripción. Mientras escribe, muestra cómo quedará el nombre de la carpeta, y «Cambiar el nombre» la renombra. La página la toma de los Page Items: si cambia la página en la ventana clásica, vuelva aquí y pulse «Cambiar el nombre» para actualizarla. Si el Word del proyecto está abierto, se cierra antes de renombrar y se vuelve a abrir al terminar. Si tiene cambios sin guardar, pregunta si guardarlos o descartarlos.

**Avisos antes de perder o saltarse cambios.** La ventana valida y compila lo que está **guardado** en disco. Por eso:

| Situación | Aviso |
|---|---|
| Cerrar la ventana con un SQL sin guardar | Guardar el SQL, cerrar sin guardar (se pierde) o cancelar |
| Cerrar la ventana con el Word del proyecto sin guardar | Guardar el Word y cerrar, cerrar sin guardarlo (el Word sigue abierto con sus cambios) o cancelar |
| Compilar con el Word sin guardar | Guardar el Word y compilar, compilar lo último guardado o cancelar |
| Restaurar una versión o renombrar la carpeta con el Word abierto | Se cierra el Word (guardándolo o descartando sus cambios, a elección) y se vuelve a abrir al terminar |

Page Items, esquemas y DB links de tablas y funciones, y los archivos temporales se administran todavía en la **ventana clásica**, que se abre desde la ventana de trabajo («Abrir la ventana clásica»).

#### 3.3.1 Revisión del SQL

Como en un editor de SQL, la ventana revisa el SQL mientras se escribe, sin conectarse a ninguna base: subraya en rojo el lugar exacto del error, marca el número de línea y explica el problema en la lista de abajo, con una sugerencia. Al guardar, la pestaña **Problemas** muestra la revisión de todos los SQL del proyecto («Revisión del SQL»); un clic lleva al lugar del error.

Revisa la **sintaxis** con la gramática de Oracle (consultas y PL/SQL de las fórmulas):

| Error | Ejemplo | Lo que dice |
|---|---|---|
| Palabra mal escrita | `selec`, `frmo`, `wher`, `order byy`, `inot` | ¿Quiso decir SELECT / FROM / WHERE / BY / INTO? |
| Falta o sobra una coma | `total decode(…)`, `tipo,` antes de `FROM` | ¿Falta una coma…? / Coma de más antes de FROM |
| Paréntesis | `nvl(sum(x, 0)`, `0))` | Este paréntesis no se cierra / Paréntesis de más |
| Comilla sin cerrar | `'Otro)` | Comilla sin cerrar |
| Palabra repetida o incompleta | `and and`, `group a.cod` | «AND» está repetido / Falta BY |
| DB link en una columna | `C.COD_ADM@DL_11G (+)` | El @DBLINK va después de la tabla en el FROM |

Y la **coherencia con el reporte**:

- Una columna que el Word usa y el SELECT no devuelve («El Word usa ALUMNO.NOMBRE, pero la consulta no devuelve una columna NOMBRE»).
- En proyectos migrados, columnas que faltan o que se movieron de lugar: el reporte toma las columnas por su posición, así que las nuevas van al final.
- En proyectos no migrados, un ORDER BY que no junta las filas de los grupos del Word.

La revisión es una ayuda: nunca impide compilar y no cambia los archivos generados. No sabe si una tabla o columna existe en la base: eso lo dice Oracle al instalar el package. Desde la línea de comandos: `revisar-sql --project <carpeta>`. Usa sqlfluff (se instala con «Abrir compilador.bat», sin red si las dependencias están en `vendor\wheels`); sin él, solo se revisa la coherencia con el Word.

#### 3.3.2 Vista previa

La pestaña **Vista previa** dibuja las hojas del reporte con datos de ejemplo, sin base de datos: márgenes, encabezado y pie de página, tablas de datos con sus títulos de grupo, cierres y totales, columnas laterales, bordes, imágenes y saltos de página, con «Pág. N de M». Se rehace sola cada vez que la validación termina bien (al guardar el Word o un SQL). Si la última validación tiene errores, sigue mostrando la última correcta y lo avisa.

Tres juegos de datos ficticios:

| Datos | Qué muestra | Para qué sirve |
|---|---|---|
| **Normal** | Pocas filas, textos cortos, grupos de pocas filas | Ver el diseño como se espera |
| **Estrés** | 60 filas, textos largos (Lorem Ipsum), números de miles de millones y valores vacíos | Ver qué se corta, qué se desborda y cuántas páginas salen |
| **Extremo** | 200 filas, palabras sin espacios que no se pueden partir, números con todos los dígitos y grupos de una sola fila | Ultra compresión: el peor caso posible para columnas angostas y saltos de página |

Lo que no cabe en el espacio de la hoja (por ejemplo, una fila más alta que la página) se enmarca en rojo y se cuenta arriba («2 bloques no caben»). «Abrir en grande» abre la vista previa en otra ventana, a la izquierda, que también se actualiza sola.

Es una aproximación: los datos son inventados, las condiciones y fórmulas PL/SQL no se evalúan y el tipo de letra es parecido pero no igual al del PDF. La paginación definitiva se comprueba en APEX. Desde la línea de comandos: `studio-preview --project <.report.json> --output <archivo.html> [--modo normal|estres|extremo]`.

#### 3.3.3 Trabajar en el Word desde la ventana

La ventana se comunica con el Word abierto en el mismo equipo (por COM de Windows, sin red). Si el Word del proyecto no está abierto, lo abre. Solo guarda el Word cuando usted lo elige en un aviso (al cerrar, compilar, restaurar o renombrar); lo normal es guardarlo con Ctrl+S, y la ventana vuelve a validar sola.

- **Ir al lugar en Word.** En cada problema del Word, selecciona el párrafo o la celda donde está y trae Word al frente. Se ubica por tabla, fila y celda, o por el texto del párrafo (si el texto se repite, por su posición). Si el Word tiene cambios sin guardar que movieron ese lugar, guárdelo y vuelva a intentarlo.
- **Pestaña Insertar.** Elija arriba la consulta, la columna y, si corresponde, el formato (`999,990.00`, `DD/MM/YYYY`). Cada marcador de la lista se muestra ya armado (`{{SUM:CAJA.TOTAL|999,990.00}}`) y «Insertar» lo escribe en el Word donde está el cursor; «Copiar» lo deja en el portapapeles. Los marcadores que se completan a mano (anchos de columnas laterales, condiciones de `ROW_IF`) se insertan con su ejemplo.
- **Tabla de datos lista para usar.** Inserta una tabla de la consulta elegida, con la fila de títulos, la fila de detalle con un `{{COLUMN:…}}` por columna, y opcionalmente el título de grupo (`{{GROUP:…}}`) y una fila de totales con `{{SUM:…}}` de los importes. Se ajusta al ancho de la hoja. Ponga el cursor en un párrafo vacío fuera de otras tablas; después ajuste títulos, anchos y formato como en cualquier tabla de Word.

Las columnas de cada consulta salen de su SELECT, según la última validación correcta. Requiere pywin32, que se instala con «Abrir compilador.bat» (sin red si las dependencias están en `vendor\wheels`).

#### Versión base del SQL migrado

Al crear un proyecto desde Oracle Reports, el SQL migrado (consultas y fórmulas) se guarda también como **versión base** en `proyectos\<nombre>\.versiones\base\`. Es una copia permanente: no cuenta entre las 3 versiones, no se borra y no se reemplaza, ni siquiera al volver a cargar el Word. Sobre ella se graban las modificaciones del SQL, y en cualquier momento se puede:

- **Comparar con la base** un archivo, o ver todos los SQL que cambiaron desde la migración.
- **Volver a la base** un archivo, o todo el SQL. Antes se guarda una versión del proyecto, así que también esto se puede deshacer. Un ajuste de fórmula hecho después (por ejemplo, al cambiar esquemas o DB links) se quita y vuelve a usarse la función del .rdf. Las consultas agregadas después de la migración no se tocan.

En proyectos migrados antes de existir la versión base, la base se reconstruye sola desde el modelo de Reports guardado en el proyecto (`generado\<nombre>.reports.xml`): es el código tal como lo deja la migración, no el SQL ya editado. Desde la línea de comandos: `versiones --project <carpeta>` (la lista y, si falta, la reconstruye), `--comparar base` y `--restaurar base`.

### 3.4 Qué ofrece la ventana clásica

La creación desde Word/RDF, la actualización del Word, la validación y la compilación se ejecutan en segundo plano. La ventana muestra la operación y los segundos transcurridos; puede moverla o minimizarla mientras espera. Los controles se desactivan hasta recibir el resultado para impedir operaciones simultáneas sobre el mismo proyecto. Si la conversión de Oracle Reports falla o excede su límite, aparece el diagnóstico y los controles vuelven a habilitarse.

Al guardar con «Actualizar Word» o aplicar cambios de Page Items, esquemas y DB links de tablas o funciones (incluida la restauración desde RDF), el programa recompila automáticamente el proyecto. Respeta el modo estricto y la carpeta de salida elegida para ese proyecto; muestra el resultado y actualiza «Copiar código APEX». Si hay errores, muestra los diagnósticos y no genera una salida nueva. Esto actualiza los archivos locales: después debe ejecutar el package actualizado y pegar el proceso donde corresponda en APEX. El botón Compilar sigue disponible para cambios realizados directamente en los archivos fuera del programa.

| Botón | Resultado |
|---|---|
| Nuevo proyecto desde DOCX… | Copia el Word a proyectos\<nombre>\ y crea **automáticamente** en generado\ el <nombre>.report.json y el <nombre>.sql, con un filtro opcional por columna. Cada filtro se enlaza a un Page Item PXX_<ALIAS> (o P42_<ALIAS> si indica el número de página) y cada {{FIELD:NOMBRE}} a PXX_<NOMBRE>. Si la carpeta ya existe, pide confirmación y guarda antes una versión del proyecto (sección 2.2). |
| Nuevo proyecto desde RDF… | Lee directamente el `.rdf` o `.xml`, crea un Word inicial con orientación, consultas, grupos y totales inferidos, coloca los marcadores `COLUMN`, `SUM`, `FIELD` y `GROUP`, copia el SQL real y deja seleccionado el nuevo proyecto. El Word usa el estilo compacto de los reportes operativos: Arial, encabezado institucional, tablas grises y A4 vertical u horizontal según el RDF. No reemplaza proyectos existentes. |
| Actualizar Word… | Reemplaza **solo** la plantilla Word del proyecto seleccionado (antes guarda una versión del proyecto) y conserva todo lo ajustado: Page Items, título, constantes, los q_*.sql con el esquema/DB link de sus tablas y las fórmulas corregidas. Si el Word nuevo usa datos que el proyecto no tenía, agrega la consulta (con su SQL de Oracle Reports y el mismo esquema/DB link que ya usan esas tablas), los Page Items de la misma página y las constantes; si tiene errores, no cambia nada. Al terminar, recompila automáticamente. Úselo en vez de «Nuevo proyecto desde DOCX» cuando el proyecto ya existe. |
| Validar | Revisa DOCX, SQL y proyecto sin escribir archivos y, si es válido, muestra los mismos pasos de APEX que Compilar y activa «Copiar código APEX». Si hay errores (por ejemplo de DB link o entre la plantilla y el .rdf), Validar y Compilar muestran **solo** los errores, en negrita, cada uno con su ubicación y su solución. |
| Compilar | Genera **automáticamente** apex_process.sql en proyectos\<nombre>\ y template.json y validation.json en generado\, y muestra qué subir a APEX y dónde: el package, la tabla de Page Items con su tipo sugerido, el botón, el proceso y la ruta exacta de apex_process.sql. |
| Administrar items, tablas y funciones… | Ventana con tres pestañas. **Page Items**: muestra los items del proyecto y su uso; modo «Todos en una página» (escriba el número, por ejemplo 40, y todos los P30_… o PXX_… pasan a P40_…, con vista previa; los de la página 0 no cambian) o modo «Avanzado: uno por uno» (un campo por item). En avanzado también indica los valores iniciales del RDF y los predeterminados del proyecto. **Tablas (FROM)**: lista cada tabla de los FROM/JOIN de las consultas y de las fórmulas de Oracle Reports, cómo está escrita y dónde se usa. Escriba arriba el esquema y el DB link (por ejemplo BDATOS y DL_11G) y pulse «Aplicar» en cada tabla que lo necesite, o «Aplicar a todas»; «Quitar» la deja sin esquema ni DB link. **Funciones**: lista las funciones externas de las consultas y las fórmulas, su forma actual y dónde se usan. Puede aplicar esquema y DB link a una selección o a todas, o restaurar la llamada original del RDF. Las consultas se corrigen en generado\q_*.sql y las fórmulas en generado\codigo_reports\<fórmula>.sql; el RDF no cambia. Al aplicar o restaurar, recompila automáticamente; después vuelva a ejecutar el package en la base. |

| Copiar código APEX | Copia al portapapeles el bloque PL/SQL del proceso (el contenido de apex_process.sql), tras Validar o Compilar, y abre la ventana «Dónde pegar el código APEX»: qué debe estar instalado antes, los Page Items, dónde se pega el proceso, cómo probar y qué hacer si falla. Desde esa ventana, el botón «Instrucciones APEX detalladas» abre la guía completa según el modo (simple o layout): dónde se ejecuta cada SQL (SQL Scripts, SQL Developer con F5, SQL*Plus/SQLcl; nunca SQL Commands), qué se instala una sola vez y qué en cada compilación, la Page Global (página 0), cada Page Item con su tipo, el botón, el proceso y las pruebas. |
| Abrir carpeta de salida | Abre proyectos\<nombre>\, donde está apex_process.sql. |

En **Funciones** se muestran llamadas externas tanto de `generado/q_*.sql` como de las fórmulas de Reports. Por ejemplo, `SF_FSRYC_LIQUIDEZ_REM(:cod) LIQ_DISP` de `Q_DATOS` puede convertirse en `BDATOS.SF_FSRYC_LIQUIDEZ_REM@DL_11G(:cod) LIQ_DISP`; el alias y el resto del SELECT se conservan. «Quitar cambios (RDF)» restaura la referencia original de cada función seleccionada desde el Modelo de Datos importado. Conserva el resto del SQL editado y guarda antes una versión del proyecto. Si la cantidad de llamadas cambió o el RDF tiene varias formas originales distintas, no escribe nada y explica por qué. «Eliminar solo DB link» conserva cualquier prefijo existente: `PAQUETE.FUNCION@DL_11G` vuelve a `PAQUETE.FUNCION`. Para eliminar también el esquema, seleccione explícitamente **Esquema** o **Paquete** y pulse «Eliminar esquema y DB link». La opción automática nunca elimina un prefijo. Para añadir un DB link a `BDATOS.FUNCION` o `PAQUETE.FUNCION`, deje Esquema vacío; el prefijo se conserva. La sintaxis resultante debe verificarse con Oracle y permisos `EXECUTE` sobre la función remota.

Una llamada sin prefijo como `SACA_NOMBRE@DL_11G` pasa a `SACA_NOMBRE` al eliminar el DB link; Oracle la buscará localmente y puede exigir que exista allí o tenga un sinónimo. La restauración desde RDF también quita el DB link si este no estaba en el original. «Aplicar a todas» con Esquema y DB link vacíos no borra orígenes: use un botón «Eliminar» o «Quitar cambios (RDF)» sobre las funciones seleccionadas.

**Control de DB link al compilar.** Si alguna tabla o función del package usa un DB link, el compilador exige que todas las demás tablas y funciones externas también lo tengan. Revisa el SQL de cada consulta y el código convertido de cada fórmula (también las tablas dentro de `SRW.DO_SQL`). Cada objeto sin DB link da `LAYOUT-DBLINK-001` (tabla) o `LAYOUT-DBLINK-002` (función), con su nombre, el DB link esperado y el archivo o la fórmula donde aparece. Corríjalo en esta ventana. Si el objeto existe a propósito en el esquema local de APEX (o tiene un sinónimo local), declárelo en el `.report.json`: `"local_objects": ["APEX_COLLECTIONS", "SACA_NOMBRE"]`. Los objetos de Oracle y APEX (`APEX_*`, `DBMS_*`, `UTL_*`, `SYS`, `ALL_*`, `USER_*`…) nunca se exigen. `SRW.DO_SQL`, `SRW.REFERENCE` y el resto del paquete SRW de Reports no llevan DB link: la ventana ya no se lo agrega, y si aparece escrito a mano da `LAYOUT-DBLINK-003`.

Los filtros PL/SQL simples de grupo del RDF con forma `TRUNC(:FORMULA) > 0` y los marcos repetitivos condicionados a un total de grupo `:CS_TOTAL > 0` se trasladan al layout del PDF. En PSR308W_1I esto excluye préstamos sin saldo de Q_LINEA y Q_4 y oculta la planilla completa cuando su saldo agrupado no es positivo. Los resúmenes `CS_` que vuelven a recorrer esas consultas aplican también el filtro por préstamo: `CF_TOTAL_LINEA2`, que suma `CS_SAL_CAP_ACT_1` y `CS_SAL_CAP_ACT11`, ya no incorpora préstamos excluidos. La vista previa no aplica esas reglas: los datos ficticios no ejecutan fórmulas PL/SQL, por lo que la decisión final de visibilidad se comprueba al instalar `rpt_layout` y el package regenerado en Oracle.

Al cargar el Word, validar y compilar, el resultado empieza siempre con el bloque «PÁGINA APEX Y PAGE ITEMS»: recuerda la página APEX elegida (o XX si aún no tiene número) y lista los Page Items que deben existir en APEX, con su tipo y el bind o filtro al que alimentan.

En proyectos importados desde RDF, un `initialValue` literal convierte el argumento correspondiente del package en opcional. `apex_process.sql` mantiene el Page Item activo y añade `-- comentable. Valor default: ...` junto a la línea. Si Informática decide comentarla, la llamada nombrada omite ese argumento y el package usa el valor del RDF; los demás argumentos no cambian. No se convierten sustituciones dinámicas de Reports como `&date` en valores fijos.

Ejemplo de lo que genera automáticamente en `generado\entidades.sql` para `entidades.docx` con página 42 (extracto comentado; los comentarios `--` son válidos en SQL):

```
-- entidades.sql generado: reemplace tabla_origen y t."ALIAS" por los objetos reales
select t."VDNI" as "VDNI",                 -- una línea por {{COLUMN:...}} del Word
       t."VNOM" as "VNOM",
       ...
  from tabla_origen t
 where (:F_VDNI is null or t."VDNI" = :F_VDNI)   -- filtro opcional por columna
   and (:F_VNOM is null or t."VNOM" = :F_VNOM)   -- borre los que no necesite
   ...
```

El esqueleto es un punto de partida: reemplace `XX` por el número real de página, la tabla `tabla_origen` y las columnas por las reales, y elimine los filtros que no necesite (y su entrada en `bindings`).

## 4. Crear la plantilla Word

### 4.1 Estructura obligatoria

La plantilla usa papel A4, una sola sección y exactamente una tabla principal de 1 a 50 columnas. Debe contener:

1. Un párrafo previo a la tabla con `{{REPORT_TITLE}}` exactamente una vez.
2. Una tabla de dos filas.
3. Un pie de página real de Word, opcional pero recomendado.

El primer párrafo no se convierte en contenido exclusivo de la primera página: se compila como el encabezado de página nativo de `APEX_DATA_EXPORT` y puede repetirse en todas las páginas del PDF.

La tabla se construye así:

| Fila | Contenido | Ejemplo |
|---|---|---|
| 1 | Etiquetas literales que verá el usuario | DNI, Nombre completo, Departamento |
| 2 | Un marcador de columna por celda | {{COLUMN:VDNI}}, {{COLUMN:VNOM}}, {{COLUMN:DEPARTAMENTO}} |

La fila 2 es un prototipo técnico: no aparece como una fila del PDF. Su orden establece el orden contractual de las columnas.

### 4.2 Marcadores admitidos

| Marcador | Dónde se escribe | Uso |
|---|---|---|
| {{REPORT_TITLE}} | Párrafo previo a la tabla (obligatorio, una vez) | Título recibido por el proceso APEX (title del proyecto) |
| {{FIELD:NOMBRE}} | Párrafo de título o pie de página | Campo escalar declarado en fields |
| {{COLUMN:ALIAS}} | Fila 2 de la tabla, uno por celda | Columna tabular; ALIAS debe coincidir con el alias SQL |
| {{APP_USER}} | Párrafo de título o pie de página | Usuario actual de APEX |
| {{GENERATED_AT}} | Párrafo de título o pie de página | Fecha y hora de generación |

Los identificadores se normalizan a mayúsculas y deben comenzar con una letra. No coloque SQL, fórmulas, condiciones, bucles ni código en un marcador.

Las plantillas de referencia de `templates/` y `proyectos/demo/entidades/entidades.docx` usan los cinco tipos a la vez. Así se ven en Word (los comentarios a la derecha no forman parte del documento):

```
{{REPORT_TITLE}}                  <- título; un salto de línea manual (Mayús+Intro)...
Unidad: {{FIELD:UNIDAD}}          <- ...mantiene un único párrafo con un campo escalar

| DNI             | Nombre completo  | Departamento            |   <- fila 1: texto literal
| {{COLUMN:VDNI}} | {{COLUMN:VNOM}}  | {{COLUMN:DEPARTAMENTO}} |   <- fila 2: alias SQL

Pie de página de Word:
Usuario: {{APP_USER}} | Fecha: {{GENERATED_AT}}                   <- integrados, sin fields
```

Y así se resuelven al descargar el PDF:

```
Relación de entidades                       <- valor de "title" del .report.json
Unidad: Oficina de Informática              <- fields: UNIDAD, origen CONSTANT

| DNI      | Nombre completo   | Departamento |
| 40123456 | ANA PÉREZ RUIZ    | LIMA         |   <- una fila por registro del SELECT
| ...      | ...               | ...          |

Usuario: JPEREZ | Fecha: 01/10/2026 10:15    <- usuario APEX y fecha de generación
```

Escriba `{{REPORT_TITLE}}`, `{{FIELD:...}}`, `{{APP_USER}}` y `{{GENERATED_AT}}` en el **mismo párrafo** de título (separando líneas con Mayús+Intro) o en el pie. Un segundo párrafo antes de la tabla se rechaza.

### 4.3 Formato admitido

- Fuentes: Arial, Aptos, Calibri o Helvetica (se imprimen como Helvetica); Times New Roman, Cambria o Georgia (Times); Courier New o Consolas (Courier).
- Tamaño entre 6 y 24 puntos.
- Peso normal o negrita.
- Color de texto y fondo uniforme.
- Alineación izquierda, centrada o derecha.
- Bordes simples y uniformes.
- Orientación vertical u horizontal; también puede decidirse en APEX con `AUTO`.

El título se normaliza centrado y se repite como encabezado de página. El motor usa A4. El resultado no es una copia exacta de Word: Word solo expresa la intención visual y el PDF lo dibuja `APEX_DATA_EXPORT` con estilos uniformes por zona.

Todos estos estilos se extraen **automáticamente** del DOCX en cada compilación y quedan en la sección `styles` de `template.json`; no hay que copiarlos a mano a ningún JSON. Si se prefiere fijarlos sin abrir Word, se escriben en `style_overrides` del `.report.json`.

Los anchos de columna que dibuje en Word **no** se trasladan al reporte: son una ayuda visual. Defina los anchos en `column_widths` del proyecto (sección 6.4); una columna sin entrada recibe `WEIGHT` 1.

Las etiquetas de la fila 1 admiten hasta 255 bytes (unas 127 letras acentuadas) y el encabezado y el pie hasta 4000 bytes.

### 4.4 Elementos no admitidos

No use imágenes, macros, `.docm`, cuadros de texto, WordArt, formas, gráficos, tablas anidadas, celdas combinadas, varias tablas, varias secciones, campos Word, hipervínculos externos, controles ActiveX, comentarios, notas al pie, control de cambios (también los cambios de formato), texto oculto, etiquetas inteligentes ni controles de contenido. El compilador los rechaza para evitar resultados ambiguos y reducir riesgos.

Si Word inserta un espacio de no separación dentro de un marcador (`{{ APP_USER}}` escrito con Ctrl+Mayús+Espacio), el marcador se rechaza: borre ese espacio y escriba el marcador sin espacios.

## 5. Escribir la consulta SQL

Cada reporte usa un archivo SQL con una sola consulta `SELECT` o `WITH ... SELECT`. Los aliases seleccionados deben coincidir con los marcadores `COLUMN` de Word. «Nuevo proyecto desde DOCX» crea un esqueleto automáticamente; luego se edita a mano.

```
-- Reporte ENTIDADES: un alias por cada {{COLUMN:...}} de la plantilla
select e.vdni          as vdni,           -- {{COLUMN:VDNI}}
       e.vnom          as vnom,           -- {{COLUMN:VNOM}}
       d.descripcion   as departamento    -- {{COLUMN:DEPARTAMENTO}}: texto, no el ID
  from entidad e
  left join mae_departamento d
    on d.id = e.departamento_id
 where (:DNI is null or e.vdni = :DNI)    -- filtro opcional: vacío = sin filtro
   and (:DEPARTAMENTO_ID is null
        or e.departamento_id = :DEPARTAMENTO_ID)
 order by e.vnom
```

Los valores variables siempre usan binds (`:DNI`, `:DEPARTAMENTO_ID`). Nunca concatene el contenido de un Page Item dentro del texto SQL.

Reglas adicionales que el compilador comprueba:

- puede empezar con comentarios (`/* ... */` o `-- ...`) seguidos de saltos de línea;
- no use la sintaxis de sustitución `&P42_ITEM.`: es error fuera de literales. Dentro de un literal o comentario solo genera una advertencia, porque el código generado la conserva como texto y APEX no la sustituye. Use `:BIND` y su mapping;
- no use `SELECT ... INTO`, `FOR UPDATE`, punto y coma ni la barra `/` de SQL*Plus;
- no use como bind un nombre reservado de APEX (`:APP_USER`, `:APP_ID`, `:REQUEST`…). Para imprimir el usuario use `{{APP_USER}}`.

### 5.1 LOV: imprimir el display value

El paquete no intenta leer la configuración interna de un LOV de la página. La consulta debe devolver explícitamente el texto que se imprimirá:

```
select e.departamento_id,                   -- return value: sirve para filtrar
       d.descripcion as departamento        -- display value: es lo que se imprime
  from entidad e
  join mae_departamento d
    on d.id = e.departamento_id
```

La plantilla usa `{{COLUMN:DEPARTAMENTO}}`; el ID puede seguir usándose como bind o para lógica interna, pero no tiene que formar parte de la plantilla.

## 6. El archivo de proyecto

El archivo `nombre.report.json` relaciona el DOCX y el SQL. Se crea **automáticamente** con «Nuevo proyecto desde DOCX» a partir de los marcadores de la plantilla y luego puede editarse directamente con cualquier editor de texto. Vive en `proyectos\<nombre>\generado\`; sus rutas son relativas a ese archivo y deben permanecer dentro de `proyectos\<nombre>\`.

Versión comentada del ejemplo `proyectos/demo/entidades/generado/entidades.report.json`. JSON **no admite comentarios**: las líneas `//` son solo explicativas y deben eliminarse si copia este texto; el archivo real, sin comentarios, está en esa carpeta.

```
{
  "schema": "corporate-report-project/1.0",   // fijo
  "report_id": "ENTIDADES",                   // identificador; nombra el botón DOWNLOAD_ENTIDADES
  "template": "../entidades.docx",            // plantilla Word, relativa a este archivo
  "query_file": "entidades.sql",              // consulta, relativa a este archivo
  "title": "Relación de entidades",           // reemplaza {{REPORT_TITLE}}
  "file_name": "reporte_entidades",           // nombre del archivo descargado (sin extensión)
  "orientation": "LANDSCAPE",                 // AUTO, PORTRAIT o LANDSCAPE; si falta, la del Word
  "format_item": "P0_REPORT_FORMAT",          // opcional: el usuario elige PDF o XLSX
  "orientation_item": "P0_REPORT_ORIENTATION",// opcional: el usuario elige la orientación
  "bindings": [                               // un mapping por cada :BIND del SQL
    {"bind":"DNI", "item":"P42_DNI", "type":"VARCHAR2", "required":false},
    {"bind":"DEPARTAMENTO_ID", "item":"P42_DEPARTAMENTO_ID", "type":"NUMBER", "required":false}
  ],
  "fields": [                                 // un objeto por cada {{FIELD:...}} del Word
    {"name":"UNIDAD", "source":"CONSTANT", "value":"Oficina de Informática"}
  ],
  "excluded_columns": [],                     // aliases que no deben imprimirse
  "column_widths": [                          // anchos por alias; el resto recibe WEIGHT 1
    {"column":"VDNI", "mode":"FIXED_PERCENT", "value":14},
    {"column":"VNOM", "mode":"WEIGHT", "value":2},
    {"column":"DEPARTAMENTO", "mode":"AUTO"}
  ]
}
```

`format_item` y `orientation_item` son opcionales. Si los declara, el usuario podrá elegir formato u orientación en la página (sección 9); si los omite, el reporte usa PDF y la orientación compilada. Sin `orientation`, se usa la orientación de la página Word; declare `"AUTO"` para que APEX elija vertical hasta tres columnas y horizontal con cuatro o más.

`style_overrides` permite ajustar estilos sin editar el Word; sus zonas y claves están en el contrato técnico (sección 7.1). Por ejemplo, para que el cuerpo de la tabla use 9 pt y el encabezado de tabla un fondo azul, sin tocar el DOCX:

```
"style_overrides": {
  "table_body":   {"font_size": 9},                 // prevalece sobre el tamaño del Word
  "table_header": {"background_color": "#283848"}   // color en formato #RRGGBB
}
```

Límites que el compilador valida antes de generar PL/SQL:

- `title`: máximo 255 bytes UTF-8;
- `file_name`: máximo 180 caracteres y solo letras, números, `_` o `-`;
- constantes y máscaras de formato: máximo 4000 bytes UTF-8;
- nombres de Page Items: máximo 128 caracteres en total.

### 6.1 Bindings

Cada bind detectado en SQL debe tener exactamente un mapping en `bindings`.

| Propiedad | Significado |
|---|---|
| bind | Nombre sin dos puntos, por ejemplo FECHA_DESDE |
| item | Page Item, por ejemplo P42_FECHA_DESDE |
| type | VARCHAR2, NUMBER, DATE o TIMESTAMP |
| required | Si true, un valor vacío detiene el reporte |
| format_mask | Obligatorio para DATE y TIMESTAMP, por ejemplo DD/MM/YYYY |

Los nombres de Page Items deben usar el patrón `P<número>_NOMBRE`, con letras, números y guion bajo después del prefijo. No use `$` ni `#` en Page Items del proyecto.

No existe límite de filas: el reporte exporta todas las filas que devuelve la consulta. El volumen se controla con los filtros, que Informática revisa antes de publicar el reporte. Antes de publicar, pruebe el reporte con los filtros vacíos para conocer el volumen máximo real.

Ejemplo de fecha (comentado):

```
{
  "bind": "FECHA_DESDE",          // en el SQL: e.fecha_registro >= :FECHA_DESDE
  "item": "P42_FECHA_DESDE",      // Date Picker de la página 42
  "type": "DATE",                 // se convierte con TO_DATE antes de ejecutar
  "format_mask": "DD/MM/YYYY",    // la misma máscara que el Date Picker
  "required": false               // vacío = sin filtro; true = error si está vacío
}
```

### 6.2 Campos escalares

Un `{{FIELD:NOMBRE}}` requiere una entrada en `fields`. «Nuevo proyecto desde DOCX» la crea automáticamente con origen `ITEM`; se cambia a mano si el valor debe venir de otro origen. Los orígenes son `ITEM`, `CONTEXT`, `SYSTEM` y `CONSTANT`:

```
[
  // {{FIELD:SOLICITANTE}} <- valor del Page Item P42_SOLICITANTE
  {"name":"SOLICITANTE", "source":"ITEM", "item":"P42_SOLICITANTE", "type":"VARCHAR2"},
  // {{FIELD:UNIDAD}} <- texto fijo
  {"name":"UNIDAD", "source":"CONSTANT", "value":"Oficina de Informática"},
  // {{FIELD:APLICACION}} <- contexto APEX: APP_USER, APP_ID o APP_PAGE_ID
  {"name":"APLICACION", "source":"CONTEXT", "key":"APP_ID"},
  // {{FIELD:EMITIDO}} <- fecha de generación con un formato propio
  {"name":"EMITIDO", "source":"SYSTEM", "key":"GENERATED_AT", "format":"DD/MM/YYYY"}
]
```

Cada nombre declarado debe aparecer en la plantilla y viceversa: un `{{FIELD:...}}` sin entrada (`TOKEN-020`) o una entrada que el Word no usa (`TOKEN-021`) detienen la validación. No declare `APP_USER` ni `GENERATED_AT`: son campos incorporados.

### 6.3 Excluir columnas

Para impedir que una columna técnica se imprima, use aliases, no posiciones:

```
"excluded_columns": ["PROCESSES", "ID_INTERNO"]   // siguen en el SELECT, no en el PDF
```

No se pueden excluir todas las columnas. Una exclusión no sustituye el control de acceso: el SQL no debe seleccionar datos sensibles innecesarios.

### 6.4 Definir anchos

| Modo | Comportamiento |
|---|---|
| FIXED_PERCENT | Solicita un porcentaje del ancho imprimible |
| WEIGHT | Reparte el espacio restante proporcionalmente |
| AUTO | Omite el ancho y delega el ajuste al motor de APEX |

Solo puede existir una columna `AUTO`, en cualquier posición. Una columna sin configuración se comporta como `WEIGHT` de valor 1. `WEIGHT` admite valores mayores que 0 y hasta 1000. `AUTO` es una sugerencia al renderizador, no una garantía matemática.

```
"column_widths": [
  {"column":"VDNI", "mode":"FIXED_PERCENT", "value":12},  // 12 % del ancho útil
  {"column":"VNOM", "mode":"WEIGHT", "value":2},          // doble que una columna WEIGHT 1
  {"column":"VDIREC_ACTUAL", "mode":"AUTO"}               // APEX ajusta esta columna
]                                                         // las demás: WEIGHT 1
```

## 7. Validar y compilar

```flujo
# Figura 3. Validación y compilación
Compilador | Leer DOCX, SQL y .report.json | el DOCX se inspecciona antes de abrirlo
Compilador | Validar plantilla, SQL y proyecto | marcadores, aliases, binds, campos, estilos y límites
? Compilador | ¿Validación sin errores? | No: se informan con su código, no se escribe nada y la última salida válida queda intacta
Compilador | Generar en una carpeta temporal | template.json, validation.json y apex_process.sql
Compilador | Publicar | apex_process.sql en proyectos\<nombre>\; template.json y validation.json en generado\; solo esos tres archivos se reemplazan
```

La interfaz gráfica hace todo esto con los botones. Desde la línea de comandos:

```
# Cargar el Word en proyectos\P42 - ventas - Ventas del mes\ (desde cualquier carpeta)
apex-report-compiler new --docx C:\Descargas\ventas.docx --page 42 --descripcion "Ventas del mes"

# Volver a cargarlo con el mismo nombre: --replace guarda antes una versión en .versiones\
apex-report-compiler new --docx C:\Descargas\ventas.docx --page 42 --replace
```

Valide, sin escribir artefactos:

```
# Solo revisa; útil después de cada cambio en Word, SQL o proyecto
apex-report-compiler validate `
  --project ".\proyectos\P42 - ventas - Ventas del mes\generado\ventas.report.json"
```

Compile cuando la validación sea correcta:

```
# Sin --output: apex_process.sql va a la carpeta del reporte y el resto a generado\
apex-report-compiler compile `
  --project ".\proyectos\P42 - ventas - Ventas del mes\generado\ventas.report.json"
```

Otras opciones:

```
# Acepta aproximaciones documentadas (p. ej. una fuente no reconocida) como advertencias
apex-report-compiler validate --compatible --project .\proyectos\ventas\generado\ventas.report.json

# Diagnósticos en JSON, para scripts o integración continua
apex-report-compiler validate --json --project .\proyectos\ventas\generado\ventas.report.json

# Enviar los tres archivos a otra carpeta (por ejemplo, para comparar versiones)
apex-report-compiler compile --project .\proyectos\ventas\generado\ventas.report.json --output .\build\ventas
```

El modo predeterminado es estricto. `--compatible` admite únicamente aproximaciones documentadas y las informa como advertencias.

La compilación genera automáticamente:

| Archivo | Uso |
|---|---|
| generado\template.json | Interpretación canónica y auditable de la plantilla |
| generado\validation.json | Diagnósticos reproducibles |
| apex_process.sql | Proceso PL/SQL listo para revisar y copiar en APEX (junto al DOCX) |

Estos tres archivos se regeneran en cada compilación a partir del DOCX, el SQL y el proyecto; los demás archivos de la carpeta no se tocan. Si una compilación falla, se conserva intacta la última salida válida. Con `--output`, la carpeta indicada no puede sobrescribir el `.sql` ni el `.report.json` (`IO-003`).

## 8. Instalar el paquete común

La instalación se realiza una sola vez por esquema de aplicación. Desde SQLcl o SQL*Plus:

```
-- Conectado como el parsing schema, desde la raíz del proyecto
@sql/modo_simple/install.sql
```

Desde SQL Workshop cargue y ejecute `sql/modo_simple/pkg_corporate_reports.sql`, y compruebe:

```
-- No debe devolver filas
select type, line, position, text
  from user_errors
 where name = 'PKG_CORPORATE_REPORTS'
 order by sequence;
```

Tanto el package como su body deben figurar como `VALID`. No conceda `EXECUTE` a `PUBLIC` y mantenga `AUTHID CURRENT_USER`.

## 9. Integrar en una página APEX

Solo dos cosas llegan a APEX: `sql/modo_simple/pkg_corporate_reports.sql` (una vez por esquema, sección 8) y el contenido de `apex_process.sql` (una vez por reporte). El DOCX, el `.report.json`, el `.sql` fuente, `template.json` y `validation.json` se quedan en el repositorio. La interfaz gráfica muestra esta misma receta con los nombres reales del reporte al compilar.

```flujo
# Figura 4. Qué ocurre cuando el usuario pulsa Descargar
Usuario final | Completa los filtros y pulsa Descargar | botón con Action: Submit Page
APEX | Envía la página completa | los Page Items pasan al estado de sesión
? APEX | ¿Se pulsó el botón de descarga? | No: el proceso no se ejecuta (Server-side Condition)
APEX | Ejecuta el proceso de Processing | el bloque pegado desde apex_process.sql
PKG_CORPORATE_REPORTS | DOWNLOAD_QUERY lee y convierte los Page Items | binds tipados con APEX_EXEC.ADD_PARAMETER
PKG_CORPORATE_REPORTS | Ejecuta el SQL y aplica columnas, estilos y anchos | sustituye {{REPORT_TITLE}}, {{FIELD:…}}, {{APP_USER}} y {{GENERATED_AT}}
APEX_DATA_EXPORT | Genera y envía el PDF o el XLSX | la página no se recarga; no se ejecutan branches
```

### 9.1 Page Items

| Item | Dónde | Tipo recomendado | Valores |
|---|---|---|---|
| Cada bindings[].item (por ejemplo P42_DNI) | página del reporte | Text Field, Number Field o Select List (con LOV: el return value) | según el filtro |
| Item DATE/TIMESTAMP | página del reporte | Date Picker | misma máscara que format_mask |
| Cada fields[].item de origen ITEM | página del reporte | el que corresponda | texto para encabezado o pie |
| format_item (por ejemplo P0_REPORT_FORMAT) | página 0 (Global Page) | Select List o Radio Group | retorno exacto PDF o XLSX; por defecto PDF. El XLSX lleva solo títulos de columna y datos |
| orientation_item (por ejemplo P0_REPORT_ORIENTATION) | página 0 (Global Page) | Select List o Radio Group | retorno exacto AUTO, PORTRAIT o LANDSCAPE; si queda vacío se usa la orientación del proyecto o del DOCX |

Si la aplicación no tiene Global Page, créela (página 0) o quite `format_item` y `orientation_item` del proyecto y recompile. Active **Session State Protection** en los items de filtro cuando corresponda.

Ejemplo de LOV estática para `P0_REPORT_FORMAT` (Select List):

```
STATIC:PDF;PDF,Excel;XLSX
   ^ pares «display;return» separados por comas; el return debe ser exactamente PDF o XLSX
```

### 9.2 Botón y proceso

1. Cree un botón **Descargar** con *Action: Submit Page*. La descarga necesita un envío completo de la página; no use una Dynamic Action Ajax ni *Execute Server-side Code* para descargar.
2. En los atributos de la página, *Advanced > Reload on Submit*, elija **Always**. Con el valor predeterminado *Only for Success* el navegador espera una respuesta JSON y la descarga falla con un error de sintaxis.
3. Cree un proceso en *Processing*: *Type: Execute Code*, *Language: PL/SQL*.
4. En *PL/SQL Code* pegue el contenido completo de `apex_process.sql` (el bloque `declare … end;`), sin editarlo.
5. En *Server-side Condition* elija *When Button Pressed* = el botón de descarga.
   Si la página tiene varios botones de descarga, cree un proceso por reporte y seleccione en cada proceso únicamente su botón en *When Button Pressed*. Así, al enviar la página, se genera solo el reporte solicitado.
6. Asigne al botón y al proceso el mismo *Authorization Scheme* que protege la página.
7. Al enviar la página, los filtros pasan al estado de sesión antes del proceso; la descarga detiene el procesamiento de APEX, por lo que no se ejecutan branches posteriores.
8. Pruebe con un usuario real autorizado y con otro no autorizado.

Alternativa: un proceso *Before Header* en una página que reciba una request concreta, siempre que los filtros ya estén en el estado de sesión.

El código generado automáticamente llama a esta API (extracto comentado; el valor real de cada argumento es el que genera el compilador, por ejemplo `coalesce(:P0_REPORT_FORMAT, 'PDF')`):

```
pkg_corporate_reports.download_query(
    p_sql_query             => l_sql,                -- contenido del .sql
    p_columns_json          => l_columns_json,       -- {{COLUMN:...}} y etiquetas de la fila 1
    p_bindings_json         => l_bindings_json,      -- "bindings" del proyecto
    p_fields_json           => l_fields_json,        -- "fields" del proyecto
    p_style_json            => l_style_json,         -- estilos del Word + style_overrides
    p_header_template       => '{{REPORT_TITLE}}
Unidad: {{FIELD:UNIDAD}}',                          -- párrafo de título del Word
    p_footer_template       => 'Usuario: {{APP_USER}} | Fecha: {{GENERATED_AT}}',
    p_title                 => 'Relación de entidades',
    p_file_name             => 'reporte_entidades',
    p_format                => coalesce(:P0_REPORT_FORMAT, 'PDF'),
    p_orientation           => coalesce(:P0_REPORT_ORIENTATION, 'LANDSCAPE'), -- Page Item o valor compilado
    p_excluded_columns_json => l_excluded_columns,
    p_column_widths_json    => l_column_widths
);
```

El usuario se obtiene del contexto de APEX y el papel es siempre A4.

## 10. Pruebas obligatorias en APEX

Antes de producción pruebe:

- compilación del package sin errores;
- PDF y XLSX (el XLSX debe traer solo títulos de columna y datos, sin encabezado ni pie);
- consulta con cero, una y muchas filas;
- volumen grande con los filtros vacíos (todas las filas se exportan);
- filtros vacíos y requeridos;
- `VARCHAR2`, `NUMBER`, `DATE` y `TIMESTAMP`;
- orientación `AUTO`, `PORTRAIT` y `LANDSCAPE`;
- columnas fijas, ponderadas, automática y excluidas;
- LOV mostrando descripción, no ID;
- título, campos `{{FIELD:...}}`, usuario y fecha en encabezado y pie del PDF;
- permisos de un usuario autorizado y otro no autorizado.

## 11. Diagnóstico de problemas

```flujo
# Figura 5. La descarga no ocurre
? Página | ¿El botón usa Action: Submit Page? | No: cambiarlo; una Dynamic Action Ajax no puede descargar
? Página | ¿Reload on Submit está en Always? | No: cambiarlo; con Only for Success aparece «SyntaxError … JSON»
? Proceso | ¿Server-side Condition = When Button Pressed del botón correcto? | No: corregir la condición
? Proceso | ¿El usuario tiene la autorización del proceso? | No: revisar el Authorization Scheme
Diagnóstico | Revisar APEX Debug | el mensaje del package indica el bind, columna o límite afectado
```

| Síntoma | Causa probable | Acción |
|---|---|---|
| Falta un bind | El SQL contiene :NOMBRE sin mapping | Añadirlo a bindings |
| Page Item inválido | Nombre mal escrito o fuera del patrón | Usar P0_... o P<número>_... |
| El PDF imprime un ID de LOV | El SQL selecciona el return value | Hacer JOIN y devolver el display value |
| Columna inexistente | Alias Word y SQL no coinciden | Alinear COLUMN:ALIAS y SELECT ... AS alias |
| TOKEN-020 | {{FIELD:NOMBRE}} en el Word sin entrada en fields | Añadir la entrada en fields |
| TOKEN-021 | Entrada en fields que el Word ya no usa | Quitarla de fields |
| Fecha inválida | Valor de sesión no coincide con la máscara | Corregir format_mask o el formato del item |
| No se descarga | Flujo de página o estado de sesión incorrecto | Seguir la figura 5 |
| Tabla demasiado comprimida | Demasiadas columnas o pesos inadecuados | Excluir columnas, usar landscape o ajustar anchos |
| DOCX rechazado | Contiene estructura fuera del contrato | Simplificar usando una plantilla de ejemplo |
| SQL-006 con un comentario inicial | Hay un espacio no ASCII antes del SELECT | Reescribir el salto de línea o el espacio |
| SQL-013 | El SQL usa &ITEM. | Reemplazar por :BIND y su mapping |
| PROJECT-017 | Bind con nombre reservado de APEX | Renombrar el bind o usar {{APP_USER}} |
| IO-003 | La salida sobrescribiría el SQL o el proyecto | Elegir otra carpeta de salida |
| GUIDE-002 | Se volvió a cargar un DOCX con el mismo nombre sin confirmar | Confirmar en la ventana o usar --replace; antes se guarda una versión del proyecto |
| PROJECT-005 | Una ruta del .report.json sale de proyectos\<nombre>\ | Mantener la plantilla en ../<nombre>.docx y el SQL en generado\ |
| «SyntaxError … JSON» al descargar | Reload on Submit en Only for Success | Cambiarlo a Always en la página |
| TOKEN-005 | {{FIELD:APP_USER}} u otro nombre reservado | Escribir {{APP_USER}} sin FIELD: |
| TOKEN-006 / LAYOUT-TOKEN-008 | Marcador sin completar ({{AUTO:}}, {{FIELD:}}, {{COLUMN:}}, {{SUM:}}), típico de una plantilla generada con la IA | Escribir el nombre; con RDF puede usar `{{AUTO:NOMBRE}}` |
| LAYOUT-TOKEN-009 | Un nombre de {{COLUMN:}} o {{SUM:}} no existe en el Modelo de Datos de Reports | Corregir el nombre; el mensaje sugiere el más parecido |
| LAYOUT-TOKEN-010 | `{{AUTO:NOMBRE}}` no tiene RDF/XML o su posición admite más de un uso | Cargar el RDF; si continúa ambiguo, reemplazar AUTO por FIELD, COLUMN o SUM |
| Títulos después de una fila de grupo | La tabla puede tener el orden grupo → títulos de columna → fila de detalle | Los títulos se imprimen al comenzar cada grupo y se repiten si el detalle pasa a otra página |
| LAYOUT-REPORTS-011 | Código de Reports que no se pudo convertir (SRW, nombres inexistentes, condición de Data Link) | Corregir el archivo que indica el mensaje y recompilar |
| LAYOUT-REPORTS-012 | Una fórmula, total o Data Link usa una consulta que no está en 'queries' | Volver a cargar el Word con el .rdf (la crea sola) o agregarla |
| LAYOUT-REPORTS-013 | El código de Reports usa un parámetro no declarado | Declararlo en 'parameters' o en 'constants' |
| LAYOUT-REPORTS-014 | Las fórmulas llaman a funciones de la base de datos | Verificar que existan en el parsing schema |
| LAYOUT-REPORTS-016 | Una función que tenía prefijo de paquete o esquema en el RDF aparece sin él en `codigo_reports` | Revisar el override: al quitar solo el DB link debe conservarse el prefijo; elegir explícitamente Esquema o Paquete para quitar también el prefijo |
| LAYOUT-DBLINK-001 / 002 | Una tabla o función se usa sin DB link mientras el resto del reporte usa uno | Asignarle el DB link en «Administrar items, tablas y funciones», o declararla en `local_objects` si es local a propósito |
| LAYOUT-DBLINK-003 | `SRW.DO_SQL@LINK` u otra llamada SRW con DB link | Quitar el `@...` en `generado/codigo_reports`; SRW es de Oracle Reports y el compilador lo convierte |
| LAYOUT-SHOWIF-001 | `{{SHOW_IF}}` o `{{HIDE_EMPTY}}` fuera de una tabla de datos, o `{{HIDE_EMPTY}}` en una fila que no es `{{GROUP:...}}` | Moverla a la fila de detalle (SHOW_IF) o a la fila `{{GROUP:...}}` del grupo |
| LAYOUT-SHOWIF-002 | `{{SHOW_IF}}` sin columnas, con un nombre inválido o con una columna de otra consulta | Usar `CONSULTA.COLUMNA` de la consulta que recorre la tabla, separadas por comas |
| LAYOUT-SHOWIF-003 | `{{SHOW_EMPTY}}` sin RDF, en un grupo que no es el padre directo del detalle, o junto a `{{HIDE_EMPTY}}`/`{{SHOW_IF}}` | Colocarlo en la fila `{{GROUP:...}}` de la consulta padre directa |
| LAYOUT-REPORTS-020 | Un disparador del RDF (marco o filtro de grupo) que oculta datos no se convirtió | Trasladar la condición con `{{SHOW_IF}}`/`{{HIDE_EMPTY}}` o al SQL; el aviso muestra su código PL/SQL |
| REPORTS-001 | No se encontró rwconverter.exe | Definir la variable RWCONVERTER o convertir el .rdf a .xml en Reports Builder |

### Revisar los marcadores en Word

Cada error de un marcador muestra el texto **tal como está escrito en el Word** (para buscarlo con Ctrl+B), en qué lo convirtió el compilador si lo reescribió (por ejemplo `{{SUM:CS_saldo1}}` → `{{SUM:DEMOSTRACION.CS_SALDO2D}}`), el motivo y el texto del párrafo donde está.

Si al crear el proyecto, actualizar el Word, validar o compilar hay marcadores con problemas, **el compilador lo propone solo, sin botones extra**:

1. Se abre una copia del Word con las propuestas (en la carpeta temporal de la herramienta; su Word **no se modifica**). Cada marcador con problema queda resaltado y tiene un comentario de Word con el motivo y la solución:
   - **Verde:** corrección propuesta, inequívoca. Por ejemplo `{{SUM:X}}` en la fila de detalle → `{{COLUMN:X}}`, o el total/fórmula de Reports de otra consulta escrito con SUM → `{{FIELD:X}}`.
   - **Amarillo:** problema con más de una interpretación posible: lo corrige usted.
2. Al mismo tiempo, el programa pregunta si acepta las correcciones verdes. Si acepta, crea `<plantilla>.revision.docx` **junto a su Word original** y repite la acción con ese Word. El proyecto conserva su nombre (por ejemplo, sigue siendo `FCR119_A`); en un proyecto existente, la revisión pasa a ser su plantilla (antes se guarda una versión del proyecto).
3. Si solo hay problemas amarillos, se abre la copia para que los ubique y los corrija en su Word.

En la línea de comandos: `--revision` crea la copia con las propuestas y `--corregir` crea la `.revision.docx` y repite la acción con ella (en `new`, `validate` y `compile`).

Los nombres de Oracle Reports con tildes o eñes (`DEMOSTRACIÓN`, `CF_CONCLUSIÓN`) se convierten a nombres internos sin tildes (`DEMOSTRACION`): el SQL, los archivos `q_<consulta>.sql` y el package los usan así. En el Word sirven las dos formas.

## 12. Mantenimiento recomendado

- Mantenga cada reporte en su carpeta `proyectos\<nombre>\`; guarde allí cualquier material adicional, que nunca se borra.
- Antes de volver a cargar un DOCX con el mismo nombre, recuerde que el `.sql` y el `.report.json` se regeneran: recupere sus cambios comparando con la versión anterior (`versiones --comparar`).
- Versione cada cambio y revise SQL/configuración como código.
- Recompile después de cambiar Word, SQL, aliases, campos, exclusiones o anchos: los artefactos se regeneran automáticamente.
- Si edita `apex_process.sql` directamente, refleje el mismo cambio en el proyecto fuente; de lo contrario la siguiente compilación lo deshará.
- Instale una sola copia central del paquete; no genere un package distinto por reporte.
- Revise rendimiento y permisos del SQL antes de promover.

La carpeta `proyectos\demo` contiene dos proyectos completos, uno por modo, con su documentación en `proyectos\demo\README.docx`, que sirven como punto de partida; `templates` contiene dos plantillas de referencia, vertical y horizontal, que usan los cinco tipos de marcador.

## 13. Modo layout: varias tablas y maquetación libre

El modo descrito en las secciones 4 a 12 usa `APEX_DATA_EXPORT` y admite una sola tabla. Para reportes como los de Oracle Reports con varias tablas, cuadrículas, recuadros, totales y número de página existe el **modo layout**: el compilador traduce el Word completo y lo imprime un motor PDF escrito en PL/SQL (`RPT_PDF` + `RPT_LAYOUT`), sin Java, sin servidores de impresión y sin licencias. El compilador elige el modo según el proyecto: `corporate-layout-project/1.0` activa el modo layout.

```flujo
# Figura 6. Modo layout
Informática | Diseñar el Word con varias tablas | maquetación con bordes visibles, blancos o sin borde
Compilador | Nuevo proyecto desde DOCX | crea generado\q_<consulta>.sql por cada consulta y el .report.json
Informática | Pegar en cada q_<consulta>.sql la Query del reporte original | mismos binds :P_NOMBRE; edición mínima
Compilador | Compilar | genera rpt_<reporte>.sql y apex_process.sql junto al DOCX
APEX | Instalar el motor (una vez) y el package del reporte | sql\modo_layout\install.sql
Usuario final | Descargar | el package ejecuta las consultas y dibuja el PDF
```

### 13.1 Qué admite el Word

| Elemento | Cómo se escribe en Word | Resultado |
|---|---|---|
| Tabla de datos | Una fila con {{COLUMN:CONSULTA.COLUMNA}}; las filas anteriores son cabecera y las posteriores, totales | Una fila por registro; la cabecera se repite en cada página |
| Varias consultas en una tabla | Una fila {{COLUMN:...}} por consulta, una debajo de otra (como los marcos de Oracle Reports) | Cada sección se imprime con sus propias filas, títulos y totales |
| Totales | {{SUM:CONSULTA.COLUMNA}} debajo de la fila que se repite, o encima (por ejemplo junto al título) | Suma de la columna en la tabla; arriba se calcula antes de dibujar las filas |
| Promedio y conteo | {{AVG:CONSULTA.COLUMNA}} y {{COUNT:CONSULTA.COLUMNA}} en los mismos lugares que {{SUM:}}: fila de totales, fila de grupo o fila de cierre (`GROUP_END`) | AVG: promedio de los valores no nulos; COUNT: cantidad de valores no nulos (sirve también para texto, por ejemplo cursos). Tienen el mismo ámbito que SUM: la tabla, el grupo que se abre o el grupo que se cierra. Admiten formato: `{{AVG:NOTAS.NOTA\|990.00}}`. Sin valores, AVG queda vacío y COUNT es 0 |
| Fila de grupo | Fila anterior al detalle, con {{FIELD:CONSULTA.COLUMNA}} de la misma consulta (y, si se quiere, {{SUM:...}}); puede llevar después filas estáticas de títulos | Se imprime cada vez que cambia ese dato, seguida de sus títulos y del detalle (grupos de ruptura de Reports) |
| Fila estática de grupo | Fila anterior al detalle con `{{GROUP:CONSULTA.COLUMNA}}` y el texto o borde que quiera repetir; la marca no se imprime | Se imprime al cambiar ese grupo, en el lugar que ocupa la fila en Word. Si el proyecto incluye el Modelo de Datos de Oracle Reports, puede usar el nombre original del campo: `{{GROUP:F_cta22}}====...` se resuelve como el grupo de `Q_1.CTA2`. |
| Fila de ancho completo antes del grupo | Una o varias filas contiguas de una sola celda que abarque toda la tabla, colocadas inmediatamente antes del primer encabezado de grupo | Se repiten con ese grupo y al continuar el detalle en otra página, independientemente del texto o los símbolos. Para otro nivel de grupo o una fila de ancho parcial, use `{{GROUP:CONSULTA.COLUMNA}}`. |
| Cierre de grupo | Primera fila posterior al detalle con `{{GROUP_END:CONSULTA.COLUMNA}}`, seguida de totales y firmas en la misma tabla | Estas filas se imprimen al terminar cada grupo; el siguiente grupo comienza en una página nueva. Al importar el RDF, el SQL se ordena por las columnas de ese grupo antes del orden del detalle. La marca no se imprime. |
| Cierres de grupos anidados | Una fila por nivel: `{{GROUP_END_N1:CAMPO_INTERNO}}`, luego `{{GROUP_END_N2:CAMPO_EXTERNO}}`, `{{GROUP_END_N3:...}}`, etc. También puede usar el nombre original del campo del RDF sin indicar la consulta. | N1 cierra el grupo más interno; cada número mayor cierra un grupo más externo. Solo se imprime el cierre cuyo grupo termina en esa fila. Si el último nivel repite la clave del nivel anterior porque ya no existe otro grupo padre, se interpreta como cierre del reporte y se imprime una sola vez al final. No mezcle `GROUP_END` y `GROUP_END_N...` en el mismo cierre anidado. |
| Cierre sin salto de página | `{{GROUP_END_NO_BREAK:CAMPO}}` en lugar de `{{GROUP_END:CAMPO}}` | Con un solo `GROUP_END`, cada grupo empieza en una hoja nueva (comprobantes con firmas). `GROUP_END_NO_BREAK` cierra el grupo y el siguiente continúa en la misma hoja. Los cierres anidados `GROUP_END_N1/N2...` nunca saltan de página. |
| Mostrar solo si hay valores | `{{SHOW_IF:CONSULTA.COL1, CONSULTA.COL2}}` en la fila de detalle o en una fila `{{GROUP:...}}` (columnas de la consulta de la tabla; con el RDF también nombres de campo) | En el detalle: la fila se imprime si alguna de esas columnas es distinta de 0 (y no nula). En un grupo: el grupo se imprime si la SUMA de alguna de esas columnas dentro del grupo es distinta de 0, como el disparador `if :CS_A = 0 and :CS_B = 0 then return (FALSE)` de Reports; si no, desaparecen su encabezado, sus subgrupos, sus filas y sus cierres. Varias marcas SHOW_IF en la misma fila deben cumplirse todas. |
| Ocultar grupos vacíos | `{{HIDE_EMPTY}}` en una fila `{{GROUP:...}}` | Si al grupo no le queda ninguna fila visible (por SHOW_IF o por las reglas del RDF), no se imprime: ni su encabezado, ni sus subgrupos, ni sus cierres. Se decide grupo por grupo: sin la marca, el grupo se imprime aunque esté vacío. `hide_empty_groups` del `.report.json` hace lo mismo para todos los grupos de la tabla. |
| Mostrar padres sin hijos | `{{SHOW_EMPTY}}` en la fila `{{GROUP:...}}` de la consulta padre directa del detalle (Data Links; requiere el RDF) | Las filas padre que no tienen filas en la consulta del detalle también se imprimen: su encabezado y su cierre, con totales en 0 |
| Tabla separada al pie de cada grupo | Marque la fila de totales del detalle con `{{GROUP_END:CONSULTA.COLUMNA}}` y coloque `{{GROUP_BOTTOM:CONSULTA.COLUMNA}}` (o su sinónimo `{{KEEP_BOTTOM:CONSULTA.COLUMNA}}`) en la tabla estática siguiente. Con el Modelo de Datos de Oracle Reports puede usar el nombre original, por ejemplo `{{GROUP_BOTTOM:F_tip_com}}` o `{{GROUP_BOTTOM:CS_imp_car}}`. | El compilador infiere el grupo del campo o resumen de Reports. «Totales» y el contenido anterior a `GROUP_BOTTOM` siguen al detalle; solo el contenido desde la marca se coloca lo más abajo posible. En una fila de una sola celda puede poner la marca en su propia línea para separar las líneas de arriba y abajo. Si el bloque inferior no cabe completo, pasa a la página siguiente. Las marcas no se imprimen en el PDF. |
| Campo de una consulta | {{FIELD:CONSULTA.COLUMNA}} en cualquier párrafo o celda | Primera fila de la consulta (grupo maestro) |
| Parámetro o constante | {{FIELD:NOMBRE}} | Valor del parámetro o de constants |
| Número de página | {{PAGE}} y {{PAGES}}, solo en el encabezado o pie de Word | 1 DE 3 |
| Formato | Barra vertical y máscara al final del marcador (ver el ejemplo comentado) | TO_CHAR con esa máscara, por ejemplo FM999G999G990D00 |
| Maquetación | Tablas sin {{COLUMN:...}}, con bordes por celda: visibles, blancos o sin borde; rellenos; celdas combinadas en horizontal o vertical | Se dibujan tal cual; las filas de una celda vertical permanecen juntas |
| Sangría y espaciado | Formato > Párrafo en Word: sangría «Antes del texto», «Después del texto», «Primera línea» o «Francesa», y espaciado «Anterior»/«Posterior»; en las filas, «Alto de fila» (mínimo o exacto) | Se respetan en celdas y párrafos, también si vienen del estilo. Una sangría negativa entra en el margen de la celda, como en Word. Con alto exacto, la fila igual crece si el texto no cabe |
| Encabezado y pie | Párrafos y tablas en el encabezado/pie de Word | Se repiten en cada página |
| Imagen | Una imagen del Word con el Texto alternativo `static:archivo.jpg` (sección 13.9) | El archivo de Static Application Files, en el lugar y con el tamaño de la imagen del Word |

La primera versión del Word puede generarse con el prompt `docs\PROMPT_IA_PLANTILLA.txt` a partir de capturas del reporte original. La IA escribe nombres técnicos detectados o propuestos en FIELD, COLUMN y SUM y colorea el texto completo del marcador según su confianza: verde alta, amarillo media y rojo baja o nula. Los recortes, solapamientos y asociaciones dudosas reducen la confianza. Si no puede leer el nombre, igualmente propone uno en rojo. Informática revisa los nombres, especialmente los amarillos y rojos; con el .rdf puede usar el campo del diseño o su Origen, y sin él debe completar CONSULTA.COLUMNA. El color no valida que el nombre exista. El prompt también permite elegir tablas en columnas explícitas cuando las capturas muestran bloques al costado (sección 13.6).

Se mantienen las restricciones de seguridad del modo simple (sin macros, campos de Word ni contenido externo). Las imágenes solo se admiten como marca del lugar de un archivo de Static Application Files (sección 13.9): el contenido de la imagen del Word nunca se usa. Se admiten celdas combinadas horizontal y verticalmente en tablas de maquetación. En tablas de datos, la combinación vertical puede ocupar filas estáticas de cabecera o de totales de una misma consulta, o títulos consecutivos del mismo grupo que se imprimen juntos. No puede cruzar una fila de detalle ni grupos distintos. Las filas que comparten una celda se mantienen juntas al paginar. No se admiten tablas anidadas. El texto se ajusta automáticamente al ancho de cada celda después de sustituir los marcadores; la fila crece para contenerlo, incluso si Word tenía una altura exacta. Las fuentes se imprimen como Helvetica; negrita, cursiva, subrayado y tachado sí se imprimen (cualquier tipo de subrayado sale como línea simple).

Ejemplo comentado (extracto de `proyectos\demo\estado_cuenta\estado_cuenta.docx`, un ejemplo ficticio):

```
Encabezado de Word:  {{FIELD:SISTEMA}}         ...        {{GENERATED_AT|DD/MM/YYYY}}
                     {{REPORT_TITLE}}                      <- se repite en cada página

Cuerpo:
| Alumno : {{FIELD:ALUMNO.COD_ALUMNO}}  {{FIELD:ALUMNO.NOMBRE}}            |  <- celda combinada, fondo gris
| Código :      | {{FIELD:ALUMNO.COD_ALUMNO}}     | Costo Programa : | ...  |  <- borde blanco entre etiqueta y valor

| CUOTAS POR PAGAR (banda gris)        |                                       <- cabecera, fila 1
| Año | Mes | N° Cuota | Pensión | TOTAL |                                    <- cabecera, fila 2
| {{COLUMN:CUOTAS.ANIO}} | ... | {{COLUMN:CUOTAS.TOTAL|FM999G999G990D00}} |    <- se repite por registro
|     |     |          | {{SUM:CUOTAS.PENSION|...}} | {{SUM:CUOTAS.TOTAL|...}} |  <- totales

Pie de Word:  Generado por {{APP_USER}}   [{{PAGE}}] DE [{{PAGES}}]
```

### 13.2 El proyecto: una consulta por archivo, como el Data Model

```
{
  "schema": "corporate-layout-project/1.0",
  "report_id": "ESTADO_CUENTA",                // nombra el package: RPT_ESTADO_CUENTA
  "template": "../estado_cuenta.docx",
  "title": "ESTADO DE CUENTA DEL ALUMNO",
  "parameters": [                              // User Parameters del reporte
    {"name": "P_COD_ALUMNO", "item": "P71_COD_ALUMNO", "type": "VARCHAR2", "required": true}
  ],
  "queries": {                                 // Queries del Data Model, una por archivo
    "ALUMNO":   "q_alumno.sql",
    "CUOTAS":   "q_cuotas.sql"
  },
  "constants": {"SISTEMA": "ACADEMIA DEMO"}    // textos fijos usados como {{FIELD:SISTEMA}}
}
```

| Oracle Reports | Modo layout |
|---|---|
| User Parameter | parameters (Page Item y tipo); en SQL sigue siendo :P_NOMBRE |
| System Parameter | {{APP_USER}}, {{GENERATED_AT}}, {{PAGE}}, {{PAGES}} |
| Query | Un archivo generado\q_<nombre>.sql con el mismo SELECT |
| Group maestro | {{FIELD:CONSULTA.COLUMNA}} (primera fila) |
| Group repetitivo | Tabla de datos con {{COLUMN:CONSULTA.COLUMNA}} |
| Formula Column | Con el .rdf: se convierte sola (sección 13.4). Sin él: expresión en el SELECT |
| Placeholder Column | Con el .rdf: toma el valor que le asignan las fórmulas (sección 13.4) |
| Summary Column | {{SUM:...}} en la tabla; con el .rdf también {{FIELD:CS_...}} (sección 13.4) |
| Data Link | Con el .rdf: el motor filtra la consulta hija (sección 13.4). Sin él: el mismo parámetro :P_NOMBRE en la consulta hija |

### 13.3 Instalación y publicación

1. Una vez por esquema: `sql\modo_layout\install.sql` (o los cuatro archivos `rpt_pdf.*` y `rpt_layout.*` en SQL Workshop).
2. Por reporte: ejecute `proyectos\<nombre>\rpt_<reporte>.sql` en SQL Workshop cada vez que recompile.
3. Cree los Page Items de `parameters`, el botón (Submit Page, Reload on Submit: Always) y el proceso con `apex_process.sql`, igual que en la sección 9.

El ejemplo ficticio `proyectos\demo\estado_cuenta` (estado de cuenta de un alumno de una academia de demostración) usa las tablas de prueba `PRUEBAP_ALUMNO*`; `proyectos\demo\estado_cuenta\datos_prueba.sql` las crea solo si no existen y nunca borra datos. `proyectos\demo\estado_cuenta\ejemplo_estado_cuenta.pdf` muestra el resultado.

### 13.4 Importar el Modelo de Datos de Oracle Reports

Si existe el `.rdf` del reporte original, no hace falta decidir ni recordar a qué consulta pertenece cada dato: el compilador lo lee del Modelo de Datos. Use `AUTO` con el **nombre del campo** que se ve en el diseño de Reports o su **Origen** (paleta de propiedades):

```
{{AUTO:F_96}}           <- fuera de una tabla de detalle se convierte en FIELD
{{AUTO:F_115}}          <- en la fila repetitiva se convierte en COLUMN
{{AUTO:F_108}}          <- bajo el detalle, un resumen CS_ se convierte en SUM
```

El compilador usa juntos el RDF y la posición del marcador en Word. Si una tabla admite más de una interpretación, muestra `LAYOUT-TOKEN-010` y no adivina: escriba `FIELD`, `COLUMN` o `SUM` para forzar el uso. Los marcadores explícitos siguen siendo válidos y siempre tienen prioridad.

Puede pulsar **Nuevo proyecto desde RDF…** para que también se genere el Word inicial, o cargar un Word propio con «Nuevo proyecto desde DOCX», responder **Sí** a «¿Tiene el .rdf…?» y elegir el `.rdf` (o el `.xml` convertido). Desde la línea de comandos:

```
apex-report-compiler new --docx C:\Migracion\PFR201.docx --page 75 --reports C:\Migracion\PFR201_3.RDF
```

```flujo
# Figura 7. Importación desde Oracle Reports
Informática | Escribir en el Word los nombres de Reports | {{AUTO:F_96}}, {{AUTO:INTERES2}}, {{AUTO:F_108}}, sin consulta ni tipo manual
Compilador | Convertir el .rdf con rwconverter | lee consultas, grupos, columnas, fórmulas, totales, campos y parámetros
Compilador | Resolver cada marcador | posición + RDF → FIELD, COLUMN o SUM; campo → Origen → consulta; máscara de Reports si no se escribió otra
? Compilador | ¿Todos los nombres existen en Reports? | No: LAYOUT-TOKEN-009 con sugerencias del nombre más parecido
Compilador | Crear un q_<consulta>.sql por consulta necesaria | con el SQL real de Reports, sin cambios
Compilador | Convertir el código de Reports | fórmulas, funciones auxiliares, marcadores de posición, totales y Data Links
? Compilador | ¿Quedó algo sin convertir? | Sí: la GUI lo lista en «FALTA INSERTAR O REVISAR» y crea generado\codigo_reports\<función>.sql
Informática | Corregir solo lo listado | con la sintaxis de Reports, y volver a compilar
```

Qué hace la importación:

| En Oracle Reports | Resultado |
|---|---|
| Campo del diseño (F_x) | Se reemplaza por su Origen; su máscara de formato se copia al marcador (N se convierte en 9) |
| Columna de una consulta | CONSULTA.COLUMNA automático; la consulta se copia tal cual a generado\q_<consulta>.sql |
| Columna renombrada por Reports (NRO_SOL1, INTERES2) | El motor nombra las columnas por su posición en el SELECT, así el SQL no se modifica |
| Total (CS_) en {{SUM:}} | Función sum: la tabla suma la columna origen. Otras (count, maximum, minimum, average, first, last): lo calcula el motor |
| Total (CS_) en {{FIELD:}} o {{COLUMN:}} | El motor recorre su consulta y lo calcula |
| Total en el mismo grupo que su origen (por ejemplo CS_K1, la numeración 1, 2, 3) | Acumulado fila a fila, y vuelve a cero cuando cambia el grupo indicado en «Restablecer en» |
| Consulta que usa :COLUMNA de otro grupo en su SQL (por ejemplo `where cod_adm = :TITULAR`) | El motor toma el valor de la fila actual de ese grupo; no hace falta declararla como parámetro |
| Marco que no tiene filas | La sección de la tabla no se imprime (ni su título ni sus totales), como en Reports |
| Fórmula (CF_) | Su función PL/SQL se copia al package `rpt_<reporte>`; cada `:NOMBRE` se lee del motor. Se calcula por cada fila de su grupo, como en Reports |
| Funciones auxiliares (program units) que llaman las fórmulas | Se copian igual al package |
| Marcador de posición (CP_) | Toma el valor que le asignan las fórmulas (`:CP_X := ...` o `INTO :CP_X`) |
| Data Link | El motor filtra cada fila de la consulta hija con la columna de la fila actual del grupo padre; el SQL no se toca |
| Tabla de detalle de una consulta hija (por ejemplo Q1 bajo Q01 bajo P) | La tabla recorre toda la consulta hija. Cada Data Link de igualdad indica la fila padre de cada fila: esa fila pasa a ser la actual de su grupo, de modo que `{{FIELD:Q01.CTA_CON}}`, sus fórmulas, marcadores y totales cambian con cada grupo. Una fila sin fila padre no se imprime, como en Reports |
| Total con «Restablecer en» un grupo padre o en el reporte | Se suma solo lo que pertenece a la fila actual de ese grupo; con REPORT, todas las filas que tienen fila padre |
| `SRW.DO_SQL('select ... into :X from ...')` con `SRW.REFERENCE` | Se convierte en un SELECT INTO estático (sin el COMMIT). Sus tablas aparecen en la pestaña Tablas (FROM) para asignarles esquema y DB link |
| Fórmula y marcador de posición con el mismo nombre en el .rdf | El marcador conserva el nombre; la fórmula se registra como `NOMBRE$F` y sigue asignando los marcadores que llena con `INTO :X` |
| Consulta usada solo por fórmulas, totales o Data Links | También se crea su q_<consulta>.sql |
| Parámetro de usuario usado en el SQL o en una fórmula | Se declara en parameters con el Page Item P<página>_<NOMBRE> |

Ejemplo de conversión (la fórmula queda legible y equivalente):

```
-- En Oracle Reports                       -- En rpt_<reporte>.sql
function CF_ATRASOFormula return Number is  function CF_ATRASOFormula return Number is
  IMPORTE NUMBER := 0;                          rr_cf_pagos NUMBER := rpt_layout.num('CF_PAGOS');
begin                                           rr_cp_reg_int NUMBER := rpt_layout.num('CP_REG_INT');
  IMPORTE := NVL(:CF_PAGOS,0)                   IMPORTE NUMBER := 0;
           - NVL(:CP_REG_INT,0);              begin
  return IMPORTE;                                 IMPORTE := NVL(rr_cf_pagos,0) - NVL(rr_cp_reg_int,0);
end;                                              return IMPORTE;
                                              end;
```

Lo que **no** se convierte solo y la GUI lista como pendiente (en Validar y en Compilar, bajo «CÓDIGO DE ORACLE REPORTS → FALTA INSERTAR O REVISAR»):

| Pendiente | Qué hacer |
|---|---|
| Fórmula que usa el paquete SRW (salvo `SRW.DO_SQL` con un SELECT INTO y `SRW.REFERENCE`), o un nombre que no existe en el Modelo de Datos (LAYOUT-REPORTS-011) | Corregir `generado\codigo_reports\<función>.sql`, que trae el código original. Se escribe con la sintaxis de Reports (`:NOMBRE`) y se convierte al compilar. Mientras tanto la fórmula devuelve NULL. Volver a cargar el Word no pisa ese archivo |
| Data Link con una condición distinta de =, <>, <, <=, >, >= (LAYOUT-REPORTS-011) | Agregar la condición a mano en el q_<consulta>.sql de la consulta hija |
| Marcador de posición que ninguna fórmula asigna (LAYOUT-REPORTS-011) | Queda vacío; revisar si en Reports lo asignaba un disparador |
| Funciones de la base de datos que llaman las fórmulas (LAYOUT-REPORTS-014) | Comprobar que existan en el parsing schema de APEX (o sinónimo y EXECUTE) |

Reglas:

- No cambie el orden del SELECT copiado de Reports: los nombres de columna se asignan por posición.
- Para agregar columnas a una consulta, agréguelas **al final** del SELECT con su alias.
- No agregue al SQL la condición de un Data Link convertido: el motor ya la aplica.
- Los disparadores de formato (format triggers) y de reporte no se convierten: el aspecto lo define el Word.

La conversión del `.rdf` usa `rwconverter.exe`, que viene con Reports Builder. Se busca en `D:\oracle\Middleware\FR_Home\bin` y `C:\oracle\Middleware\FR_Home\bin`; si está en otra ruta, defina la variable de entorno `RWCONVERTER`. El XML convertido queda en `generado\<nombre>.reports.xml` y el proyecto lo referencia con la clave `reports_model`, de modo que no se vuelve a convertir al compilar.

En el modo layout, la clave opcional `disposition` del `.report.json` define cómo entrega APEX el PDF: `"attachment"` (predeterminado) lo descarga con el nombre de `file_name`; `"inline"` lo abre en el navegador, pero entonces Chrome propone guardarlo como `wwv_flow.accept` porque la página viene de un Submit; `"viewer"` lo abre en una pestaña nueva sin descargarlo ni recargar la página. Después de cambiarla, pulse Compilar y vuelva a copiar el proceso en APEX.

Con `"viewer"`, el proceso es un Ajax Callback llamado `VER_<ID del reporte>` y el botón usa una Dynamic Action con el JavaScript que trae `apex_process.sql` al final, entre `/*` y `*/`. El PDF se guarda en la tabla `RPT_VISOR_PDF` con un código aleatorio y la pestaña lo muestra desde ORDS, en una dirección que termina en `<file_name>.pdf`: al guardarlo, el navegador propone ese nombre. Al cerrar o recargar la pestaña el PDF se borra; si el navegador no avisa, deja de entregarse a los 10 minutos y el job `RPT_VISOR_PURGA`, que corre cada 10 minutos, lo borra. Requiere instalar una vez `sql/modo_layout/rpt_visor.sql` en el parsing schema, con ORDS habilitado en ese esquema. La dirección no pide usuario: la protegen el código aleatorio, su vida corta y el borrado al cerrar.
### Marcas explícitas de encabezado en tablas de datos

`{{GROUP_HEADER:CONSULTA.COLUMNA}}` marca una fila que se imprime al comenzar cada grupo y no se repite al continuar ese grupo en otra página.

`{{PAGE_HEADER:CONSULTA}}` marca una fila que se repite en cada página donde continúa la tabla. Las filas contiguas siguientes hasta el detalle se incluyen en ese encabezado.

`{{TABLE_HEADER:CONSULTA}}` marca una fila que solo se imprime al inicio de la tabla completa.

`{{GROUP_REPEAT:CAMPO}}` declara una fila de grupo igual que `{{GROUP:CAMPO}}` (acepta el nombre del campo del RDF o CONSULTA.COLUMNA, y traduce la clave por los Data Links) y además la repite al continuar ese grupo en otra página, como un marco «Imprimir objeto en: Todas las páginas» de Reports. Sin la marca, con el RDF cargado, se deduce del marco `allPage`; `{{GROUP_HEADER:...}}` lo impide.

La repetición también se aplica cuando el salto ocurre **antes de abrir un subgrupo**. Por ejemplo, si un nuevo día contable o comprobante pasa a otra hoja, arriba vuelven a imprimirse el mes, los títulos de columna y el día vigente que estén marcados para repetirse. El nuevo día o comprobante se imprime una sola vez después de esos encabezados. Para este comportamiento, actualice `sql/modo_layout/rpt_layout.pkb` en Oracle y recompile el reporte después de editar el Word.

Para un libro diario con mes, día y comprobante, conserve este orden de filas antes del detalle:

```
{{GROUP_REPEAT:Q_1.MES_CON}}{{FIELD:Q_1.CF_TITULO_MES}}
SECC. | CUENTA | ... | CARGO | ABONO
{{GROUP_HEADER:Q_1.FEC_COM}}                 [fila separadora, altura mínima 6 mm]
{{GROUP_REPEAT:Q_1.FEC_COM}}DÍA CONTABLE : {{FIELD:Q_1.FEC_COM|DD/MM/YYYY}}
{{GROUP_HEADER:Q_1.FEC_COM}}TOTAL POR DÍA ==> | {{SUM:Q_1.IMP_CAR}} | {{SUM:Q_1.IMP_ABO}}
{{GROUP_HEADER:Q_1.NRO_COM}}COMPROBANTE N° ...
{{COLUMN:Q_1.SEC_COM}} | ...
```

La fila separadora contiene solo la marca `GROUP_HEADER` y tiene una altura mínima explícita: deja espacio antes de **cada nuevo día**, sin repetir ese espacio cuando el mismo día continúa en otra hoja. Una fila vacía sin marca después del mes pertenece al grupo del mes y solo separa meses. `GROUP_REPEAT` en la fila del día hace que la fecha reaparezca al continuar sus comprobantes. Mantenga los títulos de columna inmediatamente después del mes para que acompañen ese grupo; evite `PAGE_HEADER` antes del día, porque esa marca también abarca las filas contiguas siguientes.

`{{REPORT_BOTTOM}}` al comienzo de un párrafo del cuerpo envía ese párrafo y todo lo que sigue (firmas, notas) a la última hoja, pegado al pie. Equivale a la clave `bottom_anchor` del proyecto, pero queda declarado en el Word.

`{{KEEP}}` y `{{KEEP_END}}` encierran un bloque del cuerpo (párrafos y tablas estáticas) que debe imprimirse completo en una misma hoja. Si el bloque no cabe en lo que queda de la página, pasa entero a la siguiente; si es más alto que una hoja completa, se imprime normalmente y se parte donde haga falta. Escriba cada marca en un párrafo propio (ese párrafo no se imprime ni ocupa espacio), al comienzo/final de un párrafo con texto o dentro de una celda de una tabla. En una tabla estática la marca vale para la tabla entera (`{{KEEP}}` la abre antes de la tabla y `{{KEEP_END}}` la cierra después; con ambas en la misma tabla, la tabla completa no se parte). En una tabla de datos `{{COLUMN:...}}` la marca vale para su fila: las filas entre `{{KEEP}}` y `{{KEEP_END}}` se imprimen juntas, por ejemplo las firmas del cierre de un grupo, que así se repiten con cada grupo sin partirse; ambas marcas deben quedar en la misma sección de la tabla (encabezado, filas del cierre de grupo o pie), nunca en la fila de detalle. Una fila que solo contiene la marca no se imprime. Las marcas llevan dos llaves: `{KEEP}` con una sola se imprimiría como texto (LAYOUT-TOKEN-011). Reglas: no se admiten en la fila de detalle, en la tabla de cierre `{{GROUP_BOTTOM:...}}`, en el encabezado o el pie, ni anidados, ni con una tabla de datos `{{COLUMN:...}}` dentro, y el bloque debe cerrarse antes de `{{REPORT_BOTTOM}}`. Requiere el `rpt_layout.pkb` actualizado; con uno anterior, el bloque se imprime sin mantenerse junto.

`{{WRAP}}` en una celda hace que su texto continúe en varias líneas. El corte automático solo se aplica a campos de texto: un monto o una fecha nunca se corta (si no cabe, ensanche la celda o reduzca la letra). Con el RDF cargado, una celda cuyos campos tienen elasticidad vertical fija (la predeterminada de Reports) corta el texto en una línea, igual que Reports; en Word, «No ajustar texto» en la celda fuerza siempre el corte.

Orden del detalle: cuando una tabla imprime una consulta hija de Data Links, sus filas se ordenan como los marcos anidados de Reports, es decir, por el orden del SQL de cada consulta padre y, dentro de cada fila padre, por el orden de la consulta hija.

Estas tres marcas se pueden colocar en una celda de la fila, no se imprimen en el PDF y tienen prioridad sobre la clasificación automática de filas. Si no se usa ninguna, se conserva la inferencia existente.

### 13.5 Guía de marcadores con ejemplos

Esta sección reúne todos los marcadores del modo layout, ordenados por para qué sirven. En los ejemplos, cada línea es una fila de una tabla de Word y `|` separa las celdas. Las **directivas** (GROUP, GROUP_END, SHOW_IF, HIDE_EMPTY, SHOW_EMPTY, KEEP, WRAP, REPORT_BOTTOM…) no se imprimen: solo le dicen al compilador qué hacer con la fila, la celda o el párrafo donde están.

Con el RDF/XML cargado, en lugar de `CONSULTA.COLUMNA` puede escribir el nombre del campo de Oracle Reports (`{{FIELD:F_NOMBRE}}`, `{{GROUP:F_AULA}}`); el compilador lo traduce y la revisión del Word muestra en qué lo convirtió.

Todos los ejemplos usan un mismo reporte: notas por aula y alumno. En los más simples hay una sola consulta `NOTAS` (aula, alumno, curso, nota); en el de consultas enlazadas, tres consultas como en un Modelo de Datos de Reports: `Q_AULAS` ⊃ `Q_ALUMNOS` ⊃ `Q_NOTAS`.

#### 13.5.1 Mostrar valores

| Marcador | Uso | Ejemplo | Imprime |
|---|---|---|---|
| `{{FIELD:CONSULTA.COLUMNA}}` | Un valor suelto: la primera fila de la consulta, o la fila del grupo actual dentro de una tabla de datos | `Aula: {{FIELD:NOTAS.AULA}}` | Aula: 3B |
| `{{FIELD:PARAMETRO}}` | Un parámetro del package o una constante del proyecto | `Año {{FIELD:ANO}}` | Año 2026 |
| `{{COLUMN:CONSULTA.COLUMNA}}` | La fila de detalle: un valor por registro | `{{COLUMN:NOTAS.CURSO}} \| {{COLUMN:NOTAS.NOTA}}` | Matemática \| 15 |
| `{{LABEL:CONSULTA.COLUMNA\|texto}}` | Un rótulo que solo aparece si la columna tiene valor | `{{LABEL:NOTAS.OBS\|Observación:}} {{FIELD:NOTAS.OBS}}` | Observación: … (o nada) |
| `{{AUTO:NOMBRE}}` | Con el RDF cargado: el compilador decide si es FIELD, COLUMN o SUM según dónde está | `{{AUTO:F_SALDO}}` | — |
| `\|máscara` | Formato de número o fecha (TO_CHAR) al final de cualquier valor | `{{COLUMN:NOTAS.NOTA\|990.00}}`, `{{FIELD:Q.FECHA\|DD/MM/YYYY}}` | 15.00, 19/11/2026 |
| `{{PAGE}}` y `{{PAGES}}` | Número de página; solo en el encabezado o pie de Word | `Página {{PAGE}} de {{PAGES}}` | Página 1 de 3 |
| `{{GENERATED_AT}}` | Fecha y hora de generación (acepta máscara) | `{{GENERATED_AT\|DD/MM/YYYY HH24:MI}}` | 19/11/2026 12:00 |
| `{{APP_USER}}` y `{{REPORT_TITLE}}` | Usuario de APEX y título del proyecto | `Emitido por {{APP_USER}}` | Emitido por KBALCAZAR |

#### 13.5.2 Totales, promedios y conteos

`{{SUM:...}}`, `{{AVG:...}}` y `{{COUNT:...}}` usan una columna de la consulta de la tabla y se calculan según la fila donde están:

| Dónde está la marca | Qué filas cuenta |
|---|---|
| Fila de totales (debajo del detalle, sin GROUP_END) | Toda la tabla |
| Fila encima del detalle (título) | Toda la tabla; se calcula antes de dibujar las filas |
| Fila `{{GROUP:...}}` | Solo el grupo que empieza |
| Fila `{{GROUP_END...}}` | Solo el grupo que termina |

- `SUM`: suma.
- `AVG`: promedio de los valores no nulos; sin valores queda vacío.
- `COUNT`: cantidad de valores no nulos; sirve también para texto (cursos, nombres).

```
{{COLUMN:NOTAS.CURSO}}  | {{COLUMN:NOTAS.NOTA|990.00}}
Total                   | {{SUM:NOTAS.NOTA}}  | {{AVG:NOTAS.NOTA|990.00}} | {{COUNT:NOTAS.CURSO}} cursos
```

En la fila de detalle no se admiten (cada fila tiene un solo valor): use `{{COLUMN:...}}`.

#### 13.5.3 Grupos

Una tabla de datos recorre una consulta. Las filas anteriores al detalle con `{{GROUP:...}}` son encabezados de grupo: se imprimen una vez cada vez que cambia su valor. Escriba los grupos de afuera hacia adentro; cada grupo interior incluye a los de afuera (el alumno se agrupa por aula **y** alumno).

| Marcador | Dónde | Efecto |
|---|---|---|
| `{{GROUP:CONSULTA.COLUMNA}}` | Fila antes del detalle | Encabezado que se imprime al cambiar esa columna |
| `{{GROUP_REPEAT:CONSULTA.COLUMNA}}` | En lugar de GROUP | Igual, y además se repite arriba de cada página donde continúa el grupo, también cuando lo que pasa a la hoja nueva es solo su cierre (totales, firmas): en ese caso se repiten solo las filas con `GROUP_REPEAT` (por ejemplo, el título del mes), no los títulos de columna, porque debajo no hay detalle |
| `{{GROUP_HEADER:CONSULTA.COLUMNA}}` | En lugar de GROUP | Solo al comenzar el grupo (nunca se repite al cambiar de página) |
| `{{PAGE_HEADER:CONSULTA}}` | Fila de títulos de columna | Se repite en cada página donde continúa la tabla |
| `{{TABLE_HEADER:CONSULTA}}` | Fila de títulos | Solo una vez, al inicio de la tabla |
| `{{GROUP_END:CONSULTA.COLUMNA}}` | Primera fila después del detalle | Cierre (subtotales, firmas) al terminar cada grupo: esa fila, las de abajo y lo que sigue a la tabla (ver abajo). **Cada grupo empieza en una hoja nueva** (pensado para comprobantes) |
| `{{GROUP_END_NO_BREAK:CONSULTA.COLUMNA}}` | En lugar de GROUP_END | El mismo cierre, sin salto de página |
| `{{GROUP_END_N1:...}}`, `{{GROUP_END_N2:...}}`… | Una fila por nivel, de adentro hacia afuera | Cierres anidados; nunca saltan de página |
| `{{GROUP_BOTTOM:CONSULTA.COLUMNA}}` | Tabla estática después de la tabla de datos (con GROUP_END) | Esa tabla, desde la marca hacia abajo, se imprime al pie de la hoja de cada grupo (firmas de cada comprobante) |
| `{{KEEP_BOTTOM:CONSULTA.COLUMNA}}` | Igual que GROUP_BOTTOM | Sinónimo de `GROUP_BOTTOM`: hace exactamente lo mismo |
| `{{GROUP_END:...}}` / `{{GROUP_END_NO_BREAK:...}}` en un párrafo | Párrafo propio del cuerpo, después de la tabla de datos | Marca dónde termina lo que se repite con el cierre del grupo; lo de abajo se imprime una sola vez. Debe ser el mismo marcador (tipo y columna) que cierra el grupo en la tabla |

**Lo que sigue a la tabla también es del cierre.** Igual que las filas debajo de `GROUP_END` dentro de la tabla, los párrafos y tablas estáticas que siguen a una tabla de datos con `GROUP_END`, `GROUP_END_NO_BREAK` o `GROUP_END_N…` se dibujan **en cada cierre del grupo** (con cierres anidados, en el más externo), con los datos de ese grupo. Dentro de ese contenido funcionan `{{KEEP}}` … `{{KEEP_END}}` y una tabla `{{GROUP_BOTTOM:...}}` (o `{{KEEP_BOTTOM:...}}`).

Ese contenido termina en el primero de estos puntos:

- un párrafo con **el mismo marcador** que cierra el grupo en la tabla, por ejemplo `{{GROUP_END_NO_BREAK:Q2.CTA_CON31}}`. Lo que sigue se imprime **una sola vez**, después de todos los grupos. Si el párrafo solo tiene la marca, no se imprime;
- la siguiente tabla de datos;
- `{{REPORT_BOTTOM}}` (lo que sigue va al pie de la última hoja);
- el final del cuerpo.

Si el último `GROUP_END_N` de la tabla repite la clave del anterior (cierre de reporte), lo que sigue a la tabla se imprime una sola vez sin necesidad del párrafo.

Reglas: el párrafo de cierre debe repetir el tipo (`GROUP_END`, `GROUP_END_NO_BREAK` o `GROUP_END_N…`) y la columna del marcador de la tabla, porque el salto de página lo sigue decidiendo ese marcador; entre la tabla `GROUP_BOTTOM` y el párrafo de cierre no puede haber contenido (el cierre termina al pie de la hoja); un bloque `KEEP` no puede empezar dentro y terminar fuera; no se admiten `ROW_IF` ni columnas laterales en ese contenido. Requiere el `rpt_layout.pkb` actualizado.

Ejemplo 1: firmas de cada mes, debajo del saldo, y un resumen anual una sola vez.

```
[tabla de datos]
{{GROUP_REPEAT:Q_1.MES_CON}}{{FIELD:Q_1.CF_TITULO_MES}}
N° | Día | Comprobante | ... | Debe | Haber
{{COLUMN:Q_1.CS_CANT}} | {{COLUMN:Q_1.DIA_CON}} | ... | {{COLUMN:Q_1.IMP_CAR}} | {{COLUMN:Q_1.IMP_ABO}}
{{GROUP_END:Q_1.MES_CON}}Totales del mes | {{SUM:Q_1.IMP_CAR}} | {{SUM:Q_1.IMP_ABO}}

{{KEEP}}
[tabla de firmas: {{FIELD:Q_1.CP_NOMBRE1}} | {{FIELD:Q_1.CP_NOMBRE2}}]
{{KEEP_END}}
{{GROUP_END:Q_1.MES_CON}}
Resumen anual: {{FIELD:Q_1.CS_TOTAL_ANUAL}}
```

Cada mes empieza en hoja nueva y termina con sus totales y sus firmas, que no se parten entre dos hojas. «Resumen anual» sale una sola vez, al final.

Ejemplo 2: firmas al pie de la hoja de cada comprobante, con `KEEP_BOTTOM` (o `GROUP_BOTTOM`).

```
[tabla de datos]
{{COLUMN:COMP.CUENTA}} | {{COLUMN:COMP.DEBE}} | {{COLUMN:COMP.HABER}}
{{GROUP_END:COMP.NRO_COM}}Totales | {{SUM:COMP.DEBE}} | {{SUM:COMP.HABER}}

Observaciones: {{FIELD:COMP.GLOSA}}
[tabla de cierre]
Lima, {{FIELD:COMP.FECHA}}
{{KEEP_BOTTOM:COMP.NRO_COM}}Firma del contador | Firma del jefe
{{GROUP_END:COMP.NRO_COM}}
```

Por cada comprobante: el detalle, los totales y «Observaciones» siguen al detalle; «Lima, …» también (está encima de la marca); «Firma del contador | Firma del jefe» va lo más abajo posible en la hoja del comprobante.


Ejemplo: notas por aula y alumno, con el promedio de cada alumno.

```
Curso                                            | Nota
{{GROUP:NOTAS.AULA}}Aula {{FIELD:NOTAS.AULA}}
{{GROUP:NOTAS.ALUMNO}}{{FIELD:NOTAS.ALUMNO}}
{{COLUMN:NOTAS.CURSO}}                           | {{COLUMN:NOTAS.NOTA|990}}
{{GROUP_END_N1:NOTAS.ALUMNO}}Promedio            | {{AVG:NOTAS.NOTA|990.00}}  | {{COUNT:NOTAS.CURSO}} cursos
{{GROUP_END_N2:NOTAS.AULA}}Promedio del aula     | {{AVG:NOTAS.NOTA|990.00}}
```

La primera fila (sin marca, antes de los grupos) es la cabecera de la tabla y se repite en cada página. `{{PAGE_HEADER:...}}` se extiende a las filas siguientes hasta el detalle: no lo coloque antes de filas `{{GROUP:...}}`.

Imprime: título de columnas (en cada página); «Aula 3B»; el nombre del alumno; sus cursos; «Promedio 14.50 | 4 cursos»; el siguiente alumno…; al terminar el aula, «Promedio del aula». La consulta debe traer las filas ordenadas por aula y alumno (`ORDER BY aula, alumno, curso`): un grupo se abre cada vez que cambia el valor.

#### 13.5.4 Consultas enlazadas (Data Links de Oracle Reports)

Cuando el RDF tiene marcos anidados de varias consultas (Q0 ⊃ Q1 ⊃ Q2), escriba **una sola tabla** sobre la consulta más interna (la del detalle) y use filas `{{GROUP:...}}` para cada consulta padre. Con el RDF cargado, el compilador traduce cada campo del padre a la columna equivalente del detalle por los Data Links, y en las filas de grupo `{{FIELD:...}}` muestra los datos (y fórmulas) de la fila padre correspondiente.

Ejemplo: `Q_AULAS` (aula, tutor) ⊃ `Q_ALUMNOS` (aula, alumno, nombre) ⊃ `Q_NOTAS` (aula, alumno, curso, nota), unidas por aula y alumno.

```
{{GROUP:Q_AULAS.AULA}}Aula {{FIELD:Q_AULAS.AULA}}       | Tutor: {{FIELD:Q_AULAS.TUTOR}}
{{GROUP:Q_ALUMNOS.ALUMNO}}{{FIELD:Q_ALUMNOS.NOMBRE}}
{{COLUMN:Q_NOTAS.CURSO}}                                | {{COLUMN:Q_NOTAS.NOTA|990}}
{{GROUP_END_NO_BREAK:Q_ALUMNOS.ALUMNO}}Promedio         | {{AVG:Q_NOTAS.NOTA|990.00}}
```

La tabla recorre `Q_NOTAS`; cada aula y cada alumno salen una vez, con sus notas debajo y el promedio al final de cada alumno, todo intercalado como en el reporte original. Si escribe una fila `{{COLUMN:...}}` por consulta, en cambio, cada consulta se imprime como una sección completa, una debajo de otra (todas las aulas, luego todos los alumnos, luego todas las notas), no intercaladas.

#### 13.5.5 Qué se muestra y qué se oculta

Primero, el SQL: la tabla solo imprime lo que la consulta del detalle devuelve. Un grupo sin filas en el SQL no existe, y filtrar en el `WHERE` es la forma más simple de ocultar datos. Las marcas siguientes sirven cuando el SQL **sí** trae las filas pero algunas no deben imprimirse (como los disparadores de formato de Reports).

| Marcador | Dónde | Efecto |
|---|---|---|
| `{{SHOW_IF:Q.A, Q.B}}` | Fila de detalle | La fila se imprime si **alguna** de esas columnas es distinta de 0 y no nula. Sus valores igual cuentan en los totales |
| `{{SHOW_IF:Q.A, Q.B}}` | Fila `{{GROUP:...}}` | El grupo se imprime si la **suma** de alguna de esas columnas dentro del grupo es distinta de 0; si no, desaparece completo (encabezado, subgrupos, filas y cierres) |
| `{{HIDE_EMPTY}}` | Fila `{{GROUP:...}}` | Si al grupo no le queda ninguna fila visible, desaparece completo. Sin la marca, el grupo se imprime aunque esté vacío |
| `{{SHOW_EMPTY}}` | Fila `{{GROUP:...}}` de la consulta padre directa (Data Links) | Las filas padre **sin** filas hijas también se imprimen (encabezado y cierre con totales en 0), como un marco padre de Reports sin hijos |

Varias marcas `SHOW_IF` en la misma fila deben cumplirse todas. `SHOW_EMPTY` no se combina con `HIDE_EMPTY` ni `SHOW_IF` en la misma fila, y requiere el RDF cargado: su fila `{{GROUP:...}}` debe agrupar exactamente por las columnas que unen el detalle con su consulta padre.

Ejemplo 1 — no imprimir cursos sin nota ni sus consecuencias: un alumno sin ninguna nota desaparece, y un aula sin alumnos con nota también (como el disparador `if :nota = 0 then return (FALSE)` en los marcos de Reports):

```
{{GROUP:NOTAS.AULA}}{{HIDE_EMPTY}}Aula {{FIELD:NOTAS.AULA}}
{{GROUP:NOTAS.ALUMNO}}{{HIDE_EMPTY}}{{FIELD:NOTAS.ALUMNO}}
{{SHOW_IF:NOTAS.NOTA}}{{COLUMN:NOTAS.CURSO}}             | {{COLUMN:NOTAS.NOTA}}
{{GROUP_END_NO_BREAK:NOTAS.ALUMNO}}Promedio               | {{AVG:NOTAS.NOTA|990.00}}
```

Ejemplo 2 — el aula se imprime siempre (aunque quede vacía); un alumno solo si la suma de sus notas no es 0:

```
{{GROUP:NOTAS.AULA}}Aula {{FIELD:NOTAS.AULA}}
{{GROUP:NOTAS.ALUMNO}}{{SHOW_IF:NOTAS.NOTA}}{{FIELD:NOTAS.ALUMNO}}
{{COLUMN:NOTAS.CURSO}} | {{COLUMN:NOTAS.NOTA}}
```

Ejemplo 3 — con consultas enlazadas, listar también a los alumnos que todavía no tienen notas (padres sin hijos):

```
{{GROUP:Q_AULAS.AULA}}Aula {{FIELD:Q_AULAS.AULA}}
{{GROUP:Q_ALUMNOS.ALUMNO}}{{SHOW_EMPTY}}{{FIELD:Q_ALUMNOS.NOMBRE}}
{{COLUMN:Q_NOTAS.CURSO}}                         | {{COLUMN:Q_NOTAS.NOTA}}
{{GROUP_END_NO_BREAK:Q_ALUMNOS.ALUMNO}}Cursos    | {{COUNT:Q_NOTAS.CURSO}}   <- 0 para quien no tiene notas
```

Configuración equivalente en el proyecto (para toda la tabla, sin tocar el Word): `"visibility": {"NOTAS": {"all_any": [["NOTA"]], "hide_empty_groups": true}}`. Las marcas del Word tienen la ventaja de decidir grupo por grupo y quedar a la vista en la plantilla.

**Disparadores del RDF.** Al validar con el RDF cargado, el resumen «CÓDIGO DE ORACLE REPORTS» lista cada disparador de formato o filtro de grupo que oculta datos y en qué regla se convirtió. Los que no se pudieron convertir aparecen como `LAYOUT-REPORTS-020`, con su código PL/SQL, para declararlos con `SHOW_IF`/`HIDE_EMPTY` o en el SQL. Los disparadores que nunca devuelven FALSE (por ejemplo, solo cambian colores) no se informan.

#### 13.5.6 Páginas, bloques y texto largo

| Marcador | Dónde | Efecto |
|---|---|---|
| `{{KEEP}}` … `{{KEEP_END}}` | Párrafos del cuerpo o celdas de tablas (en tablas de datos: filas del encabezado, del cierre de grupo o del pie) | El bloque se imprime completo en una hoja: si no cabe en lo que queda, pasa entero a la siguiente |
| `{{REPORT_BOTTOM}}` | Al comienzo de un párrafo del cuerpo | Ese párrafo y todo lo que sigue van al pie de la última hoja |
| `{{WRAP}}` | En una celda | El texto continúa en varias líneas aunque el campo de Reports sea de alto fijo |

Ejemplo — las firmas del acta de notas nunca quedan partidas entre dos hojas:

```
{{KEEP}}
Lima, {{GENERATED_AT|DD/MM/YYYY}}
[tabla de firmas: {{FIELD:NOTAS.TUTOR}} | {{FIELD:DIRECTOR}}]
{{KEEP_END}}
```

#### 13.5.7 Errores frecuentes de estas marcas

| Código | Causa | Solución |
|---|---|---|
| LAYOUT-TOKEN-005 | `GROUP_END`, `SUM`, `AVG` o `COUNT` en la fila de detalle | Mover el cierre o el total a la fila siguiente al detalle |
| LAYOUT-TOKEN-006 | Total de otra consulta en una tabla (por ejemplo, un CS_ de Reports) | Usar `{{FIELD:...}}`: el motor lo calcula como en Reports |
| LAYOUT-TABLE-007 | Cierres anidados mezclados o desordenados | Usar `GROUP_END_N1`, `N2`… de adentro hacia afuera, uno por fila |
| LAYOUT-TABLE-008 | Tabla `GROUP_BOTTOM`/`KEEP_BOTTOM` mal ubicada, contenido después de ella sin el párrafo de cierre, o un párrafo `{{GROUP_END:...}}` que no repite el marcador de la tabla anterior | Repetir en el párrafo el mismo marcador de la tabla (tipo y columna) y ubicarlo después de la tabla de cierre |
| LAYOUT-TOKEN-011 | Marcador con una sola llave, por ejemplo `{KEEP}`: se imprimiría como texto | Escribirlo con dos llaves: `{{KEEP}}`; `--corregir` lo arregla |
| LAYOUT-KEEP-001…005 | `KEEP` en la fila de detalle o en el encabezado/pie de página, sin cerrar (en una tabla de datos, abierto y cerrado en secciones distintas), anidado, con una tabla de datos dentro o cruzando `REPORT_BOTTOM` | Ver el mensaje; cada `{{KEEP}}` necesita su `{{KEEP_END}}` en el cuerpo |
| LAYOUT-SHOWIF-001 | `SHOW_IF`, `HIDE_EMPTY` o `SHOW_EMPTY` fuera de una tabla de datos o en una fila que no corresponde | `SHOW_IF` en el detalle o en una fila `{{GROUP:}}`; `HIDE_EMPTY`/`SHOW_EMPTY` solo en filas `{{GROUP:}}` |
| LAYOUT-SHOWIF-002 | `SHOW_IF` sin columnas, con un nombre inválido o con una columna de otra consulta | `CONSULTA.COLUMNA` de la consulta de la tabla, separadas por comas |
| LAYOUT-SHOWIF-003 | `SHOW_EMPTY` sin RDF, en un grupo que no es el padre directo del detalle, o junto a `HIDE_EMPTY`/`SHOW_IF` | Colocarlo en la fila `{{GROUP:}}` de la consulta padre directa |
| LAYOUT-REPORTS-020 | Disparador del RDF que oculta datos y no se convirtió | Trasladarlo con `SHOW_IF`/`HIDE_EMPTY` o al SQL; el aviso muestra su código |

### 13.6 Tablas laterales con continuación explícita

En modo layout se pueden imprimir tablas independientes en dos o tres columnas con anchos definidos. Cada tabla conserva su columna y espera automáticamente a la tabla anterior de esa misma columna. La etiqueta AFTER permite esperar además a una tabla vecina. El contenido posterior al grupo comienza debajo de todas sus tablas.

Escriba las directivas en párrafos propios del cuerpo, fuera de tablas. Con esta alternativa, las tablas siguen separadas y en orden de declaración en Word; el motor interpreta las etiquetas para colocarlas al costado en el PDF. También puede diseñarlas con columnas nativas de Word, según la sección 13.7. No use tablas flotantes ni anidadas.

- `{{COLUMNS:80,80|6}}`: abre dos columnas de 80 mm, separadas por 6 mm.
- `{{COLUMNS:50,50,50|5}}`: abre tres columnas de 50 mm, separadas por 5 mm.
- `{{TABLE:A|1}}`: la siguiente tabla se llama A y ocupa la columna 1.
- `{{TABLE:C|2}}{{AFTER:A}}`: la siguiente tabla se llama C, ocupa la columna 2 y espera además al final de A.
- `{{COLUMNS_END}}`: cierra el grupo; el contenido normal espera a todas sus tablas.

Los anchos y la separación se expresan en milímetros; use punto para los decimales. Su suma debe caber entre los márgenes. El ancho real y la sangría de cada tabla deben caber en su columna: el motor no reduce la tabla automáticamente.

#### Ejemplo con espacio debajo de una tabla corta

Cada línea entre corchetes representa una tabla real de Word; no escriba esos corchetes como texto del documento.

```
{{COLUMNS:80,80|6}}
{{TABLE:A|1}}
[tabla A: detalle de movimientos]
{{TABLE:B|2}}
[tabla B: resumen corto]
{{TABLE:C|2}}{{AFTER:A}}
[tabla C: observaciones]
{{COLUMNS_END}}
Texto posterior al conjunto
```

A y B comienzan a la misma altura. C queda en la columna de B, pero empieza cuando hayan terminado A y B. Si B es más corta que A, queda un espacio debajo de B hasta el final de A. Si B es más larga, C espera a B. Para comenzar C apenas termine B, omita AFTER. El texto posterior espera a A, B y C.

Si una tabla ocupa varias páginas, cada columna continúa sobre las mismas hojas del PDF. La comparación del final incluye el número de página y la altura dentro de esa página. Las tablas de datos conservan sus encabezados repetidos, grupos y totales; una columna corta no obliga a la otra a saltar de página. La vista previa HTML muestra la distribución con datos ficticios; la paginación definitiva se comprueba en Oracle.

#### Referencias permitidas y validación

- Identificadores únicos dentro del grupo, de hasta 30 caracteres: letra inicial y luego letras ASCII, dígitos o guion bajo. Use mayúsculas. Se pueden reutilizar en otro grupo.
- AFTER se escribe junto con TABLE en el mismo párrafo y solo puede apuntar a la última tabla ya declarada de una columna inmediatamente vecina del mismo grupo. Con tres columnas, 1 y 3 no son vecinas. La tabla anterior de la propia columna ya se espera automáticamente.
- No se admiten referencias adelantadas, circulares, a tablas anteriores que ya dejaron de ser las últimas de su columna, ni a otros grupos.
- Dentro del grupo solo se admiten tablas identificadas, directivas y párrafos vacíos, que conservan su altura en su columna. Con COLUMNS, el espacio pertenece a la última columna indicada por TABLE; al inicio, a la primera. Con columnas nativas se usa la columna de Word. Las directivas y los saltos estructurales no ocupan altura. Incluya los títulos y etiquetas dentro de sus tablas. Cada tabla identificada puede contener una sola consulta de detalle.
- Solo en el cuerpo; sin grupos COLUMNS anidados, sin KEEP alrededor y sin REPORT_BOTTOM/bottom_anchor ni cierres externos GROUP_BOTTOM asociados a esas tablas.
- LAYOUT-SIDE-001 identifica una dimensión, ubicación, referencia o cierre inválido; el mensaje indica la corrección necesaria. Las plantillas sin estas directivas conservan su flujo normal.

#### Instalación y pruebas

Instale `sql/modo_layout/install.sql` y compruebe que RPT_PDF y RPT_LAYOUT estén VALID. Esta entrega requiere actualizar ambos paquetes por los estilos de borde (sección 13.8). Un motor anterior ignoraría las columnas y apilaría las tablas. Recompile después de cambiar el Word.

Ejecute `python -m pytest tests/test_side_layout.py -q` para la validación local y `python -m pytest tests/test_side_layout_oracle.py -q` para comprobar posiciones, páginas, cabeceras y totales del PDF real. Estas últimas pruebas requieren oracledb y una conexión a un esquema de pruebas con los paquetes actualizados; sin conexión se omiten. La guía de objetos de base de datos explica su configuración. Complete también la aceptación en APEX.

### 13.7 Diseñar las columnas directamente en Word

Puede definir dos o tres columnas con Disposición > Columnas > Más columnas, colocar las tablas visualmente en ellas y mantener TABLE y AFTER explícitos. El compilador toma de Word los anchos y las separaciones, incluidos los anchos distintos y las separaciones distintas entre columnas. Traduce el resultado a los mismos bloques laterales que la sección 13.6; no requiere otro formato de proyecto ni otro motor PDF.

#### Pasos en Word

1. Si hay contenido de ancho completo antes del grupo, inserte un salto de sección Continuo y configure dos o tres columnas en la sección nueva. Mantenga papel, orientación, márgenes, distancias de encabezado/pie y encabezados/pies vinculados.
2. Escriba `{{TABLE:A}}` en un párrafo propio e inserte la tabla A. Cada tabla necesita su identificador, incluso cuando su posición se ve en Word.
3. Para pasar a la segunda columna, inserte un salto de columna explícito en un párrafo propio, fuera de tablas: Disposición > Saltos > Columna. No espere a que el texto desborde automáticamente.
4. Escriba `{{TABLE:B}}` e inserte B. Después escriba `{{TABLE:C}}{{AFTER:A}}` en un mismo párrafo e inserte C para que permanezca debajo de B y espere también a A.
5. Para volver al ancho completo, inserte otro salto de sección Continuo y configure una columna en la sección nueva. El contenido siguiente esperará a todas las tablas del grupo.

En una sección nativa puede escribir TABLE sin número de columna: el compilador lo deduce de los saltos explícitos. También se admite `{{TABLE:A|1}}`, pero el número debe coincidir con la columna indicada por esos saltos. TABLE sigue siendo obligatorio y AFTER conserva las reglas de vecindad y espera de la sección 13.6. El final de la sección cierra automáticamente el grupo; no escriba COLUMNS ni COLUMNS_END en esa sección.

#### Límites del diseño visual

La posición horizontal procede de Word; las alturas, los espacios de espera y las páginas del PDF se calculan con los datos reales. El compilador no deduce columnas a partir del desbordamiento automático, las posiciones guardadas por Word ni los saltos que Word calcula al abrir el archivo. Una sección de tres columnas necesita un salto explícito para pasar de la primera a la segunda y otro para pasar a la tercera.

Los saltos de columna deben estar solos en sus párrafos, sin texto ni tablas. No inserte saltos de página dentro del grupo ni más saltos de columna que los disponibles. No se admite la línea separadora de columnas ni el orden de derecha a izquierda. Dentro del grupo siguen permitidas únicamente tablas identificadas, sus directivas y párrafos vacíos; se mantienen los límites de consultas, referencias vecinas, KEEP, REPORT_BOTTOM y GROUP_BOTTOM.

Solo se amplía la restricción de sección única para estas secciones continuas con columnas. No se admiten otros cambios de página, orientación, márgenes ni encabezados entre secciones. Las plantillas existentes con COLUMNS/COLUMNS_END siguen siendo válidas; puede usar ambas alternativas en grupos distintos, sin mezclarlas dentro de una misma sección de columnas nativas.

LAYOUT-SIDE-002 identifica configuraciones de columnas o saltos de Word inválidos. LAYOUT-SIDE-001 sigue identificando problemas de TABLE, AFTER o del ancho de una tabla. Las pruebas locales verifican columnas iguales y distintas, separaciones, transiciones, contradicciones y preservación de los índices de revisión de marcadores. La prueba Oracle compara las posiciones del PDF obtenido con columnas nativas y con etiquetas equivalentes; requiere la conexión de pruebas descrita en la guía de objetos de base de datos.

### 13.8 Bordes punteados y otros estilos

El modo layout conserva el tipo, grosor y color de cada lado de las celdas, tanto en tablas de maquetación como de datos y en las tablas de encabezado/pie. En Word seleccione las celdas y use Diseño de tabla > Bordes > Bordes y sombreado para escoger el estilo, el ancho y el color y aplicarlos a los lados deseados.

| Estilo de Word | Código del estilo |
|---|---|
| Continuo | single; thick conserva el grosor de Word |
| Puntos redondos | dotted |
| Guiones | dashed |
| Guiones con separación corta | dashSmallGap |
| Punto y raya | dotDash |
| Dos puntos y raya | dotDotDash |
| Doble | double |
| Triple | triple |
| Sin borde | nil o none |

Cada lado puede tener un estilo distinto. Se admiten también los bordes internos de la tabla y los de su estilo base; un borde directo de celda prevalece, incluido Sin borde. Para una línea separadora use el borde inferior de una tabla de una celda. Esta ampliación no incluye formas, bordes de página/párrafo ni diagonales.

El grosor se expresa en puntos. En dobles y triples representa el ancho total de trazos y espacios; para distinguirlos con claridad, use al menos 1.5 pt y 2.5 pt, respectivamente, según el original. Los puntos y guiones escalan con el grosor. Los patrones del PDF son una representación normalizada, no una copia exacta de los espaciados internos de Word.

El JSON conserva `[grosor_pt, color_RGB]` para un borde continuo y agrega el estilo como tercer elemento cuando hace falta: `[0.75,"000000","dotted"]` o `[1.5,"003366","double"]`. Las plantillas antiguas de dos elementos siguen funcionando. El prompt de IA permite usar `borde(celda, abajo=(0.75, NEGRO, "dotted"))` y `caja(celda, ancho=1.5, estilo="double")`.

Los estilos decorativos no admitidos, como wave, doubleWave, relieves y combinaciones thinThick, se aproximan a continuo con LAYOUT-BORDER-001. Un color inválido pasa a negro con LAYOUT-BORDER-002. La vista previa muestra puntos, guiones y dobles; aproxima a guiones los patrones punto-raya y a doble el triple. Revise esos patrones en el PDF real de Oracle.

El modo simple con APEX_DATA_EXPORT conserva sus bordes continuos y avisa con DOCX-STYLE-015 si el Word pide otro estilo. Para estos patrones use un proyecto de modo layout. No se cambia automáticamente el modo de un proyecto existente.

Para actualizar Oracle ejecute `sql/modo_layout/install.sql` desde su carpeta. Si actualiza archivos por separado, ejecute `rpt_pdf.pks`, `rpt_pdf.pkb` y `rpt_layout.pkb`, en ese orden, y compruebe que los paquetes estén VALID. La nueva opción p_style de RPT_PDF.LINE es opcional: las llamadas anteriores siguen siendo válidas. Recompile los reportes para incorporar los estilos del Word.

Las pruebas locales están en `tests/test_border_styles.py`. Con los paquetes actualizados y la conexión de pruebas configurada, ejecute `python -m pytest tests/test_border_styles_oracle.py -q` para comprobar los patrones PDF, los trazos horizontales/verticales y la compatibilidad con bordes anteriores. Sin Oracle se omiten; la aceptación del PDF real sigue pendiente.

### 13.9 Imágenes de Static Application Files

Los logos, encabezados, firmas, sellos y fondos se guardan en la aplicación APEX, en Shared Components > Static Application Files. El Word solo indica dónde va cada imagen y de qué tamaño. El compilador nunca copia al paquete la imagen que trae el Word: al generar el PDF, el package lee el archivo de la aplicación. Por eso, para cambiar un logo o un sello basta con reemplazar el archivo en APEX con el mismo nombre, sin recompilar el reporte.

Estado (diciembre de 2026): el compilador ya acepta y valida las imágenes, y RPT_PDF ya sabe dibujarlas. Falta la versión de RPT_LAYOUT que las coloca en el PDF. Hasta instalarla, no publique reportes que tengan imágenes.

#### Cómo se pone una imagen en el Word

1. Insertar > Imágenes: inserte una copia del archivo, o cualquier imagen provisional, donde debe ir.
2. Ajuste su tamaño en Word. Es el tamaño máximo que tendrá en el PDF.
3. Elija el ajuste de texto (Formato de imagen > Ajustar texto) según la tabla siguiente.
4. Clic derecho en la imagen > Ver texto alternativo, y escriba `static:` seguido del nombre exacto del archivo en Static Application Files, con sus espacios, mayúsculas y extensión. Por ejemplo: `static:SELLO CARTA.jpg`.

| Quiero que la imagen… | Ajuste en Word | Ejemplos |
|---|---|---|
| Ocupe su lugar en el párrafo o la celda y se adapte a la celda | En línea con el texto | Logos, encabezados, firmas |
| Flote encima, con su tamaño exacto, aunque se salga de la celda | Delante del texto | Sellos sobre la firma |
| Quede de fondo, debajo de todo el texto | Detrás del texto | Membretes y fondos de hoja |

Una imagen «En línea con el texto» funciona como una letra muy grande: ocupa espacio y empuja el texto. Una imagen «Delante del texto» o «Detrás del texto» flota: no ocupa espacio y se ubica con una posición. En Diseño > Posición, la posición horizontal puede ser relativa a Columna, Margen o Página, y la vertical, a Párrafo, Margen o Página. Con «Mover objeto con texto» marcado, Word la mide desde el párrafo y la imagen acompaña a ese párrafo en el PDF. Dentro de una celda, con «Diseño en celda de tabla» marcado, la columna es la celda.

#### Dónde sale: las mismas marcas de siempre

Una imagen pertenece al párrafo o a la celda donde está en el Word (si flota, al párrafo donde está su ancla). Por eso obedece las mismas marcas que el texto, sin marcas especiales:

| Dónde está la imagen en el Word | Dónde sale en el PDF |
|---|---|
| Encabezado o pie de página | En todas las hojas |
| En un párrafo después de `{{REPORT_BOTTOM}}` | Al pie de la última hoja |
| Entre `{{KEEP}}` y `{{KEEP_END}}` | El bloque completo, con la imagen, en una sola hoja |
| En la tabla `{{GROUP_BOTTOM:...}}` o `{{KEEP_BOTTOM:...}}` | Al pie de cada grupo |
| En una fila con `{{ROW_IF:...}}`, `SHOW_IF` o `HIDE_EMPTY` | Solo si esa fila o ese grupo se imprime |
| En un párrafo normal del cuerpo | Donde le toque en el recorrido |

Una imagen flotante que sobresale de su párrafo se tiene en cuenta al decidir el salto de hoja: nunca queda cortada entre dos hojas.

#### Tamaño dentro de una celda

- El tamaño puesto en Word es el máximo. La imagen nunca se agranda, porque se vería pixelada; si debe llenar la celda, póngala de ese ancho en Word.
- Una imagen «En línea con el texto» más ancha que el espacio útil de su celda (el ancho menos los márgenes de la celda y la sangría) se achica proporcionalmente hasta caber. En una fila de alto «Exactamente», también se achica hasta caber en ese alto; con alto automático o «Al menos», la fila crece como con el texto.
- Fuera de las tablas, el límite es el ancho entre márgenes o el de su columna lateral.
- Si el archivo real tiene otras proporciones que la imagen del Word, se encaja en el recuadro sin deformarse, con la alineación del párrafo (izquierda, centro o derecha) y la alineación vertical de la celda.

#### Sellos «Delante del texto»

Un sello «Delante del texto» no se achica para caber en su celda, por estas razones:

- Un sello suele ir a propósito sobre la línea de firma y cruzando el borde de la celda, como un sello estampado sobre el papel. Achicarlo cambiaría el diseño.
- El tamaño de un sello importa: si mide 4 cm en Word, mide 4 cm en el PDF.
- Su posición se mide desde la celda; achicarlo desplazaría su centro.
- En Word tampoco se achica: el PDF queda igual que el Word.

Si un sello debe quedar dentro de su celda, póngalo «En línea con el texto».

Los sellos y firmas escaneados suelen ser JPEG sobre fondo blanco. Una imagen «Delante del texto» se dibuja en modo Multiplicar: el blanco del archivo no tapa la línea de firma ni el texto de abajo, y la tinta se ve como un sello real sobre el papel. No hace falta preparar los archivos con transparencia.

#### Nombre del archivo desde los datos

El Texto alternativo admite `{{FIELD:...}}` para que el archivo dependa de los datos, por ejemplo la firma de cada departamento: `static:firma_{{FIELD:DEPARTAMENTO}}.jpg` o `static:{{FIELD:FIRMAS.ARCHIVO}}`. En la fila de detalle de una tabla de datos, un campo de su consulta toma el valor de cada fila, como en el texto. No se admiten otras marcas en el nombre.

#### Formatos admitidos

- JPEG (`.jpg`, `.jpeg`): de base o progresivo, en color, en grises o CMYK. El archivo se guarda en el PDF tal cual, sin recomprimir, una sola vez aunque aparezca en todas las hojas.
- Una foto que la cámara guardó «girada» (orientación EXIF) se rechaza: el PDF no aplica esa rotación. Ábrala en un editor, gírela, guárdela y súbala de nuevo.
- PNG, GIF, SVG y WebP todavía no se admiten.
- En Word no gire, voltee ni recorte la imagen: haga esos cambios en el archivo de Static Application Files.

#### Errores del compilador

| Código | Causa | Solución |
|---|---|---|
| LAYOUT-IMAGE-001 | La imagen no tiene `static:` en el Texto alternativo; es una forma, un gráfico o un SmartArt; está girada, volteada o recortada; usa otro ajuste de texto (Cuadrado, Estrecho, Transparente, Arriba y abajo); o su posición es relativa a la línea, a un margen interior o exterior | Siga el mensaje: escriba `static:archivo` o cambie el ajuste o la posición en Word |
| LAYOUT-IMAGE-002 | El nombre del archivo tiene marcas distintas de `{{FIELD:...}}` (o `{{COLUMN:...}}` en una fila de datos) | Deje solo texto y `{{FIELD:...}}` |
| LAYOUT-IMAGE-003 | Imagen flotante anclada al párrafo que solo tiene `{{GROUP_BOTTOM:...}}` | Arrastre su ancla a un párrafo con contenido de la tabla de cierre |
| LAYOUT-IMAGE-004 | Imagen en un párrafo de espacio entre columnas laterales | Póngala dentro de una de las tablas de las columnas |
| LAYOUT-IMAGE-005 | Imagen dentro de un hipervínculo, un campo o un contenido que el modo layout no lee | Muévala a un párrafo o a una celda |

El modo simple sigue rechazando las imágenes.
