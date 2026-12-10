# Los motores de Oracle, para principiantes

Aquí están los objetos de base de datos que dibujan el PDF. Si vas a **preparar un esquema**, **actualizar los motores** o entender **qué se instala dónde**, esta hoja es tu guía.

> 📌 **RECUERDA ·** Esta carpeta solo tiene los **motores comunes**: se instalan **una vez por parsing schema** y los usan **todos** los reportes. Nada de lo que hay aquí pertenece a una página concreta.

## Íconos de esta hoja

| Ícono | Qué significa |
|---|---|
| 📌 RECUERDA | Lo importante, para que no se te pase. |
| 💡 CONSEJO | Un atajo para ahorrarte trabajo. |
| 👁 OJO | Algo que puede confundirte o salir mal. |
| ⚙ DATO TÉCNICO | Detalles para curiosos. Si tienes prisa, sáltalos. |

## ¿Qué se instala una vez y qué por reporte?

| Cuándo | Dónde está | Qué es |
|---|---|---|
| **Una vez por esquema** | `sql\` (esta carpeta) | `RPT_PDF` y `RPT_LAYOUT`: los usan todos los reportes |
| **Por reporte** | `proyectos\<nombre>\rpt_<nombre>.sql` | El package con las consultas y el layout de ese reporte. Se ejecuta en SQL Workshop cada vez que recompilas. |
| **Por reporte** | `proyectos\<nombre>\apex_process.sql` | El código del proceso APEX (entrega directa o Ajax Callback del visor). Se pega en su página al publicar o recompilar. |
| **Solo en pruebas** | `demo\datos_prueba.sql` | Las tablas `PRUEBAP_` del ejemplo `cuenta_academica`. Una vez, solo en el ambiente de pruebas. |

## El mapa de archivos

| Archivo | Para qué sirve |
|---|---|
| `install.sql` | El instalador para SQLcl o SQL*Plus: ejecuta todo en orden. |
| `rpt_zlib.sql` | `RptZlib` (Java): comprime las hojas y prepara los PNG con transparencia. |
| `rpt_pdf.pks` / `rpt_pdf.pkb` | `RPT_PDF`: dibuja el PDF. |
| `rpt_layout.pks` / `rpt_layout.pkb` | `RPT_LAYOUT`: interpreta el layout del Word. |
| `rpt_visor.sql` | `RPT_VISOR`: ver el PDF en una pestaña (`"disposition": "viewer"`). Opcional. |

> ⚙ **DATO TÉCNICO ·** Los archivos `.pks` y `.pkb` son las dos mitades de un package de Oracle: la especificación (lo que ofrece) y el cuerpo (el código). Siempre va primero el `.pks` y después su `.pkb`.

## Instala los motores paso a paso

**Antes de empezar, revisa que tengas:**

- Oracle Database 18c o superior (los motores usan `JSON_OBJECT_T`).
- El mismo parsing schema que usarán los reportes.
- Oracle JVM, solo si vas a usar imágenes PNG. Para JPG no hace falta Java.

No necesitas servidores de impresión ni licencias adicionales.

**Camino A · Con SQLcl o SQL*Plus**, desde la raíz del repositorio:

```
@sql/install.sql
```

**Camino B · Desde APEX**, en **SQL Workshop > SQL Scripts**:

1. Sube y ejecuta, en este orden: `rpt_zlib.sql`, `rpt_pdf.pks`, `rpt_pdf.pkb`, `rpt_layout.pks` y `rpt_layout.pkb`.
2. Abre **Object Browser** y comprueba que los dos packages estén `VALID` y que la clase Java `RptZlib` también lo esté.
3. Si algún reporte usa el visor (`"disposition": "viewer"`), ejecuta además `rpt_visor.sql`, una sola vez y después de los packages.
4. Por cada reporte, ejecuta su `proyectos\<nombre>\rpt_<nombre>.sql` y pega su `apex_process.sql` en la página. Lo explica el [paso 10 del Manual de uso](../docs/Manual_de_uso.md#10--ejecuta-el-reporte-en-apex).

> 👁 **OJO ·** ¿Tu base no tiene Oracle JVM? Omite `rpt_zlib.sql`. `RPT_PDF` compila igual y entrega el PDF sin comprimir y con imágenes JPG, pero no puede dibujar PNG. `rpt_pdf.compression_error` te dice por qué no se comprimió.

> ⚙ **DATO TÉCNICO ·** `rpt_zlib.sql` crea la clase Java que comprime cada hoja del PDF (`/FlateDecode`) y convierte los PNG a los planos RGB y alfa que el PDF incrusta.

### El visor (`rpt_visor.sql`)

Solo hace falta si algún reporte usa `"disposition": "viewer"`. Requiere ORDS habilitado en el esquema. Crea:

| Objeto | Qué hace |
|---|---|
| Tabla `RPT_VISOR_PDF` | Guarda el PDF mientras se ve. |
| Paquete `RPT_VISOR` | Lo guarda y lo entrega. |
| Módulo ORDS `rpt_visor` | La dirección que abre la pestaña. |
| Job `RPT_VISOR_PURGA` | Corre cada 10 minutos y borra los PDF vencidos. |

> 👁 **OJO ·** El visor intenta borrar el PDF al salir de la pestaña (`pagehide` y `sendBeacon`), pero el navegador puede no enviar el aviso. Pasados 10 minutos, ORDS ya no lo entrega y el job lo purga. La URL lleva un token que da acceso al PDF mientras está vigente; `usuario` se guarda, pero no se comprueba al entregarlo.

## Seguridad: lo que nunca debes cambiar

| Regla | Por qué |
|---|---|
| `RPT_PDF`, `RPT_LAYOUT` y cada `RPT_<CÓDIGO>` usan `AUTHID CURRENT_USER`. No los pases a derechos del definidor. | Cada usuario lee solo lo que su esquema le permite. |
| No concedas `EXECUTE` sobre esos packages a `PUBLIC`. | Cualquiera podría generar reportes. |
| El SQL de cada reporte es configuración de Informática y queda compilado en su package. Nunca lo recibas desde un Page Item, URL, JavaScript o archivo de un usuario final. | Evita que alguien ejecute su propio SQL. |
| Los valores variables llegan como binds desde los Page Items declarados en `parameters`. No concatenes valores de sesión ni uses la sustitución `&ITEM.`. | El compilador la rechaza y emite cada `&` como `chr(38)`. |
| No uses nombres reservados de APEX (`APP_USER`, `APP_ID`, `REQUEST`...) como parámetros (`LAYOUT-PROJECT-013`). Para filtrar por el usuario autenticado, usa `SYS_CONTEXT('APEX$SESSION', 'APP_USER')`. | APEX ya usa esos nombres. |
| Da al parsing schema solo los privilegios de lectura indispensables y usa vistas controladas si el reporte abarca datos sensibles. | Menos privilegios, menos riesgo. |
| Protege el proceso APEX de entrega con la autorización de su página o componente; el Ajax Callback del visor necesita la misma. | El PDF tiene la misma confidencialidad que la página. |

> 👁 **OJO ·** La validación `SELECT/WITH` reduce errores, pero no es una barrera de autorización: un `SELECT` puede invocar funciones de base de datos. Revisa el package generado antes de instalarlo.

## Antes de pasar a producción

La revisión local no puede compilar contra la base ni generar un PDF real. Prueba en APEX 24.2:

1. `RPT_PDF`, `RPT_LAYOUT` y el package del reporte en estado `VALID`, sin filas en `USER_ERRORS`.
2. La entrega `attachment` o `inline` desde el proceso de página (*Submit Page*, *Reload on Submit: Always*) y, si corresponde, `viewer` desde el Ajax Callback y ORDS.
3. Page Items `VARCHAR2`, `NUMBER` y `DATE`.
4. Una consulta sin filas, una con muchas filas y una con conversión inválida.
5. Saltos de página, grupos y totales con datos representativos.

## Actualiza los motores

1. Ejecuta de nuevo `install.sql` (o, desde SQL Scripts, los archivos en el orden de arriba).
2. Comprueba que `RPT_PDF` y `RPT_LAYOUT` queden `VALID`.
3. Los reportes ya instalados no necesitan reinstalarse, salvo que la entrega lo indique. Si cambió el compilador, recompila cada reporte y ejecuta su `rpt_<nombre>.sql` nuevo.

## ¿Dónde busco si…?

| Lo que pasa | Empieza en |
|---|---|
| Un package queda `INVALID` | `USER_ERRORS` y el orden de instalación (`.pks` antes que `.pkb`) |
| El PDF sale sin comprimir o sin PNG | `rpt_pdf.compression_error` y si existe la clase Java `RptZlib` |
| El PDF se ve distinto de la Vista previa | `rpt_layout.pkb` frente a `src/corporate_report_compiler/preview.py` |
| El visor no abre el PDF | ORDS habilitado, el módulo `rpt_visor` y la autorización del Ajax Callback |
| Un reporte tarda mucho | La consulta de abajo, desde otra sesión |

> 💡 **CONSEJO ·** Mientras se genera un PDF, `CLIENT_INFO` de `V$SESSION` muestra `RPT_LAYOUT`, la fase y la fórmula que se está calculando. Para seguir un reporte lento desde otra sesión (necesitas acceso a `V$SESSION`):

```
select sid, client_info, event, state, sql_id
  from v$session
 where client_info like 'RPT_LAYOUT %' and status = 'ACTIVE';
```
