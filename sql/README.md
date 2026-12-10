# Objetos de base de datos

## Qué hay en esta carpeta

La carpeta `sql` contiene solo los **motores comunes**: se instalan **una vez por parsing schema** y los usan **todos** los reportes. Nada de lo que hay aquí pertenece a una página concreta.

```
sql\
  install.sql                      instalador para SQLcl o SQL*Plus
  rpt_zlib.sql                     RptZlib (Java): comprime hojas y prepara PNG con transparencia
  rpt_visor.sql                    RPT_VISOR: ver el PDF en una pestaña (disposition viewer)
  rpt_pdf.pks / rpt_pdf.pkb        RPT_PDF: dibuja el PDF
  rpt_layout.pks / rpt_layout.pkb  RPT_LAYOUT: interpreta el layout del Word
```

Lo que pertenece a **un solo reporte** vive en su carpeta `proyectos\<nombre>\`:

| Archivo | Qué es | Cuándo se instala |
|---|---|---|
| apex_process.sql | Código del proceso APEX: entrega directa o Ajax Callback del visor | Se pega en APEX al publicar o recompilar el reporte |
| rpt_<nombre>.sql | Package del reporte: sus consultas y su layout | En SQL Workshop cada vez que se recompila |
| `demo/datos_prueba.sql` | Tablas `PRUEBAP_` del ejemplo `cuenta_academica` | Una vez, solo en el ambiente de pruebas |

Los archivos `.pks` y `.pkb` son las dos mitades de un package de Oracle: la especificación (lo que ofrece) y el cuerpo (el código). Se instala primero el `.pks` y después su `.pkb`.

```flujo
# Figura 1. Qué se instala una vez y qué por reporte
Una vez por esquema | sql\ | RPT_PDF y RPT_LAYOUT: los usan todos los reportes
Por reporte | proyectos\<nombre>\rpt_<nombre>.sql | package con las consultas y el layout de ese reporte
Por reporte | proyectos\<nombre>\apex_process.sql | se pega en el proceso de descarga de su página
```

## Controles de seguridad obligatorios

- RPT_PDF, RPT_LAYOUT y cada `RPT_<CÓDIGO>` usan `AUTHID CURRENT_USER`; no los cambie a derechos del definidor.
- No conceda `EXECUTE` sobre esos packages a `PUBLIC`.
- El SQL de cada reporte es configuración de Informática y queda compilado dentro de su package. Nunca lo reciba desde un Page Item, URL, JavaScript o archivo aportado por un usuario final.
- Los valores variables llegan como binds desde los Page Items declarados en `parameters`. No concatene valores de sesión en el SQL ni use la sustitución `&ITEM.`: el compilador la rechaza y emite cada `&` como `chr(38)`.
- Los nombres reservados de APEX (`APP_USER`, `APP_ID`, `REQUEST`...) no pueden usarse como parámetros (LAYOUT-PROJECT-013). Para filtrar por el usuario autenticado use `SYS_CONTEXT('APEX$SESSION', 'APP_USER')`.
- La validación `SELECT/WITH` reduce errores, pero no convierte SQL arbitrario en una barrera de autorización. Una consulta `SELECT` puede invocar funciones de base de datos. Revise el package generado antes de instalarlo.
- Otorgue al *parsing schema* solo los privilegios de lectura indispensables y use vistas controladas cuando el reporte abarque datos sensibles.
- Mantenga el proceso APEX de entrega protegido por la autorización de página o componente correspondiente; el Ajax Callback del visor necesita la misma autorización.

## Comprobaciones que requieren APEX

La revisión local no puede compilar contra la base ni generar un PDF real. Antes de promover a producción, pruebe en APEX 24.2:

1. RPT_PDF, RPT_LAYOUT y el package del reporte en estado `VALID`, sin filas en `USER_ERRORS`;
2. la entrega `attachment` o `inline` desde el proceso de página (*Submit Page*, *Reload on Submit: Always*) y, si corresponde, `viewer` desde el Ajax Callback y ORDS;
3. Page Items `VARCHAR2`, `NUMBER` y `DATE`;
4. consulta sin filas, con muchas filas y con conversión inválida;
5. saltos de página, grupos y totales con datos representativos.

## Instalación de RPT_PDF y RPT_LAYOUT

Requisitos: Oracle Database 18c o superior (usa `JSON_OBJECT_T`) y el mismo parsing schema que los reportes. Para JPG no necesita Java; para imágenes PNG sí necesita Oracle JVM y `rpt_zlib.sql`. No necesita servidores de impresión ni licencias adicionales.

Con SQLcl o SQL*Plus desde la raíz del repositorio:

```
@sql/install.sql
```

Desde SQL Workshop > SQL Scripts, suba y ejecute en este orden: `rpt_zlib.sql`, `rpt_pdf.pks`, `rpt_pdf.pkb`, `rpt_layout.pks` y `rpt_layout.pkb`. Compruebe en Object Browser que los dos packages están VALID y que la clase Java `RptZlib` también lo está.

`rpt_zlib.sql` crea la clase Java que comprime cada hoja del PDF (`/FlateDecode`) y convierte PNG a los planos RGB y alfa que incrusta el PDF. Requiere Oracle JVM. Sin ella, omita ese archivo: RPT_PDF compila y entrega PDF sin comprimir con imágenes JPG, pero no puede dibujar PNG; `rpt_pdf.compression_error` indica el motivo de la falta de compresión.

`rpt_visor.sql` solo hace falta si algún reporte usa `"disposition": "viewer"`. Crea la tabla `RPT_VISOR_PDF`, el paquete `RPT_VISOR`, el módulo ORDS `rpt_visor` y el job `RPT_VISOR_PURGA`, que corre cada 10 minutos. Requiere ORDS habilitado en el esquema y se ejecuta una sola vez, después de los paquetes. El visor intenta borrar el PDF al salir de la pestaña con `pagehide` y `sendBeacon`; el navegador puede no enviar el aviso. Pasados 10 minutos, ORDS ya no lo entrega y el job lo purga posteriormente. La URL contiene un token que da acceso al PDF durante su vigencia; `usuario` se almacena, pero no se comprueba al entregarlo.

Después, por cada reporte, ejecute su `proyectos\<nombre>\rpt_<nombre>.sql` y pegue su `apex_process.sql` en la página. [Paso 10 del Manual de uso](../docs/Manual_de_uso.md#10--ejecute-el-reporte-en-apex)

## Actualizar los motores

Cuando llegue una versión nueva de los motores, ejecute de nuevo `install.sql` (o, desde SQL Scripts, los archivos en el orden de arriba) y compruebe que RPT_PDF y RPT_LAYOUT queden `VALID`. Los reportes ya instalados no necesitan reinstalarse, salvo que la entrega lo indique; si cambió el compilador, recompile cada reporte y ejecute su `rpt_<nombre>.sql` nuevo.

Mientras se genera un PDF, `CLIENT_INFO` de `V$SESSION` muestra `RPT_LAYOUT`, la fase y la fórmula que se está calculando. Para seguir un reporte lento desde otra sesión (requiere acceso a `V$SESSION`):

```
select sid, client_info, event, state, sql_id
  from v$session
 where client_info like 'RPT_LAYOUT %' and status = 'ACTIVE';
```
