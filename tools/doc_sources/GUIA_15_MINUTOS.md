# Su primer reporte en 15 minutos

Esta guía lleva un reporte de Oracle Reports hasta APEX con la ventana de trabajo. Cada paso remite a la sección del Manual de uso donde está el detalle.

## 1. Abrir la ventana

Haga doble clic en **Abrir compilador.bat**, en la carpeta del compilador. La ventana de trabajo se acopla a la derecha de la pantalla y muestra la lista de proyectos de `proyectos\` (Manual, sección 3.3).

## 2. Crear el proyecto

Pulse **Nuevo desde Oracle Reports…** y elija el `.rdf` del reporte (o el `.xml` convertido). Escriba la página APEX de los filtros, por ejemplo 66, y pulse **Crear**. El compilador crea la carpeta `proyectos\P66 - <código>\` con un Word inicial, una consulta por cada consulta del RDF y las fórmulas convertidas.

Si ya tiene el Word, use **Nuevo desde Word…** y elija también el `.rdf` en el mismo diálogo.

## 3. Abrir el Word

Pulse **Abrir Word**. Corrija el diseño en Word y guarde con **Ctrl+S**: la ventana valida sola cada vez que guarda. No hace falta pulsar nada más.

## 4. Leer «Problemas»

Cada tarjeta dice qué pasa, dónde y qué hacer.

- **Ir al lugar en Word** selecciona el párrafo o la celda.
- **Copiar la corrección** copia el marcador corregido, cuando la corrección es inequívoca.
- Si hay varias correcciones, **Aplicar todas al Word** las escribe de una vez (antes guarda una versión).
- Las advertencias no impiden compilar. Los errores sí.

¿No entiende un código? `apex-report-compiler diagnostico <CÓDIGO>` lo explica, y el «Catálogo de diagnósticos» los lista todos.

## 5. Revisar el SQL

En la pestaña **SQL** están las consultas `q_*.sql` y las fórmulas de Reports. Guarde con **Ctrl+S**. Lo subrayado en rojo es lo que Oracle rechazaría al instalar el package (Manual, sección 3.3.1).

Si el reporte usa un DB link, todas las tablas y funciones deben tenerlo. La pestaña **Proyecto › Tablas y funciones** se lo pone a las que falten (Manual, sección 3.3.4).

## 6. Mirar la vista previa

En **Vista previa**, use **Normal** para ver el diseño y **Estrés** para ver qué se corta con textos largos y muchas filas. Los datos son inventados: la paginación definitiva se comprueba en APEX (Manual, sección 3.3.2).

## 7. Compilar

Pulse **Compilar**. Se generan `rpt_<código>.sql` (el package del reporte) y `apex_process.sql` (el proceso de la página), y se guarda una versión válida. Pulse **Copiar el proceso APEX**.

## 8. Llevarlo a APEX

1. Ejecute `rpt_<código>.sql` en la base (SQL Scripts o SQLcl; no en SQL Commands).
2. Cree los Page Items que lista el proceso.
3. Pegue el proceso donde dicen sus primeras líneas: en los reportes migrados, un Ajax Callback con el JavaScript del botón.
4. Pruebe con un usuario autorizado y con otro no autorizado.

La pestaña **Proyecto › Instrucciones para APEX** muestra estos pasos con los nombres reales del reporte (Manual, sección 13.3).

## 9. Si algo falla

Busque el síntoma en «Veo X → hago Y». Las dudas típicas de la migración están en «Preguntas frecuentes de la migración desde Oracle Reports».
