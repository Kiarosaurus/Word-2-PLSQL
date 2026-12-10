# Demo: cuenta_academica

Estado de cuenta ficticio de una alumna de una academia de demostración. Es el **reporte de ejemplo** del compilador.

> 📌 **RECUERDA ·** Usa todos los marcadores de un reporte hecho en Word (solo faltan `AUTO`, `SHOW_EMPTY` y `WRAP`, propios de los reportes importados de Oracle Reports), y los ejemplos **?** de la paleta son recortes suyos.

## El mapa de archivos

| Archivo | Qué es |
|---|---|
| `cuenta_academica.docx` | El Word del reporte. |
| `generado/` | El proyecto (`cuenta_academica.report.json`), una consulta por archivo (`q_*.sql`) y lo que escribe la compilación (`layout.json`, `validation.json`). |
| `rpt_cuenta_academica.sql` | El package del reporte, para SQL Workshop. |
| `apex_process.sql` | El proceso de descarga de la página 71 (items `P71_COD_ALUMNO` y `P71_CON_MORA`). |
| `datos_prueba.sql` | Las tablas de prueba `PRUEBAP_ALUMNO*`: las crea solo si no existen y nunca borra datos. |

> 👁 **OJO ·** La ventana del compilador muestra una copia de trabajo de esta carpeta en `proyectos/demo/cuenta_academica`. Esa copia se renueva sola mientras no se modifique.

## Pruébala y recompílala

1. Puedes descargar el PDF de la demo después de instalarla y ejecutarla en APEX.
2. Después de cambiar el Word o las consultas, recompila y confirma los archivos generados:

```
python -m corporate_report_compiler compilar --project demo/generado/cuenta_academica.report.json
```

> 💡 **CONSEJO ·** Para preparar tu propio reporte, consulta el [manual ilustrado](../docs/Manual_de_uso.md).
