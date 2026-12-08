# Demo: cuenta_academica

Estado de cuenta ficticio de una alumna de una academia de demostración. Es el reporte de ejemplo del compilador: usa todos los marcadores de un reporte hecho en Word (solo faltan AUTO, SHOW_EMPTY y WRAP, propios de los reportes importados de Oracle Reports), y los ejemplos (?) de la paleta son recortes suyos.

| Archivo | Qué es |
|---|---|
| `cuenta_academica.docx` | El Word del reporte. Se genera con `python tools/generate_layout_template.py`; no se edita a mano. |
| `generado/` | El proyecto (`cuenta_academica.report.json`), una consulta por archivo (`q_*.sql`) y lo que escribe la compilación (`layout.json`, `validation.json`). |
| `rpt_cuenta_academica.sql` | El package del reporte, para SQL Workshop. |
| `apex_process.sql` | El proceso de descarga de la página 71 (items `P71_COD_ALUMNO` y `P71_CON_MORA`). |
| `datos_prueba.sql` | Las tablas de prueba `PRUEBAP_ALUMNO*`: las crea solo si no existen y nunca borra datos. |
| `ejemplo_cuenta_academica.pdf` | El PDF de referencia, cuando se guarda después de instalar la demo en APEX. |

La ventana del compilador muestra una copia de trabajo de esta carpeta en `proyectos/demo/cuenta_academica`. Esa copia se renueva sola mientras no se modifique.

Después de cambiar el generador o las consultas, recompile con `python -m corporate_report_compiler compilar --project demo/generado/cuenta_academica.report.json` y confirme los archivos generados. Las verificaciones SQL del motor están en `sql/modo_layout/verificacion/`.

Para preparar su propio reporte, consulte el [manual ilustrado](../docs/Manual_de_uso.md).
