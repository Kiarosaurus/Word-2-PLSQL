# Herramientas de Studio

Studio permite crear un Word inicial desde un RDF/XML de Oracle Reports o desde un conjunto de consultas SQL. El Word inicial incluye encabezado, pie, tablas y marcadores de datos. Revise su diseño y sus cálculos antes de llevarlo a APEX.

## Comandos

- `apex-report-compiler proyecto crear --reports ruta/reporte.rdf --pagina 42` genera el Word inicial e importa el modelo.
- `apex-report-compiler proyecto crear --nombre INVENTARIO --consulta MATERIALES=materiales.sql` genera el Word desde SQL.
- `apex-report-compiler studio-preview --project ruta/reporte --abrir` abre la vista previa con datos ficticios.

El `.rdf` binario requiere el conversor de Oracle Reports. Un XML exportado se puede usar directamente. El contrato está en [la referencia técnica](../tools/doc_sources/MANUAL_TECNICO.md).
