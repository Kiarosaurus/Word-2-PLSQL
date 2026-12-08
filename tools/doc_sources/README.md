# Referencia de mantenimiento

El [inicio del repositorio](../../README.md) ofrece el manual ilustrado y la guía para IA. Los detalles de implementación se consultan aquí.

| Necesidad | Fuente |
|---|---|
| Regenerar y mantener el manual ilustrado | [Fuente del manual](MANUAL.md) y `capturas_manual/` |
| Consultar el funcionamiento y los diagnósticos en detalle | [Referencia técnica](MANUAL_TECNICO.md) y [diagnósticos](DIAGNOSTICOS.md) |
| Ver el contrato, el alcance y los nombres vigentes | [Contrato](CONTRACT.md), [alcance](INFORME_ALCANCE.md) y [marcadores](MARCADORES.md) |
| Mantener recursos de IA | [Guía de contexto](../../docs/Guia_IA.md), [prompt de migración](../../docs/PROMPT_IA_PLANTILLA.txt) y [fuente del prompt nuevo](PROMPT_NUEVO_REPORTE.base.txt) |
| Preparar el esquema y verificar el motor | [Instalación y objetos](SQL_README.md), [rendimiento](RENDIMIENTO.md) y [control de calidad](TEMPLATE_QA.md) |
| Consultas de migración y solución rápida | [Preguntas frecuentes](FAQ_MIGRACION_REPORTS.md), [solución rápida](VEO_X_HAGO_Y.md) y [primer recorrido](GUIA_15_MINUTOS.md) |
| Studio, ejemplos y liberación | [Studio](../../docs/STUDIO_V1.md), [ejemplos de prueba](EXAMPLES_README.md) y [revisión de liberación](RELEASE_REVIEW.md) |

## Regeneración

Ejecute `python tools/build_documentation.py` desde la raíz. El script actualiza el catálogo y los diagnósticos generados y vuelve a crear `deliverables/Manual_de_uso.docx`. El índice del manual se arma con los títulos y los saltos de página de su fuente. Revise que las capturas coincidan con el programa, que los destinos del índice funcionen y que las secciones quepan en su página.

Ejecute `python tools/build_prompts.py` si cambia el texto compartido entre los dos prompts. Para generar la plantilla de pruebas, ejecute `python tools/generate_layout_template.py`. Los datos sintéticos versionados se encuentran en `fixtures/academico/` y las verificaciones de Oracle, en `sql/modo_layout/verificacion/`.

## Auditoría y separación de proyectos

El manual reúne el recorrido de usuario que antes se repartía entre guías de inicio, manual, preguntas frecuentes y ayudas de instalación. La guía para IA reúne el contrato práctico y el proceso para iterar sobre el Word y SQL. Se retiraron las copias Word derivadas de las referencias técnicas. Se conservan sus fuentes Markdown para consultarlas y mantenerlas desde este índice.

Los archivos bajo `proyectos/` son datos de trabajo. El programa, las instrucciones y las pruebas habituales no necesitan los proyectos de esa carpeta. Para documentar pantallas se usa un proyecto ficticio en una carpeta temporal. Los scripts del motor usan datos sintéticos.

Las pruebas opcionales de casos migrados se habilitan con `PRINT_PRIVATE_PROJECT_TESTS=1`. Cada caso recibe una ruta externa en `PRINT_TEST_JERARQUIA`, `PRINT_TEST_FILTROS`, `PRINT_TEST_FORMATO`, `PRINT_TEST_CIERRES`, `PRINT_TEST_FORMULAS`, `PRINT_TEST_FUNCIONES` o `PRINT_TEST_TABLAS_FIJAS` según el escenario. Para la comparación de PDF y la importación binaria se usan `PRINT_TEST_PDF_ORIGINAL`, `PRINT_TEST_PDF_EMITIDO` y `PRINT_TEST_RDF_BINARIO`. Si falta una entrada, se omite el caso correspondiente. Las pruebas conservan las comprobaciones particulares de su escenario.
