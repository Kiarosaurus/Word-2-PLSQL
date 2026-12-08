# Compilador de reportes APEX

Convierte plantillas Word y consultas Oracle en reportes PDF para ejecutar en APEX 24.2. Para abrir la herramienta en Windows, ejecute `Abrir compilador.bat`.

| ¿Qué quiere hacer? | Dónde empezar |
|---|---|
| Crear o migrar un reporte y publicarlo en APEX | [Manual ilustrado de usuario](docs/Manual_de_uso.md) |
| Dar a una IA el contexto del compilador para consultarla o pedirle cambios | [Guía para IA en Markdown](docs/Guia_IA.md) |

En la biblioteca del compilador, el botón **?** da acceso a ambos documentos y a los prompts de creación.

## Prompts para preparar el Word

- [Migrar un reporte con capturas de Oracle Reports](docs/PROMPT_IA_PLANTILLA.txt)
- [Crear un reporte desde una idea](docs/PROMPT_IA_NUEVO_REPORTE.txt)

## Referencia técnica

Los motores de base de datos se instalan según [sql/README.md](sql/README.md). El [índice de mantenimiento](tools/doc_sources/README.md) reúne las fuentes del manual, el contrato del Word, el catálogo de marcadores, los diagnósticos y las verificaciones del motor. La demo (`cuenta_academica`, el reporte de ejemplo que usa todos los marcadores) está en [demo](demo/README.md), fuera de la biblioteca de proyectos.
