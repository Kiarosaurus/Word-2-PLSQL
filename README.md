# Compilador de reportes APEX

Convierte plantillas Word y consultas Oracle en reportes PDF para ejecutar en APEX 24.2. Para abrir la herramienta en Windows, ejecute `Abrir compilador.bat`.

| ¿Qué quiere hacer? | Dónde empezar |
|---|---|
| Crear o migrar un reporte y publicarlo en APEX | [Manual de uso](docs/Manual_de_uso.md) · [Versión Word ilustrada](docs/Manual_de_uso.docx) |
| Dar a una IA el contexto del compilador para consultarla o pedirle cambios | [Guía para IA](docs/Guia_IA.md) |
| Instalar los motores en la base de datos | [sql/README.md](sql/README.md) |
| Ver un reporte de ejemplo que usa todos los marcadores | [demo](demo/README.md) |

En la biblioteca del compilador, el botón **?** da acceso al manual, a la guía y a los prompts para preparar el Word:

- [Migrar un reporte con capturas de Oracle Reports](docs/PROMPT_IA_PLANTILLA.txt)
- [Crear un reporte desde una idea](docs/PROMPT_IA_NUEVO_REPORTE.txt)

Para instalar en un equipo sin conexión, consulte [Instalar sin Internet](docs/Manual_de_uso.md#11b--sin-internet).

## Estructura del repositorio

| Ruta | Contenido |
|---|---|
| `src/corporate_report_compiler/` | Compilador, línea de comandos y aplicación de escritorio. Qué hace cada archivo y por dónde empezar a depurar: [src/README.md](src/README.md). |
| `scripts/` | Lanzadores portables y preparación de dependencias para Windows. |
| `sql/` | Motores reutilizables de Oracle y guía de instalación. |
| `docs/` | Manual, guía para IA, prompts y capturas. |
| `demo/` | Ejemplo ficticio reproducible que se puede compartir. |
| `proyectos/` | Carpeta de trabajo local. Guarda Word, consultas, definiciones, resultados de compilación, versiones y, en `.imagenes/`, la librería de imágenes de **Ajustes**. Git la ignora completa. |

`Abrir compilador.bat` prepara el entorno de Windows y llama a `scripts/launch_app.pyw` para abrir la ventana. `scripts/launch_compiler.py` permite usar la línea de comandos desde una copia del repositorio. `scripts/Preparar dependencias.bat` descarga a `vendor/wheels/` los paquetes de `requirements.txt` para instalar sin Internet. `pyproject.toml` define el paquete y sus puntos de entrada al instalarlo con Python.

Use datos ficticios en documentación, capturas, ejemplos de ayuda y pruebas. Mantenga los nombres de proyectos internos, consultas, esquemas, enlaces de base de datos y resultados reales en `proyectos/` o en otra carpeta fuera del repositorio. Antes del commit, revise las rutas y el contenido preparado con `git diff --cached --name-status` y `git diff --cached`. Al cambiar un Word, PDF o captura de ejemplo, revise también su contenido y metadatos.
