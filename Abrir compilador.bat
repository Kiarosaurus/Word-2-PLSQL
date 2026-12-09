@echo off
rem Abre el Compilador de reportes APEX desde la carpeta donde se encuentre.
rem La primera vez en un equipo nuevo crea .venv e instala python-docx, pywebview, sqlfluff y pywin32.
rem Si existe vendor\wheels (scripts\Preparar dependencias.bat), se instala sin conexion.
setlocal
cd /d "%~dp0"

set "VENV_PY=.venv\Scripts\python.exe"
set "VENV_PYW=.venv\Scripts\pythonw.exe"

"%VENV_PY%" -c "import sys, docx, webview, sqlfluff, win32com.client; sys.exit(sys.version_info < (3, 12))" >nul 2>&1
if not errorlevel 1 goto run

echo Preparando el compilador en este equipo (solo la primera vez)...
set "BASE_PY="
py -3 -c "import sys; sys.exit(sys.version_info < (3, 12))" >nul 2>&1
if not errorlevel 1 set "BASE_PY=py -3"
if not defined BASE_PY (
    python -c "import sys; sys.exit(sys.version_info < (3, 12))" >nul 2>&1
    if not errorlevel 1 set "BASE_PY=python"
)
if not defined BASE_PY goto nopython

%BASE_PY% -m venv --clear .venv
if errorlevel 1 goto failed
if exist "vendor\wheels\" (
    "%VENV_PY%" -m pip install --disable-pip-version-check --quiet --no-index --find-links vendor\wheels -r requirements.txt
) else (
    "%VENV_PY%" -m pip install --disable-pip-version-check --quiet -r requirements.txt
)
if errorlevel 1 goto failed

:run
start "" "%VENV_PYW%" "%~dp0scripts\launch_app.pyw"
exit /b 0

:nopython
echo.
echo No se encontro Python 3.12 o superior.
echo Instalelo desde https://www.python.org/downloads/ marcando "Add python.exe to PATH"
echo y vuelva a abrir el compilador.
pause
exit /b 1

:failed
echo.
if exist "vendor\wheels\" (
    echo No se pudieron instalar las dependencias desde vendor\wheels.
    echo Prepare vendor\wheels con la misma version de Python que este equipo:
    "%VENV_PY%" -c "import sys; print('  Python de este equipo:', sys.version.split()[0])"
    if exist "vendor\wheels\PYTHON_VERSION.txt" (
        <nul set /p "=  Python con que se prepararon: "
        type "vendor\wheels\PYTHON_VERSION.txt"
    )
) else (
    echo No se pudieron descargar las dependencias. Sin Internet, prepare vendor\wheels
    echo con "scripts\Preparar dependencias.bat" en un equipo con conexion y copie esa carpeta.
)
pause
exit /b 1
