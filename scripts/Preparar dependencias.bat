@echo off
rem Descarga y prepara en vendor\wheels las dependencias del compilador
rem (las de requirements.txt: python-docx, pywebview, sqlfluff, pywin32 y las suyas)
rem para instalarlo en equipos sin conexion. Anota en vendor\wheels\PYTHON_VERSION.txt
rem la version de Python usada: las ruedas solo sirven para esa version.
rem Ejecutelo una vez en un equipo con Internet y con la misma version de Python
rem (3.12 o superior, 64 bits) que tendran los demas. Use una copia limpia del
rem compilador y transfierala con vendor\wheels. "Abrir compilador.bat" la usa sola.
setlocal
pushd "%~dp0.." || exit /b 1

set "BASE_PY="
py -3 -c "import sys; sys.exit(sys.version_info < (3, 12))" >nul 2>&1
if not errorlevel 1 set "BASE_PY=py -3"
if not defined BASE_PY (
    python -c "import sys; sys.exit(sys.version_info < (3, 12))" >nul 2>&1
    if not errorlevel 1 set "BASE_PY=python"
)
if not defined BASE_PY (
    echo No se encontro Python 3.12 o superior.
    popd
    pause
    exit /b 1
)

%BASE_PY% -m pip wheel --disable-pip-version-check -r requirements.txt -w vendor\wheels
if errorlevel 1 (
    echo.
    echo No se pudieron preparar las dependencias. Revise la conexion a Internet.
    popd
    pause
    exit /b 1
)
%BASE_PY% -c "import platform, struct; print(platform.python_version(), str(struct.calcsize('P') * 8) + ' bits')" > vendor\wheels\PYTHON_VERSION.txt
echo.
echo Listo: dependencias en vendor\wheels para Python
type vendor\wheels\PYTHON_VERSION.txt
popd
pause
exit /b 0
