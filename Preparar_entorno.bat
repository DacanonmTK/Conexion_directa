@echo off
rem Prepara el entorno: descarga las librerias a la carpeta libs (requiere
rem internet, una sola vez) y, si el Python de este equipo es la version
rem destino, las instala desde ahi. Despues todo funciona offline.
rem
rem PY_DESTINO: version de Python donde se ejecutara la herramienta, sin
rem punto (313 = Python 3.13 de 64 bits). Las versiones de requirements.txt
rem estan fijadas para esa version. Para otra, cambie el valor de abajo.
setlocal
cd /d "%~dp0"
if not defined PY_DESTINO set "PY_DESTINO=313"

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] No se encontro Python en el PATH. Instale Python 3.13 de 64 bits y vuelva a ejecutar.
    pause
    exit /b 1
)
for /f %%v in ('python -c "import sys;print(f'{sys.version_info[0]}{sys.version_info[1]}')"') do set "PY_LOCAL=%%v"
echo Python de este equipo: %PY_LOCAL%   Python destino: %PY_DESTINO%

if not exist libs mkdir libs

echo.
echo [1/2] Descargando librerias a la carpeta libs...
python -m pip download -r requirements.txt -d libs --only-binary=:all: --platform win_amd64 --python-version %PY_DESTINO% --implementation cp
if errorlevel 1 (
    echo.
    echo [ERROR] No se pudieron descargar las librerias. Causas probables: sin internet,
    echo proxy bloqueando pip, o no hay version compilada para Python %PY_DESTINO%.
    echo Si es el proxy, pida a TI habilitar pypi.org y files.pythonhosted.org, o copie
    echo la carpeta libs desde otro equipo.
    pause
    exit /b 1
)

if not "%PY_LOCAL%"=="%PY_DESTINO%" (
    echo.
    echo [OK] Librerias para Python %PY_DESTINO% guardadas en libs.
    echo Este equipo tiene Python %PY_LOCAL%, asi que no se instalo nada aqui.
    echo Copie la carpeta libs al paquete o al equipo destino y ejecute Instalar_librerias.bat.
    pause
    exit /b 0
)

echo.
echo [2/2] Instalando desde libs (sin internet)...
python -m pip install --no-index --find-links=libs -r requirements.txt
if errorlevel 1 (
    echo.
    echo [ERROR] Fallo la instalacion. Revise el mensaje anterior.
    pause
    exit /b 1
)

echo.
echo [OK] Entorno listo. Ejecute orquestador.bat para usar la herramienta.
pause
