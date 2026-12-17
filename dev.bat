@echo off
REM ============================================================
REM  dev.bat - Entorno de desarrollo Sistema de Examenes UNAP
REM  Crea/activa venv, instala dependencias y arranca la app.
REM  Al cerrar la app deja una consola lista para desarrollo.
REM ============================================================
setlocal
cd /d "%~dp0"

set "VENV_DIR=venv"

REM --- Verificar Python en el PATH ---
where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] No se encontro 'python' en el PATH.
    echo Instala Python 3.10+ ^(marcando "Add to PATH"^) y reintenta.
    pause
    exit /b 1
)

REM --- Crear venv la primera vez ---
if not exist "%VENV_DIR%\Scripts\activate.bat" (
    echo [1/3] Creando entorno virtual en "%VENV_DIR%"...
    python -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [ERROR] No se pudo crear el entorno virtual.
        pause
        exit /b 1
    )
    set "FRESH_VENV=1"
) else (
    echo [1/3] Entorno virtual OK.
)

REM --- Activar venv ---
call "%VENV_DIR%\Scripts\activate.bat"

REM --- Instalar / verificar dependencias ---
if defined FRESH_VENV (
    echo [2/3] Instalando dependencias ^(primera vez, puede tardar^)...
    python -m pip install --upgrade pip
    python -m pip install -r requirements.txt
) else (
    echo [2/3] Verificando dependencias...
    python -m pip install -q -r requirements.txt
)
if errorlevel 1 (
    echo [ERROR] Fallo la instalacion de dependencias.
    pause
    exit /b 1
)

REM --- Arrancar la app ---
echo [3/3] Arrancando la aplicacion...
echo.
python sistema_examenes.py

REM --- Consola de desarrollo tras cerrar la app ---
echo.
echo ============================================================
echo  App cerrada. Entorno de desarrollo ACTIVO ^(venv^).
echo  Comandos utiles:
echo    python sistema_examenes.py
echo        volver a arrancar la app
echo    python -m compileall sistema_examenes.py modules
echo        chequear sintaxis de todo el codigo
echo    pyinstaller SisAleUnap.spec
echo        regenerar dist\SisAleUnap.exe
echo    deactivate
echo        salir del venv
echo ============================================================
cmd /k
