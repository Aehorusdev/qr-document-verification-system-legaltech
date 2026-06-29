@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

TITLE Autocompilador - Sistema de Constancias con QR
COLOR 0B

echo ============================================================
echo      AUTOCOMPILADOR - SISTEMA DE CONSTANCIAS CON QR
echo          Modo: EXE Portable (--onefile)
echo ============================================================
echo.

:: 1. Verificar si Python está instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python no esta instalado o no se encuentra en el PATH.
    pause
    exit /b
)
for /f "tokens=*" %%v in ('python --version 2^>^&1') do echo [INFO] Usando: %%v
echo.

:: 2. Instalar requerimientos
echo [1/4] Instalando dependencias necesarias...
pip install -r requirements.txt --quiet
if %errorlevel% neq 0 (
    echo [ERROR] Hubo un problema instalando las dependencias.
    pause
    exit /b
)
echo [OK] Dependencias listas.
echo.

:: 3. Limpiar compilaciones anteriores
echo [2/4] Limpiando carpetas temporales...
if exist build rd /s /q build
if exist dist rd /s /q dist
echo [OK] Limpieza completada.
echo.

:: 4. Compilar con PyInstaller en modo --onefile (EXE portable)
echo [3/4] Compilando aplicacion como EXE unico portable...
echo       (esto puede tardar varios minutos)...
python -m PyInstaller --noconfirm --onefile --windowed ^
    --icon="logo.ico" ^
    --name="Generador de Constancias con QR" ^
    --hidden-import=config ^
    --hidden-import=utils ^
    --hidden-import=excel_ops ^
    --hidden-import=docx_gen ^
    --hidden-import=google_sync ^
    --hidden-import=ui_widgets ^
    --hidden-import=dialogs ^
    --hidden-import=tab_generador ^
    --hidden-import=tab_registro ^
    "generacion_constancia.py"

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] La compilacion ha fallado. Revisar mensajes anteriores.
    pause
    exit /b
)
echo [OK] Compilacion exitosa.
echo.

:: 5. Preparar carpeta de distribucion con el EXE y archivos necesarios
echo [4/4] Preparando carpeta de distribucion...
set "DEST_DIR=dist\Generador de Constancias con QR - Portable"

:: Crear carpeta de destino
mkdir "%DEST_DIR%" 2>nul

:: Mover el EXE generado a la carpeta de distribucion
move /y "dist\Generador de Constancias con QR.exe" "%DEST_DIR%\" >nul

:: Copiar archivos de datos necesarios
if exist "PLANTILLA_MAESTRA.docx" (
    copy /y "PLANTILLA_MAESTRA.docx" "%DEST_DIR%\" >nul
    echo   [OK] PLANTILLA_MAESTRA.docx copiada
) else (
    echo   [ADVERTENCIA] No se encontro PLANTILLA_MAESTRA.docx
)

if exist "Registro de constancias 2026.xlsx" (
    copy /y "Registro de constancias 2026.xlsx" "%DEST_DIR%\" >nul
    echo   [OK] Registro de constancias 2026.xlsx copiado
) else (
    echo   [ADVERTENCIA] No se encontro Registro de constancias 2026.xlsx
)

if exist "logo.ico" (
    copy /y "logo.ico" "%DEST_DIR%\" >nul
    echo   [OK] logo.ico copiado
)

echo.
echo [OK] Carpeta de distribucion lista.
echo.

echo ============================================================
echo      PROCESO FINALIZADO CON EXITO
echo ============================================================
echo.
echo El programa portable se encuentra en:
echo   %CD%\%DEST_DIR%\
echo.
echo INSTRUCCIONES:
echo   1. Copie TODA la carpeta "%DEST_DIR%" a la PC destino
echo   2. Ejecute "Generador de Constancias con QR.exe"
echo   3. NO necesita instalar Python ni nada adicional
echo.
echo Presione cualquier tecla para abrir la carpeta...
pause >nul
explorer "%DEST_DIR%"
