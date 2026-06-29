@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

TITLE Depurador - Sistema de Constancias con QR
COLOR 0A

echo ============================================================
echo      MODO DEPURACION - SISTEMA DE CONSTANCIAS CON QR
echo ============================================================
echo.

:: 1. Verificar si Python está instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python no esta instalado o no se encuentra en el PATH.
    echo Por favor, instale Python para ejecutar el programa sin compilar.
    pause
    exit /b
)
for /f "tokens=*" %%v in ('python --version 2^>^&1') do echo [INFO] Usando: %%v
echo.

:: 2. Instalar requerimientos (opcional pero recomendado)
echo [1/2] Verificando dependencias...
pip install -r requirements.txt --quiet 2>nul
if %errorlevel% neq 0 (
    echo [ADVERTENCIA] Hubo un problema verificando las dependencias.
    echo Asegurese de tener conexion a internet si es la primera vez.
    echo Continuando de todas formas...
    echo.
)
echo [OK] Dependencias listas.
echo.

:: 3. Ejecutar la aplicación
echo [2/2] Iniciando aplicacion en modo depuracion...
echo Ejecutando: python generacion_constancia.py
echo.
echo ============================================================
echo.

python generacion_constancia.py

echo.
if %errorlevel% neq 0 (
    echo ============================================================
    echo [ERROR] El programa se detuvo con el codigo de error: %errorlevel%
    echo Revise los mensajes de error arriba para mas detalles.
    echo ============================================================
) else (
    echo [INFO] Programa finalizado correctamente.
)

echo.
echo Presione cualquier tecla para cerrar esta ventana...
pause >nul
