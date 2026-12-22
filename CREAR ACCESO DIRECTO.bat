@echo off
chcp 65001 >nul
title CI GROUP PDF Editor - Acceso directo
cd /d "%~dp0"

rem Crea (o recrea) el acceso directo en el Escritorio, con el
rem icono de CI GROUP y la identidad propia para la barra de
rem tareas. Borra el acceso directo viejo y refresca la cache
rem de iconos de Windows, por si salia el icono de Python.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0crear_acceso.ps1"

if errorlevel 1 (
    echo.
    echo No se pudo crear el acceso directo.
    echo Revisa que la carpeta del programa no este dentro del ZIP.
    if not "%~1"=="/sinpausa" pause
    exit /b 1
)

echo.
echo Acceso directo creado en tu Escritorio:
echo   CI GROUP PDF Editor
echo Ya lo puedes abrir desde ahi, como los demas programas.
echo.
echo Para ponerlo en la barra de tareas:
echo   1. Si ya estaba anclado con el icono de Python, dale
echo      clic derecho en la barra y elige
echo      "Desanclar de la barra de tareas".
echo   2. Abre el programa desde el acceso directo nuevo del
echo      Escritorio.
echo   3. Ya abierto, clic derecho en su icono de la barra de
echo      tareas y elige "Anclar a la barra de tareas".
if not "%~1"=="/sinpausa" pause
exit /b 0
