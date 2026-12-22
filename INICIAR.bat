@echo off
chcp 65001 >nul
title CI GROUP PDF Editor
cd /d "%~dp0"

rem Si falta la instalacion o alguna libreria, instalar aqui mismo
rem en vez de no abrir nada en silencio.
if not exist "venv\Scripts\python.exe" goto instalar
venv\Scripts\python.exe -c "import pymupdf, PIL, docx, openpyxl, rapidocr, onnxruntime" >nul 2>&1
if errorlevel 1 goto instalar
goto abrir

:instalar
echo ============================================
echo   Falta terminar la instalacion.
echo   Se va a instalar ahora, necesitas internet
echo   y puede tardar unos minutos.
echo   No cierres esta ventana.
echo ============================================
echo.
call INSTALAR.bat
if not exist "venv\Scripts\python.exe" (
    echo.
    echo No se pudo instalar. Revisa el mensaje de arriba.
    pause
    exit /b 1
)
venv\Scripts\python.exe -c "import pymupdf, PIL, docx, openpyxl, rapidocr, onnxruntime" >nul 2>&1
if errorlevel 1 (
    echo.
    echo La instalacion no quedo completa.
    echo Vuelve a intentarlo con internet.
    pause
    exit /b 1
)
goto abrir

:abrir
rem %* = PDFs arrastrados sobre INICIAR.bat o pasados por Windows
start "" venv\Scripts\pythonw.exe app.py %*
