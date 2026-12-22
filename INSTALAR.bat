@echo off
chcp 65001 >nul
title CI GROUP PDF Editor - Instalacion
cd /d "%~dp0"
echo ============================================
echo   CI GROUP PDF Editor - Instalacion
echo ============================================
echo.
echo La primera instalacion necesita internet.
echo Despues el programa funciona sin internet.
echo.

rem --- Buscar Python (incluye la ruta donde winget lo deja) ---
set "PYCMD="
py -3 --version >nul 2>&1 && set "PYCMD=py -3"
if not defined PYCMD python --version >nul 2>&1 && set "PYCMD=python"
if not defined PYCMD if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PYCMD="%LocalAppData%\Programs\Python\Python312\python.exe""
if not defined PYCMD if exist "%ProgramFiles%\Python312\python.exe" set "PYCMD="%ProgramFiles%\Python312\python.exe""

if not defined PYCMD (
    echo Python no esta instalado. Instalando con winget...
    winget install -e --id Python.Python.3.12 --accept-source-agreements --accept-package-agreements
    rem Buscarlo de nuevo en esta misma ventana, sin pedir otra corrida
    if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set "PYCMD="%LocalAppData%\Programs\Python\Python312\python.exe""
    if not defined PYCMD if exist "%ProgramFiles%\Python312\python.exe" set "PYCMD="%ProgramFiles%\Python312\python.exe""
)
if not defined PYCMD (
    echo.
    echo Python quedo instalado pero Windows aun no lo reconoce
    echo en esta ventana. Cierra esta ventana y vuelve a dar
    echo doble clic en INSTALAR.bat una sola vez mas.
    pause
    exit /b 1
)
echo Python encontrado.

rem --- Crear entorno virtual ---
if not exist "venv\Scripts\python.exe" (
    echo Creando entorno virtual...
    %PYCMD% -m venv venv
    if errorlevel 1 (
        echo ERROR: no se pudo crear el entorno virtual.
        pause
        exit /b 1
    )
)

rem --- Instalar librerias ---
echo Instalando librerias, puede tardar unos minutos...
echo No cierres esta ventana.
venv\Scripts\python.exe -m pip install --upgrade pip
venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo ERROR al instalar librerias. Revisa tu internet
    echo y vuelve a ejecutar INSTALAR.bat.
    pause
    exit /b 1
)

rem --- Verificar que de verdad abre ---
venv\Scripts\python.exe -c "import pymupdf, PIL, docx, openpyxl, rapidocr, onnxruntime" >nul 2>&1
if errorlevel 1 (
    echo.
    echo ERROR: las librerias no quedaron completas.
    echo Vuelve a ejecutar INSTALAR.bat con internet.
    pause
    exit /b 1
)

rem --- Acceso directo en el Escritorio con icono CI GROUP ---
echo Creando acceso directo en tu Escritorio...
call "CREAR ACCESO DIRECTO.bat" /sinpausa

rem --- Opcion: que los PDF se abran con doble clic en CI GROUP ---
echo.
echo Quieres que tus archivos PDF aparezcan para abrirse
echo con CI GROUP PDF Editor al darles doble clic?
echo No necesitas ser administrador y no cambia tu
echo programa predeterminado hasta que tu lo elijas.
choice /C SN /N /M "Escribe S para si o N para no: "
if errorlevel 2 goto sinpdf
call "ABRIR PDF CON CI GROUP.bat"
:sinpdf

echo.
echo ============================================
echo   Instalacion terminada y verificada.
echo   Abriendo el programa...
echo ============================================
start "" venv\Scripts\pythonw.exe app.py
pause
