@echo off
chcp 65001 >nul
title CI GROUP PDF Editor - Abrir los PDF con este programa
cd /d "%~dp0"
set "DIR=%~dp0"

rem ============================================================
rem  Registra CI GROUP PDF Editor en Windows (solo para tu
rem  usuario, sin administrador) para que aparezca en la
rem  lista de programas para PDF CON SU NOMBRE Y SU LOGO,
rem  no como "Python". OJO: este archivo NO cambia tu
rem  programa predeterminado actual; solo hace que el tuyo
rem  aparezca en la lista para elegirlo cuando tu quieras.
rem  Windows 10/11 NO deja fijar el predeterminado por
rem  script: ese paso lo confirmas tu en Configuracion.
rem  Si mueves la carpeta del programa a otro lugar, vuelve
rem  a ejecutar este archivo desde la carpeta nueva.
rem ============================================================

if not exist "venv\Scripts\pythonw.exe" (
    echo.
    echo Primero instala el programa: doble clic en
    echo INSTALAR.bat, espera a que termine y despues
    echo vuelve a ejecutar este archivo.
    echo.
    pause
    exit /b 1
)

set "FALLO="

rem --- Lanzador con NUESTRO nombre y NUESTRO logo ---
rem Windows saca el nombre y el icono de la lista del
rem ejecutable que abre el PDF. Si ese ejecutable es
rem pythonw.exe, en la lista sale "Python" con su logo.
rem Por eso se crea una copia del lanzador llamada
rem "CI GROUP PDF Editor.exe" dentro de venv\Scripts
rem (ahi sigue encontrando su Python) y todo el registro
rem apunta a ESA copia, con FriendlyAppName y logo.
rem OJO: la lista de aplicaciones predeterminadas toma el
rem icono INCRUSTADO en el .exe e ignora el logo.ico del
rem registro; la copia trae el icono de Python adentro.
rem Por eso el paso siguiente incrusta NUESTRO logo en el
rem lanzador, reemplazando el de Python.
copy /Y "venv\Scripts\pythonw.exe" "venv\Scripts\CI GROUP PDF Editor.exe" >nul || set "FALLO=1"
set "EXE=%DIR%venv\Scripts\CI GROUP PDF Editor.exe"
if not defined FALLO (
    echo Poniendo el logo CI GROUP en el lanzador...
    "venv\Scripts\python.exe" app.py --poner-icono "%EXE%" "%DIR%logo.ico"
    if errorlevel 1 set "FALLO=1"
)
set "CMD=\"%EXE%\" \"%DIR%app.py\" \"%%1\""

rem --- ProgId: nombre visible, icono y comando ---
reg add "HKCU\Software\Classes\CIGroup.PDFEditor" /ve /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor" /v FriendlyTypeName /d "Documento PDF" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\DefaultIcon" /ve /d "%DIR%logo.ico,0" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell" /ve /d "open" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell\open" /ve /d "Abrir con CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell\open" /v FriendlyAppName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell\open" /v Icon /d "%DIR%logo.ico,0" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell\open\command" /ve /d "%CMD%" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\CIGroup.PDFEditor\shell\open\command" /v FriendlyAppName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"

rem --- Registro como aplicacion (nombre e icono en la lista) ---
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe" /v FriendlyAppName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe\DefaultIcon" /ve /d "%DIR%logo.ico,0" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe\shell\open" /v FriendlyAppName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe\shell\open\command" /ve /d "%CMD%" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe\shell\open\command" /v FriendlyAppName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\Applications\CI GROUP PDF Editor.exe\SupportedTypes" /v .pdf /t REG_NONE /f >nul || set "FALLO=1"

rem --- Que aparezca en la lista de los archivos .pdf ---
reg add "HKCU\Software\Classes\.pdf\OpenWithProgids" /v CIGroup.PDFEditor /t REG_NONE /f >nul || set "FALLO=1"
reg add "HKCU\Software\Classes\.pdf\OpenWithList\CI GROUP PDF Editor.exe" /f >nul || set "FALLO=1"

rem --- Limpiar el registro viejo que salia como "Python" ---
rem Solo se quita de la lista de PDF de tu usuario; no se
rem toca tu programa predeterminado ni Python en general.
reg delete "HKCU\Software\Classes\.pdf\OpenWithList\pythonw.exe" /f >nul 2>&1
reg delete "HKCU\Software\Classes\.pdf\OpenWithList\python.exe" /f >nul 2>&1

rem --- Nombre amigable cacheado por Windows para el lanzador ---
rem Primero se borra lo cacheado (nombre e icono viejos de
rem Python) y luego se vuelve a poner con lo nuestro.
reg delete "HKCU\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache" /v "%EXE%.FriendlyAppName" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache" /v "%EXE%.ApplicationCompany" /f >nul 2>&1
reg add "HKCU\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache" /v "%EXE%.FriendlyAppName" /d "CI GROUP PDF Editor" /f >nul 2>&1
reg add "HKCU\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache" /v "%EXE%.ApplicationCompany" /d "CI GROUP" /f >nul 2>&1

rem --- Que aparezca en Aplicaciones predeterminadas ---
reg add "HKCU\Software\CI GROUP\CI GROUP PDF Editor\Capabilities" /v ApplicationName /d "CI GROUP PDF Editor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\CI GROUP\CI GROUP PDF Editor\Capabilities" /v ApplicationDescription /d "Ver y editar archivos PDF" /f >nul || set "FALLO=1"
reg add "HKCU\Software\CI GROUP\CI GROUP PDF Editor\Capabilities" /v ApplicationIcon /d "%DIR%logo.ico,0" /f >nul || set "FALLO=1"
reg add "HKCU\Software\CI GROUP\CI GROUP PDF Editor\Capabilities\FileAssociations" /v .pdf /d "CIGroup.PDFEditor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\CI GROUP\CI GROUP PDF Editor\Capabilities\MIMEAssociations" /v application/pdf /d "CIGroup.PDFEditor" /f >nul || set "FALLO=1"
reg add "HKCU\Software\RegisteredApplications" /v "CI GROUP PDF Editor" /d "Software\CI GROUP\CI GROUP PDF Editor\Capabilities" /f >nul || set "FALLO=1"

if defined FALLO (
    echo.
    echo Algo no se pudo registrar en Windows.
    echo Cierra el programa CI GROUP si esta abierto
    echo ^(el lanzador no se puede tocar mientras corre^)
    echo y vuelve a ejecutar este archivo.
    echo Si sigue igual, revisa que la carpeta del programa
    echo no este dentro del ZIP: descomprimela primero.
    echo.
    pause
    exit /b 1
)

rem Avisar a Windows que cambio la lista de programas y
rem refrescar la cache de iconos (seguro, sin reiniciar).
powershell -NoProfile -Command "Add-Type -Namespace W -Name S -MemberDefinition '[DllImport(\"shell32.dll\")] public static extern void SHChangeNotify(int e, uint f, IntPtr a, IntPtr b);'; [W.S]::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)" >nul 2>&1
start "" ie4uinit.exe -show >nul 2>&1

echo.
echo ============================================
echo   Listo: CI GROUP PDF Editor ya quedo
echo   registrado con su nombre y su logo.
echo   Tu programa predeterminado NO se cambio.
echo ============================================
echo.
echo Ahora CI GROUP PDF Editor ya aparece en la lista
echo de programas para PDF, con su nombre y su logo
echo incrustado en el lanzador, ya no con el logo
echo feo de Python. Si la lista ya estaba abierta,
echo cierrala y vuelve a abrirla para ver el cambio.
echo.
echo Si ademas quieres que sea el de siempre, falta UN
echo paso que Windows solo te deja hacer a ti. Tienes
echo dos maneras, elige la que quieras:
echo.
echo MANERA 1, la mas facil, con cualquier PDF tuyo:
echo   1. Clic derecho en un archivo PDF.
echo   2. "Abrir con" y luego "Elegir otra aplicacion".
echo   3. Elige "CI GROUP PDF Editor" en la lista.
echo   4. Marca "Usar siempre esta aplicacion para
echo      abrir archivos .pdf" y dale Aceptar.
echo.
echo MANERA 2, en Configuracion, que se abre ahora:
echo   1. En el buscador escribe: CI GROUP PDF Editor
echo   2. Dale clic al programa.
echo   3. Donde dice .pdf, dale clic a la aplicacion
echo      que salga y elige "CI GROUP PDF Editor".
echo.
echo Desde ahi, doble clic en cualquier PDF lo abre
echo directo en tu programa, al 100%%.
echo Tambien puedes arrastrar un PDF sobre el acceso
echo directo del Escritorio y se abre igual.
echo.
echo Abriendo Configuracion de aplicaciones
echo predeterminadas...
start "" "ms-settings:defaultapps"
echo.
pause
exit /b 0
