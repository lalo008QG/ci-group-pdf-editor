# Crea (o recrea) el acceso directo "CI GROUP PDF Editor" en el
# Escritorio, con el icono de CI GROUP y la identidad propia
# (AppUserModelID) para que la barra de tareas de Windows
# muestre nuestro logo y no el icono generico de Python.
#
# Claves del arreglo:
#  - El acceso directo apunta a una copia del lanzador llamada
#    "CI GROUP PDF Editor.exe" (copia de pythonw.exe del venv,
#    en la misma carpeta Scripts) con app.py como argumento,
#    para que Windows no lo agrupe ni lo nombre como Python.
#    A esa copia se le incrusta NUESTRO logo como icono del
#    .exe (app.py --poner-icono), porque Windows toma el
#    icono de adentro del ejecutable e ignora el del registro.
#  - IconLocation = logo.ico de la carpeta del programa.
#  - Se guarda System.AppUserModel.ID = CIGROUP.PDFEditor en
#    el acceso directo, el mismo ID que la app fija al abrir,
#    para que al anclarlo a la barra de tareas Windows use
#    este acceso directo (y su icono) para la ventana abierta.
#  - Se borra primero el acceso directo viejo y se refresca
#    la cache de iconos, por si Windows tenia guardado el
#    icono anterior.

$ErrorActionPreference = 'Stop'
$dir = $PSScriptRoot
if (-not $dir) { $dir = (Get-Location).Path }
$dir = $dir.TrimEnd('\')

$escritorio = [Environment]::GetFolderPath('Desktop')
$rutaLnk = Join-Path $escritorio 'CI GROUP PDF Editor.lnk'

# Borrar el acceso directo viejo (puede traer el icono cacheado)
if (Test-Path $rutaLnk) { Remove-Item $rutaLnk -Force }

$pythonw = Join-Path $dir 'venv\Scripts\pythonw.exe'
$pythonExe = Join-Path $dir 'venv\Scripts\python.exe'
$lanzador = Join-Path $dir 'venv\Scripts\CI GROUP PDF Editor.exe'
$appPy = Join-Path $dir 'app.py'
$iniciar = Join-Path $dir 'INICIAR.bat'
$icono = Join-Path $dir 'logo.ico'
if (Test-Path $pythonw) {
    # Refrescar siempre el lanzador e incrustarle NUESTRO logo:
    # la copia de pythonw.exe trae el icono de Python adentro y
    # Windows lo usa en la lista de aplicaciones y en la barra
    # de tareas, ignorando el logo.ico del registro/acceso.
    # Si el programa esta abierto el lanzador esta en uso y no
    # se puede tocar: se deja el que haya y se avisa.
    try {
        Copy-Item $pythonw $lanzador -Force -ErrorAction Stop
        if ((Test-Path $pythonExe) -and (Test-Path $icono)) {
            & $pythonExe $appPy '--poner-icono' $lanzador $icono
            if ($LASTEXITCODE -ne 0) {
                Write-Host 'Aviso: no se pudo incrustar el logo en el lanzador.'
            }
        }
    } catch {
        Write-Host 'Aviso: el lanzador esta en uso (programa abierto);'
        Write-Host 'cierra el programa y vuelve a ejecutar este archivo'
        Write-Host 'para que quede con el logo CI GROUP.'
    }
}

$ws = New-Object -ComObject WScript.Shell
$lnk = $ws.CreateShortcut($rutaLnk)
if (Test-Path $lanzador) {
    $lnk.TargetPath = $lanzador
    $lnk.Arguments = '"' + $appPy + '"'
} elseif (Test-Path $pythonw) {
    $lnk.TargetPath = $pythonw
    $lnk.Arguments = '"' + $appPy + '"'
} else {
    # Sin instalacion todavia: INICIAR.bat instala y abre.
    $lnk.TargetPath = $iniciar
    $lnk.Arguments = ''
}
$lnk.WorkingDirectory = $dir
if (Test-Path $icono) { $lnk.IconLocation = $icono + ',0' }
$lnk.Description = 'CI GROUP PDF Editor'
$lnk.Save()

# Guardar el AppUserModelID en el acceso directo (WScript.Shell
# no puede; se usa IPropertyStore de Windows via C#).
try {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

[ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"),
 InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IPropertyStore
{
    uint GetCount(out uint cProps);
    uint GetAt(uint iProp, out PROPERTYKEY pkey);
    uint GetValue(ref PROPERTYKEY key, out PROPVARIANT pv);
    uint SetValue(ref PROPERTYKEY key, ref PROPVARIANT pv);
    uint Commit();
}

[StructLayout(LayoutKind.Sequential, Pack = 4)]
struct PROPERTYKEY
{
    public Guid fmtid;
    public uint pid;
}

[StructLayout(LayoutKind.Explicit)]
struct PROPVARIANT
{
    [FieldOffset(0)] public ushort vt;
    [FieldOffset(8)] public IntPtr ptr;
}

public static class ShortcutAppId
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    static extern int SHGetPropertyStoreFromParsingName(
        string pszPath, IntPtr pbc, int flags, ref Guid riid,
        out IPropertyStore ppv);

    [DllImport("ole32.dll")]
    static extern int PropVariantClear(ref PROPVARIANT pv);

    public static void Set(string path, string appId)
    {
        Guid iid = typeof(IPropertyStore).GUID;
        IPropertyStore store;
        // GPS_READWRITE = 2
        int hr = SHGetPropertyStoreFromParsingName(
            path, IntPtr.Zero, 2, ref iid, out store);
        if (hr != 0) Marshal.ThrowExceptionForHR(hr);
        // System.AppUserModel.ID
        var key = new PROPERTYKEY
        {
            fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"),
            pid = 5
        };
        var pv = new PROPVARIANT
        {
            vt = 31, // VT_LPWSTR
            ptr = Marshal.StringToCoTaskMemUni(appId)
        };
        try
        {
            store.SetValue(ref key, ref pv);
            store.Commit();
        }
        finally
        {
            PropVariantClear(ref pv);
            Marshal.ReleaseComObject(store);
        }
    }
}
'@
    [ShortcutAppId]::Set($rutaLnk, 'CIGROUP.PDFEditor')
} catch {
    # Si esto falla, el acceso directo igual queda creado con
    # su icono; la app tambien fija su identidad al abrir.
    Write-Host 'Aviso: no se pudo guardar la identidad en el acceso directo.'
}

# Refrescar la cache de iconos de Windows (seguro, sin reiniciar)
try {
    Start-Process -FilePath 'ie4uinit.exe' -ArgumentList '-show' `
        -WindowStyle Hidden -ErrorAction SilentlyContinue
} catch { }

Write-Host "Acceso directo creado: $rutaLnk"
