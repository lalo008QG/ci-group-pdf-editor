"""CI GROUP PDF Editor - programa de escritorio gratuito para ver y
editar PDFs, buscar palabras o numeros, OCR de escaneados y
conversion a Word/Excel. Codigo propio con librerias abiertas.

Pantalla en 3 columnas:
  IZQUIERDA: vista previa (miniaturas) de todas las hojas.
  CENTRO:    el PDF grande, con modos Ver / Editar texto / Buscar.
             En modo Editar, Luis arrastra con el cursor y marca
             el AREA que quiere usar: solo el texto de adentro se
             edita ahi mismo (clic fuera guarda, Esc cancela).
             Doble clic en una palabra edita solo esa palabra.
  DERECHA:   buscador (palabra o numero, resultados clicables).
Arriba: barras COMPACTAS azules tipo Word (una fila de
herramientas chicas con icono + texto corto) y, bajo ella, la
barra de formato delgada. El PDF ocupa casi toda la ventana:
miniaturas angostas a la izquierda, buscador colapsable a la
derecha (oculto por defecto) y modo Amplio con F11. Al hacer clic
en un texto para editarlo, la barra se llena con su formato actual
y se puede cambiar antes o mientras se escribe; al anadir texto
se usa el formato elegido en la barra.

Ejecutar: python app.py
"""
import os
import sys


def _leer_ico(ruta):
    """Lee un archivo .ico y devuelve sus imagenes como lista de
    dicts (ancho, alto, colores, planos, bits, datos). Solo
    biblioteca estandar; se puede probar fuera de Windows."""
    import struct
    with open(ruta, "rb") as f:
        datos = f.read()
    if len(datos) < 6:
        raise ValueError("archivo .ico demasiado corto")
    reservado, tipo, cantidad = struct.unpack_from("<HHH", datos, 0)
    if reservado != 0 or tipo != 1 or cantidad == 0:
        raise ValueError("no es un archivo .ico valido")
    imagenes = []
    for i in range(cantidad):
        base = 6 + i * 16
        if base + 16 > len(datos):
            raise ValueError("archivo .ico truncado")
        (ancho, alto, colores, _res, planos, bits,
         tamano, desplazamiento) = struct.unpack_from(
            "<BBBBHHII", datos, base)
        fin = desplazamiento + tamano
        if desplazamiento <= 0 or fin > len(datos):
            raise ValueError("imagen del .ico fuera del archivo")
        imagenes.append({
            "ancho": ancho, "alto": alto, "colores": colores,
            "planos": planos, "bits": bits,
            "datos": datos[desplazamiento:fin],
        })
    return imagenes


def _datos_grupo_icono(imagenes, ids):
    """Arma el recurso RT_GROUP_ICON que apunta a las imagenes
    RT_ICON ya incrustadas. Es el formato que Windows lee para
    sacar el icono de un .exe (lista de aplicaciones
    predeterminadas, Explorador, barra de tareas)."""
    import struct
    partes = [struct.pack("<HHH", 0, 1, len(imagenes))]
    for imagen, ident in zip(imagenes, ids):
        partes.append(struct.pack(
            "<BBBBHHIH",
            imagen["ancho"], imagen["alto"], imagen["colores"], 0,
            imagen["planos"] or 1, imagen["bits"] or 32,
            len(imagen["datos"]), ident))
    return b"".join(partes)


def _actualizar_recursos_icono(exe, imagenes, kernel32):
    """Reemplaza TODOS los iconos del .exe por los nuestros con
    la API oficial de Windows (BeginUpdateResource /
    UpdateResource / EndUpdateResource, la misma que usan los
    editores de recursos). Sin librerias extra. Devuelve True
    si quedo; si algo falla, descarta y no toca el .exe."""
    import ctypes

    RT_ICON = 3
    RT_GROUP_ICON = 14
    LOAD_LIBRARY_AS_DATAFILE = 0x00000002

    def _firma(fn, restype, argtypes):
        try:
            fn.restype = restype
            fn.argtypes = argtypes
        except Exception:
            pass
        return fn

    vp = ctypes.c_void_p
    cargar = _firma(kernel32.LoadLibraryExW, vp,
                    [ctypes.c_wchar_p, vp, ctypes.c_uint32])
    liberar = _firma(kernel32.FreeLibrary, ctypes.c_bool, [vp])
    enum_nombres = _firma(kernel32.EnumResourceNamesW,
                          ctypes.c_bool, [vp, vp, vp, vp])
    enum_idiomas = _firma(kernel32.EnumResourceLanguagesW,
                          ctypes.c_bool, [vp, vp, vp, vp, vp])
    comenzar = _firma(kernel32.BeginUpdateResourceW, vp,
                      [ctypes.c_wchar_p, ctypes.c_bool])
    actualizar = _firma(
        kernel32.UpdateResourceW, ctypes.c_bool,
        [vp, vp, vp, ctypes.c_uint16, vp, ctypes.c_uint32])
    terminar = _firma(kernel32.EndUpdateResourceW,
                      ctypes.c_bool, [vp, ctypes.c_bool])

    tipo_callback = getattr(ctypes, "WINFUNCTYPE",
                            ctypes.CFUNCTYPE)
    callback_nombres = tipo_callback(
        ctypes.c_bool, vp, vp, vp, vp)
    callback_idiomas = tipo_callback(
        ctypes.c_bool, vp, vp, vp, ctypes.c_uint16, vp)

    # 1) Ver que iconos trae el .exe (los de Python) para
    #    borrarlos todos, con su idioma exacto.
    viejos = []          # (tipo, id, idioma)
    grupo_viejo = None
    idioma = 0x0409      # en-US, el habitual en estos .exe
    modulo = cargar(exe, None, LOAD_LIBRARY_AS_DATAFILE)
    if modulo:
        try:
            for tipo in (RT_GROUP_ICON, RT_ICON):
                nombres = []

                def _al_nombre(_mod, _tipo, nombre, _param,
                               _nombres=nombres):
                    valor = nombre or 0
                    if 0 < valor < 0x10000:
                        _nombres.append(valor)
                    return True

                enum_nombres(modulo, tipo,
                             callback_nombres(_al_nombre), None)
                for nombre in nombres:
                    idiomas = []

                    def _al_idioma(_mod, _tipo, _nombre, lang,
                                   _param, _idiomas=idiomas):
                        _idiomas.append(lang)
                        return True

                    enum_idiomas(modulo, tipo, nombre,
                                 callback_idiomas(_al_idioma),
                                 None)
                    for lang in (idiomas or [idioma]):
                        viejos.append((tipo, nombre, lang))
                    if tipo == RT_GROUP_ICON and grupo_viejo is None:
                        grupo_viejo = nombre
                        if idiomas:
                            idioma = idiomas[0]
        finally:
            liberar(modulo)

    # 2) Borrar los iconos viejos e incrustar los nuestros.
    ids = list(range(1, len(imagenes) + 1))
    grupo = grupo_viejo if grupo_viejo else 1
    datos_grupo = _datos_grupo_icono(imagenes, ids)
    handle = comenzar(exe, False)
    if not handle:
        return False
    # Los buffers deben seguir vivos hasta EndUpdateResource.
    buffers = []
    ok = True
    try:
        for tipo, nombre, lang in viejos:
            if not actualizar(handle, tipo, nombre, lang,
                              None, 0):
                ok = False
                break
        if ok:
            for imagen, ident in zip(imagenes, ids):
                buf = ctypes.create_string_buffer(
                    imagen["datos"], len(imagen["datos"]))
                buffers.append(buf)
                if not actualizar(handle, RT_ICON, ident, idioma,
                                  ctypes.addressof(buf),
                                  len(imagen["datos"])):
                    ok = False
                    break
        if ok:
            buf = ctypes.create_string_buffer(
                datos_grupo, len(datos_grupo))
            buffers.append(buf)
            ok = bool(actualizar(handle, RT_GROUP_ICON, grupo,
                                 idioma, ctypes.addressof(buf),
                                 len(datos_grupo)))
    except Exception:
        ok = False
    # Si algo fallo, descartar: el .exe queda como estaba.
    if not terminar(handle, not ok):
        return False
    return ok


def _poner_icono_en_exe(exe, ico):
    """CLI interno: app.py --poner-icono <lanzador.exe> <logo.ico>
    Incrusta NUESTRO logo en el lanzador "CI GROUP PDF
    Editor.exe" (copia de pythonw.exe). Sin esto, la lista de
    aplicaciones predeterminadas de Windows muestra el icono
    de Python incrustado en ese .exe, aunque el registro
    apunte a logo.ico. Solo Windows; codigo de salida 0/1."""
    if sys.platform != "win32":
        print("Poner el icono en el .exe solo aplica en Windows.")
        return 1
    try:
        import ctypes
        imagenes = _leer_ico(ico)
        if _actualizar_recursos_icono(
                exe, imagenes, ctypes.windll.kernel32):
            print("Logo CI GROUP incrustado en el lanzador.")
            return 0
    except Exception as error:
        print(f"No se pudo incrustar el logo: {error}")
        return 1
    print("No se pudo incrustar el logo en el lanzador. "
          "Cierra el programa y vuelve a intentarlo.")
    return 1


# Modo interno sin ventana (lo usa ABRIR PDF CON CI GROUP.bat
# y crear_acceso.ps1): incrustar el logo y salir, sin cargar
# la interfaz ni las librerias del programa.
if len(sys.argv) >= 4 and sys.argv[1] == "--poner-icono":
    sys.exit(_poner_icono_en_exe(sys.argv[2], sys.argv[3]))

import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, simpledialog, ttk
from tkinter import font as tkfont
import datetime

from PIL import Image, ImageDraw, ImageTk

import pdfcore

APP_NAME = "CI GROUP PDF Editor"
APP_VERSION = "1.0.3"
# Actualizaciones: cada Release nuevo en GitHub avisa solo al
# abrir el programa (en segundo plano, sin trabar ni molestar
# si no hay internet).
GITHUB_REPO = "lalo008QG/ci-group-pdf-editor"
UPDATE_API_URL = ("https://api.github.com/repos/" + GITHUB_REPO
                  + "/releases/latest")
UPDATE_DOWNLOAD_URL = ("https://github.com/" + GITHUB_REPO
                       + "/releases/latest")


def _version_tuple(text):
    """'v1.2.3' -> (1, 2, 3); texto raro -> ()."""
    import re
    nums = re.findall(r"\d+", str(text or ""))
    return tuple(int(n) for n in nums[:4])


def _check_latest_release():
    """Consulta GitHub Releases con reintentos. Devuelve dict
    con version y url si hay algo nuevo, {} si ya es la mas
    reciente, o None si la red/API fallo tras reintentar."""
    import json
    import time
    import urllib.request
    for intento in range(3):
        try:
            req = urllib.request.Request(
                UPDATE_API_URL,
                headers={"Accept": "application/vnd.github+json",
                         "User-Agent": "CI-GROUP-PDF-Editor/"
                         + APP_VERSION})
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            tag = data.get("tag_name") or ""
            if _version_tuple(tag) <= _version_tuple(APP_VERSION):
                return {}
            url = data.get("html_url") or UPDATE_DOWNLOAD_URL
            assets = {}
            for asset in data.get("assets") or []:
                name = (asset.get("name") or "").lower()
                info_asset = {
                    "url": asset.get("browser_download_url") or "",
                    "size": asset.get("size") or 0,
                    "digest": asset.get("digest") or "",
                    "name": asset.get("name") or "",
                }
                if name.endswith(".zip"):
                    assets["zip"] = info_asset
                elif name.endswith(".exe"):
                    assets["exe"] = info_asset
            return {"version": tag.lstrip("vV"),
                    "url": url,
                    "assets": assets,
                    "notes": (data.get("body") or "").strip()}
        except Exception:
            if intento < 2:
                time.sleep(2)
    return None


def _is_frozen_exe():
    """True si corre como el .exe unico de PyInstaller."""
    return bool(getattr(sys, "frozen", False))


def _install_dir():
    """Carpeta donde vive el programa instalado: junto al
    .exe, o junto a app.py en la instalacion ZIP."""
    if _is_frozen_exe():
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _download_update_file(url, dest, expected_size=0,
                          digest="", progress=None,
                          cancel=None):
    """Descarga con progreso y verifica tamano y SHA-256
    (si el Release lo trae) ANTES de tocar nada instalado.
    Lanza excepcion si algo no cuadra; el archivo parcial
    se borra."""
    import hashlib
    import urllib.request
    req = urllib.request.Request(
        url, headers={"User-Agent": "CI-GROUP-PDF-Editor/"
                      + APP_VERSION})
    sha = hashlib.sha256()
    total = 0
    try:
        with urllib.request.urlopen(req, timeout=30) as resp, \
                open(dest, "wb") as out:
            length = resp.headers.get("Content-Length")
            total_esperado = expected_size or (
                int(length) if length and length.isdigit() else 0)
            while True:
                if cancel is not None and cancel():
                    raise RuntimeError("descarga cancelada")
                chunk = resp.read(262144)
                if not chunk:
                    break
                out.write(chunk)
                sha.update(chunk)
                total += len(chunk)
                if progress:
                    progress(total, total_esperado)
    except Exception:
        try:
            os.remove(dest)
        except Exception:
            pass
        raise
    if expected_size and total != expected_size:
        os.remove(dest)
        raise RuntimeError(
            "la descarga quedo incompleta "
            f"({total} de {expected_size} bytes)")
    if digest and ":" in digest:
        algo, esperado = digest.split(":", 1)
        if algo.lower() == "sha256" and \
                sha.hexdigest().lower() != esperado.lower():
            os.remove(dest)
            raise RuntimeError(
                "la descarga no paso la verificacion de "
                "integridad (SHA-256)")
    return total


def _apply_zip_update(zip_path, install_dir,
                      expected_version=""):
    """Reemplaza los archivos del programa con los del ZIP
    instalador, conservando venv y archivos del usuario.
    Respalda lo reemplazado y, si algo falla a la mitad,
    regresa todo como estaba. Devuelve la lista de
    archivos actualizados."""
    import re
    import shutil
    import tempfile
    import zipfile
    staging = tempfile.mkdtemp(prefix="cigroup-update-")
    backup = tempfile.mkdtemp(prefix="cigroup-backup-")
    reemplazados = []   # (destino, respaldo o None)
    try:
        with zipfile.ZipFile(zip_path) as zf:
            for member in zf.infolist():
                name = member.filename.replace("\\", "/")
                if name.endswith("/") or not name.strip():
                    continue
                partes = [p for p in name.split("/")
                          if p not in ("", ".")]
                if ".." in partes or name.startswith("/"):
                    raise RuntimeError(
                        "el paquete trae rutas no seguras")
                destino_stage = os.path.join(staging, *partes)
                os.makedirs(os.path.dirname(destino_stage),
                            exist_ok=True)
                with zf.open(member) as src, \
                        open(destino_stage, "wb") as dst:
                    shutil.copyfileobj(src, dst)
        # Raiz del paquete: la carpeta que trae app.py
        raiz = None
        for base, _dirs, files in os.walk(staging):
            if "app.py" in files and "pdfcore.py" in files:
                raiz = base
                break
        if raiz is None:
            raise RuntimeError(
                "el paquete no trae el programa completo")
        with open(os.path.join(raiz, "app.py"),
                  encoding="utf-8", errors="ignore") as f:
            m = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"',
                          f.read(), re.M)
        version_paquete = m.group(1) if m else ""
        if _version_tuple(version_paquete) <= \
                _version_tuple(APP_VERSION):
            raise RuntimeError(
                "el paquete no es una version mas nueva")
        if expected_version and \
                _version_tuple(version_paquete) != \
                _version_tuple(expected_version):
            raise RuntimeError(
                "el paquete no es la version anunciada")
        for base, dirs, files in os.walk(raiz):
            dirs[:] = [d for d in dirs
                       if d not in ("venv", "__pycache__", ".git")]
            rel = os.path.relpath(base, raiz)
            for nombre in files:
                origen = os.path.join(base, nombre)
                destino = os.path.join(
                    install_dir,
                    nombre if rel == "." else
                    os.path.join(rel, nombre))
                os.makedirs(os.path.dirname(destino),
                            exist_ok=True)
                respaldo = None
                if os.path.exists(destino):
                    respaldo = os.path.join(
                        backup,
                        os.path.relpath(destino, install_dir))
                    os.makedirs(os.path.dirname(respaldo),
                                exist_ok=True)
                    shutil.copy2(destino, respaldo)
                temporal = destino + ".actualizando"
                shutil.copy2(origen, temporal)
                os.replace(temporal, destino)
                reemplazados.append((destino, respaldo))
        return [d for d, _b in reemplazados]
    except Exception:
        # Regresar todo como estaba
        for destino, respaldo in reversed(reemplazados):
            try:
                if respaldo and os.path.exists(respaldo):
                    shutil.copy2(respaldo, destino)
                elif os.path.exists(destino):
                    os.remove(destino)
            except Exception:
                pass
        raise
    finally:
        shutil.rmtree(staging, ignore_errors=True)
        shutil.rmtree(backup, ignore_errors=True)


# Zoom con el que abre cada PDF (Luis: por defecto 100%, sin
# ajustar a la hoja ni al ancho). El usuario puede cambiarlo
# despues y cada pestana recuerda el suyo.
DEFAULT_ZOOM = 1.0


def _set_windows_app_id():
    """En Windows, identidad propia para que la barra de tareas
    muestre el icono de CI GROUP y no el de Python. Debe llamarse
    ANTES de crear la ventana."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "CIGROUP.PDFEditor")
    except Exception:
        pass

def _copy_image_to_windows_clipboard(img):
    """Copia una imagen PIL al portapapeles de Windows como
    CF_DIB (para pegarla en Word con Ctrl+V). Solo Windows."""
    if sys.platform != "win32":
        return False
    import ctypes
    import io
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "BMP")
    dib = buf.getvalue()[14:]   # BMP sin la cabecera de archivo
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    CF_DIB = 8
    GMEM_MOVEABLE = 0x0002
    if not user32.OpenClipboard(None):
        return False
    try:
        user32.EmptyClipboard()
        handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(dib))
        if not handle:
            return False
        ptr = kernel32.GlobalLock(handle)
        ctypes.memmove(ptr, dib, len(dib))
        kernel32.GlobalUnlock(handle)
        if not user32.SetClipboardData(CF_DIB, handle):
            kernel32.GlobalFree(handle)
            return False
        return True
    finally:
        user32.CloseClipboard()


def _clipboard_sequence():
    """Numero de secuencia del portapapeles de Windows: cambia
    cada vez que alguien copia algo nuevo. Sirve para saber si
    lo ultimo copiado fue dentro del programa (hoja/region) o
    fuera (imagen/texto de otro lado). None fuera de Windows."""
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        return int(ctypes.windll.user32.GetClipboardSequenceNumber())
    except Exception:
        return None


def _grab_clipboard_image():
    """Imagen del portapapeles del sistema como PIL Image, o
    None si no hay imagen. En Windows tambien acepta un archivo
    de imagen copiado en el Explorador (lista de rutas)."""
    try:
        from PIL import ImageGrab
        data = ImageGrab.grabclipboard()
    except Exception:
        return None
    if data is None:
        return None
    if isinstance(data, (list, tuple)):
        for path in data:
            try:
                from PIL import Image
                img = Image.open(path)
                img.load()
                return img
            except Exception:
                continue
        return None
    try:
        data.load()
    except Exception:
        return None
    return data


# En el .exe compilado (PyInstaller) los archivos van en una
# carpeta temporal _MEIPASS; en el ZIP instalador, junto a app.py.
BASE_DIR = getattr(sys, "_MEIPASS", None) or os.path.dirname(
    os.path.abspath(__file__))

# Tema azul moderno y sutil, tipo Word/Office: azules suaves,
# blanco y grises claros. El logo CI GROUP se queda igual.
BG = "#e8eff7"
PANEL_BG = "#ffffff"
HEADER_BG = "#2b579a"
ACCENT = "#2b579a"
ACCENT_DARK = "#1f4e79"
ACCENT_SOFT = "#dcebf7"
ACCENT_HOVER = "#eaf2fb"
BORDER = "#c7d7e8"
BTN_BG = "#ffffff"
BTN_HOVER = "#eaf2fb"
TEXT = "#262626"
MUTED = "#5b6b7c"
CANVAS_BG = "#c9d8e8"
RESULT_SEL = "#cfe4f7"
TAB_BG = "#d7e5f2"
TAB_INACTIVE = "#c9dcee"
PANEL_HEAD_BG = "#f2f7fc"
THUMB_W = 104
# Seleccion de objetos: azul suave y fino, moderno, nada tosco
# (Luis, 22/12/2026: la manija grande y el punteado grueso se
# veian feos). Borde de 1 px, circulitos chicos blancos.
SEL_BLUE = "#6aa6dc"
SEL_BLUE_DARK = "#2b579a"
SEL_HALO = "#d7e8f8"

FONT = ("Segoe UI", 10)
FONT_BIG = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 11, "bold")
FONT_PANEL = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)


class CiScrollbar(tk.Canvas):
    """Barra de scroll propia, ancha y visible, estilo CI GROUP.

    La de ttk salia como una linea gris delgada y cortada (en
    Windows casi no se veia ni se podia agarrar, y en el panel de
    miniaturas Luis ni la distinguia). Esta mide 18 px, la
    pastilla es azul suave, se arrastra suave, clic en la pista
    avanza una pagina, flechas de los extremos avanzan un paso
    y la rueda sobre la barra tambien mueve. Si todo el
    contenido cabe, la pastilla llena la pista y no se mueve
    (se ve completa, no rota). Compatible con yscrollcommand:
    set(primero, ultimo) y command('moveto'/'scroll', ...)."""

    GROSOR = 18
    FLECHA = 16
    MIN_PASTILLA = 38

    def __init__(self, parent, orient=tk.VERTICAL, command=None):
        self.orient = orient
        self._command = command
        self._lo, self._hi = 0.0, 1.0
        self._drag_offset = None
        self._hover = False
        kw = dict(bg="#e6eef6", highlightthickness=1,
                   highlightbackground=BORDER, bd=0,
                   cursor="hand2", takefocus=0)
        if orient == tk.VERTICAL:
            super().__init__(parent, width=self.GROSOR, **kw)
        else:
            super().__init__(parent, height=self.GROSOR, **kw)
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Enter>", lambda e: self._set_hover(True))
        self.bind("<Leave>", lambda e: self._set_hover(False))
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Button-4>", lambda e: self._scroll_units(-3))
        self.bind("<Button-5>", lambda e: self._scroll_units(3))

    # --- interfaz tipo Scrollbar ---
    def set(self, lo, hi):
        try:
            lo, hi = float(lo), float(hi)
        except (TypeError, ValueError):
            return
        lo = min(max(lo, 0.0), 1.0)
        hi = min(max(hi, lo), 1.0)
        if abs(lo - self._lo) > 1e-9 or abs(hi - self._hi) > 1e-9:
            self._lo, self._hi = lo, hi
            self._draw()

    def get(self):
        return (self._lo, self._hi)

    # --- geometria ---
    def _length(self):
        return max(self.winfo_height() if self.orient == tk.VERTICAL
                   else self.winfo_width(), 1)

    def _thumb(self):
        """(inicio, fin) de la pastilla a lo largo de la barra."""
        largo = self._length()
        pista_ini = self.FLECHA
        pista_fin = max(pista_ini, largo - self.FLECHA)
        pista = max(pista_fin - pista_ini, 1)
        span = min(max(self._hi - self._lo, 0.0), 1.0)
        tam = min(pista, max(self.MIN_PASTILLA, span * pista))
        libre = pista - tam
        if span >= 0.999 or libre <= 0:
            pos = pista_ini
        else:
            pos = pista_ini + (self._lo / (1.0 - span)) * libre
        return pos, pos + tam, pista_ini, pista_fin

    def _draw(self):
        self.delete("all")
        w, h = max(self.winfo_width(), 1), max(self.winfo_height(), 1)
        vert = self.orient == tk.VERTICAL
        largo = h if vert else w
        cabe_todo = (self._hi - self._lo) >= 0.999
        # Pista
        self.create_rectangle(0, 0, w, h, fill="#e6eef6", outline="")
        # Flechas de los extremos
        color_flecha = "#b7cadd" if cabe_todo else MUTED
        for extremo in (0, 1):
            c = self.FLECHA / 2 if extremo == 0 else largo - self.FLECHA / 2
            d = 4.5
            if vert:
                pts = [w / 2, c - d, w / 2 - d, c + d, w / 2 + d, c + d] \
                    if extremo == 0 else \
                    [w / 2, c + d, w / 2 - d, c - d, w / 2 + d, c - d]
            else:
                pts = [c - d, h / 2, c + d, h / 2 - d, c + d, h / 2 + d] \
                    if extremo == 0 else \
                    [c + d, h / 2, c - d, h / 2 - d, c - d, h / 2 + d]
            self.create_polygon(pts, fill=color_flecha, outline="")
        # Pastilla azul suave, redondeada, facil de agarrar
        ini, fin, _, _ = self._thumb()
        if cabe_todo:
            color = "#b7cadd"
        elif self._drag_offset is not None or self._hover:
            color = ACCENT
        else:
            color = "#8fb3d9"
        r = 7
        if vert:
            x0, y0, x1, y1 = 2, ini, w - 2, fin
        else:
            x0, y0, x1, y1 = ini, 2, fin, h - 2
        self.create_polygon(
            x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r,
            x1, y1 - r, x1, y1, x1 - r, y1, x0 + r, y1,
            x0, y1, x0, y1 - r, x0, y0 + r, x0, y0,
            smooth=True, fill=color, outline="")

    # --- interaccion ---
    def _set_hover(self, valor):
        self._hover = valor
        self._draw()

    def _scroll_units(self, n):
        if self._command and (self._hi - self._lo) < 0.999:
            self._command("scroll", n, "units")

    def _wheel(self, event):
        delta = getattr(event, "delta", 0)
        if delta:
            self._scroll_units(int(-delta / 120) * 3 or
                               (-3 if delta > 0 else 3))

    def _press(self, event):
        if (self._hi - self._lo) >= 0.999 or not self._command:
            return
        pos = event.y if self.orient == tk.VERTICAL else event.x
        ini, fin, pista_ini, pista_fin = self._thumb()
        if pos < pista_ini:
            self._command("scroll", -1, "units")
        elif pos > pista_fin:
            self._command("scroll", 1, "units")
        elif ini <= pos <= fin:
            self._drag_offset = pos - ini
            self._draw()
        else:
            self._command("scroll", -1 if pos < ini else 1, "pages")

    def _motion(self, event):
        if self._drag_offset is None or not self._command:
            return
        pos = event.y if self.orient == tk.VERTICAL else event.x
        ini, fin, pista_ini, pista_fin = self._thumb()
        pista = max(pista_fin - pista_ini, 1)
        tam = fin - ini
        libre = max(pista - tam, 1)
        span = min(max(self._hi - self._lo, 0.0), 1.0)
        nuevo_ini = min(max(pos - self._drag_offset, pista_ini),
                        pista_fin - tam)
        frac = (nuevo_ini - pista_ini) / libre * (1.0 - span)
        self._command("moveto", min(max(frac, 0.0), 1.0))

    def _release(self, event):
        self._drag_offset = None
        self._draw()

# Herramientas de la cinta: id -> pista de uso
TOOL_HINTS = {
    "mano": "✋ Mano: arrastra el PDF para moverte por la hoja.",
    "seleccion": "🖱 Selección de texto: arrastra sobre las palabras y se marcan en azul, renglón por renglón. Ctrl+C o clic derecho → Copiar.",
    "editar": "✏ Editar texto: arrastra con el cursor y marca el área que quieras usar. Si hay algo escrito ahí, se abre para modificarlo; si está vacía, escribes texto nuevo. Solo se toca lo de adentro del área. Clic fuera guarda como lo dejaste, Esc cancela. Doble clic en una palabra edita solo esa palabra.",
    "buscar": "🔍 Buscar: escribe una palabra o número a la derecha y pulsa Buscar.",
    "copiar_formato": "🖌 Copiar formato: da clic en el texto que te gusta cómo se ve y se copia su formato (letra, tamaño, negrita, color). Luego da clic o arrastra sobre otro texto y se pone igual, sin cambiar las palabras. Doble clic en el botón = se queda activa para aplicar varias veces; Esc la apaga.",
    "region": "▭ Seleccionar región: arrastra sobre la hoja para marcar la parte que quieras. Ctrl+C copiar, Ctrl+V pegar como objeto movible, Ctrl+X cortar, Supr eliminar dejando blanco. Clic fuera suelta la selección.",
    "anadir_texto": "⌨ Añadir texto: elige letra, tamaño y color arriba, haz clic en la hoja y escribe ahí. Sal de la caja con Enter, Esc o clic fuera: queda seleccionada y la arrastras a donde quieras. Doble clic para editarla otra vez, clic derecho para duplicarla o borrarla, clic en zona vacía para soltarla, Supr para borrarla.",
    "anadir_imagen": "🖼 Añadir imagen: elige la imagen y haz clic en la hoja donde va.",
    "resaltado": "🖍 Resaltado: arrastra sobre el texto que quieres resaltar en amarillo.",
    "subrayado": "U̲ Subrayado: arrastra sobre el texto que quieres subrayar.",
    "nota": "💬 Nota: haz clic en la hoja y escribe tu comentario.",
    "sello": "🔖 Sello: elige el sello y haz clic en la hoja donde va.",
    "enlace": "🔗 Añadir enlace: arrastra sobre el texto o área y escribe la dirección web.",
    "firmar": "✍ Firmar: elige la imagen de tu firma y haz clic en la hoja donde va.",
    "figura_sel": "🖱 Mover figura: clic en una figura y arrástrala para moverla; tira de sus esquinas o lados para hacerla más grande o chica (con Shift conserva la proporción). Clic en zona vacía o Esc la suelta; Supr la borra. Borde, relleno y grosor se aplican a la figura elegida.",
}
# Figuras tipo Word: id de herramienta -> (icono, nombre, pista)
SHAPE_TOOLS = {
    "fig_rectangulo": ("▭", "Rectángulo"),
    "fig_redondeado": ("▢", "Redondeado"),
    "fig_circulo": ("○", "Círculo"),
    "fig_linea": ("╱", "Línea"),
    "fig_flecha": ("➔", "Flecha"),
    "fig_triangulo": ("△", "Triángulo"),
    "fig_rombo": ("◇", "Rombo"),
    "fig_estrella": ("☆", "Estrella"),
}
for _tid, (_icon, _name) in SHAPE_TOOLS.items():
    TOOL_HINTS[_tid] = (
        f"{_icon} {_name}: arrastra sobre la hoja para dibujarlo. "
        f"Arriba eliges color de borde, relleno y grosor. "
        f"Con Shift sale cuadrado/círculo perfecto. Al soltar queda seleccionada: arrástrala para moverla o da clic en zona vacía para soltarla.")
TOOL_CURSORS = {
    "mano": "hand2", "seleccion": "xterm", "editar": "crosshair",
    "region": "crosshair", "copiar_formato": "spraycan",
    "buscar": "arrow", "anadir_texto": "xterm",
    "anadir_imagen": "crosshair", "resaltado": "xterm",
    "subrayado": "xterm", "nota": "crosshair", "sello": "crosshair",
    "enlace": "crosshair", "firmar": "crosshair",
    "figura_sel": "hand2",
}
for _tid in SHAPE_TOOLS:
    TOOL_CURSORS[_tid] = "crosshair"
# Herramientas que se usan arrastrando un rectangulo sobre el texto
DRAG_TOOLS = {"seleccion", "resaltado", "subrayado", "enlace"}

# Barra de formato tipo Word: familias amplias tipo Word/Windows
# (pdfcore.FONT_FAMILIES, ordenadas alfabeticamente). En pantalla
# cada nombre se muestra con su propia letra; al guardar, la
# fuente real del sistema se incrusta en el PDF (pdfcore).
FORMAT_FAMILIES = list(pdfcore.FONT_FAMILIES)
TK_FONT_NAMES = {name: name for name in FORMAT_FAMILIES}
FORMAT_SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20",
                "24", "28", "36", "48", "72"]
# Paleta de colores comunes: (nombre, hex, RGB 0-1 para el PDF)
FORMAT_COLORS = [
    ("Negro", "#000000", (0.0, 0.0, 0.0)),
    ("Gris", "#595959", (0.35, 0.35, 0.35)),
    ("Rojo", "#d40000", (0.83, 0.0, 0.0)),
    ("Azul", "#0b4fd4", (0.04, 0.31, 0.83)),
    ("Verde", "#1b7a43", (0.11, 0.48, 0.26)),
    ("Naranja", "#e67300", (0.90, 0.45, 0.0)),
    ("Morado", "#7b1fa2", (0.48, 0.12, 0.64)),
    ("Blanco", "#ffffff", (1.0, 1.0, 1.0)),
]



# ---------- Iconos propios, sutiles y modernos ----------
# Familia visual unica: linea fina azul/gris con relleno azul
# muy suave, dibujada con Pillow (sin emojis, que en Windows se
# veian de colores y desparejos). Se dibujan grandes (96 px) y
# se reducen para que la linea salga limpia.
_ICON_INK = (43, 87, 154, 255)      # azul Word
_ICON_SOFT = (220, 235, 247, 255)   # relleno azul suave
_ICON_GRAY = (122, 141, 163, 255)   # gris azulado
_ICON_MID = (74, 144, 196, 255)     # acento


def _make_icon(name, size, tone=None):
    S = 96
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    ink, soft, gray, mid = _ICON_INK, _ICON_SOFT, _ICON_GRAY, _ICON_MID
    if tone == "white":
        ink = (255, 255, 255, 255)
        gray = (207, 224, 242, 255)
        mid = (160, 195, 232, 255)
        soft = (71, 120, 188, 255)
    W = 6  # grosor de linea a 96 px

    def line(pts, fill=ink, w=W):
        d.line(pts, fill=fill, width=w, joint="curve")

    def rect(box, outline=ink, fill=None, w=W, r=8):
        d.rounded_rectangle(box, radius=r, outline=outline,
                            fill=fill, width=w)

    def doc(x0=26, y0=12, x1=70, y1=84, fold=True):
        rect([x0, y0, x1, y1], fill=(255, 255, 255, 255), r=6)
        if fold:
            d.polygon([(x1 - 16, y0 + 3), (x1 - 3, y0 + 16),
                       (x1 - 16, y0 + 16)], fill=soft)
            line([(x1 - 16, y0 + 3), (x1 - 16, y0 + 16),
                  (x1 - 3, y0 + 16)], w=4)

    def text_lines(x0=34, x1=62, ys=(42, 54, 66), fill=gray):
        for y in ys:
            line([(x0, y), (x1, y)], fill=fill, w=5)

    def arrow(x0, y0, x1, y1, fill=ink):
        line([(x0, y0), (x1, y1)], fill=fill)
        import math
        ang = math.atan2(y1 - y0, x1 - x0)
        for da in (2.65, -2.65):
            line([(x1, y1),
                  (x1 + 17 * math.cos(ang + da),
                   y1 + 17 * math.sin(ang + da))], fill=fill)

    def magnifier(cx=42, cy=42, r=24):
        d.ellipse([cx - r, cy - r, cx + r, cy + r],
                  outline=ink, fill=(255, 255, 255, 90), width=W)
        line([(cx + r - 5, cy + r - 5), (cx + r + 17, cy + r + 17)],
             w=8)

    def pencil(x0=24, y0=72, x1=66, y1=30):
        line([(x0, y0), (x1, y1)], w=11)
        d.polygon([(x0 - 4, y0 + 8), (x0 + 9, y0 - 3),
                   (x0 + 2, y0 + 3)], fill=mid)
        line([(x1 - 8, y1 + 8), (x1 + 2, y1 - 2)], fill=gray, w=5)

    if name == "open":
        d.polygon([(14, 26), (38, 26), (47, 36), (82, 36),
                   (82, 78), (14, 78)], fill=soft, outline=ink)
        d.polygon([(14, 46), (82, 46), (76, 78), (20, 78)],
                  fill=(255, 255, 255, 255), outline=ink)
    elif name == "save":
        rect([18, 16, 78, 80], fill=soft, r=8)
        rect([32, 16, 64, 40], fill=(255, 255, 255, 255), r=3)
        rect([30, 54, 66, 80], fill=(255, 255, 255, 255), r=3)
    elif name == "saveas":
        doc(18, 14, 58, 78)
        pencil(46, 80, 80, 46)
    elif name == "lock":
        rect([24, 42, 72, 82], fill=soft, r=8)
        d.arc([32, 14, 64, 56], 180, 360, fill=ink, width=W)
        d.ellipse([43, 56, 53, 66], fill=ink)
        line([(48, 64), (48, 74)], w=5)
    elif name == "exit":
        line([(20, 20), (48, 20), (48, 76), (20, 76)], fill=gray)
        arrow(36, 48, 76, 48)
    elif name == "hand":
        # Palma simple: dedos + pulgar, linea fina
        for x, top in ((34, 22), (46, 16), (58, 20), (69, 30)):
            line([(x, top + 22), (x, top)], w=8)
            d.ellipse([x - 4, top - 4, x + 4, top + 4], fill=ink)
        d.rounded_rectangle([28, 40, 76, 82], radius=14,
                            outline=ink, fill=soft, width=W)
        line([(30, 58), (18, 46)], w=8)
    elif name == "select":
        doc(20, 12, 64, 84)
        rect([30, 34, 78, 58], outline=mid, fill=(207, 228, 247, 160),
             r=4)
        line([(36, 46), (72, 46)], fill=ink, w=5)
    elif name == "edit":
        doc(18, 12, 62, 84)
        text_lines(28, 52, (36, 48))
        pencil(42, 80, 80, 42)
    elif name == "search":
        magnifier()
    elif name == "brush":
        # Brocha tipo Word: mango diagonal, virola y cerdas
        # azules con una pincelada suave abajo.
        line([(62, 14), (40, 44)], w=13)
        line([(66, 10), (74, 18)], fill=gray, w=7)
        d.polygon([(30, 36), (50, 52), (40, 64), (22, 48)],
                  fill=soft, outline=ink)
        d.polygon([(22, 48), (40, 64), (26, 82), (12, 66)],
                  fill=mid, outline=ink)
        line([(18, 86), (52, 86)], fill=mid, w=6)
    elif name == "region":
        rect([16, 20, 80, 76], outline=mid, fill=None, r=4)
        for x, y in ((16, 20), (80, 20), (16, 76), (80, 76)):
            d.rectangle([x - 6, y - 6, x + 6, y + 6],
                        fill=(255, 255, 255, 255), outline=ink, width=4)
        line([(30, 40), (66, 40)], fill=gray, w=5)
        line([(30, 54), (56, 54)], fill=gray, w=5)
    elif name == "copy":
        rect([32, 14, 78, 66], fill=soft, r=6)
        rect([18, 30, 64, 82], fill=(255, 255, 255, 255), r=6)
        text_lines(28, 54, (48, 60))
    elif name == "paste":
        rect([26, 18, 70, 84], fill=(255, 255, 255, 255), r=6)
        rect([38, 10, 58, 26], fill=soft, r=5)
        text_lines(36, 60, (44, 56, 68))
    elif name == "cut":
        d.ellipse([14, 56, 38, 80], outline=ink, width=W)
        d.ellipse([14, 16, 38, 40], outline=ink, width=W)
        line([(34, 66), (80, 24)])
        line([(34, 30), (80, 72)])
    elif name == "trash":
        line([(20, 28), (76, 28)], w=7)
        line([(38, 28), (38, 18), (58, 18), (58, 28)], fill=gray, w=5)
        d.polygon([(26, 34), (70, 34), (66, 82), (30, 82)],
                  outline=ink, fill=soft)
        line([(40, 44), (42, 72)], fill=gray, w=5)
        line([(56, 44), (54, 72)], fill=gray, w=5)
    elif name == "text":
        rect([14, 18, 82, 78], outline=gray, fill=None, r=6)
        line([(30, 34), (66, 34)], w=7)
        line([(48, 34), (48, 66)], w=7)
    elif name == "image":
        rect([14, 20, 82, 76], fill=soft, r=6)
        d.ellipse([24, 28, 40, 44], fill=mid)
        d.polygon([(18, 72), (42, 46), (56, 60), (66, 50),
                   (78, 72)], fill=(255, 255, 255, 255), outline=ink)
    elif name == "sign":
        line([(16, 78), (80, 78)], fill=gray, w=4)
        pts = [(20, 66), (34, 40), (42, 62), (52, 34), (60, 58),
               (70, 44), (78, 56)]
        line(pts, w=6)
    elif name == "plus":
        line([(48, 24), (48, 72)], w=9)
        line([(24, 48), (72, 48)], w=9)
    elif name == "minus":
        line([(24, 48), (72, 48)], w=9)
    elif name == "fitpage":
        rect([28, 12, 68, 84], fill=(255, 255, 255, 255), r=5)
        text_lines(36, 60, (34, 46, 58))
        for pts in ([(14, 26), (14, 14), (26, 14)],
                    [(70, 14), (82, 14), (82, 26)],
                    [(82, 70), (82, 82), (70, 82)],
                    [(26, 82), (14, 82), (14, 70)]):
            line(pts, fill=mid, w=6)
    elif name == "fitwidth":
        rect([24, 16, 72, 80], fill=(255, 255, 255, 255), r=5)
        text_lines(34, 62, (38, 50, 62))
        arrow(22, 48, 8, 48, fill=mid)
        arrow(74, 48, 88, 48, fill=mid)
    elif name == "prev":
        arrow(68, 48, 28, 48)
        line([(24, 26), (24, 70)], fill=gray, w=6)
    elif name == "next":
        arrow(28, 48, 68, 48)
        line([(72, 26), (72, 70)], fill=gray, w=6)
    elif name == "insert":
        doc(14, 18, 54, 84)
        line([(70, 34), (70, 62)], fill=mid, w=8)
        line([(56, 48), (84, 48)], fill=mid, w=8)
    elif name == "blank":
        doc(26, 12, 70, 84)
    elif name == "append":
        doc(14, 14, 50, 74)
        doc(42, 28, 78, 88)
        line([(84, 20), (84, 40)], fill=mid, w=7)
        line([(74, 30), (94, 30)], fill=mid, w=7)
    elif name == "extract":
        doc(16, 14, 56, 80)
        arrow(50, 62, 82, 62, fill=mid)
        line([(82, 40), (82, 84)], fill=gray, w=5)
    elif name == "rotate":
        d.arc([20, 20, 76, 76], 300, 160, fill=ink, width=7)
        d.polygon([(70, 14), (84, 30), (62, 34)], fill=ink)
    elif name == "move":
        arrow(48, 48, 48, 16)
        arrow(48, 48, 48, 80)
        arrow(48, 48, 16, 48)
        arrow(48, 48, 80, 48)
    elif name == "newdoc":
        doc(22, 12, 66, 84)
        line([(72, 58), (72, 82)], fill=mid, w=8)
        line([(60, 70), (84, 70)], fill=mid, w=8)
    elif name == "doc":
        doc()
        text_lines()
    elif name == "pages":
        rect([30, 12, 76, 72], fill=soft, r=6)
        rect([18, 26, 64, 86], fill=(255, 255, 255, 255), r=6)
        text_lines(28, 54, (46, 58))
    elif name == "highlight":
        rect([16, 58, 80, 74], outline=None,
             fill=(255, 235, 150, 255), r=3)
        line([(22, 38), (74, 38)], fill=gray, w=6)
        line([(22, 66), (74, 66)], w=6)
        pencil(52, 52, 82, 22)
    elif name == "underline":
        line([(24, 34), (72, 34)], w=7)
        line([(48, 34), (48, 62)], w=7)
        line([(24, 78), (72, 78)], fill=mid, w=7)
    elif name == "note":
        rect([18, 18, 78, 66], fill=(255, 248, 205, 255), r=8)
        d.polygon([(34, 66), (34, 84), (54, 66)],
                  fill=(255, 248, 205, 255), outline=ink)
        text_lines(30, 66, (36, 48))
    elif name == "stamp":
        rect([18, 52, 78, 80], fill=soft, r=5)
        line([(28, 66), (68, 66)], w=6)
        line([(48, 52), (48, 36)], w=7)
        d.ellipse([36, 14, 60, 38], outline=ink, fill=soft, width=W)
    elif name == "link":
        d.arc([14, 34, 54, 74], 90, 330, fill=ink, width=8)
        d.arc([42, 22, 82, 62], 270, 150, fill=mid, width=8)
        line([(38, 58), (58, 38)], w=8)
    elif name == "word":
        doc(22, 12, 74, 84)
        line([(34, 34), (42, 62), (48, 42), (54, 62), (62, 34)], w=7)
    elif name == "excel":
        rect([20, 16, 76, 80], fill=(255, 255, 255, 255), r=6)
        for y in (36, 52, 68):
            line([(20, y), (76, y)], fill=gray, w=4)
        for x in (39, 57):
            line([(x, 16), (x, 80)], fill=gray, w=4)
        rect([20, 16, 76, 36], outline=None, fill=soft, r=4)
    elif name == "ocr":
        doc(16, 12, 60, 84)
        text_lines(26, 50, (36, 48, 60))
        magnifier(64, 62, 20)
    elif name == "merge":
        doc(12, 16, 46, 78)
        doc(50, 16, 84, 78)
        arrow(40, 84, 56, 84, fill=mid)
    elif name == "split":
        doc(26, 12, 70, 84)
        for y in range(18, 80, 14):
            line([(48, y), (48, y + 7)], fill=mid, w=5)
    elif name == "compress":
        rect([18, 18, 78, 78], outline=gray, fill=None, r=6)
        arrow(30, 30, 44, 44, fill=mid)
        arrow(66, 30, 52, 44, fill=mid)
        arrow(30, 66, 44, 52, fill=mid)
        arrow(66, 66, 52, 52, fill=mid)
    elif name == "undo":
        d.arc([24, 24, 80, 80], 200, 40, fill=ink, width=8)
        d.polygon([(18, 34), (38, 30), (28, 50)], fill=ink)
    elif name == "redo":
        d.arc([16, 24, 72, 80], 140, -20, fill=ink, width=8)
        d.polygon([(78, 34), (58, 30), (68, 50)], fill=ink)
    elif name.startswith("align_"):
        mode = name.split("_", 1)[1]
        widths = [(18, 78), (18, 60), (18, 78), (18, 48)]
        for i, (x0, x1) in enumerate(widths):
            y = 28 + i * 15
            if mode == "center":
                x0, x1 = 48 - (x1 - x0) // 2, 48 + (x1 - x0) // 2
            elif mode == "right":
                x0, x1 = 78 - (x1 - x0), 78
            elif mode == "justify":
                x0, x1 = 18, 78
            line([(x0, y), (x1, y)], w=6)
    elif name == "duplicate":
        rect([34, 14, 80, 62], fill=soft, r=6)
        rect([16, 34, 62, 82], fill=(255, 255, 255, 255), r=6)
        line([(48, 48), (48, 68)], fill=mid, w=7)
        line([(38, 58), (58, 58)], fill=mid, w=7)
    elif name == "front":
        rect([16, 16, 62, 62], outline=gray, fill=None, r=6)
        rect([34, 34, 80, 80], fill=soft, r=6)
    elif name == "back":
        rect([34, 34, 80, 80], outline=gray, fill=None, r=6)
        rect([16, 16, 62, 62], fill=soft, r=6)
    elif name.startswith("fig_"):
        kind = name[4:]
        if kind == "rectangulo":
            rect([16, 28, 80, 68], fill=soft, r=4)
        elif kind == "redondeado":
            rect([16, 28, 80, 68], fill=soft, r=18)
        elif kind == "circulo":
            d.ellipse([20, 18, 76, 78], outline=ink, fill=soft, width=W)
        elif kind == "linea":
            line([(20, 76), (76, 20)], w=7)
        elif kind == "flecha":
            arrow(18, 72, 76, 24)
        elif kind == "triangulo":
            d.polygon([(48, 16), (80, 78), (16, 78)],
                      outline=ink, fill=soft)
        elif kind == "rombo":
            d.polygon([(48, 12), (80, 48), (48, 84), (16, 48)],
                      outline=ink, fill=soft)
        elif kind == "estrella":
            import math
            pts = []
            for i in range(10):
                r = 36 if i % 2 == 0 else 16
                a = -math.pi / 2 + i * math.pi / 5
                pts.append((48 + r * math.cos(a), 48 + r * math.sin(a)))
            d.polygon(pts, outline=ink, fill=soft)
    elif name == "info":
        d.ellipse([16, 16, 80, 80], outline=ink, fill=soft, width=W)
        d.ellipse([43, 28, 53, 38], fill=ink)
        line([(48, 46), (48, 68)], w=8)
    elif name == "question":
        d.ellipse([16, 16, 80, 80], outline=ink, fill=soft, width=W)
        d.arc([34, 26, 62, 54], 180, 20, fill=ink, width=8)
        line([(48, 50), (48, 60)], w=8)
        d.ellipse([43, 66, 53, 76], fill=ink)
    elif name == "warning":
        amber = (201, 138, 18, 255)
        d.polygon([(48, 14), (84, 78), (12, 78)],
                  fill=(253, 243, 215, 255), outline=amber)
        line([(48, 38), (48, 60)], fill=amber, w=8)
        d.ellipse([43, 66, 53, 76], fill=amber)
    elif name == "error":
        red = (192, 57, 43, 255)
        d.ellipse([16, 16, 80, 80], outline=red,
                  fill=(253, 232, 232, 255), width=W)
        line([(35, 35), (61, 61)], fill=red, w=8)
        line([(61, 35), (35, 61)], fill=red, w=8)
    elif name == "check":
        d.ellipse([16, 16, 80, 80], outline=ink, fill=soft, width=W)
        line([(32, 50), (44, 62), (66, 34)], w=9)
    else:
        doc()
        text_lines()
    return img.resize((size, size), Image.LANCZOS)


class ZoomSlider(tk.Canvas):
    """Deslizador de zoom tipo Word: pista azul suave, pastilla
    redonda, clic o arrastre. Escala logaritmica 30%-400% para
    que el recorrido se sienta parejo. Avisa en vivo (preview)
    y al soltar (final) para no re-renderizar en cada pixel."""

    MIN_Z, MAX_Z = 0.3, 4.0

    def __init__(self, parent, command=None, width=140):
        super().__init__(parent, width=width, height=24,
                         bg="#eaf2fa", highlightthickness=0,
                         cursor="hand2", takefocus=0)
        self._command = command
        self._zoom = DEFAULT_ZOOM
        self._drag = False
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)

    def set_zoom(self, zoom):
        self._zoom = min(max(float(zoom), self.MIN_Z), self.MAX_Z)
        self._draw()

    def _frac(self):
        import math
        return (math.log(self._zoom / self.MIN_Z)
                / math.log(self.MAX_Z / self.MIN_Z))

    def _zoom_at(self, x):
        import math
        w = max(self.winfo_width(), 40)
        frac = min(max((x - 10) / max(w - 20, 1), 0.0), 1.0)
        return self.MIN_Z * (self.MAX_Z / self.MIN_Z) ** frac

    def _draw(self):
        self.delete("all")
        w = max(self.winfo_width(), 40)
        y = 12
        x0, x1 = 10, w - 10
        # Pista y parte recorrida
        self.create_line(x0, y, x1, y, fill="#b7cadd", width=4,
                         capstyle=tk.ROUND)
        cx = x0 + self._frac() * (x1 - x0)
        self.create_line(x0, y, cx, y, fill=ACCENT, width=4,
                         capstyle=tk.ROUND)
        # Marcas 100% y 200%
        for z in (1.0, 2.0):
            import math
            f = (math.log(z / self.MIN_Z)
                 / math.log(self.MAX_Z / self.MIN_Z))
            mx = x0 + f * (x1 - x0)
            self.create_line(mx, y - 5, mx, y + 5, fill="#8fb3d9",
                             width=2)
        # Pastilla redonda blanca con borde azul
        r = 8 if self._drag else 7
        self.create_oval(cx - r, y - r, cx + r, y + r,
                         fill="white", outline=ACCENT, width=2)

    def _press(self, event):
        self._drag = True
        self._zoom = self._zoom_at(event.x)
        self._draw()
        if self._command:
            self._command(self._zoom, False)

    def _motion(self, event):
        if not self._drag:
            return
        self._zoom = self._zoom_at(event.x)
        self._draw()
        if self._command:
            self._command(self._zoom, False)

    def _release(self, event):
        if not self._drag:
            return
        self._drag = False
        self._zoom = self._zoom_at(event.x)
        self._draw()
        if self._command:
            self._command(self._zoom, True)



# ---------- Dialogos propios, centrados y azules ----------
# Luis (22/12/2026): la caja de "Cambios sin guardar" salia en
# una esquina y con la barra gris tosca de Windows. Ahora TODOS
# los dialogos propios (avisos, errores, confirmaciones,
# preguntas, elegir opcion y el progreso de OCR) salen EN MEDIO
# de la ventana principal, con el mismo estilo de la app: barra
# azul integrada con el titulo y la X (roja al pasar el raton,
# como la ventana principal), icono discreto en circulo suave,
# texto legible y botones bonitos (principal azul, secundarios
# suaves). Enter = accion principal, Esc = cancelar y el foco
# inicial va en la accion principal (o en el campo de texto).
# La logica no cambia: messagebox/simpledialog de abajo tienen
# la misma interfaz que los de tkinter y devuelven lo mismo.
_real_messagebox = messagebox
_real_simpledialog = simpledialog

_DIALOG_KINDS = {
    # kind: (icono, fondo del circulo)
    "info": ("info", "#e3eef9"),
    "question": ("question", "#e3eef9"),
    "warning": ("warning", "#fdf3d7"),
    "error": ("error", "#fde8e8"),
    "save": ("save", "#e3eef9"),
    "ocr": ("ocr", "#e3eef9"),
    "stamp": ("stamp", "#e3eef9"),
    "pages": ("pages", "#e3eef9"),
}


def _dialog_parent(parent=None):
    if parent is not None:
        try:
            return parent.winfo_toplevel()
        except Exception:
            return parent
    return tk._default_root


def _center_dialog(win, parent):
    """Centra el dialogo sobre la ventana principal (no en una
    esquina ni al centro de la pantalla si la app esta a un
    lado), sin salirse de la pantalla."""
    win.update_idletasks()
    # El tamano real puede crecer al mostrarse (ancho minimo,
    # barra de progreso): centrar con el tamano final, no con
    # el pedido, para que no quede corrido a un lado.
    min_w, min_h = win.minsize()
    w = max(win.winfo_reqwidth(), min_w,
            win.winfo_width() if win.winfo_ismapped() else 1, 1)
    h = max(win.winfo_reqheight(), min_h,
            win.winfo_height() if win.winfo_ismapped() else 1, 1)
    try:
        if parent is not None and parent.winfo_ismapped():
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = parent.winfo_width(), parent.winfo_height()
        else:
            raise tk.TclError("sin padre visible")
    except Exception:
        px, py = 0, 0
        pw = win.winfo_screenwidth()
        ph = win.winfo_screenheight()
    x = px + (pw - w) // 2
    y = py + (ph - h) // 2
    x = min(max(x, 8), max(win.winfo_screenwidth() - w - 8, 8))
    y = min(max(y, 8), max(win.winfo_screenheight() - h - 8, 8))
    win.geometry(f"+{x}+{y}")


def _dialog_shell(parent, title, on_close):
    """Ventana de dialogo sin barra gris: barra azul integrada
    con titulo y X, arrastrable, borde azul suave. Devuelve
    (ventana, cuerpo blanco). Nace oculta: quien la usa la
    centra con _center_dialog y la muestra."""
    parent = _dialog_parent(parent)
    win = tk.Toplevel(parent)
    win.withdraw()
    win.title(title)
    try:
        win.overrideredirect(True)
    except Exception:
        pass
    win.configure(bg=PANEL_BG, highlightthickness=1,
                  highlightbackground="#7aa5cf",
                  highlightcolor="#7aa5cf")
    win.resizable(False, False)
    win._dialog_photos = []
    header = tk.Frame(win, bg=HEADER_BG)
    header.pack(side=tk.TOP, fill=tk.X)
    titulo = tk.Label(header, text=title,
                      font=("Segoe UI", 10, "bold"),
                      bg=HEADER_BG, fg="white")
    titulo.pack(side=tk.LEFT, padx=(16, 8), pady=9)
    x_btn = tk.Button(
        header, text="✕", command=on_close,
        font=("Segoe UI", 11), bg=HEADER_BG, fg="white",
        activebackground="#e81123", activeforeground="white",
        relief=tk.FLAT, bd=0, padx=16, pady=5, cursor="hand2",
        highlightthickness=0, takefocus=0)
    x_btn.pack(side=tk.RIGHT, fill=tk.Y)
    x_btn.bind("<Enter>", lambda e: x_btn.config(bg="#e81123"))
    x_btn.bind("<Leave>", lambda e: x_btn.config(bg=HEADER_BG))
    # Arrastrar el dialogo desde su barra azul, como la ventana
    drag = {}

    def _drag_start(event):
        drag["dx"] = event.x_root - win.winfo_rootx()
        drag["dy"] = event.y_root - win.winfo_rooty()

    def _drag_move(event):
        if "dx" in drag:
            win.geometry(f"+{event.x_root - drag['dx']}"
                         f"+{event.y_root - drag['dy']}")

    for wgt in (header, titulo):
        wgt.bind("<ButtonPress-1>", _drag_start)
        wgt.bind("<B1-Motion>", _drag_move)
    body = tk.Frame(win, bg=PANEL_BG)
    body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    win.protocol("WM_DELETE_WINDOW", on_close)
    return win, body


def _dialog_footer(win):
    """Pie suave con linea superior, donde van los botones."""
    tk.Frame(win, bg=BORDER, height=1).pack(side=tk.TOP, fill=tk.X)
    footer = tk.Frame(win, bg=PANEL_HEAD_BG)
    footer.pack(side=tk.TOP, fill=tk.X)
    return footer


def _dialog_button(parent, text, command, primary=False, icon=None):
    """Boton de dialogo: principal azul con texto blanco o
    secundario blanco con borde azul suave; hover en ambos."""
    kw = {}
    if icon:
        photo = ImageTk.PhotoImage(
            _make_icon(icon, 18, tone="white" if primary else None))
        parent.winfo_toplevel()._dialog_photos.append(photo)
        kw = dict(image=photo, compound=tk.LEFT)
        text = " " + text
    if primary:
        btn = tk.Button(
            parent, text=text, command=command, font=FONT_BIG,
            bg=ACCENT, fg="white", activebackground=ACCENT_DARK,
            activeforeground="white", relief=tk.FLAT, bd=0,
            padx=20, pady=8, cursor="hand2",
            highlightthickness=2, highlightbackground=ACCENT,
            highlightcolor="#7aa5cf", **kw)
        btn.bind("<Enter>", lambda e: btn.config(bg=ACCENT_DARK))
        btn.bind("<Leave>", lambda e: btn.config(bg=ACCENT))
    else:
        btn = tk.Button(
            parent, text=text, command=command, font=FONT_BIG,
            bg=BTN_BG, fg=TEXT, activebackground=BTN_HOVER,
            activeforeground=ACCENT_DARK, relief=tk.FLAT, bd=0,
            padx=20, pady=8, cursor="hand2",
            highlightthickness=1, highlightbackground=BORDER,
            highlightcolor=ACCENT, **kw)
        btn.bind("<Enter>", lambda e: btn.config(bg=BTN_HOVER))
        btn.bind("<Leave>", lambda e: btn.config(bg=BTN_BG))
    return btn


def _dialog_icon_badge(win, parent, kind):
    """Icono discreto dentro de un circulo suave, a la
    izquierda del texto del dialogo."""
    icon_name, circle_bg = _DIALOG_KINDS.get(
        kind, _DIALOG_KINDS["info"])
    canvas = tk.Canvas(parent, width=56, height=56, bg=PANEL_BG,
                       highlightthickness=0, bd=0)
    canvas.create_oval(3, 3, 53, 53, fill=circle_bg, outline="")
    photo = ImageTk.PhotoImage(_make_icon(icon_name, 30))
    win._dialog_photos.append(photo)
    canvas.create_image(28, 28, image=photo)
    return canvas


def _run_dialog(parent, title, message="", buttons=(),
                heading=None, kind="info", cancel_value=None,
                entry=None):
    """Dialogo modal centrado sobre la ventana principal.

    buttons: lista de (texto, valor, es_principal[, icono]).
    entry: None o dict con show/initial/hint/validate; si hay
    campo de texto, el valor devuelto es (valor_boton, texto)
    ya validado, o (cancel_value, None) si cancela.
    Enter = accion principal (o el boton enfocado con Tab),
    Esc o la X = cancelar."""
    parent = _dialog_parent(parent)
    if parent is None:
        raise tk.TclError("sin ventana principal")
    if title == APP_NAME:
        title = "CI GROUP"
    result = [cancel_value, None]
    win = None

    def close(value):
        result[0] = value
        if win is not None:
            try:
                win.grab_release()
            except Exception:
                pass
            win.destroy()

    win, body = _dialog_shell(parent, title,
                              lambda: close(cancel_value))
    content = tk.Frame(body, bg=PANEL_BG)
    content.pack(fill=tk.BOTH, expand=True, padx=24, pady=20)
    _dialog_icon_badge(win, content, kind).pack(
        side=tk.LEFT, anchor=tk.N, padx=(0, 16))
    textos = tk.Frame(content, bg=PANEL_BG)
    textos.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    if heading:
        tk.Label(textos, text=heading,
                 font=("Segoe UI", 12, "bold"), bg=PANEL_BG,
                 fg=TEXT, justify=tk.LEFT, anchor=tk.W,
                 wraplength=400).pack(anchor=tk.W,
                                      pady=(2, 6 if message else 0))
    if message:
        tk.Label(textos, text=message, font=FONT, bg=PANEL_BG,
                 fg="#3d4a59", justify=tk.LEFT, anchor=tk.W,
                 wraplength=400).pack(anchor=tk.W)
    entry_widget = None
    error_label = None
    if entry is not None:
        entry_widget = tk.Entry(
            textos, font=("Segoe UI", 11), relief=tk.FLAT, bd=0,
            bg="white", fg=TEXT, insertbackground=ACCENT_DARK,
            highlightthickness=1, highlightbackground=BORDER,
            highlightcolor=ACCENT, width=38,
            show=entry.get("show") or "")
        entry_widget.pack(anchor=tk.W, fill=tk.X,
                          pady=(10 if (heading or message) else 2, 0),
                          ipady=6)
        if entry.get("initial"):
            entry_widget.insert(0, str(entry["initial"]))
        if entry.get("hint"):
            tk.Label(textos, text=entry["hint"], font=FONT_SMALL,
                     bg=PANEL_BG, fg=MUTED, justify=tk.LEFT,
                     anchor=tk.W).pack(anchor=tk.W, pady=(5, 0))
        error_label = tk.Label(textos, text="", font=FONT_SMALL,
                               bg=PANEL_BG, fg="#c0392b",
                               justify=tk.LEFT, anchor=tk.W,
                               wraplength=400)
        error_label.pack(anchor=tk.W)

    def choose(value):
        if entry_widget is not None and value != cancel_value:
            texto = entry_widget.get()
            validate = entry.get("validate")
            if validate is not None:
                ok, parsed, error = validate(texto)
                if not ok:
                    error_label.config(text=error)
                    entry_widget.config(
                        highlightbackground="#e0a3a3",
                        highlightcolor="#c0392b")
                    entry_widget.focus_set()
                    entry_widget.selection_range(0, tk.END)
                    return
                result[1] = parsed
            else:
                result[1] = texto
        close(value)

    footer = _dialog_footer(win)
    btn_frame = tk.Frame(footer, bg=PANEL_HEAD_BG)
    btn_frame.pack(side=tk.RIGHT, padx=16, pady=12)
    primary_btn = None
    primary_value = cancel_value
    made = []
    for spec in buttons:
        text, value, primary = spec[0], spec[1], spec[2]
        icon = spec[3] if len(spec) > 3 else None
        btn = _dialog_button(
            btn_frame, text,
            lambda v=value: choose(v), primary=primary, icon=icon)
        btn.pack(side=tk.LEFT, padx=(8, 0))
        made.append(btn)
        if primary and primary_btn is None:
            primary_btn, primary_value = btn, value
    if primary_btn is None and made:
        primary_btn = made[0]
        primary_value = buttons[0][1]

    def on_return(_event=None):
        # Enter: si el foco esta en un boton (Tab), ese manda;
        # si no, la accion principal.
        focused = win.focus_get()
        if focused in made:
            focused.invoke()
        else:
            choose(primary_value)
        return "break"

    def on_escape(_event=None):
        close(cancel_value)
        return "break"

    win.bind("<Return>", on_return)
    win.bind("<KP_Enter>", on_return)
    win.bind("<Escape>", on_escape)
    if entry_widget is not None:
        entry_widget.bind("<Return>", on_return)
        entry_widget.bind("<KP_Enter>", on_return)
        entry_widget.bind("<Escape>", on_escape)
    win.minsize(460, 0)
    _center_dialog(win, parent)
    win.deiconify()
    win.update_idletasks()
    _center_dialog(win, parent)
    win.lift()
    try:
        win.transient(parent)
    except Exception:
        pass
    try:
        win.grab_set()
    except Exception:
        pass
    if entry_widget is not None:
        entry_widget.focus_set()
        entry_widget.selection_range(0, tk.END)
        entry_widget.icursor(tk.END)
    elif primary_btn is not None:
        primary_btn.focus_set()
    else:
        win.focus_set()
    parent.wait_window(win)
    if entry is not None:
        return result[0], result[1]
    return result[0]


def _run_choice_dialog(parent, title, heading, options,
                       kind="info"):
    """Dialogo centrado para elegir una opcion de una lista
    (donde van las hojas, que sello poner). options: lista de
    (texto, valor, icono). Devuelve el valor o None."""
    parent = _dialog_parent(parent)
    result = [None]
    win = None

    def close(value):
        result[0] = value
        if win is not None:
            try:
                win.grab_release()
            except Exception:
                pass
            win.destroy()

    win, body = _dialog_shell(parent, title, lambda: close(None))
    content = tk.Frame(body, bg=PANEL_BG)
    content.pack(fill=tk.BOTH, expand=True, padx=24, pady=20)
    _dialog_icon_badge(win, content, kind).pack(
        side=tk.LEFT, anchor=tk.N, padx=(0, 16))
    textos = tk.Frame(content, bg=PANEL_BG)
    textos.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    tk.Label(textos, text=heading, font=("Segoe UI", 12, "bold"),
             bg=PANEL_BG, fg=TEXT, justify=tk.LEFT, anchor=tk.W,
             wraplength=380).pack(anchor=tk.W, pady=(2, 10))
    option_btns = []
    for text, value, icon in options:
        btn = _dialog_button(
            textos, text, lambda v=value: close(v), icon=icon)
        btn.config(anchor=tk.W, padx=14, pady=9)
        btn.pack(fill=tk.X, pady=(0, 6))
        option_btns.append(btn)
    footer = _dialog_footer(win)
    cancel = _dialog_button(footer, "Cancelar",
                            lambda: close(None))
    cancel.pack(side=tk.RIGHT, padx=16, pady=12)

    def on_return(_event=None):
        focused = win.focus_get()
        if focused in option_btns or focused is cancel:
            focused.invoke()
        elif option_btns:
            option_btns[0].invoke()
        return "break"

    win.bind("<Return>", on_return)
    win.bind("<KP_Enter>", on_return)
    win.bind("<Escape>", lambda e: (close(None), "break")[1])
    win.minsize(460, 0)
    _center_dialog(win, parent)
    win.deiconify()
    win.update_idletasks()
    _center_dialog(win, parent)
    win.lift()
    try:
        win.transient(parent)
    except Exception:
        pass
    try:
        win.grab_set()
    except Exception:
        pass
    if option_btns:
        option_btns[0].focus_set()
    parent.wait_window(win)
    return result[0]


class _MessageBox:
    """Sustituto de tkinter.messagebox con el diseno de la app:
    centrado sobre la ventana principal y sin barra gris.
    Misma interfaz y mismos valores de regreso."""

    @staticmethod
    def _show(kind, title, message, parent=None):
        try:
            _run_dialog(parent, title, message,
                        buttons=[("Aceptar", "ok", True)],
                        kind=kind, cancel_value="ok")
        except Exception:
            getattr(_real_messagebox,
                    {"info": "showinfo", "warning": "showwarning",
                     "error": "showerror"}[kind])(title, message)
        return "ok"

    @staticmethod
    def showinfo(title, message, **kw):
        return _MessageBox._show("info", title, message,
                                 kw.get("parent"))

    @staticmethod
    def showwarning(title, message, **kw):
        return _MessageBox._show("warning", title, message,
                                 kw.get("parent"))

    @staticmethod
    def showerror(title, message, **kw):
        return _MessageBox._show("error", title, message,
                                 kw.get("parent"))

    @staticmethod
    def askyesno(title, message, **kw):
        try:
            return bool(_run_dialog(
                kw.get("parent"), title, message,
                buttons=[("Sí", True, True), ("No", False, False)],
                kind="question", cancel_value=False))
        except Exception:
            return _real_messagebox.askyesno(title, message)


class _SimpleDialog:
    """Sustituto de tkinter.simpledialog (askstring/askfloat)
    con el mismo diseno centrado. Devuelve None si cancela."""

    @staticmethod
    def askstring(title, prompt, show=None, initialvalue=None,
                  parent=None, **kw):
        try:
            value, texto = _run_dialog(
                parent, title, heading=prompt, kind="info",
                buttons=[("Aceptar", True, True),
                         ("Cancelar", False, False)],
                cancel_value=False,
                entry={"show": show, "initial": initialvalue})
        except Exception:
            return _real_simpledialog.askstring(
                title, prompt, show=show,
                initialvalue=initialvalue, parent=parent)
        return texto if value else None

    @staticmethod
    def askfloat(title, prompt, initialvalue=None, minvalue=None,
                 maxvalue=None, parent=None, **kw):
        def validate(texto):
            try:
                numero = float(str(texto).replace(",", "."))
            except (TypeError, ValueError):
                return False, None, "Escribe un número, por ejemplo 5."
            if minvalue is not None and numero < minvalue:
                return False, None, \
                    f"El mínimo es {minvalue:g}."
            if maxvalue is not None and numero > maxvalue:
                return False, None, \
                    f"El máximo es {maxvalue:g}."
            return True, numero, ""

        hint = None
        if minvalue is not None and maxvalue is not None:
            hint = f"Entre {minvalue:g} y {maxvalue:g}."
        try:
            value, numero = _run_dialog(
                parent, title, heading=prompt, kind="info",
                buttons=[("Aceptar", True, True),
                         ("Cancelar", False, False)],
                cancel_value=False,
                entry={"initial": initialvalue, "hint": hint,
                       "validate": validate})
        except Exception:
            return _real_simpledialog.askfloat(
                title, prompt, initialvalue=initialvalue,
                minvalue=minvalue, maxvalue=maxvalue,
                parent=parent)
        return numero if value else None


messagebox = _MessageBox
simpledialog = _SimpleDialog


class App(tk.Tk):
    def __init__(self, initial_files=None):
        super().__init__()
        # PDFs que Windows paso al abrir (doble clic en un PDF
        # cuando CI GROUP es el programa predeterminado, "Abrir
        # con", o arrastrar el PDF sobre el acceso directo).
        # Se abren al terminar de construir la ventana, cada
        # uno en su pestana y al 100% (DEFAULT_ZOOM).
        self._initial_files = [
            f for f in (initial_files or [])
            if f and not str(f).startswith("-")]
        self.title(APP_NAME + " v" + APP_VERSION)
        self.geometry("1420x860")
        self.minsize(1180, 660)
        self.configure(bg=BG, highlightthickness=1,
                       highlightbackground="#7aa5cf",
                       highlightcolor="#7aa5cf")
        # Ventana SIN barra gris de Windows (Luis, 22/12/2026):
        # minimizar / maximizar / cerrar viven en la barra azul
        # de la app, que tambien sirve para arrastrar la ventana.
        # El titulo se sigue fijando para la barra de tareas.
        self._win_maximized = False
        self._win_restore_geo = None  # (x, y, ancho, alto)
        self._win_drag = None         # dict al arrastrar la barra
        self._win_resize = None       # dict al tirar de un borde
        self._resize_grips = []       # (marco, direccion)
        self._max_btn = None
        try:
            self.overrideredirect(True)
        except Exception:
            pass
        self.doc = None
        self.path = None
        self.pageno = 0
        self.zoom = DEFAULT_ZOOM
        self.photo = None
        self.tool = "mano"
        self.pending_image = None   # (ruta, ancho_pt) imagen/firma
        self.pending_stamp = None   # texto del sello
        self._sel_start = None      # inicio de arrastre de seleccion
        self._sel_anchor = None     # punto PDF donde empezo
        self.text_selection = None  # dict: pageno, text, rects
        self._sel_photo = None      # overlay azul semitransparente
        self._words_cache = None    # (id doc, hoja, estado, palabras)
        self.results = []        # coincidencias de la busqueda
        self.result_index = -1   # coincidencia actual
        self.highlight = None    # (pageno, rect) a resaltar
        # Edicion en el lugar
        self.edit_entry = None
        self.edit_span = None
        self._edit_done = True
        self._edit_initial_fmt = None  # formato al abrir la edicion
        self._choosing_color = False
        # Barra de formato tipo Word (valores actuales)
        self.fmt_family = tk.StringVar(value=pdfcore.DEFAULT_FAMILY)
        self.fmt_size = tk.StringVar(value="12")
        self.fmt_bold = False
        self.fmt_italic = False
        self.fmt_underline = False
        self.fmt_color = (0.0, 0.0, 0.0)   # RGB 0-1 para el PDF
        self.fmt_align = "left"
        # Brocha Copiar formato: formato copiado, si se queda
        # activa para aplicar varias veces (doble clic en el
        # boton) y el arrastre en curso sobre la hoja.
        self._brush_fmt = None
        self._brush_lock = False
        self._brush_drag = None
        self._brush_btn_at = 0.0
        self._brush_banner = None
        self._brush_banner_label = None
        # Miniaturas
        self.thumb_photos = {}   # pageno -> PhotoImage (cache)
        self.thumb_frames = []   # compat: lista de posiciones
        self._thumb_heights = []
        self._thumb_tops = []
        self._thumb_total_h = 0
        self._thumb_visible = (-1, -1)
        self._thumb_drag_target = None
        self._render_cache = {}  # (doc,estado,hoja,zoom)->(img,zoom)
        self._render_order = []
        self._prefetch_token = 0
        self._wheel_anim = None
        self._wheel_target = None
        self._thumb_token = 0    # cancela generaciones viejas
        self._drag_start = None
        self.undo_stack = []
        self.redo_stack = []
        self.undo_btn = None
        self.redo_btn = None
        # Cambios sin guardar: cada estado del documento tiene un
        # numero; hay cambios sin guardar cuando el estado actual
        # no es el ultimo estado guardado en disco. Asi, deshacer
        # hasta el estado guardado apaga el aviso solo.
        self.dirty = False
        self._state_counter = 0
        self._state_id = 0
        self._saved_state_id = 0
        self.dirty_label = None
        self.edit_window_id = None
        self._edit_offset = (0.0, 0.0)
        self._box_drag = None
        self._moving_box = False
        self._edit_resize = None  # dict al tirar de un puntito
        self._edit_sel_rect_px = None  # seleccion del editor
        self._edit_base_rect = None
        self._thumb_drag = None
        # Figuras tipo Word: estilo actual y figura seleccionada
        self.shape_stroke = (0.17, 0.34, 0.60)   # borde azul
        self.shape_fill = None                   # sin relleno
        self.shape_width = 2.0
        self.selected_shape = None   # (pageno, xref)
        self.selected_textbox = None  # (pageno, xref) caja de texto
        self._textbox_move = None     # dict al arrastrar la caja
        self._textbox_tab = None      # rect canvas manija Mover
        self._shape_start = None     # inicio de arrastre (canvas)
        self._shape_move = None      # dict al mover una figura
        self._obj_resize = None      # dict al tirar de una esquina
        self._sel_handle_rects = {}  # kind -> (rect, pad_px)
        self._hover_cursor = None
        self._loading_shape_style = False
        # Pestanas de PDFs abiertos: cada una guarda su documento,
        # pagina, zoom, busqueda e historial. Los atributos de
        # arriba son los de la pestana ACTIVA.
        self.tabs = []
        self.current_tab = -1
        self.tabs_bar = None
        self._tab_frames = []    # (marco, indice) para soltar hojas
        self._plus_button = None
        # Portapapeles interno de HOJA completa: sobrevive al
        # cambiar de pestana para pegar en otro PDF.
        self.page_clipboard = None   # dict: data, label
        self.region_sel = None       # (pageno, rect) seleccionada
        self.region_clipboard = None  # dict: png, w, h
        self.selected_region_obj = None  # (pageno, xref) pegada
        self._region_drag = None
        self._area_drag = None  # arrastre del area a editar
        self._clip_kind = None       # page|region|text|object
        self._object_clipboard = None  # objeto copiado (clic der.)
        self._clip_seq = None        # secuencia portapapeles al copiar
        self.ocr_banner = None
        self._icons = {}          # (nombre, tamano) -> PhotoImage
        self._ribbon_all = []     # botones de la cinta
        self._ribbon_compact = False
        self._ribbon_normal_w = 0
        self._fitting_ribbon = False
        self.zoom_slider = None
        self.zoom_entry = None
        self.zoom_var = tk.StringVar(value="100%")
        self.page_status = None
        self._zoom_apply_job = None
        # Paneles colapsables: el PDF domina la ventana.
        # Miniaturas angostas visibles; buscador oculto por
        # defecto (se abre con Buscar o el boton de arriba).
        self._thumbs_visible = True
        self._search_visible = False
        self._wide = False
        self._pre_wide_panels = (True, False)
        # Anchos de panel que el usuario arrastro: se recuerdan
        # al ocultar/mostrar y al entrar/salir de modo amplio,
        # para que nada se reacomode solo.
        self._thumbs_w = 148
        self._search_w = 284
        self._pre_wide_zoom = None
        self._tabs_bar_w = 0
        # Centrado horizontal de la hoja: tamano de la imagen
        # actual y ultimo ancho del visor (para recentrar al
        # redimensionar o abrir/cerrar paneles sin saltos).
        self._page_img_w = 0
        self._page_img_h = 0
        self._last_canvas_w = 0
        self.header = None
        self.thumbs_panel = None
        self.viewer_panel = None
        self.search_panel = None
        self._panel_toggle_btns = {}
        self._ocr_job = None
        self._pending_search = None
        self._load_logo()
        # Icono de ventana/barra de tareas: logo.ico (Windows).
        # OJO: iconbitmap(default=...) solo fija el icono por
        # defecto de las ventanas nuevas; la ventana principal
        # se quedaba con el icono generico de Python en la
        # barra de tareas. Hay que fijarlo TAMBIEN sin default.
        _ico = os.path.join(BASE_DIR, "logo.ico")
        if os.path.exists(_ico):
            try:
                self.iconbitmap(_ico)
            except Exception:
                pass
            try:
                self.iconbitmap(default=_ico)
            except Exception:
                pass
        # Refuerzo Windows: WM_SETICON directo al HWND y estilo
        # de ventana de aplicacion (barra de tareas) aunque no
        # haya barra gris. Se hace cuando la ventana ya existe.
        self.after_idle(self._apply_windows_window_icon)
        self.after(400, self._apply_windows_window_icon)
        self._build_ui()
        # Bordes invisibles para redimensionar la ventana sin
        # barra gris, y Alt+F4 cierra igual que la X azul
        # (con el aviso de cambios sin guardar).
        self._build_resize_grips()
        self.bind_all('<Alt-F4>', self._on_alt_f4)
        self.bind('<Map>', self._on_window_map)
        self.bind_all('<Escape>', self._on_escape)
        self.bind_all('<Return>', self._on_return_key)
        for _k in ('<Left>', '<Right>', '<Up>', '<Down>',
                   '<Shift-Left>', '<Shift-Right>',
                   '<Shift-Up>', '<Shift-Down>'):
            self.bind_all(_k, self._on_arrow_key)
        self._rebuild_tabs_bar()
        self._clear_viewer()
        self.set_tool("mano")
        if self._initial_files:
            # Ya con la ventana construida: abrir lo que paso
            # Windows. Varios archivos = varias pestanas; si
            # uno esta danado, avisa cual y abre los demas.
            self.after_idle(self._open_initial_files)
        # Aviso de actualizacion en segundo plano: si en
        # GitHub hay una version mas nueva, avisa solo. Si no
        # hay internet o falla, no molesta.
        if not os.environ.get("CI_GROUP_NO_UPDATE_CHECK"):
            self.after(800, self._check_for_update)

    def _check_for_update(self, manual=False):
        # El hilo solo consulta la red y deja el resultado en
        # una cola; el dialogo se abre desde el hilo principal
        # (Tkinter no es seguro entre hilos: en Windows el
        # aviso podia perderse en silencio).
        import queue
        import threading
        if getattr(self, "_update_checking", False):
            return
        self._update_checking = True
        resultado = queue.Queue()

        def work():
            resultado.put(_check_latest_release())

        threading.Thread(target=work, daemon=True).start()

        def poll():
            try:
                info = resultado.get_nowait()
            except queue.Empty:
                self.after(300, poll)
                return
            self._update_checking = False
            if info:
                self._show_update(info)
            elif manual and info is not None:
                _run_dialog(
                    self, "CI GROUP",
                    f"Ya tienes la versión más reciente "
                    f"(v{APP_VERSION}).",
                    buttons=[("Aceptar", "ok", True)],
                    heading="Sin actualizaciones",
                    kind="info", cancel_value="ok")
            elif manual:
                _run_dialog(
                    self, "CI GROUP",
                    "No se pudo revisar si hay actualización. "
                    "Revisa tu internet e inténtalo otra vez.",
                    buttons=[("Aceptar", "ok", True)],
                    heading="No se pudo revisar",
                    kind="info", cancel_value="ok")

        self.after(300, poll)

    def _show_update(self, info):
        try:
            if not self.winfo_exists():
                return
            # Traer la ventana al frente para que el aviso no
            # quede atras de otra ventana o de un PDF abierto.
            self.deiconify()
            self.lift()
            self.focus_force()
        except Exception:
            pass
        notas = info.get("notes") or ""
        if len(notas) > 400:
            notas = notas[:400].rstrip() + "…"
        mensaje = (
            f"Ya salió la versión {info['version']} y tú tienes "
            f"la {APP_VERSION}.\n\n"
            "Dale «Actualizar ahora» y el programa se "
            "actualiza solo, sin descargar ni pegar carpetas. "
            "No pierdes nada.")
        if notas:
            mensaje += "\n\nNovedades:\n" + notas
        choice = _run_dialog(
            self, "CI GROUP", mensaje,
            buttons=[("Actualizar ahora", "update",
                      True, "save"),
                     ("Ahora no", "later", False)],
            heading="Hay una actualización de "
                    "CI GROUP PDF Editor",
            kind="info", cancel_value="later")
        if choice == "update":
            self._start_update(info)

    def _start_update(self, info):
        """Actualizacion con un clic: descarga el paquete del
        Release, lo verifica y lo instala en su propia
        carpeta conservando venv y datos. Progreso centrado;
        si algo falla, todo queda como estaba."""
        if getattr(self, "_updating", False):
            return
        # Cambios sin guardar: preguntar antes, como al cerrar
        for i in range(len(self.tabs)):
            self._activate_tab(i)
            if not self._confirm_discard("actualizar"):
                self.set_status(
                    "Actualización cancelada: guarda tus "
                    "cambios y vuelve a intentarlo.")
                return
        assets = info.get("assets") or {}
        frozen = _is_frozen_exe()
        asset = assets.get("exe" if frozen else "zip") or {}
        if not asset.get("url"):
            elegido = _run_dialog(
                self, "CI GROUP",
                "No se encontró el paquete de actualización "
                "para esta instalación. Puedes bajarlo a mano "
                "desde la página de descargas.",
                buttons=[("Abrir página de descarga", "web",
                          True),
                         ("Cerrar", "close", False)],
                heading="Actualización manual",
                kind="info", cancel_value="close")
            if elegido == "web":
                self._open_download_page()
            return
        self._updating = True
        job = {"cancel": False, "done": False, "error": None,
               "staged_exe": None, "version": info["version"]}
        win, body = _dialog_shell(
            self, "Actualizando CI GROUP PDF Editor",
            lambda: job.__setitem__("cancel", True))
        content = tk.Frame(body, bg=PANEL_BG)
        content.pack(fill=tk.BOTH, expand=True, padx=24,
                     pady=20)
        _dialog_icon_badge(win, content, "info").pack(
            side=tk.LEFT, anchor=tk.N, padx=(0, 16))
        textos = tk.Frame(content, bg=PANEL_BG)
        textos.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        label = tk.Label(
            textos,
            text=f"Actualizando a la versión "
                 f"{info['version']}…",
            font=("Segoe UI", 12, "bold"), bg=PANEL_BG,
            fg=TEXT, justify=tk.LEFT, anchor=tk.NW,
            wraplength=400, height=2)
        label.pack(anchor=tk.W, pady=(2, 10))
        try:
            _style = ttk.Style(self)
            _style.configure(
                "Ci.Horizontal.TProgressbar",
                troughcolor="#e6eef6", background=ACCENT,
                bordercolor=BORDER, lightcolor=ACCENT,
                darkcolor=ACCENT, thickness=14)
        except Exception:
            pass
        bar = ttk.Progressbar(
            textos, length=400, maximum=100,
            mode="determinate",
            style="Ci.Horizontal.TProgressbar")
        bar.pack(anchor=tk.W, fill=tk.X)
        sub = tk.Label(textos, text="Descargando…",
                       font=FONT, bg=PANEL_BG, fg=MUTED,
                       justify=tk.LEFT, anchor=tk.W,
                       wraplength=400)
        sub.pack(anchor=tk.W, pady=(8, 0))
        footer = _dialog_footer(win)
        btn_frame = tk.Frame(footer, bg=PANEL_HEAD_BG)
        btn_frame.pack(side=tk.RIGHT, padx=16, pady=12)
        cancel_btn = _dialog_button(
            btn_frame, "Cancelar",
            lambda: job.__setitem__("cancel", True))
        cancel_btn.pack(side=tk.LEFT, padx=(8, 0))
        job.update({"win": win, "label": label, "bar": bar,
                    "sub": sub, "btn_frame": btn_frame,
                    "cancel_btn": cancel_btn})
        win.minsize(520, 0)
        _center_dialog(win, self)
        win.deiconify()
        win.update_idletasks()
        _center_dialog(win, self)
        win.lift()
        try:
            win.grab_set()
        except Exception:
            pass
        import queue
        import threading
        cola = queue.Queue()
        job["queue"] = cola
        threading.Thread(
            target=self._update_worker,
            args=(job, info, asset, frozen),
            daemon=True).start()
        self.after(120, lambda: self._update_poll(job))

    def _update_worker(self, job, info, asset, frozen):
        """Hilo: descargar, verificar e instalar. Nunca toca
        Tkinter; avisa por la cola."""
        import os as _os
        import tempfile
        cola = job["queue"]
        tmp = None
        try:
            sufijo = ".exe" if frozen else ".zip"
            fd, tmp = tempfile.mkstemp(
                prefix="cigroup-update-", suffix=sufijo)
            _os.close(fd)

            def progress(hecho, total):
                cola.put(("progress", hecho, total))

            _download_update_file(
                asset["url"], tmp,
                expected_size=asset.get("size") or 0,
                digest=asset.get("digest") or "",
                progress=progress,
                cancel=lambda: job["cancel"])
            if job["cancel"]:
                raise RuntimeError("descarga cancelada")
            cola.put(("installing",))
            if frozen:
                # .exe unico: dejar el nuevo junto al actual;
                # un ayudante lo reemplaza al cerrar y
                # reabre ya actualizado.
                destino = _os.path.join(
                    _install_dir(),
                    "CI GROUP PDF Editor.nuevo.exe")
                import shutil
                shutil.copy2(tmp, destino)
                job["staged_exe"] = destino
            else:
                _apply_zip_update(
                    tmp, _install_dir(),
                    expected_version=info["version"])
            cola.put(("done",))
        except Exception as exc:
            cola.put(("error", str(exc)))
        finally:
            if tmp:
                try:
                    _os.remove(tmp)
                except Exception:
                    pass

    def _update_poll(self, job):
        import queue
        cola = job["queue"]
        try:
            while True:
                evento = cola.get_nowait()
                if evento[0] == "progress":
                    _t, hecho, total = evento
                    if total:
                        pct = min(100, hecho * 100 // total)
                        job["bar"].config(value=pct)
                        job["sub"].config(
                            text=f"Descargando… {pct}% "
                                 f"({hecho // 1024} de "
                                 f"{total // 1024} KB)")
                    else:
                        job["sub"].config(
                            text=f"Descargando… "
                                 f"{hecho // 1024} KB")
                elif evento[0] == "installing":
                    job["bar"].config(value=100)
                    job["sub"].config(
                        text="Instalando la actualización…")
                    job["cancel_btn"].config(state=tk.DISABLED)
                elif evento[0] == "done":
                    self._update_finish(job, ok=True)
                    return
                elif evento[0] == "error":
                    self._update_finish(
                        job, ok=False, error=evento[1])
                    return
        except queue.Empty:
            pass
        if job["win"].winfo_exists():
            self.after(120, lambda: self._update_poll(job))

    def _update_finish(self, job, ok, error=""):
        self._updating = False
        win = job["win"]
        if not win.winfo_exists():
            return
        for btn in list(job["btn_frame"].winfo_children()):
            btn.destroy()
        if ok:
            job["label"].config(
                text=f"¡Listo! Ya tienes la versión "
                     f"{job['version']}.")
            job["bar"].config(value=100)
            job["sub"].config(
                text="Reinicia el programa para usar la "
                     "versión nueva. Tus documentos y tu "
                     "instalación quedan igual.")
            _dialog_button(
                job["btn_frame"], "Reiniciar ahora",
                lambda: self._restart_after_update(job),
                primary=True, icon="save").pack(
                    side=tk.LEFT, padx=(8, 0))
            _dialog_button(
                job["btn_frame"], "Después",
                win.destroy).pack(side=tk.LEFT, padx=(8, 0))
        else:
            job["label"].config(
                text="No se pudo actualizar.")
            job["sub"].config(
                text=f"{error}\n\nTu programa quedó como "
                     "estaba, sin cambios. Revisa tu internet "
                     "e inténtalo otra vez, o descarga la "
                     "versión nueva a mano.")
            _dialog_button(
                job["btn_frame"], "Abrir página de descarga",
                lambda: self._open_download_page(win),
                primary=True).pack(side=tk.LEFT, padx=(8, 0))
            _dialog_button(
                job["btn_frame"], "Cerrar",
                win.destroy).pack(side=tk.LEFT, padx=(8, 0))
        _center_dialog(win, self)
        win.lift()

    def _open_download_page(self, win=None):
        try:
            import webbrowser
            webbrowser.open(UPDATE_DOWNLOAD_URL)
        except Exception:
            pass
        if win is not None and win.winfo_exists():
            win.destroy()

    def _restart_after_update(self, job):
        """Reabre el programa ya actualizado y cierra esta
        ventana. Conserva los PDFs abiertos con ruta."""
        import subprocess
        rutas = [t.get("path") for t in self.tabs
                 if t.get("path") and os.path.exists(t["path"])]
        try:
            if job.get("staged_exe"):
                self._restart_exe_helper(
                    job["staged_exe"], rutas)
            elif sys.platform == "win32":
                # INICIAR.bat revisa librerias por si la
                # version nueva pide alguna mas.
                iniciar = os.path.join(_install_dir(),
                                       "INICIAR.bat")
                if os.path.exists(iniciar):
                    subprocess.Popen(
                        ["cmd", "/c", iniciar] + rutas,
                        cwd=_install_dir())
                else:
                    subprocess.Popen(
                        [sys.executable,
                         os.path.join(_install_dir(), "app.py")]
                        + rutas, cwd=_install_dir())
            else:
                subprocess.Popen(
                    [sys.executable,
                     os.path.join(_install_dir(), "app.py")]
                    + rutas, cwd=_install_dir())
        except Exception:
            _run_dialog(
                self, "CI GROUP",
                "La actualización quedó instalada. Cierra el "
                "programa y vuelve a abrirlo para usar la "
                "versión nueva.",
                buttons=[("Aceptar", "ok", True)],
                heading="Actualización instalada",
                kind="info", cancel_value="ok")
            return
        self.destroy()

    def _restart_exe_helper(self, staged_exe, rutas):
        """Ayudante .bat: espera a que este .exe cierre,
        pone el nuevo en su lugar y lo abre."""
        import subprocess
        import tempfile
        destino = os.path.abspath(sys.executable)
        args = " ".join(f'"{r}"' for r in rutas)
        fd, bat = tempfile.mkstemp(
            prefix="cigroup-actualizar-", suffix=".bat")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write("@echo off\r\n")
            f.write(":esperar\r\n")
            f.write(f'tasklist /FI "PID eq {os.getpid()}" '
                    f'| find "{os.getpid()}" >nul && '
                    f'(ping -n 2 127.0.0.1 >nul & '
                    f'goto esperar)\r\n')
            f.write(f'move /Y "{staged_exe}" '
                    f'"{destino}" >nul\r\n')
            f.write(f'start "" "{destino}" {args}\r\n')
            f.write('del "%~f0"\r\n')
        subprocess.Popen(
            ["cmd", "/c", bat],
            creationflags=getattr(subprocess,
                                  "CREATE_NO_WINDOW", 0))

    def _open_initial_files(self):
        files, self._initial_files = self._initial_files, []
        opened, failed = 0, []
        for path in files:
            if self.open_pdf_path(path, quiet=len(files) > 1):
                opened += 1
            else:
                failed.append(os.path.basename(str(path)))
        if len(files) > 1 and failed:
            messagebox.showwarning(
                APP_NAME,
                f"Se abrieron {opened} de {len(files)} PDFs.\n\n"
                f"No se pudieron abrir (dañados o con "
                f"contraseña):\n" +
                "\n".join(f"• {name}" for name in failed))

    def report_callback_exception(self, exc, val, tb):
        # Ningun clic debe tumbar el programa: aviso claro y sigue.
        try:
            self.set_status('⚠ Algo no salió en esa acción; el '
                            'documento sigue abierto. Prueba de nuevo.')
            messagebox.showerror(APP_NAME,
                'Algo no salió en esa acción, pero el programa '
                'sigue abierto y tu documento no se cerró.\n\n'
                f'Detalle: {val}')
        except Exception:
            pass

    def _apply_windows_window_icon(self):
        """Fija logo.ico como icono de la ventana con WM_SETICON
        (Windows), para que la barra de tareas muestre el logo
        de CI GROUP y no el icono generico de Python."""
        if sys.platform != "win32":
            return
        _ico = os.path.join(BASE_DIR, "logo.ico")
        try:
            import ctypes
            user32 = ctypes.windll.user32
            # Sin barra gris (overrideredirect), Windows puede
            # esconder la ventana de la barra de tareas y de
            # Alt+Tab: WS_EX_APPWINDOW la mantiene visible como
            # ventana normal de aplicacion, con nuestro icono.
            GWL_EXSTYLE = -20
            WS_EX_APPWINDOW = 0x00040000
            WS_EX_TOOLWINDOW = 0x00000080
            _hwnd = user32.GetParent(self.winfo_id()) \
                or self.winfo_id()
            _style = user32.GetWindowLongW(_hwnd, GWL_EXSTYLE)
            user32.SetWindowLongW(
                _hwnd, GWL_EXSTYLE,
                (_style | WS_EX_APPWINDOW) & ~WS_EX_TOOLWINDOW)
            if not os.path.exists(_ico):
                return
            IMAGE_ICON = 1
            LR_LOADFROMFILE = 0x00000010
            WM_SETICON = 0x0080
            ICON_SMALL = 0
            ICON_BIG = 1
            # El HWND de la ventana principal es el padre del
            # widget Tk; se fija en ambos por seguridad.
            hwnd = user32.GetParent(self.winfo_id()) or self.winfo_id()
            for size, which in ((32, ICON_BIG), (16, ICON_SMALL)):
                hicon = user32.LoadImageW(
                    None, _ico, IMAGE_ICON, size, size,
                    LR_LOADFROMFILE)
                if hicon:
                    user32.SendMessageW(hwnd, WM_SETICON, which, hicon)
                    user32.SendMessageW(self.winfo_id(), WM_SETICON,
                                        which, hicon)
        except Exception:
            pass

    # ---------- Ventana sin barra gris ----------
    def _on_alt_f4(self, _event=None):
        self.on_close()
        return "break"

    def _on_window_map(self, _event=None):
        # Al regresar de minimizada, reafirmar sin barra gris,
        # icono y estilo de barra de tareas.
        try:
            if not self.overrideredirect():
                self.overrideredirect(True)
        except Exception:
            pass
        self.after_idle(self._apply_windows_window_icon)

    def _work_area(self):
        """Area util de la pantalla (sin la barra de tareas de
        Windows) del monitor donde esta la ventana:
        (x, y, ancho, alto)."""
        if sys.platform == "win32":
            try:
                import ctypes
                from ctypes import wintypes

                class _RECT(ctypes.Structure):
                    _fields_ = [("left", wintypes.LONG),
                                ("top", wintypes.LONG),
                                ("right", wintypes.LONG),
                                ("bottom", wintypes.LONG)]

                class _MONITORINFO(ctypes.Structure):
                    _fields_ = [("cbSize", wintypes.DWORD),
                                ("rcMonitor", _RECT),
                                ("rcWork", _RECT),
                                ("dwFlags", wintypes.DWORD)]

                user32 = ctypes.windll.user32
                hwnd = user32.GetParent(self.winfo_id()) \
                    or self.winfo_id()
                mon = user32.MonitorFromWindow(hwnd, 2)
                info = _MONITORINFO()
                info.cbSize = ctypes.sizeof(_MONITORINFO)
                if mon and user32.GetMonitorInfoW(
                        mon, ctypes.byref(info)):
                    r = info.rcWork
                    return (r.left, r.top, r.right - r.left,
                            r.bottom - r.top)
            except Exception:
                pass
        return (0, 0, self.winfo_screenwidth(),
                self.winfo_screenheight())

    def _toggle_maximize(self, _event=None):
        """Maximizar a toda el area util (sin tapar la barra de
        tareas) o restaurar al tamano/posicion anteriores."""
        self._win_drag = None
        if self._win_maximized:
            if self._win_restore_geo:
                x, y, w, h = self._win_restore_geo
                self.geometry(f"{w}x{h}+{x}+{y}")
            self._win_maximized = False
        else:
            self._win_restore_geo = (
                self.winfo_x(), self.winfo_y(),
                self.winfo_width(), self.winfo_height())
            x, y, w, h = self._work_area()
            self.geometry(f"{w}x{h}+{x}+{y}")
            self._win_maximized = True
        if self._max_btn is not None:
            self._max_btn.config(
                text="❐" if self._win_maximized else "□")
        self._place_resize_grips()

    def _minimize_window(self):
        if sys.platform == "win32":
            try:
                import ctypes
                user32 = ctypes.windll.user32
                hwnd = user32.GetParent(self.winfo_id()) \
                    or self.winfo_id()
                user32.ShowWindow(hwnd, 6)  # SW_MINIMIZE
                return
            except Exception:
                pass
        try:
            self.iconify()
        except Exception:
            pass
        # En algunos escritorios una ventana sin barra de
        # titulo ignora iconify: se esconde y regresa con
        # deiconify / clic en su icono.
        self.after(90, self._minimize_fallback)

    def _minimize_fallback(self):
        try:
            if self.state() == "normal" and self.winfo_viewable():
                self.withdraw()
        except Exception:
            pass

    def _win_drag_start(self, event):
        self._win_drag = {
            "dx": event.x_root - self.winfo_x(),
            "dy": event.y_root - self.winfo_y(),
            "x0": event.x_root, "y0": event.y_root,
            "geo": (self.winfo_x(), self.winfo_y(),
                    self.winfo_width(), self.winfo_height()),
        }

    def _win_drag_motion(self, event):
        drag = self._win_drag
        if not drag:
            return
        if self._win_maximized:
            # Arrastrar una ventana maximizada la restaura bajo
            # el cursor, como en Windows, si el arrastre es claro.
            if abs(event.x_root - drag["x0"]) < 10 and \
                    abs(event.y_root - drag["y0"]) < 10:
                return
            _x, _y, ww, _h = self._work_area()
            ratio = (event.x_root - _x) / max(1, ww)
            self._toggle_maximize()
            rw = self.winfo_width()
            nx = int(event.x_root - ratio * rw)
            ny = max(self._work_area()[1],
                     event.y_root - drag["dy"])
            self.geometry(f"+{nx}+{ny}")
            drag["dx"] = event.x_root - nx
            drag["dy"] = event.y_root - ny
            return
        self.geometry(f"+{event.x_root - drag['dx']}"
                      f"+{event.y_root - drag['dy']}")

    def _win_drag_end(self, event=None):
        drag = self._win_drag
        self._win_drag = None
        if not drag or event is None or self._win_maximized:
            return
        # Ajuste tipo Windows al soltar pegado arriba:
        # maximiza. (Media pantalla a los lados no: el ancho
        # minimo de la app no cabe en media pantalla y la
        # cinta se cortaria.)
        wx, wy, ww, wh = self._work_area()
        if event.y_root <= wy + 3:
            self._win_restore_geo = drag["geo"]
            self.geometry(f"{ww}x{wh}+{wx}+{wy}")
        else:
            return
        self._win_maximized = True
        if self._max_btn is not None:
            self._max_btn.config(text="❐")
        self._place_resize_grips()

    # Bordes para redimensionar: tiritas de 5 px en los bordes
    # y 12 px en las esquinas, del color de fondo de cada zona
    # para que no se vean como marco tosco.
    _GRIP_CURSORS = {
        "n": ("size_ns", "sb_v_double_arrow", "top_side"),
        "s": ("size_ns", "sb_v_double_arrow", "bottom_side"),
        "e": ("size_we", "sb_h_double_arrow", "right_side"),
        "w": ("size_we", "sb_h_double_arrow", "left_side"),
        "ne": ("size_ne_sw", "top_right_corner"),
        "sw": ("size_ne_sw", "bottom_left_corner"),
        "nw": ("size_nw_se", "top_left_corner"),
        "se": ("size_nw_se", "bottom_right_corner"),
    }

    def _build_resize_grips(self):
        specs = (
            ("n", HEADER_BG), ("s", "#eaf2fa"),
            ("e", BG), ("w", BG),
            ("ne", HEADER_BG), ("nw", HEADER_BG),
            ("se", "#eaf2fa"), ("sw", "#eaf2fa"),
        )
        for direction, color in specs:
            grip = tk.Frame(self, bg=color, bd=0,
                            highlightthickness=0)
            for cursor in self._GRIP_CURSORS[direction]:
                try:
                    grip.config(cursor=cursor)
                    break
                except Exception:
                    continue
            grip.bind("<ButtonPress-1>",
                      lambda e, d=direction:
                      self._win_resize_start(e, d))
            grip.bind("<B1-Motion>", self._win_resize_motion)
            grip.bind("<ButtonRelease-1>",
                      lambda e: setattr(self, "_win_resize", None))
            if direction == "n":
                grip.bind("<Double-Button-1>",
                          lambda e: self._toggle_maximize())
            self._resize_grips.append((grip, direction))
        self._place_resize_grips()

    def _place_resize_grips(self):
        t, c = 5, 12  # grosor de borde / tamano de esquina
        places = {
            "n": dict(x=c, y=0, relwidth=1, width=-2 * c,
                      height=t),
            "s": dict(x=c, rely=1, y=-t, relwidth=1,
                      width=-2 * c, height=t),
            "e": dict(relx=1, x=-t, y=c, width=t,
                      relheight=1, height=-2 * c),
            "w": dict(x=0, y=c, width=t, relheight=1,
                      height=-2 * c),
            "ne": dict(relx=1, x=-c, y=0, width=c, height=c),
            "nw": dict(x=0, y=0, width=c, height=c),
            "se": dict(relx=1, x=-c, rely=1, y=-c,
                       width=c, height=c),
            "sw": dict(x=0, rely=1, y=-c, width=c, height=c),
        }
        for grip, direction in self._resize_grips:
            grip.place_forget()
            if not self._win_maximized:
                grip.place(**places[direction])
                grip.lift()

    def _win_resize_start(self, event, direction):
        if self._win_maximized:
            return
        self._win_resize = {
            "dir": direction,
            "x0": event.x_root, "y0": event.y_root,
            "x": self.winfo_x(), "y": self.winfo_y(),
            "w": self.winfo_width(), "h": self.winfo_height(),
        }

    def _win_resize_motion(self, event):
        r = self._win_resize
        if not r or self._win_maximized:
            return
        dx = event.x_root - r["x0"]
        dy = event.y_root - r["y0"]
        x, y, w, h = r["x"], r["y"], r["w"], r["h"]
        d = r["dir"]
        min_w, min_h = 1180, 660
        if "e" in d:
            w = max(min_w, w + dx)
        if "s" in d:
            h = max(min_h, h + dy)
        if "w" in d:
            nw = max(min_w, w - dx)
            x += w - nw
            w = nw
        if "n" in d:
            nh = max(min_h, h - dy)
            y += h - nh
            h = nh
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ---------- Logo ----------
    def _load_logo(self):
        self.logo_photo = None
        path = os.path.join(BASE_DIR, "logo.png")
        if not os.path.exists(path):
            return
        try:
            logo = Image.open(path).convert("RGBA")
            # Solo el simbolo CI, fondo transparente, sin las
            # palabras de abajo (Luis, 22/12/2026). En el
            # encabezado azul va en blanco, directo sobre el
            # azul, sin pastilla/cuadro blanco.
            white = Image.new("RGBA", logo.size, (255, 255, 255, 0))
            white.putalpha(logo.split()[3])
            w = max(1, int(white.width * 24 / white.height))
            self.logo_photo = ImageTk.PhotoImage(
                white.resize((w, 24), Image.LANCZOS))
            # Icono de ventana: simbolo blanco sobre azul suave
            icon = Image.new("RGBA", (128, 128), (0, 0, 0, 0))
            draw = ImageDraw.Draw(icon)
            draw.rounded_rectangle([2, 2, 126, 126], radius=22,
                                   fill=(43, 87, 154, 255))
            lw = 104
            lh = max(1, int(logo.height * lw / logo.width))
            if lh > 104:
                lh = 104
                lw = max(1, int(logo.width * lh / logo.height))
            small = white.resize((lw, lh), Image.LANCZOS)
            icon.alpha_composite(small, ((128 - lw) // 2, (128 - lh) // 2))
            self.icon_photo = ImageTk.PhotoImage(icon)
            self.iconphoto(True, self.icon_photo)
        except Exception:
            self.logo_photo = None

    # ---------- Interfaz ----------
    def _big_button(self, parent, text, cmd):
        btn = tk.Button(
            parent, text=text, command=cmd, font=FONT_BIG,
            bg=BTN_BG, fg=TEXT, activebackground=BTN_HOVER,
            relief=tk.FLAT, bd=0, padx=9, pady=4, cursor="hand2",
            highlightthickness=1, highlightbackground=BORDER)
        btn.bind("<Enter>", lambda e: btn.config(bg=BTN_HOVER))
        btn.bind("<Leave>", lambda e: btn.config(bg=BTN_BG))
        return btn

    def _icon(self, name, size=30, tone=None):
        key = (name, size, tone)
        if key not in self._icons:
            self._icons[key] = ImageTk.PhotoImage(
                _make_icon(name, size, tone))
        return self._icons[key]

    def _soft_button(self, parent, text, cmd, icon=None,
                     font=FONT, padx=9, pady=4):
        """Boton moderno: blanco, borde azul suave, hover azul."""
        kw = {}
        if icon:
            kw = dict(image=self._icon(icon, 18), compound=tk.LEFT)
        btn = tk.Button(
            parent, text=text, command=cmd, font=font,
            bg=BTN_BG, fg=TEXT, activebackground=BTN_HOVER,
            activeforeground=ACCENT_DARK, relief=tk.FLAT, bd=0,
            padx=padx, pady=pady, cursor="hand2",
            highlightthickness=1, highlightbackground=BORDER, **kw)
        btn.bind("<Enter>", lambda e, b=btn: b.config(
            bg=BTN_HOVER) if str(b.cget("state")) != "disabled"
            else None)
        btn.bind("<Leave>", lambda e, b=btn: b.config(bg=BTN_BG))
        return btn

    def _build_ui(self):
        # Estilo ttk azul suave (combobox de la barra de formato)
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TCombobox", fieldbackground="white",
                        background="#eaf2fb", bordercolor=BORDER,
                        arrowcolor=ACCENT, foreground=TEXT,
                        selectbackground=ACCENT_SOFT,
                        selectforeground=ACCENT_DARK)
        style.map("TCombobox",
                  fieldbackground=[("readonly", "white")],
                  selectbackground=[("readonly", "white")],
                  selectforeground=[("readonly", TEXT)])

        # Barra azul = barra de titulo de la ventana (sin la
        # barra gris de Windows): solo el simbolo CI en blanco
        # directo sobre el azul, "CI GROUP" y, a la derecha,
        # deshacer/rehacer, paneles y los controles de ventana
        # minimizar / maximizar / cerrar integrados.
        header = tk.Frame(self, bg=HEADER_BG)
        header.pack(side=tk.TOP, fill=tk.X)
        self.header = header
        _drag_widgets = [header]
        if self.logo_photo:
            _logo_lbl = tk.Label(header, image=self.logo_photo,
                                 bg=HEADER_BG, padx=0, pady=0)
            _logo_lbl.pack(side=tk.LEFT, padx=(10, 7), pady=3)
            _drag_widgets.append(_logo_lbl)
        _title_lbl = tk.Label(header, text="CI GROUP",
                              font=FONT_TITLE, bg=HEADER_BG,
                              fg="white")
        _title_lbl.pack(side=tk.LEFT, pady=3)
        _drag_widgets.append(_title_lbl)
        # Arrastrar la ventana desde la barra azul; doble clic
        # maximiza/restaura, como la barra de titulo normal.
        for _w in _drag_widgets:
            _w.bind("<ButtonPress-1>", self._win_drag_start)
            _w.bind("<B1-Motion>", self._win_drag_motion)
            _w.bind("<ButtonRelease-1>", self._win_drag_end)
            _w.bind("<Double-Button-1>",
                    lambda e: self._toggle_maximize())
        # Controles de ventana a la derecha del todo, estilo
        # Windows moderno y sutil: la X se pone roja al pasar
        # el raton. Se empacan primero a la derecha para que
        # los demas botones queden a su izquierda.
        _win_ctrls = tk.Frame(header, bg=HEADER_BG)
        _win_ctrls.pack(side=tk.RIGHT, fill=tk.Y)
        self._win_ctrls = _win_ctrls
        for _glyph, _cmd, _tip, _close in (
                ("—", self._minimize_window, "Minimizar", False),
                ("□", self._toggle_maximize, "Maximizar", False),
                ("✕", self.on_close, "Cerrar", True)):
            _b = tk.Button(
                _win_ctrls, text=_glyph, command=_cmd,
                font=("Segoe UI", 11), bg=HEADER_BG, fg="white",
                activebackground=("#e81123" if _close
                                  else "#4778bc"),
                activeforeground="white", relief=tk.FLAT, bd=0,
                padx=15, pady=4, cursor="hand2",
                highlightthickness=0, takefocus=0)
            _b.pack(side=tk.LEFT, fill=tk.Y)
            _hover = "#e81123" if _close else "#3a68ad"
            _b.bind("<Enter>",
                    lambda e, b=_b, h=_hover, t=_tip:
                    (b.config(bg=h), self.set_status(t)))
            _b.bind("<Leave>",
                    lambda e, b=_b: b.config(bg=HEADER_BG))
            if _glyph == "□":
                self._max_btn = _b
        # Botones para mostrar/ocultar paneles y modo amplio:
        # el PDF manda, las barras son lo de menos.
        for key, label, icon, cmd in (
                ("amplio", "Amplio", "fitpage", self.toggle_wide),
                ("buscar", "Buscar", "search",
                 lambda: self.toggle_search()),
                ("hojas", "Hojas", "pages",
                 lambda: self.toggle_thumbs())):
            btn = tk.Button(
                header, text=" " + label,
                image=self._icon(icon, 16, tone="white"),
                compound=tk.LEFT, command=cmd,
                font=("Segoe UI", 9, "bold"), bg="#3a68ad",
                fg="white", activebackground="#4778bc",
                activeforeground="white", relief=tk.FLAT, bd=0,
                padx=7, pady=2, cursor="hand2",
                highlightthickness=1, highlightbackground="#5b84b8")
            btn.pack(side=tk.RIGHT, padx=(2, 10 if key == "amplio"
                                         else 2), pady=3)
            self._panel_toggle_btns[key] = btn
        for attr, label, icon, cmd in (
                ("redo_btn", " Rehacer", "redo", self.redo),
                ("undo_btn", " Deshacer", "undo", self.undo)):
            btn = tk.Button(
                header, text=label, image=self._icon(icon, 16, tone="white"),
                compound=tk.LEFT, command=cmd,
                font=("Segoe UI", 9, "bold"),
                bg="#3a68ad", fg="white",
                activebackground="#4778bc", activeforeground="white",
                disabledforeground="#9db9d9", relief=tk.FLAT, bd=0,
                padx=7, pady=2, cursor="hand2",
                highlightthickness=1, highlightbackground="#5b84b8",
                state=tk.DISABLED)
            btn.pack(side=tk.RIGHT, padx=2, pady=3)
            setattr(self, attr, btn)
        self.bind_all("<Control-z>", self._on_ctrl_z)
        self.bind_all("<Control-y>", self._on_ctrl_y)
        self.bind_all("<Control-Shift-Z>", self._on_ctrl_y)
        self.bind_all("<Control-s>", self._on_ctrl_s)
        self.bind_all("<Control-S>", self._on_ctrl_s)
        self.bind_all("<Control-c>", self._on_ctrl_c)
        self.bind_all("<Control-C>", self._on_ctrl_c)
        self.bind_all("<Control-v>", self._on_ctrl_v)
        self.bind_all("<Control-x>", self._on_ctrl_x)
        self.bind_all("<Control-X>", self._on_ctrl_x)
        self.bind_all("<Control-V>", self._on_ctrl_v)
        self.bind_all("<Control-d>", self._on_ctrl_d)
        self.bind_all("<Control-D>", self._on_ctrl_d)
        self.bind_all("<Delete>", self._on_delete_key)
        self.bind_all("<Control-plus>", lambda e: self.set_zoom(0.25))
        self.bind_all("<Control-equal>", lambda e: self.set_zoom(0.25))
        self.bind_all("<Control-minus>", lambda e: self.set_zoom(-0.25))
        self.bind_all("<Control-0>", lambda e: self.zoom_fit_page())
        self.bind_all("<F11>", lambda e: self.toggle_wide())
        # Al cerrar con la X, avisar si hay cambios sin guardar
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        # Barra tipo cinta (ribbon) con pestanas y grupos
        self._build_ribbon()

        # Barra de formato tipo Word, siempre visible bajo la cinta
        self._build_format_bar()

        # Barra de PESTANAS de PDFs abiertos (nombre, X, +)
        self.tabs_bar = tk.Frame(self, bg=TAB_BG, height=32)
        self.tabs_bar.pack_propagate(False)
        self.tabs_bar.pack(side=tk.TOP, fill=tk.X, padx=2, pady=(2, 0))

        # Aviso de PDF escaneado con boton OCR (se muestra solo
        # cuando el documento activo no tiene texto). FLOTA sobre
        # la hoja (place), no empuja el cuerpo: si se empacara,
        # todo se desacomodaria al cambiar entre un PDF escaneado
        # y uno normal.
        self.ocr_banner = tk.Frame(self, bg="#fff4d6",
                                   highlightthickness=1,
                                   highlightbackground="#e0b84f")
        tk.Button(self.ocr_banner, text="No, gracias",
                  command=self._hide_ocr_banner, font=FONT_SMALL,
                  bg=BTN_BG, fg=TEXT, relief=tk.FLAT, bd=0,
                  padx=8, pady=2, cursor="hand2",
                  highlightthickness=1,
                  highlightbackground=BORDER).pack(
                      side=tk.RIGHT, padx=(4, 6), pady=4)
        tk.Button(self.ocr_banner, text=" Sí, reconocer texto (OCR)",
                  image=self._icon("search", 18), compound=tk.LEFT,
                  command=self.run_ocr, font=FONT, bg=ACCENT,
                  fg="white", activebackground=ACCENT_DARK,
                  activeforeground="white",
                  relief=tk.FLAT, bd=0, padx=8, pady=2,
                  cursor="hand2").pack(side=tk.RIGHT, padx=4, pady=4)
        self.ocr_banner_label = tk.Label(
                 self.ocr_banner, width=1, anchor=tk.W, justify=tk.LEFT,
                 text="Este PDF es escaneado y no tiene texto. "
                      "¿Reconocerlo con OCR para poder buscar?",
                 font=FONT_BIG, bg="#fff4d6", fg=TEXT)
        self.ocr_banner_label.pack(side=tk.LEFT, fill=tk.X,
                                   expand=True, padx=8, pady=2)

        # Cuerpo en 3 columnas con divisores ARRASTRABLES
        body = tk.PanedWindow(self, orient=tk.HORIZONTAL, bg=BG,
                              sashwidth=5, sashrelief=tk.FLAT,
                              bd=0, opaqueresize=True)
        body.pack(fill=tk.BOTH, expand=True, padx=2, pady=(0, 2))
        self.body_panes = body
        self.thumbs_panel = self._build_thumbs_panel(body)
        self.viewer_panel = self._build_viewer(body)
        self.search_panel = self._build_search_panel(body)
        # Por defecto: miniaturas angostas + PDF amplio. El
        # buscador nace oculto y se abre cuando se necesita.
        body.add(self.thumbs_panel, minsize=128, width=148,
                 stretch="never")
        body.add(self.viewer_panel, minsize=380, stretch="always")

        # Barra de estado tipo Word: mensaje a la izquierda;
        # a la derecha hoja, guardado y ZOOM con deslizador,
        # porcentaje editable y ajustar a hoja/ancho.
        status_bar = tk.Frame(self, bg="#eaf2fa",
                              highlightthickness=1,
                              highlightbackground=BORDER)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        # Controles de la derecha en su propio marco empacado
        # PRIMERO a la derecha, y el mensaje con width=1: asi un
        # mensaje largo se recorta solo y NUNCA empuja ni borra
        # el zoom, la hoja y demas controles (se desacomodaba
        # todo con mensajes largos o ventana chica).
        controls = tk.Frame(status_bar, bg="#eaf2fa")
        controls.pack(side=tk.RIGHT)
        tk.Label(controls, text="v" + APP_VERSION,
                 font=FONT_SMALL, bg="#eaf2fa", fg=ACCENT,
                 padx=6, pady=1).pack(side=tk.LEFT)
        self.status = tk.Label(
            status_bar, text="Para empezar, pulsa «Abrir PDF».",
            font=FONT_SMALL, bg="#eaf2fa", fg=TEXT, anchor=tk.W,
            width=1, padx=8, pady=1)
        self.status.pack(side=tk.LEFT, fill=tk.X, expand=True)
        # Navegacion de hojas aqui abajo (antes ocupaba una fila
        # completa encima del PDF).
        for icon, cmd, tip in (
                ("prev", self.prev_page, "Hoja anterior"),
                ("next", self.next_page, "Hoja siguiente")):
            b = tk.Button(controls, image=self._icon(icon, 16),
                          command=cmd, bg="#eaf2fa", relief=tk.FLAT,
                          bd=0, padx=3, pady=1, cursor="hand2",
                          activebackground=BTN_HOVER)
            b.pack(side=tk.LEFT, padx=1, pady=1)
            b.bind("<Enter>", lambda e, t=tip: self.set_status(t))
            if icon == "prev":
                self.page_label = tk.Label(
                    controls, text="Sin documento", width=15,
                    font=("Segoe UI", 9, "bold"), bg="#eaf2fa",
                    fg=ACCENT_DARK, padx=4, pady=1)
                self.page_label.pack(side=tk.LEFT)
        self.page_status = self.page_label
        self.dirty_label = tk.Label(
            controls, text="", width=21, font=FONT_SMALL,
            bg="#eaf2fa", fg=ACCENT, anchor=tk.W, padx=4, pady=1)
        self.dirty_label.pack(side=tk.LEFT)
        self.wide_btn = tk.Button(
            controls, text=" Amplio (F11)", width=158,
            image=self._icon("fitpage", 16), compound=tk.LEFT,
            command=self.toggle_wide, font=("Segoe UI", 9, "bold"),
            bg="#eaf2fa", fg=ACCENT_DARK, relief=tk.FLAT, bd=0,
            padx=6, pady=1, cursor="hand2",
            activebackground=BTN_HOVER)
        self.wide_btn.pack(side=tk.LEFT, padx=2, pady=1)
        tk.Frame(controls, bg=BORDER, width=1).pack(
            side=tk.LEFT, fill=tk.Y, pady=4, padx=4)
        # Ajustar a hoja / al ancho
        for icon, cmd, tip in (
                ("fitpage", self.zoom_fit_page, "Ajustar a la hoja"),
                ("fitwidth", self.zoom_fit_width, "Ajustar al ancho")):
            b = tk.Button(controls, image=self._icon(icon, 16),
                          command=cmd, bg="#eaf2fa", relief=tk.FLAT,
                          bd=0, padx=3, pady=1, cursor="hand2",
                          activebackground=BTN_HOVER)
            b.pack(side=tk.LEFT, padx=1, pady=1)
            b.bind("<Enter>", lambda e, t=tip: self.set_status(t))
        tk.Button(controls, text="−", font=("Segoe UI", 13),
                  command=lambda: self.set_zoom(-0.25),
                  bg="#eaf2fa", fg=ACCENT_DARK, relief=tk.FLAT, bd=0,
                  padx=5, pady=0, cursor="hand2",
                  activebackground=BTN_HOVER).pack(side=tk.LEFT, pady=1)
        self.zoom_slider = ZoomSlider(controls,
                                      command=self._zoom_slider_changed,
                                      width=130)
        self.zoom_slider.pack(side=tk.LEFT, padx=2, pady=1)
        tk.Button(controls, text="+", font=("Segoe UI", 13),
                  command=lambda: self.set_zoom(0.25),
                  bg="#eaf2fa", fg=ACCENT_DARK, relief=tk.FLAT, bd=0,
                  padx=5, pady=0, cursor="hand2",
                  activebackground=BTN_HOVER).pack(side=tk.LEFT, pady=1)
        self.zoom_entry = tk.Entry(
            controls, textvariable=self.zoom_var, width=6,
            font=FONT_SMALL, justify=tk.CENTER, relief=tk.SOLID, bd=1,
            highlightthickness=1, highlightbackground=BORDER,
            highlightcolor=ACCENT)
        self.zoom_entry.pack(side=tk.LEFT, padx=(2, 8), pady=2,
                             ipady=1)
        self.zoom_entry.bind("<Return>",
                             lambda e: self._zoom_entry_apply())
        self.zoom_entry.bind("<KP_Enter>",
                             lambda e: self._zoom_entry_apply())
        self.zoom_entry.bind("<FocusOut>",
                             lambda e: self._refresh_zoom_ui())
        self._refresh_zoom_ui()
        self._refresh_panel_toggles()

    # ---------- Paneles colapsables y modo amplio ----------
    def _relayout_panes(self):
        """Reacomoda los paneles visibles en orden: miniaturas,
        PDF, buscador. Conserva anchos que el usuario arrastro."""
        body = self.body_panes
        # Recordar el ancho arrastrado ANTES de olvidar los
        # paneles; si no, al ocultar y volver a mostrar un panel
        # regresaba a su ancho de fabrica y todo se movia.
        panes_now = [str(x) for x in body.panes()]
        if str(self.thumbs_panel) in panes_now and \
                self.thumbs_panel.winfo_width() > 40:
            self._thumbs_w = self.thumbs_panel.winfo_width()
        if str(self.search_panel) in panes_now and \
                self.search_panel.winfo_width() > 40:
            self._search_w = self.search_panel.winfo_width()
        for pane in list(body.panes()):
            body.forget(pane)
        if self._thumbs_visible and not self._wide:
            body.add(self.thumbs_panel, minsize=128,
                     width=max(self._thumbs_w, 128),
                     stretch="never")
        body.add(self.viewer_panel, minsize=380, stretch="always")
        if self._search_visible and not self._wide:
            body.add(self.search_panel, minsize=260,
                     width=max(self._search_w, 260),
                     stretch="never")
        self._refresh_panel_toggles()
        self.after_idle(self._draw_thumbnails)

    def _refresh_panel_toggles(self):
        state = {"hojas": self._thumbs_visible and not self._wide,
                 "buscar": self._search_visible and not self._wide,
                 "amplio": self._wide}
        for key, btn in getattr(self, "_panel_toggle_btns",
                                {}).items():
            on = state.get(key, False)
            btn.config(bg="#4778bc" if on else "#3a68ad",
                       fg="white" if on else "#cfe0f2")
        if getattr(self, "wide_btn", None) is not None:
            self.wide_btn.config(
                text=" Salir de amplio (F11)" if self._wide
                else " Amplio (F11)")

    def toggle_thumbs(self, show=None):
        self._thumbs_visible = (not self._thumbs_visible
                                if show is None else bool(show))
        if self._wide:
            self._pre_wide_panels = (self._thumbs_visible,
                                     self._search_visible)
            self.toggle_wide(False)
            return
        self._relayout_panes()
        self.set_status("Miniaturas " +
                        ("visibles." if self._thumbs_visible
                         else "ocultas: el PDF se ve mas amplio."))

    def toggle_search(self, show=None):
        self._search_visible = (not self._search_visible
                                if show is None else bool(show))
        if self._wide:
            self._pre_wide_panels = (self._thumbs_visible,
                                     self._search_visible)
            self.toggle_wide(False)
            return
        self._relayout_panes()
        if self._search_visible:
            self.search_entry.focus_set()
            self.search_entry.select_range(0, tk.END)

    def toggle_wide(self, on=None):
        """Modo amplio: el PDF a casi toda la ventana, sin
        cinta ni paneles. La barra azul se queda porque es la
        barra de titulo (arrastrar, minimizar, cerrar). Se
        regresa con F11, Esc o el boton de la barra de estado
        (el zoom se queda abajo)."""
        on = (not self._wide) if on is None else bool(on)
        if on == self._wide:
            return
        self._wide = on
        if on:
            self._pre_wide_panels = (self._thumbs_visible,
                                     self._search_visible)
            self._pre_wide_zoom = self.zoom
            for w in (self.ribbon_wrap,
                      self.format_bar, self.tabs_bar):
                w.pack_forget()
            if self.ocr_banner is not None:
                self.ocr_banner.place_forget()
                self.ocr_banner.pack_forget()
            self.body_panes.pack_configure(padx=0, pady=0)
            self._relayout_panes()
            self.set_status("Modo amplio: F11 o Esc para regresar "
                            "a las barras.")
            if self.doc:
                # Esperar a que el area nueva tenga su tamano
                # real; si no, el ajuste sale con el tamano viejo
                # y la hoja se ve chica en una esquina.
                self.after(90, lambda: self._wide and
                           self.zoom_fit_page())
        else:
            self._thumbs_visible, self._search_visible = \
                self._pre_wide_panels
            for w, kw in ((self.ribbon_wrap,
                           dict(padx=2, pady=(2, 0))),
                          (self.format_bar,
                           dict(padx=2, pady=(0, 2))),
                          (self.tabs_bar,
                           dict(padx=2, pady=(2, 0)))):
                w.pack(side=tk.TOP, fill=tk.X,
                       before=self.body_panes, **kw)
            self.body_panes.pack_configure(padx=2, pady=(0, 2))
            self._relayout_panes()
            self._update_ocr_banner()
            # El zoom regresa al que tenia antes del modo amplio:
            # salir de amplio no debe dejar la hoja en otro tamano.
            if self._pre_wide_zoom is not None and self.doc:
                self.after_idle(
                    lambda z=self._pre_wide_zoom:
                    not self._wide and self.set_zoom_to(z))
            self._pre_wide_zoom = None
            self.set_status("Barras y paneles de vuelta.")

    # ---------- Barra tipo cinta (ribbon) ----------
    # Etiquetas cortas de la cinta compacta (el nombre completo
    # se ve en la barra de estado al pasar el raton).
    _RIBBON_SHORT = {
        "Guardar como": "Guardar como",
        "Selección de texto": "Selección",
        "Editar texto": "Editar",
        "Copiar formato": "Copiar formato",
        "Seleccionar región": "Región",
        "Copiar región": "Copiar",
        "Pegar región": "Pegar",
        "Cortar región": "Cortar",
        "Eliminar región": "Eliminar",
        "Añadir texto": "Texto",
        "Añadir imagen": "Imagen",
        "Pegar imagen/texto": "Pegar",
        "Firmar documento": "Firmar",
        "Ajustar a la hoja": "A la hoja",
        "Ajustar al ancho": "Al ancho",
        "Página anterior": "Anterior",
        "Página siguiente": "Siguiente",
        "Insertar páginas de otro PDF": "Insertar",
        "Hoja en blanco": "En blanco",
        "Otro PDF al final": "Al final",
        "Eliminar hoja": "Eliminar",
        "Extraer hoja": "Extraer",
        "Girar hoja": "Girar",
        "Mover hojas": "Mover",
        "Copiar hoja completa": "Copiar hoja",
        "Pegar hoja": "Pegar hoja",
        "Pegar en PDF nuevo": "PDF nuevo",
        "Copiar hoja como imagen": "Como imagen",
        "Mover figura": "Mover",
        "Borrar figura": "Borrar",
        "Resaltado de texto": "Resaltado",
        "Nota / comentario": "Nota",
        "Añadir enlace": "Enlace",
        "OCR escaneado": "OCR",
        "Proteger con contraseña": "Contraseña",
    }

    def _ribbon_button(self, parent, icon, label, cmd, tool=None,
                       big=True):
        """Boton compacto de una fila: icono chico + texto corto
        a la derecha, como la referencia. Nada de botones
        enormes: la cinta mide una sola fila baja."""
        full = label.replace("\n", " ")
        short = self._RIBBON_SHORT.get(full, full)
        btn = tk.Button(
            parent, text=(" " + short) if short else "",
            command=cmd, image=self._icon(icon, 18),
            compound=tk.LEFT, font=("Segoe UI", 9),
            bg=BTN_BG, fg=TEXT, activebackground=BTN_HOVER,
            activeforeground=ACCENT_DARK, relief=tk.FLAT, bd=0,
            cursor="hand2", highlightthickness=1,
            highlightbackground="white", padx=5, pady=3)
        btn.pack(side=tk.LEFT, padx=1, pady=3)
        btn._icon_name = icon
        btn._label = label
        btn._full = full
        btn._short = short
        btn._big = big
        btn._tool = tool
        self._ribbon_all.append(btn)
        btn.bind("<Enter>", lambda e, b=btn:
                 (self._ribbon_hover(b, True),
                  self.set_status(b._full)))
        btn.bind("<Leave>", lambda e, b=btn:
                 self._ribbon_hover(b, False))
        if tool:
            self.tool_buttons[tool] = btn
        return btn

    def _ribbon_group(self, parent, title):
        # Sin etiqueta de grupo ocupando alto: solo un separador
        # vertical suave entre grupos.
        outer = tk.Frame(parent, bg=PANEL_BG)
        outer.pack(side=tk.LEFT, fill=tk.Y, padx=2, pady=1)
        tk.Frame(parent, bg=BORDER, width=1).pack(
            side=tk.LEFT, fill=tk.Y, pady=5)
        return outer

    def _ribbon_hover(self, btn, entering):
        active = getattr(btn, "_tool", None) is not None and \
            btn._tool == self.tool
        if entering:
            btn.config(bg=ACCENT_SOFT if active else BTN_HOVER,
                       highlightbackground=BORDER)
        else:
            btn.config(bg=ACCENT_SOFT if active else BTN_BG,
                       highlightbackground=ACCENT if active
                       else "white")

    def _ribbon_stack(self, parent, items):
        """Botones secundarios en la misma fila compacta."""
        for item in items:
            icon, label, cmd = item[0], item[1], item[2]
            tool = item[3] if len(item) > 3 else None
            self._ribbon_button(parent, icon, label, cmd, tool,
                                big=False)
        return parent

    def _on_root_configure(self, event=None):
        # Solo el cambio de tamano de la VENTANA (no de hijos).
        if event is not None and event.widget is not self:
            return
        self._fit_ribbon()
        # Las pestanas de PDFs se re-truncan al nuevo ancho para
        # que nunca se salgan ni desaparezca el boton +.
        width = self.winfo_width()
        if self.tabs and abs(width - self._tabs_bar_w) > 24:
            self._tabs_bar_w = width
            self.after_idle(self._rebuild_tabs_bar)

    def _fit_ribbon(self, _event=None):
        """Si la ventana se achica y la cinta no cabe, los
        botones se achican (icono 15, letra 8, menos relleno)
        en vez de cortarse a la derecha."""
        if self._fitting_ribbon or not self._ribbon_all:
            return
        width = self.winfo_width()
        if width < 50:
            return
        if not self._ribbon_normal_w:
            self.update_idletasks()
            self._ribbon_normal_w = max(
                page.winfo_reqwidth()
                for page in self.ribbon_pages.values()) + 12
        want_compact = width < self._ribbon_normal_w
        if want_compact == self._ribbon_compact:
            return
        self._fitting_ribbon = True
        try:
            self._ribbon_compact = want_compact
            for btn in self._ribbon_all:
                if want_compact:
                    btn.config(image=self._icon(btn._icon_name, 15),
                               font=("Segoe UI", 8), padx=3, pady=3)
                else:
                    btn.config(image=self._icon(btn._icon_name, 18),
                               font=("Segoe UI", 9), padx=5, pady=3)
        finally:
            self._fitting_ribbon = False

    def _build_ribbon(self):
        self.tool_buttons = {}
        self._ribbon_all = []
        wrap = tk.Frame(self, bg=PANEL_BG, highlightthickness=1,
                        highlightbackground=BORDER)
        wrap.pack(side=tk.TOP, fill=tk.X, padx=2, pady=(2, 0))
        self.ribbon_wrap = wrap

        # Pestanas tipo Word: activa blanca con texto azul,
        # inactivas sobre azul muy suave
        tabs_row = tk.Frame(wrap, bg="#eef4fa")
        tabs_row.pack(side=tk.TOP, fill=tk.X)
        self.ribbon_tabs = {}
        self.ribbon_pages = {}
        tab_defs = ["Archivo", "Inicio", "Vista", "Páginas",
                    "Figuras", "Comentario", "Convertir"]
        for name in tab_defs:
            btn = tk.Button(
                tabs_row, text=name, font=("Segoe UI", 9, "bold"),
                relief=tk.FLAT, bd=0, padx=11, pady=2,
                cursor="hand2",
                activebackground=ACCENT_SOFT,
                activeforeground=ACCENT_DARK,
                command=lambda n=name: self.show_ribbon_tab(n))
            btn.pack(side=tk.LEFT, padx=1)
            btn.bind("<Enter>", lambda e, b=btn, n=name:
                     b.config(bg=ACCENT_SOFT)
                     if getattr(self, "_ribbon_tab", None) != n
                     else None)
            btn.bind("<Leave>", lambda e, b=btn, n=name:
                     b.config(bg="#eef4fa")
                     if getattr(self, "_ribbon_tab", None) != n
                     else None)
            self.ribbon_tabs[name] = btn
            page = tk.Frame(wrap, bg=PANEL_BG)
            self.ribbon_pages[name] = page

        # --- Archivo ---
        g = self._ribbon_group(self.ribbon_pages["Archivo"], "Documento")
        self._ribbon_button(g, "open", "Abrir PDF", self.open_pdf)
        self._ribbon_button(g, "save", "Guardar", self.save)
        self._ribbon_button(g, "saveas", "Guardar\ncomo", self.save_as)
        self._ribbon_stack(g, [
            ("lock", "Proteger con contraseña", self.protect_pdf),
            ("search", "Buscar actualización",
             lambda: self._check_for_update(manual=True)),
            ("exit", "Salir", self.on_close),
        ])

        # --- Inicio / Herramientas ---
        g = self._ribbon_group(self.ribbon_pages["Inicio"],
                               "Herramientas")
        self._ribbon_button(g, "hand", "Mano",
                            lambda: self.set_tool("mano"), "mano")
        self._ribbon_button(g, "select", "Selección\nde texto",
                            lambda: self.set_tool("seleccion"),
                            "seleccion")
        self._ribbon_button(g, "edit", "Editar\ntexto",
                            lambda: self.set_tool("editar"), "editar")
        self._ribbon_button(g, "brush", "Copiar\nformato",
                            self._activate_brush, "copiar_formato")
        self._ribbon_button(g, "search", "Buscar",
                            lambda: self.set_tool("buscar"), "buscar")
        self._ribbon_button(g, "region", "Seleccionar\nregión",
                            lambda: self.set_tool("region"), "region")
        g = self._ribbon_group(self.ribbon_pages["Inicio"], "Región")
        self._ribbon_stack(g, [
            ("copy", "Copiar región", self.copy_region),
            ("paste", "Pegar región", lambda: self.paste_region()),
        ])
        self._ribbon_stack(g, [
            ("cut", "Cortar región", self.cut_region),
            ("trash", "Eliminar región", self.delete_region_content),
        ])
        g = self._ribbon_group(self.ribbon_pages["Inicio"], "Añadir")
        self._ribbon_button(g, "text", "Añadir\ntexto",
                            lambda: self.set_tool("anadir_texto"),
                            "anadir_texto")
        self._ribbon_button(g, "image", "Añadir\nimagen",
                            lambda: self.set_tool("anadir_imagen"),
                            "anadir_imagen")
        self._ribbon_button(g, "paste", "Pegar\nimagen/texto",
                            lambda: self.paste_clipboard())
        self._ribbon_button(g, "sign", "Firmar\ndocumento",
                            lambda: self.set_tool("firmar"), "firmar")

        # --- Vista ---
        g = self._ribbon_group(self.ribbon_pages["Vista"], "Zoom")
        self._ribbon_button(g, "plus", "Acercar",
                            lambda: self.set_zoom(0.25))
        self._ribbon_button(g, "minus", "Alejar",
                            lambda: self.set_zoom(-0.25))
        self._ribbon_button(g, "fitpage", "Ajustar\na la hoja",
                            self.zoom_fit_page)
        self._ribbon_button(g, "fitwidth", "Ajustar\nal ancho",
                            self.zoom_fit_width)
        g = self._ribbon_group(self.ribbon_pages["Vista"], "Páginas")
        self._ribbon_button(g, "prev", "Página\nanterior",
                            self.prev_page)
        self._ribbon_button(g, "next", "Página\nsiguiente",
                            self.next_page)

        # --- Páginas / Organizar hojas ---
        g = self._ribbon_group(self.ribbon_pages["Páginas"],
                               "Agregar hojas")
        self._ribbon_button(g, "insert", "Insertar páginas\nde otro PDF",
                            self.insert_pdf_dialog)
        self._ribbon_button(g, "blank", "Hoja\nen blanco",
                            self.insert_blank_dialog)
        self._ribbon_button(g, "append", "Otro PDF\nal final",
                            self.append_pdf_dialog)
        g = self._ribbon_group(self.ribbon_pages["Páginas"], "Esta hoja")
        self._ribbon_button(g, "trash", "Eliminar\nhoja",
                            self.delete_current_page)
        self._ribbon_button(g, "extract", "Extraer\nhoja",
                            self.extract_current_page)
        self._ribbon_button(g, "rotate", "Girar\nhoja",
                            self.rotate_current_page)
        g = self._ribbon_group(self.ribbon_pages["Páginas"], "Orden")
        self._ribbon_button(g, "move", "Mover\nhojas",
                            self._hint_move_pages)
        g = self._ribbon_group(self.ribbon_pages["Páginas"],
                               "Copiar hoja completa")
        self._ribbon_stack(g, [
            ("copy", "Copiar hoja completa",
             lambda: self.copy_page()),
            ("paste", "Pegar hoja", lambda: self.paste_page()),
        ])
        self._ribbon_stack(g, [
            ("newdoc", "Pegar en PDF nuevo",
             self.paste_page_new_pdf),
            ("image", "Copiar hoja como imagen",
             lambda: self.copy_page_as_image()),
        ])

        # --- Figuras tipo Word ---
        g = self._ribbon_group(self.ribbon_pages["Figuras"], "Figuras")
        for tid, (_icon, name) in SHAPE_TOOLS.items():
            btn = self._ribbon_button(
                g, "fig_" + tid[4:], name,
                lambda t=tid: self.set_tool(t), tid, big=False)
            btn.config(text="", padx=4)  # solo icono, nombre abajo
            btn._short = ""
        g = self._ribbon_group(self.ribbon_pages["Figuras"],
                               "Mover / borrar")
        self._ribbon_button(g, "move", "Mover\nfigura",
                            lambda: self.set_tool("figura_sel"),
                            "figura_sel")
        self._ribbon_button(g, "trash", "Borrar\nfigura",
                            self.delete_selected_shape)
        g = self._ribbon_group(self.ribbon_pages["Figuras"],
                               "Estilo de la figura")
        self._build_shape_style(g)

        # --- Comentario ---
        g = self._ribbon_group(self.ribbon_pages["Comentario"],
                               "Marcar texto")
        self._ribbon_button(g, "highlight", "Resaltado\nde texto",
                            lambda: self.set_tool("resaltado"),
                            "resaltado")
        self._ribbon_button(g, "underline", "Subrayado",
                            lambda: self.set_tool("subrayado"),
                            "subrayado")
        g = self._ribbon_group(self.ribbon_pages["Comentario"],
                               "Notas y sello")
        self._ribbon_button(g, "note", "Nota /\ncomentario",
                            lambda: self.set_tool("nota"), "nota")
        self._ribbon_button(g, "stamp", "Sello",
                            lambda: self.set_tool("sello"), "sello")
        self._ribbon_button(g, "link", "Añadir\nenlace",
                            lambda: self.set_tool("enlace"), "enlace")

        # --- Convertir ---
        g = self._ribbon_group(self.ribbon_pages["Convertir"],
                               "Convertir")
        self._ribbon_button(g, "word", "A Word", self.to_word)
        self._ribbon_button(g, "excel", "A Excel", self.to_excel)
        self._ribbon_button(g, "ocr", "OCR\nescaneado", self.run_ocr)
        g = self._ribbon_group(self.ribbon_pages["Convertir"],
                               "Organizar")
        self._ribbon_button(g, "merge", "Unir PDFs", self.merge)
        self._ribbon_button(g, "split", "Partir", self.split)
        self._ribbon_button(g, "compress", "Comprimir", self.compress)

        # Alto FIJO de la cinta: todas las pestanas miden lo mismo
        # que la mas alta. Antes Figuras era mas alta que las
        # demas y al cambiar de pestana todo lo de abajo brincaba.
        self.update_idletasks()
        page_h = max(p.winfo_reqheight()
                     for p in self.ribbon_pages.values())
        for page in self.ribbon_pages.values():
            page.config(height=page_h)
            page.pack_propagate(False)
        self.show_ribbon_tab("Inicio")
        self.bind("<Configure>", self._on_root_configure)
        self.after_idle(self._fit_ribbon)

    def show_ribbon_tab(self, name):
        self._ribbon_tab = name
        for tab_name, page in self.ribbon_pages.items():
            if tab_name == name:
                page.pack(side=tk.TOP, fill=tk.X)
            else:
                page.pack_forget()
        for tab_name, btn in self.ribbon_tabs.items():
            if tab_name == name:
                btn.config(bg=PANEL_BG, fg=ACCENT_DARK)
            else:
                btn.config(bg="#eef4fa", fg=TEXT)

    # ---------- Figuras: estilo (borde / relleno / grosor) ----------
    def _build_shape_style(self, parent):
        # Borde / relleno+grosor en UNA sola fila compacta, como
        # las demas pestanas: la cinta no cambia de alto al
        # entrar a Figuras y nada de abajo se mueve.
        self.shape_width_btns = {}
        for row_i, (label, which) in enumerate(
                (("Borde:", "stroke"), ("Relleno:", "fill"))):
            row = tk.Frame(parent, bg=PANEL_BG)
            row.pack(side=tk.LEFT, anchor=tk.W,
                     padx=(10, 0) if which == "fill" else 0,
                     pady=5)
            tk.Label(row, text=label, font=("Segoe UI", 8), bg=PANEL_BG,
                     fg=MUTED, width=6, anchor=tk.W).pack(side=tk.LEFT)
            if which == "fill":
                self.shape_nofill_btn = tk.Button(
                    row, text="Sin relleno", font=("Segoe UI", 8),
                    relief=tk.FLAT, bd=0, padx=3, pady=0,
                    cursor="hand2", highlightthickness=1,
                    highlightbackground=BORDER,
                    command=lambda: self._set_shape_fill(None))
                self.shape_nofill_btn.pack(side=tk.LEFT, padx=1)
            for name, hexcolor, rgb in FORMAT_COLORS[:7]:
                tk.Button(
                    row, text=" ", width=1, bg=hexcolor,
                    activebackground=hexcolor, relief=tk.FLAT, bd=0,
                    padx=0, pady=0, cursor="hand2",
                    highlightthickness=1, highlightbackground=BORDER,
                    command=lambda r=rgb, w=which:
                        self._set_shape_color(w, r)).pack(
                            side=tk.LEFT, padx=1)
            tk.Button(
                row, text="Más…", font=("Segoe UI", 8), bg=BTN_BG, fg=TEXT,
                activebackground=BTN_HOVER, relief=tk.FLAT, bd=0,
                padx=3, pady=0, cursor="hand2", highlightthickness=1,
                highlightbackground=BORDER,
                command=lambda w=which:
                    self._choose_shape_color(w)).pack(
                        side=tk.LEFT, padx=2)
            ind = tk.Label(row, text="  ", relief=tk.SOLID, bd=1)
            ind.pack(side=tk.LEFT, padx=(4, 0))
            if which == "stroke":
                self.shape_stroke_ind = ind
            else:
                self.shape_fill_ind = ind
                # Grosor en la misma fila, para no hacer alta la cinta
                tk.Label(row, text="  Grosor:", font=("Segoe UI", 8),
                         bg=PANEL_BG, fg=TEXT).pack(side=tk.LEFT)
                for w in (1.0, 2.0, 3.0, 5.0):
                    btn = tk.Button(
                        row, text=f"{int(w)} pt", font=("Segoe UI", 8),
                        relief=tk.FLAT, bd=0, padx=3, pady=0,
                        cursor="hand2", highlightthickness=1,
                        highlightbackground=BORDER,
                        command=lambda v=w: self._set_shape_width(v))
                    btn.pack(side=tk.LEFT, padx=1)
                    self.shape_width_btns[w] = btn
        self._refresh_shape_style()

    def _refresh_shape_style(self):
        self.shape_stroke_ind.config(
            bg=self._rgb_to_hex(self.shape_stroke))
        self.shape_fill_ind.config(
            bg=self._rgb_to_hex(self.shape_fill)
            if self.shape_fill else PANEL_BG,
            text="✕" if self.shape_fill is None else "  ")
        self.shape_nofill_btn.config(
            bg=ACCENT_SOFT if self.shape_fill is None else BTN_BG,
            fg=ACCENT_DARK if self.shape_fill is None else TEXT)
        for w, btn in self.shape_width_btns.items():
            active = float(w) == float(self.shape_width)
            btn.config(bg=ACCENT_SOFT if active else BTN_BG,
                       fg=ACCENT_DARK if active else TEXT)

    def _apply_shape_style_to_selected(self):
        """Si hay figura seleccionada, el estilo nuevo se le aplica."""
        if self._loading_shape_style or not self.doc \
                or not self.selected_shape:
            return
        pageno, xref = self.selected_shape
        if pageno != self.pageno:
            return
        self.push_undo()
        if pdfcore.restyle_shape(self.doc, pageno, xref,
                                 stroke=self.shape_stroke,
                                 fill=self.shape_fill,
                                 width=self.shape_width):
            self.show_page()
            self._refresh_thumbnail(pageno)
            self.set_status("🎨 Estilo aplicado a la figura. "
                            "Guarda con «💾 Guardar».")
        else:
            self._rollback_push()

    def _set_shape_color(self, which, rgb):
        if which == "stroke":
            self.shape_stroke = tuple(rgb)
        else:
            self.shape_fill = tuple(rgb)
        self._refresh_shape_style()
        self._apply_shape_style_to_selected()

    def _set_shape_fill(self, rgb):
        self.shape_fill = rgb
        self._refresh_shape_style()
        self._apply_shape_style_to_selected()

    def _set_shape_width(self, width):
        self.shape_width = float(width)
        self._refresh_shape_style()
        self._apply_shape_style_to_selected()

    def _choose_shape_color(self, which):
        current = self.shape_stroke if which == "stroke" \
            else (self.shape_fill or (1.0, 1.0, 1.0))
        rgb255, _hex = colorchooser.askcolor(
            initialcolor=self._rgb_to_hex(current),
            title="Color de borde" if which == "stroke"
            else "Color de relleno", parent=self)
        if rgb255:
            self._set_shape_color(
                which, tuple(c / 255.0 for c in rgb255))

    def _load_shape_style(self, shape):
        self._loading_shape_style = True
        try:
            self.shape_stroke = tuple(shape["stroke"])
            self.shape_fill = tuple(shape["fill"]) \
                if shape["fill"] else None
            widths = [1.0, 2.0, 3.0, 5.0]
            self.shape_width = min(
                widths, key=lambda w: abs(w - shape["width"]))
            self._refresh_shape_style()
        finally:
            self._loading_shape_style = False

    # ---------- Barra de formato tipo Word ----------
    def _build_format_bar(self):
        bar = tk.Frame(self, bg="#f7fbff", highlightthickness=1,
                       highlightbackground=BORDER)
        bar.pack(side=tk.TOP, fill=tk.X, padx=2, pady=(0, 2))
        self.format_bar = bar

        # Tipo de letra: campo con la letra elegida en su propia
        # fuente + boton que abre la lista amplia tipo Word
        # (alfabetica, con buscador y vista previa de cada una).
        self._font_popup = None
        self._font_rows = []
        self._font_highlight = 0
        font_box = tk.Frame(bar, bg="#ffffff", relief=tk.SOLID,
                            bd=1, highlightthickness=0)
        font_box.pack(side=tk.LEFT, padx=(6, 2), pady=2)
        self.font_entry = tk.Entry(
            font_box, textvariable=self.fmt_family, width=17,
            font=FONT_SMALL, relief=tk.FLAT, bd=0, state="readonly",
            readonlybackground="#ffffff", fg=TEXT,
            cursor="hand2", takefocus=0)
        self.font_entry.pack(side=tk.LEFT, padx=(5, 0), pady=2)
        self.font_entry.bind(
            "<Button-1>", lambda e: self._open_font_picker())
        self.font_arrow = tk.Button(
            font_box, text="▾", font=("Segoe UI", 9), bg="#ffffff",
            fg=MUTED, activebackground=BTN_HOVER, relief=tk.FLAT,
            bd=0, padx=4, pady=1, cursor="hand2", takefocus=0,
            command=self._open_font_picker)
        self.font_arrow.pack(side=tk.LEFT, padx=(0, 2), pady=1)
        self._refresh_font_entry()

        # Tamano de letra (editable: se puede escribir otro numero)
        self.size_combo = ttk.Combobox(
            bar, textvariable=self.fmt_size, values=FORMAT_SIZES,
            width=5, font=FONT_SMALL)
        self.size_combo.pack(side=tk.LEFT, padx=2, pady=2)
        self.size_combo.bind("<<ComboboxSelected>>",
                             lambda e: self._on_format_changed())
        self.size_combo.bind("<Return>",
                             lambda e: self._on_format_changed())
        self.size_combo.bind("<KP_Enter>",
                             lambda e: self._on_format_changed())

        tk.Frame(bar, bg=BORDER, width=1).pack(
            side=tk.LEFT, fill=tk.Y, pady=3, padx=5)

        # Negrita / Cursiva / Subrayado
        self.fmt_buttons = {}
        for attr, label, style in (("bold", "B", "bold"),
                                   ("italic", "I", "italic"),
                                   ("underline", "U", "underline")):
            btn = tk.Button(
                bar, text=label, width=2,
                font=("Segoe UI", 11, style),
                bg=BTN_BG, fg=TEXT, activebackground=BTN_HOVER,
                relief=tk.FLAT, bd=0, padx=3, pady=0, cursor="hand2",
                highlightthickness=1, highlightbackground=BORDER,
                command=lambda a=attr: self._toggle_fmt(a))
            btn.pack(side=tk.LEFT, padx=1, pady=2)
            self.fmt_buttons[attr] = btn

        tk.Frame(bar, bg=BORDER, width=1).pack(
            side=tk.LEFT, fill=tk.Y, pady=3, padx=5)

        # Color de letra: paleta comun + elegir cualquier color
        tk.Label(bar, text="Color:", font=FONT_SMALL, bg="#f7fbff",
                 fg=MUTED).pack(side=tk.LEFT, padx=(0, 3), pady=2)
        for name, hexcolor, rgb in FORMAT_COLORS:
            btn = tk.Button(
                bar, text=" ", width=1, bg=hexcolor,
                activebackground=hexcolor, relief=tk.FLAT, bd=0,
                padx=2, pady=1, cursor="hand2",
                highlightthickness=1, highlightbackground=BORDER,
                command=lambda r=rgb: self._set_fmt_color(r))
            btn.pack(side=tk.LEFT, padx=1, pady=2)
        self.color_current = tk.Label(
            bar, text="  ", bg="#000000", relief=tk.SOLID, bd=1)
        self.color_current.pack(side=tk.LEFT, padx=(5, 2), pady=2)
        self._soft_button(bar, "Más…",
                          self._choose_fmt_color, font=FONT_SMALL,
                          padx=6, pady=1).pack(side=tk.LEFT, padx=2,
                                               pady=2)

        tk.Frame(bar, bg=BORDER, width=1).pack(
            side=tk.LEFT, fill=tk.Y, pady=3, padx=5)

        # Alineacion del texto que se escribe, con icono propio
        self.align_buttons = {}
        for align, label in (("left", "Izq."),
                             ("center", "Centro"),
                             ("right", "Der."),
                             ("justify", "Justif.")):
            btn = tk.Button(
                bar, text=" " + label,
                image=self._icon("align_" + align, 15),
                compound=tk.LEFT, font=("Segoe UI", 8), bg=BTN_BG,
                fg=TEXT, activebackground=BTN_HOVER, relief=tk.FLAT,
                bd=0, padx=4, pady=1, cursor="hand2",
                highlightthickness=1, highlightbackground=BORDER,
                command=lambda a=align: self._set_fmt_align(a))
            btn.pack(side=tk.LEFT, padx=1, pady=2)
            self.align_buttons[align] = btn
        self._refresh_format_buttons()

    # ---------- Selector de fuente tipo Word ----------
    def _refresh_font_entry(self):
        """El campo de la barra muestra el nombre con su letra."""
        if getattr(self, "font_entry", None) is None:
            return
        family = pdfcore.canonical_family(self.fmt_family.get())
        if self.fmt_family.get() != family:
            self.fmt_family.set(family)
        self.font_entry.config(font=(family, 10))

    def _open_font_picker(self):
        """Lista amplia de fuentes: alfabetica, con buscador y
        cada nombre en su propia letra (vista previa)."""
        if self._font_popup is not None:
            self._close_font_picker()
            return
        pop = tk.Toplevel(self)
        pop.overrideredirect(True)
        pop.configure(bg="#ffffff", highlightthickness=1,
                      highlightbackground=ACCENT)
        self._font_popup = pop
        # Buscador
        head = tk.Frame(pop, bg="#eaf2fa")
        head.pack(fill=tk.X)
        tk.Label(head, text="Buscar fuente:", font=FONT_SMALL,
                 bg="#eaf2fa", fg=MUTED).pack(side=tk.LEFT,
                                              padx=(8, 4), pady=5)
        self._font_search_var = tk.StringVar()
        search = tk.Entry(head, textvariable=self._font_search_var,
                          font=FONT, relief=tk.SOLID, bd=1,
                          width=22)
        search.pack(side=tk.LEFT, padx=(0, 8), pady=5)
        search.bind("<KeyRelease>",
                    lambda e: self._draw_font_rows())
        search.bind("<Down>", lambda e: self._font_move(1))
        search.bind("<Up>", lambda e: self._font_move(-1))
        search.bind("<Return>", lambda e: self._font_pick())
        search.bind("<KP_Enter>", lambda e: self._font_pick())
        search.bind("<Escape>", lambda e: self._close_font_picker())
        # Lista con scroll propio
        body = tk.Frame(pop, bg="#ffffff")
        body.pack(fill=tk.BOTH, expand=True)
        self._font_canvas = tk.Canvas(
            body, width=320, height=336, bg="#ffffff",
            highlightthickness=0, bd=0)
        scroll = CiScrollbar(body, orient=tk.VERTICAL,
                             command=self._font_canvas.yview)
        self._font_canvas.config(yscrollcommand=scroll.set)
        self._font_canvas.pack(side=tk.LEFT, fill=tk.BOTH,
                               expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self._font_canvas.bind("<Button-1>", self._font_click)
        self._font_canvas.bind("<Motion>", self._font_hover)
        self._font_canvas.bind(
            "<MouseWheel>",
            lambda e: self._font_canvas.yview_scroll(
                -1 if e.delta > 0 else 1, "units"))
        self._font_canvas.bind(
            "<Button-4>",
            lambda e: self._font_canvas.yview_scroll(-1, "units"))
        self._font_canvas.bind(
            "<Button-5>",
            lambda e: self._font_canvas.yview_scroll(1, "units"))
        pop.bind("<Escape>", lambda e: self._close_font_picker())
        # Posicion: bajo el campo de la barra, sin salirse
        self.update_idletasks()
        x = self.font_entry.winfo_rootx() - 6
        y = self.font_entry.winfo_rooty() + \
            self.font_entry.winfo_height() + 6
        pop.geometry("+%d+%d" % (x, y))
        self._draw_font_rows()
        # Llevar la vista a la fuente actual
        if self._font_rows:
            idx = min(self._font_highlight, len(self._font_rows) - 1)
            self._font_canvas.yview_moveto(
                max(0.0, (idx * 30 - 60) /
                    max(len(self._font_rows) * 30, 1)))
        pop.lift()
        search.focus_set()
        pop.grab_set()

    def _close_font_picker(self):
        pop = getattr(self, "_font_popup", None)
        self._font_popup = None
        if pop is not None:
            try:
                pop.grab_release()
            except Exception:
                pass
            pop.destroy()
        if self.edit_entry is not None:
            self.edit_entry.focus_set()

    def _draw_font_rows(self):
        """Dibuja las fuentes que coinciden con el buscador,
        cada nombre con su propia letra."""
        if self._font_popup is None:
            return
        query = self._font_search_var.get().strip().lower()
        rows = [f for f in FORMAT_FAMILIES
                if query in f.lower()]
        self._font_rows = rows
        current = pdfcore.canonical_family(self.fmt_family.get())
        self._font_highlight = rows.index(current) \
            if current in rows else 0
        canvas = self._font_canvas
        canvas.delete("all")
        row_h = 30
        for i, name in enumerate(rows):
            y0 = i * row_h
            if i == self._font_highlight:
                canvas.create_rectangle(
                    0, y0, 320, y0 + row_h, fill=ACCENT_SOFT,
                    outline="")
            marca = "✓ " if name == current else "   "
            canvas.create_text(
                10, y0 + row_h / 2, anchor=tk.W,
                text=marca + name, font=(name, 12), fill=TEXT)
            canvas.create_text(
                312, y0 + row_h / 2, anchor=tk.E,
                text="Aa", font=(name, 12), fill=MUTED)
        if not rows:
            canvas.create_text(
                160, 40, text="Ninguna fuente coincide",
                font=FONT, fill=MUTED)
        canvas.config(scrollregion=(0, 0, 320,
                                    max(len(rows) * row_h, 1)))

    def _font_row_at(self, event):
        y = self._font_canvas.canvasy(event.y)
        idx = int(y // 30)
        if 0 <= idx < len(self._font_rows):
            return idx
        return None

    def _font_hover(self, event):
        idx = self._font_row_at(event)
        if idx is not None and idx != self._font_highlight:
            self._font_highlight = idx
            self._draw_font_rows_keep()

    def _draw_font_rows_keep(self):
        """Redibuja sin perder el resaltado del raton/teclado."""
        keep = self._font_highlight
        self._draw_font_rows()
        self._font_highlight = keep
        canvas = self._font_canvas
        canvas.delete("hl")
        y0 = keep * 30
        canvas.create_rectangle(
            0, y0, 320, y0 + 30, fill=ACCENT_SOFT, outline="",
            tags="hl")
        canvas.tag_lower("hl")

    def _font_move(self, delta):
        if not self._font_rows:
            return "break"
        self._font_highlight = min(
            max(self._font_highlight + delta, 0),
            len(self._font_rows) - 1)
        self._draw_font_rows_keep()
        self._font_canvas.yview_moveto(
            max(0.0, (self._font_highlight * 30 - 60) /
                max(len(self._font_rows) * 30, 1)))
        return "break"

    def _font_click(self, event):
        idx = self._font_row_at(event)
        if idx is not None:
            self._select_font_family(self._font_rows[idx])

    def _font_pick(self):
        if self._font_rows:
            idx = min(self._font_highlight,
                      len(self._font_rows) - 1)
            self._select_font_family(self._font_rows[idx])
        return "break"

    def _select_font_family(self, family):
        self.fmt_family.set(pdfcore.canonical_family(family))
        self._refresh_font_entry()
        self._close_font_picker()
        self._on_format_changed()
        aviso = pdfcore.font_status(
            family, self.fmt_bold, self.fmt_italic)
        self.set_status(aviso or (
            "Letra: %s. Se incrusta en el PDF al guardar."
            % family))

    @staticmethod
    def _rgb_to_hex(rgb):
        return "#%02x%02x%02x" % tuple(
            max(0, min(255, round(c * 255))) for c in rgb)

    def _current_format(self):
        """Formato elegido en la barra, listo para pdfcore."""
        try:
            size = float(str(self.fmt_size.get()).replace(",", "."))
        except (TypeError, ValueError):
            size = 12.0
        size = min(max(size, 6.0), 72.0)
        family = pdfcore.canonical_family(self.fmt_family.get())
        return {"family": family, "size": size,
                "bold": self.fmt_bold, "italic": self.fmt_italic,
                "underline": self.fmt_underline,
                "color": self.fmt_color, "align": self.fmt_align}

    def _set_format_bar(self, fmt):
        """Llena la barra con un formato (ej. el del texto clicado)."""
        self.fmt_family.set(pdfcore.canonical_family(
            fmt.get("family", pdfcore.DEFAULT_FAMILY)))
        self._refresh_font_entry()
        size = float(fmt.get("size", 12))
        self.fmt_size.set(str(int(size)) if size == int(size)
                          else str(size))
        self.fmt_bold = bool(fmt.get("bold"))
        self.fmt_italic = bool(fmt.get("italic"))
        self.fmt_underline = bool(fmt.get("underline"))
        self.fmt_color = tuple(fmt.get("color", (0.0, 0.0, 0.0)))
        self.fmt_align = fmt.get("align", "left")
        self._refresh_format_buttons()

    def _refresh_format_buttons(self):
        for attr, btn in self.fmt_buttons.items():
            active = getattr(self, "fmt_" + attr)
            btn.config(bg=ACCENT_SOFT if active else BTN_BG,
                       fg=ACCENT_DARK if active else TEXT,
                       activebackground=ACCENT_SOFT if active
                       else BTN_HOVER,
                       highlightbackground=ACCENT if active
                       else BORDER)
        for align, btn in self.align_buttons.items():
            active = self.fmt_align == align
            btn.config(bg=ACCENT_SOFT if active else BTN_BG,
                       fg=ACCENT_DARK if active else TEXT,
                       activebackground=ACCENT_SOFT if active
                       else BTN_HOVER,
                       highlightbackground=ACCENT if active
                       else BORDER)
        self.color_current.config(bg=self._rgb_to_hex(self.fmt_color))

    def _toggle_fmt(self, attr):
        setattr(self, "fmt_" + attr, not getattr(self, "fmt_" + attr))
        self._refresh_format_buttons()
        self._on_format_changed()
        aviso = pdfcore.font_status(
            self.fmt_family.get(), self.fmt_bold, self.fmt_italic)
        if aviso:
            self.set_status(aviso)

    def _set_fmt_align(self, align):
        self.fmt_align = align
        self._refresh_format_buttons()
        self._on_format_changed()

    def _set_fmt_color(self, rgb):
        self.fmt_color = tuple(rgb)
        self._refresh_format_buttons()
        self._on_format_changed()

    def _choose_fmt_color(self):
        # Mientras el selector esta abierto, la edicion NO se confirma
        self._choosing_color = True
        try:
            rgb255, _hex = colorchooser.askcolor(
                initialcolor=self._rgb_to_hex(self.fmt_color),
                title="Color de la letra", parent=self)
        finally:
            self._choosing_color = False
        if rgb255:
            self._set_fmt_color(tuple(c / 255.0 for c in rgb255))
        elif self.edit_entry is not None:
            self.edit_entry.focus_set()

    def _on_format_changed(self):
        """Refleja el formato en el campo de edicion en vivo y le
        devuelve el foco para seguir escribiendo ahi mismo."""
        if self.edit_entry is not None:
            self._style_edit_entry(self.edit_entry)
            if getattr(self.edit_entry, "_area_editor", False):
                self._style_area_editor(self.edit_entry)
            if getattr(self.edit_entry, "_para", None) or \
                    getattr(self.edit_entry, "_textbox_editor",
                            False):
                self._resize_edit_editor()
            self.edit_entry.focus_set()

    def _style_edit_entry(self, entry):
        """El campo de edicion se ve como quedara el texto: familia,
        tamano, negrita/cursiva/subrayado, color y alineacion."""
        fmt = self._current_format()
        styles = []
        if fmt["bold"]:
            styles.append("bold")
        if fmt["italic"]:
            styles.append("italic")
        if fmt["underline"]:
            styles.append("underline")
        # Tamano NEGATIVO en tkinter = pixeles exactos: la letra
        # del editor mide lo mismo que la del PDF en pantalla
        min_px = 6 if getattr(entry, "_exact_font", False) else 9
        px = -max(min_px, int(round(fmt["size"] * self.zoom)))
        font = (TK_FONT_NAMES.get(fmt["family"], "Arial"), px,
                " ".join(styles)) if styles else (
                    TK_FONT_NAMES.get(fmt["family"], "Arial"), px)
        hexcolor = self._rgb_to_hex(fmt["color"])
        # Letra casi blanca: fondo oscuro para poder verla al escribir
        r, g, b = fmt["color"]
        base_bg = getattr(entry, "_base_bg", "#ffffff")
        bg = "#333333" if (0.3 * r + 0.59 * g + 0.11 * b) > 0.85 \
            else base_bg
        tk_align = fmt["align"] if fmt["align"] in (
            "left", "center", "right") else "left"
        if isinstance(entry, tk.Text):
            entry.config(font=font, fg=hexcolor, bg=bg,
                         insertbackground="#1e6fd9")
            entry.tag_configure("fmt_align", justify=tk_align)
            entry.tag_add("fmt_align", "1.0", tk.END)
            self._style_block_paragraphs(entry, fmt)
        else:
            entry.config(font=font, fg=hexcolor, bg=bg,
                         justify=tk_align,
                         insertbackground="#1e6fd9")

    def _style_block_paragraphs(self, entry, fmt):
        """Cada parrafo del editor con SU formato e interlineado:
        titulo en negrita mas grande, cuerpo normal, renglones en
        el mismo lugar que en la hoja. La barra de formato manda
        sobre el cuerpo; el titulo conserva negrita y proporcion."""
        paras = getattr(entry, "_block_paras", None)
        if not paras:
            return
        body_size = paras[-1]["fmt"]["size"] or fmt["size"]
        total_lines = int(entry.index("end-1c").split(".")[0])
        for i, para in enumerate(paras):
            if i >= total_lines:
                break
            pfmt = para["fmt"]
            ratio = pfmt["size"] / body_size if body_size else 1.0
            is_body = abs(ratio - 1.0) < 0.05 and \
                pfmt["bold"] == paras[-1]["fmt"]["bold"]
            size_pt = fmt["size"] if is_body else fmt["size"] * ratio
            bold = fmt["bold"] if is_body else pfmt["bold"]
            italic = fmt["italic"] if is_body else pfmt["italic"]
            styles = []
            if bold:
                styles.append("bold")
            if italic:
                styles.append("italic")
            if fmt["underline"]:
                styles.append("underline")
            px = -max(9, int(round(size_pt * self.zoom)))
            family = TK_FONT_NAMES.get(fmt["family"], "Arial")
            font = ((family, px, " ".join(styles)) if styles
                    else (family, px))
            # Interlineado original: espacio extra entre renglones
            # envueltos para que caigan donde estaban
            spacing_px = para["spacing"] * self.zoom * \
                (size_pt / pfmt["size"] if pfmt["size"] else 1.0)
            extra = max(0, int(round(spacing_px
                                     - abs(px) * 1.22)))
            tag = f"para{i}"
            entry.tag_configure(
                tag, font=font, foreground=self._rgb_to_hex(
                    fmt["color"]), spacing2=extra,
                spacing3=extra if i < len(paras) - 1 else 0)
            entry.tag_add(tag, f"{i + 1}.0", f"{i + 1}.end")

    def clear_all_selections(self):
        self.selected_shape = None
        self.selected_textbox = None
        self.region_sel = None
        self.selected_region_obj = None
        self._region_drag = None
        self._shape_move = None
        self._textbox_move = None
        self._obj_resize = None
        self._sel_handle_rects = {}
        try:
            self.canvas.delete("obj_resize_ghost")
            self.canvas.delete("shape_sel")
            self.canvas.delete("textbox_sel")
            self.canvas.delete("shape_ghost")
            self.canvas.delete("textbox_preview")
            self.canvas.delete("textbox_ghost")
            self.canvas.delete("textbox_cover")
            self._textbox_tab = None
            self.canvas.delete("region_sel")
            self.canvas.delete("region_obj_sel")
            self.canvas.delete("region_preview")
            self.canvas.delete("align_guide")
        except Exception:
            pass
        self.clear_text_selection()

    def _on_escape(self, _event=None):
        if self.edit_entry is not None and getattr(
                self.edit_entry, "_textbox_editor", False):
            # Salir de la caja: se aplica y queda seleccionada
            # para moverla con el cursor (aunque el foco se
            # haya ido al lienzo).
            self._commit_inline_edit()
            return "break"
        if self.edit_entry is not None and getattr(
                self.edit_entry, "_area_editor", False):
            self._cancel_inline_edit()
            return "break"
        if self.edit_entry is not None:
            return  # el editor maneja su propio Esc
        if self.tool == "copiar_formato":
            # Esc apaga la brocha, como en Word.
            self._brush_cancel()
            return "break"
        if getattr(self, "_wide", False):
            self.toggle_wide(False)
            return
        if isinstance(self.focus_get(), (tk.Entry, tk.Text)):
            return
        self.clear_all_selections()
        self.set_status("Selección quitada. Elige una herramienta "
                        "o haz clic en la hoja para seguir.")

    def _on_return_key(self, _event=None):
        # Enter sale de la caja de texto aunque el foco este en
        # el lienzo; en buscador/barra de formato no se mete.
        if self.edit_entry is None or not getattr(
                self.edit_entry, "_textbox_editor", False):
            return
        focused = self.focus_get()
        if focused is not None and focused is not self.canvas \
                and focused is not self.edit_entry:
            return
        self._commit_inline_edit()
        return "break"

    def set_tool(self, tool, keep_selection=False):
        if tool != "copiar_formato":
            # Cambiar de herramienta apaga la brocha fijada.
            self._brush_lock = False
            self._brush_drag = None
            self._brush_fmt = None
            self._brush_banner_hide()
        if tool not in ("editar", "anadir_texto"):
            # Si estaba escribiendo en una caja de texto, el texto
            # se aplica (no se pierde) antes de cambiar.
            if self.edit_entry is not None and (
                    getattr(self.edit_entry, "_textbox_editor",
                            False)
                    or getattr(self.edit_entry, "_area_editor",
                               False)):
                self._commit_inline_edit()
            else:
                self._cancel_inline_edit()
        if not keep_selection:
            self.clear_all_selections()
        # Herramientas que primero piden archivo/opcion
        if tool == "anadir_imagen" and not self._choose_image(
                "Elige la imagen a insertar", 200):
            return
        if tool == "firmar" and not self._choose_image(
                "Elige la imagen de tu firma (PNG transparente)", 160,
                ask_width=True):
            return
        if tool == "sello" and not self._choose_stamp():
            return
        self.tool = tool
        for name, btn in self.tool_buttons.items():
            if name == tool:
                btn.config(bg=ACCENT_SOFT, fg=ACCENT_DARK,
                           activebackground=ACCENT_SOFT,
                           highlightbackground=ACCENT)
            else:
                btn.config(bg=BTN_BG, fg=TEXT,
                           activebackground=BTN_HOVER,
                           highlightbackground="white")
        self.canvas.config(cursor=TOOL_CURSORS.get(tool, "arrow"))
        if tool == "buscar":
            if not self._search_visible or self._wide:
                self.toggle_search(True)
            self.search_entry.focus_set()
            self.search_entry.select_range(0, tk.END)
        if self.doc:
            self.set_status(TOOL_HINTS[tool])

    # Compatibilidad con el nombre anterior
    def set_mode(self, mode):
        self.set_tool({"ver": "mano"}.get(mode, mode))

    def _panel_header(self, panel, icon, title, subtitle,
                      on_close=None):
        head = tk.Frame(panel, bg=PANEL_HEAD_BG)
        head.pack(side=tk.TOP, fill=tk.X)
        tk.Label(head, image=self._icon(icon, 16),
                 bg=PANEL_HEAD_BG).pack(side=tk.LEFT, padx=(7, 5),
                                        pady=4)
        tk.Label(head, text=title, font=FONT_PANEL,
                 bg=PANEL_HEAD_BG, fg=ACCENT_DARK).pack(
                     side=tk.LEFT, pady=4)
        if on_close is not None:
            tk.Button(head, text="✕", font=FONT_SMALL,
                      bg=PANEL_HEAD_BG, fg=MUTED, relief=tk.FLAT,
                      bd=0, padx=6, pady=2, cursor="hand2",
                      activebackground=ACCENT_SOFT,
                      activeforeground=ACCENT_DARK,
                      command=on_close).pack(side=tk.RIGHT, padx=2)
        # El subtitulo ya no ocupa alto: va como pista al pasar
        # el raton sobre el encabezado.
        head.bind("<Enter>", lambda e, t=subtitle:
                  self.set_status(t.replace("\n", " ")))
        tk.Frame(panel, bg=BORDER, height=1).pack(
            side=tk.TOP, fill=tk.X)

    # ---------- Columna derecha: buscador ----------
    def _build_search_panel(self, parent):
        panel = tk.Frame(parent, bg=PANEL_BG,
                         highlightthickness=1, highlightbackground=BORDER)
        self._panel_header(
            panel, "search", "Buscar",
            "Escribe una palabra o un número (ej. un folio o un "
            "monto) y pulsa Buscar.",
            on_close=lambda: self.toggle_search(False))
        row = tk.Frame(panel, bg=PANEL_BG)
        row.pack(fill=tk.X, padx=7, pady=(6, 0))
        self.search_entry = tk.Entry(
            row, font=("Segoe UI", 11), relief=tk.SOLID, bd=1,
            highlightthickness=1, highlightbackground=BORDER,
            highlightcolor=ACCENT)
        self.search_entry.bind("<Return>", lambda e: self.do_search())
        tk.Button(row, text="Buscar", command=self.do_search,
                  font=FONT, bg=ACCENT, fg="white",
                  activebackground=ACCENT_DARK,
                  activeforeground="white", relief=tk.FLAT,
                  padx=9, pady=3, cursor="hand2").pack(
                      side=tk.RIGHT, padx=(5, 0))
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True,
                               ipady=3)

        self.counter = tk.Label(panel, text="", font=FONT_BIG,
                                bg=PANEL_BG, fg=ACCENT_DARK)
        self.counter.pack(anchor=tk.W, padx=7, pady=(5, 2))

        nav = tk.Frame(panel, bg=PANEL_BG)
        nav.pack(fill=tk.X, padx=7, pady=(0, 4))
        self._soft_button(nav, " Anterior",
                          lambda: self.step_result(-1),
                          icon="prev").pack(
                              side=tk.LEFT, expand=True, fill=tk.X,
                              padx=(0, 3))
        self._soft_button(nav, "Siguiente ",
                          lambda: self.step_result(1),
                          icon="next").pack(
                              side=tk.LEFT, expand=True, fill=tk.X,
                              padx=(3, 0))

        tk.Label(panel, text="Resultados (clic para ir a la página):",
                 font=FONT_SMALL, bg=PANEL_BG, fg=MUTED).pack(
                     anchor=tk.W, padx=7)
        list_frame = tk.Frame(panel, bg=PANEL_BG)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=7, pady=(3, 6))
        self.results_list = tk.Listbox(
            list_frame, font=FONT, bg="#f7fbff", fg=TEXT, width=12,
            selectbackground=RESULT_SEL, selectforeground=ACCENT_DARK,
            relief=tk.SOLID, bd=1, activestyle="none",
            highlightthickness=1, highlightbackground=BORDER)
        scroll = CiScrollbar(list_frame, orient=tk.VERTICAL,
                             command=self.results_list.yview)
        self.results_list.configure(yscrollcommand=scroll.set)
        self.results_list.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.results_list.bind("<<ListboxSelect>>", self.on_result_click)
        self.results_list.bind("<MouseWheel>", self._on_results_wheel)
        self.results_list.bind(
            "<Button-4>",
            lambda e: self.results_list.yview_scroll(-3, "units"))
        self.results_list.bind(
            "<Button-5>",
            lambda e: self.results_list.yview_scroll(3, "units"))
        return panel

    # ---------- Columna izquierda: miniaturas de todas las hojas ----------
    def _build_thumbs_panel(self, parent):
        panel = tk.Frame(parent, bg=PANEL_BG,
                         highlightthickness=1, highlightbackground=BORDER)
        self._panel_header(
            panel, "pages", "Hojas",
            "Clic: ir a la hoja. Arrastra: moverla o copiarla a "
            "otra pestaña / ＋ nuevo. Clic derecho: opciones.",
            on_close=lambda: self.toggle_thumbs(False))
        frame = tk.Frame(panel, bg=PANEL_BG)
        frame.pack(fill=tk.BOTH, expand=True, padx=(3, 0), pady=(3, 4))
        # Miniaturas VIRTUALIZADAS en un solo canvas (ver nota
        # historica: ancho pedido explicito para que la barra de
        # scroll no quede aplastada a 1 px).
        self.thumb_canvas = tk.Canvas(frame, bg=PANEL_BG, width=118,
                                      highlightthickness=0,
                                      yscrollincrement=24)
        self.thumb_scroll = CiScrollbar(frame, orient=tk.VERTICAL,
                                        command=self._thumb_yview)
        self.thumb_canvas.configure(
            yscrollcommand=self.thumb_scroll.set)
        self.thumb_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.thumb_scroll.pack(side=tk.RIGHT, fill=tk.Y, padx=(1, 2))
        self.thumb_canvas.bind("<MouseWheel>", self._on_thumb_wheel)
        self.thumb_canvas.bind("<Button-4>",
                               lambda e: self._thumb_wheel_units(-3))
        self.thumb_canvas.bind("<Button-5>",
                               lambda e: self._thumb_wheel_units(3))
        self.thumb_canvas.bind("<Configure>",
                               lambda e: self._draw_thumbnails())
        self.thumb_canvas.bind("<ButtonPress-1>", self._thumb_press_xy)
        self.thumb_canvas.bind("<B1-Motion>", self._thumb_motion)
        self.thumb_canvas.bind("<ButtonRelease-1>", self._thumb_release)
        self.thumb_canvas.bind("<Button-3>", self._thumb_menu_xy)
        self.thumb_canvas.bind("<Button-2>", self._thumb_menu_xy)
        return panel

    def _thumb_yview(self, *args):
        self.thumb_canvas.yview(*args)
        self._draw_thumbnails()

    def _on_results_wheel(self, event):
        delta = getattr(event, "delta", 0)
        if delta:
            self.results_list.yview_scroll(
                int(-delta / 120) * 3 or (-3 if delta > 0 else 3),
                "units")
        return "break"

    def _thumb_wheel_units(self, units):
        self.thumb_canvas.yview_scroll(units, "units")
        self._draw_thumbnails()
        return "break"

    def _on_thumb_wheel(self, event):
        delta = getattr(event, "delta", 0)
        if delta:
            self._thumb_wheel_units(
                int(-delta / 120) * 3 or (-3 if delta > 0 else 3))
        return "break"

    def build_thumbnails(self):
        """Prepara posiciones de todas las hojas sin crear widgets
        por hoja; se dibujan solo las visibles."""
        self._thumb_token += 1
        self.thumb_photos = {}
        self.thumb_frames = []
        self._thumb_heights = []
        self._thumb_tops = []
        self._thumb_total_h = 0
        self._thumb_visible = (-1, -1)
        self._thumb_drag_target = None
        if not self.doc:
            self.thumb_canvas.configure(scrollregion=(0, 0, 200, 200))
            self._draw_thumbnails()
            return
        top = 6
        for i in range(len(self.doc)):
            rect = self.doc[i].rect
            img_h = int(THUMB_W * rect.height / rect.width) \
                if rect.width else 194
            img_h = min(max(img_h, 60), 280)
            item_h = img_h + 28
            self._thumb_heights.append(item_h)
            self._thumb_tops.append(top)
            self.thumb_frames.append((top, item_h))
            top += item_h + 6
        self._thumb_total_h = top + 6
        self.thumb_canvas.configure(
            scrollregion=(0, 0, THUMB_W + 30, self._thumb_total_h))
        self.thumb_canvas.yview_moveto(0)
        self._draw_thumbnails()

    def _thumb_range_visible(self):
        if not self._thumb_tops:
            return (0, -1)
        total = max(self._thumb_total_h, 1)
        y0 = self.thumb_canvas.yview()[0] * total
        y1 = self.thumb_canvas.yview()[1] * total
        # Reserva de 3 hojas arriba/abajo para scroll suave
        first = 0
        while first < len(self._thumb_tops) and \
                self._thumb_tops[first] + self._thumb_heights[first] < y0:
            first += 1
        last = first
        while last + 1 < len(self._thumb_tops) and \
                self._thumb_tops[last + 1] <= y1:
            last += 1
        return (max(0, first - 3),
                min(len(self._thumb_tops) - 1, last + 3))

    def _draw_thumbnails(self):
        canvas = getattr(self, "thumb_canvas", None)
        if canvas is None:
            return
        canvas.delete("thumb")
        if not self.doc or not self._thumb_tops:
            canvas.create_text(62, 60, text="Abre un PDF para\nver "
                               "sus hojas aquí.", fill=MUTED,
                               font=FONT_SMALL, justify=tk.CENTER,
                               tags="thumb")
            return
        first, last = self._thumb_range_visible()
        self._thumb_visible = (first, last)
        width = max(canvas.winfo_width(), THUMB_W + 24)
        x0 = max(10, (width - THUMB_W) // 2 - 4)
        missing = []
        drag = self._thumb_drag or {}
        for i in range(first, last + 1):
            top = self._thumb_tops[i]
            img_h = self._thumb_heights[i] - 28
            if i == self._thumb_drag_target and \
                    i != drag.get("from"):
                border = "#1e6fd9"
            elif drag.get("moved") and i == drag.get("from"):
                border = "#f0a020"
            elif i == self.pageno:
                border = ACCENT
            else:
                border = BORDER
            canvas.create_rectangle(
                x0 - 4, top - 4, x0 + THUMB_W + 4,
                top + self._thumb_heights[i] - 8,
                fill=PANEL_BG, outline=border,
                width=3 if border != BORDER else 1, tags="thumb")
            photo = self.thumb_photos.get(i)
            if photo is not None:
                canvas.create_image(x0, top, anchor=tk.NW,
                                    image=photo, tags="thumb")
            else:
                canvas.create_rectangle(
                    x0, top, x0 + THUMB_W, top + img_h,
                    fill=ACCENT_SOFT, outline="", tags="thumb")
                canvas.create_text(x0 + THUMB_W / 2, top + img_h / 2,
                                   text="…", fill=MUTED,
                                   font=FONT_SMALL, tags="thumb")
                missing.append(i)
            canvas.create_text(x0 + THUMB_W / 2, top + img_h + 13,
                               text=f"Página {i + 1}",
                               fill=ACCENT_DARK if i == self.pageno
                               else MUTED,
                               font=FONT_SMALL, tags="thumb")
        if missing:
            token = self._thumb_token
            self.after(10, self._fill_thumbnails, missing, token,
                       self.doc)

    def _fill_thumbnails(self, missing, token, doc=None):
        # Renderiza solo miniaturas visibles que faltan, en lotes
        # chicos; si cambio la pestana, se cancela en silencio.
        if token != self._thumb_token or not self.doc:
            return
        if doc is not None and doc is not self.doc:
            return
        for i in missing[:4]:
            if i in self.thumb_photos:
                continue
            try:
                img = pdfcore.render_thumbnail(self.doc, i, THUMB_W)
                self.thumb_photos[i] = ImageTk.PhotoImage(img)
            except Exception:
                pass
        # Cache acotada: no guardar 240 fotos en memoria
        if len(self.thumb_photos) > 90:
            keep = set(range(max(0, self.pageno - 20),
                             min(len(self.doc), self.pageno + 21)))
            first, last = self._thumb_visible
            keep.update(range(first, last + 1))
            for key in list(self.thumb_photos):
                if key not in keep:
                    del self.thumb_photos[key]
        self._draw_thumbnails()

    def _thumb_pageno_at(self, y_canvas):
        for i, top in enumerate(self._thumb_tops):
            if top - 6 <= y_canvas <= top + self._thumb_heights[i]:
                return i
        if self._thumb_tops and y_canvas > self._thumb_tops[-1]:
            return len(self._thumb_tops) - 1
        return 0

    def _thumb_press_xy(self, event):
        if not self.doc:
            return
        pageno = self._thumb_pageno_at(
            self.thumb_canvas.canvasy(event.y))
        self._thumb_press(event, pageno)

    def _thumb_menu_xy(self, event):
        if not self.doc:
            return "break"
        pageno = self._thumb_pageno_at(
            self.thumb_canvas.canvasy(event.y))
        return self._thumb_menu(event, pageno)

    # Arrastrar miniatura: reordenar, copiar a otra pestana
    # o crear un PDF nuevo soltandola sobre el boton +
    def _thumb_press(self, event, pageno):
        self._thumb_drag = {"from": pageno, "x0": event.x_root,
                            "y0": event.y_root, "moved": False,
                            "target": pageno, "drop": None}
        self._thumb_drag_target = None

    def _thumb_target_at(self, y_root):
        if not self._thumb_tops:
            return 0
        y = self.thumb_canvas.canvasy(
            y_root - self.thumb_canvas.winfo_rooty())
        return self._thumb_pageno_at(y)

    def _tab_drop_at(self, x_root, y_root):
        """Si el mouse esta sobre la barra de pestanas devuelve
        ("tab", indice) sobre una pestana, ("new", None) sobre
        el boton + o el espacio vacio de la barra, o None."""
        bar = self.tabs_bar
        if bar is None or not bar.winfo_ismapped():
            return None
        bx, by = bar.winfo_rootx(), bar.winfo_rooty()
        if not (bx <= x_root < bx + bar.winfo_width()
                and by <= y_root < by + bar.winfo_height()):
            return None
        for frame, i in self._tab_frames:
            fx, fy = frame.winfo_rootx(), frame.winfo_rooty()
            if (fx <= x_root < fx + frame.winfo_width()
                    and fy <= y_root < fy + frame.winfo_height()):
                return ("tab", i)
        return ("new", None)

    def _clear_tab_drop_highlight(self):
        for frame, i in self._tab_frames:
            active = (i == self.current_tab)
            try:
                frame.config(
                    bg=PANEL_BG if active else TAB_INACTIVE,
                    highlightbackground=ACCENT if active else BORDER,
                    highlightthickness=1)
            except Exception:
                pass
        if self._plus_button is not None:
            try:
                self._plus_button.config(bg=TAB_BG,
                                         fg=ACCENT_DARK)
            except Exception:
                pass

    def _highlight_tab_drop(self, drop):
        self._clear_tab_drop_highlight()
        if drop is None:
            return
        if drop[0] == "tab":
            for frame, i in self._tab_frames:
                if i == drop[1]:
                    frame.config(bg="#ffe1a8",
                                 highlightbackground="#f0a020",
                                 highlightthickness=3)
        elif self._plus_button is not None:
            self._plus_button.config(bg="#f0a020", fg="white")

    def _thumb_motion(self, event):
        drag = self._thumb_drag
        if not drag:
            return
        if (abs(event.y_root - drag["y0"]) < 8
                and abs(event.x_root - drag["x0"]) < 8
                and not drag["moved"]):
            return
        drag["moved"] = True
        drop = self._tab_drop_at(event.x_root, event.y_root)
        drag["drop"] = drop
        if drop is not None:
            self._highlight_tab_drop(drop)
            if self._thumb_drag_target is not None:
                self._thumb_drag_target = None
                self._draw_thumbnails()
            if drop[0] == "new":
                self.set_status(
                    f"🆕 Suelta la hoja {drag['from'] + 1} aquí y "
                    f"se crea un PDF NUEVO con esa hoja.")
            elif not (0 <= drop[1] < len(self.tabs)):
                self._clear_tab_drop_highlight()
            elif drop[1] == self.current_tab:
                self.set_status(
                    "Esa es la pestaña de este mismo PDF: "
                    "suéltala sobre OTRA pestaña para copiarla "
                    "ahí, o sobre ＋ para un PDF nuevo.")
            else:
                name = self._tab_title(self.tabs[drop[1]])
                self.set_status(
                    f"📋 Suelta la hoja {drag['from'] + 1} y se "
                    f"COPIA al final de «{name}» (este PDF no "
                    f"pierde su hoja).")
            return
        self._clear_tab_drop_highlight()
        target = self._thumb_target_at(event.y_root)
        if target != drag["target"] or \
                self._thumb_drag_target != target:
            drag["target"] = target
            self._thumb_drag_target = target
            self._draw_thumbnails()
            self.set_status(
                f"↕ Moviendo la hoja {drag['from'] + 1}: suéltala "
                f"para ponerla como hoja {target + 1}. O "
                f"arrástrala hasta arriba, sobre otra pestaña "
                f"o el ＋.")

    def _thumb_release(self, event):
        drag = self._thumb_drag
        self._thumb_drag = None
        self._thumb_drag_target = None
        self._clear_tab_drop_highlight()
        if not drag:
            return
        if not drag["moved"]:
            self.goto_page(drag["from"])
            return
        drop = self._tab_drop_at(event.x_root, event.y_root)
        if drop is not None:
            if drop[0] == "new":
                self.create_new_pdf_from_page(drag["from"])
            elif drop[1] != self.current_tab:
                self.copy_page_to_tab(drag["from"], drop[1])
            else:
                self._draw_thumbnails()
                self.set_status(
                    "La hoja quedó en su mismo PDF. Para copiarla "
                    "a otro, suéltala sobre la pestaña de ese "
                    "otro PDF o sobre el ＋.")
            return
        if drag["target"] == drag["from"]:
            self._draw_thumbnails()
            self.set_status("La hoja quedó en su mismo lugar.")
            return
        self.reorder_page(drag["from"], drag["target"])

    def _refresh_thumbnail(self, pageno):
        """Vuelve a generar una miniatura (tras editar esa hoja)."""
        if not self.doc or pageno >= len(self._thumb_tops):
            return
        self.thumb_photos.pop(pageno, None)
        self._draw_thumbnails()

    def _mark_current_thumb(self, scroll=True):
        # Las miniaturas pueden ser todavia las del documento
        # anterior (al cambiar de pestana se reconstruyen despues):
        # si la hoja actual no cabe en esa lista, no indexar.
        # Sin este cuidado, copiar una hoja a un PDF mas largo
        # tronaba con "list index out of range" a mitad del cambio
        # de pestana y el documento destino parecia perderse.
        if not self._thumb_tops or \
                not (0 <= self.pageno < len(self._thumb_tops)):
            return
        if scroll:
            total = max(self._thumb_total_h, 1)
            top = self._thumb_tops[self.pageno]
            view_h = max(self.thumb_canvas.winfo_height(), 1)
            y0 = self.thumb_canvas.yview()[0] * total
            y1 = self.thumb_canvas.yview()[1] * total
            if top < y0 or top + self._thumb_heights[self.pageno] > y1:
                self.thumb_canvas.yview_moveto(
                    max(0.0, (top - view_h * 0.25) / total))
        self._draw_thumbnails()

    def goto_page(self, pageno):
        if not self.doc:
            return
        self._cancel_inline_edit()
        self.clear_text_selection()
        self.pageno = min(max(pageno, 0), len(self.doc) - 1)
        self.show_page(reset_scroll=True)

    # ---------- Columna central: el PDF ----------
    def _build_viewer(self, parent):
        # Sin fila de navegacion encima del PDF: anterior/
        # siguiente, hoja y zoom viven en la barra de estado
        # de abajo, y el PDF se ve amplio como la referencia.
        viewer = tk.Frame(parent, bg=BG)
        frame = tk.Frame(viewer, bg=BG)
        frame.pack(fill=tk.BOTH, expand=True)
        # Incremento de 1 px: con 20, Tk redondeaba la vista a
        # multiplos de 20 y la hoja centrada quedaba corrida
        # hasta 9 px a la izquierda. Las flechas/rueda de las
        # barras convierten sus "unidades" a pixeles abajo.
        # takefocus=0: soltar el clic que crea/abre un editor no
        # le roba el foco al texto que Luis va a escribir (Enter
        # y Esc deben llegarle al editor). El foco se pide
        # explicito al seleccionar objetos (Supr/flechas).
        self.canvas = tk.Canvas(frame, bg=CANVAS_BG, highlightthickness=0,
                                yscrollincrement=1, xscrollincrement=1,
                                takefocus=0)
        yscroll = CiScrollbar(frame, orient=tk.VERTICAL,
                              command=self._viewer_yview)
        xscroll = CiScrollbar(frame, orient=tk.HORIZONTAL,
                              command=self._viewer_xview)
        self.viewer_yscroll = yscroll
        self.viewer_xscroll = xscroll
        self.canvas.configure(yscrollcommand=yscroll.set,
                              xscrollcommand=xscroll.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<Double-Button-1>", self._on_double_click)
        self.canvas.bind("<Triple-Button-1>",
                         lambda e: self._convert_edit_level(e, "line"))
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<Motion>", self._on_hover_cursor)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.canvas.bind("<Button-3>", self._canvas_menu)
        self.canvas.bind("<Button-2>", self._canvas_menu)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Button-4>",
                         lambda e: self._wheel_units(-1))
        self.canvas.bind("<Button-5>",
                         lambda e: self._wheel_units(1))
        # Al cambiar el ancho del visor (ventana, paneles, modo
        # amplio) la hoja se recentra sola: nunca pegada a la
        # izquierda con el hueco solo a la derecha.
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        return viewer

    # ---------- Centrado horizontal de la hoja ----------
    def _scrollregion_bounds(self):
        try:
            x0, y0, x1, y1 = (float(v) for v in
                              str(self.canvas.cget(
                                  "scrollregion")).split())
            return x0, y0, x1, y1
        except Exception:
            return 0.0, 0.0, float(max(self._page_img_w, 1)), \
                float(max(self._page_img_h, 1))

    def _visible_left(self):
        """Coordenada canvas del borde izquierdo visible."""
        x0, _y0, x1, _y1 = self._scrollregion_bounds()
        return x0 + self.canvas.xview()[0] * max(x1 - x0, 1.0)

    def _apply_page_centering(self, center_frac=None):
        """Hoja siempre centrada horizontalmente.

        La hoja se sigue dibujando en (0,0) para que clics,
        edicion y resaltados no cambien de coordenadas; el
        centrado se logra con un margen simetrico en el
        scrollregion (-pad .. ancho+pad). Si la hoja cabe, el
        margen la deja exactamente al centro y no hay scroll
        horizontal. Si es mas ancha que el visor, la vista
        parte del centro (center_frac=0.5) o conserva el centro
        que se estaba viendo (center_frac dado, al cambiar
        zoom/redimensionar), sin saltos.
        """
        img_w = int(self._page_img_w or 0)
        img_h = int(self._page_img_h or 0)
        if img_w <= 0 or img_h <= 0:
            return
        cw = max(self.canvas.winfo_width(), 1)
        if cw <= 1:
            # Visor aun sin tamano real (arranque): el evento
            # Configure recentrara en cuanto lo tenga.
            self.canvas.configure(
                scrollregion=(0, 0, img_w, img_h))
            return
        pad = max(0.0, (cw - img_w) / 2.0)
        total_w = img_w + 2.0 * pad
        self.canvas.configure(
            scrollregion=(-pad, 0, img_w + pad, img_h))
        if img_w <= cw:
            self.canvas.xview_moveto(0)
            return
        frac = 0.5 if center_frac is None else center_frac
        left = frac * img_w - cw / 2.0
        left = min(max(left, -pad), img_w + pad - cw)
        self.canvas.xview_moveto((left + pad) / total_w)

    def _on_canvas_configure(self, event):
        old_w = self._last_canvas_w
        self._last_canvas_w = event.width
        if event.width == old_w or not self._page_img_w:
            return
        if self._page_img_w <= event.width:
            # Cabe: recentrar con el ancho nuevo.
            self._apply_page_centering()
        elif old_w > 1:
            # Mas ancha que el visor: conservar el centro que
            # se veia, sin que la hoja salte al redimensionar.
            center = self._visible_left() + old_w / 2.0
            self._apply_page_centering(
                center_frac=center / max(self._page_img_w, 1))
        else:
            self._apply_page_centering()

    def _cancel_wheel_anim(self):
        if getattr(self, "_wheel_anim", None) is not None:
            try:
                self.after_cancel(self._wheel_anim)
            except Exception:
                pass
            self._wheel_anim = None
        self._wheel_target = None

    def _scroll_units_px(self, horizontal, units):
        """Flechas/rueda de la barra: 1 unidad = 20 px, como
        antes, pero sin que Tk redondee la vista (incremento
        de 1 px para que el centrado sea exacto)."""
        x0, y0, x1, y1 = self._scrollregion_bounds()
        if horizontal:
            total = max(x1 - x0, 1.0)
            view = max(self.canvas.winfo_width(), 1)
            left = min(max(self._visible_left() + units * 20.0, x0),
                       x1 - view)
            self.canvas.xview_moveto((left - x0) / total)
        else:
            total = max(y1 - y0, 1.0)
            view = max(self.canvas.winfo_height(), 1)
            top = y0 + self.canvas.yview()[0] * total
            top = min(max(top + units * 20.0, y0), y1 - view)
            self.canvas.yview_moveto((top - y0) / total)

    def _viewer_yview(self, *args):
        # Arrastrar/clic en la barra manda sobre la animacion de
        # la rueda: si no, la rueda "regresaba" la hoja sola y la
        # barra parecia fallar.
        self._cancel_wheel_anim()
        if len(args) == 3 and args[0] == "scroll" and \
                args[2] == "units":
            self._scroll_units_px(False, float(args[1]))
        else:
            self.canvas.yview(*args)

    def _viewer_xview(self, *args):
        if len(args) == 3 and args[0] == "scroll" and \
                args[2] == "units":
            self._scroll_units_px(True, float(args[1]))
        else:
            self.canvas.xview(*args)

    def _scrollregion_size(self):
        try:
            x0, y0, x1, y1 = (float(v) for v in
                              str(self.canvas.cget(
                                  "scrollregion")).split())
            return max(x1 - x0, 1), max(y1 - y0, 1)
        except Exception:
            bbox = self.canvas.bbox("all")
            if bbox:
                return max(bbox[2], 1), max(bbox[3], 1)
            return 1, 1

    def _wheel_units(self, sign):
        fake = type("E", (), {"delta": -sign * 120, "state": 0})()
        self._on_wheel(fake)
        return "break"

    def _on_wheel(self, event):
        # Scroll suave animado: la rueda mueve la hoja en pasos
        # cortos interpolados, sin saltos ni re-render.
        delta = getattr(event, "delta", 0)
        if not delta:
            return
        # Ctrl+rueda: zoom suave sobre la hoja
        if getattr(event, "state", 0) & 0x0004:
            self.set_zoom_to(self.zoom *
                             (1.12 if delta > 0 else 1 / 1.12))
            return "break"
        step_px = -delta / 120.0 * 84.0
        # Shift+rueda: scroll horizontal (hoja ancha / zoom alto)
        if getattr(event, "state", 0) & 0x0001:
            total_w, _ = self._scrollregion_size()
            cur_x = self.canvas.xview()[0] * total_w
            max_x = max(0.0, total_w - max(self.canvas.winfo_width(), 1))
            self.canvas.xview_moveto(
                min(max(cur_x + step_px, 0.0), max_x) / total_w)
            return "break"
        # El total sale del scrollregion (la hoja), no del bbox de
        # todo lo dibujado: selecciones/manijas fuera de la hoja
        # inflaban el total y la barra no reflejaba la posicion.
        _, total_h = self._scrollregion_size()
        view_h = max(self.canvas.winfo_height(), 1)
        max_top = max(0.0, total_h - view_h)
        cur = self.canvas.yview()[0] * total_h
        base = self._wheel_target if self._wheel_target is not None else cur
        self._wheel_target = min(max(base + step_px, 0.0), max_top)
        if self._wheel_anim is None:
            self._wheel_step(total_h)

    def _wheel_step(self, total_h=None):
        self._wheel_anim = None
        if self._wheel_target is None:
            return
        _, total_h = self._scrollregion_size()
        cur = self.canvas.yview()[0] * total_h
        diff = self._wheel_target - cur
        if abs(diff) < 1.5:
            self.canvas.yview_moveto(self._wheel_target / total_h)
            self._wheel_target = None
            return
        nxt = cur + diff * 0.42
        self.canvas.yview_moveto(nxt / total_h)
        self._wheel_anim = self.after(12, self._wheel_step, total_h)

    def set_status(self, text):
        # Sin emojis al frente: la barra se ve limpia y moderna
        import re as _re
        text = _re.sub(r"^[^\w«¿¡]+", "", str(text)).strip()
        self.status.config(text=text)

    # ---------- Cambios sin guardar ----------
    def _refresh_dirty(self):
        """Actualiza el asterisco del titulo y el indicador de la
        barra de estado segun haya cambios sin guardar."""
        self.dirty = bool(self.doc) and \
            self._state_id != self._saved_state_id
        if self.path:
            title = f"{APP_NAME} — {os.path.basename(self.path)}"
            if self.dirty:
                title += " *"
        elif self.doc and 0 <= self.current_tab < len(self.tabs):
            title = f"{APP_NAME} — " \
                f"{self._tab_title(self.tabs[self.current_tab])}"
        else:
            title = APP_NAME
        self.title(title)
        if self.dirty_label is not None:
            if not self.doc:
                self.dirty_label.config(text="")
            elif self.dirty:
                self.dirty_label.config(
                    text="● Cambios sin guardar", fg="#c0392b")
            else:
                self.dirty_label.config(text="✓ Guardado", fg=ACCENT)
        if self.tabs_bar is not None and self.tabs:
            self.after_idle(self._rebuild_tabs_bar)

    def _mark_saved(self):
        """El estado actual es el que quedo en disco."""
        self._saved_state_id = self._state_id
        self._refresh_dirty()

    def _confirm_discard(self, accion="cerrar"):
        """Si hay cambios sin guardar, pregunta Guardar / No
        guardar / Cancelar. Devuelve True si se puede seguir
        (guardado o descartado) y False si el usuario cancela."""
        self._commit_inline_edit()
        self._refresh_dirty()
        if not self.doc or not self.dirty:
            return True
        nombre = os.path.basename(self.path) if self.path \
            else "el documento"
        # Centrado sobre la ventana, barra azul integrada,
        # Guardar principal enfocado, Enter guarda y Esc
        # cancela (Luis, 22/12/2026).
        elegido = _run_dialog(
            self, "Cambios sin guardar",
            heading=f"¿Guardar los cambios antes de {accion}?",
            message=f"Tienes cambios sin guardar en "
                    f"«{nombre}».\n"
                    f"Si no guardas, los cambios se perderán.",
            buttons=[("Guardar", "guardar", True, "save"),
                     ("No guardar", "descartar", False),
                     ("Cancelar", "cancelar", False)],
            kind="save", cancel_value="cancelar")
        if elegido == "guardar":
            return self.save()
        return elegido == "descartar"

    def on_close(self):
        """Cerrar el programa (X de la ventana): avisar antes si
        CUALQUIER pestana tiene cambios sin guardar."""
        for i in range(len(self.tabs)):
            self._activate_tab(i)
            if not self._confirm_discard("cerrar"):
                self.set_status("Cierre cancelado: sigues con tu "
                                "documento y sus cambios sin guardar.")
                return
        self.destroy()

    def _on_ctrl_s(self, _event):
        self.save()
        return "break"

    # ---------- Deshacer / Rehacer ----------
    def _snapshot(self):
        # SIN garbage: renumeraria los objetos del documento vivo
        # y la seleccion (figura/caja por xref) dejaria de valer.
        return self.doc.tobytes(deflate=True)

    def push_undo(self):
        """Guarda el estado ANTES de un cambio (max 30) y marca
        que desde aqui el documento tiene cambios sin guardar.
        Todas las modificaciones pasan por aqui antes de tocar
        el PDF, asi que este es el punto de control del aviso."""
        if not self.doc:
            return
        try:
            self.undo_stack.append((self._snapshot(), self._state_id))
            del self.undo_stack[:-30]
        except Exception:
            pass
        self.redo_stack = []
        self._state_counter += 1
        self._state_id = self._state_counter
        self._refresh_undo_buttons()
        self._refresh_dirty()

    def _rollback_push(self):
        """Deshace el registro de un cambio que al final no se
        hizo (ej. resaltar donde no habia texto), para que no
        quede marcado como cambio sin guardar."""
        if self.undo_stack:
            _data, prev_id = self.undo_stack.pop()
            self._state_id = prev_id
        self._refresh_undo_buttons()
        self._refresh_dirty()

    def _refresh_undo_buttons(self):
        if self.undo_btn is not None:
            self.undo_btn.config(
                state=tk.NORMAL if self.undo_stack else tk.DISABLED)
            self.redo_btn.config(
                state=tk.NORMAL if self.redo_stack else tk.DISABLED)

    def _restore_snapshot(self, data):
        import pymupdf
        self._cancel_inline_edit()
        if self.doc:
            self.doc.close()
        self.doc = pymupdf.open(stream=data, filetype="pdf")
        self.pageno = min(max(self.pageno, 0), len(self.doc) - 1)
        self.results = []
        self.result_index = -1
        self.highlight = None
        self.selected_shape = None
        self.selected_textbox = None
        self._textbox_move = None
        self.results_list.delete(0, tk.END)
        self.counter.config(text="")
        self.build_thumbnails()
        self.show_page(reset_scroll=True)
        # La pestana debe apuntar al documento nuevo, no al
        # cerrado que reemplazo el snapshot.
        self._save_tab_state()
        self._refresh_undo_buttons()

    def undo(self):
        if not self.doc or not self.undo_stack:
            return
        self.redo_stack.append((self._snapshot(), self._state_id))
        data, self._state_id = self.undo_stack.pop()
        self._restore_snapshot(data)
        self._refresh_dirty()
        if self.dirty:
            self.set_status("↩ Cambio deshecho. «↪ Rehacer» lo vuelve "
                            "a aplicar. Guarda con «💾 Guardar» "
                            "o Ctrl+S.")
        else:
            self.set_status("↩ Cambio deshecho. El documento quedó "
                            "igual que lo guardado: no hay cambios "
                            "sin guardar.")

    def redo(self):
        if not self.doc or not self.redo_stack:
            return
        self.undo_stack.append((self._snapshot(), self._state_id))
        data, self._state_id = self.redo_stack.pop()
        self._restore_snapshot(data)
        self._refresh_dirty()
        self.set_status("↪ Cambio rehecho. Guarda con «💾 Guardar» "
                        "o Ctrl+S.")

    def _on_ctrl_z(self, _event):
        if self.edit_entry is not None:
            return
        self.undo()
        return "break"

    def _on_ctrl_y(self, _event):
        if self.edit_entry is not None:
            return
        self.redo()
        return "break"

    # ---------- Páginas: agregar / eliminar / extraer / girar ----------
    def _hint_move_pages(self):
        self.set_status("↕ Para mover una hoja: en las miniaturas de "
                        "la izquierda, arrastra la hoja a su nueva "
                        "posición y suéltala ahí. Si la arrastras "
                        "hasta arriba, sobre otra pestaña se copia "
                        "a ese PDF y sobre el ＋ se crea un PDF "
                        "nuevo con esa hoja.")

    def _choose_position(self, title):
        """Pregunta dónde van las hojas nuevas. Devuelve el índice
        de inserción o None si cancela."""
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return None
        return _run_choice_dialog(
            self, title, "¿Dónde pongo las hojas nuevas?",
            [("Al principio del documento", 0, "prev"),
             (f"Después de esta hoja (página {self.pageno + 1})",
              self.pageno + 1, "insert"),
             ("Al final del documento", len(self.doc), "append")],
            kind="pages")

    def _after_page_change(self, goto, msg):
        self.pageno = min(max(goto, 0), len(self.doc) - 1)
        self.results = []
        self.result_index = -1
        self.highlight = None
        self.results_list.delete(0, tk.END)
        self.counter.config(text="")
        self.show_page(reset_scroll=True)
        self.after_idle(self.build_thumbnails)
        self.set_status(msg)

    def insert_pdf_dialog(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        path = filedialog.askopenfilename(
            title="Elige el PDF cuyas hojas vas a insertar",
            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        at = self._choose_position("Insertar páginas de otro PDF")
        if at is None:
            return
        try:
            self.push_undo()
            n = pdfcore.insert_pdf_pages(self.doc, path, at)
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo insertar:\n{exc}")
            return
        self._after_page_change(
            at, f"➕ Se insertaron {n} hojas de "
                f"{os.path.basename(path)}. Ahora son "
                f"{len(self.doc)} hojas. Guarda con «💾 Guardar». "
                f"Ctrl+Z deshace.")

    def append_pdf_dialog(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        path = filedialog.askopenfilename(
            title="Elige el PDF que va completo al final",
            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            self.push_undo()
            first = len(self.doc)
            n = pdfcore.append_pdf(self.doc, path)
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo agregar:\n{exc}")
            return
        self._after_page_change(
            first, f"📎 Se agregó {os.path.basename(path)} completo "
                   f"al final ({n} hojas). Ahora son {len(self.doc)} "
                   f"hojas. Guarda con «💾 Guardar». Ctrl+Z deshace.")

    def insert_blank_dialog(self):
        at = self._choose_position("Insertar hoja en blanco")
        if at is None:
            return
        rect = self.doc[self.pageno].rect
        self.push_undo()
        pdfcore.insert_blank_page(self.doc, at, rect.width, rect.height)
        self._after_page_change(
            at, f"⬜ Hoja en blanco insertada como página {at + 1}. "
                f"Ahora son {len(self.doc)} hojas. Guarda con "
                f"«💾 Guardar». Ctrl+Z deshace.")

    def delete_current_page(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        if len(self.doc) <= 1:
            messagebox.showinfo(
                APP_NAME, "El documento tiene una sola hoja; "
                          "no se puede eliminar.")
            return
        if not messagebox.askyesno(
                APP_NAME,
                f"¿Eliminar la página {self.pageno + 1} de "
                f"{len(self.doc)}?\n\nPuedes deshacerlo con "
                f"«↩ Deshacer» o Ctrl+Z."):
            return
        gone = self.pageno
        self.push_undo()
        pdfcore.delete_page(self.doc, gone)
        self._after_page_change(
            min(gone, len(self.doc) - 1),
            f"🗑 Página {gone + 1} eliminada. Quedan {len(self.doc)} "
            f"hojas. Guarda con «💾 Guardar». Ctrl+Z deshace.")

    def extract_current_page(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        out = filedialog.asksaveasfilename(
            title=f"Guardar la página {self.pageno + 1} como PDF",
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        try:
            pdfcore.extract_page(self.doc, self.pageno, out)
            self.set_status(f"📄 Página {self.pageno + 1} extraída "
                            f"a: {out}")
            messagebox.showinfo(APP_NAME, f"Hoja extraída:\n{out}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo extraer:\n{exc}")

    def rotate_current_page(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        self.push_undo()
        pdfcore.rotate_page(self.doc, self.pageno, 90)
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self.set_status(f"🔄 Página {self.pageno + 1} girada 90°. "
                        f"Guarda con «💾 Guardar». Ctrl+Z deshace.")

    def reorder_page(self, from_index, to_index):
        """Mueve una hoja a otra posición (arrastre de miniatura)."""
        if not self.doc or from_index == to_index:
            return False
        self.push_undo()
        pdfcore.move_page(self.doc, from_index, to_index)
        self._after_page_change(
            to_index,
            f"↕ La hoja {from_index + 1} ahora es la hoja "
            f"{to_index + 1}. Guarda con «💾 Guardar». Ctrl+Z deshace.")
        return True

    # ---------- Copiar / pegar HOJA completa ----------
    def _page_label(self, pageno):
        name = os.path.basename(self.path) if self.path else \
            "este PDF"
        return f"hoja {pageno + 1} de {name}"

    def copy_page(self, pageno=None):
        """Copia la hoja completa (tal cual, vectorial) al
        portapapeles interno. Sobrevive al cambiar de pestana."""
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        self._commit_inline_edit()
        if pageno is None:
            pageno = self.pageno
        pageno = min(max(int(pageno), 0), len(self.doc) - 1)
        try:
            data = pdfcore.copy_page_bytes(self.doc, pageno)
        except Exception as exc:
            messagebox.showerror(APP_NAME,
                                 f"No se pudo copiar la hoja:\n{exc}")
            return False
        self._clip_kind = "page"
        self._clip_seq = _clipboard_sequence()
        self.page_clipboard = {"data": data,
                               "label": self._page_label(pageno)}
        self.set_status(
            f"📋 Copiada la {self.page_clipboard['label']} "
            f"completa, tal cual. Cambia a otro PDF (o quédate "
            f"aquí) y pulsa «📌 Pegar hoja» o Ctrl+V.")
        return True

    def paste_page(self, at_index=None):
        """Pega la hoja copiada en el PDF actual. Sin at_index
        va despues de la hoja actual."""
        if not self.doc:
            messagebox.showinfo(
                APP_NAME, "Primero abre un PDF, o usa «Pegar en "
                          "PDF nuevo».")
            return False
        if not self.page_clipboard:
            self.set_status(
                "📋 Primero copia una hoja: «Copiar hoja "
                "completa», Ctrl+C o clic derecho en la "
                "miniatura.")
            return False
        self._commit_inline_edit()
        at = self.pageno + 1 if at_index is None else at_index
        label = self.page_clipboard["label"]
        try:
            self.push_undo()
            at = pdfcore.paste_page_bytes(
                self.doc, self.page_clipboard["data"], at)
        except Exception as exc:
            self._rollback_push()
            messagebox.showerror(APP_NAME,
                                 f"No se pudo pegar la hoja:\n{exc}")
            return False
        self._after_page_change(
            at, f"📌 Hoja pegada: la {label} ahora es la hoja "
                f"{at + 1} de este PDF ({len(self.doc)} hojas). "
                f"Guarda con «💾 Guardar». Ctrl+Z deshace.")
        return True

    def paste_page_new_pdf(self):
        """Pega la hoja copiada en un PDF nuevo, en su pestana."""
        if not self.page_clipboard:
            self.set_status(
                "📋 Primero copia una hoja: «Copiar hoja "
                "completa», Ctrl+C o clic derecho en la "
                "miniatura.")
            return False
        import pymupdf
        doc = pymupdf.open(stream=self.page_clipboard["data"],
                           filetype="pdf")
        label = self.page_clipboard["label"]
        self._add_tab(doc, path=None, name="PDF nuevo (hoja pegada)",
                      dirty=True)
        self.set_status(
            f"🆕 PDF nuevo creado con la {label}. Guárdalo con "
            f"«💾 Guardar como» (Ctrl+S) para darle nombre.")
        return True

    def create_new_pdf_from_page(self, pageno):
        """Arrastrar hoja al + : PDF nuevo con solo esa hoja."""
        if not self.doc:
            return False
        self._commit_inline_edit()
        pageno = min(max(int(pageno), 0), len(self.doc) - 1)
        label = self._page_label(pageno)
        try:
            doc = pdfcore.new_doc_from_page(self.doc, pageno)
        except Exception as exc:
            messagebox.showerror(APP_NAME,
                                 f"No se pudo crear el PDF:\n{exc}")
            return False
        self._add_tab(doc, path=None,
                      name=f"Nuevo PDF - hoja {pageno + 1}",
                      dirty=True)
        self.set_status(
            f"🆕 PDF nuevo creado con la {label} (copia: el PDF "
            f"original conserva su hoja). Guárdalo con "
            f"«💾 Guardar como» (Ctrl+S).")
        return True

    def copy_page_to_tab(self, pageno, dest_index):
        """Arrastrar hoja a otra pestana: se COPIA al final de
        ese PDF (el original no pierde su hoja). Entra en el
        deshacer y en el aviso sin guardar del destino."""
        if not self.doc or not (0 <= dest_index < len(self.tabs)):
            return False
        if dest_index == self.current_tab:
            return False
        self._commit_inline_edit()
        pageno = min(max(int(pageno), 0), len(self.doc) - 1)
        label = self._page_label(pageno)
        try:
            data = pdfcore.copy_page_bytes(self.doc, pageno)
        except Exception as exc:
            messagebox.showerror(APP_NAME,
                                 f"No se pudo copiar la hoja:\n{exc}")
            return False
        self._save_tab_state()
        source_index = self.current_tab
        dest = self.tabs[dest_index]
        dest_doc = dest["doc"]
        # Foto del destino ANTES de tocarlo: si algo falla a
        # mitad, se restaura tal cual y ningun documento se
        # pierde ni queda a medias.
        try:
            snapshot = dest_doc.tobytes(garbage=3, deflate=True)
        except Exception as exc:
            messagebox.showerror(
                APP_NAME,
                f"No se pudo copiar la hoja:\n{exc}\n\n"
                f"Tus documentos quedaron intactos.")
            return False
        saved = {k: dest.get(k) for k in
                 ("pageno", "results", "result_index", "highlight",
                  "result_labels", "counter_text", "redo_stack",
                  "_state_counter", "_state_id")}
        try:
            # Deshacer del destino: la misma foto de antes
            dest["undo_stack"].append((snapshot, dest["_state_id"]))
            del dest["undo_stack"][:-30]
            dest["redo_stack"] = []
            dest["_state_counter"] += 1
            dest["_state_id"] = dest["_state_counter"]
            at = pdfcore.paste_page_bytes(dest_doc, data,
                                          len(dest_doc))
            dest["pageno"] = at
            dest["results"] = []
            dest["result_index"] = -1
            dest["highlight"] = None
            dest["result_labels"] = []
            dest["counter_text"] = ""
            dest_name = self._tab_title(dest).rstrip(" *")
            self._activate_tab(dest_index)
        except Exception as exc:
            # Restaurar destino y regresar a la pestana origen
            import pymupdf
            try:
                dest["doc"] = pymupdf.open(stream=snapshot,
                                           filetype="pdf")
            except Exception:
                pass
            dest.update(saved)
            if dest["undo_stack"] and \
                    dest["undo_stack"][-1][0] is snapshot:
                dest["undo_stack"].pop()
            try:
                self.current_tab = -1
                self._activate_tab(source_index)
            except Exception:
                pass
            messagebox.showerror(
                APP_NAME,
                f"No se pudo copiar la hoja:\n{exc}\n\n"
                f"Tus documentos quedaron intactos, sin cambios.")
            return False
        self.set_status(
            f"📋 La {label} se copió al final de «{dest_name}»: "
            f"ahora es su hoja {at + 1} de {len(dest['doc'])}. "
            f"Guarda ese PDF con «💾 Guardar». Ctrl+Z deshace.")
        return True

    def copy_page_as_image(self, pageno=None):
        """Copia la hoja como IMAGEN al portapapeles de Windows
        (para pegarla en Word). La copia vectorial para pegar
        en PDFs es «Copiar hoja completa»."""
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        if pageno is None:
            pageno = self.pageno
        pageno = min(max(int(pageno), 0), len(self.doc) - 1)
        if sys.platform != "win32":
            self.set_status(
                "🖼 Copiar hoja como imagen es para el "
                "portapapeles de Windows; en este sistema usa "
                "«Copiar hoja completa» para pegar en PDFs.")
            return False
        try:
            img = pdfcore.page_image(self.doc, pageno, dpi=200)
            ok = _copy_image_to_windows_clipboard(img)
        except Exception as exc:
            ok = False
            messagebox.showerror(
                APP_NAME, f"No se pudo copiar la imagen:\n{exc}")
        if ok:
            self._clip_kind = None
            self._clip_seq = _clipboard_sequence()
            self.set_status(
                f"🖼 Hoja {pageno + 1} copiada como imagen: "
                f"pégala en Word con Ctrl+V, o aquí mismo en "
                f"la hoja.")
        return ok

    def _focus_is_text(self):
        try:
            return isinstance(self.focus_get(),
                              (tk.Entry, tk.Text, ttk.Combobox))
        except Exception:
            return False

    def _on_ctrl_d(self, _event):
        if self._focus_is_text() or self.edit_entry is not None:
            return
        if self.doc and self._selected_object():
            self.duplicate_selected_object()
            return "break"

    def _on_ctrl_x(self, _event):
        if self._focus_is_text() or self.edit_entry is not None:
            return
        if self.region_sel and self.doc:
            self.cut_region()
            return "break"
        if self.doc and self._selected_object():
            self.cut_selected_object()
            return "break"

    def _on_ctrl_c(self, _event):
        # En campos de texto Ctrl+C sigue copiando texto normal
        if self._focus_is_text() or self.edit_entry is not None:
            return
        if self.region_sel and self.doc:
            self.copy_region()
            return "break"
        if self.doc and self._selected_object():
            self.copy_selected_object()
            return "break"
        # Con texto marcado en azul, Ctrl+C copia ESE texto;
        # sin seleccion, copia la hoja completa.
        if self.text_selection and self.text_selection.get("text"):
            self.copy_selected_text()
            return "break"
        if self.doc:
            self.copy_page()
            return "break"

    def _on_ctrl_v(self, _event):
        """Ctrl+V pega LO ULTIMO COPIADO, en este orden:
        1. Si despues de copiar hoja/region/texto aqui copiaste
           algo fuera (imagen o texto de otro lado), manda eso:
           imagen -> objeto movible, texto -> caja transparente.
        2. Si no, manda lo copiado aqui: region, hoja o texto.
        3. Sin copia interna, imagen o texto del sistema."""
        if self._focus_is_text() or self.edit_entry is not None:
            return
        if not self.doc:
            return
        seq = _clipboard_sequence()
        copied_outside = seq is not None and \
            self._clip_seq is not None and seq != self._clip_seq
        if copied_outside or not self._clip_kind:
            if self.paste_clipboard(quiet=True):
                return "break"
            if copied_outside:
                self.set_status(
                    "📌 Lo último copiado no es imagen ni texto "
                    "para pegar en la hoja.")
                return "break"
        if self._clip_kind == "object" and self._object_clipboard:
            self.paste_object()
            return "break"
        if self._clip_kind == "region" and self.region_clipboard:
            self.paste_region()
            return "break"
        if self._clip_kind == "page" and self.page_clipboard:
            self.paste_page()
            return "break"
        if self._clip_kind == "text":
            if self.paste_clipboard(quiet=True):
                return "break"
        if self.region_clipboard:
            self.paste_region()
            return "break"
        if self.page_clipboard:
            self.paste_page()
            return "break"
        self.set_status(
            "📌 No hay nada para pegar: copia una imagen o un "
            "texto de otro lado, o una región u hoja aquí, y "
            "pulsa Ctrl+V.")
        return "break"

    # ---------- Pegar imagen / texto del portapapeles ----------
    def paste_clipboard(self, point=None, img=None, text=None,
                        quiet=False):
        """Pega lo que traiga el portapapeles del sistema en la
        hoja actual: imagen como objeto movible, o texto como
        caja transparente multilinea con el formato de la
        barra. img/text se pueden inyectar para pruebas."""
        if not self.doc:
            if not quiet:
                messagebox.showinfo(APP_NAME,
                                    "Primero abre un PDF.")
            return False
        if img is None and text is None:
            img = _grab_clipboard_image()
            if img is None:
                try:
                    text = self.clipboard_get()
                except Exception:
                    text = None
        if img is not None:
            return self.paste_clipboard_image(img, point)
        if text and text.strip():
            return self.paste_clipboard_text(text, point)
        if not quiet:
            self.set_status(
                "📌 El portapapeles no trae imagen ni texto: "
                "copia una imagen o un texto de otro lado "
                "(Ctrl+C) y luego pega con Ctrl+V o el botón "
                "«📌 Pegar imagen/texto».")
        return False

    def paste_clipboard_image(self, img, point=None):
        """Imagen copiada de otro lado -> objeto movible y
        redimensionable en la hoja, centrado (o en el punto del
        clic derecho). Se guarda como imagen normal, sin sello."""
        import io
        self._commit_inline_edit()
        if img.mode in ("RGBA", "LA") or \
                (img.mode == "P" and "transparency" in img.info):
            img = img.convert("RGBA")
        elif img.mode != "RGB":
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "PNG")
        png = buf.getvalue()
        pr = self.doc[self.pageno].rect
        # Tamano a 96 dpi, sin pasar del 80% de la hoja
        w = img.width * 72.0 / 96.0
        h = img.height * 72.0 / 96.0
        scale = min(1.0, pr.width * 0.8 / max(w, 1),
                    pr.height * 0.8 / max(h, 1))
        w, h = max(w * scale, 20), max(h * scale, 20)
        if point is None:
            point = ((pr.width - w) / 2, (pr.height - h) / 2)
        self.push_undo()
        try:
            xref, _rect = pdfcore.paste_region(
                self.doc, self.pageno, point, png, w, h,
                title=pdfcore.IMAGE_TITLE)
        except Exception as exc:
            self._rollback_push()
            messagebox.showerror(
                APP_NAME, f"No se pudo pegar la imagen:\n{exc}")
            return False
        self.selected_region_obj = (self.pageno, xref)
        self.region_sel = None
        self.selected_textbox = None
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        self._draw_region_obj_selection()
        self.set_status(
            "🖼 Imagen pegada y seleccionada: arrástrala para "
            "moverla, tira de cualquier esquina para cambiar tamaño, "
            "Supr para borrarla. Ctrl+Z deshace. Guarda con "
            "«💾 Guardar», sin sello ni marca.")
        return True

    def paste_clipboard_text(self, text, point=None):
        """Texto copiado de otro lado -> caja transparente,
        movible, multilinea (conserva saltos de linea), con el
        formato actual de la barra (fuente, tamano, color,
        alineacion incluido justificado)."""
        text = (text or "").replace("\r\n", "\n") \
            .replace("\r", "\n").strip("\n")
        if not text.strip():
            self.set_status("📌 No hay texto copiado para pegar.")
            return False
        self._commit_inline_edit()
        fmt = self._current_format()
        pr = self.doc[self.pageno].rect
        size = float(fmt.get("size", 12) or 12)
        longest = max((len(ln) for ln in text.split("\n")),
                      default=0)
        width = min(max(longest * size * 0.52 + 16, 200),
                    pr.width - 72)
        if fmt.get("align") == "justify":
            width = max(width, min(360, pr.width - 72))
        if point is None:
            point = (max((pr.width - width) / 2, 36), 72)
        point = (min(max(point[0], 0), max(pr.width - width, 0)),
                 min(max(point[1], 0), pr.height - 60))
        self.push_undo()
        try:
            xref, _rect = pdfcore.add_text_box(
                self.doc, self.pageno, point, text, fmt=fmt,
                width_pt=width, fit_to_text=True)
        except Exception as exc:
            self._rollback_push()
            messagebox.showerror(
                APP_NAME, f"No se pudo pegar el texto:\n{exc}")
            return False
        self.selected_textbox = (self.pageno, xref)
        self.selected_region_obj = None
        self.region_sel = None
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        self._draw_textbox_selection()
        self.canvas.focus_set()
        self.canvas.config(cursor="fleur")
        self.set_status(
            "📌 Texto pegado como caja transparente y movible, "
            "con el formato de la barra: arrástrala donde "
            "quieras, doble clic para editarla, Supr para "
            "borrarla. Ctrl+Z deshace. Guarda con "
            "«💾 Guardar», sin sello ni marca.")
        return True

    # ---------- Pestanas de PDFs abiertos ----------
    _TAB_FIELDS = ("doc", "path", "pageno", "zoom", "results",
                   "result_index", "highlight", "undo_stack",
                   "redo_stack", "_state_counter", "_state_id",
                   "_saved_state_id", "selected_shape")

    def _save_tab_state(self):
        if 0 <= self.current_tab < len(self.tabs):
            tab = self.tabs[self.current_tab]
            for f in self._TAB_FIELDS:
                tab[f] = getattr(self, f)
            try:
                tab["search_query"] = self.search_entry.get()
                tab["result_labels"] = list(
                    self.results_list.get(0, tk.END))
                tab["counter_text"] = self.counter.cget("text")
            except Exception:
                pass

    def _load_tab_state(self, tab):
        for f in self._TAB_FIELDS:
            setattr(self, f, tab[f])
        self.results_list.delete(0, tk.END)
        for label in tab.get("result_labels", []):
            self.results_list.insert(tk.END, label)
        self.counter.config(text=tab.get("counter_text", ""))
        self.search_entry.delete(0, tk.END)
        self.search_entry.insert(0, tab.get("search_query", ""))
        if 0 <= self.result_index < len(self.results):
            self.results_list.selection_set(self.result_index)

    def _tab_title(self, tab):
        name = os.path.basename(tab["path"]) if tab.get("path") \
            else tab.get("name") or "Sin nombre"
        if tab is self.tabs[self.current_tab] if \
                0 <= self.current_tab < len(self.tabs) else False:
            dirty = self.dirty
        else:
            dirty = tab.get("_state_id") != tab.get("_saved_state_id")
        return name + (" *" if dirty else "")

    def _rebuild_tabs_bar(self):
        """Pestanas de PDFs que NUNCA se salen de la ventana:
        el nombre se acorta segun cuantas haya y el ancho, y si
        ni asi caben, las que sobran van a un menu «» y el boton
        + siempre queda visible. Antes con varios PDFs de nombre
        largo las ultimas pestanas y el + desaparecian."""
        if self.tabs_bar is None:
            return
        for child in self.tabs_bar.winfo_children():
            child.destroy()
        self._tab_frames = []
        self._plus_button = None
        if not self.tabs:
            tk.Label(self.tabs_bar, text="Sin PDFs abiertos",
                     font=FONT_SMALL, bg=TAB_BG, fg=MUTED).pack(
                         side=tk.LEFT, padx=6, pady=2)
        n = len(self.tabs)
        win_w = self.winfo_width()
        if win_w < 200:
            win_w = 1420
        self._tabs_bar_w = win_w
        avail = win_w - 60          # boton + y margenes
        # Ancho estimado de una pestana: icono + cerrar + texto.
        # Se acorta el nombre hasta que todas quepan (min 8
        # letras); si ni asi, se muestran las que quepan.
        max_chars = 34
        if n:
            per_tab = avail // n
            max_chars = max(8, min(34, (per_tab - 74) // 8))
        tab_w_est = 74 + max_chars * 8
        visible = list(range(n))
        hidden = []
        if n and tab_w_est * n > avail:
            # Con menu de sobrantes se puede dar mas nombre a las
            # visibles (16 letras) en vez de puros "documen...".
            max_chars = 16
            tab_w_est = 74 + max_chars * 8
            fit = max(1, (avail - 55) // tab_w_est)
            # La activa siempre visible, con sus vecinas
            start = min(max(self.current_tab - fit // 2, 0),
                        max(n - fit, 0))
            visible = list(range(start, min(start + fit, n)))
            hidden = [i for i in range(n) if i not in visible]
        for i in visible:
            tab = self.tabs[i]
            active = (i == self.current_tab)
            bg = PANEL_BG if active else TAB_INACTIVE
            frame = tk.Frame(
                self.tabs_bar, bg=bg, highlightthickness=1,
                highlightbackground=ACCENT if active else BORDER)
            frame.pack(side=tk.LEFT, padx=(3, 0), pady=(2, 0))
            self._tab_frames.append((frame, i))
            title = self._tab_title(tab)
            if len(title) > max_chars:
                title = title[:max_chars - 1] + "…"
            tk.Button(frame, text=" " + title,
                      image=self._icon("doc", 14), compound=tk.LEFT,
                      font=("Segoe UI", 9, "bold") if active
                      else FONT_SMALL,
                      bg=bg, fg=ACCENT_DARK if active else TEXT,
                      activebackground=ACCENT_SOFT,
                      activeforeground=ACCENT_DARK,
                      relief=tk.FLAT, bd=0, padx=6, pady=2,
                      cursor="hand2",
                      command=lambda i=i: self._activate_tab(i)).pack(
                          side=tk.LEFT)
            tk.Button(frame, text="✕", font=FONT_SMALL, bg=bg,
                      fg=MUTED, activebackground=ACCENT_SOFT,
                      activeforeground=ACCENT_DARK,
                      relief=tk.FLAT, bd=0, padx=4, pady=2,
                      cursor="hand2",
                      command=lambda i=i: self.close_tab(i)).pack(
                          side=tk.LEFT)
        if hidden:
            btn = tk.Button(
                self.tabs_bar, text=f"» {len(hidden)}",
                font=("Segoe UI", 9, "bold"), bg=TAB_BG,
                fg=ACCENT_DARK, relief=tk.FLAT, bd=0, padx=7,
                pady=1, cursor="hand2",
                activebackground=ACCENT_SOFT)
            btn.pack(side=tk.LEFT, padx=3, pady=(2, 0))

            def _overflow_menu(event=None, hidden=hidden, btn=btn):
                menu = tk.Menu(self, tearoff=0, font=FONT)
                for i in hidden:
                    menu.add_command(
                        label=self._tab_title(self.tabs[i]),
                        command=lambda i=i: self._activate_tab(i))
                menu.tk_popup(btn.winfo_rootx(),
                              btn.winfo_rooty() + btn.winfo_height())
            btn.config(command=_overflow_menu)
        self._plus_button = tk.Button(
            self.tabs_bar, text="＋", font=("Segoe UI", 11, "bold"),
            bg=TAB_BG, fg=ACCENT_DARK, relief=tk.FLAT, bd=0,
            padx=8, pady=1, cursor="hand2",
            activebackground=ACCENT_SOFT,
            command=self.open_pdf)
        self._plus_button.pack(side=tk.LEFT, padx=3, pady=(2, 0))

    def _add_tab(self, doc, path=None, name=None, dirty=False):
        """Agrega un documento como pestana nueva y la activa.
        dirty=True: nace con cambios sin guardar (PDF nuevo
        creado desde una hoja), para que avise al cerrar."""
        self._commit_inline_edit()
        self._save_tab_state()
        self._state_counter += 1
        state_id = self._state_counter
        tab = {"doc": doc, "path": path, "name": name, "pageno": 0,
               "zoom": DEFAULT_ZOOM, "results": [], "result_index": -1,
               "highlight": None, "undo_stack": [], "redo_stack": [],
               "_state_counter": state_id, "_state_id": state_id,
               "_saved_state_id": state_id - 1 if dirty else state_id,
               "selected_shape": None, "search_query": "",
               "result_labels": [], "counter_text": ""}
        self.tabs.append(tab)
        self.current_tab = -1
        self._activate_tab(len(self.tabs) - 1)
        return tab

    def _activate_tab(self, index):
        if not (0 <= index < len(self.tabs)):
            return
        if index == self.current_tab and self.doc is not None:
            self._rebuild_tabs_bar()
            return
        self._commit_inline_edit()
        self.clear_text_selection()
        self._save_tab_state()
        self.current_tab = index
        self._load_tab_state(self.tabs[index])
        self._thumb_token += 1
        # Miniaturas de ESTE documento antes de mostrar la hoja:
        # si se dejan para despues, la hoja actual puede no
        # existir en la lista del documento anterior.
        self.build_thumbnails()
        self.show_page(reset_scroll=True)
        self._refresh_undo_buttons()
        self._refresh_dirty()
        self._rebuild_tabs_bar()
        self._update_ocr_banner()

    def close_tab(self, index):
        if not (0 <= index < len(self.tabs)):
            return False
        self._activate_tab(index)
        if not self._confirm_discard("cerrar esta pestaña"):
            self.set_status("Cierre cancelado: la pestaña sigue "
                            "abierta con sus cambios sin guardar.")
            return False
        tab = self.tabs.pop(index)
        try:
            if tab.get("doc"):
                tab["doc"].close()
        except Exception:
            pass
        self.current_tab = -1
        self.doc = None
        self.path = None
        if self.tabs:
            self._activate_tab(min(index, len(self.tabs) - 1))
        else:
            self._clear_viewer()
            self._rebuild_tabs_bar()
            self._refresh_dirty()
            self._hide_ocr_banner()
            self.set_status("Pestaña cerrada. Pulsa «＋» o «Abrir "
                            "PDF» para abrir otro documento.")
        return True

    def _clear_viewer(self):
        self._thumb_token += 1
        self.canvas.delete("all")
        self.canvas.create_text(
            420, 240, anchor=tk.CENTER, fill=ACCENT_DARK,
            font=("Segoe UI", 16, "bold"),
            text="CI GROUP PDF Editor\n\n"
                 "Pulsa «Abrir PDF» o el botón ＋ de las "
                 "pestañas\npara abrir uno o varios PDFs.")
        self._page_img_w, self._page_img_h = 840, 480
        self._apply_page_centering()
        self.page_label.config(text="Sin documento")
        self._refresh_zoom_ui()
        self.thumb_frames = []
        self.thumb_photos = {}
        self._thumb_tops = []
        self._thumb_heights = []
        self._thumb_total_h = 0
        self._draw_thumbnails()
        self.results_list.delete(0, tk.END)
        self.counter.config(text="")

    # ---------- Aviso OCR de escaneado ----------
    def _hide_ocr_banner(self):
        if self.ocr_banner is not None:
            self.ocr_banner.place_forget()
            self.ocr_banner.pack_forget()

    def _update_ocr_banner(self, force=False):
        # Imposible de perder: banner amarillo flotando sobre la
        # hoja mientras queden hojas escaneadas sin texto. Flota
        # (place sobre el visor) para NO empujar el cuerpo: antes
        # al cambiar entre un PDF escaneado y uno normal todo el
        # acomodo brincaba 42 px.
        scanned = pdfcore.scanned_pages(self.doc) if self.doc else []
        if scanned and not self._wide:
            self.ocr_banner_label.config(
                text=f"Este PDF tiene {len(scanned)} hoja(s) "
                     f"escaneada(s) sin texto: buscar puede dar 0. "
                     f"¿Reconocerlo con OCR?")
            self.ocr_banner.place(in_=self.viewer_panel, x=8, y=8,
                                  relwidth=1.0, width=-16)
            self.ocr_banner.lift()
        else:
            self._hide_ocr_banner()

    # ---------- Menu contextual de miniatura (clic derecho) ----------
    def _thumb_menu(self, event, pageno):
        if not self.doc:
            return "break"
        menu = tk.Menu(self, tearoff=0, font=FONT)
        total = len(self.doc)
        menu.add_command(label=f"👁 Ir a la hoja {pageno + 1}",
                         command=lambda: self.goto_page(pageno))
        menu.add_separator()
        menu.add_command(
            label="📋 Copiar hoja completa",
            command=lambda: self.copy_page(pageno))
        has_clip = bool(self.page_clipboard)
        menu.add_command(
            label="📌 Pegar hoja antes de esta",
            command=lambda: self.paste_page(pageno),
            state=tk.NORMAL if has_clip else tk.DISABLED)
        menu.add_command(
            label="📌 Pegar hoja después de esta",
            command=lambda: self.paste_page(pageno + 1),
            state=tk.NORMAL if has_clip else tk.DISABLED)
        menu.add_command(
            label="🆕 Pegar hoja en PDF nuevo",
            command=self.paste_page_new_pdf,
            state=tk.NORMAL if has_clip else tk.DISABLED)
        menu.add_command(
            label="🖼 Copiar hoja como imagen (para Word)",
            command=lambda: self.copy_page_as_image(pageno))
        menu.add_separator()
        menu.add_command(
            label="➕ Insertar páginas de otro PDF antes",
            command=lambda: self._insert_pdf_at(pageno))
        menu.add_command(
            label="➕ Insertar páginas de otro PDF después",
            command=lambda: self._insert_pdf_at(pageno + 1))
        menu.add_command(label="⬜ Hoja en blanco antes",
                         command=lambda: self._insert_blank_at(pageno))
        menu.add_command(label="⬜ Hoja en blanco después",
                         command=lambda: self._insert_blank_at(pageno + 1))
        menu.add_separator()
        menu.add_command(label="🔄 Girar esta hoja",
                         command=lambda: self._rotate_page_at(pageno))
        menu.add_command(label="📄 Extraer esta hoja",
                         command=lambda: self._extract_page_at(pageno))
        menu.add_command(label="⬆ Mover al principio",
                         command=lambda: self.reorder_page(pageno, 0),
                         state=tk.NORMAL if pageno > 0 else tk.DISABLED)
        menu.add_command(
            label="⬇ Mover al final",
            command=lambda: self.reorder_page(pageno, total - 1),
            state=tk.NORMAL if pageno < total - 1 else tk.DISABLED)
        menu.add_separator()
        menu.add_command(label="🗑 Eliminar esta hoja",
                         command=lambda: self._delete_page_at(pageno),
                         state=tk.NORMAL if total > 1 else tk.DISABLED)
        self.thumb_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def _insert_pdf_at(self, at):
        if not self.doc:
            return
        path = filedialog.askopenfilename(
            title="Elige el PDF cuyas hojas vas a insertar",
            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            self.push_undo()
            n = pdfcore.insert_pdf_pages(self.doc, path, at)
        except Exception as exc:
            self._rollback_push()
            messagebox.showerror(APP_NAME, f"No se pudo insertar:\n{exc}")
            return
        self._after_page_change(
            at, f"➕ Se insertaron {n} hojas de "
                f"{os.path.basename(path)}. Guarda con «💾 Guardar». "
                f"Ctrl+Z deshace.")

    def _insert_blank_at(self, at):
        if not self.doc:
            return
        rect = self.doc[min(at, len(self.doc) - 1)].rect
        self.push_undo()
        pdfcore.insert_blank_page(self.doc, at, rect.width, rect.height)
        self._after_page_change(
            at, f"⬜ Hoja en blanco insertada como página {at + 1}. "
                f"Guarda con «💾 Guardar». Ctrl+Z deshace.")

    def _rotate_page_at(self, pageno):
        if not self.doc:
            return
        self.push_undo()
        pdfcore.rotate_page(self.doc, pageno, 90)
        self.pageno = pageno
        self.show_page()
        self._refresh_thumbnail(pageno)
        self.set_status(f"🔄 Página {pageno + 1} girada 90°. "
                        f"Guarda con «💾 Guardar». Ctrl+Z deshace.")

    def _extract_page_at(self, pageno):
        if not self.doc:
            return
        out = filedialog.asksaveasfilename(
            title=f"Guardar la página {pageno + 1} como PDF",
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        try:
            pdfcore.extract_page(self.doc, pageno, out)
            self.set_status(f"📄 Página {pageno + 1} extraída a: {out}")
            messagebox.showinfo(APP_NAME, f"Hoja extraída:\n{out}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo extraer:\n{exc}")

    def _delete_page_at(self, pageno):
        if not self.doc or len(self.doc) <= 1:
            return
        if not messagebox.askyesno(
                APP_NAME,
                f"¿Eliminar la página {pageno + 1} de "
                f"{len(self.doc)}?\n\nPuedes deshacerlo con "
                f"«↩ Deshacer» o Ctrl+Z."):
            return
        self.push_undo()
        pdfcore.delete_page(self.doc, pageno)
        self._after_page_change(
            min(pageno, len(self.doc) - 1),
            f"🗑 Página {pageno + 1} eliminada. Quedan "
            f"{len(self.doc)} hojas. Guarda con «💾 Guardar». "
            f"Ctrl+Z deshace.")

    # ---------- Documento ----------
    def open_pdf(self):
        """Abrir uno o VARIOS PDFs a la vez: en el selector se
        marcan con Ctrl+clic o Shift+clic y cada uno abre en
        su pestana. Si uno esta danado, avisa cual y abre los
        demas."""
        paths = filedialog.askopenfilenames(
            title="Abrir PDF (puedes elegir varios con Ctrl+clic)",
            filetypes=[("PDF", "*.pdf")])
        if not paths:
            return
        opened, failed = 0, []
        for path in paths:
            if self.open_pdf_path(path, quiet=len(paths) > 1):
                opened += 1
            else:
                failed.append(os.path.basename(path))
        if len(paths) > 1:
            if failed:
                messagebox.showwarning(
                    APP_NAME,
                    f"Se abrieron {opened} de {len(paths)} PDFs.\n\n"
                    f"No se pudieron abrir (dañados o con "
                    f"contraseña):\n" +
                    "\n".join(f"• {name}" for name in failed))
            self.set_status(
                f"📂 Se abrieron {opened} PDF(s), cada uno en su "
                f"pestaña." +
                (f" No abrieron: {', '.join(failed)}."
                 if failed else ""))

    def open_pdf_path(self, path, quiet=False):
        """Abre un PDF en una pestana nueva. Si ya esta abierto,
        salta a su pestana. Un PDF corrupto o con contrasena da
        mensaje claro y NO deja la pantalla en blanco ni cierra
        los demas documentos."""
        path = os.path.abspath(path)
        for i, tab in enumerate(self.tabs):
            if tab.get("path") and \
                    os.path.abspath(tab["path"]) == path:
                self._activate_tab(i)
                self.set_status(f"📄 Ese PDF ya estaba abierto: "
                                f"{os.path.basename(path)}")
                return True
        try:
            doc = pdfcore.open_pdf(path)
            if len(doc) == 0:
                doc.close()
                raise ValueError("el archivo no tiene páginas")
            if getattr(doc, "needs_pass", False):
                doc.close()
                if not quiet:
                    messagebox.showwarning(
                        APP_NAME,
                        f"«{os.path.basename(path)}» tiene "
                        f"contraseña.\nQuítasela en el programa "
                        f"donde lo creaste y vuelve a abrirlo aquí.")
                return False
            # Probar render de la primera hoja antes de aceptarlo
            pdfcore.render_thumbnail(doc, 0, 60)
        except Exception as exc:
            if not quiet:
                messagebox.showerror(
                    APP_NAME,
                    f"No se pudo abrir "
                    f"«{os.path.basename(path)}».\nPuede estar "
                    f"dañado o no ser un PDF válido.\n\n"
                    f"Detalle: {exc}")
            self.set_status(f"❌ No se pudo abrir "
                            f"{os.path.basename(path)}; tus demás "
                            f"pestañas siguen abiertas.")
            return False
        self._commit_inline_edit()
        self._save_tab_state()
        self._state_counter += 1
        tab = {"doc": doc, "path": path, "pageno": 0, "zoom": DEFAULT_ZOOM,
               "results": [], "result_index": -1, "highlight": None,
               "undo_stack": [], "redo_stack": [],
               "_state_counter": self._state_counter,
               "_state_id": self._state_counter,
               "_saved_state_id": self._state_counter,
               "selected_shape": None, "search_query": "",
               "result_labels": [], "counter_text": ""}
        self.tabs.append(tab)
        self.current_tab = -1
        self._activate_tab(len(self.tabs) - 1)
        scanned = not pdfcore.doc_has_text(doc)
        self.set_status(
            f"✅ Abierto: {os.path.basename(path)} "
            f"({len(doc)} páginas) en su pestaña. "
            + ("Es escaneado: arriba tienes el botón para "
               "reconocer el texto con OCR." if scanned else
               "Busca a la derecha o salta de hoja con las "
               "miniaturas."))
        return True

    def show_page(self, reset_scroll=False):
        if not self.doc:
            self._clear_viewer()
            return
        self._cancel_inline_edit()
        self.pageno = min(max(self.pageno, 0), len(self.doc) - 1)
        try:
            img, real_zoom = self._render_cached(self.pageno, self.zoom)
            # Si el render se topo por pixeles, el zoom de pantalla
            # ES el real: si no, clics y resaltados no coinciden
            # con la imagen y la hoja puede verse corrida/en blanco.
            self.zoom = real_zoom
        except Exception as exc:
            # Nunca pantalla en blanco muda: mensaje + reintentar
            self.canvas.delete("all")
            self.canvas.create_rectangle(
                0, 0, 840, 480, fill=CANVAS_BG, outline="")
            self.canvas.create_text(
                420, 200, anchor=tk.CENTER, fill="white",
                font=("Segoe UI", 13, "bold"), width=760,
                text=f"⚠ No se pudo mostrar la página "
                     f"{self.pageno + 1}.\n{exc}\n\n"
                     f"Prueba otra hoja en las miniaturas o "
                     f"cierra esta pestaña.")
            retry = tk.Button(
                self.canvas, text="🔄 Reintentar mostrar la hoja",
                font=FONT_BIG, bg=ACCENT, fg="white",
                activebackground=ACCENT_DARK, relief=tk.FLAT,
                padx=16, pady=8, cursor="hand2",
                command=lambda: self.show_page(reset_scroll=True))
            self.canvas.create_window(420, 300, window=retry)
            self._page_img_w, self._page_img_h = 840, 480
            self._apply_page_centering()
            self.canvas.yview_moveto(0)
            self.page_label.config(
                text=f"Hoja {self.pageno + 1} de {len(self.doc)}")
            return
        if self.highlight and self.highlight[0] == self.pageno:
            img = pdfcore.draw_highlight(img, self.highlight[1],
                                         self.zoom)
        # Centro horizontal que se estaba viendo, como fraccion
        # del ancho de la hoja anterior: al cambiar zoom o
        # refrescar tras editar se conserva ese centro y la
        # hoja no salta; si la hoja cabe, queda centrada sola.
        center_frac = None
        if not reset_scroll and self._page_img_w:
            cw_old = max(self.canvas.winfo_width(), 1)
            center_frac = (self._visible_left() + cw_old / 2.0) / \
                max(self._page_img_w, 1)
            center_frac = min(max(center_frac, 0.0), 1.0)
        self.photo = ImageTk.PhotoImage(img)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor=tk.NW, image=self.photo)
        self._page_img_w, self._page_img_h = img.width, img.height
        # CAUSA DEL BLANCO en PDFs largos: el scroll quedaba donde
        # estaba en la hoja anterior (ej. hasta abajo, donde la
        # poliza ya es papel blanco) y la hoja nueva se veia vacia.
        # Al cambiar de hoja/pestana se regresa arriba y la hoja
        # queda CENTRADA (nunca pegada a la izquierda); en
        # refrescos de la misma hoja se conserva la vista,
        # acotada para nunca quedar fuera de la imagen.
        self._apply_page_centering(center_frac=center_frac)
        if reset_scroll:
            self.canvas.yview_moveto(0)
        else:
            ch = max(self.canvas.winfo_height(), 1)
            max_y = max(0.0, 1.0 - ch / max(img.height, 1))
            if self.canvas.yview()[0] > max_y:
                self.canvas.yview_moveto(max_y)
        self.page_label.config(
            text=f"Hoja {self.pageno + 1} de {len(self.doc)}")
        self._refresh_zoom_ui()
        self._mark_current_thumb()
        self._draw_shape_selection()
        self._draw_textbox_selection()
        self._draw_text_selection()
        self._draw_region_selection()
        self._draw_region_obj_selection()
        self._schedule_prefetch()

    def _render_cached(self, pageno, zoom):
        key = (id(self.doc), self._state_id, pageno, round(zoom, 3))
        hit = self._render_cache.get(key)
        if hit is not None:
            return hit
        img, real_zoom = pdfcore.render_page(self.doc, pageno, zoom)
        # Cache chica tipo LRU: hoja actual y vecinas; cambiar de
        # hoja ya vista es instantaneo y no se acumula memoria.
        self._render_cache[key] = (img, real_zoom)
        self._render_order.append(key)
        while len(self._render_order) > 7:
            old = self._render_order.pop(0)
            self._render_cache.pop(old, None)
        return img, real_zoom

    def _schedule_prefetch(self):
        # Precarga hoja anterior/siguiente en ratos libres, de una
        # en una y cancelable al cambiar de hoja/pestana.
        self._prefetch_token += 1
        token = self._prefetch_token
        doc, state, pageno, zoom = (self.doc, self._state_id,
                                    self.pageno, self.zoom)
        queue = [p for p in (pageno + 1, pageno - 1)
                 if doc and 0 <= p < len(doc)]
        def step():
            if token != self._prefetch_token or doc is not self.doc:
                return
            if not queue:
                return
            pno = queue.pop(0)
            key = (id(doc), state, pno, round(zoom, 3))
            if key not in self._render_cache:
                try:
                    img, rz = pdfcore.render_page(doc, pno, zoom)
                    self._render_cache[key] = (img, rz)
                    self._render_order.append(key)
                    while len(self._render_order) > 7:
                        old = self._render_order.pop(0)
                        self._render_cache.pop(old, None)
                except Exception:
                    pass
            if queue:
                self.after(40, step)
        if queue:
            self.after(60, step)

    def prev_page(self):
        if self.doc and self.pageno > 0:
            self.goto_page(self.pageno - 1)

    def next_page(self):
        if self.doc and self.pageno < len(self.doc) - 1:
            self.goto_page(self.pageno + 1)

    def set_zoom(self, delta):
        """Acercar/alejar un paso (botones +/-, Ctrl+rueda)."""
        factor = 1.25 if delta > 0 else 1 / 1.25
        self.set_zoom_to(self.zoom * factor)

    def set_zoom_to(self, zoom):
        zoom = min(max(float(zoom), 0.3), 4.0)
        if abs(zoom - self.zoom) < 0.001:
            self._refresh_zoom_ui()
            return
        self.zoom = zoom
        self.show_page()

    def _refresh_zoom_ui(self):
        """Deslizador y porcentaje reflejan el zoom real."""
        if getattr(self, "zoom_slider", None) is not None:
            self.zoom_slider.set_zoom(self.zoom)
        if getattr(self, "zoom_entry", None) is not None and \
                self.focus_get() is not self.zoom_entry:
            self.zoom_var.set(f"{round(self.zoom * 100)}%")

    def _zoom_slider_changed(self, zoom, final):
        # En vivo solo se mueve el porcentaje; al soltar (o tras
        # una pausa corta) se re-renderiza la hoja una sola vez.
        self.zoom_var.set(f"{round(zoom * 100)}%")
        if self._zoom_apply_job is not None:
            self.after_cancel(self._zoom_apply_job)
            self._zoom_apply_job = None
        if final:
            self.set_zoom_to(zoom)
        else:
            self._zoom_apply_job = self.after(
                180, lambda z=zoom: self.set_zoom_to(z))

    def _zoom_entry_apply(self):
        raw = self.zoom_var.get().strip().replace("%", "") \
            .replace(",", ".")
        try:
            pct = float(raw)
        except ValueError:
            self.set_status("Escribe el zoom como porcentaje, "
                            "ejemplo 125%.")
            self._refresh_zoom_ui()
            return
        self.set_zoom_to(pct / 100.0)
        self.canvas.focus_set()


    def save_as(self):
        """Guardar con nombre. Devuelve True si quedo guardado."""
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        self._commit_inline_edit()
        path = filedialog.asksaveasfilename(
            title="Guardar PDF como", defaultextension=".pdf",
            initialfile=os.path.basename(self.path) if self.path
            else "documento.pdf",
            filetypes=[("PDF", "*.pdf")])
        if not path:
            return False
        try:
            pdfcore.save_pdf(self.doc, path)
            # Desde ahora el documento ES ese archivo: Guardar
            # (Ctrl+S) sobrescribe ahi y ya no hay cambios
            # sin guardar.
            self.path = path
            self._mark_saved()
            self._save_tab_state()
            self._rebuild_tabs_bar()
            self.set_status(f"💾 Guardado: {path}")
            return True
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo guardar:\n{exc}")
            return False

    def save(self):
        """Guardar en el mismo archivo. Devuelve True si quedo
        guardado. Si el documento aun no tiene nombre, abre
        Guardar como."""
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        if not self.path:
            return self.save_as()
        self._commit_inline_edit()
        tmp = self.path + ".tmp"
        try:
            pdfcore.save_pdf(self.doc, tmp)
            self.doc.close()
            os.replace(tmp, self.path)
            self.doc = pdfcore.open_pdf(self.path)
            self._mark_saved()
            self.show_page()
            self.set_status(f"💾 Guardado: {self.path}")
            return True
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo guardar:\n{exc}")
            return False

    def protect_pdf(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        self._commit_inline_edit()
        pw = simpledialog.askstring(
            APP_NAME, "Contraseña para abrir el PDF protegido:",
            show="*", parent=self)
        if not pw:
            return
        pw2 = simpledialog.askstring(
            APP_NAME, "Repite la contraseña:", show="*", parent=self)
        if pw != pw2:
            messagebox.showerror(APP_NAME,
                                 "Las contraseñas no coinciden.")
            return
        out = filedialog.asksaveasfilename(
            title="Guardar PDF protegido", defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        try:
            pdfcore.save_pdf_password(self.doc, out, pw)
            self.set_status(f"🔒 PDF protegido guardado: {out}")
            messagebox.showinfo(
                APP_NAME,
                "PDF protegido guardado.\n"
                "Para abrirlo se pedirá la contraseña.\n"
                "Guárdala bien: sin ella no se puede abrir.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo proteger:\n{exc}")

    # ---------- Buscador ----------
    def do_search(self, _after_ocr=False):
        if not self._search_visible or self._wide:
            self.toggle_search(True)
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        query = self.search_entry.get().strip()
        if not query:
            self.set_status("Escribe una palabra o un número para buscar.")
            return
        self.results = pdfcore.search_pdf(self.doc, query)
        self.results_list.delete(0, tk.END)
        if not self.results:
            self.result_index = -1
            self.highlight = None
            scanned = pdfcore.scanned_pages(self.doc)
            if scanned and not _after_ocr:
                # Caso Luis: CFDI escaneado, GUANAJUATO se ve pero
                # daba 0. No quedarse en 0: ofrecer OCR con un
                # clic y repetir esta busqueda al terminar.
                self.counter.config(
                    text="0 resultados — falta OCR")
                self._update_ocr_banner(force=True)
                self.set_status(
                    f"📷 «{query}» no se encontró porque hay "
                    f"{len(scanned)} hoja(s) escaneada(s) sin "
                    f"texto. Corre el OCR y busco otra vez solo.")
                self.show_page()
                if messagebox.askyesno(
                        APP_NAME,
                        f"«{query}» no aparece porque este PDF "
                        f"tiene {len(scanned)} hoja(s) escaneada(s) "
                        f"sin capa de texto (la palabra se ve, "
                        f"pero el buscador no la puede leer).\n\n"
                        f"¿Correr OCR ahora? Al terminar repito "
                        f"la búsqueda de «{query}» automáticamente."):
                    self._pending_search = query
                    self.run_ocr()
                return
            self.counter.config(text="0 resultados")
            self.set_status(
                f"❌ No se encontró «{query}» en el PDF"
                + (" ni después del OCR. Prueba con un pedazo "
                   "de la palabra." if _after_ocr else
                   ". Revisa la ortografía o prueba con menos "
                   "letras."))
            self.show_page()
            return
        # No llenar la lista con miles de renglones (traba en
        # polizas de 240 hojas): se muestran los primeros 500 y
        # Anterior/Siguiente recorre todos igual.
        for i, res in enumerate(self.results[:500], start=1):
            label = f"{i}. Página {res['page'] + 1}"
            if res["context"]:
                label += f" — {res['context']}"
            self.results_list.insert(tk.END, label)
        if len(self.results) > 500:
            self.results_list.insert(
                tk.END, f"… y {len(self.results) - 500} más "
                        f"(usa Anterior/Siguiente)")
        self.goto_result(0)
        self.set_status(
            f"🔎 Se encontraron {len(self.results)} coincidencias de "
            f"«{query}». Usa Anterior/Siguiente o clic en la lista.")

    def goto_result(self, index):
        if not self.results:
            return
        self.result_index = index % len(self.results)
        res = self.results[self.result_index]
        self.pageno = res["page"]
        self.highlight = (res["page"], res["rect"])
        self.counter.config(
            text=f"{self.result_index + 1} de {len(self.results)} "
                 f"resultados")
        self.results_list.selection_clear(0, tk.END)
        self.results_list.selection_set(self.result_index)
        self.results_list.see(self.result_index)
        self.show_page()
        # Centrar la vista en la coincidencia resaltada
        x0, y0 = res["rect"][0] * self.zoom, res["rect"][1] * self.zoom
        cw = max(self.canvas.winfo_width(), 1)
        ch = max(self.canvas.winfo_height(), 1)
        # El scrollregion trae el margen de centrado (x0 puede
        # ser negativo): la fraccion se calcula desde su inicio
        # para que la coincidencia quede al centro de verdad.
        sr_x0, sr_y0, sr_x1, sr_y1 = self._scrollregion_bounds()
        total_w = max(sr_x1 - sr_x0, 1.0)
        total_h = max(sr_y1 - sr_y0, 1.0)
        left = min(max(x0 - cw / 2.0, sr_x0), sr_x1 - cw)
        top = min(max(y0 - ch / 2.0, sr_y0), sr_y1 - ch)
        self.canvas.xview_moveto((left - sr_x0) / total_w)
        self.canvas.yview_moveto((top - sr_y0) / total_h)

    def step_result(self, delta):
        if not self.results:
            self.set_status("Primero busca una palabra o un número.")
            return
        self.goto_result(self.result_index + delta)

    def on_result_click(self, _event):
        sel = self.results_list.curselection()
        if sel:
            self.goto_result(sel[0])

    # ---------- Clic sobre el PDF segun la herramienta ----------
    def _pdf_point(self, event):
        return (self.canvas.canvasx(event.x) / self.zoom,
                self.canvas.canvasy(event.y) / self.zoom)

    # ---------- Seleccion de texto azul, palabra por palabra ----------
    def _page_words_cached(self):
        key = (id(self.doc), self.pageno, self._state_id)
        if self._words_cache and self._words_cache[:3] == key:
            return self._words_cache[3]
        words = pdfcore.page_words(self.doc, self.pageno)
        self._words_cache = key + (words,)
        return words

    def _update_text_selection(self, point):
        """Marca en azul desde la palabra inicial hasta la
        palabra bajo el cursor, siguiendo el texto real."""
        if not self.doc or not self._sel_anchor:
            return
        sel = pdfcore.select_words_between(
            self.doc, self.pageno, self._sel_anchor, point,
            words=self._page_words_cached())
        if not sel["text"]:
            self.clear_text_selection()
            return
        prev = self.text_selection
        self.text_selection = {"pageno": self.pageno,
                               "text": sel["text"],
                               "rects": sel["rects"],
                               "start": sel["start"],
                               "end": sel["end"]}
        # Solo redibujar si cambio el rango de palabras
        if not prev or (prev.get("start"), prev.get("end")) != \
                (sel["start"], sel["end"]):
            self._draw_text_selection()

    def _draw_text_selection(self):
        """Resaltado azul semitransparente sobre cada palabra
        seleccionada (overlay PIL, el texto se sigue viendo)."""
        self.canvas.delete("text_sel")
        self._sel_photo = None
        sel = self.text_selection
        if not sel or sel["pageno"] != self.pageno or not sel["rects"]:
            return
        z = self.zoom
        rects = [(r[0] * z, r[1] * z, r[2] * z, r[3] * z)
                 for r in sel["rects"]]
        x0 = max(0, int(min(r[0] for r in rects)) - 2)
        y0 = max(0, int(min(r[1] for r in rects)) - 2)
        x1 = int(max(r[2] for r in rects)) + 2
        y1 = int(max(r[3] for r in rects)) + 2
        if x1 <= x0 or y1 <= y0:
            return
        overlay = Image.new("RGBA", (x1 - x0, y1 - y0), (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)
        for rx0, ry0, rx1, ry1 in rects:
            draw.rectangle([rx0 - x0 - 1, ry0 - y0 - 1,
                            rx1 - x0 + 1, ry1 - y0 + 1],
                           fill=(30, 111, 217, 105))
        self._sel_photo = ImageTk.PhotoImage(overlay)
        self.canvas.create_image(x0, y0, anchor=tk.NW,
                                 image=self._sel_photo,
                                 tags="text_sel")

    def clear_text_selection(self):
        self.text_selection = None
        self._sel_photo = None
        try:
            self.canvas.delete("text_sel")
        except Exception:
            pass

    def copy_selected_text(self):
        sel = self.text_selection
        if not sel or not sel.get("text"):
            return False
        self.clipboard_clear()
        self.clipboard_append(sel["text"])
        self.update_idletasks()
        self._clip_kind = "text"
        self._clip_seq = _clipboard_sequence()
        first = sel["text"].splitlines()[0] if sel["text"] else ""
        self.set_status(
            f"📋 Texto copiado ({len(sel['rects'])} palabras): "
            f"«{first[:70]}» Pégalo donde quieras con Ctrl+V.")
        return True

    def _menu_tool(self, tool, event=None):
        self.set_tool(tool)
        if tool == "editar":
            self.set_status(
                "✏ Arrastra con el cursor y marca el área que "
                "quieras editar: solo lo de adentro se toca.")
        elif tool == "buscar":
            self.search_entry.focus_set()
            self.search_entry.select_range(0, tk.END)

    def _paste_text_here(self, point):
        # Texto completo, multilinea, en el punto del clic
        self.paste_clipboard(point=point)

    def print_pdf(self):
        if not self.doc:
            return
        self._commit_inline_edit()
        path = self.path
        try:
            if not path or self.dirty:
                import tempfile
                fd, path = tempfile.mkstemp(suffix=".pdf",
                                            prefix="cigroup-")
                os.close(fd)
                pdfcore.save_pdf(self.doc, path)
            if sys.platform == "win32":
                os.startfile(path, "print")
            else:
                import shutil, subprocess
                if shutil.which("lp"):
                    subprocess.Popen(["lp", path])
                elif shutil.which("xdg-open"):
                    subprocess.Popen(["xdg-open", path])
                else:
                    raise RuntimeError("no hay impresora disponible")
            self.set_status("🖨 Mandado a imprimir.")
        except Exception as exc:
            messagebox.showerror(APP_NAME,
                                 f"No se pudo imprimir:\n{exc}")


    # ---------- Menu de clic derecho sobre objetos ----------
    def _styled_menu(self, parent=None):
        """Menu contextual bonito: blanco, azul suave al pasar,
        misma familia visual que el resto de la app."""
        return tk.Menu(
            parent or self, tearoff=0, font=("Segoe UI", 10),
            bg="white", fg=TEXT, activebackground=ACCENT_SOFT,
            activeforeground=ACCENT_DARK, bd=1, relief=tk.SOLID,
            activeborderwidth=0)

    def _menu_item(self, menu, label, icon, command,
                   accelerator=None, state=tk.NORMAL):
        kw = {}
        if icon:
            kw = dict(image=self._icon(icon, 16), compound=tk.LEFT)
        if accelerator:
            kw["accelerator"] = accelerator
        menu.add_command(label="  " + label, command=command,
                         state=state, **kw)

    def _object_at(self, point):
        """Objeto (caja/figura/imagen pegada) bajo el punto, el
        de mas arriba si hay varios. (kind, xref) o None."""
        if not self.doc:
            return None
        x, y = point
        tol = 8 / self.zoom + 3
        candidates = []
        box = pdfcore.find_text_box_at(self.doc, self.pageno, x, y,
                                       tol=tol)
        if box:
            candidates.append(("textbox", box["xref"]))
        shape = pdfcore.find_shape_at(self.doc, self.pageno, x, y,
                                      tol=tol)
        if shape:
            candidates.append(("shape", shape["xref"]))
        reg = pdfcore.find_pasted_region_at(
            self.doc, self.pageno, x, y, tol=tol)
        if reg:
            candidates.append(("region_obj", reg["xref"]))
        if not candidates:
            return None
        if len(candidates) == 1:
            return candidates[0]
        # El de encima manda: orden de anotaciones de la hoja
        try:
            order = [a.xref for a in
                     (self.doc[self.pageno].annots() or [])]
        except Exception:
            order = []
        return max(candidates,
                   key=lambda c: order.index(c[1])
                   if c[1] in order else -1)

    def _select_object(self, kind, xref):
        """Selecciona solo ese objeto y dibuja su seleccion
        elegante; carga su estilo/formato en las barras."""
        self.clear_all_selections()
        if kind == "textbox":
            self.selected_textbox = (self.pageno, xref)
            box = next((b for b in pdfcore.list_text_boxes(
                self.doc, self.pageno) if b["xref"] == xref), None)
            if box:
                self._set_format_bar(box["fmt"])
            self._draw_textbox_selection()
        elif kind == "shape":
            self.selected_shape = (self.pageno, xref)
            shape = next((sh for sh in pdfcore.list_shapes(
                self.doc, self.pageno) if sh["xref"] == xref), None)
            if shape:
                self._load_shape_style(shape)
            self._draw_shape_selection()
        elif kind == "region_obj":
            self.selected_region_obj = (self.pageno, xref)
            self._draw_region_obj_selection()
        self.canvas.focus_set()

    def _selected_object(self):
        if self.selected_textbox:
            return ("textbox", self.selected_textbox[1])
        if self.selected_shape:
            return ("shape", self.selected_shape[1])
        if self.selected_region_obj:
            return ("region_obj", self.selected_region_obj[1])
        return None

    _OBJECT_NAMES = {"textbox": "Caja de texto",
                     "shape": "Figura",
                     "region_obj": "Objeto pegado"}

    def _object_snapshot(self, kind, xref):
        """Datos para copiar/pegar el objeto en esta u otra hoja."""
        if kind == "textbox":
            box = next((b for b in pdfcore.list_text_boxes(
                self.doc, self.pageno) if b["xref"] == xref), None)
            if not box:
                return None
            return {"kind": kind, "rect": box["rect"],
                    "text": box["text"], "fmt": dict(box["fmt"])}
        if kind == "shape":
            shape = next((sh for sh in pdfcore.list_shapes(
                self.doc, self.pageno) if sh["xref"] == xref), None)
            if not shape:
                return None
            return {"kind": kind, "rect": shape["rect"],
                    "shape_kind": shape["kind"],
                    "vertices": shape["vertices"],
                    "line_ends": shape["line_ends"],
                    "stroke": shape["stroke"], "fill": shape["fill"],
                    "width": shape["width"]}
        reg = next((r for r in pdfcore.list_pasted_regions(
            self.doc, self.pageno) if r["xref"] == xref), None)
        if not reg:
            return None
        return {"kind": kind, "rect": reg["rect"],
                "png": pdfcore.copy_region_png(
                    self.doc, self.pageno, reg["rect"]),
                "title": reg.get("title")}

    def copy_selected_object(self):
        sel = self._selected_object()
        if not sel or not self.doc:
            return False
        data = self._object_snapshot(*sel)
        if not data:
            return False
        self._object_clipboard = data
        self._clip_kind = "object"
        if sel[0] == "textbox":
            # El texto tambien va al portapapeles del sistema
            self.clipboard_clear()
            self.clipboard_append(data["text"])
            self.update_idletasks()
        self._clip_seq = _clipboard_sequence()
        nombre = self._OBJECT_NAMES[sel[0]].lower()
        self.set_status(
            f"📋 {nombre.capitalize()} copiada. Ctrl+V la pega "
            f"en esta u otra hoja/PDF.")
        return True

    def cut_selected_object(self):
        if self.copy_selected_object():
            return self.delete_selected_object()
        return False

    def delete_selected_object(self):
        sel = self._selected_object()
        if not sel:
            return False
        if sel[0] == "textbox":
            return self.delete_selected_textbox()
        if sel[0] == "shape":
            return self.delete_selected_shape()
        return self.delete_selected_region_obj()

    def _after_object_change(self, kind, xref, mensaje):
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        if xref:
            self._select_object(kind, xref)
        self.set_status(mensaje)

    def duplicate_selected_object(self):
        sel = self._selected_object()
        if not sel or not self.doc:
            return False
        kind, xref = sel
        self.push_undo()
        new_xref = None
        if kind == "textbox":
            res = pdfcore.duplicate_text_box(
                self.doc, self.pageno, xref)
            new_xref = res[0] if res else None
        elif kind == "shape":
            new_xref = pdfcore.duplicate_shape(
                self.doc, self.pageno, xref)
        else:
            res = pdfcore.duplicate_pasted_region(
                self.doc, self.pageno, xref)
            new_xref = res[0] if res else None
        if not new_xref:
            self._rollback_push()
            return False
        nombre = self._OBJECT_NAMES[kind].lower()
        self._after_object_change(
            kind, new_xref,
            f"✅ {nombre.capitalize()} duplicada y seleccionada: "
            f"arrástrala a donde quieras. Ctrl+Z lo deshace.")
        return True

    def paste_object(self, point=None):
        """Pega el objeto copiado: en el punto del clic derecho
        o desplazado tantito del original. Queda seleccionado."""
        data = self._object_clipboard
        if not self.doc or not data:
            return False
        kind = data["kind"]
        x0, y0, x1, y1 = data["rect"]
        w, h = x1 - x0, y1 - y0
        if point is None:
            point = (x0 + 14, y0 + 14)
        pr = self.doc[self.pageno].rect
        px = min(max(point[0], 0), max(pr.width - w, 0))
        py = min(max(point[1], 0), max(pr.height - h, 0))
        self.push_undo()
        new_xref = None
        try:
            if kind == "textbox":
                new_xref, _r = pdfcore.add_text_box(
                    self.doc, self.pageno, (px, py), data["text"],
                    fmt=dict(data["fmt"]), width_pt=w, height_pt=h)
            elif kind == "shape":
                sk = data.get("shape_kind")
                if sk in ("linea", "flecha") and \
                        len(data.get("vertices") or []) >= 2:
                    vx, vy = data["vertices"][0]
                    dx, dy = px - x0, py - y0
                    p0 = (vx + dx, vy + dy)
                    p1 = (data["vertices"][1][0] + dx,
                          data["vertices"][1][1] + dy)
                else:
                    p0, p1 = (px, py), (px + w, py + h)
                new_xref = pdfcore.add_shape(
                    self.doc, self.pageno, sk, p0, p1,
                    stroke=data["stroke"], fill=data["fill"],
                    width=data["width"])
            else:
                new_xref, _r = pdfcore.paste_region(
                    self.doc, self.pageno, (px, py), data["png"],
                    w, h, title=data.get("title")
                    or pdfcore.REGION_TITLE)
        except Exception:
            new_xref = None
        if not new_xref:
            self._rollback_push()
            return False
        # Pegar otra vez cae desplazado de la copia anterior
        data["rect"] = (px, py, px + w, py + h)
        nombre = self._OBJECT_NAMES[kind].lower()
        self._after_object_change(
            kind, new_xref,
            f"📌 {nombre.capitalize()} pegada y seleccionada: "
            f"arrástrala a donde quieras. Ctrl+Z lo deshace.")
        return True

    def reorder_selected_object(self, front=True):
        """Traer al frente / enviar atras, de verdad en el PDF
        y visible al momento."""
        sel = self._selected_object()
        if not sel or not self.doc:
            return False
        kind, xref = sel
        self.push_undo()
        if not pdfcore.reorder_annot(self.doc, self.pageno, xref,
                                     front=front):
            self._rollback_push()
            self.set_status(
                "Ya está " + ("al frente." if front else "atrás."))
            return False
        # MuPDF no reordena el dibujo en vivo: se recarga el
        # documento desde sus bytes (los xref se conservan)
        # para que el nuevo orden se vea de inmediato.
        import pymupdf
        data = self.doc.tobytes(deflate=True)
        self.doc.close()
        self.doc = pymupdf.open(stream=data, filetype="pdf")
        if 0 <= self.current_tab < len(self.tabs):
            self.tabs[self.current_tab]["doc"] = self.doc
        self._render_cache = {}
        self._render_order = []
        nombre = self._OBJECT_NAMES[kind].lower()
        self._after_object_change(
            kind, xref,
            f"✅ {nombre.capitalize()} "
            + ("traída al frente." if front else "enviada atrás.")
            + " Ctrl+Z lo deshace.")
        return True

    def _edit_selected_textbox(self):
        sel = self._selected_object()
        if not sel or sel[0] != "textbox":
            return
        box = next((b for b in pdfcore.list_text_boxes(
            self.doc, self.pageno) if b["xref"] == sel[1]), None)
        if not box:
            return
        x0, y0, x1, y1 = box["rect"]
        cx = (x0 + x1) / 2 * self.zoom - self.canvas.canvasx(0)
        cy = (y0 + y1) / 2 * self.zoom - self.canvas.canvasy(0)

        class _Ev:
            pass
        ev = _Ev()
        ev.x, ev.y = cx, cy
        self._on_double_click(ev)

    def _object_menu(self, event, kind, xref):
        """Menu de clic derecho del objeto: corto, claro y con
        lo que se hace con el. Eliminar borra de verdad."""
        self._select_object(kind, xref)
        menu = self._styled_menu()
        if kind == "textbox":
            self._menu_item(menu, "Editar texto", "edit",
                            self._edit_selected_textbox)
            menu.add_separator()
        self._menu_item(menu, "Duplicar", "duplicate",
                        self.duplicate_selected_object,
                        accelerator="Ctrl+D")
        self._menu_item(menu, "Copiar", "copy",
                        self.copy_selected_object,
                        accelerator="Ctrl+C")
        self._menu_item(menu, "Cortar", "cut",
                        self.cut_selected_object,
                        accelerator="Ctrl+X")
        if kind == "shape":
            menu.add_separator()
            borde = self._styled_menu(menu)
            for nombre, _hex, rgb in FORMAT_COLORS[:7]:
                borde.add_command(
                    label="  " + nombre,
                    command=lambda r=rgb:
                        self._set_shape_color("stroke", r))
            borde.add_separator()
            borde.add_command(
                label="  Más colores…",
                command=lambda: self._choose_shape_color("stroke"))
            menu.add_cascade(label="  Color de borde", menu=borde,
                             image=self._icon("fig_rectangulo", 16),
                             compound=tk.LEFT)
            relleno = self._styled_menu(menu)
            relleno.add_command(
                label="  Sin relleno",
                command=lambda: self._set_shape_fill(None))
            for nombre, _hex, rgb in FORMAT_COLORS[:7]:
                relleno.add_command(
                    label="  " + nombre,
                    command=lambda r=rgb:
                        self._set_shape_color("fill", r))
            relleno.add_separator()
            relleno.add_command(
                label="  Más colores…",
                command=lambda: self._choose_shape_color("fill"))
            menu.add_cascade(label="  Relleno", menu=relleno,
                             image=self._icon("fig_circulo", 16),
                             compound=tk.LEFT)
            grosor = self._styled_menu(menu)
            for w in (1.0, 2.0, 3.0, 5.0):
                grosor.add_command(
                    label=f"  {int(w)} pt",
                    command=lambda v=w: self._set_shape_width(v))
            menu.add_cascade(label="  Grosor de borde", menu=grosor,
                             image=self._icon("minus", 16),
                             compound=tk.LEFT)
        menu.add_separator()
        self._menu_item(menu, "Traer al frente", "front",
                        lambda: self.reorder_selected_object(True))
        self._menu_item(menu, "Enviar atrás", "back",
                        lambda: self.reorder_selected_object(False))
        menu.add_separator()
        self._menu_item(menu, "Eliminar", "trash",
                        self.delete_selected_object,
                        accelerator="Supr")
        menu.add_separator()
        self._menu_item(menu, "Soltar selección", None,
                        self.clear_all_selections,
                        accelerator="Esc")
        self.canvas_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def _region_menu(self, event):
        """Clic derecho dentro de la region seleccionada."""
        menu = self._styled_menu()
        self._menu_item(menu, "Copiar región", "copy",
                        self.copy_region, accelerator="Ctrl+C")
        self._menu_item(menu, "Cortar región", "cut",
                        self.cut_region, accelerator="Ctrl+X")
        if self.region_clipboard:
            self._menu_item(
                menu, "Pegar región aquí", "paste",
                lambda: self.paste_region(self._pdf_point(event)))
        menu.add_separator()
        self._menu_item(menu, "Eliminar región (fondo blanco)",
                        "trash", self.delete_region_content,
                        accelerator="Supr")
        menu.add_separator()
        self._menu_item(menu, "Soltar selección", None,
                        self.clear_all_selections,
                        accelerator="Esc")
        self.canvas_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def _canvas_menu(self, event):
        """Clic derecho en la hoja: si cae sobre una caja de
        texto, figura o imagen pegada, menu corto de ESE objeto
        (editar, duplicar, copiar, cortar, eliminar...). Si cae
        dentro de la region seleccionada, menu de la region. En
        zona libre, herramientas generales de la hoja."""
        if not self.doc:
            return "break"
        # Escribiendo en una caja: se aplica y queda como objeto
        if self.edit_entry is not None and getattr(
                self.edit_entry, "_textbox_editor", False):
            self._commit_inline_edit()
        point = self._pdf_point(event)
        if self.region_sel and self.region_sel[0] == self.pageno:
            rx0, ry0, rx1, ry1 = self.region_sel[1]
            if rx0 <= point[0] <= rx1 and ry0 <= point[1] <= ry1:
                return self._region_menu(event)
        obj = self._object_at(point)
        if obj:
            return self._object_menu(event, obj[0], obj[1])
        menu = self._styled_menu()
        has_sel = bool(self.text_selection
                       and self.text_selection.get("text"))
        menu.add_command(label="📋 Copiar texto seleccionado",
                         command=self.copy_selected_text,
                         state=tk.NORMAL if has_sel else tk.DISABLED)
        menu.add_command(label="📌 Pegar imagen o texto aquí",
                         command=lambda: self._paste_text_here(point))
        menu.add_command(label="📌 Pegar hoja después de esta",
                         command=lambda: self.paste_page(),
                         state=tk.NORMAL if self.page_clipboard
                         else tk.DISABLED)
        if self.region_sel:
            menu.add_command(label="📋 Copiar región (Ctrl+C)",
                             command=self.copy_region)
            menu.add_command(label="✂ Cortar región (Ctrl+X)",
                             command=self.cut_region)
            menu.add_command(
                label="🗑 Eliminar región, fondo blanco (Supr)",
                command=self.delete_region_content)
        if self._object_clipboard:
            self._menu_item(menu, "Pegar objeto aquí", "paste",
                            lambda: self.paste_object(point),
                            accelerator="Ctrl+V")
        if self.region_clipboard:
            menu.add_command(
                label="📌 Pegar región aquí",
                command=lambda: self.paste_region(point))
        menu.add_separator()
        menu.add_command(label="▭ Seleccionar región",
                         command=lambda: self._menu_tool("region"))
        menu.add_command(label="🖱 Seleccionar texto",
                         command=lambda: self._menu_tool("seleccion"))
        menu.add_command(label="✏ Editar texto aquí",
                         command=lambda: self._menu_tool("editar", event))
        menu.add_command(label="⌨ Añadir texto aquí",
                         command=lambda: self._menu_tool("anadir_texto"))
        menu.add_command(label="🖌 Copiar formato",
                         command=self._activate_brush)
        menu.add_command(label="🖍 Resaltado",
                         command=lambda: self._menu_tool("resaltado"))
        menu.add_command(label="U̲ Subrayado",
                         command=lambda: self._menu_tool("subrayado"))
        menu.add_command(label="💬 Nota",
                         command=lambda: self._menu_tool("nota"))
        menu.add_command(label="🔖 Sello",
                         command=lambda: self._menu_tool("sello"))
        figuras = self._styled_menu(menu)
        for tid, (icon, name) in SHAPE_TOOLS.items():
            figuras.add_command(
                label=f"{icon} {name}",
                command=lambda t=tid: self._menu_tool(t))
        figuras.add_separator()
        figuras.add_command(label="🖱 Mover / borrar figura",
                            command=lambda: self._menu_tool("figura_sel"))
        menu.add_cascade(label="▭ Figuras", menu=figuras)
        menu.add_command(label="🖼 Añadir imagen",
                         command=lambda: self._menu_tool("anadir_imagen"))
        menu.add_command(label="🔗 Añadir enlace",
                         command=lambda: self._menu_tool("enlace"))
        menu.add_command(label="✍ Firmar aquí",
                         command=lambda: self._menu_tool("firmar"))
        menu.add_separator()
        menu.add_command(label="📋 Copiar hoja completa",
                         command=lambda: self.copy_page())
        menu.add_command(label="🖼 Copiar hoja como imagen (Word)",
                         command=lambda: self.copy_page_as_image())
        menu.add_command(label="⬜ Insertar hoja en blanco después",
                         command=lambda: self._insert_blank_at(
                             self.pageno + 1))
        menu.add_command(label="🔄 Girar esta hoja",
                         command=self.rotate_current_page)
        menu.add_command(label="🗑 Eliminar esta hoja",
                         command=self.delete_current_page,
                         state=tk.NORMAL if len(self.doc) > 1
                         else tk.DISABLED)
        menu.add_separator()
        menu.add_command(label="🔎 Buscar en el PDF",
                         command=lambda: self._menu_tool("buscar"))
        if pdfcore.scanned_pages(self.doc):
            menu.add_command(label="🔍 OCR: reconocer texto escaneado",
                             command=self.run_ocr)
        if self.selected_shape or self.selected_textbox \
                or self.region_sel or self.selected_region_obj \
                or has_sel:
            menu.add_command(label="✕ Soltar selección",
                             command=self.clear_all_selections)
        menu.add_command(label="💾 Guardar", command=self.save)
        menu.add_command(label="🖨 Imprimir", command=self.print_pdf)
        self.canvas_menu = menu
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    # ---------- Tirar de esquinas/lados: redimensionar ----------
    # Figura, caja de texto, imagen/region pegada y la region
    # seleccionada comparten cuadritos: arrastrar una esquina o
    # un lado hace el objeto mas grande o mas chico en vivo.
    _HANDLE_CURSORS_WIN = {
        "nw": "size_nw_se", "se": "size_nw_se",
        "ne": "size_ne_sw", "sw": "size_ne_sw",
        "w": "size_we", "e": "size_we",
        "n": "size_ns", "s": "size_ns"}
    _HANDLE_CURSORS_X11 = {
        "nw": "top_left_corner", "se": "bottom_right_corner",
        "ne": "top_right_corner", "sw": "bottom_left_corner",
        "w": "left_side", "e": "right_side",
        "n": "top_side", "s": "bottom_side"}

    def _draw_handle_selection(self, tag, rect, pad=4):
        """Seleccion elegante: borde fino azul suave con halo
        muy claro y 8 circulitos chicos blancos (esquinas y
        lados) para tirar de ellos. Nada de punteado grueso."""
        self.canvas.delete(tag)
        x0, y0, x1, y1 = [v * self.zoom for v in rect]
        # Halo suave detras, para que se distinga sin gritar
        self.canvas.create_rectangle(
            x0 - pad - 1.5, y0 - pad - 1.5,
            x1 + pad + 1.5, y1 + pad + 1.5,
            outline=SEL_HALO, width=3, tags=tag)
        self.canvas.create_rectangle(
            x0 - pad, y0 - pad, x1 + pad, y1 + pad,
            outline=SEL_BLUE, width=1, tags=tag)
        r = 3.5
        for cx, cy in ((x0 - pad, y0 - pad), (x1 + pad, y0 - pad),
                       (x0 - pad, y1 + pad), (x1 + pad, y1 + pad),
                       ((x0 + x1) / 2, y0 - pad),
                       ((x0 + x1) / 2, y1 + pad),
                       (x0 - pad, (y0 + y1) / 2),
                       (x1 + pad, (y0 + y1) / 2)):
            self.canvas.create_oval(
                cx - r, cy - r, cx + r, cy + r, fill="white",
                outline=SEL_BLUE, width=1, tags=tag)

    def _handle_at(self, rect, pad, x, y):
        """Esquina/lado bajo el punto PDF, o None."""
        x0, y0, x1, y1 = rect
        p = pad / self.zoom
        # Tolerancia del cuadrito dibujado (8 px): con 10 px,
        # agarrar el interior de una caja chica (ej. "12")
        # caia en la esquina y redimensionaba en vez de mover.
        tol = 7 / self.zoom
        pts = {"nw": (x0 - p, y0 - p), "ne": (x1 + p, y0 - p),
               "sw": (x0 - p, y1 + p), "se": (x1 + p, y1 + p),
               "n": ((x0 + x1) / 2, y0 - p),
               "s": ((x0 + x1) / 2, y1 + p),
               "w": (x0 - p, (y0 + y1) / 2),
               "e": (x1 + p, (y0 + y1) / 2)}
        for name in ("nw", "ne", "sw", "se", "n", "s", "w", "e"):
            hx, hy = pts[name]
            if abs(x - hx) <= tol and abs(y - hy) <= tol:
                return name
        return None

    def _handle_targets(self):
        """Objetos seleccionados redimensionables con la
        herramienta actual: [(kind, rect, pad_px)]."""
        if not self.doc:
            return []
        tool = self.tool
        out = []
        cache = self._sel_handle_rects
        if self.selected_region_obj and \
                self.selected_region_obj[0] == self.pageno and \
                tool in ("region", "editar", "mano") and \
                "region_obj" in cache:
            out.append(("region_obj",) + cache["region_obj"])
        if self.selected_textbox and \
                self.selected_textbox[0] == self.pageno and \
                tool in ("editar", "anadir_texto", "figura_sel") \
                and "textbox" in cache:
            out.append(("textbox",) + cache["textbox"])
        if self.selected_shape and \
                self.selected_shape[0] == self.pageno and \
                (tool in ("figura_sel", "editar", "anadir_texto")
                 or tool in SHAPE_TOOLS) and "shape" in cache:
            out.append(("shape",) + cache["shape"])
        if self.region_sel and self.region_sel[0] == self.pageno \
                and tool == "region":
            out.append(("region_sel", self.region_sel[1], 0))
        return out

    def _on_hover_cursor(self, event):
        """Sobre una esquina/lado el cursor se vuelve flechas,
        para que se entienda que se puede tirar de ahi."""
        if self._obj_resize or self._shape_move \
                or self._textbox_move or self._region_drag:
            return
        if self.edit_entry is not None:
            # Editando una caja de texto: sobre un puntito de
            # en medio (o esquina) el cursor se vuelve flechas
            # para que se entienda que de ahi se alarga la caja.
            cursor = "xterm"
            if getattr(self.edit_entry, "_textbox_editor",
                       False):
                handle = self._edit_handle_at(event)
                if handle:
                    table = self._HANDLE_CURSORS_WIN \
                        if sys.platform == "win32" \
                        else self._HANDLE_CURSORS_X11
                    cursor = table[handle]
            if cursor != self._hover_cursor:
                self._hover_cursor = cursor
                try:
                    self.canvas.config(cursor=cursor)
                except Exception:
                    self.canvas.config(cursor="crosshair")
            return
        cursor = TOOL_CURSORS.get(self.tool, "arrow")
        if self.doc:
            x, y = self._pdf_point(event)
            # Sobre la caja de texto seleccionada (o su manija
            # «✥ Mover»): cursor de mover, para que se entienda
            # que de ahi se arrastra. Las esquinas mandan abajo.
            if self.selected_textbox and \
                    self.selected_textbox[0] == self.pageno:
                cache = self._sel_handle_rects.get("textbox")
                if cache:
                    rx0, ry0, rx1, ry1 = cache[0]
                    if rx0 <= x <= rx1 and ry0 <= y <= ry1:
                        cursor = "fleur"
                if self._textbox_tab:
                    tx0, ty0, tx1, ty1 = self._textbox_tab
                    cx = self.canvas.canvasx(event.x)
                    cy = self.canvas.canvasy(event.y)
                    if tx0 <= cx <= tx1 and ty0 <= cy <= ty1:
                        cursor = "fleur"
            for _kind, rect, pad in self._handle_targets():
                handle = self._handle_at(rect, pad, x, y)
                if handle:
                    table = self._HANDLE_CURSORS_WIN \
                        if sys.platform == "win32" \
                        else self._HANDLE_CURSORS_X11
                    cursor = table[handle]
                    break
        if cursor != self._hover_cursor:
            self._hover_cursor = cursor
            try:
                self.canvas.config(cursor=cursor)
            except Exception:
                self.canvas.config(cursor="crosshair")

    @staticmethod
    def _resized_rect(orig, handle, dx, dy, shift,
                      min_w, min_h):
        x0, y0, x1, y1 = orig
        ow, oh = x1 - x0, y1 - y0
        if "w" in handle:
            x0 += dx
        if "e" in handle:
            x1 += dx
        if "n" in handle:
            y0 += dy
        if "s" in handle:
            y1 += dy
        if shift and len(handle) == 2 and ow > 0 and oh > 0:
            # Esquina con Shift: conserva la proporcion
            rw = max(x1 - x0, 1.0) / ow
            rh = max(y1 - y0, 1.0) / oh
            scale = rw if abs(rw - 1) >= abs(rh - 1) else rh
            scale = max(scale, min_w / ow, min_h / oh)
            nw, nh = ow * scale, oh * scale
            if "w" in handle:
                x0, x1 = x1 - nw, x1
            else:
                x1 = x0 + nw
            if "n" in handle:
                y0, y1 = y1 - nh, y1
            else:
                y1 = y0 + nh
            return (x0, y0, x1, y1)
        if x1 - x0 < min_w:
            if "w" in handle:
                x0 = x1 - min_w
            else:
                x1 = x0 + min_w
        if y1 - y0 < min_h:
            if "n" in handle:
                y0 = y1 - min_h
            else:
                y1 = y0 + min_h
        return (x0, y0, x1, y1)

    def _obj_resize_press(self, event):
        """Si el clic cae en una esquina/lado del objeto
        seleccionado, empieza a redimensionar. True si fue asi."""
        if not self.doc or self.edit_entry is not None:
            return False
        x, y = self._pdf_point(event)
        for kind, rect, pad in self._handle_targets():
            handle = self._handle_at(rect, pad, x, y)
            if not handle:
                continue
            self.canvas.focus_set()
            self._obj_resize = {
                "kind": kind, "handle": handle, "start": (x, y),
                "rect": rect, "cur": rect, "moved": False,
                "shift": bool(event.state & 0x0001), "pad": pad}
            nombres = {"shape": "la figura",
                       "textbox": "la caja de texto",
                       "region_obj": "el objeto pegado",
                       "region_sel": "la región"}
            extra = " Con Shift conserva la proporción." \
                if kind != "textbox" else \
                " Con Shift también escala la letra."
            self.set_status(
                f"↔ Tira del puntito de en medio o de una "
                f"esquina para alargar o achicar "
                f"{nombres[kind]} solo en esa dirección."
                f"{extra} Al soltar queda aplicada; "
                f"Ctrl+Z lo deshace.")
            return True
        return False

    def _obj_resize_drag(self, event):
        rz = self._obj_resize
        x, y = self._pdf_point(event)
        dx, dy = x - rz["start"][0], y - rz["start"][1]
        if abs(dx) + abs(dy) > 2 / self.zoom:
            rz["moved"] = True
        rz["shift"] = bool(event.state & 0x0001)
        mins = {"shape": (8, 8), "textbox": (40, 18),
                "region_obj": (10, 10), "region_sel": (10, 10)}
        min_w, min_h = mins[rz["kind"]]
        rect = self._resized_rect(
            rz["rect"], rz["handle"], dx, dy, rz["shift"],
            min_w, min_h)
        rz["cur"] = rect
        # Fantasma azul suave en vivo + circulitos siguiendo
        self.canvas.delete("obj_resize_ghost")
        x0, y0, x1, y1 = [v * self.zoom for v in rect]
        self.canvas.create_rectangle(
            x0, y0, x1, y1, outline=SEL_BLUE, width=1,
            dash=(3, 3), fill=SEL_BLUE, stipple="gray12",
            tags="obj_resize_ghost")
        if rz["kind"] == "shape" and self.selected_shape:
            shape = next(
                (s for s in pdfcore.list_shapes(
                    self.doc, self.pageno)
                 if s["xref"] == self.selected_shape[1]), None)
            if shape and shape["kind"]:
                self._draw_shape_preview(
                    shape["kind"], x0, y0, x1, y1)
                self.canvas.tag_raise("obj_resize_ghost")
        elif rz["kind"] == "textbox" and self.selected_textbox:
            box = next(
                (b for b in pdfcore.list_text_boxes(
                    self.doc, self.pageno)
                 if b["xref"] == self.selected_textbox[1]), None)
            if box:
                fmt = dict(box["fmt"])
                if rz["shift"]:
                    old_w = max(rz["rect"][2] - rz["rect"][0], 1)
                    fmt["size"] = min(max(
                        float(fmt.get("size", 12))
                        * (rect[2] - rect[0]) / old_w, 6), 72)
                lines = pdfcore._wrap_box_lines(
                    box["text"], fmt, rect[2] - rect[0])
                _sz = float(fmt.get("size", 12) or 12)
                self.canvas.create_text(
                    x0, y0 - _sz * 0.275 * self.zoom,
                    text="\n".join(lines), anchor=tk.NW,
                    width=max(x1 - x0, 1),
                    fill=self._rgb_to_hex(
                        tuple(fmt.get("color", (0, 0, 0)))),
                    font=(TK_FONT_NAMES.get(
                        fmt.get("family"), "Arial"),
                        -max(6, int(round(_sz * self.zoom))),
                        "bold" if fmt.get("bold") else "normal",
                        "italic" if fmt.get("italic")
                        else "roman"),
                    tags="obj_resize_ghost")
        tags = {"shape": "shape_sel", "textbox": "textbox_sel",
                "region_obj": "region_obj_sel",
                "region_sel": "region_sel"}
        self._draw_handle_selection(
            tags[rz["kind"]], rect, pad=rz["pad"])
        self.canvas.tag_raise("obj_resize_ghost")

    def _obj_resize_release(self, event):
        self._obj_resize_drag(event)
        rz = self._obj_resize
        self._obj_resize = None
        self.canvas.delete("obj_resize_ghost")
        self.canvas.delete("shape_preview")
        rect = rz["cur"]
        kind = rz["kind"]
        if not rz["moved"] or rect == rz["rect"]:
            self._redraw_selection(kind)
            return
        if kind == "region_sel":
            self.region_sel = (self.pageno, rect)
            self._draw_region_selection()
            self.set_status(
                "▭ Región ajustada. Ctrl+C copiar, Ctrl+X "
                "cortar, Supr eliminar dejando blanco.")
            return
        self.push_undo()
        ok = False
        if kind == "shape" and self.selected_shape:
            pageno, xref = self.selected_shape
            new_xref = pdfcore.resize_shape(
                self.doc, pageno, xref, rect)
            if new_xref:
                self.selected_shape = (pageno, new_xref)
                ok = True
            mensaje = "✅ Figura con nuevo tamaño. Ctrl+Z lo " \
                      "deshace. Guarda con «💾 Guardar»."
        elif kind == "textbox" and self.selected_textbox:
            pageno, xref = self.selected_textbox
            result = pdfcore.resize_text_box(
                self.doc, pageno, xref, rect,
                scale_font=rz["shift"])
            if result:
                self.selected_textbox = (pageno, result[0])
                self._set_format_bar(result[2])
                ok = True
            mensaje = "✅ Caja de texto con nuevo tamaño, el " \
                      "texto se reacomodó dentro. Ctrl+Z lo " \
                      "deshace. Guarda con «💾 Guardar»."
        elif kind == "region_obj" and self.selected_region_obj:
            pageno, xref = self.selected_region_obj
            ok = bool(pdfcore.move_pasted_region(
                self.doc, pageno, xref, rect))
            mensaje = "✅ Objeto pegado con nuevo tamaño. " \
                      "Ctrl+Z lo deshace. Guarda con «💾 Guardar»."
        else:
            mensaje = ""
        if not ok:
            self._rollback_push()
            self.show_page()
            self._redraw_selection(kind)
            return
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        self._redraw_selection(kind)
        self.set_status(mensaje)

    def _redraw_selection(self, kind):
        if kind == "shape":
            self._draw_shape_selection()
        elif kind == "textbox":
            self._draw_textbox_selection()
        elif kind == "region_obj":
            self._draw_region_obj_selection()
        elif kind == "region_sel":
            self._draw_region_selection()

    # ---------- Seleccionar region: copiar/pegar/cortar ----------
    def _draw_region_selection(self):
        self.canvas.delete("region_sel")
        if not self.doc or not self.region_sel:
            return
        pageno, rect = self.region_sel
        if pageno != self.pageno:
            return
        self._sel_handle_rects["region_sel"] = (rect, 0)
        self._draw_handle_selection("region_sel", rect, pad=0)

    def _draw_region_obj_selection(self):
        self.canvas.delete("region_obj_sel")
        if not self.doc or not self.selected_region_obj:
            return
        pageno, xref = self.selected_region_obj
        if pageno != self.pageno:
            return
        reg = None
        for r in pdfcore.list_pasted_regions(self.doc, pageno):
            if r["xref"] == xref:
                reg = r
                break
        if reg is None:
            self.selected_region_obj = None
            self._sel_handle_rects.pop("region_obj", None)
            return
        self._sel_handle_rects["region_obj"] = (reg["rect"], 3)
        self._draw_handle_selection(
            "region_obj_sel", reg["rect"], pad=3)

    def _region_press(self, event):
        """Clic con herramienta Region: agarrar region pegada,
        mover/redimensionar la seleccion, o empezar una nueva."""
        x, y = self._pdf_point(event)
        tol = 10 / self.zoom
        # Region pegada seleccionada: esquina = redimensionar,
        # interior = mover
        if self.selected_region_obj and \
                self.selected_region_obj[0] == self.pageno:
            for r in pdfcore.list_pasted_regions(
                    self.doc, self.pageno):
                if r["xref"] != self.selected_region_obj[1]:
                    continue
                rx0, ry0, rx1, ry1 = r["rect"]
                if abs(x - rx1) <= tol and abs(y - ry1) <= tol:
                    self._region_drag = {
                        "mode": "resize_obj", "start": (x, y),
                        "rect": r["rect"]}
                    return True
                if rx0 <= x <= rx1 and ry0 <= y <= ry1:
                    self._region_drag = {
                        "mode": "move_obj", "start": (x, y),
                        "rect": r["rect"]}
                    return True
        hit = pdfcore.find_pasted_region_at(
            self.doc, self.pageno, x, y, tol=tol)
        if hit:
            self.selected_region_obj = (self.pageno, hit["xref"])
            self.region_sel = None
            self.canvas.delete("region_sel")
            self._draw_region_obj_selection()
            self._region_drag = {"mode": "move_obj",
                                 "start": (x, y),
                                 "rect": hit["rect"]}
            self.set_status(
                "▭ Objeto pegado seleccionado: arrástralo para "
                "moverlo, tira de cualquier esquina para cambiar tamaño, "
                "Supr para borrarlo.")
            return True
        if self.region_sel and self.region_sel[0] == self.pageno:
            rx0, ry0, rx1, ry1 = self.region_sel[1]
            if abs(x - rx1) <= tol and abs(y - ry1) <= tol:
                self._region_drag = {"mode": "resize_sel",
                                     "start": (x, y),
                                     "rect": self.region_sel[1]}
                return True
            if rx0 <= x <= rx1 and ry0 <= y <= ry1:
                self._region_drag = {"mode": "move_sel",
                                     "start": (x, y),
                                     "rect": self.region_sel[1]}
                return True
        # Nueva seleccion
        self.region_sel = None
        self.selected_region_obj = None
        self.canvas.delete("region_sel")
        self.canvas.delete("region_obj_sel")
        self._region_drag = {"mode": "new", "start": (x, y),
                             "rect": None}
        return True

    def _region_drag_to(self, event):
        drag = self._region_drag
        if not drag:
            return
        x, y = self._pdf_point(event)
        sx, sy = drag["start"]
        if drag["mode"] == "new":
            rect = (min(sx, x), min(sy, y), max(sx, x), max(sy, y))
        elif drag["mode"] in ("move_sel", "move_obj"):
            rx0, ry0, rx1, ry1 = drag["rect"]
            rect = (rx0 + x - sx, ry0 + y - sy,
                    rx1 + x - sx, ry1 + y - sy)
            if drag["mode"] == "move_obj":
                rect = self._snap_rect(
                    rect, event,
                    exclude=("region_obj",
                             self.selected_region_obj[1])
                    if self.selected_region_obj else None)
        else:  # resize
            rx0, ry0, _rx1, _ry1 = drag["rect"]
            rect = (rx0, ry0, max(x, rx0 + 10), max(y, ry0 + 10))
        drag["cur"] = rect
        self.canvas.delete("region_preview")
        x0, y0, x1, y1 = [v * self.zoom for v in rect]
        self.canvas.create_rectangle(
            x0, y0, x1, y1, outline=SEL_BLUE, width=1,
            dash=(3, 3), fill=SEL_BLUE, stipple="gray12",
            tags="region_preview")
        # Los cuadritos de seleccion siguen al objeto en vivo,
        # en la posicion exacta donde va a quedar al soltar
        # (antes se quedaban en el origen y parecia que el
        # objeto caia en otro lugar).
        if drag["mode"] == "move_obj":
            self._draw_handle_selection(
                "region_obj_sel", rect, pad=3)
            self.canvas.tag_raise("region_preview")
        elif drag["mode"] == "move_sel":
            self._draw_handle_selection(
                "region_sel", rect, pad=0)
            self.canvas.tag_raise("region_preview")

    def _region_release(self, event):
        # El punto final es donde se suelta, no el ultimo arrastre
        self._region_drag_to(event)
        drag = self._region_drag
        self._region_drag = None
        self.canvas.delete("region_preview")
        self.canvas.delete("align_guide")
        if not drag:
            return
        rect = drag.get("cur") or drag.get("rect")
        if drag["mode"] == "new":
            if not rect or rect[2] - rect[0] < 8 \
                    or rect[3] - rect[1] < 8:
                self.set_status(
                    "▭ Arrastra sobre la hoja para seleccionar "
                    "la región que quieras.")
                return
            page_rect = self.doc[self.pageno].rect
            rect = (max(rect[0], 0), max(rect[1], 0),
                    min(rect[2], page_rect.width),
                    min(rect[3], page_rect.height))
            self.region_sel = (self.pageno, rect)
            self._draw_region_selection()
            self.set_status(
                "▭ Región seleccionada. Ctrl+C copiar, Ctrl+X "
                "cortar, Supr eliminar dejando blanco, o clic "
                "derecho para las opciones. Arrastra dentro "
                "para moverla o la esquina para ajustarla.")
        elif drag["mode"] in ("move_sel", "resize_sel"):
            self.region_sel = (self.pageno, rect)
            self._draw_region_selection()
        elif drag["mode"] in ("move_obj", "resize_obj"):
            if rect == drag["rect"]:
                self._draw_region_obj_selection()
                return
            pageno, xref = self.selected_region_obj
            self.push_undo()
            if pdfcore.move_pasted_region(
                    self.doc, pageno, xref, rect):
                self.show_page()
                self._refresh_thumbnail(pageno)
                self._refresh_dirty()
                self._draw_region_obj_selection()
                self.set_status(
                    "▭ Objeto pegado movido. Ctrl+Z lo deshace. "
                    "Guarda con «💾 Guardar».")
            else:
                self._rollback_push()
                self.selected_region_obj = None
                self.show_page()

    def copy_region(self):
        if not self.doc or not self.region_sel:
            self.set_status("▭ Primero selecciona una región "
                            "arrastrando sobre la hoja.")
            return False
        pageno, rect = self.region_sel
        png = pdfcore.copy_region_png(self.doc, pageno, rect)
        self.region_clipboard = {
            "png": png, "w": rect[2] - rect[0],
            "h": rect[3] - rect[1]}
        self._clip_kind = "region"
        # Tambien como imagen al portapapeles de Windows (Word)
        try:
            import io
            from PIL import Image
            img = Image.open(io.BytesIO(png))
            _copy_image_to_windows_clipboard(img)
        except Exception:
            pass
        # Despues de copiar al sistema: si la secuencia cambia,
        # lo nuevo copiado vino de fuera y manda eso al pegar.
        self._clip_seq = _clipboard_sequence()
        self.set_status(
            "📋 Región copiada. Ctrl+V la pega en esta u otra "
            "hoja/PDF como objeto movible; también va como "
            "imagen para pegarla en Word.")
        return True

    def paste_region(self, point=None):
        if not self.doc or not self.region_clipboard:
            self.set_status("▭ Primero copia una región con "
                            "Ctrl+C.")
            return False
        clip = self.region_clipboard
        if point is None:
            pr = self.doc[self.pageno].rect
            point = ((pr.width - clip["w"]) / 2,
                     (pr.height - clip["h"]) / 2)
        self.push_undo()
        xref, _rect = pdfcore.paste_region(
            self.doc, self.pageno, point, clip["png"],
            clip["w"], clip["h"])
        self.selected_region_obj = (self.pageno, xref)
        self.region_sel = None
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        self._draw_region_obj_selection()
        self.set_status(
            "📌 Región pegada y seleccionada: arrástrala para "
            "moverla, tira de cualquier esquina para cambiar tamaño, "
            "Supr para borrarla. Ctrl+Z deshace.")
        return True

    def delete_region_content(self):
        if not self.doc or not self.region_sel:
            return False
        pageno, rect = self.region_sel
        self.push_undo()
        if pdfcore.delete_region(self.doc, pageno, rect):
            self.region_sel = None
            self.show_page()
            self._refresh_thumbnail(pageno)
            self._refresh_dirty()
            self.set_status(
                "🗑 Región eliminada, quedó fondo blanco. "
                "Ctrl+Z lo regresa. Guarda con «💾 Guardar».")
            return True
        self._rollback_push()
        return False

    def cut_region(self):
        if self.copy_region():
            return self.delete_region_content()
        return False

    def delete_selected_region_obj(self):
        if not self.doc or not self.selected_region_obj:
            return False
        pageno, xref = self.selected_region_obj
        self.push_undo()
        if pdfcore.delete_pasted_region(self.doc, pageno, xref):
            self.selected_region_obj = None
            self.show_page()
            self._refresh_thumbnail(pageno)
            self._refresh_dirty()
            self.set_status("🗑 Objeto pegado borrado. Ctrl+Z "
                            "lo regresa.")
            return True
        self._rollback_push()
        return False

    # ---------- Copiar formato (brocha tipo Word) ----------
    def _brush_banner_show(self, text):
        """Aviso grande arriba de la hoja guiando la brocha:
        Paso 1 copiar, Paso 2 aplicar. La barra de estado de
        abajo sola no se notaba y Luis no sabia en que paso iba."""
        try:
            if self._brush_banner is None:
                banner = tk.Frame(
                    self.viewer_panel, bg=ACCENT,
                    highlightthickness=1,
                    highlightbackground=ACCENT_DARK)
                self._brush_banner_label = tk.Label(
                    banner, text="", font=("Segoe UI", 11, "bold"),
                    bg=ACCENT, fg="white", padx=12, pady=6,
                    wraplength=640, justify=tk.LEFT)
                self._brush_banner_label.pack(side=tk.LEFT)
                tk.Button(
                    banner, text="✕ Cancelar", font=FONT_SMALL,
                    bg=ACCENT, fg="white", relief=tk.FLAT, bd=0,
                    padx=8, pady=4, cursor="hand2",
                    activebackground=ACCENT_DARK,
                    activeforeground="white",
                    command=self._brush_cancel).pack(
                        side=tk.RIGHT, padx=(0, 4))
                self._brush_banner = banner
            self._brush_banner_label.config(text=text)
            self._brush_banner.place(relx=0.5, y=8, anchor="n")
            self._brush_banner.lift()
        except Exception:
            pass

    def _brush_banner_hide(self):
        try:
            if self._brush_banner is not None:
                self._brush_banner.place_forget()
            self.canvas.delete("brush_source")
        except Exception:
            pass

    def _brush_cancel(self):
        self._brush_lock = False
        self._brush_fmt = None
        self.set_tool("mano")
        self.set_status("Copiar formato cancelado.")

    def _brush_mark_source(self, rect):
        """Marca con recuadro azul el texto del que se copio
        el formato, para que se vea que el Paso 1 si se hizo."""
        try:
            self.canvas.delete("brush_source")
            z = self.zoom
            self.canvas.create_rectangle(
                rect[0] * z - 3, rect[1] * z - 3,
                rect[2] * z + 3, rect[3] * z + 3,
                outline=SEL_BLUE, width=2, dash=(5, 3),
                fill=SEL_BLUE, stipple="gray12",
                tags="brush_source")
        except Exception:
            pass

    def _activate_brush(self):
        """Boton Copiar formato. Un clic la activa; doble clic
        la deja fija para aplicar varias veces; clic ya activa
        la apaga. Si esta editando un texto y ya habia un
        formato copiado, se lo aplica ahi mismo sin salir."""
        import time
        now = time.time()
        doble = now - self._brush_btn_at < 0.45
        self._brush_btn_at = now
        if self.edit_entry is not None and self._brush_fmt:
            self._set_format_bar(dict(self._brush_fmt))
            self._on_format_changed()
            self.set_status(
                "Formato copiado aplicado al texto que estás "
                "editando. Clic fuera guarda como lo dejaste.")
            return
        if self.tool == "copiar_formato":
            if doble:
                self._brush_lock = True
                self.set_status(
                    "Copiar formato fijo: aplica las veces "
                    "que quieras. Esc o el botón otra vez lo "
                    "apaga.")
                if self._brush_fmt:
                    self._brush_banner_show(
                        "Paso 2 de 2: da clic o arrastra sobre "
                        "el texto que quieres que se ponga igual"
                        "  (fijo: varias veces)")
                else:
                    self._brush_banner_show(
                        "Paso 1 de 2: da clic en el texto cuyo "
                        "formato quieres copiar")
            else:
                self._brush_cancel()
            return
        # Cada vez que se activa empieza de cero en el Paso 1:
        # antes conservaba el formato de la vez anterior y el
        # primer clic APLICABA ese formato viejo sobre el texto
        # que Luis queria copiar, por eso parecia que no
        # funcionaba.
        self._brush_fmt = None
        self._brush_lock = bool(doble)
        if self.edit_entry is not None:
            # Copiar el formato del texto que esta editando;
            # al cambiar de herramienta la edicion se aplica
            # sola, como ya hacia, y no se pierde nada.
            self._brush_fmt = self._current_format()
        self.set_tool("copiar_formato")
        if self._brush_fmt:
            self._brush_banner_show(
                "Paso 2 de 2: da clic o arrastra sobre el "
                "texto que quieres que se ponga igual")
            self.set_status(
                "Formato copiado del texto que editabas "
                f"({self._brush_describe(self._brush_fmt)}). "
                "Ahora da clic o arrastra sobre el texto que "
                "quieres que se ponga igual.")
        else:
            self._brush_banner_show(
                "Paso 1 de 2: da clic en el texto cuyo "
                "formato quieres copiar")
            self.set_status(
                "Copiar formato, Paso 1 de 2: da clic justo "
                "sobre el texto que te gusta cómo se ve y se "
                "copia su formato (letra, tamaño, negrita, "
                "color).")

    @staticmethod
    def _brush_describe(fmt):
        partes = [fmt.get("family", ""), f"{fmt.get('size', 0):g}"]
        if fmt.get("bold"):
            partes.append("negrita")
        if fmt.get("italic"):
            partes.append("cursiva")
        if fmt.get("underline"):
            partes.append("subrayado")
        return ", ".join(p for p in partes if p)

    def _brush_copy_at(self, x, y, rect=None):
        """Primer clic/arrastre de la brocha: copia el formato
        del texto bajo el cursor (o el dominante del area)."""
        fmt = None
        source_rect = rect
        if rect is None:
            box = pdfcore.find_text_box_at(
                self.doc, self.pageno, x, y,
                tol=6 / self.zoom + 2)
            if box is not None:
                fmt = dict(box["fmt"])
                source_rect = box["rect"]
            else:
                info = pdfcore.find_word_at(
                    self.doc, self.pageno, x, y)
                if info is not None:
                    word = info["word"]
                    segs = word.get("segments") or []
                    if segs:
                        fmt = dict(max(
                            segs, key=lambda s: len(s["text"]))
                            ["fmt"])
                    else:
                        fmt = dict(word["fmt"])
                    fmt["align"] = info["line"].get("align",
                                                    "left")
                    source_rect = info["bbox"]
        else:
            info = pdfcore.area_text_info(
                self.doc, self.pageno, rect)
            if info["words"]:
                fmt = dict(info["fmt"])
        if fmt is None:
            self._brush_banner_show(
                "Paso 1 de 2: ahí no hay texto. Da clic justo "
                "sobre las palabras que te gustan cómo se ven")
            self.set_status(
                "Ahí no hay texto para copiar su formato. "
                "Da clic justo sobre las palabras que te "
                "gustan cómo se ven.")
            return False
        fmt.pop("_width", None)
        self._brush_fmt = fmt
        self._set_format_bar(dict(fmt))
        if source_rect:
            self._brush_mark_source(source_rect)
        self._brush_banner_show(
            f"✓ Formato copiado ({self._brush_describe(fmt)}). "
            "Paso 2 de 2: clic en la palabra o arrastra sobre "
            "el texto que quieres igual")
        self.set_status(
            f"Formato copiado: {self._brush_describe(fmt)}. "
            "Paso 2 de 2: da clic en la palabra, o arrastra "
            "sobre todo el texto, que quieres que se ponga "
            "igual. Esc cancela.")
        return True

    def _brush_apply_textbox(self, box):
        fmt = dict(self._brush_fmt)
        fmt["_width"] = box["fmt"].get("_width") or (
            box["rect"][2] - box["rect"][0])
        self.push_undo()
        result = pdfcore.update_text_box(
            self.doc, self.pageno, box["xref"], box["text"],
            fmt, point=(box["rect"][0], box["rect"][1]),
            height_pt=box["rect"][3] - box["rect"][1])
        if not result:
            self._rollback_push()
            return False
        self.selected_textbox = (self.pageno, result[0])
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._draw_textbox_selection()
        self._refresh_dirty()
        self.set_status(
            "✅ Formato aplicado a la caja de texto, sin "
            "cambiar sus palabras. Ctrl+Z lo deshace. Guarda "
            "con «💾 Guardar».")
        return True

    def _brush_apply_at(self, x, y, rect=None):
        """Segundo clic/arrastre: aplica el formato copiado
        sin cambiar las palabras ni desacomodar nada."""
        if rect is None:
            box = pdfcore.find_text_box_at(
                self.doc, self.pageno, x, y,
                tol=6 / self.zoom + 2)
            if box is not None:
                return self._brush_apply_textbox(box)
            info = pdfcore.find_word_at(
                self.doc, self.pageno, x, y)
            if info is None:
                self._brush_banner_show(
                    "Paso 2 de 2: ahí no hay texto. Da clic "
                    "justo sobre las palabras o arrastra "
                    "sobre el texto")
                self.set_status(
                    "Ahí no hay texto para aplicar el "
                    "formato. Da clic justo sobre las palabras.")
                return False
            # Una palabra suelta puede crecer hacia el espacio
            # libre de su renglon/celda; si es la ultima y no
            # hay celda, hasta el margen derecho de la hoja.
            right = info["avail_right"]
            if info["index"] + 1 >= len(info["line"]["words"]) \
                    and not info.get("cell"):
                right = max(right, self.doc[self.pageno]
                            .rect.width - 36)
            rect = info["bbox"]
            self.push_undo()
            n = pdfcore.apply_format_in_rect(
                self.doc, self.pageno, rect, self._brush_fmt,
                right_limit=right)
        else:
            self.push_undo()
            n = pdfcore.apply_format_in_rect(
                self.doc, self.pageno, rect, self._brush_fmt)
            if not n:
                # Area sin texto normal: si marco una caja de
                # texto, el formato va para esa caja.
                cx = (rect[0] + rect[2]) / 2
                cy = (rect[1] + rect[3]) / 2
                box = pdfcore.find_text_box_at(
                    self.doc, self.pageno, cx, cy, tol=2)
                if box is not None:
                    self._rollback_push()
                    return self._brush_apply_textbox(box)
        if not n:
            self._rollback_push()
            self._brush_banner_show(
                "Paso 2 de 2: en esa área no hay texto. "
                "Arrastra justo sobre las palabras")
            self.set_status(
                "En esa área no hay texto para aplicar el "
                "formato. Arrastra justo sobre las palabras.")
            return False
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        self.set_status(
            f"✅ Formato aplicado a {n} "
            f"{'palabra' if n == 1 else 'palabras'}, sin "
            "cambiar el texto. Ctrl+Z lo deshace. Guarda con "
            "«💾 Guardar».")
        return True

    def _brush_after_apply(self, applied):
        # Como Word: un solo uso y la brocha se apaga, salvo
        # que Luis la haya dejado fija con doble clic.
        if applied and self._brush_lock:
            self._brush_banner_show(
                "✓ Aplicado. Sigue dando clic o arrastrando "
                "para aplicar otra vez, o Esc para terminar")
        elif applied:
            mensaje = self.status.cget("text")
            self.set_tool("mano")
            self.set_status(mensaje)

    def on_press(self, event):
        if not self.doc or self._moving_box:
            return
        # Clic fuera de la caja que se esta escribiendo: se
        # aplica y queda seleccionada; ese mismo clic ya no
        # crea otra caja (si fue en zona vacia, solo la suelta;
        # si fue sobre la caja, la agarra para moverla).
        if self.edit_entry is not None and (
                getattr(self.edit_entry, "_textbox_editor", False)
                or getattr(self.edit_entry, "_area_editor", False)):
            bbox = self.canvas.bbox(self.edit_window_id) \
                if self.edit_window_id is not None else None
            cx = self.canvas.canvasx(event.x)
            cy = self.canvas.canvasy(event.y)
            # Puntito/borde de la caja: es para estirarla o
            # moverla, no un clic fuera que guarda.
            if self._edit_handle_at(event):
                return
            if bbox is None or not (bbox[0] <= cx <= bbox[2]
                                    and bbox[1] <= cy <= bbox[3]):
                was_area = getattr(self.edit_entry,
                                   "_area_editor", False)
                self._commit_inline_edit()
                if was_area:
                    # Ese clic solo guardo el area, como la dejo
                    # acomodada; no empieza otra area encima.
                    return
        tool = self.tool
        if tool != "seleccion":
            self.clear_text_selection()
        if tool == "copiar_formato":
            # La brocha manda: clic copia/aplica, arrastre
            # copia/aplica sobre el area marcada. Nada de
            # agarrar figuras o cajas para moverlas.
            self._brush_drag = (
                self.canvas.canvasx(event.x),
                self.canvas.canvasy(event.y))
            self.canvas.delete("drag_sel")
            return
        # Esquina/lado del objeto seleccionado: redimensionar
        # manda sobre mover/editar.
        if self._obj_resize_press(event):
            return
        # Figura ya puesta: se puede agarrar y mover de inmediato.
        # Con herramienta de figura siempre; con Editar/Añadir solo
        # si esa figura ya estaba seleccionada (para no estorbar
        # al escribir encima de una figura sin seleccionar).
        if tool == "figura_sel" or tool in SHAPE_TOOLS:
            if self._shape_press(event):
                return
            self.clear_all_selections()
        elif tool in ("editar", "anadir_texto") \
                and self.selected_shape:
            x, y = self._pdf_point(event)
            hit = pdfcore.find_shape_at(
                self.doc, self.pageno, x, y, tol=8 / self.zoom + 3)
            if hit and (self.pageno, hit["xref"]) == \
                    self.selected_shape and self._shape_press(event):
                return
            self.selected_shape = None
            self.canvas.delete("shape_sel")
        elif tool == "buscar":
            self.clear_all_selections()
        if tool == "region":
            self._region_press(event)
            return
        if tool in ("editar", "mano") and \
                self.selected_region_obj and \
                self.selected_region_obj[0] == self.pageno:
            x, y = self._pdf_point(event)
            hit = pdfcore.find_pasted_region_at(
                self.doc, self.pageno, x, y, tol=8 / self.zoom + 2)
            if hit and hit["xref"] == self.selected_region_obj[1]:
                self._region_press(event)
                return
        # Caja de texto: si el clic cae en una caja (o en la
        # manija «✥ Mover» de la seleccionada) se agarra y se
        # mueve, sin entrar a editar. Si habia una seleccionada
        # y el clic fue en zona vacia, ese clic SOLO la suelta:
        # no crea otra caja ni edita el parrafo de abajo (eso se
        # sentia raro: queria soltarla y salia otra caja).
        if tool in ("editar", "anadir_texto", "figura_sel",
                    "mano", "seleccion"):
            had_textbox = self.selected_textbox is not None
            if self._textbox_press(event):
                return
            if had_textbox and tool != "mano":
                self.set_status(
                    "Caja de texto soltada. Clic en la hoja para "
                    "seguir con otra cosa.")
                return
        if tool == "mano":
            self._drag_start = (event.x, event.y)
            self.canvas.scan_mark(event.x, event.y)
        elif tool == "buscar":
            self.search_entry.focus_set()
        elif tool == "editar":
            self._area_press(event)
        elif tool == "seleccion":
            self._sel_start = (self.canvas.canvasx(event.x),
                               self.canvas.canvasy(event.y))
            self._sel_anchor = self._pdf_point(event)
            self._update_text_selection(self._sel_anchor)
        elif tool in DRAG_TOOLS:
            self._sel_start = (self.canvas.canvasx(event.x),
                               self.canvas.canvasy(event.y))
            self.canvas.delete("drag_sel")
        elif tool == "anadir_texto":
            self._start_add_text(event)
        elif tool in ("anadir_imagen", "firmar"):
            self._place_pending_image(event)
        elif tool == "nota":
            self._place_note(event)
        elif tool == "sello":
            self._place_stamp(event)
        elif tool in SHAPE_TOOLS:
            self._shape_start = (self.canvas.canvasx(event.x),
                                 self.canvas.canvasy(event.y))
            self.canvas.delete("shape_preview")

    def on_drag(self, event):
        if self._brush_drag:
            x0, y0 = self._brush_drag
            x1 = self.canvas.canvasx(event.x)
            y1 = self.canvas.canvasy(event.y)
            self.canvas.delete("drag_sel")
            if abs(x1 - x0) + abs(y1 - y0) >= 6:
                self.canvas.create_rectangle(
                    x0, y0, x1, y1, outline=SEL_BLUE, width=1,
                    dash=(3, 3), fill=SEL_BLUE, stipple="gray12",
                    tags="drag_sel")
        elif self._area_drag:
            self._area_drag_to(event)
        elif self._obj_resize:
            self._obj_resize_drag(event)
        elif self._region_drag:
            self._region_drag_to(event)
        elif self._textbox_move:
            self._textbox_drag(event)
        elif self.tool == "mano" and self._drag_start:
            self.canvas.scan_dragto(event.x, event.y, gain=1)
            if self._page_img_w and \
                    self._page_img_w <= self.canvas.winfo_width():
                # La hoja cabe completa: se queda centrada, la
                # mano solo la mueve verticalmente.
                self.canvas.xview_moveto(0)
        elif self.tool == "seleccion" and self._sel_anchor:
            self._update_text_selection(self._pdf_point(event))
        elif self.tool in DRAG_TOOLS and self._sel_start:
            x0, y0 = self._sel_start
            x1 = self.canvas.canvasx(event.x)
            y1 = self.canvas.canvasy(event.y)
            self.canvas.delete("drag_sel")
            self.canvas.create_rectangle(
                x0, y0, x1, y1, outline=SEL_BLUE, width=1,
                dash=(3, 3), fill=SEL_BLUE, stipple="gray12",
                tags="drag_sel")
        elif self.tool in SHAPE_TOOLS and self._shape_start:
            x1, y1 = self._shape_end(event)
            self._draw_shape_preview(self.tool[4:],
                                     self._shape_start[0],
                                     self._shape_start[1], x1, y1)
        elif self._shape_move:
            self._shape_move_drag(event)

    def on_release(self, event):
        if self._brush_drag:
            x0, y0 = self._brush_drag
            self._brush_drag = None
            self.canvas.delete("drag_sel")
            x1 = self.canvas.canvasx(event.x)
            y1 = self.canvas.canvasy(event.y)
            if abs(x1 - x0) + abs(y1 - y0) < 6:
                x, y = self._pdf_point(event)
                if self._brush_fmt is None:
                    self._brush_copy_at(x, y)
                else:
                    self._brush_after_apply(
                        self._brush_apply_at(x, y))
            else:
                rect = (min(x0, x1) / self.zoom,
                        min(y0, y1) / self.zoom,
                        max(x0, x1) / self.zoom,
                        max(y0, y1) / self.zoom)
                if self._brush_fmt is None:
                    self._brush_copy_at(0, 0, rect=rect)
                else:
                    self._brush_after_apply(
                        self._brush_apply_at(0, 0, rect=rect))
            return
        if self._area_drag:
            self._area_release(event)
            return
        if self._obj_resize:
            self._obj_resize_release(event)
            return
        if self._region_drag:
            self._region_release(event)
            return
        if self._textbox_move:
            self._textbox_release(event)
            return
        if self.tool == "seleccion" and self._sel_anchor:
            px, py = self._pdf_point(event)
            moved = abs(self.canvas.canvasx(event.x)
                        - self._sel_start[0]) + \
                abs(self.canvas.canvasy(event.y)
                    - self._sel_start[1])
            near = any(r[0] - 3 <= px <= r[2] + 3
                       and r[1] - 3 <= py <= r[3] + 3
                       for r in (w[:4] for w in
                                 self._page_words_cached()))
            if moved < 6 and not near:
                self.clear_text_selection()
            else:
                self._update_text_selection((px, py))
            self._sel_anchor = None
            self._sel_start = None
            if self.text_selection and \
                    self.text_selection.get("text"):
                n = len(self.text_selection["rects"])
                self.set_status(
                    f"🖱 {n} palabras seleccionadas en azul. "
                    f"Ctrl+C o clic derecho → Copiar. Clic en "
                    f"otro lado para quitar la selección.")
            else:
                self.set_status(
                    "Ahí no hay texto para seleccionar. Arrastra "
                    "justo sobre las palabras.")
            return
        if self.tool in SHAPE_TOOLS and self._shape_start:
            self._shape_release(event)
            return
        if self._shape_move:
            self._shape_move_release(event)
            return
        if self.tool not in DRAG_TOOLS or not self._sel_start:
            return
        x0, y0 = self._sel_start
        x1 = self.canvas.canvasx(event.x)
        y1 = self.canvas.canvasy(event.y)
        self._sel_start = None
        self.canvas.delete("drag_sel")
        rect = (min(x0, x1) / self.zoom, min(y0, y1) / self.zoom,
                max(x0, x1) / self.zoom, max(y0, y1) / self.zoom)
        if rect[2] - rect[0] < 4 or rect[3] - rect[1] < 4:
            return
        tool = self.tool
        if tool in ("resaltado", "subrayado"):
            fn = (pdfcore.highlight_text if tool == "resaltado"
                  else pdfcore.underline_text)
            self.push_undo()
            n = fn(self.doc, self.pageno, rect)
            if not n:
                self._rollback_push()
            if n:
                self.show_page()
                self._refresh_thumbnail(self.pageno)
                nombre = "Resaltado" if tool == "resaltado" else "Subrayado"
                self.set_status(f"✅ {nombre} aplicado a {n} palabras. "
                                f"Guarda con «💾 Guardar».")
            else:
                self.set_status("Ahí no hay texto para marcar. "
                                "Arrastra justo sobre las palabras.")
        elif tool == "enlace":
            url = simpledialog.askstring(
                APP_NAME, "Dirección web del enlace (ej. https://...):",
                parent=self)
            if url:
                if not url.startswith(("http://", "https://")):
                    url = "https://" + url
                self.push_undo()
                pdfcore.add_link(self.doc, self.pageno, rect, url)
                self.show_page()
                self._refresh_thumbnail(self.pageno)
                self.set_status(f"🔗 Enlace añadido: {url} "
                                f"Guarda con «💾 Guardar».")

    # ---------- Figuras tipo Word: dibujar / mover / borrar ----------
    def _shape_end(self, event):
        """Punto final del arrastre (canvas). Con Shift: cuadrado /
        circulo perfecto, o linea/flecha a multiplos de 45 grados."""
        x0, y0 = self._shape_start
        x1 = self.canvas.canvasx(event.x)
        y1 = self.canvas.canvasy(event.y)
        if event.state & 0x0001:  # Shift
            dx, dy = x1 - x0, y1 - y0
            if self.tool in ("fig_linea", "fig_flecha"):
                import math
                ang = round(math.atan2(dy, dx) / (math.pi / 4)) \
                    * (math.pi / 4)
                length = math.hypot(dx, dy)
                x1 = x0 + length * math.cos(ang)
                y1 = y0 + length * math.sin(ang)
            else:
                side = max(abs(dx), abs(dy))
                x1 = x0 + (side if dx >= 0 else -side)
                y1 = y0 + (side if dy >= 0 else -side)
        return x1, y1

    def _draw_shape_preview(self, kind, x0, y0, x1, y1):
        self.canvas.delete("shape_preview")
        outline = self._rgb_to_hex(self.shape_stroke)
        fill = self._rgb_to_hex(self.shape_fill) \
            if self.shape_fill else ""
        width = max(1, int(self.shape_width * self.zoom))
        rect = (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))
        if kind == "rectangulo":
            self.canvas.create_rectangle(
                *rect, outline=outline, fill=fill, width=width,
                tags="shape_preview")
        elif kind == "circulo":
            self.canvas.create_oval(
                *rect, outline=outline, fill=fill, width=width,
                tags="shape_preview")
        elif kind in ("linea", "flecha"):
            self.canvas.create_line(
                x0, y0, x1, y1, fill=outline, width=width,
                arrow=tk.LAST if kind == "flecha" else None,
                tags="shape_preview")
        else:
            pts = []
            for px, py in pdfcore.shape_points(kind, rect):
                pts += [px, py]
            self.canvas.create_polygon(
                pts, outline=outline, fill=fill, width=width,
                tags="shape_preview")

    def _shape_release(self, event):
        kind = self.tool[4:]
        x0, y0 = self._shape_start
        x1, y1 = self._shape_end(event)
        self._shape_start = None
        self.canvas.delete("shape_preview")
        p0 = (x0 / self.zoom, y0 / self.zoom)
        p1 = (x1 / self.zoom, y1 / self.zoom)
        if kind in ("linea", "flecha"):
            import math
            if math.hypot(p1[0] - p0[0], p1[1] - p0[1]) < 6:
                return
        elif abs(p1[0] - p0[0]) < 4 or abs(p1[1] - p0[1]) < 4:
            return
        self.push_undo()
        xref = pdfcore.add_shape(
            self.doc, self.pageno, kind, p0, p1,
            stroke=self.shape_stroke, fill=self.shape_fill,
            width=self.shape_width)
        self.selected_shape = (self.pageno, xref)
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        nombre = SHAPE_TOOLS[self.tool][1]
        # Queda seleccionada y lista para mover: la herramienta
        # pasa sola a Mover figura. Clic en zona vacia la suelta
        # y ya puede hacer otra cosa.
        self.set_tool("figura_sel", keep_selection=True)
        self._draw_shape_selection()
        self.set_status(
            f"✅ {nombre} dibujado y seleccionado: arrástralo "
            f"para moverlo, tira de sus esquinas para hacerlo "
            f"más grande o chico, Supr para borrarlo, o clic en "
            f"zona vacía de la hoja para soltarlo y seguir con "
            f"otra cosa. Ctrl+Z lo deshace.")

    def _draw_shape_selection(self):
        self.canvas.delete("shape_sel")
        if not self.doc or not self.selected_shape:
            return
        pageno, xref = self.selected_shape
        if pageno != self.pageno:
            return
        shape = None
        for s in pdfcore.list_shapes(self.doc, pageno):
            if s["xref"] == xref:
                shape = s
                break
        if shape is None:
            self.selected_shape = None
            self._sel_handle_rects.pop("shape", None)
            return
        self._sel_handle_rects["shape"] = (shape["rect"], 4)
        self._draw_handle_selection(
            "shape_sel", shape["rect"], pad=4)

    def _shape_press(self, event):
        """Selecciona la figura bajo el clic y prepara su arrastre.
        Devuelve True si habia figura."""
        if not self.doc:
            return False
        x, y = self._pdf_point(event)
        shape = pdfcore.find_shape_at(
            self.doc, self.pageno, x, y, tol=8 / self.zoom + 3)
        if shape is None:
            return False
        self.selected_shape = (self.pageno, shape["xref"])
        self.selected_textbox = None
        self.canvas.delete("textbox_sel")
        self._load_shape_style(shape)
        self.canvas.focus_set()
        self._draw_shape_selection()
        # Fantasma EXACTO sobre la figura (su forma y su rect,
        # sin desplazamiento): lo que se ve al arrastrar es
        # donde queda al soltar.
        x0, y0, x1, y1 = [v * self.zoom for v in shape["rect"]]
        self.canvas.delete("shape_ghost")
        self.canvas.delete("shape_preview")
        if shape.get("kind"):
            self._draw_shape_preview(shape["kind"], x0, y0, x1, y1)
        self.canvas.create_rectangle(
            x0, y0, x1, y1, outline=SEL_BLUE, width=1,
            dash=(3, 3), tags="shape_ghost")
        self.canvas.tag_raise("shape_sel")
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        self._shape_move = {
            "start": (cx, cy), "applied": (0.0, 0.0),
            "rect": shape["rect"], "cur": shape["rect"],
            "moved": False}
        self.set_status("🖱 Figura seleccionada: arrástrala para "
                        "moverla, tira de sus esquinas o lados "
                        "para cambiar su tamaño (Shift conserva "
                        "la proporción), clic en zona vacía o Esc "
                        "para soltarla, Supr para borrarla.")
        return True

    def _shape_move_drag(self, event):
        # Posicion ABSOLUTA: destino = rect original + lo que se
        # movio el cursor desde donde la agarro (conserva el
        # punto exacto de agarre, sin snap ni redondeo). El
        # fantasma se coloca en ese destino, no se acumulan
        # pasitos que puedan desfasarse del cursor.
        mv = self._shape_move
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        total = (cx - mv["start"][0], cy - mv["start"][1])
        if abs(total[0]) + abs(total[1]) > 3:
            mv["moved"] = True
        r = mv["rect"]
        cur = (r[0] + total[0] / self.zoom,
               r[1] + total[1] / self.zoom,
               r[2] + total[0] / self.zoom,
               r[3] + total[1] / self.zoom)
        cur = self._snap_rect(
            cur, event,
            exclude=("shape", self.selected_shape[1])
            if self.selected_shape else None)
        mv["cur"] = cur
        applied = ((cur[0] - r[0]) * self.zoom,
                   (cur[1] - r[1]) * self.zoom)
        step = (applied[0] - mv["applied"][0],
                applied[1] - mv["applied"][1])
        mv["applied"] = applied
        if step != (0.0, 0.0):
            self.canvas.move("shape_sel", *step)
            self.canvas.move("shape_ghost", *step)
            self.canvas.move("shape_preview", *step)

    def _shape_move_release(self, event):
        # Primero el fantasma llega al punto exacto donde se
        # suelta, y ahi mismo se aplica: sin salto al soltar.
        self._shape_move_drag(event)
        mv = self._shape_move
        self._shape_move = None
        self.canvas.delete("shape_ghost")
        self.canvas.delete("shape_preview")
        self.canvas.delete("align_guide")
        if not mv["moved"] or not self.selected_shape:
            self._draw_shape_selection()
            return
        pageno, xref = self.selected_shape
        self.push_undo()
        new_xref = pdfcore.move_shape_to(
            self.doc, pageno, xref, mv["cur"])
        if new_xref:
            self.selected_shape = (pageno, new_xref)
        else:
            self._rollback_push()
        self.show_page()
        self._refresh_thumbnail(pageno)
        self._refresh_dirty()
        self.set_status("✅ Figura movida a donde la soltaste. "
                        "Ctrl+Z lo deshace. Guarda con "
                        "«💾 Guardar».")

    def delete_selected_shape(self):
        if not self.doc or not self.selected_shape:
            self.set_status("Primero selecciona una figura con "
                            "«🖱 Mover figura» y luego bórrala.")
            return False
        pageno, xref = self.selected_shape
        self.push_undo()
        if pdfcore.delete_shape(self.doc, pageno, xref):
            self.selected_shape = None
            self.show_page()
            self._refresh_thumbnail(pageno)
            self._refresh_dirty()
            self.set_status("🗑 Figura borrada. Ctrl+Z la regresa. "
                            "Guarda con «💾 Guardar».")
            return True
        self._rollback_push()
        return False

    def _on_delete_key(self, _event):
        if self.edit_entry is not None:
            return
        # No borrar mientras se escribe en buscador u otro campo
        if isinstance(self.focus_get(), (tk.Entry, tk.Text, ttk.Combobox)):
            return
        if self.region_sel:
            self.delete_region_content()
            return "break"
        if self.selected_region_obj:
            self.delete_selected_region_obj()
            return "break"
        if self.selected_textbox:
            self.delete_selected_textbox()
            return "break"
        if not self.selected_shape:
            return
        self.delete_selected_shape()
        return "break"

    # ---------- Alineacion suave y ajuste fino ----------

    def _snap_rect(self, rect, event, exclude=None):
        """Guia visual de alineacion SIN iman: si un borde o el
        centro ya quedo alineado con otro objeto (a 1 px de
        pantalla), dibuja la linea guia, pero la posicion
        NUNCA se ajusta sola: queda exactamente donde Luis
        suelta con el cursor (22/12/2026: sin iman que le robe
        la posicion)."""
        self.canvas.delete("align_guide")
        if not self.doc:
            return rect
        thr = 1.0 / self.zoom
        xs, ys = [], []
        pr = self.doc[self.pageno].rect
        xs.append(pr.width / 2)
        ys.append(pr.height / 2)
        objs = []
        for sh in pdfcore.list_shapes(self.doc, self.pageno):
            objs.append((("shape", sh["xref"]), sh["rect"]))
        for b in pdfcore.list_text_boxes(self.doc, self.pageno):
            objs.append((("textbox", b["xref"]), b["rect"]))
        for r in pdfcore.list_pasted_regions(self.doc, self.pageno):
            objs.append((("region_obj", r["xref"]), r["rect"]))
        for key, r in objs:
            if exclude is not None and key == exclude:
                continue
            xs += [r[0], r[2], (r[0] + r[2]) / 2]
            ys += [r[1], r[3], (r[1] + r[3]) / 2]
        def best(anchors, targets):
            cand = None
            for a in anchors:
                for t in targets:
                    d = t - a
                    if abs(d) <= thr and (cand is None or
                                          abs(d) < abs(cand[0])):
                        cand = (d, t)
            return cand
        bx = best([rect[0], rect[2], (rect[0] + rect[2]) / 2], xs)
        by = best([rect[1], rect[3], (rect[1] + rect[3]) / 2], ys)
        if bx:
            gx = bx[1] * self.zoom
            self.canvas.create_line(
                gx, 0, gx, pr.height * self.zoom,
                fill="#8fb3d9", width=1, dash=(3, 3),
                tags="align_guide")
        if by:
            gy = by[1] * self.zoom
            self.canvas.create_line(
                0, gy, pr.width * self.zoom, gy,
                fill="#8fb3d9", width=1, dash=(3, 3),
                tags="align_guide")
        return rect  # sin ajuste: exacto donde se suelta

    def _on_arrow_key(self, event):
        """Ajuste fino: flechas mueven el objeto seleccionado de
        a 1 punto, Shift+flechas de a 10. Para meter el texto
        justo dentro de un rectangulo sin pelear con el raton."""
        if self.edit_entry is not None or not self.doc:
            return
        if isinstance(self.focus_get(),
                      (tk.Entry, tk.Text, ttk.Combobox)):
            return
        step = 10.0 if (event.state & 0x0001) else 1.0
        dx = {"Left": -step, "Right": step}.get(event.keysym, 0.0)
        dy = {"Up": -step, "Down": step}.get(event.keysym, 0.0)
        if not dx and not dy:
            return
        kind = rect = None
        if self.selected_textbox and \
                self.selected_textbox[0] == self.pageno:
            kind = "textbox"
            box = next((b for b in pdfcore.list_text_boxes(
                self.doc, self.pageno)
                if b["xref"] == self.selected_textbox[1]), None)
            rect = box["rect"] if box else None
        elif self.selected_shape and \
                self.selected_shape[0] == self.pageno:
            kind = "shape"
            sh = next((x for x in pdfcore.list_shapes(
                self.doc, self.pageno)
                if x["xref"] == self.selected_shape[1]), None)
            rect = sh["rect"] if sh else None
        elif self.selected_region_obj and \
                self.selected_region_obj[0] == self.pageno:
            kind = "region_obj"
            reg = next((x for x in pdfcore.list_pasted_regions(
                self.doc, self.pageno)
                if x["xref"] == self.selected_region_obj[1]), None)
            rect = reg["rect"] if reg else None
        if not kind or rect is None:
            return
        new = (rect[0] + dx, rect[1] + dy,
               rect[2] + dx, rect[3] + dy)
        # Deshacer agrupado: mantener la flecha apretada es UN
        # solo paso de deshacer, no cincuenta.
        import time as _t
        now = _t.time()
        last = getattr(self, "_nudge_last", None)
        if not (last and last[0] == kind
                and now - last[1] < 0.9):
            self.push_undo()
        self._nudge_last = (kind, now)
        ok = False
        if kind == "textbox":
            ok = bool(pdfcore.move_text_box_to(
                self.doc, self.pageno,
                self.selected_textbox[1], new))
        elif kind == "shape":
            nx = pdfcore.move_shape_to(
                self.doc, self.pageno,
                self.selected_shape[1], new)
            if nx:
                self.selected_shape = (self.pageno, nx)
                ok = True
        else:
            ok = bool(pdfcore.move_pasted_region(
                self.doc, self.pageno,
                self.selected_region_obj[1], new))
        if not ok:
            self._rollback_push()
            return "break"
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self._refresh_dirty()
        nombres = {"textbox": "Caja de texto",
                   "shape": "Figura",
                   "region_obj": "Objeto pegado"}
        self.set_status(
            f"⌨ {nombres[kind]} en x={new[0]:.0f}, "
            f"y={new[1]:.0f}. Flechas de a 1 punto, "
            f"Shift+flechas de a 10. Ctrl+Z deshace.")
        return "break"

    # ---------- Caja de texto movible ----------
    def _draw_textbox_selection(self):
        self.canvas.delete("textbox_sel")
        self._textbox_tab = None
        if not self.doc or not self.selected_textbox:
            return
        pageno, xref = self.selected_textbox
        if pageno != self.pageno:
            return
        box = None
        for b in pdfcore.list_text_boxes(self.doc, pageno):
            if b["xref"] == xref:
                box = b
                break
        if box is None:
            self.selected_textbox = None
            self._sel_handle_rects.pop("textbox", None)
            return
        self._sel_handle_rects["textbox"] = (box["rect"], 4)
        self._draw_handle_selection(
            "textbox_sel", box["rect"], pad=4)
        # Manija discreta arriba de la caja: pastillita blanca
        # chica con ✥ azul, solo como pista de que se arrastra.
        # La caja tambien se mueve del borde o del interior.
        x0, y0 = box["rect"][0] * self.zoom, box["rect"][1] * self.zoom
        tx0, ty1 = x0 - 4, y0 - 7
        tx1, ty0 = tx0 + 24, ty1 - 15
        self._textbox_tab = (tx0, ty0, tx1, ty1)
        self.canvas.create_rectangle(
            tx0, ty0, tx1, ty1, fill="white",
            outline="#b9d2ec", width=1, tags="textbox_sel")
        self.canvas.create_text(
            (tx0 + tx1) / 2, (ty0 + ty1) / 2, text="✥",
            fill=SEL_BLUE_DARK, font=("Segoe UI", 9),
            tags="textbox_sel")

    def _textbox_press(self, event):
        """Si el clic cae sobre una caja de texto creada (o en
        la manija «✥ Mover» de la seleccionada), la selecciona
        y empieza el arrastre conservando el punto exacto de
        agarre. Devuelve True si fue para la caja (no se crea
        texto nuevo ni se edita el de abajo)."""
        if not self.doc or self.edit_entry is not None:
            return False
        x, y = self._pdf_point(event)
        box = None
        # Manija Mover de la caja ya seleccionada
        if self.selected_textbox and self._textbox_tab:
            cx = self.canvas.canvasx(event.x)
            cy = self.canvas.canvasy(event.y)
            tx0, ty0, tx1, ty1 = self._textbox_tab
            if tx0 <= cx <= tx1 and ty0 <= cy <= ty1:
                box = next(
                    (b for b in pdfcore.list_text_boxes(
                        self.doc, self.pageno)
                     if b["xref"] == self.selected_textbox[1]),
                    None)
        if box is None:
            box = pdfcore.find_text_box_at(
                self.doc, self.pageno, x, y,
                tol=6 / self.zoom + 2)
        if box is None:
            if self.selected_textbox:
                self.selected_textbox = None
                self._textbox_tab = None
                self.canvas.delete("textbox_sel")
            return False
        self.selected_textbox = (self.pageno, box["xref"])
        self.selected_shape = None
        self.canvas.delete("shape_sel")
        self.canvas.focus_set()  # Supr y flechas para la caja
        self.canvas.config(cursor="fleur")
        self._draw_textbox_selection()
        # Vista previa EXACTA donde va a quedar el texto: mismo
        # x (sin el +6 de antes), misma linea base (antes iba
        # centrada vertical y al soltar el texto brincaba),
        # mismos renglones envueltos y misma letra. La tapa
        # blanca cubre el texto en su lugar original mientras
        # se arrastra, para que no se vea doble.
        fmt = box["fmt"]
        size = float(fmt.get("size", 12) or 12)
        x0, y0, x1, y1 = [v * self.zoom for v in box["rect"]]
        self.canvas.delete("textbox_cover")
        self.canvas.delete("textbox_preview")
        self.canvas.create_rectangle(
            x0 - 1, y0 - size * 0.35 * self.zoom,
            x1 + 1, y1 + 1, fill="white", outline="",
            tags="textbox_cover")
        lines = pdfcore._wrap_box_lines(
            box["text"], fmt, box["rect"][2] - box["rect"][0])
        align = fmt.get("align", "left")
        justify = {"center": tk.CENTER, "right": tk.RIGHT}.get(
            align, tk.LEFT)
        preview = self.canvas.create_text(
            x0, y0 - size * 0.275 * self.zoom,
            text="\n".join(lines), anchor=tk.NW,
            width=max(x1 - x0, 1), justify=justify,
            fill=self._rgb_to_hex(
                tuple(fmt.get("color", (0, 0, 0)))),
            font=(TK_FONT_NAMES.get(fmt.get("family"), "Arial"),
                  -max(6, int(round(size * self.zoom))),
                  "bold" if fmt.get("bold") else "normal",
                  "italic" if fmt.get("italic") else "roman"),
            tags="textbox_preview")
        self.canvas.tag_raise("textbox_sel")
        self._textbox_move = {
            "start": (self.canvas.canvasx(event.x),
                      self.canvas.canvasy(event.y)),
            "applied": (0.0, 0.0),
            "rect": box["rect"], "cur": box["rect"],
            "moved": False, "preview": preview}
        self.set_status(
            "🖱 Caja de texto seleccionada: arrástrala con el "
            "cursor a donde quieras y suéltala ahí, queda "
            "exactamente en ese lugar. Doble clic para "
            "editarla, clic en zona vacía para soltarla, "
            "Supr para borrarla.")
        return True

    def _textbox_drag(self, event):
        # Posicion ABSOLUTA desde el punto de agarre: destino =
        # rect original + movimiento del cursor. Sin snap
        # fuerte (solo ajuste suave a 5 px, Alt lo quita) y sin
        # redondeo: el fantasma va exactamente al destino.
        mv = self._textbox_move
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        total = (cx - mv["start"][0], cy - mv["start"][1])
        if abs(total[0]) + abs(total[1]) > 3:
            mv["moved"] = True
        r = mv["rect"]
        cur = (r[0] + total[0] / self.zoom,
               r[1] + total[1] / self.zoom,
               r[2] + total[0] / self.zoom,
               r[3] + total[1] / self.zoom)
        cur = self._snap_rect(
            cur, event,
            exclude=("textbox", self.selected_textbox[1])
            if self.selected_textbox else None)
        mv["cur"] = cur
        applied = ((cur[0] - r[0]) * self.zoom,
                   (cur[1] - r[1]) * self.zoom)
        step = (applied[0] - mv["applied"][0],
                applied[1] - mv["applied"][1])
        mv["applied"] = applied
        if step != (0.0, 0.0):
            self.canvas.move("textbox_sel", *step)
            self.canvas.move("textbox_preview", *step)
            if self._textbox_tab:
                tx0, ty0, tx1, ty1 = self._textbox_tab
                self._textbox_tab = (tx0 + step[0],
                                     ty0 + step[1],
                                     tx1 + step[0],
                                     ty1 + step[1])
        self.canvas.tag_raise("align_guide")

    def _textbox_release(self, event):
        # El fantasma llega primero al punto exacto de soltar y
        # ahi mismo se aplica el rect destino: sin salto.
        self._textbox_drag(event)
        mv = self._textbox_move
        self._textbox_move = None
        self.canvas.delete("textbox_preview")
        self.canvas.delete("textbox_cover")
        self.canvas.delete("textbox_ghost")
        self.canvas.delete("align_guide")
        if not mv["moved"] or not self.selected_textbox:
            self._draw_textbox_selection()
            return
        pageno, xref = self.selected_textbox
        self.push_undo()
        if pdfcore.move_text_box_to(
                self.doc, pageno, xref, mv["cur"]):
            self.show_page()
            self._refresh_thumbnail(pageno)
            self._refresh_dirty()
            self.canvas.focus_set()
            self.set_status(
                "✅ Caja de texto exactamente donde la "
                "soltaste. Ctrl+Z lo deshace. Guarda con "
                "«💾 Guardar».")
        else:
            self._rollback_push()
            self.selected_textbox = None
            self.show_page()

    def _on_textbox_key(self, _event=None):
        # Solo crecer hacia abajo si el texto gano un renglon.
        # NADA de re-justificar reescribiendo el texto al teclear:
        # eso movia palabras y cursor en cada pausa (Luis,
        # 22/12/2026: "cada que pongo una palabra como que
        # brinca"). El justificado se aplica al confirmar, en
        # el PDF; mientras se escribe el texto va estable,
        # como en Word.
        self._resize_textbox_editor()

    def _resize_textbox_editor(self):
        """La caja crece hacia abajo con los renglones y la
        seleccion punteada la sigue. Fondo blanco sin borde:
        en el PDF queda transparente, solo el texto."""
        entry = self.edit_entry
        if not entry or not getattr(entry, "_textbox_editor", False):
            return
        try:
            disp = entry.count("1.0", "end", "displaylines")
            n_lines = disp[0] if disp else 1
        except Exception:
            n_lines = 1
        fmt = self._current_format()
        line_px = fmt["size"] * 1.38 * self.zoom
        # Alto automatico segun renglones, pero si Luis tiro
        # del puntito de arriba/abajo ese alto manda como
        # minimo: la caja no se encoge sola al teclear, y si
        # el texto gana renglones crece para que nada se tape.
        height = int(n_lines * line_px) + 8
        manual_h = getattr(entry, "_box_height_pt", None)
        if manual_h:
            height = max(height, int(manual_h * self.zoom))
        width_px = int(max(
            getattr(entry, "_box_width_pt", 40) * self.zoom, 40))
        dx, dy = self._edit_offset
        geom = (n_lines, height, width_px, round(dx, 2),
                round(dy, 2), self._edit_base_rect)
        if getattr(entry, "_last_geom", None) == geom:
            return  # misma geometria: ni redibujar ni mover nada
        entry._last_geom = geom
        if self.edit_window_id is not None:
            self.canvas.itemconfig(self.edit_window_id,
                                   width=width_px, height=height)
        if self._edit_base_rect:
            x0, y0, _x1, _y1 = self._edit_base_rect
            width_pt = getattr(entry, "_box_width_pt",
                               _x1 - x0)
            self._draw_selection(
                x0 + dx, y0 + dy, x0 + dx + width_pt,
                y0 + dy + height / self.zoom, pad=3,
                show_move=False)
            self.canvas.tag_raise(self.edit_window_id)

    def _on_double_click(self, event):
        """Doble clic: caja de texto se re-edita; con Editar
        texto sobre texto normal se edita SOLO esa palabra."""
        if not self.doc:
            return
        if self.edit_entry is not None:
            if self.tool == "editar":
                self._convert_edit_level(event, "word")
            return
        x, y = self._pdf_point(event)
        box = pdfcore.find_text_box_at(
            self.doc, self.pageno, x, y, tol=6 / self.zoom + 2)
        if box is None:
            if self.tool == "editar":
                self._start_word_edit(x, y)
            return
        self.selected_textbox = (self.pageno, box["xref"])
        self._textbox_move = None
        self.canvas.delete("textbox_preview")
        self.canvas.delete("textbox_cover")
        self.canvas.delete("textbox_ghost")
        self.canvas.delete("align_guide")
        self._set_format_bar(box["fmt"])
        x0, y0, x1, y1 = box["rect"]
        # Tapar el texto original mientras se edita: si la
        # caja se alarga/achica tirando del puntito, el texto
        # de abajo no se asoma ni se ve doble.
        self.canvas.delete("edit_cover")
        self.canvas.create_rectangle(
            x0 * self.zoom - 2, y0 * self.zoom - 2,
            x1 * self.zoom + 2, y1 * self.zoom + 2,
            fill="white", outline="", tags="edit_cover")
        self._draw_selection(x0, y0, x1, y1, show_move=False)
        entry = tk.Text(
            self.canvas, bg="white", fg=TEXT, relief=tk.FLAT, bd=0,
            highlightthickness=0, insertbackground="#1e6fd9",
            wrap=tk.WORD, padx=2, pady=2)
        entry._base_bg = "#ffffff"
        entry._textbox_editor = True
        entry._box_width_pt = box["fmt"].get("_width") or (x1 - x0)
        entry._box_height_pt = y1 - y0
        entry.insert("1.0", box["text"])
        self._edit_offset = (0.0, 0.0)
        self._edit_base_rect = box["rect"]
        self.edit_window_id = self.canvas.create_window(
            x0 * self.zoom, y0 * self.zoom, anchor=tk.NW,
            window=entry,
            width=max(int(entry._box_width_pt * self.zoom), 40),
            height=max(int((y1 - y0) * self.zoom), 16))
        self.edit_entry = entry
        self.edit_span = {"_textbox": box["xref"],
                          "text": box["text"],
                          "_box_width": entry._box_width_pt}
        self._edit_initial_fmt = self._current_format()
        self._edit_done = False
        self._style_edit_entry(entry)
        self._resize_textbox_editor()
        entry.focus_force()
        entry.mark_set(tk.INSERT, "end-1c")
        entry.bind("<Return>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<KP_Enter>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<Shift-Return>", lambda e: None)
        entry.bind("<Escape>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<FocusOut>", self._on_edit_focus_out)
        entry.bind("<KeyRelease>", self._on_textbox_key)
        self.set_status("✏ Editando la caja de texto, fondo "
                        "transparente. Tira del puntito de en "
                        "medio de un lado para alargar la caja "
                        "en esa dirección. Sal con Enter, Esc o "
                        "clic fuera y queda seleccionada para "
                        "moverla con el cursor. Shift+Enter "
                        "renglón nuevo. Vacía y Enter la borra.")

    def delete_selected_textbox(self):
        if not self.doc or not self.selected_textbox:
            return False
        pageno, xref = self.selected_textbox
        self.push_undo()
        if pdfcore.delete_text_box(self.doc, pageno, xref):
            self.selected_textbox = None
            self.show_page()
            self._refresh_thumbnail(pageno)
            self._refresh_dirty()
            self.set_status("🗑 Caja de texto borrada. Ctrl+Z la "
                            "regresa. Guarda con «💾 Guardar».")
            return True
        self._rollback_push()
        return False

    # ---------- Anadir texto (maquina de escribir) ----------
    def _start_add_text(self, event):
        if self.edit_entry is not None:
            self._commit_inline_edit()
        x, y = self._pdf_point(event)
        entry = tk.Text(
            self.canvas, bg="white", fg=TEXT, relief=tk.FLAT, bd=0,
            highlightthickness=0, insertbackground="#1e6fd9",
            wrap=tk.WORD, padx=2, pady=2)
        entry._base_bg = "#ffffff"
        entry._textbox_editor = True
        page_w = self.doc[self.pageno].rect.width
        entry._box_width_pt = min(
            340 / self.zoom, max(page_w - x - 12, 80))
        entry._box_height_pt = None
        self._edit_offset = (0.0, 0.0)
        fmt0 = self._current_format()
        self._edit_base_rect = (x, y, x + entry._box_width_pt,
                                y + fmt0["size"] * 1.38 + 8)
        self._draw_selection(*self._edit_base_rect, show_move=False)
        self.edit_window_id = self.canvas.create_window(
            x * self.zoom, y * self.zoom, anchor=tk.NW,
            window=entry,
            width=int(entry._box_width_pt * self.zoom),
            height=int((fmt0["size"] * 1.38 + 8) * self.zoom))
        self.edit_entry = entry
        self.edit_span = {"_add_at": (x, y), "text": "",
                          "_box_width": entry._box_width_pt}
        self._edit_initial_fmt = None
        self._edit_done = False
        # Se escribe con el formato elegido en la barra de arriba
        self._style_edit_entry(entry)
        entry.focus_force()
        entry.bind("<Return>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<KP_Enter>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<Shift-Return>", lambda e: None)
        entry.bind("<Escape>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<FocusOut>", self._on_edit_focus_out)
        entry.bind("<KeyRelease>", self._on_textbox_key)
        self.set_status("⌨ Escribe el texto nuevo ahí, fondo "
                        "transparente y formato de la barra de "
                        "arriba (incluye Justif.). Tira del "
                        "puntito de en medio de un lado para "
                        "alargar la caja. Sal con Enter, Esc o "
                        "clic fuera: queda seleccionada y la "
                        "arrastras con el cursor a donde "
                        "quieras. Shift+Enter renglón nuevo.")

    # ---------- Imagen / firma / sello / nota ----------
    def _choose_image(self, title, width_pt, ask_width=False):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        path = filedialog.askopenfilename(
            title=title,
            filetypes=[("Imágenes", "*.png *.jpg *.jpeg")])
        if not path:
            return False
        if ask_width:
            cm = simpledialog.askfloat(
                APP_NAME, "Ancho de la firma en centímetros:",
                initialvalue=5.0, minvalue=1.0, maxvalue=20.0, parent=self)
            if cm:
                width_pt = cm * 72 / 2.54
        self.pending_image = (path, width_pt)
        return True

    def _place_pending_image(self, event):
        if not self.pending_image:
            self.set_status("Primero elige la imagen con el botón "
                            "de la cinta.")
            return
        path, width_pt = self.pending_image
        point = self._pdf_point(event)
        try:
            self.push_undo()
            pdfcore.insert_image_at(self.doc, self.pageno, point, path,
                                    width_pt)
            self.show_page()
            self._refresh_thumbnail(self.pageno)
            que = "Firma" if self.tool == "firmar" else "Imagen"
            self.set_status(f"✅ {que} pegada en la página "
                            f"{self.pageno + 1}. Clic otra vez para "
                            f"pegarla en otro lugar, o guarda con "
                            f"«💾 Guardar».")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo pegar:\n{exc}")

    def _choose_stamp(self):
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        hoy = datetime.date.today().strftime("%d/%m/%Y")
        opciones = ["REVISADO", "APROBADO", f"RECIBIDO {hoy}"]
        elegido = _run_choice_dialog(
            self, "Elige el sello", "¿Qué sello quieres poner?",
            [(op, op, "stamp") for op in opciones], kind="stamp")
        if not elegido:
            return False
        self.pending_stamp = elegido
        return True

    def _place_stamp(self, event):
        if not self.pending_stamp:
            return
        point = self._pdf_point(event)
        self.push_undo()
        pdfcore.add_stamp(self.doc, self.pageno, point, self.pending_stamp)
        self.show_page()
        self._refresh_thumbnail(self.pageno)
        self.set_status(f"🔖 Sello «{self.pending_stamp}» puesto. "
                        f"Clic otra vez para ponerlo en otro lugar, "
                        f"o guarda con «💾 Guardar».")

    def _place_note(self, event):
        point = self._pdf_point(event)
        text = simpledialog.askstring(
            APP_NAME, "Escribe tu nota o comentario:", parent=self)
        if text:
            self.push_undo()
            pdfcore.add_note(self.doc, self.pageno, point, text)
            self.show_page()
            self._refresh_thumbnail(self.pageno)
            self.set_status("💬 Nota puesta en la hoja. Se ve como un "
                            "iconito; al abrir el PDF se lee el "
                            "comentario. Guarda con «💾 Guardar».")

    # ---------- Vista: ajustar zoom ----------
    def zoom_fit_page(self):
        if not self.doc:
            return
        rect = self.doc[self.pageno].rect
        cw = max(self.canvas.winfo_width() - 24, 100)
        ch = max(self.canvas.winfo_height() - 24, 100)
        self.zoom = min(max(min(cw / rect.width, ch / rect.height),
                            0.3), 4.0)
        self.show_page()

    def zoom_fit_width(self):
        if not self.doc:
            return
        rect = self.doc[self.pageno].rect
        cw = max(self.canvas.winfo_width() - 24, 100)
        self.zoom = min(max(cw / rect.width, 0.3), 4.0)
        self.show_page()

    # ---------- Edicion de texto EN EL LUGAR (sin ventana) ----------
    # ---------- Niveles de clic: parrafo / palabra / renglon --
    def _bind_edit_levels(self, entry):
        """Doble clic dentro del editor = solo esa palabra;
        triple clic = solo el renglon. El primer clic ya abrio
        el parrafo, asi que el segundo/tercero cae en el editor
        y aqui se convierte el nivel sin perder lo escrito."""
        entry.bind("<Double-Button-1>",
                   lambda e: (self._convert_edit_level(e, "word"),
                              "break")[1])
        entry.bind("<Triple-Button-1>",
                   lambda e: (self._convert_edit_level(e, "line"),
                              "break")[1])

    def _convert_edit_level(self, event, level):
        """Cambia el nivel de edicion en el punto clicado:
        level="word" (doble clic) o "line" (triple clic)."""
        if not self.doc or self.tool != "editar":
            return
        widget = getattr(event, "widget", None)
        if self.edit_entry is not None and widget is self.edit_entry \
                and self.edit_window_id is not None:
            bx, by = self.canvas.coords(self.edit_window_id)
            x = (bx + event.x) / self.zoom
            y = (by + event.y) / self.zoom
        else:
            x = self.canvas.canvasx(event.x) / self.zoom
            y = self.canvas.canvasy(event.y) / self.zoom
        if self.edit_entry is not None:
            # Sin cambios: se cierra sin tocar el PDF y se abre
            # el nivel pedido sobre el mismo punto. Con cambios,
            # primero se aplican y se busca de nuevo en el PDF
            # ya editado.
            if isinstance(self.edit_entry, tk.Text):
                cur = self.edit_entry.get("1.0", "end-1c")
            else:
                cur = self.edit_entry.get()
            orig = (self.edit_span or {}).get("text", "")
            if " ".join(cur.split()) == " ".join(orig.split()):
                self._close_inline_edit()
            else:
                self._commit_inline_edit()
        if level == "word":
            self._start_word_edit(x, y)
        else:
            line = pdfcore.find_line_at(self.doc, self.pageno, x, y)
            if line:
                x0, y0, x1, y1 = line["bbox"]
                self._start_area_edit(
                    (x0 - 2, y0 - 2, x1 + 2, y1 + 2))
            else:
                self.set_status(
                    "✏ Arrastra con el cursor y marca el área "
                    "que quieras editar.")

    def _start_word_edit(self, x, y):
        """Doble clic: edita SOLO esa palabra en su lugar exacto,
        con su formato, sin seleccionar nada mas."""
        if self.edit_entry is not None:
            self._commit_inline_edit()
        info = pdfcore.find_word_at(self.doc, self.pageno, x, y)
        if info is None:
            self.set_status("Ahí no hay una palabra para editar. "
                            "Doble clic justo sobre la palabra.")
            return
        w = info["word"]
        x0, y0, x1, y1 = info["bbox"]
        self._set_format_bar(dict(w["fmt"]))
        self._edit_offset = (0.0, 0.0)
        self._edit_base_rect = (x0, y0, x1, y1)
        self._draw_selection(x0, y0, x1, y1, pad=2, show_move=False)
        entry = tk.Entry(
            self.canvas, bg="white", fg=TEXT, relief=tk.FLAT, bd=0,
            highlightthickness=0, insertbackground="#1e6fd9")
        entry._base_bg = "#ffffff"
        entry._exact_font = True
        entry.insert(0, w["text"])
        # Ancho hasta donde puede crecer sin tapar lo demas
        avail_pt = max(info["avail_right"] - x0, x1 - x0)
        width = max(int(avail_pt * self.zoom), 36)
        height = max(int((y1 - y0) * self.zoom), 12)
        self.edit_window_id = self.canvas.create_window(
            x0 * self.zoom, y0 * self.zoom, anchor=tk.NW,
            window=entry, width=width, height=height)
        self.edit_entry = entry
        self.edit_span = {"_word": info, "text": w["text"],
                          "bbox": info["bbox"]}
        self._edit_initial_fmt = self._current_format()
        self._edit_done = False
        self._style_edit_entry(entry)
        entry.focus_set()
        entry.selection_range(0, tk.END)
        entry.icursor(tk.END)
        entry.bind("<Return>", lambda e: self._commit_inline_edit())
        entry.bind("<KP_Enter>", lambda e: self._commit_inline_edit())
        entry.bind("<Escape>", lambda e: self._cancel_inline_edit())
        entry.bind("<FocusOut>", self._on_edit_focus_out)
        self._bind_edit_levels(entry)
        donde = " dentro de su celda" if info.get("cell") else ""
        self.set_status(
            f"✏ Solo esta palabra{donde}: escribe la nueva y da "
            f"Enter o clic fuera; nada mas se mueve. Esc cancela. "
            f"O arrastra y marca el área que quieras editar.")

    def _start_inline_edit(self, event=None, force_line=False,
                           point=None):
        """Ya NO hay deteccion automatica de parrafo (Luis,
        22/12/2026: le seleccionaba texto que no queria y
        amontonaba palabras). Editar es marcar el area con
        el cursor; un clic simple no selecciona nada."""
        if self.edit_entry is not None:
            self._commit_inline_edit()
        self.set_status(
            "✏ Arrastra con el cursor y marca el área que "
            "quieras usar: si hay algo escrito ahí lo "
            "modificas, y solo eso se toca.")

    # ---------- Edicion por AREA marcada con el cursor ------
    def _area_press(self, event):
        if self.edit_entry is not None:
            self._commit_inline_edit()
            return
        self.clear_all_selections()
        x, y = self._pdf_point(event)
        self._area_drag = {"start": (x, y), "cur": (x, y, x, y)}

    def _area_drag_to(self, event):
        drag = self._area_drag
        if not drag:
            return
        x, y = self._pdf_point(event)
        sx, sy = drag["start"]
        rect = (min(sx, x), min(sy, y), max(sx, x), max(sy, y))
        drag["cur"] = rect
        self.canvas.delete("area_preview")
        x0, y0, x1, y1 = [v * self.zoom for v in rect]
        self.canvas.create_rectangle(
            x0, y0, x1, y1, outline=SEL_BLUE, width=1,
            dash=(3, 3), fill=SEL_BLUE, stipple="gray12",
            tags="area_preview")

    def _area_release(self, event):
        self._area_drag_to(event)
        drag = self._area_drag
        self._area_drag = None
        self.canvas.delete("area_preview")
        if not drag:
            return
        rect = drag.get("cur")
        if not rect or rect[2] - rect[0] < 12 \
                or rect[3] - rect[1] < 10:
            # Clic simple: no se selecciona nada, ni medio
            # documento. Solo el aviso de como se edita.
            self.set_status(
                "✏ Arrastra con el cursor y marca el área que "
                "quieras editar. Doble clic en una palabra "
                "edita solo esa palabra.")
            return
        page_rect = self.doc[self.pageno].rect
        rect = (max(rect[0], 0), max(rect[1], 0),
                min(rect[2], page_rect.width),
                min(rect[3], page_rect.height))
        self._start_area_edit(rect)

    def _start_area_edit(self, rect):
        """Abre el editor limpio exactamente sobre el area que
        Luis marco: con el texto de adentro para modificarlo,
        o vacio para escribir nuevo. Nada fuera se toca."""
        if self.edit_entry is not None:
            self._commit_inline_edit()
        info = pdfcore.area_text_info(self.doc, self.pageno, rect)
        if info["words"]:
            self._set_format_bar(dict(info["fmt"]))
        x0, y0, x1, y1 = rect
        self._edit_offset = (0.0, 0.0)
        self._edit_base_rect = rect
        # Tapar solo el area mientras se edita, para no ver
        # doble el texto original debajo del editor.
        self.canvas.delete("edit_cover")
        self.canvas.create_rectangle(
            x0 * self.zoom, y0 * self.zoom,
            x1 * self.zoom, y1 * self.zoom,
            fill="white", outline="", tags="edit_cover")
        self._draw_selection(x0, y0, x1, y1, pad=3,
                             show_move=False)
        entry = tk.Text(
            self.canvas, bg="white", fg=TEXT, relief=tk.FLAT,
            bd=0, highlightthickness=0,
            insertbackground="#1e6fd9", wrap=tk.WORD,
            padx=2, pady=1)
        entry._base_bg = "#ffffff"
        entry._exact_font = True
        entry._area_editor = True
        entry._area_rect = rect
        entry._area_info = info
        if info["text"]:
            # Con tabuladores entre columnas: el editor muestra
            # el texto EXACTAMENTE como se ve en la hoja, mismos
            # renglones y columnas, sin juntar todo a la
            # izquierda (tabla de Luis, 22/12/2026).
            entry.insert("1.0", info.get("editor_text")
                         or info["text"])
        self.edit_window_id = self.canvas.create_window(
            x0 * self.zoom, y0 * self.zoom, anchor=tk.NW,
            window=entry,
            width=max(int((x1 - x0) * self.zoom), 40),
            height=max(int((y1 - y0) * self.zoom), 18))
        self.edit_entry = entry
        self.edit_span = {"_area": info, "text": info["text"],
                          "_area_rect": rect,
                          "_area_orig_rect": rect}
        self._edit_initial_fmt = self._current_format()
        self._edit_done = False
        self._style_edit_entry(entry)
        self._style_area_editor(entry)
        self.canvas.tag_raise(self.edit_window_id)
        self._draw_area_rules(rect)
        entry.focus_force()
        entry.mark_set(tk.INSERT, "end-1c")
        entry.see(tk.INSERT)
        entry.bind("<Control-Return>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<Control-KP_Enter>",
                   lambda e: (self._commit_inline_edit(),
                              "break")[1])
        entry.bind("<Escape>",
                   lambda e: (self._cancel_inline_edit(),
                              "break")[1])
        entry.bind("<FocusOut>", self._on_edit_focus_out)
        if info["words"]:
            self.set_status(
                "✏ Solo el área que marcaste: modifica el "
                "texto ahí adentro. Tira de los puntitos de "
                "en medio o las esquinas para estirar el "
                "área. Clic fuera guarda exactamente como "
                "lo dejaste; nada de afuera se toca. "
                "Esc cancela.")
        else:
            self.set_status(
                "✏ Área vacía: escribe el texto nuevo ahí "
                "adentro, con el formato de arriba. Tira de "
                "los puntitos para estirar el área. Clic "
                "fuera guarda como lo dejaste; Esc cancela.")

    def _style_area_editor(self, entry):
        """El editor de area muestra el texto como se ve en la
        hoja: cada renglon en su altura original, cada columna
        en su x original (margen izquierdo + tabuladores en la
        x de cada segmento) y negritas parciales visibles. Sin
        esto, marcar un area grande sobre una tabla juntaba
        todo a la izquierda y se perdia la estructura."""
        info = getattr(entry, "_area_info", None)
        if not info or not info.get("rows"):
            return
        fmt = self._current_format()
        orig = info["rect"]
        scale = fmt["size"] / max(info["fmt"]["size"], 1)
        family = TK_FONT_NAMES.get(fmt["family"], "Arial")
        for i, row in enumerate(info["rows"]):
            size_pt = max(
                (w["fmt"]["size"] for w in row["words"]),
                default=fmt["size"]) * scale
            px = -max(6, int(round(size_pt * self.zoom)))
            styles = []
            if fmt["italic"]:
                styles.append("italic")
            if fmt["underline"]:
                styles.append("underline")
            font = (family, px, " ".join(styles)) if styles \
                else (family, px)
            fnt = tkfont.Font(family=family, size=px)
            linespace = fnt.metrics("linespace")
            ascent = fnt.metrics("ascent")
            if i == 0:
                spacing1 = max(0, int(round(
                    (row["baseline"] - orig[1]) * self.zoom
                    - 1 - ascent)))
            else:
                diff = (row["baseline"]
                        - info["rows"][i - 1]["baseline"]) \
                    * self.zoom
                spacing1 = max(0, int(round(diff - linespace)))
            left_px = max(0, int(round(
                (row["words"][0]["x0"] - orig[0]) * self.zoom))
                - 2)
            tabs = []
            for seg in row["segments"][1:]:
                tabs.append(max(0, int(round(
                    (seg["x0"] - orig[0]) * self.zoom)) - 2))
                tabs.append("left")
            tag = f"area_row{i}"
            entry.tag_configure(
                tag, font=font, justify="left",
                lmargin1=left_px, lmargin2=left_px,
                tabs=tuple(tabs) if tabs else "",
                spacing1=spacing1, spacing2=0, spacing3=0)
            entry.tag_add(tag, f"{i + 1}.0", f"{i + 1}.end")
            entry.tag_raise(tag)
        # Negritas parciales, como en la hoja
        px = -max(6, int(round(fmt["size"] * self.zoom)))
        bold_font = tkfont.Font(
            family=family, size=px, weight="bold",
            slant="italic" if fmt["italic"] else "roman")
        entry.tag_configure("area_bold", font=bold_font)
        entry.tag_remove("area_bold", "1.0", tk.END)
        if not fmt["bold"]:
            start = "1.0"
            for row in info["rows"]:
                for w in row["words"]:
                    if not w["fmt"].get("bold"):
                        continue
                    pos = entry.search(w["text"], start, tk.END)
                    if not pos:
                        continue
                    end = f"{pos}+{len(w['text'])}c"
                    entry.tag_add("area_bold", pos, end)
                    start = end
            entry.tag_raise("area_bold")

    def _draw_area_rules(self, rect):
        """Lineas de tabla del area, dibujadas sobre el editor
        para que la tabla se siga viendo mientras se edita (el
        fondo blanco del editor las tapaba). Van como ventanitas
        finas: un trazo del canvas queda DEBAJO del editor."""
        self.canvas.delete("area_rules")
        for wid in getattr(self, "_area_rule_windows", []):
            try:
                self.canvas.delete(wid)
            except Exception:
                pass
        self._area_rule_windows = []
        entry = self.edit_entry
        info = getattr(entry, "_area_info", None) if entry \
            else None
        if not info or not info.get("rules"):
            return
        dx = rect[0] - info["rect"][0]
        dy = rect[1] - info["rect"][1]
        for (x0, y0, x1, y1) in info["rules"]:
            px0, py0 = (x0 + dx) * self.zoom, (y0 + dy) * self.zoom
            px1, py1 = (x1 + dx) * self.zoom, (y1 + dy) * self.zoom
            frame = tk.Frame(self.canvas, bg="#444444", bd=0,
                             highlightthickness=0, takefocus=0)
            frame.bind("<Button-1>",
                       lambda e: (self.edit_entry.focus_set()
                                  if self.edit_entry else None,
                                  "break")[1])
            wid = self.canvas.create_window(
                min(px0, px1), min(py0, py1), anchor=tk.NW,
                window=frame,
                width=max(int(abs(px1 - px0)), 1),
                height=max(int(abs(py1 - py0)), 1),
                tags="area_rules")
            self._area_rule_windows.append(wid)
        self.canvas.tag_raise("edit_selection")

    # ---------- Edicion por PARRAFO completo ----------
    def _start_paragraph_edit(self, para, x, y):
        """Clic en un parrafo normal: se selecciona TODO el
        parrafo y se edita en vivo sobre el, multilinea, mismo
        ancho/letra/interlineado/alineacion. Si el texto crece,
        el editor crece hacia abajo mostrando todo (nada
        desaparece) y al aplicar empuja lo siguiente."""
        detected = dict(para["fmt"])
        if detected.get("align") == "justify":
            detected["align"] = "left"  # la barra no trae justify
        self._set_format_bar(detected)
        x0, y0, x1, y1 = para["bbox"]
        self._edit_offset = (0.0, 0.0)
        self._edit_base_rect = (x0, y0, x1, y1)
        self._draw_selection(x0, y0, x1, y1, pad=3)
        entry = tk.Text(
            self.canvas, bg="white", fg=TEXT, relief=tk.FLAT, bd=0,
            highlightthickness=0, insertbackground="#1e6fd9",
            wrap=tk.WORD, padx=3, pady=2)
        entry._base_bg = "#ffffff"
        entry._exact_font = True
        entry._para = para
        # Caja de edicion del parrafo: tirando del puntito de
        # en medio de un lado se estira en esa direccion, igual
        # que la caja de texto anadida (Luis, 22/12/2026).
        entry._para_box_rect = (x0, y0, para["right"], y1)
        entry._para_box_resized = False
        entry.insert("1.0", para["text"])
        # Ancho del parrafo + el padding interno: el texto cabe
        # sin que la ultima palabra se brinque de renglon y se
        # recorte. El alto/posicion exactos los fija
        # _resize_para_editor alineando la linea base.
        width = max(int((para["right"] - x0) * self.zoom) + 6, 80)
        height = max(int((y1 - y0) * self.zoom) + 8, 16)
        self.edit_window_id = self.canvas.create_window(
            x0 * self.zoom - 3, y0 * self.zoom - 4, anchor=tk.NW,
            window=entry, width=width, height=height)
        self.edit_entry = entry
        self.edit_span = {"_para": para, "text": para["text"],
                          "bbox": para["bbox"]}
        self._edit_initial_fmt = self._current_format()
        self._edit_done = False
        self._style_edit_entry(entry)
        self._tag_para_bold()
        self._resize_para_editor()
        entry.focus_set()
        # Cursor en la palabra clicada
        pos = self._para_cursor_pos(para, x, y)
        try:
            entry.mark_set(tk.INSERT, pos)
            entry.see(tk.INSERT)
        except Exception:
            pass
        entry.bind("<Control-Return>",
                   lambda e: (self._commit_inline_edit(), "break")[1])
        entry.bind("<Control-KP_Enter>",
                   lambda e: (self._commit_inline_edit(), "break")[1])
        entry.bind("<Escape>",
                   lambda e: self._cancel_inline_edit())
        entry.bind("<FocusOut>", self._on_edit_focus_out)
        self._bind_edit_levels(entry)
        entry.bind("<KeyRelease>", self._on_para_key)
        entry.bind("<MouseWheel>", lambda e: "break")
        entry.bind("<Button-4>", lambda e: "break")
        entry.bind("<Button-5>", lambda e: "break")
        self.set_status(
            "✏ Párrafo completo seleccionado: escribe ahí mismo, "
            "suave y sin brincos; si crece empuja lo demás hacia "
            "abajo. Tira del puntito de en medio de un lado "
            "para estirar la caja en esa dirección. "
            "Ctrl+Enter o clic fuera guarda exactamente como "
            "lo dejaste acomodado, Esc cancela. "
            "Doble clic = solo esa palabra, triple clic o "
            "Shift+clic = solo el renglón.")

    def _para_cursor_pos(self, para, x, y):
        """Indice en el editor de la palabra bajo el cursor."""
        offset = 0
        for ln in para["lines"]:
            for w in ln["words"]:
                if w["x0"] - 3 <= x <= w["x1"] + 3 and \
                        ln["bbox"][1] - 4 <= y <= ln["bbox"][3] + 4:
                    frac = (x - w["x0"]) / max(w["x1"] - w["x0"], 1)
                    offset += int(frac * len(w["text"]))
                    return f"1.0+{offset}c"
                offset += len(w["text"]) + 1
        return "1.0"

    def _on_para_key(self, _event=None):
        # Escribir SUAVE, sin brincos (Luis, 22/12/2026): al
        # teclear NO se reescribe ni se re-justifica el texto.
        # Antes, 450 ms despues de cada pausa, el editor borraba
        # todo y lo reinsertaba rellenado con espacios para
        # verse justificado: las palabras ya escritas se movian,
        # el cursor brincaba y el alto de la caja oscilaba.
        # Ahora el texto va plano y estable mientras se escribe
        # (se ve a la izquierda), el editor solo crece hacia
        # abajo cuando de verdad gana un renglon, y el
        # justificado se aplica al confirmar, en el PDF.
        self._resize_para_editor()

    def _resize_edit_editor(self):
        """Tras cambiar el formato en la barra: reajustar el
        tamano del editor sin tocar el texto ni el cursor."""
        if self.edit_entry is None or \
                not isinstance(self.edit_entry, tk.Text):
            return
        if getattr(self.edit_entry, "_para", None):
            self._tag_para_bold()
            self._resize_para_editor()
        elif getattr(self.edit_entry, "_textbox_editor", False):
            self._resize_textbox_editor()

    def _tag_para_bold(self):
        """Negritas parciales visibles en el editor de parrafo."""
        entry = self.edit_entry
        para = getattr(entry, "_para", None) if entry else None
        if not para or not isinstance(entry, tk.Text):
            return
        fmt = self._current_format()
        px = -max(6, int(round(fmt["size"] * self.zoom)))
        bold_font = tkfont.Font(
            family=TK_FONT_NAMES.get(fmt["family"], "Arial"),
            size=px, weight="bold",
            slant="italic" if fmt["italic"] else "roman")
        entry.tag_configure("para_bold", font=bold_font)
        entry.tag_remove("para_bold", "1.0", tk.END)
        start = "1.0"
        for ln in para["lines"]:
            for w in ln["words"]:
                if not w["fmt"].get("bold"):
                    continue
                pos = entry.search(w["text"], start, tk.END)
                if not pos:
                    continue
                end = f"{pos}+{len(w['text'])}c"
                entry.tag_add("para_bold", pos, end)
                start = end

    def _resize_para_editor(self):
        """El editor muestra TODAS las letras sin recortar ni
        tapar los renglones vecinos.

        Alto exacto: (n-1) interlineados + el alto real de la
        letra (linespace), NO n interlineados: con interlineado
        amplio el fondo blanco bajaba de mas y cortaba la parte
        de arriba del renglon siguiente ("desaparecen las
        letras", Luis 22/12/2026). La caja se coloca alineando
        su primera linea base con la del parrafo en la hoja."""
        entry = self.edit_entry
        para = getattr(entry, "_para", None) if entry else None
        if not para or self.edit_window_id is None:
            return
        fmt = self._current_format()
        scale = fmt["size"] / max(para["fmt"]["size"], 1)
        leading_px = para["leading"] * scale * self.zoom
        font_px = max(6, int(round(fmt["size"] * self.zoom)))
        fnt = tkfont.Font(
            family=TK_FONT_NAMES.get(fmt["family"], "Arial"),
            size=-font_px,
            weight="bold" if fmt["bold"] else "normal",
            slant="italic" if fmt["italic"] else "roman")
        linespace = fnt.metrics("linespace")
        box = getattr(entry, "_para_box_rect", None) or (
            para["bbox"][0], para["bbox"][1], para["right"],
            para["bbox"][3])
        try:
            disp0 = entry.count("1.0", "end", "displaylines")
            n0 = disp0[0] if disp0 else 1
        except Exception:
            n0 = 1
        if getattr(entry, "_para_box_resized", False) and n0 > 1:
            # Alto estirado con el puntito de abajo: el editor
            # reparte el interlineado igual que quedara en el
            # PDF al dar clic fuera, sin reacomodar despues.
            want = ((box[3] - box[1]) * self.zoom
                    - linespace) / (n0 - 1)
            leading_px = min(max(want, linespace * 1.02),
                             fmt["size"] * 2.6 * self.zoom)
        spacing2 = max(0, int(round(leading_px - linespace)))
        if getattr(entry, "_last_spacing2", None) != spacing2:
            entry._last_spacing2 = spacing2
            try:
                # spacing2 = entre renglones envueltos; spacing3
                # = despues de cada renglon logico. Sin spacing3
                # el texto se comprimia hacia arriba y la caja
                # quedaba alta tapando lo de abajo.
                entry.config(spacing1=0, spacing2=spacing2,
                             spacing3=spacing2)
            except Exception:
                pass
        try:
            disp = entry.count("1.0", "end", "displaylines")
            n_lines = disp[0] if disp else 1
        except Exception:
            n_lines = max(1, entry.get("1.0", "end-1c").count("\n") + 1)
        height = int(round((n_lines - 1) * leading_px
                           + linespace)) + 6
        x0, y0, x1, _y1 = para["bbox"]
        # Ancho/alto de la caja como Luis la dejo estirada con
        # el puntito de en medio: eso manda en el editor y eso
        # mismo se guarda al dar clic fuera.
        width = max(int((box[2] - box[0]) * self.zoom) + 6, 80)
        if getattr(entry, "_para_box_resized", False):
            height = max(height,
                         int((box[3] - box[1]) * self.zoom) + 6)
        dx, dy = self._edit_offset
        geom = (n_lines, height, width, spacing2,
                round(dx, 2), round(dy, 2),
                tuple(round(v, 2) for v in box))
        if getattr(entry, "_last_geom", None) == geom:
            # Misma geometria que la tecla anterior: no tocar el
            # canvas, ni la seleccion, ni el scroll interno.
            # Redibujar en cada tecla era parte del brinco.
            return
        entry._last_geom = geom
        self.canvas.itemconfig(self.edit_window_id,
                               width=width, height=height)
        # El editor NUNCA se desplaza por dentro: su alto ya
        # muestra todo el texto, y un scroll interno recortaba
        # la primera linea ("desaparecen las letras"). Solo se
        # regresa arriba si de verdad se desplazo.
        try:
            if entry.yview()[0] != 0.0:
                entry.yview_moveto(0)
        except Exception:
            pass
        # Alinear la primera linea base del editor con la del
        # parrafo: ni letras cortadas arriba ni caja corrida.
        target_x = (box[0] + dx) * self.zoom - 3
        target_y = (box[1] + dy) * self.zoom - 4
        try:
            entry.update_idletasks()
            info = entry.dlineinfo("1.0")
            if info:
                first_base = para["lines"][0]["baseline"] \
                    + (box[1] - y0)
                target_y = (first_base + dy) * self.zoom - info[4]
        except Exception:
            pass
        self.canvas.coords(self.edit_window_id, target_x, target_y)
        # Seleccion alrededor del editor completo, con los
        # puntitos de en medio para tirar de la caja
        self._draw_selection(
            box[0] + dx, target_y / self.zoom, box[2] + dx,
            (target_y + height) / self.zoom, pad=3)
        self.canvas.tag_raise(self.edit_window_id)

    def _draw_selection(self, x0, y0, x1, y1, pad=5, show_move=True):
        """Seleccion del editor: borde fino azul suave, halo
        claro y circulitos chicos blancos. Limpia, sin marcos
        pesados ni manija grande. Coordenadas en puntos PDF."""
        self.canvas.delete("edit_selection")
        left = x0 * self.zoom - pad
        top = y0 * self.zoom - pad
        right = max(x1 * self.zoom + pad, left + 60)
        bottom = y1 * self.zoom + pad
        # Donde quedaron los puntitos, para agarrarlos al
        # editar la caja (alargar tirando del de en medio).
        self._edit_sel_rect_px = (left, top, right, bottom)
        self.canvas.create_rectangle(
            left - 1.5, top - 1.5, right + 1.5, bottom + 1.5,
            outline=SEL_HALO, width=3,
            tags=("edit_selection", "move_handle"))
        self.canvas.create_rectangle(
            left, top, right, bottom, outline=SEL_BLUE, width=1,
            tags=("edit_selection", "move_handle"))
        mid_x = (left + right) / 2
        mid_y = (top + bottom) / 2
        r = 3.5
        for cx, cy in [(left, top), (mid_x, top), (right, top),
                       (left, mid_y), (right, mid_y),
                       (left, bottom), (mid_x, bottom), (right, bottom)]:
            self.canvas.create_oval(
                cx - r, cy - r, cx + r, cy + r,
                fill="white", outline=SEL_BLUE, width=1,
                tags=("edit_selection", "move_handle"))
        if show_move:
            # Pastillita discreta ✥ arriba a la izquierda: pista
            # de que el borde se arrastra, sin la manija grande.
            hx0, hy1 = left, top - 5
            hx1, hy0 = left + 24, hy1 - 15
            self.canvas.create_rectangle(
                hx0, hy0, hx1, hy1, fill="white",
                outline="#b9d2ec", width=1,
                tags=("edit_selection", "move_handle"))
            self.canvas.create_text(
                (hx0 + hx1) / 2, (hy0 + hy1) / 2, text="✥",
                fill=SEL_BLUE_DARK, font=("Segoe UI", 9),
                tags=("edit_selection", "move_handle"))
        self.canvas.tag_bind("move_handle", "<ButtonPress-1>",
                             self._box_press)
        self.canvas.tag_bind("move_handle", "<B1-Motion>",
                             self._box_motion)
        self.canvas.tag_bind("move_handle", "<ButtonRelease-1>",
                             self._box_release)
        self.canvas.config(cursor="fleur" if show_move else "xterm")

    # Arrastrar la caja de texto a otro lugar de la hoja, o
    # alargarla tirando del puntito de en medio de un lado
    # (Luis, 22/12/2026) mientras se esta editando el texto.
    def _edit_handle_at(self, event):
        """Puntito bajo el cursor en la seleccion del editor:
        'n','s','e','w' los de en medio, esquinas de dos
        letras, o None si no es un puntito."""
        rect = self._edit_sel_rect_px
        if not rect:
            return None
        left, top, right, bottom = rect
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        mid_x, mid_y = (left + right) / 2, (top + bottom) / 2
        pts = {"nw": (left, top), "ne": (right, top),
               "sw": (left, bottom), "se": (right, bottom),
               "n": (mid_x, top), "s": (mid_x, bottom),
               "w": (left, mid_y), "e": (right, mid_y)}
        for name in ("nw", "ne", "sw", "se", "n", "s", "w", "e"):
            hx, hy = pts[name]
            if abs(cx - hx) <= 8 and abs(cy - hy) <= 8:
                return name
        return None

    def _edit_box_rect(self):
        """Rect actual de la caja que se edita, en puntos PDF."""
        entry = self.edit_entry
        if getattr(entry, "_area_editor", False):
            box = getattr(entry, "_area_rect", None) \
                or self._edit_base_rect
            dx, dy = self._edit_offset
            return (box[0] + dx, box[1] + dy,
                    box[2] + dx, box[3] + dy)
        if getattr(entry, "_para", None) is not None:
            box = getattr(entry, "_para_box_rect", None)
            if box:
                dx, dy = self._edit_offset
                return (box[0] + dx, box[1] + dy,
                        box[2] + dx, box[3] + dy)
        x0, y0 = self._edit_base_rect[0], self._edit_base_rect[1]
        dx, dy = self._edit_offset
        width = float(getattr(entry, "_box_width_pt", 40) or 40)
        height = None
        if self.edit_window_id is not None:
            try:
                height = float(self.canvas.itemcget(
                    self.edit_window_id, "height")) / self.zoom
            except Exception:
                height = None
        if not height:
            height = self._edit_base_rect[3] - y0
        return (x0 + dx, y0 + dy, x0 + dx + width,
                y0 + dy + height)

    def _box_press(self, event):
        if self.edit_entry is None:
            return
        self._moving_box = True
        # Puntito de en medio (o esquina) de la caja de texto
        # que se edita: alargar/achicar solo en esa direccion,
        # sin salir de la edicion. El borde sin puntito y la
        # pastillita siguen moviendo la caja completa.
        if (getattr(self.edit_entry, "_textbox_editor", False)
                or getattr(self.edit_entry, "_area_editor", False)
                or getattr(self.edit_entry, "_para", None)
                is not None) and self._edit_base_rect:
            handle = self._edit_handle_at(event)
            if handle:
                self._edit_resize = {
                    "handle": handle,
                    "start": (self.canvas.canvasx(event.x),
                              self.canvas.canvasy(event.y)),
                    "rect": self._edit_box_rect()}
                self.set_status(
                    "↔ Tira del puntito para alargar la caja "
                    "en esa dirección; el texto se reacomoda "
                    "adentro. Suelta y sigue escribiendo.")
                return
        self._box_drag = (self.canvas.canvasx(event.x),
                          self.canvas.canvasy(event.y))

    def _edit_resize_motion(self, event):
        rz = self._edit_resize
        entry = self.edit_entry
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        dx = (cx - rz["start"][0]) / self.zoom
        dy = (cy - rz["start"][1]) / self.zoom
        rect = self._resized_rect(
            rz["rect"], rz["handle"], dx, dy, False, 40, 18)
        if getattr(entry, "_area_editor", False):
            # Area marcada: se estira en esa direccion y el
            # texto se reacomoda limpio adentro en vivo.
            entry._area_rect = rect
            self._edit_base_rect = rect
            self._edit_offset = (0.0, 0.0)
            if isinstance(self.edit_span, dict):
                self.edit_span["_area_rect"] = rect
            if self.edit_window_id is not None:
                self.canvas.coords(self.edit_window_id,
                                   rect[0] * self.zoom,
                                   rect[1] * self.zoom)
                self.canvas.itemconfig(
                    self.edit_window_id,
                    width=max(int((rect[2] - rect[0])
                                  * self.zoom), 40),
                    height=max(int((rect[3] - rect[1])
                                   * self.zoom), 18))
            self.canvas.delete("edit_cover")
            self.canvas.create_rectangle(
                rect[0] * self.zoom, rect[1] * self.zoom,
                rect[2] * self.zoom, rect[3] * self.zoom,
                fill="white", outline="", tags="edit_cover")
            self._draw_selection(rect[0], rect[1], rect[2],
                                 rect[3], pad=3, show_move=False)
            self.canvas.tag_raise(self.edit_window_id)
            self._draw_area_rules(rect)
            return
        if getattr(entry, "_para", None) is not None:
            # Parrafo/celda: la caja estirada manda y el texto
            # se reacomoda limpio adentro en vivo. Al dar clic
            # fuera se guarda exactamente asi, sin volver al
            # tamano anterior ni reacomodar otra vez.
            entry._para_box_rect = rect
            entry._para_box_resized = True
            self._edit_offset = (0.0, 0.0)
            if isinstance(self.edit_span, dict):
                self.edit_span["_para_box"] = rect
                self.edit_span["_para_box_resized"] = True
            entry._last_geom = None
            entry.update_idletasks()
            self._resize_para_editor()
            self.canvas.tag_raise(self.edit_window_id)
            return
        # La caja nueva manda: origen, ancho y alto exactos.
        # El texto no se toca, solo se reacomoda al nuevo
        # ancho en vivo (el editor envuelve solo).
        self._edit_base_rect = rect
        self._edit_offset = (0.0, 0.0)
        entry._box_width_pt = rect[2] - rect[0]
        entry._box_height_pt = rect[3] - rect[1]
        if isinstance(self.edit_span, dict):
            self.edit_span["_box_width"] = entry._box_width_pt
            self.edit_span["_box_height"] = entry._box_height_pt
            self.edit_span["_box_resized"] = True
            if "_add_at" in self.edit_span:
                self.edit_span["_add_at"] = (rect[0], rect[1])
            if "_textbox" in self.edit_span:
                self.edit_span["_box_point"] = (rect[0], rect[1])
        if self.edit_window_id is not None:
            self.canvas.coords(self.edit_window_id,
                               rect[0] * self.zoom,
                               rect[1] * self.zoom)
            self.canvas.itemconfig(
                self.edit_window_id,
                width=int(entry._box_width_pt * self.zoom),
                height=int(entry._box_height_pt * self.zoom))
        entry._last_geom = None
        entry.update_idletasks()
        self._resize_textbox_editor()
        self.canvas.tag_raise(self.edit_window_id)

    def _box_motion(self, event):
        if self.edit_entry is None:
            return
        if self._edit_resize:
            self._edit_resize_motion(event)
            return
        if not self._box_drag:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        dx_px = cx - self._box_drag[0]
        dy_px = cy - self._box_drag[1]
        self._box_drag = (cx, cy)
        ox, oy = self._edit_offset
        self._edit_offset = (ox + dx_px / self.zoom,
                             oy + dy_px / self.zoom)
        self.canvas.move("edit_selection", dx_px, dy_px)
        self.canvas.move("area_rules", dx_px, dy_px)
        if self.edit_window_id is not None:
            ex, ey = self.canvas.coords(self.edit_window_id)
            self.canvas.coords(self.edit_window_id,
                               ex + dx_px, ey + dy_px)
        self.set_status("✥ Moviendo la caja de texto… suelta donde "
                        "la quieras y da Enter para aplicar.")

    def _box_release(self, event):
        if self._edit_resize and self.edit_entry is not None:
            self._edit_resize_motion(event)
        self._box_drag = None
        self.after_idle(self._box_release_done)

    def _box_release_done(self):
        self._moving_box = False
        entry = self.edit_entry
        if entry is not None and getattr(
                entry, "_area_editor", False) \
                and self._edit_offset != (0.0, 0.0):
            rect = self._edit_box_rect()
            entry._area_rect = rect
            self._edit_base_rect = rect
            self._edit_offset = (0.0, 0.0)
            if isinstance(self.edit_span, dict):
                self.edit_span["_area_rect"] = rect
            self.canvas.delete("edit_cover")
            self.canvas.create_rectangle(
                rect[0] * self.zoom, rect[1] * self.zoom,
                rect[2] * self.zoom, rect[3] * self.zoom,
                fill="white", outline="", tags="edit_cover")
            self._draw_selection(rect[0], rect[1], rect[2],
                                 rect[3], pad=3, show_move=False)
            if self.edit_window_id is not None:
                self.canvas.tag_raise(self.edit_window_id)
            self._draw_area_rules(rect)
        resized = self._edit_resize is not None
        self._edit_resize = None
        if self.edit_entry is not None:
            self.edit_entry.focus_set()
            if resized:
                self.set_status(
                    "↔ Caja alargada. Sigue escribiendo; Enter "
                    "o clic fuera aplica con ese tamaño.")
            else:
                self.set_status(
                    "✥ Caja movida. Enter o clic fuera aplica "
                    "el cambio en el nuevo lugar; Esc cancela.")

    def _close_inline_edit(self):
        try:
            self.canvas.delete("edit_selection")
            self.canvas.delete("edit_cover")
            self.canvas.delete("area_rules")
        except Exception:
            pass
        if self.edit_entry is not None:
            try:
                self.edit_entry.destroy()
            except Exception:
                pass
        self.edit_entry = None
        self.edit_span = None
        self.edit_window_id = None
        self._edit_offset = (0.0, 0.0)
        self._edit_base_rect = None
        self._box_drag = None
        self._moving_box = False
        self._edit_resize = None
        self._edit_sel_rect_px = None
        self._edit_initial_fmt = None
        self._edit_done = True
        try:
            self.canvas.config(
                cursor=TOOL_CURSORS.get(self.tool, "arrow"))
        except Exception:
            pass

    def _on_edit_focus_out(self, _event):
        """Clic fuera confirma, EXCEPTO si el clic fue en la barra
        de formato (ahi Luis esta cambiando letra/tamano/color y
        la edicion debe seguir abierta) o en el selector de color."""
        if self._choosing_color or self._moving_box:
            return
        self.after_idle(self._focus_out_check)

    def _focus_out_check(self):
        if self.edit_entry is None or self._edit_done:
            return
        if self._choosing_color or self._moving_box:
            return
        try:
            focused = self.focus_get()
        except Exception:
            focused = None
        if focused is not None and str(focused).startswith(
                str(self.format_bar)):
            return  # el foco esta en la barra de formato: no confirmar
        if focused is self.edit_entry:
            return
        self._commit_inline_edit()

    def _cancel_inline_edit(self):
        if self.edit_entry is not None and not self._edit_done:
            self._close_inline_edit()
            self.set_status("Edición cancelada, el texto quedó igual.")

    def _commit_inline_edit(self):
        if self.edit_entry is None or self._edit_done:
            return
        self._edit_done = True
        if isinstance(self.edit_entry, tk.Text):
            new_text = self.edit_entry.get("1.0", "end-1c").strip()
        else:
            new_text = self.edit_entry.get()
        span = self.edit_span
        pageno = self.pageno
        fmt = self._current_format()
        initial_fmt = self._edit_initial_fmt
        dx, dy = self._edit_offset
        base_rect = self._edit_base_rect
        self._close_inline_edit()
        if span is None:
            return
        try:
            if "_add_at" in span:
                if not new_text.strip():
                    return
                x, y = span["_add_at"]
                # Caja de texto MOVIBLE (anotacion FreeText): se
                # puede arrastrar, re-editar y borrar despues.
                self.push_undo()
                clean = "\n".join(
                    " ".join(ln.split())
                    for ln in new_text.split("\n"))
                xref, _rect = pdfcore.add_text_box(
                    self.doc, pageno, (x + dx, y + dy),
                    clean, fmt=fmt,
                    width_pt=span.get("_box_width"),
                    height_pt=span.get("_box_height"),
                    fit_to_text=not span.get("_box_resized"))
                self.selected_textbox = (pageno, xref)
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                self._refresh_dirty()
                self._draw_textbox_selection()
                self.canvas.focus_set()
                self.canvas.config(cursor="fleur")
                self.set_status(
                    "⌨ Caja de texto creada y seleccionada: "
                    "arrástrala con el cursor a donde quieras y "
                    "suéltala ahí, queda exactamente en ese "
                    "lugar. Doble clic para editarla, clic en "
                    "zona vacía para soltarla. Guarda con "
                    "«💾 Guardar».")
                return
            if "_textbox" in span:
                self.push_undo()
                if not new_text.strip():
                    pdfcore.delete_text_box(
                        self.doc, pageno, span["_textbox"])
                    self.selected_textbox = None
                    self.show_page()
                    self._refresh_thumbnail(pageno)
                    self._refresh_dirty()
                    self.set_status("🗑 Caja de texto borrada. "
                                    "Ctrl+Z la regresa.")
                    return
                fmt = dict(fmt)
                fmt["_width"] = span.get("_box_width")
                clean = "\n".join(
                    " ".join(ln.split())
                    for ln in new_text.split("\n"))
                point = span.get("_box_point")
                if point is None and base_rect:
                    point = (base_rect[0] + dx,
                             base_rect[1] + dy)
                result = pdfcore.update_text_box(
                    self.doc, pageno, span["_textbox"],
                    clean, fmt, point=point,
                    height_pt=span.get("_box_height"))
                if result:
                    self.selected_textbox = (pageno, result[0])
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                self._refresh_dirty()
                self._draw_textbox_selection()
                self.canvas.focus_set()
                self.canvas.config(cursor="fleur")
                self.set_status(
                    "✏ Caja de texto lista y seleccionada: "
                    "arrástrala con el cursor a donde quieras. "
                    "Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            if "_area" in span:
                info = span["_area"]
                rect = span.get("_area_rect") or base_rect
                rect = (rect[0] + dx, rect[1] + dy,
                        rect[2] + dx, rect[3] + dy)
                norm = lambda t: "\n".join(
                    " ".join(ln.split())
                    for ln in (t or "").split("\n")).strip()
                # Estirar el area (derecha/abajo) sin cambiar el
                # texto no mueve nada: solo importa si se movio
                # la esquina de arriba a la izquierda.
                _orig = span.get("_area_orig_rect", rect)
                same_rect = abs(_orig[0] - rect[0]) < 0.6 \
                    and abs(_orig[1] - rect[1]) < 0.6
                if norm(new_text) == norm(span["text"]) \
                        and fmt == initial_fmt and same_rect:
                    # Clic fuera sin cambiar nada: el PDF ni
                    # se toca, queda exactamente como estaba.
                    self.set_status(
                        "✏ Sin cambios: el área quedó "
                        "exactamente como estaba.")
                    return
                if not new_text.strip() and not info["words"]:
                    return
                use_fmt = fmt if fmt != initial_fmt else None
                self.push_undo()
                result = pdfcore.edit_area(
                    self.doc, pageno, info, new_text,
                    fmt=use_fmt, rect=rect)
                if result.get("unchanged"):
                    self._rollback_push()
                    return
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                self._refresh_dirty()
                extra = ""
                if result.get("shrunk"):
                    extra = (" La letra se ajustó un poco "
                             "para que quepa dentro del área.")
                self.set_status(
                    "✏ Guardado como lo dejaste en el área "
                    "que marcaste; nada de afuera se tocó."
                    + extra
                    + " Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            # Sin cambios de texto ni de formato: no se toca el PDF.
            # Si solo cambio el formato, tambien se aplica.
            moved = abs(dx) > 0.5 or abs(dy) > 0.5
            cmp_text = " ".join(new_text.split()) \
                if "_para" in span else new_text
            if cmp_text == span["text"] and fmt == initial_fmt \
                    and not moved \
                    and not span.get("_para_box_resized"):
                # Clic fuera sin cambiar nada: queda exactamente
                # como estaba, el PDF ni se toca.
                return
            self.push_undo()
            if "_word" in span:
                use_fmt = fmt if fmt != initial_fmt else None
                info = pdfcore.edit_word(
                    self.doc, pageno, span["_word"], new_text,
                    fmt=use_fmt, dx=dx, dy=dy)
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                extra = ""
                if info["shrunk"]:
                    extra = (" La palabra nueva es más larga y su "
                             "letra se ajustó un poco para que "
                             "quepa sin desarmar nada.")
                self.set_status(
                    "✏ Solo esa palabra cambió; la tabla y todo "
                    "lo demás quedaron igual." + extra
                    + " Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            if "_dense" in span:
                pdfcore.edit_line_segment(
                    self.doc, pageno, span["_dense"], new_text,
                    fmt=fmt, dx=dx, dy=dy)
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                self.set_status(
                    "✏ Renglón editado en su lugar; las columnas "
                    "y los demás renglones quedaron igual. "
                    "Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            if "_para" in span:
                new_text = " ".join(new_text.split())
                use_fmt = fmt if fmt != initial_fmt else None
                pbox = span.get("_para_box") \
                    if span.get("_para_box_resized") else None
                info = pdfcore.edit_paragraph_reflow(
                    self.doc, pageno, span["_para"], new_text,
                    fmt=use_fmt, dx=dx, dy=dy,
                    box_left=pbox[0] if pbox else None,
                    box_right=pbox[2] if pbox else None,
                    box_top=pbox[1] if pbox else None,
                    box_bottom=pbox[3] if pbox else None)
                if info.get("error"):
                    self._rollback_push()
                    messagebox.showwarning(APP_NAME, info["error"])
                    return
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                if info["delta"] > 0.6:
                    extra = (" El párrafo creció y empujó lo "
                             "demás hacia abajo, sin encimarse.")
                elif info["delta"] < -0.6:
                    extra = (" El párrafo se acortó y lo demás "
                             "subió para no dejar hueco.")
                else:
                    extra = ""
                if info.get("shrunk"):
                    extra += (" La letra del párrafo se redujo "
                              "un poco para que todo quepa en "
                              "la hoja.")
                self.set_status(
                    "✏ Párrafo editado completo." + extra
                    + " Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            if "_line" in span:
                new_text = " ".join(new_text.split())
                # fmt solo si Luis cambio la barra de formato;
                # si no, se conserva el formato palabra por
                # palabra (negritas parciales intactas)
                use_fmt = fmt if fmt != initial_fmt else None
                info = pdfcore.edit_line_preserving(
                    self.doc, pageno, span["_line"], new_text,
                    fmt=use_fmt, dx=dx, dy=dy)
                self.highlight = None
                self.show_page()
                self._refresh_thumbnail(pageno)
                extra = ""
                if info["shrunk"]:
                    extra = (" La palabra nueva es más larga y "
                             "la letra de ese renglón se ajustó "
                             "un poco para que quepa.")
                self.set_status(
                    "✏ Renglón editado en su lugar; todo lo "
                    "demás quedó igual." + extra
                    + " Guarda con «💾 Guardar». Ctrl+Z deshace.")
                return
            pdfcore.move_text(self.doc, pageno, span, new_text,
                              fmt=fmt, dx=dx, dy=dy)
            self.highlight = None
            self.show_page()
            self._refresh_thumbnail(pageno)
            self.set_status(
                "✥ Texto movido a su nuevo lugar. Guarda con "
                "«💾 Guardar». Ctrl+Z deshace." if moved else
                "✏ Texto editado ahí mismo. Usa «💾 Guardar» para "
                "guardar el PDF. Ctrl+Z deshace.")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"No se pudo editar:\n{exc}")

    # ---------- Herramientas ----------
    def _need_path(self):
        if not self.path:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return False
        return True

    def run_ocr(self):
        """OCR en el documento abierto SIN trabar la ventana.

        Antes cada hoja se reconocia en el hilo de tkinter y
        Windows marcaba "No responde" varios segundos por hoja.
        Ahora las hojas se reconocen en hilos en segundo plano
        (varias en paralelo, cada una con su copia del PDF y su
        motor) y la ventana solo aplica el texto invisible de
        cada hoja terminada, que es rapidisimo. La ventana se
        puede mover, minimizar y Cancelar responde al instante.
        """
        if not self.doc:
            messagebox.showinfo(APP_NAME, "Primero abre un PDF.")
            return
        if self._ocr_job:
            self.set_status("🔍 Ya hay un OCR en curso, espera a "
                            "que termine o cancélalo.")
            return
        if not pdfcore.ocr_available():
            messagebox.showwarning(
                APP_NAME,
                "El módulo OCR no está instalado.\n"
                "Cierra el programa y vuelve a abrirlo con "
                "INICIAR.bat con internet: se instala solo.")
            return
        pendientes = pdfcore.scanned_pages(self.doc)
        if not pendientes:
            messagebox.showinfo(
                APP_NAME,
                "Este PDF ya tiene texto: puedes buscar palabras "
                "y números sin OCR.")
            self._hide_ocr_banner()
            return
        self._commit_inline_edit()
        self.push_undo()
        import queue
        import threading
        import time as _time
        # Dialogo de progreso con el mismo diseno centrado y
        # azul que los demas, pero SIN bloquear el programa:
        # se puede seguir usando mientras reconoce.
        win, body = _dialog_shell(
            self, "Reconociendo texto (OCR)", self._ocr_cancel)
        content = tk.Frame(body, bg=PANEL_BG)
        content.pack(fill=tk.BOTH, expand=True, padx=24, pady=20)
        _dialog_icon_badge(win, content, "ocr").pack(
            side=tk.LEFT, anchor=tk.N, padx=(0, 16))
        textos = tk.Frame(content, bg=PANEL_BG)
        textos.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        # Alto reservado de 2 renglones: el texto de avance
        # crece al reconocer y el dialogo no debe brincar ni
        # descentrarse.
        label = tk.Label(
            textos,
            text=f"Preparando OCR… {len(pendientes)} "
                 f"{'hoja escaneada' if len(pendientes) == 1 else 'hojas escaneadas'} "
                 f"por reconocer",
            font=("Segoe UI", 12, "bold"), bg=PANEL_BG, fg=TEXT,
            justify=tk.LEFT, anchor=tk.NW, wraplength=400,
            height=2)
        label.pack(anchor=tk.W, pady=(2, 10))
        try:
            _style = ttk.Style(self)
            _style.configure(
                "Ci.Horizontal.TProgressbar",
                troughcolor="#e6eef6", background=ACCENT,
                bordercolor=BORDER, lightcolor=ACCENT,
                darkcolor=ACCENT, thickness=14)
        except Exception:
            pass
        bar = ttk.Progressbar(
            textos, length=400, maximum=len(pendientes),
            mode="determinate", style="Ci.Horizontal.TProgressbar")
        bar.pack(anchor=tk.W, fill=tk.X)
        sub = tk.Label(textos, text="Puedes seguir usando el "
                       "programa mientras reconoce.",
                       font=FONT, bg=PANEL_BG, fg=MUTED,
                       justify=tk.LEFT, anchor=tk.W)
        sub.pack(anchor=tk.W, pady=(8, 0))
        job = {"pages": pendientes, "done": 0, "chars": 0,
               "cancel": False, "win": win, "bar": bar,
               "label": label, "doc": self.doc,
               "total_pages": len(self.doc),
               "queue": queue.Queue(), "t0": _time.time(),
               "t_first": None,
               "error": None}
        self._ocr_job = job
        footer = _dialog_footer(win)
        _dialog_button(footer, "Cancelar OCR",
                       self._ocr_cancel).pack(
                           side=tk.RIGHT, padx=16, pady=12)
        win.bind("<Escape>",
                 lambda e: (self._ocr_cancel(), "break")[1])
        win.minsize(520, 0)
        _center_dialog(win, self)
        win.deiconify()
        win.update_idletasks()
        _center_dialog(win, self)
        win.lift()
        self._hide_ocr_banner()
        # Copia en bytes para los hilos: cada hilo abre la suya,
        # el documento de la ventana no se toca desde otro hilo.
        try:
            data = self.doc.tobytes()
        except Exception as exc:
            self._ocr_finish(error=exc)
            return
        threading.Thread(target=self._ocr_worker, args=(job, data),
                         daemon=True).start()
        self.after(80, self._ocr_poll)

    def _ocr_worker(self, job, data):
        """Hilo coordinador: reparte hojas entre motores en
        paralelo y manda resultados a la GUI por la cola."""
        from concurrent.futures import ThreadPoolExecutor
        import pymupdf as _pm

        def work(pageno):
            if job["cancel"]:
                return pageno, None
            with _pm.open(stream=data, filetype="pdf") as copy:
                return pageno, pdfcore.ocr_recognize_page(
                    copy, pageno)

        try:
            from concurrent.futures import as_completed
            with ThreadPoolExecutor(
                    max_workers=pdfcore.ocr_workers()) as ex:
                futures = [ex.submit(work, p) for p in job["pages"]]
                for fut in as_completed(futures):
                    if job["cancel"]:
                        fut.cancel()
                        continue
                    try:
                        pageno, result = fut.result()
                    except Exception as exc:
                        job["queue"].put(("error", exc))
                        return
                    if result is not None:
                        job["queue"].put(("page", pageno, result))
        except Exception as exc:
            job["queue"].put(("error", exc))
            return
        job["queue"].put(("done",))

    def _ocr_cancel(self):
        job = self._ocr_job
        if not job:
            return
        job["cancel"] = True
        # Cierra de inmediato: lo ya reconocido se queda, las
        # hojas en curso se descartan al llegar.
        self._ocr_finish(cancelled=True)

    def _ocr_poll(self):
        job = self._ocr_job
        if not job:
            return
        import queue as _queue
        import time as _time
        try:
            while True:
                msg = job["queue"].get_nowait()
                if msg[0] == "page":
                    _tag, pageno, (lines, zoom) = msg
                    if not job["doc"].is_closed:
                        text = pdfcore.ocr_apply_lines(
                            job["doc"], pageno, lines, zoom)
                        job["chars"] += len(text)
                    job["done"] += 1
                    if job["t_first"] is None:
                        job["t_first"] = _time.time()
                elif msg[0] == "error":
                    self._ocr_finish(error=msg[1])
                    return
                elif msg[0] == "done":
                    self._ocr_finish(cancelled=False)
                    return
        except _queue.Empty:
            pass  # cola vacia: seguir esperando
        total = len(job["pages"])
        done = job["done"]
        pct = int(100 * done / total) if total else 100
        if done:
            # Ritmo desde la primera hoja terminada: la carga
            # inicial del motor no infla el tiempo estimado.
            base = job["t_first"] or job["t0"]
            rate = max(done - 1, 1)
            eta = (_time.time() - base) / rate * (total - done) \
                if done > 1 else 0
            eta_txt = (f" · faltan ~{int(eta)} s" if eta >= 2
                       else " · ya casi")
            label = (f"Reconociendo texto… {done} de {total} "
                     f"hojas escaneadas ({pct}%){eta_txt}")
        else:
            label = (f"Preparando OCR… {total} "
                     f"{'hoja escaneada' if total == 1 else 'hojas escaneadas'} "
                     f"por reconocer")
        try:
            job["label"].config(text=label)
            job["bar"]["value"] = done
        except Exception:
            return
        self.after(100, self._ocr_poll)

    def _ocr_finish(self, cancelled=False, error=None):
        job = self._ocr_job
        self._ocr_job = None
        if job:
            try:
                job["win"].destroy()
            except Exception:
                pass
        if error is not None:
            if job and job["done"] == 0:
                self._rollback_push()
            messagebox.showerror(APP_NAME, f"Error en OCR:\n{error}")
            self._update_ocr_banner()
            return
        hechas = job["done"] if job else 0
        pending = self._pending_search
        self._pending_search = None
        if hechas == 0:
            self._rollback_push()
            self.set_status("OCR cancelado: el documento quedó igual.")
            self._update_ocr_banner()
            return
        self.show_page()
        self.after_idle(self.build_thumbnails)
        self._refresh_dirty()
        self._update_ocr_banner()
        if cancelled and pending:
            self.search_entry.delete(0, tk.END)
            self.search_entry.insert(0, pending)
            self.after(80, lambda: self.do_search(_after_ocr=True))
        elif cancelled:
            self.set_status(
                f"🔍 OCR detenido: se reconocieron {hechas} hojas "
                f"({job['chars']} caracteres) y ya se puede buscar "
                f"en ellas. Guarda con «💾 Guardar». Ctrl+Z deshace.")
        elif pending:
            self.set_status(
                f"✅ OCR listo: {hechas} hojas reconocidas. "
                f"Repitiendo tu búsqueda de «{pending}»…")
            self.search_entry.delete(0, tk.END)
            self.search_entry.insert(0, pending)
            self.after(80, lambda: self.do_search(_after_ocr=True))
        else:
            self.set_status(
                f"✅ OCR listo: {hechas} hojas reconocidas "
                f"({job['chars']} caracteres). Ya puedes buscar "
                f"palabras y números a la derecha. Guarda con "
                f"«💾 Guardar». Ctrl+Z deshace.")
            messagebox.showinfo(
                APP_NAME,
                "✅ OCR terminado.\n\nEl texto ya quedó en este "
                "mismo documento: busca una palabra o un número "
                "en el panel de la derecha.\n\nRecuerda "
                "guardar con «💾 Guardar» o Ctrl+S.")

    def to_word(self):
        if not self._need_path():
            return
        out = filedialog.asksaveasfilename(
            title="Convertir a Word", defaultextension=".docx",
            filetypes=[("Word", "*.docx")])
        if out:
            pdfcore.pdf_to_docx(self.path, out)
            messagebox.showinfo(APP_NAME, f"Word creado:\n{out}")

    def to_excel(self):
        if not self._need_path():
            return
        out = filedialog.asksaveasfilename(
            title="Convertir a Excel", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if out:
            pdfcore.pdf_to_xlsx(self.path, out)
            messagebox.showinfo(APP_NAME, f"Excel creado:\n{out}")

    def merge(self):
        paths = filedialog.askopenfilenames(
            title="Elige los PDFs a unir (en orden)",
            filetypes=[("PDF", "*.pdf")])
        if len(paths) < 2:
            messagebox.showinfo(APP_NAME, "Elige al menos 2 PDFs.")
            return
        out = filedialog.asksaveasfilename(
            title="Guardar PDF unido", defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if out:
            pdfcore.merge_pdfs(list(paths), out)
            messagebox.showinfo(APP_NAME, f"PDF unido creado:\n{out}")

    def split(self):
        if not self._need_path():
            return
        out_dir = filedialog.askdirectory(title="Carpeta para las páginas")
        if out_dir:
            created = pdfcore.split_pdf(self.path, out_dir)
            messagebox.showinfo(
                APP_NAME, f"Se crearon {len(created)} archivos en:\n{out_dir}")

    def compress(self):
        if not self._need_path():
            return
        out = filedialog.asksaveasfilename(
            title="Guardar PDF comprimido", defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")])
        if out:
            pdfcore.compress_pdf(self.path, out)
            before = os.path.getsize(self.path)
            after = os.path.getsize(out)
            messagebox.showinfo(
                APP_NAME,
                f"PDF comprimido creado:\n{out}\n"
                f"Antes: {before} bytes | Después: {after} bytes")


if __name__ == "__main__":
    _set_windows_app_id()
    # Argumentos = PDFs a abrir (doble clic / "Abrir con" /
    # arrastrar sobre el acceso directo). Sin argumentos,
    # abre normal, sin documento.
    App(sys.argv[1:]).mainloop()
