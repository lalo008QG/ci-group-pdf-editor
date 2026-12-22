"""CI GROUP PDF Editor - nucleo de funciones PDF.
Codigo propio basado en librerias abiertas: PyMuPDF, python-docx,
openpyxl, Pillow y RapidOCR (opcional).
"""
import os
import unicodedata

import pymupdf


# ---------- Apertura y render ----------
def open_pdf(path):
    return pymupdf.open(path)


def render_page(doc, pageno, zoom=1.5):
    """Devuelve (PIL.Image, zoom) de la pagina renderizada.
    Tope de pixeles: una hoja gigante a zoom alto no debe
    congelar ni agotar la memoria (causa de pantalla en blanco)."""
    from PIL import Image

    page = doc[pageno]
    max_px = 4200
    if page.rect.width * zoom > max_px:
        zoom = max_px / page.rect.width
    if page.rect.height * zoom > max_px:
        zoom = min(zoom, max_px / page.rect.height)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return img, zoom


def render_thumbnail(doc, pageno, width=150):
    """Miniatura PIL de una pagina, con el ancho pedido en pixeles
    (alto proporcional). Para la vista previa de todas las hojas."""
    from PIL import Image

    page = doc[pageno]
    rect = page.rect
    zoom = width / rect.width if rect.width else 0.25
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return img


# ---------- Buscador ----------
def doc_has_text(doc):
    """True si alguna pagina tiene texto real. Muestrea hojas
    (principio/medio/final) para no recorrer 240+ paginas al
    abrir o buscar: eso trababa PDFs largos."""
    n=len(doc)
    if not n: return False
    idx=list(range(min(n,6)))
    for i in (n//2,n-1):
        if i not in idx: idx.append(i)
    for i in idx:
        if doc[i].get_text().strip():
            return True
    # Si la muestra no trae texto puede ser escaneado; solo se
    # confirma recorriendo si el documento es chico.
    if n<=12:
        return any(doc[i].get_text().strip() for i in range(n))
    return False


def _context_for(page, query, width=70):
    """Fragmento de la linea donde aparece la busqueda."""
    q = query.lower()
    for line in page.get_text().splitlines():
        idx = line.lower().find(q)
        if idx >= 0:
            start = max(0, idx - 25)
            frag = line[start:start + width].strip()
            if start > 0:
                frag = "..." + frag
            if start + width < len(line):
                frag += "..."
            return frag
    return ""


def _fold(text):
    """Minusculas sin acentos: GUANAJUATO = guanajuato = León/LEON."""
    text = unicodedata.normalize("NFKD", str(text or ""))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return text.lower().strip()

def _edit_distance(a, b, limit=2):
    if abs(len(a)-len(b)) > limit: return limit+1
    prev=list(range(len(b)+1))
    for i,ca in enumerate(a,1):
        cur=[i]
        for j,cb in enumerate(b,1):
            cur.append(min(prev[j]+1,cur[j-1]+1,prev[j-1]+(ca!=cb)))
        prev=cur
        if min(prev)>limit: return limit+1
    return prev[-1]

def search_pdf(doc, query):
    """Busca en TODO el PDF, tolerante: sin mayusculas/acentos y,
    si el OCR leyo con error leve, por pedazo de palabra o con
    1 letra de diferencia. Devuelve page/rect/context."""
    query=(query or "").strip()
    if not query: return []
    results=[]
    for pageno in range(len(doc)):
        page=doc[pageno]
        try: rects=page.search_for(query)
        except Exception: rects=[]
        if rects:
            context=_context_for(page,query)
            for rect in rects:
                results.append({"page":pageno,
                    "rect":(rect.x0,rect.y0,rect.x1,rect.y1),
                    "context":context})
    if results: return results
    # Tolerante palabra por palabra (acentos / OCR imperfecto)
    q=_fold(query); qwords=q.split()
    if not qwords: return []
    for pageno in range(len(doc)):
        page=doc[pageno]
        words=page.get_text("words")
        folded=[_fold(w[4]).strip(".,;:()[]{}\"'") for w in words]
        hits=[]
        if len(qwords)>1:
            for i in range(len(words)-len(qwords)+1):
                if folded[i:i+len(qwords)]==qwords:
                    hits.append((i,i+len(qwords)-1))
        else:
            for i,fw in enumerate(folded):
                if not fw: continue
                if fw==q or q in fw or (len(fw)>=5 and fw in q):
                    hits.append((i,i))
                elif len(q)>=6 and _edit_distance(fw,q,1)<=1:
                    hits.append((i,i))
                elif len(q)>=7 and len(fw)>=5 and \
                        (fw[:5]==q[:5] or fw[-5:]==q[-5:]):
                    hits.append((i,i))
        if not hits: continue
        context=_context_for(page,words[hits[0][0]][4])
        seen=set()
        for a,b in hits:
            x0=min(words[k][0] for k in range(a,b+1))
            y0=min(words[k][1] for k in range(a,b+1))
            x1=max(words[k][2] for k in range(a,b+1))
            y1=max(words[k][3] for k in range(a,b+1))
            key=(round(x0),round(y0),round(x1),round(y1))
            if key in seen: continue
            seen.add(key)
            results.append({"page":pageno,"rect":(x0,y0,x1,y1),
                            "context":context})
    return results

def scanned_pages(doc, min_chars=25):
    """Hojas escaneadas: imagen con casi nada de texto real.
    Una hoja con solo un sello/folio en texto y el resto imagen
    CUENTA como escaneada (antes eso escondia el aviso OCR y la
    busqueda daba 0 aunque la palabra se viera en la hoja)."""
    return [i for i in range(len(doc))
            if len(doc[i].get_text().strip()) < min_chars]

def doc_needs_ocr(doc):
    return bool(scanned_pages(doc))

def draw_highlight(img, rect, zoom, color=(255, 235, 59), alpha=110):
    """Dibuja un resaltado amarillo semitransparente sobre la imagen
    renderizada, en la posicion del rect (coordenadas PDF x zoom).
    Devuelve una imagen nueva."""
    from PIL import Image, ImageDraw

    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    x0, y0, x1, y1 = [v * zoom for v in rect]
    pad = 2
    draw.rectangle([x0 - pad, y0 - pad, x1 + pad, y1 + pad],
                   fill=color + (alpha,), outline=(230, 150, 0, 255),
                   width=max(2, int(zoom * 1.5)))
    return Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")


# ---------- Edicion de texto ----------
def get_spans(doc, pageno):
    """Lista de spans de texto con su caja, fuente, tamano y color."""
    page = doc[pageno]
    data = page.get_text("dict")
    spans = []
    for block in data["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                if span["text"].strip():
                    spans.append(span)
    return spans


def find_span_at(doc, pageno, x, y):
    """Span cuyo rectangulo contiene el punto (x, y) en coordenadas PDF."""
    best = None
    best_area = None
    for span in get_spans(doc, pageno):
        x0, y0, x1, y1 = span["bbox"]
        if x0 - 2 <= x <= x1 + 2 and y0 - 2 <= y <= y1 + 2:
            area = (x1 - x0) * (y1 - y0)
            if best_area is None or area < best_area:
                best, best_area = span, area
    return best


# Familias de letra para la barra de formato tipo Word.
# Luis (22/12/2026): "agregar mas fuentes", como Arial. Lista
# amplia tipo Word/Windows, ordenada alfabeticamente.
#
# Como se guarda cada una en el PDF:
# - Si la fuente esta instalada en la computadora (en Windows
#   casi todas estas vienen de fabrica en C:\\Windows\\Fonts),
#   se incrusta ESE archivo en el PDF: se ve igual en
#   cualquier lector, aunque la otra compu no la tenga.
# - Si no esta instalada, se usa una letra abierta parecida
#   (Liberation/DejaVu/Noto en Linux) o la base14 estandar
#   mas cercana, tambien incrustada, y la app avisa en la
#   barra de estado que hubo sustitucion.
# - Negrita/cursiva: se usa el archivo de ese estilo cuando
#   existe; si la familia no lo trae (Impact, Tahoma cursiva,
#   Lucida...), en texto plano se simula limpio (trazo para
#   negrita, inclinacion para cursiva).
_SANS14 = ("helv", "hebo", "heit", "hebi")
_SERIF14 = ("tiro", "tibo", "tiit", "tibi")
_MONO14 = ("cour", "cobo", "coit", "cobi")

# Nombre visible -> base14 de respaldo (normal, negrita,
# cursiva, negrita+cursiva)
FONT_FAMILIES = {
    "Arial": _SANS14,
    "Arial Black": _SANS14,
    "Arial Narrow": _SANS14,
    "Book Antiqua": _SERIF14,
    "Calibri": _SANS14,
    "Calibri Light": _SANS14,
    "Cambria": _SERIF14,
    "Candara": _SANS14,
    "Century Gothic": _SANS14,
    "Comic Sans MS": _SANS14,
    "Consolas": _MONO14,
    "Constantia": _SERIF14,
    "Corbel": _SANS14,
    "Courier New": _MONO14,
    "Franklin Gothic": _SANS14,
    "Garamond": _SERIF14,
    "Georgia": _SERIF14,
    "Impact": _SANS14,
    "Lucida Console": _MONO14,
    "Lucida Sans Unicode": _SANS14,
    "Palatino Linotype": _SERIF14,
    "Segoe UI": _SANS14,
    "Tahoma": _SANS14,
    "Times New Roman": _SERIF14,
    "Trebuchet MS": _SANS14,
    "Verdana": _SANS14,
}
DEFAULT_FAMILY = "Arial"
_FONT_ALIASES = {
    "arial / helvetica": "Arial",
    "helvetica": "Arial",
    "franklin gothic medium": "Franklin Gothic",
    "palatino": "Palatino Linotype",
    "times": "Times New Roman",
    "courier": "Courier New",
    "comic sans": "Comic Sans MS",
    "lucida sans": "Lucida Sans Unicode",
}

# Archivos en Windows (C:\\Windows\\Fonts), por estilo:
# (normal, negrita, cursiva, negrita+cursiva); None = ese
# estilo no existe en la familia y se simula.
FONT_FILES_WIN = {
    "Arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf",
              "arialbi.ttf"),
    "Arial Black": ("ariblk.ttf", None, None, None),
    "Arial Narrow": ("ARIALN.TTF", "ARIALNB.TTF", "ARIALNI.TTF",
                     "ARIALNBI.TTF"),
    "Book Antiqua": ("BOOKOS.TTF", "BOOKOSB.TTF", "BOOKOSI.TTF",
                     "BOOKOSBI.TTF"),
    "Calibri": ("calibri.ttf", "calibrib.ttf", "calibrii.ttf",
                "calibriz.ttf"),
    "Calibri Light": ("calibril.ttf", "calibrib.ttf",
                      "calibrili.ttf", "calibriz.ttf"),
    "Cambria": ("cambria.ttc", "cambriab.ttf", "cambriai.ttf",
                "cambriaz.ttf"),
    "Candara": ("Candara.ttf", "Candarab.ttf", "Candarai.ttf",
                "Candaraz.ttf"),
    "Century Gothic": ("GOTHIC.TTF", "GOTHICB.TTF", "GOTHICI.TTF",
                       "GOTHICBI.TTF"),
    "Comic Sans MS": ("comic.ttf", "comicbd.ttf", "comici.ttf",
                      "comicz.ttf"),
    "Consolas": ("consola.ttf", "consolab.ttf", "consolai.ttf",
                 "consolaz.ttf"),
    "Constantia": ("constan.ttf", "constanb.ttf", "constani.ttf",
                   "constanz.ttf"),
    "Corbel": ("Corbel.ttf", "Corbelb.ttf", "Corbeli.ttf",
               "Corbelz.ttf"),
    "Courier New": ("cour.ttf", "courbd.ttf", "couri.ttf",
                    "courbi.ttf"),
    "Franklin Gothic": ("framd.ttf", None, "framdit.ttf", None),
    "Garamond": ("GARA.TTF", "GARABD.TTF", "GARAIT.TTF", None),
    "Georgia": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf",
                "georgiaz.ttf"),
    "Impact": ("impact.ttf", None, None, None),
    "Lucida Console": ("lucon.ttf", None, None, None),
    "Lucida Sans Unicode": ("l_10646.ttf", None, None, None),
    "Palatino Linotype": ("pala.ttf", "palab.ttf", "palai.ttf",
                          "palabi.ttf"),
    "Segoe UI": ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf",
                 "segoeuiz.ttf"),
    "Tahoma": ("tahoma.ttf", "tahomabd.ttf", None, None),
    "Times New Roman": ("times.ttf", "timesbd.ttf", "timesi.ttf",
                        "timesbi.ttf"),
    "Trebuchet MS": ("trebuc.ttf", "trebucbd.ttf", "trebucit.ttf",
                     "trebucbi.ttf"),
    "Verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf",
                "verdanaz.ttf"),
}

# Sustitutas abiertas parecidas (Linux/pruebas; en la Windows
# de Luis se usa el archivo real de arriba). Rutas relativas
# a /usr/share/fonts/truetype/.
_LIB_SANS = ("liberation/LiberationSans-Regular.ttf",
             "liberation/LiberationSans-Bold.ttf",
             "liberation/LiberationSans-Italic.ttf",
             "liberation/LiberationSans-BoldItalic.ttf")
_LIB_SERIF = ("liberation/LiberationSerif-Regular.ttf",
              "liberation/LiberationSerif-Bold.ttf",
              "liberation/LiberationSerif-Italic.ttf",
              "liberation/LiberationSerif-BoldItalic.ttf")
_LIB_MONO = ("liberation/LiberationMono-Regular.ttf",
             "liberation/LiberationMono-Bold.ttf",
             "liberation/LiberationMono-Italic.ttf",
             "liberation/LiberationMono-BoldItalic.ttf")
_NOTO_SANS = ("noto/NotoSans-Regular.ttf", "noto/NotoSans-Bold.ttf",
              "noto/NotoSans-Italic.ttf",
              "noto/NotoSans-BoldItalic.ttf")
_NOTO_SERIF = ("noto/NotoSerif-Regular.ttf",
               "noto/NotoSerif-Bold.ttf",
               "noto/NotoSerif-Italic.ttf",
               "noto/NotoSerif-BoldItalic.ttf")
_DEJA_SANS = ("dejavu/DejaVuSans.ttf", "dejavu/DejaVuSans-Bold.ttf",
              None, None)
_DEJA_SERIF = ("dejavu/DejaVuSerif.ttf",
               "dejavu/DejaVuSerif-Bold.ttf", None, None)
_DEJA_MONO = ("dejavu/DejaVuSansMono.ttf",
              "dejavu/DejaVuSansMono-Bold.ttf",
              "dejavu/DejaVuSansMono-Oblique.ttf",
              "dejavu/DejaVuSansMono-BoldOblique.ttf")
_COND_SANS = ("noto/NotoSans-Condensed.ttf",
              "noto/NotoSans-CondensedBold.ttf",
              "noto/NotoSans-CondensedItalic.ttf",
              "noto/NotoSans-CondensedBoldItalic.ttf")
FONT_FILES_LINUX = {
    "Arial": _LIB_SANS,
    "Arial Black": ("noto/NotoSans-Black.ttf", None, None, None),
    "Arial Narrow": _COND_SANS,
    "Book Antiqua": _DEJA_SERIF,
    "Calibri": _NOTO_SANS,
    "Calibri Light": ("noto/NotoSans-Light.ttf",
                      "noto/NotoSans-Bold.ttf",
                      "noto/NotoSans-LightItalic.ttf",
                      "noto/NotoSans-BoldItalic.ttf"),
    "Cambria": _NOTO_SERIF,
    "Candara": _NOTO_SANS,
    "Century Gothic": _DEJA_SANS,
    "Comic Sans MS": _DEJA_SANS,
    "Consolas": _DEJA_MONO,
    "Constantia": _NOTO_SERIF,
    "Corbel": _NOTO_SANS,
    "Courier New": _LIB_MONO,
    "Franklin Gothic": ("noto/NotoSans-Medium.ttf",
                        "noto/NotoSans-Bold.ttf",
                        "noto/NotoSans-MediumItalic.ttf",
                        "noto/NotoSans-BoldItalic.ttf"),
    "Garamond": _LIB_SERIF,
    "Georgia": _DEJA_SERIF,
    "Impact": ("noto/NotoSans-CondensedBold.ttf", None, None,
               None),
    "Lucida Console": _DEJA_MONO,
    "Lucida Sans Unicode": _DEJA_SANS,
    "Palatino Linotype": _DEJA_SERIF,
    "Segoe UI": _NOTO_SANS,
    "Tahoma": _DEJA_SANS,
    "Times New Roman": _LIB_SERIF,
    "Trebuchet MS": _NOTO_SANS,
    "Verdana": _DEJA_SANS,
}


def canonical_family(family):
    """Nombre de familia valido del catalogo (resuelve alias
    viejos como "Arial / Helvetica")."""
    if not family:
        return DEFAULT_FAMILY
    if family in FONT_FAMILIES:
        return family
    low = str(family).strip().lower()
    if low in _FONT_ALIASES:
        return _FONT_ALIASES[low]
    for name in FONT_FAMILIES:
        if name.lower() == low:
            return name
    return DEFAULT_FAMILY


def _style_index(bold, italic):
    if bold and italic:
        return 3
    if bold:
        return 1
    if italic:
        return 2
    return 0


def font_code(family, bold=False, italic=False):
    """Codigo base14 de respaldo de la familia."""
    codes = FONT_FAMILIES[canonical_family(family)]
    return codes[_style_index(bold, italic)]


_FONT_DIR_CACHE = {}
_RESOLVE_CACHE = {}
_FONT_OBJ_CACHE = {}


def _font_dirs():
    dirs = []
    windir = os.environ.get("WINDIR") or os.environ.get(
        "SystemRoot")
    if windir:
        dirs.append(os.path.join(windir, "Fonts"))
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(os.path.join(
            local, "Microsoft", "Windows", "Fonts"))
    dirs.append(r"C:\Windows\Fonts")
    dirs.append("/usr/share/fonts/truetype")
    dirs.append("/usr/share/fonts")
    dirs.append(os.path.expanduser("~/.fonts"))
    return dirs


def _find_font_file(filename):
    """Ruta completa de un archivo de fuente del sistema o
    None. Busca sin distinguir mayusculas (en Windows los
    nombres varian: arial.ttf / ARIAL.TTF)."""
    if not filename:
        return None
    for base in _font_dirs():
        cand = os.path.join(base, filename)
        if os.path.isfile(cand):
            return cand
        # Nombre relativo con subcarpeta (sustitutas Linux)
        folder = os.path.join(base, os.path.dirname(filename))
        wanted = os.path.basename(filename).lower()
        if folder not in _FONT_DIR_CACHE:
            try:
                _FONT_DIR_CACHE[folder] = {
                    n.lower(): n for n in os.listdir(folder)}
            except OSError:
                _FONT_DIR_CACHE[folder] = {}
        real = _FONT_DIR_CACHE[folder].get(wanted)
        if real:
            return os.path.join(folder, real)
    return None


def resolve_font(family, bold=False, italic=False):
    """Que archivo de fuente se usara de verdad para esta
    familia/estilo en ESTA computadora.

    Devuelve dict: family, file (ruta o None), code (base14 de
    respaldo), substituted (True si no es la fuente real),
    fake_bold / fake_italic (True si ese estilo no existe en
    la familia y hay que simularlo)."""
    family = canonical_family(family)
    bold, italic = bool(bold), bool(italic)
    key = (family, bold, italic)
    if key in _RESOLVE_CACHE:
        return _RESOLVE_CACHE[key]
    idx = _style_index(bold, italic)
    # Orden de preferencia si falta el estilo pedido: conservar
    # primero lo que si se pidio (ej. cursiva sin negrita cae a
    # la normal inclinada, nunca a la negrita derecha).
    order = {0: [0, 2, 1, 3], 1: [1, 3, 0, 2],
             2: [2, 3, 0, 1], 3: [3, 1, 2, 0]}[idx]
    result = None
    for table, substituted in ((FONT_FILES_WIN, False),
                               (FONT_FILES_LINUX, True)):
        files = table.get(family) or ()
        for slot in order:
            if slot >= len(files) or not files[slot]:
                continue
            path = _find_font_file(files[slot])
            if path:
                result = {
                    "family": family,
                    "file": path,
                    "code": font_code(family, bold, italic),
                    "substituted": substituted,
                    "fake_bold": bold and slot in (0, 2),
                    "fake_italic": italic and slot in (0, 1),
                }
                break
        if result:
            break
    if result is None:
        result = {"family": family, "file": None,
                  "code": font_code(family, bold, italic),
                  "substituted": True,
                  "fake_bold": False, "fake_italic": False}
    _RESOLVE_CACHE[key] = result
    return result


def font_real_name(family, bold=False, italic=False):
    """Nombre real de la fuente que se incrustara (ej.
    "Liberation Sans" si Arial no esta instalada)."""
    info = resolve_font(family, bold, italic)
    if not info["file"]:
        return info["family"]
    if info["file"] not in _FONT_OBJ_CACHE:
        try:
            _FONT_OBJ_CACHE[info["file"]] = pymupdf.Font(
                fontfile=info["file"])
        except Exception:
            _FONT_OBJ_CACHE[info["file"]] = None
    font = _FONT_OBJ_CACHE[info["file"]]
    return font.name if font else info["family"]


def font_status(family, bold=False, italic=False):
    """Aviso para la barra de estado si la fuente elegida no
    se puede usar tal cual en esta computadora; None si la
    fuente real y su estilo estan disponibles."""
    info = resolve_font(family, bold, italic)
    family = info["family"]
    if info["substituted"]:
        return ("«%s» no está instalada en esta computadora: "
                "se usa una letra parecida (%s) y se incrusta "
                "en el PDF." % (family, font_real_name(
                    family, bold, italic)))
    fake = []
    if info["fake_bold"]:
        fake.append("negrita")
    if info["fake_italic"]:
        fake.append("cursiva")
    if fake:
        return ("«%s» no trae %s propia: se simula al guardar."
                % (family, " ni ".join(fake)))
    return None


def _font_ref(family, bold=False, italic=False):
    """Nombre de referencia unico de la fuente en la pagina."""
    base = "".join(c for c in canonical_family(family)
                   if c.isalnum())
    style = ("B" if bold else "") + ("I" if italic else "")
    return "CIG" + base + style


def _measure_text(text, fmt):
    """Ancho real del texto con la fuente que se incrustara
    (acentos y ñ cuentan bien con el archivo real)."""
    size = float(fmt.get("size", 11) or 11)
    info = resolve_font(fmt.get("family", DEFAULT_FAMILY),
                        fmt.get("bold"), fmt.get("italic"))
    if info["file"]:
        if info["file"] not in _FONT_OBJ_CACHE:
            try:
                _FONT_OBJ_CACHE[info["file"]] = pymupdf.Font(
                    fontfile=info["file"])
            except Exception:
                _FONT_OBJ_CACHE[info["file"]] = None
        font = _FONT_OBJ_CACHE[info["file"]]
        if font is not None:
            return font.text_length(text, size)
    # Respaldo base14: get_text_length no cuenta el ancho de
    # letras acentuadas y las palabras se pegaban al redibujar;
    # se mide con la letra base, mismo ancho real.
    plain = "".join(
        c for c in unicodedata.normalize("NFKD", text)
        if not unicodedata.combining(c))
    plain = plain.replace("¡", "!").replace("¿", "?")
    return pymupdf.get_text_length(
        plain, fontname=info["code"], fontsize=size)


def _color_rgb(span):
    c = span.get("color", 0)
    return ((c >> 16 & 255) / 255.0, (c >> 8 & 255) / 255.0, (c & 255) / 255.0)


def detect_span_format(span):
    """Formato actual de un span, para llenar la barra de formato:
    familia, tamano, negrita, cursiva y color (tupla RGB 0-1).
    Si la letra del PDF es una del catalogo (Calibri, Georgia,
    Consolas...), la barra muestra ESA familia."""
    font = (span.get("font") or "").lower()
    # Quitar prefijo de subset "ABCDEF+" y separadores
    font = font.split("+")[-1]
    compact = "".join(c for c in font if c.isalnum())
    # (claves en el nombre, familia) de mas especifico a general
    known = (
        (("arialblack",), "Arial Black"),
        (("arialnarrow", "arialmtcond"), "Arial Narrow"),
        (("calibrilight",), "Calibri Light"),
        (("calibri", "carlito"), "Calibri"),
        (("cambria", "caladea"), "Cambria"),
        (("candara",), "Candara"),
        (("centurygothic",), "Century Gothic"),
        (("comicsans",), "Comic Sans MS"),
        (("consolas",), "Consolas"),
        (("constantia",), "Constantia"),
        (("corbel",), "Corbel"),
        (("franklingothic",), "Franklin Gothic"),
        (("garamond",), "Garamond"),
        (("georgia",), "Georgia"),
        (("impact",), "Impact"),
        (("lucidaconsole",), "Lucida Console"),
        (("lucidasansunicode", "lucidasans"), "Lucida Sans Unicode"),
        (("bookantiqua",), "Book Antiqua"),
        (("palatino", "p052", "bookantiqua"), "Palatino Linotype"),
        (("segoeui", "segoe"), "Segoe UI"),
        (("tahoma",), "Tahoma"),
        (("trebuchet",), "Trebuchet MS"),
        (("verdana",), "Verdana"),
        (("couriernew", "courier", "liberationmono",
          "dejavusansmono", "mono"), "Courier New"),
        (("timesnewroman", "times", "liberationserif",
          "nimbusroman"), "Times New Roman"),
        (("arial", "helvetica", "liberationsans"), "Arial"),
        (("roman", "serif", "charis", "didot", "bodoni",
          "playfair", "merriweather", "lora", "charter",
          "utopia", "nimbus", "c059", "dejavuserif",
          "notoserif", "century"), "Times New Roman"),
    )
    family = DEFAULT_FAMILY
    for keys, name in known:
        if any(k in compact for k in keys):
            family = name
            break
    flags = span.get("flags", 0)
    bold = bool(flags & 16) or "bold" in font or "black" in compact
    italic = (bool(flags & 2) or "italic" in font
              or "oblique" in font)
    return {
        "family": family,
        "size": round(float(span.get("size", 11)), 1),
        "bold": bold,
        "italic": italic,
        "underline": False,
        "color": _color_rgb(span),
        "align": "left",
    }


def _font_for_span(span):
    fmt = detect_span_format(span)
    return font_code(fmt["family"], fmt["bold"], fmt["italic"])


def _insert_formatted(page, point, text, fmt, box_width=None,
                      fit_width=None):
    """Inserta texto con el formato de la barra (familia, tamano,
    negrita, cursiva, color, subrayado y alineacion), incrustando
    el archivo real de la fuente del sistema cuando existe.
    point es la linea base a la izquierda; si hay alineacion
    centro/derecha se desplaza segun box_width (o segun el propio
    ancho del texto si no hay caja, para texto anadido).

    fit_width: ancho EXACTO que el texto ocupaba en el PDF
    original. Si la letra que se incrusta es mas ancha que
    fit_width, se condensa solo horizontalmente (morph) para
    ocupar exactamente el ancho original: misma altura de
    letra, mismos espacios entre palabras, nada se encima
    (Luis, 22/12/2026, preguntas 10 y 11 del cuestionario)."""
    size = float(fmt.get("size", 12) or 12)
    family = canonical_family(fmt.get("family", DEFAULT_FAMILY))
    info = resolve_font(family, fmt.get("bold"), fmt.get("italic"))
    color = fmt.get("color", (0, 0, 0))
    width = _measure_text(text, fmt)
    x, y = point
    align = fmt.get("align", "left")
    if align in ("center", "right"):
        ref = box_width if box_width else width
        if align == "center":
            x = x + (ref - width) / 2 if box_width else x - width / 2
        else:
            x = x + (ref - width) if box_width else x - width
    factor = 1.0
    if fit_width and width > fit_width + 0.05 and width > 0:
        factor = max(0.55, fit_width / width)
    # Cursiva simulada: inclinacion limpia sobre la linea base
    shear = -0.22 if info["fake_italic"] else 0.0
    morph = None
    if factor != 1.0 or shear:
        morph = (pymupdf.Point(x, y),
                 pymupdf.Matrix(factor, 0, shear * factor, 1, 0, 0))
    shown_w = width * factor

    def _put(px):
        if info["file"]:
            page.insert_text(
                pymupdf.Point(px, y), text, fontsize=size,
                fontname=_font_ref(family, fmt.get("bold"),
                                   fmt.get("italic")),
                fontfile=info["file"], color=color, morph=morph)
        else:
            raise ValueError("sin archivo de fuente")

    try:
        _put(x)
        if info["fake_bold"]:
            # Negrita simulada limpia: segunda pasada del mismo
            # color, corrida una fraccion de punto (sin contorno
            # de otro color).
            _put(x + max(0.25, size * 0.022))
    except Exception:
        # Respaldo base14 (ej. un .ttc que MuPDF no acepte):
        # nunca dejar el texto sin insertar.
        page.insert_text(
            pymupdf.Point(x, y), text, fontsize=size,
            fontname=info["code"], color=color, morph=morph)
        if info["fake_bold"]:
            page.insert_text(
                pymupdf.Point(x + max(0.25, size * 0.022), y),
                text, fontsize=size, fontname=info["code"],
                color=color, morph=morph)
    width = shown_w
    if fmt.get("underline") and text.strip():
        shape = page.new_shape()
        uy = y + max(1.5, size * 0.12)
        shape.draw_line(pymupdf.Point(x, uy),
                        pymupdf.Point(x + width, uy))
        shape.finish(color=color, width=max(0.7, size * 0.06))
        shape.commit()
    return width


def edit_text(doc, pageno, span, new_text, fmt=None):
    """Borra el texto original del span e inserta el texto nuevo
    en la misma posicion. Sin fmt usa el formato detectado del
    span; con fmt (dict de la barra de formato) usa ese."""
    page = doc[pageno]
    rect = pymupdf.Rect(span["bbox"])
    # Redaccion: elimina el texto original (sin tocar imagenes)
    page.add_redact_annot(rect)
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
    if fmt is None:
        fmt = detect_span_format(span)
    origin = span.get("origin", (rect.x0, rect.y1))
    # La caja original manda para centrar/alinear a la derecha
    _insert_formatted(page, (rect.x0, origin[1]), new_text, fmt,
                      box_width=rect.width)


def _block_text(lines):
    """Texto corrido de un bloque: lineas unidas con espacio
    (guion de corte de palabra se quita), listo para reacomodar."""
    parts = []
    for line in lines:
        text = "".join(sp["text"] for sp in line["spans"]).strip()
        if not text:
            continue
        if parts and parts[-1].endswith("-"):
            parts[-1] = parts[-1][:-1] + text
        else:
            parts.append(text)
    return " ".join(parts)


def _paragraphs_from_lines(lines):
    """Agrupa los renglones del bloque en parrafos conservando la
    estructura: titulo en negrita aparte, cuerpo como parrafo que
    se reacomoda. Cada parrafo trae su formato, su x, su primera
    linea base y su interlineado ORIGINALES, para que al editar
    las letras queden en su mismo lugar, renglon por renglon."""
    paras = []
    for ln in lines:
        spans = [sp for sp in ln["spans"] if sp["text"].strip()]
        if not spans:
            continue
        text = "".join(sp["text"] for sp in ln["spans"]).strip()
        fmt = detect_span_format(spans[0])
        baseline = spans[0].get("origin", (ln["bbox"][0],
                                           ln["bbox"][3]))[1]
        new_para = True
        if paras:
            prev = paras[-1]
            gap = baseline - prev["baselines"][-1]
            same_fmt = (fmt["bold"] == prev["fmt"]["bold"]
                        and abs(fmt["size"] - prev["fmt"]["size"]) < 1.0)
            if same_fmt and gap <= fmt["size"] * 1.9:
                new_para = False
                prev["lines"].append(text)
                prev["baselines"].append(baseline)
                prev["x0s"].append(ln["bbox"][0])
        if new_para:
            paras.append({"lines": [text], "fmt": fmt,
                          "x0": ln["bbox"][0], "x0s": [ln["bbox"][0]],
                          "baselines": [baseline]})
    for para in paras:
        parts = []
        for text in para["lines"]:
            if parts and parts[-1].endswith("-"):
                parts[-1] = parts[-1][:-1] + text
            else:
                parts.append(text)
        para["text"] = " ".join(parts)
        diffs = [b - a for a, b in zip(para["baselines"],
                                       para["baselines"][1:])]
        para["spacing"] = (sorted(diffs)[len(diffs) // 2]
                           if diffs else para["fmt"]["size"] * 1.22)
    return paras


def get_text_blocks(doc, pageno):
    """Bloques/parrafos de texto de la hoja. Junta bloques vecinos
    pegados (titulo + cuerpo) para editar el texto completo como
    en los editores profesionales, conservando su estructura en
    parrafos (ver _paragraphs_from_lines)."""
    page = doc[pageno]
    raw = []
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        lines = [ln for ln in block["lines"]
                 if any(sp["text"].strip() for sp in ln["spans"])]
        if not lines:
            continue
        spans = [sp for ln in lines for sp in ln["spans"]
                 if sp["text"].strip()]
        raw.append({"bbox": tuple(block["bbox"]), "lines": lines,
                    "spans": spans})
    merged = []
    for blk in raw:
        if merged:
            prev = merged[-1]
            gap = blk["bbox"][1] - prev["bbox"][3]
            overlap = (min(prev["bbox"][2], blk["bbox"][2])
                       - max(prev["bbox"][0], blk["bbox"][0]))
            min_w = min(prev["bbox"][2] - prev["bbox"][0],
                        blk["bbox"][2] - blk["bbox"][0])
            if (-2 <= gap <= 20 and min_w > 0
                    and overlap > 0.5 * min_w
                    and len(prev["lines"]) + len(blk["lines"]) <= 40):
                prev["bbox"] = (min(prev["bbox"][0], blk["bbox"][0]),
                                prev["bbox"][1],
                                max(prev["bbox"][2], blk["bbox"][2]),
                                blk["bbox"][3])
                prev["lines"] += blk["lines"]
                prev["spans"] += blk["spans"]
                continue
        merged.append(blk)
    for blk in merged:
        blk["n_lines"] = len(blk["lines"])
        blk["paragraphs"] = _paragraphs_from_lines(blk["lines"])
        blk["text"] = "\n".join(pa["text"] for pa in blk["paragraphs"])
    return merged


def find_block_at(doc, pageno, x, y):
    """Bloque/parrafo que contiene el punto (el mas chico)."""
    best = None
    best_area = None
    for blk in get_text_blocks(doc, pageno):
        x0, y0, x1, y1 = blk["bbox"]
        if x0 - 3 <= x <= x1 + 3 and y0 - 3 <= y <= y1 + 3:
            area = (x1 - x0) * (y1 - y0)
            if best_area is None or area < best_area:
                best, best_area = blk, area
    return best


def _wrap_lines(text, code, size, width):
    """Parte el texto en renglones que caben en width (reflow)."""
    lines = []
    for para in text.split("\n"):
        words = para.split()
        if not words:
            lines.append("")
            continue
        cur = words[0]
        for word in words[1:]:
            trial = cur + " " + word
            if _measure_text(trial, {"family": code,
                                     "size": size}) <= width:
                cur = trial
            else:
                lines.append(cur)
                cur = word
        lines.append(cur)
    return lines


# ---------- Edicion por renglon SIN mover lo demas ----------
# Luis (22/12/2026): al editar un parrafo justificado el bloque
# se desarmaba (palabras a los lados, renglones rotos). La base
# segura ahora es editar SOLO el renglon clicado, en su posicion
# exacta: las palabras no tocadas quedan en su x original (asi se
# conserva la justificacion), solo se redacta ese renglon y los
# demas renglones ni se tocan. Nada de reflow del parrafo.
def _words_from_raw_line(line):
    """Palabras del renglon con su x exacta y formato por
    segmento (una palabra puede traer negrita parcial)."""
    words = []
    cur = None
    prev_x1 = None
    for span in line["spans"]:
        fmt = detect_span_format(span)
        for ch in span.get("chars", []):
            c = ch["c"]
            if c.isspace():
                cur = None
                prev_x1 = None
                continue
            x0, y0, x1, y1 = ch["bbox"]
            # PDFs justificados a veces no traen el caracter
            # espacio, solo posicionan la palabra siguiente: un
            # hueco en x mayor que ~1/4 de la letra es espacio
            # (si no, "TRAVES DE" se pega "TRAVESDE").
            if cur is not None and prev_x1 is not None and \
                    x0 - prev_x1 > fmt["size"] * 0.17:
                cur = None
            prev_x1 = x1
            if cur is None:
                cur = {"text": "", "x0": x0, "x1": x1,
                       "y0": y0, "y1": y1,
                       "baseline": ch["origin"][1],
                       "fmt": fmt, "segments": []}
                words.append(cur)
            cur["text"] += c
            cur["x1"] = x1
            cur["y0"] = min(cur["y0"], y0)
            cur["y1"] = max(cur["y1"], y1)
            seg = cur["segments"][-1] if cur["segments"] else None
            if seg is not None and seg["fmt"] == fmt:
                seg["text"] += c
                seg["x1"] = x1
            else:
                cur["segments"].append(
                    {"text": c, "x0": x0, "x1": x1, "fmt": fmt})
    return words


def get_editable_lines(doc, pageno):
    """Renglones editables con palabras y posiciones exactas."""
    page = doc[pageno]
    lines = []
    for bidx, block in enumerate(page.get_text("rawdict")["blocks"]):
        if block.get("type") != 0:
            continue
        for ln in block["lines"]:
            words = _words_from_raw_line(ln)
            if not words:
                continue
            spans = [sp for sp in ln["spans"]
                     if "".join(c["c"] for c in sp.get("chars", []))
                     .strip()]
            x0 = min(w["x0"] for w in words)
            x1 = max(w["x1"] for w in words)
            center = (x0 + x1) / 2
            align = "left"
            siblings = [l for l in block["lines"]
                        if any(c["c"].strip()
                               for sp in l["spans"]
                               for c in sp.get("chars", []))]
            same_margin = sum(
                1 for l in siblings
                if abs(l["bbox"][0] - x0) < 4
                and abs(l["bbox"][2] - x1) < 12)
            if abs(center - page.rect.width / 2) < 10 \
                    and (x1 - x0) < page.rect.width * 0.62 \
                    and same_margin <= 1:
                align = "center"
            lines.append({
                "bbox": (x0, min(w["y0"] for w in words), x1,
                         max(w["y1"] for w in words)),
                "baseline": words[0]["baseline"],
                "spans": spans, "words": words, "align": align,
                "block": bidx,
                "text": " ".join(w["text"] for w in words),
            })
    lines.sort(key=lambda l: (round(l["bbox"][1], 1), l["bbox"][0]))
    return lines


def find_line_at(doc, pageno, x, y):
    """Renglon bajo el cursor (el que contiene el punto; si no,
    el mas cercano en vertical dentro de su rango horizontal)."""
    best = None
    best_key = None
    for ln in get_editable_lines(doc, pageno):
        x0, y0, x1, y1 = ln["bbox"]
        dy = 0 if y0 - 3 <= y <= y1 + 3 else min(abs(y - y0),
                                                 abs(y - y1))
        dx = 0 if x0 - 6 <= x <= x1 + 6 else min(abs(x - x0),
                                                 abs(x - x1))
        if dy > 14 or dx > 40:
            continue
        key = (dy, dx, (x1 - x0) * (y1 - y0))
        if best_key is None or key < best_key:
            best, best_key = ln, key
    return best


# ---------- Tablas/celdas y edicion por PALABRA ----------
# Luis (22/12/2026): quiso editar solo el nombre del proveedor
# dentro del cuadro de una tabla y se le selecciono todo el
# cuestionario. Las lineas de la tabla son frontera dura: el
# parrafo de una celda no invade las celdas vecinas ni el texto
# de abajo, y con doble clic se edita SOLO la palabra.
def _table_rules(doc, pageno):
    """Segmentos horizontales y verticales dibujados en la hoja
    (bordes de tabla/cuadro). Devuelve (h, v): h = [(y, x0, x1)],
    v = [(x, y0, y1)]."""
    page = doc[pageno]
    h, v = [], []
    try:
        drawings = page.get_drawings()
    except Exception:
        return h, v
    for d in drawings:
        # Solo trazos (bordes); un relleno sin borde no es tabla
        if d.get("color") is None and d.get("fill") is not None:
            continue
        for item in d.get("items", []):
            kind = item[0]
            segs = []
            if kind == "l" and len(item) >= 3:
                segs = [(item[1], item[2])]
            elif kind == "re" and len(item) >= 2:
                r = item[1]
                if r.width >= 25 and r.height >= 9:
                    segs = [((r.x0, r.y0), (r.x1, r.y0)),
                            ((r.x0, r.y1), (r.x1, r.y1)),
                            ((r.x0, r.y0), (r.x0, r.y1)),
                            ((r.x1, r.y0), (r.x1, r.y1))]
            for p1, p2 in segs:
                x0, y0 = float(p1[0]), float(p1[1])
                x1, y1 = float(p2[0]), float(p2[1])
                if abs(y1 - y0) <= 1.6 and abs(x1 - x0) >= 25:
                    h.append(((y0 + y1) / 2, min(x0, x1),
                              max(x0, x1)))
                elif abs(x1 - x0) <= 1.6 and abs(y1 - y0) >= 9:
                    v.append(((x0 + x1) / 2, min(y0, y1),
                              max(y0, y1)))
    return h, v


def find_table_cell_at(doc, pageno, x, y):
    """Celda de tabla que contiene el punto, o None.

    La celda la forman la linea horizontal mas cercana arriba y
    abajo que cruza x, y la vertical mas cercana a izquierda y
    derecha que cruza y. Sin las 4 fronteras no hay celda."""
    h, v = _table_rules(doc, pageno)
    if not h or not v:
        return None
    page = doc[pageno]
    tops = [r for r in h if r[0] < y - 1 and r[1] - 2 <= x <= r[2] + 2]
    bots = [r for r in h if r[0] > y + 1 and r[1] - 2 <= x <= r[2] + 2]
    lefts = [r for r in v if r[0] < x - 1 and r[1] - 2 <= y <= r[2] + 2]
    rights = [r for r in v if r[0] > x + 1 and r[1] - 2 <= y <= r[2] + 2]
    if not (tops and bots and lefts and rights):
        return None
    top = max(tops, key=lambda r: r[0])[0]
    bottom = min(bots, key=lambda r: r[0])[0]
    left = max(lefts, key=lambda r: r[0])[0]
    right = min(rights, key=lambda r: r[0])[0]
    if right - left < 24 or bottom - top < 9:
        return None
    if right - left > page.rect.width * 0.96 and \
            bottom - top > page.rect.height * 0.6:
        return None  # marco de toda la hoja, no una celda
    return (left, top, right, bottom)


def _h_rule_between(h_rules, y_a, y_b, x0, x1):
    """True si una linea horizontal de tabla cruza entre y_a e
    y_b cubriendo buena parte del ancho x0..x1."""
    lo, hi = min(y_a, y_b), max(y_a, y_b)
    for (ry, rx0, rx1) in h_rules:
        if lo - 1 <= ry <= hi + 1:
            cover = min(rx1, x1) - max(rx0, x0)
            if cover > 0.4 * max(x1 - x0, 1) and cover > 25:
                return True
    return False


def _v_rule_between(v_rules, x_a, x_b, y):
    """True si una linea vertical de tabla separa x_a de x_b a
    la altura y (dos celdas vecinas en el mismo renglon)."""
    lo, hi = min(x_a, x_b), max(x_a, x_b)
    for (rx, ry0, ry1) in v_rules:
        if lo + 1 < rx < hi - 1 and ry0 - 2 <= y <= ry1 + 2:
            return True
    return False


def find_word_at(doc, pageno, x, y):
    """Palabra bajo el cursor con su renglon y su celda.

    Devuelve dict con word (texto, x0/x1, baseline, fmt,
    segments), line, index, cell (o None) y avail_right: hasta
    donde puede crecer la palabra nueva sin encimarse (la
    siguiente palabra del renglon, el borde de su celda o el
    fin del renglon, lo que quede mas cerca)."""
    lines = _merge_line_fragments(
        get_editable_lines(doc, pageno),
        v_rules=_table_rules(doc, pageno)[1])
    best = None
    best_key = None
    for ln in lines:
        for idx, w in enumerate(ln["words"]):
            dx = 0 if w["x0"] - 2 <= x <= w["x1"] + 2 else \
                min(abs(x - w["x0"]), abs(x - w["x1"]))
            dy = 0 if w["y0"] - 3 <= y <= w["y1"] + 3 else \
                min(abs(y - w["y0"]), abs(y - w["y1"]))
            if dx > 14 or dy > 8:
                continue
            key = (dy, dx)
            if best_key is None or key < best_key:
                best, best_key = (ln, idx, w), key
    if best is None:
        return None
    ln, idx, w = best
    cx = (w["x0"] + w["x1"]) / 2
    cy = (w["y0"] + w["y1"]) / 2
    cell = find_table_cell_at(doc, pageno, cx, cy)
    avail = ln["bbox"][2]
    if idx + 1 < len(ln["words"]):
        avail = min(avail, ln["words"][idx + 1]["x0"] - 3)
    if cell:
        avail = min(avail, cell[2] - 3)
    avail = max(avail, w["x1"])
    return {"word": w, "line": ln, "index": idx, "cell": cell,
            "avail_right": avail,
            "bbox": (w["x0"], w["y0"], w["x1"], w["y1"]),
            "text": w["text"]}


def edit_word(doc, pageno, info, new_text, fmt=None,
              dx=0.0, dy=0.0):
    """Edita SOLO esa palabra en su lugar exacto.

    Solo se redacta la caja de la palabra: la tabla, las demas
    palabras y todo el resto de la hoja ni se tocan. Si la
    palabra nueva es mas larga, crece hacia el espacio libre
    de su renglon/celda; si aun asi no cabe, se reduce su
    letra poco a poco sin desarmar nada."""
    page = doc[pageno]
    w = info["word"]
    new_text = " ".join((new_text or "").split())
    use_fmt = dict(fmt) if fmt is not None else dict(w["fmt"])
    baseline = w["baseline"] + dy
    x_start = w["x0"] + dx
    avail_w = max(info.get("avail_right", w["x1"]) + dx - x_start,
                  6.0)
    shrunk = False
    if new_text:
        width = _word_width(new_text, use_fmt)
        if width > avail_w and width > 0:
            factor = max(0.6, avail_w / width)
            if factor < 0.999:
                use_fmt["size"] = use_fmt["size"] * factor
                shrunk = True
    redact = pymupdf.Rect(w["x0"] - 0.6, w["y0"] + 0.3,
                          w["x1"] + 0.6, w["y1"] - 0.3)
    if redact.width > 1 and redact.height > 0.5:
        page.add_redact_annot(redact)
        page.apply_redactions(
            images=pymupdf.PDF_REDACT_IMAGE_NONE,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
    if new_text:
        if fmt is None and w.get("segments") and \
                len(w["segments"]) > 1 and not shrunk:
            # Palabra con negrita parcial y sin cambio de formato:
            # la nueva hereda el formato del primer segmento
            use_fmt = dict(w["segments"][0]["fmt"])
        _insert_formatted(page, (x_start, baseline), new_text,
                          use_fmt)
    return {"bbox": info["bbox"], "baseline": baseline,
            "shrunk": shrunk, "cell": info.get("cell")}


# ---------- Edicion por AREA marcada con el cursor ----------
# Luis (22/12/2026): la deteccion automatica de parrafo le
# seleccionaba texto que no queria y amontonaba palabras.
# Nuevo modelo simple: EL marca con el cursor el rectangulo
# del area que quiere usar y SOLO el texto dentro de esa area
# se edita. Nada fuera del rectangulo se toca jamas: no se
# empuja ni se redibuja texto de fuera.
def area_text_info(doc, pageno, rect):
    """Texto dentro del rectangulo marcado por Luis, CON su
    estructura: renglones visuales (misma linea base) y, dentro
    de cada renglon, segmentos/columna separados por una linea
    vertical de tabla o un hueco grande. Cada palabra guarda su
    posicion exacta: el editor muestra el texto como se ve en
    la hoja y al aplicar cada renglon se redibuja en su lugar,
    sin juntar todo a la izquierda ni sacar el texto de su
    celda (captura de Luis, 22/12/2026: marco un area grande
    sobre una tabla y RFC/PROVEEDOR quedaron amontonados a la
    izquierda, fuera de las celdas).

    Solo entran las palabras cuyo CENTRO cae dentro del area:
    una palabra a medias en el borde no se incluye ni se toca.
    Devuelve dict con text (renglones con salto de linea),
    editor_text (segmentos separados con tabulador, para que
    el editor respete las columnas), rows, words, fmt
    dominante, baseline del primer renglon, leading, rules
    (lineas de tabla dentro del area, para dibujarlas sobre el
    editor) y rect."""
    rx0, ry0, rx1, ry1 = [float(v) for v in rect]
    if rx1 < rx0:
        rx0, rx1 = rx1, rx0
    if ry1 < ry0:
        ry0, ry1 = ry1, ry0
    chosen = []
    for ln in get_editable_lines(doc, pageno):
        for w in ln["words"]:
            cx = (w["x0"] + w["x1"]) / 2
            cy = (w["y0"] + w["y1"]) / 2
            if rx0 - 0.5 <= cx <= rx1 + 0.5 and \
                    ry0 - 0.5 <= cy <= ry1 + 0.5:
                chosen.append(w)
    # Renglones VISUALES: misma linea base, aunque el PDF traiga
    # cada celda como bloque/renglon separado (RFC y PROVEEDOR
    # estan en el mismo renglon de la tabla).
    chosen.sort(key=lambda w: (w["baseline"], w["x0"]))
    grouped = []
    for w in chosen:
        tol = max(2.0, w["fmt"]["size"] * 0.35)
        if grouped and abs(w["baseline"]
                           - grouped[-1][0]["baseline"]) <= tol:
            grouped[-1].append(w)
        else:
            grouped.append([w])
    h_rules, v_rules = _table_rules(doc, pageno)
    rows = []
    for ws in grouped:
        ws = sorted(ws, key=lambda w: w["x0"])
        baseline = ws[0]["baseline"]
        # Segmentos/columna: una linea vertical de tabla entre
        # dos palabras, o un hueco grande, abre columna nueva.
        segments = []
        start = 0
        for i in range(1, len(ws) + 1):
            split = i == len(ws)
            if not split:
                gap = ws[i]["x0"] - ws[i - 1]["x1"]
                split = gap > max(20.0,
                                  ws[i]["fmt"]["size"] * 2.0) \
                    or _v_rule_between(v_rules, ws[i - 1]["x1"],
                                       ws[i]["x0"], baseline)
            if split:
                segments.append({"start": start, "end": i,
                                 "x0": ws[start]["x0"],
                                 "x1": ws[i - 1]["x1"]})
                start = i
        for si, seg in enumerate(segments):
            # Hasta donde puede crecer este segmento sin salirse
            # de su celda ni invadir la columna siguiente: la
            # linea vertical mas cercana a su derecha, la
            # columna siguiente o el borde del area marcada.
            limit = rx1 - 2
            for (vx, vy0, vy1) in v_rules:
                if seg["x1"] - 1 <= vx <= rx1 + 2 \
                        and vy0 - 2 <= baseline <= vy1 + 2:
                    limit = min(limit, vx - 3)
            if si + 1 < len(segments):
                limit = min(limit, segments[si + 1]["x0"] - 4)
            seg["right_limit"] = max(limit, seg["x1"])
        rows.append({
            "words": ws, "baseline": baseline,
            "bbox": (ws[0]["x0"], min(w["y0"] for w in ws),
                     max(w["x1"] for w in ws),
                     max(w["y1"] for w in ws)),
            "text": " ".join(w["text"] for w in ws),
            "segments": segments,
        })
    words = [w for row in rows for w in row["words"]]
    text = "\n".join(row["text"] for row in rows)
    editor_text = "\n".join(
        "\t".join(" ".join(w["text"] for w in
                           row["words"][seg["start"]:seg["end"]])
                  for seg in row["segments"])
        for row in rows)
    # Formato dominante por cantidad de caracteres
    fmt = None
    best = -1
    counts = {}
    for w in words:
        key = (w["fmt"]["family"], w["fmt"]["size"],
               w["fmt"]["bold"], w["fmt"]["italic"],
               w["fmt"]["color"])
        counts[key] = counts.get(key, 0) + len(w["text"])
        if counts[key] > best:
            best = counts[key]
            fmt = dict(w["fmt"])
    if fmt is None:
        fmt = {"family": DEFAULT_FAMILY, "size": 11.0,
               "bold": False, "italic": False,
               "underline": False, "color": (0, 0, 0),
               "align": "left"}
    baselines = [row["baseline"] for row in rows]
    diffs = [b2 - b1 for b1, b2 in zip(baselines, baselines[1:])
             if b2 - b1 > 2]
    leading = sorted(diffs)[len(diffs) // 2] if diffs else \
        float(fmt["size"]) * 1.3
    fmt["align"] = "left"
    # Lineas de tabla dentro del area (recortadas al area), para
    # que el editor las muestre y la tabla no "desaparezca"
    # bajo el fondo blanco mientras Luis edita.
    rules = []
    for (hy, hx0, hx1) in h_rules:
        if ry0 - 1 <= hy <= ry1 + 1 and hx1 > rx0 and hx0 < rx1:
            rules.append((max(hx0, rx0), hy, min(hx1, rx1), hy))
    for (vx, vy0, vy1) in v_rules:
        if rx0 - 1 <= vx <= rx1 + 1 and vy1 > ry0 and vy0 < ry1:
            rules.append((vx, max(vy0, ry0), vx, min(vy1, ry1)))
    return {"rect": (rx0, ry0, rx1, ry1), "text": text,
            "editor_text": editor_text, "rows": rows,
            "words": words, "fmt": fmt, "align": "left",
            "baseline": baselines[0] if baselines else None,
            "leading": leading, "rules": rules,
            "left": min((w["x0"] for w in words), default=rx0)}


def _area_wrap(text, fmt, width):
    """Renglones que caben en el ancho del area marcada,
    midiendo con el ancho real (acentos incluidos). Solo para
    area VACIA (texto nuevo): si habia texto, se conserva su
    estructura renglon por renglon."""
    space_w = max(_word_width(" ", fmt), 0.5)
    rows = []
    for chunk in (text or "").split("\n"):
        words = chunk.split()
        if not words:
            rows.append([])
            continue
        cur, cur_w = [], 0.0
        for w in words:
            ww = _word_width(w, fmt)
            add = ww if not cur else cur_w + space_w + ww
            if cur and add > width:
                rows.append(cur)
                cur, cur_w, add = [], 0.0, ww
            cur.append(w)
            cur_w = add
        if cur:
            rows.append(cur)
    return rows


def _area_segment_of(row, idx):
    for seg in row["segments"]:
        if seg["start"] <= idx < seg["end"]:
            return seg
    return row["segments"][-1] if row["segments"] else None


def _area_row_placements(row, new_words, fmt, dx, dy,
                         final_rect):
    """Donde va cada palabra nueva de UN renglon del area.

    - Palabra que no cambio: su x EXACTA original (columnas y
      celdas intactas), con su formato y segmentos.
    - Palabra cambiada/agregada: en el lugar de la original;
      si es mas larga se ajusta SOLO ella (letra mas chica y,
      en ultimo caso, condensada) para caber antes de la
      siguiente palabra, del borde de su celda o del area.
      Las demas palabras NO se recorren.
    Devuelve (placements, shrunk)."""
    import difflib
    old = row["words"]
    baseline = row["baseline"] + dy
    override = fmt is not None
    placements = []
    shrunk = False
    matcher = difflib.SequenceMatcher(
        a=[w["text"] for w in old], b=new_words, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for k in range(j2 - j1):
                w = old[i1 + k]
                seg = _area_segment_of(row, i1 + k)
                placements.append({
                    "text": new_words[j1 + k],
                    "x": w["x0"] + dx, "baseline": baseline,
                    "fmt": dict(fmt) if override else w["fmt"],
                    "segments": None if override
                    else w["segments"],
                    "exact_w": None if override
                    else w["x1"] - w["x0"],
                    "limit": (seg["right_limit"] + dx
                              if seg else final_rect[2] - 2),
                    "changed": False})
        elif tag in ("replace", "insert"):
            if i1 < len(old):
                ref = old[i1]
                start_x = ref["x0"] + dx
                seg = _area_segment_of(row, i1)
            elif old:
                ref = old[-1]
                start_x = ref["x1"] + dx \
                    + ref["fmt"]["size"] * 0.28
                seg = _area_segment_of(row, len(old) - 1)
            else:
                ref = None
                start_x = final_rect[0] + 2
                seg = None
            ref_fmt = dict(fmt) if override else (
                dict(ref["fmt"]) if ref else
                {"family": DEFAULT_FAMILY, "size": 11,
                 "bold": False, "italic": False,
                 "underline": False, "color": (0, 0, 0),
                 "align": "left"})
            # Limite duro: siguiente palabra que no cambio, borde
            # de la celda/columna o borde del area marcada.
            limit = final_rect[2] - 2
            if seg:
                limit = min(limit, seg["right_limit"] + dx)
            if i2 < len(old):
                limit = min(limit, old[i2]["x0"] + dx - 3)
            limit = max(limit, start_x + 6)
            gap = ref_fmt["size"] * 0.28
            widths = [_word_width(t, ref_fmt)
                      for t in new_words[j1:j2]]
            total = sum(widths) + gap * max(len(widths) - 1, 0)
            avail = limit - start_x
            factor = 1.0
            if total > avail and total > 0:
                factor = max(0.55, avail / total)
                shrunk = True
            cx = start_x
            for t, ww in zip(new_words[j1:j2], widths):
                wfmt = dict(ref_fmt)
                if factor < 1.0:
                    wfmt["size"] = wfmt["size"] * factor
                shown = ww * factor
                placements.append({
                    "text": t, "x": cx, "baseline": baseline,
                    "fmt": wfmt, "segments": None,
                    "exact_w": None, "limit": limit,
                    "fit": shown if total * factor > avail + 0.5
                    else None,
                    "changed": True})
                cx += shown + gap * factor
    return placements, shrunk


def apply_format_in_rect(doc, pageno, rect, fmt,
                         right_limit=None):
    """Brocha Copiar formato: pone el formato `fmt` a las
    palabras dentro del rectangulo, sin cambiar las palabras
    ni tocar nada de fuera.

    Cada renglon/segmento se repinta desde su x original con
    el formato nuevo y los espacios de ese formato; la linea
    base no se mueve. Si con la letra nueva el segmento ya no
    cabe hasta su limite (celda, columna siguiente, borde del
    area o `right_limit`), la letra de ese segmento se reduce
    lo justo para que no se encime con lo de al lado. Con
    alineacion centro/derecha el segmento se acomoda dentro
    del ancho que ocupaba originalmente.
    Devuelve cuantas palabras se repintaron."""
    info = area_text_info(doc, pageno, rect)
    if not info["words"]:
        return 0
    page = doc[pageno]
    # Borrar solo las palabras del area, caja por caja: las
    # lineas de tabla y todo lo de fuera quedan intactos.
    for w in info["words"]:
        redact = pymupdf.Rect(w["x0"] - 0.6, w["y0"] + 0.3,
                              w["x1"] + 0.6, w["y1"] - 0.3)
        if redact.width > 1 and redact.height > 0.5:
            page.add_redact_annot(redact)
    page.apply_redactions(
        images=pymupdf.PDF_REDACT_IMAGE_NONE,
        graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
    use = dict(fmt)
    use["align"] = "left"  # la alineacion se resuelve por segmento
    for row in info["rows"]:
        for seg in row["segments"]:
            words = row["words"][seg["start"]:seg["end"]]
            if not words:
                continue
            seg_fmt = dict(use)
            space_w = max(_word_width(" ", seg_fmt), 1.0)
            widths = [_word_width(w["text"], seg_fmt)
                      for w in words]
            total = sum(widths) + space_w * (len(words) - 1)
            limit = seg["right_limit"]
            if right_limit is not None:
                limit = max(limit, float(right_limit))
            avail = max(limit - seg["x0"], 6.0)
            if total > avail and total > 0:
                factor = max(0.45, avail / total)
                seg_fmt["size"] = float(seg_fmt["size"]) * factor
                space_w *= factor
                widths = [wd * factor for wd in widths]
                total = sum(widths) + space_w * (len(words) - 1)
            x = seg["x0"]
            align = fmt.get("align", "left")
            orig_w = seg["x1"] - seg["x0"]
            if align == "center" and total < orig_w:
                x += (orig_w - total) / 2
            elif align == "right" and total < orig_w:
                x += orig_w - total
            for w, wd in zip(words, widths):
                _insert_formatted(page, (x, row["baseline"]),
                                  w["text"], seg_fmt)
                x += wd + space_w
    return len(info["words"])


def edit_area(doc, pageno, info, new_text, fmt=None,
              rect=None):
    """Edita SOLO el area que Luis marco con el cursor,
    conservando la estructura del texto que habia adentro.

    - Renglon por renglon en su posicion original: columnas,
      celdas y renglones quedan como estaban; solo cambia lo
      que Luis escribio. Un renglon sin cambios ni se toca.
    - Solo se borran las palabras de los renglones cambiados,
      caja por caja: las lineas de la tabla y todo lo de fuera
      del area quedan intactos.
    - Estirar el area con los puntitos solo da mas espacio;
      no recorre ni reacomoda el texto. Mover el area mueve el
      texto con ella.
    - Area vacia: el texto nuevo se escribe dentro del area.
    - Sin cambios de texto ni formato: no se toca el PDF.
    Devuelve dict con unchanged/shrunk/rect."""
    page = doc[pageno]
    orig_rect = tuple(info["rect"])
    final_rect = tuple(rect) if rect else orig_rect
    dx = final_rect[0] - orig_rect[0]
    dy = final_rect[1] - orig_rect[1]
    new_lines = [ln.split() for ln in (new_text or "").split("\n")]
    while new_lines and not new_lines[-1]:
        new_lines.pop()
    orig_lines = [row["text"].split()
                  for row in info.get("rows", [])]
    if not info["words"]:
        return _edit_area_empty(doc, pageno, info, new_text,
                                fmt, final_rect)
    if fmt is None and abs(dx) < 0.6 and abs(dy) < 0.6 \
            and new_lines == orig_lines:
        return {"unchanged": True, "shrunk": False,
                "rect": final_rect}
    rows = info["rows"]
    # Emparejar renglones nuevos con los originales: si es la
    # misma cantidad, uno a uno; si agrego/borro renglones, por
    # parecido, para no desacomodar los que no tocaron.
    pairs = []       # (row o None, new_words, baseline_extra)
    if len(new_lines) == len(rows):
        pairs = [(row, nl, None)
                 for row, nl in zip(rows, new_lines)]
    else:
        import difflib
        matcher = difflib.SequenceMatcher(
            a=[" ".join(ln) for ln in orig_lines],
            b=[" ".join(ln) for ln in new_lines], autojunk=False)
        leading = float(info.get("leading") or 14)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == "equal":
                for k in range(j2 - j1):
                    pairs.append((rows[i1 + k],
                                  new_lines[j1 + k], None))
            elif tag == "replace":
                common = min(i2 - i1, j2 - j1)
                for k in range(common):
                    pairs.append((rows[i1 + k],
                                  new_lines[j1 + k], None))
                for k in range(common, i2 - i1):
                    pairs.append((rows[i1 + k], [], None))
                for k in range(common, j2 - j1):
                    base = rows[i1 + common - 1]["baseline"] \
                        if common else (
                            rows[i1 - 1]["baseline"]
                            if i1 > 0 else orig_rect[1] + leading)
                    pairs.append((None, new_lines[j1 + k],
                                  base + leading
                                  * (k - common + 1)))
            elif tag == "delete":
                for k in range(i1, i2):
                    pairs.append((rows[k], [], None))
            elif tag == "insert":
                for k in range(j1, j2):
                    if i1 > 0:
                        base = rows[i1 - 1]["baseline"] \
                            + leading * (k - j1 + 1)
                    elif rows:
                        base = rows[0]["baseline"] \
                            - leading * (j2 - k)
                    else:
                        base = orig_rect[1] + leading * (k + 1)
                    pairs.append((None, new_lines[k], base))
    redact_words = []
    placements = []
    shrunk = False
    for row, new_words, extra_baseline in pairs:
        if row is not None:
            old_texts = [w["text"] for w in row["words"]]
            if fmt is None and abs(dx) < 0.6 and abs(dy) < 0.6 \
                    and new_words == old_texts:
                continue  # renglon sin cambios: ni se toca
            redact_words.extend(row["words"])
            if not new_words:
                continue
            placed, row_shrunk = _area_row_placements(
                row, new_words, fmt, dx, dy, final_rect)
            placements.extend(placed)
            shrunk = shrunk or row_shrunk
        elif new_words:
            # Renglon nuevo dentro del area: parte donde parten
            # los demas y se ajusta solo el si no cabe a lo
            # ancho o si quedaria pegado al renglon siguiente.
            use_fmt = dict(fmt) if fmt is not None \
                else dict(info["fmt"])
            x = final_rect[0] + max(info.get("left", orig_rect[0])
                                    - orig_rect[0], 1)
            baseline = (extra_baseline or orig_rect[1]) + dy
            gap = use_fmt["size"] * 0.28
            widths = [_word_width(t, use_fmt) for t in new_words]
            total = sum(widths) + gap * (len(widths) - 1)
            avail = final_rect[2] - 2 - x
            factor = 1.0
            if total > avail and total > 0:
                factor = max(0.55, avail / total)
                shrunk = True
            cx = x
            for t, ww in zip(new_words, widths):
                wfmt = dict(use_fmt)
                if factor < 1.0:
                    wfmt["size"] = wfmt["size"] * factor
                placements.append({
                    "text": t, "x": cx, "baseline": baseline,
                    "fmt": wfmt, "segments": None,
                    "exact_w": None, "limit": final_rect[2] - 2,
                    "fit": ww * factor
                    if total * factor > avail + 0.5 else None,
                    "changed": True})
                cx += ww * factor + gap * factor
    for w in redact_words:
        redact = pymupdf.Rect(w["x0"] - 0.6, w["y0"] + 0.3,
                              w["x1"] + 0.6, w["y1"] - 0.3)
        if redact.width > 1 and redact.height > 0.5:
            page.add_redact_annot(redact)
    if redact_words:
        page.apply_redactions(
            images=pymupdf.PDF_REDACT_IMAGE_NONE,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
    for pi, p in enumerate(placements):
        if p["segments"]:
            for seg in p["segments"]:
                seg_w = max(seg["x1"] - seg["x0"], 0.5)
                _insert_formatted(
                    page, (seg["x0"] + dx, p["baseline"]),
                    seg["text"], seg["fmt"], fit_width=seg_w)
        else:
            fit = p.get("fit")
            if fit is None and not p["changed"]:
                # Palabra igual redibujada (se movio el area o
                # cambio el formato): condensada a su hueco
                # original para no encimarse con la siguiente.
                nxt = placements[pi + 1]["x"] \
                    if pi + 1 < len(placements) \
                    and abs(placements[pi + 1]["baseline"]
                            - p["baseline"]) < 2 \
                    else p["limit"] + 3
                fit = max(nxt - p["x"] - 3, 2.0)
            _insert_formatted(page, (p["x"], p["baseline"]),
                              p["text"], p["fmt"], fit_width=fit)
    return {"unchanged": False, "shrunk": shrunk,
            "rect": final_rect}


def _edit_area_empty(doc, pageno, info, new_text, fmt,
                     final_rect):
    """Area vacia: texto nuevo dentro del rectangulo marcado,
    reacomodado a ese ancho. Nada de fuera se toca."""
    page = doc[pageno]
    use_fmt = dict(fmt) if fmt is not None else dict(info["fmt"])
    clean_lines = [" ".join(ln.split())
                   for ln in (new_text or "").split("\n")]
    while clean_lines and not clean_lines[-1]:
        clean_lines.pop()
    clean = "\n".join(clean_lines)
    if not clean.strip():
        return {"unchanged": True, "shrunk": False,
                "rect": final_rect}
    rx0, ry0, rx1, ry1 = final_rect
    width = max(rx1 - rx0 - 2, 20.0)
    height = max(ry1 - ry0, 10.0)
    size = float(use_fmt.get("size", 11) or 11)
    leading = max(size * 1.3, size * 1.12)
    shrunk = False
    rows = _area_wrap(clean, use_fmt, width)
    while len(rows) > 1 and \
            (len(rows) - 1) * leading + size > height + 2 and \
            use_fmt["size"] > 6.0:
        factor = 0.94
        use_fmt["size"] = max(6.0, use_fmt["size"] * factor)
        leading = max(leading * factor, use_fmt["size"] * 1.12)
        shrunk = True
        rows = _area_wrap(clean, use_fmt, width)
    size = float(use_fmt["size"])
    baseline = ry0 + size
    space_w = max(_word_width(" ", use_fmt), 0.5)
    align = use_fmt.get("align", "left")
    for ri, row in enumerate(rows):
        if not row:
            baseline += leading
            continue
        widths = [_word_width(t, use_fmt) for t in row]
        line_w = sum(widths) + space_w * (len(row) - 1)
        if align == "center":
            x = rx0 + max((width - line_w) / 2, 0) + 1
            gap = space_w
        elif align == "right":
            x = rx0 + max(width - line_w, 0) + 1
            gap = space_w
        elif align == "justify" and ri < len(rows) - 1 \
                and len(row) > 1 and line_w < width:
            x = rx0 + 1
            gap = space_w + (width - line_w) / (len(row) - 1)
        else:
            x = rx0 + 1
            gap = space_w
        for t, ww in zip(row, widths):
            _insert_formatted(page, (x, baseline), t, use_fmt,
                              fit_width=width if ww > width
                              else None)
            x += min(ww, width) + gap
        baseline += leading
    return {"unchanged": False, "shrunk": shrunk,
            "rect": final_rect}


def _word_width(text, fmt):
    return _measure_text(text, fmt)


def edit_line_preserving(doc, pageno, line, new_text, fmt=None,
                         dx=0.0, dy=0.0):
    """Edita SOLO este renglon sin mover nada mas.

    - Las palabras que no cambiaron quedan en su x EXACTA
      (justificacion y columnas intactas).
    - La palabra editada va en el lugar de la original; si es
      mas corta queda un hueco leve y lo demas NO se mueve.
    - Solo si la palabra nueva es mas larga y se encimaria, se
      recorren las siguientes lo minimo; si aun asi no cabe en
      el ancho original del renglon, se compactan los espacios
      y en ultimo caso se reduce la letra de ESTE renglon.
    - fmt=None conserva el formato de cada palabra (negritas
      parciales); con fmt (barra de formato cambiada por Luis)
      se aplica ese formato a todo el renglon.
    - Solo se redacta la caja de este renglon."""
    import difflib
    page = doc[pageno]
    old = line["words"]
    new_words = (new_text or "").split()
    if (fmt is None and not dx and not dy
            and new_words == [w["text"] for w in old]):
        # Sin cambios: NO se toca el PDF. Redibujar con la letra
        # sustituta solo puede desacomodar lo que ya estaba bien.
        return {"bbox": tuple(line["bbox"]),
                "baseline": line["baseline"],
                "words": len(old), "shrunk": False,
                "size_used": old[0]["fmt"]["size"] if old else 0,
                "unchanged": True}
    x0, y0, x1, y1 = line["bbox"]
    baseline = line["baseline"] + dy
    override = fmt is not None
    placements = [None] * len(new_words)
    matcher = difflib.SequenceMatcher(
        a=[w["text"] for w in old], b=new_words, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for k in range(j2 - j1):
                w = old[i1 + k]
                placements[j1 + k] = {
                    "text": new_words[j1 + k], "desired": w["x0"],
                    "fmt": dict(fmt) if override else w["fmt"],
                    "segments": None if override else w["segments"],
                    "exact_w": None if override else w["x1"] - w["x0"],
                    "changed": False,
                }
        elif tag in ("replace", "insert"):
            if i1 < len(old):
                ref = old[i1]
                start_x = ref["x0"]
            elif old:
                ref = old[-1]
                start_x = ref["x1"] + ref["fmt"]["size"] * 0.28
            else:
                ref = None
                start_x = x0
            ref_fmt = dict(fmt) if override else (
                dict(ref["fmt"]) if ref else
                {"family": DEFAULT_FAMILY, "size": 11, "bold": False,
                 "italic": False, "underline": False,
                 "color": (0, 0, 0), "align": "left"})
            cx = start_x
            for j in range(j1, j2):
                placements[j] = {"text": new_words[j],
                                 "desired": cx, "fmt": dict(ref_fmt),
                                 "segments": None, "exact_w": None,
                                 "changed": True}
                cx += _word_width(new_words[j], ref_fmt) \
                    + ref_fmt["size"] * 0.28
    for p in placements:
        p["width"] = p["exact_w"] if p["exact_w"] is not None \
            else _word_width(p["text"], p["fmt"])
        p["x"] = p["desired"]
    align = (fmt or {}).get("align") if override else None
    centered = align == "center" or (
        align in (None, "left") and line.get("align") == "center"
        and not override)
    scale = 1.0
    if placements:
        size0 = placements[0]["fmt"]["size"]
        min_gap = max(2.0, size0 * 0.22)
        if centered:
            total = sum(p["width"] for p in placements) \
                + min_gap * 1.3 * (len(placements) - 1)
            cx = (x0 + x1) / 2 - total / 2
            for p in placements:
                p["x"] = cx
                cx += p["width"] + min_gap * 1.3
        else:
            # Resolver encimes recorriendo lo minimo a la derecha
            prev_end = None
            for p in placements:
                if prev_end is not None:
                    p["x"] = max(p["x"], prev_end + min_gap)
                prev_end = p["x"] + p["width"]
            # Si se sale del ancho original: compactar espacios
            # y, en ultimo caso, reducir la letra de este renglon
            right = x1
            if prev_end > right + 1 and len(placements) > 1:
                words_w = sum(p["width"] for p in placements)
                avail = right - x0
                if words_w + max(min_gap, 2.2) * (len(placements) - 1) <= avail:
                    gap = (avail - words_w) / (len(placements) - 1)
                    cx = x0
                    for p in placements:
                        p["x"] = cx
                        cx += p["width"] + gap
                else:
                    # Primero se reduce solo la palabra cambiada,
                    # para que el resto del renglon no se note
                    changed = [p for p in placements
                               if p.get("changed")]
                    excess = words_w + min_gap * (
                        len(placements) - 1) - avail
                    cw = sum(p["width"] for p in changed)
                    if changed and cw > excess + 4:
                        f = max(0.72, (cw - excess) / cw)
                        for p in changed:
                            p["fmt"] = dict(p["fmt"])
                            p["fmt"]["size"] *= f
                            p["width"] = _word_width(
                                p["text"], p["fmt"])
                        words_w = sum(p["width"] for p in placements)
                    if words_w + min_gap * (len(placements) - 1) \
                            <= avail:
                        gap = max(1.8, (avail - words_w)
                                  / (len(placements) - 1))
                        cx = x0
                        for p in placements:
                            p["x"] = cx
                            cx += p["width"] + gap
                        scale = 0.99
                    else:
                        scale = max(0.7, avail / max(
                            words_w + min_gap
                            * (len(placements) - 1), 1))
                        cx = x0
                        for p in placements:
                            p["fmt"] = dict(p["fmt"])
                            p["fmt"]["size"] = \
                                p["fmt"]["size"] * scale
                            p["width"] = _word_width(
                                p["text"], p["fmt"])
                            p["segments"] = None
                            p["x"] = cx
                            cx += p["width"] + min_gap * scale
    redact = pymupdf.Rect(x0 - 1, y0 + 0.3, x1 + 1, y1 - 0.3)
    if redact.width > 1 and redact.height > 0.5:
        page.add_redact_annot(redact)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
    for pi, p in enumerate(placements):
        px = p["x"] + dx
        # Hueco real de la palabra: hasta donde empieza la
        # siguiente menos un espacio minimo. La letra sustituta
        # se condensa a ese hueco si es mas ancha que la
        # original, para que nunca se encime con la siguiente.
        slot = None
        if not p.get("changed"):
            nxt = placements[pi + 1]["x"] \
                if pi + 1 < len(placements) else x1 + 2
            slot = max(nxt - p["x"] - 3.0, 2.0)
        if p["segments"] and abs(p["x"] - p["desired"]) < 0.01:
            exact = p.get("exact_w") or sum(
                s["x1"] - s["x0"] for s in p["segments"]) or 1
            for seg in p["segments"]:
                seg_w = max(seg["x1"] - seg["x0"], 0.5)
                _insert_formatted(
                    page, (seg["x0"] + dx, baseline), seg["text"],
                    seg["fmt"],
                    fit_width=(slot * seg_w / exact
                               if slot else seg_w))
        elif p["segments"]:
            sx = px
            exact = p.get("exact_w") or sum(
                s["x1"] - s["x0"] for s in p["segments"]) or 1
            for seg in p["segments"]:
                seg_w = max(seg["x1"] - seg["x0"], 0.5)
                w = _insert_formatted(
                    page, (sx, baseline), seg["text"], seg["fmt"],
                    fit_width=(slot * seg_w / exact
                               if slot else None))
                sx += w
        else:
            _insert_formatted(
                page, (px, baseline), p["text"], p["fmt"],
                fit_width=slot)
    return {"bbox": tuple(line["bbox"]), "baseline": baseline,
            "words": len(placements), "shrunk": scale < 0.99,
            "size_used": (placements[0]["fmt"]["size"]
                          if placements else 0)}


def edit_block(doc, pageno, block, new_text, fmt=None, dx=0.0,
               dy=0.0):
    """Compatibilidad: ya NO reacomoda el parrafo. Compara
    renglon por renglon y solo redibuja los renglones que
    cambiaron, en su posicion exacta (ver edit_line_preserving).
    Los renglones iguales ni se tocan."""
    import difflib
    bx0, by0, bx1, by1 = block["bbox"]
    orig = [ln for ln in get_editable_lines(doc, pageno)
            if ln["bbox"][1] >= by0 - 3 and ln["bbox"][3] <= by1 + 3
            and ln["bbox"][2] >= bx0 - 3 and ln["bbox"][0] <= bx1 + 3]
    # fmt igual al detectado = Luis no cambio formato: conservar
    # el formato palabra por palabra (negritas parciales)
    if fmt is not None and block.get("spans"):
        if fmt == detect_span_format(block["spans"][-1]):
            fmt = None
    new_lines = [t.strip() for t in (new_text or "").split("\n")]
    rows = []
    shrunk = False
    matcher = difflib.SequenceMatcher(
        a=[ln["text"] for ln in orig], b=new_lines, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            rows += [(orig[i]["text"], orig[i]["bbox"][0],
                      orig[i]["baseline"]) for i in range(i1, i2)]
        elif tag == "delete":
            for i in range(i1, i2):
                edit_line_preserving(doc, pageno, orig[i], "",
                                     fmt=None, dx=dx, dy=dy)
        elif tag == "insert":
            base = orig[i1 - 1] if i1 > 0 else (
                orig[0] if orig else None)
            if base is None:
                continue
            spacing = base["words"][0]["fmt"]["size"] * 1.3
            for k, j in enumerate(range(j1, j2)):
                fake = dict(base)
                fake["bbox"] = (base["bbox"][0],
                                base["bbox"][1] + spacing * (k + 1),
                                base["bbox"][2],
                                base["bbox"][3] + spacing * (k + 1))
                fake["baseline"] = base["baseline"] \
                    + spacing * (k + 1)
                fake["words"] = []
                info = edit_line_preserving(
                    doc, pageno, fake, new_lines[j], fmt=fmt,
                    dx=dx, dy=dy)
                shrunk = shrunk or info["shrunk"]
                rows.append((new_lines[j], fake["bbox"][0],
                             fake["baseline"]))
        else:  # replace: parejas en orden; sobrantes se borran
            pairs = min(i2 - i1, j2 - j1)
            for k in range(pairs):
                if orig[i1 + k]["text"] != new_lines[j1 + k]:
                    info = edit_line_preserving(
                        doc, pageno, orig[i1 + k], new_lines[j1 + k],
                        fmt=fmt, dx=dx, dy=dy)
                    shrunk = shrunk or info["shrunk"]
                rows.append((new_lines[j1 + k],
                             orig[i1 + k]["bbox"][0],
                             orig[i1 + k]["baseline"]))
            for i in range(i1 + pairs, i2):
                edit_line_preserving(doc, pageno, orig[i], "",
                                     fmt=None, dx=dx, dy=dy)
            for j in range(j1 + pairs, j2):
                base = orig[i2 - 1]
                fake = dict(base)
                fake["words"] = []
                info = edit_line_preserving(
                    doc, pageno, fake, new_lines[j], fmt=fmt,
                    dx=dx, dy=dy)
                shrunk = shrunk or info["shrunk"]
    return {"size_used": float((fmt or {}).get("size", 11)),
            "lines": len(rows), "rows": rows,
            "expanded": False, "shrunk": shrunk}



# ---------- Edicion por PARRAFO con empuje hacia abajo ----------
def _line_size(line):
    """Tamano dominante del renglon (por caracteres, no el de la
    primera palabra: una negrita inicial no debe partir nada)."""
    counts = {}
    for w in line["words"]:
        key = round(w["fmt"]["size"], 1)
        counts[key] = counts.get(key, 0) + len(w["text"])
    if not counts:
        return 11.0
    return max(counts, key=counts.get)


def _merge_line_fragments(lines, v_rules=None):
    """Une fragmentos del MISMO renglon visual (misma linea base).

    En PDFs justificados de Word cada palabra/segmento puede venir
    posicionado por separado y PyMuPDF lo parte en varios
    "renglones" con la misma base. Sin unirlos, el parrafo se
    detecta en pedazos y el editor solo selecciona un fragmento.
    Solo se unen fragmentos vecinos en x (hueco chico): dos
    columnas a la misma altura NO se unen."""
    ordered = sorted(lines, key=lambda l: (l["baseline"],
                                           l["bbox"][0]))
    merged = []
    for ln in ordered:
        if merged:
            prev = merged[-1]
            gap_x = ln["bbox"][0] - prev["bbox"][2]
            if (abs(ln["baseline"] - prev["baseline"]) <= 2.0
                    and -6 <= gap_x <= 54
                    and not (v_rules and _v_rule_between(
                        v_rules, prev["bbox"][2], ln["bbox"][0],
                        ln["baseline"]))
                    and abs(_line_size(ln)
                            - _line_size(prev)) <= 2.5):
                prev["words"] = sorted(prev["words"] + ln["words"],
                                       key=lambda w: w["x0"])
                prev["bbox"] = (
                    min(prev["bbox"][0], ln["bbox"][0]),
                    min(prev["bbox"][1], ln["bbox"][1]),
                    max(prev["bbox"][2], ln["bbox"][2]),
                    max(prev["bbox"][3], ln["bbox"][3]))
                prev["spans"] = prev.get("spans", []) + \
                    ln.get("spans", [])
                prev["text"] = " ".join(w["text"]
                                        for w in prev["words"])
                if prev.get("align") == "center" and \
                        ln.get("align") != "center":
                    prev["align"] = "left"
                continue
        merged.append(dict(ln))
    merged.sort(key=lambda l: (round(l["bbox"][1], 1), l["bbox"][0]))
    return merged


_INCISO_RE = None


def _starts_inciso(text):
    """True si el renglon abre un inciso/apartado nuevo:
    a) b) c), 1. 2), PRIMERO., CLAUSULA..., etc."""
    global _INCISO_RE
    if _INCISO_RE is None:
        import re
        _INCISO_RE = re.compile(
            r"^\s*(?:[a-zA-Z]\)|[ivxIVX]{1,4}\)|\d{1,2}[.)]|"
            r"PRIMERO\.|SEGUNDO\.|TERCERO\.|CUARTO\.|QUINTO\.|"
            r"SEXTO\.|SÉPTIMO\.|SEPTIMO\.|OCTAVO\.|NOVENO\.|"
            r"DÉCIMO\.|DECIMO\.|CLÁUSULA\b|CLAUSULA\b|"
            r"DECLARACIONES\b|ANTECEDENTES\b)")
    return bool(_INCISO_RE.match(text or ""))


def _dominant_fmt(lines):
    """Formato que mas caracteres cubre en el parrafo."""
    counts = {}
    for ln in lines:
        for w in ln["words"]:
            key = (w["fmt"]["family"], round(w["fmt"]["size"], 1),
                   w["fmt"]["bold"], w["fmt"]["italic"],
                   tuple(w["fmt"]["color"]))
            counts[key] = counts.get(key, 0) + len(w["text"])
    if not counts:
        return {"family": DEFAULT_FAMILY, "size": 11, "bold": False,
                "italic": False, "underline": False,
                "color": (0, 0, 0), "align": "left"}
    family, size, bold, italic, color = max(counts, key=counts.get)
    return {"family": family, "size": size, "bold": bold,
            "italic": italic, "underline": False,
            "color": color, "align": "left"}


def get_paragraphs(doc, pageno):
    """Agrupa los renglones de la hoja en parrafos VISUALES.

    Un parrafo = renglones seguidos en la misma columna con
    interlineado regular, AUNQUE internamente el PDF los traiga
    en bloques separados (contratos de Word: cada renglon su
    bloque, interlineado amplio 1.5-1.7, negritas parciales).
    Antes, un bloque nuevo con hueco > 1.55x la letra partia el
    parrafo renglon por renglon y el editor solo seleccionaba
    un pedazo (captura de Luis, 22/12/2026).

    Lo que SI abre parrafo nuevo: hueco claramente mayor que el
    interlineado tipico de la hoja (renglon en blanco / espacio
    entre parrafos), inciso b) c) d) nuevo, titulo centrado,
    cambio fuerte de tamano o de columna, y renglon anterior
    corto (fin de parrafo) seguido de otro renglon."""
    h_rules, v_rules = _table_rules(doc, pageno)
    lines = _merge_line_fragments(get_editable_lines(doc, pageno),
                                  v_rules=v_rules)
    if not lines:
        return []
    # Interlineado tipico de la hoja: mediana de los huecos entre
    # renglones vecinos que se traslapan en x. Asi un contrato
    # con interlineado 20pt/letra 12 se reconoce como normal y
    # no se parte, y un hueco de parrafo (mayor que ese ritmo)
    # si separa.
    gaps = []
    for a, b in zip(lines, lines[1:]):
        gap = b["baseline"] - a["baseline"]
        overlap = min(a["bbox"][2], b["bbox"][2]) - \
            max(a["bbox"][0], b["bbox"][0])
        if 0 < gap <= _line_size(b) * 3.2 and overlap > 40:
            gaps.append(gap)
    typical = _median(gaps) if gaps else 0
    paras = []
    cur = []
    for ln in lines:
        if not cur:
            cur = [ln]
            continue
        prev = cur[-1]
        size = _line_size(ln)
        gap = ln["baseline"] - prev["baseline"]
        col_left = min(l["bbox"][0] for l in cur)
        col_right = max(l["bbox"][2] for l in cur)
        col_w = max(col_right - col_left, 1)
        overlap = min(ln["bbox"][2], col_right) - \
            max(ln["bbox"][0], col_left)
        lead_ref = typical if typical > 0 else size * 1.35
        # Titulo centrado de verdad: centrado Y lejos del margen
        # izquierdo de la columna (un renglon justificado corto
        # pegado al margen no es titulo aunque PyMuPDF lo marque
        # centrado por venir en su propio bloque).
        ln_centered = (ln.get("align") == "center"
                       and ln["bbox"][0] > col_left + 36)
        prev_centered = (prev.get("align") == "center"
                         and prev["bbox"][0] > col_left + 36)
        prev_short = prev["bbox"][2] < col_right - 0.22 * col_w
        same = (
            0 < gap <= max(lead_ref * 1.38, size * 1.6)
            and abs(size - _line_size(prev)) <= 2.2
            and overlap > 0.25 * max(ln["bbox"][2]
                                     - ln["bbox"][0], 1)
            and ln["bbox"][0] < col_right - 20
            and not ln_centered
            and not prev_centered)
        if same and _starts_inciso(ln["text"]) and (
                gap > lead_ref * 1.12 or prev_short
                or ln["bbox"][0] <= col_left + 18):
            same = False  # inciso/pregunta nueva = parrafo nuevo
        if same and prev_short and gap > lead_ref * 1.18:
            same = False  # fin de parrafo + espacio = otro parrafo
        if same and h_rules and _h_rule_between(
                h_rules, prev["bbox"][3] - 2, ln["bbox"][1] + 2,
                max(prev["bbox"][0], ln["bbox"][0]),
                min(prev["bbox"][2], ln["bbox"][2])):
            # Linea de tabla entre renglones: frontera dura, el
            # parrafo de la celda no invade lo de abajo (Luis,
            # 22/12/2026: editar el proveedor dentro del cuadro
            # le selecciono todo el cuestionario)
            same = False
        if same:
            cur.append(ln)
        else:
            paras.append(cur)
            cur = [ln]
    if cur:
        paras.append(cur)
    result = []
    for plines in paras:
        x0 = min(l["bbox"][0] for l in plines)
        x1 = max(l["bbox"][2] for l in plines)
        y0 = min(l["bbox"][1] for l in plines)
        y1 = max(l["bbox"][3] for l in plines)
        # Margen izquierdo de la columna: el de los renglones de
        # continuacion (sin contar la sangria del primer renglon)
        rest = plines[1:] or plines
        left = sorted(l["bbox"][0] for l in rest)[len(rest) // 2]
        if len(plines) == 1:
            left = plines[0]["bbox"][0]
        gaps = [b["baseline"] - a["baseline"]
                for a, b in zip(plines, plines[1:])]
        size = _dominant_fmt(plines)["size"]
        leading = _median(gaps) if gaps else size * 1.35
        leading = min(max(leading, size * 1.05), size * 2.4)
        # Alineacion: justificado si los renglones que no son el
        # ultimo llegan al margen derecho
        align = "left"
        if all(l.get("align") == "center" for l in plines) and \
                len(plines) == 1:
            align = "center"
        elif len(plines) >= 2:
            body = plines[:-1]
            full = sum(1 for l in body if l["bbox"][2] >= x1 - 7)
            if full >= max(1, len(body) - 0) and \
                    (x1 - left) > 180:
                align = "justify"
        fmt = _dominant_fmt(plines)
        fmt["align"] = align
        result.append({
            "lines": plines,
            "bbox": (x0, y0, x1, y1),
            "left": left, "right": x1,
            "first_x": plines[0]["bbox"][0],
            "leading": leading, "align": align, "fmt": fmt,
            "text": " ".join(l["text"] for l in plines),
        })
    return result


def find_paragraph_at(doc, pageno, x, y):
    """Parrafo bajo el cursor (o el mas cercano en vertical)."""
    best = None
    best_key = None
    for para in get_paragraphs(doc, pageno):
        x0, y0, x1, y1 = para["bbox"]
        dy = 0 if y0 - 3 <= y <= y1 + 3 else min(abs(y - y0),
                                                 abs(y - y1))
        dx = 0 if x0 - 8 <= x <= x1 + 8 else min(abs(x - x0),
                                                 abs(x - x1))
        if dy > 16 or dx > 60:
            continue
        key = (dy, dx, (x1 - x0) * (y1 - y0))
        if best_key is None or key < best_key:
            best, best_key = para, key
    return best


def _cell_lines(doc, pageno, cell):
    """Renglones cuyo texto vive dentro de la celda, recortados
    a las palabras de la celda (un renglon crudo puede traer
    palabras de la celda vecina en la misma linea base)."""
    cx0, cy0, cx1, cy1 = cell
    out = []
    raw = _merge_line_fragments(
        get_editable_lines(doc, pageno),
        v_rules=_table_rules(doc, pageno)[1])
    for ln in raw:
        words = [w for w in ln["words"]
                 if cx0 - 2 <= (w["x0"] + w["x1"]) / 2 <= cx1 + 2
                 and cy0 - 2 <= (w["y0"] + w["y1"]) / 2 <= cy1 + 2]
        if not words:
            continue
        sub = dict(ln)
        sub["words"] = words
        sub["bbox"] = (min(w["x0"] for w in words),
                       min(w["y0"] for w in words),
                       max(w["x1"] for w in words),
                       max(w["y1"] for w in words))
        sub["baseline"] = words[0]["baseline"]
        sub["text"] = " ".join(w["text"] for w in words)
        out.append(sub)
    out.sort(key=lambda l: (l["baseline"], l["bbox"][0]))
    return out


def find_cell_paragraph_at(doc, pageno, x, y):
    """Parrafo limitado a la celda de tabla bajo el cursor.

    Si el clic cae en una celda, el "parrafo mayor" del clic
    simple es solo el texto de ESA celda, nunca el cuestionario
    completo. Devuelve (para, cell) o (None, cell/None). El
    para trae right acotado al interior de la celda para que
    al reacomodar no se salga del cuadro."""
    cell = find_table_cell_at(doc, pageno, x, y)
    if not cell:
        return None, None
    plines = _cell_lines(doc, pageno, cell)
    if not plines:
        return None, cell
    x0 = min(l["bbox"][0] for l in plines)
    x1 = max(l["bbox"][2] for l in plines)
    y0 = min(l["bbox"][1] for l in plines)
    y1 = max(l["bbox"][3] for l in plines)
    rest = plines[1:] or plines
    left = sorted(l["bbox"][0] for l in rest)[len(rest) // 2]
    if len(plines) == 1:
        left = plines[0]["bbox"][0]
    gaps = [b["baseline"] - a["baseline"]
            for a, b in zip(plines, plines[1:])]
    fmt = _dominant_fmt(plines)
    size = fmt["size"]
    leading = _median(gaps) if gaps else size * 1.35
    leading = min(max(leading, size * 1.05), size * 2.4)
    align = "left"
    if len(plines) >= 2:
        body = plines[:-1]
        full = sum(1 for l in body if l["bbox"][2] >= x1 - 7)
        if full >= len(body) and (x1 - left) > 180:
            align = "justify"
    fmt["align"] = align
    para = {"lines": plines, "bbox": (x0, y0, x1, y1),
            "left": left, "right": min(x1, cell[2] - 4),
            "first_x": plines[0]["bbox"][0],
            "leading": leading, "align": align, "fmt": fmt,
            "text": " ".join(l["text"] for l in plines),
            "cell": cell}
    if para["right"] <= para["left"] + 20:
        para["right"] = x1
    return para, cell


def find_cell_line_at(doc, pageno, x, y):
    """Renglon de la celda bajo el cursor (solo sus palabras),
    o None si el punto no esta en una celda."""
    cell = find_table_cell_at(doc, pageno, x, y)
    if not cell:
        return None
    best = None
    best_dy = None
    for ln in _cell_lines(doc, pageno, cell):
        y0, y1 = ln["bbox"][1], ln["bbox"][3]
        dy = 0 if y0 - 3 <= y <= y1 + 3 else min(abs(y - y0),
                                                 abs(y - y1))
        if best_dy is None or dy < best_dy:
            best, best_dy = ln, dy
    if best is None or best_dy > 14:
        return None
    best = dict(best)
    best["cell"] = cell
    # El renglon no puede crecer mas alla del borde de la celda
    bx0, by0, bx1, by1 = best["bbox"]
    best["bbox"] = (bx0, by0, min(bx1, cell[2] - 4), by1) \
        if bx1 > cell[2] - 4 else best["bbox"]
    return best


def _wrap_paragraph(words, first_x, left, right, leading,
                    first_baseline, align, scale=1.0):
    """Acomoda palabras en renglones dentro del ancho del
    parrafo. Devuelve lista de renglones con posiciones x por
    palabra; justificado reparte el espacio entre palabras
    (menos en el ultimo renglon)."""
    rows = []
    cur = []
    cur_w = 0.0
    x_start = first_x
    for w in words:
        fmt = dict(w["fmt"])
        fmt["size"] = fmt["size"] * scale
        width = _word_width(w["text"], fmt)
        space = _word_width(" ", fmt)
        avail = right - x_start
        add = width if not cur else cur_w + space + width
        if cur and add > avail + 0.5:
            rows.append((x_start, cur, cur_w))
            x_start = left
            cur = []
            cur_w = 0.0
            add = width
        cur.append({"text": w["text"], "fmt": fmt,
                    "segments": w.get("segments"),
                    "width": width, "space": space,
                    "changed": w.get("changed", False)})
        cur_w = add
    if cur or not rows:
        rows.append((x_start, cur, cur_w))
    placed = []
    for ri, (x_start, row, row_w) in enumerate(rows):
        baseline = first_baseline + ri * leading * scale
        if not row:
            placed.append({"baseline": baseline, "words": []})
            continue
        space0 = row[0]["space"]
        gaps = len(row) - 1
        if align == "center":
            gap = space0
            cx = x_start + max(0.0, (right - x_start - row_w) / 2)
        elif align == "right":
            gap = space0
            cx = right - row_w
        elif align == "justify" and ri < len(rows) - 1 and gaps:
            natural = sum(w["width"] for w in row) + space0 * gaps
            gap = space0 + max(0.0, (right - x_start - natural)) / gaps
            # Justificacion exagerada se ve fea: tope razonable
            gap = min(gap, space0 * 3.2)
            cx = x_start
        else:
            gap = space0
            cx = x_start
        out = []
        for w in row:
            w = dict(w)
            w["x"] = cx
            out.append(w)
            cx += w["width"] + gap
        placed.append({"baseline": baseline, "words": out})
    return placed


def edit_paragraph_reflow(doc, pageno, para, new_text, fmt=None,
                          dx=0.0, dy=0.0, box_left=None,
                          box_right=None, box_top=None,
                          box_bottom=None):
    """Edita TODO el parrafo con reacomodo y empuje vertical.

    - El texto nuevo se acomoda en el mismo ancho, letra,
      interlineado y alineacion (justificado se re-justifica,
      negritas parciales se conservan palabra por palabra).
    - Si el parrafo crece, el contenido siguiente de la hoja
      se EMPUJA HACIA ABAJO (se redibuja desplazado con su
      formato y x exactas); si se acorta, sube para no dejar
      hueco grande. Nada desaparece ni se encima.
    - Si empujando ya no cabe en la hoja, se reduce la letra
      del parrafo editado poco a poco; si aun asi no cabe,
      devuelve {"error": ...} SIN tocar el documento.
    - fmt (barra de formato cambiada) manda en familia, tamano
      y color; negrita/cursiva de cada palabra se conserva."""
    import difflib
    page = doc[pageno]
    old_words = [w for ln in para["lines"] for w in ln["words"]]
    new_tokens = (new_text or "").split()
    box_changed = (
        (box_left is not None
         and abs(box_left - para["bbox"][0]) > 0.6)
        or (box_right is not None
            and abs(box_right - para["right"]) > 0.6)
        or (box_top is not None
            and abs(box_top - para["bbox"][1]) > 0.6)
        or (box_bottom is not None
            and abs(box_bottom - para["bbox"][3]) > 0.6))
    if (fmt is None and not dx and not dy and not box_changed
            and new_tokens == [w["text"] for w in old_words]):
        # Abrio el parrafo y aplico SIN cambiar nada: el PDF
        # queda visualmente identico porque NO se toca. Antes
        # se redactaba y redibujaba todo con la letra sustituta
        # y las palabras se amontonaban (Luis, 22/12/2026).
        return {"lines": len(para["lines"]),
                "old_lines": len(para["lines"]), "delta": 0.0,
                "pushed_lines": 0, "scale": 1.0,
                "shrunk": False, "align": para["align"],
                "unchanged": True}
    override = fmt is not None
    align = para["align"]
    if override and fmt.get("align") in ("left", "center", "right",
                                         "justify"):
        # La barra solo manda si Luis cambio la alineacion a
        # proposito; "left" es el valor inicial y no debe
        # quitar un justificado original.
        if fmt["align"] != "left" or align != "justify":
            align = fmt["align"]
    # Formato por palabra: las que no cambiaron conservan el
    # suyo (negritas parciales); las nuevas heredan del vecino.
    words = [None] * len(new_tokens)
    matcher = difflib.SequenceMatcher(
        a=[w["text"] for w in old_words], b=new_tokens,
        autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for k in range(j2 - j1):
                w = old_words[i1 + k]
                words[j1 + k] = {"text": new_tokens[j1 + k],
                                 "fmt": dict(w["fmt"]),
                                 "segments": w.get("segments"),
                                 "changed": False}
        elif tag in ("replace", "insert"):
            ref = old_words[i1] if i1 < len(old_words) else (
                old_words[-1] if old_words else None)
            ref_fmt = dict(ref["fmt"]) if ref else dict(para["fmt"])
            for j in range(j1, j2):
                words[j] = {"text": new_tokens[j],
                            "fmt": dict(ref_fmt), "segments": None,
                            "changed": True}
    if override:
        for w in words:
            keep_bold = w["fmt"].get("bold")
            keep_italic = w["fmt"].get("italic")
            w["fmt"] = dict(fmt)
            w["fmt"]["bold"] = bool(fmt.get("bold")) or bool(keep_bold) \
                if not w["changed"] else bool(fmt.get("bold")) \
                or bool(keep_bold)
            w["fmt"]["italic"] = bool(fmt.get("italic")) \
                or bool(keep_italic)
            w["segments"] = None
    # Caja estirada tirando del puntito de en medio: el nuevo
    # borde manda. Izquierda mueve tambien la sangria del
    # primer renglon; arriba desplaza el parrafo; abajo fija
    # el alto (interlineado) al que se reacomoda.
    top_dy = (box_top - para["bbox"][1]) \
        if box_top is not None else 0.0
    first_baseline = para["lines"][0]["baseline"] + dy + top_dy
    old_last_baseline = para["lines"][-1]["baseline"]
    leading = para["leading"]
    left = para["left"] + dx
    right = para["right"] + dx
    first_x = para["first_x"] + dx
    if box_left is not None:
        shift_x = box_left - para["bbox"][0]
        left += shift_x
        first_x += shift_x
    if box_right is not None:
        right = box_right + dx
    if right - left < 60:
        right = left + 60
    # Contenido siguiente: renglones debajo del parrafo (sin
    # contar pie de pagina pegado al borde inferior)
    all_lines = get_editable_lines(doc, pageno)
    para_ids = {id(l) for l in para["lines"]}
    following = [l for l in all_lines
                 if id(l) not in para_ids
                 and l["baseline"] > old_last_baseline + leading * 0.4
                 and l["bbox"][1] < page.rect.height - 42]
    bottom_limit = page.rect.height - 36
    if para.get("cell"):
        # Parrafo dentro de una celda: NO empuja lo de abajo
        # (desarmaria la tabla); si crece, se reduce su letra
        # para caber en el cuadro o avisa sin tocar nada.
        following = []
        bottom_limit = para["cell"][3] - 2
    footers = [l for l in all_lines
               if l["bbox"][1] >= page.rect.height - 42
               and l["baseline"] > old_last_baseline]
    if footers:
        bottom_limit = min(bottom_limit,
                           min(l["bbox"][1] for l in footers) - 6)
    size0 = para["fmt"]["size"]
    if box_bottom is not None and words and \
            abs(box_bottom - para["bbox"][3]) > 0.6:
        # Alto pedido tirando del puntito de abajo: el
        # interlineado se reparte para llenar ese alto, sin
        # bajar de un interlineado legible ni exagerarlo.
        probe = _wrap_paragraph(words, first_x, left, right,
                                leading, first_baseline, align)
        if len(probe) > 1:
            want = (box_bottom - size0 * 0.3
                    - first_baseline) / (len(probe) - 1)
            leading = min(max(want, size0 * 1.08),
                          size0 * 2.6)
    scale = 1.0
    while True:
        rows = _wrap_paragraph(words, first_x, left, right,
                               leading, first_baseline, align,
                               scale=scale) if words else []
        new_last = (rows[-1]["baseline"] if rows
                    else first_baseline - leading)
        delta = new_last - old_last_baseline if words else \
            -(old_last_baseline - first_baseline + leading)
        if not words:
            delta = -(para["bbox"][3] - para["bbox"][1]
                      + leading * 0.6)
        content_bottom = new_last + size0 * scale * 0.3
        if following:
            content_bottom = max(
                content_bottom,
                max(l["bbox"][3] for l in following) + delta)
        if content_bottom <= bottom_limit or scale <= 0.78:
            break
        scale = round(scale - 0.04, 2)
    if content_bottom > bottom_limit + 0.5:
        return {"error": "El párrafo ya no cabe en esta hoja "
                "aunque se empuje lo demás hacia abajo. "
                "Acorta el texto o déjalo en otra hoja; "
                "no se cambió nada.",
                "delta": delta, "scale": scale}
    # Redactar parrafo + contenido siguiente (solo si se mueve)
    shift = abs(delta) > 0.6
    x0, y0, x1, y1 = para["bbox"]
    page.add_redact_annot(pymupdf.Rect(
        min(x0, left) - 2, y0 - 1.5, max(x1, right) + 2, y1 + 1.5))
    if shift:
        for ln in following:
            lx0, ly0, lx1, ly1 = ln["bbox"]
            page.add_redact_annot(pymupdf.Rect(
                lx0 - 1, ly0 + 0.3, lx1 + 1, ly1 - 0.3))
    page.apply_redactions(
        images=pymupdf.PDF_REDACT_IMAGE_NONE,
        graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
    # Insertar el parrafo nuevo
    for row in rows:
        for w in row["words"]:
            if w.get("segments") and scale == 1.0 and not override:
                sx = w["x"]
                for si, seg in enumerate(w["segments"]):
                    seg_fmt = dict(seg["fmt"])
                    seg_fmt["size"] = seg_fmt["size"] * scale
                    txt = seg["text"] + (
                        " " if si == len(w["segments"]) - 1 else "")
                    _insert_formatted(
                        page, (sx, row["baseline"]), txt, seg_fmt)
                    sx += _word_width(seg["text"], seg_fmt)
            else:
                _insert_formatted(page, (w["x"], row["baseline"]),
                                  w["text"] + " ", w["fmt"])
    # Reinsertar lo siguiente desplazado, palabra por palabra
    # en su x exacta y con su formato (negritas intactas)
    pushed = 0
    if shift:
        for ln in following:
            pushed += 1
            for wi, w in enumerate(ln["words"]):
                # Hueco hasta la siguiente palabra: la letra
                # sustituta se condensa a ese hueco si es mas
                # ancha que la original. Sin esto, lo empujado
                # se redibujaba encimado/amontonado aunque Luis
                # no lo hubiera modificado (preguntas 10 y 11).
                nxt = ln["words"][wi + 1]["x0"] \
                    if wi + 1 < len(ln["words"]) \
                    else ln["bbox"][2] + 2
                slot = max(nxt - w["x0"] - 3.0, 2.0)
                if w.get("segments"):
                    exact = max(w["x1"] - w["x0"], 0.5)
                    for si, seg in enumerate(w["segments"]):
                        txt = seg["text"] + (
                            " " if si == len(w["segments"]) - 1
                            else "")
                        seg_w = max(seg["x1"] - seg["x0"], 0.5)
                        _insert_formatted(
                            page,
                            (seg["x0"], ln["baseline"] + delta),
                            txt, seg["fmt"],
                            fit_width=slot * seg_w / exact)
                else:
                    _insert_formatted(
                        page, (w["x0"], ln["baseline"] + delta),
                        w["text"] + " ", w["fmt"],
                        fit_width=slot)
        # Anotaciones (figuras/notas) debajo tambien se mueven
        try:
            for annot in page.annots() or []:
                r = annot.rect
                if r.y0 > y1:
                    annot.set_rect(pymupdf.Rect(
                        r.x0, r.y0 + delta, r.x1, r.y1 + delta))
                    annot.update()
        except Exception:
            pass
    return {"lines": len(rows), "old_lines": len(para["lines"]),
            "delta": delta, "pushed_lines": pushed,
            "scale": scale, "shrunk": scale < 0.999,
            "align": align}



# ---------- Texto denso tipo poliza/tabla: renglon por renglon ----------
def get_page_lines(doc, pageno):
    """Renglones reales de la hoja con sus segmentos (spans),
    en orden de lectura. Cada renglon: bbox, spans y texto."""
    page=doc[pageno]; lines=[]
    for block in page.get_text("dict")["blocks"]:
        if block.get("type")!=0: continue
        for ln in block["lines"]:
            spans=[sp for sp in ln["spans"] if sp["text"].strip()]
            if spans:
                lines.append({"bbox":tuple(ln["bbox"]),"spans":spans,
                              "text":"".join(sp["text"] for sp in ln["spans"])})
    lines.sort(key=lambda l:(round(l["bbox"][1],1),l["bbox"][0]))
    return lines

def _median(vals):
    vals=sorted(vals); return vals[len(vals)//2] if vals else 0

def is_dense_page(doc, pageno, lines=None):
    """Detecta hoja densa tipo poliza CONTPAQ/tabla: muchos
    renglones cortos y pegados, letra chica, muchos numeros y/o
    varias columnas. En esas hojas editar el bloque completo se
    ve amontonado y pierde columnas; se edita renglon/celda."""
    lines=lines if lines is not None else get_page_lines(doc,pageno)
    if len(lines)<12: return False
    text="".join(l["text"] for l in lines)
    if not text.strip(): return False
    digits=sum(c.isdigit() for c in text)/max(len(text),1)
    sizes=[sp.get("size",11) for l in lines for sp in l["spans"]]
    med_size=_median(sizes)
    baselines=sorted(l["bbox"][3] for l in lines)
    gaps=[b-a for a,b in zip(baselines,baselines[1:]) if 0<b-a<40]
    med_gap=_median(gaps)
    avg_chars=sum(len(l["text"]) for l in lines)/len(lines)
    multi=sum(1 for l in lines if len(l["spans"])>=3)/len(lines)
    score=0
    if len(lines)>=25: score+=2
    elif len(lines)>=15: score+=1
    if med_size<=10.5: score+=2
    if digits>=0.16: score+=2
    elif digits>=0.09: score+=1
    if avg_chars>=55: score+=1
    if multi>=0.25: score+=2
    if med_gap and med_size and med_gap<=med_size*1.9: score+=1
    return score>=6

def find_dense_segment_at(doc, pageno, x, y):
    """Si la hoja es densa, devuelve el segmento/celda del renglon
    clicado (el span bajo el cursor o el mas cercano de ese
    renglon). None si no es densa o no hay texto cerca."""
    lines=get_page_lines(doc,pageno)
    if not is_dense_page(doc,pageno,lines): return None
    # Renglon mas cercano en Y
    best=None; best_d=None
    for ln in lines:
        y0,y1=ln["bbox"][1],ln["bbox"][3]
        d=0 if y0-2<=y<=y1+2 else min(abs(y-y0),abs(y-y1))
        if best_d is None or d<best_d: best,best_d=ln,d
    if best is None or best_d>10: return None
    # Segmento que contiene X o el mas cercano horizontalmente
    seg=None; seg_d=None
    for sp in best["spans"]:
        x0,x1=sp["bbox"][0],sp["bbox"][2]
        d=0 if x0-2<=x<=x1+2 else min(abs(x-x0),abs(x-x1))
        if seg_d is None or d<seg_d: seg,seg_d=sp,d
    if seg is None: return None
    return {"span":seg,"line":best,"dense":True}

def edit_line_segment(doc, pageno, span, new_text, fmt=None, dx=0.0, dy=0.0):
    """Edita SOLO ese segmento/renglon denso en su lugar: redacta
    su caja exacta (recortada medio punto para no tocar vecinos)
    e inserta en su linea base y formato. Los demas renglones y
    columnas no se mueven."""
    page=doc[pageno]; rect=pymupdf.Rect(span["bbox"])
    redact=pymupdf.Rect(rect.x0+0.4,rect.y0+0.4,rect.x1-0.4,rect.y1-0.4)
    if redact.width>1 and redact.height>1:
        page.add_redact_annot(redact)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
    if fmt is None: fmt=detect_span_format(span)
    origin=span.get("origin",(rect.x0,rect.y1))
    _insert_formatted(page,(rect.x0+dx,origin[1]+dy),new_text,fmt,
                      box_width=rect.width)
    return {"bbox":tuple(rect),"baseline":origin[1]+dy}

def move_text(doc, pageno, span, new_text, fmt=None, dx=0.0, dy=0.0):
    """Mueve la caja de texto del span dx/dy puntos (y de paso
    puede cambiar el texto/formato): redacta el original e
    inserta en la nueva posicion."""
    page = doc[pageno]
    rect = pymupdf.Rect(span["bbox"])
    page.add_redact_annot(rect)
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
    if fmt is None:
        fmt = detect_span_format(span)
    origin = span.get("origin", (rect.x0, rect.y1))
    _insert_formatted(page, (rect.x0 + dx, origin[1] + dy), new_text,
                      fmt, box_width=rect.width)


def _subset_fonts_quiet(doc):
    """Recorta las fuentes incrustadas a las letras usadas:
    incrustar la fuente completa de cada familia pesaria
    cientos de KB por letra; recortada son unos KB y se ve
    igual. Si algo falla, se guarda sin recortar."""
    try:
        doc.subset_fonts()
    except Exception:
        pass


def save_pdf(doc, path):
    _subset_fonts_quiet(doc)
    doc.save(path, garbage=3, deflate=True)


# ---------- Operaciones con paginas ----------
def merge_pdfs(paths, out_path):
    out = pymupdf.open()
    for p in paths:
        with pymupdf.open(p) as src:
            out.insert_pdf(src)
    out.save(out_path, garbage=3, deflate=True)
    out.close()


def split_pdf(path, out_dir):
    """Una pagina por archivo. Devuelve la lista de archivos creados."""
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    created = []
    with pymupdf.open(path) as doc:
        for i in range(len(doc)):
            out = pymupdf.open()
            out.insert_pdf(doc, from_page=i, to_page=i)
            name = os.path.join(out_dir, f"{base} pagina {i + 1}.pdf")
            out.save(name, garbage=3, deflate=True)
            out.close()
            created.append(name)
    return created


def rotate_pages(path, out_path, degrees=90):
    with pymupdf.open(path) as doc:
        for page in doc:
            page.set_rotation((page.rotation + degrees) % 360)
        doc.save(out_path, garbage=3, deflate=True)


def compress_pdf(path, out_path):
    with pymupdf.open(path) as doc:
        doc.save(out_path, garbage=4, deflate=True, deflate_images=True,
                 deflate_fonts=True, clean=True)


# ---------- Conversion a Word y Excel ----------
def pdf_to_docx(path, out_path):
    from docx import Document

    document = Document()
    with pymupdf.open(path) as doc:
        for i, page in enumerate(doc):
            if i > 0:
                document.add_page_break()
            for block in page.get_text("blocks"):
                text = block[4].strip()
                if text:
                    document.add_paragraph(text)
    document.save(out_path)


def pdf_to_xlsx(path, out_path):
    """Detecta tablas con PyMuPDF; si una pagina no tiene tablas,
    vuelca sus lineas de texto en la primera columna."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    with pymupdf.open(path) as doc:
        for i, page in enumerate(doc):
            ws = wb.create_sheet(title=f"Pagina {i + 1}"[:31])
            tables = []
            try:
                tables = list(page.find_tables().tables)
            except Exception:
                tables = []
            if tables:
                row = 1
                for table in tables:
                    for cells in table.extract():
                        for col, value in enumerate(cells, start=1):
                            if value is not None:
                                ws.cell(row=row, column=col, value=value)
                        row += 1
                    row += 1
            else:
                for row, line in enumerate(page.get_text().splitlines(), start=1):
                    if line.strip():
                        ws.cell(row=row, column=1, value=line.strip())
    if not wb.sheetnames:
        wb.create_sheet("Pagina 1")
    wb.save(out_path)


# ---------- OCR ----------
# Motor elegido tras comparar opciones abiertas (2026-12):
# RapidOCR (modelos PP-OCR de PaddleOCR en ONNX Runtime) con el
# modelo LATINO, que cubre espanol con acentos y n. Es Apache-2.0,
# corre en CPU sin GPU, se instala con pip (rapidocr + onnxruntime,
# decenas de MB) y no exige programas externos. Alternativas
# descartadas para este programa: PaddleOCR completo (arrastra
# PaddlePaddle, instalacion pesada), EasyOCR y docTR (arrastran
# PyTorch, ~GB), Surya (modelo grande, pesos con licencia
# restringida para uso comercial), Tesseract/OCRmyPDF (exigen
# instalar programas externos y Ghostscript en Windows).
#
# Velocidad (medido 22/12/2026, estado de cuenta denso):
# - El OCR NUNCA corre en el hilo de la ventana: cada hoja se
#   reconoce en hilos en segundo plano y la GUI solo aplica el
#   texto invisible (rapido). Antes cada hoja bloqueaba tkinter
#   varios segundos y Windows marcaba "No responde".
# - Varias hojas en paralelo, un motor por hilo (un motor
#   compartido no gana nada: se serializa por dentro). En una
#   maquina de 4 nucleos: 4 hojas 31 s -> 20 s.
# - DPI 210 en vez de 300: el motor reduce la imagen a 2000 px
#   de lado mayor de todos modos, asi que 300 DPI no leia mejor
#   (mismos caracteres medidos) y solo tardaba mas.
# - Sin clasificador de orientacion (use_cls=False): los estados
#   y facturas van derechos. Si una hoja sale casi vacia se
#   reintenta esa hoja con clasificador, por si venia girada.
import threading as _threading

_OCR_LOCK = _threading.Lock()
_OCR_POOL = []          # motores libres (kind, engine)
_OCR_POOL_CLS = []      # motores con clasificador (respaldo)
OCR_DPI = 210


def ocr_workers():
    """Hojas en paralelo segun nucleos: ni saturar memoria ni
    dejar la compu sin aire. 4 nucleos -> 2, 8+ -> 4."""
    cpu = os.cpu_count() or 2
    return max(1, min(4, cpu // 2))


def ocr_available():
    try:
        import rapidocr  # noqa: F401
        return True
    except Exception:
        pass
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return True
    except Exception:
        return False


def _make_ocr_engine(use_cls=False):
    """Crea un motor OCR nuevo (modelo espanol ya descargado)."""
    intra = max(1, (os.cpu_count() or 2) // max(1, ocr_workers()))
    try:
        from rapidocr import RapidOCR
        import numpy as _np
        base = {"Global.use_cls": use_cls,
                "Global.log_level": "warning",
                "EngineConfig.onnxruntime.intra_op_num_threads": intra}
        # Espanol ("es") en PP-OCRv6: acentos y ene incluidos.
        # Se prueba creando el motor Y forzando la carga del
        # modelo de reconocimiento, porque el error de idioma
        # no apoyado sale hasta la primera pagina.
        for params in ({**base, "Rec.lang_type": "es"}, base, None):
            try:
                engine = RapidOCR(params=params) if params \
                    else RapidOCR()
                engine(_np.full((60, 300, 3), 255, dtype=_np.uint8))
                return ("nuevo", engine)
            except Exception:
                continue
        raise RuntimeError("RapidOCR no pudo iniciar")
    except Exception:
        from rapidocr_onnxruntime import RapidOCR as RapidOCRViejo
        return ("viejo", RapidOCRViejo())


def ocr_engine_checkout(use_cls=False):
    """Saca un motor del pool (crea uno si no hay libre).
    Cada hilo usa el suyo: compartir uno no acelera."""
    pool = _OCR_POOL_CLS if use_cls else _OCR_POOL
    with _OCR_LOCK:
        if pool:
            return pool.pop()
    return _make_ocr_engine(use_cls=use_cls)


def ocr_engine_checkin(engine_pair, use_cls=False):
    pool = _OCR_POOL_CLS if use_cls else _OCR_POOL
    with _OCR_LOCK:
        if len(pool) < 6:
            pool.append(engine_pair)


def _ocr_engine():
    """Compatibilidad: un motor del pool principal."""
    pair = ocr_engine_checkout()
    ocr_engine_checkin(pair)
    return pair


def _preprocess_for_ocr(img):
    """Mejora escaneos flojos antes de reconocer: grises,
    contraste automatico y enfoque. No cambia coordenadas."""
    from PIL import ImageFilter, ImageOps
    gray = ImageOps.autocontrast(img.convert("L"), cutoff=1)
    gray = gray.filter(ImageFilter.UnsharpMask(radius=2, percent=120,
                                               threshold=2))
    return gray.convert("RGB")


def _ocr_image(engine_kind, engine, img):
    """Devuelve [(box, texto, score)] con cualquier version."""
    import numpy as np
    arr = np.asarray(img)
    if engine_kind == "nuevo":
        result = engine(arr)
        boxes = getattr(result, "boxes", None)
        txts = getattr(result, "txts", None)
        scores = getattr(result, "scores", None)
        if not txts:
            return []
        out = []
        for i, text in enumerate(txts):
            box = boxes[i] if boxes is not None else None
            score = scores[i] if scores is not None else 1.0
            out.append((box, text, score))
        return out
    result, _ = engine(arr)
    return [(box, text, score) for box, text, score in (result or [])]


def ocr_recognize_page(doc, pageno, dpi=OCR_DPI):
    """Renderiza y reconoce UNA hoja SIN tocar el documento.
    Seguro para correr en hilo en segundo plano si `doc` es una
    copia propia de ese hilo. Devuelve (lineas, zoom) donde
    lineas = [(box_en_pixeles, texto)]."""
    from PIL import Image
    page = doc[pageno]
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img = _preprocess_for_ocr(img)
    pair = ocr_engine_checkout()
    try:
        found = _ocr_image(pair[0], pair[1], img)
    finally:
        ocr_engine_checkin(pair)
    lines = [(box, str(text)) for box, text, _s in found
             if text and str(text).strip()]
    if sum(len(t) for _b, t in lines) < 20:
        # Casi nada: quiza la hoja viene girada (sin clasificador
        # no se lee). Reintenta solo esta hoja con clasificador.
        pair = ocr_engine_checkout(use_cls=True)
        try:
            found = _ocr_image(pair[0], pair[1], img)
        finally:
            ocr_engine_checkin(pair, use_cls=True)
        retry = [(box, str(text)) for box, text, _s in found
                 if text and str(text).strip()]
        if sum(len(t) for _b, t in retry) > \
                sum(len(t) for _b, t in lines):
            lines = retry
    return lines, zoom


def ocr_apply_lines(doc, pageno, lines, zoom):
    """Agrega la capa de texto invisible (buscable) a la hoja.
    Rapido: se llama desde el hilo de la ventana."""
    page = doc[pageno]
    texts = []
    for box, text in lines:
        texts.append(text)
        if box is not None:
            xs = [float(pt[0]) for pt in box]
            ys = [float(pt[1]) for pt in box]
            x0, y1 = min(xs) / zoom, max(ys) / zoom
            height = (max(ys) - min(ys)) / zoom
            page.insert_text(
                pymupdf.Point(x0, y1), text,
                fontsize=max(height * 0.9, 6),
                fontname="helv", render_mode=3)
    return "\n".join(texts)


def ocr_page(doc, pageno, dpi=OCR_DPI):
    """Reconoce una hoja y le agrega la capa de texto invisible
    (buscable) en el mismo documento. Devuelve el texto."""
    lines, zoom = ocr_recognize_page(doc, pageno, dpi=dpi)
    return ocr_apply_lines(doc, pageno, lines, zoom)


def page_has_text(doc, pageno):
    # Texto real suficiente; un sello suelto no cuenta.
    return len(doc[pageno].get_text().strip()) >= 25


def ocr_pdf(path, out_searchable=None, out_txt=None, dpi=OCR_DPI,
            progress=None):
    """Reconoce el texto de un PDF escaneado en paralelo
    (compatibilidad: genera PDF buscable y/o .txt).
    progress(pagina, total)."""
    from concurrent.futures import ThreadPoolExecutor
    with pymupdf.open(path) as doc:
        total = len(doc)
        data = doc.tobytes()

        def work(i):
            with pymupdf.open(stream=data, filetype="pdf") as copy:
                return i, ocr_recognize_page(copy, i, dpi=dpi)

        results = {}
        with ThreadPoolExecutor(max_workers=ocr_workers()) as ex:
            for i, (lines, zoom) in ex.map(work, range(total)):
                results[i] = ocr_apply_lines(doc, i, lines, zoom)
                if progress:
                    progress(i + 1, total)
        if out_searchable:
            doc.save(out_searchable, garbage=3, deflate=True)
    full = "\n\n".join(results[i] for i in range(total))
    if out_txt:
        with open(out_txt, "w", encoding="utf-8") as fh:
            fh.write(full)
    return full


# ---------- Herramientas de la cinta (ribbon) ----------
def words_in_rect(doc, pageno, rect):
    """Palabras (x0,y0,x1,y1,palabra,...) que caen dentro del rect."""
    page = doc[pageno]
    r = pymupdf.Rect(rect)
    out = []
    for w in page.get_text("words"):
        wr = pymupdf.Rect(w[:4])
        center = pymupdf.Point((wr.x0 + wr.x1) / 2, (wr.y0 + wr.y1) / 2)
        if center in r:
            out.append(w)
    return out


def _words_to_text(words):
    """Une palabras en orden de lectura: espacio entre palabras,
    salto de linea entre renglones, linea en blanco entre
    bloques/parrafos."""
    parts = []
    prev = None
    for w in words:
        if prev is not None:
            if w[5] != prev[5]:
                # Bloque nuevo pero renglon pegado al anterior
                # (pasa en PDFs de CONTPAQ): un solo salto.
                gap = w[1] - prev[3]
                height = max(prev[3] - prev[1], 1)
                parts.append("\n" if gap < 1.2 * height
                             else "\n\n")
            elif w[6] != prev[6]:
                parts.append("\n")
            else:
                parts.append(" ")
        parts.append(w[4])
        prev = w
    return "".join(parts)


def text_in_rect(doc, pageno, rect):
    """Texto contenido en el rectangulo (para copiar seleccion),
    en orden de lectura y con saltos de linea por renglon."""
    return _words_to_text(words_in_rect(doc, pageno, rect))


def page_words(doc, pageno):
    """Palabras de la hoja en orden de lectura:
    (x0, y0, x1, y1, palabra, bloque, renglon, num_palabra)."""
    return list(doc[pageno].get_text("words"))


def _word_index_at(words, x, y):
    """Indice de la palabra bajo el punto, o la mas cercana."""
    best, best_d = None, None
    for i, w in enumerate(words):
        if w[0] <= x <= w[2] and w[1] <= y <= w[3]:
            return i
        cx, cy = (w[0] + w[2]) / 2, (w[1] + w[3]) / 2
        # Peso vertical alto: quedarse en el renglon correcto
        d = abs(cx - x) + 4 * abs(cy - y)
        if best_d is None or d < best_d:
            best, best_d = i, d
    return best


def select_words_between(doc, pageno, p0, p1, words=None):
    """Seleccion de texto como en un lector PDF: desde la
    palabra donde empieza el arrastre hasta la palabra donde
    va el cursor, palabra por palabra y renglon por renglon
    siguiendo el texto real (no un rectangulo vacio).

    Devuelve dict con text (orden de lectura, saltos de linea),
    rects (un rect por palabra, coords PDF), start/end (indices)
    y words. Si la hoja no tiene texto, text vacio."""
    if words is None:
        words = page_words(doc, pageno)
    if not words:
        return {"text": "", "rects": [], "start": None,
                "end": None, "words": []}
    i0 = _word_index_at(words, p0[0], p0[1])
    i1 = _word_index_at(words, p1[0], p1[1])
    start, end = min(i0, i1), max(i0, i1)
    chosen = words[start:end + 1]
    return {"text": _words_to_text(chosen),
            "rects": [tuple(w[:4]) for w in chosen],
            "start": start, "end": end, "words": chosen}


def _quads_in_rect(doc, pageno, rect):
    return [pymupdf.Rect(w[:4]).quad
            for w in words_in_rect(doc, pageno, rect)]


def highlight_text(doc, pageno, rect):
    """Resaltado amarillo sobre el texto del rectangulo.
    Devuelve cuantas palabras se resaltaron."""
    quads = _quads_in_rect(doc, pageno, rect)
    if not quads:
        return 0
    page = doc[pageno]
    annot = page.add_highlight_annot(quads)
    annot.set_colors(stroke=(1, 0.85, 0))
    annot.set_opacity(0.45)
    annot.update()
    return len(quads)


def underline_text(doc, pageno, rect):
    """Subrayado sobre el texto del rectangulo."""
    quads = _quads_in_rect(doc, pageno, rect)
    if not quads:
        return 0
    page = doc[pageno]
    annot = page.add_underline_annot(quads)
    annot.set_colors(stroke=(0.85, 0.1, 0.1))
    annot.update()
    return len(quads)


def add_note(doc, pageno, point, text):
    """Nota adhesiva (sticky note) en el punto dado."""
    page = doc[pageno]
    annot = page.add_text_annot(pymupdf.Point(point), text)
    annot.set_info(title="CI GROUP PDF Editor", content=text)
    annot.update()
    return annot


def add_text_at(doc, pageno, point, text, fontsize=12,
                color=(0, 0, 0), bold=False, fmt=None):
    """Maquina de escribir: texto nuevo en el punto dado (linea
    base). Con fmt usa el formato completo de la barra; sin fmt,
    Arial/Helvetica del tamano y color pedidos."""
    if fmt is None:
        fmt = {"family": DEFAULT_FAMILY, "size": fontsize,
               "bold": bold, "italic": False, "underline": False,
               "color": color, "align": "left"}
    _insert_formatted(doc[pageno], point, text, fmt)

# ---------- Caja de texto movible (Añadir texto) ----------
# El texto añadido se guarda como anotacion FreeText, no plano:
# asi queda como objeto seleccionable que se puede arrastrar a
# otro lugar, re-editar con doble clic y borrar con Supr, y se
# ve igual en cualquier lector. El formato viaja en el asunto
# de la anotacion (JSON) para re-editar con su mismo formato.
TEXTBOX_TITLE = "CI GROUP caja de texto"


def _textbox_rect(point, text, fmt):
    size = float(fmt.get("size", 12) or 12)
    width = _measure_text(text, fmt) + 12
    x, y = point
    align = fmt.get("align", "left")
    if align == "center":
        x -= width / 2
    elif align == "right":
        x -= width
    return pymupdf.Rect(x, y, x + max(width, 30), y + size * 1.45)


def _wrap_box_lines(text, fmt, width_pt):
    """Parte el texto en renglones del ancho de la caja. Con
    alineacion justificada rellena con espacios calculados
    entre palabras (FreeText no justifica solo, pero si
    conserva los espacios), menos en el ultimo renglon."""
    size = float(fmt.get("size", 12) or 12)
    avail = max(width_pt - 8, 30)
    space_w = max(_word_width(" ", fmt), 0.5)
    rows = []
    for chunk in (text or "").split("\n"):
        words = chunk.split()
        if not words:
            rows.append([])
            continue
        cur, cur_w = [], 0.0
        for w in words:
            ww = _word_width(w, fmt)
            add = ww if not cur else cur_w + space_w + ww
            if cur and add > avail:
                rows.append(cur)
                cur, cur_w, add = [], 0.0, ww
            cur.append(w)
            cur_w = add
        if cur:
            rows.append(cur)
    lines = []
    for ri, row in enumerate(rows):
        if fmt.get("align") == "justify" and ri < len(rows) - 1 \
                and len(row) > 1:
            text_w = sum(_word_width(w, fmt) for w in row)
            extra = int((avail - text_w) / space_w)
            gaps = len(row) - 1
            if extra > gaps:
                per, rem = divmod(extra, gaps)
                line = row[0]
                for i, w in enumerate(row[1:]):
                    n = per + (1 if i < rem else 0)
                    line += " " + "\u00a0" * max(n - 1, 0) + w
                lines.append(line)
                continue
        lines.append(" ".join(row))
    return lines


def add_text_box(doc, pageno, point, text, fmt=None, width_pt=None,
                 height_pt=None, fit_to_text=False):
    """Crea la caja de texto movible con esquina superior
    izquierda en `point`, fondo TRANSPARENTE siempre (sin
    relleno, solo el texto). Devuelve (xref, rect)."""
    import json
    if fmt is None:
        fmt = {"family": DEFAULT_FAMILY, "size": 12, "bold": False,
               "italic": False, "underline": False,
               "color": (0, 0, 0), "align": "left"}
    size = float(fmt.get("size", 12) or 12)
    if width_pt:
        # Caja corta de un renglon (ej. "12"): el ancho se
        # ajusta al texto, sin mover su esquina izquierda.
        # Antes la caja nacia de 340 pt con el texto pegado a
        # la izquierda: al arrastrarla dentro de un rectangulo
        # el texto nunca quedaba donde se veia la caja.
        if fit_to_text and "\n" not in text and \
                fmt.get("align", "left") in (
                "left", "justify"):
            text_w = _measure_text(text, fmt) + 12
            if text_w < width_pt:
                width_pt = max(text_w, 30)
        lines = _wrap_box_lines(text, fmt, width_pt)
        # Alto pedido al tirar de una esquina, pero nunca menos
        # del que necesitan los renglones: que no desaparezca
        # texto por achicar la caja.
        height = max(max(len(lines), 1) * size * 1.38 + 8,
                     float(height_pt or 0))
        rect = pymupdf.Rect(point[0], point[1],
                            point[0] + width_pt, point[1] + height)
        display = "\n".join(lines)
    else:
        rect = _textbox_rect(point, text, fmt)
        display = text
    family = canonical_family(fmt.get("family", DEFAULT_FAMILY))
    fmt = {**fmt, "family": family}
    info = resolve_font(family, fmt.get("bold"), fmt.get("italic"))
    code = info["code"]
    if info["file"]:
        # Incrustar el archivo real y referenciarlo en la caja:
        # la anotacion se ve con esa letra en cualquier lector.
        # (Si la familia no trae negrita/cursiva propia, la caja
        # conserva la familia; la simulacion de estilo aplica al
        # texto plano editado, la anotacion no la soporta.)
        try:
            ref = _font_ref(family, fmt.get("bold"),
                            fmt.get("italic"))
            doc[pageno].insert_font(fontname=ref,
                                    fontfile=info["file"])
            code = ref
        except Exception:
            code = info["code"]
    align_code = {"left": 0, "center": 1, "right": 2}.get(
        fmt.get("align", "left"), 0)
    annot = doc[pageno].add_freetext_annot(
        rect, display, fontsize=size, fontname=code,
        text_color=tuple(fmt.get("color", (0, 0, 0))),
        fill_color=None, border_color=None, align=align_code)
    saved_fmt = {**fmt, "color": list(fmt.get("color", (0, 0, 0)))}
    if width_pt:
        saved_fmt["_width"] = width_pt
    # El texto ORIGINAL va en el asunto: si va en "content",
    # MuPDF regenera la apariencia desde ahi al mover la caja
    # y se pierde el justificado con espacios calculados.
    saved_fmt["_text"] = text
    annot.set_info(title=TEXTBOX_TITLE, content=display,
                   subject=json.dumps(saved_fmt))
    annot.update()
    return annot.xref, tuple(rect)


def list_text_boxes(doc, pageno):
    """Cajas de texto movibles de la hoja: xref, rect, texto, fmt."""
    import json
    out = []
    for annot in doc[pageno].annots() or []:
        if annot.type[1] != "FreeText":
            continue
        info = annot.info or {}
        if info.get("title") != TEXTBOX_TITLE:
            continue
        try:
            fmt = json.loads(info.get("subject") or "{}")
            fmt["color"] = tuple(fmt.get("color", (0, 0, 0)))
        except Exception:
            fmt = {"family": DEFAULT_FAMILY, "size": 12,
                   "bold": False, "italic": False,
                   "underline": False, "color": (0, 0, 0),
                   "align": "left"}
        text = fmt.pop("_text", None)
        if text is None:
            text = " ".join(
                info.get("content", "").replace("\u00a0", " ")
                .split())
        out.append({"xref": annot.xref, "rect": tuple(annot.rect),
                    "text": text, "fmt": fmt})
    return out


def find_text_box_at(doc, pageno, x, y, tol=4):
    """La caja de texto bajo el punto (la de encima si hay varias)."""
    hit = None
    for box in list_text_boxes(doc, pageno):
        x0, y0, x1, y1 = box["rect"]
        if x0 - tol <= x <= x1 + tol and y0 - tol <= y <= y1 + tol:
            hit = box
    return hit


def _annot_by_xref(doc, pageno, xref):
    # Ojo: hay que conservar la pagina viva, la anotacion la
    # referencia debil y truena si la pagina se libera.
    page = doc[pageno]
    for annot in page.annots() or []:
        if annot.xref == xref:
            annot._page_ref = page
            return annot
    return None


def move_text_box(doc, pageno, xref, dx, dy):
    """Mueve la caja dx, dy puntos. Devuelve el rect nuevo."""
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return None
    r = annot.rect
    return move_text_box_to(
        doc, pageno, xref,
        (r.x0 + dx, r.y0 + dy, r.x1 + dx, r.y1 + dy))


def move_text_box_to(doc, pageno, xref, rect):
    """Deja la caja EXACTAMENTE en `rect` (puntos PDF, sin
    redondear ni ajustar a ninguna rejilla): lo que se ve al
    arrastrar es lo que queda al soltar."""
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return None
    annot.set_rect(pymupdf.Rect(rect))
    annot.update()
    return tuple(annot.rect)


def resize_text_box(doc, pageno, xref, new_rect, scale_font=False):
    """Cambia el tamano de la caja tirando de una esquina/lado:
    el texto se reacomoda al nuevo ancho (justificado incluido).
    Con scale_font, el tamano de letra escala con el ancho.
    Devuelve (xref_nuevo, rect, fmt) o None."""
    box = None
    for b in list_text_boxes(doc, pageno):
        if b["xref"] == xref:
            box = b
            break
    if box is None:
        return None
    fmt = dict(box["fmt"])
    old_w = max(box["rect"][2] - box["rect"][0], 1.0)
    new_w = max(new_rect[2] - new_rect[0], 40.0)
    new_h = max(new_rect[3] - new_rect[1], 18.0)
    if scale_font:
        size = float(fmt.get("size", 12) or 12) * new_w / old_w
        fmt["size"] = round(min(max(size, 6.0), 72.0), 1)
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return None
    doc[pageno].delete_annot(annot)
    new_xref, rect = add_text_box(
        doc, pageno, (new_rect[0], new_rect[1]), box["text"],
        fmt=fmt, width_pt=new_w, height_pt=new_h)
    return new_xref, rect, fmt


def delete_text_box(doc, pageno, xref):
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return False
    doc[pageno].delete_annot(annot)
    return True


def update_text_box(doc, pageno, xref, text, fmt, point=None,
                    height_pt=None):
    """Re-edita contenido/formato conservando el lugar, o en
    el `point`/alto nuevos si Luis alargo la caja tirando del
    puntito de en medio mientras editaba.
    Devuelve (xref_nuevo, rect)."""
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return None
    if point is None:
        point = (annot.rect.x0, annot.rect.y0)
    width_pt = fmt.get("_width") or annot.rect.width
    if height_pt is None:
        height_pt = annot.rect.height
    doc[pageno].delete_annot(annot)
    return add_text_box(doc, pageno, point, text, fmt=fmt,
                        width_pt=width_pt, height_pt=height_pt)


def add_stamp(doc, pageno, point, text):
    """Sello de texto con recuadro, esquina superior izquierda
    en el punto dado. Devuelve el rectangulo usado."""
    page = doc[pageno]
    fontsize = 16
    width = pymupdf.get_text_length(text, fontname="hebo",
                                    fontsize=fontsize) + 24
    height = fontsize + 16
    rect = pymupdf.Rect(point[0], point[1],
                        point[0] + width, point[1] + height)
    shape = page.new_shape()
    shape.draw_rect(rect)
    shape.finish(color=(0.1, 0.45, 0.2), width=2.5)
    shape.commit()
    page.insert_textbox(rect, text, fontsize=fontsize, fontname="hebo",
                        color=(0.1, 0.45, 0.2), align=1)
    return rect


def add_link(doc, pageno, rect, url):
    """Enlace clicable sobre el rectangulo."""
    page = doc[pageno]
    page.insert_link({"kind": pymupdf.LINK_URI,
                      "from": pymupdf.Rect(rect), "uri": url})
    # Recuadro tenue para que se vea donde quedo el enlace
    shape = page.new_shape()
    shape.draw_rect(pymupdf.Rect(rect))
    shape.finish(color=(0.1, 0.35, 0.85), width=1)
    shape.commit()


def insert_image_at(doc, pageno, point, image_path, width_pt=200):
    """Inserta una imagen (PNG/JPG, firma transparente incluida)
    con su esquina superior izquierda en el punto dado.
    El alto se calcula proporcional. Devuelve el rectangulo."""
    from PIL import Image

    with Image.open(image_path) as im:
        iw, ih = im.size
    height_pt = width_pt * ih / iw if iw else width_pt
    rect = pymupdf.Rect(point[0], point[1],
                        point[0] + width_pt, point[1] + height_pt)
    doc[pageno].insert_image(rect, filename=image_path,
                             keep_proportion=True, overlay=True)
    return rect


def save_pdf_password(doc, path, password):
    """Guarda una copia protegida con contrasena (AES-256).
    Se necesita la contrasena para abrirla."""
    _subset_fonts_quiet(doc)
    doc.save(path, garbage=3, deflate=True,
             encryption=pymupdf.PDF_ENCRYPT_AES_256,
             owner_pw=password, user_pw=password,
             permissions=pymupdf.PDF_PERM_PRINT
             | pymupdf.PDF_PERM_COPY)


# ---------- Organizar paginas del documento abierto ----------
def insert_pdf_pages(doc, src_path, at_index):
    """Inserta todas las hojas de otro PDF en at_index (0 = al
    principio, len(doc) = al final). Devuelve cuantas hojas entraron."""
    at_index = min(max(int(at_index), 0), len(doc))
    with pymupdf.open(src_path) as src:
        count = len(src)
        doc.insert_pdf(src, start_at=at_index)
    return count


def append_pdf(doc, src_path):
    """Pega otro PDF completo al final. Devuelve hojas agregadas."""
    return insert_pdf_pages(doc, src_path, len(doc))


def insert_blank_page(doc, at_index, width=612, height=792):
    """Hoja en blanco en at_index. Devuelve el indice donde quedo."""
    at_index = min(max(int(at_index), 0), len(doc))
    doc.new_page(pno=at_index, width=width, height=height)
    return at_index


def delete_page(doc, pageno):
    doc.delete_page(pageno)


def extract_page(doc, pageno, out_path):
    """Guarda una sola hoja como PDF nuevo."""
    out = pymupdf.open()
    out.insert_pdf(doc, from_page=pageno, to_page=pageno)
    out.save(out_path, garbage=3, deflate=True)
    out.close()


def move_page(doc, from_index, to_index):
    """Reordena: la hoja from_index queda en la posicion to_index
    (indices 0-based, posicion final)."""
    n = len(doc)
    from_index = min(max(int(from_index), 0), n - 1)
    to_index = min(max(int(to_index), 0), n - 1)
    if from_index != to_index:
        doc.move_page(from_index, to_index)
    return to_index


def rotate_page(doc, pageno, degrees=90):
    page = doc[pageno]
    page.set_rotation((page.rotation + degrees) % 360)


def copy_page_bytes(doc, pageno):
    """Copia UNA hoja como PDF de 1 pagina en bytes.

    Usa insert_pdf (copia vectorial de la pagina, no una imagen):
    conserva tamano, texto buscable, dibujos y anotaciones
    (figuras, notas, resaltados). Es el portapapeles interno
    de hoja del programa."""
    pageno = min(max(int(pageno), 0), len(doc) - 1)
    out = pymupdf.open()
    try:
        out.insert_pdf(doc, from_page=pageno, to_page=pageno)
        return out.tobytes(garbage=3, deflate=True)
    finally:
        out.close()


def paste_page_bytes(doc, data, at_index):
    """Pega una hoja copiada (bytes de copy_page_bytes) en doc,
    en la posicion at_index (0 = al principio, len = al final).
    Devuelve el indice donde quedo la hoja pegada."""
    at_index = min(max(int(at_index), 0), len(doc))
    src = pymupdf.open(stream=data, filetype="pdf")
    try:
        doc.insert_pdf(src, start_at=at_index)
    finally:
        src.close()
    return at_index


def copy_page_to_doc(dst_doc, src_doc, pageno, at_index=None):
    """Copia la hoja pageno de src_doc al final (o en at_index)
    de dst_doc. Devuelve el indice donde quedo en el destino."""
    if at_index is None:
        at_index = len(dst_doc)
    return paste_page_bytes(dst_doc, copy_page_bytes(src_doc, pageno),
                            at_index)


def new_doc_from_page(doc, pageno):
    """Documento nuevo (en memoria) con solo esa hoja copiada."""
    return pymupdf.open(stream=copy_page_bytes(doc, pageno),
                        filetype="pdf")


def page_image(doc, pageno, dpi=200):
    """Imagen PIL de la hoja completa (para copiar como imagen
    al portapapeles de Windows y pegarla en Word)."""
    from PIL import Image

    page = doc[pageno]
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom),
                          alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height),
                           pix.samples)


# ---------- Figuras tipo Word (anotaciones) ----------
# Las figuras se guardan como ANOTACIONES del PDF (Square, Circle,
# Line y Polygon), no como dibujo plano: asi se pueden seleccionar,
# mover y borrar despues, y entran en Deshacer/Rehacer. Se ven en
# cualquier lector de PDF. Cada figura lleva en su contenido la
# marca "CI GROUP figura:<tipo>" para reconocerla.
import math as _math

SHAPE_KINDS = ("rectangulo", "redondeado", "circulo", "linea",
               "flecha", "triangulo", "rombo", "estrella")
SHAPE_ANNOT_TYPES = {"Square", "Circle", "Line", "Polygon"}
_SHAPE_TAG = "CI GROUP figura:"


def _norm_rect(p0, p1):
    return pymupdf.Rect(min(p0[0], p1[0]), min(p0[1], p1[1]),
                        max(p0[0], p1[0]), max(p0[1], p1[1]))


def shape_points(kind, rect):
    """Vertices (x, y) de las figuras poligonales dentro de rect.
    rect: (x0, y0, x1, y1) ya normalizado."""
    x0, y0, x1, y1 = rect
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    w, h = x1 - x0, y1 - y0
    if kind == "triangulo":
        return [(cx, y0), (x1, y1), (x0, y1)]
    if kind == "rombo":
        return [(cx, y0), (x1, cy), (cx, y1), (x0, cy)]
    if kind == "estrella":
        pts = []
        for i in range(10):
            ang = -_math.pi / 2 + i * _math.pi / 5
            rx = (w / 2.0) if i % 2 == 0 else (w / 2.0) * 0.45
            ry = (h / 2.0) if i % 2 == 0 else (h / 2.0) * 0.45
            pts.append((cx + rx * _math.cos(ang),
                        cy + ry * _math.sin(ang)))
        return pts
    if kind == "redondeado":
        r = min(w, h) * 0.22
        pts = []
        corners = ((x1 - r, y0 + r, -90), (x1 - r, y1 - r, 0),
                   (x0 + r, y1 - r, 90), (x0 + r, y0 + r, 180))
        for ccx, ccy, start in corners:
            for step in range(7):
                ang = _math.radians(start + step * 15)
                pts.append((ccx + r * _math.cos(ang),
                            ccy + r * _math.sin(ang)))
        return pts
    return [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]


def _style_shape_annot(annot, kind, stroke, fill, width):
    if fill is not None:
        annot.set_colors(stroke=tuple(stroke), fill=tuple(fill))
    else:
        annot.set_colors(stroke=tuple(stroke))
    annot.set_border(width=float(width))
    annot.set_info(title="CI GROUP PDF Editor",
                   content=_SHAPE_TAG + kind)
    annot.update()


def add_shape(doc, pageno, kind, p0, p1, stroke=(0.0, 0.0, 0.0),
              fill=None, width=2.0):
    """Dibuja una figura arrastrando de p0 a p1 (puntos PDF).
    stroke/fill: RGB 0-1; fill=None significa sin relleno.
    Devuelve el xref de la anotacion creada."""
    page = doc[pageno]
    rect = _norm_rect(p0, p1)
    if kind == "rectangulo":
        annot = page.add_rect_annot(rect)
    elif kind == "circulo":
        annot = page.add_circle_annot(rect)
    elif kind in ("linea", "flecha"):
        annot = page.add_line_annot(pymupdf.Point(p0),
                                    pymupdf.Point(p1))
        if kind == "flecha":
            annot.set_line_ends(pymupdf.PDF_ANNOT_LE_NONE,
                                pymupdf.PDF_ANNOT_LE_CLOSED_ARROW)
            if fill is None:
                fill = stroke  # punta de flecha rellena del borde
    elif kind in ("redondeado", "triangulo", "rombo", "estrella"):
        pts = [pymupdf.Point(x, y) for x, y in
               shape_points(kind, (rect.x0, rect.y0, rect.x1, rect.y1))]
        annot = page.add_polygon_annot(pts)
    else:
        raise ValueError(f"Figura no conocida: {kind}")
    _style_shape_annot(annot, kind, stroke, fill, width)
    return annot.xref


def _shape_dict(annot):
    content = (annot.info or {}).get("content", "") or ""
    kind = content[len(_SHAPE_TAG):] if content.startswith(
        _SHAPE_TAG) else None
    colors = annot.colors or {}
    fill = colors.get("fill") or None
    try:
        rect = annot.rect
    except Exception:
        rect = annot.bounds
    return {"xref": annot.xref, "kind": kind,
            "type": annot.type[1],
            "rect": (rect.x0, rect.y0, rect.x1, rect.y1),
            "stroke": tuple(colors.get("stroke") or (0, 0, 0)),
            "fill": tuple(fill) if fill else None,
            "width": float((annot.border or {}).get("width") or 1),
            "vertices": [tuple(v) for v in (annot.vertices or [])],
            "line_ends": tuple(annot.line_ends or (0, 0))}


def list_shapes(doc, pageno):
    """Figuras (anotaciones Square/Circle/Line/Polygon) de la hoja."""
    out = []
    for annot in doc[pageno].annots() or []:
        if annot.type[1] in SHAPE_ANNOT_TYPES:
            out.append(_shape_dict(annot))
    return out


def _dist_to_segment(px, py, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    if dx == 0 and dy == 0:
        return _math.hypot(px - ax, py - ay)
    t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy)
                     / (dx * dx + dy * dy)))
    return _math.hypot(px - (ax + t * dx), py - (ay + t * dy))


def find_shape_at(doc, pageno, x, y, tol=6.0):
    """Figura bajo el punto (la de mas arriba si hay varias)."""
    found = None
    for shape in list_shapes(doc, pageno):
        x0, y0, x1, y1 = shape["rect"]
        if shape["type"] == "Line" and len(shape["vertices"]) >= 2:
            (ax, ay), (bx, by) = shape["vertices"][:2]
            hit = _dist_to_segment(x, y, ax, ay, bx, by) <= tol
        else:
            hit = (x0 - tol <= x <= x1 + tol
                   and y0 - tol <= y <= y1 + tol)
        if hit:
            found = shape
    return found


def _load_shape(doc, pageno, xref):
    page = doc[pageno]
    for annot in page.annots() or []:
        if annot.xref == xref and annot.type[1] in SHAPE_ANNOT_TYPES:
            return page, annot
    return page, None


def move_shape(doc, pageno, xref, dx, dy):
    """Mueve la figura dx, dy puntos. Devuelve el xref (puede ser
    nuevo en lineas/poligonos, que se recrean desplazados)."""
    page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return None
    info = _shape_dict(annot)
    if info["type"] in ("Square", "Circle"):
        r = annot.rect
        annot.set_rect(pymupdf.Rect(r.x0 + dx, r.y0 + dy,
                                    r.x1 + dx, r.y1 + dy))
        annot.update()
        return annot.xref
    # Line / Polygon: no admiten set_rect; se recrean desplazadas
    kind = info["kind"] or ("flecha" if info["line_ends"][1]
                             else "linea")
    verts = [(vx + dx, vy + dy) for vx, vy in info["vertices"]]
    page.delete_annot(annot)
    if info["type"] == "Line":
        new = page.add_line_annot(pymupdf.Point(verts[0]),
                                  pymupdf.Point(verts[1]))
        if info["line_ends"][1]:
            new.set_line_ends(pymupdf.PDF_ANNOT_LE_NONE,
                              pymupdf.PDF_ANNOT_LE_CLOSED_ARROW)
    else:
        new = page.add_polygon_annot(
            [pymupdf.Point(vx, vy) for vx, vy in verts])
    _style_shape_annot(new, kind, info["stroke"], info["fill"],
                       info["width"])
    return new.xref


def move_shape_to(doc, pageno, xref, rect):
    """Deja la figura EXACTAMENTE en `rect` (sin redondear).
    En lineas/poligonos desplaza los vertices por la diferencia
    exacta entre el rect destino y el actual."""
    page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return None
    r = annot.rect
    return move_shape(doc, pageno, xref,
                      rect[0] - r.x0, rect[1] - r.y0)


def resize_shape(doc, pageno, xref, new_rect):
    """Hace la figura mas grande/chica al rectangulo nuevo
    (tirar de una esquina o lado). Conserva tipo, borde,
    relleno y grosor. Devuelve el xref (puede ser nuevo en
    lineas/poligonos, que se recrean escalados)."""
    page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return None
    info = _shape_dict(annot)
    nx0, ny0, nx1, ny1 = new_rect
    if info["type"] in ("Square", "Circle"):
        annot.set_rect(pymupdf.Rect(nx0, ny0, nx1, ny1))
        annot.update()
        return annot.xref
    ox0, oy0, ox1, oy1 = info["rect"]
    ow = max(ox1 - ox0, 0.01)
    oh = max(oy1 - oy0, 0.01)

    def map_pt(vx, vy):
        return (nx0 + (vx - ox0) / ow * (nx1 - nx0),
                ny0 + (vy - oy0) / oh * (ny1 - ny0))

    kind = info["kind"] or ("flecha" if info["line_ends"][1]
                             else "linea")
    page.delete_annot(annot)
    if info["type"] == "Line":
        verts = [map_pt(vx, vy) for vx, vy in info["vertices"][:2]]
        new = page.add_line_annot(pymupdf.Point(verts[0]),
                                  pymupdf.Point(verts[1]))
        if info["line_ends"][1]:
            new.set_line_ends(pymupdf.PDF_ANNOT_LE_NONE,
                              pymupdf.PDF_ANNOT_LE_CLOSED_ARROW)
    elif kind in ("redondeado", "triangulo", "rombo", "estrella"):
        pts = [pymupdf.Point(x, y) for x, y in
               shape_points(kind, (nx0, ny0, nx1, ny1))]
        new = page.add_polygon_annot(pts)
    else:
        pts = [pymupdf.Point(*map_pt(vx, vy))
               for vx, vy in info["vertices"]]
        new = page.add_polygon_annot(pts)
    _style_shape_annot(new, kind, info["stroke"], info["fill"],
                       info["width"])
    return new.xref


def delete_shape(doc, pageno, xref):
    page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return False
    page.delete_annot(annot)
    return True


def restyle_shape(doc, pageno, xref, stroke=None, fill="keep",
                  width=None):
    """Cambia borde/relleno/grosor de una figura ya puesta.
    fill=None quita el relleno; fill='keep' lo deja como esta."""
    _page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return False
    info = _shape_dict(annot)
    new_stroke = tuple(stroke) if stroke is not None else info["stroke"]
    new_fill = info["fill"] if fill == "keep" else fill
    if new_fill is not None:
        annot.set_colors(stroke=new_stroke, fill=tuple(new_fill))
    else:
        annot.set_colors(stroke=new_stroke)
        # Quitar el relleno: /IC vacio en el diccionario
        try:
            doc.xref_set_key(annot.xref, "IC", "null")
        except Exception:
            pass
    annot.set_border(width=float(width if width is not None
                                 else info["width"]))
    annot.update()
    return True


# ---------- Seleccionar region: copiar / pegar / cortar ----------
REGION_TITLE = "CI GROUP region pegada"
IMAGE_TITLE = "CI GROUP imagen pegada"


def copy_region_png(doc, pageno, rect, dpi=220):
    """Renderiza SOLO la region como PNG (para copiar/pegar)."""
    clip = pymupdf.Rect(rect) & doc[pageno].rect
    pix = doc[pageno].get_pixmap(dpi=dpi, clip=clip)
    return pix.tobytes("png")


def delete_region(doc, pageno, rect):
    """Borra el contenido de la region dejando fondo blanco:
    texto e imagenes se redactan, anotaciones dentro se quitan
    y se tapa con blanco limpio. Lo de fuera no se toca."""
    page = doc[pageno]
    r = pymupdf.Rect(rect) & page.rect
    if r.is_empty or r.width < 2 or r.height < 2:
        return False
    for annot in list(page.annots() or []):
        if annot.rect.intersects(r):
            page.delete_annot(annot)
    page.add_redact_annot(r)
    page.apply_redactions(
        images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
        graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED)
    shape = page.new_shape()
    shape.draw_rect(r)
    shape.finish(color=(1, 1, 1), fill=(1, 1, 1), width=0)
    shape.commit()
    return True


def paste_region(doc, pageno, point, png_bytes, width_pt, height_pt,
                 title=REGION_TITLE):
    """Pega la region copiada (o una imagen del portapapeles)
    como objeto MOVIBLE: anotacion con la imagen como
    apariencia. Se puede arrastrar, redimensionar y borrar
    como una figura. Sin sello ni marca visible.
    Devuelve (xref, rect)."""
    page = doc[pageno]
    x = min(max(point[0], 0), max(page.rect.width - width_pt, 0))
    y = min(max(point[1], 0), max(page.rect.height - height_pt, 0))
    rect = pymupdf.Rect(x, y, x + width_pt, y + height_pt)
    # Imagen XObject (fuera de la hoja, solo como recurso)
    img_xref = page.insert_image(
        pymupdf.Rect(-2000, -2000, -2000 + width_pt,
                     -2000 + height_pt), stream=png_bytes)
    annot = page.add_stamp_annot(rect)
    form = doc.get_new_xref()
    doc.update_object(
        form,
        f"<< /Type /XObject /Subtype /Form "
        f"/BBox [0 0 {width_pt:.2f} {height_pt:.2f}] "
        f"/Resources << /XObject << /Im1 {img_xref} 0 R >> >> >>")
    doc.update_stream(
        form,
        f"q {width_pt:.2f} 0 0 {height_pt:.2f} 0 0 cm "
        f"/Im1 Do Q".encode())
    doc.xref_set_key(annot.xref, "AP/N", f"{form} 0 R")
    annot.set_rect(rect)
    annot.set_info(title=title, content="objeto pegado")
    # OJO: no llamar annot.update(): regeneraria el sello por
    # defecto y se perderia la imagen de la region.
    return annot.xref, tuple(rect)


def list_pasted_regions(doc, pageno):
    out = []
    for annot in doc[pageno].annots() or []:
        info = annot.info or {}
        if info.get("title") in (REGION_TITLE, IMAGE_TITLE):
            out.append({"xref": annot.xref,
                        "rect": tuple(annot.rect),
                        "title": info.get("title")})
    return out


def find_pasted_region_at(doc, pageno, x, y, tol=4):
    hit = None
    for reg in list_pasted_regions(doc, pageno):
        x0, y0, x1, y1 = reg["rect"]
        if x0 - tol <= x <= x1 + tol and y0 - tol <= y <= y1 + tol:
            hit = reg
    return hit


def move_pasted_region(doc, pageno, xref, rect):
    """Mueve/redimensiona la region pegada (sin update(), para
    no perder su imagen)."""
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return None
    annot.set_rect(pymupdf.Rect(rect))
    return tuple(annot.rect)


def delete_pasted_region(doc, pageno, xref):
    annot = _annot_by_xref(doc, pageno, xref)
    if annot is None:
        return False
    doc[pageno].delete_annot(annot)
    return True


# ---------- Duplicar objetos y orden (frente / atras) ----------
def duplicate_text_box(doc, pageno, xref, dx=14.0, dy=14.0):
    """Copia la caja de texto desplazada dx, dy puntos.
    Devuelve (xref_nuevo, rect) o None."""
    box = next((b for b in list_text_boxes(doc, pageno)
                if b["xref"] == xref), None)
    if box is None:
        return None
    x0, y0, x1, y1 = box["rect"]
    return add_text_box(
        doc, pageno, (x0 + dx, y0 + dy), box["text"],
        fmt=dict(box["fmt"]), width_pt=x1 - x0,
        height_pt=y1 - y0)


def duplicate_shape(doc, pageno, xref, dx=14.0, dy=14.0):
    """Copia la figura desplazada dx, dy puntos, con su mismo
    tipo, borde, relleno y grosor. Devuelve el xref nuevo."""
    _page, annot = _load_shape(doc, pageno, xref)
    if annot is None:
        return None
    info = _shape_dict(annot)
    kind = info["kind"]
    if kind is None:
        # Figura sin etiqueta nuestra: se infiere del tipo
        kind = {"Square": "rectangulo", "Circle": "circulo"}.get(
            info["type"])
        if kind is None and info["type"] == "Line":
            kind = "flecha" if info["line_ends"][1] else "linea"
        if kind is None:
            return None
    if kind in ("linea", "flecha") and len(info["vertices"]) >= 2:
        p0 = (info["vertices"][0][0] + dx,
              info["vertices"][0][1] + dy)
        p1 = (info["vertices"][1][0] + dx,
              info["vertices"][1][1] + dy)
    else:
        x0, y0, x1, y1 = info["rect"]
        p0, p1 = (x0 + dx, y0 + dy), (x1 + dx, y1 + dy)
    return add_shape(doc, pageno, kind, p0, p1,
                     stroke=info["stroke"], fill=info["fill"],
                     width=info["width"])


def duplicate_pasted_region(doc, pageno, xref, dx=14.0, dy=14.0):
    """Copia la imagen/region pegada desplazada dx, dy puntos.
    Devuelve (xref_nuevo, rect) o None."""
    reg = next((r for r in list_pasted_regions(doc, pageno)
                if r["xref"] == xref), None)
    if reg is None:
        return None
    x0, y0, x1, y1 = reg["rect"]
    png = copy_region_png(doc, pageno, reg["rect"])
    return paste_region(doc, pageno, (x0 + dx, y0 + dy), png,
                        x1 - x0, y1 - y0,
                        title=reg.get("title") or REGION_TITLE)


def reorder_annot(doc, pageno, xref, front=True):
    """Trae la anotacion al frente (front=True) o la envia
    atras de todas las demas, reordenando el arreglo /Annots
    de la hoja (en PDF se dibujan en orden: la ultima queda
    encima). True si el orden cambio."""
    import re
    page = doc[pageno]
    kind, value = doc.xref_get_key(page.xref, "Annots")
    if kind != "array" or not value:
        return False
    refs = [int(n) for n in re.findall(r"(\d+)\s+0\s+R", value)]
    if xref not in refs or len(refs) < 2:
        return False
    refs.remove(xref)
    if front:
        refs.append(xref)
    else:
        refs.insert(0, xref)
    doc.xref_set_key(
        page.xref, "Annots",
        "[" + " ".join(f"{r} 0 R" for r in refs) + "]")
    return True
