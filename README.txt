CI GROUP PDF Editor
===================
Programa de escritorio GRATUITO para ver y editar PDFs, con OCR para
documentos escaneados y conversion a Word y Excel.
Codigo propio construido con librerias abiertas (PyMuPDF, RapidOCR,
python-docx, openpyxl, Pillow). No es un producto de ninguna otra
empresa ni usa marcas de terceros.

INSTALACION EN WINDOWS
----------------------
1. Descomprime el ZIP en una carpeta de tu computadora
   (por ejemplo, en Documentos). No lo ejecutes dentro del ZIP.
2. Haz doble clic en INSTALAR.bat.
   - La PRIMERA instalacion necesita internet: descarga Python
     (solo si tu computadora no lo tiene, usando winget) y las
     librerias del programa.
   - Si instala Python, te pedira cerrar la ventana y volver a
     ejecutar INSTALAR.bat una vez mas.
   - Tarda unos minutos. Al final dira "Instalacion terminada".
3. Para usar el programa, haz doble clic en INICIAR.bat.
   Despues de instalado funciona SIN internet.

No es un archivo .exe: es un programa en Python con instalador.
Puedes compartir el ZIP con quien quieras; cada quien lo instala
igual, con INSTALAR.bat y luego INICIAR.bat.

COMO SE USA
-----------
- Abrir PDF: carga el documento. El PDF se ve AMPLIO, ocupando
  casi toda la ventana: arriba solo hay barras compactas azules
  tipo Word (una fila de herramientas chicas con icono y texto
  corto, pestanas Archivo, Inicio, Vista, Paginas, Figuras,
  Comentario y Convertir, y la barra de formato delgada).
  A la IZQUIERDA esta la vista previa angosta de las hojas
  (miniaturas); clic en una salta a esa hoja. El BUSCADOR de la
  derecha nace OCULTO para que el PDF se vea mas amplio: se abre
  con el boton "Buscar" de arriba a la derecha o con la
  herramienta Buscar, y se cierra con su X o el mismo boton.
  Igual las miniaturas se ocultan con el boton "Hojas" o su X.
  Los paneles visibles se pueden hacer mas anchos o angostos
  ARRASTRANDO el divisor. Si la ventana se achica, la cinta se
  compacta sola para que ningun boton se corte.
- VENTANA SIN BARRA GRIS: no hay barra de titulo gris de
  Windows. La barra azul de arriba es la barra de titulo:
  dice solo "CI GROUP" junto al simbolo, se arrastra desde
  ahi para mover la ventana, doble clic en ella maximiza o
  restaura, y a la derecha estan minimizar, maximizar y
  cerrar integrados (la X se pone roja al pasar el raton,
  como en Windows). Maximizar ocupa toda el area util sin
  tapar la barra de tareas; restaurar regresa al tamano
  anterior. La ventana se redimensiona tirando de sus
  bordes y esquinas. Alt+F4 cierra igual que la X, con el
  aviso de cambios sin guardar.
- MODO AMPLIO (F11): el PDF a casi toda la ventana, sin cinta
  ni paneles; arriba queda la barra azul (es la barra de
  titulo) y abajo la barra de estado con la hoja y el zoom.
  Se entra con el boton "Amplio" (arriba a la derecha o
  abajo) o la tecla F11, y se regresa con F11, Esc o el boton
  "Salir de amplio".
- ZOOM TIPO WORD: cada PDF abre al 100% por defecto. Abajo a
  la derecha, en la barra de estado, esta el deslizador de zoom
  con botones - y +, el porcentaje editable (escribe 125% y
  Enter) y ajustar a la hoja / al ancho. Tambien Ctrl+rueda del
  raton sobre la hoja, Ctrl++, Ctrl+- y Ctrl+0 para ajustar a
  la hoja. Cada pestana recuerda su zoom; al salir del modo
  amplio el zoom regresa al que tenias.
- HOJA CENTRADA: la pagina siempre queda al centro del area
  del PDF, con el mismo espacio a izquierda y derecha, al
  abrir, cambiar zoom, redimensionar la ventana o abrir/cerrar
  paneles. Con zoom alto la vista parte del centro y se puede
  mover; al volver a un zoom donde cabe, se centra sola.
- ACOMODO ESTABLE: las barras no cambian de alto ni de lugar al
  cambiar de pestana de la cinta o de PDF, al abrir el buscador,
  al editar o con mensajes largos abajo. Si abres muchos PDFs,
  los nombres de las pestanas se acortan y las que no caben van
  al boton ">>" para que el boton + siempre se vea. Los paneles
  recuerdan el ancho que les arrastraste.
- BUSCAR PALABRAS O NUMEROS: en el panel de la derecha escribe
  una palabra o un numero (por ejemplo un folio o un monto como
  864.92) y pulsa el boton "Buscar" o la tecla Enter. No importa
  si escribes en mayusculas o minusculas. El programa busca en
  TODO el PDF y muestra la lista de resultados con el numero de
  pagina y un fragmento del renglon donde esta. Al dar clic en un
  resultado salta a esa pagina y la palabra aparece RESALTADA en
  amarillo. Con los botones "Anterior" y "Siguiente" recorres las
  coincidencias una por una, y arriba de la lista ves el contador,
  por ejemplo "3 de 17 resultados". Si no encuentra nada, te lo
  avisa. OJO: si el PDF es un escaneo (solo imagen), no hay texto
  que buscar; primero usa el boton OCR para generar el PDF
  buscable, abre ese archivo y entonces si busca.
- DESHACER / REHACER: botones arriba a la derecha, o Ctrl+Z y
  Ctrl+Y. Deshace ediciones, movimientos de texto, resaltados,
  sellos, firmas e insertar/eliminar/mover hojas (guarda los
  ultimos 30 cambios). El boton se apaga cuando no hay nada que
  deshacer o rehacer.
- AVISO DE CAMBIOS SIN GUARDAR: si haces cambios y todavia no
  guardas, el titulo de la ventana muestra un asterisco
  (ejemplo: "CI GROUP PDF Editor - documento.pdf *") y abajo a
  la derecha dice "Cambios sin guardar" en rojo; cuando ya
  guardaste dice "Guardado" en azul. Guarda rapido con Ctrl+S.
  Si cierras el programa (la X o Archivo > Salir) o abres otro
  PDF encima teniendo cambios sin guardar, sale un aviso:
  "Tienes cambios sin guardar. Quieres guardarlos antes de
  cerrar?" con tres opciones: GUARDAR (guarda y luego cierra),
  NO GUARDAR (cierra y los cambios se pierden) y CANCELAR
  (regresas al programa sin cerrar nada). Si el documento aun
  no tiene nombre, GUARDAR abre "Guardar como". Y si deshaces
  con Ctrl+Z hasta dejar el documento igual que lo guardado,
  el aviso se apaga solo.
- AVISOS EN MEDIO Y BONITOS: todos los avisos del programa
  (cambios sin guardar, errores, confirmaciones, preguntas y
  el progreso de OCR) salen centrados sobre la ventana, con
  la barra azul del programa y botones claros: el principal
  en azul (Guardar, Aceptar, Si). Enter hace la accion
  principal, Esc cancela, y el dialogo se puede arrastrar
  desde su barra azul.
- MOVER CAJAS DE TEXTO: al editar un texto, arrastra la caja
  desde su borde azul fino (pastillita de mover) a otro
  lugar de la hoja y da Enter: el texto queda en su nuevo lugar.
  El texto anadido con maquina de escribir tambien se puede
  mover despues igual, dandole clic en modo Editar texto.
- PAGINAS (pestana nueva): Insertar paginas de otro PDF (eliges
  el archivo y si va al principio, despues de esta hoja o al
  final), Hoja en blanco, Otro PDF al final completo, Eliminar
  hoja, Extraer hoja (guarda esta hoja como PDF aparte) y Girar
  hoja.
- MOVER HOJAS DE LUGAR: en las miniaturas de la izquierda,
  arrastra una hoja a su nueva posicion y sueltala; la hoja
  destino se marca en azul mientras arrastras.
- EDITAR TEXTO POR AREA (pestana Inicio -> "Editar texto"):
  TU marcas con el cursor el area que quieres usar,
  arrastrando un rectangulo sobre la hoja. Si hay algo
  escrito ahi adentro, se abre para modificarlo; si el
  area esta vacia, escribes texto nuevo ahi. Solo se toca
  lo de adentro del area: nada de afuera se mueve, se
  empuja ni se redibuja. Clic fuera guarda exactamente
  como lo dejaste acomodado; Esc cancela. Doble clic en
  una palabra edita solo esa palabra. Luego usa "Guardar"
  o "Guardar como" (pestana Archivo).
- BARRA DE FORMATO TIPO WORD: bajo la cinta, siempre visible,
  esta la barra "Formato" con: TIPO DE LETRA (lista amplia tipo
  Word: Arial, Arial Narrow, Arial Black, Book Antiqua, Calibri,
  Calibri Light, Cambria, Candara, Century Gothic, Comic Sans MS,
  Consolas, Constantia, Corbel, Courier New, Franklin Gothic,
  Garamond, Georgia, Impact, Lucida Console, Lucida Sans Unicode,
  Palatino Linotype, Segoe UI, Tahoma, Times New Roman, Trebuchet
  MS y Verdana; da clic en el campo o en la flecha y se abre la
  lista alfabetica con BUSCADOR y cada nombre en su propia letra
  para encontrar rapido la que quieras), TAMANO de letra (elige de la
  lista o escribe otro numero, de 8 a 72), botones B (negrita),
  I (cursiva) y U (subrayado del texto que escribes), COLOR de la
  letra (paleta de colores comunes o "Mas colores..." para
  elegir cualquier color) y ALINEACION (Izq. / Centro / Der.).
  * Al dar clic en un texto para editarlo, la barra se llena
    SOLA con la letra, tamano, negrita/cursiva y color que ese
    texto ya tiene. Puedes cambiarlos antes o mientras escribes:
    el texto en pantalla se ve con el formato nuevo y al dar
    Enter queda asi en el PDF. Tambien puedes cambiar SOLO el
    formato sin cambiar las palabras.
  * Al usar "Anadir texto" (maquina de escribir), el texto nuevo
    sale con el formato que tengas elegido en la barra.
  La fuente elegida se INCRUSTA en el PDF desde tu computadora
  (en Windows estas letras vienen de fabrica), asi que se ve
  igual en cualquier lector aunque la otra compu no la tenga.
  La negrita y la cursiva usan el archivo de ese estilo cuando
  la familia lo trae; si no lo trae (Impact, Lucida, la cursiva
  de Tahoma), se simulan al guardar y la barra de estado te
  avisa. Si una fuente no esta instalada en tu compu, se usa
  una letra parecida incrustada y tambien te avisa abajo.
- COPIAR FORMATO, LA BROCHA TIPO WORD (pestana Inicio ->
  "Copiar formato"): el programa te guia con un aviso azul
  arriba de la hoja. Paso 1 de 2: da clic en el texto que
  te gusta como se ve y se copia su formato (letra, tamano,
  negrita, cursiva, subrayado, color y alineacion); ese
  texto queda marcado con recuadro azul y el aviso cambia a
  "Formato copiado". Paso 2 de 2: da clic en la palabra, o
  arrastra sobre todo el texto, que quieres que se ponga
  igual, sin cambiar las palabras ni desacomodar nada.
  Cada vez que activas la brocha empieza de nuevo en el
  Paso 1. Doble clic en el boton = se queda activa para
  aplicar varias veces; Esc, el boton otra vez o el boton
  Cancelar del aviso la apaga. Entra en deshacer (Ctrl+Z)
  y en el aviso de cambios sin guardar.

HERRAMIENTAS DE LA CINTA
------------------------
- Archivo: Abrir PDF, Guardar (sobrescribe el archivo abierto,
  tambien con Ctrl+S), Guardar como y Salir (si hay cambios sin
  guardar, avisa antes de cerrar).
- Inicio: Mano (arrastra el PDF para moverte), Seleccion de texto
  (arrastra sobre el texto y se copia para pegarlo con Ctrl+V),
  Editar texto y Buscar.
- Vista: acercar/alejar zoom, ajustar a la hoja, ajustar al
  ancho y pagina anterior/siguiente.
- Paginas: insertar paginas de otro PDF, hoja en blanco, otro
  PDF al final, eliminar/extraer/girar esta hoja y mover hojas
  arrastrando las miniaturas.
- Inicio tambien trae Anadir texto tipo maquina de escribir
  (clic en cualquier parte de la hoja y escribes ahi; Enter
  confirma), Anadir imagen (eliges PNG/JPG y clic donde va) y
  Firmar documento.
- Comentario: Resaltado de texto (arrastra sobre las palabras y
  quedan resaltadas en amarillo), Subrayado (igual, subrayado en
  rojo), Nota/comentario (clic en la hoja y escribes tu nota; se
  ve como iconito en el PDF) y Sello (REVISADO, APROBADO o
  RECIBIDO con la fecha de hoy; clic donde va).
- Comentario tambien trae Anadir enlace (arrastra sobre el
  texto o area y escribe la direccion web; queda clicable).
- Archivo trae Proteger con contrasena (guarda una copia
  cifrada AES-256 que pide contrasena para abrirse; guardala
  bien, sin ella no se puede abrir).
- Figuras: al soltar una figura queda seleccionada y lista
  para arrastrarla y moverla. Tirando de sus esquinas o lados
  (los cuadritos) se hace mas grande o mas chica; con Shift
  conserva la proporcion. Igual con la caja de texto (con
  Shift tambien escala la letra y el texto se reacomoda) y
  con la imagen o region pegada, desde cualquier esquina.
  Y mientras escribes dentro de una caja de texto, tirando
  del puntito de en medio de un lado la caja se alarga o se
  achica solo en esa direccion (derecha/izquierda el ancho,
  arriba/abajo el alto) sin salir de la edicion; el texto se
  reacomoda adentro en vivo y al soltar sigues escribiendo.
  Clic en zona vacia de la hoja o tecla Esc la suelta para
  poder hacer otra cosa; cambiar de herramienta tambien quita
  cualquier seleccion.
- Convertir: A Word, A Excel, OCR escaneado, Unir PDFs, Partir y
  Comprimir.
Despues de usar una herramienta, guarda con "Guardar" para que
los cambios queden en el archivo.
- OCR (PDF buscable): para PDFs escaneados (solo imagen). Reconoce
  el texto y genera un PDF buscable (puedes buscar palabras con
  Ctrl+F) mas un archivo .txt con el texto extraido.
- Convertir a Word: pasa el texto del PDF a un .docx, pagina por
  pagina.
- Convertir a Excel: detecta tablas del PDF y las pasa a .xlsx,
  una hoja por pagina. Si una pagina no tiene tablas, vuelca sus
  lineas de texto en la primera columna.
- Unir PDFs: junta varios PDFs en uno, en el orden elegido.
- Partir por paginas: crea un PDF por cada pagina.
- Rotar paginas: gira todas las paginas 90 grados.
- Comprimir: reduce el peso del archivo (limpieza interna y
  compresion; no baja la calidad de las imagenes).

LIMITACIONES HONESTAS
---------------------
- Al editar o anadir texto, la letra sale de la lista amplia de
  la barra de formato (26 familias tipo Word) y se incrusta en
  el PDF. Si el PDF original usa otra tipografia que no esta en
  la lista, el texto editado puede verse ligeramente distinto;
  elige la familia mas parecida. En la caja de texto movible,
  si la familia no trae negrita/cursiva propia, la caja conserva
  la familia sin simular el estilo (en texto editado si se
  simula).
- Si el texto nuevo es mucho mas largo que el original, puede
  encimarse con lo que sigue en el renglon. Edita frases cortas
  o ajusta el texto.
- El OCR funciona bien con escaneos limpios en espanol e ingles;
  con documentos muy borrosos, torcidos o letra manuscrita la
  precision baja. No iguala a los motores comerciales de pago.
- La conversion a Word conserva el texto y el orden por pagina,
  pero no reproduce el diseno exacto (columnas, encabezados,
  imagenes en su sitio) como lo haria un conversor comercial.
- Excel detecta tablas con lineas/bordes claros; tablas sin
  bordes pueden salir como texto suelto en una columna.
- PDFs con contrasena o protegidos pueden no abrirse.

ARCHIVOS
--------
- app.py ............ interfaz del programa
- logo.png .......... logo CI GROUP (encabezado e icono)
- pdfcore.py ........ funciones de PDF, OCR y conversion
- requirements.txt .. librerias necesarias
- INSTALAR.bat ...... instalador para Windows (una sola vez)
- INICIAR.bat ....... lanzador del programa
- CREAR ACCESO DIRECTO.bat  pone el icono en tu Escritorio
- crear_acceso.ps1 .. crea el acceso directo con icono e
                      identidad propios (lo usa el .bat)
- logo.ico .......... icono de CI GROUP del acceso directo
- README.txt ........ este archivo


ACCESO DIRECTO EN EL ESCRITORIO
------------------------------
Al instalar, el programa crea solo su acceso directo
"CI GROUP PDF Editor" en tu Escritorio, con el icono
de CI GROUP, como los demas programas.
Si ya lo tenias instalado y no tienes el icono, haz
doble clic en CREAR ACCESO DIRECTO.bat y aparece en
tu Escritorio. Desde ahi lo abres siempre.


QUE LOS PDF SE ABRAN SOLOS CON CI GROUP
---------------------------------------
Si quieres que al dar doble clic en cualquier PDF se
abra directo en tu programa, haz esto una sola vez:

1. En la carpeta del programa, doble clic en
   "ABRIR PDF CON CI GROUP.bat". Eso registra el
   programa en Windows (solo para tu usuario, sin
   administrador) CON SU NOMBRE Y SU LOGO, para que
   aparezca como "CI GROUP PDF Editor" en la lista de
   programas para PDF y en Aplicaciones
   predeterminadas, ya no como "Python". Ojo: ese
   archivo NO cambia tu programa predeterminado
   actual; solo hace que el tuyo aparezca en la lista
   para elegirlo cuando tu quieras. Si en la lista te
   salia "Python" o el nombre bien pero con el logo
   feo de Python, cierra el programa si esta abierto,
   vuelve a ejecutar ese archivo de la carpeta nueva
   y despues cierra y vuelve a abrir el selector de
   .pdf: ya debe salir CI GROUP PDF Editor con su
   logo. Ese archivo incrusta nuestro logo dentro del
   lanzador, porque Windows toma el icono de adentro
   del ejecutable e ignora el logo del registro.
2. Windows no deja fijar el programa predeterminado
   por script, asi que falta un paso tuyo. Elige una
   de estas dos maneras:
   a) Clic derecho en cualquier archivo PDF tuyo,
      "Abrir con", "Elegir otra aplicacion", elige
      "CI GROUP PDF Editor", marca "Usar siempre esta
      aplicacion para abrir archivos .pdf" y Aceptar.
   b) En Configuracion de Windows, Aplicaciones,
      Aplicaciones predeterminadas, busca
      "CI GROUP PDF Editor", dale clic y donde dice
      .pdf elige "CI GROUP PDF Editor". El archivo
      del paso 1 te abre esa pantalla al terminar.
3. Listo: desde ahi, doble clic en cualquier PDF lo
   abre en CI GROUP, en su pestana y al 100%. Si
   abres varios PDF a la vez, cada uno abre en su
   pestana.

Tambien puedes arrastrar un PDF y soltarlo sobre el
acceso directo del Escritorio, y se abre igual.

Ojo: si mueves la carpeta del programa a otro lugar,
vuelve a ejecutar "ABRIR PDF CON CI GROUP.bat" desde
la carpeta nueva, para que Windows sepa donde quedo.


NOVEDADES: PESTANAS, OCR AUTOMATICO Y MENU EN MINIATURAS
--------------------------------------------------------
- PESTANAS de PDFs abiertos: arriba del documento hay una barra
  con una pestana por cada PDF abierto (su nombre y una X para
  cerrarla) y un boton + para abrir otro. Puedes elegir VARIOS
  PDFs al abrir. Cada pestana recuerda su hoja, zoom, busqueda
  e historial de deshacer. Si cierras una pestana o el programa
  con cambios sin guardar, te avisa antes (Guardar / No guardar
  / Cancelar).
- PDF ESCANEADO: si el PDF no tiene texto, aparece un aviso
  amarillo arriba del documento: "Si, reconocer texto (OCR)".
  El OCR reconoce hoja por hoja con BARRA DE PROGRESO y boton
  Cancelar, y deja el texto buscable en el MISMO documento:
  al terminar ya puedes buscar palabras y numeros a la
  derecha. Recuerda Guardar. El motor es RapidOCR con modelo
  latino (espanol con acentos y ene), gratuito y sin internet
  despues de instalado.
- CLIC DERECHO en una miniatura de la izquierda: menu con Ir a la
  hoja, Insertar paginas antes/despues, Hoja en blanco
  antes/despues, Girar, Extraer, Mover al principio/final y
  Eliminar hoja (con confirmacion).
- PDFs grandes: las miniaturas se generan por lotes y abrir
  varios PDFs ya no congela ni deja la pantalla en blanco; un
  PDF danado o con contrasena da mensaje claro y tus demas
  pestanas siguen abiertas.
- ICONO EN LA BARRA DE TAREAS: el programa se identifica ante
  Windows con identidad propia (AppUserModelID CIGROUP.PDFEditor),
  fija logo.ico como icono de su ventana y el acceso directo
  apunta directo al programa con ese icono e identidad, para
  que en la barra de tareas salga el icono de CI GROUP y no
  el de Python. Si aun asi te sale el icono de Python (Windows
  a veces guarda el icono viejo en su cache), haz esto:
  1. Cierra el programa.
  2. Si esta anclado en la barra de tareas, clic derecho en
     su icono y "Desanclar de la barra de tareas".
  3. Borra el acceso directo viejo de tu Escritorio.
  4. En la carpeta nueva del programa, doble clic en
     CREAR ACCESO DIRECTO.bat (crea uno nuevo y refresca la
     cache de iconos de Windows).
  5. Abre el programa desde ese acceso directo nuevo.
  6. Ya abierto, clic derecho en su icono de la barra de
     tareas y "Anclar a la barra de tareas".
- ACTUALIZAR: pega la carpeta nueva ENCIMA de la anterior, sin
  borrarla (asi conservas lo ya instalado), y abre con
  INICIAR.bat o tu acceso directo. Si falta alguna libreria
  nueva, INICIAR la instala solo en esa ventana (necesita
  internet esa vez) y al terminar abre el programa.


EDICION POR RENGLON SIN MOVER NADA (22/12/2026)
-----------------------------------------------
En modo "Editar texto", clic sobre un texto selecciona SOLO
ese renglon, en su lugar exacto, y lo editas en vivo ahi
mismo. Al aplicar, las palabras que no tocaste quedan en su
misma posicion: la justificacion, las negritas parciales y
los demas renglones NO se mueven. Si la palabra nueva es mas
corta queda un hueco leve y lo demas no se recorre; si es mas
larga, solo ese renglon se ajusta un poco. Enter o clic
fuera aplica, Esc cancela. Esto corrige que antes editar un
parrafo justificado (escrito libre) desarmaba todo el bloque.

CI GROUP PDF Editor - programa gratuito de codigo propio.


NOVEDADES: ARRASTRAR HOJAS, COPIAR/PEGAR HOJA Y SELECCION AZUL
---------------------------------------------------------------
- ARRASTRAR UNA HOJA A OTRO PDF: en las miniaturas de la
  izquierda, arrastra una hoja hasta arriba y sueltala sobre
  la pestana de OTRO PDF abierto: la hoja se COPIA al final
  de ese PDF (el original no pierde su hoja) y te lleva a
  esa pestana. La pestana destino se marca en naranja
  mientras arrastras. Entra en Deshacer (Ctrl+Z) de ese PDF
  y queda marcado con cambios sin guardar hasta que guardes.
- ARRASTRAR AL + : si sueltas la hoja sobre el boton + o el
  espacio vacio de la barra de pestanas, se crea un PDF
  NUEVO en pestana nueva con solo esa hoja. Guardalo con
  "Guardar como" (Ctrl+S) para darle nombre.
- COPIAR HOJA COMPLETA: pestana Paginas -> "Copiar hoja
  completa", Ctrl+C (sin texto seleccionado) o clic derecho
  en la miniatura. Copia la hoja tal cual, con su formato,
  texto buscable, dibujos y figuras (no es una foto borrosa).
- PEGAR HOJA: cambia a otro PDF y pulsa "Pegar hoja" o
  Ctrl+V: entra despues de la hoja actual. Con clic derecho
  en una miniatura puedes pegarla antes o despues de esa
  hoja, o en un PDF nuevo en blanco con "Pegar en PDF nuevo".
- COPIAR HOJA COMO IMAGEN: para pegarla en Word con Ctrl+V
  (portapapeles de Windows). Para pegar en PDFs usa mejor
  "Copiar hoja completa", que conserva el texto buscable.
- SELECCION DE TEXTO AZUL: con la herramienta "Seleccion de
  texto" (Inicio), arrastra sobre las palabras y se van
  marcando en azul, palabra por palabra y renglon por
  renglon, siguiendo el texto real. Al soltar queda marcado.
  Copia con Ctrl+C o clic derecho sobre la hoja -> "Copiar
  texto seleccionado". El texto se copia en orden de lectura
  con saltos de linea por renglon. Clic en otro lado quita
  la seleccion.

NOVEDADES: POLIZAS DENSAS, FLUIDEZ, CLIC DERECHO Y OCR AL BUSCAR
-----------------------------------------------------------------
- POLIZAS/TABLAS DENSAS: al editar una hoja tipo poliza CONTPAQ
  ya no se junta todo el bloque. Das clic y se edita SOLO ese
  renglon o celda, en su lugar, con su letra exacta; las
  columnas y los demas renglones no se mueven. En parrafos
  normales tambien se edita renglon por renglon sin mover
  nada (ver EDICION POR RENGLON SIN MOVER NADA).
- FLUIDEZ CON MUCHAS PAGINAS: miniaturas virtualizadas (solo
  se dibujan las visibles, aunque sean 240+ hojas), hoja actual
  y vecinas en cache/precargadas, y rueda del mouse con scroll
  suave animado. Cambiar de hoja ya vista es casi instantaneo.
- CLIC DERECHO EN LA HOJA: lista completa de herramientas
  (copiar/pegar, seleccionar, editar, anadir texto, resaltado,
  subrayado, nota, sello, figuras, imagen, enlace, firma,
  copiar/pegar hoja, hoja en blanco, girar, eliminar, buscar,
  OCR si es escaneado, guardar e imprimir). Elegir una la
  activa de inmediato.
- BUSCAR EN ESCANEADO (ej. CFDI): si buscas una palabra y da
  0 porque hay hojas escaneadas sin texto, el programa avisa
  con banner amarillo y te ofrece correr OCR con un clic; al
  terminar repite tu busqueda solo y salta al resultado
  resaltado. La busqueda no distingue acentos/mayusculas y
  tolera errores leves del OCR o buscar un pedazo de palabra.
  El OCR avanza hoja por hoja con progreso y Cancelar.

NOVEDADES: OCR SIN TRABARSE Y CAJA DE TEXTO MOVIBLE
----------------------------------------------------
- El OCR ya no congela el programa ni Windows dice "No responde":
  las hojas se reconocen en segundo plano, varias en paralelo,
  y puedes seguir usando/moviendo la ventana mientras reconoce.
  La barra muestra hojas, porcentaje y tiempo estimado; Cancelar
  responde al instante y lo ya reconocido se queda buscable.
- La caja de "Anadir texto" queda como objeto movible: escribe
  y sal de la caja con Enter, Esc o clic fuera; queda
  seleccionada (borde azul fino, circulitos y pastillita
  discreta de mover) y
  la arrastras con el cursor a donde quieras: queda
  exactamente donde la sueltas, sin iman ni corrimiento, para
  meterla justo dentro de un rectangulo o donde la necesites.
  Doble clic para volver a editarla, clic en zona vacia para
  soltarla y Supr para borrarla. Entra en Deshacer/Rehacer y
  en el aviso de cambios sin guardar. El texto pegado tambien
  es caja movible igual. Lo mismo aplica a figuras e imagen o
  region pegada: se sueltan exactamente donde va el cursor.

NOVEDADES: PARRAFO COMPLETO, CAJA TRANSPARENTE Y REGION
--------------------------------------------------------
- EDITAR PARRAFO COMPLETO: clic en un parrafo de contrato o
  escrito lo selecciona TODO y se edita ahi mismo, multilinea,
  con su ancho, letra, interlineado y justificacion. Mientras
  escribes el texto se reacomoda y el editor crece hacia abajo:
  nada desaparece. Al aplicar (Ctrl+Enter o clic fuera), si el
  parrafo crecio EMPUJA lo demas de la hoja hacia abajo sin
  encimarse; si se acorto, lo demas sube para no dejar hueco.
  Si ya no cabe en la hoja, reduce un poco la letra del parrafo
  o avisa sin cambiar nada. NIVELES DE CLIC: 1 clic = parrafo
  completo (dentro de una tabla, solo el texto de esa celda,
  nunca todo el cuestionario); DOBLE clic = solo esa palabra,
  en su lugar exacto y sin mover nada mas (si la palabra nueva
  es mas larga, su letra se ajusta un poco para que quepa en
  su renglon/celda); TRIPLE clic o Shift+clic = solo el
  renglon.
  En polizas/tablas densas sigue la edicion por renglon/celda.
  El parrafo se detecta completo aunque el PDF traiga cada
  renglon en su propio bloque, con interlineado amplio y
  negritas parciales (contratos). El editor muestra todas las
  letras sin recortar ninguna linea ni tapar el renglon
  siguiente, y no se desplaza por dentro al crecer.
- CAJA DE TEXTO TRANSPARENTE: la caja de "Anadir texto" ya no
  tiene fondo amarillo: en el PDF queda transparente, solo el
  texto y el borde azul fino cuando esta seleccionada. Se mueve
  arrastrando, doble clic la reedita, Supr la borra. Es
  multilinea (Shift+Enter renglon nuevo, Enter confirma).
- JUSTIFICADO: la barra de formato trae Izq. / Centro / Der. /
  Justif. Aplica a la caja de texto anadida y al parrafo editado.
- ESCRIBIR SIN BRINCOS: al teclear en el parrafo o en la caja
  de texto, las palabras y el cursor ya no saltan. Mientras
  escribes el texto se ve estable, a la izquierda, y el editor
  solo crece hacia abajo cuando gana un renglon; el
  justificado se aplica al confirmar (Ctrl+Enter o clic
  fuera), ya en el PDF, igual que en la hoja.
- SELECCIONAR REGION (pestana Inicio y clic derecho): arrastra
  sobre la hoja para marcar cualquier parte. Ctrl+C la copia
  (como objeto para pegar y como imagen para Word), Ctrl+V la
  pega en esta u otra hoja/PDF como objeto movible y
  redimensionable desde la esquina, Ctrl+X la corta y Supr la
  elimina dejando fondo blanco sin danar lo de fuera. Clic
  fuera suelta la seleccion. Todo entra en Deshacer/Rehacer.
- PEGAR IMAGEN O TEXTO COPIADO DE OTRO LADO: copia una imagen
  o un texto en otro programa (Ctrl+C) y en la hoja pulsa
  Ctrl+V, el boton "Pegar imagen o texto" de Inicio, o clic
  derecho -> "Pegar imagen o texto aqui". La imagen entra
  como objeto movible y redimensionable desde la esquina; el
  texto entra como caja transparente multilinea, movible, con
  el formato de la barra (fuente, tamano, color y alineacion,
  incluido justificado). Todo entra en Deshacer/Rehacer y se
  guarda limpio, sin sello ni marca.
  Prioridad de Ctrl+V: manda lo ULTIMO copiado. Si despues de
  copiar una hoja o region aqui copias algo fuera, se pega eso
  de fuera (imagen o texto); si no, se pega la region, hoja o
  texto copiado aqui.

NOVEDADES: SELECCION ELEGANTE Y CLIC DERECHO EN OBJETOS
--------------------------------------------------------
- La seleccion de caja de texto, figura, imagen pegada y
  parrafo editado ya no es tosca: borde fino azul suave con
  halo claro, circulitos chicos blancos en esquinas y lados
  (de ahi se tira para cambiar tamano) y pastillita discreta
  de mover, sin la manija grande. El editor de texto se ve
  limpio, sin marcos pesados.
- CLIC DERECHO sobre una caja de texto, figura o imagen
  pegada abre su menu: Editar texto (caja), Duplicar (Ctrl+D),
  Copiar (Ctrl+C), Cortar (Ctrl+X), Traer al frente, Enviar
  atras, Eliminar (Supr) y Soltar seleccion (Esc). En figuras
  ademas: Color de borde, Relleno y Grosor de borde rapidos.
  Eliminar desde el menu borra de verdad y Ctrl+Z lo regresa.
- Ctrl+C / Ctrl+X / Ctrl+V / Ctrl+D tambien funcionan con el
  objeto seleccionado: copiar y pegar en esta u otra hoja o
  PDF, cortar y duplicar. Clic derecho en zona libre trae
  "Pegar objeto aqui" si copiaste un objeto.
- Clic derecho dentro de la region seleccionada trae su menu:
  Copiar region, Cortar region y Eliminar region (fondo
  blanco).

NOVEDADES: SIN PALABRAS AMONTONADAS Y PUNTITO EN EL PARRAFO
-----------------------------------------------------------
- Si abres un parrafo y das clic fuera SIN cambiar nada, el
  PDF queda exactamente como estaba: ya no se redibuja el
  texto ni se amontonan o pegan las palabras.
- Cuando un parrafo crece y empuja lo demas hacia abajo, el
  texto empujado conserva sus espacios entre palabras: la
  letra sustituta se ajusta al ancho original de cada
  palabra y ya no se encima con la siguiente.
- Al editar un parrafo o una celda, tira del puntito de en
  medio de un lado para estirar la caja en esa direccion
  (derecha/izquierda el ancho, arriba/abajo el alto) y el
  texto se reacomoda limpio adentro.
- Clic fuera guarda la caja de texto, el parrafo/celda o la
  palabra exactamente como la dejaste acomodada: mismo
  tamano, posicion y formato, sin volver al tamano anterior.


NOVEDADES: EDITAR POR AREA MARCADA CON EL CURSOR
------------------------------------------------
- Ya NO hay deteccion automatica de parrafo: un clic simple
  no selecciona nada, ni medio documento. Con "Editar
  texto" arrastras con el cursor y marcas el rectangulo
  del area que TU quieres usar, como seleccionar region.
- Si dentro del area hay texto escrito, ese texto se abre
  en un editor limpio exactamente sobre esa area, con su
  formato, para modificarlo. Solo entran las palabras que
  quedan dentro del rectangulo que marcaste.
- El editor muestra el texto EXACTAMENTE como se ve en la
  hoja: mismos renglones, mismas columnas y celdas, con las
  lineas de la tabla visibles. Al guardar, cada renglon se
  queda en su posicion original y solo cambia lo que
  escribiste; un renglon sin cambios ni se toca. Si una
  palabra nueva no cabe en su renglon o celda, se ajusta
  solo esa palabra sin desarmar lo demas.
- Si el area esta vacia, ahi mismo escribes texto nuevo
  con el formato de la barra de arriba.
- El area se estira tirando de los puntitos de en medio y
  de las esquinas mientras editas, y el texto se reacomoda
  limpio adentro, sin amontonarse.
- Clic fuera guarda exactamente como lo dejaste acomodado
  en esa area. Nada fuera del rectangulo se modifica
  jamas: no se empuja ni se redibuja texto de fuera, y si
  no cambias nada, el PDF ni se toca.
- Doble clic en una palabra sigue editando solo esa
  palabra, como atajo.
- El encabezado de la app dice solo "CI GROUP" junto al
  simbolo del logo; el titulo de la ventana y el acceso
  directo siguen con el nombre completo del programa.

ACTUALIZACIONES (v1.0.3)
Al abrir, el programa avisa solo si hay una version nueva.
Dale "Actualizar ahora" y se actualiza solo con un clic:
descarga, verifica e instala sin que tengas que descargar
ni pegar carpetas. Al terminar dale "Reiniciar ahora".
Tambien puedes revisar a mano en Archivo > Buscar
actualizacion. Tus documentos y tu instalacion (venv)
quedan igual.
