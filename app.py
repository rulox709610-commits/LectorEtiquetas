import pandas as pd
import pdfplumber
import re
import os
import io
import json
import zipfile
import tempfile
from datetime import datetime
from PIL import Image, ImageEnhance, ImageFilter
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import numpy as np

# =====================================================================
# CONFIGURACIÓN TESSERACT — detección automática sin instalación extra
# =====================================================================
TESSERACT_DISPONIBLE = False
_pytesseract = None

def _init_tesseract():
    global TESSERACT_DISPONIBLE, _pytesseract
    try:
        import pytesseract as _pt
        _pytesseract = _pt
        base = os.path.dirname(os.path.abspath(__file__))
        rutas = [
            '/usr/bin/tesseract',
            os.path.join(base, 'tesseract', 'tesseract.exe'),
            r'C:\Program Files\Tesseract-OCR\tesseract.exe',
            r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
            os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Programs', 'Tesseract-OCR', 'tesseract.exe'),
            os.path.join(os.environ.get('APPDATA', ''), 'Tesseract-OCR', 'tesseract.exe'),
        ]
        for ruta in rutas:
            if os.path.exists(ruta):
                _pytesseract.pytesseract.tesseract_cmd = ruta
                TESSERACT_DISPONIBLE = True
                return
        import subprocess
        r = subprocess.run(['tesseract', '--version'], capture_output=True, timeout=5)
        if r.returncode == 0:
            TESSERACT_DISPONIBLE = True
    except Exception:
        pass

_init_tesseract()

# =====================================================================
# DETECCIÓN DE OpenCV (opcional — mejora preprocesamiento de imagen)
# =====================================================================
_CV2_DISPONIBLE = False
try:
    import cv2
    _CV2_DISPONIBLE = True
except ImportError:
    pass

# =====================================================================
# DETECCIÓN DE pyzbar (opcional — lectura de QR y códigos de barras)
# =====================================================================
_PYZBAR_DISPONIBLE = False
try:
    from pyzbar import pyzbar as _pyzbar_lib
    _PYZBAR_DISPONIBLE = True
except ImportError:
    pass

# =====================================================================
# CARPETAS Y ARCHIVOS DEL SISTEMA
# =====================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTES_DIR = os.path.join(tempfile.gettempdir(), 'auditor_etiquetas_reportes')
REGLAS_PATH = os.path.join(REPORTES_DIR, 'reglas_proveedores.json')
HISTORIAL_PATH = os.path.join(REPORTES_DIR, 'historial.json')
os.makedirs(REPORTES_DIR, exist_ok=True)

# =====================================================================
# HELPER: guardar UploadedFile a temp
# =====================================================================
def _guardar_temp(uploaded_file) -> str:
    """Saves a Streamlit UploadedFile to a temp file and returns the path."""
    suffix = os.path.splitext(uploaded_file.name)[1]
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as f:
        f.write(uploaded_file.read())
        return f.name

# =====================================================================
# REGLAS POR PROVEEDOR — correcciones manuales persistentes
# =====================================================================
def cargar_reglas():
    """Carga reglas_proveedores.json; devuelve dict vacío si no existe."""
    if os.path.exists(REGLAS_PATH):
        try:
            with open(REGLAS_PATH, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def guardar_reglas(reglas):
    """Persiste el dict de reglas en reglas_proveedores.json."""
    with open(REGLAS_PATH, 'w', encoding='utf-8') as f:
        json.dump(reglas, f, ensure_ascii=False, indent=2)

def _clave_proveedor(empresa):
    """Genera clave limpia para indexar por empresa."""
    if not empresa:
        return None
    return re.sub(r'[^A-Z0-9]', '_', empresa.upper().strip())[:60]

def aplicar_reglas(texto_up, empresa, rfc, direccion):
    """
    Si alguna clave de reglas aparece en el texto OCR, aplica los valores
    guardados para rellenar campos None.
    Devuelve (empresa, rfc, direccion) posiblemente corregidos.
    """
    reglas = cargar_reglas()
    for clave, datos in reglas.items():
        if clave and clave.replace('_', ' ') in texto_up:
            if empresa is None:
                empresa = datos.get('empresa')
            if rfc is None:
                rfc = datos.get('rfc')
            if direccion is None:
                direccion = datos.get('direccion')
    return empresa, rfc, direccion

# =====================================================================
# BASES DE DATOS
# =====================================================================
BASE_FIJA_DF = None

def cargar_base_fija(ruta_excel=None):
    global BASE_FIJA_DF
    if ruta_excel and os.path.exists(ruta_excel):
        BASE_FIJA_DF = pd.read_excel(ruta_excel)
    else:
        BASE_FIJA_DF = pd.DataFrame({
            "empresa_importadora": [
                "INTERNACIONAL DE AUTOPARTES DE MEXICO S.A. DE C.V",
                "FERDINAND BILSTEIN DE MEXICO SA DE CV"
            ],
            "direccion_importadora": [
                "CALLE CIRCUITO ESTEBAN DE ANTUÑANO NO.17 LOTE 6 MANZANA 1 PARQUE INDUSTRIAL CIUDAD TEXTIL DE PUEBLA HUEJOTZINGO PUEBLA MÉXICO CP:74160",
                "CALLE CIRCUITO ESTEBAN DE ANTUÑANO NO.17 LOTE 6 MANZANA 1 PARQUE INDUSTRIAL CIUDAD TEXTIL DE PUEBLA HUEJOTZINGO PUEBLA MÉXICO CP:74160"
            ],
            "tax_id": ["IAM010329NGA", "IAM010329NGA"]
        })
    return BASE_FIJA_DF

def _buscar_columnas(df):
    exactos_art  = {'artículo', 'articulo', 'art', 'codigo', 'código',
                    'codigoarticulo', 'códigoartículo', 'articuloerp'}
    exactos_desc = {'descripción', 'descripcion', 'desc', 'descripcionarticulo'}
    exactos_pais = {'paisorigen', 'paisdeorigen', 'pais', 'país',
                    'country', 'origen'}

    col_art = col_desc = col_pais = None
    prio_art = prio_desc = prio_pais = 99

    for col in df.columns:
        cc = str(col).strip().replace(' ', '').lower()

        if prio_art > 0 and cc in exactos_art:
            col_art, prio_art = col, 0
        elif prio_art > 1 and ('artículo' in cc or 'articulo' in cc):
            if cc.startswith('art') or cc in ('codigoarticulo', 'códigoartículo'):
                col_art, prio_art = col, 1

        if prio_desc > 0 and cc in exactos_desc:
            col_desc, prio_desc = col, 0
        elif prio_desc > 1 and ('descripción' in cc or 'descripcion' in cc):
            if cc.startswith('desc'):
                col_desc, prio_desc = col, 1

        if prio_pais > 0 and cc in exactos_pais:
            col_pais, prio_pais = col, 0
        elif prio_pais > 1 and ('pais' in cc or 'país' in cc):
            col_pais, prio_pais = col, 1

    return col_art, col_desc, col_pais

def cargar_base_dinamica(ruta_excel):
    df = None
    col_art = col_desc = col_pais = None
    for header_row in [1, 0, 2]:
        df_try = pd.read_excel(ruta_excel, header=header_row)
        ca, cd, cp = _buscar_columnas(df_try)
        if ca and cd and cp:
            df, col_art, col_desc, col_pais = df_try, ca, cd, cp
            break

    if df is None or not col_art or not col_desc or not col_pais:
        df_err = pd.read_excel(ruta_excel, header=0)
        raise ValueError(
            f"El Excel debe tener columnas: 'Artículo', 'Descripción', 'Pais Origen'.\n"
            f"Encontradas: {list(df_err.columns)}"
        )
    df = df.rename(columns={col_art: 'codigo_articulo',
                             col_desc: 'descripcion_articulo',
                             col_pais: 'pais_origen'})
    df['codigo_articulo'] = (
        df['codigo_articulo']
        .astype(str)
        .str.strip()
        .str.replace(r'\.0$', '', regex=True)
        .str.upper()
    )
    df['descripcion_articulo'] = df['descripcion_articulo'].astype(str).str.strip()
    df['pais_origen']          = df['pais_origen'].astype(str).str.strip().str.upper()

    df = df[df['codigo_articulo'].str.len() > 0]
    df = df[df['codigo_articulo'] != 'NAN']

    construir_indice_bd(df)
    return df

# =====================================================================
# PREPROCESAMIENTO DE IMAGEN
# =====================================================================

def _corregir_rotacion_exif(img):
    try:
        from PIL import ExifTags
        exif_data = img._getexif()
        if exif_data:
            for tag_id, val in exif_data.items():
                if ExifTags.TAGS.get(tag_id) == 'Orientation':
                    rotaciones = {3: 180, 6: 270, 8: 90}
                    if val in rotaciones:
                        img = img.rotate(rotaciones[val], expand=True)
                    break
    except Exception:
        pass
    return img

def _upscale(img, min_width=1500):
    w, h = img.size
    if w < min_width:
        factor = min_width / w
        img = img.resize((int(w * factor), int(h * factor)), Image.LANCZOS)
    return img

def _binarizar_adaptativo(img_gris):
    arr = np.array(img_gris)
    if _CV2_DISPONIBLE:
        bin_arr = cv2.adaptiveThreshold(
            arr, 255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY, 31, 10
        )
        if arr.mean() < 100:
            bin_arr = cv2.bitwise_not(bin_arr)
        return Image.fromarray(bin_arr)
    media = int(arr.mean())
    umbral = max(80, min(200, media - 20))
    return img_gris.point(lambda p: 255 if p > umbral else 0)

def _generar_variantes(img_original):
    variantes = []

    gris = img_original.convert('L')
    gris_up = _upscale(gris)
    variantes.append(_binarizar_adaptativo(gris_up))

    realzada = ImageEnhance.Contrast(gris_up).enhance(1.5)
    variantes.append(realzada)

    if img_original.mode in ('RGB', 'RGBA'):
        arr = np.array(img_original.convert('RGB'))
        stds = [arr[:, :, c].std() for c in range(3)]
        mejor_c = int(max(range(3), key=lambda c: stds[c]))
        canal_img = Image.fromarray(arr[:, :, mejor_c])
        variantes.append(_upscale(canal_img))

    if _CV2_DISPONIBLE:
        arr_gris = np.array(gris_up)
        denoised = cv2.fastNlMeansDenoising(arr_gris, h=10)
        variantes.append(Image.fromarray(denoised))

    return variantes

def preprocesar_imagen(img: Image.Image) -> Image.Image:
    return _binarizar_adaptativo(_upscale(img.convert('L')))

# =====================================================================
# DETECCIÓN QR / CÓDIGOS DE BARRAS
# =====================================================================
def _leer_barcodes(img_pil):
    """Devuelve string con valores decodificados de QR/barcodes, uno por línea."""
    if not _PYZBAR_DISPONIBLE:
        return ""
    try:
        decoded = _pyzbar_lib.decode(img_pil)
        valores = []
        for obj in decoded:
            try:
                valores.append(obj.data.decode('utf-8', errors='replace'))
            except Exception:
                pass
        return "\n".join(valores)
    except Exception:
        return ""

# =====================================================================
# EXTRACCIÓN DE TEXTO
# =====================================================================
PSM_MODES = [
    '--psm 6 --oem 3',
    '--psm 4 --oem 3',
    '--psm 11 --oem 3',
    '--psm 3 --oem 3',
]

def _ocr_imagen(img, config='--psm 6 --oem 3'):
    try:
        return _pytesseract.image_to_string(img, lang='spa+eng', config=config)
    except Exception:
        return _pytesseract.image_to_string(img, lang='eng', config=config)

def _score_texto(texto, df_dinamica):
    if df_dinamica is None or not _INDICE_BD:
        return len(texto.strip())
    texto_limpio = limpiar_texto_ocr(texto.upper())
    tokens = re.findall(r'[A-Z0-9][A-Z0-9\-\.]{2,40}', texto_limpio)
    matches = sum(1 for t in tokens if t.rstrip('.') in _INDICE_BD)
    return matches * 2000 + len(texto.strip())

def _mejor_rotacion(img, df_dinamica):
    """
    Prueba rotaciones 0, 90, 180, 270 grados. Devuelve la imagen con mayor
    _score_texto para que la Fase 2 del OCR parta de la orientación correcta.
    """
    mejor_img = img
    mejor_score = -1
    for angulo in (0, 90, 180, 270):
        img_rot = img.rotate(angulo, expand=True) if angulo != 0 else img
        variantes = _generar_variantes(img_rot)
        for img_var in variantes:
            try:
                texto = _ocr_imagen(img_var, '--psm 6 --oem 3')
                score = _score_texto(texto, df_dinamica)
                if score > mejor_score:
                    mejor_score = score
                    mejor_img = img_rot
            except Exception:
                continue
    return mejor_img

def extraer_texto_imagen(ruta, df_dinamica=None):
    """
    Estrategia en 2 fases + rotación automática + barcode pre-scan.
    """
    if not TESSERACT_DISPONIBLE:
        raise RuntimeError("TESSERACT_FALTANTE")

    img = Image.open(ruta)
    img = _corregir_rotacion_exif(img)

    barcode_text = _leer_barcodes(img)

    variantes = _generar_variantes(img)

    mejor_texto = ""
    mejor_score = -1
    UMBRAL_BUENO = 2000

    # Fase 1: PSM 6
    for img_var in variantes:
        try:
            texto = _ocr_imagen(img_var, '--psm 6 --oem 3')
        except Exception:
            continue
        if not texto.strip():
            continue
        score = _score_texto(texto, df_dinamica)
        if score > mejor_score:
            mejor_score = score
            mejor_texto = texto
        if mejor_score >= UMBRAL_BUENO:
            resultado = mejor_texto
            if barcode_text:
                resultado = barcode_text + "\n" + resultado
            return resultado

    if mejor_score < 100:
        img = _mejor_rotacion(img, df_dinamica)
        variantes = _generar_variantes(img)

    # Fase 2: modos PSM adicionales
    if mejor_score < UMBRAL_BUENO:
        for img_var in variantes:
            for psm in ('--psm 11 --oem 3', '--psm 4 --oem 3', '--psm 3 --oem 3'):
                try:
                    texto = _ocr_imagen(img_var, psm)
                except Exception:
                    continue
                if not texto.strip():
                    continue
                score = _score_texto(texto, df_dinamica)
                if score > mejor_score:
                    mejor_score = score
                    mejor_texto = texto
                if mejor_score >= UMBRAL_BUENO:
                    resultado = mejor_texto
                    if barcode_text:
                        resultado = barcode_text + "\n" + resultado
                    return resultado

    resultado = mejor_texto
    if barcode_text:
        resultado = barcode_text + "\n" + resultado
    return resultado

# Multi-página PDF con índice por página
_TEXTO_POR_PAGINA = {}   # {page_num (0-based): text}

def extraer_texto_pdf(ruta):
    global _TEXTO_POR_PAGINA
    _TEXTO_POR_PAGINA = {}
    texto_completo = ""
    try:
        with pdfplumber.open(ruta) as pdf:
            for i, pagina in enumerate(pdf.pages):
                t = pagina.extract_text() or ""
                _TEXTO_POR_PAGINA[i] = t
                if t:
                    texto_completo += t + "\n"
        if len(texto_completo.strip()) > 30:
            return texto_completo
    except Exception:
        pass
    if not TESSERACT_DISPONIBLE:
        raise RuntimeError("PDF escaneado requiere Tesseract. Instala pytesseract y Tesseract OCR.")
    try:
        import fitz
        doc = fitz.open(ruta)
        _TEXTO_POR_PAGINA = {}
        texto_completo = ""
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=300)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            t = _pytesseract.image_to_string(preprocesar_imagen(img), lang='spa+eng')
            _TEXTO_POR_PAGINA[i] = t
            texto_completo += t + "\n"
        doc.close()
    except ImportError:
        raise RuntimeError("Instala PyMuPDF: pip install PyMuPDF")
    return texto_completo

def extraer_texto_excel(ruta):
    df = pd.read_excel(ruta)
    return df.to_string()

def extraer_texto(ruta, df_dinamica=None):
    ext = os.path.splitext(ruta)[1].lower()
    if ext in ('.png', '.jpg', '.jpeg', '.tiff', '.bmp', '.webp'):
        return extraer_texto_imagen(ruta, df_dinamica)
    elif ext == '.pdf':
        return extraer_texto_pdf(ruta)
    elif ext in ('.xlsx', '.xls', '.csv'):
        return extraer_texto_excel(ruta)
    raise ValueError(f"Formato '{ext}' no soportado")

# =====================================================================
# BÚSQUEDA DE CÓDIGOS EN TEXTO
# =====================================================================
SUFIJOS_IGNORAR = ('-EURO', '-EUR', '-PIEZA', '-PCS', '-PC', '-KIT')

def limpiar_texto_ocr(texto):
    texto = texto.replace('§', '6').replace('°', '0')
    texto = texto.replace('\x00', '').replace('', '')
    texto = re.sub(r'\$(?=[A-Z0-9])', '6', texto)
    texto = re.sub(r'(?<=[A-Z0-9])\|(?=[A-Z0-9])', '1', texto)
    texto = re.sub(r'(?<!\w)\|(?=[A-Z0-9])', 'I', texto)
    texto = texto.replace('©', 'C').replace('¢', 'C').replace('(C)', 'C')
    for acent, base in [('Ó','O'),('Á','A'),('É','E'),('Í','I'),('Ú','U'),('Ñ','N')]:
        texto = texto.replace(acent, base)
    texto = re.sub(
        r'(?:CODIGO|CODE|PRODUCT[O]?)\s*:\s*([A-Z0-9]+)\s+([A-Z0-9])',
        lambda m: m.group(0).split(':')[0] + ': ' + m.group(1) + m.group(2),
        texto
    )
    for _ in range(4):
        texto = re.sub(r'(\d{2,})\s+(\d{3,})', r'\1\2', texto)
        texto = re.sub(
            r'(?<![A-Z0-9])([A-Z0-9])[ \t\r\n]+([A-Z][A-Z0-9\-]{3,})',
            r'\1\2', texto
        )
        texto = re.sub(
            r'(?<![A-Z0-9])([A-Z0-9])[ \t\r\n]+([0-9][A-Z0-9\-]{3,})',
            r'\1\2', texto
        )
    return texto

def _variantes_token(token):
    variantes = {token}
    pares = [
        ('O', '0'), ('0', 'O'),
        ('I', '1'), ('1', 'I'), ('L', '1'),
        ('S', '5'), ('5', 'S'),
        ('B', '8'), ('8', 'B'),
        ('Z', '2'), ('2', 'Z'),
        ('G', '6'),
    ]
    for orig, dest in pares:
        if orig in token:
            variantes.add(token.replace(orig, dest))
    return variantes

_INDICE_BD = {}

def construir_indice_bd(df_dinamica):
    global _INDICE_BD
    _INDICE_BD = {}
    for cod in df_dinamica['codigo_articulo'].values:
        cod_str = str(cod).strip().upper()
        if re.match(r'^\d+\.0$', cod_str):
            cod_str = cod_str[:-2]
        if not cod_str or cod_str == 'NAN':
            continue
        _INDICE_BD[cod_str] = cod_str
        for sfx in SUFIJOS_IGNORAR:
            _INDICE_BD[cod_str + sfx] = cod_str
            if cod_str.endswith(sfx):
                _INDICE_BD[cod_str[:-len(sfx)]] = cod_str

def buscar_codigos_en_texto(texto, df_dinamica):
    if not _INDICE_BD:
        construir_indice_bd(df_dinamica)

    texto_limpio = limpiar_texto_ocr(texto.upper())
    encontrados = []
    seen_bd = set()
    tokens = re.findall(r'[A-Z0-9][A-Z0-9\-\.]{2,40}', texto_limpio)
    tokens_no_match = []

    for token in tokens:
        token_clean = token.rstrip('.')
        encontrado_var = False
        for variante in _variantes_token(token_clean):
            if variante in _INDICE_BD:
                cod_bd = _INDICE_BD[variante]
                if cod_bd not in seen_bd:
                    seen_bd.add(cod_bd)
                    encontrados.append(cod_bd)
                encontrado_var = True
                break
        if not encontrado_var:
            tokens_no_match.append(token_clean)

    for i in range(len(tokens) - 1):
        t1 = tokens[i].rstrip('.')
        t2 = tokens[i + 1].rstrip('.')
        for combinado in (t1 + t2, t1 + '-' + t2):
            for variante in _variantes_token(combinado):
                if variante in _INDICE_BD:
                    cod_bd = _INDICE_BD[variante]
                    if cod_bd not in seen_bd:
                        seen_bd.add(cod_bd)
                        encontrados.append(cod_bd)
                    break

    try:
        ruta_debug = os.path.join(REPORTES_DIR, 'debug_busqueda.txt')
        claves_muestra = list(_INDICE_BD.keys())[:20]
        tokens_muestra = tokens[:40]
        with open(ruta_debug, 'w', encoding='utf-8') as dbg:
            dbg.write("═══ DIAGNÓSTICO DE BÚSQUEDA ═══\n\n")
            dbg.write(f"Tamaño del índice BD: {len(_INDICE_BD):,} claves\n\n")
            dbg.write("── Primeras 20 claves del índice ──\n")
            for k in claves_muestra:
                dbg.write(f"  {repr(k)} → {repr(_INDICE_BD[k])}\n")
            dbg.write(f"\n── Primeros 40 tokens extraídos del OCR ──\n")
            for t in tokens_muestra:
                estado = "✅ MATCH" if t in _INDICE_BD else "✗"
                dbg.write(f"  {repr(t):45s} {estado}\n")
            dbg.write(f"\n── CÓDIGOS ENCONTRADOS ({len(encontrados)}) ──\n")
            for c in encontrados:
                dbg.write(f"  {c}\n")
            if not encontrados:
                dbg.write("  (ninguno)\n")
            dbg.write(f"\n── Tokens SIN match (primeros 60) ──\n")
            for t in tokens_no_match[:60]:
                dbg.write(f"  {repr(t)}\n")
            dbg.write("\n── Texto limpio (primeros 2000 caracteres) ──\n")
            dbg.write(texto_limpio[:2000])
    except Exception:
        pass

    return encontrados

# =====================================================================
# PARSER — campos globales de la hoja
# =====================================================================
def normalizar(t):
    return re.sub(r'\s+', ' ', t).strip().upper()

def _norm_empresa(s):
    s = re.sub(r'[.,;]', ' ', s.upper())
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def extraer_empresa(texto):
    patrones = [
        r'i[mn]portador[:\s]+([^\n]+)',
        r'i[mn]?portador[:\s]+([^\n]+)',
        r'importado\s+por[:\s]+([^\n]+)',
        r'importer[:\s]+([^\n]+)',
        r'empresa[:\s]+([^\n]+)',
        r'razón\s+social[:\s]+([^\n]+)',
        r'razon\s+social[:\s]+([^\n]+)',
    ]
    for pat in patrones:
        m = re.search(pat, texto, re.IGNORECASE)
        if m:
            val = normalizar(m.group(1))
            if len(val) > 10:
                return val
    return None

def extraer_direccion(texto):
    palabras_vistas = set()
    fragmentos = []

    m_label = re.search(
        r'direcci[oó]n[:\s]+(.+?)(?=\n(?:RFC|TAX|HECHO|MADE|CODIGO|$))',
        texto, re.IGNORECASE | re.DOTALL
    )
    if m_label:
        bloque = m_label.group(1)
        for linea in bloque.split('\n'):
            norm = normalizar(linea)
            if len(norm) > 5:
                nuevas = [w for w in norm.split() if w not in palabras_vistas]
                if nuevas:
                    palabras_vistas.update(nuevas)
                    fragmentos.extend(nuevas)
        if fragmentos:
            return ' '.join(fragmentos)

    for linea in texto.split('\n'):
        if re.search(
            r'(calle|circuito|parque\s*industrial|huejotzingo|puebla|antu|lote\s*\d|manzana)',
            linea, re.IGNORECASE
        ):
            norm = normalizar(linea)
            if len(norm) > 10:
                nuevas = [w for w in norm.split() if w not in palabras_vistas]
                if nuevas:
                    palabras_vistas.update(nuevas)
                    fragmentos.extend(nuevas)
    return ' '.join(fragmentos) if fragmentos else None

def _normalizar_rfc(raw):
    rfc = re.sub(r'[\s\-\.]', '', raw)
    rfc = re.sub(r'^1([A-Z]{2})', r'I\1', rfc)
    if len(rfc) >= 9:
        rfc = rfc[:3] + rfc[3:9].replace('O', '0') + rfc[9:]
    return rfc

def _recortar_rfc(rfc_norm):
    m = re.match(r'([A-Z]{3,4}[0-9]{6}[A-Z0-9]{3})', rfc_norm)
    return m.group(1) if m else None

def extraer_tax_id(texto):
    tu = texto.upper()
    tu = re.sub(r"['''‚`\|](?=[A-Z]{2}[\-\. ]?[0-9])", 'I', tu)

    _RFC_PAT = r'([A-Z1][A-Z]{2,3}[\-\. ]?[0-9O]{6}[\-\. ]?[A-Z0-9]{3})'

    etiquetas_rfc = (
        r'R\.?[EF]\.?[CG]\.?'
        r'|TAX\s*[:\-]?\s*ID'
        r'|FISCAL'
        r'|R\s*F\s*C'
    )
    m_label = re.search(
        r'(?:' + etiquetas_rfc + r')[\s:\.\-]{0,10}' + _RFC_PAT,
        tu, re.DOTALL
    )
    if m_label:
        raw = m_label.group(1).strip()
        if _recortar_rfc(_normalizar_rfc(raw)):
            return raw

    patron_guion = re.compile(r'\b([A-Z1][A-Z]{2,3})-([0-9O]{6})-([A-Z0-9]{3})\b')
    for m in patron_guion.finditer(tu):
        if _recortar_rfc(_normalizar_rfc(m.group(1) + m.group(2) + m.group(3))):
            return m.group(0)

    patron_espacio = re.compile(r'\b([A-Z]{3,4})\s([0-9O]{6})\s([A-Z0-9]{3})\b')
    for m in patron_espacio.finditer(tu):
        if _recortar_rfc(_normalizar_rfc(m.group(1) + m.group(2) + m.group(3))):
            return m.group(0)

    patron = re.compile(r'\b([A-Z]{3,4}[0-9O]{6}[A-Z0-9]{3})\b')
    for m in patron.finditer(tu):
        return m.group(1)

    return None

PAISES_ISO = {
    'CN': ['CHINA', 'CN'],
    'DE': ['ALEMANIA', 'GERMANY', 'DE'],
    'MX': ['MEXICO', 'MÉXICO', 'MX'],
    'US': ['USA', 'ESTADOS UNIDOS', 'UNITED STATES', 'US'],
    'JP': ['JAPON', 'JAPÓN', 'JAPAN', 'JP'],
    'BR': ['BRASIL', 'BRAZIL', 'BR'],
    'TW': ['TAIWAN', 'TW'],
    'TR': ['TURQUIA', 'TURQUÍA', 'TURKEY', 'TR'],
    'IN': ['INDIA', 'IN'],
    'AR': ['ARGENTINA', 'AR'],
    'IT': ['ITALIA', 'ITALY', 'IT'],
    'ES': ['ESPAÑA', 'SPAIN', 'ES'],
    'KR': ['COREA', 'KOREA', 'KR'],
}

def pais_iso_en_texto(texto_upper, codigo_iso):
    for termino in PAISES_ISO.get(codigo_iso, [codigo_iso]):
        if termino in texto_upper:
            return True
    return False

# =====================================================================
# VALIDACIONES
# =====================================================================
def _palabras_clave(s, min_len=5):
    return {w for w in re.sub(r'[^A-Z0-9 ]', ' ', s.upper()).split() if len(w) >= min_len}

def validar_empresa(empresa, df_fija):
    if not empresa:
        return False, "No se detectó empresa importadora en el texto"
    empresa_norm = _norm_empresa(empresa)
    for _, row in df_fija.iterrows():
        oficial_norm = _norm_empresa(str(row['empresa_importadora']))
        palabras_of  = _palabras_clave(oficial_norm)
        palabras_ext = _palabras_clave(empresa_norm)
        comunes = palabras_of & palabras_ext - {'MEXICO', 'MEXICO', 'DE', 'SA', 'CV'}
        if len(comunes) >= 2:
            return True, f"Cumple ({row['empresa_importadora']})"
    return False, f"Razón social no reconocida: {empresa[:60]}"

def validar_direccion(direccion, df_fija, empresa):
    if not direccion:
        return False, "No se detectó dirección en el texto"
    mejor_fila = None
    mejor_match = 0
    empresa_norm = _palabras_clave(_norm_empresa(empresa)) if empresa else set()
    for _, row in df_fija.iterrows():
        kw = _palabras_clave(_norm_empresa(str(row['empresa_importadora'])))
        score = len(empresa_norm & kw)
        if score > mejor_match:
            mejor_match, mejor_fila = score, row
    if mejor_fila is None:
        if not df_fija.empty:
            mejor_fila = df_fija.iloc[0]
        else:
            return False, "Base fija vacía"
    oficial = normalizar(str(mejor_fila['direccion_importadora']))
    kw_dir = _palabras_clave(oficial, min_len=6)
    kw_ext = _palabras_clave(direccion, min_len=6)
    comunes = kw_dir & kw_ext
    faltantes = kw_dir - kw_ext
    pct = len(comunes) / len(kw_dir) if kw_dir else 0

    m_cp = re.search(r'\b(\d{5})\b', oficial)
    cp_requerido = m_cp.group(1) if m_cp else None
    cp_presente = bool(cp_requerido and re.search(r'\b' + cp_requerido + r'\b', direccion))
    cp_error = cp_requerido and not cp_presente

    if pct >= 0.75 and not cp_error:
        return True, f"Cumple ({int(pct*100)}% coincidencia)"

    partes = []
    if pct < 0.75:
        partes.append(
            f"Dirección incompleta ({int(pct*100)}% coincidencia — mín. 75%). "
            f"Faltan: {', '.join(sorted(faltantes)[:6])}"
        )
    if cp_error:
        partes.append(f"Falta CP {cp_requerido} en la etiqueta")
    return False, " | ".join(partes)

def _edicion_distancia(a, b):
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a):
        curr = [i + 1]
        for j, cb in enumerate(b):
            curr.append(min(prev[j] + (ca != cb), prev[j+1] + 1, curr[j] + 1))
        prev = curr
    return prev[len(b)]

def validar_tax_id(tax_raw, df_fija, empresa):
    if not tax_raw:
        return False, "No se detectó RFC/Tax-ID en el texto"

    tax_raw = tax_raw.upper().strip()
    tax_norm = _recortar_rfc(_normalizar_rfc(tax_raw))
    if not tax_norm:
        return False, f"Formato inválido — Detectado: '{tax_raw}'"

    tiene_formato_incorrecto = bool(re.search(r'[\s\-\.]', tax_raw))

    for _, row in df_fija.iterrows():
        oficial = str(row['tax_id']).upper().strip()
        of_norm = _recortar_rfc(_normalizar_rfc(oficial)) or oficial

        if tax_norm == of_norm:
            if not tiene_formato_incorrecto:
                return True, f"Cumple ({oficial})"
            else:
                return False, (
                    f"Formato incorrecto — "
                    f"Detectado: '{tax_raw}' | "
                    f"Correcto: '{oficial}' (sin guiones ni espacios)"
                )

        if (len(tax_norm) >= 12 and len(of_norm) >= 12
                and tax_norm[:3] == of_norm[:3]
                and tax_norm[-3:] == of_norm[-3:]
                and _edicion_distancia(tax_norm, of_norm) <= 2):
            if not tiene_formato_incorrecto:
                return True, f"Cumple ({oficial}) [lectura OCR: '{tax_raw}']"
            else:
                return False, (
                    f"RFC con formato incorrecto — "
                    f"Detectado: '{tax_raw}' | Esperado: '{oficial}'"
                )

    ofics = ', '.join(df_fija['tax_id'].astype(str).tolist())
    return False, f"RFC no coincide — Detectado: '{tax_raw}' | Esperado: {ofics}"

# =====================================================================
# Validación de descripción real (advisory)
# =====================================================================
_PALABRAS_COMUNES = {
    'PARA', 'CON', 'SIN', 'LOS', 'LAS', 'DEL', 'ELA', 'UNA', 'UNO',
    'THE', 'FOR', 'AND', 'WITH', 'FROM', 'PART', 'TIPO', 'MARCA',
}

def _validar_descripcion_ocr(texto_up, cod, desc_bd):
    """
    Busca el código en texto_up, extrae ±300 chars de contexto y
    verifica qué fracción de palabras significativas (≥5 chars) de
    desc_bd aparecen en ese contexto.
    Devuelve (True/False/None, mensaje).
    None = no se pudo validar (código no encontrado en texto).
    """
    pos = texto_up.find(cod.upper())
    if pos < 0:
        return None, "Código no localizado en texto OCR"
    start = max(0, pos - 300)
    end   = min(len(texto_up), pos + len(cod) + 300)
    contexto = texto_up[start:end]

    palabras_bd = {
        w for w in re.sub(r'[^A-Z0-9 ]', ' ', desc_bd.upper()).split()
        if len(w) >= 5 and w not in _PALABRAS_COMUNES
    }
    if not palabras_bd:
        return None, "Descripción sin palabras validables"

    encontradas = sum(1 for w in palabras_bd if w in contexto)
    pct = encontradas / len(palabras_bd)

    if pct >= 0.5:
        return True, f"Descripción aprox. OK ({int(pct*100)}% palabras clave)"
    elif pct > 0:
        return False, f"Descripción parcial ({int(pct*100)}% — posible discrepancia)"
    else:
        return False, "Palabras clave de descripción no halladas cerca del código"

# =====================================================================
# Múltiples empresas importadoras
# =====================================================================
def _detectar_bloques_empresa(texto):
    """
    Encuentra TODAS las menciones de empresa en el texto.
    Devuelve lista de dicts {pos, empresa, rfc, direccion}.
    """
    patrones = [
        r'i[mn]portador[:\s]+([^\n]+)',
        r'importado\s+por[:\s]+([^\n]+)',
        r'importer[:\s]+([^\n]+)',
        r'empresa[:\s]+([^\n]+)',
        r'razón\s+social[:\s]+([^\n]+)',
        r'razon\s+social[:\s]+([^\n]+)',
    ]
    bloques = []
    visto_pos = set()
    for pat in patrones:
        for m in re.finditer(pat, texto, re.IGNORECASE):
            pos = m.start()
            if pos in visto_pos:
                continue
            val = normalizar(m.group(1))
            if len(val) <= 10:
                continue
            visto_pos.add(pos)
            contexto = texto[pos: pos + 500]
            rfc_bloque = extraer_tax_id(contexto)
            dir_bloque = extraer_direccion(contexto)
            bloques.append({
                'pos': pos,
                'empresa': val,
                'rfc': rfc_bloque,
                'direccion': dir_bloque,
            })
    bloques.sort(key=lambda b: b['pos'])

    def _son_misma_empresa(e1, e2):
        kw1 = _palabras_clave(_norm_empresa(e1), min_len=5)
        kw2 = _palabras_clave(_norm_empresa(e2), min_len=5)
        comunes = kw1 & kw2 - {'MEXICO', 'DE', 'SA', 'CV'}
        return len(comunes) >= 2

    bloques_distintos = []
    for b in bloques:
        if not any(_son_misma_empresa(b['empresa'], prev['empresa'])
                   for prev in bloques_distintos):
            bloques_distintos.append(b)
    return bloques_distintos

def _bloque_mas_cercano(bloques, pos_codigo):
    """Devuelve el bloque cuya posición sea la más cercana anterior al código."""
    mejor = None
    for b in bloques:
        if b['pos'] <= pos_codigo:
            mejor = b
        else:
            break
    return mejor or (bloques[0] if bloques else None)

# =====================================================================
# AUDITORÍA PRINCIPAL
# =====================================================================
def auditar_hoja(ruta, df_dinamica):
    """
    Extrae texto del archivo y audita TODOS los artículos encontrados.
    Devuelve (lista_por_codigo, campos_globales, texto_crudo).
    """
    texto    = extraer_texto(ruta, df_dinamica)
    texto_up = texto.upper()

    # Guardar texto OCR crudo
    try:
        ruta_ocr = os.path.join(REPORTES_DIR, 'ultimo_texto_ocr.txt')
        with open(ruta_ocr, 'w', encoding='utf-8') as f:
            f.write(f"Archivo: {os.path.basename(ruta)}\n")
            f.write("=" * 60 + "\n")
            f.write(texto)
    except Exception:
        pass

    # Campos globales
    empresa   = extraer_empresa(texto)
    direccion = extraer_direccion(texto)
    tax       = extraer_tax_id(texto)

    empresa, tax, direccion = aplicar_reglas(texto_up, empresa, tax, direccion)

    bloques_empresa = _detectar_bloques_empresa(texto)

    campos_globales = {
        'Empresa Importadora': (
            validar_empresa(empresa, BASE_FIJA_DF)
            if empresa
            else (False, "No se detectó empresa importadora en el texto")
        ),
        'Dirección': (
            validar_direccion(direccion, BASE_FIJA_DF, empresa)
            if direccion
            else (False, "No se detectó dirección en el texto")
        ),
        'Tax ID (RFC)': (
            validar_tax_id(tax, BASE_FIJA_DF, empresa)
            if tax
            else (False, "No se detectó RFC/Tax-ID en el texto")
        ),
    }

    codigos = buscar_codigos_en_texto(texto, df_dinamica)

    val_emp_global = campos_globales['Empresa Importadora']
    val_dir_global = campos_globales['Dirección']
    val_rfc_global = campos_globales['Tax ID (RFC)']

    por_codigo = []
    for cod in codigos:
        fila = df_dinamica[df_dinamica['codigo_articulo'].str.upper() == cod.upper()]
        if fila.empty:
            continue

        pais_bd = fila.iloc[0]['pais_origen'].upper()
        desc_bd = fila.iloc[0]['descripcion_articulo']

        # Determinar página del código
        pagina_cod = 1
        if _TEXTO_POR_PAGINA:
            for pnum, ptexto in _TEXTO_POR_PAGINA.items():
                if cod.upper() in ptexto.upper():
                    pagina_cod = pnum + 1
                    break

        # Si hay múltiples bloques, usar el más cercano
        if len(bloques_empresa) > 1:
            pos_en_texto = texto_up.find(cod.upper())
            bloque = _bloque_mas_cercano(bloques_empresa, pos_en_texto)
            if bloque:
                emp_uso = bloque['empresa']
                rfc_uso = bloque['rfc']
                dir_uso = bloque['direccion']
                val_emp = validar_empresa(emp_uso, BASE_FIJA_DF)
                val_dir = (validar_direccion(dir_uso, BASE_FIJA_DF, emp_uso)
                           if dir_uso else val_dir_global)
                val_rfc = (validar_tax_id(rfc_uso, BASE_FIJA_DF, emp_uso)
                           if rfc_uso else val_rfc_global)
            else:
                val_emp, val_dir, val_rfc = val_emp_global, val_dir_global, val_rfc_global
        else:
            val_emp, val_dir, val_rfc = val_emp_global, val_dir_global, val_rfc_global

        pais_ok = pais_iso_en_texto(texto_up, pais_bd)
        val_pais = (True, f"Cumple ({pais_bd})") if pais_ok \
                   else (False, f"País '{pais_bd}' no encontrado en etiqueta")

        val_desc_result, val_desc_msg = _validar_descripcion_ocr(texto_up, cod, desc_bd)
        if val_desc_result is None:
            val_desc = (True, desc_bd)
            val_desc_advertencia = False
        else:
            val_desc = (val_desc_result, val_desc_msg)
            val_desc_advertencia = not val_desc_result

        ok_total = val_pais[0] and val_emp[0] and val_rfc[0]

        por_codigo.append({
            'codigo':            cod,
            'desc_bd':           desc_bd,
            'pais_bd':           pais_bd,
            'val_pais':          val_pais,
            'val_desc':          val_desc,
            'val_desc_adv':      val_desc_advertencia,
            'val_emp':           val_emp,
            'val_dir':           val_dir,
            'val_rfc':           val_rfc,
            'ok_total':          ok_total,
            'pagina':            pagina_cod,
        })

    return por_codigo, campos_globales, texto

# =====================================================================
# GENERACIÓN DE REPORTES — HTML + Excel (devuelve bytes, no escribe disco)
# =====================================================================
def generar_reporte(por_codigo, campos_globales, nombre_archivo, texto_crudo) -> tuple:
    """Returns (html_str: str, excel_bytes: bytes)."""
    ts         = datetime.now().strftime('%Y%m%d_%H%M%S')
    ts_legible = datetime.now().strftime('%d/%m/%Y  %H:%M:%S')

    total_arts   = len(por_codigo)
    arts_ok      = sum(1 for r in por_codigo if r['ok_total'])
    glob_ok      = sum(1 for ok, _ in campos_globales.values() if ok)
    glob_total   = len(campos_globales)
    pct_arts     = int(arts_ok / total_arts * 100) if total_arts else 0
    color_pct    = '#27ae60' if pct_arts == 100 else '#e67e22' if pct_arts >= 50 else '#e74c3c'

    def _celda(ok, msg, es_advertencia=False):
        if ok:
            return '<span style="color:#27ae60;font-size:1rem">✅</span>'
        ico   = '⚠️' if es_advertencia else '❌'
        color = '#e67e22' if es_advertencia else '#c0392b'
        msg_html = msg.replace("'", "&#39;").replace('<', '&lt;').replace('>', '&gt;')
        return (
            f'<span style="color:{color};font-size:1rem">{ico}</span>'
            f'<div style="color:{color};font-size:.70rem;margin-top:3px;line-height:1.3">{msg_html}</div>'
        )

    filas_arts = ""
    for r in por_codigo:
        bg_row     = "#eafaf1" if r['ok_total'] else "#fdedec"
        icono      = "✅" if r['ok_total'] else "❌"
        desc_corta = r['desc_bd'][:55] + ('…' if len(r['desc_bd']) > 55 else '')
        pagina_str = str(r.get('pagina', ''))
        filas_arts += f"""
        <tr style="background:{bg_row}">
          <td style="padding:7px 10px;font-family:monospace;font-weight:700;white-space:nowrap">{r['codigo']}</td>
          <td style="padding:7px 10px;font-size:.80rem;color:#444">{desc_corta}</td>
          <td style="padding:7px 10px;text-align:center;font-size:.80rem;color:#666">{pagina_str}</td>
          <td style="padding:7px 10px;font-size:.82rem">{_celda(r['val_pais'][0], r['val_pais'][1])}</td>
          <td style="padding:7px 10px">{_celda(r['val_emp'][0], r['val_emp'][1])}</td>
          <td style="padding:7px 10px">{_celda(r['val_rfc'][0], r['val_rfc'][1])}</td>
          <td style="padding:7px 10px">{_celda(r['val_dir'][0], r['val_dir'][1], es_advertencia=True)}</td>
          <td style="padding:7px 10px">{_celda(r['val_desc'][0], r['val_desc'][1], es_advertencia=r.get('val_desc_adv', False))}</td>
          <td style="padding:7px 10px;text-align:center;font-weight:700;font-size:1rem">{icono}</td>
        </tr>"""

    filas_glob = ""
    for campo, (ok, motivo) in campos_globales.items():
        bg  = "#eafaf1" if ok else "#fdedec"
        ico = "✅" if ok else "❌"
        filas_glob += f"""
        <tr style="background:{bg}">
          <td style="padding:8px 14px;font-weight:600">{campo}</td>
          <td style="padding:8px 14px;text-align:center;font-weight:700">{ico} {'CUMPLE' if ok else 'NO CUMPLE'}</td>
          <td style="padding:8px 14px;color:#555;font-size:.85rem">{motivo}</td>
        </tr>"""

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <title>Auditoría — {nombre_archivo}</title>
  <style>
    *{{box-sizing:border-box;margin:0;padding:0}}
    body{{font-family:'Segoe UI',Arial,sans-serif;background:#f0f2f5}}
    .wrap{{max-width:1400px;margin:28px auto;background:#fff;border-radius:10px;
           box-shadow:0 4px 20px rgba(0,0,0,.12);overflow:hidden}}
    header{{background:linear-gradient(135deg,#1a2e4a,#2e4a6e);padding:24px 36px;color:#fff}}
    header h1{{font-size:1.4rem}}
    header p{{margin-top:6px;opacity:.8;font-size:.88rem}}
    .scores{{display:flex;gap:0;border-bottom:1px solid #eee}}
    .score{{flex:1;padding:18px 10px;text-align:center;border-right:1px solid #eee}}
    .score:last-child{{border-right:none}}
    .score .num{{font-size:2rem;font-weight:700}}
    .score .lbl{{font-size:.78rem;color:#888;margin-top:4px}}
    .bar-wrap{{height:8px;background:#e8e8e8;margin:0 36px 0}}
    .bar{{height:8px;background:{color_pct};width:{pct_arts}%}}
    .sec-title{{padding:16px 36px 6px;font-size:.8rem;text-transform:uppercase;
                letter-spacing:1px;color:#888;font-weight:700;border-top:1px solid #f0f0f0;margin-top:10px}}
    table{{width:100%;border-collapse:collapse}}
    thead th{{background:#1a2e4a;color:#fff;padding:10px 12px;
              text-align:left;font-size:.82rem}}
    tbody tr:hover{{filter:brightness(.97)}}
    tbody td{{border-bottom:1px solid #f0f0f0;font-size:.85rem}}
    .actions{{display:flex;gap:12px;padding:18px 36px 24px;justify-content:flex-end}}
    .btn{{padding:10px 22px;border:none;border-radius:6px;font-size:.88rem;
          font-weight:700;cursor:pointer;text-decoration:none;display:inline-flex;
          align-items:center;gap:8px}}
    .btn-pdf{{background:#c0392b;color:#fff}}
    .footer{{padding:12px 36px;background:#f8f9fa;font-size:.75rem;color:#aaa;text-align:center;
             border-top:1px solid #eee}}
    @media print{{
      .actions{{display:none!important}}
      body{{background:#fff}}
      .wrap{{box-shadow:none;margin:0;border-radius:0}}
      thead th,tbody tr{{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
      .bar{{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    }}
  </style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>📋 Reporte de Auditoría — Hoja de Etiquetas</h1>
    <p>Archivo: <strong>{nombre_archivo}</strong> &nbsp;|&nbsp; Fecha: {ts_legible}</p>
  </header>

  <div class="scores">
    <div class="score">
      <div class="num" style="color:{color_pct}">{pct_arts}%</div>
      <div class="lbl">Artículos correctos</div>
    </div>
    <div class="score">
      <div class="num" style="color:#27ae60">{arts_ok}</div>
      <div class="lbl">Artículos OK</div>
    </div>
    <div class="score">
      <div class="num" style="color:#e74c3c">{total_arts - arts_ok}</div>
      <div class="lbl">Con error</div>
    </div>
    <div class="score">
      <div class="num">{total_arts}</div>
      <div class="lbl">Total artículos</div>
    </div>
    <div class="score">
      <div class="num" style="color:{'#27ae60' if glob_ok==glob_total else '#e74c3c'}">{glob_ok}/{glob_total}</div>
      <div class="lbl">Campos empresa OK</div>
    </div>
  </div>
  <div class="bar-wrap"><div class="bar"></div></div>

  <div class="sec-title">Artículos auditados ({total_arts})</div>
  <table>
    <thead>
      <tr>
        <th style="width:11%">Código</th>
        <th style="width:18%">Descripción (catálogo)</th>
        <th style="width:4%;text-align:center">Pág.</th>
        <th style="width:13%">País Origen</th>
        <th style="width:13%">Empresa Importadora</th>
        <th style="width:15%">RFC / Tax-ID</th>
        <th style="width:10%">Dirección</th>
        <th style="width:11%">Descripción OCR</th>
        <th style="width:5%;text-align:center">Estado</th>
      </tr>
    </thead>
    <tbody>{filas_arts}</tbody>
  </table>

  <div class="sec-title">Datos de empresa importadora (campos comunes a toda la hoja)</div>
  <table>
    <thead>
      <tr>
        <th style="width:25%">Campo</th>
        <th style="width:18%">Estado</th>
        <th>Detalle</th>
      </tr>
    </thead>
    <tbody>{filas_glob}</tbody>
  </table>

  <div class="actions">
    <button class="btn btn-pdf" onclick="window.print()">🖨️ Imprimir / Guardar PDF</button>
  </div>
  <div class="footer">Auditoría de Etiquetas para Importaciones v3.0 — Generado automáticamente</div>
</div>
</body>
</html>"""

    # ---- Excel ----
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Artículos"

    az  = PatternFill("solid", fgColor="1A2E4A")
    vrd = PatternFill("solid", fgColor="EAFAF1")
    roj = PatternFill("solid", fgColor="FDEDEC")
    grs = PatternFill("solid", fgColor="F0F2F5")
    borde = Border(
        left=Side(style='thin', color='CCCCCC'), right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),  bottom=Side(style='thin', color='CCCCCC')
    )

    def _cell(ws, row, col, val, fill=None, bold=False, center=False, sz=10):
        c = ws.cell(row=row, column=col, value=val)
        if fill: c.fill = fill
        c.font = Font(bold=bold, color='FFFFFF' if fill == az else '000000', size=sz)
        c.alignment = Alignment(horizontal='center' if center else 'left',
                                vertical='center', wrap_text=True)
        c.border = borde
        return c

    ws.merge_cells('A1:I1')
    _cell(ws, 1, 1, f"REPORTE DE AUDITORÍA — {nombre_archivo}", az, bold=True, sz=13, center=True)
    ws.row_dimensions[1].height = 28

    ws.merge_cells('A2:I2')
    _cell(ws, 2, 1, f"Fecha: {ts_legible}   |   Artículos OK: {arts_ok}/{total_arts} ({pct_arts}%)",
          grs, center=True)

    hdrs = ['Código', 'Descripción (catálogo)', 'Pág.', 'País Origen',
            'Importador', 'RFC', 'Dirección', 'Desc. OCR', 'Estado']
    for c, h in enumerate(hdrs, 1):
        _cell(ws, 4, c, h, az, bold=True, center=True)
    ws.row_dimensions[4].height = 22

    for i, r in enumerate(por_codigo, 5):
        fill = vrd if r['ok_total'] else roj
        ic_p = '✅' if r['val_pais'][0] else '❌'
        ic_e = '✅' if r['val_emp'][0]  else '❌'
        ic_r = '✅' if r['val_rfc'][0]  else '❌'
        ic_d = '✅' if r['val_dir'][0]  else '⚠'
        ic_desc = '✅' if r['val_desc'][0] else ('⚠' if r.get('val_desc_adv') else '❌')
        vals = [
            r['codigo'],
            r['desc_bd'],
            str(r.get('pagina', '')),
            f"{ic_p} {r['val_pais'][1]}",
            '✅ Cumple' if r['val_emp'][0] else f"❌ {r['val_emp'][1]}",
            f"{ic_r} {r['val_rfc'][1]}",
            '✅ Cumple' if r['val_dir'][0] else f"⚠ {r['val_dir'][1]}",
            f"{ic_desc} {r['val_desc'][1]}",
            '✅ OK' if r['ok_total'] else '❌ Error',
        ]
        for c, v in enumerate(vals, 1):
            _cell(ws, i, c, v, fill, bold=(c == 1 or c == 9))
        ws.row_dimensions[i].height = 30 if not r['ok_total'] else 18

    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 38
    ws.column_dimensions['C'].width = 6
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 32
    ws.column_dimensions['F'].width = 52
    ws.column_dimensions['G'].width = 38
    ws.column_dimensions['H'].width = 35
    ws.column_dimensions['I'].width = 10

    ws2 = wb.create_sheet("Texto OCR")
    ws2['A1'] = "TEXTO EXTRAÍDO POR OCR"
    ws2['A1'].font = Font(bold=True, size=12)
    ws2['A2'] = texto_crudo
    ws2['A2'].alignment = Alignment(wrap_text=True, vertical='top')
    ws2.column_dimensions['A'].width = 120
    ws2.row_dimensions[2].height    = 400

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return html, buf.read()

# =====================================================================
# HISTORIAL
# =====================================================================
def guardar_historial(nombre_archivo, por_codigo, campos_globales, ruta_html):
    historial = []
    if os.path.exists(HISTORIAL_PATH):
        with open(HISTORIAL_PATH, 'r', encoding='utf-8') as f:
            try: historial = json.load(f)
            except: pass

    total   = len(por_codigo)
    ok      = sum(1 for r in por_codigo if r['ok_total'])
    glob_ok = sum(1 for v, _ in campos_globales.values() if v)
    rfc_ok  = campos_globales.get('Tax ID (RFC)', (False,))[0]
    dir_ok  = campos_globales.get('Dirección', (False,))[0]

    historial.insert(0, {
        "fecha":            datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "archivo":          nombre_archivo,
        "articulos_ok":     ok,
        "articulos_total":  total,
        "empresa_ok":       glob_ok == len(campos_globales),
        "rfc_ok":           bool(rfc_ok),
        "dir_ok":           bool(dir_ok),
        "pct":              int(ok / total * 100) if total else 0,
        "pct_articulos":    int(ok / total * 100) if total else 0,
        "reporte":          ruta_html,
    })
    historial = historial[:200]
    with open(HISTORIAL_PATH, 'w', encoding='utf-8') as f:
        json.dump(historial, f, ensure_ascii=False, indent=2)
    return historial

# =====================================================================
# COLOR CONSTANTS (kept for compatibility — harmless)
# =====================================================================
COLOR_BG     = "#f0f2f5"
COLOR_HDR    = "#1a2e4a"
COLOR_BTN    = "#2e6da4"
COLOR_OK     = "#d4efdf"
COLOR_FAIL   = "#fadbd8"
COLOR_WARN   = "#fdebd0"

# =====================================================================
# STREAMLIT UI
# =====================================================================
import streamlit as st

st.set_page_config(
    page_title="Auditoría de Etiquetas — Importaciones",
    page_icon="🔍",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Session state init
for key, val in [
    ('df_dinamica', None),
    ('base_fija_cargada', False),
    ('resultados', None),        # (por_codigo, campos_globales, texto, nombre_archivo)
    ('html_bytes', None),
    ('xlsx_bytes', None),
    ('ocr_texto', ''),
    ('reglas_sesion', {}),       # rules for this session (merged with file rules)
]:
    if key not in st.session_state:
        st.session_state[key] = val

# ── Sidebar ──
with st.sidebar:
    st.markdown("### ⚙️ Bases de Datos")

    # Base dinámica
    st.markdown("**Base Dinámica (artículos)**")
    file_din = st.file_uploader("Excel del ERP (Artículo / Descripción / País Origen)",
                                 type=['xlsx', 'xls', 'csv'], key='uploader_din')
    if file_din is not None:
        try:
            ruta_tmp = _guardar_temp(file_din)
            df = cargar_base_dinamica(ruta_tmp)
            st.session_state.df_dinamica = df
            st.success(f"✅ {file_din.name} — {len(df):,} artículos")
            os.unlink(ruta_tmp)
        except Exception as e:
            st.error(f"Error: {e}")
    elif st.session_state.df_dinamica is not None:
        st.success(f"✅ Base cargada — {len(st.session_state.df_dinamica):,} artículos")
    else:
        st.warning("⚠️ Carga la base dinámica para auditar")

    st.divider()

    # Base fija
    st.markdown("**Base Fija (empresas importadoras)**")
    file_fija = st.file_uploader("Excel de empresas (opcional)",
                                  type=['xlsx', 'xls'], key='uploader_fija')
    if file_fija is not None:
        try:
            ruta_tmp = _guardar_temp(file_fija)
            cargar_base_fija(ruta_tmp)
            st.session_state.base_fija_cargada = True
            st.success(f"✅ {file_fija.name}")
            os.unlink(ruta_tmp)
        except Exception as e:
            st.error(f"Error: {e}")
    else:
        if not st.session_state.base_fija_cargada:
            cargar_base_fija()  # load defaults
            st.info("ℹ️ Usando base fija por defecto")

    st.divider()

    # Tesseract status
    if TESSERACT_DISPONIBLE:
        st.success("✅ Tesseract OCR activo")
    else:
        st.warning("⚠️ Tesseract no detectado — solo PDF digital y Excel")

    st.divider()

    # Provider rules import/export
    st.markdown("**👥 Reglas de Proveedores**")
    reglas_actuales = cargar_reglas()
    reglas_actuales.update(st.session_state.reglas_sesion)
    if reglas_actuales:
        st.info(f"{len(reglas_actuales)} reglas guardadas")
        st.download_button("⬇️ Exportar reglas (.json)",
                           data=json.dumps(reglas_actuales, ensure_ascii=False, indent=2).encode(),
                           file_name="reglas_proveedores.json",
                           mime="application/json")
    file_reglas = st.file_uploader("Importar reglas (.json)", type=['json'], key='uploader_reglas')
    if file_reglas is not None:
        try:
            reglas_import = json.loads(file_reglas.read().decode())
            guardar_reglas(reglas_import)
            st.session_state.reglas_sesion = reglas_import
            st.success(f"✅ {len(reglas_import)} reglas importadas")
        except Exception as e:
            st.error(f"Error al importar: {e}")

# ── Main area ──
st.title("🔍 Auditoría de Etiquetas para Importaciones")
st.caption("Versión 3.0 — Sube una etiqueta (imagen, PDF o Excel) y obtén el reporte de cumplimiento")

tab_auditar, tab_lote, tab_historial = st.tabs(["📄 Auditar etiqueta", "📂 Auditar carpeta (ZIP)", "📊 Historial"])

# ── TAB 1: Single file audit ──
with tab_auditar:
    file_etq = st.file_uploader(
        "Selecciona la hoja de etiquetas",
        type=['jpg', 'jpeg', 'png', 'tiff', 'bmp', 'webp', 'pdf', 'xlsx', 'xls', 'csv'],
        key='uploader_etq'
    )

    col_btn1, col_btn2, col_btn3 = st.columns([2, 1, 1])
    with col_btn1:
        btn_auditar = st.button("▶ AUDITAR ETIQUETA", type="primary",
                                 disabled=(file_etq is None or st.session_state.df_dinamica is None),
                                 use_container_width=True)

    if btn_auditar and file_etq and st.session_state.df_dinamica is not None:
        ruta_tmp = _guardar_temp(file_etq)
        with st.spinner(f"Procesando {file_etq.name}... (puede tardar hasta 60 segundos para imágenes)"):
            try:
                por_codigo, campos_globales, texto = auditar_hoja(ruta_tmp, st.session_state.df_dinamica)
                html_str, xlsx_bytes = generar_reporte(por_codigo, campos_globales, file_etq.name, texto)
                st.session_state.resultados = (por_codigo, campos_globales, texto, file_etq.name)
                st.session_state.html_bytes = html_str.encode('utf-8')
                st.session_state.xlsx_bytes = xlsx_bytes
                st.session_state.ocr_texto = texto
                guardar_historial(file_etq.name, por_codigo, campos_globales, '')
            except Exception as e:
                st.error(f"Error al auditar: {e}")
            finally:
                try: os.unlink(ruta_tmp)
                except: pass

    # Show results
    if st.session_state.resultados:
        por_codigo, campos_globales, texto, nombre = st.session_state.resultados

        # KPI row
        total = len(por_codigo)
        ok = sum(1 for r in por_codigo if r['ok_total'])
        pct = int(ok / total * 100) if total else 0
        glob_ok = sum(1 for v, _ in campos_globales.values() if v)

        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("% Artículos OK", f"{pct}%")
        c2.metric("Artículos OK", ok)
        c3.metric("Con error", total - ok)
        c4.metric("Total artículos", total)
        c5.metric("Campos empresa", f"{glob_ok}/{len(campos_globales)}")

        # Download buttons
        col_d1, col_d2 = st.columns(2)
        with col_d1:
            st.download_button("🌐 Descargar Reporte HTML",
                               data=st.session_state.html_bytes,
                               file_name=f"reporte_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html",
                               mime="text/html", use_container_width=True)
        with col_d2:
            st.download_button("📥 Descargar Excel",
                               data=st.session_state.xlsx_bytes,
                               file_name=f"reporte_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)

        # Campos globales
        st.markdown("#### Campos de empresa importadora")
        for campo, (ok_c, motivo) in campos_globales.items():
            ico = "✅" if ok_c else "❌"
            st.markdown(f"**{ico} {campo}**: {motivo}")

        # Articles table
        st.markdown("#### Artículos auditados")
        if por_codigo:
            rows = []
            for r in por_codigo:
                rows.append({
                    "Código": r['codigo'],
                    "Descripción": r['desc_bd'][:60],
                    "Pág.": r.get('pagina', ''),
                    "País": "✅" if r['val_pais'][0] else f"❌ {r['val_pais'][1]}",
                    "Empresa": "✅" if r['val_emp'][0] else "❌",
                    "RFC": "✅" if r['val_rfc'][0] else f"❌ {r['val_rfc'][1]}",
                    "Dirección": "✅" if r['val_dir'][0] else f"⚠️ {r['val_dir'][1][:50]}",
                    "Desc. OCR": "✅" if r['val_desc'][0] else f"⚠️ {r['val_desc'][1][:50]}",
                    "Estado": "✅ OK" if r['ok_total'] else "❌ Error",
                })
            df_show = pd.DataFrame(rows)
            st.dataframe(df_show, use_container_width=True, hide_index=True,
                         column_config={
                             "Estado": st.column_config.TextColumn(width="small"),
                             "Código": st.column_config.TextColumn(width="medium"),
                         })
        else:
            st.warning("No se encontraron artículos que coincidan con la base dinámica.")

        # OCR text expander
        with st.expander("🔍 Ver texto extraído por OCR"):
            emp_det = extraer_empresa(texto) or "(no detectada)"
            rfc_det = extraer_tax_id(texto) or "(no detectado)"
            dir_det = extraer_direccion(texto) or "(no detectada)"
            st.info(f"**Empresa detectada:** {emp_det}  \n**RFC detectado:** {rfc_det}  \n**Dirección detectada:** {dir_det}")
            st.text_area("Texto OCR completo", value=texto, height=300, disabled=True)

        # Manual correction expander
        with st.expander("✏️ Corregir detección manual"):
            st.caption("Si el programa no detectó correctamente algún campo, corrígelo aquí. La corrección se guardará como regla para este proveedor.")
            emp_det = extraer_empresa(texto) or ""
            rfc_det = extraer_tax_id(texto) or ""
            dir_det = extraer_direccion(texto) or ""

            col_c1, col_c2 = st.columns(2)
            with col_c1:
                new_emp = st.text_input("Empresa Importadora", value=emp_det, key='corr_emp')
                new_rfc = st.text_input("RFC / Tax-ID", value=rfc_det, key='corr_rfc')
            with col_c2:
                new_dir = st.text_area("Dirección", value=dir_det, height=100, key='corr_dir')

            if st.button("💾 Guardar corrección y re-auditar"):
                if new_emp:
                    clave = _clave_proveedor(new_emp)
                    reglas = cargar_reglas()
                    reglas[clave] = {'empresa': new_emp, 'rfc': new_rfc, 'direccion': new_dir}
                    guardar_reglas(reglas)
                    st.session_state.reglas_sesion[clave] = reglas[clave]
                    st.success(f"✅ Regla guardada para '{clave}'. Re-audita el archivo para ver los cambios.")

# ── TAB 2: Batch (ZIP) ──
with tab_lote:
    st.info("Sube un archivo ZIP con todas las etiquetas (imágenes y/o PDFs) para procesarlas en lote.")
    file_zip = st.file_uploader("Archivo ZIP con etiquetas", type=['zip'], key='uploader_zip')

    btn_lote = st.button("▶ AUDITAR CARPETA (ZIP)", type="primary",
                          disabled=(file_zip is None or st.session_state.df_dinamica is None),
                          use_container_width=True)

    if btn_lote and file_zip and st.session_state.df_dinamica is not None:
        extensiones = {'.png', '.jpg', '.jpeg', '.tiff', '.bmp', '.webp', '.pdf'}
        with tempfile.TemporaryDirectory() as tmpdir:
            zip_path = os.path.join(tmpdir, 'etiquetas.zip')
            with open(zip_path, 'wb') as f:
                f.write(file_zip.read())
            with zipfile.ZipFile(zip_path, 'r') as z:
                z.extractall(tmpdir)

            archivos = [os.path.join(tmpdir, f) for f in os.listdir(tmpdir)
                       if os.path.splitext(f)[1].lower() in extensiones]

            if not archivos:
                st.error("El ZIP no contiene imágenes ni PDFs válidos.")
            else:
                resultados_lote = []
                progress = st.progress(0, text="Iniciando...")

                for i, ruta in enumerate(sorted(archivos)):
                    nombre = os.path.basename(ruta)
                    progress.progress((i + 1) / len(archivos), text=f"Procesando {nombre}...")
                    try:
                        por_cod, campos_glob, texto = auditar_hoja(ruta, st.session_state.df_dinamica)
                        total_a = len(por_cod)
                        ok_a = sum(1 for r in por_cod if r['ok_total'])
                        rfc_ok = campos_glob.get('Tax ID (RFC)', (False, ''))[0]
                        resultados_lote.append({
                            'Archivo': nombre,
                            'Artículos': total_a,
                            'OK': ok_a,
                            'Error': total_a - ok_a,
                            '% OK': f"{int(ok_a / total_a * 100) if total_a else 0}%",
                            'RFC': '✅' if rfc_ok else '❌',
                            'Empresa': '✅' if campos_glob.get('Empresa Importadora', (False, ''))[0] else '❌',
                        })
                    except Exception as e:
                        resultados_lote.append({
                            'Archivo': nombre, 'Artículos': 0, 'OK': 0,
                            'Error': 0, '% OK': '-', 'RFC': '❌', 'Empresa': '❌',
                        })

                progress.empty()
                st.success(f"✅ Procesados {len(archivos)} archivos")
                st.dataframe(pd.DataFrame(resultados_lote), use_container_width=True, hide_index=True)

# ── TAB 3: Historial ──
with tab_historial:
    if os.path.exists(HISTORIAL_PATH):
        with open(HISTORIAL_PATH, 'r', encoding='utf-8') as f:
            try: hist = json.load(f)
            except: hist = []
        if hist:
            rows_h = []
            for i, e in enumerate(hist):
                # Trend vs previous same filename
                tendencia = "🆕"
                for j in range(i + 1, len(hist)):
                    if hist[j].get('archivo') == e.get('archivo'):
                        prev_pct = hist[j].get('pct', 0)
                        cur_pct = e.get('pct', 0)
                        if cur_pct > prev_pct: tendencia = "↑ mejoró"
                        elif cur_pct < prev_pct: tendencia = "↓ empeoró"
                        else: tendencia = "→ igual"
                        break
                rows_h.append({
                    'Fecha': e.get('fecha', ''),
                    'Archivo': e.get('archivo', ''),
                    'Artículos': e.get('articulos_total', 0),
                    'OK': e.get('articulos_ok', 0),
                    '% OK': f"{e.get('pct', 0)}%",
                    'Empresa OK': '✅' if e.get('empresa_ok') else '❌',
                    'RFC OK': '✅' if e.get('rfc_ok') else '❌',
                    'Tendencia': tendencia,
                })
            st.dataframe(pd.DataFrame(rows_h), use_container_width=True, hide_index=True)
        else:
            st.info("No hay auditorías registradas aún.")
    else:
        st.info("No hay auditorías registradas aún.")
