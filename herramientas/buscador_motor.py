# -*- coding: utf-8 -*-
"""Motor del Buscador de Indice (sin interfaz).

Lee un indice (.docx, .xlsx, .csv, .txt), recorre las carpetas elegidas y
busca, para cada renglon del indice, el archivo que le corresponde por su
nombre y por lo que dice dentro del PDF (numero, fecha, monto, tipo). Solo usa la biblioteca estandar de Python.
"""
import csv
import os
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
import sys

_LIB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)

# --------------------------------------------------------------------------
# Texto
# --------------------------------------------------------------------------

def norm(texto):
    """Mayusculas y sin tildes."""
    texto = unicodedata.normalize("NFKD", str(texto or ""))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return texto.upper()


def partes(texto):
    """Divide en pedazos de letras o numeros. Quita ceros a la izquierda.

    'IMI-OC-2021-00098-O' -> ['IMI', 'OC', '2021', '98', 'O']
    """
    salida = []
    for p in re.findall(r"[A-Z]+|[0-9]+", norm(texto)):
        if p.isdigit():
            p = p.lstrip("0") or "0"
        salida.append(p)
    return salida


PALABRAS_VACIAS = set(norm(x) for x in """
de del la las el los y e o u a al en con por para sin sobre que se su sus
un una unos unas nro no num numero n of oficio memorando memo copia original
documento documentos doc pdf scan escaneado anexo anexos pag pags pagina paginas
fojas foja fs hoja hojas digital fisico ref referencia
""".split())

PALABRAS_ENCABEZADO = ("DESCRIP", "DOCUMENTO", "DETALLE", "FOJAS", "ORDEN",
                       "CONTENIDO", "OBSERVAC", "N°", "NRO", "NUMERO", "FECHA",
                       "INDICE", "ITEM", "TIPO")

RE_CODIGO = re.compile(r"[A-Z0-9]+(?:[-_/.][A-Z0-9]+)+")
PREFIJOS_NUMERO = {"NRO", "NO", "N", "NUM", "NUMERO", "OFICIO", "MEMO", "MEMORANDO"}
RE_FECHA = re.compile(r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}$")


def es_anio(p):
    return p.isdigit() and len(p) == 4 and p[:2] in ("19", "20")


def extraer_codigos(texto):
    """Codigos tipo IMI-OC-2021-00098-O, 179-GPI-PS-2020, 012-2021-ERTC-AMB.

    Devuelve lista de (lista_de_partes, fuerte). fuerte=False para numeros
    sueltos (menos seguros).
    """
    t = norm(texto)
    codigos = []
    vistos = set()
    for m in re.finditer(RE_CODIGO, t):
        bruto = m.group(0)
        if RE_FECHA.match(bruto):
            continue
        ps = partes(bruto)
        while len(ps) > 1 and ps[0] in PREFIJOS_NUMERO:
            ps = ps[1:]
        if not any(p.isdigit() for p in ps):
            continue
        # al menos un numero que no sea solo un anio, o letras + numeros
        tiene_letras = any(p.isalpha() for p in ps)
        nums = [p for p in ps if p.isdigit()]
        if not tiene_letras and len(nums) < 2:
            continue
        clave = tuple(ps)
        if clave not in vistos:
            vistos.add(clave)
            codigos.append((ps, True))
    # numeros sueltos de 3+ cifras que no sean anios ni parte de un codigo
    sin_codigos = re.sub(RE_CODIGO, " ", t)
    for m in re.finditer(r"(?<![A-Z0-9])(\d{3,})(?![A-Z0-9])", sin_codigos):
        p = m.group(1).lstrip("0") or "0"
        if es_anio(p) or len(p) < 2:
            continue
        clave = (p,)
        if clave not in vistos:
            vistos.add(clave)
            codigos.append(([p], False))
    return codigos


def palabras_clave(texto):
    ps = []
    for p in re.findall(r"[A-Z]{4,}", norm(texto)):
        if p not in PALABRAS_VACIAS and p not in ps:
            ps.append(p)
    return ps


def contiene_seguido(grande, chica):
    """True si la lista 'chica' aparece seguida dentro de 'grande'."""
    n = len(chica)
    if n == 0 or n > len(grande):
        return False
    primero = chica[0]
    for i in range(len(grande) - n + 1):
        if grande[i] == primero and grande[i:i + n] == chica:
            return True
    return False

# --------------------------------------------------------------------------
# Lectura del indice
# --------------------------------------------------------------------------

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _texto_w(nodo):
    trozos = []
    for el in nodo.iter():
        if el.tag == W + "t" and el.text:
            trozos.append(el.text)
        elif el.tag in (W + "tab",):
            trozos.append(" ")
        elif el.tag in (W + "br", W + "cr"):
            trozos.append(" ")
    return re.sub(r"\s+", " ", "".join(trozos)).strip()


def leer_docx(ruta):
    with zipfile.ZipFile(ruta) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    cuerpo = raiz.find(W + "body")
    filas_tabla = []
    parrafos = []
    for hijo in cuerpo:
        if hijo.tag == W + "tbl":
            for tr in hijo.iter(W + "tr"):
                celdas = [_texto_w(tc) for tc in tr.findall(W + "tc")]
                if any(celdas):
                    filas_tabla.append(celdas)
        elif hijo.tag == W + "p":
            t = _texto_w(hijo)
            if t:
                parrafos.append([t])
    if len(filas_tabla) >= 2:
        return filas_tabla
    return filas_tabla + parrafos


X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _col_a_num(ref):
    letras = re.match(r"[A-Z]+", ref or "A").group(0)
    n = 0
    for c in letras:
        n = n * 26 + (ord(c) - 64)
    return n - 1


def leer_xlsx(ruta):
    filas = []
    with zipfile.ZipFile(ruta) as z:
        nombres = z.namelist()
        compartidos = []
        if "xl/sharedStrings.xml" in nombres:
            ss = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss.findall(X + "si"):
                compartidos.append("".join(t.text or "" for t in si.iter(X + "t")))
        # orden de las hojas segun el libro
        hojas = []
        try:
            libro = ET.fromstring(z.read("xl/workbook.xml"))
            rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            destino = {}
            for r in rels:
                destino[r.get("Id")] = r.get("Target")
            for s in libro.iter(X + "sheet"):
                t = destino.get(s.get(R_NS + "id"), "")
                t = t.lstrip("/")
                if not t.startswith("xl/"):
                    t = "xl/" + t
                if t in nombres:
                    hojas.append(t)
        except Exception:
            pass
        if not hojas:
            hojas = sorted(n for n in nombres if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        for hoja in hojas:
            raiz = ET.fromstring(z.read(hoja))
            for row in raiz.iter(X + "row"):
                valores = {}
                for c in row.findall(X + "c"):
                    tipo = c.get("t")
                    v = c.find(X + "v")
                    if tipo == "s" and v is not None:
                        try:
                            val = compartidos[int(v.text)]
                        except (ValueError, IndexError):
                            val = ""
                    elif tipo == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter(X + "t"))
                    else:
                        val = v.text if v is not None and v.text else ""
                        if re.match(r"^-?\d+\.0$", val):
                            val = val[:-2]
                    val = re.sub(r"\s+", " ", val).strip()
                    if val:
                        valores[_col_a_num(c.get("r"))] = val
                if valores:
                    ultimo = max(valores)
                    filas.append([valores.get(i, "") for i in range(ultimo + 1)])
    return filas


def leer_csv_txt(ruta):
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(ruta, encoding=cod) as f:
                contenido = f.read()
            break
        except UnicodeDecodeError:
            continue
    if ruta.lower().endswith(".csv"):
        muestra = contenido[:2000]
        delim = ";" if muestra.count(";") > muestra.count(",") else ","
        return [[c.strip() for c in fila] for fila in csv.reader(contenido.splitlines(), delimiter=delim) if any(c.strip() for c in fila)]
    return [[l.strip()] for l in contenido.splitlines() if l.strip()]


# --------------------------------------------------------------------------
# Fechas, montos y tipos de documento
# --------------------------------------------------------------------------

MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6,
         "JULIO": 7, "AGOSTO": 8, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
         "NOVIEMBRE": 11, "DICIEMBRE": 12,
         "ENE": 1, "FEB": 2, "MAR": 3, "ABR": 4, "MAY": 5, "JUN": 6, "JUL": 7,
         "AGO": 8, "SEP": 9, "SET": 9, "OCT": 10, "NOV": 11, "DIC": 12}
_MES_RE = "|".join(sorted(MESES, key=len, reverse=True))

RE_F_DMY = re.compile(r"(?<!\d)(\d{1,2})\s?[-/.]\s?(\d{1,2})\s?[-/.]\s?((?:19|20)\d{2})(?!\d)")
RE_F_YMD = re.compile(r"(?<!\d)((?:19|20)\d{2})[-_/.](\d{1,2})[-_/.](\d{1,2})(?!\d)")
RE_F_TXT = re.compile(r"(?<!\d)(\d{1,2})\s*(?:DE\s+)?(" + _MES_RE + r")\.?\s*(?:DE(?:L)?\s+)?((?:19|20)\d{2})(?!\d)")
RE_F_TXT2 = re.compile(r"(?<![A-Z])(" + _MES_RE + r")\.?\s+(\d{1,2})\s*,?\s*(?:DE(?:L)?\s+)?((?:19|20)\d{2})(?!\d)")
RE_MONTO = re.compile(r"(?<![\d.,])(\d{1,3}(?:[.,\s]\d{3})+[.,]\d{2}|\d{2,7}[.,]\d{2})(?![\d])")


def fechas(texto):
    """Conjunto de fechas (anio, mes, dia) que aparecen en el texto."""
    t = norm(texto)
    salida = set()

    def poner(a, m, d):
        try:
            a, m, d = int(a), int(m), int(d)
        except ValueError:
            return
        if 1 <= m <= 12 and 1 <= d <= 31:
            salida.add((a, m, d))

    for d, m, a in RE_F_DMY.findall(t):
        poner(a, m, d)
    for a, m, d in RE_F_YMD.findall(t):
        poner(a, m, d)
    for d, mes, a in RE_F_TXT.findall(t):
        poner(a, MESES[mes], d)
    for mes, d, a in RE_F_TXT2.findall(t):
        poner(a, MESES[mes], d)
    # rangos tipo "19-20/08/2020" -> tambien el primer dia
    for d1, d2, m, a in re.findall(r"(?<!\d)(\d{1,2})\s?-\s?(\d{1,2})/(\d{1,2})/((?:19|20)\d{2})", t):
        poner(a, m, d1)
        poner(a, m, d2)
    return salida


def montos(texto):
    """Montos de dinero como cadena de cifras: '231.000,00' -> '23100000'."""
    salida = set()
    for m in RE_MONTO.findall(norm(texto)):
        cifras = re.sub(r"\D", "", m).lstrip("0")
        if len(cifras) >= 4:          # descarta cosas como 2.5 o 12,00
            salida.add(cifras)
    return salida


TIPOS = {
    "ACTA": ["ACTA"], "OFICIO": ["OFICIO"], "MEMORANDO": ["MEMORANDO", "MEMO"],
    "CERTIFICACION": ["CERTIFICACION", "CERTIFICADO"], "CONVENIO": ["CONVENIO"],
    "INFORME": ["INFORME"], "COMPROBANTE": ["COMPROBANTE", "EGRESO", "CUR"],
    "FACTURA": ["FACTURA"], "RESOLUCION": ["RESOLUCION"], "CONTRATO": ["CONTRATO"],
    "FORMATO": ["FORMATO", "FORMULARIO"], "SOLICITUD": ["SOLICITUD"],
    "ADENDA": ["ADENDA", "MODIFICATORIO"], "PLANILLA": ["PLANILLA"],
    "TRANSFERENCIA": ["TRANSFERENCIA", "SPI"], "GARANTIA": ["GARANTIA", "POLIZA"],
    "CONVOCATORIA": ["CONVOCATORIA"], "RECIBO": ["RECIBO"],
}
_TIPO_DE_PALABRA = {p: t for t, ps in TIPOS.items() for p in ps}


def tipo_doc(texto, solo_inicio=True):
    """Tipo del documento segun la primera palabra de tipo que aparece."""
    palabras = re.findall(r"[A-Z]+", norm(texto))
    if solo_inicio:
        palabras = palabras[:6]
    for p in palabras:
        if p in _TIPO_DE_PALABRA:
            return _TIPO_DE_PALABRA[p]
    return None


def fmt_fecha(f):
    return "%02d/%02d/%d" % (f[2], f[1], f[0])


def quitar_fechas_y_montos(texto):
    t = norm(texto)
    for rx in (RE_F_DMY, RE_F_YMD, RE_F_TXT, RE_F_TXT2, RE_MONTO):
        t = rx.sub(" ", t)
    t = re.sub(r"(?<!\d)\d{1,2}\s?-\s?\d{1,2}/\d{1,2}/(?:19|20)\d{2}", " ", t)
    return t


class Renglon:
    """Un documento del indice."""

    def __init__(self, orden, numero, texto):
        self.orden = orden          # posicion en el indice (1, 2, 3...)
        self.numero = numero        # numero que trae el indice (puede ser "")
        self.texto = texto          # descripcion completa
        # la primera parte (antes de "|" o "(") describe el documento en si
        principal = re.split(r"\||\(", texto)[0]
        limpio = quitar_fechas_y_montos(texto)
        self.codigos = extraer_codigos(limpio)
        self.codigos_principales = [c for c in extraer_codigos(quitar_fechas_y_montos(principal))]
        self.palabras = palabras_clave(limpio)
        self.fechas = fechas(texto)
        self.montos = montos(texto)
        self.tipo = tipo_doc(principal)
        self.candidatos = []        # lista de (puntaje, Archivo, motivos)
        self.elegido = None         # Archivo elegido
        self.manual = False

    @property
    def motivo(self):
        if self.manual:
            return "elegido por usted"
        if self.elegido is None or not self.candidatos:
            return ""
        return self.candidatos[0][2]

    @property
    def estado(self):
        if self.elegido is None:
            return "No encontrado"
        if self.manual:
            return "Elegido a mano"
        p, a, m = self.candidatos[0]
        segundo = self.candidatos[1][0] if len(self.candidatos) > 1 else 0
        verificado = getattr(self, "_verificado", False)
        if verificado and p >= 80 and p - segundo >= 15:
            return "Verificado"
        if p >= 80 and p - segundo >= 25 and not getattr(self, "_hay_texto", True):
            return "Encontrado"
        return "Revisar"


def es_encabezado(celdas):
    t = norm(" ".join(celdas))
    if re.search(r"\d", t) and not re.search(r"N\s*°|NRO|N\.\s*O", t):
        return False
    pistas = sum(1 for p in PALABRAS_ENCABEZADO if p in t)
    return pistas >= 1 and len(t.split()) <= 12 and not re.search(r"\d{2,}", t)


def leer_indice(ruta):
    ext = os.path.splitext(ruta)[1].lower()
    if ext == ".docx":
        filas = leer_docx(ruta)
    elif ext in (".xlsx", ".xlsm"):
        filas = leer_xlsx(ruta)
    elif ext in (".csv", ".txt"):
        filas = leer_csv_txt(ruta)
    elif ext in (".doc", ".xls"):
        raise ValueError("Ese formato es antiguo (%s). Abra el indice en Word/Excel y "
                         "use 'Guardar como' .docx o .xlsx." % ext)
    else:
        raise ValueError("Formato de indice no reconocido: %s" % ext)

    renglones = []
    for celdas in filas:
        celdas = [c for c in celdas]
        if not any(c.strip() for c in celdas):
            continue
        if es_encabezado(celdas):
            continue
        numero = ""
        primera = celdas[0].strip() if celdas else ""
        if re.match(r"^\d{1,4}[.)-]?$", primera):
            numero = re.sub(r"\D", "", primera)
            resto = [c for c in celdas[1:] if c.strip()]
        else:
            resto = [c for c in celdas if c.strip()]
        while len(resto) > 1 and re.match(r"^\d{1,3}$", resto[-1].strip()):
            resto = resto[:-1]   # columna de fojas / paginas
        texto = " | ".join(resto).strip()
        if not texto:
            continue
        renglones.append(Renglon(len(renglones) + 1, numero, texto))
    return renglones

# --------------------------------------------------------------------------
# Archivos de las carpetas
# --------------------------------------------------------------------------

IGNORAR_EXT = {".lnk", ".tmp", ".ini", ".db", ".dll", ".exe", ".bak", ".log", ".sys"}
PAGINAS_A_LEER = 3          # primeras paginas de cada PDF (+ la ultima)


class Archivo:
    def __init__(self, ruta):
        self.ruta = ruta
        self.nombre = os.path.basename(ruta)
        self.carpeta = os.path.dirname(ruta)
        base = os.path.splitext(self.nombre)[0]
        base_limpia = quitar_fechas_y_montos(base.replace("_", " "))
        self.partes = partes(base_limpia)
        self.palabras = set(palabras_clave(base.replace("_", " ")))
        self.fechas = fechas(base.replace("_", " "))
        self.tipo = tipo_doc(base.replace("_", " "), solo_inicio=False)
        self.ext = os.path.splitext(self.nombre)[1].lower()
        try:
            st = os.stat(ruta)
            self.tamano, self.mtime = st.st_size, int(st.st_mtime)
        except OSError:
            self.tamano, self.mtime = 0, 0
        # contenido (se llena con leer_contenido)
        self.paginas = 0
        self.descartado = False     # el usuario dijo "no proponer nunca este archivo"
        self.resumen = 0            # cuantos documentos del indice menciona (si es un informe/resumen)
        self.t_inicio = []
        self.texto = None           # None = no leido / no es PDF ; "" = sin texto (escaneado sin OCR)
        self.t_partes = []
        self.t_palabras = set()
        self.t_fechas = set()
        self.t_montos = set()
        self.t_tipo = None

    def poner_texto(self, texto):
        self.texto = texto or ""
        if self.texto:
            limpio = quitar_fechas_y_montos(self.texto)
            self.t_partes = partes(limpio)
            self.t_palabras = set(palabras_clave(self.texto))
            self.t_fechas = fechas(self.texto)
            self.t_montos = montos(self.texto)
            self.t_tipo = tipo_doc(self.texto[:400])
            self._t_partes_set = set(self.t_partes)
            # encabezado: lo primero que dice el PDF (ahi va el numero del documento original)
            self.t_inicio = partes(quitar_fechas_y_montos(self.texto.split("\f")[0][:700]))

    @property
    def tiene_texto(self):
        return bool(self.texto)


def extraer_texto_pdf(ruta, paginas=PAGINAS_A_LEER):
    from pypdf import PdfReader
    lector = PdfReader(ruta, strict=False)
    if lector.is_encrypted:
        try:
            lector.decrypt("")
        except Exception:
            return ""
    n = len(lector.pages)
    indices = list(range(min(paginas, n)))
    if n - 1 not in indices and n > 0:
        indices.append(n - 1)
    trozos = []
    for i in indices:
        try:
            trozos.append(lector.pages[i].extract_text() or "")
        except Exception:
            pass
    texto = re.sub(r"[ \t]+", " ", "\f".join(trozos))
    return {"t": texto[:20000], "p": n}


class CacheTextos:
    """Guarda el texto ya leido de cada PDF para que la proxima busqueda sea rapida."""

    def __init__(self, ruta):
        self.ruta = ruta
        self.datos = {}
        self.cambios = False
        try:
            import json
            with open(ruta, encoding="utf-8") as f:
                self.datos = json.load(f)
        except Exception:
            self.datos = {}

    def clave(self, a):
        return "%s|%d|%d" % (os.path.normcase(os.path.abspath(a.ruta)), a.tamano, a.mtime)

    def get(self, a):
        return self.datos.get(self.clave(a))

    def put(self, a, texto):
        self.datos[self.clave(a)] = texto
        self.cambios = True

    def guardar(self):
        if not self.cambios:
            return
        try:
            import json
            tmp = self.ruta + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.datos, f, ensure_ascii=False)
            os.replace(tmp, self.ruta)
            self.cambios = False
        except OSError:
            pass


class Biblioteca:
    """Todos los archivos de las carpetas elegidas, con indices para buscar rapido."""

    def __init__(self):
        self.archivos = []
        self.por_parte = {}
        self.por_palabra = {}
        self.contenido_leido = False

    def escanear(self, carpetas, aviso=None, cancelar=None, excluir_carpetas=(), excluir_archivos=()):
        vistos = set()
        self.excluidos = 0
        fuera_c = [os.path.normcase(os.path.abspath(c)) for c in excluir_carpetas]
        fuera_a = {os.path.normcase(os.path.abspath(f)) for f in excluir_archivos}
        for carpeta in carpetas:
            for raiz, dirs, nombres in os.walk(carpeta):
                if cancelar and cancelar():
                    return
                dirs[:] = [d for d in dirs if not d.startswith((".", "$"))]
                raiz_n = os.path.normcase(os.path.abspath(raiz))
                if any(raiz_n == c or raiz_n.startswith(c + os.sep) for c in fuera_c):
                    self.excluidos += len(nombres)
                    continue
                for n in nombres:
                    if n.startswith(("~$", ".")) or n.lower() == "thumbs.db":
                        continue
                    if os.path.splitext(n)[1].lower() in IGNORAR_EXT:
                        continue
                    ruta = os.path.join(raiz, n)
                    clave = os.path.normcase(os.path.abspath(ruta))
                    if clave in vistos:
                        continue
                    vistos.add(clave)
                    if clave in fuera_a:
                        self.excluidos += 1
                        continue
                    self._agregar(Archivo(ruta))
                    if aviso and len(self.archivos) % 500 == 0:
                        aviso("Revisando carpetas... %d archivos" % len(self.archivos))
        if aviso:
            aviso("Revisando carpetas... %d archivos" % len(self.archivos))

    def _agregar(self, a):
        i = len(self.archivos)
        self.archivos.append(a)
        for p in set(a.partes):
            self.por_parte.setdefault(p, []).append(i)
        for p in a.palabras:
            self.por_palabra.setdefault(p, []).append(i)

    def leer_contenido(self, cache, aviso=None, cancelar=None):
        """Lee el texto de los PDF (usa la cache si ya se leyeron antes)."""
        pdfs = [a for a in self.archivos if a.ext == ".pdf"]
        nuevos = 0
        for k, a in enumerate(pdfs, 1):
            if cancelar and cancelar():
                break
            dato = cache.get(a)
            if not isinstance(dato, dict):
                try:
                    dato = extraer_texto_pdf(a.ruta)
                except Exception:
                    dato = {"t": "", "p": 0}
                cache.put(a, dato)
                nuevos += 1
                if nuevos % 25 == 0:
                    cache.guardar()
            a.paginas = dato.get("p", 0)
            a.poner_texto(dato.get("t", ""))
            if aviso and (k % 10 == 0 or k == len(pdfs)):
                aviso("Leyendo el contenido de los PDF... %d de %d" % (k, len(pdfs)))
        cache.guardar()
        self.contenido_leido = True

    # ------------------------------------------------------------------
    def _cuantos_con_codigo(self, ps):
        listas = [set(self.por_parte.get(p, ())) for p in set(ps)]
        if not listas:
            return set()
        comunes = set.intersection(*listas)
        return {i for i in comunes if contiene_seguido(self.archivos[i].partes, ps)}

    def evaluar(self, r, a, en_nombre, en_texto):
        """Puntaje (0-100+) y motivos de que el archivo 'a' sea el renglon 'r'."""
        pts = 0
        motivos = []
        confirma_contenido = False

        # --- numeros / codigos -------------------------------------------------
        mejor_cod = 0
        for ps, fuerte in r.codigos:
            principal = (ps, fuerte) in r.codigos_principales
            n_nombre = en_nombre.get(tuple(ps), 1)
            comun = n_nombre > 3          # aparece en muchos nombres (p. ej. el codigo del convenio)
            etiqueta = "-".join(ps)
            if contiene_seguido(a.partes, ps):
                v = 45 if fuerte else 30
                if comun:
                    v = 6
                if not principal:
                    v = v // 2
                if v > mejor_cod:
                    mejor_cod = v
                if v >= 15:
                    motivos.append("Nro. %s en el nombre" % etiqueta)
            if a.tiene_texto and contiene_seguido(a.t_partes, ps):
                al_inicio = contiene_seguido(a.t_inicio, ps)
                if al_inicio:
                    v = 45 if fuerte else 35
                else:
                    v = 22 if fuerte else 15   # solo lo cita mas abajo (puede ser otro documento que lo menciona)
                if not principal:
                    v = v // 2
                if en_texto.get(tuple(ps), 1) > 3:   # aparece en muchos PDF: no distingue
                    v = 5
                if a.resumen:
                    v = min(v, 8)
                if v > mejor_cod:
                    mejor_cod = v
                if v >= 15:
                    motivos.append("Nro. %s %s" % (etiqueta, "en el encabezado del PDF" if al_inicio
                                                     else "citado dentro del PDF"))
                    if principal and al_inicio:
                        confirma_contenido = True
        pts += mejor_cod
        # si en el nombre y en el texto: un poco mas
        if sum(1 for m in motivos if m.startswith("Nro.")) >= 2:
            pts += 10

        # --- fechas ------------------------------------------------------------
        if r.fechas:
            if r.fechas & a.fechas:
                pts += 20
                motivos.append("fecha %s en el nombre" % fmt_fecha(sorted(r.fechas & a.fechas)[0]))
            elif a.tiene_texto and r.fechas & a.t_fechas:
                pts += 15
                motivos.append("fecha %s dentro del PDF" % fmt_fecha(sorted(r.fechas & a.t_fechas)[0]))
                confirma_contenido = confirma_contenido or bool(mejor_cod)
            elif a.fechas:
                # el nombre trae otra fecha distinta
                pts -= 10

        # --- montos ------------------------------------------------------------
        if r.montos and a.tiene_texto:
            if r.montos & a.t_montos:
                pts += 20
                motivos.append("monto dentro del PDF")
                confirma_contenido = confirma_contenido or (r.tipo is not None and a.t_tipo == r.tipo)

        # --- tipo de documento -------------------------------------------------
        if r.tipo:
            tipo_a = a.tipo or a.t_tipo
            if a.tipo == r.tipo or (a.tiene_texto and a.t_tipo == r.tipo):
                pts += 15
                motivos.append("es " + r.tipo.lower())
                if a.tiene_texto and a.t_tipo == r.tipo and r.fechas and (r.fechas & (a.fechas | a.t_fechas)):
                    confirma_contenido = True
            elif a.tipo and a.tipo != r.tipo:
                pts -= 25
                motivos.append("OJO: el nombre dice %s, no %s" % (a.tipo.lower(), r.tipo.lower()))
                confirma_contenido = False
            elif tipo_a and tipo_a != r.tipo:
                pts -= 8

        # --- palabras ----------------------------------------------------------
        if r.palabras:
            total = len(r.palabras)
            en_n = sum(1 for p in r.palabras if p in a.palabras)
            en_t = sum(1 for p in r.palabras if p in a.t_palabras) if a.tiene_texto else 0
            f = max(en_n / total, 0.8 * en_t / total)
            if f >= 0.3:
                pts += int(25 * f)
                if en_n >= 2:
                    motivos.append("palabras del nombre (%d de %d)" % (en_n, total))
                elif en_t >= 2:
                    motivos.append("palabras dentro del PDF (%d de %d)" % (en_t, total))

        if a.resumen:
            pts -= 35
            motivos.insert(0, "OJO: menciona %d documentos del indice (parece un informe o resumen, no el original)" % a.resumen)
            confirma_contenido = False
        if a.paginas > 15:
            pts -= 10
            motivos.append("expediente grande de %d paginas" % a.paginas)
        if a.ext == ".pdf" and not a.tiene_texto and self.contenido_leido:
            motivos.append("PDF sin texto (no se pudo revisar por dentro)")
        return pts, motivos, confirma_contenido

    def candidatos(self, r, maximo=15):
        # cuantos archivos tienen cada codigo en el nombre (para no confiar en el codigo del convenio)
        en_nombre = {tuple(ps): len(self._cuantos_con_codigo(ps)) for ps, f in r.codigos}

        en_texto = {}
        if self.contenido_leido:
            for ps, f in r.codigos:
                ps_set = set(ps)
                en_texto[tuple(ps)] = sum(1 for a in self.archivos if a.tiene_texto and not a.resumen
                                          and ps_set <= a._t_partes_set and contiene_seguido(a.t_partes, ps))

        posibles = set()
        for ps, fuerte in r.codigos:
            posibles |= self._cuantos_con_codigo(ps)
        for p in r.palabras:
            posibles.update(self.por_palabra.get(p, ()))
        if self.contenido_leido:
            for i, a in enumerate(self.archivos):
                if not a.tiene_texto:
                    continue
                if r.montos & a.t_montos:
                    posibles.add(i)
                    continue
                for ps, fuerte in r.codigos:
                    if all(p in a._t_partes_set for p in ps) and contiene_seguido(a.t_partes, ps):
                        posibles.add(i)
                        break
        if r.fechas:
            for i, a in enumerate(self.archivos):
                if r.fechas & a.fechas:
                    posibles.add(i)

        evaluados = []
        for i in posibles:
            a = self.archivos[i]
            if a.descartado:
                continue
            pts, motivos, confirma = self.evaluar(r, a, en_nombre, en_texto)
            if pts >= 30:
                evaluados.append((pts, a, ", ".join(motivos), confirma))
        evaluados.sort(key=lambda x: (-x[0], x[1].ext != ".pdf", len(x[1].nombre)))
        salida = []
        firmas = set()
        for pts, a, mot, conf in evaluados:
            firma = (a.nombre.lower(), a.tamano)   # misma copia en otra carpeta
            if firma in firmas:
                continue
            firmas.add(firma)
            salida.append((pts, a, mot, conf))
            if len(salida) >= maximo:
                break
        return salida

    def buscar_texto(self, texto, maximo=300, dentro=True):
        """Busqueda libre por nombre y, si se leyo, por contenido."""
        ps = partes(texto)
        if not ps:
            return []
        salida = []
        for a in self.archivos:
            n = " ".join(a.partes)
            if all(p in a.partes or p in n for p in ps):
                salida.append((a, "en el nombre"))
            elif dentro and a.tiene_texto and contiene_seguido(a.t_partes, ps):
                salida.append((a, "dentro del PDF"))
            if len(salida) >= maximo:
                break
        return salida


def marcar_resumenes(renglones, biblioteca):
    """Marca los PDF que mencionan muchos documentos del indice (el propio informe
    de cierre, listas, resumenes): no son el documento original de ninguno."""
    if not biblioteca.contenido_leido or len(renglones) < 4:
        return
    claves = []
    for r in renglones:
        fuertes = [ps for ps, f in r.codigos_principales if f]
        claves.append((r, fuertes, r.montos))
    limite = max(4, int(len(renglones) * 0.2))
    for a in biblioteca.archivos:
        a.resumen = 0
        if not a.tiene_texto:
            continue
        n = 0
        for r, fuertes, mts in claves:
            if any(set(ps) <= a._t_partes_set and contiene_seguido(a.t_partes, ps) for ps in fuertes) \
                    or (r.fechas and len(r.fechas & a.t_fechas) and mts and (mts & a.t_montos)):
                n += 1
        if n >= limite:
            a.resumen = n


def emparejar(renglones, biblioteca):
    marcar_resumenes(renglones, biblioteca)
    for r in renglones:
        r._cands = biblioteca.candidatos(r)
        r.manual = False
        r.elegido = None
        r._aviso = ""
    # Asignacion: los puntajes mas altos primero; un archivo ya usado por otro
    # renglon no se vuelve a dar si hay otra opcion razonable.
    pares = []
    for r in renglones:
        for k, (p, a, m, c) in enumerate(r._cands):
            pares.append((p, r.orden, k, r))
    pares.sort(key=lambda x: (-x[0], x[1], x[2]))
    usados = {}
    asignado = set()
    for p, orden, k, r in pares:
        if orden in asignado:
            continue
        a = r._cands[k][1]
        if a.ruta in usados:
            continue
        r._k = k
        usados[a.ruta] = r
        asignado.add(orden)
    for r in renglones:
        cands = r._cands
        if not cands:
            r.candidatos = []
            r._verificado = False
            r._hay_texto = False
            continue
        if r.orden not in asignado:
            # todos sus candidatos ya los uso otro renglon: se muestra el mejor, a revisar
            r._k = 0
            otro = usados.get(cands[0][1].ruta)
            r._aviso = "mismo archivo que el N° %s" % (otro.numero or otro.orden) if otro else ""
        k = r._k
        elegido = cands[k]
        resto = [c for i, c in enumerate(cands) if i != k]
        orden_c = [elegido] + resto
        r.candidatos = [(p, a, m + ((", " + r._aviso) if (i == 0 and r._aviso) else "")) for i, (p, a, m, c) in enumerate(orden_c)]
        r._verificado = bool(elegido[3]) and not r._aviso
        r._hay_texto = elegido[1].tiene_texto
        r.elegido = elegido[1]
    return renglones
