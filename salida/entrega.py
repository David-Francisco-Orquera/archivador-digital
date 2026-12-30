"""Carpeta de entrega a partir de un indice de documentos (.docx o .xlsx).

Flujo: se lee el indice (tablas con una columna ARCHIVO), se buscan esos
archivos en una o varias carpetas (con subcarpetas) y se COPIAN a una carpeta
nueva, ordenados del documento mas reciente al mas antiguo con un prefijo
numerico ("01_", "02_"...). Los originales nunca se mueven ni se borran.
Lo que no aparece o queda dudoso va al informe Excel que se guarda AL LADO de
la carpeta de entrega (no dentro, para que no se grabe en el CD).

Comparacion de nombres tolerante: sin tildes, sin mayusculas y sin importar
espacios, guiones bajos o parentesis ("Certificaci_n" = "Certificación",
"_2" = "_(2)"). Si no hay coincidencia se busca el nombre mas parecido y,
si se copia, queda marcado para revisar.
"""
from __future__ import annotations

import difflib
import hashlib
import os
import re
import shutil
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree as ET

EXTENSIONES = ("pdf", "png", "jpg", "jpeg", "tif", "tiff", "doc", "docx", "xls", "xlsx",
               "ppt", "pptx", "zip", "rar", "txt", "dwg", "kmz", "mp4", "odt", "ods")
SUFIJO_INFORME = "_INFORME.xlsx"
SIMILITUD_MINIMA = 0.88
FISICO = "Físico - falta escanear"
EXTRAIDO = "Extraído"
EXTRAIDO_REVISAR = "Extraído - revisar"
NO_ADENTRO = "No hallado dentro del PDF"
CITA_INDIRECTA = "Cita indirecta"   # lo cita otro documento: no hay que conseguirlo (David 2026-12-14)
NO_COINCIDE = "No es el documento"   # las hojas halladas son otra cosa (p. ej. comprobantes en vez del acta)
SOLO_CITADO = "Solo citado en"   # principal que falta: otro lo nombra, pero sigue pendiente (2026-12-23)
SIN_TEXTO = "Sin texto, revisar a mano"   # el PDF que podría ser no se pudo leer (ni con OCR)
NO_APLICA = "No aplica"   # David lo marcó en la revisión: este convenio no lo prevé (2026-12-22)
ESTADOS_ORDEN = {"No encontrado": 0, SIN_TEXTO: 0, SOLO_CITADO: 1, NO_COINCIDE: 1, NO_ADENTRO: 1, FISICO: 2, CITA_INDIRECTA: 2,
                 NO_APLICA: 2,
                 "Copiado - revisar": 3,
                 EXTRAIDO_REVISAR: 4, "Copiado": 5, EXTRAIDO: 6}
# en la nota del índice, "ok" junto a las hojas ("págs. 38-42 ok") = el usuario ya lo revisó
_RE_OK_USUARIO = re.compile(r"\b(?:ok|revisado|verificado)\b", re.IGNORECASE)

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_RE_EXT = re.compile(r"\.(" + "|".join(EXTENSIONES) + r")$", re.IGNORECASE)
_RE_FECHA_DMY = re.compile(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})")
_RE_FECHA_YMD = re.compile(r"^(\d{4})-(\d{2})-(\d{2})")
_RE_PAGINAS = re.compile(r"(\d+)\s*p[aá]gina", re.IGNORECASE)
_PALABRAS_NUM = {"dos": 2, "tres": 3, "cuatro": 4, "cinco": 5, "seis": 6}
_RE_CANTIDAD = re.compile(r"\b(\d+|dos|tres|cuatro|cinco|seis)\s+archivos\b", re.IGNORECASE)
_RE_CONVENIO = re.compile(r"\b(\d{1,4}-[A-Z]{2,5}(?:-[A-Z]{2,5})?-\d{4})\b")


# ====================================================================== datos
@dataclass
class Pedido:
    """Un archivo nombrado en la columna ARCHIVO del indice."""
    nombre: str
    nota: str = ""
    paginas: int | None = None   # "(el de 3 páginas)"
    cantidad: int = 1            # "(dos archivos)"


@dataclass
class EntradaIndice:
    numero: str
    documento: str
    fecha_texto: str
    fecha: date | None
    seccion: str
    pedidos: list[Pedido] = field(default_factory=list)
    soporte: str = ""   # "digital", "fisico" o "" (columna ORIGEN del indice)
    paginas_texto: str = ""  # columna PAGINAS/FOJAS: hojas del PDF donde esta el documento
    clase: str = ""     # lo que David dijo que es en la revisión: "cita" o una clase de documento
    original: str = ""  # cómo la llama el índice, si la clase elegida le cambió el nombre


@dataclass
class Resultado:
    entrada: EntradaIndice
    pedido: Pedido
    estado: str  # "Copiado", "Copiado - revisar", EXTRAIDO..., "No encontrado", NO_ADENTRO, FISICO
    origen: Path | None = None
    destino: Path | None = None
    observacion: str = ""
    citado: str = ""  # numerales del informe final que citan este documento
    candidatos: list = field(default_factory=list)  # salida/candidatos.Candidato (no encontrados)
    hojas: list | None = None  # hojas (0-based) del origen que se sacaron; None = archivo entero
    detalle: str = ""   # SOLO_CITADO: «archivo.pdf, hoja 3»; SIN_TEXTO: el archivo
    motivo: str = ""    # qué se buscó, qué se encontró y en qué hoja
    aviso: str = ""     # la FILA del índice parece mal (monto o tipo): solo se avisa

    @property
    def estadoTexto(self) -> str:
        return f"{self.estado}: {self.detalle}" if self.detalle else self.estado


# ============================================================ utilidades nombre
def normalizar(texto: str) -> str:
    """Minusculas, sin tildes; todo lo que no sea letra o numero se vuelve '_'."""
    t = unicodedata.normalize("NFKD", texto)
    t = "".join(c for c in t if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", "_", t).strip("_")


def _claveArchivo(nombre: str) -> tuple[str, str]:
    p = Path(nombre)
    return normalizar(p.stem), p.suffix.lower().lstrip(".")


def _patronTolerante(stem_norm: str) -> re.Pattern:
    """Cada separador del indice acepta '_' o una letra/numero sustituido
    (p. ej. 'certificaci_n' = 'certificacion')."""
    partes = [re.escape(p) for p in stem_norm.split("_")]
    return re.compile("^" + "(?:_|[a-z0-9]|_[a-z0-9]_)".join(partes) + "$")


def _fechaDe(texto: str) -> date | None:
    m = _RE_FECHA_DMY.search(texto or "")
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def _fechaDelNombre(nombre: str) -> date | None:
    m = _RE_FECHA_YMD.match(nombre)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def separarArchivos(celda: str) -> list[Pedido]:
    """'a.pdf; b.pdf (el de 3 páginas; nota)' -> pedidos con su nota.
    Los ';' dentro de parentesis no separan."""
    piezas, actual, nota, nivel = [], [], [], 0
    texto = celda + ";"
    i = 0
    while i < len(texto):
        c = texto[i]
        i += 1
        # "Aprobacion de obra (1).pdf": el "(1)" justo antes de la extensión es del NOMBRE
        m = re.match(r"\((\d{1,3})\)(?=\.(?:" + "|".join(EXTENSIONES) + r")\b)",
                     texto[i - 1:], re.I) if c == "(" and nivel == 0 else None
        if m:
            actual.append(m.group(0))
            i += len(m.group(0)) - 1
            continue
        if c == "(":
            nivel += 1
            if nivel == 1:
                continue
        elif c == ")" and nivel:
            nivel -= 1
            if nivel == 0:
                nota.append(" ")
                continue
        if c == ";" and nivel == 0:
            piezas.append(("".join(actual).strip(), " ".join("".join(nota).split())))
            actual, nota = [], []
            continue
        (nota if nivel else actual).append(c)
    pedidos = []
    for nombre, nt in piezas:
        nombre = nombre.strip(" .,")
        if nombre.lower().endswith(tuple("." + e for e in EXTENSIONES)) is False:
            # puede venir con texto despues: "image.png capturas" -> buscar la extension
            m = re.search(r"^(.*?\.(?:" + "|".join(EXTENSIONES) + r"))\b(.*)$", nombre, re.I)
            if not m:
                continue
            nombre, resto = m.group(1).strip(), m.group(2).strip()
            nt = (resto + " " + nt).strip()
        p = Pedido(nombre=nombre, nota=nt)
        m = _RE_PAGINAS.search(nt)
        if m:
            p.paginas = int(m.group(1))
        m = _RE_CANTIDAD.search(nt)
        if m:
            v = m.group(1).lower()
            p.cantidad = int(v) if v.isdigit() else _PALABRAS_NUM[v]
        pedidos.append(p)
    return pedidos


def _soporte(texto: str) -> str:
    """Valor de la columna ORIGEN: 'fisico' (solo en papel), 'digital' (incluye
    'Digital y Físico': hay copia digital, se busca) o '' (sin columna)."""
    t = normalizar(texto)
    if "indirect" in t:
        return "indirecta"
    if any(k in t for k in ("digital", "electronic", "quipux", "escaneado", "sercop")):
        return "digital"
    if any(k in t for k in ("fisic", "papel", "impres")):
        return "fisico"
    return ""


# ============================================================ lectura indice
def _textoXml(e) -> str:
    partes = []
    for n in e.iter():
        if n.tag == _W + "t":
            partes.append(n.text or "")
        elif n.tag in (_W + "tab",):
            partes.append(" ")
        elif n.tag in (_W + "br", _W + "p") and partes:
            partes.append(" ")
    return " ".join("".join(partes).split())


def _filasDocx(ruta: Path) -> list[tuple[str, list[str] | None]]:
    """Lista ordenada de ('p', texto) y ('fila', [celdas]) del documento."""
    with zipfile.ZipFile(ruta) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    cuerpo = raiz.find(_W + "body")
    salida = []
    for el in cuerpo:
        if el.tag == _W + "p":
            t = _textoXml(el)
            if t:
                salida.append(("p", t))
        elif el.tag == _W + "tbl":
            for tr in el.iter(_W + "tr"):
                salida.append(("fila", [_textoXml(tc) for tc in tr.findall(_W + "tc")]))
            salida.append(("fin_tabla", None))
    return salida


def _filasXlsx(ruta: Path) -> list[tuple[str, list[str] | None]]:
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True, data_only=True)
    salida = []
    for ws in wb.worksheets:
        for fila in ws.iter_rows(values_only=True):
            celdas = []
            for v in fila:
                if isinstance(v, datetime):
                    v = v.strftime("%d/%m/%Y")
                celdas.append("" if v is None else " ".join(str(v).split()))
            if any(celdas):
                salida.append(("fila", celdas))
        salida.append(("fin_tabla", None))
    wb.close()
    return salida


def _columna(cabecera: list[str], *claves: str) -> int | None:
    norm = [normalizar(c) for c in cabecera]
    for clave in claves:
        for i, c in enumerate(norm):
            if c == clave or c.startswith(clave):
                return i
    return None


def leerIndice(ruta: str | Path) -> tuple[list[EntradaIndice], str]:
    """Devuelve (entradas, codigo_de_convenio_detectado)."""
    ruta = Path(ruta)
    filas = _filasXlsx(ruta) if ruta.suffix.lower() in (".xlsx", ".xlsm") else _filasDocx(ruta)
    entradas: list[EntradaIndice] = []
    seccion = ""
    cols = None
    textos = [ruta.stem]
    for tipo, dato in filas:
        if tipo == "p":
            textos.append(dato)
            if cols is None:
                seccion = dato
            continue
        if tipo == "fin_tabla":
            cols = None
            continue
        textos.append(" ".join(dato))
        if cols is None:
            i_arch = _columna(dato, "archivo", "nombre_del_archivo", "archivos")
            if i_arch is not None:
                cols = {"archivo": i_arch,
                        "num": _columna(dato, "n", "no", "nro", "num", "numero", "item"),
                        "doc": _columna(dato, "documento", "descripcion", "detalle"),
                        "fecha": _columna(dato, "fecha"),
                        "origen": _columna(dato, "origen", "soporte", "formato"),
                        "pags": _columna(dato, "paginas", "pags", "pag", "fojas", "folios")}
            elif len(dato) == 1 and dato[0]:
                seccion = dato[0]
            continue

        def celda(clave):
            i = cols.get(clave)
            return dato[i] if i is not None and i < len(dato) else ""

        soporte = _soporte(celda("origen"))
        if soporte == "indirecta" or normalizar(celda("archivo")).startswith("cita_indirecta"):
            # «Cita indirecta: citada en el informe del administrador (…, archivo X.pdf)»: el
            # archivo nombrado es el del OTRO documento, no se entrega como si fuera este
            soporte = "indirecta"
            pedidos = [Pedido(nombre=celda("archivo").strip() or "Cita indirecta")]
        else:
            pedidos = separarArchivos(celda("archivo"))
        if not pedidos and (celda("doc") or celda("archivo")) and (
                soporte == "fisico" or celda("archivo").strip(" -—–")):
            # sin nombre de archivo (documento en papel, o una consulta en un portal):
            # igual sale en el informe
            pedidos = [Pedido(nombre=celda("archivo").strip(" -—–") or "(sin archivo digital)")]
        if not pedidos:
            continue
        ft = celda("fecha")
        pags = celda("pags")
        # "12-15" o "12 a 15" son hojas; un numero solo puede ser la cantidad de hojas
        pags = f"págs. {pags}" if re.search(r"\d\s*(?:-|–|a|al)\s*\d", pags) else ""
        entradas.append(EntradaIndice(numero=celda("num") or str(len(entradas) + 1),
                                      documento=celda("doc"), fecha_texto=ft,
                                      fecha=_fechaDe(ft), seccion=seccion, pedidos=pedidos,
                                      soporte=soporte, paginas_texto=pags))
    convenio = ""
    for t in textos:
        m = _RE_CONVENIO.search(t.upper())
        if m:
            convenio = m.group(1)
            break
    return entradas, convenio


# ============================================================ busqueda
def _esEntregaPrevia(carpeta: Path) -> bool:
    return (carpeta.parent / (carpeta.name + SUFIJO_INFORME)).exists()


def listarArchivos(carpetas: list[str | Path], excluir: list[Path] = ()) -> list[Path]:
    excl = {str(Path(e).resolve()).lower() for e in excluir}
    vistos, salida = set(), []
    for c in carpetas:
        c = Path(c)
        if not c.is_dir():
            continue
        for raiz, dirs, archivos in os.walk(c):
            r = Path(raiz)
            dirs[:] = [d for d in dirs
                       if str((r / d).resolve()).lower() not in excl and not _esEntregaPrevia(r / d)
                       and d not in ("System Volume Information", "$RECYCLE.BIN")
                       and not d.startswith(("_REEMPLAZADOS_", ".~"))
                       and not d.upper().startswith("_REPETIDOS")   # cuarentena: copias sobrantes
                       # partes para Quipux, paquete para Claude y sus lecturas: armados por el
                       # programa, no son expediente (David 2026-12-30)
                       and not d.upper().endswith(("_QUIPUX", "_PAQUETE_CIERRE")) and d != "_lecturas"]
            for a in archivos:
                if a.startswith("~$") or not _RE_EXT.search(a):
                    continue
                p = r / a
                k = str(p.resolve()).lower()
                if k not in vistos:
                    vistos.add(k)
                    salida.append(p)
    return salida


def _huella(p: Path, cache: dict) -> str:
    if p not in cache:
        h = hashlib.sha1()
        with open(p, "rb") as f:
            for bloque in iter(lambda: f.read(1 << 20), b""):
                h.update(bloque)
        cache[p] = h.hexdigest()
    return cache[p]


def _copiasIguales(origen: Path, buscador: "Buscador", lector=None) -> tuple[list[Path], list[Path]]:
    """(iguales, parecidos): otros archivos con el MISMO contenido que `origen` (el mismo
    documento guardado dos veces) y, en la misma carpeta, los que solo cambian un número pegado
    al nombre, tienen las mismas hojas y casi el mismo texto («…_Comprobante_…» y
    «…_Comprobante1_…»). Sin texto leído no se afirma nada."""
    try:
        tam = origen.stat().st_size
    except OSError:
        return [], []
    sin_num = (lambda x: re.sub(r"(?<=[a-z])\d+(?=_|$)", "", x.lower()))
    iguales, parecidos = [], []
    for _s, q in buscador.por_ext.get(origen.suffix.lower().lstrip("."), []):
        if q == origen or any(_CARPETAS_SALIDA.match(x) for x in q.parent.parts):
            continue
        try:
            if q.stat().st_size == tam and _huella(q, buscador.huellas) == _huella(origen, buscador.huellas):
                iguales.append(q)
            elif lector is not None and q.parent == origen.parent and \
                    sin_num(q.stem) == sin_num(origen.stem) and \
                    _paginas(q, buscador.npags) == _paginas(origen, buscador.npags):
                a, b = lector.claveTodo(origen)[:3000], lector.claveTodo(q)[:3000]
                if a and b and difflib.SequenceMatcher(None, a, b).ratio() >= 0.9:
                    parecidos.append(q)
        except OSError:
            continue
    return iguales, parecidos


def _paginas(p: Path, cache: dict) -> int | None:
    if p not in cache:
        cache[p] = None
        if p.suffix.lower() == ".pdf":
            try:
                import pymupdf as fitz
                with fitz.open(p) as d:
                    cache[p] = d.page_count
            except Exception:
                pass
    return cache[p]


_VACIAS = {"de", "del", "la", "las", "el", "los", "y", "e", "a", "al", "en", "por", "para", "con",
           "nro", "no", "n", "pdf"}
# palabras de un NOMBRE de archivo que no dicen qué documento es («-signed-signed», «convenio»)
_NEUTRAS_NOMBRE = {"signed", "firmado", "firmada", "firmas", "convenio", "copia", "escaneado"}
_FIRMAS = {"signed", "firmado", "firmada"}


class Buscador:
    def __init__(self, archivos: list[Path]):
        self.por_ext: dict[str, list[tuple[str, Path]]] = {}
        for p in archivos:
            stem, ext = _claveArchivo(p.name)
            self.por_ext.setdefault(ext, []).append((stem, p))
        self.orden = {p: i for i, p in enumerate(archivos)}
        self.huellas: dict = {}
        self.npags: dict = {}
        self.manuales: set[Path] = set()   # puestos a mano en la carpeta de entrega
        # archivos que David dijo que NO son el documento de la fila que se está buscando
        # (salida/memoria_entrega.py); se cambia en cada fila
        self.vetados: set[Path] = set()
        self.convenio_pal: set[str] = set()   # palabras del código del convenio (029, gpi, ps…)
        # número del convenio y montos del índice: reconocen sus hojas en un reporte del banco
        self.datos_convenio: list[tuple[str, str]] = []
        self.lector = None                 # para comparar por contenido los que se llaman igual
        self.titulos: dict = {}            # fila -> lo hallado por título (_porTitulo)

    def candidatos(self, pedido: Pedido) -> tuple[list[Path], str]:
        """(rutas distintas en contenido, tipo de coincidencia: exacta|tolerante|parecida|'')"""
        stem, ext = _claveArchivo(pedido.nombre)
        lista = [(s, p) for s, p in self.por_ext.get(ext, []) if p not in self.vetados]
        exactos = [p for s, p in lista if s == stem]
        tipo = "exacta"
        if not exactos:
            pat = _patronTolerante(stem)
            exactos = [p for s, p in lista if pat.match(s)]
            tipo = "tolerante"
        if not exactos:
            mejor, puntaje = [], 0.0
            for s, p in lista:
                r = difflib.SequenceMatcher(None, stem, s).ratio()
                if r > puntaje + 1e-9:
                    mejor, puntaje = [p], r
                elif abs(r - puntaje) < 1e-9:
                    mejor.append(p)
            if puntaje >= SIMILITUD_MINIMA:
                exactos, tipo = mejor, f"parecida ({puntaje:.0%})"
            else:
                return [], ""
        # quitar copias del mismo documento: contenido identico, o mismo nombre y
        # mismas paginas (el mismo escaneo procesado dos veces). Gana la primera
        # carpeta elegida.
        # (mismo nombre y páginas pero texto claramente distinto NO es copia: son dos documentos)
        unicos, vistos = [], set()
        for p in sorted(exactos, key=lambda x: self.orden[x]):
            h = _huella(p, self.huellas)
            n = _paginas(p, self.npags)
            if h in vistos or (n is not None and ("pag", p.name.lower(), n) in vistos and not all(
                    _claramenteDistintos(p, u, self.lector) for u in unicos
                    if u.name.lower() == p.name.lower() and _paginas(u, self.npags) == n)):
                continue
            vistos.add(h)
            if n is not None:
                vistos.add(("pag", p.name.lower(), n))
            unicos.append(p)
        return unicos, tipo


    def porDocumento(self, documento: str) -> list[Path]:
        """Archivos cuyo NOMBRE son palabras del documento del indice, p. ej.
        'ACTA DE RECEPCION DEFINITIVA.pdf' para 'Acta de recepción definitiva del contrato
        041-GPI-PS-2021'. Gana el nombre mas completo; sin copias repetidas."""
        from salida.extraer_documento import equivalentesDe
        doc = set(normalizar(documento).split("_")) - _VACIAS
        if not doc:
            return []
        # «Acta de fiel cumplimiento» también acepta «ACTA DE RECEPCION DEFINITIVA.pdf»
        propias = set(doc)
        equivalentes = equivalentesDe(documento)
        for _x, y in equivalentes:
            doc |= set(y.split("_"))
        mejor, puntaje = [], (0, 0, 0)
        for ext, lista in self.por_ext.items():
            for stem, p in lista:
                if p in self.vetados:
                    continue
                # el código del propio convenio en el nombre no estorba (acta_cierre_convenio_nro_
                # 029-gpi-ps-2023…); el de OTRO convenio sí (sus números no están en el documento)
                neutras = _NEUTRAS_NOMBRE | self.convenio_pal
                pal = [w for w in stem.split("_") if w and w not in _VACIAS and w not in neutras]
                if not pal or not any(len(w) >= 5 for w in pal) or any(w not in doc for w in pal):
                    continue
                # el nombre propio gana al equivalente (si están las dos actas, va la pedida);
                # entre copias iguales, la que tiene más firmas (…-signed-signed-signed)
                if all(w in propias for w in pal):
                    rango = 100
                else:   # por equivalencia: la primera de EQUIVALENTES gana
                    rango = next((50 - i for i, (_x, y) in enumerate(equivalentes)
                                  if set(y.split("_")) <= set(pal)), 0)
                n = (rango, sum(len(w) for w in pal),
                     sum(w in _FIRMAS for w in stem.split("_")))
                if n > puntaje:
                    mejor, puntaje = [p], n
                elif n == puntaje:
                    mejor.append(p)
        if not mejor:
            # kardex = cuentas por cobrar: vale el archivo que nombra cualquiera de los dos
            from salida.extraer_documento import nombresDelMismo
            grupo = nombresDelMismo(documento)
            if grupo:
                mejor = [p for lista in self.por_ext.values() for stem, p in lista
                         if p not in self.vetados and any(f"_{x}_" in f"_{stem}_" for x in grupo)]
        unicos, vistos = [], set()
        for p in sorted(mejor, key=lambda x: self.orden[x]):
            h = _huella(p, self.huellas)
            if h not in vistos:
                vistos.add(h)
                unicos.append(p)
        return unicos

    def porCodigo(self, codigos: list[str], excluir: Path) -> list[Path]:
        """PDF sueltos cuyo NOMBRE tiene todos esos numeros de documento (p. ej.
        '2021-04-20_Oficio_0014-2021-ERTC-AMB.pdf'). Sin copias repetidas."""
        from salida.extraer_documento import claveCodigo
        if not codigos:
            return []
        hallados = [p for _, p in self.por_ext.get("pdf", [])
                    if p != excluir and p not in self.vetados
                    and all(k in claveCodigo(p.stem) for k in codigos)]
        unicos, vistos = [], set()
        for p in sorted(hallados, key=lambda x: self.orden[x]):
            h = _huella(p, self.huellas)
            if h not in vistos:
                vistos.add(h)
                unicos.append(p)
        return unicos


# ============================================================ documento dentro de un PDF grande
# El informe final (y sus versiones, borradores, índices, maestro) NO es un documento de
# respaldo: el informe no se cita a sí mismo y ningún enlace del índice debe llevar a él.
_RE_INFORME_NOMBRE = re.compile(
    r"informe[\W_]*(?:tecnico[\W_]*)?economico|liquidacion[\W_]*y[\W_]*cierre|"
    r"indice[\W_]*(?:de[\W_]*)?documentos|registro[\W_]*maestro|para[\W_]*claude|"
    r"^novedades_|^00_indice_|_indice(?:_quipux)?$|^paquete_para", re.IGNORECASE)
_RE_CARPETA_INFORME = re.compile(r"^09[\W_]*informe", re.IGNORECASE)
_RE_INFORME_TEXTO = re.compile(
    r"informe\s+tecnico\s+economico|liquidacion\s+y\s+cierre\s+del\s+convenio|"
    r"indice\s+de\s+documentos\s+de\s+respaldo|indice\s+de\s+la\s+carpeta\s+de\s+entrega|"
    r"indice\s+de\s+anexos\s+para\s+quipux", re.IGNORECASE)


def _sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def esInformeOIndice(p: Path, informe: Path | None = None, cache=None) -> bool:
    """True si `p` es el informe final (cualquier versión o formato), un índice de documentos,
    el registro maestro o algo armado para redactarlo. Por nombre, por carpeta 09_INFORME_CIERRE
    o por el título de su primera hoja (texto del PDF o el OCR ya guardado; no pasa OCR)."""
    if informe is not None and p.stem.lower() == Path(informe).stem.lower():
        return True
    if _RE_INFORME_NOMBRE.search(_sinTildes(p.stem)):
        return True
    if any(_RE_CARPETA_INFORME.match(x) for x in p.parent.parts):
        return True
    if p.suffix.lower() != ".pdf":
        return False
    try:
        import pymupdf as fitz
        with fitz.open(str(p)) as d:
            if "ARCHIVADOR_INDICE" in ((d.metadata or {}).get("keywords") or ""):
                return True
            texto = ""
            for i in range(min(2, d.page_count)):
                t = d[i].get_text("text") or ""
                if len(t.strip()) < 30 and cache is not None:
                    from salida.escaneado import huellaPagina
                    g = cache.get(huellaPagina(d, i))
                    t = (g or {}).get("t", "") if isinstance(g, dict) else ""
                texto += " " + t[:1500]
    except Exception:
        return False
    return bool(_RE_INFORME_TEXTO.search(" ".join(_sinTildes(texto).split())))


def quitarInformes(archivos: list[Path], informe: Path | None = None,
                   cache_ruta=None) -> tuple[list[Path], list[Path]]:
    """Separa (respaldos, informes/índices). Los segundos nunca se citan ni se copian."""
    cache = None
    try:
        from salida.escaneado import CacheOcr
        cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)
    except Exception:
        pass
    buenos, fuera = [], []
    for p in archivos:
        (fuera if esInformeOIndice(p, informe, cache) else buenos).append(p)
    return buenos, fuera


class EntregaDetenida(Exception):
    """El usuario pulsó Detener mientras se creaba la carpeta de entrega."""


class LectorGrandes:
    """Lee (una sola vez y con cache de OCR) los PDF grandes y los separa en documentos."""
    cancelado = None   # función: True si el usuario pulsó Detener

    def __init__(self, config: dict | None, cache_ruta, avance, esperar_ocr: bool = True):
        self.config = config
        self.cache_ruta = cache_ruta
        self.avance = avance
        # esperar_ocr=False: lo escaneado que aún no tiene texto NO se lee ahora (queda en
        # self.sin_leer: pdf -> hojas sin leer) y la entrega sigue con lo que ya está leído
        self.esperar_ocr = esperar_ocr
        self.sin_leer: dict[Path, int] = {}
        self.cache = None
        self.leidos: dict[Path, tuple[list[str], list] | Exception] = {}
        self.leidas: dict[Path, list[tuple[str, float]]] = {}
        self.claves: dict[Path, str] = {}

    def _leer(self, pdf: Path) -> list[tuple[str, float]]:
        if pdf not in self.leidas:
            from salida.escaneado import CacheOcr, textoPaginas
            if self.config is None:
                from config.cargador import cargarConfig
                self.config = cargarConfig()
            if self.cache is None:
                self.cache = CacheOcr(Path(self.cache_ruta) if self.cache_ruta else None)
            faltan: list[int] = []
            self.leidas[pdf] = textoPaginas(pdf, self.config, self.cache, avance=self.avance,
                                            cancelado=self.cancelado,
                                            etiqueta=f"Leyendo {pdf.name} para buscar el documento: ",
                                            sin_ocr=not self.esperar_ocr, faltan=faltan)
            if faltan:
                self.sin_leer[pdf] = max(self.sin_leer.get(pdf, 0), len(faltan))
        return self.leidas[pdf]

    def claveTodo(self, pdf: Path) -> str:
        """Texto entero del PDF como clave de codigos ('' si no se pudo leer)."""
        if pdf not in self.claves:
            from salida.extraer_documento import claveCodigo
            try:
                self.claves[pdf] = claveCodigo(" ".join(t for t, _ in self._leer(pdf)))
            except Exception:
                self.claves[pdf] = ""
        return self.claves[pdf]

    def documentos(self, pdf: Path):
        if pdf not in self.leidos:
            try:
                from salida.extraer_documento import separar
                leidas = self._leer(pdf)
                textos = [t for t, _ in leidas]
                self.avance(f"Separando los documentos de {pdf.name}…")
                self.leidos[pdf] = (textos, separar(textos, [c for _, c in leidas]))
            except Exception as e:  # PDF danado, sin OCR...: se informa, no se cae la entrega
                self.leidos[pdf] = e
        return self.leidos[pdf]

    def hojas(self, pdf: Path, paginas: list[int]) -> tuple[list[str], list[float]] | None:
        """Texto de esas hojas (0-based); solo se pasa OCR a esas. None si no se pudo leer."""
        leido = self.leidos.get(pdf)
        if isinstance(leido, tuple):
            textos = leido[0]
            return [textos[p] for p in paginas], [100.0] * len(paginas)
        try:
            from salida.escaneado import CacheOcr, textoPaginas
            if self.config is None:
                from config.cargador import cargarConfig
                self.config = cargarConfig()
            if self.cache is None:
                self.cache = CacheOcr(Path(self.cache_ruta) if self.cache_ruta else None)
            faltan: list[int] = []
            leidas = textoPaginas(pdf, self.config, self.cache, avance=self.avance, solo=list(paginas),
                                  cancelado=self.cancelado,
                                  etiqueta=f"Leyendo {pdf.name} para separar sus documentos: ",
                                  sin_ocr=not self.esperar_ocr, faltan=faltan)
            if faltan:
                self.sin_leer[pdf] = max(self.sin_leer.get(pdf, 0), len(faltan))
            return [leidas[p][0] for p in paginas], [float(leidas[p][1]) for p in paginas]
        except Exception:
            return None


def _palabrasHoja(texto: str) -> frozenset:
    return frozenset(w for w in normalizar(texto).split("_") if len(w) >= 3 and not w.isdigit())


def _claramenteDistintos(a: Path, b: Path, lector) -> bool:
    """Los dos PDF se leen y su primera hoja no se parece en nada."""
    if lector is None or a.suffix.lower() != ".pdf":
        return False
    ta, tb = lector.hojas(a, [0]), lector.hojas(b, [0])
    if not ta or not tb:
        return False
    x, y = _palabrasHoja(ta[0][0]), _palabrasHoja(tb[0][0])
    return len(x) >= 12 and len(y) >= 12 and len(x & y) / len(x | y) < 0.25


def _contenidoEn(chico: Path, grande: Path, buscador: "Buscador", lector: LectorGrandes) -> bool:
    """True si (casi) todas las hojas de `chico` estan tambien en `grande` (mismo documento,
    uno con mas hojas o escaneado otra vez). Compara el texto de cada hoja."""
    na, nb = _paginas(chico, buscador.npags), _paginas(grande, buscador.npags)
    if not na or not nb or na > nb:
        return False
    a = lector.hojas(chico, list(range(na)))
    b = lector.hojas(grande, list(range(nb)))
    if a is None or b is None:
        return False
    pa = [_palabrasHoja(t) for t in a[0]]
    pb = [_palabrasHoja(t) for t in b[0]]
    con_texto = [x for x in pa if len(x) >= 15]
    if not con_texto:
        return False      # hojas sin texto legible: no se puede asegurar que sean iguales
    iguales = sum(1 for x in con_texto
                  if any(len(x & y) / len(x | y) >= 0.5 for y in pb if y))
    return iguales / len(con_texto) >= 0.8


def _parecidos(a: Path, b: Path) -> bool:
    """Nombres que pueden ser el mismo documento: igual nombre (sin la fecha del inicio) o
    los mismos numeros ('Memorando_PCIS-2021-00111-M' y 'Memorando_IMI-PCIS-2021-00111-M')."""
    sa = normalizar(_RE_FECHA_INICIO.sub("", a.stem))
    sb = normalizar(_RE_FECHA_INICIO.sub("", b.stem))
    if sa == sb:
        return True
    na = {w.lstrip("0") for w in sa.split("_") if w.isdigit() and len(w) >= 3}
    nb = {w.lstrip("0") for w in sb.split("_") if w.isdigit() and len(w) >= 3}
    return bool(na) and (na <= nb or nb <= na)


def _quitarRepetidos(copias: list, buscador: "Buscador", lector: LectorGrandes) -> list:
    """Dentro de una fila del indice: si dos PDF son el mismo documento (aunque tengan otro
    nombre o uno tenga mas hojas), se queda el de mas hojas y el otro no se copia."""
    pdfs = [i for i, c in enumerate(copias) if c[1].suffix.lower() == ".pdf"]
    if len(pdfs) < 2:
        return copias
    quitar: dict[int, int] = {}
    orden = sorted(pdfs, key=lambda i: -(_paginas(copias[i][1], buscador.npags) or 0))
    for k, i in enumerate(orden):
        if i in quitar:
            continue
        for j in orden[k + 1:]:
            if j not in quitar and _parecidos(copias[j][1], copias[i][1]) and \
                    _contenidoEn(copias[j][1], copias[i][1], buscador, lector):
                quitar[j] = i
    if not quitar:
        return copias
    salida = []
    for i, (ped, origen, estado, obs) in enumerate(copias):
        if i in quitar:
            continue
        repetidos = [copias[j][1] for j, k in quitar.items() if k == i]
        if repetidos:
            nota = " ".join(
                f"«{r.name}» ({_paginas(r, buscador.npags)} hojas, en {r.parent.name}) es el mismo "
                f"documento con menos hojas: no se copió." for r in repetidos)
            obs = " ".join(x for x in (re.sub(r"Hay \d+ archivos distintos con ese nombre; se "
                                              r"copian todos\.", "", obs).strip(), nota) if x)
        salida.append((ped, origen, estado, obs))
    return salida


def _partirFila(ent: EntradaIndice, origen: Path, paginas: list[int] | None, buscador: "Buscador",
                lector: LectorGrandes) -> list[tuple[list[int], str, date | None]]:
    """Fila del indice que nombra VARIOS documentos (facturas, comprobantes...): cada documento
    por separado, con su propio nombre. [] si no es una fila-grupo o no hay mas de uno."""
    from salida import extraer_documento as ed
    if origen.suffix.lower() != ".pdf" or not ed.esGrupo(ent.documento):
        return []
    hojas = paginas if paginas is not None else list(range(_paginas(origen, buscador.npags) or 0))
    if len(hojas) < 2:
        return []
    leido = lector.hojas(origen, hojas)
    if leido is None:
        return []
    docs = ed.partirGrupo(*leido)
    if len(docs) < 2:
        return []
    global _TIPOS_VALIDOS
    if _TIPOS_VALIDOS is None:
        from extraccion.metadatos import ExtractorMetadatos
        _TIPOS_VALIDOS = set(ExtractorMetadatos().tipos)
    salida = []
    for rel, meta in docs:
        try:
            f = date.fromisoformat(meta["fecha"]) if meta["fecha"] else None
        except ValueError:
            f = None
        salida.append(([hojas[i] for i in rel],
                       ed.nombreDocumento(meta, _TIPOS_VALIDOS, leido[0][rel[0]]), f))
    return salida


_TIPOS_VALIDOS = None
_RE_SIN_NUMERO = re.compile(r"sin[ _-]*n[uú]mero|sin[ _-]*fecha", re.IGNORECASE)


def _nombreSerio(ent: EntradaIndice, origen: Path, archivos_fila: int,
                 lector: LectorGrandes) -> str:
    """Nombre del archivo en la entrega: el documento tal como esta en el indice (si la fila
    tiene un solo archivo). Si la fila tiene varios, el nombre del archivo, salvo que diga
    'SIN NUMERO': entonces el tipo y numero leidos de su primera hoja, o el del indice."""
    from salida import extraer_documento as ed
    resto = " ".join(_RE_FECHA_INICIO.sub("", origen.stem).replace("_", " ").split())
    if archivos_fila == 1 and ent.documento:
        return ed.nombreSeguro(ent.documento)
    if not _RE_SIN_NUMERO.search(resto) or not ent.documento:
        return ed.nombreSeguro(resto or origen.stem)
    if origen.suffix.lower() == ".pdf":
        leido = lector.hojas(origen, [0])
        if leido and leido[0][0].strip():
            global _TIPOS_VALIDOS
            from extraccion.metadatos import ExtractorMetadatos
            ext = ExtractorMetadatos()
            if _TIPOS_VALIDOS is None:
                _TIPOS_VALIDOS = set(ext.tipos)
            m = ext.extraerMetadatos(leido[0][0])
            meta = {"tipo": m["tipo"]["valor"] or "", "numero": m["numero"]["valor"] or ""}
            if meta["numero"] and meta["tipo"] in _TIPOS_VALIDOS:
                return ed.nombreSeguro(ed.nombreDocumento(meta, _TIPOS_VALIDOS, leido[0][0]))
            titulo = ed.tituloDe(leido[0][0])
            if titulo and not _RE_SIN_NUMERO.search(titulo):
                return ed.nombreSeguro(titulo)
    return ed.nombreSeguro(ent.documento)


_RE_PROCESO = re.compile(r"^\s*procesos?\b(?!\s+de\s+pago)", re.IGNORECASE)
_CARPETAS_SALIDA = re.compile(r"^(ENTREGA_|_REPETIDOS|_REEMPLAZADOS_|\.~)", re.IGNORECASE)


def _noHallado(ent: EntradaIndice, convenio: str) -> str:
    """Explica qué se buscó, para que el usuario sepa qué buscar él."""
    from salida import extraer_documento as ed
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    que = [b.mostrar(k) for k in b.codigos + b.numeros]
    from salida.titulo_documento import palabrasTitulo
    if not que and palabrasTitulo(ent.documento):
        return ("El índice no nombra un archivo ni da un número. Se buscó por su título dentro de TODOS los "
                "PDF de las carpetas y ninguno lo lleva. Si lo tiene, use «Usar otro archivo…» en la revisión "
                "o póngalo en la carpeta de entrega y pulse «Actualizar carpeta».")
    if not que:
        return ("El índice no nombra un archivo ni da un número para buscarlo (p. ej. una "
                "consulta en un portal): no hay nada que copiar.")
    tipo = b.tipo.capitalize() if b.tipo else "documento"
    return (f"El índice no nombra un archivo. Se buscó dentro de TODOS los PDF de las carpetas "
            f"un {tipo} con {' / '.join(que)} en su encabezado y no apareció: puede que no esté "
            "escaneado o que el número se lea mal. Si lo tiene, póngalo en la carpeta de entrega "
            "y pulse «Actualizar carpeta»: se ubica y se renombra solo.")


def _citadoEn(ent: EntradaIndice, buscador: "Buscador", lector: "LectorGrandes", convenio: str,
              resultados: list, maximo: int = 8) -> list[tuple]:
    """¿Qué PDF de las carpetas CITAN este documento? Lista de (pdf, «hoja n», resultado de la
    entrega que copió ese pdf o None, frase donde lo cita, (documento que cita, cláusula)), los
    entregados primero. Se listan TODOS los lugares (hasta `maximo`; David 2026-12-21).
    1) por su número fuerte (IMI-OP-2026-00086-O);
    2) si no tiene número, por lo que dice y su fecha: «con fecha 14 de agosto de 2024 se
       aprobaron los estudios definitivos» (caso David 2026-12-15). Una obligación («se
       compromete a elaborar los estudios») no cuenta."""
    from salida import extraer_documento as ed
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    fuertes = [k for k in b.codigos if not ed.esDebil(k)]
    por_numero = None
    numeros = list(b.numeros) + [k.strip("_") for k in b.codigos if ed.esDebil(k)]
    if not fuertes and numeros:
        # «Acta Nro. 011»: su tipo pegado a su número («ACTA NRO. 011-2023» arriba de la
        # Resolución GAD-MI-071-2023-SG que la cita; caso David 2026-12-21)
        if not b.tipo:
            return []
        tipo_c = re.escape(ed.claveCodigo(b.tipo).strip("_"))
        por_numero = re.compile(rf"_{tipo_c}_(?:(?:nr0|n0|n|num|numer0)_)?0*(?:{'|'.join(map(re.escape, numeros))})_")
    palabras = [] if (fuertes or por_numero) else ed.palabrasCita(ent.documento, [convenio])
    if not (fuertes or por_numero) and not ed.necesarias(palabras)[0]:
        return []
    if por_numero is not None:
        def filtro(todo):
            return bool(por_numero.search(todo))
    elif fuertes:
        def filtro(todo):
            return any(k in todo for k in fuertes)
    elif ent.fecha is not None:
        fechas = [ed.claveCodigo(f) for f in ed._fechasCita(ent.fecha)]

        def filtro(todo):
            return any(f in todo for f in fechas)
    else:
        primera = ed.necesarias(palabras)[0][0]

        def filtro(todo):
            return any("_" + f.replace("o", "0") in todo for f in primera)
    entregados: dict = {}
    for r in resultados:
        if r.destino is not None and r.origen is not None:
            entregados.setdefault(r.origen, []).append(r)
    pdfs = [p for _, p in buscador.por_ext.get("pdf", [])
            if p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts)]
    pdfs.sort(key=lambda p: (p not in entregados, buscador.orden[p]))
    mostrados = [b.mostrar(c) for c in fuertes]
    salida: list[tuple] = []
    for p in pdfs:
        if not filtro(lector.claveTodo(p)):
            continue
        leido = lector.documentos(p)
        if isinstance(leido, Exception):
            continue
        textos = leido[0]
        if ed.esTrabajoPropio(p.name, textos[0] if textos else ""):
            continue        # el propio informe de cierre cita todo: no es respaldo
        # cada documento del PDF que lo cita va aparte (el convenio en la hoja 3 y un oficio en
        # la hoja 5 del mismo expediente son dos lugares distintos; David 2026-12-21)
        grupos: dict = {}
        for n, t in enumerate(textos):
            if por_numero is not None:
                m = por_numero.search(ed.claveCodigo(t or ""))
                if not m:
                    continue
                f = ed.fraseCodigo(t or "", [m.group(0).strip("_").replace("_", " ")])
            elif fuertes:
                k = ed.claveCodigo(t or "")
                if not any(c in k for c in fuertes):
                    continue
                f = ed.fraseCodigo(t or "", mostrados)
            else:
                f = ed.citaEnTexto(palabras, ent.fecha, t or "")
                if not f:
                    continue
            donde = ed.dondeSeCita(textos, n, mostrados)
            g = grupos.setdefault(donde[0], [[], f, donde])
            g[0].append(n)
            g[1] = g[1] or f
        for hojas, frase, donde in grupos.values():
            # la entrega que copió ESAS hojas (no otro documento sacado del mismo expediente)
            r = next((x for x in entregados.get(p, []) if x.hojas is None or hojas[0] in x.hojas),
                     None)
            if r is not None and r.destino is not None and not r.destino.exists():
                r = None
            salida.append((p, "hoja " + ed.rangoTexto(hojas[:3]), r, frase, donde))
        if len(salida) >= maximo:
            break
    return salida


def _lugarCita(c: tuple) -> str:
    """«Convenio N° 029-GPI-PS-2023, cláusula primera, hoja 11 de «1755….pdf»»."""
    p, hojas = c[0], c[1]
    doc, clausula = c[4] if len(c) > 4 else ("", "")
    return ", ".join(x for x in (doc, clausula, f"{hojas} de «{p.name}»") if x)


def _textoCita(citas: list[tuple]) -> str:
    """«Citado en Convenio N° 029-GPI-PS-2023, cláusula primera, hoja 11 de «a.pdf»: «… frase …»;
    también citado en …» (todos los lugares, David 2026-12-21)."""
    c0 = citas[0]
    r, frase = c0[2], c0[3]
    t = f"Citado en {_lugarCita(c0)}"
    if frase:
        t += f": «…{frase[:220]}…»"
    if r is not None and r.destino is not None:
        t += f". Ese documento va en la entrega como «{r.destino.name}»"
    if len(citas) > 1:
        t += ". También citado en " + "; ".join(_lugarCita(c) for c in citas[1:])
    return t + "."


def _porEncabezado(ent: EntradaIndice, buscador: "Buscador", lector: "LectorGrandes",
                   convenio: str, excluir: Path | None = None):
    """Documento sin número: la hoja cuyo encabezado lleva sus palabras («Banco Central»,
    «reporte») y su fecha. Siempre «para revisar». (pdf, hojas|None, False, obs) o None."""
    from salida import extraer_documento as ed
    datos = buscador.datos_convenio
    if ent.fecha is None and not datos:
        return None
    palabras = ed.palabrasCita(ent.documento, [convenio])
    if not ed.necesarias(palabras)[0]:
        return None
    if ent.fecha is None:
        # solo un reporte del banco; «Estudios definitivos (USD …)» sin fecha sigue por la cita
        # indirecta (caso David 2026-12-16)
        if not ed.esReporteBanco(palabras):
            return None
        return _porEncabezadoYDatos(ent, palabras, buscador, lector, excluir)
    fechas = [ed.claveCodigo(f) for f in ed._fechasCita(ent.fecha)]
    pdfs = [p for _, p in buscador.por_ext.get("pdf", []) if p not in buscador.vetados and p != excluir
            and (p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts))]
    pdfs.sort(key=lambda p: (p not in buscador.manuales, buscador.orden[p]))
    for p in pdfs:
        todo = lector.claveTodo(p)
        if not any(f in todo for f in fechas):
            continue
        leido = lector.documentos(p)
        if isinstance(leido, Exception):
            continue
        textos = leido[0]
        if ed.esTrabajoPropio(p.name, textos[0] if textos else ""):
            continue
        hojas = [i for i, t in enumerate(textos) if ed.encabezadoDice(palabras, ent.fecha, t or "")]
        if not hojas:
            continue
        hojas = hojas[:3]
        if len(hojas) >= len(textos):
            return p, None, False, (f"Se halló por lo que dice su encabezado y su fecha en «{p.name}»: "
                                    "revise que sea el documento.")
        return p, hojas, False, (f"Se halló por lo que dice su encabezado y su fecha: hoja "
                                 f"{ed.rangoTexto(hojas)} de {len(textos)} de «{p.name}». Revise "
                                 "que sea el documento.")
    return None


def _porEncabezadoYDatos(ent: EntradaIndice, palabras, buscador: "Buscador",
                         lector: "LectorGrandes", excluir: Path | None = None):
    """Sin número ni fecha en el índice («Reporte BCE»): la hoja cuyo encabezado dice lo que es y
    que trae el número del convenio o un monto del índice. Siempre «para revisar»."""
    from salida import extraer_documento as ed
    pdfs = [p for _, p in buscador.por_ext.get("pdf", []) if p not in buscador.vetados and p != excluir
            and (p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts))]
    pdfs.sort(key=lambda p: (p not in buscador.manuales, buscador.orden[p]))
    for p in pdfs:
        todo = lector.claveTodo(p)
        if not any(ed.tieneDato(ed.claveCodigo(k), todo) or ed.tieneDato(k, todo)
                   or (v.startswith("USD") and ed.tieneMontoOcr(k, todo))
                   for k, v in buscador.datos_convenio):
            continue
        leido = lector.documentos(p)
        if isinstance(leido, Exception):
            continue
        textos = leido[0]
        if ed.esTrabajoPropio(p.name, textos[0] if textos else ""):
            continue
        r = _obsPorDatos(ed.hojasPorDatos(palabras, buscador.datos_convenio, textos), textos, p)
        if r:
            return (p,) + r
    return None


def _obsPorDatos(halladas: list[tuple[int, str]], textos: list[str], p: Path):
    """(hojas|None, False, obs) para lo hallado por encabezado + dato del convenio, o None."""
    from salida import extraer_documento as ed
    if not halladas:
        return None
    hojas = [i for i, _ in halladas][:3]
    dato = halladas[0][1]
    if len(hojas) >= len(textos):
        return None, False, (f"Se halló por lo que dice su encabezado y por un dato del convenio "
                             f"({dato}) en «{p.name}»: revise que sea el documento.")
    return hojas, False, (f"Se halló por lo que dice su encabezado y por un dato del convenio "
                          f"({dato}): hoja {ed.rangoTexto(hojas)} de {len(textos)} de "
                          f"«{p.name}». Revise que sea el documento.")


def _pdfsDeRespaldo(buscador: "Buscador") -> list[Path]:
    """PDF donde se busca: sin los vetados de la fila ni las carpetas de entregas anteriores."""
    return [p for _, p in buscador.por_ext.get("pdf", []) if p not in buscador.vetados and (
            p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts))]


def _hallazgosPorTitulo(ent: EntradaIndice, buscador: "Buscador", lector: LectorGrandes,
                        convenio: str) -> list:
    """Todos los PDF que LLEVAN el título que pide la fila, el mejor respaldado primero y sin copias
    del mismo documento (salida/titulo_documento)."""
    from salida import extraer_documento as ed
    from salida import titulo_documento as td
    if not td.palabrasTitulo(ent.documento):
        return []
    clave = (ent.documento, ent.fecha, frozenset(buscador.vetados))
    if clave in buscador.titulos:
        return buscador.titulos[clave]
    hallados, vistos = [], set()
    for p in sorted(_pdfsDeRespaldo(buscador), key=lambda x: buscador.orden[x]):
        try:
            h = _huella(p, buscador.huellas)
        except OSError:
            continue
        if h in vistos:
            continue
        vistos.add(h)
        try:
            textos = [t for t, _ in lector._leer(p)]
        except EntregaDetenida:
            raise
        except Exception:
            continue          # dañado o sin OCR: se informa aparte
        if ed.esTrabajoPropio(p.name, textos[0] if textos else "") and \
                not ed.pideTrabajoPropio(ent.documento):
            continue
        x = td.hallarEnPdf(ent.documento, ent.fecha, convenio, p, textos)
        if x is not None:
            hallados.append(x)
    hallados.sort(key=lambda x: (not any(a.startswith("su fecha") for a in x.apoyos), -len(x.apoyos),
                                 x.pdf not in buscador.manuales, x.hojas[0] > 0, -len(x.hojas),
                                 buscador.orden[x.pdf]))
    unicos: list = []
    for x in hallados:       # otro escaneo del mismo documento no es una duda
        if not any(len(x.hojas) == x.total and len(u.hojas) == u.total
                   and _contenidoEn(x.pdf, u.pdf, buscador, lector) for u in unicos):
            unicos.append(x)
    buscador.titulos[clave] = unicos
    return unicos


def _porTitulo(ent: EntradaIndice, buscador: "Buscador", lector: LectorGrandes, convenio: str,
               excluir: Path | None = None):
    """Fila SIN número: el PDF que lleva su título, se llame como se llame (David 2026-12-23).
    (pdf, hojas|None, seguro, obs) o None. Seguro solo si además trae la fecha del índice (o, si el
    índice no da fecha, el número del convenio) y no hay otro igual de bueno; el monto no decide."""
    hallados = [x for x in _hallazgosPorTitulo(ent, buscador, lector, convenio) if x.pdf != excluir]
    if not hallados:
        return None
    x = hallados[0]
    con_fecha = any(a.startswith("su fecha") for a in x.apoyos)
    rivales = [y for y in hallados[1:] if len(y.apoyos) >= len(x.apoyos)
               and any(a.startswith("su fecha") for a in y.apoyos) == con_fecha]
    seguro = not rivales and (con_fecha if ent.fecha else bool(x.apoyos) and not x.hojas[0])
    obs = f"Se halló por su contenido: {x.donde()}, lleva el título «{x.titulo[:90]}»"
    if x.apoyos:
        obs += " y trae " + " y ".join(x.apoyos)
    obs += "."
    if ent.fecha and not con_fecha:
        obs += f" No se leyó en él la fecha del índice ({ent.fecha:%d/%m/%Y}): revíselo."
    if len(hallados) > 1:
        obs += (" Otros con ese título: " + "; ".join(y.donde() for y in hallados[1:4]) + "."
                + (" Elija cuál es." if rivales else ""))
    return x.pdf, (None if len(x.hojas) >= x.total else x.hojas), seguro, obs


def _hojasDeFirmas(ent: EntradaIndice, principal: Path, hojas: list[int] | None, buscador: "Buscador",
                   lector: LectorGrandes, convenio: str) -> list[tuple[Path, bool, str]]:
    """El documento está partido: el final con las firmas quedó en OTRO archivo (David 2026-12-23,
    acta de fiel cumplimiento del 179). [(pdf, seguro, obs)]; [] si no falta nada o no aparece."""
    from salida import extraer_documento as ed
    from salida import titulo_documento as td
    textos = [t for t, _ in lector.leidas.get(principal, [])]
    if hojas:
        textos = [textos[i] for i in hojas if i < len(textos)]
    if not textos or len(textos[-1].strip()) < ed.MIN_TEXTO_VERIFICAR or td.tieneCierre(textos[-1]):
        return []
    halladas, vistos = [], set()
    for p in sorted(_pdfsDeRespaldo(buscador), key=lambda x: buscador.orden[x]):
        if p == principal or (_paginas(p, buscador.npags) or 99) > ed.MAX_HOJAS_INCOMPLETO:
            continue
        h = _huella(p, buscador.huellas)
        suyas = [t for t, _ in lector.leidas.get(p, [])]
        if h in vistos or not td.esHojaDeFirmas(ent.documento, convenio, suyas):
            continue
        vistos.add(h)
        n = ed.textoNorm(" ".join(suyas))
        halladas.append((p, any(ed.tieneDato(k, n) for k in ed.datosCitados(ent.documento))))
    return [(p, monto and len(halladas) == 1, (
        f"Es el final con las firmas, que está en otro archivo («{p.name}»): no lleva título, nombra "
        f"este documento y el convenio {convenio}" + (" y trae un monto de la fila." if monto else ".")
        + ("" if len(halladas) == 1 else " Hay más de una hoja así: revise cuál es.")))
        for p, monto in halladas]


def _pdfsSinTexto(buscador: "Buscador", lector: LectorGrandes) -> list[Path]:
    """PDF que se abren pero de los que no se leyó nada (escaneado sin OCR o que el OCR no entiende)."""
    malos = {p for p, _ in pdfsIlegibles(_pdfsDeRespaldo(buscador))}
    return [p for p in _pdfsDeRespaldo(buscador) if p not in malos and not any(
            len((t or "").strip()) >= 30 for t, _ in lector.leidas.get(p, []))
            and (p in lector.leidas or p in lector.claves)]


def _podriaSer(ent: EntradaIndice, p: Path, convenio: str) -> bool:
    """El nombre del archivo sin texto apunta a esta fila (su número, su título o su fecha)."""
    from salida import extraer_documento as ed
    from salida.titulo_documento import palabrasTitulo
    if ed.nombreTieneNumero(ed.preparar(ent.documento, ent.fecha, excluir=[convenio]), p.stem):
        return True
    pal = palabrasTitulo(ent.documento)
    if pal and all(f"_{w}" in ed.textoNorm(p.stem) for w in pal):
        return True
    return ent.fecha is not None and _fechaDelNombre(p.name) == ent.fecha


def _motivo(r: "Resultado", lector: LectorGrandes, convenio: str, n_pdf: int) -> str:
    """Qué se buscó, qué se encontró y en qué hoja (David 2026-12-23). Solo con lo ya leído."""
    from salida import extraer_documento as ed
    from salida import titulo_documento as td
    if r.estado == NO_APLICA or (r.entrada.clase == "cita" and r.origen is None):
        return ""
    ent = r.entrada
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    if not b.codigos and convenio and ed.claveCodigo(convenio) in ed.claveCodigo(ent.documento):
        b = ed.preparar(ent.documento, ent.fecha)     # la fila ES el convenio: su número sí cuenta
    pal = td.palabrasTitulo(ent.documento)
    busco = []
    if _RE_EXT.search(r.pedido.nombre or ""):
        busco.append(f"el archivo «{r.pedido.nombre}»")
    if b.codigos or b.numeros:
        busco.append("el número " + " / ".join(b.mostrar(k) for k in b.codigos + b.numeros))
    elif pal:
        busco.append("el título «" + re.sub(r"\s*\(.*", "", ent.documento).strip() + "»")
    else:
        busco.append(f"«{ent.documento}» (el índice no da número ni un título propio)")
    if ent.fecha:
        busco.append(f"la fecha {ent.fecha:%d/%m/%Y}")
    t = "Se buscó: " + ", ".join(busco) + ". Se encontró: "
    if r.estado == SOLO_CITADO:
        return t + f"solo menciones; la primera en {r.detalle}. Ningún PDF es el documento."
    if r.estado == SIN_TEXTO:
        return t + f"«{r.detalle}», pero no tiene texto que se pueda leer."
    if r.origen is None:
        return t + f"nada que lo sea en los {n_pdf} PDF revisados."
    textos = [x for x, _ in lector.leidas.get(r.origen, [])]
    hojas = [i for i in (r.hojas or range(len(textos))) if i < len(textos)]
    if r.estado in (NO_COINCIDE, NO_ADENTRO, CITA_INDIRECTA, FISICO):
        i = next((i for i in range(len(textos)) if any(
            ed._buscar(k, ed.claveCodigo(textos[i])) for k in b.codigos)), None)
        return t + f"«{r.origen.name}»" + (f", lo nombra en la hoja {i + 1}" if i is not None else "") + (
            ", pero no es el documento." if r.estado != FISICO else ".")
    for i in hojas:
        k = next((k for k in b.codigos if ed.mencionPropia(k, textos[i])), None)
        n = next((n for n in b.numeros if re.search(ed.patronNumero(n, b.tipo), ed.claveCodigo(
            ed.encabezado(textos[i])))), None)
        titulo = "" if b.codigos or b.numeros else td.tieneTitulo(ent.documento, textos[i], i > 0)
        que = (f"su número {b.mostrar(k)}" if k else b.mostrar(n) if n else
               f"su título «{titulo[:70]}»" if titulo else "")
        if que:
            return t + f"{que} en la hoja {i + 1} de «{r.origen.name}»."
    if textos and td.esHojaDeFirmas(ent.documento, convenio, textos):
        return t + f"su hoja final con las firmas en «{r.origen.name}»."
    if not any(len(textos[i].strip()) >= 30 for i in hojas):
        return t + f"«{r.origen.name}», por su nombre; no se leyó texto en él para confirmarlo."
    return t + f"«{r.origen.name}»; su número o título no se leyó con claridad en las hojas."


def _avisosDelIndice(resultados: list, buscador: "Buscador", lector: LectorGrandes, convenio: str) -> None:
    """Filas cuyo monto o tipo no cuadra con lo que dicen los documentos: SOLO se avisa, ni la fila ni
    el estado cambian (David 2026-12-23)."""
    from salida import extraer_documento as ed
    from salida import titulo_documento as td
    paginas = []
    for p in _pdfsDeRespaldo(buscador):
        textos = [t for t, _ in lector.leidas.get(p, [])]
        if textos and not ed.esTrabajoPropio(p.name, textos[0]):
            paginas += [(p.name, i + 1, t) for i, t in enumerate(textos)]
    for r in resultados:
        doc = r.entrada.documento
        b = ed.preparar(doc, r.entrada.fecha, excluir=[convenio])
        avisos = [td.avisoMonto(doc, paginas), td.avisoTipo(doc, b.codigos, paginas)]
        textos = [t for t, _ in lector.leidas.get(r.origen, [])] if r.origen else []
        if r.hojas is not None:
            textos = [textos[i] for i in r.hojas if i < len(textos)]
        montos = [m.group(1) for m in ed._RE_MONTO.finditer(doc or "")]
        # los otros archivos de la misma fila (documento partido) también cuentan
        if (montos and r.destino is not None and r.estado in ("Copiado", "Copiado - revisar", EXTRAIDO,
                                                              EXTRAIDO_REVISAR)
                and sum(x.entrada is r.entrada for x in resultados) == 1
                and textos and all(len(t.strip()) >= 30 for t in textos)):
            n = ed.textoNorm(" ".join(textos))
            if not any(ed.tieneDato(ed.textoNorm(m), n) or ed.tieneMontoOcr(ed.textoNorm(m), n)
                       for m in montos):
                avisos.append(f"En «{r.origen.name}» no se leyó el monto del índice (USD {', '.join(montos)}).")
        r.aviso = " ".join(a for a in avisos if a)


def _porContenido(ent: EntradaIndice, buscador: "Buscador", lector: LectorGrandes, convenio: str,
                  ya_usados: set[Path], excluir: Path | None = None, min_hojas: int = 0):
    """Busca el documento de la fila por lo que DICE (número en el encabezado, fecha, tipo)
    en todos los PDF de las carpetas, aunque el archivo tenga otro nombre (p. ej. lo
    escaneado y separado por el Archivador). Devuelve (pdf, hojas|None, seguro, obs) o None."""
    from salida import extraer_documento as ed
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    if not (b.codigos or b.numeros):
        # solo con tipo y fecha, en todas las carpetas, se confundiría; sí vale una hoja cuyo
        # ENCABEZADO dice lo que es y que trae su fecha (el reporte del BCE dentro del PDF de
        # Financiero, caso David 2026-12-15)
        return (_porTitulo(ent, buscador, lector, convenio, excluir)
                or _porEncabezado(ent, buscador, lector, convenio, excluir))
    pdfs = [p for _, p in buscador.por_ext.get("pdf", []) if p not in buscador.vetados and (
            p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts))]

    def prioridad0(p: Path):
        return 0 if p in buscador.manuales else 1   # lo que el usuario puso a mano, primero

    def prioridad(p: Path):
        k = ed.claveCodigo(p.stem)
        return (prioridad0(p), 0 if any(c in k for c in b.codigos) else
                1 if ent.fecha and _fechaDelNombre(p.name) == ent.fecha else 2,
                p in ya_usados, buscador.orden[p])

    patrones = [re.compile(ed.patronNumero(n, b.tipo)) for n in b.numeros]
    patrones += [re.compile(x) for x in map(ed.patronParecido, b.codigos) if x and b.tipo]
    # archivo suelto cuyo NOMBRE ya lleva el número (2022-11-24_Memorando_GPI-NA-DGVI-2022-797-M
    # .pdf), aunque su OCR no lo lea bien (caso David 2026-12-14)
    for p in sorted(pdfs, key=prioridad):
        if p == excluir or not ed.nombreTieneNumero(b, p.stem):
            continue
        n = _paginas(p, buscador.npags) or 0
        if not n or n > ed.MAXIMO_COPIA_ENTERA or n < min_hojas:
            continue
        if ed.esTrabajoPropio(p.name) and not ed.pideTrabajoPropio(ent.documento):
            continue
        leido0 = lector.hojas(p, [0])
        otro = ed.otroTipoPropio(b, leido0[0][0]) if leido0 and leido0[0] else ""
        if otro or (leido0 and leido0[0] and ed.soloLaCita(b, leido0[0][0])):
            # «2020-12-23_Acta_39-2020.pdf» cuya hoja 1 es la RESOLUCIÓN GAD-MI-261-2020-SG (que
            # cita el acta de la sesión): el nombre no manda (caso David 2026-12-23)
            continue
        exacto = not b.codigos or any(k.replace("_", "") in ed.claveCodigo(p.stem).replace("_", "")
                                      for k in b.codigos)
        return p, None, False, (f"Se halló por el NOMBRE del archivo «{p.name}»"
                                + ("" if exacto else " (con una letra distinta)")
                                + ": revise que sea el documento.")
    vistos: set[str] = set()
    for p in sorted(pdfs, key=prioridad):
        try:
            h = _huella(p, buscador.huellas)
        except OSError:
            continue
        if h in vistos or p == excluir:
            continue
        vistos.add(h)
        todo = lector.claveTodo(p)
        if not (any(k in todo for k in b.codigos) or any(r.search(todo) for r in patrones)):
            continue
        leido = lector.documentos(p)
        if isinstance(leido, Exception):
            continue
        textos, docs = leido
        u = ed.ubicar(b, textos, docs)
        if u is None:
            continue
        if ed.esTrabajoPropio(p.name, textos[u.paginas[0]] if textos else "") and \
                not ed.pideTrabajoPropio(ent.documento):
            continue        # su propio informe de visita menciona el documento, no lo es
        ok, _que, hojas, ampliado = ed.comprobar(b, textos, u.paginas)
        if ok is False:
            continue        # tiene que SER ese documento, no otro que lo cita
        if ok is None and not ampliado and ed.esPedazo(textos[u.paginas[0]]):
            continue        # hojas a media página sin su inicio: no se puede afirmar que sea
        if ampliado:
            u.paginas = hojas
            u.explicacion += "; se tomó el documento completo"
        if len(u.paginas) < min_hojas or (min_hojas and ed.pareceIncompleto(
                b, [textos[i] for i in u.paginas])):
            continue        # se busca una copia COMPLETA
        n = len(textos)
        if len(u.paginas) >= n:
            return p, None, u.seguro, (f"Se halló por su contenido en «{p.name}» "
                                       f"({u.explicacion}).")
        return p, u.paginas, u.seguro, (f"Se halló por su contenido: hojas "
                                        f"{ed.rangoTexto(u.paginas)} de {n} de «{p.name}» "
                                        f"({u.explicacion}).")
    return None


def _decidirPdf(ent: EntradaIndice, ped: Pedido, origen: Path, buscador: "Buscador",
                lector: LectorGrandes, citas: int, convenio: str):
    """Que hacer con un PDF citado. Devuelve (accion, dato, observacion):
    ('entero', origen, obs) copia el archivo; ('paginas', [0-based], obs) extrae esas hojas;
    ('suelto', ruta, obs) copia otro archivo que ya es solo ese documento;
    ('falta', None, obs) no se copia nada."""
    from salida import extraer_documento as ed
    n = _paginas(origen, buscador.npags)
    indicadas = ed.paginasDelIndice(ped.nota, ent.paginas_texto)
    if indicadas and n:
        fuera = [p + 1 for p in indicadas if p >= n]
        indicadas = [p for p in indicadas if p < n]
        if indicadas and len(indicadas) < n:
            obs = f"Se sacaron las hojas {ed.rangoTexto(indicadas)} de {n} que dice el índice."
            if fuera:
                obs += f" Ojo: el PDF no tiene las hojas {', '.join(map(str, fuera))}."
            return "paginas", indicadas, obs
        if indicadas:
            return "entero", origen, ""
    if not n or n <= ed.UMBRAL_PAGINAS or ped.paginas == n:
        # corto, o el indice pide justo ese archivo ("el de 5 páginas"): es el documento
        return "entero", origen, ""
    # un archivo ya separado por el Archivador ("2021-04-20_Oficio_...pdf") citado una sola
    # vez es ese documento: se copia como siempre
    if citas <= 1 and _fechaDelNombre(origen.name):
        return "entero", origen, ""
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    if b.codigos:
        sueltos = [p for p in buscador.porCodigo(b.codigos, origen)
                   if (_paginas(p, buscador.npags) or 0) < n]
        if len(sueltos) == 1:
            return "suelto", sueltos[0], (f"El índice cita «{origen.name}» ({n} hojas); se usó el "
                                          f"archivo suelto «{sueltos[0].name}», que es solo ese "
                                          "documento.")
    leido = lector.documentos(origen)
    if isinstance(leido, Exception):
        u = None
        motivo = f"no se pudo leer el PDF ({leido})"
    else:
        textos, docs = leido
        u = ed.ubicar(b, textos, docs)
        motivo = ("el índice no da número ni una fecha y tipo que lo distingan"
                  if not (b.codigos or b.numeros or b.fecha) else
                  "no aparece su número" + (" ni su tipo y fecha" if not (b.codigos or b.numeros)
                                            else "") + " en ninguna hoja")
    if u is None and not isinstance(leido, Exception) and not (b.codigos or b.numeros):
        # sin número (y sin fecha que lo ubique): la hoja del reporte del banco con el número del
        # convenio o un monto del índice (caso David 2026-12-16, «Reporte BCE»)
        r = _obsPorDatos(ed.hojasPorDatos(ed.palabrasCita(ent.documento, [convenio]),
                                          buscador.datos_convenio, textos), textos, origen)
        if r is not None:
            hojas, _seguro, obs = r
            return ("entero", origen, obs) if hojas is None else ("paginas?", hojas, obs)
    if u is None:
        if citas <= 1 and n <= ed.MAXIMO_COPIA_ENTERA:
            return "entero", origen, (f"No se pudo ubicar el documento dentro de «{origen.name}» "
                                      f"({motivo}); como el PDF es corto ({n} hojas) y solo lo "
                                      "cita esta fila, se copió entero.")
        return "falta", None, (f"No se halló el documento dentro de «{origen.name}» ({n} hojas): "
                               f"{motivo}. No se copió el PDF entero. Si sabe en qué hojas está, "
                               "escríbalas en el índice, p. ej. «(págs. 12-15)» junto al nombre "
                               "del archivo, y vuelva a crear la entrega.")
    if len(u.paginas) >= n:
        return "entero", origen, ""
    obs = f"Se sacaron las hojas {ed.rangoTexto(u.paginas)} de {n} de «{origen.name}» ({u.explicacion})."
    if u.otras:
        obs += " Hay otra copia en las hojas " + "; ".join(ed.rangoTexto(o) for o in u.otras) + "."
    return ("paginas" if u.seguro else "paginas?"), u.paginas, obs


def _hojasMarcadas(ent: EntradaIndice, origen: Path, buscador: "Buscador", convenio: str, memoria):
    """Las hojas que David marcó en el visor de la revisión («Solo esta hoja»): (hojas, obs) o None."""
    from salida.extraer_documento import rangoTexto
    n = _paginas(origen, buscador.npags) or 0
    hojas = [h for h in memoria.hojasElegidas(convenio, ent.documento, origen,
                                              lambda x: _huella(x, buscador.huellas)) if h < n]
    if not hojas or len(hojas) == n:
        return None
    return hojas, (f"Solo la hoja {rangoTexto(hojas)}" if len(hojas) == 1 else
                   f"Solo las hojas {rangoTexto(hojas)}") + f" de {n} de «{origen.name}», como lo marcaste."


def _hojasDelElegido(ent: EntradaIndice, origen: Path, buscador: "Buscador",
                     lector: LectorGrandes, convenio: str):
    """El usuario eligió un PDF grande para la fila: si adentro se ubica con seguridad el
    documento (su número como suyo), solo esas hojas. (hojas, obs) o None (va el archivo entero,
    tal como lo eligió)."""
    from salida import extraer_documento as ed
    n = _paginas(origen, buscador.npags) or 0
    if n <= ed.MAXIMO_COPIA_ENTERA:
        return None
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    if not (b.codigos or b.numeros):
        return None
    leido = lector.documentos(origen)
    if isinstance(leido, Exception):
        return None
    textos, docs = leido
    u = ed.ubicar(b, textos, docs)
    if u is None or len(u.paginas) >= n:
        return None
    ok, _que, hojas, ampliado = ed.comprobar(b, textos, u.paginas)
    if ok is not True:
        return None
    hojas = hojas if ampliado and hojas else u.paginas
    return hojas, (f"Usted eligió «{origen.name}» ({n} hojas): se sacaron solo las hojas "
                   f"{ed.rangoTexto(hojas)}, que son el documento ({u.explicacion}).")


def _hojasFaltantesEn(b, faltan: list[int], total: int, buscador: "Buscador",
                      lector: "LectorGrandes", excluir: Path) -> list[str]:
    """Dónde están las hojas que faltan («2/2» del mismo memorando en otro archivo): busca en los
    PDF que tienen el número del documento una hoja con ese número arriba y la paginación k/total.
    Caso David 2026-12-07: Memorando PCIS-2020-01251-M en dos archivos de 01_HABILITANTES."""
    from salida import extraer_documento as ed
    fuertes = [k for k in b.codigos if not ed.esDebil(k)] or list(b.codigos)
    if not fuertes:
        return []
    hallado: list[str] = []
    for _, p in buscador.por_ext.get("pdf", []):
        if p == excluir or (p not in buscador.manuales and
                            any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts)):
            continue
        if not any(k in lector.claveTodo(p) for k in fuertes):
            continue
        leido = lector.documentos(p)
        if not isinstance(leido, tuple):
            continue
        for i, t in enumerate(leido[0]):
            pg = ed.paginacion(t)
            if pg and pg[1] == total and pg[0] in faltan and \
                    any(ed._buscar(k, ed.claveCodigo(ed.encabezado(t))) for k in fuertes):
                hallado.append(f"hoja {pg[0]}/{total} = hoja {i + 1} de «{p.name}»")
        if len(hallado) >= len(faltan):
            break
    return hallado


def _copiaMasLarga(ent, b, buscador: "Buscador", lector: "LectorGrandes", origen: Path,
                   n: int, fuertes: list[str]):
    """Otro PDF donde una hoja tiene el número fuerte en SU título y, contando las hojas que le
    siguen (mismo documento), tiene más de `n` hojas. (pdf, [hoja inicial], False, obs) o None."""
    from salida import extraer_documento as ed
    for _, p in buscador.por_ext.get("pdf", []):
        if p == origen or (p not in buscador.manuales and
                           any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts)):
            continue
        if not any(k in lector.claveTodo(p) for k in fuertes):
            continue
        leido = lector.documentos(p)
        if not isinstance(leido, tuple) or not leido[0]:
            continue
        for i, t in enumerate(leido[0]):
            tit = ed.tituloConNumero(t or "")
            if tit and any(k in ed.claveCodigo(tit[1]) for k in fuertes) and \
                    len(ed.extenderDocumento(leido[0], i, fuertes)) > n:
                return p, [i], False, f"Se halló completo en «{p.name}»."
    return None


def _continuacionesEn(b, buscador: "Buscador", lector: "LectorGrandes", excluir: Path
                      ) -> list[tuple[Path, int]]:
    """Hojas 2, 3… del mismo documento sueltas en OTROS archivos (mismo número en el título y
    sin ASUNTO). Caso David 2026-12-07: Memorando PCIS-2020-01251-M, hoja 1 en un archivo y
    hoja 2 en otro de 01_HABILITANTES."""
    from salida import extraer_documento as ed
    fuertes = [k for k in b.codigos if not ed.esDebil(k)]
    if not fuertes:
        return []
    hallado: list[tuple[Path, int]] = []
    vistos: set[str] = set()
    for _, p in buscador.por_ext.get("pdf", []):
        if p == excluir or (p not in buscador.manuales and
                            any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts)):
            continue
        if not any(k in lector.claveTodo(p) for k in fuertes):
            continue
        leido = lector.documentos(p)
        if not isinstance(leido, tuple):
            continue
        for i, t in enumerate(leido[0]):
            if ed.esContinuacion(b, t):
                clave = " ".join((t or "").split())[:400]
                if clave not in vistos:        # la misma hoja escaneada dos veces: una sola
                    vistos.add(clave)
                    hallado.append((p, i))
        if len(hallado) >= 5:
            break
    # por la paginación «2/2» si se lee; si no, como se hallaron
    def orden(x):
        t = lector.documentos(x[0])[0][x[1]]
        pg = ed.paginacion(t)
        return pg[0] if pg else 99
    return sorted(hallado, key=orden)


def _unirHojas(origen: Path, rango: list[int], extras: list[tuple[Path, int]]) -> Path | None:
    """PDF temporal con las hojas `rango` de origen + las hojas sueltas de otros archivos."""
    import tempfile
    from salida.memoria_entrega import TEMP_UNIR
    try:
        import pymupdf as fitz
        salida = Path(tempfile.mkdtemp(prefix=TEMP_UNIR)) / origen.name
        with fitz.open() as nuevo:
            with fitz.open(str(origen)) as d:
                for h in rango:
                    nuevo.insert_pdf(d, from_page=h, to_page=h)
            for p, h in extras:
                with fitz.open(str(p)) as d:
                    nuevo.insert_pdf(d, from_page=h, to_page=h)
            nuevo.save(str(salida), garbage=3, deflate=True)
        return salida
    except Exception:
        return None


MAX_HOJAS_LEER_TODO = 300   # hasta aquí se lee el PDF entero para ver el documento completo


def _verificarPiezas(ent: EntradaIndice, piezas: list, faltan: list, buscador: "Buscador",
                     lector: LectorGrandes, convenio: str, nombres: dict | None = None) -> list:
    """Revisa que cada PDF (u hojas) que se va a entregar sea de verdad el documento de la fila:
    su número en el TÍTULO, o su tipo («Acta…» tiene que decir ACTA). Si no lo es, busca el
    documento correcto por su contenido en todas las carpetas; si no aparece, NO lo entrega y lo
    anota como «No es el documento» con lo que en realidad era. Filas sin tipo de documento
    («Proceso MCO-…») sin documento propio: va el documento que lo cita, nombrado por lo que es."""
    from salida import extraer_documento as ed
    if ed.esGrupo(ent.documento):
        return piezas            # filas de varios documentos: cada uno se nombra por lo que es
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    buenas = []
    for ped, origen, estado, obs, paginas in piezas:
        if origen.suffix.lower() != ".pdf" or _RE_OK_USUARIO.search(ped.nota or ""):
            buenas.append((ped, origen, estado, obs, paginas))
            continue
        ok, que, pags2, ampliado = None, "", paginas, False
        n = _paginas(origen, buscador.npags) or 0
        if origen in lector.leidos or n <= MAX_HOJAS_LEER_TODO:
            todo = lector.documentos(origen)
        else:   # PDF enorme aún no leído: solo las hojas halladas
            hojas = [h for h in (list(paginas[:2]) if paginas else [0, 1]) if h < n] or [0]
            leido = lector.hojas(origen, hojas)
            todo = None
            if leido:
                textos = [""] * n
                for h, t in zip(hojas, leido[0]):
                    textos[h] = t
                todo = (textos, None)
        if isinstance(todo, tuple) and todo[0]:
            textos = todo[0]
            ok, que, pags2, ampliado = ed.comprobar(b, textos, paginas)
            primera = textos[(pags2 or [0])[0]] if textos else ""
            propio = ed.esTrabajoPropio(origen.name, primera) and not ed.pideTrabajoPropio(ent.documento)
            if propio:
                ok, que = False, f"su propio informe ({que or origen.stem})"
        else:
            propio = ed.esTrabajoPropio(origen.name) and not ed.pideTrabajoPropio(ent.documento)
            if propio:
                ok, que = False, f"su propio informe ({origen.stem})"
        primera_t = (todo[0][(pags2 or paginas or [0])[0]]
                     if isinstance(todo, tuple) and todo[0] else "")
        if ok is False and not propio and ed.nombreTieneNumero(b, origen.stem) and \
                not ed.otroTipoPropio(b, primera_t or "") and not ed.soloLaCita(b, primera_t or ""):
            # (si la hoja tiene su propio título de OTRO tipo —«Acta Nro. 011.pdf» que es la
            # Resolución GAD-MI-071-2023-SG—, el nombre no manda; caso David 2026-12-21)
            # el NOMBRE del archivo dice que es ese documento (lo nombró usted u otro chat) y el
            # OCR no deja confirmarlo («DGV1I», «IMI-malla»): se entrega para revisar
            ok = None
            estado = EXTRAIDO_REVISAR if paginas else "Copiado - revisar"
            obs = (obs + " " if obs else "") + (
                f"El contenido no lo confirma (el OCR lee «{que}»), pero el nombre del archivo "
                "dice que es este documento: revíselo.")
        if ok is not False:
            # ¿cortado? (un acta de 1 hoja que termina a media frase): buscar una copia completa
            if ok and isinstance(todo, tuple) and todo[0]:
                rango = pags2 if pags2 else list(range(len(todo[0])))
                fuertes_b = [k for k in b.codigos if not ed.esDebil(k)]
                if (fuertes_b and len(rango) <= ed.MAX_HOJAS_INCOMPLETO
                        and not ed.pareceIncompleto(b, [todo[0][i] for i in rango])):
                    # ¿hay OTRA copia del mismo documento (su número en el título de su primera
                    # hoja) con más hojas? Caso David 2026-12-17: «informe administrador del
                    # contrato.pdf» tenía 1 de las 10 hojas del informe
                    alt = _porContenido(ent, buscador, lector, convenio, set(), excluir=origen,
                                        min_hojas=len(rango) + 1)
                    if alt is None:
                        alt = _copiaMasLarga(ent, b, buscador, lector, origen, len(rango), fuertes_b)
                    if alt is not None:
                        l2 = lector.documentos(alt[0])
                        h0 = (alt[1] or [0])[0]
                        tit2 = (ed.tituloConNumero(l2[0][h0]) if isinstance(l2, tuple) and l2[0]
                                else None)
                        if tit2 and any(k in ed.claveCodigo(tit2[1]) for k in fuertes_b):
                            p2, h2, _s, obs2 = alt
                            hojas2 = ed.extenderDocumento(l2[0], h0, fuertes_b)
                            h2 = None if len(hojas2) >= len(l2[0]) else hojas2
                            buenas.append((ped, p2, EXTRAIDO_REVISAR if h2 else "Copiado - revisar",
                                           f"«{origen.name}» tiene solo {len(rango)} hoja(s) del "
                                           f"documento; se usó la copia más completa. {obs2}", h2))
                            continue
                if ed.pareceIncompleto(b, [todo[0][i] for i in rango]):
                    # 1) primero una copia COMPLETA del mismo documento en otro archivo: es
                    #    mejor que armarlo con pedazos de dos archivos (caso David 2026-12-17)
                    alt = _porContenido(ent, buscador, lector, convenio, set(), excluir=origen,
                                        min_hojas=len(rango) + 1)
                    if alt is not None and ed.esPrimeraHoja(todo[0][rango[0]]):
                        # la copia "completa" tiene que empezar en la primera hoja (con ASUNTO)
                        l2 = lector.documentos(alt[0])
                        h0 = (alt[1] or [0])[0]
                        if isinstance(l2, tuple) and l2[0] and not ed.esPrimeraHoja(l2[0][h0]):
                            alt = None
                    if alt is not None:
                        p2, h2, _s, obs2 = alt
                        buenas.append((ped, p2, EXTRAIDO_REVISAR if h2 else "Copiado - revisar",
                                       f"«{origen.name}» estaba incompleto ({len(rango)} hoja(s), "
                                       f"sin firmas). {obs2}", h2))
                        continue
                    # 2) si no hay copia completa: las hojas que faltan están sueltas en otro
                    #    archivo (hoja 2 del memorando escaneada aparte): se unen en un solo PDF
                    extras = _continuacionesEn(b, buscador, lector, origen)
                    if extras:
                        unido = _unirHojas(origen, rango, extras)
                        if unido is not None:
                            de = "; ".join(f"hoja {h + 1} de «{p.name}»" for p, h in extras)
                            buenas.append((ped, unido, "Copiado - revisar",
                                           f"«{origen.name}» estaba incompleto: se UNIÓ con {de} "
                                           f"(la continuación del mismo documento). Revise el "
                                           f"orden de las hojas. {obs}".strip(), None))
                            continue
                    estado = EXTRAIDO_REVISAR if paginas else "Copiado - revisar"
                    faltan_h, total_h = ed.hojasQueFaltan([todo[0][i] for i in rango])
                    if faltan_h:
                        donde_h = _hojasFaltantesEn(b, faltan_h, total_h, buscador, lector, origen)
                        cuales = ", ".join(f"{k}/{total_h}" for k in faltan_h)
                        obs = (f"Parece INCOMPLETO: el documento dice que tiene {total_h} hojas y "
                               f"aquí falta(n) la(s) {cuales}. "
                               + (f"Está(n) en: {'; '.join(donde_h)}. Únalas o ponga el documento "
                                  "completo en las carpetas. " if donde_h else
                                  "No se halló(aron) en las carpetas: búsquela(s) (Quipux / "
                                  "Secretaría) y ponga el documento completo. ") + obs).strip()
                    else:
                        obs = (f"Parece INCOMPLETO: {len(rango)} hoja(s) y la última no tiene "
                               "cierre ni firmas. No se halló una copia completa en las carpetas: "
                               "búsquela (Secretaría / expediente) y póngala en las carpetas. "
                               + obs).strip()
            if not b.tipo and ok and que and nombres is not None:
                # «Proceso MCO-…» no es un documento: el archivo se llama por lo que ES
                # (Acta de cierre de recepción de ofertas del proceso…), no «Proceso …»
                nombres[(origen, tuple((pags2 if ampliado else paginas) or ()))] = que
                obs = (f"«{ent.documento}» no es un documento en sí: se entregó «{que}», que "
                       f"lleva ese número en su título. Revise si es lo que quiere citar el "
                       f"informe. {obs}").strip()
                if estado in ("Copiado", EXTRAIDO):
                    estado = "Copiado - revisar" if not paginas else EXTRAIDO_REVISAR
            if ampliado and pags2 != paginas:
                obs = (f"Las hojas halladas empezaban a media página: se entregó el documento "
                       f"completo (hojas {ed.rangoTexto(pags2)} de «{origen.name}»). {obs}").strip()
                paginas, estado = pags2, EXTRAIDO_REVISAR
            buenas.append((ped, origen, estado, obs, paginas))
            continue
        donde = (f"las hojas {ed.rangoTexto(paginas)} de «{origen.name}»" if paginas
                 else f"«{origen.name}»")
        es = f"«{que}»" if que else "otro documento"
        # ¿está el correcto en otro lado?
        alt = _porContenido(ent, buscador, lector, convenio, set())
        if alt is not None:
            p2, h2, seguro2, obs2 = alt
            if (p2, tuple(h2 or ())) != (origen, tuple(paginas or ())):
                buenas.append((ped, p2, EXTRAIDO_REVISAR if h2 else "Copiado - revisar",
                               f"{donde} no era este documento (era {es}). {obs2}", h2))
                continue
        if not b.tipo and que and not propio:
            # «Proceso MCO-GADAMB-2021-002» no es un documento: va el que lo cita, con su nombre
            hojas = pags2 or paginas
            if nombres is not None:
                nombres[(origen, tuple(hojas or ()))] = f"{que} - cita {ent.documento}"
            buenas.append((ped, origen, EXTRAIDO_REVISAR if hojas else "Copiado - revisar",
                           (f"No hay un documento propio de «{ent.documento}»: se menciona en "
                            + (f"la hoja {paginas[0] + 1} de {es}" if paginas else es)
                            + f" («{origen.name}»). Se entregó ese documento completo con su "
                            f"nombre real para que se vea dónde y por qué se cita. {obs}").strip(),
                           hojas))
            continue
        faltan.append(Resultado(
            ent, ped, NO_COINCIDE, origen,
            observacion=(f"{donde[:1].upper() + donde[1:]} no es «{ent.documento}»: es {es}. "
                         "No se entregó para no poner un documento equivocado. Busque el documento "
                         "correcto y póngalo en las carpetas; si sí es ese, escriba «ok» junto al "
                         "archivo o las hojas en el índice. " + obs).strip()))
    return buenas


# ============================================================ entrega
def _orden(entrada: EntradaIndice) -> date:
    if entrada.fecha:
        return entrada.fecha
    for p in entrada.pedidos:
        f = _fechaDelNombre(p.nombre)
        if f:
            return f
    return date.min


_MESES = ("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic")
_RE_FECHA_INICIO = re.compile(r"^\d{4}-\d{2}-\d{2}[ _-]*")


def fechaLegible(f: date) -> str:
    return f"{f.day:02d} {_MESES[f.month - 1]} {f.year}"


_RE_NUMERADO = re.compile(r"^(\d+)(?:-(\d+))? - (.+)$")
_RE_FECHA_LEGIBLE = re.compile(r"^(\d{1,2}) (" + "|".join(_MESES) + r") (\d{4})\b")


def _fechaEnNombre(nombre: str) -> date | None:
    """La fecha que muestra el nombre de la copia ('03 - 14 ago 2024 - Acta…')."""
    m = _RE_NUMERADO.match(nombre)
    f = _RE_FECHA_LEGIBLE.match(m.group(3)) if m else None
    if not f:
        return None
    try:
        return date(int(f.group(3)), _MESES.index(f.group(2)) + 1, int(f.group(1)))
    except ValueError:
        return None


def _renumerar(destino: Path, resultados: list, ancho: int) -> None:
    """Numera la carpeta de entrega por la fecha FINAL de cada documento: el 01 es el más
    reciente y el último el más antiguo; sin fecha al final (pedido de David 2026-12-17).
    Al copiar, la fecha de varias filas solo se conoce al leer el archivo, así que el número
    se corrige al final; los archivos de una misma fila siguen juntos (07-1, 07-2…)."""
    grupos: dict[int, list[Path]] = {}
    filas: dict[int, list] = {}
    for r in resultados:
        d = r.destino
        if d is None or d.parent != destino or not d.exists():
            continue
        m = _RE_NUMERADO.match(d.name)
        if not m or int(m.group(1)) == 0:
            continue
        n = int(m.group(1))
        if d not in grupos.setdefault(n, []):
            grupos[n].append(d)
        filas.setdefault(n, []).append(r.entrada)

    def fechaGrupo(n: int) -> date:
        fechas = [f for f in (_fechaEnNombre(d.name) for d in grupos[n]) if f]
        if fechas:
            return max(fechas)
        return max((_orden(e) for e in filas[n]), default=date.min)

    def sub(d: Path) -> int:
        m = _RE_NUMERADO.match(d.name)
        return int(m.group(2) or 0)

    orden = sorted(grupos, key=lambda n: (-fechaGrupo(n).toordinal(), n))
    nuevos: dict[Path, str] = {}
    for nuevo, n in enumerate(orden, start=1):
        archivos = sorted(grupos[n], key=sub)   # dentro de la fila, el orden de sus hojas
        ancho_sub = len(str(len(archivos)))
        for k, d in enumerate(archivos, start=1):
            pre = f"{nuevo:0{ancho}d}" if len(archivos) == 1 else f"{nuevo:0{ancho}d}-{k:0{ancho_sub}d}"
            nombre = f"{pre} - {_RE_NUMERADO.match(d.name).group(3)}"
            if nombre != d.name:
                nuevos[d] = nombre
    if not nuevos:
        return
    # en dos pasos, para que un nombre nuevo nunca pise a otro que todavía no se movió
    temporales = {}
    for i, d in enumerate(nuevos):
        t = destino / f"~renumerando_{i}{d.suffix}"
        d.rename(t)
        temporales[d] = t
    finales = {}
    for d, t in temporales.items():
        f = destino / nuevos[d]
        t.rename(f)
        finales[d] = f
    for r in resultados:
        if r.destino in finales:
            r.destino = finales[r.destino]
        if r.observacion:
            for viejo, f in finales.items():
                r.observacion = r.observacion.replace(f"«{viejo.name}»", f"«{f.name}»")


def _fechaDelArchivo(entrada: EntradaIndice, archivo: Path) -> date | None:
    """Fecha para el nombre: la del indice si da una sola (corrige nombres con fecha
    equivocada); si da varias, la del archivo cuando coincide con una de ellas."""
    fechas = []
    for m in _RE_FECHA_DMY.finditer(entrada.fecha_texto or ""):
        try:
            fechas.append(date(int(m.group(3)), int(m.group(2)), int(m.group(1))))
        except ValueError:
            pass
    propia = _fechaDelNombre(archivo.name)
    if len(fechas) == 1:
        return fechas[0]
    if fechas:
        return propia if propia in fechas else fechas[0]
    return propia


def nombreLegible(prefijo: str, archivo: Path, fecha: date | None, sin_fecha: bool = False) -> str:
    """'01 - 23 dic 2020 - Acta sin número.pdf': sin la fecha vieja del inicio,
    sin guiones bajos y con la fecha escrita para leerla de un vistazo. Con `sin_fecha`, un
    documento sin fecha dice «sin fecha» en su lugar (todos los nombres con el mismo formato:
    N.º - fecha - documento; pedido de David 2026-12-07)."""
    resto = _RE_FECHA_INICIO.sub("", archivo.stem)
    resto = " ".join(resto.replace("_", " ").split())
    resto = re.sub(r"\bSIN N[UÚ]MERO\b", "sin número", resto, flags=re.IGNORECASE)
    resto = re.sub(r"\s*\bsin fecha\b\s*", " ", resto, flags=re.IGNORECASE).strip() if sin_fecha else resto
    marca = [fechaLegible(fecha)] if fecha else (["sin fecha"] if sin_fecha else [])
    partes = [prefijo] + marca + ([resto] if resto else [])
    return " - ".join(partes) + archivo.suffix.lower()


# el nombre de la copia en dos: «01 - 23 dic 2020 - » (lo pone el programa) y el documento
_RE_PARTES_NOMBRE = re.compile(r"^(\d+(?:-\d+)? - (?:(?:\d{1,2} (?:" + "|".join(_MESES)
                               + r") \d{4}|sin fecha) - )?)(.+)$", re.IGNORECASE)


def partesDelNombre(nombre: str) -> tuple[str, str]:
    """('01 - 23 dic 2020 - ', 'Acta sin número') del nombre sin su extensión."""
    m = _RE_PARTES_NOMBRE.match(nombre)
    return (m.group(1), m.group(2)) if m else ("", nombre)


def limpiarNombrePdf(texto: str, largo: int = 110) -> str:
    """Lo que David escribe como nombre del PDF (2026-12-30), tal cual, pero que Windows lo acepte:
    sin \\ / : * ? " < > |, sin «.pdf» y sin el «01 - 23 dic 2020 - » si pegó el nombre completo."""
    t = " ".join(re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", texto or "").split())
    t = re.sub(r"(\s*\.pdf)+$", "", t, flags=re.IGNORECASE)
    if tieneFormato(t + ".pdf"):
        t = partesDelNombre(t)[1]
    return t[:largo].strip(" .")


def claveArchivo(origen: Path, hojas=None) -> str:
    """Cuál de los PDF de una fila es (cuando la fila entrega varios): archivo y hojas."""
    return f"{Path(origen).name}|{','.join(map(str, hojas or ()))}"


def nombreSugerido(convenio: str, padre: str | Path | None = None) -> str:
    """ENTREGA_<convenio>. Si en `padre` ya hay una carpeta de entrega de ese convenio (también
    las viejas con fecha, ENTREGA_<conv>_2026-11-08), se sugiere esa: así se actualiza."""
    base = f"ENTREGA_{convenio or 'CONVENIO'}"
    try:
        if padre and Path(padre).is_dir():
            pat = re.compile(rf"^{re.escape(base)}(_\d{{4}}-\d\d-\d\d)?(_\d+)?$", re.IGNORECASE)
            hay = [c for c in Path(padre).iterdir() if c.is_dir() and pat.match(c.name)]
            if hay:
                return max(hay, key=lambda c: c.stat().st_mtime).name
    except OSError:
        pass
    return base


_RE_ARCHIVO_ENTREGA = re.compile(r"^(\d+(-\d+)? - |00_INDICE_|0+_)")


FECHA_POR_REVISAR = "Fecha por revisar"
# una fecha en un renglón que nombra otro documento es la de ESE documento (lo cita)
_RE_LINEA_CITA_FECHA = re.compile(
    r"\b(?:mediante|seg[uú]n|referencia|citad[oa]|oficio|memorando|resoluci[oó]n|contrato|"
    r"convenio|informe|acta|n(?:ro|o|º|°)\.?\s*:?\s*\w*\d)", re.IGNORECASE)


def _aniosDelNumero(documento: str) -> set[int]:
    """Años que trae el número del documento: «Contrato 041-GPI-PS-2021» -> {2021}."""
    from salida import extraer_documento as ed
    anios = set()
    for m in ed._RE_CODIGO.finditer(documento or ""):
        for a in re.findall(r"(?<!\d)(20\d\d)(?!\d)", m.group(0)):
            anios.add(int(a))
    return anios


def _fechaLeida(origen: Path, paginas, lector: "LectorGrandes", obs: str,
                ent: EntradaIndice | None = None) -> tuple[date | None, str]:
    """Fecha leída de la primera hoja del documento (facturas: «Fecha de emisión» o la de
    autorización del SRI) cuando ni el índice ni el nombre del archivo la dan.
    Regla David 2026-12-21: solo la línea de fecha del PROPIO documento («Ibarra, 22 de abril de
    2026», «FECHA: …» en el encabezado), nunca una fecha de un documento citado en el texto; y si
    el año no es el del número del documento (…-2021), «Fecha por revisar» en vez de usarla."""
    if origen.suffix.lower() != ".pdf":
        return None, obs
    try:
        leido = lector.hojas(origen, [(paginas or [0])[0]])
        texto = leido[0][0] if leido else ""
        if not texto.strip():
            return None, obs
        from extraccion.metadatos import ExtractorMetadatos
        r = ExtractorMetadatos().extraerFecha(texto)
        v = r.get("valor")
        conf = r.get("confianza")
        frag = r.get("fragmento") or ""
        if conf != "alta" and _RE_LINEA_CITA_FECHA.search(frag):
            v = None     # fecha de un documento citado en el texto: no es la suya
        f = date.fromisoformat(v) if v else None
    except Exception:
        return None, obs
    if not f or not (2000 <= f.year <= date.today().year):
        return None, obs
    anios = _aniosDelNumero(ent.documento) if ent is not None else set()
    if anios and f.year not in anios:
        return None, (f"{FECHA_POR_REVISAR}: el documento dice {fechaLegible(f)}, pero su número es "
                      f"de {'/'.join(map(str, sorted(anios)))}; no se usó esa fecha. " + obs).strip()
    return f, (f"Fecha {fechaLegible(f)} leída del propio documento (el índice no la da). "
               + obs).strip()


_RE_FORMATO_ENTREGA = re.compile(
    r"^\d{2,}(?:-\d+)? - (?:\d{2} (?:ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic) \d{4}|"
    r"sin fecha) - .+\.\w+$")


def tieneFormato(nombre: str) -> bool:
    """«NN - dd mmm aaaa - Documento.pdf» o «NN - sin fecha - Documento.pdf»."""
    return bool(_RE_FORMATO_ENTREGA.match(nombre))


def archivosManuales(carpeta: Path) -> list[Path]:
    """Documentos que el usuario puso a mano en la carpeta de entrega (no los hizo el programa)."""
    if not carpeta.is_dir():
        return []
    return sorted(p for p in carpeta.iterdir()
                  if p.is_file() and _RE_EXT.search(p.name) and not p.name.startswith(("~$", "."))
                  and not esArchivoDeEntrega(p.name) and not _RE_INFORME_NOMBRE.search(_sinTildes(p.stem)))


def esArchivoDeEntrega(nombre: str) -> bool:
    """Archivos que pone el programa en la carpeta de entrega ('01 - …', '03-2 - …',
    '00_INDICE_….pdf', '00_<índice>.docx'). Lo demás lo puso el usuario: no se toca."""
    return bool(_RE_ARCHIVO_ENTREGA.match(nombre))


def _destinoLibre(carpeta: Path) -> Path:
    if not carpeta.exists() and not Path(str(carpeta) + SUFIJO_INFORME).exists():
        return carpeta
    i = 2
    while True:
        c = carpeta.with_name(f"{carpeta.name}_{i}")
        if not c.exists() and not Path(str(c) + SUFIJO_INFORME).exists():
            return c
        i += 1


def _capaTexto(final: Path, origen: Path, paginas: list[int] | None, lector: "LectorGrandes") -> int:
    """Escribe en la copia el OCR ya guardado (no se vuelve a pasar OCR)."""
    if final.suffix.lower() != ".pdf":
        return 0
    try:
        from salida.capa_texto_cache import agregarCapa
        from salida.escaneado import CacheOcr
        if lector.cache is None:
            lector.cache = CacheOcr(Path(lector.cache_ruta) if lector.cache_ruta else None)
        return agregarCapa(final, origen, paginas, lector.cache, lector.leidas.get(origen))
    except Exception:
        return 0


# ============================================================ lo que David decide (memoria)
def _vetadosDeFila(ent: EntradaIndice, convenio: str, memoria, archivos: list[Path],
                   elegidos: dict, buscador: "Buscador") -> set[Path]:
    """Prepara la fila según lo que David decidió en la revisión. Si eligió un archivo, la fila
    pide ese archivo (marcado «revisado», así no se descarta) y sus homónimos quedan fuera; los
    archivos que dijo que NO son, no se usan para esta fila."""
    if memoria is None:
        return set()
    from salida.memoria_entrega import NO, claveFila
    vetados: set[Path] = set()
    elegido = elegidos.get(claveFila(ent.documento))
    if elegido is not None:
        ent.pedidos = [Pedido(elegido.name, nota="revisado")]
        ent.soporte = ""
        suyas = set(memoria.ubicarPartes(convenio, ent.documento, archivos,
                                         lambda x: _huella(x, buscador.huellas)))
        vetados |= {p for p in archivos if p != elegido and p not in suyas and p.name.lower() == elegido.name.lower()}
    f = memoria.fila(convenio, ent.documento)
    if f and f.get(NO):
        vetados |= {p for p in archivos if memoria.esRechazado(
            convenio, ent.documento, p, lambda x: _huella(x, buscador.huellas))}
    return vetados


FALTANTES = ("No encontrado", NO_ADENTRO, NO_COINCIDE, SOLO_CITADO, SIN_TEXTO)


def _claveFilaMem(documento: str) -> str:
    from salida.memoria_entrega import claveFila
    return claveFila(documento)


def _aplicarMemoria(resultados: list, convenio: str, memoria, elegidos: dict,
                    buscador: "Buscador", lector: "LectorGrandes", archivos: list[Path],
                    avance) -> None:
    """Después de buscar: lo confirmado ya no sale «para revisar», lo elegido dice que lo eligió
    David, y a cada documento que falta se le proponen los archivos más parecidos."""
    from salida.candidatos import mejores, textoCandidatos
    from salida.memoria_entrega import claveFila
    huella = (lambda x: _huella(x, buscador.huellas))
    for r in resultados:
        if r.origen is None or r.estado in FALTANTES:
            continue
        doc = r.entrada.documento
        if r.entrada.clase == "cita":
            continue
        if elegidos.get(claveFila(doc)) == r.origen or (claveFila(doc) in elegidos and r.origen in
                                                        memoria.ubicarPartes(convenio, doc, archivos, huella)):
            if r.estado == "Copiado - revisar":
                r.estado = "Copiado"
            # caso 013-PSM-2023, fila 2: eligió un archivo y se mostraba otro nombre sin explicarlo
            nombre = str((memoria.elegido(convenio, doc) or {}).get("nombre") or "")
            igual = (f"«{nombre}», el que elegiste, tiene exactamente el mismo contenido que "
                     f"«{r.origen.name}». " if nombre and elegidos.get(claveFila(doc)) == r.origen
                     and nombre.lower() != r.origen.name.lower() else "")
            r.observacion = ("Lo elegiste tú en la revisión. " + igual + (r.observacion or "")).strip()
        elif "revisar" in r.estado and memoria.esConfirmado(convenio, doc, r.origen, huella):
            r.estado = EXTRAIDO if r.estado == EXTRAIDO_REVISAR else "Copiado"
            r.observacion = ("Confirmado por ti en la revisión. " + (r.observacion or "")).strip()
    faltan = [r for r in resultados if r.estado in FALTANTES]
    if not faltan:
        return
    avance("Buscando los archivos más parecidos a lo que falta…")
    alias = memoria.alias()
    for r in faltan:
        doc = r.entrada.documento
        # ni carpetas de entrega viejas ni lo que David dijo que no es
        lista = [(p, lector.claves.get(p, "")) for p in archivos
                 if (p in buscador.manuales or not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts))
                 and not memoria.esRechazado(convenio, doc, p, huella)]
        ya = {c.ruta for c in r.candidatos}
        r.candidatos += [c for c in mejores(doc, r.entrada.fecha, lista, alias, excluir=[convenio])
                         if c.ruta not in ya]
        if r.candidatos:
            r.observacion = " ".join(x for x in (r.observacion, textoCandidatos(r.candidatos)) if x)


def _porTituloDeFila(ent: EntradaIndice, buscador: "Buscador", lector: LectorGrandes, convenio: str):
    """_porTitulo solo para filas de UN documento y sin número (con número manda su número)."""
    from salida import extraer_documento as ed
    b = ed.preparar(ent.documento, ent.fecha, excluir=[convenio])
    if b.codigos or b.numeros or ed.esGrupo(ent.documento):
        return None
    return _porTitulo(ent, buscador, lector, convenio)


def _candidatosPorTitulo(resultados: list, buscador: "Buscador", lector: LectorGrandes, convenio: str,
                         memoria=None) -> None:
    """A lo pendiente se le proponen los PDF que llevan su título («Usar este» en la revisión)."""
    from salida.candidatos import Candidato
    for r in resultados:
        if r.estado not in FALTANTES and r.estado not in ("Copiado - revisar", EXTRAIDO_REVISAR):
            continue
        for x in _hallazgosPorTitulo(r.entrada, buscador, lector, convenio)[:4]:
            if x.pdf == r.origen or (memoria is not None and memoria.esRechazado(
                    convenio, r.entrada.documento, x.pdf, lambda p: _huella(p, buscador.huellas))):
                continue
            r.candidatos.append(Candidato(x.pdf, 50 + 20 * len(x.apoyos), [
                f"lleva ese título en la hoja {x.hojas[0] + 1}"
                + (", con " + " y ".join(x.apoyos) if x.apoyos else ", sin la fecha ni el convenio")]))


def _aplicarClases(entradas: list[EntradaIndice], convenio: str, memoria) -> None:
    """Lo que David eligió en la revisión (cita o clase de documento): manda sobre el ORIGEN del
    índice y le cambia el nombre a la fila, que es lo que se busca y como se entrega."""
    memoria.usarIndice(convenio, [e.documento for e in entradas])
    clases = [memoria.clase(convenio, e.documento) for e in entradas]
    nombres = [memoria.nombreDe(convenio, e.documento) for e in entradas]
    for e, clase, nombre in zip(entradas, clases, nombres):
        e.clase = clase
        if nombre != e.documento:
            e.original, e.documento = e.documento, nombre
        if clase and clase != "cita" and e.soporte == "indirecta":
            e.soporte = ""      # es un documento propio: se busca y, si no está, falta
    memoria.usarIndice(convenio, [e.documento for e in entradas])


def filasAgregadas(memoria, convenio: str, entradas: list[EntradaIndice]) -> list[EntradaIndice]:
    """Las filas de «Agregar documento» (revisión con vista previa) que el índice no tiene ya. Su
    archivo es el que David eligió (memoria «usar»), así que salen «Copiado» con ese archivo."""
    from salida.memoria_entrega import claveFila
    ya = {claveFila(e.documento) for e in entradas}
    nums = [int(e.numero) for e in entradas if str(e.numero).isdigit()]
    salida = []
    for x in memoria.filasAgregadas(convenio):
        doc = x.get("documento", "")
        if not doc or claveFila(doc) in ya:
            continue
        ya.add(claveFila(doc))
        salida.append(EntradaIndice(str(max(nums, default=0) + len(salida) + 1), doc, x.get("fecha", ""),
                                    _fechaDe(x.get("fecha", "")), "Agregado a mano en la revisión",
                                    [Pedido("", nota="agregado a mano")]))
    return salida


def crearEntrega(indice: str | Path, carpetas: list[str | Path], destino: str | Path,
                 incluir_indice: bool = False, avance=None,
                 incluir_escaneos_fisicos: bool = False, config: dict | None = None,
                 cache_ruta: str | Path | None = None,
                 informe_final: str | Path | None = None, actualizar: bool = True,
                 memoria=None, esperar_ocr: bool = True, cancelado=None) -> dict:
    """Crea la carpeta de entrega y el informe. `cancelado()` True = el usuario pulsó Detener: se
    para en el documento siguiente, se borra SOLO la carpeta a medio armar (copias que hizo el
    programa; los originales y la carpeta de entrega anterior quedan como estaban) y se lanza
    EntregaDetenida. `destino` es la carpeta nueva
    (si ya existe se usa otro nombre con _2, _3...). `avance(texto)` opcional.
    Los documentos marcados FISICO en el indice no se copian, salvo que
    `incluir_escaneos_fisicos` sea True y ya exista su escaneo.
    Si el archivo citado es un PDF grande (un expediente), se busca adentro el documento
    del indice y se guarda SOLO ese documento (salida/extraer_documento.py); `config` y
    `cache_ruta` son para leer con OCR los PDF escaneados (con cache).
    Con `informe_final` (.docx) se marca en cada PDF lo que el informe toma de él
    (salida/citas_informe.py): datos en amarillo y nota con los párrafos que lo citan.
    Con `memoria` (salida/memoria_entrega.MemoriaEntrega) se aplica lo que David decidió en la
    revisión con vista previa (es este / no es este / usar este archivo) y a cada documento que
    falta se le proponen los archivos más parecidos (salida/candidatos.py)."""
    avance = avance or (lambda t: None)
    indice = Path(indice)
    entradas, convenio = leerIndice(indice)
    if not entradas:
        raise ValueError("No se encontró en el índice ninguna tabla con una columna ARCHIVO.")
    if memoria is not None:     # filas que David agregó a mano en la revisión («Agregar documento»)
        entradas += filasAgregadas(memoria, convenio, entradas)
        _aplicarClases(entradas, convenio, memoria)
    # si la carpeta ya existe se ACTUALIZA (no se crea otra _2): se arma al lado y se pasa
    from salida.actualizar_carpeta import carpetaTemporal, sincronizar, textoResumen
    carpeta_final = Path(destino)
    if actualizar and carpeta_final.is_dir():
        destino = carpetaTemporal(carpeta_final)
    else:
        carpeta_final = destino = _destinoLibre(carpeta_final)
    antes = revisionAnterior(carpeta_final) if actualizar else None
    avance("Buscando archivos en las carpetas elegidas…")
    archivos = listarArchivos(carpetas, excluir=[carpeta_final, destino])
    # archivos que el usuario puso A MANO en la carpeta de entrega (encontró, escaneó o bajó un
    # documento que faltaba): se ubican en su fila y quedan con el nombre correcto
    manuales = archivosManuales(carpeta_final) if actualizar else []
    archivos = manuales + archivos
    # el informe final, sus versiones e índices no son respaldo: no se copian ni se buscan adentro
    archivos, informes = quitarInformes(archivos, Path(informe_final) if informe_final else None,
                                        cache_ruta)
    # lo que David eligió en la revisión para cada fila (aunque esté fuera de estas carpetas)
    huellas: dict = {}
    elegidos: dict = {}
    partes: dict = {}      # otros archivos de la misma fila (documento partido)
    if memoria is not None and memoria.hayDecisiones(convenio):
        from salida.memoria_entrega import claveFila
        for e in entradas:
            p_e = memoria.ubicarElegido(convenio, e.documento, archivos,
                                        lambda x: _huella(x, huellas))
            if p_e is not None:
                elegidos[claveFila(e.documento)] = p_e
                partes[claveFila(e.documento)] = memoria.ubicarPartes(
                    convenio, e.documento, archivos, lambda x: _huella(x, huellas))
                for p_x in [p_e, *partes[claveFila(e.documento)]]:
                    if p_x not in archivos:
                        archivos.append(p_x)
    buscador = Buscador(archivos)
    buscador.convenio_pal = {w for w in normalizar(convenio or "").split("_") if w}
    from salida.extraer_documento import datosDelConvenio
    buscador.datos_convenio = datosDelConvenio([e.documento for e in entradas], convenio)
    buscador.manuales = set(manuales)
    buscador.huellas = huellas
    lector = LectorGrandes(config, cache_ruta, avance, esperar_ocr=esperar_ocr)
    lector.cancelado = cancelado
    buscador.lector = lector
    marcador = _Marcador(informe_final, convenio, config, avance) if informe_final else None
    if marcador is not None and not esperar_ocr:
        marcador.sin_ocr = True   # sin esperar OCR: solo se marcan hojas que ya tienen texto
    # cuantas filas del indice citan cada archivo (si varias citan el mismo, es un expediente)
    citas: dict[str, int] = {}
    for e in entradas:
        for k in {(_claveArchivo(p.nombre), p.paginas) for p in e.pedidos}:
            citas[k] = citas.get(k, 0) + 1

    # mas reciente primero; sin fecha al final; empate -> orden del indice
    orden = sorted(enumerate(entradas), key=lambda t: (-_orden(t[1]).toordinal(), t[0]))
    ancho = max(2, len(str(len(orden))))
    destino.mkdir(parents=True)

    def _parar():   # Detener (revisión 2026-12-22, error 11)
        if cancelado is not None and cancelado():
            if lector.cache is not None:
                lector.cache.guardar()   # lo ya leído con OCR no se pierde
            shutil.rmtree(destino, ignore_errors=True)
            raise EntregaDetenida(
                "Se detuvo. No se cambió nada: la carpeta a medio armar se borró"
                + (f" y «{carpeta_final.name}» quedó como estaba." if carpeta_final != destino
                   else ".") + " Lo ya leído de los escaneados se guardó; la próxima vez va más rápido.")
    resultados: list[Resultado] = []
    usados: set[str] = set()
    usados_origen: set[Path] = set()
    entregados: dict = {}   # (origen, hojas) -> Resultado ya copiado

    capas = 0  # hojas escaneadas que quedaron con texto buscable (OCR guardado)
    numero = 0  # solo cuentan los documentos que si se copian (sin huecos)
    for pos, (_, ent) in enumerate(orden, start=1):
        _parar()
        avance(f"Documento {pos} de {len(orden)}: {ent.documento[:60]}")
        if ent.clase == "cita":
            # David dijo que es una cita: ni se busca ni se entrega; abajo se dice quién la cita
            resultados.append(Resultado(ent, Pedido(""), CITA_INDIRECTA, observacion=(
                "Dijiste en la revisión que es una cita: no hace falta conseguirlo ni se entrega aparte.")))
            continue
        if _RE_PROCESO.match(ent.documento or ""):
            # índice viejo con filas «Proceso …»: un proceso no es un documento (David 2026-12-07)
            for ped in ent.pedidos or [Pedido("")]:
                resultados.append(Resultado(
                    ent, ped, NO_COINCIDE, observacion=(
                        "Un proceso de contratación no es un documento: lo respalda su contrato "
                        "(que lleva el número del proceso) o el oficio que informa la adjudicación. "
                        "No se entregó nada para esta fila; vuelva a crear el índice desde el "
                        "informe (la versión nueva ya no pone filas de procesos).")))
            continue
        buscador.vetados = _vetadosDeFila(ent, convenio, memoria, archivos, elegidos, buscador)
        # lo que David eligió en la revisión se usa TAL CUAL: sin buscar otra copia «mejor», sin
        # cambiarlo por un archivo suelto ni recortarlo (falla de David 2026-12-17: «coloco usar
        # un archivo y el programa me lo cambia por otro que no seleccioné»)
        elegido = elegidos.get(_claveFilaMem(ent.documento)) if elegidos else None
        suyos = {elegido, *partes.get(_claveFilaMem(ent.documento), [])} if elegido is not None else set()
        na = memoria.noAplica(convenio, ent.documento) if memoria is not None else None
        if na is not None:
            # David lo marcó «No aplica» en la revisión: no se busca ni cuenta como faltante
            resultados.append(Resultado(ent, ent.pedidos[0], NO_APLICA, observacion=(
                f"No aplica para este convenio (lo marcaste tú el {na.get('fecha', '')})"
                + (f": {na['observacion']}" if na.get("observacion") else ".")).strip()))
            continue
        if ent.soporte == "indirecta":
            # si igual está en las carpetas (lo consiguió), se entrega; si no, no falta nada
            hallado = _porContenido(ent, buscador, lector, convenio, usados_origen)
            if not hallado:
                ped = ent.pedidos[0]
                resultados.append(Resultado(ent, ped, CITA_INDIRECTA, observacion=(
                    f"{ped.nombre}. El informe lo conoce porque otro documento lo cita: el "
                    "respaldo es ese documento; no hace falta conseguirlo ni se entrega aparte.")))
                continue
        else:
            hallado = None
        escaneado = ent.soporte == "fisico" and incluir_escaneos_fisicos and any(
            _RE_EXT.search(p.nombre) and buscador.candidatos(p)[0] for p in ent.pedidos)
        if ent.soporte == "fisico" and not escaneado:
            # puede que ya lo hayan escaneado y separado con otro nombre: se busca por contenido
            avance(f"Documento {pos} de {len(orden)}: buscando el escaneo de "
                   f"{ent.documento[:50]}…")
            hallado = _porContenido(ent, buscador, lector, convenio, usados_origen)
        if ent.soporte == "fisico" and not escaneado and not hallado:  # falta escanearlo
            for ped in ent.pedidos:
                obs = "El índice dice que es FÍSICO: falta escanearlo para incluirlo en la entrega."
                cands, _ = buscador.candidatos(ped) if _RE_EXT.search(ped.nombre) else ([], "")
                if cands:
                    obs += (f" Ojo: hay un archivo con ese nombre en {cands[0].parent} (no se "
                            "copió; si ya es el escaneo, cambie el ORIGEN en el índice).")
                resultados.append(Resultado(ent, ped, FISICO, origen=cands[0] if cands else None,
                                            observacion=obs))
            continue
        copias: list[tuple[Pedido, Path, str, str]] = []  # (pedido, origen, estado, obs)
        faltan: list[Resultado] = []
        por_contenido: list[tuple] = []   # (pedido, origen, estado, obs, hojas)
        if hallado:
            p_h, hojas_h, seguro_h, obs_h = hallado
            obs_h = ("Cita indirecta según el índice, pero el documento sí está en las carpetas. "
                     if ent.soporte == "indirecta" else
                     "Documento FÍSICO según el índice: ya estaba escaneado. ") + obs_h
            por_contenido.append((ent.pedidos[0], p_h,
                                  (EXTRAIDO if seguro_h else EXTRAIDO_REVISAR) if hojas_h
                                  else ("Copiado" if seguro_h else "Copiado - revisar"),
                                  obs_h, hojas_h))
        for ped in ent.pedidos if not hallado else []:
            if elegido is not None:
                copias.append((ped, elegido, "Copiado", ""))
                copias += [(Pedido(p.name, nota="revisado"), p, "Copiado", "")
                           for p in partes.get(_claveFilaMem(ent.documento), [])]
                continue
            if not _RE_EXT.search(ped.nombre):
                # primero por su título DENTRO de los PDF: el nombre del archivo es solo una pista
                # (David 2026-12-23: el acta definitiva es «29994512.pdf»)
                h1 = _porTituloDeFila(ent, buscador, lector, convenio)
                if h1 and (h1[2] or not buscador.porDocumento(ent.documento)):
                    p_h, hojas_h, seguro_h, obs_h = h1
                    por_contenido.append((ped, p_h, (EXTRAIDO if seguro_h else EXTRAIDO_REVISAR)
                                          if hojas_h else ("Copiado" if seguro_h else "Copiado - revisar"),
                                          "El índice no nombra un archivo. " + obs_h, hojas_h))
                    continue
                # sin nombre de archivo ("Consulta pública en el SERCOP..."): se busca un
                # archivo que se llame como el documento ("ACTA DE RECEPCION DEFINITIVA.pdf")
                por_doc = buscador.porDocumento(ent.documento)
                if por_doc:
                    o = (f"El índice no nombra un archivo; se usó «{por_doc[0].name}» porque su "
                         "nombre coincide con el documento. Revise que sea el correcto.")
                    from salida.extraer_documento import equivalentesDe
                    eq = [(x, y) for x, y in equivalentesDe(ent.documento)
                          if y in normalizar(por_doc[0].stem)]
                    if eq:
                        x, y = eq[0]
                        o = (f"El índice no nombra un archivo; se usó «{por_doc[0].name}»: el acta "
                             f"de {y.replace('_', ' ')} a veces es también el acta de "
                             f"{x.replace('_', ' ')}. Revise que sea el correcto.")
                    if len(por_doc) > 1:
                        o += " Otros con nombre parecido: " + ", ".join(x.name for x in por_doc[1:4]) + "."
                    copias.append((ped, por_doc[0], "Copiado - revisar", o))
                    continue
                # sin archivo pero con número (Oficio Nro. 130…): se busca DENTRO de los PDF
                h2 = _porContenido(ent, buscador, lector, convenio, usados_origen)
                if h2:
                    p_h, hojas_h, seguro_h, obs_h = h2
                    por_contenido.append((ped, p_h, (EXTRAIDO if seguro_h else EXTRAIDO_REVISAR)
                                          if hojas_h else "Copiado - revisar",
                                          "El índice no nombra un archivo. " + obs_h, hojas_h))
                    continue
                faltan.append(Resultado(ent, ped, "No encontrado",
                                        observacion=_noHallado(ent, convenio)))
                continue
            cands, tipo = buscador.candidatos(ped)
            obs = []
            revisar = False
            if not cands:
                h2 = _porContenido(ent, buscador, lector, convenio, usados_origen)
                if h2:
                    p_h, hojas_h, seguro_h, obs_h = h2
                    por_contenido.append((ped, p_h, (EXTRAIDO if seguro_h else EXTRAIDO_REVISAR)
                                          if hojas_h else "Copiado - revisar",
                                          "No hay ningún archivo con ese nombre. " + obs_h, hojas_h))
                    continue
                a_mano = [x for x in buscador.porDocumento(ent.documento) if x in buscador.manuales
                          and x not in usados_origen]
                if a_mano:
                    por_contenido.append((ped, a_mano[0], "Copiado - revisar",
                                          f"Puesto a mano en la carpeta de entrega como "
                                          f"«{a_mano[0].name}»; su nombre coincide con el documento.",
                                          None))
                    continue
                # «Acta de fiel cumplimiento» que no está: la de recepción definitiva suele ser ella
                from salida.extraer_documento import equivalentesDe
                eq = equivalentesDe(ent.documento)
                otra = [x for x in buscador.porDocumento(ent.documento) if x not in usados_origen
                        and any(y in normalizar(x.stem) for _x, y in eq)] if eq else []
                if otra:
                    x, y = next(((a, b) for a, b in eq if b in normalizar(otra[0].stem)), eq[0])
                    por_contenido.append((ped, otra[0], "Copiado - revisar",
                                          f"No hay ningún archivo con ese nombre; se usó "
                                          f"«{otra[0].name}»: el acta de {y.replace('_', ' ')} a "
                                          f"veces es también el acta de {x.replace('_', ' ')}. "
                                          "Revise que sea el correcto.", None))
                    continue
                faltan.append(Resultado(ent, ped, "No encontrado",
                                        observacion="No hay ningún archivo con ese nombre "
                                                    "en las carpetas elegidas (ni se halló su "
                                                    "número dentro de los PDF)."))
                continue
            if tipo.startswith("parecida"):
                revisar = True
                obs.append(f"Nombre no exacto, coincidencia {tipo}: {cands[0].name}")
            if len(cands) > ped.cantidad and not ped.paginas:
                # varios archivos con ese nombre: el que lleva el título de la fila es el documento
                h1 = _porTituloDeFila(ent, buscador, lector, convenio)
                if h1 and h1[2] and h1[0] in cands:
                    obs.append(f"Hay {len(cands)} archivos distintos con ese nombre; por su contenido es el de "
                               f"{_paginas(h1[0], buscador.npags)} páginas. {h1[3]}")
                    cands = [h1[0]]
            if ped.paginas and len(cands) > 1:
                con = [c for c in cands if _paginas(c, buscador.npags) == ped.paginas]
                if con:
                    obs.append(f"Elegido el de {ped.paginas} páginas entre {len(cands)} versiones.")
                    cands = con
                else:
                    revisar = True
                    cerca = min(cands, key=lambda c: abs((_paginas(c, buscador.npags) or 0)
                                                         - ped.paginas))
                    otras = ", ".join(str(_paginas(c, buscador.npags)) for c in cands if c != cerca)
                    obs.append(f"El índice dice {ped.paginas} páginas y ninguna versión las tiene: "
                               f"se copió la más cercana ({_paginas(cerca, buscador.npags)} "
                               f"páginas); otras versiones: {otras} páginas.")
                    cands = [cerca]
            elif ped.paginas and _paginas(cands[0], buscador.npags) not in (None, ped.paginas):
                revisar = True
                obs.append(f"El índice dice {ped.paginas} páginas y el archivo tiene "
                           f"{_paginas(cands[0], buscador.npags)}.")
            if len(cands) > ped.cantidad:
                revisar = True
                obs.append(f"Hay {len(cands)} archivos distintos con ese nombre; se copian todos.")
            elif len(cands) < ped.cantidad:
                revisar = True
                obs.append(f"El índice pide {ped.cantidad} archivos y solo se encontraron "
                           f"{len(cands)} distintos.")
            if escaneado:
                obs.append("Documento FÍSICO según el índice: se copió su escaneo.")
            for c in cands:
                copias.append((ped, c, "Copiado - revisar" if revisar else "Copiado", " ".join(obs)))

        # el mismo documento dos veces (otro nombre u otra copia con menos hojas): uno solo
        if elegido is None:
            copias = _quitarRepetidos(copias, buscador, lector)
        # PDF grandes: solo el documento citado, no el expediente entero
        piezas: list[tuple[Pedido, Path, str, str, list[int] | None]] = list(por_contenido)
        vistos: set = {(o, tuple(h or ())) for _, o, _, _, h in por_contenido}
        for ped, origen, estado, obs in copias:
            paginas = None
            if origen.suffix.lower() == ".pdf" and origen not in suyos:
                accion, dato, extra = _decidirPdf(ent, ped, origen, buscador, lector,
                                                  citas.get((_claveArchivo(ped.nombre), ped.paginas), 1),
                                                  convenio)
                if accion == "falta":
                    faltan.append(Resultado(ent, ped, NO_ADENTRO, origen,
                                            observacion=" ".join(x for x in (obs, extra) if x)))
                    continue
                if accion == "suelto":
                    origen = dato
                elif accion.startswith("paginas"):
                    paginas = dato
                    estado = (EXTRAIDO_REVISAR if estado != "Copiado" or accion == "paginas?"
                              else EXTRAIDO)
                elif extra:
                    estado = "Copiado - revisar"
                obs = " ".join(x for x in (extra, obs) if x)
            elif origen.suffix.lower() == ".pdf" and origen in suyos:
                # «Usar este» sobre un expediente grande: va solo el documento, no las 174 hojas
                # (caso David 2026-12-22, comprobante CE 2021/0116 en la hoja 1 del PDF de 179-…)
                hojas_e = _hojasMarcadas(ent, origen, buscador, convenio, memoria) or \
                    _hojasDelElegido(ent, origen, buscador, lector, convenio)
                if hojas_e:
                    paginas, extra = hojas_e
                    estado = EXTRAIDO
                    obs = " ".join(x for x in (extra, obs) if x)
            clave = (origen, tuple(paginas or ()))
            if clave in vistos:
                continue
            vistos.add(clave)
            piezas.append((ped, origen, estado, obs, paginas))

        # lo que se va a entregar tiene que SER el documento del índice (pedido de David 2026-12-07)
        nombres_reales: dict = {}
        if elegido is None:
            piezas = _verificarPiezas(ent, piezas, faltan, buscador, lector, convenio, nombres_reales)
            unicas: dict = {}      # dos archivos del mismo nombre pueden llevar al mismo documento
            for x in piezas:
                unicas.setdefault((x[1], tuple(x[4] or ())), x)
            piezas = list(unicas.values())

        from salida.extraer_documento import nombreSeguro
        h_titulo = (_porTituloDeFila(ent, buscador, lector, convenio)
                    if elegido is None and piezas else None)

        # filas que nombran varios documentos: cada uno por separado con su nombre
        finales: list[tuple] = []   # (pedido, origen, estado, obs, paginas, nombre_doc, fecha)
        for ped, origen, estado, obs, paginas in piezas:
            trozos = None if origen in suyos else _partirFila(ent, origen, paginas, buscador, lector)
            if not trozos:
                finales.append((ped, origen, estado, obs, paginas, None, None))
                continue
            from salida.extraer_documento import rangoTexto
            if estado.startswith("Copiado"):
                estado = EXTRAIDO_REVISAR if estado != "Copiado" else EXTRAIDO
            for j, (hojas, nom, f) in enumerate(trozos, start=1):
                o = (f"Documento {j} de {len(trozos)} de esta fila del índice (hojas "
                     f"{rangoTexto(hojas)} de «{origen.name}»). Nombre y fecha leídos del documento.")
                finales.append((ped, origen, estado, o, hojas, nom, f))

        # un documento partido en varios archivos: van todos en la misma fila, como parte 1, 2…
        if elegido is None and len(finales) == 1 and h_titulo is not None and \
                finales[0][1] == h_titulo[0]:
            finales += [(finales[0][0], p, "Copiado" if ok_f else "Copiado - revisar", obs_f, None, None, None)
                        for p, ok_f, obs_f in _hojasDeFirmas(ent, finales[0][1], finales[0][4], buscador,
                                                             lector, convenio)]
        if len(finales) > 1 and (h_titulo is not None and elegido is None or len(suyos) > 1):
            base_p = nombreSeguro(ent.documento)
            finales = [(ped, o, e, (f"Parte {j} de {len(finales)} del documento. " + ob).strip(), pg,
                        f"{base_p} - parte {j} de {len(finales)}", ent.fecha)
                       for j, (ped, o, e, ob, pg, _n, _f) in enumerate(finales, start=1)]

        # el mismo documento ya se entregó para otra fila (índice viejo con «Memorando 0339-M» y
        # «Memorando PCI-…-0339-M» en dos filas): no se copia dos veces, se enlaza al mismo
        repetidos = [x for x in finales if (x[1], tuple(x[4] or ())) in entregados]
        for ped, origen, estado, obs, paginas, _n, _f in repetidos:
            r0 = entregados[(origen, tuple(paginas or ()))]
            resultados.append(Resultado(ent, ped, r0.estado, origen, r0.destino, (
                f"Es el mismo documento de la fila {r0.entrada.numero} del índice "
                f"(«{r0.destino.name}»): no se copió dos veces.")))
        finales = [x for x in finales if x not in repetidos]
        if finales:
            numero += 1
        prefijo = f"{numero:0{ancho}d}"
        sub = len(str(len(finales)))
        for k, (ped, origen, estado, obs, paginas, nom_doc, f_doc) in enumerate(finales, start=1):
            pre = prefijo if len(finales) == 1 else f"{prefijo}-{k:0{sub}d}"
            if nom_doc:
                nombre = nombreLegible(pre, Path(nombreSeguro(nom_doc) + ".pdf"), f_doc)
            elif paginas is not None:
                # con el nombre del documento tal como esta en el indice
                base = Path(nombreSeguro(nombres_reales.get((origen, tuple(paginas)))
                                         or ent.documento or origen.stem) + ".pdf")
                f_n = ent.fecha or _fechaDelArchivo(ent, origen)
                if not f_n:
                    f_n, obs = _fechaLeida(origen, paginas, lector, obs, ent)
                nombre = nombreLegible(pre, base, f_n, sin_fecha=True)
            else:
                if nombres_reales.get((origen, ())):
                    # archivo entero que NO es lo que dice el índice (Proceso → Acta de cierre…)
                    base = Path(nombreSeguro(nombres_reales[(origen, ())]) + origen.suffix.lower())
                else:
                    base = Path(_nombreSerio(ent, origen, len(finales), lector) + origen.suffix.lower())
                f_n = _fechaDelArchivo(ent, origen)
                if not f_n:
                    f_n, obs = _fechaLeida(origen, None, lector, obs, ent)
                nombre = nombreLegible(pre, base, f_n, sin_fecha=True)
            if obs.startswith(FECHA_POR_REVISAR) and estado in ("Copiado", EXTRAIDO):
                estado = EXTRAIDO_REVISAR if paginas is not None else "Copiado - revisar"
            suyo = memoria.nombrePdf(convenio, ent.documento, claveArchivo(origen, paginas)) \
                if memoria is not None else ""
            if suyo:    # el nombre que David le puso en la revisión: el número y la fecha se quedan
                nombre = partesDelNombre(Path(nombre).stem)[0] + limpiarNombrePdf(suyo) + Path(nombre).suffix
            extra = 2
            while nombre.lower() in usados:
                base = Path(nombre)
                nombre = f"{base.stem} ({extra}){base.suffix}"
                extra += 1
            usados.add(nombre.lower())
            final = destino / nombre
            if paginas is not None:
                from salida.extraer_documento import extraer
                extraer(origen, paginas, final)  # el PDF grande queda intacto
            else:
                shutil.copy2(origen, final)  # COPIA: el original queda intacto
            usados_origen.add(origen)
            if paginas is None:
                dup, parecidos = _copiasIguales(origen, buscador, lector)
                if dup:   # caso David 2026-12-22: el CE 2023/1504 guardado dos veces
                    obs = " ".join(x for x in (obs, "Hay otra copia igual de este archivo: " + "; ".join(
                        f"«{d.name}»" for d in dup[:3]) + " (duplicado: se entrega una sola vez).") if x)
                if parecidos:
                    obs = " ".join(x for x in (obs, "Posible copia del mismo documento: " + "; ".join(
                        f"«{d.name}»" for d in parecidos[:3]) + " (no se entregó; revise que sea igual).") if x)
            res = Resultado(ent, ped, estado, origen, final, obs, hojas=paginas)
            entregados[(origen, tuple(paginas or ()))] = res
            if marcador:
                marcador.marcar(res, nom_doc)
            # despues de marcar: el OCR guardado como texto invisible (buscable) en la copia
            capas += _capaTexto(final, origen, paginas, lector)
            resultados.append(res)
        resultados.extend(faltan)

    if incluir_indice:
        shutil.copy2(indice, destino / f"{'0' * ancho}_{indice.name}")

    # lo que no está pero otro documento lo cita: cita indirecta (REGLA DE DAVID 2026-12-14:
    # «yo trabajo con lo que me dan»; el respaldo es el documento que lo cita)
    for i, r in enumerate(resultados):
        if r.estado == CITA_INDIRECTA and r.origen is None:
            # el índice dice «cita indirecta»: se busca QUIÉN lo cita y con qué frase, para que
            # quede claro en el informe (David 2026-12-15)
            avance(f"Buscando quién cita «{r.entrada.documento[:50]}»…")
            c = _citadoEn(r.entrada, buscador, lector, convenio, resultados)
            if c:
                r_c = c[0][2]
                r.origen = c[0][0]
                r.destino = r_c.destino if r_c is not None else None
                r.observacion = (f"{r.observacion} Comprobado: {_textoCita(c)}")
            else:
                r.observacion += (" Ojo: no se encontró en las carpetas qué documento lo cita; "
                                  "revise que el índice diga cuál es.")
            if r.entrada.clase != "cita" and esPrincipal(r.entrada.documento, convenio):
                r.observacion += (" Ojo: es un documento principal (convenio, contrato o acta): "
                                  "confirme que de verdad no existe su PDF.")
            continue
        if r.estado not in ("No encontrado", NO_COINCIDE, NO_ADENTRO, FISICO) or _RE_PROCESO.match(r.entrada.documento or ""):
            continue      # (lo hallado era OTRO documento que lo cita: también cita indirecta)
        avance(f"Buscando quién cita «{r.entrada.documento[:50]}»…")
        c = _citadoEn(r.entrada, buscador, lector, convenio, resultados)
        if c and r.entrada.clase:
            r.observacion = " ".join(x for x in (
                r.observacion, f"Dijiste que es un documento propio y no está su PDF; solo se menciona: "
                f"{_textoCita(c)} Consígalo o, si es una cita, márquelo «Es una cita» en la revisión.") if x)
            if r.estado != FISICO:
                r.estado, r.detalle = SOLO_CITADO, f"{c[0][0].name}, {c[0][1]}"
            continue
        if c and esPrincipal(r.entrada.documento, convenio) and not _citadoPorElConvenio(c):
            # convenio, contrato o acta: que otro lo nombre no lo reemplaza (revisión 2026-12-22)
            r.observacion = " ".join(x for x in (
                r.observacion, f"Es un documento principal y no está su propio PDF; solo se menciona: "
                f"{_textoCita(c)} Consígalo; si de verdad no existe, ponga «Cita indirecta» en el "
                "ORIGEN del índice.") if x)
            if r.estado != FISICO:      # sigue pendiente, pero dice dónde lo nombran
                r.estado, r.detalle = SOLO_CITADO, f"{c[0][0].name}, {c[0][1]}"
            continue
        if c:
            r_c = c[0][2]
            o = (f"No se tiene el documento como archivo propio. {_textoCita(c)} Cita indirecta: "
                 "el respaldo es ese documento; no hace falta conseguirlo. Revise la frase.")
            resultados[i] = Resultado(r.entrada, r.pedido, CITA_INDIRECTA, c[0][0],
                                      r_c.destino if r_c is not None else None, o)

    buscador.vetados = set()
    _candidatosPorTitulo(resultados, buscador, lector, convenio, memoria)
    sin_texto = _pdfsSinTexto(buscador, lector)
    for r in resultados:
        if r.estado not in ("No encontrado", NO_ADENTRO) or not sin_texto:
            continue
        # el PDF que podría ser no se lee: no es «No encontrado» (David 2026-12-23, 27058199.pdf)
        suyo = next((p for p in sin_texto if p == r.origen or _podriaSer(r.entrada, p, convenio)), None)
        if suyo is not None:
            r.estado, r.origen, r.detalle = SIN_TEXTO, suyo, suyo.name
        r.observacion = " ".join(x for x in (
            r.observacion, f"{len(sin_texto)} PDF no tienen texto y no se pudieron revisar: "
            + "; ".join(f"«{p.name}»" for p in sin_texto[:5]) + ". Ábralos: puede ser uno de ellos.") if x)
    if memoria is not None:
        for r in resultados:       # lo que eligió ya no está: se dice, no se calla
            reg = memoria.elegido(convenio, r.entrada.documento)
            if reg and r.entrada.clase != "cita" and _claveFilaMem(r.entrada.documento) not in elegidos:
                r.observacion = (f"OJO: usted eligió «{reg.get('nombre', '')}» para esta fila, pero ya no está "
                                 f"en las carpetas ni en su lugar ({reg.get('ruta', '')}). "
                                 + (r.observacion or "")).strip()
        _aplicarMemoria(resultados, convenio, memoria, elegidos, buscador, lector, archivos, avance)
    for r in resultados:
        if r.entrada.clase and r.entrada.clase != "cita":
            r.observacion = " ".join(x for x in (
                f"Dijiste que es: {r.entrada.clase}" + (f" (el índice dice «{r.entrada.original}»)."
                                                        if r.entrada.original else "."), r.observacion) if x)
    if lector.sin_leer:   # lo que falta puede estar en un escaneado que aún no se leyó
        n = len(lector.sin_leer)
        for r in resultados:
            if r.estado in FALTANTES:
                r.observacion = " ".join(x for x in (
                    r.observacion, f"Ojo: {n} PDF escaneado(s) aún no se leyeron (OCR pendiente); "
                    "puede estar en uno de ellos.") if x)

    n_pdf = len(_pdfsDeRespaldo(buscador))
    for r in resultados:
        r.motivo = _motivo(r, lector, convenio, n_pdf)
    _avisosDelIndice(resultados, buscador, lector, convenio)

    # el 01 es el documento más reciente y el último el más antiguo, ya con la fecha final
    _renumerar(destino, resultados, ancho)

    _parar()
    avance("Armando el índice en PDF con enlaces…")
    indice_pdf = escribirIndicePdf(destino, resultados, convenio, indice)

    actualizada = ""
    a_mano = []   # archivos que usted cambió a mano y se guardaron aparte antes de reemplazarlos
    if destino != carpeta_final:
        avance(f"Actualizando la carpeta «{carpeta_final.name}»…")
        sinc = sincronizar(destino, carpeta_final, esArchivoDeEntrega,
                           conocidos=(antes or {}).get("entregados"))
        actualizada = textoResumen(sinc)
        a_mano = list(sinc.get("a_mano") or [])
        for r in resultados:
            if r.destino is not None:
                r.destino = carpeta_final / sinc["nombres"].get(r.destino.name, r.destino.name)
        if indice_pdf is not None:
            indice_pdf = carpeta_final / sinc["nombres"].get(indice_pdf.name, indice_pdf.name)
        destino = carpeta_final

    # lo puesto a mano que ya quedó con su nombre correcto: el original sale de la carpeta
    # (Papelera o _REEMPLAZADOS_), para que no quede el documento dos veces
    renombrados, sueltos = [], []
    if manuales:
        from salida.actualizar_carpeta import _retirar
        momento = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        usados_m = {r.origen: r for r in resultados if r.origen in buscador.manuales and r.destino}
        for m in manuales:
            r = usados_m.get(m)
            if r is not None and m.exists() and m != r.destino and r.destino.exists():
                try:
                    _retirar(m, destino, momento)
                    renombrados.append(f"«{m.name}» → «{r.destino.name}»")
                    r.observacion = (f"Lo puso a mano como «{m.name}»: se le cambió el nombre al "
                                     f"de la fila {r.entrada.numero} del índice. {r.observacion}").strip()
                except OSError:
                    pass
            elif r is None:
                sueltos.append(m.name)
    # todos los archivos de la carpeta con el mismo formato: «N.º - fecha - documento»
    sin_formato = sorted(p.name for p in destino.iterdir()
                         if p.is_file() and _RE_EXT.search(p.name) and esArchivoDeEntrega(p.name)
                         and not p.name.startswith(("00_INDICE_", "0_", "00_"))
                         and not tieneFormato(p.name))

    informe = Path(str(destino) + SUFIJO_INFORME)
    progreso = compararConAnterior(antes, resultados, carpetas, archivos)
    # lo que el informe cita y el índice no tiene: no se dice «COMPLETO» (revisión 2026-12-22)
    progreso["sin_fila"] = sinFilaEnIndice(informe_final, entradas) if informe_final else []
    ilegibles = pdfsIlegibles(archivos)
    progreso["ilegibles"] = [f"{p.name} ({m})" for p, m in ilegibles]
    resumen = {
        "Índice": str(indice), "Convenio": convenio, "Carpeta de entrega": str(destino),
        "Carpetas revisadas": "; ".join(str(c) for c in carpetas),
        "Archivos revisados": len(archivos),
        "Informes/índices no usados como respaldo": len(informes), "Documentos del índice": len(entradas),
        "Archivos pedidos": sum(len(e.pedidos) for e in entradas),
        "Copiados": sum(r.estado == "Copiado" for r in resultados),
        "Copiados para revisar": sum(r.estado == "Copiado - revisar" for r in resultados),
        "Extraídos de un PDF grande": sum(r.estado in (EXTRAIDO, EXTRAIDO_REVISAR) for r in resultados),
        "Extraídos para revisar": sum(r.estado == EXTRAIDO_REVISAR for r in resultados),
        "Hojas con texto buscable (OCR guardado)": capas,
        "No encontrados": sum(r.estado == "No encontrado" for r in resultados),
        "No hallados dentro del PDF": sum(r.estado == NO_ADENTRO for r in resultados),
        "No eran el documento (no se entregaron)": sum(r.estado == NO_COINCIDE for r in resultados),
        **{k: sum(r.estado == e for r in resultados) for k, e in (
            ("Solo citados en otro documento", SOLO_CITADO), ("Sin texto, revisar a mano", SIN_TEXTO))
           if any(r.estado == e for r in resultados)},
        **({"Filas del índice que parecen mal": "; ".join(
            f"N.º {n}: {a}" for n, a in dict.fromkeys(
                (r.entrada.numero, r.aviso) for r in resultados if r.aviso))}
           if any(r.aviso for r in resultados) else {}),
        "Físicos (falta escanear)": sum(r.estado == FISICO for r in resultados),
        **({"No aplica (lo marcó usted)": sum(r.estado == NO_APLICA for r in resultados)}
           if any(r.estado == NO_APLICA for r in resultados) else {}),
        **({"PDF escaneados sin leer todavía (OCR pendiente)":
            "; ".join(f"{p.name} ({n} hojas)" for p, n in lector.sin_leer.items())}
           if lector.sin_leer else {}),
        **({"Informe final": str(informe_final),
            "Citados en el informe (marcados en el PDF)": sum(bool(r.citado) for r in resultados)}
           if informe_final else {}),
        "Índice en PDF (clic para abrir cada documento)": indice_pdf.name if indice_pdf else
        "No se pudo crear",
        **({"Carpeta existente": actualizada} if actualizada else {}),
        **({"Puestos a mano y renombrados": "; ".join(renombrados)} if renombrados else {}),
        **({"Puestos a mano que no son de ninguna fila del índice": "; ".join(sueltos)}
           if sueltos else {}),
        "Nombres con formato «N.º - fecha - documento»": (
            "todos" if not sin_formato else "faltan: " + "; ".join(sin_formato)),
        "Estado del índice": textoAvance(progreso),
        **({"Citados en el informe y sin fila en el índice": "; ".join(progreso["sin_fila"])}
           if progreso["sin_fila"] else {}),
        **({"PDF que no se pudieron leer": "; ".join(
            f"{p.name} ({m}) en {p.parent}" for p, m in ilegibles)} if ilegibles else {}),
        **({"Revisión anterior": antes["fecha"],
            "Encontrados ahora (antes faltaban)": "; ".join(
                f"{r.entrada.numero} {r.entrada.documento}" for r in progreso["hallados_ahora"]) or "ninguno",
            "Archivos nuevos o cambiados": len(progreso["archivos_nuevos"]),
            "Carpetas nuevas": "; ".join(progreso["carpetas_nuevas"]) or "ninguna"}
           if antes else {}),
        "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    from salida.actualizar_carpeta import firmasDe
    entregados = firmasDe(destino, esArchivoDeEntrega)
    try:
        escribirInforme(informe, resultados, resumen, progreso["firmas"], entregados)
    except PermissionError:   # abierto en Excel: se guarda al lado
        informe = informe.with_name(f"{informe.stem} (nuevo){informe.suffix}")
        escribirInforme(informe, resultados, resumen, progreso["firmas"], entregados)
    return {"carpeta": destino, "informe": informe, "resultados": resultados, "indice_pdf": indice_pdf, "progreso": progreso,
            "resumen": resumen, "convenio": convenio, "sin_leer": dict(lector.sin_leer), "a_mano": a_mano}


class _Marcador:
    """Marca en cada PDF de la entrega lo que el informe final cita de él."""

    def __init__(self, informe_final, convenio: str, config: dict | None, avance):
        from salida.citas_informe import leerInforme
        self.parrafos = leerInforme(informe_final)
        self.convenio = convenio
        self.config = config
        self.avance = avance
        self.motor = None
        self.sin_ocr = False

    def _motor(self):
        if self.motor is None and not self.sin_ocr:
            try:
                from ocr.motor_ocr import MotorOCR
                if self.config is None:
                    from config.cargador import cargarConfig
                    self.config = cargarConfig()
                self.motor = MotorOCR(self.config)
            except Exception:
                self.sin_ocr = True   # sin Tesseract: solo se marcan hojas con texto
        return self.motor

    def marcar(self, res: Resultado, nombre_doc: str | None = None) -> None:
        from salida.citas_informe import citasDelDocumento, marcarPdf
        if not res.destino or res.destino.suffix.lower() != ".pdf":
            return
        # el informe lo llama como el índice, no con la clase que David eligió
        cita = citasDelDocumento(self.parrafos, nombre_doc or res.entrada.original
                                 or res.entrada.documento, self.convenio)
        if not cita.parrafos and nombre_doc:
            cita = citasDelDocumento(self.parrafos, res.entrada.documento, self.convenio)
        if not cita.parrafos:
            return
        self.avance(f"Marcando en {res.destino.name} lo que cita el informe…")
        try:
            marcas = marcarPdf(res.destino, cita, self.config, self._motor())
        except Exception as e:  # PDF protegido o danado: la copia queda sin marcas
            res.observacion = " ".join(x for x in (res.observacion,
                                                   f"No se pudo marcar el PDF ({e}).") if x)
            return
        res.citado = cita.numerales + (f" ({marcas} datos marcados)" if marcas else
                                       " (solo nota en la 1.ª hoja)")


def nombreIndicePdf(convenio: str) -> str:
    return f"00_INDICE_{convenio or 'ENTREGA'}.pdf"


def escribirIndicePdf(destino: Path, resultados: list[Resultado], convenio: str,
                      indice: Path) -> Path | None:
    """`00_INDICE_<convenio>.pdf` en la carpeta de entrega: cada documento con enlace a su
    archivo (clic y se abre). Va en la misma carpeta, así los enlaces siguen al mover la
    carpeta entera. Nunca hace fallar la entrega."""
    from salida.indice_pdf import Enlace, Fila, Tabla, crearIndicePdf, fechaHoy
    try:
        copiados = sorted((r for r in resultados if r.destino), key=lambda r: r.destino.name.lower())
        por_entrada: dict[int, int] = {}
        for r in copiados:
            por_entrada[id(r.entrada)] = por_entrada.get(id(r.entrada), 0) + 1
        filas = []
        for r in copiados:
            nro, _, resto = r.destino.stem.partition(" - ")
            if not resto:
                nro, resto = "", r.destino.stem
            texto = r.entrada.documento if por_entrada[id(r.entrada)] == 1 and r.entrada.documento \
                else resto
            hojas = ""
            if r.destino.suffix.lower() == ".pdf":
                try:
                    import pymupdf as fitz
                    with fitz.open(str(r.destino)) as d:
                        hojas = str(d.page_count)
                except Exception:
                    pass
            fecha = r.entrada.fecha_texto or (r.entrada.fecha.strftime("%d/%m/%Y")
                                              if r.entrada.fecha else "")
            filas.append(Fila([nro, Enlace(texto, r.destino.name), fecha, hojas,
                               r.entrada.numero, (r.citado or "").split(" (")[0]],
                              nota=r.destino.name, resaltar="revisar" in r.estado))
        faltan = [r for r in resultados if not r.destino]
        filas_f = [Fila([r.entrada.numero, r.entrada.documento, r.entrada.fecha_texto,
                         "Físico: falta escanearlo" if r.estado == FISICO else r.estadoTexto])
                   for r in sorted(faltan, key=lambda r: ESTADOS_ORDEN[r.estado])]
        tablas = [
            Tabla("Documentos de la carpeta", [("N.º", 6), ("Documento (clic para abrir)", 50),
                                               ("Fecha", 12), ("Hojas", 7), ("N.º en el índice", 9),
                                               ("Citado en el informe", 16)], filas,
                  vacia="No se copió ningún documento."),
        ]
        if filas_f:
            tablas.append(Tabla("No incluidos en la carpeta", [("N.º índice", 9), ("Documento", 55),
                                                               ("Fecha", 12), ("Motivo", 24)], filas_f))
        sub = [f"Convenio Nro. {convenio}" if convenio else "",
               f"Desde el índice: {indice.name}",
               f"{len(filas)} documentos · generado el {fechaHoy()}"]
        return crearIndicePdf(destino / nombreIndicePdf(convenio), "ÍNDICE DE LA CARPETA DE ENTREGA",
                              sub, tablas,
                              ayuda="Haga clic en el nombre de un documento para abrirlo. Este índice "
                                    "debe quedar en la misma carpeta que los documentos (si mueve o "
                                    "comprime la carpeta, muévala entera). Ábralo con Adobe Acrobat "
                                    "Reader: el visor de Edge o Chrome no abre enlaces a otros "
                                    "archivos. En amarillo: revisar.")
    except Exception:
        return None


# ============================================================ completar de a poco
FALTA = ("No encontrado", NO_ADENTRO, NO_COINCIDE, SOLO_CITADO, SIN_TEXTO, FISICO)


def _firma(p: Path) -> tuple[str, int, int]:
    try:
        st = p.stat()
        return (str(p), st.st_size, int(st.st_mtime))
    except OSError:
        return (str(p), 0, 0)


def revisionAnterior(carpeta: str | Path) -> dict | None:
    """Lo que dejó la vez anterior en <carpeta>_INFORME.xlsx: qué faltaba, en qué carpetas se
    buscó y qué archivos había. None si nunca se hizo."""
    ruta = Path(str(carpeta) + SUFIJO_INFORME)
    if not ruta.exists():
        return None
    try:
        from openpyxl import load_workbook
        wb = load_workbook(ruta, read_only=True)
        faltan = []
        ws = wb["Entrega"]
        for fila in ws.iter_rows(min_row=2, values_only=True):
            if not fila or str(fila[4] or "").split(":")[0] not in FALTA:
                continue
            faltan.append({"numero": str(fila[0] or ""), "documento": str(fila[1] or ""),
                           "archivo": str(fila[3] or ""), "estado": str(fila[4]).split(":")[0]})
        datos = {}
        if "Resumen" in wb.sheetnames:
            for k, v in wb["Resumen"].iter_rows(values_only=True):
                datos[str(k)] = v
        firmas = set()
        if "_archivos" in wb.sheetnames:
            for a, t, m in wb["_archivos"].iter_rows(values_only=True):
                firmas.add((str(a), int(t or 0), int(m or 0)))
        entregados = None   # lo que dejó el programa en la carpeta (None = versión vieja: no se sabe)
        if "_entregados" in wb.sheetnames:
            entregados = {str(a): [int(t or 0), int(m or 0)]
                          for a, t, m in wb["_entregados"].iter_rows(values_only=True) if a}
        wb.close()
    except Exception:
        return None
    carpetas = [c for c in str(datos.get("Carpetas revisadas") or "").split("; ") if c]
    return {"faltan": faltan, "carpetas": carpetas, "firmas": firmas, "entregados": entregados,
            "fecha": str(datos.get("Fecha") or ""), "informe": ruta}


def _claveFalta(numero: str, documento: str, archivo: str) -> str:
    return f"{numero}|{normalizar(documento)}|{normalizar(archivo)}"


def compararConAnterior(antes: dict | None, resultados: list[Resultado], carpetas: list,
                        archivos: list[Path]) -> dict:
    """Qué cambió desde la última revisión: encontrados ahora, siguen faltando, archivos y
    carpetas nuevas. `completo` = ya no falta nada del índice."""
    faltan = [r for r in resultados if r.estado in FALTA]
    firmas = [_firma(p) for p in archivos]
    d = {"faltan": faltan, "completo": not faltan, "firmas": firmas, "primera": antes is None,
         "hallados_ahora": [], "archivos_nuevos": [], "carpetas_nuevas": []}
    if antes is None:
        return d
    previos = {_claveFalta(f["numero"], f["documento"], f["archivo"]) for f in antes["faltan"]}
    for r in resultados:
        if r.destino is not None and r.entrada.clase != "cita" and any(
                _claveFalta(r.entrada.numero, doc, r.pedido.nombre) in previos
                for doc in (r.entrada.documento, r.entrada.original) if doc):
            d["hallados_ahora"].append(r)
    if antes["firmas"]:
        d["archivos_nuevos"] = [Path(a) for a, t, m in firmas if (a, t, m) not in antes["firmas"]]
    previas = {str(Path(c)).lower() for c in antes["carpetas"]}
    d["carpetas_nuevas"] = [str(c) for c in carpetas if str(Path(c)).lower() not in previas]
    return d


def pdfsIlegibles(archivos: list[Path]) -> list[tuple[Path, str]]:
    """[(pdf, motivo)] de los PDF que no se pueden abrir: vacíos, dañados o con clave
    (revisión 2026-12-22: antes no se avisaban)."""
    import pymupdf as fitz
    malos: list[tuple[Path, str]] = []
    for p in archivos:
        if p.suffix.lower() != ".pdf":
            continue
        try:
            if p.stat().st_size == 0:
                malos.append((p, "está vacío, 0 KB"))
                continue
            with fitz.open(str(p)) as d:
                if d.needs_pass:
                    malos.append((p, "tiene clave"))
                elif d.page_count == 0:
                    malos.append((p, "no tiene hojas"))
        except Exception:
            malos.append((p, "está dañado o no es un PDF"))
    return malos


def esPrincipal(nombre: str, convenio: str = "") -> bool:
    """Convenio, contrato o acta de este expediente (salida/indice_informe.esPrincipal)."""
    from salida.indice_informe import esPrincipal as _es
    return _es(nombre, convenio)


def _citadoPorElConvenio(citas: list[tuple]) -> bool:
    """True si lo cita el propio convenio (no un modificatorio): entonces es anterior al convenio
    y no es uno de sus documentos (caso 029: el contrato 041 de otro convenio, citado para explicar
    un saldo, sí es cita indirecta)."""
    for c in citas:
        doc = (c[4][0] if len(c) > 4 and c[4] else "") or ""
        if re.match(r"(?i)\s*convenio(?!\s+modificatorio)", doc):
            return True
    return False


def sinFilaEnIndice(informe: str | Path, entradas: list[EntradaIndice]) -> list[str]:
    """Documentos que el informe final cita y que no tienen fila en el índice (por su número o
    su nombre), más las frases que parecen un documento y el programa no pudo reconocer.
    Nunca falla: si no se puede leer el informe, devuelve []."""
    try:
        from salida.indice_informe import detectarDocumentos, leerInforme, posiblesOmitidos
        parrafos, datos = leerInforme(informe)
        docs = [d for d in detectarDocumentos(parrafos, datos) if not d.normativa]
        dudas = posiblesOmitidos(parrafos, docs)
    except Exception:
        return []
    from salida.extraer_documento import claveCodigo
    textos = [normalizar(f"{e.documento} {e.original}") + "_" + normalizar(" ".join(p.nombre for p in e.pedidos))
              for e in entradas]
    claves = [claveCodigo(e.documento) for e in entradas]
    faltan: list[str] = []
    for d in docs:
        if d.codigo:
            k = claveCodigo(d.codigo).strip("_")
            if k and any(k in c or k in t for c, t in zip(claves, textos)):
                continue
        else:
            n = normalizar(d.nombre)
            if n and any(n in t for t in textos):
                continue
        if d.cita_en or d.origen_sugerido == "propio":
            continue   # lo conoce por otro documento o es del propio informe: no es fila
        faltan.append(d.descripcion().split(" (")[0])
    faltan += [f"«{f[:80]}…» ({n})" for n, f in dudas]
    return faltan


def textoAvance(d: dict) -> str:
    """Frase para la pantalla: qué se halló ahora y si el índice quedó completo."""
    partes = []
    if not d["primera"]:
        if d["carpetas_nuevas"]:
            partes.append(f"{len(d['carpetas_nuevas'])} carpeta(s) nueva(s)")
        if d["archivos_nuevos"]:
            partes.append(f"{len(d['archivos_nuevos'])} archivo(s) nuevo(s) o cambiado(s) desde la "
                          "vez anterior")
        if d["hallados_ahora"]:
            partes.append(f"se encontraron {len(d['hallados_ahora'])} que antes faltaban")
        elif d["carpetas_nuevas"] or d["archivos_nuevos"]:
            partes.append("pero ninguno de los que faltaban")
    t = ("; ".join(partes) + ". ") if partes else ""
    sin_fila = d.get("sin_fila") or []
    ilegibles = d.get("ilegibles") or []
    if ilegibles:   # lo que falta (o algo del índice) puede estar en uno de ellos
        t += (f"Ojo: {len(ilegibles)} PDF no se pudieron leer: " + "; ".join(ilegibles[:4])
              + (" …" if len(ilegibles) > 4 else "") + ". Ábralos para ver qué son (o pida una copia "
              "sana). ")
    if d["completo"] and sin_fila:
        return t + (f"Están todos los documentos del índice, PERO el informe cita {len(sin_fila)} "
                    "documento(s) que no están en el índice: " + "; ".join(sin_fila[:5])
                    + (" …" if len(sin_fila) > 5 else "") + ". Revise el índice (o vuelva a crearlo "
                    "desde el informe) y pulse de nuevo el botón.")
    if d["completo"]:
        return t + "ÍNDICE COMPLETO: todos los documentos están en la carpeta."
    fis = sum(r.estado == FISICO for r in d["faltan"])
    t += f"Faltan {len(d['faltan'])} documento(s) del índice"
    t += f" ({fis} son FÍSICOS sin escanear)" if fis else ""
    return t + (". Agregue la carpeta donde puedan estar (o ponga ahí los archivos) y vuelva a "
                "pulsar el botón: se busca de nuevo y se actualiza la misma carpeta.")


def resumenFinal(r: dict) -> dict:
    """Resumen corto al terminar la entrega (revisión 2026-12-22): qué salió bien y qué debe revisar
    usted. Solo cuenta lo que ya trae el resumen; no inventa nada."""
    s = r.get("resumen") or {}
    prog = r.get("progreso") or {}
    n = lambda k: int(s.get(k) or 0)   # noqa: E731
    bien, revisar = [], []
    if n("Copiados"):
        bien.append(f"{n('Copiados')} documento(s) copiados con su nombre correcto.")
    if n("Extraídos de un PDF grande"):
        bien.append(f"{n('Extraídos de un PDF grande')} documento(s) sacados de un PDF grande (solo sus hojas).")
    if prog.get("completo") and not prog.get("sin_fila"):
        bien.append("Están todos los documentos del índice.")
    if r.get("indice_pdf"):
        bien.append("El índice en PDF tiene enlaces: clic en un documento y se abre.")
    para_revisar = n("Copiados para revisar") + n("Extraídos para revisar")
    if para_revisar:
        revisar.append(f"{para_revisar} documento(s) copiados con duda: confirme que son los correctos.")
    falta = n("No encontrados") + n("No hallados dentro del PDF")
    if falta:
        revisar.append(f"{falta} documento(s) del índice no se encontraron.")
    if n("Solo citados en otro documento"):
        revisar.append(f"{n('Solo citados en otro documento')} documento(s) no están: otro documento solo los nombra.")
    if n("Sin texto, revisar a mano"):
        revisar.append(f"{n('Sin texto, revisar a mano')} documento(s) pueden estar en un PDF que no se puede leer.")
    if s.get("Filas del índice que parecen mal"):
        revisar.append("Hay filas del índice cuyo monto o tipo no cuadra con los documentos "
                       "(filtro «Con aviso» de la revisión).")
    if n("Físicos (falta escanear)"):
        revisar.append(f"{n('Físicos (falta escanear)')} documento(s) están en papel: falta escanearlos.")
    sin_fila = prog.get("sin_fila") or []
    if sin_fila:
        revisar.append(f"El informe cita {len(sin_fila)} documento(s) que no están en el índice.")
    ilegibles = prog.get("ilegibles") or []
    if ilegibles:
        revisar.append(f"{len(ilegibles)} PDF no se pudieron leer: ábralos para ver qué son.")
    if s.get("Puestos a mano que no son de ninguna fila del índice"):
        revisar.append("Hay archivos puestos a mano que no corresponden a ninguna fila (no se tocaron).")
    if r.get("a_mano"):
        revisar.append(f"{len(r['a_mano'])} archivo(s) que usted cambió a mano se guardaron aparte antes de "
                       "reemplazarlos.")
    return {"bien": bien, "revisar": revisar, "carpeta": r.get("carpeta")}


def escribirInforme(ruta: Path, resultados: list[Resultado], resumen: dict,
                    firmas: list | None = None, entregados: dict | None = None) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "Entrega"
    cols = [("N.º índice", 9), ("Documento", 50), ("Fecha", 12), ("Archivo del índice", 46),
            ("Estado", 18), ("Nombre en la entrega", 50), ("Encontrado en", 70),
            ("Observación", 70), ("Citado en el informe", 30),
            ("Motivo (qué se buscó y qué se encontró)", 60), ("Aviso sobre la fila del índice", 50)]
    ws.append([c for c, _ in cols])
    for i, (_, ancho) in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = ancho
        ws.cell(1, i).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, i).fill = PatternFill("solid", fgColor="305496")
    colores = {"Copiado": "E2EFDA", "Copiado - revisar": "FFF2CC", "No encontrado": "F8CBAD",
               FISICO: "DDEBF7", EXTRAIDO: "E2EFDA", EXTRAIDO_REVISAR: "FFF2CC", NO_ADENTRO: "F8CBAD",
               NO_COINCIDE: "F8CBAD", SOLO_CITADO: "F8CBAD", SIN_TEXTO: "F8CBAD", CITA_INDIRECTA: "EDEDED", NO_APLICA: "EDEDED"}
    for r in sorted(resultados, key=lambda r: (ESTADOS_ORDEN[r.estado],
                                               r.destino.name if r.destino else "")):
        ws.append([r.entrada.numero, r.entrada.documento, r.entrada.fecha_texto, r.pedido.nombre,
                   r.estadoTexto, r.destino.name if r.destino else "",
                   str(r.origen) if r.origen else "",
                   " ".join(x for x in (r.observacion, f"Nota del índice: {r.pedido.nota}"
                                        if r.pedido.nota else "") if x), r.citado, r.motivo, r.aviso])
        fila = ws.max_row
        ws.cell(fila, 5).fill = PatternFill("solid", fgColor=colores[r.estado])
        for c in range(1, len(cols) + 1):
            ws.cell(fila, c).alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wr = wb.create_sheet("Resumen")
    for k, v in resumen.items():
        wr.append([k, v])
        wr.cell(wr.max_row, 1).font = Font(bold=True)
    wr.column_dimensions["A"].width = 26
    wr.column_dimensions["B"].width = 100
    if firmas:   # para saber, la próxima vez, qué archivos son nuevos
        wa = wb.create_sheet("_archivos")
        for f in firmas:
            wa.append(list(f))
        wa.sheet_state = "hidden"
    if entregados is not None:   # lo que dejó el programa: si cambia, lo cambió el usuario
        we = wb.create_sheet("_entregados")
        for nombre, (t, m) in sorted(entregados.items()):
            we.append([nombre, t, m])
        we.sheet_state = "hidden"
    wb.save(ruta)
