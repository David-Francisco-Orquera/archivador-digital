"""Comprimir y dividir para Quipux (pantalla 10).

Quipux acepta como maximo 10 MB por archivo. Los respaldos escaneados a color pesan cientos de MB.
Este motor (sin ventana, para poder probarlo):
  1. Abre un .rar / .zip / .7z (con 7-Zip portable incluido) o una carpeta con PDF.
     Lo comprimido se descomprime en una carpeta TEMPORAL; los originales nunca se tocan.
  2. Ordena los PDF por nombre (AAAA-MM-DD... queda cronologico) o segun un .txt (una linea por archivo).
  3. Comprime cada PDF como el /ebook de Ghostscript, pero con PyMuPDF (ya va dentro del programa):
     las imagenes escaneadas bajan a 150 ppp, JPEG calidad media, en escala de grises (o a color).
     El texto y lo que no es imagen se conservan.
  4. Une y divide en partes de maximo 9,5 MB sin cortar documentos; solo si un documento solo pasa
     del limite se divide por paginas. Nombres <NOMBRE>_ANEXO_parte_1_de_N.pdf
  5. Deja <NOMBRE>_CONTROL.xlsx y <NOMBRE>_CONTROL.txt (partes, documentos, paginas, pesos).
"""
from __future__ import annotations

import datetime as dt
import io
import math
import os
import re
import shutil
import subprocess
import tempfile
import time
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

MB = 1024 * 1024
LIMITE_MB = 9.5
DPI = 150
CALIDAD = 60                 # JPEG "media" (parecido a /ebook)
UMBRAL = 1.15                # solo se bajan las imagenes con mas de 150 x 1,15 ppp
COMPRIMIDOS = {".rar", ".zip", ".7z"}
PREFIJO_TEMPORAL = "Archivador_Quipux_"
CLAVE_FALSA = "-pSinClave_Archivador"   # asi 7-Zip nunca se queda esperando que alguien escriba una clave

Avance = Callable[[str, int, int, str], None]   # fase, hecho, total, texto


class ErrorQuipux(Exception):
    """Error con un mensaje claro en español para mostrar tal cual."""


class Cancelado(Exception):
    pass


@dataclass
class Opciones:
    entrada: str                          # .rar / .zip / .7z / carpeta
    nombre: str = ""                      # <NOMBRE> de las partes (vacio = nombre de la entrada)
    orden_txt: str = ""                   # vacio = por nombre
    color: bool = False                   # True = dejar a color
    limite_mb: float = LIMITE_MB
    dpi: int = DPI
    calidad: int = CALIDAD
    carpeta_salida: str = ""              # vacio = al lado de la entrada


@dataclass
class Documento:
    ruta: Path                            # PDF a leer (en la carpeta temporal o el original)
    nombre: str                           # como se muestra (ruta relativa dentro del RAR/carpeta)
    paginas: int = 0
    peso_original: int = 0
    peso_final: int = 0
    comprimido: Path | None = None
    error: str = ""
    nota: str = ""
    partes: list[str] = field(default_factory=list)


# ======================================================================= utilidades
def _sin_tildes(t: str) -> str:
    return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()


def clave_natural(texto: str) -> list:
    """'2021-03-4 doc 10' < '2021-03-4 doc 9' no: los numeros se comparan como numeros."""
    return [(0, int(p), "") if p.isdigit() else (1, 0, p) for p in re.split(r"(\d+)", _sin_tildes(texto)) if p]


def nombre_seguro(texto: str) -> str:
    t = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", texto).strip().strip(".")
    return re.sub(r"\s+", " ", t)[:80] or "DOCUMENTOS"


def mb(n: int) -> float:
    return round(n / MB, 2)


def _texto_mb(n: int) -> str:
    return f"{n / MB:,.2f} MB".replace(",", "X").replace(".", ",").replace("X", ".")


def ruta_libre(carpeta: Path) -> Path:
    if not carpeta.exists():
        return carpeta
    i = 2
    while Path(f"{carpeta}_{i}").exists():
        i += 1
    return Path(f"{carpeta}_{i}")


def nombre_parte(nombre: str, i: int, n: int) -> str:
    return f"{nombre}_ANEXO_parte_{i}_de_{n}.pdf"


def limpiar_temporales_viejos(horas: float = 12) -> None:
    """Borra carpetas temporales que hayan quedado de un cierre forzado (nunca las de ahora)."""
    base = Path(tempfile.gettempdir())
    limite = time.time() - horas * 3600
    for c in base.glob(PREFIJO_TEMPORAL + "*"):
        try:
            if c.is_dir() and c.stat().st_mtime < limite:
                shutil.rmtree(c, ignore_errors=True)
        except OSError:
            pass


# ======================================================================= 7-Zip
def ruta_7zip() -> Path | None:
    """7z.exe incluido en el paquete (carpeta 7zip al lado del .exe). En desarrollo, el instalado."""
    from utilidades.comunes import carpeta_base
    candidatos = [carpeta_base() / "7zip" / "7z.exe"]
    if os.name == "nt":
        for pf in (os.environ.get("ProgramFiles"), os.environ.get("ProgramW6432"), os.environ.get("ProgramFiles(x86)")):
            if pf:
                candidatos.append(Path(pf) / "7-Zip" / "7z.exe")
    for c in candidatos:
        if c.exists():
            return c
    for exe in ("7z", "7zz", "7za"):
        w = shutil.which(exe)
        if w:
            return Path(w)
    return None


def _explicar_7zip(salida: str, archivo: Path) -> str:
    s = salida.lower()
    tipo = archivo.suffix.upper().lstrip(".") or "archivo"
    if "wrong password" in s or "encrypted" in s or "contraseña" in s:
        return f"El {tipo} está protegido con contraseña: {archivo.name}. Ábralo con su clave, guarde los PDF en una carpeta y elija esa carpeta."
    if "missing volume" in s or "unavailable start of archive" in s or "volumen" in s:
        return f"Falta una de las partes del {tipo} ({archivo.name}). Ponga todas las partes (.part1, .part2…) en la misma carpeta."
    if "not enough space" in s or "no space" in s or "espacio" in s:
        return "No hay espacio suficiente en el disco para descomprimir. Libere espacio e intente de nuevo."
    if "unexpected end" in s or "crc failed" in s or "data error" in s or "headers error" in s:
        return f"El {tipo} está dañado o incompleto (¿se terminó de descargar?): {archivo.name}"
    if "can not open" in s or "cannot open" in s or "is not archive" in s:
        return f"No se pudo abrir {archivo.name}: está dañado o no es un {tipo} de verdad."
    return f"No se pudo descomprimir {archivo.name}. Detalle: {salida.strip()[-300:]}"


def _ejecutar_7zip(args: list[str], cancelado, al_avanzar=None, proceso: list | None = None) -> tuple[int, str]:
    from utilidades import sin_consola, cierre
    exe = ruta_7zip()
    if not exe:
        raise ErrorQuipux("No se encontró 7-Zip dentro del programa (carpeta 7zip). Vuelva a copiar el "
                          "Archivador completo o use una carpeta con los PDF en vez del RAR.")
    p = sin_consola.abrir([str(exe), *args], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    if proceso is not None:
        proceso.append(p)
    trozos: list[bytes] = []
    try:
        while True:
            if cancelado():
                cierre.terminar_arbol(p.pid)
                p.wait(10)
                raise Cancelado()
            b = p.stdout.read1(4096) if hasattr(p.stdout, "read1") else p.stdout.read(4096)
            if not b:
                break
            trozos.append(b)
            if al_avanzar:
                m = re.findall(rb"(\d{1,3})%", b)
                if m:
                    al_avanzar(min(100, int(m[-1])))
        p.wait()
        if cancelado():
            raise Cancelado()
    finally:
        cierre.olvidar_proceso(p)
        if p.stdout:
            p.stdout.close()
    return p.returncode, b"".join(trozos).decode("utf-8", "replace")


def _listar_7zip(archivo: Path, cancelado) -> tuple[list[tuple[str, int]], bool]:
    """[(ruta, tamaño)] de los archivos y si alguno esta cifrado."""
    codigo, out = _ejecutar_7zip(["l", "-slt", "-sccUTF-8", CLAVE_FALSA, "-y", str(archivo)], cancelado)
    bajo = out.lower()
    if "wrong password" in bajo or "open encrypted" in bajo:
        raise ErrorQuipux(_explicar_7zip("wrong password", archivo))
    if "----------" not in out:
        raise ErrorQuipux(_explicar_7zip(out, archivo))
    entradas, cifrado = [], False
    for bloque in re.split(r"\r?\n\r?\n", out.split("----------", 1)[1]):
        d = dict(re.findall(r"^(\w[\w ]*?) = (.*?)\r?$", bloque, re.M))
        if "Path" not in d or d.get("Folder") == "+" or d.get("Attributes", "").startswith("D"):
            continue
        if d.get("Encrypted") == "+":
            cifrado = True
        try:
            tam = int(d.get("Size") or 0)
        except ValueError:
            tam = 0
        entradas.append((d["Path"], tam))
    if codigo != 0 and not entradas:
        raise ErrorQuipux(_explicar_7zip(out, archivo))
    return entradas, cifrado


# ======================================================================= abrir la entrada
def _arreglar_nombre_zip(info: zipfile.ZipInfo) -> str:
    """Los ZIP hechos por Windows guardan los nombres en la pagina de codigos del DOS (850)."""
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("cp850")
    except UnicodeError:
        return info.filename


def _destino_seguro(base: Path, relativo: str) -> Path:
    partes = [nombre_seguro(p) for p in re.split(r"[\\/]+", relativo) if p not in ("", ".", "..")]
    destino = base.joinpath(*partes) if partes else base / "sin_nombre.pdf"
    if not str(destino.resolve()).startswith(str(base.resolve())):
        raise ErrorQuipux(f"El comprimido tiene una ruta extraña y no se abrirá: {relativo}")
    return destino


def _revisar_espacio(carpeta: Path, necesarios: int) -> None:
    try:
        libre = shutil.disk_usage(carpeta).free
    except OSError:
        return
    hace_falta = int(necesarios * 1.6) + 100 * MB   # descomprimido + comprimidos + partes
    if libre < hace_falta:
        raise ErrorQuipux(f"No hay espacio suficiente en el disco: hacen falta unos {_texto_mb(hace_falta)} "
                          f"libres y hay {_texto_mb(libre)}. Libere espacio e intente de nuevo.")


def extraer_zip(archivo: Path, destino: Path, cancelado, avance: Avance) -> None:
    try:
        z = zipfile.ZipFile(archivo)
    except zipfile.BadZipFile:
        raise ErrorQuipux(f"El ZIP está dañado o incompleto (¿se terminó de descargar?): {archivo.name}")
    with z:
        pdfs = [i for i in z.infolist() if not i.is_dir() and i.filename.lower().endswith(".pdf")]
        if any(i.flag_bits & 0x1 for i in pdfs):
            raise ErrorQuipux(f"El ZIP está protegido con contraseña: {archivo.name}. Ábralo con su clave, "
                              "guarde los PDF en una carpeta y elija esa carpeta.")
        _revisar_espacio(destino, sum(i.file_size for i in pdfs))
        total = sum(i.file_size for i in pdfs) or 1
        hecho = 0
        for info in pdfs:
            if cancelado():
                raise Cancelado()
            salida = _destino_seguro(destino, _arreglar_nombre_zip(info))
            salida.parent.mkdir(parents=True, exist_ok=True)
            try:
                with z.open(info) as src, open(salida, "wb") as dst:
                    shutil.copyfileobj(src, dst, 1024 * 1024)
            except (zipfile.BadZipFile, EOFError, OSError, RuntimeError) as e:
                if isinstance(e, OSError) and getattr(e, "errno", None) == 28:
                    raise ErrorQuipux("No hay espacio suficiente en el disco para descomprimir.")
                raise ErrorQuipux(f"El ZIP está dañado: no se pudo sacar {Path(info.filename).name}")
            hecho += info.file_size
            avance("descomprimir", hecho, total, f"Descomprimiendo {salida.name}")


def extraer_7zip(archivo: Path, destino: Path, cancelado, avance: Avance, proceso: list | None = None) -> None:
    avance("descomprimir", 0, 100, f"Abriendo {archivo.name}…")
    entradas, cifrado = _listar_7zip(archivo, cancelado)
    tipo = archivo.suffix.upper().lstrip(".")
    if cifrado:
        raise ErrorQuipux(f"El {tipo} está protegido con contraseña: {archivo.name}. Ábralo con su clave, "
                          "guarde los PDF en una carpeta y elija esa carpeta.")
    pdfs = [e for e in entradas if e[0].lower().endswith(".pdf")]
    if not pdfs:
        raise ErrorQuipux(f"El {tipo} no tiene ningún PDF adentro: {archivo.name}")
    _revisar_espacio(destino, sum(s for _, s in pdfs))
    codigo, out = _ejecutar_7zip(
        ["x", "-y", CLAVE_FALSA, "-sccUTF-8", "-bsp1", "-bso1", "-bse1", f"-o{destino}", str(archivo), "-ir!*.pdf",
         "-ir!*.PDF", "-ir!*.Pdf"],
        cancelado, lambda pct: avance("descomprimir", pct, 100, f"Descomprimiendo {archivo.name} ({pct} %)"),
        proceso)
    if codigo != 0:
        raise ErrorQuipux(_explicar_7zip(out, archivo))


def reunir_pdfs(carpeta: Path) -> list[Documento]:
    docs = []
    for r in sorted(carpeta.rglob("*")):
        if r.is_file() and r.suffix.lower() == ".pdf" and not r.name.startswith("~$"):
            docs.append(Documento(ruta=r, nombre=r.relative_to(carpeta).as_posix(), peso_original=r.stat().st_size))
    return docs


# ======================================================================= ordenar
def ordenar_por_nombre(docs: list[Documento]) -> list[Documento]:
    return sorted(docs, key=lambda d: (clave_natural(Path(d.nombre).name), clave_natural(d.nombre)))


def _clave_txt(t: str) -> str:
    t = _sin_tildes(t.strip().strip('"').strip())
    t = re.sub(r"\.pdf$", "", t)
    return re.sub(r"[\s_]+", " ", t).strip()


def leer_txt(ruta: str | Path) -> list[str]:
    datos = Path(ruta).read_bytes()
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = datos.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    return [l.strip() for l in texto.splitlines() if l.strip() and not l.strip().startswith("#")]


def ordenar_por_txt(docs: list[Documento], lineas: list[str]) -> tuple[list[Documento], list[str], list[str]]:
    """Devuelve (ordenados, lineas_sin_archivo, archivos_que_no_estaban_en_el_txt).
    Cada linea se busca por nombre exacto (sin tildes, mayusculas ni .pdf); si no, por la ruta
    dentro del RAR; si no, quitando una numeracion inicial ("1. ", "01 - "); si no, el unico
    archivo que empieza con ese texto."""
    libres = list(docs)
    ordenados, sin_archivo = [], []

    def buscar(clave: str) -> Documento | None:
        for campo in (lambda d: _clave_txt(Path(d.nombre).name), lambda d: _clave_txt(d.nombre)):
            hallados = [d for d in libres if campo(d) == clave]
            if hallados:
                return hallados[0]
        empiezan = [d for d in libres if _clave_txt(Path(d.nombre).name).startswith(clave)]
        return empiezan[0] if len(empiezan) == 1 and len(clave) >= 6 else None

    for linea in lineas:
        clave = _clave_txt(Path(linea.replace("\\", "/")).name if "/" in linea or "\\" in linea else linea)
        d = buscar(clave) or buscar(_clave_txt(linea))
        if d is None:
            sin_num = re.sub(r"^\d{1,4}\s*[.)\-–]\s*", "", linea)
            if sin_num != linea:
                d = buscar(_clave_txt(sin_num))
        if d is None:
            sin_archivo.append(linea)
            continue
        libres.remove(d)
        ordenados.append(d)
    sobrantes = ordenar_por_nombre(libres)
    return ordenados + sobrantes, sin_archivo, [d.nombre for d in sobrantes]


# ======================================================================= comprimir
def _abrir_pdf(ruta: Path, nombre: str):
    import pymupdf
    try:
        doc = pymupdf.open(str(ruta))
    except Exception:
        raise ErrorQuipux(f"Un PDF está dañado: {nombre}")
    if doc.needs_pass:
        doc.close()
        raise ErrorQuipux(f"El PDF tiene contraseña: {nombre}")
    if doc.page_count == 0:
        doc.close()
        raise ErrorQuipux(f"Un PDF está dañado (no tiene páginas): {nombre}")
    return doc


def comprimir_pdf(origen: Path, destino: Path, nombre: str, color: bool = False, dpi: int = DPI,
                  calidad: int = CALIDAD, cancelado=lambda: False,
                  al_pagina: Callable[[int, int], None] | None = None) -> int:
    """Baja las imagenes a `dpi` (JPEG `calidad`, gris salvo color=True) y guarda en `destino`.
    Si el resultado no es mas liviano, copia el original. Devuelve el numero de paginas."""
    import pymupdf
    from PIL import Image

    doc = _abrir_pdf(origen, nombre)
    try:
        hechos: set[int] = set()
        n = doc.page_count
        for i, pagina in enumerate(doc):
            if cancelado():
                raise Cancelado()
            try:
                infos = pagina.get_image_info(xrefs=True)
            except Exception:
                infos = []
            for inf in infos:
                x = inf.get("xref") or 0
                if not x or x in hechos:
                    continue
                hechos.add(x)
                try:
                    _recomprimir_imagen(doc, x, inf, color, dpi, calidad, pymupdf, Image)
                except Cancelado:
                    raise
                except Exception:
                    pass   # una imagen rara se deja como estaba
            if al_pagina:
                al_pagina(i + 1, n)
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            doc.save(str(destino), garbage=3, deflate=True, use_objstms=1)
        except Exception:
            doc.save(str(destino), garbage=1, deflate=True)
    finally:
        doc.close()
    if destino.stat().st_size >= origen.stat().st_size:
        shutil.copyfile(origen, destino)
    return n


def _recomprimir_imagen(doc, x: int, inf: dict, color: bool, dpi: int, calidad: int, pymupdf, Image) -> None:
    ancho, alto = int(inf.get("width") or 0), int(inf.get("height") or 0)
    if ancho < 64 or alto < 64:
        return
    if doc.xref_get_key(x, "ImageMask")[1] == "true":
        return
    if doc.xref_get_key(x, "SMask")[0] != "null" or doc.xref_get_key(x, "Mask")[0] != "null":
        return   # imagenes con transparencia: se dejan
    bpc = doc.xref_get_key(x, "BitsPerComponent")[1]
    if bpc == "1":
        return   # blanco y negro (fax/JBIG2): ya es liviano
    a, b, c, d, _, _ = inf.get("transform") or (0, 0, 0, 0, 0, 0)
    ancho_pt, alto_pt = math.hypot(a, b), math.hypot(c, d)
    if ancho_pt < 1 or alto_pt < 1:
        return
    dpi_x, dpi_y = ancho * 72 / ancho_pt, alto * 72 / alto_pt
    crudo = len(doc.xref_stream_raw(x) or b"")
    filtro = doc.xref_get_key(x, "Filter")[1]
    pix = pymupdf.Pixmap(doc, x)
    if pix.alpha:
        pix = pymupdf.Pixmap(pix, 0)
    if pix.n >= 4 or (pix.n == 2):
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    a_color = pix.n == 3
    if a_color and not color:
        pix = pymupdf.Pixmap(pymupdf.csGRAY, pix)
    bajar = max(dpi_x, dpi_y) > dpi * UMBRAL
    cambia_color = a_color and not color
    if not bajar and not cambia_color and "DCT" in filtro and crudo < ancho * alto * 0.35:
        return   # ya es un JPEG liviano a 150 ppp
    modo = "L" if pix.n == 1 else "RGB"
    im = Image.frombytes(modo, (pix.width, pix.height), pix.samples)
    nuevo_ancho = max(1, round(ancho * min(1.0, dpi / dpi_x)))
    nuevo_alto = max(1, round(alto * min(1.0, dpi / dpi_y)))
    if (nuevo_ancho, nuevo_alto) != (ancho, alto):
        im = im.resize((nuevo_ancho, nuevo_alto), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=calidad, optimize=True)
    datos = buf.getvalue()
    if len(datos) >= crudo:
        return
    doc.update_stream(x, datos, compress=0)
    for clave in ("DecodeParms", "Decode", "Intent", "Interpolate", "Alternates", "Metadata"):
        doc.xref_set_key(x, clave, "null")
    doc.xref_set_key(x, "Filter", "/DCTDecode")
    doc.xref_set_key(x, "Width", str(im.width))
    doc.xref_set_key(x, "Height", str(im.height))
    doc.xref_set_key(x, "BitsPerComponent", "8")
    doc.xref_set_key(x, "ColorSpace", "/DeviceGray" if im.mode == "L" else "/DeviceRGB")


# ======================================================================= dividir
@dataclass
class Trozo:
    doc: int                    # indice del documento
    desde: int                  # pagina (0..n-1)
    hasta: int                  # inclusive
    peso: int                   # estimado


def armar_trozos(docs: list[Documento], limite: int) -> list[Trozo]:
    """Un trozo por documento entero; el que solo pasa el limite va hoja por hoja."""
    trozos = []
    for k, d in enumerate(docs):
        if d.peso_final <= limite:
            trozos.append(Trozo(k, 0, d.paginas - 1, d.peso_final))
        else:
            por_hoja = d.peso_final // max(d.paginas, 1)
            trozos += [Trozo(k, i, i, por_hoja) for i in range(d.paginas)]
            d.nota = (d.nota + " " if d.nota else "") + \
                f"Pesaba {_texto_mb(d.peso_final)} ya comprimido: se dividió por páginas."
    return trozos


def _juntar(trozos: list[Trozo]) -> list[Trozo]:
    """Hojas seguidas del mismo documento quedan como un solo trozo (págs. 1-40)."""
    juntos: list[Trozo] = []
    for t in trozos:
        u = juntos[-1] if juntos else None
        if u and u.doc == t.doc and u.hasta + 1 == t.desde:
            juntos[-1] = Trozo(u.doc, u.desde, t.hasta, u.peso + t.peso)
        else:
            juntos.append(Trozo(t.doc, t.desde, t.hasta, t.peso))
    return juntos


class _Armador:
    """Arma una parte en memoria y dice cuanto pesa de verdad (con los PDF de origen abiertos una vez)."""

    def __init__(self, docs: list[Documento]):
        self.docs = docs
        self.abiertos: dict[int, object] = {}

    def bytes(self, trozos: list[Trozo]) -> bytes:
        import pymupdf
        with pymupdf.open() as salida:
            indice = []
            for t in _juntar(trozos):
                d = self.docs[t.doc]
                if t.doc not in self.abiertos:
                    self.abiertos[t.doc] = pymupdf.open(str(d.comprimido))
                pag = salida.page_count + 1
                salida.insert_pdf(self.abiertos[t.doc], from_page=t.desde, to_page=t.hasta)
                titulo = Path(d.nombre).stem
                if t.desde > 0 or t.hasta < d.paginas - 1:
                    titulo += f" (págs. {t.desde + 1}-{t.hasta + 1})"
                indice.append([1, titulo, pag])
            try:
                salida.set_toc(indice)   # marcadores: un clic lleva a cada documento
            except Exception:
                pass
            return salida.tobytes(garbage=3, deflate=True, use_objstms=1)

    def cerrar(self):
        for a in self.abiertos.values():
            a.close()
        self.abiertos.clear()


def _mas_que_cabe(armador: _Armador, pendientes: list[Trozo], limite: int, cancelado) -> tuple[int, bytes]:
    """Cuantos trozos seguidos (desde el primero) caben en una parte, midiendo el peso real.
    Empieza por lo estimado y busca el maximo (busqueda binaria): las partes salen llenas."""
    medidas: dict[int, bytes] = {}

    def medir(k: int) -> int:
        if cancelado():
            raise Cancelado()
        if k not in medidas:
            medidas[k] = armador.bytes(pendientes[:k])
        return len(medidas[k])

    n = len(pendientes)

    def cuantos(objetivo: float) -> int:
        """Cuantos trozos seguidos suman (estimado) hasta `objetivo` bytes."""
        acum, k = 0, 0
        for t in pendientes:
            if k and acum + t.peso > objetivo:
                break
            acum += t.peso
            k += 1
        return k

    def estimado(k: int) -> int:
        return sum(t.peso for t in pendientes[:k]) or 1

    k = cuantos(limite * 0.97)
    bien, mal = 0, n + 1           # mayor cantidad que cabe / menor que no cabe
    for _ in range(25):
        peso = medir(k)
        # lo medido corrige lo estimado (las hojas solas suelen pesar distinto que unidas)
        factor = peso / estimado(k)
        if peso <= limite:
            bien = k
        else:
            mal = k
        if mal - bien <= 1 or bien == n:
            break
        siguiente = cuantos(limite * 0.985 / max(factor, 1e-6))
        if siguiente <= bien or siguiente >= mal:
            siguiente = (bien + mal) // 2
        k = siguiente
    if bien == 0:
        return 1, medidas.get(1) or armador.bytes(pendientes[:1])   # una sola hoja que no cabe
    return bien, medidas[bien]


def dividir(docs: list[Documento], limite: int, carpeta: Path, cancelado, avance: Avance) -> tuple[list[dict], list[str]]:
    """Arma las partes en orden, cada una lo mas llena posible (peso real medido) sin cortar
    documentos; un documento que solo pasa el limite se reparte hoja por hoja."""
    pendientes = armar_trozos(docs, limite)
    total = len(pendientes)
    partes: list[dict] = []
    avisos: list[str] = []
    armador = _Armador(docs)
    try:
        while pendientes:
            k, datos = _mas_que_cabe(armador, pendientes, limite, cancelado)
            grupo = pendientes[:k]
            if len(datos) > limite and k == 1:
                t = grupo[0]
                if t.hasta > t.desde:   # documento entero que, unido, pasa el limite: hoja por hoja
                    d = docs[t.doc]
                    por_hoja = t.peso // max(t.hasta - t.desde + 1, 1)
                    pendientes[0:1] = [Trozo(t.doc, i, i, por_hoja) for i in range(t.desde, t.hasta + 1)]
                    d.nota = (d.nota + " " if d.nota else "") + "Se dividió por páginas."
                    continue
                avisos.append(f"La página {t.desde + 1} de «{docs[t.doc].nombre}» sola pesa "
                              f"{_texto_mb(len(datos))}: pasa el límite y va sola en una parte.")
            archivo = carpeta / f"_parte_{len(partes) + 1:03d}.pdf"
            archivo.write_bytes(datos)
            del pendientes[:k]
            partes.append({"archivo": archivo, "trozos": _juntar(grupo), "peso": len(datos)})
            avance("dividir", total - len(pendientes), total, f"Armando la parte {len(partes)}…")
    finally:
        armador.cerrar()
    return partes, avisos


def _descripcion_trozo(docs: list[Documento], t: Trozo) -> str:
    d = docs[t.doc]
    if t.desde > 0 or t.hasta < d.paginas - 1:
        return f"{Path(d.nombre).name} (págs. {t.desde + 1}-{t.hasta + 1} de {d.paginas})"
    return Path(d.nombre).name


def escribir_control(r: dict) -> tuple[Path, Path]:
    from utilidades import excel
    docs: list[Documento] = r["documentos"]
    buenos: list[Documento] = r["buenos"]          # los trozos de las partes apuntan a esta lista
    partes = r["partes"]
    nombre = r["nombre"]
    carpeta: Path = r["carpeta"]
    orig = sum(d.peso_original for d in docs if not d.error)
    final = sum(p["peso"] for p in partes)
    reduccion = round(100 - 100 * final / orig) if orig else 0

    filas_p = []
    for i, p in enumerate(partes, 1):
        ds = [_descripcion_trozo(buenos, t) for t in p["trozos"]]
        paginas = sum(t.hasta - t.desde + 1 for t in p["trozos"])
        orig_p = sum(buenos[t.doc].peso_original * (t.hasta - t.desde + 1) / max(buenos[t.doc].paginas, 1)
                     for t in p["trozos"])
        filas_p.append([i, p["nombre"], len(ds), "\n".join(ds), paginas, mb(p["peso"]), mb(int(orig_p))])
    amarillas_p = {(i, 5) for i, p in enumerate(partes) if p["peso"] > r["limite"]}

    filas_d, amarillas_d = [], set()
    for k, d in enumerate(docs):
        red = round(100 - 100 * d.peso_final / d.peso_original) if d.peso_original and d.peso_final else ""
        filas_d.append([k + 1, d.nombre, d.paginas or "", mb(d.peso_original), mb(d.peso_final) if d.peso_final else "",
                        red, ", ".join(d.partes), d.error or d.nota])
        if d.error:
            amarillas_d |= {(k, 7), (k, 1)}
        elif d.nota:
            amarillas_d.add((k, 7))

    resumen = [
        ["Origen", str(r["entrada"])],
        ["Fecha", dt.datetime.now().strftime("%d/%m/%Y %H:%M")],
        ["Orden", r["orden"]],
        ["Compresión", f"{'a color' if r['color'] else 'escala de grises'}, {r['dpi']} ppp, JPEG calidad {r['calidad']}"],
        ["Límite por parte", f"{str(r['limite_mb']).replace('.', ',')} MB"],
        ["Documentos incluidos", len([d for d in docs if not d.error])],
        ["Páginas", sum(d.paginas for d in docs if not d.error)],
        ["Peso original", f"{_texto_mb(orig)}"],
        ["Peso final (todas las partes)", f"{_texto_mb(final)}"],
        ["Reducción", f"{reduccion} %"],
        ["Partes", len(partes)],
    ]
    avisos = r["avisos"]
    hojas = [
        excel.Hoja("Partes", [("Parte", 7), ("Archivo", 42), ("N.º docs", 9), ("Documentos incluidos", 70),
                              ("Páginas", 9), ("Peso final (MB)", 11), ("Peso original (MB)", 11)],
                   filas_p, amarillas=amarillas_p),
        excel.Hoja("Documentos", [("Orden", 7), ("Documento", 60), ("Páginas", 9), ("Peso original (MB)", 11),
                                  ("Peso comprimido (MB)", 12), ("Reducción %", 10), ("Parte", 10),
                                  ("Observación", 50)], filas_d, amarillas=amarillas_d),
        excel.Hoja("Resumen", [("Dato", 30), ("Valor", 80)], resumen),
    ]
    if avisos:
        hojas.append(excel.Hoja("Avisos", [("Aviso", 120)], [[a] for a in avisos],
                                amarillas={(i, 0) for i in range(len(avisos))}))
    xlsx = excel.guardar(hojas, carpeta / f"{nombre}_CONTROL.xlsx")

    l = [f"CONTROL - {nombre} - Anexos para Quipux", "=" * 60]
    l += [f"{a}: {b}" for a, b in resumen]
    l.append("")
    for f in filas_p:
        l.append(f"PARTE {f[0]} de {len(partes)}: {f[1]}  |  {f[4]} páginas  |  {_texto_mb(int(f[5] * MB))} "
                 f"(original {_texto_mb(int(f[6] * MB))})")
        l += [f"    - {x}" for x in f[3].split("\n")]
        l.append("")
    if avisos:
        l.append("AVISOS")
        l += [f"  ! {a}" for a in avisos]
    txt = carpeta / f"{nombre}_CONTROL.txt"
    txt.write_text("\r\n".join(l) + "\r\n", encoding="utf-8-sig")
    return xlsx, txt


def nombre_indice(nombre: str) -> str:
    return f"{nombre}_INDICE.pdf"


def escribir_indice_pdf(r: dict) -> Path | None:
    """<NOMBRE>_INDICE.pdf junto a las partes: cada documento con enlace a la parte y hoja
    donde quedó (clic y se abre ahí). Nunca hace fallar el proceso."""
    from salida.indice_pdf import Enlace, Fila, Tabla, crearIndicePdf, fechaHoy
    try:
        buenos: list[Documento] = r["buenos"]
        donde: dict[int, list] = {}
        for i, p in enumerate(r["partes"], 1):
            hoja = 0
            for t in p["trozos"]:
                n = t.hasta - t.desde + 1
                d = buenos[t.doc]
                entero = t.desde == 0 and t.hasta == d.paginas - 1
                txt = (f"Parte {i}, hoja {hoja + 1}" if entero or n == 1 and d.paginas == 1 else
                       f"Parte {i}, hojas {hoja + 1}-{hoja + n} (del doc. {t.desde + 1}-{t.hasta + 1})")
                donde.setdefault(t.doc, []).append(Enlace(txt, p["nombre"], hoja))
                hoja += n
        filas = []
        for k, d in enumerate(buenos):
            nombre = Path(d.nombre).stem
            nro, _, resto = nombre.partition(" - ")
            if not resto or not nro.replace("-", "").isdigit():
                nro, resto = str(k + 1), nombre
            filas.append(Fila([nro, resto, str(d.paginas), donde.get(k, [])],
                              resaltar=len(donde.get(k, [])) > 1))
        partes = [Fila([str(i), Enlace(p["nombre"], p["nombre"]),
                        str(sum(t.hasta - t.desde + 1 for t in p["trozos"])),
                        _texto_mb(p["peso"])]) for i, p in enumerate(r["partes"], 1)]
        tablas = [Tabla("Documentos", [("N.º", 7), ("Documento", 52), ("Hojas", 7),
                                       ("Dónde está (clic para abrir)", 34)], filas),
                  Tabla("Partes para subir a Quipux", [("Parte", 7), ("Archivo", 63), ("Hojas", 10),
                                                       ("Peso", 20)], partes)]
        errores = [d for d in r["documentos"] if d.error]
        if errores:
            tablas.append(Tabla("No incluidos (no se pudieron leer)", [("Documento", 50), ("Motivo", 50)],
                                [Fila([Path(d.nombre).name, d.error]) for d in errores]))
        sub = [f"{r['nombre']}",
               f"{len(buenos)} documentos en {len(r['partes'])} partes · generado el {fechaHoy()}"]
        return crearIndicePdf(r["carpeta"] / nombre_indice(r["nombre"]), "ÍNDICE DE ANEXOS PARA QUIPUX",
                              sub, tablas,
                              ayuda="Haga clic en «Parte N, hoja X» y se abre esa parte justo en esa hoja. "
                                    "Este índice debe estar en la misma carpeta que las partes, con sus "
                                    "nombres sin cambiar. Ábralo con Adobe Acrobat Reader (el visor de "
                                    "Edge o Chrome no abre enlaces a otros archivos). En amarillo: "
                                    "documento repartido en varias partes.")
    except Exception:
        return None


# ======================================================================= todo junto
def procesar(op: Opciones, avance: Avance | None = None, cancelado: Callable[[], bool] | None = None,
             proceso_7zip: list | None = None) -> dict:
    """Hace todo. Devuelve un dict con carpeta, partes, documentos, avisos, control."""
    avance = avance or (lambda *a: None)
    cancelado = cancelado or (lambda: False)
    entrada = Path(op.entrada)
    if not entrada.exists():
        raise ErrorQuipux(f"No se encontró: {entrada}")
    if entrada.is_file() and entrada.suffix.lower() not in COMPRIMIDOS:
        raise ErrorQuipux("Elija un archivo .rar, .zip o .7z, o una carpeta con los PDF.")
    nombre = nombre_seguro(op.nombre or (entrada.stem if entrada.is_file() else entrada.name))
    limite = int(op.limite_mb * MB)
    limpiar_temporales_viejos()
    temporal = Path(tempfile.mkdtemp(prefix=PREFIJO_TEMPORAL))
    try:
        # 1. abrir
        if entrada.is_dir():
            base = entrada
        else:
            base = temporal / "descomprimido"
            base.mkdir()
            if entrada.suffix.lower() == ".zip" and not _zip_raro(entrada):
                extraer_zip(entrada, base, cancelado, avance)
            else:
                extraer_7zip(entrada, base, cancelado, avance, proceso_7zip)
        docs = reunir_pdfs(base)
        # el índice con enlaces de la carpeta de entrega no va en las partes: se hace uno nuevo
        from salida.indice_pdf import esIndice
        indices_previos = [d for d in docs if esIndice(d.ruta)]
        docs = [d for d in docs if d not in indices_previos]
        if not docs:
            raise ErrorQuipux(f"No hay ningún PDF en {entrada.name}.")
        if entrada.is_dir():
            _revisar_espacio(temporal, sum(d.peso_original for d in docs) // 2)

        # 2. ordenar
        avisos: list[str] = []
        if op.orden_txt:
            try:
                lineas = leer_txt(op.orden_txt)
            except OSError:
                raise ErrorQuipux(f"No se pudo leer el archivo de orden: {op.orden_txt}")
            if not lineas:
                raise ErrorQuipux("El .txt de orden está vacío: ponga un nombre de archivo por línea.")
            docs, sin_archivo, sobrantes = ordenar_por_txt(docs, lineas)
            orden = f"según {Path(op.orden_txt).name}"
            for s in sin_archivo:
                avisos.append(f"El .txt nombra «{s}» pero no hay ningún PDF con ese nombre.")
            if sobrantes:
                avisos.append(f"{len(sobrantes)} PDF no estaban en el .txt y se pusieron al final, por nombre: "
                              + "; ".join(sobrantes))
        else:
            docs = ordenar_por_nombre(docs)
            orden = "por nombre (fecha AAAA-MM-DD al inicio)"

        # 3. comprimir
        total_pag = 0
        comprimidos = temporal / "comprimidos"
        hechas = 0
        abiertos_bien = []
        for k, d in enumerate(docs):
            if cancelado():
                raise Cancelado()
            try:
                with _abrir_pdf(d.ruta, d.nombre) as pdf:
                    d.paginas = pdf.page_count
                abiertos_bien.append(d)
            except ErrorQuipux as e:
                d.error = str(e)
                avisos.append(f"{e}. NO se incluyó en las partes.")
        total_pag = sum(d.paginas for d in abiertos_bien) or 1
        for k, d in enumerate(docs):
            if d.error:
                continue
            destino = comprimidos / f"{k + 1:04d}.pdf"
            base_hechas = hechas

            def al_pagina(i, n, d=d, base_hechas=base_hechas):
                avance("comprimir", base_hechas + i, total_pag, f"Comprimiendo {Path(d.nombre).name} (pág. {i} de {n})")

            try:
                comprimir_pdf(d.ruta, destino, d.nombre, op.color, op.dpi, op.calidad, cancelado, al_pagina)
            except ErrorQuipux as e:
                d.error = str(e)
                avisos.append(f"{e}. NO se incluyó en las partes.")
                continue
            except Cancelado:
                raise
            except Exception as e:
                d.error = f"Un PDF está dañado: {d.nombre} ({type(e).__name__})"
                avisos.append(f"{d.error}. NO se incluyó en las partes.")
                continue
            d.comprimido = destino
            d.peso_final = destino.stat().st_size
            hechas += d.paginas
        buenos = [d for d in docs if not d.error]
        if not buenos:
            raise ErrorQuipux("Ningún PDF se pudo leer: " + "; ".join(d.error for d in docs))

        # 4. carpeta de salida (nueva, nunca encima de otra)
        padre = Path(op.carpeta_salida) if op.carpeta_salida else (entrada.parent)
        carpeta = ruta_libre(padre / f"{nombre}_QUIPUX")
        try:
            carpeta.mkdir(parents=True)
        except OSError:
            from utilidades.comunes import carpeta_base
            carpeta = ruta_libre(carpeta_base() / "salida" / f"{nombre}_QUIPUX")
            carpeta.mkdir(parents=True)
            avisos.append(f"No se pudo escribir junto al original; el resultado quedó en {carpeta}")

        # 5. unir y dividir
        avance("dividir", 0, 1, "Uniendo y dividiendo en partes…")
        try:
            partes, avisos_div = dividir(buenos, limite, carpeta, cancelado, avance)
        except BaseException:
            shutil.rmtree(carpeta, ignore_errors=True)
            raise
        avisos += avisos_div
        n = len(partes)
        for i, p in enumerate(partes, 1):
            final = carpeta / nombre_parte(nombre, i, n)
            os.replace(p["archivo"], final)
            p["archivo"], p["nombre"] = final, final.name
            for t in p["trozos"]:
                etiqueta = str(i)
                if etiqueta not in buenos[t.doc].partes:
                    buenos[t.doc].partes.append(etiqueta)
            if p["peso"] > limite:
                avisos.append(f"La parte {i} pesa {_texto_mb(p['peso'])} y pasa el límite (tiene una página muy pesada).")
        r = {"carpeta": carpeta, "nombre": nombre, "entrada": entrada, "documentos": docs, "buenos": buenos,
             "partes": partes,
             "avisos": avisos, "orden": orden, "color": op.color, "dpi": op.dpi, "calidad": op.calidad,
             "limite": limite, "limite_mb": op.limite_mb,
             "peso_original": sum(d.peso_original for d in buenos),
             "peso_final": sum(p["peso"] for p in partes),
             "errores": [d.error for d in docs if d.error]}
        avance("dividir", 1, 1, "Armando el índice en PDF con enlaces…")
        r["indice_pdf"] = escribir_indice_pdf(r)
        if indices_previos:
            avisos.append("El índice en PDF de la carpeta de entrega no se metió en las partes: "
                          f"se hizo uno nuevo ({r['indice_pdf'].name if r['indice_pdf'] else 'falló'}) "
                          "que lleva a la parte y hoja de cada documento.")
        r["control_xlsx"], r["control_txt"] = escribir_control(r)
        avance("listo", 1, 1, "Listo")
        return r
    finally:
        shutil.rmtree(temporal, ignore_errors=True)


def _zip_raro(archivo: Path) -> bool:
    """ZIP con compresion que Python no sabe abrir (p. ej. Deflate64 de Windows): se usa 7-Zip."""
    try:
        with zipfile.ZipFile(archivo) as z:
            return any(i.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED, zipfile.ZIP_BZIP2,
                                                zipfile.ZIP_LZMA) for i in z.infolist()) and ruta_7zip() is not None
    except Exception:
        return False
