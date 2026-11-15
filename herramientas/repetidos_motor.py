# -*- coding: utf-8 -*-
"""Motor del programa Quitar Repetidos.

Busca archivos con EXACTAMENTE el mismo contenido (aunque tengan otro nombre)
comparando primero el tamano, luego un trozo y al final el contenido completo
(huella SHA-256). Nunca borra para siempre: mueve a una carpeta de cuarentena
(con registro para devolverlos) o a la Papelera de Windows.
"""
import csv
import datetime
import hashlib
import os
import re
import shutil

CUARENTENA = "_REPETIDOS_cuarentena"
REGISTRO = "registro.csv"
ES_WINDOWS = os.name == "nt"

CARPETAS_SALTAR = {CUARENTENA.lower(), "$recycle.bin", "system volume information",
                   "recycler", "$windows.~bt", "$windows.~ws"}
ARCHIVOS_SALTAR = {"desktop.ini", "thumbs.db", ".ds_store"}
TROZO = 64 * 1024
BLOQUE = 1024 * 1024

MARCAS_COPIA = re.compile(r"(\s-\s*copia|\bcopia\b|\bcopy\b|\(\d{1,2}\)\s*$)", re.I)


class Archivo:
    __slots__ = ("ruta", "tam", "mtime", "base", "nbase")

    def __init__(self, ruta, tam, mtime, base, nbase):
        self.ruta = ruta
        self.tam = tam
        self.mtime = mtime
        self.base = base      # carpeta elegida donde se encontro
        self.nbase = nbase    # posicion de esa carpeta en la lista

    @property
    def clave_no_son(self):
        return "%s|%d" % (os.path.normcase(self.ruta), self.tam)

    @property
    def nombre(self):
        return os.path.basename(self.ruta)

    @property
    def carpeta(self):
        return os.path.dirname(self.ruta)

    def fecha(self):
        try:
            return datetime.datetime.fromtimestamp(self.mtime).strftime("%Y-%m-%d %H:%M")
        except (OverflowError, OSError, ValueError):
            return ""

    def parece_copia(self):
        return bool(MARCAS_COPIA.search(os.path.splitext(self.nombre)[0]))


class Grupo:
    def __init__(self, huella, archivos, tipo="identico", porque="Identicos byte a byte"):
        self.huella = huella
        self.archivos = archivos
        self.tam = archivos[0].tam
        self.conservar = 0
        self.tipo = tipo              # "identico" o "texto"
        self.porque = porque
        # los grupos por texto no se tocan hasta que el usuario confirme
        self.por_confirmar = tipo == "texto"
        self.ignorar = self.por_confirmar

    def ahorro(self):
        return sum(a.tam for i, a in enumerate(self.archivos) if i != self.conservar)

    def sobrantes(self):
        if self.ignorar:
            return []
        return [a for i, a in enumerate(self.archivos) if i != self.conservar]


REGLAS = [
    ("Automatico (sin 'copia' en el nombre, 1a carpeta)", "auto"),
    ("El mas antiguo", "antiguo"),
    ("El mas nuevo", "nuevo"),
    ("El de nombre/ruta mas corta", "corta"),
]


def elegir_conservar(grupo, regla="auto"):
    a = grupo.archivos
    if regla == "antiguo":
        clave = lambda i: (a[i].mtime, len(a[i].ruta))
    elif regla == "nuevo":
        clave = lambda i: (-a[i].mtime, len(a[i].ruta))
    elif regla == "corta":
        clave = lambda i: (len(a[i].ruta), a[i].mtime)
    else:
        clave = lambda i: (a[i].parece_copia(), a[i].nbase, a[i].mtime, len(a[i].ruta), a[i].ruta.lower())
    grupo.conservar = min(range(len(a)), key=clave)


def tam_legible(n):
    for unidad in ("bytes", "KB", "MB", "GB"):
        if n < 1024 or unidad == "GB":
            if unidad == "bytes":
                return "%d bytes" % n
            return ("%.1f %s" % (n, unidad)).replace(".", ",")
        n /= 1024.0


def _huella(ruta, solo_trozo=False, cancelar=None, avance=None):
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        if solo_trozo:
            h.update(f.read(TROZO))
            try:
                f.seek(-TROZO, 2)
                h.update(f.read(TROZO))
            except OSError:
                pass
            return h.hexdigest()
        while True:
            if cancelar and cancelar():
                raise Cancelado()
            b = f.read(BLOQUE)
            if not b:
                break
            h.update(b)
            if avance:
                avance(len(b))
    return h.hexdigest()


class Cancelado(Exception):
    pass


def recorrer(carpetas, min_bytes=1, extensiones=None, aviso=None, cancelar=None, errores=None):
    """Devuelve la lista de Archivo de todas las carpetas (con subcarpetas)."""
    vistos = set()
    lista = []
    for nb, base in enumerate(carpetas):
        base = os.path.abspath(base)

        def error_walk(e):
            if errores is not None:
                errores.append("%s: %s" % (getattr(e, "filename", ""), e.strerror or e))

        for raiz, dirs, archivos in os.walk(base, onerror=error_walk):
            if cancelar and cancelar():
                raise Cancelado()
            dirs[:] = [d for d in dirs if d.lower() not in CARPETAS_SALTAR]
            for nom in archivos:
                low = nom.lower()
                if low in ARCHIVOS_SALTAR or nom.startswith("~$"):
                    continue
                if extensiones and os.path.splitext(low)[1].lstrip(".") not in extensiones:
                    continue
                ruta = os.path.join(raiz, nom)
                clave = os.path.normcase(ruta)
                if clave in vistos:
                    continue
                vistos.add(clave)
                try:
                    st = os.stat(ruta)
                except OSError as e:
                    if errores is not None:
                        errores.append("%s: %s" % (ruta, e))
                    continue
                if st.st_size < max(min_bytes, 1):
                    continue
                lista.append(Archivo(ruta, st.st_size, st.st_mtime, base, nb))
            if aviso and len(lista) % 200 == 0:
                aviso("Revisando carpetas... %d archivos" % len(lista), None)
    return lista


def buscar_repetidos(carpetas, min_bytes=1, extensiones=None, regla="auto", aviso=None, cancelar=None,
                     leer_texto=False, cache=None, no_son=(), info=None):
    """aviso(texto, fraccion 0..1 o None). Devuelve (grupos, total_archivos, errores).
    leer_texto: ademas compara lo que dicen los PDF/Word (necesita cache = contenido.Cache).
    info: dict donde se anotan datos extra (sin_texto, leidos)."""
    errores = []
    todos = recorrer(carpetas, min_bytes, extensiones, aviso, cancelar, errores)
    por_tam = {}
    for a in todos:
        por_tam.setdefault(a.tam, []).append(a)
    candidatos = [g for g in por_tam.values() if len(g) > 1]

    # 1) trozo del principio y del final
    n_cand = sum(len(g) for g in candidatos)
    hecho = 0
    segunda = []
    for g in candidatos:
        por_trozo = {}
        for a in g:
            if cancelar and cancelar():
                raise Cancelado()
            hecho += 1
            if hecho % 50 == 0 and aviso:
                aviso("Comparando posibles repetidos... %d de %d" % (hecho, n_cand), 0.2 * hecho / max(n_cand, 1))
            try:
                por_trozo.setdefault(_huella(a.ruta, True), []).append(a)
            except OSError as e:
                errores.append("%s: %s" % (a.ruta, e))
        segunda.extend(x for x in por_trozo.values() if len(x) > 1)

    # 2) contenido completo (solo si hace falta: si el archivo es pequeno el trozo ya es todo)
    total_bytes = sum(a.tam for g in segunda for a in g if a.tam > 2 * TROZO) or 1
    leidos = [0]

    def avance(n):
        leidos[0] += n
        if aviso and leidos[0] % (16 * BLOQUE) < BLOQUE:
            aviso("Comparando contenido completo... %s de %s" % (tam_legible(leidos[0]), tam_legible(total_bytes)),
                  0.2 + 0.8 * leidos[0] / total_bytes)

    grupos = []
    for g in segunda:
        if g[0].tam <= 2 * TROZO:
            subgrupos = {"": g}
        else:
            subgrupos = {}
            for a in g:
                try:
                    subgrupos.setdefault(_huella(a.ruta, False, cancelar, avance), []).append(a)
                except OSError as e:
                    errores.append("%s: %s" % (a.ruta, e))
        for h, arch in subgrupos.items():
            if len(arch) > 1:
                if not h:
                    try:
                        h = _huella(arch[0].ruta)
                    except OSError:
                        h = "?"
                arch.sort(key=lambda x: (x.nbase, x.ruta.lower()))
                gr = Grupo(h, arch)
                elegir_conservar(gr, regla)
                grupos.append(gr)
    if leer_texto:
        grupos += _grupos_por_texto(todos, grupos, regla, aviso, cancelar, cache, no_son, info, errores)
    grupos.sort(key=lambda gr: (gr.tipo != "identico", -gr.tam * (len(gr.archivos) - 1), gr.archivos[0].ruta.lower()))
    if aviso:
        aviso("Listo", 1.0)
    return grupos, len(todos), errores


def _grupos_por_texto(todos, grupos, regla, aviso, cancelar, cache, no_son, info, errores):
    from herramientas import repetidos_contenido as contenido
    # de cada grupo identico basta uno; el resto de archivos PDF/Word entra tal cual
    en_grupo = set()
    lista = []
    for g in grupos:
        en_grupo.update(id(a) for a in g.archivos)
        lista.append(g.archivos[g.conservar])
    lista += [a for a in todos if id(a) not in en_grupo]
    lista = [a for a in lista if os.path.splitext(a.ruta)[1].lower() in contenido.EXT_LEIBLES]
    fichas = []
    sin_texto = 0
    for k, a in enumerate(lista, 1):
        if cancelar and cancelar():
            raise Cancelado()
        if aviso and (k % 5 == 0 or k == len(lista)):
            aviso("Leyendo lo que dicen los PDF y Word... %d de %d" % (k, len(lista)), k / max(len(lista), 1))
        try:
            f = contenido.Ficha(a, cache.leer(a))
        except Exception as e:
            errores.append("%s: %s" % (a.ruta, e))
            continue
        if cache.cambios >= 50:
            cache.guardar()
        if f.sirve:
            fichas.append(f)
        else:
            sin_texto += 1
    cache.guardar()
    if info is not None:
        info["leidos"] = len(lista)
        info["sin_texto"] = sin_texto
    if aviso:
        aviso("Comparando textos...", None)
    salida = []
    for fs, porque in contenido.agrupar(fichas, no_son, cancelar=cancelar):
        arch = sorted((f.a for f in fs), key=lambda x: (x.nbase, x.ruta.lower()))
        g = Grupo("", arch, "texto", porque)
        g.tam = max(a.tam for a in arch)
        elegir_conservar(g, regla)
        salida.append(g)
    return salida


# ---------------------------------------------------------------- acciones

def _sigue_igual(a):
    try:
        st = os.stat(a.ruta)
    except OSError:
        return False
    return st.st_size == a.tam and abs(st.st_mtime - a.mtime) < 2


def _destino_libre(ruta):
    if not os.path.exists(ruta):
        return ruta
    raiz, ext = os.path.splitext(ruta)
    i = 2
    while os.path.exists("%s (%d)%s" % (raiz, i, ext)):
        i += 1
    return "%s (%d)%s" % (raiz, i, ext)


def nombre_sesion():
    return datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")


def mover_a_cuarentena(pares, sesion=None, aviso=None):
    """pares: lista de (archivo_a_quitar, archivo_que_se_conserva).
    Devuelve (movidos, fallidos[(ruta, motivo)], carpetas_de_sesion)."""
    sesion = sesion or nombre_sesion()
    movidos, fallidos, sesiones = [], [], {}
    for k, (a, queda) in enumerate(pares, 1):
        if aviso:
            aviso("Moviendo a cuarentena %d de %d" % (k, len(pares)), k / max(len(pares), 1))
        if not os.path.exists(queda.ruta):
            fallidos.append((a.ruta, "no se encontro el archivo que se conserva; no se toco"))
            continue
        if not _sigue_igual(a):
            fallidos.append((a.ruta, "el archivo cambio o ya no esta desde la busqueda; no se toco"))
            continue
        raiz_sesion = os.path.join(a.base, CUARENTENA, sesion)
        rel = os.path.relpath(a.ruta, a.base)
        destino = _destino_libre(os.path.join(raiz_sesion, rel))
        try:
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.move(a.ruta, destino)
        except (OSError, shutil.Error) as e:
            fallidos.append((a.ruta, str(e)))
            continue
        nuevo = not os.path.exists(os.path.join(raiz_sesion, REGISTRO))
        try:
            with open(os.path.join(raiz_sesion, REGISTRO), "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                if nuevo:
                    w.writerow(["ruta_original", "en_cuarentena", "tamano_bytes", "se_conservo_igual_en"])
                w.writerow([a.ruta, destino, a.tam, queda.ruta])
        except OSError:
            pass
        sesiones[raiz_sesion] = True
        movidos.append(a)
    return movidos, fallidos, list(sesiones)


def leer_registro(raiz_sesion):
    filas = []
    with open(os.path.join(raiz_sesion, REGISTRO), newline="", encoding="utf-8-sig") as f:
        for i, fila in enumerate(csv.reader(f, delimiter=";")):
            if i == 0 or len(fila) < 2:
                continue
            filas.append(fila)
    return filas


def restaurar_sesion(raiz_sesion):
    """Devuelve cada archivo a su lugar. (devueltos, fallidos)."""
    devueltos, fallidos = 0, []
    for fila in leer_registro(raiz_sesion):
        original, en_cuar = fila[0], fila[1]
        if not os.path.exists(en_cuar):
            continue
        destino = original if not os.path.exists(original) else _destino_libre(original)
        try:
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.move(en_cuar, destino)
            devueltos += 1
        except (OSError, shutil.Error) as e:
            fallidos.append((en_cuar, str(e)))
    return devueltos, fallidos


def contar_sesion(raiz_sesion):
    n = b = 0
    for raiz, _d, archivos in os.walk(raiz_sesion):
        for nom in archivos:
            if nom == REGISTRO and raiz == raiz_sesion:
                continue
            n += 1
            try:
                b += os.path.getsize(os.path.join(raiz, nom))
            except OSError:
                pass
    return n, b


def borrar_sesion_definitivo(raiz_sesion):
    shutil.rmtree(raiz_sesion)
    padre = os.path.dirname(raiz_sesion)
    try:
        if os.path.basename(padre) == CUARENTENA and not os.listdir(padre):
            os.rmdir(padre)
    except OSError:
        pass


# ---------------------------------------------------------------- papelera (Windows)

def tiene_papelera(ruta):
    """Solo discos fijos tienen Papelera. En flash o red Windows borraria para siempre."""
    if not ES_WINDOWS:
        return False
    import ctypes
    unidad = os.path.splitdrive(os.path.abspath(ruta))[0]
    if not unidad or unidad.startswith("\\\\"):
        return False
    tipo = ctypes.windll.kernel32.GetDriveTypeW(unidad + "\\")
    return tipo == 3  # DRIVE_FIXED


def a_papelera(ruta):
    """Manda un archivo a la Papelera. Lanza OSError si no se pudo."""
    import ctypes
    from ctypes import wintypes

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT),
                    ("pFrom", wintypes.LPCWSTR), ("pTo", wintypes.LPCWSTR),
                    ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR)]

    FO_DELETE = 3
    FOF_SILENT, FOF_NOCONFIRMATION, FOF_ALLOWUNDO = 0x4, 0x10, 0x40
    FOF_NOERRORUI, FOF_WANTNUKEWARNING = 0x400, 0x4000
    op = SHFILEOPSTRUCTW()
    op.wFunc = FO_DELETE
    op.pFrom = os.path.abspath(ruta) + "\0"
    op.pTo = None
    # WANTNUKEWARNING: si Windows no pudiera ponerlo en la Papelera, PREGUNTA antes de borrar.
    op.fFlags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI | FOF_WANTNUKEWARNING
    r = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if r != 0 or op.fAnyOperationsAborted:
        raise OSError("Windows no lo pudo mandar a la Papelera (codigo %s)" % r)
    if os.path.exists(ruta):
        raise OSError("sigue en su lugar")


def mandar_a_papelera(pares, aviso=None):
    """Como mover_a_cuarentena pero a la Papelera. Los que estan en flash/red se saltan."""
    movidos, fallidos = [], []
    for k, (a, queda) in enumerate(pares, 1):
        if aviso:
            aviso("Mandando a la Papelera %d de %d" % (k, len(pares)), k / max(len(pares), 1))
        if not os.path.exists(queda.ruta):
            fallidos.append((a.ruta, "no se encontro el archivo que se conserva; no se toco"))
            continue
        if not _sigue_igual(a):
            fallidos.append((a.ruta, "el archivo cambio o ya no esta desde la busqueda; no se toco"))
            continue
        try:
            a_papelera(a.ruta)
            movidos.append(a)
        except OSError as e:
            fallidos.append((a.ruta, str(e)))
    return movidos, fallidos
