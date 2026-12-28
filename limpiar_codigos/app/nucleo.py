"""Lógica sin ventana: buscar en Escritorio y Descargas lo que es código de David, decir si ya está en GitHub,
y borrarlo; lo que Windows no deja borrar se traslada a Documentos\\Limpiar mis codigos\\No se pudo borrar.

Qué reconoce (nunca por el nombre solo, salvo programas y comprimidos que no se pueden abrir):
  repositorio   carpeta con .git que apunta a su GitHub (o sin dirección)
  copia         carpeta o .zip con archivos iguales a los de sus repositorios
  suelto        un archivo igual, o parecido, a uno suyo
  programa      sus programas ya armados (Archivador, MatrizPP, DAVHID...)
  duda          código que no está en ninguno de sus repositorios: se muestra, nunca se marca solo
Solo se marca solo lo que está ENTERO en GitHub. Un Excel, Word o PDF de trabajo nunca se propone; si está
dentro de una carpeta que se va a borrar, antes se guarda una copia aparte.
"""
from __future__ import annotations

import datetime as dt
import errno
import os
import re
import shutil
import stat
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from .huellas import Huellas, texto_de

DUENO = "david-francisco-orquera"
EXT_CODIGO = {".py", ".pyw", ".js", ".mjs", ".cjs", ".ts", ".tsx", ".jsx", ".html", ".htm", ".css", ".rs", ".dart",
              ".ps1", ".bat", ".cmd", ".sh", ".sql", ".yml", ".yaml", ".toml", ".ipynb", ".kt", ".java", ".php",
              ".c", ".cpp", ".h", ".vbs", ".gs", ".svg"}
EXT_FUENTE = {".py", ".pyw", ".js", ".mjs", ".ts", ".tsx", ".jsx", ".rs", ".dart", ".ps1", ".bat", ".ipynb", ".sql",
              ".kt", ".java", ".php", ".c", ".cpp", ".vbs"}   # código seguro, para avisar aunque no se reconozca
EXT_TEXTO = {".txt", ".md", ".json", ".xml", ".cfg", ".ini", ".lock", ".example"}
EXT_TRABAJO = {".xlsx", ".xlsm", ".xls", ".csv", ".docx", ".doc", ".pdf", ".pptx", ".ppt", ".odt", ".ods", ".jpg",
               ".jpeg", ".png", ".heic", ".mp4", ".mp3", ".dwg", ".dxf", ".ifc", ".dav", ".sqlite", ".db", ".msg",
               ".eml", ".kml", ".kmz", ".shp", ".s2k", ".edb", ".sdb"}
EXT_COMPRIMIDO = {".rar", ".7z", ".tar", ".gz", ".tgz"}
TRIVIALES = {"desktop.ini", "thumbs.db", ".ds_store"}
# se vuelven a crear solas: no cuentan como trabajo sin subir
REGENERABLES = {"node_modules", "__pycache__", ".venv", "venv", "site-packages", ".dart_tool", ".pytest_cache",
                ".mypy_cache", ".ruff_cache", ".gradle", ".idea", ".git"}
ARMADAS = {"build", "dist", "target", "build_usb", "dist_usb"}  # dentro de un repositorio
NO_SON_DATOS = {"version.txt", "leeme.txt", "actualizacion.json"}
INTERNAS = {"_internal", "tesseract_portable", "python", "lib", "logs", "__pycache__", "diagnostico"}

EXES = {n.lower(): t for n, t in {
    "Archivador.exe": "Archivador", "ArchivadorCuadro.exe": "Archivador por cuadro", "MatrizPP.exe": "MatrizPP",
    "RegistroPersonas.exe": "Registro de personas", "GeneradorConvenios.exe": "Generador de convenios",
    "GeneradorInvitaciones.exe": "Generador de invitaciones", "BaseConvenios.exe": "Base de convenios",
    "EnvioWhatsApp.exe": "Envío WhatsApp", "LimpiarVersiones.exe": "Limpiar versiones viejas",
    "BuscadorArbitraje.exe": "Buscador de arbitraje", "BuscadorQuipux.exe": "Buscador de Quipux",
    "BuscadorSitios.exe": "Buscador de sitios", "AsistenteActores.exe": "Asistente de actores",
    "AnalizarVideos.exe": "Analizar videos", "ExploradorSitios.exe": "Explorador de sitios",
    "MatrizOrdenanzas.exe": "Matriz de ordenanzas", "MonitorArbitraje.exe": "Monitor de arbitraje",
    "LimpiarCodigos.exe": "Limpiar mis codigos", "DAVHID.exe": "DAVHID", "davhid-app.exe": "DAVHID"}.items()}
BATS = {"abrir buscador.bat": "Buscador de índice", "abrir quitar repetidos.bat": "Quitar repetidos",
        "iniciar_archivo.bat": "Archivador Quipux", "analizar_videos.bat": "Analizar videos"}
_NOMBRE_SUYO = re.compile(
    r"davhid|archivador[_ -]?(digital|cuadro|quipux)|^archivador|matriz[_ -]?pp|registro[_ -]?personas|"
    r"generador[_ -]?(convenios|invitaciones)|base[_ -]?convenios|envio[_ -]?whatsapp|limpiar[_ -]?(versiones|codigos)|"
    r"buscador[_ -]?(arbitraje|quipux|sitios|indice)|asistente[_ -]?actores|analizar[_ -]?videos|"
    r"explorador[_ -]?sitios|matriz[_ -]?ordenanzas|quitar[_ -]?repetidos", re.I)
_MARCA = re.compile(r"david-francisco-orquera|from piezas(\.\w+)? import|import piezas\b", re.I)

SEGURO, REVISAR, PROGRAMA, DUDA = "Ya está en GitHub", "Revísalo", "Programa tuyo", "No sé si es tuyo"
TOPE_TEXTO, TOPE_HUELLA, TOPE_ZIP = 20_000_000, 150_000_000, 1_500_000_000
ES_WINDOWS = os.name == "nt"


@dataclass
class Hallazgo:
    ruta: str
    raiz: str                  # Escritorio o Descargas
    que: str                   # "Repositorio", "Copia de tu código", "Archivo suelto"...
    estado: str
    porque: str
    marcar: bool = False
    carpeta: bool = False
    tam: int = 0
    documentos: list[str] = field(default_factory=list)   # de trabajo, adentro: se guardan aparte antes
    firma: tuple = ()          # para no borrar algo que cambió después de revisar
    exe: str = ""

    @property
    def nombre(self) -> str:
        return os.path.basename(self.ruta)


@dataclass
class Nodo:
    """Lo que hay en una carpeta corriente."""
    ruta: str
    hijos: list["Nodo"] = field(default_factory=list)
    sueltos: list[Hallazgo] = field(default_factory=list)  # archivos suyos directos
    aparte: list[Hallazgo] = field(default_factory=list)   # repositorios, programas y zips de adentro
    iguales: int = 0           # archivos suyos iguales a GitHub (con los hijos)
    cambiados: int = 0
    en_github: int = 0
    otros: list[str] = field(default_factory=list)         # sin mirar todavía
    ajenos: list[str] = field(default_factory=list)        # no están en GitHub
    tam: int = 0
    intocable: bool = False    # adentro está este mismo programa, o algo que no se pudo leer


# ------------------------------------------------------------------ ayudas

def tam_legible(n: int) -> str:
    for u in ("bytes", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "bytes" else f"{n:.1f} {u}"
        n /= 1024
    return str(n)


def largo(ruta: str) -> str:
    r"""Rutas de más de 260 letras en Windows (\\?\)."""
    ruta = os.path.abspath(ruta)
    if not ES_WINDOWS or ruta.startswith("\\\\?\\"):
        return ruta
    return "\\\\?\\UNC\\" + ruta[2:] if ruta.startswith("\\\\") else "\\\\?\\" + ruta


def _clave(ruta: str) -> str:
    return os.path.normcase(os.path.abspath(ruta))


def dentro(ruta: str, carpeta: str) -> bool:
    a, b = _clave(ruta), _clave(carpeta)
    return a == b or a.startswith(b.rstrip(os.sep) + os.sep)


def _es_enlace(e: os.DirEntry) -> bool:
    return e.is_symlink() or (hasattr(e, "is_junction") and e.is_junction())


def _solo_en_la_nube(ruta: str) -> bool:
    """Archivo de OneDrive que no está bajado (leerlo lo bajaría)."""
    try:
        return bool(getattr(os.stat(largo(ruta)), "st_file_attributes", 0) & 0x441000)
    except OSError:
        return False


def _leer(ruta: str, tope: int) -> bytes | None:
    try:
        if os.path.getsize(largo(ruta)) > tope or _solo_en_la_nube(ruta):
            return None
        with open(largo(ruta), "rb") as f:
            return f.read()
    except OSError:
        return None


def _ext(nombre: str) -> str:
    return os.path.splitext(nombre)[1].lower()


def _lista(nombres: list[str], n: int = 3) -> str:
    return ", ".join(nombres[:n]) + (f" y {len(nombres) - n} más" if len(nombres) > n else "")


def archivos_de(carpeta: str):
    """(ruta, tamaño, fecha) de todos los archivos, sin seguir accesos a otras carpetas."""
    pila = [carpeta]
    while pila:
        d = pila.pop()
        try:
            entradas = list(os.scandir(largo(d)))
        except OSError:
            yield d, -1, 0.0
            continue
        for e in entradas:
            ruta = os.path.join(d, e.name)
            try:
                if _es_enlace(e):
                    yield ruta, 0, 0.0
                elif e.is_dir(follow_symlinks=False):
                    pila.append(ruta)
                else:
                    s = e.stat(follow_symlinks=False)
                    yield ruta, s.st_size, s.st_mtime
            except OSError:
                yield ruta, -1, 0.0


def firma(ruta: str) -> tuple:
    if os.path.isdir(largo(ruta)):
        n = t = 0
        m = 0.0
        for _r, tam, fecha in archivos_de(ruta):
            n, t, m = n + 1, t + tam, max(m, fecha)
        return n, t, m
    s = os.stat(largo(ruta))
    return 1, s.st_size, s.st_mtime


def carpetas_a_revisar() -> list[tuple[str, str]]:
    """[('Escritorio', ruta), ('Descargas', ruta)], también si están en OneDrive o en otro disco."""
    from PySide6.QtCore import QStandardPaths as Q
    salida, vistas = [], set()
    for nombre, sitio in (("Escritorio", Q.StandardLocation.DesktopLocation),
                          ("Descargas", Q.StandardLocation.DownloadLocation)):
        r = Q.writableLocation(sitio)
        if r and os.path.isdir(r) and _clave(r) != _clave(str(Path.home())) and _clave(r) not in vistas:
            vistas.add(_clave(r))
            salida.append((nombre, os.path.abspath(r)))
    return salida


# ------------------------------------------------------------------ un archivo

def _texto_docx(datos_o_ruta) -> str:
    try:
        with zipfile.ZipFile(datos_o_ruta) as z:
            x = z.read("word/document.xml").decode("utf-8", "replace")
    except (OSError, KeyError, zipfile.BadZipFile, RuntimeError, ValueError):
        return ""
    import html
    x = re.sub(r"</w:p>|<w:br/>", "\n", x)
    return html.unescape(re.sub(r"<[^>]+>", "", x))


def mirar_contenido(h: Huellas, nombre: str, datos: bytes) -> tuple[str, str]:
    """('igual' | 'github' | 'cambiado' | '', explicación)."""
    if h.es_codigo(datos):
        return "igual", "Es igual a un archivo de tus repositorios."
    if h.en_github(datos):
        return "github", ""
    ext = _ext(nombre)
    if ext in EXT_CODIGO or ext in (".txt", ".md"):
        texto = texto_de(datos)
        n, total = h.parecido(texto)
        if n >= 5 and n / total >= 0.3:
            return "cambiado", (f"El {100 * n // total} % es código tuyo, pero esta versión no está en GitHub.")
        if ext in EXT_CODIGO and _MARCA.search(texto):
            return "cambiado", "Nombra a tus repositorios, pero no está en GitHub."
    return "", ""


def _programa_en(nombres: set[str]) -> tuple[str, str]:
    for n in nombres:
        if n.lower() in EXES:
            return EXES[n.lower()], n
    for n in nombres:
        if n.lower() in BATS:
            return BATS[n.lower()], ""
    return "", ""


def mirar_zip(h: Huellas, ruta: str, raiz: str) -> Hallazgo | None:
    nombre = os.path.basename(ruta)
    tam = os.path.getsize(largo(ruta))
    if _solo_en_la_nube(ruta):
        return _por_nombre(ruta, raiz, "Está solo en la nube y no se pudo mirar adentro.")
    iguales, cambiados, codigo, ajenos, docs, leido = 0, 0, 0, [], [], 0
    programa = ""
    try:
        with zipfile.ZipFile(largo(ruta)) as z:
            infos = [i for i in z.infolist() if not i.is_dir()]
            cerca = {i.filename.replace("\\", "/").rsplit("/", 1)[-1] for i in infos
                     if i.filename.replace("\\", "/").count("/") <= 1}
            programa, _ = _programa_en(cerca)
            comentario = z.comment.decode("ascii", "ignore")
            de_github = bool(re.fullmatch(r"[0-9a-f]{40}", comentario)) and h.commit_subido(comentario)
            for i in infos:
                n = i.filename.replace("\\", "/")
                corto, ext = n.rsplit("/", 1)[-1], _ext(n)
                if programa:
                    if ext in EXT_TRABAJO and not set(n.lower().split("/")[:-1]) & INTERNAS:
                        docs.append(n)
                    continue
                if corto.lower() in TRIVIALES or not i.file_size or set(n.lower().split("/")[:-1]) & REGENERABLES:
                    continue
                if ext in EXT_CODIGO:
                    codigo += 1
                if ext not in EXT_CODIGO | EXT_TEXTO and not iguales and not de_github and ext != "":
                    ajenos.append(n)       # todavía no hay nada suyo: no se gasta tiempo en leerlo
                    continue
                leido += i.file_size
                if i.file_size > TOPE_HUELLA or leido > TOPE_ZIP:
                    ajenos.append(n)
                    continue
                que, _ = mirar_contenido(h, corto, z.read(i))
                iguales += que == "igual"
                cambiados += que == "cambiado"
                if que in ("", "cambiado"):
                    ajenos.append(n)
            if ajenos and iguales:          # segunda vuelta para lo que se saltó antes de encontrar algo suyo
                quedan = []
                for n in ajenos:
                    i = z.getinfo(n) if n in z.NameToInfo else None
                    if (i and _ext(n) not in EXT_CODIGO | EXT_TEXTO and i.file_size < TOPE_HUELLA
                            and h.en_github(z.read(i))):
                        continue
                    quedan.append(n)
                ajenos = quedan
    except (OSError, zipfile.BadZipFile, RuntimeError, NotImplementedError, ValueError, EOFError, zipfile.zlib.error):
        return _por_nombre(ruta, raiz, "No se pudo mirar adentro (dañado o con clave).")
    if programa:
        if docs:
            return Hallazgo(ruta, raiz, f"Programa en .zip: {programa}", REVISAR,
                            f"Tiene documentos adentro: {_lista(docs)}.", tam=tam, documentos=docs)
        return Hallazgo(ruta, raiz, f"Programa en .zip: {programa}", PROGRAMA,
                        "Márcalo solo si ya no lo usas.", tam=tam)
    suyos = iguales + cambiados
    if not suyos or (suyos < 3 and suyos < codigo / 2):
        return None
    if not ajenos:
        return Hallazgo(ruta, raiz, "Copia de tu código en .zip", SEGURO,
                        "Todo lo que tiene adentro está en GitHub.", True, tam=tam)
    docs = [n for n in ajenos if _ext(n) in EXT_TRABAJO]
    return Hallazgo(ruta, raiz, "Copia de tu código en .zip", REVISAR,
                    f"Tiene {len(ajenos)} archivo(s) que no están en GitHub: {_lista(ajenos)}.", tam=tam,
                    documentos=docs)


def _por_nombre(ruta: str, raiz: str, motivo: str) -> Hallazgo | None:
    if not _NOMBRE_SUYO.search(os.path.basename(ruta)):
        return None
    return Hallazgo(ruta, raiz, "Se llama como algo tuyo", REVISAR, motivo, tam=os.path.getsize(largo(ruta)))


def _acceso_directo(ruta: str, raiz: str) -> Hallazgo | None:
    datos = (_leer(ruta, 1_000_000) or b"").lower()
    for exe, nombre in EXES.items():
        for x in (b"\\" + exe.encode(), ("\\" + exe).encode("utf-16-le")):
            if x in datos:
                return Hallazgo(ruta, raiz, f"Acceso directo: {nombre}", PROGRAMA,
                                "Abre un programa tuyo. Márcalo si también vas a borrar el programa.")
    return None


# ------------------------------------------------------------------ repositorios

def _refs(gitdir: str) -> dict[str, str]:
    refs: dict[str, str] = {}
    try:
        for ln in Path(largo(os.path.join(gitdir, "packed-refs"))).read_text("utf-8", "replace").splitlines():
            m = re.match(r"([0-9a-f]{40}) (refs/\S+)$", ln)
            if m:
                refs[m[2]] = m[1]
    except OSError:
        pass
    base = os.path.join(gitdir, "refs")
    for ruta, _t, _f in archivos_de(base) if os.path.isdir(largo(base)) else []:
        sha = (_leer(ruta, 1000) or b"").decode("ascii", "ignore").strip()
        if re.fullmatch(r"[0-9a-f]{40}", sha):
            refs[os.path.relpath(ruta, gitdir).replace(os.sep, "/")] = sha
    try:
        cabeza = Path(largo(os.path.join(gitdir, "HEAD"))).read_text("ascii", "ignore").strip()
        if re.fullmatch(r"[0-9a-f]{40}", cabeza):
            refs["HEAD"] = cabeza
    except OSError:
        pass
    return refs


def _direcciones(gitdir: str) -> list[str]:
    try:
        texto = Path(largo(os.path.join(gitdir, "config"))).read_text("utf-8", "replace")
    except OSError:
        return []
    return re.findall(r"^\s*url\s*=\s*(\S+)", texto, re.M)


def _sin_subir(h: Huellas, carpeta: str) -> tuple[list[str], list[str], int, int]:
    """(archivos que no están en GitHub, los que son documentos, iguales, tamaño)."""
    faltan, docs, iguales, tam = [], [], 0, 0
    for ruta, t, _f in archivos_de(carpeta):
        rel = os.path.relpath(ruta, carpeta)
        partes = {p.lower() for p in rel.split(os.sep)[:-1]}
        nombre, ext = os.path.basename(ruta), _ext(ruta)
        tam += max(t, 0)
        if partes & REGENERABLES or t == 0 or nombre.lower() in TRIVIALES or ext in (".pyc", ".log") or nombre == ".git":
            continue
        if partes & ARMADAS and ext not in EXT_TRABAJO:
            continue
        datos = _leer(ruta, TOPE_HUELLA)
        if datos is not None and h.en_github(datos):
            iguales += h.es_codigo(datos)
            continue
        faltan.append(rel)
        if ext in EXT_TRABAJO:
            docs.append(rel)
    return faltan, docs, iguales, tam


def mirar_repositorio(h: Huellas, carpeta: str, raiz: str) -> Hallazgo | None:
    gitdir = os.path.join(carpeta, ".git")
    enlazado = os.path.isfile(largo(gitdir))   # copia de trabajo de otro repositorio (worktree)
    urls = [] if enlazado else _direcciones(gitdir)
    suyo = any(re.search(rf"[/:]{DUENO}/", u, re.I) for u in urls)
    if urls and not suyo:
        return None   # es un repositorio de otra persona
    faltan, docs, iguales, tam = _sin_subir(h, carpeta)
    problemas = []
    if enlazado:
        problemas.append("es una copia ligada a otro repositorio y no se pudo comprobar")
    elif not urls:
        problemas.append("no tiene dirección de GitHub: puede que nunca lo hayas subido")
    refs = _refs(gitdir) if not enlazado else {}
    remotos = {v for k, v in refs.items() if k.startswith("refs/remotes/")}
    locales = {k: v for k, v in refs.items() if k.startswith("refs/heads/") or k == "HEAD"}
    sueltas = [k.replace("refs/heads/", "") for k, v in locales.items()
               if v not in remotos and not h.commit_subido(v)]
    if sueltas:
        problemas.append(f"tiene cambios guardados que no se subieron (en {_lista(sueltas)})")
    if "refs/stash" in refs:
        problemas.append("tiene cambios apartados (stash) sin subir")
    if faltan:
        problemas.append(f"{len(faltan)} archivo(s) no están en GitHub: {_lista(faltan)}")
    if problemas:
        t = "; ".join(problemas)
        return Hallazgo(carpeta, raiz, "Repositorio", REVISAR, t[0].upper() + t[1:] + ".", False, True, tam, docs)
    return Hallazgo(carpeta, raiz, "Repositorio", SEGURO, "Todo está en GitHub.", True, True, tam)


# ------------------------------------------------------------------ programas armados

def mirar_programa(carpeta: str, raiz: str, archivos: list[str], carpetas: list[str]) -> Hallazgo | None:
    nombre, exe = _programa_en(set(archivos))
    bajos = {a.lower() for a in archivos}
    if not nombre and "actualizacion.json" in bajos:
        cfg = (_leer(os.path.join(carpeta, "actualizacion.json"), 100_000) or b"").decode("utf-8", "ignore")
        if DUENO in cfg.lower():
            m = re.search(r'"programa"\s*:\s*"([^"]+)"', cfg)
            nombre = m[1] if m else os.path.basename(carpeta)
    if not nombre:
        return None
    propia = ("_internal" in {c.lower() for c in carpetas} or bajos & {"actualizacion.json", "version.txt"}
              or any(b in BATS for b in bajos)
              or (len(archivos) <= 4 and not carpetas and not any(_ext(a) in EXT_TRABAJO for a in archivos)))
    if not propia:
        return None   # el .exe está suelto entre otras cosas: se trata como archivo
    docs, tam = [], 0
    for ruta, t, _f in archivos_de(carpeta):
        tam += max(t, 0)
        rel = os.path.relpath(ruta, carpeta)
        partes = {p.lower() for p in rel.split(os.sep)[:-1]}
        if partes & INTERNAS or os.path.basename(ruta).lower() in NO_SON_DATOS:
            continue
        if _ext(ruta) in EXT_TRABAJO or (_ext(ruta) in (".json", ".txt") and "datos" in partes):
            docs.append(rel)
    porque = "Márcalo solo si ya no lo usas."
    if docs:
        porque += f" Tiene {len(docs)} archivo(s) de trabajo adentro ({_lista(docs)}); se guardan aparte antes de borrar."
    return Hallazgo(carpeta, raiz, f"Programa: {nombre}", PROGRAMA, porque, False, True, tam, docs, exe=exe)


# ------------------------------------------------------------------ recorrer

class Buscador:
    def __init__(self, h: Huellas, t=None, propia: str = "", saltar: list[str] | None = None):
        self.h, self.t, self.propia = h, t, propia
        self.saltar = [s for s in (saltar or []) if s]
        self.vistos = 0
        self.sin_leer: list[str] = []

    def _parar(self) -> bool:
        return self.t is not None and self.t.parar

    def carpeta(self, ruta: str, raiz: str, es_raiz: bool = False) -> Nodo:
        n = Nodo(ruta)
        if self._parar():
            return n
        if not es_raiz and any(dentro(ruta, s) for s in [self.propia, *self.saltar] if s):
            n.intocable = True
            return n
        try:
            with os.scandir(largo(ruta)) as it:
                entradas = sorted(it, key=lambda e: e.name.lower())
        except OSError:
            n.intocable = True
            self.sin_leer.append(ruta)
            return n
        dirs, archivos = [], []
        for e in entradas:
            try:
                if _es_enlace(e):
                    n.intocable = True
                elif e.is_dir(follow_symlinks=False):
                    dirs.append(e.name)
                else:
                    archivos.append(e.name)
            except OSError:
                n.intocable = True
        if not es_raiz:
            guarda_propia = self.propia and dentro(self.propia, ruta)
            hallazgo = None
            if ".git" in dirs or ".git" in archivos:
                hallazgo = mirar_repositorio(self.h, ruta, raiz)
                if hallazgo is None:      # de otra persona: no se toca ni se mira adentro
                    n.intocable = True
                    return n
            else:
                hallazgo = mirar_programa(ruta, raiz, archivos, dirs)
            if hallazgo and not guarda_propia:
                n.aparte.append(hallazgo)
                n.tam = hallazgo.tam
                return n
        for a in archivos:
            if self._parar():
                return n
            self._archivo(n, os.path.join(ruta, a), a, raiz)
        for d in dirs:
            if d.lower() in REGENERABLES:
                continue
            hijo = self.carpeta(os.path.join(ruta, d), raiz)
            n.hijos.append(hijo)
            n.iguales += hijo.iguales
            n.cambiados += hijo.cambiados
            n.en_github += hijo.en_github
            n.otros += hijo.otros
            n.ajenos += hijo.ajenos
            n.tam += hijo.tam
            n.intocable |= hijo.intocable
        suyos = n.iguales + n.cambiados
        if suyos and not es_raiz and len(n.otros) <= 20 * suyos + 50:
            for o in n.otros:            # ¿las imágenes y demás de la carpeta también están en GitHub?
                datos = _leer(o, TOPE_HUELLA)
                if datos is not None and self.h.en_github(datos):
                    n.en_github += 1
                else:
                    n.ajenos.append(o)
            n.otros = []
        return n

    def _archivo(self, n: Nodo, ruta: str, nombre: str, raiz: str) -> None:
        self.vistos += 1
        if self.t is not None and self.vistos % 25 == 0:
            self.t.avisar(0, 0, f"Revisando… {self.vistos} archivos  {ruta[-90:]}")
        ext = _ext(nombre)
        try:
            tam = os.path.getsize(largo(ruta))
        except OSError:
            n.intocable = True
            return
        n.tam += tam
        if nombre.lower() in TRIVIALES or tam == 0:
            return
        h = None
        if ext == ".zip":
            h = mirar_zip(self.h, ruta, raiz)
        elif ext in EXT_COMPRIMIDO:
            h = _por_nombre(ruta, raiz, "Este tipo de comprimido no se puede mirar por dentro.")
        elif ext in (".exe", ".msi", ".apk", ".aab"):
            if nombre.lower() in EXES or _NOMBRE_SUYO.search(nombre):
                h = Hallazgo(ruta, raiz, "Programa", PROGRAMA, "Márcalo solo si ya no lo usas.", tam=tam,
                             exe=nombre if ext == ".exe" else "")
        elif ext == ".lnk":
            h = _acceso_directo(ruta, raiz)
        if h:
            n.aparte.append(h)
            return
        if ext in EXT_CODIGO | EXT_TEXTO:
            datos = _leer(ruta, TOPE_TEXTO)
            que, porque = mirar_contenido(self.h, nombre, datos) if datos is not None else ("", "")
            if que in ("igual", "cambiado"):
                n.iguales += que == "igual"
                n.cambiados += que == "cambiado"
                n.en_github += que == "igual"
                if que == "cambiado":
                    n.ajenos.append(ruta)
                n.sueltos.append(Hallazgo(ruta, raiz, "Archivo de tu código", SEGURO if que == "igual" else REVISAR,
                                          porque, que == "igual", tam=tam))
            elif que == "github":
                n.en_github += 1
            else:
                n.ajenos.append(ruta)
            return
        if ext == ".docx" and tam < TOPE_TEXTO and not _solo_en_la_nube(ruta):
            c, total = self.h.parecido(_texto_docx(largo(ruta)))
            if c >= 5 and c / total >= 0.3:
                n.aparte.append(Hallazgo(ruta, raiz, "Word con tu código", REVISAR,
                                         f"El {100 * c // total} % de sus renglones es código tuyo.", tam=tam))
                return
        n.otros.append(ruta)

    # ------------------------------------------------------------ juntar en carpetas enteras
    def _entera(self, n: Nodo) -> bool:
        """¿Toda la carpeta es código suyo? (si hay trabajo suyo mezclado, NO: se listan solo los archivos)."""
        if n.intocable or n.aparte or not (n.iguales or n.cambiados):
            return False
        directos = [a for a in n.ajenos + n.otros if _clave(os.path.dirname(a)) == _clave(n.ruta)]
        if any(_ext(a) in EXT_TRABAJO for a in directos) or len(directos) > n.iguales + n.cambiados:
            return False
        for hijo in n.hijos:
            if hijo.intocable or hijo.aparte:
                return False
            vacia = not (hijo.iguales or hijo.cambiados or hijo.en_github or hijo.ajenos or hijo.otros)
            faltan = [a for a in n.ajenos + n.otros if dentro(a, hijo.ruta)]
            if not vacia and faltan and not self._entera(hijo):
                return False
        return True

    def juntar(self, n: Nodo, raiz: str, es_raiz: bool = False) -> list[Hallazgo]:
        if not es_raiz and self._entera(n):
            faltan = [os.path.relpath(a, n.ruta) for a in n.ajenos]
            if not faltan:
                return [Hallazgo(n.ruta, raiz, "Copia de tu código", SEGURO, "Todo lo que tiene está en GitHub.",
                                 True, True, n.tam)]
            return [Hallazgo(n.ruta, raiz, "Copia de tu código", REVISAR,
                             f"{len(faltan)} archivo(s) no están en GitHub: {_lista(faltan)}.", False, True, n.tam,
                             [f for f in faltan if _ext(f) in EXT_TRABAJO])]
        fuente = [a for a in n.ajenos if _ext(a) in EXT_FUENTE]
        docs = [os.path.relpath(a, n.ruta) for a in n.ajenos + n.otros if _ext(a) in EXT_TRABAJO]
        if (not es_raiz and fuente and not (n.iguales or n.cambiados or n.aparte or n.intocable)
                and len(fuente) >= 10 * len(docs)):
            return [Hallazgo(n.ruta, raiz, "Carpeta con código", DUDA,
                             f"Tiene {len(fuente)} archivo(s) de código que no están en tus repositorios: "
                             f"{_lista([os.path.basename(a) for a in fuente])}.", False, True, n.tam, docs)]
        salida = list(n.sueltos) + list(n.aparte)
        conocidos = {_clave(x.ruta) for x in salida}
        for a in fuente:
            if _clave(os.path.dirname(a)) == _clave(n.ruta) and _clave(a) not in conocidos:
                salida.append(Hallazgo(a, raiz, "Archivo de código", DUDA, "Es código, pero no está en tus repositorios.",
                                       tam=os.path.getsize(largo(a))))
        for hijo in n.hijos:
            salida += self.juntar(hijo, raiz)
        return salida


def buscar(t, h: Huellas, raices: list[str], propia: str = "", saltar: list[str] | None = None) -> dict:
    """{'hallazgos': [...], 'vistos': n, 'sin_leer': [...]}. No cambia nada en el disco."""
    b = Buscador(h, t, propia, saltar)
    todos: dict[str, Hallazgo] = {}
    for raiz in raices:
        otras = [r for r in raices if r != raiz and dentro(r, raiz)]
        b.saltar = [*(saltar or []), *otras]
        for x in b.juntar(b.carpeta(raiz, raiz, True), raiz, True):
            todos.setdefault(_clave(x.ruta), x)
    lista = []
    for x in todos.values():
        try:
            x.firma = firma(x.ruta)
            lista.append(x)
        except OSError:
            pass
    orden = {SEGURO: 0, REVISAR: 1, PROGRAMA: 2, DUDA: 3}
    lista.sort(key=lambda x: (orden[x.estado], x.ruta.lower()))
    return {"hallazgos": lista, "vistos": b.vistos, "sin_leer": b.sin_leer}


# ------------------------------------------------------------------ borrar y trasladar

def en_uso(ruta: str) -> bool:
    """Algún archivo (de la carpeta) está abierto en otro programa que no deja borrarlo."""
    if not ES_WINDOWS:
        return False
    import ctypes
    from ctypes import wintypes
    crear = ctypes.WinDLL("kernel32", use_last_error=True).CreateFileW
    crear.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                      wintypes.DWORD, wintypes.HANDLE]
    crear.restype = wintypes.HANDLE
    cerrar = ctypes.windll.kernel32.CloseHandle
    cerrar.argtypes = [wintypes.HANDLE]
    lista = [r for r, _t, _f in archivos_de(ruta)] if os.path.isdir(largo(ruta)) else [ruta]
    for r in lista:
        # permiso DELETE, compartiendo todo, sin seguir enlaces: 32 = lo tiene abierto otro programa
        m = crear(largo(r), 0x00010000, 7, None, 3, 0x02200000, None)
        if m is None or m == wintypes.HANDLE(-1).value:
            if ctypes.get_last_error() in (32, 33):
                return True
        else:
            cerrar(m)
    return False


def a_papelera(ruta: str) -> None:
    """A la Papelera de Windows (de herramientas/repetidos_motor.py). Lanza OSError si no se pudo."""
    if not ES_WINDOWS:
        raise OSError("aquí no hay Papelera")
    import ctypes
    from ctypes import wintypes
    ruta = os.path.abspath(ruta)
    unidad = os.path.splitdrive(ruta)[0]
    if unidad.startswith("\\\\") or ctypes.windll.kernel32.GetDriveTypeW(unidad + "\\") != 3:
        raise OSError("ese disco no tiene Papelera")
    # con esto Windows se quedaría preguntando en una ventana: mejor saberlo antes
    if max([len(ruta), *(len(r) for r, _t, _f in archivos_de(ruta))] if os.path.isdir(largo(ruta)) else [len(ruta)]) > 250:
        raise OSError("tiene nombres demasiado largos para la Papelera")
    if en_uso(ruta):
        raise OSError("está abierto en otro programa")
    if os.path.isdir(largo(ruta)):       # los archivos de .git son de solo lectura y Windows no los manda en silencio
        for r, _t, _f in archivos_de(ruta):
            try:
                if not os.path.islink(largo(r)) and not os.stat(largo(r)).st_mode & stat.S_IWRITE:
                    os.chmod(largo(r), stat.S_IWRITE | stat.S_IREAD)
            except OSError:
                pass

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT), ("pFrom", ctypes.c_void_p),
                    ("pTo", ctypes.c_void_p), ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR)]
    origen = ctypes.create_unicode_buffer(ruta + "\0")   # la lista termina en dos ceros
    op = SHFILEOPSTRUCTW()
    op.wFunc = 3                                         # FO_DELETE
    op.pFrom = ctypes.cast(origen, ctypes.c_void_p)
    # deshacer + sin confirmar + en silencio + sin errores + PREGUNTAR si no cabe en la Papelera
    op.fFlags = 0x40 | 0x10 | 0x4 | 0x400 | 0x4000
    r = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if r != 0 or op.fAnyOperationsAborted:
        raise OSError(f"Windows no lo pudo mandar a la Papelera (código {r})")
    if os.path.lexists(largo(ruta)):
        raise OSError("sigue en su lugar")


def _forzar(funcion, ruta, _error) -> None:
    """Los archivos de .git son de solo lectura: se les quita y se intenta otra vez."""
    try:
        os.chmod(ruta, stat.S_IWRITE | stat.S_IREAD)
        funcion(ruta)
    except OSError:
        pass


def _borrar(ruta: str, definitivo: bool) -> None:
    if not definitivo:
        return a_papelera(ruta)
    r = largo(ruta)
    if os.path.isdir(r) and not os.path.islink(r):
        shutil.rmtree(r, **({"onexc": _forzar} if sys.version_info >= (3, 12) else {"onerror": _forzar}))
    else:
        try:
            os.unlink(r)
        except PermissionError:
            os.chmod(r, stat.S_IWRITE | stat.S_IREAD)
            os.unlink(r)
    if os.path.lexists(r):
        raise OSError("sigue en su lugar")


def _libre(ruta: str) -> str:
    base, ext = os.path.splitext(ruta)
    i, r = 2, ruta
    while os.path.lexists(largo(r)):
        r, i = f"{base} ({i}){ext}", i + 1
    return r


def _trasladar(ruta: str, destino: str) -> str:
    destino = _libre(destino)
    os.makedirs(largo(os.path.dirname(destino)), exist_ok=True)
    try:
        os.rename(largo(ruta), largo(destino))
    except OSError as e:
        otro_disco = e.errno == errno.EXDEV or getattr(e, "winerror", 0) == 17
        if not otro_disco or os.path.isdir(largo(ruta)):
            raise
        shutil.copy2(largo(ruta), largo(destino))
        try:
            os.unlink(largo(ruta))
        except OSError:
            os.unlink(largo(destino))    # no quedan dos copias
            raise
    return destino


def abierto(x: Hallazgo) -> bool:
    """El programa está abierto (Windows no deja escribir en un .exe que corre)."""
    if not x.exe:
        return False
    exe = os.path.join(x.ruta, x.exe) if x.carpeta else x.ruta
    try:
        with open(largo(exe), "r+b"):
            return False
    except PermissionError:
        return os.access(largo(exe), os.W_OK)   # si es de solo lectura, no es que esté abierto
    except OSError:
        return False


def guardar_documentos(x: Hallazgo, destino: str) -> str | None:
    """Copia aparte los documentos de trabajo que hay adentro, ANTES de borrar."""
    if not x.documentos:
        return None
    base = _libre(os.path.join(destino, os.path.splitext(x.nombre)[0]))
    z = None if x.carpeta else zipfile.ZipFile(largo(x.ruta))
    try:
        for rel in x.documentos:
            partes = [re.sub(r'[<>:"|?*]', "_", p) for p in re.split(r"[\\/]", rel) if p not in ("", ".", "..")]
            d = os.path.join(base, *partes)
            os.makedirs(largo(os.path.dirname(d)), exist_ok=True)
            if z is None:
                shutil.copy2(largo(os.path.join(x.ruta, rel)), largo(d))
            else:
                with z.open(rel) as a, open(largo(d), "wb") as b:
                    shutil.copyfileobj(a, b)
    finally:
        if z is not None:
            z.close()
    return base


def _a_pedazos(x: Hallazgo, definitivo: bool, destino: str) -> tuple[int, list[str]]:
    """La carpeta no salió entera: archivo por archivo. (trasladados, los que siguen ahí)."""
    trasladados, siguen = 0, []
    for ruta, _t, _f in list(archivos_de(x.ruta)):
        try:
            _borrar(ruta, definitivo)
        except OSError:
            try:
                _trasladar(ruta, os.path.join(destino, x.nombre, os.path.relpath(ruta, x.ruta)))
                trasladados += 1
            except OSError:
                siguen.append(ruta)
    for d, _dirs, _fs in os.walk(largo(x.ruta), topdown=False):
        try:
            os.rmdir(d)
        except OSError:
            pass
    return trasladados, siguen


def limpiar(t, lista: list[Hallazgo], raices: list[str], trabajo, definitivo: bool = False, propia: str = "") -> dict:
    """Borra lo marcado. Lo que no se puede borrar se traslada a <trabajo>\\No se pudo borrar\\<fecha>.
    {'borrados', 'trasladados', 'quedan': [(hallazgo, motivo)], 'documentos': [carpetas], 'registro': ruta}."""
    sesion = dt.datetime.now().strftime("%Y-%m-%d %H-%M-%S")
    destino = os.path.join(str(trabajo), "No se pudo borrar", sesion)
    r: dict = {"borrados": [], "trasladados": [], "quedan": [], "documentos": [], "destino": destino}
    os.makedirs(largo(str(trabajo)), exist_ok=True)
    r["registro"] = os.path.join(str(trabajo), f"Registro {sesion}.txt")
    with open(largo(r["registro"]), "a", encoding="utf-8-sig") as reg:
        def anotar(que, ruta, nota=""):
            reg.write(f"{que}: {ruta}{'  (' + nota + ')' if nota else ''}\n")
            reg.flush()

        def queda(x, motivo):
            r["quedan"].append((x, motivo))
            anotar("QUEDA EN SU LUGAR", x.ruta, motivo)

        for k, x in enumerate(lista, 1):
            if t is not None:
                if t.parar:
                    break
                t.avisar(k, len(lista), x.nombre)
            permitida = any(dentro(x.ruta, z) and _clave(x.ruta) != _clave(z) for z in raices)
            if not permitida or (propia and dentro(propia, x.ruta)) or dentro(str(trabajo), x.ruta):
                queda(x, "no se toca")
                continue
            if not os.path.lexists(largo(x.ruta)):
                queda(x, "ya no está")
                continue
            try:
                if firma(x.ruta) != tuple(x.firma):
                    queda(x, "cambió después de la revisión: vuelve a revisar")
                    continue
                if abierto(x):
                    queda(x, "el programa está abierto: ciérralo y vuelve a intentar")
                    continue
                docs = guardar_documentos(x, os.path.join(str(trabajo), "Tus documentos", sesion))
            except (OSError, zipfile.BadZipFile, KeyError, RuntimeError) as e:
                queda(x, f"no se pudieron guardar aparte sus documentos: {e}")
                continue
            if docs:
                r["documentos"].append(docs)
                anotar("DOCUMENTOS GUARDADOS", docs)
            try:
                _borrar(x.ruta, definitivo)
            except OSError as e:
                motivo = str(e)
            else:
                r["borrados"].append(x)
                anotar("BORRADO" if definitivo else "A LA PAPELERA", x.ruta)
                continue
            try:
                nuevo = _trasladar(x.ruta, os.path.join(destino, x.nombre))
                r["trasladados"].append(x)
                anotar("TRASLADADO", x.ruta, f"a {nuevo}; {motivo}")
                continue
            except OSError:
                pass
            if not x.carpeta:
                queda(x, "está abierto en otro programa: ciérralo y vuelve a intentar")
                continue
            n, siguen = _a_pedazos(x, definitivo, destino)
            if siguen:
                queda(x, f"{len(siguen)} archivo(s) están abiertos en otro programa: "
                         f"{_lista([os.path.basename(s) for s in siguen])}")
            elif os.path.lexists(largo(x.ruta)):
                queda(x, "se vació, pero la carpeta está abierta en otro programa")
            elif n:
                r["trasladados"].append(x)
                anotar("TRASLADADO", x.ruta, f"{n} archivo(s) a {destino}")
            else:
                r["borrados"].append(x)
                anotar("BORRADO" if definitivo else "A LA PAPELERA", x.ruta)
    return r
