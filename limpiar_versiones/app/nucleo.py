"""Lógica sin ventana: buscar copias de los programas, decir cuál es la última y cuáles son viejas,
y moverlas a una cuarentena (con registro para devolverlas) o borrarlas para siempre.

Cómo sabe si una copia es la última: compara la HUELLA del .exe (tamaño + CRC) con la del .exe de la
última publicación en GitHub (catálogo). Si no coincide, mira si es una versión anterior conocida,
la versión que dice version.txt / LEEME.txt / el nombre, y por último la fecha del .exe.
Nunca borra datos del usuario: lo que no es del programa (correcciones.sqlite, tipos_aprendidos.json,
Excel, Word, PDF...) se copia antes a Documentos\\Limpiar versiones viejas\\Datos rescatados.
"""
from __future__ import annotations

import csv
import datetime as dt
import os
import shutil
import zipfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path

from piezas import excel, rutas

from .programas import (EXT_DATOS, INTERNAS, NO_SON_DATOS, POR_EXE, PROGRAMAS, PROTEGIDOS, numeros,
                        programa_por_zip, version_en_texto)

CUARENTENA = "_VERSIONES_VIEJAS_cuarentena"
REGISTRO = "registro.csv"
SALTAR = {CUARENTENA.lower(), "_repetidos_cuarentena", "$recycle.bin", "system volume information", "appdata",
          "windows", "program files", "program files (x86)", "programdata", "node_modules", ".git", "__pycache__",
          "_internal", "tesseract_portable", "build", "build_usb", "site-packages"}

ULTIMA, VIEJA, SOBRA, NO_SE = "Última", "Vieja", "Sobra", "No se sabe"


@dataclass
class Copia:
    ruta: str                 # carpeta del programa o archivo .zip
    tipo: str                 # "carpeta" | "zip"
    programa: str             # id en programas.PROGRAMAS
    nombre: str               # nombre para la gente
    raiz: str                 # carpeta de búsqueda donde se encontró (ahí va la cuarentena)
    version: str = ""         # versión que dice la copia (version.txt, LEEME, nombre)
    exe_tam: int | None = None
    exe_crc: int | None = None
    fecha: str = ""           # fecha del .exe (o del archivo principal), AAAA-MM-DD HH:MM
    tam: int = 0              # bytes que ocupa
    estado: str = NO_SE
    porque: str = ""
    marcar: bool = False      # propuesta: mover a cuarentena
    datos_suyos: list[str] = field(default_factory=list)
    es_este: bool = False     # es este mismo programa abierto

    @property
    def lugar(self) -> str:
        return str(Path(self.ruta).parent)

    @property
    def nombre_archivo(self) -> str:
        return Path(self.ruta).name


def tam_legible(n: int) -> str:
    for u in ("bytes", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "bytes" else f"{n:.1f} {u}"
        n /= 1024
    return str(n)


def _fecha_txt(ts: float) -> str:
    return dt.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M")


def _fecha_corta(iso: str) -> str:
    try:
        d = dt.date.fromisoformat((iso or "")[:10])
    except ValueError:
        return iso or ""
    meses = "ene feb mar abr may jun jul ago sep oct nov dic".split()
    return f"{d.day} {meses[d.month - 1]} {d.year}"


def crc_archivo(ruta: str | Path) -> int:
    c = 0
    with open(ruta, "rb") as f:
        while True:
            b = f.read(1 << 20)
            if not b:
                return c & 0xFFFFFFFF
            c = zlib.crc32(b, c)


def _tam_carpeta(ruta: str) -> int:
    t = 0
    for r, _d, fs in os.walk(ruta):
        for n in fs:
            try:
                t += os.path.getsize(os.path.join(r, n))
            except OSError:
                pass
    return t


def _version_leeme(texto: str) -> str:
    return version_en_texto(texto.splitlines()[0] if texto else "")


# ------------------------------------------------------------------ reconocer una copia

def _marca_en(carpeta: str, nombres_bajos: set[str], prog: dict) -> bool:
    for m in prog.get("marcas", []):
        if "/" in m:
            if os.path.isfile(os.path.join(carpeta, *m.split("/"))):
                return True
        elif m.lower() in nombres_bajos:
            return True
    return False


def copia_de_carpeta(carpeta: str, archivos: list[str], raiz: str) -> Copia | None:
    """Si la carpeta es una copia de un programa conocido, la describe (sin moverla)."""
    bajos = {a.lower(): a for a in archivos}
    for exe_bajo, prog in POR_EXE.items():
        if exe_bajo in bajos:
            exe = os.path.join(carpeta, bajos[exe_bajo])
            c = Copia(carpeta, "carpeta", prog["id"], prog["nombre"], raiz)
            try:
                st = os.stat(exe)
                c.exe_tam, c.fecha, c.exe_crc = st.st_size, _fecha_txt(st.st_mtime), crc_archivo(exe)
            except OSError:
                pass
            if "version.txt" in bajos:
                try:
                    c.version = Path(carpeta, bajos["version.txt"]).read_text(encoding="utf-8-sig").strip()[:20]
                except OSError:
                    pass
            return c
    for prog in PROGRAMAS:
        if prog.get("marcas") and _marca_en(carpeta, set(bajos), prog):
            c = Copia(carpeta, "carpeta", prog["id"], prog["nombre"], raiz)
            principal = next((os.path.join(carpeta, bajos[m.lower()]) for m in prog["marcas"]
                              if m.lower() in bajos), carpeta)
            try:
                c.fecha = _fecha_txt(os.stat(principal).st_mtime)
            except OSError:
                pass
            if "leeme.txt" in bajos:
                try:
                    c.version = _version_leeme(Path(carpeta, bajos["leeme.txt"]).read_text(
                        encoding="utf-8-sig", errors="replace"))
                except OSError:
                    pass
            c.version = c.version or version_en_texto(os.path.basename(carpeta))
            return c
    return None


def copia_de_zip(ruta: str, raiz: str) -> Copia | None:
    prog = programa_por_zip(os.path.basename(ruta))
    if not prog:
        return None
    c = Copia(ruta, "zip", prog["id"], prog["nombre"], raiz, version=version_en_texto(os.path.basename(ruta)))
    try:
        c.tam = os.path.getsize(ruta)
        with zipfile.ZipFile(ruta) as zf:
            infos = zf.infolist()
            exe = (prog.get("exe") or "").lower()
            reconocido = False
            for i in infos:
                partes = i.filename.replace("\\", "/").split("/")
                if exe and partes[-1].lower() == exe and len(partes) <= 2:
                    c.exe_tam, c.exe_crc = i.file_size, i.CRC
                    c.fecha = dt.datetime(*i.date_time).strftime("%Y-%m-%d %H:%M")
                    reconocido = True
                elif partes[-1].lower() == "version.txt" and len(partes) <= 2:
                    c.version = zf.read(i).decode("utf-8-sig", "replace").strip()[:20] or c.version
                elif partes[-1].lower() == "leeme.txt" and len(partes) <= 2 and not exe:
                    c.version = _version_leeme(zf.read(i).decode("utf-8-sig", "replace")) or c.version
                if not exe and any(partes[-1].lower() == m.split("/")[-1].lower() for m in prog.get("marcas", [])):
                    reconocido = True
                    c.fecha = c.fecha or dt.datetime(*i.date_time).strftime("%Y-%m-%d %H:%M")
            if not reconocido:
                return None  # se llama parecido pero no es el programa
    except (OSError, zipfile.BadZipFile, ValueError):
        return None
    return c


# ------------------------------------------------------------------ buscar

def carpetas_sugeridas() -> list[str]:
    """Escritorio, Descargas, Documentos y las memorias USB conectadas."""
    lista: list[Path] = []
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:
                lista.append(Path(buf.value))
            for letra in "DEFGHIJKLMNOPQRSTUVWXYZ":
                if ctypes.windll.kernel32.GetDriveTypeW(f"{letra}:\\") == 2:  # extraíble (flash)
                    lista.append(Path(f"{letra}:\\"))
        except Exception:  # noqa: BLE001
            pass
    lista += [Path.home() / "Desktop", Path.home() / "Escritorio", Path.home() / "Downloads",
              Path.home() / "Descargas", rutas.documentos()]
    vistas, salida = set(), []
    for p in lista:
        try:
            if p.is_dir() and str(p.resolve()).lower() not in vistas:
                vistas.add(str(p.resolve()).lower())
                salida.append(str(p))
        except OSError:
            pass
    return salida


def buscar(t, carpetas: list[str]) -> list[Copia]:
    """Recorre las carpetas (t = Trabajador o None). No entra a carpetas internas ni a la cuarentena."""
    copias: list[Copia] = []
    vistas: set[str] = set()
    for raiz in carpetas:
        n = 0
        for actual, dirs, archivos in os.walk(raiz, onerror=lambda e: None):
            if t is not None and t.parar:
                return copias
            n += 1
            if t is not None and n % 50 == 0:
                t.avisar(0, 0, f"Buscando… {actual}")
            clave = os.path.normcase(os.path.abspath(actual))
            if clave in vistas:
                dirs[:] = []
                continue
            vistas.add(clave)
            dirs[:] = [d for d in dirs if d.lower() not in SALTAR and not d.startswith(".")]
            c = copia_de_carpeta(actual, archivos, raiz)
            if c:
                c.tam = _tam_carpeta(actual)
                copias.append(c)
                dirs[:] = []  # no se mira dentro de un programa
                continue
            for a in archivos:
                if a.lower().endswith(".zip"):
                    z = copia_de_zip(os.path.join(actual, a), raiz)
                    if z:
                        copias.append(z)
    return copias


# ------------------------------------------------------------------ decidir

def _texto_version(v: str, fecha: str) -> str:
    return (f"versión {v} " if v else "versión ") + f"del {_fecha_corta(fecha)}"


def _dias(a: str, b: str) -> float:
    try:
        return (dt.datetime.fromisoformat(a[:16].replace(" ", "T")) - dt.datetime.fromisoformat(b[:16].replace(" ", "T"))
                ).total_seconds() / 86400
    except ValueError:
        return 0.0


def clasificar(copias: list[Copia], catalogo: dict, carpeta_propia: str = "") -> list[Copia]:
    progs = catalogo.get("programas", {})
    propia = os.path.normcase(os.path.abspath(carpeta_propia)) if carpeta_propia else ""
    for c in copias:
        prog = next(p for p in PROGRAMAS if p["id"] == c.programa)
        u = progs.get(c.programa)
        c.es_este = bool(propia) and os.path.normcase(os.path.abspath(c.ruta)) == propia
        if prog.get("reemplazado"):
            c.estado, c.porque = VIEJA, prog["reemplazado"]
        elif prog.get("sin_publicar") or not u:
            c.estado, c.porque = NO_SE, "No está publicado en GitHub: se compara con sus otras copias."
        elif c.exe_crc is not None and c.exe_crc == u.get("exe_crc") and c.exe_tam == u.get("exe_tam"):
            c.estado, c.porque = ULTIMA, "Es la última: " + _texto_version(u.get("version", ""), u.get("fecha", ""))
        else:
            ultima = _texto_version(u.get("version", ""), u.get("fecha", ""))
            conocida = next((k for k in u.get("conocidas", []) if c.exe_crc is not None
                             and k.get("exe_crc") == c.exe_crc and k.get("exe_tam") == c.exe_tam), None)
            if conocida:
                c.estado = VIEJA
                c.porque = f"Es la {_texto_version(conocida.get('version', ''), conocida.get('fecha', ''))}; la última es la {ultima}."
            elif c.version and u.get("version") and numeros(c.version) < numeros(u["version"]):
                c.estado, c.porque = VIEJA, f"Es la versión {c.version}; la última es la {ultima}."
            elif c.fecha and u.get("exe_fecha") and _dias(c.fecha, u["exe_fecha"]) < -1:
                c.estado = VIEJA
                c.porque = f"Es del {_fecha_corta(c.fecha)}, anterior a la última ({ultima})."
            else:
                c.estado = NO_SE
                c.porque = f"No coincide con la última publicada ({ultima}) y no es más vieja: revísela."
    _comparar_entre_si(copias)
    _proponer(copias)
    return copias


def _comparar_entre_si(copias: list[Copia]) -> None:
    """Programas sin catálogo (Quipux): la versión más alta que tiene es la que queda."""
    por_prog: dict[str, list[Copia]] = {}
    for c in copias:
        if c.estado == NO_SE and c.porque.startswith("No está publicado"):
            por_prog.setdefault(c.programa, []).append(c)
    for grupo in por_prog.values():
        con_v = [c for c in grupo if c.version]
        if not con_v:
            continue
        mejor = max(numeros(c.version) for c in con_v)
        for c in con_v:
            if numeros(c.version) < mejor:
                c.estado = VIEJA
                c.porque = f"Es la versión {c.version}; usted tiene otra más nueva (v{'.'.join(map(str, mejor))})."
            else:
                c.porque = "Es la versión más nueva que usted tiene (no está publicada en GitHub)."


def _proponer(copias: list[Copia]) -> None:
    """Qué se marca para mover: las viejas y los zips que ya están descomprimidos. Nunca deja a un
    programa sin ninguna copia (salvo los que ya están dentro del Archivador)."""
    por_prog: dict[str, list[Copia]] = {}
    for c in copias:
        por_prog.setdefault(c.programa, []).append(c)
    for pid, grupo in por_prog.items():
        prog = next(p for p in PROGRAMAS if p["id"] == pid)
        ultimas_carpeta = [c for c in grupo if c.estado == ULTIMA and c.tipo == "carpeta"]
        for c in grupo:
            c.marcar = c.estado == VIEJA
            if c.estado == ULTIMA and c.tipo == "zip" and ultimas_carpeta:
                c.estado, c.marcar = SOBRA, True
                c.porque = f"Es el zip de la última y ya la tiene descomprimida en {ultimas_carpeta[0].ruta}."
        if not prog.get("reemplazado") and not any(c.estado in (ULTIMA, SOBRA, NO_SE) for c in grupo):
            carpetas = [c for c in grupo if c.tipo == "carpeta"] or grupo
            queda = max(carpetas, key=lambda c: (numeros(c.version), c.fecha))
            queda.marcar = False
            queda.porque += " Se deja porque es la más nueva que usted tiene: actualícela."
        for c in grupo:
            if c.es_este:
                c.marcar = False
                c.porque += " (Es este mismo programa.)"


# ------------------------------------------------------------------ datos del usuario

def datos_suyos(c: Copia, catalogo: dict) -> list[str]:
    """Archivos dentro de una copia (carpeta) que no vienen con el programa: se rescatan antes de mover."""
    if c.tipo != "carpeta":
        return []
    del_paquete = {a.lower() for a in catalogo.get("programas", {}).get(c.programa, {}).get("archivos", [])}
    salida = []
    for actual, dirs, archivos in os.walk(c.ruta):
        rel_dir = os.path.relpath(actual, c.ruta)
        if rel_dir == ".":
            dirs[:] = [d for d in dirs if d.lower() not in INTERNAS]
        else:
            dirs[:] = [d for d in dirs if d.lower() not in ("__pycache__",)]
        for a in archivos:
            rel = a if rel_dir == "." else os.path.join(rel_dir, a)
            rel_web = rel.replace("\\", "/")
            bajo = a.lower()
            if bajo in PROTEGIDOS:
                salida.append(rel)
            elif (os.path.splitext(bajo)[1] in EXT_DATOS and bajo not in NO_SON_DATOS
                  and rel_web.lower() not in del_paquete and not bajo.startswith("diagnostico")):
                salida.append(rel)
    return sorted(salida)


def rescatar(c: Copia, sesion: str) -> Path | None:
    if not c.datos_suyos:
        return None
    destino = rutas.carpeta_trabajo() / "Datos rescatados" / rutas.nombre_archivo_seguro(c.nombre) / sesion / \
        rutas.nombre_archivo_seguro(Path(c.ruta).name)
    for rel in c.datos_suyos:
        d = destino / rel
        d.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(os.path.join(c.ruta, rel), d)
    return destino


# ------------------------------------------------------------------ cuarentena

def nombre_sesion() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")


def _destino_libre(ruta: str) -> str:
    if not os.path.exists(ruta):
        return ruta
    raiz, ext = os.path.splitext(ruta)
    i = 2
    while os.path.exists(f"{raiz} ({i}){ext}"):
        i += 1
    return f"{raiz} ({i}){ext}"


def esta_abierto(c: Copia) -> bool:
    """El .exe de la copia está abierto (Windows no deja renombrarlo)."""
    if c.tipo != "carpeta":
        return False
    prog = next(p for p in PROGRAMAS if p["id"] == c.programa)
    exe = os.path.join(c.ruta, prog.get("exe") or "")
    if not prog.get("exe") or not os.path.isfile(exe):
        return False
    try:
        os.rename(exe, exe)
        return False
    except OSError:
        return True


def _que_mover(c: Copia) -> str:
    """Si la copia está sola dentro de una carpeta (p. ej. 'Archivador (2)\\Archivador'), se mueve esa carpeta."""
    padre = os.path.dirname(c.ruta)
    if c.tipo == "carpeta" and os.path.normcase(padre) != os.path.normcase(os.path.abspath(c.raiz)):
        try:
            if os.listdir(padre) == [os.path.basename(c.ruta)]:
                return padre
        except OSError:
            pass
    return c.ruta


def mover_a_cuarentena(t, copias: list[Copia], sesion: str | None = None) -> dict:
    """Mueve cada copia a <carpeta de búsqueda>\\_VERSIONES_VIEJAS_cuarentena\\<fecha>\\..., con registro.csv.
    Devuelve {'movidas': [...], 'fallidas': [(ruta, motivo)], 'sesiones': [...], 'rescatados': [...], 'bytes': n}."""
    sesion = sesion or nombre_sesion()
    r: dict = {"movidas": [], "fallidas": [], "sesiones": [], "rescatados": [], "bytes": 0}
    for k, c in enumerate(copias, 1):
        if t is not None:
            if t.parar:
                break
            t.avisar(k, len(copias), c.nombre_archivo)
        if c.es_este:
            r["fallidas"].append((c.ruta, "es este mismo programa"))
            continue
        if not os.path.exists(c.ruta):
            r["fallidas"].append((c.ruta, "ya no está"))
            continue
        if esta_abierto(c):
            r["fallidas"].append((c.ruta, "el programa está abierto: ciérrelo y vuelva a intentar"))
            continue
        try:
            resc = rescatar(c, sesion)
        except OSError as e:
            r["fallidas"].append((c.ruta, f"no se pudieron guardar aparte sus datos ({e}); no se movió"))
            continue
        if resc:
            r["rescatados"].append(str(resc))
        origen = _que_mover(c)
        base = os.path.abspath(c.raiz)
        raiz_sesion = os.path.join(base, CUARENTENA, sesion)
        destino = _destino_libre(os.path.join(raiz_sesion, os.path.relpath(origen, base)))
        try:
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.move(origen, destino)
        except (OSError, shutil.Error) as e:
            if os.path.exists(destino) and os.path.exists(origen):  # quedó a medias: se devuelve lo movido
                try:
                    shutil.copytree(destino, origen, dirs_exist_ok=True)
                    shutil.rmtree(destino, ignore_errors=True)
                except (OSError, shutil.Error):
                    pass
            r["fallidas"].append((c.ruta, str(e)))
            continue
        nuevo = not os.path.exists(os.path.join(raiz_sesion, REGISTRO))
        try:
            with open(os.path.join(raiz_sesion, REGISTRO), "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                if nuevo:
                    w.writerow(["ruta_original", "en_cuarentena", "tamano_bytes", "programa", "estado", "por_que"])
                w.writerow([origen, destino, c.tam, c.nombre, c.estado, c.porque])
        except OSError:
            pass
        if raiz_sesion not in r["sesiones"]:
            r["sesiones"].append(raiz_sesion)
        r["movidas"].append(c)
        r["bytes"] += c.tam
    return r


def sesiones_en(carpetas: list[str]) -> list[dict]:
    """Cuarentenas que hay en esas carpetas: [{'ruta', 'fecha', 'cantidad', 'bytes'}] (la más nueva primero)."""
    salida = []
    for raiz in carpetas:
        base = os.path.join(raiz, CUARENTENA)
        if not os.path.isdir(base):
            continue
        for s in sorted(os.listdir(base)):
            ruta = os.path.join(base, s)
            if os.path.isfile(os.path.join(ruta, REGISTRO)):
                filas = leer_registro(ruta)
                salida.append({"ruta": ruta, "fecha": s, "cantidad": len(filas), "bytes": _tam_carpeta(ruta)})
    return sorted(salida, key=lambda d: d["fecha"], reverse=True)


def leer_registro(raiz_sesion: str) -> list[list[str]]:
    with open(os.path.join(raiz_sesion, REGISTRO), newline="", encoding="utf-8-sig") as f:
        return [fila for i, fila in enumerate(csv.reader(f, delimiter=";")) if i and len(fila) >= 2]


def devolver_sesion(raiz_sesion: str) -> tuple[int, list[tuple[str, str]]]:
    devueltas, fallidas = 0, []
    for fila in leer_registro(raiz_sesion):
        original, en_cuar = fila[0], fila[1]
        if not os.path.exists(en_cuar):
            continue
        destino = original if not os.path.exists(original) else _destino_libre(original)
        try:
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.move(en_cuar, destino)
            devueltas += 1
        except (OSError, shutil.Error) as e:
            fallidas.append((en_cuar, str(e)))
    if not fallidas:
        borrar_sesion(raiz_sesion)
    return devueltas, fallidas


def borrar_sesion(raiz_sesion: str) -> None:
    """Borra PARA SIEMPRE una cuarentena (la ventana pide confirmar dos veces). Solo dentro de _VERSIONES_VIEJAS_cuarentena."""
    if os.path.basename(os.path.dirname(os.path.abspath(raiz_sesion))) != CUARENTENA:
        raise ValueError("Solo se borran carpetas de la cuarentena")
    shutil.rmtree(raiz_sesion)
    padre = os.path.dirname(raiz_sesion)
    try:
        if not os.listdir(padre):
            os.rmdir(padre)
    except OSError:
        pass


# ------------------------------------------------------------------ Excel

def guardar_excel(copias: list[Copia], ruta) -> Path:
    cols = [("Programa", 28), ("Estado", 12), ("Por qué", 70), ("Archivo o carpeta", 30), ("Dónde está", 55),
            ("Tipo", 9), ("Versión", 9), ("Fecha", 17), ("Tamaño", 11), ("Datos suyos adentro", 45)]
    datos, amarillas = [], set()
    for i, c in enumerate(copias):
        datos.append([c.nombre, c.estado, c.porque, c.nombre_archivo, c.lugar, c.tipo, c.version, c.fecha,
                      tam_legible(c.tam), ", ".join(c.datos_suyos)])
        if c.estado == NO_SE:
            amarillas.add((i, 1))
    return excel.guardar([excel.Hoja("Copias encontradas", cols, datos, amarillas=amarillas)], ruta)
