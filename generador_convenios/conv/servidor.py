"""Servidor local (solo 127.0.0.1) que atiende la página de revisión. No usa internet.

La página (web/index.html) se abre en Edge en modo aplicación. Cuando la página se cierra deja de
mandar "latidos" y el programa se apaga solo.
"""
from __future__ import annotations

import copy
import csv
import json
import logging
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

from . import FORMATO, VERSION, configuracion, licencia
from .generador import (comparecencia, contraparte_convenio, generar, objeto_convenio, parrafo_beneficiarios,
                        parrafo_gad, parrafo_valor, titulo)
from .informe import leer_informe
from .letras import a_decimal
from .matriz import leer_matriz, puntaje
from .preparar import preparar, resumen_montos, revisar_todo
from .rutas import carpeta_datos, carpeta_local, carpeta_salida, recurso, traer_trabajo_anterior
from .texto import clave
from .vista_dtc import dtc_a_html

log = logging.getLogger("convenios")
EXT_OK = (".docx", ".xlsx")


# ------------------------------------------------------------------ estado en disco
def carpeta_lote() -> Path:
    d = carpeta_datos() / "lote"
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_borradores() -> Path:
    d = carpeta_datos() / "borradores"
    d.mkdir(parents=True, exist_ok=True)
    return d


def ruta_matriz() -> Path:
    return carpeta_datos() / "matriz.xlsx"


def _nombre_seguro(nombre: str) -> str:
    nombre = Path(nombre.replace("\\", "/")).name
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", nombre).strip() or "archivo"


def es_informe(nombre: str) -> bool:
    return "INFORME" in clave(nombre) or "VIABILIDAD" in clave(nombre)


def es_matriz(nombre: str) -> bool:
    return nombre.lower().endswith(".xlsx")


class Estado:
    """Lo que el servidor recuerda mientras está abierto (cachés)."""

    def __init__(self):
        self.lock = threading.Lock()
        self.matriz: list[dict] | None = None
        self.informes: dict[str, dict] = {}
        self.html_dtc: dict[str, str] = {}
        self.vias: dict[str, str] = {}
        self.ultimo_latido = time.time()
        self.cargar_matriz()

    def cargar_matriz(self):
        try:
            self.matriz = leer_matriz(ruta_matriz()) if ruta_matriz().exists() else None
        except Exception:  # noqa: BLE001
            log.exception("no se pudo leer la matriz")
            self.matriz = None

    def informe(self, nombre: str) -> dict:
        if nombre not in self.informes:
            self.informes[nombre] = leer_informe(carpeta_lote() / nombre)
        return self.informes[nombre]

    def via(self, nombre: str) -> str:
        if nombre not in self.vias:
            from .lector_dtc import leer_dtc
            try:
                self.vias[nombre] = leer_dtc(carpeta_lote() / nombre)["via"]
            except Exception:  # noqa: BLE001
                self.vias[nombre] = ""
        return self.vias[nombre]


ESTADO: Estado | None = None


def _borrador(nombre: str) -> Path:
    return carpeta_borradores() / (nombre + ".json")


def informe_sugerido(nombre_dtc: str) -> tuple[str, float]:
    """El informe de viabilidad cuyo OBJETO se parece más a la vía del DTC."""
    via = ESTADO.via(nombre_dtc)
    mejor, puntos = "", 0.0
    for f in carpeta_lote().iterdir():
        if f.suffix.lower() == ".docx" and es_informe(f.name):
            try:
                objeto = ESTADO.informe(f.name)["objeto"]
            except Exception:  # noqa: BLE001
                continue
            objeto = re.sub(r"^ADOQUINADO\s+(DE\s+LA|DEL)\s+", "", objeto, flags=re.I)
            objeto = re.split(r",\s*PARROQUIA", objeto, flags=re.I)[0]
            p = min(puntaje(via, objeto), puntaje(objeto, via))
            if p > puntos:
                mejor, puntos = f.name, p
    return (mejor, puntos) if puntos >= 0.75 else ("", puntos)


def lista_lote() -> dict:
    dtcs, informes = [], []
    generados = _generados()
    for f in sorted(carpeta_lote().iterdir(), key=lambda x: x.name.lower()):
        if f.suffix.lower() != ".docx":
            continue
        if es_informe(f.name):
            informes.append(f.name)
            continue
        b = _borrador(f.name)
        estado = "nuevo"
        if f.name in generados:
            estado = "generado"
        elif b.exists():
            estado = "en revisión"
        version = ""
        if estado == "generado" and b.exists():
            try:
                version = json.loads(b.read_text(encoding="utf-8")).get("_version", "")
            except ValueError:
                pass
        dtcs.append({"archivo": f.name, "estado": estado, "generado": generados.get(f.name, ""),
                     "version": version, "al_dia": version == FORMATO})
    return {"dtcs": dtcs, "informes": informes, "version": FORMATO, "words": words_en_carpeta(),
            "carpeta": str(carpeta_datos().parent),
            "matriz": {"cargada": ESTADO.matriz is not None, "filas": len(ESTADO.matriz or [])}}


def _registro() -> Path:
    return carpeta_datos() / "registro_revisiones.csv"


def _filas_registro() -> list[dict]:
    if not _registro().exists():
        return []
    with _registro().open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def _generados() -> dict:
    return {fila.get("dtc", ""): fila.get("convenio", "") for fila in _filas_registro()}


# ------------------------------------------------------------------ armado de la respuesta
def textos(d: dict, cfg: dict) -> dict:
    """Los párrafos que salen calculados (para mostrarlos tal como quedarán)."""
    t = {}
    for nombre, fn in (("titulo", lambda: titulo(d)),
                       ("comparecencia", lambda: "".join(s for s, _ in comparecencia(d, cfg))),
                       ("objeto", lambda: objeto_convenio(d["objeto"])),
                       ("contraparte", lambda: contraparte_convenio(d["contraparte"]))):
        try:
            t[nombre] = fn()
        except Exception as e:  # noqa: BLE001
            t[nombre] = f"(no se puede armar todavía: {e})"
    try:
        m = resumen_montos(d)
        g = sum((a_decimal(r["p_total"]) for r in d["gad"]["rubros"]), a_decimal(0))
        b = sum((a_decimal(r["p_total"]) for r in d["beneficiarios"]["rubros"]), a_decimal(0))
        t.update(gad=parrafo_gad(g), beneficiarios=parrafo_beneficiarios(b), valor=parrafo_valor(g + b), montos=m)
    except Exception as e:  # noqa: BLE001
        t.update(gad="", beneficiarios="", valor=f"(hay un valor que no es número: {e})", montos={})
    return t


def responder_datos(d: dict, cfg: dict) -> dict:
    d["observaciones"] = revisar_todo(d)
    return {"datos": d, "textos": textos(d, cfg)}


def abrir(nombre: str, rehacer: bool = False, word: str = "", diferencias: list | None = None) -> dict:
    ruta = carpeta_lote() / _nombre_seguro(nombre)
    if not ruta.exists():
        raise FileNotFoundError(f"No encuentro {nombre} en el lote. Vuelva a cargarlo.")
    cfg = configuracion.cargar()
    b = _borrador(ruta.name)
    if b.exists() and not rehacer:
        d = json.loads(b.read_text(encoding="utf-8"))
    else:
        informe, _ = informe_sugerido(ruta.name)
        d = preparar(ruta, ESTADO.matriz, carpeta_lote() / informe if informe else None, cfg)
        d["archivo_informe"] = informe
        d["_original"] = copy.deepcopy({k: v for k, v in d.items() if k not in ("observaciones",)})
        if word:
            traer_de_este_word(d, Path(word))
        elif not rehacer:
            traer_de_word_anterior(d)
        b.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    if diferencias is not None:
        d["_diferencias_word"] = {"word": Path(word).name if word else "", "lista": diferencias}
        b.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    if ruta.name not in ESTADO.html_dtc:
        ESTADO.html_dtc[ruta.name] = dtc_a_html(ruta)
    r = responder_datos(d, cfg)
    r["dtc_html"] = ESTADO.html_dtc[ruta.name]
    r["informes"] = lista_lote()["informes"]
    return r


def traer_de_word_anterior(d: dict) -> None:
    """Si en la carpeta de convenios ya hay un Word hecho para este DTC (con cualquier versión), se
    trae lo que se llenó a mano para no volver a escribirlo."""
    from .importar import aplicar, es_del_mismo_dtc, leer_convenio
    candidatos = sorted(_carpeta_convenios().glob("*.docx"), key=lambda f: f.stat().st_mtime, reverse=True)
    for f in candidatos:
        if f.name.startswith("~$"):
            continue
        try:
            c = leer_convenio(f)
        except Exception:  # noqa: BLE001
            continue
        if es_del_mismo_dtc(c, d.get("via", "")):
            aplicar(d, c, f.name)
            log.info("datos traídos de %s para %s", f.name, d.get("archivo_dtc"))
            return


def traer_de_este_word(d: dict, word: Path) -> None:
    """Como traer_de_word_anterior, pero con el Word que se emparejó en «Revisar en lote»."""
    from .importar import aplicar, leer_convenio
    from .revision_lote import leer_pdf
    try:
        aplicar(d, leer_pdf(word) if word.suffix.lower() == ".pdf" else leer_convenio(word), word.name)
    except Exception:  # noqa: BLE001
        log.exception("no se pudo leer %s", word)


# ------------------------------------------------------------------ revisar en lote (DTC contra Word hechos)
def _lote_json() -> Path:
    return carpeta_datos() / "revision_lote.json"


def revisar_en_lote(carpeta: str) -> dict:
    from .revision_lote import guardar_excel, revisar_carpeta
    from .rutas import carpeta_usuario
    if not carpeta.strip():
        raise ValueError("Elija la carpeta donde están los DTC y los convenios.")
    r = revisar_carpeta(carpeta)
    marca = datetime.now().strftime("%Y-%m-%d %H%M")
    excel = carpeta_usuario() / "Revisiones" / f"REVISION DTC vs CONVENIOS {marca}.xlsx"
    try:
        r["excel"] = str(guardar_excel(r, excel))
    except PermissionError:
        r["excel"] = ""
    _lote_json().write_text(json.dumps(r, ensure_ascii=False), encoding="utf-8")
    return r


def ultima_revision_lote() -> dict:
    return _leer_json(_lote_json())


def abrir_de_lote(dtc: str) -> dict:
    """Copia el DTC a la lista y lo abre lado a lado, con lo del Word emparejado y sus diferencias."""
    r = ultima_revision_lote()
    fila = next((f for f in r.get("filas", []) if f["dtc"] == dtc), None)
    if not fila:
        raise ValueError("Ese DTC no está en la última revisión en lote. Vuelva a revisar la carpeta.")
    origen = Path(dtc)
    destino = carpeta_lote() / _nombre_seguro(origen.name)
    if destino.exists() and destino.read_bytes() != origen.read_bytes():
        destino = carpeta_lote() / _nombre_seguro(f"{origen.stem} ({origen.parent.name}){origen.suffix}")
    if not destino.exists():
        shutil.copy2(origen, destino)
        for cache in (ESTADO.html_dtc, ESTADO.vias, ESTADO.informes):
            cache.pop(destino.name, None)
    nuevo = bool(fila["word"]) and not _borrador(destino.name).exists()
    salida = abrir(destino.name, word=fila["word"] if nuevo else "",
                   diferencias=fila["diferencias"])
    salida["archivo"] = destino.name
    return salida


def _permitido_abrir(destino: Path, cfg: dict) -> bool:
    from .rutas import carpeta_usuario
    destino = destino.resolve()
    bases = [Path(cfg.get("carpeta_salida") or carpeta_salida()), carpeta_usuario() / "Revisiones"]
    r = ultima_revision_lote()
    if r.get("carpeta"):
        bases.append(Path(r["carpeta"]))
    return any(destino == b.resolve() or b.resolve() in destino.parents for b in bases)


def cambiar_informe(d: dict, informe: str) -> dict:
    d["archivo_informe"] = informe
    if informe:
        inf = ESTADO.informe(_nombre_seguro(informe))
        if inf.get("objetivo_general"):
            d["objetivo_general"] = inf["objetivo_general"]
    return d


def _cambios(d: dict) -> list[str]:
    """Lista corta de lo que la persona cambió respecto de lo leído del DTC (para el registro)."""
    orig = d.get("_original") or {}
    cambios = []

    def comparar(a, b, ruta):
        if isinstance(a, dict) and isinstance(b, dict):
            for k in set(a) | set(b):
                if k.startswith("_") or k in ("recorte", "dudosas", "candidatos_matriz", "observaciones"):
                    continue
                comparar(a.get(k), b.get(k), f"{ruta}.{k}" if ruta else k)
        elif isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
            for i, (x, y) in enumerate(zip(a, b)):
                comparar(x, y, f"{ruta}[{i + 1}]")
        elif a != b:
            cambios.append(ruta)

    comparar(orig, d, "")
    return cambios


def _guardar_anterior(salida: Path) -> str:
    """Si el convenio ya existía, la versión de antes se guarda en 'versiones anteriores' (por si se
    corrigió algo a mano en Word): nunca se pierde."""
    if not salida.exists():
        return ""
    carpeta = salida.parent / "versiones anteriores"
    carpeta.mkdir(exist_ok=True)
    marca = datetime.fromtimestamp(salida.stat().st_mtime).strftime("%Y-%m-%d %H%M")
    destino = carpeta / f"{salida.stem} ({marca}){salida.suffix}"
    try:
        salida.replace(destino)
    except PermissionError:
        raise ValueError(f"El convenio {salida.name} está abierto en Word. Ciérrelo y vuelva a intentar.") from None
    return str(destino)


def generar_convenio(d: dict, revisor: str, aceptadas: list[str], nota: str = "") -> dict:
    cfg = configuracion.cargar()
    ruta_dtc = carpeta_lote() / _nombre_seguro(d["archivo_dtc"])
    d["observaciones"] = revisar_todo(d)
    pendientes = [o for o in d["observaciones"] if o["nivel"] == "rojo" and o["mensaje"] not in aceptadas]
    if pendientes:
        raise ValueError("Quedan observaciones en rojo sin revisar: " + pendientes[0]["mensaje"])
    if not revisor.strip():
        raise ValueError("Escriba su nombre (quién revisó).")
    carpeta = Path(cfg.get("carpeta_salida") or carpeta_salida())
    carpeta.mkdir(parents=True, exist_ok=True)
    calle = re.sub(r"[^\w\s-]", "", d.get("via_titulo") or Path(d["archivo_dtc"]).stem)[:70].strip()
    nombre = f"CONVENIO {d['numero']}-{cfg['sufijo_numero']}-{d['anio']} {calle}.docx"
    salida = carpeta / _nombre_seguro(nombre)
    previo = _generados().get(d["archivo_dtc"], "")
    if previo and previo != salida.name and (carpeta / previo).exists():
        # se cambió el número o la calle: el Word de antes de este mismo DTC no queda suelto
        _guardar_anterior(carpeta / previo)
    anterior = _guardar_anterior(salida)
    generar(copy.deepcopy(d), cfg, ruta_dtc, salida)
    paginas = paginas_impares(salida)
    nuevo = not _registro().exists()
    with _registro().open("a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if nuevo:
            w.writerow(["fecha", "dtc", "convenio", "numero", "revisado_por", "cambios_hechos",
                        "observaciones_aceptadas"])
        w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M"), d["archivo_dtc"], salida.name,
                    f"{d['numero']}-{cfg['sufijo_numero']}-{d['anio']}", revisor.strip(),
                    (nota or " | ".join(_cambios(d)))[:2000], " | ".join(aceptadas)[:2000]])
    _marcar_al_dia(salida)
    d.update(_version=FORMATO, _revisor=revisor.strip(), _aceptadas=list(aceptadas))
    _borrador(d["archivo_dtc"]).write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    log.info("generado %s por %s", salida, revisor)
    return {"ruta": str(salida), "nombre": salida.name, "carpeta": str(carpeta), "paginas": paginas,
            "anterior": anterior}


def rehacer_convenio(nombre: str) -> dict:
    """Vuelve a generar un convenio ya revisado con esta versión del programa (con lo que se revisó y
    corrigió en su momento), sin volver a revisarlo."""
    nombre = _nombre_seguro(nombre)
    b = _borrador(nombre)
    if not b.exists():
        raise ValueError(f"No encuentro la revisión guardada de {nombre}.")
    d = json.loads(b.read_text(encoding="utf-8"))
    fila = next((f for f in reversed(_filas_registro()) if f.get("dtc") == nombre), {})
    revisor = d.get("_revisor") or fila.get("revisado_por") or "(sin nombre)"
    aceptadas = d.get("_aceptadas")
    if aceptadas is None:
        aceptadas = [x.strip() for x in (fila.get("observaciones_aceptadas") or "").split(" | ") if x.strip()]
    try:
        return generar_convenio(d, revisor, aceptadas, nota=f"Vuelto a generar con la versión {FORMATO}")
    except ValueError as e:
        if "rojo" in str(e):
            raise ValueError(f"{nombre}: esta versión encontró algo nuevo para revisar. Ábralo, revíselo y "
                             f"genérelo desde ahí.") from None
        raise


def _carpeta_convenios() -> Path:
    d = Path(configuracion.cargar().get("carpeta_salida") or carpeta_salida())
    d.mkdir(parents=True, exist_ok=True)
    return d


def _words_json() -> Path:
    return carpeta_datos() / "words_ordenados.json"


def _words_hechos() -> dict:
    try:
        return json.loads(_words_json().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _marcar_al_dia(ruta: Path) -> None:
    w = _words_hechos()
    w[ruta.name] = {"version": FORMATO, "mtime": int(ruta.stat().st_mtime)}
    _words_json().write_text(json.dumps(w, ensure_ascii=False, indent=1), encoding="utf-8")


_CLAVES: dict = {}


def quitar_repetidos() -> list[str]:
    """Si hay dos o más Word del mismo convenio (misma vía y parroquia en el título), se deja solo el
    más reciente; los otros pasan a 'versiones anteriores'."""
    from .importar import clave_via, titulo_de
    grupos: dict[str, list[Path]] = {}
    for f in _carpeta_convenios().glob("*.docx"):
        if f.name.startswith("~$"):
            continue
        marca = (f.name, f.stat().st_mtime)
        if marca not in _CLAVES:
            try:
                _CLAVES[marca] = clave_via(titulo_de(f))
            except Exception:  # noqa: BLE001 - no es un Word que se pueda leer
                _CLAVES[marca] = ""
        if _CLAVES[marca]:
            grupos.setdefault(_CLAVES[marca], []).append(f)
    movidos = []
    for archivos in grupos.values():
        archivos.sort(key=lambda f: f.stat().st_mtime, reverse=True)
        for viejo in archivos[1:]:
            try:
                _guardar_anterior(viejo)
                movidos.append(viejo.name)
                log.info("repetido: %s (queda %s)", viejo.name, archivos[0].name)
            except (ValueError, OSError):
                pass  # abierto en Word: se intenta la próxima vez
    return movidos


def words_en_carpeta() -> dict:
    """Los convenios Word que están en la carpeta de convenios (hechos con esta versión, con una
    anterior, o copiados ahí a mano) y cuáles faltan ordenar con esta versión."""
    repetidos = quitar_repetidos()
    carpeta = _carpeta_convenios()
    hechos = _words_hechos()
    por_ordenar = []
    total = 0
    for f in sorted(carpeta.glob("*.docx"), key=lambda x: x.name.lower()):
        if f.name.startswith("~$"):
            continue
        total += 1
        h = hechos.get(f.name) or {}
        if h.get("version") != FORMATO or h.get("mtime") != int(f.stat().st_mtime):
            por_ordenar.append(f.name)
    return {"carpeta": str(carpeta), "total": total, "por_ordenar": por_ordenar, "repetidos": repetidos}


def ordenar_carpeta() -> dict:
    hechos, problemas = [], []
    carpeta = _carpeta_convenios()
    for nombre in words_en_carpeta()["por_ordenar"]:
        try:
            r = ordenar_word(nombre, (carpeta / nombre).read_bytes())
            hechos.append(r)
        except Exception as e:  # noqa: BLE001
            log.exception("ordenar %s", nombre)
            problemas.append(str(e))
    return {"hechos": hechos, "problemas": problemas, "carpeta": str(carpeta)}


def ordenar_word(nombre: str, contenido: bytes) -> dict:
    """Un convenio Word ya hecho (de cualquier versión): se ordenan sus hojas sin tocar el texto. El
    resultado queda en la carpeta de convenios generados; el archivo que se cargó no se modifica."""
    from .generador import ordenar_convenio
    nombre = _nombre_seguro(nombre)
    if not nombre.lower().endswith(".docx"):
        raise ValueError(f"{nombre}: solo convenios en Word (.docx).")
    carpeta = _carpeta_convenios()
    temporal = carpeta_vista() / ("cargado_" + nombre)
    temporal.write_bytes(contenido)
    salida = carpeta / nombre
    anterior = _guardar_anterior(salida)
    try:
        ordenar_convenio(temporal, salida)
    except Exception as e:  # noqa: BLE001
        if "convenio de cogestión" in str(e):
            raise ValueError(f"{nombre}: {e}") from None
        log.exception("ordenar %s", nombre)
        raise ValueError(f"{nombre}: no se pudo abrir como Word ({e}).") from None
    finally:
        try:
            temporal.unlink()
        except OSError:
            pass
    paginas = paginas_impares(salida)
    _marcar_al_dia(salida)
    log.info("hojas ordenadas: %s", salida)
    return {"ruta": str(salida), "nombre": salida.name, "carpeta": str(carpeta), "paginas": paginas,
            "anterior": anterior}


def rehacer_todos() -> dict:
    hechos, problemas = [], []
    for item in lista_lote()["dtcs"]:
        if item["estado"] != "generado" or item["al_dia"]:
            continue
        try:
            r = rehacer_convenio(item["archivo"])
            hechos.append(r["nombre"])
        except Exception as e:  # noqa: BLE001
            log.exception("rehacer %s", item["archivo"])
            problemas.append(str(e))
    return {"hechos": hechos, "problemas": problemas, "lote": lista_lote()}


def paginas_impares(ruta: Path, pdf: Path | None = None) -> dict:
    """Firmas en página impar y la hoja anterior llena (con Word si está; si no, calculado)."""
    from .hojas import ajustar
    try:
        return ajustar(ruta, pdf)
    except Exception as e:  # noqa: BLE001
        log.exception("ajuste de hojas")
        return {"paginas": 0, "impar": None, "ajuste": "", "pdf": "",
                "aviso": f"No se pudo ajustar las hojas ({e}). Las firmas igual empiezan en página impar; "
                         f"revise que la hoja anterior no quede con mucho espacio en blanco."}


def carpeta_vista() -> Path:
    d = carpeta_datos() / "vista"
    d.mkdir(parents=True, exist_ok=True)
    return d


def previsualizar(d: dict) -> dict:
    """Arma el convenio en una carpeta aparte (no cuenta como generado) para verlo antes."""
    cfg = configuracion.cargar()
    ruta_dtc = carpeta_lote() / _nombre_seguro(d["archivo_dtc"])
    for viejo in carpeta_vista().glob("vista*"):
        try:
            viejo.unlink()
        except OSError:
            pass
    marca = datetime.now().strftime("%H%M%S")
    docx_v = carpeta_vista() / f"vista_{marca}.docx"
    generar(copy.deepcopy(d), cfg, ruta_dtc, docx_v)
    pdf = carpeta_vista() / f"vista_{marca}.pdf"
    info = paginas_impares(docx_v, pdf)
    r = {"paginas": info}
    if info.get("pdf") and pdf.exists():
        r.update(tipo="pdf", url=f"/api/vista.pdf?archivo={pdf.name}")
    else:
        r.update(tipo="html", html=dtc_a_html(docx_v))
    return r


# ------------------------------------------------------------------ memorando -> DTC de la carpeta
def _memorando_json() -> Path:
    return carpeta_datos() / "memorando.json"


def elegir_carpeta(titulo: str = "") -> str:
    """Ventana de Windows para elegir carpeta (sin consola). '' si se cancela."""
    if os.name != "nt":
        raise ValueError("Escriba la ruta de la carpeta.")
    import comtypes
    import comtypes.client
    comtypes.CoInitialize()
    try:
        shell = comtypes.client.CreateObject("Shell.Application", dynamic=True)
        f = shell.BrowseForFolder(0, titulo or "Elija la carpeta donde están todos los DTC", 0x51, 0)
        return str(f.Self.Path) if f is not None else ""
    finally:
        comtypes.CoUninitialize()


def leer_memorando_subido(nombre: str, datos: bytes) -> dict:
    from .memorando import leer_memorando
    r = leer_memorando(nombre, datos)
    r["nombre"] = nombre
    previo = _leer_json(_memorando_json())
    r["carpeta"] = previo.get("carpeta", "")
    _memorando_json().write_text(json.dumps(r, ensure_ascii=False), encoding="utf-8")
    return r


def _leer_json(p: Path) -> dict:
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def buscar_dtcs(carpeta: str, filas: list[dict]) -> dict:
    from .lector_dtc import leer_dtc
    from .memorando import buscar
    carpeta = carpeta.strip().strip('"')
    if not carpeta:
        raise ValueError("Elija primero la carpeta donde están los DTC.")
    m = _leer_json(_memorando_json())
    m.update(carpeta=carpeta, filas_elegidas=filas)
    _memorando_json().write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
    encontrados = buscar(carpeta, filas, via_de=lambda f: leer_dtc(f)["via"])
    en_lote = {f.name for f in carpeta_lote().iterdir()}
    for e in encontrados:
        e["en_lote"] = bool(e["dtc"]) and Path(e["dtc"]).name in en_lote
    return {"carpeta": carpeta, "encontrados": encontrados}


def cargar_encontrados(carpeta: str, archivos: list[str]) -> dict:
    """Copia al lote los DTC e informes elegidos (solo si están dentro de la carpeta elegida)."""
    base = Path(carpeta.strip().strip('"')).resolve()
    copiados = []
    for a in archivos:
        f = Path(a).resolve()
        if base not in f.parents or f.suffix.lower() != ".docx" or not f.is_file():
            continue
        destino = carpeta_lote() / _nombre_seguro(f.name)
        shutil.copy2(f, destino)
        for cache in (ESTADO.html_dtc, ESTADO.vias, ESTADO.informes):
            cache.pop(destino.name, None)
        copiados.append(destino.name)
    return {"copiados": copiados, "lote": lista_lote()}


def abrir_en_windows(ruta: str) -> None:
    if os.name == "nt":
        os.startfile(ruta)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", ruta])  # noqa: S603,S607


# ------------------------------------------------------------------ HTTP
_LICENCIA: dict = {}


def estado_licencia() -> dict:
    """Se revisa una vez por día mientras el programa está abierto (no en cada clic)."""
    from datetime import date
    hoy = date.today().isoformat()
    if _LICENCIA.get("dia") != hoy:
        _LICENCIA.update(dia=hoy, estado=licencia.estado())
    return _LICENCIA["estado"]


class Manejador(BaseHTTPRequestHandler):
    server_version = "GeneradorConvenios"

    def log_message(self, fmt, *args):  # sin consola
        log.debug(fmt, *args)

    def _json(self, datos, codigo=200):
        cuerpo = json.dumps(datos, ensure_ascii=False).encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(cuerpo)))
        self.end_headers()
        self.wfile.write(cuerpo)

    def _cuerpo(self) -> bytes:
        n = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(n) if n else b""

    def _origen_ok(self) -> bool:
        origen = self.headers.get("Origin") or self.headers.get("Referer") or ""
        return not origen or origen.startswith(f"http://127.0.0.1:{self.server.server_port}")

    def do_GET(self):  # noqa: N802
        url = urlparse(self.path)
        if url.path == "/api/vista.pdf":
            nombre = _nombre_seguro(parse_qs(url.query).get("archivo", [""])[0])
            ruta = carpeta_vista() / nombre
            if not (nombre.startswith("vista_") and ruta.is_file()):
                self.send_error(404)
                return
            datos = ruta.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(datos)))
            self.end_headers()
            self.wfile.write(datos)
            return
        if url.path.startswith("/api/"):
            return self._api("GET", url)
        archivo = "index.html" if url.path in ("", "/") else unquote(url.path.lstrip("/"))
        ruta = recurso("web", archivo)
        if ".." in archivo or not ruta.is_file():
            self.send_error(404)
            return
        datos = ruta.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", (mimetypes.guess_type(str(ruta))[0] or "application/octet-stream")
                         + ("; charset=utf-8" if ruta.suffix in (".html", ".js", ".css") else ""))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(datos)))
        self.end_headers()
        self.wfile.write(datos)

    def do_POST(self):  # noqa: N802
        if not self._origen_ok():
            self.send_error(403)
            return
        self._api("POST", urlparse(self.path))

    def _api(self, metodo, url):
        ESTADO.ultimo_latido = time.time()
        ruta = url.path[len("/api/"):]
        try:
            lic = estado_licencia()
            if ruta == "estado":
                return self._json({"version": VERSION, "activo": lic["activo"]})
            if ruta == "clave":
                datos = json.loads(self._cuerpo() or b"{}")
                ok = licencia.desbloquear(datos.get("clave", ""))
                _LICENCIA.clear()
                return self._json({"ok": ok})
            if ruta == "latido":
                return self._json({"ok": True})
            if not lic["activo"]:
                return self._json({"error": "bloqueado"}, 423)
            return self._json(self._rutas(metodo, ruta, url))
        except Exception as e:  # noqa: BLE001
            log.error("error en %s: %s", ruta, traceback.format_exc())
            return self._json({"error": str(e)}, 400)

    def _rutas(self, metodo, ruta, url):
        q = parse_qs(url.query)
        if ruta == "lote":
            return lista_lote()
        if ruta == "subir" and metodo == "POST":
            nombre = _nombre_seguro(q.get("nombre", [""])[0])
            if not nombre.lower().endswith(EXT_OK):
                raise ValueError(f"{nombre}: solo se aceptan archivos .docx (DTC e informes) y .xlsx (matriz). "
                                 f"Si el DTC está en .doc, ábralo en Word y guárdelo como .docx.")
            datos = self._cuerpo()
            if es_matriz(nombre):
                ruta_matriz().write_bytes(datos)
                ESTADO.cargar_matriz()
                if ESTADO.matriz is None:
                    raise ValueError(f"{nombre} no parece la MATRIZ DE ACTAS COMPROMISO (no hallé las columnas "
                                     f"CALLE y REPRESENTANTE).")
            else:
                (carpeta_lote() / nombre).write_bytes(datos)
                ESTADO.html_dtc.pop(nombre, None)
                ESTADO.vias.pop(nombre, None)
                ESTADO.informes.pop(nombre, None)
            return lista_lote()
        if ruta == "ordenar" and metodo == "POST":
            with ESTADO.lock:
                return ordenar_word(q.get("nombre", [""])[0], self._cuerpo())
        if ruta == "ordenar_carpeta" and metodo == "POST":
            with ESTADO.lock:
                r = ordenar_carpeta()
            r["lote"] = lista_lote()
            return r
        if ruta == "memorando" and metodo == "POST":
            return leer_memorando_subido(_nombre_seguro(q.get("nombre", [""])[0]), self._cuerpo())
        if ruta == "memorando_ultimo":
            return _leer_json(_memorando_json())
        if ruta == "quitar" and metodo == "POST":
            nombre = _nombre_seguro(json.loads(self._cuerpo())["archivo"])
            for p in (carpeta_lote() / nombre, _borrador(nombre)):
                if p.exists():
                    p.unlink()
            return lista_lote()
        datos = json.loads(self._cuerpo() or b"{}") if metodo == "POST" else {}
        if ruta == "abrir":
            with ESTADO.lock:
                return abrir(datos["archivo"], datos.get("rehacer", False))
        if ruta == "elegir_carpeta":
            return {"carpeta": elegir_carpeta(str(datos.get("titulo", ""))[:120])}
        if ruta == "revisar_lote":
            if metodo == "POST":
                with ESTADO.lock:
                    return revisar_en_lote(datos.get("carpeta", ""))
            return ultima_revision_lote()
        if ruta == "abrir_de_lote":
            with ESTADO.lock:
                return abrir_de_lote(datos.get("dtc", ""))
        if ruta == "buscar_dtcs":
            return buscar_dtcs(datos.get("carpeta", ""), datos.get("filas", []))
        if ruta == "cargar_encontrados":
            with ESTADO.lock:
                return cargar_encontrados(datos.get("carpeta", ""), datos.get("archivos", []))
        cfg = configuracion.cargar()
        if ruta == "revisar":
            d = datos["datos"]
            if "informe" in datos:
                cambiar_informe(d, datos["informe"])
            if "representante_matriz" in datos:
                fila = datos["representante_matriz"]
                d["representante"]["nombre"] = (fila.get("representante") or "").upper()
            r = responder_datos(d, cfg)
            _borrador(d["archivo_dtc"]).write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
            return r
        if ruta == "previsualizar":
            with ESTADO.lock:
                return previsualizar(datos["datos"])
        if ruta == "rehacer":
            with ESTADO.lock:
                r = rehacer_convenio(datos["archivo"])
            r["lote"] = lista_lote()
            return r
        if ruta == "rehacer_todos":
            with ESTADO.lock:
                return rehacer_todos()
        if ruta == "generar":
            return generar_convenio(datos["datos"], datos.get("revisor", ""), datos.get("aceptadas", []))
        if ruta == "abrir_archivo":
            destino = Path(datos["ruta"])
            if not _permitido_abrir(destino, cfg):
                raise ValueError("Solo se abren archivos de la carpeta de convenios o de la revisión en lote.")
            abrir_en_windows(str(destino))
            return {"ok": True}
        if ruta == "config":
            if metodo == "POST":
                configuracion.guardar(datos)
            return {"config": configuracion.cargar(), "por_defecto": configuracion.POR_DEFECTO,
                    "carpeta_salida_actual": str(Path(cfg.get("carpeta_salida") or carpeta_salida()))}
        raise ValueError(f"no existe /api/{ruta}")


def iniciar(puerto: int = 0) -> ThreadingHTTPServer:
    global ESTADO
    ESTADO = Estado()
    srv = ThreadingHTTPServer(("127.0.0.1", puerto), Manejador)
    srv.daemon_threads = True
    return srv


def vigilar_cierre(srv: ThreadingHTTPServer, espera: int = 90) -> None:
    """Apaga el servidor cuando la página lleva `espera` segundos sin dar señales."""
    def bucle():
        while True:
            time.sleep(5)
            if time.time() - ESTADO.ultimo_latido > espera:
                log.info("la página se cerró: fin")
                srv.shutdown()
                return
    threading.Thread(target=bucle, daemon=True).start()


def abrir_navegador(url: str) -> None:
    candidatos = []
    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
        if base:
            candidatos.append(Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe")
            candidatos.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")
    for c in candidatos:
        if c.exists():
            perfil = carpeta_local() / "perfil_navegador"
            subprocess.Popen([str(c), f"--app={url}", f"--user-data-dir={perfil}", "--no-first-run",  # noqa: S603
                              "--disable-features=Translate", "--start-maximized"])
            return
    import webbrowser
    webbrowser.open(url)


def ejecutar(abrir: bool = True) -> None:
    try:
        for x in traer_trabajo_anterior():
            log.info("trabajo de una versión anterior copiado: %s", x)
    except Exception:  # noqa: BLE001
        log.exception("copiar trabajo anterior")
    srv = iniciar()
    url = f"http://127.0.0.1:{srv.server_port}/"
    log.info("Generador de convenios %s en %s", VERSION, url)
    if abrir:
        abrir_navegador(url)
    vigilar_cierre(srv)
    srv.serve_forever()


if __name__ == "__main__":
    ejecutar(abrir="--sin-navegador" not in sys.argv)
