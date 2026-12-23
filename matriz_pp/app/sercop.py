"""Procesos del SERCOP desde su API pública de datos abiertos (OCDS). Solo lee datos públicos.

Cada consulta se guarda en Documentos\\Matriz PP\\datos\\sercop\\crudo: lo ya bajado no se vuelve a pedir
(las del año en curso se renuevan si tienen más de un día). Máximo ~48 consultas por minuto (límite: 60)."""
from __future__ import annotations

import csv
import json
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE = "https://datosabiertos.compraspublicas.gob.ec/PLATAFORMA/api/"
COMPRADOR_FILTRO = "IBARRA"
PALABRAS = ["CONSTRUCCION", "OBRAS", "PRESUPUESTO PARTICIPATIVO", "ADOQUINADO", "ADQUISICION", "ALCANTARILLADO",
            "MANTENIMIENTO", "SERVICIO", "INTERVENCION", "REMODELACION", "AMPLIACION", "MEJORAMIENTO",
            "READECUACION", "ADECUACION", "IMPLEMENTACION", "CONTRATACION", "REHABILITACION", "CULMINACION",
            "TERMINACION", "CENTRO", "ESPACIO SEGURO", "PARROQUIA",
            # 3.50 (David 23/12): con solo las de arriba la lista salió casi vacía (74 procesos, nada de 2021-2022)
            "EMPEDRADO", "ASFALTADO", "ADOQUINES", "BORDILLOS", "ACERAS", "CUBIERTA", "CANCHA", "CASA COMUNAL",
            "CERRAMIENTO", "BATERIAS SANITARIAS", "PARQUE", "AGUA POTABLE", "VIALIDAD", "INFRAESTRUCTURA",
            "UNIDAD EDUCATIVA", "VIDEOVIGILANCIA", "ALARMAS", "LUMINARIAS", "PROYECTOS", "VARIOS SECTORES",
            "MATERIALES", "BARRIO", "COMUNIDAD", "OBRA"]
COLUMNAS = ["_anio", "_palabra", "ocid", "titulo", "descripcion", "fecha", "monto", "comprador", "proveedor",
            "tipo", "estado"]
ESPERA = 1.25


class Cliente:
    def __init__(self, carpeta: Path, abrir=urllib.request.urlopen):
        self.crudo = Path(carpeta) / "crudo"
        self.crudo.mkdir(parents=True, exist_ok=True)
        self._abrir = abrir
        self._ultimo = 0.0
        self.errores: list[str] = []

    def pedir(self, endpoint: str, params: dict, nombre: str, renovar: bool = False, sin_red: bool = False,
              detener=lambda: False) -> dict:
        archivo = self.crudo / f"{nombre}.json"
        if archivo.exists() and (sin_red or not (renovar and time.time() - archivo.stat().st_mtime > 86400)):
            try:
                return json.loads(archivo.read_text(encoding="utf-8"))
            except ValueError:
                pass
        if sin_red or detener():
            return {"_error": "detenido"}
        url = BASE + endpoint + "?" + urllib.parse.urlencode(params)
        for intento in range(4):
            espera = ESPERA - (time.time() - self._ultimo)
            if espera > 0:
                time.sleep(espera)
            self._ultimo = time.time()
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "GADM-Ibarra-MatrizPP/1.0"})
                with self._abrir(req, timeout=20) as r:
                    datos = json.loads(r.read().decode("utf-8"))
                archivo.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
                return datos
            except urllib.error.HTTPError as e:
                if e.code == 429:
                    time.sleep(int(e.headers.get("Retry-After", "30") or 30))
                elif e.code in (400, 404):
                    return {"_error": e.code}
            except Exception:  # noqa: BLE001  red caída o una IP del portal que no contesta
                for _ in range(3 * (intento + 1) * 4):      # espera en pasos cortos para poder detener
                    if detener():
                        return {"_error": "detenido"}
                    time.sleep(0.25)
        self.errores.append(url)
        return {"_error": "sin respuesta"}


def lista_de(d) -> list[dict]:
    if isinstance(d, list):
        return d
    if isinstance(d, dict):
        for k in ("data", "results", "records", "releases", "items"):
            if isinstance(d.get(k), list):
                return d[k]
    return []


def _campo(p: dict, *nombres) -> str:
    for n in nombres:
        v = p.get(n)
        if v not in (None, "", []):
            return v if not isinstance(v, (dict, list)) else json.dumps(v, ensure_ascii=False)[:200]
    return ""


def fila_de(p: dict) -> dict:
    return {"_anio": p.get("_anio", ""), "_palabra": p.get("_palabra", ""), "ocid": _campo(p, "ocid", "id"),
            "titulo": _campo(p, "title"), "descripcion": _campo(p, "description"), "fecha": _campo(p, "date"),
            "monto": _campo(p, "amount", "budget"), "comprador": _campo(p, "buyerName", "buyer"),
            "proveedor": _campo(p, "single_provider", "suppliers"), "tipo": _campo(p, "internal_type", "method"),
            "estado": _campo(p, "status")}


def actualizar(t, carpeta: Path, desde: int, hasta: int, abrir=urllib.request.urlopen, detener=None) -> dict:
    """Baja (o toma de lo guardado) los procesos de los años pedidos y escribe procesos_sercop.csv.
    detener(): si devuelve True se deja de consultar internet, pero se arma la lista con TODO lo ya guardado."""
    cli = Cliente(carpeta, abrir)
    procesos: dict[str, dict] = {}
    tareas = [(a, p) for a in range(desde, hasta + 1) for p in PALABRAS]
    anio_actual = time.localtime().tm_year
    alto = detener or (lambda: False)

    def parado() -> bool:
        return bool(alto() or (t is not None and getattr(t, "parar", False)))
    detenido = False
    sin_respuesta: list = []

    def una(anio, palabra) -> bool:
        """Baja todas las páginas de una consulta. False si el portal no contestó (para pedirla otra vez)."""
        nonlocal detenido
        pagina, paginas = 1, 1
        while pagina <= min(paginas, 80):
            d = cli.pedir("search_ocds", {"year": anio, "search": palabra, "buyer": COMPRADOR_FILTRO, "page": pagina},
                          f"buscar_{anio}_{palabra.replace(' ', '_')}_p{pagina}", renovar=anio == anio_actual,
                          sin_red=detenido, detener=parado)
            if isinstance(d, dict) and "_error" in d:
                if d["_error"] == "detenido":
                    detenido = True
                return d["_error"] != "sin respuesta"
            filas = lista_de(d)
            if isinstance(d, dict):
                try:
                    paginas = int(d.get("pages") or paginas)
                except (TypeError, ValueError):
                    pass
            for p in filas:
                p["_anio"], p["_palabra"] = anio, palabra
                procesos.setdefault(str(_campo(p, "ocid", "id")), p)
            if not filas:
                break
            pagina += 1
        return True

    for i, (anio, palabra) in enumerate(tareas, 1):
        detenido = detenido or parado()
        if t is not None and not detenido:
            t.avisar(i, len(tareas), f"SERCOP {anio}: {palabra.lower()} ({len(procesos)} procesos)")
        if not una(anio, palabra):
            sin_respuesta.append((anio, palabra))
    errores_1 = len(cli.errores)
    faltan = []
    for j, (anio, palabra) in enumerate(sin_respuesta, 1):      # segundo intento de lo que no contestó
        detenido = detenido or parado()
        if detenido:
            faltan.append((anio, palabra))
            continue
        if t is not None:
            t.avisar(j, len(sin_respuesta), f"SERCOP: pidiendo otra vez lo que no contestó ({anio}: {palabra.lower()})")
        if not una(anio, palabra):
            faltan.append((anio, palabra))
    ruta = Path(carpeta) / "procesos_sercop.csv"
    guardar_csv([fila_de(p) for p in procesos.values()], ruta)
    por_anio = {a: 0 for a in range(desde, hasta + 1)}
    for p in procesos.values():
        if p.get("_anio") in por_anio:
            por_anio[p["_anio"]] += 1
    return {"ruta": ruta, "procesos": len(procesos), "errores": len(faltan), "detenido": detenido,
            "por_anio": por_anio, "sin_respuesta": [f"{a}: {w.lower()}" for a, w in faltan],
            "reintentadas": len(sin_respuesta), "errores_primera": errores_1}


def guardar_csv(filas: list[dict], ruta: Path) -> Path:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNAS, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(filas)
    return ruta
