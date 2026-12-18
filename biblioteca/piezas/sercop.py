"""Procesos del SERCOP desde su API pública de datos abiertos (OCDS). Solo lee datos públicos.

    cli = Cliente(carpeta_cache)                    # lo ya bajado no se vuelve a pedir
    for p in buscar(cli, anio=2021, palabra="ADOQUINADO", comprador="AMBUQUI"):
        print(p["codigo"], p["titulo"], p["monto"], p["comprador"])

`comprador` filtra por parte del nombre de la entidad (IBARRA, AMBUQUI, IMBABURA). Máximo ~48
consultas por minuto (el portal admite 60); si responde 429 se espera lo que pide. Lo del año en
curso se vuelve a pedir si lo guardado tiene más de un día. `detener()` corta en menos de un
segundo (para el cierre completo del programa).

Salió de: MatrizPP (rama matriz-pp, matriz_pp/app/sercop.py) y el Archivador
(salida/sercop_convenio.py, «Buscar procesos en el SERCOP»)."""
from __future__ import annotations

import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE = "https://datosabiertos.compraspublicas.gob.ec/PLATAFORMA/api/"
ESPERA = 1.25
_PROCESO = re.compile(r"\b(?:MCO|CDC|COTO|SIE|LICO|RE|MCS|CATE|LCC|CDO|IC|MCBS|LICS|MC)"
                      r"-[A-Z]{1,10}(?:-[A-Z]{1,8})?-(?:20\d\d-\d{1,4}|\d{1,4}-20\d\d)\b")


def codigos_en(texto: str) -> list[str]:
    """Códigos de proceso en un texto: MCO-GADAMB-2021-004, CDC-GADAMB-001-2020, COTO-GADM-IBARRA-2024-004."""
    t = re.sub(r"\s*-\s*", "-", str(texto or "").upper())
    return list(dict.fromkeys(m.group(0) for m in _PROCESO.finditer(t)))


def mismo_codigo(a: str, b: str) -> bool:
    """MCO-GADAMB-2021-0004 y MCO-GADAMB-2021-004 son el mismo proceso."""
    def k(c):
        return re.sub(r"-0+(\d)", r"-\1", re.sub(r"\s*-\s*", "-", str(c or "").upper()))
    return bool(a) and k(a) == k(b)


class Cliente:
    def __init__(self, carpeta: str | Path, abrir=urllib.request.urlopen, agente: str = "Programa/1.0"):
        self.crudo = Path(carpeta) / "crudo"
        self.crudo.mkdir(parents=True, exist_ok=True)
        self._abrir = abrir
        self._agente = agente
        self._ultimo = 0.0
        self.errores: list[str] = []
        self.consultas = 0

    def pedir(self, params: dict, renovar: bool = False, detener=lambda: False) -> dict:
        nombre = re.sub(r"[^A-Za-z0-9_.-]", "_", "_".join(f"{k}-{v}" for k, v in sorted(params.items())))
        archivo = self.crudo / f"{nombre[:180]}.json"
        if archivo.exists() and not (renovar and time.time() - archivo.stat().st_mtime > 86400):
            try:
                return json.loads(archivo.read_text(encoding="utf-8"))
            except ValueError:
                pass
        if detener():
            return {"_error": "detenido"}
        url = BASE + "search_ocds?" + urllib.parse.urlencode(params)
        for intento in range(3):
            espera = ESPERA - (time.time() - self._ultimo)
            if espera > 0:
                time.sleep(espera)
            self._ultimo = time.time()
            self.consultas += 1
            try:
                req = urllib.request.Request(url, headers={"User-Agent": self._agente})
                with self._abrir(req, timeout=20) as r:
                    datos = json.loads(r.read().decode("utf-8"))
                archivo.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
                return datos
            except urllib.error.HTTPError as e:
                if e.code == 429:
                    for _ in range(int(e.headers.get("Retry-After", "30") or 30) * 4):
                        if detener():
                            return {"_error": "detenido"}
                        time.sleep(0.25)
                elif e.code in (400, 404):
                    return {"_error": e.code}
            except Exception:  # noqa: BLE001  red caída o portal que no contesta
                for _ in range(8 * (intento + 1)):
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


def proceso_de(p: dict) -> dict:
    titulo, ocid = str(_campo(p, "title")), str(_campo(p, "ocid", "id"))
    cods = codigos_en(titulo) or codigos_en(ocid)
    try:
        monto = float(_campo(p, "amount", "budget"))
    except (TypeError, ValueError):
        monto = None
    return {"ocid": ocid, "codigo": cods[0] if cods else "", "titulo": titulo,
            "descripcion": str(_campo(p, "description")), "fecha": str(_campo(p, "date"))[:10],
            "monto": monto, "comprador": str(_campo(p, "buyerName", "buyer")),
            "proveedor": str(_campo(p, "single_provider", "suppliers")),
            "tipo": str(_campo(p, "internal_type", "method")), "estado": str(_campo(p, "status"))}


def buscar(cli: Cliente, anio: int, palabra: str, comprador: str = "", max_paginas: int = 20,
           detener=lambda: False) -> list[dict]:
    """Todos los procesos (todas las páginas) de una palabra en un año."""
    out, pagina, paginas = [], 1, 1
    while pagina <= min(paginas, max_paginas):
        q = {"year": anio, "search": palabra, "page": pagina}
        if comprador:
            q["buyer"] = comprador
        r = cli.pedir(q, renovar=anio == time.localtime().tm_year, detener=detener)
        if isinstance(r, dict) and "_error" in r:
            break
        filas = lista_de(r)
        if isinstance(r, dict):
            try:
                paginas = int(r.get("pages") or paginas)
            except (TypeError, ValueError):
                pass
        out += [proceso_de(x) for x in filas]
        if not filas:
            break
        pagina += 1
    return out
