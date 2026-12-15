"""Lectores de cuotas: uno por tipo de plataforma. Solo leen lo que la página pública de cada casa
muestra a cualquier visitante: sin cuenta, sin iniciar sesión y sin saltar bloqueos.

- "altenar": casas cuya sección de deportes es de Altenar (Bet593 usa la ruta /altenar).
  SIN PROBAR desde una PC en Ecuador: la primera vez, el programa guarda lo que respondió cada casa
  en Documentos\\Buscador de arbitraje\\respuestas para poder ajustar el lector.
- "archivo": cuotas copiadas a mano en CSV (carpeta cuotas_manuales). Sirve para probar y para casas
  que todavía no tienen lector.
- "pendiente": casa anotada, todavía sin lector.

Las casas se configuran en Documentos\\Buscador de arbitraje\\datos\\casas.json (se crea solo).
"""
from __future__ import annotations

import csv
import json
import time
import urllib.error
import urllib.parse
import urllib.request
import urllib.robotparser
from pathlib import Path

from piezas import rutas
from piezas.textos import clave

from .nucleo import Evento, mercado_total, texto_a_fecha

AGENTE = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) BuscadorArbitraje/1.0 (solo lectura)"
ESPERA_MINIMA = 60          # segundos entre una lectura por internet y la siguiente
PAUSA_ENTRE_CASAS = 2       # segundos entre casa y casa

CASAS_INICIALES = [
    {"casa": "Bet593", "tipo": "altenar", "activa": True, "integracion": "bet593",
     "servidor": "https://sb2frontend-altenar2.biahosted.com/api/widget/",
     "nota": "Sin probar: si no lee, mande el archivo de la carpeta respuestas para ajustar el lector."},
    {"casa": "Ecuabet", "tipo": "pendiente", "activa": False,
     "nota": "Su página carga la plataforma Virtualsoft; falta ver de dónde salen sus cuotas."},
    {"casa": "Sportbet", "tipo": "pendiente", "activa": False, "nota": "Falta ver de qué plataforma son sus cuotas."},
    {"casa": "Betano", "tipo": "pendiente", "activa": False,
     "nota": "Su página tiene protección contra programas; no se intenta saltarla."},
    {"casa": "Betcris", "tipo": "pendiente", "activa": False, "nota": "Falta ver de qué plataforma son sus cuotas."},
    {"casa": "Cuotas copiadas a mano", "tipo": "archivo", "activa": True,
     "nota": "Archivos .csv en la carpeta cuotas_manuales (vea el ejemplo)."},
]

EJEMPLO_CSV = """casa,deporte,local,visita,inicio,mercado,resultado,cuota
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,1,2.10
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,X,3.20
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,1X2,2,3.60
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,TOTAL 2.5,MAS,1.90
CasaEjemplo,Futbol,Equipo Ficticio A,Equipo Ficticio B,31/12/2030 20:00,TOTAL 2.5,MENOS,1.95
"""


# ---------------------------------------------------------------- configuración
def archivo_casas() -> Path:
    return rutas.carpeta_datos() / "casas.json"


def carpeta_manual() -> Path:
    d = rutas.carpeta_trabajo() / "cuotas_manuales"
    d.mkdir(parents=True, exist_ok=True)
    ej = d / "LEAME_ejemplo.csv.txt"
    if not ej.exists():
        ej.write_text("Copie este contenido a un archivo .csv (cambie los datos):\n\n" + EJEMPLO_CSV, encoding="utf-8")
    return d


def carpeta_respuestas() -> Path:
    d = rutas.carpeta_trabajo() / "respuestas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def cargar_casas() -> list[dict]:
    ruta = archivo_casas()
    if not ruta.exists():
        ruta.write_text(json.dumps(CASAS_INICIALES, ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return [dict(c) for c in CASAS_INICIALES]


# ---------------------------------------------------------------- internet (con cuidado)
_robots: dict[str, urllib.robotparser.RobotFileParser | None] = {}


def permitido(url: str) -> bool:
    """Respeta robots.txt del servidor. Si no tiene robots.txt, se permite."""
    p = urllib.parse.urlsplit(url)
    base = f"{p.scheme}://{p.netloc}"
    if base not in _robots:
        rp = urllib.robotparser.RobotFileParser(base + "/robots.txt")
        try:
            rp.read()
        except (urllib.error.URLError, OSError, ValueError):
            rp = None
        _robots[base] = rp
    rp = _robots[base]
    return True if rp is None else rp.can_fetch(AGENTE, url)


def bajar_json(url: str, referer: str = "", espera: float = 20) -> object:
    if not permitido(url):
        raise PermissionError("el robots.txt de la casa no permite leer esta dirección")
    cab = {"User-Agent": AGENTE, "Accept": "application/json"}
    if referer:
        cab["Referer"] = referer
    with urllib.request.urlopen(urllib.request.Request(url, headers=cab), timeout=espera) as r:
        if r.status != 200:
            raise ConnectionError(f"respondió {r.status}")
        return json.loads(r.read().decode("utf-8", "replace"))


# ---------------------------------------------------------------- Altenar
def url_altenar(casa: dict) -> str:
    q = {"culture": "es-ES", "timezoneOffset": "300", "integration": casa.get("integracion", ""),
         "deviceType": "1", "numFormat": "en-GB", "countryCode": "EC", "eventCount": "0", "sportId": "0"}
    return casa.get("servidor", "").rstrip("/") + "/GetUpcoming?" + urllib.parse.urlencode(q)


def _por_id(lista) -> dict:
    return {x.get("id"): x for x in (lista or []) if isinstance(x, dict)}


def _sentido(nombre: str, local: str, visita: str) -> str:
    n = clave(nombre)
    if n in ("1", clave(local)) or (clave(local) and clave(local) in n):
        return "1"
    if n in ("2", clave(visita)) or (clave(visita) and clave(visita) in n):
        return "2"
    if n in ("X", "EMPATE", "DRAW"):
        return "X"
    return ""


def _mas_menos(nombre: str) -> str:
    n = clave(nombre)
    if n.startswith(("MAS", "OVER", "SOBRE", "O ")) or n == "O":
        return "MAS"
    if n.startswith(("MENOS", "UNDER", "BAJO", "U ")) or n == "U":
        return "MENOS"
    return ""


def _linea(*textos) -> str:
    import re
    for t in textos:
        m = re.search(r"\d+(?:[.,]\d+)?", str(t or ""))
        if m:
            return m.group(0)
    return ""


def leer_altenar_json(datos: dict, casa: str) -> list[Evento]:
    """Convierte la respuesta de Altenar en eventos. Lo que no se reconoce se deja fuera (no se inventa)."""
    deportes = _por_id(datos.get("sports"))
    ligas = _por_id(datos.get("champs"))
    equipos = _por_id(datos.get("competitors"))
    mercados = _por_id(datos.get("markets"))
    cuotas = _por_id(datos.get("odds"))
    eventos = []
    for e in datos.get("events") or []:
        if not isinstance(e, dict) or e.get("isLive") or e.get("live"):
            continue
        comp = [equipos.get(i, {}).get("name", "") for i in e.get("competitorIds") or []]
        if len(comp) >= 2 and all(comp[:2]):
            local, visita = comp[0], comp[1]
        else:
            partes = [p.strip() for p in str(e.get("name", "")).replace(" vs. ", " - ").replace(" vs ", " - ")
                      .split(" - ")]
            if len(partes) != 2:
                continue
            local, visita = partes
        ev = Evento(casa=casa, deporte=deportes.get(e.get("sportId"), {}).get("name", str(e.get("sportId", ""))),
                    local=local, visita=visita, inicio=texto_a_fecha(str(e.get("startDate", ""))),
                    liga=ligas.get(e.get("champId"), {}).get("name", ""))
        for mid in e.get("marketIds") or []:
            m = mercados.get(mid)
            if not m:
                continue
            ids = m.get("oddIds") or m.get("desktopOddIds") or []
            if ids and isinstance(ids[0], list):          # a veces viene en filas
                ids = [i for fila in ids for i in fila]
            os_ = [cuotas[i] for i in ids if i in cuotas]
            nombre = clave(m.get("name", ""))
            tipo = m.get("typeId")
            if tipo == 1 or nombre in ("1X2", "RESULTADO FINAL", "RESULTADO DEL PARTIDO"):
                for o in os_:
                    r = {1: "1", 2: "X", 3: "2"}.get(o.get("typeId")) or _sentido(o.get("name", ""), local, visita)
                    if r:
                        ev.poner("1X2", r, o.get("price"))
            elif len(os_) == 2 and ("GANADOR" in nombre or "WINNER" in nombre or nombre in ("12", "MONEYLINE")):
                for o in os_:
                    r = _sentido(o.get("name", ""), local, visita)
                    if r in ("1", "2"):
                        ev.poner("GANADOR", r, o.get("price"))
            elif len(os_) == 2 and nombre.startswith("TOTAL") and "EQUIPO" not in nombre and "TEAM" not in nombre \
                    and "MITAD" not in nombre and "TIEMPO" not in nombre and "HALF" not in nombre:
                for o in os_:
                    r = _mas_menos(o.get("name", ""))
                    linea = _linea(m.get("sv"), o.get("sv"), o.get("name"))
                    if r and linea:
                        ev.poner(mercado_total(linea), r, o.get("price"))
        if ev.cuotas:
            eventos.append(ev)
    return eventos


def leer_altenar(casa: dict) -> list[Evento]:
    url = url_altenar(casa)
    datos = bajar_json(url, referer=casa.get("pagina", ""))
    nombre = rutas.nombre_archivo_seguro(casa["casa"])
    (carpeta_respuestas() / f"{nombre}.json").write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
    if not isinstance(datos, dict):
        raise ValueError("la respuesta no tiene la forma esperada")
    return leer_altenar_json(datos, casa["casa"])


# ---------------------------------------------------------------- cuotas copiadas a mano (CSV)
def leer_csv(ruta: Path) -> list[Evento]:
    eventos: dict[tuple, Evento] = {}
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        muestra = f.read(2048)
        f.seek(0)
        sep = ";" if muestra.count(";") > muestra.count(",") else ","
        for fila in csv.DictReader(f, delimiter=sep):
            fila = {clave(k).lower(): (v or "").strip() for k, v in fila.items() if k}
            if not all(fila.get(k) for k in ("casa", "local", "visita", "mercado", "resultado", "cuota")):
                continue
            k = (fila["casa"], fila["local"], fila["visita"], fila.get("inicio", ""))
            ev = eventos.get(k)
            if ev is None:
                ev = eventos[k] = Evento(fila["casa"], fila.get("deporte", ""), fila["local"], fila["visita"],
                                         texto_a_fecha(fila.get("inicio", "")))
            mercado = clave(fila["mercado"])
            if mercado.startswith("TOTAL"):
                linea = _linea(fila["mercado"])
                if not linea:
                    continue
                mercado = mercado_total(linea)
            resultado = clave(fila["resultado"])
            resultado = {"MÁS": "MAS", "OVER": "MAS", "UNDER": "MENOS", "EMPATE": "X"}.get(resultado, resultado)
            ev.poner(mercado, resultado, fila["cuota"])
    return list(eventos.values())


def leer_carpeta_manual(carpeta: Path | None = None) -> list[Evento]:
    carpeta = carpeta or carpeta_manual()
    eventos = []
    for ruta in sorted(carpeta.glob("*.csv")):
        eventos += leer_csv(ruta)
    return eventos


# ---------------------------------------------------------------- todas las casas
_ultima_lectura = 0.0


def leer_todas(t, casas: list[dict]) -> tuple[list[Evento], list[dict]]:
    """Lee cada casa activa. Si una falla o bloquea, se anota y se sigue con las demás."""
    global _ultima_lectura
    eventos: list[Evento] = []
    estado: list[dict] = []
    por_internet = [c for c in casas if c.get("activa") and c.get("tipo") == "altenar"]
    falta = ESPERA_MINIMA - (time.monotonic() - _ultima_lectura)
    if por_internet and _ultima_lectura and falta > 0:
        for c in por_internet:
            estado.append({"casa": c["casa"], "estado": "Espere", "detalle":
                           f"Para no cargar a la casa, vuelva a buscar en {int(falta)} segundos."})
        por_internet = []
    for i, c in enumerate(casas, start=1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i, len(casas), c.get("casa", ""))
        tipo = c.get("tipo")
        if not c.get("activa") or tipo == "pendiente":
            estado.append({"casa": c.get("casa", ""), "estado": "Sin lector", "detalle": c.get("nota", "")})
            continue
        if tipo == "altenar" and c not in por_internet:
            continue
        try:
            if tipo == "altenar":
                evs = leer_altenar(c)
                time.sleep(PAUSA_ENTRE_CASAS)
            elif tipo == "archivo":
                evs = leer_carpeta_manual()
            else:
                raise ValueError(f"tipo de lector desconocido: {tipo}")
            eventos += evs
            estado.append({"casa": c["casa"], "estado": "Leída" if evs else "Sin partidos", "eventos": len(evs),
                           "detalle": "" if evs else c.get("nota", "")})
        except urllib.error.HTTPError as e:
            motivo = "bloqueó la lectura" if e.code in (401, 403, 429) else f"respondió {e.code}"
            estado.append({"casa": c["casa"], "estado": "No se pudo", "detalle": f"La casa {motivo}. "
                           "No se intenta saltar el bloqueo."})
        except Exception as e:  # noqa: BLE001  una casa que falla no detiene a las demás
            estado.append({"casa": c.get("casa", ""), "estado": "No se pudo", "detalle": str(e)[:200]})
    if por_internet:
        _ultima_lectura = time.monotonic()
    return eventos, estado
