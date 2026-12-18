"""Procesos del SERCOP de UN convenio (pedido de David 2026-12-18).

La MatrizPP consulta todo lo de Ibarra con 22 palabras fijas y muchos años. Aquí se sabe mucho
más del convenio, así que se consulta mucho menos:
  - desde el AÑO del convenio (fecha de suscripción o el año de su número, «33-PSM-2020»),
  - solo en la PARROQUIA del convenio (comprador = su GAD parroquial; Prefectura si es GPI),
  - con las palabras de SUS obras (las que nombran el Excel REGISTRO MAESTRO y el informe Word
    que ya se armaron), y los CÓDIGOS de proceso que ya aparecen ahí (MCO-GADAMB-2021-004…).

Lee la API pública de datos abiertos del SERCOP (OCDS, la misma de la MatrizPP). Solo lee datos
públicos y no envía nada del convenio salvo las palabras de búsqueda. Lo ya bajado se guarda en
datos\\sercop\\crudo y no se vuelve a pedir (lo del año en curso se renueva si tiene más de un
día). Deja <convenio>_PROCESOS_SERCOP.xlsx al lado del Excel maestro.
"""
from __future__ import annotations

import datetime as _dt
import json
import os
import re
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

BASE = "https://datosabiertos.compraspublicas.gob.ec/PLATAFORMA/api/"
ESPERA = 1.25                     # ~48 consultas por minuto (el portal admite 60)
MAX_PAGINAS = 20
MAX_ESTADOS = 80                 # fichas de estado que se piden como máximo

# parroquias rurales de Ibarra (las de los convenios de Presupuesto Participativo)
PARROQUIAS = {"AMBUQUI": "AMBUQUÍ", "ANGOCHAGUA": "ANGOCHAGUA", "LA CAROLINA": "LA CAROLINA",
              "LA ESPERANZA": "LA ESPERANZA", "LITA": "LITA", "SALINAS": "SALINAS",
              "SAN ANTONIO": "SAN ANTONIO"}
# nombres que existen también fuera de Ibarra: el comprador se confirma por sus códigos
AMBIGUAS = {"LA CAROLINA", "LA ESPERANZA", "SALINAS", "SAN ANTONIO", "LITA"}

# códigos de proceso (MCO-GADAMB-2021-004, CDC-GADAMB-001-2020, MCO-GPI-005-2021, COTO-GADM-IBARRA-2024-004)
_PROCESO = re.compile(r"\b(?:MCO|CDC|COTO|SIE|LICO|RE|MCS|CATE|LCC|CDO|IC|MCBS|LICS|MC)"
                      r"-[A-Z]{1,10}(?:-[A-Z]{1,8})?-(?:20\d\d-\d{1,4}|\d{1,4}-20\d\d)\b")
_ANIO = re.compile(r"\b(20[12]\d)\b")

VACIAS = set("""DE DEL LA LAS EL LOS Y EN A AL PARA CON POR SU SUS UN UNA QUE SE O E
SECTOR BARRIO BARRIOS COMUNIDAD COMUNIDADES PARROQUIA PARROQUIAL PARROQUIAS RURAL CANTON IBARRA
OBRA OBRAS S N SN NRO NO GAD GOBIERNO AUTONOMO DESCENTRALIZADO MUNICIPAL PROVINCIAL CONVENIO
PRESUPUESTO PARTICIPATIVO EJECUCION PROYECTO PROYECTOS TRABAJOS MISMO MISMA DICHO DICHA SEGUN
OBJETO CONTRATO PROCESO PROCESOS ENTRE TOTAL VALOR MONTO AÑO ANO FISCAL ETAPA FASE PRIMERA
SEGUNDA TERCERA DOS TRES TODO TODOS TODAS VARIOS VARIAS OTROS OTRAS DICHOS ESTE ESTA ESTOS ESTAS
MEDIANTE TRAVES REALIZAR REALIZACION SAN SANTA ASAMBLEA ASAMBLEAS CAMBIO CAMBIOS RESOLUCION SESION
APROBACION APROBADO APROBADA PRIORIZACION PRIORIZADO PRIORIZADA MODIFICACION REFORMA SOLICITUD
OFICIO MEMORANDO INFORME ACTA ACTAS PRESIDENTE PRESIDENTA VOCALES MORADORES CIUDADANIA""".split())
_NUMERO = re.compile(r"\b(\d{1,3}\s*-\s*(?:PSM|DPCYG|GADPI-PS|GPI-PS|DPCG)\s*-\s*20\d\d)\b", re.I)
# verbos de obra: las palabras que siguen son el nombre de una obra
_OBRA = re.compile(r"\b(CONSTRUCCI[OÓ]N|ADOQUINAD[OA]|ADOQUINAMIENTO|MEJORAMIENTO|REHABILITACI[OÓ]N|"
                   r"AMPLIACI[OÓ]N|MANTENIMIENTO|READECUACI[OÓ]N|ADECUACI[OÓ]N|IMPLEMENTACI[OÓ]N|"
                   r"ADQUISICI[OÓ]N|REMODELACI[OÓ]N|INTERVENCI[OÓ]N|CULMINACI[OÓ]N|TERMINACI[OÓ]N|"
                   r"ASFALTAD[OA]|EMPEDRAD[OA]|LASTRAD[OA]|CERRAMIENTO|DOTACI[OÓ]N|EQUIPAMIENTO|"
                   r"INSTALACI[OÓ]N|COLOCACI[OÓ]N|REGENERACI[OÓ]N|RECONSTRUCCI[OÓ]N|REPOTENCIACI[OÓ]N)"
                   r"\b[^.;:\n]{8,220}", re.IGNORECASE)

MUY_PROBABLE, POSIBLE, POCO = "Muy probable", "Posible", "Poco probable"
DEL_CONVENIO = "Del convenio (mismo código)"
ORDEN_NIVEL = {DEL_CONVENIO: 0, MUY_PROBABLE: 1, POSIBLE: 2, POCO: 3}


# ====================================================================== textos
def norm(t) -> str:
    t = unicodedata.normalize("NFD", str(t or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9 ]", " ", t)).strip()


def fichas(t: str) -> set[str]:
    return {w for w in norm(t).split() if w not in VACIAS and len(w) > 3 and not w.isdigit()}


# palabras de acción que aparecen en casi todo proceso: no dicen QUÉ obra es
GENERICAS = set("""CONSTRUCCION MEJORAMIENTO REHABILITACION AMPLIACION MANTENIMIENTO READECUACION ADECUACION
IMPLEMENTACION TERMINACION CULMINACION REMODELACION INTERVENCION ADQUISICION CONTRATACION SERVICIO SERVICIOS
ARREGLO REPARACION DOTACION ESTUDIOS ESTUDIO DISENO FISCALIZACION""".split())


def coincidencias(obra: str, texto: str, quitar=frozenset()) -> tuple[float, list[str]]:
    """Qué parte de las palabras que dicen QUÉ obra es están en el texto (0 a 1), y cuáles."""
    todas = fichas(obra) - set(quitar)
    fa = (todas - GENERICAS) or todas
    fb = fichas(texto)
    if not fa or not fb:
        return 0.0, []
    hit = sorted(w for w in fa if w in fb or any(SequenceMatcher(None, w, x).ratio() >= 0.85 for x in fb))
    return len(hit) / len(fa), hit


def parecido(obra: str, texto: str) -> float:
    """Qué parte de las palabras importantes de la obra están en el texto (0 a 1)."""
    return coincidencias(obra, texto)[0]


def clave_codigo(c: str) -> str:
    """'MCO-GADAMB-2021-0004' y 'MCO-GADAMB-2021-004' son el mismo proceso."""
    return re.sub(r"-0+(\d)", r"-\1", re.sub(r"\s*-\s*", "-", str(c or "").upper()))


def codigos_en(texto: str) -> list[str]:
    t = re.sub(r"\s*-\s*", "-", str(texto or "").upper())
    return list(dict.fromkeys(m.group(0) for m in _PROCESO.finditer(t)))


def _tiene(nombre: str, texto: str) -> bool:
    """El nombre (AMBUQUI, LA CAROLINA) está en el texto como palabras enteras."""
    return bool(nombre) and re.search(rf"\b{re.escape(norm(nombre))}\b", norm(texto)) is not None


def parroquia_en(texto: str) -> str:
    k = norm(texto)
    for p in sorted(PARROQUIAS, key=len, reverse=True):
        if re.search(rf"\b{p}\b", k):
            return p
    if re.search(r"\bCAROLINA\b", k):
        return "LA CAROLINA"
    if re.search(r"\bESPERANZA\b", k):
        return "LA ESPERANZA"
    return ""


def texto_word(ruta: str | Path) -> str:
    """Texto de un .docx (párrafos y celdas de tablas), una línea por párrafo."""
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(ruta) as z:
        cuerpo = ET.fromstring(z.read("word/document.xml"))
    lineas = []
    for p in cuerpo.iter(w + "p"):
        t = "".join(x.text or "" for x in p.iter(w + "t")).strip()
        if t:
            lineas.append(t)
    return "\n".join(lineas)


# ====================================================================== lo que se sabe del convenio
@dataclass
class DatosConvenio:
    convenio: str = ""
    parroquia: str = ""                 # sin tildes: AMBUQUI, LA CAROLINA…
    modalidad: str = "A"                # B = la Prefectura (GPI) contrata
    desde: int = 0
    hasta: int = 0
    codigos: list[str] = field(default_factory=list)
    obras: list[str] = field(default_factory=list)          # nombres de obra, como están escritos
    palabras: list[str] = field(default_factory=list)       # para buscar
    origen: dict = field(default_factory=dict)              # palabra/código -> de dónde salió
    avisos: list[str] = field(default_factory=list)


def _anio(v) -> int:
    if isinstance(v, (_dt.date, _dt.datetime)):
        return v.year
    m = _ANIO.search(str(v or ""))
    return int(m.group(1)) if m else 0


def _leerExcel(ruta: Path) -> dict:
    from salida.informe_cierre import leerMaestro
    return leerMaestro(ruta)


def datosDelConvenio(excel: str | Path | None, word: str | Path | None,
                     hoy: _dt.date | None = None) -> DatosConvenio:
    """Lee el Excel REGISTRO MAESTRO y/o el informe Word del convenio y arma la búsqueda."""
    d = DatosConvenio()
    hoy = hoy or _dt.date.today()
    textos: list[tuple[str, str]] = []          # (de dónde, texto)
    anios: list[int] = []
    fechas_fin: list[int] = []
    if excel:
        try:
            m = _leerExcel(Path(excel))
        except Exception as e:  # noqa: BLE001  se avisa y se sigue con el Word
            d.avisos.append(f"No se pudo leer el Excel ({type(e).__name__}: {e}).")
            m = None
        if m:
            d.convenio = str(m.get("convenio") or "").strip()
            d.modalidad = m.get("modalidad") or "A"
            textos += [("Excel: beneficiario", str(m.get("beneficiario") or "")),
                       ("Excel: objeto del convenio", str(m.get("objeto") or ""))]
            anios += [_anio(m.get("suscripcion")), _anio(d.convenio)]
            for p in m.get("procesos") or []:
                if p.get("codigo"):
                    textos.append(("Excel: PROCESOS_OBRAS", str(p["codigo"])))
                if p.get("objeto"):
                    textos.append(("Excel: PROCESOS_OBRAS", str(p["objeto"])))
                    d.obras.append(str(p["objeto"]).strip())
                    d.origen.setdefault(d.obras[-1], "Excel: PROCESOS_OBRAS")
                fechas_fin.append(_anio(p.get("fecha")))
            for e in m.get("linea") or []:
                fechas_fin.append(_anio(e.get("fecha")))
                textos.append(("Excel: LINEA_TIEMPO", str(e.get("evento") or "")))
            for o in m.get("observaciones") or []:
                textos.append(("Excel: OBSERVACIONES", str(o.get("texto") or "")))
    if word:
        try:
            tw = texto_word(word)
            textos.append(("Word", tw))
            if not d.convenio:
                mc = _NUMERO.search(tw)
                if mc:
                    d.convenio = re.sub(r"\s", "", mc.group(1)).upper()
                    anios.append(_anio(d.convenio))
            if "GPI" in d.convenio.upper():
                d.modalidad = "B"
        except Exception as e:  # noqa: BLE001
            d.avisos.append(f"No se pudo leer el Word ({type(e).__name__}: {e}).")

    # el número del convenio también está en el nombre de la carpeta (78-PSM-2020_LA_CAROLINA) y puede
    # aparecer otro en el Word: se busca desde el año más antiguo de todos
    def numeros(t: str) -> list[str]:
        return [re.sub(r"\s", "", m).upper() for m in _NUMERO.findall(t.replace("_", " "))]

    def cabeza(n: str) -> str:
        return n.split("-")[0].lstrip("0")
    de_carpeta: list[str] = []
    for ruta in (excel, word):
        if ruta:
            for parte in [Path(ruta).name] + [x.name for x in list(Path(ruta).parents)[:3]]:
                de_carpeta += [n for n in numeros(parte) if n not in de_carpeta]
    if not d.convenio and de_carpeta:
        d.convenio = de_carpeta[0]
    propios = {cabeza(n) for n in de_carpeta + ([d.convenio] if d.convenio else [])}
    otros = list(de_carpeta)
    for de, t in textos:                     # del Word, solo el mismo número (puede citar otros convenios)
        if de == "Word":
            otros += [n for n in numeros(t) if cabeza(n) in propios]
    anios += [_anio(n) for n in otros]
    if d.convenio:
        mismo = sorted({n for n in otros if cabeza(n) == cabeza(d.convenio) and n != d.convenio.upper()})
        ajeno = sorted({n for n in de_carpeta if cabeza(n) != cabeza(d.convenio)})
        if mismo:
            d.avisos.append(f"El Excel dice {d.convenio} y la carpeta o el Word dicen {', '.join(mismo)}: "
                            "se busca desde el año más antiguo.")
        if ajeno:
            d.avisos.append(f"El Excel es del convenio {d.convenio} pero la carpeta es {', '.join(ajeno)}: "
                            "revise que sea el Excel de este convenio.")

    # parroquia: primero el beneficiario, luego lo demás
    for _, t in textos:
        d.parroquia = parroquia_en(t)
        if d.parroquia:
            break
    if not d.parroquia:
        d.avisos.append("No encontré la parroquia del convenio: escríbala.")

    # códigos de proceso ya conocidos
    for de, t in textos:
        for c in codigos_en(t):
            if clave_codigo(c) not in {clave_codigo(x) for x in d.codigos}:
                d.codigos.append(c)
                d.origen.setdefault(c, de)
    anios += [_anio(c) for c in d.codigos]

    # obras nombradas en el Word / Excel (aunque no tengan código)
    for de, t in textos:
        for mo in _OBRA.finditer(t):
            frase = re.sub(r"\s+", " ", mo.group(0)).strip(" ,")
            frase = re.split(r"(?i)\b(?:por un monto|por el valor|con un presupuesto|mediante|según|"
                             r"conforme|con c[oó]digo|proceso|contrato)\b", frase)[0].strip(" ,")
            if len(fichas(frase)) >= 2 and not any(parecido(frase, o) >= 0.8 for o in d.obras):
                d.obras.append(frase)
                d.origen.setdefault(frase, de)

    # palabras: las de las obras que más se repiten (sin la parroquia ni palabras de relleno)
    cuenta: dict[str, int] = {}
    nombre_parr = set(d.parroquia.split())
    for o in d.obras:
        for w in fichas(o) - nombre_parr:
            cuenta[w] = cuenta.get(w, 0) + 1
    ordenadas = sorted(cuenta, key=lambda w: (-cuenta[w], w))
    d.palabras = ["PRESUPUESTO PARTICIPATIVO"] + ordenadas[:14]
    for w in d.palabras:
        d.origen.setdefault(w, "nombres de las obras" if w in cuenta else "fija")

    validos = [a for a in anios if 2010 <= a <= hoy.year]
    d.desde = min(validos) if validos else max(hoy.year - 6, 2015)
    fin = [a for a in fechas_fin if d.desde <= a <= hoy.year]
    d.hasta = min(hoy.year, max(fin + [d.desde]) + 1)
    if not validos:
        d.avisos.append("No encontré el año del convenio: revise «Desde».")
    return d


# ====================================================================== consultas al portal
AGENTE = "GADM-Ibarra-MatrizPP/1.0"   # el mismo que usa la MatrizPP
CORTE_SIN_CONEXION = 3               # si las primeras 3 consultas no llegan por ningún camino, se para


def _sistema32(nombre: str) -> str | None:
    if os.name != "nt":
        return None
    ruta = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / nombre
    return str(ruta) if ruta.exists() else None


def _curl(url: str, timeout: float = 25) -> tuple[int, bytes]:
    """curl.exe de Windows (usa los certificados de Windows): (código HTTP, contenido)."""
    from utilidades.sin_consola import ejecutar
    exe = _sistema32("curl.exe")
    if not exe:
        raise OSError("no hay curl.exe en Windows")
    r = ejecutar([exe, "-sS", "-L", "--max-time", str(int(timeout)), "-H", f"User-Agent: {AGENTE}",
                  "-H", "Accept: application/json", "-w", "\n%{http_code}", url], timeout=timeout + 10)
    if r.returncode != 0:
        raise OSError("curl: " + (r.stderr or b"").decode("utf-8", "replace").strip()[:200])
    cuerpo, _, codigo = (r.stdout or b"").rpartition(b"\n")
    return int(codigo.strip() or 0), cuerpo


_PS = ("$ProgressPreference='SilentlyContinue'; [Console]::OutputEncoding=[Text.Encoding]::UTF8; "
       "try { [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12 } catch {}; "
       "try { $r=Invoke-WebRequest -UseBasicParsing -TimeoutSec __T__ -Uri '__URL__' "
       "-Headers @{'User-Agent'='__UA__'; 'Accept'='application/json'}; Write-Output '200'; Write-Output $r.Content } "
       "catch { $c=0; try { $c=[int]$_.Exception.Response.StatusCode } catch {}; "
       "if ($c -gt 0) { Write-Output $c } else { Write-Output ('ERR ' + $_.Exception.Message) } }")


def _powershell(url: str, timeout: float = 25) -> tuple[int, bytes]:
    """PowerShell de Windows (usa el proxy y los certificados de Windows, como el navegador)."""
    from utilidades.sin_consola import ejecutar
    exe = _sistema32(r"WindowsPowerShell\v1.0\powershell.exe")
    if not exe:
        raise OSError("no hay PowerShell en Windows")
    orden = (_PS.replace("__T__", str(int(timeout))).replace("__URL__", url.replace("'", "''"))
             .replace("__UA__", AGENTE))
    r = ejecutar([exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", orden],
                 timeout=timeout + 20)
    salida = (r.stdout or b"").lstrip(b"\xef\xbb\xbf")
    primera, _, resto = salida.partition(b"\n")
    primera = primera.strip().decode("utf-8", "replace")
    if primera.startswith("ERR"):
        raise OSError("PowerShell: " + primera[4:204])
    if not primera.isdigit():
        raise OSError("PowerShell no respondió: " + (r.stderr or b"").decode("utf-8", "replace").strip()[:200])
    return int(primera), resto


def _texto_error(e: BaseException) -> str:
    motivo = getattr(e, "reason", None)
    if motivo is not None and not isinstance(e, urllib.error.HTTPError):
        e = motivo if isinstance(motivo, BaseException) else e
    txt = f"{type(e).__name__}: {e}"
    if "CERTIFICATE" in txt.upper() or "SSL" in type(e).__name__.upper():
        txt = "Certificado de seguridad del portal no reconocido (" + txt + ")"
    return txt[:300]


class Cliente:
    """Pide al portal por el camino que funcione en esa PC: Python (urllib); si no llega, curl.exe y
    PowerShell de Windows, que usan el proxy y los certificados del sistema como el navegador. Nunca se
    apaga la revisión del certificado. Se anota el error real de cada camino (para el usuario y el log)."""

    def __init__(self, carpeta: Path, abrir=urllib.request.urlopen, ahora=time.time, externos=None):
        self.crudo = Path(carpeta) / "crudo"
        self.crudo.mkdir(parents=True, exist_ok=True)
        self._ahora = ahora
        self._ultimo = 0.0
        self.errores: list[str] = []          # URLs que no se pudieron consultar
        self.detalles: list[str] = []         # el error real de cada camino (sin repetir)
        self.consultas = 0
        self.llegaron = 0                     # respuestas del portal (aunque sean 400/404)
        self.sin_conexion = False
        caminos = [("Python", self._urllib)]
        caminos += list(externos) if externos is not None else (
            [("curl de Windows", _curl), ("PowerShell de Windows", _powershell)] if os.name == "nt" else [])
        self._caminos = caminos
        self._abrir = abrir
        self.camino = ""                      # el que funcionó la última vez

    def _urllib(self, url: str, timeout: float = 20) -> tuple[int, bytes]:
        req = urllib.request.Request(url, headers={"User-Agent": AGENTE, "Accept": "application/json"})
        try:
            with self._abrir(req, timeout=timeout) as r:
                return int(getattr(r, "status", 200) or 200), r.read()
        except urllib.error.HTTPError as e:
            if e.code in (400, 404, 429):
                if e.code == 429:
                    self._reintentar = int(e.headers.get("Retry-After", "30") or 30)
                return e.code, b""
            raise

    def _anotar(self, txt: str) -> None:
        if txt not in self.detalles and len(self.detalles) < 12:
            self.detalles.append(txt)

    def _intentar(self, url: str) -> tuple[int, bytes] | None:
        """Prueba los caminos, empezando por el que ya funcionó. None = ninguno llegó."""
        orden = sorted(self._caminos, key=lambda c: c[0] != self.camino)
        for nombre, fn in orden:
            try:
                codigo, cuerpo = fn(url)
            except Exception as e:  # noqa: BLE001  red caída, certificado, proxy, portal que no contesta
                self._anotar(f"{nombre}: {_texto_error(e)}")
                continue
            if codigo == 200 or codigo in (400, 404, 429):
                self.camino = nombre
                return codigo, cuerpo
            self._anotar(f"{nombre}: el portal respondió HTTP {codigo}")
        return None

    def pedir(self, params: dict, renovar: bool, detener=lambda: False, endpoint: str = "search_ocds") -> dict:
        nombre = re.sub(r"[^A-Za-z0-9_.-]", "_", "_".join(f"{k}-{v}" for k, v in sorted(params.items())))
        if endpoint != "search_ocds":
            nombre = endpoint + "_" + nombre
        archivo = self.crudo / f"{nombre[:150]}.json"
        if archivo.exists() and not (renovar and self._ahora() - archivo.stat().st_mtime > 86400):
            try:
                return json.loads(archivo.read_text(encoding="utf-8"))
            except (ValueError, OSError):
                pass
        if detener():
            return {"_error": "detenido"}
        if self.sin_conexion:
            self.errores.append("")
            return {"_error": "sin conexión"}
        url = BASE + endpoint + "?" + urllib.parse.urlencode(params)
        intentos = 3 if self.llegaron else (2 if not self.errores else 1)   # sin señal del portal: no insistir
        for intento in range(intentos):
            espera = ESPERA - (time.time() - self._ultimo)
            if espera > 0:
                time.sleep(espera)
            self._ultimo = time.time()
            self.consultas += 1
            self._reintentar = 0
            r = self._intentar(url)
            if r is not None:
                codigo, cuerpo = r
                self.llegaron += 1
                if codigo in (400, 404):
                    return {"_error": codigo}
                if codigo == 429:
                    for _ in range((self._reintentar or 30) * 4):
                        if detener():
                            return {"_error": "detenido"}
                        time.sleep(0.25)
                    continue
                try:
                    datos = json.loads(cuerpo.decode("utf-8-sig"))
                except ValueError:
                    self._anotar("El portal respondió algo que no son datos: "
                                 + cuerpo[:120].decode("utf-8", "replace").replace("\n", " "))
                    continue
                try:
                    archivo.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
                except OSError as e:          # no se pudo guardar la copia: igual se usa lo que llegó
                    self._anotar(f"No se pudo guardar la copia en {self.crudo} ({e})")
                return datos
            if intento + 1 < intentos:
                for _ in range(8 * (intento + 1)):
                    if detener():
                        return {"_error": "detenido"}
                    time.sleep(0.25)
        self.errores.append(url)
        if self.llegaron == 0 and len(self.errores) >= CORTE_SIN_CONEXION:
            self.sin_conexion = True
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


def _monto(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def proceso_de(p: dict) -> dict:
    titulo = str(_campo(p, "title"))
    ocid = str(_campo(p, "ocid", "id"))
    cods = codigos_en(titulo) or codigos_en(ocid)
    return {"ocid": ocid, "codigo": cods[0] if cods else "", "titulo": titulo,
            "descripcion": str(_campo(p, "description")), "fecha": str(_campo(p, "date"))[:10],
            "monto": _monto(_campo(p, "amount", "budget")), "comprador": str(_campo(p, "buyerName", "buyer")),
            "proveedor": str(_campo(p, "single_provider", "suppliers")),
            "tipo": str(_campo(p, "internal_type", "method")), "estado": str(_campo(p, "status")),
            # el título suele ser solo el código (CDC-GADPRLC-2022-001-114721): la obra está en la descripción
            "objeto": str(_campo(p, "description")) if (not titulo.strip() or codigos_en(titulo)
                                                         or len(fichas(titulo)) <= 1) else titulo}


def consultas(d: DatosConvenio) -> list[dict]:
    """Lista de consultas (año, palabra, comprador) para el convenio."""
    out: list[dict] = []
    vistos: set = set()

    def poner(anio, buscar, comprador, motivo):
        k = (anio, norm(buscar), str(comprador).upper())
        if buscar and k not in vistos:
            vistos.add(k)
            q = {"year": anio, "search": buscar, "page": 1}
            if comprador:
                q["buyer"] = comprador
            out.append({"params": q, "motivo": motivo})

    for c in d.codigos:                       # el código basta: se busca en su año, sin comprador
        a = _anio(c) or d.desde
        poner(a, c, "", "código del convenio")
    compradores = []
    if d.parroquia:
        compradores.append((d.parroquia, "GAD parroquial"))
        con_tilde = PARROQUIAS.get(d.parroquia, d.parroquia)
        if con_tilde != d.parroquia:          # por si el portal guarda «AMBUQUÍ» con tilde
            compradores.append((con_tilde, "GAD parroquial"))
    if d.modalidad == "B":
        compradores.append(("IMBABURA", "Prefectura"))
    for anio in range(d.desde, d.hasta + 1):
        for comp, quien in compradores:
            for w in d.palabras:
                poner(anio, w, comp, f"{w.lower()} en {quien}")
        if d.parroquia:                       # lo que el Municipio contrató en esa parroquia
            poner(anio, PARROQUIAS.get(d.parroquia, d.parroquia), "IBARRA", "parroquia en el Municipio")
    return out


def _nivel(proc: dict, d: DatosConvenio, codigos_conv: set[str], compradores_ok: set[str]) -> tuple[str, float, str]:
    if proc["codigo"] and clave_codigo(proc["codigo"]) in codigos_conv:
        return DEL_CONVENIO, 1.0, ""
    texto = proc["titulo"] + " " + proc["descripcion"]
    mejor, obra = 0.0, ""
    quitar = frozenset(norm(d.parroquia).split())
    proc["coinciden"] = []
    for o in d.obras:
        v, hit = coincidencias(o, texto, quitar)
        if v > mejor:
            mejor, obra, proc["coinciden"] = v, o, hit
    comp = norm(proc["comprador"])
    del_parr = comp in compradores_ok if compradores_ok else _tiene(d.parroquia, comp)
    puntos = mejor + (0.15 if del_parr else 0) + (0.1 if _tiene(d.parroquia, texto) else 0)
    if puntos >= 0.6:
        n = MUY_PROBABLE
    elif puntos >= 0.35:
        n = POSIBLE
    else:
        n = POCO
    return n, round(min(puntos, 0.99), 2), obra


# ====================================================================== estado de cada proceso
def _release(d):
    """La ficha OCDS del proceso dentro de lo que devuelve el portal (record, releases o la ficha sola)."""
    if isinstance(d, dict):
        if isinstance(d.get("compiledRelease"), dict):
            return d["compiledRelease"]
        if "tender" in d or "awards" in d or "contracts" in d:
            return d
        for k in ("records", "releases", "data", "results"):
            v = d.get(k)
            if isinstance(v, list) and v:
                for x in reversed(v):
                    r = _release(x)
                    if r:
                        return r
            elif isinstance(v, dict):
                r = _release(v)
                if r:
                    return r
    elif isinstance(d, list):
        for x in reversed(d):
            r = _release(x)
            if r:
                return r
    return None


def _fecha(v) -> str:
    m = re.match(r"(\d{4})-(\d\d)-(\d\d)", str(v or ""))
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else ""


def _usd(v) -> str:
    try:
        return f"${float((v or {}).get('amount')):,.2f}"
    except (TypeError, ValueError, AttributeError):
        return ""


SIN_ACTA_EN_DATOS = "El acta no viene en los datos abiertos: confírmela en el portal con el código."


def estado_de(rel: dict | None, estado_busqueda: str = "") -> dict:
    """Etapa del proceso con los datos abiertos (OCDS) del SERCOP: adjudicación, contrato y si se terminó.
    Los datos abiertos NO traen los documentos (el acta): lo de «acta» es lo que se deduce del contrato."""
    out = {"etapa": "", "adjudicado": "", "contrato": "", "acta": ""}
    if not rel:
        txt = {"complete": "Cerrado", "active": "En curso", "cancelled": "Cancelado",
               "unsuccessful": "Desierto"}.get(str(estado_busqueda).lower(), estado_busqueda)
        out["etapa"] = (txt + " (sin detalle)").strip() if txt else "Sin detalle del portal"
        out["acta"] = SIN_ACTA_EN_DATOS
        return out
    t = rel.get("tender") or {}
    premios = [a for a in rel.get("awards") or [] if str(a.get("status") or "active") != "cancelled"]
    contratos = rel.get("contracts") or []
    if premios:
        a = premios[-1]
        quien = ", ".join(str(x.get("name") or "") for x in a.get("suppliers") or [] if x.get("name"))
        out["adjudicado"] = " ".join(x for x in ["Sí", ("a " + quien) if quien else "", _usd(a.get("value")),
                                                 ("el " + _fecha(a.get("date"))) if _fecha(a.get("date")) else ""] if x)
    else:
        out["adjudicado"] = "No"
    if contratos:
        k = contratos[-1]
        per = k.get("period") or {}
        partes = [("firmado el " + _fecha(k.get("dateSigned"))) if _fecha(k.get("dateSigned")) else "registrado",
                  _usd(k.get("value")), ("plazo hasta " + _fecha(per.get("endDate"))) if _fecha(per.get("endDate")) else ""]
        out["contrato"] = "Sí, " + ", ".join(x for x in partes if x)
    estados_k = {str(k.get("status") or "").lower() for k in contratos}
    st = str(t.get("status") or estado_busqueda or "").lower()
    if "terminated" in estados_k:
        out["etapa"] = "Terminado (contrato cerrado)"
        out["acta"] = ("Probablemente sí: el SERCOP da el contrato por terminado, lo que suele pasar después del "
                       "acta de entrega-recepción. " + SIN_ACTA_EN_DATOS)
    elif "active" in estados_k or contratos:
        out["etapa"] = "En ejecución (contrato firmado)"
        out["acta"] = "Todavía no según el SERCOP: el contrato sigue en ejecución."
    elif st in ("cancelled", "withdrawn"):
        out["etapa"], out["acta"] = "Cancelado", "No aplica"
    elif st == "unsuccessful":
        out["etapa"], out["acta"] = "Desierto", "No aplica"
    elif premios:
        out["etapa"] = "Adjudicado (sin contrato publicado)"
        out["acta"] = "Todavía no: no hay contrato publicado."
    elif st in ("active", "planning", "planned"):
        out["etapa"], out["acta"] = "En curso (sin adjudicar)", "Todavía no"
    elif st == "complete":
        out["etapa"] = "Cerrado sin adjudicación publicada"
        out["acta"] = SIN_ACTA_EN_DATOS
    else:
        out["etapa"] = st or "Sin estado"
        out["acta"] = SIN_ACTA_EN_DATOS
    return out


def relacion(proc: dict, d: "DatosConvenio") -> str:
    """Por qué se relaciona: lo que dicen sus documentos y lo que dice el SERCOP."""
    if proc.get("nivel") == DEL_CONVENIO:
        de = d.origen.get(next((c for c in d.codigos if clave_codigo(c) == clave_codigo(proc["codigo"])), ""), "")
        return f"Mismo código que en sus documentos ({de or 'Excel/Word'})."
    if not proc.get("obra"):
        return "No se parece a ninguna obra de sus documentos; salió por la búsqueda."
    de = d.origen.get(proc["obra"], "")
    txt = (f"En sus documentos{f' ({de})' if de else ''}: «{proc['obra']}». "
           f"En el SERCOP: «{proc.get('objeto') or proc['descripcion']}».")
    if proc.get("coinciden"):
        txt += " Coinciden: " + ", ".join(w.lower() for w in proc["coinciden"]) + "."
    return txt


def buscarProcesos(d: DatosConvenio, carpeta_cache: str | Path, abrir=urllib.request.urlopen,
                   avance=lambda t: None, detener=lambda: False, hoy: _dt.date | None = None,
                   externos=None) -> dict:
    """Consulta el portal y devuelve los procesos ordenados del más seguro al menos seguro."""
    hoy = hoy or _dt.date.today()
    cli = Cliente(Path(carpeta_cache), abrir, externos=externos)
    qs = consultas(d)
    encontrados: dict[str, dict] = {}
    detenido = False
    for i, q in enumerate(qs, 1):
        if detener():
            detenido = True
            break
        p = q["params"]
        avance(f"Consultando el SERCOP {i} de {len(qs)}: {p['year']}, {q['motivo']} "
               f"({len(encontrados)} procesos)")
        pagina, paginas = 1, 1
        while pagina <= min(paginas, MAX_PAGINAS):
            r = cli.pedir({**p, "page": pagina}, renovar=p["year"] == hoy.year, detener=detener)
            if cli.sin_conexion:
                break
            if isinstance(r, dict) and "_error" in r:
                detenido = detenido or r["_error"] == "detenido"
                break
            filas = lista_de(r)
            if isinstance(r, dict):
                try:
                    paginas = int(r.get("pages") or paginas)
                except (TypeError, ValueError):
                    pass
            for x in filas:
                proc = proceso_de(x)
                k = proc["ocid"] or proc["codigo"] or proc["titulo"]
                if k not in encontrados:
                    proc["palabra"] = q["motivo"]
                    encontrados[k] = proc
            if not filas:
                break
            pagina += 1
        if detenido or cli.sin_conexion:
            break

    codigos_conv = {clave_codigo(c) for c in d.codigos}
    # comprador seguro = el de los procesos con el mismo código (sirve para Salinas, San Antonio…)
    compradores_ok = {norm(p["comprador"]) for p in encontrados.values()
                      if p["codigo"] and clave_codigo(p["codigo"]) in codigos_conv and p["comprador"]}
    if compradores_ok and d.parroquia not in AMBIGUAS:
        compradores_ok |= {norm(p["comprador"]) for p in encontrados.values()
                           if _tiene(d.parroquia, p["comprador"])}
    procesos = []
    for proc in encontrados.values():
        nivel, puntos, obra = _nivel(proc, d, codigos_conv, compradores_ok)
        comp = norm(proc["comprador"])
        nota = ""
        if nivel != DEL_CONVENIO:
            seguro = comp in compradores_ok or "IBARRA" in comp or "IMBABURA" in comp
            if not seguro:
                if not _tiene(d.parroquia, comp):
                    continue                      # otro comprador de otra parte del país
                if d.parroquia in AMBIGUAS:
                    if compradores_ok:
                        continue                  # otra parroquia con el mismo nombre
                    nota = "Compruebe que el comprador sea de Ibarra (hay otra parroquia con ese nombre)."
            if "IBARRA" in comp and "PARROQUIAL" not in comp and nivel == POCO:
                continue                          # del Municipio y sin parecido a las obras
        proc.update(nivel=nivel, puntos=puntos, obra=obra, nota=nota,
                    en_excel="Sí" if proc["codigo"] and clave_codigo(proc["codigo"]) in codigos_conv else "No")
        procesos.append(proc)
    procesos.sort(key=lambda p: (ORDEN_NIVEL[p["nivel"]], -p["puntos"], p["fecha"]))

    # estado de cada uno (adjudicado, contrato, terminado): la ficha completa del proceso
    fallas = 0                                # si el portal no da fichas, no se insiste
    for i, proc in enumerate(procesos, 1):
        proc["relacion"] = relacion(proc, d)
        rel = None
        if proc["ocid"] and i <= MAX_ESTADOS and fallas < 3 and not (detenido or cli.sin_conexion or detener()):
            avance(f"Revisando el estado de cada proceso: {i} de {min(len(procesos), MAX_ESTADOS)}")
            rr = cli.pedir({"ocid": proc["ocid"]}, renovar=True, detener=detener, endpoint="record")
            detenido = detenido or (isinstance(rr, dict) and rr.get("_error") == "detenido")
            rel = None if (isinstance(rr, dict) and "_error" in rr) else _release(rr)
            fallas = 0 if rel else fallas + 1
        proc.update(estado_de(rel, proc["estado"]))
    hallados = {clave_codigo(p["codigo"]) for p in procesos if p["codigo"]}
    no_hallados = [c for c in d.codigos if clave_codigo(c) not in hallados]
    return {"procesos": procesos, "no_hallados": no_hallados, "consultas": len(qs),
            "a_internet": cli.consultas, "errores": len(cli.errores), "detenido": detenido,
            "sin_conexion": cli.sin_conexion, "detalle_errores": list(cli.detalles), "camino": cli.camino,
            "llegaron": cli.llegaron}


# ====================================================================== Excel
def guardarExcel(d: DatosConvenio, r: dict, carpeta: str | Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "PROCESOS SERCOP"
    azul = PatternFill("solid", fgColor="1F4E78")
    colores = {DEL_CONVENIO: "C6EFCE", MUY_PROBABLE: "E2EFDA", POSIBLE: "FFF2CC", POCO: "EDEDED"}
    cab = [("Qué tan seguro", 22), ("Código", 26), ("Objeto en el SERCOP", 60),
           ("Por qué se relaciona con el convenio", 70), ("Etapa en el SERCOP", 24), ("¿Adjudicado?", 40),
           ("¿Contrato?", 40), ("¿Acta de entrega-recepción?", 45), ("Fecha", 11), ("Monto (USD)", 14),
           ("Comprador", 40), ("Proveedor", 30), ("Tipo", 22), ("¿Está en su Excel?", 12),
           ("Cómo se encontró", 30), ("Nota", 40), ("PDF bajados que sirven (en 01_HABILITANTES)", 50)]
    ws.append([f"PROCESOS DEL SERCOP - CONVENIO {d.convenio or ''}".strip()])
    ws.append([f"Parroquia {PARROQUIAS.get(d.parroquia, d.parroquia) or '¿?'}, años {d.desde} a {d.hasta}. "
               "Datos públicos del portal de compras (datos abiertos). Verde = mismo código que su Excel o "
               "Word; amarillo = posible; gris = poco probable. Los datos abiertos no traen los documentos: "
               "el acta se confirma en el portal con el código."])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([])
    ws.append([c for c, _ in cab])
    for j, (_, ancho) in enumerate(cab, 1):
        ws.column_dimensions[get_column_letter(j)].width = ancho
        c = ws.cell(4, j)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), azul
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for p in r["procesos"]:
        ws.append([p["nivel"], p["codigo"] or p["ocid"], p.get("objeto") or p["descripcion"],
                   p.get("relacion", ""), p.get("etapa", ""), p.get("adjudicado", ""), p.get("contrato", ""),
                   p.get("acta", ""), p["fecha"], p["monto"], p["comprador"], p["proveedor"], p["tipo"],
                   p["en_excel"], p["palabra"], p["nota"], "\n".join(p.get("pdf_sirven") or [])])
        fila = ws.max_row
        ws.cell(fila, 1).fill = PatternFill("solid", fgColor=colores[p["nivel"]])
        ws.cell(fila, 10).number_format = '#,##0.00'
        for j in (3, 4, 6, 7, 8, 16, 17):
            ws.cell(fila, j).alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cab))}{max(ws.max_row, 4)}"

    w2 = wb.create_sheet("NO ENCONTRADOS")
    w2.append(["Códigos de su Excel o Word que el SERCOP no devolvió"])
    w2["A1"].font = Font(bold=True)
    w2.append(["Código", "Dónde aparece"])
    for c in r["no_hallados"]:
        w2.append([c, d.origen.get(c, "")])
    if not r["no_hallados"]:
        w2.append(["(todos aparecieron)"])
    w2.column_dimensions["A"].width, w2.column_dimensions["B"].width = 30, 40

    w3 = wb.create_sheet("CÓMO SE BUSCÓ")
    filas = [("Convenio", d.convenio), ("Parroquia", PARROQUIAS.get(d.parroquia, d.parroquia)),
             ("Modalidad", "B (Prefectura)" if d.modalidad == "B" else "A (GAD parroquial)"),
             ("Años", f"{d.desde} a {d.hasta}"), ("Consultas", r["consultas"]),
             ("Pedidas a internet (lo demás ya estaba guardado)", r["a_internet"]),
             ("Consultas sin respuesta", r["errores"]),
             ("Cómo se conectó al portal", r.get("camino") or ("todo estaba guardado" if not r["a_internet"]
                                                               else "no se pudo conectar")),
             *[("Error al conectar", t) for t in r.get("detalle_errores", [])],
             ("Búsqueda completa", "No, se detuvo" if r["detenido"] else
              ("No, no hubo conexión con el portal" if r.get("sin_conexion") else "Sí")),
             ("Fecha", _dt.datetime.now().strftime("%d/%m/%Y %H:%M"))]
    for f in filas:
        w3.append(list(f))
    w3.append([])
    w3.append(["Palabra o código", "De dónde salió"])
    for w in d.codigos + d.palabras:
        w3.append([w, d.origen.get(w, "escrita por usted")])
    w3.append([])
    w3.append(["Obras que se usaron para comparar"])
    for o in d.obras:
        w3.append([o])
    w3.column_dimensions["A"].width, w3.column_dimensions["B"].width = 48, 60

    nombre = re.sub(r'[\\/:*?"<>|]', "-", d.convenio or "CONVENIO")
    destino = Path(carpeta) / f"{nombre}_PROCESOS_SERCOP.xlsx"
    for n in range(1, 20):
        try:
            wb.save(destino)
            return destino
        except PermissionError:   # está abierto en Excel
            destino = Path(carpeta) / f"{nombre}_PROCESOS_SERCOP ({n + 1}).xlsx"
    wb.save(destino)
    return destino
