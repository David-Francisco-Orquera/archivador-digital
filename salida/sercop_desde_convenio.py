"""Procesos del SERCOP que se pudieron pagar con un convenio, a partir SOLO del convenio
(pedido de David 2026-12-28).

La búsqueda del 18/12 parte del Excel REGISTRO MAESTRO y del informe Word. Aquí basta el PDF del
convenio: de él salen
  - la FECHA de suscripción: lo contratado antes no se pudo pagar con ese convenio,
  - la PARROQUIA, que es la entidad contratante (su GAD parroquial; la Prefectura si es GPI),
  - el monto, el plazo y las obras que nombra, para ordenar los procesos del más al menos probable.
Se piden todos los procesos de esa entidad desde ese año, no solo los que se parecen a una obra.
Las consultas, la memoria de lo ya bajado y la etapa de cada proceso son las de sercop_convenio.py.
Lo que no se encuentra queda vacío y se avisa: nunca se inventa.
"""
from __future__ import annotations

import datetime as _dt
import re
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path

from extraccion.metadatos import _anioEnLetras, _numeroEnLetras
from salida import sercop_convenio as S
from salida.paquete_cierre import valorMonto

MAX_BUSCAR = 60                    # hojas que se leen buscando dónde empieza el convenio
MAX_HOJAS = 16                     # hojas del convenio desde su inicio
BLOQUE = 6                         # hojas que se leen de una vez
ANIOS_DESPUES = 3                  # años que se buscan después de la firma (se puede cambiar)
IVA = 1.15

MESES = {m: i for i, m in enumerate(
    "ENERO FEBRERO MARZO ABRIL MAYO JUNIO JULIO AGOSTO SEPTIEMBRE OCTUBRE NOVIEMBRE DICIEMBRE".split(), 1)}
MESES["SETIEMBRE"] = 9
_MES = "(" + "|".join(MESES) + ")"

# palabras con las que se pide todo lo de la entidad: el portal exige una palabra en cada consulta
AMPLIAS = ("CONSTRUCCION MEJORAMIENTO MANTENIMIENTO REHABILITACION READECUACION TERMINACION ADOQUINADO "
           "INFRAESTRUCTURA OBRAS CONTRATACION ADQUISICION SERVICIO MAQUINARIA MATERIALES ESTUDIOS "
           "FISCALIZACION COMUNIDAD PARROQUIA BARRIO").split()
PREFIJOS = ["MCO", "CDC", "COTO", "SIE", "LICO"]

# lo que es obra (o va con una obra): si no se parece a ninguna obra del convenio, igual es posible
_DE_OBRA = re.compile(r"\b(CONSTRUC|MEJORAMIENTO|REHABILITA|AMPLIACION|MANTENIMIENTO|READECUA|ADECUA|TERMINACION|"
                      r"CULMINACION|REMODELA|ADOQUIN|ASFALT|EMPEDRAD|LASTRAD|CERRAMIENTO|CUBIERTA|CANCHA|"
                      r"ESTADIO|PARQUE|PLAZA|ACERA|BORDILLO|ALCANTARILL|AGUA POTABLE|RIEGO|VIA\b|VIAL|CAMINO|"
                      r"PUENTE|MURO|GRADERIO|BATERIA|CASA COMUNAL|OBRA|INFRAESTRUCTURA|MAQUINARIA|EXCAVADORA|"
                      r"ILUMINACION|FISCALIZA|ESTUDIO)")
# nombres de obra en el convenio, además de los verbos de sercop_convenio
_OBRA_MAS = re.compile(r"(?i)\b(?:CONTRATACI[OÓ]N\s+DE|APERTURA\s+DE|ALQUILER\s+DE|ILUMINACI[OÓ]N\s+DE|"
                       r"ELABORACI[OÓ]N\s+DE\s+(?:LOS\s+)?ESTUDIOS)\b[^.;:\n]{8,200}")
_CORTE = re.compile(r"(?i)\b(?:por un monto|por el valor|por un valor|con un presupuesto|mediante|seg[uú]n|conforme|"
                    r"con c[oó]digo|de conformidad|de acuerdo|cl[aá]usula|para lo cual|en calidad|"
                    r"d[oó]lares|USD|comparecientes|comparecen|bajo la modalidad|promoviendo|caso contrario|"
                    r"misma? que|permitir[aá]|se comprometen?|es compromiso|que se transfer|y se\s+\w+)\b|[$»”]")
_LEGAL = re.compile(r"\b(LEY|LEYES|ARTICULO|DERECHOS?|COMPETENCIAS?|CONSTITUCION|COOTAD|PLANIFICACION|DESARROLLO JUSTO|"
                    r"BUEN VIVIR|POLITICAS?|NORMATIVA|REGLAMENTO|INSTITUCIONES|CIUDADANOS|ESTADO)\b")
_SIN_CLAUSULA = re.compile(r"BASE LEGAL|FUNDAMENT|NORMATIVA|MARCO (?:LEGAL|JURIDICO)|CONTROVERSIA|TERMINACION|"
                           r"DOMICILIO|JURISDICCION|INTERPRETACION")
_CLAUSULA = re.compile(r"(?i)cl[aá]usula\s+(?:d[eé]cimo?a?\s+)?[a-záéíóú]+\s*[.\-–:]")


@dataclass
class DatosDelConvenio(S.DatosConvenio):
    """Lo que dice el convenio, listo para buscar. `fuentes`: dato -> dónde está (para comprobarlo)."""
    suscripcion: _dt.date | None = None
    plazo: str = ""
    fin_plazo: _dt.date | None = None
    monto: float | None = None
    objeto: str = ""
    ruc: str = ""
    fuentes: dict = field(default_factory=dict)
    archivo: str = ""


# ====================================================================== leer el PDF del convenio
def _inicioConvenio(texto: str) -> bool:
    """La hoja donde empieza el convenio (no un oficio que lo cita ni el modificatorio)."""
    k = S.norm(texto)
    cabeza = k[:700]
    if "CONVENIO" not in cabeza or re.search(r"\b(INFORME|MEMORANDO|OFICIO) (NRO|N|NO|TECNICO|JURIDICO)\b", cabeza):
        return False
    if re.search(r"MODIFICATORIO|ADENDA|ACTA DE", cabeza[:350]):
        return False
    return bool(re.search(r"COMPARECE|COMPARECIENTES|CLAUSULA PRIMERA|ENTRE EL (GOBIERNO|GAD)", k))


def _finConvenio(texto: str) -> bool:
    return bool(re.search(r"ACEPTACION DE LAS PARTES|RATIFICAN EN (SU|EL) CONTENIDO|PARA CONSTANCIA", S.norm(texto)))


def _hojasDelConvenio(total: int, leer) -> tuple[list[str], int]:
    """(hojas del convenio, índice de la primera). leer(indices) -> textos. Lee solo lo necesario."""
    textos: list[str] = []
    inicio = None
    while len(textos) < total:
        if inicio is None and len(textos) >= MAX_BUSCAR:
            break
        idx = list(range(len(textos), min(total, len(textos) + BLOQUE)))
        textos += leer(idx)
        if inicio is None:
            inicio = next((i for i in idx if _inicioConvenio(textos[i])), None)
        if inicio is not None:
            fin = next((i for i in range(inicio, len(textos)) if _finConvenio(textos[i])), None)
            if fin is not None or len(textos) - inicio >= MAX_HOJAS:
                hasta = min(len(textos), inicio + MAX_HOJAS, (fin + 1) if fin is not None else len(textos))
                return textos[inicio:hasta], inicio
    if inicio is None:                      # convenio corto o mal leído: lo que haya, desde el principio
        return textos[:MAX_HOJAS], 0
    return textos[inicio:inicio + MAX_HOJAS], inicio


def leerConvenio(ruta: str | Path, avance=lambda t: None, cancelado=lambda: False,
                 hoy: _dt.date | None = None) -> DatosDelConvenio:
    """Lee el convenio (PDF con texto o escaneado, o Word) y saca los datos para buscar."""
    ruta = Path(ruta)
    if ruta.suffix.lower() == ".docx":
        return datosDe([S.texto_word(ruta)], ruta, 0, hoy)
    import pymupdf as fitz

    from config.cargador import cargarConfig
    from ocr.memoria_ocr import rutaCache
    from salida.escaneado import CacheOcr, textoPaginas
    config, cache = cargarConfig(), CacheOcr(rutaCache())
    with fitz.open(str(ruta)) as doc:
        total = doc.page_count

    def leer(idx: list[int]) -> list[str]:
        avance(f"Leyendo el convenio: hoja {idx[0] + 1} a {idx[-1] + 1} de {total}…")
        # escribir_original=False: el PDF del convenio no se toca
        r = textoPaginas(ruta, config, cache, cancelado=cancelado, solo=idx, escribir_original=False)
        return [r[i][0] for i in idx]
    try:
        hojas, inicio = _hojasDelConvenio(total, leer)
    finally:
        cache.guardar()
    return datosDe(hojas, ruta, inicio, hoy)


# ====================================================================== sacar los datos
def _fechaDe(dia, mes: str, anio) -> _dt.date | None:
    try:
        return _dt.date(int(anio), MESES[mes], int(dia))
    except (TypeError, ValueError, KeyError):
        return None


def _dia(t: str) -> int | None:
    m = re.search(r"\d{1,2}", t)
    return int(m.group(0)) if m else _numeroEnLetras(t)


def fechasFirma(k: str) -> list[tuple[_dt.date, int]]:
    """Fechas de comparecencia o de firma en un texto ya normalizado (norm): (fecha, posición). Primero
    las de «a los 15 días del mes…» e «Ibarra, 15 de julio…»; después las de «con fecha… se suscribe»."""
    anio = r"(?:DEL? )?(?:ANO )?(20\d\d|DOS MIL(?: [A-Z]+){0,4})"
    patrones = (
        (0, rf"\bA LOS? ((?:[A-Z]+ ){{0,3}}?(?:\d{{1,2}} )?)DIAS? (?:DEL? )?(?:MES (?:DE )?)?{_MES} {anio}"),
        (0, rf"\bIBARRA (?:A |AL |EL |HOY )?(?:DIA )?(\d{{1,2}}) DE {_MES} {anio}"),
        (1, rf"\b(?:HOY|EL DIA|CON FECHA)(?: [A-Z]+)? (\d{{1,2}}) DE {_MES} {anio}(?=.{{0,80}}(?:COMPARECE|SUSCRIB|CELEBRA))"))
    out: dict[_dt.date, tuple[int, int]] = {}
    for orden, pat in patrones:
        for m in re.finditer(pat, k):
            a = m.group(3) if m.group(3).isdigit() else _anioEnLetras(m.group(3).lower())
            f = _fechaDe(_dia(m.group(1)), m.group(2), a)
            if f and (f not in out or (orden, m.start()) < out[f]):
                out[f] = (orden, m.start())
    return [(f, p) for f, (_, p) in sorted(out.items(), key=lambda x: x[1])]


def _sumarMeses(f: _dt.date, meses: int) -> _dt.date:
    y, m = divmod(f.month - 1 + meses, 12)
    dia = min(f.day, [31, 29 if (f.year + y) % 4 == 0 else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m])
    return _dt.date(f.year + y, m + 1, dia)


def _plazoDe(k: str, firma: _dt.date | None) -> tuple[str, _dt.date | None]:
    """('6 meses', fecha en que termina contando desde la firma) o ('hasta el 31/12/2021', esa fecha)."""
    zonas = [m.end() for m in re.finditer(r"CLAUSULA (?:DECIM[OA] )?[A-Z]+ (?:DEL )?(?:PLAZO|VIGENCIA|DURACION)", k)]
    zonas += [m.end() for m in re.finditer(r"\b(?:PLAZO|VIGENCIA)\b", k)]
    for z in zonas:
        t = k[z:z + 420]
        m = re.search(rf"\bHASTA EL (?:DIA )?(\d{{1,2}}) DE {_MES} (?:DEL? )?(20\d\d)", t[:260])
        if m:
            f = _fechaDe(m.group(1), m.group(2), m.group(3))
            if f:
                return f"hasta el {f:%d/%m/%Y}", f
        m = re.search(r"\b((?:[A-Z]+ ){1,3}|)(\d{1,3} )?(DIAS|MES(?:ES)?|ANOS?)\b", t)
        while m:
            n = int(m.group(2)) if m.group(2) else None
            palabras = (m.group(1) or "").split()
            for i in range(len(palabras)):
                n = n or _numeroEnLetras(" ".join(palabras[i:]).lower())
            if n:
                u = m.group(3)
                txt = f"{n} " + ("días" if u == "DIAS" else ("mes" if n == 1 else "meses") if u.startswith("MES")
                                 else ("año" if n == 1 else "años"))
                if not firma:
                    return txt, None
                fin = (firma + _dt.timedelta(days=n) if u == "DIAS"
                       else _sumarMeses(firma, n if u.startswith("MES") else 12 * n))
                return txt, fin
            sig = re.compile(r"\b((?:[A-Z]+ ){1,3}|)(\d{1,3} )?(DIAS|MES(?:ES)?|ANOS?)\b").search(t, m.end())
            m = sig
    return "", None


_MONTO = re.compile(r"(?i)(?:USD|US\s?\$|\$)\s*\.?\s*(\d{1,3}(?:[.,\s]\d{3})+(?:[.,]\d{1,2})?|\d+[.,]\d{2}|\d{3,})")


def _montoDe(plano: str) -> tuple[float | None, int]:
    """El valor del convenio: el que sigue a «valor/monto/transferir»; si no, el mayor en dólares."""
    todos = [(valorMonto(m.group(1)), m.start()) for m in _MONTO.finditer(plano)]
    todos = [(v, p) for v, p in todos if v]
    if not todos:
        return None, -1
    for pat in (r"(?i)cl[aá]usula\s+[a-záéíóú ]{3,25}[.\-–: ]+(?:del?\s+)?(?:valor|monto|financiamiento|cuant[ií]a|aporte)",
                r"(?i)(?:valor|monto)\s+(?:total\s+)?(?:del|de\s+este|del\s+presente)\s+convenio",
                r"(?i)compromete\s+a\s+transferir|transferir[aá]"):
        for m in re.finditer(pat, plano):
            cerca = [(v, p) for v, p in todos if 0 <= p - m.start() <= 700]
            if cerca:
                return max(cerca[:3])
    return max(todos)


def _clausulas(plano: str) -> list[tuple[str, str]]:
    """[(encabezado normalizado, texto)]; la primera es el título y la comparecencia."""
    cortes = [m.start() for m in _CLAUSULA.finditer(plano)]
    partes = [plano[:cortes[0]]] if cortes else [plano]
    partes += [plano[a:b] for a, b in zip(cortes, cortes[1:] + [len(plano)])]
    return [(S.norm(p[:50]), p) for p in partes]


def _limpiarObra(frase: str) -> str:
    frase = _CORTE.split(re.sub(r"\s+", " ", frase))[0]
    return frase.strip(" ,.-–\"“”«»'")


def _obrasDe(clausulas: list[tuple[str, str]], parroquia: str) -> list[tuple[str, str]]:
    """Obras que nombra el convenio: (nombre, de qué parte). Sin la base legal ni artículos citados."""
    out: list[tuple[str, str]] = []
    quitar = set(S.norm(parroquia).split())
    for i, (cab, texto) in enumerate(clausulas):
        if i and _SIN_CLAUSULA.search(cab):
            continue
        parte = "título" if i == 0 else "objeto" if "OBJETO" in cab else (
            "antecedentes" if "ANTECEDENTE" in cab else "cláusulas")
        for rx in (_OBRA_MAS, S._OBRA):
            for m in rx.finditer(texto):
                frase = _limpiarObra(m.group(0))
                f = S.fichas(frase) - quitar - S.GENERICAS
                if len(f) < 2 or _LEGAL.search(S.norm(frase)):
                    continue
                if any(S.parecido(frase, o) >= 0.8 or S.parecido(o, frase) >= 0.8 for o, _ in out):
                    continue
                out.append((frase, "Convenio: " + parte))
    orden = {"Convenio: objeto": 0, "Convenio: título": 1, "Convenio: antecedentes": 2}
    return sorted(out, key=lambda x: orden.get(x[1], 3))[:30]


def _entidad(k: str) -> tuple[str, str, list[str]]:
    """(parroquia, modalidad, otras parroquias en el mismo sitio) según con quién se firma."""
    nombres = "|".join(sorted(S.PARROQUIAS, key=len, reverse=True)) + "|CAROLINA|ESPERANZA"
    rx = re.compile(rf"\b(?:PARROQUIAL(?:ES)?|PARROQUIA) (?:RURAL )?(?:DE )?({nombres})\b")
    cab = k[:3500]                          # título y comparecencia: ahí está la contraparte
    prov = re.search(r"GOBIERNO (?:AUTONOMO )?(?:DESCENTRALIZADO )?(?:DE LA )?PROVINCIAL?\b|PREFECT", cab)
    for zona in (cab, k):
        hall = [S.parroquia_en(m.group(1)) for m in rx.finditer(zona)]
        if hall:
            gad = [S.parroquia_en(m.group(1)) for m in
                   re.finditer(rf"\bPARROQUIAL (?:RURAL )?(?:DE )?({nombres})\b", zona)]
            p = (gad or hall)[0]
            return p, "B" if prov else "A", sorted(set(gad or hall) - {p})
    return "", "B" if prov else "A", []


def datosDe(hojas: list[str], ruta: str | Path, inicio: int = 0, hoy: _dt.date | None = None) -> DatosDelConvenio:
    """Los datos del convenio a partir del texto de sus hojas."""
    from salida.sercop_archivos import carpetaConvenio
    hoy = hoy or _dt.date.today()
    ruta = Path(ruta)
    d = DatosDelConvenio(archivo=str(ruta))
    plano = re.sub(r"\s+", " ", " ".join(hojas))
    k = S.norm(plano)
    por_hoja = [S.norm(h) for h in hojas]

    def hoja(trozo: str) -> str:
        t = trozo[:40].strip()
        n = next((i for i, h in enumerate(por_hoja) if t and t in h), None)
        return f"hoja {inicio + n + 1}" if n is not None else "convenio"

    if len(k) < 200:
        d.avisos.append("Casi no se pudo leer texto en ese PDF: escriba la fecha y la parroquia.")

    # número: el del encabezado; si no se lee, el de la carpeta o el nombre del archivo
    def numeros(t: str) -> list[str]:
        t = re.sub(r"[–—_]", lambda m: " " if m.group(0) == "_" else "-", t)
        return [re.sub(r"\s", "", n).upper() for n in S._NUMERO.findall(t)]
    carpeta = carpetaConvenio(ruta)
    propio = (numeros(ruta.name) + numeros(carpeta.name) + [""])[0]
    m = re.search(r"(?i)convenio[^.]{0,60}?(?:nro|no|n[°º]|n[uú]mero)\s*[.:]?\s*(.{0,30})", plano)
    leidos = (numeros(m.group(1)) if m else []) + numeros(plano[:2500])
    d.convenio = leidos[0] if leidos else propio
    if leidos:
        d.fuentes["Número"] = hoja(S.norm(leidos[0].replace("-", " ")))
    elif propio:
        d.fuentes["Número"] = "nombre del archivo o de la carpeta"
        if propio.split("-")[0].lstrip("0") not in {n.split("-")[0].lstrip("0") for n in numeros(plano)}:
            d.avisos.append(f"En el PDF no se lee el número {propio}: revise que sea ese convenio.")
    if leidos and propio and leidos[0].split("-")[0].lstrip("0") != propio.split("-")[0].lstrip("0"):
        d.avisos.append(f"El PDF dice {leidos[0]} y la carpeta o el archivo dicen {propio}: revise que sea ese convenio.")

    # con quién se firma = quién contrata
    d.parroquia, d.modalidad, otras = _entidad(k)
    if not d.parroquia:
        d.parroquia = S.parroquia_en(carpeta.name.replace("_", " "))
        if d.parroquia:
            d.fuentes["Parroquia"] = "nombre de la carpeta"
        else:
            d.avisos.append("No encontré con qué parroquia se firmó: escríbala.")
    else:
        d.fuentes["Parroquia"] = hoja(d.parroquia)
    if "GPI" in d.convenio.upper():
        d.modalidad = "B"
    if otras:
        d.avisos.append("El convenio nombra también a " + ", ".join(S.PARROQUIAS[o].title() for o in otras)
                        + ": revise que la parroquia sea la correcta.")
    mr = re.search(r"\b10\d{8}001\b", plano)
    d.ruc = mr.group(0) if mr else ""

    # fecha: la de la comparecencia, de preferencia la del año del número
    anio_num = S._anio(d.convenio)
    fechas = [(f, p) for f, p in fechasFirma(k) if 2010 <= f.year and f <= hoy]
    elegida = next((x for x in fechas if x[0].year == anio_num), fechas[0] if fechas else None)
    if elegida and anio_num and abs(elegida[0].year - anio_num) > 1:
        elegida = None                      # es la fecha de otro documento citado
    if elegida:
        d.suscripcion = elegida[0]
        d.fuentes["Fecha de suscripción"] = hoja(k[elegida[1]:elegida[1] + 40])
        if anio_num and elegida[0].year != anio_num:
            d.avisos.append(f"El convenio es de {anio_num} pero la fecha que leí es {elegida[0]:%d/%m/%Y}: revísela.")
    elif anio_num:
        d.suscripcion = _dt.date(anio_num, 1, 1)
        d.fuentes["Fecha de suscripción"] = "no se leyó: 1 de enero del año del número"
        d.avisos.append(f"No pude leer la fecha de firma: puse el 01/01/{anio_num}. Corríjala si la sabe.")
    else:
        d.avisos.append("No encontré la fecha del convenio: escríbala.")

    d.plazo, d.fin_plazo = _plazoDe(k, d.suscripcion)
    d.monto, pos = _montoDe(plano)
    if d.monto:
        d.fuentes["Monto"] = hoja(S.norm(plano[max(0, pos - 45):pos + 5])[-38:])

    clausulas = _clausulas(plano)
    for cab, t in clausulas[1:]:
        if "OBJETO" in cab:
            d.objeto = re.sub(r"(?i)^cl[aá]usula.{0,30}?objeto(?:\s+del?\s+(?:presente\s+)?convenio)?\s*[.:\-–]*\s*",
                              "", t).strip()[:600]
            break
    for o, de in _obrasDe(clausulas, d.parroquia):
        d.obras.append(o)
        d.origen[o] = de

    propios = {S.clave_codigo(c): c for c in S.codigos_en(plano)}
    d.codigos = list(propios.values())
    for c in d.codigos:
        d.origen[c] = "Convenio"
    ponerPalabras(d)
    ponerAnios(d, hoy)
    return d


def cambiarFirma(d: DatosDelConvenio, fecha: _dt.date) -> None:
    """La fecha que usted corrigió: el fin del plazo se corre igual."""
    if fecha == d.suscripcion:
        return
    if d.fin_plazo and d.suscripcion and not d.plazo.startswith("hasta"):
        d.fin_plazo += fecha - d.suscripcion
    d.suscripcion = fecha
    d.fuentes["Fecha de suscripción"] = "escrita por usted"
    d.avisos = [a for a in d.avisos if "fecha" not in a]


def ponerPalabras(d: DatosDelConvenio) -> None:
    """Palabras propias de las obras del convenio (sirven para buscar y para ordenar)."""
    cuenta: dict[str, int] = {}
    for o in d.obras:
        for w in S.fichas(o) - set(d.parroquia.split()) - S.GENERICAS:
            cuenta[w] = cuenta.get(w, 0) + 1
    # las del objeto primero: d.obras ya viene en ese orden
    lugar = {w: i for i, o in reversed(list(enumerate(d.obras))) for w in S.fichas(o)}
    d.palabras = ["PRESUPUESTO PARTICIPATIVO"] + sorted(cuenta, key=lambda w: (-cuenta[w], lugar.get(w, 99), w))[:10]
    for w in d.palabras:
        d.origen.setdefault(w, "obras del convenio" if w in cuenta else "fija")


def ponerAnios(d: DatosDelConvenio, hoy: _dt.date | None = None) -> None:
    hoy = hoy or _dt.date.today()
    if not d.suscripcion:
        d.desde = d.hasta = 0
        return
    d.desde = d.suscripcion.year
    fin = d.fin_plazo.year + 1 if d.fin_plazo else 0
    d.hasta = min(hoy.year, max(d.desde + ANIOS_DESPUES, fin))


# ====================================================================== buscar el PDF del convenio en su carpeta
_NO_ES = re.compile(r"(?i)modificatori|adenda|informe|acta|notific|liquidaci|solicitud|memorando|oficio|indice|"
                    r"registro|cierre|quipux|certific|resoluci|anexo|checklist|sercop|delegaci")


def buscarPdfConvenio(carpeta: str | Path) -> Path | None:
    """El PDF que parece ser el convenio dentro de la carpeta, por su nombre (no abre nada)."""
    from salida.estado_convenio import _recorrer, numeroConvenio
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        return None
    numero = S.norm(numeroConvenio(carpeta))
    _, archivos = _recorrer(carpeta, 3)
    cand = []
    for a in archivos:
        nombre = S.norm(a.stem)
        if a.suffix.lower() != ".pdf" or "CONVENIO" not in nombre or _NO_ES.search(a.stem):
            continue
        cand.append((not (numero and numero in nombre), not re.search(r"HABILITANTES", a.parent.name.upper()),
                     len(nombre), str(a), a))
    return min(cand)[-1] if cand else None


# ====================================================================== consultas y selección
def _esLaEntidad(comprador: str, d: DatosDelConvenio) -> bool:
    """El comprador es el GAD parroquial del convenio (o la Prefectura en los GPI)."""
    c = S.norm(comprador)
    if d.modalidad == "B":
        return "IMBABURA" in c and bool(re.search(r"PROVINCIAL|PREFECTURA|PROVINCIA DE", c)) \
            and not re.search(r"DISTRITAL|DIRECCION|PARROQUIAL|EMPRESA|HOSPITAL", c)
    if not S._tiene(d.parroquia, c) or re.search(r"EMPRESA|UNIDAD EDUCATIVA|ESCUELA|COLEGIO|HOSPITAL|SALUD|DISTRITAL|"
                                                 r"BOMBEROS|REGISTRO|MUNICIPAL|PROVINCIAL", c):
        return False
    return bool(re.search(r"PARROQUI|GAD|GOBIERNO", c))


def consultas(d: DatosDelConvenio) -> list[dict]:
    """Consultas al portal: todo lo de la entidad contratante, año por año desde la firma."""
    out, vistos = [], set()

    def poner(anio, buscar, comprador, motivo, grupo=""):
        k = (anio, S.norm(buscar), comprador)
        if buscar and k not in vistos:
            vistos.add(k)
            q = {"year": anio, "search": buscar, "page": 1}
            if comprador:
                q["buyer"] = comprador
            out.append({"params": q, "motivo": motivo, "grupo": grupo})
    for c in d.codigos:
        poner(S._anio(c) or d.desde, c, "", "código que está en el convenio")
    if d.modalidad == "B":                  # la Prefectura contrata para toda la provincia: solo lo de la parroquia
        for a in range(d.desde, d.hasta + 1):
            for w in ([S.PARROQUIAS.get(d.parroquia, d.parroquia)] if d.parroquia else []) + d.palabras:
                poner(a, w, "IMBABURA", f"{w.lower()} en la Prefectura")
        return out
    compradores = list(dict.fromkeys([d.parroquia, S.PARROQUIAS.get(d.parroquia, d.parroquia)]))
    for a in range(d.desde, d.hasta + 1):
        for comp in compradores:            # con y sin tilde: se deja la que conteste
            for w in PREFIJOS + d.palabras + AMPLIAS:
                poner(a, w, comp, f"{w.lower()} en el GAD parroquial", comp)
    return out


def _fechaIso(v) -> _dt.date | None:
    m = re.match(r"(20\d\d)-(\d\d)-(\d\d)", str(v or ""))
    try:
        return _dt.date(*map(int, m.groups())) if m else None
    except ValueError:
        return None


def _provincia(crudo: dict, rel: dict | None) -> str:
    """'si' si la entidad es de Imbabura, 'no' si es de otra provincia, '' si no se sabe."""
    lugar = S.norm(f"{crudo.get('region') or ''} {crudo.get('locality') or ''}")
    if lugar:
        return "si" if re.search(r"IMBABURA|IBARRA", lugar) else "no"
    if rel:
        quien = S.norm((rel.get("buyer") or {}).get("name") if isinstance(rel.get("buyer"), dict) else "")
        for p in rel.get("parties") or []:
            roles = " ".join(p.get("roles") or [])
            if not re.search(r"buyer|procuringEntity", roles) and S.norm(p.get("name")) != quien:
                continue
            dirr = p.get("address") or {}
            lugar = S.norm(f"{dirr.get('region') or ''} {dirr.get('locality') or ''}")
            if lugar:
                return "si" if re.search(r"IMBABURA|IBARRA", lugar) else "no"
            ruc = re.search(r"(?<!\d)(\d\d)\d{8}001(?!\d)", str((p.get("identifier") or {}).get("id") or p.get("id") or ""))
            if ruc:
                return "si" if ruc.group(1) == "10" else "no"
    return ""


def _fechaContrato(rel: dict | None) -> _dt.date | None:
    if not rel:
        return None
    fs = [_fechaIso(c.get("dateSigned")) for c in rel.get("contracts") or []]
    fs = [f for f in fs if f] or [f for f in (_fechaIso(a.get("date")) for a in rel.get("awards") or []) if f]
    return min(fs) if fs else None


def _usd(v: float) -> str:
    return f"${v:,.2f}"


def _esAnterior(proc: dict, d: DatosDelConvenio, contrato: _dt.date | None) -> bool:
    """Se contrató antes de firmar el convenio. La fecha del portal es la del último movimiento, así
    que solo prueba que es anterior; el contrato y el año del código dicen lo demás."""
    if not d.suscripcion:
        return False
    if contrato:
        return contrato < d.suscripcion
    f = _fechaIso(proc["fecha"])
    if f and f < d.suscripcion:
        return True
    a = S._anio(proc["codigo"])
    return bool(a and a < d.suscripcion.year)


def _nivel(proc: dict, d: DatosDelConvenio) -> tuple[str, float, str, list[str]]:
    """(nivel, puntaje, obra del convenio a la que se parece, palabras que coinciden)."""
    texto = proc["titulo"] + " " + proc["descripcion"]
    if proc["codigo"] and S.clave_codigo(proc["codigo"]) in {S.clave_codigo(c) for c in d.codigos}:
        return S.DEL_CONVENIO, 1.0, "", []
    num = S.norm(d.convenio)
    if num and re.search(rf"\b0*{re.escape(num.lstrip('0'))}\b", S.norm(texto)):
        return S.DEL_CONVENIO, 1.0, "", []
    mejor, obra, hit = 0.0, "", []
    for o in d.obras:
        v, h = S.coincidencias(o, texto, frozenset(d.parroquia.split()))
        if v > mejor:
            mejor, obra, hit = v, o, h
    if d.palabras[1:] and mejor < 0.5:      # palabras que usted escribió o de varias obras
        t = S.fichas(texto)
        h2 = sorted(w for w in d.palabras[1:] if w in t)
        if len(h2) >= 2 and mejor < 0.4:
            mejor, hit = 0.4, h2
            obra = obra or ""
    pp = "PRESUPUESTO PARTICIPATIVO" in S.norm(texto)
    de_obra = bool(_DE_OBRA.search(S.norm(texto)))
    if mejor >= 0.5 or (pp and mejor >= 0.3):
        n = S.MUY_PROBABLE
    elif mejor >= 0.3 or pp or de_obra:
        n = S.POSIBLE
    else:
        n = S.POCO
    return n, round(min(0.99, mejor + (0.2 if pp else 0) + (0.1 if de_obra else 0)), 2), obra, hit


def _notas(proc: dict, d: DatosDelConvenio, contrato: _dt.date | None) -> list[str]:
    n = []
    if d.monto and proc["monto"] and proc["monto"] > d.monto * IVA:
        n.append(f"Vale más que todo el convenio ({_usd(d.monto)}): solo una parte pudo salir de él.")
    f = contrato or _fechaIso(proc["fecha"])
    if d.fin_plazo and contrato and contrato > d.fin_plazo:
        n.append(f"El contrato se firmó después del plazo del convenio ({d.fin_plazo:%d/%m/%Y} contando desde la "
                 "firma): compruebe si hubo ampliación.")
    if f is None:
        n.append("El portal no da la fecha.")
    return n


def _relacion(proc: dict, d: DatosDelConvenio, contrato: _dt.date | None) -> str:
    quien = "La Prefectura" if d.modalidad == "B" else f"El GAD Parroquial de {S.PARROQUIAS.get(d.parroquia, d.parroquia).title()}"
    if contrato and d.suscripcion:
        cuando = f"firmó el contrato el {contrato:%d/%m/%Y}, después del convenio ({d.suscripcion:%d/%m/%Y})"
    else:
        cuando = f"lo contrató desde {d.suscripcion.year}" if d.suscripcion else "lo contrató"
    txt = f"{quien} {cuando}. "
    if proc["nivel"] == S.DEL_CONVENIO:
        return txt + "Está nombrado: el mismo código o número está en el convenio y en el SERCOP."
    if proc["coinciden"] and proc["obra"]:
        return (txt + f"El convenio dice: «{proc['obra']}». El SERCOP dice: «{proc.get('objeto') or proc['descripcion']}». "
                "Coinciden: " + ", ".join(w.lower() for w in proc["coinciden"]) + ".")
    if proc["coinciden"]:
        return txt + "Coinciden palabras del convenio: " + ", ".join(w.lower() for w in proc["coinciden"]) + "."
    return txt + "El convenio no nombra esta obra." if proc["nivel"] == S.POSIBLE else txt + "No parece obra del convenio."


def buscarProcesos(d: DatosDelConvenio, carpeta_cache: str | Path, abrir=urllib.request.urlopen,
                   avance=lambda t: None, detener=lambda: False, hoy: _dt.date | None = None,
                   externos=None) -> dict:
    """Todo lo que contrató la entidad desde la firma del convenio, del más al menos probable.
    Devuelve lo mismo que sercop_convenio.buscarProcesos y además «anteriores» y «suma»."""
    hoy = hoy or _dt.date.today()
    cli = S.Cliente(Path(carpeta_cache), abrir, externos=externos)
    qs = consultas(d)
    hallados: dict[str, dict] = {}
    contesta = ""                            # nombre del comprador (con o sin tilde) que dio resultados
    siglas: set[str] = set()
    ajenos: set[str] = set()                 # compradores que salieron y no son la entidad
    detenido, hechas = False, 0
    i = 0
    while i < len(qs):
        q = qs[i]
        i += 1
        if detener():
            detenido = True
            break
        if contesta and q["grupo"] and q["grupo"] != contesta:
            continue
        p = q["params"]
        hechas += 1
        avance(f"Consultando el SERCOP: {p['year']}, {q['motivo']} ({len(hallados)} procesos, "
               f"faltan {sum(1 for x in qs[i:] if not contesta or not x['grupo'] or x['grupo'] == contesta)} consultas)")
        pagina, paginas = 1, 1
        while pagina <= min(paginas, S.MAX_PAGINAS):
            r = cli.pedir({**p, "page": pagina}, renovar=p["year"] == hoy.year, detener=detener)
            if cli.sin_conexion:
                break
            if isinstance(r, dict) and "_error" in r:
                detenido = detenido or r["_error"] == "detenido"
                break
            filas = S.lista_de(r)
            if isinstance(r, dict):
                try:
                    paginas = int(r.get("pages") or paginas)
                except (TypeError, ValueError):
                    pass
            for x in filas:
                proc = S.proceso_de(x)
                clave = proc["ocid"] or proc["codigo"] or proc["titulo"]
                mismo = proc["codigo"] and S.clave_codigo(proc["codigo"]) in {S.clave_codigo(c) for c in d.codigos}
                if clave in hallados:
                    continue
                if not (mismo or _esLaEntidad(proc["comprador"], d)):
                    ajenos.add(proc["comprador"] or "(sin nombre)")
                    continue
                proc["palabra"], proc["crudo"], proc["mismo"] = q["motivo"], x, bool(mismo)
                hallados[clave] = proc
                if q["grupo"] and not contesta:
                    contesta = q["grupo"]
                # las siglas de la entidad (GADPRLC) traen de una vez lo que las palabras no encuentran
                sig = re.match(r"[A-Z]{2,5}-([A-Z]{5,12})-", proc["codigo"])
                if sig and q["grupo"] and sig.group(1) not in siglas and len(siglas) < 3:
                    siglas.add(sig.group(1))
                    for a in range(d.desde, d.hasta + 1):
                        qs.append({"params": {"year": a, "search": sig.group(1), "page": 1, "buyer": q["grupo"]},
                                   "motivo": f"siglas {sig.group(1)}", "grupo": q["grupo"]})
            if not filas:
                break
            pagina += 1
        if detenido or cli.sin_conexion:
            break

    # la ficha de cada proceso: etapa, contrato y de qué provincia es la entidad
    lista = sorted(hallados.values(), key=lambda p: (_esAnterior(p, d, None), S.ORDEN_NIVEL[_nivel(p, d)[0]], p["fecha"]))
    fallas = 0
    for n, proc in enumerate(lista, 1):
        rel = None
        if proc["ocid"] and n <= S.MAX_ESTADOS and fallas < 3 and not (detenido or cli.sin_conexion or detener()) \
                and not _esAnterior(proc, d, None):
            avance(f"Revisando la etapa de cada proceso: {n} de {min(len(lista), S.MAX_ESTADOS)}")
            rr = cli.pedir({"ocid": proc["ocid"]}, renovar=True, detener=detener, endpoint="record")
            detenido = detenido or (isinstance(rr, dict) and rr.get("_error") == "detenido")
            rel = None if (isinstance(rr, dict) and "_error" in rr) else S._release(rr)
            fallas = 0 if rel else fallas + 1
        proc["rel"] = rel

    # hay otras Salinas, San Antonio o La Esperanza en el país: solo la de Imbabura
    lugar: dict[str, str] = {}
    for proc in lista:
        c = S.norm(proc["comprador"])
        v = _provincia(proc["crudo"], proc["rel"])
        if not v and re.search(r"\b(IBARRA|IMBABURA)\b", S.norm(proc["comprador"] + " " + proc["descripcion"])):
            v = "si"
        if v and lugar.get(c) != "si":
            lugar[c] = v
    hay_seguro = "si" in lugar.values()
    procesos, anteriores, dudosos = [], [], set()
    for proc in lista:
        rel, crudo = proc.pop("rel"), proc.pop("crudo")
        c, mismo = S.norm(proc["comprador"]), proc.pop("mismo")
        if not mismo and (lugar.get(c) == "no" or (hay_seguro and lugar.get(c) != "si")):
            ajenos.add(proc["comprador"])
            continue
        contrato = _fechaContrato(rel)
        nivel, puntos, obra, hit = _nivel(proc, d)
        if d.modalidad == "B" and nivel != S.DEL_CONVENIO:
            en_parr = S._tiene(d.parroquia, proc["titulo"] + " " + proc["descripcion"])
            if nivel == S.POCO or not (en_parr or nivel == S.MUY_PROBABLE):
                continue                     # la Prefectura contrata para toda la provincia
        proc.update(nivel=nivel, puntos=puntos, obra=obra, coinciden=hit, en_excel="")
        notas = _notas(proc, d, contrato)
        if notas and notas[0].startswith("Vale más") and nivel == S.MUY_PROBABLE:
            proc["nivel"] = S.POSIBLE
        if d.modalidad == "A" and d.parroquia in S.AMBIGUAS and lugar.get(c) != "si":
            dudosos.add(proc["comprador"])
            notas.append("Compruebe que la entidad sea la de Ibarra (hay otra parroquia con ese nombre).")
        proc.update(S.estado_de(rel, proc["estado"]))
        proc["fecha_contrato"] = f"{contrato:%Y-%m-%d}" if contrato else ""
        proc["relacion"], proc["nota"] = _relacion(proc, d, contrato), " ".join(notas)
        (anteriores if _esAnterior(proc, d, contrato) else procesos).append(proc)
    procesos.sort(key=lambda p: (S.ORDEN_NIVEL[p["nivel"]], -p["puntos"], p["fecha"]))
    anteriores.sort(key=lambda p: p["fecha"])
    claves = {S.clave_codigo(p["codigo"]) for p in procesos + anteriores if p["codigo"]}
    seguros = [p["monto"] for p in procesos if p["nivel"] in (S.DEL_CONVENIO, S.MUY_PROBABLE) and p["monto"]]
    return {"procesos": procesos, "anteriores": anteriores, "suma": sum(seguros), "dudosos": sorted(dudosos),
            "ajenos": sorted(ajenos)[:30],
            "entidades": sorted({p["comprador"] for p in procesos if p["comprador"]}),
            "no_hallados": [c for c in d.codigos if S.clave_codigo(c) not in claves],
            "consultas": hechas, "a_internet": cli.consultas, "errores": len(cli.errores), "detenido": detenido,
            "sin_conexion": cli.sin_conexion, "detalle_errores": list(cli.detalles), "camino": cli.camino,
            "llegaron": cli.llegaron}


# ====================================================================== Excel
def carpetaSalida(ruta_convenio: str | Path) -> Path:
    """00_CONTROL del convenio si existe; si no, la carpeta del convenio."""
    from salida.sercop_archivos import carpetaConvenio
    c = carpetaConvenio(ruta_convenio)
    return c / "00_CONTROL" if (c / "00_CONTROL").is_dir() else c


def guardarExcel(d: DatosDelConvenio, r: dict, carpeta: str | Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    azul = PatternFill("solid", fgColor="1F4E78")
    colores = {S.DEL_CONVENIO: "C6EFCE", S.MUY_PROBABLE: "E2EFDA", S.POSIBLE: "FFF2CC", S.POCO: "EDEDED"}
    entidad = ("Prefectura de Imbabura, obras en " if d.modalidad == "B" else "GAD Parroquial de ") + (
        S.PARROQUIAS.get(d.parroquia, d.parroquia).title() or "¿?")
    firma = f"{d.suscripcion:%d/%m/%Y}" if d.suscripcion else "¿?"
    cab = [("Qué tan probable", 20), ("Código", 26), ("Objeto en el SERCOP", 60), ("Por qué pudo pagarse con el convenio", 70),
           ("Etapa en el SERCOP", 24), ("¿Adjudicado?", 40), ("¿Contrato?", 40), ("¿Acta de entrega-recepción?", 45),
           ("Fecha en el portal", 12), ("Contrato firmado", 12), ("Monto (USD)", 14), ("Entidad contratante", 40),
           ("Proveedor", 30), ("Tipo", 22), ("Ojo con", 50), ("PDF bajados que sirven (en 01_HABILITANTES)", 50)]
    wb = Workbook()

    def llenar(ws, titulo: str, sub: str, procesos: list[dict]):
        ws.append([titulo])
        ws.append([sub])
        ws["A1"].font = Font(bold=True, size=12)
        ws.append([])
        ws.append([c for c, _ in cab])
        for j, (_, ancho) in enumerate(cab, 1):
            ws.column_dimensions[get_column_letter(j)].width = ancho
            c = ws.cell(4, j)
            c.font, c.fill = Font(bold=True, color="FFFFFF"), azul
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for p in procesos:
            ws.append([p["nivel"], p["codigo"] or p["ocid"], p.get("objeto") or p["descripcion"], p["relacion"],
                       p.get("etapa", ""), p.get("adjudicado", ""), p.get("contrato", ""), p.get("acta", ""),
                       p["fecha"], p.get("fecha_contrato", ""), p["monto"], p["comprador"], p["proveedor"], p["tipo"],
                       p["nota"], "\n".join(p.get("pdf_sirven") or [])])
            f = ws.max_row
            ws.cell(f, 1).fill = PatternFill("solid", fgColor=colores[p["nivel"]])
            ws.cell(f, 11).number_format = "#,##0.00"
            for j in (3, 4, 6, 7, 8, 12, 15, 16):
                ws.cell(f, j).alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "C5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(cab))}{max(ws.max_row, 4)}"

    ws = wb.active
    ws.title = "PROCESOS DEL CONVENIO"
    llenar(ws, f"PROCESOS QUE SE PUDIERON PAGAR CON EL CONVENIO {d.convenio}".strip(),
           f"Entidad contratante: {entidad}. Convenio firmado el {firma}; se buscó de {d.desde} a {d.hasta}. "
           "Verde = se parece a una obra del convenio; amarillo = es obra de la misma entidad y época; gris = poco "
           "probable. El SERCOP no dice de qué convenio salió el dinero: confírmelo con el contrato o la factura.",
           r["procesos"])
    llenar(wb.create_sheet("ANTES DEL CONVENIO"), f"CONTRATADO ANTES DEL {firma}",
           "Procesos de la misma entidad anteriores a la firma: no se pudieron pagar con este convenio.", r["anteriores"])

    w3 = wb.create_sheet("CÓMO SE BUSCÓ")
    filas = [("Archivo del convenio", Path(d.archivo).name, ""),
             ("Convenio", d.convenio, d.fuentes.get("Número", "")),
             ("Entidad contratante", entidad, d.fuentes.get("Parroquia", "")),
             ("Fecha de suscripción", firma, d.fuentes.get("Fecha de suscripción", "")),
             ("Plazo", d.plazo or "no se leyó", ""),
             ("Fin del plazo contando desde la firma", f"{d.fin_plazo:%d/%m/%Y}" if d.fin_plazo else "", ""),
             ("Monto del convenio (USD)", d.monto, d.fuentes.get("Monto", "")),
             ("Suma de los muy probables (USD)", r["suma"], ""),
             ("Objeto", d.objeto, ""), ("Años", f"{d.desde} a {d.hasta}", ""), ("Consultas", r["consultas"], ""),
             ("Pedidas a internet (lo demás ya estaba guardado)", r["a_internet"], ""),
             ("Consultas sin respuesta", r["errores"], ""),
             ("Cómo se conectó al portal", r.get("camino") or ("todo estaba guardado" if not r["a_internet"]
                                                               else "no se pudo conectar"), ""),
             *[("Error al conectar", t, "") for t in r.get("detalle_errores", [])],
             ("Búsqueda completa", "No, se detuvo" if r["detenido"] else "No, no hubo conexión con el portal"
              if r.get("sin_conexion") else "No, hubo consultas sin respuesta" if r["errores"] else "Sí", ""),
             *[("Otra entidad que salió y se dejó fuera", a, "") for a in r["ajenos"]],
             *[("Aviso", a, "") for a in d.avisos],
             ("Fecha", _dt.datetime.now().strftime("%d/%m/%Y %H:%M"), "")]
    w3.append(["Dato", "Valor", "Dónde está en el convenio"])
    for f in filas:
        w3.append(list(f))
    for f in range(2, w3.max_row + 1):
        w3.cell(f, 2).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        if isinstance(w3.cell(f, 2).value, float):
            w3.cell(f, 2).number_format = "#,##0.00"
    w3.append([])
    w3.append(["Obras que nombra el convenio", "Dónde"])
    for o in d.obras:
        w3.append([o, d.origen.get(o, "")])
        w3.cell(w3.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    for c in (w3["A1"], w3["B1"], w3["C1"]):
        c.font = Font(bold=True)
    for col, ancho in (("A", 60), ("B", 70), ("C", 36)):
        w3.column_dimensions[col].width = ancho

    nombre = re.sub(r'[\\/:*?"<>|]', "-", d.convenio or "CONVENIO")
    base = f"{nombre}_PROCESOS_PAGADOS_CON_EL_CONVENIO"
    for n in range(1, 20):
        destino = Path(carpeta) / (f"{base}.xlsx" if n == 1 else f"{base} ({n}).xlsx")
        try:
            wb.save(destino)
            return destino
        except PermissionError:              # está abierto en Excel
            if n == 19:
                raise
    raise PermissionError(str(carpeta))
