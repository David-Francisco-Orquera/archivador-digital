"""Ubicar un documento del indice DENTRO de un PDF grande y sacar solo sus paginas.

Problema que resuelve (pedido de David, 2026-12-03): el indice cita un documento
(p. ej. "Oficio Nro. 0014-2021-ERTC-AMB") y en la columna ARCHIVO pone el PDF donde
esta, que muchas veces es un expediente de 150 hojas. Antes se copiaba el PDF
entero; ahora se busca el documento adentro y se guarda SOLO ese documento.

Como se ubica:
1. Si el indice dice las paginas ("págs. 12-15", columna PÁGINAS/FOJAS), se usan.
2. Si no, se lee el texto de cada pagina (texto del PDF u OCR con cache), se separan
   los documentos del PDF (mismo separador del Archivador) y se busca el que tenga
   el numero del documento citado (en el encabezado vale mas), su fecha y su tipo.
Si no se ubica con seguridad, NO se copia el PDF entero: se avisa en el informe.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

# paginas que el indice puede indicar: "págs. 12-15", "pág. 7", "p. 3 a 5", "fojas 10-12"
_RE_RANGO = re.compile(
    r"(?:p[áa]g(?:s|inas?)?|pp?|fojas?|fs|folios?|hojas?)\.?\s*:?\s*"
    r"(\d{1,4}(?:\s*(?:-|–|a|al|y|,)\s*\d{1,4})*)", re.IGNORECASE)
_RE_NUMS_RANGO = re.compile(r"(\d{1,4})(?:\s*(?:-|–|a|al)\s*(\d{1,4}))?")

TIPOS = ("oficio", "memorando", "acta", "certificacion", "certificado", "comprobante", "factura",
         "contrato", "convenio", "informe", "resolucion", "planilla", "solicitud", "orden",
         "notificacion", "credencial", "estudio", "presupuesto", "adenda", "garantia", "poliza",
         "reporte", "registro", "cronograma", "liquidacion", "convocatoria", "compromiso",
         "impresion", "poliza")
_MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
          "octubre", "noviembre", "diciembre")
_RE_CODIGO = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]+(?:\s?[-/–]\s?[A-Za-z0-9]+)+(?![A-Za-z0-9])")
_RE_NRO = re.compile(r"\b(?:nro|n[°º*]|no|num|numero|número)\.?\s*:?\s*(\d{2,})\b", re.IGNORECASE)
_RE_FECHA = re.compile(r"^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$")

UMBRAL_PAGINAS = 4          # PDF con mas paginas que esto se revisa por dentro
MAXIMO_COPIA_ENTERA = 20    # si no se ubica y se cita una sola vez: copia entera solo si es corto
LINEAS_ENCABEZADO = 12      # lineas del inicio de la pagina que cuentan como encabezado
# una linea que CITA otro documento no es el numero del documento
_RE_CITA = re.compile(r"atenci[oó]n|respuesta|referencia|mediante|seg[uú]n|alcance|conforme|"
                      r"adjunt|anexo|asunto|ref\.", re.IGNORECASE)


def encabezado(texto: str) -> str:
    """Primeras lineas de la pagina, sin las que citan otros documentos."""
    lineas = [x for x in (texto or "").splitlines() if x.strip()][:LINEAS_ENCABEZADO]
    return "\n".join(x for i, x in enumerate(lineas)
                     if not _RE_CITA.search(x) and not _esValorDeCampo(lineas, i)
                     and not esLineaDeCita(lineas, i))


def _esValorDeCampo(lineas: list[str], i: int) -> bool:
    """«LEVANTAMIENTO DE SUSPENSIÓN:» / «Resolución Nro. PCI-DGVI-2025-054»: en una ficha, un
    documento escrito como valor de un campo es uno que la hoja CITA (caso David 2026-12-17)."""
    if not i or not re.search(r":\s*$", lineas[i - 1]):
        return False
    tipo = textoNorm(lineas[i]).strip("_").split("_")[0]
    return tipo in TIPOS and ("_" + tipo) not in textoNorm(lineas[i - 1])


# ------------------------------------------------------------------------------------------
# Cita vs. identificador propio (caso David 2026-12-21, convenio 029-GPI-PS-2023): en la cláusula
# primera del convenio un renglón empieza «oficio Nro. GPI-NA-DGF-2022-0043-O, de 20 de julio de
# 2022, (criterio…)». Eso es una CITA dentro de un párrafo, no el título del oficio.
_RE_CONECTOR_FINAL = re.compile(
    r"(?:\b(?:y|e|o|al|del|el|la|los|las|con|mediante|seg[uú]n|referencia|citad[oa]|en|a|de|"
    r"fecha|sobre|ante|por|que|y/o)|[,;(])\s*$", re.IGNORECASE)
_RE_CITA_TRAS_NUMERO = re.compile(
    r"(?:N(?:ro|o|º|°)?\.?\s*:?\s*)?[A-Za-z0-9]+(?:\s?[-/–]\s?[A-Za-z0-9]+)+\s*,?\s*"
    r"(?:de\s+fecha|del?\s+\d{1,2}\s+de\s+[a-záéíóú]+|de\s+\d{1,2}\s+de\b|arriba\s+citad|"
    r"suscrit|dirigid|mediante|en\s+el\s+que|en\s+la\s+que|con\s+el\s+cual)",
    re.IGNORECASE)
_RE_PIE_OTRO = re.compile(
    r"(?:^|\s)(convenio|contrato|adenda|addendum)\s*(?:N\s?[º°o.*]|Nro\.?|No\.)\s*:?\s*"
    r"([A-Za-z0-9]+(?:\s?[-/–]\s?[A-Za-z0-9]+)+)", re.IGNORECASE)
LINEAS_PIE = 8


def esLineaDeCita(lineas: list[str], i: int) -> bool:
    """¿El renglón i nombra un documento DENTRO de un párrafo (lo cita) en vez de ser su título?
    - empieza con minúscula («oficio Nro. …»): sigue una frase del renglón anterior;
    - el renglón anterior termina con «y», «al», «mediante», «según», una coma…;
    - después del número viene «, de 20 de julio de 2022», «de fecha», «arriba citado»…"""
    linea = (lineas[i] or "").strip()
    if not linea:
        return False
    primera = next((c for c in linea if c.isalpha()), "")
    if primera and primera.islower():
        return True
    if i and _RE_CONECTOR_FINAL.search((lineas[i - 1] or "").strip()):
        return True
    return bool(_RE_CITA_TRAS_NUMERO.search(linea)) and not re.match(
        r"\W*(?:[A-ZÁÉÍÓÚÑ ]{3,},\s*)?\d{1,2}\s+de\s+", linea)   # «Ibarra, 20 de julio…» es su fecha


def pieDeOtro(texto: str) -> tuple[str, str] | None:
    """Pie de página que dice de qué documento es la hoja: «3  Convenio N° 029-GPI-PS-2023 - (itb)».
    Devuelve (tipo, línea) o None. Solo convenios, contratos y adendas (llevan el número en el pie
    de cada hoja)."""
    lineas = [x.strip() for x in (texto or "").splitlines() if x.strip()]
    # el pie va al final de una hoja llena; lo de arriba (encabezado, ficha) no es pie
    for linea in lineas[max(LINEAS_ENCABEZADO, len(lineas) - LINEAS_PIE):][::-1]:
        if len(linea) > 90:
            continue          # un renglón largo es del cuerpo, no el pie
        m = _RE_PIE_OTRO.search(linea)
        if m and re.search(r"\d", m.group(2)) and re.search(r"[A-Za-z]", m.group(2)):
            tipo = textoNorm(m.group(1)).strip("_")
            return ("adenda" if tipo == "addendum" else tipo), " ".join(linea.split())
    return None


_NRO_TOKENS = {"n", "nr0", "n0", "num", "numer0", "nro"}


def otroTipoPropio(b: "Busqueda", texto: str) -> str:
    """El tipo del título propio de la hoja si es OTRO que el del índice («resolucion» cuando el
    índice pide un acta); '' si coincide o no se sabe."""
    tipo = tipoPropio(texto)[0]
    return tipo if (tipo and b.tipo and not _tipoCompatible(tipo, b.tipo)) else ""


def esLineaIdentificador(lineas: list[str], i: int, k: str) -> bool:
    """¿El renglón i lleva el número k como TÍTULO del documento? «CONTRATO N° 041-GPI-PS-2021»,
    «Memorando Nro. IMI-PS-2026-01403-M», o el número solo debajo de «Memorando Nro.». No vale
    a media frase: «PRESUPUESTO, la suma del saldo sobrante del CONTRATO N° 041-GPI-PS-2021 del
    proyecto» (caso David 2026-12-21, fila 5 del 029)."""
    kc = claveCodigo(lineas[i])
    j = kc.find(k)
    if j < 0:
        return False
    previas = [x for x in kc[:j + 1].strip("_").split("_") if x]
    if not previas:
        anterior = claveCodigo(lineas[i - 1]).strip("_").split("_") if i else []
        largo_resto = len(kc) - j - len(k)
        return (bool(anterior) and anterior[-1] in _NRO_TOKENS) or largo_resto <= 12
    if len(previas) > 6:
        return False
    if len(previas) <= 3 and re.match(r"^\W*[A-Za-zÁÉÍÓÚÑáéíóúñ. ]{2,30}:\s*\S", lineas[i]):
        return True       # ficha: «Detalle: CE-2022-0956», «No. Contrato: 041-…»
    primera = textoNorm(previas[0]).strip("_").replace("0", "o")
    return (any(primera.startswith(t[:5]) for t in TIPOS + _PLURALES)
            or all(x in _NRO_TOKENS for x in previas))


def mencionPropia(k: str, texto: str, lineas_max: int = 15) -> bool:
    """¿El número k aparece en la hoja como IDENTIFICADOR PROPIO (en las primeras ~15 líneas, en
    un renglón que no lo cita y como título)? Regla de David 2026-12-21: «Extraído» solo si es
    su número."""
    lineas = [x for x in (texto or "").splitlines() if x.strip()]
    for i, linea in enumerate(lineas[:lineas_max]):
        if _buscar(k, claveCodigo(linea)) and not esLineaDeCita(lineas, i) \
                and not _RE_CITA.search(linea) and not _esValorDeCampo(lineas, i) \
                and (esDebil(k) or esLineaIdentificador(lineas, i, k)):
            return True
    return False


_RE_CLAUSULA = re.compile(
    r"CL[ÁA]USULA\s+(PRIMERA|SEGUNDA|TERCERA|CUARTA|QUINTA|SEXTA|S[EÉ]PTIMA|OCTAVA|NOVENA|"
    r"D[EÉ]CIMA(?:\s+\w+)?|\d+)", re.IGNORECASE)


def _inicioEnMinuscula(texto: str) -> bool:
    """Lo único que hace parecer «inicio» a la hoja es un renglón a media frase («contrato 041-…»)."""
    for linea in [x.strip() for x in texto.splitlines() if x.strip()][:LINEAS_INICIO]:
        if any(textoNorm(linea).startswith("_" + t) for t in TIPOS + _PLURALES) and \
                not next((c for c in linea if c.isalpha()), "A").islower():
            return False
    return not esHojaBanco(texto)


def soloLaCita(b: "Busqueda", texto: str) -> bool:
    """La hoja se lee, no empieza ningún documento y nombra el número pedido solo dentro de una frase:
    aunque el ARCHIVO se llame con ese número, no es ese documento (David 2026-12-23: la hoja de
    firmas del acta guardada como «Informe_GPI-NA-DGF-JP-2022-0017-O.pdf»)."""
    fuertes = [k for k in b.codigos if not esDebil(k)]
    if not fuertes or not esPedazo(texto) or tipoPropio(texto)[0]:
        return False
    lineas = [x for x in texto.splitlines() if x.strip()]
    con = [(i, k) for i, x in enumerate(lineas) for k in fuertes if _buscar(k, claveCodigo(x))]
    return bool(con) and all(esLineaDeCita(lineas, i) or _RE_CITA.search(lineas[i])
                             or not esLineaIdentificador(lineas, i, k) for i, k in con)


def dondeSeCita(textos: list[str], n: int, mostrados: list[str] = ()) -> tuple[str, str]:
    """(documento que cita, cláusula) para la hoja n (0-based): el documento por el pie de la hoja
    («Convenio N° 029-GPI-PS-2023») o por el título de la primera hoja de ese documento; la
    cláusula, la última «CLÁUSULA …» antes de la cita (en esa hoja o en las anteriores)."""
    doc = ""
    pie = pieDeOtro(textos[n] if 0 <= n < len(textos) else "")
    if pie:
        doc = re.sub(r"^\W*\d{0,3}\W*", "", pie[1])
        doc = re.split(r"\s+-\s+\(|\s+\(", doc)[0].strip(" -")
    else:
        for i in range(n, max(-1, n - MAX_HOJAS_DOCUMENTO), -1):
            if pareceInicio(textos[i] or "") and not _inicioEnMinuscula(textos[i] or ""):
                tit = tipoPropio(textos[i] or "")[1]
                doc = " ".join(tit.strip(" |").split()) if tit else queEs(textos[i] or "")
                break
    clausula = ""
    lineas = (textos[n] if 0 <= n < len(textos) else "").splitlines()
    claves = [claveCodigo(m).strip("_") for m in mostrados if m]
    hasta = next((j + 1 for j, x in enumerate(lineas)
                  if claves and any(c and c in claveCodigo(x) for c in claves)), len(lineas))
    for i in range(n, max(-1, n - 15), -1):
        pie_i = pieDeOtro(textos[i] or "") if i < n else None
        if pie_i and (not pie or claveCodigo(_RE_PIE_OTRO.search(pie_i[1]).group(2))
                      != claveCodigo(_RE_PIE_OTRO.search(pie[1]).group(2))):
            break        # hoja de otro documento: su cláusula no es la de esta cita
        texto_i = "\n".join(lineas[:hasta]) if i == n else (textos[i] or "")
        hallados = list(_RE_CLAUSULA.finditer(texto_i))
        if hallados:
            clausula = "cláusula " + hallados[-1].group(1).lower()
            break
        if not pie and pareceInicio(textos[i] or ""):
            break        # primera hoja del documento que cita: no se sigue hacia atrás
    return doc, clausula


def _sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", t or "") if not unicodedata.combining(c))


def textoNorm(t: str) -> str:
    """minusculas sin tildes, separadores -> '_'."""
    return "_" + re.sub(r"[^a-z0-9]+", "_", _sinTildes(t).lower()).strip("_") + "_"


# guiones que el OCR pierde junto al AÑO de un número con siglas: «SFVRH-2021012-AP», «…-2022-12AP»
# (David 2026-12-23). Solo ahí: entre otras cifras no se sabe dónde iba el guion.
_RE_GUION_PERDIDO = re.compile(r"(?<=[a-z]_)((?:19|20)\d\d)(?:(\d{3,5})|_(\d{1,5}))_?([a-z]{1,3})(?=_)")


def claveCodigo(t: str) -> str:
    """Para comparar codigos con errores de OCR: O=0, sin ceros a la izquierda y con los guiones
    perdidos junto al año repuestos."""
    s = _RE_GUION_PERDIDO.sub(lambda m: f"{m.group(1)}_{m.group(2) or m.group(3)}_{m.group(4)}",
                              textoNorm(t)).replace("o", "0")
    return re.sub(r"(?<=_)0+(?=\d)", "", s)


@dataclass
class Busqueda:
    """Lo que el indice dice del documento."""
    documento: str
    fecha: date | None
    codigos: list[str] = field(default_factory=list)   # claves fuertes (con letras o varias partes)
    numeros: list[str] = field(default_factory=list)   # "Nro. 000258" -> "258" (debiles)
    tipo: str = ""
    textos: dict[str, str] = field(default_factory=dict)   # clave -> como lo escribe el indice
    datos: list[str] = field(default_factory=list)     # montos/partidas que el indice dice que trae

    def mostrar(self, clave: str) -> str:
        return self.textos.get(clave, clave.strip("_"))


def patronNumero(n: str, tipo: str = "") -> str:
    """«Nro. 130», «No. 0130», «N° 130» (y «Oficio 130-…» si se sabe el tipo), en texto
    normalizado con claveCodigo."""
    pre = r"(?:nr0|n0|n|num|numer0)"
    if tipo:
        pre = rf"(?:{pre}|{re.escape(claveCodigo(tipo).strip('_'))})"
    return rf"_{pre}_*0*{n}_"


# «USD 53.837,37», «$ 1.250,00», «partida 7501050»: datos que el informe dice que trae
_RE_MONTO = re.compile(r"(?:usd|\$)\s*(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2})", re.IGNORECASE)
_RE_PARTIDA = re.compile(r"partida(?:\s+presupuestaria)?\s*(?:nro\.?|n[°º]\.?)?\s*([\d.]{6,})",
                         re.IGNORECASE)


def datosCitados(documento: str) -> list[str]:
    """Montos y partidas que la fila del índice cita (claves normalizadas)."""
    salida = []
    for m in list(_RE_MONTO.finditer(documento or "")) + list(_RE_PARTIDA.finditer(documento or "")):
        k = textoNorm(m.group(1).strip("."))
        if len(k.strip("_")) >= 4 and k not in salida:
            salida.append(k)
    return salida


def tieneDato(k: str, texto_norm: str) -> bool:
    """El monto 53.837,37 puede salir 53837,37 o 53.837.37 en el OCR: se compara sin puntos."""
    solo = re.sub(r"_", "", k)
    return k in texto_norm or solo in re.sub(r"_", "", texto_norm)


# letras que el OCR pone en lugar de dígitos en una tabla escaneada («51,562.0_Q»)
_OCR_DIGITO = {"0": "0oqdu", "1": "1il|!t", "2": "2z", "3": "3", "4": "4a", "5": "5s", "6": "6gb",
               "7": "7", "8": "8b", "9": "9g"}


def tieneMontoOcr(k: str, texto_norm: str) -> bool:
    """Monto en una hoja escaneada con OCR malo: 51.562,00 del índice contra «51,562.0_Q» del
    reporte del BCE (caso David 2026-12-16). Sus dígitos en orden, con letras parecidas y hasta
    dos separadores entre ellos, sin otro dígito pegado antes o después."""
    dig = re.sub(r"\D", "", k)
    if len(dig) < 6:
        return False
    partes = [f"[{re.escape(_OCR_DIGITO.get(d, d))}]" for d in dig]
    patron = r"(?<![0-9])" + r"_{0,2}".join(partes) + r"(?![0-9])"
    return re.search(patron, texto_norm) is not None


def patronParecido(k: str) -> str | None:
    """«PCI-DGVI-2025-035» del informe y «PCI-DCP-REF-PAC-2025-035» del documento real: mismo
    inicio, mismo año y mismo número final, con otras siglas en medio (caso David 2026-12-14).
    Devuelve una expresión para el texto normalizado, o None si el código es corto."""
    partes = [x for x in k.strip("_").split("_") if x]
    if len(partes) < 3 or not partes[-1].isdigit() or not re.search(r"[a-z]", partes[0]):
        return None
    anio = next((x for x in partes[1:-1] if len(x) == 4 and x[:2] in ("19", "20")), None)
    if not anio:
        return None
    return (rf"_{re.escape(partes[0])}_(?:[a-z0-9]{{1,8}}_){{0,5}}{anio}_"
            rf"(?:[a-z]{{1,8}}_){{0,2}}0*{partes[-1]}_")


def _distancia(a: str, b: str) -> int:
    ant = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        act = [i]
        for j, cb in enumerate(b, 1):
            act.append(min(ant[j] + 1, act[j - 1] + 1, ant[j - 1] + (ca != cb)))
        ant = act
    return ant[-1]


def codigoEnNombre(k: str, nombre: str) -> bool:
    """El nombre del archivo lleva el número (con a lo sumo UNA letra cambiada, p. ej.
    «GPI-NA-DGV1I-2022-736-M» por «GPI-NA-DGVI-2022-736-M»), con el número final exacto."""
    kk = k.replace("_", "")
    nn = claveCodigo(nombre).replace("_", "")
    if len(kk) < 8:
        return False
    if kk in nn:
        return True
    fin = re.findall(r"\d+", k)
    if not fin:
        return False
    for largo in (len(kk) - 1, len(kk), len(kk) + 1):
        for i in range(0, max(0, len(nn) - largo) + 1):
            sub = nn[i:i + largo]
            if fin[-1] in sub and _distancia(kk, sub) <= 1:
                return True
    return False


def nombreTieneNumero(b: "Busqueda", nombre: str) -> bool:
    """El NOMBRE del archivo dice qué documento es (lo nombró el usuario u otro chat):
    «09_Memorando_GPI-NA-DGVI-2022-736-M», «22-23_CE_2023-1755_y_…», «14_Certificacion_
    presupuestaria_000301» (caso David 2026-12-14)."""
    st = claveCodigo(nombre)
    tipo = claveCodigo(b.tipo).strip("_") if b.tipo else ""
    for k in b.codigos:
        if not esDebil(k):
            if codigoEnNombre(k, nombre):
                return True
        elif k in st and ((tipo and f"_{tipo}" in st) or f"_ce{k}" in st):
            return True     # «CE_2023-1755»: número y año con su tipo o prefijo al lado
    for n in b.numeros:
        if tipo and f"_{tipo}" in st and re.search(rf"_0*{n}_", st):
            return True
    return False


def codigoParecido(k: str, texto_cod: str) -> str | None:
    """El código parecido (no idéntico) que aparece en el texto, tal como está, o None."""
    pat = patronParecido(k)
    if not pat or k in texto_cod:
        return None
    m = re.search(pat, texto_cod)
    return m.group(0).strip("_").replace("_", "-").upper() if m else None


def paginasDelIndice(*textos: str) -> list[int] | None:
    """'págs. 12-15' -> [11..14] (0-based). None si el indice no dice paginas."""
    for t in textos:
        if not t:
            continue
        for m in _RE_RANGO.finditer(t):
            # "el de 3 páginas" no es una pagina: el numero va DESPUES de la palabra
            paginas: list[int] = []
            for a, b in _RE_NUMS_RANGO.findall(m.group(1)):
                a = int(a)
                b = int(b) if b else a
                if a < 1 or b < a or b - a > 500:
                    paginas = []
                    break
                paginas.extend(range(a - 1, b))
            if paginas:
                return sorted(set(paginas))
    return None


def preparar(documento: str, fecha: date | None, excluir: list[str] = ()) -> Busqueda:
    """Saca del texto del indice los numeros/codigos del documento y su tipo."""
    b = Busqueda(documento=documento, fecha=fecha)
    excl = {claveCodigo(x) for x in excluir if x}
    sin_fechas = re.sub(r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b", " ", documento or "")
    # «Memorando IMI-OP-2026-01116-M (… que con Memorando IMI-PS-2026-01403-M la consideró
    # viable)»: lo de entre paréntesis describe; ese otro número no es el de ESTE documento
    # (caso David 2026-12-21, fila 48 del 029). Solo si fuera del paréntesis ya hay un número.
    parentesis, nivel, desde = [], 0, 0
    for i, ch in enumerate(sin_fechas + ")"):      # un «(» sin cerrar llega hasta el final
        if ch == "(":
            if nivel == 0:
                desde = i
            nivel += 1
        elif ch == ")" and nivel:
            nivel -= 1
            if nivel == 0:
                parentesis.append((desde, i + 1))

    def _enParentesis(m) -> bool:
        return any(a <= m.start() < z for a, z in parentesis)
    fuera = [m for m in _RE_CODIGO.finditer(sin_fechas) if not _enParentesis(m)
             and re.search(r"\d", m.group(0)) and re.search(r"[A-Za-z]", m.group(0))
             and len(claveCodigo(m.group(0)).strip("_").split("_")) >= 3]
    for m in _RE_CODIGO.finditer(sin_fechas):
        c = m.group(0)
        if not re.search(r"\d", c) or _RE_FECHA.match(c.replace(" ", "")):
            continue
        if fuera and _enParentesis(m):
            continue
        k = claveCodigo(c)
        partes = [p for p in k.strip("_").split("_") if p]
        if len(k) < 6 or k in excl or len(partes) < 2:
            continue
        if k not in b.codigos:
            b.codigos.append(k)
            b.textos[k] = " ".join(c.split())
    for m in _RE_NRO.finditer(sin_fechas):
        n = str(int(m.group(1)))
        if not any(f"_{n}_" in c for c in b.codigos) and n not in b.numeros:
            b.numeros.append(n)
            b.textos[n] = f"Nro. {m.group(1)}"
    t = textoNorm(documento)
    pos = [(t.find("_" + x), x) for x in TIPOS if ("_" + x) in t]
    if pos:
        b.tipo = min(pos)[1]
    if b.tipo == "comprobante":
        # «CE 2023/1504»: el comprobante dice «COMPROBANTE DE EGRESO No. 1504» y el año aparte;
        # se busca también por el número solo (caso David 2026-12-22, convenio 013-PSM-2023)
        for k in list(b.codigos):
            partes = k.strip("_").split("_")
            if len(partes) == 2 and re.fullmatch(r"20\d\d", partes[0]) and partes[1].isdigit():
                n = str(int(partes[1]))
                if n not in b.numeros:
                    b.numeros.append(n)
                    b.textos[n] = f"Nro. {partes[1]}"
    b.datos = datosCitados(documento)
    return b


def _fechasTexto(f: date) -> list[str]:
    mes = _MESES[f.month - 1]
    return [f"_{f.day}_de_{mes}_de_{f.year}_", f"_{f.day}_de_{mes}_del_{f.year}_",
            f"_{f.day:02d}_de_{mes}_de_{f.year}_", f"_{f.day}_{mes}_{f.year}_",
            f"_{f.day:02d}_{f.month:02d}_{f.year}_", f"_{f.year}_{f.month:02d}_{f.day:02d}_"]


@dataclass
class Candidato:
    paginas: list[int]
    puntos: int
    motivos: list[str]
    codigos_hallados: set[str] = field(default_factory=set)


def esDebil(clave: str) -> bool:
    """'001-2022' (solo número y año) aparece por casualidad en cualquier hoja (fechas, cuentas,
    '0001/2022'...): solo vale si va justo después de «Nro.», «No.», «N°»."""
    partes = [x for x in clave.strip("_").split("_") if x]
    return (len(partes) == 2 and all(x.isdigit() for x in partes)
            and any(len(x) == 4 and x[:2] in ("19", "20") for x in partes))


def _buscar(clave: str, texto: str) -> bool:
    if esDebil(clave):
        # «Nro. 2021/0116», y en comprobantes «C EGRESO/2021/0116», «CE 2021/0116» (caso David
        # 2026-12-22, 179-GPI-PS-2020: el comprobante salía «No encontrado»)
        return re.search(rf"_(?:nr0|n0|n|num|numer0|egres0|ingres0|ce|ci|cd)_*"
                         rf"{re.escape(clave.strip('_'))}_", texto) is not None
    return clave in texto


def _puntuar(b: Busqueda, paginas: list[int], textos: list[str], meta: dict | None) -> Candidato:
    primera = textos[paginas[0]] or ""
    enc_cod = claveCodigo(encabezado(primera))
    pri_cod = claveCodigo(primera)
    todo_cod = claveCodigo(" ".join(textos[p] or "" for p in paginas[:12]))
    puntos, motivos, hallados = 0, [], set()
    for k in b.codigos:
        # (el numero que saca el separador no se usa: a veces es el de un documento citado)
        if _buscar(k, enc_cod):
            puntos += 10
            motivos.append(f"número {b.mostrar(k)} en el encabezado")
            hallados.add(k)
        elif _buscar(k, pri_cod):
            puntos += 6
            motivos.append(f"número {b.mostrar(k)} en la primera hoja")
            hallados.add(k)
        elif _buscar(k, todo_cod):
            puntos += 2
        elif b.tipo and (otro := codigoParecido(k, enc_cod)) and \
                ("_" + b.tipo) in textoNorm(encabezado(primera)) and (
                    not b.fecha or (meta or {}).get("fecha") == b.fecha.isoformat()
                    or any(x in textoNorm(primera) for x in _fechasTexto(b.fecha))):
            # (con otra fecha es OTRO documento: caso David, resolución del 26 de mayo
            # vs la del 14 de noviembre que cita el informe)
            puntos += 6
            motivos.append(f"número PARECIDO: el índice dice {b.mostrar(k)} y el documento dice "
                           f"{otro} (revise el número en el informe)")
            hallados.add(k)
    for n in b.numeros:
        if re.search(patronNumero(n, b.tipo), enc_cod):
            puntos += 6
            motivos.append(f"{b.mostrar(n)} en el encabezado")
            hallados.add(n)
    if b.datos:
        todo_n = textoNorm(" ".join(textos[p] or "" for p in paginas[:12]))
        dentro = [k for k in b.datos if tieneDato(k, todo_n)]
        if dentro:
            puntos += 3
            motivos.append("trae " + ", ".join(k.strip("_").replace("_", ".") for k in dentro))
    if b.fecha:
        meta_f = (meta or {}).get("fecha") or ""
        if meta_f == b.fecha.isoformat():
            puntos += 3
            motivos.append("misma fecha")
        else:
            t = textoNorm(primera)
            if any(x in t for x in _fechasTexto(b.fecha)):
                puntos += 2
                motivos.append("misma fecha")
    if b.tipo:
        tipo_meta = textoNorm((meta or {}).get("tipo") or "")
        if ("_" + b.tipo) in tipo_meta or ("_" + b.tipo) in textoNorm(encabezado(primera)):
            puntos += 1
            motivos.append(f"tipo {b.tipo}")
    return Candidato(paginas, puntos, motivos, hallados)


def separar(textos: list[str], confs: list[float]) -> list[tuple[list[int], dict]]:
    """Documentos del PDF: (paginas 0-based, {'tipo','numero','fecha'})."""
    from salida.paquete_cierre import separarDocumentos
    documentos, _ = separarDocumentos(textos, confs)
    salida = []
    for d in documentos:
        m = d.metadatos
        salida.append((sorted(d.paginas), {"tipo": m["tipo"]["valor"] or "",
                                           "numero": m["numero"]["valor"] or "",
                                           "fecha": m["fecha"]["valor"] or ""}))
    return salida


@dataclass
class Ubicacion:
    paginas: list[int]          # 0-based, en orden
    seguro: bool                # False -> "revisar"
    explicacion: str
    otras: list[list[int]] = field(default_factory=list)  # otras copias del mismo documento


def ubicar(b: Busqueda, textos: list[str], documentos: list[tuple[list[int], dict]]) -> Ubicacion | None:
    """Busca el documento citado entre los documentos del PDF. None si no se ubica."""
    if not documentos:
        return None
    candidatos: list[Candidato] = []
    for paginas, meta in documentos:
        candidatos.append(_puntuar(b, paginas, textos, meta))
        # el separador pudo pegar dos documentos: tambien se prueba arrancar donde
        # aparece el numero en el encabezado de una hoja intermedia
        for i, p in enumerate(paginas[1:], start=1):
            enc = claveCodigo(encabezado(textos[p]))
            if any(_buscar(k, enc) for k in b.codigos):
                c = _puntuar(b, paginas[i:], textos, None)
                c.motivos.append("empieza en una hoja intermedia")
                candidatos.append(c)
    elegidos: list[Candidato] = []
    if b.codigos or b.numeros:
        # cada numero citado se busca por separado (una fila puede citar 2 documentos)
        claves = b.codigos + b.numeros
        for k in claves:
            con = [c for c in candidatos if k in c.codigos_hallados]
            if not con:
                continue
            tope = max(c.puntos for c in con)
            if tope < 6:
                continue
            # el separador a veces corta un documento largo que repite su encabezado en cada
            # hoja: los pedazos seguidos con el mismo numero y puntaje son el mismo documento
            iguales = sorted((c for c in con if c.puntos == tope), key=lambda c: c.paginas[0])
            mejor = iguales[0]
            for c in iguales[1:]:
                if c.paginas[0] == mejor.paginas[-1] + 1:
                    mejor = Candidato(mejor.paginas + c.paginas, mejor.puntos, mejor.motivos,
                                      mejor.codigos_hallados | c.codigos_hallados)
            if all(mejor.paginas != e.paginas for e in elegidos):
                elegidos.append(mejor)
        if not elegidos:
            return None
        halladas = {k for e in elegidos for k in e.codigos_hallados}
        # «Nro. 116» sacado de «CE 2021/0116»: si se halló el código entero, no falta (#121)
        faltan = [b.mostrar(k) for k in claves if k not in halladas
                  and not (k in b.numeros and any(f"_{k}_" in c for c in halladas))]
    else:
        # sin numero: tipo + fecha, y que sea uno solo
        buenos = [c for c in candidatos if "misma fecha" in c.motivos and any(
            m.startswith("tipo") for m in c.motivos)]
        if len(buenos) != 1:
            return None
        elegidos, faltan = buenos, []
    paginas = sorted({p for e in elegidos for p in e.paginas})
    motivos = []
    for e in elegidos:
        for m in e.motivos:
            if m not in motivos:
                motivos.append(m)
    con_fecha = not b.fecha or all("misma fecha" in e.motivos for e in elegidos)
    seguro = not any("PARECIDO" in m for m in motivos) and not faltan and con_fecha and all(e.puntos >= 9 for e in elegidos) and (b.codigos or b.numeros)
    # otras copias del mismo documento (mismo numero y fecha) en otras hojas
    otras = []
    for c in candidatos:
        if c.paginas[0] not in paginas and c.paginas[-1] not in paginas and c.codigos_hallados and \
                c.codigos_hallados <= {k for e in elegidos for k in e.codigos_hallados} and \
                c.puntos >= max(e.puntos for e in elegidos) and c.paginas not in otras:
            otras.append(c.paginas)
    explicacion = "; ".join(motivos)
    if not con_fecha:
        explicacion += ". OJO: la fecha del documento no coincide con la del índice"
    if faltan:
        explicacion += ". No se halló adentro: " + ", ".join(faltan)
    if not (b.codigos or b.numeros):
        explicacion += ". El índice no da número: se ubicó solo por tipo y fecha"
    return Ubicacion(paginas, bool(seguro), explicacion, otras)


def extraer(origen: Path, paginas: list[int], destino: Path) -> None:
    """Guarda en `destino` solo esas paginas (0-based) del PDF de origen."""
    import pymupdf as fitz
    with fitz.open(str(origen)) as src:
        nuevo = fitz.open()
        try:
            ini = ant = None
            for p in paginas + [None]:
                if p is not None and ant is not None and p == ant + 1:
                    ant = p
                    continue
                if ini is not None:
                    nuevo.insert_pdf(src, from_page=ini, to_page=ant)
                ini = ant = p
            nuevo.save(str(destino), garbage=3, deflate=True)
        finally:
            nuevo.close()


def rangoTexto(paginas: list[int]) -> str:
    from segmentacion.segmentador import textoPaginas
    return textoPaginas(paginas)


def nombreSeguro(texto: str, largo: int = 110) -> str:
    """Texto del indice usable como nombre de archivo en Windows. Lo que va entre
    parentesis son notas del indice ('(copia del GPI)', '(5 páginas, sin firmas)'): fuera."""
    t = re.sub(r"\s*\([^)]*\)", "", texto or "")
    t = re.sub(r"\s*:\s*", " - ", t)
    t = re.sub(r"(?<=[a-z])ci n\b", "ción", t)          # 'Certificaci_n' -> 'Certificación'
    t = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", t)
    t = " ".join(t.split()).strip(" .-")
    if len(t) > largo:
        t = t[:largo].rsplit(" ", 1)[0].rstrip(" .,-(")
    return t or "Documento"


# ====================================================== filas que citan VARIOS documentos
_PLURALES = ("facturas", "comprobantes", "planillas", "oficios", "memorandos", "actas", "informes",
             "reportes", "impresiones", "resoluciones", "contratos", "certificaciones", "polizas",
             "garantias", "notificaciones", "solicitudes", "documentos", "habilitantes", "pagos")


def esGrupo(documento: str) -> bool:
    """La fila del indice nombra varios documentos: 'Facturas, comprobantes…',
    'Acta 22-2020 y Resolución…', 'Primer desembolso: Memorando…, comprobante…'.
    Lo que va entre parentesis es descripcion y no cuenta."""
    sin_par = re.sub(r"\([^)]*\)", " ", documento or "")
    trozos = [textoNorm(x).strip("_") for x in re.split(r"[,;:]| y | e ", sin_par)]
    primeras = [x.split("_")[0] for x in trozos if x]
    if primeras and primeras[0] in _PLURALES:
        return True
    return sum(1 for w in primeras if w in TIPOS or w in _PLURALES) >= 2


def _mismoNumero(a: str, b: str) -> bool:
    ka, kb = claveCodigo(a).strip("_"), claveCodigo(b).strip("_")
    return bool(ka and kb) and (ka.endswith(kb) or kb.endswith(ka))


def partirGrupo(textos: list[str], confs: list[float]) -> list[tuple[list[int], dict]]:
    """Separa en documentos las hojas de una fila-grupo (indices relativos a `textos`).
    Los pedazos seguidos con el mismo numero (hojas que repiten el encabezado) se juntan."""
    docs = separar(textos, confs)
    juntos: list[tuple[list[int], dict]] = []
    for paginas, meta in sorted(docs, key=lambda d: d[0][0]):
        if juntos and meta["numero"] and _mismoNumero(meta["numero"], juntos[-1][1]["numero"]) \
                and paginas[0] == juntos[-1][0][-1] + 1:
            prev = juntos[-1]
            m = dict(prev[1])
            if len(meta["numero"]) > len(m["numero"]):
                m["numero"] = meta["numero"]
            m["fecha"] = m["fecha"] or meta["fecha"]
            juntos[-1] = (prev[0] + paginas, m)
        else:
            juntos.append((list(paginas), dict(meta)))
    return juntos


_RE_MEMBRETE = re.compile(r"gobierno|descentraliz|parroquial|administraci[oó]n\s*\d|municipio|alcald|"
                          r"rep[uú]blica|ecuador|imbabura|ibarra|direcci[oó]n:|tel[eé]fono|e-?mail",
                          re.IGNORECASE)


def tituloDe(texto: str) -> str:
    """Titulo del documento leido de su primera hoja ('INFORME No 1 ADMINISTRADOR CONTRATO
    Nº 003-MCO-GADAM-2021', 'Reporte SPI del Banco Central'...). '' si no hay uno claro."""
    t = textoNorm(texto)
    if "_banco_central_" in t and "_spi" in t:
        return "Reporte SPI del Banco Central"
    lineas = [" ".join(x.split()) for x in (texto or "").splitlines()]
    lineas = [x for x in lineas if len(x) >= 4]
    for i, l in enumerate(lineas[:18]):
        if _RE_MEMBRETE.search(l):
            continue
        letras = [c for c in l if c.isalpha()]
        if len(letras) < 5 or sum(c.isupper() for c in letras) / len(letras) < 0.7:
            continue
        primera = textoNorm(l).strip("_").split("_")[0]
        if primera not in TIPOS and primera not in _PLURALES:
            continue
        titulo = l
        sig = lineas[i + 1] if i + 1 < len(lineas) else ""
        if sig and not _RE_MEMBRETE.search(sig) and (
                len(l) < 25 or (not re.search(r"\d", l) and re.search(r"\d+-[A-Z]", sig))):
            titulo += " " + sig
        titulo = re.sub(r"\b(?:N\s?[º°o!*]{1,2}|Nro)\.?\s*(?=\d)", "Nro. ", titulo)
        titulo = re.sub(r"[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9 .,/-]+", "", titulo.replace("·", "-"))
        titulo = " ".join(titulo.split()).strip(" .,-")
        titulo = titulo[:100].rsplit(" ", 1)[0] if len(titulo) > 100 else titulo
        # "INFORME DE ADMINISTRACIÓN" -> "Informe de administración" (los codigos quedan igual)
        palabras = [w if re.search(r"\d|-", w) or w == "Nro." else w.lower() for w in titulo.split()]
        titulo = " ".join(palabras)
        return titulo[:1].upper() + titulo[1:]
    return ""


# palabras que confirman el tipo en el encabezado (un Reporte SPI no dice "reporte")
_SINONIMOS = {
    "reporte": ("reporte", "spi", "banco_central", "transferencia"),
    "garantia": ("garantia", "poliza"), "poliza": ("poliza", "garantia"),
    "certificacion": ("certificacion", "certificado"), "certificado": ("certificado", "certificacion"),
    "impresion": ("impresion", "consulta", "sercop", "compras_publicas"),
    "registro": ("registro", "asistencia"),
}
# documentos que a veces son el mismo papel con otro nombre (David 2026-12-15: «el acta de fiel
# cumplimiento es a veces también el acta de recepción definitiva»). Se entregan PARA REVISAR.
# El orden cuenta: si hay archivos de los dos, gana el primero.
EQUIVALENTES = (# el del 029 es el «Acta de Cierre y Fiel Cumplimiento» (acta_cierre_convenio_…pdf)
                ("fiel_cumplimiento", "cierre"),
                ("fiel_cumplimiento", "recepcion_definitiva"))


# el MISMO documento con dos nombres (David 2026-12-24: «reconocer "kardex" y "cuentas por cobrar"
# como el mismo documento»): un archivo cuyo nombre trae cualquiera de ellos es candidato aunque su
# nombre diga más cosas («cuentas por cobrar, comprobante de abono en el gab ibarra.pdf»)
MISMO_DOCUMENTO = (("kardex", "cuentas_por_cobrar"),)


def nombresDelMismo(documento: str) -> tuple[str, ...]:
    """Los nombres (en forma textoNorm sin '_' extremos) con que se conoce ese documento; () si no."""
    t = textoNorm(documento)
    return next((g for g in MISMO_DOCUMENTO if any(f"_{x}_" in t for x in g)), ())


def equivalentesDe(documento: str) -> list[tuple[str, str]]:
    """[(lo que dice el índice, el otro nombre que puede tener)] en forma textoNorm sin '_' extremos."""
    t = textoNorm(documento)
    out = []
    for a, b in EQUIVALENTES:
        for x, y in ((a, b), (b, a)):
            if f"_{x}_" in t and f"_{y}_" not in t:
                out.append((x, y))
    return out


LINEAS_VERIFICAR = 25      # lineas del inicio de cada hoja donde tiene que verse el tipo
MIN_TEXTO_VERIFICAR = 80   # menos texto que esto: la hoja no se puede verificar (no se descarta)


def queEs(texto: str) -> str:
    """Qué documento parece la hoja, para explicarlo ('Comprobante de egreso', 'Oficio Nro. 105')."""
    t = tituloDe(texto)
    if t:
        return t
    for linea in [x.strip() for x in (texto or "").splitlines() if x.strip()][:LINEAS_VERIFICAR]:
        n = textoNorm(linea)
        for tipo in TIPOS:
            if n.startswith("_" + tipo):
                limpio = re.sub(r"[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9 .,/-]+", " ", linea)
                limpio = " ".join(limpio.split())[:70]
                return limpio[:1].upper() + limpio[1:]
    return ""


# tipos que, si encabezan la hoja, dicen sin duda qué documento es
TIPOS_PROPIOS = ("oficio", "memorando", "acta", "contrato", "convenio", "informe", "resolucion",
                 "factura", "comprobante", "certificacion", "certificado", "poliza", "adenda",
                 "liquidacion", "planilla")
_COMPATIBLES = ({"certificacion", "certificado"}, {"poliza", "garantia"}, {"contrato", "adenda"},
                {"comprobante", "factura", "reporte"}, {"planilla", "liquidacion"})


LINEAS_TITULO = 18     # el título puede venir después de un membrete largo o con basura de OCR


def tipoPropio(texto: str) -> tuple[str, str]:
    """(tipo, línea) del documento según su PROPIO título: 'Memorando Nro. IMI-OC-…' arriba ->
    ('memorando', esa línea). ('', '') si no hay un título claro en las primeras líneas.
    Solo cuenta una línea que empieza con el tipo y sigue con Nro./No./número, o que va toda
    en mayúsculas (título), para no confundir con frases del cuerpo."""
    lineas = [x.strip() for x in (texto or "").splitlines() if x.strip()][:LINEAS_TITULO]
    for i, linea in enumerate(lineas):
        if _esValorDeCampo(lineas, i):
            # valor de un campo («LEVANTAMIENTO DE SUSPENSIÓN:» / «Resolución Nro. …-054»): el
            # documento CITA esa resolución, no es ella (caso David 2026-12-17, informe del
            # administrador)
            continue
        if esLineaDeCita(lineas, i):
            continue     # «oficio Nro. X, de 20 de julio…» a media cláusula: lo cita (2026-12-21)
        n = textoNorm(linea).strip("_")
        primera = n.split("_")[0]
        if primera not in TIPOS_PROPIOS:
            # OCR pegado: «Pólizade Seguro de Fianzas Nro.», «ACTADE ENTREGA»
            pegado = next((t for t in TIPOS_PROPIOS if primera.startswith(t)
                           and primera[len(t):] in ("de", "del", "nro", "no", "n")), "")
            if not pegado:
                continue
            n = pegado + "_" + n[len(pegado):]
            primera = pegado
        letras = [c for c in linea if c.isalpha()]
        mayus = bool(letras) and sum(c.isupper() for c in letras) / len(letras) >= 0.7
        resto = n[len(primera):].lstrip("_")
        if (mayus or re.match(r"(?:nr0|n0|n|num|numer0)_|\d", resto.replace("o", "0"))
                or re.match(r"\W*\w+\s*:", linea)                       # «Comprobante: CE»
                or re.match(r"de_(?:egreso|pago|retencion|ingreso)", resto)
                or (len(linea) <= 70 and re.search(r"\bN(?:ro|o|º|°)\.?\s*:?\s*(?:\d|$)", linea))):
            if primera == "acta" and ("_sesion" in n or (i + 1 < len(lineas) and
                                                         "_sesion" in textoNorm(lineas[i + 1]))):
                # «ACTA NRO. 011-2023 / SESION EXTRAORDINARIA – 21 DE ABRIL» arriba de una
                # «RESOLUCIÓN NRO. GAD-MI-071-2023-SG»: la sesión es la referencia, el documento
                # es la resolución (caso David 2026-12-21: el acta salía repetida)
                for sig in lineas[i + 1:i + 10]:
                    if re.match(r"_?resoluci[o0]n_", textoNorm(sig).lstrip("_")) and \
                            re.search(r"\d", sig):
                        return "resolucion", sig
            return primera, linea
    return "", ""


def tituloConNumero(texto: str) -> tuple[str, str] | None:
    """(tipo, título) si la hoja empieza con su propio título; el título incluye las 2 líneas
    siguientes solo cuando la línea del tipo no trae número («CONVENIO» / «33-PSM-2020»)."""
    tipo, linea = tipoPropio(texto)
    if not tipo:
        return None
    if re.search(r"\d", linea):
        return tipo, linea
    # «CONVENIO» / «33-PSM-2020»: la línea siguiente solo si es la continuación del número
    # (no «CONTRATO No: 002-…» ni «PROCESO: MCO-…», que son referencias a otros documentos)
    lineas = [x.strip() for x in (texto or "").splitlines() if x.strip()]
    i = lineas.index(linea) if linea in lineas else 0
    titulo = linea
    for sig in lineas[i + 1:i + 3]:
        if re.match(r"(?:N\s?[º°o.*]|Nro|No\.?\s|N[úu]m|\d)", sig, re.IGNORECASE):
            titulo += " " + sig
            break
    return tipo, titulo


def _tieneNumeroPropio(titulo: str) -> bool:
    """¿El título trae un número de documento? (las fechas 28/04/2022 no cuentan)"""
    return any(re.search(r"\d", m.group(0)) and re.search(r"[A-Za-z]|\d[-/]\d", m.group(0))
               and not _RE_FECHA.match(m.group(0).replace(" ", ""))
               for m in _RE_CODIGO.finditer(titulo)) or bool(_RE_NRO.search(titulo))


def _tipoCompatible(a: str, b: str) -> bool:
    return a == b or any(a in g and b in g for g in _COMPATIBLES)


def _sinValoresDeCampo(texto: str) -> str:
    """El texto sin los documentos que van como valor de un campo de ficha (los cita)."""
    lineas = (texto or "").splitlines()
    llenas = [i for i, x in enumerate(lineas) if x.strip()]
    quitar = set()
    for j, i in enumerate(llenas):
        if j and _esValorDeCampo([lineas[llenas[j - 1]].strip(), lineas[i].strip()], 1):
            quitar.add(i)
    return "\n".join(x for i, x in enumerate(lineas) if i not in quitar)


def verificar(b: Busqueda, textos: list[str]) -> tuple[bool | None, str]:
    """¿Las hojas elegidas (sus 2 primeras) son el documento que cita el índice?
    True = sí (su número, o su tipo en el encabezado); False = NO (es otra cosa);
    None = no se puede saber (sin texto legible, o el índice no dice tipo ni número).
    Devuelve también qué parece ser la primera hoja, para explicarlo.
    Pedido de David (2026-12-07): si el informe dice «Acta», al abrir el enlace tiene que verse
    un acta, no unos comprobantes de pago."""
    primeras = [_sinValoresDeCampo(t or "") for t in textos[:2]]
    que = queEs(primeras[0]) if primeras else ""
    if not any(len(t.strip()) >= MIN_TEXTO_VERIFICAR for t in primeras):
        return None, que
    from salida.titulo_documento import esOtraActa, tieneTitulo
    otra = esOtraActa(b.documento, primeras[0])
    if otra:
        # la recepción definitiva trae en su cuadro «ACTA DE RECEPCIÓN PROVISIONAL N° …»: la nombra,
        # no es ella (David 2026-12-23, fila 41 del 179)
        return False, otra
    if not b.codigos and not b.numeros and tieneTitulo(b.documento, primeras[0]):
        return True, que
    cabeza = textoNorm(" ".join("\n".join(t.splitlines()[:LINEAS_VERIFICAR]) for t in primeras))
    tipo_ok = (None if not b.tipo else
               any(("_" + w) in cabeza for w in _SINONIMOS.get(b.tipo, (b.tipo,))))
    cod = claveCodigo(" ".join(primeras))
    fuertes = [k for k in b.codigos if not esDebil(k)]
    # Pie de otro documento («Convenio N° 029-GPI-PS-2023 - (itb)» en cada hoja del convenio): la
    # hoja es de ESE documento; si no es el que se busca, solo lo cita (caso David 2026-12-21: el
    # oficio 0043-O y el contrato 041-GPI-PS-2021 salían con hojas de la cláusula primera)
    pie = pieDeOtro(primeras[0]) if primeras else None
    if pie:
        en_pie = claveCodigo(pie[1])
        suyo = any(_buscar(k, en_pie) for k in b.codigos) or (
            not b.codigos and b.tipo and _tipoCompatible(pie[0], b.tipo))
        if not suyo:
            return False, re.sub(r"^\W*\d{0,3}\W*", "", pie[1])
    # Caso David (2026-12-07): el índice dice «Contrato 003-MCO-GADAM-2021» y la hoja es un
    # MEMORANDO que cita ese contrato arriba. Si la hoja tiene su propio título de otro tipo,
    # no es el documento (aunque lleve el número: «INFORME … CONTRATO Nº 003» no es el contrato).
    tit = tituloConNumero(primeras[0]) if primeras else None
    propio = tit[0] if tit else ""
    def _esSuNumero(k: str, titulo: str) -> bool:
        t = claveCodigo(titulo)
        i = t.find(k)
        return i >= 0 and not re.search(r"[1-9]", t[:i])   # el PRIMER número (o→0 en la clave)
    def _casiSuNumero(k: str, titulo: str) -> bool:
        """«Memorando Nro. GPI-NA-DGV1I-2022-736-M»: lo que sigue al «Nro.» del título, con a lo
        sumo una letra distinta (OCR)."""
        t = claveCodigo(titulo)
        m = re.search(r"_(?:nr0|n0|n|num|numer0)_", t)
        if not m:
            return False
        kk = k.replace("_", "")
        resto = t[m.end():].replace("_", "")
        return any(_distancia(kk, resto[:len(kk) + d]) <= 1 for d in (-1, 0, 1))
    if tit and any(_esSuNumero(k, tit[1]) or _casiSuNumero(k, tit[1]) for k in fuertes):
        # su número completo en SU título: es él aunque el informe le diga «Informe» y el papel
        # diga «Memorando» (IMI-PS-2023-00654-M, caso David 2026-12-14)
        return True, que
    if b.tipo and propio and not _tipoCompatible(propio, b.tipo):
        return False, (" ".join(tit[1].strip(" |").split()) if propio == "resolucion" else que)
    # El número que pide el índice tiene que estar en el TÍTULO del documento. Un memorando
    # «PCIS-2020-01251-M» que dice «Con Memorando SC-2020-00557-M…» no es el SC (caso David
    # 2026-12-07), ni el «Oficio Nº 105-2021» es el «Proceso MCO-GADAMB-2021-002» que menciona.
    if tit and b.codigos:
        en_titulo = claveCodigo(tit[1])
        if any(_buscar(k, en_titulo) for k in b.codigos):
            return True, que
        if tipo_ok and any(codigoParecido(k, en_titulo) for k in b.codigos) and (
                not b.fecha or any(x in textoNorm(" ".join(primeras)) for x in _fechasTexto(b.fecha))):
            return True, que      # mismo tipo, año y número con otras siglas: lo dice la explicación
        if b.tipo == "comprobante" and tipo_ok and any(
                re.search(patronNumero(n, b.tipo), en_titulo) for n in b.numeros):
            return True, que      # «CE 2023/1504» y el título dice «COMPROBANTE DE EGRESO No. 1504»
        if _tieneNumeroPropio(tit[1]):
            return False, que
        if not b.tipo:
            # «Proceso MCO-…» no es un documento: un ACTA DE SUSPENSIÓN que lo nombra debajo
            # de su título es otro documento que lo cita (caso David 2026-12-07)
            return False, que
    enc = claveCodigo(" ".join(encabezado(t) for t in primeras))
    if any(mencionPropia(k, t, LINEAS_ENCABEZADO) for k in fuertes for t in primeras):
        return True, que          # IMI-OC-2021-00254-M arriba, como título: es ese documento
    if any(_buscar(k, cod) for k in fuertes) and tipo_ok is not False:
        # más abajo, pero el tipo coincide: vale solo si el número es SU identificador (arriba, no
        # dentro de un párrafo «Mediante oficio Nro. X, de 20 de julio…»). Regla David 2026-12-21
        if any(mencionPropia(k, t) for k in fuertes for t in primeras):
            return True, que
        return False, que or "otro documento que solo lo cita"
    # "Nro. 001-2022" lo tienen el acta, el oficio y el informe de ese año: también el tipo
    numero = (any(_buscar(k, cod) for k in b.codigos if esDebil(k)) or
              any(re.search(patronNumero(n, b.tipo), enc) for n in b.numeros))
    if numero and tipo_ok is not False:
        return True, que
    if fuertes and not any(codigoParecido(k, cod) for k in fuertes):
        # el índice da su número (029-GPI-PS-2023) y la hoja, con texto legible, no lo trae: no
        # basta con que diga «convenio» (caso David 2026-12-23: un check list «CONTROL DE
        # DOCUMENTOS CONVENIOS» salía como el Convenio 029-GPI-PS-2023)
        return False, que or "otro documento (no trae su número)"
    if tipo_ok is None:
        return None, que
    return tipo_ok, que


LINEAS_INICIO = 10      # un documento empieza con su tipo (OFICIO, INFORME, ACTA...) arriba
MAX_HOJAS_DOCUMENTO = 40


def pareceInicio(texto: str) -> bool:
    """True si la hoja es la PRIMERA de un documento: en sus primeras líneas hay una que empieza
    con un tipo (Oficio Nro., INFORME..., ACTA...). Una hoja que arranca a media tabla o a media
    frase es la continuación de otro documento."""
    if esHojaBanco(texto):
        return True          # el reporte del BCE empieza en su propia hoja (David 2026-12-16)
    lineas = [x.strip() for x in (texto or "").splitlines() if x.strip()][:LINEAS_INICIO]
    for i, linea in enumerate(lineas):
        if _esValorDeCampo(lineas, i):
            continue     # «LEVANTAMIENTO DE SUSPENSIÓN:» / «Resolución Nro. …»: lo cita
        n = textoNorm(linea)
        if any(n.startswith("_" + t) for t in TIPOS) or n.startswith(tuple("_" + t for t in _PLURALES)):
            return True
    return False


def extenderDocumento(textos: list[str], inicio: int, fuertes: list[str]) -> list[int]:
    """Hojas del documento que empieza en `inicio`: sigue mientras la hoja no tenga SU propio
    título con OTRO número fuerte (un encabezado que repite el mismo número, o una tabla con
    «Planilla 04», son el mismo documento). Caso David 2026-12-17: informe de 10 hojas."""
    hojas = [inicio]
    for i in range(inicio + 1, min(len(textos), inicio + MAX_HOJAS_DOCUMENTO)):
        t = textos[i] or ""
        if len(t.strip()) < 30:
            break
        tit = tituloConNumero(t)
        if tit:
            k = claveCodigo(tit[1])
            otros = [m.group(0) for m in re.finditer(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+){2,}", tit[1])
                     if re.search(r"[A-Za-z]", m.group(0)) and re.search(r"\d", m.group(0))]
            if otros and not any(f in k for f in fuertes):
                break
        hojas.append(i)
    return hojas


def documentoCompleto(textos: list[str], paginas: list[int]) -> tuple[list[int], str] | None:
    """Si las hojas halladas son un PEDAZO de otro documento (la primera no es inicio), devuelve
    (todas las hojas de ese documento, qué documento es). None si ya empiezan bien o no se sabe.
    Pedido de David (2026-12-07): el índice citaba «Proceso MCO-GADAMB-2021-002» y se sacaba
    solo la hoja 2 de un informe que lo menciona."""
    if not paginas or not textos:
        return None
    p0 = paginas[0]
    if len((textos[p0] or "").strip()) < MIN_TEXTO_VERIFICAR or pareceInicio(textos[p0]):
        return None
    inicio = None
    for i in range(p0 - 1, max(-1, p0 - MAX_HOJAS_DOCUMENTO), -1):
        if pareceInicio(textos[i]):
            inicio = i
            break
    if inicio is None:
        return None
    fin = paginas[-1]
    while fin + 1 < len(textos) and fin + 1 - inicio < MAX_HOJAS_DOCUMENTO and \
            not pareceInicio(textos[fin + 1]) and len((textos[fin + 1] or "").strip()) >= 30:
        fin += 1
    return list(range(inicio, fin + 1)), queEs(textos[inicio])


def nombreDocumento(meta: dict, tipos_validos, texto: str = "") -> str:
    """'Oficio Nro. 105-2021' / titulo leido de la hoja / 'Documento'."""
    tipo = meta.get("tipo") or ""
    numero = re.sub(r"[^\w./-]+", "", meta.get("numero") or "")
    if tipo in tipos_validos and numero and tipo not in ("Informe", "Documento"):
        return f"{tipo} Nro. {numero}"
    titulo = tituloDe(texto)
    if titulo:
        return titulo
    if tipo not in tipos_validos:
        tipo = "Documento"
    return f"{tipo} Nro. {numero}" if numero else tipo


# ============================================ trabajo propio de David (no es respaldo de nada)
_RE_PROPIO_NOMBRE = re.compile(
    r"informe[\W_]*(?:de[\W_]*)?visita|reunion[\W_]*de[\W_]*trabajo|ayuda[\W_]*memoria|"
    r"acta[\W_]*de[\W_]*reunion[\W_]*de[\W_]*liquidacion", re.IGNORECASE)
_RE_PROPIO_TEXTO = re.compile(
    r"reunion de trabajo para la liquidacion|informe de (?:la )?visita (?:tecnica|de campo|de "
    r"verificacion|al convenio)|informe de visita|visita de verificacion del convenio",
    re.IGNORECASE)


def esTrabajoPropio(nombre: str, texto: str = "") -> bool:
    """Informe de visita, reunión de trabajo de liquidación…: lo hace el técnico que cierra el
    convenio. Sirve como respaldo de SÍ MISMO, nunca de los documentos que menciona
    (caso David 2026-12-07: «Consultoría CDC-GADAMB-001-2020» salía de su informe de visita)."""
    if _RE_PROPIO_NOMBRE.search(_sinTildes(nombre or "")):
        return True
    t = " ".join(_sinTildes(texto or "").lower().split())[:3000]
    return bool(_RE_PROPIO_TEXTO.search(t))


def pideTrabajoPropio(documento: str) -> bool:
    """La fila del índice pide justamente un informe de visita / reunión: ahí sí vale."""
    return bool(_RE_PROPIO_NOMBRE.search(_sinTildes(documento or "")) or
                re.search(r"visita|reuni[oó]n de trabajo", documento or "", re.IGNORECASE))


def comprobar(b: Busqueda, textos: list[str], paginas: list[int] | None
              ) -> tuple[bool | None, str, list[int] | None, bool]:
    """Como verificar(), pero mirando el documento ENTERO cuando las hojas halladas son un
    pedazo (empiezan a media página). Devuelve (ok, qué es, hojas a entregar, ampliado):
    - la hoja 5 de un contrato que empieza en la 3 → (True, …, [3..], True): va el contrato entero;
    - la hoja 2 de un informe que solo cita el contrato → (False, «Informe…», [hojas del informe], True)."""
    pags = list(paginas) if paginas else list(range(len(textos)))
    if not pags or not textos:
        return None, "", paginas, False
    primero = textos[pags[0]] or ""
    if len(primero.strip()) >= MIN_TEXTO_VERIFICAR and not pareceInicio(primero):
        comp = documentoCompleto(textos, pags)
        if comp:
            hojas, que = comp
            ok, que2 = verificar(b, [textos[i] for i in hojas[:2]])
            fuertes = [k for k in b.codigos if not esDebil(k)]
            if ok is not False and fuertes and not any(
                    mencionPropia(k, textos[i]) for k in fuertes for i in hojas[:2]) and any(
                    _buscar(k, claveCodigo(textos[i] or "")) for k in fuertes for i in pags):
                # el número estaba en un párrafo de las hojas halladas y el documento que las
                # contiene no lo lleva como suyo: ese documento solo lo CITA (caso David
                # 2026-12-21: el oficio 0043-O dentro del Documento técnico 004-SPC-GPI-2023)
                ok = False
            return ok, que2 or que, hojas, True
        ok, que = verificar(b, [textos[i] for i in pags[:2]])
        return (None if ok else ok), que, paginas, False   # pedazo sin inicio: no se puede afirmar
    ok, que = verificar(b, [textos[i] for i in pags[:2]])
    return ok, que, paginas, False


_RE_CIERRE = re.compile(
    r"lo_certifico|para_constancia|en_fe_de_lo_cual|firman|suscriben|atentamente|"
    r"sin_otro_particular|elaborado_por|revisado_por|aprobado_por|se_clausura|se_levanta_la_sesion|"
    r"secretari[oa]_general|conformidad|firma_electronica|firmado_electronicamente|"
    r"documento_firmado|cordialmente|saludos")
TIPOS_CON_FIRMA = ("acta", "convenio", "contrato", "resolucion", "adenda")
MAX_HOJAS_INCOMPLETO = 3


def pareceIncompleto(b: Busqueda, textos: list[str]) -> bool:
    """Un acta/convenio/contrato/resolución corto (≤3 hojas) cuya última hoja no tiene cierre ni
    firmas (lo certifico, para constancia, atentamente…) está cortado. Caso David 2026-12-07:
    «Acta Nro. 21-2020» de 1 hoja que termina a media frase en los considerandos."""
    if textos and hojasQueFaltan(textos)[0]:
        return True                  # dice «1/2» y falta la 2/2 (cualquier tipo)
    if b.tipo not in TIPOS_CON_FIRMA or not textos or len(textos) > MAX_HOJAS_INCOMPLETO:
        return False
    ultima = textos[-1] or ""
    if len(ultima.strip()) < MIN_TEXTO_VERIFICAR:
        return False                 # sin texto legible: no se sabe
    return not _RE_CIERRE.search(textoNorm(ultima))



_RE_PAGINACION = re.compile(r"^\s*(?:p[áa]g(?:ina)?\.?\s*)?(\d{1,2})\s*(?:/|de)\s*(\d{1,2})\s*$",
                            re.IGNORECASE)


def paginacion(texto: str) -> tuple[int, int] | None:
    """«1/2» (pie de Quipux) o «Página 1 de 3» en las últimas líneas de la hoja."""
    for linea in [x.strip() for x in (texto or "").splitlines() if x.strip()][-8:][::-1]:
        m = _RE_PAGINACION.match(linea)
        if m and 1 <= int(m.group(1)) <= int(m.group(2)) <= 60:
            return int(m.group(1)), int(m.group(2))
    return None


def hojasQueFaltan(textos: list[str]) -> tuple[list[int], int]:
    """Si las hojas dicen «1/2» y no está la «2/2»: ([2], 2). ([], 0) si no se sabe o está todo."""
    vistas, total = set(), 0
    for t in textos:
        pg = paginacion(t)
        if pg:
            vistas.add(pg[0])
            total = max(total, pg[1])
    if not total or not vistas:
        return [], 0
    return [k for k in range(1, total + 1) if k not in vistas], total


def esPedazo(texto: str) -> bool:
    """Hoja con texto que no empieza con un título (va a media página de otro documento)."""
    return len((texto or "").strip()) >= MIN_TEXTO_VERIFICAR and not pareceInicio(texto)



def esPrimeraHoja(texto: str) -> bool:
    """Primera hoja de un oficio/memorando de Quipux: trae PARA:/ASUNTO: arriba. Las siguientes
    repiten el encabezado («Memorando No. X») pero no tienen ASUNTO."""
    cabeza = textoNorm("\n".join([x for x in (texto or "").splitlines() if x.strip()][:30]))
    return "_asunto_" in cabeza or "_para_" in cabeza


def esContinuacion(b: Busqueda, texto: str) -> bool:
    """Hoja 2, 3… del MISMO documento suelta en otro archivo: su encabezado repite el número
    (en el título) y no es una primera hoja."""
    tit = tituloConNumero(texto)
    if not tit or not b.codigos or esPrimeraHoja(texto):
        return False
    return any(_buscar(k, claveCodigo(tit[1])) for k in b.codigos)


# ---------------------------------------------------------------------------------------------
# Citas por lo que DICE el documento (sin número): «con fecha 14 de agosto de 2024 se aprobaron
# los estudios definitivos» (caso David 2026-12-15, convenio 029: estudios definitivos y reporte
# del BCE). El índice da el nombre y la fecha; se busca en el texto de los otros PDF una frase con
# esas palabras cerca de esa fecha.
_VACIAS_CITA = {"de", "del", "la", "las", "el", "los", "y", "e", "en", "a", "al", "por", "para",
                "con", "que", "se", "su", "sus", "o", "u", "un", "una", "nro", "no", "n", "num",
                "numero", "segun", "sobre", "entre", "como", "fecha", "documento", "documentos",
                "copia", "archivo", "anexo", "anexos", "adjunto", "digital", "fisico", "original",
                "firmado", "firmada", "signed", "pdf", "cita", "indirecta", "citado", "citada",
                "carpeta", "pag", "pags", "pagina", "paginas", "hoja", "hojas", "ver", "mismo"}
_SINONIMOS_CITA = {"bce": ("bce", "banco_central"), "gpi": ("gpi", "gobierno_provincial"),
                   "gad": ("gad", "gobierno_autonomo")}
VENTANA_CITA = 320          # caracteres alrededor de la fecha donde tienen que estar las palabras
_RE_HECHO = re.compile(r"_(?:aprob|entreg|emit|suscri|firm|acredit|recib|present(?:o|a|ad|aron)|remit|transfer|"
                       r"debit|deposit)")
# una obligación («se compromete a elaborar los estudios», cláusula tercera) no es el documento
_RE_OBLIGACION = re.compile(r"_(?:compromet|oblig|deber[aá]n?_|encarg|elaborar_|realizar_|"
                            r"contratar_|financiar_)")


def palabrasCita(documento: str, excluir: list[str] = ()) -> list[tuple[str, ...]]:
    """Palabras que dicen QUÉ es el documento (hasta 4), cada una con sus formas: raíz de 5
    letras («estudios» -> «estud») o sinónimos (BCE / Banco Central). Sin números, fechas, meses
    ni las palabras del número del convenio."""
    fuera = set()
    for x in excluir:
        fuera |= {p for p in textoNorm(x).strip("_").split("_") if p}
    sin_fechas = re.sub(r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b", " ", documento or "")
    sin_fechas = re.sub(r"\(.*?\)", " ", sin_fechas)       # notas: «(págs. 3-4)», «(cita …)»
    salida: list[tuple[str, ...]] = []
    for p in textoNorm(sin_fechas).strip("_").split("_"):
        if (len(p) < 3 and p not in _SINONIMOS_CITA) or any(c.isdigit() for c in p) \
                or p in _VACIAS_CITA or p in _MESES or p in fuera:
            continue
        formas = _SINONIMOS_CITA.get(p, (p[:5] if len(p) > 5 else p,))
        if formas not in salida:
            salida.append(formas)
        if len(salida) == 4:
            break
    return salida


# nombres de «papel» que no dicen de qué trata (sí cuentan «estudios», «planilla», «contrato»)
_GENERICAS_CITA = ("repor", "infor", "ofici", "memor", "regis", "docum", "certi", "compr",
                   "solic", "notif", "acta", "impre")


def _esTipo(formas: tuple[str, ...]) -> bool:
    return formas[0] in _GENERICAS_CITA


def necesarias(palabras: list[tuple[str, ...]]) -> tuple[list[tuple[str, ...]], int]:
    """Las palabras que cuentan (el tipo genérico «reporte», «informe» solo si es la única) y
    cuántas tienen que aparecer."""
    propias = [p for p in palabras if not _esTipo(p)] or palabras
    if len(propias) <= 2:
        return propias, len(propias)
    return propias, max(2, -(-len(propias) * 6 // 10))


def _fechasCita(f: date) -> list[str]:
    return _fechasTexto(f) + [f"_{f.day}_{f.month}_{f.year}_", f"_{f.day:02d}_{f.month:02d}_{f.year % 100:02d}_"]


def _hay(formas: tuple[str, ...], t: str) -> int:
    """Posición de la palabra (cualquiera de sus formas) en el texto normalizado, -1 si no está."""
    pos = [t.find("_" + f) for f in formas]
    pos = [p for p in pos if p >= 0]
    return min(pos) if pos else -1


def _frase(t: str, ini: int, fin: int) -> str:
    """El pedazo del texto normalizado como frase legible (palabras enteras)."""
    ini = t.rfind("_", 0, max(ini, 1))
    fin = t.find("_", fin)
    s = t[max(ini, 0):fin if fin > 0 else None].strip("_").replace("_", " ")
    return " ".join(s.split())


def citaEnTexto(palabras: list[tuple[str, ...]], fecha: date | None, texto: str) -> str | None:
    """Si el texto (una hoja) cita el documento: la frase donde lo cita; si no, None.
    Con fecha: las palabras cerca de la fecha. Sin fecha: las dos primeras palabras seguidas y un
    verbo de hecho («se aprobaron», «se entregó»…) al lado."""
    propias, minimo = necesarias(palabras)
    if not propias:
        return None
    t = textoNorm(texto)
    if fecha is not None:
        for f in _fechasCita(fecha):
            i = t.find(f)
            while i >= 0:
                a, b = max(0, i - VENTANA_CITA), i + len(f) + VENTANA_CITA
                ventana = t[a:b]
                pos = [_hay(p, ventana) for p in propias]
                hallados = [x for x in pos if x >= 0]
                if len(hallados) >= minimo:
                    ini = min(hallados + [i - a]) + a
                    fin = max([x + 12 for x in hallados] + [i - a + len(f)]) + a
                    return _frase(t, max(ini - 60, a), min(fin + 60, b))
                i = t.find(f, i + 1)
        return None
    if len(propias) < 2:
        return None
    r = re.compile(r"_(?:%s)[a-z0-9]*_(?:[a-z0-9]+_){0,2}?(?:%s)[a-z0-9]*_" % (
        "|".join(map(re.escape, propias[0])), "|".join(map(re.escape, propias[1]))))
    for m in r.finditer(t):
        a, b = max(0, m.start() - 90), m.end() + 90
        # «Mediante Acta de asamblea parroquial la comunidad priorizó…» (cláusula primera del
        # convenio 029, David 2026-12-21): «mediante / con / según» justo antes también es cita
        antes = t[max(0, m.start() - 25):m.start() + 1]
        if (_RE_HECHO.search(t[a:b]) or _RE_INTRO_CITA.search(antes)) and \
                not _RE_OBLIGACION.search(t[a:b]):
            return _frase(t, a, b)
    return None


_RE_INTRO_CITA = re.compile(r"_(?:mediante|segun|con_(?:el_|la_)?|en_referencia_a(?:l)?|"
                            r"de_acuerdo_(?:al|a_la|con))_(?:[a-z]+_){0,2}$")


def datosDelConvenio(textos: list[str], convenio: str = "") -> list[tuple[str, str]]:
    """Lo propio del convenio para reconocer sus hojas en un reporte sin número ni fecha: su
    número (19-GPI-PS-2023) y los montos que cita el índice (USD 51.562,00). (clave, texto)."""
    salida: list[tuple[str, str]] = []
    if convenio:
        salida.append((textoNorm(convenio), convenio))
    for t in textos:
        for m in _RE_MONTO.finditer(t or ""):
            k = textoNorm(m.group(1))
            # montos chicos (comisiones, 18,05) salen en cualquier hoja del banco
            if len(re.sub(r"_", "", k)) >= 6 and k not in [x for x, _ in salida]:
                salida.append((k, "USD " + m.group(1)))
    return salida


def esReporteBanco(palabras: list[tuple[str, ...]]) -> bool:
    """La fila pide un reporte del banco («Reporte BCE», «movimientos bancarios»)."""
    return any(p[0] in ("bce", "banco") or p[0].startswith(("bancar", "movim")) for p in palabras)


# hoja del banco: «Dirección de Servicios Bancarios: Lotes por Institución», «BANCO CENTRAL DEL
# ECUADOR», «Movimientos MUN. IBARRA»
_BANCO_CAB = ("_banco_central", "_servicios_bancar", "_lotes_por_instit", "_movimient")
# comprobante de egreso del Municipio: dice «BCE MUN. IBARRA» pero NO es el reporte del banco
_COMPROBANTE = re.compile(r"_(?:c_)?egres[o0]_|_comprobante_")
_RE_EGRESO = re.compile(r"egres[o0]_(\d{4})_0*(\d{2,6})_")


def esHojaBanco(texto: str) -> bool:
    """Hoja del reporte del banco: «BANCO CENTRAL DEL ECUADOR» con «Movimientos» o «Servicios
    Bancarios» en sus primeras líneas (no el comprobante del Municipio, que dice «BCE MUN.»)."""
    lineas = [x for x in (texto or "").splitlines() if x.strip()][:15]
    cab = textoNorm(" ".join(lineas))
    return "_banco_central" in cab and any(b in cab for b in _BANCO_CAB[1:])


def _esComprobante(texto: str) -> bool:
    # la tabla del banco tiene una columna «Comprobante»: esa hoja no es un comprobante
    return not esHojaBanco(texto) and bool(_COMPROBANTE.search(textoNorm(encabezado(texto or ""))))


def hojasPorDatos(palabras: list[tuple[str, ...]], datos: list[tuple[str, str]],
                  textos: list[str]) -> list[tuple[int, str]]:
    """Reporte del banco sin número ni fecha en el índice («Reporte BCE»): las hojas del banco
    (Banco Central, Servicios Bancarios, Movimientos) que traen un dato propio del convenio: su
    número, un monto del índice, o el número de egreso del
    comprobante del Municipio que está en el mismo PDF. El comprobante de egreso (dice «BCE MUN.
    IBARRA») NO es el reporte. Caso David 2026-12-16: «movientos BCE pg36.pdf», hoja 1 el
    comprobante CE 2023/1755 y la última hoja el movimiento del BCE (Ref.: 2023/1755).
    Devuelve [(hoja, dato mostrado)]."""
    if not datos or not esReporteBanco(palabras):
        return []
    normas = [textoNorm(t or "") for t in textos]
    datos = list(datos)
    # el número de egreso del comprobante del convenio (el banco lo pone como «Ref.: 2023/1755»)
    for t, n in zip(textos, normas):
        if _esComprobante(t) and any(tieneDato(k, n) for k, _ in datos):
            for m in _RE_EGRESO.finditer(n):
                k = f"_{m.group(1)}_{m.group(2)}_"
                if k not in [x for x, _ in datos]:
                    datos.append((k, f"egreso {m.group(1)}/{m.group(2)}"))
    fuertes, flojas = [], []
    for i, (texto, t) in enumerate(zip(textos, normas)):
        if _esComprobante(texto):
            continue
        dato = next((v for k, v in datos if tieneDato(k, t)), None)
        if not dato:
            # la tabla del banco escaneada: el monto con letras en vez de dígitos
            dato = next((v for k, v in datos if v.startswith("USD") and tieneMontoOcr(k, t)), None)
        if not dato:
            continue
        lineas = [x for x in (texto or "").splitlines() if x.strip()][:15]
        cab = textoNorm(" ".join(lineas))
        if any(b in cab for b in _BANCO_CAB):
            fuertes.append((i, dato))
        elif "_banco_central" in t:
            flojas.append((i, dato))
    return fuertes or flojas


def encabezadoDice(palabras: list[tuple[str, ...]], fecha: date | None, texto: str) -> bool:
    """¿La hoja ES ese documento? Sus palabras en el encabezado y su fecha en la hoja (p. ej. el
    reporte del BCE dentro del PDF de Financiero)."""
    if fecha is None:
        return False
    propias, minimo = necesarias(palabras)
    if not propias or (len(propias) < 2 and propias[0][0] not in _SINONIMOS_CITA):
        return False
    # solo líneas cortas del inicio (títulos, membrete), no una frase que lo cite
    titulos = [x for x in encabezado(texto).splitlines() if x.strip()][:6]
    cab = textoNorm(" ".join(x for x in titulos if len(x.strip()) <= 70))
    if sum(_hay(p, cab) >= 0 for p in propias) < minimo:
        return False
    t = textoNorm(texto)
    return any(f in t for f in _fechasCita(fecha))


def fraseCodigo(texto: str, mostrados: list[str]) -> str:
    """La frase de la hoja donde aparece el número citado (para mostrarla en el informe)."""
    t = textoNorm(texto)
    for m in mostrados:
        k = textoNorm(m).strip("_")
        i = t.find(k) if k else -1
        if i >= 0:
            return _frase(t, max(0, i - 120), i + len(k) + 80)
        # el OCR perdió un guion: «2021012» por «2021-012»
        partes = [re.escape(x) for x in k.split("_") if x]
        m2 = re.search("_" + "_?".join(partes) + "_", t) if len(partes) >= 3 else None
        if m2:
            return _frase(t, max(0, m2.start() - 120), m2.end() + 80)
    return ""
