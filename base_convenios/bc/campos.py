"""Saca de un convenio de cogestión: número, fecha, parroquia, barrio(s), calle(s), persona que suscribe y cédula.

Busca en tres lugares y los compara:
  - el título ("... LOS MORADORES DE LA CALLE X, PERTENECIENTES AL BARRIO Y DE LA PARROQUIA Z DEL CANTÓN IBARRA"),
  - la comparecencia ("por otra parte, el señor N en su calidad de representante de la Calle X de la Parroquia Z"),
  - las firmas del final ("SEÑOR N / REPRESENTANTE DE LA CALLE / C.C. 1234567890").
Lo que no encuentra queda vacío y marcado para revisar: nunca se inventa un dato.
"""
from __future__ import annotations

import difflib
import re
import unicodedata
from dataclasses import dataclass, field

CAMPOS = ["numero", "fecha", "parroquia", "barrios", "calles", "tramo", "persona", "cedula", "beneficiarios"]
OBLIGATORIOS = ["numero", "parroquia", "barrios", "calles", "persona"]
NOMBRES_CAMPO = {"numero": "número", "fecha": "fecha", "parroquia": "parroquia", "barrios": "barrio",
                 "calles": "calle", "tramo": "tramo", "persona": "persona que suscribe", "cedula": "cédula",
                 "beneficiarios": "beneficiarios"}

# Parroquias del cantón Ibarra (para escribirlas siempre igual)
PARROQUIAS = {
    "SAN FRANCISCO": ["SAN FRANCISCO"],
    "EL SAGRARIO": ["EL SAGRARIO", "SAGRARIO"],
    "CARANQUI": ["CARANQUI"],
    "ALPACHACA": ["ALPACHACA", "GUAYAQUIL DE ALPACHACA"],
    "LA DOLOROSA DEL PRIORATO": ["LA DOLOROSA DEL PRIORATO", "LA DOLOROSA DE PRIORATO", "DOLOROSA DEL PRIORATO",
                                 "PRIORATO", "EL PRIORATO", "LA DOLOROSA DE EL PRIORATO"],
    "SAN ANTONIO": ["SAN ANTONIO", "SAN ANTONIO DE IBARRA"],
    "LA ESPERANZA": ["LA ESPERANZA", "ESPERANZA"],
    "ANGOCHAGUA": ["ANGOCHAGUA"],
    "AMBUQUÍ": ["AMBUQUI"],
    "SALINAS": ["SALINAS"],
    "LA CAROLINA": ["LA CAROLINA", "CAROLINA"],
    "LITA": ["LITA"],
}

TIPOS_VIA = (r"CALLES?|PASAJES?|AVENIDAS?|AV\.?|AVDA\.?|CARRERAS?|CAMINOS?|VIAS?|SENDEROS?|ESCALINATAS?|"
             r"CALLEJON(?:ES)?|PSJE\.?|PJE\.?|PROLONGACION|TRANSVERSAL|DIAGONAL|PEATONAL|RAMAL|ENTRADA|CARRETERO")

MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
         "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}

_UNIDADES = {"UN": 1, "UNO": 1, "PRIMERO": 1, "PRIMER": 1, "DOS": 2, "TRES": 3, "CUATRO": 4, "CINCO": 5,
             "SEIS": 6, "SIETE": 7, "OCHO": 8, "NUEVE": 9, "DIEZ": 10, "ONCE": 11, "DOCE": 12, "TRECE": 13,
             "CATORCE": 14, "QUINCE": 15, "DIECISEIS": 16, "DIECISIETE": 17, "DIECIOCHO": 18, "DIECINUEVE": 19,
             "VEINTE": 20, "VEINTIUN": 21, "VEINTIUNO": 21, "VEINTIDOS": 22, "VEINTITRES": 23,
             "VEINTICUATRO": 24, "VEINTICINCO": 25, "VEINTISEIS": 26, "VEINTISIETE": 27, "VEINTIOCHO": 28,
             "VEINTINUEVE": 29, "TREINTA": 30}

TITULOS_PERSONA = r"(?:SE[NÑ]OR(?:A|ITA|ES|AS)?|SR(?:A|TA|ES)?\.?|SRES\.?|DON|DO[NÑ]A|ING\.?|INGENIER[OA]|LCDO\.?|LCDA\.?|LIC\.?|" \
                  r"LICENCIAD[OA]|ABG\.?|AB\.?|ABOGAD[OA]|DR\.?|DRA\.?|DOCTOR(?:A)?|ARQ\.?|TLGO\.?|TLGA\.?|TEC\.?|PROF\.?|MSC\.?|" \
                  r"MGS\.?|MGTR\.?|ECON\.?|CIUDADAN[OA])"

NO_ES_NOMBRE = ("CONVENIO", "CLAUSULA", "GAD", "ALCALDE", "MUNICIPAL", "GOBIERNO", "PROVINCIA", "MAIL", "CORREO",
                "TELEFONO", "DIRECCION", "CANTON", "REPRESENTANTE", "CONSTANCIA", "FIRMA", "ELABORADO", "REVISADO",
                "APROBADO", "PARROQUIA", "CALLE", "OBRAS", "PRESUPUESTO", "TOTAL", "IBARRA", "PRESIDENTE", "CEDULA",
                "PAGINA", "MORADORES", "FRENTISTAS", "DIRECTOR", "DIRECTORA", "PROCURADOR", "SINDICO", "TESTIGO")


@dataclass
class Resultado:
    valores: dict = field(default_factory=lambda: {c: "" for c in CAMPOS})
    revisar: dict = field(default_factory=dict)   # campo -> por qué hay que mirarlo
    notas: list = field(default_factory=list)      # avisos generales (OCR, repetido, error...)
    barrios_lista: list = field(default_factory=list)
    claves: list = field(default_factory=list)     # claves catastrales de la tabla de frentistas

    def marcar(self, campo: str, motivo: str):
        if campo not in self.revisar:
            self.revisar[campo] = motivo

    def a_dict(self) -> dict:
        return {"valores": dict(self.valores), "revisar": dict(self.revisar), "notas": list(self.notas),
                "barrios_lista": list(self.barrios_lista), "claves": list(self.claves)}


# ----------------------------------------------------------------------------- texto
def _base(c: str) -> str:
    if c in "ñÑ":
        return "N"
    d = unicodedata.normalize("NFD", c)
    return (d[0] if d else c).upper()[:1] or c


def plano(texto: str) -> str:
    t = texto.replace(" ", " ").replace("–", "-").replace("—", "-").replace("‑", "-")
    t = re.sub(r"([A-Za-zÁÉÍÓÚÑáéíóúñ])-\s*\n\s*([a-záéíóúñ])", r"\1\2", t)  # palabras cortadas por OCR
    return re.sub(r"\s+", " ", t).strip()


def sin_tildes(texto: str) -> str:
    """Mayúsculas sin tildes, con EL MISMO largo que el original (así las posiciones sirven para los dos)."""
    return "".join(_base(c) for c in texto)


def limpio(s: str) -> str:
    s = re.sub(r"\s+", " ", s or "").strip(" ,;:.-–\"“”'")
    for _ in range(3):  # paréntesis sueltos en las puntas (los que cierran bien se quedan)
        if s.endswith("(") or (s.endswith(")") and s.count(")") > s.count("(")):
            s = s[:-1].strip(" ,;:.-–")
        if s.startswith(")") or (s.startswith("(") and s.count("(") > s.count(")")):
            s = s[1:].strip(" ,;:.-–")
    return s.upper()


def clave(s: str) -> str:
    return re.sub(r"[^A-Z0-9 ]", "", sin_tildes(s or "")).strip()


def parecido(a: str, b: str) -> float:
    ta, tb = set(clave(a).split()), set(clave(b).split())
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / max(len(ta), len(tb))


def _numero_palabras(s: str) -> int | None:
    s = clave(s).replace(" Y ", " ")
    if s.isdigit():
        return int(s)
    total = 0
    for p in s.split():
        if p not in _UNIDADES:
            return None
        total += _UNIDADES[p]
    return total or None


def _anio(s: str) -> int | None:
    s = clave(s)
    if re.fullmatch(r"(19|20)\d\d", s):
        return int(s)
    m = re.fullmatch(r"DOS MIL(?: (.+))?", s)
    if not m:
        return None
    if not m.group(1):
        return 2000
    resto = _numero_palabras(m.group(1))
    return 2000 + resto if resto else None


# ----------------------------------------------------------------------------- número
RE_NUMERO = re.compile(
    r"CONVENIO\s*(?:DE\s+COGESTION\s*)?(?:NRO|NO|N[°º]|NUMERO|NUM|N)\s*\.?\s*[:.]?\s*"
    r"([0-9OIL]{1,4}\s*-\s*(?:[A-Z]{2,8}\s*-\s*){1,4}(?:19|20)\d\d)")
RE_NUMERO_SUELTO = re.compile(r"(?<![A-Z0-9-])(\d{1,4}\s*-\s*(?:[A-Z]{2,8}\s*-\s*){1,4}(?:19|20)\d\d)(?![0-9])")


def normalizar_numero(s: str) -> str:
    s = re.sub(r"\s+", "", s).replace("–", "-")
    partes = s.split("-")
    partes[0] = partes[0].replace("O", "0").replace("I", "1").replace("L", "1")
    return "-".join(partes)


def buscar_numero(n_inicio: str, nombre_archivo: str, r: Resultado) -> str:
    m = RE_NUMERO.search(n_inicio)
    if m:
        return normalizar_numero(m.group(1))
    m = RE_NUMERO_SUELTO.search(n_inicio[:3000])
    if m:
        r.marcar("numero", "no dice «CONVENIO NRO.»: se tomó el primer número con ese formato")
        return normalizar_numero(m.group(1))
    na = sin_tildes(nombre_archivo).replace("_", " ")
    m = RE_NUMERO_SUELTO.search(na)
    if m:
        r.marcar("numero", "no está en el texto: se tomó del nombre del archivo")
        return normalizar_numero(m.group(1))
    m = re.search(r"CONVENIO\s*(?:NRO|NO|N)?\.?\s*(\d{1,4})\b", na)
    if m:
        r.marcar("numero", "solo el nombre del archivo tiene el número (incompleto)")
        return m.group(1)
    r.marcar("numero", "no se encontró")
    return ""


# ----------------------------------------------------------------------------- título y comparecencia
def _cortar(n: str, desde: int, finales: list[str], maximo: int = 600) -> int:
    fin = min(len(n), desde + maximo)
    for f in finales:
        m = re.compile(f).search(n, desde, fin)
        if m:
            fin = m.start()
    return fin


FIN_TRAMO = [r",?\s*PERTENECIENTES?\b", r",\s*BARRIOS?\b", r",\s*SECTOR(?:ES)?\b", r",?\s*UBICAD[OA]S?\b", r",?\s*(?:DE|DEL|EN)\s+(?:LOS\s+|LAS\s+|EL\s+|LA\s+)?BARRIOS?\b",
             r",?\s*(?:DE\s+LA\s+|EN\s+LA\s+|DE\s+)?PARROQUIA\b", r",?\s*DEL\s+CANTON\b", r"\s+COMPARECIENTES\b"]
FIN_BARRIO = [r",?\s*(?:DE\s+LA\s+|EN\s+LA\s+|DE\s+)?PARROQUIA\b", r",?\s*DEL\s+CANTON\b", r"\s+COMPARECIENTES\b"]
FIN_PARROQUIA = [r"\s*,", r"\s+DEL\s+CANTON\b", r"\s+CANTON\b", r"\s+DE\s+IBARRA\b(?!\s*,)", r"\s*\.\s", r"\s+COMPARECIENTES\b",
                 r"\s+PROVINCIA\b", r"\s+EN\s+(?:SU|SUS)\s+CALIDAD", r"\s*;"]


def _titulo(n: str) -> tuple[int, int] | None:
    m = re.search(r"CONVENIO\s+DE\s+(?:COGESTION|COOPERACION|COFINANCIAMIENTO|COLABORACION)", n)
    if not m:
        m = re.search(r"\bY\s+(?:LOS\s+)?MORADORES\b", n)
        if not m:
            return None
    fin = _cortar(n, m.start(), [r"\bCOMPARECIENTES\b", r"\bEN\s+LA\s+CIUDAD\s+DE\b"], 1500)
    return m.start(), fin


def _parroquia_en(o: str, n: str, a: int, b: int) -> str:
    m = re.compile(r"PARROQUIA\s+(?:URBANA\s+|RURAL\s+)?(?:DE\s+(?=[A-Z]))?").search(n, a, b)
    if not m:
        return ""
    fin = _cortar(n, m.end(), FIN_PARROQUIA, 60)
    return limpio(o[m.end():fin])


def _tramo_en(o: str, n: str, a: int, b: int) -> str:
    m = re.compile(r"MORADORES\s+(?:Y\s+FRENTISTAS\s+)?(?:DE\s+(?:LA|LAS|EL|LOS)\s+|DEL\s+|DE\s+)").search(n, a, b)
    if m:
        ini = m.end()
    else:
        m = re.compile(rf"\b(?:{TIPOS_VIA})\s").search(n, a, b)
        if not m:
            return ""
        ini = m.start()
    fin = _cortar(n, ini, FIN_TRAMO, 500)
    return limpio(o[ini:min(fin, b)])


def _barrios_en(o: str, n: str, a: int, b: int) -> tuple[str, bool]:
    m = re.compile(r"PERTENECIENTES?\s+(?:AL|A\s+LOS|A\s+LAS|A\s+LA|A\s+EL|A)\s+").search(n, a, b)
    if m:
        ini = m.end()
    else:
        m = re.compile(r"(?:\b(?:DE|DEL|EN)\s+(?:LOS\s+|LAS\s+|EL\s+|LA\s+)?|,\s*)(?=BARRIOS?\b)").search(n, a, b)
        if not m:
            return "", False
        ini = m.end()
    p = re.compile(r"(BARRIOS?|SECTOR(?:ES)?|COMUNIDAD(?:ES)?|URBANIZACION(?:ES)?|LOTIZACION(?:ES)?|CIUDADELAS?|"
                   r"COOPERATIVAS?|CONJUNTOS?)\s+").match(n, ini)
    plural = False
    if p:
        palabra = p.group(1)
        plural = palabra.endswith(("S", "ES"))
        if palabra.startswith("BARRIO"):
            ini = p.end()
    fin = _cortar(n, ini, FIN_BARRIO, 300)
    return limpio(o[ini:min(fin, b)]), plural


def _persona_comparecencia(o: str, n: str) -> tuple[str, str, int, int]:
    """(nombre, cédula, inicio, fin) del tramo "por otra parte, el señor ..." de la comparecencia."""
    m = re.search(r"POR\s+OTRA\s+PARTE\s*,?\s*", n)
    if not m:
        return "", "", -1, -1
    ini = m.end()
    pref = re.compile(rf"(?:(?:EL|LA|LOS|LAS)\s+)?(?:{TITULOS_PERSONA}\s+)*").match(n, ini)
    if pref:
        ini = pref.end()
    fin_frase = _cortar(n, ini, [r"\s+DE\s+LA\s+PARROQUIA\b.{0,80}?\.", r"\s+CLAUSULA\b", r"\s+LOS\s+COMPARECIENTES\b"], 900)
    fin = _cortar(n, ini, [r"\s*,", r"\s*;", r"\s+EN\s+(?:SU|SUS)\s+CALIDAD", r"\s+PORTADOR", r"\s+CON\s+(?:CEDULA|C\.)",
                           r"\s+REPRESENTANTES?\b", r"\s+QUIEN(?:ES)?\b", r"\s+POR\s+(?:SUS|SU)\s+PROPIOS?",
                           r"\s+MAYOR(?:ES)?\s+DE\s+EDAD", r"\s+IDENTIFICAD[OA]", r"\s+EN\s+REPRESENTACION",
                           r"\s+DE\s+NACIONALIDAD", r"\s+ECUATORIAN[OA]", r"\s+DOMICILIAD[OA]"], 90)
    nombre = limpio(o[ini:fin])
    ced = ""
    mc = re.compile(r"(?:CEDULA|C\.\s*C\.|C\.\s*I\.|CIUDADANIA)[^0-9]{0,40}([0-9][0-9 .\-]{8,13}[0-9])").search(n, ini, fin_frase)
    if mc:
        dig = re.sub(r"\D", "", mc.group(1))
        ced = dig if len(dig) == 10 else ""
    if not re.search(r"[A-Z]{3,}", nombre) or len(nombre.split()) > 9:
        nombre = ""
    return nombre, ced, ini, fin_frase


def _tramo_comparecencia(o: str, n: str, a: int, b: int) -> str:
    m = re.compile(r"REPRESENTANTES?\s+(?:DE\s+LOS\s+MORADORES\s+)?(?:DE\s+(?:LA|LAS|EL|LOS)\s+|DEL\s+)").search(n, a, b)
    if not m:
        return ""
    fin = _cortar(n, m.end(), FIN_TRAMO, 500)
    t = limpio(o[m.end():min(fin, b)])
    return t if re.match(rf"(?:{TIPOS_VIA})\b", sin_tildes(t)) else ""


# ----------------------------------------------------------------------------- firmas
def _es_nombre(linea: str) -> bool:
    s = sin_tildes(linea).strip()
    if not s or len(s) > 70 or any(ch in s for ch in ":@/0123456789_=") or s.count(",") > 0:
        return False
    s = re.sub(rf"^(?:{TITULOS_PERSONA}\s+)+", "", s)
    palabras = [p for p in re.split(r"\s+", s) if p]
    if not 2 <= len(palabras) <= 8:
        return False
    if any(p.strip(".") in NO_ES_NOMBRE for p in palabras):
        return False
    letras = sum(ch.isalpha() for ch in s)
    return letras >= 0.8 * len(s.replace(" ", "").replace(".", ""))


def quitar_titulo(nombre: str) -> str:
    n = sin_tildes(nombre)
    m = re.match(rf"(?:{TITULOS_PERSONA}\s+)+", n)
    return limpio(nombre[m.end():] if m else nombre)


def firmas(texto_final: str) -> list[tuple[str, str]]:
    """[(nombre, cédula)] de los bloques "NOMBRE / REPRESENTANTE DE ... / C.C." del final del convenio."""
    lineas = [x.strip(" \t_.-–") for x in texto_final.replace(" ", " ").splitlines()]
    n = [sin_tildes(x) for x in lineas]
    r: list[tuple[str, str]] = []
    for i, ln in enumerate(n):
        if not re.match(r"^\s*(?:EL\s+|LA\s+)?REPRESENTANTES?\s+(?:DE|DEL|LEGAL\s+DE)\b", ln):
            continue
        if "ALCALDE" in ln or "MUNICIPAL" in ln or len(ln) > 90:
            continue
        nombre = ""
        for j in range(i - 1, max(-1, i - 5), -1):
            if not lineas[j].strip():
                continue
            if _es_nombre(lineas[j]):
                nombre = quitar_titulo(lineas[j])
            break
        ced = ""
        for j in range(i + 1, min(len(n), i + 4)):
            m = re.search(r"(?:C\.?\s*C\.?|C\.?\s*I\.?|CEDULA|CI)\s*[:.Nº°O]*\s*([0-9][0-9 .\-]{8,13}[0-9])", n[j])
            if m:
                dig = re.sub(r"\D", "", m.group(1))
                if len(dig) == 10:
                    ced = dig
                break
        if not nombre:  # nombre debajo del cargo (otro orden de firmas)
            for j in range(i + 1, min(len(n), i + 3)):
                if _es_nombre(lineas[j]):
                    nombre = quitar_titulo(lineas[j])
                    break
        if nombre and all(parecido(nombre, x[0]) < 0.6 for x in r):
            r.append((nombre, ced))
    return r


# ----------------------------------------------------------------------------- calles, barrios, parroquia
def nombres_calles(tramo: str) -> str:
    """"CALLE A, DESDE X HASTA Y Y CALLE B DESDE ..." -> "CALLE A; CALLE B"."""
    if not tramo:
        return ""
    n = sin_tildes(tramo)
    cortes = [0]
    for m in re.finditer(rf"\s(?:Y|E)\s+((?:{TIPOS_VIA})\s)", n):
        antes = n[cortes[-1]:m.start()]
        e = re.search(r"\bENTRE\s", antes)
        if e and not re.search(r"\s(?:Y|E)\s", antes[e.end():]):
            continue  # "ENTRE CALLE B Y CALLE C": la "Y" es parte del tramo, no otra calle
        cortes.append(m.start(1))
    nombres = []
    for k, ini in enumerate(cortes):
        fin = cortes[k + 1] if k + 1 < len(cortes) else len(n)
        trozo_n = n[ini:fin]
        corte = len(trozo_n)
        for m in re.finditer(r"(?:,|\s)\s*(?:DESDE|ENTRE|HASTA|DE\s+INTERSECCION|TRAMO\s+\d|EN\s+EL\s+TRAMO|A\s+PARTIR)\b",
                             trozo_n):
            antes = trozo_n[:m.start()]
            if antes.count("(") <= antes.count(")"):  # lo de entre paréntesis es parte del nombre
                corte = m.start()
                break
        nom = limpio(tramo[ini:ini + corte])
        nom = re.sub(r"^\s*(?:DE\s+LA|DEL)\s+", "", nom)
        if nom and nom not in nombres:
            nombres.append(nom)
    return "; ".join(nombres)


def separar_barrios(barrios: str, plural: bool = True) -> list[str]:
    if not barrios:
        return []
    if not plural and "," not in barrios:
        return [barrios]
    partes = re.split(r"\s*,\s*|\s+Y\s+(?=[^,]*$)", barrios)
    return [limpio(p) for p in partes if limpio(p)]


def normalizar_parroquia(p: str) -> tuple[str, bool]:
    """(nombre oficial, reconocida)."""
    c = clave(p)
    if not c:
        return "", False
    for oficial, variantes in PARROQUIAS.items():
        if c in variantes:
            return oficial, True
    todas = {v: o for o, vs in PARROQUIAS.items() for v in vs}
    m = difflib.get_close_matches(c, list(todas), n=1, cutoff=0.82)
    if m:
        return todas[m[0]], True
    for oficial, variantes in PARROQUIAS.items():  # "SAN ANTONIO DE IBARRA DEL..." / "LA DOLOROSA DEL PRIORATO URBANA"
        if any(c.startswith(v + " ") for v in variantes if len(v) > 5):
            return oficial, True
    return limpio(p), False


# ----------------------------------------------------------------------------- fecha
def buscar_fecha(o: str, n: str) -> str:
    m = re.search(r"A\s+(?:LOS|LA|EL|LOS\s+DIAS)?\s*([A-Z0-9]+(?:\s+Y\s+[A-Z]+)?)\s*(?:\(\s*\d+\s*\)\s*)?DIAS?\s+DEL?\s+MES\s+DE\s+"
                  r"([A-Z]+)\s+(?:DEL?\s+)?(?:ANO\s+)?(?:DEL?\s+)?((?:DOS\s+MIL(?:\s+[A-Z]+){0,3})|(?:19|20)\d\d)", n)
    if m:
        dia, mes, anio = _numero_palabras(m.group(1)), MESES.get(m.group(2)), _anio(m.group(3))
        if not anio and m.group(3).startswith("DOS MIL"):  # "dos mil veintiséis, comparecen" -> cortar la cola
            partes = m.group(3).split()
            for k in range(len(partes), 1, -1):
                anio = _anio(" ".join(partes[:k]))
                if anio:
                    break
        if dia and mes and anio and 1 <= dia <= 31:
            return f"{anio:04d}-{mes:02d}-{dia:02d}"
    m = re.search(r"IBARRA\s*,?\s*(?:A\s+)?(\d{1,2})\s+DE\s+([A-Z]+)\s+(?:DE|DEL)\s+((?:19|20)\d\d)", n)
    if m and MESES.get(m.group(2)):
        return f"{int(m.group(3)):04d}-{MESES[m.group(2)]:02d}-{int(m.group(1)):02d}"
    return ""


# ----------------------------------------------------------------------------- todo junto
def extraer(texto_inicio: str, texto_final: str, nombre_archivo: str = "") -> Resultado:
    r = Resultado()
    v = r.valores
    o = plano(texto_inicio)
    n = sin_tildes(o)

    v["numero"] = buscar_numero(n, nombre_archivo, r)
    v["fecha"] = buscar_fecha(o, n)

    tit = _titulo(n)
    tramo_t = barrios_t = parroquia_t = ""
    plural = True
    if tit:
        a, b = tit
        tramo_t = _tramo_en(o, n, a, b)
        barrios_t, plural = _barrios_en(o, n, a, b)
        parroquia_t = _parroquia_en(o, n, a, b)

    persona_c, cedula_c, ca, cb = _persona_comparecencia(o, n)
    tramo_c = parroquia_c = barrios_c = ""
    if ca >= 0:
        tramo_c = _tramo_comparecencia(o, n, ca, cb)
        parroquia_c = _parroquia_en(o, n, ca, cb)
        barrios_c, plural_c = _barrios_en(o, n, ca, cb)
        if not barrios_t:
            plural = plural_c

    # calle
    v["tramo"] = tramo_t or tramo_c
    if not v["tramo"]:
        r.marcar("calles", "no se encontró la calle en el título ni en la comparecencia")
    elif not tramo_t:
        r.marcar("calles", "tomada de la comparecencia (el título no se pudo leer)")
    v["calles"] = nombres_calles(v["tramo"])
    if v["tramo"] and not v["calles"]:
        r.marcar("calles", "no se pudo separar el nombre de la calle")

    # barrios
    v["barrios"] = barrios_t or barrios_c
    if not v["barrios"]:
        r.marcar("barrios", "el convenio no nombra el barrio (o no se pudo leer)")
    r.barrios_lista = separar_barrios(v["barrios"], plural)

    # parroquia
    p_bruta = parroquia_t or parroquia_c
    p, ok = normalizar_parroquia(p_bruta)
    v["parroquia"] = p
    if not p:
        r.marcar("parroquia", "no se encontró")
    elif not ok:
        r.marcar("parroquia", f"«{p}» no es una parroquia de Ibarra conocida")
    elif parroquia_t and parroquia_c:
        p2, ok2 = normalizar_parroquia(parroquia_c)
        if ok2 and p2 != p:
            r.marcar("parroquia", f"el título dice {p} y la comparecencia {p2}")

    # persona que suscribe
    fs = firmas(texto_final)
    if not fs and texto_final is not texto_inicio:
        fs = firmas(texto_inicio[-4000:])
    nombres_f = [f[0] for f in fs]
    if fs:
        v["persona"] = "; ".join(nombres_f)
        v["cedula"] = "; ".join(f[1] for f in fs if f[1])
        if persona_c and all(parecido(persona_c, x) < 0.6 for x in nombres_f):
            r.marcar("persona", f"en la comparecencia dice «{persona_c}»")
        if len(fs) > 1:
            r.marcar("persona", "firman varias personas")
    elif persona_c:
        v["persona"] = persona_c
        v["cedula"] = cedula_c
        r.marcar("persona", "no se encontró la hoja de firmas: tomado de la comparecencia")
    else:
        r.marcar("persona", "no se encontró")
    if not v["cedula"] and cedula_c:
        v["cedula"] = cedula_c
    return r


# ----------------------------------------------------------------------------- beneficiarios (claves catastrales)
RE_CLAVE = re.compile(r"(?<![\d.,])\d{15,25}(?![\d.,])")
RE_FRENTISTAS = re.compile(r"N\S{0,3}\s*(?:DE\s+)?FRENTISTAS\s*[=:]\s*(\d{1,4})")
LARGO_CLAVE = 18  # la clave catastral de Ibarra tiene 18 dígitos; Word y PDF la muestran con ceros de más o de menos


def normalizar_clave(c: str) -> str:
    c = re.sub(r"\D", "", c)
    return (c + "0" * LARGO_CLAVE)[:LARGO_CLAVE]


def claves_catastrales(texto: str) -> list[str]:
    """Claves catastrales distintas (cada una una vez, en el orden en que aparecen)."""
    vistas: list[str] = []
    for m in RE_CLAVE.finditer(texto):
        c = normalizar_clave(m.group(0))
        if c not in vistas:
            vistas.append(c)
    return vistas


def frentistas_declarados(texto: str) -> int | None:
    """Lo que dice el convenio en "Nº FRENTISTAS = N" (si hay varias tablas con distinto número, se suman;
    la misma cifra repetida en cada hoja cuenta una vez)."""
    valores = {int(x) for x in RE_FRENTISTAS.findall(sin_tildes(texto))}
    return sum(valores) if valores else None


def contar_beneficiarios(texto: str, r: Resultado, ocr: bool = False) -> None:
    r.claves = claves_catastrales(texto)
    dicho = frentistas_declarados(texto)
    if r.claves:
        r.valores["beneficiarios"] = str(len(r.claves))
        if dicho is not None and dicho != len(r.claves):
            r.marcar("beneficiarios", f"hay {len(r.claves)} claves catastrales distintas y el convenio dice "
                                      f"Nº FRENTISTAS = {dicho}")
        elif ocr:
            r.marcar("beneficiarios", "contado de un escaneado: confirme con la tabla de frentistas")
    elif dicho is not None:
        r.valores["beneficiarios"] = str(dicho)
        r.marcar("beneficiarios", "no se pudieron leer las claves catastrales: se puso el Nº FRENTISTAS que dice el convenio")
    else:
        r.marcar("beneficiarios", "no se encontró la tabla de frentistas (claves catastrales)")
