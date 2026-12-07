"""Textos de la casa: comparar sin tildes, cédula y celular de Ecuador, nombres, parroquias y
barrios de Ibarra, fechas en español, Señor./Señora.

Origen: registro_personas/rp/textos.py (validación de cédulas, barrios) + invitaciones/inv/nucleo.py
(nombre propio, tratamiento, fecha larga, mismo representante). Copiado tal cual, juntado aquí.

Uso:
    from piezas import textos as tx
    tx.cedula_valida("1710034065")            -> True
    tx.problema_cedula("123")                 -> 'tiene 3 dígitos (deben ser 10)'
    tx.problema_celular("987654321")          -> 'le falta el 0 inicial'
    tx.clave("Ibarra, Señor JOSÉ")            -> 'IBARRA SENOR JOSE'   (para comparar)
    tx.parecido("Pérez Juan", "Juan Perez")   -> 1.0
    tx.parroquia_de_texto("...priorato...")   -> 'La Dolorosa del Priorato'
    tx.fecha_larga(date(2026,11,21))          -> '21 de noviembre de 2026'
    tx.tratamiento_para("MARIA LOPEZ")        -> 'Señora.'
"""
from __future__ import annotations

import difflib
import json
import re
import unicodedata

PARROQUIAS = [
    # urbanas
    "San Francisco", "El Sagrario", "Caranqui", "Guayaquil de Alpachaca", "La Dolorosa del Priorato",
    # rurales
    "Ambuquí", "Angochagua", "La Carolina", "La Esperanza", "Lita", "Salinas", "San Antonio",
]
_ALIAS_PARROQUIA = {
    "ALPACHACA": "Guayaquil de Alpachaca", "PRIORATO": "La Dolorosa del Priorato",
    "DOLOROSA DEL PRIORATO": "La Dolorosa del Priorato", "SAGRARIO": "El Sagrario",
}


def sin_tildes(t: str) -> str:
    t = unicodedata.normalize("NFKD", t or "")
    return "".join(c for c in t if not unicodedata.combining(c) or c == "̃")


def clave(t: str) -> str:
    """Forma para comparar: mayúsculas, sin tildes (conserva la Ñ), sin signos."""
    t = unicodedata.normalize("NFC", sin_tildes(t)).upper()
    t = re.sub(r"[^A-Z0-9Ñ ]+", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def solo_digitos(t: str) -> str:
    return re.sub(r"\D", "", t or "")


def cedula_valida(c: str) -> bool:
    """Cédula ecuatoriana: 10 dígitos, provincia 01-24 o 30, tercer dígito < 6, verificador módulo 10."""
    c = solo_digitos(c)
    if len(c) != 10:
        return False
    prov = int(c[:2])
    if not (1 <= prov <= 24 or prov == 30) or int(c[2]) > 5:
        return False
    s = 0
    for i, ch in enumerate(c[:9]):
        v = int(ch) * (2 if i % 2 == 0 else 1)
        s += v - 9 if v > 9 else v
    return (10 - s % 10) % 10 == int(c[9])


def problema_cedula(c: str) -> str:
    """'' si está bien; si no, una explicación corta en español."""
    d = solo_digitos(c)
    if not d:
        return "sin cédula"
    if len(d) != 10:
        return f"tiene {len(d)} dígitos (deben ser 10)"
    if not cedula_valida(d):
        return "no pasa el dígito verificador (revise un número)"
    return ""


def problema_celular(c: str) -> str:
    d = solo_digitos(c)
    if not d:
        return ""
    if len(d) == 10 and d.startswith("09"):
        return ""
    if len(d) in (7, 9) and (d.startswith("06") or len(d) == 7):
        return ""  # teléfono fijo
    if len(d) == 9 and d.startswith("9"):
        return "le falta el 0 inicial"
    return f"tiene {len(d)} dígitos (un celular tiene 10 y empieza con 09)"


def arreglar_celular(c: str) -> str:
    d = solo_digitos(c)
    if len(d) == 9 and d.startswith("9"):
        d = "0" + d
    return d


def nombre_bonito(t: str) -> str:
    t = re.sub(r"\s+", " ", (t or "").strip())
    if not t:
        return ""
    menores = {"de", "del", "la", "las", "los", "y"}
    partes = []
    for i, p in enumerate(t.lower().split(" ")):
        partes.append(p if (i > 0 and p in menores) else p[:1].upper() + p[1:])
    return " ".join(partes)


def parecido(a: str, b: str) -> float:
    a, b = clave(a), clave(b)
    if not a or not b:
        return 0.0
    # independiente del orden de las palabras (apellidos primero o al final)
    ta, tb = " ".join(sorted(a.split())), " ".join(sorted(b.split()))
    return max(difflib.SequenceMatcher(None, a, b).ratio(), difflib.SequenceMatcher(None, ta, tb).ratio())


def nombres_compatibles(a: str, b: str) -> bool:
    """'Cecilia Moreta' y 'Rosa Cecilia Moreta Yépez' son compatibles (uno contiene al otro)."""
    pa, pb = set(clave(a).split()), set(clave(b).split())
    if not pa or not pb:
        return True
    menor, mayor = (pa, pb) if len(pa) <= len(pb) else (pb, pa)
    return len(menor & mayor) >= max(1, len(menor) - 1) or parecido(a, b) >= 0.85


def parroquia_de_texto(t: str) -> str:
    """Busca una parroquia de Ibarra en un texto leído por OCR (tolera errores)."""
    k = clave(t)
    if not k:
        return ""
    for p in sorted(PARROQUIAS, key=len, reverse=True):
        if clave(p) in k:
            return p
    for a, p in _ALIAS_PARROQUIA.items():
        if a in k:
            return p
    mejor, puntos = "", 0.0
    for p in PARROQUIAS:
        r = difflib.SequenceMatcher(None, clave(p), k[: len(clave(p)) + 6]).ratio()
        if r > puntos:
            mejor, puntos = p, r
    return mejor if puntos >= 0.75 else ""


def cargar_barrios_lista(ruta) -> list[str]:
    try:
        with open(ruta, encoding="utf-8") as f:
            return list(json.load(f).get("barrios", []))
    except (OSError, ValueError):
        return []


def _sin_ceros(k: str) -> str:
    return re.sub(r"\b0+(\d)", r"\1", k)


def separar_barrio(texto: str, barrios: list[str]) -> tuple[str, str]:
    """'Miravalle la troncal y el carmen' -> ('MIRAVALLE', 'la troncal y el carmen').
    'Barrio 1 de Enero' -> ('01 DE ENERO', ''). Devuelve ('', texto) si no reconoce ningún barrio."""
    k = _sin_ceros(clave(re.sub(r"(?i)^\s*barrio\s+", "", texto or "")))
    texto = re.sub(r"(?i)^\s*barrio\s+", "", texto or "")
    if not k:
        return "", ""
    mejor, largo = "", 0
    for b in barrios:
        kb = _sin_ceros(clave(b))
        if kb and (k == kb or k.startswith(kb + " ")) and len(kb) > largo:
            mejor, largo = b, len(kb)
    if not mejor:
        # escrito con faltas: compara la primera(s) palabra(s)
        palabras = k.split()
        for n in (3, 2, 1):
            trozo = " ".join(palabras[:n])
            if not trozo:
                continue
            claves = {_sin_ceros(clave(b)): b for b in barrios}
            cerca = difflib.get_close_matches(trozo, list(claves), n=1, cutoff=0.85 if n == 1 else 0.8)
            if cerca and len(cerca[0].split()) == n:
                mejor = claves[cerca[0]]
                largo = len(trozo)
                break
    if not mejor:
        return "", texto.strip()
    resto = texto.strip()
    # quita del texto original la parte que corresponde al barrio
    palabras_b = len(clave(mejor).split())
    trozos = resto.split()
    resto = " ".join(trozos[palabras_b:]).strip(" -,.;")
    return mejor, resto


# ----------------------------------------------------------------------------- de invitaciones/inv/nucleo.py
import datetime as _dt  # noqa: E402

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
# Nombres femeninos comunes (sin tildes, en mayúsculas) para proponer "Señora."
FEMENINOS = set("""
ANA MARIA MARIELA MARLENE XIMENA EDILMA SUSANA LAURA MAGDALENA MADGALENA JESSICA YOMAIRA MONICA MOINICA PILAR
JHENNY JENNY MATILDE PAMELA ROSA CARMEN GLORIA MARTHA MARTA LUCIA LUZ ELENA BLANCA PATRICIA VERONICA SANDRA
DIANA PAOLA CRISTINA KATHERINE KARINA CARLA ANDREA GABRIELA DANIELA ALEJANDRA FERNANDA SOFIA VALERIA ISABEL
TERESA ROCIO NANCY NORMA MIRIAM MYRIAM SILVIA YOLANDA BEATRIZ DOLORES PIEDAD ESPERANZA MERCEDES ALICIA INES
CECILIA ESTHER RUTH LILIANA JOHANNA JOHANA MAYRA MAIRA LORENA GISELA TANIA FANNY CLARA AMPARO NELLY LETICIA
GRACIELA OLGA ELSA ELVIA EMMA IRMA LIDIA LIGIA FLOR CONSUELO MARGARITA GUADALUPE ROSARIO VIVIANA ERIKA ERIKA
EVELYN JACQUELINE JAQUELINE TATIANA SARA ELIZABETH LUISA JUANA ANGELA MARISOL MAGALY MAGALI GEOVANNA GIOVANNA
DORIS LUCY JUDITH WILMA NATALIA ADRIANA CATALINA JIMENA SOLEDAD NARCISA DELIA ZOILA HILDA AIDA BERTHA ELOISA
""".split())
MASCULINOS_EN_A = {"LUCA", "BAUTISTA", "JOSUA", "GARCIA"}

MINUSCULAS = {"de", "del", "la", "las", "los", "y", "e", "da", "van", "von"}
def limpiar(t) -> str:
    if t is None:
        return ""
    return re.sub(r"\s+", " ", str(t)).strip()


def nombre_propio(t: str) -> str:
    """'MONICA DEL PILAR CAICEDO' -> 'Monica del Pilar Caicedo'."""
    palabras = limpiar(t).lower().split(" ")
    out = []
    for i, p in enumerate(palabras):
        if i > 0 and p in MINUSCULAS:
            out.append(p)
        else:
            out.append("-".join(x[:1].upper() + x[1:] for x in p.split("-")))
    return " ".join(out)


def tratamiento_para(nombre: str) -> str:
    if not limpiar(nombre):
        return "Señor(a)."
    primero = sin_tildes(limpiar(nombre)).upper().split(" ")[0]
    if primero in FEMENINOS or (primero.endswith("A") and primero not in MASCULINOS_EN_A):
        return "Señora."
    return "Señor."


def fecha_larga(d: _dt.date, con_dia=False) -> str:
    t = f"{d.day} de {MESES[d.month - 1]} de {d.year}"
    return f"{DIAS[d.weekday()]} {t}" if con_dia else t


def unir_calles(calles: list[str]) -> str:
    calles = [c for c in calles if c]
    if not calles:
        return ""
    if len(calles) == 1:
        return calles[0] + "."
    return ", ".join(calles[:-1]) + " y " + calles[-1] + "."


def _clave_nombre(t: str) -> str:
    return re.sub(r"[^A-Z ]", "", sin_tildes(limpiar(t)).upper()).strip()


def mismo_representante(a: str, b: str) -> bool:
    a, b = _clave_nombre(a), _clave_nombre(b)
    if not a or not b:
        return False
    if a == b:
        return True
    pa, pb = a.split(), b.split()
    corto, largo = (pa, pb) if len(pa) <= len(pb) else (pb, pa)
    # "MONICA DEL PILAR CAICEDO" está dentro de "MONICA DEL PILAR CAICEDO ALBUJA"
    if len(corto) >= 3 and largo[:len(corto)] == corto:
        return True
    if difflib.SequenceMatcher(None, a, b).ratio() >= 0.92:
        return True
    if len(corto) >= 3 and largo[:len(corto)] != corto:
        prefijo = " ".join(largo[:len(corto)])
        return difflib.SequenceMatcher(None, " ".join(corto), prefijo).ratio() >= 0.92
    return False


