"""Números y fechas en letras, con el léxico de los convenios del GAD de Ibarra."""
from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal

_UNIDADES = ["", "UNO", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ",
             "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO",
             "DIECINUEVE", "VEINTE", "VEINTIUNO", "VEINTIDÓS", "VEINTITRÉS", "VEINTICUATRO",
             "VEINTICINCO", "VEINTISÉIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"]
_DECENAS = ["", "", "", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"]
_CENTENAS = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS",
             "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS"]
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]


def _menor_mil(n: int) -> str:
    if n == 0:
        return ""
    if n == 100:
        return "CIEN"
    c, resto = divmod(n, 100)
    partes = [_CENTENAS[c]] if c else []
    if resto < 30:
        if resto:
            partes.append(_UNIDADES[resto])
    else:
        d, u = divmod(resto, 10)
        partes.append(_DECENAS[d] + (f" Y {_UNIDADES[u]}" if u else ""))
    return " ".join(partes)


def _apocope(texto: str) -> str:
    """'UNO' delante de MIL/MILLONES pasa a 'UN' (VEINTIUNO -> VEINTIÚN)."""
    if texto.endswith("VEINTIUNO"):
        return texto[:-9] + "VEINTIÚN"
    if texto.endswith("UNO"):
        return texto[:-3] + "UN"
    return texto


def entero_en_letras(n: int) -> str:
    if n == 0:
        return "CERO"
    if n < 0:
        return "MENOS " + entero_en_letras(-n)
    millones, resto = divmod(n, 1_000_000)
    miles, unidades = divmod(resto, 1000)
    partes = []
    if millones:
        partes.append("UN MILLÓN" if millones == 1 else _apocope(entero_en_letras(millones)) + " MILLONES")
    if miles:
        partes.append("MIL" if miles == 1 else _apocope(_menor_mil(miles)) + " MIL")
    if unidades:
        partes.append(_menor_mil(unidades))
    return " ".join(partes)


def a_decimal(valor) -> Decimal:
    """Convierte 397850.74, '397.850,74', 'USD 397.850,74' o '$ 1.244,30' a Decimal."""
    if isinstance(valor, Decimal):
        return valor
    if isinstance(valor, (int, float)):
        return Decimal(str(valor))
    s = re.sub(r"[^\d,.\-]", "", str(valor))
    if not s:
        raise ValueError(f"no es un número: {valor!r}")
    if "," in s and "." in s:
        # el separador que va al final es el decimal: 397.850,74 (Ecuador) o 1,470.00 (Excel en inglés)
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if s.count(",") > 1:  # 1,234,567 (miles en inglés); una sola coma es decimal
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif s.count(".") > 1 or re.fullmatch(r"-?[1-9]\d{0,2}(\.\d{3})+", s):
        s = s.replace(".", "")
    return Decimal(s)


def redondear(valor, decimales: int = 2) -> Decimal:
    return a_decimal(valor).quantize(Decimal(1).scaleb(-decimales), rounding=ROUND_HALF_UP)


def formato_numero(valor, decimales: int = 2) -> str:
    """397850.74 -> '397.850,74'; con decimales=0 -> '457.027'."""
    v = redondear(valor, decimales)
    signo = "-" if v < 0 else ""
    entero, _, dec = f"{abs(v):.{decimales}f}".partition(".")
    grupos = []
    while len(entero) > 3:
        grupos.insert(0, entero[-3:])
        entero = entero[:-3]
    grupos.insert(0, entero)
    return signo + ".".join(grupos) + (f",{dec}" if decimales else "")


def dolares_en_letras(valor) -> str:
    """397850.74 -> 'TRESCIENTOS NOVENTA Y SIETE MIL OCHOCIENTOS CINCUENTA CON 74/100 DÓLARES DE LOS
    ESTADOS UNIDOS DE AMÉRICA' (léxico exacto del convenio modelo)."""
    v = redondear(valor)
    entero = int(v)
    centavos = int((v - entero) * 100)
    return f"{entero_en_letras(entero)} CON {centavos:02d}/100 DÓLARES DE LOS ESTADOS UNIDOS DE AMÉRICA"


def anio_en_letras(anio: int) -> str:
    return entero_en_letras(anio).lower().replace("veintiún", "veintiuno")


def fecha_comparecencia(dia: int, mes: int, anio: int) -> str:
    """-> 'a los 05 días del mes de noviembre del dos mil veintiséis' (forma del modelo)."""
    dias = "día" if dia == 1 else "días"
    return f"a los {dia:02d} {dias} del mes de {MESES[mes - 1]} del {anio_en_letras(anio)}"


def normalizar_letras(texto: str) -> str:
    """Para comparar letras escritas a mano con las generadas: mayúsculas, sin tildes ni dobles espacios."""
    import unicodedata
    t = unicodedata.normalize("NFD", texto.upper())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", t).strip()
