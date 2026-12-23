"""Reconocer un documento por su TÍTULO cuando el índice no da número (David 2026-12-23, 179).

«Acta de recepción definitiva», «Resolución de inicio del proceso» y «Acta de Fiel Cumplimiento» no
traen número en el índice: antes no se buscaban por dentro y salían «No encontrado» aunque estuvieran
con otro nombre (29994512.pdf). Aquí se decide:
- si una hoja LLEVA ese título (no basta con nombrarlo en una frase), aunque el OCR pegue palabras
  («RECEPCIÓNPROVISIONAL») o antes del título haya un cuadro;
- qué clase de acta es: la definitiva nombra a la provisional en su cuadro, y la de fiel cumplimiento
  nombra a las dos; manda la última de esa cadena;
- qué dicen los documentos del monto y del tipo de una fila del índice (solo para avisar)."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from salida import extraer_documento as ed

_CONECTORES = {"de", "del", "la", "el", "los", "las", "y", "e", "en", "a", "al", "para", "por", "con"}
# desde aquí la fila ya no dice QUÉ documento es, sino de qué trata («…del proceso», «…del contrato»)
_RE_COLA = re.compile(r"\b(?:del?|al?)\s+(?:la\s+|el\s+)?(?:proceso|contrato|convenio|proyecto|gpi|gad)\b.*$",
                      re.IGNORECASE)
_LARGO_FLEXIBLE = 7      # palabras desde este largo aceptan una letra mal leída
_HUECO_TIPO = 14         # letras entre el tipo y la palabra siguiente («ACTA DE ENTREGA RECEPCIÓN…»)
_HUECO = 6
LINEAS_TITULO_INTERIOR = 18
# un acta de las de abajo nombra a las de arriba, nunca al revés
_CLASES_ACTA = (("inicio", ("inicio",)), ("provisional", ("recepcion", "provisional")),
                ("definitiva", ("recepcion", "definitiva")), ("cumplimiento", ("fiel", "cumplimiento")))
_NOMBRE_CLASE = {"inicio": "inicio", "provisional": "recepción provisional",
                 "definitiva": "recepción definitiva", "cumplimiento": "fiel cumplimiento"}


def palabrasTitulo(documento: str) -> list[str]:
    """«Resolución de inicio del proceso MCO-…» -> ['resolucion', 'inicio']. [] si la fila no empieza
    con un tipo de documento o no dice nada más que el tipo (demasiado general para buscar)."""
    t = re.sub(r"\([^)]*\)?", " ", documento or "")
    t = re.split(r"[,;:]", ed._RE_CODIGO.sub(" ", t))[0]
    t = re.sub(r"(?:\b(?:nro|no|n[úu]mero)\b|\bn[°º*])\.?\s*\d*", " ", t, flags=re.IGNORECASE)
    t = _RE_COLA.sub("", t)
    pal = [w for w in ed.textoNorm(t).strip("_").split("_") if w and w not in _CONECTORES]
    if len(pal) < 2 or pal[0] not in ed.TIPOS or any(c.isdigit() for w in pal for c in w):
        return []
    return pal[:5]


def _buscarPalabra(w: str, s: str, desde: int, hasta: int) -> int:
    """Dónde TERMINA la palabra w en s (texto sin espacios) si empieza entre desde y hasta; -1 si no."""
    for i in range(desde, min(hasta, len(s) - 1) + 1):
        if s.startswith(w, i):
            return i + len(w)
    if len(w) >= _LARGO_FLEXIBLE:
        for i in range(desde, min(hasta, len(s) - 1) + 1):
            if ed._distancia(w, s[i:i + len(w)]) == 1:
                return i + len(w)
    return -1


def _tipoDelTitulo(texto: str) -> str:
    """Tipo del título propio de la hoja. «CONTRATO: 041-GPI-PS-2021» en el cuadro de un acta es un
    dato del cuadro, no el título (29994512.pdf, fila 48 del 179)."""
    tipo, linea = ed.tipoPropio(texto)
    return "" if tipo in ("contrato", "convenio") and re.match(r"\W*\w+\s*:", linea) else tipo


def _empiezaCon(palabras, linea: str) -> int:
    """Cuántas letras sobran después del título si el renglón empieza con él; -1 si no empieza."""
    s = ed.textoNorm(linea).replace("_", "")
    fin = _buscarPalabra(palabras[0], s, 0, 3)
    for n, w in enumerate(palabras[1:]):
        if fin < 0:
            return -1
        fin = _buscarPalabra(w, s, fin, fin + (_HUECO_TIPO if n == 0 else _HUECO))
    return len(s) - fin if fin >= 0 else -1


def lineaTitulo(palabras: list[str], texto: str, maximo: int | None = None) -> str:
    """El renglón de la hoja que es ese título, o ''. Tiene que empezar con el tipo y estar escrito
    como título (en mayúsculas, o el renglón es solo el título); no vale un renglón que cita ni el valor de un campo."""
    if not palabras:
        return ""
    lineas = [x.strip() for x in (texto or "").splitlines() if x.strip()]
    for i, linea in enumerate(lineas[:maximo]):
        letras = [c for c in linea if c.isalpha()]
        if not letras or letras[0].islower():
            continue
        mayusculas = sum(c.isupper() for c in letras) / len(letras) >= 0.7
        # «ASUNTO: REMITO EL» / «ACTA DE RECEPCIÓN DEFINITIVA»: lo cita
        if ed.esLineaDeCita(lineas, i) or ed._esValorDeCampo(lineas, i):
            continue
        sobra = [_empiezaCon(palabras, " ".join(lineas[i:i + k])) for k in ((1, 2, 3) if mayusculas else (1,))]
        if any(x >= 0 if mayusculas else 0 <= x <= 3 for x in sobra):
            return " ".join(linea.split())
    return ""


def clasePedida(documento: str) -> str:
    """Qué acta pide la fila: 'provisional', 'definitiva', 'cumplimiento', 'inicio' o ''."""
    n = ed.textoNorm(documento)
    if not n.startswith("_acta"):
        return ""
    return next((c for c, pal in _CLASES_ACTA if all(f"_{w}" in n for w in pal)), "")


def claseActa(texto: str) -> str:
    """Qué acta ES la hoja, por sus títulos; '' si no es una de esas."""
    if _tipoDelTitulo(texto) not in ("", "acta"):
        return ""
    for clase, pal in reversed(_CLASES_ACTA):
        if lineaTitulo(["acta", *pal], texto):
            return clase
    return ""


def esOtraActa(documento: str, texto: str) -> str:
    """El nombre de la clase de acta que es la hoja si NO es la que pide la fila; '' si coincide."""
    pide, es = clasePedida(documento), claseActa(texto)
    if not pide or not es or pide == es or {pide, es} == {"definitiva", "cumplimiento"}:
        return ""            # la de fiel cumplimiento a veces ES la definitiva (David 2026-12-15)
    return "Acta de " + _NOMBRE_CLASE[es]


def tieneTitulo(documento: str, texto: str, interior: bool = False) -> str:
    """El título hallado si la hoja es la primera del documento que pide la fila; '' si no."""
    pal = palabrasTitulo(documento)
    if not pal:
        return ""
    propio = _tipoDelTitulo(texto)
    if propio and propio != pal[0]:
        return ""            # un memorando que nombra el acta en mayúsculas no es el acta
    titulo = lineaTitulo(pal, texto, LINEAS_TITULO_INTERIOR if interior else None)
    if not titulo:
        return ""
    pide, es = clasePedida(documento), claseActa(texto)
    return "" if pide and es and pide != es else titulo


@dataclass
class Hallazgo:
    pdf: Path
    hojas: list[int]             # 0-based
    total: int
    titulo: str
    apoyos: list[str] = field(default_factory=list)       # fecha, número del convenio
    montos: list[str] = field(default_factory=list)       # solo ayudan a explicar, nunca deciden

    def donde(self) -> str:
        return f"«{self.pdf.name}» ({self.total} hojas), hoja {self.hojas[0] + 1}"


def _empiezaOtro(texto: str, tipo: str) -> bool:
    """La hoja empieza OTRO documento: título de otro tipo con su número con siglas. Una tabla con
    «PLANILLA 1  40.517,32» o el encabezado repetido siguen siendo el mismo."""
    tit = ed.tituloConNumero(texto)
    return bool(tit) and tit[0] != tipo and any(
        len(ed.claveCodigo(m.group(0)).strip("_").split("_")) >= 3 and re.search(r"[A-Za-z]", m.group(0))
        and re.search(r"\d", m.group(0)) for m in ed._RE_CODIGO.finditer(tit[1]))


def hallarEnPdf(documento: str, fecha, convenio: str, pdf: Path, textos: list[str]) -> Hallazgo | None:
    """El documento de la fila dentro de ese PDF, por su título."""
    for i, t in enumerate(textos):
        titulo = tieneTitulo(documento, t or "", interior=i > 0)
        if not titulo:
            continue
        fin = i + 1
        while fin < len(textos) and not _empiezaOtro(textos[fin] or "", ed.tipoPropio(titulo)[0]):
            fin += 1
        cuerpo = textos[i:fin]
        h = Hallazgo(pdf, list(range(i, fin)), len(textos), titulo)
        norma = ed.textoNorm(" ".join(cuerpo))
        if fecha and any(f in norma for f in ed._fechasCita(fecha)):
            h.apoyos.append(f"su fecha {fecha:%d/%m/%Y}")
        if convenio and ed.claveCodigo(convenio) in ed.claveCodigo(" ".join(cuerpo)):
            h.apoyos.append(f"el convenio {convenio}")
        h.montos = [k.strip("_").replace("_", ".") for k in ed.datosCitados(documento)
                    if ed.tieneDato(k, norma)]
        return h
    return None


def tieneCierre(texto: str) -> bool:
    """La hoja trae la frase de cierre con que se firma un documento."""
    n = ed.textoNorm(texto)
    return any(x in n for x in ("_para_constancia", "_en_fe_de_lo_cual", "_firman", "_suscriben",
                                "_lo_certifico", "_atentamente", "_dado_en_"))


def esHojaDeFirmas(documento: str, convenio: str, textos: list[str]) -> bool:
    """¿Estas hojas (de otro archivo) son el FINAL suelto del documento de la fila? Sin título propio,
    con cierre, y que nombren el documento Y el convenio."""
    pal = palabrasTitulo(documento)
    if len(pal) < 3 or not textos or not ed.esPedazo(textos[0]) or not tieneCierre(textos[-1]):
        return False
    todo = " ".join(textos)
    junto = ed.textoNorm(todo).replace("_", "")
    return "".join(pal[1:]) in junto and bool(convenio) and ed.claveCodigo(convenio) in ed.claveCodigo(todo)


# ------------------------------------------------------------------------- avisos sobre la fila
_MONTO = r"\d{1,3}(?:[.,\s]\d{3})*[.,]\d{2}(?!\d)"
_RE_FILA_NUMERADA = re.compile(r"^\s*(planilla|factura)\s*(?:n(?:ro|o|[°º*])?\.?)?\s*0*(\d{1,3})\b", re.IGNORECASE)


def _digitos(monto: str) -> str:
    return re.sub(r"\D", "", monto)


def _legible(monto: str) -> str:
    d = _digitos(monto)
    return f"{int(d[:-2]):,}".replace(",", ".") + "," + d[-2:]


def avisoMonto(documento: str, paginas: list[tuple[str, int, str]]) -> str:
    """«Planilla Nro. 1 (USD 3.254,69)» y los documentos dan otro monto para la Planilla 1.
    `paginas`: (archivo, hoja 1-based, texto)."""
    m = _RE_FILA_NUMERADA.match(documento or "")
    montos = [x.group(1) for x in ed._RE_MONTO.finditer(documento or "")]
    if not m or not montos:
        return ""
    tipo, n = m.group(1).lower(), m.group(2)
    # pegado a su nombre en el mismo renglón o el siguiente; «planillas 1, 2 y 3» no cuenta
    r = re.compile(rf"\b{tipo}\s*(?:n(?:ro|o|[°º*])?\.?)?\s*0*{n}\b(?!\s*(?:,|y)\s*\d)\D{{0,40}}?({_MONTO})",
                   re.IGNORECASE)
    otros: dict[str, str] = {}
    for archivo, hoja, texto in paginas:
        for x in r.finditer(texto or ""):
            otros.setdefault(_digitos(x.group(1)), f"{_legible(x.group(1))} en «{archivo}», hoja {hoja}")
    if not otros or any(_digitos(x) in otros for x in montos):
        return ""
    return (f"El índice da USD {', '.join(montos)} para la {tipo.capitalize()} {n}, pero los documentos dicen "
            + "; ".join(list(otros.values())[:3]) + ".")


def avisoTipo(documento: str, codigos: list[str], paginas: list[tuple[str, int, str]]) -> str:
    """«Acta de recepción definitiva X» y los documentos nombran X como la PROVISIONAL (o al revés)."""
    pide = clasePedida(documento)
    if pide not in ("provisional", "definitiva"):
        return ""
    otra = "definitiva" if pide == "provisional" else "provisional"
    donde = ""
    for archivo, hoja, texto in paginas:
        t = ed.claveCodigo(texto)
        for k in codigos:
            i = t.find(k)
            while i >= 0:
                antes = t[max(0, i - 60):i]
                a, b = antes.rfind(pide.replace("o", "0")), antes.rfind(otra.replace("o", "0"))
                if a > b:
                    return ""        # algún documento le da el mismo tipo que el índice
                if b > a:
                    donde = donde or f"«{archivo}», hoja {hoja}"
                i = t.find(k, i + 1)
    if not donde:
        return ""
    return (f"El índice dice que ese número es de la recepción {pide}, pero {donde}, lo da como el de la "
            f"{otra.upper()}.")
