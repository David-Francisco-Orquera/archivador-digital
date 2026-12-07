"""Del informe leído (lector.Informe) a las filas de la matriz, celda por celda, con su color:
  ok       = verde, sacado tal cual del informe
  revisar  = amarillo, el programa interpretó algo (fecha, estado, indicador sin artículo...)
  falta    = rojo, la matriz lo pide y el informe no lo trae
  vacio    = sin color (el informe no trae nada y no es obligatorio)
Nunca se inventa: lo que no está queda vacío.
"""
from __future__ import annotations

import calendar
import datetime as dt
import re
from dataclasses import dataclass, field
from pathlib import Path

from . import lector
from .lector import sin_tildes

# Columnas de la hoja MATRIZ (A..AB). "general" = igual en todas las filas del mismo informe.
COLUMNAS = [
    # (letra, clave, título corto, general, obligatoria)
    ("A", "n", "N.º", True, False),
    ("B", "memorando", "N.º memorando de recepción", True, True),
    ("C", "fecha_recepcion", "Fecha de recepción", True, True),
    ("D", "direccion", "Dirección responsable", True, True),
    ("E", "servidor", "Servidor/a responsable y cargo", True, True),
    ("F", "desde", "Período: desde", True, True),
    ("G", "hasta", "Período: hasta", True, True),
    ("H", "ordenanza", "Ordenanza (título oficial)", True, True),
    ("I", "vigencia", "Fecha de vigencia / reformas", True, False),
    ("J", "dependencias", "Dependencias corresponsables", True, False),
    ("K", "objeto", "Objeto y alcance", True, True),
    ("L", "articulo", "Artículo / disposición", False, True),
    ("M", "obligacion", "Obligación concreta", False, True),
    ("N", "acciones", "Acciones y resultados", False, False),
    ("O", "estado", "Estado", False, True),
    ("P", "evidencia", "Evidencia", False, False),
    ("Q", "resultado", "Resultado (indicador)", False, False),
    ("R", "fuente", "Fuente de verificación", False, False),
    ("S", "dificultad", "Dificultad o incumplimiento", False, False),
    ("T", "causa", "Causa identificada", False, False),
    ("U", "accion", "Acción propuesta", False, False),
    ("V", "responsable", "Responsable y plazo", False, False),
    ("W", "conclusiones", "Conclusiones y recomendaciones", True, False),
    ("X", "anexos", "Anexos", True, False),
    ("Y", "elaborado", "Elaborado por", True, False),
    ("Z", "revisado", "Revisado y aprobado por", True, False),
    ("AA", "observaciones", "Observaciones (DPCG)", False, False),
    ("AB", "tecnico", "Técnico responsable", True, False),
]
CLAVES = [c[1] for c in COLUMNAS]
GENERALES = {c[1] for c in COLUMNAS if c[3]}
OBLIGATORIAS = {c[1] for c in COLUMNAS if c[4]}
FECHAS = {"fecha_recepcion", "desde", "hasta"}
ESTADOS = ["Cumplida", "Parcial", "Pendiente", "No aplica"]
MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
         "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}
_MES = "(" + "|".join(MESES) + ")"


@dataclass
class Celda:
    valor: object = ""            # str o datetime.date
    estado: str = "vacio"         # ok | revisar | falta | vacio | corregido
    nota: str = ""                # por qué está amarilla/roja
    fuente: str = ""              # texto del informe del que salió (para resaltarlo)

    def texto(self) -> str:
        if isinstance(self.valor, dt.date):
            return self.valor.strftime("%d/%m/%Y")
        return str(self.valor or "")


@dataclass
class Resultado:
    informe: lector.Informe
    filas: list[dict[str, Celda]] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    anexo_de: str = ""            # si no es un informe: nombre del informe del que es anexo
    repetido_de: str = ""         # el mismo informe ya estaba cargado en la lista
    ya_en_matriz: list[int] = field(default_factory=list)   # filas de la matriz que ya tienen este informe

    @property
    def nombre(self) -> str:
        return self.informe.nombre

    def contar(self) -> dict[str, int]:
        c = {"ok": 0, "revisar": 0, "falta": 0, "corregido": 0, "vacio": 0}
        for f in self.filas:
            for k in CLAVES[1:]:
                c[f[k].estado] = c.get(f[k].estado, 0) + 1
        return c


# ------------------------------------------------------------------ interpretar textos
def fecha_larga(t: str) -> dt.date | None:
    """'24 de noviembre de 2026', '24/11/2026', '2026-11-24' -> fecha."""
    s = sin_tildes(t)
    m = re.search(r"\b(\d{1,2})\s+(?:DE\s+)?" + _MES + r"\s+(?:DE(?:L)?\s+)?(\d{4})", s)
    try:
        if m:
            return dt.date(int(m.group(3)), MESES[m.group(2)], int(m.group(1)))
        m = re.search(r"\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})\b", s)
        if m:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        m = re.search(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", s)
        if m:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None
    return None


def _fechas_en(s: str) -> list[dt.date]:
    out = []
    for m in re.finditer(r"\b(\d{1,2})\s+(?:DE\s+)?" + _MES + r"(?:\s+(?:DE(?:L)?\s+)?(\d{4}))?"
                         r"|\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})\b", s):
        try:
            if m.group(2):
                anio = m.group(3) or re.search(r"(\d{4})", s[m.end():] or "")
                anio = int(anio if isinstance(anio, str) else (anio.group(1) if anio else 0))
                if anio:
                    out.append(dt.date(anio, MESES[m.group(2)], int(m.group(1))))
            else:
                out.append(dt.date(int(m.group(6)), int(m.group(5)), int(m.group(4))))
        except ValueError:
            pass
    return out


def periodo(t: str) -> tuple[dt.date | None, dt.date | None, bool]:
    """Período evaluado en texto -> (desde, hasta, seguro). seguro=False cuando se dedujo de meses."""
    s = sin_tildes(t)
    fechas = _fechas_en(s)
    if len(fechas) >= 2:
        return fechas[0], fechas[-1], True
    anios = [int(a) for a in re.findall(r"\b(20\d{2})\b", s)]
    if not anios:
        return None, None, False
    a0, a1 = anios[0], anios[-1]
    semestres = {"PRIMER": (1, 6), "SEGUNDO": (7, 12)}
    m = re.search(r"(PRIMER|SEGUNDO)\s+SEMESTRE", s)
    if m:
        i, f = semestres[m.group(1)]
        return dt.date(a0, i, 1), dt.date(a0, f, calendar.monthrange(a0, f)[1]), False
    m = re.search(r"(PRIMER|SEGUNDO|TERCER|CUARTO)\s+TRIMESTRE", s)
    if m:
        k = ["PRIMER", "SEGUNDO", "TERCER", "CUARTO"].index(m.group(1))
        i, f = 3 * k + 1, 3 * k + 3
        return dt.date(a0, i, 1), dt.date(a0, f, calendar.monthrange(a0, f)[1]), False
    meses = [MESES[x] for x in re.findall(r"\b" + _MES + r"\b", s)]
    if meses:
        i, f = meses[0], meses[-1]
        a_ini = a0 if (len(anios) > 1 or i <= f) else a0 - 1
        return (dt.date(a_ini, i, 1), dt.date(a1, f, calendar.monthrange(a1, f)[1]), False)
    # Solo el año: "año 2025" / "2025"
    return dt.date(a0, 1, 1), dt.date(a1, 12, 31), False


_NO_APLICA = re.compile(r"NO\s+APLICA|INAPLICABLE|\bN/?A\b|NO\s+TIENE\s+(LA\s+|ESA\s+)?COMPETENCIA|SIN\s+COMPETENCIA"
                        r"|NO\s+ES\s+(DE\s+)?(SU\s+)?COMPETENCIA|DEROGAD|NO\s+VIGENTE")
# Texto de guía del formato que quedó sin llenar ("Describir brevemente las competencias...")
_GUIA = re.compile(r"^\s*(DESCRIBIR|INDICAR|DETALLAR|SENALAR|PRECISAR|REGISTRAR|ENUMERAR|LISTAR|CONSIGNAR)\b")


def estado(t: str) -> tuple[str, bool]:
    """Estado del informe -> (una de las 4 opciones o "", seguro)."""
    s = sin_tildes(t).strip(" .*:")
    if not s:
        return "", False
    for e in ESTADOS:
        if s == sin_tildes(e) or s == sin_tildes(e)[:-1] + "O":      # Cumplida / Cumplido
            return e, True
    if _NO_APLICA.search(s):
        return "No aplica", False
    if re.search(r"PARCIAL|EN\s+PROCESO|EN\s+EJECUCION|EN\s+CURSO|AVANCE|CONTINU|PERMANENTE|EN\s+TRAMITE|VIGENTE",
                 s):
        return "Parcial", False
    if re.search(r"PENDIENTE|NO\s+CUMPL|INCUMPL|SIN\s+EJECU|NO\s+EJECUT|NO\s+INICIAD|POR\s+EJECUTAR", s):
        return "Pendiente", False
    if re.search(r"CUMPLID|CUMPLE|EJECUTAD|ATENDID|REALIZAD|CONCLUID|FINALIZAD", s):
        return "Cumplida", False
    return "", False


_CAMPOS_GENERALES = [
    ("direccion", r"DIRECCION\s+RESPONSABLE|^DIRECCION\b|UNIDAD\s+RESPONSABLE"),
    ("servidor", r"SERVIDOR|RESPONSABLE\s+Y\s+CARGO|FUNCIONARIO"),
    ("periodo", r"PERIODO"),
    ("ordenanza", r"ORDENANZA|NORMATIVA|TITULO\s+OFICIAL"),
    ("vigencia", r"VIGENCIA|REFORMA"),
    ("dependencias", r"DEPENDENCIA|CORRESPONSABLE"),
]


def _general_desde_tabla(tablas: list[list[list[str]]]) -> dict[str, str]:
    out: dict[str, str] = {}
    for t in tablas:
        for fila in t:
            celdas = [c for c in fila if c and c.strip()]
            if len(celdas) < 2:
                continue
            etiqueta, valor = sin_tildes(celdas[0]), " ".join(celdas[1:]).strip()
            for clave, patron in _CAMPOS_GENERALES:
                if clave not in out and re.search(patron, etiqueta):
                    out[clave] = valor
                    break
    return out


def _general_desde_parrafos(parrafos: list[str]) -> dict[str, str]:
    """Por si el formato viene como 'DIRECCIÓN RESPONSABLE: ...' en párrafos."""
    out: dict[str, str] = {}
    for p in parrafos:
        if ":" not in p:
            continue
        etiqueta, valor = p.split(":", 1)
        e = sin_tildes(etiqueta)
        for clave, patron in _CAMPOS_GENERALES:
            if clave not in out and re.search(patron, e) and len(e) < 60:
                out[clave] = valor.strip()
                break
    return out


def _columnas(encabezado: list[str], reglas: list[tuple[str, str]]) -> dict[str, int]:
    out = {}
    for i, c in enumerate(encabezado):
        s = sin_tildes(c)
        for clave, patron in reglas:
            if clave not in out and re.search(patron, s):
                out[clave] = i
                break
    return out


def _tabla_con_encabezado(tablas, reglas, minimo: int):
    """Une las tablas de la sección y devuelve (mapa de columnas, filas de datos)."""
    for n, t in enumerate(tablas):
        if not t:
            continue
        for k, fila in enumerate(t[:2]):
            mapa = _columnas(fila, reglas)
            if len(mapa) >= minimo:
                filas = list(t[k + 1:])
                # La tabla puede seguir en otra hoja como tabla aparte (con o sin encabezado repetido):
                # se suman todas sus filas, no solo las de la primera parte.
                for resto in tablas[n + 1:]:
                    for j, f in enumerate(resto):
                        if j < 2 and len(_columnas(f, reglas)) >= minimo:
                            continue
                        if any(c.strip() for c in f):
                            filas.append(f)
                return mapa, filas
    # Sin encabezado reconocible: por posición
    filas = [f for t in tablas for f in t]
    return {clave: i for i, (clave, _) in enumerate(reglas)}, filas


_REG_SEG = [("articulo", r"ARTICULO|DISPOSICION|ART\."), ("obligacion", r"OBLIGACION"),
            ("acciones", r"ACCION|RESULTADO"), ("estado", r"ESTADO|CUMPLIMIENTO"),
            ("evidencia", r"EVIDENCIA|MEDIO|VERIFICACION|RESPALDO")]
_REG_IND = [("resultado", r"RESULTADO|INDICADOR|META|LOGRO"), ("fuente", r"FUENTE|VERIFICACION|MEDIO"),
            ("articulo", r"ARTICULO|DISPOSICION")]
_REG_DIF = [("dificultad", r"DIFICULTAD|INCUMPLIMIENTO|PROBLEMA"), ("causa", r"CAUSA"),
            ("accion", r"ACCION|MEDIDA"), ("responsable", r"RESPONSABLE|PLAZO"),
            ("articulo", r"ARTICULO|DISPOSICION")]


def _celda(fila: list[str], i: int | None) -> str:
    return fila[i].strip() if i is not None and i < len(fila) and fila[i] else ""


def _sin_numero(t: str) -> str:
    """'1. No aplica' -> 'No aplica' cuando hay un solo punto."""
    lineas = [x for x in t.split("\n") if x.strip()]
    if len(lineas) == 1:
        return re.sub(r"^\s*\d+[\.\)]\s*", "", lineas[0]).strip()
    return t.strip()


def _articulo_clave(t: str) -> str:
    return re.sub(r"\s+", "", sin_tildes(t)).replace("ARTS.", "ART.").replace("ARTICULO", "ART.")


# Dónde buscar lo que falta (se muestra en las celdas rojas)
PISTAS = {
    "memorando": "Se escribe a mano: no está en el informe. Búsquelo en el memorando o correo de "
                 "Quipux con el que llegó el informe (campo «Nro.»).",
    "fecha_recepcion": "Es la fecha del memorando de Quipux con el que llegó el informe.",
    "direccion": "Debería estar en la sección 1 (Información general), fila «Dirección responsable», o en el "
                 "encabezado o la firma del informe.",
    "servidor": "Debería estar en la sección 1, fila «Servidor/a responsable y cargo», o en «Elaborado por» "
                "(sección 7).",
    "desde": "Debería estar en la sección 1, fila «Período evaluado», o en el Objeto y alcance (sección 2).",
    "hasta": "Debería estar en la sección 1, fila «Período evaluado», o en el Objeto y alcance (sección 2).",
    "ordenanza": "Debería estar en la sección 1, fila «Ordenanza (título oficial)», o en el título del informe.",
    "objeto": "Debería estar en la sección 2 (Objeto y alcance).",
    "articulo": "Debería estar en la tabla de la sección 3 (Seguimiento de obligaciones), columna «Artículo».",
    "obligacion": "Debería estar en la tabla de la sección 3, columna «Obligación concreta».",
    "estado": "Debería estar en la tabla de la sección 3, columna «Estado». Elija Cumplida, Parcial, Pendiente "
              "o No aplica según lo que dicen las acciones.",
}
_MEMO = re.compile(r"\b([A-Z]{2,6}(?:-[A-Z0-9]{2,10}){1,3}-\d{4}-\d{3,6}-[A-Z]{1,2})\b")
_DONDE = {"general": "1. Información general", "objeto": "2. Objeto y alcance", "seguimiento": "3. Seguimiento",
          "indicadores": "4. Indicadores", "dificultades": "5. Dificultades", "conclusiones": "6. Conclusiones",
          "anexos": "7. Anexos", "_inicio": "encabezado"}


def memorandos_en(inf: lector.Informe) -> list[tuple[str, str, str]]:
    """Números de memorando en todo el texto del informe: (número, dónde, frase). Primero los de la
    sección 1 (ahí suele estar el memorando que pidió el informe), sin repetir."""
    orden = ["general", "_inicio", "objeto", "anexos", "seguimiento", "indicadores", "dificultades", "conclusiones"]
    vistos, out = set(), []
    for clave in orden + [k for k in inf.secciones if k not in orden]:
        for e in inf.secciones.get(clave, []):
            textos = [e.texto] if e.tipo == "p" else [" | ".join(f) for f in e.filas]
            for t in textos:
                for m in _MEMO.finditer(sin_tildes(t).replace(" - ", "-")):
                    n = m.group(1)
                    if n in vistos:
                        continue
                    vistos.add(n)
                    donde = _DONDE.get(clave, clave)
                    if e.tipo == "t":
                        fila = next((f for f in e.filas if n in sin_tildes(" ".join(f))), None)
                        if fila and fila[0]:
                            donde += f", {fila[0].strip().capitalize()}"
                    out.append((n, donde, t))
    return out


def memorando_de(nombre_archivo: str) -> str:
    """El número de memorando solo se toma del NOMBRE del archivo (en el texto hay otros memorandos)."""
    m = re.search(r"\b([A-Z]{2,6}(?:-[A-Z0-9]{2,8}){1,3}-\d{4}-\d{3,6}-[A-Z]{1,2})\b",
                  sin_tildes(Path(nombre_archivo).stem).replace("_", "-").replace(" ", "-"))
    return m.group(1) if m else ""


def _firmas(inf: lector.Informe) -> dict[str, tuple[str, str]]:
    """Elaborado / revisado (con cargo) y la fecha del informe, de la tabla o de párrafos."""
    out: dict[str, tuple[str, str]] = {}
    fecha_txt = ""
    for t in inf.tablas("anexos"):
        for fila in t:
            celdas = [c for c in fila if c and c.strip()]
            if not celdas:
                continue
            e = sin_tildes(celdas[0])
            resto = " — ".join(celdas[1:]) if len(celdas) > 1 else ""
            if re.search(r"FECHA", e) and not resto:
                fecha_txt = celdas[0]
            elif "ELABORADO" in e:
                out["elaborado"] = (resto or re.sub(r"(?i)elaborado\s+por\s*:?", "", celdas[0]).strip(),
                                    " ".join(celdas))
            elif "REVISADO" in e or "APROBADO" in e:
                out["revisado"] = (resto or re.sub(r"(?i)(revisado|aprobado)[\w\s]*por\s*:?", "",
                                                   celdas[0]).strip(), " ".join(celdas))
    for p in inf.parrafos("anexos"):
        e = sin_tildes(p)
        m = re.match(r"\s*FECHA\s*:", e)
        if m and not fecha_txt:
            fecha_txt = p
        elif "elaborado" not in out and re.match(r"\s*ELABORADO\s+POR\s*:", e):
            out["elaborado"] = (p.split(":", 1)[1].strip(), p)
        elif "revisado" not in out and re.match(r"\s*(REVISADO|APROBADO)[\w\s]*POR\s*:", e):
            out["revisado"] = (p.split(":", 1)[1].strip(), p)
    if fecha_txt:
        out["fecha"] = (fecha_txt, fecha_txt)
    return out


def _es_firma(p: str) -> bool:
    return bool(re.match(r"\s*(FECHA|ELABORADO|REVISADO|APROBADO)\b", sin_tildes(p)))


# ------------------------------------------------------------------ ¿de qué fila es cada indicador / dificultad?
_ART = re.compile(r"\bART(?:ICULO)?S?\s*\.?\s*-?\s*(?:N[O°º]\.?\s*)?(\d+(?:\s*(?:,|Y|E|AL|A)\s*\d+)*)")
_VACIAS = {"PARA", "COMO", "ESTA", "ESTE", "ESTAS", "ESTOS", "SOBRE", "ENTRE", "DESDE", "HASTA", "SEGUN", "TODOS",
           "TODAS", "CADA", "DICHA", "DICHO", "MEDIANTE", "TRAVES", "ORDENANZA", "ORDENANZAS", "MUNICIPAL",
           "MUNICIPALES", "INFORME", "INFORMES", "CANTON", "IBARRA", "DIRECCION", "OTRAS", "OTROS", "DEBE",
           "PERIODO", "CORRESPONDIENTE", "RESPECTIVO", "RESPECTIVA", "MISMO", "MISMA", "TIENE", "TIENEN"}


def articulos_en(t: str) -> set[str]:
    """'Arts. 31, 34 y 38; art. 60, literal b)' -> {'31', '34', '38', '60'}."""
    out: set[str] = set()
    for m in _ART.finditer(sin_tildes(t)):
        out |= set(re.findall(r"\d+", m.group(1)))
    return out


def _raices(t: str) -> set[str]:
    s = sin_tildes(t)
    out = {w[:6] for w in re.findall(r"[A-Z]{4,}", s) if w not in _VACIAS}
    out |= {n.replace(".", "").replace(",", "") for n in re.findall(r"\d[\d.,]{2,}\d", s)}
    return out


def _texto_fila(f: dict[str, Celda]) -> str:
    return " ".join(f[k].texto() for k in ("articulo", "obligacion", "acciones", "evidencia") if k in f)


def _parecidos(texto: str, filas: list[dict[str, Celda]]) -> list[float]:
    """Cuánto habla `texto` de lo mismo que cada fila (las palabras que están en todas las filas no cuentan)."""
    raices = [_raices(_texto_fila(f)) for f in filas]
    mias = _raices(texto)
    n = len(filas)
    puntos = []
    for rs in raices:
        p = 0.0
        for w in mias & rs:
            df = sum(1 for x in raices if w in x)
            if df < n:
                p += 1.0 / df
        puntos.append(p)
    return puntos


_NADA = re.compile(r"^\W*(NINGUN[OA]?|NADA|SIN\s+(DIFICULTAD|NOVEDAD)|NO\s+EXISTE|NO\s+HAY|N/?A\b)")
GENERAL = "Es general del informe (no es de un solo artículo): va en todas sus filas."
GENERAL_RESULTADOS = "Los resultados (sección 4) son de toda la ordenanza: van todos en todas las filas del informe."


def destino(d: dict[str, str], filas: list[dict[str, Celda]], principal: str = "") -> tuple[list[int], str, str]:
    """A qué filas va un indicador o una dificultad: (filas, cómo, explicación).
    cómo = 'articulo' (cita el artículo de esa fila), 'texto' (habla de lo mismo que esa obligación),
    'general' (es de todo el informe: va en todas las filas) o 'unica' (el informe tiene una sola fila)."""
    n = len(filas)
    if n == 1:
        return [0], "unica", ""
    texto = " ".join(v for v in d.values() if v)
    lo_principal = sin_tildes(d.get(principal, ""))
    if _NADA.search(lo_principal) or _NO_APLICA.search(lo_principal):
        return list(range(n)), "general", GENERAL          # "Ninguno", "no tiene competencia"...: vale para todo
    arts = articulos_en(texto)
    if arts:
        comunes = [arts & articulos_en(f["articulo"].texto()) for f in filas]
        mejor = max(len(c) for c in comunes)
        if mejor:
            cands = [i for i, c in enumerate(comunes) if len(c) == mejor]
            if len(cands) > 1:
                p = _parecidos(texto, filas)
                top = max(p[i] for i in cands)
                if top > 0 and sum(1 for i in cands if p[i] == top) == 1:
                    cands = [i for i in cands if p[i] == top]
            citados = sorted(set().union(*(comunes[i] for i in cands)), key=int)
            return cands, "articulo", ("El informe lo relaciona con el art. " + ", ".join(citados)
                                       + ": va en la fila de ese artículo.")
    p = _parecidos(texto, filas)
    orden = sorted(range(n), key=lambda i: -p[i])
    mejor, segundo = p[orden[0]], p[orden[1]]
    if mejor >= 3 and mejor >= 2 * segundo:
        return [orden[0]], "texto", ("No cita artículo, pero habla de lo mismo que esta obligación: "
                                     "se puso solo en esta fila. Confirme.")
    return list(range(n)), "general", GENERAL


def repartir(r: Resultado, tablas, reglas, claves, fila_base, poner, todo_general: bool = False) -> list[dict[str, str]]:
    """Indicadores (sección 4) o dificultades (sección 5): lo de un artículo a su fila, lo general a todas."""
    mapa_, filas_ = _tabla_con_encabezado(tablas, reglas, 2)
    items = []
    for fila in filas_:
        d = {k: _celda(fila, mapa_.get(k)) for k, _ in reglas}
        if any(d[k] for k in claves):
            items.append(d)
    if not items:
        return items
    if not r.filas:
        nueva = fila_base()
        for k in CLAVES:
            nueva.setdefault(k, Celda("", "vacio"))
        r.filas.append(nueva)
    por_fila: dict[int, list[tuple[dict, str, str]]] = {i: [] for i in range(len(r.filas))}
    for d in items:
        if todo_general:
            filas_d, como, nota = list(range(len(r.filas))), ("unica" if len(r.filas) == 1 else "general"), (
                "" if len(r.filas) == 1 else GENERAL_RESULTADOS)
        else:
            filas_d, como, nota = destino(d, r.filas, claves[0])
        for i in filas_d:
            por_fila[i].append((d, como, nota))
    for i, lista in por_fila.items():
        if not lista:
            for k in claves:
                poner(r.filas[i], k, "")
            continue
        lista.sort(key=lambda x: x[1] == "general")          # primero lo propio de la fila
        notas = list(dict.fromkeys(n for _, _, n in lista if n))
        dudoso = any(como == "texto" for _, como, _ in lista)
        for k in claves:
            vals = [d[k] for d, _, _ in lista]
            if not any(vals):
                poner(r.filas[i], k, "")
                continue
            valor = vals[0] if len(vals) == 1 else "\n".join(f"{j}) {v or '—'}" for j, v in enumerate(vals, 1))
            poner(r.filas[i], k, valor, "revisar" if dudoso else "ok", "\n".join(notas),
                  fuente="\n".join(v for v in vals if v))
    return items


def _no_aplica_sin_datos(r: Resultado) -> None:
    """Fila 'No aplica' (derogada, sin competencia): lo vacío no es un error del técnico, solo se avisa."""
    for f in r.filas:
        if f.get("estado") and f["estado"].valor == "No aplica":
            for k in ("articulo", "obligacion"):
                if f[k].estado == "falta":
                    f[k] = Celda("", "revisar", "El informe lo deja vacío porque la obligación no aplica "
                                                "(derogada o sin competencia).")


# ------------------------------------------------------------------ armar filas
def extraer(inf: lector.Informe, tecnico: str = "") -> Resultado:
    r = Resultado(informe=inf)
    if inf.error:
        r.avisos.append(inf.error)
        return r
    gen: dict[str, Celda] = {}

    def poner(d: dict, clave: str, valor, estado_="ok", nota="", fuente=None):
        if valor in ("", None):
            d[clave] = Celda("", "falta" if clave in OBLIGATORIAS else "vacio",
                             nota or (PISTAS.get(clave, "No está en el informe") if clave in OBLIGATORIAS else ""))
        else:
            d[clave] = Celda(valor, estado_, nota, valor if fuente is None else fuente)

    # Control: el memorando y la fecha de recepción están SIEMPRE en documentos externos (Quipux):
    # se escriben a mano, no se buscan en el informe (pedido de David, 2026-12-02).
    poner(gen, "memorando", "", nota=PISTAS["memorando"])
    fecha_doc = _firmas(inf).get("fecha")
    fd = fecha_larga(fecha_doc[0]) if fecha_doc else None
    poner(gen, "fecha_recepcion", "", nota=PISTAS["fecha_recepcion"] + (
        f" El informe está fechado el {fd:%d/%m/%Y}: la recepción es ese día o después." if fd else ""))

    # 1. Información general
    g = _general_desde_tabla(inf.tablas("general"))
    for k, v in _general_desde_parrafos(inf.parrafos("general")).items():
        g.setdefault(k, v)
    for clave in ("direccion", "servidor", "ordenanza", "vigencia", "dependencias"):
        poner(gen, clave, g.get(clave, ""))
    txt_periodo = g.get("periodo", "")
    desde, hasta, seguro = periodo(txt_periodo) if txt_periodo else (None, None, False)
    nota = "" if seguro else f"Calculado de «{txt_periodo}»: confirme"
    poner(gen, "desde", desde or "", "ok" if seguro else "revisar",
          nota if desde else "No se entendió el período", fuente=txt_periodo)
    poner(gen, "hasta", hasta or "", "ok" if seguro else "revisar",
          nota if hasta else "No se entendió el período", fuente=txt_periodo)

    # 2, 6
    objeto = "\n".join(inf.parrafos("objeto"))
    if _GUIA.search(sin_tildes(objeto)):
        poner(gen, "objeto", "", nota=f"El informe dejó sin llenar el texto de guía del formato («{objeto[:70]}…»). "
                                      "Pida el objeto y alcance a la dirección o escríbalo usted.")
    else:
        poner(gen, "objeto", objeto)
    poner(gen, "conclusiones", "\n".join(inf.parrafos("conclusiones")))

    # 7. Anexos y firmas
    anexos = [p for p in inf.parrafos("anexos") if not _es_firma(p)]
    poner(gen, "anexos", _sin_numero("\n".join(anexos)), fuente="\n".join(anexos))
    f = _firmas(inf)
    fecha_inf = fecha_larga(f["fecha"][0]) if "fecha" in f else None
    if "elaborado" in f:
        nombre, fuente_ = f["elaborado"]
        poner(gen, "elaborado", re.sub(r"\s+—\s+", " / ", nombre, count=1), fuente=nombre.split(" — ")[0])
    else:
        poner(gen, "elaborado", "")
    if "revisado" in f:
        nombre, _ = f["revisado"]
        partes = nombre.split(" — ")
        valor = partes[0] + (", " + " ".join(partes[1:]) if len(partes) > 1 else "")
        if fecha_inf:
            valor += f" / {fecha_inf:%d-%m-%Y}"
        poner(gen, "revisado", valor, fuente=partes[0])
    else:
        poner(gen, "revisado", "")
    poner(gen, "tecnico", tecnico, nota="Quién ingresa la fila (arriba, «Técnico»)")

    # 3. Seguimiento
    mapa, filas_seg = _tabla_con_encabezado(inf.tablas("seguimiento"), _REG_SEG, 3)
    nota_seg = " ".join(p for p in inf.parrafos("seguimiento") if re.match(r"\s*(NOTA|\*)", sin_tildes(p)))
    obligaciones = []
    for fila in filas_seg:
        d = {k: _celda(fila, mapa.get(k)) for k, _ in _REG_SEG}
        if not any(d.values()):
            continue
        obligaciones.append(d)
    if not obligaciones:
        r.avisos.append("No se encontró la tabla de obligaciones (sección 3).")

    def fila_base() -> dict[str, Celda]:
        return {k: Celda(v.valor, v.estado, v.nota, v.fuente) for k, v in gen.items()}

    for d in obligaciones:
        fila = fila_base()
        for clave in ("articulo", "obligacion", "acciones", "evidencia"):
            poner(fila, clave, d[clave])
        est, seguro = estado(d["estado"])
        texto_fila = " ".join(d[k] for k in ("articulo", "obligacion", "acciones", "evidencia"))
        obs: list[str] = []
        if est:
            nota_e = "" if seguro else f"El informe dice «{d['estado']}»: confirme"
            if est == "Parcial" and re.search(r"VIGENTE", sin_tildes(d["estado"])):
                nota_e = (f"El informe dice «{d['estado']}»: es una obligación que sigue corriendo y, según los "
                          "criterios del formato, va Parcial (no se declara cumplida para siempre). Confirme.")
            elif est == "No aplica" and not seguro:
                nota_e = f"El informe dice «{d['estado']}»: no le corresponde o ya no rige. Confirme."
            poner(fila, "estado", est, "ok" if seguro else "revisar", nota_e, fuente=d["estado"])
            if not seguro:
                obs.append(f"Estado según el informe: «{d['estado']}».")
        elif not d["estado"] and _NO_APLICA.search(sin_tildes(texto_fila)):
            frase = _NO_APLICA.search(sin_tildes(texto_fila)).group(0).lower()
            poner(fila, "estado", "No aplica", "revisar",
                  f"El informe no pone estado, pero dice «{frase}»: no aplica. Confirme.", fuente="")
        else:
            poner(fila, "estado", "", nota=f"El informe dice «{d['estado']}»" if d["estado"] else "")
        if "*" in d["estado"] and nota_seg:
            obs.append("Nota del informe: " + nota_seg)
        if obs:
            poner(fila, "observaciones", "\n".join(obs), "revisar",
                  "Lo que el informe dice del estado de esta obligación", fuente=nota_seg or d["estado"])
        else:
            poner(fila, "observaciones", "")
        r.filas.append(fila)

    # 4 y 5: lo que es de un artículo va a su fila; lo general del informe va en TODAS sus filas
    # Sección 4: los resultados son de toda la ordenanza (la tabla no tiene artículo; un «Art. 38» en la fuente
    # es la fuente de verificación, no la fila): TODOS van en TODAS las filas del informe (David, 2026-12-03).
    repartir(r, inf.tablas("indicadores"), _REG_IND, ["resultado", "fuente"], fila_base, poner, todo_general=True)
    repartir(r, inf.tablas("dificultades"), _REG_DIF, ["dificultad", "causa", "accion", "responsable"],
             fila_base, poner)
    _no_aplica_sin_datos(r)

    if not r.filas:          # sin obligaciones: una fila con los datos generales para no perderlos
        r.filas.append(fila_base())
    for fila in r.filas:
        for k in CLAVES[1:]:
            if k not in fila:
                poner(fila, k, "")
        fila["n"] = Celda("", "vacio")
    return r


def procesar(t, rutas: list[str], tecnico: str = "") -> list[Resultado]:
    """Corre en segundo plano (t = Trabajador)."""
    out = []
    for i, ruta in enumerate(rutas, start=1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i, len(rutas), Path(ruta).name)
        out.append(extraer(lector.armar(ruta), tecnico))
    return out


# ------------------------------------------------------------------ archivos que no son informes: ¿anexos?
_PALABRA = re.compile(r"[A-Z0-9]{4,}")
_COMUNES = {"INFORME", "ORDENANZA", "ORDENANZAS", "CUMPLIMIENTO", "SIGNED", "FIRMADO", "ANEXO", "ANEXOS", "COPIA",
            "SCAN", "SCANNED", "DOCUMENTO", "MUNICIPAL", "IMAGE"}


def _palabras(t: str) -> set[str]:
    return {w for w in _PALABRA.findall(sin_tildes(t)) if w not in _COMUNES and (not w.isdigit() or len(w) >= 5)}


def describir(inf: lector.Informe) -> str:
    """Primera línea con contenido, para saber qué es el archivo."""
    for elementos in inf.secciones.values():
        for e in elementos:
            t = e.texto if e.tipo == "p" else " ".join(c for f in e.filas[:1] for c in f if c)
            t = re.sub(r"\s+", " ", t or "").strip()
            if len(t) > 8:
                return t[:90]
    return "sin texto (escaneado o imagen)"


def asignar_anexos(resultados: list[Resultado]) -> list[str]:
    """Los archivos que NO son informes se revisan como posibles anexos de un informe cargado y se anotan
    en su columna ANEXOS (en amarillo, para confirmar). Devuelve lo que se hizo, para avisar."""
    informes = [r for r in resultados if r.filas and not r.informe.error]
    otros = [r for r in resultados if not r.filas and not r.anexo_de]
    avisos = []
    for o in otros:
        if not informes:
            break
        carpeta, nombre = o.informe.ruta.parent, o.informe.ruta.stem
        texto_o = " ".join(e.texto if e.tipo == "p" else " ".join(c for f in e.filas for c in f if c)
                           for el in o.informe.secciones.values() for e in el)[:20000]
        mejor, puntos_mejor, razon_mejor = None, -1, ""
        for r in informes:
            puntos, razones = 0, []
            if r.informe.ruta.parent == carpeta:
                puntos += 2
                razones.append("está en la misma carpeta")
            memo = r.filas[0]["memorando"].texto()
            if memo and (memo in sin_tildes(nombre) or memo in sin_tildes(texto_o)):
                puntos += 3
                razones.append(f"menciona el memorando {memo}")
            anexos_txt = r.filas[0]["anexos"].texto()
            comunes_anexos = _palabras(nombre) & _palabras(anexos_txt)
            if comunes_anexos:
                puntos += 2
                razones.append("el informe lo nombra en sus anexos")
            comunes = _palabras(nombre) & _palabras(r.informe.ruta.stem)
            if comunes:
                puntos += min(2, len(comunes))
                razones.append("su nombre se parece al del informe")
            if puntos > puntos_mejor:
                mejor, puntos_mejor, razon_mejor = r, puntos, ", ".join(razones)
        if mejor is None or (len(informes) > 1 and puntos_mejor <= 0):
            continue
        if not razon_mejor:
            razon_mejor = "vino junto con el informe"
        o.anexo_de = mejor.nombre
        linea = f"Adjunto: {o.nombre} ({describir(o.informe)})"
        for f in mejor.filas:
            c = f["anexos"]
            if o.nombre in c.texto():
                continue
            previo = c.texto()
            if sin_tildes(previo).strip(" .") in ("NO APLICA", "NINGUNO", "NINGUNA", ""):
                previo = (previo + " (según el informe)") if previo else ""
            nota = (c.nota + "\n" if c.nota else "") + (f"«{o.nombre}» no es un informe: se tomó como anexo porque "
                                                       f"{razon_mejor}. Confirme.")
            f["anexos"] = Celda((previo + "\n" if previo else "") + linea, "revisar", nota, o.nombre)
        avisos.append(f"«{o.nombre}» no es un informe: lo puse como anexo de «{mejor.nombre}» ({razon_mejor}).")
    return avisos
