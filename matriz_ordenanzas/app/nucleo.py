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


def estado(t: str) -> tuple[str, bool]:
    """Estado del informe -> (una de las 4 opciones o "", seguro)."""
    s = sin_tildes(t).strip(" .*:")
    if not s:
        return "", False
    for e in ESTADOS:
        if s == sin_tildes(e) or s == sin_tildes(e)[:-1] + "O":      # Cumplida / Cumplido
            return e, True
    if re.search(r"NO\s+APLICA|INAPLICABLE|N/?A\b", s):
        return "No aplica", False
    if re.search(r"PARCIAL|EN\s+PROCESO|EN\s+EJECUCION|EN\s+CURSO|AVANCE|CONTINU|PERMANENTE|EN\s+TRAMITE", s):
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
    for t in tablas:
        if not t:
            continue
        for k, fila in enumerate(t[:2]):
            mapa = _columnas(fila, reglas)
            if len(mapa) >= minimo:
                return mapa, t[k + 1:]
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
                             nota or ("No está en el informe" if clave in OBLIGATORIAS else ""))
        else:
            d[clave] = Celda(valor, estado_, nota, valor if fuente is None else fuente)

    # Control
    memo = memorando_de(inf.nombre)
    poner(gen, "memorando", memo, "revisar" if memo else "falta",
          "Tomado del nombre del archivo" if memo else "Escriba el memorando con el que llegó", fuente="")
    poner(gen, "fecha_recepcion", "", nota="Escriba la fecha en que llegó el informe")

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
    poner(gen, "objeto", "\n".join(inf.parrafos("objeto")))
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
        if est:
            nota_e = "" if seguro else f"El informe dice «{d['estado']}»: confirme"
            poner(fila, "estado", est, "ok" if seguro else "revisar", nota_e, fuente=d["estado"])
        else:
            poner(fila, "estado", "", nota=f"El informe dice «{d['estado']}»" if d["estado"] else "")
        if "*" in d["estado"] and nota_seg:
            poner(fila, "observaciones", "Nota del informe: " + nota_seg, "revisar",
                  "Nota del asterisco del informe", fuente=nota_seg)
        else:
            poner(fila, "observaciones", "")
        r.filas.append(fila)

    # 4 y 5: a la fila de su artículo, o en orden
    def repartir(tablas, reglas, claves, que):
        mapa_, filas_ = _tabla_con_encabezado(tablas, reglas, 2)
        items = []
        for fila in filas_:
            d = {k: _celda(fila, mapa_.get(k)) for k, _ in reglas}
            if any(d[k] for k in claves):
                items.append(d)
        libres = list(range(len(r.filas)))
        for n, d in enumerate(items):
            destino, nota_ = None, ""
            if d.get("articulo"):
                buscado = _articulo_clave(d["articulo"])
                for i, f_ in enumerate(r.filas):
                    if _articulo_clave(f_["articulo"].texto()) == buscado and i in libres:
                        destino, nota_ = i, f"Puesto en la fila de {d['articulo']}"
                        break
            if destino is None:
                vacias = [i for i in libres if not any(r.filas[i].get(k, Celda()).valor for k in claves)]
                if vacias:
                    destino = vacias[0]
                    nota_ = f"El informe no dice a qué artículo pertenece {que}: se puso en orden"
            if destino is None:
                nueva = fila_base()
                for k in ("articulo", "obligacion", "acciones", "estado", "evidencia", "observaciones"):
                    nueva[k] = Celda("", "vacio")
                for k in CLAVES:
                    nueva.setdefault(k, Celda("", "vacio"))
                r.filas.append(nueva)
                destino = len(r.filas) - 1
                nota_ = f"Fila extra: hay más filas de la sección 4 o 5 que obligaciones"
            if destino in libres:
                libres.remove(destino)
            for k in claves:
                poner(r.filas[destino], k, d[k], "revisar" if nota_ and not nota_.startswith("Puesto") else "ok",
                      nota_ if not nota_.startswith("Puesto") else "")
        return items

    repartir(inf.tablas("indicadores"), _REG_IND, ["resultado", "fuente"], "este indicador")
    repartir(inf.tablas("dificultades"), _REG_DIF, ["dificultad", "causa", "accion", "responsable"], "esta dificultad")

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
