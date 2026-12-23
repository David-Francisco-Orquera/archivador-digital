"""Lectura de las matrices del PP (sin ventana). Nunca modifica los Excel de origen."""
from __future__ import annotations
import collections
import re, unicodedata
from dataclasses import dataclass, field
from functools import lru_cache
import openpyxl

def norm(t) -> str:
    return _norm(str(t or ""))


@lru_cache(maxsize=200_000)          # 3.49: los mismos textos se comparan miles de veces
def _norm(t: str) -> str:
    t = unicodedata.normalize("NFD", t).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9 ]", " ", t)).strip()

# ---------- códigos ----------
_RX_PROC = re.compile(r"\b(COTO|MCO|LICO|SIE|MCBS|CDC|RE|LICS|MCS)\s*-\s*GAD(?:M)?\s*[-. ]\s*(?:IBARRA|I)\s*-\s*(\d{3})?-?\s*(\d{4})\s*-\s*(\d{3})?", re.I)
_RX_NEW = re.compile(r"\b(COTO|MCO|LICO|SIE|MCBS|CDC|LICS|MCS)\s*-\s*GAD\s*M?\s*[-. ]\s*IBARRA\s*-\s*(\d{4})\s*-\s*(\d{3})", re.I)
_RX_OLD = re.compile(r"\b(COTO|MCO|LICO|SIE|MCBS|CDC|LICS|MCS)\s*-\s*GAD\s*-\s*I\s*-\s*(\d{3})\s*-\s*(\d{4})", re.I)
_RX_CONTRATO = re.compile(r"DA\s*[-.]\s*UEC\s*-\s*(\d{4})\s*-\s*(\d{3})", re.I)
# Sin «SP-», «STE-»... delante: «SP-023-PSM-2025» es un contrato de servicios, no el convenio 023-PSM-2025
# (David 22/12: el Excel 3 los confundía y quitaba obras del convenio como pagadas).
_RX_CONVENIO = re.compile(r"(?<![A-Z]-)(?<![A-Z]{2}-)(?<![A-Z]{3}-)(?<![A-Z]{4}-)\b(\d{1,3})\s*-\s*(PSM|DPCYG|GADPI-PS|GPI-PS|DPCG)\s*-\s*(\d{4})\b", re.I)

def procesos_en(texto) -> list[str]:
    """Códigos de proceso SERCOP en un texto, normalizados a TIPO-GADM-IBARRA-AAAA-NNN o TIPO-GAD-I-NNN-AAAA."""
    t = str(texto or "")
    out = [f"{a.upper()}-GADM-IBARRA-{y}-{n}" for a, y, n in _RX_NEW.findall(t)]
    out += [f"{a.upper()}-GAD-I-{n}-{y}" for a, n, y in _RX_OLD.findall(t)]
    return list(dict.fromkeys(out))

def contratos_en(texto) -> list[str]:
    return list(dict.fromkeys(f"DA-UEC-{y}-{n}" for y, n in _RX_CONTRATO.findall(str(texto or ""))))

def convenios_en(texto) -> list[str]:
    return list(dict.fromkeys(f"{int(n):03d}-{t.upper()}-{y}" for n, t, y in _RX_CONVENIO.findall(str(texto or ""))))

def es_anio(v):
    try:
        f = float(v)
        return f.is_integer() and 2015 <= f <= 2035
    except (TypeError, ValueError):
        return False

def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return None

# ---------- hojas de parroquia ----------
@dataclass
class Obra:
    parroquia: str
    seccion: str
    hoja: str
    fila: int
    numero: str
    barrio: str
    obra: str
    sector: str
    valores: dict = field(default_factory=dict)        # año -> valor
    observaciones: dict = field(default_factory=dict)  # año -> texto
    notas: str = ""                                    # columnas a la derecha del TOTAL
    col_valor: dict = field(default_factory=dict)      # año -> columna (1 = A) del valor
    col_obs: dict = field(default_factory=dict)        # año -> columna de la primera OBSERVACIÓN

    @property
    def id(self):
        return f"{norm(self.parroquia)[:12].replace(' ', '')}-F{self.fila:03d}"

def leer_parroquias(ruta) -> tuple[list[Obra], list[str]]:
    wb = openpyxl.load_workbook(ruta, data_only=True)
    obras, avisos = [], []
    for ws in wb.worksheets:
        titulo = ws.title.strip()
        if titulo.upper() in ("RESUMEN",):
            continue
        if titulo.upper().startswith("PUEBLOS"):
            avisos.append(f"La hoja «{titulo}» (pueblos y nacionalidades) se muestra aparte en el tablero, con su mismo formato.")
            continue
        parroquia = "LA ESPERANZA" if norm(titulo) == "LA ESPERENZA" else titulo
        mapa, col_total, seccion = None, None, ""
        for fila in ws.iter_rows(max_row=min(ws.max_row, 400)):
            vals = [c.value for c in fila]
            if not any(v is not None for v in vals):
                continue
            # ¿cabecera con años?
            tot = [i for i, v in enumerate(vals) if norm(v) == "TOTAL"]
            limite = tot[0] if tot else len(vals)
            anios = []
            for i, v in enumerate(vals[:limite]):
                # los años de cabecera van en orden creciente; un año suelto a la derecha (notas) se descarta
                if i >= 3 and es_anio(v) and (not anios or int(float(v)) > anios[-1][1]):
                    anios.append((i, int(float(v))))
            a0 = vals[0]
            fila_de_obra = isinstance(a0, (int, float)) or (isinstance(a0, str) and a0.strip().isdigit())
            if len(anios) >= 2 and not fila_de_obra:
                nuevo = {}
                for k, (i, y) in enumerate(anios):
                    fin = anios[k + 1][0] if k + 1 < len(anios) else len(vals)
                    obs = [j for j in range(i + 1, fin) if "OBSERV" in norm(vals[j])]
                    nuevo[y] = (i, obs)
                mapa = nuevo
                col_total = tot[0] if tot else col_total   # secciones sin TOTAL usan el de la cabecera anterior
                a = vals[0]
                if isinstance(a, str) and not a.strip().isdigit() and norm(a) not in ("NO",):
                    seccion = a.strip()
                continue
            primeras = [norm(v) for v in vals[:4]]
            if any(p.startswith(("TOTAL GENERAL", "TOTAL PARROQUIAL")) for p in primeras):
                break                       # debajo de esto están los cuadros de resumen, no obras
            a, b = vals[0], vals[1] if len(vals) > 1 else None
            if isinstance(a, str) and not re.fullmatch(r"\s*\d+\s*", a) and b in (None, ""):
                if norm(a).startswith("TOTAL"):
                    seccion = "SIN SECCION (debajo de " + a.strip() + ")"
                elif not norm(a).startswith("ELABORADO"):
                    seccion = a.strip()
                continue
            n = num(a) if not isinstance(a, str) else (float(a) if a.strip().isdigit() else None)
            if n is None or mapa is None or len(vals) < 4:
                continue
            obra_txt = vals[2]
            if obra_txt in (None, ""):
                continue
            o = Obra(parroquia, seccion, titulo, fila[0].row, str(int(n)),
                     str(vals[1] or "").strip(), str(obra_txt).strip(), str(vals[3] or "").strip())
            for y, (i, obs) in mapa.items():
                v = num(vals[i]) if i < len(vals) else 0
                if v is None:
                    avisos.append(f"{titulo} fila {o.fila}: valor no numérico en {y}: {vals[i]!r}")
                    v = 0
                o.valores[y] = v
                o.observaciones[y] = " / ".join(str(vals[j]).strip() for j in obs if j < len(vals) and vals[j] not in (None, ""))
                o.col_valor[y] = i + 1
                if obs:
                    o.col_obs[y] = obs[0] + 1
            if col_total is not None:
                o.notas = " / ".join(str(v).strip() for v in vals[col_total + 1:] if isinstance(v, str) and v.strip())
            obras.append(o)
    return obras, avisos

# ---------- contratos ----------
@dataclass
class ObraContrato:
    hoja: str
    fila: int
    contrato: str
    proceso: str
    obra: str
    barrio: str
    parroquia: str
    anio: str
    priorizado: float
    presupuestado: float
    es_pp: bool

def leer_contratos(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    cab, detalle, avisos = {}, [], []   # cab: contrato/proceso -> dict
    # RESUMEN
    if "RESUMEN" in wb.sheetnames:
        for fila in wb["RESUMEN"].iter_rows(min_row=5, values_only=True):
            procs, conts = procesos_en(fila[1]), contratos_en(fila[2])
            if not procs and not conts:
                continue
            d = {"proceso": procs[0] if procs else "", "contrato": conts[0] if conts else "",
                 "parroquias": str(fila[3] or ""), "detalle": str(fila[4] or ""), "monto": num(fila[5]),
                 "pp": num(fila[6]), "contratista": str(fila[7] or "").strip(), "obs": str(fila[12] or "")}
            for k in (d["proceso"], d["contrato"]):
                if k:
                    cab[k] = d
    for ws in wb.worksheets:
        if ws.title in ("RESUMEN", "DIFERENCIAS", "PROYECTOS CONTRAPARTE"):
            continue
        texto = " ".join(str(v) for r in ws.iter_rows(max_row=3, values_only=True) for v in r if v)
        procs, conts = procesos_en(texto + " " + ws.title), contratos_en(texto + " " + ws.title)
        proceso, contrato = (procs[0] if procs else ""), (conts[0] if conts else "")
        if not proceso and contrato in cab:
            proceso = cab[contrato]["proceso"]
        es_pp = True
        for fila in ws.iter_rows(min_row=4):
            vals = [c.value for c in fila]
            a = vals[0]
            if isinstance(a, str) and "INVERSION MUNICIPAL" in norm(a):
                es_pp = False
                continue
            if num(a) in (None, 0.0) or isinstance(a, str) and not a.strip().isdigit():
                continue
            if len(vals) < 8 or not vals[1]:
                continue
            detalle.append(ObraContrato(ws.title, fila[0].row, contrato, proceso, str(vals[1]).strip(),
                                        str(vals[2] or "").strip(), str(vals[3] or "").strip(), str(vals[5] or ""),
                                        num(vals[6]) or 0.0, num(vals[7]) or 0.0,
                                        es_pp and "NO ES PP" not in norm(vals[9] if len(vals) > 9 else "")))
    return cab, detalle, avisos

# ---------- Formato de Inversión (FI) ----------
def leer_fi(ruta):
    """Devuelve (parroquia, anio, monto_total, filas) del primer libro del Formato de Inversión.
    Las columnas se reconocen por los datos y no por la cabecera (suele venir corrida): el valor es la columna
    numérica que más se repite, el barrio la que sigue al #, la obra la de textos más largos y el «sector» la que
    viene después de la obra. Sirve para el FI viejo (E obra, F sector, G valor) y el nuevo (D obra, E proyecto,
    F valor). También toma las filas de las secciones sin # (seguridad, gastos administrativos, prioritarios)."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb.worksheets[0]
    parroquia, anio, total, cab = "", None, None, None
    for fila in ws.iter_rows(max_row=min(ws.max_row, 15)):
        for c in fila:
            t = str(c.value or "")
            T = t.upper()
            if "PARROQUIA" in T and ":" in t and not parroquia:
                parroquia = re.split(r"\s{2,}|\t|VALOR", t.split(":", 1)[-1].strip(), flags=re.I)[0].strip()
            m = re.search(r"PARTICIPATIVO\s+(\d{4})", T)
            if m and anio is None:
                anio = int(m.group(1))
            resto = t[T.index("VALOR") + 5:] if "VALOR" in T else ""
            if re.search(r"\d", resto) and total is None:
                total = num(re.sub(r"[^\d,]", "", resto).replace(",", "."))
            if cab is None and "BARRIO" in norm(t) and len(t) < 40:
                cab = c.row
    filas_crudas = []
    for fila in ws.iter_rows(min_row=(cab or 7) + 1):
        v = [c.value for c in fila]
        txt = " ".join(norm(x) for x in v[:3] if isinstance(x, str))
        if "ELABORADO" in txt or "VALIDADO" in txt:
            break
        filas_crudas.append((fila[0].row, v))
    # columna del valor: la primera numérica (desde la D) que más se repite
    conteo = collections.Counter()
    for _f, v in filas_crudas:
        i = next((i for i in range(3, len(v)) if isinstance(v[i], (int, float)) and not isinstance(v[i], bool)
                  and v[i]), None)
        if i is not None:
            conteo[i] += 1
    if not conteo:
        return parroquia, anio, total, []
    cv = conteo.most_common(1)[0][0]
    largos = {}
    for _f, v in filas_crudas:
        for i in range(3, cv):
            if i < len(v) and isinstance(v[i], str) and v[i].strip():
                largos.setdefault(i, []).append(len(v[i].strip()))
    co = max(largos, key=lambda i: sum(largos[i]) / len(largos[i])) if largos else cv - 1
    cs = co + 1 if co + 1 < cv else None
    ct = 3 if co > 3 else None

    def txt(v, i):
        return str(v[i]).strip() if i is not None and i < len(v) and v[i] is not None else ""

    filas, seccion, barrio_sec = [], "", ""
    for nf, v in filas_crudas:
        if isinstance(v[0], str) and v[0].strip():
            seccion, barrio_sec = v[0].strip(), ""
        if any(norm(x).startswith("TOTAL") for x in v[:cv] if isinstance(x, str)):
            continue
        valor = num(v[cv]) if cv < len(v) else None
        obra = txt(v, co)
        barrio = txt(v, 2)
        if barrio:
            barrio_sec = barrio
        if not obra or valor in (None, 0.0):
            continue
        filas.append({"fila": nf, "seccion": seccion, "numero": v[1] if len(v) > 1 else None,
                      "barrio": barrio or barrio_sec, "tipo": txt(v, ct), "obra": obra, "sector": txt(v, cs),
                      "valor": valor, "obs": txt(v, cv + 2)})
    return parroquia, anio, total, filas


# ---------- hoja RESUMEN de la matriz (lo que la Dirección reporta como ejecutado) ----------
def leer_resumen(ruta) -> dict:
    """{PARROQUIA (normalizada): fracción ejecutada} tal como la escribió la Dirección en la hoja RESUMEN."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    hoja = next((ws for ws in wb.worksheets if norm(ws.title) == "RESUMEN"), None)
    out = {}
    if hoja is None:
        return out
    col = None
    for fila in hoja.iter_rows(values_only=True):
        if col is None:
            for i, v in enumerate(fila):
                if norm(v) == "EJECUTADO":
                    col = i
            continue
        nombre, v = (fila[0] if fila else None), (fila[col] if col < len(fila) else None)
        if isinstance(nombre, str) and isinstance(v, (int, float)) and 0 <= v <= 1:
            out[norm(nombre)] = float(v)
    return out


def leer_avance_anios(ruta) -> dict:
    """{hoja: {año: fracción ejecutada}} del cuadro que la Dirección tiene debajo del TOTAL GENERAL de cada
    parroquia (montos «EJECUTADO» y «POR EJECUTAR» por año). Fracción = ejecutado / (ejecutado + por ejecutar)."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    out = {}
    for ws in wb.worksheets:
        fila_tg = None
        for fila in ws.iter_rows(max_row=min(ws.max_row, 400)):
            if any(norm(c.value) in ("TOTAL GENERAL", "TOTAL PARROQUIAL") for c in fila[:4]):
                fila_tg = fila[0].row
                break
        if fila_tg is None:
            continue
        montos: dict = {}
        fracciones: dict = {}
        for r in range(fila_tg + 1, fila_tg + 18):
            for c in range(1, 30):
                etiqueta = norm(ws.cell(r, c + 1).value)
                v = ws.cell(r, c).value
                if etiqueta not in ("EJECUTADO", "POR EJECUTAR") or not isinstance(v, (int, float)):
                    continue
                anio = None
                for rr in range(r - 1, fila_tg, -1):
                    if es_anio(ws.cell(rr, c).value):
                        anio = int(float(ws.cell(rr, c).value))
                        break
                if anio is None:
                    continue
                destino = montos if v > 1 else fracciones      # montos en dólares o porcentaje (0 a 1)
                destino.setdefault(anio, {})[etiqueta] = float(v)
        res = {}
        for anio in set(montos) | set(fracciones):
            m = montos.get(anio, {})
            eje, por = m.get("EJECUTADO"), m.get("POR EJECUTAR")
            if eje is not None and (eje + (por or 0)) > 0:
                res[anio] = eje / (eje + (por or 0))
            elif "EJECUTADO" in fracciones.get(anio, {}):
                res[anio] = fracciones[anio]["EJECUTADO"]
            elif "POR EJECUTAR" in fracciones.get(anio, {}):
                res[anio] = 1 - fracciones[anio]["POR EJECUTAR"]
        if res:
            out[ws.title] = res
    return out
