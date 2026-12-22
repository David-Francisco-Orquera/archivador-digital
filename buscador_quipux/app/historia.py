"""Resumen e historia de lo encontrado en Quipux, SIN inteligencia artificial y SIN internet (así se prueba con pytest).

David 22/12/2026: «aparte de buscar quiero que me genere contexto: de lo que pusiste está pasando estos temas, x o y
persona es responsable de eso o esta es la situación en este trámite... un resumen y generar una historia».

Solo usa lo que ya trae la lista de Quipux (fecha, número, tipo, asunto, De, Para, Lo tiene ahora, estado,
referencia) y, si se trajo, el recorrido. NO lee el texto de los documentos (abrirlos los marca como «leído»).

1. Junta los documentos en TRÁMITES: los que se citan (referencia o número dentro del asunto) y los que tienen casi el
   mismo asunto («RE: ...», «Respuesta a ...») van juntos.
2. Por trámite: desde/hasta, quién lo lleva (quién más firma), quién lo tiene ahora, situación y su historia.
3. Resumen general: de qué se habla (palabras que más se repiten), quién lleva el tema, dónde está ahora, lo último que
   pasó y qué quedó pendiente."""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter
from dataclasses import dataclass, field

from piezas import quipux as Q

DIAS_PARADO = 90               # más de 3 meses sin documentos nuevos = parado
MIN_PARECIDO = 0.6             # asuntos con 60 % de las mismas palabras = el mismo trámite
DIAS_MISMO_TRAMITE = 400       # ... si no están a más de ~1 año uno del otro

# palabras que no dicen de qué se trata (trámite, cortesía, institución)
VACIAS = set("""
A AL ANTE BAJO CON CONTRA DE DEL DESDE EN ENTRE HACIA HASTA PARA POR SEGUN SIN SOBRE TRAS Y E O U NI QUE QUIEN CUAL
EL LA LO LOS LAS UN UNA UNOS UNAS SU SUS SE LE LES ME MI NOS ESTE ESTA ESTOS ESTAS ESE ESA ESO DICHO DICHA MISMO MISMA
NO SI YA MAS MUY TAMBIEN COMO CUANDO DONDE ES SON FUE HA HAN HAY SER ESTA ESTAN
RE RV FW FWD RESPUESTA RESPUESTAS CONTESTACION ALCANCE REMITO REMITE REMISION ENVIO ENVIA ATENCION ATENTAMENTE
SOLICITUD SOLICITA SOLICITO PEDIDO PIDE REQUERIMIENTO REQUIERE REFERENCIA REF ASUNTO MEDIANTE CONFORME ADJUNTO ADJUNTA
INFORMA INFORMACION COMUNICA COMUNICADO DISPOSICION DISPONE TRAMITE TRAMITES CORRESPONDIENTE PERTINENTE RESPECTO
MEMORANDO MEMORANDUM OFICIO CIRCULAR DOCUMENTO DOCUMENTOS ACTA NOTA QUIPUX OFICIOS MEMORANDOS
SENOR SENORA SENORES SR SRA SRES ING ARQ ABG DR DRA LCDO LCDA MSC MGS TNLGO ECON
GAD GADI GADMI MUNICIPAL MUNICIPIO IBARRA CANTON DIRECCION DIRECTOR DIRECTORA JEFE JEFA UNIDAD DEPARTAMENTO AREA
NRO NO NUM NUMERO ANO ANOS FECHA DIA DIAS MES DE2023 S N
""".split())

PIDE = re.compile(r"\b(SOLICIT|PEDIDO|PIDE|REQUER|PETICION|DENUNCIA|RECLAMO|QUEJA|CONVOCA|INVITA)")
RESPONDE = re.compile(r"^\s*(?:RE|RV)\s*:|\b(RESPUESTA|RESPONDE|CONTESTA|EN ATENCION|DA RESPUESTA|ATIENDE)")
CIERRE = re.compile(r"\b(ARCHIV|ANULAD|ELIMINAD|CANCELAD)")
_PREFIJOS = re.compile(r"^\s*(?:(?:RE|RV|FW|FWD)\s*:\s*|(?:EN\s+)?RESPUESTA\s+(?:AL?|A\s+LA)\s+|ALCANCE\s+(?:AL?)\s+)+")
_NUMERO = re.compile(r"[A-Z]+(?:-[A-Z0-9]+)*-\d{4}-\d{1,6}(?:-[A-Z]{1,3})?")


# ------------------------------------------------------------------ piezas pequeñas
def fecha(t) -> dt.date | None:
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", str(t or ""))
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(t or ""))
    if m:
        try:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def dmy(d: dt.date | None) -> str:
    return d.strftime("%d/%m/%Y") if d else "sin fecha"


def personas_de(campo) -> list[str]:
    """«Ana Pérez (IMI); Luis Mora» -> cada persona por separado (sin repetir)."""
    out = []
    for p in str(campo or "").replace(";", ",").split(","):
        p = " ".join(p.split())
        if p and len(p) > 2 and p not in out:
            out.append(p)
    return out


def quien_y_area(x: str) -> tuple[str, str]:
    """«Luis Mora, DIRECCIÓN DE OBRAS» (columna Lo tiene ahora) -> («Luis Mora», «DIRECCIÓN DE OBRAS»)."""
    partes = [p.strip() for p in str(x or "").split(",", 1)]
    return partes[0], (partes[1] if len(partes) > 1 else "")


def asunto_base(asunto: str) -> str:
    """El asunto sin «RE:», «Respuesta a ...», números de documento ni signos, para comparar."""
    a = Q.norm(asunto)
    a = _PREFIJOS.sub("", a)
    a = _NUMERO.sub(" ", a)
    return re.sub(r"[^A-Z0-9Ñ ]+", " ", a).strip()


def palabras(asunto: str, excluir: set | None = None) -> list[str]:
    ex = excluir or set()
    return [p for p in asunto_base(asunto).split()
            if len(p) >= 3 and p not in VACIAS and p not in ex and not p.isdigit()]


def _parecido(a: set, b: set, peso: dict | None = None) -> float:
    """Cuánto se parecen dos asuntos (0 a 1). Con `peso`, las palabras que salen en casi todos los documentos
    (CONVENIO, COGESTION, BARRIO...) cuentan poco y las que distinguen (el nombre del barrio) cuentan mucho: así
    «Convenio de cogestión barrio San José» y «... barrio Caranqui» NO son el mismo trámite (1.3)."""
    if len(a) < 2 or len(b) < 2:
        return 0.0
    if not peso:
        return len(a & b) / len(a | b)
    union = sum(peso.get(w, 1.0) for w in a | b)
    return sum(peso.get(w, 1.0) for w in a & b) / union if union else 0.0


def pesos(claves: list[set]) -> dict:
    """Peso de cada palabra según en cuántos asuntos sale (la rara pesa más)."""
    import math
    df = Counter(w for c in claves for w in c)
    n = len(claves)
    return {w: math.log((n + 1) / (k + 0.5)) + 0.05 for w, k in df.items()}


def corto(t: str, n: int = 110) -> str:
    t = " ".join(str(t or "").split())
    return t if len(t) <= n else t[: n - 1].rsplit(" ", 1)[0] + "…"


def _lista(cosas: list[str]) -> str:
    cosas = [c for c in cosas if c]
    if len(cosas) <= 1:
        return "".join(cosas)
    return ", ".join(cosas[:-1]) + " y " + cosas[-1]


# ------------------------------------------------------------------ trámites
@dataclass
class Tramite:
    numero: int
    docs: list[dict]                                   # de más viejo a más nuevo
    titulo: str = ""
    desde: dt.date | None = None
    hasta: dt.date | None = None
    lleva: list[tuple[str, int]] = field(default_factory=list)     # quién más firma
    lo_tiene: list[str] = field(default_factory=list)  # quién tiene ahora el último documento
    area: str = ""
    situacion: str = ""
    abierto: bool = True
    dias_quieto: int | None = None
    historia: list[str] = field(default_factory=list)
    ultimo_paso: str = ""                              # del recorrido, si se trajo

    @property
    def ids(self) -> list[str]:
        return [d.get("id") for d in self.docs if d.get("id")]


def agrupar(docs: list[dict]) -> list[list[dict]]:
    """Los documentos que van juntos (se citan o tienen casi el mismo asunto)."""
    n = len(docs)
    padre = list(range(n))

    def raiz(i):
        while padre[i] != i:
            padre[i] = padre[padre[i]]
            i = padre[i]
        return i

    def unir(i, j):
        a, b = raiz(i), raiz(j)
        if a != b:
            padre[max(a, b)] = min(a, b)

    por_numero = {Q.norm(d.get("numero")): i for i, d in enumerate(docs) if d.get("numero")}
    for i, d in enumerate(docs):                       # 1) se citan
        texto = Q.norm(f"{d.get('referencia', '')} {d.get('asunto', '')}")
        for num in _NUMERO.findall(texto):
            j = por_numero.get(num)
            if j is not None and j != i:
                unir(i, j)
        for r in re.split(r"[,;\s]+", Q.norm(d.get("referencia"))):
            j = por_numero.get(r)
            if r and j is not None and j != i:
                unir(i, j)
    claves = [set(palabras(d.get("asunto", ""))) for d in docs]
    fechas = [fecha(d.get("fecha")) for d in docs]
    peso = pesos(claves)
    # 2) casi el mismo asunto. Para no comparar todos con todos (3000 documentos = 4,5 millones de pares) solo se
    # comparan los que comparten alguna palabra que no sale en casi todos; los asuntos iguales se juntan directo.
    iguales: dict[frozenset, int] = {}
    por_palabra: dict[str, list[int]] = {}
    tope = max(60, n // 5)
    df = Counter(w for c in claves for w in c)
    for i in sorted(range(n), key=lambda x: str(fechas[x] or "")):    # por fecha: los iguales se encadenan
        c = claves[i]
        if len(c) < 2:
            continue
        k = frozenset(c)
        if k in iguales:
            j = iguales[k]
            if not (fechas[i] and fechas[j] and abs((fechas[i] - fechas[j]).days) > DIAS_MISMO_TRAMITE):
                unir(i, j)
        iguales[k] = i
        for w in c:
            if df[w] <= tope:
                por_palabra.setdefault(w, []).append(i)
    pares = set()
    for lista in por_palabra.values():
        for a in range(len(lista)):
            for b in range(a + 1, len(lista)):
                pares.add((lista[a], lista[b]))
    for i, j in sorted(pares):
        if raiz(i) == raiz(j) or _parecido(claves[i], claves[j], peso) < MIN_PARECIDO:
            continue
        if fechas[i] and fechas[j] and abs((fechas[i] - fechas[j]).days) > DIAS_MISMO_TRAMITE:
            continue
        unir(i, j)
    grupos: dict[int, list[dict]] = {}
    for i, d in enumerate(docs):
        grupos.setdefault(raiz(i), []).append(d)
    out = [sorted(g, key=lambda d: (d.get("fecha", ""), d.get("numero", ""))) for g in grupos.values()]
    # el que se movió más recientemente primero
    return sorted(out, key=lambda g: (g[-1].get("fecha", ""), len(g)), reverse=True)


def _linea_doc(d: dict) -> str:
    de = _lista(personas_de(d.get("de"))) or "alguien"
    para = _lista(personas_de(d.get("para")))
    tipo = (d.get("tipo_doc") or "documento").lower()
    s = f"{dmy(fecha(d.get('fecha')))} · {de} envió {tipo} {d.get('numero', '')}".rstrip()
    if para:
        s += f" a {para}"
    return s + f": «{corto(d.get('asunto'), 140)}»"


def _linea_paso(numero: str, p: dict) -> str:
    s = f"{dmy(fecha(p.get('fecha')))} · {numero}: {p.get('accion') or 'paso'}"
    if p.get("de") or p.get("para"):
        s += f" de {p.get('de') or '?'} a {p.get('para') or '?'}"
    if p.get("comentario"):
        s += f" («{corto(p['comentario'], 140)}»)"
    return s


def tramite(numero: int, docs: list[dict], recorridos: dict | None = None, hoy: dt.date | None = None) -> Tramite:
    hoy = hoy or dt.date.today()
    t = Tramite(numero, docs)
    fs = [f for f in (fecha(d.get("fecha")) for d in docs) if f]
    t.desde, t.hasta = (min(fs), max(fs)) if fs else (None, None)
    t.titulo = corto(_PREFIJOS.sub("", (docs[0].get("asunto") or "").strip()) or docs[0].get("numero", ""), 100)
    firma = Counter(p for d in docs for p in personas_de(d.get("de")))
    t.lleva = firma.most_common(3)
    ultimo = docs[-1]
    t.lo_tiene = [quien_y_area(x)[0] for x in (ultimo.get("lo_tienen") or [])]
    t.area = next((quien_y_area(x)[1] for x in (ultimo.get("lo_tienen") or []) if quien_y_area(x)[1]), "")

    # historia: documentos y (si se trajeron) los pasos del recorrido, por fecha
    eventos = [(d.get("fecha", ""), 0, _linea_doc(d)) for d in docs]
    pasos_ultimo = []
    for d in docs:
        for p in (recorridos or {}).get(d.get("id"), []) or []:
            if p.get("accion") == "No se pudo leer":
                continue
            f = fecha(p.get("fecha"))
            eventos.append((f.isoformat() if f else d.get("fecha", ""), 1, _linea_paso(d.get("numero", ""), p)))
            if d is ultimo:
                pasos_ultimo.append(p)
    t.historia = [e[2] for e in sorted(eventos, key=lambda e: (e[0], e[1]))]
    if pasos_ultimo:
        p = max(pasos_ultimo, key=lambda p: str(fecha(p.get("fecha")) or ""))
        t.ultimo_paso = _linea_paso(ultimo.get("numero", ""), p)
        f = fecha(p.get("fecha"))
        if f and t.hasta and f > t.hasta:
            t.hasta = f

    # situación (se dice «parece» porque solo se mira la lista, no el texto)
    t.dias_quieto = (hoy - t.hasta).days if t.hasta else None
    estado = Q.norm(ultimo.get("estado"))
    asunto = Q.norm(ultimo.get("asunto"))
    if CIERRE.search(estado):
        t.abierto = False
        t.situacion = f"Cerrado: el último documento está «{ultimo.get('estado')}»."
    elif RESPONDE.search(asunto):
        t.situacion = "Lo último parece una respuesta: revise si con eso se cerró."
    elif PIDE.search(asunto):
        t.situacion = ("Parece un pedido que todavía no tiene respuesta en Quipux." if len(docs) == 1 else
                       "Lo último parece un pedido: falta ver si lo respondieron.")
    else:
        t.situacion = "En curso."
    if t.abierto and t.dias_quieto is not None and t.dias_quieto > DIAS_PARADO:
        t.situacion += f" Lleva {t.dias_quieto} días sin movimiento."
    return t


def tramites(docs: list[dict], recorridos: dict | None = None, hoy: dt.date | None = None) -> list[Tramite]:
    return [tramite(i, g, recorridos, hoy) for i, g in enumerate(agrupar(list(docs)), 1)]


# ------------------------------------------------------------------ de qué se habla
def temas(docs: list[dict], buscado: str = "", n: int = 8) -> list[tuple[str, int]]:
    """Las frases (de hasta 4 palabras) y palabras que más se repiten en los asuntos, sin las que se buscaron.
    Cuenta cada documento una sola vez; una palabra suelta sale solo si se repite bastante más que la frase que la
    contiene."""
    ex = set(palabras(buscado)) | set(Q.norm(buscado).split())
    cuenta: Counter = Counter()
    for d in docs:
        ps = palabras(d.get("asunto", ""), ex)
        vistos = set()
        for largo in range(1, 5):
            for i in range(len(ps) - largo + 1):
                vistos.add(tuple(ps[i:i + largo]))
        cuenta.update(vistos)

    def dentro(chico: tuple, grande: tuple) -> bool:
        return len(chico) < len(grande) and any(grande[i:i + len(chico)] == chico
                                                for i in range(len(grande) - len(chico) + 1))
    elegidas: list[tuple[tuple, int]] = []
    for largo in range(4, 0, -1):
        for frase, c in sorted(((f, c) for f, c in cuenta.items() if len(f) == largo and c >= 2),
                               key=lambda x: -x[1]):
            if any(dentro(frase, g) and gc >= c * 0.8 for g, gc in elegidas):
                continue
            elegidas.append((frase, c))
    elegidas.sort(key=lambda x: (-x[1], -len(x[0])))
    return [(" ".join(f).lower(), c) for f, c in elegidas[:n]]


# ------------------------------------------------------------------ el resumen
def resumen(docs: list[dict], recorridos: dict | None = None, buscado: str = "",
            hoy: dt.date | None = None) -> dict:
    """{'parrafos': [...], 'tramites': [Tramite], 'pendientes': [Tramite]} listo para mostrar o guardar."""
    hoy = hoy or dt.date.today()
    docs = list(docs)
    if not docs:
        return {"parrafos": ["No hay documentos para resumir."], "tramites": [], "pendientes": []}
    ts = tramites(docs, recorridos, hoy)
    fs = [f for f in (fecha(d.get("fecha")) for d in docs) if f]
    sobre = f" sobre «{buscado.strip()}»" if buscado.strip() else ""
    p = []
    p.append(f"Hay {len(docs)} documento(s){sobre}, del {dmy(min(fs) if fs else None)} al "
             f"{dmy(max(fs) if fs else None)}, en {len(ts)} trámite(s) (documentos que se responden entre sí o "
             "tratan lo mismo).")

    tm = temas(docs, buscado)
    if tm:
        p.append("De qué se habla: " + _lista([f"{t} ({c})" for t, c in tm]) + ".")

    firma = Counter(x for d in docs for x in personas_de(d.get("de")))
    recibe = Counter(x for d in docs for x in personas_de(d.get("para")))
    if firma:
        top = firma.most_common(3)
        s = f"Quién lleva el tema: quien más firma es {top[0][0]} ({top[0][1]} documento(s))"
        if len(top) > 1:
            s += ", luego " + _lista([f"{n} ({c})" for n, c in top[1:]])
        s += "."
        if recibe:
            r = recibe.most_common(2)
            s += " A quien más le llegan: " + _lista([f"{n} ({c})" for n, c in r]) + "."
        p.append(s)

    orden = sorted(ts, key=lambda t: (str(t.desde or ""), t.numero))
    if len(orden) > 1:
        def cual(t):
            extra = [t.lleva[0][0]] if t.lleva else []
            extra += [] if t.abierto else ["cerrado"]
            return f"{dmy(t.desde)} «{corto(t.titulo, 70)}»" + (f" ({', '.join(extra)})" if extra else "")
        s = f"La historia en corto: empezó el {cual(orden[0])}. Después: " + \
            "; ".join(cual(t) for t in orden[1:6]) + "."
        if len(orden) > 6:
            s += f" Y {len(orden) - 6} trámite(s) más."
        p.append(s)

    abiertos = [t for t in ts if t.abierto]
    tienen = Counter(x for t in abiertos for x in t.lo_tiene)
    areas = Counter(t.area for t in abiertos if t.area)
    if tienen:
        s = "Quién tiene ahora el último documento de los trámites abiertos: " + _lista(
            [f"{n} ({c})" for n, c in tienen.most_common(3)]) + "."
        if areas:
            s += " Sobre todo en " + _lista([f"{a} ({c})" for a, c in areas.most_common(2)]) + "."
        p.append(s)

    ult = max(docs, key=lambda d: (d.get("fecha", ""), d.get("numero", "")))
    quien = [quien_y_area(x)[0] for x in (ult.get("lo_tienen") or [])]
    p.append(f"Lo último que pasó: el {dmy(fecha(ult.get('fecha')))} " + _linea_doc(ult).split(" · ", 1)[-1] + "."
             + (f" Ahora lo tiene {_lista(quien)}." if quien else ""))

    pendientes = [t for t in ts if t.abierto and ("pedido" in t.situacion or
                                                  (t.dias_quieto or 0) > DIAS_PARADO)]
    cerrados = len(ts) - len(abiertos)
    s = f"Trámites: {len(abiertos)} abierto(s) y {cerrados} cerrado(s) (archivados)."
    if pendientes:
        s += " Para revisar: " + "; ".join(
            f"n.º {t.numero} «{corto(t.titulo, 60)}»"
            + (f" (lo tiene {_lista(t.lo_tiene)})" if t.lo_tiene else "") for t in pendientes[:4])
        s += "." + (f" Y {len(pendientes) - 4} más." if len(pendientes) > 4 else "")
    p.append(s)
    return {"parrafos": p, "tramites": ts, "pendientes": pendientes}


AVISO = ("Este resumen se arma solo con la lista de Quipux (asunto, quién firma, a quién va, quién lo tiene y el "
         "recorrido si lo trajo). No lee lo que dicen los documentos: lo de «parece» es una pista, confírmelo "
         "abriendo el documento.")


def como_texto(r: dict, con_historia: bool = True) -> str:
    t = ["RESUMEN", ""] + r["parrafos"] + ["", AVISO]
    for tr in r["tramites"]:
        t += ["", f"TRÁMITE {tr.numero}: {tr.titulo}",
              f"  {dmy(tr.desde)} a {dmy(tr.hasta)} · {len(tr.docs)} documento(s) · {tr.situacion}"]
        if tr.lleva:
            t.append("  Lo lleva: " + _lista([f"{n} ({c})" for n, c in tr.lleva]))
        if tr.lo_tiene:
            t.append(f"  Lo tiene ahora: {_lista(tr.lo_tiene)}" + (f" ({tr.area})" if tr.area else ""))
        if con_historia:
            t += ["  Historia:"] + [f"   - {h}" for h in tr.historia]
    return "\n".join(t)


def _e(t) -> str:
    return str(t or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def como_html(r: dict, max_tramites: int = 60) -> str:
    """Para la pestaña «Resumen e historia». Enlaces: tramite:N (ver sus documentos), recorrido:N (traer su
    recorrido)."""
    h = ["<h3>Resumen</h3>"] + [f"<p>{_e(x)}</p>" for x in r["parrafos"]]
    h.append(f"<p style='color:#666'><i>{_e(AVISO)}</i></p>")
    if r["tramites"]:
        h.append("<h3>Trámites (el que se movió último, primero)</h3>")
    for tr in r["tramites"][:max_tramites]:
        color = "#2e7d32" if not tr.abierto else ("#c62828" if tr in r.get("pendientes", []) else "#1f4e78")
        h.append(f"<p><b style='color:{color}'>{tr.numero}. {_e(tr.titulo)}</b><br>"
                 f"{dmy(tr.desde)} a {dmy(tr.hasta)} · {len(tr.docs)} documento(s) · {_e(tr.situacion)}<br>")
        if tr.lleva:
            h.append("Lo lleva: " + _e(_lista([f"{n} ({c})" for n, c in tr.lleva])) + "<br>")
        if tr.lo_tiene:
            h.append(f"Lo tiene ahora: <b>{_e(_lista(tr.lo_tiene))}</b>" + (f" ({_e(tr.area)})" if tr.area else "")
                     + "<br>")
        if tr.ultimo_paso:
            h.append(f"Último paso del recorrido: {_e(tr.ultimo_paso)}<br>")
        h.append(f"<a href='tramite:{tr.numero}'>Ver sus documentos</a> · "
                 f"<a href='recorrido:{tr.numero}'>Traer quién lo tuvo (recorrido)</a></p>")
        h.append("<ul>" + "".join(f"<li>{_e(x)}</li>" for x in tr.historia[-40:]) + "</ul>")
        if len(tr.historia) > 40:
            h.append(f"<p>(y {len(tr.historia) - 40} pasos más antiguos: véalos en el Excel)</p>")
    if len(r["tramites"]) > max_tramites:
        h.append(f"<p>Y {len(r['tramites']) - max_tramites} trámites más: filtre la lista o guarde el Excel.</p>")
    return "".join(h)
