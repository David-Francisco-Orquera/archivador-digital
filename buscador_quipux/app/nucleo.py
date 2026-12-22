"""Lo propio del Buscador de Quipux, SIN ventana (así se prueba con pytest).

David 21/12/2026: «quiero buscar algo de un tema específico: a una amiga le preguntan por un proyecto y le quieren
hacer firmar papeles que nada que ver; encontrar información que diga quién es el responsable y ayudarle».
La búsqueda en Quipux es la pieza `piezas.quipux` (la misma Búsqueda Avanzada de MatrizPP). Aquí: guardar cada
búsqueda, filtrar lo encontrado, quién aparece más (posibles responsables), recorridos y el Excel.
El resumen y la historia por trámite (1.2) están en `historia.py`."""
from __future__ import annotations

import datetime as dt
import json
from collections import Counter
from pathlib import Path

from piezas import excel, rutas
from piezas import quipux as Q

from . import historia


# ------------------------------------------------------------------ búsquedas guardadas
def carpeta_busquedas() -> Path:
    d = rutas.carpeta_trabajo() / "busquedas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def guardar_busqueda(consulta: Q.Consulta, docs: list[dict], problemas: list[str], url: str,
                     recorridos: dict | None = None, ruta: Path | None = None) -> Path:
    ruta = Path(ruta) if ruta else carpeta_busquedas() / (
        f"{dt.datetime.now():%Y-%m-%d %H%M} - {rutas.nombre_archivo_seguro(consulta.nombre(), 60)}.json")
    ruta.write_text(json.dumps({"guardado": dt.datetime.now().isoformat(timespec="minutes"), "url": url,
                                "consulta": consulta.__dict__, "documentos": docs, "problemas": problemas,
                                "recorridos": recorridos or {}}, ensure_ascii=False, indent=1), encoding="utf-8")
    return ruta


def leer_busqueda(ruta: Path) -> dict:
    d = json.loads(Path(ruta).read_text(encoding="utf-8"))
    d["consulta"] = Q.Consulta(**{k: v for k, v in (d.get("consulta") or {}).items()
                                  if k in Q.Consulta.__dataclass_fields__})
    d.setdefault("recorridos", {})
    d["ruta"] = str(ruta)
    return d


def busquedas_anteriores() -> list[Path]:
    return sorted(carpeta_busquedas().glob("*.json"), reverse=True)


# ------------------------------------------------------------------ mirar lo encontrado
def _todo(d: dict) -> str:
    return Q.norm(" ".join([d.get("numero", ""), d.get("asunto", ""), d.get("de", ""), d.get("para", ""),
                            d.get("referencia", ""), d.get("tipo_doc", ""), " ".join(d.get("lo_tienen") or [])]))


def filtrar(docs: list[dict], texto: str) -> list[dict]:
    """Solo los que tienen TODAS las palabras (sin importar tildes ni mayúsculas)."""
    palabras = Q.norm(texto).split()
    if not palabras:
        return list(docs)
    return [d for d in docs if all(p in _todo(d) for p in palabras)]


def _personas_de(campo: str) -> list[str]:
    """«Ana Pérez (IMI); Luis Mora (OC)» -> cada persona por separado."""
    out = []
    for p in str(campo or "").replace(";", ",").split(","):
        p = " ".join(p.split())
        if p and len(p) > 2:
            out.append(p)
    return out


def personas(docs: list[dict], recorridos: dict | None = None) -> list[dict]:
    """Quién aparece más en lo encontrado: quién los firma (De), a quién van (Para), quién los tiene ahora y quién
    los movió (recorrido). Los primeros suelen ser los responsables del tema."""
    de, para, tiene, movio = Counter(), Counter(), Counter(), Counter()
    for d in docs:
        for p in set(_personas_de(d.get("de"))):
            de[p] += 1
        for p in set(_personas_de(d.get("para"))):
            para[p] += 1
        for x in d.get("lo_tienen") or []:
            tiene[x.split(",")[0].strip()] += 1
        for paso in (recorridos or {}).get(d.get("id"), []) or []:
            for k in ("de", "para"):
                if paso.get(k):
                    movio[paso[k].strip()] += 1
    nombres = set(de) | set(para) | set(tiene) | set(movio)
    filas = [{"persona": n, "firma": de[n], "recibe": para[n], "lo_tiene": tiene[n], "recorrido": movio[n],
              "total": de[n] + para[n] + tiene[n] + movio[n]} for n in nombres]
    return sorted(filas, key=lambda f: (-f["firma"] * 2 - f["total"], f["persona"]))


# ------------------------------------------------------------------ trabajos en segundo plano
def conectar(t, con) -> Q.Conexion:
    """Espera a que la persona entre a Quipux en la ventana del navegador. `con` es la Conexion o una función que
    la da (así el navegador se abre en segundo plano)."""
    if callable(con):
        con = con()
    def aviso(texto):
        if t is not None:
            t.avisar(0, 1, texto)
    con.esperar_entrada(aviso, parado=lambda: bool(t is not None and t.parar))
    return con


def buscar(t, con, consulta: Q.Consulta, al_avanzar=None) -> dict:
    """Entra (si hace falta) y busca en todas las páginas, año por año. Guarda la búsqueda aunque se detenga."""
    con = conectar(t, con)
    con.sesion.parado = lambda: bool(t is not None and t.parar)
    docs, problemas = [], []

    def avance(d, p):
        docs[:], problemas[:] = d, p
        if al_avanzar is not None:
            al_avanzar(d, p)
    try:
        docs, problemas = Q.buscar(con.sesion, con.ruta, con.campos, consulta,
                                   aviso=lambda i, n, x: t is not None and t.avisar(i, n, x), al_avanzar=avance)
    except Q.QuipuxError as e:
        if not docs:
            raise
        problemas.append(f"Se cortó: {e}")
    ruta = guardar_busqueda(consulta, docs, problemas, con.url)
    return {"consulta": consulta, "documentos": docs, "problemas": problemas, "ruta": str(ruta), "recorridos": {},
            "url": con.url}


def traer_recorridos(t, con, docs: list[dict], ya: dict | None = None) -> dict:
    """El recorrido de cada documento elegido (quién se lo pasó a quién). Lo marca como «leído» en Quipux."""
    con = conectar(t, con)
    out = dict(ya or {})
    for i, d in enumerate(docs, 1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i - 1, len(docs), f"Recorrido de {d.get('numero')}")
        try:
            out[d["id"]] = Q.recorrido(con.sesion, d)
        except Q.QuipuxError:
            raise
        except Exception as e:  # noqa: BLE001
            out[d["id"]] = [{"accion": "No se pudo leer", "comentario": str(e)}]
    return out


# ------------------------------------------------------------------ Excel
def guardar_excel(consulta: Q.Consulta, docs: list[dict], recorridos: dict, ruta, url: str = Q.URL) -> Path:
    cols = [("Fecha", 12), ("Número", 30), ("Tipo", 14), ("Asunto", 70), ("De (firma)", 34), ("Para", 34),
            ("Lo tiene ahora", 40), ("Estado", 14), ("Referencia", 24), ("Enlace (lo marca leído)", 30)]
    filas, amarillas = [], set()
    for i, d in enumerate(docs):
        filas.append([d.get("fecha", ""), d.get("numero", ""), d.get("tipo_doc", ""), d.get("asunto", ""),
                      d.get("de", ""), d.get("para", ""), "; ".join(d.get("lo_tienen") or []), d.get("estado", ""),
                      d.get("referencia", ""), Q.link(d, url)])
        if not d.get("fecha"):
            amarillas.add((i, 0))
    gente = personas(docs, recorridos)
    hp = excel.Hoja("PERSONAS", [("Persona", 45), ("Firma (De)", 11), ("Recibe (Para)", 13),
                                 ("Lo tiene ahora", 14), ("En recorridos", 13), ("Total", 9)],
                    [[g["persona"], g["firma"], g["recibe"], g["lo_tiene"], g["recorrido"], g["total"]]
                     for g in gente])
    rec = []
    num = {d.get("id"): d.get("numero", "") for d in docs}
    for idd, pasos in (recorridos or {}).items():
        for p in pasos or []:
            rec.append([num.get(idd, idd), p.get("fecha", ""), p.get("accion", ""), p.get("de", ""),
                        p.get("para", ""), p.get("comentario", "")])
    hr = excel.Hoja("RECORRIDOS", [("Número", 30), ("Fecha", 20), ("Acción", 18), ("De", 34), ("Para", 34),
                                   ("Comentario", 70)], rec)
    hb = excel.Hoja("BUSQUEDA", [("Dato", 20), ("Valor", 60)],
                    [["Texto", consulta.texto], ["Número", consulta.numero], ["De", consulta.remitente],
                     ["Para", consulta.destinatario], ["Desde", consulta.desde], ["Hasta", consulta.hasta],
                     ["Quipux", url], ["Documentos", len(docs)],
                     ["Hecho", dt.datetime.now().strftime("%d/%m/%Y %H:%M")]])
    r = historia.resumen(docs, recorridos, consulta.texto)
    hres = excel.Hoja("RESUMEN", [("Resumen e historia (armado con la lista de Quipux, sin leer los documentos)", 140)],
                      [[x] for x in r["parrafos"]] + [[""], [historia.AVISO]])
    ht = excel.Hoja("TRAMITES", [("N.º", 6), ("Trámite (asunto del primero)", 60), ("Desde", 12), ("Hasta", 12),
                                 ("Documentos", 11), ("Situación", 50), ("Lo tiene ahora", 34), ("Lo lleva (firma)", 40),
                                 ("Historia", 110), ("Números", 40)],
                    [[t.numero, t.titulo, historia.dmy(t.desde), historia.dmy(t.hasta), len(t.docs), t.situacion,
                      ", ".join(t.lo_tiene) + (f" ({t.area})" if t.area else ""),
                      ", ".join(f"{n} ({c})" for n, c in t.lleva), "\n".join(t.historia)[:32000],
                      ", ".join(d.get("numero", "") for d in t.docs)] for t in r["tramites"]],
                    amarillas={(i, 5) for i, t in enumerate(r["tramites"]) if t in r["pendientes"]})
    return excel.guardar([hres, ht, excel.Hoja("DOCUMENTOS", cols, filas, amarillas=amarillas), hp, hr, hb], ruta)
