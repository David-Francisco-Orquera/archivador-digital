"""Convenio "en curso": el expediente llega por partes (primero el de Financiero, después el de
Participación, Obras Públicas, el GAD Parroquial...). Este modulo recuerda donde se quedo.

En la carpeta del paquete (<carpeta>_PAQUETE_CIERRE) guarda:
  SEGUIMIENTO.json -> convenio, expedientes agregados (fecha, origen, PDF, paginas, documentos
                      nuevos) y el estado del checklist despues de cada uno
  _lecturas/       -> el texto ya leido de cada PDF: no se vuelve a hacer OCR y el PDF original
                      puede haberse devuelto o estar en otra USB

Al agregar un expediente:
  - se leen SOLO los PDF nuevos (los que ya estaban se reconocen por su contenido y se saltan),
  - se rearma el paquete completo (todo junto, con los mismos D01, D02... de antes),
  - y se escribe NOVEDADES_<n>_<origen>.md: solo lo nuevo (documentos nuevos, copias de lo que ya
    se tenia, cambios del checklist y datos nuevos para el Excel maestro). Eso es lo que se manda
    a Claude en la misma conversacion: no se repite lo que ya se le mando.
"""
from __future__ import annotations

import datetime as _dt
import hashlib
import json
import re
from pathlib import Path
from typing import Callable

from salida.paquete_cierre import (COPIA, SUFIJO_CARPETA, armarPaquete, bloqueDocumento, cargarReglas,
                                   fechaCorta, textoMonto, _lineaIndice)

ARCHIVO = "SEGUIMIENTO.json"
LECTURAS = "_lecturas"
PREFIJO_NOVEDADES = "NOVEDADES"
ORIGENES = ["Dirección Financiera", "Participación Ciudadana", "Obras Públicas", "Procuraduría / Jurídico",
            "Secretaría General", "GAD Parroquial", "GPI (Prefectura)", "Otro"]


# ---------------------------------------------------------------------- archivo de seguimiento
def cargar(carpeta: str | Path | None) -> dict | None:
    if not carpeta:
        return None
    try:
        return json.loads((Path(carpeta) / ARCHIVO).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def guardar(carpeta: Path, estado: dict) -> None:
    tmp = carpeta / (ARCHIVO + ".tmp")
    tmp.write_text(json.dumps(estado, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(carpeta / ARCHIVO)


def huella(pdf: Path) -> str:
    h = hashlib.sha1()
    with open(pdf, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


def carpetaPorDefecto(pdfs: list[Path], entradas: list) -> Path:
    base = pdfs[0].parent if len({p.parent for p in pdfs}) == 1 else Path(entradas[0])
    base = base if base.is_dir() else base.parent
    return base.parent / (base.name + SUFIJO_CARPETA)


def resumen(estado: dict | None) -> str:
    """Una linea para la pantalla: que expedientes tiene y como va el checklist."""
    if not estado or not estado.get("expedientes"):
        return ""
    exps = estado["expedientes"]
    partes = [f"{e['n']}) {e['origen']} ({fechaCorta(e['fecha'][:10])}, {e['paginas']} págs.)" for e in exps]
    chk = list(estado.get("checklist", {}).values())
    txt = f"Convenio {estado.get('convenio') or '(sin número)'}: {len(exps)} expediente(s): " + "; ".join(partes) + "."
    if chk:
        txt += (f" Checklist: {chk.count('Está')} están, {chk.count('Solo citado')} solo citados, "
                f"{chk.count('No hallado')} sin hallar.")
    return txt


def _nombreSeguro(texto: str) -> str:
    t = re.sub(r'[\\/:*?"<>|]', "-", texto or "")
    return re.sub(r"\s+", "_", t.strip())[:40] or "expediente"


# ---------------------------------------------------------------------- agregar un expediente
def agregarExpediente(entradas: list[str | Path], origen: str, config: dict, convenio: str = "",
                      carpeta: str | Path | None = None, cache_ruta: str | Path | None = None,
                      avance: Callable[[str], None] | None = None,
                      cancelado: Callable[[], bool] | None = None, reglas: dict | None = None,
                      hoy: _dt.datetime | None = None, progreso=None, saltar=None) -> dict:
    """Agrega los PDF de `entradas` al convenio cuya carpeta de paquete es `carpeta` (o la que le
    toca a esos PDF). Devuelve lo mismo que armarPaquete mas: expediente, novedades, nuevos,
    ya_estaban, cambios (checklist) y estado."""
    from salida.lote import listarPdfs

    avance = avance or (lambda t: None)
    reglas = reglas or cargarReglas()
    hoy = hoy or _dt.datetime.now()
    pdfs = [p for p in listarPdfs(entradas or []) if SUFIJO_CARPETA not in str(p.parent)]
    if carpeta is None:
        if not pdfs:
            raise ValueError("No se encontraron archivos PDF en lo elegido.")
        carpeta = carpetaPorDefecto(pdfs, entradas)
    carpeta = Path(carpeta)
    estado = cargar(carpeta) or {"convenio": "", "creado": hoy.isoformat(timespec="seconds"),
                                 "expedientes": [], "checklist": {}}

    # lo ya leido, en el orden en que se agrego (asi los D01, D02... no cambian)
    previas, conocidos = [], {}
    for e in estado["expedientes"]:
        for p in e["pdfs"]:
            conocidos[p["huella"]] = p["nombre"]
            try:
                leidas = json.loads((carpeta / LECTURAS / p["lectura"]).read_text(encoding="utf-8"))
            except (OSError, ValueError):
                raise ValueError(f"Falta lo leído de «{p['nombre']}» en {carpeta / LECTURAS}. "
                                 "No borre esa carpeta: es la memoria del convenio.")
            previas.append((p["nombre"], [tuple(x) for x in leidas]))

    nuevos_pdf, ya_estaban, vistos = [], [], set()
    for p in pdfs:
        avance(f"Revisando {p.name}…")
        h = huella(p)
        if h in conocidos or h in vistos:
            ya_estaban.append(f"{p.name} (ya estaba como «{conocidos.get(h, p.name)}»)")
            continue
        vistos.add(h)
        nuevos_pdf.append((p, h))
    if not nuevos_pdf and not previas:
        raise ValueError("No se encontraron archivos PDF en lo elegido.")

    r = armarPaquete([p for p, _ in nuevos_pdf], config, convenio=convenio or estado.get("convenio", ""),
                     destino=carpeta, cache_ruta=cache_ruta, avance=avance, cancelado=cancelado,
                     reglas=reglas, previas=previas, progreso=progreso, saltar=saltar)
    # un PDF saltado no queda en la memoria del convenio: la proxima vez se vuelve a ofrecer
    omitidos = set(r.get("omitidos") or [])
    nuevos_pdf = [(p, h) for p, h in nuevos_pdf if p not in omitidos]
    r["ya_estaban"] = ya_estaban
    r["expediente"] = len(estado["expedientes"])
    r["novedades"] = None
    r["nuevos"] = 0
    r["cambios"] = []
    if not nuevos_pdf:          # nada nuevo: solo se rearmo el paquete con lo que ya se tenia
        r["estado"] = estado
        return r

    # guardar lo leido de los PDF nuevos
    (carpeta / LECTURAS).mkdir(exist_ok=True)
    n_exp = len(estado["expedientes"]) + 1
    nombres_nuevos = [nombre for nombre, _ in r["lecturas"][len(previas):]]
    entrada_pdfs = []
    for (pdf, h), (nombre, leidas) in zip(nuevos_pdf, r["lecturas"][len(previas):]):
        archivo = f"{n_exp:02d}_{h[:10]}.json"
        (carpeta / LECTURAS / archivo).write_text(json.dumps(leidas, ensure_ascii=False), encoding="utf-8")
        entrada_pdfs.append({"nombre": nombre, "origen_ruta": str(pdf), "huella": h,
                             "paginas": len(leidas), "lectura": archivo})

    docs_nuevos = [d for d in r["docs"] if d.pdf in set(nombres_nuevos)]
    antes = estado.get("checklist", {})
    ahora = {c["id"]: c["estado"] for c in r["checklist"]}
    cambios = [c for c in r["checklist"] if antes and antes.get(c["id"]) != c["estado"]]
    r["cambios"] = [(c["id"], c["nombre"], antes.get(c["id"], "-"), c["estado"]) for c in cambios]
    r["nuevos"] = sum(d.detalle != COPIA for d in docs_nuevos)

    if estado["expedientes"]:
        r["novedades"] = escribirNovedades(carpeta, r, n_exp, origen, docs_nuevos, cambios, antes,
                                           reglas, hoy)
    estado["convenio"] = r["convenio"] or estado.get("convenio", "")
    estado["expedientes"].append({
        "n": n_exp, "fecha": hoy.isoformat(timespec="seconds"), "origen": origen or "Sin indicar",
        "pdfs": entrada_pdfs, "paginas": sum(p["paginas"] for p in entrada_pdfs),
        "documentos": [d.id for d in docs_nuevos],
        "novedades": r["novedades"].name if r["novedades"] else None})
    estado["checklist"] = ahora
    guardar(carpeta, estado)
    r["expediente"] = n_exp
    r["estado"] = estado
    return r


# ---------------------------------------------------------------------- novedades
def escribirNovedades(carpeta: Path, r: dict, n_exp: int, origen: str, docs_nuevos: list,
                      cambios: list[dict], antes: dict, reglas: dict, hoy: _dt.datetime) -> Path:
    from salida.maestro_cierre import _alias, extraerFicha, extraerProcesos

    datos = r["datos"]
    alias = {n: f"P{i}" for i, n in enumerate(datos["pdfs"], start=1)}
    nuevos_nombres = sorted({d.pdf for d in docs_nuevos}, key=datos["pdfs"].index)
    vivos = [d for d in docs_nuevos if d.detalle != COPIA]
    copias = [d for d in docs_nuevos if d.detalle == COPIA]
    paginas = sum(len(lt) for nombre, lt in r["lecturas"] if nombre in nuevos_nombres)
    l = [f"# Novedades – convenio {r['convenio'] or '(sin número)'} – expediente {n_exp}: {origen}",
         f"Generado por el Archivador el {hoy:%d/%m/%Y %H:%M}. Ya te mandé antes el paquete de este convenio: "
         f"esto trae SOLO lo nuevo de este expediente ({len(nuevos_nombres)} PDF, {paginas} páginas, "
         f"{len(vivos)} documentos nuevos, {len(copias)} que ya teníamos). Agrégalo a lo que ya tenemos "
         "(Excel maestro e informe) sin rehacer lo anterior. Los documentos siguen la numeración del "
         "paquete (D01…); los anteriores ya los conoces.",
         "Archivos nuevos: " + "; ".join(f"{alias[n]} = {n}" for n in nuevos_nombres) + ".",
         "Cada página va marcada [P1 p.N] = archivo, página: úsala como fuente. OCR: puede tener errores.", ""]
    if cambios:
        l.append("## Cambios en el checklist A01-A13")
        l += [f"{c['id']} {c['nombre']}: {antes.get(c['id'], '-')} → {c['estado']}"
              + (f" – {c['corto']}" if c["corto"] else "") for c in cambios]
    else:
        l.append("## Checklist A01-A13: sin cambios")
    faltan = [c for c in r["checklist"] if c["estado"] != "Está"]
    if faltan:
        l.append("Siguen sin estar: " + ", ".join(f"{c['id']} ({c['estado'].lower()})" for c in faltan) + ".")
    l.append("")

    # lo que el Excel maestro ganaria con este expediente
    alias_m = _alias(datos["pdfs"])
    ids_nuevos = {d.id for d in docs_nuevos}
    viejos = [d for d in r["docs"] if d.id not in ids_nuevos]
    f_antes, f_ahora = extraerFicha(viejos, r["convenio"], alias_m), extraerFicha(r["docs"], r["convenio"], alias_m)
    etiquetas = {"fecha": "Fecha de suscripción", "beneficiario": "Beneficiario", "objeto": "Objeto",
                 "plazo": "Plazo", "monto": "Monto del convenio", "administrador": "Administrador del convenio",
                 "certificacion": "Certificación presupuestaria", "mod1": "Modificatorio 1",
                 "mod2": "Modificatorio 2", "memorando": "Memorando de transferencia"}
    para_maestro = []
    for k, v in f_ahora.items():
        if k == "transferencias" or not v:
            continue
        if f_antes.get(k) is None or f_antes[k][0] != v[0]:
            valor = v[0].strftime("%d/%m/%Y") if isinstance(v[0], _dt.date) else (
                textoMonto(v[0]) if isinstance(v[0], (int, float)) else str(v[0])[:160])
            para_maestro.append(f"FICHA – {etiquetas.get(k, k)}: {valor} ({v[1]})")
    viejas_t = {(round(t[0], 2), t[1]) for t in f_antes.get("transferencias", [])}
    for t in f_ahora.get("transferencias", []):
        if (round(t[0], 2), t[1]) not in viejas_t:
            para_maestro.append(f"FICHA – Transferencia: {textoMonto(t[0])} el {t[1]:%d/%m/%Y} ({t[2]})"
                                if t[1] else f"FICHA – Transferencia: {textoMonto(t[0])} ({t[2]})")
    p_antes = {p["codigo"] for p in extraerProcesos(viejos, r["convenio"], alias_m)}
    for p in extraerProcesos(r["docs"], r["convenio"], alias_m):
        if p["codigo"] not in p_antes:
            para_maestro.append(f"PROCESOS_OBRAS – {p['codigo']}" + (f", contrato {p['contrato']}" if p.get("contrato") else "")
                                + (f": {p['objeto'][:120]}" if p.get("objeto") else ""))
    if para_maestro:
        l.append("## Datos nuevos para el Excel maestro (automático, verificar)")
        l += para_maestro
        l.append("")

    if vivos:
        l.append("## Índice de lo nuevo (id | archivo | págs | tipo | número | fecha | montos USD | nota)")
        l += [_lineaIndice(d, alias) for d in docs_nuevos]
        fechas = sorted((d for d in vivos if d.fecha), key=lambda d: (d.fecha, d.id))
        if fechas:
            l += ["", "## Para la línea de tiempo"]
            l += [f"{fechaCorta(d.fecha)} {d.id} {d.titulo()}" for d in fechas]
        l.append("")
    if copias:
        l.append("Ya los teníamos (no se repite el texto): " + "; ".join(
            f"{d.id} = {d.copia_de} ({d.tipo})" for d in copias) + ".")
        l.append("")
    dudosa = float(reglas["confianza_ocr_dudosa"])
    for d in vivos:
        l.append(bloqueDocumento(d, alias, datos["membretes"], dudosa))
    if not vivos:
        l.append("No hay documentos nuevos: todo lo de este expediente ya estaba en el convenio.")

    ruta = carpeta / f"{PREFIJO_NOVEDADES}_{n_exp:02d}_{_nombreSeguro(origen)}.md"
    ruta.write_text("\n".join(l), encoding="utf-8")
    return ruta
