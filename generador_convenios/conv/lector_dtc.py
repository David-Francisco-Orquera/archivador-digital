"""Lee el DTC (Documento Técnico para elaboración de Convenios) en .docx.

Devuelve un diccionario con todo lo que pasa al convenio. Nunca adivina: lo que no encuentra
queda vacío y se agrega un aviso para la persona que revisa.
"""
from __future__ import annotations

import re
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from .letras import a_decimal
from .texto import clave, espacios

SECCIONES = {"ANTECEDENTES": "antecedentes", "OBJETO": "objeto", "COMPROMISO DE LAS PARTES": "compromisos",
             "PLAZO": "plazo", "BENEFICIOS INSTITUCIONALES": "beneficios", "ADMINISTRADOR DE CONVENIO": "administrador"}
VML = "{urn:schemas-microsoft-com:vml}imagedata"
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


def _imagenes(el, documento) -> list[dict]:
    salida = []
    rids = [b.get(R_EMBED) for b in el.iter(qn("a:blip"))] + [v.get(R_ID) for v in el.iter(VML)]
    for rid in rids:
        if not rid:
            continue
        try:
            parte = documento.part.related_parts[rid]
        except KeyError:
            continue
        salida.append({"nombre": Path(str(parte.partname)).name, "tipo": parte.content_type, "datos": parte.blob})
    return salida


def recorrer(documento) -> list[dict]:
    """Cuerpo del documento en orden: párrafos (con texto o imagen) y tablas."""
    bloques = []
    for el in documento.element.body.iterchildren():
        etiqueta = el.tag.split("}")[1]
        if etiqueta == "p":
            p = Paragraph(el, documento)
            imgs = _imagenes(el, documento)
            texto = espacios(p.text)
            if texto or imgs:
                bloques.append({"tipo": "p", "texto": texto, "imagenes": imgs, "el": el,
                                "lista": el.find(".//" + qn("w:numPr")) is not None, "estilo": p.style.name})
        elif etiqueta == "tbl":
            t = Table(el, documento)
            filas = []
            for fila in t.rows:
                celdas, vistas = [], set()
                for c in fila.cells:  # celdas combinadas se repiten: se dejan vacías
                    celdas.append("" if id(c._tc) in vistas else espacios(c.text))
                    vistas.add(id(c._tc))
                filas.append(celdas)
            n_tabla = sum(1 for x in bloques if x["tipo"] == "tabla")
            bloques.append({"tipo": "tabla", "filas": filas, "el": el, "imagenes": _imagenes(el, documento),
                            "n_tabla": n_tabla})
    return bloques


def _seccion(texto: str) -> str | None:
    c = re.sub(r"^\d+\s*", "", clave(texto))
    return SECCIONES.get(c)


def _monto(texto: str) -> str | None:
    m = re.search(r"\((?:USD|\$)\s*([\d.]+,\d{2})\)", texto)
    return m.group(1) if m else None


def _letras(texto: str) -> str | None:
    m = re.search(r"(?:ascienden a|aporte de)\s+(.+?)\s*\((?:USD|\$)", texto)
    return espacios(m.group(1)) if m else None


def leer_presupuesto(filas: list[list[str]]) -> dict:
    rubros, titulo, subtotal = [], "", None
    for f in filas:
        f = [x for x in f]
        primero = clave(f[0]) if f else ""
        if primero in ("PRESUPUESTO", "ITEM"):
            continue
        if primero.startswith("SUBTOTAL"):
            subtotal = next((x for x in reversed(f) if re.search(r"\d", x)), None)
            continue
        if re.fullmatch(r"\d+", f[0]) and len(f) > 1 and not any(re.search(r"\d", x) for x in f[2:]):
            titulo = f[1]
            continue
        if re.fullmatch(r"\d+[,.]\d+", f[0]) and len(f) >= 6:
            rubros.append({"item": f[0], "descripcion": f[1], "unidad": f[2], "cantidad": f[3],
                           "p_unitario": f[4], "p_total": f[5]})
    return {"titulo": titulo, "rubros": rubros, "subtotal": subtotal}


def leer_dtc(ruta: str | Path) -> dict:
    ruta = Path(ruta)
    documento = docx.Document(str(ruta))
    bloques = recorrer(documento)
    r: dict = {"archivo": ruta.name, "avisos": [], "antecedentes": [], "objeto": "", "contraparte": "",
               "plazo": "", "administrador": "", "fecha_dtc": "", "frentistas_bloque": None,
               "totales": {}, "gad": {}, "beneficiarios": {}, "proyecto": "", "via": "", "parroquia_dtc": "",
               "articulo_via": "DE LA"}
    seccion = None
    parte = None  # dentro de compromisos: 'gad' o 'beneficiarios'
    for i, b in enumerate(bloques):
        b["indice"] = i
        if b["tipo"] == "p":
            t = b["texto"]
            nueva = _seccion(t) if t and len(t) < 60 else None
            if nueva:
                seccion, parte = nueva, None
                b["rol"] = "titulo_seccion"
                continue
            if t.upper().startswith("PROYECTO:"):
                r["proyecto"] = espacios(t.split(":", 1)[1])
                b["rol"] = "proyecto"
                continue
            if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", t):
                r["fecha_dtc"] = t
                b["rol"] = "fecha"
                continue
            if seccion == "antecedentes":
                if b["imagenes"] and not t and not r["totales"]:
                    fb = r["frentistas_bloque"]
                    if fb is None or fb["origen"] == "imagen":  # puede venir en varias imágenes seguidas
                        if fb is None:
                            fb = r["frentistas_bloque"] = {"origen": "imagen", "imagenes": [], "indice": i}
                        fb["imagenes"].extend(b["imagenes"])
                        b["rol"] = "frentistas"
                    continue
                if clave(t).startswith("QUE MEDIANTE LA ELABORACION DEL PRESENTE CONVENIO"):
                    r["contraparte"] = t
                    b["rol"] = "contraparte"
                    continue
                if r["frentistas_bloque"] is None and not r["totales"]:
                    r["antecedentes"].append(t)
                    b["rol"] = f"antecedente_{len(r['antecedentes'])}"
                continue
            if seccion == "objeto" and not r["objeto"]:
                r["objeto"] = t
                b["rol"] = "objeto"
                continue
            if seccion == "compromisos":
                ct = clave(t)
                if ct.startswith("GAD DE SAN MIGUEL"):
                    parte = "gad"
                    b["rol"] = "encabezado_gad"
                    continue
                if ct.startswith("COMPROMISO DE LOS BENEFICIARIOS"):
                    parte = "beneficiarios"
                    b["rol"] = "encabezado_beneficiarios"
                    continue
                if ct.startswith("UNA VEZ REALIZADO EL PRESUPUESTO"):
                    b["rol"] = "intro_compromisos"
                    continue
                if parte:
                    d = r[parte]
                    if "se compromete a realizar" in t or "se comprometen con el aporte" in t:
                        d["parrafo"] = t
                        d["monto"] = _monto(t)
                        d["letras"] = _letras(t)
                        b["rol"] = f"{parte}_monto"
                    elif "parrafo" not in d:
                        d.setdefault("via_vineta", t)  # viñeta con el nombre de la vía (no pasa al convenio)
                        b["rol"] = f"{parte}_via"
                    else:
                        d.setdefault("vinetas", []).append(t)
                        b["rol"] = f"{parte}_vineta_{len(d['vinetas'])}"
                continue
            if seccion == "plazo" and not r["plazo"]:
                r["plazo"] = t
                b["rol"] = "plazo"
                continue
            if seccion == "administrador" and not r["administrador"]:
                r["administrador"] = t
                b["rol"] = "administrador"
                continue
        else:  # tabla
            primera = " ".join(" ".join(f) for f in b["filas"][:3]).upper()
            if "TOTAL ADOQUINES" in primera:
                for f in b["filas"]:
                    c = clave(f[0])
                    nums = [x for x in f[1:] if re.search(r"\d", x)]
                    if c.startswith("TOTAL ADOQUINES") and nums:
                        r["totales"]["adoquines"] = nums[-1]
                    if c.startswith("TOTAL BORDILLOS") and nums:
                        r["totales"]["bordillos"] = nums[-1]
                b["rol"] = "totales"
            elif "CLAVE CATASTRAL" in primera or "FRENTISTAS" in primera:
                r["frentistas_bloque"] = {"origen": "tabla", "filas": b["filas"], "indice": b["indice"],
                                          "n_tabla": b["n_tabla"]}
                b["rol"] = "frentistas"
            elif "PRESUPUESTO" in primera and seccion == "compromisos" and parte:
                r[parte].update(leer_presupuesto(b["filas"]))
                r[parte]["tabla_indice_dtc"] = b["n_tabla"]
                b["rol"] = f"{parte}_presupuesto"
            elif "ELABORADO POR" in primera:
                b["rol"] = "firmas_dtc"
    # vía y parroquia desde el título del proyecto
    p = r["proyecto"]
    m = re.match(r"ADOQUINADO\s+(DE\s+LA|DEL|DE)\s+(.*)$", p, re.I)
    via = m.group(2) if m else p
    if m:
        r["articulo_via"] = "DEL" if m.group(1).upper() == "DEL" else "DE LA"
    mp = re.search(r",?\s*PARROQUIA\s+([^,.]+)\.?\s*$", via, re.I)
    if mp:
        r["parroquia_dtc"] = espacios(mp.group(1))
        via = via[:mp.start()]
    r["via"] = espacios(via).rstrip(".,")
    for campo, nombre in (("proyecto", "título PROYECTO"), ("objeto", "objeto"), ("plazo", "plazo"),
                          ("administrador", "administrador de convenio"), ("contraparte", "párrafo 'Que, mediante la elaboración…'")):
        if not r[campo]:
            r["avisos"].append(f"No encontré el {nombre} en el DTC.")
    if not r["antecedentes"]:
        r["avisos"].append("No encontré los antecedentes en el DTC.")
    if r["frentistas_bloque"] is None:
        r["avisos"].append("No encontré la tabla de frentistas (ni como tabla ni como imagen).")
    for parte in ("gad", "beneficiarios"):
        if not r[parte].get("rubros"):
            r["avisos"].append(f"No encontré el presupuesto de {'el GAD' if parte == 'gad' else 'los beneficiarios'}.")
    r["_bloques"] = bloques
    r["_documento"] = documento
    return r


def monto_decimal(texto: str | None):
    return a_decimal(texto) if texto else None
