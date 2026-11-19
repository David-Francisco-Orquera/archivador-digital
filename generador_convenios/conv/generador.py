"""Arma el convenio .docx sobre la plantilla del convenio modelo (036-DPCYG-2026).

`datos` es el diccionario que la persona revisó en pantalla (ver preparar.py). Las tablas de
presupuesto se copian del DTC (mismo formato) con los valores revisados.
"""
from __future__ import annotations

import copy
import re
from datetime import date
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from .docx_util import clonar_despues, poner_texto, quitar, texto_de
from .letras import a_decimal, dolares_en_letras, fecha_comparecencia, formato_numero
from .rutas import recurso
from .texto import espacios

PLANTILLA = ("plantilla", "convenio_modelo.docx")


# ------------------------------------------------------------------ textos armados
def titulo(d: dict) -> str:
    barrios = (d.get("barrios") or "").strip()
    pert = ""
    if barrios:
        varios = "," in barrios or " Y " in f" {barrios.upper()} "
        pert = f", PERTENECIENTES {'A LOS BARRIOS' if varios else 'AL BARRIO'} {barrios.upper()}"
    else:
        pert = ","
    return (f"CONVENIO DE COGESTIÓN ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE "
            f"IBARRA Y LOS MORADORES {d['articulo_via']} {d['via'].upper()}{pert} DE LA PARROQUIA "
            f"{d['parroquia'].upper()} DEL CANTÓN IBARRA")


def parroquia_frase(p: str) -> str:
    from .texto import tipo_titulo
    t = tipo_titulo(p)
    return t[:1].lower() + t[1:] if t.split(" ")[0].lower() in ("la", "el", "los", "las") else t


def articulo_minuscula(articulo: str) -> str:
    return "del" if articulo.upper() == "DEL" else "de la"


def comparecencia(d: dict, cfg: dict) -> list:
    f = date.fromisoformat(d["fecha"]) if d.get("fecha") else None
    cuando = fecha_comparecencia(f.day, f.month, f.year) if f else "a los ___ días del mes de ________ del ________"
    rep = d.get("representante", {})
    trat = "la señora" if rep.get("tratamiento") == "señora" else "el señor"
    return [
        (f"En la ciudad de Ibarra, {cuando}, comparecen en la celebración del presente Convenio de Cogestión, "
         f"por una parte, el ", False),
        ("GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA", True),
        (f", representado legalmente por {cfg['alcalde_comparecencia']} en calidad de Alcalde; que en adelante "
         f"se le denominará “", False),
        ("EL GAD MUNICIPAL”", True),
        (f"; y, por otra parte, {trat} ", False),
        ((rep.get("nombre") or "________").upper(), True),
        (f" en su calidad de representante {articulo_minuscula(d['articulo_via'])} {d['via_titulo']} de la "
         f"Parroquia {parroquia_frase(d['parroquia'])} del Cantón Ibarra.", False),
    ]


def objeto_convenio(objeto_dtc: str) -> str:
    t = espacios(objeto_dtc)
    m = re.match(r"Realizar un convenio de cooperación\s+", t, re.I)
    if m:
        return "El presente Convenio de Cogestión, tiene por objeto establecer acuerdos " + t[m.end():]
    return t


def contraparte_convenio(texto_dtc: str) -> str:
    t = re.sub(r"^\s*Que,?\s*", "", espacios(texto_dtc))
    return t[:1].upper() + t[1:]


def parrafo_gad(monto) -> str:
    return (f"El GAD de San Miguel de Ibarra se compromete a realizar mediante convenio, los trabajos que "
            f"ascienden a {dolares_en_letras(monto)} (USD {formato_numero(monto)}), sin IVA, en la ejecución de "
            f"rubros de acuerdo al siguiente detalle:")


def parrafo_beneficiarios(monto) -> str:
    return (f"Los beneficiarios de este adoquinado se comprometen con el aporte de {dolares_en_letras(monto)} "
            f"(USD {formato_numero(monto)}), sin IVA, para la ejecución de los siguientes rubros de acuerdo al "
            f"siguiente detalle:")


def parrafo_valor(total) -> str:
    return (f"El valor total del convenio para la ejecución del adoquinado es de: {dolares_en_letras(total)} "
            f"($ {formato_numero(total)}) sin IVA.")


def objetivo_general_por_defecto(d: dict) -> str:
    return (f"Cumplir con el adoquinado {d['articulo_via'].lower()} {d['via'].upper()}, PARROQUIA "
            f"{d['parroquia'].upper()}, DEL CANTÓN IBARRA, mediante la modalidad de convenio.")


# ------------------------------------------------------------------ búsqueda en la plantilla
def _parrafos(doc):
    return [Paragraph(el, doc) for el in doc.element.body.iterchildren() if el.tag == qn("w:p")]


def _buscar(doc, inicio: str, desde: int = 0, contiene: bool = False) -> Paragraph:
    ps = _parrafos(doc)
    for p in ps[desde:]:
        t = p.text.strip()
        if (inicio in t) if contiene else t.startswith(inicio):
            return p
    raise ValueError(f"No encontré en la plantilla el párrafo que empieza con: {inicio!r}")


def _siguiente_tabla(el):
    x = el.getnext()
    while x is not None and x.tag != qn("w:tbl"):
        x = x.getnext()
    return x


def _siguiente_parrafo_vacio(el):
    x = el.getnext()
    return x if x is not None and x.tag == qn("w:p") and not texto_de(x).strip() else None


# ------------------------------------------------------------------ tablas
def _celda_texto(tc, texto: str) -> None:
    ps = tc.findall(qn("w:p"))
    if not ps:
        return
    for extra in ps[1:]:
        tc.remove(extra)
    p = Paragraph(ps[0], None)
    poner_texto(p, texto or "")


def tabla_presupuesto(el_tabla_dtc, parte: dict):
    """Copia la tabla del DTC y escribe los valores revisados (mismo orden de rubros)."""
    t = copy.deepcopy(el_tabla_dtc)
    filas = t.findall(qn("w:tr"))
    rubros = list(parte.get("rubros", []))
    filas_rubro = []
    for tr in filas:
        celdas = tr.findall(qn("w:tc"))
        primero = texto_de(celdas[0]).strip() if celdas else ""
        if re.fullmatch(r"\d+[,.]\d+", primero):
            filas_rubro.append(tr)
        elif primero.upper().startswith("SUBTOTAL"):
            _celda_texto(celdas[-1], formato_numero(parte["subtotal_calc"]))
        elif re.fullmatch(r"\d+", primero) and len(celdas) > 1 and parte.get("titulo"):
            _celda_texto(celdas[1], parte["titulo"])
    # filas agregadas o quitadas en la revisión
    while len(filas_rubro) < len(rubros) and filas_rubro:
        nueva = clonar_despues(filas_rubro[-1])
        filas_rubro.append(nueva)
    while len(filas_rubro) > len(rubros):
        quitar(filas_rubro.pop())
    for tr, r in zip(filas_rubro, rubros):
        celdas = tr.findall(qn("w:tc"))
        for tc, v in zip(celdas, (r["item"], r["descripcion"], r["unidad"], r["cantidad"], r["p_unitario"], r["p_total"])):
            _celda_texto(tc, v)
    return t


def _fuente(run, tam=8, negrita=False):
    run.font.size = Pt(tam)
    run.font.bold = negrita
    run.font.name = "Calibri"


def tabla_frentistas_nueva(doc, fr: dict):
    """Tabla de frentistas armada desde los datos revisados (cuando el DTC la trajo como imagen)."""
    enc = fr["encabezados"]
    n = len(enc)
    t = doc.add_table(rows=0, cols=n)
    t.style = doc.styles["Table Grid"] if "Table Grid" in [s.name for s in doc.styles] else t.style
    t.alignment = WD_TABLE_ALIGNMENT.CENTER

    def fila_unida(texto, negrita=True):
        c = t.add_row().cells
        unida = c[0].merge(c[-1])
        p = unida.paragraphs[0]
        _fuente(p.add_run(texto), 8, negrita)

    for linea in fr.get("titulo", []):
        fila_unida(linea)
    if fr.get("n_frentistas"):
        fila_unida(f"Nº FRENTISTAS = {fr['n_frentistas']}")
    fila_enc = t.add_row()
    c = fila_enc.cells
    for j, e in enumerate(enc):
        _fuente(c[j].paragraphs[0].add_run(e), 7, True)
    trpr = fila_enc._tr.get_or_add_trPr()  # los títulos se repiten en cada página
    trpr.append(trpr.makeelement(qn("w:tblHeader"), {}))
    for f in fr["filas"]:
        if f["tipo"] == "seccion":
            fila_unida(f["celdas"][0])
            continue
        c = t.add_row().cells
        for j in range(n):
            v = f["celdas"][j] if j < len(f["celdas"]) else ""
            p = c[j].paragraphs[0]
            if enc[j] in ("FRENTE", "AREA", "BORDILLOS", "ADOQUINES"):
                p.alignment = 2
            _fuente(p.add_run(v), 7)
    # anchos según lo que lleva cada columna (la clave catastral de 23 dígitos no debe partirse)
    sec = doc.sections[0]
    total = (sec.page_width - sec.left_margin - sec.right_margin) if sec.page_width else Emu(Inches(6.3))
    necesario = []  # en puntos: ~3,9 pt por carácter a 7 pt + relleno de la celda
    for j in range(n):
        textos = [enc[j]] + [f["celdas"][j] for f in fr["filas"] if f["tipo"] == "predio" and j < len(f["celdas"])]
        largo = max((len(x or "") for x in textos[1:]), default=4)
        palabra = max((len(w) for w in enc[j].split()), default=4)  # el título no debe partirse a media palabra
        necesario.append(max(max(largo, 4) * 3.6 + 8, palabra * 4.4 + 8))
    flexibles = [j for j, e in enumerate(enc) if e in ("APELLIDOS", "NOMBRES", "CALLE PRINCIPAL")]
    disponible = total / 12700  # EMU -> pt
    sobra = disponible - sum(necesario)
    if sobra < 0 and flexibles:  # los nombres se parten en líneas antes que la clave o los números
        fijo_pt = sum(x for j, x in enumerate(necesario) if j not in flexibles)
        resto = max(disponible - fijo_pt, 50 * len(flexibles))
        suma_flex = sum(necesario[j] for j in flexibles)
        for j in flexibles:
            necesario[j] = resto * necesario[j] / suma_flex
    escala = disponible / sum(necesario)
    anchos = [Emu(int(x * escala * 12700)) for x in necesario]
    t.autofit = False
    tblpr = t._tbl.tblPr
    mar = tblpr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = tblpr.makeelement(qn("w:tblCellMar"), {})
        tblpr.append(mar)
    for lado in ("left", "right"):
        e = mar.makeelement(qn(f"w:{lado}"), {qn("w:w"): "40", qn("w:type"): "dxa"})
        mar.append(e)
    for fila in t.rows:
        for j, celda in enumerate(fila.cells):
            celda.width = anchos[min(j, n - 1)]
    for j, col in enumerate(t.columns):
        col.width = anchos[j]
    for fila in t.rows:  # sin espacio extra en las celdas
        for celda in fila.cells:
            for p in celda.paragraphs:
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
    el = t._tbl
    el.getparent().remove(el)
    return el


def tabla_frentistas_desde_dtc(el_tabla_dtc, fr: dict):
    """Copia la tabla de Word del DTC con los textos revisados. Devuelve None si cambió la cantidad de filas."""
    t = copy.deepcopy(el_tabla_dtc)
    filas = t.findall(qn("w:tr"))
    cab = None
    for i, tr in enumerate(filas):
        if "CLAVE CATASTRAL" in texto_de(tr).upper():
            cab = i
            break
    if cab is None:
        return None
    for tr in filas[cab + 1:]:  # filas vacías del DTC (el modelo no las lleva)
        if not texto_de(tr).strip():
            quitar(tr)
    datos = [tr for tr in filas[cab + 1:] if texto_de(tr).strip()]
    if len(datos) != len(fr["filas"]):
        return None
    for tr in filas[:cab]:
        if "FRENTISTAS" in texto_de(tr).upper() and fr.get("n_frentistas"):
            tc = tr.findall(qn("w:tc"))[0]
            _celda_texto(tc, f"Nº FRENTISTAS = {fr['n_frentistas']}")
    for tr, f in zip(datos, fr["filas"]):
        celdas = tr.findall(qn("w:tc"))
        if f["tipo"] == "seccion":
            if texto_de(celdas[0]).strip():
                _celda_texto(celdas[0], f["celdas"][0])
            continue
        for tc, v in zip(celdas, f["celdas"]):
            if texto_de(tc).strip() != (v or "").strip():
                _celda_texto(tc, v)
    return t


# ------------------------------------------------------------------ armado
def generar(datos: dict, cfg: dict, ruta_dtc: str | Path | None, salida: str | Path) -> Path:
    doc = docx.Document(str(recurso(*PLANTILLA)))
    dtc_doc = docx.Document(str(ruta_dtc)) if ruta_dtc else None
    dtc_tablas = list(dtc_doc.element.body.iterchildren(qn("w:tbl"))) if dtc_doc is not None else []

    gad, ben = datos["gad"], datos["beneficiarios"]
    for parte in (gad, ben):
        parte["subtotal_calc"] = sum((a_decimal(r["p_total"]) for r in parte["rubros"]), a_decimal(0))
    total = gad["subtotal_calc"] + ben["subtotal_calc"]

    # encabezado y título
    poner_texto(_buscar(doc, "CONVENIO NRO."), [(f"CONVENIO NRO. {datos['numero']}-{cfg['sufijo_numero']}-"
                                                  f"{datos['anio']}", True)])
    poner_texto(_buscar(doc, "CONVENIO DE COGESTIÓN ENTRE"), [(titulo(datos), True)])
    poner_texto(_buscar(doc, "En la ciudad de Ibarra"), comparecencia(datos, cfg))

    # antecedentes 1.2 … (tantos como traiga el DTC)
    p12 = _buscar(doc, "1.2.")
    p13 = _buscar(doc, "1.3.")
    vacio13 = _siguiente_parrafo_vacio(p13._p)
    quitar(p13._p)
    if vacio13 is not None:
        quitar(vacio13)
    vacio12 = _siguiente_parrafo_vacio(p12._p)
    ultimo = vacio12 if vacio12 is not None else p12._p
    antecedentes = [a for a in datos["antecedentes"] if a.strip()]
    n = 1
    for k, texto in enumerate(antecedentes):
        n = k + 2
        if k == 0:
            el = p12._p
        else:
            el = clonar_despues(p12._p, ultimo)
            ultimo = el
            if vacio12 is not None:
                ultimo = clonar_despues(vacio12, el)
        poner_texto(Paragraph(el, doc), [(f"1.{n}. ", True), (texto, False)])

    # tabla de frentistas y totales
    tabla_modelo = _siguiente_tabla(ultimo)
    fr = datos["frentistas"]
    nueva = None
    if fr.get("origen") == "tabla" and fr.get("_tabla_dtc") is not None and fr["_tabla_dtc"] < len(dtc_tablas):
        nueva = tabla_frentistas_desde_dtc(dtc_tablas[fr["_tabla_dtc"]], fr)
    if nueva is None:
        nueva = tabla_frentistas_nueva(doc, fr)
    tabla_modelo.addnext(nueva)
    quitar(tabla_modelo)
    tabla_totales = Table(_siguiente_tabla(nueva), doc)
    tot = datos["totales"]
    for fila in tabla_totales.rows:
        etiqueta = fila.cells[0].text.upper()
        if "ADOQUINES" in etiqueta:
            _celda_texto(fila.cells[-1]._tc, tot["adoquines"])
        elif "BORDILLOS" in etiqueta:
            _celda_texto(fila.cells[-1]._tc, tot["bordillos"])

    # 1.(n+1) informe de viabilidad, objetivo general y 1.(n+2) contraparte
    p14 = _buscar(doc, "1.4.-")
    poner_texto(p14, [(f"1.{n + 1}.- ", True),
                      (f"Mediante Memorando Nro. {datos.get('memorando_viabilidad') or '________'} "
                       f"{cfg['director_obras']} remite el Informe Técnico de Viabilidad, en el cual constan los "
                       f"siguientes puntos: ", False)])
    poner_texto(_buscar(doc, "Cumplir con el adoquinado"), datos["objetivo_general"])
    poner_texto(_buscar(doc, "1.5.-"), [(f"1.{n + 2}.- ", True), (contraparte_convenio(datos["contraparte"]), False)])

    # cláusulas tercera a séptima
    poner_texto(_buscar(doc, "El presente Convenio de Cogestión, tiene por objeto"), objeto_convenio(datos["objeto"]))
    poner_texto(_buscar(doc, "El valor total del convenio"), parrafo_valor(total))

    p_gad = _buscar(doc, "El GAD de San Miguel de Ibarra se compromete")
    poner_texto(p_gad, parrafo_gad(gad["subtotal_calc"]))
    _reemplazar_tabla_presupuesto(p_gad._p, gad, dtc_tablas)
    _vinetas(doc, "La Municipalidad coordinará", "COMPROMISO DE LOS BENEFICIARIOS", gad.get("vinetas", []))

    p_ben = _buscar(doc, "Los beneficiarios de este adoquinado se comprometen")
    poner_texto(p_ben, parrafo_beneficiarios(ben["subtotal_calc"]))
    _reemplazar_tabla_presupuesto(p_ben._p, ben, dtc_tablas)
    _vinetas(doc, "Para calcular la cantidad de bordillos", "CLÁUSULA SEXTA", ben.get("vinetas", []), contiene_fin=True)

    poner_texto(_buscar(doc, "El plazo de cumplimiento"), datos["plazo"])
    poner_texto(_buscar(doc, "Para la administración del presente convenio"), datos["administrador"])

    # domicilio
    ps = _parrafos(doc)
    i_gad = next(i for i, p in enumerate(ps) if p.text.strip().startswith("EL GAD MUNICIPAL DE IBARRA"))
    i_rep = next(i for i, p in enumerate(ps) if p.text.strip().startswith("REPRESENTANTE DE LA VIA"))
    mail_gad = next(p for p in ps[i_gad:i_rep] if p.text.strip().startswith("Mail"))
    poner_texto(mail_gad, [("Mail", True), (": \t\t", None), (cfg["correo_gad"], None)])
    rep = datos.get("representante", {})
    for p in ps[i_rep:i_rep + 10]:
        t = p.text.strip()
        if t.startswith("Calle:"):
            poner_texto(p, [("Calle:", True), (" \t\t", None), (rep.get("calle") or "", None)])
        elif t.startswith("Teléfono"):
            poner_texto(p, [("Teléfono: ", True), ("\t", True), (rep.get("telefono") or "", False)])
        elif t.startswith("Mail"):
            poner_texto(p, [("Mail:", True), ("\t\t", True), (rep.get("correo") or "", False)])

    # la última hoja: el párrafo final y las firmas siempre empiezan en una hoja propia (como el modelo)
    firmas_en_hoja_propia(doc)

    # firmas
    poner_texto(_buscar(doc, "ING. ", desde=i_rep), cfg["alcalde_firma"])
    trat = "SEÑORA" if rep.get("tratamiento") == "señora" else "SEÑOR"
    poner_texto(_buscar(doc, "SEÑOR", desde=i_rep), f"{trat} {(rep.get('nombre') or '').upper()}")
    poner_texto(_buscar(doc, "C.C.", desde=i_rep), [(f"C.C. {rep.get('cedula') or ''}", True)])
    firmas = Table(doc.element.body.findall(qn("w:tbl"))[-1], doc)
    for fila, clave_cfg in zip(firmas.rows, ("elaborado_por", "revisado_por", "aprobado_por")):
        _celda_texto(fila.cells[1]._tc, cfg[clave_cfg])

    tablas_sin_cortes(doc)
    marcas_de_tabla(doc)
    bloques_juntos(doc)
    numerar_paginas(doc)
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida))
    return salida


def marcas_de_tabla(doc) -> None:
    """En las celdas, la marca de fin de párrafo toma la letra del texto de la celda: si quedaba con
    la letra grande del documento, la fila salía más alta de lo necesario (y cada programa la medía
    distinto)."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        for p in tbl.iter(qn("w:p")):
            r = next((r for r in p.iter(qn("w:r")) if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()),
                     None)
            rpr = r.find(qn("w:rPr")) if r is not None else None
            if rpr is None:
                continue
            ppr = _ppr(p)
            marca = ppr.find(qn("w:rPr"))
            if marca is None:
                marca = ppr.makeelement(qn("w:rPr"), {})
                cambio = ppr.find(qn("w:pPrChange"))
                sect = ppr.find(qn("w:sectPr"))
                (cambio if cambio is not None else sect).addprevious(marca) if (cambio is not None or sect is not None) \
                    else ppr.append(marca)
            for etq in ("w:rFonts", "w:sz", "w:szCs"):
                for viejo in marca.findall(qn(etq)):
                    marca.remove(viejo)
            orden = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
                     "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
                     "w", "kern", "position", "sz", "szCs"]
            for etq in ("w:rFonts", "w:sz", "w:szCs"):
                e = rpr.find(qn(etq))
                if e is None:
                    continue
                nuevo = copy.deepcopy(e)
                pos = orden.index(etq[2:])
                for i, h in enumerate(marca):
                    n = h.tag.split("}")[1]
                    if n not in orden or orden.index(n) > pos:
                        marca.insert(i, nuevo)
                        break
                else:
                    marca.append(nuevo)


# ------------------------------------------------------------------ presentación
def _ppr(p_el):
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = p_el.makeelement(qn("w:pPr"), {})
        p_el.insert(0, ppr)
    return ppr


def _mantener_con_siguiente(tr) -> None:
    for p in tr.iter(qn("w:p")):
        ppr = _ppr(p)
        if ppr.find(qn("w:keepNext")) is None:
            # keepNext va después de pStyle (orden del esquema)
            estilo = ppr.find(qn("w:pStyle"))
            e = ppr.makeelement(qn("w:keepNext"), {})
            if estilo is not None:
                estilo.addnext(e)
            else:
                ppr.insert(0, e)


def tablas_sin_cortes(doc) -> None:
    """Que las tablas empiecen bien: ninguna fila se parte entre dos páginas, los títulos de la tabla
    nunca quedan solos al pie de una página (van con la primera fila de datos), se repiten arriba
    en cada página, y el párrafo que presenta la tabla queda con ella. Las tablas chicas
    (totales, firmas) no se parten."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        filas = tbl.findall(qn("w:tr"))
        if not filas:
            continue
        for tr in filas:
            trpr = tr.find(qn("w:trPr"))
            if trpr is None:
                trpr = tr.makeelement(qn("w:trPr"), {})
                tc1 = tr.find(qn("w:tc"))
                (tc1.addprevious(trpr) if tc1 is not None else tr.append(trpr))
            if trpr.find(qn("w:cantSplit")) is None:
                trpr.insert(0, trpr.makeelement(qn("w:cantSplit"), {}))
        # fila de títulos de columnas: "Ítem / Descripción" o "CLAVE CATASTRAL"
        i_tit = None
        for i, tr in enumerate(filas[:6]):
            t = texto_de(tr).upper()
            if "DESCRIPCI" in t or "CLAVE CATASTRAL" in t:
                i_tit = i
                break
        if len(filas) <= 6:
            fin = len(filas) - 1  # tabla chica: entera en una página
        elif i_tit is not None:
            fin = min(i_tit + 2, len(filas) - 1)  # títulos + 2 filas de datos juntos
            for tr in filas[:i_tit + 1]:
                trpr = tr.find(qn("w:trPr"))
                if trpr.find(qn("w:tblHeader")) is None:
                    trpr.append(trpr.makeelement(qn("w:tblHeader"), {}))
        else:
            fin = 1
        for tr in filas[:fin]:
            _mantener_con_siguiente(tr)
        # el párrafo anterior (que presenta la tabla) va con la tabla
        prev = tbl.getprevious()
        while prev is not None and prev.tag == qn("w:p") and not texto_de(prev).strip():
            _mantener_con_siguiente_p(prev)
            prev = prev.getprevious()
        if prev is not None and prev.tag == qn("w:p"):
            _mantener_con_siguiente_p(prev)


TITULO = re.compile(r"^(CLÁUSULA\b|[A-ZÁÉÍÓÚÑ]+\.-\s)")


def firmas_en_hoja_propia(doc) -> None:
    """La última hoja lleva SOLO las firmas y el cuadro Elaborado/Revisado/Aprobado. El párrafo
    'Para constancia y conformidad…' va en la hoja anterior, después de la cláusula décima segunda,
    separado por un renglón vacío (como el modelo)."""
    final = _buscar(doc, "Para constancia y conformidad", contiene=True)
    final.paragraph_format.page_break_before = False
    final.paragraph_format.keep_with_next = False
    x = final._p.getprevious()  # renglones vacíos sobrantes arriba del párrafo: se deja uno solo
    while x is not None:
        anterior = x.getprevious()
        if x.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            pass
        elif x.tag == qn("w:p") and not texto_de(x).strip() and x.find(".//" + qn("w:drawing")) is None:
            quitar(x)
        else:
            break
        x = anterior
    vacio = final.insert_paragraph_before()
    vacio.paragraph_format.page_break_before = False
    sig = final._p.getnext()
    while sig is not None and sig.tag != qn("w:p"):
        sig = sig.getnext()
    if sig is None:
        return
    Paragraph(sig, doc).paragraph_format.page_break_before = False
    seccion_impar_para_firmas(doc, final._p)


ORDEN_SECTPR = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
                "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
                "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"]


def seccion_impar_para_firmas(doc, p_final) -> None:
    """La hoja de firmas es una sección aparte que empieza SIEMPRE en página impar: aunque algo
    cambie al abrirlo en otra computadora, Word nunca la deja en página par."""
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is None:
        return
    ppr = p_final.find(qn("w:pPr"))
    if ppr is None:
        ppr = p_final.makeelement(qn("w:pPr"), {})
        p_final.insert(0, ppr)
    for viejo in ppr.findall(qn("w:sectPr")):
        ppr.remove(viejo)
    copia = copy.deepcopy(sect)
    for t in copia.findall(qn("w:type")):
        copia.remove(t)
    for t in copia.findall(qn("w:titlePg")):
        copia.remove(t)
    ppr.append(copia)  # sectPr va casi al final de pPr (antes de pPrChange)
    cambio = ppr.find(qn("w:pPrChange"))
    if cambio is not None:
        cambio.addprevious(copia)
    for t in sect.findall(qn("w:type")):
        sect.remove(t)
    for t in sect.findall(qn("w:titlePg")):  # la hoja de firmas lleva el mismo encabezado
        sect.remove(t)
    tipo = sect.makeelement(qn("w:type"), {qn("w:val"): "oddPage"})
    pos = ORDEN_SECTPR.index("type")
    for i, h in enumerate(sect):
        n = h.tag.split("}")[1]
        if n in ORDEN_SECTPR and ORDEN_SECTPR.index(n) > pos:
            sect.insert(i, tipo)
            break
    else:
        sect.append(tipo)


def ordenar_convenio(entrada: str | Path, salida: str | Path) -> Path:
    """Ordena las hojas de un convenio Word ya hecho (con cualquier versión del programa) sin tocar el
    texto: quita los saltos de página que se habían puesto, deja las firmas en hoja propia, que no se
    partan las tablas ni los bloques del final, y numera las páginas si faltaba."""
    doc = docx.Document(str(entrada))
    body = doc.element.body
    if not any(texto_de(p).strip().startswith("Para constancia y conformidad") for p in body.iter(qn("w:p"))):
        raise ValueError("Este Word no parece un convenio de cogestión (no tiene el párrafo "
                         "'Para constancia y conformidad').")
    for p in body.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is not None:
            for e in ppr.findall(qn("w:pageBreakBefore")):
                ppr.remove(e)
    for br in list(body.iter(qn("w:br"))):  # saltos de página puestos a mano o por la versión anterior
        if br.get(qn("w:type")) != "page":
            continue
        r = br.getparent()
        r.remove(br)
        if r.tag == qn("w:r") and not [c for c in r if c.tag != qn("w:rPr")]:
            p = r.getparent()
            p.remove(r)
            if p.tag == qn("w:p") and p.getparent() is body and not texto_de(p) \
                    and p.find(".//" + qn("w:r")) is None and p.find(".//" + qn("w:sectPr")) is None:
                quitar(p)  # el párrafo solo tenía el salto
    firmas_en_hoja_propia(doc)
    tablas_sin_cortes(doc)
    marcas_de_tabla(doc)
    bloques_juntos(doc)
    numerar_paginas(doc)
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida))
    return salida


def bloques_juntos(doc) -> None:
    """Que ninguna hoja quede con un renglón suelto: sin renglones viudos ni huérfanos, cada título
    de cláusula va con su primer párrafo y la cláusula de domicilio (datos del GAD y del
    representante) va entera en una misma hoja."""
    estilo = doc.styles["Normal"].paragraph_format
    estilo.widow_control = True
    body = doc.element.body
    ps = [p for p in body.iterchildren(qn("w:p"))]
    vacio = [not texto_de(p).strip() and p.find(".//" + qn("w:drawing")) is None for p in ps]
    for i, p in enumerate(ps):
        t = texto_de(p).strip()
        if TITULO.match(t):  # el título y los renglones vacíos que lo siguen, con el párrafo siguiente
            _mantener_con_siguiente_p(p)
            j = i + 1
            while j < len(ps) and vacio[j] and ps[j].getnext() is not None and ps[j].getnext().tag == qn("w:p"):
                _mantener_con_siguiente_p(ps[j])
                j += 1
    textos = [texto_de(p).strip() for p in ps]
    try:  # tres bloques que no se parten: título del domicilio con su párrafo, datos del GAD, y datos
        # del representante junto con la cláusula de aceptación (así nunca queda sola en una hoja)
        a = next(i for i, t in enumerate(textos) if t.startswith("CLÁUSULA DÉCIMA PRIMERA"))
        g = next(i for i in range(a, len(ps)) if textos[i].startswith("EL GAD MUNICIPAL DE IBARRA"))
        r = next(i for i in range(g, len(ps)) if textos[i].startswith("REPRESENTANTE DE LA VIA"))
        f = next(i for i in range(r, len(ps)) if textos[i].startswith("Para constancia y conformidad"))
    except StopIteration:
        return
    # representante + cláusula décima segunda + "Para constancia…" (que cierra esa hoja)
    for desde, hasta in ((a, g - 1), (g, r - 1), (r, f)):
        while hasta > desde and hasta != f and not textos[hasta - 1]:
            hasta -= 1  # el renglón vacío que separa los bloques queda libre
        for p in ps[desde:hasta]:
            _mantener_con_siguiente_p(p)


def _mantener_con_siguiente_p(p) -> None:
    ppr = _ppr(p)
    if ppr.find(qn("w:keepNext")) is None:
        estilo = ppr.find(qn("w:pStyle"))
        e = ppr.makeelement(qn("w:keepNext"), {})
        (estilo.addnext(e) if estilo is not None else ppr.insert(0, e))


def _campo(p, instruccion: str, negrita=False):
    """Agrega un campo de Word (PAGE, NUMPAGES) al párrafo."""
    def run(hijo):
        r = p._p.makeelement(qn("w:r"), {})
        rpr = r.makeelement(qn("w:rPr"), {})
        for etq, val in (("w:rFonts", {qn("w:ascii"): "Times New Roman", qn("w:hAnsi"): "Times New Roman"}),
                         ("w:b", {}) if negrita else (None, None), ("w:sz", {qn("w:val"): "18"})):
            if etq:
                rpr.append(rpr.makeelement(qn(etq), val))
        r.append(rpr)
        r.append(hijo)
        p._p.append(r)
    run(p._p.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): "begin"}))
    it = p._p.makeelement(qn("w:instrText"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
    it.text = f" {instruccion} "
    run(it)
    run(p._p.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): "separate"}))
    t = p._p.makeelement(qn("w:t"), {})
    t.text = "1"
    run(t)
    run(p._p.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): "end"}))


def numerar_paginas(doc) -> None:
    """'Página X de Y' a la derecha del pie de página (el pie del modelo es solo la imagen)."""
    for sec in doc.sections:
        pie = sec.footer
        if any("PAGE" in (x.text or "") for x in pie._element.iter(qn("w:instrText"))):
            continue
        p = pie.add_paragraph()
        p.alignment = 2
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        for texto, campo in (("Página ", "PAGE"), (" de ", "NUMPAGES")):
            r = p.add_run(texto)
            r.font.size = Pt(9)
            r.font.name = "Times New Roman"
            _campo(p, campo)
        # renglón vacío debajo: así el número queda encima de la línea de dirección del pie
        abajo = pie.add_paragraph()
        abajo.paragraph_format.space_before = Pt(0)
        abajo.paragraph_format.space_after = Pt(0)
        abajo.paragraph_format.line_spacing = Pt(16)


def _reemplazar_tabla_presupuesto(el_parrafo, parte: dict, dtc_tablas: list) -> None:
    modelo = _siguiente_tabla(el_parrafo)
    i = parte.get("tabla_indice_dtc")
    origen = dtc_tablas[i] if i is not None and i < len(dtc_tablas) else modelo
    nueva = tabla_presupuesto(origen, parte)
    modelo.addnext(nueva)
    quitar(modelo)


def _vinetas(doc, inicio: str, fin: str, textos: list[str], contiene_fin: bool = False) -> None:
    """Reemplaza las viñetas del modelo (desde `inicio` hasta antes de `fin`) por las del DTC,
    con el formato de la primera viñeta del modelo."""
    primera = _buscar(doc, inicio)
    els = []
    x = primera._p
    while x is not None:
        if x.tag == qn("w:p") and fin.upper() in texto_de(x).upper():
            break
        if x.tag == qn("w:tbl"):
            break
        els.append(x)
        x = x.getnext()
    con_texto = [e for e in els if texto_de(e).strip()]
    vacio = next((e for e in els if not texto_de(e).strip()), None)
    separar = vacio is not None and els.index(vacio) < els.index(con_texto[-1]) if con_texto else False
    plantilla_vineta = con_texto[0]
    # se borra todo lo del modelo menos la primera viñeta y lo vacío del final
    for e in con_texto[1:]:
        quitar(e)
    if separar:
        for e in els:
            if e is not plantilla_vineta and e.getparent() is not None and not texto_de(e).strip() \
                    and els.index(e) < els.index(con_texto[-1]):
                quitar(e)
    textos = [t for t in textos if t.strip()] or [""]
    ultimo = plantilla_vineta
    for k, t in enumerate(textos):
        if k == 0:
            el = plantilla_vineta
        else:
            if separar and vacio is not None:
                ultimo = clonar_despues(vacio, ultimo)
            el = clonar_despues(plantilla_vineta, ultimo)
        poner_texto(Paragraph(el, doc), re.sub(r"^[-•]\s*", "", t))
        ultimo = el
