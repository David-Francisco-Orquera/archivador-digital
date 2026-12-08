"""Revisar en lote: todos los DTC de una carpeta contra todos los convenios Word ya hechos.

Se elige UNA carpeta (con subcarpetas) donde están mezclados DTC y convenios Word. El programa:
  1. reconoce qué archivo es DTC, cuál es convenio y cuál es informe (por lo que dicen, no por el nombre);
  2. empareja cada DTC con su convenio por la vía (la calle) del título;
  3. compara montos, presupuesto, totales de adoquines/bordillos y plazo, y mira que el Word esté lleno;
  4. arma un Excel con el resumen.
Nada se cambia en la carpeta elegida: solo se lee.
"""
from __future__ import annotations

import json
import re
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import docx

from .importar import leer_convenio
from .lector_dtc import leer_dtc, leer_presupuesto, recorrer
from .letras import a_decimal, dolares_en_letras, formato_numero, normalizar_letras, redondear
from .matriz import puntaje
from .texto import clave, espacios
from .validar import cedula_valida

TITULO = "CONVENIO DE COGESTIÓN ENTRE"
SALTAR_CARPETAS = {"VERSIONES ANTERIORES"}


# ------------------------------------------------------------------ leer el convenio Word
def _monto(t: str) -> str | None:
    m = re.search(r"\(\s*(?:USD|\$)\s*([\d.]+,\d{2})\s*\)", t)
    return m.group(1) if m else None


def _letras(t: str) -> str | None:
    m = re.search(r"(?:ascienden a|aporte de|es de:?)\s+(.+?)\s*\(\s*(?:USD|\$)", t, flags=re.I)
    return espacios(m.group(1)) if m else None


def via_del_titulo(titulo: str) -> str:
    """'… Y LOS MORADORES DE LA CALLE X DESDE …, PERTENECIENTES …' -> 'CALLE X DESDE …'."""
    m = re.search(r"Y LOS MORADORES\s+(?:DE LA|DEL|DE)?\s*(.+?)(?:,\s*PERTENECIENTE| PERTENECIENTE| DE LA PARROQUIA|$)",
                  titulo or "", flags=re.I)
    return espacios(m.group(1)).rstrip(",. ") if m else ""


def leer_word(ruta: str | Path) -> dict:
    """Lo que se compara de un convenio Word (hecho con el programa o a mano con la misma plantilla)."""
    documento = docx.Document(str(ruta))
    bloques = recorrer(documento)
    r: dict = {"gad": {}, "beneficiarios": {}, "total": {}, "totales": {}, "plazo": "", "frentistas": None,
               "vacios": []}
    parte, clausula = None, ""
    for b in bloques:
        if b["tipo"] == "p":
            t = b["texto"]
            ct = clave(t)
            if ct.startswith("CLAUSULA"):
                clausula = ct
                parte = None
                continue
            if ct.startswith("GAD DE SAN MIGUEL DE IBARRA") and "QUINTA" in clausula:
                parte = "gad"
                continue
            if ct.startswith("COMPROMISO DE LOS BENEFICIARIOS"):
                parte = "beneficiarios"
                continue
            if "CUARTA" in clausula and _monto(t) and not r["total"]:
                r["total"] = {"monto": _monto(t), "letras": _letras(t)}
            elif parte and _monto(t) and "monto" not in r[parte]:
                r[parte].update(monto=_monto(t), letras=_letras(t))
            elif "SEXTA" in clausula and not r["plazo"]:
                r["plazo"] = t
            if "___" in t:
                r["vacios"].append(t[:90])
        else:
            primera = " ".join(" ".join(f) for f in b["filas"][:3]).upper()
            if "PRESUPUESTO" in primera and parte:
                r[parte].update(leer_presupuesto(b["filas"]))
            elif "TOTAL ADOQUINES" in primera:
                for f in b["filas"]:
                    c = clave(f[0])
                    nums = [x for x in f[1:] if re.search(r"\d", x)]
                    if c.startswith("TOTAL ADOQUINES") and nums:
                        r["totales"]["adoquines"] = nums[-1]
                    if c.startswith("TOTAL BORDILLOS") and nums:
                        r["totales"]["bordillos"] = nums[-1]
            m = re.search(r"N\s*[º°O]?\s*FRENTISTAS\s*=\s*(\d+)", primera)
            if m and r["frentistas"] is None:
                r["frentistas"] = int(m.group(1))
    datos = leer_convenio(ruta)
    r.update({k: datos.get(k, "") for k in ("numero", "anio", "fecha", "parroquia", "barrios",
                                             "memorando_viabilidad", "_titulo")})
    r["representante"] = datos.get("representante", {})
    r["via"] = via_del_titulo(r["_titulo"])
    return r


# ------------------------------------------------------------------ reconocer archivos
def _titulo_convenio(documento) -> str:
    for p in documento.paragraphs[:40]:
        t = p.text.strip()
        if t.upper().startswith(TITULO):
            return t
    return ""


def clasificar(carpeta: Path) -> dict:
    """{'dtcs': [...], 'convenios': [...], 'informes': [...], 'otros': [...], 'doc_viejos': [...]}"""
    r = {"dtcs": [], "convenios": [], "informes": [], "otros": [], "doc_viejos": []}
    for f in sorted(carpeta.rglob("*"), key=lambda x: str(x).lower()):
        if not f.is_file() or f.name.startswith("~$"):
            continue
        try:
            partes = {clave(p) for p in f.relative_to(carpeta).parts[:-1]}
        except ValueError:
            partes = set()
        if partes & SALTAR_CARPETAS:
            continue
        ext = f.suffix.lower()
        if ext == ".doc":
            r["doc_viejos"].append(f)
            continue
        if ext != ".docx":
            continue
        n = clave(f.stem)
        if "INFORME" in n or "VIABILIDAD" in n:
            r["informes"].append(f)
            continue
        try:
            documento = docx.Document(str(f))
        except Exception:  # noqa: BLE001
            r["otros"].append(f)
            continue
        if _titulo_convenio(documento):
            r["convenios"].append(f)
        elif any(p.text.strip().upper().startswith("PROYECTO:") for p in documento.paragraphs[:60]):
            r["dtcs"].append(f)
        else:
            r["otros"].append(f)
    return r


# ------------------------------------------------------------------ comparar
def _n(t):
    try:
        return a_decimal(t) if t not in (None, "") else None
    except Exception:  # noqa: BLE001
        return None


def _suma(rubros: list[dict]) -> Decimal | None:
    vals = [_n(r.get("p_total")) for r in rubros or []]
    if not vals or None in vals:
        return None
    return redondear(sum(vals, Decimal(0)))


def _fmt(v) -> str:
    return formato_numero(v) if isinstance(v, Decimal) else str(v or "—")


def comparar(dtc: dict, w: dict) -> list[dict]:
    """Diferencias entre el DTC y el convenio Word. Cada una: {nivel, que, dtc, word}."""
    dif: list[dict] = []

    def agregar(nivel, que, en_dtc, en_word):
        dif.append({"nivel": nivel, "que": que, "dtc": str(en_dtc or "—"), "word": str(en_word or "—")})

    # parroquia
    pd, pw = clave(dtc.get("parroquia_dtc")), clave(w.get("parroquia"))
    if pd and pw and pd not in pw and pw not in pd and puntaje(pd, pw) < 0.6:
        agregar("amarillo", "Parroquia", dtc.get("parroquia_dtc"), w.get("parroquia"))
    # montos y presupuesto
    totales = {}
    for parte, nombre in (("gad", "GAD"), ("beneficiarios", "beneficiarios")):
        d, c = dtc.get(parte, {}), w.get(parte, {})
        sd = _suma(d.get("rubros")) or _n(d.get("monto"))
        totales[parte] = sd
        mw = _n(c.get("monto"))
        if mw is None:
            agregar("rojo", f"Monto {nombre}: no lo encontré en el Word", _fmt(sd), "")
        elif sd is not None and mw != sd:
            agregar("rojo", f"Monto {nombre}", _fmt(sd), c.get("monto"))
        if mw is not None and c.get("letras") and \
                normalizar_letras(c["letras"]) != normalizar_letras(dolares_en_letras(mw)):
            agregar("rojo", f"Monto {nombre}: las letras no dicen el número", c.get("monto"), c.get("letras"))
        rd = {r["item"].replace(".", ","): r for r in d.get("rubros") or []}
        rw = {r["item"].replace(".", ","): r for r in c.get("rubros") or []}
        if rd and not rw:
            agregar("rojo", f"Presupuesto {nombre}: no encontré la tabla en el Word", f"{len(rd)} rubros", "")
            continue
        for item in sorted(set(rd) | set(rw), key=lambda x: [int(p) if p.isdigit() else 0 for p in x.split(",")]):
            a, b = rd.get(item), rw.get(item)
            if not a or not b:
                agregar("rojo", f"Presupuesto {nombre}, rubro {item}",
                        a["descripcion"] if a else "no está", b["descripcion"] if b else "no está")
                continue
            for k, nom in (("cantidad", "cantidad"), ("p_unitario", "precio unitario"), ("p_total", "total")):
                va, vb = _n(a[k]), _n(b[k])
                if va != vb:
                    agregar("rojo", f"Presupuesto {nombre}, rubro {item} ({a['descripcion'][:40]}): {nom}",
                            a[k], b[k])
    # valor total del convenio
    tw = _n(w.get("total", {}).get("monto"))
    if None not in totales.values():
        td = redondear(totales["gad"] + totales["beneficiarios"])
        if tw is None:
            agregar("rojo", "Valor total del convenio: no lo encontré en el Word", _fmt(td), "")
        elif tw != td:
            agregar("rojo", "Valor total del convenio (GAD + beneficiarios)", _fmt(td), w["total"]["monto"])
    if tw is not None and w["total"].get("letras") and \
            normalizar_letras(w["total"]["letras"]) != normalizar_letras(dolares_en_letras(tw)):
        agregar("rojo", "Valor total: las letras no dicen el número", w["total"]["monto"], w["total"]["letras"])
    # adoquines y bordillos
    for k in ("adoquines", "bordillos"):
        a, b = _n(dtc.get("totales", {}).get(k)), _n(w.get("totales", {}).get(k))
        if a is not None and b is not None and a != b:
            agregar("rojo", f"Total de {k}", dtc["totales"][k], w["totales"][k])
        elif a is not None and b is None:
            agregar("amarillo", f"Total de {k}: no lo encontré en el Word", dtc["totales"][k], "")
    # plazo (se comparan los números: días, meses)
    na = re.findall(r"\d+", dtc.get("plazo", ""))
    nb = re.findall(r"\d+", w.get("plazo", ""))
    if na and nb and na != nb:
        agregar("amarillo", "Plazo", dtc["plazo"], w["plazo"])
    # lo que se llena a mano
    rep = w.get("representante", {})
    for campo, nombre in (("numero", "Número de convenio"), ("fecha", "Fecha de suscripción"),
                          ("memorando_viabilidad", "Memorando del informe de viabilidad")):
        if not w.get(campo):
            agregar("amarillo", f"{nombre}: falta en el Word", "", "")
    if not rep.get("nombre"):
        agregar("amarillo", "Representante: falta el nombre en el Word", "", "")
    if not rep.get("cedula"):
        agregar("amarillo", "Representante: falta la cédula en el Word", "", "")
    elif not cedula_valida(rep["cedula"][:10]):
        agregar("rojo", "Representante: la cédula no es válida", "", rep["cedula"])
    if w.get("vacios") and not any(d["que"].endswith("falta en el Word") for d in dif):
        agregar("amarillo", "El Word tiene espacios sin llenar (____)", "", w["vacios"][0])
    return dif


def _clave_via(texto: str) -> str:
    return clave(re.sub(r"^(ADOQUINADO\s+)?(DE\s+LA|DEL|DE)\s+", "", texto or "", flags=re.I))


def emparejar(dtcs: list[tuple[Path, dict]], words: list[tuple[Path, dict]]) -> list[dict]:
    """Para cada DTC su convenio: primero la misma vía exacta; si no, la más parecida (≥ 0.8, en amarillo)."""
    salida = []
    for f, d in dtcs:
        via = _clave_via(d.get("via"))
        exactos = [(g, w) for g, w in words if via and (via == _clave_via(w["via"]) or
                                                         via in clave(w.get("_titulo", "")))]
        por_parecido = False
        if not exactos and via:
            cand = sorted(((min(puntaje(via, w["via"]), puntaje(w["via"], via)), g, w) for g, w in words
                           if w["via"]), key=lambda x: -x[0])
            if cand and cand[0][0] >= 0.8:
                exactos = [(cand[0][1], cand[0][2])]
                por_parecido = True
        exactos.sort(key=lambda x: x[0].stat().st_mtime, reverse=True)
        salida.append({"dtc": f, "dtc_datos": d, "word": exactos[0][0] if exactos else None,
                       "word_datos": exactos[0][1] if exactos else None,
                       "otros_word": [g for g, _ in exactos[1:]], "por_parecido": por_parecido})
    return salida


def revisar_carpeta(carpeta: str | Path) -> dict:
    carpeta = Path(str(carpeta).strip().strip('"'))
    if not carpeta.is_dir():
        raise ValueError(f"No encuentro la carpeta {carpeta}.")
    c = clasificar(carpeta)
    problemas = []
    dtcs, words = [], []
    for f in c["dtcs"]:
        try:
            dtcs.append((f, leer_dtc(f)))
        except Exception as e:  # noqa: BLE001
            problemas.append({"archivo": str(f), "motivo": f"No se pudo leer el DTC ({e})."})
    for f in c["convenios"]:
        try:
            words.append((f, leer_word(f)))
        except Exception as e:  # noqa: BLE001
            problemas.append({"archivo": str(f), "motivo": f"No se pudo leer el convenio ({e})."})
    for f in c["doc_viejos"]:
        problemas.append({"archivo": str(f), "motivo": "Está en .doc: ábralo en Word y guárdelo como .docx."})
    for f in c["otros"]:
        problemas.append({"archivo": str(f), "motivo": "No parece DTC ni convenio (no tiene 'PROYECTO:' ni el "
                                                       "título 'CONVENIO DE COGESTIÓN ENTRE…')."})
    pares = emparejar(dtcs, words)
    usados = set()
    filas = []
    for p in pares:
        d = p["dtc_datos"]
        fila = {"dtc": str(p["dtc"]), "via": d.get("via", ""), "parroquia": d.get("parroquia_dtc", ""),
                "word": str(p["word"]) if p["word"] else "", "numero": "", "diferencias": []}
        if p["word"]:
            usados.add(p["word"])
            w = p["word_datos"]
            fila["numero"] = f"{w.get('numero', '')}-{w.get('anio', '')}" if w.get("numero") else ""
            fila["diferencias"] = comparar(d, w)
            if p["por_parecido"]:
                fila["diferencias"].insert(0, {"nivel": "amarillo", "que": "Emparejado por parecido: la calle no "
                                               "se escribe igual en el DTC y en el Word", "dtc": d.get("via", ""),
                                               "word": w.get("via", "")})
            if p["otros_word"]:
                fila["diferencias"].insert(0, {"nivel": "amarillo", "que": f"Hay {len(p['otros_word']) + 1} Word "
                                               "para esta calle: se comparó con el más reciente", "dtc": "",
                                               "word": ", ".join(g.name for g in p["otros_word"])})
                usados.update(p["otros_word"])
        niveles = {x["nivel"] for x in fila["diferencias"]}
        fila["estado"] = ("sin_word" if not p["word"] else "rojo" if "rojo" in niveles
                          else "amarillo" if "amarillo" in niveles else "verde")
        filas.append(fila)
    orden = {"rojo": 0, "sin_word": 1, "amarillo": 2, "verde": 3}
    filas.sort(key=lambda x: (orden[x["estado"]], x["via"]))
    sin_dtc = [{"word": str(g), "via": w.get("via", ""), "numero": w.get("numero", "")}
               for g, w in words if g not in usados]
    cuenta = {k: sum(1 for x in filas if x["estado"] == k) for k in orden}
    return {"carpeta": str(carpeta), "fecha": datetime.now().strftime("%Y-%m-%d %H:%M"), "filas": filas,
            "words_sin_dtc": sin_dtc, "problemas": problemas, "cuenta": cuenta,
            "informes": len(c["informes"])}


# ------------------------------------------------------------------ Excel
def guardar_excel(r: dict, destino: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    azul = PatternFill("solid", fgColor="1F4E78")
    colores = {"rojo": "F8CBAD", "amarillo": "FFF2CC", "verde": "E2EFDA", "sin_word": "D9D9D9"}
    estado_txt = {"rojo": "No cuadra", "amarillo": "Mirar", "verde": "Cuadra", "sin_word": "Sin convenio Word"}
    wb = Workbook()

    def hoja(ws, encabezados, anchos):
        ws.append(encabezados)
        for i, a in enumerate(anchos, start=1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = a
            c = ws.cell(1, i)
            c.fill, c.font = azul, Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "RESUMEN"
    hoja(ws, ["Estado", "Calle (vía) del DTC", "Parroquia", "Convenio Nro.", "Rojos", "Amarillos", "DTC", "Convenio Word"],
         [16, 55, 22, 14, 8, 10, 45, 45])
    base = Path(r["carpeta"])

    def rel(t):
        try:
            return str(Path(t).relative_to(base)) if t else ""
        except ValueError:
            return t

    for f in r["filas"]:
        ws.append([estado_txt[f["estado"]], f["via"], f["parroquia"], f["numero"],
                   sum(1 for x in f["diferencias"] if x["nivel"] == "rojo"),
                   sum(1 for x in f["diferencias"] if x["nivel"] == "amarillo"), rel(f["dtc"]), rel(f["word"])])
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=colores[f["estado"]])
    for g in r["words_sin_dtc"]:
        ws.append(["Word sin DTC", g["via"], "", g["numero"], "", "", "", rel(g["word"])])
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=colores["sin_word"])
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("DIFERENCIAS")
    hoja(ws, ["Calle (vía) del DTC", "Convenio Nro.", "Nivel", "Qué no cuadra", "Dice el DTC", "Dice el Word"],
         [50, 14, 10, 60, 40, 40])
    for f in r["filas"]:
        for x in f["diferencias"]:
            ws.append([f["via"], f["numero"], "Rojo" if x["nivel"] == "rojo" else "Amarillo", x["que"], x["dtc"],
                       x["word"]])
            ws.cell(ws.max_row, 3).fill = PatternFill("solid", fgColor=colores[x["nivel"]])
            for c in ws[ws.max_row]:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.auto_filter.ref = ws.dimensions

    if r["problemas"]:
        ws = wb.create_sheet("NO SE LEYERON")
        hoja(ws, ["Archivo", "Motivo"], [70, 70])
        for p in r["problemas"]:
            ws.append([rel(p["archivo"]), p["motivo"]])
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(destino))
    return destino


def guardar_resultado(r: dict, archivo_json: Path) -> None:
    archivo_json.write_text(json.dumps(r, ensure_ascii=False), encoding="utf-8")
