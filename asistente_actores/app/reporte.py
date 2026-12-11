# -*- coding: utf-8 -*-
"""Reporte del estado REAL del sistema (SIGM): lee las personas que trae la pagina de actores
y arma un Excel con quienes faltan, quienes ya estan georreferenciados, sin barrio, etc."""
import collections
import datetime as dt
import difflib
import os
import re
import unicodedata

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9]+", " ", s).strip()


def _quita(x):
    return re.sub(r"^(BARRIO|COMUNIDAD|COMUNA|CIUDADELA|URBANIZACION|LOTIZACION) ", "", x)


def mismo_barrio(sistema, mapa):
    a = _quita(norm(str(sistema or "").split(" - ")[0]))
    b = _quita(norm(mapa))
    if not a or not b:
        return None
    return a == b or a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() >= 0.82


VERDE = PatternFill("solid", start_color="FFC8E6C9")
ROJO = PatternFill("solid", start_color="FFFFCDD2")
AMAR = PatternFill("solid", start_color="FFFFF59D")
AZUL = PatternFill("solid", start_color="FF1565C0")
GRIS = PatternFill("solid", start_color="FFECEFF1")


def generar(personas, coord_def, mapas, excel_por_id, reservados_por_id, carpeta):
    """personas: lista de dicts de la pagina. excel_por_id: {id: (filas, 'OK'/'')}.
    Devuelve (ruta, resumen_dict)."""
    d0 = (str(coord_def[0]), str(coord_def[1]))
    cuenta = collections.Counter((str(p.get("latitud")), str(p.get("longitud"))) for p in personas)
    nombres = collections.Counter((norm(p.get("apellidos")), norm(p.get("nombres"))) for p in personas)

    filas = []
    for p in personas:
        lat, lon = str(p.get("latitud") or "").strip(), str(p.get("longitud") or "").strip()
        try:
            flat, flon = float(lat), float(lon)
            es_def = abs(flat - float(d0[0])) < 1e-5 and abs(flon - float(d0[1])) < 1e-5
        except ValueError:
            flat = flon = None
            es_def = False
        n_comp = cuenta[(lat, lon)]
        if flat is None:
            estado = "FALTA (sin coordenada)"
        elif es_def:
            estado = "FALTA (coordenada por defecto)"
        elif n_comp >= 3:
            estado = "REVISAR (coordenada compartida por %d)" % n_comp
        else:
            estado = "GEORREFERENCIADO"
        barrio = p.get("sector2Name") or ""
        b_mapa, coincide = "", ""
        if flat is not None and not es_def and mapas is not None and getattr(mapas, "ok", False):
            r = mapas.barrio(flat, flon, n=1)
            if r:
                b_mapa = r[0][0]
                m = mismo_barrio(barrio, b_mapa)
                coincide = "" if m is None else ("SI" if m else "NO")
            else:
                b_mapa = "(fuera de los mapas)"
        ex = excel_por_id.get(str(p.get("id")))
        rep = nombres[(norm(p.get("apellidos")), norm(p.get("nombres")))]
        filas.append([
            str(p.get("id")), str(p.get("apellidos") or "").strip(), str(p.get("nombres") or "").strip(),
            p.get("identificacion") or "", p.get("direccion") or "", p.get("sector1Name") or "",
            barrio or "— SIN BARRIO —", lat, lon, estado, b_mapa, coincide,
            (",".join(map(str, ex[0])) if ex and ex[0] else ("" if ex is None else "-")),
            (ex[1] if ex else "NO ESTÁ EN EL EXCEL"),
            reservados_por_id.get(str(p.get("id")), ""),
            ("SI (%d registros)" % rep) if rep > 1 else "",
        ])

    cab = ["id", "apellidos", "nombres", "cedula", "direccion", "parroquia", "barrio en sistema",
           "latitud", "longitud", "ESTADO", "barrio segun mapa", "¿barrio coincide?",
           "fila en mi Excel", "OK en mi Excel", "reservado para", "nombre repetido"]

    tot = len(filas)
    geo = [f for f in filas if f[9] == "GEORREFERENCIADO"]
    falta = [f for f in filas if f[9].startswith("FALTA")]
    revisar_c = [f for f in filas if f[9].startswith("REVISAR")]
    sin_b = [f for f in filas if f[6] == "— SIN BARRIO —"]
    no_coin = [f for f in filas if f[11] == "NO"]
    repetidos = [f for f in filas if f[15]]
    falta_sin_dir = [f for f in falta if norm(f[4]) in ("", "SD", "S D", "SN", "S N", "NO")]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    ahora = dt.datetime.now()
    ws.append(["REPORTE DEL SISTEMA - Registro de Ubicación de Actores (SIGM)"])
    ws.append(["Generado: " + ahora.strftime("%Y-%m-%d %H:%M") + "  ·  datos leídos directamente del sistema"])
    ws.append([])
    ws.append(["Indicador", "Cantidad", "%"])
    pct = lambda n: round(100.0 * n / tot, 1) if tot else 0
    lineas = [
        ("Total de personas en el sistema", tot),
        ("GEORREFERENCIADAS (coordenada real)", len(geo)),
        ("FALTAN (coordenada por defecto o vacía)", len(falta)),
        ("   ↳ de esas, sin dirección", len(falta_sin_dir)),
        ("REVISAR: coordenada compartida por 3 o más personas", len(revisar_c)),
        ("Sin barrio en el sistema", len(sin_b)),
        ("Georreferenciadas cuyo barrio NO coincide con el mapa", len(no_coin)),
        ("Registros con nombre repetido", len(repetidos)),
    ]
    for t, n in lineas:
        ws.append([t, n, pct(n)])
    ws.append([])
    ws.append(["Por parroquia", "Total", "Georreferenciadas", "Faltan", "Revisar", "Sin barrio", "% avance"])
    fila_par = ws.max_row
    par = collections.OrderedDict()
    for f in sorted(filas, key=lambda x: x[5] or "ZZZ"):
        k = f[5] or "(sin parroquia)"
        par.setdefault(k, [0, 0, 0, 0, 0])
        par[k][0] += 1
        par[k][1] += f[9] == "GEORREFERENCIADO"
        par[k][2] += f[9].startswith("FALTA")
        par[k][3] += f[9].startswith("REVISAR")
        par[k][4] += f[6] == "— SIN BARRIO —"
    for k, v in sorted(par.items(), key=lambda x: -x[1][0]):
        ws.append([k] + v + [round(100.0 * v[1] / v[0], 1) if v[0] else 0])
    for r in (4, fila_par):
        for c in ws[r]:
            if c.value is not None:
                c.font = Font(bold=True, color="FFFFFFFF")
                c.fill = AZUL
    ws["A1"].font = Font(bold=True, size=14)
    ws.cell(6, 1).fill = ws.cell(6, 2).fill = VERDE
    ws.cell(7, 1).fill = ws.cell(7, 2).fill = ROJO
    ws.column_dimensions["A"].width = 58
    for c in "BCDEFG":
        ws.column_dimensions[c].width = 16

    anchos = (8, 26, 24, 13, 40, 18, 32, 12, 12, 34, 28, 11, 10, 18, 16, 16)

    def hoja(nombre, datos):
        h = wb.create_sheet(nombre)
        h.append(cab)
        for f in datos:
            h.append(f)
        for c in h[1]:
            c.font = Font(bold=True, color="FFFFFFFF")
            c.fill = AZUL
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, w in enumerate(anchos, start=1):
            h.column_dimensions[get_column_letter(i)].width = w
        for r in range(2, h.max_row + 1):
            e = h.cell(r, 10)
            e.fill = VERDE if e.value == "GEORREFERENCIADO" else (ROJO if str(e.value).startswith("FALTA") else AMAR)
            if h.cell(r, 12).value == "NO":
                h.cell(r, 12).fill = AMAR
        h.freeze_panes = "D2"
        h.auto_filter.ref = h.dimensions

    hoja("FALTAN", falta)
    hoja("GEORREFERENCIADOS", geo)
    hoja("REVISAR", revisar_c + [f for f in no_coin if f not in revisar_c])
    hoja("SIN BARRIO", sin_b)
    hoja("REPETIDOS", sorted(repetidos, key=lambda f: (norm(f[1]), norm(f[2]))))
    hoja("TODOS", filas)

    os.makedirs(carpeta, exist_ok=True)
    ruta = os.path.join(carpeta, "REPORTE_SISTEMA_%s.xlsx" % ahora.strftime("%Y-%m-%d_%H%M"))
    wb.save(ruta)
    return ruta, {"total": tot, "georef": len(geo), "faltan": len(falta), "revisar": len(revisar_c),
                  "sin_barrio": len(sin_b), "no_coincide": len(no_coin), "sin_dir": len(falta_sin_dir)}
