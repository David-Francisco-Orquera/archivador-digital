"""Hojas nuevas del Excel exportado con el MISMO formato del tablero: mismos estados, colores y palabras
(Ejecutado, En marcha, Pendiente, Alerta, Convenio, Gasto corriente; «para revisar» en ámbar).
Las hojas originales de la Dirección no se tocan: estas van al final del libro."""
from __future__ import annotations

import datetime as dt

from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# (nombre, color fuerte, fondo suave, letra) — iguales a app.css (tema claro)
GRUPOS = {
    "ejecutado": ("Ejecutado", "16A34A", "E7F6EC", "166534"),
    "en_marcha": ("En marcha", "2563EB", "E8F0FE", "1E40AF"),
    "pendiente": ("Pendiente", "A3ACBB", "EEF1F5", "475569"),
    "alerta": ("Alerta", "DC2626", "FDECEC", "991B1B"),
    "convenio": ("Convenio", "7C3AED", "F1EBFE", "5B21B6"),
    "gasto": ("Gasto corriente", "0891B2", "E3F5F9", "155E75"),
}
ORDEN = ["ejecutado", "en_marcha", "pendiente", "alerta", "convenio", "gasto"]
REVISAR = ("F59E0B", "FFF6E0", "92400E")
ACENTO, TEXTO, TEXTO2, BORDE, FONDO_CAB = "2563EB", "1C2333", "5B6578", "E3E7EE", "1C2333"
DINERO = '"$ "#,##0.00'
LETRA = "Calibri"


def _relleno(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


_FINO = Side(style="thin", color=BORDE)
_BORDE = Border(left=_FINO, right=_FINO, top=_FINO, bottom=_FINO)


def _titulo(ws, titulo: str, sub: str, ancho_cols: int) -> int:
    """Título y subtítulo como en el encabezado del tablero; devuelve la fila siguiente libre."""
    ws.sheet_view.showGridLines = False
    c = ws.cell(1, 1, titulo)
    c.font = Font(name=LETRA, size=16, bold=True, color=TEXTO)
    ws.row_dimensions[1].height = 26
    c = ws.cell(2, 1, sub)
    c.font = Font(name=LETRA, size=10, color=TEXTO2)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(1, ancho_cols))
    return 4


def _leyenda(ws, fila: int) -> int:
    """Fila de «pastillas» con los estados, como la leyenda del tablero."""
    ws.cell(fila, 1, "Estados:").font = Font(name=LETRA, size=10, color=TEXTO2)
    col = 2
    for k in ORDEN:
        nombre, fuerte, suave, letra = GRUPOS[k]
        c = ws.cell(fila, col, nombre)
        c.fill, c.font = _relleno(suave), Font(name=LETRA, size=10, bold=True, color=letra)
        c.alignment, c.border = Alignment(horizontal="center", vertical="center"), _BORDE
        col += 1
    c = ws.cell(fila, col, "Para revisar")
    c.fill, c.font = _relleno(REVISAR[1]), Font(name=LETRA, size=10, bold=True, color=REVISAR[2])
    c.alignment, c.border = Alignment(horizontal="center", vertical="center"), _BORDE
    return fila + 2


def _cabecera(ws, fila: int, columnas) -> None:
    for j, (titulo, _k, ancho) in enumerate(columnas, 1):
        c = ws.cell(fila, j, titulo)
        c.fill, c.font = _relleno(FONDO_CAB), Font(name=LETRA, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if ancho <= 4 else "left")
        c.border = _BORDE
        ws.column_dimensions[get_column_letter(j)].width = ancho
    ws.row_dimensions[fila].height = 30


def _celda(ws, f, c, v, fondo=None, letra=TEXTO, negrita=False, formato=None, centro=False):
    x = ws.cell(f, c, v if v not in (None, "") else None)
    x.font = Font(name=LETRA, size=10, bold=negrita, color=letra)
    x.border = _BORDE
    x.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if centro else None)
    if fondo:
        x.fill = _relleno(fondo)
    if formato:
        x.number_format = formato
    return x


def _fin_tabla(ws, fila_cab: int, n_cols: int, n_filas: int, col_fija: int = 3) -> None:
    ws.freeze_panes = ws.cell(fila_cab + 1, col_fija)
    ws.auto_filter.ref = f"A{fila_cab}:{get_column_letter(n_cols)}{fila_cab + max(1, n_filas)}"


def _hoja(wb, nombre: str):
    if nombre in wb.sheetnames:
        del wb[nombre]
    return wb.create_sheet(nombre)


def generado() -> str:
    return f"Generado por Matriz PP el {dt.datetime.now():%d/%m/%Y %H:%M}. Sus hojas originales no se cambiaron."


# ------------------------------------------------------------------ hojas
def hoja_resumen(wb, d: dict, anios: list[int]) -> None:
    """RESUMEN TABLERO: una fila por parroquia, igual que las tarjetas del tablero (todos los años)."""
    ws = _hoja(wb, "RESUMEN TABLERO")
    cols = [("Parroquia", "", 22), ("Obras", "", 8), ("Inversión priorizada", "", 17),
            ("% ejecutado (matriz)", "", 13)] + [(GRUPOS[k][0], k, 15) for k in ORDEN] + \
        [("Para revisar", "", 10), ("Obras con proceso SERCOP", "", 12)]
    rango = f"{anios[0]}–{anios[-1]}" if anios else "todos los años"
    f = _titulo(ws, "Tablero del Presupuesto Participativo",
                f"{len(d['parroquias'])} parroquias · {len(d['obras'])} obras priorizadas · años {rango} · "
                f"{d['archivo']}. {generado()}", len(cols))
    f = _leyenda(ws, f)
    _cabecera(ws, f, cols)
    for j, (_t, k, _a) in enumerate(cols, 1):          # cada estado con su color en la cabecera
        if k in GRUPOS:
            ws.cell(f, j).fill = _relleno(GRUPOS[k][1])
    cab = f
    tot = {k: 0.0 for k in ORDEN}
    for p in d["parroquias"]:
        f += 1
        g = p.get("grupos") or {}
        _celda(ws, f, 1, p["nombre"], negrita=True)
        _celda(ws, f, 2, p["obras"], centro=True)
        _celda(ws, f, 3, p["total"], formato=DINERO, negrita=True)
        pc = p.get("resumen")
        _celda(ws, f, 4, pc if pc is not None else None, formato="0%", letra=GRUPOS["ejecutado"][3], negrita=True)
        for j, k in enumerate(ORDEN, 5):
            v = g.get(k) or 0
            tot[k] += v
            _celda(ws, f, j, v or None, fondo=GRUPOS[k][2] if v else None, letra=GRUPOS[k][3], formato=DINERO)
        j = 5 + len(ORDEN)
        _celda(ws, f, j, p["revisar"] or None, fondo=REVISAR[1] if p["revisar"] else None, letra=REVISAR[2],
               centro=True)
        _celda(ws, f, j + 1, p["con_sercop"], centro=True)
    if d["parroquias"]:
        f += 1
        ini, fin = cab + 1, f - 1
        _celda(ws, f, 1, "TOTAL", negrita=True, fondo="F4F6F9")
        _celda(ws, f, 2, f"=SUM(B{ini}:B{fin})", negrita=True, fondo="F4F6F9", centro=True)
        _celda(ws, f, 3, f"=SUM(C{ini}:C{fin})", negrita=True, fondo="F4F6F9", formato=DINERO)
        _celda(ws, f, 4, None, fondo="F4F6F9")
        for j in range(5, 5 + len(ORDEN) + 2):
            le = get_column_letter(j)
            _celda(ws, f, j, f"=SUM({le}{ini}:{le}{fin})", negrita=True, fondo="F4F6F9",
                   formato=DINERO if j < 5 + len(ORDEN) else None, centro=j >= 5 + len(ORDEN))
        # la barra del % ejecutado, como en las tarjetas
        ws.conditional_formatting.add(f"D{ini}:D{fin}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                                       end_value=1, color=GRUPOS["ejecutado"][1]))
    ws.freeze_panes = ws.cell(cab + 1, 2)
    f += 2
    nota = ws.cell(f, 1, "El % ejecutado es el que reporta la hoja RESUMEN de su matriz. Los montos por estado se "
                         "deducen de las palabras de la observación de cada obra y año (igual que en el tablero).")
    nota.font = Font(name=LETRA, size=9, italic=True, color=TEXTO2)


COLS_OBRAS = [("", "franja", 2.5), ("Parroquia", "parroquia", 13), ("Fila", "fila", 6),
              ("Barrio/Comunidad", "barrio", 20), ("Obra priorizada", "obra", 38), ("Año", "anio", 6),
              ("Valor", "valor", 13), ("Estado", "grupo_nombre", 14), ("Observación (matriz)", "observacion", 38),
              ("Contrato", "contrato", 16), ("Proceso SERCOP", "proceso", 24), ("Convenio", "convenio", 14),
              ("Cómo se cruzó", "metodo", 20), ("Obra en la hoja del contrato", "detalle_obra", 30),
              ("SERCOP: descripción", "sercop_desc", 38), ("SERCOP: monto", "sercop_monto", 13),
              ("SERCOP: fecha", "sercop_fecha", 11), ("SERCOP: tipo", "sercop_tipo", 15), ("Para revisar", "revisar", 38)]


def hoja_cruce(wb, filas: list[dict], grupo_de) -> None:
    """CRUCE SERCOP: cada obra y año, con la franja y la etiqueta de estado del tablero."""
    ws = _hoja(wb, "CRUCE SERCOP")
    f = _titulo(ws, "Obras priorizadas cruzadas con contratos y el portal de Compras Públicas",
                f"Una fila por obra y año. La franja y la columna «Estado» usan los colores del tablero; "
                f"«Para revisar» en ámbar. {generado()}", 9)
    f = _leyenda(ws, f)
    _cabecera(ws, f, COLS_OBRAS)
    cab = f
    orden = sorted(filas, key=lambda r: (r["parroquia"], r["fila"], r["anio"]))
    for r in orden:
        f += 1
        g = grupo_de(r)
        nombre, fuerte, suave, letra = GRUPOS[g]
        for j, (_t, k, _a) in enumerate(COLS_OBRAS, 1):
            if k == "franja":
                _celda(ws, f, j, None, fondo=fuerte)
            elif k == "grupo_nombre":
                _celda(ws, f, j, nombre, fondo=suave, letra=letra, negrita=True, centro=True)
            elif k == "revisar":
                _celda(ws, f, j, r.get(k), fondo=REVISAR[1] if r.get(k) else None, letra=REVISAR[2])
            elif k in ("valor", "sercop_monto"):
                _celda(ws, f, j, r.get(k), formato=DINERO, negrita=k == "valor")
            elif k == "obra":
                _celda(ws, f, j, r.get(k), negrita=True)
            elif k in ("fila", "anio"):
                _celda(ws, f, j, r.get(k), centro=True, letra=TEXTO2)
            else:
                _celda(ws, f, j, r.get(k), letra=TEXTO if k != "metodo" else TEXTO2)
    _fin_tabla(ws, cab, len(COLS_OBRAS), len(orden), col_fija=6)


def hoja_no_en_matriz(wb, filas: list[dict]) -> None:
    ws = _hoja(wb, "SERCOP NO EN MATRIZ")
    cols = [("Proceso", "proceso", 27), ("Fecha", "fecha", 11), ("Tipo", "tipo", 14),
            ("Descripción", "descripcion", 70), ("Monto", "monto", 14), ("Proveedor", "proveedor", 28),
            ("Pista: puede ser del Presupuesto Participativo", "pista", 40)]
    con_pista = sum(1 for x in filas if x.get("pista"))
    f = _titulo(ws, "Procesos de obra en el SERCOP que no aparecen en ninguna matriz",
                f"{len(filas)} procesos · {con_pista} mencionan una parroquia, un barrio o el presupuesto participativo "
                f"(en ámbar, van primero). {generado()}", len(cols))
    _cabecera(ws, f, cols)
    cab = f
    for x in sorted(filas, key=lambda x: not x.get("pista")):
        f += 1
        ambar = bool(x.get("pista"))
        for j, (_t, k, _a) in enumerate(cols, 1):
            _celda(ws, f, j, x.get(k), fondo=REVISAR[1] if ambar else None,
                   letra=REVISAR[2] if ambar and k == "pista" else TEXTO,
                   formato=DINERO if k == "monto" else None, negrita=k == "proceso")
    _fin_tabla(ws, cab, len(cols), len(filas), col_fija=2)


def hoja_errores(wb, hallazgos: list[str]) -> None:
    """POSIBLES ERRORES: fórmulas y totales (como la pantalla «Alertas» del tablero)."""
    ws = _hoja(wb, "POSIBLES ERRORES")
    cols = [("", "franja", 2.5), ("Qué encontró el programa (no se corrigió nada)", "t", 120)]
    f = _titulo(ws, "Alertas: posibles errores en las matrices",
                f"{len(hallazgos)} posibles errores de fórmulas o totales. Use «Reparar Excel» en el programa para "
                f"crear una copia reparada. {generado()}", 2)
    _cabecera(ws, f, cols)
    cab = f
    for h in hallazgos:
        f += 1
        _celda(ws, f, 1, None, fondo=REVISAR[0])
        _celda(ws, f, 2, h, fondo=REVISAR[1], letra=REVISAR[2])
    ws.freeze_panes = ws.cell(cab + 1, 1)


def hoja_fi(wb, fi: list[dict]) -> None:
    """FI VS MATRIZ: cada fila del formato de inversión frente a su fila en la matriz; lo distinto va primero."""
    ws = _hoja(wb, "FI VS MATRIZ")
    cols = [("", "franja", 2.5), ("FI", "fi", 14), ("Fila FI", "fila_fi", 7), ("Barrio en el FI", "barrio_fi", 20),
            ("Obra en el FI", "obra_fi", 34), ("Valor FI", "valor_fi", 13), ("Fila matriz", "fila_matriz", 7),
            ("Barrio en la matriz", "barrio_matriz", 20), ("Obra en la matriz", "obra_matriz", 34),
            ("Valor matriz", "valor_matriz", 13), ("Para revisar", "revisar", 40)]
    malos = sum(1 for x in fi if x.get("revisar"))
    f = _titulo(ws, "Formato de inversión (FI) frente a la matriz",
                f"{malos} de {len(fi)} filas para revisar (van primero, en ámbar). {generado()}", len(cols))
    _cabecera(ws, f, cols)
    cab = f
    for x in sorted(fi, key=lambda x: not x.get("revisar")):
        f += 1
        malo = bool(x.get("revisar"))
        for j, (_t, k, _a) in enumerate(cols, 1):
            if k == "franja":
                _celda(ws, f, j, None, fondo=REVISAR[0] if malo else GRUPOS["ejecutado"][1])
            elif k == "revisar":
                _celda(ws, f, j, x.get(k) or "Coincide", fondo=REVISAR[1] if malo else GRUPOS["ejecutado"][2],
                       letra=REVISAR[2] if malo else GRUPOS["ejecutado"][3], negrita=not malo)
            else:
                _celda(ws, f, j, x.get(k), formato=DINERO if k.startswith("valor") else None,
                       centro=k.startswith("fila"), negrita=k.startswith("obra"))
    _fin_tabla(ws, cab, len(cols), len(fi), col_fija=5)


def hoja_fi_clasificado(wb, resultados: list[dict]) -> None:
    """FI CLASIFICADO: cada obra del formato de inversión con su área y responsable, por qué, y lo que decía el FI.
    A la derecha, el total por responsable y área. Ámbar = revisar (poca seguridad); azul = el FI decía otra cosa."""
    ws = _hoja(wb, "FI CLASIFICADO")
    cols = [("", "franja", 2.5), ("FI", "fi", 14), ("Fila FI", "fila", 7), ("Sección", "seccion", 16),
            ("Barrio", "barrio", 20), ("Obra o proyecto", "obra", 44), ("Valor", "valor", 13),
            ("Área", "categoria", 20), ("Responsable", "responsable", 20), ("Seguridad", "confianza", 10),
            ("Por qué", "motivo", 30), ("El FI decía", "fi_dice", 18)]
    filas = [{**x, "fi": r["fi"]} for r in resultados for x in r["filas"]]
    distintas = sum(1 for x in filas if x["distinto"])
    dudosas = sum(1 for x in filas if x["confianza"] == "baja")
    f = _titulo(ws, "Formato de inversión clasificado por área y responsable",
                f"{len(filas)} obras · {distintas} en otra área de la que decía el FI (azul) · {dudosas} para "
                f"revisar (ámbar). {generado()}", len(cols))
    _cabecera(ws, f, cols)
    cab = f
    for x in sorted(filas, key=lambda x: (x["responsable"], x["categoria"], x["fi"], x["fila"])):
        f += 1
        duda, otro = x["confianza"] == "baja", x["distinto"]
        for j, (_t, k, _a) in enumerate(cols, 1):
            if k == "franja":
                _celda(ws, f, j, None, fondo=REVISAR[0] if duda else GRUPOS["en_marcha"][1] if otro
                       else GRUPOS["ejecutado"][1])
            elif k == "confianza":
                _celda(ws, f, j, x[k].capitalize(), fondo=REVISAR[1] if duda else None,
                       letra=REVISAR[2] if duda else TEXTO, centro=True)
            elif k == "fi_dice":
                _celda(ws, f, j, x[k], fondo=GRUPOS["en_marcha"][2] if otro else None,
                       letra=GRUPOS["en_marcha"][3] if otro else TEXTO2)
            else:
                _celda(ws, f, j, x.get(k), formato=DINERO if k == "valor" else None, centro=k == "fila",
                       negrita=k in ("categoria", "responsable"))
    _fin_tabla(ws, cab, len(cols), len(filas), col_fija=7)
    # total por responsable y área, a la derecha
    c0 = len(cols) + 2
    tot = [("Responsable", "", 22), ("Área", "", 22), ("Obras", "", 8), ("Valor", "", 14)]
    for j, (t, _k, ancho) in enumerate(tot):
        x = ws.cell(cab, c0 + j, t)
        x.fill, x.font = _relleno(FONDO_CAB), Font(name=LETRA, size=10, bold=True, color="FFFFFF")
        x.border = _BORDE
        ws.column_dimensions[get_column_letter(c0 + j)].width = ancho
    grupos = {}
    for x in filas:
        g = grupos.setdefault((x["responsable"], x["categoria"]), [0, 0.0])
        g[0] += 1
        g[1] += x["valor"] or 0
    fr = cab
    for (resp, cat), (n, v) in sorted(grupos.items()):
        fr += 1
        for j, val in enumerate([resp, cat, n, round(v, 2)]):
            _celda(ws, fr, c0 + j, val, formato=DINERO if j == 3 else None, centro=j == 2, negrita=j == 0)
    fr += 1
    for j, val in enumerate(["TOTAL", "", len(filas), round(sum(x["valor"] or 0 for x in filas), 2)]):
        _celda(ws, fr, c0 + j, val, fondo=GRUPOS["pendiente"][2], formato=DINERO if j == 3 else None,
               centro=j == 2, negrita=True)


def nombre_hoja_tablero(hoja: str) -> str:
    return ("TABLERO " + hoja)[:31]


def hoja_tabla(wb, t: dict) -> None:
    """Una hoja aparte del libro (RESUMEN, PUEBLOS Y NACIONALIDADES…) con el formato del tablero: cabecera oscura,
    dinero y porcentajes con formato, secciones y totales marcados, y el estado de cada observación en color."""
    cols = t["columnas"]
    if not cols:
        return
    ws = _hoja(wb, nombre_hoja_tablero(t["hoja"]))
    con_estado = sorted({int(k) for f in t["filas"] for k in f.get("e", {})})
    anchos = []
    for j, c in enumerate(cols):
        largo = max([len(c["titulo"])] + [len(str(f["c"][j])) for f in t["filas"][:300] if f["tipo"] == "dato"])
        anchos.append(13 if c["tipo"] in ("dinero", "num") else 9 if c["tipo"] == "pct" else min(45, max(10, largo * 0.9)))
    columnas = [("", "franja", 2.5)] + [(c["titulo"], str(j), anchos[j]) for j, c in enumerate(cols)]
    for k in con_estado:
        columnas.append((f"Estado ({cols[k]['titulo'].lower() or 'observación'})", f"e{k}", 22))
    f = _titulo(ws, f"Hoja «{t['hoja']}» con el formato del tablero",
                (t["titulo"] + ". " if t["titulo"] else "") + "Los mismos datos de su hoja, ordenados como en el "
                f"tablero. {generado()}", len(columnas))
    _cabecera(ws, f, columnas)
    cab = f
    for fila in t["filas"]:
        f += 1
        tipo = fila["tipo"]
        if tipo == "seccion":
            texto = next((v for v in fila["c"] if v not in ("", None)), "")
            _celda(ws, f, 1, None, fondo=FONDO_CAB)
            for j in range(2, len(columnas) + 1):
                _celda(ws, f, j, texto if j == 2 else None, fondo="E8F0FE", letra="1D4ED8", negrita=True)
            continue
        grupo = None
        for k in con_estado:
            if str(k) in fila.get("e", {}):
                grupo = fila["e"][str(k)][1]
                break
        franja = GRUPOS[grupo][1] if grupo in GRUPOS else ("1C2333" if tipo == "total" else "E3E7EE")
        _celda(ws, f, 1, None, fondo=franja)
        for j, c in enumerate(cols):
            v = fila["c"][j]
            formato = DINERO if c["tipo"] == "dinero" else "0%" if c["tipo"] == "pct" else "#,##0.##" if c["tipo"] == "num" else None
            _celda(ws, f, j + 2, v if v != "" else None, formato=formato if isinstance(v, float) else None,
                   negrita=tipo == "total", fondo="F1F4F8" if tipo == "total" else None)
        for n, k in enumerate(con_estado):
            e = fila.get("e", {}).get(str(k))
            if e:
                g = GRUPOS.get(e[1], GRUPOS["pendiente"])
                _celda(ws, f, len(cols) + 2 + n, e[0], fondo=g[2], letra=g[3], negrita=True)
            else:
                _celda(ws, f, len(cols) + 2 + n, None, fondo="F1F4F8" if tipo == "total" else None)
    for j, c in enumerate(cols):
        if c["tipo"] == "pct":
            letra = get_column_letter(j + 2)
            ws.conditional_formatting.add(f"{letra}{cab + 1}:{letra}{f}", DataBarRule(
                start_type="num", start_value=0, end_type="num", end_value=1, color=GRUPOS["ejecutado"][1]))
    _fin_tabla(ws, cab, len(columnas), len(t["filas"]), col_fija=2)
