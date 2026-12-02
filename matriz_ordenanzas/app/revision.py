"""Revisar una matriz que ya se llenó (a mano o con el programa): qué celdas están mal, faltan o conviene
cambiar, con la sugerencia. No toca la matriz original: la revisión se guarda en una COPIA."""
from __future__ import annotations

import datetime as dt
import re
from collections import defaultdict
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from . import matriz
from .lector import sin_tildes
from .nucleo import _GUIA, _MEMO, _NO_APLICA, CLAVES, ESTADOS, FECHAS, GENERALES, OBLIGATORIAS, PISTAS

# hallazgos[fila_excel][clave] = (nivel, sugerencia)   nivel: "falta" (rojo) | "revisar" (amarillo)
Hallazgos = dict[int, dict[str, tuple[str, str]]]
NOMBRES = {"memorando": "N.º memorando", "fecha_recepcion": "Fecha de recepción", "direccion": "Dirección",
           "servidor": "Servidor/a y cargo", "desde": "Período desde", "hasta": "Período hasta",
           "ordenanza": "Ordenanza", "objeto": "Objeto y alcance", "articulo": "Artículo",
           "obligacion": "Obligación", "estado": "Estado", "conclusiones": "Conclusiones",
           "elaborado": "Elaborado por", "revisado": "Revisado y aprobado por"}
_VACIO = re.compile(r"^\s*(-|—|N/?A|S/?N|NINGUN[AO]?|NO|SIN EVIDENCIA|XX+|\.+|\?+)\s*$")


def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()


def _fecha(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:       # número de serie de Excel
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    from .nucleo import fecha_larga
    return fecha_larga(str(v)) if v else None


def revisar(filas: list[tuple[int, list]], hoy: dt.date | None = None) -> Hallazgos:
    """filas = matriz.leer_filas(ruta). Reglas fijas, iguales para todos (no se inventa nada)."""
    hoy = hoy or dt.date.today()
    h: Hallazgos = defaultdict(dict)

    def marca(r, clave, nivel, texto):
        previo = h[r].get(clave)
        if previo and previo[0] == "falta":
            return
        h[r][clave] = (nivel, texto if not previo else previo[1] + "\n" + texto)

    vistos_art = defaultdict(list)
    por_informe = defaultdict(list)
    for r, vals in filas:
        d = dict(zip(CLAVES, vals))
        t = {k: _txt(v) for k, v in d.items()}
        # Obligatorios vacíos
        for k in OBLIGATORIAS:
            if not t.get(k) and not (k in ("articulo", "obligacion", "estado") and not t["articulo"]
                                     and not t["obligacion"] and (t["resultado"] or t["dificultad"])):
                marca(r, k, "falta", f"Falta {NOMBRES.get(k, k)}. {PISTAS.get(k, '')}".strip())
        # Estado
        est = t["estado"]
        if est and est not in ESTADOS:
            marca(r, "estado", "falta", f"«{est}» no es una opción de la lista: elija Cumplida, Parcial, "
                                        "Pendiente o No aplica.")
        texto_fila = sin_tildes(" ".join(t[k] for k in ("articulo", "obligacion", "acciones", "evidencia")))
        hallado = _NO_APLICA.search(texto_fila)
        if est in ("Pendiente", "Parcial", "Cumplida") and hallado:
            marca(r, "estado", "revisar", f"La fila dice «{hallado.group(0).lower()}»: si a la dirección no le "
                                          "corresponde o la ordenanza ya no rige, el estado es «No aplica».")
        for k in ("objeto", "conclusiones", "anexos"):
            if _GUIA.search(sin_tildes(t[k])):
                marca(r, k, "falta", "Es el texto de guía del formato, no lo que informa la dirección: el informe "
                                     "lo dejó sin llenar. Pídalo o déjelo vacío.")
        ev = t["evidencia"]
        if est == "Cumplida" and (not ev or _VACIO.match(sin_tildes(ev))):
            marca(r, "evidencia", "revisar", "Está «Cumplida» pero sin evidencia. Según los criterios, "
                                             "cumplida = atendida CON evidencia: ponga el documento o cámbiela a Parcial.")
        if est == "No aplica" and len(t["acciones"]) < 15 and len(t["observaciones"]) < 15:
            marca(r, "acciones", "revisar", "«No aplica» debe tener la justificación documentada: escriba por qué "
                                            "no aplica en Acciones y resultados.")
        if est in ("Parcial", "Pendiente") and not (t["dificultad"] or t["accion"]):
            marca(r, "dificultad", "revisar", f"Está «{est}» y no dice la dificultad ni la acción correctiva "
                                              "(sección 5 del informe). Pídala o escriba «Ninguna».")
        if est == "Cumplida" and re.search(r"PERMANENTE|CONTINU|CADA (ANO|MES|SEMESTRE)|ANUALMENTE",
                                           sin_tildes(t["obligacion"] + " " + t["acciones"])):
            marca(r, "estado", "revisar", "Parece una obligación continua: informe lo del período sin declarar "
                                          "cumplimiento definitivo (¿Parcial?).")
        if est and est != "No aplica" and t["obligacion"] and len(t["acciones"]) < 10:
            marca(r, "acciones", "revisar", "Acciones y resultados está vacío o muy corto: diga qué se hizo, "
                                            "cuándo y cuánto.")
        # Fechas
        fechas = {}
        for k in FECHAS:
            v = d[k]
            if v in (None, ""):
                continue
            f = _fecha(v)
            if f is None:
                marca(r, k, "falta", f"«{t[k]}» no es una fecha: escriba dd/mm/aaaa.")
            else:
                fechas[k] = f
                if not isinstance(v, (dt.date, dt.datetime)):
                    marca(r, k, "revisar", "Está escrita como texto, no como fecha de Excel: vuelva a escribirla "
                                           "dd/mm/aaaa para que se pueda filtrar.")
                if f > hoy:
                    marca(r, k, "revisar", "La fecha está en el futuro: revise el año.")
        if "desde" in fechas and "hasta" in fechas and fechas["desde"] > fechas["hasta"]:
            marca(r, "hasta", "falta", "El período termina antes de empezar: «hasta» es anterior a «desde».")
        if "fecha_recepcion" in fechas and "desde" in fechas and fechas["fecha_recepcion"] < fechas["desde"]:
            marca(r, "fecha_recepcion", "revisar", "Se recibió antes de que empiece el período evaluado: revise.")
        # Memorando
        memo = t["memorando"]
        if memo and not _MEMO.search(sin_tildes(memo).replace(" ", "")):
            marca(r, "memorando", "revisar", "No tiene el formato de Quipux (ej. IMI-PCIS-2026-02223-M): revise "
                                             "que esté completo.")
        if t["articulo"] and not re.search(r"\d|DISPOSICI|TRANSITORI|GENERAL|UNIC", sin_tildes(t["articulo"])):
            marca(r, "articulo", "revisar", "No dice el número de artículo o disposición (ej. «Art. 12»).")
        # Para comparar filas del mismo informe y repetidos
        # Un memorando puede traer varios informes (uno por ordenanza): el informe es memorando + ordenanza
        clave_inf = (sin_tildes(memo) + "|" + re.sub(r"\W+", "", sin_tildes(t["ordenanza"]))[:60]) if memo else \
            "|".join(sin_tildes(t[k]) for k in ("direccion", "ordenanza"))
        if clave_inf.strip("|"):
            por_informe[clave_inf].append((r, t))
            if t["articulo"]:
                vistos_art[(clave_inf, re.sub(r"\W", "", sin_tildes(t["articulo"])))].append(r)
    # Datos generales distintos dentro del mismo informe
    for clave_inf, lista in por_informe.items():
        if len(lista) < 2:
            continue
        for k in GENERALES - {"n", "tecnico"}:
            valores = [x[1][k] for x in lista]
            llenos = [v for v in valores if v]
            if len(set(llenos)) > 1 or (llenos and len(llenos) < len(valores)):
                comun = max(set(llenos), key=llenos.count)
                for r, t in lista:
                    if t[k] != comun:
                        marca(r, k, "revisar", f"En las otras filas del mismo informe dice «{comun[:80]}»: "
                                               "los datos generales deben ser iguales en todas.")
    for (_, art), rs in vistos_art.items():
        if len(rs) > 1:
            for r in rs:
                marca(r, "articulo", "revisar", f"El mismo artículo está repetido en las filas {', '.join(map(str, rs))}"
                                                " del mismo informe: ¿fila duplicada?")
    return {r: dict(v) for r, v in h.items()}


def contar_difieren(h: Hallazgos) -> int:
    """Celdas donde lo que pusieron en la matriz no coincide con su informe (lila)."""
    return sum(1 for f in h.values() for n, _ in f.values() if n == "difiere")


def _carpetas_comunes() -> list[Path]:
    casa = Path.home()
    out = []
    for c in [casa / "Downloads", casa / "Descargas", casa / "Desktop", casa / "Escritorio",
              casa / "OneDrive" / "Desktop", casa / "OneDrive" / "Escritorio", casa / "OneDrive" / "Documentos"]:
        if c.is_dir() and c not in out:
            out.append(c)
    try:
        from piezas import rutas
        d = rutas.documentos()
        if d.is_dir() and d not in out:
            out.append(d)
    except Exception:  # noqa: BLE001
        pass
    return out


def cargar_de_matriz(t, ruta_matriz, tecnico: str = "", carpeta: str | Path | None = None):
    """Corre en segundo plano al abrir una matriz: vuelve a leer los informes con los que se trabajó.
    1) los anotados en la matriz; 2) si no tiene anotados, los Word/PDF de la carpeta de la matriz;
    3) si ahí no están, los que se llaman «informe…» u «ordenanza…» en Descargas, Escritorio y Documentos.
    Con `carpeta`, se busca solo ahí (la eligió el usuario).
    Devuelve (resultados que están en la matriz, anotados que ya no se encuentran,
    cuántos informes leídos no están en la matriz, cuántos archivos se revisaron)."""
    from . import nucleo
    if carpeta:
        encontrados, faltan, anotados = matriz._archivos_en(Path(carpeta), 4, 300), [], False
    else:
        encontrados, faltan, anotados = matriz.buscar_informes(ruta_matriz)
    filas = matriz.leer_filas(ruta_matriz)

    def leer(rutas_):
        res = nucleo.procesar(t, [str(p) for p in rutas_], tecnico)
        for r in res:
            r.ya_en_matriz = ya_estan(filas, r) if r.filas else []
        return res
    res = leer(encontrados)
    revisados = len(encontrados)
    if not carpeta and not anotados and not any(r.ya_en_matriz for r in res):
        vistos = set(encontrados)
        extra = [p for c in _carpetas_comunes() for p in matriz._archivos_en(c, 3, 300)
                 if p not in vistos and re.search(r"INFORME|ORDENANZA|CUMPLIMIENTO", sin_tildes(p.name))]
        extra = list(dict.fromkeys(extra))[:150]
        res += leer(extra)
        revisados += len(extra)
    suyos = [r for r in res if r.ya_en_matriz]
    otros = sum(1 for r in res if r.filas and not r.ya_en_matriz)
    return suyos, faltan, otros, revisados


def contar(h: Hallazgos) -> tuple[int, int, int]:
    """(celdas rojas, celdas amarillas, filas con algo)."""
    rojas = sum(1 for f in h.values() for n, _ in f.values() if n == "falta")
    amarillas = sum(1 for f in h.values() for n, _ in f.values() if n == "revisar")
    return rojas, amarillas, len(h)


def guardar_copia(ruta: str | Path, h: Hallazgos, destino: str | Path | None = None) -> Path:
    """Copia de la matriz con las celdas marcadas y un comentario con la sugerencia. El original no se toca."""
    ruta = Path(ruta)
    destino = Path(destino) if destino else ruta.with_name(f"{ruta.stem} REVISADA {dt.date.today():%Y-%m-%d}.xlsx")
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = wb["MATRIZ"] if "MATRIZ" in wb.sheetnames else wb.worksheets[0]
        for r, celdas in h.items():
            for clave, (nivel, texto) in celdas.items():
                c = ws.cell(r, CLAVES.index(clave) + 1)
                c.fill = copy(matriz.ROJO if nivel == "falta" else
                              PatternFill("solid", fgColor=matriz.LILA) if nivel == "difiere" else matriz.AMARILLO)
                c.comment = Comment(texto, "Revisión", width=320, height=120)
        wb.save(str(destino))
    finally:
        wb.close()
    return destino


# ------------------------------------------------------------------ comparar con los informes
_CAMPOS_COMPARAR = ["direccion", "servidor", "desde", "hasta", "ordenanza", "articulo", "obligacion", "acciones",
                    "estado", "evidencia", "resultado", "dificultad"]
_LISTAS = {"resultado", "dificultad"}     # pueden traer varios: lo de su artículo + lo general del informe


def _partes(t: str) -> list[str]:
    return [x.strip() for x in re.split(r"(?:^|\n)\d+\)\s", t) if x.strip()]


def _norm(v) -> str:
    if isinstance(v, (dt.date, dt.datetime)):
        return _txt(v)
    return re.sub(r"[^A-Z0-9]+", " ", sin_tildes(_txt(v))).strip()


def _parecido(a: str, b: str) -> float:
    from difflib import SequenceMatcher
    if not a or not b:
        return 0.0
    if a == b or (len(a) > 20 and (a in b or b in a)):
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def _art(t) -> str:
    return re.sub(r"[^0-9A-Z]", "", sin_tildes(_txt(t)).replace("ARTICULOS", "").replace("ARTICULO", "")
                  .replace("ARTS", "").replace("ART", ""))


def unir(*hallazgos: Hallazgos) -> Hallazgos:
    out: Hallazgos = {}
    for h in hallazgos:
        for r, celdas in h.items():
            for k, (nivel, texto) in celdas.items():
                previo = out.setdefault(r, {}).get(k)
                if previo:
                    nivel = "falta" if "falta" in (nivel, previo[0]) else nivel
                    texto = previo[1] + "\n" + texto
                out[r][k] = (nivel, texto)
    return out


def comparar(filas: list[tuple[int, list]], resultados, origen: dict | None = None,
             sugerencias: dict | None = None) -> tuple[Hallazgos, list[str]]:
    """Compara las filas de la matriz con los informes cargados (nucleo.Resultado). Devuelve las celdas
    que no coinciden con su informe y un resumen por informe. Si se pasa `origen`, lo llena con
    fila de Excel -> (n.º de informe en `resultados`, n.º de fila dentro del informe o None)."""
    h: Hallazgos = defaultdict(dict)
    resumen: list[str] = []
    datos = [(r, dict(zip(CLAVES, vals))) for r, vals in filas]
    origen = {} if origen is None else origen
    sugerencias = {} if sugerencias is None else sugerencias     # (fila, columna) -> lo que dice el informe
    for ri, res in enumerate(resultados):
        if not res.filas:
            continue
        g = res.filas[0]
        memo = _norm(g["memorando"].valor)
        dire, orde = _norm(g["direccion"].valor), _norm(g["ordenanza"].valor)
        suyas = [(r, d) for r, d in datos
                 # un mismo memorando puede traer varios informes (uno por ordenanza): se mira también la ordenanza
                 if (memo and _norm(d["memorando"]) == memo
                     and (not orde or not _norm(d["ordenanza"]) or _parecido(_norm(d["ordenanza"]), orde) > 0.6))
                 or (_parecido(_norm(d["ordenanza"]), orde) > 0.85 and _parecido(_norm(d["direccion"]), dire) > 0.8
                     and (not g["desde"].valor or _txt(d["desde"]) in ("", g["desde"].texto())))]
        if not suyas:
            resumen.append(f"«{res.nombre}»: no encontré sus filas en la matriz (¿falta ingresarlo, o la dirección "
                           "u ordenanza están escritas muy distinto?).")
            continue
        diferencias = 0
        usadas = set()
        for r, _ in suyas:
            origen.setdefault(r, (ri, None))
        for fi, f in enumerate(res.filas):
            art = _art(f["articulo"].valor)
            if not art:
                continue
            candidatas = [(r, d) for r, d in suyas if _art(d["articulo"]) == art and r not in usadas]
            if not candidatas:
                resumen.append(f"«{res.nombre}»: el {f['articulo'].texto()} del informe no está en la matriz.")
                diferencias += 1
                continue
            r, d = candidatas[0]
            usadas.add(r)
            origen[r] = (ri, fi)
            for k in _CAMPOS_COMPARAR:
                inf_v, mat_v = f[k], d[k]
                if inf_v.estado == "falta" or not inf_v.texto():
                    continue
                if k in FECHAS:
                    igual = _fecha(mat_v) == inf_v.valor
                elif k == "estado":
                    igual = _txt(mat_v) == inf_v.texto()
                elif k in _LISTAS:
                    m = _norm(mat_v)
                    igual = all(_norm(x)[:60] in m for x in _partes(inf_v.texto()))
                else:
                    igual = _parecido(_norm(mat_v), _norm(inf_v.valor)) >= 0.85
                if not igual:
                    diferencias += 1
                    dice = inf_v.texto() if k != "estado" else f"{inf_v.fuente or inf_v.texto()} (= {inf_v.texto()})"
                    if k in _LISTAS and inf_v.nota:
                        dice += f"» ({inf_v.nota.splitlines()[0]}) «"
                    sugerencias[(r, k)] = inf_v.valor
                    if not _txt(mat_v):
                        h[r][k] = ("falta", f"Está vacío, pero el informe «{res.nombre}» dice: «{dice[:300]}»\n"
                                            "Sugerencia: «Usar lo del informe».")
                    else:
                        h[r][k] = ("difiere", f"En la matriz pusieron: «{_txt(mat_v)[:200]}»\n"
                                              f"Pero el informe «{res.nombre}» dice: «{dice[:300]}»\n"
                                              "Sugerencia: «Usar lo del informe», o «Dejar como está» si lo que "
                                              "pusieron es correcto.")
        for r, d in suyas:
            if r not in usadas and _txt(d["articulo"]):
                h[r]["articulo"] = ("revisar", f"Este artículo no aparece en el informe «{res.nombre}».")
                diferencias += 1
        filas_txt = f"filas {min(r for r, _ in suyas)} a {max(r for r, _ in suyas)}"
        resumen.append(f"«{res.nombre}» ({filas_txt}): " + ("coincide con la matriz ✓" if not diferencias
                                                           else f"{diferencias} diferencias marcadas"))
    return {r: dict(v) for r, v in h.items()}, resumen


def ya_estan(filas: list[tuple[int, list]], res) -> list[int]:
    """Filas de la matriz que ya tienen este informe (por memorando, o dirección + ordenanza + período,
    aunque estén escritas un poco distinto)."""
    if not res.filas:
        return []
    origen: dict = {}
    comparar(filas, [res], origen)
    return sorted(origen)


def mismo_informe(a, b) -> bool:
    """Dos informes cargados que son el mismo (mismo archivo o mismos datos generales y artículos)."""
    try:
        if a.informe.ruta.read_bytes() == b.informe.ruta.read_bytes():
            return True
    except OSError:
        pass
    if not a.filas or not b.filas:
        return False
    ga, gb = a.filas[0], b.filas[0]
    claves = ("direccion", "ordenanza", "desde", "hasta")
    if all(_norm(ga[k].valor) == _norm(gb[k].valor) for k in claves) and _norm(ga["ordenanza"].valor):
        return sorted(_art(f["articulo"].valor) for f in a.filas) == sorted(_art(f["articulo"].valor) for f in b.filas)
    return False
