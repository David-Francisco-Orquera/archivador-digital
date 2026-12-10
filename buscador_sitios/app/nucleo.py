"""Buscador de sitios: busca, con búsqueda tolerante, en lo que el Explorador de sitios ya DESCARGÓ.

No recorre sitios (eso lo hace el Explorador). Lee, SIN cambiar nada, cada
Documentos\\Explorador de sitios\\<sitio>\\indice.sqlite:
- registros: filas de buscadores con tabla larga (convenios, contratos...) con su ficha si se bajó;
- paginas + textos: páginas y documentos guardados.

Si una fila no tiene su PDF bajado, se puede pedir SOLO ese al sitio (piezas.scriptcase).
"""
from __future__ import annotations

import json
import os
import sqlite3
from pathlib import Path

from piezas import excel, rutas, scriptcase
from piezas.busqueda_tolerante import Buscador

EXPLORADOR = "Explorador de sitios"
LARGO_TEXTO = 3000     # de cada página/documento se mira el comienzo (título + primeras líneas)


def carpeta_explorador() -> Path:
    """Donde el Explorador guarda los sitios (respeta su variable EXPLORADOR_DE_SITIOS_DATOS)."""
    otra = os.environ.get("EXPLORADOR_DE_SITIOS_DATOS")
    return Path(otra) if otra else rutas.documentos() / EXPLORADOR


def sitios(base: Path | None = None) -> list[dict]:
    """Sitios ya explorados: [{nombre, carpeta, listados: [{app, nombre, guardadas}]}]."""
    base = base or carpeta_explorador()
    r = []
    if not base.is_dir():
        return r
    for d in sorted(base.iterdir()):
        if not (d / "indice.sqlite").exists():
            continue
        db = _abrir(d)
        try:
            listados = _consulta(db, "SELECT app, nombre, guardadas FROM listados ORDER BY nombre")
        finally:
            db.close()
        r.append({"nombre": d.name, "carpeta": d,
                  "listados": [{"app": a, "nombre": n, "guardadas": g} for a, n, g in listados]})
    return r


def _abrir(carpeta: Path) -> sqlite3.Connection:
    """Solo lectura: nunca bloquea ni cambia el índice del Explorador."""
    ruta = (carpeta / "indice.sqlite").resolve()
    return sqlite3.connect(f"file:{ruta.as_posix()}?mode=ro", uri=True, check_same_thread=False)


def _consulta(db, sql, args=()) -> list[tuple]:
    try:
        return db.execute(sql, args).fetchall()
    except sqlite3.OperationalError:     # índice de una versión vieja del Explorador (sin esa tabla)
        return []


def cargar(carpeta: Path, donde: str = "") -> list[dict]:
    """Lo buscable de un sitio. donde = 'registros' (todas las tablas: convenios, contratos...), la dirección
    de UNA tabla, 'paginas' (páginas y documentos sueltos) o '' (todo)."""
    db = _abrir(carpeta)
    filas: list[dict] = []
    try:
        nombres = dict(_consulta(db, "SELECT app, nombre FROM listados"))
        if donde != "paginas":
            sql = "SELECT app, titulo, campos, ficha, archivo FROM registros"
            args: tuple = ()
            if donde and donde != "registros":
                sql += " WHERE app=?"
                args = (donde,)
            for app, titulo, campos, ficha, archivo in _consulta(db, sql + " ORDER BY app, orden", args):
                c = json.loads(campos or "{}")
                fi = json.loads(ficha) if ficha else []
                extra = [v for k, v in c.items() if v != titulo]
                filas.append({"clase": "registro", "donde": nombres.get(app, app), "app": app, "titulo": titulo,
                              "detalle": " · ".join(extra[:4]), "texto": " ".join(extra + [v for _, v in fi]),
                              "campos": c, "ficha": fi, "archivo": archivo or "", "url": app})
        if not donde or donde == "paginas":
            sql = ("SELECT p.url, p.titulo, p.clase, p.archivo, substr(t.texto, 1, ?) FROM paginas p "
                   "LEFT JOIN textos t ON t.url = p.url WHERE p.estado='bien'")
            for url, titulo, clase, archivo, texto in _consulta(db, sql, (LARGO_TEXTO,)):
                filas.append({"clase": clase, "donde": "Documento" if clase == "documento" else "Página",
                              "app": "", "titulo": titulo or url, "detalle": url, "texto": texto or "",
                              "campos": {}, "ficha": [], "archivo": archivo or "", "url": url})
    finally:
        db.close()
    return filas


_INDICE: dict = {"filas": None, "buscador": None}


def indice(filas: list[dict]) -> Buscador:
    """El índice de búsqueda se arma UNA vez por lista (con 16.000 filas tarda un par de segundos)."""
    if _INDICE["filas"] is not filas:
        _INDICE["buscador"] = Buscador(filas, campos=("titulo", "texto"))
        _INDICE["filas"] = filas
    return _INDICE["buscador"]


def buscar(filas: list[dict], consulta: str, limite: int = 1000) -> list[dict]:
    return indice(filas).buscar(consulta, limite=limite)


def ficha_texto(r: dict) -> str:
    if r["ficha"]:
        return "\n".join(f"{e}: {v}" for e, v in r["ficha"])
    if r["campos"]:
        return "\n".join(f"{scriptcase.nombre_campo(k)}: {v}" for k, v in r["campos"].items())
    return f"{r['titulo']}\n{r['url']}"


def bajar_del_sitio(t, r: dict, sitio: str, pedir=None) -> dict:
    """Ficha + PDF de UNA fila, pedidos al sitio (cuando el Explorador no los bajó).
    Queda en Documentos\\Buscador de sitios\\<sitio>\\<buscador>\\."""
    if t is not None:
        t.avisar(1, 3, "Buscando la fila en el sitio...")
    b = scriptcase.Buscador(r["app"], pedir=pedir)
    otro = next((v for v in r["campos"].values() if v and v != r["titulo"]), "")
    ficha = b.ficha_por_titulo(r["titulo"], otro)
    if t is not None:
        t.avisar(2, 3, "Bajando el archivo...")
    destino = rutas.carpeta_trabajo() / rutas.nombre_archivo_seguro(sitio, 80) / \
        rutas.nombre_archivo_seguro(r["donde"], 80)
    archivo = b.bajar(ficha, destino) if ficha.pdf else None
    txt = destino / ((archivo.stem if archivo else rutas.nombre_archivo_seguro(r["titulo"], 120)) + " - FICHA.txt")
    destino.mkdir(parents=True, exist_ok=True)
    txt.write_text("\n".join(f"{e}: {v}" for e, v in ficha.campos) + f"\n\nFuente: {r['app']}\n", encoding="utf-8")
    if t is not None:
        t.avisar(3, 3, "Listo")
    return {"ficha": ficha.campos, "archivo": archivo, "ficha_txt": txt}


def guardar_excel(resultados: list[dict], ruta: Path) -> Path:
    filas = [[r["donde"], r["titulo"], r["detalle"], r["coincide"], round(r["puntaje"] * 100), r["archivo"]]
             for r in resultados]
    hoja = excel.Hoja("Resultados", [("Dónde", 22), ("Título", 90), ("Detalle", 40), ("Coincide con", 35),
                                     ("Parecido %", 10), ("Archivo bajado", 40)], filas,
                      amarillas={(i, 5) for i, r in enumerate(resultados) if not r["archivo"]})
    return excel.guardar([hoja], ruta)
