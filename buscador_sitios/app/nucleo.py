"""Buscador de sitios: busca, con búsqueda tolerante, en las listas de documentos de un sitio.

Funciona SOLO (David 2026-12-10: «programas independientes»): ya trae el sitio de documentos legales de
Ibarra y él mismo baja sus listas (convenios, contratos...) a Documentos\\Buscador de sitios\\Listas\\<sitio>.
Se le puede agregar otro sitio parecido (buscadores ScriptCase) pegando su link.
Si en la PC también está el Explorador de sitios, muestra además lo que el Explorador bajó, leyendo SIN cambiar
nada cada Documentos\\Explorador de sitios\\<sitio>\\indice.sqlite:
- registros: filas de buscadores con tabla larga (convenios, contratos...) con su ficha si se bajó;
- paginas + textos: páginas y documentos guardados.

Si una fila no tiene su PDF bajado, se puede pedir SOLO ese al sitio (piezas.scriptcase).
"""
from __future__ import annotations

import datetime as dt
import hashlib
import html as html_mod
import json
import os
import re
import sqlite3
import urllib.parse
from pathlib import Path

from piezas import excel, rutas, scriptcase
from piezas.busqueda_tolerante import Buscador

EXPLORADOR = "Explorador de sitios"
IBARRA = "Documentos legales Ibarra"
_SIGM = "https://sigm2.ibarra.gob.ec/sigm8/search_ad_{}_lectura/"
CONOCIDOS = {IBARRA: [(_SIGM.format(c), n) for c, n in [
    ("convenio", "Convenios"), ("contrato", "Contratos"), ("ordenanza", "Ordenanzas"),
    ("reglamento", "Reglamentos"), ("resolucion_concejo", "Resoluciones de Concejo"),
    ("acta_concejo", "Actas de Concejo"), ("resolucion_administrativa", "Resoluciones Administrativas")]]}
DIAS_RENOVAR = 7       # las listas propias se renuevan solas al abrir si tienen más de estos días
LARGO_TEXTO = 3000     # de cada página/documento se mira el comienzo (título + primeras líneas)


def carpeta_explorador() -> Path:
    """Donde el Explorador guarda los sitios (respeta su variable EXPLORADOR_DE_SITIOS_DATOS)."""
    otra = os.environ.get("EXPLORADOR_DE_SITIOS_DATOS")
    return Path(otra) if otra else rutas.documentos() / EXPLORADOR


def carpeta_listas() -> Path:
    d = rutas.carpeta_trabajo() / "Listas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _propios() -> dict[str, list]:
    """Sitios del propio Buscador: los conocidos + los que el usuario agregó (Listas\\sitios.json)."""
    r = {k: [list(a) for a in v] for k, v in CONOCIDOS.items()}
    f = carpeta_listas() / "sitios.json"
    if f.exists():
        try:
            r.update(json.loads(f.read_text(encoding="utf-8")))
        except (OSError, ValueError):
            pass
    return r


def sitios(base: Path | None = None) -> list[dict]:
    """Sitios para buscar: [{nombre, carpeta, propio, apps, listados: [{app, nombre, guardadas, fecha}]}].
    Primero los propios (aunque su lista aún no se haya bajado), luego los del Explorador si está en la PC."""
    r = []
    for nombre, apps in _propios().items():
        carpeta = carpeta_listas() / rutas.nombre_archivo_seguro(nombre, 80)
        listados = []
        if (carpeta / "indice.sqlite").exists():
            db = _abrir(carpeta)
            try:
                listados = [{"app": a, "nombre": n, "guardadas": g, "fecha": f} for a, n, g, f in
                            _consulta(db, "SELECT app, nombre, guardadas, fecha FROM listados ORDER BY rowid")]
            finally:
                db.close()
        r.append({"nombre": nombre, "carpeta": carpeta, "propio": True, "apps": apps, "listados": listados})
    base = base or carpeta_explorador()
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
        r.append({"nombre": f"{d.name} (bajado con el Explorador)", "carpeta": d, "propio": False, "apps": [],
                  "listados": [{"app": a, "nombre": n, "guardadas": g, "fecha": ""} for a, n, g in listados]})
    return r


def viejo(s: dict, dias: int = DIAS_RENOVAR) -> bool:
    """¿Hay que bajar (o renovar) la lista de un sitio propio?"""
    if not s.get("propio"):
        return False
    if not s["listados"]:
        return True
    fechas = [l["fecha"] for l in s["listados"] if l.get("fecha")]
    try:
        return not fechas or dt.datetime.now() - dt.datetime.strptime(min(fechas), "%Y-%m-%d %H:%M") > \
            dt.timedelta(days=dias)
    except ValueError:
        return True


# ---------------------------------------------------------------------- bajar las listas (sin el Explorador)
class _Pedir:
    """Conexión simple; si el certificado del sitio falla (pasa en sitios municipales), sigue sin revisarlo:
    solo se LEE información pública."""

    def __init__(self):
        self.cli = scriptcase.Cliente()
        self.relajado = False

    def __call__(self, url, datos=None, referente=""):
        try:
            return self.cli(url, datos, referente)
        except scriptcase.ErrorSitio as e:
            if self.relajado or "CERTIFICATE" not in str(e).upper() and "SSL" not in str(e).upper():
                raise
            self.cli = scriptcase.Cliente(certificado_estricto=False)
            self.relajado = True
            return self.cli(url, datos, referente)


def _crear_indice(carpeta: Path) -> sqlite3.Connection:
    carpeta.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(str(carpeta / "indice.sqlite"))
    db.execute("CREATE TABLE IF NOT EXISTS listados (app TEXT PRIMARY KEY, nombre TEXT, total INTEGER, "
               "guardadas INTEGER, fecha TEXT)")
    db.execute("CREATE TABLE IF NOT EXISTS registros (app TEXT, clave TEXT, orden INTEGER, titulo TEXT, "
               "campos TEXT, ficha TEXT, archivo TEXT, nota TEXT, PRIMARY KEY (app, clave))")
    return db


def bajar_listas(t, s: dict, pedir=None, parar=None) -> dict:
    """Baja del sitio TODAS las filas de cada buscador del sitio propio s (1000 por pedido).
    Si un buscador falla, se queda su lista anterior. Devuelve {nombre: filas o el problema}."""
    parar = parar or (lambda: bool(getattr(t, "parar", False)))
    db = _crear_indice(s["carpeta"])
    pedir = pedir or _Pedir()
    res: dict[str, object] = {}
    try:
        for k, (app, nombre) in enumerate(s["apps"]):
            if parar():
                break
            filas_app: list[tuple] = []
            total = 0
            try:
                b = scriptcase.Buscador(app, pedir=pedir)
                for filas, total in b.paginas(parar):
                    for f in filas:
                        campos = {c: v for c, v in f.items() if not c.startswith("_")}
                        clave = hashlib.sha1(json.dumps(campos, sort_keys=True, ensure_ascii=False).encode()).hexdigest()
                        titulo = scriptcase.titulo_de(f) or next(iter(campos.values()), "")
                        filas_app.append((app, clave, len(filas_app) + 1, titulo, json.dumps(campos, ensure_ascii=False)))
                    if t is not None:
                        t.avisar(k, len(s["apps"]), f"{nombre}: {len(filas_app)} de {total}")
            except scriptcase.ErrorSitio as e:
                res[nombre] = str(e)
                continue
            if parar() or not filas_app:
                res.setdefault(nombre, "No se terminó de bajar" if filas_app else "El sitio no dio ninguna fila")
                continue
            db.execute("DELETE FROM registros WHERE app=?", (app,))
            db.executemany("INSERT OR IGNORE INTO registros (app, clave, orden, titulo, campos) VALUES (?,?,?,?,?)",
                           filas_app)
            db.execute("INSERT OR REPLACE INTO listados VALUES (?,?,?,?,?)",
                       (app, nombre, total, len(filas_app), dt.datetime.now().strftime("%Y-%m-%d %H:%M")))
            db.commit()
            res[nombre] = len(filas_app)
    finally:
        db.close()
    if t is not None:
        t.avisar(len(s["apps"]), len(s["apps"]), "Listo")
    return res


_ENLACE = re.compile(r"""<(?:a|iframe|frame)\b[^>]*?\b(?:href|src)\s*=\s*["']([^"'#]+)["'][^>]*>(.*?)(?:</a>|</iframe>|$)""",
                     re.I | re.S)


def _dominio(u: str) -> str:
    h = urllib.parse.urlsplit(u).hostname or ""
    partes = h.split(".")
    return ".".join(partes[-3:] if len(partes) > 3 and partes[-2] in ("gob", "gov", "com", "org", "edu") else
                    partes[-2:]) if not h.replace(".", "").isdigit() and h != "localhost" else "local"


def descubrir(t, link: str, pedir=None, max_paginas: int = 40) -> list[tuple[str, str]]:
    """Desde un link (la pantalla de búsqueda o la página que la muestra) encuentra los buscadores con tabla
    del sitio: [(dirección, nombre)]. Mira la página, sus marcos (iframe) y sus enlaces, 2 niveles."""
    pedir = pedir or _Pedir()
    vistos: set[str] = set()
    hallados: dict[str, str] = {}
    pendientes = [(link.strip(), "", 0)]
    dom = _dominio(link)
    while pendientes and len(vistos) < max_paginas:
        url, texto, nivel = pendientes.pop(0)
        app = scriptcase.direccion_app(url)
        if url in vistos or app in hallados:
            continue
        vistos.add(url)
        if t is not None:
            t.avisar(len(vistos), max_paginas, f"Mirando {url[:90]}  ({len(hallados)} buscadores hallados)")
        try:
            datos, tipo = pedir(url, None, url)
        except scriptcase.ErrorSitio:
            continue
        if "html" not in (tipo or "html").lower():
            continue
        pagina = scriptcase._texto(datos, tipo)
        if scriptcase.es_buscador(pagina):
            m = re.search(r"<title>(.*?)</title>", pagina, re.I | re.S)
            titulo = re.sub(r"\s+", " ", html_mod.unescape(m.group(1))).strip() if m else ""
            enlace = re.sub(r"\s+", " ", html_mod.unescape(re.sub(r"<[^>]+>", " ", texto))).strip(" -:")
            nombre = re.sub(r"^(Búsqueda|Busqueda|Buscar|Consulta)\s+(de\s+)?", "", titulo or enlace, flags=re.I)
            nombre = (nombre or app.rstrip("/").rsplit("/", 1)[-1])[:60]
            usados = set(hallados.values())
            base_n, k = nombre, 2
            while nombre in usados:
                nombre, k = f"{base_n} {k}", k + 1
            hallados[app] = nombre
            continue
        if nivel >= 2:
            continue
        for m in _ENLACE.finditer(pagina):
            u = urllib.parse.urljoin(url, html_mod.unescape(m.group(1)))
            if not u.startswith("http") or _dominio(u) != dom:
                continue
            es_marco = m.group(0)[:7].lower().startswith(("<iframe", "<frame"))
            if es_marco or re.search(r"search|busca|consulta|lectura|grid|cons_", u, re.I):
                pendientes.insert(0, (u, m.group(2) or "", nivel + 1)) if es_marco else \
                    pendientes.append((u, m.group(2) or "", nivel + 1))
    return list(hallados.items())


def agregar_sitio(nombre: str, apps: list[tuple[str, str]]) -> None:
    f = carpeta_listas() / "sitios.json"
    datos = {}
    if f.exists():
        try:
            datos = json.loads(f.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            datos = {}
    datos[nombre] = [list(a) for a in apps]
    f.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")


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
