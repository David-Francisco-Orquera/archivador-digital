"""Lógica del Explorador de sitios, SIN ventana (así se prueba con pytest).

explorar(): recorre el sitio (solo enlaces del mismo sitio), guarda páginas y documentos en
Documentos\\Explorador de sitios\\<sitio>\\ y llena un índice buscable (indice.sqlite).
buscar(): busca palabras en todo lo guardado.
exportar(): MAPA_DEL_SITIO.xlsx (amarillo = no se pudo descargar) y PARA_CLAUDE_mapa.md (resumen corto
del sitio para que Claude u otro programa sepa dónde está cada cosa sin navegar).

Nunca se fuerza un acceso: lo que el sitio no deja ver con la cuenta se anota y se sigue.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import sqlite3
import urllib.parse
import urllib.robotparser
from dataclasses import asdict, dataclass, field
from pathlib import Path

from piezas import excel, rutas, scriptcase

from . import web

ESTADOS = {"pendiente": "Pendiente", "bien": "Descargado", "error": "No se pudo", "omitido": "Omitido",
           "grande": "Muy grande", "repetido": "Repetido"}
MAX_REENTRADAS = 60    # veces que se vuelve a iniciar sesión sola en una vuelta
MAX_VARIANTES = 200   # máximo de direcciones "pagina?algo=..." por cada página


@dataclass
class Ajustes:
    inicio: str
    max_paginas: int = 500          # por vuelta (páginas + documentos)
    espera: float = 1.0             # segundos entre una descarga y otra
    max_mb: float = 50              # documentos más grandes no se bajan (se anotan)
    profundidad: int = 0            # 0 = sin límite
    documentos: bool = True         # bajar PDF, Word, Excel...
    subdominios: bool = False       # también tramites.sitio.gob.ec si se empezó en sitio.gob.ec
    solo_debajo: bool = False       # solo lo que está dentro de la carpeta de la dirección inicial
    certificado_estricto: bool = True
    respetar_robots: bool = True
    login_url: str = ""             # página con casillas de usuario y contraseña ('' = sin sesión)
    usuario: str = ""
    navegador_externo: str = ""     # "" = navegador interno; "brave", "chrome" o "edge" = el del equipo (visible)
    ver_navegador: bool = False     # mostrar la ventana del navegador mientras explora (solo para mirar)
    navegador: bool = False         # modo navegador (menús con JavaScript)
    fichas: bool = False            # buscadores con tabla larga: abrir también la ficha de cada fila (lento)
    panel: str = ""                 # si la página de entrada tiene varios paneles: su nombre (ej. SMART-GOB)
    clave: str = field(default="", repr=False)   # nunca se guarda en ajustes.json

    def guardable(self) -> dict:
        d = asdict(self)
        d.pop("clave", None)
        return d


# ------------------------------------------------------------------ carpetas
def nombre_sitio(url: str) -> str:
    return rutas.nombre_archivo_seguro(web.anfitrion(web.normalizar(url) or url) or "sitio", 80)


def carpeta_sitio(url_o_nombre: str) -> Path:
    nombre = nombre_sitio(url_o_nombre) if "://" in url_o_nombre else url_o_nombre
    d = rutas.carpeta_trabajo() / nombre
    d.mkdir(parents=True, exist_ok=True)
    return d


def sitios_guardados() -> list[dict]:
    r = []
    for d in sorted(rutas.carpeta_trabajo().iterdir()):
        if (d / "indice.sqlite").exists():
            idx = Indice(d)
            try:
                r.append({"nombre": d.name, "carpeta": d, **idx.cuentas(), "ajustes": leer_ajustes(d)})
            finally:
                idx.cerrar()
    return r


def leer_ajustes(carpeta: Path) -> dict:
    try:
        return json.loads((carpeta / "ajustes.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


# ------------------------------------------------------------------ índice
class Indice:
    def __init__(self, carpeta: Path):
        self.carpeta = Path(carpeta)
        self.db = sqlite3.connect(str(self.carpeta / "indice.sqlite"), check_same_thread=False)
        self.db.execute("""CREATE TABLE IF NOT EXISTS paginas (
            id INTEGER PRIMARY KEY AUTOINCREMENT, url TEXT UNIQUE, estado TEXT, clase TEXT, titulo TEXT,
            archivo TEXT, profundidad INTEGER, padre TEXT, texto_enlace TEXT, nota TEXT, fecha TEXT,
            bytes INTEGER DEFAULT 0)""")
        try:
            self.db.execute("CREATE VIRTUAL TABLE IF NOT EXISTS textos USING fts5(url UNINDEXED, titulo, texto, "
                            "tokenize='unicode61 remove_diacritics 2')")
            self.fts = True
        except sqlite3.OperationalError:
            self.db.execute("CREATE TABLE IF NOT EXISTS textos (url TEXT, titulo TEXT, texto TEXT)")
            self.fts = False
        self.db.execute("CREATE TABLE IF NOT EXISTS campos (url TEXT PRIMARY KEY, titulo TEXT, datos TEXT)")
        # buscadores con tabla larga (ScriptCase): cada fila de la tabla y, si se pidió, su ficha
        self.db.execute("CREATE TABLE IF NOT EXISTS listados (app TEXT PRIMARY KEY, nombre TEXT, total INTEGER, "
                        "guardadas INTEGER, fecha TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS registros (app TEXT, clave TEXT, orden INTEGER, titulo TEXT, "
                        "campos TEXT, ficha TEXT, archivo TEXT, nota TEXT, PRIMARY KEY (app, clave))")
        self.db.commit()

    def cerrar(self):
        try:
            self.db.close()
        except sqlite3.Error:
            pass

    def agregar(self, url, profundidad, padre="", texto_enlace="", clase="pagina") -> bool:
        c = self.db.execute("INSERT OR IGNORE INTO paginas (url, estado, clase, profundidad, padre, texto_enlace) "
                            "VALUES (?, 'pendiente', ?, ?, ?, ?)", (url, clase, profundidad, padre, texto_enlace))
        return c.rowcount > 0

    def siguiente(self):
        return self.db.execute("SELECT url, profundidad, clase, texto_enlace FROM paginas WHERE estado='pendiente' "
                               "ORDER BY profundidad, id LIMIT 1").fetchone()

    def marcar(self, url, estado, titulo="", archivo="", nota="", bytes_=0, clase=None):
        self.db.execute("UPDATE paginas SET estado=?, titulo=?, archivo=?, nota=?, fecha=?, bytes=?, "
                        "clase=COALESCE(?, clase) WHERE url=?",
                        (estado, titulo, archivo, nota, dt.datetime.now().strftime("%Y-%m-%d %H:%M"), bytes_,
                         clase, url))

    def guardar_texto(self, url, titulo, texto):
        self.db.execute("DELETE FROM textos WHERE url=?", (url,))
        self.db.execute("INSERT INTO textos (url, titulo, texto) VALUES (?, ?, ?)", (url, titulo, texto))

    def confirmar(self):
        self.db.commit()

    def guardar_campos(self, url, titulo, datos: dict):
        """Cuadros para llenar, botones y tablas de una pantalla (modo navegador). También van al buscador."""
        self.db.execute("INSERT OR REPLACE INTO campos (url, titulo, datos) VALUES (?, ?, ?)",
                        (url, titulo, json.dumps(datos, ensure_ascii=False)))
        extra = resumen_campos(datos)
        if extra:
            fila = self.db.execute("SELECT texto FROM textos WHERE url=?", (url,)).fetchone()
            if fila is not None:
                self.db.execute("DELETE FROM textos WHERE url=?", (url,))
                self.db.execute("INSERT INTO textos (url, titulo, texto) VALUES (?, ?, ?)",
                                (url, titulo, (fila[0] or "") + "\n\n[CAMPOS Y BOTONES]\n" + extra))

    def todos_campos(self) -> list[dict]:
        try:
            return [{"url": u, "titulo": t, **json.loads(d)} for u, t, d in
                    self.db.execute("SELECT url, titulo, datos FROM campos ORDER BY rowid")]
        except (sqlite3.Error, ValueError):
            return []

    def guardar_registro(self, app, clave, orden, titulo, campos: dict):
        self.db.execute("INSERT INTO registros (app, clave, orden, titulo, campos) VALUES (?,?,?,?,?) "
                        "ON CONFLICT(app, clave) DO UPDATE SET orden=excluded.orden, titulo=excluded.titulo, "
                        "campos=excluded.campos", (app, clave, orden, titulo, json.dumps(campos, ensure_ascii=False)))

    def tiene_ficha(self, app, clave) -> bool:
        r = self.db.execute("SELECT ficha FROM registros WHERE app=? AND clave=?", (app, clave)).fetchone()
        return bool(r and r[0])

    def guardar_ficha(self, app, clave, campos: list, archivo="", nota=""):
        self.db.execute("UPDATE registros SET ficha=?, archivo=?, nota=? WHERE app=? AND clave=?",
                        (json.dumps(campos, ensure_ascii=False), archivo, nota, app, clave))

    def guardar_listado(self, app, nombre, total, guardadas):
        self.db.execute("INSERT OR REPLACE INTO listados VALUES (?,?,?,?,?)",
                        (app, nombre, total, guardadas, dt.datetime.now().strftime("%Y-%m-%d %H:%M")))

    def listados(self) -> list[dict]:
        c = ("app", "nombre", "total", "guardadas", "fecha")
        return [dict(zip(c, r)) for r in self.db.execute("SELECT * FROM listados ORDER BY nombre")]

    def registros(self, app) -> list[dict]:
        c = ("titulo", "campos", "ficha", "archivo", "nota")
        r = []
        for fila in self.db.execute("SELECT titulo, campos, ficha, archivo, nota FROM registros WHERE app=? "
                                    "ORDER BY orden", (app,)):
            d = dict(zip(c, fila))
            d["campos"] = json.loads(d["campos"] or "{}")
            d["ficha"] = json.loads(d["ficha"]) if d["ficha"] else []
            r.append(d)
        return r

    def reiniciar(self):
        self.db.execute("DELETE FROM paginas")
        self.db.execute("DELETE FROM textos")
        self.db.execute("DELETE FROM campos")
        self.db.execute("DELETE FROM registros")
        self.db.execute("DELETE FROM listados")
        self.db.commit()

    def cuentas(self) -> dict:
        r = dict(self.db.execute("SELECT estado, COUNT(*) FROM paginas GROUP BY estado").fetchall())
        docs = self.db.execute("SELECT COUNT(*) FROM paginas WHERE clase='documento' AND estado='bien'").fetchone()[0]
        return {"bien": r.get("bien", 0), "pendiente": r.get("pendiente", 0), "documentos": docs,
                "problemas": r.get("error", 0) + r.get("grande", 0), "omitido": r.get("omitido", 0)}

    def filas(self) -> list[dict]:
        cols = ["url", "estado", "clase", "titulo", "archivo", "profundidad", "padre", "texto_enlace", "nota",
                "fecha", "bytes"]
        return [dict(zip(cols, f)) for f in self.db.execute(f"SELECT {', '.join(cols)} FROM paginas ORDER BY id")]


def _sesion_perdida(final: str, pag, login_url: str) -> bool:
    """¿El sitio nos mandó a la página de entrada (o dijo que la sesión terminó)?"""
    if pag.pide_clave():
        return True
    if login_url and web.normalizar(final) == web.normalizar(login_url):
        return True
    t = (pag.titulo + " " + pag.texto[:600]).lower()
    return bool(re.search(r"viewexpired|view expired|sesi[oó]n (ha )?(expir|caduc|termin|finaliz)|su sesi[oó]n|"
                          r"session (has )?expired|tiempo de sesi[oó]n", t))


# ------------------------------------------------------------------ leer documentos bajados
def texto_documento(ruta: Path) -> tuple[str, str]:
    """(texto para buscar, nota). Los escaneados no se leen (sin OCR): se buscan solo por el nombre."""
    ext = ruta.suffix.lower()
    try:
        if ext == ".pdf":
            import pymupdf
            with pymupdf.open(str(ruta)) as pdf:
                hojas = [p.get_text() for p in pdf]
            texto = "\n".join(hojas)
            if len(texto.strip()) < 40 * max(1, len(hojas)):
                return texto, "PDF escaneado: su contenido no se puede buscar (solo el nombre)"
            return texto, ""
        if ext in (".docx", ".docm"):
            from piezas.leer_documentos import texto_docx
            return texto_docx(ruta), ""
        if ext in (".xlsx", ".xlsm"):
            from openpyxl import load_workbook
            wb = load_workbook(str(ruta), read_only=True, data_only=True)
            try:
                lineas = []
                for ws in wb.worksheets:
                    lineas.append(f"[{ws.title}]")
                    for fila in ws.iter_rows(values_only=True):
                        v = [str(x) for x in fila if x not in (None, "")]
                        if v:
                            lineas.append(" | ".join(v))
                        if len(lineas) > 20000:
                            break
                return "\n".join(lineas), ""
            finally:
                wb.close()
        if ext in (".txt", ".csv"):
            return web.decodificar(ruta.read_bytes()[:5_000_000], ""), ""
    except Exception as e:  # noqa: BLE001
        return "", f"Se guardó, pero no se pudo leer su texto ({e})"
    return "", "Se guardó; su contenido no se puede buscar (solo el nombre)"


def _archivo_pagina(url: str) -> str:
    p = urllib.parse.urlsplit(url)
    base = (p.path.strip("/").replace("/", "_") or "inicio") + (("_" + p.query) if p.query else "")
    base = rutas.nombre_archivo_seguro(base, 70).replace(" ", "_")
    return f"{base}_{hashlib.sha1(url.encode()).hexdigest()[:8]}.html"


def _archivo_documento(carpeta: Path, url: str, nombre: str, ext: str) -> Path:
    if not nombre:
        nombre = urllib.parse.unquote(urllib.parse.urlsplit(url).path.rstrip("/").split("/")[-1]) or "documento"
    nombre = rutas.nombre_archivo_seguro(nombre, 100)
    if not Path(nombre).suffix and ext:
        nombre += ext
    destino = carpeta / nombre
    if destino.exists():
        destino = carpeta / f"{destino.stem}_{hashlib.sha1(url.encode()).hexdigest()[:6]}{destino.suffix}"
    return destino


# ------------------------------------------------------------------ explorar
class Explorador:
    def __init__(self, aj: Ajustes, t=None):
        aj.inicio = web.normalizar(aj.inicio if "://" in aj.inicio else "https://" + aj.inicio)
        if not aj.inicio:
            raise ValueError("La dirección del sitio no es válida.")
        if aj.login_url:
            aj.login_url = web.normalizar(aj.login_url if "://" in aj.login_url else "https://" + aj.login_url)
        self.aj, self.t = aj, t
        self.carpeta = carpeta_sitio(aj.inicio)
        (self.carpeta / "paginas").mkdir(exist_ok=True)
        (self.carpeta / "documentos").mkdir(exist_ok=True)
        self.idx = Indice(self.carpeta)
        self.cli = web.Cliente(aj.espera, aj.max_mb, aj.certificado_estricto)
        self.cli.parar = self.parar
        self.robots = None
        self.con_sesion = False
        self.reentradas = 0          # veces que el sitio sacó la sesión y se volvió a entrar solo
        self.fallos_seguidos = 0     # intentos seguidos de volver a entrar que no funcionaron
        self.mensajes: list[str] = []
        base = urllib.parse.urlsplit(aj.inicio).path
        self.variantes: dict[str, set] = {}   # misma página con muchas ?consultas (calendarios infinitos)
        self.prefijo = base if base.endswith("/") else base.rsplit("/", 1)[0] + "/"
        # otros servidores del mismo dominio cuyo contenido viene METIDO en una página (iframe), p. ej.
        # www.ibarra.gob.ec muestra el buscador de sigm2.ibarra.gob.ec: se siguen como parte del sitio
        self.hosts_extra: dict[str, str] = {}   # servidor → carpeta (para «solo dentro de la carpeta»)
        self.hechas = 0

    def parar(self) -> bool:
        """t.parar = se cierra el programa; t.detener = botón Detener (igual guarda el mapa)."""
        return bool(self.t is not None and (getattr(self.t, "parar", False) or getattr(self.t, "detener", False)))

    def avisar(self, i, n, texto):
        if self.t is not None:
            self.t.avisar(i, n, texto)

    # ---------------------------------------------- reglas
    def _host(self, url: str) -> str:
        return (urllib.parse.urlsplit(url).hostname or "").lower()

    def agregar_marco(self, url: str) -> None:
        """Un iframe de otro servidor del MISMO dominio: su servidor pasa a ser parte del sitio."""
        h = self._host(url)
        # (aunque «subdominios» esté marcado: el marco es parte de la página pedida y se recorre con SU carpeta)
        if h and h not in self.hosts_extra and h != self._host(self.aj.inicio):
            partes = [x for x in urllib.parse.urlsplit(url).path.split("/") if x]
            self.hosts_extra[h] = "/" + partes[0] + "/" if len(partes) > 1 else "/"

    def del_sitio(self, url: str) -> bool:
        """Del sitio pedido, o de un servidor del mismo dominio que viene metido en él (marco)."""
        return web.mismo_sitio(url, self.aj.inicio, self.aj.subdominios) or self._host(url) in self.hosts_extra

    def se_sigue(self, url: str, texto: str = "") -> bool:
        extra = self._host(url) in self.hosts_extra
        if not self.del_sitio(url):
            return False
        if web.es_peligroso(url, texto):
            return False
        if self.aj.login_url and url == self.aj.login_url:
            return False
        if web.extension(url) in web.NO_SEGUIR:
            return False
        if web.extension(url) in web.DOCUMENTOS and not self.aj.documentos:
            return False
        p = urllib.parse.urlsplit(url)
        if p.query:
            clave = p.netloc + p.path
            vistas = self.variantes.setdefault(clave, set())
            if url not in vistas and len(vistas) >= MAX_VARIANTES:
                return False
            vistas.add(url)
        if self.aj.solo_debajo and web.extension(url) not in web.DOCUMENTOS:
            prefijo = self.hosts_extra[self._host(url)] if extra else self.prefijo
            if not urllib.parse.urlsplit(url).path.startswith(prefijo):
                return False
        return True

    def _cargar_robots(self):
        if not self.aj.respetar_robots:
            return
        p = urllib.parse.urlsplit(self.aj.inicio)
        r = self.cli.pedir(f"{p.scheme}://{p.netloc}/robots.txt")
        if r.error or "html" in r.tipo.lower():
            return
        rp = urllib.robotparser.RobotFileParser()
        rp.parse(web.decodificar(r.datos, r.tipo).splitlines())
        self.robots = rp

    def permitido_robots(self, url: str) -> bool:
        if self.robots is None:
            return True
        try:
            return self.robots.can_fetch("ExploradorSitios", url)
        except Exception:  # noqa: BLE001
            return True

    def _sesion(self) -> tuple[bool, str]:
        if not (self.aj.login_url and self.aj.usuario):
            return True, ""
        bien, msg = self.cli.iniciar_sesion(self.aj.login_url, self.aj.usuario, self.aj.clave, self.aj.panel)
        self.con_sesion = bien
        return bien, msg

    def _volver_a_entrar(self) -> bool:
        """El sitio sacó la sesión: se entra otra vez (máx. 60 veces por vuelta; si falla 3 veces seguidas
        deja de intentar para no insistir con la clave). Nunca detiene el recorrido."""
        if self.reentradas >= MAX_REENTRADAS or self.fallos_seguidos >= 3:
            return False
        bien = self._sesion()[0]
        if bien:
            self.reentradas += 1
            self.fallos_seguidos = 0
        else:
            self.fallos_seguidos += 1
        return bien

    # ---------------------------------------------- recorrido
    def correr(self, continuar: bool = True) -> dict:
        (self.carpeta / "ajustes.json").write_text(json.dumps(self.aj.guardable(), ensure_ascii=False, indent=2),
                                                    encoding="utf-8")
        if not continuar:
            self.idx.reiniciar()
        else:   # lo que falló porque el sitio sacó la sesión se vuelve a intentar
            self.idx.db.execute("UPDATE paginas SET estado='pendiente' WHERE estado='error' "
                                "AND nota LIKE 'El sitio pidió iniciar sesión%'")
            for (u,) in self.idx.db.execute("SELECT url FROM paginas WHERE texto_enlace='(marco)'").fetchall():
                self.agregar_marco(u)
            if self.aj.fichas:   # buscadores con filas sin ficha todavía: se vuelven a pasar
                self.idx.db.execute("UPDATE paginas SET estado='pendiente' WHERE url IN "
                                    "(SELECT DISTINCT app FROM registros WHERE ficha IS NULL)")
        self.idx.agregar(self.aj.inicio, 0, "", "Inicio")
        self.idx.confirmar()
        self.avisar(0, self.aj.max_paginas, "Conectando...")
        bien, msg = self._sesion()
        if not bien:
            if self.cli.diagnostico_login:   # cómo es la página de entrada (sin datos secretos), para poder ayudar
                (self.carpeta / "login_diagnostico.txt").write_text(
                    self.cli.diagnostico_login + "\n\nRespuesta del sitio (recorte):\n"
                    + re.sub(r"\s+", " ", self.cli.ultima_respuesta_login)[:1500], encoding="utf-8")
            self.idx.cerrar()
            return {"error": "No se pudo iniciar sesión: " + msg, "carpeta": self.carpeta}
        if msg:
            self.mensajes.append(msg)
        self._cargar_robots()
        hechas = 0
        try:
            while self.hechas < self.aj.max_paginas and not self.parar():
                sig = self.idx.siguiente()
                if not sig:
                    break
                url, prof, clase, texto_enlace = sig
                hechas += 1
                self.hechas += 1
                self.avisar(self.hechas, self.aj.max_paginas, url)
                try:
                    self.procesar(url, prof, clase, texto_enlace)
                except Exception as e:  # noqa: BLE001  (una página rara nunca detiene todo el recorrido)
                    self.idx.marcar(url, "error", nota=f"No se pudo procesar ({e})")
                self.idx.confirmar()
        finally:
            self.idx.confirmar()
        if self.reentradas:
            self.mensajes.append(f"El sitio cerró la sesión {self.reentradas} "
                                 f"vez{'es' if self.reentradas != 1 else ''}; el programa volvió a entrar solo.")
        if self.fallos_seguidos >= 3:
            self.mensajes.append("El sitio siguió cerrando la sesión y no se pudo volver a entrar: esas páginas "
                                 "quedaron anotadas. Use «Continuar donde quedó» para reintentarlas.")
        resumen = {"carpeta": self.carpeta, "hechas": self.hechas, "detenido": self.parar(), **self.idx.cuentas(),
                   "mensajes": self.mensajes}
        try:
            resumen.update(exportar(self.carpeta, self.idx))
        finally:
            self.idx.cerrar()
        return resumen

    def procesar(self, url: str, prof: int, clase: str, texto_enlace: str, reintento: bool = False) -> None:
        if not self.permitido_robots(url):
            self.idx.marcar(url, "omitido", nota="El sitio pide que los programas no revisen esta parte (robots.txt)")
            return
        r = self.cli.pedir(url)
        if r.error == "Detenido":
            return  # queda pendiente para la próxima vuelta
        if r.error:
            nota = r.error
            if r.codigo in (401, 403) and self.con_sesion:
                nota += ": esta cuenta no tiene acceso"
            self.idx.marcar(url, "error", nota=nota)
            return
        if r.demasiado_grande:
            self.idx.marcar(url, "grande", titulo=r.nombre or texto_enlace,
                            nota=f"Más de {self.aj.max_mb:g} MB: no se bajó (descárguelo a mano si lo necesita)")
            return
        final = web.normalizar(r.url) or url
        if final != url and not self.del_sitio(final):
            self.idx.marcar(url, "omitido", nota=f"Lleva a otro sitio: {final}")
            return
        tipo = r.tipo.split(";")[0].strip().lower()
        ext = web.TIPOS_DOC.get(tipo) or (web.extension(final) if web.extension(final) in web.DOCUMENTOS else "")
        if "html" in tipo or (not ext and tipo in ("", "text/xml", "application/xhtml+xml")):
            self._pagina(url, final, prof, r, reintento, texto_enlace, clase)
        elif ext:
            self._documento(url, r, ext, texto_enlace)
        else:
            self.idx.marcar(url, "omitido", nota=f"Tipo de archivo que no se guarda ({tipo or 'desconocido'})")
        if final != url:
            self.idx.agregar(final, prof, url, texto_enlace)
            self.idx.db.execute("UPDATE paginas SET estado='repetido', nota=? WHERE url=? AND estado='pendiente'",
                                (f"Es la misma que {url}", final))

    def _pagina(self, url, final, prof, r, reintento, texto_enlace, clase="pagina"):
        html = web.decodificar(r.datos, r.tipo)
        pag = web.leer_html(html, final)
        if self.con_sesion and url != self.aj.login_url and _sesion_perdida(final, pag, self.aj.login_url):
            # el sitio sacó la sesión: se vuelve a entrar y se reintenta esta página UNA vez; si no se puede,
            # se anota y el recorrido sigue
            if not reintento and self._volver_a_entrar():
                return self.procesar(url, prof, clase, texto_enlace, reintento=True)
            self.idx.marcar(url, "error", nota="El sitio pidió iniciar sesión otra vez y no se pudo entrar de "
                                               "nuevo (o esta cuenta no tiene acceso). Se reintenta con «Continuar».")
            return
        titulo = pag.titulo or texto_enlace or final
        nombre = _archivo_pagina(url)
        base = f'<base href="{final}">'
        guardado = re.sub(r"(<head[^>]*>)", r"\1" + base, html, count=1, flags=re.I) if re.search(
            r"<head[^>]*>", html, re.I) else base + html
        (self.carpeta / "paginas" / nombre).write_text(guardado, encoding="utf-8", errors="replace")
        nota = ""
        if len(pag.texto) < 150 and pag.scripts >= 3 and len(pag.enlaces) < 3:
            nota = "Página armada con JavaScript: casi no tiene texto para este programa"
        nuevos = 0
        limite = self.aj.profundidad
        for u in pag.marcos:   # lo que viene metido en la página es parte de ella: mismo nivel
            if web.mismo_dominio(u, final) and not web.es_peligroso(u):
                self.agregar_marco(u)
                if self.se_sigue(u) and self.idx.agregar(u, prof, url, "(marco)"):
                    nuevos += 1
        if scriptcase.es_buscador(html):
            nota = self._listado(url, final, titulo)
        # lo que vino metido en la página pedida (iframe) es lo importante: sus enlaces internos van primero
        dentro_marco = self._host(final) in self.hosts_extra
        for u, txt in pag.enlaces:
            nivel = prof if dentro_marco and self._host(u) == self._host(final) else prof + 1
            if (limite and nivel > limite) or not self.se_sigue(u, txt):
                continue
            es_doc = web.extension(u) in web.DOCUMENTOS
            if self.idx.agregar(u, nivel, url, txt[:200], "documento" if es_doc else "pagina"):
                nuevos += 1
        self.idx.guardar_texto(url, titulo, pag.texto)
        self.idx.marcar(url, "bien", titulo=titulo[:300], archivo=f"paginas/{nombre}", nota=nota,
                        bytes_=len(r.datos), clase="pagina")

    # ---------------------------------------------- buscadores con tabla larga (ScriptCase)
    def _pedir_sc(self, url, datos, referente):
        r = self.cli.pedir(url, datos, referente=referente)
        if r.error:
            raise scriptcase.ErrorSitio(r.error)
        if r.demasiado_grande:
            raise scriptcase.ErrorSitio(f"Más de {self.aj.max_mb:g} MB: no se bajó")
        return r.datos, r.tipo

    def _listado(self, url: str, final: str, titulo: str) -> str:
        """Pantalla de búsqueda con tabla: se busca con todo vacío, se recorren TODAS las páginas y se guarda
        cada fila (y su ficha y PDF si se pidió). Devuelve la nota para el mapa."""
        b = scriptcase.Buscador(final, pedir=self._pedir_sc)
        nombre = rutas.nombre_archivo_seguro(re.sub(r"^\W+", "", titulo) or b.app.rstrip("/").rsplit("/", 1)[-1], 80)
        usados = {l["nombre"] for l in self.idx.listados() if l["app"] != url}
        if nombre in usados:
            nombre = rutas.nombre_archivo_seguro(f"{nombre} - {b.app.rstrip('/').rsplit('/', 1)[-1]}", 100)
        carpeta_docs = self.carpeta / "documentos" / nombre
        orden = total = fichas = 0
        problemas: list[str] = []
        try:
            for filas, total in b.paginas(self.parar):
                for f in filas:
                    orden += 1
                    campos = {k: v for k, v in f.items() if not k.startswith("_")}
                    clave = hashlib.sha1(json.dumps(campos, sort_keys=True, ensure_ascii=False).encode()).hexdigest()
                    f["_clave"] = clave
                    self.idx.guardar_registro(url, clave, orden, scriptcase.titulo_de(f) or next(
                        iter(campos.values()), ""), campos)
                self.idx.confirmar()
                self.avisar(self.hechas, self.aj.max_paginas, f"{nombre}: {orden} de {total} filas")
                if self.aj.fichas:
                    fichas += self._fichas(b, url, filas, carpeta_docs, problemas)
        except scriptcase.ErrorSitio as e:
            problemas.append(str(e))
        self.idx.guardar_listado(url, nombre, total, orden)
        self.idx.confirmar()
        nota = f"Buscador con tabla: {orden} de {total} filas guardadas"
        if self.aj.fichas:
            nota += f", {fichas} fichas nuevas en esta vuelta"
        if problemas:
            nota += f". Problemas: {problemas[0]}" + (f" (y {len(problemas) - 1} más)" if len(problemas) > 1 else "")
        return nota

    def _fichas(self, b, app, filas, carpeta_docs, problemas) -> int:
        hechas = 0
        for f in filas:
            if self.parar() or self.hechas >= self.aj.max_paginas:
                break
            if "_ficha" not in f or self.idx.tiene_ficha(app, f["_clave"]):
                continue
            self.hechas += 1
            archivo, nota = "", ""
            try:
                ficha = b.ficha(f)
                if self.aj.documentos and ficha.pdf:
                    base = Path(ficha.archivo).stem if ficha.archivo else ficha.titulo[:120]
                    nombre = rutas.nombre_archivo_seguro(base, 150)
                    if any(carpeta_docs.glob(nombre + ".*")):
                        nombre += " - " + f["_clave"][:6]
                    try:
                        ruta = b.bajar(ficha, carpeta_docs, nombre)
                        archivo = str(ruta.relative_to(self.carpeta)).replace("\\", "/")
                    except scriptcase.ErrorSitio as e:
                        nota = f"PDF: {e}"
                self.idx.guardar_ficha(app, f["_clave"], ficha.campos, archivo, nota)
                hechas += 1
            except scriptcase.ErrorSitio as e:
                problemas.append(str(e))
            self.idx.confirmar()
            self.avisar(self.hechas, self.aj.max_paginas, f"Ficha: {scriptcase.titulo_de(f)[:80]}")
        return hechas

    def _documento(self, url, r, ext, texto_enlace):
        if not self.aj.documentos:
            self.idx.marcar(url, "omitido", nota="No se bajan documentos (opción apagada)")
            return
        destino = _archivo_documento(self.carpeta / "documentos", url, r.nombre, ext)
        destino.write_bytes(r.datos)
        texto, nota = texto_documento(destino)
        titulo = (texto_enlace or destino.name)[:300]
        self.idx.guardar_texto(url, f"{titulo} {destino.name}", texto)
        self.idx.marcar(url, "bien", titulo=titulo, archivo=f"documentos/{destino.name}", nota=nota,
                        bytes_=len(r.datos), clase="documento")


def explorar(t, aj: Ajustes, continuar: bool = True) -> dict:
    """Corre en segundo plano (t = Trabajador con .parar y .avisar)."""
    return Explorador(aj, t).correr(continuar)


# ------------------------------------------------------------------ buscar
def _consulta_fts(texto: str) -> str:
    palabras = re.findall(r"\w+", texto, re.UNICODE)
    return " ".join(f'"{p}"*' for p in palabras)


def buscar(carpeta: Path, texto: str, limite: int = 300) -> list[dict]:
    """Páginas y documentos donde aparecen TODAS las palabras (sin importar tildes ni mayúsculas)."""
    texto = (texto or "").strip()
    if not texto:
        return []
    idx = Indice(Path(carpeta))
    try:
        if idx.fts:
            q = _consulta_fts(texto)
            if not q:
                return []
            filas = idx.db.execute(
                "SELECT t.url, p.titulo, p.clase, p.archivo, snippet(textos, 2, '«', '»', ' … ', 14), "
                "bm25(textos, 0, 8, 1) AS orden FROM textos t JOIN paginas p ON p.url = t.url "
                "WHERE textos MATCH ? ORDER BY orden LIMIT ?", (q, limite)).fetchall()
        else:
            cond = " AND ".join(["(t.titulo || ' ' || t.texto) LIKE ?"] * len(texto.split()))
            filas = idx.db.execute(
                f"SELECT t.url, p.titulo, p.clase, p.archivo, substr(t.texto, 1, 200), 0 FROM textos t "
                f"JOIN paginas p ON p.url = t.url WHERE {cond} LIMIT ?",
                [f"%{w}%" for w in texto.split()] + [limite]).fetchall()
    finally:
        idx.cerrar()
    return [{"url": u, "titulo": ti, "clase": c, "archivo": a,
             "fragmento": re.sub(r"\s+", " ", f or "").strip()} for u, ti, c, a, f, _ in filas]


# ------------------------------------------------------------------ exportar
def _seccion(url: str) -> str:
    partes = [x for x in urllib.parse.urlsplit(url).path.split("/") if x]
    return "/" + partes[0] if len(partes) > 1 else "/ (inicio)"


CLASES_BOTON = {"confirmar": "pide permiso (editar/iniciar/nuevo)", "descargar": "descargar/exportar",
                "ver": "ver/buscar", "peligro": "nunca se toca", "otro": "otro"}


def resumen_campos(d: dict) -> str:
    """Texto corto de los campos/botones/tablas de una pantalla."""
    L = []
    for c in d.get("campos", []):
        ops = f" (opciones: {', '.join(c['ops'][:12])})" if c.get("ops") else ""
        L.append(f"- Campo «{c.get('n', '')}» [{c.get('tipo', '')}{', obligatorio' if c.get('obligatorio') else ''}]{ops}")
    for b in d.get("botones", []):
        veces = f" ×{b['veces']}" if b.get("veces", 1) > 1 else ""
        L.append(f"- Botón «{b.get('n', '')}»{veces} [{CLASES_BOTON.get(b.get('clase'), b.get('clase'))}]")
    for t in d.get("tablas", []):
        L.append(f"- Tabla: columnas {', '.join(t.get('columnas', [])[:15]) or '(sin títulos)'}; "
                 f"{t.get('filas', 0)} filas a la vista{('; ' + t['total']) if t.get('total') else ''}"
                 f"{'; con filtros por columna' if t.get('filtros') else ''}")
    if d.get("pestanas"):
        L.append(f"- Pestañas: {', '.join(d['pestanas'][:20])}")
    return "\n".join(L)


def exportar(carpeta: Path, idx: Indice | None = None) -> dict:
    propio = idx is None
    idx = idx or Indice(carpeta)
    try:
        filas = idx.filas()
        campos = idx.todos_campos()
        listados = [(l, idx.registros(l["app"])) for l in idx.listados()]
    finally:
        if propio:
            idx.cerrar()
    aj = leer_ajustes(carpeta)
    hojas = []
    cols = [("Título", 45), ("Dirección", 60), ("Archivo guardado", 40), ("Sección", 18), ("Nivel", 7),
            ("Viene de", 45), ("Nota", 45)]
    for nombre, clase in (("Páginas", "pagina"), ("Documentos", "documento")):
        sel = [f for f in filas if f["clase"] == clase and f["estado"] == "bien"]
        datos = [[f["titulo"], f["url"], f["archivo"], _seccion(f["url"]), f["profundidad"], f["padre"], f["nota"]]
                 for f in sel]
        amar = {(i, 6) for i, f in enumerate(sel) if f["nota"]}
        hojas.append(excel.Hoja(nombre, cols, datos, amarillas=amar))
    prob = [f for f in filas if f["estado"] in ("error", "grande", "omitido")]
    hojas.append(excel.Hoja("No descargado", [("Dirección", 60), ("Estado", 14), ("Motivo", 55),
                                               ("Texto del enlace", 35), ("Viene de", 45)],
                            [[f["url"], ESTADOS.get(f["estado"], f["estado"]), f["nota"], f["texto_enlace"],
                              f["padre"]] for f in prob],
                            amarillas={(i, 2) for i, f in enumerate(prob) if f["estado"] != "omitido"}))
    pend = [f for f in filas if f["estado"] == "pendiente"]
    if pend:
        hojas.append(excel.Hoja("Falta revisar", [("Dirección", 60), ("Texto del enlace", 40), ("Nivel", 7)],
                                [[f["url"], f["texto_enlace"], f["profundidad"]] for f in pend]))
    if campos:
        datos = []
        for c in campos:
            for x in c.get("campos", []):
                datos.append([c["titulo"], "Campo", x.get("n", ""), x.get("tipo", "") + (" (obligatorio)" if x.get("obligatorio") else ""),
                              ", ".join(x.get("ops", [])[:25]), c["url"]])
            for b in c.get("botones", []):
                datos.append([c["titulo"], "Botón", b.get("n", ""), CLASES_BOTON.get(b.get("clase"), b.get("clase")),
                              f"aparece {b.get('veces', 1)} vez/veces", c["url"]])
            for t in c.get("tablas", []):
                datos.append([c["titulo"], "Tabla", ", ".join(t.get("columnas", [])[:20]), t.get("total", ""),
                              f"{t.get('filas', 0)} filas a la vista" + ("; filtros por columna" if t.get("filtros") else ""),
                              c["url"]])
        hojas.append(excel.Hoja("Campos y botones", [("Pantalla", 40), ("Qué es", 10), ("Nombre", 40), ("Tipo", 30),
                                                      ("Opciones / detalle", 60), ("Dirección", 60)], datos))
    archivos_listado = exportar_listados(carpeta, listados)
    if listados:
        hojas.append(excel.Hoja("Buscadores con tabla", [("Buscador", 40), ("Filas guardadas", 12), ("Total en el sitio", 12),
                                                        ("Con ficha", 10), ("Excel con todas las filas", 50),
                                                        ("Dirección", 60)],
                                [[l["nombre"], l["guardadas"], l["total"], sum(1 for r in regs if r["ficha"]),
                                  str(archivos_listado.get(l["app"], "")), l["app"]] for l, regs in listados],
                                amarillas={(i, 1) for i, (l, _) in enumerate(listados) if l["guardadas"] < l["total"]}))
    xlsx = carpeta / "MAPA_DEL_SITIO.xlsx"
    try:
        excel.guardar(hojas, xlsx)
    except PermissionError:
        xlsx = carpeta / f"MAPA_DEL_SITIO {dt.datetime.now():%H%M%S}.xlsx"
        excel.guardar(hojas, xlsx)
    md = carpeta / "PARA_CLAUDE_mapa.md"
    md.write_text(texto_para_claude(filas, aj, carpeta, campos), encoding="utf-8")
    return {"excel": xlsx, "resumen": md}


def exportar_listados(carpeta: Path, listados: list) -> dict:
    """Un Excel por buscador con tabla: listados\\<nombre>.xlsx con todas las filas (+ ficha y archivo)."""
    hechos = {}
    if not listados:
        return hechos
    d = carpeta / "listados"
    d.mkdir(exist_ok=True)
    for l, regs in listados:
        claves = list(dict.fromkeys(k for r in regs for k in r["campos"]))
        etiquetas = list(dict.fromkeys(e for r in regs for e, _ in r["ficha"]))
        cols = [(scriptcase.nombre_campo(k), 60 if "titulo" in k else 18) for k in claves]
        cols += [(f"Ficha: {e}", 22) for e in etiquetas] + [("Archivo bajado", 40), ("Nota", 30)]
        datos = []
        for r in regs:
            ficha = dict(r["ficha"])
            datos.append([r["campos"].get(k, "") for k in claves] + [ficha.get(e, "") for e in etiquetas]
                         + [r["archivo"] or "", r["nota"] or ""])
        ruta = d / f"{l['nombre']}.xlsx"
        try:
            excel.guardar([excel.Hoja("Filas", cols, datos)], ruta)
        except PermissionError:
            ruta = d / f"{l['nombre']} {dt.datetime.now():%H%M%S}.xlsx"
            excel.guardar([excel.Hoja("Filas", cols, datos)], ruta)
        hechos[l["app"]] = ruta.relative_to(carpeta)
    return hechos


def texto_para_claude(filas: list[dict], aj: dict, carpeta: Path, campos: list[dict] | None = None) -> str:
    """Mapa corto del sitio: secciones, páginas (título + dirección) y documentos. Sin el texto completo."""
    bien = [f for f in filas if f["estado"] == "bien"]
    pags = [f for f in bien if f["clase"] == "pagina"]
    docs = [f for f in bien if f["clase"] == "documento"]
    prob = [f for f in filas if f["estado"] in ("error", "grande")]
    L = [f"# Mapa del sitio {aj.get('inicio', carpeta.name)}",
         "",
         f"Explorado: {dt.datetime.now():%Y-%m-%d %H:%M} con Explorador de sitios. "
         f"{len(pags)} páginas, {len(docs)} documentos, {len(prob)} sin acceso o muy grandes, "
         f"{sum(f['estado'] == 'pendiente' for f in filas)} pendientes."
         + (" Con sesión iniciada." if aj.get("login_url") else ""),
         "",
         f"Carpeta local: `{carpeta}` (páginas en `paginas/`, documentos en `documentos/`, "
         "buscador de texto completo en `indice.sqlite`, tabla `textos` FTS5).",
         "Para buscar sin navegar: abra el programa > pestaña Buscar, o consulte `indice.sqlite`.",
         "", "## Páginas por sección", ""]
    secciones: dict[str, list[dict]] = {}
    for f in pags:
        secciones.setdefault(_seccion(f["url"]), []).append(f)
    for sec in sorted(secciones):
        L.append(f"### {sec}")
        for f in secciones[sec][:400]:
            extra = f" _(nota: {f['nota']})_" if f["nota"] else ""
            L.append(f"- {f['titulo'][:120]} — {f['url']}{extra}")
        if len(secciones[sec]) > 400:
            L.append(f"- … y {len(secciones[sec]) - 400} más (ver MAPA_DEL_SITIO.xlsx)")
        L.append("")
    if docs:
        L += ["## Documentos", ""]
        for f in docs[:1500]:
            L.append(f"- {f['titulo'][:120]} — `{f['archivo']}` — {f['url']}")
        L.append("")
    if campos:
        L += ["## Pantallas con cuadros para llenar, botones y tablas", "",
              "Lo que se puede llenar, buscar o descargar en cada pantalla (el programa no llenó ni guardó nada).", ""]
        for c in [c for c in campos if resumen_campos(c)][:300]:
            L.append(f"### {c['titulo'][:120]}")
            L.append(f"Dirección: {c['url']}")
            L.append(resumen_campos(c))
            L.append("")
    if prob:
        L += ["## Sin acceso o no descargado", ""]
        for f in prob[:500]:
            L.append(f"- {f['url']} — {f['nota']}")
        L.append("")
    return "\n".join(L)
