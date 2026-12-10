"""Documentos legales del Municipio de Ibarra (convenios, contratos, ordenanzas...): buscar BIEN.

El buscador del sitio (https://www.ibarra.gob.ec/site/servicios-en-linea/consulta-de-documentos/, que por
dentro es https://sigm2.ibarra.gob.ec/sigm8/) solo encuentra la frase escrita igualita. Aquí:

1. Se baja SOLO la lista de títulos de una categoría (convenios: ~4 pedidos de 1000 filas, unos segundos).
   Nada de PDF.
2. Se busca en esa lista sin importar tildes, mayúsculas, «Nº», guiones, ceros a la izquierda, orden de
   las palabras, palabras a medias o con una letra cambiada (busqueda_legal.py).
3. Solo el documento que la persona elige se abre: su ficha y su PDF.

Cómo funciona el sitio (ScriptCase, público, sin clave), probado el 2026-12-10:
- Cada pedido debe llevar «Referer» = la dirección de la misma pantalla; si no, devuelve el formulario.
- GET search_ad_<cat>_lectura/ → formulario F1 → POST F1 (bprocessa=pesq) → la respuesta dice
  .src='index.php?nmgp_opcao=pesq&script_case_init=N' → GET eso → la lista.
- POST index.php nmgp_opcao=muda_qt_linhas (1000 filas) y nmgp_opcao=rec&rec=1001... para pasar de página.
- Celdas: id="id_sc_field_<campo>_<n>"; el título es un enlace nm_gp_submit5('<ficha>', '<salida>', '<parms>'...).
- Ficha: POST a <ficha> con el formulario F3 de esa misma página + nmgp_parms (valen solo en esa sesión).
  Valores en <span id="id_read_on_<campo>">, etiquetas en id="hidden_field_label_<campo>".
- PDF: nm_mostra_doc('0', 'archivo_xxx.pdf', '<form>') → <form>_doc.php?script_case_init=N&nm_cod_doc=..
"""
from __future__ import annotations

import re
import sqlite3
import time
import urllib.parse
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path

from piezas import rutas

from . import web

SIGM = "https://sigm2.ibarra.gob.ec/sigm8/"
PAGINA_PUBLICA = "https://www.ibarra.gob.ec/site/servicios-en-linea/consulta-de-documentos/"
FILAS_POR_PAGINA = 1000
CARPETA = "Documentos legales Ibarra"

CATEGORIAS = {   # clave del sitio → nombre para la gente
    "convenio": "Convenios",
    "contrato": "Contratos",
    "ordenanza": "Ordenanzas",
    "reglamento": "Reglamentos",
    "resolucion_concejo": "Resoluciones de Concejo",
    "acta_concejo": "Actas de sesiones de Concejo",
    "resolucion_administrativa": "Resoluciones administrativas",
}


class ErrorSitio(RuntimeError):
    """El sitio no respondió como se esperaba (mensaje para la gente)."""


# ------------------------------------------------------------------ leer el HTML del sitio
class _Formularios(HTMLParser):
    """Campos de cada <form name=...> tal como los mandaría el navegador (texto, ocultos y listas)."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.formularios: dict[str, list[list]] = {}
        self._f: list | None = None
        self._select: list | None = None      # [nombre, valor_elegido, primer_valor]
        self._area: list | None = None

    def handle_starttag(self, tag, attrs):
        a = {k: (v if v is not None else "") for k, v in attrs}
        if tag == "form":
            self._f = self.formularios.setdefault(a.get("name") or a.get("id") or f"form{len(self.formularios)}", [])
        elif self._f is None:
            return
        elif tag == "input" and a.get("name"):
            tipo = (a.get("type") or "text").lower()
            if tipo in ("submit", "button", "image", "reset", "file"):
                return
            if tipo in ("checkbox", "radio") and "checked" not in a:
                return
            self._f.append([a["name"], a.get("value", "")])
        elif tag == "select" and a.get("name"):
            self._select = [a["name"], None, None]
        elif tag == "option" and self._select is not None:
            valor = a.get("value", "")
            if self._select[2] is None:
                self._select[2] = valor
            if "selected" in a and self._select[1] is None:
                self._select[1] = valor
        elif tag == "textarea" and a.get("name"):
            self._area = [a["name"], ""]

    def handle_data(self, data):
        if self._area is not None:
            self._area[1] += data

    def handle_endtag(self, tag):
        if tag == "select" and self._select is not None and self._f is not None:
            n, elegido, primero = self._select
            self._f.append([n, elegido if elegido is not None else (primero or "")])
            self._select = None
        elif tag == "textarea" and self._area is not None and self._f is not None:
            self._f.append(self._area)
            self._area = None
        elif tag == "form":
            self._f = None


def formularios(html: str) -> dict[str, list[list]]:
    p = _Formularios()
    p.feed(html)
    p.close()
    return p.formularios


class _Celdas(HTMLParser):
    """Texto (y enlace) de cada elemento con id que cumple un patrón, p. ej. id_sc_field_<campo>_<n>."""

    VACIOS = {"br", "img", "input", "meta", "link", "hr", "col", "area", "base", "wbr", "source"}

    def __init__(self, patron: re.Pattern):
        super().__init__(convert_charrefs=True)
        self.patron = patron
        self.encontrados: list[tuple[re.Match, str, str]] = []   # (coincidencia del id, texto, href)
        self._pila: list[list] = []          # [tag, coincidencia, partes, href, mismos_abiertos]

    def handle_starttag(self, tag, attrs):
        if tag in self.VACIOS:
            if tag == "br":
                for p in self._pila:
                    p[2].append(" ")
            return
        for p in self._pila:
            if p[0] == tag:
                p[4] += 1
        a = {k: (v or "") for k, v in attrs}
        m = self.patron.fullmatch(a.get("id", ""))
        if m:
            self._pila.append([tag, m, [], a.get("href", ""), 0])

    def handle_endtag(self, tag):
        if tag in self.VACIOS or not self._pila:
            return
        for p in self._pila[:-1]:
            if p[0] == tag and p[4]:
                p[4] -= 1
        ult = self._pila[-1]
        if ult[0] != tag:
            return
        if ult[4]:
            ult[4] -= 1
            return
        self._pila.pop()
        _, m, partes, href, _ = ult
        texto = re.sub(r"\s+", " ", "".join(partes).replace("\xa0", " ")).strip()
        self.encontrados.append((m, texto, href))
        for p in self._pila:
            p[2].append(" " + texto + " ")

    def handle_data(self, data):
        if self._pila:
            self._pila[-1][2].append(data)


def celdas(html: str, patron: str) -> list[tuple[re.Match, str, str]]:
    p = _Celdas(re.compile(patron))
    p.feed(html)
    p.close()
    return p.encontrados


_SUBMIT5 = re.compile(r"nm_gp_submit5\(\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'")


def leer_lista(html: str) -> tuple[list[dict], int]:
    """Filas de una página de resultados → [{campo: texto, ..., '_ficha': (dirección, salida, parms)}], total."""
    filas: dict[int, dict] = {}
    for m, texto, href in celdas(html, r"id_sc_field_([a-z0-9_]+?)_(\d+)"):
        f = filas.setdefault(int(m.group(2)), {})
        f[m.group(1)] = texto
        s = _SUBMIT5.search(urllib.parse.unquote(href)) if href else None
        if s:
            f["_ficha"] = (s.group(1), s.group(2), s.group(3).replace("@percent@", "%"))
    texto = re.sub(r"<[^>]+>", " ", html)
    m = re.search(r"\[\s*\d+\s*a\s*\d+\s*de\s*(\d+)\s*\]", texto)
    total = int(m.group(1)) if m else len(filas)
    return [filas[k] for k in sorted(filas)], total


def resumir_fila(cat: str, f: dict) -> dict:
    """Fila cruda del sitio → titulo, fecha, tipo, numero, persona, cedula (lo que haya)."""
    r = {"cat": cat, "titulo": f.get("ad_documento_titulo", ""), "fecha": "", "tipo": "", "numero": "",
         "persona": "", "cedula": ""}
    for campo, valor in f.items():
        if campo.startswith("_") or campo == "ad_documento_titulo" or not valor:
            continue
        if "fecha" in campo and not r["fecha"]:
            r["fecha"] = valor
        elif "tipo" in campo and not r["tipo"]:
            r["tipo"] = valor
        elif campo.endswith("numero") and not r["numero"]:
            r["numero"] = valor
        elif ("cedula" in campo or campo.endswith("_ci")) and not r["cedula"]:
            r["cedula"] = valor
        elif "nombre" in campo and not r["persona"]:
            r["persona"] = valor
    return r


_MOSTRA = re.compile(r"nm_mostra_doc\(\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'\s*\)")
_DOC_PHP = re.compile(r"_doc\.php\?script_case_init=(\d+)")


@dataclass
class Ficha:
    cat: str
    titulo: str
    campos: list[tuple[str, str]] = field(default_factory=list)   # (etiqueta, valor) en el orden del sitio
    pdf: str = ""            # dirección del PDF (vale mientras dure la sesión)
    archivo: str = ""        # nombre del archivo según el sitio

    def valor(self, etiqueta: str) -> str:
        for e, v in self.campos:
            if e.lower().startswith(etiqueta.lower()):
                return v
        return ""


def leer_ficha(html: str, direccion: str, cat: str = "") -> Ficha:
    etiquetas = {m.group(1): t.rstrip(":").strip() for m, t, _ in celdas(html, r"hidden_field_label_([a-z0-9_]+)")}
    campos = []
    for m, t, _ in celdas(html, r"id_read_on_([a-z0-9_]+)"):
        nombre = m.group(1)
        campos.append((etiquetas.get(nombre) or nombre.replace("_", " ").capitalize(), t))
    f = Ficha(cat, "", campos)
    f.titulo = f.valor("Título") or f.valor("Titulo")
    f.archivo = f.valor("Archivo")
    m = _MOSTRA.search(html)
    s = _DOC_PHP.search(html)
    if m:
        nombre = m.group(2)
        for a, b in ((" ", "**Ecom**"), ("#", "**Jvel**"), ("+", "**Plus**")):   # igual que el sitio
            nombre = nombre.replace(a, b)
        q = urllib.parse.urlencode({"script_case_init": s.group(1) if s else "1", "nm_cod_doc": m.group(1),
                                    "nm_nome_doc": nombre, "nm_cod_apl": m.group(3)})
        f.pdf = urllib.parse.urljoin(direccion, f"{m.group(3)}_doc.php?{q}")
    return f


# ------------------------------------------------------------------ hablar con el sitio
class Sitio:
    """Una sesión con el buscador del Municipio. Solo lee: nunca manda nada que cambie datos."""

    def __init__(self, base: str = SIGM, espera: float = 0.5, cliente: web.Cliente | None = None):
        self.base = base if base.endswith("/") else base + "/"
        self.c = cliente or web.Cliente(espera=espera, max_mb=400, tiempo=90)

    def app(self, cat: str) -> str:
        return f"{self.base}search_ad_{cat}_lectura/"

    def _pedir(self, url, datos=None, referente="") -> str:
        r = self.c.pedir(url, datos, referente=referente)
        if r.error or not r.datos:
            raise ErrorSitio(f"El sitio del Municipio no respondió ({r.error or 'respuesta vacía'}). "
                             "Revise el internet o pruebe en un rato.")
        return web.decodificar(r.datos, r.tipo)

    def abrir_lista(self, cat: str, titulo: str = "") -> tuple[str, str]:
        """Hace la búsqueda en el sitio (todo, o con un título) → (script_case_init, HTML de la 1.ª página)."""
        app = self.app(cat)
        html = self._pedir(app, referente=app)
        f1 = formularios(html).get("F1")
        if not f1:
            raise ErrorSitio("El buscador del Municipio cambió: no se encontró su formulario.")
        datos = dict((k, v) for k, v in f1)
        sci = datos.get("script_case_init", "")
        datos["bprocessa"] = "pesq"
        if titulo:
            datos["ad_documento_titulo"] = titulo
        r = self._pedir(app, list(datos.items()), referente=app)
        m = re.search(r"\.src\s*=\s*['\"]([^'\"]*index\.php[^'\"]*)['\"]", r)
        destino = urllib.parse.urljoin(app, m.group(1)) if m else \
            f"{app}index.php?nmgp_opcao=pesq&script_case_init={sci}"
        html = self._pedir(destino, referente=app)
        if FILAS_POR_PAGINA:
            html = self._pedir(app + "index.php", [("nmgp_opcao", "muda_qt_linhas"),
                                                   ("nmgp_quant_linhas", str(FILAS_POR_PAGINA)),
                                                   ("script_case_init", sci)], referente=app + "index.php")
        return sci, html

    def pagina(self, cat: str, sci: str, desde: int) -> str:
        app = self.app(cat)
        return self._pedir(app + "index.php", [("nmgp_opcao", "rec"), ("rec", str(desde)),
                                               ("script_case_init", sci)], referente=app + "index.php")

    def lista(self, cat: str, avisar=None, parar=lambda: False) -> list[dict]:
        """TODOS los títulos de una categoría (solo la lista, sin PDF)."""
        sci, html = self.abrir_lista(cat)
        filas, total = leer_lista(html)
        if not filas and "id_sc_field_" not in html:
            raise ErrorSitio("El sitio devolvió una página sin lista (puede que haya cambiado).")
        todas = [resumir_fila(cat, f) for f in filas]
        vistos = len(filas)
        while vistos < total and not parar():
            if avisar:
                avisar(vistos, total, f"{CATEGORIAS.get(cat, cat)}: {vistos} de {total} títulos")
            filas, _ = leer_lista(self.pagina(cat, sci, vistos + 1))
            if not filas:
                break
            todas += [resumir_fila(cat, f) for f in filas]
            vistos += len(filas)
        if avisar:
            avisar(total, total, f"{CATEGORIAS.get(cat, cat)}: {len(todas)} títulos")
        return todas

    def ficha(self, cat: str, titulo: str, fecha: str = "") -> Ficha:
        """Abre la ficha de UN documento: lo busca en el sitio por su título y abre esa fila."""
        sci, html = self.abrir_lista(cat, titulo[:250])
        filas, _ = leer_lista(html)
        fila = _elegir_fila(filas, titulo, fecha)
        if fila is None:      # el buscador del sitio no aceptó el título: se recorre la lista completa
            sci, html = self.abrir_lista(cat)
            filas, total = leer_lista(html)
            fila, vistos = _elegir_fila(filas, titulo, fecha), len(filas)
            while fila is None and filas and vistos < total:
                html = self.pagina(cat, sci, vistos + 1)
                filas, _ = leer_lista(html)
                fila, vistos = _elegir_fila(filas, titulo, fecha), vistos + len(filas)
        if fila is None:
            raise ErrorSitio("No se encontró ese documento en el sitio (puede que lo hayan cambiado o quitado). "
                             "Actualice la lista y pruebe otra vez.")
        destino, salida, parms = fila["_ficha"]
        f3 = dict((k, v) for k, v in formularios(html).get("F3", []))
        f3.update({"nmgp_opcao": "", "nmgp_url_saida": salida, "nmgp_parms": parms})
        url = urllib.parse.urljoin(self.base, destino)
        det = self._pedir(url, list(f3.items()), referente=self.app(cat) + "index.php")
        f = leer_ficha(det, url, cat)
        if not f.campos:
            raise ErrorSitio("El sitio no mostró la ficha del documento. Pruebe otra vez en un rato.")
        f.titulo = f.titulo or titulo
        return f

    def bajar(self, ficha: Ficha, carpeta: Path) -> Path:
        if not ficha.pdf:
            raise ErrorSitio("Este documento no tiene archivo en el sitio.")
        r = self.c.pedir(ficha.pdf, referente=ficha.pdf.split("?")[0].rsplit("/", 1)[0] + "/")
        if r.error or not r.datos:
            raise ErrorSitio(f"No se pudo bajar el archivo ({r.error or 'vacío'}).")
        if r.datos[:5] != b"%PDF-" and b"<html" in r.datos[:2000].lower():
            raise ErrorSitio("El sitio no entregó el archivo (devolvió una página). Pruebe otra vez.")
        ext = Path(ficha.archivo or r.nombre or "documento.pdf").suffix.lower() or ".pdf"
        base = Path(ficha.archivo).stem if ficha.archivo else ficha.titulo
        carpeta.mkdir(parents=True, exist_ok=True)
        destino = carpeta / (rutas.nombre_archivo_seguro(base, 150) + ext)
        destino.write_bytes(r.datos)
        return destino


def _clave_titulo(t: str) -> str:
    from piezas import textos
    return re.sub(r"[^a-z0-9]", "", textos.sin_tildes(t or "").lower())


def _elegir_fila(filas: list[dict], titulo: str, fecha: str) -> dict | None:
    k = _clave_titulo(titulo)
    iguales = [f for f in filas if "_ficha" in f and _clave_titulo(f.get("ad_documento_titulo", "")) == k]
    if fecha and len(iguales) > 1:
        con_fecha = [f for f in iguales if fecha in f.values()]
        iguales = con_fecha or iguales
    return iguales[0] if iguales else None


# ------------------------------------------------------------------ lista guardada en la PC
def carpeta() -> Path:
    d = rutas.carpeta_trabajo() / CARPETA
    d.mkdir(parents=True, exist_ok=True)
    return d


class Lista:
    """Lista de títulos guardada en Documentos\\Explorador de sitios\\Documentos legales Ibarra\\lista.sqlite."""

    def __init__(self, ruta: Path | None = None):
        self.ruta = ruta or carpeta() / "lista.sqlite"
        self.db = sqlite3.connect(str(self.ruta))
        self.db.execute("CREATE TABLE IF NOT EXISTS docs (cat TEXT, orden INTEGER, titulo TEXT, fecha TEXT, "
                        "tipo TEXT, numero TEXT, persona TEXT, cedula TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS cats (cat TEXT PRIMARY KEY, actualizado REAL, total INTEGER)")
        self.db.commit()

    def cerrar(self):
        try:
            self.db.close()
        except sqlite3.Error:
            pass

    def guardar(self, cat: str, filas: list[dict]) -> None:
        with self.db:
            self.db.execute("DELETE FROM docs WHERE cat=?", (cat,))
            self.db.executemany("INSERT INTO docs VALUES (?,?,?,?,?,?,?,?)",
                                [(cat, i, f["titulo"], f["fecha"], f["tipo"], f["numero"], f["persona"],
                                  f["cedula"]) for i, f in enumerate(filas)])
            self.db.execute("INSERT OR REPLACE INTO cats VALUES (?,?,?)", (cat, time.time(), len(filas)))

    def estado(self) -> dict[str, tuple[float, int]]:
        return {c: (a, t) for c, a, t in self.db.execute("SELECT cat, actualizado, total FROM cats")}

    def filas(self, cats: list[str] | None = None) -> list[dict]:
        sql = "SELECT cat, titulo, fecha, tipo, numero, persona, cedula FROM docs"
        args: tuple = ()
        if cats:
            sql += " WHERE cat IN (%s)" % ",".join("?" * len(cats))
            args = tuple(cats)
        sql += " ORDER BY cat, orden"
        nombres = ("cat", "titulo", "fecha", "tipo", "numero", "persona", "cedula")
        return [dict(zip(nombres, r)) for r in self.db.execute(sql, args)]


def actualizar(t, cats: list[str], sitio: Sitio | None = None) -> dict:
    """Baja la lista de títulos de las categorías pedidas (se usa en segundo plano: t = Trabajador o None)."""
    s = sitio or Sitio()
    if t is not None:
        s.c.parar = lambda: t.parar
    lista = Lista()
    hechas, errores = {}, []
    try:
        for cat in cats:
            if t is not None and t.parar:
                break
            try:
                filas = s.lista(cat, avisar=t.avisar if t is not None else None,
                                parar=(lambda: t.parar) if t is not None else (lambda: False))
            except ErrorSitio as e:
                errores.append(f"{CATEGORIAS.get(cat, cat)}: {e}")
                continue
            if t is not None and t.parar:
                break
            lista.guardar(cat, filas)
            hechas[cat] = len(filas)
    finally:
        lista.cerrar()
    return {"hechas": hechas, "errores": errores}


def abrir_documento(t, cat: str, titulo: str, fecha: str = "", sitio: Sitio | None = None) -> dict:
    """Ficha + PDF de UN documento → se guarda en Documentos\\...\\Documentos legales Ibarra\\<categoría>."""
    s = sitio or Sitio()
    if t is not None:
        t.avisar(1, 3, "Buscando el documento en el sitio...")
    f = s.ficha(cat, titulo, fecha)
    if t is not None:
        t.avisar(2, 3, "Bajando el archivo...")
    destino_carpeta = carpeta() / CATEGORIAS.get(cat, cat)
    ruta = s.bajar(f, destino_carpeta) if f.pdf else None
    ficha_txt = destino_carpeta / ((ruta.stem if ruta else rutas.nombre_archivo_seguro(f.titulo, 150))
                                   + " - FICHA.txt")
    destino_carpeta.mkdir(parents=True, exist_ok=True)
    ficha_txt.write_text("\n".join(f"{e}: {v}" for e, v in f.campos) + f"\n\nFuente: {PAGINA_PUBLICA}\n",
                         encoding="utf-8")
    if t is not None:
        t.avisar(3, 3, "Listo")
    return {"ficha": f, "archivo": ruta, "ficha_txt": ficha_txt}


def exportar_excel(resultados: list[dict], ruta: Path) -> Path:
    from piezas import excel
    filas = [[CATEGORIAS.get(r["cat"], r["cat"]), r["titulo"], r["fecha"], r["tipo"], r["numero"], r["persona"],
              r.get("coincide", ""), round(r.get("puntaje", 0) * 100)] for r in resultados]
    hoja = excel.Hoja("Resultados", [("Categoría", 16), ("Título", 90), ("Fecha", 12), ("Tipo", 22), ("Número", 16),
                                     ("Persona", 28), ("Coincide", 40), ("Parecido %", 10)], filas)
    return excel.guardar([hoja], ruta)


def estado_texto(est: dict) -> str:
    if not est:
        return "Todavía no hay lista bajada."
    partes = []
    for cat, (cuando, total) in est.items():
        partes.append(f"{CATEGORIAS.get(cat, cat)}: {total} ({time.strftime('%d/%m/%Y %H:%M', time.localtime(cuando))})")
    return "Lista al día de: " + "; ".join(partes)
