"""Sitios hechos con ScriptCase (muy usados en municipios): buscador con formulario + tabla larga + ficha + PDF.

Lo usan el Explorador de sitios (para BAJAR todo lo que lista un buscador así) y el Buscador (para abrir la
ficha y el PDF de un solo registro). Origen: buscador de documentos legales de Ibarra (sigm2), 2026-12-10.

Cómo funciona un buscador ScriptCase (probado en el sitio real):
- Cada pedido debe llevar «Referer» = la dirección de la misma pantalla; si no, devuelve el formulario.
- GET <app>/ → formulario F1 (script_case_init) → POST F1 con bprocessa=pesq → la respuesta trae
  .src='index.php?nmgp_opcao=pesq&script_case_init=N' → GET eso → primera página de la tabla.
- POST index.php nmgp_opcao=muda_qt_linhas (acepta 1000 filas) y nmgp_opcao=rec&rec=1001... para pasar de página.
- Celdas: id="id_sc_field_<campo>_<n>"; el enlace a la ficha es nm_gp_submit5('<ficha>', '<salida>', '<parms>'...).
- Ficha: POST a <ficha> con el formulario F3 de ESA página + nmgp_parms (valen solo en esa sesión).
  Valores en <span id="id_read_on_<campo>">, etiquetas en id="hidden_field_label_<campo>".
- PDF: nm_mostra_doc('0', 'archivo_x.pdf', '<form>') → <form>_doc.php?script_case_init=N&nm_cod_doc=..

Uso:
    from piezas import scriptcase
    if scriptcase.es_buscador(html):
        b = scriptcase.Buscador(url)                       # o Buscador(url, pedir=mi_funcion)
        for filas, total in b.paginas():                   # todas las filas, 1000 por pedido
            ...
        f = b.ficha_por_titulo("CONVENIO 161-DPCYG-2025 ...")
        ruta = b.bajar(f, carpeta)
"""
from __future__ import annotations

import http.cookiejar
import re
import ssl
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path

AGENTE = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) consulta de informacion publica"
FILAS_POR_PAGINA = 1000


class ErrorSitio(RuntimeError):
    """El sitio no respondió como se esperaba (mensaje para la gente)."""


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
            f["_campo_titulo"] = m.group(1)
    texto = re.sub(r"<[^>]+>", " ", html)
    m = re.search(r"\[\s*\d+\s*a\s*\d+\s*de\s*(\d+)\s*\]", texto)
    total = int(m.group(1)) if m else len(filas)
    return [filas[k] for k in sorted(filas)], total


_MOSTRA = re.compile(r"nm_mostra_doc\(\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'\s*\)")
_DOC_PHP = re.compile(r"_doc\.php\?script_case_init=(\d+)")


@dataclass
class Ficha:
    titulo: str
    campos: list[tuple[str, str]] = field(default_factory=list)   # (etiqueta, valor) en el orden del sitio
    pdf: str = ""            # dirección del PDF (vale mientras dure la sesión)
    archivo: str = ""        # nombre del archivo según el sitio

    def valor(self, etiqueta: str) -> str:
        for e, v in self.campos:
            if e.lower().startswith(etiqueta.lower()):
                return v
        return ""


def leer_ficha(html: str, direccion: str) -> Ficha:
    etiquetas = {m.group(1): t.rstrip(":").strip() for m, t, _ in celdas(html, r"hidden_field_label_([a-z0-9_]+)")}
    campos = []
    for m, t, _ in celdas(html, r"id_read_on_([a-z0-9_]+)"):
        nombre = m.group(1)
        campos.append((etiquetas.get(nombre) or nombre.replace("_", " ").capitalize(), t))
    f = Ficha("", campos)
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




# ------------------------------------------------------------------ reconocer
def es_buscador(html: str) -> bool:
    """¿Es la pantalla de búsqueda de un ScriptCase (formulario F1 que muestra la tabla en un marco)?"""
    return bool(re.search(r'<form[^>]+name=["\']?F1\b', html, re.I)) and "bprocessa" in html \
        and "script_case_init" in html and "nm_iframe_" in html


def direccion_app(url: str) -> str:
    """Dirección de la pantalla con / al final (…/search_x/ aunque venga …/search_x o …/search_x/index.php)."""
    p = urllib.parse.urlsplit(url)
    ruta = re.sub(r"/index\.php$", "/", p.path)
    if not ruta.endswith("/"):
        ruta += "/"
    return urllib.parse.urlunsplit((p.scheme, p.netloc, ruta, "", ""))


def nombre_campo(c: str) -> str:
    """ad_convenio_fecha_suscripcion → Fecha suscripcion (para encabezados de Excel)."""
    partes = [x for x in c.split("_") if x and x not in ("ad", "ciu", "sc", "field")]
    t = " ".join(partes) or c
    return t[:1].upper() + t[1:]


# ------------------------------------------------------------------ conexión simple (si no se da otra)
class Cliente:
    """Cookies + Referer. pedir(url, datos, referente) -> (bytes, tipo). Lanza ErrorSitio si falla."""

    def __init__(self, tiempo: float = 90, certificado_estricto: bool = True):
        ctx = ssl.create_default_context()
        if not certificado_estricto:
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()),
                                                  urllib.request.HTTPSHandler(context=ctx))
        self.tiempo = tiempo

    def __call__(self, url: str, datos=None, referente: str = "") -> tuple[bytes, str]:
        cuerpo = urllib.parse.urlencode(datos).encode() if datos is not None else None
        req = urllib.request.Request(url, data=cuerpo, headers={"User-Agent": AGENTE,
                                                                 "Accept-Language": "es-EC,es;q=0.9"})
        if referente:
            req.add_header("Referer", referente)
        try:
            with self.opener.open(req, timeout=self.tiempo) as r:
                return r.read(), r.headers.get("Content-Type", "")
        except urllib.error.HTTPError as e:
            raise ErrorSitio(f"El sitio respondió con error {e.code}.") from e
        except (urllib.error.URLError, OSError) as e:
            raise ErrorSitio(f"No se pudo conectar con el sitio ({getattr(e, 'reason', e)}). "
                             "Revise el internet.") from e


def _texto(datos: bytes, tipo: str) -> str:
    m = re.search(r"charset=([\w-]+)", tipo or "", re.I) or re.search(rb"charset=[\"']?([\w-]+)", datos[:3000], re.I)
    for c in ([m.group(1).decode() if isinstance(m.group(1), bytes) else m.group(1)] if m else []) + ["utf-8", "cp1252"]:
        try:
            return datos.decode(c)
        except (LookupError, UnicodeDecodeError):
            continue
    return datos.decode("utf-8", "replace")


# ------------------------------------------------------------------ un buscador
class Buscador:
    """Un buscador ScriptCase. Solo lee: nunca manda nada que cambie datos."""

    def __init__(self, url: str, pedir=None):
        self.app = direccion_app(url)
        self.pedir_bytes = pedir or Cliente()
        self.sci = ""
        self.html = ""          # última página de la tabla (su F3 sirve para abrir fichas de ESA página)

    def _pedir(self, url, datos=None, referente="") -> str:
        datos_b, tipo = self.pedir_bytes(url, datos, referente)
        if not datos_b:
            raise ErrorSitio("El sitio devolvió una respuesta vacía.")
        return _texto(datos_b, tipo)

    def campo_titulo_formulario(self, f1: list[list]) -> str:
        nombres = [k for k, _ in f1]
        for n in nombres:
            if n.endswith("titulo"):
                return n
        for n in nombres:
            if not n.endswith(("_cond", "_dia", "_mes", "_ano")) and n not in (
                    "script_case_init", "nmgp_opcao", "bprocessa", "form_condicao", "NM_operador", "nmgp_tab_label",
                    "nmgp_save_name_bot", "NM_filters_del_bot") and ("titulo" in n or "nombre" in n or "descrip" in n):
                return n
        return ""

    def abrir(self, texto_titulo: str = "") -> tuple[list[dict], int]:
        """Hace la búsqueda (todo, o con un texto en el campo título) → filas de la 1.ª página y total."""
        html = self._pedir(self.app, referente=self.app)
        f1 = formularios(html).get("F1")
        if not f1:
            raise ErrorSitio("La pantalla de búsqueda cambió: no se encontró su formulario.")
        datos = dict((k, v) for k, v in f1)
        self.sci = datos.get("script_case_init", "")
        datos["bprocessa"] = "pesq"
        if texto_titulo:
            campo = self.campo_titulo_formulario(f1)
            if campo:
                datos[campo] = texto_titulo
        r = self._pedir(self.app, list(datos.items()), referente=self.app)
        m = re.search(r"\.src\s*=\s*['\"]([^'\"]*index\.php[^'\"]*)['\"]", r)
        destino = urllib.parse.urljoin(self.app, m.group(1)) if m else \
            f"{self.app}index.php?nmgp_opcao=pesq&script_case_init={self.sci}"
        self.html = self._pedir(destino, referente=self.app)
        if FILAS_POR_PAGINA:
            self.html = self._pedir(self.app + "index.php", [
                ("nmgp_opcao", "muda_qt_linhas"), ("nmgp_quant_linhas", str(FILAS_POR_PAGINA)),
                ("script_case_init", self.sci)], referente=self.app + "index.php")
        filas, total = leer_lista(self.html)
        if not filas and "id_sc_field_" not in self.html and total == 0 and "de 0]" not in self.html:
            if es_buscador(self.html) or "<form" in self.html:
                raise ErrorSitio("El sitio devolvió otra vez el formulario en vez de la lista.")
        return filas, total

    def pagina(self, desde: int) -> list[dict]:
        self.html = self._pedir(self.app + "index.php", [("nmgp_opcao", "rec"), ("rec", str(desde)),
                                                         ("script_case_init", self.sci)],
                                referente=self.app + "index.php")
        return leer_lista(self.html)[0]

    def paginas(self, parar=lambda: False):
        """Recorre TODA la tabla: da (filas de la página, total) una página tras otra."""
        filas, total = self.abrir()
        vistos = len(filas)
        yield filas, total
        while filas and vistos < total and not parar():
            filas = self.pagina(vistos + 1)
            vistos += len(filas)
            yield filas, total

    def ficha(self, fila: dict) -> "Ficha":
        """Ficha de una fila de la ÚLTIMA página pedida (los enlaces valen solo para esa página)."""
        if "_ficha" not in fila:
            raise ErrorSitio("Esta fila no tiene ficha.")
        destino, salida, parms = fila["_ficha"]
        f3 = dict((k, v) for k, v in formularios(self.html).get("F3", []))
        f3.update({"nmgp_opcao": "", "nmgp_url_saida": salida, "nmgp_parms": parms})
        url = urllib.parse.urljoin(self.app, destino)
        det = self._pedir(url, list(f3.items()), referente=self.app + "index.php")
        f = leer_ficha(det, url)
        if not f.campos:
            raise ErrorSitio("El sitio no mostró la ficha. Pruebe otra vez en un rato.")
        f.titulo = f.titulo or fila.get(fila.get("_campo_titulo", ""), "")
        return f

    def ficha_por_titulo(self, titulo: str, otro_dato: str = "", parar=lambda: False) -> "Ficha":
        """Busca UNA fila por su título (primero con el buscador del sitio; si no, recorriendo la tabla)."""
        filas, _ = self.abrir(titulo[:250])
        fila = elegir_fila(filas, titulo, otro_dato)
        if fila is None:
            for filas, _ in self.paginas(parar):
                fila = elegir_fila(filas, titulo, otro_dato)
                if fila is not None:
                    break
        if fila is None:
            raise ErrorSitio("No se encontró ese registro en el sitio (puede que lo hayan cambiado o quitado).")
        return self.ficha(fila)

    def bajar(self, ficha: "Ficha", carpeta: Path, nombre: str = "") -> Path:
        if not ficha.pdf:
            raise ErrorSitio("Este registro no tiene archivo en el sitio.")
        datos, tipo = self.pedir_bytes(ficha.pdf, None, ficha.pdf.split("?")[0].rsplit("/", 1)[0] + "/")
        if not datos or (datos[:5] != b"%PDF-" and b"<html" in datos[:2000].lower()):
            raise ErrorSitio("El sitio no entregó el archivo (devolvió una página). Pruebe otra vez.")
        ext = Path(ficha.archivo or "x.pdf").suffix.lower() or ".pdf"
        base = nombre or (Path(ficha.archivo).stem if ficha.archivo else ficha.titulo) or "documento"
        base = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base).strip(" .")[:150] or "documento"
        carpeta.mkdir(parents=True, exist_ok=True)
        destino = carpeta / (base + ext)
        destino.write_bytes(datos)
        return destino


def _clave(t: str) -> str:
    import unicodedata
    t = unicodedata.normalize("NFKD", t or "")
    return re.sub(r"[^a-z0-9]", "", "".join(c for c in t if not unicodedata.combining(c)).lower())


def titulo_de(fila: dict) -> str:
    return fila.get(fila.get("_campo_titulo", ""), "")


def elegir_fila(filas: list[dict], titulo: str, otro_dato: str = "") -> dict | None:
    k = _clave(titulo)
    iguales = [f for f in filas if "_ficha" in f and _clave(titulo_de(f)) == k]
    if otro_dato and len(iguales) > 1:
        iguales = [f for f in iguales if otro_dato in f.values()] or iguales
    return iguales[0] if iguales else None
