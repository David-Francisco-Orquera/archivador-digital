"""Conexión con el sitio (solo lectura) y lectura de páginas HTML. Sin librerías extra.

- Cliente: guarda las cookies (sesión iniciada), descarga con límite de tamaño, inicia sesión con un
  formulario normal de usuario y contraseña o con la ventana de usuario/clave del navegador (Basic).
- Pagina: título, texto visible, enlaces y formularios de una página HTML.
- Reglas de "mismo sitio" y de enlaces que NUNCA se siguen (cerrar sesión, eliminar, borrar...).
"""
from __future__ import annotations

import base64
import http.cookiejar
import re
import ssl
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from html.parser import HTMLParser

AGENTE = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ExploradorSitios/1.0 (consulta de informacion institucional)"

# Enlaces que nunca se abren: podrían cerrar la sesión o cambiar algo en el sitio.
PELIGROSOS = re.compile(
    r"log[-_ ]?out|log[-_ ]?off|sign[-_ ]?out|salir|cerrar[-_ ]?sesi|desconectar|"
    r"eliminar|borrar|delete|remove|destroy|anular|dar[-_ ]?de[-_ ]?baja|darbaja|"
    r"/wp-admin|/admin/|/administrator|action=edit|action=del|/edit\b|/editar|/modificar",
    re.I)

DOCUMENTOS = {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx", ".odt", ".ods", ".odp",
              ".rtf", ".txt", ".csv", ".zip", ".rar", ".7z"}
NO_SEGUIR = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".svg", ".webp", ".ico", ".css", ".js", ".mp3", ".mp4",
             ".avi", ".mov", ".wmv", ".woff", ".woff2", ".ttf", ".eot", ".exe", ".msi", ".iso", ".dmg"}
TIPOS_DOC = {
    "application/pdf": ".pdf", "application/msword": ".doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/vnd.ms-excel": ".xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-powerpoint": ".ppt",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "application/vnd.oasis.opendocument.text": ".odt", "application/vnd.oasis.opendocument.spreadsheet": ".ods",
    "application/rtf": ".rtf", "text/csv": ".csv", "application/zip": ".zip", "text/plain": ".txt",
    "application/x-zip-compressed": ".zip",
}


# ------------------------------------------------------------------ direcciones
def normalizar(url: str, base: str = "") -> str:
    """Dirección completa, sin #ancla, con espacios codificados. '' si no es http(s)."""
    url = (url or "").strip()
    if not url or url.startswith(("mailto:", "javascript:", "tel:", "data:", "#", "whatsapp:", "file:")):
        return ""
    if base:
        url = urllib.parse.urljoin(base, url)
    p = urllib.parse.urlsplit(url)
    if p.scheme not in ("http", "https") or not p.netloc:
        return ""
    ruta = re.sub(r";jsessionid=[^/?]*", "", p.path or "/", flags=re.I)   # la sesión no es parte de la dirección
    ruta = urllib.parse.quote(urllib.parse.unquote(ruta), safe="/%:@!$&'()*+,;=-._~")
    consulta = urllib.parse.quote(urllib.parse.unquote(p.query), safe="=&%:@!$'()*+,;/?-._~") if p.query else ""
    return urllib.parse.urlunsplit((p.scheme, p.netloc.lower(), ruta, consulta, ""))


def anfitrion(url: str) -> str:
    h = urllib.parse.urlsplit(url).hostname or ""
    return h[4:] if h.startswith("www.") else h


def mismo_sitio(url: str, inicio: str, subdominios: bool = False) -> bool:
    a, b = anfitrion(url), anfitrion(inicio)
    return a == b or (subdominios and a.endswith("." + b))


def extension(url: str) -> str:
    ruta = urllib.parse.urlsplit(url).path.lower()
    m = re.search(r"(\.[a-z0-9]{1,5})$", ruta)
    return m.group(1) if m else ""


def dominio_base(host: str) -> str:
    """ibarra.gob.ec para www.ibarra.gob.ec o sigm2.ibarra.gob.ec (dominios .gob.ec, .com.ec, .co.uk...)."""
    partes = (host or "").lower().split(".")
    if len(partes) >= 3 and len(partes[-1]) == 2 and partes[-2] in ("gob", "com", "org", "edu", "net", "co", "ac", "mil"):
        return ".".join(partes[-3:])
    return ".".join(partes[-2:])


def mismo_dominio(url: str, otra: str) -> bool:
    """¿Las dos direcciones son del mismo dominio (aunque una sea un subdominio)? 127.0.0.1 solo consigo mismo."""
    a = urllib.parse.urlsplit(url).hostname or ""
    b = urllib.parse.urlsplit(otra).hostname or ""
    if re.fullmatch(r"[\d.]+|localhost", a) or re.fullmatch(r"[\d.]+|localhost", b):
        locales = {"127.0.0.1", "localhost"}       # el mismo equipo con dos nombres (sirve para las pruebas)
        return a == b or (a in locales and b in locales)
    return bool(a and b) and dominio_base(a) == dominio_base(b)


def es_peligroso(url: str, texto: str = "") -> bool:
    return bool(PELIGROSOS.search(urllib.parse.unquote(url)) or (texto and PELIGROSOS.search(texto)))


# ------------------------------------------------------------------ leer HTML
@dataclass
class Formulario:
    accion: str
    metodo: str
    campos: list[dict] = field(default_factory=list)   # {"nombre", "tipo", "valor"}

    def tiene_clave(self) -> bool:
        return any(c["tipo"] == "password" for c in self.campos)


@dataclass
class Pagina:
    titulo: str = ""
    texto: str = ""
    enlaces: list[tuple[str, str]] = field(default_factory=list)   # (url, texto del enlace)
    formularios: list[Formulario] = field(default_factory=list)
    scripts: int = 0
    pestanas: list[tuple[str, str]] = field(default_factory=list)   # enlaces "#..." (pestañas de entrada)
    marcos: list[str] = field(default_factory=list)   # direcciones de iframes (contenido metido en la página)

    def pide_clave(self) -> bool:
        return any(f.tiene_clave() for f in self.formularios)


class _Lector(HTMLParser):
    OCULTOS = {"script", "style", "noscript", "template", "svg", "head"}
    BLOQUES = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "section", "article",
               "table", "ul", "ol", "header", "footer", "nav", "td", "th", "dd", "dt", "option"}

    def __init__(self, base: str):
        super().__init__(convert_charrefs=True)
        self.base = base
        self.p = Pagina()
        self._ocultar = 0
        self._en_titulo = False
        self._partes: list[str] = []
        self._enlace: list | None = None
        self._form: Formulario | None = None

    def handle_starttag(self, tag, attrs):
        a = {k: (v or "") for k, v in attrs}
        if tag == "base" and a.get("href"):
            self.base = urllib.parse.urljoin(self.base, a["href"])
        if tag == "script":
            self.p.scripts += 1
        if tag in self.OCULTOS:
            self._ocultar += 1
        if tag == "title":
            self._en_titulo = True
        if tag in self.BLOQUES:
            self._partes.append("\n")
        if tag in ("a", "area") and a.get("href"):
            self._enlace = [a["href"], []]
            if tag == "area":
                self._fin_enlace()
        elif tag in ("iframe", "frame") and a.get("src"):
            u = normalizar(a["src"], self.base)
            if u:
                self.p.enlaces.append((u, a.get("title", "")))
                self.p.marcos.append(u)
        elif tag == "form":
            self._form = Formulario(urllib.parse.urljoin(self.base, a.get("action") or ""),
                                    (a.get("method") or "get").lower())
            self.p.formularios.append(self._form)
        elif tag in ("input", "button", "select", "textarea") and self._form is not None and a.get("name"):
            tipo = (a.get("type") or ("submit" if tag == "button" else "text")).lower()
            self._form.campos.append({"nombre": a["name"], "tipo": tipo, "valor": a.get("value", ""),
                                      "id": a.get("id", ""), "onclick": a.get("onclick", ""), "pista": (a.get("placeholder", "") + " "
                                                                       + a.get("autocomplete", "")).lower()})

    def _fin_enlace(self):
        href, txt = self._enlace
        self._enlace = None
        if href.startswith("#") and len(href) > 1:
            self.p.pestanas.append((href, re.sub(r"\s+", " ", " ".join(txt)).strip()))
        u = normalizar(href, self.base)
        if u:
            self.p.enlaces.append((u, re.sub(r"\s+", " ", " ".join(txt)).strip()))

    def handle_endtag(self, tag):
        if tag in self.OCULTOS and self._ocultar:
            self._ocultar -= 1
        if tag == "title":
            self._en_titulo = False
        if tag == "a" and self._enlace is not None:
            self._fin_enlace()
        if tag == "form":
            self._form = None
        if tag in self.BLOQUES:
            self._partes.append("\n")

    def handle_data(self, data):
        if self._en_titulo:
            self.p.titulo += data
            return
        if self._ocultar:
            return
        self._partes.append(data)
        if self._enlace is not None:
            self._enlace[1].append(data)


def leer_html(html: str, url: str) -> Pagina:
    lec = _Lector(url)
    try:
        lec.feed(html)
        lec.close()
    except Exception:  # noqa: BLE001  (HTML muy roto: se queda con lo que alcanzó a leer)
        pass
    p = lec.p
    for m in re.finditer(r"<i?frame\b[^>]*?\bsrc\s*=\s*[\"']?([^\"'\s>]+)", html, re.I):   # aunque el lector se haya caído
        u = normalizar(m.group(1), lec.base)
        if u and u not in p.marcos:
            p.marcos.append(u)
            p.enlaces.append((u, ""))
    p.titulo = re.sub(r"\s+", " ", p.titulo).strip()
    texto = "".join(lec._partes)
    lineas = [re.sub(r"[ \t\xa0]+", " ", x).strip() for x in texto.splitlines()]
    p.texto = "\n".join(x for x in lineas if x)
    vistos, enl = set(), []
    for u, t in p.enlaces:
        if u not in vistos:
            vistos.add(u)
            enl.append((u, t))
    p.enlaces = enl
    return p


def decodificar(datos: bytes, tipo: str) -> str:
    m = re.search(r"charset=([\w-]+)", tipo or "", re.I) or re.search(rb"<meta[^>]+charset=[\"']?([\w-]+)",
                                                                      datos[:4000], re.I)
    cands = []
    if m:
        cands.append(m.group(1).decode() if isinstance(m.group(1), bytes) else m.group(1))
    cands += ["utf-8", "cp1252"]
    for c in cands:
        try:
            return datos.decode(c)
        except (LookupError, UnicodeDecodeError):
            continue
    return datos.decode("utf-8", "replace")


# ------------------------------------------------------------------ conexión
@dataclass
class Respuesta:
    url: str                 # dirección final (después de redirecciones)
    codigo: int
    tipo: str                # Content-Type
    datos: bytes = b""
    nombre: str = ""         # nombre de archivo sugerido por el sitio
    error: str = ""
    demasiado_grande: bool = False


class Cliente:
    def __init__(self, espera: float = 1.0, max_mb: float = 50, certificado_estricto: bool = True,
                 tiempo: float = 40):
        self.espera = max(0.0, espera)
        self.max_bytes = int(max_mb * 1024 * 1024)
        self.tiempo = tiempo
        self.cookies = http.cookiejar.CookieJar()
        ctx = ssl.create_default_context()
        if not certificado_estricto:
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cookies),
                                                  urllib.request.HTTPSHandler(context=ctx))
        self.basic: str = ""
        self.diagnostico_login = ""
        self.ultima_respuesta_login = ""
        self._ultima = 0.0
        self.parar = lambda: False

    def _pausa(self):
        falta = self.espera - (time.monotonic() - self._ultima)
        while falta > 0 and not self.parar():
            time.sleep(min(0.2, falta))
            falta = self.espera - (time.monotonic() - self._ultima)
        self._ultima = time.monotonic()

    def pedir(self, url: str, datos: dict | None = None, referente: str = "", cabeceras: dict | None = None
              ) -> Respuesta:
        """GET (o POST solo para iniciar sesión). Nunca lanza error: lo deja en Respuesta.error."""
        self._pausa()
        cuerpo = urllib.parse.urlencode(datos).encode() if datos is not None else None
        req = urllib.request.Request(url, data=cuerpo, headers={
            "User-Agent": AGENTE, "Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
            "Accept-Language": "es-EC,es;q=0.9"})
        if referente:
            req.add_header("Referer", referente)
        for k, v in (cabeceras or {}).items():
            req.add_header(k, v)
        if self.basic:
            req.add_header("Authorization", "Basic " + self.basic)
        try:
            with self.opener.open(req, timeout=self.tiempo) as r:
                tipo = r.headers.get("Content-Type", "")
                nombre = ""
                cd = r.headers.get("Content-Disposition", "")
                m = re.search(r"filename\*=(?:UTF-8'')?([^;]+)|filename=\"?([^\";]+)", cd, re.I)
                if m:
                    nombre = urllib.parse.unquote((m.group(1) or m.group(2) or "").strip().strip('"'))
                largo = int(r.headers.get("Content-Length") or 0)
                if largo > self.max_bytes:
                    return Respuesta(r.geturl(), r.status, tipo, b"", nombre, demasiado_grande=True)
                partes, total = [], 0
                while True:
                    trozo = r.read(256 * 1024)
                    if not trozo:
                        break
                    total += len(trozo)
                    if total > self.max_bytes:
                        return Respuesta(r.geturl(), r.status, tipo, b"", nombre, demasiado_grande=True)
                    partes.append(trozo)
                    if self.parar():
                        return Respuesta(r.geturl(), r.status, tipo, b"", nombre, error="Detenido")
                return Respuesta(r.geturl(), r.status, tipo, b"".join(partes), nombre)
        except urllib.error.HTTPError as e:
            return Respuesta(e.geturl() or url, e.code, e.headers.get("Content-Type", "") if e.headers else "",
                             error=_explicar_codigo(e.code))
        except ssl.SSLError as e:
            return Respuesta(url, 0, "", error=f"Certificado de seguridad del sitio con problema ({e.reason})")
        except urllib.error.URLError as e:
            motivo = getattr(e, "reason", e)
            if isinstance(motivo, ssl.SSLError) or "CERTIFICATE" in str(motivo).upper():
                return Respuesta(url, 0, "", error=f"Certificado de seguridad del sitio con problema ({motivo})")
            return Respuesta(url, 0, "", error=f"No se pudo conectar ({motivo})")
        except Exception as e:  # noqa: BLE001
            return Respuesta(url, 0, "", error=f"Error al descargar ({e})")

    # ------------------------------------------------ inicio de sesión
    def sesion_basic(self, usuario: str, clave: str) -> None:
        self.basic = base64.b64encode(f"{usuario}:{clave}".encode("utf-8")).decode("ascii")

    def iniciar_sesion(self, url_login: str, usuario: str, clave: str, panel: str = "") -> tuple[bool, str]:
        """Entra con el formulario de la página (normal, JSF o PrimeFaces con AJAX). (bien, mensaje).
        Si la página tiene varios paneles de entrada (ej. «Active Directory» y «SMART-GOB») usa el que
        indica `panel` (texto de la pestaña o número); sin indicar, el primero. Un SOLO intento, para
        no bloquear la cuenta con claves equivocadas.
        Deja en self.diagnostico_login un resumen del formulario SIN datos secretos."""
        r = self.pedir(url_login)
        self.diagnostico_login = ""
        if r.error:
            if r.codigo == 401:  # el sitio usa la ventana de usuario/clave del navegador
                self.sesion_basic(usuario, clave)
                r2 = self.pedir(url_login)
                return (not r2.error, "Sesión iniciada." if not r2.error else "Usuario o clave no aceptados.")
            return False, r.error
        pag = leer_html(decodificar(r.datos, r.tipo), r.url)
        cands = _candidatos(pag.formularios)
        self.diagnostico_login = _resumen_formularios(r.url, pag)
        if not cands:
            return False, ("En esa dirección no hay casillas de usuario y contraseña. Ponga la dirección de la "
                           "página donde se escribe la clave (si el sitio la arma con JavaScript, este programa "
                           "no puede iniciar sesión).")
        n = _elegir_panel(pag, cands, panel)
        if n is None:
            nombres = ", ".join(t for _, t in pag.pestanas if t) or f"{len(cands)} paneles"
            return False, f"No encontré el panel «{panel}» en esa página (hay: {nombres})."
        f, campo_u, campo_c, boton = cands[n]
        bien, msg = self._intentar(f, campo_u, campo_c, boton, usuario, clave, r.url, url_login, n)
        if bien:
            return True, msg + (f" (panel {n + 1} de {len(cands)})" if len(cands) > 1 else "")
        if len(cands) > 1:
            nombres = ", ".join(t for _, t in pag.pestanas if t)
            msg += (f" Esa página tiene {len(cands)} paneles de entrada" + (f" ({nombres})" if nombres else "")
                    + f"; se usó el panel {n + 1}. Si no es el suyo, cámbielo en «Panel de entrada».")
        return False, msg

    def _intentar(self, f, campo_u, campo_c, boton, usuario, clave, url_pagina, url_login, panel_n=0):
        datos = {}
        for c in f.campos:
            t = c["tipo"]
            if t in ("submit", "image", "button", "checkbox", "radio", "file", "reset"):
                continue
            datos[c["nombre"]] = c["valor"]
        datos[campo_u["nombre"]] = usuario
        datos[campo_c["nombre"]] = clave
        ajax = bool(boton and re.search(r"PrimeFaces\.ab|mojarra\.ab|jsf\.ajax|\.ab\(", boton.get("onclick", "")))
        if boton and boton["nombre"]:
            datos[boton["nombre"]] = boton["valor"] or boton["nombre"] if ajax else boton["valor"]
        cab = None
        if ajax:
            onclick = boton.get("onclick", "")
            ejecutar = re.search(r"[{,]p:\"([^\"]*)\"", onclick)
            actualizar = re.search(r"[{,]u:\"([^\"]*)\"", onclick)
            datos.update({"javax.faces.partial.ajax": "true", "javax.faces.source": boton["nombre"],
                          "javax.faces.partial.execute": (ejecutar.group(1) if ejecutar and ejecutar.group(1) else "@all"),
                          "javax.faces.partial.render": (actualizar.group(1) if actualizar and actualizar.group(1)
                                                         else "@all")})
            for nombre in datos:   # pestaña activa de la página (PrimeFaces TabView): 0 = primera, 1 = segunda...
                if nombre.endswith("_activeIndex"):
                    datos[nombre] = str(panel_n)
            cab = {"Faces-Request": "partial/ajax", "X-Requested-With": "XMLHttpRequest",
                   "Accept": "application/xml, text/xml, */*; q=0.01"}
        accion = f.accion or url_pagina
        if f.metodo == "get" and not ajax:
            r2 = self.pedir(accion + ("&" if "?" in accion else "?") + urllib.parse.urlencode(datos),
                            referente=url_pagina)
        else:
            r2 = self.pedir(accion, datos=datos, referente=url_pagina, cabeceras=cab)
        if r2.error:
            return False, f"El sitio respondió: {r2.error}"
        cuerpo = decodificar(r2.datos, r2.tipo)
        m = re.search(r"<redirect\s+url=\"([^\"]+)\"", cuerpo)
        if m:                                   # PrimeFaces: «entró, vaya a esta página»
            self.pedir(urllib.parse.urljoin(r2.url, m.group(1).replace("&amp;", "&")), referente=url_pagina)
            return True, "Sesión iniciada."
        texto = leer_html(re.sub(r"<!\[CDATA\[|\]\]>", "", cuerpo), r2.url).texto
        self.ultima_respuesta_login = ("Texto que mostró el sitio:\n" + texto[:1200] + "\n\nAvisos del sitio: "
                                       + " | ".join(re.findall(r"ui-messages[^>]*>(.{0,200})", cuerpo)[:5]))
        sigue = bool(re.search(r"type=\"password\"|type='password'", cuerpo, re.I)) if "html" in r2.tipo.lower() \
            or "xml" in r2.tipo.lower() else False
        if not sigue and ajax and not m:
            # sin redirección: se vuelve a pedir la página de entrada; si ya no muestra la clave, se entró
            r3 = self.pedir(url_login)
            if not r3.error and "html" in r3.tipo.lower():
                sigue = leer_html(decodificar(r3.datos, r3.tipo), r3.url).pide_clave()
        if sigue:
            razon = _mensaje_del_sitio(texto)
            return False, "El sitio volvió a pedir la clave" + (f" y dice: «{razon}»" if razon else "") + \
                ". Revise usuario y contraseña (si el sitio pide el correo, escríbalo completo)."
        return True, "Sesión iniciada."


def _elegir_panel(pag: Pagina, cands: list, panel: str):
    """Índice (0...) del panel de entrada que pide el usuario; None si no existe."""
    panel = (panel or "").strip()
    if not panel or len(cands) == 1:
        return 0
    if panel.isdigit():
        n = int(panel) - 1
        return n if 0 <= n < len(cands) else None
    clave = re.sub(r"[^a-z0-9]", "", panel.lower())
    for i, (_, texto) in enumerate(pag.pestanas):
        if clave and clave in re.sub(r"[^a-z0-9]", "", texto.lower()) and i < len(cands):
            return i
    return None


def _candidatos(formularios):
    """[(formulario, campo_usuario, campo_clave, botón)] uno por cada casilla de contraseña, en orden."""
    r = []
    for f in formularios:
        campos = f.campos
        for i, c in enumerate(campos):
            if c["tipo"] != "password":
                continue
            usuario = next((x for x in reversed(campos[:i]) if x["tipo"] in ("text", "email", "tel", "number")), None)
            if usuario is None:
                continue
            siguiente = next((k for k in range(i + 1, len(campos)) if campos[k]["tipo"] == "password"), len(campos))
            boton = next((x for x in campos[i + 1:siguiente] if x["tipo"] in ("submit", "image", "button")), None)
            if boton is None:
                boton = next((x for x in campos if x["tipo"] == "submit"), None)
            r.append((f, usuario, c, boton))
    return r


def _mensaje_del_sitio(texto: str) -> str:
    for linea in texto.splitlines():
        if re.search(r"inv[aá]lid|incorrect|no existe|bloquead|credencial|error|fall[oó]|no coincid|expir", linea, re.I):
            return linea.strip()[:160]
    return ""


def _resumen_formularios(url: str, pag: Pagina) -> str:
    """Qué casillas y botones tiene la página de entrada (sin ningún dato secreto), para poder ayudar."""
    L = [f"Página: {url}", f"Título: {pag.titulo}"]
    for n, f in enumerate(pag.formularios, start=1):
        L.append(f"Formulario {n}: método={f.metodo} acción={f.accion}")
        for c in f.campos:
            val = "" if c["tipo"] in ("password", "hidden") else c["valor"]
            L.append(f"  - {c['tipo']:9} nombre={c['nombre']} id={c['id']} valor={val[:40]} "
                     f"onclick={c.get('onclick', '')[:120]}")
    return "\n".join(L)


def _explicar_codigo(c: int) -> str:
    return {401: "Pide usuario y clave (401)", 403: "Sin permiso para esta cuenta (403)",
            404: "No existe (404)", 410: "Ya no existe (410)", 429: "El sitio pidió ir más despacio (429)",
            500: "Error del sitio (500)", 502: "Sitio no disponible (502)", 503: "Sitio no disponible (503)",
            504: "El sitio tardó demasiado (504)"}.get(c, f"El sitio respondió con error {c}")
