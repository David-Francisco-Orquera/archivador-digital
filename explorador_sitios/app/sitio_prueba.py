"""Sitio web FICTICIO en esta PC (127.0.0.1) para probar el explorador sin internet ni datos reales.

Tiene: inicio público, trámites, un PDF y un Word, una página protegida con usuario/clave (formulario
tipo JSF con ViewState y botón con nombre), una página prohibida (403), enlaces peligrosos que NUNCA
deben abrirse (cerrar sesión, eliminar), un enlace a otro sitio y un robots.txt que pide no entrar a /privado.
"""
from __future__ import annotations

import io
import threading
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

USUARIO, CLAVE = "prueba", "clave-ficticia-123"


def _pdf() -> bytes:
    import pymupdf
    d = pymupdf.open()
    p = d.new_page()
    p.insert_text((72, 72), "Requisitos para la patente municipal ficticia: copia de cedula y RUC.")
    b = d.tobytes()
    d.close()
    return b


def _docx() -> bytes:
    import docx
    d = docx.Document()
    d.add_paragraph("Formulario ficticio de permiso de funcionamiento para locales comerciales.")
    s = io.BytesIO()
    d.save(s)
    return s.getvalue()


PAGINAS = {
    "/": """<html><head><title>Municipio Ficticio</title></head><body>
        <nav><a href="/tramites/">Trámites</a> <a href="/noticias/uno.html">Noticias</a>
        <a href="/sistema/bandeja">Mi bandeja</a> <a href="https://otro-sitio.example/">Otro sitio</a>
        <a href="mailto:info@example.com">Correo</a> <a href="/privado/secreto.html">Privado</a>
        <a href="/foto.jpg">Foto</a></nav>
        <p>Bienvenido al portal ficticio de pruebas.</p></body></html>""",
    "/tramites/": """<html><head><title>Trámites ciudadanos</title></head><body>
        <h1>Trámites</h1><ul><li><a href="/tramites/patente.html">Patente municipal</a></li>
        <li><a href="/docs/requisitos patente.pdf">Requisitos (PDF)</a></li>
        <li><a href="/docs/formulario.docx">Formulario (Word)</a></li>
        <li><a href="/tramites/prohibido.html">Reservado</a></li>
        <li><a href="/tramites/patente.html#arriba">Patente (ancla)</a></li></ul></body></html>""",
    "/tramites/patente.html": """<html><head><title>Patente municipal</title></head><body>
        <p>La patente se paga en ventanilla. Información sobre el impuesto de patentes.</p>
        <a href="/tramites/">Volver</a></body></html>""",
    "/noticias/uno.html": """<html><head><title>Noticia uno</title></head><body><p>Feria de emprendimiento
        en la parroquia ficticia.</p><a href="/noticias/dos.html">Siguiente</a></body></html>""",
    "/noticias/dos.html": """<html><head><title>Noticia dos</title></head><body><p>Minga comunitaria.</p>
        </body></html>""",
    "/privado/secreto.html": "<html><head><title>Secreto</title></head><body>no deberia leerse</body></html>",
}

LOGIN = """<html><head><title>Iniciar sesión</title></head><body>
<form id="frmLogin" name="frmLogin" method="post" action="/sistema/login">
<input type="hidden" name="frmLogin" value="frmLogin">
<input type="text" id="frmLogin:usuario" name="frmLogin:usuario" placeholder="Usuario">
<input type="password" id="frmLogin:clave" name="frmLogin:clave">
<button id="frmLogin:entrar" name="frmLogin:entrar" type="submit">Ingresar</button>
<input type="hidden" name="javax.faces.ViewState" value="vs-123">
</form></body></html>"""

BANDEJA = """<html><head><title>Mi bandeja</title></head><body><h1>Bandeja de tareas</h1>
<a href="/sistema/tramite?id=7">Trámite 7 de prueba</a>
<a href="/sistema/tramite2">Trámite 2 (la sesión se cierra aquí)</a>
<a href="/sistema/eliminar?id=7">Eliminar</a>
<a href="/sistema/cerrarSesion">Salir</a>
<a href="/sistema/solo-jefes">Reportes de jefatura</a></body></html>"""


LOGIN2 = """<html><head><title>OrigamiGT</title></head><body>
<form id="formMain" name="formMain" method="post" action="/sg/iniciarSesion">
<input type="hidden" name="formMain" value="formMain">
<ul><li><a href="#formMain:j_id_i:ACTIVE_DIRECTORY">Active directory</a></li>
<li><a href="#formMain:j_id_i:ORIGAMI_GT">SMART-GOB</a></li></ul>
<div id="formMain:j_id_i:ACTIVE_DIRECTORY">
<input type="text" id="u1" name="formMain:j_id_i:usuarioAD" placeholder="Identificacion">
<input type="password" id="c1" name="formMain:j_id_i:claveAD">
<button id="b1" name="formMain:j_id_i:btnAD" type="submit"
 onclick="PrimeFaces.ab({s:&quot;formMain:j_id_i:btnAD&quot;,f:&quot;formMain&quot;,u:&quot;@all&quot;});return false;">Iniciar sesion con AD</button></div>
<div id="formMain:j_id_i:ORIGAMI_GT">
<input type="text" id="u2" name="formMain:j_id_i:usuario" placeholder="Usuario">
<input type="password" id="c2" name="formMain:j_id_i:clave">
<button id="b2" name="formMain:j_id_i:btnSG" type="submit"
 onclick="PrimeFaces.ab({s:&quot;formMain:j_id_i:btnSG&quot;,f:&quot;formMain&quot;,u:&quot;@all&quot;});return false;">Acceder</button></div>
<input type="hidden" name="javax.faces.ViewState" value="vs-999">
</form></body></html>"""

SG_USUARIO, SG_CLAVE = "sgprueba", "sg-clave-ficticia"


class Sitio(BaseHTTPRequestHandler):
    visitas: list[str] = []
    sesiones: set[str] = set()
    pdf = b""
    docx = b""
    expiro = False   # el sitio saca la sesión UNA vez (como hace SmartGob a veces)

    def log_message(self, *a):
        pass

    def _enviar(self, codigo, cuerpo: bytes | str, tipo="text/html; charset=utf-8", extra=None):
        if isinstance(cuerpo, str):
            cuerpo = cuerpo.encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(cuerpo)

    def _con_sesion(self) -> bool:
        return any(f"sesion={s}" in (self.headers.get("Cookie") or "") for s in self.sesiones)

    def do_GET(self):
        ruta = urllib.parse.unquote(urllib.parse.urlsplit(self.path).path)
        Sitio.visitas.append(self.path)
        if ruta == "/robots.txt":
            return self._enviar(200, "User-agent: *\nDisallow: /privado/\n", "text/plain")
        if ruta in PAGINAS:
            return self._enviar(200, PAGINAS[ruta])
        if ruta == "/docs/requisitos patente.pdf":
            return self._enviar(200, Sitio.pdf, "application/pdf")
        if ruta == "/docs/formulario.docx":
            return self._enviar(200, Sitio.docx, "application/octet-stream",
                                {"Content-Disposition": 'attachment; filename="formulario.docx"'})
        if ruta == "/tramites/prohibido.html":
            return self._enviar(403, "<html>Prohibido</html>")
        if ruta == "/sg/iniciarSesion":
            return self._enviar(200, LOGIN2)
        if ruta.startswith("/sg/") and ruta != "/sg/iniciarSesion":
            if not self._con_sesion():
                return self._enviar(302, "", extra={"Location": "/sg/iniciarSesion"})
            return self._enviar(200, "<html><head><title>Mis tramites SmartGob</title></head><body>"
                                     "<p>Bandeja de tramites ficticia.</p></body></html>")
        if ruta == "/sistema/iniciarSesion":
            return self._enviar(200, LOGIN)
        if ruta == "/sistema/tramite2" and not Sitio.expiro and self._con_sesion():
            Sitio.expiro = True
            Sitio.sesiones.clear()
            return self._enviar(302, "", extra={"Location": "/sistema/iniciarSesion"})
        if ruta == "/sistema/tramite2" and self._con_sesion():
            return self._enviar(200, "<html><head><title>Trámite 2</title></head><body>Expediente número dos "
                                     "de prueba.</body></html>")
        if ruta.startswith("/sistema/"):
            if not self._con_sesion():
                return self._enviar(302, "", extra={"Location": "/sistema/iniciarSesion"})
            if ruta == "/sistema/bandeja":
                return self._enviar(200, BANDEJA)
            if ruta == "/sistema/tramite":
                return self._enviar(200, "<html><head><title>Trámite 7</title></head><body>Expediente de "
                                         "licencia ambiental ficticia.</body></html>")
            if ruta == "/sistema/solo-jefes":
                return self._enviar(403, "<html>Sin permiso</html>")
            if ruta in ("/sistema/eliminar", "/sistema/cerrarSesion"):
                Sitio.sesiones.clear()
                return self._enviar(200, "<html>HECHO (esto nunca debe pasar)</html>")
        return self._enviar(404, "<html>No existe</html>")

    def do_POST(self):
        largo = int(self.headers.get("Content-Length") or 0)
        datos = urllib.parse.parse_qs(self.rfile.read(largo).decode(), keep_blank_values=True)
        Sitio.visitas.append("POST " + self.path)
        if self.path == "/sg/iniciarSesion":
            ajax = self.headers.get("Faces-Request") == "partial/ajax" and datos.get("javax.faces.partial.ajax") == ["true"]
            ok2 = (ajax and datos.get("formMain:j_id_i:usuario") == [SG_USUARIO]
                   and datos.get("formMain:j_id_i:clave") == [SG_CLAVE] and "formMain:j_id_i:btnSG" in datos
                   and datos.get("javax.faces.ViewState") == ["vs-999"])
            if ok2:
                Sitio.sesiones.add("abc")
                return self._enviar(200, '<?xml version="1.0"?><partial-response><redirect url="/sg/bandeja"/>'
                                         '</partial-response>', "text/xml", {"Set-Cookie": "sesion=abc; Path=/"})
            return self._enviar(200, '<?xml version="1.0"?><partial-response><changes><update id="msgs">'
                                     '<![CDATA[<div class="ui-messages">Credenciales invalidas</div>'
                                     '<input type="password" name="x">]]></update></changes></partial-response>',
                                "text/xml")
        ok = (datos.get("frmLogin:usuario") == [USUARIO] and datos.get("frmLogin:clave") == [CLAVE]
              and datos.get("javax.faces.ViewState") == ["vs-123"] and "frmLogin:entrar" in datos)
        if self.path == "/sistema/login" and ok:
            Sitio.sesiones.add("abc")
            return self._enviar(302, "", extra={"Location": "/sistema/bandeja", "Set-Cookie": "sesion=abc; Path=/"})
        return self._enviar(200, LOGIN)


def arrancar():
    """Devuelve (servidor, dirección). Cerrar con servidor.shutdown(); servidor.server_close()."""
    Sitio.visitas, Sitio.sesiones, Sitio.expiro = [], set(), False
    Sitio.pdf, Sitio.docx = _pdf(), _docx()
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Sitio)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}/"
