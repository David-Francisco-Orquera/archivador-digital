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
</form>
<div id="aviso"></div>
<script>
var paneles = document.querySelectorAll('#formMain > div[id^="formMain:j_id_i"]');
paneles[1].style.display = 'none';
document.querySelectorAll('ul a').forEach(function(a, i){
  a.addEventListener('click', function(e){ e.preventDefault(); paneles.forEach(function(p, j){ p.style.display = (i === j) ? 'block' : 'none'; }); }); });
var PrimeFaces = {ab: function(o){
  var f = document.getElementById(o.f), fd = new FormData(f);
  var datos = new URLSearchParams(); fd.forEach(function(v, k){ datos.append(k, v); });
  datos.append(o.s, o.s); datos.append('javax.faces.partial.ajax', 'true'); datos.append('javax.faces.source', o.s);
  datos.append('javax.faces.partial.execute', '@all'); datos.append('javax.faces.partial.render', '@all');
  var x = new XMLHttpRequest(); x.open('POST', f.action);
  x.setRequestHeader('Faces-Request', 'partial/ajax'); x.setRequestHeader('Content-Type', 'application/x-www-form-urlencoded');
  x.onload = function(){ var m = /<redirect url="([^"]+)"/.exec(x.responseText);
    if (m) { location.href = m[1]; } else { document.getElementById('aviso').textContent = 'Credenciales invalidas'; } };
  x.send(datos.toString()); }};
</script></body></html>"""

JS_HOME = """<html><head><title>Portal JS</title></head><body>
<ul class="layout-menu">
 <li><a href="#" id="t1">Administrativo</a>
   <ul style="display:none">
     <li><a href="#" onclick="cargar('reportes');return false;">Reportes</a></li>
     <li><a href="/js/directo.html">Enlace directo</a></li>
     <li><a href="#" onclick="cargar('peligro');return false;">Eliminar todo</a></li>
   </ul></li>
 <li><a href="#" onclick="cargar('ayuda');return false;">Mesa de ayuda</a></li>
 <li><a href="#" id="t2">Talento Humano</a>
   <ul style="display:none"><li><a href="#" onclick="cargar('vacaciones');return false;">Vacaciones</a></li></ul></li>
</ul>
<div id="contenido">Bienvenido al portal con JavaScript.</div>
<script>
document.querySelectorAll('li > a[id^=t]').forEach(function(a){
  a.addEventListener('click', function(e){ e.preventDefault(); var u=a.parentElement.querySelector('ul');
    u.style.display = u.style.display === 'none' ? 'block' : 'none'; }); });
function cargar(x){ fetch('/js/frag?x=' + x).then(function(r){return r.text();})
  .then(function(h){ document.getElementById('contenido').innerHTML = h; }); }
</script></body></html>"""

JS_FRAG = {
    "reportes": 'Reporte mensual de tramites ficticio. <a href="/js/profundo.html">Detalle del reporte</a> '
                '<a href="/docs/formulario.docx">Formulario</a>',
    "ayuda": "Mesa de ayuda: telefono ficticio 062-000000.",
    "vacaciones": "Solicitud de vacaciones ficticia, pestanas: <a href='#' onclick=\"cargar('ayuda');return false;\">Ver ayuda</a>",
    "peligro": "ESTO NO DEBE VERSE: se eliminaron datos",
}

SG_USUARIO, SG_CLAVE = "sgprueba", "sg-clave-ficticia"

# ---- Sitio con MÓDULOS (como SmartGob): cada /m.../ tiene su propia sesión y su propia entrada
MOD_LOGIN = """<html><head><title>Entrada {mod}</title></head><body>
<form method="post" action="/{mod}/login"><input type="text" name="u" placeholder="Usuario">
<input type="password" name="c"><button type="submit">Ingresar</button></form><div>{aviso}</div></body></html>"""

MOD_MENU = """<ul class="layout-menu">
 <li><a href="/madmin/bienvenida" onclick="customfunction()">Inicio</a></li>
 <li><a href="/madmin/proveedores" onclick="customfunction()">Proveedores</a></li>
 <li><a href="/mcompras/bandeja" onclick="customfunction()">Bandeja de compras</a></li>
 <li><a href="/mcerrado/reporte" onclick="customfunction()">Reporte cerrado</a></li>
</ul><script>function customfunction(){ fetch('/mlog'); }</script>"""

MOD_PROVEEDORES = """<html><head><title>Proveedores</title></head><body>""" + MOD_MENU + """
<div class="layout-content"><h2>Registro de proveedores</h2>
<label for="ident">Identificación:</label><input type="text" id="ident">
<label for="tipo_input">Tipo:</label><select id="tipo_input"><option>-Seleccionar-</option><option>Proveedor</option><option>Cliente</option></select>
<button type="button" onclick="document.getElementById('res').textContent='Resultados de la busqueda ficticia'"><i class="fa fa-search"></i> Buscar</button>
<button type="button" onclick="fetch('/mpeligro?x=guardar')"><i class="fa fa-save"></i> Guardar</button>
<div id="res"></div>
<div class="ui-datatable"><table><thead><tr><th><span class="ui-column-title">Identificación</span></th>
<th><span class="ui-column-title">Razón social</span></th><th>Acciones</th></tr></thead><tbody id="filas"></tbody></table>
<div class="ui-paginator"><span class="ui-paginator-current">Mostrando 1-3 de 4908</span>
<a href="#" class="ui-paginator-page" onclick="pag(1);return false;">1</a><a href="#" class="ui-paginator-page" onclick="pag(2);return false;">2</a>
<a href="#" class="ui-paginator-page" onclick="pag(3);return false;">3</a>
<a href="#" class="ui-paginator-next" aria-label="Página siguiente" onclick="pag(actual+1);return false;"><span>N</span></a>
<a href="#" class="ui-paginator-last" aria-label="Última página" onclick="pag(1636);return false;"><span>E</span></a></div></div>
<div id="dlg" style="display:none"><label for="nom">Nombre del proveedor</label><input type="text" id="nom">
<button type="button" onclick="fetch('/mpeligro?x=guardar-dialogo')">Guardar</button></div>
</div>
<script>var actual = 1;
function pag(n){ actual = n; fetch('/mpag?n=' + n); var h = '';
  for (var i = 1; i <= 3; i++) { var k = (n - 1) * 3 + i;
    h += '<tr><td>' + (1700000000 + k) + '</td><td>Proveedor ficticio ' + k + '</td><td>' +
      '<a href="#" class="ui-commandlink" title="Editar" onclick="fetch(\\'/meditar\\');document.getElementById(\\'dlg\\').style.display=\\'block\\';return false;"><i class="fa fa-edit">E</i></a> ' +
      '<a href="#" class="ui-commandlink" title="Eliminar" onclick="fetch(\\'/mpeligro?x=eliminar\\');return false;"><i class="fa fa-trash">X</i></a></td></tr>'; }
  document.getElementById('filas').innerHTML = h; }
pag(1);</script></body></html>"""


class Sitio(BaseHTTPRequestHandler):
    visitas: list[str] = []
    sesiones: set[str] = set()
    pdf = b""
    docx = b""
    peligro_tocado = False
    ultimo_post: dict = {}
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

    logins: dict = {}
    paginas_tabla: list = []
    editar_abierto = False

    def _mod(self, ruta: str):
        """Sitio con módulos: cada uno pide su propia entrada (cookie por módulo)."""
        mod = ruta.strip("/").split("/")[0]
        if mod not in ("madmin", "mcompras", "mcerrado"):
            return None
        if ruta.endswith("/iniciarSesion"):
            return self._enviar(200, MOD_LOGIN.format(mod=mod, aviso=""))
        if f"{mod}=1" not in (self.headers.get("Cookie") or ""):
            return self._enviar(302, "", extra={"Location": f"/{mod}/iniciarSesion"})
        if ruta == "/madmin/bienvenida":
            return self._enviar(200, "<html><head><title>Bienvenido</title></head><body>" + MOD_MENU +
                                "<div class='layout-content'>Bienvenido al sistema de módulos ficticio.</div></body></html>")
        if ruta == "/madmin/proveedores":
            return self._enviar(200, MOD_PROVEEDORES)
        if ruta == "/mcompras/bandeja":
            return self._enviar(200, "<html><head><title>Bandeja de compras</title></head><body>" + MOD_MENU +
                                "<div class='layout-content'>Compras ficticias pendientes: catálogo electrónico.</div></body></html>")
        return self._enviar(404, "<html>No existe</html>")

    def _con_sesion(self) -> bool:
        return any(f"sesion={s}" in (self.headers.get("Cookie") or "") for s in self.sesiones)

    def do_GET(self):
        ruta = urllib.parse.unquote(urllib.parse.urlsplit(self.path).path)
        Sitio.visitas.append(self.path)
        if ruta in ("/mlog",):
            return self._enviar(200, "ok", "text/plain")
        if ruta == "/mpag":
            Sitio.paginas_tabla.append(urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query).get("n", [""])[0])
            return self._enviar(200, "ok", "text/plain")
        if ruta == "/meditar":
            Sitio.editar_abierto = True
            return self._enviar(200, "ok", "text/plain")
        if ruta == "/mpeligro":
            Sitio.peligro_tocado = True
            return self._enviar(200, "ok", "text/plain")
        r = self._mod(ruta)
        if r is not None or ruta.strip("/").split("/")[0] in ("madmin", "mcompras", "mcerrado"):
            return r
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
        if ruta == "/js/":
            return self._enviar(200, JS_HOME)
        if ruta == "/js/frag":
            x = urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query).get("x", [""])[0]
            if x == "peligro":
                Sitio.peligro_tocado = True
            return self._enviar(200, JS_FRAG.get(x, "nada"))
        if ruta in ("/js/directo.html", "/js/profundo.html"):
            return self._enviar(200, f"<html><head><title>{ruta[4:-5]}</title></head><body>Pagina {ruta[4:-5]} "
                                     "con contenido ficticio.<a href='/js/'>Inicio</a></body></html>")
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
        Sitio.ultimo_post = {k: v for k, v in datos.items()}
        mod = self.path.strip("/").split("/")[0]
        if mod in ("madmin", "mcompras", "mcerrado") and self.path.endswith("/login"):
            Sitio.logins[mod] = Sitio.logins.get(mod, 0) + 1
            if mod != "mcerrado" and datos.get("u") == [USUARIO] and datos.get("c") == [CLAVE]:
                destino = {"madmin": "/madmin/bienvenida", "mcompras": "/mcompras/bandeja"}[mod]
                return self._enviar(302, "", extra={"Location": destino, "Set-Cookie": f"{mod}=1; Path=/{mod}"})
            return self._enviar(200, MOD_LOGIN.format(mod=mod, aviso="Credenciales inválidas"))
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
    Sitio.visitas, Sitio.sesiones, Sitio.expiro, Sitio.peligro_tocado = [], set(), False, False
    Sitio.logins, Sitio.paginas_tabla, Sitio.editar_abierto = {}, [], False
    Sitio.pdf, Sitio.docx = _pdf(), _docx()
    srv = ThreadingHTTPServer(("127.0.0.1", 0), Sitio)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}/"
