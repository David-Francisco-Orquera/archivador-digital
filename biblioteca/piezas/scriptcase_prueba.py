"""Sitio FICTICIO hecho «como ScriptCase» en 127.0.0.1, para probar sin internet ni datos reales.

Copia el comportamiento del buscador de documentos legales de Ibarra (sigm2): página pública con un marco
(/site/consulta/) → menú (/sigm8/consultadocumentos/) → buscadores (convenio: 1203 filas, contrato: 30).

Imita lo que se vio en el sitio real el 2026-12-10: exige Referer de la misma pantalla, búsqueda por
formulario F1 → index.php?nmgp_opcao=pesq, páginas con muda_qt_linhas / rec, enlaces nm_gp_submit5 cuyos
parms valen solo para la página mostrada en esa sesión, ficha con id_read_on_* y PDF por _doc.php.
Los datos son inventados.
"""
from __future__ import annotations

import html
import random
import re
import threading
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BARRIOS = ["San Antonio", "La Florida", "Chamanal", "Los Olivos", "El Ejido", "Alpachaca", "Yacucalle", "Pugacho"]
CALLES = ["Barcelona", "Los Ceibos", "Juan Montalvo", "Las Retamas", "Sucre", "Rocafuerte", "Pedro Moncayo"]


def _datos(n=1203) -> list[dict]:
    rnd = random.Random(7)
    docs = []
    for i in range(n):
        anio = 2018 + i % 8
        num = i % 300 + 1
        sigla = rnd.choice(["DPCYG", "PSM", "GPI-PS", "DGP"])
        barrio, calle = rnd.choice(BARRIOS), rnd.choice(CALLES)
        forma = rnd.choice(["CONVENIO {n}-{s}-{a} DE COGESTIÓN", "CONVENIO Nº {n:03d}-{s}-{a} DE CO-GESTIÓN",
                            "CONVENIO N° {n}/{s}/{a} DE COGESTION"])
        t = (forma.format(n=num, s=sigla, a=anio) + f" PARA LA CALLE {calle.upper()} DEL BARRIO {barrio.upper()}"
             f" DE LA PARROQUIA FICTICIA")
        docs.append({"id": i + 1, "titulo": t, "fecha": f"{1 + i % 28:02d}/{1 + i % 12:02d}/{anio}",
                     "tipo": rnd.choice(["NO ASIGNADO", "CONVENIO DE COOPERACIÓN"]),
                     "nombre": f"PERSONA FICTICIA {i + 1}", "monto": f"{1000 + i}.50 DOLARES"})
    docs[0]["titulo"] = ("CONVENIO 161-DPCYG-2025 DE COGESTIÓN ENTRE EL GOBIERNO MUNICIPAL FICTICIO Y LOS "
                         "MORADORES DE LA CALLE BARCELONA DEL BARRIO CHAMANAL")
    docs[0]["fecha"] = "28/09/2025"
    return docs


DOCS = _datos()
CONTRATOS = [{"id": 5000 + i, "titulo": f"CONTRATO FICTICIO {i + 1:03d}-2024 PARA OBRA EN BARRIO {BARRIOS[i % 8].upper()}",
              "fecha": f"{1 + i % 28:02d}/03/2024", "tipo": "OBRA", "nombre": f"CONTRATISTA {i + 1}",
              "monto": f"{5000 + i}.00 DOLARES"} for i in range(30)]
TABLAS = {"convenio": DOCS, "contrato": CONTRATOS}

PORTADA = """<html><head><title>Consulta de documentos - Municipio ficticio</title></head><body>
<h1>Consulta de documentos</h1><iframe src="{marco}/sigm8/consultadocumentos/" width="100%"></iframe></body></html>"""
MENU = """<html><body><table><tr><td>CONVENIOS<a href="{marco}/sigm8/search_ad_convenio_lectura">- Buscar</a></td>
<td>CONTRATOS<a href="{marco}/sigm8/search_ad_contrato_lectura">- Buscar</a></td></tr></table></body></html>"""
PDF = b"%PDF-1.4\n1 0 obj<</Type/Catalog>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF\n"


class Estado:
    sesiones: dict[str, dict] = {}     # script_case_init → {filtro, qt, desde, enlaces}
    bajados: list[str] = []
    pedidos_sin_referer = 0


def _app(cat):
    return f"/sigm8/search_ad_{cat}_lectura/"


def _formulario(cat, sci):
    return f"""<html><head><title>Búsqueda de {cat.capitalize()}s</title></head><body>
<form name="F1" method="post" action="./" target="nm_iframe_search_ad_{cat}_lectura_pesq">
<input type="hidden" name="script_case_init" value="{sci}">
<input type="hidden" name="nmgp_opcao" value="busca">
<input type="hidden" name="ad_documento_titulo_cond" value="qp">
<input type="text" name="ad_documento_titulo" value="">
<input type="hidden" name="ad_tipo_cond" value="eq">
<select name="ad_tipo"><option value="##@@TODO">TODO</option><option value="X##@@X">X</option></select>
<select name="ad_fecha_cond"><option value="eq">Igual</option><option value="gt">Mayor</option></select>
<input type="text" name="ad_fecha_dia" value=""><input type="hidden" name="bprocessa" value="">
<input type="hidden" name="form_condicao" value="3">
<a id="sc_b_pesq_bot" href="#">Búsqueda</a></form>
<iframe name="nm_iframe_search_ad_{cat}_lectura" src=""></iframe></body></html>"""


def _filtrados(cat, filtro):
    f = (filtro or "").lower()
    return [d for d in TABLAS.get(cat, []) if f in d["titulo"].lower()]


def _grilla(cat, sci):
    s = Estado.sesiones[sci]
    docs = _filtrados(cat, s["filtro"])
    desde = s["desde"]
    pag = docs[desde - 1: desde - 1 + s["qt"]]
    s["enlaces"] = {}
    filas = []
    for k, d in enumerate(pag, start=1):
        tok = f"{random.getrandbits(64):016x}{d['id']:x}"
        s["enlaces"][tok] = d["id"]
        parms = f"@SC_par@{sci}@SC_par@search_ad_{cat}_lectura@SC_par@{tok}"
        filas.append(
            f'<tr class="scGridFieldOdd" id="SC_ancor{k}"><td style="display:none">&nbsp;</td>'
            f'<td class="x"><span id="id_sc_field_ad_tipo_{k}">{html.escape(d["tipo"])}</span></td>'
            f'<td class="x">\n<a id="id_sc_field_ad_documento_titulo_{k}" href="javascript:nm_gp_submit5('
            f"'/sigm8/form_ad_documento_{cat}_pdf_lectura/', '{_app(cat)}', '{parms}', '_self', '', '0', '0', '', "
            f"'form_ad_documento_{cat}_pdf_lectura', '{k}')\" onmouseover=\"x()\">{html.escape(d['titulo'])}</a></td>"
            f'<td><span id="id_sc_field_ad_fecha_suscripcion_{k}">{d["fecha"]}</span></td></tr>')
    hasta = desde - 1 + len(pag)
    return f"""<html><body><script>function nm_gp_submit5(a,b,c){{}}</script>
<table>{''.join(filas)}</table>
<span>[{desde} a {hasta} de {len(docs)}]</span>
<form name="F3" method="post" action="./"><input type="hidden" name="nmgp_chave" value="">
<input type="hidden" name="nmgp_opcao" value=""><input type="hidden" name="nmgp_ordem" value="">
<input type="hidden" name="SC_lig_apl_orig" value="search_ad_{cat}_lectura"><input type="hidden" name="nmgp_parms" value="">
<input type="hidden" name="nmgp_url_saida" value=""><input type="hidden" name="script_case_init" value="{sci}"></form>
<form name="F4" method="post" action="./"><input type="hidden" name="nmgp_opcao" value="">
<input type="hidden" name="rec" value=""><input type="hidden" name="script_case_init" value="{sci}"></form>
</body></html>"""


def _ficha(cat, d):
    nombre = f"archivo_{d['id']:08x}aa.pdf"
    campos = [("titulo", "Título:", d["titulo"]), ("archivo", "Archivo:", f"CONVENIO Nº {d['id']}.pdf"),
              ("tipo", "Tipo:", d["tipo"]), ("fecha_suscripcion", "Fecha Suscripción:", d["fecha"].replace("/", "-")),
              ("suscrito_con_nombre", "Suscrito con (Nombre):", d["nombre"]), ("monto", "Monto:", d["monto"])]
    filas = "".join(f'<tr><td class="scFormLabelOdd" id="hidden_field_label_{c}"><span>{e}</span></td>'
                    f'<td><span id="id_read_on_{c}">{html.escape(v)}</span></td></tr>' for c, e, v in campos)
    apl = f"form_ad_documento_{cat}_pdf_lectura"
    return f"""<html><head><script>
var ajax_error_list = {{"titulo": {{"label": "Título:"}}}};
function nm_mostra_doc(campo1, campo2, campo3) {{
  NovaJanela = window.open ("{apl}_doc.php?script_case_init=777&nm_cod_doc=" + campo1 + "&nm_nome_doc=" + campo2);
}}</script></head><body><table>{filas}</table>
<a href="javascript:nm_mostra_doc('0', '{nombre}', '{apl}')">CONVENIO Nº {d['id']}.pdf</a>
<a href="javascript:nm_mostra_doc('0', '{nombre}', '{apl}')"><img src="pdf.png"></a></body></html>"""


class _Manejador(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _enviar(self, cuerpo, tipo="text/html; charset=UTF-8", codigo=200):
        b = cuerpo if isinstance(cuerpo, bytes) else cuerpo.encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def _referer_ok(self, app):
        ok = urllib.parse.urlsplit(self.headers.get("Referer", "")).path.startswith(app)
        if not ok:
            Estado.pedidos_sin_referer += 1
        return ok

    def _marco(self):
        # como en el sitio real: el buscador viene de OTRO servidor (www.… muestra sigm2.…); aquí 127.0.0.1 → localhost
        return f"http://localhost:{self.server.server_address[1]}"

    def do_GET(self):
        u = urllib.parse.urlsplit(self.path)
        q = dict(urllib.parse.parse_qsl(u.query))
        if u.path == "/site/consulta/":
            return self._enviar(PORTADA.replace("{marco}", self._marco()))
        if u.path == "/sigm8/consultadocumentos/":
            return self._enviar(MENU.replace("{marco}", self._marco()))
        if re.fullmatch(r"/sigm8/search_ad_\w+_lectura", u.path):
            self.send_response(301)
            self.send_header("Location", u.path + "/")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return None
        m = re.fullmatch(r"/sigm8/search_ad_(\w+?)_lectura/(index\.php)?", u.path)
        if m:
            cat = m.group(1)
            if m.group(2) and q.get("nmgp_opcao") == "pesq" and self._referer_ok(_app(cat)):
                sci = q.get("script_case_init", "")
                if sci in Estado.sesiones:
                    return self._enviar(_grilla(cat, sci))
            sci = str(random.randint(1000, 9999))
            return self._enviar(_formulario(cat, sci))
        m = re.fullmatch(r"/sigm8/(form_ad_documento_\w+_pdf_lectura)/\1_doc\.php", u.path)
        if m:
            nombre = q.get("nm_nome_doc", "")
            if q.get("script_case_init") != "777" or not nombre.startswith("archivo_"):
                return self._enviar("<html>Datos inválidos</html>")
            Estado.bajados.append(nombre)
            return self._enviar(PDF, "application/force-download")
        self._enviar("no existe", codigo=404)

    def do_POST(self):
        largo = int(self.headers.get("Content-Length") or 0)
        datos = dict(urllib.parse.parse_qsl(self.rfile.read(largo).decode("utf-8"), keep_blank_values=True))
        u = urllib.parse.urlsplit(self.path)
        m = re.fullmatch(r"/sigm8/search_ad_(\w+?)_lectura/(index\.php)?", u.path)
        if m:
            cat, app = m.group(1), _app(m.group(1))
            sci = datos.get("script_case_init", "")
            if not self._referer_ok(app):
                return self._enviar(_formulario(cat, sci))
            if datos.get("bprocessa") == "pesq":
                Estado.sesiones[sci] = {"filtro": datos.get("ad_documento_titulo", ""), "qt": 10, "desde": 1,
                                        "enlaces": {}}
                return self._enviar("<script>parent.NM_apaga_erro()</script><SCRIPT>parent.document."
                                    f"getElementById('x').src = 'index.php?nmgp_opcao=pesq&script_case_init={sci}';"
                                    "</SCRIPT>")
            s = Estado.sesiones.get(sci)
            if s is None:
                return self._enviar(_formulario(cat, sci))
            if datos.get("nmgp_opcao") == "muda_qt_linhas":
                s["qt"] = min(1000, int(datos.get("nmgp_quant_linhas") or 10))
                s["desde"] = 1
            elif datos.get("nmgp_opcao") == "rec":
                s["desde"] = int(datos.get("rec") or 1)
            return self._enviar(_grilla(cat, sci))
        m = re.fullmatch(r"/sigm8/form_ad_documento_(\w+?)_pdf_lectura/", u.path)
        if m:
            parms = datos.get("nmgp_parms", "")
            partes = parms.split("@SC_par@")
            sci = partes[1] if len(partes) > 3 else ""
            s = Estado.sesiones.get(sci)
            if s is None or partes[3] not in s["enlaces"] or datos.get("script_case_init") != sci:
                return self._enviar("<html><body>Datos inválidos</body></html>")
            d = next(x for x in DOCS + CONTRATOS if x["id"] == s["enlaces"][partes[3]])
            return self._enviar(_ficha(m.group(1), d))
        self._enviar("no existe", codigo=404)


def arrancar():
    Estado.sesiones.clear()
    Estado.bajados.clear()
    Estado.pedidos_sin_referer = 0
    srv = ThreadingHTTPServer(("127.0.0.1", 0), _Manejador)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}"
