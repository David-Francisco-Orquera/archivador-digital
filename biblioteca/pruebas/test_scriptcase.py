"""scriptcase + busqueda_tolerante contra un sitio FICTICIO «como ScriptCase» en 127.0.0.1."""
import pytest

from piezas import scriptcase, scriptcase_prueba
from piezas.busqueda_tolerante import Buscador


@pytest.fixture()
def sitio():
    srv, base = scriptcase_prueba.arrancar()
    yield base
    srv.shutdown()
    srv.server_close()


def test_reconoce_buscador_y_recorre_toda_la_tabla(sitio):
    app = sitio + "/sigm8/search_ad_convenio_lectura"
    html = scriptcase.Cliente()(scriptcase.direccion_app(app), None, scriptcase.direccion_app(app))[0].decode()
    assert scriptcase.es_buscador(html)
    b = scriptcase.Buscador(app)
    todas = []
    for filas, total in b.paginas():
        todas += filas
    assert total == len(todas) == 1203                       # 2 pedidos de 1000
    assert scriptcase.titulo_de(todas[0]).startswith("CONVENIO 161-DPCYG-2025")
    assert scriptcase_prueba.Estado.pedidos_sin_referer == 0


def test_sin_referer_no_hay_lista(sitio):
    cli = scriptcase.Cliente()
    b = scriptcase.Buscador(sitio + "/sigm8/search_ad_convenio_lectura/", pedir=lambda u, d, r: cli(u, d, ""))
    with pytest.raises(scriptcase.ErrorSitio):
        b.abrir()


def test_ficha_y_pdf_de_uno_solo(sitio, tmp_path):
    d = scriptcase_prueba.DOCS[500]
    b = scriptcase.Buscador(sitio + "/sigm8/search_ad_convenio_lectura/")
    f = b.ficha_por_titulo(d["titulo"], d["fecha"])
    assert f.titulo == d["titulo"] and f.valor("Monto") == d["monto"]
    ruta = b.bajar(f, tmp_path)
    assert ruta.read_bytes().startswith(b"%PDF") and ruta.name == "CONVENIO Nº 501.pdf"
    assert scriptcase_prueba.Estado.bajados == [f"archivo_{501:08x}aa.pdf"]


def test_fichas_de_una_pagina(sitio):
    b = scriptcase.Buscador(sitio + "/sigm8/search_ad_contrato_lectura/")
    filas, total = b.abrir()
    assert total == 30
    fichas = [b.ficha(f) for f in filas[:3]]
    assert [f.titulo for f in fichas] == [scriptcase.titulo_de(f) for f in filas[:3]]


def test_leer_lista_con_html_como_el_real():
    grilla = ('<tr><td><span id="id_sc_field_ad_contrato_fecha_contratacion_1">27/09/2004</span></td>'
              '<td><a id="id_sc_field_ad_documento_titulo_1" href="javascript:nm_gp_submit5(\'/sigm8/f/\', '
              '\'/sigm8/s/\', \'@SC_par@1@SC_par@s@SC_par@abc\', \'_self\')">CONTRATO <b>PARA</b> LA OBRA</a></td>'
              '<td><span id="id_sc_field_ad_contrato_numero_1">191-2004-PSM</span></td></tr>'
              '<td>[1 a 1 de 8940]</td>')
    filas, total = scriptcase.leer_lista(grilla)
    assert total == 8940 and filas[0]["_ficha"][0] == "/sigm8/f/"
    assert scriptcase.titulo_de(filas[0]) == "CONTRATO PARA LA OBRA"
    assert filas[0]["ad_contrato_numero"] == "191-2004-PSM"
    assert scriptcase.nombre_campo("ad_contrato_fecha_contratacion") == "Contrato fecha contratacion"


def test_busqueda_tolerante():
    t = ["CONVENIO 161-DPCYG-2025 DE COGESTIÓN CALLE BARCELONA BARRIO CHAMANAL PARROQUIA CARANQUI",
         "CONVENIO Nº 033-PSM-2020 DE CO-GESTIÓN CALLE LOS OLIVOS BARRIO SAN ANTONIO",
         "CONVENIO N° 16-DPCYG-2025 COGESTION ALPACHACA",
         "CONVENIO DE COOPERACIÓN INTERINSTITUCIONAL ENTRE EL GAD IBARRA Y EMAPA"]
    b = Buscador([{"titulo": x, "_oculto": "161"} for x in t])

    def primero(q):
        r = b.buscar(q)
        return r[0]["titulo"] if r else ""
    assert primero("161/dpcyg/2025").startswith("CONVENIO 161")
    assert primero("161DPCYG").startswith("CONVENIO 161")
    assert primero("0033 psm").startswith("CONVENIO Nº 033")
    assert primero("cogestoin caranqui").startswith("CONVENIO 161")          # letra cambiada
    assert primero("sanantonio").startswith("CONVENIO Nº 033")               # palabras juntas
    assert primero("cooperacion emapa").startswith("CONVENIO DE COOPERACIÓN")  # sin tilde, otro orden
    assert primero("convenio 16").startswith("CONVENIO N° 16")               # 16 no es 161
    assert not b.buscar("xyzxyz")
