"""Buscador de documentos legales (Ibarra) contra una copia FICTICIA del sitio en 127.0.0.1."""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402


@pytest.fixture()
def sigm(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    rutas.NOMBRE = "Explorador de sitios"
    from app import sigm_prueba
    srv, base = sigm_prueba.arrancar()
    yield base, sigm_prueba
    srv.shutdown()
    srv.server_close()


def test_lista_completa_en_paginas_de_1000(sigm):
    from app import legales
    base, fake = sigm
    s = legales.Sitio(base, espera=0)
    filas = s.lista("convenio")
    assert len(filas) == len(fake.DOCS) == 1203            # 2 páginas de 1000
    assert filas[0]["titulo"].startswith("CONVENIO 161-DPCYG-2025")
    assert filas[0]["fecha"] == "28/09/2025" and filas[0]["tipo"]
    assert fake.Estado.pedidos_sin_referer == 0


def test_sin_referer_el_sitio_no_da_la_lista(sigm):
    from app import legales, web
    base, _ = sigm

    class SinReferer(web.Cliente):
        def pedir(self, url, datos=None, referente="", cabeceras=None):
            return super().pedir(url, datos, "", cabeceras)
    s = legales.Sitio(base, cliente=SinReferer(0))
    with pytest.raises(legales.ErrorSitio):
        s.lista("convenio")


def test_ficha_y_pdf_de_uno_solo(sigm, tmp_path):
    from app import legales
    base, fake = sigm
    s = legales.Sitio(base, espera=0)
    titulo = fake.DOCS[500]["titulo"]
    f = s.ficha("convenio", titulo, fake.DOCS[500]["fecha"])
    assert f.titulo == titulo
    assert f.valor("Monto") == fake.DOCS[500]["monto"]
    assert f.pdf and "_doc.php" in f.pdf
    ruta = s.bajar(f, tmp_path / "pdf")
    assert ruta.read_bytes().startswith(b"%PDF") and ruta.name == "CONVENIO Nº 501.pdf"
    assert fake.Estado.bajados == [f"archivo_{501:08x}aa.pdf"]          # solo ese


def test_actualizar_guarda_lista_y_abrir_documento(sigm):
    from app import busqueda_legal, legales
    base, fake = sigm
    s = legales.Sitio(base, espera=0)
    r = legales.actualizar(None, ["convenio"], sitio=s)
    assert r["hechas"] == {"convenio": 1203} and not r["errores"]
    lista = legales.Lista()
    try:
        filas = lista.filas(["convenio"])
        assert len(filas) == 1203 and "convenio" in lista.estado()
    finally:
        lista.cerrar()
    res = busqueda_legal.Buscador(filas).buscar("Nº161 DPCYG 2025 barcelona")
    assert res[0]["titulo"].startswith("CONVENIO 161-DPCYG-2025")
    out = legales.abrir_documento(None, "convenio", res[0]["titulo"], res[0]["fecha"], sitio=s)
    assert out["archivo"].exists() and out["ficha_txt"].exists()
    assert "Monto" in out["ficha_txt"].read_text(encoding="utf-8")
    assert len(fake.Estado.bajados) == 1


def test_busqueda_tolerante():
    from app.busqueda_legal import Buscador
    t = ["CONVENIO 161-DPCYG-2025 DE COGESTIÓN CALLE BARCELONA BARRIO CHAMANAL PARROQUIA CARANQUI",
         "CONVENIO Nº 033-PSM-2020 DE CO-GESTIÓN CALLE LOS OLIVOS BARRIO SAN ANTONIO",
         "CONVENIO N° 16-DPCYG-2025 COGESTION ALPACHACA",
         "CONVENIO DE COOPERACIÓN INTERINSTITUCIONAL ENTRE EL GAD IBARRA Y EMAPA"]
    b = Buscador([{"cat": "convenio", "titulo": x, "fecha": "", "tipo": "", "numero": "", "persona": "",
                   "cedula": ""} for x in t])

    def primero(q):
        r = b.buscar(q)
        return r[0]["titulo"] if r else ""
    assert primero("161/dpcyg/2025").startswith("CONVENIO 161")
    assert primero("161DPCYG") .startswith("CONVENIO 161")
    assert primero("0033 psm").startswith("CONVENIO Nº 033")
    assert primero("33-PSM-2020").startswith("CONVENIO Nº 033")
    assert primero("cogestoin caranqui").startswith("CONVENIO 161")          # letra cambiada
    assert primero("sanantonio").startswith("CONVENIO Nº 033")               # palabras juntas
    assert primero("cooperacion emapa").startswith("CONVENIO DE COOPERACIÓN")  # sin tilde y otro orden
    assert primero("convenio 16").startswith("CONVENIO N° 16")               # 16 no es 161
    assert not b.buscar("xyzxyz")


def test_leer_lista_y_ficha_con_html_como_el_real():
    from app import legales
    grilla = ('<tr><td><span id="id_sc_field_ad_contrato_fecha_contratacion_1">27/09/2004</span></td>'
              '<td><a id="id_sc_field_ad_documento_titulo_1" href="javascript:nm_gp_submit5(\'/sigm8/f/\', '
              '\'/sigm8/s/\', \'@SC_par@1@SC_par@s@SC_par@abc\', \'_self\')">CONTRATO <b>PARA</b> LA OBRA</a></td>'
              '<td><span id="id_sc_field_ad_contrato_cedula_persona_1">1700000000</span></td>'
              '<td><span id="id_sc_field_ciu_ciudadano_ciu_nombre_completo_1">PEREZ ANA</span></td>'
              '<td><span id="id_sc_field_ad_contrato_numero_1">191-2004-PSM</span></td></tr>'
              '<td>[1 a 1 de 8940]</td>')
    filas, total = legales.leer_lista(grilla)
    assert total == 8940 and filas[0]["_ficha"][0] == "/sigm8/f/"
    r = legales.resumir_fila("contrato", filas[0])
    assert r == {"cat": "contrato", "titulo": "CONTRATO PARA LA OBRA", "fecha": "27/09/2004", "tipo": "",
                 "numero": "191-2004-PSM", "persona": "PEREZ ANA", "cedula": "1700000000"}
