"""Bajar los PDF de un proceso del SERCOP a la carpeta del convenio (pedido de David 2026-12-18).
Datos FICTICIOS; el portal se reemplaza por un servidor local."""
from __future__ import annotations

import os
from pathlib import Path

import pytest

from salida import sercop_archivos as A

PDF = b"%PDF-1.4\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n"


@pytest.fixture
def convenio(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    (c / "00_CONTROL").mkdir(parents=True)
    (c / "01_HABILITANTES").mkdir()
    return c


def test_carpeta_del_convenio(convenio):
    excel = convenio / "00_CONTROL" / "89-PSM-2022_00_REGISTRO-MAESTRO.xlsx"
    assert A.carpetaConvenio(excel) == convenio
    assert A.carpetaConvenio(convenio / "09_INFORME_CIERRE" / "x.docx") == convenio


def test_solo_el_portal():
    assert A.permitido("https://www.compraspublicas.gob.ec/ProcesoContratacion/compras/PC/x.cpe")
    assert A.permitido("https://portal.compraspublicas.gob.ec/a")
    assert not A.permitido("http://www.compraspublicas.gob.ec/a")          # sin https no
    assert not A.permitido("https://compraspublicas.gob.ec.malo.com/a")
    assert not A.permitido("https://www.google.com")


def test_enlaces_solo_pdf_y_sin_repetir():
    base = "https://www.compraspublicas.gob.ec/ProcesoContratacion/compras/"
    enlaces = [{"url": base + "bajarArchivo.cpe?Archivo=abc", "texto": "Acta entrega recepción definitiva"},
               {"url": base + "bajarArchivo.cpe?Archivo=abc", "texto": "repetido"},
               {"url": base + "docs/pliego.pdf", "texto": "Pliego"},
               {"url": base + "docs/planos.dwg", "texto": "Planos"},
               {"url": base + "docs/oferta.docx", "texto": "Oferta"},
               {"url": base + "PC/informacionProcesoContratacion2.cpe?id=1", "texto": "Resumen"},
               {"url": "https://otro.com/a.pdf", "texto": "afuera"},
               {"url": base + "docs/ya.pdf", "texto": "ya decidido"},
               {"url": base + "bajarArchivo.cpe?Archivo=xyz", "texto": "Descargar",
                "fila": "Contrato firmado Descargar"}]
    r = A.enlacesDeArchivos(enlaces, {base + "docs/ya.pdf"})
    assert [e["texto"] for e in r] == ["Acta entrega recepción definitiva", "Pliego", "Contrato firmado"]


def test_sirve_va_a_habilitantes_y_no_es_se_borra(convenio):
    reg = A.Descargas(convenio)
    cod = "COTO-GADPRLC-2022-02"
    c = reg.carpetaDe(cod)
    (c / "acta.pdf").write_bytes(PDF)
    (c / "otro.pdf").write_bytes(PDF)
    (c / "pagina.pdf").write_bytes(b"<html>no es pdf</html>")
    a1 = reg.agregar(cod, "u1", "Acta de entrega recepción provisional", c / "acta.pdf")
    a2 = reg.agregar(cod, "u2", "Certificación", c / "otro.pdf")
    assert reg.agregar(cod, "u3", "x", c / "pagina.pdf") is None and not (c / "pagina.pdf").exists()
    assert a1["acta"] and not a2["acta"]
    destino = reg.sirve(cod, a1)
    assert destino.parent == convenio / "01_HABILITANTES"
    assert destino.name.startswith("SERCOP_COTO-GADPRLC-2022-02_") and destino.exists()
    reg.noEs(cod, a2)
    assert not (c / "otro.pdf").exists()
    # se recuerda: lo descartado y lo que no era PDF no se vuelve a bajar
    reg2 = A.Descargas(convenio)
    assert {"u1", "u2", "u3"} <= reg2.vistos(cod)
    res = reg2.resumen(cod)
    assert res["sirven"] == [destino.name] and res["acta"] == destino.name and res["pendientes"] == 0


def test_nombre_legible():
    assert A.nombrePdf("Acta Entrega Recepción.pdf", "bajarArchivo.cpe") == "Acta Entrega Recepción.pdf"
    assert A.nombrePdf("", "documento_123.pdf") == "documento_123.pdf"
    assert A.nombrePdf("Ver", "x.pdf") == "x.pdf"


def test_js_pone_el_codigo():
    js = A.jsPonerCodigo('MCO-GAD"X-1')
    assert '"MCO-GAD\\"X-1"' in js and "%CODIGO%" not in js


# ---------------------------------------------------------------- ventana (PC de prueba)
def test_visor_y_decisiones(convenio):
    pytest.importorskip("fitz")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    pytest.importorskip("PySide6")
    import fitz
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from gui.sercop_archivos import VentanaArchivosSercop
    reg = A.Descargas(convenio)
    cod = "MCO-GADPRLC-2023-01"
    c = reg.carpetaDe(cod)
    for n in ("uno", "dos"):
        d = fitz.open()
        d.new_page().insert_text((72, 72), f"Documento {n}")
        d.save(str(c / f"{n}.pdf"))
        reg.agregar(cod, f"u-{n}", f"Documento {n}", c / f"{n}.pdf")
    v = VentanaArchivosSercop([{"codigo": cod, "objeto": "MEJORAMIENTO ESTADIO"}], convenio, con_navegador=False)
    assert v.lista.count() == 2 and v.b_si.isEnabled()
    v._sirve()
    assert (convenio / "01_HABILITANTES").glob("SERCOP_*uno*.pdf")
    v._noEs()
    assert not (c / "dos.pdf").exists() and v.cambios
    v.close()


@pytest.mark.skipif(os.name != "nt", reason="navegador interno: en la PC de prueba (Windows)")
def test_navegador_baja_solo_los_pdf(convenio, tmp_path):
    """Con un portal de mentira en esta PC: abre la página, junta los enlaces y baja solo el PDF."""
    import http.server
    import threading
    import time
    from PySide6.QtCore import QCoreApplication, QEventLoop, Qt, QTimer, QUrl
    QCoreApplication.setAttribute(Qt.ApplicationAttribute.AA_ShareOpenGLContexts, True)
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    web = tmp_path / "web"
    web.mkdir()
    import fitz
    d = fitz.open()
    d.new_page().insert_text((72, 72), "ACTA DE ENTREGA RECEPCION")
    d.save(str(web / "acta.pdf"))
    (web / "oferta.docx").write_bytes(b"PK no")
    (web / "proceso.html").write_text(
        '<html><body><table><tr><td>Acta entrega recepcion</td><td><a href="acta.pdf">Descargar</a></td></tr>'
        '<tr><td>Oferta</td><td><a href="oferta.docx">Descargar</a></td></tr></table>'
        '<a href="https://otro.com/x.pdf">afuera</a></body></html>', encoding="utf-8")

    class H(http.server.SimpleHTTPRequestHandler):
        def __init__(self, *a, **k):
            super().__init__(*a, directory=str(web), **k)

        def log_message(self, *a):
            pass
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}/"
    from gui.sercop_archivos import VentanaArchivosSercop
    v = VentanaArchivosSercop([{"codigo": "MCO-PRUEBA-2023-01", "objeto": "x"}], convenio, hosts_extra=(base,))
    v.page.load(QUrl(base + "proceso.html"))
    bucle = QEventLoop()
    v.page.loadFinished.connect(lambda _ok: bucle.quit())
    QTimer.singleShot(20000, bucle.quit)
    bucle.exec()
    v._bajar()
    fin = time.monotonic() + 40
    while time.monotonic() < fin and not v.reg.archivos("MCO-PRUEBA-2023-01"):
        QApplication.processEvents()
        time.sleep(0.05)
    arch = v.reg.archivos("MCO-PRUEBA-2023-01")
    srv.shutdown()
    v.close()
    assert len(arch) == 1 and arch[0]["acta"] and arch[0]["nombre"].lower().startswith("acta entrega")
    assert not list((convenio / A.DESCARGAS).rglob("*.docx"))
