"""Pruebas de las herramientas integradas: Buscar en el indice y Quitar repetidos."""
from __future__ import annotations

import os
import time
import zipfile

import pymupdf as fitz
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
QtWidgets = pytest.importorskip("PySide6.QtWidgets")

from herramientas import buscador_motor, repetidos_contenido, repetidos_motor  # noqa: E402

_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def _docx(ruta, filas):
    def p(t):
        return f"<w:p><w:r><w:t>{t}</w:t></w:r></w:p>"
    tabla = "<w:tbl>" + "".join("<w:tr>" + "".join(f"<w:tc>{p(c)}</w:tc>" for c in f) + "</w:tr>"
                                for f in filas) + "</w:tbl>"
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {_NS}><w:body>{tabla}</w:body></w:document>")


def _pdf(ruta, texto):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    d.new_page().insert_textbox(fitz.Rect(60, 60, 550, 780), texto, fontsize=11)
    d.save(ruta)
    d.close()


@pytest.fixture(scope="module")
def app():
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


def _cerrar(app, w):
    """Destruye la pantalla mientras QApplication existe (evita fallos al salir de Python)."""
    from PySide6.QtCore import QCoreApplication, QEvent
    w.close()
    w.deleteLater()
    QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
    app.processEvents()


def _esperar(app, condicion, segundos=60):
    fin = time.time() + segundos
    while time.time() < fin:
        app.processEvents()
        if condicion():
            return True
        time.sleep(0.05)
    return False


# ------------------------------------------------------------------ buscador
def test_buscador_encuentra_por_numero_dentro_del_pdf(tmp_path):
    docs = tmp_path / "docs"
    _pdf(docs / "2020-08-20_Certificacion.pdf",
         "CERTIFICACION PRESUPUESTARIA Nro. 000531\nIbarra, 20 de agosto de 2020\nPor USD 231.000,00 " * 3)
    _pdf(docs / "2021-02-05_Acta de entrega recepcion_SIN_NUMERO.pdf",
         "ACTA DE ENTREGA RECEPCION\nIbarra, 5 de febrero de 2021\nSe recibe la obra " * 3)
    indice = tmp_path / "indice" / "indice.docx"
    indice.parent.mkdir()
    _docx(indice, [["N.º", "DOCUMENTO"],
                   ["1", "Certificación presupuestaria Nro. 000531 (USD 231.000,00) | 20/08/2020"],
                   ["2", "Acta de entrega recepción | 05/02/2021"]])
    renglones = buscador_motor.leer_indice(str(indice))
    assert len(renglones) == 2
    b = buscador_motor.Biblioteca()
    b.escanear([str(docs)])
    b.leer_contenido(buscador_motor.CacheTextos(str(tmp_path / "cache.json")))
    buscador_motor.emparejar(renglones, b)
    assert renglones[0].elegido.nombre.startswith("2020-08-20_Certificacion")
    assert renglones[1].elegido.nombre.startswith("2021-02-05_Acta")


def test_pantalla_buscador_busca_en_segundo_plano(app, tmp_path):
    from gui.buscador import PantallaBuscador
    docs = tmp_path / "docs"
    _pdf(docs / "Oficio 2021-0017.pdf", "OFICIO Nro. 2021-0017\nIbarra, 3 de marzo de 2021\nAsunto: pedido " * 3)
    indice = tmp_path / "indice.docx"
    _docx(indice, [["1", "Oficio Nro. 2021-0017 | 03/03/2021"]])
    p = PantallaBuscador()
    p.e_indice.setText(str(indice))
    p.carpetas.lista.addItem(str(docs))
    p.buscar()
    assert _esperar(app, lambda: not p.ocupado() and p.tabla.rowCount() == 1)
    assert p.tabla.item(0, 3).text() == "Oficio 2021-0017.pdf"
    p.guardarPreferencias()
    from gui.herramientas_comun import ruta_datos
    assert os.path.exists(ruta_datos("buscador_indice.json"))
    _cerrar(app, p)


# ------------------------------------------------------------------ repetidos
def test_repetidos_identicos_cuarentena_y_devolver(tmp_path):
    c = tmp_path / "carpeta"
    c.mkdir()
    (c / "informe.pdf").write_bytes(b"%PDF-1.4 contenido igual" * 100)
    (c / "informe - copia.pdf").write_bytes(b"%PDF-1.4 contenido igual" * 100)
    (c / "otro.pdf").write_bytes(b"%PDF-1.4 distinto" * 100)
    grupos, total, errores = repetidos_motor.buscar_repetidos([str(c)])
    assert total == 3 and len(grupos) == 1
    g = grupos[0]
    assert g.archivos[g.conservar].nombre == "informe.pdf"   # no conserva la "copia"
    pares = [(a, g.archivos[g.conservar]) for a in g.sobrantes()]
    movidos, fallidos, sesiones = repetidos_motor.mover_a_cuarentena(pares)
    assert len(movidos) == 1 and not fallidos
    assert not (c / "informe - copia.pdf").exists()
    n, fallidos = repetidos_motor.restaurar_sesion(sesiones[0])
    assert n == 1 and (c / "informe - copia.pdf").exists()


def test_repetidos_mismo_texto_queda_para_revisar(tmp_path):
    c = tmp_path / "c"
    texto = ("MEMORANDO Nro. IMI-OC-2021-00732-M Ibarra, 14 de abril de 2021 PARA: Director ASUNTO: "
             "Designacion de administrador del convenio con texto suficiente para comparar ") * 4
    _pdf(c / "a.pdf", texto)
    d = fitz.open()
    d.new_page().insert_textbox(fitz.Rect(40, 40, 570, 800), texto, fontsize=10)
    d.save(c / "b.pdf")
    d.close()
    cache = repetidos_contenido.Cache(str(tmp_path / "cache.json"))
    grupos, _, _ = repetidos_motor.buscar_repetidos([str(c)], leer_texto=True, cache=cache)
    assert len(grupos) == 1 and grupos[0].tipo == "texto"
    assert grupos[0].por_confirmar and not grupos[0].sobrantes()   # no se quita sin confirmar


def test_pantalla_repetidos_muestra_grupos(app, tmp_path):
    from gui.repetidos import PantallaRepetidos
    c = tmp_path / "c"
    c.mkdir()
    for n in ("x.docx", "x (1).docx"):
        (c / n).write_bytes(b"mismo" * 500)
    p = PantallaRepetidos()
    p.carpetas.lista.addItem(str(c))
    p.c_texto.setChecked(False)
    p.buscar()
    assert _esperar(app, lambda: not p.ocupado() and p.arbol.topLevelItemCount() == 1)
    grupo = p.arbol.topLevelItem(0)
    assert grupo.childCount() == 2
    assert sorted(grupo.child(i).text(1) for i in range(2)) == ["SE CONSERVA", "se quita"]
    assert "Se quitarían 1" in p.lbl_resumen.text()
    _cerrar(app, p)


def test_ventana_tiene_todas_las_pantallas_en_orden_del_cierre(app, tmp_path, monkeypatch):
    from PySide6.QtCore import Qt
    from salida import revision
    monkeypatch.setattr(revision, "rutaBaseCorrecciones", lambda: tmp_path / "correcciones.sqlite")
    from gui.ventana import VentanaPrincipal
    v = VentanaPrincipal()
    claves = [v.menu.item(i).data(Qt.UserRole) for i in range(v.menu.count())]
    assert [c for c in claves if c] == ["inicio", "carpetas", "repetidos", "cargar", "progreso",
                                        "revision", "paquete", "sercop", "entrega", "escaneado", "quipux",
                                        "buscador", "config"]
    assert v.paginas.count() == 13
    _cerrar(app, v)
