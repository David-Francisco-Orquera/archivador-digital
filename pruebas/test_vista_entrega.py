"""Ventana «Revisar con vista previa» de la carpeta de entrega."""
import os
from pathlib import Path

import fitz
import pytest

pytest.importorskip("PySide6")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


def _resultados(tmp_path: Path):
    from salida.entrega import EXTRAIDO, NO_COINCIDE, EntradaIndice, Pedido, Resultado
    pdf = tmp_path / "11 - Contrato 003-MCO-GADAM-2021.pdf"
    d = fitz.open()
    for t in ("Memorando Nro. IMI-OC-2021-01135-M", "Hoja dos"):
        d.new_page().insert_text((72, 72), t)
    d.save(pdf)
    e1 = EntradaIndice("11", "Contrato 003-MCO-GADAM-2021", "", None, "A")
    e2 = EntradaIndice("12", "Acta de recepción definitiva 001-2022", "", None, "A")
    return [Resultado(e1, Pedido("Contrato.pdf"), EXTRAIDO, origen=tmp_path / "grande.pdf",
                      destino=pdf, observacion="Se sacaron 2 hojas."),
            Resultado(e2, Pedido("acta.pdf"), NO_COINCIDE, observacion="Eran comprobantes.")]


def test_vista_muestra_hojas_filtra_y_copia(tmp_path):
    from PySide6.QtWidgets import QApplication
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega, hojasComoImagen, textoParaClaude
    app = QApplication.instance() or QApplication([])
    res = _resultados(tmp_path)
    imgs, total = hojasComoImagen(res[0].destino, 500)
    assert total == 2 and len(imgs) == 2 and imgs[0].width() == 500
    dlg = VistaEntrega(res, COLOR, tmp_path)
    assert dlg.lista.rowCount() == 1         # abre en lo pendiente (el acta que no es)
    dlg.filtro.setCurrentIndex(1)            # Todos
    assert dlg.lista.rowCount() == 2
    assert dlg.hojas_v.count() == 4          # 2 etiquetas «Hoja n» + 2 imágenes
    assert "2 hoja(s)" in dlg.lbl_archivo.text()
    dlg._mover(1)                            # el que no tiene archivo
    assert dlg.hojas_v.count() == 0 and not dlg.b_abrir.isEnabled()
    dlg.filtro.setCurrentIndex(3)            # solo «No es el documento / no encontrados»
    assert dlg.lista.rowCount() == 1
    texto = textoParaClaude(res[0], "es un memorando")
    assert "Fila 11" in texto and "Mi observación: es un memorando" in texto and res[0].destino.name in texto
    dlg.close()
    app.processEvents()


def test_vista_intuitiva_aplicar_y_avanzar(tmp_path):
    """Abre en lo pendiente, salta a un documento aunque el filtro lo esconda, y al decidir se
    habilita «Aplicar mis decisiones», que cierra y recuerda en qué documento iba."""
    from PySide6.QtWidgets import QApplication
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega
    from salida.memoria_entrega import MemoriaEntrega
    app = QApplication.instance() or QApplication([])
    res = _resultados(tmp_path)
    dlg = VistaEntrega(res, COLOR, tmp_path, convenio="003-MCO-GADAM-2021",
                       memoria=MemoriaEntrega(tmp_path / "m.json"))
    assert dlg.visibles == [res[1]] and not dlg.b_aplicar.isEnabled()
    dlg.irADocumento(res[0])                 # no estaba en «Pendientes»: pasa a Todos
    assert dlg._actual() is res[0] and dlg.filtro.currentIndex() == 1
    (tmp_path / "grande.pdf").write_bytes(res[0].destino.read_bytes())
    dlg._decidir("si")
    assert dlg.b_aplicar.isEnabled() and "es este" in dlg.lista.item(0, 2).text()
    dlg._aplicar()
    assert dlg.aplicar and dlg.documento_actual is res[0]
    app.processEvents()
