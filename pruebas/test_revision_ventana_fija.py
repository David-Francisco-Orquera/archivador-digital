"""Al quitar una página o un documento repetido cambia el texto de la derecha (notas,
páginas quitadas, nombres largos): la ventana NO debe cambiar de tamaño (David 2026-12-18)."""
import os


def test_textos_largos_no_agrandan_la_ventana():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.revision import PantallaRevision

    p = PantallaRevision(None)
    p.resize(1300, 800)
    p.show()
    app.processEvents()
    antes = p.minimumSizeHint()
    tam = (p.width(), p.height())

    largo = "ARCHIVO_" + "X" * 400 + ".pdf"
    p.lbl_lote.setText("Lote: C:/" + "carpeta_muy_larga/" * 30)
    p.lbl_avance.setText("Avance " + "Y" * 300)
    p.lbl_info.setText("<br>".join([f"<b>Origen:</b> {largo}"] +
                                   [f"• Página {i} quitada por repetida" for i in range(80)]))
    app.processEvents()
    despues = p.minimumSizeHint()
    assert despues.width() <= max(antes.width(), tam[0])
    assert despues.height() <= max(antes.height(), tam[1])
    assert (p.width(), p.height()) == tam
    p.close()
