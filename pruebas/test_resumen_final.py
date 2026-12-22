"""Al terminar la carpeta de entrega: resumen con qué salió bien, qué revisar y botón para abrir la
carpeta (pedido de David, 2026-12-22)."""
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from salida.entrega import resumenFinal


def _r(tmp_path, **resumen):
    base = {"Copiados": 0, "Copiados para revisar": 0, "Extraídos para revisar": 0, "No encontrados": 0,
            "No hallados dentro del PDF": 0, "Físicos (falta escanear)": 0, "Extraídos de un PDF grande": 0,
            "Archivos pedidos": 0}
    base.update(resumen)
    return {"carpeta": tmp_path, "resumen": base, "progreso": {"completo": False, "faltan": []}}


def test_todo_bien(tmp_path):
    r = _r(tmp_path, Copiados=12)
    r["progreso"]["completo"] = True
    d = resumenFinal(r)
    assert any("12 documento(s) copiados" in x for x in d["bien"])
    assert any("todos los documentos" in x for x in d["bien"])
    assert d["revisar"] == []


def test_lo_que_debe_revisar(tmp_path):
    r = _r(tmp_path, Copiados=5, **{"Copiados para revisar": 2, "No encontrados": 3,
                                     "Físicos (falta escanear)": 1})
    r["progreso"]["ilegibles"] = ["a.pdf"]
    r["a_mano"] = ["x.pdf"]
    d = resumenFinal(r)
    texto = " ".join(d["revisar"])
    assert "2 documento(s) copiados con duda" in texto
    assert "3 documento(s) del índice no se encontraron" in texto
    assert "falta escanearlos" in texto
    assert "1 PDF no se pudieron leer" in texto
    assert "cambió a mano" in texto
    assert not any("todos los documentos" in x for x in d["bien"])   # no dice completo si falta


def test_pantalla_muestra_resumen_y_abre_carpeta(tmp_path, monkeypatch):
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    import gui.entrega as ge
    w = ge.PantallaEntrega()
    abiertas = []
    monkeypatch.setattr(w, "_abrir", lambda ruta: abiertas.append(Path(ruta)))
    w._mostrarResumen(_r(tmp_path, Copiados=3, **{"No encontrados": 1}), pendientes=1)
    caja = w._caja_resumen
    textos = [b.text() for b in caja.buttons()]
    assert "Abrir la carpeta de entrega" in textos and "Revisar lo pendiente (1)" in textos
    assert "Revise usted" in caja.informativeText() and "Salió bien" in caja.informativeText()
    boton = next(b for b in caja.buttons() if b.text() == "Abrir la carpeta de entrega")
    boton.click()
    assert abiertas == [tmp_path]
