"""Pruebas del programa (con datos ficticios). Correr: python -m pytest <carpeta>/pruebas -q"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break


def test_procesar_y_excel(tmp_path, monkeypatch):
    monkeypatch.setenv("PROGRAMA_MODELO_DATOS", str(tmp_path / "trabajo"))
    import docx
    from app import nucleo
    d = docx.Document()
    d.add_paragraph("Prueba C.C. 1710034065")
    d.save(str(tmp_path / "a.docx"))
    filas = nucleo.procesar(None, [str(tmp_path / "a.docx")])
    assert filas[0]["cedula"] == "1710034065" and filas[0]["revisar"] == ""
    assert nucleo.guardar_excel(filas, tmp_path / "r.xlsx").exists()


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("PROGRAMA_MODELO_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0
