"""Pantalla 10: Comprimir y dividir para Quipux (con PDF ficticios)."""
from __future__ import annotations

import io
import os
import shutil
import zipfile
from pathlib import Path

import pytest

pymupdf = pytest.importorskip("pymupdf")
from PIL import Image, ImageDraw  # noqa: E402

from salida import quipux  # noqa: E402

DATOS = Path(__file__).parent / "datos_quipux"
HAY_7ZIP = quipux.ruta_7zip() is not None


def _jpg_escaneado(semilla: int, ancho=2480, alto=3508, calidad=92) -> bytes:
    """Hoja 'escaneada' a color, 300 ppp, con ruido (pesa como un escaneo real)."""
    import numpy as np
    rng = np.random.default_rng(semilla)
    a = np.full((alto, ancho, 3), [244, 238, 226], np.uint8)
    a = (a + rng.normal(0, 9, (alto, ancho, 3))).clip(0, 255).astype(np.uint8)
    im = Image.fromarray(a)
    d = ImageDraw.Draw(im)
    for y in range(300, alto - 300, 70):
        d.text((200, y), f"Oficio Nro. GADPI-{semilla}-2021 linea {y} " * 4, fill=(25, 25, 70))
    d.ellipse((ancho - 700, alto - 700, ancho - 300, alto - 300), outline=(30, 30, 200), width=12)
    b = io.BytesIO()
    im.save(b, "JPEG", quality=calidad)
    return b.getvalue()


def _pdf(ruta: Path, paginas: int, semilla: int = 0, **kw) -> Path:
    doc = pymupdf.open()
    for i in range(paginas):
        p = doc.new_page(width=595, height=842)
        p.insert_image(p.rect, stream=_jpg_escaneado(semilla * 100 + i, **kw))
    ruta.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ruta))
    doc.close()
    return ruta


@pytest.fixture
def carpeta(tmp_path):
    c = tmp_path / "Respaldos 179-GPI"
    _pdf(c / "2021-03-10 Oficio inicio.pdf", 2, 1)
    _pdf(c / "2021-01-05 Convenio.pdf", 3, 2)
    _pdf(c / "sub" / "2021-02-01 Acta.pdf", 1, 3)
    (c / "nota.docx").write_bytes(b"no es pdf")
    return c


def test_comprime_a_gris_150_ppp(tmp_path):
    origen = _pdf(tmp_path / "a.pdf", 2, 7)
    destino = tmp_path / "b.pdf"
    n = quipux.comprimir_pdf(origen, destino, "a.pdf")
    assert n == 2
    assert destino.stat().st_size < origen.stat().st_size / 8
    with pymupdf.open(str(destino)) as d:
        img = d.get_page_images(0, full=True)[0]
        assert img[2] == 1240 and img[5] == "DeviceGray"   # 2480 px a 300 ppp -> 150 ppp
        assert d.page_count == 2
    # el original queda intacto
    with pymupdf.open(str(origen)) as d:
        assert d.get_page_images(0)[0][2] == 2480


def test_opcion_color_conserva_color(tmp_path):
    origen = _pdf(tmp_path / "a.pdf", 1, 8)
    destino = tmp_path / "b.pdf"
    quipux.comprimir_pdf(origen, destino, "a.pdf", color=True)
    with pymupdf.open(str(destino)) as d:
        img = d.get_page_images(0, full=True)[0]
        assert img[5] == "DeviceRGB" and img[2] == 1240


def test_pdf_digital_no_engorda(tmp_path):
    doc = pymupdf.open()
    doc.new_page().insert_text((72, 72), "Texto digital sin imágenes")
    origen = tmp_path / "t.pdf"
    doc.save(str(origen))
    destino = tmp_path / "t2.pdf"
    quipux.comprimir_pdf(origen, destino, "t.pdf")
    assert destino.stat().st_size <= origen.stat().st_size
    with pymupdf.open(str(destino)) as d:
        assert "Texto digital" in d[0].get_text()


def test_orden_por_nombre_natural():
    docs = [quipux.Documento(Path(n), n) for n in
            ["2021-03-10 b.pdf", "sub/2021-01-05 a.pdf", "2021-01-05 Oficio 10.pdf", "2021-01-05 Oficio 9.pdf"]]
    nombres = [d.nombre for d in quipux.ordenar_por_nombre(docs)]
    assert nombres == ["sub/2021-01-05 a.pdf", "2021-01-05 Oficio 9.pdf", "2021-01-05 Oficio 10.pdf", "2021-03-10 b.pdf"]


def test_orden_por_txt_flexible():
    docs = [quipux.Documento(Path(n), n) for n in
            ["2021-01-05 Convenio.pdf", "sub/2021-02-01 Acta de inspección.pdf", "2021-03-10 Oficio.pdf", "extra.pdf"]]
    lineas = ["1. 2021-03-10 OFICIO", "2021-02-01 acta de inspeccion.pdf", "2021-01-05 Convenio", "No existe.pdf"]
    orden, sin_archivo, sobrantes = quipux.ordenar_por_txt(docs, lineas)
    assert [d.nombre for d in orden] == ["2021-03-10 Oficio.pdf", "sub/2021-02-01 Acta de inspección.pdf",
                                         "2021-01-05 Convenio.pdf", "extra.pdf"]
    assert sin_archivo == ["No existe.pdf"]
    assert sobrantes == ["extra.pdf"]


def test_leer_txt_en_ansi(tmp_path):
    t = tmp_path / "orden.txt"
    t.write_bytes("Acta de inspección.pdf\r\n\r\n# comentario\r\nOficio.pdf\r\n".encode("cp1252"))
    assert quipux.leer_txt(t) == ["Acta de inspección.pdf", "Oficio.pdf"]


def test_carpeta_completa_partes_y_control(carpeta, tmp_path):
    salida = tmp_path / "salida"
    r = quipux.procesar(quipux.Opciones(entrada=str(carpeta), nombre="179-GPI-PS-2020",
                                        limite_mb=0.4, carpeta_salida=str(salida)))
    partes = r["partes"]
    n = len(partes)
    assert n >= 2
    assert [p["nombre"] for p in partes] == [f"179-GPI-PS-2020_ANEXO_parte_{i}_de_{n}.pdf" for i in range(1, n + 1)]
    for p in partes:
        assert p["archivo"].stat().st_size <= 0.4 * quipux.MB
    # orden cronologico y todas las paginas, una sola vez
    nombres = [Path(d.nombre).name for d in r["documentos"]]
    assert nombres == ["2021-01-05 Convenio.pdf", "2021-02-01 Acta.pdf", "2021-03-10 Oficio inicio.pdf"]
    total = 0
    for p in partes:
        with pymupdf.open(str(p["archivo"])) as d:
            total += d.page_count
            assert d.get_toc()   # marcadores con el nombre de cada documento
    assert total == 6
    assert r["control_xlsx"].exists() and r["control_txt"].exists()
    texto = r["control_txt"].read_text(encoding="utf-8-sig")
    assert "PARTE 1 de" in texto and "Peso original" in texto
    from openpyxl import load_workbook
    wb = load_workbook(r["control_xlsx"])
    assert {"Partes", "Documentos", "Resumen"} <= set(wb.sheetnames)
    # la carpeta original no cambio
    assert sorted(p.name for p in carpeta.rglob("*")) == sorted(
        ["2021-03-10 Oficio inicio.pdf", "2021-01-05 Convenio.pdf", "sub", "2021-02-01 Acta.pdf", "nota.docx"])
    # una segunda vez no pisa la primera
    r2 = quipux.procesar(quipux.Opciones(entrada=str(carpeta), nombre="179-GPI-PS-2020",
                                         limite_mb=0.4, carpeta_salida=str(salida)))
    assert r2["carpeta"] != r["carpeta"] and r["carpeta"].exists()


def test_no_corta_documentos_que_caben(tmp_path):
    c = tmp_path / "c"
    for i in range(4):
        _pdf(c / f"2021-0{i + 1}-01 doc.pdf", 2, 20 + i)
    r = quipux.procesar(quipux.Opciones(entrada=str(c), limite_mb=0.6, carpeta_salida=str(tmp_path / "s")))
    for d in r["documentos"]:
        assert len(d.partes) == 1, d.nombre      # cada documento entero en una sola parte


def test_documento_grande_se_divide_por_paginas(tmp_path):
    c = tmp_path / "c"
    _pdf(c / "2021-01-01 expediente.pdf", 8, 30)
    _pdf(c / "2021-02-01 oficio.pdf", 1, 31)
    r = quipux.procesar(quipux.Opciones(entrada=str(c), limite_mb=0.35, carpeta_salida=str(tmp_path / "s")))
    grande = r["documentos"][0]
    assert len(grande.partes) >= 2 and "dividió por páginas" in grande.nota
    paginas = 0
    for p in r["partes"]:
        assert p["archivo"].stat().st_size <= 0.35 * quipux.MB
        with pymupdf.open(str(p["archivo"])) as d:
            paginas += d.page_count
    assert paginas == 9


def test_partes_llenas_cerca_del_limite(tmp_path):
    """Pedido de David: la menor cantidad de partes, casi todas cerca del limite (no de 3 MB)."""
    c = tmp_path / "c"
    _pdf(c / "2021-01-01 expediente grande.pdf", 24, 40)
    for i in range(6):
        _pdf(c / f"2021-02-0{i + 1} oficio.pdf", 1, 41 + i)
    limite = 0.5
    r = quipux.procesar(quipux.Opciones(entrada=str(c), limite_mb=limite, carpeta_salida=str(tmp_path / "s")))
    pesos = [p["archivo"].stat().st_size for p in r["partes"]]
    assert all(x <= limite * quipux.MB for x in pesos)
    assert all(x >= 0.85 * limite * quipux.MB for x in pesos[:-1]), pesos
    minimo = -(-sum(pesos) // int(limite * quipux.MB))
    assert len(pesos) <= minimo + 1, (len(pesos), minimo)
    for d in r["documentos"][1:]:
        assert len(d.partes) == 1          # los que caben no se cortan


def test_zip_con_nombres_y_subcarpetas(carpeta, tmp_path):
    z = tmp_path / "respaldos.zip"
    with zipfile.ZipFile(z, "w") as f:
        for p in carpeta.rglob("*"):
            if p.is_file():
                f.write(p, p.relative_to(carpeta).as_posix())
    r = quipux.procesar(quipux.Opciones(entrada=str(z), carpeta_salida=str(tmp_path / "s")))
    assert r["nombre"] == "respaldos"
    assert len(r["partes"]) == 1 and r["partes"][0]["nombre"] == "respaldos_ANEXO_parte_1_de_1.pdf"
    assert len([d for d in r["documentos"] if not d.error]) == 3


def test_zip_con_contrasena(tmp_path):
    z = tmp_path / "clave.zip"
    with zipfile.ZipFile(z, "w") as f:
        f.writestr("a.pdf", b"%PDF-1.4")
    datos = bytearray(z.read_bytes())
    # marca el bit de cifrado en la cabecera local y en la central
    i = datos.find(b"PK\x03\x04")
    datos[i + 6] |= 1
    j = datos.find(b"PK\x01\x02")
    datos[j + 8] |= 1
    z.write_bytes(bytes(datos))
    with pytest.raises(quipux.ErrorQuipux, match="protegido con contraseña"):
        quipux.procesar(quipux.Opciones(entrada=str(z), carpeta_salida=str(tmp_path / "s")))


def test_zip_danado(tmp_path):
    z = tmp_path / "roto.zip"
    z.write_bytes(b"esto no es un zip")
    with pytest.raises(quipux.ErrorQuipux, match="dañado"):
        quipux.procesar(quipux.Opciones(entrada=str(z), carpeta_salida=str(tmp_path / "s")))


def test_pdf_danado_y_con_clave_se_avisan_y_sigue(carpeta, tmp_path):
    (carpeta / "2021-05-01 roto.pdf").write_bytes(b"%PDF-1.4 basura")
    doc = pymupdf.open()
    doc.new_page()
    doc.save(str(carpeta / "2021-06-01 clave.pdf"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="y")
    r = quipux.procesar(quipux.Opciones(entrada=str(carpeta), carpeta_salida=str(tmp_path / "s")))
    avisos = " ".join(r["avisos"])
    assert "Un PDF está dañado" in avisos and "2021-05-01 roto.pdf" in avisos
    assert "El PDF tiene contraseña: 2021-06-01 clave.pdf" in avisos
    assert len(r["errores"]) == 2
    from openpyxl import load_workbook
    assert "Avisos" in load_workbook(r["control_xlsx"]).sheetnames


def test_carpeta_sin_pdf(tmp_path):
    (tmp_path / "v").mkdir()
    with pytest.raises(quipux.ErrorQuipux, match="No hay ningún PDF"):
        quipux.procesar(quipux.Opciones(entrada=str(tmp_path / "v")))


def test_cancelar_no_deja_carpeta_ni_temporal(carpeta, tmp_path):
    import tempfile
    antes = set(Path(tempfile.gettempdir()).glob(quipux.PREFIJO_TEMPORAL + "*"))
    with pytest.raises(quipux.Cancelado):
        quipux.procesar(quipux.Opciones(entrada=str(carpeta), carpeta_salida=str(tmp_path / "s")),
                        cancelado=lambda: True)
    assert not (tmp_path / "s").exists() or not any((tmp_path / "s").iterdir())
    assert set(Path(tempfile.gettempdir()).glob(quipux.PREFIJO_TEMPORAL + "*")) == antes


# ------------------------------------------------------------------ RAR / 7z (necesitan 7-Zip)
necesita_7zip = pytest.mark.skipif(not HAY_7ZIP, reason="7-Zip no está en este equipo")


@necesita_7zip
@pytest.mark.parametrize("archivo", ["rar5-psw.rar", "rar5-hpsw.rar"])
def test_rar_con_contrasena(archivo, tmp_path):
    with pytest.raises(quipux.ErrorQuipux, match="El RAR está protegido con contraseña"):
        quipux.procesar(quipux.Opciones(entrada=str(DATOS / archivo), carpeta_salida=str(tmp_path)))


@necesita_7zip
def test_rar_sin_pdf(tmp_path):
    with pytest.raises(quipux.ErrorQuipux, match="no tiene ningún PDF"):
        quipux.procesar(quipux.Opciones(entrada=str(DATOS / "rar5-subdirs.rar"), carpeta_salida=str(tmp_path)))


@necesita_7zip
def test_rar_al_que_le_faltan_partes(tmp_path):
    shutil.copy(DATOS / "rar5-vols.part1.rar", tmp_path / "r.part1.rar")
    with pytest.raises(quipux.ErrorQuipux, match="Falta una de las partes|dañado|no tiene ningún PDF"):
        quipux.procesar(quipux.Opciones(entrada=str(tmp_path / "r.part1.rar"), carpeta_salida=str(tmp_path)))


@necesita_7zip
def test_7z_con_pdf_y_contrasena(carpeta, tmp_path):
    from utilidades import sin_consola
    exe = str(quipux.ruta_7zip())
    bueno, clave = tmp_path / "respaldos.7z", tmp_path / "clave.7z"
    sin_consola.ejecutar([exe, "a", str(bueno), str(carpeta / "*")], timeout=120)
    sin_consola.ejecutar([exe, "a", "-pSecreta1", "-mhe=on", str(clave), str(carpeta / "*")], timeout=120)
    r = quipux.procesar(quipux.Opciones(entrada=str(bueno), carpeta_salida=str(tmp_path / "s")))
    assert len([d for d in r["documentos"] if not d.error]) == 3
    with pytest.raises(quipux.ErrorQuipux, match="El 7Z está protegido con contraseña"):
        quipux.procesar(quipux.Opciones(entrada=str(clave), carpeta_salida=str(tmp_path / "s")))


# ------------------------------------------------------------------ pantalla
def _qt():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    try:
        from PySide6 import QtWidgets
    except ImportError as e:  # equipo sin librerias graficas
        pytest.skip(f"sin Qt: {e}")
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


def _esperar(app, condicion, segundos=120):
    import time
    fin = time.time() + segundos
    while time.time() < fin:
        app.processEvents()
        if condicion():
            return True
        time.sleep(0.05)
    return False


def test_pantalla_comprime_y_abre_la_carpeta(carpeta, tmp_path, monkeypatch):
    app = _qt()
    from gui import quipux as pantalla
    abiertos = []
    monkeypatch.setattr(pantalla.PantallaQuipux, "_abrir", staticmethod(lambda r: abiertos.append(Path(r))))
    for nombre in ("information", "warning"):
        monkeypatch.setattr(pantalla.QMessageBox, nombre, lambda *a, **k: None)
    p = pantalla.PantallaQuipux()
    p.e_entrada.setText(str(carpeta))
    assert p.e_nombre.text() == "Respaldos 179-GPI"
    assert "Respaldos 179-GPI_ANEXO_parte_1_de_N.pdf" in p.lbl_ejemplo.text()
    p.e_salida.setText(str(tmp_path / "s"))
    p._iniciar()
    assert _esperar(app, lambda: not p.ocupado() and p.b_iniciar.isEnabled())
    assert p.lbl.text().startswith("Listo"), p.lbl.text()
    assert p.tabla.rowCount() == 1
    assert abiertos and abiertos[0].name == "Respaldos 179-GPI_QUIPUX"   # abre la carpeta al terminar
    p.deleteLater()


def test_pantalla_detener(carpeta, tmp_path, monkeypatch):
    app = _qt()
    from gui import quipux as pantalla
    monkeypatch.setattr(pantalla.PantallaQuipux, "_abrir", staticmethod(lambda r: None))
    for nombre in ("information", "warning"):
        monkeypatch.setattr(pantalla.QMessageBox, nombre, lambda *a, **k: None)
    p = pantalla.PantallaQuipux()
    p.e_entrada.setText(str(carpeta))
    p.e_salida.setText(str(tmp_path / "s"))
    p._iniciar()
    p.detener_y_esperar()
    assert _esperar(app, lambda: not p.ocupado() and p.b_iniciar.isEnabled())
    assert "Detenido" in p.lbl.text() or p.lbl.text().startswith("Listo")
    p.deleteLater()
