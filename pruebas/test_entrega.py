"""Pruebas de la carpeta de entrega a partir de un indice (salida/entrega.py)."""
from __future__ import annotations

import zipfile
from datetime import date

import openpyxl
import pymupdf as fitz

from salida.entrega import (crearEntrega, leerIndice, listarArchivos, normalizar,
                            separarArchivos)

_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def _p(t):
    return f"<w:p><w:r><w:t xml:space=\"preserve\">{t}</w:t></w:r></w:p>"


def _tabla(filas):
    xml = "<w:tbl>"
    for f in filas:
        xml += "<w:tr>" + "".join(f"<w:tc>{_p(c)}</w:tc>" for c in f) + "</w:tr>"
    return xml + "</w:tbl>"


def _docx(ruta, filas):
    cuerpo = _p("ÍNDICE DE DOCUMENTOS - CONVENIO NRO. 999-GPI-PS-2020") + _p("A. ORIGEN") + _tabla(
        [["N.º", "DOCUMENTO", "FECHA", "ARCHIVO", "ESTADO"]] + filas)
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {_NS}><w:body>{cuerpo}</w:body></w:document>")


def _pdf(ruta, paginas=1, texto="x"):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for i in range(paginas):
        d.new_page().insert_text((72, 72), f"{texto} {i}")
    d.save(ruta)
    d.close()


def test_normalizar_y_separar():
    assert normalizar("2021-01-20_Certificación presupuestaria_(2)") == \
        "2021_01_20_certificacion_presupuestaria_2"
    ps = separarArchivos("a.pdf; b.pdf (el de 3 páginas; nota); c.pdf (dos archivos)")
    assert [p.nombre for p in ps] == ["a.pdf", "b.pdf", "c.pdf"]
    assert ps[1].paginas == 3 and "nota" in ps[1].nota
    assert ps[2].cantidad == 2
    assert separarArchivos("image.png (capturas de pantalla)")[0].nombre == "image.png"


def test_leer_indice(tmp_path):
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta", "26/10/2019", "2019-10-26_Acta.pdf", "Adjunto"],
                ["2", "Oficio", "—", "2019-02-04_Oficio_1.pdf; 2019-02-04_Oficio_2.pdf", "Adjunto"]])
    ent, conv = leerIndice(idx)
    assert conv == "999-GPI-PS-2020"
    assert len(ent) == 2 and ent[0].fecha == date(2019, 10, 26) and ent[1].fecha is None
    assert len(ent[1].pedidos) == 2 and ent[0].seccion == "A. ORIGEN"


def test_crear_entrega_completa(tmp_path):
    origen = tmp_path / "convenio"
    _pdf(origen / "a" / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    _pdf(origen / "b" / "sub" / "2021-01-20_Certificación presupuestaria_000056.pdf", texto="cert")
    _pdf(origen / "b" / "2020-12-23_Acta_SIN_NUMERO.pdf", 3, "res")
    _pdf(origen / "c" / "2020-12-23_Acta_SIN_NUMERO.pdf", 5, "fiel")
    _pdf(origen / "c" / "2019-10-26_Acta_SIN_NUMERO_(2).pdf", texto="dos")
    # copia identica en otra carpeta: no debe duplicarse
    _pdf(origen / "copia" / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    idx = tmp_path / "indice.docx"
    _docx(idx, [
        ["1", "Acta asamblea", "26/10/2019",
         "2019-10-26_Acta_de_asamblea.pdf; 2019-10-26_Acta_SIN_NUMERO_2.pdf", "Adjunto"],
        ["2", "Certificación", "20/01/2021", "2021-01-20_Certificaci_n_presupuestaria_000056.pdf", ""],
        ["3", "Resolución", "23/12/2020", "2020-12-23_Acta_SIN_NUMERO.pdf (el de 3 páginas)", ""],
        ["4", "Fiel cumplimiento", "12/09/2022", "2020-12-23_Acta_SIN_NUMERO.pdf (el de 5 páginas)", ""],
        ["5", "Falta", "01/01/2021", "24085474.pdf", ""],
    ])
    antes = sorted(p.relative_to(origen) for p in origen.rglob("*"))
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA")
    # originales intactos
    assert sorted(p.relative_to(origen) for p in origen.rglob("*")) == antes
    nombres = sorted(p.name for p in r["carpeta"].iterdir())
    assert nombres == [
        "01 - 12 sep 2022 - Acta sin número.pdf",  # fecha del indice, no la del nombre
        "02 - 20 ene 2021 - Certificación presupuestaria 000056.pdf",
        "03 - 23 dic 2020 - Acta sin número.pdf",
        "04-1 - 26 oct 2019 - Acta de asamblea.pdf",
        "04-2 - 26 oct 2019 - Acta sin número (2).pdf",
    ]
    with fitz.open(r["carpeta"] / "01 - 12 sep 2022 - Acta sin número.pdf") as d:
        assert d.page_count == 5
    with fitz.open(r["carpeta"] / "03 - 23 dic 2020 - Acta sin número.pdf") as d:
        assert d.page_count == 3
    s = r["resumen"]
    assert (s["Copiados"], s["Copiados para revisar"], s["No encontrados"]) == (5, 0, 1)
    assert r["informe"].exists() and r["informe"].parent == tmp_path
    ws = openpyxl.load_workbook(r["informe"])["Entrega"]
    assert ws.cell(2, 5).value == "No encontrado" and ws.cell(2, 4).value == "24085474.pdf"

    # segunda vez: no pisa la anterior y no busca dentro de la entrega previa
    r2 = crearEntrega(idx, [tmp_path], tmp_path / "ENTREGA")
    assert r2["carpeta"].name == "ENTREGA_2"
    assert r2["resumen"]["Copiados"] == 5


def test_parecido_y_varias_versiones(tmp_path):
    origen = tmp_path / "o"
    _pdf(origen / "2022-08-23_Oficio_GPI-NA-DGF-JP-2022-0017-O.pdf")
    _pdf(origen / "x" / "2019-05-11_Certificado.pdf", 3, "a")
    _pdf(origen / "y" / "2019-05-11_Certificado.pdf", 7, "b")
    idx = tmp_path / "i.docx"
    _docx(idx, [["1", "Acta", "12/09/2022", "2022-08-23_Informe_GPI-NA-DGF-JP-2022-0017-O.pdf", ""],
                ["2", "Credencial", "11/05/2019", "2019-05-11_Certificado.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    est = {x.entrada.numero: x.estado for x in r["resultados"]}
    assert est == {"1": "Copiado - revisar", "2": "Copiado - revisar"}
    assert len([x for x in r["resultados"] if x.entrada.numero == "2"]) == 2


def test_listar_ignora_temporales(tmp_path):
    (tmp_path / "~$borrador.docx").write_text("x")
    _pdf(tmp_path / "a.pdf")
    assert [p.name for p in listarArchivos([tmp_path])] == ["a.pdf"]


def _docx_origen(ruta, filas):
    cuerpo = _tabla([["N.º", "DOCUMENTO", "FECHA", "ORIGEN", "ARCHIVO"]] + filas)
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {_NS}><w:body>{cuerpo}</w:body></w:document>")


def test_origen_fisico_no_se_busca(tmp_path):
    origen = tmp_path / "o"
    _pdf(origen / "2021-01-01_Oficio_A.pdf")
    _pdf(origen / "2021-02-01_Oficio_B.pdf")  # existe, pero el indice dice fisico
    idx = tmp_path / "i.docx"
    _docx_origen(idx, [["1", "Oficio A", "01/01/2021", "Digital (Dir. Financiera) y Físico (GPI)", "2021-01-01_Oficio_A.pdf"],
                       ["2", "Oficio B", "01/02/2021", "Físico", "2021-02-01_Oficio_B.pdf"],
                       ["3", "Acta en papel", "01/03/2021", "FISICO", "—"]])
    ent, _ = leerIndice(idx)
    assert [e.soporte for e in ent] == ["digital", "fisico", "fisico"]
    r = crearEntrega(idx, [origen], tmp_path / "E")
    est = {x.entrada.numero: x.estado for x in r["resultados"]}
    assert est == {"1": "Copiado", "2": "Físico - falta escanear", "3": "Físico - falta escanear"}
    assert [p.name for p in r["carpeta"].iterdir()] == ["01 - 01 ene 2021 - Oficio A.pdf"]
    assert r["resumen"]["Físicos (falta escanear)"] == 2


def test_origen_fisico_con_escaneo_opcional(tmp_path):
    origen = tmp_path / "o"
    _pdf(origen / "2021-02-01_Oficio_B.pdf")
    idx = tmp_path / "i.docx"
    _docx_origen(idx, [["2", "Oficio B", "01/02/2021", "Físico (GPI)", "2021-02-01_Oficio_B.pdf"],
                       ["3", "Acta en papel", "01/03/2021", "Físico", "2021-03-01_Acta.pdf"]])
    r = crearEntrega(idx, [origen], tmp_path / "E", incluir_escaneos_fisicos=True)
    est = {x.entrada.numero: x.estado for x in r["resultados"]}
    assert est == {"2": "Copiado", "3": "Físico - falta escanear"}
    assert [p.name for p in r["carpeta"].iterdir()] == ["01 - 01 feb 2021 - Oficio B.pdf"]


def test_nombre_legible():
    from pathlib import Path
    from salida.entrega import nombreLegible
    assert nombreLegible("07", Path("24085474.pdf"), date(2021, 5, 17)) == "07 - 17 may 2021 - 24085474.pdf"
    assert nombreLegible("08", Path("Oficio_sin_fecha.PDF"), None) == "08 - Oficio sin fecha.pdf"
