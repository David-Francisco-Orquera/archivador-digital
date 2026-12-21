"""Índice en PDF con enlaces (salida/indice_pdf.py): carpeta de entrega y partes para Quipux."""
from __future__ import annotations

from pathlib import Path

import pymupdf as fitz

from salida import quipux
from salida.entrega import crearEntrega
from salida.indice_pdf import Enlace, Fila, Tabla, crearIndicePdf, esIndice
from pruebas.test_entrega import _docx, _pdf


def _enlaces(ruta: Path) -> list[dict]:
    """Acción de cada enlace leída del PDF tal cual: tipo (GoToR/Launch/URI), archivo y hoja."""
    out = []
    with fitz.open(str(ruta)) as d:
        for p in d:
            for ln in p.get_links():
                x = ln["xref"]
                tipo = d.xref_get_key(x, "A/S")[1].lstrip("/")
                f = d.xref_get_key(x, "A/F/UF")[1] if tipo != "URI" else ""
                dest = d.xref_get_key(x, "A/D")[1]
                out.append({"tipo": tipo, "file": f.strip("()"), "dest": dest,
                            "page": int(dest.strip("[ ").split("/")[0]) if tipo == "GoToR" else None})
    return out


def test_enlaces_relativos_a_la_hoja(tmp_path):
    r = crearIndicePdf(tmp_path / "i.pdf", "ÍNDICE", ["Convenio Nro. 1"], [
        Tabla("Docs", [("N.º", 10), ("Documento", 90)], [
            Fila(["1", Enlace("Oficio de Ambuquí con un nombre largo " * 3, "01 - Oficio ñandú.pdf", 4)]),
            Fila(["2", Enlace("Informe", "02 - Informe.docx")]),
        ])])
    assert esIndice(r)
    ls = _enlaces(r)
    pdf = [x for x in ls if x["tipo"] == "GoToR"]
    assert pdf and all(x["page"] == 4 and "/Fit" in x["dest"] for x in pdf)
    assert {x["file"] for x in pdf} == {"01 - Oficio ñandú.pdf"}
    # Acrobat lee /F en la codificación de Windows: la ñ y la ú deben ir como un solo byte
    # (en UTF-8 crudo leía «Ã±» y decía que no encuentra el archivo)
    with fitz.open(str(r)) as d:
        x = d[0].get_links()[0]["xref"]
        assert "/F (01 - Oficio \\361and\\372.pdf)" in d.xref_object(x)
        assert d.xref_get_key(x, "A/F/UF")[1] == "01 - Oficio ñandú.pdf"
    assert [x["file"] for x in ls if x["tipo"] == "Launch"] == ["02 - Informe.docx"]
    assert not [x for x in ls if x["tipo"] == "URI"]


def test_entrega_y_quipux(tmp_path):
    origen = tmp_path / "convenio"
    _pdf(origen / "2019-10-26_Acta_de_asamblea.pdf", 2, "acta")
    _pdf(origen / "2021-01-20_Certificacion_000056.pdf", 3, "cert")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta asamblea", "26/10/2019", "2019-10-26_Acta_de_asamblea.pdf", ""],
                ["2", "Certificación", "20/01/2021", "2021-01-20_Certificacion_000056.pdf", ""],
                ["3", "Falta", "01/01/2021", "24085474.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA")
    ind = r["indice_pdf"]
    assert ind.parent == r["carpeta"] and esIndice(ind)
    destinos = {ln["file"] for ln in _enlaces(ind)}
    assert destinos == {p.name for p in r["carpeta"].iterdir() if p != ind}
    with fitz.open(str(ind)) as d:
        texto = "".join(p.get_text() for p in d)
    assert "No incluidos" in texto and "Falta" in texto

    # partes para Quipux desde la carpeta de entrega: el índice viejo no entra, se hace uno nuevo
    q = quipux.procesar(quipux.Opciones(entrada=str(r["carpeta"]), nombre="PRUEBA",
                                        carpeta_salida=str(tmp_path / "q")))
    assert len(q["buenos"]) == 2
    assert q["indice_pdf"] == q["carpeta"] / "PRUEBA_INDICE.pdf"
    ls = [x for x in _enlaces(q["indice_pdf"]) if x["tipo"] == "GoToR"]
    partes = {p["nombre"] for p in q["partes"]}
    assert ls and {x["file"] for x in ls} <= partes
    # el enlace del 2.º documento lleva a su primera hoja dentro de la parte
    hojas = sorted({x["page"] for x in ls if x["file"] == q["partes"][0]["nombre"]})
    assert 0 in hojas and 3 in hojas   # 01 - certificación (3 hojas) y luego 02 - acta


def test_letra_truetype_para_quipux(tmp_path):
    """La vista previa de Quipux mostraba letras corridas con la letra CFF de PyMuPDF:
    el índice debe llevar letra TrueType (como Word) y el texto debe leerse bien."""
    import pymupdf as fitz
    from salida.indice_pdf import Enlace, Fila, Tabla, crearIndicePdf, _letraTrueType
    if _letraTrueType()[0] is None:
        import pytest
        pytest.skip("sin letra TrueType en este equipo")
    t = Tabla("Documentos", [("N.º", 5), ("Documento", 70), ("Abrir", 25)])
    t.filas.append(Fila(["1", "Acta de Entrega Recepción", Enlace("Parte 1, hoja 1", "a.pdf")]))
    ruta = crearIndicePdf(tmp_path / "X_INDICE.pdf", "ÍNDICE DE ANEXOS PARA QUIPUX", ["Convenio"], [t])
    with fitz.open(str(ruta)) as d:
        # solo Helvetica básica, sin letras incrustadas (Quipux no las lee)
        assert {f[3] for f in d.get_page_fonts(0)} <= {"Helvetica", "Helvetica-Bold"}
        assert all(f[2] == "Type1" for f in d.get_page_fonts(0))
        assert len(d[0].get_links()) == 1
        assert "Acta de Entrega Recepción" in d[0].get_text()


def test_espacio_y_guion_normales_al_copiar():
    from salida.indice_pdf import arreglarCmap
    cm = ("2 beginbfrange\n<0062> <00ff> <00a0>\n<0003> <0003> <00a0>\nendbfrange\n"
          "3 beginbfchar\n<0003> <00a0>\n<0010> <00AD>\n<0024> <0041>\nendbfchar\n")
    assert arreglarCmap(cm) == ("2 beginbfrange\n<0062> <00ff> <00a0>\n<0003> <0003> <0020>\nendbfrange\n"
                                "3 beginbfchar\n<0003> <0020>\n<0010> <002d>\n<0024> <0041>\nendbfchar\n")
