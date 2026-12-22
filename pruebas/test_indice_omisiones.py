"""El índice desde el informe no debe saltarse documentos sin avisar (revisión 2026-12-22, error 1).

Antes: «Acta de Entrega Recepción Definitiva», «Convenio Modificatorio Nro. 1», «Planilla Nro. 2»
y «Oficio s/n» no entraban al índice y la entrega decía «ÍNDICE COMPLETO»."""
from __future__ import annotations

from datetime import date

from salida.indice_informe import Parrafo, detectarDocumentos, posiblesOmitidos

DATOS = {"convenio": "89-PSM-2022"}


def _docs(frase: str) -> dict:
    ps = [Parrafo("2.1", frase, 2, "ANTECEDENTES")]
    return {d.descripcion().split(" (")[0]: d for d in detectarDocumentos(ps, DATOS)}


def test_acta_de_entrega_recepcion_definitiva():
    for frase in ("Con Acta de Entrega Recepción Definitiva del 20/06/2024 se recibió la obra.",
                  "Mediante Acta de Entrega Recepción Definitiva de fecha 20 de junio de 2024 se "
                  "recibió la obra.",
                  "Se suscribió el acta de entrega-recepción definitiva el 20/06/2024."):
        docs = _docs(frase)
        assert "Acta de recepción definitiva" in docs, frase
        assert docs["Acta de recepción definitiva"].fecha == date(2024, 6, 20), frase


def test_acta_de_entrega_recepcion_provisional():
    docs = _docs("Con Acta de Entrega Recepción Provisional del 15/03/2024 se recibió la obra.")
    assert "Acta de recepción provisional" in docs


def test_acta_con_numero():
    docs = _docs("Con Acta Entrega Recepción Definitiva Nro. 003-2024 del 20/06/2024 se recibió la obra.")
    assert any("003-2024" in k for k in docs), docs


def test_modificatorio_con_nro():
    docs = _docs("El 2 de febrero de 2023 se suscribió el Convenio Modificatorio Nro. 1.")
    assert "Convenio Modificatorio 1" in docs
    # el de siempre sigue igual
    assert "Convenio Modificatorio 1" in _docs("El 23 de abril de 2021 se suscribió el Convenio Modificatorio 1.")


def test_planilla_con_numero_corto():
    docs = _docs("Con Planilla Nro. 2 del 10/05/2023 por USD 20.000,00 se pagó el avance.")
    assert any(k.startswith("Planilla") and "2" in k for k in docs), docs


def test_oficio_sin_numero():
    for frase in ("Con oficio s/n del 5 de mayo de 2023 la parroquia solicitó el segundo desembolso.",
                  "Con Oficio S/N del 05/05/2023 la parroquia solicitó el segundo desembolso.",
                  "Mediante oficio sin número del 5 de mayo de 2023 la parroquia pidió la prórroga."):
        docs = _docs(frase)
        assert "Oficio sin número del 05/05/2023" in docs, (frase, list(docs))


def test_lo_que_ya_funcionaba_no_cambia():
    docs = _docs("Con Oficio Nro. 062-2021 del 12 de febrero de 2021 se pidió la prórroga.")
    assert "Oficio Nro. 062-2021" in docs
    docs = _docs("Se adjunta el Acta de Recepción Definitiva de la obra del 20 de junio de 2024.")
    assert "Acta de recepción definitiva" in docs


def test_posibles_omitidos_marca_lo_que_no_entro():
    """Red de seguridad: una frase que parece documento y no quedó en el índice se avisa."""
    ps = [Parrafo("2.1", "Con Oficio Nro. 062-2021 del 12 de febrero de 2021 se pidió la prórroga.", 2, "A"),
          Parrafo("2.2", "Con la Constancia de Recepción del 3 de mayo de 2024 la obra quedó lista.", 2, "A")]
    docs = detectarDocumentos(ps, DATOS)
    dudas = posiblesOmitidos(ps, docs)
    assert len(dudas) == 1 and dudas[0][0] == "2.2" and "Constancia" in dudas[0][1]


def test_entrega_no_dice_completo_si_el_informe_cita_algo_sin_fila(tmp_path):
    """Índice viejo sin el acta: la entrega avisa en vez de decir «ÍNDICE COMPLETO»."""
    import docx
    import pymupdf as fitz

    from salida.entrega import crearEntrega
    conv = tmp_path / "89-PSM-2022_LA_CAROLINA"
    conv.mkdir()
    d = fitz.open()
    d.new_page().insert_textbox(fitz.Rect(60, 60, 540, 780),
                                "OFICIO Nro. 062-2021\nIbarra, 12 de febrero de 2021\ntexto", fontsize=11)
    d.save(str(conv / "2021-02-12_Oficio_062-2021.pdf"))
    d.close()
    inf = docx.Document()
    inf.add_paragraph("2.1.\tCon Oficio Nro. 062-2021 del 12 de febrero de 2021 se pidió la prórroga.")
    inf.add_paragraph("2.2.\tCon Acta de Entrega Recepción Definitiva del 20/06/2024 se recibió la obra.")
    inf.save(str(tmp_path / "informe.docx"))
    # índice hecho a mano (o con la versión anterior): solo el oficio
    idx = docx.Document()
    idx.add_paragraph("ÍNDICE DE DOCUMENTOS - CONVENIO NRO. 89-PSM-2022")
    t = idx.add_table(rows=2, cols=4)
    for c, v in enumerate(["N.º", "DOCUMENTO", "FECHA", "ARCHIVO"]):
        t.cell(0, c).text = v
    for c, v in enumerate(["1", "Oficio Nro. 062-2021", "12/02/2021", "2021-02-12_Oficio_062-2021.pdf"]):
        t.cell(1, c).text = v
    idx.save(str(tmp_path / "indice.docx"))
    r = crearEntrega(tmp_path / "indice.docx", [conv], tmp_path / "ENTREGA",
                     informe_final=tmp_path / "informe.docx")
    estado = r["resumen"]["Estado del índice"]
    assert "ÍNDICE COMPLETO" not in estado
    assert "Acta de recepción definitiva" in r["resumen"]["Citados en el informe y sin fila en el índice"]
