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


def _docx(ruta, filas, convenio="999-GPI-PS-2020"):
    cuerpo = _p(f"ÍNDICE DE DOCUMENTOS - CONVENIO NRO. {convenio}") + _p("A. ORIGEN") + _tabla(
        [["N.º", "DOCUMENTO", "FECHA", "ARCHIVO", "ESTADO"]] + filas)
    with zipfile.ZipFile(ruta, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {_NS}><w:body>{cuerpo}</w:body></w:document>")


def _docs(r):
    """Archivos de la carpeta de entrega, sin el índice en PDF con enlaces."""
    return [p for p in r["carpeta"].iterdir() if p != r.get("indice_pdf")]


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
    nombres = sorted(p.name for p in _docs(r))
    assert r["indice_pdf"].name.startswith("00_INDICE_")
    assert nombres == [
        "01 - 12 sep 2022 - Fiel cumplimiento.pdf",  # fecha y nombre del indice
        "02 - 20 ene 2021 - Certificación.pdf",
        "03 - 23 dic 2020 - Resolución.pdf",
        "04-1 - 26 oct 2019 - Acta de asamblea.pdf",
        "04-2 - 26 oct 2019 - Acta asamblea.pdf",   # 'SIN NUMERO' -> nombre del indice
    ]
    with fitz.open(r["carpeta"] / "01 - 12 sep 2022 - Fiel cumplimiento.pdf") as d:
        assert d.page_count == 5
    with fitz.open(r["carpeta"] / "03 - 23 dic 2020 - Resolución.pdf") as d:
        assert d.page_count == 3
    s = r["resumen"]
    assert (s["Copiados"], s["Copiados para revisar"], s["No encontrados"]) == (5, 0, 1)
    assert r["informe"].exists() and r["informe"].parent == tmp_path
    ws = openpyxl.load_workbook(r["informe"])["Entrega"]
    assert ws.cell(2, 5).value == "No encontrado" and ws.cell(2, 4).value == "24085474.pdf"

    # segunda vez: ACTUALIZA la misma carpeta (no crea ENTREGA_2) y no busca dentro de ella;
    # solo cambia el índice PDF (lleva la fecha de hoy)
    antes = {p.name: p.stat().st_mtime_ns for p in _docs(r)}
    r2 = crearEntrega(idx, [tmp_path], tmp_path / "ENTREGA")
    assert r2["carpeta"] == r["carpeta"] and not (tmp_path / "ENTREGA_2").exists()
    assert r2["resumen"]["Copiados"] == 5
    assert {p.name: p.stat().st_mtime_ns for p in _docs(r2)} == antes   # iguales: no se tocan
    assert "0 nuevos, 1 cambiados, 5 iguales, 0 que ya no van" in r2["resumen"]["Carpeta existente"]
    assert not [p for p in tmp_path.iterdir() if p.name.startswith(".~")]
    # con actualizar=False sigue creando otra
    r3 = crearEntrega(idx, [origen], tmp_path / "ENTREGA", actualizar=False)
    assert r3["carpeta"].name == "ENTREGA_2"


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
    assert [p.name for p in _docs(r)] == ["01 - 01 ene 2021 - Oficio A.pdf"]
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
    assert [p.name for p in _docs(r)] == ["01 - 01 feb 2021 - Oficio B.pdf"]


def test_nombre_legible():
    from pathlib import Path
    from salida.entrega import nombreLegible
    assert nombreLegible("07", Path("24085474.pdf"), date(2021, 5, 17)) == "07 - 17 may 2021 - 24085474.pdf"
    assert nombreLegible("08", Path("Oficio_sin_fecha.PDF"), None) == "08 - Oficio sin fecha.pdf"


# ---------------------------------------------------- documento dentro de un PDF grande
def _expediente(ruta, hojas):
    """PDF con varias hojas de texto (cada elemento: lineas de una hoja)."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for lineas in hojas:
        pag = d.new_page()
        for i, l in enumerate(lineas):
            pag.insert_text((60, 60 + 16 * i), l, fontsize=10)
    d.save(ruta)
    d.close()


def _oficio(numero, fecha_txt, cuerpo="Por medio del presente me dirijo a usted para informar.",
            tipo="Oficio"):
    return [f"{tipo} Nro. {numero}", f"Ibarra, {fecha_txt}", "Señor", "Presidente del GAD",
            "Presente.-", "De mi consideración:", cuerpo,
            "Texto del documento con varias palabras para que la hoja tenga contenido real.",
            "Atentamente,", "Firma"]


def test_extrae_solo_el_documento_del_pdf_grande(tmp_path):
    from salida.entrega import EXTRAIDO, EXTRAIDO_REVISAR, NO_ADENTRO
    def relleno(k):
        return [_oficio(f"{k}{i}-OTRO-2021", f"{i + 2} de abril de 2021") for i in range(3)]
    hojas = (relleno(1)
             + [_oficio("130-GADPRA-2021", "11 de marzo de 2021")]                       # hoja 4
             + relleno(2)
             + [_oficio("IMI-OC-2021-00916-M", "12 de mayo de 2021", tipo="Memorando"),  # 8-9
                ["Memorando Nro. IMI-OC-2021-00916-M", "Ibarra, 12 de mayo de 2021",
                 "continuación del memorando con más texto del documento original."]]
             + [_oficio("140-GADPRA-2021", "20 de marzo de 2021",
                        cuerpo="En atención al Oficio Nro. 130-GADPRA-2021 se responde.")]  # 10
             + relleno(3)[:1]                                                            # 11
             + [["ACTA DE ENTREGA RECEPCIÓN", "Ibarra, 5 de mayo de 2021",               # 12-13
                 "En la parroquia Ambuquí se reúnen las partes para la entrega de la obra.",
                 "Texto del acta con varias palabras para que la hoja tenga contenido real.",
                 "Para constancia firman las partes."]] * 2)
    grande = "1401 GAD PARROQUIAL RURAL AMBUQUI 33-PSM-2020.pdf"
    origen = tmp_path / "o"
    _expediente(origen / grande, hojas)
    idx = tmp_path / "i.docx"
    _docx(idx, [
        ["1", "Oficio Nro. 130-GADPRA-2021", "11/03/2021", grande, ""],
        ["2", "Memorando Nro. IMI-OC-2021-00916-M", "12/05/2021", grande, ""],
        ["3", "Oficio Nro. 999-XYZ-2021 (no está)", "01/01/2021", grande, ""],
        ["4", "Acta de entrega", "05/05/2021", grande + " (págs. 12-13)", ""],
    ])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    por = {x.entrada.numero: x for x in r["resultados"]}
    assert por["1"].estado == EXTRAIDO and por["2"].estado == EXTRAIDO
    assert por["3"].estado == NO_ADENTRO and por["3"].destino is None
    assert "págs. 12-15" in por["3"].observacion
    assert por["4"].estado == EXTRAIDO and "12-13" in por["4"].observacion
    with fitz.open(por["1"].destino) as d:
        assert d.page_count == 1 and "130-GADPRA-2021" in d[0].get_text()
    with fitz.open(por["2"].destino) as d:
        assert d.page_count == 2
    with fitz.open(por["4"].destino) as d:
        assert d.page_count == 2
    # nombre = el documento tal como lo escribe el indice
    assert por["1"].destino.name.endswith("11 mar 2021 - Oficio Nro. 130-GADPRA-2021.pdf")
    assert len(list(_docs(r))) == 3
    assert r["resumen"]["Extraídos de un PDF grande"] == 3
    assert r["resumen"]["No hallados dentro del PDF"] == 1
    assert EXTRAIDO_REVISAR not in {x.estado for x in r["resultados"]}


def test_prefiere_archivo_suelto_y_no_toca_documentos_ya_separados(tmp_path):
    relleno = [["Hoja de relleno del expediente con texto suficiente para leerse."]] * 6
    grande = "EXPEDIENTE.pdf"
    origen = tmp_path / "o"
    _expediente(origen / grande, relleno + [_oficio("130-GADPRA-2021", "11 de marzo de 2021")])
    # el mismo documento ya separado por el Archivador
    _expediente(origen / "s" / "2021-03-11_Oficio_130-GADPRA-2021.pdf",
                [_oficio("130-GADPRA-2021", "11 de marzo de 2021")])
    # un estudio largo ya separado y citado una sola vez: se copia entero, como siempre
    _expediente(origen / "2020-06-01_Informe_SIN_NUMERO.pdf", relleno * 2)
    idx = tmp_path / "i.docx"
    _docx(idx, [["1", "Oficio Nro. 130-GADPRA-2021", "11/03/2021", grande, ""],
                ["2", "Estudio del GPI", "01/06/2020", "2020-06-01_Informe_SIN_NUMERO.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    por = {x.entrada.numero: x for x in r["resultados"]}
    assert por["1"].estado == "Copiado" and por["1"].origen.name.startswith("2021-03-11_Oficio")
    assert "archivo suelto" in por["1"].observacion
    assert por["2"].estado == "Copiado"
    with fitz.open(por["2"].destino) as d:
        assert d.page_count == 12


def test_fila_grupo_sale_documento_por_documento(tmp_path):
    from salida.extraer_documento import esGrupo
    assert esGrupo("Facturas, comprobantes de retención, reportes SPI e informes")
    assert esGrupo("Acta Nro. 22-2020 del Concejo y Resolución GAD-MI-135-2020-SG")
    assert not esGrupo("Memorando PCIS-2020-01161-M (solicitud de certificación presupuestaria)")
    assert not esGrupo("Informe Técnico del Presupuesto Participativo")
    hojas = ([["Hoja de relleno del expediente con texto suficiente para leerse."]] * 3
             + [_oficio("105-2021", "11 de marzo de 2021"),
                _oficio("IMI-OC-2021-00254-M", "28 de abril de 2021", tipo="Memorando"),
                _oficio("284-2021", "17 de junio de 2021")])
    grande = "EDITADO.pdf"
    origen = tmp_path / "o"
    _expediente(origen / grande, hojas)
    idx = tmp_path / "i.docx"
    _docx(idx, [["27", "Facturas, comprobantes de retención e informes de fiscalización", "2021",
                 grande + ", pp. 4-6", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    nombres = sorted(x.destino.name for x in r["resultados"])
    assert nombres == ["01-1 - 11 mar 2021 - Oficio Nro. 105-2021.pdf",
                       "01-2 - 28 abr 2021 - Memorando Nro. IMI-OC-2021-00254-M.pdf",
                       "01-3 - 17 jun 2021 - Oficio Nro. 284-2021.pdf"]
    for x in r["resultados"]:
        with fitz.open(x.destino) as d:
            assert d.page_count == 1


def test_sin_nombre_de_archivo_busca_por_el_documento(tmp_path):
    origen = tmp_path / "o"
    _pdf(origen / "ACTA DE RECEPCION DEFINITIVA.pdf", texto="def")
    _pdf(origen / "ACTA DE RECEPCION PROVISIONAL.pdf", texto="prov")
    _pdf(origen / "ANTICIPO.pdf", texto="ant")
    idx = tmp_path / "i.docx"
    consulta = "Consulta pública en el Sistema Oficial de Contratación Pública (www.compraspublicas.gob.ec)"
    _docx(idx, [["41", "Acta de recepción definitiva del contrato 041-GPI-PS-2021", "22/02/2022", consulta, ""],
                ["39", "Reporte BCE del anticipo al contratista", "25/10/2021", consulta, ""],
                ["38", "Publicación del proceso en el portal", "02/06/2021", consulta, ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    por = {x.entrada.numero: x for x in r["resultados"]}
    assert por["41"].estado == "Copiado - revisar" and por["41"].origen.name == "ACTA DE RECEPCION DEFINITIVA.pdf"
    assert por["39"].origen.name == "ANTICIPO.pdf"
    assert por["38"].estado == "No encontrado"


def test_mismo_documento_dos_veces_se_copia_el_de_mas_hojas(tmp_path):
    origen = tmp_path / "o"
    of = _oficio("GPI-NA-DGPL-SPC-2021-0006-O", "20 de enero de 2021")
    anexo = ["Anexo del oficio con la tabla de valores transferidos al contratista",
             "Rubro cantidad valor unitario total general del convenio firmado"]
    _expediente(origen / "a" / "2021-01-20_Oficio_GPI-NA-DGPL-SPC-2021-0006-O.pdf", [of, anexo])
    _expediente(origen / "b" / "2021-01-20_Oficio_GPI-NA-DGPL-SPC-2021-0006-O.pdf", [of])
    _expediente(origen / "2021-01-20_Memorando_PCIS-2021-00111-M.pdf",
                [_oficio("PCIS-2021-00111-M", "20 de enero de 2021", tipo="Memorando")])
    _expediente(origen / "2021-01-20_Memorando_IMI-PCIS-2021-00111-M.pdf",
                [_oficio("PCIS-2021-00111-M", "20 de enero de 2021", tipo="Memorando"), anexo])
    # mismo nombre pero documentos distintos: se copian los dos
    _expediente(origen / "x" / "2020-12-23_Acta_SIN_NUMERO.pdf", [_oficio("39-2020", "23 de diciembre de 2020", tipo="Acta")])
    _expediente(origen / "y" / "2020-12-23_Acta_SIN_NUMERO.pdf",
                [["Acta de sesión del concejo con otra materia muy distinta a la anterior",
                  "Se aprueba la ordenanza de presupuesto participativo para las parroquias",
                  "Firman los concejales presentes en la sesión ordinaria del cantón"],
                 ["Segunda hoja del acta del concejo con las firmas de los concejales",
                  "Certifico que la presente acta fue aprobada en la sesión siguiente"]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["9", "Oficio GPI-NA-DGPL-SPC-2021-0006-O", "20/01/2021",
                 "2021-01-20_Oficio_GPI-NA-DGPL-SPC-2021-0006-O.pdf", ""],
                ["8", "Memorando PCIS-2021-00111-M", "20/01/2021",
                 "2021-01-20_Memorando_PCIS-2021-00111-M.pdf; 2021-01-20_Memorando_IMI-PCIS-2021-00111-M.pdf", ""],
                ["12", "Acta", "23/12/2020", "2020-12-23_Acta_SIN_NUMERO.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    por = {}
    for x in r["resultados"]:
        por.setdefault(x.entrada.numero, []).append(x)
    assert len(por["9"]) == 1 and por["9"][0].origen.parent.name == "a"
    assert "menos hojas: no se copió" in por["9"][0].observacion
    assert len(por["8"]) == 1 and "IMI-PCIS" in por["8"][0].origen.name
    assert len(por["12"]) == 2


def test_marca_en_el_pdf_lo_que_cita_el_informe_final(tmp_path):
    """Con el informe final: en la copia se pinta el dato citado y va una nota en la 1.ª hoja."""
    from salida.citas_informe import citasDelDocumento, leerInforme
    origen = tmp_path / "origen"
    _expediente(origen / "oficio.pdf",
                [_oficio("130-GADPRA-2021", "11 de marzo de 2021",
                         cuerpo="Se solicita el pago de USD 69.300,00 del primer desembolso.")])
    _pdf(origen / "otro.pdf", 1, "nada que ver")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Oficio Nro. 130-GADPRA-2021", "11/03/2021", "oficio.pdf", "Adjunto"],
                ["2", "Acta de reunión", "01/02/2021", "otro.pdf", "Adjunto"]])
    inf = tmp_path / "informe.docx"
    cuerpo = (_p("ANTECEDENTES") + _p("2.4. Con Oficio Nro. 130-GADPRA-2021 de 11 de marzo de 2021 "
                                      "el GAD pidió USD 69.300,00.")
              + _p("2.5. Otro párrafo sin citas."))
    with zipfile.ZipFile(inf, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {_NS}><w:body>{cuerpo}</w:body></w:document>")

    parrafos = leerInforme(inf)
    cita = citasDelDocumento(parrafos, "Oficio Nro. 130-GADPRA-2021", "999-GPI-PS-2020")
    assert cita.numerales == "2.4" and "69.300,00" in cita.datos

    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA", informe_final=inf)
    por = {x.entrada.numero: x for x in r["resultados"]}
    assert por["1"].citado.startswith("2.4") and not por["2"].citado
    d = fitz.open(por["1"].destino)
    tipos = [a.type[1] for a in d[0].annots()]
    marcado = " ".join(d[0].get_textbox(a.rect) for a in d[0].annots() if a.type[1] == "Highlight")
    d.close()
    assert "Highlight" in tipos and "Text" in tipos and "FreeText" in tipos
    assert "69.300,00" in marcado and "130-GADPRA-2021" in marcado
    assert fitz.open(origen / "oficio.pdf")[0].first_annot is None   # el original queda intacto
    ws = openpyxl.load_workbook(r["informe"])["Entrega"]
    assert ws.cell(1, 9).value == "Citado en el informe"


def test_fisico_ya_escaneado_con_otro_nombre_se_halla_por_contenido(tmp_path):
    """David escanea los FÍSICOS, los separa con el Archivador y los guarda con otro nombre:
    se buscan por lo que dicen y se saca solo el documento, con el nombre del índice."""
    origen = tmp_path / "convenio"
    hojas = ([_oficio("101-OTRO-2021", "2 de marzo de 2021")]
             + [_oficio("130-GADPRA-2021", "11 de marzo de 2021")]
             + [_oficio("555-XYZ-2021", "20 de marzo de 2021", tipo="Memorando")] * 1
             + [_oficio("777-ABC-2021", "25 de marzo de 2021")])
    _expediente(origen / "copias certificadas" / "escaneo 1.pdf", hojas)
    # una entrega vieja con el mismo documento no se usa como origen
    _expediente(origen / "ENTREGA_vieja" / "01 - Oficio.pdf", [hojas[1]])
    idx = tmp_path / "i.docx"
    _docx_origen(idx, [["1", "Oficio Nro. 130-GADPRA-2021", "11/03/2021", "Físico", "—"],
                       ["2", "Memorando Nro. 555-XYZ-2021", "20/03/2021", "Digital",
                        "memorando_que_no_existe.pdf"],
                       ["3", "Oficio Nro. 999-NADA-2021", "01/04/2021", "Físico", "—"]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    por = {x.entrada.numero: x for x in r["resultados"]}
    assert por["1"].estado.startswith("Extraído") and "FÍSICO" in por["1"].observacion
    assert por["1"].origen.name == "escaneo 1.pdf"
    assert por["2"].estado.startswith("Extraído") and por["2"].origen.name == "escaneo 1.pdf"
    assert por["3"].estado == "Físico - falta escanear"
    nombres = sorted(p.name for p in _docs(r))
    assert nombres == ["01 - 20 mar 2021 - Memorando Nro. 555-XYZ-2021.pdf",
                       "02 - 11 mar 2021 - Oficio Nro. 130-GADPRA-2021.pdf"]
    for n in nombres:
        assert fitz.open(r["carpeta"] / n).page_count == 1


def test_nunca_copia_el_informe_ni_indices(tmp_path):
    origen = tmp_path / "convenio"
    _pdf(origen / "2021-01-20_Oficio_000056.pdf", texto="oficio")
    _pdf(origen / "33-PSM-2020_INFORME_TECNICO_ECONOMICO_v08.pdf", texto="informe")
    _pdf(origen / "00_INDICE_33-PSM-2020.pdf", texto="indice")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Oficio", "20/01/2021", "2021-01-20_Oficio_000056.pdf", ""],
                ["2", "Informe", "", "33-PSM-2020_INFORME_TECNICO_ECONOMICO_v08.pdf", ""],
                ["3", "Índice", "", "00_INDICE_33-PSM-2020.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    assert [p.name for p in _docs(r)] == ["01 - 20 ene 2021 - Oficio.pdf"]
    assert r["resumen"]["Informes/índices no usados como respaldo"] == 2


def test_actualiza_carpeta_existente(tmp_path, monkeypatch):
    """Lo que ya no sale se retira (Papelera o _REEMPLAZADOS_), lo puesto a mano no se toca."""
    from herramientas import repetidos_motor
    from salida.entrega import nombreSugerido
    # como en una flash (sin Papelera): así se puede revisar adónde fue lo retirado
    monkeypatch.setattr(repetidos_motor, "tiene_papelera", lambda ruta: False)
    origen = tmp_path / "convenio"
    _pdf(origen / "2021-01-20_Oficio_000056.pdf", texto="oficio")
    _pdf(origen / "2021-03-01_Acta_000057.pdf", texto="acta")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Oficio", "20/01/2021", "2021-01-20_Oficio_000056.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA_X")
    (r["carpeta"] / "mi nota.txt").write_text("a mano")
    assert nombreSugerido("X", tmp_path) == "ENTREGA_X"
    _docx(idx, [["1", "Acta", "01/03/2021", "2021-03-01_Acta_000057.pdf", ""],
                ["2", "Oficio", "20/01/2021", "2021-01-20_Oficio_000056.pdf", ""]])
    r2 = crearEntrega(idx, [origen], tmp_path / "ENTREGA_X")
    assert r2["carpeta"] == r["carpeta"]
    assert sorted(p.name for p in _docs(r2)) == ["01 - 01 mar 2021 - Acta.pdf",
                                                  "02 - 20 ene 2021 - Oficio.pdf", "mi nota.txt"]
    assert all(x.destino.exists() for x in r2["resultados"] if x.destino)
    viejos = list((tmp_path / "_REEMPLAZADOS_ENTREGA_X").rglob("*.pdf"))
    assert [p.name for p in viejos] == ["01 - 20 ene 2021 - Oficio.pdf"]
    assert "1 que ya no van" in r2["resumen"]["Carpeta existente"]
    # una tercera vez no busca en _REEMPLAZADOS_ (no hay copias repetidas)
    r3 = crearEntrega(idx, [tmp_path], tmp_path / "ENTREGA_X")
    assert r3["resumen"]["Copiados"] == 2


def test_nombre_sugerido_usa_la_carpeta_vieja(tmp_path):
    from salida.entrega import nombreSugerido
    (tmp_path / "ENTREGA_33-PSM-2020_2026-11-08").mkdir()
    assert nombreSugerido("33-PSM-2020", tmp_path) == "ENTREGA_33-PSM-2020_2026-11-08"
    assert nombreSugerido("33-PSM-2020") == "ENTREGA_33-PSM-2020"


def test_completar_de_a_poco(tmp_path):
    """La vez siguiente dice qué apareció, qué sigue faltando y si el índice quedó completo."""
    from salida.entrega import revisionAnterior, textoAvance
    a, b = tmp_path / "carpeta_a", tmp_path / "carpeta_b"
    _pdf(a / "2021-01-20_Oficio_000056.pdf", texto="oficio")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Oficio", "20/01/2021", "2021-01-20_Oficio_000056.pdf", ""],
                ["2", "Acta", "01/03/2021", "2021-03-01_Acta_000057.pdf", ""],
                ["3", "Informe", "02/03/2021", "2021-03-02_Informe_000058.pdf", ""]])
    r = crearEntrega(idx, [a], tmp_path / "ENTREGA_X")
    p = r["progreso"]
    assert p["primera"] and len(p["faltan"]) == 2 and not p["completo"]
    assert "Faltan 2" in textoAvance(p)
    antes = revisionAnterior(r["carpeta"])
    assert sorted(f["numero"] for f in antes["faltan"]) == ["2", "3"]
    assert antes["carpetas"] == [str(a)] and antes["firmas"]

    # un archivo nuevo en la misma carpeta + una carpeta nueva con el otro
    _pdf(a / "2021-03-01_Acta_000057.pdf", texto="acta")
    _pdf(b / "2021-03-02_Informe_000058.pdf", texto="informe")
    r2 = crearEntrega(idx, [a, b], tmp_path / "ENTREGA_X")
    p2 = r2["progreso"]
    assert r2["carpeta"] == r["carpeta"]
    assert sorted(x.entrada.numero for x in p2["hallados_ahora"]) == ["2", "3"]
    assert p2["carpetas_nuevas"] == [str(b)]
    assert {x.name for x in p2["archivos_nuevos"]} == {"2021-03-01_Acta_000057.pdf",
                                                       "2021-03-02_Informe_000058.pdf"}
    assert p2["completo"] and "ÍNDICE COMPLETO" in r2["resumen"]["Estado del índice"]
    assert revisionAnterior(r2["carpeta"])["faltan"] == []


def test_no_entrega_hojas_que_no_son_el_documento(tmp_path):
    """Caso real de David (2026-12-07): el índice dice «Acta de recepción definitiva Nro. 001-2022»
    y las hojas que se sacaban eran comprobantes de pago. No se entrega: se avisa qué eran."""
    from salida.entrega import EXTRAIDO_REVISAR, NO_COINCIDE
    comprobante = ["GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA", "Comprobante: CE EGRESO/2022/0956",
                   "Fecha: 28/04/2022", "Proveedor: GAD PARROQUIAL RURAL AMBUQUI",
                   "Detalle del Comprobante: CONVENIO NO. 33-PSM-2020 TRANSFERENCIA DE RECURSOS",
                   "Valor 92,400.00 tercer desembolso del presupuesto participativo 2020"]
    hojas = [_oficio(f"{i}-OTRO-2021", "2 de abril de 2021") for i in range(3)] + [comprobante] * 2
    grande = "EXPEDIENTE FINANCIERO.pdf"
    origen = tmp_path / "o"
    _expediente(origen / grande, hojas)
    idx = tmp_path / "i.docx"
    _docx(idx, [["1", "Acta de recepción definitiva Nro. 001-2022", "22/02/2022", grande + " (págs. 4-5)", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    x = r["resultados"][0]
    assert x.estado == NO_COINCIDE and x.destino is None
    assert "Comprobante" in x.observacion and "ok" in x.observacion
    assert r["resumen"]["No eran el documento (no se entregaron)"] == 1
    # si el acta está en otro archivo, se usa esa
    _expediente(origen / "actas.pdf", [_oficio("1-OTRO-2021", "3 de abril de 2021"),
                                       ["ACTA DE RECEPCIÓN DEFINITIVA Nro. 001-2022", "Ibarra, 22 de febrero de 2022",
                                        "Las partes reciben de manera definitiva la obra del convenio.",
                                        "Texto del acta con varias palabras para que la hoja tenga contenido."]])
    r = crearEntrega(idx, [origen], tmp_path / "E2")
    x = r["resultados"][0]
    assert x.estado == EXTRAIDO_REVISAR and x.origen.name == "actas.pdf", (x.estado, x.observacion)
    assert "no era este documento" in x.observacion
    # «ok» en el índice: el usuario ya lo revisó, se entrega como dice
    _docx(idx, [["1", "Acta de recepción definitiva Nro. 001-2022", "22/02/2022",
                 grande + " (págs. 4-5 ok)", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E3")
    assert r["resultados"][0].estado != NO_COINCIDE


def test_pedazo_de_otro_documento_va_completo_y_dice_por_que(tmp_path):
    """Caso real de David (2026-12-07): «Proceso MCO-GADAMB-2021-002» salía como la hoja 2 de un
    informe que solo lo menciona. Va el informe completo, con su nombre y el porqué."""
    import pymupdf as fitz
    from salida.entrega import EXTRAIDO_REVISAR
    informe1 = ["GAD PARROQUIAL RURAL AMBUQUI", "INFORME TÉCNICO DE SEGUNDO DESEMBOLSO",
                "Convenio Nro. 33-PSM-2020", "1.- ANTECEDENTES", "Mediante convenio se acordó la transferencia de "
                "recursos del presupuesto participativo para obras viales en la parroquia."]
    informe2 = ["Mejoramiento vial comunidades | $20,000.00", "altas",
                "Con Oficio Nro. 062-2021 GAD AMBUQUI, presenta la Adjudicación de tres procesos de",
                "contratación de obra:", "CDC-GADAMB-001-2020 Construcción de varias obras de infraestructura vial",
                "3.- RECOMENDACION: se proceda a realizar la transferencia del segundo desembolso."]
    hojas = [_oficio("1-OTRO-2021", "2 de abril de 2021"), informe1, informe2,
             _oficio("2-OTRO-2021", "3 de abril de 2021")]
    grande = "EXPEDIENTE.pdf"
    origen = tmp_path / "o"
    _expediente(origen / grande, hojas)
    idx = tmp_path / "i.docx"
    _docx(idx, [["10", "Consultoría CDC-GADAMB-001-2020", "11/03/2021", grande + " (págs. 3)", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "E")
    x = r["resultados"][0]
    assert x.estado == EXTRAIDO_REVISAR, (x.estado, x.observacion)
    assert "se menciona en la hoja 3" in x.observacion and "completo" in x.observacion
    with fitz.open(x.destino) as d:
        assert d.page_count == 2 and "SEGUNDO DESEMBOLSO" in d[0].get_text()
    assert "cita Consultoría CDC-GADAMB-001-2020" in x.destino.name, x.destino.name


def test_memorando_que_cita_el_contrato_no_es_el_contrato():
    """Caso David 2026-12-07: el índice dice «Contrato 003-MCO-GADAM-2021» y salía un memorando
    que cita ese contrato arriba. Su propio título dice Memorando: no es el contrato."""
    from salida import extraer_documento as ed
    memo = ("GOBIERNO\nAUTONOMO\nDESCENTRALIZADO\nMemorando Nro. IMI-OC-2021-01135-M\n"
            "Ibarra, 10 de junio de 2021\nSe informa que el contratista incumple la Cláusula "
            "Undécima del contrato N* 003-MCO-GADAM-2021, ya que en sus literales " + "x " * 60)
    b = ed.preparar("Contrato Nro. 003-MCO-GADAM-2021", None)
    ok, que = ed.verificar(b, [memo])
    assert ok is False and "Memorando" in que
    contrato = ("GOBIERNO AUTONOMO\nCONTRATO Nro. 003-MCO-GADAM-2021\nCOMPARECIENTES\n"
                "Comparecen a la celebración del presente contrato " + "x " * 60)
    assert ed.verificar(b, [contrato])[0] is True
    # un informe del administrador del contrato SÍ es lo que pide un índice que dice «Informe»
    inf = ("INFORME No 1 ADMINISTRADOR CONTRATO Nº 003-MCO-GADAM-2021\n" + "x " * 60)
    assert ed.verificar(ed.preparar("Informe Nro. 1 administrador contrato 003-MCO-GADAM-2021",
                                    None), [inf])[0] is True
    assert ed.verificar(b, [inf])[0] is False   # índice dice Contrato: el informe no lo es


def test_seis_casos_de_david_33_psm_2020():
    """Revisión de David (2026-12-07) de la entrega del 33-PSM-2020."""
    from salida import extraer_documento as ed
    relleno = " texto del documento con varias palabras" * 6
    # 5) memorando PCIS que en su primera línea cita el memorando SC: no es el SC
    memo = ("ADMINISTRACIÓN 2019 - 2023\nMemorando No. PCIS-2020-01251-M\nCon Memorando Nro. "
            "SC-2020-00557-M 31 de Agosto del 2020 Secretaria General hace la entrega" + relleno)
    assert ed.verificar(ed.preparar("Memorando SC-2020-00557-M", None), [memo])[0] is False
    assert ed.verificar(ed.preparar("Memorando PCIS-2020-01251-M", None), [memo])[0] is True
    # 3) oficio que nombra el proceso: el número de su título es otro
    of = ("GAD PARROQUIAL\nOficio Nº 105-2021 GAD. AMBUQUI\nAmbuquí, 11 de marzo del 2021\n"
          "CONTRATISTA PROCESO: MCO-GADAMB-2021-002" + relleno)
    assert ed.verificar(ed.preparar("Proceso MCO-GADAMB-2021-002", None), [of])[0] is False
    assert ed.verificar(ed.preparar("Oficio Nro. 105-2021", None), [of])[0] is True
    # 2) comprobante de egreso que dice «ANTICIPO DEL CONVENIO NO. 33-PSM-2020»
    ce = ("GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA\nC EGRES0/2020/1401\nComprobante: CE\n"
          "Detalle del Comprobante: ANTICIPO DEL CONVENIO NO. 33-PSM-2020" + relleno)
    conv = ed.preparar("Convenio Nro. 33-PSM-2020", None)
    assert ed.verificar(conv, [ce])[0] is False
    assert ed.verificar(conv, ["ADMINISTRACIÓN\nCONVENIO 33-PSM-2020\nCONVENIO DE TRANSFERENCIA"
                               + relleno])[0] is True
    # 6) hoja a media página de un informe que menciona el contrato: no es el contrato
    inf = ["INFORME DE TERCER DESEMBOLSO\nConvenio 33-PSM-2020" + relleno,
           "28 de mayo del 2021, mediante oficio, terminación de los trabajos del contrato Nro. "
           "002-MCO-GADAM-2021, se informa al Sr. Juan García" + relleno]
    ok, que, hojas, ampliado = ed.comprobar(ed.preparar("Contrato 002-MCO-GADAM-2021", None), inf, [1])
    assert ok is False and ampliado and hojas == [0, 1] and "Informe" in que
    # sin el inicio a la vista tampoco se puede afirmar que sea el contrato
    assert ed.comprobar(ed.preparar("Contrato 002-MCO-GADAM-2021", None), inf[1:], [0])[0] is not True
    # 1) su propio informe de visita no es respaldo de la consultoría que menciona
    assert ed.esTrabajoPropio("Informe_Visita_Convenio_33-PSM-2020_Ambuqui-signed.pdf")
    assert ed.esTrabajoPropio("x.pdf", "REUNIÓN DE TRABAJO PARA LA LIQUIDACIÓN DEL CONVENIO NRO. 33")
    assert not ed.esTrabajoPropio("2020-08-20_Acta_21-2020.pdf", "ACTA NRO. 21-2020")
    assert ed.pideTrabajoPropio("Informe de visita al convenio 33-PSM-2020")
    # 4) acta de una hoja que se corta en los considerandos
    acta = ed.preparar("Acta Nro. 21-2020", None)
    assert ed.pareceIncompleto(acta, ["ACTA NRO. 21-2020\nCONSIDERANDO:\nQue," + relleno])
    assert not ed.pareceIncompleto(acta, ["ACTA NRO. 21-2020" + relleno + "\nLo certifico."])


def test_acta_incompleta_busca_copia_completa(tmp_path):
    from salida.entrega import crearEntrega
    corta = tmp_path / "o" / "01_HABILITANTES" / "2020-08-20_Acta_21-2020.pdf"
    _expediente(corta, [["ACTA NRO. 21-2020", "SESION ORDINARIA 19, 20 DE AGOSTO DEL 2020",
                         "CONSIDERANDO:", "Que, la Constitución de la República establece la "
                         "distribución de recursos entre los gobiernos autónomos descentralizados"]])
    larga = tmp_path / "o" / "05_FINANCIERO" / "EXPEDIENTE.pdf"
    _expediente(larga, [_oficio("1-OTRO-2021", "2 de abril de 2021"),
                        ["ACTA NRO. 21-2020", "SESION ORDINARIA 19, 20 DE AGOSTO DEL 2020",
                         "CONSIDERANDO:", "Que, la Constitución de la República establece la "
                         "distribución de recursos entre los gobiernos autónomos descentralizados"],
                        ["RESUELVE:", "Dar por conocida el Acta de Acuerdo suscrita entre el GAD "
                         "Municipal y el GAD Parroquial de Ambuquí para la transferencia.",
                         "Lo certifico.", "SECRETARIO GENERAL"],
                        _oficio("2-OTRO-2021", "3 de abril de 2021")])
    idx = tmp_path / "i.docx"
    _docx(idx, [["9", "Acta Nro. 21-2020", "20/08/2020", corta.name, ""]])
    x = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"][0]
    assert "incompleto" in x.observacion and "EXPEDIENTE.pdf" in x.observacion, x.observacion
    import pymupdf as fitz
    with fitz.open(x.destino) as d:
        assert d.page_count == 2 and "Lo certifico" in d[1].get_text()


def test_segunda_revision_de_david_33_psm_2020():
    from salida import extraer_documento as ed
    relleno = " texto del documento con varias palabras" * 6
    # comprobante: la fecha bajo «Comprobante: CE» no es un número de documento
    ce = ("GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA\nC EGRES0/2022/0956\nComprobante: CE\n"
          "BCE MUN. IBARRA Cta 47220004\nFecha: 28/04/2022\nDetalle: CE-2022-0956" + relleno)
    assert ed.verificar(ed.preparar("Comprobante de egreso CE-2022-0956", None), [ce])[0] is not False
    # acta de suspensión que nombra el proceso debajo de su título: no es «el proceso»
    acta = ("GAD PARROQUIAL\nACTA DE SUSPENSIÓN TEMPORAL DE OBRA\nCONTRATO No: 002-MCO-GADAMB-2021\n"
            "PROCESO: MCO-GADAMB-2021-003\nOBJETO:" + relleno)
    ok, que = ed.verificar(ed.preparar("Proceso MCO-GADAMB-2021-003", None), [acta])
    assert ok is False and "suspensi" in que.lower()
    # convenio con el número en la línea siguiente al título sí vale
    assert ed.verificar(ed.preparar("Convenio Nro. 33-PSM-2020", None),
                        ["CONVENIO\n33-PSM-2020\nCONVENIO DE TRANSFERENCIA" + relleno])[0] is True
    # título después de un membrete largo con basura de OCR
    sucio = "\n".join(["xx yy"] * 12) + "\nACTA DE REUNION Nro. 03935-GPC-R\nFecha: 2019-10-26" + relleno
    assert ed.verificar(ed.preparar("Acta Nro. 04465-GPC-R", None), [sucio])[0] is False
    # memorando que dice 1/2 al pie y no trae la 2/2
    memo = "Memorando No. PCIS-2020-01251-M\nPARA: Directora" + relleno + "\nDocumento generado por Quipux\n1/2"
    b = ed.preparar("Memorando PCIS-2020-01251-M", None)
    assert ed.hojasQueFaltan([memo]) == ([2], 2) and ed.pareceIncompleto(b, [memo])
    assert not ed.pareceIncompleto(b, [memo, memo.replace("1/2", "2/2")])


def test_no_se_entrega_desde_la_cuarentena_de_repetidos(tmp_path):
    from salida.entrega import listarArchivos
    (tmp_path / "_REPETIDOS_cuarentena" / "x").mkdir(parents=True)
    (tmp_path / "_REPETIDOS_cuarentena" / "x" / "a.pdf").write_bytes(b"%PDF")
    (tmp_path / "01_HABILITANTES").mkdir()
    (tmp_path / "01_HABILITANTES" / "b.pdf").write_bytes(b"%PDF")
    assert [p.name for p in listarArchivos([tmp_path])] == ["b.pdf"]


def test_tercera_revision_de_david_33_psm_2020():
    from salida import extraer_documento as ed
    relleno = " texto del documento con varias palabras" * 6
    # póliza con OCR pegado («Pólizade»): es una póliza, no «el proceso»
    pol = ("Pólizade Seguro de Fianzas Nro. :\n51539\nEndoso:\n0\nSECTOR PUBLICO\n"
           "Proceso MCO-GADAMB-2021-004 garantía de fiel cumplimiento" + relleno)
    ok, que = ed.verificar(ed.preparar("Proceso MCO-GADAMB-2021-004", None), [pol])
    assert ok is False and "liza" in que
    # hoja 2 de un memorando de Quipux escaneada aparte
    b = ed.preparar("Memorando PCIS-2020-01251-M", None)
    h1 = ("ADMINISTRACIÓN 2019 - 2023\nMemorando No. PCIS-2020-01251-M\nPARA: Directora\n"
          "ASUNTO: Solicitud de transferencia" + relleno + "\n1/2")
    h2 = ("ADMINISTRACIÓN 2019 - 2023\nMemorando No. PCIS-2020-01251-M\nCon Memorando Nro. "
          "SC-2020-00557-M se entregan los convenios" + relleno + "\nAtentamente")
    assert ed.esPrimeraHoja(h1) and not ed.esContinuacion(b, h1)
    assert ed.esContinuacion(b, h2)


def test_memorando_partido_en_dos_archivos_se_une(tmp_path):
    import pymupdf as fitz
    from salida.entrega import crearEntrega
    hab = tmp_path / "o" / "01_HABILITANTES"
    _expediente(hab / "2020-08-20_Memorando_PCIS-2020-01251-M.pdf",
                [["Memorando No. PCIS-2020-01251-M", "PARA: Directora Financiera",
                  "ASUNTO: Solicitud de Transferencia de Recursos del 30% del Convenio",
                  "FECHA: Ibarra, 02 de septiembre de 2020",
                  "Por medio del presente me dirijo a usted para solicitar la transferencia.",
                  "1/2"]])
    _expediente(hab / "2020-08-31_Memorando_PCIS-2020-01251-M_(2).pdf",
                [["Memorando No. PCIS-2020-01251-M",
                  "Con Memorando Nro. SC-2020-00557-M Secretaría General entrega los convenios.",
                  "Con estos antecedentes solicito la transferencia del 30% del monto total.",
                  "Atentamente,", "2/2"],
                 ["CONTROL DE DOCUMENTOS", "CONVENIOS", "FUNCIONARIO RESPONSABLE NOMBRE CARGO"]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["19", "Memorando PCIS-2020-01251-M", "02/09/2020",
                 "2020-08-20_Memorando_PCIS-2020-01251-M.pdf", ""]])
    x = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"][0]
    assert "UNIÓ" in x.observacion, x.observacion
    with fitz.open(x.destino) as d:
        assert d.page_count == 2 and "ASUNTO" in d[0].get_text() and "Atentamente" in d[1].get_text()


def test_proceso_se_nombra_por_lo_que_es(tmp_path):
    """Un proceso no es un documento: la fila «Proceso …» de un índice viejo no entrega nada
    (caso David 2026-12-07: «me sigues colocando el proceso con un acta de cierre»)."""
    from salida.entrega import NO_COINCIDE, crearEntrega
    hab = tmp_path / "o" / "01_HABILITANTES"
    _expediente(hab / "SIN_FECHA_Acta_SIN_NUMERO_(18).pdf",
                [["GOBIERNO AUTÓNOMO DESCENTRALIZADO", "ACTA DE CIERRE DE RECEPCIÓN DE OFERTAS "
                  "DEL PROCESO MCO-GADAMB-2021-003,", "En la parroquia de Ambuquí se procede al "
                  "cierre de recepción de ofertas del proceso indicado.", "Para constancia firman."]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["37", "Proceso MCO-GADAMB-2021-003", "12/03/2021",
                 "SIN_FECHA_Acta_SIN_NUMERO_(18).pdf", ""]])
    x = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"][0]
    assert x.estado == NO_COINCIDE and x.destino is None
    assert "no es un documento" in x.observacion


def test_puesto_a_mano_se_renombra_y_fechas_con_formato(tmp_path, monkeypatch):
    """Pedido de David (2026-12-07): pone en la carpeta de entrega un documento que encontró y
    al actualizar queda con el nombre de su fila; todos los nombres «N.º - fecha - documento»."""
    import salida.actualizar_carpeta as ac
    from salida.entrega import crearEntrega, tieneFormato
    monkeypatch.setattr(ac, "_retirar", lambda p, d, m: (p.unlink(), "Papelera")[1])
    origen = tmp_path / "o"
    _expediente(origen / "factura.pdf", [["AGUIRRE CIFUENTES JOSE RAUL", "FACTURA",
                                          "No.: 001-004-000000057",
                                          "FECHA Y HORA DE AUTORIZACION: 2021-05-07T13:35:49-05:00",
                                          "Construcción de obras de infraestructura vial"]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["1", "Factura Nro. 001-004-57", "", "factura.pdf", ""],
                ["2", "Oficio Nro. 777-2021", "", "oficio_777.pdf", ""]])
    E = tmp_path / "ENTREGA_99"
    r = crearEntrega(idx, [origen], E)
    fac = next(x for x in r["resultados"] if x.entrada.numero == "1")
    assert "07 may 2021" in fac.destino.name and tieneFormato(fac.destino.name), fac.destino.name
    assert next(x for x in r["resultados"] if x.entrada.numero == "2").estado == "No encontrado"
    # David lo encuentra, lo escanea y lo deja en la carpeta de entrega con cualquier nombre
    _expediente(E / "escaneo 0001.pdf", [_oficio("777-2021", "3 de abril de 2021")])
    r = crearEntrega(idx, [origen], E)
    of = next(x for x in r["resultados"] if x.entrada.numero == "2")
    assert of.destino and of.destino.exists() and "Oficio Nro. 777-2021" in of.destino.name
    assert tieneFormato(of.destino.name) and "a mano" in of.observacion
    assert not (E / "escaneo 0001.pdf").exists()
    assert all(tieneFormato(p.name) for p in E.iterdir() if p.name[0].isdigit() and not p.name.startswith("00"))


def test_fila_sin_archivo_con_numero_se_busca_dentro_de_los_pdf(tmp_path):
    """Caso David 2026-12-07 (33-PSM-2020 fila 51): «Oficio Nro. 130 GAD AMBUQUÍ 2023 (certificó
    que mantiene USD 53.837,37 …)» sin archivo en el índice salía «No encontrado» sin buscar."""
    from salida.entrega import crearEntrega
    otros = [_oficio(f"{i}-OTRO-2023", f"{i + 2} de mayo de 2023") for i in range(3)]
    gad = ["GOBIERNO AUTÓNOMO DESCENTRALIZADO PARROQUIAL RURAL DE AMBUQUÍ",
           "Oficio N° 0130-GADPRA-2023", "Ambuquí, 15 de mayo de 2023", "Señor Alcalde",
           "Presente.-", "Certifico que en la partida 7501050 se mantiene un saldo de",
           "USD 53.837,37 para la obra del convenio.", "Atentamente,", "Presidente del GAD"]
    _expediente(tmp_path / "o" / "EXPEDIENTE GAD.pdf", otros + [gad] + otros)
    idx = tmp_path / "i.docx"
    _docx(idx, [["51", "Oficio Nro. 130 GAD AMBUQUÍ 2023 (certificó que mantiene USD 53.837,37 "
                 "en la partida 7501050)", "", "Expediente del GAD parroquial", ""],
                ["52", "Oficio Nro. 999 GAD AMBUQUÍ 2023", "", "Expediente del GAD parroquial", ""]])
    r = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"]
    x = next(y for y in r if y.entrada.numero == "51")
    assert x.destino and x.destino.exists(), x.observacion
    assert fitz.open(x.destino).page_count == 1
    assert "53.837,37" in fitz.open(x.destino)[0].get_text()
    y = next(y for y in r if y.entrada.numero == "52")
    assert y.estado == "No encontrado" and "Nro. 999" in y.observacion


def test_archivo_con_numero_de_copia_y_fila_repetida(tmp_path):
    """Caso David 2026-12-14 (029-GPI-PS-2023): «Aprobacion de Liquidacion de obra (1).pdf» se
    leía sin el «(1)» → tomaba también el (2) y cada fila salía 2 veces; y «Memorando 0339-M»
    (fila 42) es el de la fila 40: no se copia dos veces."""
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    _expediente(o / "Aprobacion de Liquidacion de obra (1).pdf",
                [_oficio("PCI-DFIS-SFIS-2026-0339-M", "22 de abril de 2026", tipo="Memorando")] * 3)
    _expediente(o / "Aprobacion de Liquidacion de obra (2).pdf",
                [_oficio("PCI-DGVI-SEI-2026-0310-M", "22 de abril de 2026", tipo="Memorando")] * 2)
    idx = tmp_path / "i.docx"
    _docx(idx, [["40", "Memorando PCI-DFIS-SFIS-2026-0339-M", "22/04/2026",
                 "Aprobacion de Liquidacion de obra (1).pdf (3 pp.)", ""],
                ["41", "Memorando PCI-DGVI-SEI-2026-0310-M", "22/04/2026",
                 "Aprobacion de Liquidacion de obra (2).pdf (2 pp.)", ""],
                ["42", "Memorando 0339-M", "22/04/2026",
                 "Aprobacion de Liquidacion de obra (1).pdf (3 pp.)", ""]])
    E = tmp_path / "E"
    r = crearEntrega(idx, [o], E)["resultados"]
    por = {}
    for x in r:
        por.setdefault(x.entrada.numero, []).append(x)
    assert all(len(v) == 1 for v in por.values()), {k: [x.destino for x in v] for k, v in por.items()}
    assert por["40"][0].origen.name.endswith("(1).pdf") and por["41"][0].origen.name.endswith("(2).pdf")
    assert por["42"][0].destino == por["40"][0].destino and "fila 40" in por["42"][0].observacion
    pdfs = [p for p in E.iterdir() if p.suffix == ".pdf" and not p.name.startswith("00")]
    assert len(pdfs) == 2, [p.name for p in pdfs]


def test_numero_parecido_se_entrega_para_revisar(tmp_path):
    """Caso David 2026-12-14 (029-GPI-PS-2023 fila 33): el informe cita «Resolución Nro.
    PCI-DGVI-2025-035» y la resolución real (descargada) es «PCI-DCP-REF-PAC-2025-035»."""
    from salida.entrega import EXTRAIDO, crearEntrega
    o = tmp_path / "o" / "01_HABILITANTES"
    _expediente(o / "RESOLUCION PCI-DCP-REF-PAC-2025-035.pdf",
                [["PREFECTURA DE IMBABURA", "RESOLUCIÓN Nro. PCI-DCP-REF-PAC-2025-035",
                  "EL PREFECTO DE LA PROVINCIA DE IMBABURA", "CONSIDERANDO:",
                  "Que el artículo 226 de la Constitución dispone lo siguiente para el caso.",
                  "Dado en Ibarra, a 14 de noviembre de 2025",
                  "RESUELVE:", "Artículo 1.- Reformar el Plan Anual de Contratación 2025."]])
    _expediente(o / "RESOLUCION PCI-DCP-REF-PAC-2025-036.pdf",
                [["PREFECTURA DE IMBABURA", "RESOLUCIÓN Nro. PCI-DCP-REF-PAC-2025-036",
                  "Dado en Ibarra, a 26 de mayo de 2025", "RESUELVE:", "Artículo 1.- Otra cosa."]])
    _expediente(o / "otra.pdf", [_oficio("PCI-DGVI-SEI-2025-0062-O", "27 de mayo de 2025")])
    idx = tmp_path / "i.docx"
    _docx(idx, [["33", "Resolución Nro. PCI-DGVI-2025-035", "14/11/2025", "Expediente", ""],
                ["32", "Oficio Nro. PCI-DGVI-SEI-2025-0036-O", "27/05/2025", "Expediente", ""]])
    r = {x.entrada.numero: x for x in crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"]}
    x = r["33"]
    assert x.destino and x.destino.exists(), x.observacion
    assert x.estado != EXTRAIDO and "revisar" in x.estado.lower(), x.estado
    assert "PCI-DCP-REF-PAC-2025-35" in x.observacion and "PARECIDO" in x.observacion
    assert r["32"].estado == "No encontrado"     # otro número final: no es parecido
    # misma resolución parecida pero con OTRA fecha (26 de mayo): es otro documento
    _docx(idx, [["34", "Resolución Nro. PCI-DGVI-2025-036", "14/11/2025", "Expediente", ""]])
    r = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E2")["resultados"]
    assert r[0].estado == "No encontrado", (r[0].estado, r[0].observacion)


def test_cita_indirecta_no_es_no_encontrado(tmp_path):
    """Cita indirecta (David 2026-12-14): no se pide ni sale «No encontrado»; si está, se entrega."""
    from salida.entrega import CITA_INDIRECTA, crearEntrega
    o = tmp_path / "o"
    _expediente(o / "informe administrador.pdf", [_oficio("IMI-PS-2026-00654-M", "2 de enero de 2026",
                                                          tipo="Memorando")])
    idx = tmp_path / "i.docx"
    celda = ("Cita indirecta: citada en el informe del administrador (Memorando IMI-PS-2026-00654-M, "
             "archivo informe administrador.pdf)")
    _docx(idx, [["33", "Resolución Nro. PCI-DGVI-2025-035", "14/11/2025", celda, "Cita indirecta"],
                ["34", "Memorando IMI-PS-2026-00654-M", "02/01/2026", "informe administrador.pdf",
                 "Digital"]])
    r = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    assert r["33"].estado == CITA_INDIRECTA and r["33"].destino is None, r["33"].observacion
    assert "informe del administrador" in r["33"].observacion
    assert r["34"].destino and r["34"].destino.exists()
    # si después la consigue y la deja en las carpetas, se entrega
    _expediente(o / "res.pdf", [["PREFECTURA", "RESOLUCIÓN Nro. PCI-DGVI-2025-035",
                                 "Ibarra, 14 de noviembre de 2025", "RESUELVE:", "Artículo 1.- Algo."]])
    r = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E2")["resultados"]}
    assert r["33"].destino and r["33"].destino.exists(), (r["33"].estado, r["33"].observacion)


def test_no_esta_pero_otro_lo_cita_es_cita_indirecta(tmp_path):
    """REGLA DE DAVID (2026-12-14, 029-GPI-PS-2023 fila 42): el Oficio IMI-OP-2026-00086-O no
    está, pero la respuesta del GPI dice «En atención al Oficio Nro. IMI-OP-2026-00086-O…»:
    cita indirecta, no «No encontrado»."""
    from salida.entrega import CITA_INDIRECTA, crearEntrega
    o = tmp_path / "o"
    _expediente(o / "mail_gpi.pdf", [_oficio("GPI-NA-DGVI-2026-0101-O", "5 de mayo de 2026",
                                             cuerpo="En atención al Oficio Nro. IMI-OP-2026-00086-O, "
                                                    "de fecha 29 de abril de 2026, remito lo pedido.")])
    idx = tmp_path / "i.docx"
    _docx(idx, [["42", "Oficio Nro. IMI-OP-2026-00086-O (pidió documentación al GPI)", "29/04/2026",
                 "No ubicado en las carpetas revisadas", ""],
                ["43", "Oficio Nro. GPI-NA-DGVI-2026-0101-O", "05/05/2026", "mail_gpi.pdf", "Digital"],
                ["44", "Oficio Nro. IMI-OP-2026-00999-O", "29/04/2026",
                 "No ubicado en las carpetas revisadas", ""]])
    r = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    x = r["42"]
    assert x.estado == CITA_INDIRECTA, (x.estado, x.observacion)
    assert "mail_gpi.pdf" in x.observacion and x.destino == r["43"].destino
    assert r["44"].estado == "No encontrado"


def test_nombre_del_archivo_con_el_numero(tmp_path):
    """029 filas 9 y 11: «2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf» (una letra cambiada)
    se entrega aunque el OCR no lea el número; e «Informe IMI-PS-…-M» que en el papel es un
    MEMORANDO con ese número en el título es el documento."""
    from salida import extraer_documento as ed
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    _expediente(o / "2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf",
                [["texto borroso sin numero legible", "Ibarra", "Atentamente"]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["9", "Memorando GPI-NA-DGVI-2022-736-M", "02/11/2022",
                 "No ubicado en las carpetas revisadas", ""]])
    x = crearEntrega(idx, [o], tmp_path / "E")["resultados"][0]
    assert x.destino and x.destino.exists() and "revisar" in x.estado.lower(), (x.estado, x.observacion)
    b = ed.preparar("Informe Nro. IMI-PS-2023-00654-M", None)
    hoja = "\n".join(_oficio("IMI-PS-2023-00654-M", "19 de abril de 2023", tipo="MEMORANDO"))
    assert ed.verificar(b, [hoja])[0] is True


def test_nombre_del_archivo_dice_que_documento_es():
    """Archivos nombrados por David (029, 2026-12-14): el nombre manda cuando el OCR no deja
    confirmar el contenido."""
    from salida import extraer_documento as ed
    def si(doc, nombre):
        return ed.nombreTieneNumero(ed.preparar(doc, None), nombre)
    assert si("Comprobante de egreso CE 2023/1755 (USD 51.562,00)",
              "22-23_CE_2023-1755_y_Pedido_de_pago_001-PCIS-2023")
    assert si("Certificación presupuestaria Nro. 000301", "14_Certificacion_presupuestaria_000301")
    assert si("Resolución Nro. GAD-MI-071-2023-SG", "18_Resolucion_GAD-MI-071-2023-SG")
    assert not si("Certificación presupuestaria Nro. 000301", "14_Memorando_000301")
    assert not si("Comprobante de egreso CE 2023/1755", "Informe 2023-1755")
    b = ed.preparar("Memorando GPI-NA-DGVI-2022-736-M", None)
    hoja = "\n".join(_oficio("GPI-NA-DGV1I-2022-736-M", "2 de noviembre de 2022", tipo="Memorando"))
    assert ed.verificar(b, [hoja])[0] is True      # OCR «DGV1I» en su título


def test_reporte_bce_sin_fecha_por_monto_del_convenio(tmp_path):
    """«Reporte BCE» sin número ni fecha en el índice: la hoja del reporte del banco que trae un
    monto del índice (caso David 2026-12-16, «movientos BCE pg36.pdf»)."""
    from salida.entrega import EXTRAIDO_REVISAR

    def mov(fila):
        return ["Direccion de Servicios Bancarios: Lotes por Institucion",
                "BANCO CENTRAL DEL ECUADOR Fecha: 17-8-2023", "Movimientos MUN. IBARRA",
                "Fecha Oficina Tipo Comprobante Referencia Concepto Valor DB Saldo",
                "2023-08-16 QUITO N/DEBITO 60487 Contratos Servicios Bancarios 3,610.02",
                fila, "Texto de la tabla de movimientos con varias palabras."]
    # hoja 1: el comprobante de egreso del Municipio («BCE MUN. IBARRA», con el monto y el
    # convenio) NO es el reporte del banco (David 2026-12-16)
    comprobante = ["GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA", "C EGRESO/2023/1755   Comprobante: CE",
                   "BCE MUN. IBARRA Cta 47220004   Fecha: 14/08/2023",
                   "Proveedor: GOBIERNO PROVINCIAL DE IMBABURA",
                   "Cuenta Bancaria: BANCO CENTRAL DEL ECUADOR | CC | 47210003",
                   "Detalle: TRANSFERENCIA SEGUN CONVENIO NO. 19-GPI-PS-2023 USD 51,562.00"]
    hojas = [comprobante]
    hojas += [mov(f"2023-08-1{i} QUITO N/CREDITO 87417{i} Transferencias 786.0{i}") for i in range(4)]
    # el OCR de la tabla mezcla las columnas y el monto resaltado sale mal: queda «Ref.: 2023/1755»
    hojas.append(mov("2023-08-16 QUITO N/DEBITO 875242 Transferencias SPL 5l,56Z.OO "
                     "47210003 GOBIERNO Ref.: 2023/1755 CONVENIO 19-"))
    pdf = tmp_path / "o" / "05_FINANCIERO" / "movientos BCE pg36.pdf"
    _expediente(pdf, hojas)
    idx = tmp_path / "i.docx"
    _docx(idx, [["15", "Certificación presupuestaria Nro. 000301 (USD 51.562,00)", "", "otro.pdf", ""],
                ["29", "Reporte BCE", "", pdf.name, ""]])
    r = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E")["resultados"]
    x = next(y for y in r if y.entrada.numero == "29")
    assert x.estado == EXTRAIDO_REVISAR, (x.estado, x.observacion)
    assert "egreso 2023/1755" in x.observacion and "hoja 6 de 6" in x.observacion, x.observacion
    with fitz.open(x.destino) as d:
        assert d.page_count == 1 and "Movimientos" in d[0].get_text()
    # una fila que no es del banco y no tiene fecha no se busca así (los estudios seguían por cita
    # indirecta y salieron «No es el documento», David 2026-12-16)
    est = tmp_path / "o" / "estudios.pdf"
    _expediente(est, [["ESTUDIOS DEFINITIVOS", "Presupuesto referencial USD 499.440,98",
                       "Texto del estudio con varias palabras."]] * 2 + [["OTRA COSA"]] * 30)
    _docx(idx, [["30", "Estudios definitivos (USD 499.440,98)", "", "No ubicado", ""]])
    r = crearEntrega(idx, [tmp_path / "o"], tmp_path / "E2")["resultados"]
    assert "dato del convenio" not in r[0].observacion, r[0].observacion


def test_monto_del_bce_con_ocr_malo():
    """Texto real de la última hoja de «movientos BCE pg36.pdf» (David 2026-12-16): el monto sale
    «51,562.0_Q,» y no trae «Ref.: 2023/1755» ni el convenio. La hoja 1 es el comprobante."""
    from salida import extraer_documento as ed
    banco = ("Direcc1·0\n·\nd S\nB\nn e ervicios ancanos: otes por\n"
             "BANCO CENTRAL DEL ECUADOR Fecha: 17-8-2023\nHora: 16:48:19\n"
             "Movimientos MUN. IBARRA usuario: X 41220004\n!comprobante Referencia V r\n"
             "Transferencias 1i--- 1 Ref.: 2023/1740 n 2023-08-16 N/DEBITO 875241\n"
             "I PROVINCIAL DE SEUNDA ETAPA 14:51:23.0 N/DEBITO _ 875242 875242 SPL "
             "51,562.0_Q, ---\" 6,685,548.75 IMBABURA SALINAS")
    otra = banco.replace("51,562.0_Q,", "1,743.66")
    comprobante = ("0000001\nGOBIERNO AUTONOMO SAN MIGUEL DE IBARRA\nC EGRES0/2023/1755\n"
                   "Compro ante: CE\nBCE MUN. IBARRA Cta 47220004\nFecha: 14/08/2023\n"
                   "CONVENIO NO. 19-GPI-PS-2023 Monto 51,562.00")
    datos = ed.datosDelConvenio(["Certificación Nro. 000301 (USD 51.562,00)"], "19-GPI-PS-2023")
    pal = ed.palabrasCita("Reporte BCE", ["19-GPI-PS-2023"])
    assert [i for i, _ in ed.hojasPorDatos(pal, datos, [comprobante, otra, banco])] == [2]
    # la hoja del banco empieza su propio documento (no se «amplía» hacia un acta anterior) y su
    # columna «Comprobante» no la vuelve comprobante
    assert ed.pareceInicio(banco) and not ed._esComprobante(banco) and ed._esComprobante(comprobante)
    assert ed.tieneMontoOcr("_51_562_00_", ed.textoNorm("SPL 51,562.0_Q, ---"))
    assert not ed.tieneMontoOcr("_51_562_00_", ed.textoNorm("SPL 151,562.00"))
    assert not ed.tieneMontoOcr("_51_562_00_", ed.textoNorm("SPL 51,562.08"))


def test_informe_incompleto_usa_copia_completa_y_resolucion_citada(tmp_path):
    """Caso David 2026-12-17 (029): «informe administrador del contrato.pdf» tenía 1 de 10 hojas;
    la copia completa estaba en otro archivo. La Resolución 054 era un campo de ese informe
    («LEVANTAMIENTO DE SUSPENSIÓN:» / «Resolución Nro. …»): cita indirecta, no el documento."""
    from salida.entrega import CITA_INDIRECTA, crearEntrega
    o = tmp_path / "o"
    h1 = ["Informe N° PCI-DGVI-SEI-2025-043-INF-PL06", "Ibarra, 22 de abril de 2026",
          "INFORME DE ADMINISTRACIÓN", "CONTRATO NRO. 043-GADPI-PS-2025", "1. GENERALIDADES",
          "SUSPENSIÓN DE OBRA:", "Resolución Nro. PCI-DGVI-2025-035", "OBJETO:", "Adoquinado vía."]
    h2 = ["LEVANTAMIENTO DE SUSPENSIÓN:", "Resolución Nro. PCI-DGVI-2025-054",
          "FECHA DE SUSCRIPCIÓN LEVANTAMIENTO:", "18 de noviembre de 2025",
          "2. ANÁLISIS DE PLAZOS:", "FECHA DE SUSCRIPCIÓN DEL CONTRATO:", "23 de abril de 2025"]
    resto = [[f"{k}. SECCIÓN DEL INFORME", "Texto del informe con datos y valores de la obra.",
              "Planilla 04 33.019,31 16.509,66"] for k in range(3, 11)]
    _expediente(o / "informe administrador del contrato.pdf", [h1])
    _expediente(o / "INFORME DE ADMINISTRACION Liquidacion.pdf", [h1, h2] + resto)
    idx = tmp_path / "i.docx"
    _docx(idx, [["35", "Informe Nro. PCI-DGVI-SEI-2025-043-INF-PL06", "22/04/2026",
                 "informe administrador del contrato.pdf", "Digital"],
                ["36", "Resolución Nro. PCI-DGVI-2025-054", "18/11/2025",
                 "informe administrador del contrato.pdf, pp. 2-4", "Digital"]])
    r = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    assert r["35"].destino and fitz.open(r["35"].destino).page_count == 10, r["35"].observacion
    assert r["36"].estado == CITA_INDIRECTA, (r["36"].estado, r["36"].observacion)
