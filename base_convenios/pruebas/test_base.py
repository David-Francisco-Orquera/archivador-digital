"""Pruebas con convenios ficticios (sin datos reales de personas)."""
from __future__ import annotations

import openpyxl
import pytest

from bc import campos, excel, lectura
from bc.procesar import procesar
from bc.ventana import convenio_de_prueba, _pdf_escaneado_de_prueba

GAD = ("CONVENIO DE COGESTIÓN ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA Y ")
COMP = ("En la ciudad de Ibarra, a los {dia} días del mes de {mes} del {anio}, comparecen ... por una parte, el GOBIERNO "
        "AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA, representado legalmente por el Alcalde; y, por "
        "otra parte, {quien} en su calidad de representante de la {calle} de la Parroquia {parr} del Cantón Ibarra.")


def _ex(inicio, final=None, nombre=""):
    return campos.extraer(inicio, final if final is not None else inicio, nombre)


def test_formato_del_generador():
    t = ("CONVENIO NRO. 036-DPCYG-2026\n" + GAD + "LOS MORADORES DE LA CALLE PURUHANTA, DESDE PIMAN HASTA INTERSECCION "
         "LAGUNA LOS CISNES Y CALLE LAGUNA LOS CISNES DESDE PURUHANTA HASTA LAGUNA MARFIL, PERTENECIENTES A LOS BARRIOS "
         "CUATRO ESQUINAS, SANTA ROSA, EL PANECILLO Y FLOR DEL VALLE DE LA PARROQUIA LA DOLOROSA DE PRIORATO DEL CANTÓN "
         "IBARRA\nCOMPARECIENTES:\n" + COMP.format(dia="05", mes="noviembre", anio="dos mil veintiséis",
                                                  quien="el señor JOSÉ PRUEBA UNO", calle="Calle Puruhanta",
                                                  parr="la Dolorosa del Priorato")
         + "\n\n\nSEÑOR JOSÉ  PRUEBA UNO\n REPRESENTANTE DE LA CALLE \nC.C. 1710034065\n")
    r = _ex(t)
    v = r.valores
    assert v["numero"] == "036-DPCYG-2026"
    assert v["fecha"] == "2026-11-05"
    assert v["parroquia"] == "LA DOLOROSA DEL PRIORATO"
    assert r.barrios_lista == ["CUATRO ESQUINAS", "SANTA ROSA", "EL PANECILLO", "FLOR DEL VALLE"]
    assert v["calles"] == "CALLE PURUHANTA; CALLE LAGUNA LOS CISNES"
    assert v["persona"] == "JOSÉ PRUEBA UNO" and v["cedula"] == "1710034065"
    assert not r.revisar


def test_otro_formato_barrio_con_coma_y_senora():
    t = ("CONVENIO DE COGESTIÓN Nº 012 - DPCYG - 2024\n" + GAD + "LOS MORADORES DEL PASAJE LOS ÁLAMOS, BARRIO SANTA "
         "LUCÍA, PARROQUIA DE CARANQUI, CANTÓN IBARRA\nCOMPARECIENTES\nEn la ciudad de Ibarra, a los veinte y un días "
         "del mes de marzo de dos mil veinticuatro, ... y, por otra parte, la señora Ana María Prueba Dos, portadora de "
         "la cédula de ciudadanía Nro. 171003406-5, en su calidad de representante del Pasaje Los Álamos ...")
    r = _ex(t, "")
    v = r.valores
    assert v["numero"] == "012-DPCYG-2024"
    assert v["fecha"] == "2024-03-21"
    assert v["calles"] == "PASAJE LOS ÁLAMOS"
    assert v["barrios"] == "SANTA LUCÍA"
    assert v["parroquia"] == "CARANQUI"
    assert v["persona"] == "ANA MARÍA PRUEBA DOS" and v["cedula"] == "1710034065"
    assert "persona" in r.revisar  # no se encontró la hoja de firmas


def test_lo_que_falta_se_marca_y_no_se_inventa():
    t = GAD + "LOS MORADORES DE LA CALLE SIN BARRIO DE LA PARROQUIA SAN JUAN DEL CANTÓN IBARRA"
    r = _ex(t, "", "documento.docx")
    assert r.valores["numero"] == "" and "numero" in r.revisar
    assert r.valores["barrios"] == "" and "barrios" in r.revisar
    assert "parroquia" in r.revisar  # SAN JUAN no es parroquia de Ibarra
    assert r.valores["persona"] == "" and "persona" in r.revisar


def test_numero_del_nombre_del_archivo():
    r = _ex(GAD + "LOS MORADORES DE LA CALLE X DE LA PARROQUIA LITA DEL CANTÓN IBARRA", "", "CONVENIO 077-DPCYG-2025 X.pdf")
    assert r.valores["numero"] == "077-DPCYG-2025" and "nombre del archivo" in r.revisar["numero"]


def test_firma_distinta_a_comparecencia_y_dos_firmantes():
    ini = ("CONVENIO NRO. 001-DPCYG-2026\n" + GAD + "LOS MORADORES DE LA CALLE UNO, PERTENECIENTES AL BARRIO DOS DE LA "
           "PARROQUIA SALINAS DEL CANTÓN IBARRA\n" + COMP.format(dia="1", mes="enero", anio="2026",
                                                                quien="el señor PEDRO OTRO NOMBRE", calle="Calle Uno",
                                                                parr="Salinas"))
    fin = ("ING. ALCALDE\nALCALDE DEL GAD MUNICIPAL\n\nSR. LUIS PRUEBA TRES\nREPRESENTANTE DE LA CALLE\nC.C. 1710034065\n\n"
           "SRA. ROSA PRUEBA CUATRO\nREPRESENTANTE DE LOS MORADORES\nC.I. 1710034065\n")
    r = _ex(ini, fin)
    assert r.valores["persona"] == "LUIS PRUEBA TRES; ROSA PRUEBA CUATRO"
    assert "PEDRO OTRO NOMBRE" in r.revisar["persona"]


def test_word_con_firmas_en_tabla(tmp_path):
    f = procesar(convenio_de_prueba(tmp_path))
    v = f["valores"]
    assert (v["numero"], v["parroquia"], v["barrios"], v["calles"], v["persona"], v["cedula"]) == (
        "999-DPCYG-2026", "SAN FRANCISCO", "EL PRUEBA", "CALLE FICTICIA", "PEDRO PRUEBA FICTICIO", "1710034065")
    assert v["fecha"] == "2026-11-05" and not f["revisar"]
    assert v["beneficiarios"] == "2" and f["claves"] == ["100101010010010000", "100101010010020000"]


@pytest.mark.skipif(not lectura.localizar_tesseract(), reason="sin Tesseract")
def test_pdf_escaneado(tmp_path):
    f = procesar(_pdf_escaneado_de_prueba(tmp_path))
    v = f["valores"]
    assert v["numero"] == "998-DPCYG-2026" and v["parroquia"] == "CARANQUI" and v["persona"] == "ANA PRUEBA LOPEZ"
    assert f["tipo"].startswith("PDF escaneado") and any("OCR" in n for n in f["notas"])


def test_archivo_que_no_abre(tmp_path):
    malo = tmp_path / "roto.pdf"
    malo.write_bytes(b"no es un pdf")
    f = procesar(malo)
    assert f["notas"] and set(campos.OBLIGATORIOS) <= set(f["revisar"])


def test_excel_une_repetidos_y_por_barrio(tmp_path):
    a = procesar(convenio_de_prueba(tmp_path))
    b = {**a, "archivo": str(tmp_path / "mismo.pdf"), "tipo": "PDF", "valores": {**a["valores"], "cedula": ""}}
    c = {"archivo": str(tmp_path / "otro.docx"), "tipo": "Word", "notas": [], "barrios_lista": ["UNO", "DOS"],
         "valores": {**a["valores"], "numero": "5-DPCYG-2026", "barrios": "UNO Y DOS", "persona": ""},
         "revisar": {"persona": "no se encontró"}}
    r = excel.guardar([a, b, c], tmp_path / "base.xlsx")
    assert r == {"convenios": 2, "archivos": 3, "por_revisar": 1, "repetidos": 1}
    wb = openpyxl.load_workbook(tmp_path / "base.xlsx")
    ws = wb["Convenios"]
    filas = list(ws.iter_rows(min_row=2, values_only=True))
    assert len(filas) == 2
    unida = [f for f in filas if f[1] == "999-DPCYG-2026"][0]
    assert unida[8] == "1710034065" and unida[9] == 2 and "mismo.pdf" in unida[10]
    falta = [f for f in filas if f[1] == "5-DPCYG-2026"][0]
    fila_falta = [i for i, f in enumerate(filas, start=2) if f[1] == "5-DPCYG-2026"][0]
    assert ws.cell(row=fila_falta, column=8).fill.fgColor.rgb.endswith("FFF2CC") and "Persona" in falta[11]
    barrios = [x[1] for x in wb["Por barrio"].iter_rows(min_row=2, values_only=True)]
    assert sorted(barrios) == ["DOS", "EL PRUEBA", "UNO"]


def test_nombres_de_calles():
    assert campos.nombres_calles("CALLE CARRERA SIN NOMBRE (ENTRADA PIEDRA CHAPETONA TRAMO 1) DESDE CALLE AV 17 DE "
                                 "JULIO HASTA FIN DE TRAMO") == "CALLE CARRERA SIN NOMBRE (ENTRADA PIEDRA CHAPETONA TRAMO 1)"
    assert campos.nombres_calles("PASAJE A ENTRE CALLE B Y CALLE C Y AVENIDA D") == "PASAJE A; AVENIDA D"
