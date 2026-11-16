"""Pruebas con un DTC ficticio (sin datos reales de personas)."""
from __future__ import annotations

import json
import sys
import urllib.request
from datetime import date, timedelta
from pathlib import Path
from threading import Thread

import docx
import pytest

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))

from conv import licencia  # noqa: E402
from conv.configuracion import POR_DEFECTO  # noqa: E402
from conv.generador import generar, titulo  # noqa: E402
from conv.letras import a_decimal, dolares_en_letras, fecha_comparecencia, formato_numero  # noqa: E402
from conv.matriz import candidatos  # noqa: E402
from conv.preparar import preparar, revisar_todo  # noqa: E402
from conv.validar import cedula_valida  # noqa: E402

# cédula ficticia con dígito verificador correcto
CED = "1710034065"


def _tabla(doc, filas):
    t = doc.add_table(rows=0, cols=max(len(f) for f in filas))
    for f in filas:
        c = t.add_row().cells
        for j, v in enumerate(f):
            c[j].text = v
    return t


def crear_dtc(ruta: Path, monto_ben="1.200,00", subtotal_ben="1.200,00") -> Path:
    d = docx.Document()
    d.add_paragraph("DOCUMENTO TÉCNICO PARA ELABORACIÓN DE CONVENIOS (DTC)")
    d.add_paragraph("PROYECTO: ADOQUINADO DE LA CALLE FICTICIA DESDE LA CALLE UNO HASTA LA CALLE DOS, "
                    "PARROQUIA SAN FRANCISCO.")
    d.add_paragraph("ANTECEDENTES")
    d.add_paragraph("En atención al oficio de prueba, el barrio solicita el adoquinado de la calle.")
    d.add_paragraph("Que, mediante memorando de prueba, se remiten los anchos de los predios.")
    _tabla(d, [["INFORMACIÓN CATASTRAL FRENTISTAS"], ["Nº FRENTISTAS = 2"],
               ["CLAVE CATASTRAL", "CEDULA", "APELLIDOS", "NOMBRES", "CALLE PRINCIPAL", "PLACA DOM.", "FRENTE",
                "AREA", "BORDILLOS", "ADOQUINES"],
               ["10010421003057000000000", CED, "PEREZ PRUEBA", "JUAN", "FICTICIA", "S/N", "10,00", "40,00", "10",
                "960"],
               ["10010421003058000000000", CED, "LOPEZ PRUEBA", "ANA", "FICTICIA", "S/N", "5,50", "22,00", "6",
                "528"]])
    _tabla(d, [["TOTAL ADOQUINES", "U", "1.488"], ["TOTAL BORDILLOS", "M", "16"]])
    d.add_paragraph("Que, mediante la elaboración del presente convenio para realizar el adoquinado de la vía es "
                    "compromiso de los frentistas poner como contraparte los adoquines y bordillos.")
    d.add_paragraph("OBJETO")
    d.add_paragraph("Realizar un convenio de cooperación entre el GAD Municipal de San Miguel de Ibarra y los "
                    "frentistas de la calle Ficticia, a fin de ejecutar el adoquinado de la vía.")
    d.add_paragraph("COMPROMISO DE LAS PARTES")
    d.add_paragraph("GAD DE SAN MIGUEL DE IBARRA")
    d.add_paragraph("Calle Ficticia")
    d.add_paragraph("El GAD de San Miguel de Ibarra se compromete a realizar por administración directa los "
                    "trabajos que ascienden a MIL QUINIENTOS CON 00/100 DÓLARES DE LOS ESTADOS UNIDOS DE "
                    "AMÉRICA (USD 1.500,00) sin IVA, en la ejecución de rubros de acuerdo al siguiente detalle:")
    _tabla(d, [["PRESUPUESTO", "", "", "", "", ""], ["Ítem", "Descripción", "Unidad", "Cantidad", "P.Unitario", "P.Total"],
               ["1", "PRESUPUESTO DE LA CALLE FICTICIA", "", "", "", ""],
               ["1,1", "Replanteo", "km", "1,000", "1.000,00", "1.000,00"],
               ["1,2", "Excavación", "m3", "100,00", "5,00", "500,00"],
               ["SUBTOTAL", "", "", "", "", "1.500,00"]])
    d.add_paragraph("La Municipalidad coordinará con EMAPA-I los trabajos.")
    d.add_paragraph("COMPROMISO DE LOS BENEFICIARIOS.")
    d.add_paragraph("Calle Ficticia")
    d.add_paragraph(f"Los beneficiarios de este adoquinado se comprometen con el aporte de MIL DOSCIENTOS CON "
                    f"00/100 DÓLARES DE LOS ESTADOS UNIDOS DE AMÉRICA (USD {monto_ben}) sin IVA para la ejecución "
                    f"de los siguientes rubros de acuerdo al siguiente detalle:")
    _tabla(d, [["PRESUPUESTO", "", "", "", "", ""], ["Ítem", "Descripción", "Unidad", "Cantidad", "P.Unitario", "P.Total"],
               ["1", "PRESUPUESTO DE LA CALLE FICTICIA", "", "", "", ""],
               ["1,3", "Provisión de adoquín", "u", "1.488,00", "0,50", "744,00"],
               ["1,4", "Bordillo", "m", "16,00", "28,50", "456,00"],
               ["SUBTOTAL", "", "", "", "", subtotal_ben]])
    d.add_paragraph("Los frentistas entregarán el material completo.")
    d.add_paragraph("PLAZO")
    d.add_paragraph("El plazo será de 30 días.")
    d.add_paragraph("ADMINISTRADOR DE CONVENIO")
    d.add_paragraph("El administrador será el Director de Obras Públicas.")
    d.add_paragraph("01/10/2026")
    d.save(str(ruta))
    return ruta


def test_letras_y_numeros():
    assert dolares_en_letras(a_decimal("61.388,61")).startswith("SESENTA Y UN MIL TRESCIENTOS OCHENTA Y OCHO CON 61/100")
    assert dolares_en_letras(1000) == "MIL CON 00/100 DÓLARES DE LOS ESTADOS UNIDOS DE AMÉRICA"
    assert a_decimal("1,470.00") == a_decimal("1.470,00") == 1470
    assert a_decimal("0,265") == a_decimal("0.265")
    assert a_decimal("10 790") == 10790
    assert formato_numero(397850.74) == "397.850,74"
    assert fecha_comparecencia(5, 11, 2026) == "a los 05 días del mes de noviembre del dos mil veintiséis"


def test_cedula():
    assert cedula_valida(CED)
    assert not cedula_valida("1710034066")


def test_matriz_prefiere_nombres_propios():
    filas = [{"numero": "1", "parroquia": "SAGRARIO", "calle": "PASAJE SIN NOMBRE 4", "representante": "A"},
             {"numero": "2", "parroquia": "SAGRARIO", "calle": "PASAJE SIN NOMBRE DESDE CALLE IBARRA HASTA TULCAN",
              "representante": "B"}]
    c = candidatos(filas, "PASAJE SIN NOMBRE DESDE CALLE IBARRA HASTA TULCÁN", "SAGRARIO")
    assert c[0]["representante"] == "B"


def test_dtc_a_convenio(tmp_path):
    dtc = crear_dtc(tmp_path / "dtc.docx")
    d = preparar(dtc)
    assert d["via"] == "CALLE FICTICIA DESDE LA CALLE UNO HASTA LA CALLE DOS"
    assert d["parroquia"] == "SAN FRANCISCO"
    assert len(d["frentistas"]["filas"]) == 2
    assert not [o for o in d["observaciones"] if o["campo"].startswith(("gad.", "beneficiarios.", "cantidades"))]
    d.update(numero="099", anio="2026", fecha="2026-11-05", barrios="EL PRUEBA", memorando_viabilidad="IMI-PRUEBA-M")
    d["representante"].update(nombre="PERSONA FICTICIA", cedula=CED, telefono="0990000000", correo="a@b.c")
    assert not [o for o in revisar_todo(d) if o["nivel"] == "rojo"]
    assert "AL BARRIO EL PRUEBA DE LA PARROQUIA SAN FRANCISCO" in titulo(d)
    salida = generar(d, dict(POR_DEFECTO), dtc, tmp_path / "conv.docx")
    texto = "\n".join(p.text for p in docx.Document(str(salida)).paragraphs)
    tablas = " ".join(c.text for t in docx.Document(str(salida)).tables for r in t.rows for c in r.cells)
    assert "CONVENIO NRO. 099-DPCYG-2026" in texto
    assert "a los 05 días del mes de noviembre del dos mil veintiséis" in texto
    assert "mediante convenio" in texto and "administración directa" not in texto
    assert "DOS MIL SETECIENTOS CON 00/100" in texto  # valor total = 1.500 + 1.200
    assert "PERSONA FICTICIA" in texto
    assert "LOPEZ PRUEBA" in tablas and "1.500,00" in tablas


def test_monto_distinto_se_marca(tmp_path):
    d = preparar(crear_dtc(tmp_path / "dtc.docx", monto_ben="2.200,00"))
    assert any(o["campo"] == "beneficiarios.monto" and o["nivel"] == "rojo" for o in d["observaciones"])


def test_periodo_de_uso(tmp_path, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    import conv.rutas
    monkeypatch.setattr(conv.rutas, "carpeta_datos", lambda: tmp_path)
    hoy = date(2026, 11, 16)
    assert licencia.estado(hoy)["activo"]
    assert licencia.estado(hoy + timedelta(days=30))["activo"]
    assert not licencia.estado(hoy + timedelta(days=31))["activo"]
    assert not licencia.desbloquear("incorrecta", hoy + timedelta(days=31))
    # borrar una copia no reinicia el periodo
    (tmp_path / ".cache.bin").unlink()
    assert not licencia.estado(hoy + timedelta(days=32))["activo"]


def test_servidor_responde(tmp_path, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    import conv.rutas
    monkeypatch.setattr(conv.rutas, "carpeta_datos", lambda: tmp_path)
    from conv import servidor
    monkeypatch.setattr(servidor, "carpeta_datos", lambda: (tmp_path / "datos").mkdir(exist_ok=True) or tmp_path / "datos")
    monkeypatch.setattr(servidor, "carpeta_salida", lambda: (tmp_path / "sal").mkdir(exist_ok=True) or tmp_path / "sal")
    srv = servidor.iniciar()
    Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_port}"
    try:
        assert json.load(urllib.request.urlopen(base + "/api/estado"))["activo"]
        dtc = crear_dtc(tmp_path / "Calle Ficticia DTC.docx")
        req = urllib.request.Request(base + "/api/subir?nombre=Calle%20Ficticia%20DTC.docx", data=dtc.read_bytes(),
                                     method="POST")
        assert json.load(urllib.request.urlopen(req))["dtcs"][0]["archivo"] == "Calle Ficticia DTC.docx"
        req = urllib.request.Request(base + "/api/abrir", data=json.dumps({"archivo": "Calle Ficticia DTC.docx"}).encode(),
                                     method="POST", headers={"Content-Type": "application/json"})
        r = json.load(urllib.request.urlopen(req))
        assert "CALLE FICTICIA" in r["textos"]["titulo"] and "dtc-p" in r["dtc_html"]
        assert b"Generador de convenios" in urllib.request.urlopen(base + "/").read()
    finally:
        srv.shutdown()


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-q"]))
