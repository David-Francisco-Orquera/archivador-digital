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


def test_trabajo_anterior_y_rehacer(tmp_path, monkeypatch):
    """Lo hecho con una versión vieja (guardado dentro de su carpeta) pasa a Documentos, y un convenio
    ya generado se vuelve a generar con esta versión guardando el de antes."""
    import conv.rutas
    from conv import VERSION, servidor
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("GENERADOR_CONVENIOS_DATOS", str(tmp_path / "Documentos" / "Generador de convenios"))
    viejo = tmp_path / "Descargas" / "GeneradorConvenios"
    (viejo / "datos" / "lote").mkdir(parents=True)
    (viejo / "datos" / "borradores").mkdir()
    (viejo / "convenios_generados").mkdir()
    crear_dtc(viejo / "datos" / "lote" / "Calle Ficticia DTC.docx")
    (viejo / "datos" / "registro_revisiones.csv").write_text(
        "fecha;dtc;convenio;numero;revisado_por;cambios_hechos;observaciones_aceptadas\n"
        "2026-11-17 10:00;Calle Ficticia DTC.docx;viejo.docx;1-DPCYG-2026;Ana;;\n", encoding="utf-8-sig")
    (viejo / "convenios_generados" / "viejo.docx").write_bytes(b"x")
    base_real = conv.rutas.carpeta_base
    monkeypatch.setattr(conv.rutas, "carpeta_base", lambda: tmp_path / "Descargas" / "GeneradorConvenios 1.4")
    traidos = conv.rutas.traer_trabajo_anterior()
    assert len(traidos) == 1 and conv.rutas.traer_trabajo_anterior() == []  # una sola vez
    datos = conv.rutas.carpeta_datos()
    assert (datos / "lote" / "Calle Ficticia DTC.docx").exists()
    assert (conv.rutas.carpeta_salida() / "viejo.docx").exists()
    assert "Ana" in (datos / "registro_revisiones.csv").read_text(encoding="utf-8-sig")
    monkeypatch.setattr(conv.rutas, "carpeta_base", base_real)

    monkeypatch.setattr(servidor, "carpeta_datos", conv.rutas.carpeta_datos)
    monkeypatch.setattr(servidor, "carpeta_salida", conv.rutas.carpeta_salida)
    monkeypatch.setattr(servidor, "paginas_impares", lambda *a: {"paginas": 11, "impar": True, "ajuste": ""})
    srv = servidor.iniciar()
    srv.server_close()
    d = servidor.abrir("Calle Ficticia DTC.docx")["datos"]
    d["numero"] = "7"
    rojas = [o["mensaje"] for o in d["observaciones"] if o["nivel"] == "rojo"]
    r = servidor.generar_convenio(d, "Ana", rojas)
    item = servidor.lista_lote()["dtcs"][0]
    assert item["estado"] == "generado" and item["al_dia"] and item["version"] == VERSION
    b = servidor._borrador("Calle Ficticia DTC.docx")  # como si lo hubiera hecho la versión anterior
    bd = json.loads(b.read_text(encoding="utf-8"))
    bd["_version"] = "1.3"
    b.write_text(json.dumps(bd), encoding="utf-8")
    assert not servidor.lista_lote()["dtcs"][0]["al_dia"]
    t = servidor.rehacer_todos()
    assert t["hechos"] == [r["nombre"]] and not t["problemas"] and t["lote"]["dtcs"][0]["al_dia"]
    anteriores = list((Path(r["carpeta"]) / "versiones anteriores").glob("*.docx"))
    # el Word viejo de este DTC (otro nombre) y el de antes de rehacer quedan guardados
    assert len(anteriores) == 2 and Path(r["ruta"]).exists()
    d = servidor.abrir("Calle Ficticia DTC.docx")["datos"]  # otro número: un solo Word del DTC
    d["numero"] = "8"
    r2 = servidor.generar_convenio(d, "Ana", rojas)
    assert r2["nombre"] != r["nombre"] and not Path(r["ruta"]).exists()
    assert [f.name for f in Path(r["carpeta"]).glob("*.docx")] == [r2["nombre"]]
    import os
    import shutil
    copia = Path(r["carpeta"]) / "copia vieja del mismo convenio.docx"  # repetido copiado a mano
    shutil.copy2(r2["ruta"], copia)
    os.utime(copia, (1, 1))
    w = servidor.words_en_carpeta()
    assert w["repetidos"] == [copia.name] and w["total"] == 1 and not copia.exists()


def test_ordenar_word_ya_hecho(tmp_path):
    """Un convenio de una versión anterior, con saltos de página puestos por Word, queda ordenado sin
    cambiar el texto."""
    from docx.oxml.ns import qn
    from conv.generador import ordenar_convenio
    dtc = crear_dtc(tmp_path / "dtc.docx")
    viejo = docx.Document(str(generar(preparar(dtc), dict(POR_DEFECTO), dtc, tmp_path / "viejo.docx")))
    ps = viejo.paragraphs
    fin = next(p for p in ps if p.text.startswith("Para constancia"))
    fin.paragraph_format.page_break_before = False
    next(p for p in ps if p.text.startswith("CLÁUSULA DÉCIMA SEGUNDA")).paragraph_format.page_break_before = True
    from docx.enum.text import WD_BREAK
    fin.insert_paragraph_before().add_run().add_break(WD_BREAK.PAGE)
    viejo.save(str(tmp_path / "viejo.docx"))
    nuevo = docx.Document(str(ordenar_convenio(tmp_path / "viejo.docx", tmp_path / "nuevo.docx")))
    textos = lambda d: [p.text for p in d.paragraphs if p.text.strip()]  # noqa: E731
    assert textos(nuevo) == textos(viejo)
    ps = nuevo.paragraphs
    saltos = [i for i, p in enumerate(ps) if p.paragraph_format.page_break_before]
    assert len(saltos) == 1 and ps[saltos[0] - 1].text.startswith("Para constancia")
    assert not [b for b in nuevo.element.body.iter(qn("w:br")) if b.get(qn("w:type")) == "page"]
    with pytest.raises(ValueError):
        ordenar_convenio(dtc, tmp_path / "x.docx")


def test_trae_datos_del_word_anterior(tmp_path, monkeypatch):
    import conv.rutas
    from conv import servidor
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("GENERADOR_CONVENIOS_DATOS", str(tmp_path / "Doc"))
    monkeypatch.setattr(servidor, "carpeta_datos", conv.rutas.carpeta_datos)
    monkeypatch.setattr(servidor, "carpeta_salida", conv.rutas.carpeta_salida)
    monkeypatch.setattr(servidor, "paginas_impares", lambda *a: {"paginas": 11, "impar": True, "ajuste": ""})
    (conv.rutas.carpeta_datos() / "lote").mkdir(parents=True, exist_ok=True)
    dtc = crear_dtc(conv.rutas.carpeta_datos() / "lote" / "Calle Ficticia DTC.docx")
    d = preparar(dtc)
    d.update(numero="057", fecha="2026-11-23", barrios="San Pedro", memorando_viabilidad="IMI-OP-2026-1-M")
    d["representante"].update(nombre="PEREZ ANA", tratamiento="señora", cedula="1710034065",
                              telefono="0991111111", correo="ana@ejemplo.com")
    generar(d, dict(POR_DEFECTO), dtc, conv.rutas.carpeta_salida() / "CONVENIO 057 hecho antes.docx")
    srv = servidor.iniciar()
    srv.server_close()
    r = servidor.abrir("Calle Ficticia DTC.docx")["datos"]
    assert r["_importado_de"] == "CONVENIO 057 hecho antes.docx"
    assert (r["numero"], r["fecha"], r["barrios"], r["memorando_viabilidad"]) == \
        ("057", "2026-11-23", "SAN PEDRO", "IMI-OP-2026-1-M")
    rep = r["representante"]
    assert (rep["nombre"], rep["tratamiento"], rep["cedula"], rep["telefono"], rep["correo"]) == \
        ("PEREZ ANA", "señora", "1710034065", "0991111111", "ana@ejemplo.com")
    assert r["antecedentes"] == [a for a in d["antecedentes"] if a.strip()]
    nueva = servidor.abrir("Calle Ficticia DTC.docx", rehacer=True)["datos"]  # empezar de cero
    assert not nueva["numero"] and "_importado_de" not in nueva


class _PaginasFalsas:
    """Imita a Word: 12 hojas; juntar los renglones vacíos a 9 pt o menos deja 11 hojas bien llenas;
    pasar la cláusula décima segunda a hoja nueva da 13 pero deja una hoja casi vacía."""

    def __init__(self, juntar_sirve=True):
        self.esp, self.saltos, self.juntar_sirve, self.blanco = None, set(), juntar_sirve, False

    def total(self):
        if self.blanco:
            return 13
        if self.juntar_sirve and self.esp is not None and self.esp <= 9:
            return 11
        return 12 + len(self.saltos)

    def llenado(self, n):
        if self.saltos:
            return [0.9] * (n - 3) + [0.05, 0.3]
        return [0.9] * (n - 2) + [0.7]

    def espacio(self, puntos):
        self.esp = puntos

    def salto(self, texto, poner):
        (self.saltos.add if poner else self.saltos.discard)(texto)
        return True

    def hoja_en_blanco(self):
        self.blanco = True
        return True


def test_paginas_impares_prefiere_hojas_llenas():
    from conv import word
    pg = _PaginasFalsas()
    n, ajuste = word.impar(pg)
    assert n == 11 and pg.esp == 9 and not pg.saltos and "juntó" in ajuste
    pg = _PaginasFalsas(juntar_sirve=False)  # solo queda el salto (aunque deje una hoja floja)
    n, ajuste = word.impar(pg)
    assert n == 13 and pg.esp is None and pg.saltos == {"CLÁUSULA DÉCIMA SEGUNDA"} and not pg.blanco


def test_cierre_del_convenio_sin_hojas_sueltas(tmp_path):
    dtc = crear_dtc(tmp_path / "dtc.docx")
    d = preparar(dtc)
    salida = generar(d, dict(POR_DEFECTO), dtc, tmp_path / "conv.docx")
    doc = docx.Document(str(salida))
    ps = doc.paragraphs
    t = [p.text.strip() for p in ps]
    i_rep = t.index("REPRESENTANTE DE LA VIA")
    i_fin = next(i for i, x in enumerate(t) if x.startswith("Para constancia"))
    assert not ps[i_fin].paragraph_format.page_break_before  # va con la cláusula décima segunda
    assert ps[i_fin + 1].paragraph_format.page_break_before  # la última hoja: solo las firmas
    assert not t[i_fin - 1] and t[i_fin - 2]  # un solo renglón vacío antes del párrafo
    assert all(ps[i].paragraph_format.keep_with_next for i in range(i_rep, i_fin))
    assert not ps[i_fin].paragraph_format.keep_with_next
    saltos = [i for i, p in enumerate(ps) if p.paragraph_format.page_break_before]
    assert saltos == [i_fin + 1]
    assert doc.styles["Normal"].paragraph_format.widow_control


def test_formato_tablas_y_numero_de_pagina(tmp_path):
    dtc = crear_dtc(tmp_path / "dtc.docx")
    d = preparar(dtc)
    salida = generar(d, dict(POR_DEFECTO), dtc, tmp_path / "conv.docx")
    doc = docx.Document(str(salida))
    from docx.oxml.ns import qn
    instr = " ".join(x.text for x in doc.sections[0].footer._element.iter(qn("w:instrText")))
    assert "PAGE" in instr and "NUMPAGES" in instr
    for t in doc.tables:
        assert all(tr.find(qn("w:trPr")) is not None and tr.find(qn("w:trPr")).find(qn("w:cantSplit")) is not None
                   for tr in t._tbl.findall(qn("w:tr")))


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-q"]))
