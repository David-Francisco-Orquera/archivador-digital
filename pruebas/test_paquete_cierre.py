"""Pruebas del Paquete para informe de cierre (salida/paquete_cierre.py y gui/paquete.py).

Los PDF de prueba llevan texto digital, asi se prueba sin OCR."""
from __future__ import annotations

import openpyxl
import pymupdf as fitz
import pytest

from salida.paquete_cierre import (COMPLETO, COPIA, RESUMIDO, armarPaquete, esBasura, rangos,
                                   textoMonto, valorMonto)

MEMBRETE = "GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL SAN MIGUEL DE IBARRA"
PIE = "Dirección: calle García Moreno 6-31 y Bolívar Teléfono 062950700 www.ibarra.gob.ec"

CONVENIO = [
    "CONVENIO DE TRANSFERENCIA DE RECURSOS ECONÓMICOS\nCONVENIO Nro. 33-PSM-2020\n"
    "Ibarra, 24 de agosto de 2020\nComparecen el Gobierno Autónomo Descentralizado Municipal "
    "y el GAD Parroquial Rural de Ambuquí, RUC 1060014050001.\nCLÁUSULA CUARTA.- PLAZO: el plazo "
    "es de ocho meses contados a partir de la suscripción del presente convenio.",
    "CLÁUSULA QUINTA.- MONTO: el valor del convenio es de USD 231.000,00 incluido IVA,\n"
    "que se transferirá en un solo desembolso según la certificación presupuestaria Nro. 000531.\n"
    "CLÁUSULA OCTAVA.- ADMINISTRADOR: se designa como administrador del convenio al Director de "
    "Participación Ciudadana.",
]
CERTIFICACION = ("CERTIFICACIÓN PRESUPUESTARIA Nro. 000531\nIbarra, 20 de agosto de 2020\n"
                 "Partida 00.00.F211.312.7306 Transferencias para inversión\n"
                 "Valor certificado: $ 231.000,00 (doscientos treinta y un mil dólares)\n"
                 "Se certifica la disponibilidad de fondos para el convenio con el GAD Parroquial.")
PLANILLA = [f"PLANILLA Nro. {i}\nIbarra, {i + 2} de marzo de 2021\nContrato 001-MCO-GADAM-2021\n"
            f"Rubro adoquinado cantidad {i * 10} precio 12,50 subtotal {i * 125},00\n"
            f"Valor de la planilla USD {i * 1000},00 avance de obra del mes {i}" for i in range(1, 8)]
OFICIO = ("OFICIO Nro. IMI-OC-2021-00098-O\nIbarra, 12 de abril de 2021\nAsunto: entrega de "
          "estudios para el convenio\nEn atención a la Resolución Nro. GAD-MI-135-2020-SG del Concejo "
          "se remite la información del acta de entrega recepción definitiva pendiente.\nAtentamente")


def _pdf(ruta, paginas: list[str], membrete: bool = True):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for texto in paginas:
        p = d.new_page()
        t = (MEMBRETE + "\n\n" + texto + "\n\n" + PIE) if membrete else texto
        p.insert_textbox(fitz.Rect(40, 40, 560, 800), t, fontsize=9)
    d.save(str(ruta))
    d.close()


@pytest.fixture
def carpeta(tmp_path):
    c = tmp_path / "33-PSM-2020 escaneado"
    _pdf(c / "bibliorato 1.pdf", CONVENIO + [CERTIFICACION] + [CONVENIO[1]] + PLANILLA)
    _pdf(c / "bibliorato 2.pdf", [OFICIO, CERTIFICACION])
    return c


def test_utilidades():
    assert valorMonto("15.395,44") == pytest.approx(15395.44)
    assert valorMonto("15,395.44") == pytest.approx(15395.44)
    assert valorMonto("231 000,00") == pytest.approx(231000)
    assert valorMonto("1500") == 1500
    assert textoMonto(231000) == "231.000,00"
    assert rangos([1, 2, 3, 5, 7, 8]) == "1-3, 5, 7-8"
    assert esBasura("“a O Aa Ti J¿o——")
    assert esBasura("A Cr A")
    assert not esBasura("CLÁUSULA CUARTA.- PLAZO: ocho meses")
    assert not esBasura("Valor: 231.000,00")


def test_paquete_completo(carpeta):
    r = armarPaquete([carpeta], {})
    s = r["resumen"]
    assert s["Convenio"] == "33-PSM-2020"          # sale del nombre de la carpeta
    assert s["PDF leídos"] == 2 and s["Páginas"] == 13
    assert s["Páginas repetidas quitadas"] >= 1     # la clausula quinta repetida
    assert r["carpeta"].name == "33-PSM-2020 escaneado_PAQUETE_CIERRE"
    docs = r["docs"]
    tipos = [d.tipo for d in docs]
    assert "Convenio" in tipos and "Certificación presupuestaria" in tipos and "Planilla" in tipos

    certs = [d for d in docs if d.tipo == "Certificación presupuestaria"]
    assert len(certs) == 2 and certs[1].detalle == COPIA and certs[1].copia_de == certs[0].id
    assert any(m.valor == 231000 and m.con_moneda for m in certs[0].montos)

    # el checklist marca lo que esta y lo que solo se cita
    chk = {c["id"]: c for c in r["checklist"]}
    assert chk["A04"]["estado"] == "Está" and chk["A06"]["estado"] == "Está"
    assert chk["A08"]["estado"] == "Solo citado"
    assert chk["A11"]["estado"] == "Solo citado"
    assert chk["A02"]["estado"] == "No hallado"

    texto = r["partes"][0].read_text(encoding="utf-8")
    assert "## Índice" in texto and "## Checklist preliminar" in texto
    assert "## Línea de tiempo preliminar" in texto and "24/08/2020" in texto
    assert "CLÁUSULA OCTAVA" in texto and "[P1 p.2]" in texto and "P2 = bibliorato 2.pdf" in texto
    assert "www.ibarra.gob.ec" not in texto        # el pie se quita
    assert texto.count("Partida 00.00.F211.312.7306") == 1   # la copia no se repite
    assert "001-MCO-GADAM-2021" in texto

    # el paquete es mucho mas chico que mandar las paginas como imagen
    assert s["Tokens del paquete (aprox.)"] < s["Tokens mandando los PDF (aprox.)"] / 2
    assert r["completo"].is_file() and "Partida" in r["completo"].read_text(encoding="utf-8")

    wb = openpyxl.load_workbook(r["indice"])
    assert wb.sheetnames == ["Documentos", "Checklist", "Montos", "Línea de tiempo"]
    assert wb["Documentos"].max_row == len(docs) + 1


def test_planillas_largas_van_resumidas(tmp_path):
    c = tmp_path / "conv"
    _pdf(c / "planillas.pdf", ["PLANILLA Nro. 1\nIbarra, 3 de marzo de 2021\n" + "\n".join(
        f"Rubro {k} adoquinado cantidad {k} precio 12,50 total USD {k * 100},00" for k in range(1, 30))]
        + [f"Detalle de rubros de la hoja {i}\nRubro bordillo cantidad {i}\nValor total USD {i * 777},00"
           for i in range(2, 10)], membrete=False)
    r = armarPaquete([c], {})
    plan = [d for d in r["docs"] if d.tipo == "Planilla"]
    assert len(plan) == 1 and plan[0].detalle == RESUMIDO
    texto = r["partes"][0].read_text(encoding="utf-8")
    assert "omitidas" in texto
    assert "USD 3885,00" in texto                  # linea con monto de una pagina omitida (5 * 777)


def test_partes_si_es_muy_grande(carpeta):
    from salida.paquete_cierre import cargarReglas
    reglas = cargarReglas()
    reglas["maximo_caracteres_por_parte"] = 1500
    r = armarPaquete([carpeta], {}, reglas=reglas)
    assert len(r["partes"]) > 1
    assert all(p.name.startswith("PAQUETE_PARA_CLAUDE_parte_") for p in r["partes"])
    assert "parte 2 de" in r["partes"][1].read_text(encoding="utf-8")
    # al volver a armar con una sola parte se borran las partes viejas
    r2 = armarPaquete([carpeta], {})
    assert [p.name for p in r2["carpeta"].glob("PAQUETE_PARA_CLAUDE*.md")] == ["PAQUETE_PARA_CLAUDE.md"]


def test_sin_pdf(tmp_path):
    (tmp_path / "vacia").mkdir()
    with pytest.raises(ValueError):
        armarPaquete([tmp_path / "vacia"], {})


def test_pantalla(carpeta, qtbot=None):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.paquete import PantallaPaquete
    p = PantallaPaquete()
    p._agregar([str(carpeta), str(carpeta / "no_existe.pdf")])
    assert p.lista.count() == 1
    trabajo = __import__("gui.paquete", fromlist=["_Trabajo"])._Trabajo([str(carpeta)], "", True, None)
    resultados = []
    trabajo.terminado.connect(resultados.append)
    trabajo.ejecutar()
    r = resultados[0]
    assert r["maestro"].name == "33-PSM-2020_00_REGISTRO-MAESTRO_borrador.xlsx"
    p._alTerminar(r)
    assert p.b_maestro.isEnabled() and "Excel maestro" in p.lbl.text()
    assert p.tabla.rowCount() == 13
    assert p.e_convenio.text() == "33-PSM-2020"
    assert "tokens" in p.lbl.text()
    p._copiar()
    assert "Índice" in app.clipboard().text()
    assert not p.ocupado()
