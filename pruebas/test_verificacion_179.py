"""Caso real de David 2026-12-23, convenio 179-GPI-PS-2020: 14 de 55 filas pendientes, varias falsas.

Los PDF se arman con el texto que David describió (títulos, cuadros, números y montos): aquí no van
documentos reales. Los nombres de archivo son los suyos, engañosos a propósito."""
import os
import shutil

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest

from pruebas.test_entrega import _docx, _expediente
from salida.entrega import crearEntrega

CONV = "179-GPI-PS-2020"
R = "Texto del cuerpo del documento con varias palabras para que la hoja tenga contenido real."

FIEL = [
    ["ACTA DE FIEL CUMPLIMIENTO CONVENIO N* 179-GPI-PS-2020", "PRIMERA.- ANTECEDENTES", R,
     "En la ciudad de Ibarra, a los 12 de septiembre de 2022, comparecen el Prefecto y la Alcaldesa.",
     "a) Con fecha 23 de diciembre de 2020 se suscribe el Convenio N* 179-GPI-PS-2020."],
    ["Mediante acta de recepcion provisional N* GPI-DFIS-SFVRH-2022-12AP se recibe la obra del", R,
     "contrato 041-GPI-PS-2021 adoquinado de la VÍADE ingreso a la comunidad."],
    ["Mediante Memorando Nro. GPI-NA-DGPL-SPC-2022-0287-M se informa el saldo.", R],
    ["Mediante Oficio Nro. GPI-NA-DGF-JP-2022-0017-0, de 23 de agosto de 2022, el Jefe de", R,
     "Presupuesto informa una diferencia a favor de USD 3.254,69."],
    ["b) El Gobierno Provincial de Imbabura ejecuta la obra con el aporte municipal.", R]]
FIRMAS = [["c) El GAD Municipal aporta USD 15.395,44 conforme al Convenio 179-GPI-PS-2020.",
           "d) Conforme al Oficio Nro. GPI-NA-DGF-JP-2022-0017-O el sobrante de USD 3.254,69 se suma",
           "a la segunda etapa de la obra a favor del GAD Parroquial de Salinas.",
           "CLAUSULA SEGUNDA.- Las partes determinan el fiel cumplimiento del convenio.",
           "Para constancia firman las partes.", "PREFECTO DE IMBABURA", "ALCALDESA DE IBARRA"]]
RES_261 = [["GOBIERNO AUTONOMO DESCENTRALIZADO", "ACTA NRO. 39-2020",
            "SESION ORDINARIA - 23 DE DICIEMBRE DE 2020", "RESOLUCION NRO. GAD-MI-261-2020-SG",
            "EL ILUSTRE CONCEJO MUNICIPAL", "CONSIDERANDO:", R], [R, R],
           ["RESUELVE: autorizar la suscripcion del convenio.", R, "Lo certifico."]]
DEFINITIVA = [
    ["CONTRATO: 041-GPI-PS-2021", "OBJETO: ADOQUINADO DE LA VÍADE INGRESO", "CONTRATISTA: X",
     "ACTA DE RECEPCIÓNPROVISIONAL N° GPI-DGFIS-SFVRH-2021012-AP", "FECHA: 28 de enero de 2022",
     "MONTO DEL CONTRATO: 101.289,05", "PLAZO: 90 DIAS", "ANTICIPO: 50.644,53",
     "FISCALIZADOR: Ing. Civil", "ADMINISTRADOR: Arq.", "INICIO: 25 de octubre de 2021",
     "TERMINO: 23 de enero de 2022", "UBICACION: SALINAS", "ACTA DE RECEPCIÓN DEFINITIVA",
     "En la ciudad de Ibarra, a los 5 de agosto de 2022, se reune la comision de recepcion.", R],
    ["LIQUIDACION ECONOMICA", "PLANILLA 1 40.517,32", "PLANILLA 2 35.000,00", "PLANILLA 3 25.752,18",
     "TOTAL EJECUTADO 101.269,50", "REAJUSTE DE PRECIOS 1.578,49", R],
    ["Rubros ejecutados: replanteo, sub-base, adoquin, bordillo.", R],
    ["Para constancia firman los miembros de la comision.", R]]
INICIO = [["RESOLUCIÓN DE INICIO No. MCO-GPI-005-2021", "EL PREFECTO DE IMBABURA", "CONSIDERANDO:", R,
           "Que, el articulo 51 de la ley dispone."], [R, R], [R, R], [R, R],
          ["RESUELVE: aprobar el proceso de menor cuantia.", R,
           "Dado en Ibarra, el 1 de junio de 2021.", "Atentamente,"]]
CONVENIO = [["CONVENIO DE COOPERACION INTERINSTITUCIONAL Nro. 179-GPI-PS-2020", "CLAUSULA PRIMERA", R,
             "Ibarra, 23 de diciembre de 2020"], ["Para constancia firman las partes.", R]]


def _memo(n, fecha):
    return [[f"Memorando Nro. {n}", f"Ibarra, {fecha}", "PARA: Director", "ASUNTO: tramite del convenio",
             R, "Atentamente,"]]


ARCHIVOS = {
    "a/2020-12-23_Acta_SIN_NUMERO.pdf": FIEL,
    "b/2020-12-23_Acta_SIN_NUMERO.pdf": RES_261,
    "a/2022-08-23_Informe_GPI-NA-DGF-JP-2022-0017-O.pdf": FIRMAS,
    "a/29994512.pdf": DEFINITIVA,
    "a/24085433.pdf": INICIO,
    "a/2020-12-23_Convenio_179-GPI-PS-2020.pdf": CONVENIO,
    "a/2020-11-20_Memorando_PCIS-2020-01815-M.pdf": _memo("PCIS-2020-01815-M", "20 de noviembre de 2020"),
    "a/2020-12-08_Memorando_PS-2020-01704-M.pdf": _memo("PS-2020-01704-M", "08 de diciembre de 2020"),
}
# texto de las filas tal como las arma el Archivador desde su informe; (n, documento, fecha)
FILAS = [
    ("19", "Memorando PCIS-2020-01815-M (se remitió el borrador del convenio)", "20/11/2020"),
    ("20", "Memorando PS-2020-01704-M", "08/12/2020"),
    ("21", "Memorando PCIS-2020-01989-M", "10/12/2020"),
    ("22", "Convenio Nro. 179-GPI-PS-2020", "23/12/2020"),
    ("23", "Resolución Nro. GAD-MI-261-2020-SG", "23/12/2020"),
    ("36", "Resolución de inicio del proceso", "01/06/2021"),
    ("37", "Impresión del portal SERCOP (USD 101.289,05)", "02/06/2021"),
    ("41", "Acta de recepción provisional GPI-DGFIS-SFVRH-2021-012-AP", ""),
    ("42", "Acta de recepción definitiva GPI-DFIS-SFVRH-2022-12AP", ""),
    ("48", "Acta de recepción definitiva (USD 101.269,50)", "05/08/2022"),
    ("49", "Oficio Nro. GPI-NA-DGF-JP-2022-0017-O (informó: presupuesto USD 118.444,44)", "23/08/2022"),
    ("50", "Planilla Nro. 1 (USD 3.254,69)", ""),
    ("53", "Acta de Fiel Cumplimiento (USD 3.254,69; USD 103.048,43)", "12/09/2022"),
    ("55", "Oficio (respuesta del GPI)", "28/03/2024"),
]


def armar(base):
    for nombre, hojas in ARCHIVOS.items():
        _expediente(base / nombre, hojas)
    return base


def correr(tmp_path, filas=FILAS, carpeta=None, **kw):
    o = carpeta or armar(tmp_path / "o")
    idx = tmp_path / "i.docx"
    _docx(idx, [[n, d, f, "No ubicado en las carpetas revisadas", ""] for n, d, f in filas], CONV)
    r = crearEntrega(idx, [o], tmp_path / "E", **kw)
    por = {}
    for x in r["resultados"]:
        por.setdefault(x.entrada.numero, []).append(x)
    return r, por


def uno(por, n):
    assert len(por[n]) == 1, [(x.estadoTexto, x.observacion) for x in por[n]]
    return por[n][0]


def paginas(ruta):
    with fitz.open(ruta) as d:
        return d.page_count


@pytest.fixture(scope="module")
def caso(tmp_path_factory):
    return correr(tmp_path_factory.mktemp("c179"))


# ------------------------------------------------------------------ los que SÍ existen
def test_53_acta_partida_en_dos_archivos(caso):
    _, por = caso
    a, b = por["53"]
    assert (a.estado, b.estado) == ("Copiado", "Copiado"), (a.observacion, b.observacion)
    assert a.origen.parent.name == "a" and paginas(a.destino) == 5      # no la de 3 hojas
    assert b.origen.name == "2022-08-23_Informe_GPI-NA-DGF-JP-2022-0017-O.pdf"
    assert "parte 1 de 2" in a.destino.name and "parte 2 de 2" in b.destino.name
    assert "firmas" in b.motivo


def test_48_titulo_despues_del_cuadro(caso):
    r = uno(caso[1], "48")
    assert r.estado == "Copiado" and r.origen.name == "29994512.pdf", r.observacion
    assert paginas(r.destino) == 4 and "hoja 1 de «29994512.pdf»" in r.motivo


def test_36_resolucion_de_inicio(caso):
    r = uno(caso[1], "36")
    assert r.estado == "Copiado" and r.origen.name == "24085433.pdf", r.observacion


# ------------------------------------------------------------------ los que deben seguir pendientes
def test_41_provisional_solo_citada(caso):
    from gui.vista_entrega import PENDIENTES
    r = uno(caso[1], "41")
    assert r.estadoTexto == "Solo citado en: 29994512.pdf, hoja 1" and r.destino is None
    assert any(k in r.estado for k in PENDIENTES)


@pytest.mark.parametrize("n", ["21", "37", "55", "50"])
def test_los_que_no_estan_siguen_no_encontrados(caso, n):
    r = uno(caso[1], n)
    assert r.estado == "No encontrado" and r.origen is None and not r.candidatos, r.observacion
    assert r.motivo.startswith("Se buscó: ")


def test_los_que_ya_salian_bien_no_cambian(caso):
    esperado = {"19": "2020-11-20_Memorando_PCIS-2020-01815-M.pdf", "20": "2020-12-08_Memorando_PS-2020-01704-M.pdf",
                "22": "2020-12-23_Convenio_179-GPI-PS-2020.pdf", "23": "2020-12-23_Acta_SIN_NUMERO.pdf"}
    for n, nombre in esperado.items():
        r = uno(caso[1], n)
        assert r.origen.name == nombre and r.estado == "Copiado - revisar", (n, r.estado)
    assert paginas(uno(caso[1], "23").destino) == 3      # la resolución, no el acta de 5 hojas


def test_49_la_hoja_de_firmas_no_es_el_oficio_que_nombra(caso):
    r = uno(caso[1], "49")
    assert r.estado == "Cita indirecta" and r.destino.name.endswith("parte 1 de 2.pdf"), r.observacion


def test_originales_intactos(tmp_path):
    from salida.entrega import _huella
    o = armar(tmp_path / "o")
    antes = {p: _huella(p, {}) for p in o.rglob("*.pdf")}
    correr(tmp_path, carpeta=o)
    assert {p: _huella(p, {}) for p in o.rglob("*.pdf")} == antes


# ------------------------------------------------------------------ avisos sobre el índice
def test_avisos_50_y_42_sin_tocar_la_fila(caso):
    r, por = caso
    assert "40.517,32" in uno(por, "50").aviso and "29994512.pdf" in uno(por, "50").aviso
    assert "PROVISIONAL" in uno(por, "42").aviso and uno(por, "42").destino is None
    assert uno(por, "50").entrada.documento == "Planilla Nro. 1 (USD 3.254,69)"
    assert not uno(por, "41").aviso and not uno(por, "48").aviso and not por["53"][0].aviso
    assert "N.º 50" in r["resumen"]["Filas del índice que parecen mal"]


# ------------------------------------------------------------------ OCR
def test_numeros_con_errores_de_ocr_pero_sin_confundir():
    from salida.extraer_documento import claveCodigo as k
    n = k("GPI-DGFIS-SFVRH-2021-012-AP")
    assert k("GPI-DGFIS-SFVRH-2021012-AP") == k("gpi dgfis sfvrh 2021-012AP") == n
    assert k("GPI-NA-DGF-JP-2022-0017-0") == k("GPI-NA-DGF-JP-2022-0017-O")
    for otro in ("GPI-DGFIS-SFVRH-2021-013-AP", "GPI-DGFIS-SFVRH-2021013-AP", "GPI-DGFIS-SFVRH-2021-112-AP",
                 "GPI-DGFIS-SFVRH-2022012-AP", "GPI-DFIS-SFVRH-2021-012-AP", "GPI-DGFIS-SFVRH-20210-12-AP"):
        assert k(otro) != n, otro
    assert k("X-2021-1-12-AP") != k("X-2021-11-2-AP")


def test_titulo_con_ocr_malo_y_citas():
    from salida.titulo_documento import tieneTitulo
    doc = "Acta de recepción definitiva (USD 1,00)"
    assert tieneTitulo(doc, "ACTA DE RECEPCIÓNDEFINITIVA\n" + R)
    assert tieneTitulo(doc, "ACTA DE ENTREGA -\nRECEPCION DEFINlTIVA\n" + R)
    assert not tieneTitulo(doc, "ACTA DE RECEPCION PROVISIONAL\n" + R)
    assert not tieneTitulo(doc, "Memorando Nro. X-2022-001-M\nASUNTO: REMITO EL\nACTA DE RECEPCION DEFINITIVA\n" + R)
    assert not tieneTitulo(doc, "Se adjunta lo siguiente, según el\nActa de recepción definitiva de la obra\n" + R)
    assert not tieneTitulo("Planilla Nro. 1", "PLANILLA DE AVANCE\n" + R)      # muy general


# ------------------------------------------------------------------ dudas, copias y sin texto
def _acta(fecha):
    return [["ACTA DE RECEPCION DEFINITIVA", f"En Ibarra, a los {fecha}, se reune la comision.", R,
             "Para constancia firman."]]


def test_dos_actas_iguales_quedan_para_revisar_con_candidatos(tmp_path):
    o = tmp_path / "o"
    _expediente(o / "1.pdf", [_acta("5 de agosto de 2022")[0] + ["Obra: adoquinado de la calle Bolivar"]])
    _expediente(o / "2.pdf", [["ACTA DE RECEPCION DEFINITIVA", "Contrato de alcantarillado sector norte",
                               "Fecha: 5 de agosto de 2022", "Contratista diferente, tuberia, pozos, bombas",
                               "excavacion zanjas valvulas medidores", "Firman conformes."]])
    _, por = correr(tmp_path, [("48", "Acta de recepción definitiva", "05/08/2022")], o)
    r = uno(por, "48")
    assert r.estado == "Copiado - revisar" and [c.ruta.name for c in r.candidatos] == ["2.pdf"], r.observacion


def test_monto_igual_no_basta(tmp_path):
    o = tmp_path / "o"
    _expediente(o / "x.pdf", [["INFORME DE OBRA", "Valor 101.269,50 del 5 de agosto de 2022", R]])
    _, por = correr(tmp_path, [("48", "Acta de recepción definitiva (USD 101.269,50)", "05/08/2022")], o)
    assert uno(por, "48").destino is None


def test_mismo_nombre_y_paginas_pero_otro_contenido(tmp_path):
    from salida.entrega import Buscador, LectorGrandes, Pedido
    o = tmp_path / "o"
    _expediente(o / "a" / "Acta.pdf", [["ACTA DE FIEL CUMPLIMIENTO", "comparecen prefecto alcaldesa obra vial",
                                        "salinas adoquinado bordillo aceras contrato anticipo planilla"]])
    _expediente(o / "b" / "Acta.pdf", [["RESOLUCION DEL CONCEJO", "sesion ordinaria vocales votacion quorum",
                                        "considerando articulo constitucion autonomia cantonal lectura"]])
    b = Buscador([o / "a" / "Acta.pdf", o / "b" / "Acta.pdf"])
    b.lector = LectorGrandes(None, tmp_path / "c.json", lambda t: None)
    assert len(b.candidatos(Pedido("Acta.pdf"))[0]) == 2


def test_pdf_sin_texto_no_es_no_encontrado(tmp_path):
    o = tmp_path / "o"
    o.mkdir()
    d = fitz.open()
    d.new_page().draw_rect((50, 50, 200, 200), fill=(0, 0, 0))
    d.save(o / "2021-10-27_escaneo.pdf")
    _, por = correr(tmp_path, [("40", "Acta de inicio de obra", "27/10/2021"),
                               ("21", "Memorando PCIS-2020-01989-M", "10/12/2020")], o, esperar_ocr=False)
    assert uno(por, "40").estadoTexto == "Sin texto, revisar a mano: 2021-10-27_escaneo.pdf"
    r = uno(por, "21")
    assert r.estado == "No encontrado" and "2021-10-27_escaneo.pdf" in r.observacion


# ------------------------------------------------------------------ asignar a mano
def test_asignado_a_mano_varios_archivos_y_no_se_pierde(tmp_path):
    from salida.entrega import _huella
    from salida.memoria_entrega import PARTE, USAR, MemoriaEntrega
    o = armar(tmp_path / "o")
    ruta = tmp_path / "m.json"
    m = MemoriaEntrega(ruta)
    doc = "Impresión del portal SERCOP (USD 101.289,05)"
    for accion, p in ((USAR, o / "a/29994512.pdf"), (PARTE, o / "a/24085433.pdf")):
        m.decidir(CONV, doc, accion, p, _huella(p, {}))
    assert m.guardar()
    # el archivo cambió de carpeta y al rehacer el índice cambió la nota de la fila
    (o / "z").mkdir()
    shutil.move(o / "a/24085433.pdf", o / "z/otro nombre.pdf")
    filas = [("37", "Impresión del portal SERCOP (menor cuantía)", "02/06/2021")]
    for _ in range(2):
        _, por = correr(tmp_path, filas, o, memoria=MemoriaEntrega(ruta))
        assert [(x.origen.name, x.estado) for x in por["37"]] == [
            ("29994512.pdf", "Copiado"), ("otro nombre.pdf", "Copiado")]
    (o / "a/29994512.pdf").unlink()
    _, por = correr(tmp_path, filas, o, memoria=MemoriaEntrega(ruta))
    assert "usted eligió «29994512.pdf»" in por["37"][0].observacion


def test_ventana_suma_parte_y_filtra_avisos(tmp_path):
    from PySide6.QtWidgets import QApplication
    from gui.entrega import COLOR
    from gui.vista_entrega import FILTROS, VistaEntrega
    from salida.memoria_entrega import MemoriaEntrega
    app = QApplication.instance() or QApplication([])
    r, por = correr(tmp_path)
    m = MemoriaEntrega(tmp_path / "m.json")
    dlg = VistaEntrega(r["resultados"], COLOR, r["carpeta"], convenio=CONV, memoria=m)
    assert {x.entrada.numero for x in dlg.visibles} >= {"21", "37", "41", "50", "55"}
    assert not {x.entrada.numero for x in dlg.visibles} & {"36", "48", "53"}
    dlg.filtro.setCurrentIndex(len(FILTROS) - 1)
    assert {x.entrada.numero for x in dlg.visibles} == {"42", "50"}
    x = uno(por, "36")
    dlg.irADocumento(x)
    dlg._guardarPartes(x, [tmp_path / "o/a/29994512.pdf"])
    f = m.fila(CONV, x.entrada.documento)
    assert f["usar"]["nombre"] == "24085433.pdf" and [p["nombre"] for p in f["partes"]] == ["29994512.pdf"]
    dlg.close()
    app.processEvents()


def test_informe_excel_y_siguiente_revision(caso):
    """El Excel dice dónde se cita, trae motivo y aviso, y las demás pantallas lo siguen leyendo."""
    import openpyxl
    from salida.entrega import revisionAnterior
    from salida.escaneado import leerPendientesInforme
    r, _ = caso
    ws = openpyxl.load_workbook(r["informe"])["Entrega"]
    filas = {f[0]: f for f in ws.iter_rows(min_row=2, values_only=True)}
    assert filas["41"][4] == "Solo citado en: 29994512.pdf, hoja 1" and filas["41"][9].startswith("Se buscó")
    assert "40.517,32" in filas["50"][10]
    faltan = {f["numero"]: f["estado"] for f in revisionAnterior(r["carpeta"])["faltan"]}
    assert faltan["41"] == "Solo citado en" and set(faltan) == {"21", "37", "41", "42", "50", "55"}
    assert {e.numero for e in leerPendientesInforme(r["informe"])} >= {"Índ. 41", "Índ. 21"}


@pytest.mark.parametrize("n,doc,fecha,hojas", [
    ("53", "Acta de Fiel Cumplimiento (USD 3.254,69)", "12/09/2022", 5),
    ("23", "Resolución Nro. GAD-MI-261-2020-SG", "23/12/2020", 3)])
def test_el_indice_nombra_un_archivo_que_son_dos(tmp_path, n, doc, fecha, hojas):
    o = armar(tmp_path / "o")
    idx = tmp_path / "i.docx"
    _docx(idx, [[n, doc, fecha, "2020-12-23_Acta_SIN_NUMERO.pdf", ""]], CONV)
    res = crearEntrega(idx, [o], tmp_path / "E")["resultados"]
    actas = [x for x in res if x.origen.name == "2020-12-23_Acta_SIN_NUMERO.pdf" and x.destino]
    assert len({x.destino for x in actas}) == 1 and paginas(actas[0].destino) == hojas, [
        (x.estado, x.origen, x.observacion) for x in res]
