"""En la revisión David dice qué es cada fila: una cita o una clase de documento (2026-12-28), «para que
no quede incompleto o no tengamos que reprogramar mucho las reglas». Lo elegido manda en el índice, en los
estados y en la carpeta de entrega, se recuerda y se puede deshacer."""
from __future__ import annotations

import os
import shutil

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import docx
import pytest

from pruebas.test_entrega import _docs, _docx
from pruebas.test_entrega import _pdf as _pdf_simple
from pruebas.test_principales_no_indirecta import _convenio_sin_su_pdf, _pdf
from salida.entrega import CITA_INDIRECTA, FALTANTES, _huella, crearEntrega
from salida.indice_informe import CLASES_DOCUMENTO, crearIndice
from salida.memoria_entrega import CITA, MemoriaEntrega, documentoConClase

CONV = "013-PSM-2023"
CONTRATO = "Contrato Nro. 005-2023 (USD 10,00)"
MEMO = "Memorando IMI-PCIS-2023-00536-M"


def _caso(tmp_path):
    """El oficio cita al memorando 00536; «Contrato Nro. 005-2023» en realidad es un memorando."""
    o = tmp_path / "convenio"
    _pdf(o / "oficio_062.pdf", ["Oficio Nro. 062-GAD-2023\nIbarra, 12 de febrero de 2023\nEn atencion al "
                                "Memorando Nro. IMI-PCIS-2023-00536-M del 10 de enero de 2023 informo."])
    _pdf(o / "archivo_5.pdf", ["MEMORANDO Nro. 005-2023\nIbarra, 3 de marzo de 2023\nPARA: Direccion\nTexto."])
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Oficio Nro. 062-GAD-2023", "12/02/2023", "oficio_062.pdf", ""],
                ["2", MEMO, "10/01/2023", "No ubicado", ""],
                ["3", CONTRATO, "03/03/2023", "archivo_5.pdf", ""]], convenio=CONV)
    return o, idx


def _mem(tmp_path):
    return MemoriaEntrega(tmp_path / "datos" / "memoria_entrega.json")


def _filas(r):
    return {x.entrada.numero: x for x in r["resultados"]}


def test_cita_manda_se_recuerda_y_se_deshace(tmp_path):
    o, idx = _caso(tmp_path)
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
    assert _filas(r)["1"].estado == "Copiado" and any("Oficio" in p.name for p in _docs(r))

    m = _mem(tmp_path)
    m.marcarClase(CONV, "Oficio Nro. 062-GAD-2023", CITA)
    assert m.guardar()
    for _ in range(2):      # también al volver a actualizar la misma carpeta
        r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
        x = _filas(r)["1"]
        assert x.estado == CITA_INDIRECTA and "Dijiste en la revisión que es una cita" in x.observacion
        assert not any("Oficio" in p.name for p in _docs(r))     # ya no se entrega aparte
        assert x not in r["progreso"]["faltan"] and x not in r["progreso"]["hallados_ahora"]
    assert (o / "oficio_062.pdf").exists()                       # el original no se toca

    m = _mem(tmp_path)
    m.quitarClase(CONV, "Oficio Nro. 062-GAD-2023")
    assert m.guardar() and not m.hayDecisiones(CONV)
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
    assert _filas(r)["1"].estado == "Copiado"


def test_documento_propio_ya_no_sale_como_cita(tmp_path):
    o, idx = _caso(tmp_path)
    m = _mem(tmp_path)
    assert _filas(crearEntrega(idx, [o], tmp_path / "E0", memoria=m))["2"].estado == CITA_INDIRECTA   # la regla
    m.marcarClase(CONV, MEMO, "Memorando")
    r = crearEntrega(idx, [o], tmp_path / "E1", memoria=m)
    x = _filas(r)["2"]
    assert x.estado in FALTANTES and x in r["progreso"]["faltan"]       # falta: hay que conseguirlo
    assert "oficio_062.pdf" in x.observacion                            # y dice quién lo nombra


def test_la_clase_cambia_el_nombre_en_la_entrega(tmp_path):
    o, idx = _caso(tmp_path)
    m = _mem(tmp_path)
    antes = _filas(crearEntrega(idx, [o], tmp_path / "E0", memoria=m))["3"]
    assert "Contrato" in antes.destino.name             # así la llama el índice
    m.marcarClase(CONV, CONTRATO, "Memorando")
    r = crearEntrega(idx, [o], tmp_path / "E1", memoria=m)
    x = _filas(r)["3"]
    assert x.estado == "Copiado" and "Memorando Nro. 005-2023" in x.destino.name
    assert x.entrada.documento == "Memorando Nro. 005-2023 (USD 10,00)" and x.entrada.original == CONTRATO
    assert "Dijiste que es: Memorando" in x.observacion
    # con el nombre nuevo se reconoce la misma fila: se puede cambiar otra vez o quitar
    m.usarIndice(CONV, [y.entrada.documento for y in r["resultados"]])
    assert m.clase(CONV, x.entrada.documento) == "Memorando"
    m.marcarClase(CONV, x.entrada.documento, "Oficio")
    assert m.nombreDe(CONV, CONTRATO) == "Oficio Nro. 005-2023 (USD 10,00)"
    m.quitarClase(CONV, "Oficio Nro. 005-2023 (USD 10,00)")
    assert m.nombreDe(CONV, "Memorando Nro. 005-2023 (USD 10,00)") == CONTRATO
    assert len(m.datos["filas"][CONV]) == 1


def test_no_se_mezcla_con_otra_fila_del_mismo_nombre(tmp_path):
    m = _mem(tmp_path)
    m.usarIndice(CONV, ["Contrato Nro. 5", "Memorando Nro. 5"])
    m.marcarClase(CONV, "Contrato Nro. 5", "Memorando")
    assert m.clase(CONV, "Memorando Nro. 5") == ""
    assert m.nombreDe(CONV, "Contrato Nro. 5") == "Memorando Nro. 5 (el índice dice: Contrato Nro. 5)"


def test_vale_lo_ultimo_que_se_elige(tmp_path):
    _pdf_simple(tmp_path / "a.pdf")
    m = _mem(tmp_path)
    m.marcarNoAplica(CONV, MEMO, "x")
    m.marcarClase(CONV, MEMO, CITA)
    assert m.noAplica(CONV, MEMO) is None and m.clase(CONV, MEMO) == CITA
    m.decidir(CONV, MEMO, "usar", tmp_path / "a.pdf", "h")
    assert m.clase(CONV, MEMO) == ""                    # eligió su archivo: ya no es una cita
    m.marcarClase(CONV, MEMO, "Oficio")
    m.decidir(CONV, MEMO, "usar", tmp_path / "a.pdf", "h")
    assert m.clase(CONV, MEMO) == "Oficio"


def test_nombre_con_clase():
    assert documentoConClase("Acta de recepción definitiva Nro. 3 (USD 1)", "Oficio") == "Oficio Nro. 3 (USD 1)"
    assert documentoConClase("Certificación de Secretaría General", "Certificación") == \
        "Certificación de Secretaría General"
    assert documentoConClase("Informe de Segundo Desembolso", "Memorando") == \
        "Memorando - Informe de Segundo Desembolso"
    assert "Proceso" not in CLASES_DOCUMENTO and {"Memorando", "Contrato", "Certificación"} <= set(CLASES_DOCUMENTO)


def test_el_indice_del_informe_respeta_lo_elegido(tmp_path):
    conv, inf = _convenio_sin_su_pdf(tmp_path)
    inf = inf.rename(inf.with_name("89-PSM-2022_INFORME.docx"))
    c = "89-PSM-2022"
    base = {f["documento"].split(" (")[0]: f for f in crearIndice(inf, [conv])["filas"]}
    memo = "Memorando PCIS-2022-01161-M"
    oficio = next(k for k in base if k.startswith("Oficio"))
    assert base[memo]["origen"] == "Cita indirecta" and base[oficio]["origen"] != "Cita indirecta"
    m = _mem(tmp_path)
    m.usarIndice(c, [f["documento"] for f in base.values()])
    m.marcarClase(c, base[memo]["documento"], "Carta")
    m.marcarClase(c, base[oficio]["documento"], CITA)
    r = crearIndice(inf, [conv], memoria=m)
    filas = {f["documento"].split(" (")[0]: f for f in r["filas"]}
    assert "Carta PCIS-2022-01161-M" in filas and memo not in filas
    assert filas["Carta PCIS-2022-01161-M"]["origen"] != "Cita indirecta"
    assert "usted dijo que es un documento propio" in filas["Carta PCIS-2022-01161-M"]["revisar"]
    assert filas[oficio]["origen"] == "Cita indirecta"
    texto = " ".join(x.text for t in docx.Document(str(r["docx"])).tables for f in t.rows for x in f.cells)
    assert "Carta PCIS-2022-01161-M" in texto
    # la entrega hecha con el índice nuevo reconoce las mismas filas
    e = crearEntrega(r["docx"], [conv], tmp_path / "E", memoria=m)
    por = {x.entrada.documento.split(" (")[0]: x for x in e["resultados"]}
    assert por["Carta PCIS-2022-01161-M"].estado in FALTANTES and por[oficio].estado == CITA_INDIRECTA


# ------------------------------------------------------------------------------------- la ventana
@pytest.fixture
def ventana(tmp_path):
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega
    o, idx = _caso(tmp_path)
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
    decididos: dict = {}

    def abrir():
        v = VistaEntrega(r["resultados"], COLOR, r["carpeta"], convenio=CONV, memoria=_mem(tmp_path),
                         decididos=decididos)
        v.filtro.setCurrentIndex(1)
        return v
    abrir.app, abrir.filas, abrir.carpeta = app, _filas(r), o
    return abrir


def test_ventana_elegir_cita_y_clase(tmp_path, ventana):
    v = ventana()
    assert not v.b_aplicar.isEnabled()
    v.irADocumento(ventana.filas["2"])                  # cita automática, sin archivo propio
    assert v.c_clase.currentData() == ""
    i = v.c_clase.findData("Memorando")
    v.c_clase.setCurrentIndex(i)
    v.c_clase.activated.emit(i)
    assert _mem(tmp_path).clase(CONV, MEMO) == "Memorando" and v.b_aplicar.isEnabled()
    assert "es Memorando" in v.lista.item(v.visibles.index(ventana.filas["2"]), 2).text()

    v.irADocumento(ventana.filas["1"])
    v.b_cita.click()
    assert _mem(tmp_path).clase(CONV, "Oficio Nro. 062-GAD-2023") == CITA
    assert "Quitar" in v.b_cita.text() and not v.b_si.isEnabled()
    v.b_cita.click()
    assert _mem(tmp_path).clase(CONV, "Oficio Nro. 062-GAD-2023") == ""

    v.irADocumento(ventana.filas["2"])
    assert v.c_clase.currentData() == "Memorando"
    v.c_clase.setCurrentIndex(0)
    v.c_clase.activated.emit(0)                         # vuelve a lo automático
    assert not _mem(tmp_path).hayDecisiones(CONV)


def test_al_reabrir_se_ve_lo_que_falta_aplicar(ventana):
    """013-PSM-2023: recordaba un archivo, mostraba otro y «Aplicar mis decisiones» estaba apagado."""
    v = ventana()
    v.irADocumento(ventana.filas["1"])
    v.b_cita.click()
    v.close()
    v = ventana()
    v.irADocumento(ventana.filas["1"])
    assert v.b_aplicar.isEnabled() and "Decidido ahora: es una cita" in v.lbl_decidido.text()


def test_avisa_si_el_archivo_es_el_de_otra_fila(tmp_path, ventana):
    """013-PSM-2023, fila 2: el archivo elegido, con otro nombre, era el Kardex de la fila 16."""
    copia = tmp_path / "Descargas" / "IMI-PCIS-2026-02405-M-1.pdf"
    copia.parent.mkdir()
    shutil.copy(ventana.carpeta / "oficio_062.pdf", copia)
    v = ventana()
    x = ventana.filas["2"]
    v.irADocumento(x)
    v._guardar(x, "usar", copia, "usar")
    assert "mismo contenido que el documento de la fila 1 " in v.lbl_decidido.text()
    r = crearEntrega(tmp_path / "indice.docx", [ventana.carpeta], tmp_path / "E2", memoria=_mem(tmp_path))
    assert "«IMI-PCIS-2026-02405-M-1.pdf», el que elegiste, tiene exactamente el mismo contenido que " \
           "«oficio_062.pdf»" in _filas(r)["2"].observacion


def test_lo_decidido_se_anota_en_su_fila(tmp_path, ventana):
    """La lista avanza sola a la fila siguiente mientras se elige el archivo: no se anota en la otra."""
    _pdf_simple(tmp_path / "otro.pdf", texto="otro")
    v = ventana()
    x = v.visibles[0]
    v.irADocumento(x)
    v._mover(1)
    v._guardar(x, "usar", tmp_path / "otro.pdf", "usar «otro.pdf»")
    assert "otro.pdf" in v.lista.item(0, 2).text() and "otro.pdf" not in v.lista.item(1, 2).text()
    assert v._actual() is x
    assert _huella(tmp_path / "otro.pdf", {}) == _mem(tmp_path).elegido(CONV, x.entrada.documento)["huella"]
