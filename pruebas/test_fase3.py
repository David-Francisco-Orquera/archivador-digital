"""Pruebas de la Fase 3: segmentacion de PDFs con varios documentos."""
from __future__ import annotations

from segmentacion.segmentador import Segmentador

MEMBRETE = "GOBIERNO AUTÓNOMO DESCENTRALIZADO\nPARROQUIAL RURAL DE \"AMBUQUI\"\nAdministración 2019-2023\n"


def _oficio(numero: str, fecha: str, cuerpo: str = "Por medio de la presente solicito el pago.") -> str:
    return (MEMBRETE + f"Oficio N* {numero} GAD. AMBUQUI\nAmbuquí, {fecha}\n"
            "Señor\nIng. Ramiro Tapia\nPresente.\nDe nuestras consideraciones:\n" + cuerpo + "\n")


def _quipux(numero: str, fecha: str) -> str:
    return (f"Oficio Nro. {numero}\nIbarra, {fecha}\nAsunto: Documentación pertinente\n"
            "Señor\nJuan García\nEn su Despacho\nDe mi consideración:\nTexto del oficio.\n")


def _quipux_pagina2(numero: str, fecha: str) -> str:
    return f"Oficio Nro. {numero}\nIbarra, {fecha}\ncontinúa el texto del oficio anterior y la firma.\n"


def _rangos(docs):
    return [d.rango for d in docs]


def test_documentos_seguidos_se_separan():
    textos = [_oficio("224-2021", "13 de mayo del 2021"), _oficio("225-2021", "14 de mayo del 2021")]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1", "2"]
    assert docs[1].metadatos["numero"]["valor"] == "225-2021"


def test_pagina_de_continuacion_y_anexos_se_unen_al_documento():
    textos = [
        _oficio("224-2021", "13 de mayo del 2021"),
        MEMBRETE + "continuación del texto anterior sin encabezado, con la firma del presidente.",
        "PLANILLA DE AVANCE DE OBRA No. 1\nRUBRO: Limpieza de escombros a maquina\nTOTAL A PAGAR",
        _oficio("225-2021", "14 de mayo del 2021"),
    ]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1-3", "4"]


def test_quipux_repite_encabezado_en_pagina_2():
    textos = [_quipux("IMI-OC-2021-00131-O", "18 de mayo de 2021"),
              _quipux_pagina2("IMI-OC-2021-00131-O", "18 de mayo de 2021"),
              _quipux("IMI-OC-2021-00140-O", "20 de mayo de 2021")]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1-2", "3"]
    assert not docs[0].requiere_revision


def test_copia_del_mismo_documento_se_separa_y_se_marca():
    textos = [_oficio("288-2021", "18 de junio del 2021"), _oficio("288-2021", "18 de junio del 2021")]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1", "2"]
    assert docs[1].requiere_revision
    assert any("copia" in m for m in docs[1].motivos)


def test_numeracion_de_paginas():
    seg = Segmentador()
    textos = ["INFORME TÉCNICO\nPágina 1 de 2\ncontenido", "más contenido del informe\nPágina 2 de 2",
              "ACTA DE ENTREGA\nPágina 1 de 1\ncontenido del acta"]
    docs, _ = seg.segmentar(textos)
    assert _rangos(docs) == ["1-2", "3"]
    assert seg.numeracionPagina("texto\n1 de 6 08/07/2021 10:52") == (1, 6)
    assert seg.numeracionPagina("texto\n1/2\n") == (1, 2)
    assert seg.numeracionPagina("el 3 de marzo de 2021") is None


def test_pagina_en_blanco_se_adjunta():
    textos = [_oficio("224-2021", "13 de mayo del 2021"), "   ", _oficio("225-2021", "14 de mayo del 2021")]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1-2", "3"]


def test_numero_citado_en_pagina_interior_no_abre_documento():
    textos = [
        _oficio("224-2021", "13 de mayo del 2021"),
        MEMBRETE + "c) En lo referente al sector del Ramal, con oficio No. 006-2021-ERTC-AMB\n"
                   "del 17 de marzo de 2021, se solicitó el derrocamiento del canal.",
    ]
    docs, _ = Segmentador().segmentar(textos)
    assert _rangos(docs) == ["1-2"]


def test_primera_pagina_sin_encabezado_se_marca():
    docs, _ = Segmentador().segmentar(["recorte de periódico sin encabezado de oficio"])
    assert docs[0].requiere_revision
    assert any("sin encabezado" in m for m in docs[0].motivos)


def test_baja_confianza_ocr_marca_el_documento():
    textos = [_oficio("224-2021", "13 de mayo del 2021"), MEMBRETE + "anexo ilegible xx yy zz ww"]
    docs, _ = Segmentador().segmentar(textos, paginas_baja_confianza={1})
    assert docs[0].requiere_revision
    assert any("baja confianza" in m for m in docs[0].motivos)


def test_fecha_en_el_cuerpo_no_cuenta_como_lugar_y_fecha():
    texto = "Daniel Gudiño desde el 05 de marzo de 2021, hasta la fecha\n"
    from extraccion.metadatos import ExtractorMetadatos
    assert ExtractorMetadatos().extraerFecha(texto)["con_lugar"] is False
