"""Pruebas unitarias de la Fase 2: extractor de tipo/numero/fecha.

Ejemplos reales incluidos en config/reglas/extraccion.json y el enunciado:
- Oficio -> GADMI-DPL-2020-0123-O  (sufijo O)
- Memorando -> GADMI-DGA-2020-0456-M (sufijo M)
- fechas: "15 de marzo de 2020", "15/03/2020", "2020-03-15", "Ibarra, 15 de marzo de 2020"
"""
from __future__ import annotations

import pytest

from extraccion.metadatos import (  # noqa: E402
    construirNombreArchivo,
    extraerMetadatos,
)


def _extractor():
    from extraccion.metadatos import ExtractorMetadatos
    return ExtractorMetadatos()


# ------------------------------------------------------------------- Casos reales

def test_oficio_quipux_con_lugar_y_fecha_espanol():
    texto = (
        "OFICIO NRO. GADMI-DPL-2020-0123-O\n"
        "\n"
        "Ibarra, 15 de marzo de 2020\n"
        "\n"
        "PARA: Jefe de Departamento\n"
        "ASUNTO: Informe de seguimiento\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["valor"] == "Oficio"
    assert m["tipo"]["confianza"] == "alta"
    assert m["numero"]["valor"] == "GADMI-DPL-2020-0123-O"
    assert m["numero"]["confianza"] == "alta"
    assert m["numero"]["formato"] == "quipux"
    assert m["numero"]["anio"] == 2020
    assert m["fecha"]["valor"] == "2020-03-15"
    assert m["fecha"]["confianza"] == "alta"
    assert m["fecha"]["con_lugar"] is True
    assert "15 de marzo de 2020" in m["fecha"]["fragmento"]
    assert m["validacion"]["coherente"] is True
    assert m["requiere_revision"] is False


def test_memorando_con_fecha_numerica():
    texto = (
        "MEMORANDO Nro. GADMI-DGA-2020-0456-M\n"
        "PARA: Jefe de area\n"
        "FECHA: 02/05/2020\n"
        "ASUNTO: Reporte\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["valor"] == "Memorando"
    assert m["numero"]["valor"] == "GADMI-DGA-2020-0456-M"
    assert m["numero"]["confianza"] == "alta"
    # fecha numerica dentro del encabezado (primeras 5 lineas) -> media
    assert m["fecha"]["valor"] == "2020-05-02"
    assert m["fecha"]["confianza"] in ("media", "alta")
    assert m["requiere_revision"] is False


def test_fecha_espanol_con_del():
    texto = "OFICIO NRO. GADMI-DPL-2020-0007-O\nQuito, 15 de marzo del 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["fecha"]["valor"] == "2020-03-15"


def test_fecha_iso():
    texto = "ACTA NRO. GADMI-GEN-2019-0021-A\n2020-03-15\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["fecha"]["valor"] == "2020-03-15"


def test_tipo_inferido_por_sufijo_quipux():
    texto = "GADMI-DGA-2020-0777-M\n\n[contenido sin encabezado]\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["valor"] == "Memorando"
    assert m["tipo"]["inferido"] is True


# ------------------------------------------------------------------- Casos negativos

def test_fecha_invalida_se_rechaza():
    texto = "OFICIO NRO. GADMI-DPL-2021-0001-O\nIbarra, 30 de febrero de 2021\n"
    m = _extractor().extraerMetadatos(texto)
    # no hay fecha valida -> cadue a numerica / ISO -> nada
    assert m["fecha"]["valor"] is None
    assert m["requiere_revision"] is True


def test_paginacion_no_es_numero_de_documento():
    texto = "Página 1 de 2\n\ncontinuacion del informe examinado\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] is None


def test_solo_palabra_informe_sin_encabezado_no_cuenta():
    texto = "El equipo de trabajo preparo este breve informe preliminar.\n\n2020-04-01"
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["valor"] is None


def test_incoherencia_anio_marca_revision():
    texto = "OFICIO NRO. GADMI-DPL-2018-0045-O\nIbarra, 15 de marzo de 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["validacion"]["coherente"] is False
    assert m["validacion"]["confianza"] == "baja"
    assert m["requiere_revision"] is True


def test_texto_vacio():
    m = _extractor().extraerMetadatos("")
    assert m["tipo"]["valor"] is None
    assert m["numero"]["valor"] is None
    assert m["fecha"]["valor"] is None
    assert m["requiere_revision"] is True


# ------------------------------------------------------------------- Nombres de archivo

def test_nombre_archivo_con_datos_completos():
    texto = "OFICIO NRO. GADMI-DPL-2020-0123-O\nIbarra, 15 de marzo de 2020\n"
    nombre = construirNombreArchivo(_extractor().extraerMetadatos(texto))
    assert nombre == "2020-03-15_Oficio_GADMI-DPL-2020-0123-O.pdf"


def test_nombre_archivo_con_faltantes_usa_placeholder():
    texto = "Página 1 de 2\n"
    nombre = construirNombreArchivo(_extractor().extraerMetadatos(texto))
    assert nombre == "SIN_FECHA_Otro_SIN_NUMERO.pdf"


def test_rastreabilidad_fragmento_numero():
    texto = "OFICIO NRO. GADMI-DPL-2020-0123-O\nIbarra, 15 de marzo de 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert "OFICIO NRO. GADMI-DPL-2020-0123-O" in m["numero"]["fragmento"]


# ------------------------------------------------------------------- Casos tomados de PDFs reales

# Texto OCR real de "oficio entrega estudios 2021.pdf" (fecha recortada en el escaneo)
OFICIO_REAL_SIN_FECHA = (
    ")BIERNO AUTÓNOMO DESCENTRALIZADO\n"
    'PARROQUIAL RURAL DE "AMBUQUI"\n'
    "Administración 2019-2023\n"
    "Ambuqui - Imbebura- Ecuador\n"
    "). AMBUQUI\n"
    "del 2021\n"
    "1D. MUNICIPAL DE IBARRA\n"
    "El Gobierno Autónomo Descentralizado Parroquial Rural Ambuquí en atención al Oficio\n"
    "Nro. IMI-OC-2021-00204-0 mediante la presente hacemos la entrega de los estudios para\n"
    "el Mejoramiento del Cementerio de la comunidad el Juncal\n"
)


def test_real_numero_citado_no_es_el_propio():
    m = _extractor().extraerMetadatos(OFICIO_REAL_SIN_FECHA)
    assert m["numero"]["valor"] is None
    assert [r["valor"] for r in m["numero"]["referencias"]] == ["IMI-OC-2021-00204-O"]
    assert m["tipo"]["valor"] is None  # 'Oficio' solo aparece citado en el cuerpo
    assert m["fecha"]["valor"] is None  # 'del 2021' no es una fecha completa
    assert m["requiere_revision"] is True
    assert construirNombreArchivo(m) == "SIN_FECHA_Otro_SIN_NUMERO.pdf"


def test_real_periodo_de_administracion_no_es_numero():
    texto = "GOBIERNO AUTÓNOMO DESCENTRALIZADO\nAdministración 2019-2023\nNo. 2019-2023\n"
    assert _extractor().extraerNumero(texto)["valor"] is None


# Encabezado OCR real de "actas de entrega de recepción de ofertas 22012021.pdf"
ACTA_REAL = (
    "RN GOBIERNO AUTÓNOMO DESCENTRALIZADO\n"
    'ANBUC , PARROQUIAL RURAL DE "AMBUQUI"\n'
    "+ Administración 2019- 2023\n"
    "Ambuqui - Imbabura- Ecuador\n"
    "ACTA ENTREGA RECEPCIÓN OFERTAS\n"
    "PROCESO; CONSTRUCCIÓN DE VARIAS OBRAS DE INFRAESTRUCTURA\n"
    "CÓDIGO: MCO-GADAMB-2021-004\n"
    "FECHA RECEPCIÓN OFERTA: | 2021-02-03 — 1\n"
)


def test_real_acta_codigo_de_proceso_no_es_numero_y_fecha_dudosa():
    m = _extractor().extraerMetadatos(ACTA_REAL)
    assert m["tipo"]["valor"] == "Acta de entrega recepción" and m["tipo"]["confianza"] == "alta"
    assert m["numero"]["valor"] is None  # MCO-GADAMB-2021-004 es codigo de proceso
    # la fecha esta en el texto pero es de RECEPCION: se propone y se marca dudosa
    assert m["fecha"]["valor"] == "2021-02-03"
    assert m["fecha"]["confianza"] == "baja"
    assert m["requiere_revision"] is True


# ------------------------------------------------------------------- Variantes de OCR y formato

def test_sufijo_quipux_leido_como_cero_se_corrige_y_queda_registrado():
    texto = "OFICIO Nro. IMI-OC-2021-00204-0\nIbarra, 3 de mayo de 2021\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "IMI-OC-2021-00204-O"
    assert m["numero"]["valor_ocr"] == "IMI-OC-2021-00204-0"
    assert m["numero"]["confianza"] == "media"
    assert "corregido" in m["numero"]["nota"]
    assert m["tipo"]["valor"] == "Oficio"


def test_numero_quipux_con_espacios_del_ocr():
    texto = "MEMORANDO Nro. GADMI - DGA - 2020 - 0456 - M\nIbarra, 2 de mayo de 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "GADMI-DGA-2020-0456-M"
    assert m["numero"]["confianza"] == "alta"


def test_numero_propio_gana_al_citado():
    texto = (
        "OFICIO Nro. GADMI-DPL-2020-0123-O\n"
        "Ibarra, 15 de marzo de 2020\n"
        "Asunto: respuesta\n"
        "En atención al Oficio Nro. GADMI-DGA-2020-0099-O, informo...\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "GADMI-DPL-2020-0123-O"
    assert [r["valor"] for r in m["numero"]["referencias"]] == ["GADMI-DGA-2020-0099-O"]


def test_fecha_lugar_gana_a_fecha_citada_en_el_cuerpo():
    texto = (
        "MEMORANDO Nro. GADMI-DGA-2020-0456-M\n"
        "PARA: Director\n"
        "San Miguel de Ibarra, 20 de abril de 2020\n"
        "En referencia al oficio de 3 de marzo de 2020...\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["fecha"]["valor"] == "2020-04-20"
    assert m["fecha"]["confianza"] == "alta"


@pytest.mark.parametrize("linea,esperada", [
    ("Ibarra, lunes 15 de marzo de 2020", "2020-03-15"),
    ("Ibarra 15 de marzo de 2020", "2020-03-15"),          # el OCR perdio la coma
    ("Ibarra, 1ro de setiembre de 2021", "2021-09-01"),
    ("Ibarra, 05 de Octubre del 2021", "2021-10-05"),
    ("Quito, 9 de enero de 2.020", "2020-01-09"),
])
def test_variantes_de_fecha_con_lugar(linea, esperada):
    m = _extractor().extraerFecha(linea + "\n")
    assert m["valor"] == esperada and m["confianza"] == "alta"


def test_fecha_de_recibido_es_dudosa():
    texto = "OFICIO Nro. GADMI-DPL-2020-0123-O\nRecibido: 18/03/2020 10:30\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["fecha"]["confianza"] == "baja"
    assert m["requiere_revision"] is True


def test_fecha_futura_se_descarta():
    m = _extractor().extraerFecha("Ibarra, 15 de marzo de 2099\n")
    assert m["valor"] is None


def test_tipo_contradice_sufijo_se_marca():
    texto = "OFICIO Nro. GADMI-DGA-2020-0456-M\nIbarra, 2 de mayo de 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["confianza"] == "baja"
    assert m["requiere_revision"] is True


def test_palabra_n_dentro_de_otra_palabra_no_es_etiqueta():
    texto = "Administración 045-2020 del proyecto\n"
    assert _extractor().extraerNumero(texto)["valor"] is None


def test_numero_simple_con_etiqueta():
    texto = "OFICIO No. 045-2020\nIbarra, 2 de mayo de 2020\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "045-2020"
    assert m["numero"]["formato"] == "simple"
    assert m["validacion"]["coherente"] is True


# ------------------------------------------------------------------- Casos del PDF real de 110 paginas

def test_real_numero_local_con_letras_al_final_y_fecha_sin_de():
    texto = (
        "TAPIA CUEVA EDISON RAMIRO\n"
        "INGENIERO CIVIL\n"
        "Oficio No. 012-2021-ERTC-AMB\n"
        "Ibarra, a 12 abril de 2021\n"
        "Señor\n"
        "Presente.\n"
        "Con respecto al CONTRATO N? 003- MCO GADAM 2021\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["tipo"]["valor"] == "Oficio"
    assert m["numero"]["valor"] == "012-2021-ERTC-AMB"
    assert m["fecha"]["valor"] == "2021-04-12" and m["fecha"]["confianza"] == "alta"


def test_real_numero_propio_con_sufijo_mal_leido_gana_al_memorando_citado():
    texto = (
        "AD/AINISTRACIÓN 2019 - 7023\n"
        "Oficio Nro. IMI-OC-2021-00098-0\n"
        "Ibarra, 20 de abril de 2021\n"
        "Asunto: DOCUMENTACIÓN PERTINENTE\n"
        "Señor\n"
        "En su Despacho\n"
        "De mi consideración:\n"
        "De acuerdo al Memorando Nro. IMI-OC-2021-00730-M de fecha 14 de abril de 2021,\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "IMI-OC-2021-00098-O"
    assert m["numero"]["confianza"] == "media"  # hubo correccion del sufijo
    assert m["tipo"]["valor"] == "Oficio"
    assert m["fecha"]["valor"] == "2021-04-20"
    assert "IMI-OC-2021-00730-M" in [r["valor"] for r in m["numero"]["referencias"]]


def test_real_etiqueta_n_con_comillas_del_ocr():
    texto = (
        "GOBIERNO AUTÓNOMO DESCENTRALIZADO\n"
        "Oficio N” 288-2021 GAD. AMBUQUI\n"
        "Ambuquí, 18 de junio del 2021\n"
        "De nuestras consideraciones:\n"
        "en atención al oficio 023-2021-ERTC-AMB y con oficio N” 282-2021 GAD. AMBUQUI\n"
    )
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "288-2021"
    assert m["fecha"]["valor"] == "2021-06-18"


def test_real_prefijo_desconocido_se_marca():
    texto = "MEMORANDO Nro. 1M1-OC-2021-00730-M\nIbarra, 14 de abril de 2021\n"
    m = _extractor().extraerMetadatos(texto)
    assert m["numero"]["valor"] == "1M1-OC-2021-00730-M"  # no se inventa la correccion
    assert m["numero"]["confianza"] == "baja"
    assert m["requiere_revision"] is True
    assert "prefijo" in m["numero"]["nota"]


def test_real_fecha_de_pagina_web_impresa_no_es_lugar():
    texto = "EL COMERCIO\nh N 19 de marzo de 2024 13:28\n"
    m = _extractor().extraerFecha(texto)
    assert m["confianza"] != "alta"


# ------------------------------------------------------------------- Tipos ampliados (2026-10-20)

POLIZA = (
    "SEGUROS DEL PICHINCHA S.A.\n"
    "RUC 1790000000001\n"
    "PÓLIZA DE SEGURO DE BUEN USO DE ANTICIPO\n"
    "Póliza No. 0012345\n"
    "Asegurado: GAD Parroquial Rural de Ambuquí\n"
    "Vigencia: desde el 10/03/2021 hasta el 10/06/2021\n"
)


@pytest.mark.parametrize("linea,tipo", [
    ("PÓLIZA DE SEGURO DE BUEN USO DE ANTICIPO", "Póliza de buen uso de anticipo"),
    ("GARANTIA DE BUEN USO DEL ANTICIPO", "Póliza de buen uso de anticipo"),
    ("POLIZA DE FIEL CUMPLIMIENTO DE CONTRATO", "Póliza de fiel cumplimiento"),
    ("ACTA DE ENTREGA RECEPCIÓN PROVISIONAL", "Acta de entrega recepción provisional"),
    ("ACTA ENTREGA - RECEPCIÓN DEFINITIVA DE LA OBRA", "Acta de entrega recepción definitiva"),
    ("CONTRATO DE EJECUCIÓN DE OBRA", "Contrato"),
    ("RESOLUCIÓN ADMINISTRATIVA", "Resolución"),
    ("INFORME TÉCNICO DE FISCALIZACIÓN", "Informe técnico"),
    ("CERTIFICACIÓN PRESUPUESTARIA No. 45", "Certificación presupuestaria"),
    ("PLANILLA DE AVANCE DE OBRA No. 1", "Planilla"),
])
def test_catalogo_de_tipos(linea, tipo):
    texto = "GOBIERNO AUTÓNOMO DESCENTRALIZADO\nAdministración 2019-2023\n" + linea + "\ncontenido\n"
    assert _extractor().detectarTipo(texto)["valor"] == tipo


def test_poliza_real_reconoce_tipo():
    m = _extractor().extraerMetadatos(POLIZA)
    assert m["tipo"]["valor"] == "Póliza de buen uso de anticipo"
    assert m["tipo"]["confianza"] == "alta"


def test_contrato_citado_no_cambia_el_tipo():
    texto = "CONTRATO N* 003-MCO-GADAM-2021\ncontenido del oficio\n"
    assert _extractor().detectarTipo(texto)["valor"] is None


def test_titulo_generico_se_propone_con_confianza_baja():
    texto = ("GOBIERNO AUTÓNOMO DESCENTRALIZADO\nTAPIA CUEVA EDISON RAMIRO\nINGENIERO CIVIL\n"
             "SOLICITUD DE PRÓRROGA DE PLAZO DE LA OBRA\ncontenido\n")
    t = _extractor().detectarTipo(texto)
    assert t["valor"] == "Solicitud"  # el catalogo gana al titulo generico
    texto2 = texto.replace("SOLICITUD DE PRÓRROGA", "AMPLIACIÓN DE PRÓRROGA")
    t2 = _extractor().detectarTipo(texto2)
    assert t2["valor"] == "Ampliación de prórroga de plazo de la obra"
    assert t2["confianza"] == "baja" and t2["origen"] == "titulo"
    m = _extractor().extraerMetadatos(texto2)
    assert m["requiere_revision"] is True


def test_nombre_de_persona_no_es_titulo():
    texto = "TAPIA CUEVA EDISON RAMIRO\nINGENIERO CIVIL\ncontenido normal del texto\n"
    assert _extractor().detectarTipo(texto)["valor"] is None


def test_aprender_tipo_desde_una_correccion(tmp_path, monkeypatch):
    from extraccion import metadatos
    monkeypatch.setattr(metadatos, "rutaTiposAprendidos", lambda: tmp_path / "aprendidos.json")
    texto = "SEGUROS ORIENTE\nENDOSO DE AUMENTO DE VALOR ASEGURADO No. 5\ncontenido\n"
    assert metadatos.aprenderTipo("Endoso de aumento de valor", texto) is True
    assert metadatos.aprenderTipo("Endoso de aumento de valor", texto) is False  # ya lo sabe
    assert metadatos.aprenderTipo("Algo que no está en el texto", texto) is False
    nuevo = "ASEGURADORA X\nENDOSO DE AUMENTO DEL VALOR ASEGURADO\nmas texto\n"
    assert metadatos.ExtractorMetadatos().detectarTipo(nuevo)["valor"] == "Endoso de aumento de valor"


# ------------------------------------------------------------------- Fechas junto a las firmas

def test_fecha_al_final_cerca_de_la_firma():
    primera = "ACTA DE ENTREGA RECEPCIÓN PROVISIONAL\ncontenido sin fecha en el encabezado\n"
    ultima = ("...texto final del acta.\nPara constancia firman las partes.\n"
              "Ambuquí, 25 de mayo de 2021\nIng. Ramiro Tapia\nCONTRATISTA\n")
    m = _extractor().extraerMetadatos(primera, texto_final=ultima)
    assert m["fecha"]["valor"] == "2021-05-25"
    assert m["fecha"]["confianza"] == "media" and m["fecha"]["ubicacion"] == "final"


def test_fecha_en_letras_a_los_dias_del_mes():
    ultima = ("Dado y firmado en la parroquia de Ambuquí, a los quince (15) días del mes de marzo "
              "del año dos mil veintiuno.\nf) Presidente\n")
    f = _extractor().extraerFechaFinal(ultima)
    assert f["valor"] == "2021-03-15" and f["confianza"] == "media"
    f2 = _extractor().extraerFechaFinal("a los treinta y un días del mes de diciembre de 2020\n")
    assert f2["valor"] == "2020-12-31"


def test_fecha_del_encabezado_gana_a_la_del_final():
    primera = "OFICIO Nro. GADMI-DPL-2020-0123-O\nIbarra, 15 de marzo de 2020\ncuerpo\n"
    ultima = "Atentamente,\nIbarra, 20 de marzo de 2020\n"
    m = _extractor().extraerMetadatos(primera, texto_final=ultima)
    assert m["fecha"]["valor"] == "2020-03-15" and m["fecha"]["confianza"] == "alta"


def test_numeros_en_letras():
    from extraccion.metadatos import _numeroEnLetras
    assert _numeroEnLetras("quince") == 15
    assert _numeroEnLetras("veintiún") == 21
    assert _numeroEnLetras("dos mil veintiuno") == 2021
    assert _numeroEnLetras("mil novecientos noventa y nueve") == 1999
    assert _numeroEnLetras("banana") is None


def test_fecha_en_el_titulo_del_acta():
    texto = ("GOBIERNO AUTÓNOMO DESCENTRALIZADO\nACTA No 010-GAD.P. R AMBUQUI\n"
             "SESION EXTRAORDINARIA GAD. P.R. AMBUQUI DEL 24 DE OCTUBRE DEL 2023\n"
             "En la parroquia Ambuquí, previa Convocatoria con fecha 23 de octubre del 2023;\n")
    m = _extractor().extraerMetadatos(texto)
    assert m["fecha"]["valor"] == "2023-10-24" and m["fecha"]["confianza"] == "alta"
