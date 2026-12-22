"""Separar y nombrar: números «NNN-SIGLAS-AAAA» y fechas «a los 10 días de mayo de 2022»
(revisión 2026-12-22, error 6). Antes salían SIN_NUMERO / SIN_FECHA."""
from __future__ import annotations

from extraccion.metadatos import extraerMetadatos


def _m(texto):
    r = extraerMetadatos(texto)
    return r["numero"]["valor"], r["fecha"]["valor"]


def test_oficio_de_gad_parroquial():
    n, f = _m("GAD PARROQUIAL RURAL LA CAROLINA\nOficio Nro. 062-GADPRLC-2023\n"
              "La Carolina, 12 de febrero de 2023\nSeñor Alcalde\n"
              "En atencion al Memorando Nro. PCIS-2022-01161-M del 19 de agosto de 2022")
    assert n == "062-GADPRLC-2023" and f == "2023-02-12"


def test_contrato_con_varias_siglas():
    n, _ = _m("CONTRATO DE EJECUCION DE OBRA Nro. 001-MCO-GADPRLC-2023\n"
              "En el marco del Convenio Nro. 89-PSM-2022 suscrito el 10 de mayo de 2022\n"
              "Ibarra, 15 de marzo de 2023")
    assert n == "001-MCO-GADPRLC-2023"


def test_convenio_con_su_numero_y_fecha_en_letras():
    n, f = _m("CONVENIO DE COOPERACION INTERINSTITUCIONAL Nro. 89-PSM-2022\n"
              "ENTRE EL GAD MUNICIPAL DE IBARRA Y EL GAD PARROQUIAL\n"
              "En Ibarra, a los 10 dias de mayo de 2022 comparecen")
    assert n == "89-PSM-2022" and f == "2022-05-10"
    _, f = _m("CONVENIO Nro. 029-GPI-PS-2023\nEn la ciudad de Ibarra, a los quince días del mes de "
              "marzo de dos mil veintitrés, comparecen")
    assert f == "2023-03-15"


def test_lo_de_antes_sigue_igual():
    assert _m("MEMORANDO Nro. GADMI-DF-2022-0456-M\nIbarra, 3 de junio de 2022")[0] == "GADMI-DF-2022-0456-M"
    assert _m("Oficio Nro. 045-2020\nIbarra, 3 de junio de 2020")[0] == "045-2020"
    assert _m("Oficio Nro. 012-2021-ERTC-AMB\nIbarra, 3 de junio de 2021")[0] == "012-2021-ERTC-AMB"
    # un número citado en el cuerpo no se toma como propio
    n, _ = _m("Oficio s/n\nIbarra, 3 de junio de 2023\nEn atencion al Oficio Nro. 062-GADPRLC-2023 informo")
    assert n is None
