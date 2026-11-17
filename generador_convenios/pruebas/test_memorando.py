"""Memorando de entrega -> DTC de la carpeta (datos ficticios)."""
from __future__ import annotations

import sys
from pathlib import Path

import docx

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))

from conv.memorando import _completar_inicios, buscar, filas_desde_lineas, leer_memorando  # noqa: E402

LINEAS = [
    ("Memorando Nro. IMI-OP-2026-00001-M", False),
    ("No. No. CC CALLE", False),
    ("PARROQUIA SAGRARIO", False),
    ("CALLE PUBLICA 3", True),
    ("PASAJE SIN NOMBRE 2", False),
    ("PARROQUIA GUAYAQUIL DE ALPACHACA", False),
    ("CALLE GUAYAS, ENTRE LA AVENIDA MONSEÑOR", True),
    ("LEONIDAS PROAÑO", False),
    ("CALLE SANTA ISABEL ENTRE GUAYAS Y EL ORO", True),
    ("Dirección: García Moreno 6-31", False),
]


def test_filas_del_memorando():
    filas = filas_desde_lineas(LINEAS)
    assert [f["calle"] for f in filas] == ["CALLE PUBLICA 3", "PASAJE SIN NOMBRE 2",
                                          "CALLE GUAYAS, ENTRE LA AVENIDA MONSEÑOR LEONIDAS PROAÑO",
                                          "CALLE SANTA ISABEL ENTRE GUAYAS Y EL ORO"]
    assert [f["resaltada"] for f in filas] == [True, False, True, True]
    assert filas[0]["parroquia"] == "SAGRARIO" and filas[3]["parroquia"] == "GUAYAQUIL DE ALPACHACA"


def test_rayas_de_la_tabla_mandan():
    # "LAGUNA ..." parece fila nueva, pero sin raya en medio es la segunda línea de la anterior
    lineas = [("CALLE", False, None), ("PARROQUIA LA DOLOROSA", False, True),
              ("PASAJE S/N DESDE LAGUNA LA DOLOROSA HASTA LA", False, True), ("LAGUNA YAHUARCOCHA", False, False)]
    filas = filas_desde_lineas(lineas)
    assert [f["calle"] for f in filas] == ["PASAJE S/N DESDE LAGUNA LA DOLOROSA HASTA LA LAGUNA YAHUARCOCHA"]


def test_completa_letra_comida_por_la_raya():
    r = _completar_inicios([("ASAJE SIN NOMBRE 2 DESDE CAMILO POMPEYO", False), ("UZMAN HASTA TOPE", False),
                            ("CALLE CAMILO POMPEYO GUZMAN", False), ("CALI LAS ROSAS", False)])
    assert [t for t, _ in r] == ["PASAJE SIN NOMBRE 2 DESDE CAMILO POMPEYO", "GUZMAN HASTA TOPE",
                                 "CALLE CAMILO POMPEYO GUZMAN", "CALLE LAS ROSAS"]


def _docx(ruta: Path, texto: str = "x"):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = docx.Document()
    d.add_paragraph(texto)
    d.save(str(ruta))


def test_busca_el_dtc_de_cada_calle(tmp_path):
    c = tmp_path / "expedientes"
    _docx(c / "SAGRARIO" / "23 CALLE PUBLICA 3" / "DTC CALLE PUBLICA 3.docx")
    _docx(c / "SAGRARIO" / "23 CALLE PUBLICA 3" / "INFORME DE VIABILIDAD.docx")
    _docx(c / "SAGRARIO" / "24 CALLE PUBLICA 2" / "DTC CALLE PUBLICA 2.docx")
    _docx(c / "SAGRARIO" / "PASAJE SIN NOMBRE 2" / "DTC.docx")
    _docx(c / "ALPACHACA" / "DTC_Calle_Santa_Isabel_entre_Guayas_y_El_Oro.docx")
    _docx(c / "ALPACHACA" / "DTC_Calle_Santa_Isabel_entre_Manabi_y_Guayas.docx")
    _docx(c / "ALPACHACA" / "~$DTC_Calle_Santa_Isabel_entre_Guayas_y_El_Oro.docx")
    filas = [{"calle": "CALLE PUBLICA 3", "parroquia": "SAGRARIO"},
             {"calle": "PASAJE SIN NOMBRE 2", "parroquia": "SAGRARIO"},
             {"calle": "CALLE SANTA ISABEL ENTRE GUAYAS Y EL ORO", "parroquia": "GUAYAQUIL DE ALPACHACA"},
             {"calle": "CALLE TUSTUN", "parroquia": "SAGRARIO"}]
    r = buscar(c, filas)
    assert Path(r[0]["dtc"]).parent.name == "23 CALLE PUBLICA 3"
    assert Path(r[0]["informe"]).name == "INFORME DE VIABILIDAD.docx"
    assert Path(r[1]["dtc"]).parent.name == "PASAJE SIN NOMBRE 2"
    assert Path(r[2]["dtc"]).name == "DTC_Calle_Santa_Isabel_entre_Guayas_y_El_Oro.docx"
    assert r[3]["dtc"] == ""
    # con la vía escrita en el DTC se decide entre dos nombres iguales
    _docx(c / "OTRA" / "DTC 1.docx")
    _docx(c / "OTRA" / "DTC 2.docx")
    vias = {"DTC 1.docx": "CALLE TUSTUN", "DTC 2.docx": "CALLE ZAMORA"}
    r = buscar(c, [{"calle": "CALLE TUSTUN", "parroquia": ""}], via_de=lambda f: vias.get(f.name, ""))
    assert Path(r[0]["dtc"]).name == "DTC 1.docx"


def test_memorando_formato_no_admitido():
    import pytest
    with pytest.raises(ValueError):
        leer_memorando("memo.docx", b"")
