"""Pruebas de la Fase 4: PDFs individuales + indice Excel (procesamiento por lote).

Se usan PDFs con texto digital para que las pruebas sean rapidas (sin OCR);
el camino con OCR ya esta cubierto en test_fase1.py.
"""
from __future__ import annotations

import json
import logging
from pathlib import Path

import openpyxl
import pymupdf as fitz
import pytest

from config.cargador import cargarConfig
from salida.lote import confianzaGlobal, listarPdfs, procesarLote

PAGINAS = [
    "Documento sin encabezado reconocible, solo texto suelto del archivo.",
    "OFICIO Nro. IMI-OC-2021-00098-O\nIbarra, 20 de abril de 2021\nAsunto: Documentos\n"
    "Señor\nJuan García\nDe mi consideración:\nTexto del oficio con suficiente contenido.",
    "OFICIO Nro. IMI-OC-2021-00098-O\nIbarra, 20 de abril de 2021\n"
    "continuación del oficio y firma del responsable del área.",
    "MEMORANDO Nro. IMI-OC-2021-00732-M\nIbarra, 14 de abril de 2021\nPARA: Director\n"
    "ASUNTO: Designación\nTexto del memorando con contenido suficiente.",
    "Anexo: planilla de avance de obra con valores y firmas del fiscalizador.",
]


def _pdf(ruta: Path, paginas: list[str]) -> Path:
    doc = fitz.open()
    for texto in paginas:
        pagina = doc.new_page()
        pagina.insert_textbox(fitz.Rect(60, 60, 550, 780), texto, fontsize=11)
    doc.save(ruta)
    doc.close()
    return ruta


@pytest.fixture
def config(tmp_path):
    c = cargarConfig()
    c["salida"] = dict(c.get("salida", {}), carpeta=str(tmp_path / "salida"))
    return c


def test_lote_genera_documentos_indice_y_log(tmp_path, config):
    entrada = tmp_path / "entrada"
    entrada.mkdir()
    origen = _pdf(entrada / "escaneo grande.pdf", PAGINAS)
    original = origen.read_bytes()
    (entrada / "roto.pdf").write_bytes(b"esto no es un pdf")

    r = procesarLote([entrada], config, nombre_lote="lote prueba", log=logging.getLogger("t4"))
    carpeta: Path = r["carpeta"]
    assert origen.read_bytes() == original  # el original no se toca

    ok = sorted(p.name for p in (carpeta / "documentos").iterdir())
    rev = sorted(p.name for p in (carpeta / "revision_manual").iterdir())
    assert ok == ["2021-04-14_Memorando_IMI-OC-2021-00732-M.pdf",
                  "2021-04-20_Oficio_IMI-OC-2021-00098-O.pdf"]
    assert rev == ["SIN_FECHA_Otro_SIN_NUMERO.pdf"]

    oficio = fitz.open(carpeta / "documentos" / ok[1])
    assert oficio.page_count == 2  # la pagina 2 repite el encabezado de Quipux
    assert oficio[0].search_for("IMI-OC-2021-00098-O")  # buscable
    oficio.close()
    memo = fitz.open(carpeta / "documentos" / ok[0])
    assert memo.page_count == 2  # memorando + anexo
    memo.close()

    wb = openpyxl.load_workbook(carpeta / "indice.xlsx")
    filas = list(wb["Indice"].iter_rows(values_only=True))
    assert filas[0][:8] == ("Archivo generado", "Tipo", "Número", "Fecha", "PDF de origen",
                            "Páginas de origen", "Confianza", "Estado")
    assert len(filas) == 4
    por_archivo = {f[0]: f for f in filas[1:]}
    assert por_archivo[ok[1]][1:8] == ("Oficio", "IMI-OC-2021-00098-O", "2021-04-20",
                                       "escaneo grande.pdf", "2-3", "alta", "OK")
    assert por_archivo[rev[0]][7] == "pendiente"
    errores = list(wb["Errores"].iter_rows(values_only=True))
    assert len(errores) == 2 and "roto.pdf" in errores[1][0]

    assert (carpeta / "log.txt").read_text(encoding="utf-8").count("ERROR") >= 1
    datos = json.loads((carpeta / "lote.json").read_text(encoding="utf-8"))
    estados = {a["archivo"]: a["estado"] for a in datos["archivos"]}
    assert estados == {"escaneo grande.pdf": "requiere revisión", "roto.pdf": "error"}


def test_nombres_repetidos_no_se_sobrescriben(tmp_path, config):
    a = _pdf(tmp_path / "copia1.pdf", [PAGINAS[3]])
    b = _pdf(tmp_path / "copia2.pdf", [PAGINAS[3]])
    r = procesarLote([a, b], config, nombre_lote="copias", log=logging.getLogger("t4"))
    nombres = sorted(p.name for p in (r["carpeta"] / "documentos").iterdir())
    assert nombres == ["2021-04-14_Memorando_IMI-OC-2021-00732-M.pdf",
                       "2021-04-14_Memorando_IMI-OC-2021-00732-M_(2).pdf"]


def test_lote_con_mismo_nombre_crea_carpeta_nueva(tmp_path, config):
    pdf = _pdf(tmp_path / "a.pdf", PAGINAS[:1])
    r1 = procesarLote([pdf], config, nombre_lote="mismo", log=logging.getLogger("t4"))
    r2 = procesarLote([pdf], config, nombre_lote="mismo", log=logging.getLogger("t4"))
    assert r1["carpeta"] != r2["carpeta"] and r2["carpeta"].name == "mismo_(2)"


def test_listar_pdfs_de_carpetas_y_subcarpetas(tmp_path):
    (tmp_path / "sub").mkdir()
    a = _pdf(tmp_path / "a.pdf", ["x" * 40])
    b = _pdf(tmp_path / "sub" / "B.PDF", ["y" * 40])
    (tmp_path / "nota.txt").write_text("no")
    assert listarPdfs([tmp_path, a]) == [a, b]


def test_confianza_global_es_la_del_dato_mas_debil():
    m = {"tipo": {"valor": "Oficio", "confianza": "alta"},
         "numero": {"valor": "X", "confianza": "media"},
         "fecha": {"valor": None, "confianza": "baja"}}
    assert confianzaGlobal(m) == "baja"
    m["fecha"] = {"valor": "2021-01-01", "confianza": "alta"}
    assert confianzaGlobal(m) == "media"
