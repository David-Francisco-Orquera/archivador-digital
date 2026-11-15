"""Procesamiento OCR de un PDF completo (reutilizable por todas las fases).

Para cada pagina decide:
- texto digital valido  -> se usa tal cual y la pagina se copia intacta;
- escaneo (o escaneo con una capa OCR previa invisible, p.ej. Adobe Scan)
  -> pipeline completo: rotacion OSD, deskew, limpieza, OCR con reintentos.

La salida es UN PDF buscable con todas las paginas (mismo orden que el
original) y la lista de resultados por pagina (texto, confianza, etc.).
Las fases siguientes cortan ese PDF buscable por rangos de paginas, asi que
nunca hace falta repetir el OCR ni guardar imagenes en memoria.
El PDF original NUNCA se modifica.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable

import pymupdf as fitz

from ocr import preprocesado
from ocr.motor_ocr import MotorOCR
from salida.pdf_capa_texto import GeneradorPDFCapaTexto


@dataclass
class ResultadoPagina:
    pagina_origen: int                 # indice 0-based en el PDF original
    fuente: str                        # "texto_digital" | "ocr" | "error"
    texto: str = ""
    confianza_media: float = 0.0
    psm_usado: int | None = None
    variante: str = ""
    reintento: bool = False
    rotacion_aplicada: int = 0
    inclinacion_corregida: float = 0.0
    baja_confianza: bool = False
    error: str = ""

    def a_dict(self) -> dict:
        return asdict(self)


class CanceladoPorUsuario(Exception):
    """Se lanza cuando el usuario pide cancelar el procesamiento."""


def _tieneTextoDigitalValido(pagina: "fitz.Page", config: dict) -> tuple[bool, str]:
    """Devuelve (valido, texto). Texto invisible (capa OCR previa) no cuenta
    como digital si config pide rehacer el OCR."""
    texto = pagina.get_text("text") or ""
    min_car = int(config.get("texto_digital_valido", {}).get("min_caracteres", 30))
    if len(texto.strip()) < min_car:
        return False, texto
    if config.get("texto_digital_valido", {}).get("rehacer_ocr_capa_invisible", True):
        try:
            tipos = [s.get("type") for s in pagina.get_texttrace()]
        except Exception:
            tipos = []
        visibles = sum(1 for t in tipos if t != 3)
        if tipos and visibles == 0:
            return False, texto  # solo hay una capa OCR previa invisible
    return True, texto


def procesarPagina(pagina: "fitz.Page", indice: int, config: dict, motor: MotorOCR,
                   generador: GeneradorPDFCapaTexto, doc_origen: "fitz.Document") -> ResultadoPagina:
    """Procesa UNA pagina y la agrega al PDF buscable de salida."""
    valido, texto_digital = _tieneTextoDigitalValido(pagina, config)
    if valido:
        generador.agregarPaginaOriginal(doc_origen, indice)
        return ResultadoPagina(pagina_origen=indice, fuente="texto_digital",
                               texto=texto_digital, confianza_media=100.0)

    dpi = int(config.get("dpi_renderizado", 300))
    dpi = max(int(config.get("dpi_minimo", 300)), min(dpi, int(config.get("dpi_maximo", 400))))
    pre = config.get("preprocesado", {})
    res = ResultadoPagina(pagina_origen=indice, fuente="ocr")

    color = preprocesado.rasterizarPagina(pagina, dpi, color=True)
    gris = preprocesado.a_gris(color)
    if pre.get("rotacion_osd", True):
        rot = preprocesado.detectarRotacionOSD(gris)
        if rot and pre.get("verificar_rotacion", True):
            # OSD se equivoca en paginas con poco texto o texto tenue: solo se
            # gira si el OCR de la pagina girada es claramente mejor.
            sin_girar = motor.ocrPagina(gris).confianza_media
            girada = motor.ocrPagina(preprocesado.aplicarRotacion(gris, rot)).confianza_media
            if girada < sin_girar + 5:
                rot = 0
        if rot:
            gris = preprocesado.aplicarRotacion(gris, rot)
            color = preprocesado.aplicarRotacion(color, rot)
            res.rotacion_aplicada = rot
    if pre.get("deskew", True):
        angulo = preprocesado.medirInclinacion(
            gris, limite=float(pre.get("limite_inclinacion_grados", 10)))
        if angulo:
            gris = preprocesado.corregirDeskew(gris, angulo)
            color = preprocesado.corregirDeskew(color, angulo)
            res.inclinacion_corregida = angulo

    principal = gris
    if pre.get("eliminar_ruido", True):
        principal = preprocesado.eliminarRuido(principal)
    if pre.get("binarizacion_adaptativa", True):
        principal = preprocesado.binarizacionAdaptativa(principal)
    # variante para reintentos: gris sin binarizar (Tesseract binariza por su cuenta)
    variantes = {"gris": gris} if principal is not gris else {}

    ocr = motor.ocrMejorConfirmado(principal, psm_inicial=int(config.get("psm_inicial", 3)),
                                   variantes=variantes)
    generador.agregarPaginaOcr(color, ocr.palabras, dpi,
                               calidad_jpeg=int(config.get("salida", {}).get("calidad_jpeg", 80)))
    res.texto = ocr.texto
    res.confianza_media = round(ocr.confianza_media, 1)
    res.psm_usado = ocr.psm_usado
    res.variante = ocr.variante
    res.reintento = ocr.reintento
    res.baja_confianza = ocr.confianza_media < float(config.get("confianza_minima_pagina", 60))
    return res


def procesarDocumento(ruta_pdf: Path, destino_pdf: Path, config: dict, log,
                      progreso: Callable[[int, int], None] | None = None,
                      cancelado: Callable[[], bool] | None = None) -> list[ResultadoPagina]:
    """OCR de todo el PDF -> guarda `destino_pdf` (buscable) y devuelve los
    resultados por pagina. Una pagina que falla no detiene el documento: se
    copia la original y se marca con fuente="error"."""
    motor = MotorOCR(config)
    doc = fitz.open(str(ruta_pdf))
    if doc.needs_pass:
        doc.close()
        raise ValueError("El PDF esta protegido con contrasena")
    generador = GeneradorPDFCapaTexto()
    resultados: list[ResultadoPagina] = []
    total = doc.page_count
    try:
        for i in range(total):
            if cancelado and cancelado():
                raise CanceladoPorUsuario()
            try:
                r = procesarPagina(doc[i], i, config, motor, generador, doc)
            except CanceladoPorUsuario:
                raise
            except Exception as e:  # pagina ilegible: se conserva y se marca
                log.exception("pagina %d: error de OCR", i + 1)
                generador.agregarPaginaOriginal(doc, i)
                r = ResultadoPagina(pagina_origen=i, fuente="error", baja_confianza=True,
                                    error=f"{type(e).__name__}: {e}")
            resultados.append(r)
            _registrar(log, r)
            if progreso:
                progreso(i + 1, total)
        generador.guardar(destino_pdf)
    finally:
        generador.cerrar()
        doc.close()
    return resultados


def _registrar(log, r: ResultadoPagina) -> None:
    n = r.pagina_origen + 1
    if r.fuente == "texto_digital":
        log.info("pagina %d: texto digital valido (%d caracteres), sin OCR", n, len(r.texto.strip()))
        return
    if r.fuente == "error":
        return
    extras = []
    if r.rotacion_aplicada:
        extras.append(f"rotada {r.rotacion_aplicada} grados")
    if r.inclinacion_corregida:
        extras.append(f"deskew {r.inclinacion_corregida:+.2f} grados")
    if r.reintento:
        extras.append(f"reintento ganador: {r.variante}")
    log.info("pagina %d: OCR psm=%s conf=%.1f%% %s", n, r.psm_usado, r.confianza_media,
             ("(" + ", ".join(extras) + ")") if extras else "")
    if r.baja_confianza:
        log.warning("pagina %d: confianza BAJA (%.1f%%) - marcada para revision",
                    n, r.confianza_media)
