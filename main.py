"""Linea de comandos de las Fases 1-3: OCR, metadatos y segmentacion.

Uso:
    python main.py <archivo.pdf> [--metadatos] [--segmentar]
    python main.py salida/fase1/<nombre>_ocr_resultados.json   (solo segmenta)
    python main.py <pdf o carpeta> [<pdf o carpeta> ...] --lote [--nombre NOMBRE]   (Fase 4)

Comprueba de punta a punta: renderizado a 300 dpi, OSD, deskew, limpieza,
binarizacion adaptativa, OCR spa con reintentos y PDF de salida buscable.
Con --metadatos tambien muestra tipo/numero/fecha detectados por pagina.
El PDF original nunca se modifica.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from config.cargador import cargarConfig
from ocr.procesador import procesarDocumento
from utilidades.comunes import configurar_log, resolver_ruta


def procesar_pdf_fase1(ruta_pdf: Path, config: dict, log) -> dict:
    """Procesa un PDF completo: guarda el PDF buscable y un JSON con el texto
    y la confianza de cada pagina en salida/fase1/."""
    carpeta = resolver_ruta(config.get("salida", {}).get("carpeta", "salida")) / "fase1"
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{ruta_pdf.stem}_ocr.pdf"
    paginas = procesarDocumento(ruta_pdf, destino, config, log)
    detalle = [p.a_dict() for p in paginas]
    resumen_json = carpeta / f"{ruta_pdf.stem}_ocr_resultados.json"
    with open(resumen_json, "w", encoding="utf-8") as f:
        json.dump({"archivo_origen": ruta_pdf.name, "paginas": detalle},
                  f, ensure_ascii=False, indent=2)
    return {"archivo_entrada": str(ruta_pdf), "archivo_salida": str(destino),
            "detalles_json": str(resumen_json), "paginas": detalle}


def segmentar_y_guardar(nombre: str, paginas: list[dict], config: dict, log) -> Path:
    """Fase 3: agrupa las paginas en documentos y guarda salida/fase3/<nombre>_segmentos.json."""
    from segmentacion.segmentador import segmentarResultadosOcr

    documentos, evaluaciones = segmentarResultadosOcr(paginas)
    carpeta = resolver_ruta(config.get("salida", {}).get("carpeta", "salida")) / "fase3"
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{nombre}_segmentos.json"
    with open(destino, "w", encoding="utf-8") as f:
        json.dump({"archivo_origen": nombre,
                   "documentos": [d.a_dict() for d in documentos],
                   "evaluacion_paginas": [e.__dict__ for e in evaluaciones]},
                  f, ensure_ascii=False, indent=2)
    log.info("Segmentacion: %d documento(s), %d para revision",
             len(documentos), sum(d.requiere_revision for d in documentos))
    for d in documentos:
        m = d.metadatos
        log.info("  pags %-8s %-9s %-24s %-10s %s", d.rango, m["tipo"]["valor"] or "Otro",
                 m["numero"]["valor"] or "SIN_NUMERO", m["fecha"]["valor"] or "SIN_FECHA",
                 ("REVISAR: " + "; ".join(d.motivos)) if d.requiere_revision else "OK")
    log.info("Detalle: %s", destino)
    return destino


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Archivador digital - OCR, extraccion y segmentacion (Fases 1-3)")
    parser.add_argument("entradas", nargs="+",
                        help="PDF(s) o carpeta(s) de entrada; o un *_ocr_resultados.json "
                             "ya generado (para segmentar sin repetir el OCR)")
    parser.add_argument("--lote", action="store_true",
                        help="Fase 4: procesar todo y generar un PDF por documento + indice.xlsx")
    parser.add_argument("--nombre", default=None, help="nombre del lote (carpeta en salida/)")
    parser.add_argument("--metadatos", action="store_true",
                        help="mostrar tipo/numero/fecha detectados por pagina (Fase 2)")
    parser.add_argument("--segmentar", action="store_true",
                        help="separar los documentos del PDF (Fase 3)")
    args = parser.parse_args(sys.argv[1:] if argv is None else argv)
    config = cargarConfig()
    log = configurar_log(resolver_ruta(config.get("log", {}).get("carpeta", "logs")),
                         nivel=str(config.get("log", {}).get("nivel", "INFO")))
    if args.lote:
        from salida.lote import procesarLote
        resultado = procesarLote(args.entradas, config, nombre_lote=args.nombre, log=log)
        print(f"\nResultados en: {resultado['carpeta']}")
        return 0 if not resultado["errores"] else 3
    ruta_pdf = Path(args.entradas[0])
    if not ruta_pdf.exists():
        log.error("No existe el archivo: %s", ruta_pdf)
        return 1
    if ruta_pdf.suffix.lower() == ".json":
        with open(ruta_pdf, encoding="utf-8") as f:
            datos = json.load(f)
        nombre = Path(datos["archivo_origen"]).stem
        segmentar_y_guardar(nombre, datos["paginas"], config, log)
        return 0
    log.info("Fase 1 - procesando: %s", ruta_pdf)
    try:
        resultado = procesar_pdf_fase1(ruta_pdf, config, log)
    except Exception as e:
        log.error("No se pudo procesar %s: %s", ruta_pdf.name, e)
        return 2
    paginas_ocr = [p for p in resultado["paginas"] if p["fuente"] == "ocr"]
    paginas_digital = [p for p in resultado["paginas"] if p["fuente"] == "texto_digital"]
    conf = sum(p["confianza_media"] for p in paginas_ocr) / max(len(paginas_ocr), 1)
    log.info("Listo: %s", resultado["archivo_salida"])
    log.info("paginas OCR=%d, texto digital=%d, confianza media OCR=%.1f%%",
             len(paginas_ocr), len(paginas_digital), conf)
    if args.metadatos:
        from extraccion.metadatos import ExtractorMetadatos
        extractor = ExtractorMetadatos()
        for p in resultado["paginas"]:
            m = extractor.extraerMetadatos(p["texto"])
            log.info("pag %d -> tipo=%s numero=%s fecha=%s revision=%s",
                     p["pagina_origen"] + 1, m["tipo"]["valor"], m["numero"]["valor"],
                     m["fecha"]["valor"], m["requiere_revision"])
    if args.segmentar:
        segmentar_y_guardar(ruta_pdf.stem, resultado["paginas"], config, log)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
