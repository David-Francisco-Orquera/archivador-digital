"""Diagnostico del equipo (Fase 7): comprueba que el Archivador puede
funcionar en la computadora donde se abrio (por ejemplo, desde la USB en un
equipo institucional sin permisos de administrador).

Uso:  Archivador.exe --diagnostico      (o: python archivador.pyw --diagnostico)
Resultado en logs/diagnostico.txt.
"""
from __future__ import annotations

import datetime as _dt
import platform
import sys
import tempfile
import traceback
from pathlib import Path

from utilidades.comunes import carpeta_base, resolver_ruta


def ejecutarDiagnostico() -> tuple[bool, str]:
    lineas: list[str] = []
    ok = True

    def comprobar(nombre: str, funcion):
        nonlocal ok
        try:
            detalle = funcion()
            lineas.append(f"[OK]    {nombre}: {detalle}")
        except Exception as e:  # noqa: BLE001
            ok = False
            lineas.append(f"[FALLA] {nombre}: {type(e).__name__}: {e}")
            lineas.append("        " + traceback.format_exc().strip().replace("\n", "\n        "))

    lineas.append(f"Diagnóstico del Archivador - {_dt.datetime.now():%Y-%m-%d %H:%M:%S}")
    lineas.append(f"Equipo: {platform.platform()} | Python {platform.python_version()} | "
                  f"empaquetado: {'sí' if getattr(sys, 'frozen', False) else 'no'}")
    lineas.append(f"Carpeta de la aplicación: {carpeta_base()}")
    lineas.append("")

    def escritura():
        prueba = carpeta_base() / "logs" / "_prueba_escritura.tmp"
        prueba.parent.mkdir(parents=True, exist_ok=True)
        prueba.write_text("ok", encoding="utf-8")
        prueba.unlink()
        return "se puede escribir en la carpeta de la aplicación (logs, salida, datos)"

    def configuracion():
        from config.cargador import cargarConfig
        c = cargarConfig()
        return f"config/config.json leído (idioma {c['idioma_ocr']}, {c['dpi_renderizado']} dpi)"

    def tesseract():
        import pytesseract
        from ocr.motor_ocr import MotorOCR
        from config.cargador import cargarConfig
        motor = MotorOCR(cargarConfig())
        idiomas = pytesseract.get_languages(config="")
        faltan = {"spa", "osd"} - set(idiomas)
        if faltan:
            raise RuntimeError(f"faltan idiomas en tessdata: {', '.join(sorted(faltan))}")
        if not Path(motor.ruta_tesseract).resolve().is_relative_to(carpeta_base().resolve()):
            raise RuntimeError(f"se está usando un Tesseract externo ({motor.ruta_tesseract}), "
                               "no el incluido en la carpeta de la aplicación")
        return f"{motor.ruta_tesseract} v{pytesseract.get_tesseract_version()} idiomas={sorted(idiomas)}"

    def ocr_de_prueba():
        import numpy as np
        from PIL import Image, ImageDraw, ImageFont
        from config.cargador import cargarConfig
        from ocr.motor_ocr import MotorOCR
        lienzo = Image.new("L", (1400, 300), 255)
        try:
            fuente = ImageFont.truetype("arial.ttf", 40)
        except OSError:
            fuente = ImageFont.load_default()
        ImageDraw.Draw(lienzo).text((40, 100), "Oficio Nro. IMI-OC-2021-00098-O Ibarra", font=fuente, fill=0)
        r = MotorOCR(cargarConfig()).ocrPagina(np.array(lienzo))
        if "IMI-OC-2021-00098" not in r.texto:
            raise RuntimeError(f"el OCR no leyó el texto de prueba (leyó: {r.texto!r})")
        return f"texto leído correctamente (confianza {r.confianza_media:.0f}%)"

    def pdf():
        import pymupdf as fitz
        with tempfile.TemporaryDirectory(dir=resolver_ruta("logs")) as tmp:
            ruta = Path(tmp) / "prueba.pdf"
            doc = fitz.open()
            doc.new_page().insert_text((72, 72), "prueba", render_mode=3)
            doc.save(ruta)
            doc.close()
            assert fitz.open(ruta)[0].search_for("prueba")
        return f"PyMuPDF {fitz.VersionBind} crea PDF buscables"

    def excel():
        import openpyxl
        return f"openpyxl {openpyxl.__version__}"

    def siete_zip():
        from salida.quipux import ruta_7zip
        from utilidades.sin_consola import ejecutar
        exe = ruta_7zip()
        if exe is None:
            raise RuntimeError("no está la carpeta 7zip (sin ella no se pueden abrir RAR en la pantalla 10)")
        if getattr(sys, "frozen", False) and not exe.resolve().is_relative_to(carpeta_base().resolve()):
            raise RuntimeError(f"se está usando un 7-Zip externo ({exe}), no el incluido")
        r = ejecutar([str(exe), "i"], timeout=60)
        if b"Rar" not in r.stdout:
            raise RuntimeError("7-Zip no puede abrir RAR (falta 7z.dll)")
        return f"{exe} abre RAR, ZIP y 7z"

    comprobar("Permisos de escritura", escritura)
    comprobar("Configuración", configuracion)
    comprobar("Tesseract incluido", tesseract)
    comprobar("OCR de prueba", ocr_de_prueba)
    comprobar("PDF", pdf)
    comprobar("Excel", excel)
    comprobar("7-Zip incluido (para RAR)", siete_zip)
    lineas.append("")
    lineas.append("RESULTADO: " + ("TODO CORRECTO, el programa puede usarse en este equipo."
                                   if ok else "HAY PROBLEMAS, ver las líneas [FALLA]."))
    texto = "\n".join(lineas)
    destino = resolver_ruta("logs") / "diagnostico.txt"
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(texto, encoding="utf-8")
    return ok, texto
