"""Motor OCR: Tesseract portable via pytesseract, con calidad configurada.

- Idioma spa (desde config -> "idioma_ocr").
- Si la confianza media es menor que `confianza_umbral_reintento`, reintenta
  con otros PSM de `psm_reintento` (y con las variantes de imagen que le pase
  el llamador) y conserva el mejor resultado.
- Guarda las cajas de cada palabra para construir la capa de texto invisible
  sin volver a ejecutar el OCR.
"""
from __future__ import annotations

import os
import shutil
from dataclasses import dataclass, field

import numpy as np
import pytesseract
from PIL import Image

from utilidades.comunes import carpeta_base


def extraer_config(psm: int) -> str:
    """Config de tesseract por llamada: modo de segmentacion de pagina."""
    return f"--psm {int(psm)}"


@dataclass
class ResultadoOCR:
    texto: str = ""
    confianza_media: float = 0.0
    psm_usado: int = 3
    variante: str = ""            # nombre de la variante de imagen ganadora
    rotacion_aplicada: int = 0    # grados (horario) aplicados por OSD
    reintento: bool = False       # True si el ganador salio de un reintento
    palabras: list[dict] = field(default_factory=list)  # cajas en px de la imagen


class MotorOCR:
    def __init__(self, config: dict):
        config = config or {}
        self.idioma = str(config.get("idioma_ocr", "spa"))
        self.umbral_reintento = float(config.get("confianza_umbral_reintento", 80))
        self.psms_reintento = [int(p) for p in config.get("psm_reintento", [3, 6, 4])]
        self.ruta_tesseract = _localizar_tesseract()
        pytesseract.pytesseract.tesseract_cmd = self.ruta_tesseract

    # ------------------------- API principal -------------------------
    def ocrPagina(self, imagen: np.ndarray, psm: int = 3) -> ResultadoOCR:
        """Ejecuta OCR en una imagen (numpy uint8 2D, ya preprocesada)."""
        datos = pytesseract.image_to_data(
            Image.fromarray(imagen), lang=self.idioma, config=extraer_config(psm),
            output_type=pytesseract.Output.DICT)
        resultado = ResultadoOCR(psm_usado=psm)
        confs: list[float] = []
        lineas: list[list] = []
        for i, texto in enumerate(datos["text"]):
            if texto is None or str(texto).strip() == "":
                continue
            try:
                c = float(datos["conf"][i])
            except (TypeError, ValueError):
                continue
            if c < 0:  # Tesseract usa -1 en contenedores, no palabras
                continue
            confs.append(c)
            resultado.palabras.append({
                "text": str(texto), "conf": c,
                "left": int(datos["left"][i]), "top": int(datos["top"][i]),
                "width": int(datos["width"][i]), "height": int(datos["height"][i]),
            })
            clave = (datos["block_num"][i], datos["par_num"][i], datos["line_num"][i])
            if not lineas or lineas[-1][0] != clave:
                lineas.append([clave, str(texto)])
            else:
                lineas[-1].append(str(texto))
        if confs:
            resultado.confianza_media = float(sum(confs) / len(confs))
            # texto por LINEAS (preserva el orden de lectura real del documento)
            resultado.texto = "\n".join(" ".join(linea[1:]) for linea in lineas)
        return resultado

    def ocrMejorConfirmado(self, imagen: np.ndarray, psm_inicial: int = 3,
                           variantes: dict[str, np.ndarray] | None = None) -> ResultadoOCR:
        """OCR con reintentos si la confianza queda por debajo del umbral.

        `variantes`: imagenes alternativas (p.ej. sin binarizar) del MISMO
        tamano que `imagen`; se prueban solo si hace falta reintentar.
        Criterio: gana la mayor confianza media; si dos resultados empatan
        (diferencia < 1 punto) gana el que reconoce mas palabras.
        """
        mejor = self.ocrPagina(imagen, psm=psm_inicial)
        mejor.variante = "principal"
        if mejor.confianza_media >= self.umbral_reintento:
            return mejor
        intentos = [("principal", imagen, p) for p in self.psms_reintento if p != psm_inicial]
        for nombre, img in (variantes or {}).items():
            intentos += [(nombre, img, p) for p in [psm_inicial] + self.psms_reintento]
        vistos = {("principal", psm_inicial)}
        for nombre, img, psm in intentos:
            if (nombre, psm) in vistos:
                continue
            vistos.add((nombre, psm))
            candidato = self.ocrPagina(img, psm=psm)
            candidato.variante = nombre
            if _esMejor(candidato, mejor):
                candidato.reintento = True
                mejor = candidato
            if mejor.confianza_media >= self.umbral_reintento:
                break
        return mejor


def _esMejor(candidato: ResultadoOCR, actual: ResultadoOCR) -> bool:
    dif = candidato.confianza_media - actual.confianza_media
    if dif >= 1.0:
        return True
    return abs(dif) < 1.0 and len(candidato.palabras) > len(actual.palabras)


def _localizar_tesseract() -> str:
    """Localiza tesseract.exe dentro de la carpeta portable de la app."""
    exe = carpeta_base() / "tesseract_portable" / "tesseract.exe"
    if exe.exists():
        # Solo para ESTE proceso (no toca variables del sistema). Se fuerza
        # aunque el equipo tenga otro TESSDATA_PREFIX configurado.
        os.environ["TESSDATA_PREFIX"] = str(exe.parent / "tessdata")
        return str(exe)
    # fallback solo para desarrollo (si ya estuviera instalado)
    en_sistema = shutil.which("tesseract")
    if en_sistema:
        return en_sistema
    raise FileNotFoundError(
        "No se encontro tesseract.exe en tesseract_portable/ "
        "y no esta en el PATH del sistema.")
