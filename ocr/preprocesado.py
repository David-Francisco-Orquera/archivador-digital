"""Preprocesado de imagen para OCR (OpenCV + PyMuPDF).

Pipeline por pagina (segun config/config.json -> "preprocesado"):
1. rasterizado de la pagina del PDF a N dpi (gris para OCR, color para la vista),
2. correccion de rotacion 0/90/180/270 con OSD de Tesseract,
3. correccion de inclinacion (deskew por perfil de proyeccion),
4. eliminacion de ruido,
5. binarizacion adaptativa (mejorar contraste del texto para OCR).

Las transformaciones geometricas (2 y 3) se aplican igual a la imagen en gris
y a la imagen en color, para que la capa de texto quede alineada con la vista.
"""
from __future__ import annotations

import cv2
import numpy as np
import pymupdf as fitz
import pytesseract


def rasterizarPagina(pagina: "fitz.Page", dpi: int, color: bool = False) -> np.ndarray:
    """Renderiza una pagina del PDF (numpy uint8).

    color=False -> escala de grises 2D (para OCR).
    color=True  -> RGB 3D (para la imagen visible del PDF de salida).
    """
    espacio = fitz.csRGB if color else fitz.csGRAY
    pix = pagina.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0),
                            colorspace=espacio, alpha=False)
    canales = 3 if color else 1
    arr = np.frombuffer(pix.samples, dtype=np.uint8)
    # pix.stride puede incluir relleno al final de cada fila
    arr = arr.reshape(pix.height, pix.stride)[:, : pix.width * canales]
    if color:
        return arr.reshape(pix.height, pix.width, 3).copy()
    return arr.copy()


def a_gris(imagen: np.ndarray) -> np.ndarray:
    """Convierte RGB a gris (si ya es gris, la devuelve igual)."""
    if imagen.ndim == 3:
        return cv2.cvtColor(imagen, cv2.COLOR_RGB2GRAY)
    return imagen


# ------------------------- Rotacion 0/90/180/270 -------------------------
def rotacionOSD(imagen: np.ndarray) -> int | None:
    """Como detectarRotacionOSD, pero None si OSD NO pudo decidir (p. ej. «Too few characters»:
    hojas con poco texto, como un sello de recibido o una firma)."""
    try:
        info = pytesseract.image_to_osd(imagen)
    except Exception:
        return None
    for linea in info.splitlines():
        if linea.startswith("Rotate:"):
            try:
                rot = int(linea.split(":", 1)[1].strip())
            except ValueError:
                return None
            return rot if rot in (90, 180, 270) else 0
    return None


def detectarRotacionOSD(imagen: np.ndarray) -> int:
    """Devuelve los grados (0/90/180/270) que hay que girar la imagen EN SENTIDO
    HORARIO para enderezarla, segun la linea 'Rotate:' del OSD de Tesseract.

    Verificado con pruebas (pruebas/test_fase1.py): una pagina girada 90 grados
    antihorario da 'Rotate: 90' y se endereza girandola 90 grados horario.
    Devuelve 0 si OSD no puede decidir (paginas casi en blanco, etc).
    """
    return rotacionOSD(imagen) or 0


def _puntajeLectura(r) -> float:
    """Qué tan «derecha» se lee una hoja: confianza del OCR por la parte de palabras horizontales
    (una hoja de lado da palabras más altas que anchas, aunque Tesseract las lea)."""
    palabras = [w for w in r.palabras if len(w["text"].strip()) >= 3]
    if not palabras:
        return 0.0
    horizontales = sum(w["width"] >= w["height"] for w in palabras)
    return float(r.confianza_media) * horizontales / len(palabras)


def rotacionPorLectura(imagen: np.ndarray, motor) -> int:
    """Cuando OSD no puede decidir (poco texto): prueba a leer la hoja derecha y girada, y se
    queda con el giro que se lee claramente mejor (revisión 2026-12-22, error 12). Hojas en
    blanco: 0. Solo gira si la diferencia es clara; si hay duda, la deja como está."""
    tinta = float((imagen < 128).mean()) if imagen.size else 0.0
    if tinta < 0.0005:
        return 0
    base = _puntajeLectura(motor.ocrPagina(imagen))
    if base >= 75:
        return 0
    mejor, mejor_rot = base, 0
    for rot in (90, 270, 180):
        p = _puntajeLectura(motor.ocrPagina(aplicarRotacion(imagen, rot)))
        if p > mejor:
            mejor, mejor_rot = p, rot
    return mejor_rot if mejor >= 60 and mejor >= base + 15 else 0


def elegirRotacion(gris: np.ndarray, motor, pre: dict) -> int:
    """Giro (horario) para enderezar la hoja: OSD de Tesseract y, si OSD no decide, la lectura.
    Mismo criterio en ocr/procesador.py y salida/escaneado.py."""
    if not pre.get("rotacion_osd", True):
        return 0
    rot = rotacionOSD(gris)
    if rot is None:
        return rotacionPorLectura(gris, motor) if pre.get("rotacion_por_lectura", True) else 0
    if rot and pre.get("verificar_rotacion", True):
        # OSD se equivoca en paginas con poco texto o texto tenue: solo se gira si la pagina
        # girada se lee claramente mejor. Se mide con _puntajeLectura y no con la confianza sola:
        # Tesseract lee igual de bien una hoja de lado (90°), y antes eso anulaba el giro.
        sin_girar = _puntajeLectura(motor.ocrPagina(gris))
        girada = _puntajeLectura(motor.ocrPagina(aplicarRotacion(gris, rot)))
        if girada < sin_girar + 5:
            rot = 0
    return rot


def aplicarRotacion(imagen: np.ndarray, rotacion_horaria: int) -> np.ndarray:
    """Gira la imagen 90/180/270 grados en sentido horario."""
    if rotacion_horaria == 90:
        return cv2.rotate(imagen, cv2.ROTATE_90_CLOCKWISE)
    if rotacion_horaria == 180:
        return cv2.rotate(imagen, cv2.ROTATE_180)
    if rotacion_horaria == 270:
        return cv2.rotate(imagen, cv2.ROTATE_90_COUNTERCLOCKWISE)
    return imagen


def corregirRotacionOSD(imagen: np.ndarray) -> tuple[np.ndarray, int]:
    """Atajo: detecta y aplica la rotacion. Devuelve (imagen, grados_horarios)."""
    rot = detectarRotacionOSD(imagen)
    return aplicarRotacion(imagen, rot), rot


# ------------------------- Inclinacion (deskew) -------------------------
def _puntajeProyeccion(binaria: np.ndarray, angulo: float) -> float:
    """Que tan 'nitidas' quedan las lineas de texto horizontales si se gira
    la imagen `angulo` grados (varianza del perfil de filas)."""
    alto, ancho = binaria.shape
    m = cv2.getRotationMatrix2D((ancho / 2, alto / 2), float(angulo), 1.0)
    girada = cv2.warpAffine(binaria, m, (ancho, alto), flags=cv2.INTER_NEAREST,
                            borderValue=0)
    perfil = girada.sum(axis=1, dtype=np.float64)
    return float(np.var(perfil))


def medirInclinacion(imagen: np.ndarray, limite: float = 10.0) -> float:
    """Estima la inclinacion del texto en grados por perfil de proyeccion.

    Devuelve el angulo que hay que pasar a `corregirDeskew` (convencion de
    OpenCV: positivo = antihorario). Busca en [-limite, +limite]: primero con
    paso 0.5 y luego afina con paso 0.05. Devuelve 0.0 si la pagina no tiene
    suficiente contenido o la mejora es insignificante.
    """
    gris = a_gris(imagen)
    # reducir a ~1000 px de ancho: suficiente precision y mucho mas rapido
    escala = min(1.0, 1000.0 / max(gris.shape[1], 1))
    if escala < 1.0:
        gris = cv2.resize(gris, None, fx=escala, fy=escala, interpolation=cv2.INTER_AREA)
    _, binaria = cv2.threshold(gris, 0, 1, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    if int(binaria.sum()) < 200:
        return 0.0
    limite = max(0.5, min(float(limite), 45.0))

    def mejor_en(angulos):
        return max((_puntajeProyeccion(binaria, a), float(a)) for a in angulos)

    _, a0 = mejor_en(np.arange(-limite, limite + 1e-9, 0.5))
    p_mejor, a_mejor = mejor_en(np.arange(a0 - 0.5, a0 + 0.5 + 1e-9, 0.05))
    p_cero = _puntajeProyeccion(binaria, 0.0)
    if abs(a_mejor) < 0.1 or p_mejor <= p_cero * 1.01:
        return 0.0
    return round(a_mejor, 2)


def corregirDeskew(imagen: np.ndarray, angulo: float) -> np.ndarray:
    """Gira la imagen `angulo` grados (positivo = antihorario, como OpenCV),
    rellenando con blanco. Sirve para gris y para color."""
    if abs(angulo) < 0.1:
        return imagen
    alto, ancho = imagen.shape[:2]
    m = cv2.getRotationMatrix2D((ancho / 2, alto / 2), float(angulo), 1.0)
    blanco = 255 if imagen.ndim == 2 else (255, 255, 255)
    return cv2.warpAffine(imagen, m, (ancho, alto), flags=cv2.INTER_CUBIC,
                          borderMode=cv2.BORDER_CONSTANT, borderValue=blanco)


# ------------------------- Limpieza -------------------------
def eliminarRuido(imagen: np.ndarray) -> np.ndarray:
    """Reduce ruido puntual del escaneo sin suavizar los trazos del texto."""
    return cv2.fastNlMeansDenoising(imagen, None, h=10, templateWindowSize=7,
                                    searchWindowSize=21)


def binarizacionAdaptativa(imagen: np.ndarray, bloque: int = 41,
                           constante_c: int = 15) -> np.ndarray:
    """Binarizacion local (Gaussiana) robusta para escaneos con iluminacion
    desigual. `bloque` debe ser impar (tamano de vecindario)."""
    if bloque % 2 == 0:
        bloque += 1
    return cv2.adaptiveThreshold(imagen, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                 cv2.THRESH_BINARY, bloque, constante_c)
