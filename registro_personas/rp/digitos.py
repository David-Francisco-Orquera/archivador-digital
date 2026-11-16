"""Lector de números escritos a mano (sugerencias, no definitivo).

Red neuronal pequeña (196-256-10) entrenada con MNIST, guardada en digitos_red.npz
y ejecutada solo con numpy. Acierta poco con letra real, por eso:
- la cédula solo se sugiere si pasa el dígito verificador (probando cambiar un dígito);
- todo lo sugerido se muestra en color de "verificar" en la pantalla de revisión.
"""
from __future__ import annotations

import cv2
import numpy as np

from .rutas import recurso
from .textos import cedula_valida


class Red:
    def __init__(self, ruta=None):
        self.p = dict(np.load(str(ruta or recurso("digitos_red.npz"))))

    def probas(self, X: np.ndarray) -> np.ndarray:
        h = np.maximum(X @ self.p["W1"] + self.p["b1"], 0)
        z = h @ self.p["W2"] + self.p["b2"]
        z = np.exp(z - z.max(1, keepdims=True))
        return z / z.sum(1, keepdims=True)


def cargar_red() -> Red | None:
    try:
        return Red()
    except (OSError, KeyError, ValueError):
        return None


def _rasgos(b: np.ndarray) -> np.ndarray:
    h, w = b.shape
    s = max(h, w)
    c = np.zeros((s, s), np.uint8)
    c[(s - h) // 2:(s - h) // 2 + h, (s - w) // 2:(s - w) // 2 + w] = b
    d = cv2.resize(c, (20, 20), interpolation=cv2.INTER_AREA)
    o = np.zeros((28, 28), np.uint8)
    o[4:24, 4:24] = d
    m = cv2.moments(o)
    if m["m00"] > 0:
        o = cv2.warpAffine(o, np.float32([[1, 0, 14 - m["m10"] / m["m00"]], [0, 1, 14 - m["m01"] / m["m00"]]]), (28, 28))
    return cv2.resize(o, (14, 14), interpolation=cv2.INTER_AREA).ravel().astype(np.float32) / 255.0


def _limpiar(celda: np.ndarray) -> np.ndarray:
    b = cv2.threshold(celda, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    h, w = b.shape
    hor = cv2.morphologyEx(b, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(5, w // 3), 1)))
    ver = cv2.morphologyEx(b, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(5, int(h * 0.8)))))
    b = cv2.subtract(b, cv2.dilate(hor | ver, np.ones((3, 3), np.uint8)))
    return cv2.morphologyEx(b, cv2.MORPH_CLOSE, np.ones((3, 1), np.uint8))


def _segmentar(b: np.ndarray, n_obj: int) -> list[np.ndarray]:
    h, w = b.shape
    n, _, st, _ = cv2.connectedComponentsWithStats(b, 8)
    comps = [list(st[i]) for i in range(1, n) if st[i][4] > 30 and st[i][3] > h * 0.2]
    if not comps:
        return []
    comps.sort(key=lambda s: s[0])
    alt = float(np.median([s[3] for s in comps]))
    comps = [s for s in comps if s[3] > alt * 0.5]
    unidos: list[list[int]] = []
    for s in comps:
        if unidos and s[0] < unidos[-1][0] + unidos[-1][2] * 0.6 and s[2] < alt * 0.9:
            u = unidos[-1]
            x0, y0 = min(u[0], s[0]), min(u[1], s[1])
            x1, y1 = max(u[0] + u[2], s[0] + s[2]), max(u[1] + u[3], s[1] + s[3])
            unidos[-1] = [x0, y0, x1 - x0, y1 - y0, 0]
        else:
            unidos.append(s)
    angostos = [s[2] for s in unidos if s[2] < alt] or [alt * 0.6]
    unidad = float(np.median(angostos))
    k = [max(1, int(round(s[2] / unidad))) for s in unidos]
    while sum(k) < n_obj:
        j = int(np.argmax([s[2] / kk for s, kk in zip(unidos, k)]))
        k[j] += 1
    while sum(k) > n_obj and max(k) > 1:
        j = int(np.argmin([s[2] / kk if kk > 1 else 1e9 for s, kk in zip(unidos, k)]))
        k[j] -= 1
    piezas = []
    for (x, y, ww, hh, _), kk in zip(unidos, k):
        for j in range(kk):
            r = b[y:y + hh, x + ww * j // kk:x + ww * (j + 1) // kk]
            if r.any():
                r = r[np.ix_(r.any(1), r.any(0))]
                piezas.append(r)
    return piezas


def leer_cedula(red: Red, celda: np.ndarray) -> tuple[str, float]:
    """('1001532355', confianza) solo si encuentra una cédula válida; si no ('', 0)."""
    try:
        piezas = _segmentar(_limpiar(celda), 10)
    except cv2.error:
        return "", 0.0
    if len(piezas) != 10:
        return "", 0.0
    P = red.probas(np.float32([_rasgos(p) for p in piezas]))
    lp = np.log(P + 1e-9)
    mejor = P.argmax(1)
    base = "".join(map(str, mejor))
    if cedula_valida(base):
        return base, float(np.exp(lp[range(10), mejor].sum()))
    candidatos = []
    for i in range(10):
        for d in range(10):
            c = mejor.copy()
            c[i] = d
            s = "".join(map(str, c))
            if cedula_valida(s):
                candidatos.append((float(lp[range(10), c].sum()), s))
    if not candidatos:
        return "", 0.0
    puntos, s = max(candidatos)
    return s, float(np.exp(puntos))


def leer_celular(red: Red, celda: np.ndarray) -> str:
    """Primer renglón de la celda (el segundo suele ser el correo). Solo si parece celular."""
    try:
        b = _limpiar(celda)
        h = b.shape[0]
        perfil = b.sum(1)
        if perfil[h // 2:].sum() > perfil[:h // 2].sum() * 0.6:
            b = b[: h // 2 + h // 10]
        piezas = _segmentar(b, 10)
    except cv2.error:
        return ""
    if len(piezas) != 10:
        return ""
    P = red.probas(np.float32([_rasgos(p) for p in piezas]))
    s = "".join(map(str, P.argmax(1)))
    return s if s.startswith("09") else ""
