"""Leer de fondo (OCR) los PDF escaneados que aún no tienen texto (David 2026-12-15: «si hay
archivos aún no hechos OCR, que haya la opción de saltarlos o colocarlos en segundo plano y
seguir con los que sí están»).

La carpeta de entrega se arma con lo que ya está leído (crearEntrega(..., esperar_ocr=False));
después esto lee, sin apuro, primero los PDF que la entrega no pudo leer y luego el resto de la
carpeta del convenio, y lo guarda en la memoria de OCR y dentro de cada PDF. Al volver a pulsar
«Actualizar carpeta de entrega» ya se usan."""
from __future__ import annotations

from pathlib import Path


def pdfsParaFondo(sin_leer: dict, carpetas: list, excluir: list = ()) -> list[Path]:
    """Primero los que la entrega no pudo leer (más hojas pendientes primero), luego todos los
    demás PDF de las carpetas (así la próxima vez ya está todo leído)."""
    from salida.entrega import listarArchivos
    primero = sorted(sin_leer, key=lambda p: -sin_leer[p])
    vistos = {str(Path(p)).lower() for p in primero}
    resto = [p for p in listarArchivos(carpetas, excluir=list(excluir))
             if p.suffix.lower() == ".pdf" and str(p).lower() not in vistos]
    return [Path(p) for p in primero] + resto


def leerDeFondo(pdfs: list[Path], config: dict | None, cache_ruta, avance=None,
                cancelado=None) -> dict:
    """Pasa OCR a las hojas sin texto de cada PDF. Devuelve {"pdfs": leídos, "errores": [...]}.
    `cancelado()` True: se detiene (lo ya leído queda guardado)."""
    from ocr.procesador import CanceladoPorUsuario
    from salida.escaneado import CacheOcr, textoPaginas
    avance = avance or (lambda t: None)
    if config is None:
        from config.cargador import cargarConfig
        config = cargarConfig()
    cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)
    hechos, errores = 0, []
    for n, pdf in enumerate(pdfs, 1):
        if cancelado and cancelado():
            break
        try:
            textoPaginas(pdf, config, cache, cancelado=cancelado,
                         avance=lambda t, n=n: avance(f"De fondo ({n} de {len(pdfs)}): {t}"),
                         etiqueta=f"{pdf.name}: ")
            hechos += 1
        except CanceladoPorUsuario:
            break
        except Exception as e:   # protegido o dañado: se sigue con el resto
            errores.append(f"{pdf.name}: {e}")
    cache.guardar()
    return {"pdfs": hechos, "total": len(pdfs), "errores": errores}
