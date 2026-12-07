"""Generador de convenios de cogestión (adoquinado) a partir del DTC.

Doble clic en GeneradorConvenios.exe (o en "Abrir Generador.bat" con Python): se abre la pantalla de
revisión en Edge. --diagnostico revisa que todo lo necesario esté y escribe logs/diagnostico.txt.
"""
from __future__ import annotations

import sys
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "actualizador_programas"))  # autoactualizar, caducidad


def diagnostico() -> int:
    from conv import VERSION
    from conv.rutas import carpeta_base, configurar_tesseract, recurso
    lineas, ok = [f"Generador de convenios {VERSION}", f"Carpeta: {carpeta_base()}"], True

    def prueba(nombre, fn):
        nonlocal ok
        try:
            lineas.append(f"OK   {nombre}: {fn() or ''}")
        except Exception as e:  # noqa: BLE001
            ok = False
            lineas.append(f"MAL  {nombre}: {e}")

    prueba("plantilla", lambda: recurso("plantilla", "convenio_modelo.docx").stat().st_size)
    prueba("página", lambda: recurso("web", "index.html").stat().st_size)
    prueba("python-docx", lambda: __import__("docx").__name__)
    prueba("opencv", lambda: __import__("cv2").__version__)
    prueba("openpyxl", lambda: __import__("openpyxl").__version__)

    def tess():
        ruta = configurar_tesseract()
        if not ruta:
            raise RuntimeError("no se encontró tesseract (solo hace falta si la tabla de frentistas es imagen)")
        import pytesseract
        return f"{ruta} {pytesseract.get_tesseract_version()}"
    prueba("tesseract", tess)
    prueba("pymupdf (medir hojas)", lambda: __import__("pymupdf").__doc__.split(":")[0])

    def letras():
        from conv.paginado import archivo_fuente
        r = [str(archivo_fuente(f, False, False) or "FALTA") for f in ("Times New Roman", "Calibri", "Arial")]
        return ", ".join(r)
    prueba("letras para calcular páginas", letras)

    def word():  # informativo: sin Word el programa calcula las páginas solo
        try:
            from conv.hojas import MedidorWord
            with MedidorWord():
                pass
            lineas.append("OK   Word: se puede usar para medir las hojas")
        except Exception as e:  # noqa: BLE001
            lineas.append(f"AVISO Word no disponible ({e}): las hojas se calculan sin Word")
    word()

    def servidor():
        from conv.servidor import iniciar
        srv = iniciar()
        puerto = srv.server_port
        srv.server_close()
        return f"puerto {puerto}"
    prueba("servidor local", servidor)
    try:  # informativo: sin Word el programa funciona, pero no cuenta páginas ni saca PDF
        import comtypes.client  # noqa: F401
        lineas.append("OK   comtypes (para usar Word si está instalado)")
    except Exception as e:  # noqa: BLE001
        lineas.append(f"AVISO comtypes: {e}")
    log = carpeta_base() / "logs"
    log.mkdir(exist_ok=True)
    (log / "diagnostico.txt").write_text("\n".join(lineas) + "\n", encoding="utf-8")
    if "--silencioso" not in sys.argv:
        print("\n".join(lineas))
    return 0 if ok else 1


def main() -> int:
    if "--diagnostico" in sys.argv:
        return diagnostico()
    # versión nueva al abrir (si hay) y caducidad sin aviso previo (David 2026-12-03)
    import autoactualizar
    from conv import ULTIMO_DIA
    from caducidad import Caducidad, detener_si_vencio
    autoactualizar.al_abrir()
    detener_si_vencio(Caducidad("Generador de convenios", ULTIMO_DIA))
    from conv.rutas import configurar_log, configurar_tesseract
    log = configurar_log()
    try:
        configurar_tesseract()
        from conv.servidor import ejecutar
        ejecutar(abrir="--sin-navegador" not in sys.argv)
    except Exception:  # noqa: BLE001
        log.error(traceback.format_exc())
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, "El programa tuvo un error. Revise logs\\generador.log.",
                                             "Generador de convenios", 0x10)
        except Exception:  # noqa: BLE001
            pass
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
