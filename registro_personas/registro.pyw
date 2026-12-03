"""Registro de Personas (doble clic). Opciones:
    RegistroPersonas.exe                abre la ventana
    RegistroPersonas.exe --diagnostico  revisa el equipo -> logs/diagnostico.txt
"""
from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ.parent / "actualizador_programas"))  # autoactualizar, caducidad


def diagnostico() -> tuple[bool, str]:
    from rp import VERSION, digitos
    from rp.rutas import carpeta_base, carpeta_datos, localizar_tesseract
    lineas, ok = [f"Registro de Personas {VERSION}", f"Carpeta: {carpeta_base()}"], True
    try:
        d = carpeta_datos()
        prueba = d / "_prueba_escritura.tmp"
        prueba.write_text("ok")
        prueba.unlink()
        lineas.append("✔ Se puede escribir en la carpeta datos")
    except OSError as e:
        ok = False
        lineas.append(f"✖ No se puede escribir en la carpeta datos: {e}")
    t = localizar_tesseract()
    lineas.append(f"✔ Tesseract (lee el encabezado impreso): {t}" if t else
                  "⚠ Sin Tesseract: el encabezado (parroquia, fecha) se escribe a mano")
    lineas.append("✔ Lector de dígitos" if digitos.cargar_red() else "⚠ Sin lector de dígitos (no hay sugerencias)")
    try:
        import cv2  # noqa: F401
        import fitz  # noqa: F401
        lineas.append("✔ Librerías de imagen y PDF")
    except ImportError as e:
        ok = False
        lineas.append(f"✖ Falta una librería: {e}")
    texto = "\n".join(lineas)
    try:
        (carpeta_base() / "logs").mkdir(exist_ok=True)
        (carpeta_base() / "logs" / "diagnostico.txt").write_text(texto, encoding="utf-8")
    except OSError:
        pass
    return ok, texto


def main() -> int:
    from rp.rutas import configurar_log
    log = configurar_log()
    if "--diagnostico" in sys.argv:
        ok, texto = diagnostico()
        if "--silencioso" not in sys.argv:
            from PySide6.QtWidgets import QApplication, QMessageBox
            app = QApplication(sys.argv)  # noqa: F841
            QMessageBox(QMessageBox.Information if ok else QMessageBox.Warning, "Diagnóstico", texto).exec()
        return 0 if ok else 1
    # versión nueva al abrir (si hay) y caducidad sin aviso previo (David 2026-12-03)
    import autoactualizar
    from rp import ULTIMO_DIA
    from caducidad import Caducidad, detener_si_vencio
    autoactualizar.al_abrir()
    detener_si_vencio(Caducidad("Registro de Personas", ULTIMO_DIA))
    from PySide6.QtWidgets import QApplication, QMessageBox
    from rp.gui.comun import aplicar_tema
    from rp.gui.ventana import Ventana
    app = QApplication(sys.argv)
    aplicar_tema(app)

    def error(tipo, valor, tb):
        import traceback
        log.error("".join(traceback.format_exception(tipo, valor, tb)))
        QMessageBox.critical(None, "Error", f"Ocurrió un error:\n{valor}\n\nQuedó anotado en logs\\registro.log")
    sys.excepthook = error
    v = Ventana()
    v.show()
    v.pedir_nombre_si_falta()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
