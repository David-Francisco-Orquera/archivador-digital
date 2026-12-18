"""Punto de entrada del Archivador (doble clic).

Empaquetado (Fase 7) es Archivador.exe. Opciones:
    Archivador.exe                       abre la ventana
    Archivador.exe --diagnostico         comprueba el equipo -> logs/diagnostico.txt
    Archivador.exe <pdf o carpeta> --lote [--nombre X]   procesa sin ventana
"""
from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
PROGRAMA = "Archivador Digital"
ULTIMO_DIA = "2027-05-31"   # último día que SÍ abre (pedido de David 2026-12-15)
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))


def main() -> int:
    argumentos = sys.argv[1:]
    from config.cargador import cargarConfig
    from utilidades.comunes import configurar_log, resolver_ruta

    config = cargarConfig()
    configurar_log(resolver_ruta(config.get("log", {}).get("carpeta", "logs")),
                   nivel=str(config.get("log", {}).get("nivel", "INFO")))

    if "--diagnostico" in argumentos:
        from utilidades.diagnostico import ejecutarDiagnostico
        ok, texto = ejecutarDiagnostico()
        if "--silencioso" not in argumentos:
            from PySide6.QtWidgets import QApplication, QMessageBox
            app = QApplication(sys.argv)  # noqa: F841 - necesaria para el mensaje
            caja = QMessageBox(QMessageBox.Information if ok else QMessageBox.Warning,
                               "Diagnóstico del Archivador", texto)
            caja.exec()
        return 0 if ok else 1

    # caducidad sin avisos previos; el Archivador solo lo usa David: hasta mayo 2027 (David 2026-12-15)
    from utilidades.caducidad import Caducidad, detener_si_vencio
    detener_si_vencio(Caducidad(PROGRAMA, ULTIMO_DIA))

    if "--lote" in argumentos:
        import main as linea_de_comandos
        return linea_de_comandos.main(argumentos)

    from PySide6.QtCore import QCoreApplication, Qt
    from PySide6.QtWidgets import QApplication

    from gui.ventana import VentanaPrincipal, aplicarTema

    # el navegador interno (Bajar PDF del SERCOP) lo pide antes de crear la aplicación
    QCoreApplication.setAttribute(Qt.ApplicationAttribute.AA_ShareOpenGLContexts, True)
    app = QApplication(sys.argv)
    app.setApplicationName("Archivador Digital")
    aplicarTema(app)
    ventana = VentanaPrincipal()
    ventana.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
