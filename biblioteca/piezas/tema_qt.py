"""Tema claro / oscuro para las ventanas PySide6 (estilo Fusion): una sola paleta para TODO lo que dibuja Qt
(menús, listas desplegables, cuadros de aviso, barra de progreso, tablas), así nada queda mezclado.

Uso:
    from piezas import tema_qt
    nombre = tema_qt.inicial(guardado)            # «claro», «oscuro» o el de Windows si no hay nada guardado
    tema_qt.aplicar(QApplication.instance(), nombre)
    c = tema_qt.COLORES[nombre]                     # los mismos colores para hojas de estilo propias
"""
from __future__ import annotations

TEMAS = ("claro", "oscuro")

# Los mismos tonos que el tablero web de Matriz PP (app.css), para que ventana y navegador se vean iguales.
COLORES = {
    "claro": {
        "fondo": "#f4f6f9", "tarjeta": "#ffffff", "tarjeta2": "#f8fafc", "texto": "#1c2333", "texto2": "#5b6578",
        "texto3": "#8a93a5", "borde": "#e3e7ee", "borde2": "#cfd6e1", "acento": "#2563eb", "acento_osc": "#1d4ed8",
        "acento_suave": "#e8f0fe", "sobre_acento": "#ffffff", "ok": "#15803d", "ok_suave": "#e7f6ec",
        "aviso": "#b45309", "revisar": "#f59e0b", "alerta": "#dc2626", "desactivado": "#a3acbb",
    },
    "oscuro": {
        "fondo": "#0f141c", "tarjeta": "#171e29", "tarjeta2": "#1d2532", "texto": "#e7ebf2", "texto2": "#a7b0c0",
        "texto3": "#7b8597", "borde": "#273142", "borde2": "#364256", "acento": "#6ea0ff", "acento_osc": "#8fb5ff",
        "acento_suave": "#1c2a44", "sobre_acento": "#0b1220", "ok": "#34c46a", "ok_suave": "#15301f",
        "aviso": "#f5b53f", "revisar": "#f5b53f", "alerta": "#f05252", "desactivado": "#5b6578",
    },
}


def normalizar(nombre) -> str | None:
    n = str(nombre or "").strip().lower()
    return n if n in TEMAS else None


def de_windows() -> str:
    """«oscuro» si Windows (o el sistema) está en modo oscuro; si no se puede saber, «claro»."""
    try:
        from PySide6.QtCore import Qt
        from PySide6.QtGui import QGuiApplication
        if QGuiApplication.instance() is not None \
                and QGuiApplication.styleHints().colorScheme() == Qt.ColorScheme.Dark:
            return "oscuro"
    except Exception:  # noqa: BLE001 - versiones viejas de Qt
        pass
    return "claro"


def inicial(guardado=None) -> str:
    return normalizar(guardado) or de_windows()


def paleta(nombre: str):
    from PySide6.QtGui import QColor, QPalette
    c = COLORES[normalizar(nombre) or "claro"]
    p = QPalette()
    R, G = QPalette.ColorRole, QPalette.ColorGroup
    for rol, color in ((R.Window, c["fondo"]), (R.WindowText, c["texto"]), (R.Base, c["tarjeta"]),
                       (R.AlternateBase, c["tarjeta2"]), (R.ToolTipBase, c["tarjeta"]), (R.ToolTipText, c["texto"]),
                       (R.PlaceholderText, c["texto3"]), (R.Text, c["texto"]), (R.Button, c["tarjeta"]),
                       (R.ButtonText, c["texto"]), (R.BrightText, c["alerta"]), (R.Light, c["tarjeta2"]),
                       (R.Midlight, c["borde"]), (R.Mid, c["borde2"]), (R.Dark, c["borde2"]), (R.Shadow, "#000000"),
                       (R.Highlight, c["acento"]), (R.HighlightedText, c["sobre_acento"]), (R.Link, c["acento"]),
                       (R.LinkVisited, c["acento_osc"])):
        p.setColor(rol, QColor(color))
    for rol in (R.WindowText, R.Text, R.ButtonText):
        p.setColor(G.Disabled, rol, QColor(c["desactivado"]))
    return p


def aplicar(app, nombre: str) -> str:
    """Pone la paleta en toda la aplicación (también en los cuadros que se abran después)."""
    nombre = normalizar(nombre) or "claro"
    if app is not None:
        try:
            from PySide6.QtCore import Qt
            app.styleHints().setColorScheme(Qt.ColorScheme.Dark if nombre == "oscuro" else Qt.ColorScheme.Light)
        except Exception:  # noqa: BLE001 - Qt < 6.8 no lo tiene; la paleta basta
            pass
        app.setPalette(paleta(nombre))
    return nombre


def otro(nombre: str) -> str:
    return "claro" if normalizar(nombre) == "oscuro" else "oscuro"
