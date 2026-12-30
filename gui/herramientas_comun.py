"""Piezas comunes de las pantallas "Buscar en el índice" y "Quitar repetidos".

Sus preferencias y textos ya leidos se guardan en datos\\ (al lado del .exe),
asi una version nueva copiada encima no los borra."""
from __future__ import annotations

import datetime
import json
import os
import subprocess
import threading

from PySide6.QtCore import QObject, Signal
from PySide6.QtWidgets import (QFileDialog, QHBoxLayout, QListWidget, QMenu, QPushButton,
                               QVBoxLayout, QWidget)

from utilidades.comunes import carpeta_base

ES_WINDOWS = os.name == "nt"


def carpeta_datos() -> str:
    c = carpeta_base() / "datos"
    c.mkdir(parents=True, exist_ok=True)
    return str(c)


def ruta_datos(nombre: str) -> str:
    return os.path.join(carpeta_datos(), nombre)


def log_error(texto: str) -> None:
    try:
        logs = carpeta_base() / "logs"
        logs.mkdir(parents=True, exist_ok=True)
        with open(logs / "herramientas_errores.log", "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), texto))
    except OSError:
        pass


def leer_json(nombre: str) -> dict:
    try:
        with open(ruta_datos(nombre), encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def guardar_json(nombre: str, datos: dict) -> None:
    try:
        with open(ruta_datos(nombre), "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def abrir(ruta: str) -> None:
    if ES_WINDOWS:
        os.startfile(ruta)
    else:
        subprocess.Popen(["xdg-open", ruta])


def mostrar_en_carpeta(ruta: str) -> None:
    if ES_WINDOWS:
        if os.path.isdir(ruta):
            subprocess.Popen('explorer "%s"' % os.path.normpath(ruta))
        else:
            subprocess.Popen('explorer /select,"%s"' % os.path.normpath(ruta))
    else:
        subprocess.Popen(["xdg-open", ruta if os.path.isdir(ruta) else os.path.dirname(ruta)])


def mandar_a_imprimir(ruta: str) -> None:
    """Impresora predeterminada. Lanza OSError si Windows no sabe imprimir ese tipo."""
    if ES_WINDOWS:
        os.startfile(ruta, "print")
    else:
        subprocess.Popen(["lp", ruta])


def ponerPrincipal(b: QPushButton, si: bool = True) -> None:
    """Un solo botón azul por pantalla: el de lo que sigue (revisión 2026-12-22)."""
    b.setObjectName("principal" if si else "")
    b.style().unpolish(b)
    b.style().polish(b)


def masOpciones(botones: list, texto: str = "Más opciones ▾") -> QPushButton:
    """Junta lo poco usado en un botón con menú. Los botones originales quedan ocultos y siguen
    funcionando igual (el menú los pulsa y copia si están activos)."""
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    menu = QMenu(b)
    pares = []
    for x in botones:
        accion = menu.addAction(x.text())
        accion.setToolTip(x.toolTip())
        accion.triggered.connect(lambda _=False, x=x: x.click())
        pares.append((accion, x))
        x.hide()
    menu.aboutToShow.connect(lambda: [a.setEnabled(x.isEnabled()) for a, x in pares])
    b.setMenu(menu)
    return b


def boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


class Puente(QObject):
    """Lleva avisos y resultados desde el hilo de trabajo a la ventana."""
    aviso = Signal(str, float)      # texto, fraccion (-1 = sin barra)
    fin = Signal(object)            # funcion a ejecutar en la ventana

    def correr(self, trabajo) -> None:
        threading.Thread(target=trabajo, daemon=True).start()


class ListaCarpetas(QWidget):
    """Lista de carpetas con botones Agregar / Quitar (y opcional Subir)."""

    def __init__(self, carpetas, al_cambiar, con_subir=False, titulo_dialogo="Elija una carpeta"):
        super().__init__()
        self.al_cambiar = al_cambiar
        self.titulo_dialogo = titulo_dialogo
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        self.lista = QListWidget()
        self.lista.setSelectionMode(QListWidget.ExtendedSelection)
        self.lista.setMaximumHeight(110)
        self.lista.setStyleSheet("QListWidget { font-size: 10pt; } QListWidget::item { padding: 3px; }")
        for c in carpetas:
            self.lista.addItem(c)
        h.addWidget(self.lista, 1)
        v = QVBoxLayout()
        b_ag, b_qu = QPushButton("Agregar carpeta…"), QPushButton("Quitar de la lista")
        b_ag.clicked.connect(self.agregar)
        b_qu.clicked.connect(self.quitar)
        v.addWidget(b_ag)
        v.addWidget(b_qu)
        if con_subir:
            b_su = QPushButton("Subir (preferida)")
            b_su.clicked.connect(self.subir)
            v.addWidget(b_su)
        v.addStretch()
        h.addLayout(v)

    def carpetas(self) -> list[str]:
        return [self.lista.item(i).text() for i in range(self.lista.count())]

    def agregar(self):
        actuales = self.carpetas()
        c = QFileDialog.getExistingDirectory(self, self.titulo_dialogo,
                                             actuales[-1] if actuales else os.path.expanduser("~"))
        if c:
            c = os.path.normpath(c)
            if c not in actuales:
                self.lista.addItem(c)
                self.al_cambiar()

    def quitar(self):
        for it in self.lista.selectedItems():
            self.lista.takeItem(self.lista.row(it))
        self.al_cambiar()

    def subir(self):
        f = self.lista.currentRow()
        if f > 0:
            it = self.lista.takeItem(f)
            self.lista.insertItem(f - 1, it)
            self.lista.setCurrentRow(f - 1)
            self.al_cambiar()


def ponerTexto(campo, valor: str, forzar: bool) -> None:
    """Para usarConvenio: llena un campo con lo del convenio elegido en Inicio.
    forzar=True (cambió el convenio): reemplaza, o vacía si el convenio no lo tiene.
    forzar=False (al abrir): solo llena si está vacío."""
    if forzar or not campo.text().strip():
        if valor or forzar:
            campo.setText(valor or "")


def ponerCarpetas(lista: "ListaCarpetas", carpeta: str, forzar: bool) -> bool:
    """Igual para una ListaCarpetas. Devuelve True si cambió."""
    actuales = lista.carpetas()
    if forzar:
        if actuales == [carpeta]:
            return False
        lista.lista.clear()
        lista.lista.addItem(carpeta)
        return True
    if not actuales:
        lista.lista.addItem(carpeta)
        return True
    return False


def rutaPaso(estado, clave: str) -> str:
    """Archivo o carpeta que dejó un paso del convenio (vacío si no hay)."""
    if estado is None:
        return ""
    from salida.estado_convenio import buscarArchivo
    return buscarArchivo(estado, clave)


# ------------------------------------------------------------ ¿esta ruta es de OTRO convenio?
# Pedido de David (2026-12-30): al elegir el convenio en Inicio, todas las pantallas deben usar
# SUS carpetas, para no guardar por error algo en otro convenio. Las pantallas recuerdan lo de la
# última vez; si eso es de otro convenio, se reemplaza (al abrir) o se avisa (al entrar).
def _claveConvenio(numero: str) -> str:
    """'033-PSM-2020' y '33-psm-2020' son el mismo convenio."""
    return numero.upper().lstrip("0")


def pareceRuta(texto: str) -> bool:
    t = (texto or "").strip()
    return bool(t) and ("\\" in t or "/" in t)


def rutaAjena(ruta: str, carpeta: str, numero: str) -> bool:
    """True si `ruta` es de OTRO convenio: no está dentro de la carpeta del convenio elegido y su
    camino lleva el número de otro convenio. Sin número a la vista no se afirma nada."""
    from pathlib import Path

    from salida.estado_convenio import numeroConvenio
    if not carpeta or not pareceRuta(ruta):
        return False
    p, c = Path(ruta.strip()), Path(carpeta)
    try:
        if p == c or c in p.parents:
            return False
    except (TypeError, ValueError):
        return False
    otro = numeroConvenio(p)
    propio = numero or numeroConvenio(c)
    return bool(otro and propio and _claveConvenio(otro) != _claveConvenio(propio))


def rutasDePantalla(pantalla) -> list[str]:
    """Todas las rutas escritas en los campos y listas de una pantalla."""
    from PySide6.QtWidgets import QLineEdit
    rutas = [e.text() for e in pantalla.findChildren(QLineEdit) if pareceRuta(e.text())]
    for lista in pantalla.findChildren(QListWidget):
        for i in range(lista.count()):
            t = lista.item(i).text()
            if pareceRuta(t):
                rutas.append(t)
    return rutas


def rutasAjenas(pantalla, carpeta: str, numero: str) -> list[str]:
    return [r for r in rutasDePantalla(pantalla) if rutaAjena(r, carpeta, numero)]
