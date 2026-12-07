"""Ventana del programa modelo: todo lo pesado va en segundo plano y el cierre es completo (VentanaBase)."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtWidgets import QFileDialog, QHBoxLayout, QTableWidget, QTableWidgetItem

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico
from piezas.leer_documentos import EXTENSIONES, buscar_archivos

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE
COLS = ["archivo", "tipo", "hojas", "cedula", "revisar"]


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION)
        self.filas: list[dict] = []
        fila = QHBoxLayout()
        self.boton("Agregar archivos...", self.elegir, fila)
        self.boton("Guardar Excel", self.guardar, fila)
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)
        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels(["Archivo", "Tipo", "Hojas", "Cédula", "Revisar"])
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.cuerpo.addWidget(self.tabla, 1)

    def elegir(self):
        filtro = "Documentos (" + " ".join("*" + e for e in sorted(EXTENSIONES)) + ")"
        rutas_, _ = QFileDialog.getOpenFileNames(self, "Elegir archivos", str(rutas.documentos()), filtro)
        if rutas_:
            self.en_segundo_plano(nucleo.procesar, buscar_archivos(rutas_), al_terminar=self.mostrar)

    def mostrar(self, filas):
        self.filas += filas
        self.tabla.setRowCount(len(self.filas))
        for i, f in enumerate(self.filas):
            for j, c in enumerate(COLS):
                it = QTableWidgetItem(str(f[c]))
                if f["revisar"]:
                    it.setBackground(vq.AMARILLO)
                self.tabla.setItem(i, j, it)

    def guardar(self):
        if not self.filas:
            return self.aviso("Primero agregue archivos.")
        ruta = rutas.carpeta_trabajo() / f"Resultado {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
        self.abrir(nucleo.guardar_excel(self.filas, ruta))


def diagnostico(silencioso: bool) -> int:
    """Se prueba con un Word FICTICIO (nunca datos reales)."""
    import docx
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    d = docx.Document()
    d.add_paragraph("Documento de prueba. C.C. 1710034065")
    d.save(str(tmp / "prueba.docx"))
    filas = dg.prueba("Leer Word", lambda: nucleo.procesar(None, [str(tmp / "prueba.docx")]))
    dg.prueba("Cédula encontrada", lambda: bool(filas) and filas[0]["cedula"] == "1710034065")
    dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(filas or [], tmp / "p.xlsx").exists())
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
