"""Ventana del buscador de arbitraje: la lectura va en segundo plano y el cierre es completo (VentanaBase)."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtWidgets import (QDoubleSpinBox, QHBoxLayout, QLabel, QTableWidget, QTableWidgetItem)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, lectores, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE

AVISO = ("Solo muestra posibles arbitrajes; no apuesta ni entra a ninguna cuenta. Las cuotas cambian en "
         "segundos: confirme cada cuota en la casa antes de apostar.")


def buscar(t, monto: float, minimo: float):
    eventos, estado = lectores.leer_todas(t, lectores.cargar_casas())
    return nucleo.buscar_arbitrajes(eventos, monto=monto, minimo_pct=minimo), estado


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION)
        self.arbitrajes: list = []
        self.estado_casas: list[dict] = []
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Monto total a repartir ($):"))
        self.monto = QDoubleSpinBox()
        self.monto.setRange(1, 100000)
        self.monto.setValue(100)
        fila.addWidget(self.monto)
        fila.addWidget(QLabel("Ganancia mínima (%):"))
        self.minimo = QDoubleSpinBox()
        self.minimo.setRange(0, 50)
        self.minimo.setDecimals(2)
        self.minimo.setValue(0.5)
        fila.addWidget(self.minimo)
        self.boton("Buscar arbitrajes", self.buscar, fila)
        self.boton("Guardar Excel", self.guardar, fila)
        self.boton("Cuotas a mano...", lambda: self.abrir(lectores.carpeta_manual()), fila,
                   tip="Carpeta para poner cuotas copiadas a mano en archivos .csv")
        self.boton("Casas...", lambda: self.abrir(lectores.archivo_casas().parent), fila,
                   tip="casas.json: qué casas se leen")
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)
        aviso = QLabel(AVISO)
        aviso.setWordWrap(True)
        self.cuerpo.addWidget(aviso)
        self.casas = QLabel("")
        self.casas.setWordWrap(True)
        self.cuerpo.addWidget(self.casas)
        self.tabla = QTableWidget(0, len(nucleo.COLUMNAS))
        self.tabla.setHorizontalHeaderLabels([t for _, t, _ in nucleo.COLUMNAS])
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.cuerpo.addWidget(self.tabla, 1)
        lectores.cargar_casas()

    def buscar(self):
        self.en_segundo_plano(buscar, self.monto.value(), self.minimo.value(), al_terminar=self.mostrar)

    def mostrar(self, resultado):
        self.arbitrajes, self.estado_casas = resultado
        self.casas.setText("  |  ".join(f"{e['casa']}: {e['estado']}"
                                        + (f" ({e['eventos']} partidos)" if e.get("eventos") else "")
                                        for e in self.estado_casas))
        filas = [nucleo.fila(a) for a in self.arbitrajes]
        self.tabla.setRowCount(len(filas))
        for i, f in enumerate(filas):
            for j, (c, _, _) in enumerate(nucleo.COLUMNAS):
                it = QTableWidgetItem(str(f[c]))
                if f["revisar"]:
                    it.setBackground(vq.AMARILLO)
                self.tabla.setItem(i, j, it)
        self.tabla.resizeRowsToContents()
        if not filas:
            self.aviso("No se encontraron arbitrajes con esas condiciones en este momento.")

    def guardar(self):
        if not self.estado_casas:
            return self.aviso("Primero busque arbitrajes.")
        ruta = rutas.carpeta_trabajo() / f"Arbitrajes {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
        self.abrir(nucleo.guardar_excel(self.arbitrajes, self.estado_casas, ruta))


def diagnostico(silencioso: bool) -> int:
    """Se prueba con cuotas FICTICIAS y sin internet (nunca casas reales)."""
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    (tmp / "a.csv").write_text(
        "casa,deporte,local,visita,inicio,mercado,resultado,cuota\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,1,2.60\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,X,3.10\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,2,2.70\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,1,2.20\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,X,3.80\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,2,3.30\n", encoding="utf-8")
    eventos = dg.prueba("Leer cuotas de archivo", lambda: lectores.leer_carpeta_manual(tmp))
    arbs = dg.prueba("Encontrar el arbitraje", lambda: nucleo.buscar_arbitrajes(eventos or []) or False)
    dg.prueba("Ganancia correcta", lambda: bool(arbs) and round(arbs[0].porcentaje, 1) == 5.2)
    dg.prueba("Leer formato Altenar", lambda: len(lectores.leer_altenar_json({
        "events": [{"id": 1, "competitorIds": [10, 11], "marketIds": [5], "startDate": "2030-12-31T20:00:00Z"}],
        "competitors": [{"id": 10, "name": "Uno"}, {"id": 11, "name": "Dos"}],
        "markets": [{"id": 5, "typeId": 1, "name": "1x2", "oddIds": [7, 8, 9]}],
        "odds": [{"id": 7, "typeId": 1, "price": 2}, {"id": 8, "typeId": 2, "price": 3},
                 {"id": 9, "typeId": 3, "price": 4}]}, "X")) == 1)
    dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(arbs or [], [{"casa": "Casa A", "estado": "Leída"}],
                                                            tmp / "p.xlsx").exists())
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
