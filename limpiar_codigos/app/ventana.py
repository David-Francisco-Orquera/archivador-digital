"""Ventana: 1. Revisar  ->  tabla con lo encontrado (nada se borra todavía)  ->  2. Borrar lo marcado."""
from __future__ import annotations

import os
import sys
import tempfile
import zipfile
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QHBoxLayout, QLabel, QRadioButton, QTableWidget,
                               QTableWidgetItem)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, nucleo  # noqa: F401
from .huellas import Huellas

rutas.NOMBRE = NOMBRE
COLUMNAS = ["Borrar", "Qué es", "Nombre", "¿Se puede borrar?", "Por qué", "Dónde está", "Tamaño"]
COLOR = {nucleo.SEGURO: vq.VERDE, nucleo.REVISAR: vq.AMARILLO, nucleo.PROGRAMA: vq.AZUL,
         nucleo.DUDA: vq.GRIS}


def ruta_huellas() -> Path:
    r = rutas.recurso("huellas.bin")
    return r if r.is_file() else Path(__file__).resolve().parents[1] / "huellas.bin"


def carpeta_propia() -> str:
    return str(rutas.carpeta_programa()) if getattr(sys, "frozen", False) else ""


def _buscar(t, raices):
    if t is not None:
        t.avisar(0, 0, "Preparando…")
    return nucleo.buscar(t, Huellas.leer(ruta_huellas()), raices, carpeta_propia(), [str(rutas.carpeta_trabajo())])


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1300, 780)
        self.lista: list[nucleo.Hallazgo] = []
        self.raices: list[str] = []
        self.casillas: list[tuple[QCheckBox, str]] = []

        fila = QHBoxLayout()
        b = self.boton("1. Revisar", self.revisar, fila, "Solo mira. No borra nada.")
        b.setStyleSheet("font-weight: bold; padding: 6px 18px;")
        for nombre, ruta in nucleo.carpetas_a_revisar():
            c = QCheckBox(f"{nombre}  ({ruta})")
            c.setChecked(True)
            self.casillas.append((c, ruta))
            fila.addWidget(c)
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)

        self.info = QLabel("Pulsa «1. Revisar». Primero ves la lista; nada se borra hasta que pulses «2. Borrar lo marcado».")
        self.info.setWordWrap(True)
        self.cuerpo.addWidget(self.info)

        self.tabla = QTableWidget(0, len(COLUMNAS))
        self.tabla.setHorizontalHeaderLabels(COLUMNAS)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setWordWrap(True)
        for j, ancho in enumerate([55, 190, 210, 130, 380, 230, 75]):
            self.tabla.setColumnWidth(j, ancho)
        self.tabla.itemChanged.connect(self._marca_cambio)
        self.tabla.cellDoubleClicked.connect(lambda i, _j: self.abrir_lugar(i))
        self.cuerpo.addWidget(self.tabla, 1)

        ley = QLabel("Verde = igual a lo que tienes en GitHub, ya viene marcado · Amarillo = tiene algo que NO está en"
                     " GitHub o no se pudo comprobar · Azul = programa tuyo armado · Gris = código que no reconozco: puede ser"
                     " tuyo o de otra persona. Doble clic abre dónde está.")
        ley.setWordWrap(True)
        self.cuerpo.addWidget(ley)

        fila = QHBoxLayout()
        self.boton("Marcar solo lo verde", lambda: self.marcar({nucleo.SEGURO}), fila)
        self.boton("Marcar también mis programas", lambda: self.marcar({nucleo.PROGRAMA}, sumar=True), fila)
        self.boton("Marcar todo menos lo gris", lambda: self.marcar(set(COLOR) - {nucleo.DUDA}), fila)
        self.boton("Quitar todas las marcas", lambda: self.marcar(set()), fila)
        fila.addStretch(1)
        self.papelera = QRadioButton("A la Papelera (se puede recuperar)")
        self.siempre = QRadioButton("Para siempre")
        self.papelera.setChecked(True)
        fila.addWidget(self.papelera)
        fila.addWidget(self.siempre)
        self.cuerpo.addLayout(fila)

        fila = QHBoxLayout()
        b = self.boton("2. Borrar lo marcado", self.borrar, fila,
                       "Lo que Windows no deja borrar se traslada a Documentos.")
        b.setStyleSheet("font-weight: bold; padding: 6px 18px;")
        self.boton("Abrir lo trasladado", lambda: self.abrir(rutas.carpeta_trabajo()), fila)
        self.resumen = QLabel("")
        fila.addWidget(self.resumen, 1)
        self.cuerpo.addLayout(fila)

    # ---------------------------------------------------------------- revisar
    def revisar(self):
        if self.ocupado():
            return
        self.raices = [r for c, r in self.casillas if c.isChecked()]
        if not self.raices:
            return self.aviso("Marca Escritorio o Descargas.")
        self.lista = []
        self.tabla.setRowCount(0)
        self.info.setText("Revisando… puede tardar si hay muchos archivos.")
        self.en_segundo_plano(_buscar, self.raices, al_terminar=self._revisado, al_fallar=self._fallo)

    def _fallo(self, texto):
        self.info.setText("No se pudo terminar. No se borró nada más.")
        self.error(texto)

    def _revisado(self, r):
        self.lista = r["hallazgos"]
        self.pintar()
        n = {e: sum(x.estado == e for x in self.lista) for e in COLOR}
        texto = (f"Se revisaron {r['vistos']} archivos. Verdes: {n[nucleo.SEGURO]} · Amarillos: {n[nucleo.REVISAR]} · "
                 f"Programas: {n[nucleo.PROGRAMA]} · Grises: {n[nucleo.DUDA]}. Todavía no se ha borrado nada.")
        if r["sin_leer"]:
            texto += f" No se pudo entrar a {len(r['sin_leer'])} carpeta(s)."
        self.info.setText(texto)
        if not self.lista:
            self.aviso("No se encontró nada de tu código en esas carpetas.")

    def pintar(self):
        self.tabla.blockSignals(True)
        self.tabla.setRowCount(len(self.lista))
        for i, x in enumerate(self.lista):
            m = QTableWidgetItem()
            m.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            m.setCheckState(Qt.CheckState.Checked if x.marcar else Qt.CheckState.Unchecked)
            self.tabla.setItem(i, 0, m)
            for j, v in enumerate([x.que, x.nombre, x.estado, x.porque, os.path.dirname(x.ruta),
                                   nucleo.tam_legible(x.tam)], start=1):
                it = QTableWidgetItem(v)
                it.setToolTip(v)
                if j == 3:
                    it.setBackground(COLOR[x.estado])
                    it.setForeground(Qt.GlobalColor.black)
                self.tabla.setItem(i, j, it)
        self.tabla.blockSignals(False)
        self.tabla.resizeRowsToContents()
        self._resumir()

    def _marca_cambio(self, it):
        if it.column() == 0 and it.row() < len(self.lista):
            self.lista[it.row()].marcar = it.checkState() == Qt.CheckState.Checked
            self._resumir()

    def marcar(self, estados: set, sumar: bool = False):
        for x in self.lista:
            x.marcar = x.estado in estados or (sumar and x.marcar)
        self.pintar()

    def _resumir(self):
        m = [x for x in self.lista if x.marcar]
        self.resumen.setText(f"Marcados: {len(m)} ({nucleo.tam_legible(sum(x.tam for x in m))})")

    def abrir_lugar(self, i: int):
        if 0 <= i < len(self.lista):
            x = self.lista[i]
            self.abrir(x.ruta if x.carpeta else os.path.dirname(x.ruta))

    # ---------------------------------------------------------------- borrar
    def texto_confirmar(self, m) -> str:
        como = "PARA SIEMPRE" if self.siempre.isChecked() else "a la Papelera"
        t = f"Se van a borrar {len(m)} cosas ({nucleo.tam_legible(sum(x.tam for x in m))}) {como}."
        docs = sum(len(x.documentos) for x in m)
        if docs:
            t += f"\n\nAntes se guarda una copia de {docs} documento(s) de trabajo en Documentos\\{NOMBRE}\\Tus documentos."
        t += "\n\nLo que Windows no deje borrar se traslada a Documentos."
        return t + "\n\n¿Seguir?"

    def borrar(self):
        if self.ocupado():
            return
        m = [x for x in self.lista if x.marcar]
        if not m:
            return self.aviso("No hay nada marcado.")
        if not self.pregunta(self.texto_confirmar(m)):
            return
        dudosos = [x for x in m if x.estado in (nucleo.REVISAR, nucleo.DUDA)]
        if dudosos and not self.pregunta(
                f"OJO: {len(dudosos)} de los marcados tienen algo que no está en GitHub o no se pudo comprobar:\n\n"
                + "\n".join(f"• {x.nombre}" for x in dudosos[:12]) + ("\n…" if len(dudosos) > 12 else "")
                + "\n\nSi los borras, esa parte se pierde.\n\n¿Borrarlos también?"):
            return
        self.en_segundo_plano(nucleo.limpiar, m, self.raices, str(rutas.carpeta_trabajo()), self.siempre.isChecked(),
                              carpeta_propia(), al_terminar=self._borrado, al_fallar=self._fallo)

    def _borrado(self, r):
        listos = {id(x) for x in r["borrados"] + r["trasladados"]}
        motivos = {id(x): m for x, m in r["quedan"]}
        self.lista = [x for x in self.lista if id(x) not in listos and motivos.get(id(x)) != "ya no está"]
        for x in self.lista:
            if id(x) in motivos:
                x.porque = "NO SE BORRÓ: " + motivos[id(x)] + "."
        self.pintar()
        t = [f"Borrados: {len(r['borrados'])}."]
        if r["trasladados"]:
            t.append(f"No se pudieron borrar y se trasladaron: {len(r['trasladados'])}. Están en:\n{r['destino']}")
        if r["documentos"]:
            t.append(f"Tus documentos de trabajo quedaron guardados en Documentos\\{NOMBRE}\\Tus documentos.")
        if r["quedan"]:
            t.append(f"Siguen en su lugar: {len(r['quedan'])}. La columna «Por qué» dice la razón de cada uno.")
        if r["borrados"] and not self.siempre.isChecked():
            t.append("Lo borrado está en la Papelera de Windows; vacíala cuando estés seguro.")
        self.info.setText("  ".join(t).replace("\n", " "))
        self.aviso("\n\n".join(t))


# ---------------------------------------------------------------- diagnóstico (todo FICTICIO, en carpeta temporal)
CODIGO = "".join(f"def calcular_cosa_ficticia_{i}(valor, otro):\n    return valor * {i} + otro\n\n" for i in range(20))


def huellas_ficticias() -> Huellas:
    from .huellas import lineas_de, numero, sha_git
    n = numero(sha_git(CODIGO.encode()))
    return Huellas("2026-12-28", archivos=[n], codigo=[n], lineas=lineas_de(CODIGO))


def diagnostico(silencioso: bool) -> int:
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    esc = tmp / "Escritorio"
    (esc / "copia").mkdir(parents=True)
    (esc / "copia" / "a.py").write_bytes(CODIGO.encode())
    (esc / "informe.pdf").write_bytes(b"%PDF ficticio")
    with zipfile.ZipFile(esc / "codigo.zip", "w") as z:
        z.writestr("x-main/a.py", CODIGO)
    r = dg.prueba("Revisar", lambda: nucleo.buscar(None, huellas_ficticias(), [str(esc)])) or {"hallazgos": []}
    nombres = sorted(x.nombre for x in r["hallazgos"])
    dg.prueba("Encontró solo el código", lambda: nombres == ["codigo.zip", "copia"])
    s = dg.prueba("Borrar", lambda: nucleo.limpiar(None, r["hallazgos"], [str(esc)], str(tmp / "t"), os.name != "nt"))
    dg.prueba("Quedó solo el documento", lambda: s and not s["quedan"] and os.listdir(esc) == ["informe.pdf"])
    dg.prueba("Escritorio y Descargas", lambda: ", ".join(n for n, _ in nucleo.carpetas_a_revisar()) or "ninguna",
              obligatoria=False)

    def _hu():
        h = Huellas.leer(ruta_huellas())
        return f"{len(h.archivos)} archivos y {len(h.lineas)} renglones, del {h.fecha}"
    dg.prueba("Huellas de tus repositorios", _hu)
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
