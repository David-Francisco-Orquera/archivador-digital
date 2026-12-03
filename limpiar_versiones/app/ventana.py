"""Ventana: carpetas donde buscar, tabla de copias (última / vieja / sobra / no se sabe) y cuarentena."""
from __future__ import annotations

import datetime as dt
import json
import os
import sys
import tempfile
import zipfile
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QAbstractItemView, QFileDialog, QHBoxLayout, QLabel, QListWidget, QTableWidget,
                               QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, catalogo, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE
COLUMNAS = ["Mover", "Programa", "Estado", "Por qué", "Dónde está", "Versión", "Fecha", "Tamaño", "Datos suyos adentro"]
COLOR = {nucleo.ULTIMA: vq.VERDE, nucleo.VIEJA: vq.ROJO, nucleo.SOBRA: vq.GRIS, nucleo.NO_SE: vq.AMARILLO}


def _ajustes_ruta() -> Path:
    return rutas.carpeta_datos() / "ajustes.json"


def leer_ajustes() -> dict:
    try:
        return json.loads(_ajustes_ruta().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def carpeta_propia() -> str:
    return str(rutas.carpeta_programa()) if getattr(sys, "frozen", False) else ""


def buscar_todo(t, carpetas: list[str], con_internet: bool = True):
    """En segundo plano: catálogo + búsqueda + clasificación + datos del usuario dentro de cada copia."""
    if t is not None:
        t.avisar(0, 0, "Consultando las últimas versiones en GitHub…")
    cat, origen = catalogo.cargar(con_internet)
    copias = nucleo.buscar(t, carpetas)
    nucleo.clasificar(copias, cat, carpeta_propia())
    for c in copias:
        c.datos_suyos = nucleo.datos_suyos(c, cat)
    orden = {nucleo.VIEJA: 0, nucleo.SOBRA: 1, nucleo.NO_SE: 2, nucleo.ULTIMA: 3}
    copias.sort(key=lambda c: (c.nombre, orden.get(c.estado, 9), c.ruta.lower()))
    return copias, cat, origen


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1300, 800)
        self.copias: list[nucleo.Copia] = []
        self.catalogo: dict = {}
        aj = leer_ajustes()
        pestanas = QTabWidget()
        self.cuerpo.addWidget(pestanas, 1)

        # ---------------- pestaña 1
        p1 = QWidget()
        v1 = QVBoxLayout(p1)
        v1.addWidget(QLabel("<b>1.</b> Carpetas donde buscar sus programas (Escritorio, Descargas, Documentos y la"
                            " flash ya vienen puestas):"))
        fila = QHBoxLayout()
        self.lista = QListWidget()
        self.lista.setMaximumHeight(110)
        self.lista.addItems(aj.get("carpetas") or nucleo.carpetas_sugeridas())
        fila.addWidget(self.lista, 1)
        col = QVBoxLayout()
        for texto, accion in (("Agregar carpeta…", self.agregar_carpeta), ("Quitar carpeta", self.quitar_carpeta),
                              ("Volver a las de siempre", self.carpetas_por_defecto)):
            col.addWidget(self.boton(texto, accion))
        col.addStretch(1)
        fila.addLayout(col)
        v1.addLayout(fila)
        fila2 = QHBoxLayout()
        b = self.boton("2. Buscar mis programas", self.buscar, fila2)
        b.setStyleSheet("font-weight: bold; padding: 6px 14px;")
        self.info = QLabel("")
        fila2.addWidget(self.info, 1)
        v1.addLayout(fila2)
        self.tabla = QTableWidget(0, len(COLUMNAS))
        self.tabla.setHorizontalHeaderLabels(COLUMNAS)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabla.verticalHeader().setVisible(False)
        for j, ancho in enumerate([50, 190, 80, 420, 330, 60, 115, 75, 200]):
            self.tabla.setColumnWidth(j, ancho)
        self.tabla.itemChanged.connect(self._marca_cambio)
        self.tabla.cellDoubleClicked.connect(lambda i, _j: self.abrir_lugar(i))
        v1.addWidget(self.tabla, 1)
        leyenda = QLabel("Verde = última versión · Rojo = vieja · Gris = zip que ya no hace falta · "
                         "Amarillo = no se sabe, revísela (no se marca sola). Doble clic abre la carpeta.")
        leyenda.setWordWrap(True)
        v1.addWidget(leyenda)
        fila3 = QHBoxLayout()
        b = self.boton("3. Mover las marcadas a la cuarentena", self.mover, fila3,
                       "No se borra nada: se pueden devolver desde la pestaña Cuarentena.")
        b.setStyleSheet("font-weight: bold; padding: 6px 14px;")
        self.boton("Abrir dónde está", lambda: self.abrir_lugar(self.tabla.currentRow()), fila3)
        self.boton("Guardar lista en Excel", self.guardar_excel, fila3)
        self.resumen = QLabel("")
        fila3.addWidget(self.resumen, 1)
        v1.addLayout(fila3)
        pestanas.addTab(p1, "Buscar y limpiar")

        # ---------------- pestaña 2
        p2 = QWidget()
        v2 = QVBoxLayout(p2)
        v2.addWidget(QLabel("Lo que se movió a la cuarentena sigue ahí hasta que usted lo borre para siempre."
                            " Sus datos (correcciones, Excel, Word…) se guardaron aparte en Documentos\\"
                            f"{NOMBRE}\\Datos rescatados."))
        self.tabla_c = QTableWidget(0, 4)
        self.tabla_c.setHorizontalHeaderLabels(["Fecha", "Copias", "Espacio", "Carpeta"])
        self.tabla_c.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla_c.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        for j, ancho in enumerate([150, 70, 90, 700]):
            self.tabla_c.setColumnWidth(j, ancho)
        v2.addWidget(self.tabla_c, 1)
        fila4 = QHBoxLayout()
        self.boton("Actualizar lista", self.ver_cuarentenas, fila4)
        self.boton("Abrir carpeta", self.abrir_cuarentena, fila4)
        self.boton("Devolver todo a su lugar", self.devolver, fila4)
        self.boton("Borrar para siempre…", self.borrar, fila4)
        self.boton("Abrir datos rescatados", lambda: self.abrir(self._rescatados()), fila4)
        fila4.addStretch(1)
        v2.addLayout(fila4)
        pestanas.addTab(p2, "Cuarentena")
        pestanas.currentChanged.connect(lambda i: i == 1 and self.ver_cuarentenas())
        self.sesiones: list[dict] = []

    # ---------------------------------------------------------------- carpetas
    def carpetas(self) -> list[str]:
        return [self.lista.item(i).text() for i in range(self.lista.count())]

    def agregar_carpeta(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta donde buscar", str(Path.home()))
        if d and d not in self.carpetas():
            self.lista.addItem(str(Path(d)))

    def quitar_carpeta(self):
        for it in self.lista.selectedItems():
            self.lista.takeItem(self.lista.row(it))

    def carpetas_por_defecto(self):
        self.lista.clear()
        self.lista.addItems(nucleo.carpetas_sugeridas())

    def guardar_estado(self):
        try:
            _ajustes_ruta().write_text(json.dumps({"carpetas": self.carpetas()}, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass

    # ---------------------------------------------------------------- buscar
    def buscar(self):
        if self.ocupado():
            return
        if not self.carpetas():
            return self.aviso("Agregue al menos una carpeta.")
        self.guardar_estado()
        self.tabla.setRowCount(0)
        self.info.setText("Buscando…")
        self.en_segundo_plano(buscar_todo, self.carpetas(), al_terminar=self.mostrar)

    def mostrar(self, resultado):
        self.copias, self.catalogo, origen = resultado
        gen = self.catalogo.get("generado", "")[:10]
        de = {"internet": "recién consultada en GitHub", "guardado": "guardada (sin internet)",
              "incluido": "la que vino con el programa (sin internet)", "ninguno": "no hay (sin internet)"}[origen]
        self.info.setText(f"{len(self.copias)} copias encontradas. Lista de últimas versiones: {de}"
                          + (f", del {gen}." if gen else "."))
        self.tabla.blockSignals(True)
        self.tabla.setRowCount(len(self.copias))
        for i, c in enumerate(self.copias):
            marca = QTableWidgetItem()
            marca.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            marca.setCheckState(Qt.CheckState.Checked if c.marcar else Qt.CheckState.Unchecked)
            if c.es_este:
                marca.setFlags(Qt.ItemFlag.ItemIsSelectable)
            self.tabla.setItem(i, 0, marca)
            valores = [c.nombre + (" (zip)" if c.tipo == "zip" else ""), c.estado, c.porque, c.ruta, c.version,
                       c.fecha, nucleo.tam_legible(c.tam), ", ".join(c.datos_suyos)]
            for j, val in enumerate(valores, start=1):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                if j == 2:
                    it.setBackground(COLOR.get(c.estado, vq.GRIS))
                self.tabla.setItem(i, j, it)
        self.tabla.blockSignals(False)
        self._resumir()
        viejas = sum(1 for c in self.copias if c.marcar)
        if not self.copias:
            self.aviso("No se encontró ninguna copia de sus programas en esas carpetas.")
        elif not viejas:
            self.aviso("Todo está al día: no hay copias viejas marcadas para quitar.")

    def _marca_cambio(self, it):
        if it.column() == 0 and it.row() < len(self.copias):
            self.copias[it.row()].marcar = it.checkState() == Qt.CheckState.Checked
            self._resumir()

    def _resumir(self):
        m = [c for c in self.copias if c.marcar]
        self.resumen.setText(f"Marcadas: {len(m)} ({nucleo.tam_legible(sum(c.tam for c in m))} que se liberan)")

    def abrir_lugar(self, fila: int):
        if 0 <= fila < len(self.copias):
            c = self.copias[fila]
            self.abrir(c.ruta if c.tipo == "carpeta" else c.lugar)

    def guardar_excel(self):
        if not self.copias:
            return self.aviso("Primero busque sus programas.")
        ruta = rutas.carpeta_trabajo() / f"Copias de programas {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
        self.abrir(nucleo.guardar_excel(self.copias, ruta))

    # ---------------------------------------------------------------- mover
    def mover(self):
        if self.ocupado():
            return
        m = [c for c in self.copias if c.marcar]
        if not m:
            return self.aviso("No hay copias marcadas.")
        no_se = [c for c in m if c.estado in (nucleo.NO_SE, nucleo.ULTIMA)]
        texto = (f"Se van a mover {len(m)} copias ({nucleo.tam_legible(sum(c.tam for c in m))}) a la cuarentena.\n\n"
                 "No se borra nada: quedan en la carpeta _VERSIONES_VIEJAS_cuarentena y se pueden devolver.\n"
                 f"Si alguna tiene datos suyos adentro, se copian antes a Documentos\\{NOMBRE}\\Datos rescatados.")
        if no_se:
            texto += f"\n\nOjo: {len(no_se)} de ellas NO están marcadas como viejas (las marcó usted)."
        if not self.pregunta(texto + "\n\n¿Seguir?"):
            return
        self.en_segundo_plano(nucleo.mover_a_cuarentena, m, al_terminar=self._movido)

    def _movido(self, r):
        lineas = [f"Se movieron {len(r['movidas'])} copias a la cuarentena ({nucleo.tam_legible(r['bytes'])})."]
        if r["rescatados"]:
            lineas.append(f"Sus datos de {len(r['rescatados'])} copias se guardaron en Documentos\\{NOMBRE}"
                          "\\Datos rescatados.")
        if r["fallidas"]:
            lineas.append("\nNo se pudieron mover (quedaron como estaban):")
            lineas += [f"• {Path(ruta).name}: {motivo}" for ruta, motivo in r["fallidas"][:15]]
        self.aviso("\n".join(lineas))
        movidas = {id(c) for c in r["movidas"]}
        self.copias = [c for c in self.copias if id(c) not in movidas]
        self.mostrar((self.copias, self.catalogo, "guardado"))

    # ---------------------------------------------------------------- cuarentena
    def _rescatados(self) -> Path:
        d = rutas.carpeta_trabajo() / "Datos rescatados"
        d.mkdir(parents=True, exist_ok=True)
        return d

    def ver_cuarentenas(self):
        self.sesiones = nucleo.sesiones_en(self.carpetas())
        self.tabla_c.setRowCount(len(self.sesiones))
        for i, s in enumerate(self.sesiones):
            for j, val in enumerate([s["fecha"].replace("_", " "), str(s["cantidad"]), nucleo.tam_legible(s["bytes"]),
                                     s["ruta"]]):
                self.tabla_c.setItem(i, j, QTableWidgetItem(val))

    def _sesion(self) -> dict | None:
        i = self.tabla_c.currentRow()
        if not (0 <= i < len(self.sesiones)):
            self.aviso("Elija una fila de la lista.")
            return None
        return self.sesiones[i]

    def abrir_cuarentena(self):
        s = self._sesion()
        if s:
            self.abrir(s["ruta"])

    def devolver(self):
        s = self._sesion()
        if s and self.pregunta(f"¿Devolver las {s['cantidad']} copias de esta cuarentena a donde estaban?"):
            n, fallidas = nucleo.devolver_sesion(s["ruta"])
            extra = "".join(f"\n• {Path(a).name}: {b}" for a, b in fallidas[:10])
            self.aviso(f"Se devolvieron {n} copias." + (f"\nNo se pudieron devolver:{extra}" if extra else ""))
            self.ver_cuarentenas()

    def borrar(self):
        s = self._sesion()
        if not s:
            return
        if not self.pregunta(f"¿Borrar PARA SIEMPRE las {s['cantidad']} copias de esta cuarentena "
                             f"({nucleo.tam_legible(s['bytes'])})?\n\nYa no se podrán devolver."):
            return
        if not self.pregunta("Última confirmación: se borran para siempre. Sus datos rescatados en Documentos"
                             " NO se tocan.\n\n¿Borrar?"):
            return
        try:
            nucleo.borrar_sesion(s["ruta"])
            self.aviso("Borrado.")
        except OSError as e:
            self.error(f"No se pudo borrar todo (¿algún archivo abierto?):\n{e}")
        self.ver_cuarentenas()


# ---------------------------------------------------------------- diagnóstico (datos FICTICIOS)
def _copia_ficticia(base: Path, nombre: str, exe: str, contenido: bytes, extra: dict | None = None) -> Path:
    d = base / nombre
    (d / "_internal").mkdir(parents=True)
    (d / exe).write_bytes(contenido)
    for rel, texto in (extra or {}).items():
        (d / rel).parent.mkdir(parents=True, exist_ok=True)
        (d / rel).write_text(texto, encoding="utf-8")
    return d


def diagnostico(silencioso: bool) -> int:
    """Se prueba con copias FICTICIAS en una carpeta temporal (nunca toca sus carpetas)."""
    import zlib
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    nuevo, viejo = b"exe nuevo ficticio", b"exe viejo ficticio"
    cat = {"generado": "2026-12-01T00:00", "programas": {"generador-convenios": {
        "version": "2.0", "fecha": "2026-11-19", "exe_fecha": "2026-11-19T14:43", "exe_tam": len(nuevo),
        "exe_crc": zlib.crc32(nuevo), "archivos": ["GeneradorConvenios.exe", "LEEME.txt"], "conocidas": []}}}
    _copia_ficticia(tmp, "GeneradorConvenios", "GeneradorConvenios.exe", nuevo)
    v = _copia_ficticia(tmp / "viejas", "GeneradorConvenios", "GeneradorConvenios.exe", viejo,
                        {"datos/correcciones.sqlite": "x", "mi lista.xlsx": "x"})
    hace_un_mes = dt.datetime(2026, 10, 1).timestamp()
    os.utime(v / "GeneradorConvenios.exe", (hace_un_mes, hace_un_mes))
    with zipfile.ZipFile(tmp / "BuscadorIndice_v1.2.zip", "w") as z:
        z.writestr("BuscadorIndice/Abrir Buscador.bat", "@echo off")
    copias = dg.prueba("Buscar copias", lambda: nucleo.buscar(None, [str(tmp)]))
    dg.prueba("Encontró 3 copias", lambda: len(copias or []) == 3)
    nucleo.clasificar(copias or [], cat)
    for c in copias or []:
        c.datos_suyos = nucleo.datos_suyos(c, cat)
    estados = sorted(c.estado for c in copias or [])
    dg.prueba("Última y viejas bien", lambda: estados == [nucleo.VIEJA, nucleo.VIEJA, nucleo.ULTIMA] and "ok")
    dg.prueba("Datos suyos detectados", lambda: any("correcciones.sqlite" in " ".join(c.datos_suyos) for c in copias))
    dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(copias or [], tmp / "p.xlsx").exists())
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    cat_cargado, origen = catalogo.cargar(con_internet=False)
    dg.prueba("Lista de versiones incluida", lambda: f"{origen}, {len(cat_cargado.get('programas', {}))} programas",
              obligatoria=False)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
