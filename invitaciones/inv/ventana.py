"""Ventana del Generador de invitaciones (PySide6)."""
from __future__ import annotations

import datetime as dt
import json
import os
import shutil
import sys
import traceback
from pathlib import Path

from PySide6.QtCore import QDate, QLocale, Qt, QTimer, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QFont
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox, QDateEdit, QFileDialog, QFormLayout,
                               QGroupBox, QInputDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
                               QProgressDialog, QPushButton, QSpinBox, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from . import nucleo as N


def carpeta_programa() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def recurso(rel: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", carpeta_programa()))
    return base / rel


def carpeta_trabajo() -> Path:
    docs = Path.home() / "Documents"
    if not docs.exists():
        docs = Path.home() / "Documentos" if (Path.home() / "Documentos").exists() else Path.home()
    c = docs / "Generador de invitaciones"
    c.mkdir(parents=True, exist_ok=True)
    return c


PLANTILLA_NOMBRE = "Plantilla invitacion.docx"

PREDETERMINADOS = {
    "matriz": "",
    "plantilla": "",
    "prefijo": "IMI-UPC-{anio}-",
    "numero": 133,
    "cargo": "Representante de los moradores",
    "pertenece": "",
    "hora": "10h00",
    "lugar": "Coliseo de la Bola Amarilla (Av. Atahualpa y Calle Tobías Mena)",
    "firma_nombre": "Ing. María Cecilia Carrera",
    "firma_cargo": "DIRECTORA SUBROGANTE DE PARTICIPACIÓN CIUDADANA Y GOBERNABILIDAD",
    "agrupar": True,
    "numeracion": "seguida",
    "salida": "",
}

COLS = ["Oficio", "Tratamiento", "Nombre", "Cargo", "Calles (separe con ;)", "Aviso"]


def preparar_plantilla() -> Path:
    """La plantilla vive en Documentos para que sus cambios no se pierdan al actualizar."""
    destino = carpeta_trabajo() / PLANTILLA_NOMBRE
    if not destino.exists():
        shutil.copy2(recurso("plantilla") / PLANTILLA_NOMBRE, destino)
    return destino


class Ventana(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Generador de invitaciones {N.VERSION}")
        self.resize(1150, 800)
        self.ajustes_ruta = carpeta_trabajo() / "ajustes.json"
        self.aj = dict(PREDETERMINADOS)
        try:
            self.aj.update(json.loads(self.ajustes_ruta.read_text(encoding="utf-8")))
        except Exception:
            pass
        if not self.aj["plantilla"] or not Path(self.aj["plantilla"]).exists():
            self.aj["plantilla"] = str(preparar_plantilla())
        self.matriz = None
        self.invitaciones: list[N.Invitacion] = []
        self._llenando = False

        central = QWidget()
        self.setCentralWidget(central)
        v = QVBoxLayout(central)

        titulo = QLabel("1) Elija la matriz o lista Excel   2) Elija el oficio Word   3) Revise   4) Generar")
        f = QFont()
        f.setPointSize(11)
        f.setBold(True)
        titulo.setFont(f)
        v.addWidget(titulo)

        # --- archivos
        caja = QGroupBox("Archivos")
        fl = QFormLayout(caja)
        self.ed_matriz = QLineEdit(self.aj["matriz"])
        self.ed_matriz.setReadOnly(True)
        b1 = QPushButton("Elegir matriz Excel…")
        b1.clicked.connect(self.elegir_matriz)
        fila = QHBoxLayout()
        fila.addWidget(self.ed_matriz)
        fila.addWidget(b1)
        fl.addRow("Matriz o lista:", fila)

        self.ed_plantilla = QLineEdit(self.aj["plantilla"])
        self.ed_plantilla.setReadOnly(True)
        b2 = QPushButton("Elegir otro Word (cualquier oficio)…")
        b2.clicked.connect(self.elegir_plantilla)
        b3 = QPushButton("Abrir plantilla para editarla")
        b3.clicked.connect(lambda: self.abrir(self.ed_plantilla.text()))
        b4 = QPushButton("Volver a la plantilla original")
        b4.clicked.connect(self.plantilla_original)
        fila = QHBoxLayout()
        fila.addWidget(self.ed_plantilla)
        fila.addWidget(b2)
        fila.addWidget(b3)
        fila.addWidget(b4)
        fl.addRow("Plantilla Word:", fila)
        self.lb_campos = QLabel()
        self.lb_campos.setWordWrap(True)
        fl.addRow("", self.lb_campos)
        v.addWidget(caja)

        # --- datos comunes
        caja = QGroupBox("Datos del oficio (iguales para todas las invitaciones)")
        h = QHBoxLayout(caja)
        izq = QFormLayout()
        der = QFormLayout()
        h.addLayout(izq)
        h.addLayout(der)
        anio = dt.date.today().year
        self.ed_prefijo = QLineEdit(self.aj["prefijo"].replace("{anio}", str(anio)))
        self.sp_numero = QSpinBox()
        self.sp_numero.setRange(1, 999999)
        self.sp_numero.setValue(int(self.aj["numero"]))
        fila = QHBoxLayout()
        fila.addWidget(self.ed_prefijo)
        fila.addWidget(QLabel("primer número:"))
        fila.addWidget(self.sp_numero)
        izq.addRow("Código de oficio:", fila)
        self.cb_modo = QComboBox()
        for clave, texto in (("seguida", "Seguido: uno distinto para cada invitación (133, 134, 135…)"),
                             ("igual", "El mismo código para todas"),
                             ("sin", "Sin código de oficio (se quita la línea)")):
            self.cb_modo.addItem(texto, clave)
        i = self.cb_modo.findData(self.aj.get("numeracion", "seguida"))
        self.cb_modo.setCurrentIndex(max(0, i))
        self.bt_borrar_manual = QPushButton("Quitar los códigos escritos a mano")
        self.bt_borrar_manual.clicked.connect(self.borrar_manuales)
        fila = QHBoxLayout()
        fila.addWidget(self.cb_modo, 1)
        fila.addWidget(self.bt_borrar_manual)
        izq.addRow("Numeración:", fila)
        self.fecha = QDateEdit(QDate.currentDate())
        self.fecha.setCalendarPopup(True)
        self.fecha.setDisplayFormat("dd/MM/yyyy")
        izq.addRow("Fecha del oficio:", self.fecha)
        self.ed_cargo = QLineEdit(self.aj["cargo"])
        self.ed_cargo.editingFinished.connect(self.cargo_para_todos)
        izq.addRow("Cargo del destinatario:", self.ed_cargo)
        self.ed_pertenece = QLineEdit(self.aj["pertenece"])
        self.ed_pertenece.setPlaceholderText("la Parroquia San Francisco")
        izq.addRow("Calles pertenecientes a:", self.ed_pertenece)
        self.ed_firma = QLineEdit(self.aj["firma_nombre"])
        izq.addRow("Firma:", self.ed_firma)

        self.dia = QDateEdit(QDate.currentDate().addDays(4))
        self.dia.setCalendarPopup(True)
        self.dia.setLocale(QLocale(QLocale.Spanish, QLocale.Ecuador))
        self.dia.setDisplayFormat("dddd dd/MM/yyyy")
        der.addRow("Día del evento:", self.dia)
        self.ed_hora = QLineEdit(self.aj["hora"])
        der.addRow("Hora:", self.ed_hora)
        self.ed_lugar = QLineEdit(self.aj["lugar"])
        self.ed_lugar.setPlaceholderText("Coliseo de la Bola Amarilla (Av. Atahualpa y Calle Tobías Mena)")
        der.addRow("Lugar:", self.ed_lugar)
        self.ed_firma_cargo = QLineEdit(self.aj["firma_cargo"])
        der.addRow("Cargo de quien firma:", self.ed_firma_cargo)
        self.ck_agrupar = QCheckBox("Juntar en una sola invitación las calles del mismo representante")
        self.ck_agrupar.setChecked(bool(self.aj["agrupar"]))
        self.ck_agrupar.toggled.connect(self.rearmar)
        der.addRow("", self.ck_agrupar)
        v.addWidget(caja)

        # --- tabla
        self.lb_resumen = QLabel("Elija la matriz para ver las invitaciones.")
        v.addWidget(self.lb_resumen)
        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels(COLS)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setWordWrap(True)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        hh = self.tabla.horizontalHeader()
        for i, modo in enumerate([QHeaderView.ResizeToContents, QHeaderView.ResizeToContents,
                                  QHeaderView.Interactive, QHeaderView.Interactive, QHeaderView.Stretch,
                                  QHeaderView.Interactive]):
            hh.setSectionResizeMode(i, modo)
        self.tabla.setColumnWidth(2, 260)
        self.tabla.setColumnWidth(3, 220)
        self.tabla.setColumnWidth(5, 220)
        self.tabla.itemChanged.connect(self.celda_cambiada)
        v.addWidget(self.tabla, 1)

        # --- salida
        fila = QHBoxLayout()
        self.ed_salida = QLineEdit(self.aj["salida"])
        self.ed_salida.setPlaceholderText(str(carpeta_trabajo() / "Invitaciones"))
        b5 = QPushButton("Carpeta…")
        b5.clicked.connect(self.elegir_salida)
        self.bt_generar = QPushButton("  Generar invitaciones  ")
        self.bt_generar.setStyleSheet("font-weight:bold; font-size:12pt; padding:6px 18px;")
        self.bt_generar.clicked.connect(self.generar)
        self.bt_generar.setEnabled(False)
        fila.addWidget(QLabel("Guardar en:"))
        fila.addWidget(self.ed_salida, 1)
        fila.addWidget(b5)
        fila.addWidget(self.bt_generar)
        v.addLayout(fila)

        self.sp_numero.valueChanged.connect(self.renumerar)
        self.ed_prefijo.textChanged.connect(self.renumerar)
        self.cb_modo.currentIndexChanged.connect(self.renumerar)
        self.revisar_plantilla()
        if self.aj["matriz"] and Path(self.aj["matriz"]).exists():
            self.cargar_matriz(self.aj["matriz"], avisar=False)

    # ------------------------------------------------------------ utilidades
    def abrir(self, ruta):
        if ruta:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def guardar_ajustes(self):
        anio = str(self.fecha.date().year())
        self.aj.update({
            "matriz": self.ed_matriz.text(), "plantilla": self.ed_plantilla.text(),
            "prefijo": self.ed_prefijo.text().replace(anio, "{anio}"), "numero": self.sp_numero.value(),
            "cargo": self.ed_cargo.text(), "pertenece": self.ed_pertenece.text(), "hora": self.ed_hora.text(),
            "lugar": self.ed_lugar.text(), "firma_nombre": self.ed_firma.text(),
            "firma_cargo": self.ed_firma_cargo.text(), "agrupar": self.ck_agrupar.isChecked(),
            "numeracion": self.cb_modo.currentData(),
            "salida": self.ed_salida.text(),
        })
        try:
            self.ajustes_ruta.write_text(json.dumps(self.aj, ensure_ascii=False, indent=1), encoding="utf-8")
        except Exception:
            pass

    def closeEvent(self, e):
        self.guardar_ajustes()
        super().closeEvent(e)

    # ------------------------------------------------------------ archivos
    def elegir_matriz(self):
        inicio = str(Path(self.ed_matriz.text()).parent) if self.ed_matriz.text() else str(Path.home())
        ruta, _ = QFileDialog.getOpenFileName(self, "Elija la matriz Excel", inicio, "Excel (*.xlsx *.xlsm)")
        if ruta:
            self.cargar_matriz(ruta)

    def cargar_matriz(self, ruta, avisar=True):
        try:
            self.matriz = N.leer_matriz(ruta)
        except Exception as e:
            QMessageBox.warning(self, "Matriz", f"No se pudo leer la matriz:\n{e}\n\n¿Está abierta en Excel? "
                                                "Ciérrela e intente de nuevo.")
            return
        self.ed_matriz.setText(ruta)
        if not self.matriz.filas:
            QMessageBox.warning(self, "Matriz", "La matriz no tiene filas con calle o representante.")
        # "Pertenecientes a" sale del título o de la columna parroquia
        t = N.limpiar(self.matriz.titulo)
        if t and t.split(" ")[0].upper() in ("PARROQUIA", "BARRIO", "SECTOR", "COMUNIDAD"):
            p, _, resto = t.partition(" ")
            sugerido = f"{'el' if p.upper() == 'SECTOR' else 'la'} {N.nombre_propio(p)} {N.nombre_propio(resto)}"
            if p.upper() == "BARRIO":
                sugerido = f"el Barrio {N.nombre_propio(resto)}"
        else:
            parroquias = [f.parroquia for f in self.matriz.filas if f.parroquia]
            sugerido = f"la Parroquia {N.nombre_propio(parroquias[0])}" if parroquias else ""
        if sugerido:
            self.ed_pertenece.setText(sugerido)
        self.rearmar()
        self.guardar_ajustes()

    def elegir_plantilla(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Elija el oficio o plantilla Word", str(carpeta_trabajo()),
                                              "Word (*.docx)")
        if not ruta:
            return
        try:
            campos = N.campos_en_plantilla(ruta)
        except Exception as e:
            QMessageBox.warning(self, "Word", f"No se pudo abrir el Word:\n{e}\n\n¿Está abierto? Ciérrelo e "
                                              "intente de nuevo.")
            return
        if not campos:
            ruta = self.oficio_a_plantilla(ruta)
            if not ruta:
                return
        self.ed_plantilla.setText(ruta)
        self.revisar_plantilla()
        self.guardar_ajustes()

    def oficio_a_plantilla(self, ruta: str) -> str | None:
        """Un oficio común (sin campos {{...}}): se busca el nombre que dejaron de ejemplo y se cambia
        por {{NOMBRE}}. La plantilla queda en Documentos; el oficio original no se toca."""
        nombres = [f.representante for f in self.matriz.filas] if self.matriz else []
        encontrado = N.buscar_nombre_en_word(ruta, nombres) if nombres else None
        if encontrado:
            r = QMessageBox.question(
                self, "Oficio Word",
                f"En este oficio está escrito «{encontrado}», que es un nombre de su lista.\n\n"
                "En cada oficio se pondrá ahí el nombre de cada persona de la lista. ¿Está bien?\n\n"
                "(Si dice que No, podrá escribir otro texto a cambiar).")
            if r != QMessageBox.Yes:
                encontrado = None
        if not encontrado:
            texto, ok = QInputDialog.getText(
                self, "Oficio Word",
                "Copie aquí, tal como está en el Word, el nombre del destinatario de ejemplo\n"
                "(ese texto se cambiará por el nombre de cada persona de la lista):")
            if not ok or not texto.strip():
                return None
            encontrado = texto.strip()
        destino = carpeta_trabajo() / f"{Path(ruta).stem} (plantilla).docx"
        try:
            veces = N.convertir_en_plantilla(ruta, encontrado, destino)
        except PermissionError:
            QMessageBox.warning(self, "Oficio Word", f"No se pudo guardar:\n{destino}\n¿Está abierto en Word?")
            return None
        if not veces:
            QMessageBox.warning(self, "Oficio Word", f"No encontré «{encontrado}» en el Word. Revise que esté "
                                                     "escrito igual e intente de nuevo.")
            return None
        QMessageBox.information(self, "Oficio Word",
                                f"Listo. Se preparó la plantilla con su oficio:\n{destino}\n\n"
                                "Su Word original no se cambió.")
        return str(destino)

    def plantilla_original(self):
        destino = carpeta_trabajo() / PLANTILLA_NOMBRE
        if destino.exists():
            r = QMessageBox.question(self, "Plantilla", "¿Reemplazar la plantilla de Documentos por la original?\n"
                                                        "Se perderán los cambios que le hizo.")
            if r != QMessageBox.Yes:
                return
            try:
                shutil.copy2(destino, destino.with_name("Plantilla invitacion (anterior).docx"))
            except Exception:
                pass
        shutil.copy2(recurso("plantilla") / PLANTILLA_NOMBRE, destino)
        self.ed_plantilla.setText(str(destino))
        self.revisar_plantilla()
        self.guardar_ajustes()

    def campos(self) -> set:
        try:
            return N.campos_en_plantilla(self.ed_plantilla.text())
        except Exception:
            return set()

    def modo(self) -> str:
        """Si el Word no tiene {{OFICIO}}, no se gastan números de oficio."""
        return self.cb_modo.currentData() if "OFICIO" in self.campos() else "sin"

    def revisar_plantilla(self):
        try:
            campos = N.campos_en_plantilla(self.ed_plantilla.text())
        except Exception as e:
            self.lb_campos.setText(f"<span style='color:#b00'>No se pudo abrir la plantilla: {e}</span>")
            return False
        if not campos:
            self.lb_campos.setText("<span style='color:#b00'>Este Word no tiene campos {{...}}. Elíjalo con "
                                   "«Elegir otro Word…» y el programa lo prepara solo, o use "
                                   "«Volver a la plantilla original».</span>")
            return False
        desconocidos = campos - set(N.CAMPOS)
        txt = "Campos que se llenan: " + ", ".join("{{%s}}" % c for c in N.CAMPOS if c in campos)
        if desconocidos:
            txt += ("<br><span style='color:#b00'>Campos que el programa no conoce (quedarán igual): "
                    + ", ".join(sorted(desconocidos)) + "</span>")
        if "OFICIO" not in campos:
            txt += " (este Word no lleva número de oficio: no se gastan números)"
        self.lb_campos.setText(txt)
        if hasattr(self, "cb_modo"):
            self.cb_modo.setEnabled("OFICIO" in campos)
            # lo que este Word no usa queda en gris (no hace falta llenarlo)
            for campo, widgets in (("OFICIO", [self.bt_borrar_manual]), ("FECHA", [self.fecha]),
                                   ("CARGO", [self.ed_cargo]), ("PERTENECE", [self.ed_pertenece]),
                                   ("FIRMA_NOMBRE", [self.ed_firma]), ("DIA", [self.dia]),
                                   ("HORA", [self.ed_hora]), ("LUGAR", [self.ed_lugar]),
                                   ("FIRMA_CARGO", [self.ed_firma_cargo]), ("CALLES", [self.ck_agrupar])):
                for wdg in widgets:
                    wdg.setEnabled(campo in campos)
            self.renumerar()
        return True

    def elegir_salida(self):
        ruta = QFileDialog.getExistingDirectory(self, "Carpeta donde guardar", self.ed_salida.text() or
                                                str(carpeta_trabajo()))
        if ruta:
            self.ed_salida.setText(ruta)

    # ------------------------------------------------------------ tabla
    def rearmar(self):
        if not self.matriz:
            return
        self.invitaciones = N.armar_invitaciones(self.matriz, self.ed_cargo.text(), self.ck_agrupar.isChecked())
        self.revisar_plantilla()
        self.llenar_tabla()

    def llenar_tabla(self):
        self._llenando = True
        self.tabla.setRowCount(len(self.invitaciones))
        amarillo = QColor("#fff2a8")
        cods = self.codigos()
        for i, inv in enumerate(self.invitaciones):
            valores = [cods[i], inv.tratamiento, inv.nombre, inv.cargo, " ; ".join(inv.calles),
                       inv.aviso]
            for j, t in enumerate(valores):
                it = QTableWidgetItem(t)
                if j == 5:
                    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                if inv.aviso:
                    it.setBackground(amarillo)
                self.tabla.setItem(i, j, it)
        self._llenando = False
        self.renumerar()
        QTimer.singleShot(0, self.tabla, self.tabla.resizeRowsToContents)
        avisos = sum(1 for i in self.invitaciones if i.aviso)
        filas = len(self.matriz.filas) if self.matriz else 0
        txt = (f"<b>{len(self.invitaciones)} invitaciones</b> a partir de {filas} filas de la matriz. "
               "Puede corregir cualquier dato con doble clic antes de generar (también el código de oficio "
               "de una sola invitación; si lo borra, esa invitación sale sin código).")
        if avisos:
            txt += f" <span style='background:#fff2a8'>&nbsp;{avisos} en amarillo: revíselas.&nbsp;</span>"
        self.lb_resumen.setText(txt)
        self.bt_generar.setEnabled(bool(self.invitaciones))

    def codigos(self) -> list[str]:
        return N.codigos(self.invitaciones, self.ed_prefijo.text(), self.sp_numero.value(), self.modo())

    def renumerar(self, *_):
        self._llenando = True
        cods = self.codigos()
        azul = QColor("#cfe5ff")
        for i in range(min(self.tabla.rowCount(), len(cods))):
            it = self.tabla.item(i, 0)
            if it:
                inv = self.invitaciones[i]
                it.setText(cods[i] if cods[i] else "(sin código)")
                if inv.oficio_manual is not None:
                    it.setBackground(azul)
                    it.setToolTip("Escrito a mano")
                else:
                    it.setBackground(QColor("#fff2a8") if inv.aviso else QColor("white"))
                    it.setToolTip("")
        self.sp_numero.setEnabled(self.modo() != "sin")
        self.ed_prefijo.setEnabled(self.modo() != "sin")
        self._llenando = False

    def borrar_manuales(self):
        for inv in self.invitaciones:
            inv.oficio_manual = None
        self.renumerar()

    def celda_cambiada(self, it):
        if self._llenando:
            return
        inv = self.invitaciones[it.row()]
        t = it.text().strip()
        col = it.column()
        if col == 0:
            inv.oficio_manual = "" if t == "(sin código)" else t
            self.renumerar()
        elif col == 1:
            inv.tratamiento = t
        elif col == 2:
            inv.nombre = t
        elif col == 3:
            inv.cargo = t
        elif col == 4:
            inv.calles = [N.limpiar(c) for c in t.split(";") if N.limpiar(c)]

    def cargo_para_todos(self):
        for inv in self.invitaciones:
            inv.cargo = self.ed_cargo.text()
        if self.invitaciones:
            self.llenar_tabla()

    # ------------------------------------------------------------ generar
    def comunes(self) -> dict:
        f = self.fecha.date()
        d = self.dia.date()
        return {
            "FECHA": N.fecha_larga(dt.date(f.year(), f.month(), f.day())),
            "DIA": N.fecha_larga(dt.date(d.year(), d.month(), d.day()), con_dia=True),
            "HORA": self.ed_hora.text().strip(),
            "LUGAR": self.ed_lugar.text().strip(),
            "PERTENECE": self.ed_pertenece.text().strip(),
            "FIRMA_NOMBRE": self.ed_firma.text().strip(),
            "FIRMA_CARGO": self.ed_firma_cargo.text().strip(),
        }

    def generar(self):
        if not self.revisar_plantilla():
            QMessageBox.warning(self, "Plantilla", "La plantilla Word no tiene campos para llenar.")
            return
        campos = self.campos()
        faltan = [n for n, c, ed in (("Lugar", "LUGAR", self.ed_lugar), ("Hora", "HORA", self.ed_hora),
                                     ("Calles pertenecientes a", "PERTENECE", self.ed_pertenece))
                  if c in campos and not ed.text().strip()]
        if faltan:
            QMessageBox.warning(self, "Faltan datos", "Llene: " + ", ".join(faltan))
            return
        sin_nombre = [i for i in self.invitaciones if not i.nombre]
        if sin_nombre:
            r = QMessageBox.question(self, "Sin representante",
                                     f"{len(sin_nombre)} invitación(es) no tienen nombre del representante.\n"
                                     "¿Generarlas igual (con el nombre en blanco)?")
            if r != QMessageBox.Yes:
                return
        base = Path(self.ed_salida.text().strip() or carpeta_trabajo() / "Invitaciones")
        etiqueta = N.nombre_archivo(Path(self.ed_matriz.text()).stem)
        carpeta = base / f"{etiqueta} - {dt.datetime.now():%Y-%m-%d %H.%M}"
        prog = QProgressDialog("Generando invitaciones…", None, 0, len(self.invitaciones), self)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)

        def avance(k, total):
            prog.setValue(k)
            QApplication.processEvents()

        try:
            r = N.generar(self.invitaciones, self.ed_plantilla.text(), carpeta, self.comunes(),
                          self.ed_prefijo.text(), self.sp_numero.value(), True, avance, self.modo())
        except PermissionError as e:
            prog.close()
            QMessageBox.warning(self, "Error", f"No se pudo guardar (¿hay un Word abierto?):\n{e}")
            return
        except Exception as e:
            prog.close()
            QMessageBox.critical(self, "Error", f"{e}\n\n{traceback.format_exc()[-1500:]}")
            return
        prog.close()
        usados = [c for c in (i.oficio for i in self.invitaciones) if c]
        if not usados:
            rango = "sin código de oficio"
        elif len(set(usados)) == 1:
            rango = f"todas con el código {usados[0]}"
        else:
            rango = f"códigos {usados[0]} al {usados[-1]}"
        self.sp_numero.setValue(r["siguiente"])  # la próxima vez sigue la numeración
        self.guardar_ajustes()
        final = (f"\n\nEl próximo número de oficio quedó en {r['siguiente']}." if "OFICIO" in campos else "")
        QMessageBox.information(
            self, "Listo",
            f"Se generaron {len(r['archivos'])} invitaciones ({rango}).\n\n"
            f"• Un Word por invitación\n• «TODAS LAS INVITACIONES (para imprimir).docx»\n"
            f"• «Registro de oficios.xlsx»\n\nCarpeta:\n{carpeta}{final}")
        self.abrir(carpeta)


def diagnostico(silencioso: bool) -> int:
    """Prueba sin ventana: arma una matriz de ejemplo y genera las invitaciones."""
    import tempfile

    import openpyxl
    log = carpeta_programa() / "logs"
    log.mkdir(exist_ok=True)
    lineas = [f"Generador de invitaciones {N.VERSION} - diagnóstico {dt.datetime.now():%Y-%m-%d %H:%M}"]
    ok = True
    try:
        tmp = Path(tempfile.mkdtemp())
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["PARROQUIA DE PRUEBA"])
        ws.append([1, "PRUEBA", "CALLE UNO", "JUAN PEREZ"])
        ws.append([2, "PRUEBA", "CALLE DOS", "JUAN PEREZ"])
        ws.append([3, "PRUEBA", "CALLE TRES", "MARIA LOPEZ"])
        wb.save(tmp / "m.xlsx")
        m = N.leer_matriz(tmp / "m.xlsx")
        invs = N.armar_invitaciones(m, "Representante")
        plantilla = recurso("plantilla") / PLANTILLA_NOMBRE
        lineas.append(f"Plantilla incluida: {plantilla.exists()}")
        r = N.generar(invs, plantilla, tmp / "out", {"FECHA": "1 de enero de 2026", "DIA": "Lunes",
                                                    "HORA": "10h00", "LUGAR": "X", "PERTENECE": "la Parroquia X",
                                                    "FIRMA_NOMBRE": "F", "FIRMA_CARGO": "C"}, "P-", 1)
        lineas.append(f"Invitaciones generadas: {len(r['archivos'])} (esperadas 2)")
        ok = len(r["archivos"]) == 2 and r["todas"].exists()
        import docx
        texto = "\n".join(p.text for p in docx.Document(str(r["archivos"][0])).paragraphs)
        ok = ok and "Juan Perez" in texto and "{{" not in texto and "CALLE UNO y CALLE DOS." in texto
        shutil.rmtree(tmp, ignore_errors=True)
    except Exception:
        ok = False
        lineas.append(traceback.format_exc())
    lineas.append("RESULTADO: " + ("OK" if ok else "FALLÓ"))
    (log / "diagnostico.txt").write_text("\n".join(lineas), encoding="utf-8")
    if not silencioso:
        app = QApplication.instance() or QApplication(sys.argv)
        QMessageBox.information(None, "Diagnóstico", "\n".join(lineas))
    return 0 if ok else 1


def main() -> int:
    if "--diagnostico" in sys.argv:
        return diagnostico("--silencioso" in sys.argv)
    # versión nueva al abrir (si hay) y caducidad sin aviso previo (David 2026-12-03)
    import autoactualizar
    from caducidad import Caducidad, detener_si_vencio
    autoactualizar.al_abrir()
    detener_si_vencio(Caducidad("Generador de invitaciones", N.ULTIMO_DIA))
    QLocale.setDefault(QLocale(QLocale.Spanish, QLocale.Ecuador))
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    try:
        w = Ventana()
    except Exception:
        QMessageBox.critical(None, "Error", traceback.format_exc()[-2000:])
        return 1
    w.show()
    return app.exec()
