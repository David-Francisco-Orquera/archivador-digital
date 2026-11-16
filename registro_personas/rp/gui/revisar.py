"""Pantalla 2: Revisar. Se ve la fila recortada de la hoja y sus datos; Enter = correcto y siguiente."""
from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QCheckBox, QComboBox, QCompleter, QFormLayout, QGridLayout, QGroupBox,
                               QHBoxLayout, QLabel, QLineEdit, QMessageBox, QScrollArea, QSpinBox,
                               QVBoxLayout, QWidget)

from .. import procesar
from ..base import CAMPOS, Base
from ..hojas import ETNIA, PRIORITARIO, SEXO
from ..textos import (PARROQUIAS, arreglar_celular, nombre_bonito, problema_cedula, problema_celular,
                      separar_barrio, solo_digitos)
from .comun import ayuda, boton, imagen, titulo


class PantallaRevisar(QWidget):
    cambio = Signal()  # algo se guardó: las demás pantallas se actualizan

    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        self.ids: list[str] = []
        self.pos = 0
        self.fila_actual = None
        self.hoja_actual = None
        self._llenando = False
        self._auto: set[str] = set()  # campos llenados por la máquina o la base (no por la persona)

        v = QVBoxLayout(self)
        arriba = QHBoxLayout()
        arriba.addWidget(titulo("Revisar"))
        arriba.addStretch()
        self.filtro = QComboBox()
        self.filtro.addItems(["Solo pendientes", "Todas las filas"])
        self.documento = QComboBox()
        self.documento.setMinimumWidth(260)
        self.filtro.currentIndexChanged.connect(self.recargar)
        self.documento.currentIndexChanged.connect(self.recargar)
        arriba.addWidget(QLabel("Mostrar:"))
        arriba.addWidget(self.filtro)
        arriba.addWidget(QLabel("Documento:"))
        arriba.addWidget(self.documento)
        v.addLayout(arriba)

        nav = QHBoxLayout()
        self.lbl_pos = QLabel("")
        self.lbl_pos.setObjectName("resumen")
        b_ant, b_sig = boton("◀ Anterior"), boton("Saltar ▶")
        b_ant.clicked.connect(lambda: self.mover(-1))
        b_sig.clicked.connect(lambda: self.mover(1))
        nav.addWidget(self.lbl_pos, 1)
        nav.addWidget(b_ant)
        nav.addWidget(b_sig)
        v.addLayout(nav)

        # datos de la hoja (encabezado impreso)
        caja_hoja = QGroupBox("Datos de la hoja (se aplican a todas sus filas)")
        gh = QGridLayout(caja_hoja)
        self.img_enc = QLabel()
        self.img_enc.setObjectName("recorte")
        self.img_enc.setAlignment(Qt.AlignCenter)
        self.h_parroquia = QComboBox()
        self.h_parroquia.setEditable(True)
        self.h_parroquia.addItems([""] + PARROQUIAS)
        self.h_fecha = QLineEdit()
        self.h_fecha.setPlaceholderText("AAAA-MM-DD")
        self.h_tema = QLineEdit()
        self.h_barrio = QComboBox()
        self.h_barrio.setEditable(True)
        gh.addWidget(self.img_enc, 0, 0, 1, 8)
        for i, (t, w) in enumerate([("Parroquia:", self.h_parroquia), ("Fecha:", self.h_fecha),
                                    ("Tema:", self.h_tema), ("Barrio:", self.h_barrio)]):
            gh.addWidget(QLabel(t), 1, i * 2)
            gh.addWidget(w, 1, i * 2 + 1)
        gh.setColumnStretch(5, 1)
        for w in (self.h_fecha, self.h_tema):
            w.editingFinished.connect(self._guardar_hoja)
        self.h_parroquia.currentTextChanged.connect(lambda _t: self._guardar_hoja())
        self.h_barrio.lineEdit().editingFinished.connect(self._guardar_hoja)
        v.addWidget(caja_hoja)

        # recorte de la fila
        self.img_fila = QLabel("No hay filas para revisar.")
        self.img_fila.setObjectName("recorte")
        self.img_fila.setAlignment(Qt.AlignCenter)
        self.img_fila.setMinimumHeight(110)
        self.marco = marco = QScrollArea()
        marco.setWidget(self.img_fila)
        marco.setWidgetResizable(True)
        marco.setMinimumHeight(150)
        v.addWidget(marco, 1)

        # formulario
        form = QGridLayout()
        self.campos: dict[str, QWidget] = {}
        self.cedula = QLineEdit()
        self.nombres = QLineEdit()
        self.celular = QLineEdit()
        self.correo = QLineEdit()
        self.barrio = QComboBox()
        self.barrio.setEditable(True)
        self.barrio.setInsertPolicy(QComboBox.NoInsert)
        self.direccion = QLineEdit()
        self.parroquia = QComboBox()
        self.parroquia.setEditable(True)
        self.parroquia.addItems([""] + PARROQUIAS)
        self.sexo = QComboBox()
        self.sexo.addItems([""] + list(SEXO.values()))
        self.etnia = QComboBox()
        self.etnia.setEditable(True)
        self.etnia.addItems([""] + list(ETNIA.values()))
        self.prioritario = QComboBox()
        self.prioritario.setEditable(True)
        self.prioritario.addItems([""] + list(PRIORITARIO.values()))
        self.observacion = QLineEdit()
        self.campos = {"cedula": self.cedula, "nombres": self.nombres, "celular": self.celular,
                       "correo": self.correo, "barrio": self.barrio, "direccion": self.direccion,
                       "parroquia": self.parroquia, "sexo": self.sexo, "etnia": self.etnia,
                       "prioritario": self.prioritario, "observacion": self.observacion}
        self.lbl_cedula = QLabel("")
        self.lbl_celular = QLabel("")
        izq, der = QFormLayout(), QFormLayout()
        izq.addRow("Cédula:", self.cedula)
        izq.addRow("", self.lbl_cedula)
        izq.addRow("Nombres y apellidos:", self.nombres)
        izq.addRow("Celular:", self.celular)
        izq.addRow("", self.lbl_celular)
        izq.addRow("Correo:", self.correo)
        der.addRow("Barrio:", self.barrio)
        der.addRow("Dirección:", self.direccion)
        der.addRow("Parroquia:", self.parroquia)
        der.addRow("Sexo:", self.sexo)
        der.addRow("Grupo étnico:", self.etnia)
        der.addRow("Grupo prioritario:", self.prioritario)
        der.addRow("Observación:", self.observacion)
        form.addLayout(izq, 0, 0)
        form.addLayout(der, 0, 1)
        v.addLayout(form)

        self.lbl_base = QLabel("")
        self.lbl_base.setObjectName("info")
        self.lbl_base.setWordWrap(True)
        self.lbl_base.hide()
        v.addWidget(self.lbl_base)
        v.addWidget(ayuda("Amarillo = lo leyó la máquina, compárelo con la imagen.  Verde = tomado de la base "
                          "(la persona ya estaba registrada).  Enter = guardar y pasar a la siguiente."))

        botones = QHBoxLayout()
        self.b_guardar = boton("✔ Correcto, siguiente (Enter)", principal=True)
        self.b_vacia = boton("Fila vacía o tachada (F8)")
        self.b_pend = boton("Volver a pendiente")
        self.chk_auto = QCheckBox("Pasar sola a la siguiente")
        self.chk_auto.setChecked(True)
        self.b_guardar.clicked.connect(self.guardar)
        self.b_vacia.clicked.connect(lambda: self.guardar(estado="vacia"))
        self.b_pend.clicked.connect(self.volver_pendiente)
        botones.addWidget(self.b_guardar)
        botones.addWidget(self.b_vacia)
        botones.addWidget(self.b_pend)
        botones.addStretch()
        self.sin_tabla = boton("Páginas que no parecen formulario…")
        self.sin_tabla.clicked.connect(self._paginas_sin_tabla)
        botones.addWidget(self.sin_tabla)
        v.addLayout(botones)

        QShortcut(QKeySequence("F8"), self, activated=lambda: self.guardar(estado="vacia"))
        QShortcut(QKeySequence("PgDown"), self, activated=lambda: self.mover(1))
        QShortcut(QKeySequence("PgUp"), self, activated=lambda: self.mover(-1))
        for w in (self.cedula, self.nombres, self.celular, self.correo, self.direccion, self.observacion):
            w.returnPressed.connect(self.guardar)
        for c in (self.barrio, self.parroquia, self.etnia, self.prioritario):
            c.lineEdit().returnPressed.connect(self.guardar)
        self.cedula.textEdited.connect(self._cedula_cambio)
        self.celular.textEdited.connect(self._celular_cambio)
        self.barrio.currentTextChanged.connect(self._barrio_cambio)
        for k, w in self.campos.items():
            señal = w.textEdited if isinstance(w, QLineEdit) else w.currentTextChanged
            señal.connect(lambda _t, k=k: self._editado(k))
        self.actualizar_listas()

    # ------------------------------------------------------------------ datos
    def actualizar_listas(self):
        barrios = self.base.nombres_barrios()
        for combo in (self.barrio, self.h_barrio):
            actual = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItems([""] + barrios)
            comp = QCompleter(barrios, combo)
            comp.setCaseSensitivity(Qt.CaseInsensitive)
            comp.setFilterMode(Qt.MatchContains)
            combo.setCompleter(comp)
            combo.setEditText(actual)
            combo.blockSignals(False)
        docs = self.base.con.execute("SELECT hash, nombre FROM documentos ORDER BY cargado_en DESC").fetchall()
        actual = self.documento.currentData()
        self.documento.blockSignals(True)
        self.documento.clear()
        self.documento.addItem("Todos", "")
        for d in docs:
            self.documento.addItem(d["nombre"], d["hash"])
        i = self.documento.findData(actual)
        self.documento.setCurrentIndex(max(0, i))
        self.documento.blockSignals(False)
        n = self.base.con.execute("SELECT COUNT(*) FROM hojas WHERE reconocida=0 AND id NOT IN "
                                  "(SELECT hoja FROM filas)").fetchone()[0]
        self.sin_tabla.setVisible(n > 0)
        self.sin_tabla.setText(f"Páginas que no parecen formulario ({n})…")

    def recargar(self):
        actual = self.ids[self.pos] if self.ids and self.pos < len(self.ids) else None
        self.ids = self.base.filas_para_revisar(self.filtro.currentIndex() == 0, self.documento.currentData() or "")
        self.pos = self.ids.index(actual) if actual in self.ids else 0
        self.mostrar()

    def mover(self, paso: int):
        if not self.ids:
            return
        self.pos = max(0, min(len(self.ids) - 1, self.pos + paso))
        self.mostrar()

    def mostrar(self):
        pendientes = self.base.resumen()["pendientes"]
        if not self.ids:
            self.fila_actual = None
            self.img_fila.setPixmap(QPixmap_vacio())
            self.img_fila.setText("¡No hay filas pendientes! 🎉" if self.filtro.currentIndex() == 0
                                  else "No hay filas. Cargue PDFs en «1. Procesar hojas».")
            self.lbl_pos.setText(f"Pendientes en toda la base: {pendientes}")
            for w in self.campos.values():
                w.setEnabled(False)
            self.b_guardar.setEnabled(False)
            return
        for w in self.campos.values():
            w.setEnabled(True)
        self.b_guardar.setEnabled(True)
        f = self.base.fila(self.ids[self.pos])
        h = self.base.hoja(f["hoja"])
        self.fila_actual, self.hoja_actual = f, h
        doc = self.base.documento(h["documento"])
        estado = {"pendiente": "pendiente", "revisada": f"revisada por {f['revisado_por']}",
                  "vacia": "vacía"}.get(f["estado"], f["estado"])
        self.lbl_pos.setText(f"Fila {self.pos + 1} de {len(self.ids)}   ·   {doc['nombre'] if doc else ''}, "
                             f"hoja {h['pagina']}, renglón {f['numero']}   ·   {estado}   ·   "
                             f"pendientes en total: {pendientes}")
        ancho = max(600, self.marco.viewport().width() - 12)
        pm = imagen(self.base.ruta_recorte(f["id"]), ancho, agrandar=True, alto_max=220) or \
            imagen(self.base.ruta_pagina(h["id"]), ancho)
        if pm:
            self.img_fila.setPixmap(pm)
        else:
            self.img_fila.setPixmap(QPixmap_vacio())
            self.img_fila.setText(("Viene de un Excel:\n" + f["origen_texto"]) if f["origen_texto"] else "(sin imagen)")
        pe = imagen(self.base.ruta_encabezado(h["id"]), max(500, self.img_enc.width() - 10))
        if pe:
            self.img_enc.setPixmap(pe.scaledToHeight(min(pe.height(), 90)))
        self._llenando = True
        self.h_parroquia.setCurrentText(h["parroquia"] or "")
        self.h_fecha.setText(h["fecha"] or "")
        self.h_tema.setText(h["tema"] or "")
        self.h_tema.setCursorPosition(0)
        self.h_barrio.setCurrentText(h["barrio"] or "")
        self._llenar_formulario(f, h)
        self._llenando = False
        self.cedula.setFocus()
        self.cedula.selectAll()

    def _llenar_formulario(self, f, h):
        self._auto = set()
        if f["estado"] in ("revisada", "vacia") or f["origen_texto"]:
            valores = {k: f[k] or "" for k in CAMPOS}
        else:
            valores = {k: "" for k in CAMPOS}
            valores.update(cedula=f["sug_cedula"] or "", celular=f["sug_celular"] or "", sexo=f["sug_sexo"] or "",
                           etnia=f["sug_etnia"] or "", prioritario=f["sug_prioritario"] or "",
                           barrio=h["barrio"] or "")
            valores["parroquia"] = h["parroquia"] or self.base.parroquia_de_barrio(valores["barrio"])
            self._auto = {k for k in ("cedula", "celular", "sexo", "etnia", "prioritario", "barrio", "parroquia")
                          if valores[k]}
        for k, w in self.campos.items():
            if isinstance(w, QLineEdit):
                w.setText(valores[k])
            else:
                w.setCurrentText(valores[k])
            self._marcar(k, "sugerido" if k in self._auto and k in ("cedula", "celular") else "")
        self._validar()
        self._buscar_en_base(llenar=f["estado"] == "pendiente")

    def _marcar(self, k: str, tipo: str):
        w = self.campos[k]
        w.setProperty("sugerido", tipo == "sugerido")
        w.setProperty("debase", tipo == "debase")
        w.style().unpolish(w)
        w.style().polish(w)

    def _editado(self, k: str):
        if self._llenando:
            return
        self._auto.discard(k)
        self._marcar(k, "")

    def _validar(self):
        p = problema_cedula(self.cedula.text())
        self.lbl_cedula.setText("✔ cédula válida" if not p else "✖ " + p)
        self.lbl_cedula.setObjectName("bien" if not p else "aviso")
        p2 = problema_celular(self.celular.text())
        self.lbl_celular.setText("✖ " + p2 if p2 else "")
        self.lbl_celular.setObjectName("aviso")
        for w in (self.lbl_cedula, self.lbl_celular):
            w.style().unpolish(w)
            w.style().polish(w)

    def _cedula_cambio(self, _t):
        self._validar()
        self._buscar_en_base(llenar=True)

    def _celular_cambio(self, _t):
        self._validar()

    def _buscar_en_base(self, llenar: bool):
        p = self.base.persona_por_cedula(self.cedula.text()) if not problema_cedula(self.cedula.text()) else None
        if p and self.fila_actual is not None and p["filas"] == [self.fila_actual["id"]]:
            p = None  # es esta misma fila
        if not p:
            self.lbl_base.hide()
            return
        self.lbl_base.setText(f"Esta persona ya está en la base: <b>{p['nombres']}</b> · {p['celular'] or 'sin celular'}"
                              f" · {p['barrio'] or 'sin barrio'} · {p['parroquia'] or 'sin parroquia'} "
                              f"(registrada {p['veces']} vez/veces, revisó {', '.join(p['revisado_por'])}). "
                              "Los campos vacíos se completaron con esos datos (en verde).")
        self.lbl_base.show()
        if not llenar:
            return
        self._llenando = True
        for k in ("nombres", "celular", "correo", "barrio", "direccion", "parroquia", "sexo", "etnia"):
            w = self.campos[k]
            vacio = (w.text() if isinstance(w, QLineEdit) else w.currentText()).strip() == ""
            if (vacio or k in self._auto) and p.get(k):
                if isinstance(w, QLineEdit):
                    w.setText(p[k])
                else:
                    w.setCurrentText(p[k])
                self._auto.add(k)
                self._marcar(k, "debase")
        self._llenando = False
        self._validar()

    def _barrio_cambio(self, texto: str):
        if self._llenando:
            return
        par = self.base.parroquia_de_barrio(texto)
        if par and (not self.parroquia.currentText().strip() or "parroquia" in self._auto):
            self._llenando = True
            self.parroquia.setCurrentText(par)
            self._auto.add("parroquia")
            self._marcar("parroquia", "debase")
            self._llenando = False

    def _guardar_hoja(self):
        if self._llenando or self.hoja_actual is None:
            return
        self.base.editar_hoja(self.hoja_actual["id"], {
            "parroquia": self.h_parroquia.currentText().strip(), "fecha": self.h_fecha.text().strip(),
            "tema": self.h_tema.text().strip(), "barrio": self.h_barrio.currentText().strip()})
        self.hoja_actual = self.base.hoja(self.hoja_actual["id"])

    # ------------------------------------------------------------------ guardar
    def valores(self) -> dict:
        d = {}
        for k, w in self.campos.items():
            d[k] = (w.text() if isinstance(w, QLineEdit) else w.currentText()).strip()
        d["celular"] = arreglar_celular(d["celular"]) if d["celular"] else ""
        d["nombres"] = nombre_bonito(d["nombres"])
        # "Miravalle la troncal" escrito en barrio: separa el barrio de la dirección
        if d["barrio"] and d["barrio"].upper() not in {b.upper() for b in self.base.nombres_barrios()}:
            b, resto = separar_barrio(d["barrio"], self.base.nombres_barrios())
            if b:
                d["barrio"] = b
                d["direccion"] = (resto + " " + d["direccion"]).strip()
        return d

    def guardar(self, estado: str = "revisada"):
        if self.fila_actual is None:
            return
        self._guardar_hoja()
        d = self.valores()
        if estado == "revisada":
            if not d["cedula"] and not d["nombres"]:
                r = QMessageBox.question(self, "Fila sin datos", "No tiene cédula ni nombre.\n¿La marco como vacía o tachada?")
                if r != QMessageBox.Yes:
                    return
                estado = "vacia"
            elif d["cedula"] and problema_cedula(d["cedula"]):
                r = QMessageBox.question(
                    self, "Revise la cédula",
                    f"La cédula {solo_digitos(d['cedula'])} {problema_cedula(d['cedula'])}.\n\n"
                    "Compárela con la imagen. Si en la hoja está escrita así, puede guardarla igual "
                    "(quedará marcada para revisar).\n\n¿Guardar igual?")
                if r != QMessageBox.Yes:
                    self.cedula.setFocus()
                    return
        self.base.guardar_revision(self.fila_actual["id"], d, estado)
        self.cambio.emit()
        self._siguiente()

    def _siguiente(self):
        if self.filtro.currentIndex() == 0:
            hecho = self.ids.pop(self.pos)  # ya no está pendiente
            _ = hecho
            if self.pos >= len(self.ids):
                self.pos = max(0, len(self.ids) - 1)
        elif self.chk_auto.isChecked() and self.pos < len(self.ids) - 1:
            self.pos += 1
        self.mostrar()

    def volver_pendiente(self):
        if self.fila_actual is None or self.fila_actual["estado"] == "pendiente":
            return
        self.base.guardar_revision(self.fila_actual["id"], self.valores(), "pendiente")
        self.cambio.emit()
        self.mostrar()

    def _paginas_sin_tabla(self):
        from PySide6.QtWidgets import QDialog, QDialogButtonBox
        hs = self.base.con.execute("SELECT h.*, d.nombre FROM hojas h JOIN documentos d ON d.hash=h.documento "
                                   "WHERE reconocida=0 AND h.id NOT IN (SELECT hoja FROM filas)").fetchall()
        if not hs:
            return
        h = hs[0]
        dlg = QDialog(self)
        dlg.setWindowTitle("Página que no parece formulario")
        lv = QVBoxLayout(dlg)
        lv.addWidget(QLabel(f"{h['nombre']}, página {h['pagina']} (quedan {len(hs)})"))
        img = QLabel()
        pm = imagen(self.base.ruta_pagina(h["id"]), 900)
        if pm:
            img.setPixmap(pm.scaledToHeight(min(pm.height(), 600)))
        sc = QScrollArea()
        sc.setWidget(img)
        lv.addWidget(sc, 1)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("¿Cuántas personas hay escritas en esta página?"))
        n = QSpinBox()
        n.setRange(0, 60)
        n.setValue(10)
        fila.addWidget(n)
        lv.addLayout(fila)
        lv.addWidget(ayuda("Con 0 la página se ignora (portada, hoja en blanco). Si pone un número, se crean "
                           "esas filas y se llenan mirando la página completa."))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lv.addWidget(bb)
        dlg.resize(1000, 800)
        if dlg.exec():
            if n.value() == 0:
                procesar.agregar_filas_a_hoja(self.base, h["id"], 1)
                fid = f"{h['id']}-01"
                self.base.guardar_revision(fid, {}, "vacia")
            else:
                procesar.agregar_filas_a_hoja(self.base, h["id"], n.value())
            self.cambio.emit()
            self.actualizar_listas()
            self.recargar()


def QPixmap_vacio():  # noqa: N802
    from PySide6.QtGui import QPixmap
    return QPixmap()
