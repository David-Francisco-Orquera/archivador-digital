"""Pantalla "Quitar repetidos" (antes el programa Quitar Repetidos v1.2).

1. Agregue las carpetas donde buscar (tambien busca en subcarpetas).
2. BUSCAR REPETIDOS: archivos con el mismo contenido aunque tengan otro nombre.
3. Revise los grupos: de cada grupo se CONSERVA uno (verde) y los demas se quitan (rojo).
4. QUITAR: los manda a una carpeta de cuarentena (se pueden devolver) o a la Papelera.
Nunca borra para siempre sin una doble confirmacion. Motor: herramientas/repetidos_motor.py."""
from __future__ import annotations

import datetime
import os
import traceback

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCheckBox, QComboBox, QDialog, QFileDialog, QGroupBox,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMenu, QMessageBox, QPlainTextEdit, QProgressBar,
    QRadioButton, QSplitter, QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import ponerCarpetas
from gui.herramientas_comun import (ListaCarpetas, Puente, abrir, boton, guardar_json, leer_json,
                                    log_error, mostrar_en_carpeta, ruta_datos)
from herramientas import repetidos_contenido as contenido
from herramientas import repetidos_motor as motor
from herramientas.xlsx_simple import escribir_xlsx

CONFIG = "quitar_repetidos.json"
CACHE = "repetidos_cache_textos.json"
FONDO = {"grupo": "#eeeeee", "grupo_rev": "#f5e6a8", "queda": "#d9f2d9", "sale": "#f8d0d0",
         "revisar": "#fff3c4"}
COLUMNAS = ("Archivo", "Qué se hace", "Por qué", "Carpeta", "Tamaño", "Modificado")


class PantallaRepetidos(QWidget):
    def __init__(self):
        super().__init__()
        self.cfg = leer_json(CONFIG)
        self.grupos = []
        self._ocupado = False
        self.cancelar = False
        self.cache = contenido.Cache(ruta_datos(CACHE))
        self.puente = Puente()
        self.puente.aviso.connect(self._aviso)
        self.puente.fin.connect(lambda fn: fn())

        v = QVBoxLayout(self)
        titulo = QLabel("Quitar archivos repetidos")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("1. Carpetas\ndonde buscar:"), 0, Qt.AlignTop)
        self.carpetas = ListaCarpetas(self.cfg.get("carpetas", []), self.guardarPreferencias, con_subir=True,
                                      titulo_dialogo="Elija una carpeta donde buscar repetidos")
        fila.addWidget(self.carpetas, 1)
        v.addLayout(fila)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("De cada grupo conservar:"))
        self.c_regla = QComboBox()
        self.c_regla.addItems([r[0] for r in motor.REGLAS])
        guardada = self.cfg.get("regla", motor.REGLAS[0][0])
        if guardada in [r[0] for r in motor.REGLAS]:
            self.c_regla.setCurrentText(guardada)
        self.c_regla.currentTextChanged.connect(lambda _: self.aplicarRegla())
        fila.addWidget(self.c_regla)
        fila.addStretch()
        v.addLayout(fila)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Solo tipos (ej: pdf, docx):"))
        self.e_tipos = QLineEdit(self.cfg.get("tipos", ""))
        self.e_tipos.setMaximumWidth(140)
        fila.addWidget(self.e_tipos)
        fila.addSpacing(16)
        fila.addWidget(QLabel("Ignorar menores a KB:"))
        self.e_min = QLineEdit(str(self.cfg.get("min_kb", 0)))
        self.e_min.setMaximumWidth(60)
        fila.addWidget(self.e_min)
        fila.addStretch()
        v.addLayout(fila)
        self.c_texto = QCheckBox("Comparar también lo que dicen los PDF y Word (la 1.ª vez tarda más)")
        self.c_texto.setToolTip("Sirve para hallar el mismo documento guardado de forma distinta "
                                "(otro tamaño, exportado de nuevo).")
        self.c_texto.setChecked(self.cfg.get("leer_texto", True))
        v.addWidget(self.c_texto)

        fila = QHBoxLayout()
        self.b_buscar = boton("2. BUSCAR REPETIDOS", principal=True)
        self.b_buscar.clicked.connect(self.buscar)
        self.b_detener = boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self.detener)
        self.barra = QProgressBar()
        self.barra.setMaximum(1000)
        self.barra.setMaximumWidth(260)
        self.barra.setTextVisible(False)
        self.lbl_estado = QLabel("Agregue una o varias carpetas y pulse BUSCAR REPETIDOS.")
        self.lbl_estado.setWordWrap(True)
        fila.addWidget(self.b_buscar)
        fila.addWidget(self.b_detener)
        fila.addWidget(self.barra)
        fila.addWidget(self.lbl_estado, 1)
        v.addLayout(fila)

        # ---- arbol de grupos + vista previa
        div = QSplitter(Qt.Horizontal)
        self.arbol = QTreeWidget()
        self.arbol.setColumnCount(len(COLUMNAS))
        self.arbol.setHeaderLabels(COLUMNAS)
        self.arbol.setSelectionMode(QAbstractItemView.ExtendedSelection)
        for c, w in enumerate((290, 115, 300, 220, 90, 125)):
            self.arbol.setColumnWidth(c, w)
        self.arbol.header().setSectionResizeMode(QHeaderView.Interactive)
        self.arbol.itemSelectionChanged.connect(self.vistaPrevia)
        self.arbol.itemDoubleClicked.connect(self._dobleClic)
        self.arbol.setContextMenuPolicy(Qt.CustomContextMenu)
        self.arbol.customContextMenuRequested.connect(self._menu)
        div.addWidget(self.arbol)
        der = QWidget()
        vd = QVBoxLayout(der)
        vd.setContentsMargins(0, 0, 0, 0)
        vd.addWidget(QLabel("Vista previa (lo que dice el archivo)"))
        self.previa = QPlainTextEdit()
        self.previa.setReadOnly(True)
        self.previa.setStyleSheet("font-size: 9pt;")
        vd.addWidget(self.previa)
        div.addWidget(der)
        div.setSizes([900, 300])
        v.addWidget(div, 1)

        for botones in ((("Conservar este", self.conservarEste), ("Sí, es el mismo", self.confirmarGrupo),
                         ("No tocar este grupo", self.alternarIgnorar), ("Quitar solo este", self.quitarSeleccionados)),
                        (("Abrir", self.abrirSel), ("Mostrar en la carpeta", self.carpetaSel),
                         ("Guardar lista (Excel)", self.guardarInforme))):
            fila = QHBoxLayout()
            for texto, fn in botones:
                b = boton(texto)
                b.clicked.connect(fn)
                fila.addWidget(b)
            fila.addStretch()
            v.addLayout(fila)
        ayuda = QLabel("Doble clic = conservar ese. Clic derecho = más opciones.")
        ayuda.setStyleSheet("color: #555;")
        v.addWidget(ayuda)

        caja = QGroupBox("3. Quitar los repetidos (los rojos)")
        g = QVBoxLayout(caja)
        self.lbl_resumen = QLabel("")
        self.lbl_resumen.setObjectName("resumen")
        self.lbl_resumen.setWordWrap(True)
        g.addWidget(self.lbl_resumen)
        self.r_cuarentena = QRadioButton("Mover a una carpeta de cuarentena (recomendado: se pueden devolver)")
        self.r_papelera = QRadioButton("Mandar a la Papelera de Windows (en flash o red se usa cuarentena)")
        self.r_cuarentena.setChecked(True)
        grupo_modo = QButtonGroup(self)
        grupo_modo.addButton(self.r_cuarentena)
        grupo_modo.addButton(self.r_papelera)
        g.addWidget(self.r_cuarentena)
        g.addWidget(self.r_papelera)
        fila = QHBoxLayout()
        self.b_quitar = boton("QUITAR TODOS LOS ROJOS", principal=True)
        self.b_quitar.clicked.connect(lambda: self.quitar())
        fila.addWidget(self.b_quitar)
        b_cua = boton("Ver cuarentenas / devolver archivos…")
        b_cua.clicked.connect(lambda: DialogoCuarentenas(self).exec())
        fila.addWidget(b_cua)
        fila.addStretch()
        g.addLayout(fila)
        v.addWidget(caja)
        self.actualizarResumen()

    # ------------------------------------------------------------ configuracion
    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: buscar repetidos en su carpeta."""
        if ponerCarpetas(self.carpetas, carpeta, forzar):
            self.guardarPreferencias()

    def ocupado(self) -> bool:
        return self._ocupado

    def regla(self) -> str:
        for texto, clave in motor.REGLAS:
            if texto == self.c_regla.currentText():
                return clave
        return "auto"

    def guardarPreferencias(self):
        self.cfg.update(carpetas=self.carpetas.carpetas(), regla=self.c_regla.currentText(),
                        tipos=self.e_tipos.text(), min_kb=self.e_min.text(), leer_texto=self.c_texto.isChecked())
        guardar_json(CONFIG, self.cfg)

    # ------------------------------------------------------------ trabajo
    def _aviso(self, texto, frac):
        self.lbl_estado.setText(texto)
        if frac < 0:
            self.barra.setMaximum(0)
        else:
            self.barra.setMaximum(1000)
            self.barra.setValue(int(frac * 1000))

    def _avisoHilo(self, texto, frac):
        self.puente.aviso.emit(texto, -1.0 if frac is None else float(frac))

    def ocupar(self, si):
        self._ocupado = si
        self.b_buscar.setEnabled(not si)
        self.b_quitar.setEnabled(not si)
        self.b_detener.setEnabled(si)
        if not si:
            self.barra.setMaximum(1000)
            self.barra.setValue(0)

    def detener(self):
        self.cancelar = True
        self.lbl_estado.setText("Deteniendo…")

    def buscar(self):
        carpetas = self.carpetas.carpetas()
        if not carpetas:
            QMessageBox.information(self, "Falta la carpeta", "Agregue primero una carpeta con 'Agregar carpeta…'.")
            return
        faltan = [c for c in carpetas if not os.path.isdir(c)]
        if faltan:
            QMessageBox.warning(self, "Carpeta no encontrada",
                                "No se encuentra:\n\n" + "\n".join(faltan) + "\n\nQuítela de la lista o conecte la flash.")
            return
        try:
            min_kb = float((self.e_min.text() or "0").replace(",", "."))
        except ValueError:
            min_kb = 0
        tipos = {t.strip().lstrip(".").lower() for t in self.e_tipos.text().replace(";", ",").split(",") if t.strip()}
        regla = self.regla()
        leer_texto = self.c_texto.isChecked()
        no_son = [frozenset(p) for p in self.cfg.get("no_son", [])]
        info = {}
        self.guardarPreferencias()
        self.grupos = []
        self.llenarArbol()
        self.cancelar = False
        self.ocupar(True)

        def trabajo():
            try:
                res = motor.buscar_repetidos(carpetas, int(min_kb * 1024), tipos or None, regla,
                                             self._avisoHilo, lambda: self.cancelar, leer_texto, self.cache,
                                             no_son, info)
                self.puente.fin.emit(lambda: self._finBusqueda(res, None, info))
            except motor.Cancelado:
                self.puente.fin.emit(lambda: self._finBusqueda(None, "Búsqueda detenida."))
            except Exception:
                log_error(traceback.format_exc())
                self.puente.fin.emit(lambda: self._finBusqueda(None, "Error. Detalle en logs\\herramientas_errores.log"))

        self.puente.correr(trabajo)

    def _finBusqueda(self, res, error, info=None):
        self.ocupar(False)
        if error:
            self.lbl_estado.setText(error)
            return
        grupos, total, errores = res
        self.grupos = grupos
        self.llenarArbol()
        n_ident = sum(1 for g in grupos if g.tipo == "identico")
        msg = "Revisados %d archivos: %d grupos idénticos" % (total, n_ident)
        if info and "leidos" in info:
            msg += ", %d por texto para revisar (amarillo)" % (len(grupos) - n_ident)
            if info.get("sin_texto"):
                msg += ". %d PDF escaneados sin texto: esos solo si son idénticos" % info["sin_texto"]
        msg += "."
        if errores:
            msg += "  (%d no se pudieron leer, ver logs\\herramientas_errores.log)" % len(errores)
            log_error("No se pudieron leer:\n  " + "\n  ".join(errores[:500]))
        self.lbl_estado.setText(msg)
        if not grupos:
            QMessageBox.information(self, "Sin repetidos", "No se encontraron archivos repetidos en esas carpetas.")

    # ------------------------------------------------------------ arbol
    def llenarArbol(self):
        self.arbol.clear()
        for g in self.grupos:
            gi = QTreeWidgetItem(self.arbol)
            gi.setData(0, Qt.UserRole, (g, None))
            gi.setFirstColumnSpanned(False)
            for i, a in enumerate(g.archivos):
                it = QTreeWidgetItem(gi, ["   " + a.nombre, "", "", a.carpeta, motor.tam_legible(a.tam), a.fecha()])
                it.setData(0, Qt.UserRole, (g, i))
                it.setTextAlignment(4, Qt.AlignRight | Qt.AlignVCenter)
            gi.setExpanded(True)
            self.refrescarGrupo(gi)
        self.actualizarResumen()

    @staticmethod
    def _pintar(item, color, gris=False, negrita=False):
        for c in range(len(COLUMNAS)):
            item.setBackground(c, QBrush(QColor(color)) if color else QBrush())
            item.setForeground(c, QBrush(QColor("#999999" if gris else "#1A1A1A")))
            if negrita:
                f = QFont(item.font(c))
                f.setBold(True)
                item.setFont(c, f)

    def refrescarGrupo(self, gi):
        g, _ = gi.data(0, Qt.UserRole)
        n = self.arbol.indexOfTopLevelItem(gi) + 1
        if g.tipo == "texto":
            texto = "Grupo %d  -  mismo documento (%d archivos)" % (n, len(g.archivos))
        else:
            texto = "Grupo %d  -  %d copias idénticas, %s" % (n, len(g.archivos), motor.tam_legible(g.tam))
        if g.por_confirmar:
            texto += "  REVISAR"
            fondo, gris = FONDO["grupo_rev"], False
        elif g.ignorar:
            texto += "   (NO SE TOCA)"
            fondo, gris = FONDO["grupo"], True
        else:
            fondo, gris = FONDO["grupo"], False
        gi.setText(0, texto)
        gi.setText(2, g.porque)
        self._pintar(gi, fondo, gris, negrita=True)
        for k in range(gi.childCount()):
            it = gi.child(k)
            _, i = it.data(0, Qt.UserRole)
            if g.por_confirmar:
                que, color, gr = ("revisar" if i != g.conservar else "revisar, queda"), FONDO["revisar"], False
            elif g.ignorar:
                que, color, gr = "no se toca", None, True
            elif i == g.conservar:
                que, color, gr = "SE CONSERVA", FONDO["queda"], False
            else:
                que, color, gr = "se quita", FONDO["sale"], False
            it.setText(1, que)
            self._pintar(it, color, gr)

    def refrescarTodo(self):
        for k in range(self.arbol.topLevelItemCount()):
            self.refrescarGrupo(self.arbol.topLevelItem(k))
        self.actualizarResumen()

    def paresAQuitar(self):
        pares = []
        for g in self.grupos:
            queda = g.archivos[g.conservar]
            pares.extend((a, queda) for a in g.sobrantes())
        return pares

    def actualizarResumen(self):
        pares = self.paresAQuitar()
        if not self.grupos:
            self.lbl_resumen.setText("Todavía no hay resultados.")
            return
        rev = sum(1 for g in self.grupos if g.por_confirmar)
        txt = ("Se quitarían %d archivos repetidos (%s) y se conserva 1 de cada grupo."
               % (len(pares), motor.tam_legible(sum(a.tam for a, _ in pares))))
        if rev:
            txt += "   %d grupo(s) amarillo(s) sin revisar no se tocan." % rev
        self.lbl_resumen.setText(txt)

    def aplicarRegla(self):
        regla = self.regla()
        for g in self.grupos:
            motor.elegir_conservar(g, regla)
        self.refrescarTodo()
        self.guardarPreferencias()

    def sel(self):
        """Lista de (grupo, indice o None, item_del_grupo)."""
        salida = []
        for it in self.arbol.selectedItems():
            g, i = it.data(0, Qt.UserRole)
            salida.append((g, i, it.parent() or it))
        return salida

    def _dobleClic(self, it, _col):
        g, i = it.data(0, Qt.UserRole)
        if i is None:
            return
        g.conservar = i
        if not g.por_confirmar:
            g.ignorar = False
        self.refrescarGrupo(it.parent())
        self.actualizarResumen()

    def conservarEste(self):
        cambio = False
        for g, i, gi in self.sel():
            if i is not None:
                g.conservar = i
                if not g.por_confirmar:
                    g.ignorar = False
                self.refrescarGrupo(gi)
                cambio = True
        if not cambio:
            QMessageBox.information(self, "Conservar", "Seleccione un archivo (no el renglón gris del grupo).")
        self.actualizarResumen()

    def gruposSel(self):
        vistos, salida = set(), []
        for g, i, gi in self.sel():
            if id(gi) not in vistos:
                vistos.add(id(gi))
                salida.append((g, gi))
        if not salida:
            QMessageBox.information(self, "Seleccione", "Seleccione un grupo o un archivo de la lista.")
        return salida

    def alternarIgnorar(self):
        for g, gi in self.gruposSel():
            if g.por_confirmar:
                g.por_confirmar = False
                g.ignorar = False
            else:
                g.ignorar = not g.ignorar
            self.refrescarGrupo(gi)
        self.actualizarResumen()

    def confirmarGrupo(self):
        for g, gi in self.gruposSel():
            g.por_confirmar = False
            g.ignorar = False
            self.refrescarGrupo(gi)
        self.actualizarResumen()

    def noSon(self):
        sel = self.gruposSel()
        if not sel:
            return
        if QMessageBox.question(self, "No son el mismo", "¿Marcar %d grupo(s) como documentos DISTINTOS?\n"
                                "No se volverán a proponer como repetidos." % len(sel)) != QMessageBox.Yes:
            return
        lista = self.cfg.setdefault("no_son", [])
        for g, gi in sel:
            claves = [a.clave_no_son for a in g.archivos]
            for x in range(len(claves)):
                for y in range(x + 1, len(claves)):
                    par = sorted((claves[x], claves[y]))
                    if par not in lista:
                        lista.append(par)
            self.grupos.remove(g)
        self.guardarPreferencias()
        self.llenarArbol()

    def vistaPrevia(self):
        items = self.arbol.selectedItems()
        if len(items) != 1:
            return
        g, i = items[0].data(0, Qt.UserRole)
        if i is None:
            txt = "%s\n\nPor qué: %s\n\nSeleccione un archivo para ver lo que dice." % (items[0].text(0).strip(), g.porque)
        else:
            a = g.archivos[i]
            txt = "%s\n%s  |  %s\n" % (a.nombre, motor.tam_legible(a.tam), a.fecha())
            if os.path.splitext(a.ruta)[1].lower() in contenido.EXT_LEIBLES:
                try:
                    f = contenido.Ficha(a, self.cache.leer(a))
                    self.cache.guardar()
                except Exception as e:
                    f = None
                    txt += "\nNo se pudo leer: %s" % e
                if f is not None:
                    datos = []
                    if f.paginas:
                        datos.append("%d páginas" % f.paginas)
                    if f.codigo_ver:
                        datos.append("No. %s" % f.codigo_ver)
                    if f.fechas:
                        datos.append("fecha " + ", ".join(contenido.fmt_fecha(x) for x in sorted(f.fechas)[:2]))
                    txt += "  |  ".join(datos) + "\n" + "-" * 40 + "\n"
                    if f.sirve:
                        txt += f.texto[:3000].replace("\f", "\n\n--- página siguiente ---\n\n")
                    else:
                        txt += "(No tiene texto: es un escaneo sin OCR. Ábralo para verlo.)"
            else:
                txt += "\n(Vista previa solo para PDF y Word .docx. Use 'Abrir'.)"
        self.previa.setPlainText(txt)

    def archivoSel(self):
        for g, i, _ in self.sel():
            if i is not None:
                return g.archivos[i]
        QMessageBox.information(self, "Seleccione", "Seleccione un archivo de la lista.")
        return None

    def abrirSel(self):
        a = self.archivoSel()
        if a:
            try:
                abrir(a.ruta)
            except OSError as e:
                QMessageBox.critical(self, "No se pudo abrir", str(e))

    def carpetaSel(self):
        a = self.archivoSel()
        if a:
            mostrar_en_carpeta(a.ruta)

    def _menu(self, pos):
        it = self.arbol.itemAt(pos)
        if it is None:
            return
        if not it.isSelected():
            self.arbol.clearSelection()
            it.setSelected(True)
        m = QMenu(self)
        for par in (("Conservar ESTE (y quitar los otros del grupo)", self.conservarEste),
                    ("SÍ, es el mismo documento (incluir grupo)", self.confirmarGrupo),
                    ("NO son el mismo documento (no volver a proponer)", self.noSon),
                    ("No tocar este grupo / volver a incluirlo", self.alternarIgnorar),
                    ("QUITAR solo el/los seleccionados", self.quitarSeleccionados), None,
                    ("Abrir el archivo", self.abrirSel), ("Mostrar en la carpeta", self.carpetaSel)):
            if par is None:
                m.addSeparator()
            else:
                m.addAction(par[0]).triggered.connect(par[1])
        m.exec(self.arbol.viewport().mapToGlobal(pos))

    # ------------------------------------------------------------ quitar
    def quitarSeleccionados(self):
        """Quita solo lo seleccionado: un archivo rojo, o los rojos del grupo si se elige el renglon gris."""
        pares, vistos, verdes = [], set(), 0
        for g, i, _ in self.sel():
            if g.por_confirmar:
                QMessageBox.information(self, "Revisar primero", "Ese grupo está en amarillo (para revisar).\n"
                                        "Mire la vista previa y, si es el mismo documento, pulse 'Sí, es el mismo'.")
                return
            if g.ignorar:
                continue
            queda = g.archivos[g.conservar]
            elegidos = g.sobrantes() if i is None else [g.archivos[i]]
            for a in elegidos:
                if a is queda:
                    verdes += 1
                elif id(a) not in vistos:
                    vistos.add(id(a))
                    pares.append((a, queda))
        if not pares:
            if verdes:
                QMessageBox.information(self, "Quitar", "Ese archivo es el que SE CONSERVA (verde).\n"
                                        "Si quiere quitar ese, primero dé doble clic en otro del grupo para conservarlo.")
            else:
                QMessageBox.information(self, "Quitar", "Seleccione un archivo rojo (o el renglón gris del grupo).")
            return
        self.quitar(pares)

    def quitar(self, pares=None):
        if pares is None:
            pares = self.paresAQuitar()
        if not pares:
            QMessageBox.information(self, "Nada que quitar", "No hay archivos marcados para quitar (en rojo).")
            return
        papelera, cuarentena = [], []
        if self.r_papelera.isChecked():
            for p in pares:
                (papelera if motor.tiene_papelera(p[0].ruta) else cuarentena).append(p)
        else:
            cuarentena = pares
        total = motor.tam_legible(sum(a.tam for a, _ in pares))
        if len(pares) == 1:
            texto = "Se va a quitar:\n%s\n\nSe conserva la copia igual:\n%s\n\n" % (pares[0][0].ruta, pares[0][1].ruta)
        else:
            texto = "Se van a quitar %d archivos repetidos (%s).\nDe cada grupo se conserva el VERDE.\n\n" % (len(pares), total)
        if papelera:
            texto += "- %d a la Papelera de Windows.\n" % len(papelera)
        if cuarentena:
            texto += "- %d a la carpeta \"%s\" (dentro de cada carpeta elegida).\n" % (len(cuarentena), motor.CUARENTENA)
            if self.r_papelera.isChecked():
                texto += "  (están en flash o red, donde no hay Papelera)\n"
        texto += "\nNo se borra nada para siempre. ¿Seguir?"
        if QMessageBox.warning(self, "Confirmar", texto, QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        self.cancelar = False
        self.ocupar(True)

        def trabajo():
            try:
                movidos, fallidos, sesiones = [], [], []
                if cuarentena:
                    m, f, s = motor.mover_a_cuarentena(cuarentena, aviso=self._avisoHilo)
                    movidos += m
                    fallidos += f
                    sesiones += s
                if papelera:
                    m, f = motor.mandar_a_papelera(papelera, aviso=self._avisoHilo)
                    movidos += m
                    fallidos += f
                self.puente.fin.emit(lambda: self._finQuitar(movidos, fallidos, sesiones))
            except Exception:
                log_error(traceback.format_exc())
                self.puente.fin.emit(lambda: self._finQuitar([], [("", "Error. Ver logs\\herramientas_errores.log")], []))

        self.puente.correr(trabajo)

    def _finQuitar(self, movidos, fallidos, sesiones):
        self.ocupar(False)
        if sesiones:
            lista = self.cfg.setdefault("cuarentenas", [])
            for s in sesiones:
                if s not in lista:
                    lista.append(s)
            self.guardarPreferencias()
        quitados = {id(a) for a in movidos}
        nuevos = []
        for g in self.grupos:
            restantes = [a for a in g.archivos if id(a) not in quitados]
            if len(restantes) == len(g.archivos):
                nuevos.append(g)
            elif len(restantes) > 1:
                queda = g.archivos[g.conservar]
                g.archivos = restantes
                g.conservar = g.archivos.index(queda) if queda in g.archivos else 0
                nuevos.append(g)
        self.grupos = nuevos
        self.llenarArbol()
        msg = "Listo: se quitaron %d archivos repetidos (%s)." % (len(movidos), motor.tam_legible(sum(a.tam for a in movidos)))
        self.lbl_estado.setText(msg)
        if fallidos:
            log_error("No se pudieron quitar:\n  " + "\n  ".join("%s -> %s" % f for f in fallidos))
            msg += "\n\n%d no se pudieron quitar (quizás están abiertos):\n\n" % len(fallidos)
            msg += "\n".join("%s\n   %s" % f for f in fallidos[:8])
            if len(fallidos) > 8:
                msg += "\n... (lista completa en logs\\herramientas_errores.log)"
        if sesiones:
            msg += "\n\nSi se arrepiente: botón \"Ver cuarentenas / devolver archivos…\"."
        QMessageBox.information(self, "Resultado", msg)

    # ------------------------------------------------------------ informe
    def guardarInforme(self):
        if not self.grupos:
            QMessageBox.information(self, "Sin datos", "Primero busque los repetidos.")
            return
        ruta, _ = QFileDialog.getSaveFileName(self, "Guardar lista de repetidos",
                                              os.path.join(os.path.expanduser("~"), "Repetidos_%s.xlsx"
                                                           % datetime.date.today().isoformat()), "Excel (*.xlsx)")
        if not ruta:
            return
        filas = [["Grupo", "Qué se hace", "Archivo", "Carpeta", "Tamaño", "Modificado", "Por qué"]]
        for n, g in enumerate(self.grupos, 1):
            for i, a in enumerate(g.archivos):
                if g.por_confirmar:
                    que = "revisar"
                else:
                    que = "no se toca" if g.ignorar else ("SE CONSERVA" if i == g.conservar else "se quita")
                filas.append([n, que, a.nombre, a.carpeta, motor.tam_legible(a.tam), a.fecha(), g.porque])
        try:
            escribir_xlsx(ruta, filas, [8, 14, 50, 70, 12, 18, 70], "Repetidos")
        except OSError as e:
            QMessageBox.critical(self, "No se pudo guardar", "%s\n\nSi el Excel está abierto, ciérrelo." % e)
            return
        if QMessageBox.question(self, "Guardado", "Lista guardada. ¿Abrirla ahora?") == QMessageBox.Yes:
            try:
                abrir(ruta)
            except OSError:
                pass


class DialogoCuarentenas(QDialog):
    def __init__(self, pantalla: PantallaRepetidos):
        super().__init__(pantalla)
        self.p = pantalla
        self.setWindowTitle("Cuarentenas (archivos repetidos que se quitaron)")
        self.resize(900, 420)
        v = QVBoxLayout(self)
        t = QLabel("Cada renglón es una vez que se quitaron repetidos. Puede devolver los archivos a su "
                   "lugar, o borrarlos para siempre cuando ya esté seguro.")
        t.setWordWrap(True)
        v.addWidget(t)
        self.tabla = QTreeWidget()
        self.tabla.setHeaderLabels(("Carpeta de cuarentena", "Archivos", "Tamaño"))
        self.tabla.setRootIsDecorated(False)
        self.tabla.setColumnWidth(0, 620)
        v.addWidget(self.tabla, 1)
        fila = QHBoxLayout()
        for texto, fn, principal in (("DEVOLVER a su lugar", self.restaurar, True), ("Abrir la carpeta", self.abrir, False),
                                     ("Buscar otra cuarentena…", self.buscarOtra, False)):
            b = boton(texto, principal)
            b.clicked.connect(fn)
            fila.addWidget(b)
        fila.addStretch()
        b = boton("Borrar para siempre…")
        b.clicked.connect(self.borrar)
        fila.addWidget(b)
        v.addLayout(fila)
        self.llenar()

    def llenar(self):
        self.tabla.clear()
        lista = [s for s in self.p.cfg.get("cuarentenas", []) if os.path.isdir(s)]
        self.p.cfg["cuarentenas"] = lista
        self.p.guardarPreferencias()
        for s in reversed(lista):
            n, b = motor.contar_sesion(s)
            it = QTreeWidgetItem(self.tabla, [s, str(n), motor.tam_legible(b)])
            it.setData(0, Qt.UserRole, s)

    def actual(self):
        it = self.tabla.currentItem()
        if not it:
            QMessageBox.information(self, "Seleccione", "Seleccione una cuarentena de la lista.")
            return None
        return it.data(0, Qt.UserRole)

    def buscarOtra(self):
        c = QFileDialog.getExistingDirectory(self, "Elija la carpeta de la cuarentena (la que tiene registro.csv)")
        if not c:
            return
        c = os.path.normpath(c)
        if not os.path.exists(os.path.join(c, motor.REGISTRO)):
            QMessageBox.warning(self, "No es una cuarentena", "Esa carpeta no tiene el archivo registro.csv.")
            return
        lista = self.p.cfg.setdefault("cuarentenas", [])
        if c not in lista:
            lista.append(c)
        self.llenar()

    def abrir(self):
        s = self.actual()
        if s:
            mostrar_en_carpeta(s)

    def restaurar(self):
        s = self.actual()
        if not s:
            return
        if QMessageBox.question(self, "Devolver", "¿Devolver todos los archivos de esta cuarentena a su lugar original?") \
                != QMessageBox.Yes:
            return
        try:
            n, fallidos = motor.restaurar_sesion(s)
        except OSError as e:
            QMessageBox.critical(self, "Error", str(e))
            return
        msg = "Se devolvieron %d archivos a su lugar." % n
        if fallidos:
            log_error("No se pudieron devolver:\n  " + "\n  ".join("%s -> %s" % f for f in fallidos))
            msg += "\n%d no se pudieron devolver (ver logs\\herramientas_errores.log)." % len(fallidos)
        else:
            try:
                motor.borrar_sesion_definitivo(s)  # ya esta vacia (solo queda registro.csv)
            except OSError:
                pass
        QMessageBox.information(self, "Listo", msg + "\n\nVuelva a BUSCAR REPETIDOS si quiere ver la lista actualizada.")
        self.llenar()

    def borrar(self):
        s = self.actual()
        if not s:
            return
        n, b = motor.contar_sesion(s)
        if QMessageBox.warning(self, "Borrar para siempre",
                               "Se van a BORRAR PARA SIEMPRE %d archivos (%s) de:\n\n%s\n\n"
                               "Son los repetidos que se quitaron (de cada uno quedó otra copia igual).\n"
                               "Esto NO se puede deshacer. ¿Seguir?" % (n, motor.tam_legible(b), s),
                               QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        if QMessageBox.warning(self, "Última confirmación", "¿Seguro? No se podrán recuperar.",
                               QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            motor.borrar_sesion_definitivo(s)
        except OSError as e:
            QMessageBox.critical(self, "Error", "No se pudo borrar todo: %s" % e)
        self.llenar()
