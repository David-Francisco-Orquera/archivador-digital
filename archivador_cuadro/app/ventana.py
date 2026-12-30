"""Ventana del Archivador por cuadro. Lo pesado va en segundo plano y el cierre es completo (VentanaBase): al cerrar
se cierra también el navegador que abrió el programa."""
from __future__ import annotations

import tempfile
from pathlib import Path

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QComboBox, QDateEdit, QFileDialog, QFormLayout,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem, QTableWidget,
                               QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from piezas import cierre, rutas
from piezas import quipux as Q
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import NOMBRE, ULTIMO_DIA, VERSION, carpetas, nucleo
from .clasificar import NO_CORRESPONDE
from .smartgob import ConexionSmartGob

rutas.NOMBRE = NOMBRE
UNIDAD_INICIAL = "Unidad de Gobernabilidad"

PASOS = ("<b>Cómo se usa (una persona a la vez):</b> 1) Escriba el nombre de la persona y elija su unidad. "
         "2) «Abrir Quipux»: en la ventana del navegador la persona entra con SU usuario (el programa no ve ni guarda "
         "la clave) y abre la bandeja <b>Enviados</b>; luego «Leer enviados». 3) Revise en la pestaña 3 dónde quedó "
         "cada documento (amarillo = dudoso) y corrija lo que haga falta: el programa aprende. 4) «Descargar» y "
         "«Armar carpetas»: queda todo ordenado como el cuadro, con un Excel índice. 5) En la pestaña 5 puede revisar "
         "las carpetas que la persona ya tenía. 6) En la pestaña 6 se junta lo de todas para la responsable. También trae los enviados de SmartGob (pestaña 2). Solo lee: no envía, no archiva ni cambia nada.")

COLS = [("Fecha", 85), ("Número", 190), ("Asunto", 430), ("Para", 210), ("Va en", 300), ("Confianza", 75),
        ("Por qué", 260), ("Bajado", 60)]
FILTROS = ["Todos", "Para revisar (amarillo)", "Los que corresponden", "No corresponden", "Sin bajar",
           "Lo que falta (no está en su carpeta)"]
F_FALTA = 5


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1350, 820)
        self.con: Q.Conexion | None = None
        self.con_sg: ConexionSmartGob | None = None
        self.proyecto: nucleo.Proyecto | None = None
        self.cuadro = nucleo.cargar_cuadro()
        self.vista: list[dict] = []
        self.rev = None
        cierre.al_cerrar(self._cerrar_navegador)
        self.menu_ayuda(diagnostico)

        ayuda = QLabel(PASOS)
        ayuda.setWordWrap(True)
        self.cuerpo.addWidget(ayuda)
        self.l_quien = QLabel("Todavía no se ha elegido la persona")
        self.l_quien.setStyleSheet("background:#1F4E78; color:white; font-size:17px; font-weight:bold; padding:6px")
        self.cuerpo.addWidget(self.l_quien)
        self.tabs = QTabWidget()
        self.cuerpo.addWidget(self.tabs, 1)
        self._tab_persona()
        self._tab_quipux()
        self._tab_clasificar()
        self._tab_armar()
        self._tab_revisar()
        self._tab_juntar()
        self.tabs.currentChanged.connect(lambda _i: self._refrescar())
        if nucleo.personas():
            self.c_persona.setCurrentText(nucleo.personas()[0])
            self.usar_persona(silencioso=True)

    # ================================================================== 1. persona
    def _tab_persona(self):
        w = QWidget()
        f = QFormLayout(w)
        self.c_persona = QComboBox()
        self.c_persona.setEditable(True)
        self.c_persona.addItems(nucleo.personas())
        self.c_persona.setCurrentText("")
        self.c_persona.lineEdit().setPlaceholderText("Nombre y apellido de la persona (p. ej. su compañera)")
        f.addRow("Persona:", self.c_persona)
        self.c_unidad = QComboBox()
        self._llenar_unidades()
        f.addRow("Su unidad en el cuadro:", self.c_unidad)
        self.ch_otras = QCheckBox("También hizo trabajos de la otra unidad de su dirección (p. ej. Participación "
                                  "Ciudadana): se archivan aparte, en la carpeta de esa unidad")
        f.addRow("", self.ch_otras)
        fila = QHBoxLayout()
        self.f_desde = QDateEdit(QDate(2019, 1, 1))
        self.f_desde.setCalendarPopup(True)
        self.f_desde.setDisplayFormat("dd/MM/yyyy")
        fila.addWidget(self.f_desde)
        fila.addWidget(QLabel("hasta hoy.   Sistema:"))
        self.c_quipux = QComboBox()
        for nombre, url in Q.QUIPUX.items():
            self.c_quipux.addItem(nombre, url)
        fila.addWidget(self.c_quipux)
        fila.addStretch(1)
        f.addRow("Enviados desde:", fila)
        fila = QHBoxLayout()
        self.e_destino = QLineEdit()
        self.e_destino.setPlaceholderText("Si lo deja vacío: Documentos\\Archivador por cuadro\\ARCHIVO\\<persona>")
        fila.addWidget(self.e_destino, 1)
        self.boton("Elegir...", self._elegir_destino, fila)
        f.addRow("Armar el archivo en:", fila)
        fila = QHBoxLayout()
        self.b_previa = self.boton("Ya tiene una carpeta archivada: elegirla...", self.elegir_previa, fila,
                                   "El programa mira qué Quipux ya están ahí, no los repite y deja para revisar solo "
                                   "los que faltan. No mueve ni borra nada de esa carpeta.")
        fila.addStretch(1)
        f.addRow("¿Lo está haciendo de nuevo?", fila)
        fila = QHBoxLayout()
        self.boton("Usar esta persona", self.usar_persona, fila,
                   "Crea la persona o abre lo que ya se hizo con ella (nada se pierde al cerrar).")
        self.boton("Cargar otro cuadro (Excel)...", self.otro_cuadro, fila,
                   "Solo si el cuadro cambió. Debe tener la hoja CGCD-I con las mismas columnas.")
        fila.addStretch(1)
        f.addRow("", fila)
        self.l_persona = QLabel("")
        self.l_persona.setWordWrap(True)
        f.addRow("", self.l_persona)
        self.tabs.addTab(w, "1. Persona y unidad")

    def _llenar_unidades(self):
        actual = self.c_unidad.currentText()
        self.c_unidad.clear()
        self.c_unidad.addItems(self.cuadro.opciones())
        i = self.c_unidad.findText(actual or UNIDAD_INICIAL)
        self.c_unidad.setCurrentIndex(max(0, i))

    def _elegir_destino(self):
        d = QFileDialog.getExistingDirectory(self, "Dónde armar el archivo", str(rutas.documentos()))
        if d:
            self.e_destino.setText(d)

    def elegir_previa(self):
        if self.ocupado() or not self._hay_persona():
            return
        d = QFileDialog.getExistingDirectory(self, f"Carpeta donde ya está lo de {self.proyecto.persona}",
                                             str(rutas.documentos()))
        if not d:
            return
        self._ocupar(True)
        self.l_persona.setText("Mirando lo que ya tiene en esa carpeta…")
        self.en_segundo_plano(nucleo.trabajo_carpeta, self.proyecto, d, al_terminar=self._previa_lista,
                              al_fallar=self._fallo)

    def _previa_lista(self, r: dict):
        self._ocupar(False)
        self.e_destino.setText(self.proyecto.datos["destino"])
        self.c_filtro.setCurrentIndex(F_FALTA)
        self._refrescar()
        msg = f"En esa carpeta se reconocieron {r['en_carpeta']} Quipux."
        if r["repetidos"]:
            msg += f"\n{r['repetidos']} están más de una vez (salen en la hoja PENDIENTES del Excel; no se borró nada)."
        if r["leidos"]:
            msg += f"\nFaltan por revisar: {r['faltan']} (pestaña 3)."
        self.aviso(msg + "\n\nAhora lea los enviados (pestaña 2): en la pestaña 3 quedarán solo los que faltan, y se "
                         "armarán en esa misma carpeta.")

    def otro_cuadro(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Excel del cuadro", str(rutas.documentos()), "Excel (*.xlsx)")
        if not ruta:
            return
        try:
            self.cuadro = nucleo.usar_otro_cuadro(ruta)
        except Exception as e:  # noqa: BLE001
            return self.error(str(e))
        self._llenar_unidades()
        self.aviso(f"Cuadro cargado: {len(self.cuadro.filas)} subseries.")

    def usar_persona(self, silencioso: bool = False):
        """Abre la persona escrita. Si es otra, trae SUS datos guardados (unidad, carpeta) y cierra el navegador,
        para que no se lea el Quipux de la anterior."""
        nombre = " ".join(self.c_persona.currentText().split())
        if len(nombre) < 3:
            return None if silencioso else self.aviso("Escriba el nombre de la persona.")
        if self.ocupado():
            return self.aviso("Espere a que termine lo que está haciendo (o pulse «Detener»).")
        cambia = self.proyecto is None or self.proyecto.persona != nombre
        if cambia and self.proyecto is not None:
            self._cerrar_navegador()
            self.ch_otras.setChecked(False)
            if self.e_destino.text().strip() == self.proyecto.datos.get("destino", ""):
                self.e_destino.clear()                     # la carpeta de la anterior no es la de esta
        p = nucleo.Proyecto(nombre)
        antes = p.ambito(self.cuadro) if p.unidad else ""
        if not (cambia and p.unidad):                      # nueva, o la misma con cambios en la pantalla
            p.datos.update(unidad=self.c_unidad.currentText(), destino=self.e_destino.text().strip(),
                           otras_unidades=self.ch_otras.isChecked(), url=self.c_quipux.currentData(), desde=self.f_desde.date().toString("yyyy-MM-dd"))
            p.guardar()
            if p.docs and p.ambito(self.cuadro) != antes:  # cambió dónde se puede ubicar: se vuelve a ver cada uno
                p.clasificar(p.clasificador(self.cuadro))
        if p.datos.get("carpeta_previa") and p.destino != Path(p.datos["carpeta_previa"]):
            p.comprobar_carpeta()                          # eligió otro sitio: se olvida lo de la carpeta anterior
        self.proyecto = p
        self.ch_otras.setChecked(bool(p.datos.get("otras_unidades")))
        self.c_unidad.setCurrentIndex(max(0, self.c_unidad.findText(p.unidad)))
        self.e_destino.setText(p.datos.get("destino", ""))
        self.f_desde.setDate(QDate.fromString(p.datos["desde"], "yyyy-MM-dd"))
        self.c_quipux.setCurrentIndex(max(0, self.c_quipux.findData(p.datos.get("url"))))
        if self.c_persona.findText(nombre) < 0:
            self.c_persona.addItem(nombre)
        self.c_persona.setCurrentText(nombre)
        self._refrescar()
        if not silencioso:
            self.tabs.setCurrentIndex(1)

    def _hay_persona(self) -> bool:
        nombre = " ".join(self.c_persona.currentText().split())
        if len(nombre) >= 3 and not self.ocupado():
            self.usar_persona(silencioso=True)   # toma lo escrito en la pestaña 1 (persona, fecha, casilla) sin más clics
        if self.proyecto is None or self.proyecto.persona != nombre:
            self.aviso("Primero escriba el nombre de la persona en la pestaña 1.")
            self.tabs.setCurrentIndex(0)
            return False
        return True

    # ================================================================== 2. Quipux
    def _tab_quipux(self):
        w = QWidget()
        v = QVBoxLayout(w)
        txt = QLabel("1) Pulse «Abrir Quipux». Se abre una ventana del navegador: la persona entra con SU usuario.\n"
                     "2) En Quipux abra la bandeja «Enviados» (menú de la izquierda).\n"
                     "3) Pulse «Leer enviados». Lee mes por mes desde la fecha de la pestaña 1 hasta hoy "
                     "(si ya se leyó antes, solo lo nuevo).")
        txt.setWordWrap(True)
        v.addWidget(txt)
        fila = QHBoxLayout()
        self.b_abrir = self.boton("Abrir Quipux", self.abrir_quipux, fila)
        self.b_leer = self.boton("Leer enviados", self.leer_enviados, fila)
        self.b_parar = self.boton("Detener", self.parar, fila)
        self.b_parar.setEnabled(False)
        fila.addStretch(1)
        v.addLayout(fila)
        txt = QLabel("También en SmartGob (Comunicaciones › Enviados): pulse «Abrir SmartGob», la persona entra con SU "
                     "usuario y el programa abre solo la lista. Después pulse «Leer enviados de SmartGob». Se suman a los de "
                     "Quipux y se ordenan igual. «Leer Mis trámites» trae los de Ventanilla › Trámites Ingresados. Si la persona no usa SmartGob, deje esto sin tocar.")
        txt.setWordWrap(True)
        v.addWidget(txt)
        fila = QHBoxLayout()
        self.b_abrir_sg = self.boton("Abrir SmartGob", self.abrir_smartgob, fila)
        self.b_leer_sg = self.boton("Leer enviados de SmartGob", self.leer_smartgob, fila)
        self.b_leer_sgt = self.boton("Leer «Mis trámites» de SmartGob", self.leer_mis_tramites, fila)
        fila.addStretch(1)
        v.addLayout(fila)
        self.l_quipux = QLabel("")
        self.l_quipux.setWordWrap(True)
        v.addWidget(self.l_quipux)
        v.addStretch(1)
        self.tabs.addTab(w, "2. Traer enviados")

    def _conexion(self):
        url = (self.proyecto.datos.get("url") if self.proyecto else "") or self.c_quipux.currentData() or Q.URL
        if self.con is not None and (self.con.url != url.rstrip("/") + "/" or not self.con.abierto()):
            self._cerrar_navegador("quipux")
        # un perfil de navegador por persona: en la misma computadora no queda abierta la sesión de la anterior
        perfil = rutas.carpeta_local() / "navegador" / nucleo.clave_perfil(self.proyecto.persona if self.proyecto else "")

        def obtener():
            if self.con is None:
                try:
                    self.con = Q.Conexion(url, perfil=perfil)
                except Q.QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    raise Q.QuipuxError(f"No se pudo abrir el navegador ({e}). Se necesita Firefox, Brave, Chrome "
                                        "o Edge.") from e
            return self.con
        return obtener

    def _conexion_sg(self):
        if self.con_sg is not None and not self.con_sg.abierto():
            self._cerrar_navegador("sg")
        perfil = rutas.carpeta_local() / "navegador" / (nucleo.clave_perfil(self.proyecto.persona) + "-sg")

        def obtener():
            if self.con_sg is None:
                try:
                    self.con_sg = ConexionSmartGob(perfil=perfil)
                except Q.QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    raise Q.QuipuxError(f"No se pudo abrir el navegador ({e}). Se necesita Brave, Chrome, Edge o "
                                        "Firefox.") from e
            return self.con_sg
        return obtener

    def abrir_smartgob(self):
        if self.ocupado() or not self._hay_persona():
            return
        self._ocupar(True)
        self.l_quipux.setText("Entre a SmartGob en la ventana del navegador. El programa abre solo Comunicaciones.")
        self.en_segundo_plano(nucleo.conectar, self._conexion_sg(), al_terminar=self._conectado_sg,
                              al_fallar=self._fallo)

    def _conectado_sg(self, _con):
        self._ocupar(False)
        self.l_quipux.setText(f"Ya se ve Comunicaciones de SmartGob. Revise que sea el usuario de {self.proyecto.persona} "
                              "y pulse «Leer enviados de SmartGob».")

    def leer_mis_tramites(self):
        self.leer_smartgob("SmartGob trámites")

    def leer_smartgob(self, cual="SmartGob"):
        if self.ocupado() or not self._hay_persona():
            return
        self._ocupar(True)
        self.l_quipux.setText("Leyendo SmartGob… (si la ventana del navegador pide entrar, entre con el usuario de la "
                              "persona)")
        self.en_segundo_plano(nucleo.trabajo_leer_smartgob, self.proyecto, self._conexion_sg(),
                              cual if isinstance(cual, str) else "SmartGob", al_terminar=self._leidos, al_fallar=self._fallo)

    def _ocupar(self, si: bool):
        for b in (self.b_abrir, self.b_leer, self.b_abrir_sg, self.b_leer_sg, self.b_leer_sgt, self.b_bajar, self.b_armar, self.b_revisar, self.b_juntar,
                  self.b_previa):
            b.setEnabled(not si)
        self.b_parar.setEnabled(si)

    def abrir_quipux(self):
        if self.ocupado() or not self._hay_persona():
            return
        self._ocupar(True)
        self.l_quipux.setText("Entre a Quipux en la ventana del navegador y abra la bandeja «Enviados».")
        self.en_segundo_plano(nucleo.conectar, self._conexion(), al_terminar=self._conectado,
                              al_fallar=self._fallo)

    def _conectado(self, _con):
        self._ocupar(False)
        self.l_quipux.setText(f"Ya entró a Quipux. Revise que sea el usuario de {self.proyecto.persona}, abra la bandeja "
                              "«Enviados» (sin filtros) y pulse «Leer enviados».")

    def leer_enviados(self):
        if self.ocupado() or not self._hay_persona():
            return
        self._ocupar(True)
        self.l_quipux.setText("Leyendo… (si la ventana del navegador pide entrar, entre con el usuario de la persona)")
        self.en_segundo_plano(nucleo.trabajo_leer, self.proyecto, self._conexion(), al_terminar=self._leidos,
                              al_fallar=self._fallo)

    def _leidos(self, r: dict):
        self._ocupar(False)
        c = r["clases"]
        si = sum(v for k, v in c.items() if k and k != NO_CORRESPONDE)
        msg = (f"Bandeja «{r['bandeja']}»: {r['total']} documentos ({r['nuevos']} nuevos).\n"
               f"Corresponden a la unidad: {si}.  No corresponden: {c.get(NO_CORRESPONDE, 0)}.")
        if r["incompletos"]:
            msg += (f"\n\nOjo: {len(r['incompletos'])} día(s) tenían demasiados documentos para leerlos todos (salen "
                    "en la hoja PENDIENTES del Excel).")
        if self.proyecto.datos.get("carpeta_previa"):
            x = self.proyecto.resumen_carpeta()
            msg += f"\nYa están en su carpeta: {x['ya_estan']}.  Faltan por revisar: {x['faltan']}."
            self.c_filtro.setCurrentIndex(F_FALTA)
        self.l_quipux.setText(msg)
        self._refrescar()
        self.aviso(msg + "\n\nRevise en la pestaña 3 dónde quedó cada uno (amarillo = dudoso).")
        self.tabs.setCurrentIndex(2)

    def parar(self):
        for t in self.trabajadores:
            t.parar = True
        self.estado.setText("Deteniendo… (termina lo que está pidiendo; lo hecho queda guardado)")

    def _fallo(self, mensaje: str):
        self._ocupar(False)
        self._refrescar()
        ultima = mensaje.strip().splitlines()[-1] if mensaje.strip() else mensaje
        if ultima.startswith("PermissionError"):
            ultima = ("Windows no dejó escribir: algún archivo o carpeta está abierto. Ciérrelo (Excel, PDF o la carpeta) "
                      f"y vuelva a intentar. [{ultima.split('] ', 1)[-1]}]")
            return self.error(ultima)
        self.error(ultima.split(": ", 1)[-1])

    # ================================================================== 3. clasificar
    def _tab_clasificar(self):
        w = QWidget()
        v = QVBoxLayout(w)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Ver:"))
        self.c_filtro = QComboBox()
        self.c_filtro.addItems(FILTROS)
        self.c_filtro.currentIndexChanged.connect(self.mostrar)
        fila.addWidget(self.c_filtro)
        self.e_buscar = QLineEdit()
        self.e_buscar.setPlaceholderText("buscar palabras en número, asunto o para…")
        self.e_buscar.textChanged.connect(self.mostrar)
        fila.addWidget(self.e_buscar, 1)
        self.l_cuantos = QLabel("")
        fila.addWidget(self.l_cuantos)
        v.addLayout(fila)
        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels([c for c, _ in COLS])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabla.setWordWrap(False)
        self.tabla.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        for i, (_, ancho) in enumerate(COLS):
            self.tabla.setColumnWidth(i, ancho)
        v.addWidget(self.tabla, 1)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Poner los seleccionados en:"))
        self.c_mover = QComboBox()
        fila.addWidget(self.c_mover, 1)
        self.boton("Aplicar", self.corregir, fila, "Se guarda y el programa aprende para los próximos.")
        self.boton("Volver a clasificar", self.reclasificar, fila,
                   "Vuelve a ubicar todos con lo aprendido (lo que usted corrigió no se toca).")
        v.addLayout(fila)
        self.tabs.addTab(w, "3. Revisar dónde va cada uno")

    def _llenar_mover(self):
        self.c_mover.clear()
        if self.proyecto is None:
            return
        for f in self.cuadro.de_unidad(self.proyecto.ambito(self.cuadro)):
            self.c_mover.addItem(self._nombre_clase(f.clave), f.clave)
        self.c_mover.addItem("No corresponde (no es de la unidad)", NO_CORRESPONDE)

    def _nombre_clase(self, clave: str) -> str:
        if not clave:
            return ""
        if clave == NO_CORRESPONDE:
            return NO_CORRESPONDE
        f = self.cuadro.por_clave.get(clave)
        if f is None:
            return clave
        otra = self.proyecto is not None and f.subseccion != self.proyecto.unidad      # se nota si es de la otra
        return (f"[{f.subseccion.replace('Unidad de ', '')}] " if otra else "") + f"{f.serie} › {f.subserie}"

    def mostrar(self, *_):
        docs = self.proyecto.docs if self.proyecto else []
        filtro = self.c_filtro.currentIndex()
        palabras = Q.norm(self.e_buscar.text()).split()
        vista = []
        for d in docs:
            c = d.get("clase", "")
            if filtro == 1 and d.get("confianza") != "baja":
                continue
            if filtro == 2 and (not c or c == NO_CORRESPONDE):
                continue
            if filtro == 3 and c != NO_CORRESPONDE:
                continue
            if filtro == 4 and (d.get("bajado") or d.get("ya_esta") or c == NO_CORRESPONDE):
                continue
            if filtro == F_FALTA and not nucleo.falta_revisar(d):
                continue
            if palabras:
                t = Q.norm(" ".join(str(d.get(k, "")) for k in ("numero", "asunto", "para")))
                if not all(p in t for p in palabras):
                    continue
            vista.append(d)
        self.vista = vista
        self.tabla.setRowCount(len(vista))
        for i, d in enumerate(vista):
            valores = [d.get("fecha", ""), d.get("numero", ""), d.get("asunto", ""), d.get("para", ""),
                       self._nombre_clase(d.get("clase", "")), d.get("confianza", ""), d.get("motivo", ""),
                       "Ya está" if d.get("ya_esta") else "Sí" if d.get("bajado") else ("Error" if d.get("error") else "")]
            for j, x in enumerate(valores):
                it = QTableWidgetItem(str(x))
                it.setToolTip(str(x))
                if d.get("confianza") == "baja":
                    it.setBackground(vq.AMARILLO)
                elif d.get("corregido") and j == 4:
                    it.setBackground(vq.AZUL)
                self.tabla.setItem(i, j, it)
        self.l_cuantos.setText(f"{len(vista)} de {len(docs)}")

    def corregir(self):
        if not self._hay_persona():
            return
        filas = sorted({i.row() for i in self.tabla.selectedIndexes()})
        if not filas:
            return self.aviso("Seleccione uno o varios documentos de la lista.")
        clave = self.c_mover.currentData()
        clf = self.proyecto.clasificador(self.cuadro)
        for i in filas:
            self.proyecto.corregir(self.vista[i]["id"], clave, clf)
        self.mostrar()

    def reclasificar(self):
        if self._hay_persona():
            self.proyecto.clasificar(self.proyecto.clasificador(self.cuadro))
            self.mostrar()

    # ================================================================== 4. descargar y armar
    def _tab_armar(self):
        w = QWidget()
        v = QVBoxLayout(w)
        txt = QLabel("«Descargar» baja de Quipux el documento y sus anexos de los que corresponden a la unidad (lo ya "
                     "bajado no se vuelve a pedir). De los enviados de SmartGob "
                     "baja el PDF, sin anexos (no salen en esa lista); de «Mis trámites», todo lo que trae su ZIP. Con el texto del "
                     "documento se vuelve a revisar dónde va.\n"
                     "«Armar carpetas» copia todo a: Unidad \\ Serie \\ Subserie \\ Año \\ <fecha - número - asunto>, y "
                     "hace el Excel índice (RESUMEN, INDICE, NO_CORRESPONDE, PENDIENTES).")
        txt.setWordWrap(True)
        v.addWidget(txt)
        self.ch_dudosos = QCheckBox("Bajar también los «No corresponde» dudosos, para leer su texto y ubicarlos mejor")
        self.ch_dudosos.setChecked(True)
        v.addWidget(self.ch_dudosos)
        fila = QHBoxLayout()
        self.b_bajar = self.boton("Descargar documentos", self.descargar, fila)
        self.b_armar = self.boton("Armar carpetas y Excel", self.armar, fila)
        self.boton("Abrir la carpeta del archivo", self._abrir_destino, fila)
        self.boton("Detener", self.parar, fila)
        fila.addStretch(1)
        v.addLayout(fila)
        self.l_armar = QLabel("")
        self.l_armar.setWordWrap(True)
        v.addWidget(self.l_armar)
        v.addStretch(1)
        self.tabs.addTab(w, "4. Descargar y armar carpetas")

    def descargar(self):
        if self.ocupado() or not self._hay_persona():
            return
        if not self.proyecto.docs:
            return self.aviso("Primero lea los enviados (pestaña 2).")
        self._ocupar(True)
        self.en_segundo_plano(nucleo.trabajo_descargar_todo, self.proyecto,
                              {"Quipux": self._conexion(), "SmartGob": self._conexion_sg()}, self.ch_dudosos.isChecked(),
                              al_terminar=self._bajados, al_fallar=self._fallo)

    def _bajados(self, r: dict):
        self._ocupar(False)
        msg = f"Bajados: {r['bajados']}."
        if r["errores"]:
            msg += f"  Con problema: {len(r['errores'])} (salen en PENDIENTES del Excel; puede volver a intentar)."
        if r["pendientes"] > 0:
            msg += f"  Faltan: {r['pendientes']} (vuelva a pulsar «Descargar»)."
        self.l_armar.setText(msg)
        self._refrescar()
        self.aviso(msg)

    def armar(self):
        if self.ocupado() or not self._hay_persona():
            return
        self._ocupar(True)
        self.en_segundo_plano(nucleo.trabajo_armar, self.proyecto, al_terminar=self._armado, al_fallar=self._fallo)

    def _armado(self, r: dict):
        self._ocupar(False)
        msg = f"Listo: {r['copiados']} documentos en {r['destino']}."
        if r["ya_estaban"]:
            msg += f"\n{r['ya_estaban']} ya estaban en esa carpeta y se dejaron donde estaban."
        if r["sin_bajar"]:
            msg += f"\n{r['sin_bajar']} corresponden pero todavía no se bajaron (pulse «Descargar documentos»)."
        if r["movidos"]:
            msg += f"\n{r['movidos']} cambiaron de lugar desde la última vez y se pasaron a su carpeta nueva."
        self.l_armar.setText(msg + self._errores_de(r))
        self.e_destino.setText(self.proyecto.datos.get("destino", ""))
        self.abrir(r["excel"])

    def _abrir_destino(self):
        if self._hay_persona():
            self.proyecto.destino.mkdir(parents=True, exist_ok=True)
            self.abrir(self.proyecto.destino)

    # ================================================================== 5. revisar carpetas que ya tienen
    def _tab_revisar(self):
        w = QWidget()
        v = QVBoxLayout(w)
        txt = QLabel("Elija la carpeta donde la persona guarda sus documentos (hecha a mano o con el Archivador Quipux "
                     "anterior). El programa dice qué está bien ubicado según el cuadro, qué parece ir en otra subserie, "
                     "qué no es de la unidad, carpetas que no son del cuadro, repetidos y, si ya leyó sus enviados, "
                     "cuáles faltan. Solo lee: no mueve ni borra nada.")
        txt.setWordWrap(True)
        v.addWidget(txt)
        fila = QHBoxLayout()
        self.e_revisar = QLineEdit()
        self.e_revisar.setPlaceholderText("Carpeta a revisar")
        fila.addWidget(self.e_revisar, 1)
        self.boton("Elegir...", self._elegir_revisar, fila)
        self.b_revisar = self.boton("Revisar", self.revisar, fila)
        self.b_copia = self.boton("Armar copia ordenada...", self.copia, fila,
                                  "Copia (no mueve) todo a una carpeta nueva con el orden del cuadro.")
        self.b_copia.setEnabled(False)
        v.addLayout(fila)
        self.l_revisar = QLabel("")
        self.l_revisar.setWordWrap(True)
        v.addWidget(self.l_revisar)
        self.t_rev = QTableWidget(0, 4)
        self.t_rev.setHorizontalHeaderLabels(["Archivo", "Está en", "Según de qué trata", "Veredicto"])
        self.t_rev.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.t_rev.setWordWrap(False)
        for i, a in enumerate((420, 260, 260, 300)):
            self.t_rev.setColumnWidth(i, a)
        v.addWidget(self.t_rev, 1)
        self.tabs.addTab(w, "5. Revisar las carpetas que ya tienen")

    def _elegir_revisar(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta a revisar", str(rutas.documentos()))
        if d:
            self.e_revisar.setText(d)

    def revisar(self):
        if self.ocupado() or not self._hay_persona():
            return
        raiz = self.e_revisar.text().strip()
        if not raiz or not Path(raiz).is_dir():
            return self.aviso("Elija la carpeta a revisar.")
        self._ocupar(True)
        self.en_segundo_plano(nucleo.trabajo_revisar, raiz, self.proyecto.unidad, self.proyecto.persona,
                              al_terminar=self._revisado, al_fallar=self._fallo)

    def _revisado(self, r: dict):
        self._ocupar(False)
        self.rev = r["revision"]
        self.b_copia.setEnabled(True)
        arch = self.rev.archivos
        bien = sum(1 for a in arch if a.veredicto.startswith("Bien"))
        msg = f"{len(arch)} archivos: {bien} bien ubicados, {len(arch) - bien} para revisar."
        if r["faltan"] is not None:
            msg += f"  De sus enviados que corresponden, {r['faltan']} no están en esas carpetas."
        self.l_revisar.setText(msg + f"  Excel: {r['excel']}")
        self.t_rev.setRowCount(len(arch))
        for i, a in enumerate(sorted(arch, key=lambda a: (a.veredicto.startswith("Bien"), a.relativa))):
            for j, x in enumerate((a.relativa, self._nombre_clase(a.actual) if not a.actual.startswith("SERIE:")
                                   else f"Serie {a.actual[6:]}", self._nombre_clase(a.sugerida), a.veredicto)):
                it = QTableWidgetItem(x or "—")
                it.setToolTip(x or "")
                if not a.veredicto.startswith("Bien"):
                    it.setBackground(vq.AMARILLO)
                self.t_rev.setItem(i, j, it)
        self.abrir(r["excel"])

    def copia(self):
        if self.rev is None or self.ocupado():
            return
        d = QFileDialog.getExistingDirectory(self, "Carpeta NUEVA para la copia ordenada", str(rutas.documentos()))
        if not d:
            return
        if Path(d).resolve().is_relative_to(self.rev.raiz.resolve()):
            return self.aviso("Elija otra carpeta (la copia no puede ir dentro de la misma que se revisó).")
        self._ocupar(True)
        self.en_segundo_plano(nucleo.trabajo_copia, self.rev, d, al_terminar=self._copiado, al_fallar=self._fallo)

    def _copiado(self, r: dict):
        self._ocupar(False)
        self.aviso(f"Copiados {r['copiados']} archivos. {r['revisar']} quedaron en «_REVISAR». Los originales no se "
                   "tocaron.")
        self.abrir(r["destino"])

    # ================================================================== 6. juntar para la responsable
    def _tab_juntar(self):
        w = QWidget()
        v = QVBoxLayout(w)
        txt = QLabel("La responsable debe tener TODO lo de su unidad. Aquí se junta en un solo archivo lo suyo y lo de "
                     "sus compañeras, con el mismo orden del cuadro y la columna «Enviado por». Un Quipux que está en "
                     "las dos queda una sola vez. Lo de cada persona se queda también en su carpeta.\n"
                     "Lo más fácil: hacer a todas en la MISMA computadora (la de la responsable), una después de otra; "
                     "aquí salen solas y no hay que pasar archivos. Quite la marca a quien no sea de la unidad. Al juntar, el "
                     "programa pone al día las carpetas de cada una y abre el Excel compensado (REGISTRO_DOCUMENTOS_ENVIADOS), con el "
                     "formato del archivador de antes.\n"
                     "¿Ya tienen sus carpetas hechas? Pulse «Agregar carpetas que ya existen» y elija la de cada persona, o la "
                     "carpeta que tiene adentro las de todas. No hace falta volver a entrar a Quipux. También sirve con "
                     "una USB. Esas carpetas no se tocan.")
        txt.setWordWrap(True)
        v.addWidget(txt)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Responsable:"))
        self.e_responsable = QLineEdit()
        self.e_responsable.setPlaceholderText("Nombre de la responsable de la unidad")
        fila.addWidget(self.e_responsable, 1)
        v.addLayout(fila)
        self.l_donde = QLabel("")
        self.l_donde.setWordWrap(True)
        self.l_donde.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.e_responsable.textChanged.connect(self._decir_donde)
        self._decir_donde()
        v.addWidget(self.l_donde)
        self.lista = QListWidget()
        v.addWidget(self.lista, 1)
        fila = QHBoxLayout()
        self.boton("Agregar carpetas que ya existen...", self._agregar_archivo, fila)
        self.b_juntar = self.boton("Juntar en el archivo de la responsable", self.juntar, fila)
        self.boton("Abrir la carpeta con todo junto", self._abrir_unidad, fila)
        fila.addStretch(1)
        v.addLayout(fila)
        self.l_juntar = QLabel("")
        self.l_juntar.setWordWrap(True)
        v.addWidget(self.l_juntar)
        self.tabs.addTab(w, "6. Juntar para la responsable")

    def _decir_donde(self, *_):
        quien = " ".join(self.e_responsable.text().split()) or "(responsable)"
        self.l_donde.setText(f"<b>Todo junto queda en una carpeta APARTE:</b> {nucleo.carpeta_unidad(quien)}<br>"
                             "La carpeta propia de cada persona, también la de la responsable, no cambia.")

    def _abrir_unidad(self):
        d = nucleo.carpeta_unidad(" ".join(self.e_responsable.text().split()))
        if not d.is_dir():
            return self.aviso("Todavía no se ha juntado. Escriba el nombre de la responsable y pulse «Juntar».")
        self.abrir(d)

    def _poner_en_lista(self, texto: str, clave: tuple, marcada: bool = True):
        it = QListWidgetItem(texto)
        it.setData(Qt.ItemDataRole.UserRole, clave)
        it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
        it.setCheckState(Qt.CheckState.Checked if marcada else Qt.CheckState.Unchecked)
        self.lista.addItem(it)

    def _en_lista(self) -> list[tuple[tuple, bool]]:
        its = [self.lista.item(i) for i in range(self.lista.count())]
        return [(tuple(it.data(Qt.ItemDataRole.UserRole)), it.checkState() == Qt.CheckState.Checked) for it in its]

    def _llenar_lista(self):
        """Las personas de esta computadora (al día) y las carpetas elegidas (también otras veces); se respetan las
        marcas."""
        antes = dict(self._en_lista())
        self.lista.clear()
        for x in nucleo.personas_para_juntar():
            clave = ("persona", x["persona"])
            self._poner_en_lista(f"{x['persona']} · {x['documentos']} documentos · en esta computadora", clave,
                                 antes.get(clave, True))
        for x in carpetas.recordadas():
            clave = ("carpeta", x["ruta"], x["persona"])
            self._poner_carpeta(x["persona"], x["ruta"], antes.get(clave, x.get("marcada", True)))

    def _poner_carpeta(self, persona: str, ruta: str, marcada: bool = True):
        falta = "" if Path(ruta).is_dir() else "   (no se encuentra ahora)"
        self._poner_en_lista(f"{persona} · carpeta que ya existe · {ruta}{falta}", ("carpeta", ruta, persona), marcada)

    def _recordar_carpetas(self):
        carpetas.recordar([{"persona": c[2], "ruta": c[1], "marcada": m} for c, m in self._en_lista()
                           if c[0] == "carpeta"])

    def _agregar_archivo(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta de una persona, o la que tiene adentro las de todas",
                                             str(rutas.documentos()))
        if not d:
            return
        try:
            halladas = carpetas.reconocer(d)
        except ValueError as e:
            return self.aviso(str(e))
        if not halladas:
            return self.aviso("En esa carpeta no hay documentos (PDF o Word).")
        ya = {c[1] for c, _ in self._en_lista() if c[0] == "carpeta"}
        for x in halladas:
            if x["ruta"] not in ya:
                self._poner_carpeta(x["persona"], x["ruta"])
        self._recordar_carpetas()
        self.aviso("Reconocí:\n" + "\n".join(f"• {x['persona']}: {x['archivos']} archivos" for x in halladas)
                   + "\n\nEscriba el nombre de la responsable y pulse «Juntar».")

    def juntar(self):
        if self.ocupado():
            return
        quien = " ".join(self.e_responsable.text().split())
        if len(quien) < 3:
            return self.aviso("Escriba el nombre de la responsable.")
        self._recordar_carpetas()
        elegidas = [clave for clave, marcada in self._en_lista() if marcada]
        if not elegidas:
            return self.aviso("Todavía no hay documentos para juntar. Primero lea los enviados y descárguelos con cada "
                              "persona (pestañas 2 a 4), o agregue las carpetas que ya existen.")
        self._ocupar(True)
        self.en_segundo_plano(nucleo.trabajo_juntar, [c[1] for c in elegidas if c[0] == "persona"],
                              [{"ruta": c[1], "persona": c[2]} for c in elegidas if c[0] == "carpeta"], quien,
                              al_terminar=self._juntado, al_fallar=self._fallo)

    def _juntado(self, r: dict):
        self._ocupar(False)
        msg = f"Listo: {r['copiados']} documentos de {', '.join(r['personas'])} en {r['destino']}."
        if r["repetidos"]:
            msg += f"\n{r['repetidos']} estaban en más de una persona y quedaron una sola vez."
        if r["perdidos"]:
            msg += f"\nOjo: no se encontraron los archivos de {len(r['perdidos'])}: {', '.join(r['perdidos'][:8])}."
        if r["quitados"]:
            msg += f"\n{r['quitados']} ya no corresponden: pasaron a la carpeta «{nucleo.YA_NO}»."
        if len(r["personas"]) == 1:
            msg += "\nOjo: solo hay lo de una persona. Falta hacer a la otra en esta computadora."
        msg += self._errores_de(r) + "".join(f"\n{x}" for x in r.get("avisos", []))
        reg = r["registro"]
        if reg["sin_cargo"] or reg["sin_entidad"]:
            msg += (f"\nEn el compensado quedaron en blanco {reg['sin_cargo']} cargos y {reg['sin_entidad']} entidades. "
                    "Complételos una vez en ese Excel, guárdelo y vuelva a juntar: se llenan solos en los demás de esa "
                    "persona.")
        msg += f"\nExcel compensado: {reg['ruta']}\nÍndice con el detalle: {r['excel']}"
        self.l_juntar.setText(msg)
        if self.proyecto is not None:                    # se puso al día lo de cada una: se vuelve a leer
            self.proyecto = nucleo.Proyecto(self.proyecto.persona)
            self.e_destino.setText(self.proyecto.datos.get("destino", ""))
        self._refrescar()
        self.aviso(msg + "\n\nAhora se abren la carpeta con todo junto y el Excel compensado.")
        self.abrir(r["destino"])
        self.abrir(reg["ruta"])

    @staticmethod
    def _errores_de(r: dict) -> str:
        msg = ""
        if any("(nuevo " in Path(x).name for x in (r["excel"], (r.get("registro") or {}).get("ruta", ""))):
            msg += "\nEl Excel anterior estaba abierto: el nuevo se guardó con otro nombre, al lado."
        if r.get("errores"):
            e = r["errores"]
            msg += (f"\nNo se pudieron copiar {len(e)}: {', '.join(x['numero'] for x in e[:5])} ({e[0]['error']}).")
        return msg

    # ================================================================== varios
    def _refrescar(self):
        if self.tabs.currentIndex() == 5:
            self._llenar_lista()
        if self.proyecto is None:
            return
        p = self.proyecto
        self.l_quien.setText(f"TRABAJANDO CON: {p.persona.upper()}   ·   {p.unidad}"
                             + ("  (y la otra unidad de su dirección)" if p.datos.get("otras_unidades") else ""))
        c = sum(1 for d in p.docs if d.get("clase") and d["clase"] != NO_CORRESPONDE)
        b = sum(1 for d in p.docs if d.get("bajado"))
        self.l_persona.setText(f"<b>{p.persona}</b> · {p.unidad} · {len(p.docs)} enviados leídos"
                               + (f" (hasta {p.datos['leido']})" if p.datos.get("leido") else "")
                               + f" · {c} corresponden · {b} bajados · archivo en: {p.destino}")
        if self.c_mover.count() == 0 or self.c_mover.property("unidad") != p.ambito(self.cuadro):
            self._llenar_mover()
            self.c_mover.setProperty("unidad", p.ambito(self.cuadro))
        self.mostrar()

    def _cerrar_navegador(self, cual: str = "todos"):
        if self.con is not None and cual != "sg":
            self.con.cerrar()
            self.con = None
        if self.con_sg is not None and cual != "quipux":
            self.con_sg.cerrar()
            self.con_sg = None


def diagnostico(silencioso: bool) -> int:
    """Se prueba con datos FICTICIOS (nunca documentos reales y sin entrar a Quipux)."""
    from .bandeja import leer_filas
    from .clasificar import Clasificador
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    cuadro = dg.prueba("Leer el cuadro", nucleo.cargar_cuadro)
    dg.prueba("Unidad de Gobernabilidad en el cuadro",
              lambda: len(cuadro.de_unidad(UNIDAD_INICIAL)) == 7 if cuadro else False)
    clf = Clasificador(cuadro, UNIDAD_INICIAL) if cuadro else None
    dg.prueba("Ubicar un asunto", lambda: clf.clasificar("Convocatoria a reunión con moradores del barrio").clave
              .endswith("Coordinación con actores sociales"))
    dg.prueba("Algo general no corresponde", lambda: clf.clasificar("Solicitud de vacaciones").clave == NO_CORRESPONDE)
    html = ("<table><tr><th></th><th>De</th><th>Para</th><th>Asunto</th><th>Fecha</th><th>No. Documento</th></tr>"
            "<tr class='listado1'><td><input name='checkValue[7]'></td><td>Persona Uno</td><td>Persona Dos</td>"
            "<td><a href='verradicado.php?verrad=7&carpeta=81'>Reunión ficticia</a></td><td>2099-01-02</td>"
            "<td>PRUEBA-2099-0001-M</td></tr></table>")
    docs = dg.prueba("Leer la bandeja", lambda: leer_filas(html)[0])
    dg.prueba("Número leído", lambda: bool(docs) and docs[0]["numero"] == "PRUEBA-2099-0001-M")
    dg.prueba("Excel", lambda: nucleo.hacer_excel(cuadro, UNIDAD_INICIAL, [], tmp / "p.xlsx", "Prueba").exists())
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))

