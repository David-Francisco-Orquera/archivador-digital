"""Ventana del Buscador de Quipux. Lo pesado va en segundo plano y el cierre es completo (VentanaBase): al cerrar
se cierra también el navegador que abrió el programa."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtCore import QDate, Qt, QTimer
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QComboBox, QDateEdit, QDialog, QDialogButtonBox,
                               QFormLayout, QGroupBox, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMenu,
                               QPlainTextEdit, QSplitter, QTableWidget,
                               QTableWidgetItem, QTabWidget, QTextBrowser, QVBoxLayout, QWidget)

from piezas import cierre, rutas
from piezas import quipux as Q
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, bajar, historia, nucleo, temas  # noqa: F401

rutas.NOMBRE = NOMBRE
COLS = [("Fecha", "fecha"), ("Número", "numero"), ("Asunto", "asunto"), ("De (firma)", "de"), ("Para", "para"),
        ("Lo tiene ahora", "lo_tienen"), ("Tipo", "tipo_doc"), ("Estado", "estado")]
AYUDA = ("Escriba el tema (por ejemplo el nombre del proyecto, del barrio o de la obra) y pulse «Buscar en Quipux». "
         "Se abre una ventana del navegador: entre ahí con SU usuario de Quipux (el programa no ve ni guarda la "
         "clave). Busca en la Búsqueda Avanzada de Quipux, en todas las áreas, año por año (Quipux no deja más de "
         "12 meses) y trae todas las páginas. Solo lee: no envía, no archiva ni cambia nada. En la pestaña «Resumen e "
         "historia» sale de qué se habla, quién lleva el tema, quién lo tiene ahora y la historia de cada trámite. Con "
         "«Varios temas para un informe...» busca una lista de temas de una sola vez y arma un Excel por informe. Con "
         "«Bajar documentos...» baja el PDF y los anexos de los números que pegue y arma un .zip.")


class DialogoTemas(QDialog):
    """La lista de temas y las fechas para buscar todo de una vez (1.4)."""

    def __init__(self, padre, url: str):
        super().__init__(padre)
        self.url = url
        self.setWindowTitle("Varios temas para un informe")
        self.resize(720, 560)
        v = QVBoxLayout(self)
        t = QLabel("Una línea por tema: el número del informe, una barra | y lo que se busca. Quipux busca la frase "
                   "tal cual. Puede borrar o agregar líneas; la lista queda guardada.")
        t.setWordWrap(True)
        v.addWidget(t)
        self.e_temas = QPlainTextEdit(temas.temas_guardados())
        v.addWidget(self.e_temas, 1)
        form = QFormLayout()
        self.e_persona = QLineEdit()
        self.e_persona.setPlaceholderText("opcional: nombre y apellido; trae lo que firma y lo que le llega")
        form.addRow("Documentos de esta persona:", self.e_persona)
        fila = QHBoxLayout()
        self.f_desde = QDateEdit(QDate(2023, 1, 1))
        self.f_hasta = QDateEdit(QDate.currentDate())
        for f in (self.f_desde, self.f_hasta):
            f.setCalendarPopup(True)
            f.setDisplayFormat("dd/MM/yyyy")
            f.dateChanged.connect(self._contar)
            fila.addWidget(f)
        fila.addStretch(1)
        form.addRow("Desde / hasta:", fila)
        v.addLayout(form)
        self.c_nuevo = QCheckBox("Volver a buscar también los temas que ya terminó")
        self.c_nuevo.toggled.connect(self._contar)
        v.addWidget(self.c_nuevo)
        self.l_cuanto = QLabel("")
        self.l_cuanto.setWordWrap(True)
        v.addWidget(self.l_cuanto)
        self.botones = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.botones.button(QDialogButtonBox.StandardButton.Ok).setText("Buscar todo")
        self.botones.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        self.botones.accepted.connect(self.accept)
        self.botones.rejected.connect(self.reject)
        v.addWidget(self.botones)
        self.e_temas.textChanged.connect(self._contar)
        self.e_persona.textChanged.connect(self._contar)
        self._contar()

    def fechas(self) -> tuple[str, str]:
        d, h = (f.date().toString("yyyy-MM-dd") for f in (self.f_desde, self.f_hasta))
        return (d, h) if d <= h else (h, d)

    def lista(self) -> tuple[list, list[str]]:
        ts, malas = temas.leer_temas(self.e_temas.toPlainText())
        nombre = " ".join(self.e_persona.text().split())
        if len(nombre) >= 3:                       # va primero: suele ser lo más útil
            inf = tuple(dict.fromkeys(i for t in ts for i in t.informes)) or ("1",)
            ts = [temas.Tema(inf, de=nombre), temas.Tema(inf, para=nombre)] + ts
        return ts, malas

    def _contar(self, *_):
        ts, malas = self.lista()
        d, h = self.fechas()
        faltan = ts if self.c_nuevo.isChecked() else temas.faltan(ts, d, h, self.url)
        minutos = len(faltan) * len(Q.rangos_anuales(d, h))
        t = f"{len(ts)} temas; faltan {len(faltan)}. Tarda unos {minutos} minutos o más. Puede detenerlo: lo " \
            "terminado queda guardado y la próxima vez sigue con lo que falta."
        if malas:
            t += "\nNo entiendo estas líneas: " + " / ".join(malas[:4])
        self.l_cuanto.setText(t)
        self.botones.button(QDialogButtonBox.StandardButton.Ok).setEnabled(bool(ts) and not malas)


class DialogoBajar(QDialog):
    """Qué documentos bajar (1.5): números pegados y, si se quiere, todo lo que firma una persona."""

    def __init__(self, padre, numeros: list[str], firma: str = ""):
        super().__init__(padre)
        self.setWindowTitle("Bajar documentos de Quipux")
        self.resize(640, 560)
        v = QVBoxLayout(self)
        t = QLabel("Pegue los números de los documentos (IMI-...). Baja solo esos y arma un .zip listo para "
                   "enviar. Si se corta, al repetir sigue con lo que falta.\n"
                   "Ojo: Quipux marca como «leído» lo que se abre.")
        t.setWordWrap(True)
        v.addWidget(t)
        self.e_numeros = QPlainTextEdit("\n".join(numeros))
        v.addWidget(self.e_numeros, 1)
        self.c_anexos = QCheckBox("Bajar también los anexos de estos documentos")
        self.c_anexos.setChecked(True)
        v.addWidget(self.c_anexos)
        form = QFormLayout()
        self.e_firma = QLineEdit(firma)
        self.e_firma.setPlaceholderText("opcional: nombre y apellido")
        form.addRow("Además, la lista de lo que firma:", self.e_firma)
        fila = QHBoxLayout()
        self.f_desde = QDateEdit(QDate(QDate.currentDate().year(), 1, 1))
        self.f_hasta = QDateEdit(QDate.currentDate())
        for f in (self.f_desde, self.f_hasta):
            f.setCalendarPopup(True)
            f.setDisplayFormat("dd/MM/yyyy")
            fila.addWidget(f)
        fila.addStretch(1)
        form.addRow("Desde / hasta:", fila)
        v.addLayout(form)
        self.c_pdf_firma = QCheckBox("Bajar también el PDF de todo lo que salga en esa lista (puede ser mucho)")
        self.c_pdf_firma.toggled.connect(self._contar)
        v.addWidget(self.c_pdf_firma)
        self.l_cuanto = QLabel("")
        v.addWidget(self.l_cuanto)
        self.botones = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.botones.button(QDialogButtonBox.StandardButton.Ok).setText("Bajar")
        self.botones.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        self.botones.accepted.connect(self.accept)
        self.botones.rejected.connect(self.reject)
        v.addWidget(self.botones)
        self.e_numeros.textChanged.connect(self._contar)
        self.e_firma.textChanged.connect(self._contar)
        self._contar()

    def firma(self) -> str:
        n = " ".join(self.e_firma.text().split())
        return n if len(n) >= 3 else ""

    def fechas(self) -> tuple[str, str]:
        d, h = (f.date().toString("yyyy-MM-dd") for f in (self.f_desde, self.f_hasta))
        return (d, h) if d <= h else (h, d)

    def _contar(self, *_):
        n = len(bajar.leer_numeros(self.e_numeros.toPlainText()))
        t = f"Baja {n} documento(s)."
        if self.firma():
            t += f" Y trae {'el PDF' if self.c_pdf_firma.isChecked() else 'la lista'} de lo que firma {self.firma()}."
        self.l_cuanto.setText(t)
        self.botones.button(QDialogButtonBox.StandardButton.Ok).setEnabled(bool(n or self.firma()))


def _texto(d: dict, campo: str) -> str:
    v = d.get(campo, "")
    return "; ".join(v) if isinstance(v, list) else str(v or "")


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1300, 800)
        self.con: Q.Conexion | None = None
        self.consulta = Q.Consulta()
        self.docs: list[dict] = []
        self.vista: list[dict] = []
        self.recorridos: dict = {}
        self.problemas: list[str] = []
        self.ruta_busqueda: Path | None = None
        self.url = Q.URL
        self._parcial: list[dict] | None = None
        self._ya_aviso_leido = False
        self._informe_temas: dict | None = None   # resultado de «Varios temas» (cambia el Excel que se guarda)
        self._deteniendo = False
        self.solo_ids: set | None = None          # «Ver sus documentos» de un trámite del resumen
        self._resumen: dict | None = None
        self._resumen_viejo = True
        cierre.al_cerrar(self._cerrar_navegador)

        ayuda = QLabel(AYUDA)
        ayuda.setWordWrap(True)
        self.cuerpo.addWidget(ayuda)

        caja = QGroupBox("¿Qué busca?")
        form = QFormLayout(caja)
        self.e_texto = QLineEdit()
        self.e_texto.setPlaceholderText("Palabras del tema: nombre del proyecto, barrio, obra, persona... (busca en "
                                        "el asunto y en el texto)")
        self.e_texto.returnPressed.connect(self.buscar)
        form.addRow("Tema:", self.e_texto)
        fila = QHBoxLayout()
        self.e_numero = QLineEdit()
        self.e_numero.setPlaceholderText("opcional, p. ej. IMI-PCIS-2025")
        self.e_de = QLineEdit()
        self.e_de.setPlaceholderText("opcional: quién lo firmó")
        self.e_para = QLineEdit()
        self.e_para.setPlaceholderText("opcional: a quién va")
        for etiqueta, w in (("Número:", self.e_numero), ("De:", self.e_de), ("Para:", self.e_para)):
            fila.addWidget(QLabel(etiqueta))
            fila.addWidget(w, 1)
        form.addRow("Más datos:", fila)
        fila = QHBoxLayout()
        hoy = QDate.currentDate()
        self.f_desde = QDateEdit(QDate(hoy.year() - 2, 1, 1))
        self.f_hasta = QDateEdit(hoy)
        for f in (self.f_desde, self.f_hasta):
            f.setCalendarPopup(True)
            f.setDisplayFormat("dd/MM/yyyy")
        self.c_quipux = QComboBox()
        for nombre, url in Q.QUIPUX.items():
            self.c_quipux.addItem(nombre, url)
        fila.addWidget(QLabel("Desde:"))
        fila.addWidget(self.f_desde)
        fila.addWidget(QLabel("Hasta:"))
        fila.addWidget(self.f_hasta)
        fila.addWidget(QLabel("   Sistema:"))
        fila.addWidget(self.c_quipux)
        fila.addStretch(1)
        self.b_buscar = self.boton("Buscar en Quipux", self.buscar, fila,
                                   "Cada año tarda más o menos 1 minuto en la primera página (así es Quipux).")
        self.b_temas = self.boton("Varios temas para un informe...", self.buscar_temas, fila,
                                  "Busca una lista de temas con una sola entrada a Quipux y arma un Excel.")
        self.b_bajar = self.boton("Bajar documentos...", self.bajar_documentos, fila,
                                  "Baja el PDF y los anexos de los números que pegue y arma un .zip para enviar.")
        self.b_parar = self.boton("Detener", self.parar, fila)
        self.b_parar.setEnabled(False)
        form.addRow("Fechas:", fila)
        self.cuerpo.addWidget(caja)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("Filtrar lo encontrado:"))
        self.e_filtro = QLineEdit()
        self.e_filtro.setPlaceholderText("escriba para quedarse solo con los que dicen eso (sin volver a Quipux)")
        self.e_filtro.textChanged.connect(self.mostrar)
        fila.addWidget(self.e_filtro, 1)
        self.l_cuantos = QLabel("")
        fila.addWidget(self.l_cuantos)
        self.l_tramite = QLabel("")
        self.l_tramite.setStyleSheet("color:#1f4e78; font-weight:bold")
        fila.addWidget(self.l_tramite)
        self.b_todos = self.boton("Ver todos", self.ver_todos, fila, "Vuelve a mostrar todos los documentos.")
        self.b_todos.setVisible(False)
        self.cuerpo.addLayout(fila)

        div = QSplitter(Qt.Orientation.Horizontal)
        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels([c for c, _ in COLS])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabla.setSortingEnabled(False)
        self.tabla.setWordWrap(False)
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        for i, ancho in enumerate((85, 190, 420, 200, 200, 200, 90, 80)):
            self.tabla.setColumnWidth(i, ancho)
        self.tabla.itemSelectionChanged.connect(self.ver_detalle)
        self.tabla.doubleClicked.connect(lambda _i: self.abrir_en_quipux())
        self.tabla.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tabla.customContextMenuRequested.connect(self._menu_tabla)
        div.addWidget(self.tabla)

        lado = QWidget()
        v = QVBoxLayout(lado)
        v.setContentsMargins(0, 0, 0, 0)
        v.addWidget(QLabel("<b>Quién aparece más</b> (posibles responsables del tema)"))
        self.t_personas = QTableWidget(0, 4)
        self.t_personas.setHorizontalHeaderLabels(["Persona", "Firma", "Recibe", "Lo tiene"])
        self.t_personas.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.t_personas.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.t_personas.cellDoubleClicked.connect(self._filtrar_persona)
        self.t_personas.setToolTip("Doble clic en una persona: muestra solo sus documentos.")
        v.addWidget(self.t_personas, 2)
        v.addWidget(QLabel("<b>Documento elegido</b>"))
        self.detalle = QPlainTextEdit()
        self.detalle.setReadOnly(True)
        v.addWidget(self.detalle, 1)
        div.addWidget(lado)
        div.setStretchFactor(0, 3)
        div.setStretchFactor(1, 1)

        # pestaña «Resumen e historia» (1.2): contexto de lo encontrado, sin IA y sin internet
        res = QWidget()
        v = QVBoxLayout(res)
        v.setContentsMargins(0, 0, 0, 0)
        self.l_resumen = QLabel("")
        self.l_resumen.setWordWrap(True)
        v.addWidget(self.l_resumen)
        self.t_resumen = QTextBrowser()
        self.t_resumen.setOpenLinks(False)
        self.t_resumen.anchorClicked.connect(self._enlace_resumen)
        v.addWidget(self.t_resumen, 1)
        fila_r = QHBoxLayout()
        self.boton("Copiar el resumen", self.copiar_resumen, fila_r,
                   "Copia el resumen y la historia de cada trámite para pegarlos en Word o en un correo.")
        self.boton("Guardar en Excel", self.guardar_excel, fila_r, "El Excel trae las hojas RESUMEN y TRAMITES.")
        fila_r.addStretch(1)
        v.addLayout(fila_r)

        self.pestanas = QTabWidget()
        self.pestanas.addTab(div, "Documentos")
        self.pestanas.addTab(res, "Resumen e historia")
        self.pestanas.currentChanged.connect(lambda _i: self._pintar_resumen())
        self.cuerpo.addWidget(self.pestanas, 1)

        fila = QHBoxLayout()
        self.boton("Abrir en Quipux", self.abrir_en_quipux, fila,
                   "Abre el documento elegido en la ventana del navegador (Quipux lo marca como «leído»).")
        self.boton("Ver quién lo tuvo (recorrido)", lambda: self.ver_recorrido(), fila,
                   "Trae el recorrido de los documentos elegidos: quién se lo pasó a quién y qué comentó.")
        self.boton("Guardar en Excel", self.guardar_excel, fila)
        self.boton("Búsquedas anteriores...", self.anteriores, fila)
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)

        self.reloj = QTimer(self)
        self.reloj.timeout.connect(self._refrescar_parcial)
        self.reloj.start(1500)

    # ------------------------------------------------------------------ buscar
    def _consulta(self) -> Q.Consulta:
        return Q.Consulta(texto=self.e_texto.text(), numero=self.e_numero.text(), remitente=self.e_de.text(),
                          destinatario=self.e_para.text(),
                          desde=self.f_desde.date().toString("yyyy-MM-dd"),
                          hasta=self.f_hasta.date().toString("yyyy-MM-dd"))

    def _conexion(self):
        """Devuelve una función que (en segundo plano) abre el navegador si hace falta: abrirlo tarda unos segundos
        y la ventana no se debe congelar."""
        url = self.c_quipux.currentData() or Q.URL
        if self.con is not None and (self.con.url != url.rstrip("/") + "/" or not self.con.abierto()):
            self._cerrar_navegador()
        self.url = url

        def obtener():
            if self.con is None:
                try:
                    self.con = Q.Conexion(url)
                except Q.QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    raise Q.QuipuxError(f"No se pudo abrir el navegador ({e}). Se necesita Firefox, Brave, Chrome "
                                        "o Edge.") from e
            return self.con
        return obtener

    def buscar(self):
        if self.ocupado():
            return
        c = self._consulta()
        if c.vacia():
            return self.aviso("Escriba qué busca (el tema, un número o un nombre).")
        if len(c.texto.strip()) and len(c.texto.strip()) < 3:
            return self.aviso("Quipux pide al menos 3 letras para buscar.")
        anios = len(Q.rangos_anuales(c.desde, c.hasta))
        self.estado.setText("Abriendo el navegador...")
        con = self._conexion()
        self.consulta, self.docs, self.recorridos, self.problemas = c, [], {}, []
        self._empezar()
        self.estado.setText(f"Entre a Quipux en la ventana del navegador. Luego busca {anios} año(s): "
                            f"~{anios} minuto(s) o más.")
        self.trabajo = self.en_segundo_plano(nucleo.buscar, con, c, al_avanzar=self._al_avanzar,
                                             al_terminar=self._listo, al_fallar=self._fallo)

    def _empezar(self):
        self.solo_ids, self._informe_temas, self._deteniendo = None, None, False
        self.e_filtro.clear()
        self.mostrar()
        self.b_buscar.setEnabled(False)
        self.b_temas.setEnabled(False)
        self.b_bajar.setEnabled(False)
        self.b_parar.setEnabled(True)

    def _acabar(self):
        self._deteniendo = False
        self.b_buscar.setEnabled(True)
        self.b_temas.setEnabled(True)
        self.b_bajar.setEnabled(True)
        self.b_parar.setEnabled(False)

    def buscar_temas(self):
        if self.ocupado():
            return
        dlg = DialogoTemas(self, (self.c_quipux.currentData() or Q.URL).rstrip("/") + "/")
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        temas.guardar_temas(dlg.e_temas.toPlainText())
        lista, _ = dlg.lista()
        desde, hasta = dlg.fechas()
        con = self._conexion()
        self.consulta = Q.Consulta(texto="informes", desde=desde, hasta=hasta)
        self.docs, self.recorridos, self.problemas, self.ruta_busqueda = [], {}, [], None
        self._empezar()
        self.estado.setText("Entre a Quipux en la ventana del navegador. Luego busca los temas uno por uno.")
        self.trabajo = self.en_segundo_plano(temas.buscar, nucleo.conectar, con, lista, desde, hasta,
                                             al_avanzar=self._al_avanzar, de_nuevo=dlg.c_nuevo.isChecked(),
                                             al_terminar=self._listo_temas, al_fallar=self._fallo)

    # ------------------------------------------------------------------ bajar PDF y anexos
    def bajar_documentos(self):
        if self.ocupado():
            return
        dlg = DialogoBajar(self, [d["numero"] for d in self.elegidos() if d.get("numero")])
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        desde, hasta = dlg.fechas()
        con = self._conexion()
        self._deteniendo = False
        for b in (self.b_buscar, self.b_temas, self.b_bajar):
            b.setEnabled(False)
        self.b_parar.setEnabled(True)
        self.estado.setText("Entre a Quipux en la ventana del navegador. Luego baja los documentos uno por uno.")
        self.trabajo = self.en_segundo_plano(bajar.bajar, nucleo.conectar, con,
                                             bajar.leer_numeros(dlg.e_numeros.toPlainText()), dlg.c_anexos.isChecked(),
                                             dlg.firma(), desde, hasta, dlg.c_pdf_firma.isChecked(),
                                             al_terminar=self._listo_bajar,
                                             al_fallar=self._fallo)

    def _listo_bajar(self, r: dict):
        self._acabar()
        bien = sum(1 for f in r["fichas"] if f["pdf"])
        self.estado.setText(f"{bien} documentos bajados.")
        if not r["zips"]:
            return self.aviso("No se bajó ningún documento.\n\n- " + "\n- ".join(
                r["problemas"] + [f"No se encontró {n}" for n in r["sin"][:10]]))
        msg = f"{bien} documentos bajados.\n\nListo para enviar:\n" + "\n".join(z.name for z in r["zips"])
        malos = len(r["fichas"]) - bien
        if r.get("lista"):
            msg += f"\n\nEn LISTA.xlsx van también los {len(r['lista'])} documentos que firma esa persona."
        if malos or r["sin"] or r["faltan"]:
            msg += f"\n\nSin PDF: {malos}. No encontrados: {len(r['sin'])}. Faltan: {len(r['faltan'])}. El detalle va en " \
                   "LISTA.xlsx, dentro del .zip."
        if r["problemas"]:
            msg += "\n\n- " + "\n- ".join(r["problemas"][:5])
        self.aviso(msg)
        self.abrir(r["zips"][0].parent)

    def _listo_temas(self, r: dict):
        self._parcial = None
        self._acabar()
        self.docs, self.problemas, self._informe_temas = r["documentos"], r["problemas"], r
        self.ruta_busqueda = nucleo.guardar_busqueda(self.consulta, self.docs, self.problemas, r["url"])
        self.mostrar()
        if not self.docs:
            return self.aviso("Quipux no encontró documentos con esos temas en esas fechas."
                              + ("\n\n- " + "\n- ".join(self.problemas[:8]) if self.problemas else ""))
        ruta = temas.guardar_excel(r, self._ruta_excel_temas())
        msg = f"{len(self.docs)} documentos distintos.\n\nEl Excel quedó en:\n{ruta}"
        if r["sin_hacer"]:
            msg += ("\n\nFaltó buscar: " + "; ".join(r["sin_hacer"]) + ".\nVuelva a pulsar «Varios temas para un "
                    "informe...» y «Buscar todo»: sigue con lo que falta.")
        self.estado.setText(f"{len(self.docs)} documentos.")
        self.aviso(msg)
        self.abrir(ruta)

    def _ruta_excel_temas(self) -> Path:
        return rutas.carpeta_trabajo() / f"Quipux para informes - {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"

    def _al_avanzar(self, docs, problemas):          # (desde el hilo) se muestra con el reloj
        self._parcial = list(docs)

    def _refrescar_parcial(self):
        if self._parcial is not None:
            self.docs, self._parcial = self._parcial, None
            self.mostrar()
        if self._deteniendo and not self.ocupado():     # al detener, el hilo termina sin avisar «listo»
            self._acabar()
            self.trabajadores.clear()
            self.barra.setVisible(False)
            self.estado.setText(f"Detenido. {len(self.docs)} documentos hasta ahora; lo que terminó quedó guardado.")

    def parar(self):
        for t in self.trabajadores:
            t.parar = True
        self._deteniendo = True
        self.estado.setText("Deteniendo... (termina la página que está pidiendo)")

    def _listo(self, r: dict):
        self._parcial = None
        self._acabar()
        self.docs, self.problemas = r["documentos"], r["problemas"]
        self.ruta_busqueda = Path(r["ruta"])
        self.mostrar()
        msg = f"{len(self.docs)} documentos encontrados. La búsqueda quedó guardada (botón «Búsquedas anteriores»)."
        if self.problemas:
            msg += "\n\nNo se pudo traer todo:\n- " + "\n- ".join(self.problemas[:8])
        if not self.docs:
            msg = ("Quipux no encontró documentos con eso en esas fechas. Pruebe con menos palabras o con otra "
                   "forma de escribirlo (Quipux busca la frase tal cual).")
        self.estado.setText(f"{len(self.docs)} documentos.")
        self.aviso(msg)

    def _fallo(self, mensaje: str):
        self._acabar()
        self._refrescar_parcial()
        ultima = mensaje.strip().splitlines()[-1] if mensaje.strip() else mensaje
        self.error("No se pudo buscar en Quipux.\n\n" + ultima.split(": ", 1)[-1])

    # ------------------------------------------------------------------ mostrar
    def mostrar(self, *_):
        self.vista = nucleo.filtrar(self.docs, self.e_filtro.text())
        if self.solo_ids is not None:
            self.vista = [d for d in self.vista if d.get("id") in self.solo_ids]
        self.b_todos.setVisible(self.solo_ids is not None)
        if self.solo_ids is None:
            self.l_tramite.setText("")
        self.tabla.setRowCount(len(self.vista))
        for i, d in enumerate(self.vista):
            for j, (_c, campo) in enumerate(COLS):
                it = QTableWidgetItem(_texto(d, campo))
                it.setToolTip(_texto(d, campo))
                if d.get("id") in self.recorridos and j == 1:
                    it.setBackground(vq.AZUL)
                self.tabla.setItem(i, j, it)
        total = len(self.docs)
        self.l_cuantos.setText(f"{len(self.vista)} de {total}" if len(self.vista) != total else f"{total} documentos")
        gente = nucleo.personas(self.vista, self.recorridos)[:200]
        self.t_personas.setRowCount(len(gente))
        for i, g in enumerate(gente):
            for j, v in enumerate((g["persona"], g["firma"], g["recibe"], g["lo_tiene"])):
                self.t_personas.setItem(i, j, QTableWidgetItem(str(v)))
        self.ver_detalle()
        self._resumen_viejo = True
        self._pintar_resumen()

    # ------------------------------------------------------------------ resumen e historia
    def _pintar_resumen(self):
        """Solo se arma cuando se está viendo la pestaña (con muchos documentos tarda un poco)."""
        if self.pestanas.currentIndex() != 1 or not self._resumen_viejo:
            return
        if self.ocupado() and len(self.vista) > 300:          # se arma al terminar (con muchos tarda ~1 s)
            self.l_resumen.setText(f"Van {len(self.vista)} documentos: el resumen se arma al terminar la búsqueda.")
            return
        clave = (tuple(d.get("id") or d.get("numero") for d in self.vista),
                 sum(len(v or []) for v in self.recorridos.values()), self.consulta.texto)
        if self._resumen is not None and clave == getattr(self, "_clave_resumen", None):
            self._resumen_viejo = False
            return
        self._clave_resumen = clave
        self._resumen_viejo = False
        if not self.docs:
            self._resumen = None
            self.l_resumen.setText("")
            self.t_resumen.setPlainText("Primero busque algo (o abra una búsqueda anterior). Aquí sale de qué se "
                                        "habla, quién lleva el tema, quién lo tiene ahora y la historia de cada "
                                        "trámite.")
            return
        parte = (f"Resumen de los {len(self.vista)} documentos que se ven en la lista (de {len(self.docs)}). "
                 "Para resumir solo una parte, escriba en «Filtrar lo encontrado».")
        if len(self.vista) == len(self.docs):
            parte = (f"Resumen de los {len(self.docs)} documentos encontrados. Para resumir solo una parte, "
                     "escriba en «Filtrar lo encontrado».")
        self.l_resumen.setText(parte)
        self._resumen = historia.resumen(self.vista, self.recorridos, self.consulta.texto)
        self.t_resumen.setHtml(historia.como_html(self._resumen))

    def _tramite(self, numero: int):
        for t in (self._resumen or {}).get("tramites", []):
            if t.numero == numero:
                return t
        return None

    def _enlace_resumen(self, url):
        texto = url.toString()
        clase, _, num = texto.partition(":")
        t = self._tramite(int(num)) if num.isdigit() else None
        if t is None:
            return
        if clase == "tramite":
            self.solo_ids = set(t.ids)
            self.l_tramite.setText(f"Trámite {t.numero}: {historia.corto(t.titulo, 50)}")
            self.pestanas.setCurrentIndex(0)
            self.mostrar()
        elif clase == "recorrido":
            self.ver_recorrido(t.docs)

    def ver_todos(self):
        self.solo_ids = None
        self.mostrar()

    def copiar_resumen(self):
        if not self._resumen:
            return self.aviso("Primero busque algo.")
        from PySide6.QtWidgets import QApplication
        QApplication.clipboard().setText(historia.como_texto(self._resumen))
        self.estado.setText("Resumen copiado: péguelo donde quiera (Ctrl+V).")

    def _filtrar_persona(self, fila, _col):
        it = self.t_personas.item(fila, 0)
        if it:
            self.e_filtro.setText(it.text().split("(")[0].strip())

    def elegidos(self) -> list[dict]:
        filas = sorted({i.row() for i in self.tabla.selectedIndexes()})
        return [self.vista[f] for f in filas if f < len(self.vista)]

    def ver_detalle(self):
        sel = self.elegidos()
        if not sel:
            self.detalle.setPlainText("Elija un documento de la lista.")
            return
        d = sel[0]
        t = [f"{d.get('numero')}  ({d.get('fecha')})", "", f"Asunto: {d.get('asunto')}", "",
             f"De (firma): {d.get('de')}", f"Para: {d.get('para')}",
             f"Lo tiene ahora: {_texto(d, 'lo_tienen') or '-'}", f"Tipo: {d.get('tipo_doc')}   Estado: "
             f"{d.get('estado')}", f"Referencia: {d.get('referencia') or '-'}"]
        rec = self.recorridos.get(d.get("id"))
        if rec:
            t += ["", "RECORRIDO (quién lo tuvo):"]
            for p in rec:
                t.append(f"- {p.get('fecha', '')}  {p.get('accion', '')}: {p.get('de', '')} -> {p.get('para', '')}"
                         + (f"  «{p['comentario']}»" if p.get("comentario") else ""))
        elif rec is None:
            t += ["", "Para ver quién lo tuvo: botón «Ver quién lo tuvo (recorrido)»."]
        self.detalle.setPlainText("\n".join(t))

    def _menu_tabla(self, pos):
        m = QMenu(self)
        m.addAction("Abrir en Quipux", self.abrir_en_quipux)
        m.addAction("Ver quién lo tuvo (recorrido)", lambda: self.ver_recorrido())
        m.addAction("Copiar el número", lambda: self._copiar("numero"))
        m.addAction("Copiar el asunto", lambda: self._copiar("asunto"))
        m.exec(self.tabla.viewport().mapToGlobal(pos))

    def _copiar(self, campo):
        from PySide6.QtWidgets import QApplication
        QApplication.clipboard().setText("\n".join(_texto(d, campo) for d in self.elegidos()))

    # ------------------------------------------------------------------ abrir / recorrido
    def _avisar_leido(self) -> bool:
        if self._ya_aviso_leido:
            return True
        ok = self.pregunta("Ojo: Quipux marca como «leído» el documento que se abre (o al ver su recorrido).\n\n"
                           "¿Seguimos?")
        self._ya_aviso_leido = ok
        return ok

    def abrir_en_quipux(self):
        sel = self.elegidos()
        if not sel:
            return self.aviso("Elija un documento de la lista.")
        if self.con is None or not self.con.abierto() or self.con.sesion is None:
            return self.aviso("Primero haga una búsqueda (así queda abierta la ventana de Quipux con su usuario).")
        if not self._avisar_leido():
            return
        try:
            for d in sel[:10]:
                self.con.mostrar(Q.link(d, self.con.url))
        except Q.QuipuxError as e:
            self.error(str(e))

    def ver_recorrido(self, docs: list[dict] | None = None):
        sel = [d for d in (docs if docs else self.elegidos()) if d.get("id")]
        if not sel:
            return self.aviso("Elija uno o varios documentos de la lista.")
        if self.ocupado():
            return self.aviso("Espere a que termine lo que está haciendo.")
        if not self._avisar_leido():
            return
        con = self._conexion()
        self.en_segundo_plano(nucleo.traer_recorridos, con, sel, self.recorridos, al_terminar=self._recorridos_listos,
                              al_fallar=self._fallo)

    def _recorridos_listos(self, rec: dict):
        self.recorridos = rec
        if self.ruta_busqueda:
            nucleo.guardar_busqueda(self.consulta, self.docs, self.problemas, self.url, rec, self.ruta_busqueda)
        self.mostrar()

    # ------------------------------------------------------------------ guardar / anteriores
    def guardar_excel(self):
        if not self.docs:
            return self.aviso("Primero busque algo.")
        if self._informe_temas is not None:
            return self.abrir(temas.guardar_excel(self._informe_temas, self._ruta_excel_temas()))
        nombre = rutas.nombre_archivo_seguro(self.consulta.nombre(), 60)
        ruta = rutas.carpeta_trabajo() / f"Quipux - {nombre} - {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
        self.abrir(nucleo.guardar_excel(self.consulta, self.vista or self.docs, self.recorridos, ruta, self.url))

    def anteriores(self):
        lista = nucleo.busquedas_anteriores()
        if not lista:
            return self.aviso("Todavía no hay búsquedas guardadas.")
        m = QMenu(self)
        for p in lista[:30]:
            m.addAction(p.stem, lambda p=p: self._cargar(p))
        m.addSeparator()
        m.addAction("Abrir la carpeta de búsquedas", lambda: self.abrir(nucleo.carpeta_busquedas()))
        m.exec(self.cursor().pos())

    def _cargar(self, p: Path):
        try:
            d = nucleo.leer_busqueda(p)
        except Exception as e:  # noqa: BLE001
            return self.error(f"No se pudo leer esa búsqueda: {e}")
        c = d["consulta"]
        self.consulta, self.docs, self.recorridos = c, d.get("documentos") or [], d.get("recorridos") or {}
        self.problemas, self.ruta_busqueda = d.get("problemas") or [], p
        self.solo_ids = self._informe_temas = None
        self.e_texto.setText(c.texto)
        self.e_numero.setText(c.numero)
        self.e_de.setText(c.remitente)
        self.e_para.setText(c.destinatario)
        for f, v in ((self.f_desde, c.desde), (self.f_hasta, c.hasta)):
            if v:
                f.setDate(QDate.fromString(v, "yyyy-MM-dd"))
        self.e_filtro.clear()
        self.mostrar()
        self.estado.setText(f"Búsqueda del {d.get('guardado', '')[:16].replace('T', ' ')}: {len(self.docs)} documentos.")

    # ------------------------------------------------------------------ cerrar
    def _cerrar_navegador(self):
        if self.con is not None:
            self.con.cerrar()
            self.con = None


def diagnostico(silencioso: bool) -> int:
    """Se prueba con resultados de Quipux FICTICIOS (nunca datos reales y sin entrar a Quipux)."""
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    html = ("<table><tr><th>No. Documento</th><th></th><th>Fecha Documento</th><th>No. de Referencia</th>"
            "<th>Asunto</th><th>Usuario Actual</th><th>Área Actual</th><th>De</th><th>Para</th>"
            "<th>Tipo de Documento</th><th>Estado</th></tr><tr><td>PRUEBA-2099-0001-M</td><td><a href='javascript:"
            "mostrar_documento(\"1\",\"PRUEBA-2099-0001-M\")'></a></td><td>2099-01-02</td><td></td><td>Proyecto "
            "ficticio</td><td>Persona Uno</td><td>AREA</td><td>Persona Uno</td><td>Persona Dos</td><td>Memorando"
            "</td><td>Enviado</td></tr></table>")
    docs = dg.prueba("Leer resultados de Quipux", lambda: Q.leer_avanzada(html)[0])
    dg.prueba("Número leído", lambda: bool(docs) and docs[0]["numero"] == "PRUEBA-2099-0001-M")
    dg.prueba("Quién aparece más", lambda: nucleo.personas(docs or [])[0]["persona"] == "Persona Uno")
    c = Q.Consulta(texto="proyecto", desde="2099-01-01", hasta="2099-12-31")
    dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(c, docs or [], {}, tmp / "p.xlsx").exists())
    dg.prueba("Resumen e historia", lambda: "Persona Uno" in historia.como_texto(historia.resumen(docs or [])))
    ts, malas = temas.leer_temas(temas.TEMAS_INICIALES)
    r = {"documentos": temas.juntar([(ts[0], docs or [])]), "problemas": [], "sin_hacer": [], "temas": ts,
         "cuantos": [(ts[0].nombre(), ts[0].informes, docs or [])], "desde": "2098-01-01", "hasta": "2099-12-31"}
    dg.prueba("Varios temas para un informe", lambda: not malas and temas.guardar_excel(r, tmp / "t.xlsx").exists())
    dg.prueba("Números para bajar", lambda: bajar.leer_numeros("ver IMI-X-2099-0001-M, imi-x-2099-0001-m") ==
              ["IMI-X-2099-0001-M"])
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
