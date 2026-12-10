"""Ventana del Explorador de sitios: pestaña Explorar (dirección, sesión, límites) y pestaña Buscar."""
from __future__ import annotations

import json
import tempfile
from pathlib import Path

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QComboBox, QDoubleSpinBox, QFormLayout, QGroupBox,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit, QPlainTextEdit, QSpinBox, QTableWidget,
                               QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import NOMBRE, ULTIMO_DIA, VERSION, cdp, credenciales, nucleo

rutas.NOMBRE = NOMBRE

ESPERA_PREGUNTA = 10   # segundos para contestar «¿Hago clic...?»; después sigue con «No»


class _Control:
    """Lo que el modo navegador mira para parar (el recorrido corre en el hilo de la ventana)."""
    def __init__(self, ventana):
        self.v = ventana
        self.parar = False       # se cierra el programa
        self.detener = False     # botón Detener

    def avisar(self, i, n, texto=""):
        if i and texto:
            self.v.escribir(f"{i}. {texto}")


AYUDA = ("Ponga la dirección del sitio y pulse «Explorar desde cero». El programa recorre solo las páginas de "
         "ese sitio y guarda todo en Documentos\\Explorador de sitios. Puede detenerlo y seguir otro día con "
         "«Continuar donde quedó». Nunca abre enlaces de Cerrar sesión, Eliminar o Borrar.")


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1150, 760)
        self.trabajo = None
        self.control = None
        self.ultimo: dict = {}
        tabs = QTabWidget()
        self.cuerpo.addWidget(tabs, 1)
        tabs.addTab(self._pestana_explorar(), "1. Explorar un sitio")
        tabs.addTab(self._pestana_buscar(), "2. Buscar en lo guardado")
        tabs.currentChanged.connect(lambda i: i == 1 and self.cargar_sitios())
        self._recordar()

    # ------------------------------------------------------------------ pestaña Explorar
    def _pestana_explorar(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        ayuda = QLabel(AYUDA)
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        f = QFormLayout()
        self.direccion = QLineEdit()
        self.direccion.setPlaceholderText("https://www.ejemplo.gob.ec/")
        self.direccion.editingFinished.connect(self.cargar_ajustes_sitio)
        f.addRow("Dirección del sitio:", self.direccion)
        v.addLayout(f)

        g = QGroupBox("Inicio de sesión (solo si el sitio pide usuario y contraseña)")
        g.setCheckable(True)
        g.setChecked(False)
        self.g_sesion = g
        fs = QFormLayout(g)
        self.login = QLineEdit()
        self.login.setPlaceholderText("Dirección de la página donde se escribe la clave")
        self.usuario = QLineEdit()
        self.usuario.setPlaceholderText("Si el sitio pide el correo, escríbalo completo")
        self.panel = QLineEdit()
        self.panel.setPlaceholderText("Solo si la página tiene varias pestañas de entrada (ej. SMART-GOB)")
        self.clave = QLineEdit()
        self.clave.setEchoMode(QLineEdit.EchoMode.Password)
        self.recordar = QCheckBox("Recordar usuario y clave en esta PC (la clave queda cifrada con su cuenta de Windows)")
        self.recordar.setChecked(True)
        fila = QHBoxLayout()
        fila.addWidget(self.recordar, 1)
        self.boton("Olvidar clave guardada", self.olvidar_clave, fila)
        fs.addRow("Página de inicio de sesión:", self.login)
        fs.addRow("Panel de entrada:", self.panel)
        fs.addRow("Usuario:", self.usuario)
        fs.addRow("Clave:", self.clave)
        fs.addRow(fila)
        v.addWidget(g)

        gl = QGroupBox("Límites (para no cargar el sitio)")
        fl = QFormLayout(gl)
        self.max_pag = QSpinBox()
        self.max_pag.setRange(1, 200000)
        self.max_pag.setValue(500)
        self.espera = QDoubleSpinBox()
        self.espera.setRange(0.3, 60)
        self.espera.setSingleStep(0.5)
        self.espera.setValue(1.0)
        self.espera.setSuffix(" segundos")
        self.max_mb = QSpinBox()
        self.max_mb.setRange(1, 4000)
        self.max_mb.setValue(50)
        self.max_mb.setSuffix(" MB")
        self.prof = QSpinBox()
        self.prof.setRange(0, 100)
        self.prof.setSpecialValueText("sin límite")
        self.modo_nav = QCheckBox("Modo navegador: para sitios con menús y botones de JavaScript (ej. SmartGob). "
                                  "Más lento, pero despliega los menús y hace clic en ellos")
        self.cual_nav = QComboBox()
        self.cual_nav.addItem("Navegador interno del programa", "")
        for clave, nombre in cdp.NOMBRES.items():
            if cdp.buscar_navegador(clave):
                self.cual_nav.addItem(f"{nombre} (el de este equipo, se ve en pantalla)", clave)
        i_brave = self.cual_nav.findData("brave")
        if i_brave >= 0:
            self.cual_nav.setCurrentIndex(i_brave)
        self.ver_nav = QCheckBox("Mostrar el navegador mientras explora (para mirar por dónde va; si pide entrar y no puede solo, le avisa y usted entra a mano)")
        self.ver_nav.setChecked(True)
        self.docs = QCheckBox("Bajar documentos (PDF, Word, Excel, PowerPoint, ZIP...)")
        self.docs.setChecked(True)
        self.fichas = QCheckBox("Buscadores con tablas largas (ej. convenios del Municipio): abrir también la ficha de "
                                "cada fila y bajar su PDF si «Bajar documentos» está marcado. Lento: un pedido por fila. "
                                "Sin marcar, igual se guardan TODAS las filas de la tabla")
        self.subdom = QCheckBox("Incluir subdominios (ej. tramites.sitio.gob.ec si empezó en sitio.gob.ec)")
        self.debajo = QCheckBox("Solo páginas dentro de la carpeta de la dirección (ej. solo /tramites/...)")
        self.robots = QCheckBox("Respetar lo que el sitio pide a los programas (robots.txt) — recomendado")
        self.robots.setChecked(True)
        self.cert = QCheckBox("El sitio tiene el certificado de seguridad vencido: seguir de todas formas")
        fl.addRow("Navegador para el modo navegador:", self.cual_nav)
        fl.addRow("Máximo de páginas en esta vuelta:", self.max_pag)
        fl.addRow("Esperar entre una página y otra:", self.espera)
        fl.addRow("No bajar documentos de más de:", self.max_mb)
        fl.addRow("Profundidad (clics desde la dirección):", self.prof)
        for c in (self.modo_nav, self.ver_nav, self.docs, self.fichas, self.subdom, self.debajo, self.robots, self.cert):
            fl.addRow(c)
        v.addWidget(gl)

        fila = QHBoxLayout()
        self.b_cero = self.boton("Explorar desde cero", lambda: self.explorar(False), fila)
        self.b_seguir = self.boton("Continuar donde quedó", lambda: self.explorar(True), fila)
        self.b_parar = self.boton("Detener", self.detener, fila)
        self.b_parar.setEnabled(False)
        fila.addStretch(1)
        self.boton("Abrir carpeta del sitio", self.abrir_carpeta, fila)
        self.boton("Abrir mapa (Excel)", self.abrir_mapa, fila)
        v.addLayout(fila)
        self.registro = QPlainTextEdit()
        self.registro.setReadOnly(True)
        self.registro.setMaximumBlockCount(3000)
        v.addWidget(self.registro, 1)
        return w

    def ajustes(self) -> nucleo.Ajustes:
        sesion = self.g_sesion.isChecked()
        return nucleo.Ajustes(
            inicio=self.direccion.text().strip(), max_paginas=self.max_pag.value(), espera=self.espera.value(),
            max_mb=self.max_mb.value(), profundidad=self.prof.value(), documentos=self.docs.isChecked(),
            fichas=self.fichas.isChecked(),
            subdominios=self.subdom.isChecked(), solo_debajo=self.debajo.isChecked(),
            certificado_estricto=not self.cert.isChecked(), navegador=self.modo_nav.isChecked(), ver_navegador=self.ver_nav.isChecked(), navegador_externo=self.cual_nav.currentData() or "", respetar_robots=self.robots.isChecked(),
            login_url=self.login.text().strip() if sesion else "", panel=self.panel.text().strip() if sesion else "",
            usuario=self.usuario.text().strip() if sesion else "",
            clave=self.clave.text() if sesion else "")

    def poner_ajustes(self, d: dict) -> None:
        if not d:
            return
        self.max_pag.setValue(int(d.get("max_paginas", 500)))
        self.espera.setValue(float(d.get("espera", 1.0)))
        self.max_mb.setValue(int(d.get("max_mb", 50)))
        self.prof.setValue(int(d.get("profundidad", 0)))
        self.docs.setChecked(bool(d.get("documentos", True)))
        self.fichas.setChecked(bool(d.get("fichas", False)))
        self.subdom.setChecked(bool(d.get("subdominios", False)))
        self.debajo.setChecked(bool(d.get("solo_debajo", False)))
        self.robots.setChecked(bool(d.get("respetar_robots", True)))
        self.cert.setChecked(not d.get("certificado_estricto", True))
        self.modo_nav.setChecked(bool(d.get("navegador", False)))
        self.ver_nav.setChecked(bool(d.get("ver_navegador", True)))
        i = self.cual_nav.findData(d.get("navegador_externo", ""))
        if i >= 0:
            self.cual_nav.setCurrentIndex(i)
        self.g_sesion.setChecked(bool(d.get("login_url")))
        if d.get("login_url"):
            self.login.setText(d["login_url"])
        self.panel.setText(d.get("panel", ""))

    def _sitio(self) -> str:
        t = self.direccion.text().strip()
        return nucleo.nombre_sitio(t if "://" in t else "https://" + t) if t else ""

    def cargar_ajustes_sitio(self):
        sitio = self._sitio()
        if not sitio:
            return
        carpeta = rutas.carpeta_trabajo() / sitio
        if (carpeta / "ajustes.json").exists():
            self.poner_ajustes(nucleo.leer_ajustes(carpeta))
        usuario, clave = credenciales.leer(sitio)
        if usuario:
            self.g_sesion.setChecked(True)
            self.usuario.setText(usuario)
            self.clave.setText(clave)

    def olvidar_clave(self):
        sitio = self._sitio()
        if sitio:
            credenciales.olvidar(sitio)
        self.clave.clear()
        self.aviso("Listo: se borró el usuario y la clave guardados de este sitio.")

    def escribir(self, texto: str):
        self.registro.appendPlainText(texto)

    def explorar(self, continuar: bool):
        aj = self.ajustes()
        if not aj.inicio:
            return self.aviso("Escriba la dirección del sitio.")
        if aj.login_url and not (aj.usuario and aj.clave):
            return self.aviso("Para iniciar sesión escriba el usuario y la clave.")
        if self.g_sesion.isChecked() and not aj.login_url:
            return self.aviso("Escriba la dirección de la página donde se pone la clave.")
        if aj.espera < 1 and not self.pregunta("Con menos de 1 segundo entre páginas se carga más al sitio. ¿Seguir?"):
            return
        sitio = self._sitio()
        if aj.login_url and self.recordar.isChecked():
            try:
                if not credenciales.guardar(sitio, aj.usuario, aj.clave):
                    self.escribir("Aviso: la clave no se guardó (solo se puede cifrar en Windows).")
            except OSError as e:
                self.escribir(f"Aviso: no se pudo guardar la clave ({e}).")
        if not continuar and (rutas.carpeta_trabajo() / sitio / "indice.sqlite").exists():
            if not self.pregunta("Este sitio ya se exploró. «Desde cero» vuelve a revisar todo (los archivos "
                                 "bajados se reemplazan).\n¿Seguir?"):
                return
        self.ultimo = {"direccion": self.direccion.text().strip()}
        self.escribir(f"\n=== {'Continuando' if continuar else 'Explorando'} {aj.inicio} ===")
        self.b_cero.setEnabled(False)
        self.b_seguir.setEnabled(False)
        self.b_parar.setEnabled(True)
        if aj.navegador:
            return self._explorar_navegador(aj, continuar)
        self.trabajo = self.en_segundo_plano(nucleo.explorar, aj, continuar, al_terminar=self.terminado,
                                             al_fallar=self.fallo)
        self.trabajo.progreso.connect(lambda i, n, t: self.escribir(f"{i}. {t}") if i else None)

    def _explorar_navegador(self, aj, continuar):
        """El navegador interno corre en el hilo de la ventana (con esperas que no la congelan)."""
        from . import navegador
        explorar_nav = navegador.explorar_navegador
        if aj.navegador_externo:
            from . import navegador_cdp
            explorar_nav = navegador_cdp.explorar_cdp
        ctl = self.control = _Control(self)
        self.escribir("Modo navegador: abriendo el sitio (puede tardar un poco; la ventana sigue activa)...")
        try:
            r = explorar_nav(aj, ctl, continuar, self.pedir_manual, self.pedir_confirmacion)
        except Exception as e:  # noqa: BLE001
            import traceback
            self.control = None
            return self.fallo(f"Falló el modo navegador: {e}\n{traceback.format_exc()[-800:]}")
        self.control = None
        if not ctl.parar:        # (si cerraron el programa, no hay a quién avisarle)
            self.terminado(r)

    def pedir_confirmacion(self, etiqueta: str, pantalla: str, tipo: str, segundos: int | None = None) -> str:
        """Antes de un botón como Editar / Iniciar / Nuevo: la persona decide. Devuelve si/no/si_todos/no_todos."""
        from PySide6.QtWidgets import QMessageBox
        caja = QMessageBox(self)
        caja.setWindowTitle("¿Hago clic en este botón?")
        caja.setIcon(QMessageBox.Icon.Question)
        caja.setText(f"En la pantalla «{pantalla}» hay un botón «{etiqueta}».\n\n"
                     "Si dice que sí, el programa solo hace clic para VER lo que se abre (cuadros, pasos). "
                     "Nunca pulsa Guardar, Enviar, Eliminar, Firmar ni nada que cambie datos.\n\n"
                     f"Si no contesta en {ESPERA_PREGUNTA if segundos is None else segundos} segundos, sigue con «No».")
        b_si = caja.addButton("Sí", QMessageBox.ButtonRole.YesRole)
        b_no = caja.addButton("No", QMessageBox.ButtonRole.NoRole)
        b_st = caja.addButton(f"Sí a todos los «{tipo}»", QMessageBox.ButtonRole.AcceptRole)
        b_nt = caja.addButton(f"No a ningún «{tipo}»", QMessageBox.ButtonRole.RejectRole)
        caja.setDefaultButton(b_no)
        # sin respuesta en ESPERA_PREGUNTA segundos: sigue con «No» (pedido de David)
        from PySide6.QtCore import QTimer
        quedan = [ESPERA_PREGUNTA if segundos is None else segundos]
        b_no.setText(f"No ({quedan[0]})")
        reloj = QTimer(caja)

        def tic():
            quedan[0] -= 1
            if quedan[0] <= 0:
                reloj.stop()
                b_no.click()
            else:
                b_no.setText(f"No ({quedan[0]})")
        reloj.timeout.connect(tic)
        reloj.start(1000)
        caja.exec()
        reloj.stop()
        r = caja.clickedButton()
        caja.deleteLater()
        return {b_si: "si", b_st: "si_todos", b_nt: "no_todos"}.get(r, "no")

    def pedir_manual(self, pagina, texto: str) -> bool:
        """El programa no pudo entrar solo: se muestra el navegador para que la persona entre y pulse «Ya entré»."""
        if pagina is None:      # navegador externo (Brave/Chrome/Edge): la persona entra en SU ventana
            from PySide6.QtWidgets import QMessageBox
            r = QMessageBox.question(self, "Entre usted al sitio", texto + "\n\n¿Ya entró?")
            return r == QMessageBox.StandardButton.Yes
        from PySide6.QtWebEngineWidgets import QWebEngineView
        from PySide6.QtWidgets import QDialog
        dlg = QDialog(self)
        dlg.setWindowTitle("Entre al sitio y pulse «Ya entré»")
        dlg.resize(1000, 700)
        lay = QVBoxLayout(dlg)
        etiqueta = QLabel(texto)
        etiqueta.setWordWrap(True)
        lay.addWidget(etiqueta)
        vista = QWebEngineView()
        vista.setPage(pagina)
        lay.addWidget(vista, 1)
        fila = QHBoxLayout()
        fila.addStretch(1)
        b_si = self.boton("Ya entré", dlg.accept, fila)
        b_si.setDefault(True)
        self.boton("Cancelar", dlg.reject, fila)
        lay.addLayout(fila)
        ok = dlg.exec() == QDialog.DialogCode.Accepted
        try:
            vista.setPage(None)          # la página sigue siendo del programa
        except (TypeError, RuntimeError):
            pass
        dlg.deleteLater()
        return ok

    def detener(self):
        if getattr(self, "control", None) is not None:
            self.control.detener = True
            self.escribir("Deteniendo... (guarda lo hecho y el mapa)")
        if self.trabajo is not None:
            self.trabajo.detener = True
            self.escribir("Deteniendo... (guarda lo hecho y el mapa)")

    def _botones(self):
        self.b_cero.setEnabled(True)
        self.b_seguir.setEnabled(True)
        self.b_parar.setEnabled(False)
        self.trabajo = None

    def fallo(self, texto):
        self._botones()
        self.error(texto)

    def terminado(self, r: dict):
        self._botones()
        if r.get("error"):
            self.escribir(r["error"])
            return self.error(r["error"])
        for m in r.get("mensajes", []):
            self.escribir(m)
        lineas = [("Detenido. " if r.get("detenido") else "Terminado. ")
                  + f"En esta vuelta: {r['hechas']} direcciones revisadas.",
                  f"Guardado en total: {r['bien']} (de ellos {r['documentos']} documentos).",
                  f"Sin acceso o muy grandes: {r['problemas']} (hoja «No descargado», en amarillo).",
                  f"Faltan por revisar: {r['pendiente']}" + (" → use «Continuar donde quedó»." if r["pendiente"] else "."),
                  f"Carpeta: {r['carpeta']}"]
        self.escribir("\n".join(lineas))
        self.aviso("\n".join(lineas))

    def abrir_carpeta(self):
        sitio = self._sitio()
        self.abrir(rutas.carpeta_trabajo() / sitio if sitio else rutas.carpeta_trabajo())

    def abrir_mapa(self):
        sitio = self._sitio()
        x = rutas.carpeta_trabajo() / sitio / "MAPA_DEL_SITIO.xlsx" if sitio else None
        if x is None or not x.exists():
            return self.aviso("Todavía no hay mapa de este sitio: primero explórelo.")
        self.abrir(x)

    # ------------------------------------------------------------------ pestaña Buscar
    def _pestana_buscar(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Sitio:"))
        self.sitios = QComboBox()
        self.sitios.setMinimumWidth(260)
        fila.addWidget(self.sitios)
        self.buscar_txt = QLineEdit()
        self.buscar_txt.setPlaceholderText("Palabras a buscar (ej. patente requisitos) — sin importar tildes")
        self.buscar_txt.returnPressed.connect(self.buscar)
        fila.addWidget(self.buscar_txt, 1)
        self.boton("Buscar", self.buscar, fila)
        v.addLayout(fila)
        self.res_info = QLabel("")
        v.addWidget(self.res_info)
        self.tabla = QTableWidget(0, 4)
        self.tabla.setHorizontalHeaderLabels(["Tipo", "Título", "Dónde aparece", "Dirección"])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        h.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.tabla.setColumnWidth(1, 280)
        self.tabla.setColumnWidth(3, 260)
        self.tabla.setWordWrap(True)
        self.tabla.cellDoubleClicked.connect(lambda r, c: self.abrir_resultado(False))
        v.addWidget(self.tabla, 1)
        fila = QHBoxLayout()
        self.boton("Abrir lo guardado", lambda: self.abrir_resultado(False), fila,
                   "Abre la copia guardada en su PC (doble clic hace lo mismo)")
        self.boton("Abrir en internet", lambda: self.abrir_resultado(True), fila)
        self.boton("Copiar resultados (para pegar a Claude)", self.copiar_resultados, fila)
        fila.addStretch(1)
        self.boton("Revisar lo guardado", self.revisar_guardado, fila,
                   "Revisa lo ya bajado SIN volver a recorrer el sitio: qué está bien, qué conviene repetir y "
                   "qué falta. Puede dejar en la lista solo lo malo.")
        v.addLayout(fila)
        self.resultados: list[dict] = []
        return w

    def cargar_sitios(self):
        actual = self.sitios.currentText()
        self.sitios.clear()
        for s in nucleo.sitios_guardados():
            self.sitios.addItem(s["nombre"])
        if actual:
            i = self.sitios.findText(actual)
            if i >= 0:
                self.sitios.setCurrentIndex(i)
        elif self._sitio():
            i = self.sitios.findText(self._sitio())
            if i >= 0:
                self.sitios.setCurrentIndex(i)

    def buscar(self):
        sitio = self.sitios.currentText()
        if not sitio:
            return self.aviso("Primero explore un sitio en la pestaña 1.")
        self.resultados = nucleo.buscar(rutas.carpeta_trabajo() / sitio, self.buscar_txt.text())
        self.tabla.setRowCount(len(self.resultados))
        for i, r in enumerate(self.resultados):
            vals = ["Documento" if r["clase"] == "documento" else "Página", r["titulo"], r["fragmento"], r["url"]]
            for j, val in enumerate(vals):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                self.tabla.setItem(i, j, it)
        self.tabla.resizeRowsToContents()
        self.res_info.setText(f"{len(self.resultados)} resultados" + (" (se muestran los 300 mejores)"
                                                                      if len(self.resultados) >= 300 else ""))

    def revisar_guardado(self):
        """Auditor: revisa lo guardado del sitio elegido y ofrece repetir SOLO lo malo."""
        from PySide6.QtWidgets import QMessageBox
        from . import auditoria
        sitio = self.sitios.currentText()
        if not sitio:
            return self.aviso("Primero explore un sitio en la pestaña 1.")
        if getattr(self, "control", None) is not None or self.ocupado():
            return self.aviso("Espere a que termine la exploración.")
        carpeta = rutas.carpeta_trabajo() / sitio
        r = auditoria.revisar(carpeta)
        xlsx = auditoria.guardar_informe(carpeta, r)
        s = r["resumen"]
        caja = QMessageBox(self)
        caja.setWindowTitle(f"Revisión de lo guardado: {sitio}")
        caja.setText(auditoria.texto_resumen(r) + f"\n\nDetalle en {xlsx.name} (carpeta del sitio).")
        b_inf = caja.addButton("Abrir el informe", QMessageBox.ButtonRole.ActionRole)
        n = s["para_repetir"] + s["faltan_menu"]
        b_rep = caja.addButton(f"Dejar {n} para repetir", QMessageBox.ButtonRole.AcceptRole) if n else None
        caja.addButton("Cerrar", QMessageBox.ButtonRole.RejectRole)
        caja.exec()
        boton = caja.clickedButton()
        caja.deleteLater()
        if boton is b_inf:
            self.abrir(xlsx)
        elif b_rep is not None and boton is b_rep:
            hechas = auditoria.preparar_repeticion(carpeta, r)
            aj = nucleo.leer_ajustes(carpeta)
            if aj.get("inicio"):
                self.direccion.setText(aj["inicio"])
                self.cargar_ajustes_sitio()
            self.aviso(f"Listo: {hechas} pantallas quedaron en la lista (lo bueno no se tocó).\n\n"
                       "Vaya a la pestaña 1 y pulse «Continuar donde quedó».")

    def _seleccion(self) -> dict | None:
        i = self.tabla.currentRow()
        return self.resultados[i] if 0 <= i < len(self.resultados) else None

    def abrir_resultado(self, internet: bool):
        r = self._seleccion()
        if r is None:
            return
        if internet:
            QDesktopServices.openUrl(QUrl(r["url"]))
            return
        ruta = rutas.carpeta_trabajo() / self.sitios.currentText() / (r["archivo"] or "")
        if r["archivo"] and ruta.exists():
            self.abrir(ruta)
        else:
            QDesktopServices.openUrl(QUrl(r["url"]))

    def copiar_resultados(self):
        if not self.resultados:
            return
        L = [f"Búsqueda «{self.buscar_txt.text()}» en {self.sitios.currentText()}:"]
        for r in self.resultados[:60]:
            L.append(f"- {r['titulo']} — {r['url']} — {r['fragmento'][:160]}")
        QGuiApplication.clipboard().setText("\n".join(L))
        self.estado.setText("Copiado: péguelo en el chat con Claude.")

    # ------------------------------------------------------------------ recordar
    def _recordar(self):
        try:
            d = json.loads((rutas.carpeta_datos() / "ultimo.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        if d.get("direccion"):
            self.direccion.setText(d["direccion"])
            self.cargar_ajustes_sitio()

    def ocupado(self) -> bool:
        return super().ocupado() or getattr(self, "control", None) is not None

    def closeEvent(self, e):
        c = getattr(self, "control", None)
        if c is not None:
            if not self.pregunta("Todavía está explorando. ¿Cerrar de todas formas?"):
                e.ignore()
                return
            c.parar = True
            self.control = None
        super().closeEvent(e)

    def guardar_estado(self):
        if self.direccion.text().strip():
            (rutas.carpeta_datos() / "ultimo.json").write_text(
                json.dumps({"direccion": self.direccion.text().strip()}, ensure_ascii=False), encoding="utf-8")


# ---------------------------------------------------------------------- diagnóstico
def diagnostico(silencioso: bool) -> int:
    """Prueba con un sitio FICTICIO en esta PC (127.0.0.1): nunca toca sitios reales ni datos reales."""
    import os
    from . import sitio_prueba
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    var = "EXPLORADOR_DE_SITIOS_DATOS"
    antes = os.environ.get(var)
    os.environ[var] = str(tmp / "trabajo")
    srv = None
    try:
        srv, url = dg.prueba("Sitio de prueba local", lambda: sitio_prueba.arrancar()) or (None, "")
        r = dg.prueba("Explorar sitio público", lambda: nucleo.explorar(None, nucleo.Ajustes(url, espera=0), False))
        r = r or {}
        dg.prueba("Páginas y documentos guardados", lambda: r.get("bien", 0) >= 6 and r.get("documentos", 0) >= 2
                  and f"{r['bien']} guardados")
        dg.prueba("Buscar dentro de un PDF", lambda: bool(nucleo.buscar(r["carpeta"], "cedula RUC")))
        dg.prueba("Mapa en Excel", lambda: (r["carpeta"] / "MAPA_DEL_SITIO.xlsx").exists())
        dg.prueba("Nunca abre Eliminar ni Cerrar sesión", lambda: _probar_sesion(url))
        dg.prueba("Navegador interno (menús con JavaScript)", lambda: _probar_navegador(url))
        dg.prueba("Entrada con dos paneles (SmartGob)", lambda: _probar_dos_paneles(url))
        dg.prueba("Buscador con tabla larga dentro de un marco (como el de convenios de Ibarra)", _probar_tablas)
        dg.prueba("Clave cifrada con Windows", _probar_clave)
        dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
        dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    finally:
        if srv is not None:
            srv.shutdown()
            srv.server_close()
        if antes is None:
            os.environ.pop(var, None)
        else:
            os.environ[var] = antes
    return dg.terminar(silencioso)


def _probar_sesion(url: str) -> bool:
    from . import sitio_prueba
    aj = nucleo.Ajustes(url + "sistema/bandeja", espera=0, login_url=url + "sistema/iniciarSesion",
                        usuario=sitio_prueba.USUARIO, clave=sitio_prueba.CLAVE)
    r = nucleo.explorar(None, aj, False)
    if r.get("error"):
        raise RuntimeError(r["error"])
    malas = [v for v in sitio_prueba.Sitio.visitas if "eliminar" in v or "cerrarSesion" in v]
    return not malas and bool(nucleo.buscar(r["carpeta"], "licencia ambiental"))


def _probar_navegador(url: str):
    """Abre un sitio ficticio con menús JavaScript en el navegador interno y revisa que haga los clics."""
    import sys
    from PySide6.QtCore import QCoreApplication, Qt
    from PySide6.QtWidgets import QApplication
    from . import navegador
    if QApplication.instance() is None:
        QCoreApplication.setAttribute(Qt.ApplicationAttribute.AA_ShareOpenGLContexts, True)
        QApplication(sys.argv)
    r = navegador.explorar_navegador(nucleo.Ajustes(url + "js/", espera=0.2, max_paginas=20, navegador=True),
                                     None, False)
    if r.get("error"):
        raise RuntimeError(r["error"])
    if not nucleo.buscar(r["carpeta"], "telefono ficticio") or not nucleo.buscar(r["carpeta"], "Reporte mensual"):
        return False
    from . import sitio_prueba
    return (not sitio_prueba.Sitio.peligro_tocado) and f"{r['bien']} pantallas"


def _probar_dos_paneles(url: str) -> bool:
    from . import sitio_prueba, web
    ok, msg = web.Cliente(0).iniciar_sesion(url + "sg/iniciarSesion", sitio_prueba.SG_USUARIO,
                                            sitio_prueba.SG_CLAVE, "SMART-GOB")
    if not ok:
        raise RuntimeError(msg)
    return True


def _probar_tablas():
    from piezas import scriptcase_prueba
    srv, base = scriptcase_prueba.arrancar()
    try:
        r = nucleo.explorar(None, nucleo.Ajustes(base + "/site/consulta/", espera=0, fichas=True,
                                                 max_paginas=60), False)
        if r.get("error"):
            raise RuntimeError(r["error"])
        listados = list((r["carpeta"] / "listados").glob("*.xlsx"))
        return len(listados) >= 1 and bool(scriptcase_prueba.Estado.bajados) and f"{len(scriptcase_prueba.Estado.bajados)} fichas con PDF"
    finally:
        srv.shutdown()
        srv.server_close()


def _probar_clave() -> bool | str:
    if not credenciales.disponible():
        return "solo en Windows"
    credenciales.guardar("diagnostico.local", "usuario", "clave-de-prueba")
    ok = credenciales.leer("diagnostico.local") == ("usuario", "clave-de-prueba")
    credenciales.olvidar("diagnostico.local")
    return ok


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
