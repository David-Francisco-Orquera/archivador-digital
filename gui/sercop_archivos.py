"""Ventana «Bajar PDF del proceso» (pedido de David 2026-12-18).

Izquierda: el portal de compras públicas en un navegador interno. El programa pone el código del proceso
en el buscador; si el portal pide el captcha, David lo escribe y pulsa Buscar y abre el proceso. En la
página del proceso el programa abre la pestaña «Archivos» y baja SOLO los PDF.
Derecha: los PDF bajados con su vista previa y dos botones:
  «Sí me sirve» (Alt+S) -> se mueve a 01_HABILITANTES del convenio;
  «No es» (Alt+N)       -> se borra y no se vuelve a bajar.
Solo navega dentro de compraspublicas.gob.ec. No llena nada más que el código ni pulsa otra cosa que la
pestaña «Archivos»; los avisos «¿Está seguro?» se contestan que no. La lógica está en salida/sercop_archivos.py.
"""
from __future__ import annotations

import json
import os
import time
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QGuiApplication, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QComboBox, QDialog, QHBoxLayout, QLabel, QListWidget, QListWidgetItem, QMessageBox, QPushButton,
    QScrollArea, QSplitter, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import abrir, log_error, mostrar_en_carpeta
from gui.vista_entrega import hojasComoImagen
from salida import sercop_archivos as A

if os.name != "nt":   # (pruebas en Linux)
    os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--no-sandbox --disable-gpu --disable-software-rasterizer")


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(34)
    if principal:
        b.setObjectName("principal")
    return b


class VentanaArchivosSercop(QDialog):
    def __init__(self, procesos: list[dict], convenio: str | Path, inicio: int = 0, parent=None,
                 con_navegador: bool = True, hosts_extra: tuple[str, ...] = ()):
        super().__init__(parent)
        self.setWindowTitle("Bajar PDF del proceso desde el SERCOP")
        self.resize(1400, 880)
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        self.procesos = [p for p in procesos if p.get("codigo") or p.get("ocid")]
        self.reg = A.Descargas(convenio)
        self.hosts_extra = tuple(hosts_extra)
        self.cola: list[dict] = []
        self.activas: list = []
        self.cambios = False
        self.page = self.perfil = self.vista = None
        self._ultima_auto = ""
        self._en_curso = None
        self._pedido = 0.0

        v = QVBoxLayout(self)
        arriba = QHBoxLayout()
        arriba.addWidget(QLabel("Proceso:"))
        self.combo = QComboBox()
        for p in self.procesos:
            cod = p.get("codigo") or p.get("ocid")
            self.combo.addItem(f"{cod} — {(p.get('objeto') or p.get('descripcion') or '')[:90]}", cod)
        arriba.addWidget(self.combo, 1)
        self.b_buscar = _boton("Buscarlo en el portal")
        self.b_bajar = _boton("Bajar los PDF de esta página", principal=True)
        arriba.addWidget(self.b_buscar)
        arriba.addWidget(self.b_bajar)
        v.addLayout(arriba)
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        v.addWidget(self.lbl)

        sp = QSplitter(Qt.Horizontal)
        izq = QWidget()
        self.l_izq = QVBoxLayout(izq)
        self.l_izq.setContentsMargins(0, 0, 0, 0)
        sp.addWidget(izq)
        der = QWidget()
        ld = QVBoxLayout(der)
        ld.setContentsMargins(0, 0, 0, 0)
        ld.addWidget(QLabel("PDF bajados de este proceso:"))
        self.lista = QListWidget()
        self.lista.setMaximumHeight(170)
        self.lista.currentRowChanged.connect(self._ver)
        ld.addWidget(self.lista)
        self.area = QScrollArea()
        self.area.setWidgetResizable(True)
        self.hojas = QWidget()
        self.l_hojas = QVBoxLayout(self.hojas)
        self.l_hojas.setAlignment(Qt.AlignTop)
        self.area.setWidget(self.hojas)
        ld.addWidget(self.area, 1)
        fila = QHBoxLayout()
        self.b_si = _boton("Sí me sirve (a 01_HABILITANTES)", principal=True)
        self.b_no = _boton("No es (se borra)")
        self.b_abrir = _boton("Abrir")
        self.b_carpeta = _boton("Abrir carpeta")
        for b in (self.b_si, self.b_no, self.b_abrir, self.b_carpeta):
            fila.addWidget(b)
        ld.addLayout(fila)
        sp.addWidget(der)
        sp.setSizes([820, 560])
        v.addWidget(sp, 1)

        self.b_si.clicked.connect(self._sirve)
        self.b_no.clicked.connect(self._noEs)
        self.b_abrir.clicked.connect(lambda: self._actual() and abrir(self.reg.convenio / self._actual()["ruta"]))
        self.b_carpeta.clicked.connect(self._abrirCarpeta)
        QShortcut(QKeySequence("Alt+S"), self, activated=self._sirve)
        QShortcut(QKeySequence("Alt+N"), self, activated=self._noEs)
        self.combo.currentIndexChanged.connect(self._cambioProceso)
        self.b_buscar.clicked.connect(self._buscarEnPortal)
        self.b_bajar.clicked.connect(self._bajar)

        self.timer = QTimer(self)
        self.timer.setInterval(400)
        self.timer.timeout.connect(self._revisarDescargas)

        if con_navegador:
            self._armarNavegador()
        else:
            self.b_buscar.setEnabled(False)
            self.b_bajar.setEnabled(False)
        if self.procesos:
            self.combo.setCurrentIndex(max(0, min(inicio, len(self.procesos) - 1)))
            self._cambioProceso()

    # ------------------------------------------------------------------ navegador
    def _armarNavegador(self) -> None:
        from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineProfile
        from PySide6.QtWebEngineWidgets import QWebEngineView
        dueno = self

        class _Pagina(QWebEnginePage):
            def acceptNavigationRequest(self, url, tipo, principal):
                ok = A.permitido(url.toString(), dueno.hosts_extra)
                if not ok and principal:
                    dueno.lbl.setText("Ese enlace sale del portal de compras públicas: no se abre aquí.")
                return ok

            def javaScriptConfirm(self, origen, mensaje):
                return False

            def javaScriptAlert(self, origen, mensaje):
                dueno.lbl.setText("El portal dice: " + str(mensaje)[:200])

            def createWindow(self, tipo):      # ventanas nuevas del portal se abren aquí mismo
                return self

        self.perfil = QWebEngineProfile(self)          # sin guardar nada en disco
        self.perfil.downloadRequested.connect(self._descarga)
        self.page = _Pagina(self.perfil, self)
        from PySide6.QtWebEngineCore import QWebEngineSettings
        st = self.page.settings()             # los PDF se bajan, no se abren dentro del navegador
        for nombre in ("PdfViewerEnabled", "PluginsEnabled"):
            atributo = getattr(QWebEngineSettings.WebAttribute, nombre, None)
            if atributo is not None:
                st.setAttribute(atributo, False)
        self.vista = QWebEngineView()
        self.vista.setPage(self.page)
        self.page.loadFinished.connect(self._cargada)
        self.l_izq.addWidget(self.vista)

    def _codigo(self) -> str:
        return self.combo.currentData() or ""

    def _cambioProceso(self, *_):
        self._llenarLista()
        if self.page is not None:
            self._buscarEnPortal()

    def _buscarEnPortal(self):
        cod = self._codigo()
        QGuiApplication.clipboard().setText(cod)
        self.lbl.setText(f"Abriendo el buscador del portal con {cod} (también está copiado: Ctrl+V). Si pide el "
                         "código de la imagen, escríbalo, pulse Buscar y abra el proceso.")
        self.page.load(QUrl(A.BUSCADOR))

    def _cargada(self, ok: bool):
        if not ok or self.page is None:
            return
        url = self.page.url().toString()
        if A.esPaginaDeProceso(url):
            if url != self._ultima_auto:      # una vez por página: abre «Archivos» y baja
                self._ultima_auto = url
                self.lbl.setText("Página del proceso: abriendo «Archivos» para bajar los PDF…")
                self.page.runJavaScript(A.JS_PESTANA_ARCHIVOS, 0, lambda _r: QTimer.singleShot(2500, self._bajar))
        elif "buscarproceso" in url.lower():
            self.page.runJavaScript(A.jsPonerCodigo(self._codigo()), 0, self._codigoPuesto)

    def _codigoPuesto(self, r):
        if r != "ok":
            self.lbl.setText(f"Pegue el código {self._codigo()} (Ctrl+V) en el buscador del portal, escriba el "
                             "código de la imagen si lo pide, pulse Buscar y abra el proceso.")

    def _bajar(self):
        if self.page is None:
            return
        self.page.runJavaScript(A.JS_ENLACES, 0, self._conEnlaces)

    def _conEnlaces(self, r):
        try:
            enlaces = json.loads(r or "[]")
        except ValueError:
            enlaces = []
        cod = self._codigo()
        nuevos = A.enlacesDeArchivos(enlaces, self.reg.vistos(cod) | {c["url"] for c in self.cola}, self.hosts_extra)
        if not nuevos:
            self.lbl.setText("En esta página no hay PDF nuevos para bajar. Si es la página del proceso, abra la "
                             "pestaña «Archivos» y pulse «Bajar los PDF de esta página».")
            return
        for e in nuevos:
            e["codigo"] = cod
        self.cola += nuevos
        self.lbl.setText(f"Bajando {len(self.cola)} archivo(s)… (solo se guardan los PDF)")
        self._siguiente()

    def _siguiente(self):
        """De a uno, para no cargar al portal."""
        if self.activas or not self.cola or self.page is None:
            return
        self._en_curso = self.cola.pop(0)
        self._pedido = time.monotonic()
        self.page.download(QUrl(self._en_curso["url"]))
        self.timer.start()

    def _descarga(self, item) -> None:
        e = getattr(self, "_en_curso", None)
        if e is None or e.get("ruta"):        # lo bajó David con un clic en el portal
            e = {"codigo": self._codigo(), "url": item.url().toString(), "texto": "", "manual": True}
        tipo = (item.mimeType() or "").lower()
        if tipo and "pdf" not in tipo and "octet" not in tipo and not item.downloadFileName().lower().endswith(".pdf"):
            item.cancel()                     # solo PDF
            self.reg._proc(e["codigo"])["descartados"].append(e["url"])
            if not e.get("manual"):
                self._en_curso = None
                QTimer.singleShot(200, self._siguiente)
            return
        carpeta = self.reg.carpetaDe(e["codigo"])
        destino = A._libre(carpeta, A.nombrePdf(e["texto"], item.downloadFileName()))
        item.setDownloadDirectory(str(carpeta))
        item.setDownloadFileName(destino.name)
        item.accept()
        e["ruta"] = destino
        self.activas.append((item, e))
        self.timer.start()

    def _revisarDescargas(self):
        hecho = False
        for item, e in list(self.activas):
            if not item.isFinished():
                continue
            self.activas.remove((item, e))
            hecho = True
            ruta = Path(item.downloadDirectory()) / item.downloadFileName()
            if ruta.exists():
                a = self.reg.agregar(e["codigo"], e["url"], e["texto"], ruta)
                if a is not None:
                    self.cambios = True
            else:
                log_error(f"SERCOP PDF: no se bajó {e['url']}")
        en_curso = getattr(self, "_en_curso", None)
        if en_curso is not None and not en_curso.get("ruta") and not hecho:
            if time.monotonic() - getattr(self, "_pedido", 0) < 15:
                return                        # todavía no responde el portal
            self.reg._proc(en_curso["codigo"])["descartados"].append(en_curso["url"])   # no entregó nada
        if not self.activas:
            if self.cola:
                self._en_curso = None
                self._siguiente()
            else:
                self.timer.stop()
                self._llenarLista()
                r = self.reg.resumen(self._codigo())
                self.lbl.setText(f"Listo: {r['pendientes']} PDF por revisar a la derecha. «Sí me sirve» lo pasa a "
                                 "01_HABILITANTES; «No es» lo borra.")

    # ------------------------------------------------------------------ visor y decisiones
    def _llenarLista(self):
        self.lista.blockSignals(True)
        self.lista.clear()
        for a in self.reg.archivos(self._codigo()):
            marca = {"pendiente": "•", "sirve": "✓"}.get(a["estado"], "•")
            txt = f"{marca} {a['nombre']}" + ("   [ACTA]" if a.get("acta") else "")
            if a["estado"] == "sirve":
                txt += "   (en 01_HABILITANTES)"
            it = QListWidgetItem(txt)
            it.setData(Qt.UserRole, a)
            self.lista.addItem(it)
        self.lista.blockSignals(False)
        pend = [i for i in range(self.lista.count()) if self.lista.item(i).data(Qt.UserRole)["estado"] == "pendiente"]
        self.lista.setCurrentRow(pend[0] if pend else (0 if self.lista.count() else -1))
        self._ver(self.lista.currentRow())

    def _actual(self) -> dict | None:
        it = self.lista.currentItem()
        return it.data(Qt.UserRole) if it else None

    def _ver(self, _fila: int):
        while self.l_hojas.count():
            w = self.l_hojas.takeAt(0).widget()
            if w:
                w.deleteLater()
        a = self._actual()
        pendiente = bool(a and a["estado"] == "pendiente")
        self.b_si.setEnabled(pendiente)
        self.b_no.setEnabled(pendiente)
        self.b_abrir.setEnabled(a is not None)
        if not a:
            return
        try:
            imgs, total = hojasComoImagen(self.reg.convenio / a["ruta"], max(300, self.area.viewport().width() - 30), 6)
        except Exception as e:  # noqa: BLE001  PDF dañado: se avisa y se puede borrar
            imgs, total = [], 0
            self.l_hojas.addWidget(QLabel(f"No se pudo mostrar ({type(e).__name__}). Use «Abrir»."))
        for img in imgs:
            et = QLabel()
            et.setPixmap(QPixmap.fromImage(img))
            self.l_hojas.addWidget(et)
        if total > len(imgs):
            self.l_hojas.addWidget(QLabel(f"… y {total - len(imgs)} hoja(s) más: use «Abrir»."))

    def _sirve(self):
        a = self._actual()
        if not a or a["estado"] != "pendiente":
            return
        try:
            destino = self.reg.sirve(self._codigo(), a)
        except OSError as e:
            QMessageBox.warning(self, "No se pudo mover", f"{e}\n\n¿Está abierto el PDF?")
            return
        self.cambios = True
        self.lbl.setText(f"Movido a {destino.parent.name}: {destino.name}")
        self._llenarLista()

    def _noEs(self):
        a = self._actual()
        if not a or a["estado"] != "pendiente":
            return
        try:
            self.reg.noEs(self._codigo(), a)
        except OSError as e:
            QMessageBox.warning(self, "No se pudo borrar", f"{e}\n\n¿Está abierto el PDF?")
            return
        self.cambios = True
        self.lbl.setText(f"Borrado: {a['nombre']}")
        self._llenarLista()

    def _abrirCarpeta(self):
        a = self._actual()
        mostrar_en_carpeta(self.reg.convenio / a["ruta"]) if a else abrir(self.reg.carpetaDe(self._codigo()))

    # ------------------------------------------------------------------ cierre
    def closeEvent(self, ev):
        self.timer.stop()
        self.cola.clear()
        for item, _e in self.activas:
            try:
                item.cancel()
            except RuntimeError:
                pass
        self.activas.clear()
        if self.vista is not None:            # la página antes que el perfil (si no, Qt se queja al cerrar)
            self.vista.setPage(None)
            self.page.deleteLater()
            self.page = None
            self.vista.deleteLater()
            self.vista = None
        if self.perfil is not None:
            self.perfil.deleteLater()
            self.perfil = None
        super().closeEvent(ev)
