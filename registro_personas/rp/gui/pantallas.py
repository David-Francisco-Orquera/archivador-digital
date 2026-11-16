"""Pantallas: Procesar hojas, Personas, Compartir (USB), Supervisión y Configuración."""
from __future__ import annotations

import json
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout,
                               QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
                               QPlainTextEdit, QProgressBar, QScrollArea, QTabWidget, QVBoxLayout, QWidget)

from .. import compartir, excel, procesar
from ..base import CAMPOS, Base
from ..excel import describir_detalle
from .comun import abrir, ayuda, boton, dato_fila, fecha_corta, imagen, llenar, tabla, titulo


def exportar_excel_dialogo(padre, base: Base):
    """El Excel final: personas sin repetidos + filas + avance + historial."""
    from datetime import date
    ruta, _ = QFileDialog.getSaveFileName(padre, "Guardar la base en Excel",
                                          f"Base_de_personas_{date.today():%Y-%m-%d}.xlsx", "Excel (*.xlsx)")
    if not ruta:
        return
    try:
        excel.exportar_excel(base, Path(ruta))
    except PermissionError:
        QMessageBox.warning(padre, "No se pudo guardar", "Cierre el Excel si lo tiene abierto y vuelva a intentar.")
        return
    abrir(Path(ruta))


def boton_excel(padre, base: Base):
    b = boton("📊 Exportar base a Excel (archivo final)…", principal=True)
    b.clicked.connect(lambda: exportar_excel_dialogo(padre, base))
    return b


# =================================================================== 1. Procesar
class _Trabajo(QObject):
    avance = Signal(str, int, int, int)  # archivo, página, total páginas, índice de archivo
    archivo_listo = Signal(int, dict)
    fin = Signal()

    def __init__(self, carpeta: Path, usuario: str, pdfs: list[Path]):
        super().__init__()
        self.carpeta, self.usuario, self.pdfs = carpeta, usuario, pdfs
        self._cancelar = False

    def cancelar(self):
        self._cancelar = True

    def correr(self):
        from .. import digitos
        from ..rutas import localizar_tesseract
        base = Base(self.carpeta)  # conexión propia: SQLite no se comparte entre hilos
        red, tess = digitos.cargar_red(), localizar_tesseract()
        try:
            for i, pdf in enumerate(self.pdfs):
                if self._cancelar:
                    break
                r = procesar.procesar_archivo(base, pdf, lambda a, n, t, i=i: self.avance.emit(a, n, t, i),
                                          lambda: self._cancelar, red=red, tesseract=tess or "")
                self.archivo_listo.emit(i, r)
        finally:
            base.cerrar()
            self.fin.emit()


class PantallaProcesar(QWidget):
    cambio = Signal()

    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        self.pdfs: list[Path] = []
        self.hilo = None
        self.trabajo = None
        self.setAcceptDrops(True)
        v = QVBoxLayout(self)
        v.addWidget(titulo("Procesar hojas escaneadas o Excel"))
        v.addWidget(ayuda("Agregue los PDF de las hojas «Registro de asistencia». El programa endereza cada página, "
                          "recorta cada renglón, lee el encabezado impreso (parroquia, fecha, tema) y marca las casillas. "
                          "Los PDF originales no se modifican. Si un PDF ya se cargó antes (aunque tenga otro nombre o "
                          "lo haya cargado otra persona), se avisa y no se duplica.\n"
                          "También acepta Excel (.xlsx) o CSV con datos ya digitados: reconoce solas las columnas "
                          "(cédula, nombres, celular, barrio, parroquia...). Los renglones completos entran como revisados "
                          "y se juntan por cédula; los que tienen algo raro quedan pendientes para revisar."))
        zona = QLabel("Arrastre aquí PDF, Excel o carpetas")
        zona.setObjectName("zona")
        zona.setAlignment(Qt.AlignCenter)
        zona.setMinimumHeight(70)
        v.addWidget(zona)
        b = QHBoxLayout()
        b_pdf, b_carpeta, b_vaciar = boton("Agregar PDF o Excel…"), boton("Agregar carpeta…"), boton("Vaciar lista")
        b_pdf.clicked.connect(self._elegir_pdfs)
        b_carpeta.clicked.connect(self._elegir_carpeta)
        b_vaciar.clicked.connect(self._vaciar)
        for x in (b_pdf, b_carpeta, b_vaciar):
            b.addWidget(x)
        b.addStretch()
        v.addLayout(b)
        self.lista = tabla(["Archivo", "Estado"], estirar=1)
        v.addWidget(self.lista, 1)
        self.barra = QProgressBar()
        self.lbl = QLabel("")
        v.addWidget(self.barra)
        v.addWidget(self.lbl)
        abajo = QHBoxLayout()
        self.b_ir = boton("Procesar", principal=True)
        self.b_cancelar = boton("Cancelar")
        self.b_cancelar.setEnabled(False)
        self.b_ir.clicked.connect(self.procesar)
        self.b_cancelar.clicked.connect(lambda: self.trabajo and self.trabajo.cancelar())
        abajo.addWidget(self.b_ir)
        abajo.addWidget(self.b_cancelar)
        abajo.addStretch()
        v.addLayout(abajo)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.agregar([Path(u.toLocalFile()) for u in e.mimeData().urls()])

    def _elegir_pdfs(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Elegir archivos", "", "PDF o Excel (*.pdf *.xlsx *.xlsm *.csv)")
        self.agregar([Path(r) for r in rutas])

    def _elegir_carpeta(self):
        c = QFileDialog.getExistingDirectory(self, "Elegir carpeta con PDF")
        if c:
            self.agregar([Path(c)])

    def _vaciar(self):
        self.pdfs = []
        self._pintar({})

    def agregar(self, rutas: list[Path]):
        for p in procesar.listar_pdfs(rutas):
            if p not in self.pdfs:
                self.pdfs.append(p)
        self._pintar({})

    def _pintar(self, estados: dict):
        llenar(self.lista, [[p.name, estados.get(i, "en espera")] for i, p in enumerate(self.pdfs)])

    def procesar(self):
        if not self.pdfs or self.hilo:
            return
        self.estados = {}
        self.b_ir.setEnabled(False)
        self.b_cancelar.setEnabled(True)
        self.hilo = QThread()
        self.trabajo = _Trabajo(self.base.carpeta, self.base.usuario, list(self.pdfs))
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.correr)
        self.trabajo.avance.connect(self._avance)
        self.trabajo.archivo_listo.connect(self._listo)
        self.trabajo.fin.connect(self._fin)
        self.hilo.start()

    def _avance(self, archivo, n, total, i):
        self.barra.setMaximum(total)
        self.barra.setValue(n)
        self.lbl.setText(f"Archivo {i + 1} de {len(self.pdfs)}: {archivo}, página {n} de {total}")

    def _listo(self, i, r):
        e = r.get("estado")
        if e == "nuevo" and "revisadas" in r:
            t = f"✔ Excel: {r['revisadas']} personas completas, {r['pendientes']} para revisar"
            cols = "; ".join(f"{h}: " + ", ".join(c) for h, c in r["columnas"].items())
            if cols:
                t += f"  (columnas: {cols})"
        elif e == "nuevo":
            t = f"✔ {r['hojas']} hojas, {r['filas']} personas para revisar"
            if r.get("sin_tabla"):
                t += f" ({r['sin_tabla']} páginas no parecen formulario)"
        elif e == "repetido":
            t = f"ya estaba cargado ({('«' + r['antes'] + '», ') if r.get('antes') else ''}por {r['por']} el {r['en']})"
        elif e == "error":
            t = "✖ error: " + r.get("error", "")
        else:
            t = e
        self.estados[i] = t
        self._pintar(self.estados)

    def _fin(self):
        self.hilo.quit()
        self.hilo.wait()
        self.hilo = self.trabajo = None
        self.b_ir.setEnabled(True)
        self.b_cancelar.setEnabled(False)
        self.lbl.setText("Terminado. Pase a «2. Revisar».")
        self.base.con.commit()
        self.cambio.emit()

    def ocupado(self) -> bool:
        return self.hilo is not None


# =================================================================== 3. Personas
class PantallaPersonas(QWidget):
    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        v = QVBoxLayout(self)
        v.addWidget(titulo("Personas (base de datos)"))
        v.addWidget(ayuda("Una fila por persona: se juntan todas las hojas donde aparece con la misma cédula. "
                          "Se muestra el celular más reciente. En amarillo, lo que conviene revisar. "
                          "Doble clic para ver las hojas donde aparece."))
        b = QHBoxLayout()
        self.buscar = QLineEdit()
        self.buscar.setPlaceholderText("Buscar por nombre, cédula, celular, barrio o parroquia…")
        self.buscar.textChanged.connect(self.actualizar)
        self.solo_obs = QCheckBox("Solo con observaciones")
        self.solo_obs.toggled.connect(self.actualizar)
        b_excel = boton("📊 Exportar base a Excel (archivo final)…", principal=True)
        b_excel.clicked.connect(self.exportar)
        b.addWidget(self.buscar, 1)
        b.addWidget(self.solo_obs)
        b.addWidget(b_excel)
        v.addLayout(b)
        self.lbl = QLabel("")
        v.addWidget(self.lbl)
        self.t = tabla(["Cédula", "Nombres y apellidos", "Celular", "Barrio", "Parroquia", "Veces", "Revisado por",
                        "Observación"], estirar=7)
        self.t.doubleClicked.connect(self._ver)
        v.addWidget(self.t, 1)
        self.personas: list[dict] = []

    def actualizar(self):
        self.personas = self.base.personas()
        q = self.buscar.text().strip().lower()
        filas, datos, colores = [], [], []
        for p in self.personas:
            obs = []
            if not p["cedula"]:
                obs.append("sin cédula")
            elif not p["cedula_valida"]:
                obs.append("cédula no pasa el verificador")
            if p["otros_nombres"]:
                obs.append("también escrito: " + "; ".join(p["otros_nombres"]))
            if p["otros_celulares"]:
                obs.append("otros celulares: " + ", ".join(p["otros_celulares"]))
            texto = " ".join([p["cedula"], p["nombres"], p["celular"], p["barrio"], p["parroquia"]]).lower()
            if q and q not in texto:
                continue
            if self.solo_obs.isChecked() and not obs:
                continue
            filas.append([p["cedula"], p["nombres"], p["celular"], p["barrio"], p["parroquia"], p["veces"],
                          ", ".join(p["revisado_por"]), "; ".join(obs)])
            datos.append(p)
            colores.append("#FFF2CC" if any(o.startswith(("sin", "cédula", "también")) for o in obs) else None)
        llenar(self.t, filas, datos, colores)
        self.t.setSortingEnabled(True)
        self.lbl.setText(f"{len(filas)} de {len(self.personas)} personas")

    def _ver(self):
        p = dato_fila(self.t)
        if not p:
            return
        dlg = QDialog(self)
        dlg.setWindowTitle(p["nombres"] or "Persona")
        lv = QVBoxLayout(dlg)
        cont = QWidget()
        cv = QVBoxLayout(cont)
        for fid in p["filas"]:
            f = self.base.fila(fid)
            h = self.base.hoja(f["hoja"])
            d = self.base.documento(h["documento"])
            cv.addWidget(QLabel(f"<b>{d['nombre'] if d else ''}</b>, hoja {h['pagina']} · {h['fecha'] or 's/f'} · "
                                f"{h['tema'] or ''} · escrito: {f['cedula']} / {f['nombres']} / {f['celular']} "
                                f"· revisó {f['revisado_por']}"))
            img = QLabel()
            pm = imagen(self.base.ruta_recorte(fid), 1100)
            if pm:
                img.setPixmap(pm)
            cv.addWidget(img)
        cv.addStretch()
        sc = QScrollArea()
        sc.setWidget(cont)
        sc.setWidgetResizable(True)
        lv.addWidget(sc)
        dlg.resize(1200, 600)
        dlg.exec()

    def exportar(self):
        exportar_excel_dialogo(self, self.base)


# =================================================================== 4. Compartir
class PantallaCompartir(QWidget):
    cambio = Signal()

    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        v = QVBoxLayout(self)
        v.addWidget(titulo("Compartir"))
        g0 = QGroupBox("Excel final (para entregar o trabajar en Excel)")
        l0 = QHBoxLayout(g0)
        l0.addWidget(boton_excel(self, base))
        l0.addWidget(ayuda("Una fila por persona, sin repetidos, más las hojas de filas, avance e historial."), 1)
        v.addWidget(g0)
        v.addWidget(ayuda(
            "El paquete .rpaq NO es para abrir en Excel: sirve para pasar el trabajo entre copias del programa.\n"
            "Así trabajan varias personas a la vez:\n"
            "• Cada persona presiona «Exportar» y lleva el archivo .rpaq en la USB a quien supervisa.\n"
            "• Quien supervisa presiona «Importar»: todo se junta por cédula sin duplicar, y lo que dos personas "
            "escribieron distinto en la misma fila aparece en «Supervisión → Conflictos».\n"
            "• Luego quien supervisa exporta la base completa y las demás la importan: así todas ven lo ya revisado "
            "y lo que se aprendió (barrios, parroquias, personas).\n"
            "Importar el mismo paquete dos veces no duplica nada. Antes de cada importación se hace un respaldo."))
        g1 = QGroupBox("Enviar mi trabajo a otra copia del programa (por USB)")
        l1 = QHBoxLayout(g1)
        self.chk_img = QCheckBox("Incluir imágenes de las filas (recomendado)")
        self.chk_img.setChecked(True)
        b_exp = boton("Exportar paquete .rpaq (solo para el programa)…")
        b_exp.clicked.connect(self.exportar)
        l1.addWidget(b_exp)
        l1.addWidget(self.chk_img)
        l1.addStretch()
        v.addWidget(g1)
        g2 = QGroupBox("Recibir trabajo de otra copia del programa (.rpaq)")
        l2 = QHBoxLayout(g2)
        b_imp = boton("Importar paquete(s)…", principal=True)
        b_imp.clicked.connect(self.importar)
        l2.addWidget(b_imp)
        l2.addStretch()
        v.addWidget(g2)
        self.salida = QPlainTextEdit()
        self.salida.setReadOnly(True)
        v.addWidget(self.salida, 1)

    def exportar(self):
        carpeta = QFileDialog.getExistingDirectory(self, "¿Dónde guardo el paquete? (por ejemplo, la USB)")
        if not carpeta:
            return
        self.setCursor(Qt.WaitCursor)
        try:
            ruta = compartir.exportar(self.base, Path(carpeta), self.chk_img.isChecked())
        finally:
            self.unsetCursor()
        mb = ruta.stat().st_size / 1e6
        self.salida.appendPlainText(f"✔ Exportado: {ruta}  ({mb:.1f} MB)\n")
        self.cambio.emit()

    def importar(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Elegir paquetes", "", "Paquete del Registro (*.rpaq)")
        for r in rutas:
            self.setCursor(Qt.WaitCursor)
            try:
                res = compartir.importar(self.base, Path(r))
            except Exception as e:  # noqa: BLE001
                res = {"error": f"No se pudo leer el paquete: {e}"}
            finally:
                self.unsetCursor()
            self.salida.appendPlainText(texto_importacion(Path(r).name, res))
        if rutas:
            self.cambio.emit()


def texto_importacion(nombre: str, r: dict) -> str:
    if "error" in r:
        return f"✖ {nombre}: {r['error']}\n"
    t = [f"✔ {nombre} (de {r['de']}):",
         f"   PDF nuevos: {r['documentos_nuevos']} · hojas nuevas: {r['hojas_nuevas']} · filas nuevas: {r['filas_nuevas']}",
         f"   revisiones recibidas: {r['revisiones_recibidas']}" +
         (" (" + ", ".join(f"{u}: {n}" for u, n in r["por_usuario"].items()) + ")" if r["por_usuario"] else ""),
         f"   barrios/parroquias aprendidos: {r['barrios']} · movimientos del historial: {r['historial']}"]
    if r["conflictos"]:
        t.append(f"   ⚠ {r['conflictos']} conflicto(s): véalos en «Supervisión → Conflictos».")
    return "\n".join(t) + "\n"


# =================================================================== 5. Supervisión
class PantallaSupervision(QWidget):
    cambio = Signal()

    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        v = QVBoxLayout(self)
        arriba = QHBoxLayout()
        arriba.addWidget(titulo("Supervisión"))
        arriba.addStretch()
        arriba.addWidget(boton_excel(self, base))
        v.addLayout(arriba)
        self.tabs = QTabWidget()
        v.addWidget(self.tabs, 1)

        # Resumen
        w = QWidget()
        lv = QVBoxLayout(w)
        self.numeros = QGridLayout()
        lv.addLayout(self.numeros)
        lv.addWidget(QLabel("<b>Avance por persona</b>"))
        self.t_avance = tabla(["Persona", "Filas revisadas", "Hoy", "Última actividad", "PDF cargados"], estirar=0)
        lv.addWidget(self.t_avance, 1)
        lv.addWidget(QLabel("<b>Documentos</b>"))
        self.t_docs = tabla(["Archivo", "Cargado por", "Cuándo", "Hojas", "Pendientes", "Revisadas", "Vacías"],
                            estirar=0)
        lv.addWidget(self.t_docs, 2)
        self.tabs.addTab(w, "Resumen y avance")

        # Historial
        w = QWidget()
        lv = QVBoxLayout(w)
        f = QHBoxLayout()
        self.h_usuario = QComboBox()
        self.h_texto = QLineEdit()
        self.h_texto.setPlaceholderText("Buscar en el historial (cédula, nombre, acción…)")
        self.h_usuario.currentIndexChanged.connect(self._historial)
        self.h_texto.returnPressed.connect(self._historial)
        f.addWidget(QLabel("Persona:"))
        f.addWidget(self.h_usuario)
        f.addWidget(self.h_texto, 1)
        lv.addLayout(f)
        self.t_hist = tabla(["Cuándo", "Quién", "Qué hizo", "Sobre", "Detalle (antes → después)"], estirar=4)
        lv.addWidget(self.t_hist, 1)
        self.tabs.addTab(w, "Historial (quién cambió qué)")

        # Conflictos
        w = QWidget()
        lv = QVBoxLayout(w)
        lv.addWidget(ayuda("Dos personas revisaron la misma fila y escribieron cosas distintas. Mire la imagen y "
                           "elija cuál queda (o corrija). Su decisión viaja a las demás copias al compartir."))
        self.t_conf = tabla(["Fila", "Versión de esta copia", "Versión recibida", "Detectado"], estirar=2)
        self.t_conf.currentCellChanged.connect(lambda *_: self._ver_conflicto())
        lv.addWidget(self.t_conf, 1)
        self.img_conf = QLabel()
        self.img_conf.setObjectName("recorte")
        lv.addWidget(self.img_conf)
        b = QHBoxLayout()
        self.b_local, self.b_otro, self.b_editar = boton("Queda la de esta copia"), boton("Queda la recibida"), \
            boton("Corregir a mano…")
        self.b_local.clicked.connect(lambda: self._resolver("local"))
        self.b_otro.clicked.connect(lambda: self._resolver("otro"))
        self.b_editar.clicked.connect(lambda: self._resolver("editar"))
        for x in (self.b_local, self.b_otro, self.b_editar):
            b.addWidget(x)
        b.addStretch()
        lv.addLayout(b)
        self.tabs.addTab(w, "Conflictos")

        # Posibles repetidos
        w = QWidget()
        lv = QVBoxLayout(w)
        lv.addWidget(ayuda("Personas que podrían ser la misma (mismo celular, cédulas que difieren en un dígito, "
                           "o sin cédula con nombre parecido). Decida una vez y no vuelve a aparecer."))
        self.t_rep = tabla(["Motivo", "Persona A", "Persona B"], estirar=2)
        lv.addWidget(self.t_rep, 1)
        b = QHBoxLayout()
        b_m, b_d = boton("Son la misma persona", principal=True), boton("Son personas distintas")
        b_m.clicked.connect(lambda: self._decidir("misma"))
        b_d.clicked.connect(lambda: self._decidir("distinta"))
        b.addWidget(b_m)
        b.addWidget(b_d)
        b.addStretch()
        lv.addLayout(b)
        self.tabs.addTab(w, "Posibles repetidos")

        # Importaciones
        w = QWidget()
        lv = QVBoxLayout(w)
        self.t_imp = tabla(["Importado", "Por", "Paquete de", "Exportado", "Qué trajo"], estirar=4)
        lv.addWidget(self.t_imp, 1)
        self.tabs.addTab(w, "Paquetes recibidos")

    def actualizar(self):
        r = self.base.resumen()
        while self.numeros.count():
            it = self.numeros.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        datos = [("Personas", len(self.base.personas())), ("Filas revisadas", r["revisadas"]),
                 ("Pendientes", r["pendientes"]), ("Hojas", r["hojas"]), ("PDF", r["documentos"]),
                 ("Conflictos", r["conflictos"])]
        for i, (t, n) in enumerate(datos):
            num = QLabel(str(n))
            num.setObjectName("numero")
            num.setAlignment(Qt.AlignCenter)
            self.numeros.addWidget(num, 0, i)
            lb = QLabel(t)
            lb.setAlignment(Qt.AlignCenter)
            self.numeros.addWidget(lb, 1, i)
        llenar(self.t_avance, [[a["usuario"], a["revisadas"], a["hoy"], a["ultima"], a["documentos"]]
                               for a in self.base.avance_por_usuario()])
        docs = self.base.con.execute(
            "SELECT d.nombre, d.cargado_por, d.cargado_en, COUNT(DISTINCT h.id) hojas, "
            "SUM(f.estado='pendiente') p, SUM(f.estado='revisada') r, SUM(f.estado='vacia') v "
            "FROM documentos d LEFT JOIN hojas h ON h.documento=d.hash LEFT JOIN filas f ON f.hoja=h.id "
            "GROUP BY d.hash ORDER BY d.cargado_en DESC").fetchall()
        llenar(self.t_docs, [[d["nombre"], d["cargado_por"], fecha_corta(d["cargado_en"]), d["hojas"], d["p"] or 0,
                              d["r"] or 0, d["v"] or 0] for d in docs],
               colores=[None if not d["p"] else "#FFF2CC" for d in docs])
        usuarios = [""] + [x[0] for x in self.base.con.execute("SELECT DISTINCT usuario FROM historial ORDER BY 1")]
        actual = self.h_usuario.currentText()
        self.h_usuario.blockSignals(True)
        self.h_usuario.clear()
        self.h_usuario.addItems(usuarios)
        self.h_usuario.setCurrentText(actual)
        self.h_usuario.blockSignals(False)
        self._historial()
        self._conflictos()
        self._repetidos()
        imps = self.base.importaciones()
        llenar(self.t_imp, [[fecha_corta(i["importado_en"]), i["importado_por"], i["de_usuario"],
                             fecha_corta(i["exportado_en"]), _resumen_corto(i["resumen"])] for i in imps])
        self.tabs.setTabText(2, f"Conflictos ({r['conflictos']})")

    def _historial(self):
        hs = self.base.historial(self.h_texto.text().strip(), self.h_usuario.currentText())
        llenar(self.t_hist, [[fecha_corta(h["cuando"]), h["usuario"], h["accion"], h["clave"],
                              describir_detalle(h["detalle"])] for h in hs])

    def _conflictos(self):
        cs = self.base.conflictos_abiertos()
        filas = []
        for c in cs:
            f = self.base.fila(c["fila"])
            o = json.loads(c["otro"])
            filas.append([c["fila"], _resumen_fila(dict(f)), _resumen_fila(o), fecha_corta(c["detectado_en"])])
        llenar(self.t_conf, filas, [c["id"] for c in cs])
        self._ver_conflicto()

    def _ver_conflicto(self):
        cid = dato_fila(self.t_conf)
        hay = cid is not None
        for b in (self.b_local, self.b_otro, self.b_editar):
            b.setEnabled(hay)
        if not hay:
            self.img_conf.clear()
            return
        fila = self.t_conf.item(self.t_conf.currentRow(), 0).text()
        pm = imagen(self.base.ruta_recorte(fila), 1100)
        if pm:
            self.img_conf.setPixmap(pm)

    def _resolver(self, cual: str):
        cid = dato_fila(self.t_conf)
        if not cid:
            return
        c = self.base.con.execute("SELECT * FROM conflictos WHERE id=?", (cid,)).fetchone()
        local = dict(self.base.fila(c["fila"]))
        otro = json.loads(c["otro"])
        valores = {k: (local if cual == "local" else otro).get(k) or "" for k in CAMPOS}
        if cual == "editar":
            valores = _editar_valores(self, valores)
            if valores is None:
                return
        self.base.resolver_conflicto(cid, valores)
        self.cambio.emit()
        self.actualizar()

    def _repetidos(self):
        self.pares = self.base.posibles_repetidos()
        llenar(self.t_rep, [[p["motivo"], _resumen_persona(p["a"]), _resumen_persona(p["b"])] for p in self.pares],
               [p["id"] for p in self.pares])
        self.tabs.setTabText(3, f"Posibles repetidos ({len(self.pares)})")

    def _decidir(self, decision: str):
        pid = dato_fila(self.t_rep)
        p = next((x for x in self.pares if x["id"] == pid), None)
        if not p:
            return
        self.base.decidir_repetido(p["a"]["clave"], p["b"]["clave"], decision)
        self.cambio.emit()
        self.actualizar()


def _resumen_fila(f: dict) -> str:
    partes = [f.get("cedula") or "s/c", f.get("nombres") or "", f.get("celular") or "", f.get("barrio") or "",
              f.get("parroquia") or ""]
    return " · ".join(p for p in partes if p) + f"   (por {f.get('revisado_por') or '?'}, {fecha_corta(f.get('revisado_en'))})"


def _resumen_persona(p: dict) -> str:
    return f"{p['cedula'] or 'sin cédula'} · {p['nombres']} · {p['celular'] or 'sin celular'} · {p['barrio']} ({p['veces']} vez/veces)"


def _resumen_corto(resumen: str) -> str:
    try:
        r = json.loads(resumen or "{}")
    except ValueError:
        return ""
    return (f"{r.get('filas_nuevas', 0)} filas nuevas, {r.get('revisiones_recibidas', 0)} revisiones, "
            f"{r.get('conflictos', 0)} conflictos")


def _editar_valores(padre, valores: dict) -> dict | None:
    dlg = QDialog(padre)
    dlg.setWindowTitle("Corregir fila")
    form = QFormLayout(dlg)
    edits = {}
    for k in CAMPOS:
        e = QLineEdit(valores.get(k, ""))
        edits[k] = e
        form.addRow(k.capitalize() + ":", e)
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    form.addRow(bb)
    if not dlg.exec():
        return None
    return {k: e.text().strip() for k, e in edits.items()}


# =================================================================== 6. Configuración
class PantallaConfig(QWidget):
    cambio = Signal()

    def __init__(self, base: Base):
        super().__init__()
        self.base = base
        v = QVBoxLayout(self)
        v.addWidget(titulo("Configuración"))
        form = QFormLayout()
        self.nombre = QLineEdit(base.usuario)
        b_nombre = boton("Guardar nombre")
        b_nombre.clicked.connect(self._guardar_nombre)
        fila = QHBoxLayout()
        fila.addWidget(self.nombre, 1)
        fila.addWidget(b_nombre)
        form.addRow("¿Quién usa esta copia?", fila)
        form.addRow("Código de esta copia:", QLabel(base.puesto))
        form.addRow("Carpeta de datos:", QLabel(str(base.carpeta)))
        v.addLayout(form)
        v.addWidget(ayuda("El nombre aparece en el historial de cada cambio y en los paquetes que se comparten. "
                          "Cada persona debe tener su propia copia del programa (su propia carpeta)."))
        b = QHBoxLayout()
        b_resp, b_abrir = boton("Hacer un respaldo ahora"), boton("Abrir carpeta de datos")
        b_resp.clicked.connect(self._respaldo)
        b_abrir.clicked.connect(lambda: abrir(base.carpeta))
        b.addWidget(b_resp)
        b.addWidget(b_abrir)
        b.addStretch()
        v.addLayout(b)
        g = QGroupBox("Barrios y su parroquia")
        gl = QVBoxLayout(g)
        gl.addWidget(ayuda("La lista de barrios viene del mapa de Avalúos y Catastros. La parroquia de cada barrio se "
                           "aprende sola de los encabezados de las hojas y de lo que se revisa. Doble clic para corregir."))
        self.t_barrios = tabla(["Barrio", "Parroquia", "Cómo se supo", "Por"], estirar=0)
        self.t_barrios.doubleClicked.connect(self._editar_barrio)
        gl.addWidget(self.t_barrios, 1)
        v.addWidget(g, 1)

    def actualizar(self):
        bs = self.base.barrios()
        origen = {"lista": "", "aprendido": "aprendido de las hojas", "manual": "corregido a mano"}
        llenar(self.t_barrios, [[b["nombre"], b["parroquia"], origen.get(b["origen"], b["origen"]), b["editado_por"]]
                                for b in bs], [b["nombre"] for b in bs])
        self.t_barrios.setSortingEnabled(True)

    def _guardar_nombre(self):
        n = self.nombre.text().strip()
        if not n:
            return
        antes = self.base.usuario
        self.base.poner_meta("usuario", n)
        self.base.anotar("copia", self.base.puesto, "cambió el nombre", {"nombre": [antes, n]})
        self.base.con.commit()
        self.cambio.emit()
        QMessageBox.information(self, "Listo", f"Esta copia ahora es de: {n}")

    def _respaldo(self):
        r = self.base.respaldo("manual")
        QMessageBox.information(self, "Respaldo", f"Respaldo guardado en:\n{r}")

    def _editar_barrio(self):
        from ..textos import PARROQUIAS
        nombre = dato_fila(self.t_barrios)
        if not nombre:
            return
        dlg = QDialog(self)
        dlg.setWindowTitle(nombre)
        f = QFormLayout(dlg)
        c = QComboBox()
        c.addItems([""] + PARROQUIAS)
        c.setCurrentText(self.base.parroquia_de_barrio(nombre))
        f.addRow(f"Parroquia de {nombre}:", c)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        f.addRow(bb)
        if dlg.exec():
            self.base.fijar_barrio(nombre, c.currentText(), "manual")
            self.actualizar()
            self.cambio.emit()
