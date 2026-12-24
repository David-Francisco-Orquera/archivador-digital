"""Pantalla de Matriz PP: a la izquierda la vista clara (obras, resumen, SERCOP, errores) y a la derecha la
matriz de la parroquia tal como se ve en el Excel (sus colores, celdas combinadas y anchos).
Todo lo pesado va en segundo plano y el cierre es completo (VentanaBase)."""
from __future__ import annotations

import datetime as dt
import json
import re
import threading
import tempfile
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QComboBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout,
                               QInputDialog, QLabel, QLineEdit, QListWidget, QPushButton, QScrollArea, QSplitter,
                               QTableWidget, QTableWidgetItem, QTabWidget, QTextEdit, QVBoxLayout, QWidget)

from piezas import cierre, credenciales, rutas, tema_qt
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, buscar_sercop, convenios_web, excel3, ficticio, fuentes, novedades, nucleo, pagos_smartgob, pantalla, quipux_web, sercop, sin_rastro, servidor, smartgob, vista_excel  # noqa: F401

rutas.NOMBRE = NOMBRE
FILTRO_XLSX = "Excel (*.xlsx *.xlsm)"
VER = ["Todo", "Verde (con proceso SERCOP)", "Amarillo (revisar)", "Naranja (sugerido)", "Sin contrato ni convenio"]
COLS = [("Parroquia", "parroquia", 95), ("Barrio/Comunidad", "barrio", 150), ("Obra priorizada", "obra", 280),
        ("Año", "anio", 45), ("Valor", "valor", 85), ("Estado", "estado", 150), ("Contrato", "contrato", 115),
        ("Proceso SERCOP", "proceso", 190), ("Monto SERCOP", "sercop_monto", 95), ("Revisar", "revisar", 260)]


def _ajustes_ruta() -> Path:
    return rutas.carpeta_datos() / "ajustes.json"


def leer_ajustes() -> dict:
    try:
        return json.loads(_ajustes_ruta().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar_ajustes(d: dict) -> None:
    try:
        _ajustes_ruta().write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass


def carpeta_sercop() -> Path:
    return rutas.carpeta_datos() / "sercop"


def _dinero(v) -> str:
    if v in (None, ""):
        return ""
    return f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def letra_para(fondo: str | None) -> str:
    """Negro sobre colores claros y blanco sobre oscuros (la luminosidad del fondo decide), así se lee
    igual con el tema claro u oscuro de Windows."""
    f = (fondo or "FFFFFF").lstrip("#")
    r, g, b = (int(f[i:i + 2], 16) for i in (0, 2, 4))
    return "000000" if 0.299 * r + 0.587 * g + 0.114 * b >= 140 else "FFFFFF"


# La hoja de Excel de la derecha es "papel": fondo blanco y letra negra en los dos temas (como en el navegador).
ESTILO_TABLA = ("QTableWidget, QListWidget, QTextEdit { background: #FFFFFF; color: #000000; "
                "gridline-color: #D0D0D0; selection-background-color: #2F75B5; selection-color: #FFFFFF; }"
                "QTableWidget QTableCornerButton::section { background: #E7E6E6; }"
                "QHeaderView::section { background: #E7E6E6; color: #000000; border: 1px solid #C8C8C8; "
                "padding: 2px; }")


def _celda(texto, fondo: str | None = None, derecha: bool = False, letra: str | None = None,
           papel: bool = False) -> QTableWidgetItem:
    """Celda de tabla. Sin color propio toma los colores del tema (claro u oscuro); con color (o en la hoja de
    Excel, que es «papel» blanco) la letra se elige para que contraste con su fondo."""
    it = QTableWidgetItem("" if texto is None else str(texto))
    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
    if derecha:
        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    if not fondo and not papel:
        return it
    fondo = (fondo or "FFFFFF").lstrip("#")
    it.setBackground(QColor("#" + fondo))
    # la letra que trae el Excel se respeta si se lee bien sobre su fondo; si no, se elige una que contraste
    base = letra_para(fondo)
    if letra and letra_para(letra) != base:
        it.setForeground(QBrush(QColor("#" + letra)))
    else:
        it.setForeground(QBrush(QColor("#" + base)))
    return it


class _Puente(QObject):
    """Lleva el proyecto recargado desde el hilo del tablero a la ventana (Qt solo se toca en su hilo)."""
    recargado = Signal(object)
    tema = Signal(str)                  # el tablero cambió el tema: la ventana lo sigue


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, ancho=1180, alto=900)
        self.proy: nucleo.Proyecto | None = None
        self.hojas_cache: dict[str, vista_excel.Hoja] = {}
        self.visibles: list[dict] = []
        self.aj = leer_ajustes()
        self.tema = tema_qt.aplicar(QApplication.instance(), tema_qt.inicial(self.aj.get("tema")))
        pantalla.poner_tema(self.tema)
        self.servidor = servidor.Servidor()
        self.servidor.estado.al_exportar = self._exportar_desde_tablero
        self.servidor.estado.al_reparar = self._reparar_desde_tablero
        self.servidor.estado.preferencias = {"tema": self.tema, "ayudas": list(self.aj.get("ayudas_cerradas") or [])}
        self.servidor.estado.al_cambiar_preferencias = self._preferencias_desde_tablero
        self.servidor.estado.archivos_pagos = self._archivos_smartgob
        self.puente = _Puente()
        self.puente.recargado.connect(self._al_recargar)
        self.puente.tema.connect(lambda t: self.poner_tema(t, desde_tablero=True))
        self._firma_fuentes = None      # fechas de los archivos leídos: si cambian, se vuelven a leer solos
        cierre.al_cerrar(self.servidor.apagar)
        self._tablero_abierto = False
        self._abrir_al_cargar = False
        self.alto_sercop = threading.Event()
        try:
            credenciales.olvidar(smartgob.SITIO)          # David 22/12: nunca guardar su clave (se borra la de antes)
        except Exception:  # noqa: BLE001
            pass
        # las rutas elegidas (no se muestran: las tarjetas dicen el estado en palabras)
        self.campos = {k: QLineEdit(self._texto_ruta(k)) for k in ("parroquias", "contratos", "fi", "sercop", "smartgob")}

        # ============ página guiada (se lee de arriba hacia abajo) ============
        pagina = QWidget()
        pagina.setObjectName("pagina")
        self.pagina = pagina
        lp = QVBoxLayout(pagina)
        lp.setContentsMargins(28, 22, 28, 22)
        lp.setSpacing(12)
        cabeza = QHBoxLayout()
        cabeza.addWidget(pantalla.etiqueta("Matriz del Presupuesto Participativo", "titulo"), 1)
        self.b_tema = QPushButton()
        self.b_tema.setObjectName("tema")
        self.b_tema.setCursor(Qt.PointingHandCursor)
        self.b_tema.setToolTip("Cambia entre tema claro y oscuro (la ventana y el tablero del navegador)")
        self.b_tema.clicked.connect(lambda: self.poner_tema(tema_qt.otro(self.tema)))
        cabeza.addWidget(self.b_tema, 0, Qt.AlignTop)
        lp.addLayout(cabeza)
        lp.addWidget(pantalla.etiqueta(
            "Compare su matriz de obras con SERCOP, SmartGob, los convenios y Quipux: si cada obra existe, cuánto se "
            "comprometió, cuánto se pagó y qué falta. Siga los 4 pasos.", "subtitulo"))
        # siempre a la vista: qué paso sigue (David 22/12)
        self.lb_siguiente = pantalla.etiqueta("", "siguiente")
        self.lb_siguiente.setWordWrap(True)
        lp.addWidget(self.lb_siguiente)

        # ---- Paso 1
        lp.addWidget(pantalla.etiqueta("Paso 1 · Su matriz", "paso"))
        lp.addWidget(pantalla.etiqueta("Solo la matriz de parroquias es obligatoria. Puede arrastrar el Excel encima "
                                       "del recuadro. El programa trabaja con copias: su Excel no se cambia.",
                                       "paso_ayuda"))
        grilla = QGridLayout()
        grilla.setSpacing(12)
        self.tarjetas = {
            "parroquias": pantalla.TarjetaArchivo(
                1, "Matriz de parroquias", "El Excel con las obras priorizadas de cada parroquia, por año "
                "(por ejemplo «PARROQUIAS AVANCE»).", "Elegir Excel..."),
            "contratos": pantalla.TarjetaArchivo(
                2, "Contratos y convenios", "El Excel con los contratos de obra y qué obras de cada parroquia "
                "incluye.", "Elegir Excel...", opcional=True),
            "fi": pantalla.TarjetaArchivo(
                3, "Formatos de inversión (FI)", "Los FI de cada parroquia: se comparan con la matriz y sus obras "
                "se reparten por área y responsable (vialidad, EMAPA…). Puede elegir varios.", "Elegir Excel...", opcional=True),
            "sercop": pantalla.TarjetaArchivo(
                4, "Procesos del portal de Compras Públicas", "La lista de procesos del Municipio en el SERCOP. "
                "El programa la baja sola de internet (la primera vez tarda).", "Bajar del portal...",
                extensiones=(".csv",), opcional=True),
            "smartgob": pantalla.TarjetaArchivo(
                5, "Pagos en SmartGob", "Lo certificado, comprometido y pagado de cada partida. 2025 y 2026 se traen "
                "de SmartGob (usted entra con su usuario; su clave no se guarda). 2023 y 2024 salen de los PDF "
                "auxiliares («Usar archivos...»).", "Actualizar SmartGob",
                extensiones=(".xlsx", ".xls", ".pdf"), opcional=True),
            "convenios": pantalla.TarjetaArchivo(
                6, "Convenios del Municipio", "Los convenios 2023 a 2026 de la página del Municipio (Documentos "
                "legales › Convenios). El programa los busca solo y se queda con los de sus parroquias.",
                "Traer de la página...", extensiones=(".json",), opcional=True),
            "quipux": pantalla.TarjetaArchivo(
                7, "Quipux del Presupuesto Participativo", "Los oficios y memorandos de Quipux sobre el PP, las "
                "priorizaciones y sus cambios: el historial de cada obra. Usted entra con su usuario; el programa "
                "solo lee.", "Traer de Quipux...", extensiones=(".json",), opcional=True),
        }
        grilla2 = QGridLayout()
        grilla2.setSpacing(12)
        for i, k in enumerate(("parroquias", "contratos", "fi")):
            grilla.addWidget(self.tarjetas[k], i // 2, i % 2)
        for i, k in enumerate(("sercop", "smartgob", "convenios", "quipux")):
            grilla2.addWidget(self.tarjetas[k], i // 2, i % 2)
        for k, t in self.tarjetas.items():
            if k in self.campos:
                t.soltados.connect(lambda archivos, k=k: self._soltados(k, archivos))
        for k in ("parroquias", "contratos", "fi"):
            self.tarjetas[k].boton.clicked.connect(lambda _=False, k=k: self.elegir(k))
        self.tarjetas["sercop"].boton.clicked.connect(self.actualizar_sercop)
        self.b_detener = self.tarjetas["sercop"].agregar_boton("Detener")
        self.b_detener.setToolTip("Deja de bajar y guarda lo ya bajado (la próxima vez sigue desde ahí)")
        self.b_detener.clicked.connect(self.detener_sercop)
        self.b_detener.setVisible(False)
        self.b_faltan_sercop = self.tarjetas["sercop"].agregar_boton("Buscar las que faltan")
        self.b_faltan_sercop.setToolTip("Busca en el SERCOP SOLO las obras que no aparecen en ningún lado: por su "
                                        "parroquia, su barrio y sus palabras propias, y solo en el año que elija")
        self.b_faltan_sercop.clicked.connect(lambda: self.faltantes_sercop())
        b_csv = self.tarjetas["sercop"].agregar_boton("Usar un archivo...")
        b_csv.setToolTip("Si ya tiene un procesos_sercop.csv bajado antes")
        b_csv.clicked.connect(lambda: self.elegir("sercop"))
        self.tarjetas["smartgob"].boton.clicked.connect(self.traer_smartgob)
        b_sg = self.tarjetas["smartgob"].agregar_boton("Usar archivos...")
        b_sg.setToolTip("Agrega reportes que ya tiene: Excel de SmartGob o el PDF «Auxiliar presupuestario de gastos "
                        "por compromiso» de años cerrados (2023, 2024). Se suman a los que ya bajó")
        b_sg.clicked.connect(lambda: self.elegir("smartgob"))
        b_fin = self.tarjetas["smartgob"].agregar_boton("Excel de finanzas")
        b_fin.setToolTip("Cédula presupuestaria, compromisos, certificaciones, reformas, disponibilidad, ejecución y "
                         "avance del POA de SmartGob: lo del Presupuesto Participativo y dónde aparece cada obra")
        b_fin.clicked.connect(self.excel_finanzas)
        self.tarjetas["smartgob"].boton.setToolTip("Baja solo lo que falta o lo nuevo de 2025 y 2026, y sigue donde se "
                                                   "quedó si se cortó. Al terminar le dice qué cambió.")
        self.tarjetas["convenios"].boton.clicked.connect(lambda: self.traer_convenios())
        self.tarjetas["quipux"].boton.clicked.connect(lambda: self.traer_quipux())
        self.b_faltan = self.tarjetas["quipux"].agregar_boton("Buscar las que faltan")
        self.b_faltan.setToolTip("Busca en Quipux SOLO las obras que no aparecen en ningún lado, por el nombre de su "
                                 "barrio y en sus años. Lo ya buscado no se repite")
        self.b_faltan.clicked.connect(lambda: self.buscar_faltantes())
        lp.addLayout(grilla)

        # ---- Paso 2
        lp.addWidget(pantalla.etiqueta("Paso 2 · Traer información", "paso"))
        lp.addWidget(pantalla.etiqueta("Cada recuadro trae una fuente. Solo se lee: el programa nunca guarda, envía, "
                                       "aprueba ni borra nada en SmartGob, Quipux ni el SERCOP.", "paso_ayuda"))
        lp.addLayout(grilla2)

        # ---- Paso 3
        lp.addWidget(pantalla.etiqueta("Paso 3 · Revisar", "paso"))
        fila_grande = QHBoxLayout()
        self.b_grande = QPushButton("▶  Ver mi tablero")
        self.b_grande.setObjectName("grande")
        self.b_grande.setCursor(Qt.PointingHandCursor)
        self.b_grande.setToolTip("Lee sus Excel y abre el tablero en su navegador")
        self.b_grande.clicked.connect(self.ver_tablero)
        fila_grande.addWidget(self.b_grande)
        self.lb_grande = pantalla.etiqueta("Se abre en su navegador (Edge, Chrome o el que tenga). "
                                           "No necesita internet.", "paso_ayuda")
        fila_grande.addWidget(self.lb_grande, 1)
        lp.addLayout(fila_grande)

        self.caja_resumen = QFrame()
        self.caja_resumen.setObjectName("resumen")
        lr = QVBoxLayout(self.caja_resumen)
        lr.setContentsMargins(18, 14, 18, 14)
        self.resumen_txt = pantalla.etiqueta("", "resumen_txt")
        lr.addWidget(self.resumen_txt)
        self.caja_resumen.setVisible(False)
        lp.addWidget(self.caja_resumen)

        self.caja_fuentes = QFrame()
        self.caja_fuentes.setObjectName("fuentes")
        lf = QVBoxLayout(self.caja_fuentes)
        lf.setContentsMargins(18, 12, 18, 12)
        self.fuentes_txt = pantalla.etiqueta("", "fuentes_txt")
        lf.addWidget(self.fuentes_txt)
        self.caja_fuentes.setVisible(False)
        lp.addWidget(self.caja_fuentes)

        accesos = QGridLayout()
        accesos.setSpacing(12)
        self.accesos = {
            "tablero": pantalla.acceso("▦", "Tablero", "El avance de cada parroquia, en tarjetas"),
            "comparar": pantalla.acceso("⇆", "Obras junto al Excel", "Cada obra al lado de su fila en la hoja"),
            "pagos": pantalla.acceso("$", "Pagos por obra", "Filtre por parroquia, año y estado; confirme las dudosas"),
            "reparar": pantalla.acceso("✚", "Reparar fórmulas", "Fórmulas y totales de su matriz; arregla en una copia"),
            "novedades": pantalla.acceso("✦", "Novedades", "Lo nuevo de las fuentes: usted elige qué se agrega"),
        }
        self.accesos["tablero"].clicked.connect(lambda: self.abrir_tablero())
        self.accesos["comparar"].clicked.connect(lambda: self.abrir_tablero("/comparar"))
        self.accesos["reparar"].clicked.connect(lambda: self.abrir_tablero("/reparar"))
        self.accesos["pagos"].clicked.connect(lambda: self.abrir_tablero("/obras"))
        self.accesos["novedades"].clicked.connect(self.ver_novedades)
        self.caja_accesos = QWidget()
        self.caja_accesos.setLayout(accesos)
        accesos.setContentsMargins(0, 0, 0, 0)
        for i, b in enumerate(self.accesos.values()):
            accesos.addWidget(b, 0, i)
        self.caja_accesos.setVisible(False)              # aparecen cuando ya se leyeron los Excel
        lp.addWidget(self.caja_accesos)

        # ---- Paso 4
        lp.addWidget(pantalla.etiqueta("Paso 4 · Sacar los Excel", "paso"))
        lp.addWidget(pantalla.etiqueta("Quedan en Documentos\\Matriz PP\\Exportados. Son copias: su Excel 1 no se toca.",
                                       "paso_ayuda"))
        salidas = QGridLayout()
        salidas.setSpacing(12)
        self.b_exportar = pantalla.acceso("⭳", "Mis matrices actualizadas", "Copias de sus matrices con lo encontrado")
        self.b_exportar.clicked.connect(self.exportar)
        self.b_pagos = pantalla.acceso("$", "Excel 3 · obras por pagar", "Copia fiel de su matriz; quita solo lo "
                                       "TODO pagado con unión segura")
        self.b_pagos.setToolTip("Copia fiel de su matriz con totales en fórmula: busca cada obra en SmartGob y quita solo "
                                "las filas TODO pagadas y unidas por el mismo contrato o convenio (o que usted "
                                "confirmó). También arma el detalle de pagos y arrastres")
        self.b_pagos.clicked.connect(self.excel_pagos)
        self.b_conv = pantalla.acceso("▤", "Excel de convenios", "Qué es cada convenio: obra de su matriz o no")
        self.b_conv.clicked.connect(lambda: self.excel_convenios())
        self.b_qx = pantalla.acceso("✉", "Excel de Quipux", "Los Quipux del PP; en rojo los cambios de priorización")
        self.b_qx.clicked.connect(lambda: self.excel_quipux())
        self.b_nada = pantalla.acceso("✓", "Revisar mi matriz", "Cada obra: confirmada, para revisar o no aparece")
        self.b_nada.setToolTip("¿Su matriz tiene sentido? Cada obra contra Quipux, convenios y SmartGob: confirmadas, "
                               "para revisar, las que no aparecen y lo que falta en su matriz")
        self.b_nada.clicked.connect(lambda: self.excel_sin_rastro())
        for i, b in enumerate((self.b_exportar, self.b_pagos, self.b_nada, self.b_conv, self.b_qx)):
            salidas.addWidget(b, i // 3, i % 3)
        lp.addLayout(salidas)

        enlaces = QHBoxLayout()
        b = QPushButton("Abrir la carpeta donde quedan los archivos")
        b.setObjectName("enlace")
        b.setCursor(Qt.PointingHandCursor)
        b.clicked.connect(lambda: self.abrir(rutas.carpeta_trabajo()))
        enlaces.addWidget(b)
        enlaces.addStretch(1)
        self.b_detalle = QPushButton("Ver tablas detalladas (revisión técnica) ▾")
        self.b_detalle.setObjectName("enlace")
        self.b_detalle.setCursor(Qt.PointingHandCursor)
        self.b_detalle.clicked.connect(self.alternar_detalle)
        enlaces.addWidget(self.b_detalle)
        lp.addLayout(enlaces)

        # ============ tablas detalladas (escondidas: para revisión técnica) ============
        self.panel_detalle = QWidget()
        ldet = QVBoxLayout(self.panel_detalle)
        ldet.setContentsMargins(0, 0, 0, 0)
        filtros = QHBoxLayout()
        self.f_parroquia, self.f_anio, self.f_ver = QComboBox(), QComboBox(), QComboBox()
        self.f_ver.addItems(VER)
        self.f_buscar = QLineEdit()
        self.f_buscar.setPlaceholderText("Buscar barrio, obra, contrato o proceso...")
        for etq, w in (("Parroquia:", self.f_parroquia), ("Año:", self.f_anio), ("Ver:", self.f_ver)):
            filtros.addWidget(QLabel(etq))
            filtros.addWidget(w)
        filtros.addWidget(self.f_buscar, 1)
        self.f_parroquia.currentIndexChanged.connect(self.cambio_parroquia)
        self.f_anio.currentIndexChanged.connect(self.llenar_obras)
        self.f_ver.currentIndexChanged.connect(self.llenar_obras)
        self.f_buscar.textChanged.connect(self.llenar_obras)
        ldet.addLayout(filtros)

        self.pestanas = QTabWidget()
        izq_obras = QWidget()
        lo = QVBoxLayout(izq_obras)
        lo.setContentsMargins(0, 0, 0, 0)
        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels([c[0] for c in COLS])
        for j, (_t, _k, ancho) in enumerate(COLS):
            self.tabla.setColumnWidth(j, ancho)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tabla.setWordWrap(False)
        self.tabla.itemSelectionChanged.connect(self.al_elegir_obra)
        self.detalle = QTextEdit()
        self.detalle.setReadOnly(True)
        self.detalle.setMaximumHeight(150)
        self.cuenta = QLabel("")
        lo.addWidget(self.cuenta)
        lo.addWidget(self.tabla, 1)
        lo.addWidget(self.detalle)
        self.pestanas.addTab(izq_obras, "Obras")
        self.t_resumen = self._tabla_simple(["Parroquia", "Obras", "Obra-año con valor", "Verde", "Revisar",
                                             "Sugeridas", "Sin contrato", "Valor leído"])
        self.pestanas.addTab(self.t_resumen, "Resumen")
        self.t_sercop = self._tabla_simple(["Proceso", "Fecha", "Tipo", "Descripción", "Monto", "¿Posible PP?"])
        self.pestanas.addTab(self.t_sercop, "SERCOP no en matriz")
        self.t_fi = self._tabla_simple(["FI", "Fila FI", "Barrio FI", "Obra FI", "Valor FI", "Fila matriz",
                                        "Barrio matriz", "Obra matriz", "Valor matriz", "Revisar"])
        self.pestanas.addTab(self.t_fi, "FI vs matriz")
        self.l_errores = QListWidget()
        self.l_errores.setWordWrap(True)
        self.pestanas.addTab(self.l_errores, "Posibles errores")
        der = QWidget()
        ld = QVBoxLayout(der)
        ld.setContentsMargins(0, 0, 0, 0)
        self.titulo_matriz = QLabel("Matriz: elija una parroquia")
        self.titulo_matriz.setStyleSheet("font-weight: bold;")
        self.matriz = QTableWidget()
        self.matriz.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.matriz.setWordWrap(True)
        ld.addWidget(self.titulo_matriz)
        ld.addWidget(self.matriz, 1)
        self.matriz.setStyleSheet(ESTILO_TABLA)        # solo la hoja de Excel es «papel»
        div = QSplitter(Qt.Horizontal)
        div.addWidget(self.pestanas)
        div.addWidget(der)
        div.setSizes([620, 520])
        div.setMinimumHeight(520)
        ldet.addWidget(div, 1)
        self.panel_detalle.setVisible(False)
        lp.addWidget(self.panel_detalle)
        lp.addStretch(1)

        desliza = QScrollArea()
        desliza.setWidgetResizable(True)
        desliza.setFrameShape(QFrame.NoFrame)
        desliza.setWidget(pagina)
        self.cuerpo.setContentsMargins(0, 0, 0, 0)
        self.cuerpo.addWidget(desliza, 1)
        self.estado.setObjectName("estado_abajo")
        self._pintar_tema()
        self.refrescar_tarjetas()
        if self._ruta("parroquias"):                     # ya los eligió antes: se leen solos al abrir
            QTimer.singleShot(400, self.cargar)
        self._vigia = QTimer(self)                       # si un Excel cambia en la PC, se vuelve a leer solo
        self._vigia.timeout.connect(self._revisar_cambios)
        self._vigia.start(4000)

    # ------------------------------------------------------------------ tema claro / oscuro
    def poner_tema(self, nombre: str, desde_tablero: bool = False):
        nombre = tema_qt.normalizar(nombre) or "claro"
        if nombre != self.tema:
            self.tema = tema_qt.aplicar(QApplication.instance(), nombre)
            pantalla.poner_tema(self.tema)
            self._pintar_tema()
            for t in self.tarjetas.values():
                t.repintar()
            if self.proy is not None:
                self._poner_resumen(self.proy)
                self.llenar_resumen()
                self.llenar_obras()
        self.aj["tema"] = self.tema
        guardar_ajustes(self.aj)
        if not desde_tablero:                            # el tablero del navegador sigue a la ventana
            self.servidor.estado.cambiar_preferencias({"tema": self.tema}, avisar=False)

    def _pintar_tema(self):
        self.pagina.setStyleSheet(pantalla.estilo())
        self.estado.setStyleSheet(f"color: {pantalla.C['texto']};")
        self.b_tema.setText("☀  Tema claro" if self.tema == "oscuro" else "☾  Tema oscuro")

    def _preferencias_desde_tablero(self, prefs: dict):
        """La llama el servidor (otro hilo) cuando en el navegador se cambia el tema o se cierra una ayuda."""
        self.aj["ayudas_cerradas"] = list(prefs.get("ayudas") or [])
        guardar_ajustes(self.aj)
        if prefs.get("tema") and prefs["tema"] != self.tema:
            self.puente.tema.emit(prefs["tema"])

    # ------------------------------------------------------------------ archivos que cambian
    def _rutas_leidas(self) -> list:
        p = self.proy
        if p is None:
            return []
        return [x for x in [p.ruta_parroquias, p.ruta_contratos, p.ruta_sercop, *p.rutas_fi] if x]

    def _revisar_cambios(self):
        if self.proy is None or self.ocupado():
            return
        firma = fuentes.firma(self._rutas_leidas())
        if self._firma_fuentes is None:
            self._firma_fuentes = firma
        elif firma != self._firma_fuentes:
            self._firma_fuentes = firma
            if all(Path(x).exists() for x in self._rutas_leidas()):
                self.estado.setText("Uno de sus Excel cambió: se vuelve a leer solo...")
                self.cargar()

    # ------------------------------------------------------------------ archivos
    def _texto_ruta(self, clave: str) -> str:
        v = self.aj.get(clave)
        if clave == "sercop" and not v:
            defecto = carpeta_sercop() / "procesos_sercop.csv"
            return str(defecto) if defecto.exists() else ""
        if isinstance(v, list):
            return "; ".join(v)
        return v or ""

    def elegir(self, clave: str):
        base = str(rutas.documentos())
        if clave == "fi":
            r, _ = QFileDialog.getOpenFileNames(self, "Elegir formatos de inversión (FI)", base, FILTRO_XLSX)
            if not r:
                return
            self.aj["fi"] = r
        elif clave == "smartgob":
            r, _ = QFileDialog.getOpenFileNames(self, "Agregar reportes: Excel de SmartGob o PDF de años cerrados",
                                                str(smartgob.carpeta()), "Excel o PDF (*.xlsx *.xls *.pdf)")
            if not r:
                return
            # se AGREGAN a los que ya tiene (los bajados de SmartGob y los PDF de 2023, 2024...)
            self.aj["smartgob"] = sorted({str(x) for x in self._ruta("smartgob") if Path(x).exists()} | set(r))
            self.campos[clave].setText(self._texto_ruta(clave))
            guardar_ajustes(self.aj)
            return self.refrescar_tarjetas()
        elif clave == "sercop":
            r, _ = QFileDialog.getOpenFileName(self, "Elegir procesos_sercop.csv", str(carpeta_sercop()),
                                               "CSV (*.csv)")
            if not r:
                return
            self.aj["sercop"] = r
        else:
            r, _ = QFileDialog.getOpenFileName(self, "Elegir Excel", base, FILTRO_XLSX)
            if not r:
                return
            self.aj[clave] = r
        self.campos[clave].setText(self._texto_ruta(clave))
        guardar_ajustes(self.aj)
        self.refrescar_tarjetas()
        if clave == "parroquias" or self.proy is not None:
            self.cargar()                                   # se vuelve a leer con el archivo nuevo

    def _soltados(self, clave: str, archivos: list[str]):
        """Archivos arrastrados encima de una tarjeta."""
        if clave in ("fi", "smartgob"):
            self.aj[clave] = sorted(set((self.aj.get(clave) or []) + archivos))
        else:
            self.aj[clave] = archivos[0]
        self.campos[clave].setText(self._texto_ruta(clave))
        guardar_ajustes(self.aj)
        self.refrescar_tarjetas()
        self.cargar()

    def refrescar_tarjetas(self):
        """Cada tarjeta dice en palabras si ya está su archivo."""
        par = self._ruta("parroquias")
        self.tarjetas["parroquias"].poner(bool(par), Path(par).name if par else
                                          ("Ese archivo ya no está; elíjalo otra vez" if self.campos["parroquias"].text()
                                           else ""))
        con = self._ruta("contratos")
        self.tarjetas["contratos"].poner(bool(con), Path(con).name if con else "")
        fis = self._ruta("fi")
        self.tarjetas["fi"].poner(bool(fis), (f"{len(fis)} formato elegido: {Path(fis[0]).name}" if len(fis) == 1
                                              else f"{len(fis)} formatos elegidos") if fis else "")
        csv_ = self._ruta("sercop")
        if csv_:
            try:
                n = max(0, sum(1 for _ in open(csv_, encoding="utf-8-sig")) - 1)
                cuando = dt.datetime.fromtimestamp(Path(csv_).stat().st_mtime).strftime("%d/%m/%Y")
                self.tarjetas["sercop"].poner(True, f"{n:,} procesos, bajados el {cuando}".replace(",", "."))
            except OSError:
                self.tarjetas["sercop"].poner(False, "")
        else:
            self.tarjetas["sercop"].poner(False, "Todavía no se bajó: pulse «Bajar del portal...»")
        self.tarjetas["sercop"].boton.setText("Bajar otra vez..." if csv_ else "Bajar del portal...")
        sg = self._ruta("smartgob")
        self.tarjetas["smartgob"].poner(bool(sg), self._texto_smartgob(sg))
        dc = convenios_web.leer()
        if dc.get("convenios"):
            self.tarjetas["convenios"].poner(True, f"{len(dc['convenios'])} convenios de "
                                             f"{', '.join(sorted(dc.get('por_anio') or {}))}, bajados el "
                                             f"{str(dc.get('bajado', ''))[:10]}")
        else:
            self.tarjetas["convenios"].poner(False, "Todavía no se bajaron: pulse «Traer de la página...»")
        self.b_conv.setEnabled(bool(dc.get("convenios")))
        dq = quipux_web.leer()
        if dq.get("documentos"):
            self.tarjetas["quipux"].poner(True, f"{len(dq['documentos'])} Quipux leídos el "
                                          f"{str(dq.get('bajado', ''))[:10]}")
        else:
            self.tarjetas["quipux"].poner(False, "Todavía no se leyó: pulse «Traer de Quipux...»")
        self.b_qx.setEnabled(bool(dq.get("documentos")))
        self.b_grande.setEnabled(bool(par))
        self.lb_grande.setText("Se abre en su navegador (Edge, Chrome o el que tenga). No necesita internet."
                               if par else "Primero elija la matriz de parroquias (recuadro 1).")
        for b in (self.b_exportar, self.b_pagos, self.b_nada, self.b_conv, self.b_qx):
            b.setEnabled(bool(par))                     # si falta algo, al pulsar se dice qué hacer
        self.lb_siguiente.setText("➜  Siguiente paso: " + self._siguiente_paso(par, csv_, sg))

    def _siguiente_paso(self, par, csv_, sg) -> str:
        """Lo que conviene hacer ahora, en una línea (David 22/12: que siempre se vea qué paso sigue)."""
        if not par:
            return "Paso 1 · elija su matriz de parroquias (recuadro 1)."
        if self.proy is None:
            return "Paso 3 · pulse «Ver mi tablero» para leer su matriz."
        if not sg:
            return "Paso 2 · pulse «Actualizar SmartGob» (recuadro 5) para traer los pagos."
        vivos = smartgob.ultima_actualizacion()
        hoy = dt.date.today().isoformat()
        if not any(v[:10] == hoy for v in vivos.values()):
            return "Paso 2 · pulse «Actualizar SmartGob»: hoy todavía no se actualizó."
        if not csv_:
            return "Paso 2 · baje los procesos del SERCOP (recuadro 4)."
        return "Paso 3 · revise «Pagos por obra» y confirme las uniones dudosas; después, Paso 4 · «Excel 3»."

    def _texto_smartgob(self, sg: list) -> str:
        """Qué hay de SmartGob, por año, con la fecha de la última actualización."""
        if not sg:
            return "Todavía no se trajo: pulse «Actualizar SmartGob»."
        ult = smartgob.ultima_actualizacion()
        anios = sorted({m.group(1) for x in sg for m in [re.search(r"(20\d\d)", Path(x).stem)] if m})
        partes = []
        for a in anios:
            if a in ult:
                partes.append(f"{a} al {dt.datetime.strptime(ult[a], '%Y-%m-%d %H:%M'):%d/%m %H:%M}")
            elif any(str(x).lower().endswith(".pdf") and a in Path(x).stem for x in sg):
                partes.append(f"{a} (PDF)")
            else:
                partes.append(a)
        return "Actualizado: " + " · ".join(partes) if partes else f"{len(sg)} archivos"

    def alternar_detalle(self):
        ver = not self.panel_detalle.isVisible()
        self.panel_detalle.setVisible(ver)
        self.b_detalle.setText("Ocultar tablas detalladas ▴" if ver else "Ver tablas detalladas (revisión técnica) ▾")

    def ver_tablero(self):
        """El botón grande: si ya está leído abre el tablero; si no, lee y lo abre al terminar."""
        if self.proy is not None and not self.ocupado():
            self.abrir_tablero()
            return
        self._abrir_al_cargar = True
        if not self.ocupado():
            self.cargar()

    def _archivos_smartgob(self) -> list:
        """Para el tablero (otro hilo): se lee de los ajustes, sin tocar la ventana."""
        v = self.aj.get("smartgob") or []
        return [str(x).strip() for x in (v if isinstance(v, list) else str(v).split(";")) if str(x).strip()]

    def _ruta(self, clave: str):
        t = self.campos[clave].text().strip()
        if not t:
            return [] if clave in ("fi", "smartgob") else None
        if clave in ("fi", "smartgob"):
            return [x.strip() for x in t.split(";") if x.strip() and Path(x.strip()).exists()]
        return t if Path(t).exists() else None

    # ------------------------------------------------------------------ cargar
    def cargar(self):
        par = self._ruta("parroquias")
        if not par:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1).")
        if self.ocupado():
            return
        self.hojas_cache.clear()
        self.resumen_txt.setText(pantalla.span("Leyendo sus Excel... (unos segundos)", "texto2"))
        self.caja_resumen.setVisible(True)
        self.en_segundo_plano(nucleo.cargar, par, self._ruta("contratos"), self._ruta("sercop"), self._ruta("fi"),
                              al_terminar=self.mostrar)

    def abrir_tablero(self, ir: str = ""):
        self._tablero_abierto = True
        servidor.abrir_en_navegador(self.servidor.direccion + (f"&ir={ir}" if ir else ""))

    def _exportar_desde_tablero(self):
        """La llama el tablero (desde el hilo del servidor): exporta todas las matrices y abre la carpeta."""
        p = self.servidor.estado.proyecto
        hechos = nucleo.exportar_todo(p, rutas.carpeta_trabajo() / "Exportados",
                                      novedades.calcular(p, self._ruta("smartgob")))
        if hechos:
            self._abrir_archivo(hechos[0].parent)
        return hechos

    def _reparar_desde_tablero(self, decisiones: dict) -> dict:
        """Copias reparadas → recalcular → el programa pasa a usarlas y el tablero se actualiza solo."""
        p = self.servidor.estado.proyecto
        res = nucleo.aplicar_reparacion(p, rutas.carpeta_trabajo() / "Reparados", decisiones)
        nueva_par = res["parroquias"] or p.ruta_parroquias
        nueva_con = res["contratos"] or p.ruta_contratos
        p2 = nucleo.cargar(None, nueva_par, nueva_con, p.ruta_sercop, p.rutas_fi)
        self.servidor.estado.poner(p2)
        self.puente.recargado.emit(p2)
        return {"rutas": [str(x) for x in (res["parroquias"], res["contratos"]) if x], "cambios": res["cambios"],
                "recalculado": res["recalculado"]}

    def _al_recargar(self, p: nucleo.Proyecto):
        self.aj["parroquias"] = str(p.ruta_parroquias)
        if p.ruta_contratos:
            self.aj["contratos"] = str(p.ruta_contratos)
        guardar_ajustes(self.aj)
        for k in ("parroquias", "contratos"):
            self.campos[k].setText(self._texto_ruta(k))
        self.hojas_cache.clear()
        self.proy = p
        self._firma_fuentes = fuentes.firma(self._rutas_leidas())
        self.llenar_resumen()
        self.llenar_obras()
        self.refrescar_tarjetas()
        self._poner_resumen(p)

    _revisando = False                           # «Revisar mi matriz» en marcha

    def en_segundo_plano(self, funcion, *args, **kwargs):
        """3.49 (David 23/12: «le hago clic y no sale nada, solo se queda ahí»): todo botón que trabaja lo dice al
        instante y la barra se mueve aunque todavía no se sepa cuánto falta."""
        t = super().en_segundo_plano(funcion, *args, **kwargs)
        self.estado.setText("Trabajando...")
        self.barra.setMaximum(0)                 # barra que se mueve sola (sin porcentaje)
        return t

    def _progreso(self, i, n, texto):
        if n:
            return super()._progreso(i, n, texto)
        self.barra.setMaximum(0)
        self.estado.setText(texto)

    @staticmethod
    def _abrir_archivo(ruta) -> None:
        import os
        if os.name == "nt":
            try:
                os.startfile(str(ruta))  # noqa: S606
            except OSError:
                pass

    def guardar_estado(self) -> None:
        self.alto_sercop.set()          # si estaba bajando del SERCOP, que pare y guarde

    def mostrar(self, p: nucleo.Proyecto):
        self.proy = p
        self._firma_fuentes = fuentes.firma(self._rutas_leidas())
        try:
            self.servidor.estado.poner(p)
        except Exception as e:  # noqa: BLE001
            self.error(f"No se pudo preparar el tablero: {e}")
        self._poner_resumen(p)
        if self._abrir_al_cargar:
            self._abrir_al_cargar = False
            self.abrir_tablero()
        for combo, items in ((self.f_parroquia, ["Todas"] + p.parroquias()),
                             (self.f_anio, ["Todos"] + [str(a) for a in p.anios()])):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(items)
            combo.blockSignals(False)
        self.llenar_resumen()
        self.llenar_obras()


    def _poner_resumen(self, p: nucleo.Proyecto):
        """Lo que se encontró, dicho en palabras simples."""
        d = nucleo.datos_web(p)
        revisar = sum(o["revisar"] for o in d["obras"])
        pistas = sum(1 for x in p.no_en_matriz if x["pista"])
        try:
            plan = nucleo.plan_reparacion(p)
        except Exception:  # noqa: BLE001
            plan = []
        auto = sum(1 for a in plan if a.tipo == "auto")
        decidir = len(plan) - auto
        total = sum(o["total"] for o in d["obras"])
        punto = "<span style='color:#16a34a'>●</span>"
        lineas = [f"<b>Listo.</b> Se leyeron <b>{len(d['parroquias'])} parroquias</b> y <b>{len(d['obras'])} obras "
                  f"priorizadas</b> por <b>$ {_dinero(total)}</b>."]
        if p.ruta_sercop:
            lineas.append(f"{punto} {sum(1 for o in d['obras'] if o['con_sercop'])} obras están conectadas con su "
                          "proceso del portal de Compras Públicas.")
        else:
            lineas.append("<span style='color:#b45309'>●</span> Todavía no hay lista del SERCOP (recuadro 4): las obras "
                          "no se pueden comparar con el portal.")
        lineas.append(f"<span style='color:#f59e0b'>●</span> {revisar} cosas para revisar en las obras (salen en "
                      "amarillo en el tablero).")
        if plan:
            lineas.append(f"<span style='color:#dc2626'>●</span> Sus Excel tienen <b>{len(plan)} errores de fórmula o "
                          f"de totales</b>: {auto} se arreglan solos y {decidir} necesitan que usted decida. "
                          "Use «Reparar Excel».")
        if pistas:
            lineas.append(f"<span style='color:#7c3aed'>●</span> {pistas} procesos del portal parecen del Presupuesto "
                          "Participativo pero no están en la matriz (ver «Alertas» en el tablero).")
        try:
            n_nuevas = len(novedades.nuevas(novedades.calcular(p, self._ruta("smartgob"))))
        except Exception:  # noqa: BLE001
            n_nuevas = 0
        if n_nuevas:
            lineas.append(f"<span style='color:#2563eb'>●</span> <b>{n_nuevas} novedades</b> de las fuentes (SERCOP, "
                          "SmartGob, FI) todavía no están en su matriz. Use «Novedades» para elegir cuáles se agregan.")
        if p.avisos:
            lineas.append(pantalla.span(" ".join(p.avisos), "texto2"))
        self.resumen_txt.setText("<br>".join(lineas))
        self.caja_resumen.setVisible(True)
        self.fuentes_txt.setText("<b>De dónde salen los datos</b><br>" + "<br>".join(
            f"{'✓' if f['listo'] else '·'} <b>{f['que']}:</b> {f['detalle']}" for f in fuentes.lista(p))
            + "<br>" + pantalla.span("Si cambia uno de estos Excel en su PC, el programa lo vuelve a leer solo.", "texto3"))
        self.caja_fuentes.setVisible(True)
        self.caja_accesos.setVisible(True)
        self.b_grande.setText("▶  Abrir mi tablero")

    def _tabla_simple(self, cabeceras: list[str]) -> QTableWidget:
        t = QTableWidget(0, len(cabeceras))
        t.setHorizontalHeaderLabels(cabeceras)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setSelectionBehavior(QAbstractItemView.SelectRows)
        t.horizontalHeader().setStretchLastSection(True)
        return t

    def llenar_resumen(self):
        p = self.proy
        filas = nucleo.resumen(p)
        self.t_resumen.setRowCount(len(filas))
        for i, f in enumerate(filas):
            for j, v in enumerate([f["parroquia"], f["obras"], f["con_valor"], f["verde"], f["revisar"],
                                   f["sugeridas"], f["sin_contrato"], _dinero(f["valor"])]):
                self.t_resumen.setItem(i, j, _celda(v, derecha=j > 0))
        self.t_resumen.resizeColumnsToContents()
        self.t_sercop.setRowCount(len(p.no_en_matriz))
        for i, f in enumerate(p.no_en_matriz):
            fondo = nucleo.AMARILLO if f["pista"] else None
            for j, v in enumerate([f["proceso"], f["fecha"], f["tipo"], f["descripcion"], _dinero(f["monto"]),
                                   f["pista"]]):
                self.t_sercop.setItem(i, j, _celda(v, fondo, derecha=j == 4))
        self.t_sercop.setWordWrap(True)
        self.t_sercop.setColumnWidth(3, 420)
        self.t_sercop.setColumnWidth(5, 260)
        self.t_sercop.resizeRowsToContents()
        filas_fi = sorted(p.fi, key=lambda f: not f["revisar"])          # lo que hay que revisar, primero
        self.t_fi.setRowCount(len(filas_fi))
        for i, f in enumerate(filas_fi):
            fondo = nucleo.AMARILLO if f["revisar"] else nucleo.VERDE
            for j, v in enumerate([f["fi"], f["fila_fi"], f["barrio_fi"], f["obra_fi"], _dinero(f["valor_fi"]),
                                   f["fila_matriz"], f["barrio_matriz"], f["obra_matriz"],
                                   _dinero(f["valor_matriz"]), f["revisar"]]):
                self.t_fi.setItem(i, j, _celda(v, fondo, derecha=j in (4, 8)))
        self.t_fi.setWordWrap(True)
        for j, ancho in enumerate([70, 50, 140, 260, 90, 60, 140, 260, 90, 300]):
            self.t_fi.setColumnWidth(j, ancho)
        self.t_fi.resizeRowsToContents()
        self.l_errores.clear()
        self.l_errores.addItems(p.hallazgos or ["No se encontraron problemas en las fórmulas ni en los totales."])
        self.pestanas.setTabText(2, f"SERCOP no en matriz ({len(p.no_en_matriz)})")
        self.pestanas.setTabText(4, f"Posibles errores ({len(p.hallazgos)})")

    # ------------------------------------------------------------------ obras
    def _pasa(self, r: dict) -> bool:
        par, anio, ver = self.f_parroquia.currentText(), self.f_anio.currentText(), self.f_ver.currentIndex()
        if par and par != "Todas" and r["parroquia"] != par:
            return False
        if anio and anio != "Todos" and str(r["anio"]) != anio:
            return False
        color = nucleo.color_fila(r)
        if ver == 1 and color != nucleo.VERDE or ver == 2 and color != nucleo.AMARILLO \
                or ver == 3 and color != nucleo.NARANJA or ver == 4 and (r["metodo"] or not r["valor"]):
            return False
        q = self.f_buscar.text().strip().upper()
        if q:
            texto = " ".join(str(r[k]) for k in ("barrio", "obra", "contrato", "proceso", "observacion")).upper()
            return all(w in texto for w in q.split())
        return True

    def llenar_obras(self, *_):
        if not self.proy:
            return
        self.visibles = [r for r in self.proy.filas if self._pasa(r)]
        t = self.tabla
        t.setUpdatesEnabled(False)
        t.setRowCount(len(self.visibles))
        for i, r in enumerate(self.visibles):
            fondo = nucleo.color_fila(r)
            for j, (_tit, k, _a) in enumerate(COLS):
                v = r[k]
                if k in ("valor", "sercop_monto"):
                    v = _dinero(v)
                t.setItem(i, j, _celda(v, fondo, derecha=k in ("valor", "sercop_monto", "anio")))
        t.setUpdatesEnabled(True)
        total = sum(r["valor"] or 0 for r in self.visibles)
        self.cuenta.setText(f"{len(self.visibles)} filas (obra y año) · valor {_dinero(total)} · "
                            f"verde {sum(1 for r in self.visibles if nucleo.color_fila(r) == nucleo.VERDE)} · "
                            f"revisar {sum(1 for r in self.visibles if r['revisar'])}")

    def al_elegir_obra(self):
        filas = self.tabla.selectionModel().selectedRows()
        if not filas or not self.proy:
            return
        r = self.visibles[filas[0].row()]
        partes = [f"<b>{r['parroquia']} · {r['barrio']}</b> (fila {r['fila']} de la hoja, año {r['anio']})",
                  f"<b>Obra:</b> {r['obra']} — <b>Valor:</b> {_dinero(r['valor'])}",
                  f"<b>Observación en la matriz:</b> {r['observacion'] or '—'}",
                  f"<b>Estado deducido:</b> {r['estado'] or '—'} · <b>Contrato:</b> {r['contrato'] or '—'} · "
                  f"<b>Proceso:</b> {r['proceso'] or '—'} · <b>Convenio:</b> {r['convenio'] or '—'}"]
        if r["detalle_obra"]:
            partes.append(f"<b>En la hoja del contrato {r['detalle_hoja']}:</b> {r['detalle_obra']} "
                          f"(priorizado {_dinero(r['priorizado_contrato'])})")
        if r["sercop_desc"]:
            partes.append(f"<b>SERCOP:</b> {r['sercop_desc']} — {_dinero(r['sercop_monto'])} — "
                          f"{r['sercop_fecha']} — {r['sercop_tipo']}")
        if r["revisar"]:
            partes.append(f"<span style='background:#FFF2CC; color:#000000'><b>Revisar:</b> {r['revisar']}</span>")
        self.detalle.setHtml("<br>".join(partes))
        if self.f_parroquia.currentText() != r["parroquia"]:
            self._mostrar_matriz(r["parroquia"], marcar=(r["fila"], r["anio"]))
        else:
            self._marcar(r["fila"], r["anio"], r["id"])

    # ------------------------------------------------------------------ matriz a la derecha
    def cambio_parroquia(self, *_):
        self.llenar_obras()
        par = self.f_parroquia.currentText()
        if self.proy and par and par != "Todas":
            self._mostrar_matriz(par)

    def _mostrar_matriz(self, parroquia: str, marcar=None):
        hoja = self.proy.hoja_de(parroquia)
        if hoja in self.hojas_cache:
            self._dibujar(self.hojas_cache[hoja], marcar)
            return
        ruta = self.proy.ruta_parroquias
        self.en_segundo_plano(lambda t: vista_excel.cargar_hoja(ruta, hoja),
                              al_terminar=lambda h: (self.hojas_cache.__setitem__(hoja, h), self._dibujar(h, marcar)))

    def _dibujar(self, h: vista_excel.Hoja, marcar=None):
        m = self.matriz
        m.setUpdatesEnabled(False)
        m.clear()
        m.clearSpans()
        m.setRowCount(h.filas)
        m.setColumnCount(h.columnas)
        m.setHorizontalHeaderLabels([vista_excel.openpyxl.utils.get_column_letter(c) for c in range(1, h.columnas + 1)])
        for (f, c), cel in h.celdas.items():
            it = _celda(cel.texto, cel.fondo, cel.derecha, cel.letra, papel=True)
            if cel.negrita:
                fuente = QFont()
                fuente.setBold(True)
                it.setFont(fuente)
            it.setToolTip(cel.texto if len(cel.texto) > 25 else "")
            m.setItem(f - 1, c - 1, it)
        for f, c, alto, ancho in h.combinadas:
            if alto > 1 or ancho > 1:
                m.setSpan(f - 1, c - 1, alto, ancho)
        for c in range(1, h.columnas + 1):
            m.setColumnWidth(c - 1, int(min(60, h.anchos.get(c, 9)) * 7.5))
        for f, alto in h.altos.items():
            m.setRowHeight(f - 1, int(min(alto, 90) * 1.33))
        m.setUpdatesEnabled(True)
        self.titulo_matriz.setText(f"Matriz: hoja «{h.nombre}» (así está en su Excel; solo lectura)")
        if marcar:
            self._marcar(*marcar)

    def _marcar(self, fila: int, anio: int, ident: str | None = None):
        o = next((x for x in self.proy.obras if x.fila == fila and (ident is None or x.id == ident)), None)
        col = (o.col_valor.get(anio) if o else None) or 1
        self.matriz.setCurrentCell(fila - 1, col - 1)
        self.matriz.scrollToItem(self.matriz.item(fila - 1, col - 1) or self.matriz.item(fila - 1, 0),
                                 QAbstractItemView.PositionAtCenter)

    # ------------------------------------------------------------------ SERCOP y exportar
    def actualizar_sercop(self):
        hoy = dt.date.today().year
        desde, ok = QInputDialog.getInt(self, "Actualizar SERCOP", "Desde el año:", 2020, 2015, hoy)
        if not ok:
            return
        hasta, ok = QInputDialog.getInt(self, "Actualizar SERCOP", "Hasta el año:", hoy, desde, hoy)
        if not ok:
            return
        if not self.pregunta(f"Se bajarán del portal de Compras Públicas los procesos del Municipio de {desde} a "
                             f"{hasta}.\n\nLa primera vez puede tardar más de una hora (lo ya bajado se guarda y no se "
                             "repite). Puede seguir usando la computadora y detenerlo cuando quiera.\n\n¿Empezar?"):
            return
        self._sercop_empieza()
        self.en_segundo_plano(sercop.actualizar, carpeta_sercop(), desde, hasta, detener=self.alto_sercop.is_set,
                              al_terminar=self._sercop_listo, al_fallar=self._sercop_fallo)

    def _sercop_empieza(self):
        self.alto_sercop.clear()
        self.b_detener.setEnabled(True)
        self.b_detener.setVisible(True)
        self.b_detener.setText("Detener")
        self.tarjetas["sercop"].boton.setEnabled(False)
        self.b_faltan_sercop.setEnabled(False)
        self.tarjetas["sercop"].poner(False, "Bajando del portal... puede seguir usando la computadora")

    # ---- solo las obras que faltan (3.52, David 24/12: «x proyecto del 2026 falta, solo buscar de esos años»)
    def faltantes_sercop(self):
        if self.proy is None:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        proy, sg = self.proy, self._archivos_smartgob()
        self.b_faltan_sercop.setEnabled(False)

        def fallo(mensaje):
            self.b_faltan_sercop.setEnabled(True)
            self.error("No se pudo ver qué obras faltan.\n\nQué pasó: " + mensaje.strip().splitlines()[-1])
        self.en_segundo_plano(lambda t: sin_rastro.revisar(proy, sg, proy.avisos, t.avisar),
                              al_terminar=self._faltantes_sercop, al_fallar=fallo)
        self.estado.setText("Viendo qué obras de su matriz no aparecen en ningún lado...")

    def _faltantes_sercop(self, res: dict):
        self.b_faltan_sercop.setEnabled(True)
        obras = [f["obra"] for f in res["filas"] if f["ninguno"]]
        if not obras:
            return self.aviso("Todas las obras de su matriz aparecen en alguna fuente: no falta buscar ninguna.")
        cuantas: dict[int, int] = {}
        for o in obras:
            for a, v in (o.valores or {}).items():
                if str(a).isdigit() and (buscar_sercop.L.num(v) or 0) > 0:
                    cuantas[int(a)] = cuantas.get(int(a), 0) + 1
        if not cuantas:
            return self.aviso("Las obras que faltan no tienen valor en ningún año: no se sabe en qué año buscarlas.")
        opciones = [(f"{a}: {n} obras que faltan", a) for a, n in sorted(cuantas.items(), reverse=True)]
        opciones.append(("Todos los años", None))
        texto, ok = QInputDialog.getItem(self, "Buscar en el SERCOP las que faltan",
                                         f"{len(obras)} obras de su matriz no aparecen en ningún lado.\n"
                                         "¿De qué año las buscamos?", [x for x, _a in opciones], 0, False)
        if not ok:
            return
        anio = dict(opciones)[texto]
        tareas = buscar_sercop.busquedas(obras, anio)
        minutos = max(1, round(len(tareas) * 3 / 60))
        if not self.pregunta(f"Se harán {len(tareas)} búsquedas en el portal: la parroquia, el barrio y las palabras "
                             f"propias de cada obra (unos {minutos} minutos si el portal contesta bien; lo ya bajado "
                             "no se repite).\n\nPuede seguir usando la computadora y detenerlo cuando quiera. ¿Empezar?"):
            return
        self._sercop_empieza()
        proy, actual = self.proy, self._ruta("sercop")
        mias = [o for o in obras if anio is None or (buscar_sercop.L.num((o.valores or {}).get(anio)) or 0) > 0]

        def trabajo(t):
            r = sercop.consultar(t, carpeta_sercop(), tareas, detener=self.alto_sercop.is_set, tambien=actual)
            r["faltantes"] = buscar_sercop.cuantas_se_hallaron(proy, mias, r["ruta"])
            return r
        self.en_segundo_plano(trabajo, al_terminar=self._sercop_listo, al_fallar=self._sercop_fallo)

    def detener_sercop(self):
        self.alto_sercop.set()
        self.b_detener.setEnabled(False)
        self.b_detener.setText("Deteniendo...")

    def _sercop_fin_visual(self):
        self.b_detener.setVisible(False)
        self.tarjetas["sercop"].boton.setEnabled(True)
        self.b_faltan_sercop.setEnabled(True)

    def _sercop_fallo(self, mensaje: str):
        self._sercop_fin_visual()
        self.refrescar_tarjetas()
        self.error(mensaje)

    def _sercop_listo(self, res: dict):
        self._sercop_fin_visual()
        self.aj["sercop"] = str(res["ruta"])
        guardar_ajustes(self.aj)
        self.campos["sercop"].setText(str(res["ruta"]))
        self.refrescar_tarjetas()
        extra = resumen_sercop(res)
        if res.get("faltantes"):
            n = res["faltantes"]
            self.aviso(("Se detuvo antes de terminar; la próxima vez sigue con lo que falta.\n\n" if res.get("detenido")
                        else "El portal del SERCOP dejó de contestar. Quedó guardado lo hallado; pruebe más tarde.\n\n"
                        if res.get("caido") else "Listo.\n\n") +
                       f"Procesos nuevos hallados: {res['nuevos']}\n"
                       f"De {n['obras']} obras que faltaban:\n"
                       f"  - {n['fuertes']} tienen un proceso muy parecido\n"
                       f"  - {n['posibles']} tienen uno que podría ser\n"
                       f"  - {n['nada']} siguen sin nada parecido\n\n"
                       "Abra el tablero, entre en «SERCOP» y diga «Sí, es esa» o «No es» en cada una."
                       + (f"\n\n{res['errores']} búsquedas no contestaron: pulse otra vez «Buscar las que faltan»."
                          if res["errores"] else ""))
        elif res.get("detenido"):
            self.aviso(f"Se detuvo. Quedaron guardados {res['procesos']} procesos (todo lo bajado hasta ahora).\n"
                       "La próxima vez que pulse «Bajar otra vez...» sigue desde donde quedó.")
        else:
            self.aviso(f"Listo: {res['procesos']} procesos del portal guardados.\n\n{extra}".strip())
        if self.proy is not None or self._ruta("parroquias"):
            self.cargar()

    # ------------------------------------------------------------------ SmartGob (pagos)
    def traer_smartgob(self, forzar: bool = False):
        if self.ocupado():
            return
        ult = smartgob.ultima_actualizacion()
        hoy = dt.date.today().isoformat()
        vivos = smartgob.anios_vivos()
        if not forzar and vivos and all(ult.get(a, "")[:10] == hoy for a in vivos):
            if not self.pregunta(f"{', '.join(vivos)} ya se actualizaron hoy ({', '.join(ult[a][11:] for a in vivos)})."
                                 "\n\n¿Bajar todo otra vez desde SmartGob?"):
                return
            forzar = True
        if not self.pregunta("Se abrirá SmartGob en su navegador (una ventana aparte de MatrizPP).\n\n"
                             f"El programa trae {' y '.join(vivos)}: baja lo que falta o lo nuevo, de 5 en 5 partidas, "
                             "y sigue donde se quedó si se cortó. Después baja la información financiera (cédula "
                             "presupuestaria, compromisos, certificaciones, reformas, disponibilidad, ejecución y "
                             "avance del POA): la primera vez tarda más; luego solo renueva el año abierto cada "
                             "semana. Solo lee: no cambia nada en SmartGob.\n\n"
                             "Entre usted con su usuario y clave en esa ventana (la clave no se guarda). Si la sesión "
                             "se cierra a la mitad, el programa se detiene, le pide entrar y sigue.\n\n¿Empezar?"):
            return
        self.tarjetas["smartgob"].boton.setEnabled(False)
        self.tarjetas["smartgob"].poner(False, "Trabajando en SmartGob... mire la ventana del navegador (abajo dice "
                                        "cuánto falta)")
        self.en_segundo_plano(smartgob.traer, forzar=forzar, al_terminar=self._smartgob_listo,
                              al_fallar=self._smartgob_fallo)

    def _smartgob_fallo(self, mensaje: str):
        self.tarjetas["smartgob"].boton.setEnabled(True)
        self.refrescar_tarjetas()
        ultima = mensaje.strip().splitlines()[-1] if mensaje.strip() else "error desconocido"
        self.error("No se pudo terminar en SmartGob.\n\nQué pasó: " + ultima + "\n\nQué puede hacer: vuelva a pulsar "
                   "«Actualizar SmartGob»; sigue donde se quedó y no se pierde nada de lo ya bajado. Si se repite, "
                   "mande el archivo SmartGob\\pantalla.json (Ayuda › Abrir mi carpeta de trabajo).")

    def _smartgob_listo(self, res: dict):
        self.tarjetas["smartgob"].boton.setEnabled(True)
        otros = [x for x in self._ruta("smartgob") if Path(x).exists() and Path(x).parent != smartgob.carpeta()]
        self.aj["smartgob"] = sorted({str(x) for x in res.get("archivos") or []} | set(otros))
        guardar_ajustes(self.aj)
        self.campos["smartgob"].setText(self._texto_ruta("smartgob"))
        self.refrescar_tarjetas()
        self.aviso(resumen_smartgob(res))

    # ------------------------------------------------------------------ convenios de la página del Municipio
    def _solo_pp(self):
        """Para abrir fichas: solo los convenios que son de obras de su matriz o de un FI (los del PP)."""
        proy = self.proy
        return lambda lista: [v for v in convenios_web.vincular({"convenios": lista}, proy) if v["es_pp"]]

    def traer_convenios(self, solo_fichas: bool = False, despues=None):
        if self.proy is None:
            return self.aviso("Primero pulse «Ver mi tablero» (con la matriz de parroquias del recuadro 1): así el "
                              "programa sabe cuáles convenios son de sus obras y abre la ficha y el PDF de esos.")
        if not solo_fichas and not self.pregunta(
                "Se abrirá su navegador en la página del Municipio (Documentos legales › Convenios) y el programa "
                "buscará los convenios de 2023, 2024, 2025 y 2026, año por año. Después abre la ficha de CADA convenio "
                "(monto, plazo, fechas) y lee su PDF directo de la página (si no se puede, lo descarga, lo lee y lo "
                "borra) para sacar para qué es el dinero. Empieza por los de sus obras, sigue con los de sus "
                "parroquias y termina con todos los demás.\n\nLa primera vez tarda bastante (son muchos convenios): "
                "puede pararlo cuando quiera y la próxima vez sigue donde se quedó, sin repetir lo ya leído.\n\nSolo lee: no "
                "cambia nada en la página. Puede seguir usando la computadora.\n\n¿Seguimos?"):
            return
        self._despues_convenios = despues
        self.tarjetas["convenios"].boton.setEnabled(False)
        self.tarjetas["convenios"].poner(False, "Leyendo la página del Municipio... mire la ventana del navegador")
        self.en_segundo_plano(convenios_web.traer, parroquias=self.proy.parroquias(), elegir=self._solo_pp(),
                              solo_fichas=solo_fichas, al_terminar=self._convenios_listos,
                              al_fallar=self._convenios_fallo)

    def _convenios_fallo(self, mensaje: str):
        self.tarjetas["convenios"].boton.setEnabled(True)
        self.refrescar_tarjetas()
        self.error("No se pudieron traer los convenios.\n\n" + mensaje.strip().splitlines()[-1])

    def _convenios_listos(self, res: dict):
        self.tarjetas["convenios"].boton.setEnabled(True)
        self.refrescar_tarjetas()
        anios = ", ".join(f"{a}: {v['leidos']}" for a, v in (res.get("por_anio") or {}).items())
        txt = f"Listo: {res['n']} convenios en la página del Municipio ({anios})."
        if res.get("total_fichas"):
            txt += (f"\n\nFichas revisadas: {res['total_fichas']} de {res['n']} convenios ({res['fichas']} con monto). "
                    f"PDF leídos: {res.get('pdfs', 0)} (no se guardan; el Excel trae su link); "
                    f"{res.get('objetos', 0)} con el objeto (para qué es el dinero).")
            if res.get("sin_pdf"):
                txt += (f"\n{res['sin_pdf']} PDF no se pudieron leer: se vuelven a intentar la próxima vez. Lo que pasó "
                        "con cada uno queda en Documentos\\Matriz PP\\Convenios\\bitacora PDF.txt.")
        if res.get("faltan"):
            txt += ("\n\nNo se pudo leer todo:\n- " + "\n- ".join(res["faltan"]) + "\n\nVuelva a pulsar «Traer de "
                    "la página...». Lo que vio el programa quedó en Documentos\\Matriz PP\\Convenios.")
        despues, self._despues_convenios = getattr(self, "_despues_convenios", None), None
        if despues is not None and self.proy is not None:
            nucleo.aplicar_convenios(self.proy)
            try:
                self.servidor.estado.poner(self.proy)
            except Exception:  # noqa: BLE001
                pass
            return despues()
        if self.proy is not None:
            nucleo.aplicar_convenios(self.proy)
            try:
                self.servidor.estado.poner(self.proy)
            except Exception:  # noqa: BLE001
                pass
            self._poner_resumen(self.proy)
            conv = self.proy.convenios_web
            pp = sum(1 for c in conv if c["es_pp"])
            dif = sum(1 for c in conv if str(c.get("cuadra") or "").startswith("No coincide"))
            if dif:
                txt += f"\n\n{dif} convenios tienen un monto distinto al de su matriz (en rojo en el Excel de convenios)."
            txt += (f"\n\nDe sus parroquias: {len(conv)}. De obras de su matriz o de un FI: {pp}. Los demás "
                    "(fiestas, clubes...) no son del Presupuesto Participativo.\n\nYa se usan para cruzar SmartGob y "
                    "el SERCOP. Pulse «Excel de convenios» para verlos.")
        else:
            txt += "\n\nElija la matriz de parroquias (recuadro 1) para ver cuáles son de sus obras."
        self.aviso(txt)

    # ------------------------------------------------------------------ Quipux (historial del PP)
    def traer_quipux(self):
        if self.proy is None:
            return self.aviso("Primero pulse «Ver mi tablero» (con la matriz de parroquias del recuadro 1): así el "
                              "programa sabe cuáles Quipux son de sus obras.")
        if not self.pregunta(
                "Se abrirá Firefox en Quipux. Entre con SU usuario y clave en esa ventana (el programa no los "
                "ve ni los guarda).\n\nDespués el programa usa la «Búsqueda Avanzada» de Quipux (todas las áreas, año por "
                "año de 2023 a hoy; tarda un buen rato) para hallar los documentos sobre el Presupuesto Participativo, las "
                "priorizaciones y sus convenios. Solo lee las listas: no marca nada como leído y no cambia nada en "
                "Quipux. Puede tardar unos minutos.\n\n¿Seguimos?"):
            return
        rec = self.pregunta(
            "¿Leer también el recorrido de cada documento del PP (quién lo pasó a quién y qué comentó)?\n\n"
            "Ojo: Quipux marca como «leído» cada documento que se abre para ver su recorrido.\n\n"
            "Sí = leer también el recorrido · No = solo las listas")
        self.tarjetas["quipux"].boton.setEnabled(False)
        self.tarjetas["quipux"].poner(False, "Entre a Quipux en la ventana del navegador... el programa espera")
        self.en_segundo_plano(quipux_web.traer, recorridos=rec, al_terminar=self._quipux_listo,
                              al_fallar=self._quipux_fallo)

    def buscar_faltantes(self):
        if self.proy is None:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        proy, sg = self.proy, self._archivos_smartgob()
        self.estado.setText("Viendo qué obras de su matriz no aparecen en ningún lado...")
        self.en_segundo_plano(lambda t: sin_rastro.revisar(proy, sg, proy.avisos, t.avisar), al_terminar=self._buscar_faltantes)

    def _buscar_faltantes(self, res: dict):
        obras = [f["obra"] for f in res["filas"] if f["ninguno"]]
        if not obras:
            return self.aviso("Todas las obras de su matriz aparecen en alguna fuente: no falta buscar ninguna.")
        hechos = quipux_web._hechos()
        busq = [(k, a) for k, anios in quipux_web.busquedas_faltantes(obras) for a in anios
                if f"{k}|{a}" not in hechos]
        sin_barrio = sum(1 for o in obras if not quipux_web.clave_barrio(o.barrio))
        if not busq:
            return self.aviso(f"Las {len(obras)} obras que faltan ya se buscaron en Quipux por su barrio."
                              + (f" {sin_barrio} no tienen un barrio que se pueda buscar." if sin_barrio else ""))
        if not self.pregunta(
                f"{len(obras)} obras de su matriz no aparecen en ningún lado. Se buscará en Quipux el nombre del "
                f"barrio de cada una, solo en sus años: {len(busq)} búsquedas (cada una tarda cerca de 1 minuto, "
                f"unos {max(1, round(len(busq) / 60))} h en total). Puede detenerlo: la próxima vez sigue con lo que "
                "falte." + (f"\n\n{sin_barrio} no tienen un barrio que se pueda buscar." if sin_barrio else "")
                + "\n\nSe abrirá Firefox: entre con su usuario. ¿Seguimos?"):
            return
        self.tarjetas["quipux"].boton.setEnabled(False)
        self.tarjetas["quipux"].poner(False, "Entre a Quipux en la ventana del navegador... el programa espera")
        self.en_segundo_plano(quipux_web.traer, faltantes=obras, al_terminar=self._quipux_listo,
                              al_fallar=self._quipux_fallo)

    def _quipux_fallo(self, mensaje: str):
        self.tarjetas["quipux"].boton.setEnabled(True)
        self.refrescar_tarjetas()
        self.error("No se pudo leer Quipux.\n\n" + mensaje.strip().splitlines()[-1])

    def _quipux_listo(self, res: dict):
        self.tarjetas["quipux"].boton.setEnabled(True)
        self.refrescar_tarjetas()
        donde = res.get("bandejas") or []
        txt = (f"Listo: {res['n']} documentos de Quipux con la Búsqueda Avanzada." if "Búsqueda avanzada" in donde
               else f"Listo: {res['n']} documentos de Quipux en {len(donde)} bandejas.")
        if res.get("recorridos"):
            txt += f" Recorrido leído de {res['recorridos']}."
        if self.proy is not None:
            nucleo.aplicar_quipux(self.proy)
            try:
                self.servidor.estado.poner(self.proy)
            except Exception:  # noqa: BLE001
                pass
            self._poner_resumen(self.proy)
            qx = self.proy.quipux
            cambios = sum(1 for q in qx if q.get("tipo") == "Cambio de priorización")
            con_obra = sum(1 for q in qx if q.get("ids"))
            txt += (f"\n\nDel Presupuesto Participativo: {len(qx)}; {cambios} son cambios de priorización y "
                    f"{con_obra} se unieron a una obra de su matriz (se ven en la ficha de la obra y en Novedades)."
                    "\n\nPulse «Excel de Quipux» para ver el historial, y «Revisar mi matriz» para ver si su matriz "
                    "cuadra con Quipux, los convenios y SmartGob.")
        if res.get("faltan"):
            txt += "\n\nNo se pudo leer todo:\n- " + "\n- ".join(res["faltan"][:8])
        self.aviso(txt)

    def excel_quipux(self):
        if self.proy is None:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        datos = quipux_web.leer()
        if not datos.get("documentos"):
            return self.aviso("Primero pulse «Traer de Quipux...» (recuadro 7).")
        proy = self.proy

        def listo(ruta):
            self.estado.setText(f"Excel de Quipux: {Path(ruta).name}")
            self._abrir_archivo(ruta)
        self.en_segundo_plano(lambda t: quipux_web.excel(proy.quipux or quipux_web.vincular(datos, proy),
                                                         rutas.carpeta_trabajo() / "Exportados", datos),
                              al_terminar=listo)

    def excel_sin_rastro(self):
        if self.proy is None:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        if self._revisando:                      # otro clic no empieza otra revisión encima
            return self.aviso("Ya se está revisando su matriz: abajo dice cuánto falta. Al terminar se abre el Excel.")
        proy, sg = self.proy, self._archivos_smartgob()
        self._revisando = True

        def trabajo(t):
            res = sin_rastro.revisar(proy, sg, proy.avisos, t.avisar)
            t.avisar(0, 0, "Revisar mi matriz: armando el Excel...")
            return res, sin_rastro.excel(res, rutas.carpeta_trabajo() / "Exportados")

        def fallo(mensaje):
            self._revisando = False
            self.error("No se pudo revisar la matriz.\n\nQué pasó: " + mensaje.strip().splitlines()[-1])

        def listo(r):
            self._revisando = False
            res, ruta = r
            n = sum(1 for f in res["filas"] if f["ninguno"])
            r = sum(1 for f in res["filas"] if f["motivos"] and not f["ninguno"])
            self.estado.setText(f"Revisión de su matriz: {r} para revisar, {n} no aparecen, {len(res['fuera'])} "
                                f"no están en su matriz: {Path(ruta).name}")
            self._abrir_archivo(ruta)
            self.aviso(f"Listo. El Excel «{Path(ruta).name}» se está abriendo.\n\nObras para revisar: {r}\n"
                       f"Obras que no aparecen en ningún lado: {n}\nEstán en las fuentes y no en su matriz: "
                       f"{len(res['fuera'])}\n\nSi no se abre, está en Documentos\\Matriz PP\\Exportados.")
        self.en_segundo_plano(trabajo, al_terminar=listo, al_fallar=fallo)
        self.estado.setText("Revisando su matriz... al terminar se abre el Excel.")

    def excel_convenios(self, preguntar: bool = True):
        if self.proy is None:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        datos = convenios_web.leer()
        if not datos.get("convenios"):
            return self.aviso("Primero pulse «Traer de la página...» (recuadro 6).")
        proy = self.proy
        faltan = convenios_web.sin_ficha(proy.convenios_web or convenios_web.vincular(datos, proy))
        if preguntar and faltan and self.pregunta(
                f"{len(faltan)} convenios de sus obras todavía no tienen el monto, el plazo ni el PDF: falta abrir su "
                f"ficha en la página del Municipio.\n\n¿Las abro ahora? Se abre su navegador y tarda unos 30 "
                f"segundos por convenio (unos {max(1, round(len(faltan) * 0.5))} minutos). Al terminar sale el Excel "
                "con todo.\n\nSi dice que no, sale el Excel como está ahora."):
            return self.traer_convenios(solo_fichas=True, despues=lambda: self.excel_convenios(preguntar=False))

        def listo(ruta):
            self.estado.setText(f"Excel de convenios: {Path(ruta).name}")
            self._abrir_archivo(ruta)
        self.en_segundo_plano(lambda t: convenios_web.excel(proy.convenios_web or convenios_web.vincular(datos, proy),
                                                            rutas.carpeta_trabajo() / "Exportados", datos),
                              al_terminar=listo)

    def excel_pagos(self):
        sg = self._ruta("smartgob")
        if not sg:
            return self.aviso("Primero pulse «Actualizar SmartGob» (Paso 2, recuadro 5) o elija con «Usar archivos...» los Excel o PDF que ya tiene.")
        destino = rutas.carpeta_trabajo() / "Exportados"
        par = self._ruta("parroquias")
        if self.proy is None and not par:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1): el Excel 3 es una copia de esa "
                              "matriz, y el de pagos solo trae lo que cuadra con ella y con contratos y convenios.")
        proy = self.proy
        con, sercop, fi = self._ruta("contratos"), self._ruta("sercop"), self._ruta("fi")

        def trabajo(t):
            p = proy or nucleo.cargar(None, par, con, sercop, fi)    # sin abrir el tablero: se leen sus Excel
            ruta = excel3.armar(p, sg, destino)
            pagos_smartgob.armar_excel(sg, destino, p)                # el detalle de pagos y arrastres, al lado
            return ruta

        def listo(ruta):
            self.estado.setText(f"Excel 3: {Path(ruta).name} (el detalle de pagos quedó en la misma carpeta)")
            self._abrir_archivo(ruta)
        self.en_segundo_plano(trabajo, al_terminar=listo)

    def excel_finanzas(self):
        from . import finanzas
        carpeta = smartgob.carpeta_finanzas()
        if not any(carpeta.glob("*.xls*")) and not (carpeta / "Avance POA.json").exists():
            return self.aviso("Todavía no hay información financiera bajada. Pulse «Actualizar SmartGob» (Paso 2): "
                              "ahora también baja la cédula presupuestaria, compromisos, certificaciones, reformas, "
                              "disponibilidad, ejecución y el avance del POA.")
        proy, sg = self.proy, [x for x in self._ruta("smartgob") if Path(x).exists()]
        destino = rutas.carpeta_trabajo() / "Exportados"

        def trabajo(t):
            comp = []
            if sg:
                try:
                    comp = [c for r in pagos_smartgob.leer_varios(sg) for c in r.compromisos]
                except Exception:  # noqa: BLE001
                    comp = []
            t.avisar(0, 0, "Excel de finanzas: buscando cada obra en los reportes...")
            return finanzas.armar_excel(carpeta, destino, proy, comp)

        def listo(ruta):
            self.estado.setText(f"Excel de finanzas: {Path(ruta).name}")
            self._abrir_archivo(ruta)
        self.en_segundo_plano(trabajo, al_terminar=listo)

    def exportar(self):
        if not self.proy:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        proy = self.proy
        carpeta = rutas.carpeta_trabajo() / "Exportados"
        def listo(hechos):
            self.estado.setText(f"Exportado: {', '.join(Path(h).name for h in hechos)}")
            self.abrir(carpeta)
        sg = self._ruta("smartgob")
        self.en_segundo_plano(lambda t: nucleo.exportar_todo(proy, carpeta, novedades.calcular(proy, sg)),
                              al_terminar=listo)

    # ------------------------------------------------------------ novedades
    def ver_novedades(self):
        if not self.proy:
            return self.aviso("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
        proy, sg = self.proy, self._ruta("smartgob")
        self.en_segundo_plano(lambda t: novedades.calcular(proy, sg), al_terminar=self._mostrar_novedades)

    def _mostrar_novedades(self, novs: list):
        from PySide6.QtWidgets import QCheckBox, QDialog, QDialogButtonBox
        if not novs:
            return self.aviso("No hay novedades: todo lo que dicen sus fuentes (SERCOP, SmartGob, FI) ya está escrito en "
                              "su matriz.\n\nPara tener más, actualice el SERCOP (recuadro 4) o traiga SmartGob (recuadro 5).")
        dlg = QDialog(self)
        dlg.setWindowTitle("Novedades de las fuentes")
        dlg.resize(1150, 640)
        lo = QVBoxLayout(dlg)
        info = QLabel("Marque lo que quiere <b>agregar a su matriz</b>. Al pulsar «Exportar Excel» la copia sale con esas "
                      "líneas en la observación del año (en celeste) y una hoja NOVEDADES AGREGADAS. Lo que deje sin "
                      "marcar queda como «no agregar» y no se vuelve a mostrar como nuevo. Su Excel original no se toca.")
        info.setWordWrap(True)
        lo.addWidget(info)
        ver_todo = QCheckBox("Ver también las que ya decidí antes")
        lo.addWidget(ver_todo)
        cab = ["Agregar", "Fuente", "Parroquia", "Fila", "Obra", "Año", "Se agregaría", "Hoy dice la observación"]
        t = QTableWidget(0, len(cab))
        t.setHorizontalHeaderLabels(cab)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setWordWrap(True)
        for j, w in enumerate((60, 75, 110, 45, 260, 50, 380, 220)):
            t.setColumnWidth(j, w)
        t.horizontalHeader().setStretchLastSection(True)
        lo.addWidget(t, 1)
        cuenta = QLabel()
        lo.addWidget(cuenta)

        def llenar():
            lista = novs if ver_todo.isChecked() else [n for n in novs if not n.decision]
            t.setRowCount(0)
            for n in lista:
                i = t.rowCount()
                t.insertRow(i)
                chk = QTableWidgetItem()
                chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
                chk.setCheckState(Qt.Checked if n.decision in ("", "si") else Qt.Unchecked)
                chk.setData(Qt.UserRole, n.clave)
                t.setItem(i, 0, chk)
                for j, v in enumerate((n.fuente, n.parroquia, str(n.fila), n.obra, str(n.anio), n.texto,
                                       n.actual), 1):
                    t.setItem(i, j, QTableWidgetItem(v))
            t.resizeRowsToContents()
            nuevas = sum(1 for n in novs if not n.decision)
            cuenta.setText(f"{nuevas} nuevas · {len(novs) - nuevas} ya decididas · {len(novs)} en total")
        ver_todo.toggled.connect(lambda _x: llenar())
        llenar()
        fila_b = QHBoxLayout()
        for texto, estado in (("Marcar todas", Qt.Checked), ("Quitar todas", Qt.Unchecked)):
            b = QPushButton(texto)
            b.clicked.connect(lambda _c=False, e=estado: [t.item(i, 0).setCheckState(e) for i in range(t.rowCount())])
            fila_b.addWidget(b)
        fila_b.addStretch(1)
        botones = QDialogButtonBox()
        guardar = botones.addButton("Guardar mi elección", QDialogButtonBox.AcceptRole)
        botones.addButton("Cancelar", QDialogButtonBox.RejectRole)
        guardar.setDefault(True)
        botones.accepted.connect(dlg.accept)
        botones.rejected.connect(dlg.reject)
        fila_b.addWidget(botones)
        lo.addLayout(fila_b)
        if dlg.exec() != QDialog.Accepted:
            return
        cambios = {t.item(i, 0).data(Qt.UserRole): ("si" if t.item(i, 0).checkState() == Qt.Checked else "no")
                   for i in range(t.rowCount())}
        novedades.guardar_decisiones(cambios)
        si = sum(1 for v in cambios.values() if v == "si")
        self.estado.setText(f"Novedades: {si} para agregar, {len(cambios) - si} no.")
        if self.pregunta(f"Listo: {si} novedades quedan para agregar.\n\n¿Exporto ahora su matriz con ellas?"):
            self.exportar()


def resumen_sercop(res: dict) -> str:
    """Cuántos procesos trajo cada año y qué no contestó, para que se note si la lista quedó incompleta (3.50)."""
    lineas = []
    por_anio = res.get("por_anio") or {}
    if res.get("caido"):
        lineas.append("El portal del SERCOP dejó de contestar: quedó guardado lo que alcanzó a bajar. Pruebe más tarde.")
    if por_anio:
        lineas.append("Por año: " + ", ".join(f"{a}: {n}" for a, n in sorted(por_anio.items())) + ".")
        vacios = [str(a) for a, n in sorted(por_anio.items()) if not n]
        if vacios:
            lineas.append(f"OJO: {', '.join(vacios)} sin ningún proceso. Si el portal no contestó, pulse «Bajar otra "
                          "vez...» más tarde (lo ya bajado no se repite).")
    if res.get("errores"):
        sr = res.get("sin_respuesta") or []
        lineas.append(f"{res['errores']} consultas no respondieron ni al segundo intento"
                      + (f" (por ejemplo {', '.join(sr[:4])})" if sr else "")
                      + ". Vuelva a pulsar «Bajar otra vez...» para pedirlas de nuevo.")
    return "\n".join(lineas)


def resumen_smartgob(res: dict) -> str:
    """Lo que pasó al actualizar SmartGob, en palabras simples: qué partidas bajó, cuáles fallaron, si los totales
    cuadran y qué cambió desde la última vez."""
    lineas = []
    for anio, r in sorted((res.get("resumen") or {}).items()):
        if r.get("al_dia"):
            lineas.append(f"{anio}: ya estaba al día (actualizado {r.get('ultima', '')}).")
            continue
        if r.get("terminado"):
            t = f"{anio}: listo, {r.get('partidas', 0)} partidas en {r.get('archivos', 0)} Excel."
            t += " Los totales cuadran al centavo con SmartGob." if r.get("cuadra") else \
                " OJO: algo no cuadra con los totales de SmartGob (vea la hoja REVISAR del Excel 3)."
            cambios = r.get("cambios") or []
            if r.get("antes"):
                t += (f"\n   Desde la vez anterior ({r['antes']}): {len(cambios)} cambios." if cambios else
                      f"\n   Desde la vez anterior ({r['antes']}): sin cambios.")
                t += "".join(f"\n   · {c}" for c in cambios[:6])
                if len(cambios) > 6:
                    t += f"\n   ... y {len(cambios) - 6} más (en «Cambios {anio} ....txt», carpeta SmartGob)."
            lineas.append(t)
        else:
            lineas.append(f"{anio}: quedó a medias ({r.get('partidas', 0)} partidas bajadas). Se siguen usando los "
                          "datos de la vez anterior. Vuelva a pulsar «Actualizar SmartGob»: sigue donde se quedó.")
        for f in (r.get("fallaron") or [])[:5]:
            lineas.append(f"   ✗ {f}")
    for f in res.get("faltan") or []:
        if not any(f in x for x in lineas):
            lineas.append(f"✗ {f}")
    if not lineas:
        lineas.append("No se bajó nada.")
    try:
        hay = sorted(x.stem for x in smartgob.carpeta_finanzas().glob("*.xls*"))
    except Exception:  # noqa: BLE001
        hay = []
    if hay:
        lineas.append(f"\nInformación financiera guardada: {len(hay)} reportes ({', '.join(hay[:8])}"
                      f"{'...' if len(hay) > 8 else ''}). Ábrala con «Excel de finanzas».")
    lineas.append("\nSiguiente: Paso 3 · «Pagos por obra» para revisar, o Paso 4 · «Excel 3».")
    return "\n".join(lineas)


def diagnostico(silencioso: bool) -> int:
    """Se prueba con Excel FICTICIOS (nunca datos reales)."""
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    d = dg.prueba("Crear Excel ficticios", lambda: ficticio.todo(tmp))
    p = dg.prueba("Leer y cruzar", lambda: nucleo.cargar(None, d["parroquias"], d["contratos"], d["sercop"]))
    dg.prueba("Obra con proceso SERCOP", lambda: bool(p) and any(r["sercop_desc"] for r in p.filas))
    dg.prueba("Proceso fuera de la matriz", lambda: bool(p) and len(p.no_en_matriz) == 1)
    dg.prueba("Vista de la hoja", lambda: vista_excel.cargar_hoja(d["parroquias"], "PRUEBA NORTE").filas > 0)
    dg.prueba("Exportar copias", lambda: len(nucleo.exportar_todo(p, tmp / "Exportados")) == 2)
    dg.prueba("Reparar (copia)", lambda: nucleo.aplicar_reparacion(p, tmp / "Reparados", {}, recalcular=lambda r: True)
              is not None)

    def tablero():
        import urllib.request
        assert (servidor.carpeta_web() / "index.html").exists(), "falta la página del tablero"
        s = servidor.Servidor()
        try:
            s.estado.poner(p)
            base = f"http://127.0.0.1:{s.http.server_address[1]}"
            with urllib.request.urlopen(base + "/", timeout=10) as r:
                assert b"Matriz PP" in r.read()
            req = urllib.request.Request(base + "/api/datos", headers={"X-Clave": s.clave})
            with urllib.request.urlopen(req, timeout=10) as r:
                return f"{len(json.loads(r.read())['obras'])} obras en el tablero"
        finally:
            s.apagar()
    dg.prueba("Tablero en el navegador", tablero)
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
