"""Pantalla de Matriz PP: a la izquierda la vista clara (obras, resumen, SERCOP, errores) y a la derecha la
matriz de la parroquia tal como se ve en el Excel (sus colores, celdas combinadas y anchos).
Todo lo pesado va en segundo plano y el cierre es completo (VentanaBase)."""
from __future__ import annotations

import datetime as dt
import json
import threading
import tempfile
from pathlib import Path

from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (QAbstractItemView, QComboBox, QFileDialog, QGridLayout, QHBoxLayout, QInputDialog,
                               QLabel, QLineEdit, QListWidget, QSplitter, QTableWidget, QTableWidgetItem,
                               QTabWidget, QTextEdit, QVBoxLayout, QWidget)

from piezas import cierre, rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, ficticio, nucleo, sercop, servidor, vista_excel  # noqa: F401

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


# Las tablas son "papel": fondo blanco y letra negra aunque Windows esté en tema oscuro.
ESTILO_TABLA = ("QTableWidget, QListWidget, QTextEdit { background: #FFFFFF; color: #000000; "
                "gridline-color: #D0D0D0; selection-background-color: #2F75B5; selection-color: #FFFFFF; }"
                "QTableWidget QTableCornerButton::section { background: #E7E6E6; }"
                "QHeaderView::section { background: #E7E6E6; color: #000000; border: 1px solid #C8C8C8; "
                "padding: 2px; }")


def _celda(texto, fondo: str | None = None, derecha: bool = False, letra: str | None = None) -> QTableWidgetItem:
    it = QTableWidgetItem("" if texto is None else str(texto))
    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
    fondo = (fondo or "FFFFFF").lstrip("#")
    it.setBackground(QColor("#" + fondo))
    # la letra que trae el Excel se respeta si se lee bien sobre su fondo; si no, se elige una que contraste
    base = letra_para(fondo)
    if letra and letra_para(letra) != base:
        it.setForeground(QBrush(QColor("#" + letra)))
    else:
        it.setForeground(QBrush(QColor("#" + base)))
    if derecha:
        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    return it


class _Puente(QObject):
    """Lleva el proyecto recargado desde el hilo del tablero a la ventana (Qt solo se toca en su hilo)."""
    recargado = Signal(object)


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, ancho=1500, alto=900)
        self.proy: nucleo.Proyecto | None = None
        self.hojas_cache: dict[str, vista_excel.Hoja] = {}
        self.visibles: list[dict] = []
        self.aj = leer_ajustes()

        # --- archivos
        caja = QGridLayout()
        self.campos = {}
        for i, (clave, texto) in enumerate([("parroquias", "Matriz por parroquias (PARROQUIAS_AVANCE):"),
                                             ("contratos", "Contratos y convenios (opcional):"),
                                             ("fi", "Formatos de inversión FI (opcional, varios):"),
                                             ("sercop", "Procesos del SERCOP:")]):
            caja.addWidget(QLabel(texto), i, 0)
            campo = QLineEdit(self._texto_ruta(clave))
            campo.setReadOnly(True)
            caja.addWidget(campo, i, 1)
            self.campos[clave] = campo
            b = self.boton("Elegir...", lambda _=False, k=clave: self.elegir(k))
            caja.addWidget(b, i, 2)
        self.cuerpo.addLayout(caja)

        acciones = QHBoxLayout()
        self.servidor = servidor.Servidor()
        self.servidor.estado.al_exportar = self._exportar_desde_tablero
        self.servidor.estado.al_reparar = self._reparar_desde_tablero
        self.puente = _Puente()
        self.puente.recargado.connect(self._al_recargar)
        cierre.al_cerrar(self.servidor.apagar)
        self._tablero_abierto = False
        self.boton("Cargar y cruzar", self.cargar, acciones, "Lee los Excel y los cruza con contratos y SERCOP")
        b = self.boton("Abrir tablero", self.abrir_tablero, acciones,
                       "Abre la vista bonita en su navegador (Edge, Chrome, Firefox...): tablero, fichas y Excel al lado")
        b.setStyleSheet("QPushButton { background: #2563eb; color: white; font-weight: bold; padding: 6px 16px; "
                        "border-radius: 6px; } QPushButton:hover { background: #1d4ed8; }")
        self.boton("Reparar Excel...", lambda: self.abrir_tablero("/reparar"), acciones,
                   "Revisa fórmulas y totales, y crea una COPIA reparada (su Excel no se toca)")
        self.boton("Actualizar SERCOP...", self.actualizar_sercop, acciones,
                   "Baja de la API pública del SERCOP los procesos de los años que elija (tarda)")
        self.b_detener = self.boton("Detener SERCOP", self.detener_sercop, acciones,
                                    "Deja de consultar el SERCOP y guarda lo ya bajado (luego sigue desde ahí)")
        self.b_detener.setEnabled(False)
        self.alto_sercop = threading.Event()
        self.boton("Exportar Excel", self.exportar, acciones,
                   "Copia de su matriz con el mismo formato + notas del SERCOP + hojas nuevas al final")
        self.boton("Abrir carpeta", lambda: self.abrir(rutas.carpeta_trabajo()), acciones)
        acciones.addStretch(1)
        self.cuerpo.addLayout(acciones)

        # --- filtros
        filtros = QHBoxLayout()
        self.f_parroquia, self.f_anio, self.f_ver = QComboBox(), QComboBox(), QComboBox()
        self.f_ver.addItems(VER)
        self.f_buscar = QLineEdit()
        self.f_buscar.setPlaceholderText("Buscar barrio, obra, contrato o proceso...")
        for etiqueta, w in (("Parroquia:", self.f_parroquia), ("Año:", self.f_anio), ("Ver:", self.f_ver)):
            filtros.addWidget(QLabel(etiqueta))
            filtros.addWidget(w)
        filtros.addWidget(self.f_buscar, 1)
        self.f_parroquia.currentIndexChanged.connect(self.cambio_parroquia)
        self.f_anio.currentIndexChanged.connect(self.llenar_obras)
        self.f_ver.currentIndexChanged.connect(self.llenar_obras)
        self.f_buscar.textChanged.connect(self.llenar_obras)
        self.cuerpo.addLayout(filtros)

        # --- izquierda: vista clara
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
        self.detalle.setMaximumHeight(170)
        self.cuenta = QLabel("Elija los archivos y pulse «Cargar y cruzar».")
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

        # --- derecha: la matriz como en Excel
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

        for w in (self.tabla, self.detalle, self.t_resumen, self.t_sercop, self.t_fi, self.l_errores, self.matriz):
            w.setStyleSheet(ESTILO_TABLA)

        div = QSplitter(Qt.Horizontal)
        div.addWidget(self.pestanas)
        div.addWidget(der)
        div.setSizes([820, 680])
        self.cuerpo.addWidget(div, 1)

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

    def _ruta(self, clave: str):
        t = self.campos[clave].text().strip()
        if not t:
            return [] if clave == "fi" else None
        if clave == "fi":
            return [x.strip() for x in t.split(";") if x.strip() and Path(x.strip()).exists()]
        return t if Path(t).exists() else None

    # ------------------------------------------------------------------ cargar
    def cargar(self):
        par = self._ruta("parroquias")
        if not par:
            return self.aviso("Elija primero el Excel de la matriz por parroquias (PARROQUIAS_AVANCE).")
        self.hojas_cache.clear()
        self.en_segundo_plano(nucleo.cargar, par, self._ruta("contratos"), self._ruta("sercop"), self._ruta("fi"),
                              al_terminar=self.mostrar)

    def abrir_tablero(self, ir: str = ""):
        self._tablero_abierto = True
        servidor.abrir_en_navegador(self.servidor.direccion + (f"&ir={ir}" if ir else ""))

    def _exportar_desde_tablero(self):
        """La llama el tablero (desde el hilo del servidor): exporta todas las matrices y abre la carpeta."""
        hechos = nucleo.exportar_todo(self.servidor.estado.proyecto, rutas.carpeta_trabajo() / "Exportados")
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
        self.llenar_resumen()
        self.llenar_obras()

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
        try:
            self.servidor.estado.poner(p)
        except Exception as e:  # noqa: BLE001
            self.error(f"No se pudo preparar el tablero: {e}")
        if not self._tablero_abierto:
            self.abrir_tablero()
        for combo, items in ((self.f_parroquia, ["Todas"] + p.parroquias()),
                             (self.f_anio, ["Todos"] + [str(a) for a in p.anios()])):
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(items)
            combo.blockSignals(False)
        self.llenar_resumen()
        self.llenar_obras()
        aviso = [] if p.ruta_sercop else ["No hay lista del SERCOP: use «Actualizar SERCOP...» o elija un "
                                          "procesos_sercop.csv."]
        if p.avisos:
            aviso += p.avisos
        if aviso:
            self.aviso("\n".join(aviso))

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
            it = _celda(cel.texto, cel.fondo, cel.derecha, cel.letra)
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
        if not self.pregunta(f"Se consultará la API pública del SERCOP para {desde}–{hasta}. La primera vez puede "
                             "tardar más de una hora (lo ya bajado se guarda y no se repite). Puede seguir usando la "
                             "computadora. ¿Empezar?"):
            return
        self.alto_sercop.clear()
        self.b_detener.setEnabled(True)
        self.b_detener.setText("Detener SERCOP")
        self.en_segundo_plano(sercop.actualizar, carpeta_sercop(), desde, hasta, detener=self.alto_sercop.is_set,
                              al_terminar=self._sercop_listo, al_fallar=self._sercop_fallo)

    def detener_sercop(self):
        self.alto_sercop.set()
        self.b_detener.setEnabled(False)
        self.b_detener.setText("Deteniendo...")

    def _sercop_fallo(self, mensaje: str):
        self.b_detener.setEnabled(False)
        self.b_detener.setText("Detener SERCOP")
        self.error(mensaje)

    def _sercop_listo(self, res: dict):
        self.b_detener.setEnabled(False)
        self.b_detener.setText("Detener SERCOP")
        self.aj["sercop"] = str(res["ruta"])
        guardar_ajustes(self.aj)
        self.campos["sercop"].setText(str(res["ruta"]))
        extra = f" {res['errores']} consultas no respondieron (vuelva a pulsar para reintentarlas)." \
            if res["errores"] else ""
        if res.get("detenido"):
            self.aviso(f"Búsqueda detenida. Se guardaron {res['procesos']} procesos (todo lo bajado hasta ahora).\n"
                       "La próxima vez que pulse «Actualizar SERCOP...» sigue desde donde quedó.\n"
                       "Ya puede pulsar «Cargar y cruzar».")
        else:
            self.aviso(f"Listo: {res['procesos']} procesos guardados.{extra}\nAhora pulse «Cargar y cruzar».")

    def exportar(self):
        if not self.proy:
            return self.aviso("Primero pulse «Cargar y cruzar».")
        proy = self.proy
        carpeta = rutas.carpeta_trabajo() / "Exportados"
        self.en_segundo_plano(lambda t: nucleo.exportar_todo(proy, carpeta),
                              al_terminar=lambda hechos: self.abrir(carpeta))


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
