"""Pantalla: el informe a la izquierda, la matriz a la derecha llenándose celda por celda.
Verde = tal cual del informe, amarillo = revisar, rojo = falta, azul = corregido por usted."""
from __future__ import annotations

import datetime as dt
import html
import json
import tempfile
from pathlib import Path

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QBrush, QColor, QTextCharFormat, QTextCursor, QTextDocument
from PySide6.QtWidgets import (QAbstractItemView, QStyledItemDelegate, QCheckBox, QComboBox, QFileDialog, QHBoxLayout, QLabel,
                               QLineEdit, QListWidget, QListWidgetItem, QPlainTextEdit, QSplitter, QTabWidget,
                               QTableWidget, QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, lector, matriz, nucleo, revision  # noqa: F401

rutas.NOMBRE = NOMBRE
COLORES = {"ok": vq.VERDE, "revisar": vq.AMARILLO, "falta": vq.ROJO, "corregido": vq.AZUL,
           "difiere": QColor("#" + matriz.LILA), "matriz": QColor("#F2F2F2"), "vacio": QColor("#FFFFFF")}
EXPLICA = {"ok": "Tal cual del informe", "revisar": "Revisar", "falta": "Falta: el informe no lo trae",
           "corregido": "Corregido por usted", "vacio": "Vacío",
           "difiere": "Lo que pusieron en la matriz no coincide con el informe",
           "matriz": "Así está en su matriz (coincide o no se pudo comparar)"}
FILTRO = "Informes y anexos (*.docx *.pdf *.doc *.xlsx *.jpg *.jpeg *.png)"


def _ajustes_ruta() -> Path:
    return rutas.carpeta_datos() / "ajustes.json"


def leer_ajustes() -> dict:
    try:
        return json.loads(_ajustes_ruta().read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def informe_html(inf: lector.Informe) -> str:
    """El informe leído, por secciones, para mostrarlo a la izquierda."""
    h = [f"<h3>{html.escape(inf.nombre)}</h3>"]
    if inf.error:
        h.append(f"<p style='color:#C00000'><b>{html.escape(inf.error)}</b></p>")
    for clave, elementos in inf.secciones.items():
        if clave != "_inicio":
            h.append(f"<h4 style='background:#1F4E78;color:white'>&nbsp;{lector.TITULOS.get(clave, clave)}</h4>")
        for e in elementos:
            if e.tipo == "p":
                h.append("<p>" + html.escape(e.texto).replace("\n", "<br>") + "</p>")
            else:
                h.append("<table border='1' cellspacing='0' cellpadding='3' width='100%'>")
                for fila in e.filas:
                    h.append("<tr>" + "".join(f"<td>{html.escape(c or '')}</td>" for c in fila) + "</tr>")
                h.append("</table><br>")
    return "".join(h)


CRITERIOS = ("Cumplida: atendida con evidencia.\n"
             "Parcial: avances verificables, pero no completada.\n"
             "Pendiente: sin ejecución o sin respaldo suficiente.\n"
             "No aplica: inaplicable en el período, con justificación documentada.")


class ListaEstado(QStyledItemDelegate):
    """En la columna ESTADO se elige de la lista, igual que en el Excel."""

    def createEditor(self, padre, opcion, indice):
        c = QComboBox(padre)
        c.addItems(nucleo.ESTADOS)
        c.setToolTip(CRITERIOS)
        return c

    def setEditorData(self, editor, indice):
        actual = indice.data() or ""
        editor.setCurrentIndex(nucleo.ESTADOS.index(actual) if actual in nucleo.ESTADOS else -1)
        editor.showPopup()

    def setModelData(self, editor, modelo, indice):
        if editor.currentText():
            modelo.setData(indice, editor.currentText())


class Ventana(vq.VentanaBase):
    CARGAR_AL_ABRIR = True          # al abrir una matriz, cargar solos sus informes (las pruebas lo apagan)

    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1400, 860)
        self.ajustes = leer_ajustes()
        self.ruta_matriz: Path | None = None
        self.resultados: list[nucleo.Resultado] = []
        self.guardados: set[int] = set()
        self.actual = -1
        self.cola: list[tuple[int, int]] = []
        self._pintando = False
        self.setAcceptDrops(True)

        # --- fila 1: la matriz
        f1 = QHBoxLayout()
        f1.addWidget(QLabel("<b>Su matriz (ahí se guarda todo):</b>"))
        self.boton("Crear matriz nueva...", self.crear_matriz, f1, "Parte 1: una matriz vacía lista para llenar")
        self.boton("Abrir matriz...", self.elegir_matriz, f1, "La matriz Excel donde se agregan las filas")
        self.lbl_matriz = QLabel("(ninguna)")
        f1.addWidget(self.lbl_matriz, 1)
        self.boton("Revisar mi matriz", self.revisar_matriz, f1,
                   "Marca lo que está mal o falta en las filas que ya tiene la matriz (llenadas a mano o no)")
        self.boton("Ver en Excel", self.ver_excel, f1)
        f1.addWidget(QLabel("Técnico que ingresa:"))
        self.tecnico = QLineEdit(self.ajustes.get("tecnico", ""))
        self.tecnico.setPlaceholderText("Su nombre")
        self.tecnico.setMaximumWidth(220)
        self.tecnico.editingFinished.connect(self._tecnico_cambiado)
        f1.addWidget(self.tecnico)
        self.cuerpo.addLayout(f1)

        # --- fila 2: informes
        f2 = QHBoxLayout()
        f2.addWidget(QLabel("<b>Informes:</b>"))
        self.boton("Agregar informes (Word o PDF)...", self.elegir_informes, f2,
                   "También puede arrastrarlos a esta ventana")
        self.boton("Quitar el informe", self.quitar_informe, f2)
        self.boton("Buscar los informes de la matriz...", self.buscar_informes_matriz, f2,
                   "Elija la carpeta donde están los informes con los que se llenó la matriz: "
                   "se cargan los que coinciden con sus filas y se compara cada una")
        self.ver_llenado = QCheckBox("Ver cómo se llena")
        self.ver_llenado.setChecked(self.ajustes.get("ver_llenado", True))
        f2.addWidget(self.ver_llenado)
        f2.addStretch(1)
        self.boton("✓ Marcar como revisado", self.marcar_revisado, f2,
                   "Las celdas seleccionadas quedan en verde (puede seleccionar varias)")
        self.btn_guardar = self.boton("Guardar en la matriz", self.guardar, f2)
        self.btn_guardar.setStyleSheet("font-weight:bold; padding:4px 14px")
        self.cuerpo.addLayout(f2)

        leyenda = QLabel("<span style='background:#E2EFDA'>&nbsp;verde: tal cual del informe&nbsp;</span> "
                         "<span style='background:#FFF2CC'>&nbsp;amarillo: revisar&nbsp;</span> "
                         "<span style='background:#F8CBAD'>&nbsp;rojo: falta&nbsp;</span> "
                         "<span style='background:#DDEBF7'>&nbsp;azul: corregido por usted&nbsp;</span> "
                         "<span style='background:#E4DFEC'>&nbsp;lila: en la matriz dice otra cosa que el informe&nbsp;</span>"
                         " &nbsp; Haga clic en una celda para ver de dónde salió; doble clic para corregirla.")
        self.cuerpo.addWidget(leyenda)

        # --- izquierda: lista de informes + informe
        izq = QWidget()
        li = QVBoxLayout(izq)
        li.setContentsMargins(0, 0, 0, 0)
        self.lista = QListWidget()
        self.lista.setMaximumHeight(80)
        self.lista.currentRowChanged.connect(self.mostrar_informe)
        li.addWidget(self.lista)
        self.vista = QTextEdit()
        self.vista.setReadOnly(True)
        li.addWidget(self.vista, 1)

        # --- derecha: tabla + detalle
        der = QWidget()
        ld = QVBoxLayout(der)
        ld.setContentsMargins(0, 0, 0, 0)
        self.tabla = QTableWidget(0, len(nucleo.COLUMNAS))
        self.tabla.setHorizontalHeaderLabels([f"{c[0]}\n{c[2]}" for c in nucleo.COLUMNAS])
        col_estado = nucleo.CLAVES.index("estado")
        self._lista_estado = ListaEstado(self.tabla)
        self.tabla.setItemDelegateForColumn(col_estado, self._lista_estado)
        self.tabla.horizontalHeaderItem(col_estado).setToolTip("Elija de la lista:\n" + CRITERIOS)
        self.tabla.setWordWrap(True)
        self.tabla.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        for i, c in enumerate(nucleo.COLUMNAS):
            self.tabla.setColumnWidth(i, 40 if c[1] == "n" else 95 if c[1] in nucleo.FECHAS or c[1] == "estado"
                                      else 180)
        self.tabla.verticalHeader().setDefaultSectionSize(80)
        self.tabla.currentCellChanged.connect(lambda r, c, *_: self.mostrar_celda(r, c))
        self.tabla.itemChanged.connect(self.celda_editada)
        self.lbl_modo = QLabel("")
        self.lbl_modo.setWordWrap(True)
        ld.addWidget(self.lbl_modo)
        self._vista_matriz: list | None = None    # filas tal como están en la matriz (informe ya guardado)
        self.editadas: set = set()                # (fila, columna) cambiadas a mano en la matriz
        self._respaldadas: set = set()            # matrices a las que ya se les hizo respaldo
        ld.addWidget(self.tabla, 3)

        det = QHBoxLayout()
        self.lbl_celda = QLabel("")
        self.lbl_celda.setWordWrap(True)
        self.lbl_celda.setMinimumWidth(260)
        self.lbl_celda.setMaximumWidth(320)
        det.addWidget(self.lbl_celda)
        self.editor = QPlainTextEdit()
        self.editor.setMaximumHeight(110)
        det.addWidget(self.editor, 1)
        self.combo_estado = QComboBox()
        self.combo_estado.addItems([""] + nucleo.ESTADOS)
        self.combo_estado.setVisible(False)
        self.combo_estado.setToolTip(CRITERIOS)
        self.combo_estado.activated.connect(lambda _i: self.aplicar_editor())
        det.addWidget(self.combo_estado)
        botones = QVBoxLayout()
        b = self.boton("Aplicar cambio", self.aplicar_editor)
        botones.addWidget(b)
        b2 = self.boton("✓ Está bien", self.marcar_revisado)
        botones.addWidget(b2)
        det.addLayout(botones)
        ld.addLayout(det, 0)

        # --- pestaña 2: toda la matriz, tal como quedará al guardar
        toda = QWidget()
        lt = QVBoxLayout(toda)
        lt.setContentsMargins(0, 0, 0, 0)
        cab = QHBoxLayout()
        self.lbl_toda = QLabel("")
        self.lbl_toda.setWordWrap(True)
        cab.addWidget(self.lbl_toda, 1)
        self.btn_detalle = self.boton("Ver detalle por informe ▾", self._ver_detalle, cab,
                                      "Lo que se encontró al comparar cada informe con la matriz")
        self.btn_detalle.setVisible(False)
        lt.addLayout(cab)
        self.detalle_toda = QTextEdit()
        self.detalle_toda.setReadOnly(True)
        self.detalle_toda.setMaximumHeight(150)
        self.detalle_toda.setVisible(False)
        lt.addWidget(self.detalle_toda)
        self.tabla_toda = QTableWidget(0, len(nucleo.COLUMNAS))
        self.tabla_toda.setHorizontalHeaderLabels([f"{c[0]}\n{c[2]}" for c in nucleo.COLUMNAS])
        self.tabla_toda.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabla_toda.setWordWrap(True)
        for i, c in enumerate(nucleo.COLUMNAS):
            self.tabla_toda.setColumnWidth(i, 40 if c[1] == "n" else 95 if c[1] in nucleo.FECHAS or c[1] == "estado"
                                           else 170)
        self.tabla_toda.verticalHeader().setDefaultSectionSize(60)
        self.tabla_toda.currentCellChanged.connect(lambda r, c, *_: (self._nota_toda(r, c),
                                                                    self._botones_sugerencia()))
        lt.addWidget(self.tabla_toda, 1)
        sug = QHBoxLayout()
        sug.addWidget(QLabel("<b>Sugerencias:</b>"))
        self.boton("◀ Anterior", lambda: self.ir_sugerencia(-1), sug)
        self.boton("Siguiente ▶", lambda: self.ir_sugerencia(1), sug, "Va a la próxima celda marcada")
        self.btn_usar = self.boton("✓ Usar lo del informe", self.usar_sugerencia, sug,
                                   "Cambia esa celda en su matriz por lo que dice el informe (antes guarda un respaldo)")
        self.btn_usar_col = self.boton("✓ … en toda la columna", self.usar_sugerencia_columna, sug,
                                       "Usa lo del informe en TODAS las celdas marcadas de esta columna "
                                       "(por ejemplo, todos los Resultados). Antes guarda un respaldo.")
        self.btn_dejar = self.boton("Dejar como está", self.dejar_sugerencia, sug,
                                    "Lo que pusieron está bien: no se cambia y se pasa a la siguiente")
        self.txt_propio = QLineEdit()
        self.txt_propio.setPlaceholderText("o escriba el valor correcto (ej. memorando o fecha)")
        self.txt_propio.setMinimumWidth(220)
        self.txt_propio.returnPressed.connect(self.poner_propio)
        sug.addWidget(self.txt_propio, 1)
        self.btn_propio = self.boton("Poner esto", self.poner_propio, sug,
                                     "Escribe en esa celda de su matriz lo que puso aquí (antes guarda un respaldo)")
        self.lbl_sug = QLabel("")
        sug.addWidget(self.lbl_sug)
        lt.addLayout(sug)
        abajo_t = QHBoxLayout()
        self.lbl_nota_toda = QLabel("")
        self.lbl_nota_toda.setWordWrap(True)
        abajo_t.addWidget(self.lbl_nota_toda, 1)
        self.btn_copia_rev = self.boton("Guardar la revisión en una copia del Excel", self.guardar_revision, abajo_t,
                                        "Su matriz no se toca: se crea otra con las celdas marcadas y comentarios")
        self.btn_copia_rev.setEnabled(False)
        lt.addLayout(abajo_t)
        self.revision: dict = {}
        self.sugerencias: dict = {}       # (fila de Excel, columna) -> lo que dice el informe
        self.dejadas: set = set()         # sugerencias que el usuario decidió no aplicar
        self.resumen_comparacion: list[str] = []
        self.origen: dict = {}            # fila de Excel -> (informe, fila del informe)
        self.mapa_toda: list = []         # fila de la tabla -> (fila de Excel, informe, fila del informe)

        self.pestanas = QTabWidget()
        self.pestanas.addTab(der, "1. Revisar el informe")
        self.pestanas.addTab(toda, "2. Toda mi matriz (vista previa)")
        self.pestanas.currentChanged.connect(lambda i: i == 1 and self.pintar_toda())

        sp = QSplitter(Qt.Orientation.Horizontal)
        sp.addWidget(izq)
        sp.addWidget(self.pestanas)
        sp.setSizes([480, 920])
        self.cuerpo.addWidget(sp, 1)

        self.timer = QTimer(self)
        self.timer.timeout.connect(self._paso_llenado)
        ultima = self.ajustes.get("matriz")
        if ultima and Path(ultima).exists():
            self.usar_matriz(Path(ultima))

    # ------------------------------------------------------------- ajustes
    def guardar_estado(self) -> None:
        self.ajustes.update({"tecnico": self.tecnico.text().strip(), "ver_llenado": self.ver_llenado.isChecked(),
                             "matriz": str(self.ruta_matriz) if self.ruta_matriz else ""})
        _ajustes_ruta().write_text(json.dumps(self.ajustes, ensure_ascii=False, indent=1), encoding="utf-8")

    def _tecnico_cambiado(self):
        t = self.tecnico.text().strip()
        for i, r in enumerate(self.resultados):
            if i in self.guardados:
                continue
            for f in r.filas:
                f["tecnico"] = nucleo.Celda(t, "ok" if t else "vacio", "", "")
        self.pintar_tabla()
        self.guardar_estado()

    # ------------------------------------------------------------- matriz
    def crear_matriz(self):
        sugerido = rutas.carpeta_trabajo() / f"MATRIZ_MONITOREO_CUMPLIMIENTO_ORDENANZAS {dt.date.today():%Y-%m-%d}.xlsx"
        ruta, _ = QFileDialog.getSaveFileName(self, "Crear matriz nueva", str(sugerido), "Excel (*.xlsx)")
        if not ruta:
            return
        try:
            self.usar_matriz(matriz.crear(ruta))
        except PermissionError:
            return self.error("No se pudo crear: ese archivo está abierto en Excel.")
        self.aviso("Matriz creada. Ahora agregue los informes para llenarla.")

    def elegir_matriz(self):
        inicio = str(self.ruta_matriz.parent if self.ruta_matriz else rutas.carpeta_trabajo())
        ruta, _ = QFileDialog.getOpenFileName(self, "Abrir matriz", inicio, "Excel (*.xlsx)")
        if ruta:
            self.usar_matriz(Path(ruta))

    def usar_matriz(self, ruta: Path, cargar_informes: bool = True):
        try:
            i = matriz.info(ruta)
        except Exception as e:  # noqa: BLE001
            return self.error(f"No se pudo abrir la matriz:\n{e}")
        otra = self.ruta_matriz != ruta
        self.ruta_matriz = ruta
        if otra:
            self.dejadas = set()
        if cargar_informes and (otra or not self.guardados) and self.CARGAR_AL_ABRIR:
            # Los informes de la matriz anterior (ya guardados) se sacan; los nuevos sin guardar se quedan
            for k in sorted(self.guardados, reverse=True):
                self._sacar(k)
            if i.usadas:
                self.estado.setText("Buscando los informes con los que se trabajó esta matriz...")
                self.en_segundo_plano(revision.cargar_de_matriz, ruta, self.tecnico.text().strip(),
                                      al_terminar=self._informes_de_la_matriz)
        self.revision = {}
        if hasattr(self, "btn_copia_rev"):
            self.btn_copia_rev.setEnabled(False)
        self.lbl_matriz.setText(f"{ruta.name}  —  {i.usadas} filas usadas, {i.libres} libres"
                                " (si se acaban, se agregan solas)")
        self.guardar_estado()
        if getattr(self, "resultados", None):
            avisos = self._marcar_ya_en_matriz()
            self._rotular_lista()
            if avisos:
                self.estado.setText(" · ".join(avisos)[:300])

    def ver_excel(self):
        if self.ruta_matriz:
            self.abrir(self.ruta_matriz)

    # ------------------------------------------------------------- informes
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        rutas_ = [u.toLocalFile() for u in e.mimeData().urls()]
        rutas_ = [r for r in rutas_ if Path(r).suffix.lower() in (".docx", ".pdf", ".doc", ".xlsx", ".jpg", ".jpeg", ".png")]
        if rutas_:
            self.cargar(rutas_)

    def elegir_informes(self):
        rutas_, _ = QFileDialog.getOpenFileNames(self, "Elegir informes", str(rutas.documentos()), FILTRO)
        if rutas_:
            self.cargar(rutas_)

    def cargar(self, rutas_: list[str]):
        self.en_segundo_plano(nucleo.procesar, rutas_, self.tecnico.text().strip(), al_terminar=self._cargados)

    def _cargados(self, resultados: list[nucleo.Resultado]):
        primero = len(self.resultados)
        for r in resultados:
            for j, otro in enumerate(self.resultados):
                if j in self.guardados:
                    continue          # ya guardado: eso lo avisa «ya está en la matriz»
                if otro.filas and r.filas and not otro.repetido_de and revision.mismo_informe(r, otro):
                    r.repetido_de = otro.nombre
                    r.filas = []
                    break
            self.resultados.append(r)
            it = QListWidgetItem()
            self.lista.addItem(it)
        avisos = nucleo.asignar_anexos([r for i, r in enumerate(self.resultados)
                                        if i not in self.guardados and not r.repetido_de])
        avisos += [f"«{r.nombre}» está repetido (ya cargado como «{r.repetido_de}»): no se agrega dos veces."
                   for r in resultados if r.repetido_de]
        avisos += self._marcar_ya_en_matriz()
        if avisos:
            self.estado.setText(" · ".join(avisos)[:300])
        self._rotular_lista()
        if self.actual >= 0:
            self.pintar_tabla()
        informes = [primero + k for k, r in enumerate(resultados) if r.filas]
        if informes:
            primero = informes[0]
        if resultados:
            self.lista.setCurrentRow(primero)
            self.mostrar_informe(primero, animar=self.ver_llenado.isChecked())

    def _rotular_lista(self):
        for i, r in enumerate(self.resultados):
            it = self.lista.item(i)
            c = r.contar()
            if i in self.guardados:
                donde = (f"en la matriz, filas {r.ya_en_matriz[0]} a {r.ya_en_matriz[-1]}" if r.ya_en_matriz
                         else "guardado")
                txt, color = f"✓ {donde} — {r.nombre}", vq.GRIS
            elif r.repetido_de:
                txt, color = f"↺ {r.nombre}: repetido, ya está cargado como «{r.repetido_de}» (no se agrega)", vq.GRIS
            elif r.ya_en_matriz:
                txt = (f"⚠ {r.nombre}: YA ESTÁ en la matriz (filas {r.ya_en_matriz[0]} a {r.ya_en_matriz[-1]}) — "
                       "al guardar se pregunta si reemplazar")
                color = QColor("#F4B183")
            elif r.anexo_de:
                txt, color = f"📎 {r.nombre}: anexo de «{r.anexo_de}» (va en su columna Anexos)", vq.GRIS
            elif r.avisos and not r.filas:
                txt, color = f"✗ {r.nombre}: {r.avisos[0]}", vq.ROJO
            else:
                txt = (f"{r.nombre} — {len(r.filas)} filas · {c['revisar']} por revisar · {c['falta']} faltan")
                color = vq.AMARILLO if (c["revisar"] or c["falta"]) else vq.VERDE
            it.setText(txt)
            it.setBackground(QBrush(color))

    def _sacar(self, i: int):
        self.timer.stop()
        self.resultados.pop(i)
        self.guardados = {g - (g > i) for g in self.guardados if g != i}
        self.lista.takeItem(i)
        self.actual = -1

    def quitar_informe(self):
        i = self.lista.currentRow()
        if i < 0:
            return
        self._sacar(i)
        self.mostrar_informe(self.lista.currentRow())

    def buscar_informes_matriz(self):
        if self.ruta_matriz is None:
            return self.aviso("Primero abra la matriz (arriba, «Abrir matriz...»).")
        carpeta = QFileDialog.getExistingDirectory(self, "¿Dónde están los informes de esta matriz?",
                                                   str(self.ruta_matriz.parent))
        if not carpeta:
            return
        self.estado.setText("Buscando en esa carpeta los informes que están en la matriz...")
        self.en_segundo_plano(revision.cargar_de_matriz, self.ruta_matriz, self.tecnico.text().strip(), carpeta,
                              al_terminar=self._informes_de_la_matriz)

    def _informes_de_la_matriz(self, datos):
        """Al abrir la matriz: aparecen solos los informes con los que se trabajó y se compara cada fila."""
        suyos, faltan, otros, revisados = datos
        ya = {str(r.informe.ruta) for r in self.resultados}
        for r in suyos:
            if str(r.informe.ruta) in ya:
                continue
            self.resultados.append(r)
            self.guardados.add(len(self.resultados) - 1)
            self.lista.addItem(QListWidgetItem())
        self._rotular_lista()
        partes = []
        if suyos:
            partes.append(f"Abrí su matriz con sus {len(suyos)} informes (a la izquierda).")
        if faltan:
            partes.append(f"No encuentro {len(faltan)}: {', '.join(faltan[:3])}{'…' if len(faltan) > 3 else ''} "
                          "(¿se movieron? agréguelos con «Agregar informes»).")
        if otros:
            partes.append(f"Hay {otros} informes más que todavía no están en la matriz.")
        if not suyos and not self.guardados:
            partes.append(f"No encontré los informes de esta matriz (revisé {revisados} archivos"
                          + (", pero ninguno coincide con sus filas" if revisados else "") + "). "
                          "Use «Buscar los informes de la matriz...» y elija la carpeta donde los tiene.")
        if suyos:
            self.revisar_matriz(silencioso=True)
            dif = revision.contar_difieren(self.revision)
            partes.append(f"{dif} celdas en lila: lo que pusieron no coincide con el informe (clic para ver qué dice)."
                          if dif else "Todo coincide con los informes ✓")
            if self.lista.currentRow() < 0:
                self.lista.setCurrentRow(0)
            self.actual = -1
            self.mostrar_informe(self.lista.currentRow())    # pestaña 1: lo que está en la matriz, con colores
            self.ir_sugerencia(1)                      # directo a la primera cosa que mirar
        if partes:
            self.estado.setText(" ".join(partes))

    def mostrar_informe(self, i: int, animar: bool = False):
        if i == self.actual and not animar:
            return
        self.timer.stop()
        self.actual = i
        if i < 0 or i >= len(self.resultados):
            self.vista.clear()
            self.tabla.setRowCount(0)
            return
        r = self.resultados[i]
        self.vista.setHtml(informe_html(r.informe))
        if animar and r.filas:
            self._pintando = True
            self.tabla.setRowCount(len(r.filas))
            self.tabla.clearContents()
            self._pintando = False
            self.cola = [(fi, ci) for fi in range(len(r.filas)) for ci, c in enumerate(nucleo.COLUMNAS)
                         if c[1] != "n" and (fi == 0 or not c[3])]
            self.timer.start(45)
        else:
            self.pintar_tabla()

    def _paso_llenado(self):
        if not self.cola:
            self.timer.stop()
            self.pintar_tabla()
            self.estado.setText("Listo: revise las celdas amarillas y rojas.")
            return
        fi, ci = self.cola.pop(0)
        r = self.resultados[self.actual]
        self._poner_item(fi, ci, r.filas[fi][nucleo.CLAVES[ci]])
        self.tabla.setCurrentCell(fi, ci)
        self.estado.setText(f"Llenando: fila {fi + 1}, {nucleo.COLUMNAS[ci][2]}")

    def _poner_item(self, fi: int, ci: int, celda: nucleo.Celda):
        self._pintando = True
        it = self.tabla.item(fi, ci)
        if it is None:
            it = QTableWidgetItem()
            self.tabla.setItem(fi, ci, it)
        it.setText(celda.texto())
        it.setBackground(QBrush(COLORES.get(celda.estado, COLORES["vacio"])))
        ayuda = celda.nota or EXPLICA.get(celda.estado, "")
        if nucleo.CLAVES[ci] == "estado":
            ayuda = (ayuda + "\n\n" if ayuda else "") + "Doble clic para elegir de la lista:\n" + CRITERIOS
        it.setToolTip(ayuda)
        if ci == 0:
            it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
        else:
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsEditable)
        self._pintando = False

    def pintar_tabla(self):
        if self.actual < 0 or self.actual >= len(self.resultados):
            return
        r = self.resultados[self.actual]
        self._vista_matriz = self._filas_matriz(self.actual)
        filas = self._vista_matriz if self._vista_matriz is not None else r.filas
        if self._vista_matriz is not None:
            self.lbl_modo.setText(f"<b>Esto es lo que está en su matriz</b> (filas {r.ya_en_matriz[0]} a "
                                  f"{r.ya_en_matriz[-1]}). <span style='background:#E4DFEC'>&nbsp;Lila&nbsp;</span>: "
                                  "distinto del informe (clic para ver qué dice). Puede corregir aquí: "
                                  "doble clic en la celda; se guarda directo en su matriz.")
        else:
            self.lbl_modo.setText("Filas nuevas leídas del informe (todavía no están en la matriz)."
                                  if r.filas else "")
        self._pintando = True
        self.tabla.setRowCount(len(filas))
        self._pintando = False
        for fi, fila in enumerate(filas):
            for ci, clave in enumerate(nucleo.CLAVES):
                n = str(fila["_fila"] - 9) if "_fila" in fila else str(fi + 1)
                self._poner_item(fi, ci, fila[clave] if clave != "n" else nucleo.Celda(n))
        self._rotular_lista()

    def _filas_matriz(self, i: int) -> list | None:
        """Si el informe ya está en la matriz: sus filas tal como están en el Excel, con los colores de la
        revisión (lila = distinto del informe). Si no, None (se muestran las filas leídas del informe)."""
        if i not in self.guardados or self.ruta_matriz is None or not self.resultados[i].ya_en_matriz:
            return None
        r = self.resultados[i]
        try:
            clave = (str(self.ruta_matriz), self.ruta_matriz.stat().st_mtime)
            if getattr(self, "_cache_filas", (None,))[0] != clave:
                self._cache_filas = (clave, dict(matriz.leer_filas(self.ruta_matriz)))
            todas = self._cache_filas[1]
        except Exception:  # noqa: BLE001
            return None
        de_fila = {x: fi for x, (ri, fi) in self.origen.items() if ri == i}
        out = []
        for x in r.ya_en_matriz:
            vals = todas.get(x)
            if vals is None:
                continue
            rev = self.revision.get(x, {})
            fi = de_fila.get(x)
            fila: dict = {"_fila": x}
            for ci, k in enumerate(nucleo.CLAVES):
                v = vals[ci] if ci else ""
                fuente = r.filas[fi][k].fuente if fi is not None and fi < len(r.filas) and k in r.filas[fi] else ""
                est, nota = rev.get(k, ("matriz", ""))
                if (x, k) in self.editadas:
                    est, nota = "corregido", "Cambiado por usted en la matriz"
                fila[k] = nucleo.Celda("" if v is None else v, est, nota, fuente)
            out.append(fila)
        return out or None

    # ------------------------------------------------------------- revisar y corregir
    def _celda(self, fi: int, ci: int) -> nucleo.Celda | None:
        if self.actual < 0 or fi < 0 or ci <= 0:
            return None
        filas = self._vista_matriz if self._vista_matriz is not None else self.resultados[self.actual].filas
        return filas[fi][nucleo.CLAVES[ci]] if fi < len(filas) else None

    def mostrar_celda(self, fi: int, ci: int):
        c = self._celda(fi, ci)
        if c is None:
            return
        col = nucleo.COLUMNAS[ci]
        general = " (igual en todas las filas de este informe)" if col[3] else ""
        self.lbl_celda.setText(f"<b>{col[0]} · {col[2]}</b>{general}<br>"
                               f"<i>{html.escape(c.nota or EXPLICA.get(c.estado, ''))}</i>")
        es_estado = col[1] == "estado"
        self.combo_estado.setVisible(es_estado)
        self.editor.setVisible(not es_estado)
        if es_estado:
            self.combo_estado.setCurrentText(c.texto())
        else:
            self.editor.setPlainText(c.texto())
        self.resaltar(c.fuente or (c.texto() if c.estado in ("ok", "revisar", "matriz", "difiere") else ""))

    def resaltar(self, fuente: str):
        self.vista.setExtraSelections([])
        primera = next((x.strip() for x in str(fuente).split("\n") if x.strip()), "")
        if not primera:
            return
        doc = self.vista.document()
        for largo in (60, 30, 15):
            cur = doc.find(primera[:largo])
            if not cur.isNull():
                sel = QTextEdit.ExtraSelection()
                fmt = QTextCharFormat()
                fmt.setBackground(QColor("#FFD966"))
                sel.format = fmt
                # resaltar el texto completo si cabe en el mismo bloque
                fin = doc.find(primera[-min(len(primera), 40):], cur.selectionStart(),
                               QTextDocument.FindFlag(0)) if len(primera) > largo else cur
                ini, fin_pos = cur.selectionStart(), (fin.selectionEnd() if not fin.isNull() else -1)
                if fin_pos > ini:
                    cur.setPosition(ini)
                    cur.setPosition(fin_pos, QTextCursor.MoveMode.KeepAnchor)
                sel.cursor = cur
                self.vista.setExtraSelections([sel])
                c2 = QTextCursor(cur)
                c2.setPosition(cur.selectionStart())
                self.vista.setTextCursor(c2)
                self.vista.ensureCursorVisible()
                sb = self.vista.verticalScrollBar()
                sb.setValue(sb.value() + self.vista.cursorRect().top() - self.vista.viewport().height() // 3)
                return

    def _cambiar(self, fi: int, ci: int, texto: str):
        clave = nucleo.CLAVES[ci]
        texto = texto.strip()
        valor: object = texto
        nota = ""
        estado_ = "corregido"
        if clave in nucleo.FECHAS and texto:
            f = nucleo.fecha_larga(texto)
            if f is None:
                estado_, nota = "revisar", "No se entiende la fecha: escriba dd/mm/aaaa"
            else:
                valor = f
        if clave == "estado" and texto:
            e, _ = nucleo.estado(texto)
            if not e:
                estado_, nota = "falta", "Elija Cumplida, Parcial, Pendiente o No aplica"
            valor = e or texto
        if not texto and clave in nucleo.OBLIGATORIAS:
            estado_, nota = "falta", "Obligatorio"
        if self._vista_matriz is not None:
            return self._cambiar_en_matriz(fi, clave, valor, estado_, nota)
        r = self.resultados[self.actual]
        destino = range(len(r.filas)) if clave in nucleo.GENERALES else [fi]
        for k in destino:
            vieja = r.filas[k][clave]
            nota_k = nota
            if estado_ == "corregido":
                antes = vieja.nota if "decía" in vieja.nota else (
                    f"Corregido por usted. El informe decía: «{vieja.texto()[:250]}»"
                    if vieja.texto() and vieja.estado != "corregido" else "")
                nota_k = antes if antes and vieja.texto() != (valor if isinstance(valor, str) else
                                                               nucleo.Celda(valor).texto()) else ""
            r.filas[k][clave] = nucleo.Celda(valor, estado_, nota_k, vieja.fuente)
        self.pintar_tabla()

    def _cambiar_en_matriz(self, fi: int, clave: str, valor, estado_: str, nota: str):
        """Fila que ya está en la matriz: el cambio se escribe directo en el Excel (respaldo la 1.a vez).
        Si es un dato general (memorando, fecha, dirección...), va en todas las filas de ese informe."""
        if estado_ in ("revisar", "falta") and nota and nota != "Obligatorio":
            self.estado.setText(nota)
            self.pintar_tabla()
            return
        filas = [f["_fila"] for f in self._vista_matriz]
        x = filas[fi]
        destino = filas if clave in nucleo.GENERALES else [x]
        cambios = {(d, clave): valor for d in destino}
        try:
            matriz.cambiar_celdas(self.ruta_matriz, cambios, respaldo=self.ruta_matriz not in self._respaldadas)
        except PermissionError as e:
            self.error(str(e))
            return self.pintar_tabla()
        self._respaldadas.add(self.ruta_matriz)
        for c in cambios:
            self.editadas.add(c)
            self.revision.get(c[0], {}).pop(clave, None)
            self.sugerencias.pop(c, None)
        self.revision = {k: v for k, v in self.revision.items() if v}
        self.pintar_tabla()
        self.estado.setText(f"Guardado en su matriz (fila {', '.join(map(str, destino))}). "
                            "La versión de antes quedó en respaldos.")

    def celda_editada(self, it: QTableWidgetItem):
        if self._pintando or self.actual < 0 or it.column() == 0:
            return
        c = self._celda(it.row(), it.column())
        if c is not None and it.text() != c.texto():
            fi, ci = it.row(), it.column()
            QTimer.singleShot(0, lambda: (self._cambiar(fi, ci, it.text()), self.mostrar_celda(fi, ci)))

    def aplicar_editor(self):
        fi, ci = self.tabla.currentRow(), self.tabla.currentColumn()
        if self._celda(fi, ci) is None:
            return
        texto = self.combo_estado.currentText() if nucleo.CLAVES[ci] == "estado" else self.editor.toPlainText()
        self._cambiar(fi, ci, texto)
        self.mostrar_celda(fi, ci)

    def marcar_revisado(self):
        if self.actual < 0:
            return
        if self._vista_matriz is not None:            # filas de la matriz: «está bien» = no volver a marcarla
            celdas = {(i.row(), i.column()) for i in self.tabla.selectedItems()} or \
                {(self.tabla.currentRow(), self.tabla.currentColumn())}
            for fi, ci in celdas:
                if 0 <= fi < len(self._vista_matriz) and ci > 0:
                    x, k = self._vista_matriz[fi]["_fila"], nucleo.CLAVES[ci]
                    self.dejadas.add((x, k))
                    self.revision.get(x, {}).pop(k, None)
            self.revision = {x: v for x, v in self.revision.items() if v}
            self.pintar_tabla()
            return
        r = self.resultados[self.actual]
        celdas = {(i.row(), i.column()) for i in self.tabla.selectedItems()}
        if not celdas and self.tabla.currentRow() >= 0:
            celdas = {(self.tabla.currentRow(), self.tabla.currentColumn())}
        for fi, ci in celdas:
            clave = nucleo.CLAVES[ci]
            if ci == 0:
                continue
            destino = range(len(r.filas)) if clave in nucleo.GENERALES else [fi]
            for k in destino:
                c = r.filas[k][clave]
                if c.estado == "falta":
                    continue           # lo que falta hay que escribirlo
                if c.estado == "revisar":
                    r.filas[k][clave] = nucleo.Celda(c.valor, "ok", "Revisado", c.fuente)
        self.pintar_tabla()
        quedan = r.contar()
        self.estado.setText(f"Quedan {quedan['revisar']} por revisar y {quedan['falta']} que faltan en este informe.")

    # ------------------------------------------------------------- vista de toda la matriz
    def _marcar_ya_en_matriz(self) -> list[str]:
        """Avisa al cargar (no recién al guardar) si un informe ya está en la matriz abierta."""
        if self.ruta_matriz is None:
            return []
        try:
            filas = matriz.leer_filas(self.ruta_matriz)
        except Exception:  # noqa: BLE001
            return []
        avisos = []
        for i, r in enumerate(self.resultados):
            if i in self.guardados or not r.filas:
                continue
            antes = r.ya_en_matriz
            r.ya_en_matriz = revision.ya_estan(filas, r)
            if r.ya_en_matriz and r.ya_en_matriz != antes:
                avisos.append(f"«{r.nombre}» ya está en la matriz (filas {r.ya_en_matriz[0]} a {r.ya_en_matriz[-1]}).")
        return avisos

    def pendientes(self) -> list[int]:
        return [i for i, r in enumerate(self.resultados) if i not in self.guardados and r.filas
                and not (r.avisos and r.informe.error)]

    def pintar_toda(self):
        t = self.tabla_toda
        t.setRowCount(0)
        if self.ruta_matriz is None:
            self.lbl_toda.setText("Primero abra su matriz (arriba, «Abrir matriz...»).")
            return
        try:
            viejas = matriz.leer_filas(self.ruta_matriz)
            nuevas = [(i, f) for i in self.pendientes() for f in self.resultados[i].filas]
            destino = matriz.filas_destino(self.ruta_matriz, len(nuevas))
        except Exception as e:  # noqa: BLE001
            self.lbl_toda.setText(f"No se pudo leer la matriz: {e}")
            return
        filas = [(r, "vieja", vals, None) for r, vals in viejas]
        filas += [(r, "nueva", None, (i, f)) for r, (i, f) in zip(destino, nuevas)]
        filas.sort(key=lambda x: x[0])
        t.setRowCount(len(filas))
        estados = []
        gris = QBrush(vq.GRIS)
        self.mapa_toda = []
        for k, (r, tipo, vals, nueva) in enumerate(filas):
            if tipo == "vieja":
                o = self.origen.get(r)
                self.mapa_toda.append((r, o[0], o[1]) if o else (r, None, None))
            else:
                self.mapa_toda.append((r, nueva[0], self.resultados[nueva[0]].filas.index(nueva[1])))
            if tipo == "vieja":
                cab = QTableWidgetItem(f"fila {r}")
                rev = self.revision.get(r, {})
                if rev:
                    cab = QTableWidgetItem(f"fila {r} ⚠")
                for ci in range(len(nucleo.CLAVES)):
                    v = vals[ci] if ci else str(r - 9)
                    txt = v.strftime("%d/%m/%Y") if isinstance(v, dt.date) else ("" if v is None else str(v))
                    it = QTableWidgetItem(txt)
                    nivel_nota = rev.get(nucleo.CLAVES[ci])
                    if nivel_nota:
                        it.setBackground(QBrush(COLORES[nivel_nota[0]]))
                        it.setToolTip(nivel_nota[1])
                        it.setData(Qt.ItemDataRole.UserRole, nivel_nota[1])
                    else:
                        it.setBackground(gris if not self.revision else QBrush(QColor("#FFFFFF")))
                        it.setToolTip("Ya estaba en su matriz")
                    t.setItem(k, ci, it)
                if vals[nucleo.CLAVES.index("articulo")]:
                    estados.append(str(vals[nucleo.CLAVES.index("estado")] or ""))
            else:
                i, f = nueva
                cab = QTableWidgetItem(f"fila {r} ★ nueva")
                for ci, clave in enumerate(nucleo.CLAVES):
                    c = f[clave] if clave != "n" else nucleo.Celda(str(r - 9))
                    it = QTableWidgetItem(c.texto())
                    it.setBackground(QBrush(COLORES.get(c.estado, COLORES["vacio"])))
                    it.setToolTip(f"Nueva, de «{self.resultados[i].nombre}»" + (f"\n{c.nota}" if c.nota else ""))
                    if c.nota:
                        it.setData(Qt.ItemDataRole.UserRole, c.nota)
                    t.setItem(k, ci, it)
                if f["articulo"].valor:
                    estados.append(f["estado"].texto())
            t.setVerticalHeaderItem(k, cab)
        n_nuevas = len(nuevas)
        donde = f" (filas {min(destino)} a {max(destino)})" if destino else ""
        self.lbl_toda.setText(
            f"<b>Su matriz «{html.escape(self.ruta_matriz.name)}»</b> (no se crea otra): {len(viejas)} filas que ya "
            f"tenía" + (f", {n_nuevas} nuevas{donde} sin guardar" if n_nuevas else "") + "."
            f" <i>{matriz.resumen(estados)}</i>" + self._texto_revision())
        self.detalle_toda.setPlainText("\n".join(self.resumen_comparacion))
        self.btn_detalle.setVisible(bool(self.resumen_comparacion))
        if not self.resumen_comparacion:
            self.detalle_toda.setVisible(False)

    def _texto_revision(self) -> str:
        if not self.revision:
            return ""
        rojas, amarillas, filas = revision.contar(self.revision)
        lilas = revision.contar_difieren(self.revision)
        return (f"<br>Revisión: <span style='background:#F8CBAD'>&nbsp;{rojas} rojas&nbsp;</span> "
                f"<span style='background:#FFF2CC'>&nbsp;{amarillas} amarillas&nbsp;</span> "
                f"<span style='background:#E4DFEC'>&nbsp;{lilas} lila (distinto del informe)&nbsp;</span>"
                " — clic en una celda para ver qué cambiar.")

    def _ver_detalle(self):
        ver = not self.detalle_toda.isVisible()
        self.detalle_toda.setVisible(ver)
        self.btn_detalle.setText("Ocultar detalle ▴" if ver else "Ver detalle por informe ▾")

    def _nota_toda(self, r: int, c: int):
        it = self.tabla_toda.item(r, c) if r >= 0 and c >= 0 else None
        nota = it.data(Qt.ItemDataRole.UserRole) if it else None
        partes = []
        if 0 <= r < len(self.mapa_toda):
            fila_x, ri, fi = self.mapa_toda[r]
            if ri is not None and ri < len(self.resultados):
                res = self.resultados[ri]
                art = res.filas[fi]["articulo"].texto() if fi is not None else ""
                partes.append(f"📄 Fila {fila_x} viene de <b>«{html.escape(res.nombre)}»</b>"
                              + (f" ({html.escape(art)})" if art else " (no encontré ese artículo en el informe)")
                              + " — se muestra a la izquierda.")
                self._ir_al_informe(ri, fi, c, it.text() if it else "")
            elif self.resultados:
                partes.append(f"📄 Fila {fila_x}: <b>no encontré su informe</b> entre los archivos que subió "
                              "(¿subió el informe correcto?).")
            else:
                partes.append(f"📄 Fila {fila_x}: suba los informes («Agregar informes») para ver de cuál salió.")
        if nota:
            partes.append(f"<b>{nucleo.COLUMNAS[c][2]}:</b> {html.escape(nota)}")
        self.lbl_nota_toda.setText("<br>".join(partes))

    def _ir_al_informe(self, ri: int, fi: int | None, c: int, texto_celda: str):
        """Muestra a la izquierda el informe de esa fila y resalta de dónde sale la celda."""
        if self.lista.currentRow() != ri:
            self.lista.blockSignals(True)
            self.lista.setCurrentRow(ri)
            self.lista.blockSignals(False)
            self.actual = -1
            self.mostrar_informe(ri)
        fuente = ""
        if fi is not None and c > 0:
            celda = self.resultados[ri].filas[fi][nucleo.CLAVES[c]]
            fuente = celda.fuente or celda.texto()
        self.resaltar(fuente or texto_celda)

    def revisar_matriz(self, silencioso: bool = False):
        if self.ruta_matriz is None:
            return self.aviso("Primero abra la matriz que quiere revisar (arriba, «Abrir matriz...»).")
        try:
            filas = matriz.leer_filas(self.ruta_matriz)
            self.revision = revision.revisar(filas)
            self.resumen_comparacion = []
            self.origen = {}
            if self.resultados:
                self.sugerencias = {}
                h2, self.resumen_comparacion = revision.comparar(filas, self.resultados, self.origen,
                                                                 self.sugerencias)
                self.revision = revision.unir(self.revision, h2)
        except Exception as e:  # noqa: BLE001
            return self.error(f"No se pudo leer la matriz:\n{e}")
        for r, k in self.dejadas:
            if k in self.revision.get(r, {}):
                del self.revision[r][k]
        self.revision = {r: v for r, v in self.revision.items() if v}
        self.btn_copia_rev.setEnabled(bool(self.revision))
        self.pestanas.setCurrentIndex(1)
        self.pintar_toda()
        if silencioso:
            return
        if not self.resultados:
            self.estado.setText("Consejo: si agrega los informes en los que se basó la matriz, también se compara "
                                "cada fila con su informe.")
        if not self.revision:
            self.aviso("Revisé todas las filas que ya tiene la matriz y no encontré nada que cambiar. ✓")

    # ------------------------------------------------------------- sugerencias una por una
    def _marcadas(self) -> list[tuple[int, str]]:
        orden = {k: i for i, k in enumerate(nucleo.CLAVES)}
        return sorted(((r, k) for r, celdas in self.revision.items() for k in celdas),
                      key=lambda x: (x[0], orden[x[1]]))

    def _actual_toda(self) -> tuple[int, str] | None:
        k, c = self.tabla_toda.currentRow(), self.tabla_toda.currentColumn()
        if 0 <= k < len(getattr(self, "mapa_toda", [])) and c > 0:
            return self.mapa_toda[k][0], nucleo.CLAVES[c]
        return None

    def ir_sugerencia(self, paso: int = 1):
        marcadas = self._marcadas()
        if not marcadas:
            self.lbl_sug.setText("No queda nada por revisar ✓")
            return
        actual = self._actual_toda()
        if actual in marcadas:
            i = (marcadas.index(actual) + paso) % len(marcadas)
        else:
            despues = [j for j, m in enumerate(marcadas) if actual is None or m > actual]
            i = despues[0] if (despues and paso > 0) else (len(marcadas) - 1 if paso < 0 else 0)
        r, clave = marcadas[i]
        filas_t = [k for k, m in enumerate(self.mapa_toda) if m[0] == r]
        if filas_t:
            self.tabla_toda.setCurrentCell(filas_t[0], nucleo.CLAVES.index(clave))
            self.tabla_toda.scrollToItem(self.tabla_toda.currentItem())
        self.lbl_sug.setText(f"{i + 1} de {len(marcadas)}")
        self._botones_sugerencia()

    def _botones_sugerencia(self):
        actual = self._actual_toda()
        self.btn_usar.setEnabled(actual in self.sugerencias and actual in self._marcadas())
        self.btn_usar_col.setEnabled(actual is not None and any(k == actual[1] for _, k in self.sugerencias))
        self.btn_dejar.setEnabled(actual in self._marcadas())
        self.btn_propio.setEnabled(actual is not None)

    def usar_sugerencia(self):
        actual = self._actual_toda()
        if actual not in self.sugerencias or self.ruta_matriz is None:
            return
        try:
            matriz.cambiar_celdas(self.ruta_matriz, {actual: self.sugerencias[actual]})
        except PermissionError as e:
            return self.error(str(e))
        r, k = actual
        self.revision.get(r, {}).pop(k, None)
        self.sugerencias.pop(actual, None)
        self.revision = {x: v for x, v in self.revision.items() if v}
        self._repintar_y_seguir(f"Cambiado en su matriz (fila {r}). La versión anterior quedó en respaldos.")

    def poner_propio(self):
        actual = self._actual_toda()
        texto = self.txt_propio.text().strip()
        if actual is None or self.ruta_matriz is None:
            return self.estado.setText("Primero haga clic en la celda de la matriz que quiere cambiar.")
        if not texto:
            return self.estado.setText("Escriba primero el valor en la casilla.")
        r, k = actual
        valor: object = texto
        if k in nucleo.FECHAS:
            valor = nucleo.fecha_larga(texto)
            if valor is None:
                return self.estado.setText("No entiendo la fecha: escríbala dd/mm/aaaa.")
        elif k == "estado":
            e, _ = nucleo.estado(texto)
            if not e:
                return self.estado.setText("Estado: escriba Cumplida, Parcial, Pendiente o No aplica.")
            valor = e
        cambios = {actual: valor}
        if k in nucleo.GENERALES:          # memorando, fecha...: igual en todas las filas del mismo informe
            o = self.origen.get(r)
            if o is not None:
                cambios.update({(x, k): valor for x, (ri, _fi) in self.origen.items() if ri == o[0]})
        try:
            matriz.cambiar_celdas(self.ruta_matriz, cambios)
        except PermissionError as e:
            return self.error(str(e))
        for x, kk in cambios:
            self.revision.get(x, {}).pop(kk, None)
            self.sugerencias.pop((x, kk), None)
        self.revision = {x: v for x, v in self.revision.items() if v}
        self.txt_propio.clear()
        filas_txt = ", ".join(str(x) for x, _ in sorted(cambios))
        self._repintar_y_seguir(f"Escrito en su matriz (fila {filas_txt}). La versión anterior quedó en respaldos.")

    def usar_sugerencia_columna(self):
        actual = self._actual_toda()
        if actual is None or self.ruta_matriz is None:
            return self.estado.setText("Primero haga clic en una celda de la columna que quiere corregir.")
        clave = actual[1]
        cambios = {(x, k): v for (x, k), v in self.sugerencias.items()
                   if k == clave and k in self.revision.get(x, {})}
        if not cambios:
            return self.estado.setText("En esa columna no hay sugerencias del informe para usar.")
        nombre = nucleo.COLUMNAS[nucleo.CLAVES.index(clave)][2]
        if not self.pregunta(f"¿Poner lo que dicen los informes en {len(cambios)} celdas de la columna «{nombre}»?\n"
                             "Antes se guarda un respaldo de su matriz."):
            return
        try:
            matriz.cambiar_celdas(self.ruta_matriz, cambios)
        except PermissionError as e:
            return self.error(str(e))
        for x, k in cambios:
            self.revision.get(x, {}).pop(k, None)
            self.sugerencias.pop((x, k), None)
        self.revision = {x: v for x, v in self.revision.items() if v}
        self._repintar_y_seguir(f"Listo: {len(cambios)} celdas de «{nombre}» corregidas con lo del informe. "
                                "La versión anterior quedó en respaldos.")

    def dejar_sugerencia(self):
        actual = self._actual_toda()
        if actual is None:
            return
        r, k = actual
        self.dejadas.add(actual)
        self.revision.get(r, {}).pop(k, None)
        self.revision = {x: v for x, v in self.revision.items() if v}
        self._repintar_y_seguir(f"Fila {r}: se deja como está.")

    def _repintar_y_seguir(self, texto: str):
        k, c = self.tabla_toda.currentRow(), self.tabla_toda.currentColumn()
        self.pintar_toda()
        if k >= 0:
            self.tabla_toda.setCurrentCell(k, c)
        self.estado.setText(texto)
        self.pintar_tabla()
        self.ir_sugerencia(1)

    def guardar_revision(self):
        if not self.revision or self.ruta_matriz is None:
            return
        try:
            copia = revision.guardar_copia(self.ruta_matriz, self.revision)
        except PermissionError:
            return self.error("No se pudo guardar la copia: ciérrela en Excel e intente otra vez.")
        if self.pregunta(f"Listo. Su matriz no se tocó; la revisión quedó en:\n{copia}\n\n"
                         "Cada celda marcada tiene un comentario con lo que hay que cambiar.\n¿Abrirla?"):
            self.abrir(copia)

    # ------------------------------------------------------------- guardar
    def guardar(self):
        if self.ruta_matriz is None:
            return self.aviso("Primero cree o abra la matriz (arriba).")
        pendientes = [i for i, r in enumerate(self.resultados) if i not in self.guardados and r.filas
                      and not (r.avisos and r.informe.error)]
        if not pendientes:
            return self.aviso("No hay informes nuevos para guardar.")
        rev = sum(self.resultados[i].contar()["revisar"] for i in pendientes)
        fal = sum(self.resultados[i].contar()["falta"] for i in pendientes)
        if (rev or fal) and not self.pregunta(
                f"Quedan {rev} celdas amarillas y {fal} rojas sin revisar en {len(pendientes)} informe(s).\n"
                "En el Excel quedarán pintadas así para revisarlas después.\n\n¿Guardar igual?"):
            return
        reemplazar: list[int] = []
        a_guardar = []
        for i in pendientes:
            r = self.resultados[i]
            viejas = sorted(set(matriz.filas_del_informe(self.ruta_matriz, matriz.clave_resultado(r.filas[0])))
                            | set(revision.ya_estan(matriz.leer_filas(self.ruta_matriz), r)))
            if viejas:
                if self.pregunta(f"«{r.nombre}» ya está en la matriz (filas {viejas[0]} a {viejas[-1]}).\n\n"
                                 "Sí = reemplazar esas filas con lo revisado ahora.\nNo = no guardar este informe."):
                    reemplazar += viejas
                else:
                    continue
            a_guardar.append(i)
        if not a_guardar:
            return
        try:
            escritas, copia = matriz.escribir(self.ruta_matriz, [self.resultados[i].filas for i in a_guardar],
                                              reemplazar, archivos=[self.resultados[i].informe.ruta for i in a_guardar])
        except PermissionError as e:
            return self.error(str(e))
        self.guardados.update(a_guardar)
        if self.pestanas.currentIndex() == 1:
            self.pintar_toda()
        k = 0
        for i in a_guardar:
            n = len(self.resultados[i].filas)
            self.resultados[i].ya_en_matriz = escritas[k:k + n]
            k += n
        self.usar_matriz(self.ruta_matriz)
        self._rotular_lista()
        if self.pregunta(f"Listo: {len(escritas)} filas guardadas (filas {min(escritas)} a {max(escritas)}).\n"
                         f"Copia de la matriz anterior en:\n{copia}\n\n¿Abrir la matriz en Excel?"):
            self.ver_excel()


def diagnostico(silencioso: bool) -> int:
    """Se prueba con informes FICTICIOS (nunca datos reales)."""
    from . import ejemplo
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    w = dg.prueba("Crear informe Word de prueba", lambda: ejemplo.crear_docx(tmp / "prueba.docx"))
    p = dg.prueba("Crear informe PDF de prueba", lambda: ejemplo.crear_pdf(tmp / "IMI-DGA-2026-0001-M.pdf"))
    rw = dg.prueba("Leer el Word", lambda: nucleo.extraer(lector.armar(w)))
    rp = dg.prueba("Leer el PDF", lambda: nucleo.extraer(lector.armar(p)))
    dg.prueba("Obligaciones del Word (3)", lambda: rw is not None and len(rw.filas) == 3)
    dg.prueba("Obligaciones del PDF (3)", lambda: rp is not None and len(rp.filas) == 3)
    m = dg.prueba("Crear matriz", lambda: matriz.crear(tmp / "matriz.xlsx"))
    dg.prueba("Guardar en la matriz", lambda: matriz.escribir(m, [rw.filas, rp.filas])[0] == list(range(10, 16)))
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
