"""Ventana de "Base de convenios" (PySide6): se cargan los convenios y sale un Excel."""
from __future__ import annotations

import datetime as dt
import json
import os
import sys
import tempfile
import traceback
from pathlib import Path

from PySide6.QtCore import QLocale, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QFileDialog, QHBoxLayout, QHeaderView,
                               QLabel, QMainWindow, QMessageBox, QProgressBar, QPushButton, QTableWidget,
                               QTableWidgetItem, QVBoxLayout, QWidget)

from . import ULTIMO_DIA, VERSION, campos, excel, lectura
from .procesar import VERSION_LECTOR, procesar

COLS = [("Archivo", "archivo"), ("Tipo", "tipo"), ("Número", "numero"), ("Fecha", "fecha"), ("Parroquia", "parroquia"),
        ("Barrio(s)  (separe con coma)", "barrios"), ("Calle(s)", "calles"), ("Tramo completo", "tramo"),
        ("Persona que suscribe", "persona"), ("Cédula", "cedula"), ("Beneficiarios", "beneficiarios"),
        ("Revisar", "revisar")]
EDITABLES = {"numero", "fecha", "parroquia", "barrios", "calles", "tramo", "persona", "cedula", "beneficiarios"}
C_AMARILLO, C_AZUL, C_GRIS = QColor("#FFF2CC"), QColor("#DDEBF7"), QColor("#F2F2F2")


# ----------------------------------------------------------------------------- carpetas
def carpeta_programa() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def _documentos() -> Path:
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:  # noqa: BLE001
            pass
        return Path.home() / "Documents"
    return Path.home()


def carpeta_trabajo() -> Path:
    """Documentos\\Base de convenios: aquí queda la lista, lo corregido y los Excel (no se pierde al actualizar)."""
    c = Path(os.environ.get("BASE_CONVENIOS_DATOS") or (_documentos() / "Base de convenios"))
    c.mkdir(parents=True, exist_ok=True)
    return c


def clave_archivo(ruta: str) -> str:
    try:
        st = Path(ruta).stat()
        return f"{Path(ruta).resolve()}|{st.st_size}|{int(st.st_mtime)}|{VERSION_LECTOR}"
    except OSError:
        return ""


def buscar_archivos(rutas: list[str]) -> list[str]:
    r = []
    for x in rutas:
        p = Path(x)
        if p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.is_file() and f.suffix.lower() in lectura.EXTENSIONES and not f.name.startswith(("~$", ".")):
                    r.append(str(f))
        elif p.is_file() and p.suffix.lower() in lectura.EXTENSIONES and not p.name.startswith("~$"):
            r.append(str(p))
    return r


# ----------------------------------------------------------------------------- trabajo en segundo plano
class Lector(QThread):
    progreso = Signal(int, int, str)
    fila_lista = Signal(dict)

    def __init__(self, rutas: list[str], memoria: dict):
        super().__init__()
        self.rutas, self.memoria, self.parar = rutas, memoria, False

    def run(self):
        for i, ruta in enumerate(self.rutas, start=1):
            if self.parar:
                break
            self.progreso.emit(i, len(self.rutas), Path(ruta).name)
            k = clave_archivo(ruta)
            if k and k in self.memoria:
                fila = json.loads(json.dumps(self.memoria[k]))
            else:
                try:
                    fila = procesar(ruta)
                except Exception as e:  # noqa: BLE001
                    fila = {"archivo": ruta, "tipo": "?", "valores": {c: "" for c in campos.CAMPOS},
                            "revisar": {c: "error al leer" for c in campos.OBLIGATORIOS}, "notas": [str(e)],
                            "barrios_lista": []}
                if k:
                    self.memoria[k] = fila
            fila["clave"] = k
            self.fila_lista.emit(fila)


# ----------------------------------------------------------------------------- ventana
class Ventana(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Base de convenios {VERSION}")
        self.resize(1400, 800)
        self.setAcceptDrops(True)
        self.trabajo = carpeta_trabajo()
        self.filas: list[dict] = []
        self.memoria: dict = self._leer_json("memoria.json", {})
        self.lector: Lector | None = None
        self._llenando = False

        central = QWidget()
        self.setCentralWidget(central)
        lay = QVBoxLayout(central)
        ayuda = QLabel("<b>1.</b> Agregue los convenios (Word o PDF, también escaneados) o arrástrelos aquí. "
                       "&nbsp; <b>2.</b> Revise lo <span style='background:#FFF2CC'>&nbsp;amarillo&nbsp;</span> "
                       "(doble clic en una celda para corregir; doble clic en el nombre del archivo para abrirlo). "
                       "&nbsp; <b>3.</b> Guarde el Excel.")
        ayuda.setWordWrap(True)
        lay.addWidget(ayuda)

        botones = QHBoxLayout()
        self.b_archivos = QPushButton("Agregar archivos...")
        self.b_carpeta = QPushButton("Agregar carpeta...")
        self.b_quitar = QPushButton("Quitar seleccionados")
        self.b_vaciar = QPushButton("Vaciar lista")
        self.b_releer = QPushButton("Volver a leer seleccionados")
        self.c_solo = QCheckBox("Mostrar solo los que hay que revisar")
        self.b_excel = QPushButton("Guardar Excel")
        f = QFont()
        f.setBold(True)
        self.b_excel.setFont(f)
        self.b_excel.setMinimumHeight(34)
        for b in (self.b_archivos, self.b_carpeta, self.b_quitar, self.b_vaciar, self.b_releer):
            botones.addWidget(b)
        botones.addWidget(self.c_solo)
        botones.addStretch(1)
        botones.addWidget(self.b_excel)
        lay.addLayout(botones)

        self.tabla = QTableWidget(0, len(COLS))
        self.tabla.setHorizontalHeaderLabels([c[0] for c in COLS])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        self.tabla.setWordWrap(True)
        self.tabla.setSortingEnabled(False)
        h = self.tabla.horizontalHeader()
        for j, ancho in enumerate([200, 90, 130, 85, 160, 200, 200, 260, 210, 95, 95, 320]):
            self.tabla.setColumnWidth(j, ancho)
        h.setSectionResizeMode(QHeaderView.Interactive)
        h.setStretchLastSection(True)
        lay.addWidget(self.tabla, 1)

        abajo = QHBoxLayout()
        self.estado = QLabel("")
        self.barra = QProgressBar()
        self.barra.setVisible(False)
        self.barra.setMaximumWidth(300)
        self.b_parar = QPushButton("Detener")
        self.b_parar.setVisible(False)
        abajo.addWidget(self.estado, 1)
        abajo.addWidget(self.barra)
        abajo.addWidget(self.b_parar)
        lay.addLayout(abajo)

        self.b_archivos.clicked.connect(self.elegir_archivos)
        self.b_carpeta.clicked.connect(self.elegir_carpeta)
        self.b_quitar.clicked.connect(self.quitar)
        self.b_vaciar.clicked.connect(self.vaciar)
        self.b_releer.clicked.connect(self.releer)
        self.b_excel.clicked.connect(self.guardar_excel)
        self.b_parar.clicked.connect(self.detener)
        self.c_solo.toggled.connect(self.filtrar)
        self.tabla.itemChanged.connect(self.celda_cambiada)
        self.tabla.cellDoubleClicked.connect(self.doble_clic)

        if not lectura.localizar_tesseract():
            self.estado.setText("Aviso: no se encontró Tesseract; los PDF escaneados no se podrán leer.")
        for fila in self._leer_json("lista.json", []):
            self.filas.append(fila)
        self.refrescar()
        viejas = [f["archivo"] for f in self.filas if "claves" not in f and Path(f["archivo"]).exists()]
        if viejas:  # hechas con la versión anterior: se vuelven a leer para contar los beneficiarios
            from PySide6.QtCore import QTimer
            QTimer.singleShot(300, lambda: self.leer(viejas))

    # ------------------------------------------------------------ guardar estado
    def _leer_json(self, nombre, defecto):
        try:
            return json.loads((self.trabajo / nombre).read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            return defecto

    def _guardar_json(self, nombre, datos):
        try:
            tmp = self.trabajo / (nombre + ".tmp")
            tmp.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
            tmp.replace(self.trabajo / nombre)
        except Exception:  # noqa: BLE001
            pass

    def guardar_estado(self):
        self._guardar_json("lista.json", self.filas)
        for f in self.filas:  # lo corregido a mano también se recuerda si se vuelve a cargar el archivo
            if f.get("clave"):
                self.memoria[f["clave"]] = {k: v for k, v in f.items() if k != "clave"}
        self._guardar_json("memoria.json", self.memoria)

    # ------------------------------------------------------------ cargar
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.agregar([u.toLocalFile() for u in e.mimeData().urls() if u.toLocalFile()])

    def elegir_archivos(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Elegir convenios", "",
                                                "Convenios (*.docx *.doc *.docm *.pdf);;Todos (*.*)")
        if rutas:
            self.agregar(rutas)

    def elegir_carpeta(self):
        d = QFileDialog.getExistingDirectory(self, "Elegir carpeta con convenios (se buscan también en subcarpetas)")
        if d:
            self.agregar([d])

    def agregar(self, rutas: list[str]):
        if self.lector and self.lector.isRunning():
            QMessageBox.information(self, "Espere", "Todavía se están leyendo los anteriores.")
            return
        ya = {str(Path(f["archivo"]).resolve()).lower() for f in self.filas}
        nuevas = [r for r in buscar_archivos(rutas) if str(Path(r).resolve()).lower() not in ya]
        if not nuevas:
            QMessageBox.information(self, "Nada nuevo", "No hay convenios nuevos (Word o PDF) para agregar.")
            return
        self.leer(nuevas)

    def leer(self, rutas: list[str]):
        self.lector = Lector(rutas, self.memoria)
        self.lector.progreso.connect(self.en_progreso)
        self.lector.fila_lista.connect(self.en_fila)
        self.lector.finished.connect(self.en_fin)
        self.barra.setMaximum(len(rutas))
        self.barra.setValue(0)
        self.barra.setVisible(True)
        self.b_parar.setVisible(True)
        for b in (self.b_archivos, self.b_carpeta, self.b_quitar, self.b_vaciar, self.b_releer, self.b_excel):
            b.setEnabled(False)
        self.lector.start()

    def en_progreso(self, i, n, nombre):
        self.barra.setValue(i - 1)
        self.estado.setText(f"Leyendo {i} de {n}: {nombre}  (los escaneados tardan unos segundos)")

    def en_fila(self, fila):
        for k, f in enumerate(self.filas):  # al volver a leer, reemplaza
            if f["archivo"] == fila["archivo"]:
                for c in f.get("editado", []):  # lo corregido a mano se conserva
                    fila["valores"][c] = f["valores"].get(c, "")
                    fila["revisar"].pop(c, None)
                if f.get("editado"):
                    fila["editado"] = list(f["editado"])
                    if "barrios" in f["editado"]:
                        fila["barrios_lista"] = f.get("barrios_lista", [])
                self.filas[k] = fila
                break
        else:
            self.filas.append(fila)
        self.refrescar()

    def en_fin(self):
        self.barra.setVisible(False)
        self.b_parar.setVisible(False)
        for b in (self.b_archivos, self.b_carpeta, self.b_quitar, self.b_vaciar, self.b_releer, self.b_excel):
            b.setEnabled(True)
        self.guardar_estado()
        n_rev = sum(1 for f in self.filas if f["revisar"])
        self.estado.setText(f"{len(self.filas)} archivos en la lista. {n_rev} con algo para revisar (amarillo).")

    def detener(self):
        if self.lector:
            self.lector.parar = True
            self.estado.setText("Deteniendo después del archivo actual...")

    def _seleccionadas(self) -> list[int]:
        return sorted({self.tabla.item(i.row(), 0).data(Qt.UserRole) for i in self.tabla.selectedIndexes()
                       if self.tabla.item(i.row(), 0)})

    def quitar(self):
        sel = set(self._seleccionadas())
        if sel:
            self.filas = [f for k, f in enumerate(self.filas) if k not in sel]
            self.guardar_estado()
            self.refrescar()

    def vaciar(self):
        if self.filas and QMessageBox.question(self, "Vaciar", "¿Quitar todos los archivos de la lista?\n"
                                               "(Lo corregido se recuerda si los vuelve a cargar.)") == QMessageBox.Yes:
            self.guardar_estado()
            self.filas = []
            self.guardar_estado()
            self.refrescar()

    def releer(self):
        sel = self._seleccionadas()
        if not sel:
            QMessageBox.information(self, "Volver a leer", "Seleccione primero las filas.")
            return
        rutas = [self.filas[k]["archivo"] for k in sel]
        for r in rutas:
            k = clave_archivo(r)
            self.memoria.pop(k, None)
        self.leer(rutas)

    # ------------------------------------------------------------ tabla
    def _repetidos(self) -> dict[int, str]:
        por_num: dict[str, list[int]] = {}
        for k, f in enumerate(self.filas):
            c = excel._clave_numero(f)
            if c:
                por_num.setdefault(c, []).append(k)
        r = {}
        for ks in por_num.values():
            if len(ks) > 1:
                for k in ks:
                    otros = [Path(self.filas[o]["archivo"]).name for o in ks if o != k]
                    r[k] = "mismo número que " + ", ".join(otros) + " (en el Excel sale una sola fila)"
        return r

    def refrescar(self):
        self._llenando = True
        rep = self._repetidos()
        solo = self.c_solo.isChecked()
        self.tabla.setRowCount(0)
        for k, f in enumerate(self.filas):
            if solo and not f["revisar"] and k not in rep:
                continue
            r = self.tabla.rowCount()
            self.tabla.insertRow(r)
            v = f["valores"]
            editado = set(f.get("editado", []))
            for j, (_, campo) in enumerate(COLS):
                if campo == "archivo":
                    texto = Path(f["archivo"]).name
                elif campo == "tipo":
                    texto = f.get("tipo", "")
                elif campo == "revisar":
                    texto = excel.texto_revisar(f) + (" | " + rep[k] if k in rep else "")
                    texto = texto.strip(" |")
                elif campo == "fecha":
                    texto = _fecha_vista(v.get("fecha", ""))
                else:
                    texto = v.get(campo, "")
                it = QTableWidgetItem(texto)
                it.setToolTip(texto if campo != "archivo" else f["archivo"])
                if campo not in EDITABLES:
                    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                    it.setBackground(C_GRIS)
                if campo in editado:
                    it.setBackground(C_AZUL)
                elif campo in f["revisar"] or (campo in campos.OBLIGATORIOS and not v.get(campo)):
                    it.setBackground(C_AMARILLO)
                elif campo == "revisar" and (f["revisar"] or k in rep):
                    it.setBackground(C_AMARILLO)
                if j == 0:
                    it.setData(Qt.UserRole, k)
                self.tabla.setItem(r, j, it)
        self.tabla.resizeRowsToContents()
        self._llenando = False

    def filtrar(self, *_):
        self.refrescar()

    def celda_cambiada(self, it: QTableWidgetItem):
        if self._llenando:
            return
        campo = COLS[it.column()][1]
        if campo not in EDITABLES:
            return
        k = self.tabla.item(it.row(), 0).data(Qt.UserRole)
        f = self.filas[k]
        nuevo = it.text().strip()
        if campo == "fecha":
            nuevo = _fecha_iso(nuevo)
        elif campo not in ("cedula", "beneficiarios"):
            nuevo = nuevo.upper()
        if campo == "parroquia" and nuevo:
            nuevo = campos.normalizar_parroquia(nuevo)[0]
        f["valores"][campo] = nuevo
        if campo == "tramo" and not f["valores"].get("calles"):
            f["valores"]["calles"] = campos.nombres_calles(nuevo)
        f["revisar"].pop(campo, None)
        if campo == "barrios":
            f["barrios_lista"] = [campos.limpio(b) for b in nuevo.replace(";", ",").split(",") if campos.limpio(b)]
        f["editado"] = sorted(set(f.get("editado", [])) | {campo})
        self.guardar_estado()
        self.refrescar()

    def doble_clic(self, fila, col):
        if COLS[col][1] == "archivo":
            k = self.tabla.item(fila, 0).data(Qt.UserRole)
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.filas[k]["archivo"]))

    # ------------------------------------------------------------ Excel
    def guardar_excel(self):
        if not self.filas:
            QMessageBox.information(self, "Sin convenios", "Primero agregue los convenios.")
            return
        defecto = str(self.trabajo / f"Base de convenios {dt.datetime.now():%Y-%m-%d %H%M}.xlsx")
        ruta, _ = QFileDialog.getSaveFileName(self, "Guardar Excel", defecto, "Excel (*.xlsx)")
        if not ruta:
            return
        if not ruta.lower().endswith(".xlsx"):
            ruta += ".xlsx"
        try:
            r = excel.guardar(self.filas, ruta)
        except PermissionError:
            QMessageBox.warning(self, "Excel abierto", "Ese Excel está abierto. Ciérrelo y vuelva a intentar.")
            return
        except Exception:  # noqa: BLE001
            QMessageBox.critical(self, "Error", traceback.format_exc()[-1500:])
            return
        txt = (f"Listo: {r['convenios']} convenios ({r['archivos']} archivos"
               + (f"; {r['repetidos']} eran el mismo convenio en otro archivo" if r["repetidos"] else "") + ").\n"
               + (f"{r['por_revisar']} tienen celdas amarillas para revisar.\n" if r["por_revisar"] else "")
               + f"\n{ruta}")
        QMessageBox.information(self, "Excel guardado", txt)
        QDesktopServices.openUrl(QUrl.fromLocalFile(ruta))

    def closeEvent(self, e):
        if self.lector and self.lector.isRunning():
            self.lector.parar = True
            self.lector.wait(15000)
        self.guardar_estado()
        super().closeEvent(e)


def _fecha_vista(iso: str) -> str:
    try:
        return dt.date.fromisoformat(iso).strftime("%d/%m/%Y")
    except (TypeError, ValueError):
        return iso or ""


def _fecha_iso(s: str) -> str:
    s = s.strip()
    for formato in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, formato).date().isoformat()
        except ValueError:
            continue
    return s


# ----------------------------------------------------------------------------- diagnóstico
def convenio_de_prueba(carpeta: Path) -> Path:
    """Un convenio ficticio (sin datos reales) para probar que todo funciona."""
    import docx
    d = docx.Document()
    d.add_paragraph("CONVENIO NRO. 999-DPCYG-2026")
    d.add_paragraph("CONVENIO DE COGESTIÓN ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE "
                    "IBARRA Y LOS MORADORES DE LA CALLE FICTICIA, DESDE LA CALLE UNO HASTA LA CALLE DOS, "
                    "PERTENECIENTES AL BARRIO EL PRUEBA DE LA PARROQUIA SAN FRANCISCO DEL CANTÓN IBARRA")
    d.add_paragraph("COMPARECIENTES:")
    d.add_paragraph("En la ciudad de Ibarra, a los 05 días del mes de noviembre del dos mil veintiséis, comparecen "
                    "en la celebración del presente Convenio de Cogestión, por una parte, el GOBIERNO AUTÓNOMO "
                    "DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA, representado legalmente por el Alcalde; y, "
                    "por otra parte, el señor PEDRO PRUEBA FICTICIO en su calidad de representante de la Calle "
                    "Ficticia desde la Calle Uno hasta la Calle Dos de la Parroquia San Francisco del Cantón Ibarra.")
    d.add_paragraph("Nº FRENTISTAS = 2")
    fr = d.add_table(rows=3, cols=3)
    for j, fila in enumerate([("CLAVE CATASTRAL", "CEDULA", "NOMBRES"), ("100101010010010000", "1710034065", "PRUEBA UNO"),
                              ("100101010010020000", "1710034065", "PRUEBA DOS")]):
        for k, x in enumerate(fila):
            fr.cell(j, k).text = x
    for _ in range(3):
        d.add_paragraph("")
    tabla = d.add_table(rows=3, cols=2)
    for j, (a, b) in enumerate([("ING. ALCALDE DE PRUEBA", "SEÑOR PEDRO PRUEBA FICTICIO"),
                                ("ALCALDE DEL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL", "REPRESENTANTE DE LA CALLE"),
                                ("", "C.C. 1710034065")]):
        tabla.cell(j, 0).text, tabla.cell(j, 1).text = a, b
    ruta = carpeta / "convenio de prueba.docx"
    d.save(str(ruta))
    return ruta


def _pdf_escaneado_de_prueba(carpeta: Path) -> Path:
    import pymupdf
    texto = ("CONVENIO NRO. 998-DPCYG-2026\n\nCONVENIO DE COGESTIÓN ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO\n"
             "MUNICIPAL DE SAN MIGUEL DE IBARRA Y LOS MORADORES DEL PASAJE\nSIN NOMBRE, PERTENECIENTES AL BARRIO "
             "LA PRUEBA DE LA\nPARROQUIA CARANQUI DEL CANTÓN IBARRA\n\nCOMPARECIENTES:\n\nSEÑORA ANA PRUEBA LOPEZ\n"
             "REPRESENTANTE DEL PASAJE\nC.C. 1710034065\n")
    pdf = pymupdf.open()
    pag = pdf.new_page()
    pag.insert_text((50, 70), texto, fontsize=12, fontname="helv")
    pix = pag.get_pixmap(dpi=200)
    img = pymupdf.open()
    p2 = img.new_page(width=pag.rect.width, height=pag.rect.height)
    p2.insert_image(p2.rect, stream=pix.tobytes("png"))
    ruta = carpeta / "escaneado de prueba.pdf"
    img.save(str(ruta))
    return ruta


def diagnostico(silencioso: bool) -> int:
    lineas = [f"Base de convenios {VERSION} - diagnóstico {dt.datetime.now():%Y-%m-%d %H:%M}"]
    ok = True
    try:
        tmp = Path(tempfile.mkdtemp(prefix="bc_diag_"))
        f = procesar(convenio_de_prueba(tmp))
        v = f["valores"]
        lineas.append(f"Word: {v['numero']} | {v['parroquia']} | {v['barrios']} | {v['calles']} | {v['persona']} | {v['cedula']} | beneficiarios {v['beneficiarios']}")
        ok = (v["numero"] == "999-DPCYG-2026" and v["parroquia"] == "SAN FRANCISCO" and v["barrios"] == "EL PRUEBA"
              and v["calles"] == "CALLE FICTICIA" and v["persona"] == "PEDRO PRUEBA FICTICIO" and v["cedula"] == "1710034065"
              and v["beneficiarios"] == "2")
        tess = lectura.localizar_tesseract()
        lineas.append(f"Tesseract: {tess or 'NO ENCONTRADO'}")
        if tess:
            g = procesar(_pdf_escaneado_de_prueba(tmp))
            w = g["valores"]
            lineas.append(f"Escaneado (OCR): {w['numero']} | {w['parroquia']} | {w['barrios']} | {w['calles']} | {w['persona']}")
            ok = ok and w["numero"] == "998-DPCYG-2026" and w["parroquia"] == "CARANQUI" and "PRUEBA" in w["persona"]
        else:
            ok = False
        r = excel.guardar([f], tmp / "prueba.xlsx")
        lineas.append(f"Excel: {r['convenios']} convenio(s), guardado = {(tmp / 'prueba.xlsx').exists()}")
        lineas.append(f"Carpeta de trabajo: {carpeta_trabajo()}")
    except Exception:  # noqa: BLE001
        ok = False
        lineas.append(traceback.format_exc())
    lineas.append("RESULTADO: OK" if ok else "RESULTADO: FALLÓ")
    log = carpeta_programa() / "logs"
    log.mkdir(parents=True, exist_ok=True)
    (log / "diagnostico.txt").write_text("\n".join(lineas), encoding="utf-8")
    if not silencioso:
        _app = QApplication.instance() or QApplication(sys.argv)  # noqa: F841
        QMessageBox.information(None, "Diagnóstico", "\n".join(lineas))
    return 0 if ok else 1


def main() -> int:
    if "--diagnostico" in sys.argv:
        return diagnostico("--silencioso" in sys.argv)
    # versión nueva al abrir (si hay) y caducidad sin aviso previo (David 2026-12-03)
    import autoactualizar
    from caducidad import Caducidad, detener_si_vencio
    autoactualizar.al_abrir()
    detener_si_vencio(Caducidad("Base de convenios", ULTIMO_DIA))
    QLocale.setDefault(QLocale(QLocale.Spanish, QLocale.Ecuador))
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    try:
        w = Ventana()
    except Exception:  # noqa: BLE001
        QMessageBox.critical(None, "Error", traceback.format_exc()[-2000:])
        return 1
    w.show()
    return app.exec()
