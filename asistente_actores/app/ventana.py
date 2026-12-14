"""Ventana del Asistente de actores: elegir el Excel y la pestaña, abrir el SIGM y ver los mensajes.

El trabajo con el navegador (app/asistente.py) corre en segundo plano; al cerrar la ventana se cierra
también el navegador del asistente (cierre completo, sin ventanas negras)."""
from __future__ import annotations

import configparser
import json
import tempfile
from pathlib import Path

from PySide6.QtCore import QObject, Signal
from PySide6.QtWidgets import QCheckBox, QComboBox, QFileDialog, QHBoxLayout, QLabel, QPlainTextEdit

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, asistente  # noqa: F401

rutas.NOMBRE = NOMBRE
URL_SIGM = "https://sigm2.ibarra.gob.ec/sigm8/"
COORD_DEFECTO = "0.3517559,-78.1188987"
HOJA_PREFERIDA = "DireccionSD"


# ------------------------------------------------------------------ sin ventana (se puede probar)
def hojas_de_trabajo(ruta: str | Path) -> list[str]:
    """Pestañas que sirven para ubicar personas: tienen Apellidos, Nombres y Latitud."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True)
    out = []
    try:
        for ws in wb.worksheets:
            cab = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ()) or ()
            cols = {asistente.norm(c).lower() for c in cab if c}
            if {"apellidos", "nombres", "latitud"} <= cols:
                out.append(ws.title)
    finally:
        wb.close()
    return out


def hoja_sugerida(hojas: list[str], anterior: str = "") -> str:
    if anterior in hojas:
        return anterior
    if HOJA_PREFERIDA in hojas:
        return HOJA_PREFERIDA
    return hojas[0] if hojas else ""


def armar_config(ajustes: dict) -> configparser.ConfigParser:
    """La misma configuración que usaba config.ini en la flash, ahora desde la ventana."""
    cfg = configparser.ConfigParser()
    cfg.read_dict({
        "sistema": {"url": ajustes.get("url") or URL_SIGM, "navegador": ajustes.get("navegador") or "msedge",
                    "usuario": "", "clave": ""},
        "excel": {"datos": ajustes["excel"], "hoja_ubicacion": ajustes["hoja"], "hoja_sinbarrio": "NO",
                  "libro1": ""},
        "opciones": {"coord_defecto": ajustes.get("coord_defecto") or COORD_DEFECTO,
                     "buscar_direccion_auto": "si", "primero_libro1": "si",
                     "filas_reservadas": ajustes.get("filas_reservadas", ""), "pintar_libro1": "si",
                     "agregar_a_libro1": "no"},
    })
    return cfg


def preparar(ajustes: dict, revision: bool = False) -> configparser.ConfigParser:
    asistente.configurar(rutas.carpeta_trabajo(), rutas.recurso("MAPAS"), rutas.recurso("app", "panel.js"),
                         ajustes["hoja"], revision)
    return armar_config(ajustes)


def _ruta_ajustes() -> Path:
    return rutas.carpeta_datos() / "ajustes.json"


def leer_ajustes() -> dict:
    try:
        return json.loads(_ruta_ajustes().read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def guardar_ajustes(a: dict) -> None:
    _ruta_ajustes().write_text(json.dumps(a, ensure_ascii=False, indent=1), encoding="utf-8")


class _Mensajes(QObject):
    linea = Signal(str)


# ------------------------------------------------------------------ ventana
class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 900, 640)
        self.ajustes = leer_ajustes()
        self.trabajo = None

        self.mensajes = _Mensajes()
        self.mensajes.linea.connect(self._agregar_linea)
        asistente.SALIDA = self.mensajes.linea.emit      # los mensajes del asistente llegan aquí (de otro hilo)

        f1 = QHBoxLayout()
        f1.addWidget(QLabel("<b>1.</b> Excel:"))
        self.lbl_excel = QLabel("(ninguno)")
        f1.addWidget(self.lbl_excel, 1)
        self.boton("Elegir Excel…", self.elegir_excel, f1)
        self.cuerpo.addLayout(f1)

        f2 = QHBoxLayout()
        f2.addWidget(QLabel("<b>2.</b> Pestaña:"))
        self.combo = QComboBox()
        self.combo.setMinimumWidth(240)
        self.combo.currentTextChanged.connect(self._hoja_cambiada)
        f2.addWidget(self.combo)
        self.chk_revision = QCheckBox("Modo revisión (recorrer otra vez lo ya hecho)")
        f2.addWidget(self.chk_revision)
        f2.addStretch(1)
        self.cuerpo.addLayout(f2)

        f3 = QHBoxLayout()
        self.b_empezar = self.boton("▶  3. Abrir el SIGM y empezar", self.empezar, f3)
        self.b_empezar.setMinimumHeight(38)
        self.b_detener = self.boton("Detener", self.detener, f3)
        self.b_detener.setEnabled(False)
        self.boton("Abrir mi carpeta (respaldos, reportes)", lambda: self.abrir(rutas.carpeta_trabajo()), f3)
        f3.addStretch(1)
        self.cuerpo.addLayout(f3)

        ayuda = QLabel("Se abre Edge: inicie sesión y entre a Participación Ciudadana > Elecciones Barriales. "
                       "Aparece el panel azul. El botón Guardar/Actualizar lo presiona SOLO usted; el asistente "
                       "escribe en el Excel lo que se guardó (longitud, latitud, barrio y OK). "
                       "Cierre el Excel mientras trabaja.")
        ayuda.setWordWrap(True)
        self.cuerpo.addWidget(ayuda)
        self.texto = QPlainTextEdit()
        self.texto.setReadOnly(True)
        self.cuerpo.addWidget(self.texto, 1)

        if self.ajustes.get("excel") and Path(self.ajustes["excel"]).exists():
            self._cargar_excel(self.ajustes["excel"])

    # ---------------------------------------------------------- Excel y pestaña
    def elegir_excel(self):
        inicio = str(Path(self.ajustes.get("excel", "")).parent) if self.ajustes.get("excel") else str(rutas.documentos())
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir el Excel de actores", inicio, "Excel (*.xlsx *.xlsm)")
        if ruta:
            self._cargar_excel(ruta)

    def _cargar_excel(self, ruta: str):
        try:
            hojas = hojas_de_trabajo(ruta)
        except Exception as e:  # noqa: BLE001
            return self.error(f"No pude abrir el Excel (¿está abierto o dañado?):\n{e}")
        if not hojas:
            return self.error("Ese Excel no tiene ninguna pestaña con las columnas Apellidos, Nombres y Latitud.")
        self.ajustes["excel"] = ruta
        self.lbl_excel.setText(ruta)
        self.combo.blockSignals(True)
        self.combo.clear()
        self.combo.addItems(hojas)
        self.combo.blockSignals(False)
        self.combo.setCurrentText(hoja_sugerida(hojas, self.ajustes.get("hoja", "")))
        self._hoja_cambiada(self.combo.currentText())

    def _hoja_cambiada(self, hoja: str):
        if hoja:
            self.ajustes["hoja"] = hoja
            guardar_ajustes(self.ajustes)

    # ---------------------------------------------------------- trabajo
    def empezar(self):
        if not self.ajustes.get("excel") or not self.ajustes.get("hoja"):
            return self.aviso("Primero elija el Excel y la pestaña.")
        if not Path(self.ajustes["excel"]).exists():
            return self.error("No encuentro el Excel. Elíjalo otra vez.")
        guardar_ajustes(self.ajustes)
        self.texto.clear()
        cfg = preparar(self.ajustes, self.chk_revision.isChecked())
        self._agregar_linea(f"Excel: {self.ajustes['excel']}  ·  Pestaña: {self.ajustes['hoja']}"
                            + ("  ·  MODO REVISIÓN" if self.chk_revision.isChecked() else ""))
        self.b_empezar.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.combo.setEnabled(False)
        self.chk_revision.setEnabled(False)

        def trabajo(t, cfg):
            try:
                return asistente.correr(cfg, parar=lambda: t.parar)
            except SystemExit as e:          # errores con mensaje para la persona
                return "⚠ " + str(e)

        self.trabajo = self.en_segundo_plano(trabajo, cfg, al_terminar=self._terminado,
                                             al_fallar=self._fallo)
        self.barra.setMaximum(0)            # barra "ocupado" mientras el navegador está abierto
        self.estado.setText("Trabajando en el navegador…")

    def detener(self):
        if self.trabajo is not None:
            self.trabajo.parar = True
            self.estado.setText("Cerrando el navegador…")

    def _listo(self):
        self.trabajo = None
        self.b_empezar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.combo.setEnabled(True)
        self.chk_revision.setEnabled(True)

    def _terminado(self, resumen):
        self._listo()
        if resumen:
            self._agregar_linea(str(resumen))
            self.estado.setText(str(resumen))
            if str(resumen).startswith("⚠"):
                self.error(str(resumen)[2:])

    def _fallo(self, texto):
        self._listo()
        self._agregar_linea(texto)
        self.error(texto)

    def _agregar_linea(self, linea: str):
        self.texto.appendPlainText(linea)

    def guardar_estado(self):
        guardar_ajustes(self.ajustes)


# ------------------------------------------------------------------ diagnóstico (datos FICTICIOS)
def diagnostico(silencioso: bool) -> int:
    import openpyxl
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    xl = tmp / "actores_prueba.xlsx"

    def crear():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DireccionSD"
        ws.append(["Apellidos", "Nombres", "Direccion", "Longitud", "Latitud", "Busqueda"])
        ws.append(["PRUEBA FICTICIA", "ANA", "SD", "-78.1188987", "0.3517559", "CALLE OLMEDO"])
        wb.save(xl)
        return xl.exists()

    dg.prueba("Crear Excel de prueba", crear)
    dg.prueba("Encontrar la pestaña DireccionSD", lambda: hojas_de_trabajo(xl) == ["DireccionSD"])
    ajustes = {"excel": str(xl), "hoja": "DireccionSD"}

    def cola():
        asistente.configurar(tmp, rutas.recurso("MAPAS"), rutas.recurso("app", "panel.js"), "DireccionSD")
        a = asistente.Asistente(armar_config(ajustes))
        a.cargar_sistema([{"id": "1", "apellidos": "PRUEBA FICTICIA", "nombres": "ANA", "direccion": "",
                           "latitud": "0.3517559", "longitud": "-78.1188987", "sector1Name": "SAGRARIO",
                           "sector2Name": "", "identificacion": "0000000000"}],
                         [{"v": "", "t": "Seleccione"}, {"v": "9", "t": "BARRIO DE PRUEBA - SAGRARIO"}])
        it = a.estado_panel()["item"]
        return it["busqueda"] == "CALLE OLMEDO" and it["busquedas"][0].startswith("CALLE OLMEDO")
    dg.prueba("Usar la columna Busqueda", cola)

    def mapas():
        from .mapas import Mapas
        m = Mapas(str(rutas.recurso("MAPAS")))
        return m.ok and bool(m.barrio(0.3517559, -78.1188987)) and m.diagnostico_visor(log=lambda *_: None)
    dg.prueba("Mapas de barrios y hojas del PDF", mapas)

    def navegador():
        from playwright._impl._driver import compute_driver_executable
        exe, _ = compute_driver_executable()
        return Path(exe).exists()
    dg.prueba("Motor del navegador", navegador)
    dg.prueba("Edge en esta PC", lambda: asistente.buscar_exe("msedge") or "no hay Edge (se usará Chrome)")
    from piezas import arranque_qt

    def sin_problema(problemas):
        if problemas:
            raise RuntimeError("; ".join(problemas[:5]))
        return True
    dg.prueba("Archivos del programa completos", lambda: sin_problema(arranque_qt.revisar_archivos()))
    dg.prueba("Parte de ventanas (Qt) carga bien", lambda: sin_problema([m for m in [arranque_qt.probar_plugin()] if m]))
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
