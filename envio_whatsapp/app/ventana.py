"""Ventana de Envio WhatsApp: configuración, elegir Excel, simular y enviar (en segundo plano)."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtWidgets import (QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit,
                               QSpinBox, QTableWidget, QTableWidgetItem)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE
TITULOS = [t for t, _ in nucleo.COLUMNAS]


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, ancho=1150, alto=720)
        self.cfg = nucleo.cargar_config(rutas.carpeta_datos())
        self.excel: Path | None = None
        self.filas: list[dict] = []

        caja = QGroupBox("1. Configuración (datos del panel de Meta > WhatsApp > Configuración de la API)")
        form = QFormLayout(caja)
        self.e_token = QLineEdit(self.cfg.token)
        self.e_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.e_token.setPlaceholderText("Pegue aquí el token de acceso (no lo comparta)")
        self.e_phone = QLineEdit(self.cfg.phone_number_id)
        self.e_version = QLineEdit(self.cfg.version_api)
        self.e_plantilla = QLineEdit(self.cfg.plantilla)
        self.e_idioma = QLineEdit(self.cfg.idioma)
        self.e_maximo = QSpinBox()
        self.e_maximo.setRange(1, 250)
        self.e_maximo.setValue(int(self.cfg.maximo))
        form.addRow("Token de acceso:", self.e_token)
        form.addRow("Phone Number ID:", self.e_phone)
        form.addRow("Versión de la API:", self.e_version)
        form.addRow("Plantilla aprobada:", self.e_plantilla)
        form.addRow("Idioma de la plantilla:", self.e_idioma)
        form.addRow("Máximo por envío:", self.e_maximo)
        fila_cfg = QHBoxLayout()
        self.boton("Guardar configuración", self.guardar_config, fila_cfg)
        fila_cfg.addStretch(1)
        form.addRow(fila_cfg)
        self.cuerpo.addWidget(caja)

        caja2 = QGroupBox("2. Lista de contactos (Excel con columnas nombre, telefono, consentimiento)")
        f2 = QHBoxLayout(caja2)
        self.boton("Crear Excel en blanco", self.crear_excel, f2)
        self.boton("Elegir Excel...", self.elegir_excel, f2)
        self.l_excel = QLabel("Ningún Excel elegido")
        f2.addWidget(self.l_excel, 1)
        self.cuerpo.addWidget(caja2)

        f3 = QHBoxLayout()
        self.boton("3. Simular (no envía nada)", lambda: self.correr(False), f3)
        self.boton("4. ENVIAR de verdad", lambda: self.correr(True), f3)
        self.boton("Abrir carpeta de registros", lambda: self.abrir(rutas.carpeta_trabajo()), f3)
        f3.addStretch(1)
        self.cuerpo.addLayout(f3)

        self.tabla = QTableWidget(0, len(TITULOS))
        self.tabla.setHorizontalHeaderLabels(TITULOS)
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.cuerpo.addWidget(self.tabla, 1)

    # ------------------------------------------------------------ configuración
    def leer_formulario(self) -> nucleo.Config:
        return nucleo.Config(token=self.e_token.text().strip(), phone_number_id=self.e_phone.text().strip(),
                             version_api=self.e_version.text().strip() or "v25.0",
                             plantilla=self.e_plantilla.text().strip(), idioma=self.e_idioma.text().strip() or "es",
                             maximo=self.e_maximo.value(), pausa=self.cfg.pausa)

    def guardar_config(self):
        self.cfg = self.leer_formulario()
        nucleo.guardar_config(self.cfg, rutas.carpeta_datos())
        self.estado.setText("Configuración guardada.")

    # ------------------------------------------------------------ Excel
    def crear_excel(self):
        ruta = rutas.carpeta_trabajo() / "contactos.xlsx"
        if ruta.exists() and not self.pregunta(f"Ya existe {ruta.name}. ¿Reemplazarlo por uno en blanco?"):
            return
        try:
            nucleo.crear_excel_en_blanco(ruta)
        except PermissionError:
            return self.error("Cierre el Excel de contactos y vuelva a intentar.")
        self.excel = ruta
        self.l_excel.setText(str(ruta))
        self.abrir(ruta)

    def elegir_excel(self):
        r, _ = QFileDialog.getOpenFileName(self, "Elegir Excel de contactos", str(rutas.carpeta_trabajo()),
                                           "Excel (*.xlsx)")
        if r:
            self.excel = Path(r)
            self.l_excel.setText(r)

    # ------------------------------------------------------------ envío
    def correr(self, real: bool):
        if self.ocupado():
            return self.aviso("Espere a que termine el envío en curso.")
        if self.excel is None:
            return self.aviso("Primero elija el Excel de contactos (paso 2).")
        cfg = self.leer_formulario()
        if real and cfg.falta():
            return self.error(cfg.falta())
        try:
            contactos = nucleo.leer_contactos(self.excel)
        except PermissionError:
            return self.error("Cierre el Excel de contactos y vuelva a intentar.")
        except Exception as e:  # noqa: BLE001
            return self.error(f"No pude leer el Excel:\n{e}")
        if not contactos:
            return self.aviso("El Excel no tiene contactos.")
        if real and not self.pregunta(f"Se enviará la plantilla '{cfg.plantilla}' a hasta {cfg.maximo} "
                                      f"contactos con consentimiento SI.\n\n¿Enviar ahora?"):
            return
        self.cfg = cfg
        nucleo.guardar_config(cfg, rutas.carpeta_datos())
        self.estado.setText("Enviando..." if real else "Simulando...")
        self.en_segundo_plano(nucleo.procesar, contactos, cfg, real,
                              al_terminar=lambda filas: self.mostrar(filas, real))

    def mostrar(self, filas: list[dict], real: bool):
        self.filas = filas
        self.tabla.setRowCount(len(filas))
        for i, f in enumerate(filas):
            for j, c in enumerate(nucleo.CLAVES):
                it = QTableWidgetItem(str(f[c]))
                if f["estado"] not in nucleo.ESTADOS_BIEN:
                    it.setBackground(vq.AMARILLO)
                self.tabla.setItem(i, j, it)
        self.tabla.resizeColumnsToContents()
        tipo = "envio" if real else "simulacion"
        ruta = rutas.carpeta_trabajo() / f"registro {tipo} {dt.datetime.now():%Y-%m-%d %H%M%S}.xlsx"
        nucleo.guardar_registro(filas, ruta)
        self.estado.setText(f"{nucleo.resumen(filas)}   ·   Registro: {ruta.name}")
        if real:
            self.aviso("Envío terminado.\n\n" + nucleo.resumen(filas) +
                       "\n\nACEPTADO = Meta recibió el pedido. Confirme en los teléfonos que llegó.")


def diagnostico(silencioso: bool) -> int:
    """Solo datos FICTICIOS y sin internet (el envío se reemplaza por uno de mentira)."""
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    dg.prueba("Normalizar celular", lambda: nucleo.normalizar_telefono("0991234567") == "593991234567")
    ruta = dg.prueba("Crear Excel en blanco", lambda: nucleo.crear_excel_en_blanco(tmp / "c.xlsx"))
    contactos = dg.prueba("Leer Excel", lambda: nucleo.leer_contactos(ruta))
    contactos = [dict(c, consentimiento="SI") for c in (contactos or [])]   # el ejemplo viene con NO
    falso = lambda cfg, tel: {"estado": "ACEPTADO", "codigo_http": 200, "message_id": "wamid.PRUEBA", "error": ""}  # noqa: E731
    cfg = nucleo.Config(token="x", phone_number_id="1", pausa=0)
    filas = dg.prueba("Envío simulado", lambda: nucleo.procesar(None, contactos or [], cfg, True, enviar=falso))
    dg.prueba("Resultado", lambda: bool(filas) and filas[0]["estado"] == "ACEPTADO")
    dg.prueba("Guardar registro", lambda: nucleo.guardar_registro(filas or [], tmp / "r.xlsx").exists())
    dg.prueba("Configuración", lambda: nucleo.cargar_config(tmp).version_api)
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
