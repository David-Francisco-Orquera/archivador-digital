"""Ventana del buscador de arbitraje: la lectura va en segundo plano y el cierre es completo (VentanaBase)."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import (QApplication, QCheckBox, QDialog, QDoubleSpinBox, QHBoxLayout, QLabel, QPushButton,
                               QSpinBox, QTableWidget, QTableWidgetItem, QVBoxLayout)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, VERSION, lectores, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE

AVISO = ("Solo muestra posibles arbitrajes; no apuesta ni entra a ninguna cuenta. Las cuotas cambian en "
         "segundos: confirme cada cuota en la casa antes de apostar.")


def leer_sin_navegador(t):
    casas = lectores.cargar_casas()
    return casas, *lectores.leer_todas(t, casas)


def leer_con_navegador(nav, casa: dict, eventos: list, vivo: bool = False, extras: bool = True) -> dict:
    """Abre una casa con el navegador, entiende lo que cargó y devuelve su línea de estado.
    extras=True: después abre también sus otras páginas de deporte (baloncesto, tenis...). El grabador no."""
    r = nav.leer(casa)
    nombre = casa.get("casa", "")
    est = {"casa": nombre, "estado": r["estado"], "detalle": r.get("detalle", "")}
    if r["estado"] == "Abrió" and extras and not vivo:
        otras = 0
        for url in lectores.paginas_extra(casa, r["capturas"]):
            if getattr(nav, "parar", lambda: False)():
                break
            r2 = nav.leer(dict(casa, pagina=url, ir_a_deportes=False))
            if r2.get("estado") == "Abrió":
                r["capturas"] = list(r["capturas"]) + list(r2.get("capturas") or [])
                otras += 1
        if otras:
            est["detalle"] = (est["detalle"] + f" Leyó {otras} página(s) de otros deportes.").strip()
    if r["estado"] == "Abrió":
        evs, _ = lectores.eventos_de_capturas(r["capturas"], nombre, vivo)
        evs = lectores.sin_repetidos(evs)
        if r["capturas"]:
            from . import navegador
            navegador.guardar_capturas(nombre, r["capturas"])
        if evs:
            est.update(estado="Leída" + (" (lector general: revisar)" if all(e.general for e in evs) else ""),
                       eventos=len(evs))
        elif r["capturas"]:
            est.update(estado="Sin lector aún", detalle=(
                f"Guardé lo que cargó su página en respuestas\\{nombre} navegador.json: mándelo para hacer su lector. "
                + est["detalle"]).strip())
        else:
            est.update(estado="Sin datos", detalle=("La página abrió, pero no cargó cuotas que el programa pueda ver. "
                                                    + est["detalle"]).strip())
        eventos += evs
        if not vivo:
            lectores.recordar(nombre, evs, est)
    return est


def clave_arbitraje(a) -> tuple:
    """Lo que hace única a una surebet entre una búsqueda y la siguiente (aunque la cuota se mueva un poco)."""
    return (a.evento, a.mercado, tuple((x.resultado, x.casa) for x in a.apuestas))


def urls_de_casas(arb) -> tuple[list[str], list[str]]:
    """Páginas (de casas.json) de las casas de una apuesta: (direcciones, casas sin página)."""
    paginas = {c.get("casa"): c.get("pagina", "") for c in lectores.cargar_casas()}
    urls, sin = [], []
    for nombre in dict.fromkeys(x.casa for x in arb.apuestas):
        u = paginas.get(nombre, "")
        (urls if u.startswith("https://") else sin).append(u if u.startswith("https://") else nombre)
    return urls, sin


def pedir_persona_dialogo(padre, page, casa: str, motivo: str) -> bool:
    """Muestra el navegador para que la persona confirme ELLA MISMA (edad, términos). Devuelve si sigue."""
    from PySide6.QtWebEngineWidgets import QWebEngineView
    d = QDialog(padre)
    d.setWindowTitle(f"{casa}: confirme usted en la página")
    d.resize(1100, 750)
    caja = QVBoxLayout(d)
    caja.addWidget(QLabel(f"{casa} pide confirmar algo antes de mostrar sus cuotas (por ejemplo su edad). "
                          "El programa no lo confirma por usted: si está de acuerdo, hágalo usted en la página "
                          "y luego pulse «Listo, seguir». No inicie sesión ni apueste aquí."))
    vista = QWebEngineView(d)
    vista.setPage(page)
    caja.addWidget(vista, 1)
    fila = QHBoxLayout()
    seguir, saltar = QPushButton("Listo, seguir"), QPushButton("Saltar esta casa")
    seguir.clicked.connect(d.accept)
    saltar.clicked.connect(d.reject)
    fila.addStretch(1)
    fila.addWidget(saltar)
    fila.addWidget(seguir)
    caja.addLayout(fila)
    ok = d.exec() == QDialog.DialogCode.Accepted
    d.deleteLater()
    return ok


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION)
        self.arbitrajes: list = []
        self.buscando = False
        self.cerrada = False
        self.estado_casas: list[dict] = []
        self.vistas: set | None = None      # surebets de la búsqueda anterior (para avisar las nuevas)
        self.nuevas: set = set()
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Monto total a repartir ($):"))
        self.monto = QDoubleSpinBox()
        self.monto.setRange(1, 100000)
        self.monto.setValue(100)
        fila.addWidget(self.monto)
        fila.addWidget(QLabel("Ganancia mínima (%):"))
        self.minimo = QDoubleSpinBox()
        self.minimo.setRange(0, 50)
        self.minimo.setDecimals(2)
        self.minimo.setValue(0.5)
        fila.addWidget(self.minimo)
        self.boton("Buscar arbitrajes", self.buscar, fila)
        self.boton("Guardar Excel", self.guardar, fila)
        self.boton("Cuotas a mano...", lambda: self.abrir(lectores.carpeta_manual()), fila,
                   tip="Carpeta para poner cuotas copiadas a mano en archivos .csv")
        self.boton("Casas...", lambda: self.abrir(lectores.archivo_casas().parent), fila,
                   tip="casas.json: qué casas se leen")
        self.boton("Abrir casas de la apuesta", self.abrir_casas, fila,
                   tip="Abre en su navegador las páginas de las casas de la fila elegida, para apostar usted mismo "
                       "(también con doble clic en la fila)")
        self.boton("Grabador 24/7...", self.configurar_grabador, fila,
                   tip="Deja esta computadora grabando las cuotas de Ecuador y mandándolas a su servidor")
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)
        fila2 = QHBoxLayout()
        self.repetir = QCheckBox("Buscar solo cada")
        self.repetir.setToolTip("Vuelve a buscar sola cada tantos minutos y suena cuando aparece una surebet nueva")
        self.repetir.toggled.connect(self._cambio_repetir)
        fila2.addWidget(self.repetir)
        self.minutos = QSpinBox()
        self.minutos.setRange(1, 120)
        self.minutos.setValue(5)
        self.minutos.setSuffix(" min")
        fila2.addWidget(self.minutos)
        self.proxima = QLabel("")
        fila2.addWidget(self.proxima)
        fila2.addStretch(1)
        self.cuerpo.addLayout(fila2)
        self.reloj = QTimer(self)
        self.reloj.setSingleShot(True)
        self.reloj.timeout.connect(self.buscar)
        aviso = QLabel(AVISO)
        aviso.setWordWrap(True)
        self.cuerpo.addWidget(aviso)
        self.casas = QLabel("")
        self.casas.setWordWrap(True)
        self.cuerpo.addWidget(self.casas)
        self.tabla = QTableWidget(0, len(nucleo.COLUMNAS))
        self.tabla.setHorizontalHeaderLabels([t for _, t, _ in nucleo.COLUMNAS])
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.tabla.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.tabla.cellDoubleClicked.connect(lambda fila_, _col: self.abrir_casas(fila_))
        self.cuerpo.addWidget(self.tabla, 1)
        lectores.cargar_casas()

    def buscar(self):
        if self.buscando or self.cerrada:
            return
        self.reloj.stop()
        self.proxima.setText("")
        self.buscando = True
        self.en_segundo_plano(leer_sin_navegador, al_terminar=self._con_navegador, al_fallar=self._fallo)

    def _fallo(self, mensaje):
        self.buscando = False
        if self.repetir.isChecked():      # buscando solo: el error no se queda esperando un clic
            self.estado.setText(f"No se pudo buscar ({mensaje[:120]}). Se vuelve a intentar.")
            self._programar()
        else:
            self.error(mensaje)

    def _cambio_repetir(self, activo: bool):
        if not activo:
            self.reloj.stop()
            self.proxima.setText("")
        elif not self.buscando:
            self.buscar()

    def _programar(self):
        """Deja lista la próxima búsqueda si «Buscar solo cada» está marcado."""
        if not self.repetir.isChecked() or self.cerrada:
            return
        self.reloj.start(self.minutos.value() * 60_000)
        cuando = dt.datetime.now() + dt.timedelta(minutes=self.minutos.value())
        self.proxima.setText(f"Próxima búsqueda: {cuando:%H:%M}")

    def _con_navegador(self, leido):
        """Las casas que se abren en el navegador, una por una (en el hilo de la ventana)."""
        casas, eventos, estado = leido
        por_navegador = [c for c in casas if c.get("tipo") == "navegador" and c.get("activa")]
        nav = None
        try:
            for i, c in enumerate(por_navegador, start=1):
                if self.cerrada:
                    break
                m = lectores.de_memoria(c["casa"])
                if m:
                    eventos += m[0]
                    estado.append(m[1])
                    continue
                self.estado.setText(f"Abriendo {c['casa']} en el navegador ({i} de {len(por_navegador)})...")
                if nav is None:
                    from . import navegador
                    nav = navegador.Navegador(pedir_persona=self.pedir_persona, parar=lambda: self.cerrada)
                est = leer_con_navegador(nav, c, eventos)
                estado.append(est)
        except Exception as e:  # noqa: BLE001  el navegador que falla no tumba el programa
            estado.append({"casa": "Navegador", "estado": "No se pudo", "detalle": str(e)[:200]})
        finally:
            if nav is not None:
                nav.cerrar()
        if self.cerrada:
            self.buscando = False
            return
        # Juntar miles de partidos toma unos segundos: en segundo plano, para que la ventana no se congele.
        monto, minimo = self.monto.value(), self.minimo.value()
        self.estado.setText(f"Juntando {len(eventos)} partidos entre casas y calculando...")

        def calcular(_t):
            return nucleo.buscar_arbitrajes(eventos, monto=monto, minimo_pct=minimo)

        def listo(arbs):
            self.buscando = False
            self.mostrar((arbs, estado))
            self._programar()
        self.en_segundo_plano(calcular, al_terminar=listo, al_fallar=self._fallo)

    def closeEvent(self, e):
        super().closeEvent(e)
        self.cerrada = e.isAccepted()
        if self.cerrada:
            self.reloj.stop()   # la casa que se está leyendo en el navegador se deja de esperar

    def pedir_persona(self, page, casa: str, motivo: str) -> bool:
        """Muestra el navegador para que la persona confirme ELLA MISMA (edad, términos). Devuelve si sigue."""
        return pedir_persona_dialogo(self, page, casa, motivo)

    def configurar_grabador(self):
        from . import grabador
        if grabador.configurar(self):
            grabador.lanzar_en_segundo_plano()
            self.aviso("El grabador quedó trabajando en segundo plano (ícono junto al reloj de Windows). "
                       "Arranca solo cada vez que se prende esta computadora. Puede cerrar esta ventana.")

    def mostrar(self, resultado):
        self.arbitrajes, self.estado_casas = resultado
        self.casas.setText("  |  ".join(f"{e['casa']}: {e['estado']}"
                                        + (f" ({e['eventos']} partidos)" if e.get("eventos") else "")
                                        for e in self.estado_casas))
        claves = [clave_arbitraje(a) for a in self.arbitrajes]
        primera = self.vistas is None
        self.nuevas = set(claves) - self.vistas if self.vistas is not None else set()
        self.vistas = set(claves)
        filas = [nucleo.fila(a) for a in self.arbitrajes]
        self.tabla.setRowCount(len(filas))
        for i, f in enumerate(filas):
            nueva = claves[i] in self.nuevas
            for j, (c, _, _) in enumerate(nucleo.COLUMNAS):
                texto = str(f[c])
                if nueva and c == "ganancia_pct":
                    texto = "NUEVA  " + texto
                it = QTableWidgetItem(texto)
                if f["revisar"]:
                    it.setBackground(vq.AMARILLO)
                if nueva:
                    letra = it.font()
                    letra.setBold(True)
                    it.setFont(letra)
                self.tabla.setItem(i, j, it)
        self.tabla.resizeRowsToContents()
        hora_ = dt.datetime.now().strftime("%H:%M")
        if self.nuevas:
            QApplication.beep()
            QApplication.alert(self)        # la ventana parpadea en la barra de tareas
            self.estado.setText(f"{hora_}: {len(self.nuevas)} surebet(s) NUEVA(S) de {len(filas)}.")
        elif filas:
            self.estado.setText(f"{hora_}: {len(filas)} surebet(s)" + ("." if primera else ", ninguna nueva."))
        elif self.repetir.isChecked():      # buscando solo: sin ventanas que esperen un clic
            self.estado.setText(f"{hora_}: sin surebets en este momento.")
        else:
            self.aviso("No se encontraron arbitrajes con esas condiciones en este momento.")

    def abrir_casas(self, fila_=None):
        """Abre en el navegador de Windows la página de cada casa de la apuesta elegida. El programa no apuesta:
        la apuesta la hace usted en la casa, con su cuenta."""
        if not isinstance(fila_, int):
            fila_ = self.tabla.currentRow()
        if not self.arbitrajes or not 0 <= fila_ < len(self.arbitrajes):
            return self.aviso("Elija primero una fila de la tabla.")
        urls, sin = urls_de_casas(self.arbitrajes[fila_])
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        for u in urls:
            QDesktopServices.openUrl(QUrl(u))
        if sin:
            self.aviso("Sin página guardada para: " + ", ".join(sin) + ". Búsquela usted en esa casa.")

    def guardar(self):
        if not self.estado_casas:
            return self.aviso("Primero busque arbitrajes.")
        ruta = rutas.carpeta_trabajo() / f"Arbitrajes {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
        self.abrir(nucleo.guardar_excel(self.arbitrajes, self.estado_casas, ruta))


def diagnostico(silencioso: bool) -> int:
    """Se prueba con cuotas FICTICIAS y sin internet (nunca casas reales)."""
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    (tmp / "a.csv").write_text(
        "casa,deporte,local,visita,inicio,mercado,resultado,cuota\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,1,2.60\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,X,3.10\n"
        "Casa A,Futbol,Equipo Uno FC,Equipo Dos,31/12/2030 20:00,1X2,2,2.70\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,1,2.20\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,X,3.80\n"
        "Casa B,Futbol,Equipo Uno,Equipo Dos SC,31/12/2030 20:10,1X2,2,3.30\n", encoding="utf-8")
    eventos = dg.prueba("Leer cuotas de archivo", lambda: lectores.leer_carpeta_manual(tmp))
    arbs = dg.prueba("Encontrar el arbitraje", lambda: nucleo.buscar_arbitrajes(eventos or []) or False)
    dg.prueba("Ganancia correcta", lambda: bool(arbs) and round(arbs[0].porcentaje, 1) == 5.2)
    dg.prueba("Leer formato Altenar", lambda: len(lectores.leer_altenar_json({
        "events": [{"id": 1, "competitorIds": [10, 11], "marketIds": [5], "startDate": "2030-12-31T20:00:00Z"}],
        "competitors": [{"id": 10, "name": "Uno"}, {"id": 11, "name": "Dos"}],
        "markets": [{"id": 5, "typeId": 1, "name": "1x2", "oddIds": [7, 8, 9]}],
        "odds": [{"id": 7, "typeId": 1, "price": 2}, {"id": 8, "typeId": 2, "price": 3},
                 {"id": 9, "typeId": 3, "price": 4}]}, "X")) == 1)
    dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(arbs or [], [{"casa": "Casa A", "estado": "Leída"}],
                                                            tmp / "p.xlsx").exists())
    from . import grabador
    dg.prueba("Armar envío del grabador", lambda: len(grabador.armar_envio(
        eventos or [], [], dt.datetime(2030, 12, 31, tzinfo=dt.timezone.utc), "PC")["eventos"]) == len(eventos or []) > 0)
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE)
