"""GRABADOR 24/7: el Buscador de arbitraje trabajando solo, escondido, en una computadora con internet de Ecuador.

Cada 10 minutos (y apenas se prende la computadora) lee las casas de Ecuador, también su sección EN VIVO
(para el medio tiempo), y manda las cuotas al Monitor de arbitraje del servidor, que las junta con las casas
internacionales y arma el informe. Si el servidor no responde, guarda los envíos en una cola y los manda
cuando vuelve la conexión.

Mismas reglas que el buscador: nunca inicia sesión, nunca apuesta, no salta verificaciones de "no soy robot".
Si una casa pide confirmar la edad, la persona la confirma ELLA MISMA una vez («Confirmar casas» en el ícono);
el navegador del grabador la recuerda.
"""
from __future__ import annotations

import datetime as dt
import json
import socket
import sys
import urllib.error
import urllib.request
from pathlib import Path

from piezas import rutas

from . import EXE, NOMBRE, VERSION, lectores

UTC = dt.timezone.utc
CADA_MIN = 10
REINTENTO_MIN = 2            # si hay envíos en cola, se reintenta cada 2 minutos
MAX_COLA = 500
CLAVE_ARRANQUE = "BuscadorArbitrajeGrabador"
AGENTE = f"BuscadorArbitraje/{VERSION} (grabador)"


# ---------------------------------------------------------------- ajustes
def archivo_config() -> Path:
    return rutas.carpeta_datos() / "grabador.json"


def cargar_config() -> dict:
    cfg = {"servidor": "", "token": "", "cada_min": CADA_MIN, "pc": socket.gethostname()[:40], "arranque": True}
    try:
        cfg.update(json.loads(archivo_config().read_text(encoding="utf-8")))
    except (OSError, ValueError):
        pass
    return cfg


def guardar_config(cfg: dict) -> None:
    archivo_config().write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def configurado(cfg: dict) -> bool:
    return bool(cfg.get("servidor", "").startswith("https://") and cfg.get("token"))


# ---------------------------------------------------------------- envío
def evento_a_dict(e) -> dict:
    return {"casa": e.casa, "deporte": e.deporte, "local": e.local, "visita": e.visita,
            "inicio": e.inicio.isoformat() if e.inicio else "", "liga": e.liga, "cuotas": e.cuotas}


def armar_envio(eventos: list, estado: list[dict], momento: dt.datetime, pc: str) -> dict:
    return {"pc": pc, "version": VERSION, "momento": momento.astimezone(UTC).isoformat(timespec="seconds"),
            "casas": [{k: e.get(k, "") for k in ("casa", "estado", "detalle", "eventos")} for e in estado],
            "eventos": [evento_a_dict(e) for e in eventos]}


def carpeta_cola() -> Path:
    d = rutas.carpeta_datos() / "grabador_pendientes"
    d.mkdir(parents=True, exist_ok=True)
    return d


def encolar(datos: dict) -> Path:
    cola = carpeta_cola()
    ruta = cola / f"{datos['momento'].replace(':', '').replace('+', '_')}.json"
    ruta.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
    viejos = sorted(cola.glob("*.json"))
    for v in viejos[:-MAX_COLA]:                     # no crece sin fin si el servidor no vuelve
        v.unlink(missing_ok=True)
    return ruta


def enviar(cfg: dict, datos: dict, espera: float = 30) -> tuple[bool, str, bool]:
    """(enviado, mensaje, vale_la_pena_reintentar)."""
    url = cfg["servidor"].rstrip("/") + "/cuotas"
    cuerpo = json.dumps(datos, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=cuerpo, method="POST", headers={
        "Content-Type": "application/json", "Authorization": f"Bearer {cfg['token']}", "User-Agent": AGENTE})
    try:
        with urllib.request.urlopen(req, timeout=espera) as r:
            return r.status == 200, "enviado", r.status != 200
    except urllib.error.HTTPError as e:
        if e.code == 401:
            return False, "el servidor no aceptó la clave (revise «Configurar»)", True
        if e.code in (400, 413):
            return False, f"el servidor rechazó el envío ({e.code})", False
        return False, f"el servidor respondió {e.code}", True
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        return False, f"sin conexión con el servidor ({str(e)[:80]})", True


def vaciar_cola(cfg: dict) -> tuple[int, int, str]:
    """Manda lo pendiente, del más viejo al más nuevo. Para en el primer fallo de conexión.
    Devuelve (enviados, quedan, último problema)."""
    enviados, problema = 0, ""
    archivos = sorted(carpeta_cola().glob("*.json"))
    for i, ruta in enumerate(archivos):
        try:
            datos = json.loads(ruta.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            ruta.unlink(missing_ok=True)
            continue
        ok, msg, reintentar = enviar(cfg, datos)
        if ok or not reintentar:
            ruta.unlink(missing_ok=True)
            enviados += ok
            problema = "" if ok else msg
            continue
        return enviados, len(archivos) - i, msg
    return enviados, 0, problema


def probar_servidor(url: str, espera: float = 15) -> str:
    """'' si el servidor responde; si no, el problema."""
    if not url.startswith("https://"):
        return "La dirección debe empezar con https://"
    try:
        with urllib.request.urlopen(urllib.request.Request(url.rstrip("/") + "/salud",
                                                           headers={"User-Agent": AGENTE}), timeout=espera) as r:
            return "" if r.status == 200 else f"respondió {r.status}"
    except Exception as e:  # noqa: BLE001
        return str(e)[:200]


# ---------------------------------------------------------------- arrancar con Windows
def comando() -> list[str]:
    """Cómo se abre este programa en modo grabador (el .exe, o pythonw con el .pyw en desarrollo)."""
    if getattr(sys, "frozen", False):
        return [sys.executable, "--grabador"]
    pyw = Path(sys.executable).with_name("pythonw.exe")
    exe = str(pyw if pyw.exists() else sys.executable)
    return [exe, str(Path(__file__).resolve().parents[1] / f"{EXE}.pyw"), "--grabador"]


def poner_arranque(activo: bool) -> bool:
    """Arranque con Windows por el registro del usuario (sin ventana negra). False si no es Windows."""
    if sys.platform != "win32":
        return False
    import winreg
    ruta = r"Software\Microsoft\Windows\CurrentVersion\Run"
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ruta, 0, winreg.KEY_SET_VALUE) as k:
        if activo:
            winreg.SetValueEx(k, CLAVE_ARRANQUE, 0, winreg.REG_SZ, " ".join(f'"{p}"' for p in comando()))
        else:
            try:
                winreg.DeleteValue(k, CLAVE_ARRANQUE)
            except FileNotFoundError:
                pass
    return True


def lanzar_en_segundo_plano() -> None:
    from piezas import sin_consola
    sin_consola.abrir(comando())


# ---------------------------------------------------------------- ventana de ajustes
def configurar(padre=None) -> bool:
    """Pide la dirección del servidor y la clave. True si quedó configurado."""
    from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit,
                                   QMessageBox, QSpinBox, QVBoxLayout)
    cfg = cargar_config()
    d = QDialog(padre)
    d.setWindowTitle(f"{NOMBRE}: grabador 24/7")
    caja = QVBoxLayout(d)
    texto = QLabel("El grabador lee las casas de Ecuador cada pocos minutos (también en vivo, para el medio "
                   "tiempo) y manda las cuotas a su servidor. Trabaja escondido junto al reloj de Windows. "
                   "Nunca inicia sesión ni apuesta.\n\nLa dirección y la clave las muestra el instalador del "
                   "servidor (o el comando «monitor-arbitraje grabador» en el servidor).")
    texto.setWordWrap(True)
    caja.addWidget(texto)
    form = QFormLayout()
    servidor, token = QLineEdit(cfg["servidor"]), QLineEdit(cfg["token"])
    servidor.setPlaceholderText("https://...")
    token.setEchoMode(QLineEdit.EchoMode.Password)
    cada = QSpinBox()
    cada.setRange(5, 60)
    cada.setValue(int(cfg.get("cada_min") or CADA_MIN))
    nombre = QLineEdit(cfg["pc"])
    arranque = QCheckBox("Arrancar solo cada vez que se prende esta computadora")
    arranque.setChecked(bool(cfg.get("arranque", True)))
    form.addRow("Dirección del servidor:", servidor)
    form.addRow("Clave del grabador:", token)
    form.addRow("Leer cada (minutos):", cada)
    form.addRow("Nombre de esta computadora:", nombre)
    caja.addLayout(form)
    caja.addWidget(arranque)
    botones = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
    caja.addWidget(botones)

    def aceptar():
        url = servidor.text().strip().rstrip("/")
        problema = probar_servidor(url)
        if problema:
            QMessageBox.warning(d, "Servidor", f"No pude conectar con el servidor: {problema}")
            return
        if not token.text().strip():
            QMessageBox.warning(d, "Clave", "Falta la clave del grabador.")
            return
        d.accept()
    botones.accepted.connect(aceptar)
    botones.rejected.connect(d.reject)
    if d.exec() != QDialog.DialogCode.Accepted:
        return False
    cfg.update(servidor=servidor.text().strip().rstrip("/"), token=token.text().strip(), cada_min=cada.value(),
               pc=nombre.text().strip()[:40] or socket.gethostname()[:40], arranque=arranque.isChecked())
    guardar_config(cfg)
    poner_arranque(cfg["arranque"])
    return True


# ---------------------------------------------------------------- el grabador
class Grabador:
    def __init__(self, cfg: dict):
        from PySide6.QtCore import QTimer
        from PySide6.QtGui import QAction, QIcon
        from PySide6.QtWidgets import QApplication, QMenu, QStyle, QSystemTrayIcon
        self.cfg = cfg
        self.trabajando = False
        self.parando = False
        self.ultimo = "todavía no lee"
        icono = QApplication.style().standardIcon(QStyle.StandardPixmap.SP_DriveNetIcon)
        self.bandeja = QSystemTrayIcon(QIcon(icono))
        menu = QMenu()
        for texto, accion in (("Leer ahora", lambda: self.ciclo()), ("Confirmar casas (edad, términos)...", self.confirmar),
                              ("Configurar...", self.reconfigurar),
                              ("Abrir carpeta", lambda: self._abrir(rutas.carpeta_trabajo())),
                              ("Salir del grabador", self.salir)):
            a = QAction(texto, menu)
            a.triggered.connect(accion)
            menu.addAction(a)
        self.menu = menu
        self.bandeja.setContextMenu(menu)
        self.bandeja.show()
        self.reloj = QTimer()
        self.reloj.timeout.connect(lambda: self.ciclo())
        self.reloj.start(int(cfg.get("cada_min") or CADA_MIN) * 60 * 1000)
        self.reintento = QTimer()
        self.reintento.timeout.connect(self.reintentar)
        self.reintento.start(REINTENTO_MIN * 60 * 1000)
        QTimer.singleShot(5000, lambda: self.ciclo())          # apenas arranca: lee de una vez
        self.tip()

    @staticmethod
    def _abrir(ruta) -> None:
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def tip(self) -> None:
        pendientes = len(list(carpeta_cola().glob("*.json")))
        self.bandeja.setToolTip(f"{NOMBRE} {VERSION} - grabador\nÚltima lectura: {self.ultimo}"
                                + (f"\nPor enviar: {pendientes}" if pendientes else ""))

    def leer(self, pedir_persona=None) -> tuple[list, list[dict]]:
        from . import ventana
        casas = [c for c in lectores.cargar_casas() if c.get("activa")]
        eventos, estado = lectores.leer_todas(None, [c for c in casas if c.get("tipo") not in ("archivo",)])
        por_nav = [c for c in casas if c.get("tipo") == "navegador"]
        if not por_nav:
            return eventos, estado
        from . import navegador
        perfil = rutas.carpeta_local() / "navegador_grabador"
        perfil.mkdir(parents=True, exist_ok=True)
        nav = navegador.Navegador(pedir_persona=pedir_persona, parar=lambda: self.parando, guardar_en=perfil)
        try:
            for c in por_nav:
                for url, vivo in ((c.get("pagina"), False), (c.get("pagina_vivo"), True)):
                    if not url or self.parando:
                        continue
                    casa = dict(c, pagina=url)
                    if vivo:
                        casa["ir_a_deportes"] = False
                    try:
                        est = ventana.leer_con_navegador(nav, casa, eventos, vivo)
                    except Exception as e:  # noqa: BLE001  una casa que falla no detiene a las demás
                        est = {"casa": c.get("casa", ""), "estado": "No se pudo", "detalle": str(e)[:200]}
                    if vivo:
                        est["casa"] = f"{est['casa']} (en vivo)"
                    if est.get("estado") == "Saltada":
                        est["detalle"] = ("Pide confirmar edad o términos: en el ícono del grabador use "
                                          "«Confirmar casas» una vez.")
                    estado.append(est)
        finally:
            nav.cerrar()
        return eventos, estado

    def ciclo(self, pedir_persona=None) -> None:
        if self.trabajando or self.parando:
            return
        self.trabajando = True
        try:
            momento = dt.datetime.now(UTC)
            eventos, estado = self.leer(pedir_persona)
            encolar(armar_envio(eventos, estado, momento, self.cfg["pc"]))
            enviados, quedan, problema = vaciar_cola(self.cfg)
            self.ultimo = f"{dt.datetime.now():%d/%m %H:%M} ({len(eventos)} partidos)" + (
                f" - {problema}" if problema else "")
        except Exception:  # noqa: BLE001  el grabador no se cae: anota y sigue en el próximo ciclo
            rutas.configurar_log().exception("ciclo del grabador")
            self.ultimo = f"{dt.datetime.now():%d/%m %H:%M} (error, ver logs)"
        finally:
            self.trabajando = False
            self.tip()

    def reintentar(self) -> None:
        if self.trabajando or not any(carpeta_cola().glob("*.json")):
            return
        vaciar_cola(self.cfg)
        self.tip()

    def confirmar(self) -> None:
        from PySide6.QtWidgets import QMessageBox

        from .ventana import pedir_persona_dialogo
        pidieron = []

        def pedir(page, casa, motivo):
            pidieron.append(casa)
            return pedir_persona_dialogo(None, page, casa, motivo)
        self.ciclo(pedir_persona=pedir)
        if not pidieron:
            QMessageBox.information(None, NOMBRE, "Ninguna casa pidió confirmar nada: el grabador ya puede leerlas.")

    def reconfigurar(self) -> None:
        if configurar(None):
            self.cfg = cargar_config()
            self.reloj.start(int(self.cfg.get("cada_min") or CADA_MIN) * 60 * 1000)

    def salir(self) -> None:
        from PySide6.QtWidgets import QApplication
        self.parando = True
        self.bandeja.hide()
        QApplication.quit()


def main() -> int:
    from PySide6.QtCore import QLockFile, QLocale
    from PySide6.QtWidgets import QApplication

    from piezas import cierre
    from piezas.caducidad import Caducidad, detener_si_vencio

    from . import ULTIMO_DIA
    rutas.NOMBRE = NOMBRE
    log_ = rutas.configurar_log("grabador.log")
    try:
        from piezas import actualizacion
        if actualizacion.actualizar_al_abrir():
            cierre.salida_final(0)
    except Exception:  # noqa: BLE001 - nunca impedir que el grabador arranque
        log_.exception("buscar versión nueva al abrir")
    detener_si_vencio(Caducidad(NOMBRE, ULTIMO_DIA))
    candado = QLockFile(str(rutas.carpeta_datos() / "grabador.lock"))
    if not candado.tryLock(100):
        cierre.salida_final(0)                       # ya hay un grabador trabajando
    QLocale.setDefault(QLocale(QLocale.Language.Spanish, QLocale.Country.Ecuador))
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    cfg = cargar_config()
    if not configurado(cfg) and not configurar(None):
        cierre.salida_final(0)
    g = Grabador(cargar_config())
    codigo = app.exec()
    g.parando = True
    candado.unlock()
    cierre.salida_final(codigo)
    return codigo
