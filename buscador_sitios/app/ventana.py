"""Ventana del Buscador de sitios: elegir sitio explorado, buscar con tolerancia y abrir lo encontrado."""
from __future__ import annotations

import datetime as dt
import tempfile
from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (QAbstractItemView, QComboBox, QHBoxLayout, QHeaderView, QInputDialog, QLabel,
                               QLineEdit, QTableWidget, QTableWidgetItem)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE

AYUDA = ("Busca en las listas de documentos de un sitio (ya trae los convenios, contratos, ordenanzas... del "
         "Municipio de Ibarra; la lista se baja sola y se renueva cada semana). "
         "Encuentra aunque esté escrito distinto: «161 dpcyg 2025» = «Nº 161-DPCYG-2025», «033» = «33», sin tildes, "
         "plural o singular, palabras a medias, juntas o separadas, mal escritas o como suenan (Karanki = Caranqui), "
         "siglas (GAD), fechas («marzo 2021», «12/03/2021»), en cualquier orden. Si una palabra no está, igual "
         "muestra lo más parecido y dice qué faltó.")


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 1150, 720)
        self.filas: list[dict] = []
        self.clave_cargada = None
        self.resultados: list[dict] = []
        self.trabajo = None
        ayuda = QLabel(AYUDA)
        ayuda.setWordWrap(True)
        self.cuerpo.addWidget(ayuda)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("Sitio:"))
        self.sitio = QComboBox()
        self.sitio.setMinimumWidth(220)
        self.sitio.currentIndexChanged.connect(self.cambiar_sitio)
        fila.addWidget(self.sitio)
        fila.addWidget(QLabel("Buscar en:"))
        self.donde = QComboBox()
        self.donde.setMinimumWidth(380)
        self.donde.currentIndexChanged.connect(lambda _i: self.resultados and self.txt.text().strip() and self.buscar())
        fila.addWidget(self.donde)
        self.b_bajar = self.boton("Bajar / actualizar lista", self.bajar_lista, fila,
                                  "Baja del sitio la lista completa (necesita internet; unos minutos)")
        self.boton("Agregar sitio parecido...", self.agregar_sitio, fila,
                   "Pegue el link de la consulta de documentos de otro sitio hecho parecido")
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)

        fila = QHBoxLayout()
        self.txt = QLineEdit()
        self.txt.setPlaceholderText("Lo que recuerde: número, barrio, calle, quién firmó...  (ej. 161 dpcyg 2025)")
        self.txt.returnPressed.connect(self.buscar)
        fila.addWidget(self.txt, 1)
        self.boton("Buscar", self.buscar, fila)
        self.cuerpo.addLayout(fila)
        self.info = QLabel("")
        self.info.setWordWrap(True)
        self.cuerpo.addWidget(self.info)

        self.tabla = QTableWidget(0, 5)
        self.tabla.setHorizontalHeaderLabels(["Dónde", "Título", "Detalle", "Coincide con", "Parecido"])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabla.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tabla.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        h.setSectionResizeMode(2, QHeaderView.ResizeMode.Interactive)
        h.setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        h.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.tabla.setColumnWidth(2, 200)
        self.tabla.setColumnWidth(3, 200)
        self.tabla.setWordWrap(True)
        self.tabla.cellDoubleClicked.connect(lambda r, c: self.abrir_resultado())
        self.cuerpo.addWidget(self.tabla, 1)

        fila = QHBoxLayout()
        self.b_abrir = self.boton("Abrir", self.abrir_resultado, fila,
                                  "Abre lo ya bajado; si el PDF no se bajó, ofrece bajar SOLO ese del sitio")
        self.boton("Ver ficha", self.ver_ficha, fila)
        self.boton("Abrir en internet", self.en_internet, fila)
        self.boton("Copiar resultados (para pegar a Claude)", self.copiar, fila)
        self.boton("Guardar en Excel", self.excel, fila)
        fila.addStretch(1)
        self.boton("Carpeta de lo bajado aquí", lambda: self.abrir(rutas.carpeta_trabajo()), fila)
        self.cuerpo.addLayout(fila)
        self.cargar_sitios()
        s = self._sitio()
        if s is not None and nucleo.viejo(s):      # sin lista o con más de una semana: se baja sola
            self.bajar_lista(silencioso=bool(s["listados"]))

    # ------------------------------------------------------------------ sitios
    def cargar_sitios(self):
        actual = self.sitio.currentText()
        self.lista_sitios = nucleo.sitios()
        self.sitio.blockSignals(True)
        self.sitio.clear()
        for s in self.lista_sitios:
            self.sitio.addItem(s["nombre"])
        i = self.sitio.findText(actual)
        if i < 0:
            i = 0      # de entrada, el primero: documentos legales de Ibarra
        self.sitio.setCurrentIndex(i)
        self.sitio.blockSignals(False)
        self.clave_cargada = None
        self.cambiar_sitio()

    def _sitio(self) -> dict | None:
        i = self.sitio.currentIndex()
        return self.lista_sitios[i] if 0 <= i < len(self.lista_sitios) else None

    def cambiar_sitio(self):
        s = self._sitio()
        self.donde.clear()
        if s is None:
            return
        self.b_bajar.setEnabled(bool(s["propio"]) and self.trabajo is None)
        if s["listados"]:
            total = sum(l["guardadas"] or 0 for l in s["listados"])
            self.donde.addItem(f"Todas las tablas del sitio: {', '.join(l['nombre'] for l in s['listados'])[:90]} "
                               f"({total})", "registros")
            for l in s["listados"]:
                self.donde.addItem(f"Solo {l['nombre']} ({l['guardadas']})", l["app"])
            if not s["propio"]:
                self.donde.addItem("Solo páginas y documentos sueltos del sitio", "paginas")
                self.donde.addItem("Todo (tablas + páginas)", "")
            fechas = [l["fecha"] for l in s["listados"] if l.get("fecha")]
            self.info.setText(f"Lista bajada el {min(fechas)}." if fechas else "")
        elif s["propio"]:
            self.info.setText("La lista de este sitio todavía no se ha bajado: pulse «Bajar / actualizar lista» "
                              "(necesita internet, tarda unos minutos y luego ya busca sin internet).")
        else:
            self.donde.addItem("Páginas y documentos del sitio", "")
            self.info.setText("Este sitio no tiene buscadores con tabla bajados (convenios, contratos...). Si el sitio "
                              "los tiene, vuelva a explorarlo con el Explorador de sitios 3.5 o más nuevo.")

    def bajar_lista(self, silencioso: bool = False):
        s = self._sitio()
        if s is None or not s["propio"] or self.trabajo is not None:
            return
        self.b_bajar.setEnabled(False)
        self._silencioso = silencioso
        self.info.setText(f"Bajando la lista de «{s['nombre']}» del sitio... (puede seguir buscando en la anterior)"
                          if s["listados"] else f"Bajando la lista de «{s['nombre']}» del sitio... (unos minutos)")
        self.trabajo = self.en_segundo_plano(nucleo.bajar_listas, s, al_terminar=self._lista_bajada,
                                             al_fallar=self._fallo)

    def _lista_bajada(self, res: dict):
        self.trabajo = None
        self.clave_cargada = None
        self.cargar_sitios()
        malos = {k: v for k, v in res.items() if not isinstance(v, int)}
        bien = sum(v for v in res.values() if isinstance(v, int))
        texto = f"Lista al día: {bien} documentos." + ("".join(f"\n- {k}: {v}" for k, v in malos.items())
                                                       if malos else "")
        if malos and not bien:
            texto = "No se pudo bajar la lista (se queda la anterior, si había):" + \
                "".join(f"\n- {k}: {v}" for k, v in malos.items())
        self.estado.setText(texto.splitlines()[0])
        if malos and not getattr(self, "_silencioso", False):
            self.aviso(texto, "Lista del sitio")

    def agregar_sitio(self):
        if self.trabajo is not None:
            return self.aviso("Espere a que termine lo que está haciendo.")
        link, ok = QInputDialog.getText(self, "Agregar sitio parecido",
                                        "Pegue el link de la página donde se consultan los documentos\n"
                                        "(la que tiene el buscador con la tabla):")
        if not ok or not link.strip().startswith("http"):
            return
        nombre, ok = QInputDialog.getText(self, "Agregar sitio parecido", "Nombre para este sitio:",
                                          text=nucleo._dominio(link) if hasattr(nucleo, "_dominio") else "")
        if not ok or not nombre.strip():
            return
        self._nuevo = nombre.strip()
        self.trabajo = self.en_segundo_plano(nucleo.descubrir, link.strip(), al_terminar=self._descubierto,
                                             al_fallar=self._fallo)

    def _descubierto(self, apps: list):
        self.trabajo = None
        if not apps:
            return self.aviso("En ese link no encontré buscadores con tabla como los de Ibarra. Pruebe con el link "
                              "de la página que muestra el buscador (o mándelo a Claude para enseñarle ese sitio).")
        if not self.pregunta(f"Encontré {len(apps)} buscadores:\n" + "\n".join(f"- {n}" for _, n in apps) +
                             "\n\n¿Lo agrego y bajo sus listas ahora?"):
            return
        nucleo.agregar_sitio(self._nuevo, apps)
        self.cargar_sitios()
        i = self.sitio.findText(self._nuevo)
        if i >= 0:
            self.sitio.setCurrentIndex(i)
        self.bajar_lista()

    def _cargar(self) -> list[dict]:
        s = self._sitio()
        clave = (s["nombre"], self.donde.currentData()) if s else None
        if clave != self.clave_cargada:
            self.filas = nucleo.cargar(s["carpeta"], self.donde.currentData() or "") if s else []
            self.clave_cargada = clave
        return self.filas

    # ------------------------------------------------------------------ buscar
    def buscar(self):
        if not self.txt.text().strip():
            return self.aviso("Escriba lo que recuerde: número, barrio, calle, quién firmó...")
        if self._sitio() is None:
            return self.aviso("Primero explore un sitio con el Explorador de sitios.")
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            filas = self._cargar()
            self.resultados = nucleo.buscar(filas, self.txt.text())
        finally:
            QGuiApplication.restoreOverrideCursor()
        t = self.tabla
        t.setRowCount(len(self.resultados))
        for i, r in enumerate(self.resultados):
            coincide = r["coincide"] + (f"  (no está: {r['faltan']})" if r["faltan"] else "")
            for j, val in enumerate([r["donde"], r["titulo"], r["detalle"], coincide, f"{r['puntaje']:.0%}"]):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                if j == 1 and r["clase"] == "registro" and not r["archivo"]:
                    it.setToolTip(val + "\n(el PDF no se bajó: «Abrir» lo pide al sitio)")
                t.setItem(i, j, it)
        t.resizeRowsToContents()
        n = len(self.resultados)
        self.info.setText((f"{n} posibles resultados, del más parecido al menos parecido" if n else
                           "Nada parecido. Pruebe con menos palabras (solo el número, o solo el barrio).")
                          + (" (se muestran los 1000 primeros: agregue una palabra más para afinar)" if n >= 1000 else "") + f" — revisados {len(filas)}.")
        if n:
            t.selectRow(0)

    def _sel(self) -> dict | None:
        i = self.tabla.currentRow()
        return self.resultados[i] if 0 <= i < len(self.resultados) else None

    # ------------------------------------------------------------------ abrir
    def abrir_resultado(self):
        r = self._sel()
        if r is None:
            return self.aviso("Elija un resultado.")
        s = self._sitio()
        if r["archivo"]:
            ruta = s["carpeta"] / r["archivo"]
            if ruta.exists():
                return self.abrir(ruta)
        if r["clase"] != "registro":
            return self.en_internet()
        if self.trabajo is not None:
            return
        if not self.pregunta(f"El PDF de «{r['titulo'][:120]}» no se bajó al explorar.\n\n"
                             "¿Lo pido al sitio ahora? (solo ese, necesita internet)"):
            return self.ver_ficha()
        self.b_abrir.setEnabled(False)
        self.trabajo = self.en_segundo_plano(nucleo.bajar_del_sitio, r, s["nombre"], al_terminar=self._bajado,
                                             al_fallar=self._fallo)

    def _bajado(self, res: dict):
        self.trabajo = None
        self.b_abrir.setEnabled(True)
        texto = "\n".join(f"{e}: {v}" for e, v in res["ficha"])
        if res["archivo"] is not None:
            self.abrir(res["archivo"])
            self.aviso(texto + f"\n\nGuardado en:\n{res['archivo']}", "Ficha")
        else:
            self.aviso(texto + "\n\nEste registro no tiene archivo en el sitio.", "Ficha")

    def _fallo(self, texto: str):
        self.trabajo = None
        self.b_abrir.setEnabled(True)
        s = self._sitio()
        self.b_bajar.setEnabled(bool(s and s["propio"]))
        self.error(texto.strip().splitlines()[-1] if "ErrorSitio" in texto else texto)

    def ver_ficha(self):
        r = self._sel()
        if r is not None:
            self.aviso(nucleo.ficha_texto(r), "Ficha")

    def en_internet(self):
        r = self._sel()
        if r is not None and r["url"]:
            QDesktopServices.openUrl(QUrl(r["url"]))

    def copiar(self):
        if not self.resultados:
            return
        L = [f"Búsqueda «{self.txt.text()}» en {self.sitio.currentText()}:"]
        for r in self.resultados[:60]:
            L.append(f"- [{r['donde']}] {r['titulo']} — {r['detalle'][:120]}")
        QGuiApplication.clipboard().setText("\n".join(L))
        self.estado.setText("Copiado: péguelo en el chat con Claude.")

    def excel(self):
        if not self.resultados:
            return self.aviso("Primero haga una búsqueda.")
        nombre = rutas.nombre_archivo_seguro(f"Busqueda {self.txt.text()} {dt.datetime.now():%Y-%m-%d %H%M}", 100)
        self.abrir(nucleo.guardar_excel(self.resultados, rutas.carpeta_trabajo() / f"{nombre}.xlsx"))


# ---------------------------------------------------------------------- diagnóstico
def diagnostico(silencioso: bool) -> int:
    """Con un sitio FICTICIO en 127.0.0.1 y un índice armado aquí (nunca datos reales)."""
    import os
    from piezas import scriptcase, scriptcase_prueba
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    antes = os.environ.get("EXPLORADOR_DE_SITIOS_DATOS")
    os.environ["EXPLORADOR_DE_SITIOS_DATOS"] = str(tmp / "explorador")
    srv, base = scriptcase_prueba.arrancar()
    try:
        app = base + "/sigm8/search_ad_convenio_lectura/"
        dg.prueba("Índice de prueba como el del Explorador", lambda: _indice_prueba(tmp / "explorador" / "sitio", app))
        dg.prueba("Encontrar sitios explorados", lambda: len([x for x in nucleo.sitios() if not x["propio"]]) == 1)
        filas = dg.prueba("Leer lo descargado", lambda: nucleo.cargar(tmp / "explorador" / "sitio")) or []
        r = dg.prueba("Búsqueda tolerante (Nº161/dpcyg/2025)",
                      lambda: nucleo.buscar(filas, "Nº161/dpcyg/2025 barcelona")) or []
        dg.prueba("El primero es el correcto", lambda: bool(r) and r[0]["titulo"].startswith("CONVENIO 161"))
        dg.prueba("Bajar solo ese PDF del sitio",
                  lambda: nucleo.bajar_del_sitio(None, r[0], "sitio")["archivo"].read_bytes().startswith(b"%PDF"))
        dg.prueba("Guardar Excel", lambda: nucleo.guardar_excel(r, tmp / "r.xlsx").exists())
        apps = dg.prueba("Encontrar los buscadores desde el link (sin el Explorador)",
                         lambda: nucleo.descubrir(None, base + "/site/consulta/")) or []
        dg.prueba("Son los 2 de la copia ficticia", lambda: len(apps) == 2)
        propio = {"nombre": "Prueba", "carpeta": tmp / "listas" / "Prueba", "propio": True, "apps": apps}
        dg.prueba("Bajar las listas completas (sin el Explorador)",
                  lambda: sum(v for v in nucleo.bajar_listas(None, propio).values() if isinstance(v, int)) == 1233)
        dg.prueba("Buscar en la lista propia", lambda: nucleo.buscar(nucleo.cargar(propio["carpeta"]),
                                                                     "161 dpcyg")[0]["titulo"].startswith("CONVENIO 161"))
        dg.prueba("Conexión simple", lambda: scriptcase.Cliente is not None)
        dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
        dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    finally:
        srv.shutdown()
        srv.server_close()
        if antes is None:
            os.environ.pop("EXPLORADOR_DE_SITIOS_DATOS", None)
        else:
            os.environ["EXPLORADOR_DE_SITIOS_DATOS"] = antes
    return dg.terminar(silencioso)


def _indice_prueba(carpeta: Path, app: str) -> bool:
    """Arma un indice.sqlite con las mismas tablas que deja el Explorador (filas de la copia ficticia)."""
    import json
    import sqlite3
    from piezas import scriptcase
    carpeta.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(str(carpeta / "indice.sqlite"))
    db.execute("CREATE TABLE paginas (url TEXT, estado TEXT, clase TEXT, titulo TEXT, archivo TEXT)")
    db.execute("CREATE TABLE textos (url TEXT, titulo TEXT, texto TEXT)")
    db.execute("CREATE TABLE listados (app TEXT PRIMARY KEY, nombre TEXT, total INTEGER, guardadas INTEGER, fecha TEXT)")
    db.execute("CREATE TABLE registros (app TEXT, clave TEXT, orden INTEGER, titulo TEXT, campos TEXT, ficha TEXT, "
               "archivo TEXT, nota TEXT)")
    b = scriptcase.Buscador(app)
    filas, total = b.abrir()
    for i, f in enumerate(filas):
        campos = {k: v for k, v in f.items() if not k.startswith("_")}
        db.execute("INSERT INTO registros VALUES (?,?,?,?,?,NULL,'','')",
                   (app, str(i), i, scriptcase.titulo_de(f), json.dumps(campos)))
    db.execute("INSERT INTO listados VALUES (?,?,?,?,?)", (app, "Convenios", total, len(filas), ""))
    db.execute("INSERT INTO paginas VALUES ('https://x.example/a', 'bien', 'pagina', 'Requisitos de patente', '')")
    db.execute("INSERT INTO textos VALUES ('https://x.example/a', 'Requisitos de patente', 'copia de cedula')")
    db.commit()
    db.close()
    return True


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
