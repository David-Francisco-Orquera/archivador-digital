"""Ventana de Analizar videos: todo lo pesado en segundo plano y cierre completo (VentanaBase)."""
from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path

from PySide6.QtWidgets import (QCheckBox, QComboBox, QFileDialog, QHBoxLayout, QLabel, QListWidget,
                               QPlainTextEdit, QSpinBox)

from piezas import rutas
from piezas import ventana_qt as vq
from piezas.caducidad import Caducidad
from piezas.diagnostico import Diagnostico

from . import EXE, NOMBRE, ULTIMO_DIA, VERSION, nucleo  # noqa: F401

rutas.NOMBRE = NOMBRE


class Ventana(vq.VentanaBase):
    def __init__(self):
        super().__init__(NOMBRE, VERSION, 900, 640)
        self.setAcceptDrops(True)
        self.ultima: Path | None = None

        fila = QHBoxLayout()
        self.boton("Elegir videos...", self.elegir, fila)
        self.boton("Quitar de la lista", self.quitar, fila)
        fila.addStretch(1)
        self.cuerpo.addLayout(fila)
        self.cuerpo.addWidget(QLabel("Videos (también puede arrastrarlos aquí):"))
        self.lista = QListWidget()
        self.lista.setMaximumHeight(130)
        self.cuerpo.addWidget(self.lista)

        op = QHBoxLayout()
        op.addWidget(QLabel("Fotogramas al cambiar la imagen y al menos uno cada"))
        self.cada = QSpinBox()
        self.cada.setRange(1, 300)
        self.cada.setValue(10)
        self.cada.setSuffix(" segundos")
        op.addWidget(self.cada)
        op.addSpacing(20)
        self.audio = QCheckBox("Transcribir el audio")
        self.audio.setChecked(True)
        op.addWidget(self.audio)
        op.addWidget(QLabel("Idioma:"))
        self.idioma = QComboBox()
        self.idioma.addItems(list(nucleo.IDIOMAS))
        op.addWidget(self.idioma)
        op.addStretch(1)
        self.cuerpo.addLayout(op)

        op2 = QHBoxLayout()
        op2.addWidget(QLabel("Oído para transcribir:"))
        self.calidad = QComboBox()
        self.calidad.addItems(list(nucleo.CALIDADES))
        op2.addWidget(self.calidad)
        op2.addStretch(1)
        self.cuerpo.addLayout(op2)

        fila2 = QHBoxLayout()
        self.b_analizar = self.boton("Analizar", self.analizar, fila2)
        self.boton("Abrir resultados", self.abrir_resultados, fila2)
        fila2.addStretch(1)
        self.cuerpo.addLayout(fila2)

        self.registro = QPlainTextEdit()
        self.registro.setReadOnly(True)
        self.registro.setPlainText(
            "1. Elija o arrastre los videos.\n2. Pulse Analizar.\n3. Suba a Claude el archivo PARA_CLAUDE.txt "
            "y las imágenes de la carpeta mosaicos.\n\nSaca un fotograma cada vez que cambia la imagen (sin "
            "repetidos), uno extra cuando el que habla dice \"como pueden ver\" o \"miren\", y si el video trae "
            "subtítulos los usa en vez de transcribir.\n\nLa primera vez que transcribe baja el modelo de voz "
            "y lo guarda en esta computadora: el oído Alto pesa unos 1.430 MB y el Normal unos 460 MB.")
        self.cuerpo.addWidget(self.registro, 1)

        for a in sys.argv[1:]:
            if not a.startswith("--"):
                self.agregar([a])

    # ------------------------------------------------------------ lista
    def agregar(self, rutas_):
        ya = {self.lista.item(i).text() for i in range(self.lista.count())}
        for r in rutas_:
            p = Path(r)
            if p.is_dir():
                self.agregar([str(x) for x in sorted(p.iterdir()) if nucleo.es_video(x)])
            elif p.is_file() and nucleo.es_video(p) and str(p) not in ya:
                self.lista.addItem(str(p))
                ya.add(str(p))

    def elegir(self):
        filtro = "Videos (" + " ".join("*" + e for e in nucleo.EXTENSIONES) + ");;Todos (*.*)"
        rutas_, _ = QFileDialog.getOpenFileNames(self, "Elegir videos", str(Path.home()), filtro)
        self.agregar(rutas_)

    def quitar(self):
        for it in self.lista.selectedItems():
            self.lista.takeItem(self.lista.row(it))

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self.agregar([u.toLocalFile() for u in e.mimeData().urls()])

    # ------------------------------------------------------------ trabajo
    def analizar(self):
        videos = [self.lista.item(i).text() for i in range(self.lista.count())]
        if not videos:
            return self.aviso("Primero elija o arrastre los videos.")
        if self.ocupado():
            return self.aviso("Ya está trabajando, espere a que termine.")
        op = nucleo.Opciones(cada=float(self.cada.value()), transcribir=self.audio.isChecked(),
                             idioma=nucleo.IDIOMAS[self.idioma.currentText()],
                             modelo=nucleo.CALIDADES[self.calidad.currentText()])
        self.b_analizar.setEnabled(False)
        self.registro.setPlainText("Trabajando... el avance se ve abajo.")
        self.en_segundo_plano(nucleo.procesar, videos, op, al_terminar=self.mostrar, al_fallar=self.fallo)

    def fallo(self, texto):
        self.b_analizar.setEnabled(True)
        self.error(texto)

    def mostrar(self, resultados):
        self.b_analizar.setEnabled(True)
        lineas = []
        for r in resultados:
            lineas.append(f"=== {r['video']} ===")
            if r["carpeta"]:
                lineas.append(f"Fotogramas: {r['fotos']} (repetidos quitados: {r.get('repetidos', 0)}, "
                              f"donde señala: {r.get('senalados', 0)})   Mosaicos: {len(r['mosaicos'])}   "
                              f"Frases: {r['frases']}")
                if r.get("origen"):
                    lineas.append(f"Texto: {r['origen']}")
                if r.get("aviso"):
                    lineas.append(r["aviso"])
                lineas.append(f"Carpeta: {r['carpeta']}")
                self.ultima = r["carpeta"]
            if r["nota"]:
                lineas.append(r["nota"])
            lineas.append("")
        lineas.append("Suba a Claude PARA_CLAUDE.txt y las imágenes de la carpeta mosaicos de cada video.")
        self.registro.setPlainText("\n".join(lineas))
        if self.ultima:
            self.abrir(self.ultima if len(resultados) == 1 else self.ultima.parent)

    def abrir_resultados(self):
        self.abrir(rutas.carpeta_trabajo())


def diagnostico(silencioso: bool) -> int:
    dg = Diagnostico(f"{NOMBRE} {VERSION}")
    tmp = Path(tempfile.mkdtemp(prefix="diag_"))
    os.environ.setdefault("ANALIZAR_VIDEOS_DATOS", str(tmp / "trabajo"))
    dg.prueba("ffmpeg incluido", lambda: Path(nucleo.ffmpeg()).exists())
    v = dg.prueba("Video de prueba", lambda: nucleo.video_prueba(tmp))
    dg.prueba("Leer duración y audio", lambda: nucleo.info_video(v)[0] and nucleo.info_video(v)[1])
    r = dg.prueba("Fotogramas y mosaicos", lambda: nucleo.procesar_video(
        v, nucleo.Opciones(cada=5, transcribir=False)))
    dg.prueba("Fotogramas por escena y mosaico", lambda: bool(r) and 1 <= r["fotos"] <= 6
              and len(r["mosaicos"]) == 1 and "cuando cambia la imagen" in
              (r["carpeta"] / "PARA_CLAUDE.txt").read_text(encoding="utf-8"))
    dg.prueba("Sacar el audio", lambda: nucleo.sacar_audio(v, tmp / "a.wav") == "")

    def _motor_voz():
        import ctranslate2
        import faster_whisper  # noqa: F401
        return f"ctranslate2 {ctranslate2.__version__}"
    dg.prueba("Motor de voz", _motor_voz)
    if os.environ.get("DIAG_VOZ") == "1":  # solo en GitHub: baja los modelos y transcribe de verdad
        # DIAG_WAV: una frase dicha por la voz de Windows; DIAG_PALABRA: una palabra que debe salir.
        wav_voz = os.environ.get("DIAG_WAV")
        palabra = os.environ.get("DIAG_PALABRA", "").lower()
        for modelo in os.environ.get("DIAG_MODELOS", nucleo.MODELO).split(","):
            def _transcribir(modelo=modelo):
                mod = nucleo.bajar_modelo(modelo=modelo)
                origen = Path(wav_voz) if wav_voz else tmp / "a.wav"
                if wav_voz:
                    nucleo.sacar_audio(str(origen), tmp / f"voz_{modelo}.wav")
                    origen = tmp / f"voz_{modelo}.wav"
                segs, idioma = nucleo.transcribir(origen, mod, "en" if wav_voz else None)
                texto = " ".join(s[2] for s in segs)
                if palabra and palabra not in texto.lower():
                    raise AssertionError(f"no se oyó '{palabra}': {texto}")
                return f"idioma {idioma}, {len(segs)} frases: {texto[:120]}"
            dg.prueba(f"Transcribir con el modelo {modelo}", _transcribir)
    else:
        dg.prueba("Modelo de voz en esta PC", lambda: "listo" if nucleo.modelo_listo()
                  else "se baja la primera vez que transcribe", obligatoria=False)
    dg.prueba("Carpeta de trabajo", lambda: str(rutas.carpeta_trabajo()))
    dg.prueba("Fecha de caducidad", lambda: ULTIMO_DIA)
    return dg.terminar(silencioso)


def main() -> int:
    return vq.arrancar(Ventana, diagnostico=diagnostico, nombre=NOMBRE,
                       caducidad=Caducidad(NOMBRE, ULTIMO_DIA))
