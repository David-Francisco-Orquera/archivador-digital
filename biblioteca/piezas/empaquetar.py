"""Arma la carpeta portable de un programa con PyInstaller: SIN consola, con Tesseract si hace falta,
LEEME, version.txt y el actualizador de doble clic.

Origen: base_convenios/empaquetar.py, invitaciones/empaquetar.py (probados en GitHub Actions).
Se usa desde el empaquetar.py de cada programa (ver plantilla_programa/empaquetar.py):

    from piezas.empaquetar import Paquete, armar
    armar(Paquete(nombre="GeneradorOficios", script=AQUI / "GeneradorOficios.pyw", carpeta=AQUI,
                  version="1.0", titulo="Generador de oficios", leeme=LEEME,
                  datos=[(AQUI / "plantilla", "plantilla")], con_tesseract=False,
                  actualizacion={"repo": "David-Francisco-Orquera/descargas", "etiqueta": "generador-oficios"}))
Resultado: <carpeta>/dist_usb/<nombre>/  (el workflow lo comprime y publica)
"""
from __future__ import annotations

import json
import os
import shutil
from dataclasses import dataclass, field
from pathlib import Path

BIBLIOTECA = Path(__file__).resolve().parent.parent
RAIZ_REPO = BIBLIOTECA.parent
TESSDATA = ["spa.traineddata", "osd.traineddata", "eng.traineddata"]

# Lo que nunca usan estos programas (achica el zip a la mitad)
EXCLUIR_SIEMPRE = ["tkinter", "matplotlib", "IPython", "pytest", "PyQt5", "PyQt6", "scipy",
                   "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.Qt3DCore",
                   "PySide6.QtQuick", "PySide6.QtQml", "PySide6.QtMultimedia", "PySide6.QtCharts",
                   "PySide6.QtDataVisualization", "PySide6.QtSql", "PySide6.QtOpenGL"]


@dataclass
class Paquete:
    nombre: str                      # nombre del .exe sin extensión, sin espacios: "GeneradorOficios"
    script: Path                     # el .pyw principal
    carpeta: Path                    # carpeta del programa en el repo
    version: str
    titulo: str = ""                 # nombre para la gente: "Generador de oficios"
    leeme: str = ""
    datos: list[tuple[Path, str]] = field(default_factory=list)   # (origen, destino dentro del paquete)
    excluir: list[str] = field(default_factory=list)
    permitir: list[str] = field(default_factory=list)              # módulos de EXCLUIR_SIEMPRE que SÍ se incluyen
                                                                   # (ej. PySide6.QtWebEngineCore para un navegador)
    incluir_modulos: list[str] = field(default_factory=list)       # --hidden-import
    recoger_datos: list[str] = field(default_factory=lambda: ["docx"])  # --collect-data
    con_tesseract: bool = False
    usa_office: bool = False         # comtypes para Word/Excel por COM
    actualizacion: dict | None = None  # {"repo": "dueño/descargas", "etiqueta": "...", "conservar": [...]}
    icono: Path | None = None


def _copiar_tesseract(destino: Path) -> bool:
    origen = RAIZ_REPO / "tesseract_portable"
    if not (origen / "tesseract.exe").exists():
        print("AVISO: no hay tesseract_portable: los escaneados no se podrán leer.")
        return False
    t = destino / "tesseract_portable"
    (t / "tessdata").mkdir(parents=True, exist_ok=True)
    shutil.copy2(origen / "tesseract.exe", t / "tesseract.exe")
    for dll in origen.glob("*.dll"):
        shutil.copy2(dll, t / dll.name)
    for n in TESSDATA:
        if (origen / "tessdata" / n).exists():
            shutil.copy2(origen / "tessdata" / n, t / "tessdata" / n)
    for c in ("configs", "tessconfigs"):
        if (origen / "tessdata" / c).exists():
            shutil.copytree(origen / "tessdata" / c, t / "tessdata" / c, dirs_exist_ok=True)
    return True


def agregar_actualizador(app: Path, p: Paquete) -> None:
    """actualizar.bat + actualizar.ps1 (UTF-8 con BOM) + actualizacion.json + version.txt."""
    act = BIBLIOTECA / "actualizador"
    shutil.copy2(act / "actualizar.bat", app / "actualizar.bat")
    texto = (act / "actualizar.ps1").read_text(encoding="utf-8-sig")
    (app / "actualizar.ps1").write_text(texto, encoding="utf-8-sig", newline="\r\n")
    cfg = {"programa": p.titulo or p.nombre, "exe": p.nombre + ".exe", "archivo": p.nombre + ".zip", "conservar": []}
    cfg.update(p.actualizacion or {})
    # llave de SOLO LECTURA del repo de descargas: viene del secreto DESCARGAS_LECTURA (nunca está en el repo)
    token = os.environ.get("DESCARGAS_LECTURA", "").strip()
    if token:
        cfg["token"] = token
    elif cfg.get("repo"):
        print("AVISO: sin DESCARGAS_LECTURA: este paquete no podrá actualizarse solo.")
    (app / "actualizacion.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def argumentos(p: Paquete, distpath: Path, workpath: Path) -> list[str]:
    sep = ";" if os.name == "nt" else ":"
    args = [str(p.script), "--name", p.nombre, "--onedir", "--windowed", "--noconsole", "--noconfirm", "--clean",
            "--distpath", str(distpath), "--workpath", str(workpath / "work"), "--specpath", str(workpath),
            "--paths", str(p.carpeta), "--paths", str(BIBLIOTECA)]
    for d in p.recoger_datos:
        args += ["--collect-data", d]
    mods = list(p.incluir_modulos) + (["comtypes.client", "comtypes.automation"] if p.usa_office else [])
    for m in mods:
        args += ["--hidden-import", m]
    excluir = [m for m in EXCLUIR_SIEMPRE if m not in p.permitir] + p.excluir + (
        [] if p.con_tesseract else ["pytesseract", "cv2"])
    for m in excluir:
        args += ["--exclude-module", m]
    for origen, destino in p.datos:
        args += ["--add-data", f"{origen}{sep}{destino}"]
    if p.icono:
        args += ["--icon", str(p.icono)]
    return args


def armar(p: Paquete) -> Path:
    """Devuelve la carpeta lista. Avisa y no borra nada si el .exe viejo está abierto."""
    import PyInstaller.__main__

    destino = p.carpeta / "dist_usb"
    app = destino / p.nombre
    if app.exists():
        exe = app / f"{p.nombre}.exe"
        try:
            if exe.exists():
                exe.rename(exe)  # falla si está abierto
        except PermissionError as e:
            raise SystemExit(f"ERROR: {exe.name} está abierto: ciérrelo y vuelva a intentar.") from e
        shutil.rmtree(app)
    PyInstaller.__main__.run(argumentos(p, destino, p.carpeta / "build_usb"))
    if p.con_tesseract:
        _copiar_tesseract(app)
    from .arranque_qt import escribir_manifiesto
    escribir_manifiesto(app)   # tamaños de cada archivo: al abrir se revisa que no falte nada (antivirus, copia a medias)
    (app / "logs").mkdir(exist_ok=True)
    (app / "version.txt").write_text(p.version, encoding="utf-8")
    if p.leeme:
        (app / "LEEME.txt").write_text(p.leeme, encoding="utf-8-sig")
    if p.actualizacion is not None:
        agregar_actualizador(app, p)
    total = sum(f.stat().st_size for f in app.rglob("*") if f.is_file())
    print(f"\nListo: {app}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    return app
