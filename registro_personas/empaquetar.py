"""Empaqueta el Registro de Personas como carpeta portable para USB.

Uso:  python registro_personas/empaquetar.py
Resultado: registro_personas/dist_usb/RegistroPersonas/  <- copiar ESTA CARPETA a la USB.
Usa el Tesseract de la carpeta tesseract_portable del Archivador (solo para el encabezado impreso).
"""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
RAIZ_REPO = AQUI.parent
TRABAJO = AQUI / "build_usb"
DESTINO = AQUI / "dist_usb"
APP = DESTINO / "RegistroPersonas"

EXCLUIR = ["tkinter", "matplotlib", "pandas", "IPython", "pytest", "PyQt5", "PyQt6", "scipy", "sklearn",
           "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.Qt3DCore", "PySide6.QtQuick",
           "PySide6.QtQml", "PySide6.QtMultimedia", "PySide6.QtCharts", "PySide6.QtDataVisualization",
           "PySide6.QtNetwork", "PySide6.QtSql", "PySide6.QtPdf", "PySide6.QtSvg", "PySide6.QtOpenGL"]
TESSDATA = ["spa.traineddata", "osd.traineddata", "eng.traineddata"]

LEEME = """REGISTRO DE PERSONAS (portable)
===============================

Arma la base de datos de personas (cédula, nombres, celular, barrio, parroquia) a partir de las
hojas "Registro de asistencia" escaneadas, y de Excel con datos ya digitados.

USO
1. Copie la carpeta "RegistroPersonas" completa a la USB o al escritorio. Cada persona usa SU
   PROPIA copia (su propia carpeta). Doble clic en RegistroPersonas.exe. No instala nada.
2. La primera vez pregunta su nombre: aparece en el historial de cada cambio.
3. "1. Procesar hojas": agregue los PDF escaneados (o Excel/CSV). Se recorta cada renglón y se lee
   el encabezado impreso (parroquia, fecha, tema). Un PDF ya cargado no se vuelve a cargar.
4. "2. Revisar": se ve el renglón de la hoja y sus datos. Si está bien: Enter (siguiente).
   Si no: corrija y Enter. F8 = renglón vacío o tachado.
   Amarillo = lo leyó la máquina (compárelo). Verde = la persona ya estaba en la base.
5. EL EXCEL FINAL: botón "Exportar base a Excel (archivo final)" en "3. Personas",
   "4. Compartir y Excel" o "5. Supervisión". (El archivo .rpaq NO es para Excel: solo
   sirve para pasar el trabajo entre copias del programa.)

TRABAJAR ENTRE VARIAS PERSONAS (USB)
- Cada una: "4. Compartir" -> "Exportar paquete" -> lleva el .rpaq a quien supervisa.
- Quien supervisa: "Importar paquete(s)". Todo se junta sin duplicar.
  En "5. Supervisión" ve el avance de cada persona, el historial (quién cambió qué, antes y
  después), los conflictos (dos personas escribieron distinto la misma fila) y los posibles
  repetidos.
- Luego quien supervisa exporta su base y las demás la importan para ver lo ya revisado.

DONDE QUEDA CADA COSA
- datos\\registro.sqlite   la base (NO la borre)
- datos\\recortes\\        imágenes de los renglones
- datos\\respaldos\\       respaldo automático antes de cada importación
- logs\\                   registros y diagnóstico

ACTUALIZAR
Se actualiza solo: cada vez que lo abre revisa si hay una versión nueva y, si la hay, la baja, se
cierra y se vuelve a abrir ya actualizado. Sin internet sigue con la que tiene. La carpeta datos (su base) se conserva.
También puede hacer doble clic en actualizar.bat.
"""


def main() -> int:
    import PyInstaller.__main__

    if APP.exists():
        try:
            (APP / "RegistroPersonas.exe").rename(APP / "RegistroPersonas.exe")
        except PermissionError:
            print("ERROR: RegistroPersonas.exe está abierto - ciérrelo y vuelva a intentar.")
            return 1
        for hijo in APP.iterdir():  # nunca se borra la carpeta datos
            if hijo.name in ("datos", "logs"):
                continue
            shutil.rmtree(hijo) if hijo.is_dir() else hijo.unlink()
    sep = os.pathsep
    args = [str(AQUI / "registro.pyw"), "--name", "RegistroPersonas", "--onedir", "--windowed", "--noconfirm",
            "--clean", "--distpath", str(DESTINO), "--workpath", str(TRABAJO / "work"), "--specpath", str(TRABAJO),
            "--paths", str(AQUI),
            "--add-data", f"{AQUI / 'rp' / 'digitos_red.npz'}{sep}rp",
            "--add-data", f"{AQUI / 'datos_iniciales' / 'barrios_ibarra.json'}{sep}datos_iniciales"]
    for m in EXCLUIR:
        args += ["--exclude-module", m]
    # versión nueva al abrir + caducidad (actualizador_programas/, copia de la biblioteca)
    args += ["--paths", str(RAIZ_REPO / "actualizador_programas"),
             "--hidden-import", "autoactualizar", "--hidden-import", "caducidad"]
    PyInstaller.__main__.run(args)

    tess_origen = RAIZ_REPO / "tesseract_portable"
    if (tess_origen / "tesseract.exe").exists():
        tess_dest = APP / "tesseract_portable"
        (tess_dest / "tessdata").mkdir(parents=True, exist_ok=True)
        shutil.copy2(tess_origen / "tesseract.exe", tess_dest / "tesseract.exe")
        for dll in tess_origen.glob("*.dll"):
            shutil.copy2(dll, tess_dest / dll.name)
        for nombre in TESSDATA:
            if (tess_origen / "tessdata" / nombre).exists():
                shutil.copy2(tess_origen / "tessdata" / nombre, tess_dest / "tessdata" / nombre)
        for carpeta in ("configs", "tessconfigs"):
            if (tess_origen / "tessdata" / carpeta).exists():
                shutil.copytree(tess_origen / "tessdata" / carpeta, tess_dest / "tessdata" / carpeta,
                                dirs_exist_ok=True)
    else:
        print("AVISO: no hay tesseract_portable: el encabezado se tendrá que escribir a mano.")
    for vacia in ("logs",):
        (APP / vacia).mkdir(exist_ok=True)
    (APP / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    sys.path.insert(0, str(RAIZ_REPO / "actualizador_programas"))
    import autoactualizar
    print("versión:", autoactualizar.agregar_al_paquete(APP, "Registro de Personas", "RegistroPersonas", "registro-personas", []))
    (APP / "Diagnostico.bat").write_text(
        '@echo off\r\ncd /d "%~dp0"\r\nstart "" RegistroPersonas.exe --diagnostico\r\n', encoding="ascii")
    total = sum(f.stat().st_size for f in APP.rglob("*") if f.is_file())
    print(f"\nListo: {APP}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    return 0


if __name__ == "__main__":
    sys.exit(main())
