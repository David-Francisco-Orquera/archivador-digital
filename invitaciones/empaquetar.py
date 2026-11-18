"""Empaqueta el Generador de invitaciones como carpeta portable (sin consola).

Uso:  python invitaciones/empaquetar.py
Resultado: invitaciones/dist_usb/GeneradorInvitaciones/
"""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
TRABAJO = AQUI / "build_usb"
DESTINO = AQUI / "dist_usb"
APP = DESTINO / "GeneradorInvitaciones"

EXCLUIR = ["tkinter", "matplotlib", "pandas", "numpy", "IPython", "pytest", "PyQt5", "PyQt6", "scipy", "cv2",
           "fitz", "pymupdf", "pytesseract", "PIL",
           "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.Qt3DCore", "PySide6.QtQuick",
           "PySide6.QtQml", "PySide6.QtMultimedia", "PySide6.QtCharts", "PySide6.QtDataVisualization",
           "PySide6.QtNetwork", "PySide6.QtSql", "PySide6.QtPdf", "PySide6.QtSvg", "PySide6.QtOpenGL"]

LEEME = """GENERADOR DE INVITACIONES (portable)
====================================

Hace un oficio de invitación en Word por cada representante de la matriz Excel.

USO
1. Doble clic en GeneradorInvitaciones.exe (no instala nada).
2. "Elegir matriz Excel..." -> la matriz (No. | Parroquia | Calle | Representante).
3. Llene los datos del oficio: primer número, fecha, día, hora y lugar del evento.
4. Revise la tabla (doble clic para corregir). Amarillo = revisar (sin nombre, o nombre
   escrito distinto en varias filas). Las calles del mismo representante van en una sola
   invitación (se puede desmarcar).
5. "Generar invitaciones". Se abre la carpeta con:
   - un Word por invitación (número - nombre.docx)
   - TODAS LAS INVITACIONES (para imprimir).docx  (todas juntas, una por hoja)
   - Registro de oficios.xlsx  (qué número de oficio se dio a quién)
   El próximo número de oficio queda guardado para la siguiente vez.

LA PLANTILLA
Está en Documentos\\Generador de invitaciones\\Plantilla invitacion.docx.
Ábrala con el botón "Abrir plantilla para editarla" y cambie el texto que quiera.
Los campos entre llaves se llenan solos:
  {{OFICIO}} {{FECHA}} {{TRATAMIENTO}} {{NOMBRE}} {{CARGO}} {{DE_LAS_CALLES}}
  {{PERTENECE}} {{CALLES}} {{DIA}} {{HORA}} {{LUGAR}} {{FIRMA_NOMBRE}} {{FIRMA_CARGO}} {{PARROQUIA}}

ACTUALIZAR
Cierre el programa y copie la carpeta nueva encima de la anterior. Su plantilla y
sus datos están en Documentos y no se pierden.
"""


def main() -> int:
    import PyInstaller.__main__

    if APP.exists():
        try:
            (APP / "GeneradorInvitaciones.exe").rename(APP / "GeneradorInvitaciones.exe")
        except FileNotFoundError:
            pass
        except PermissionError:
            print("ERROR: GeneradorInvitaciones.exe está abierto - ciérrelo y vuelva a intentar.")
            return 1
        shutil.rmtree(APP)
    sep = os.pathsep
    args = [str(AQUI / "invitaciones.pyw"), "--name", "GeneradorInvitaciones", "--onedir", "--windowed",
            "--noconsole", "--noconfirm", "--clean", "--distpath", str(DESTINO), "--workpath", str(TRABAJO / "work"),
            "--specpath", str(TRABAJO), "--paths", str(AQUI),
            "--add-data", f"{AQUI / 'plantilla' / 'Plantilla invitacion.docx'}{sep}plantilla",
            "--collect-data", "docx"]
    for m in EXCLUIR:
        args += ["--exclude-module", m]
    PyInstaller.__main__.run(args)
    (APP / "logs").mkdir(exist_ok=True)
    (APP / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    (APP / "Diagnostico.bat").write_text(
        '@echo off\r\ncd /d "%~dp0"\r\nstart "" GeneradorInvitaciones.exe --diagnostico\r\n', encoding="ascii")
    total = sum(f.stat().st_size for f in APP.rglob("*") if f.is_file())
    print(f"\nListo: {APP}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    return 0


if __name__ == "__main__":
    sys.exit(main())
