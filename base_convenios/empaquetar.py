"""Empaqueta "Base de convenios" como carpeta portable (sin consola) con Tesseract para los escaneados.

Uso:  python base_convenios/empaquetar.py
Resultado: base_convenios/dist_usb/BaseConvenios/
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
RAIZ_REPO = AQUI.parent
TRABAJO = AQUI / "build_usb"
DESTINO = AQUI / "dist_usb"
APP = DESTINO / "BaseConvenios"
TESSDATA = ["spa.traineddata", "osd.traineddata", "eng.traineddata"]

EXCLUIR = ["tkinter", "matplotlib", "pandas", "numpy", "IPython", "pytest", "PyQt5", "PyQt6", "scipy", "cv2",
           "pytesseract", "pypdf",
           "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.Qt3DCore", "PySide6.QtQuick",
           "PySide6.QtQml", "PySide6.QtMultimedia", "PySide6.QtCharts", "PySide6.QtDataVisualization",
           "PySide6.QtNetwork", "PySide6.QtSql", "PySide6.QtPdf", "PySide6.QtSvg", "PySide6.QtOpenGL"]

LEEME = """BASE DE CONVENIOS (portable)
============================

Lee muchos convenios (Word o PDF, también PDF escaneados) y arma un Excel con una fila por convenio:
número, fecha de suscripción, parroquia, barrio(s), calle(s), tramo completo, persona que suscribe y cédula.

USO
1. Doble clic en BaseConvenios.exe (no instala nada, no necesita internet).
2. "Agregar carpeta..." (busca también en las subcarpetas) o "Agregar archivos...", o arrastre los
   archivos a la ventana. Los escaneados tardan unos segundos cada uno (se leen con OCR).
3. Revise lo AMARILLO: es un dato que no se encontró o que hay que mirar (la columna "Revisar" dice
   por qué). Doble clic en la celda para corregir; lo corregido queda en azul y se recuerda.
   Doble clic en el nombre del archivo para abrirlo.
4. "Guardar Excel". El Excel tiene tres hojas:
   - Convenios: una fila por convenio (si el mismo convenio está en Word y en PDF, sale una sola vez)
   - Por barrio: una fila por cada barrio (para filtrar o contar por barrio)
   - Resumen: cuántos convenios y barrios hay en cada parroquia
   Las celdas amarillas también salen amarillas en el Excel.

El programa nunca inventa un dato: si no lo encuentra, lo deja vacío y amarillo.
Los PDF escaneados se leen con OCR: revise la ortografía de los nombres.
Los Word antiguos (.doc) se leen si la computadora tiene Word; si no, guárdelos como .docx.

DÓNDE QUEDA LO SUYO
Documentos\\Base de convenios: la lista, lo corregido a mano y los Excel guardados.

ACTUALIZAR
Se actualiza solo: cada vez que lo abre revisa si hay una versión nueva y, si la hay, la baja, se
cierra y se vuelve a abrir ya actualizado. Sin internet sigue con la que tiene. Lo suyo está en Documentos y no se pierde.
También puede hacer doble clic en actualizar.bat.
"""


def main() -> int:
    import PyInstaller.__main__

    if APP.exists():
        try:
            (APP / "BaseConvenios.exe").rename(APP / "BaseConvenios.exe")
        except FileNotFoundError:
            pass
        except PermissionError:
            print("ERROR: BaseConvenios.exe está abierto - ciérrelo y vuelva a intentar.")
            return 1
        shutil.rmtree(APP)
    args = [str(AQUI / "BaseConvenios.pyw"), "--name", "BaseConvenios", "--onedir", "--windowed", "--noconsole",
            "--noconfirm", "--clean", "--distpath", str(DESTINO), "--workpath", str(TRABAJO / "work"),
            "--specpath", str(TRABAJO), "--paths", str(AQUI), "--collect-data", "docx",
            "--hidden-import", "comtypes.client", "--hidden-import", "comtypes.automation"]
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
        print("AVISO: no hay tesseract_portable: los PDF escaneados no se podrán leer.")

    (APP / "logs").mkdir(exist_ok=True)
    (APP / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    sys.path.insert(0, str(RAIZ_REPO / "actualizador_programas"))
    import autoactualizar
    print("versión:", autoactualizar.agregar_al_paquete(APP, "Base de convenios", "BaseConvenios", "base-convenios", []))
    (APP / "Diagnostico.bat").write_text(
        '@echo off\r\ncd /d "%~dp0"\r\nstart "" BaseConvenios.exe --diagnostico\r\n', encoding="ascii")
    total = sum(f.stat().st_size for f in APP.rglob("*") if f.is_file())
    print(f"\nListo: {APP}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    return 0


if __name__ == "__main__":
    sys.exit(main())
