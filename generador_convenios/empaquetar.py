"""Empaqueta el Generador de convenios como carpeta portable.

Uso:  python generador_convenios/empaquetar.py
Resultado: generador_convenios/dist_usb/GeneradorConvenios/  <- copiar ESTA CARPETA (o el zip).
Usa el Tesseract de la carpeta tesseract_portable del repositorio (solo para tablas de frentistas
que vienen como imagen en el DTC).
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
APP = DESTINO / "GeneradorConvenios"

EXCLUIR = ["tkinter", "matplotlib", "pandas", "IPython", "pytest", "PyQt5", "PyQt6", "PySide6", "shiboken6",
           "scipy", "sklearn", "pypdf"]
TESSDATA = ["spa.traineddata", "osd.traineddata", "eng.traineddata"]

LEEME = """GENERADOR DE CONVENIOS (portable)
=================================

Arma el convenio de cogestión (adoquinado) a partir del DTC, con el léxico del convenio modelo
036-DPCYG-2026. Siempre hay una revisión humana antes de generar.

USO
1. Copie la carpeta "GeneradorConvenios" completa al escritorio o a la USB. No instala nada.
2. Doble clic en GeneradorConvenios.exe. Se abre una ventana de Edge (no necesita internet).
3. Arrastre a la lista de la izquierda:
   - los DTC (.docx),
   - los informes de viabilidad (.docx), el programa elige solo el que corresponde,
   - la MATRIZ DE ACTAS COMPROMISO (.xlsx), una sola vez: queda guardada.
4. Elija un DTC. A la izquierda se ve el DTC tal como vino; a la derecha, el convenio editable.
   Al hacer clic en un campo, el DTC se mueve solo a la parte de donde salió.
   Verde = tomado del DTC.  Azul = corregido por usted.  Amarillo = mirar.  Rojo = resolver.
5. Complete lo que falta (número, fecha, memorando, barrios, cédula, teléfono, correo), revise la
   tabla de frentistas fila por fila (si vino como imagen, cada fila tiene arriba su recorte), marque
   "Leí el convenio completo", escriba su nombre y pulse "Generar convenio".
   Con "Previsualizar convenio" se ve el convenio tal como saldrá, antes de generarlo.
6. El Word queda en Documentos\\Generador de convenios\\Convenios generados. Ábralo y dele una
   última lectura.
   La hoja de firmas queda SIEMPRE en página impar (es una sección que empieza en página impar) y
   el programa reparte el espacio de forma pareja para que la hoja anterior quede llena. Si la
   computadora tiene Word, lo usa para medir las hojas exactas; si no, las calcula solo.

Todo lo que se cambia se guarda solo: puede cerrar y seguir después.
Todo el trabajo (DTC cargados, revisiones, matriz, registro y convenios) se guarda en
Documentos\\Generador de convenios, FUERA de la carpeta del programa.
datos\\registro_revisiones.csv  quién generó cada convenio, cuándo y qué corrigió.

BUSCAR MIS DTC DESDE EL MEMORANDO
Botón "Buscar mis DTC (memorando)": elija la foto o el PDF del memorando de entrega. El programa lee
la tabla y deja marcadas las filas pintadas con marcador (revise las marcas y corrija el nombre si se
leyó mal). Elija la carpeta donde están todos los DTC (busca también en las subcarpetas) y pulse
"Buscar los DTC". Amarillo = hay otro parecido, elija; rojo = no lo encontró. "Cargar los marcados"
los copia a la lista (con su informe de viabilidad si está al lado). La carpeta original no se toca.

REVISAR EN LOTE (todos los DTC contra todos los convenios ya hechos, en Word o PDF)
Ponga en UNA carpeta (puede tener subcarpetas) los DTC y los convenios (Word o PDF, también PDF
escaneados y firmados). En un PDF escaneado se comparan los textos (montos, valor total, letras,
número, fecha, plazo); sus tablas se miran a mano. Si hay Word y PDF del mismo convenio, se
compara el Word y se avisa. El nombre de los
archivos no importa: el programa reconoce cuál es DTC y cuál convenio, y los empareja por la calle.
Botón "Revisar en lote", elija la carpeta y pulse "Revisar". Sale una tabla:
Rojo = no cuadra (montos, rubros del presupuesto, adoquines, bordillos, valor total, letras).
Amarillo = mirar (plazo, parroquia, falta número/fecha/cédula, emparejado por parecido).
Verde = cuadra.  Gris = DTC sin convenio.  Abajo: convenios sin DTC y archivos que no se leyeron.
Toque una fila para ver qué no cuadra; "Ver lado a lado" abre el DTC y el convenio con esas
diferencias en la columna de Revisión. El resumen queda también en Excel, en
Documentos\\Generador de convenios\\Revisiones. La carpeta elegida no se cambia.

ACTUALIZAR
Se actualiza solo: cada vez que lo abre revisa si hay una versión nueva y, si la hay, la baja, se
cierra y se vuelve a abrir ya actualizado. Sin internet sigue con la que tiene. El trabajo está en Documentos y no se pierde.
También puede hacer doble clic en actualizar.bat.
Los convenios ya generados muestran "Pasar a la versión nueva": los vuelve a generar con las
mejoras, con lo que ya se revisó y corrigió. El archivo de antes queda en "versiones anteriores".

CONVENIOS WORD HECHOS ANTES (o con la carpeta vieja borrada)
Cópielos en Documentos\\Generador de convenios\\Convenios generados. El programa los reconoce:
- "Ordenar las hojas" los deja bien ordenados (firmas en hoja propia, nada partido, final impar)
  sin cambiar el texto; el de antes queda en "versiones anteriores".
- Al abrir el DTC de uno de ellos, se trae lo que ya estaba llenado (número, fecha, representante,
  cédula, teléfono, correo, barrios, antecedentes, memorando y objetivo).
"""


def main() -> int:
    import PyInstaller.__main__

    if APP.exists():
        try:
            (APP / "GeneradorConvenios.exe").rename(APP / "GeneradorConvenios.exe")
        except PermissionError:
            print("ERROR: GeneradorConvenios.exe está abierto - ciérrelo y vuelva a intentar.")
            return 1
        for hijo in APP.iterdir():  # nunca se borra lo del usuario
            if hijo.name in ("datos", "logs", "convenios_generados"):
                continue
            shutil.rmtree(hijo) if hijo.is_dir() else hijo.unlink()
    sep = os.pathsep
    args = [str(AQUI / "generador.pyw"), "--name", "GeneradorConvenios", "--onedir", "--windowed", "--noconfirm",
            "--clean", "--distpath", str(DESTINO), "--workpath", str(TRABAJO / "work"), "--specpath", str(TRABAJO),
            "--paths", str(AQUI),
            "--add-data", f"{AQUI / 'plantilla'}{sep}plantilla",
            "--add-data", f"{AQUI / 'web'}{sep}web",
            "--collect-data", "docx",
            "--hidden-import", "PIL.WmfImagePlugin",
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
        print("AVISO: no hay tesseract_portable: las tablas de frentistas en imagen se escribirán a mano.")
    (APP / "logs").mkdir(exist_ok=True)
    (APP / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    sys.path.insert(0, str(RAIZ_REPO / "actualizador_programas"))
    import autoactualizar
    print("versión:", autoactualizar.agregar_al_paquete(APP, "Generador de convenios", "GeneradorConvenios", "generador-convenios", ['convenios_generados']))
    (APP / "Diagnostico.bat").write_text(
        '@echo off\r\ncd /d "%~dp0"\r\nGeneradorConvenios.exe --diagnostico\r\ntype logs\\diagnostico.txt\r\npause\r\n',
        encoding="ascii")
    total = sum(f.stat().st_size for f in APP.rglob("*") if f.is_file())
    print(f"\nListo: {APP}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    return 0


if __name__ == "__main__":
    sys.exit(main())
