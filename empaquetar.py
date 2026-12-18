"""Fase 7: empaqueta el Archivador como carpeta portable para USB.

Uso (en el equipo de desarrollo, con las dependencias instaladas):
    python empaquetar.py

Resultado: dist_usb/Archivador/  <- copiar ESTA CARPETA COMPLETA a la USB.
Contiene Archivador.exe (PyInstaller --onedir, sin consola), la carpeta
_internal (Python y librerias), config/, tesseract_portable/ (solo lo
necesario para leer en español) y carpetas vacias salida/, logs/, datos/.
No usa --onefile: ese modo se descomprime en %TEMP% y suele bloquearlo el
antivirus o las politicas de los equipos institucionales.
"""
from __future__ import annotations

import datetime
import json
import os
import shutil
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
TRABAJO = RAIZ / "build_usb"
DESTINO = RAIZ / "dist_usb"
APP = DESTINO / "Archivador"

# modulos que no usa el programa y solo agrandarian el paquete
# (QtWebEngine y QtNetwork SÍ van desde 2026-12-18: navegador para bajar los PDF del SERCOP)
EXCLUIR = ["tkinter", "matplotlib", "pandas", "IPython", "pytest", "PyQt5", "PyQt6", "PySide6.Qt3DCore",
           "PySide6.QtQuick", "PySide6.QtQml", "PySide6.QtMultimedia", "PySide6.QtCharts",
           "PySide6.QtDataVisualization", "PySide6.QtSql", "PySide6.QtOpenGL", "scipy", "pyflakes"]

TESSDATA = ["spa.traineddata", "osd.traineddata", "eng.traineddata", "pdf.ttf"]

LEEME = """ARCHIVADOR DIGITAL PORTABLE
===========================

INICIO: ELIJA EL CONVENIO Y SIGA LOS PASOS
- Al abrir, la pantalla Inicio pide la carpeta del convenio (se recuerda, y las ultimas 8
  quedan en la lista). Desde ahi todas las pantallas se llenan solas con sus carpetas,
  numero, Excel maestro, indice y carpeta de entrega.
- El menu esta en el orden del cierre: 1. PREPARAR LA CARPETA, 2. ANALIZAR E INFORME,
  3. ENTREGAR, y HERRAMIENTAS. Pase el mouse sobre cada opcion para ver para que sirve.
- Inicio muestra que pasos ya estan hechos (con el archivo que dejo cada uno, boton Abrir)
  y el boton "Siguiente paso" lleva a la pantalla que toca.

COMO USARLO
1. Copie esta carpeta "Archivador" COMPLETA a la memoria USB (o a cualquier carpeta).
2. Doble clic en Archivador.exe.
   No necesita instalar nada, ni Python, ni permisos de administrador, ni internet.

PRIMERA VEZ EN UN EQUIPO NUEVO
- Doble clic en "Diagnostico.bat": revisa que todo funcione en ese equipo y deja el
  informe en logs\\diagnostico.txt.
- Si Windows muestra "Windows protegió su PC": pulse "Más información" y luego
  "Ejecutar de todas formas" (el programa no esta firmado digitalmente).

DONDE QUEDA CADA COSA (todo dentro de esta carpeta)
- salida\\<lote>\\documentos\\       PDF buscables con nombre AAAA-MM-DD_Tipo_Numero.pdf
- salida\\<lote>\\revision_manual\\  documentos con datos dudosos
- salida\\<lote>\\indice.xlsx        indice en Excel
- config\\                           configuracion y reglas editables
- datos\\correcciones.sqlite         correcciones hechas en la pantalla Revision
- logs\\                             registros

IMPORTANTE
- Los PDF originales nunca se modifican.
- No borre ni mueva la carpeta _internal ni tesseract_portable.

PAGINAS REPETIDAS Y ORDEN
- Las paginas repetidas seguras se quitan solas (hoja "Paginas quitadas" del indice);
  las dudosas quedan para revision. En la pantalla Revision se pueden mover paginas,
  quitar o restaurar. Reglas: config\\reglas\\orden_y_repetidas.json

BUSCAR EN EL INDICE Y QUITAR REPETIDOS (menu: Herramientas y Preparar)
- 5. Buscar en el indice: elige el indice y las carpetas; dice donde esta cada documento,
  lo abre, lo imprime o junta varios en un solo PDF (queda en salida\\Para imprimir).
- 6. Quitar repetidos: busca archivos iguales en las carpetas elegidas; los repetidos van a
  una carpeta de cuarentena "_REPETIDOS_cuarentena" y se pueden devolver con un clic.
- Sus preferencias se guardan en datos\\ (no se pierden al actualizar).

REVISAR ESCANEADO (menu: Entregar)
- Elija el PDF que esta escaneando (aunque sea solo imagen) y la carpeta de entrega.
  El programa lee el escaneado (OCR), lo compara pagina por pagina con los documentos de
  la carpeta y dice cuales estan, cuales estan incompletos y cuales FALTAN.
- Tambien busca los documentos FISICOS del informe de la entrega por su numero y fecha.
- El informe queda al lado del escaneado: <escaneado>_REVISION.xlsx. El boton "Juntar
  faltantes" arma <escaneado>_FALTANTES.pdf para imprimir lo que falta.
- Las paginas ya leidas se guardan en datos\\cache_ocr.json: al revisar de
  nuevo despues de escanear mas hojas, solo se leen las nuevas.

PAQUETE PARA INFORME DE CIERRE (menu: Analizar, Informe de cierre)
- Agregue los PDF escaneados de la carpeta de un convenio (o la carpeta) y pulse
  "Armar paquete". El programa los lee, quita paginas repetidas, separa los documentos
  y arma un texto corto para mandar a Claude en vez de los PDF (gasta muchos menos tokens).
- Queda en <carpeta>_PAQUETE_CIERRE: PAQUETE_PARA_CLAUDE.md (lo que se manda; con
  "Copiar paquete" se pega directo en el chat), TEXTO_COMPLETO.md (todo el texto, por si
  Claude pide una pagina) e INDICE_CARPETA.xlsx (indice, checklist A01-A13, montos y
  linea de tiempo para revisar a mano).
- Tambien crea <NRO>_00_REGISTRO-MAESTRO_borrador.xlsx: el Excel maestro con sus hojas,
  listas y formulas, con lo que se encontro en AMARILLO y su fuente (documento y pagina).
  Lo que no se encontro queda vacio. Si usted ya edito el borrador, no se reemplaza.
- El checklist y los datos son AUTOMATICOS: sirven de guia, hay que verificarlos.
- EXPEDIENTE POR PARTES: si primero llega solo el expediente de Financiero y despues
  los demas, arme el paquete con el primero y luego elija el convenio en "Convenio en
  curso", indique de donde viene el expediente nuevo, agregue sus PDF y pulse "Agregar
  al convenio". Solo se lee lo nuevo y sale NOVEDADES_<n>_<origen>.md: mande eso a
  Claude en la misma conversacion ("Copiar novedades"). No borre SEGUIMIENTO.json ni la
  carpeta _lecturas: son la memoria del convenio.
- PASO 2 (informe Word): cuando el Excel maestro ya este completo, eligalo abajo y pulse
  "Generar informe Word". Sale <NRO>_INFORME_TECNICO_ECONOMICO_borrador.docx con el
  formato del informe (membrete, secciones 1-12, tablas y cifras del Excel) y en AMARILLO
  lo que hay que redactar. "Copiar texto para Claude" copia <NRO>_PARA_CLAUDE_redaccion.md:
  pide solo esa redaccion, con los datos justos (pocos tokens). Si usted ya edito el
  informe borrador, no se reemplaza (sale _borrador_2). Plantilla:
  config\\plantillas\\informe_cierre.docx.
- Reglas editables: config\\reglas\\paquete_cierre.json. Lo leido se guarda en
  datos\\cache_ocr.json.

ORDENAR CARPETA DEL CONVENIO (menu: Preparar)
- Elija la carpeta de un convenio o la carpeta CONVENIOS entera y pulse Revisar.
- Deja <NRO>_INVENTARIO_CARPETA.xlsx en 00_CONTROL: que documentos hay y donde, que falta
  del checklist A01-A13 y que archivos estan repetidos. Word y Excel no se tocan.
- Los repetidos marcados van a _REPETIDOS_cuarentena dentro del convenio: "Devolver la
  cuarentena" los regresa; "Borrar la cuarentena para siempre" los elimina (pide confirmar).
- Propone el orden: documentos a 01_HABILITANTES (separados de los escaneados grandes y
  copiados del expediente de Financiero, que queda entero en 05), Excel maestro a
  00_CONTROL, fotos a 06_CAMPO, informes e indices a 09_INFORME_CIERRE. Solo se hace lo
  marcado al pulsar "Aplicar lo marcado"; "Deshacer el ultimo orden" lo revierte.
- "Cruzar documentos nuevos": elija lo que llego; dice "ya lo tienes en..." o "no lo
  tenias, va en..." y lo guarda donde va (marque "expediente de Financiero" si lo es).
- Tambien encuentra Word, Excel y fotos repetidos (identicos), propone quitar carpetas vacias
  (y quita solas las que quedan vacias al ordenar) y APRENDE: donde guarda usted cada cosa en
  los convenios ya ordenados, y lo que deja sin marcar (la proxima vez viene sin marcar).
  Se guarda en datos\\orden_aprendido.json.
- CARPETAS VIEJAS: elija la carpeta CONVENIOS entera, Revisar, y "Aplicar en todos los
  convenios" hace lo marcado en todos a la vez (cada uno se puede deshacer).

BARRAS DE AVANCE (Informe de cierre y Ordenar carpeta)
- Mientras lee, muestra cuantos archivos van y las paginas del archivo actual.
- "Saltar este archivo" deja el archivo que se esta leyendo (muy grande o largo) y sigue
  con el siguiente. Queda como OMITIDO en el resultado y en el inventario; lo ya leido
  de el se guarda, asi la proxima vez avanza mas rapido.

INDICE DE DOCUMENTOS DESDE EL INFORME FINAL (menu: Entregar, Indice y carpeta entrega)
- Elija el informe final (.docx) y la carpeta del convenio, y pulse "Crear indice desde el
  informe". El programa lee el informe con sus numerales (2.5, 7.1, 11.c...), saca cada
  documento que cita (memorandos, oficios, comprobantes, contratos, facturas, actas,
  modificatorios, visitas tecnicas, memoria fotografica...) con su fecha y monto, y lo
  busca en las carpetas: archivo y hojas exactas (lee los PDF por dentro, con OCR).
- Sale <NRO>_INDICE_DOCUMENTOS_RESPALDO.docx junto al informe (con su membrete), por etapas
  A-E, y <NRO>_INDICE_DOCUMENTOS_RESPALDO_revision.xlsx (como se ubico cada uno y que dice
  el informe). Lo dudoso o no hallado queda en AMARILLO: reviselo antes de entregar.
- El indice queda elegido arriba: pulse "Crear carpeta de entrega" para procesarlo.
- El ORIGEN sale de la carpeta del archivo (05_FINANCIERO = Dir. Financiera, carpetas
  escaneadas = carpeta del convenio...). Reglas: config\\reglas\\indice_informe.json.

CARPETA DE ENTREGA QUE YA EXISTE: SE ACTUALIZA
- Si la carpeta de entrega ya existe, "Crear carpeta de entrega" la ACTUALIZA (no crea _2):
  lo que no cambio se deja igual, lo nuevo se agrega, lo que ya no va (p. ej. cambio la
  numeracion) va a la Papelera (en flash o red, a _REEMPLAZADOS_<carpeta>). Lo que usted
  puso a mano en la carpeta no se toca. El nombre sugerido es ENTREGA_<convenio>.
- COMPLETAR DE A POCO: al elegir el indice, si esa carpeta ya se hizo, el programa muestra
  que documentos faltaban y vuelve a poner las carpetas donde ya busco. Agregue otra carpeta
  (o ponga los archivos nuevos en las mismas) y pulse "Actualizar carpeta de entrega": le dice
  cuales aparecieron ("NUEVO" en la tabla), cuantos archivos nuevos hallo, cuales siguen
  faltando, o "INDICE COMPLETO" cuando ya no falta nada.

OCR UNA SOLA VEZ
- Toda hoja escaneada que el programa lee con OCR (en cualquier pantalla) queda con su texto
  invisible DENTRO del mismo PDF (sin copia aparte, con la misma fecha). Desde ahi Ctrl+F
  funciona en cualquier programa y nunca se vuelve a pasar OCR, aunque mueva o renombre el
  archivo. Lo leido tambien queda en datos\\cache_ocr.json.
- No se toca: PDF con clave, PDF firmados electronicamente, o archivos abiertos en otro
  programa (esos solo quedan en la memoria). Para apagarlo: config\\config.json,
  "ocr_dentro_del_pdf": false.

OCR EN LOS PDF DE LA CARPETA DE ENTREGA
- Las hojas escaneadas de los PDF que salen en la carpeta de entrega quedan con su texto
  (invisible, se puede buscar con Ctrl+F y copiar). Se usa el OCR ya guardado en
  datos\\cache_ocr.json: no se vuelve a pasar OCR.

INDICE EN PDF CON ENLACES (carpeta de entrega y partes para Quipux)
- La carpeta de entrega trae 00_INDICE_<convenio>.pdf: clic en un documento y se abre.
- Las partes para Quipux traen <NOMBRE>_INDICE.pdf: clic en "Parte N, hoja X" y se abre esa
  parte justo en la hoja del documento. (El indice de la entrega no se mete en las partes.)
- El indice debe quedar en la MISMA carpeta que los archivos, con sus nombres sin cambiar.
  Abralo con Adobe Acrobat Reader: el visor de Edge o Chrome no abre enlaces a otros archivos.

PARTES PARA QUIPUX (menu: Entregar)
- Quipux acepta archivos de maximo 10 MB. Elija el RAR (o ZIP, 7z, o la carpeta) con los
  PDF de respaldo y pulse "Comprimir y dividir".
- Orden: por nombre (los que empiezan con AAAA-MM-DD quedan cronologicos) o segun un .txt
  con un nombre de archivo por linea (con o sin .pdf, sin importar tildes ni mayusculas).
  Los PDF que no esten en el .txt van al final y se avisa.
- Comprime en escala de grises a 150 ppp (marque "Dejar a color" si hace falta) y une todo
  en partes de maximo 9,5 MB: <NOMBRE>_ANEXO_parte_1_de_N.pdf. Ningun documento se corta,
  salvo que uno solo pase del limite (entonces se divide por paginas).
- Queda en una carpeta NUEVA <NOMBRE>_QUIPUX al lado del RAR, con <NOMBRE>_CONTROL.xlsx y
  <NOMBRE>_CONTROL.txt (partes, documentos, paginas, peso original y final). Los originales
  no se tocan; lo descomprimido va a una carpeta temporal que se borra al terminar.
- Para abrir RAR usa 7-Zip, que va incluido en la carpeta 7zip (licencia en 7zip\\License.txt).

ACTUALIZAR A UNA VERSION NUEVA SIN PERDER LO APRENDIDO
Doble clic en "actualizar.bat" (en esta misma carpeta): baja la version nueva, cierra el
Archivador, cambia los archivos y lo vuelve a abrir. Si algo falla, todo queda como estaba.
Conserva datos\\, salida\\, logs\\, su configuracion (config\\config.json) y lo aprendido
(config\\reglas\\tipos_aprendidos.json). Necesita internet.

A mano (sin internet o si el actualizador no funciona):
1. Cierre Archivador.exe.
2. Copie la carpeta "Archivador" nueva ENCIMA de la que ya tiene y elija
   "Reemplazar los archivos en el destino".
   La version nueva no trae datos\\correcciones.sqlite ni
   config\\reglas\\tipos_aprendidos.json, asi que los suyos se conservan,
   igual que la carpeta salida\\.
(Por seguridad, antes puede copiar esos dos archivos a otra carpeta.)
"""

# datos que aprende cada equipo: nunca se copian al paquete (pisarian los del usuario)
NO_COPIAR = {"tipos_aprendidos.json"}


def agregar7zip(app: Path) -> None:
    """7-Zip portable (7z.exe + 7z.dll) para abrir RAR en la pantalla Partes para Quipux. Licencia GNU LGPL con la
    restriccion de unRAR (se puede repartir gratis; no permite crear RAR): va License.txt al lado.
    Se toma del 7-Zip instalado en el equipo que arma (GitHub Actions lo trae) o de SIETE_ZIP."""
    origenes = [os.environ.get("SIETE_ZIP", "")]
    for pf in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)"):
        if os.environ.get(pf):
            origenes.append(os.path.join(os.environ[pf], "7-Zip"))
    for o in origenes:
        if o and (Path(o) / "7z.exe").exists() and (Path(o) / "7z.dll").exists():
            destino = app / "7zip"
            destino.mkdir(exist_ok=True)
            for nombre in ("7z.exe", "7z.dll", "License.txt", "readme.txt"):
                if (Path(o) / nombre).exists():
                    shutil.copy2(Path(o) / nombre, destino / nombre)
            print("7-Zip incluido desde", o)
            return
    if os.environ.get("GITHUB_ACTIONS"):
        raise SystemExit("ERROR: no se encontro 7-Zip para incluirlo (hace falta para abrir RAR).")
    print("AVISO: no se encontro 7-Zip; el paquete no podra abrir RAR (ZIP y carpetas si).")


def agregarActualizador(app: Path) -> None:
    """actualizar.bat + actualizar.ps1 (doble clic) y actualizacion.json: baja la version nueva del
    repositorio PRIVADO de descargas con la llave de SOLO LECTURA (secreto DESCARGAS_LECTURA, la
    pone GitHub Actions al armar; armado en la PC sin llave: el actualizador avisa que no puede)."""
    for nombre in ("actualizar.bat", "actualizar.ps1"):
        shutil.copy2(RAIZ / "actualizador" / nombre, app / nombre)
    version = os.environ.get("VERSION_ARCHIVADOR") or datetime.datetime.now().strftime("%Y.%m.%d.%H%M")
    (app / "version.txt").write_text(version, encoding="utf-8")
    cfg = {"programa": "Archivador", "exe": "Archivador.exe",
           "repo": "David-Francisco-Orquera/descargas", "etiqueta": "archivador", "archivo": "Archivador.zip",
           "token": os.environ.get("DESCARGAS_LECTURA", ""),
           # carpetas del usuario que nunca se tocan (el paquete trae salida/ vacia)
           "conservar": ["salida", "respaldos"],
           # dentro de config/: su configuracion se queda y se devuelve lo que la version nueva no trae
           "mantener": ["config\\config.json"],
           "devolver_en": ["config"]}
    (app / "actualizacion.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=1), encoding="utf-8")


def main() -> int:
    import PyInstaller.__main__

    if APP.exists():
        # si el programa empaquetado esta abierto, Windows bloquea sus archivos:
        # se avisa ANTES de borrar nada para no dejar la carpeta a medias
        bloqueado = APP / "logs" / "archivador.log"
        try:
            if bloqueado.exists():
                bloqueado.rename(bloqueado)
            (APP / "Archivador.exe").rename(APP / "Archivador.exe")
        except PermissionError:
            print("ERROR: Archivador.exe esta abierto desde", APP, "- cierrelo y vuelva a intentar.")
            return 1
        shutil.rmtree(APP)
    args = [
        str(RAIZ / "archivador.pyw"),
        "--name", "Archivador",
        "--onedir", "--windowed", "--noconfirm", "--clean",
        "--distpath", str(DESTINO), "--workpath", str(TRABAJO / "work"),
        "--specpath", str(TRABAJO),
        "--paths", str(RAIZ),
        "--hidden-import", "main",
        "--hidden-import", "generador_convenios.conv.letras",   # monto en letras del informe de cierre
        "--hidden-import", "PySide6.QtWebEngineWidgets",        # navegador de «Bajar PDF del proceso»
        "--hidden-import", "PySide6.QtWebEngineCore",
    ]
    for m in EXCLUIR:
        args += ["--exclude-module", m]
    print("Ejecutando PyInstaller…")
    PyInstaller.__main__.run(args)

    # --- archivos editables y Tesseract, al lado del .exe (rutas relativas)
    (APP / "config" / "reglas").mkdir(parents=True, exist_ok=True)
    shutil.copy2(RAIZ / "config" / "config.json", APP / "config" / "config.json")
    for regla in (RAIZ / "config" / "reglas").glob("*.json"):
        if regla.name not in NO_COPIAR:
            shutil.copy2(regla, APP / "config" / "reglas" / regla.name)
    (APP / "config" / "plantillas").mkdir(parents=True, exist_ok=True)
    for plantilla in (RAIZ / "config" / "plantillas").glob("*.docx"):
        shutil.copy2(plantilla, APP / "config" / "plantillas" / plantilla.name)
    # (la clave de API, si existiera, NO se copia)

    tess_origen = RAIZ / "tesseract_portable"
    tess_dest = APP / "tesseract_portable"
    (tess_dest / "tessdata").mkdir(parents=True, exist_ok=True)
    shutil.copy2(tess_origen / "tesseract.exe", tess_dest / "tesseract.exe")
    for dll in tess_origen.glob("*.dll"):
        shutil.copy2(dll, tess_dest / dll.name)
    for nombre in TESSDATA:
        shutil.copy2(tess_origen / "tessdata" / nombre, tess_dest / "tessdata" / nombre)
    for carpeta in ("configs", "tessconfigs"):
        shutil.copytree(tess_origen / "tessdata" / carpeta, tess_dest / "tessdata" / carpeta,
                        dirs_exist_ok=True)

    for vacia in ("salida", "logs", "datos"):
        (APP / vacia).mkdir(exist_ok=True)
    (APP / "LEEME.txt").write_text(LEEME, encoding="utf-8-sig")
    agregar7zip(APP)
    agregarActualizador(APP)
    (APP / "Diagnostico.bat").write_text(
        '@echo off\r\ncd /d "%~dp0"\r\nstart "" Archivador.exe --diagnostico\r\n', encoding="ascii")

    total = sum(f.stat().st_size for f in APP.rglob("*") if f.is_file())
    print(f"\nListo: {APP}\nTamaño total: {total / 1024 / 1024:.0f} MB")
    print("Copie la carpeta 'Archivador' completa a la USB.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
