"""Pruebas de la biblioteca con datos FICTICIOS. Correr: python -m pytest biblioteca/pruebas -q"""
import datetime as dt
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

from piezas import cierre, excel, letras, rutas, textos
from piezas import plantilla_word as pw
from piezas.caducidad import Caducidad, detener_si_vencio
from piezas.licencia import Licencia, nueva_huella
from piezas.sin_consola import abrir, ejecutar


@pytest.fixture(autouse=True)
def trabajo(tmp_path, monkeypatch):
    rutas.NOMBRE = "Prueba Biblioteca"
    monkeypatch.setenv("PRUEBA_BIBLIOTECA_DATOS", str(tmp_path / "trabajo"))
    cierre._cerrando.clear()
    yield
    cierre.cerrar_todo(1)
    cierre._cerrando.clear()


# ----------------------------------------------------------------------------- textos y letras
def test_textos():
    assert textos.cedula_valida("1710034065")
    assert not textos.cedula_valida("1710034066")
    assert "10" in textos.problema_cedula("123")
    assert textos.problema_celular("987654321") == "le falta el 0 inicial"
    assert textos.arreglar_celular("987654321") == "0987654321"
    assert textos.clave("José  Peña, Ibarra!") == "JOSE PEÑA IBARRA"
    assert textos.parecido("Pérez Juan", "Juan Perez") == 1.0
    assert textos.parroquia_de_texto("barrio del priorato") == "La Dolorosa del Priorato"
    assert textos.fecha_larga(dt.date(2026, 11, 21)) == "21 de noviembre de 2026"
    assert textos.fecha_larga(dt.date(2026, 11, 21), con_dia=True).startswith("Sábado")
    assert textos.tratamiento_para("MARIA LOPEZ") == "Señora."
    assert textos.tratamiento_para("JUAN LOPEZ") == "Señor."
    assert textos.nombre_propio("MONICA DEL PILAR CAICEDO") == "Monica del Pilar Caicedo"
    assert textos.mismo_representante("MONICA DEL PILAR CAICEDO", "MONICA DEL PILAR CAICEDO ALBUJA")
    assert textos.unir_calles(["A", "B", "C"]) == "A, B y C."


def test_letras():
    assert letras.entero_en_letras(21000) == "VEINTIÚN MIL"
    assert letras.dolares_en_letras("397.850,74").startswith("TRESCIENTOS NOVENTA Y SIETE MIL OCHOCIENTOS CINCUENTA CON 74/100")
    assert letras.formato_numero(397850.74) == "397.850,74"
    assert letras.a_decimal("USD 1,470.00") == letras.a_decimal("1470")
    assert letras.fecha_comparecencia(5, 11, 2026) == "a los 05 días del mes de noviembre del dos mil veintiséis"


# ----------------------------------------------------------------------------- rutas
def test_rutas(tmp_path):
    assert rutas.carpeta_trabajo() == tmp_path / "trabajo"
    assert rutas.carpeta_datos().is_dir()
    assert rutas.nombre_archivo_seguro('a/b:c*"d?.') == "a b c d"
    assert rutas.nombre_archivo_seguro("") == "sin nombre"


# ----------------------------------------------------------------------------- sin consola y cierre
def test_ejecutar_oculto():
    r = ejecutar([sys.executable, "-c", "print('hola')"], timeout=30)
    assert r.returncode == 0 and b"hola" in r.stdout
    assert not cierre._procesos


def test_timeout_no_deja_proceso():
    with pytest.raises(subprocess.TimeoutExpired):
        ejecutar([sys.executable, "-c", "import time; time.sleep(60)"], timeout=1)
    assert not cierre._procesos


def test_cerrar_todo_mata_hijos_hilos_y_acciones():
    p = abrir([sys.executable, "-c", "import time; time.sleep(60)"])
    hechos = []

    class Hilo(threading.Thread):
        parar = False

        def run(self):
            while not self.parar:
                time.sleep(0.05)
            hechos.append("hilo")

    h = Hilo()
    h.start()
    cierre.registrar_hilo(h)
    cierre.al_cerrar(lambda: hechos.append("accion"))
    cierre.cerrar_todo(5)
    p.wait(10)
    assert p.poll() is not None
    assert not h.is_alive()
    assert hechos == ["hilo", "accion"]
    assert cierre.cerrando()


# ----------------------------------------------------------------------------- licencia
def test_licencia(tmp_path):
    sal, hu = nueva_huella("clave de prueba")
    sitios = [tmp_path / "a" / "uno.dat", tmp_path / "b" / "dos.bin"]
    lic = Licencia("Prueba", sal, hu, dias=30, sitios=sitios)
    hoy = dt.date(2026, 1, 1)
    e = lic.estado(hoy)
    assert e["activo"] and e["hasta"] == "2026-01-31" and e["dias_restantes"] == 30
    assert not lic.estado(dt.date(2026, 2, 5))["activo"]
    assert not lic.desbloquear("otra", dt.date(2026, 2, 5))
    assert lic.desbloquear(' "clave de prueba" ', dt.date(2026, 2, 5))
    assert lic.estado(dt.date(2026, 2, 6))["activo"]
    # borrar un archivo: se recupera del otro
    sitios[0].unlink()
    assert lic.estado(dt.date(2026, 2, 7))["activo"]
    # reloj atrasado: bloquea
    assert not lic.estado(dt.date(2026, 1, 10))["activo"]
    # archivo editado a mano: bloquea
    lic2 = Licencia("Prueba2", sal, hu, sitios=[tmp_path / "c.dat"])
    lic2.estado(hoy)
    Licencia._oculto(tmp_path / "c.dat", False)  # en Windows queda oculto y no se puede sobrescribir
    (tmp_path / "c.dat").write_bytes(b"cualquier cosa")
    assert not lic2.estado(hoy)["activo"]


# ----------------------------------------------------------------------------- caducidad
def test_caducidad(tmp_path, monkeypatch):
    sitios = [tmp_path / "a" / "uno.dat", tmp_path / "b" / "dos.bin"]
    cad = Caducidad("Prueba", "2026-12-30", sitios=sitios)
    e = cad.estado(dt.date(2026, 11, 30))
    assert e["vigente"] and e["dias_restantes"] == 30 and cad.mensaje(e) == ""
    e = cad.estado(dt.date(2026, 12, 27))           # sin avisos previos (David 2026-12-03)
    assert e["vigente"] and cad.mensaje(e) == ""
    e = cad.estado(dt.date(2026, 12, 30))           # último día: todavía funciona, sin aviso
    assert e["vigente"] and cad.mensaje(e) == ""
    e = cad.estado(dt.date(2026, 12, 31))           # desde el 31: ya no
    assert not e["vigente"] and e["motivo"] == "fecha" and "ya no se puede usar" in cad.mensaje(e)
    # atrasar el reloj después de haberlo visto vencido: tampoco
    e = cad.estado(dt.date(2026, 12, 1))
    assert not e["vigente"] and e["motivo"] == "reloj"
    # borrar un archivo: se recupera del otro
    sitios[0].unlink()
    assert not cad.estado(dt.date(2026, 12, 1))["vigente"]
    # archivo editado a mano: no abre
    cad2 = Caducidad("Prueba2", "2026-12-30", sitios=[tmp_path / "c.dat"])
    cad2.estado(dt.date(2026, 11, 30))
    Caducidad._oculto(tmp_path / "c.dat", False)
    (tmp_path / "c.dat").write_bytes(b"cualquier cosa")
    assert cad2.estado(dt.date(2026, 11, 30))["motivo"] == "alterado"
    # programas existentes: detener_si_vencio sale si caducó, sigue si no
    import piezas.caducidad as _cad
    monkeypatch.setattr(_cad, "_cuadro", lambda *a, **k: None)   # sin cuadro que espere un clic
    detener_si_vencio(Caducidad("Prueba3", "2099-12-30", sitios=[tmp_path / "d.dat"]))
    with pytest.raises(SystemExit):
        detener_si_vencio(Caducidad("Prueba4", "2000-01-01", sitios=[tmp_path / "e.dat"]))


# ----------------------------------------------------------------------------- Word
def _plantilla(ruta: Path):
    import docx
    d = docx.Document()
    p = d.add_paragraph()
    p.add_run("Señor {{NOM")
    p.add_run("BRE}}, de ")
    p.add_run("{{CALLE}}").bold = True
    t = d.add_table(rows=1, cols=1)
    t.cell(0, 0).text = "Fecha: {{FECHA}}"
    d.sections[0].header.paragraphs[0].text = "Oficio {{OFICIO}}"
    d.save(str(ruta))


def test_plantilla_word(tmp_path):
    _plantilla(tmp_path / "p.docx")
    assert pw.campos_en_plantilla(tmp_path / "p.docx") == {"NOMBRE", "CALLE", "FECHA", "OFICIO"}
    d = pw.llenar(tmp_path / "p.docx", {"NOMBRE": "Ana", "CALLE": "Bolívar", "FECHA": "hoy"})
    texto = "\n".join(p.text for p in pw.todos_los_parrafos(d))
    assert "Señor Ana, de Bolívar" in texto and "Fecha: hoy" in texto
    assert pw.faltantes(d) == {"OFICIO"}
    assert d.paragraphs[0].runs[2].bold  # conserva el formato
    d2 = pw.llenar(tmp_path / "p.docx", {"NOMBRE": "Luis", "CALLE": "Sucre", "FECHA": "x", "OFICIO": "1"})
    todos = pw.juntar([d, d2])
    todos.save(str(tmp_path / "todos.docx"))
    assert "pageBreakBefore" in todos.element.body.xml


def test_leer_word_y_pdf(tmp_path):
    import docx
    import pymupdf
    from piezas.leer_documentos import buscar_archivos, leer
    d = docx.Document()
    d.add_paragraph("CONVENIO NRO. 999")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "ALCALDE", "SEÑOR PEDRO"
    t.cell(1, 0).text, t.cell(1, 1).text = "GAD", "C.C. 1710034065"
    d.save(str(tmp_path / "c.docx"))
    doc = leer(tmp_path / "c.docx")
    assert doc.tipo == "Word" and "SEÑOR PEDRO\nC.C. 1710034065" in doc.todo()

    pdf = pymupdf.open()
    pdf.new_page().insert_text((50, 70), "Texto de prueba en un PDF con texto suficiente para no ser escaneado " * 2)
    pdf.save(str(tmp_path / "t.pdf"))
    doc = leer(tmp_path / "t.pdf")
    assert doc.tipo == "PDF" and "Texto de prueba" in doc.inicio(1)
    doc.cerrar()
    (tmp_path / "~$c.docx").write_text("x")
    assert sorted(Path(x).name for x in buscar_archivos([tmp_path])) == ["c.docx", "t.pdf"]


def test_ocr_escaneado(tmp_path):
    import pymupdf
    from piezas import ocr
    from piezas.leer_documentos import leer
    if not ocr.disponible():
        pytest.skip("sin Tesseract en esta máquina")
    pdf = pymupdf.open()
    pag = pdf.new_page()
    pag.insert_text((50, 80), "CONVENIO DE PRUEBA 998", fontsize=20)
    pix = pag.get_pixmap(dpi=200)
    img = pymupdf.open()
    img.new_page().insert_image(img[0].rect, stream=pix.tobytes("png"))
    img.save(str(tmp_path / "esc.pdf"))
    doc = leer(tmp_path / "esc.pdf")
    assert doc.tipo == "PDF escaneado (OCR)"
    assert "998" in doc.inicio(1) and doc.ocr_hojas == [1], ocr.ULTIMO_ERROR
    doc.cerrar()


# ----------------------------------------------------------------------------- Excel
def test_excel(tmp_path):
    from openpyxl import load_workbook
    h = excel.Hoja("Personas", [("Cédula", 13), ("Nombre", 30), ("Fecha", 12)],
                   [["1710034065", "Ana", dt.date(2026, 1, 2)], ["123", "Luis", None]], amarillas={(1, 0)})
    excel.guardar([h], tmp_path / "x.xlsx")
    ws = load_workbook(tmp_path / "x.xlsx")["Personas"]
    assert ws["A3"].fill.fgColor.rgb.endswith("FFF2CC") and ws.freeze_panes == "A2"
    # tabla con título arriba (como la matriz de invitaciones)
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.append(["PARROQUIA SAN FRANCISCO"])
    wb.active.append([])
    wb.active.append(["No.", "Calle", "Representante"])
    wb.active.append([1, "Bolívar", "Ana"])
    wb.save(tmp_path / "m.xlsx")
    filas = excel.leer_tabla(tmp_path / "m.xlsx")
    assert filas == [{"No.": 1, "Calle": "Bolívar", "Representante": "Ana", "_fila": 4}]


# ----------------------------------------------------------------------------- actualización y empaquetado
def test_actualizacion_sin_configuracion(tmp_path, monkeypatch):
    from piezas import actualizacion
    monkeypatch.setattr(rutas, "carpeta_programa", lambda: tmp_path)
    assert actualizacion.configuracion() is None and actualizacion.hay_version_nueva() is None
    (tmp_path / "version.txt").write_text("1.2")
    assert actualizacion.version_local() == "1.2"
    assert actualizacion._numeros("1.10") > actualizacion._numeros("1.9")


def test_actualizar_al_abrir(tmp_path, monkeypatch):
    """Al abrir: sin versión nueva sigue; con versión nueva lanza el actualizador una vez por día y versión."""
    from piezas import actualizacion
    monkeypatch.setattr(rutas, "carpeta_programa", lambda: tmp_path)
    monkeypatch.setattr(actualizacion.tempfile, "gettempdir", lambda: str(tmp_path))
    monkeypatch.setattr(actualizacion.sys, "argv", ["prog.exe"])
    lanzados = []
    monkeypatch.setattr(actualizacion, "lanzar", lambda salir=True, automatico=False: lanzados.append(automatico) or True)
    monkeypatch.setattr(actualizacion, "hay_version_nueva", lambda tiempo=8.0: None)
    assert actualizacion.actualizar_al_abrir() is False and lanzados == []        # sin internet / al día
    monkeypatch.setattr(actualizacion, "hay_version_nueva", lambda tiempo=8.0: "1.3")
    assert actualizacion.actualizar_al_abrir() is True and lanzados == [True]     # versión nueva: actualiza
    assert actualizacion.actualizar_al_abrir() is False and lanzados == [True]    # si falló, hoy no insiste
    monkeypatch.setattr(actualizacion, "hay_version_nueva", lambda tiempo=8.0: "1.4")
    assert actualizacion.actualizar_al_abrir() is True                            # otra versión: sí
    monkeypatch.setattr(actualizacion.sys, "argv", ["prog.exe", "--sin-actualizar"])
    monkeypatch.setattr(actualizacion, "hay_version_nueva", lambda tiempo=8.0: "1.5")
    assert actualizacion.actualizar_al_abrir() is False                           # reabierto tras un fallo


def test_actualizar_al_abrir_sin_internet(tmp_path, monkeypatch):
    """Con actualizacion.json pero sin conexión: sigue al instante, sin error."""
    import json
    from piezas import actualizacion
    monkeypatch.setattr(rutas, "carpeta_programa", lambda: tmp_path)
    monkeypatch.setattr(actualizacion.sys, "argv", ["prog.exe"])
    (tmp_path / "actualizacion.json").write_text(json.dumps({"programa": "P", "exe": "P.exe",
                                                             "version_url": "http://127.0.0.1:9/no-hay"}))
    (tmp_path / "version.txt").write_text("1.0")
    inicio = time.time()
    assert actualizacion.actualizar_al_abrir() is False
    assert time.time() - inicio < 5


def test_argumentos_sin_consola(tmp_path):
    from piezas.empaquetar import BIBLIOTECA, Paquete, argumentos
    a = argumentos(Paquete("X", tmp_path / "x.pyw", tmp_path, "1.0"), tmp_path / "d", tmp_path / "b")
    assert "--noconsole" in a and "--windowed" in a and str(BIBLIOTECA) in a
    assert "pytesseract" in a  # sin Tesseract se excluye


def test_sin_consola_navegador_visible(monkeypatch):
    """Sin consola siempre; la ventana de un navegador se muestra (antes SW_HIDE la escondía)."""
    import subprocess
    from piezas import sin_consola

    class SI:
        dwFlags = 0
        wShowWindow = None
    monkeypatch.setattr(sin_consola.os, "name", "nt")
    monkeypatch.setattr(subprocess, "STARTUPINFO", SI, raising=False)
    monkeypatch.setattr(subprocess, "STARTF_USESHOWWINDOW", 1, raising=False)
    oculto, visible = sin_consola._opciones({}), sin_consola._opciones({}, visible=True)
    assert oculto["creationflags"] & sin_consola.CREATE_NO_WINDOW and oculto["startupinfo"].wShowWindow == 0
    assert visible["creationflags"] & sin_consola.CREATE_NO_WINDOW and visible["startupinfo"].wShowWindow == 1


def test_navegador_cdp_se_abre_visible(monkeypatch, tmp_path):
    from piezas import cdp, sin_consola
    visto = {}

    def falso(args, **kw):
        visto.update(kw)
        raise RuntimeError("alto")
    monkeypatch.setattr(sin_consola, "abrir", falso)
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_EXE", str(tmp_path / "brave.exe"))
    with pytest.raises(RuntimeError):
        cdp.Navegador(tmp_path / "perfil", tmp_path / "bajadas").abrir()
    assert visto.get("visible") is True


def test_actualizar_ps1_con_bom():
    from piezas.empaquetar import BIBLIOTECA
    assert (BIBLIOTECA / "actualizador" / "actualizar.ps1").read_bytes()[:3] == b"\xef\xbb\xbf"


# ----------------------------------------------------------------------------- ventana
def test_ventana_trabajo_y_cierre(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from piezas import ventana_qt as vq
    app = QApplication.instance() or QApplication([])
    w = vq.VentanaBase("Prueba Biblioteca", "1.0")
    resultado = []

    def trabajo(t, n):
        for i in range(n):
            t.avisar(i + 1, n, "x")
        return n * 2

    t = w.en_segundo_plano(trabajo, 5, al_terminar=resultado.append)
    limite = time.time() + 10
    while not resultado and time.time() < limite:
        app.processEvents()
        time.sleep(0.01)
    assert resultado == [10] and not w.ocupado()

    def largo(t):
        while not t.parar:
            time.sleep(0.05)

    t = w.en_segundo_plano(largo)
    time.sleep(0.2)
    monkeypatch.setattr(w, "pregunta", lambda *_: True)
    w.close()
    assert not t.isRunning()


@pytest.mark.skipif(os.name != "nt", reason="actualizar.ps1 solo corre en Windows")
def test_actualizador_windows(tmp_path):
    """El actualizador cierra el programa abierto, cambia archivos, conserva datos y no deja _anterior."""
    import json
    import shutil
    import zipfile
    from piezas.empaquetar import BIBLIOTECA
    app = tmp_path / "Prog"
    app.mkdir()
    exe = app / "Prog.exe"
    shutil.copy2(Path(os.environ["SystemRoot"]) / "System32" / "ping.exe", exe)
    (app / "viejo.txt").write_text("v1")
    (app / "datos").mkdir()
    (app / "datos" / "mio.txt").write_text("no tocar")
    nuevo = tmp_path / "nuevo" / "Prog"
    nuevo.mkdir(parents=True)
    shutil.copy2(exe, nuevo / "Prog.exe")
    (nuevo / "viejo.txt").write_text("v2")
    (nuevo / "datos").mkdir()
    (nuevo / "datos" / "mio.txt").write_text("PISADO")
    with zipfile.ZipFile(tmp_path / "n.zip", "w") as z:
        for f in nuevo.rglob("*"):
            z.write(f, f.relative_to(nuevo.parent))
    (app / "actualizacion.json").write_text(json.dumps({"programa": "Prog", "exe": "Prog.exe",
                                                        "zip": (tmp_path / "n.zip").as_uri()}), encoding="utf-8")
    abierto = subprocess.Popen([str(exe), "-n", "120", "127.0.0.1"], creationflags=0x08000000)
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(BIBLIOTECA / "actualizador" / "actualizar.ps1"), "-Carpeta", str(app),
                        "-Silencioso", "-NoAbrir"], capture_output=True, timeout=300, creationflags=0x08000000)
    salida = r.stdout.decode("mbcs", "replace") + r.stderr.decode("mbcs", "replace")
    assert r.returncode == 0, salida
    assert abierto.poll() is not None
    assert (app / "viejo.txt").read_text() == "v2"
    assert (app / "datos" / "mio.txt").read_text() == "no tocar"
    assert not (app / "_anterior").exists()


@pytest.mark.skipif(os.name != "nt", reason="actualizar.ps1 solo corre en Windows")
def test_actualizador_falla_y_deja_todo_igual(tmp_path):
    """Modo automático (al abrir el programa): si el zip no se puede bajar, no muestra carteles y no toca nada."""
    import json
    from piezas.empaquetar import BIBLIOTECA
    app = tmp_path / "Prog"
    app.mkdir()
    (app / "Prog.exe").write_text("v1")
    (app / "actualizacion.json").write_text(json.dumps({"programa": "Prog", "exe": "Prog.exe",
                                                        "zip": (tmp_path / "no-existe.zip").as_uri()}), encoding="utf-8")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(BIBLIOTECA / "actualizador" / "actualizar.ps1"), "-Carpeta", str(app),
                        "-SinPreguntar", "-Automatico", "-NoAbrir"], capture_output=True, timeout=300,
                       creationflags=0x08000000)
    assert r.returncode == 1
    assert (app / "Prog.exe").read_text() == "v1" and not (app / "_anterior").exists()


def test_actualizacion_lleva_llave_de_lectura(tmp_path, monkeypatch):
    import json
    from piezas.empaquetar import Paquete, agregar_actualizador
    monkeypatch.setenv("DESCARGAS_LECTURA", "llave-de-prueba")
    p = Paquete("Prog", tmp_path / "p.pyw", tmp_path, "1.0", titulo="Prog",
                actualizacion={"repo": "dueno/descargas", "etiqueta": "prog"})
    agregar_actualizador(tmp_path, p)
    cfg = json.loads((tmp_path / "actualizacion.json").read_text(encoding="utf-8"))
    assert cfg == {"programa": "Prog", "exe": "Prog.exe", "archivo": "Prog.zip", "conservar": [],
                   "repo": "dueno/descargas", "etiqueta": "prog", "token": "llave-de-prueba"}
    assert (tmp_path / "actualizar.bat").exists() and (tmp_path / "actualizar.ps1").exists()


# ------------------------------------------------------------------ office.recalcular_excel
def test_recalcular_excel_sin_office_deja_el_archivo_igual(tmp_path, monkeypatch):
    import openpyxl
    from piezas import office
    monkeypatch.setattr(office, "libreoffice", lambda: None)

    class SinExcel:
        def __enter__(self):
            raise office.SinOffice("sin Excel")

        def __exit__(self, *a):
            return False
    monkeypatch.setattr(office, "abrir_excel", lambda: SinExcel())
    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["A2"] = 2, "=A1*3"
    ruta = tmp_path / "l.xlsx"
    wb.save(ruta)
    antes = ruta.read_bytes()
    assert office.recalcular_excel(ruta) is False
    assert ruta.read_bytes() == antes


def test_recalcular_excel_con_libreoffice(tmp_path):
    import openpyxl
    from piezas import office
    if not office.libreoffice() or os.name == "nt":
        pytest.skip("sin LibreOffice")
    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["A2"] = 2, "=A1*3"
    ruta = tmp_path / "l.xlsx"
    wb.save(ruta)
    assert office.recalcular_excel(ruta) is True
    assert openpyxl.load_workbook(ruta, data_only=True).active["A2"].value == 6


def test_xls_a_xlsx_sin_office_devuelve_none(tmp_path, monkeypatch):
    from piezas import office
    monkeypatch.setattr(office, "libreoffice", lambda: None)

    class SinExcel:
        def __enter__(self):
            raise office.SinOffice("sin Excel")

        def __exit__(self, *a):
            return False
    monkeypatch.setattr(office, "abrir_excel", lambda: SinExcel())
    viejo = tmp_path / "viejo.xls"
    viejo.write_bytes(b"\xd0\xcf\x11\xe0" + b"0" * 60)
    assert office.xls_a_xlsx(viejo) is None


def test_tema_qt_claro_y_oscuro():
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from piezas import tema_qt
    assert set(tema_qt.COLORES["claro"]) == set(tema_qt.COLORES["oscuro"])     # mismas claves en los dos
    assert tema_qt.inicial("oscuro") == "oscuro" and tema_qt.inicial("Claro") == "claro"
    assert tema_qt.inicial("raro") in tema_qt.TEMAS and tema_qt.inicial(None) in tema_qt.TEMAS
    assert tema_qt.otro("claro") == "oscuro" and tema_qt.otro("oscuro") == "claro"
    assert tema_qt.aplicar(app, "oscuro") == "oscuro"
    assert app.palette().window().color().lightness() < 80
    assert tema_qt.aplicar(app, "claro") == "claro"
    assert app.palette().window().color().lightness() > 200


# ----------------------------------------------------------------------------- navegador (CDP) y credenciales
def test_cdp_sin_navegador_avisa_claro(monkeypatch, tmp_path):
    from piezas import cdp
    datos = bytes(range(37))
    mascara = b"\x01\x02\x03\x04"
    assert cdp._xor_rapido(cdp._xor_rapido(datos, mascara), mascara) == datos
    assert 0 < cdp.puerto_libre() < 65536
    monkeypatch.delenv("EXPLORADOR_NAVEGADOR_EXE", raising=False)
    monkeypatch.setattr(cdp, "buscar_navegador", lambda nombre: "")
    with pytest.raises(cdp.CDPError, match="Brave, Chrome ni Edge"):
        cdp.Navegador(tmp_path / "perfil", tmp_path / "bajadas")


def test_credenciales_cifradas_solo_en_esta_pc():
    from piezas import credenciales
    assert not credenciales.tiene("sitio.prueba")
    guardada = credenciales.guardar("sitio.prueba", "usuario.ficticio", "clave-ficticia-123")
    texto = (rutas.carpeta_datos() / "credenciales.json").read_text(encoding="utf-8")
    assert "clave-ficticia-123" not in texto            # nunca sin cifrar
    if credenciales.disponible():
        assert guardada and credenciales.tiene("sitio.prueba")
        assert credenciales.leer("sitio.prueba") == ("usuario.ficticio", "clave-ficticia-123")
    else:
        assert not guardada and not credenciales.tiene("sitio.prueba")
        assert credenciales.leer("sitio.prueba")[0] == "usuario.ficticio"
    credenciales.olvidar("sitio.prueba")
    assert not credenciales.tiene("sitio.prueba")


def test_cdp_pestanas_sin_abrir_y_filtra_paginas(monkeypatch, tmp_path):
    from piezas import cdp
    monkeypatch.setattr(cdp, "buscar_navegador", lambda n: "x.exe")
    nav = cdp.Navegador(tmp_path / "perfil", tmp_path / "bajadas")
    assert nav.pestanas() == []          # sin abrir no falla
    nav.cerrar_pestana("abc")             # tampoco
    nav.puerto = 1234
    monkeypatch.setattr(cdp, "http_json", lambda url: [{"id": "1", "type": "page", "url": "https://a"},
                                                       {"id": "2", "type": "service_worker", "url": "https://b"}])
    assert [p["id"] for p in nav.pestanas()] == ["1"]


def test_borrar_filas_no_rompe_formulas_ni_combinadas(tmp_path):
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName
    from piezas import excel_filas
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRUEBA NORTE"
    ws.merge_cells("A1:E1")
    ws["A1"] = "TITULO"
    for r, v in zip(range(2, 7), (10, 20, 30, 40, 50)):
        ws.cell(r, 1, f"obra {r}")
        ws.cell(r, 2, v)
        ws.cell(r, 3, f"=B{r}*2")
        ws.row_dimensions[r].height = 10 + r
    ws["B7"] = "=SUM(B2:B6)"
    ws["B8"] = "=$B$3+B5"
    ws.merge_cells("D5:E6")
    otra = wb.create_sheet("RESUMEN")
    otra["A1"] = "='PRUEBA NORTE'!B7+SUM('PRUEBA NORTE'!B2:B6)"
    otra["A2"] = "=B7"                                     # B7 de RESUMEN: no se toca
    wb.defined_names["TOTALES"] = DefinedName("TOTALES", attr_text="'PRUEBA NORTE'!$B$2:$B$6")

    assert excel_filas.borrar_filas(wb, ws, [3, 4]) == 2
    assert [ws.cell(r, 1).value for r in range(2, 5)] == ["obra 2", "obra 5", "obra 6"]
    assert ws["C3"].value == "=B3*2"                       # la fórmula de la fila 5 subió a la 3
    assert ws["B5"].value == "=SUM(B2:B4)"                 # el total se achicó
    assert ws["B6"].value == "=#REF!+B3"                   # B3 se quitó (como Excel)
    assert otra["A1"].value == "='PRUEBA NORTE'!B5+SUM('PRUEBA NORTE'!B2:B4)"
    assert otra["A2"].value == "=B7"
    assert wb.defined_names["TOTALES"].attr_text == "'PRUEBA NORTE'!$B$2:$B$4"
    assert sorted(str(r) for r in ws.merged_cells.ranges) == ["A1:E1", "D3:E4"]
    assert ws.row_dimensions[3].height == 15 and ws.row_dimensions[4].height == 16
    wb.save(tmp_path / "x.xlsx")
    openpyxl.load_workbook(tmp_path / "x.xlsx")


def test_ocr_dice_por_que_falla(monkeypatch):
    """Si Tesseract termina con error (p. ej. sin el idioma spa) queda anotado el porqué."""
    import subprocess
    from piezas import ocr
    monkeypatch.setattr(ocr, "localizar_tesseract", lambda: "tesseract.exe")
    monkeypatch.setattr(ocr, "ejecutar", lambda cmd, **k: subprocess.CompletedProcess(
        cmd, 1, b"", b"Error opening data file\nFailed loading language 'spa'"))
    assert ocr.ocr_imagen(b"png") == ""
    assert "Failed loading language 'spa'" in ocr.ULTIMO_ERROR


def test_firefox_habla_webdriver_bidi(monkeypatch, tmp_path):
    """Firefox (Quipux solo funciona en Firefox): se abre visible con perfil propio y se maneja por WebDriver BiDi."""
    import json as _j
    from piezas import cdp, firefox, sin_consola
    abiertos = []

    class Proc:
        def poll(self):
            return 0

    monkeypatch.setattr(sin_consola, "abrir", lambda args, visible=False: abiertos.append((args, visible)) or Proc())

    class WSFalso:
        def __init__(self, url, tiempo=10):
            self.url, self.salida, self.pendientes = url, [], []

        def enviar(self, texto, opcode=1):
            d = _j.loads(texto)
            self.salida.append(d)
            m = d["method"]
            res = {}
            if m == "browsingContext.getTree":
                res = {"contexts": [{"context": "c1", "url": "https://sitio.ejemplo/index_frames.php", "children": []}]}
            elif m == "script.evaluate":
                assert d["params"]["awaitPromise"] and d["params"]["target"] == {"context": "c1"}
                res = {"type": "success", "result": {"type": "string", "value": _j.dumps({"ok": True, "n": 3})}}
            self.pendientes += [_j.dumps({"type": "event", "method": "log.entryAdded", "params": {}}),
                                _j.dumps({"type": "success", "id": d["id"], "result": res})]

        def recibir(self, espera):
            return self.pendientes.pop(0) if self.pendientes else None

        def cerrar(self):
            pass

    monkeypatch.setattr(firefox, "WS", WSFalso)
    monkeypatch.setattr(firefox, "puerto_libre", lambda: 4444)
    ff = firefox.Firefox(tmp_path / "perfil", tmp_path / "bajadas", exe="firefox.exe").abrir("https://sitio.ejemplo/")
    args, visible = abiertos[0]
    assert visible and "--remote-debugging-port=4444" in args and "--no-remote" in args
    assert args[-1] == "https://sitio.ejemplo/" and ff.ws.url == "ws://127.0.0.1:4444/session"
    assert "browser.shell.checkDefaultBrowser" in (tmp_path / "perfil" / "user.js").read_text(encoding="utf-8")
    assert ff.contextos() == [{"context": "c1", "url": "https://sitio.ejemplo/index_frames.php"}]
    tab = firefox.PestanaFirefox(ff, "c1")
    assert tab.evaluar("fetch('x').then(r => r.status)", promesa=True) == {"ok": True, "n": 3}
    assert ff.eventos                                         # los eventos no se confunden con las respuestas
    ff.cerrar()
    assert ff.ws is None
    monkeypatch.setenv("FIREFOX_EXE", "")
    monkeypatch.setenv("ProgramFiles", str(tmp_path / "nada"))
    monkeypatch.setenv("ProgramFiles(x86)", str(tmp_path / "nada"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "nada"))
    try:
        firefox.Firefox(tmp_path / "p", tmp_path / "b")
        raise AssertionError("debía avisar que no hay Firefox")
    except cdp.CDPError as e:
        assert "Firefox" in str(e)
