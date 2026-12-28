"""Buscar en el SERCOP los procesos de UN convenio (salida/sercop_convenio.py). Datos FICTICIOS:
el portal se reemplaza por respuestas inventadas, no se consulta internet."""
from __future__ import annotations

import datetime as dt
import io
import json
import urllib.parse

import docx
import openpyxl
import pytest

import salida.sercop_convenio as S

HOY = dt.date(2026, 12, 18)

MAESTRO = {
    "convenio": "33-PSM-2020", "modalidad": "A", "beneficiario": "GAD Parroquial Rural de Ambuquí",
    "objeto": "Transferir los recursos del Presupuesto Participativo 2020 para la ejecución de obras",
    "suscripcion": dt.date(2020, 8, 24),
    "procesos": [{"codigo": "MCO-GADAMB-2021-004", "fecha": dt.date(2021, 3, 2),
                  "objeto": "CONSTRUCCIÓN DE ADOQUINADO DE LA CALLE PRINCIPAL DE LA COMUNIDAD CHOTA"}],
    "linea": [{"fecha": dt.date(2021, 11, 5), "evento": "Acta de recepción definitiva"}],
    "observaciones": [],
}


def _word(ruta, parrafos):
    d = docx.Document()
    for p in parrafos:
        d.add_paragraph(p)
    d.save(str(ruta))
    return ruta


@pytest.fixture
def archivos(tmp_path, monkeypatch):
    excel = tmp_path / "33-PSM-2020_REGISTRO-MAESTRO.xlsx"
    excel.write_bytes(b"")
    monkeypatch.setattr(S, "_leerExcel", lambda ruta: dict(MAESTRO))
    word = _word(tmp_path / "33-PSM-2020_INFORME-TECNICO.docx", [
        "INFORME TÉCNICO ECONÓMICO DEL CONVENIO 33-PSM-2020",
        "El GAD Parroquial ejecutó la CONSTRUCCIÓN DE CUBIERTA METÁLICA PARA LA CANCHA DE USO MÚLTIPLE "
        "DEL BARRIO EL JUNCAL, según el proceso CDC-GADAMB-001-2021.",
    ])
    return excel, word


def test_datos_del_convenio(archivos):
    excel, word = archivos
    d = S.datosDelConvenio(excel, word, hoy=HOY)
    assert d.convenio == "33-PSM-2020"
    assert d.parroquia == "AMBUQUI"
    assert d.desde == 2020 and d.hasta == 2022      # año del convenio, hasta un año después de lo último
    assert d.codigos == ["MCO-GADAMB-2021-004", "CDC-GADAMB-001-2021"]
    # la obra del Word sin código también da palabras
    assert any("CUBIERTA" in o.upper() for o in d.obras)
    assert "CUBIERTA" in d.palabras and "ADOQUINADO" in d.palabras
    assert "AMBUQUI" not in d.palabras and "PARROQUIAL" not in d.palabras
    assert d.palabras[0] == "PRESUPUESTO PARTICIPATIVO"
    assert not d.avisos


def test_solo_word(tmp_path):
    word = _word(tmp_path / "i.docx", ["Convenio Nro. 12-PSM-2021 con el GAD Parroquial Rural de Angochagua",
                                       "MEJORAMIENTO DE LA CASA COMUNAL DE ZULETA"])
    d = S.datosDelConvenio(None, word, hoy=HOY)
    assert d.convenio == "12-PSM-2021" and d.parroquia == "ANGOCHAGUA" and d.desde == 2021
    assert "COMUNAL" in d.palabras


def test_consultas_pocas_y_dirigidas(archivos):
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    qs = S.consultas(d)
    compradores = {q["params"].get("buyer") for q in qs}
    assert compradores <= {None, "AMBUQUI", "AMBUQUÍ", "IBARRA"}
    assert {q["params"]["year"] for q in qs} == {2020, 2021, 2022}
    # el código se busca solo, en su año y sin comprador
    assert {"year": 2021, "search": "MCO-GADAMB-2021-004", "page": 1} in [q["params"] for q in qs]
    assert len(qs) < 120


class _Respuesta(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def _portal(registro):
    """Portal inventado: contesta según lo que se busca."""
    def abrir(req, timeout=20):
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(req.full_url).query))
        registro.append(q)
        datos = []
        if q.get("search") == "MCO-GADAMB-2021-004":
            datos = [{"ocid": "ocds-x-MCO-GADAMB-2021-004-1", "title": "MCO-GADAMB-2021-004",
                      "description": "CONSTRUCCION DE ADOQUINADO CALLE PRINCIPAL CHOTA", "date": "2021-03-02",
                      "amount": 150000, "buyerName": "GOBIERNO AUTONOMO DESCENTRALIZADO PARROQUIAL RURAL DE AMBUQUI",
                      "single_provider": "CONSTRUCTORA X"}]
        elif q.get("buyer") == "AMBUQUI" and q.get("search") == "CUBIERTA" and q.get("year") == "2021":
            datos = [{"ocid": "ocds-x-CDC-GADAMB-002-2021-9", "title": "CDC-GADAMB-002-2021",
                      "description": "CONSTRUCCION DE CUBIERTA METALICA CANCHA USO MULTIPLE EL JUNCAL",
                      "date": "2021-06-10", "amount": 60000,
                      "buyerName": "GOBIERNO AUTONOMO DESCENTRALIZADO PARROQUIAL RURAL DE AMBUQUI"},
                     {"ocid": "ocds-x-SIE-GADAMB-2021-1", "title": "SIE-GADAMB-2021-001",
                      "description": "ADQUISICION DE UTILES DE OFICINA", "date": "2021-01-10", "amount": 900,
                      "buyerName": "GOBIERNO AUTONOMO DESCENTRALIZADO PARROQUIAL RURAL DE AMBUQUI"}]
        elif q.get("search") == "ADOQUINADO" and q.get("buyer") == "AMBUQUI":
            datos = [{"ocid": "ocds-y-1", "title": "MCO-GADPX-2021-003",
                      "description": "ADOQUINADO DE LA CALLE CHOTA", "date": "2021-02-01",
                      "buyerName": "GAD MUNICIPAL DE OTRO CANTON"}]
        return _Respuesta(json.dumps({"data": datos, "pages": 1}).encode())
    return abrir


def test_buscar_y_guardar(archivos, tmp_path):
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    pedidos: list[dict] = []
    S.ESPERA = 0
    r = S.buscarProcesos(d, tmp_path / "cache", abrir=_portal(pedidos), hoy=HOY)
    niveles = {p["codigo"]: p["nivel"] for p in r["procesos"]}
    assert niveles["MCO-GADAMB-2021-004"] == S.DEL_CONVENIO
    assert niveles["CDC-GADAMB-002-2021"] in (S.MUY_PROBABLE, S.POSIBLE)   # no está en su Excel pero se parece
    assert niveles.get("SIE-GADAMB-2021-001") == S.POCO                  # mismo GAD, otra cosa
    assert "MCO-GADPX-2021-003" not in niveles                           # otro comprador
    assert r["procesos"][0]["codigo"] == "MCO-GADAMB-2021-004"
    assert r["no_hallados"] == ["CDC-GADAMB-001-2021"]
    hecho = len(pedidos)
    assert hecho == r["a_internet"]

    ruta = S.guardarExcel(d, r, tmp_path)
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames == ["PROCESOS SERCOP", "NO ENCONTRADOS", "CÓMO SE BUSCÓ"]
    ws = wb["PROCESOS SERCOP"]
    assert ws["A5"].value == S.DEL_CONVENIO and ws["B5"].value == "MCO-GADAMB-2021-004"
    assert wb["NO ENCONTRADOS"]["A3"].value == "CDC-GADAMB-001-2021"

    # segunda vez: todo sale de lo guardado, no se pide nada a internet
    r2 = S.buscarProcesos(d, tmp_path / "cache", abrir=_portal(pedidos), hoy=HOY)
    assert len(pedidos) == hecho and r2["a_internet"] == 0
    assert len(r2["procesos"]) == len(r["procesos"])


def test_detener(archivos, tmp_path):
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    S.ESPERA = 0
    pedidos: list[dict] = []
    r = S.buscarProcesos(d, tmp_path / "c", abrir=_portal(pedidos), detener=lambda: len(pedidos) >= 3, hoy=HOY)
    assert r["detenido"] and len(pedidos) == 3


def test_parroquia_con_nombre_repetido():
    d = S.DatosConvenio(convenio="5-PSM-2021", parroquia="SALINAS", desde=2021, hasta=2021,
                        codigos=["MCO-GADPRS-2021-001"], obras=["CONSTRUCCION DE ACERAS Y BORDILLOS TAPIAPAMBA"],
                        palabras=["ACERAS"])
    sal_ibarra = "GAD PARROQUIAL RURAL DE SALINAS"
    sal_otro = "GAD PARROQUIAL SALINAS DE GUARANDA"
    respuestas = {"MCO-GADPRS-2021-001": [{"ocid": "a", "title": "MCO-GADPRS-2021-001", "buyerName": sal_ibarra}],
                  "ACERAS": [{"ocid": "b", "title": "COTO-GADPRS-2021-002", "description": "ACERAS Y BORDILLOS TAPIAPAMBA",
                              "buyerName": sal_ibarra},
                             {"ocid": "c", "title": "MCO-GADPSG-2021-005", "description": "ACERAS Y BORDILLOS CENTRO",
                              "buyerName": sal_otro}]}

    def abrir(req, timeout=20):
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(req.full_url).query))
        return _Respuesta(json.dumps({"data": respuestas.get(q.get("search"), [])}).encode())
    import tempfile
    S.ESPERA = 0
    with tempfile.TemporaryDirectory() as t:
        r = S.buscarProcesos(d, t, abrir=abrir, hoy=HOY)
    cods = [p["codigo"] for p in r["procesos"]]
    assert "COTO-GADPRS-2021-002" in cods          # mismo comprador que el código del convenio
    assert "MCO-GADPSG-2021-005" not in cods       # la otra Salinas queda fuera


def test_con_el_excel_que_arma_el_programa(tmp_path):
    """El Excel REGISTRO MAESTRO real del programa (no uno inventado) se lee igual."""
    from pruebas.test_maestro_cierre import CONVENIO, OBRA
    from pruebas.test_paquete_cierre import _pdf
    from salida.maestro_cierre import crearMaestro
    from salida.paquete_cierre import armarPaquete
    c = tmp_path / "33-PSM-2020"
    _pdf(c / "carpeta.pdf", CONVENIO + [OBRA])
    excel = crearMaestro(armarPaquete([c], {}), tmp_path / "33-PSM-2020_REGISTRO-MAESTRO.xlsx")
    d = S.datosDelConvenio(excel, None, hoy=HOY)
    assert d.convenio == "33-PSM-2020" and d.parroquia == "AMBUQUI" and d.desde == 2020
    assert "MCO-GADAMB-2021-004" in d.codigos


def test_pantalla(archivos, tmp_path, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import gui.sercop as gs
    monkeypatch.setattr(gs, "guardar_json", lambda *a, **k: None)
    monkeypatch.setattr(gs, "leer_json", lambda *a, **k: {})
    excel, word = archivos
    p = gs.PantallaSercop()
    p.r_docs.setChecked(True)            # desde 2026-12-28 lo primero es «Solo el convenio (PDF)»
    p.e_excel.setText(str(excel))
    p.e_word.setText(str(word))
    p._leerDatos()
    assert p.s_desde.value() == 2020 and p.e_parroquia.text() == "Ambuquí"
    lineas = p.t_palabras.toPlainText().splitlines()
    assert lineas[0] == "MCO-GADAMB-2021-004" and "CUBIERTA" in lineas
    # lo que usted cambia no se pisa al volver a mirar los mismos documentos
    p.t_palabras.setPlainText("MCO-GADAMB-2021-004\nCubierta")
    p._leerDatos()
    d = p._datosEditados()
    assert d.codigos == ["MCO-GADAMB-2021-004"] and d.palabras == ["CUBIERTA"] and d.parroquia == "AMBUQUI"

    # la búsqueda corre aparte y deja el Excel
    S.ESPERA = 0
    pedidos: list[dict] = []
    real = S.buscarProcesos
    monkeypatch.setattr(gs.S, "buscarProcesos", lambda d, c, **k: real(d, tmp_path / "cache",
                                                                       abrir=_portal(pedidos), **k))
    p._buscar()
    p.hilo.wait(20000)
    for _ in range(50):
        app.processEvents()
        if p.ultimo:
            break
    assert p.ultimo and p.ultimo["excel"].is_file()
    assert p.tabla.rowCount() >= 1 and p.tabla.item(0, 1).text() == "MCO-GADAMB-2021-004"
    assert p.b_excel.isEnabled() and not p.ocupado()
    p.close()
    p.deleteLater()
    app.processEvents()


# ---------------------------------------------------------------- 2026-12-18: «0 procesos» sin conexión
def test_anio_de_la_carpeta_si_el_excel_dice_otro(tmp_path, monkeypatch):
    """Carpeta 78-PSM-2020_LA_CAROLINA con un Excel que dice 78-PSM-2022: se busca desde 2020."""
    carpeta = tmp_path / "78-PSM-2020_LA_CAROLINA" / "PRODUCTOS"
    carpeta.mkdir(parents=True)
    excel = carpeta / "REGISTRO-MAESTRO.xlsx"
    excel.write_bytes(b"")
    m = dict(MAESTRO, convenio="78-PSM-2022", beneficiario="GAD Parroquial Rural La Carolina",
             suscripcion=None, procesos=[], linea=[])
    monkeypatch.setattr(S, "_leerExcel", lambda ruta: dict(m))
    word = _word(carpeta / "INFORME.docx", ["Convenio 78-PSM-2020", "Ver también el convenio 12-PSM-2016."])
    d = S.datosDelConvenio(excel, word, hoy=HOY)
    assert d.desde == 2020                         # no 2016: el Word cita otro convenio
    assert any("78-PSM-2020" in a for a in d.avisos)


def test_palabras_de_relleno_fuera():
    assert not ({"ASAMBLEA", "CAMBIO"} & S.fichas("CAMBIO DE OBRA APROBADO EN ASAMBLEA"))


def test_si_python_no_llega_usa_otro_camino(archivos, tmp_path):
    """En la PC de David Python no llegaba al portal: se prueba con curl/PowerShell de Windows."""
    import urllib.error
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    S.ESPERA = 0
    portal = _portal([])
    usados = []

    def falla(req, timeout=20):
        raise urllib.error.URLError(OSError("CERTIFICATE_VERIFY_FAILED"))

    def otro(url, timeout=25):
        usados.append(url)
        with portal(urllib.request.Request(url)) as r:
            return 200, r.read()
    import urllib.request
    r = S.buscarProcesos(d, tmp_path / "c", abrir=falla, hoy=HOY, externos=[("curl de prueba", otro)])
    assert not r["sin_conexion"] and r["camino"] == "curl de prueba" and r["errores"] == 0
    assert any(p["codigo"] == "MCO-GADAMB-2021-004" for p in r["procesos"])
    assert any("Certificado" in t for t in r["detalle_errores"])


def test_sin_conexion_no_dice_cero_procesos(archivos, tmp_path):
    import urllib.error
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    S.ESPERA = 0
    pedidos = []

    def falla(req, timeout=20):
        pedidos.append(req.full_url)
        raise urllib.error.URLError(TimeoutError("timed out"))

    def http500(url, timeout=25):
        return 500, b""
    r = S.buscarProcesos(d, tmp_path / "c", abrir=falla, hoy=HOY, externos=[("PowerShell de prueba", http500)])
    assert r["sin_conexion"] and not r["procesos"]
    assert len(pedidos) <= 4                        # no se queda 10 minutos insistiendo
    assert any("timed out" in t for t in r["detalle_errores"])
    assert any("HTTP 500" in t for t in r["detalle_errores"])
    ruta = S.guardarExcel(d, r, tmp_path)
    hoja = openpyxl.load_workbook(ruta)["CÓMO SE BUSCÓ"]
    valores = [str(c.value) for fila in hoja.iter_rows() for c in fila]
    assert "no se pudo conectar" in valores and "No, no hubo conexión con el portal" in valores


def test_respuesta_que_no_es_json(tmp_path):
    S.ESPERA = 0
    cli = S.Cliente(tmp_path, abrir=lambda req, timeout=20: _Respuesta(b"<html>mantenimiento</html>"), externos=[])
    r = cli.pedir({"year": 2021, "search": "X", "page": 1}, renovar=False)
    assert r == {"_error": "sin respuesta"} and cli.llegaron
    assert any("mantenimiento" in t for t in cli.detalles)


@pytest.mark.skipif(__import__("os").name != "nt", reason="curl y PowerShell de Windows")
def test_caminos_de_windows_de_verdad():
    """En la PC de prueba (Windows): curl.exe y PowerShell traen una página real con su código HTTP."""
    for fn in (S._curl, S._powershell):
        codigo, cuerpo = fn("https://api.github.com/zen")
        assert codigo == 200 and cuerpo.strip(), fn.__name__
        codigo, _ = fn("https://api.github.com/esto-no-existe-404")
        assert codigo == 404, fn.__name__
    # el portal del SERCOP desde la PC de prueba (fuera de Ecuador puede no contestar): solo se informa
    url = S.BASE + "search_ocds?year=2021&search=ADOQUINADO&buyer=IBARRA&page=1"
    for nombre, fn in (("Python", S.Cliente(__import__("tempfile").mkdtemp(), externos=[])._urllib),
                       ("curl", S._curl), ("PowerShell", S._powershell)):
        try:
            codigo, cuerpo = fn(url)
            __import__("warnings").warn(f"SERCOP por {nombre}: HTTP {codigo}, {len(cuerpo)} bytes, {cuerpo[:80]!r}")
        except Exception as e:  # noqa: BLE001
            __import__("warnings").warn(f"SERCOP por {nombre}: {S._texto_error(e)}")


# ---------------------------------------------------------------- 2026-12-18: estado y relación
FICHA = {"records": [{"ocid": "ocds-5wno2w-MCO-GADAMB-2021-004-1", "compiledRelease": {
    "tender": {"status": "complete", "title": "MCO-GADAMB-2021-004"},
    "awards": [{"status": "active", "date": "2021-04-10T10:00:00-05:00", "value": {"amount": 48500.5},
                "suppliers": [{"name": "CONSTRUCTORA EJEMPLO S.A."}]}],
    "contracts": [{"status": "terminated", "dateSigned": "2021-04-20T09:00:00-05:00",
                   "value": {"amount": 48500.5}, "period": {"endDate": "2021-08-20T00:00:00-05:00"}}]}}]}


def test_estado_de_la_ficha():
    e = S.estado_de(S._release(FICHA))
    assert e["etapa"].startswith("Terminado")
    assert "CONSTRUCTORA EJEMPLO" in e["adjudicado"] and "$48,500.50" in e["adjudicado"]
    assert "20/04/2021" in e["contrato"] and "20/08/2021" in e["contrato"]
    assert e["acta"].startswith("Probablemente sí") and "portal" in e["acta"]
    activo = {"tender": {"status": "complete"}, "awards": [{"status": "active"}], "contracts": [{"status": "active"}]}
    assert S.estado_de(activo)["acta"].startswith("Todavía no")
    assert S.estado_de({"tender": {"status": "active"}})["etapa"].startswith("En curso")
    assert S.estado_de({"tender": {"status": "unsuccessful"}})["etapa"] == "Desierto"
    assert S.estado_de(None, "complete")["etapa"].startswith("Cerrado")


def test_objeto_y_relacion(archivos, tmp_path):
    """La lista muestra el nombre de la obra (no el código repetido), su estado y por qué se relaciona."""
    d = S.datosDelConvenio(*archivos, hoy=HOY)
    S.ESPERA = 0
    portal = _portal([])
    fichas = []

    def abrir(req, timeout=20):
        if "/record?" in req.full_url:
            fichas.append(req.full_url)
            if "MCO-GADAMB-2021-004" in req.full_url:
                return _Respuesta(json.dumps(FICHA).encode())
            return _Respuesta(json.dumps({"records": []}).encode())
        return portal(req, timeout)
    r = S.buscarProcesos(d, tmp_path / "c", abrir=abrir, hoy=HOY)
    p = {x["codigo"]: x for x in r["procesos"]}
    assert fichas
    del_conv = p["MCO-GADAMB-2021-004"]
    assert del_conv["etapa"].startswith("Terminado") and "Mismo código" in del_conv["relacion"]
    assert del_conv["objeto"].startswith("CONSTRUCCION DE ADOQUINADO")      # no el código del título
    parecido = p["CDC-GADAMB-002-2021"]
    assert "En sus documentos" in parecido["relacion"] and "En el SERCOP" in parecido["relacion"]
    assert "Coinciden:" in parecido["relacion"]
    ruta = S.guardarExcel(d, r, tmp_path)
    ws = openpyxl.load_workbook(ruta)["PROCESOS SERCOP"]
    cab = [c.value for c in ws[4]]
    assert "Por qué se relaciona con el convenio" in cab and "¿Acta de entrega-recepción?" in cab
    fila = [c.value for c in ws[5]]
    assert fila[cab.index("Etapa en el SERCOP")].startswith("Terminado")
