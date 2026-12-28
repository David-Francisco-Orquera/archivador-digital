"""Buscar en el SERCOP a partir SOLO del convenio (salida/sercop_desde_convenio.py, pedido de David
2026-12-28). Datos FICTICIOS: el portal se reemplaza por respuestas inventadas."""
from __future__ import annotations

import datetime as dt
import io
import json
import urllib.parse

import openpyxl
import pytest

import salida.sercop_convenio as S
import salida.sercop_desde_convenio as C

HOY = dt.date(2026, 12, 28)
OFICIO = ("OFICIO Nro. 012-GADPRLC-2022\nIbarra, 10 de enero de 2022\nSolicito la firma del convenio 89-PSM-2022 con el "
          "GAD Parroquial Rural de La Carolina.\nAtentamente")
CONVENIO = [
    "CONVENIO DE TRANSFERENCIA DE RECURSOS ECONÓMICOS\nCONVENIO Nro. 89-PSM-2022\n"
    "ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA Y EL GOBIERNO AUTÓNOMO "
    "DESCENTRALIZADO PARROQUIAL RURAL DE LA CAROLINA\n"
    "En la ciudad de Ibarra, a los quince (15) días del mes de julio del dos mil veinte y dos, comparecen las partes.\n"
    "CLÁUSULA PRIMERA.- ANTECEDENTES: Con oficio de 24 de enero de 2020 la asamblea priorizó: MEJORAMIENTO DEL "
    "ESTADIO DE LA COMUNIDAD GUALLUPE por un monto de USD 40.000,00; TERMINACIÓN DE LA CASA COMUNAL DE SAN PEDRO.\n"
    "Las parroquias rurales Ambuquí, Angochagua, La Carolina, Lita y Salinas recibieron el oficio.",
    "CLÁUSULA SEGUNDA.- BASE LEGAL: Art. 264.- Planificar la construcción del desarrollo justo, equilibrado y "
    "equitativo de los ciudadanos.\n"
    "CLÁUSULA TERCERA.- OBJETO DEL CONVENIO: Transferir los recursos del Presupuesto Participativo para las obras.\n"
    "CLÁUSULA CUARTA.- VALOR DEL CONVENIO: El monto es de USD 95.000,00 incluido IVA.\n"
    "CLÁUSULA QUINTA.- PLAZO: tendrá vigencia de ocho meses desde la transferencia económica.\n"
    "Para constancia firman las partes.",
]
GAD = "GOBIERNO AUTONOMO DESCENTRALIZADO PARROQUIAL RURAL LA CAROLINA"
OTRO = "GAD PARROQUIAL LA CAROLINA DE OTRA PROVINCIA"


def _datos(tmp_path=None, hojas=None):
    base = tmp_path or __import__("pathlib").Path("/x")
    return C.datosDe(hojas or CONVENIO, base / "89-PSM-2022_LA_CAROLINA" / "01_HABILITANTES" / "CONVENIO.pdf", hoy=HOY)


# ---------------------------------------------------------------- lo que se saca del convenio
def test_datos_solo_del_convenio():
    d = _datos()
    assert d.convenio == "89-PSM-2022" and d.parroquia == "LA CAROLINA" and d.modalidad == "A"
    assert d.suscripcion == dt.date(2022, 7, 15)          # no la del oficio citado en los antecedentes
    assert d.monto == 95000 and d.plazo == "8 meses" and d.fin_plazo == dt.date(2023, 3, 15)
    assert d.desde == 2022 and d.hasta == 2025
    assert [o for o in d.obras if "ESTADIO" in o] == ["MEJORAMIENTO DEL ESTADIO DE LA COMUNIDAD GUALLUPE"]
    assert any("CASA COMUNAL" in o for o in d.obras) and not any("desarrollo justo" in o for o in d.obras)
    assert "ESTADIO" in d.palabras and "CAROLINA" not in d.palabras
    assert d.objeto.startswith("Transferir los recursos")
    assert d.fuentes["Fecha de suscripción"] == "hoja 1" and d.fuentes["Monto"] == "hoja 2"
    assert not d.avisos


@pytest.mark.parametrize("texto, fecha", [
    ("En la ciudad de Ibarra, a los 05 días del mes de abril del 2023, comparecen", dt.date(2023, 4, 5)),
    ("En Ibarra, a los veinticuatro días del mes de agosto de dos mil veinte, comparecen", dt.date(2020, 8, 24)),
    ("En la ciudad de Ibarra, al 1 de septiembre del año 2021 comparecen", dt.date(2021, 9, 1)),
    ("Ibarra, 24 de agosto de 2020", dt.date(2020, 8, 24)),
    ("En la ciudad de Ibarra, hoy 3 de mayo del dos mil veintiuno, comparecen", dt.date(2021, 5, 3)),
])
def test_formas_de_la_fecha(texto, fecha):
    assert [f for f, _ in C.fechasFirma(S.norm(texto))] == [fecha]


def test_plazos():
    f = dt.date(2020, 8, 31)
    assert C._plazoDe(S.norm("CLÁUSULA QUINTA.- PLAZO: será de seis (6) meses"), f) == ("6 meses", dt.date(2021, 2, 28))
    assert C._plazoDe(S.norm("PLAZO: ciento ochenta (180) días calendario"), f)[0] == "180 días"
    assert C._plazoDe(S.norm("PLAZO: un año"), f) == ("1 año", dt.date(2021, 8, 31))
    assert C._plazoDe(S.norm("PLAZO: hasta el 31 de diciembre de 2021"), f) == ("hasta el 31/12/2021", dt.date(2021, 12, 31))
    assert C._plazoDe(S.norm("sin nada"), f) == ("", None)


def test_sin_fecha_ni_parroquia_se_avisa():
    hojas = ["CONVENIO DE TRANSFERENCIA Nro. 12-PSM-2021 entre el GAD Municipal y los moradores del barrio. " + "texto " * 60]
    d = C.datosDe(hojas, "/x/suelto.pdf", hoy=HOY)
    assert d.suscripcion == dt.date(2021, 1, 1) and not d.parroquia
    assert any("fecha de firma" in a for a in d.avisos) and any("parroquia" in a for a in d.avisos)


def test_numero_distinto_de_la_carpeta():
    d = C.datosDe(CONVENIO, "/x/33-PSM-2020_AMBUQUI/CONVENIO.pdf", hoy=HOY)
    assert d.convenio == "89-PSM-2022" and any("33-PSM-2020" in a for a in d.avisos)


def test_convenio_con_la_prefectura():
    hojas = ["CONVENIO Nro. 179-GPI-PS-2020\nEntre el GAD Municipal de Ibarra, el GOBIERNO AUTÓNOMO DESCENTRALIZADO PROVINCIAL "
             "DE IMBABURA y el GAD Parroquial Rural de Salinas.\nIbarra, 1 de octubre de 2020.\nCLÁUSULA TERCERA.- OBJETO: "
             "ADOQUINADO DE LA CALLE SUCRE DE LA COMUNIDAD CUAMBO."]
    d = C.datosDe(hojas, "/x/c.pdf", hoy=HOY)
    assert d.modalidad == "B" and d.parroquia == "SALINAS"
    assert {q["params"].get("buyer") for q in C.consultas(d)} == {"IMBABURA"}
    assert C._esLaEntidad("GOBIERNO AUTONOMO DESCENTRALIZADO PROVINCIAL DE IMBABURA", d)
    assert not C._esLaEntidad("DIRECCION DISTRITAL 10D01-IBARRA-IMBABURA-MTOP", d)


def test_solo_lee_las_hojas_del_convenio():
    """Expediente grande: se busca dónde empieza el convenio y se deja de leer al terminar."""
    todas = [OFICIO] * 7 + CONVENIO + [OFICIO] * 200
    leidas = []

    def leer(idx):
        leidas.extend(idx)
        return [todas[i] for i in idx]
    hojas, inicio = C._hojasDelConvenio(len(todas), leer)
    assert inicio == 7 and hojas == CONVENIO and len(leidas) <= 12


def test_encuentra_el_pdf_en_la_carpeta(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    for n in ("01_HABILITANTES/03_CONVENIO_89-PSM-2022_2022-07-15.pdf", "01_HABILITANTES/INFORME_CONVENIO_89-PSM-2022.pdf",
              "01_HABILITANTES/CONVENIO MODIFICATORIO 89-PSM-2022.pdf", "09_INFORME_CIERRE/ACTA CONVENIO 89-PSM-2022.pdf"):
        (c / n).parent.mkdir(parents=True, exist_ok=True)
        (c / n).write_bytes(b"")
    assert C.buscarPdfConvenio(c).name == "03_CONVENIO_89-PSM-2022_2022-07-15.pdf"
    assert C.buscarPdfConvenio(tmp_path / "no-existe") is None


# ---------------------------------------------------------------- la búsqueda
class _Respuesta(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def _p(cod, desc, fecha, monto=1000.0, comp=GAD, **mas):
    return {"ocid": f"ocds-x-{cod}-1", "title": cod + "-114721", "description": desc, "date": fecha, "amount": monto,
            "buyerName": comp, **mas}


PORTAL = {
    ("ESTADIO", "2023"): [_p("MCO-GADPRLC-2023-01", "MEJORAMIENTO DEL ESTADIO GUALLUPE", "2023-02-27", 38000.0)],
    ("COTO", "2022"): [_p("COTO-GADPRLC-2022-02", "ADOQUINADO DE LA CALLE PRINCIPAL SAN JERONIMO", "2023-01-27", 0)],
    ("CONSTRUCCION", "2022"): [
        _p("MCO-GADPRLC-2021-009", "CONSTRUCCION DE ACERAS", "2022-08-01"),              # código de un año antes
        _p("MCO-GADPRLC-2022-003", "TERMINACION DE LA CASA COMUNAL DE SAN PEDRO", "2022-03-01"),   # antes de la firma
        _p("COTO-GAD-I-008-2022", "OBRAS EN LA CAROLINA", "2022-07-21", comp="GOBIERNO AUTONOMO DESCENTRALIZADO "
           "MUNICIPAL DE SAN MIGUEL DE IBARRA"),
        _p("MCO-GADPLCO-2022-001", "CONSTRUCCION DE ESTADIO GUALLUPE", "2022-09-01", comp=OTRO)],
    # lo que solo aparece por las siglas de la entidad
    ("GADPRLC", "2024"): [_p("SIE-GADPRLC-2024-001", "UTILES DE OFICINA", "2024-05-02", 800.0)],
    ("TERMINACION", "2023"): [_p("MCO-GADPRLC-2023-05", "TERMINACION DE LA CASA COMUNAL SAN PEDRO", "2023-09-01", 200000.0)],
}
FICHAS = {
    "MCO-GADPRLC-2023-01": {"tender": {"status": "complete"}, "awards": [{"status": "active"}],
                            "contracts": [{"status": "terminated", "dateSigned": "2023-03-10T00:00:00-05:00"}],
                            "parties": [{"name": GAD, "roles": ["buyer"], "address": {"region": "IMBABURA", "locality": "IBARRA"}}]},
    "MCO-GADPLCO-2022-001": {"tender": {"status": "complete"},
                             "parties": [{"name": OTRO, "roles": ["buyer"], "identifier": {"id": "0860000000001"}}]},
}


def _portal(pedidos, portal=PORTAL, fichas=FICHAS):
    def abrir(req, timeout=20):
        u = urllib.parse.urlparse(req.full_url)
        q = dict(urllib.parse.parse_qsl(u.query))
        pedidos.append(q)
        if u.path.endswith("/record"):
            rel = next((v for k, v in fichas.items() if k in q["ocid"]), None)
            return _Respuesta(json.dumps({"records": [{"compiledRelease": rel}] if rel else []}).encode())
        return _Respuesta(json.dumps({"data": portal.get((q["search"], q["year"]), []), "pages": 1}).encode())
    return abrir


@pytest.fixture
def busqueda(tmp_path, monkeypatch):
    monkeypatch.setattr(S, "ESPERA", 0)
    d, pedidos = _datos(tmp_path), []
    return d, C.buscarProcesos(d, tmp_path / "cache", abrir=_portal(pedidos), hoy=HOY, externos=[]), pedidos


def test_solo_lo_de_la_parroquia_y_despues_de_la_firma(busqueda):
    d, r, pedidos = busqueda
    por = {p["codigo"]: p for p in r["procesos"]}
    assert set(por) == {"MCO-GADPRLC-2023-01", "COTO-GADPRLC-2022-02", "SIE-GADPRLC-2024-001", "MCO-GADPRLC-2023-05"}
    assert {p["codigo"] for p in r["anteriores"]} == {"MCO-GADPRLC-2021-009", "MCO-GADPRLC-2022-003"}
    assert r["entidades"] == [GAD]                                # ni el Municipio ni la otra La Carolina
    assert por["MCO-GADPRLC-2023-01"]["nivel"] == S.MUY_PROBABLE
    assert "10/03/2023" in por["MCO-GADPRLC-2023-01"]["relacion"] and "ESTADIO" in por["MCO-GADPRLC-2023-01"]["relacion"]
    assert por["COTO-GADPRLC-2022-02"]["nivel"] == S.POSIBLE      # obra de la entidad que el convenio no nombra
    assert por["SIE-GADPRLC-2024-001"]["nivel"] == S.POCO
    caro = por["MCO-GADPRLC-2023-05"]                             # se parece, pero no cabe en el monto
    assert caro["nivel"] == S.POSIBLE and "Vale más" in caro["nota"]
    assert r["procesos"][0]["codigo"] == "MCO-GADPRLC-2023-01" and r["suma"] == 38000
    assert {q["year"] for q in pedidos if "year" in q} == {"2022", "2023", "2024", "2025"}
    assert {q.get("buyer") for q in pedidos if "search" in q} == {"LA CAROLINA"}


def test_con_o_sin_tilde_solo_la_que_contesta(tmp_path, monkeypatch):
    monkeypatch.setattr(S, "ESPERA", 0)
    d = C.DatosDelConvenio(convenio="33-PSM-2020", parroquia="AMBUQUI", suscripcion=dt.date(2020, 8, 24), desde=2020, hasta=2021,
                           palabras=["PRESUPUESTO PARTICIPATIVO"])
    comp = "GAD PARROQUIAL RURAL DE AMBUQUI"
    pedidos = []
    abrir = _portal(pedidos, {("OBRAS", "2020"): [_p("MCO-GADAMB-2020-001", "OBRAS EN CHOTA", "2020-10-01", comp=comp)]}, {})
    r = C.buscarProcesos(d, tmp_path / "c", abrir=abrir, hoy=HOY, externos=[])
    assert [p["codigo"] for p in r["procesos"]] == ["MCO-GADAMB-2020-001"]
    assert {q["buyer"] for q in pedidos if "buyer" in q} == {"AMBUQUI"}


def test_parroquia_repetida_sin_saber_la_provincia_se_avisa(tmp_path, monkeypatch):
    monkeypatch.setattr(S, "ESPERA", 0)
    d = _datos(tmp_path)
    abrir = _portal([], {("ESTADIO", "2023"): PORTAL[("ESTADIO", "2023")]}, {})
    r = C.buscarProcesos(d, tmp_path / "c", abrir=abrir, hoy=HOY, externos=[])
    assert r["dudosos"] == [GAD] and "otra parroquia" in r["procesos"][0]["nota"]


def test_detener_y_repetir_sin_internet(tmp_path, monkeypatch):
    monkeypatch.setattr(S, "ESPERA", 0)
    d, pedidos = _datos(tmp_path), []
    r = C.buscarProcesos(d, tmp_path / "c", abrir=_portal(pedidos), detener=lambda: len(pedidos) >= 3, hoy=HOY, externos=[])
    assert r["detenido"] and len(pedidos) == 3
    C.buscarProcesos(d, tmp_path / "c", abrir=_portal(pedidos), hoy=HOY, externos=[])
    r2 = C.buscarProcesos(d, tmp_path / "c", abrir=_portal(pedidos), hoy=HOY, externos=[])
    assert r2["a_internet"] == 0 and len(r2["procesos"]) == 4


def test_excel(busqueda, tmp_path):
    d, r, _ = busqueda
    ruta = C.guardarExcel(d, r, tmp_path)
    assert ruta.name == "89-PSM-2022_PROCESOS_PAGADOS_CON_EL_CONVENIO.xlsx"
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames == ["PROCESOS DEL CONVENIO", "ANTES DEL CONVENIO", "CÓMO SE BUSCÓ"]
    ws = wb["PROCESOS DEL CONVENIO"]
    assert ws["B5"].value == "MCO-GADPRLC-2023-01" and "15/07/2022" in ws["A2"].value
    assert wb["ANTES DEL CONVENIO"].max_row == 6
    datos = {f[0].value: f[1].value for f in wb["CÓMO SE BUSCÓ"].iter_rows()}
    assert datos["Monto del convenio (USD)"] == 95000 and datos["Búsqueda completa"] == "Sí"


def test_carpeta_de_salida(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    (c / "00_CONTROL").mkdir(parents=True)
    assert C.carpetaSalida(c / "01_HABILITANTES" / "x.pdf") == c / "00_CONTROL"


def test_corregir_la_fecha():
    d = _datos()
    C.cambiarFirma(d, dt.date(2022, 8, 15))
    assert d.fin_plazo == dt.date(2023, 4, 15) and d.fuentes["Fecha de suscripción"] == "escrita por usted"


# ---------------------------------------------------------------- con PDF de verdad y en la pantalla
def test_lee_el_pdf(tmp_path):
    from pruebas.test_paquete_cierre import _pdf
    ruta = tmp_path / "89-PSM-2022_LA_CAROLINA" / "01_HABILITANTES" / "expediente.pdf"
    _pdf(ruta, [OFICIO] + CONVENIO + [OFICIO], membrete=False)
    antes = ruta.read_bytes()
    d = C.leerConvenio(ruta, hoy=HOY)
    assert d.suscripcion == dt.date(2022, 7, 15) and d.parroquia == "LA CAROLINA" and d.monto == 95000
    assert d.fuentes["Fecha de suscripción"] == "hoja 2" and not d.avisos
    assert ruta.read_bytes() == antes


def test_pantalla_solo_con_el_convenio(tmp_path, monkeypatch):
    import os
    import time
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QMessageBox
    app = QApplication.instance() or QApplication([])
    import gui.sercop as gs
    from pruebas.test_paquete_cierre import _pdf
    monkeypatch.setattr(S, "ESPERA", 0)
    guardado = {}
    monkeypatch.setattr(gs, "guardar_json", lambda n, d: guardado.update(d))
    monkeypatch.setattr(gs, "leer_json", lambda *a, **k: {})
    monkeypatch.setattr(QMessageBox, "critical", lambda *a, **k: pytest.fail(str(a)))
    real = C.buscarProcesos
    monkeypatch.setattr(gs.C, "buscarProcesos", lambda d, c, **k: real(d, tmp_path / "cache", abrir=_portal([]),
                                                                       externos=[], **k))
    carpeta = tmp_path / "89-PSM-2022_LA_CAROLINA"
    (carpeta / "00_CONTROL").mkdir(parents=True)
    _pdf(carpeta / "01_HABILITANTES" / "CONVENIO_89-PSM-2022.pdf", CONVENIO, membrete=False)
    p = gs.PantallaSercop()
    p.resize(1400, 900)
    p.show()
    assert p.r_convenio.isChecked() and p.w_convenio.isVisible() and not p.w_excel.isVisible()
    p.usarConvenio(str(carpeta), None, forzar=True)
    assert p.e_convenio.text().endswith("CONVENIO_89-PSM-2022.pdf")
    p._buscar()                                   # un solo clic: lee el convenio y busca
    fin = time.monotonic() + 40
    while p.ultimo is None and time.monotonic() < fin:
        app.processEvents()
        time.sleep(0.01)
    assert p.ultimo is not None, p.lbl.text()
    assert p.d_firma.date().toString("yyyy-MM-dd") == "2022-07-15" and p.e_parroquia.text() == "La Carolina"
    assert p.s_desde.value() == 2022 and p.s_hasta.value() == 2025
    assert p.tabla.item(0, 1).text() == "MCO-GADPRLC-2023-01" and p.tabla.rowCount() == 4
    assert "2 anteriores a la firma" in p.lbl.text() and "$95,000.00" in p.lbl.text()
    assert p.ultimo["excel"].parent.name == "00_CONTROL" and p.ultimo["excel"].is_file()
    assert guardado["modo"] == "convenio" and p.b_pdf.isEnabled()
    if os.environ.get("CAPTURAS"):
        os.makedirs(os.environ["CAPTURAS"], exist_ok=True)
        app.processEvents()
        p.grab().save(os.path.join(os.environ["CAPTURAS"], "sercop_desde_convenio.png"))
    # cambiar de forma de buscar no pierde lo leído, y otro PDF sí obliga a leer de nuevo
    p.r_docs.setChecked(True)
    assert p.w_excel.isVisible() and not p.w_convenio.isVisible() and p.e_parroquia.text() == ""
    p.r_convenio.setChecked(True)
    assert p.e_parroquia.text() == "La Carolina"
    p.e_convenio.setText(str(tmp_path / "otro.pdf"))
    assert p._conv is None and p.e_parroquia.text() == ""
    p.detener_y_esperar()
    p.close()
    p.deleteLater()
    app.processEvents()
