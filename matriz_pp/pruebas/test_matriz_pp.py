"""Pruebas con Excel FICTICIOS (nunca datos reales). Correr: python -m pytest matriz_pp/pruebas -q"""
import io
import json
import re
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import openpyxl  # noqa: E402
import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def _documentos(tmp_path, monkeypatch):
    from piezas import rutas
    monkeypatch.setattr(rutas, "documentos", lambda: tmp_path / "Documentos")


@pytest.fixture
def datos(tmp_path):
    from app import ficticio
    return ficticio.todo(tmp_path / "entrada")


# ------------------------------------------------------------------ lectura
def test_codigos():
    from app.lectura import contratos_en, convenios_en, procesos_en
    assert procesos_en("LICO-GAD- IBARRA-2026-024 CONSORCIO") == ["LICO-GADM-IBARRA-2026-024"]
    assert procesos_en("COTO-GADM-IBARRA-2024-004-2783") == ["COTO-GADM-IBARRA-2024-004"]
    assert procesos_en("MCO-GAD-I-001-2020-2783") == ["MCO-GAD-I-001-2020"]
    assert contratos_en("CONTRATO DA.UEC-2025-115 acta") == ["DA-UEC-2025-115"]
    assert convenios_en("CONVENIO No.28-PSM-2025, 13-06-2025") == ["028-PSM-2025"]


def test_lee_hoja_y_para_en_total_general(datos):
    from app import lectura
    obras, avisos = lectura.leer_parroquias(datos["parroquias"])
    assert [o.barrio for o in obras] == ["BARRIO UNO", "BARRIO DOS", "BARRIO TRES"]
    o = obras[0]
    assert o.valores == {2024: 1000, 2025: 2000, 2026: 0}
    assert o.col_valor[2024] == 5 and o.col_obs[2024] == 6
    assert "DA-UEC-2099-001" in o.observaciones[2024]


def test_anio_suelto_a_la_derecha_no_es_cabecera(tmp_path):
    from app import lectura
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "X"
    ws.append(["No.", "Barrio", "PRIORIDAD", "SECTOR", 2025, "OBSERVACIONES", 2026, "OBSERVACIONES", "TOTAL",
               None, "nota", 2022])
    ws.append([1, "B", "Obra", "VIALIDAD", 10, None, 20, None, 30, None, 2024, 2025])
    wb.save(tmp_path / "x.xlsx")
    obras, _ = lectura.leer_parroquias(tmp_path / "x.xlsx")
    assert obras[0].valores == {2025: 10, 2026: 20}


# ------------------------------------------------------------------ cruce
def test_cruce_verde_amarillo_y_fuera_de_matriz(datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    uno = [r for r in p.filas if r["barrio"] == "BARRIO UNO"]
    assert {r["proceso"] for r in uno} == {"COTO-GADM-IBARRA-2099-001"}
    assert all(nucleo.color_fila(r) == nucleo.VERDE for r in uno)
    assert sum(r["valor"] for r in uno) == 3000           # = priorizado en la hoja del contrato: sin aviso
    tres = next(r for r in p.filas if r["barrio"] == "BARRIO TRES")
    assert nucleo.color_fila(tres) == nucleo.AMARILLO and "no tiene contrato" in tres["revisar"]
    dos = next(r for r in p.filas if r["barrio"] == "BARRIO DOS")
    assert dos["estado"].startswith("PENDIENTE")
    assert [x["proceso"] for x in p.no_en_matriz] == ["MCO-GADM-IBARRA-2099-003"]   # el del hospital no cuenta
    assert p.numeracion[-1]["faltan"] == "001, 002"


def test_sin_contratos_ni_sercop_igual_funciona(datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"])
    assert len(p.filas) == 4 and not p.no_en_matriz


def test_hallazgos_detecta_total_y_circular(tmp_path, datos):
    from app import nucleo
    wb = openpyxl.load_workbook(datos["parroquias"])
    ws = wb["PRUEBA NORTE"]
    ws["G9"] = 1500                     # el total 2025 ya no coincide con las filas (2000)
    ws["H6"] = "=-H6"                   # fórmula que se usa a sí misma
    wb.save(tmp_path / "mal.xlsx")
    p = nucleo.cargar(None, tmp_path / "mal.xlsx")
    texto = " ".join(p.hallazgos)
    assert "2025" in texto and "2,000.00" in texto and "H6" in texto


# ------------------------------------------------------------------ exportar
def test_exportar_conserva_formato_y_agrega_hojas(tmp_path, datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    salida = nucleo.exportar(p, tmp_path / "out" / "export.xlsx")
    a = openpyxl.load_workbook(datos["parroquias"])
    b = openpyxl.load_workbook(salida)
    assert b.sheetnames[:2] == a.sheetnames
    assert {"CRUCE SERCOP", "SERCOP NO EN MATRIZ"} <= set(b.sheetnames)
    wa, wb_ = a["PRUEBA NORTE"], b["PRUEBA NORTE"]
    for fila in wa.iter_rows(max_row=8):
        for c in fila:
            assert wb_[c.coordinate].value == c.value                 # nada se movió ni se borró
            assert wb_[c.coordinate].fill.fgColor.rgb == c.fill.fgColor.rgb
    assert "A2:K2" in {str(m) for m in wb_.merged_cells.ranges}
    assert wb_["F5"].comment is not None and "COTO-GADM-IBARRA-2099-001" in wb_["F5"].comment.text
    assert wb_.max_row < 30                                             # filas vacías del final recortadas
    assert Path(datos["parroquias"]).exists()                           # el original sigue ahí


# ------------------------------------------------------------------ vista de la hoja
def test_vista_excel_colores_y_combinadas(datos):
    from app import vista_excel
    h = vista_excel.cargar_hoja(datos["parroquias"], "PRUEBA NORTE")
    assert h.celdas[(3, 1)].fondo == "FFFF00"
    assert h.celdas[(4, 9)].fondo == "FFCCFF"
    assert (2, 1, 1, 11) in h.combinadas
    assert h.celdas[(5, 5)].texto == "1.000"


def test_matiz_de_tema():
    from app import vista_excel
    assert vista_excel.con_matiz("000000", 0.5) == "808080"
    assert vista_excel.con_matiz("FFFFFF", -0.05) == "F2F2F2"


# ------------------------------------------------------------------ SERCOP (sin internet: respuestas simuladas)
class _Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def test_sercop_actualizar_con_api_simulada(tmp_path, monkeypatch):
    from app import sercop
    monkeypatch.setattr(sercop, "ESPERA", 0)
    monkeypatch.setattr(sercop, "PALABRAS", ["OBRAS"])
    llamadas = []

    def abrir(req, timeout):
        llamadas.append(req.full_url)
        pagina = 1 if "page=1" in req.full_url else 2
        data = [{"ocid": "ocds-x-COTO-GADM-IBARRA-2099-001-1", "title": "COTO-GADM-IBARRA-2099-001-1",
                 "description": "OBRA", "date": "2099-01-01", "amount": "5",
                 "buyer": "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA"}] if pagina == 1 else []
        return _Resp(json.dumps({"total": 1, "pages": 1, "data": data}).encode())
    r = sercop.actualizar(None, tmp_path / "sercop", 2099, 2099, abrir=abrir)
    assert r["procesos"] == 1 and r["errores"] == 0
    assert "COTO-GADM-IBARRA-2099-001" in r["ruta"].read_text(encoding="utf-8-sig")
    n = len(llamadas)
    sercop.actualizar(None, tmp_path / "sercop", 2099, 2099, abrir=abrir)   # 2.ª vez: todo de lo guardado
    assert len(llamadas) == n


# ------------------------------------------------------------------ pantalla y diagnóstico
def test_ventana_carga_y_filtra(datos, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import nucleo, ventana, vista_excel
    w = ventana.Ventana()
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda *a, **k: None)
    w.mostrar(p)
    assert w.tabla.rowCount() == 4
    w.f_ver.setCurrentIndex(2)                         # solo amarillo
    assert w.tabla.rowCount() == 1
    w.f_ver.setCurrentIndex(0)
    w.f_buscar.setText("barrio uno")
    assert w.tabla.rowCount() == 2
    h = vista_excel.cargar_hoja(p.ruta_parroquias, "PRUEBA NORTE")
    w._dibujar(h, marcar=(5, 2025))
    assert w.matriz.currentRow() == 4 and w.matriz.currentColumn() == 6
    w.close()


def test_diagnostico():
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_sercop_detener_guarda_lo_bajado(tmp_path, monkeypatch):
    from app import sercop
    monkeypatch.setattr(sercop, "ESPERA", 0)
    monkeypatch.setattr(sercop, "PALABRAS", ["OBRAS", "CONSTRUCCION", "SERVICIO"])
    llamadas = []

    def abrir(req, timeout):
        llamadas.append(req.full_url)
        if "page=2" in req.full_url:
            data = []
        else:
            n = len(llamadas)
            data = [{"ocid": f"ocds-x-COTO-GADM-IBARRA-2099-{n:03d}-1", "title": f"COTO-GADM-IBARRA-2099-{n:03d}-1",
                     "buyer": "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA"}]
        return _Resp(json.dumps({"pages": 1, "data": data}).encode())
    # 1.ª vez: se detiene después de la primera palabra
    parar = {"si": False}

    def abrir_y_parar(req, timeout):
        r = abrir(req, timeout)
        parar["si"] = True
        return r
    r = sercop.actualizar(None, tmp_path / "s", 2099, 2099, abrir=abrir_y_parar, detener=lambda: parar["si"])
    assert r["detenido"] and r["procesos"] == 1 and len(llamadas) == 1
    # 2.ª vez: sigue desde donde quedó (la primera palabra sale de lo guardado) y completa
    r = sercop.actualizar(None, tmp_path / "s", 2099, 2099, abrir=abrir)
    assert not r["detenido"] and r["procesos"] == 3
    assert not any("search=OBRAS" in u for u in llamadas[1:])


def test_letra_contrasta_con_el_fondo():
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from app import ventana
    assert ventana.letra_para("000000") == "FFFFFF"      # banda negra del título: letra blanca
    assert ventana.letra_para("FFF2CC") == "000000"      # amarillo de revisar: letra negra
    assert ventana.letra_para(None) == "000000"          # celda sin color = papel blanco
    it = ventana._celda("x", "000000", letra="000000")   # letra negra sobre negro: se corrige
    assert it.foreground().color().name().upper() == "#FFFFFF"



# ------------------------------------------------------------------ tablero en el navegador
def test_datos_web_agrupa_por_obra(datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    d = nucleo.datos_web(p)
    uno = next(o for o in d["obras"] if o["barrio"] == "BARRIO UNO")
    assert [a["anio"] for a in uno["anios"]] == [2024, 2025] and uno["total"] == 3000
    assert uno["grupo"] == "ejecutado" and uno["paso"] == 5 and uno["con_sercop"]
    dos = next(o for o in d["obras"] if o["barrio"] == "BARRIO DOS")
    assert dos["grupo"] == "pendiente" and dos["paso"] == 1
    par = d["parroquias"][0]
    assert par["nombre"] == "PRUEBA NORTE" and par["grupos"]["ejecutado"] == 3000
    assert nucleo.etapa("CONVENIO") == (None, "convenio")


def test_servidor_pide_clave_y_entrega_datos(datos, tmp_path):
    import urllib.error
    import urllib.request
    from app import nucleo, servidor
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    s = servidor.Servidor()
    try:
        base = f"http://127.0.0.1:{s.http.server_address[1]}"

        def pedir(ruta, clave=True, metodo="GET"):
            req = urllib.request.Request(base + ruta, method=metodo, headers={"X-Clave": s.clave} if clave else {})
            with urllib.request.urlopen(req, timeout=10) as r:
                return r.read()
        assert b"Matriz PP" in pedir("/", clave=False)                  # la página se sirve
        assert b"vistaTablero" in pedir("/app.js", clave=False)
        with pytest.raises(urllib.error.HTTPError):                     # los datos, solo con la clave
            pedir("/api/datos", clave=False)
        with pytest.raises(urllib.error.HTTPError):
            pedir("/../app/nucleo.py", clave=False)
        assert json.loads(pedir("/api/estado"))["cargado"] is False
        s.estado.poner(p)
        assert len(json.loads(pedir("/api/datos"))["obras"]) == 3
        h = json.loads(pedir("/api/hoja?nombre=PRUEBA%20NORTE"))
        assert h["filas"] > 5 and any(c[3] == "FFFF00" for c in h["celdas"])
        s.estado.al_exportar = lambda: nucleo.exportar_todo(p, tmp_path / "Exportados")
        assert len(json.loads(pedir("/api/exportar", metodo="POST"))["rutas"]) == 2
    finally:
        s.apagar()


def test_resumen_de_la_matriz(tmp_path):
    from app import lectura
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    ws.append(["EJECUCIÓN DEL PP"])
    ws.append(["PARROQUIA", "EJECUTADO", "POR EJECUTAR"])
    ws.append(["LITA ", 0.59, 0.41])
    wb.save(tmp_path / "r.xlsx")
    assert lectura.leer_resumen(tmp_path / "r.xlsx") == {"LITA": 0.59}



# ------------------------------------------------------------------ reparar Excel
@pytest.fixture
def matriz_danada(tmp_path, datos):
    """La matriz ficticia con los errores típicos de las reales."""
    wb = openpyxl.load_workbook(datos["parroquias"])
    ws = wb["PRUEBA NORTE"]
    ws["E8"] = "=SUM(E5:E6)"          # el total deja afuera la fila 7 (que tiene 500)
    ws["G8"] = "=SUM(G5:G6)"          # deja afuera la fila 7 (que está en 0): seguro
    ws["J7"] = "=E7+#REF!+G7"         # fórmula rota en una columna de OBSERVACIONES
    ws["H6"] = "=-H6"                 # se usa a sí misma, ningún total depende: seguro
    ws["M5"] = "=I5+#REF!"            # fórmula rota fuera de las obras
    wb.save(tmp_path / "danada.xlsx")
    return tmp_path / "danada.xlsx"


def test_diagnostico_de_reparacion(matriz_danada):
    from app import lectura, reparar
    obras, _ = lectura.leer_parroquias(matriz_danada)
    a = {x.celda: x for x in reparar.diagnosticar(matriz_danada, obras)}
    assert a["E8"].tipo == "decidir" and a["E8"].despues == "=SUM(E5:E7)" and "500" in a["E8"].motivo
    assert a["G8"].tipo == "auto" and a["G8"].despues == "=SUM(G5:G7)"
    assert a["J7"].tipo == "auto" and a["J7"].despues == ""
    assert a["H6"].tipo == "auto" and a["H6"].despues == "0"
    assert a["M5"].tipo == "decidir"


def test_reparar_crea_copia_y_no_toca_el_original(tmp_path, matriz_danada):
    from app import nucleo, reparar
    antes = matriz_danada.read_bytes()
    p = nucleo.cargar(None, matriz_danada)
    plan = nucleo.plan_reparacion(p)
    e8 = next(x for x in plan if x.celda == "E8")
    res = nucleo.aplicar_reparacion(p, tmp_path / "Reparados", {e8.id: "sugerencia"}, recalcular=lambda r: False)
    assert matriz_danada.read_bytes() == antes                      # el original, intacto
    wb = openpyxl.load_workbook(res["parroquias"])
    ws = wb["PRUEBA NORTE"]
    assert ws["E8"].value == "=SUM(E5:E7)" and ws["G8"].value == "=SUM(G5:G7)"
    assert ws["J7"].value is None and ws["H6"].value == 0 and ws["M5"].value == "=I5+#REF!"
    assert "antes: =SUM(E5:E6)" in ws["E8"].comment.text and "SIN CORREGIR" in ws["M5"].comment.text
    cambios = wb[reparar.HOJA_CAMBIOS]
    textos = [c.value for c in cambios["D"]]
    assert "=SUM(E5:E6)" in textos and cambios["D4"].data_type == "s"    # la fórmula vieja queda como texto
    assert res["recalculado"] is False
    assert nucleo.nombre_base(res["parroquias"]) == "danada"


def test_api_reparar(datos, matriz_danada, tmp_path):
    import urllib.request
    from app import nucleo, servidor
    s = servidor.Servidor()
    try:
        s.estado.poner(nucleo.cargar(None, matriz_danada))
        llamado = {}

        def al_reparar(decisiones):
            llamado["d"] = decisiones
            return {"rutas": [], "cambios": [], "recalculado": True}
        s.estado.al_reparar = al_reparar
        base = f"http://127.0.0.1:{s.http.server_address[1]}"
        req = urllib.request.Request(base + "/api/reparaciones", headers={"X-Clave": s.clave})
        with urllib.request.urlopen(req, timeout=10) as r:
            plan = json.loads(r.read())["arreglos"]
        assert any(x["celda"] == "E8" and x["tipo"] == "decidir" for x in plan)
        req = urllib.request.Request(base + "/api/reparar", method="POST", data=json.dumps({"decisiones": {"P1": "dejar"}}).encode(),
                                     headers={"X-Clave": s.clave, "Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=10) as r:
            assert json.loads(r.read())["recalculado"] is True
        assert llamado["d"] == {"P1": "dejar"}
    finally:
        s.apagar()


def test_exportar_todo_saca_las_dos_matrices(tmp_path, datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    hechos = nucleo.exportar_todo(p, tmp_path / "Exportados")
    assert len(hechos) == 2 and all(h.exists() for h in hechos)
    wb = openpyxl.load_workbook(hechos[1])
    assert "COTO-GADM-IBARRA-2099-001" in wb["RESUMEN"]["B5"].comment.text


def test_caducidad_15_de_junio_2027(tmp_path):
    import datetime as dt
    from app import NOMBRE, ULTIMO_DIA
    from piezas.caducidad import Caducidad
    assert ULTIMO_DIA == "2027-06-15"
    cad = Caducidad(NOMBRE, ULTIMO_DIA, sitios=[tmp_path / "a.dat", tmp_path / "b.bin"])
    assert cad.estado(hoy=dt.date(2027, 6, 15))["vigente"] is True
    assert cad.estado(hoy=dt.date(2027, 6, 16))["vigente"] is False


def test_ventana_guiada_paso_a_paso(datos, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from app import nucleo, ventana
    monkeypatch.setattr(ventana.QTimer, "singleShot", lambda *a, **k: None)   # sin lectura automática
    w = ventana.Ventana()
    try:
        assert not w.b_grande.isEnabled()                        # sin matriz, el botón grande espera
        assert "Falta elegir" in w.tarjetas["parroquias"].estado.text()
        w.campos["parroquias"].setText(str(datos["parroquias"]))
        w.campos["sercop"].setText(str(datos["sercop"]))
        w.refrescar_tarjetas()
        assert w.b_grande.isEnabled()
        assert "PARROQUIAS_PRUEBA.xlsx" in w.tarjetas["parroquias"].estado.text()
        assert "procesos" in w.tarjetas["sercop"].estado.text()
        assert w.caja_accesos.isHidden()                         # los accesos aparecen después de leer
        w.mostrar(nucleo.cargar(None, datos["parroquias"], None, datos["sercop"]))
        assert not w.caja_accesos.isHidden()
        assert "3 obras priorizadas" in w.resumen_txt.text()
        assert w.panel_detalle.isHidden()
        w.alternar_detalle()
        assert not w.panel_detalle.isHidden()
    finally:
        w.servidor.apagar()
        w.close()


# ------------------------------------------------------------------ versión 3.2
def test_exportar_hojas_con_formato_del_tablero(tmp_path, datos):
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    b = openpyxl.load_workbook(nucleo.exportar(p, tmp_path / "out" / "export.xlsx"))
    assert {"RESUMEN TABLERO", "CRUCE SERCOP"} <= set(b.sheetnames)
    r = b["RESUMEN TABLERO"]
    textos = [c.value for fila in r.iter_rows(max_row=r.max_row) for c in fila if isinstance(c.value, str)]
    assert "PRUEBA NORTE" in textos and "TOTAL" in textos
    total = next(c for fila in r.iter_rows() for c in fila if c.value == "TOTAL")
    assert any(isinstance(c.value, str) and c.value.startswith("=SUM(") for c in r[total.row])
    cab = next(c for fila in r.iter_rows() for c in fila if c.value == "Parroquia")
    assert cab.fill.fgColor.rgb.endswith("1C2333") and cab.font.bold   # cabecera como el tablero
    c = b["CRUCE SERCOP"]
    cabeceras = [x.value for x in next(f for f in c.iter_rows() if "Estado" in [y.value for y in f])]
    assert "Estado" in cabeceras
    assert c.freeze_panes is not None


def test_fuentes_firma_y_lista(datos, tmp_path):
    import os
    from app import fuentes, nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    lista = fuentes.lista(p)
    assert [x["que"] for x in lista][:2] == ["Matriz de parroquias", "Contratos y convenios"]
    assert all(x["listo"] for x in lista if "FI" not in x["que"] and "página del Municipio" not in x["que"]
               and "Quipux" not in x["que"])
    f1 = fuentes.firma([datos["parroquias"], None])
    st = Path(datos["parroquias"]).stat()
    os.utime(datos["parroquias"], ns=(st.st_atime_ns, st.st_mtime_ns + 5_000_000_000))
    assert fuentes.firma([datos["parroquias"], None]) != f1             # se nota el cambio
    assert "fuentes" in nucleo.datos_web(p)


def test_preferencias_compartidas_con_el_tablero():
    import urllib.request
    from app import servidor
    s = servidor.Servidor()
    vistas = []
    s.estado.preferencias = {"tema": "claro", "ayudas": []}
    s.estado.al_cambiar_preferencias = vistas.append
    try:
        base = f"http://127.0.0.1:{s.http.server_address[1]}"

        def pedir(ruta, cuerpo=None):
            req = urllib.request.Request(base + ruta, method="POST" if cuerpo else "GET",
                                         data=json.dumps(cuerpo).encode() if cuerpo else None,
                                         headers={"X-Clave": s.clave, "Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as r:
                return json.loads(r.read())
        assert pedir("/api/estado")["preferencias"]["tema"] == "claro"
        pedir("/api/preferencias", {"tema": "oscuro", "ayuda_cerrada": "tablero"})
        pr = pedir("/api/estado")["preferencias"]
        assert pr["tema"] == "oscuro" and "tablero" in pr["ayudas"]       # sobrevive al cambio de puerto
        assert vistas and vistas[-1]["tema"] == "oscuro"                   # el programa se entera
        pedir("/api/preferencias", {"ayudas_otra_vez": True})
        assert pedir("/api/estado")["preferencias"]["ayudas"] == []
    finally:
        s.apagar()


def test_ventana_tema_oscuro_y_relectura(datos, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from app import nucleo, pantalla, ventana
    monkeypatch.setattr(ventana.QTimer, "singleShot", lambda *a, **k: None)
    w = ventana.Ventana()
    try:
        w.poner_tema("oscuro")
        assert w.tema == "oscuro" and w.aj["tema"] == "oscuro"
        assert w.servidor.estado.preferencias["tema"] == "oscuro"
        assert app.palette().window().color().lightness() < 80
        assert pantalla.C["fondo"] in w.pagina.styleSheet() or pantalla.C["fondo"] in app.styleSheet() \
            or pantalla.C["fondo"] in w.styleSheet()
        w.poner_tema("claro")
        assert app.palette().window().color().lightness() > 200
        w.mostrar(nucleo.cargar(None, datos["parroquias"], None, datos["sercop"]))
        assert "De dónde salen" in w.fuentes_txt.text()
        leidas = []
        monkeypatch.setattr(w, "cargar", lambda *a, **k: leidas.append(1))
        w._revisar_cambios()
        assert not leidas                                                  # nada cambió
        st = Path(datos["parroquias"]).stat()
        os.utime(datos["parroquias"], ns=(st.st_atime_ns, st.st_mtime_ns + 5_000_000_000))
        w._revisar_cambios()
        assert leidas                                                      # cambió el Excel: lo vuelve a leer
    finally:
        w.servidor.apagar()
        w.close()


def test_ultima_pestana_con_formato_del_tablero(tmp_path, datos):
    from app import ficticio, nucleo
    ficticio.agregar_hoja_pueblos(datos["parroquias"])
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    t = next(x for x in nucleo.datos_web(p)["otras_hojas"] if x["hoja"] == "PUEBLOS Y NACIONALIDADES")
    assert [c["titulo"] for c in t["columnas"]][:4] == ["PARROQUIA", "COMUNIDAD", "PROYECTO", "VALOR 2026"]
    assert [c["tipo"] for c in t["columnas"]][3:5] == ["dinero", "pct"]
    assert [f["tipo"] for f in t["filas"]] == ["seccion", "dato", "dato", "total"]
    assert t["filas"][1]["e"]["5"] == ["EN EJECUCIÓN", "en_marcha"]           # estado leído de la observación
    b = openpyxl.load_workbook(nucleo.exportar(p, tmp_path / "out" / "x.xlsx"))
    ws = b["TABLERO PUEBLOS Y NACIONALIDADE"]                                   # 31 letras como máximo
    vals = [c.value for fila in ws.iter_rows() for c in fila]
    assert "Sistema de riego" in vals and "EN EJECUCIÓN" in vals
    celda = next(c for fila in ws.iter_rows() for c in fila if c.value == 4000)
    assert "$" in celda.number_format
    assert "PUEBLOS Y NACIONALIDADES" in b.sheetnames                           # la hoja original sigue igual


def test_pagos_plantilla_fusion_y_resumen(tmp_path, datos):
    from app import nucleo, pagos
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    ruta = pagos.plantilla(p, tmp_path / "PAGOS.xlsx")
    filas = pagos.leer(ruta)
    assert len(filas) == 1 and filas[0]["contrato"] == "DA-UEC-2099-001" and not filas[0]["planilla"]
    filas[0]["comprobante"] = "escrito a mano"                                   # lo que pone el usuario
    llegan = [{"contrato": "DA.UEC-2099-001", "planilla": 1, "valor": 1500, "pagada": "si", "pagado": 1500,
               "fuente": "smartgob ficticio"},
              {"contrato": "DA-UEC-2099-001", "planilla": "2", "valor": 1000, "pagada": "pendiente"}]
    juntas, nuevas, difs = pagos.fusionar(filas, llegan)
    assert nuevas == 1 and difs == 0 and len(juntas) == 2
    assert juntas[0]["comprobante"] == "escrito a mano" and juntas[0]["planilla"] == 1
    otra, _n, difs = pagos.fusionar(juntas, [{"contrato": "DA-UEC-2099-001", "planilla": 1, "valor": 1600}])
    assert difs == 1 and otra[0]["valor"] == 1500 and "1600" in otra[0]["revisar"]   # no pisa, avisa
    r = pagos.resumen(otra)["contratos"]["DA-UEC-2099-001"]
    assert r["planillado"] == 2500 and r["pagado"] == 1500 and r["sin_pagar"] == 1 and r["saldo"] == 3500
    pagos.escribir(otra, ruta)
    assert len(pagos.leer(ruta)) == 2                                            # se vuelve a leer igual
    assert pagos.plantilla(p, ruta) and len(pagos.leer(ruta)) == 2               # rehacer no duplica ni borra


# ------------------------------------------------------------------ obras del FI por área y responsable
def test_fi_nuevo_y_viejo_se_leen_por_sus_datos(tmp_path):
    from app import ficticio, lectura
    par, anio, total, filas = lectura.leer_fi(ficticio.libro_fi(tmp_path / "fi.xlsx"))
    assert (par, anio, total) == ("PRUEBA NORTE", 2026, 20000.0)       # el año del título, no el del objetivo
    assert len(filas) == 12                                             # 8 obras + seguridad, 2 gastos, prioritarios
    assert filas[1]["obra"] == "Adoquinado de la calle A" and filas[1]["sector"] == "INFRAESTRUCTURA"
    assert filas[1]["valor"] == 3000 and filas[1]["barrio"] == "BARRIO DOS"
    gastos = [f for f in filas if f["seccion"].startswith("6%")]
    assert [f["barrio"] for f in gastos] == ["CONSEJOS URBANOS"] * 2   # el barrio sigue en las filas de abajo
    assert not any("TOTAL" in f["obra"].upper() or "TOTAL" in f["sector"].upper() for f in filas)
    _p, _a, _t, viejas = lectura.leer_fi(ficticio.libro_fi(tmp_path / "viejo.xlsx", viejo=True))
    assert len(viejas) == 8 and viejas[0]["obra"] == "Construcción de casa comunal" and viejas[0]["valor"] == 1000


def test_clasificar_obras_del_fi_por_area_y_responsable(tmp_path):
    from app import clasificar, ficticio
    r = clasificar.clasificar_fi(ficticio.libro_fi(tmp_path / "fi.xlsx"))
    area = {f["obra"]: (f["categoria"], f["responsable"], f["distinto"]) for f in r["filas"]}
    assert area["Adoquinado de la calle A"] == ("VIALIDAD", "OOPP", True)          # el FI decía infraestructura
    assert area["Alcantarillado para el barrio"][:2] == ("ALCANTARILLADO", "EMAPA")
    assert area["Colocación de tubo en callejón, acequia seca"][:2] == ("ALCANTARILLADO", "EMAPA")
    assert area["Adquisición de laptop"][:2] == ("EQUIPOS TECNOLOGICOS", "TICS")
    assert area["Agua potable para el barrio"] == ("AGUA POTABLE", "EMAPA", False)
    assert area["Construcción de casa comunal"] == ("INFRAESTRUCTURA", "OOPP", False)
    assert area["Adquisición de carpas y sillas"][0] == "MUEBLES, EQUIPOS DE AMPLIFICACIÓN"
    assert area["Proyecto de reforestación con guardabosques"][:2] == ("PROYECTO AMBIENTAL", "D. AMBIENTE")
    assert area["Aporte al plan de seguridad de la parroquia"][0] == "SEGURIDAD"
    assert area["Pago de asistente administrativo"][0] == "MATERIALES ASEO, OFICINA"
    assert area['"PROYECTO DE PRUEBA PARA ADULTOS MAYORES"'][0] == "GAP"
    assert r["catalogo_del_fi"] and r["por_responsable"]["EMAPA"] == 3600       # 2000 + 700 + 900
    assert clasificar.clasificar("Adquisición de terreno para construcción de casa comunal",
                                 aprendidas={})["categoria"] == "ADQUISICION DE TERRENOS"
    assert clasificar.clasificar("Cosa rara sin pistas", aprendidas={})["confianza"] == "baja"


def test_clasificar_aprende_las_correcciones(tmp_path, datos):
    from app import clasificar, ficticio, nucleo, servidor
    fi = ficticio.libro_fi(tmp_path / "fi.xlsx")
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"], [fi])
    assert p.fi_clasificado and any(f["barrio_fi"] == "BARRIO UNO" and f["fila_matriz"] == 5 for f in p.fi)
    e = servidor.Estado()
    e.poner(p)
    v = e.version
    e.corregir_area("Adquisición de carpas y sillas", "PROYECTO CULTURAL")
    assert e.version == v + 1
    f = next(x for x in e.datos["fi_clasificado"][0]["filas"] if x["obra"] == "Adquisición de carpas y sillas")
    assert (f["categoria"], f["responsable"], f["confianza"]) == ("PROYECTO CULTURAL", "D. CULTURA", "alta")
    assert clasificar.ruta_aprendido().exists()                         # en Documentos, no en el repo
    assert clasificar.clasificar("ADQUISICION DE CARPAS Y SILLAS")["categoria"] == "PROYECTO CULTURAL"
    assert ["PROYECTO CULTURAL", "D. CULTURA"] in e.datos["areas"]


def test_exportar_hoja_fi_clasificado(tmp_path, datos):
    from app import clasificar, ficticio, nucleo
    fi = ficticio.libro_fi(tmp_path / "fi.xlsx")
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"], [fi])
    wb = openpyxl.load_workbook(nucleo.exportar(p, tmp_path / "salida" / "copia.xlsx"))
    assert "FI CLASIFICADO" in wb.sheetnames and "FI VS MATRIZ" in wb.sheetnames
    ws = wb["FI CLASIFICADO"]
    textos = {c.value for fila in ws.iter_rows() for c in fila if isinstance(c.value, str)}
    assert {"VIALIDAD", "EMAPA", "TICS", "TOTAL"} <= textos
    suelto = openpyxl.load_workbook(clasificar.exportar(fi, tmp_path / "salida" / "fi_clasificado.xlsx"))
    assert suelto.sheetnames == ["Sheet", "FI CLASIFICADO"]             # el FI tal cual + la hoja nueva


# ------------------------------------------------------------------ pagos reales (reporte de SmartGob)
def _reporte_smartgob(ruta, anio=2026, hasta="2026/12/15"):
    """Reporte de auxiliares de egresos FICTICIO con la misma forma que el de SmartGob."""
    cab = [None, "Fecha", None, "Código de Documento", "Información Planificación", None, None, "Beneficiario",
           None, None, "RUC/CI Beneficiario", None, "Descripción", None, None, "Partida", None, None, None, None,
           "Asignación Inicial", "Asignación Codificada", "Certificado", None, "Compromiso", "Devengado", "Pagado",
           "Saldo Certificado", "Saldo Devengado"]

    def fila(fecha, doc, plan="", benef="", ruc="", desc="", cert=0.0, cmp_=0.0, dev=0.0, pag=0.0):
        r = [None] * len(cab)
        r[1], r[3], r[4], r[7], r[10], r[12] = fecha, doc, plan, benef, ruc, desc
        r[22], r[24], r[25], r[26] = cert, cmp_, dev, pag
        return r

    def marca(texto):
        r = [None] * len(cab)
        r[1] = texto
        return r

    filas = [[None] * 6 + ["REPORTE AUXILIAR PRESUPUESTARIO DE EGRESOS POR CERTIFICACIÓN Y POR COMPROMISO"],
             [None] * 8 + ["Desde:", f"{anio}/01/01", None, "Hasta:", None, hasta],
             [None, "Partida: ", None, None, "F211.312.000.730605.901 - PRESUPUESTO PARTICIPATIVO PARROQUIA LOMA "
              "VERDE"], cab,
             marca(f"CERTIFICACIÓN: 0000001-{anio}"),
             fila(f"{anio}-02-01", f"0000001-{anio}", "AH/ 001 CONSTRUCCION DE CANCHA FICTICIA", desc="ACTUALIZACION "
                  "DE CERTIFICACION NO.5 (2025) CONTRATO NO. DA-UEC-2025-901", cert=10000.0),
             marca(f"COMPROMISO: 0000011-{anio}"),
             fila(f"{anio}-02-02", f"0000011-{anio}", "AH/ 001 CONSTRUCCION DE CANCHA FICTICIA", "CONSTRUCTORA UNO",
                  "0999999999001", "PAGO.- CONTRATO NO. DA-UEC-2025-901 CANCHA", cmp_=10000.0),
             fila(f"{anio}-03-01", f"001-001-000000001\nCP:0000001-{anio}\nCMP:0000011-{anio}", benef="CONSTRUCTORA UNO",
                  ruc="0999999999001", desc="FACTURA 1 PLANILLA 2", dev=4000.0),
             fila(f"{anio}-03-05", f"CE00000001\nCP:0000001-{anio}\nCMP:0000011-{anio}", benef="CONSTRUCTORA UNO",
                  ruc="0999999999001", desc="PAGO PLANILLA 2", pag=3900.0),
             fila(f"{anio}-03-05", f"CD00000001\nCP:0000001-{anio}\nCMP:0000011-{anio}", benef="CONSTRUCTORA UNO",
                  ruc="0999999999001", desc="1760013210001.- SERVICIO DE RENTAS INTERNAS.- RETENCIONES", pag=100.0),
             fila(f"{anio}-05-01", f"001-001-000000002\nCP:0000001-{anio}\nCMP:0000011-{anio}", benef="CONSTRUCTORA UNO",
                  ruc="0999999999001", desc="FACTURA 2 PLANILLA 3", dev=2500.0),
             marca(f"CERTIFICACIÓN: 0000002-{anio}"),
             fila(f"{anio}-06-01", f"0000002-{anio}", "AH/ 002 ALCANTARILLADO FICTICIO", cert=5000.0),
             marca("Total por PARTIDA:")]
    filas[-1][22], filas[-1][24], filas[-1][25], filas[-1][26] = 15000.0, 10000.0, 6500.0, 4000.0
    filas.append(marca("Total GENERAL:"))           # como el reporte real: al final, el total de todo
    filas[-1][22], filas[-1][24], filas[-1][25], filas[-1][26] = 15000.0, 10000.0, 6500.0, 4000.0
    wb = openpyxl.Workbook()
    for r in filas:
        wb.active.append(r)
    wb.save(ruta)
    return ruta


def test_pagos_smartgob_lee_estado_real(tmp_path):
    from app import pagos_smartgob as P
    rep = P.leer_reporte(_reporte_smartgob(tmp_path / "aux 2026.xlsx"))
    assert (rep.anio, rep.desde, rep.hasta) == (2026, "2026-01-01", "2026-12-15")
    assert rep.avisos == []                       # cuadra con el «Total por PARTIDA»
    obra, sin_cmp = rep.compromisos
    assert obra.parroquia == "LOMA VERDE" and obra.contrato == "DA-UEC-2025-901" and obra.viene_de == "2025"
    assert (obra.comprometido, obra.devengado, obra.pagado) == (10000.0, 6500.0, 4000.0)
    assert (obra.planillas, obra.pagos) == (2, 1)     # la retención al SRI no cuenta como otro pago
    assert obra.sin_pagar == 2500.0 and obra.por_pagar == 6000.0
    assert obra.estado[0].startswith("En trámite de pago") and obra.estado[1] == "revisar"
    assert sin_cmp.compromiso == "" and sin_cmp.estado[0].startswith("Solo certificado")


def _proy_loma_verde(contrato="DA-UEC-2025-901", obra="Construcción de cancha ficticia", parroquia="LOMA VERDE"):
    """Lo mínimo de las matrices 1 y 2 para cruzar con el reporte ficticio."""
    from types import SimpleNamespace
    o = SimpleNamespace(parroquia=parroquia, obra=obra)
    return SimpleNamespace(obras=[o], filas=[{"parroquia": parroquia, "obra": obra, "contrato": contrato,
                                              "convenio": ""}], ruta_contratos=None)


def test_pagos_smartgob_excel_por_parroquia_y_arrastres(tmp_path):
    from app import pagos_smartgob as P
    a = _reporte_smartgob(tmp_path / "aux 2026.xlsx")
    b = _reporte_smartgob(tmp_path / "aux 2025.xlsx", anio=2025, hasta="2025/12/31")
    ruta = P.armar_excel([str(a), str(b)], tmp_path / "Exportados", _proy_loma_verde())
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames[0] == "LOMA VERDE" and wb.sheetnames[-1] == "ARRASTRES"
    assert "NO CUADRA" in wb.sheetnames            # el alcantarillado no está en la matriz
    ws = wb["ARRASTRES"]
    cab = [c.value for c in ws[5]]
    assert cab[0] == "Parroquia" and cab[1] == "2020" and cab[7].startswith("2026")
    fila = [c.value for c in ws[6]]
    assert fila[0] == "LOMA VERDE" and fila[6] == 6000.0 and fila[7] == 6000.0   # 2025 y 2026
    assert fila[1] is None and ws.cell(6, 2).fill.fgColor.rgb.endswith("FFF6E0")  # 2020 sin reporte: a mano
    with pytest.raises(RuntimeError, match="SmartGob"):
        otro = tmp_path / "otro.xlsx"
        openpyxl.Workbook().save(otro)
        P.armar_excel([str(otro)], tmp_path / "Exportados", _proy_loma_verde())


# ------------------------------------------------------------------ novedades de las fuentes
def test_novedades_se_eligen_y_se_agregan_al_exportar(tmp_path, datos):
    from app import novedades as N
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_smartgob(tmp_path / "aux 2026.xlsx")
    wb = openpyxl.load_workbook(rep)                       # el reporte ficticio habla del contrato de la matriz
    for fila in wb.active.iter_rows():
        for c in fila:
            if isinstance(c.value, str):
                c.value = c.value.replace("DA-UEC-2025-901", "DA-UEC-2099-001")
    wb.save(rep)
    novs = N.calcular(p, [str(rep)])
    sg = [n for n in novs if n.fuente == "SmartGob"]
    assert sg and "DA-UEC-2099-001" in sg[0].texto and "pagado $ 4,000.00 de $ 10,000.00" in sg[0].texto
    assert all(not n.decision for n in novs) and N.nuevas(novs) == novs
    N.guardar_decisiones({sg[0].clave: "si"} | {n.clave: "no" for n in novs if n is not sg[0]})
    novs = N.calcular(p, [str(rep)])
    assert N.nuevas(novs) == []                            # ya decididas: no salen como nuevas
    [hecho] = nucleo.exportar_todo(p, tmp_path / "Exportados", novs)[:1]
    out = openpyxl.load_workbook(hecho)
    o = next(o for o in p.obras if o.id == sg[0].obra_id)
    celda = out[o.hoja].cell(o.fila, o.col_obs[sg[0].anio])
    assert sg[0].texto in celda.value and celda.fill.fgColor.rgb.endswith(N.AGREGADO)
    assert "NOVEDADES AGREGADAS" in out.sheetnames
    original = openpyxl.load_workbook(datos["parroquias"])                    # el original no se toca
    assert sg[0].texto not in str(original[o.hoja].cell(o.fila, o.col_obs[sg[0].anio]).value)


def test_ventana_novedades_guarda_la_eleccion(datos, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QDialog
    app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import novedades as N
    from app import nucleo, ventana
    w = ventana.Ventana()
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda *a, **k: None)
    monkeypatch.setattr(ventana.Ventana, "pregunta", lambda *a, **k: False)
    w.mostrar(p)
    nov = N.Novedad("clave-prueba", p.obras[0].id, p.obras[0].parroquia, p.obras[0].hoja, p.obras[0].fila, 2025,
                    p.obras[0].obra, "SERCOP", "SERCOP ficticio: adjudicado")
    monkeypatch.setattr(QDialog, "exec", lambda self: QDialog.Accepted)
    w._mostrar_novedades([nov])
    assert N.leer_decisiones()["clave-prueba"]["decision"] == "si"
    w.close()


def test_smartgob_borra_el_excel_que_no_sirve_y_junta_las_partes(tmp_path):
    from app import pagos_smartgob as P
    from app import smartgob
    bueno = _reporte_smartgob(tmp_path / "Auxiliares egresos PP 2026 parte 01.xlsx")
    vacio = tmp_path / "Auxiliares egresos PP 2026 parte 02.xlsx"
    openpyxl.Workbook().save(vacio)
    roto = tmp_path / "Auxiliares egresos PP 2026 parte 03.xlsx"
    roto.write_bytes(b"no es un excel")
    assert smartgob.sirve(bueno) and not smartgob.sirve(vacio) and not smartgob.sirve(roto)
    assert smartgob.POR_VEZ == 5
    reps = P.leer_varios([str(bueno), str(roto), str(tmp_path / "ya borrado.xlsx")])
    assert sum(len(r.compromisos) for r in reps) == 2 and any("no se pudo leer" in a for r in reps for a in r.avisos)


def test_smartgob_reconoce_el_tipo_de_reporte():
    from app import smartgob as S
    assert S.es_el_reporte("Reporte de Auxiliares de Egresos por Certificaciones y Compromisos")
    assert S.es_el_reporte("REPORTE DE AUXILIARES DE EGRESOS POR CERTIFICACIONES Y POR COMPROMISOS")
    assert S.es_el_reporte("Reporte auxiliar presupuestario de egresos por certificación y por compromiso")
    assert not S.es_el_reporte("Reporte de auxiliares de ingresos")
    assert not S.es_el_reporte("Cédula presupuestaria de egresos")
    assert S.AJUSTES["funcion"] == "SERVICIOS COMUNALES" and S.AJUSTES["programa"] == "OBRAS PUBLICAS"


def test_smartgob_entiende_listas_de_primefaces_y_no_recorre_menus():
    """SmartGob es PrimeFaces 11: las listas son .ui-selectonemenu / .ui-selectcheckboxmenu con el <select> o las
    casillas escondidos. Se leen y eligen con el widget, sin abrir listas ni recorrer los menús (3.14)."""
    import inspect
    from app import smartgob as S
    for pieza in (".ui-selectonemenu", ".ui-selectcheckboxmenu", "M.pfOpciones", "M.pfElegir", "M.pfMarcar",
                  "M.ocupado", "M.enlace", "M.pfCargar"):
        assert pieza in S.JS
    assert "M.menu" not in S.JS and "menu(" not in inspect.getsource(S.Recorrido.abrir_reportes)
    assert "data-mppi" not in inspect.getsource(S.Recorrido)


def test_smartgob_baja_todas_las_partidas(tmp_path, monkeypatch):
    """David 17/12: todas las partidas de la lista, no solo las que dicen «presupuesto participativo»."""
    from app import smartgob as S
    assert S.AJUSTES["partidas"] == ""
    monkeypatch.setattr(S.rutas, "carpeta_datos", lambda: tmp_path)
    (tmp_path / "smartgob.json").write_text('{"partidas": "PRESUPUESTO PARTICIPATIVO"}', encoding="utf-8")
    assert S.leer_ajustes()["partidas"] == ""
    assert S._de_relleno("SELECCIONE...") and S._de_relleno("PARTIDAS") and not S._de_relleno("7.5.01.05 OBRA")


def test_smartgob_sigue_donde_se_quedo(tmp_path):
    """David 17/12: los Excel ya bajados no se vuelven a bajar; si se cortó, sigue con las partidas que faltan."""
    import json
    from app import smartgob as S
    a = _reporte_smartgob(tmp_path / "Auxiliares egresos PP 2026 parte 01.xlsx")
    a.with_suffix(".txt").write_text("P1\nP2", encoding="utf-8")
    _reporte_smartgob(tmp_path / "Auxiliares egresos PP 2026 parte 02.xlsx")      # sin .txt: no cuenta
    r = S.ya_bajado(tmp_path, "2026")
    assert r["cubiertas"] == {"P1", "P2"} and r["ultima"] == 2 and not r["completo"] and len(r["archivos"]) == 1
    (tmp_path / "Partidas 2026.json").write_text(json.dumps(["P1", "P2"]), encoding="utf-8")
    assert S.ya_bajado(tmp_path, "2026")["completo"]
    assert not S.ya_bajado(tmp_path, "2025")["completo"]


def test_smartgob_excel_sin_movimientos_cuenta_como_bajado(tmp_path):
    """David 22/12: en «sin datos» solo cuenta el reporte que de verdad no tiene movimientos. Uno que no se pudo leer
    se aparta (no se borra) y esas partidas se vuelven a pedir (antes contaba como bajado para siempre)."""
    import json
    from app import smartgob as S
    v = S.carpeta_sin_datos(tmp_path) / "Auxiliares egresos PP 2025 parte 03.xlsx"
    v.write_bytes(b"no es un excel")
    v.with_suffix(".txt").write_text("P9", encoding="utf-8")
    (tmp_path / "Partidas 2025.json").write_text(json.dumps(["P9", "P8"]), encoding="utf-8")
    r = S.ya_bajado(tmp_path, "2025")
    assert not r["completo"] and r["cubiertas"] == set() and r["ultima"] == 3
    assert not v.exists() and (S.carpeta_apartados(tmp_path) / v.name).exists()        # apartado, no borrado
    # un reporte entero sin movimientos (solo títulos y «Total GENERAL» en cero) sí cuenta
    cab = [None, "Fecha", None, "Código de Documento", "Información Planificación"]
    wb = openpyxl.Workbook()
    for f in ([None] * 8 + ["Desde:", "2025/01/01", None, "Hasta:", None, "2025/12/31"], cab,
              [None, "Total GENERAL:"] + [0.0] * 26):
        wb.active.append(f)
    vacio = S.carpeta_sin_datos(tmp_path) / "Auxiliares egresos PP 2025 parte 04.xlsx"
    wb.save(vacio)
    vacio.with_suffix(".txt").write_text("P8", encoding="utf-8")
    assert S.revisar_excel(vacio, "2025")[0] == "sin_movimientos"
    assert S.ya_bajado(tmp_path, "2025")["cubiertas"] == {"P8"}


# ------------------------------------------------------------------ Excel 3: obra por obra (David 18/12)
def _reporte_obras(ruta, anio, items):
    """items: (certificación, información planificación, descripción del compromiso, monto, pagado)."""
    cab = [None, "Fecha", None, "Código de Documento", "Información Planificación", None, None, "Beneficiario",
           None, None, "RUC/CI Beneficiario", None, "Descripción", None, None, "Partida", None, None, None, None,
           "Asignación Inicial", "Asignación Codificada", "Certificado", None, "Compromiso", "Devengado", "Pagado",
           "Saldo Certificado", "Saldo Devengado"]

    def fila(doc, plan="", desc="", cert=0.0, cmp_=0.0, dev=0.0, pag=0.0):
        r = [None] * len(cab)
        r[1], r[3], r[4], r[7], r[10], r[12] = f"{anio}-03-01", doc, plan, "CONTRATISTA", "0999999999001", desc
        r[22], r[24], r[25], r[26] = cert, cmp_, dev, pag
        return r

    def marca(t):
        r = [None] * len(cab)
        r[1] = t
        return r
    filas = [[None] * 6 + ["REPORTE AUXILIAR PRESUPUESTARIO DE EGRESOS POR CERTIFICACIÓN Y POR COMPROMISO"],
             [None] * 8 + ["Desde:", f"{anio}/01/01", None, "Hasta:", None, f"{anio}/12/15"],
             [None, "Partida: ", None, None, "F211.312.000.730605.901 - PRESUPUESTO PARTICIPATIVO PARROQUIA PRUEBA "
              "NORTE"], cab]
    tot = [0.0, 0.0, 0.0, 0.0]
    for k, (cert, plan, desc, monto, pag) in enumerate(items, 1):
        filas += [marca(f"CERTIFICACIÓN: {cert}-{anio}"), fila(f"{cert}-{anio}", plan, cert=monto),
                  marca(f"COMPROMISO: {k:07d}-{anio}"), fila(f"{k:07d}-{anio}", plan, desc, cmp_=monto)]
        if pag:
            filas += [fila(f"001-001-{k:09d}\nCP:{cert}-{anio}\nCMP:{k:07d}-{anio}", desc="PLANILLA", dev=pag),
                      fila(f"CE{k:08d}\nCP:{cert}-{anio}\nCMP:{k:07d}-{anio}", desc="PAGO PLANILLA", pag=pag)]
        tot = [tot[0] + monto, tot[1] + monto, tot[2] + pag, tot[3] + pag]
    filas.append(marca("Total por PARTIDA:"))
    filas[-1][22], filas[-1][24], filas[-1][25], filas[-1][26] = tot
    filas.append(marca("Total GENERAL:"))
    filas[-1][22], filas[-1][24], filas[-1][25], filas[-1][26] = tot
    wb = openpyxl.Workbook()
    for r in filas:
        wb.active.append(r)
    wb.save(ruta)
    return str(ruta)


def test_excel3_quita_solo_obras_todo_pagadas_y_no_rompe_totales(tmp_path, datos):
    from app import excel3, nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0),   # obra 1: pagada
        ("0000002", "AH/ 002 CUBIERTA DE CANCHA BARRIO TRES", "CUBIERTA", 500.0, 300.0)])         # obra 3: falta
    estados = {e.obra.numero: e for e in excel3.evaluar_todas(p, [rep])}
    assert estados["1"].estado == excel3.PAGADA and estados["1"].como == "contrato escrito en la matriz"
    assert estados["3"].estado == excel3.FALTA and estados["3"].como == "barrio y nombre de la obra"
    assert "faltan $ 200.00" in estados["3"].detalle
    assert estados["2"].estado == excel3.NO_ESTA

    ruta = excel3.armar(p, [rep], tmp_path / "Exportados")
    original = openpyxl.load_workbook(datos["parroquias"])
    wb = openpyxl.load_workbook(ruta)
    assert ruta.name.startswith("EXCEL 3 - OBRAS POR PAGAR")
    assert wb.sheetnames == original.sheetnames + ["CAMBIOS MATRIZ PP", "QUITADAS (pagadas)", "CUADROS RESUMEN",
                                                   "ESTADO DE PAGO"]
    assert wb["PRUEBA NORTE"]["E8"].value == "=E7"               # TOTAL GENERAL estaba escrito: ahora fórmula
    assert "ESCRITO a mano" in wb["PRUEBA NORTE"]["E8"].comment.text
    textos_r = [c.value for f in wb["CUADROS RESUMEN"].iter_rows() for c in f]
    assert "PRUEBA NORTE" in textos_r and any(str(t).startswith("Por pagar al cierre") for t in textos_r)
    ws = wb["PRUEBA NORTE"]
    assert [ws.cell(r, 2).value for r in (5, 6)] == ["BARRIO DOS", "BARRIO TRES"]   # la obra 1 se quitó
    assert ws["K5"].value == "=E5+G5+I5"                                              # fórmulas corridas
    assert ws["E7"].value == "=SUM(E5:E6)"                                            # total sin la obra pagada
    assert ws["A2"].value == original["PRUEBA NORTE"]["A2"].value
    assert ws.cell(5, 1).font.b == original["PRUEBA NORTE"].cell(6, 1).font.b
    q = wb["QUITADAS (pagadas)"]
    textos = [c.value for f in q.iter_rows() for c in f]
    assert "Construcción de casa comunal" in textos and "Cubierta de cancha" not in textos
    assert openpyxl.load_workbook(datos["parroquias"])["PRUEBA NORTE"]["B5"].value == "BARRIO UNO"  # original igual


def test_excel3_valor_en_anio_mas_nuevo_no_se_quita(tmp_path, datos):
    from app import excel3, nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2024.xlsx", 2024, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 1000.0, 1000.0)])
    e = next(x for x in excel3.evaluar_todas(p, [rep]) if x.obra.numero == "1")
    assert e.estado == excel3.FALTA and "2025" in e.detalle          # la matriz tiene valor en 2025


def _hoja_dice_solo_a1(ruta):
    """Como los Excel que entrega SmartGob: por dentro dicen que la hoja mide solo «A1»."""
    import re
    import zipfile
    datos = {i.filename: zipfile.ZipFile(ruta).read(i.filename) for i in zipfile.ZipFile(ruta).infolist()}
    with zipfile.ZipFile(ruta, "w") as z:
        for nombre, d in datos.items():
            if nombre.endswith("sheet1.xml"):
                d = re.sub(rb'<dimension ref="[^"]*"/>', b'<dimension ref="A1"/>', d)
            z.writestr(nombre, d)
    return ruta


def test_pagos_smartgob_lee_excel_que_dice_medir_solo_a1(tmp_path):
    """David 17/12: con los Excel recién bajados salía «no encontré certificaciones ni compromisos»."""
    from app import pagos_smartgob as P
    from app import smartgob as S
    ruta = _hoja_dice_solo_a1(_reporte_smartgob(tmp_path / "Auxiliares egresos PP 2025 parte 01.xlsx", 2025, "2025/12/31"))
    rep = P.leer_reporte(ruta)
    assert rep.anio == 2025 and len(rep.compromisos) == 2 and rep.avisos == []
    assert S.sirve(ruta)
    assert P.armar_excel([str(ruta)], tmp_path / "salida", _proy_loma_verde()).exists()


def test_pagos_smartgob_lee_pagina_web_guardada_como_xls(tmp_path):
    from app import pagos_smartgob as P
    import openpyxl
    origen = _reporte_smartgob(tmp_path / "x.xlsx")
    filas = [list(r) for r in openpyxl.load_workbook(origen).active.iter_rows(values_only=True)]
    html = "<html><body><table>" + "".join(
        "<tr>" + "".join(f"<td>{'' if v is None else v}</td>" for v in f) + "</tr>" for f in filas) + "</table></body></html>"
    ruta = tmp_path / "aux 2026.xls"
    ruta.write_text(html, encoding="utf-8")
    rep = P.leer_reporte(ruta)
    assert len(rep.compromisos) == 2 and rep.compromisos[0].pagado == 4000.0


def test_smartgob_excel_que_ahora_se_lee_sale_de_sin_datos(tmp_path):
    """David 17/12: estaban todos en la carpeta y decía «no se bajó ningún Excel»."""
    from app import smartgob as S
    v = _reporte_smartgob(S.carpeta_sin_datos(tmp_path) / "Auxiliares egresos PP 2026 parte 01.xlsx")
    v.with_suffix(".txt").write_text("P1", encoding="utf-8")
    r = S.ya_bajado(tmp_path, "2026")
    assert r["archivos"] == [tmp_path / v.name] and (tmp_path / v.name).exists() and not v.exists()
    assert (tmp_path / "Auxiliares egresos PP 2026 parte 01.txt").exists()


def test_pagos_smartgob_dice_por_que_no_leyo(tmp_path):
    import pytest
    from app import pagos_smartgob as P
    malo = tmp_path / "malo.xlsx"
    malo.write_bytes(b"no es un excel")
    with pytest.raises(RuntimeError, match="no es un Excel"):
        P.armar_excel([str(malo)], tmp_path / "salida", _proy_loma_verde())


def test_pagos_smartgob_solo_trae_lo_que_cuadra_con_sus_matrices(tmp_path):
    """David 17/12: los Excel están interconectados; el de pagos no coge información a lo loco."""
    from app import pagos_smartgob as P
    rep = P.leer_reporte(_reporte_smartgob(tmp_path / "aux 2026.xlsx"))
    obra, sin_cmp = rep.compromisos
    # contrato en su matriz y en esa parroquia: entra; la otra obra no está en la matriz: no cuadra
    dentro, fuera = P.cruzar(rep.compromisos, P.matrices_de(_proy_loma_verde()))
    assert [c for c, _o in dentro["LOMA VERDE"]] == [obra] and dentro["LOMA VERDE"][0][1] == ["Construcción de cancha ficticia"]
    assert fuera[0][0] is sin_cmp and "no aparece en la matriz" in fuera[0][2]
    # sin contrato, pero la obra se llama igual en la matriz: entra
    dentro, fuera = P.cruzar([sin_cmp], P.matrices_de(_proy_loma_verde(obra="Alcantarillado ficticio del barrio")))
    assert dentro and not fuera
    # el contrato está en sus matrices pero en otra parroquia: no cuadra y dice dónde está
    m = P.matrices_de(_proy_loma_verde())
    m.codigos = {"OTRA": {"DA-UEC-2025-901"}}
    _d, fuera = P.cruzar([obra], m)
    assert "en OTRA, no en LOMA VERDE" in fuera[0][2]
    # la parroquia no está en su matriz
    _d, fuera = P.cruzar([obra], P.matrices_de(_proy_loma_verde(parroquia="CERRO ALTO")))
    assert "parroquia no está" in fuera[0][2]
    # nada cuadra: no arma un Excel con información suelta
    with pytest.raises(RuntimeError, match="Nada de lo que trae SmartGob cuadra"):
        P.armar_excel([str(rep.ruta)], tmp_path / "salida", _proy_loma_verde(contrato="DA-UEC-2099-999",
                                                                              obra="Riego", parroquia="CERRO ALTO"))


def test_pagos_smartgob_cruza_con_la_matriz_de_verdad(tmp_path, datos):
    """Con las matrices ficticias completas (1 y 2) leídas por el programa."""
    from app import nucleo
    from app import pagos_smartgob as P
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_smartgob(tmp_path / "aux 2026.xlsx")
    wb = openpyxl.load_workbook(rep)
    for fila in wb.active.iter_rows():
        for c in fila:
            if isinstance(c.value, str):
                c.value = c.value.replace("DA-UEC-2025-901", "DA-UEC-2099-001").replace("LOMA VERDE", "PRUEBA NORTE")
    wb.save(rep)
    out = openpyxl.load_workbook(P.armar_excel([str(rep)], tmp_path / "salida", p))
    assert out.sheetnames[0] == "PRUEBA NORTE" and "NO CUADRA" in out.sheetnames


def test_pagos_para_el_tablero_solo_lo_que_cuadra(tmp_path):
    """La página «Pagos»: por año, solo lo que cuadra, partido en pagado + en trámite + falta planillar."""
    from app import pagos_smartgob as P
    proy = _proy_loma_verde()
    proy.obras[0].id = "LOMAVERDE-F010"
    a = _reporte_smartgob(tmp_path / "aux 2026.xlsx")
    d = P.pagos_web(proy, [str(a)])
    assert d["hay"] and d["anios"] == [2026] and d["hasta"] == {"2026": "2026-12-15"}
    (x,) = d["items"]                                   # el alcantarillado (no cuadra) no viene
    assert x["parroquia"] == "LOMA VERDE" and x["obras"] == ["LOMAVERDE-F010"] and x["viene_de"] == "2025"
    assert (x["comprometido"], x["pagado"], x["en_tramite"], x["falta_planillar"]) == (10000.0, 4000.0, 2500.0, 3500.0)
    assert x["pagado"] + x["en_tramite"] + x["falta_planillar"] == x["comprometido"]
    assert d["no_cuadra"]["n"] == 1
    assert P.pagos_web(proy, [])["motivo"] == "sin_archivos"
    assert P.pagos_web(_proy_loma_verde(contrato="DA-UEC-2025-999", obra="Otra cosa"), [str(a)])["motivo"] == "nada_cuadra"


def test_servidor_entrega_pagos_y_avisa_si_cambian(datos, tmp_path):
    import urllib.request
    from app import nucleo, servidor
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_smartgob(tmp_path / "aux 2026.xlsx")
    wb = openpyxl.load_workbook(rep)
    for fila in wb.active.iter_rows():
        for c in fila:
            if isinstance(c.value, str):
                c.value = c.value.replace("DA-UEC-2025-901", "DA-UEC-2099-001").replace("LOMA VERDE", "PRUEBA NORTE")
    wb.save(rep)
    s = servidor.Servidor()
    elegidos: list = []
    s.estado.archivos_pagos = lambda: list(elegidos)
    try:
        base = f"http://127.0.0.1:{s.http.server_address[1]}"

        def pedir(ruta):
            req = urllib.request.Request(base + ruta, headers={"X-Clave": s.clave})
            with urllib.request.urlopen(req, timeout=10) as r:
                return json.loads(r.read())
        s.estado.poner(p)
        antes = pedir("/api/estado")["pagos"]
        assert pedir("/api/pagos")["motivo"] == "sin_archivos"
        elegidos.append(str(rep))
        assert pedir("/api/estado")["pagos"] != antes          # la página sabe que debe volver a pedirlos
        d = pedir("/api/pagos")
        assert d["hay"] and {x["parroquia"] for x in d["items"]} == {"PRUEBA NORTE"}
        assert all(x["obras"] for x in d["items"])               # enlazado con la obra de su matriz
        assert b"vistaPagos" in urllib.request.urlopen(base + "/app.js", timeout=10).read()
    finally:
        s.apagar()


# ------------------------------------------------------------------ años cerrados en PDF (David 18/12)
_PDF_2023 = """GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA
AUXILIAR PRESUPUESTARIO DE GASTOS POR COMPROMISO
Período: 01/01/2023 al 31/12/2023
Fecha Concepto Referencia Reformas Codificado Compromiso Compromiso Devengado Devengado Pago Pago Saldo por
Período Acumulado Período Acumulado Período Acumulado Devengar
Denominación: 00.00.F211.312.730605.099.10.A13|PRESUPUESTO PARTICIPATIVO PARROQUIA PRUEBA NORTE Asignación inicial: 1,000.00
28/02/2023 SERVICIO DE RENTAS INTERNAS DEL ECUADOR.- LIQUIDACION DE C EGRESO/2023/1006 0.00 9,000.00 0.00 0.00 0.00 0.00 20.00 20.00 0.00
OBLIGACIONES TRIBUTARIAS
COMPROMISO-000035
16/01/2023 CONTRATO NO. DA-UEC-2099-001 CONSTRUCCIÓN DE CASA TR-000136 0.00 9,000.00 3,000.00 3,000.00 0.00 0.00 0.00 20.00 3,000.00
COMUNAL BARRIO UNO
10/03/2023 CONTRATO NO. DA-UEC-2099-001 PLANILLA 7 COMP_FACT/2023/0690 0.00 9,000.00 0.00 3,000.00 2,500.00 2,500.00 0.00 20.00 500.00
06/03/2026 15:51 Página: 1/ 2 CYEPEZ
GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA
13/03/2023 CONTRATO NO. DA-UEC-2099-001 PAGO PLANILLA 7 Y C EGRESO/2023/0607 0.00 9,000.00 0.00 3,000.00 0.00 2,500.00 2,400.00 2,420.00 500.00
LIQUIDACIÓN DEL CONTRATO
COMPROMISO-000052
18/01/2023 CUBIERTA DE CANCHA BARRIO TRES TR-000190 0.00 9,000.00 500.00 3,500.00 0.00 2,500.00 0.00 2,420.00 1,000.00
06/03/2023 CUBIERTA DE CANCHA BARRIO TRES PLANILLA 1 COMP_FACT/2023/0666 0.00 9,000.00 0.00 3,500.00 300.00 2,800.00 0.00 2,420.00 700.00
07/03/2023 CUBIERTA DE CANCHA BARRIO TRES PLANILLA 1 C EGRESO/2023/0540 0.00 9,000.00 0.00 3,500.00 0.00 2,800.00 290.00 2,710.00 700.00
06/03/2026 15:51 Página: 2/ 2 CYEPEZ""".splitlines()


def test_auxiliar_pdf_de_anios_cerrados(tmp_path):
    from app import auxiliar_pdf as A
    rep = A.leer(tmp_path / "Auxiliar Gastos 2023.pdf", _PDF_2023)
    assert (rep.anio, rep.desde, rep.hasta) == (2023, "2023-01-01", "2023-12-31")
    assert rep.avisos == []                                    # cuadra con los acumulados de la partida
    casa, cancha = rep.compromisos
    assert casa.parroquia == "PRUEBA NORTE" and casa.contrato == "DA-UEC-2099-001"
    assert casa.compromiso == "000035-2023" and "COMUNAL BARRIO UNO" in casa.descripcion
    # David 22/12: no se inventa el pago; los 100 que faltan PUEDEN ser retenciones, pero quedan aparte
    assert (casa.comprometido, casa.devengado, casa.pagado) == (3000.0, 2500.0, 2400.0)
    assert casa.retencion_supuesta == 100.0 and not any(m["doc"] == "RETENCIONES" for m in casa.movimientos)
    assert "LIQUIDACIÓN" in casa.movimientos[-1]["descripcion"]      # el concepto sigue en la línea de abajo
    assert (cancha.comprometido, cancha.devengado, cancha.pagado, cancha.retencion_supuesta) == (500.0, 300.0, 290.0, 10.0)


def test_excel3_usa_pdf_y_contrato_liquidado_cuenta_como_pagado(tmp_path, datos):
    from app import excel3, nucleo
    from app import pagos_smartgob as P
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    pdf = tmp_path / "Auxiliar Gastos 2023.pdf"
    pdf.write_bytes(b"%PDF-1.4 ficticio")
    import app.auxiliar_pdf as A
    orig = A.lineas
    A.lineas = lambda ruta: _PDF_2023
    try:
        rep25 = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
            ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)])
        reps = P.leer_varios([str(pdf), rep25])
        assert {r.anio for r in reps} == {2023, 2025}
        estados = {e.obra.numero: e for e in excel3.evaluar_todas(p, [str(pdf), rep25])}
    finally:
        A.lineas = orig
    assert estados["1"].estado == excel3.PAGADA                   # 2025 todo pagado (y 2023 liquidado)
    assert estados["3"].estado == excel3.FALTA                    # cancha: 200 sin planillar, sin liquidación
    c = next(c for r in reps for c in r.compromisos if c.contrato == "DA-UEC-2099-001" and c.anio == 2023)
    assert not excel3._liquidado([c])                           # 100 sin pagar (retención sin confirmar)
    from app import uniones as U
    assert excel3._liquidado([c], {U.clave_retencion(c): {"respuesta": "si"}})   # usted confirmó la retención


def test_dos_reportes_del_mismo_anio_que_no_coinciden_se_avisan(tmp_path):
    from app import pagos_smartgob as P
    a = _reporte_obras(tmp_path / "a 2025.xlsx", 2025, [("0000001", "AH/ 001 X", "CONTRATO NO. DA-UEC-2099-001",
                                                           100.0, 100.0)])
    b = _reporte_obras(tmp_path / "b 2025.xlsx", 2025, [("0000001", "AH/ 001 X", "CONTRATO NO. DA-UEC-2099-001",
                                                           100.0, 60.0)])
    import os
    os.utime(b, (os.path.getmtime(a) + 10, os.path.getmtime(a) + 10))
    reps = P.leer_varios([a, b])
    avisos = [x for r in reps for x in r.avisos]
    assert any("NO coinciden" in x and "pagado" in x for x in avisos)
    c = P.leer_varios([a, a])
    assert not [x for r in c for x in r.avisos]


def test_reparar_totales_escritos_a_mano(tmp_path):
    from app import lectura, reparar
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRUEBA"
    ws.append(["PRESUPUESTO PARTICIPATIVO"])
    ws.append(["No.", "Barrio", "Obra", "SECTOR", 2025, "OBSERVACIONES", 2026, "OBSERVACIONES", "TOTAL"])
    ws.append([1, "BARRIO UNO", "Casa comunal", "X", 100, None, 50, None, 150])      # total de fila escrito
    ws.append([2, "BARRIO DOS", "Cancha", "X", 200, None, 0, None, "=E4+G4"])
    ws.append(["TOTAL OBRAS", None, None, None, 300, None, 60, None, None])          # 60 no cuadra (50)
    ws.append([None, None, "TOTAL GENERAL", None, 300, None, 50, None, None])
    wb.save(tmp_path / "m.xlsx")
    obras, _ = lectura.leer_parroquias(tmp_path / "m.xlsx")
    a = {x.celda: x for x in reparar.diagnosticar(tmp_path / "m.xlsx", obras)}
    assert a["I3"].tipo == "auto" and a["I3"].despues == "=E3+G3"
    assert a["E5"].tipo == "auto" and a["E5"].despues == "=SUM(E3:E4)"
    assert a["G5"].tipo == "decidir" and "60" in a["G5"].motivo and a["G5"].despues == "=SUM(G3:G4)"
    assert a["E6"].despues == "=E5" and a["G6"].despues == "=G5"
    assert "I4" not in a                                             # ya era fórmula


def test_total_general_que_deja_obras_sueltas_afuera(tmp_path):
    from app import lectura, reparar
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRUEBA"
    ws.append(["PRESUPUESTO PARTICIPATIVO"])
    ws.append(["OBRAS"])
    ws.append(["No.", "Barrio", "Obra", "SECTOR", 2025, "OBSERVACIONES", 2026, "OBSERVACIONES", "TOTAL"])
    ws.append([1, "BARRIO UNO", "Casa comunal", "X", 100, None, 50, None, "=E4+G4"])
    ws.append([2, "BARRIO DOS", "Cancha", "X", 200, None, 0, None, "=E5+G5"])
    ws.append(["TOTAL OBRAS", None, None, None, 300, None, "=SUM(G4:G5)"])          # escrito en E: se corrige
    ws.append([3, "PARROQUIA", "10% grupos prioritarios", "SOCIAL", 30, None, 0, None, "=E7+G7"])   # obra suelta
    ws.append(["PLANIFICACIÓN", None, None, "SECTOR", 2025, "OBSERVACIÓN", 2026, "OBSERVACIONES"])
    ws.append([4, "SAN GERÓNIMO", "Terreno", "PLANIF", 0, None, 0, None, "=E9+G9"])  # suelta, en 0
    ws.append([None, None, "TOTAL GENERAL", None, "=E6", None, "=G6+G7+G9"])
    wb.save(tmp_path / "m.xlsx")
    obras, _ = lectura.leer_parroquias(tmp_path / "m.xlsx")
    a = {x.celda: x for x in reparar.diagnosticar(tmp_path / "m.xlsx", obras)}
    assert a["E10"].tipo == "decidir" and a["E10"].despues == "=E6+E7+E9" and "30.00" in a["E10"].motivo
    assert "G10" not in a                                     # ya suma todo
    assert a["E6"].tipo == "auto" and a["E6"].despues == "=SUM(E4:E5)"

# ------------------------------------------------------------------ convenios de la página del Municipio
def test_convenios_codigo_y_parroquia():
    from app import convenios_web as CW
    assert CW.codigo_de("CONVENIO NRO. 176-PSM-2025 DE TRANSFERENCIA") == "176-PSM-2025"
    assert CW.codigo_de("CONVENIO 73-PS-2025, CONVENIO DE") == "073-PS-2025"
    assert CW.codigo_de("CONTRATO DA-UEC-2025-112") == ""
    assert CW.parroquia_en("GAD PARROQUIAL RURAL DE LA CAROLINA, PARA EL ADOQUINADO", ["LA CAROLINA", "LITA"]) == "LA CAROLINA"
    assert CW.parroquia_en("BARRIO SUR DE LA PARROQUIA SAN ANTONIO DEL CANTÓN IBARRA",
                           ["SAN ANTONIO", "SAN FRANCISCO"]) == "SAN ANTONIO"
    assert CW.fila_de({"tipo": " CONVENIO ", "titulo": "CONVENIO NRO. 1-PSM-2099\n X", "fecha": "05/03/2099"}) == {
        "anio": 2099, "fecha": "2099-03-05", "tipo": "CONVENIO", "titulo": "CONVENIO NRO. 1-PSM-2099 X",
        "codigo": "001-PSM-2099", "clave": ""}


def _convenios_prueba():
    def c(titulo, fecha="2099-04-10"):
        from app import convenios_web as CW
        return {**CW.fila_de({"titulo": titulo, "fecha": "/".join(reversed(fecha.split("-"))), "tipo": "TRANSFERENCIA"})}
    return {"bajado": "2099-12-01T10:00", "convenios": [
        c("CONVENIO NRO. 003-PSM-2099 DE TRANSFERENCIA DE RECURSOS ENTRE EL GAD MUNICIPAL DE SAN MIGUEL DE IBARRA Y EL "
          "GAD PARROQUIAL RURAL DE PRUEBA NORTE PARA OBRAS VARIAS"),
        c("CONVENIO NRO. 007-PS-2099 DE TRANSFERENCIA DE RECURSOS ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL "
          "DE SAN MIGUEL DE IBARRA Y EL GOBIERNO AUTÓNOMO DESCENTRALIZADO PARROQUIAL RURAL DE PRUEBA NORTE, PARA LA "
          "CUBIERTA DE LA CANCHA DEL BARRIO TRES"),
        c("CONVENIO NRO. 009-PSM-2099 PARA LA ORGANIZACIÓN DE LAS FIESTAS PATRONALES DE LA PARROQUIA PRUEBA NORTE"),
        c("CONVENIO DE COOPERACIÓN CON EL CLUB DEPORTIVO FICTICIO")]}


def test_convenios_dicen_que_es_cada_uno(datos, tmp_path):
    """Flujo de David: FI -> convenios -> SERCOP -> SmartGob. Lo que no está en sus matrices no es del PP."""
    from app import convenios_web as CW
    from app import novedades, nucleo
    from app import pagos_smartgob as P
    wb = openpyxl.load_workbook(datos["parroquias"])
    wb["PRUEBA NORTE"]["F5"] = "DA-UEC-2099-001 CONSORCIO FICTICIO ACTA PROVISIONAL CONVENIO 003-PSM-2099"
    wb.save(datos["parroquias"])
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    p.no_en_matriz.append({"proceso": "MCO-GADM-IBARRA-2099-009", "fecha": "2099-05-01", "tipo": "Menor Cuantía",
                           "descripcion": "CUBIERTA PARA LA CANCHA DEL BARRIO TRES PRUEBA NORTE", "monto": 900.0,
                           "proveedor": "", "pista": ""})
    nucleo.aplicar_convenios(p, _convenios_prueba())
    por = {c["codigo"]: c for c in p.convenios_web}
    assert set(por) == {"003-PSM-2099", "007-PS-2099", "009-PSM-2099"}      # el del club no es de sus parroquias
    assert por["003-PSM-2099"]["es_pp"] and por["003-PSM-2099"]["relacion"].startswith("Está en su matriz")
    assert por["007-PS-2099"]["es_pp"] and por["007-PS-2099"]["obras"] == ["Cubierta de cancha"]
    assert not por["009-PSM-2099"]["es_pp"]                                   # fiestas: no es del PP
    sercop = next(x for x in p.no_en_matriz if x["proceso"] == "MCO-GADM-IBARRA-2099-009")
    assert sercop["convenio"] == "007-PS-2099" and "007-PS-2099" in sercop["pista"]
    m = P.matrices_de(p)                                                      # SmartGob ya reconoce el convenio
    from app import uniones as U
    assert "007-PS-2099" in m.codigos["PRUEBA NORTE"] and U.normalizar("7-PS-2099") == "007-PS-2099"   # sin ceros
    assert "009-PSM-2099" not in m.codigos["PRUEBA NORTE"]
    n = [x for x in novedades.desde_convenios(p)]
    assert len(n) == 1 and n[0].texto == "Convenio 007-PS-2099 del 10/04/2099 (página del Municipio)"
    assert n[0].fila == 7 and n[0].anio == 2026          # el último año de la matriz hasta el del convenio
    ruta = CW.excel(p.convenios_web, tmp_path / "Exportados", _convenios_prueba())
    ws = openpyxl.load_workbook(ruta)["CONVENIOS PP"]
    textos = [c.value for f in ws.iter_rows() for c in f if c.value]
    assert "009-PSM-2099" in textos and "007-PS-2099" in textos
    web = nucleo.datos_web(p)["convenios_web"]
    assert any(c["ids"] for c in web if c["codigo"] == "007-PS-2099")


class _PaginaConvenios:
    """Imita la búsqueda de convenios: 60 en el año, 10 por página hasta que se piden 50."""
    def __init__(self, total=60, anio=2099):
        self.total, self.anio, self.por, self.desde, self.buscado = total, anio, 10, 1, False

    def evaluar(self, expr, espera=20):
        import re
        llamada = expr.rsplit(";", 1)[-1]
        if "poner(" in llamada:
            return {"ok": True}
        if "buscar(" in llamada:
            self.buscado = True
            return True
        if "porPagina(50)" in llamada:
            self.por = 50
            return True
        if "ir(" in llamada:
            self.desde = int(re.search(r"ir\((\d+)\)", llamada).group(1))
            return True
        if "leer(" in llamada:
            if not self.buscado:
                return {"hay": False}
            hasta = min(self.total, self.desde + self.por - 1)
            filas = [{"tipo": "CONVENIO", "titulo": f"CONVENIO NRO. {i:03d}-PSM-{self.anio} PARROQUIA X",
                      "fecha": f"01/02/{self.anio}", "clave": ""} for i in range(self.desde, hasta + 1)]
            return {"hay": True, "desde": self.desde, "hasta": hasta, "total": self.total, "filas": filas,
                    "vacio": self.total == 0}
        return None


def test_convenios_recorre_todas_las_paginas(tmp_path):
    from app import convenios_web as CW
    pag = _PaginaConvenios()
    b = CW.Busqueda(pag, dormir=lambda s: None)
    filas, total, problema = b.anio(2099, lambda: None)
    assert (total, problema, len(filas)) == (60, "", 60)
    assert filas[-1]["codigo"] == "060-PSM-2099" and pag.por == 50
    ruta = CW.guardar(filas + filas[:3], {"2099": {"pagina": 60, "leidos": 60}}, [], tmp_path / "c.json")
    assert len(CW.leer(ruta)["convenios"]) == 60                              # sin repetidos
    vacia = _PaginaConvenios(total=0)
    assert CW.Busqueda(vacia, dormir=lambda s: None).anio(2099, lambda: None)[:2] == ([], 0)


def test_convenios_ficha_y_texto_del_pdf():
    from app import convenios_web as CW
    assert CW.numero("USD $ 88.627,97 OCHENTA Y OCHO MIL") == 88627.97
    assert CW.numero("20.000.00 USD") == 20000.0 and CW.numero("$ 1,250.50") == 1250.5
    f = CW.de_la_ficha({"MONTO": "USD $ 88.627,97 OCHENTA", "PLAZO": "QUINIENTOS DÍAS (500)", "DESDE": "24-11-2025",
                        "HASTA": "08-04-2027", "SUSCRITO CON (NOMBRE)": "GADP RURAL DE LA CAROLINA"})
    assert (f["monto"], f["plazo_dias"], f["desde"], f["hasta"]) == (88627.97, 500, "2025-11-24", "2027-04-08")
    assert f["suscrito_con"] == "GADP RURAL DE LA CAROLINA"
    texto = ("CLÁUSULA PRIMERA.- ANTECEDENTES: bla bla.\nCLÁUSULA SEGUNDA.- OBJETO: El presente convenio tiene por "
             "objeto transferir recursos al GAD parroquial para el adoquinado de la vía Cuajara - Inviola.\n"
             "CLÁUSULA TERCERA.- MONTO: El valor del convenio es de USD $ 88.627,97 incluido IVA. "
             "CLÁUSULA CUARTA.- PLAZO: El plazo es de quinientos (500) días.")
    d = CW.del_texto(texto)
    assert d["objeto"].startswith("El presente convenio tiene por objeto transferir") and "Inviola" in d["objeto"]
    assert d["monto_pdf"] == 88627.97 and d["plazo_pdf"] == 500
    assert CW.para_que("CONVENIO NRO. 1 ENTRE X Y LA CAROLINA, PARA LA EJECUCIÓN DEL ADOQUINADO") == "LA EJECUCIÓN DEL ADOQUINADO"


def test_convenios_monto_contra_la_matriz(datos):
    from app import convenios_web as CW
    from app import nucleo
    wb = openpyxl.load_workbook(datos["parroquias"])
    wb["PRUEBA NORTE"]["F5"] = "DA-UEC-2099-001 CONSORCIO FICTICIO ACTA PROVISIONAL CONVENIO 003-PSM-2099"
    wb.save(datos["parroquias"])
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    conv = _convenios_prueba()
    por = {c["codigo"]: c for c in conv["convenios"]}
    fichas = {CW.clave_de(por["007-PS-2099"]): {"v": CW.VERSION_FICHA, "monto": 500.0, "plazo_dias": 60, "objeto": "Cubierta de la cancha"},
              CW.clave_de(por["003-PSM-2099"]): {"v": CW.VERSION_FICHA, "monto": 2500.0}}
    v = {c["codigo"]: c for c in CW.vincular(conv, p, fichas)}
    assert v["007-PS-2099"]["cuadra"] == "Coincide" and v["007-PS-2099"]["para_que"] == "Cubierta de la cancha"
    assert v["003-PSM-2099"]["cuadra"].startswith("No coincide: la matriz tiene $ 3.000,00")
    assert v["009-PSM-2099"]["cuadra"] == "" and v["009-PSM-2099"]["para_que"].startswith("LA ORGANIZACIÓN")


def test_convenios_abre_la_ficha_y_lee_el_pdf_del_visor(tmp_path, monkeypatch):
    """David 20/12: «que lea el PDF de ese visor mismo», sin dejar archivos; en el Excel, solo el link."""
    import base64
    from app import convenios_web as CW
    url = "https://municipio.ejemplo/sigm8/_lib/file/doc/archivo_abc.pdf"

    class Pagina(_PaginaConvenios):
        eventos = []

        def evaluar(self, expr, espera=20, **k):
            llamada = expr.rsplit(";", 1)[-1]
            if "bajar(" in llamada:
                assert url in llamada and k.get("promesa")
                return {"b64": base64.b64encode(b"%PDF-1.4 prueba").decode(), "tipo": "application/pdf"}
            if "abrir(" in llamada and "abrirPdf" not in llamada:
                self.en_ficha = True
                return True
            if "ficha(" in llamada:
                return {"hay": True, "pdf": "CONVENIO 7.pdf", "campos": {
                    "TITULO": "CONVENIO NRO. 001-PSM-2099 PARROQUIA X", "MONTO": "USD $ 500,00", "PLAZO": "60 DÍAS",
                    "DESDE": "01-02-2099", "HASTA": "02-04-2099"}} if getattr(self, "en_ficha", False) else {"hay": False}
            if "abrirPdf(" in llamada:            # el visor de la página pide el PDF
                self.eventos.append({"method": "Network.responseReceived",
                                     "params": {"response": {"url": url, "mimeType": "application/pdf"}}})
                return True
            if "pdfUrl(" in llamada:
                return ""
            return super().evaluar(expr, espera)

    leidos = []
    monkeypatch.setattr(CW, "leer_pdf", lambda ruta: leidos.append(Path(ruta)) or
                        {"objeto": "La cubierta de la cancha", "aviso": ""})
    b = CW.Busqueda(Pagina(total=1), dormir=lambda s: None)
    c = CW.fila_de({"titulo": "CONVENIO NRO. 001-PSM-2099 PARROQUIA X", "fecha": "01/02/2099"})
    r = CW._ficha_y_pdf(b, c, lambda: None)
    assert (r["monto"], r["plazo_dias"], r["objeto"], r["link"]) == (500.0, 60, "La cubierta de la cancha", url)
    assert "pdf" not in r and leidos and not leidos[0].exists()             # se leyó y no quedó ningún archivo
    v = {**c, "parroquia": "X", "relacion": "", "es_pp": True, "obras": [], "ids": [], "fi": "", **r,
         "para_que": r["objeto"], "cuadra": ""}
    ws = openpyxl.load_workbook(CW.excel([v], tmp_path))["CONVENIOS PP"]
    celda = next(x for f in ws.iter_rows() for x in f if x.value == "Abrir el PDF")
    assert celda.hyperlink.target == url


def test_convenios_sin_ficha_se_avisa_y_solo_se_abren_los_del_pp(datos, tmp_path, monkeypatch):
    """David 20/12: el Excel salió con fecha pero sin monto ni plazo (las fichas no se habían abierto)."""
    from app import convenios_web as CW
    from app import nucleo
    from piezas import cdp
    monkeypatch.setattr(CW, "carpeta", lambda: tmp_path)
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    datos_web = _convenios_prueba()
    CW.guardar(datos_web["convenios"], {"2099": {"pagina": 3, "leidos": 3}}, [])
    v = CW.vincular(datos_web, p, fichas={})
    faltan = CW.sin_ficha(v)
    assert faltan and all(x["es_pp"] for x in faltan)
    ws = openpyxl.load_workbook(CW.excel(v, tmp_path / "Exportados", datos_web))["CONVENIOS PP"]
    textos = [c.value for f in ws.iter_rows() for c in f if c.value]
    assert CW.SIN_FICHA in textos and "10/04/2099" in textos                  # fecha como la escribe David
    assert any(f"0 de {len(faltan)} del Presupuesto Participativo" in str(t) for t in textos)

    class Nav:                                    # sin navegador de verdad
        def __init__(self, *a, **k):
            self.descargas = tmp_path / "bajando"

        def abrir(self):
            return object()

        def cerrar(self):
            pass
    abiertos = []
    monkeypatch.setattr(cdp, "Navegador", Nav)
    monkeypatch.setattr(CW.Busqueda, "js", lambda self, c, espera=20: True)   # sin esperar a una página real
    monkeypatch.setattr(CW, "_ficha_y_pdf", lambda b, c, *a: abiertos.append(c["codigo"]) or {"monto": 500.0, "v": CW.VERSION_FICHA})
    solo_pp = lambda lista: [x for x in CW.vincular({"convenios": lista}, p, fichas={}) if x["es_pp"]]  # noqa: E731
    r = CW.traer(anios=(2099,), elegir=solo_pp, solo_fichas=True)
    # David 21/12: se revisan TODOS los convenios, pero primero los de sus obras
    assert abiertos[:len(faltan)] == [x["codigo"] for x in faltan]
    assert len(abiertos) == len(datos_web["convenios"])
    assert r["abiertos"] == len(datos_web["convenios"]) and r["n"] == len(datos_web["convenios"])     # el listado no se vuelve a recorrer
    assert all(f["monto"] == 500.0 and f["leido"] for f in CW.leer_fichas().values())
    abiertos.clear()
    CW.traer(anios=(2099,), elegir=solo_pp, solo_fichas=True)
    assert abiertos == []                                                     # lo ya leído no se repite


def test_convenios_no_abre_otro_convenio(tmp_path):
    """David 20/12: bajaba siempre el 161-DPCYG-2025 (el primero de la lista de antes de buscar)."""
    from app import convenios_web as CW
    bajadas = tmp_path / "bajando"
    bajadas.mkdir()

    class Pagina(_PaginaConvenios):
        lecturas = 0

        def evaluar(self, expr, espera=20):
            llamada = expr.rsplit(";", 1)[-1]
            if "leer(" in llamada:
                self.lecturas += 1
                if self.lecturas < 3:                 # todavía se ve la lista de antes: el más reciente arriba
                    return {"hay": True, "desde": 1, "hasta": 2, "total": 199, "vacio": False, "filas": [
                        {"tipo": "C", "titulo": "CONVENIO 161-DPCYG-2025 DE COGESTION", "fecha": "28/09/2028"},
                        {"tipo": "C", "titulo": "CONVENIO NRO. 176-PSM-2025 LA CAROLINA", "fecha": "24/11/2025"}]}
                return {"hay": True, "desde": 1, "hasta": 1, "total": 1, "vacio": False, "filas": [
                    {"tipo": "C", "titulo": "CONVENIO NRO. 001-PSM-2099 PARROQUIA X", "fecha": "01/02/2099"}]}
            if "abrir(" in llamada and "abrirPdf" not in llamada:
                self.abierta = int(llamada.split("abrir(")[1].split(")")[0])
                return True
            if "ficha(" in llamada:              # la ficha que quedó abierta es la de otro convenio
                return {"hay": True, "pdf": "OTRO.pdf", "campos": {"TITULO": "CONVENIO 161-DPCYG-2025 DE COGESTION",
                                                                     "MONTO": "23.565,95 DOLARES"}}
            if "abrirPdf(" in llamada:
                raise AssertionError("no debe bajar el PDF de otro convenio")
            return super().evaluar(expr, espera)

    pag = Pagina(total=1)
    b = CW.Busqueda(pag, dormir=lambda s: None)
    c = CW.fila_de({"titulo": "CONVENIO NRO. 001-PSM-2099 PARROQUIA X", "fecha": "01/02/2099"})
    import time as _t
    reloj = iter(range(0, 10_000, 5))
    real = _t.monotonic
    try:
        CW.time.monotonic = lambda: next(reloj)
        r = CW._ficha_y_pdf(b, c, lambda: None, bajadas, tmp_path / "PDF")
    finally:
        CW.time.monotonic = real
    assert pag.lecturas >= 3 and pag.abierta == 0          # esperó a la lista de SU búsqueda
    assert "monto" not in r and r["aviso"] == "No se abrió la ficha de este convenio."
    assert CW.es_este(c, "Convenio Nro. 001-PSM-2099 de transferencia") and not CW.es_este(c, "CONVENIO 161-DPCYG-2025")
    assert CW.ficha_buena({"monto": 1.0}) == {}               # las fichas viejas se vuelven a leer


def test_convenios_pdf_directo_y_si_no_descargado(tmp_path, monkeypatch):
    """David 21/12: «que los lea directamente del visualizador de ser posible y si no que los descargue»."""
    import base64
    from app import convenios_web as CW
    monkeypatch.setattr(CW, "carpeta", lambda: tmp_path)
    bajadas = tmp_path / "bajando"
    bajadas.mkdir()
    doc = "https://municipio.ejemplo/sigm8/form_ad_documento_convenio_pdf_lectura/x_doc.php?nm_cod_doc=0"

    class Nav:
        descargas = bajadas
        cerradas = []

        def pestanas(self):
            return []

        def cerrar_pestana(self, i):
            self.cerradas.append(i)

    class Pagina(_PaginaConvenios):
        eventos = []
        directo_sirve = True
        clics = 0

        def evaluar(self, expr, espera=20, **k):
            llamada = expr.rsplit(";", 1)[-1]
            if "docUrl(" in llamada:
                return {"url": doc, "marco": 1}
            if "bajar(" in llamada:
                if self.directo_sirve:
                    return {"b64": base64.b64encode(b"%PDF-1.4 directo").decode(), "tipo": "application/pdf"}
                return {"b64": base64.b64encode(b"<html>formulario</html>").decode(), "tipo": "text/html"}
            if "abrirPdf(" in llamada:          # el navegador lo descarga
                self.clics += 1
                (bajadas / "CONVENIO 7.pdf").write_bytes(b"%PDF-1.4 descargado")
                return True
            if "pdfUrl(" in llamada or "marcoFicha(" in llamada:
                return ""
            return super().evaluar(expr, espera)

    leidos = []
    monkeypatch.setattr(CW, "leer_pdf", lambda ruta: leidos.append(Path(ruta).read_bytes()) or
                        {"objeto": "Adoquinado", "aviso": ""})
    pag = Pagina(total=1)
    b = CW.Busqueda(pag, dormir=lambda s: None)
    b.nav = Nav()
    r = CW._leer_pdf_del_convenio(b)
    assert (r["como"], r["link"], r["objeto"], r["pdf_leido"]) == ("directo", doc, "Adoquinado", True)
    assert pag.clics == 0 and leidos == [b"%PDF-1.4 directo"]                 # sin abrir el visor
    pag.directo_sirve = False
    r = CW._leer_pdf_del_convenio(b)
    assert r["como"] == "descargado" and leidos[-1] == b"%PDF-1.4 descargado"
    assert not list(bajadas.iterdir())                                         # el descargado se borra
    texto = (tmp_path / "bitacora PDF.txt").read_text(encoding="utf-8")
    assert "directo" in texto and "descargado" in texto
    # lo que falló se vuelve a intentar (hasta 3 veces); lo leído no
    assert CW.falta({"leido": "x", "pdf_nombre": "a.pdf", "monto": 1.0, "intentos": 1})
    assert not CW.falta({"leido": "x", "pdf_nombre": "a.pdf", "monto": 1.0, "intentos": 3})
    assert not CW.falta({"leido": "x", "pdf_nombre": "a.pdf", "monto": 1.0, "pdf_leido": True})


def test_convenios_parroquia_y_obra_por_el_objeto_del_pdf(datos):
    """Si el título no nombra la parroquia ni la obra, sirve lo que dice el PDF."""
    from app import convenios_web as CW
    from app import nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    o = p.obras[0]
    c = CW.fila_de({"titulo": "CONVENIO NRO. 555-ZZ-2099 DE COOPERACIÓN", "fecha": "01/02/2099"})
    fichas = {CW.clave_de(c): {"v": CW.VERSION_FICHA, "objeto": f"{o.obra} {getattr(o, 'barrio', '')}",
                               "suscrito_con": f"GAD PARROQUIAL {o.parroquia}"}}
    v = CW.vincular({"convenios": [c]}, p, fichas)
    assert v and v[0]["parroquia"] == o.parroquia and v[0]["es_pp"], v


def test_convenios_modo_directo_sin_tocar_el_formulario(tmp_path, monkeypatch):
    """David 21/12: «no se ha movido de ahí» (el formulario no buscaba). Ahora la lista, la ficha y el PDF se piden
    como los pide la página (sitio ficticio tipo ScriptCase), sin escribir ni pulsar nada."""
    import base64
    from app import convenios_web as CW
    from piezas import cdp, scriptcase, scriptcase_prueba
    srv, base = scriptcase_prueba.arrancar()
    try:
        cli = scriptcase.Cliente()

        class Tab:                      # imita la página: el fetch lo hace Python con cookies y Referer
            def llamar(self, *a, **k):
                return {}

            def evaluar(self, expr, espera=20, promesa=False):
                import json as _j
                import re as _re
                m = _re.search(r"\}\)\((.*)\)$", expr, _re.S)
                url, cuerpo, ref = _j.loads("[" + m.group(1) + "]")
                datos = None if cuerpo is None else __import__("urllib.parse").parse.parse_qsl(cuerpo, keep_blank_values=True)
                b, tipo = cli(url, datos, ref)
                return {"b64": base64.b64encode(b).decode(), "tipo": tipo, "estado": 200}

        class Nav:
            def __init__(self, *a, **k):
                self.descargas = tmp_path / "bajando"

            def abrir(self):
                return Tab()

            def cerrar(self):
                pass
        monkeypatch.setattr(cdp, "Navegador", Nav)
        monkeypatch.setattr(CW, "carpeta", lambda: tmp_path)
        monkeypatch.setattr(CW, "URL", base + "/sigm8/search_ad_convenio_lectura/")
        monkeypatch.setattr(CW.Busqueda, "js", lambda self, c, espera=20: True)
        monkeypatch.setattr(CW, "leer_pdf", lambda ruta: {"objeto": "Adoquinado de la calle", "aviso": ""})
        quiero = [d for d in scriptcase_prueba.DOCS if d["fecha"].endswith("/2025")][:3]
        elegir = lambda lista: [c for c in lista if c["titulo"] in {d["titulo"] for d in quiero}]  # noqa: E731
        monkeypatch.setattr(CW, "orden_fichas", lambda lista, e, p: e(lista))
        r = CW.traer(anios=(2024, 2025), elegir=elegir)
        n = sum(1 for d in scriptcase_prueba.DOCS if d["fecha"][-4:] in ("2024", "2025"))
        assert r["n"] == n and not r["faltan"], r
        assert r["abiertos"] == 3 and r["pdfs"] == 3 and r["objetos"] == 3
        f = CW.leer_fichas()[CW.clave_de(CW.fila_de(quiero[0]))]
        assert f["monto"] and f["como"] == "directo" and "_doc.php" in f["link"]
        assert "LISTA directa" in (tmp_path / "bitacora PDF.txt").read_text(encoding="utf-8")
    finally:
        srv.shutdown()
        srv.server_close()


# ------------------------------------------------------------------ Quipux (historial del PP) — datos inventados
def _lista_quipux(filas, total=None, pagina=1, paginas=1, reasignados=False):
    """Imita la lista de una bandeja de Quipux (cuerpo_paginador.php)."""
    extra = "<th>Reasignado a</th><th>Comentario</th>" if reasignados else ""
    cab = ("<tr><th><input type=checkbox name=checkAll></th><th> </th><th><a>Fecha Documento </a></th>" + extra +
           "<th><a>Fecha Reasignaci&oacute;n</a></th><th><a>De </a></th><th><a>Para </a></th><th><a>Asunto </a></th>"
           "<th><a>N&uacute;mero Documento </a></th><th><a>Estado </a></th></tr>")
    cuerpo = ""
    for i, (numero, fecha, asunto) in enumerate(filas):
        rid = f"2099{i:016d}"
        extra_td = "<td><span>Persona Ficticia</span></td><td><span>revisar</span></td>" if reasignados else ""
        cuerpo += (f"<tr class=listado1><td><span><input type=checkbox name=checkValue[{rid}] value=CHKANULAR></span></td>"
                   f"<td><a href=\"javascript:mostrar_documento('{rid}','{numero}','12')\"><img></a></td>"
                   f"<td><span>{fecha} 10:00:00-05</span></td>{extra_td}"
                   f"<td><span><a href=./verradicado.php?verrad={rid}&textrad=&carpeta=12&14>{fecha} 09:00</a></span></td>"
                   f"<td><span>Servidor Ficticio Uno (IMI)</span></td><td><span>Servidora Ficticia Dos (IMI)</span></td>"
                   f"<td><span>{asunto}</span></td><td><span>{numero}</span></td><td><span>Enviado</span></td></tr>")
    return (f"<table><tr><td>&nbsp;No. de registros encontrados: <b>{total or len(filas)}</b></td></tr>{cab}{cuerpo}"
            f"</table><table><tr class=paginacion><td> P&aacute;gina {pagina}/{paginas}</td></tr></table>")


def test_quipux_lee_la_lista_y_el_menu():
    from app import quipux_web as QX
    h = _lista_quipux([("IMI-PCIS-2099-00001-M", "2099-03-02", "Cambio de priorización de obras de la parroquia "
                        "Prueba Norte")], total=21, paginas=2, reasignados=True)
    docs, total, paginas = QX.leer_lista(h)
    assert (total, paginas, len(docs)) == (21, 2, 1)
    d = docs[0]
    assert (d["numero"], d["fecha"], d["de"], d["estado"], d["carpeta"]) == \
        ("IMI-PCIS-2099-00001-M", "2099-03-02", "Servidor Ficticio Uno (IMI)", "Enviado", "12")
    assert d["asunto"].startswith("Cambio de priorización") and d["comentario"] == "revisar"
    menu = ("<a href=\"javascript:llamarListado('Recibidos', 2)\">Recibidos (4)</a>"
            "<a href='cuerpo.php?nomcarpeta=Enviados&carpeta=3'>Enviados</a>")
    assert QX.bandejas_del_menu(menu) == {"2": "Recibidos", "3": "Enviados"}
    rec = ("<table><tr><th>Fecha</th><th>Acci&oacute;n</th><th>De</th><th>Para</th><th>Comentario</th></tr>"
           "<tr><td>2099-03-02</td><td>Reasignado</td><td>Uno</td><td>Dos</td><td>Para su trámite</td></tr></table>")
    assert QX.leer_recorrido(rec) == [{"fecha": "2099-03-02", "accion": "Reasignado", "de": "Uno", "para": "Dos",
                                       "comentario": "Para su trámite"}]
    assert QX.que_es("REPRIORIZACIÓN de obras 2099") == "Cambio de priorización"
    assert QX.que_es("Remisión de la priorización del presupuesto participativo") == "Priorización"


class _QuipuxFalso:
    """Una pestaña con sesión en Quipux: responde las listas de cada bandeja (y una vez pide ir despacio)."""
    def __init__(self):
        self.pedidos, self.bloqueo = [], True

    def evaluar(self, expr, espera=20, promesa=False):
        import json as _j
        import re as _re
        url = _j.loads(_re.search(r"\)\((\".*\")\)\s*$", expr.strip()).group(1))
        self.pedidos.append(url)
        if self.bloqueo and "busqRadicados=prioriz" in url:
            self.bloqueo = False
            return {"ok": True, "status": 200, "data": "Se est&aacute;n recibiendo muchas peticiones desde su cuenta"}
        filas = []
        if "carpeta=3" in url and "busqRadicados=participativo" in url and "txt_fecha_desde=2099" in url:
            pagina = 2 if "adodb_next_page=2" in url else 1
            filas = ([(f"IMI-PCIS-2099-{i:05d}-M", "2099-05-0" + str(i % 9 + 1),
                       f"Presupuesto participativo informe {i}") for i in range(20)] if pagina == 1 else
                     [("IMI-PCIS-2099-00500-M", "2099-06-01", "Presupuesto participativo: cubierta de la cancha del "
                       "barrio tres, parroquia Prueba Norte")])
            return {"ok": True, "status": 200, "data": _lista_quipux(filas, total=21, pagina=pagina, paginas=2)}
        if "carpeta=5" in url and "busqRadicados=participativo" in url and "txt_fecha_desde=2099" in url:
            filas = [("IMI-PCIS-2099-00500-M", "2099-06-01", "Presupuesto participativo: cubierta de la cancha del "
                      "barrio tres, parroquia Prueba Norte")]
        return {"ok": True, "status": 200, "data": _lista_quipux(filas)}


def test_quipux_busca_todas_las_paginas_y_arma_el_historial(datos, tmp_path):
    import datetime as _dt
    from app import novedades, nucleo
    from app import quipux_web as QX
    tab = _QuipuxFalso()
    esperas = []
    s = QX.Sesion(tab, QX.URL, dormir=esperas.append)
    bandejas = {"3": "Enviados", "5": "Archivados", "9": "Eliminados"}
    docs, faltan = QX.buscar(s, bandejas, rangos=QX._rangos(2099, _dt.date(2099, 12, 31)))
    assert not faltan and QX.ESPERA_BLOQUEO in esperas                     # esperó cuando Quipux pidió ir despacio
    assert not any("carpeta=9" in u for u in tab.pedidos)                  # los eliminados no son historial
    assert any("adodb_next_page=2" in u for u in tab.pedidos) and len(docs) == 21   # pasó a la página 2
    doble = next(d for d in docs if d["numero"] == "IMI-PCIS-2099-00500-M")
    assert doble["bandejas"] == ["Enviados", "Archivados"]                  # uno solo, en sus dos bandejas
    QX.guardar(docs, bandejas, faltan, {doble["id"]: [{"fecha": "2099-06-02", "accion": "Archivado"}]})
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    q = next(x for x in p.quipux if x["numero"] == "IMI-PCIS-2099-00500-M")
    assert q["parroquia"] == "PRUEBA NORTE" and q["obras"] == ["Cubierta de cancha"] and q["recorrido"]
    assert q["link"].startswith(QX.URL + "verradicado.php?verrad=")
    n = [x for x in novedades.desde_quipux(p) if "IMI-PCIS-2099-00500-M" in x.texto]
    assert n and n[0].texto.startswith("Quipux IMI-PCIS-2099-00500-M del 01/06/2099")
    web = nucleo.datos_web(p)["quipux"]
    assert any(x["numero"] == "IMI-PCIS-2099-00500-M" and x["ids"] for x in web)
    ws = openpyxl.load_workbook(QX.excel(p.quipux, tmp_path / "Exportados", QX.leer()))
    assert "RECORRIDO" in ws.sheetnames
    textos = [c.value for f in ws["QUIPUX PP"].iter_rows() for c in f if c.value]
    assert "IMI-PCIS-2099-00500-M" in textos and "01/06/2099" in textos


def test_quipux_traer_entra_con_la_sesion_y_lee_las_bandejas(tmp_path, monkeypatch):
    """Recorrido completo con un navegador inventado: espera la sesión, saca las bandejas del menú y busca."""
    from app import quipux_web as QX

    class Pestana(_QuipuxFalso):
        def evaluar(self, expr, espera=20, promesa=False):
            if "index_frames.php\"" in expr:
                self.pedidos.append("menu")
                return {"ok": True, "status": 200, "data": "<a href=\"javascript:llamarListado('Enviados', 3)\">Enviados"
                        "</a><a href=\"javascript:llamarListado('Eliminados', 9)\">Eliminados</a>"}
            return super().evaluar(expr, espera, promesa)

    tab = Pestana()

    class Nav:
        cerrado = False

        def pestanas(self):
            return [{"url": "about:blank", "tab": None},
                    {"url": "https://docs3.ibarra.gob.ec:8056/index_frames.php", "tab": tab}]

        def tab(self, p_):
            return p_["tab"]

        def cerrar(self):
            Nav.cerrado = True
    monkeypatch.setattr(QX, "_rangos", lambda *a, **k: [("2099-01-01", "2099-12-31")])
    r = QX.traer(navegador=Nav(), dormir=lambda s: None)
    assert Nav.cerrado and r["bandejas"] == ["Enviados", "Eliminados"] and r["n"] == 21
    assert "menu" in tab.pedidos and not any("carpeta=9" in u for u in tab.pedidos if u != "menu")
    assert len(QX.leer()["documentos"]) == 21


def _avanzada_quipux(filas, pagina=1, paginas=1):
    """Resultados inventados de la «Búsqueda Avanzada» de Quipux, con la forma de busqueda_paginador.php."""
    cols = ["No. Documento", " ", "Fecha Documento", "No. de Referencia", "Asunto", "Usuario Actual", "Área Actual",
            "De", "Para", "Tipo de Documento", "Estado", "Firma Digital"]
    h = "<table><tr>" + "".join(f"<th><a href='javascript:paginador_reload_div(\"orderNo={i}\")'>{c} </a></th>"
                                for i, c in enumerate(cols)) + "</tr>"
    for i, (num, fecha, asunto, copia) in enumerate(filas):
        idd = f"2099000{abs(hash(num)) % 10**8:08d}{i}"
        h += ("<tr class='listado1'><td><span>" + ("&nbsp;&nbsp;<b>→</b>&nbsp;" if copia else "") + num +
              f"</span></td><td><a href='javascript:mostrar_documento(\"{idd}\",\"{num}\")'><img></a></td>"
              f"<td><a href='https://docs3.ibarra.gob.ec:8056/verradicado.php?verrad={idd}&amp;textrad=&amp;13'>"
              f"<font>{fecha} 10:00:00 (GMT-5)</font></a></td><td>&nbsp;</td><td>{asunto}</td>"
              f"<td>{'Persona Dos' if copia else 'Persona Uno'}</td><td>{'AREA DOS' if copia else 'AREA UNO'}</td>"
              "<td>Persona Uno (IMI)</td><td>Persona Dos (IMI)</td><td>Memorando</td>"
              f"<td>{'Archivado' if copia else 'Enviado'}</td><td>SI</td></tr>")
    pager = " ".join(str(n) if n == pagina else
                     f"<a href=\"javascript:paginador_reload_div('orderNo=&amp;orderTipo=desc&amp;adodb_next_page={n}');"
                     f"\">{n}</a>" for n in range(1, paginas + 1))
    return h + f"</table><table><tr><th><center><code>|&lt;</code> {pager}</center></th></tr></table>"


FORM_AVANZADA = ('<form id="formulario" action="javascript:busqueda_buscar_documento()"><input type="text" '
                 'name="txt_texto" id="txt_texto" value=""><input type="hidden" name="txt_inst_codi" value="2">'
                 '<input type="hidden" name="txt_depe_codi" value="17"><input type="hidden" name="txt_usua_codi" '
                 'value="4321"><select name="txt_estado"  id=\'txt_estado\'><option value="999">&lt;&lt; Todos'
                 " &gt;&gt;</option><option value='0'>Archivado</option></select><select name=\"txt_categoria\">"
                 "<option value=\"\">Seleccione</option><option value='1'>Extemporáneo</option></select>"
                 '<SELECT NAME="txt_sino_firma"><OPTION VALUE="2" selected>Todos</OPTION><OPTION VALUE="0" >No'
                 '</OPTION></SELECT></form>'
                 "<script>nuevoAjax('div_buscar_documentos', 'GET', 'busqueda_paginador.php', parametros);</script>")


class _AvanzadaFalsa:
    """Quipux con sesión: la pantalla de Búsqueda Avanzada y sus resultados (en todas las áreas)."""
    def __init__(self, solo_su_area=False):
        self.pedidos, self.solo_su_area = [], solo_su_area

    def evaluar(self, expr, espera=20, promesa=False):
        import json as _j
        import re as _re
        url = _j.loads(_re.search(r"\)\((\".*\")\)\s*$", expr.strip()).group(1))
        self.pedidos.append(url)
        if url.endswith("busqueda/busqueda.php"):
            return {"ok": True, "status": 200, "data": FORM_AVANZADA}
        if "busqueda_paginador.php" in url:
            assert "txt_tipo_busqueda=avanzada" in url and "busqueda/busqueda_paginador.php" in url
            if "txt_categoria=0" in url or "txt_estado=0&" in url:      # como el Quipux real: categoría 0 = nada
                return {"ok": True, "status": 200, "data": _avanzada_quipux([])}
            if self.solo_su_area and "txt_depe_codi=0" in url:
                return {"ok": True, "status": 200, "data": _avanzada_quipux([])}
            if "txt_texto=participativo" in url and "txt_fecha_desde=2099" in url:
                if "adodb_next_page=2" in url:
                    filas = [("IMI-PCIS-2099-00500-M", "2099-06-01", "Presupuesto participativo: cubierta de la "
                              "cancha del barrio tres, parroquia Prueba Norte", False),
                             ("IMI-PCIS-2099-00500-M", "2099-06-01", "Presupuesto participativo: cubierta de la "
                              "cancha del barrio tres, parroquia Prueba Norte", True)]
                    return {"ok": True, "status": 200, "data": _avanzada_quipux(filas, 2, 2)}
                filas = [(f"IMI-OTRA-2099-{i:04d}-M", "2099-05-02", f"Presupuesto participativo informe {i}", False)
                         for i in range(30)]
                return {"ok": True, "status": 200, "data": _avanzada_quipux(filas, 1, 2)}
            return {"ok": True, "status": 200, "data": _avanzada_quipux([])}
        return {"ok": True, "status": 200, "data": "<html>menu</html>"}


def test_quipux_busqueda_avanzada_todas_las_paginas_y_areas(datos):
    import datetime as _dt
    from app import nucleo
    from app import quipux_web as QX
    tab = _AvanzadaFalsa()
    s = QX.Sesion(tab, QX.URL, dormir=lambda x: None)
    ruta, campos = QX.hallar_avanzada(s)
    assert ruta == "busqueda/busqueda.php" and campos["txt_depe_codi"] == "17" and campos["txt_estado"] == "999"
    assert campos["txt_categoria"] == "" and campos["txt_sino_firma"] == "2"
    docs, faltan = QX.buscar_avanzada(s, ruta, campos, rangos=QX._rangos(2099, _dt.date(2099, 12, 31)))
    assert not faltan and len(docs) == 31                                   # 30 de la página 1 + 1 (la copia se junta)
    pedidos = [u for u in tab.pedidos if "paginador" in u]
    assert all("txt_depe_codi=0" in u and "txt_usua_codi=0" in u for u in pedidos)   # todas las áreas
    assert len(pedidos) == 2 + (len(QX.TERMINOS) - 1)                      # 2 páginas + 1 por cada otro término
    assert any("adodb_next_page=2" in u for u in pedidos) and not any("adodb_next_page=3" in u for u in pedidos)
    d = next(x for x in docs if x["numero"] == "IMI-PCIS-2099-00500-M")
    assert d["fecha"] == "2099-06-01" and d["lo_tienen"] == ["Persona Uno, AREA UNO", "Persona Dos, AREA DOS"]
    assert d["estado"] == "Enviado" and d["bandejas"] == ["Búsqueda avanzada"] and d["de"] == "Persona Uno (IMI)"
    QX.guardar(docs, {"avanzada": "Búsqueda avanzada"}, faltan)
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    q = next(x for x in p.quipux if x["numero"] == "IMI-PCIS-2099-00500-M")
    assert q["obras"] == ["Cubierta de cancha"] and "menu_ver_tmp=3" in q["link"] and "textrad=IMI-PCIS" in q["link"]
    # si la cuenta solo puede buscar en su área, usa el área y el servidor que trae la pantalla
    tab2 = _AvanzadaFalsa(solo_su_area=True)
    s2 = QX.Sesion(tab2, QX.URL, dormir=lambda x: None)
    docs2, _ = QX.buscar_avanzada(s2, ruta, campos, terminos=("participativo",),
                                  rangos=[("2099-01-01", "2099-12-31")])
    assert len(docs2) == 31 and any("txt_depe_codi=17" in u for u in tab2.pedidos)


def test_quipux_traer_usa_la_busqueda_avanzada(tmp_path, monkeypatch):
    from app import quipux_web as QX

    class Pestana(_AvanzadaFalsa):
        def evaluar(self, expr, espera=20, promesa=False):
            if "cuerpo_paginador.php" in expr:                              # la prueba de que ya entró
                return {"ok": True, "status": 200, "data": "registros encontrados: <b>0</b>"}
            return super().evaluar(expr, espera, promesa)
    tab = Pestana()

    class Nav:
        def pestanas(self):
            return [{"url": "https://docs3.ibarra.gob.ec:8056/index_frames.php", "tab": tab}]

        def tab(self, p_):
            return p_["tab"]

        def cerrar(self):
            pass
    monkeypatch.setattr(QX, "_rangos", lambda *a, **k: [("2099-01-01", "2099-12-31")])
    r = QX.traer(navegador=Nav(), dormir=lambda s: None)
    assert (QX.carpeta() / "busqueda_avanzada.txt").exists()
    assert r["bandejas"] == ["Búsqueda avanzada"] and r["n"] == 31 and not r["faltan"]
    assert not any("busqRadicados=participativo" in u for u in tab.pedidos)   # no hizo falta mirar las bandejas


# ------------------------------------------------------------------ revisión 22/12 (con los casos reales de David)
def _cambiar_textos(ruta, cambios: dict):
    wb = openpyxl.load_workbook(ruta)
    for fila in wb.active.iter_rows():
        for c in fila:
            if isinstance(c.value, str):
                for a, b in cambios.items():
                    c.value = c.value.replace(a, b)
    wb.save(ruta)
    return str(ruta)


def test_convenio_no_se_confunde_con_contrato_de_servicios(tmp_path, datos):
    """Caso real (Sagrario, 2026): el convenio 023-PSM-2025 (adoquinado Aloburo–Manzano) se confundía con el contrato de
    servicios SP-023-PSM-2025 ($326,80) y el Excel 3 quitaba 8 obras como pagadas."""
    from app import excel3, nucleo
    from app.lectura import convenios_en
    assert convenios_en("PAGO.- CONTRATO NO. SP-023-PSM-2025 CONTRATO CIVIL") == []
    assert convenios_en("STE-11-PSM-2026") == [] and convenios_en("CONVENIO NRO. 003-PSM-2025") == ["003-PSM-2025"]
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    o = next(x for x in p.obras if x.numero == "1")
    o.notas = "CONVENIO 023-PSM-2099"                     # la obra es del convenio 023-PSM-2099
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "EP/ 114 SERVICIOS TECNICOS", "PAGO.- CONTRATO NO. SP-023-PSM-2099 CONTRATO CIVIL", 326.8, 326.8)])
    from app import pagos_smartgob as P
    e = excel3.evaluar(o, [c for r in P.leer_varios([rep]) for c in r.compromisos], p)
    assert e.estado != excel3.PAGADA and e.union != "codigo"


def test_excel3_solo_cuenta_su_parroquia_y_dice_no_se_reviso(tmp_path, datos):
    """Caso real: el DA-UEC-2025-112 cubre 7 parroquias; se quitaban obras de Alpachaca con lo pagado en Sagrario, sin
    haber bajado Alpachaca. Ahora cada obra solo mira su parroquia y, si no se bajó, dice «No se revisó»."""
    from app import excel3, nucleo
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _cambiar_textos(_reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)]),
        {"PRUEBA NORTE": "OTRA PARROQUIA"})
    estados = {e.obra.numero: e for e in excel3.evaluar_todas(p, [rep])}
    assert estados["1"].estado == excel3.NO_REVISADA and "No se revisó" in estados["1"].detalle
    assert not any(e.estado == excel3.PAGADA for e in estados.values())


def test_union_por_nombre_es_dudosa_y_se_recuerda(tmp_path, datos):
    """Una unión solo por nombre nunca quita una obra; David la confirma una vez y el programa la recuerda."""
    from app import excel3, nucleo, uniones
    from app import pagos_smartgob as P
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000002", "AH/ 002 CUBIERTA DE CANCHA BARRIO TRES", "CUBIERTA", 500.0, 500.0)])
    o3 = next(x for x in p.obras if x.numero == "3")
    o3.valores = {2025: 500}
    comps = [c for r in P.leer_varios([rep]) for c in r.compromisos]
    e = excel3.evaluar(o3, comps, p, confirmadas={})
    assert e.estado == excel3.POR_CONFIRMAR and e.union == uniones.POR_CONFIRMAR
    k = uniones.clave(comps[0], o3.parroquia, o3.obra)
    uniones.guardar(k, "si", "prueba")
    assert excel3.evaluar(o3, comps, p).estado == excel3.PAGADA          # confirmada: ahora sí se quita
    uniones.guardar(k, "no")
    assert excel3.evaluar(o3, comps, p).estado == excel3.NO_ESTA        # usted dijo que no es: no se propone más
    # en el tablero sale como dudosa y con su clave para confirmarla
    uniones.guardar(k, "")
    d = P.pagos_web(p, [rep])
    x = next(i for i in d["items"] if i["certificacion"].startswith("0000002"))
    assert x["union"] == uniones.POR_CONFIRMAR and x["clave"] and d["dudosas"]["n"] >= 1


def test_codigo_mal_escrito_en_smartgob_se_propone():
    """Casos reales: DA-UEC-226-125 (Ambuquí) y DSA-UEC-2026-092 (Sagrario)."""
    from app import uniones as U
    assert U.parecido("DA-UEC-226-125", "DA-UEC-2026-125") and U.parecido("DSA-UEC-2026-092", "DA-UEC-2026-092")
    assert not U.parecido("DA-UEC-2026-116", "DA-UEC-2025-116")          # otro año: otro contrato
    assert not U.parecido("SP-023-PSM-2025", "023-PSM-2025") and not U.parecido("026-PSM-2026", "025-PSM-2026")
    assert U.misma_parroquia("EL SAGRARIO", "SAGRARIO") and not U.misma_parroquia("SAGRARIO", "SAN FRANCISCO")


def test_pagos_muestra_solo_obras_de_su_parroquia(tmp_path):
    """Caso real: el pago del DA-UEC-2025-112 en Sagrario mostraba una obra de Alpachaca."""
    from types import SimpleNamespace
    from app import pagos_smartgob as P
    a = SimpleNamespace(parroquia="LOMA VERDE", obra="Construcción de cancha ficticia", barrio="")
    b = SimpleNamespace(parroquia="CERRO ALTO", obra="Casa barrial del cerro", barrio="")
    proy = SimpleNamespace(obras=[b, a], ruta_contratos=None, filas=[
        {"parroquia": "CERRO ALTO", "obra": b.obra, "contrato": "DA-UEC-2025-901", "convenio": ""},
        {"parroquia": "LOMA VERDE", "obra": a.obra, "contrato": "DA-UEC-2025-901", "convenio": ""}])
    rep = P.leer_reporte(_reporte_smartgob(tmp_path / "aux 2026.xlsx"))
    dentro, _f = P.cruzar(rep.compromisos, P.matrices_de(proy), {})
    assert dentro["LOMA VERDE"][0][1] == ["Construcción de cancha ficticia"]


def test_reporte_cortado_se_avisa_y_se_vuelve_a_pedir(tmp_path):
    from app import pagos_smartgob as P
    from app import smartgob as S
    ruta = _reporte_smartgob(tmp_path / "Auxiliares egresos PP 2026 parte 01.xlsx")
    wb = openpyxl.load_workbook(ruta)
    ws = wb.active
    ws.delete_rows(ws.max_row - 1, 2)                     # sin «Total por PARTIDA» ni «Total GENERAL»
    wb.save(ruta)
    rep = P.leer_reporte(ruta)
    assert not rep.completo and rep.incompletas and any("INCOMPLETO" in a for a in rep.avisos)
    assert S.revisar_excel(ruta, "2026")[0] == "incompleto" and not S.sirve(ruta)


def test_revisar_excel_de_otro_anio_o_de_otras_partidas(tmp_path):
    from app import smartgob as S
    bueno = _reporte_smartgob(tmp_path / "a.xlsx")
    assert S.revisar_excel(bueno, "2026", ["F211.312.000.730605.901 - PRESUPUESTO PARTICIPATIVO PARROQUIA LOMA VERDE"])[0] == "bueno"
    assert S.revisar_excel(bueno, "2025")[0] == "otro_anio"
    estado, motivo, trae = S.revisar_excel(bueno, "2026", ["X"], anterior=None)
    assert estado == "bueno"                              # no se puede comparar: no se rechaza por eso
    assert S.revisar_excel(bueno, "2026", ["X"], anterior=trae)[0] == "otras_partidas"   # el mismo grupo otra vez


def test_pdf_y_excel_del_mismo_anio_cerrado_no_se_suman(tmp_path):
    from app import pagos_smartgob as P
    import app.auxiliar_pdf as A
    pdf = tmp_path / "Auxiliar Gastos 2023.pdf"
    pdf.write_bytes(b"%PDF-1.4 ficticio")
    xl = _reporte_obras(tmp_path / "aux 2023.xlsx", 2023, [("0000009", "AH/ 009 X", "CONTRATO NO. DA-UEC-2099-001",
                                                           100.0, 100.0)])
    orig = A.lineas
    A.lineas = lambda ruta: _PDF_2023
    try:
        reps = P.leer_varios([str(pdf), xl])
    finally:
        A.lineas = orig
    assert all(r.es_pdf for r in reps if r.compromisos)
    assert any("se usa el PDF" in a for r in reps for a in r.avisos)


def test_actualizar_guarda_lo_anterior_y_dice_que_cambio(tmp_path):
    """Un año vivo se vuelve a bajar en «actualizando»; al completarse, lo de antes pasa a «anteriores» (no se borra) y
    se anota qué cambió."""
    import json
    from app import smartgob as S
    viejo = _reporte_smartgob(tmp_path / "Auxiliares egresos PP 2026 parte 01.xlsx")
    viejo.with_suffix(".txt").write_text("P1", encoding="utf-8")
    act = S.carpeta_actualizando(tmp_path, "2026")
    nuevo = _cambiar_textos(_reporte_smartgob(act / "Auxiliares egresos PP 2026 parte 01.xlsx"), {})
    wb = openpyxl.load_workbook(nuevo)
    for fila in wb.active.iter_rows():
        if fila[3].value and str(fila[3].value).startswith("CE00000001"):
            fila[26].value = 3000.0                          # pago más alto: un pago nuevo
    for fila in wb.active.iter_rows():
        if fila[1].value in ("Total por PARTIDA:", "Total GENERAL:"):
            fila[26].value = 3100.0
    wb.save(nuevo)
    Path(nuevo).with_suffix(".txt").write_text("P1", encoding="utf-8")
    (act / "Partidas 2026.json").write_text(json.dumps(["P1"]), encoding="utf-8")
    assert S.ya_bajado(act, "2026")["completo"]
    r = S.cerrar_ronda(tmp_path, "2026")
    assert r["terminado"] and r["cuadra"] and any("Pago nuevo" in c for c in r["cambios"])
    assert (tmp_path / "Auxiliares egresos PP 2026 parte 01.xlsx").exists() and not act.exists()
    assert list((tmp_path / "anteriores").rglob("Auxiliares egresos PP 2026 parte 01.xlsx"))      # lo de antes
    assert S.ultima_actualizacion(tmp_path)["2026"] and S.archivos_vigentes(tmp_path)
    assert S.anios_vivos()[0] == "2025"


def test_smartgob_nunca_guarda_la_clave():
    """David 22/12: «Nunca guardar mi clave». El recorrido no escribe claves y la ventana ya no tiene «Mi usuario...»."""
    import inspect
    from app import smartgob as S
    from app import ventana
    assert "M.entrar" not in S.JS and "credenciales.leer" not in inspect.getsource(S)
    assert "credenciales.guardar" not in inspect.getsource(ventana) and "Mi usuario" not in inspect.getsource(ventana)
    assert "credenciales.olvidar" in inspect.getsource(S.Recorrido.correr)


def test_excel3_es_copia_fiel_solo_totales_a_formula(tmp_path, datos, matriz_danada):
    """David 22/12: el Excel 3 es copia fiel con los totales en fórmula; lo demás que encuentre Reparar solo se avisa."""
    from app import excel3, nucleo
    p = nucleo.cargar(None, matriz_danada, datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 10.0, 0.0)])
    ruta = excel3.armar(p, [rep], tmp_path / "Exportados")
    wb = openpyxl.load_workbook(ruta)
    assert wb["PRUEBA NORTE"]["G8"].value == "=SUM(G5:G6)"     # como en su matriz (Reparar lo alargaría)
    assert wb["PRUEBA NORTE"]["H6"].value == "=-H6"
    textos = [str(c.value) for f in wb["REVISAR"].iter_rows() for c in f if c.value]
    assert any("No se cambió" in t and "G8" in t for t in textos)
    cab = [c.value for c in next(r for r in wb["ESTADO DE PAGO"].iter_rows() if r[0].value == "Parroquia")]
    for t in ("Asignado (su matriz)", "Certificado", "Comprometido", "Pagado", "Saldo por pagar",
              "Qué tan segura es la unión", "De dónde sale cada número"):
        assert t in cab


def test_tablero_confirma_uniones_y_tiene_obras_con_filtros(datos, tmp_path):
    import urllib.request
    from app import nucleo, servidor, uniones
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000002", "AH/ 002 CUBIERTA DE CANCHA BARRIO TRES", "CUBIERTA", 500.0, 500.0)])
    s = servidor.Servidor()
    s.estado.archivos_pagos = lambda: [rep]
    try:
        base = f"http://127.0.0.1:{s.http.server_address[1]}"

        def pedir(ruta, cuerpo=None):
            req = urllib.request.Request(base + ruta, data=json.dumps(cuerpo).encode() if cuerpo is not None else None,
                                         headers={"X-Clave": s.clave, "Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as r:
                return json.loads(r.read())
        s.estado.poner(p)
        d = pedir("/api/pagos")
        x = next(i for i in d["items"] if i["union"] == uniones.POR_CONFIRMAR)
        assert d["revisadas"]["PRUEBA NORTE"] == [2025]
        assert pedir("/api/union", {"clave": x["clave"], "respuesta": "si", "texto": x["obra"]})["ok"]
        assert uniones.respuesta(uniones.leer(), x["clave"]) == "si"
        d2 = pedir("/api/pagos")
        assert next(i for i in d2["items"] if i["clave"] == x["clave"])["union"] == uniones.CONFIRMADA
        js = urllib.request.urlopen(base + "/app.js", timeout=10).read()
        assert b"vistaObras" in js and b"/api/union" in js and b"f-estado" in js
    finally:
        s.apagar()


def test_resumen_de_smartgob_en_palabras():
    from app import ventana
    t = ventana.resumen_smartgob({"resumen": {
        "2025": {"terminado": True, "partidas": 12, "archivos": 3, "cuadra": True, "antes": "2026-12-21 10:00",
                 "cambios": ["Pago nuevo · SAGRARIO: compromiso 1"], "fallaron": []},
        "2026": {"terminado": False, "partidas": 5, "fallaron": ["Año 2026, parte 2 de 3: SmartGob no entregó el Excel"]}},
        "faltan": []})
    assert "cuadran al centavo" in t and "1 cambios" in t and "quedó a medias" in t and "✗" in t and "Siguiente" in t

def test_quipux_avanzada_numero_de_la_columna_y_paginas_sin_paginador(datos):
    """3.41 (David 21/12: «busca pero solo muy pocos»): el número sale de su columna aunque mostrar_documento()
    traiga otra cosa, se siguen pidiendo páginas llenas aunque el paginador no tenga enlaces conocidos, y se
    busca mes por mes de 2023 a hoy."""
    import datetime as _dt
    from app import quipux_web as QX

    def pagina(n, ultima):
        filas = "".join(
            f"<tr><td>IMI-X-2024-{n:02d}{i:02d}-M</td><td><a href='javascript:mostrar_documento(\"{n}{i:03d}\",\"1\")'>"
            f"</a></td><td>2024-03-0{1 + i % 9}</td><td></td><td>Presupuesto participativo {n}-{i}</td></tr>"
            for i in range(20 if n < ultima else 7))
        return ("<table><tr><th>No. Documento</th><th></th><th>Fecha Documento</th><th>No. de Referencia</th>"
                f"<th>Asunto</th></tr>{filas}</table><a href=\"javascript:pag('otra_pagina=2')\">&gt;</a>")

    class Tab:
        def __init__(self):
            self.pedidos = []

        def evaluar(self, expr, espera=20, promesa=False):
            import json as _j
            import re as _re
            url = _j.loads(_re.search(r"\)\((\".*\")\)\s*$", expr.strip()).group(1))
            self.pedidos.append(url)
            if "txt_texto=participativo" in url and "txt_fecha_desde=2024-03-01" in url:
                n = int((_re.search(r"adodb_next_page=(\d+)", url) or [0, 1])[1])
                return {"ok": True, "status": 200, "data": pagina(n, 4) if n <= 4 else pagina(4, 4)}
            return {"ok": True, "status": 200, "data": "<table></table>"}
    tab = Tab()
    s = QX.Sesion(tab, QX.URL, dormir=lambda x: None)
    docs, faltan = QX.buscar_avanzada(s, "busqueda/busqueda.php", {}, terminos=("participativo",),
                                      rangos=QX._rangos_mensuales(2024, _dt.date(2024, 4, 15)))
    assert not faltan and len(docs) == 3 * 20 + 7                 # no se juntan en uno; las 4 páginas
    assert all(d["numero"].startswith("IMI-X-2024-") for d in docs)
    r = QX._rangos_mensuales(2023, _dt.date(2026, 12, 21))
    assert r[0] == ("2023-01-01", "2023-01-31") and ("2024-02-01", "2024-02-29") in r
    assert r[-1] == ("2026-12-01", "2026-12-21") and len(r) == 48


def test_quipux_avanzada_sigue_total_de_quipux():
    from app import quipux_web as QX
    assert QX.total_avanzada("Registros encontrados: <b>1.234</b>") == 1234
    assert QX.hay_otra_pagina("Página 1 / 3", 1) and not QX.hay_otra_pagina("Página 3 / 3", 3)
    assert QX.hay_otra_pagina("x adodb_next_page=7 y", 6) and QX.param_pagina("a busq_next_page=2") == "busq_next_page"


def test_obras_que_no_aparecen_en_ningun_lado(tmp_path, datos):
    """David 21/12: de su matriz 1, qué obras no aparecen ni en Quipux, ni en convenios, ni en SmartGob."""
    from app import nucleo, sin_rastro
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)])
    por_num = {o.numero: o for o in p.obras}
    p.quipux = [{"numero": "IMI-X-2025-0001-M", "ids": [por_num["3"].id]}]
    p.convenios_web = []
    res = sin_rastro.revisar(p, [rep])
    r = {f["obra"].numero: f for f in res["filas"]}
    assert not r["1"]["ninguno"] and r["1"]["smartgob"].startswith("Pagada")
    assert not r["3"]["ninguno"] and r["3"]["quipux"] == ["IMI-X-2025-0001-M"]
    assert r["2"]["ninguno"]
    assert res["revisado"] == {"quipux": True, "convenios": False, "smartgob": True, "finanzas": False, "sercop": True}
    ruta = sin_rastro.excel(res, tmp_path / "Exportados")
    wb = openpyxl.load_workbook(ruta)
    assert r["1"]["veredicto"] == sin_rastro.BIEN and r["2"]["veredicto"] == sin_rastro.NADA
    assert "RESUMEN" in wb.sheetnames and "NO ESTÁN EN SU MATRIZ" in wb.sheetnames
    textos = [c.value for f in wb["NO APARECEN"].iter_rows() for c in f]
    assert por_num["2"].obra in textos and por_num["1"].obra not in textos and "No se revisó" in textos
    assert len(list(wb["TODAS"].iter_rows())) > len(list(wb["NO APARECEN"].iter_rows()))


def test_revisar_mi_matriz_dice_que_no_cuadra(tmp_path, datos):
    from app import nucleo, sin_rastro
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    por_num = {o.numero: o for o in p.obras}
    o3 = por_num["3"]
    p.quipux = [{"numero": "IMI-X-2025-0009-M", "tipo": "Cambio de priorización", "ids": [o3.id]},
                {"numero": "IMI-X-2025-0010-M", "tipo": "Priorización", "parroquia": o3.parroquia, "ids": [],
                 "asunto": "Priorización obra nueva"}]
    p.convenios_web = [{"codigo": "001-PS-2025", "monto": 99999.0, "ids": [o3.id], "es_pp": True,
                        "cuadra": "No coincide: la matriz tiene $ 1.000,00 (2025)"},
                       {"codigo": "002-PS-2025", "titulo": "Convenio obra X", "es_pp": True, "ids": [],
                        "parroquia": o3.parroquia, "relacion": "Está en un FI (todavía no en la matriz)"}]
    res = sin_rastro.revisar(p, [])
    r = next(f for f in res["filas"] if f["obra"].numero == "3")
    assert r["veredicto"] == sin_rastro.REVISAR
    assert any("001-PS-2025" in m and "no coincide" in m for m in r["motivos"])
    assert any("cambio de priorización" in m for m in r["motivos"])
    assert {x["fuente"] for x in res["fuera"]} == {"Convenio (página del Municipio)", "Quipux IMI-X-2025-0010-M"}
    wb = openpyxl.load_workbook(sin_rastro.excel(res, tmp_path))
    assert any("001-PS-2025" in str(c.value) for f in wb["REVISAR"].iter_rows() for c in f)


def test_quipux_buscar_solo_las_obras_que_faltan(tmp_path, monkeypatch):
    """David 21/12: buscar en Quipux solo las obras que no aparecen, por su barrio y sus años; no repetir."""
    import datetime as _dt
    from types import SimpleNamespace as O
    from app import quipux_web as QX
    assert QX.clave_barrio("BARRIO SAN JOSÉ DE CHORLAVÍ") == "SAN JOSE DE CHORLAVI"
    assert QX.clave_barrio("Sector Centro") == "" and QX.clave_barrio("COMUNIDAD LA ESPERANZA, SECTOR 2") == "LA ESPERANZA"
    obras = [O(barrio="Barrio Los Olivos", valores={"2024": 1000, "2025": 0}, obra="Adoquinado calle 1"),
             O(barrio="BARRIO LOS OLIVOS", valores={"2025": 500}, obra="Cubierta"),
             O(barrio="Sector", valores={"2024": 1}, obra="x")]
    b = QX.busquedas_faltantes(obras, _dt.date(2026, 12, 21))
    assert b == [("LOS OLIVOS", [2023, 2024, 2025])]
    tab = _AvanzadaFalsa()
    s = QX.Sesion(tab, QX.URL, dormir=lambda x: None)
    docs, faltan = QX.buscar_faltantes(s, "busqueda/busqueda.php", {}, obras, hoy=_dt.date(2026, 12, 21))
    pedidos = [u for u in tab.pedidos if "paginador" in u]
    assert not faltan and len(pedidos) == 3 and all("txt_texto=LOS+OLIVOS" in u for u in pedidos)
    tab.pedidos.clear()
    QX.buscar_faltantes(s, "busqueda/busqueda.php", {}, obras, hoy=_dt.date(2026, 12, 21))
    assert not tab.pedidos                                     # ya se buscaron: no se repite


def test_quipux_se_une_a_la_obra_por_el_barrio(datos):
    from app import nucleo
    from app import quipux_web as QX
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    o = next(x for x in p.obras if QX.clave_barrio(x.barrio))
    d = {"documentos": [{"id": "1", "numero": "IMI-X-1", "fecha": "2025-01-01",
                         "asunto": f"Solicitud de {o.obra} en el barrio {o.barrio}"}]}
    v = QX.vincular(d, p)
    assert v and o.id in v[0]["ids"]


def test_revisar_mi_matriz_dice_no_se_reviso_si_la_parroquia_no_se_bajo(tmp_path, datos):
    """«Revisar mi matriz» no dice «No aparece en ningún lado» si SmartGob no se bajó para esa parroquia."""
    from app import nucleo, sin_rastro
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _cambiar_textos(_reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)]),
        {"PRUEBA NORTE": "OTRA PARROQUIA"})
    res = sin_rastro.revisar(p, [rep])
    f = next(x for x in res["filas"] if x["obra"].numero == "1")
    assert f["veredicto"] != sin_rastro.NADA and f["smartgob"].startswith("No se revisó")


def test_finanzas_smartgob_excel_con_lo_del_pp_y_donde_esta_cada_obra(tmp_path, datos, monkeypatch):
    """David 22/12: «que explore bien SmartGob y me dé más información financiera»."""
    import json as _json
    from app import finanzas, nucleo, pagos_smartgob, smartgob
    monkeypatch.setattr(smartgob, "carpeta", lambda: tmp_path / "SmartGob")
    fin = smartgob.carpeta_finanzas()
    # cédula: título del reporte, títulos repetidos en cada página, una partida del PP y otra que no
    wb = openpyxl.Workbook()
    cab = ["Partida", "Descripción", "Codificado", "Comprometido", "Devengado", "Pagado", "Saldo"]
    for r in ([None, "CÉDULA PRESUPUESTARIA DE GASTOS 2025"], [], cab,
              ["F211.312.000.730605.901", "PRESUPUESTO PARTICIPATIVO PARROQUIA PRUEBA NORTE", 5000, 3500, 3000, 3000, 1500],
              cab, ["F111.110.000.510105.001", "REMUNERACIONES", 90000, 80000, 80000, 80000, 10000]):
        wb.active.append(r)
    wb.save(fin / "Cedula presupuestaria 2025.xlsx")
    wb = openpyxl.Workbook()
    for r in (["Nro. Compromiso", "Fecha", "Beneficiario", "Descripción", "Monto"],
              ["0000001-2025", "2025-03-01", "CONTRATISTA", "CONTRATO DA-UEC-2099-001 CASA COMUNAL", 3000],
              ["0009999-2025", "2025-03-02", "OTRO", "PAPELERÍA", 50]):
        wb.active.append(r)
    wb.save(fin / "Compromisos 2025.xlsx")
    (fin / "Avance POA.json").write_text(_json.dumps([
        {"periodo": 2026, "codigo_actividad": "A1", "actividad": "PRESUPUESTO PARTICIPATIVO PRUEBA NORTE",
         "enero_planificado": 10, "enero_ejecutado": 5, "total_acumulado_planificado": 100,
         "total_acumulado_ejecutado": 40},
        {"periodo": 2026, "codigo_actividad": "A2", "actividad": "LIMPIEZA DE CALLES"}]), encoding="utf-8")
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)])
    comp = [c for r in pagos_smartgob.leer_varios([rep]) for c in r.compromisos]
    ruta = finanzas.armar_excel(fin, tmp_path / "Exportados", p, comp)
    wb = openpyxl.load_workbook(ruta)
    assert ruta.name.startswith("FINANZAS SMARTGOB")
    assert {"RESUMEN", "DONDE ESTA CADA OBRA", "Cedula presupuestaria 2025", "Compromisos 2025",
            "AVANCE POA"} <= set(wb.sheetnames)
    textos = lambda h: [c.value for f in wb[h].iter_rows() for c in f if c.value is not None]  # noqa: E731
    ced = textos("Cedula presupuestaria 2025")
    assert "PRESUPUESTO PARTICIPATIVO PARROQUIA PRUEBA NORTE" in ced and "REMUNERACIONES" not in ced
    assert ced.count("Codificado") == 1                                  # títulos repetidos se quitan
    assert "PAPELERÍA" not in textos("Compromisos 2025")                  # solo lo del PP (por la partida o el número)
    donde = textos("DONDE ESTA CADA OBRA")
    assert any("DA-UEC-2099-001" in str(t) for t in donde) and "Compromisos 2025" in donde
    poa = textos("AVANCE POA")
    assert "PRESUPUESTO PARTICIPATIVO PRUEBA NORTE" in poa and "LIMPIEZA DE CALLES" not in poa


def test_finanzas_se_bajan_una_vez_y_el_anio_abierto_cada_semana(tmp_path, monkeypatch):
    import os
    import time as _t
    from app import smartgob
    monkeypatch.setattr(smartgob, "carpeta", lambda: tmp_path)
    anio_abierto = _t.strftime("%Y")
    todos = smartgob.finanzas_pendientes(["2025", anio_abierto])
    assert len(todos) == 2 * len(smartgob.OTROS_REPORTES)
    for anio in ("2025", anio_abierto):
        for _p, nombre in smartgob.OTROS_REPORTES:
            smartgob.ruta_finanzas(nombre, anio).write_bytes(b"PK")
    assert smartgob.finanzas_pendientes(["2025", anio_abierto]) == []          # la segunda vez no se repite
    viejo = _t.time() - 8 * 86400
    for x in smartgob.carpeta_finanzas().glob("*"):
        os.utime(x, (viejo, viejo))
    pend = smartgob.finanzas_pendientes(["2025", anio_abierto])
    if anio_abierto != "2025":
        assert {a for a, _p, _n in pend} == {anio_abierto}                    # el año cerrado no se vuelve a bajar
    assert len(smartgob.finanzas_pendientes(["2025"], forzar=True)) == len(smartgob.OTROS_REPORTES)


def test_smartgob_baja_los_otros_reportes_con_tipo_y_periodo(tmp_path, monkeypatch):
    from app import smartgob
    monkeypatch.setattr(smartgob, "carpeta", lambda: tmp_path)
    r = smartgob.Recorrido.__new__(smartgob.Recorrido)
    r.bajadas = tmp_path / "bajando"
    r.bajadas.mkdir()
    r.bitacora, r.respuestas, r.t_tipo, r.dir = [], {}, "Tipo de Reporte:", tmp_path
    elegidos, n = [], [0]
    tipos = ["REPORTE DE CEDULA PRESUPUESTARIA", "REPORTE DE REGISTROS DE COMPROMISOS",
             "REPORTE DE REFORMAS AL PRESUPUESTO"]

    def archivo(*a):
        n[0] += 1
        x = r.bajadas / f"reporte{n[0]}.xlsx"
        x.write_bytes(b"PK")
        return x
    for nombre, f in {"parado": lambda: False, "decir": lambda *a, **k: None, "sesion_cerrada": lambda: False,
                      "es_la_pantalla": lambda: True, "opciones_de": lambda t, filtro="": tipos,
                      "elegir": lambda t, v, **k: elegidos.append(v), "esperar_ajax": lambda *a: None,
                      "titulo": lambda c, e=15: "Período:", "js": lambda c, e=15: "EXCEL" in c,
                      "_pestanas": lambda: [], "_esperar_archivo": archivo, "poa_metabase": lambda: None,
                      "_guardar_pantalla": lambda *a: None}.items():
        setattr(r, nombre, f)
    problemas = r.bajar_finanzas(["2025"])
    assert elegidos[:2] == ["REPORTE DE CEDULA PRESUPUESTARIA", "2025"]
    hechos = sorted(x.name for x in smartgob.carpeta_finanzas().glob("*.xlsx"))
    assert hechos == ["Cedula presupuestaria 2025.xlsx", "Compromisos 2025.xlsx", "Reformas 2025.xlsx"]
    assert len(problemas) == len(smartgob.OTROS_REPORTES) - 3 and all("no tiene ese reporte" in p for p in problemas)
    elegidos.clear()
    assert r.bajar_finanzas(["2025"]) == [p for p in problemas] and "REPORTE DE CEDULA PRESUPUESTARIA" not in elegidos


def test_revisar_mi_matriz_dice_de_donde_sale_cada_celda(tmp_path, datos, monkeypatch):
    """David 22/12: «si quiero saber de dónde son las celdas que aún no identifica el programa, ¿me lo dice?»"""
    from app import nucleo, sin_rastro, smartgob
    monkeypatch.setattr(smartgob, "carpeta", lambda: tmp_path / "SmartGob")
    wb = openpyxl.Workbook()
    for r in (["Nro. Compromiso", "Beneficiario", "Descripción", "Monto"],
              ["0000001-2025", "CONTRATISTA", "CASA COMUNAL", 3000]):
        wb.active.append(r)
    wb.save(smartgob.carpeta_finanzas() / "Compromisos 2025.xlsx")
    p = nucleo.cargar(None, datos["parroquias"], datos["contratos"], datos["sercop"])
    rep = _reporte_obras(tmp_path / "aux 2025.xlsx", 2025, [
        ("0000001", "AH/ 001 CASA COMUNAL", "PAGO.- CONTRATO NO. DA-UEC-2099-001", 3000.0, 3000.0)])
    p.quipux, p.convenios_web = [], []
    res = sin_rastro.revisar(p, [rep])
    assert res["revisado"]["finanzas"]
    r = {f["obra"].numero: f for f in res["filas"]}
    assert "Compromisos 2025" in r["1"]["finanzas"]
    c1 = [x for x in r["1"]["celdas"] if x["anio"] == "2025"]
    assert c1 and any(f.startswith("SmartGob") for f in c1[0]["fuentes"])
    assert any(f.startswith("Reportes financieros") for f in c1[0]["fuentes"])
    assert c1[0]["celda"][0].isalpha() and c1[0]["celda"].endswith(str(r["1"]["obra"].fila))
    assert all(not x["fuentes"] for x in r["2"]["celdas"])
    wb = openpyxl.load_workbook(sin_rastro.excel(res, tmp_path / "Exportados"))
    textos = [c.value for f in wb["CELDAS"].iter_rows() for c in f if c.value is not None]
    assert "Ninguna fuente" in textos and any("Reportes financieros: Compromisos 2025" in str(t) for t in textos)
    resumen = [c.value for f in wb["RESUMEN"].iter_rows() for c in f if c.value is not None]
    assert "Fuentes en las que se buscó" in resumen


def test_revisar_mi_matriz_avisa_y_no_se_repite(datos, tmp_path, monkeypatch):
    """David 23/12: «le hago clic y no sale nada, solo se queda ahí»: dice qué hace, cuánto falta y cuándo termina."""
    import os
    import time
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from app import nucleo, sin_rastro, ventana
    monkeypatch.setattr(ventana.QTimer, "singleShot", lambda *a, **k: None)
    monkeypatch.setattr(ventana.rutas, "carpeta_trabajo", lambda: tmp_path)
    w = ventana.Ventana()
    avisos, abiertos, veces, real = [], [], [], sin_rastro.revisar
    monkeypatch.setattr(w, "aviso", lambda texto, *a: avisos.append(texto))
    monkeypatch.setattr(w, "error", lambda texto, *a: avisos.append("ERROR " + texto))
    monkeypatch.setattr(w, "_abrir_archivo", abiertos.append)
    monkeypatch.setattr(w, "_archivos_smartgob", lambda: [])
    monkeypatch.setattr(sin_rastro, "revisar", lambda *a, **k: (veces.append(1), time.sleep(0.3), real(*a, **k))[-1])

    def esperar():
        fin = time.time() + 30
        while w._revisando and time.time() < fin:
            app.processEvents()
            time.sleep(0.01)
        assert not w._revisando
    try:
        w.mostrar(nucleo.cargar(None, datos["parroquias"], None, datos["sercop"]))
        w.excel_sin_rastro()
        assert "Revisando su matriz" in w.estado.text() and w.barra.maximum() == 0
        w.excel_sin_rastro()                                     # segundo clic: avisa, no empieza otra
        assert "Ya se está revisando" in avisos[-1]
        esperar()
        assert len(veces) == 1 and len(abiertos) == 1 and Path(abiertos[0]).exists()
        assert avisos[-1].startswith("Listo.")
        monkeypatch.setattr(sin_rastro, "revisar", lambda *a, **k: 1 / 0)
        w.excel_sin_rastro()
        esperar()
        assert avisos[-1].startswith("ERROR No se pudo revisar")
    finally:
        w.close()


def test_revisar_dice_cuanto_falta(datos):
    from app import nucleo, sin_rastro
    p = nucleo.cargar(None, datos["parroquias"], None, datos["sercop"])
    pasos = []
    sin_rastro.revisar(p, [], None, lambda i, n, t: pasos.append((i, n)))
    assert pasos[0] == (0, 0) and pasos[-1] == (len(p.obras), len(p.obras))


def test_parecido_rapido_da_lo_mismo():
    """3.49: la comparación con memoria y descarte previo da igual que la original."""
    from difflib import SequenceMatcher
    from app import cruce
    pal = ["FEBERERO", "FEBRERO", "BATERIAS", "BATERIA", "CASA", "CASAS", "COMUNAL", "ADOQUINADO", "ADOQUIN"]
    for a in pal:
        for b in pal:
            assert cruce._casi_igual(a, b) == (SequenceMatcher(None, a, b).ratio() >= 0.85)


# ------------------------------------------------------------------ 3.50: buscar en el SERCOP las obras sin proceso
def _obra(par, fila, barrio, obra, valores):
    from app import lectura as L
    return L.Obra(parroquia=par, seccion="", hoja=par, fila=fila, numero=str(fila), barrio=barrio, obra=obra,
                  sector="", valores=valores)


def _proy(obras, sercop, filas=None):
    import types
    return types.SimpleNamespace(obras=obras, sercop=sercop, filas=filas or [], quipux=[], convenios_web=[])


_P = "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA"


def test_buscar_sercop_encuentra_la_obra_con_otro_nombre():
    """David 23/12 (su jefa): en el SERCOP el nombre cambia; buscar por sector, parroquia y palabras parecidas."""
    from app import buscar_sercop as BS
    o = _obra("CARANQUI", 30, "PARROQUIA", "Aporte para cambio de cubierta de la Unidad Eduactiva Agustín Cueva Dávila",
              {2025: 15000.0})
    otra = _obra("CARANQUI", 31, "LA FLORIDA", "Adoquinado de la calle principal", {2025: 9000.0})
    sercop = {
        "LICO-GADM-IBARRA-2026-003": {"descripcion": "INTERVENCIÓN EN LAS UNIDADES EDUCATIVAS AGUSTÍN CUEVA DÁVILA, "
                                      "YAHUARCOCHA Y CARANQUI PARROQUIAS SAN FRANCISCO, ALPACHACA Y CARANQUI",
                                      "fecha": "2026-07-24", "monto": "866195.41", "comprador": _P},
        "COTO-GADM-IBARRA-2025-011": {"descripcion": "ADOQUINADO DE CALLES EN LA PARROQUIA ALPACHACA",
                                      "fecha": "2025-05-01", "monto": "9000", "comprador": _P},     # otra parroquia
        "COTO-GADM-IBARRA-2019-001": {"descripcion": "CUBIERTA UNIDAD EDUCATIVA AGUSTIN CUEVA CARANQUI",
                                      "fecha": "2019-01-01", "monto": "1", "comprador": _P},        # año muy lejos
    }
    lista = BS.buscar(_proy([o, otra], sercop), confirmadas={})
    x = next(r for r in lista if r["fila"] == 30)
    assert x["estado"] == "Candidato fuerte" and x["candidatos"][0]["proceso"] == "LICO-GADM-IBARRA-2026-003"
    assert "cueva" in x["candidatos"][0]["por_que"] and "parroquia CARANQUI" in x["candidatos"][0]["por_que"]
    assert all(c["proceso"] != "COTO-GADM-IBARRA-2019-001" for c in x["candidatos"])
    y = next(r for r in lista if r["fila"] == 31)
    assert all(c["proceso"] != "COTO-GADM-IBARRA-2025-011" for c in y["candidatos"])   # nombra otra parroquia
    assert BS.raiz("ADOQUINADO") == BS.raiz("ADOQUINES") and BS.raiz("TECHADO") == BS.raiz("CUBIERTA")


def test_buscar_sercop_recuerda_si_y_no_y_revisar_mi_matriz_lo_usa(tmp_path):
    from app import buscar_sercop as BS
    from app import sin_rastro, uniones
    o = _obra("SAN FRANCISCO", 12, "YACUCALLE", "Adecuación de aceras y bordillos de la calle Obispo Mosquera",
              {2026: 10083.34})
    o2 = _obra("SAN FRANCISCO", 13, "ROMERILLO", "Arreglo de la casa barrial", {2026: 5041.67})
    sercop = {
        "LICO-GADM-IBARRA-2026-012": {"descripcion": "CONSTRUCCIÓN DE ACERAS Y BORDILLOS CALLE OBISPO MOSQUERA "
                                      "BARRIO YACUCALLE PARROQUIA SAN FRANCISCO", "fecha": "2026-05-27",
                                      "monto": "88209.46", "comprador": _P},
        "LICO-GADM-IBARRA-2026-007": {"descripcion": "MANTENIMIENTO DE LA CASA COMUNAL ROMERILLO PARROQUIA SAN "
                                      "FRANCISCO", "fecha": "2026-04-24", "monto": "5000", "comprador": _P},
    }
    p = _proy([o, o2], sercop)
    lista = BS.buscar(p, confirmadas={})
    a, b = (next(r for r in lista if r["fila"] == f) for f in (12, 13))
    assert a["candidatos"][0]["proceso"] == "LICO-GADM-IBARRA-2026-012"
    assert b["candidatos"] and "comunal" in b["candidatos"][0]["por_que"]      # casa barrial = casa comunal
    uniones.guardar(a["candidatos"][0]["clave"], "si", o.obra)
    uniones.guardar(b["candidatos"][0]["clave"], "no", o2.obra)
    lista = BS.buscar(p)
    a, b = (next(r for r in lista if r["fila"] == f) for f in (12, 13))
    assert a["estado"] == "Confirmada por usted" and a["elegida"] == "LICO-GADM-IBARRA-2026-012"
    assert all(c["proceso"] != "LICO-GADM-IBARRA-2026-007" for c in b["candidatos"])   # «No es»: no vuelve
    res = sin_rastro.revisar(p, [])
    r = {f["obra"].fila: f for f in res["filas"]}
    assert not r[12]["ninguno"] and "confirmado por usted" in r[12]["sercop"]
    assert res["revisado"]["sercop"] is True
    wb = openpyxl.load_workbook(sin_rastro.excel(res, tmp_path))
    assert "SERCOP CANDIDATOS" in wb.sheetnames
    textos = [c.value for f in wb["SERCOP CANDIDATOS"].iter_rows() for c in f]
    assert "LICO-GADM-IBARRA-2026-012" in textos and "Confirmada por usted" in textos


def test_buscar_sercop_obras_con_proceso_escrito_no_se_buscan():
    from app import buscar_sercop as BS
    o = _obra("PRIORATO", 5, "CENTRO", "Cubierta de la cancha", {2025: 100.0})
    p = _proy([o], {"COTO-GADM-IBARRA-2025-001": {"descripcion": "CUBIERTA CANCHA PRIORATO", "fecha": "2025-01-01"}},
              filas=[{"id": o.id, "parroquia": "PRIORATO", "proceso": "COTO-GADM-IBARRA-2025-001"}])
    assert BS.buscar(p, confirmadas={}) == []
    assert BS.buscar(_proy([o], {}), confirmadas={}) == []                   # sin lista del SERCOP no se busca


def test_sercop_pide_otra_vez_lo_que_no_contesto_y_cuenta_por_anio(tmp_path, monkeypatch):
    """3.50: la lista de David salió con 74 procesos y nada de 2021-2022: segundo intento y conteo por año."""
    from app import sercop
    monkeypatch.setattr(sercop, "ESPERA", 0)
    monkeypatch.setattr(sercop.time, "sleep", lambda s: None)
    monkeypatch.setattr(sercop, "PALABRAS", ["OBRAS"])
    fallos = {"2098": 4}                        # 2098 no contesta las 4 veces del primer intento

    def abrir(req, timeout):
        anio = re.search(r"year=(\d{4})", req.full_url).group(1)
        if fallos.get(anio):
            fallos[anio] -= 1
            raise OSError("sin red")
        data = [] if "page=2" in req.full_url else [
            {"ocid": f"ocds-x-COTO-GADM-IBARRA-{anio}-001-1", "title": f"COTO-GADM-IBARRA-{anio}-001-1",
             "buyer": _P}]
        return _Resp(json.dumps({"pages": 1, "data": data}).encode())
    r = sercop.actualizar(None, tmp_path / "s", 2098, 2099, abrir=abrir)
    assert r["reintentadas"] == 1 and r["errores"] == 0
    assert r["por_anio"] == {2098: 1, 2099: 1} and r["procesos"] == 2
    fallos["2097"] = 99
    r = sercop.actualizar(None, tmp_path / "s2", 2097, 2097, abrir=abrir)
    assert r["errores"] == 1 and r["sin_respuesta"] == ["2097: obras"] and r["por_anio"] == {2097: 0}


def test_tablero_sercop_da_candidatos_y_se_renueva_al_confirmar():
    from app import servidor
    o = _obra("LITA", 4, "SAN FRANCISCO DE LITA", "Cubierta de la cancha de uso múltiple", {2025: 20000.0})
    p = _proy([o], {"COTO-GADM-IBARRA-2025-030": {"descripcion": "CUBIERTA DE LA CANCHA DE USO MULTIPLE BARRIO SAN "
                                                  "FRANCISCO DE LITA PARROQUIA LITA", "fecha": "2025-03-01",
                                                  "monto": "20500"}})
    e = servidor.Estado()
    e.proyecto, e.version = p, 1
    d = e.sercop()
    assert d["hay"] and d["obras"][0]["estado"] == "Candidato fuerte"
    e.confirmar_union(d["obras"][0]["candidatos"][0]["clave"], "si", o.obra)
    assert e.sercop()["obras"][0]["estado"] == "Confirmada por usted"
    e.proyecto = _proy([o], {})
    e.version += 1
    assert e.sercop() == {"hay": False, "motivo": "sin_sercop", "obras": []}


# ------------------------------------------------------------------ 3.51: revisión de lo último añadido
def _obra_num(claves=(), codigos=(), ident="A"):
    from app import finanzas as FZ
    from app import uniones as U
    cl = {FZ.clave_numero(c, n): f"{c} {n}" for c, n in claves}
    co = {U.normalizar(c): c for c in codigos}
    return {"id": ident, "parroquia": "P", "barrio": "B", "obra": "O", "claves": cl, "codigos": co,
            "numeros": set(cl.values()) | set(co.values())}


def _reporte(nombre, titulos, *filas, anio="2025"):
    return {"nombre": nombre, "anio": anio, "titulos": titulos, "filas": [list(f) for f in filas]}


def test_finanzas_no_confunde_certificacion_compromiso_ni_convenio():
    from app import finanzas as FZ
    cert = _reporte("Certificaciones", ["Número", "Descripción", "Monto"],
                    ["0000051-2025", "otra obra", 512025], ["0000088-2025", "la mía", 10])
    comp = _reporte("Compromisos", ["Número", "Certificación", "Descripción"],
                    ["0000051-2025", "0000088-2025", "la mía"], ["0000055-2025", "0000001-2025", "otra"])
    ref = _reporte("Reformas", ["Número", "Detalle"], ["0000051-2025", "reforma"],
                   ["0000009-2025", "SUBE EL COMPROMISO: 0000051-2025"])
    d = _obra_num([(FZ.COMP, "0000051-2025"), (FZ.CERT, "0000088-2025")], ["055-PSM-2025"])
    v = [(x["reporte"], x["fila"].split()[1]) for x in FZ.donde_esta([d], [cert, comp, ref])]
    assert sorted(v) == [("Certificaciones 2025", "0000088-2025"), ("Compromisos 2025", "0000051-2025"),
                         ("Reformas 2025", "0000009-2025")]


def test_finanzas_codigos_enteros_y_numero_sin_anio():
    from app import finanzas as FZ
    r = _reporte("Compromisos", ["Número", "Descripción"], ["0000041", "SP-048-PSM-2024"],
                 ["0000042", "DA-UEC-2025-115"], ["0000043", "PAGO DA-UEC-2025-112 PLANILLA 1"])
    d = _obra_num([(FZ.COMP, "0000041-2025")], ["DA-UEC-2025-112"])
    assert [x["fila"][8:15] for x in FZ.donde_esta([d], [r])] == ["0000041", "0000043"]
    assert not FZ.donde_esta([_obra_num([(FZ.COMP, "0000041-2024")])], [r])      # otro año, otro compromiso
    assert len(FZ.donde_esta([_obra_num([], ["SP-048-PSM-2024"])], [r])) == 1
    assert not FZ.donde_esta([_obra_num([], ["048-PSM-2024"])], [r])             # servicio SP no es convenio


def test_finanzas_formatos_del_excel():
    import datetime as _dt
    from app import finanzas as FZ
    wb = openpyxl.Workbook()
    FZ._hoja_tabla(wb, "X", "t", "s", ["Año", "Fecha", "Monto", "Detalle"],
                   [[2025, _dt.datetime(2025, 3, 1), 0.5, "malo\x0bfin", "sobra"]])
    f = next(f for f in wb["X"].iter_rows() if f[0].value == 2025)
    assert f[0].number_format == "General" and f[1].number_format == "dd/mm/yyyy" and "$" in f[2].number_format
    assert f[3].value == "malofin"


def test_finanzas_anio_cerrado_bajado_antes_de_terminar_se_renueva(tmp_path, monkeypatch):
    import os
    import time as _t
    from app import smartgob
    monkeypatch.setattr(smartgob, "carpeta", lambda: tmp_path)
    anio = str(int(_t.strftime("%Y")) - 1)
    x = smartgob.ruta_finanzas(smartgob.OTROS_REPORTES[0][1], anio)
    x.write_bytes(b"PK")
    nombres = lambda: {n for _a, _p, n in smartgob.finanzas_pendientes([anio])}  # noqa: E731
    assert smartgob.OTROS_REPORTES[0][1] not in nombres()
    mitad = _t.mktime((int(anio), 6, 1, 0, 0, 0, 0, 0, -1))
    os.utime(x, (mitad, mitad))
    assert smartgob.OTROS_REPORTES[0][1] in nombres()


def test_sercop_no_propone_solo_por_parroquia_y_sector_y_recuerda_puntajes(monkeypatch):
    from app import buscar_sercop as BS
    o = _obra("SAN FRANCISCO", 12, "YACUCALLE", "Adecuación de aceras de la calle Obispo Mosquera", {2026: 10000})
    p = _proy([o], {
        "MCO-GADMI-2026-001": {"descripcion": "ASFALTADO DE LA AVENIDA TEODORO GOMEZ PARROQUIA SAN FRANCISCO"},
        "MCO-GADMI-2026-002": {"descripcion": "ACERAS CALLE OBISPO MOSQUERA PARROQUIA SAN FRANCISCO"}})
    uno = BS.buscar(p, confirmadas={})
    assert [c["proceso"] for c in uno[0]["candidatos"]] == ["MCO-GADMI-2026-002"]
    monkeypatch.setattr(BS, "puntuar", lambda *a: 1 / 0)                 # la segunda vez no compara otra vez
    k = uno[0]["candidatos"][0]["clave"]
    assert BS.buscar(p, confirmadas={k: {"respuesta": "si"}})[0]["elegida"] == "MCO-GADMI-2026-002"
    assert BS.buscar(p, confirmadas={k: {"respuesta": "no"}})[0]["candidatos"] == []


def test_revisar_proceso_escrito_solo_cuenta_si_esta_en_la_lista_del_sercop():
    from app import sin_rastro
    a = _obra("SAN FRANCISCO", 12, "YACUCALLE", "Aceras", {2026: 10})
    b = _obra("SAN FRANCISCO", 13, "ROMERILLO", "Casa", {2026: 10})
    filas = [{"id": o.id, "parroquia": o.parroquia, "obra": o.obra, "anio": 2026, "valor": 10, "proceso": c}
             for o, c in ((a, "MCO-GADMI-2026-001"), (b, "MCO-GADMI-2026-999"))]
    p = _proy([a, b], {"MCO-GADMI-2026-001": {"descripcion": "ACERAS"}}, filas)
    r = {f["obra"].fila: f for f in sin_rastro.revisar(p, [])["filas"]}
    assert r[12]["veredicto"] == sin_rastro.BIEN and r[12]["celdas"][0]["fuentes"] == ["SERCOP: MCO-GADMI-2026-001"]
    assert r[13]["veredicto"] == sin_rastro.REVISAR and "no está en la lista" in r[13]["motivos"][0]
    assert r[13]["celdas"][0]["fuentes"] == []


# ------------------------------------------------------------------ 3.52: pedir al SERCOP solo lo que falta
def test_busquedas_sercop_solo_de_lo_que_falta_y_de_su_anio():
    """David 24/12: «x proyecto del 2026 falta, entonces solo buscar de esos años, y buscar palabras clave»."""
    from app import buscar_sercop as BS
    a = _obra("SAN FRANCISCO", 12, "BARRIO YACUCALLE", "Adecuación de aceras de la calle Obispo Mosquera", {2026: 10})
    b = _obra("CARANQUI", 13, "Bellavista de Caranqui", "Arreglo de la casa barrial", {2024: 10, 2026: 0})
    v = BS.busquedas([a, b], 2026, hoy=2026)
    assert v[0] == (2026, "SAN FRANCISCO") and (2026, "YACUCALLE") in v and (2026, "MOSQUERA") in v
    assert not any(x == "CARANQUI" or a_ != 2026 for a_, x in v)
    v = BS.busquedas([a, b], None, hoy=2026)
    assert {(2024, "CARANQUI"), (2025, "CARANQUI")} <= set(v) and not any("BELLAVISTA" in x for _a, x in v)
    assert len(v) == len(set(v)) and max(a_ for a_, _x in v) == 2026


def _portal(respuestas):
    """Portal del SERCOP de mentira: {(año, texto): [procesos]}."""
    import io
    import json as _json
    from urllib.parse import parse_qs, urlparse
    pedidos = []

    def abrir(req, timeout=0):
        q = {k: v[0] for k, v in parse_qs(urlparse(req.full_url).query).items()}
        pedidos.append((int(q["year"]), q["search"]))
        r = respuestas.get(pedidos[-1], [])
        if r is None:
            raise OSError("no contesta")
        return io.BytesIO(_json.dumps({"pages": 1, "data": r if q["page"] == "1" else []}).encode())
    return abrir, pedidos


def _proc(codigo, desc, monto=100):
    return {"ocid": f"ocds-{codigo}", "title": codigo, "description": desc, "date": "2026-05-01", "amount": monto,
            "buyerName": _P}


def test_sercop_agrega_sin_borrar_lo_que_ya_habia_y_para_si_el_portal_cae(tmp_path, monkeypatch):
    from app import sercop
    monkeypatch.setattr(sercop, "ESPERA", 0)
    monkeypatch.setattr(sercop.time, "sleep", lambda s: None)
    abrir, pedidos = _portal({(2024, "OBRAS"): [_proc("MCO-GADMI-2024-001", "VIEJO")],
                              (2026, "YACUCALLE"): [_proc("MCO-GADMI-2026-002", "NUEVO")]})
    sercop.consultar(None, tmp_path, [(2024, "OBRAS")], abrir)
    r = sercop.consultar(None, tmp_path, [(2026, "YACUCALLE")], abrir)
    assert r["nuevos"] == 1 and r["procesos"] == 2
    assert {f["titulo"] for f in sercop.leer_csv(r["ruta"])} == {"MCO-GADMI-2024-001", "MCO-GADMI-2026-002"}
    n = len(pedidos)
    assert sercop.consultar(None, tmp_path, [(2026, "YACUCALLE")], abrir)["nuevos"] == 0
    assert len(pedidos) == n                                              # lo ya pedido hoy no se repite
    abrir, pedidos = _portal({(2025, f"P{i}"): None for i in range(40)})
    r = sercop.consultar(None, tmp_path, [(2025, f"P{i}") for i in range(40)], abrir)
    assert r["caido"] and r["errores"] == 40 and r["procesos"] == 2
    assert len({p for p in pedidos}) == sercop.SEGUIDAS_SIN_RESPUESTA


def test_sercop_al_reves_dice_a_que_obra_se_parece_y_cambio_total_de_nombre(tmp_path):
    from app import buscar_sercop as BS
    from app import sin_rastro
    a = _obra("SAN FRANCISCO", 12, "YACUCALLE", "Adecuación de aceras de la calle Obispo Mosquera", {2026: 10000})
    p = _proy([a], {
        "MCO-GADMI-2026-002": {"descripcion": "REGENERACION CALLE OBISPO MOSQUERA ACERAS PARROQUIA SAN FRANCISCO"},
        "MCO-GADMI-2026-003": {"descripcion": "PARQUE INFANTIL PARROQUIA SAN FRANCISCO"},
        "MCO-GADMI-2026-004": {"descripcion": "COMPRA DE LLANTAS"},
        "MCO-GADMI-2019-005": {"descripcion": "PARQUE PARROQUIA SAN FRANCISCO"}})
    res = sin_rastro.revisar(p, [])
    v = {x["proceso"]: x for x in res["sercop_sin_obra"]}
    assert set(v) == {"MCO-GADMI-2026-002", "MCO-GADMI-2026-003"}
    assert v["MCO-GADMI-2026-002"]["obras"][0]["fila"] == 12 and not v["MCO-GADMI-2026-003"]["obras"]
    wb = openpyxl.load_workbook(sin_rastro.excel(res, tmp_path))
    textos = [str(c.value) for f in wb["SERCOP SIN OBRA"].iter_rows() for c in f]
    assert any("fila 12" in t for t in textos) and "Ninguna se parece" in textos
    # le cambiaron todo el nombre, pero es la misma parroquia, el mismo sector y casi el mismo monto
    s = {"descripcion": "VEREDAS Y BORDILLOS AVENIDA PRINCIPAL PARROQUIA SAN FRANCISCO", "monto": "10400"}
    b = _obra("SAN FRANCISCO", 14, "ROMERILLO", "Adoquinado pasaje dos", {2026: 10000})
    con = BS.puntuar(b, "MCO-GADMI-2026-009", s, set(), ["SAN FRANCISCO"])
    sin = BS.puntuar(b, "MCO-GADMI-2026-009", {**s, "monto": "90000"}, set(), ["SAN FRANCISCO"])
    assert sin[0] == 0 and (con[0] >= BS.MINIMO) == (BS.sector(b.obra) in BS._sectores(s["descripcion"]))


def test_ventana_busca_en_el_sercop_solo_las_que_faltan(datos, tmp_path, monkeypatch):
    import os
    import time
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from app import nucleo, sercop, ventana
    monkeypatch.setattr(ventana.QTimer, "singleShot", lambda *a, **k: None)
    monkeypatch.setattr(ventana.rutas, "carpeta_trabajo", lambda: tmp_path)
    monkeypatch.setattr(sercop, "ESPERA", 0)
    abrir, pedidos = _portal({})
    real = sercop.consultar
    monkeypatch.setattr(sercop, "consultar", lambda t, c, tareas, **k: real(t, c, tareas, abrir=abrir, **k))
    elegido = []
    monkeypatch.setattr(ventana.QInputDialog, "getItem",
                        lambda *a: (elegido.append(a[3]), (a[3][0], True))[1])
    w = ventana.Ventana()
    avisos = []
    monkeypatch.setattr(w, "aviso", lambda texto, *a: avisos.append(texto))
    monkeypatch.setattr(w, "error", lambda texto, *a: avisos.append("ERROR " + texto))
    monkeypatch.setattr(w, "pregunta", lambda *a: True)
    monkeypatch.setattr(w, "_archivos_smartgob", lambda: [])
    monkeypatch.setattr(w, "cargar", lambda *a: None)
    try:
        w.mostrar(nucleo.cargar(None, datos["parroquias"], None, datos["sercop"]))
        w.campos["sercop"].setText(str(datos["sercop"]))
        w.faltantes_sercop()
        fin = time.time() + 30
        while not avisos and time.time() < fin:
            app.processEvents()
            time.sleep(0.01)
        assert avisos and "obras que faltaban" in avisos[0], avisos
        assert elegido[0][-1] == "Todos los años" and pedidos
        assert w.b_faltan_sercop.isEnabled()
        assert len(sercop.leer_csv(tmp_path / "datos" / "sercop" / "procesos_sercop.csv")) >= 1    # no se perdió la lista
    finally:
        w.close()


def test_sercop_no_junta_palabras_de_obras_distintas_ni_confunde_barrios_con_numero():
    """3.53, foto de David 24/12: cerramiento del relleno + casa comunal de otro lado daban 55 puntos."""
    from app import buscar_sercop as BS
    o = _obra("ALPACHACA", 6, "16 DE ABRIL", "Cerramiento de la casa comunal", {2026: 8642.86})
    pars = ["ALPACHACA", "SAN FRANCISCO"]

    def puntos(desc):
        return BS.puntuar(o, "LICO-GADM-IBARRA-2026-011", {"descripcion": desc}, set(), pars)
    n, _m = puntos("REGENERACIÓN DE ACERAS DE LA AV MARIANO ACOSTA, CONSTRUCCIÓN DEL CERRAMIENTO PARA EL RELLENO "
                   "SANITARIO, DEL PARQUE RECREATIVO Y DE BEBEDEROS, INTERVENCIÓN DE LA CASA COMUNAL RUMIPAMBA")
    assert n < BS.MINIMO
    _n, motivos = puntos("UNIDADES EDUCATIVAS YAHUARCOCHA, 28 DE ABRIL Y CARANQUI PARROQUIA ALPACHACA")
    assert not any("barrio" in x for x in motivos)
    n, motivos = puntos("CERRAMIENTO DE LA CASA BARRIAL 16 DE ABRIL, PARROQUIA ALPACHACA")
    assert n >= BS.FUERTE and "nombra el barrio" in motivos
