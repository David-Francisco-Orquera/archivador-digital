"""Pruebas del motor del Registro de Personas (sin ventanas)."""
import json

import pytest

from rp import compartir, excel, procesar, textos
from rp.base import CAMPOS


def _valores(**kw):
    v = {k: "" for k in CAMPOS}
    v.update(kw)
    return v


# ---------------------------------------------------------------- textos
def test_cedula():
    assert textos.cedula_valida("1001532355")
    assert textos.cedula_valida("100153235-5")
    assert not textos.cedula_valida("1001532356")
    assert not textos.cedula_valida("9901532355")  # provincia inexistente
    assert textos.problema_cedula("12345") == "tiene 5 dígitos (deben ser 10)"
    assert "verificador" in textos.problema_cedula("1001532356")
    assert textos.problema_cedula("1001532355") == ""


def test_celular():
    assert textos.problema_celular("0991234567") == ""
    assert textos.problema_celular("991234567") == "le falta el 0 inicial"
    assert textos.arreglar_celular("99 123 4567") == "0991234567"
    assert textos.problema_celular("") == ""


def test_nombres_y_barrios():
    assert textos.nombre_bonito("  ana  NARCISA mena de la torre") == "Ana Narcisa Mena de la Torre"
    assert textos.nombres_compatibles("Cecilia Moreta", "Rosa Cecilia Moreta Yépez")
    assert not textos.nombres_compatibles("Carmen Cajas", "Homero Isama")
    barrios = ["MIRAVALLE", "MIRADOR DE AZAYA", "EL CARMEN"]
    assert textos.separar_barrio("Miravalle la troncal y el carmen", barrios) == ("MIRAVALLE", "la troncal y el carmen")
    assert textos.separar_barrio("Miravale", barrios)[0] == "MIRAVALLE"
    assert textos.separar_barrio("calle sin nombre", barrios) == ("", "calle sin nombre")
    assert textos.parroquia_de_texto("PARROQUIA: GUAYAQUIL DE ALPACHACA.") == "Guayaquil de Alpachaca"
    assert textos.parroquia_de_texto("Pa DE dr aio") == ""


# ---------------------------------------------------------------- procesar
def test_procesar_pdf_y_repetido(nueva_base, pdf_prueba):
    b = nueva_base("David")
    r = procesar.procesar_pdf(b, pdf_prueba, red=None, tesseract="")
    assert r["estado"] == "nuevo" and r["hojas"] == 2 and r["filas"] == 4
    assert b.resumen()["pendientes"] == 4 and b.resumen()["vacias"] == 16
    # marcas de las casillas (sexo y grupo étnico)
    filas = {f["id"][-5:]: f for f in b.con.execute("SELECT * FROM filas")}
    assert filas["01-01"]["sug_sexo"] == "Mujer"
    assert filas["01-02"]["sug_sexo"] == "Hombre" and filas["01-02"]["sug_etnia"] == "Mestizo"
    # recortes guardados
    for fid in b.filas_para_revisar():
        assert b.ruta_recorte(fid).exists()
    # el mismo PDF otra vez (aunque tenga otro nombre) no se duplica
    copia = pdf_prueba.with_name("otro_nombre.pdf")
    copia.write_bytes(pdf_prueba.read_bytes())
    r2 = procesar.procesar_pdf(b, copia, red=None, tesseract="")
    assert r2["estado"] == "repetido" and r2["por"] == "David"
    assert b.resumen()["filas"] == 20


def test_encabezado_con_tesseract(nueva_base, pdf_prueba):
    from rp.rutas import localizar_tesseract
    t = localizar_tesseract()
    if not t:
        pytest.skip("sin Tesseract")
    b = nueva_base("David")
    procesar.procesar_pdf(b, pdf_prueba, red=None, tesseract=t)
    hojas = b.con.execute("SELECT * FROM hojas ORDER BY pagina").fetchall()
    assert hojas[0]["parroquia"] == "Guayaquil de Alpachaca"
    assert hojas[0]["fecha"] == "2025-04-03"
    assert hojas[1]["parroquia"] == "San Antonio"
    assert hojas[0]["barrio"] == "MIRAVALLE"
    # aprendió de qué parroquia es el barrio
    assert b.parroquia_de_barrio("Miravalle") == "Guayaquil de Alpachaca"


# ---------------------------------------------------------------- revisión y personas
def _cargar(b, pdf):
    procesar.procesar_pdf(b, pdf, red=None, tesseract="")
    return b.filas_para_revisar()


def test_revision_historial_y_personas(nueva_base, pdf_prueba):
    b = nueva_base("Ana")
    ids = _cargar(b, pdf_prueba)
    b.guardar_revision(ids[0], _valores(cedula="1001532355", nombres="cecilia moreta", celular="0991234567",
                                        barrio="MIRAVALLE", parroquia="Guayaquil de Alpachaca"))
    b.guardar_revision(ids[3], _valores(cedula="100153235-5", nombres="Rosa Cecilia Moreta Yépez",
                                        celular="0987654321"))
    b.guardar_revision(ids[1], _valores(cedula="1000637023", nombres="Segundo Narváez"))
    b.guardar_revision(ids[2], _valores(nombres="Rosa Bolaños"))
    assert b.resumen()["pendientes"] == 0
    ps = {p["clave"]: p for p in b.personas()}
    assert len(ps) == 3  # Cecilia aparece en dos hojas: una sola persona
    c = ps["1001532355"]
    assert c["veces"] == 2 and c["nombres"] == "Rosa Cecilia Moreta Yépez" and c["otros_nombres"] == []
    assert set([c["celular"]] + c["otros_celulares"]) == {"0991234567", "0987654321"}
    assert c["barrio"] == "MIRAVALLE"
    # historial: quién revisó y qué cambió
    h = b.historial()
    assert all(x["usuario"] == "Ana" for x in h)
    assert any(x["accion"] == "revisó" and "Cecilia Moreta" in x["detalle"] for x in h)
    # corrección posterior queda como "corrigió" con el valor anterior
    b.guardar_revision(ids[1], _valores(cedula="1000637023", nombres="Segundo Narváez Pozo"))
    ultimo = b.historial()[0]
    assert ultimo["accion"] == "corrigió"
    assert json.loads(ultimo["detalle"])["nombres"] == ["Segundo Narváez", "Segundo Narváez Pozo"]
    # aprendió el barrio -> parroquia
    assert b.parroquia_de_barrio("miravalle") == "Guayaquil de Alpachaca"


def test_posibles_repetidos(nueva_base, pdf_prueba):
    b = nueva_base("Ana")
    ids = _cargar(b, pdf_prueba)
    b.guardar_revision(ids[0], _valores(cedula="1001532355", nombres="Cecilia Moreta", celular="0991234567"))
    b.guardar_revision(ids[1], _valores(nombres="Cecilia Moreta", celular="0991234567"))  # sin cédula
    b.guardar_revision(ids[2], _valores(cedula="1000637023", nombres="Segundo Narvaez"))
    b.guardar_revision(ids[3], _valores(cedula="1000637024", nombres="Segundo Narváez"))  # 1 dígito distinto
    pares = b.posibles_repetidos()
    motivos = sorted(p["motivo"] for p in pares)
    assert len(pares) == 2, motivos
    sin = next(p for p in pares if "celular" in p["motivo"] or "sin cédula" in p["motivo"])
    b.decidir_repetido(sin["a"]["clave"], sin["b"]["clave"], "misma")
    otro = next(p for p in pares if "dígito" in p["motivo"])
    b.decidir_repetido(otro["a"]["clave"], otro["b"]["clave"], "distinta")
    assert b.posibles_repetidos() == []
    ps = {p["clave"]: p for p in b.personas()}
    assert ps["1001532355"]["veces"] == 2 and len(ps) == 3


# ---------------------------------------------------------------- compartir por USB
def test_compartir_fusion_y_conflictos(nueva_base, pdf_prueba, tmp_path):
    david = nueva_base("David")
    ana = nueva_base("Ana")
    luisa = nueva_base("Luisa")
    ids = _cargar(david, pdf_prueba)
    # David reparte la base: Ana y Luisa la importan
    p0 = compartir.exportar(david, tmp_path)
    assert compartir.importar(ana, p0)["filas_nuevas"] == 20
    assert compartir.importar(luisa, p0)["filas_nuevas"] == 20
    assert ana.ruta_recorte(ids[0]).exists()  # las imágenes viajan en el paquete
    assert "misma copia" in compartir.importar(david, p0)["error"]
    # Ana revisa 2 filas, Luisa revisa 1 distinta y 1 igual que Ana pero con otro valor
    ana.guardar_revision(ids[0], _valores(cedula="1001532355", nombres="Cecilia Moreta"))
    ana.guardar_revision(ids[1], _valores(cedula="1000637023", nombres="Segundo Narváez"))
    luisa.guardar_revision(ids[2], _valores(nombres="Rosa Bolaños"))
    luisa.guardar_revision(ids[1], _valores(cedula="1000637023", nombres="Segundo Narvaes"))
    pa = compartir.exportar(ana, tmp_path / "ana.rpaq")
    pl = compartir.exportar(luisa, tmp_path / "luisa.rpaq")
    ra = compartir.importar(david, pa)
    assert ra["revisiones_recibidas"] == 2 and ra["conflictos"] == 0 and ra["por_usuario"] == {"Ana": 2}
    rl = compartir.importar(david, pl)
    assert rl["revisiones_recibidas"] == 1 and rl["conflictos"] == 1
    # importar otra vez no duplica nada
    assert compartir.importar(david, pa)["revisiones_recibidas"] == 0
    assert compartir.importar(david, pl)["conflictos"] == 1  # sigue el mismo conflicto, no uno nuevo
    assert len(david.conflictos_abiertos()) == 1
    # el historial de todas llega al supervisor
    usuarios = {h["usuario"] for h in david.historial()}
    assert {"David", "Ana", "Luisa"} <= usuarios
    # David resuelve el conflicto; al devolver la base, Ana y Luisa quedan iguales sin nuevos conflictos
    c = david.conflictos_abiertos()[0]
    david.resolver_conflicto(c["id"], _valores(cedula="1000637023", nombres="Segundo Narváez"))
    assert david.conflictos_abiertos() == []
    p1 = compartir.exportar(david, tmp_path / "david2.rpaq")
    for copia in (ana, luisa):
        r = compartir.importar(copia, p1)
        assert r["conflictos"] == 0
        assert copia.fila(ids[1])["nombres"] == "Segundo Narváez"
        assert copia.resumen()["revisadas"] == 3
    # Luisa corrige después de recibir la base: ese cambio sí reemplaza sin conflicto
    luisa.guardar_revision(ids[1], _valores(cedula="1000637023", nombres="Segundo Narváez Pozo", celular="0991112223"))
    r = compartir.importar(david, compartir.exportar(luisa, tmp_path / "luisa2.rpaq"))
    assert r["conflictos"] == 0 and david.fila(ids[1])["nombres"] == "Segundo Narváez Pozo"
    assert len(david.importaciones()) >= 4


def test_respaldo_antes_de_importar(nueva_base, pdf_prueba, tmp_path):
    david, ana = nueva_base("David"), nueva_base("Ana")
    _cargar(david, pdf_prueba)
    compartir.importar(ana, compartir.exportar(david, tmp_path))
    assert list((ana.carpeta / "respaldos").glob("registro_*antes_de_importar.sqlite"))


def test_excel(nueva_base, pdf_prueba, tmp_path):
    from openpyxl import load_workbook
    b = nueva_base("Ana")
    ids = _cargar(b, pdf_prueba)
    b.guardar_revision(ids[0], _valores(cedula="1001532355", nombres="Cecilia Moreta", celular="0991234567"))
    b.guardar_revision(ids[1], _valores(cedula="1001532356", nombres="Juan Malo"))
    ruta = excel.exportar_excel(b, tmp_path / "base.xlsx")
    wb = load_workbook(ruta)
    assert wb.sheetnames == ["Personas", "Filas de las hojas", "Avance", "Historial"]
    filas = list(wb["Personas"].iter_rows(min_row=2, values_only=True))
    assert len(filas) == 2
    juan = next(f for f in filas if f[1] == "Juan Malo")
    assert "verificador" in juan[-1]
