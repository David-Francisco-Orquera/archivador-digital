"""Búsqueda tolerante: encuentra aunque se escriba distinto (casos como los del buscador de convenios de Ibarra)."""
from piezas.busqueda_tolerante import Buscador, fechas_a_palabras, palabras, suena

FILAS = [
    {"titulo": "CONVENIO 161-DPCYG-2025 DE COGESTIÓN CALLE BARCELONA BARRIO CHAMANAL PARROQUIA CARANQUI",
     "fecha": "12/03/2025"},
    {"titulo": "CONVENIO Nº 033-PSM-2020 DE CO-GESTIÓN CALLE LOS OLIVOS BARRIO SAN ANTONIO", "fecha": "01/06/2020"},
    {"titulo": "CONVENIO N° 16-DPCYG-2025 COGESTION ALPACHACA", "fecha": "03/12/2025"},
    {"titulo": "CONVENIO DE COOPERACIÓN INTERINSTITUCIONAL ENTRE EL GAD IBARRA Y E.M.A.P.A.", "fecha": "05/05/2019"},
    {"titulo": "CONVENIO DE TRANSFERENCIA DE FONDOS ENTRE EL GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL "
               "Y LA JUNTA PARROQUIAL DE YAHUARCOCHA", "fecha": "20/07/2018"},
    {"titulo": "CONVENIO DE PAGO CON LA COMUNIDAD ZULETA PARA LAS CALLES DEL SECTOR", "fecha": "09/09/2021"},
    {"titulo": "CONVENIO MARCO CON LA UNIVERSIDAD TÉCNICA DEL NORTE", "fecha": "15/01/2022"},
    {"titulo": "CONVENIO DE COMODATO SANANTONIO DE IBARRA", "fecha": "12/02/2017"},
]


def primero(q, filas=FILAS):
    r = Buscador(filas, campos=("titulo", "fecha")).buscar(q)
    return r[0]["titulo"] if r else ""


def test_numeros_y_signos():
    assert primero("161/dpcyg/2025").startswith("CONVENIO 161")
    assert primero("Nº161-DPCYG").startswith("CONVENIO 161")
    assert primero("0033 psm").startswith("CONVENIO Nº 033")
    assert primero("convenio 16").startswith("CONVENIO N° 16")               # 16 no es 161
    assert primero("16 dpcyg 2025").startswith("CONVENIO N° 16")


def test_palabras_mal_escritas_o_distintas():
    assert primero("cogestoin caranqui").startswith("CONVENIO 161")           # letras cambiadas
    assert primero("karanki").startswith("CONVENIO 161")                      # como suena
    assert primero("yaguarcocha").endswith("YAHUARCOCHA")
    assert primero("suleta").startswith("CONVENIO DE PAGO")
    assert primero("barselona").startswith("CONVENIO 161")
    assert primero("univercidad tecnica").startswith("CONVENIO MARCO")
    assert primero("cooperacion emapa").startswith("CONVENIO DE COOPERACIÓN")  # sin tilde, siglas con puntos
    assert primero("barrios chamanal").startswith("CONVENIO 161")             # plural
    assert primero("calle zuleta").startswith("CONVENIO DE PAGO")             # singular de «calles»
    assert primero("co gestion alpachaca").startswith("CONVENIO N° 16")


def test_juntas_separadas_y_siglas():
    assert primero("sanantonio olivos").startswith("CONVENIO Nº 033")         # juntas
    assert primero("san antonio comodato").startswith("CONVENIO DE COMODATO")  # separadas
    assert primero("gad yahuarcocha").endswith("YAHUARCOCHA")                 # sigla → palabras
    assert primero("gobierno autonomo descentralizado ibarra emapa").startswith("CONVENIO DE COOPERACIÓN")


def test_fechas():
    assert primero("marzo 2025").startswith("CONVENIO 161")
    assert primero("12/03/2025").startswith("CONVENIO 161")
    assert primero("12 de marzo de 2025").startswith("CONVENIO 161")
    assert "f20250312" in palabras("12-03-2025") and "12" not in palabras("12/03/2025")
    assert "marzo" in fechas_a_palabras("2025-03-12")


def test_muestra_lo_parecido_aunque_falte_una_palabra():
    r = Buscador(FILAS, campos=("titulo",)).buscar("chamanal barrio inventado")
    assert r and r[0]["titulo"].startswith("CONVENIO 161") and "inventado" in r[0]["faltan"]
    assert not Buscador(FILAS).buscar("xyzxyz")
    assert not Buscador(FILAS, campos=("titulo",)).buscar("convenio xyzxyz qwerty")  # solo palabra común: nada


def test_suena():
    assert suena("caranqui") == suena("karanki")
    assert suena("yahuarcocha") == suena("yaguarcocha")
    assert suena("valle") == suena("baye")


def test_no_inventa_coincidencias():
    filas = [{"titulo": "CONTRATO ENTRE GAD IBARRA & CONSORCIO ARCONS AGUA POTABLE"},
             {"titulo": "CONTRATO CON SUPERMAQUINAS C.A. PARA AR CONSTRUCCION"},          # «ca» no es «consorcio arcons»
             {"titulo": "CONVENIO DE PAGO Nº 31-PSM-2019"},
             {"titulo": "CONVENIO DE TRANSFERENCIA ENTRE EL GAD Y LA PARROQUIA SAN ANTONIO PARA PAGO DE OBRAS"},
             {"titulo": "CONTRA TO CIVIL DE SERVICIOS"}]
    b = Buscador(filas, campos=("titulo",))
    assert [r["titulo"][:20] for r in b.buscar("consorcio arcons")] == ["CONTRATO ENTRE GAD I"]   # ni a mitad de palabra
    assert b.buscar("convenio de pago")[0]["titulo"].startswith("CONVENIO DE PAGO")    # palabras seguidas, primero
    assert any(r["titulo"].startswith("CONTRA TO") for r in b.buscar("contrato civil"))  # palabra partida en el sitio
