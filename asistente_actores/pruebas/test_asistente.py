"""Pruebas con un Excel FICTICIO (nunca datos reales) y un 'sistema' simulado (sin navegador)."""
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

MAPAS = AQUI / "MAPAS"
PANEL = AQUI / "app" / "panel.js"
DEF = ("-78.1188987", "0.3517559")


def _excel(ruta):
    wb = openpyxl.Workbook()
    wb.active.title = "SinBarrio"
    wb.active.append(["Apellidos", "Nombres", "Barrio"])
    m = wb.create_sheet("DireccionMunicipio")
    m.append(["Apellidos", "Nombres", "Dirección", "Longitud", "Latitud"])
    m.append(["PEREZ FICTICIO", "JUAN", "CALLE BOLIVAR 1-23 Y SUCRE", *DEF])
    sd = wb.create_sheet("DireccionSD")
    sd.append(["Apellidos", "Nombres", "Direccion", "Longitud", "Latitud", "Busqueda"])
    sd.append(["LOPEZ FICTICIA", "MARIA ", "SD", *DEF, "BARRIO DE PRUEBA"])
    sd.append(["RUIZ FICTICIO", "PEDRO", "SC", *DEF, "AV. FRAY VACAS GALINDO"])
    sd.append(["MORA FICTICIA", "ROSA", "SD", *DEF, None])
    wb.save(ruta)
    return ruta


def _sistema(nombres):
    return [{"id": str(i), "apellidos": a, "nombres": n, "direccion": "", "latitud": DEF[1], "longitud": DEF[0],
             "sector1Name": "SAGRARIO", "sector2Name": "", "identificacion": ""} for i, (a, n) in enumerate(nombres, 1)]


BARRIOS = [{"v": "", "t": "Seleccione"}, {"v": "7", "t": "BARRIO DE PRUEBA - SAGRARIO"}]


@pytest.fixture()
def preparado(tmp_path):
    from app import asistente as A
    from app.ventana import armar_config
    xl = _excel(tmp_path / "actores.xlsx")

    def hacer(hoja):
        A.configurar(tmp_path / "trabajo", MAPAS, PANEL, hoja)
        a = A.Asistente(armar_config({"excel": str(xl), "hoja": hoja}))
        return a
    return xl, hacer


def test_pestanas_y_sugerida(tmp_path):
    from app.ventana import hoja_sugerida, hojas_de_trabajo
    xl = _excel(tmp_path / "a.xlsx")
    hojas = hojas_de_trabajo(xl)
    assert hojas == ["DireccionMunicipio", "DireccionSD"]
    assert hoja_sugerida(hojas) == "DireccionSD"
    assert hoja_sugerida(hojas, "DireccionMunicipio") == "DireccionMunicipio"


def test_direccion_sd_usa_la_busqueda(preparado):
    xl, hacer = preparado
    a = hacer("DireccionSD")
    a.cargar_sistema(_sistema([("LOPEZ FICTICIA", "MARIA"), ("RUIZ FICTICIO", "PEDRO"), ("MORA FICTICIA", "ROSA")]),
                     BARRIOS)
    assert len(a.items) == 3
    it = a.estado_panel()["item"]
    assert it["apellidos"] == "LOPEZ FICTICIA" and it["sin_dir"]
    assert it["busquedas"][0] == "BARRIO DE PRUEBA, Sagrario"
    assert it["barrio_texto_sug"] and it["barrio_texto_sug"][0]["v"] == "7"
    a.procesar_accion("saltar", None)
    it = a.estado_panel()["item"]
    assert it["sin_dir"]                      # "SC" también es sin dirección
    assert "AV. FRAY VACAS GALINDO, Sagrario" in it["busquedas"]
    a.procesar_accion("saltar", None)
    assert a.estado_panel()["item"]["busquedas"] == []   # sin pista: nada inventado


def test_guardar_escribe_en_direccion_sd(preparado):
    xl, hacer = preparado
    a = hacer("DireccionSD")
    a.cargar_sistema(_sistema([("LOPEZ FICTICIA", "MARIA")]), BARRIOS)
    a.al_guardar("https://x/pc_par_actor_control.php?crud=U&idActor=1&latitud=0.35&longitud=-78.12&sector2=7"
                 "&apellido=LOPEZ&nombre=MARIA")
    ws = openpyxl.load_workbook(xl)["DireccionSD"]
    cab = [c.value for c in ws[1]]
    assert cab == ["Apellidos", "Nombres", "Direccion", "Longitud", "Latitud", "Busqueda", "Barrio", "Columna1"]
    fila = [c.value for c in ws[2]]
    assert fila[3:] == ["-78.12", "0.35", "BARRIO DE PRUEBA", "BARRIO DE PRUEBA", "OK"]
    # la otra pestaña no se toca
    m = openpyxl.load_workbook(xl)["DireccionMunicipio"]
    assert [c.value for c in m[1]] == ["Apellidos", "Nombres", "Dirección", "Longitud", "Latitud"]


def test_coordenada_por_defecto_no_marca_ok(preparado):
    xl, hacer = preparado
    a = hacer("DireccionSD")
    a.cargar_sistema(_sistema([("LOPEZ FICTICIA", "MARIA")]), BARRIOS)
    a.al_guardar("https://x/pc_par_actor_control.php?crud=U&idActor=1&latitud=%s&longitud=%s&sector2=7" % (DEF[1], DEF[0]))
    ws = openpyxl.load_workbook(xl)["DireccionSD"]
    assert "OK" not in [c.value for c in ws[2]]


def test_cada_pestana_tiene_su_avance(preparado, tmp_path):
    from app import asistente as A
    xl, hacer = preparado
    hacer("DireccionSD")
    sd = A.ESTADO
    hacer("DireccionMunicipio")
    assert A.ESTADO != sd and "DireccionMunicipio" in A.ESTADO


def test_municipio_sigue_igual(preparado):
    xl, hacer = preparado
    a = hacer("DireccionMunicipio")
    a.cargar_sistema(_sistema([("PEREZ FICTICIO", "JUAN")]), BARRIOS)
    it = a.estado_panel()["item"]
    assert not it["sin_dir"] and it["busquedas"][0] == "CALLE BOLIVAR 1-23 Y SUCRE"


def test_mapas_barrio_por_coordenada():
    from app.mapas import Mapas
    m = Mapas(str(MAPAS))
    assert m.ok and m.barrio(0.3517559, -78.1188987)
