"""Pruebas del Archivador por cuadro con un Quipux FICTICIO y archivos ficticios (nunca documentos reales).
Correr: python -m pytest archivador_cuadro/pruebas -q"""
import datetime as dt
import json
import re
import sys
from pathlib import Path

import pytest

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        sys.path.insert(0, str(arriba / "biblioteca" / "pruebas"))
        break

GOB = "Unidad de Gobernabilidad"


@pytest.fixture(autouse=True)
def trabajo(tmp_path, monkeypatch):
    monkeypatch.setenv("ARCHIVADOR_POR_CUADRO_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    rutas.NOMBRE = "Archivador por cuadro"
    from app import bandeja
    monkeypatch.setattr(bandeja, "PAUSA", 0)


def _pdf(texto: str) -> bytes:
    import pymupdf
    d = pymupdf.open()
    p = d.new_page()
    p.insert_text((72, 72), texto)
    b = d.tobytes()
    d.close()
    return b


ASUNTOS = [
    ("2099-03-20", "Convocatoria a reunión con moradores del barrio Ficticio", "3"),
    ("2099-03-18", "Solicitud de vacaciones", "3"),
    ("2099-02-10", "Informe sobre el conflicto entre la comuna Ficticia y la hacienda", "1"),
    ("2099-02-05", "Informe de cumplimiento de la Ordenanza de participación", "3"),
    ("2099-01-15", "Actualización de la base de datos de dirigentes barriales", "1"),
    ("2099-01-03", "Entrega de documentos varios", "3"),
]


class BandejaFalsa:
    """Una pestaña con sesión en Quipux y la bandeja Enviados abierta."""

    def __init__(self, nombre_bandeja="Enviados"):
        self.bandeja = nombre_bandeja
        self.docs = [{"id": str(100 + i), "fecha": f, "asunto": a, "tipo": t,
                      "numero": f"IMI-GOB-2099-{i + 1:04d}-{'M' if t == '3' else 'O'}"}
                     for i, (f, a, t) in enumerate(ASUNTOS)]
        # un día con 35 memorandos: el rango tiene que partirse hasta el día y luego por tipo
        self.docs += [{"id": str(500 + i), "fecha": "2099-01-20", "asunto": f"Mesa de trabajo con dirigentes {i}",
                       "tipo": "3" if i < 25 else "1", "numero": f"IMI-GOB-2099-{100 + i:04d}-M"} for i in range(35)]
        self.pedidos, self.viva = [], True
        from test_navegadores import QuipuxFalso
        self.q = QuipuxFalso()

    def evaluar(self, expr, espera=20, promesa=False):
        if "paginador_reload_obtener_dato" in expr:
            return {"carpeta": "81", "txt_fecha_desde": "2099-03-01", "txt_fecha_hasta": "2099-03-31",
                    "estado": "", "busqRadicados": "", "tipoLectura": "", "slc_tarea_estado": "", "radi_tipo": "",
                    "tipoanio": "", "__texto": f"Bandeja: {self.bandeja} (12)",
                    "__html": _lista(self.docs[:3], 1, 3), "__url": "https://docs3.ibarra.gob.ec:8056/cuerpo.php",
                    "__top": "https://docs3.ibarra.gob.ec:8056/index_frames.php", "__puntos": 15}
        m = re.search(r"\)\((\".*?\"),\s*(\".*?\"),\s*(null|\".*?\"),\s*(true|false)\)\s*$", expr.strip(), re.S)
        if not m:
            return self.q.evaluar(expr, espera, promesa)        # entrar (Búsqueda Avanzada) = QuipuxFalso
        url, metodo, cuerpo, binario = (json.loads(m.group(1)), json.loads(m.group(2)), json.loads(m.group(3)),
                                        m.group(4) == "true")
        self.pedidos.append(url)
        assert url.startswith("https://docs3.ibarra.gob.ec:8056/")
        if "cuerpo_paginador.php" in url:
            if not self.viva:
                return {"ok": True, "status": 200, "data": "<form>usuario y clave</form>"}
            q = dict(re.findall(r"[?&](\w+)=([^&]*)", url))
            assert q["carpeta"] == "81"
            sel = [d for d in self.docs if q["txt_fecha_desde"] <= d["fecha"] <= q["txt_fecha_hasta"]
                   and (not q.get("radi_tipo") or d["tipo"] == q["radi_tipo"])]
            return {"ok": True, "status": 200, "data": _lista(sel[:30], 2 if len(sel) > 30 else 1, len(sel))}
        if url.endswith("busqueda/busqueda.php"):
            return {"ok": True, "status": 200, "data": "txt_texto" if self.viva else "login"}
        if "anexos_lista.php" in url:
            assert metodo == "POST" and cuerpo.startswith("radi_nume=")
            ident = cuerpo.split("=")[1].split("&")[0]
            filas = "" if ident != "102" else (
                "<tr id='tr_anexo_9001'><td onclick='fjs_anexos_mostrar_detalle_archivo(1)'><b>fotos.pdf</b></td>"
                "<td><img onclick=\"anexos_descargar_archivo('102', '9001', '1')\"></td></tr>")
            return {"ok": True, "status": 200, "data": f"<table>{filas}</table>"}
        if "anexos_descargar_archivo.php" in url:
            import base64
            ident = re.search(r"radi_nume=(\d+)", url).group(1)
            d = next(x for x in self.docs if x["id"] == ident)
            texto = d["asunto"] + (" anexo" if "anex_codigo=9001" in url else
                                   ". Se informa sobre la mediación del conflicto." if ident == "102" else "")
            return {"ok": True, "status": 200, "cd": 'attachment; filename="doc.pdf"', "ct": "application/pdf",
                    "data": base64.b64encode(_pdf(texto)).decode() if binario else ""}
        return {"ok": True, "status": 200, "data": "<html></html>"}


def _lista(docs, paginas, total):
    filas = "".join(
        f"<tr class='listado1'><td><input type='checkbox' name='checkValue[{d['id']}]'></td><td>Persona Uno</td>"
        f"<td>Persona Dos</td><td><a href='verradicado.php?verrad={d['id']}&amp;carpeta=81'>{d['asunto']}</a></td>"
        f"<td>{d['fecha']} 10:00:00</td><td>{d['numero']}</td><td></td></tr>" for d in docs)
    return (f"<table><tr><th></th><th>De</th><th>Para</th><th>Asunto</th><th>Fecha</th><th>No. Documento</th>"
            f"<th>No. Referencia</th></tr>{filas}</table><div>Página 1 / {paginas}</div>"
            f"<div>registros encontrados: {total}</div>")


class Nav:
    def __init__(self, tab):
        self.t = tab

    def pestanas(self):
        return [{"url": "https://docs3.ibarra.gob.ec:8056/index_frames.php", "tab": self.t}]


class T:
    parar = False

    def __init__(self):
        self.avisos = []

    def avisar(self, i, n, texto=""):
        self.avisos.append(texto)


# ------------------------------------------------------------------ el cuadro
def test_cuadro_de_ibarra_y_excel(tmp_path):
    from app.cuadro import TODA, Cuadro, guardar_json, leer_excel
    c = Cuadro.ibarra()
    gob = c.de_unidad(GOB)
    assert [f.subserie for f in gob] == [
        "Resolución de conflictos sociales", "Registro de actores sociales", "Estrategias de gobernabilidad",
        "Prevención de conflictos sociales", "Monitoreo normativo", "Estabilidad institucional",
        "Coordinación con actores sociales"]
    assert gob[0].seccion.startswith("DIRECCIÓN DE GESTIÓN DE PARTICIPACIÓN CIUDADANA")
    assert gob[0].carpetas() == [GOB, "Gestión de Gobernabilidad", "Resolución de conflictos sociales"]
    assert "actas de mediación" in gob[0].tipos
    toda = next(o for o in c.opciones() if o.startswith(TODA + "DIRECCIÓN DE GESTIÓN DE PARTICIPACIÓN"))
    assert len(c.de_unidad(toda)) == 18
    # un Excel con el mismo formato (celdas combinadas = vacías abajo)
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CGCD-I"
    ws.append(["", "CUADRO GENERAL"])
    ws.append(["", "SECCIÓN DOCUMENTAL ", "SUBSECCIÓN DOCUMENTAL ", "SUBSECCIÓN DOCUMENTAL 1", "SERIE DOCUMENTAL ",
               "SUBSERIE DOCUMENTAL ", "DESCRIPCIÓN DE SERIE DOCUMENTAL ", "ORIGEN", "CONDICIONES DE ACCESO"])
    ws.append(["", "DIRECCIÓN X", "Unidad A", "-", "Serie 1", "Sub 1", "Desc. Tipos de documentos: Actas.", "F", "P"])
    ws.append(["", None, None, None, None, "Sub 2", "Otra", "F", "P"])
    ws.append(["", None, "Unidad B", "-", "Serie 2", "Sub 3", "", "F", "P"])
    wb.save(tmp_path / "c.xlsx")
    filas = leer_excel(tmp_path / "c.xlsx")
    assert [(f.seccion, f.subseccion, f.serie, f.subserie) for f in filas] == [
        ("DIRECCIÓN X", "Unidad A", "Serie 1", "Sub 1"), ("DIRECCIÓN X", "Unidad A", "Serie 1", "Sub 2"),
        ("DIRECCIÓN X", "Unidad B", "Serie 2", "Sub 3")]
    assert filas[0].tipos == "Actas" and filas[0].subseccion1 == ""
    assert len(Cuadro(leer_json_ok(guardar_json(filas, tmp_path / "c.json"))).filas) == 3


def leer_json_ok(p):
    from app.cuadro import leer_json
    return leer_json(p)


# ------------------------------------------------------------------ clasificar
@pytest.mark.parametrize("asunto,esperado", [
    ("Convocatoria a reunión con moradores del barrio El Olivo", "Coordinación con actores sociales"),
    ("Informe sobre el conflicto entre la comuna Zuleta y la hacienda", "Resolución de conflictos sociales"),
    ("Actualización de la base de datos de dirigentes barriales", "Registro de actores sociales"),
    ("Plan de acción de gobernabilidad 2025", "Estrategias de gobernabilidad"),
    ("Socialización de prevención de riesgos sociales en la parroquia", "Prevención de conflictos sociales"),
    ("Informe de cumplimiento de la Ordenanza de participación ciudadana", "Monitoreo normativo"),
    ("Entrega de informe de actividades mes de marzo", "Estabilidad institucional"),
    ("Solicitud de vacaciones", "No corresponde"),
    ("Invitación al evento de rendición de cuentas 2024", "No corresponde"),     # es de Participación
    ("Solicitud de certificación presupuestaria para adquisición de materiales", "No corresponde"),
])
def test_clasificar_asuntos(asunto, esperado):
    from app.clasificar import Clasificador
    from app.cuadro import Cuadro
    r = Clasificador(Cuadro.ibarra(), GOB).clasificar(asunto)
    assert r.clave.split(" / ")[-1] == esperado, r


def test_aprende_de_correcciones(tmp_path):
    from app.clasificar import NO_CORRESPONDE, Clasificador
    from app.cuadro import Cuadro
    c = Cuadro.ibarra()
    ap = tmp_path / "aprendido.json"
    clf = Clasificador(c, GOB, ap)
    mon = next(f.clave for f in c.de_unidad(GOB) if f.subserie == "Monitoreo normativo")
    clf.aprender("Entrega de documentos varios", mon)
    clf2 = Clasificador(c, GOB, ap)                       # otra vez (otra persona): ya lo sabe
    r = clf2.clasificar("Entrega de documentos varios")
    assert r.clave == mon and r.confianza == "alta"
    clf2.aprender("Fiesta de navidad del barrio", NO_CORRESPONDE)
    assert Clasificador(c, GOB, ap).clasificar("Fiesta de navidad del barrio").clave == NO_CORRESPONDE


# ------------------------------------------------------------------ todo el camino con Quipux ficticio
def test_enviados_clasificar_bajar_y_armar(tmp_path):
    import openpyxl
    from app import nucleo
    from app.clasificar import NO_CORRESPONDE
    from piezas import quipux as Q
    tab = BandejaFalsa()
    con = Q.Conexion(navegador=Nav(tab))
    p = nucleo.Proyecto("Compañera Ficticia", GOB, str(tmp_path / "ARCHIVO"), Q.URL, "2099-01-01")
    p.guardar()
    t = T()
    q = nucleo.quipux_de(t, lambda: con)
    r = p.leer_enviados(q, t, hasta=dt.date(2099, 3, 31))
    assert r["total"] == 41 and r["nuevos"] == 41 and r["bandeja"] == "Enviados"
    assert len(r["incompletos"]) == 0              # 35 en un día: por tipo (25 + 10) entra todo
    assert any("marzo de 2099" in a for a in t.avisos)
    assert nucleo.personas() == ["Compañera Ficticia"] and p.datos["leido"] == "2099-03-31"
    # leer otra vez no repite
    assert p.leer_enviados(q, t, hasta=dt.date(2099, 3, 31))["nuevos"] == 0
    c = p.clasificar()
    assert c[NO_CORRESPONDE] >= 1
    vac = next(d for d in p.docs if d["asunto"] == "Solicitud de vacaciones")
    assert vac["clase"] == NO_CORRESPONDE
    # corregir uno dudoso
    varios = next(d for d in p.docs if d["asunto"] == "Entrega de documentos varios")
    mon = next(f.clave for f in nucleo.cargar_cuadro().de_unidad(GOB) if f.subserie == "Monitoreo normativo")
    p.corregir(varios["id"], mon)
    assert next(d for d in nucleo.Proyecto("Compañera Ficticia").docs if d["id"] == varios["id"])["corregido"] is True
    # bajar: solo lo que corresponde (los «No corresponde» seguros no)
    r = p.descargar(q, t)
    assert r["errores"] == [] and r["bajados"] >= 39
    assert not vac.get("bajado")
    conf = next(d for d in p.docs if d["id"] == "102")
    assert conf["bajado"] == ["IMI-GOB-2099-0003-O.pdf", "fotos.pdf"]
    assert "mediación" in p.texto(conf)
    assert p.descargar(q, t)["bajados"] == 0            # lo ya bajado no se vuelve a pedir
    # armar
    r = p.armar()
    dest = tmp_path / "ARCHIVO"
    carpeta = dest / GOB / "Gestión de Gobernabilidad" / "Resolución de conflictos sociales" / "2099"
    (una,) = carpeta.iterdir()
    assert una.name.startswith("2099-02-10 - IMI-GOB-2099-0003-O - Inf") and len(list(una.iterdir())) == 2
    assert (dest / GOB / "Control y Seguimiento Institucional" / "Monitoreo normativo" / "2099").is_dir()
    assert not any("vacaciones" in str(x).lower() for x in dest.rglob("*"))
    wb = openpyxl.load_workbook(r["excel"])
    assert wb.sheetnames == ["RESUMEN", "INDICE", "NO_CORRESPONDE", "PENDIENTES", "DATOS"]
    assert wb["INDICE"].max_row - 1 == r["copiados"]
    assert any(c.value == "Solicitud de vacaciones" for c in wb["NO_CORRESPONDE"]["C"])
    # si se corrige, la carpeta se pasa a la nueva subserie (no quedan dos copias)
    p.corregir("102", mon)
    r = p.armar()
    assert r["movidos"] == 1 and not una.exists()
    assert len(list(dest.rglob("IMI-GOB-2099-0003-O.pdf"))) == 1
    p.corregir("102", NO_CORRESPONDE)
    p.armar()
    assert len(list((dest / nucleo.YA_NO).rglob("IMI-GOB-2099-0003-O.pdf"))) == 1
    assert [c.value for c in wb["RESUMEN"]["B"]][1:8][0] == "Resolución de conflictos sociales"


def test_otra_bandeja_abierta_avisa():
    from app import nucleo
    from piezas import quipux as Q
    con = Q.Conexion(navegador=Nav(BandejaFalsa("Recibidos")))
    p = nucleo.Proyecto("Otra Persona", GOB)
    with pytest.raises(Q.QuipuxError, match="Enviados"):
        p.leer_enviados(nucleo.quipux_de(None, lambda: con), None, hasta=dt.date(2099, 3, 31))


class VentanaDeEntrada(BandejaFalsa):
    """La primera ventana de Quipux: tiene la misma sesión, pero no la bandeja (esa se abre en otra ventana)."""

    def evaluar(self, expr, espera=20, promesa=False):
        if "paginador_reload_obtener_dato" in expr:
            return {"carpeta": "", "__texto": "", "__html": "<form></form>", "__puntos": 0, "__menu": [],
                    "__top": "https://docs3.ibarra.gob.ec:8056/"}
        return super().evaluar(expr, espera, promesa)


def test_la_bandeja_esta_en_la_segunda_ventana():
    from app import nucleo
    from piezas import rutas
    from piezas import quipux as Q
    nav = Nav(VentanaDeEntrada())
    una = nav.pestanas()
    nav.pestanas = lambda: una + Nav(BandejaFalsa()).pestanas()
    p = nucleo.Proyecto("Persona Ventanas", GOB, "", Q.URL, "2099-01-01")
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=nav))
    assert p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))["total"] == 41
    nav.pestanas = lambda: una                      # sin la bandeja: se avisa y queda el diagnóstico
    with pytest.raises(Q.QuipuxError, match="No se encontró la bandeja"):
        p.leer_enviados(nucleo.quipux_de(None, lambda: Q.Conexion(navegador=nav)), None)
    assert (rutas.carpeta_trabajo() / "diagnostico" / "bandeja_no_reconocida.txt").is_file()


def test_bandeja_segun_el_menu():
    from app.bandeja import bandeja_del_menu
    menu = [["Recibidos", "cuerpo.php?carpeta=2&x=1"], ["Enviados (3)", "cuerpo.php?carpeta=81&amp;x=1"],
            ["No Enviados", "cuerpo.php?carpeta=8"]]
    assert bandeja_del_menu(menu, "81") == "Enviados (3)"
    assert bandeja_del_menu(menu, "8") == "No Enviados"
    assert bandeja_del_menu(menu, "") == "" and bandeja_del_menu(menu, "5") == ""


def test_dia_demasiado_lleno_queda_pendiente():
    from app import bandeja
    from piezas import quipux as Q
    tab = BandejaFalsa()
    tab.docs += [{"id": str(900 + i), "fecha": "2099-01-20", "asunto": f"Otro {i}", "tipo": "3",
                  "numero": f"X-2099-{900 + i}-M"} for i in range(10)]
    con = Q.Conexion(navegador=Nav(tab))
    con.esperar_entrada()
    q = bandeja.Quipux(con.sesion.tab, con.url)
    info = q.datos_bandeja()
    inc = []
    docs = q.recorrer(info["params"], dt.date(2099, 1, 1), dt.date(2099, 1, 31), incompletos=inc)
    assert inc == [{"dia": "2099-01-20", "tipo": "Memorando", "total": 35, "tomados": 30}]
    assert len(docs) == 2 + 30 + 10            # 2 del mes + 30 memorandos (de 35) + 10 oficios


def test_sesion_cerrada_no_se_toma_como_cero_documentos():
    from app import nucleo
    from piezas import quipux as Q
    tab = BandejaFalsa()
    p = nucleo.Proyecto("Persona Sesion", GOB, "", Q.URL, "2099-01-01")
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=Nav(tab)))
    tab.viva = False
    with pytest.raises(Q.QuipuxError, match="sesión"):
        p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))
    assert not p.datos["leido"]
    tab.viva = True
    assert p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))["total"] == 41


def _persona(nombre, tab, docs_extra=()):
    from app import nucleo
    from piezas import quipux as Q
    tab.docs += list(docs_extra)
    p = nucleo.Proyecto(nombre, GOB, "", Q.URL, "2099-01-01")
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=Nav(tab)))
    p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))
    p.clasificar()
    p.descargar(q)
    return p, p.armar(), q


def test_juntar_en_el_archivo_de_la_responsable():
    import openpyxl
    from app import nucleo
    from piezas import quipux as Q
    a, ra, qa = _persona("Compañera Ficticia", BandejaFalsa())
    tab = BandejaFalsa()                                  # la jefa: uno en común (con otro id) y uno propio
    comun = dict(tab.docs[2], id="7002")
    tab.docs = [comun, {"id": "7001", "fecha": "2099-03-01", "asunto": "Plan de acción de gobernabilidad",
                        "tipo": "3", "numero": "IMI-JEFA-2099-0001-M"}]
    b, rb, _ = _persona("Jefa Ficticia", tab)
    assert ra["copiados"] >= 39 and rb["copiados"] == 2
    r = nucleo.juntar(None, [b.destino, a.destino], "Jefa Ficticia")
    assert r["copiados"] == ra["copiados"] + 1 and r["repetidos"] == 1 and not r["perdidos"]
    assert r["personas"] == ["Compañera Ficticia", "Jefa Ficticia"]
    ws = openpyxl.load_workbook(r["excel"])["INDICE"]
    por = {f[2]: f[5] for f in ws.iter_rows(min_row=2, values_only=True)}
    assert por["IMI-GOB-2099-0003-O"] == "Jefa Ficticia y Compañera Ficticia"
    assert por["IMI-GOB-2099-0001-M"] == "Compañera Ficticia"
    assert len(list(r["destino"].rglob("IMI-GOB-2099-0003-O.pdf"))) == 1
    nombres = [x.parent.name for x in r["destino"].rglob("*-?.pdf")]
    assert any(" - Jefa Ficticia - IMI-JEFA-2099-0001-M" in n for n in nombres)
    assert any(" - Compañera Ficticia - IMI-GOB-2099-0001-M" in n for n in nombres)
    assert any(" - VARIAS PERSONAS - IMI-GOB-2099-0003-O" in n for n in nombres)
    tot = [f for f in openpyxl.load_workbook(r["excel"])["POR PERSONA"].iter_rows(values_only=True)]
    assert tot[0][2:] == ("Compañera Ficticia", "Jefa Ficticia") and tot[-1][2:] == (ra["copiados"], 2)
    # otra vez solo con una: no se pierde ni se duplica nada; los archivos de cada una siguen
    r2 = nucleo.juntar(None, [b.destino], "Jefa Ficticia")
    assert r2["copiados"] == r["copiados"] and not r2["perdidos"]
    assert len(list(r2["destino"].rglob("*.pdf"))) == len(list(r["destino"].rglob("*.pdf")))
    assert list(a.destino.rglob("IMI-GOB-2099-0003-O.pdf"))
    with pytest.raises(ValueError, match="no es un archivo armado"):
        nucleo.leer_datos_archivo(a.dir)
    # Quipux de la compañera abierto cuando toca otra persona: no se mezcla
    otra = nucleo.Proyecto("Otra Persona", GOB, "", Q.URL, "2099-01-01")
    with pytest.raises(Q.QuipuxError, match="Compañera Ficticia"):
        otra.leer_enviados(qa, None, hasta=dt.date(2099, 3, 31))


def test_la_jefa_tambien_hizo_trabajos_de_participacion(tmp_path):
    import openpyxl
    from app import nucleo
    from app.clasificar import NO_CORRESPONDE
    from app.revisar import Revision
    asuntos = {"1": "Informe de rendición de cuentas 2098", "2": "Convenio de cogestión barrio Ficticio",
               "3": "Informe sobre el conflicto entre la comuna y la hacienda", "4": "Solicitud de vacaciones",
               "5": "Registro de actores sociales", "6": "Seguimiento del presupuesto participativo"}
    def docs():
        return [{"id": k, "numero": f"IMI-J-2099-{k}-M", "fecha": "2099-01-0" + k, "asunto": a}
                for k, a in asuntos.items()]
    karina = nucleo.Proyecto("Compañera Ficticia", GOB)
    karina.agregar(docs())
    karina.clasificar()
    k = {d["id"]: d["clase"] for d in karina.docs}
    assert k["1"] == k["2"] == k["4"] == k["6"] == NO_CORRESPONDE
    karina.corregir("1", NO_CORRESPONDE)                  # para ella no; para la jefa sí puede ser
    jefa = nucleo.Proyecto("Jefa Ficticia", GOB)
    jefa.datos["otras_unidades"] = True
    jefa.agregar(docs())
    jefa.clasificar()
    j = {d["id"]: d for d in jefa.docs}
    par = "Unidad de Participación Ciudadana / "
    assert j["1"]["clase"].startswith(par + "Rendición") and j["2"]["clase"].startswith(par + "Gestión de Convenios")
    assert j["6"]["clase"].startswith(par + "Presupuesto") and j["4"]["clase"] == NO_CORRESPONDE
    assert j["3"]["clase"].startswith(GOB)
    # la misma subserie está en las dos unidades: gana la suya y queda para revisar
    assert j["5"]["clase"].startswith(GOB) and j["5"]["confianza"] == "baja"
    for d in jefa.docs:
        c = jefa.carpeta_bajados(d)
        c.mkdir(parents=True)
        (c / "a.pdf").write_bytes(_pdf(d["asunto"]))
        d["bajado"] = ["a.pdf"]
    r = jefa.armar()
    assert sorted(x.name for x in r["destino"].iterdir() if x.is_dir()) == [GOB, "Unidad de Participación Ciudadana"]
    wb = openpyxl.load_workbook(r["excel"])
    assert {f[6] for f in wb["INDICE"].iter_rows(min_row=2, values_only=True)} == {
        GOB, "Unidad de Participación Ciudadana"}
    assert wb["RESUMEN"].max_row == 1 + 18 + 1
    # revisar una carpeta con las dos unidades: el mismo nombre de subserie se distingue por la unidad de arriba
    for u in ("Gobernabilidad", "Participación Ciudadana"):
        (tmp_path / "suyo" / u / "Registro de actores sociales").mkdir(parents=True)
        (tmp_path / "suyo" / u / "Registro de actores sociales" / "x.txt").write_text(u, encoding="utf-8")
    clf = jefa.clasificador()
    rev = Revision(clf.cuadro, clf.unidad, tmp_path / "suyo", clf)
    rev.revisar()
    assert sorted(a.actual.split(" / ")[0] for a in rev.archivos) == [GOB, "Unidad de Participación Ciudadana"]


def _jefa(destino=""):
    from app import nucleo
    tab = BandejaFalsa()
    tab.docs = [{"id": "7001", "fecha": "2099-03-01", "asunto": "Plan de acción de gobernabilidad",
                 "tipo": "3", "numero": "IMI-JEFA-2099-0001-M"}]
    if destino:
        nucleo.Proyecto("Jefa Ficticia", GOB, destino).guardar()
    return _persona("Jefa Ficticia", tab)


def test_juntar_aunque_armaran_en_la_misma_carpeta(tmp_path):
    from app import nucleo
    misma = str(tmp_path / "ARCHIVO DE LA OFICINA")
    nucleo.Proyecto("Compañera Ficticia", GOB, misma).guardar()
    _, ra, _ = _persona("Compañera Ficticia", BandejaFalsa())
    _jefa(misma)                                         # aquí se pierde el registro de la compañera
    assert nucleo.leer_datos_archivo(misma)["persona"] == "Jefa Ficticia"
    pdfs = len(list(Path(misma).rglob("*.pdf")))
    nombres = [x["persona"] for x in nucleo.personas_para_juntar()]
    r = nucleo.trabajo_juntar(None, nombres, [], "Jefa Ficticia")
    assert r["personas"] == ["Compañera Ficticia", "Jefa Ficticia"] and r["copiados"] == ra["copiados"] + 1
    assert any("misma carpeta" in x for x in r["avisos"]) and Path(r["excel"]).name == "INDICE DE LA UNIDAD.xlsx"
    assert len(list(Path(misma).rglob("*.pdf"))) == pdfs                       # cada una lo suyo, sin repetir
    for n in nombres:
        assert nucleo.Proyecto(n).destino == Path(misma) / n
        assert nucleo.leer_datos_archivo(Path(misma) / n)["persona"] == n
    assert not nucleo.trabajo_juntar(None, nombres, [], "Jefa Ficticia")["avisos"]


def test_juntar_con_el_excel_abierto_sin_armar_y_con_usb_ausente(tmp_path, monkeypatch):
    import shutil
    from app import nucleo
    from piezas import excel
    a, ra, _ = _persona("Compañera Ficticia", BandejaFalsa())
    b, _, _ = _jefa()
    las_dos = ["Compañera Ficticia", "Jefa Ficticia"]
    shutil.rmtree(a.destino)                             # descargó pero no armó: se arma solo al juntar
    r = nucleo.trabajo_juntar(None, las_dos, [{"persona": "Otra", "ruta": str(tmp_path / "usb")}], "Jefa Ficticia")
    assert r["copiados"] == ra["copiados"] + 1 and any("USB" in x for x in r["avisos"])
    guardar = excel.guardar

    def abierto(hojas, ruta):
        if Path(ruta).name == "INDICE DE LA UNIDAD.xlsx":
            raise PermissionError(13, "Permission denied", str(ruta))
        return guardar(hojas, ruta)
    monkeypatch.setattr(excel, "guardar", abierto)
    r = nucleo.trabajo_juntar(None, las_dos, [], "Jefa Ficticia")
    assert r["copiados"] == ra["copiados"] + 1 and "(nuevo " in Path(r["excel"]).name and Path(r["excel"]).exists()
    # un documento bloqueado no detiene a los demás
    copy2 = shutil.copy2

    def bloqueado(o, d):
        if "0003-O" in str(o):
            raise PermissionError(13, "Permission denied", str(o))
        return copy2(o, d)
    monkeypatch.setattr(shutil, "copy2", bloqueado)
    r = nucleo.juntar(None, [a.destino, b.destino], "Otra Responsable")
    assert r["copiados"] == ra["copiados"] and [e["numero"] for e in r["errores"]] == ["IMI-GOB-2099-0003-O"]


def test_volver_a_juntar_actualiza_lo_mismo():
    import openpyxl
    from app import nucleo
    from app.clasificar import NO_CORRESPONDE
    a, ra, _ = _persona("Compañera Ficticia", BandejaFalsa())
    _jefa()
    las_dos = ["Compañera Ficticia", "Jefa Ficticia"]
    r1 = nucleo.trabajo_juntar(None, las_dos, [], "Jefa Ficticia")
    a = nucleo.Proyecto("Compañera Ficticia")
    mon = next(f for f in nucleo.cargar_cuadro().de_unidad(GOB) if f.subserie == "Monitoreo normativo")
    a.corregir("102", mon.clave)                          # cambia de subserie
    a.corregir("100", NO_CORRESPONDE)                     # ya no corresponde
    r2 = nucleo.trabajo_juntar(None, las_dos, [], "Jefa Ficticia")
    assert r2["excel"] == r1["excel"] and r2["copiados"] == r1["copiados"] - 1 and r2["quitados"] == 1
    uni = r2["destino"]
    (uno,) = uni.rglob("IMI-GOB-2099-0003-O.pdf")
    assert "Monitoreo normativo" in str(uno)
    (sale,) = uni.rglob("IMI-GOB-2099-0001-M.pdf")
    assert nucleo.YA_NO in str(sale)
    filas = list(openpyxl.load_workbook(r2["excel"])["INDICE"].iter_rows(min_row=2, values_only=True))
    assert len(filas) == r2["copiados"] and all(f[7] and f[8] for f in filas)      # todos con serie y subserie
    assert "IMI-GOB-2099-0001-M" not in {f[2] for f in filas} and {f[5] for f in filas} == set(las_dos)
    a.corregir("100", mon.clave)                          # se arrepintió: vuelve
    assert nucleo.trabajo_juntar(None, las_dos, [], "Jefa Ficticia")["copiados"] == r1["copiados"]


def _a_mano(raiz):
    """«KARINA M» y «MARIA C» hechas a mano, sin registro del programa (nombres y documentos ficticios)."""
    k = raiz / "KARINA M"
    m = raiz / "MARIA C"
    conflictos = k / "Gestión de Gobernabilidad" / "Resolución de conflictos sociales"
    monitoreo = m / "05 Monitoreo normativo"
    for d in (conflictos / "2098", monitoreo, m / "varios"):
        d.mkdir(parents=True)
    (conflictos / "2098" / "IMI-GOB-2098-0010-M.pdf").write_bytes(_pdf(
        "Memorando Nro. IMI-GOB-2098-0010-M\nIbarra, 12 de marzo de 2098\nPARA: Persona Dos\nASUNTO: Informe ficticio"))
    (conflictos / "acta firmada.pdf").write_bytes(_pdf("Acta de mediación ficticia"))
    (conflictos / "acta firmada (copia).pdf").write_bytes((conflictos / "acta firmada.pdf").read_bytes())
    (monitoreo / "IMI-GOB-2098-0020-O.pdf").write_bytes(_pdf("escaneado uno"))
    (monitoreo / "copia IMI-GOB-2098-0010-M.pdf").write_bytes(_pdf("Memorando Nro. IMI-GOB-2098-0010-M"))
    (m / "varios" / "solicitud de vacaciones.pdf").write_bytes(_pdf("vacaciones"))
    return k, m


def test_nombre_abreviado_de_la_carpeta():
    from app.carpetas import misma_abreviada, nombre_completo
    assert misma_abreviada("KARINA M", "Karina Moreta") and misma_abreviada("María C.", "MARIA JOSE CARRERA")
    assert not misma_abreviada("KARINA M", "Maria Carrera") and not misma_abreviada("", "Karina")
    assert nombre_completo("KARINA M", ["Karina Moreta", "Maria Carrera"]) == "Karina Moreta"
    assert nombre_completo("KARINA M", ["Karina Moreta", "Karina Mora"]) == "KARINA M"       # dos posibles: no adivina


def test_juntar_carpetas_que_ya_existen_hechas_a_mano(tmp_path):
    import openpyxl
    from app import carpetas, nucleo
    raiz = tmp_path / "Archivo de la oficina"
    k, m = _a_mano(raiz)
    antes = _foto(raiz)
    assert not nucleo.personas()                          # nadie ha entrado a Quipux en este programa
    hall = carpetas.reconocer(raiz)
    assert [x["persona"] for x in hall] == ["KARINA M", "MARIA C"]                   # eligió la de arriba: las dos
    assert [x["ruta"] for x in carpetas.reconocer(k)] == [str(k)]                    # o cada una
    r = nucleo.trabajo_juntar(None, [], hall, "Maria Carrera")
    assert r["personas"] == ["KARINA M", "Maria Carrera"] and not r["perdidos"] and not r["errores"]
    filas = {f[2].split()[0] if "SIN" not in f[2] else f[3]: f for f in
             openpyxl.load_workbook(r["excel"])["INDICE"].iter_rows(min_row=2, values_only=True)}
    assert set(filas) == {"IMI-GOB-2098-0010-M", "IMI-GOB-2098-0020-O", "acta firmada"} and r["copiados"] == 3
    memo = filas["IMI-GOB-2098-0010-M"]
    assert memo[1] == "2098-03-12" and memo[3] == "Informe ficticio" and memo[4] == "Persona Dos"
    assert memo[5] == "KARINA M y Maria Carrera" and memo[8] == "Resolución de conflictos sociales"
    assert filas["IMI-GOB-2098-0020-O"][5] == "Maria Carrera"
    assert filas["IMI-GOB-2098-0020-O"][8] == "Monitoreo normativo"
    noc = [f[2] for f in openpyxl.load_workbook(r["excel"])["NO_CORRESPONDE"].iter_rows(min_row=2, values_only=True)]
    assert noc == ["solicitud de vacaciones"] and any("1 documentos no están" in x for x in r["avisos"])
    assert _foto(raiz) == antes                           # sus carpetas no se tocan
    # mueven uno de subserie y vuelven a juntar: se actualiza lo mismo
    nuevo = m / "Estabilidad institucional"
    nuevo.mkdir()
    (m / "05 Monitoreo normativo" / "IMI-GOB-2098-0020-O.pdf").rename(nuevo / "IMI-GOB-2098-0020-O.pdf")
    r2 = nucleo.trabajo_juntar(None, [], hall, "Maria Carrera")
    (uno,) = r2["destino"].rglob("IMI-GOB-2098-0020-O.pdf")
    assert "Estabilidad institucional" in str(uno) and r2["copiados"] == 3 and r2["excel"] == r["excel"]
    with pytest.raises(ValueError, match="todo junto"):
        carpetas.reconocer(r["destino"])


def test_juntar_carpetas_del_programa_sin_lo_guardado(tmp_path):
    """Se perdió lo guardado o son otra computadora: con las carpetas basta, aunque les cambien el nombre."""
    import shutil
    from app import carpetas, nucleo
    a, ra, _ = _persona("Compañera Ficticia", BandejaFalsa())
    b, _, _ = _jefa()
    raiz = tmp_path / "Escritorio"
    shutil.copytree(a.destino, raiz / "COMPAÑERA F")
    shutil.copytree(b.destino, raiz / "JEFA F")
    shutil.rmtree(nucleo.carpeta_personas())
    hall = carpetas.reconocer(raiz)
    assert [x["persona"] for x in hall] == ["Compañera Ficticia", "Jefa Ficticia"]
    r = nucleo.trabajo_juntar(None, [], hall, "Jefa Ficticia")
    assert r["copiados"] == ra["copiados"] + 1 and r["personas"] == ["Compañera Ficticia", "Jefa Ficticia"]
    assert not r["avisos"] and not r["perdidos"]
    # las que quedaron en la carpeta ARCHIVO del programa salen solas al abrir
    assert [x["persona"] for x in carpetas.recordadas()] == ["Compañera Ficticia", "Jefa Ficticia"]
    # si dentro cambiaron un documento de sitio, se encuentra por su número
    (doc,) = (raiz / "COMPAÑERA F").rglob("2099-02-10 - IMI-GOB-2099-0003-O*")
    otro = raiz / "COMPAÑERA F" / GOB / "Control y Seguimiento Institucional" / "Monitoreo normativo" / doc.name
    shutil.move(doc, otro)
    d = carpetas.leer(raiz / "COMPAÑERA F", "Compañera Ficticia")
    x = next(d for d in d["docs"] if d["numero"] == "IMI-GOB-2099-0003-O")
    assert x["clase"].endswith("Monitoreo normativo") and len(x["archivos_en"]) == 2
    assert len(d["docs"]) == ra["copiados"]


def test_destinatario_del_documento():
    from app import nucleo, registro
    memo = registro.destinatario("Memorando Nro. IMI-GOB-2098-0001-M\nIbarra, 12 de marzo de 2098\nPARA:\n"
                                 "Lic. Persona Ficticia Dos\nDirector de Participación Ciudadana\nASUNTO:\nAlgo")
    assert memo == {"nombre": "Lic. Persona Ficticia Dos", "cargo": "Director de Participación Ciudadana", "entidad": ""}
    varios = registro.destinatario("PARA: Ing. Uno Ficticio\nJefe de Algo\nSra. Dos Ficticia\nSecretaria\nASUNTO: x")
    assert varios["nombre"] == "Ing. Uno Ficticio; Sra. Dos Ficticia" and varios["cargo"] == "Jefe de Algo; Secretaria"
    oficio = registro.destinatario("Oficio Nro. IMI-GOB-2098-0002-O\nAsunto: Algo\nSeñor Ingeniero\nTres Ficticio\n"
                                   "Presidente\nGAD PARROQUIAL FICTICIO\nEn su Despacho\nDe mi consideración:")
    assert oficio == {"nombre": "Tres Ficticio", "cargo": "Presidente", "entidad": "GAD PARROQUIAL FICTICIO"}
    assert registro.destinatario("Acta sin nadie") == {"nombre": "", "cargo": "", "entidad": ""}
    c = nucleo.cargar_cuadro()
    ent = registro.entidad_del_cuadro("Director de Participación Ciudadana", c)
    assert ent == "DIRECCIÓN DE GESTIÓN DE PARTICIPACIÓN CIUDADANA Y GOBERNABILIDAD"
    assert registro.pestana("", ent) == "PARTICIPACION"
    assert registro.entidad_del_cuadro("Responsable de Gobernabilidad", c) == "UNIDAD DE GOBERNABILIDAD"
    assert registro.pestana("", registro.entidad_del_cuadro("Directora Administrativa", c)) == "G.ADMINIST"
    assert registro.pestana("Director de Obras Públicas", "") == "OBRAS PUB"
    assert registro.entidad_del_cuadro("Directora", c) == "" and registro.pestana("", "") == "OTROS"
    assert registro.pestana("Alcalde", "GAD FICTICIO DE OTRO CANTÓN") == "OTROS"


def test_compensado_con_el_formato_del_archivador_de_antes(tmp_path):
    import openpyxl
    from app import carpetas, nucleo, registro
    raiz = tmp_path / "Archivo"
    k, m = _a_mano(raiz)
    dos = k / "Gestión de Gobernabilidad" / "Resolución de conflictos sociales" / "2098" / "IMI-GOB-2098-0030-M"
    dos.mkdir()
    (dos / "IMI-GOB-2098-0030-M.pdf").write_bytes(_pdf(
        "Memorando Nro. IMI-GOB-2098-0030-M\nIbarra, 2 de abril de 2098\nPARA: Lic. Persona Dos Ficticia\n"
        "Director de Participación Ciudadana\nASUNTO: =Informe de mediación"))
    (dos / "fotos.pdf").write_bytes(_pdf("anexo"))
    viejo = openpyxl.Workbook()                          # un registro del archivador de antes, junto a las carpetas
    ws = viejo.active
    ws.title = "OBRAS PUB"
    for j, x in enumerate(["REMITENTE", "CARGO", "ENTIDAD", "FECHA EMISION", "NRO DOC", "FECHA RECEPCION", "ASUNTO"], 1):
        ws.cell(3, j, x)
    ws.append(["Ing. Ficticia Persona Cuatro", "Directora de Obras Públicas", "DIRECCIÓN FICTICIA DE OBRAS PÚBLICAS"])
    viejo.save(k / "REGISTRO_DOCUMENTOS_RECIBIDOS.xlsx")
    (m / "05 Monitoreo normativo" / "IMI-GOB-2098-0040-M.pdf").write_bytes(_pdf(
        "Memorando Nro. IMI-GOB-2098-0040-M\nPARA: Persona Cuatro Ficticia\nASUNTO: Otro"))
    (m / "05 Monitoreo normativo" / "IMI-GOB-2098-0041-M.pdf").write_bytes(_pdf(
        "Memorando Nro. IMI-GOB-2098-0041-M\nPARA: Sr. Quinto Inventado\nASUNTO: Otro"))
    (m / "05 Monitoreo normativo" / "IMI-GOB-2098-0042-M.pdf").write_bytes(_pdf(
        "Memorando Nro. IMI-GOB-2098-0042-M\nPARA: Sr. Quinto Inventado\nASUNTO: Otro"))
    hall = carpetas.reconocer(raiz)

    def leer(r):
        wb = openpyxl.load_workbook(r["registro"]["ruta"])
        cab = [c.value for c in wb["COMPENSADO"][3]]
        return wb, {h.title: {f[6]: dict(zip(cab, f)) for f in h.iter_rows(min_row=4, values_only=True)} for h in wb}

    r = nucleo.trabajo_juntar(None, [], hall, "Maria Carrera")
    wb, h = leer(r)
    assert r["registro"]["ruta"] == r["destino"] / "REGISTRO_DOCUMENTOS_ENVIADOS.xlsx"
    assert wb.sheetnames == ["COMPENSADO"] + registro.ORDEN
    ws, todo = wb["COMPENSADO"], h["COMPENSADO"]
    assert [c.value for c in ws[3]] == ["SERIE DOCUMENTAL", "SUBSERIE DOCUMENTAL", "DESTINATARIO", "CARGO", "ENTIDAD",
                                        "FECHA EMISION", "NRO DOC", "FECHA RECEPCION", "ASUNTO", "DESCRIPCION ANEXOS",
                                        "DIRECCION", "ENVIADO POR"]
    assert (ws["A3"].fill.fgColor.rgb, ws["A3"].font.name, ws["A3"].font.sz, ws.freeze_panes) == (
        "00D9E1F2", "Aptos Narrow", 10, "A4")
    assert len(todo) == r["copiados"] == 7                 # el registro viejo no entra como documento
    x = todo["IMI-GOB-2098-0030-M"]
    assert x["DESTINATARIO"] == "Lic. Persona Dos Ficticia" and x["CARGO"] == "Director de Participación Ciudadana"
    assert x["FECHA EMISION"] == dt.datetime(2098, 4, 2) == x["FECHA RECEPCION"] and x["DIRECCION"] == "GAD MUNICIPAL"
    assert x["DESCRIPCION ANEXOS"] == "DIGITAL: fotos.pdf" and x["ENVIADO POR"] == "KARINA M"
    assert x["ASUNTO"] == "=Informe de mediación" and x["SUBSERIE DOCUMENTAL"] == "Resolución de conflictos sociales"
    assert "IMI-GOB-2098-0030-M" in h["PARTICIPACION"]
    assert todo["IMI-GOB-2098-0010-M"]["DESCRIPCION ANEXOS"] == "S/A"
    assert h["OBRAS PUB"]["IMI-GOB-2098-0040-M"]["ENTIDAD"] == "DIRECCIÓN FICTICIA DE OBRAS PÚBLICAS"
    assert "IMI-GOB-2098-0041-M" in h["OTROS"] and sum(len(v) for t, v in h.items() if t != "COMPENSADO") == 7
    assert r["registro"]["sin_cargo"] >= 2
    # completan a mano una sola fila: se respeta y sirve para las demás de esa persona
    for fila in ws.iter_rows(min_row=4):
        if fila[6].value == "IMI-GOB-2098-0041-M":
            fila[3].value, fila[4].value = "Concejal Ficticio", "CONCEJO MUNICIPAL"
    wb.save(r["registro"]["ruta"])
    _, h = leer(nucleo.trabajo_juntar(None, [], hall, "Maria Carrera"))
    assert {"IMI-GOB-2098-0041-M", "IMI-GOB-2098-0042-M"} == set(h["CONCEJO MUN"]) and len(h["COMPENSADO"]) == 7


def test_ventana_agregar_carpetas_y_recordarlas(tmp_path, monkeypatch):
    from PySide6.QtWidgets import QApplication, QFileDialog
    from app import ventana
    app = QApplication.instance() or QApplication([])
    raiz = tmp_path / "Archivo de la oficina"
    _a_mano(raiz)
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *x, **k: str(raiz))
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda s, m: avisos.append(m))
    monkeypatch.setattr(ventana.Ventana, "abrir", lambda s, x: abiertos.append(Path(x).name))
    monkeypatch.setattr(ventana.Ventana, "en_segundo_plano",
                        lambda s, f, *x, al_terminar=None, al_fallar=None: al_terminar(f(None, *x)))
    avisos, abiertos = [], []
    w = ventana.Ventana()
    w.tabs.setCurrentIndex(5)
    w._agregar_archivo()
    assert w.lista.count() == 2 and "KARINA M" in avisos[0] and "MARIA C" in avisos[0]
    w._agregar_archivo()
    assert w.lista.count() == 2                           # no se repiten
    w.close()
    w = ventana.Ventana()                                 # se cierra y se vuelve a abrir: siguen ahí
    w.tabs.setCurrentIndex(5)
    assert w.lista.count() == 2
    w.e_responsable.setText("Maria Carrera")
    w.juntar()
    assert abiertos == ["UNIDAD - Maria Carrera", "REGISTRO_DOCUMENTOS_ENVIADOS.xlsx"]
    w.close()
    app.processEvents()


def test_ventana_juntar_dice_donde_quedo(monkeypatch):
    """Con el trabajo en segundo plano de verdad: al terminar avisa y abre la carpeta y el Excel."""
    import threading
    import time
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    from app import nucleo, ventana
    app = QApplication.instance() or QApplication([])
    _persona("Compañera Ficticia", BandejaFalsa())
    _jefa()
    w = ventana.Ventana()
    avisos, abiertos, hilos = [], [], []
    monkeypatch.setattr(w, "aviso", lambda m: (avisos.append(m), hilos.append(threading.current_thread())))
    monkeypatch.setattr(w, "error", lambda m: avisos.append("ERROR " + m))
    monkeypatch.setattr(w, "abrir", lambda x: abiertos.append(Path(x).name))
    w.tabs.setCurrentIndex(5)
    w._refrescar()
    assert w.lista.count() == 2
    w.e_responsable.setText("Jefa Ficticia")
    assert "UNIDAD - Jefa Ficticia" in w.l_donde.text()
    w.juntar()
    fin = time.monotonic() + 40
    while not abiertos and time.monotonic() < fin and not any(a.startswith("ERROR") for a in avisos):
        app.processEvents()
        time.sleep(0.01)
    assert abiertos == ["UNIDAD - Jefa Ficticia", "REGISTRO_DOCUMENTOS_ENVIADOS.xlsx"], avisos
    assert "UNIDAD - Jefa Ficticia" in avisos[-1] and "solo hay lo de una" not in avisos[-1]
    assert hilos == [threading.main_thread()]
    w.lista.item(0).setCheckState(Qt.CheckState.Unchecked)      # quitar la marca a alguien se respeta
    w._refrescar()
    assert [m for _, m in w._en_lista()] == [False, True]
    assert nucleo.carpeta_unidad("Jefa Ficticia").is_dir()
    w.close()
    app.processEvents()


def _foto(raiz):
    return {str(p.relative_to(raiz)): p.read_bytes() for p in Path(raiz).rglob("*.pdf")}


def test_hacerlo_de_nuevo_con_la_carpeta_ya_armada(tmp_path):
    """Otra computadora (o se perdió lo guardado): elige su carpeta y solo queda lo nuevo."""
    import shutil
    from app import nucleo
    p, r, _ = _persona("Compañera Ficticia", BandejaFalsa())
    mon = next(f.clave for f in nucleo.cargar_cuadro().de_unidad(GOB) if f.subserie == "Monitoreo normativo")
    p.corregir("100", mon)
    p.armar()
    carpeta = tmp_path / "USB" / "lo de ella"
    shutil.copytree(p.destino, carpeta)
    shutil.rmtree(nucleo.carpeta_personas())
    shutil.rmtree(nucleo.rutas.carpeta_trabajo() / "ARCHIVO")
    antes = _foto(carpeta)
    from piezas import quipux as Q
    tab = BandejaFalsa()
    tab.docs.append({"id": "900", "fecha": "2099-03-25", "asunto": "Informe del conflicto entre comunas nuevas",
                     "tipo": "3", "numero": "IMI-GOB-2099-0900-M"})
    n = nucleo.Proyecto("COMPAÑERA FICTICIA", GOB, "", Q.URL, "2099-01-01")
    assert n.usar_carpeta(carpeta)["ya_estan"] == r["copiados"]       # antes de leer Quipux ya se sabe qué hay
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=Nav(tab)))
    n.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))
    n.aplicar_carpeta()
    n.clasificar()
    assert len(n.docs) == 42 and next(d for d in n.docs if d["id"] == "100")["clase"] == mon
    faltan = {d["id"] for d in n.docs if nucleo.falta_revisar(d)}
    assert "900" in faltan and not faltan & {d["id"] for d in n.docs if d.get("ya_esta")}
    n.descargar(q)
    pedidos = " ".join(u for u in tab.pedidos if "descargar_archivo" in u)
    assert "radi_nume=900" in pedidos and "radi_nume=102" not in pedidos and "radi_nume=501" not in pedidos
    r2 = n.armar()
    assert n.destino == carpeta.resolve() and r2["copiados"] == r["copiados"] + 1 and r2["movidos"] == 0
    despues = _foto(carpeta)
    assert {k: despues[k] for k in antes} == antes and len(despues) == len(antes) + 1
    assert len(nucleo.leer_datos_archivo(carpeta)["docs"]) == r["copiados"] + 1
    assert n.usar_carpeta(carpeta)["faltan"] == 0 and _foto(carpeta) == despues      # otra vez: nada cambia
    # corregir uno que ya estaba: su carpeta pasa a la nueva subserie, sin quedar dos veces
    est = next(f.clave for f in nucleo.cargar_cuadro().de_unidad(GOB) if f.subserie == "Estrategias de gobernabilidad")
    n.corregir("102", est)
    assert n.armar()["movidos"] == 1 and len(list(carpeta.rglob("IMI-GOB-2099-0003-O.pdf"))) == 1


def test_hacerlo_de_nuevo_con_una_carpeta_hecha_a_mano(tmp_path):
    import openpyxl
    from app import nucleo
    from piezas import quipux as Q
    raiz = tmp_path / "Mis memos"
    mon = raiz / "05 Monitoreo normativo"
    varios = raiz / "varios" / "IMI-GOB-2099-0003-O informe del conflicto"
    for d in (mon, varios):
        d.mkdir(parents=True)
    (mon / "informe ordenanza.pdf").write_bytes(_pdf("Memorando Nro. IMI-GOB-2099-0004-M"))      # por el encabezado
    (mon / "Respuesta a IMI-GOB-2099-0001-M.pdf").write_bytes(_pdf("Oficio Nro. OTRA-DIR-2099-0077-O"))   # no es él
    (mon / "cita.pdf").write_bytes(_pdf("En respuesta al documento IMI-GOB-2099-0005-O se informa"))      # solo lo cita
    (varios / "IMI-GOB-2099-0003-O.pdf").write_bytes(_pdf("escaneado"))
    (varios / "foto.jpg").write_bytes(b"x")
    (raiz / "copia IMI-GOB-2099-0004-M.pdf").write_bytes(_pdf("escaneado"))
    antes = _foto(raiz)
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=Nav(BandejaFalsa())))
    p = nucleo.Proyecto("Persona Manual", GOB, "", Q.URL, "2099-01-01")
    p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))
    p.clasificar()
    r = p.usar_carpeta(raiz)
    por = {d["numero"]: d for d in p.docs}
    assert {n for n, d in por.items() if d.get("ya_esta")} == {"IMI-GOB-2099-0004-M", "IMI-GOB-2099-0003-O"}
    assert r["ya_estan"] == 2 and r["repetidos"] == 1
    p.descargar(q)
    ra = p.armar()
    assert ra["ya_estaban"] == 2 and not por["IMI-GOB-2099-0003-O"].get("bajado")
    despues = _foto(raiz)
    assert {k: despues[k] for k in antes} == antes                    # lo suyo queda como estaba
    assert len(list(raiz.rglob("*0003-O*.pdf"))) == 1
    wb = openpyxl.load_workbook(ra["excel"])
    assert any("0004-M" in str(f[0]) for f in wb["PENDIENTES"].iter_rows(values_only=True))
    # la responsable también recibe los que estaban a mano, con sus anexos y sin los archivos de al lado
    p.corregir(por["IMI-GOB-2099-0003-O"]["id"], por["IMI-GOB-2099-0004-M"]["clase"])
    p.armar()
    j = nucleo.juntar(None, [raiz], "Jefa Ficticia")
    assert not j["perdidos"] and j["copiados"] == ra["copiados"] + 2
    (foto,) = j["destino"].rglob("foto.jpg")
    assert "0003-O" in foto.parent.name and not list(j["destino"].rglob("cita.pdf"))
    # si después elige otro sitio para armar, lo marcado deja de valer
    p.datos["destino"] = str(tmp_path / "otro sitio")
    p.comprobar_carpeta()
    assert not any(d.get("ya_esta") or d.get("archivos_en") for d in p.docs)


def test_ventana_elegir_la_carpeta_que_ya_tiene(tmp_path, monkeypatch):
    import shutil
    from PySide6.QtWidgets import QApplication, QFileDialog
    from app import nucleo, ventana
    app = QApplication.instance() or QApplication([])
    a, r, _ = _persona("Compañera Ficticia", BandejaFalsa())
    usb = tmp_path / "USB"
    shutil.copytree(a.destino, usb)
    w = ventana.Ventana()
    avisos = []
    monkeypatch.setattr(w, "aviso", avisos.append)
    monkeypatch.setattr(w, "error", lambda m: avisos.append("ERROR " + m))
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *x, **k: str(usb))
    monkeypatch.setattr(w, "en_segundo_plano", lambda f, *x, al_terminar=None, al_fallar=None: al_terminar(f(None, *x)))
    w.elegir_previa()
    assert avisos and f"reconocieron {r['copiados']} Quipux" in avisos[0]
    assert w.c_filtro.currentIndex() == ventana.F_FALTA and w.vista == []       # nada que revisar
    assert w._hay_persona() and w.proyecto.destino == usb.resolve()              # no se pierde al seguir
    assert sum(1 for d in w.proyecto.docs if d.get("ya_esta")) == r["copiados"]
    w.e_destino.setText(str(tmp_path / "otro"))
    assert w._hay_persona() and not any(d.get("ya_esta") for d in w.proyecto.docs)
    assert len(w.proyecto.docs) == 41 and not nucleo.Proyecto("Compañera Ficticia").datos.get("carpeta_previa")
    w.close()
    app.processEvents()


def test_carpeta_equivocada_no_se_mezcla(tmp_path):
    from app import nucleo
    from piezas import quipux as Q
    a, _, q = _persona("Compañera Ficticia", BandejaFalsa())
    otra = nucleo.Proyecto("Otra Persona", GOB, "", Q.URL, "2099-01-01")
    otra.guardar()
    j = nucleo.juntar(None, [a.destino], "Jefa Ficticia")
    for mala in (a.destino, a.destino.parent, nucleo.rutas.carpeta_trabajo(), a.dir, j["destino"]):
        with pytest.raises(Q.QuipuxError):
            otra.usar_carpeta(mala)
    assert not otra.docs and not otra.datos.get("carpeta_previa")
    import shutil
    usb = tmp_path / "USB"
    shutil.copytree(a.destino, usb)
    a.usar_carpeta(usb)
    usb.rename(tmp_path / "desconectada")
    with pytest.raises(Q.QuipuxError, match="conéctela"):
        a.descargar(q)
    assert any(d.get("ya_esta") for d in a.docs)


def test_nombres_largos_caben_en_windows(tmp_path):
    from app import nucleo
    c = nucleo.cargar_cuadro()
    base = Path("/" + "x" * 75)
    for f in c.de_unidad(GOB):
        d = {"id": "1", "fecha": "2099-01-01", "numero": "IMI-DPCG-UGOB-2099-00001-M", "asunto": "a b " * 80,
             "clase": f.clave}
        assert len(str(nucleo.carpeta_de(d, base, c))) <= 215
    assert nucleo.nombre_corto("a" * 200 + ".pdf", 40) == "a" * 36 + ".pdf"


def nucleo_desde():
    from app import nucleo
    return nucleo.Proyecto("Persona Uno").datos["desde"]


def test_primero_pocos_dias_y_despues_todo():
    from app import nucleo
    from piezas import quipux as Q
    p = nucleo.Proyecto("Persona Prueba", GOB, "", Q.URL, "2099-03-01")
    q = nucleo.quipux_de(None, lambda: Q.Conexion(navegador=Nav(BandejaFalsa())))
    assert p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))["total"] == 2
    p.datos["desde"] = "2099-01-01"
    assert p.leer_enviados(q, None, hasta=dt.date(2099, 3, 31))["total"] == 41


def test_ventana_cambiar_de_persona_no_mezcla(tmp_path, monkeypatch):
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from app import ventana
    w = ventana.Ventana()
    monkeypatch.setattr(w, "aviso", lambda *a, **k: None)
    w.c_persona.setCurrentText("Persona Uno")
    w.e_destino.setText(str(tmp_path / "uno"))
    assert w._hay_persona() and w.proyecto.datos["destino"] == str(tmp_path / "uno")
    cerrados = []
    monkeypatch.setattr(w, "_cerrar_navegador", lambda: cerrados.append(1))
    w.c_persona.setCurrentText("Persona Dos")
    assert w._hay_persona() and w.proyecto.persona == "Persona Dos" and "PERSONA DOS" in w.l_quien.text()
    assert w.proyecto.datos["destino"] == "" and cerrados            # ni su carpeta ni su Quipux
    w.c_persona.setCurrentText("Persona Uno")
    assert w._hay_persona() and w.proyecto.datos["destino"] == str(tmp_path / "uno")
    assert w.tabs.count() == 6
    # probar primero con pocos días y luego cambiar la fecha: vale sin volver a pulsar «Usar esta persona»
    from PySide6.QtCore import QDate
    w.f_desde.setDate(QDate(2026, 12, 1))
    assert w._hay_persona() and nucleo_desde() == "2026-12-01"
    w.f_desde.setDate(QDate(2020, 1, 1))
    assert w._hay_persona() and nucleo_desde() == "2020-01-01" and w.proyecto.datos["desde"] == "2020-01-01"
    from piezas import quipux as Q
    perfiles = []
    monkeypatch.setattr(Q, "Conexion", lambda url, perfil=None: perfiles.append(perfil))
    for n in ("Persona Uno", "Persona Dos"):
        w.c_persona.setCurrentText(n)
        assert w._hay_persona()
        w._conexion()()
    assert len(set(perfiles)) == 2                                   # cada una con su propia ventana de Quipux


def test_bloques_mensuales():
    from app.nucleo import bloques_mensuales
    b = bloques_mensuales(dt.date(2098, 11, 15), dt.date(2099, 2, 3))
    assert b == [(dt.date(2098, 11, 15), dt.date(2098, 11, 30)), (dt.date(2098, 12, 1), dt.date(2098, 12, 31)),
                 (dt.date(2099, 1, 1), dt.date(2099, 1, 31)), (dt.date(2099, 2, 1), dt.date(2099, 2, 3))]


# ------------------------------------------------------------------ revisar carpetas que ya tienen
def test_revisar_carpetas_y_copia_ordenada(tmp_path):
    import openpyxl
    from app.clasificar import Clasificador
    from app.cuadro import Cuadro
    from app.revisar import Revision
    raiz = tmp_path / "Mis documentos"
    (raiz / "03 Monitoreo normativo").mkdir(parents=True)
    (raiz / "03 Monitoreo normativo" / "Informe de cumplimiento de la ordenanza.txt").write_text(
        "Informe de cumplimiento de la Ordenanza. Nro. IMI-GOB-2099-0004-M", encoding="utf-8")
    (raiz / "Coordinacion con actores sociales").mkdir()
    (raiz / "Coordinacion con actores sociales" / "Solicitud de vacaciones.txt").write_text("vacaciones",
                                                                                           encoding="utf-8")
    (raiz / "Coordinacion con actores sociales" / "Acta de reunión con moradores del barrio.txt").write_text(
        "Reunión con moradores y dirigentes del barrio", encoding="utf-8")
    (raiz / "Varios").mkdir()
    (raiz / "Varios" / "Convocatoria a reunión con moradores.txt").write_text("Convocatoria a los moradores",
                                                                               encoding="utf-8")
    (raiz / "Varios" / "copia.txt").write_text("Convocatoria a los moradores", encoding="utf-8")   # repetido
    c = Cuadro.ibarra()
    rev = Revision(c, GOB, raiz, Clasificador(c, GOB))
    arch = {Path(a.relativa).name: a for a in rev.revisar()}
    assert arch["Informe de cumplimiento de la ordenanza.txt"].veredicto == "Bien ubicado"
    assert arch["Informe de cumplimiento de la ordenanza.txt"].numeros == ["IMI-GOB-2099-0004-M"]
    assert arch["Acta de reunión con moradores del barrio.txt"].veredicto == "Bien ubicado"
    assert arch["Solicitud de vacaciones.txt"].veredicto == "No es de la unidad"
    assert arch["Convocatoria a reunión con moradores.txt"].veredicto == \
        "Fuera del cuadro: iría en «Coordinación con actores sociales»"
    assert rev.carpetas["Varios"] == ""
    assert len(rev.repetidos()) == 1
    docs = [{"numero": "IMI-GOB-2099-0004-M", "clase": "x"}, {"numero": "IMI-GOB-2099-0099-M", "clase": "x",
                                                             "asunto": "No está"}]
    assert [d["numero"] for d in rev.faltan_de_quipux(docs)] == ["IMI-GOB-2099-0099-M"]
    x = rev.excel(tmp_path / "rev.xlsx", docs)
    wb = openpyxl.load_workbook(x)
    assert wb.sheetnames == ["RESUMEN", "SUBSERIES", "ARCHIVOS", "CARPETAS", "REPETIDOS", "FALTAN_DE_QUIPUX"]
    # copia ordenada: los originales no se tocan
    antes = sorted(str(p) for p in raiz.rglob("*"))
    r = rev.copia_ordenada(tmp_path / "ORDENADO")
    assert sorted(str(p) for p in raiz.rglob("*")) == antes
    co = tmp_path / "ORDENADO" / GOB / "Relaciones Comunitarias" / "Coordinación con actores sociales"
    assert (co / "Convocatoria a reunión con moradores.txt").exists()
    assert (tmp_path / "ORDENADO" / "_REVISAR" / "Coordinacion con actores sociales" /
            "Solicitud de vacaciones.txt").exists()
    assert r["copiados"] == 5


def test_diagnostico():
    from app.ventana import diagnostico
    assert diagnostico(True) == 0


def test_funciona_hasta_el_30_de_abril_de_2027(tmp_path):
    """David 2026-12-26: «dejémoslo por el momento q funcione hasta abril»."""
    from app import NOMBRE, ULTIMO_DIA
    from piezas.caducidad import Caducidad
    cad = Caducidad(NOMBRE, ULTIMO_DIA, sitios=[tmp_path / "estado.dat"])
    assert cad.estado(dt.date(2026, 12, 31))["vigente"]
    assert cad.estado(dt.date(2027, 4, 30))["vigente"]
    vencido = cad.estado(dt.date(2027, 5, 1))
    assert not vencido["vigente"] and vencido["motivo"] == "fecha"
    assert "30/04/2027" in cad.mensaje(vencido)


# ------------------------------------------------------------------ SmartGob (ficticio)
CAB_SG = ["Nro. Documento", "Trámite", "Clasificacion", "Asunto", "Fecha Documento", "Para", "Acciones"]


class TabSmartGob:
    """Contesta lo mismo que el JS de app/smartgob.py dentro de la página (comprobado aparte con PrimeFaces real)."""

    def __init__(self, filas, viejo=False):
        self.filas, self.viejo, self.sesion, self.ultimo, self.pedidos = filas, viejo, True, None, []

    def evaluar(self, js, espera=0, promesa=False):
        import base64
        if "XMLHttpRequest" in js or "fetch(" in js:
            asunto = next(f[3] for f in self.filas if f[0] == self.ultimo)
            pdf = _pdf(f"GAD FICTICIO\nDocumento Nro. {self.ultimo}\nASUNTO: {asunto}\nTexto del documento ficticio.")
            return {"ok": True, "data": base64.b64encode(pdf).decode()}
        _cfg, que, a, b = json.loads("[" + js[js.rindex("})(") + 3:].rstrip().rstrip(";")[:-1] + "]")
        if que == "estado":
            return {"lista": self.sesion}
        if not self.sesion:
            return {"sin": True}
        if que == "pagina":
            self.pedidos.append(a)
            return {"cab": CAB_SG, "filas": self.filas[a * b:(a + 1) * b], "pagina": a,
                    "paginas": -(-len(self.filas) // b)}
        assert que == "documento"
        if not self.viejo or self.ultimo is None:
            self.ultimo = a
        return {"urls": [], "url": "https://smartgob.ibarra.gob.ec/administrativo/procesos/x.xhtml"}


def _filas_sg(n=65, unidades=("UG",)):
    asuntos = ["Informe de mediación del conflicto entre moradores", "Solicitud de vacaciones"]
    hoy = dt.datetime(2026, 12, 20, 8, 13)
    return [[f"M-IMI-{unidades[i % len(unidades)]}-{500 - i:04d}-2026-SG", "", "PUBLICO", f"{asuntos[i % 2]} {i}",
             (hoy - dt.timedelta(days=i * 5)).strftime("%Y-%m-%d %H:%M"), "(PARA) PERSONA FICTICIA UNO\n(CC) OTRA PERSONA",
             ""] for i in range(n)]


def _smartgob(tab):
    from app.smartgob import SmartGob
    return SmartGob(tab, dormir=lambda s: None)


def test_smartgob_leer_bajar_y_compensado(tmp_path):
    import openpyxl
    from app import nucleo
    pr = nucleo.Proyecto("Persona Ficticia", GOB, desde="2026-07-01")
    pr.agregar([{"id": "9", "numero": "IMI-UG-2026-00009-M", "fecha": "2026-08-01", "asunto": "Vacaciones"}])
    tab = TabSmartGob(_filas_sg())
    r = pr.leer_smartgob(_smartgob(tab))
    assert r["nuevos"] == r["total"] == sum(f[4] >= "2026-07-01" for f in tab.filas) and tab.pedidos == [0, 1]
    d = next(x for x in pr.docs if x.get("sistema") == "SmartGob")
    assert (d["para"], d["tipo_doc"], d["hora"]) == ("PERSONA FICTICIA UNO", "Memorando", "08:13")
    assert pr.leer_smartgob(_smartgob(tab))["nuevos"] == 0
    pr.clasificar()
    esperados = len(pr.por_bajar("SmartGob"))
    abiertos = []
    con = {"Quipux": lambda: abiertos.append("Quipux"), "SmartGob": lambda: None}
    from unittest import mock
    with mock.patch.object(nucleo, "smartgob_de", lambda t, c, cual: _smartgob(tab)):
        b = nucleo.trabajo_descargar_todo(None, pr, con)
    assert b["bajados"] == esperados > 5 and not b["errores"] and not abiertos      # no pide entrar a Quipux
    pr.armar()
    j = nucleo.trabajo_juntar(None, ["Persona Ficticia"], [], "Jefa Ficticia")
    filas = list(openpyxl.load_workbook(j["registro"]["ruta"])["COMPENSADO"].iter_rows(min_row=4, values_only=True))
    assert any("REVISAR EN SMARTGOB" in f and any(str(c).endswith("-2026-SG") for c in f) for f in filas)


def _zip(numero, archivos):
    import io
    import zipfile
    s = io.BytesIO()
    with zipfile.ZipFile(s, "w") as z:
        for nombre, datos in archivos:
            z.writestr(f"{numero}/{nombre}", datos)
    return s.getvalue()


class TabTramites:
    """«Mis trámites» ficticio: el ZIP sale a la tercera consulta; `viejo` = sigue dando el del trámite anterior."""
    CAB = ["false", "Fecha de atención", "N° Trámite", "Servicio", "Identificación", "Nombres", "Estado", "Acciones"]

    def __init__(self, n=12):
        self.filas = [["", f"2026-09-{i + 1:02d} 14:36", f"PCA-{700 + i:05d}-2026", "Mediación De Conflictos Entre Moradores" if i % 2 else
                       "Pago De Compromisos Adquiridos", "0000000000", "PERSONA FICTICIA", "FINALIZADO", ""] for i in range(n)]
        self.viejo, self.pedido, self.vueltas, self.ordenes, self.zips = False, None, 0, [], {}

    def evaluar(self, js, espera=0, promesa=False):
        import base64
        if "fetch(" in js:
            n = self.pedido
            if n not in self.zips:
                self.zips[n] = _zip(n, [("cedula.jpg", b"foto"), ("factura.pdf", _pdf(f"Factura ficticia del {n}, valor a pagar.")),
                                        ("solicitud.pdf", _pdf(f"Tramite {n}. Informe de mediacion del conflicto social "
                                                               "entre moradores del barrio ficticio.")),
                                        ("copia de solicitud.pdf", b"")])
            return {"ok": True, "data": base64.b64encode(self.zips[n]).decode()}
        cfg, que, a, b = json.loads("[" + js[js.rindex("})(") + 3:].rstrip().rstrip(";")[:-1] + "]")
        assert cfg["tabla"] == "dtTramitesHistoricos"
        self.ordenes.append(que)
        if que == "pagina":
            return {"cab": self.CAB, "filas": self.filas[a * b:(a + 1) * b], "pagina": a, "paginas": -(-len(self.filas) // b)}
        if que == "zip":
            self.vueltas = 0
            if not self.viejo:
                self.pedido = a
            return {"como": "seleccionado"}
        if que == "zipestado":
            self.vueltas += 1
            listo = self.vueltas > 2
            return {"hay": listo, "cambio": True, "texto": "Generando", "url": "https://smartgob.ibarra.gob.ec/ventanilla/x",
                    "urls": ["/ventanilla/archivoWS"] if a and listo else []}
        return {"lista": True, "ok": True}


def test_smartgob_mis_tramites(tmp_path):
    import openpyxl
    from app import nucleo
    from app.smartgob import MisTramites
    from piezas.quipux import QuipuxError
    pr = nucleo.Proyecto("Persona Ficticia", GOB, desde="2026-09-03")
    tab = TabTramites()
    mt = MisTramites(tab, dormir=lambda s: None)
    assert pr.leer_smartgob(mt)["nuevos"] == 10 and pr.leer_smartgob(mt)["nuevos"] == 0
    assert "leido_sg" not in pr.datos                     # no se mezcla con lo leído de Comunicaciones
    pr.clasificar()
    r = pr.descargar(mt)                                  # se bajan todos, para leer sus documentos
    assert r["bajados"] == 10 and not r["errores"], r
    d = pr.docs[0]
    assert d["bajado"][0] == d["numero"] + ".pdf" and set(d["bajado"][1:]) == {"cedula.jpg", "factura.pdf"}
    assert "sociales" in next(x for x in pr.docs if "Mediación" in x["asunto"])["clase"]
    d = next(x for x in pr.docs if "Mediación" in x["asunto"])
    assert all(x["clase"] == "No corresponde" for x in pr.docs if "Pago" in x["asunto"])     # eso es de Presupuesto
    pr.armar()
    j = nucleo.trabajo_juntar(None, ["Persona Ficticia"], [], "Jefa Ficticia")
    filas = list(openpyxl.load_workbook(j["registro"]["ruta"])["COMPENSADO"].iter_rows(min_row=4, values_only=True))
    assert sum(d["numero"] in f for f in filas) == 1 and any("DIGITAL: " in str(c) for c in filas[0])
    tab.viejo = True
    with pytest.raises(QuipuxError, match="no entregó el ZIP"):
        mt.descargar({"id": "x", "numero": "PCA-00999-2026"})


def test_zip_de_varios_tramites_solo_deja_el_suyo():
    from app.revisar import NUMERO_QUIPUX
    from app.smartgob import archivos_del_zip, es_de
    import io
    import zipfile
    s = io.BytesIO()
    with zipfile.ZipFile(s, "w") as z:
        z.writestr("PCA-00001-2026/a.pdf", b"%PDF 1")
        z.writestr("PCA-00001-2026/anexos/a.pdf", b"%PDF 2")
        z.writestr("PCA-00002-2026/b.pdf", b"%PDF 3")
    assert [n for n, _ in archivos_del_zip(s.getvalue(), "PCA-00001-2026")] == ["a.pdf", "a (2).pdf"]
    assert es_de(s.getvalue(), "PCA-00002-2026") and not es_de(s.getvalue(), "PCA-00003-2026")
    assert NUMERO_QUIPUX.findall("PCA-00767-2026.pdf y IMI-OC-2021-00098-O") == ["PCA-00767-2026", "IMI-OC-2021-00098-O"]


def test_smartgob_no_mezcla_ni_inventa():
    from piezas.quipux import QuipuxError
    with pytest.raises(QuipuxError, match="todo el municipio"):
        _smartgob(TabSmartGob(_filas_sg(unidades=("UG", "TES", "DDO", "UAVC")))).enviados("2026-01-01")
    cerrada = TabSmartGob(_filas_sg())
    cerrada.sesion = False
    with pytest.raises(QuipuxError, match="Se cerró la sesión"):
        _smartgob(cerrada).enviados("2026-01-01")
    tab = TabSmartGob(_filas_sg(), viejo=True)                # SmartGob vuelve a dar el documento anterior
    sg = _smartgob(tab)
    uno, dos = [{"numero": tab.filas[i][0], "fecha": tab.filas[i][4][:10], "hora": "08:13"} for i in (0, 1)]
    assert sg.descargar(uno)[1] == uno["numero"] + ".pdf" and "aviso" not in uno
    with pytest.raises(QuipuxError, match="no entregó"):
        sg.descargar(dos)
    otro = _smartgob(tab)                                     # sin haber visto el anterior: lo guarda, pero avisa
    otro.descargar(dos)
    assert "no dice este número" in dos["aviso"]


def test_numero_de_smartgob_en_carpetas():
    from app.revisar import NUMERO_QUIPUX
    from app.smartgob import para, unidad_de
    assert NUMERO_QUIPUX.findall("01 M-IMI-D-C-P-0455-2026-SG e IMI-GOB-2026-01234-M") == [
        "M-IMI-D-C-P-0455-2026-SG", "IMI-GOB-2026-01234-M"]
    assert unidad_de("M-IMI-D-C-P-0455-2026-SG") == "D-C-P"
    assert para("(PARA) UNO DOS (PARA) TRES (CC) X") == "UNO DOS; TRES"


def test_ventana_apartado_de_smartgob(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from app import ventana
    v = ventana.Ventana()
    v._ocupar(True)
    assert not v.b_leer_sg.isEnabled()
    v._ocupar(False)
    assert v.b_abrir_sg.isEnabled() and v.con_sg is None
    v.close()
    app.processEvents()
