"""Pruebas con un sitio FICTICIO en 127.0.0.1 (sin internet, sin datos reales)."""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402


@pytest.fixture()
def sitio(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    rutas.NOMBRE = "Explorador de sitios"
    from app import sitio_prueba
    srv, url = sitio_prueba.arrancar()
    yield url, sitio_prueba.Sitio
    srv.shutdown()
    srv.server_close()


def _aj(url, **kw):
    from app.nucleo import Ajustes
    return Ajustes(inicio=url, espera=0, **kw)


def test_normalizar_y_peligrosos():
    from app import web
    assert web.normalizar("/a b.pdf#x", "http://S.example/c/") == "http://s.example/a%20b.pdf"
    assert web.normalizar("mailto:x@y") == "" and web.normalizar("javascript:void(0)") == ""
    assert web.es_peligroso("http://s/sistema/cerrarSesion") and web.es_peligroso("http://s/x", "Eliminar")
    assert not web.es_peligroso("http://s/tramites/patente.html", "Patente")
    assert web.mismo_sitio("https://www.ibarra.gob.ec/x", "https://ibarra.gob.ec/")
    assert not web.mismo_sitio("https://smartgob.ibarra.gob.ec/", "https://ibarra.gob.ec/")
    assert web.mismo_sitio("https://smartgob.ibarra.gob.ec/", "https://ibarra.gob.ec/", subdominios=True)


def test_explorar_publico(sitio):
    url, S = sitio
    from app import nucleo
    r = nucleo.explorar(None, _aj(url), continuar=False)
    assert "error" not in r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/tramites/patente.html"]["estado"] == "bien"
    assert filas["/docs/requisitos%20patente.pdf"]["estado"] == "bien"
    assert filas["/docs/formulario.docx"]["archivo"] == "documentos/formulario.docx"
    assert filas["/tramites/prohibido.html"]["estado"] == "error" and "403" in filas["/tramites/prohibido.html"]["nota"]
    assert filas["/privado/secreto.html"]["estado"] == "omitido"           # robots.txt
    assert not any("/privado/" in v for v in S.visitas)
    assert not any("otro-sitio" in u for u in filas) and not any(u.endswith(".jpg") for u in filas)
    assert (r["carpeta"] / "MAPA_DEL_SITIO.xlsx").exists()
    md = (r["carpeta"] / "PARA_CLAUDE_mapa.md").read_text(encoding="utf-8")
    assert "Patente municipal" in md and "formulario.docx" in md
    # buscar sin tildes ni mayúsculas, en páginas y dentro del PDF y el Word
    res = nucleo.buscar(r["carpeta"], "tramites")
    assert any(x["titulo"] == "Trámites ciudadanos" for x in res)
    assert any(x["clase"] == "documento" for x in nucleo.buscar(r["carpeta"], "cedula RUC"))
    assert any("formulario" in x["archivo"] for x in nucleo.buscar(r["carpeta"], "funcionamiento"))
    assert nucleo.buscar(r["carpeta"], "palabrainexistente") == []


def test_limite_y_continuar(sitio):
    url, S = sitio
    from app import nucleo
    r = nucleo.explorar(None, _aj(url, max_paginas=2), continuar=False)
    assert r["hechas"] == 2 and r["pendiente"] > 0
    r2 = nucleo.explorar(None, _aj(url), continuar=True)
    assert r2["pendiente"] == 0 and r2["bien"] > r["bien"]


def test_con_sesion_no_toca_peligrosos(sitio):
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba",
             clave="clave-ficticia-123")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "error" not in r, r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/sistema/tramite?id=7"]["estado"] == "bien"
    assert filas["/sistema/solo-jefes"]["estado"] == "error"
    assert "no tiene acceso" in filas["/sistema/solo-jefes"]["nota"]
    assert not any("eliminar" in v or "cerrarSesion" in v for v in S.visitas)
    assert any(x["url"].endswith("id=7") for x in nucleo.buscar(r["carpeta"], "licencia ambiental"))
    assert "clave" not in (r["carpeta"] / "ajustes.json").read_text(encoding="utf-8")


def test_clave_mala(sitio):
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba", clave="mala")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "No se pudo iniciar sesión" in r["error"]


def test_credenciales_no_guardan_clave_sin_cifrar(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "t"))
    from piezas import rutas
    rutas.NOMBRE = "Explorador de sitios"
    from app import credenciales
    credenciales.guardar("sitio.example", "ana", "secreta-123")
    texto = (rutas.carpeta_datos() / "credenciales.json").read_text(encoding="utf-8")
    assert "secreta-123" not in texto
    usuario, clave = credenciales.leer("sitio.example")
    assert usuario == "ana" and clave == ("secreta-123" if credenciales.disponible() else "")


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_ventana_abre_y_busca(sitio, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import nucleo, ventana
    nucleo.explorar(None, _aj(url), continuar=False)
    w = ventana.Ventana()
    w.direccion.setText(url)
    w.cargar_sitios()
    assert w.sitios.count() == 1
    w.buscar_txt.setText("patente")
    w.buscar()
    import time
    t0 = time.monotonic()
    assert w.pedir_confirmacion("Editar", "Proveedores", "editar", segundos=1) == "no"   # nadie contesta: «No»
    assert time.monotonic() - t0 < 5
    assert w.tabla.rowCount() >= 2
    w.guardar_estado()
    w.close()


def test_login_smartgob_dos_paneles_ajax(sitio):
    """Página de entrada con dos pestañas (AD y SMART-GOB) y botones AJAX tipo PrimeFaces."""
    url, S = sitio
    from app import nucleo, sitio_prueba, web
    cli = web.Cliente(0)
    # panel por nombre (sin tildes ni mayúsculas) y por número
    ok, msg = cli.iniciar_sesion(url + "sg/iniciarSesion", sitio_prueba.SG_USUARIO, sitio_prueba.SG_CLAVE, "smart-gob")
    assert ok, msg
    cli2 = web.Cliente(0)
    ok, msg = cli2.iniciar_sesion(url + "sg/iniciarSesion", sitio_prueba.SG_USUARIO, sitio_prueba.SG_CLAVE, "2")
    assert ok, msg
    # sin elegir panel se usa el primero (Active Directory): falla y explica qué hacer
    cli3 = web.Cliente(0)
    ok, msg = cli3.iniciar_sesion(url + "sg/iniciarSesion", sitio_prueba.SG_USUARIO, sitio_prueba.SG_CLAVE)
    assert not ok and "Credenciales invalidas" in msg and "Panel de entrada" in msg
    # panel que no existe
    ok, msg = web.Cliente(0).iniciar_sesion(url + "sg/iniciarSesion", "a", "b", "otro")
    assert not ok and "No encontré el panel" in msg
    # explorar completo con el panel elegido
    aj = _aj(url + "sg/bandeja", login_url=url + "sg/iniciarSesion", usuario=sitio_prueba.SG_USUARIO,
             clave=sitio_prueba.SG_CLAVE, panel="SMART-GOB")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "error" not in r, r
    assert any("Bandeja de tramites" in x["fragmento"] or "SmartGob" in x["titulo"]
               for x in nucleo.buscar(r["carpeta"], "tramites ficticia"))


def test_login_fallido_deja_diagnostico(sitio):
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sg/bandeja", login_url=url + "sg/iniciarSesion", usuario="x", clave="y")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "No se pudo iniciar sesión" in r["error"]
    d = (r["carpeta"] / "login_diagnostico.txt").read_text(encoding="utf-8")
    assert "formMain:j_id_i:btnSG" in d and "Respuesta del sitio" in d
    assert "clave-ficticia" not in d


def test_sesion_que_se_cierra_sigue_solo(sitio):
    """El sitio saca la sesión en medio del recorrido: el programa vuelve a entrar, reintenta y sigue."""
    url, S = sitio
    from app import nucleo, sitio_prueba
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba",
             clave="clave-ficticia-123")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "error" not in r, r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/sistema/tramite2"]["estado"] == "bien"        # se reintentó tras volver a entrar
    assert filas["/sistema/tramite?id=7"]["estado"] == "bien"    # y el resto siguió normal
    assert S.expiro and any("volvió a entrar" in m for m in r["mensajes"])
    assert sum(1 for v in S.visitas if v == "POST /sistema/login") == 2
    assert sitio_prueba.USUARIO


def test_sesion_que_no_vuelve_no_detiene_todo(sitio, monkeypatch):
    """Si no se puede volver a entrar, esas páginas quedan anotadas y el recorrido termina igual."""
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba",
             clave="clave-ficticia-123")
    ex = nucleo.Explorador(aj, None)
    monkeypatch.setattr(ex, "_volver_a_entrar", lambda: False)
    r = ex.correr(False)
    assert "error" not in r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/sistema/tramite2"]["estado"] == "error"
    assert filas["/sistema/tramite?id=7"]["estado"] in ("bien", "error")
    assert r["pendiente"] == 0


def test_revisar_lo_guardado(tmp_path, monkeypatch):
    """El auditor encuentra lo malo sin volver a recorrer el sitio y deja SOLO eso para repetir."""
    import json
    from app import auditoria, nucleo
    c = tmp_path / "sitio"
    (c / "paginas").mkdir(parents=True)
    (c / "ajustes.json").write_text(json.dumps({"inicio": "https://s.example/adm/inicio", "navegador": True}))
    menu = ('<ul class="layout-menu"><li><a href="/adm/inicio">Inicio</a></li><li><a href="/adm/reportes">Reportes</a>'
            '</li><li><a href="/adm/cerrarSesion">Cerrar sesión</a></li></ul>')
    bueno = "Bandeja de tareas con trámites ficticios de prueba " * 5
    paginas = {
        "https://s.example/adm/inicio": (menu + f"<p>{bueno}</p>", bueno),
        "https://s.example/adm/copia": (f"<p>{bueno}</p>", bueno),
        "https://s.example/adm/inicio#menu=Datos": ('<form><input type="password"></form>Iniciar sesión',
                                                     "Iniciar sesión Usuario Contraseña"),
        "https://s.example/adm/vacia": ("<p>hola</p>", "hola"),
    }
    idx = nucleo.Indice(c)
    for i, (u, (html, texto)) in enumerate(paginas.items()):
        (c / "paginas" / f"p{i}.html").write_text(html, encoding="utf-8")
        idx.agregar(u, 0)
        idx.guardar_texto(u, f"Pantalla {i}", texto)
        idx.marcar(u, "bien", titulo=f"Pantalla {i}", archivo=f"paginas/p{i}.html", clase="pagina")
    idx.guardar_campos("https://s.example/adm/inicio", "Pantalla 0", {"campos": [{"n": "Buscar", "tipo": "text"}]})
    idx.agregar("https://s.example/adm/falla", 1)
    idx.marcar("https://s.example/adm/falla", "error", nota="El sitio pidió iniciar sesión otra vez")
    idx.confirmar()
    idx.cerrar()

    r = auditoria.revisar(c)
    motivos = {}
    for h in r["hallazgos"]:
        motivos[h["url"]] = motivos.get(h["url"], "") + " | " + h["motivo"]
    assert "ENTRADA" in motivos["https://s.example/adm/inicio#menu=Datos"]
    assert "Casi vacía" in motivos["https://s.example/adm/vacia"]
    assert "Mismo contenido" in motivos["https://s.example/adm/copia"]
    assert [x["url"] for x in r["faltan_menu"]] == ["https://s.example/adm/reportes"]   # (nunca Cerrar sesión)
    assert r["resumen"]["semaforo"] in ("amarillo", "rojo")
    xlsx = auditoria.guardar_informe(c, r)
    assert xlsx.exists() and (c / "REVISION_LO_GUARDADO.md").exists()

    n = auditoria.preparar_repeticion(c, r)
    idx = nucleo.Indice(c)
    estados = {f["url"]: f["estado"] for f in idx.filas()}
    idx.cerrar()
    assert estados["https://s.example/adm/inicio"] == "pendiente"        # su pantalla de menú mala se repite
    assert "https://s.example/adm/inicio#menu=Datos" not in estados
    assert estados["https://s.example/adm/vacia"] == "pendiente"
    assert estados["https://s.example/adm/falla"] == "pendiente"
    assert estados["https://s.example/adm/reportes"] == "pendiente"
    assert estados["https://s.example/adm/copia"] == "bien"              # lo bueno/repetido no se toca
    assert n >= 4


def test_arbol_de_pantallas(tmp_path):
    """Árbol con datos FICTICIOS: trámite, reporte, consulta, sin acceso; los botones de la barra no cuentan."""
    from app import arbol, nucleo
    c = tmp_path / "sitio"
    c.mkdir()
    idx = nucleo.Indice(c)
    base = "https://s.example/adm/inicio"
    pant = {
        base: ("Inicio", "", {"botones": [{"n": "Salir", "clase": "peligro"}]}),
        base + "#menu=Presupuesto": ("Presupuesto", base, {"botones": [{"n": "Salir", "clase": "peligro"}]}),
        base + "#menu=Presupuesto / Solicitudes": ("Solicitudes", base + "#menu=Presupuesto", {
            "botones": [{"n": "Iniciar Solicitud", "clase": "confirmar"}, {"n": "Salir", "clase": "peligro"}],
            "campos": [{"n": "Número *", "tipo": "text", "obligatorio": True}]}),
        "https://s.example/pre/reportes": ("Reportes", base + "#menu=Presupuesto", {
            "botones": [{"n": "Generar Reporte(EXCEL)", "clase": "descargar"}, {"n": "Salir", "clase": "peligro"}]}),
        "https://s.example/pre/proveedores": ("Proveedores", base, {
            "botones": [{"n": "Salir", "clase": "peligro"}],
            "tablas": [{"columnas": ["RUC ficticio", "Nombre"], "filas": 3}]}),
    }
    for u, (t, padre, d) in pant.items():
        idx.agregar(u, 0, padre)
        idx.marcar(u, "bien", titulo=t, clase="pagina")
        idx.guardar_texto(u, t, t)
        idx.guardar_campos(u, t, d)
    idx.agregar("https://s.example/tes/pagos", 1, base, "Pagos")
    idx.marcar("https://s.example/tes/pagos", "error", nota="No dejó entrar")
    idx.confirmar()
    a = arbol.armar(idx.filas(), idx.todos_campos())
    tipos = {x["nombre"]: x["tipo"] for x in a}
    assert tipos == {"Inicio": "Solo menú", "Presupuesto": "Solo menú", "Solicitudes": "Trámite",
                     "Reportes": "Reporte", "Proveedores": "Consulta", "Pagos": "No deja entrar"}
    nivel = {x["nombre"]: x["nivel"] for x in a}
    assert nivel["Inicio"] == 0 and nivel["Presupuesto"] == 1 and nivel["Solicitudes"] == 2
    sol = next(x for x in a if x["nombre"] == "Solicitudes")
    assert sol["tramites"] == ["Iniciar Solicitud"] and sol["ruta"] == "Inicio > Presupuesto > Solicitudes"
    r = nucleo.exportar(c, idx)
    idx.cerrar()
    txt = r["arbol"].read_text(encoding="utf-8")
    assert "    - Solicitudes [TRÁMITE] — se puede: Iniciar Solicitud" in txt and "Salir" not in txt
    assert "## Árbol de pantallas" in r["resumen"].read_text(encoding="utf-8")
    pagina = r["arbol_html"].read_text(encoding="utf-8")
    assert pagina.startswith("<!DOCTYPE html>") and '"nombre": "Solicitudes"' in pagina and "%DATOS%" not in pagina
    ramas = arbol.anidar(a)
    assert [h["nombre"] for h in ramas[0]["hijos"]] == ["Presupuesto", "Proveedores", "Pagos"]
    from openpyxl import load_workbook
    wb = load_workbook(r["excel"])
    assert wb.sheetnames[0] == "Árbol"


def test_arbol_sigue_el_menu_del_sitio(tmp_path):
    """Datos FICTICIOS con la forma de SmartGob: icono > grupo > opción > pantalla (no todo colgado del inicio)."""
    from app import arbol, nucleo
    c = tmp_path / "sitio"
    c.mkdir()
    idx = nucleo.Indice(c)
    base = "https://s.example/adm/inicio"
    pant = [   # (dirección, título, padre, camino del menú)
        (base, "Inicio", "", []),
        (base + "#menu=icono 1", "Pág Publicas", base, ["Pág Publicas"]),
        (base + "#menu=icono 1 / Planificación > Reportes > Egresos", "Egresos (Reporte)", base,
         ["Pág Publicas", "Planificación", "Reportes", "Egresos"]),
        ("https://s.example/pla/certificaciones", "Certificaciones", base,
         ["Pág Publicas", "Planificación", "Certificaciones"]),
        ("https://s.example/mes/tickets", "Tickets", base, ["Pág Publicas", "Mesa de ayuda", "Tickets"]),
        ("https://s.example/pla/certificaciones/detalle", "Detalle", "https://s.example/pla/certificaciones", []),
    ]
    for u, t, padre, ruta in pant:
        idx.agregar(u, 0, padre)
        idx.marcar(u, "bien", titulo=t, clase="pagina")
        idx.poner_menu(u, ruta)
    idx.agregar(base + "#menu=icono 2", 0, base)            # recorrido viejo: sin camino guardado
    idx.marcar(base + "#menu=icono 2", "bien", titulo="icono 2", clase="pagina")
    idx.confirmar()
    a = arbol.armar(idx.filas(), [])
    filas = [("  " * x["nivel"]) + x["nombre"] for x in a]
    assert filas == ["Inicio", "  Pág Publicas", "    Planificación", "      Reportes", "        Egresos (Reporte)",
                     "      Certificaciones", "        Detalle", "    Mesa de ayuda", "      Tickets", "  icono 2"]
    grupo = next(x for x in a if x["nombre"] == "Planificación")
    assert grupo["tipo"] == "Solo menú" and grupo["url"] == ""
    assert next(x for x in a if x["nombre"] == "Tickets")["ruta"] == "Inicio > Pág Publicas > Mesa de ayuda > Tickets"
    assert [h["nombre"] for h in arbol.anidar(a)[0]["hijos"][0]["hijos"]] == ["Planificación", "Mesa de ayuda"]
    idx.cerrar()
    # un índice de antes de la 3.6 (sin la columna del menú) se sigue abriendo
    import sqlite3
    v = tmp_path / "viejo"
    v.mkdir()
    db = sqlite3.connect(str(v / "indice.sqlite"))
    db.execute("CREATE TABLE paginas (id INTEGER PRIMARY KEY AUTOINCREMENT, url TEXT UNIQUE, estado TEXT, clase TEXT, "
               "titulo TEXT, archivo TEXT, profundidad INTEGER, padre TEXT, texto_enlace TEXT, nota TEXT, fecha TEXT, "
               "bytes INTEGER DEFAULT 0)")
    db.execute("INSERT INTO paginas (url, estado, clase, titulo) VALUES ('https://s.example/x', 'bien', 'pagina', 'X')")
    db.commit()
    db.close()
    viejo = nucleo.Indice(v)
    assert viejo.filas()[0]["menu"] is None
    viejo.cerrar()
