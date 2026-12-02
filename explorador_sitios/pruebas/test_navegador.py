"""Modo navegador con un sitio FICTICIO que arma sus menús con JavaScript (QtWebEngine, sin internet)."""
import os
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402

if os.name != "nt":
    os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--no-sandbox --disable-gpu --disable-software-rasterizer")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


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


def test_menus_con_javascript(sitio):
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo
    aj = nucleo.Ajustes(inicio=url + "js/", espera=0.2, max_paginas=30)
    r = navegador.explorar_navegador(aj, None, continuar=False)
    assert "error" not in r, r
    filas = nucleo.Indice(r["carpeta"]).filas()
    textos = {f["titulo"]: f for f in filas if f["estado"] == "bien"}
    buscar = lambda q: nucleo.buscar(r["carpeta"], q)  # noqa: E731
    # el contenido que solo aparece al hacer clic en el menú quedó guardado y se puede buscar
    assert buscar("telefono ficticio"), textos.keys()           # Mesa de ayuda
    assert buscar("Reporte mensual")                             # Administrativo > Reportes (menú desplegado)
    assert buscar("Solicitud de vacaciones")                     # Talento Humano > Vacaciones
    # enlaces que salieron del contenido: se siguieron
    assert buscar("contenido ficticio")                          # /js/directo.html o profundo.html
    assert any(f["clase"] == "documento" and f["estado"] == "bien" for f in filas)   # formulario.docx bajado
    # NUNCA se tocó «Eliminar todo»
    assert not S.peligro_tocado
    assert not buscar("se eliminaron datos")


def test_entrada_dos_paneles_en_navegador(sitio):
    """Entra con el panel SMART-GOB llenando la página como una persona (sin adivinar el formulario)."""
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo, sitio_prueba
    aj = nucleo.Ajustes(inicio=url + "sg/bandeja", espera=0.2, max_paginas=5, login_url=url + "sg/iniciarSesion",
                        usuario=sitio_prueba.SG_USUARIO, clave=sitio_prueba.SG_CLAVE, panel="SMART-GOB")
    r = navegador.explorar_navegador(aj, None, continuar=False)
    assert "error" not in r, r
    assert nucleo.buscar(r["carpeta"], "Bandeja de tramites ficticia")


def test_clave_mala_pide_entrar_a_mano_y_sigue(sitio):
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo, sitio_prueba
    avisos = []

    def a_mano(page, texto):
        avisos.append(texto)
        # la "persona" escribe bien su clave en la ventana
        page.runJavaScript(
            "(function(){var q=function(n){return document.getElementsByName(n)[0];};"
            f"q('formMain:j_id_i:usuario').value='{sitio_prueba.SG_USUARIO}';"
            f"q('formMain:j_id_i:clave').value='{sitio_prueba.SG_CLAVE}';"
            "q('formMain:j_id_i:btnSG').click();})()")
        ex.dormir(2)
        ex.quietud(8)
        return True
    aj = nucleo.Ajustes(inicio=url + "sg/bandeja", espera=0.2, max_paginas=5, login_url=url + "sg/iniciarSesion",
                        usuario="x", clave="mala", panel="SMART-GOB")
    ex = navegador.ExploradorNavegador(aj, None, a_mano)
    r = ex.correr(False)
    assert avisos and "no aceptó" in avisos[0]
    assert "error" not in r, r
    assert nucleo.buscar(r["carpeta"], "Bandeja de tramites ficticia")


def test_sesion_que_se_cierra_en_navegador(sitio):
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo
    aj = nucleo.Ajustes(inicio=url + "sistema/bandeja", espera=0.2, max_paginas=20,
                        login_url=url + "sistema/iniciarSesion", usuario="prueba", clave="clave-ficticia-123")
    r = navegador.explorar_navegador(aj, None, continuar=False)
    assert "error" not in r, r
    assert S.expiro
    assert nucleo.buscar(r["carpeta"], "Expediente numero dos")
    assert not any("eliminar" in v or "cerrarSesion" in v for v in S.visitas)


def test_ver_navegador_abre_y_cierra_ventana(sitio):
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo
    aj = nucleo.Ajustes(inicio=url + "js/", espera=0.1, max_paginas=3, ver_navegador=True)
    ex = navegador.ExploradorNavegador(aj, None)
    r = ex.correr(False)
    assert "error" not in r, r
    assert ex.vista is None                 # la ventana se cierra al terminar
    assert nucleo.buscar(r["carpeta"], "Bienvenido")


def test_inicio_es_la_pagina_de_entrada(sitio):
    """Si la dirección inicial es la página de entrada, se empieza por la pantalla a la que lleva al entrar."""
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, nucleo
    aj = nucleo.Ajustes(inicio=url + "sistema/iniciarSesion", espera=0.1, max_paginas=12,
                        login_url=url + "sistema/iniciarSesion", usuario="prueba", clave="clave-ficticia-123")
    r = navegador.explorar_navegador(aj, None, continuar=False)
    assert "error" not in r, r
    assert nucleo.buscar(r["carpeta"], "licencia ambiental")      # llegó a la bandeja y siguió sin volver a la entrada
    assert any("lleva al entrar" in m for m in r["mensajes"])


def _modulos(url, S, motor, monkeypatch=None):
    from app import nucleo
    preguntas = []

    def confirmar(etiqueta, pantalla, tipo):
        preguntas.append((etiqueta, pantalla, tipo))
        return "si"
    aj = nucleo.Ajustes(inicio=url + "madmin/bienvenida", espera=0.05, max_paginas=15, profundidad=3,
                        login_url=url + "madmin/iniciarSesion", usuario="prueba", clave="clave-ficticia-123")
    r = motor(aj, None, False, None, confirmar)
    assert "error" not in r, r
    # pide la clave pocas veces: una al principio, una en compras (ahí mismo) y nunca insiste con el módulo cerrado
    assert S.logins.get("mcompras") == 1, S.logins
    assert S.logins.get("mcerrado", 0) <= 3, S.logins
    assert S.logins.get("madmin", 0) <= 3, S.logins
    assert any("/mcerrado/" in m for m in r["mensajes"]), r["mensajes"]
    assert nucleo.buscar(r["carpeta"], "catalogo electronico")
    assert nucleo.buscar(r["carpeta"], "Proveedor ficticio")
    # tabla: solo la página 2 además de la primera; nunca la última ni las demás
    assert set(S.paginas_tabla) <= {"1", "2"}, S.paginas_tabla
    # Editar: se preguntó UNA vez y, con el «sí», se abrió; Guardar/Eliminar nunca
    assert [p[0] for p in preguntas] == ["Editar"], preguntas
    assert S.editar_abierto
    assert not S.peligro_tocado
    # campos y botones anotados
    idx = nucleo.Indice(r["carpeta"])
    campos = idx.todos_campos()
    idx.cerrar()
    nombres = {c["n"] for x in campos for c in x.get("campos", [])}
    assert "Identificación:" in nombres and "Tipo:" in nombres, nombres
    assert any("Proveedor" in c.get("ops", []) for x in campos for c in x.get("campos", []))
    assert any(b["clase"] == "peligro" for x in campos for b in x.get("botones", []))
    assert any(t.get("total") == "Mostrando 1-3 de 4908" for x in campos for t in x.get("tablas", []))
    md = (r["carpeta"] / "PARA_CLAUDE_mapa.md").read_text(encoding="utf-8")
    assert "Campo «Identificación:»" in md
    return r


def test_modulos_campos_y_permiso(sitio):
    """Sitio con módulos (como SmartGob): menos claves, campos anotados, tablas cortas, permiso para Editar."""
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador
    _modulos(url, S, navegador.explorar_navegador)


CHROME = "/opt/pw-browsers/chromium-1243/chrome-linux64/chrome"


@pytest.mark.skipif(not os.path.exists(CHROME), reason="sin Chromium de pruebas")
def test_con_navegador_externo_cdp(sitio, monkeypatch):
    """Mismo recorrido, pero manejando un Chrome/Brave de verdad por CDP (aquí Chromium sin ventana)."""
    url, S = sitio
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_EXE", CHROME)
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_ARGS", "--headless=new --no-sandbox --disable-gpu")
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador_cdp, nucleo
    aj = nucleo.Ajustes(inicio=url + "js/", espera=0.2, max_paginas=30, navegador=True, navegador_externo="brave")
    r = navegador_cdp.explorar_cdp(aj, None, continuar=False)
    assert "error" not in r, r
    filas = nucleo.Indice(r["carpeta"]).filas()
    buscar = lambda q: nucleo.buscar(r["carpeta"], q)  # noqa: E731
    assert buscar("telefono ficticio") and buscar("Reporte mensual") and buscar("Solicitud de vacaciones")
    assert buscar("contenido ficticio")
    assert any(f["clase"] == "documento" and f["estado"] == "bien" for f in filas)
    assert not S.peligro_tocado and not buscar("se eliminaron datos")


@pytest.mark.skipif(not os.path.exists(CHROME), reason="sin Chromium de pruebas")
def test_cdp_entra_y_sigue_si_cierra_sesion(sitio, monkeypatch):
    url, S = sitio
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_EXE", CHROME)
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_ARGS", "--headless=new --no-sandbox --disable-gpu")
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador_cdp, nucleo, sitio_prueba
    aj = nucleo.Ajustes(inicio=url + "sg/iniciarSesion", espera=0.2, max_paginas=8, navegador=True,
                        navegador_externo="brave", login_url=url + "sg/iniciarSesion",
                        usuario=sitio_prueba.SG_USUARIO, clave=sitio_prueba.SG_CLAVE, panel="SMART-GOB")
    r = navegador_cdp.explorar_cdp(aj, None, continuar=False)
    assert "error" not in r, r
    assert nucleo.buscar(r["carpeta"], "Bandeja de tramites ficticia")


@pytest.mark.skipif(not os.path.exists(CHROME), reason="sin Chromium de pruebas")
def test_cdp_modulos_campos_y_permiso(sitio, monkeypatch):
    url, S = sitio
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_EXE", CHROME)
    monkeypatch.setenv("EXPLORADOR_NAVEGADOR_ARGS", "--headless=new --no-sandbox --disable-gpu")
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador_cdp

    def motor(aj, t, continuar, manual, confirmar):
        aj.navegador_externo = "chrome"
        return navegador_cdp.explorar_cdp(aj, t, continuar, manual, confirmar)
    _modulos(url, S, motor)
