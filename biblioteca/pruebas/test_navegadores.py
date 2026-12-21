"""Pruebas de los navegadores (cdp: Brave/Chrome/Edge, firefox: WebDriver BiDi) y de la Búsqueda Avanzada de
Quipux, con datos FICTICIOS. Las de cdp/firefox vienen de test_piezas.py de la rama de MatrizPP (mismas piezas)."""
import json
import re

import pytest

from piezas import cierre, rutas


@pytest.fixture(autouse=True)
def trabajo(tmp_path, monkeypatch):
    rutas.NOMBRE = "Prueba Biblioteca"
    monkeypatch.setenv("PRUEBA_BIBLIOTECA_DATOS", str(tmp_path / "trabajo"))
    cierre._cerrando.clear()
    yield
    cierre.cerrar_todo(1)
    cierre._cerrando.clear()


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


# ----------------------------------------------------------------------------- Quipux (Búsqueda Avanzada)
def _avanzada(filas, pagina=1, paginas=1):
    """Resultados inventados con la forma de busqueda_paginador.php del Quipux real."""
    cols = ["No. Documento", " ", "Fecha Documento", "No. de Referencia", "Asunto", "Usuario Actual", "Área Actual",
            "De", "Para", "Tipo de Documento", "Estado", "Firma Digital"]
    h = "<table><tr>" + "".join(f"<th><a>{c} </a></th>" for c in cols) + "</tr>"
    for i, (num, fecha, asunto, copia) in enumerate(filas):
        idd = f"77{abs(hash(num)) % 10**8:08d}{i}"
        h += ("<tr><td><span>" + ("&nbsp;<b>→</b>&nbsp;" if copia else "") + num +
              f"</span></td><td><a href='javascript:mostrar_documento(\"{idd}\",\"{num}\")'><img></a></td>"
              f"<td>{fecha} 10:00:00 (GMT-5)</td><td>&nbsp;</td><td>{asunto}</td>"
              f"<td>{'Persona Dos' if copia else 'Persona Uno'}</td><td>{'AREA DOS' if copia else 'AREA UNO'}</td>"
              "<td>Persona Uno (IMI)</td><td>Persona Dos (IMI)</td><td>Memorando</td><td>Enviado</td><td>SI</td></tr>")
    pager = " ".join(str(n) if n == pagina else f"<a href=\"javascript:p('adodb_next_page={n}')\">{n}</a>"
                     for n in range(1, paginas + 1))
    return h + f"</table><table><tr><th>{pager}</th></tr></table>"


FORM = ('<form><input type="text" name="txt_texto" value=""><input type="hidden" name="txt_depe_codi" value="17">'
        '<input type="hidden" name="txt_usua_codi" value="4321"><select name="txt_estado"><option value="999">Todos'
        '</option><option value="0">Archivado</option></select><select name="txt_categoria"><option value="">'
        'Seleccione</option><option value="1">X</option></select></form>busqueda_paginador.php')


class QuipuxFalso:
    """Una pestaña con sesión en Quipux (evaluar = fetch dentro de la página)."""
    def __init__(self, sesion=True):
        self.pedidos, self.sesion = [], sesion

    def evaluar(self, expr, espera=20, promesa=False):
        url = json.loads(re.search(r"\)\((\".*\")\)\s*$", expr.strip()).group(1))
        self.pedidos.append(url)
        if not self.sesion:
            return {"ok": True, "status": 200, "data": "<html>login.php</html>"}
        if url.endswith("busqueda/busqueda.php"):
            return {"ok": True, "status": 200, "data": FORM}
        if "menu_ver=1" in url:
            return {"ok": True, "status": 200, "data": "<table><tr><th>Fecha</th><th>Acci&oacute;n</th><th>De</th>"
                    "<th>Para</th><th>Comentario</th></tr><tr><td>2099-03-02</td><td>Reasignado</td><td>Persona "
                    "Uno</td><td>Persona Tres</td><td>Para su firma</td></tr></table>"}
        if "busqueda_paginador.php" in url:
            assert "txt_categoria=&" in url and "txt_estado=999" in url and "txt_depe_codi=0" in url
            if "txt_texto=proyecto+ficticio" in url and "txt_fecha_desde=2099-01-01" in url:
                if "adodb_next_page=2" in url:
                    return {"ok": True, "status": 200, "data": _avanzada(
                        [("IMI-X-2099-0500-M", "2099-06-01", "Proyecto ficticio: firma de actas", False),
                         ("IMI-X-2099-0500-M", "2099-06-01", "Proyecto ficticio: firma de actas", True)], 2, 2)}
                return {"ok": True, "status": 200, "data": _avanzada(
                    [(f"IMI-X-2099-{i:04d}-M", "2099-05-02", f"Proyecto ficticio informe {i}", False)
                     for i in range(30)], 1, 2)}
            return {"ok": True, "status": 200, "data": _avanzada([])}
        return {"ok": True, "status": 200, "data": "<html></html>"}


def test_quipux_busqueda_avanzada_por_tema_todas_las_paginas():
    from piezas import quipux as Q
    tab = QuipuxFalso()
    s = Q.Sesion(tab, Q.URL, dormir=lambda x: None)
    assert s.entro()
    ruta, campos = Q.hallar_avanzada(s)
    assert campos["txt_depe_codi"] == "17" and campos["txt_categoria"] == "" and campos["txt_estado"] == "999"
    c = Q.Consulta(texto="proyecto ficticio", desde="2098-03-01", hasta="2099-12-31")
    assert Q.rangos_anuales(c.desde, c.hasta) == [("2099-01-01", "2099-12-31"), ("2098-03-01", "2098-12-31")]
    avisos, parciales = [], []
    docs, problemas = Q.buscar(s, ruta, campos, c, aviso=lambda i, n, t: avisos.append(t),
                               al_avanzar=lambda d, p: parciales.append(len(d)))
    assert not problemas and len(docs) == 31 and parciales == [31, 31]
    d = next(x for x in docs if x["numero"] == "IMI-X-2099-0500-M")
    assert d["lo_tienen"] == ["Persona Uno, AREA UNO", "Persona Dos, AREA DOS"] and d["fecha"] == "2099-06-01"
    assert docs[0]["fecha"] >= docs[-1]["fecha"]                       # lo más nuevo primero
    assert "verrad=" in Q.link(d) and "menu_ver_tmp=3" in Q.link(d)
    rec = Q.recorrido(s, d)
    assert rec == [{"fecha": "2099-03-02", "accion": "Reasignado", "de": "Persona Uno", "para": "Persona Tres",
                    "comentario": "Para su firma"}]
    # número y remitente opcionales
    q = Q.Consulta(numero="IMI-X", remitente="Persona").campos()
    assert q["txt_nume_documento"] == "IMI-X" and q["rad_nume_docu_exacto"] == "0" and q["txt_usua_remitente"]
    assert Q.Consulta().vacia() and not Q.Consulta(texto="abc").vacia()


def test_quipux_conexion_espera_que_entre():
    from piezas import quipux as Q
    tab = QuipuxFalso(sesion=False)

    class Nav:
        def pestanas(self):
            return [{"url": "https://docs3.ibarra.gob.ec:8056/login.php", "tab": tab},
                    {"url": "https://otro.sitio/", "tab": None}]
    con = Q.Conexion(navegador=Nav())
    vueltas = []

    def dormir(x):
        vueltas.append(x)
        tab.sesion = True                     # la persona entró con su usuario
    s = con.esperar_entrada(dormir=dormir)
    assert s is con.sesion and vueltas and con.campos["txt_depe_codi"] == "17"
    with pytest.raises(Q.QuipuxError, match="detuvo"):
        Q.Conexion(navegador=Nav()).esperar_entrada(parado=lambda: True)


def test_quipux_firefox_abierto_aunque_termine_el_lanzador():
    """En Windows el firefox.exe lanzado termina enseguida y la ventana sigue en otro proceso (David 21/12: «Se cerró
    la ventana del navegador» con Quipux abierto). Abierto = Firefox responde por su conexión."""
    from piezas import quipux as Q

    class Proc:
        def poll(self):
            return 0                                   # el lanzador ya terminó

    class FF:
        proc, vivo = Proc(), True

        def contextos(self):
            if not self.vivo:
                raise OSError("conexión cerrada")
            return [{"context": "c1", "url": Q.URL}]
    con = Q.Conexion(navegador=object())
    con._nav, con.ff = None, FF()
    assert con.abierto()
    con.ff.vivo = False
    assert not con.abierto()
