"""LECTOR CON NAVEGADOR: abre la página pública de cada casa en un navegador de verdad (QtWebEngine, el
motor de Chrome que ya trae el programa) y guarda los datos que la PROPIA página carga para mostrar sus
cuotas. Es más lento, pero sirve para casas que arman todo con JavaScript.

Reglas (David, 2026-12-15):
- Nunca inicia sesión, nunca apuesta, nunca llena formularios.
- Cierra solo anuncios, promociones y ventanas emergentes (botón X / Cerrar / Ahora no) y en avisos de
  cookies elige la opción más privada (Rechazar / Solo necesarias). Si solo hay "Aceptar", no lo toca.
- Si una ventana pide confirmar la edad, aceptar términos o registrarse, NO la toca: si la casa no cargó
  sus cuotas, pausa y muestra el navegador para que la persona lo confirme ella misma, y sigue.
- Si la casa muestra una verificación de "no soy robot" o un bloqueo, se anota y se salta esa casa:
  no se intenta pasar.
Corre en el hilo de la ventana (QtWebEngine lo exige), con pausas cortas para que la ventana responda.
"""
from __future__ import annotations

import json
import os
import re
import time

if os.name != "nt":   # (pruebas en Linux como administrador)
    os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--no-sandbox --disable-gpu --disable-software-rasterizer")

from PySide6.QtCore import QEventLoop, Qt, QTimer, QUrl
from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineProfile, QWebEngineScript, QWebEngineSettings
from PySide6.QtWebEngineWidgets import QWebEngineView

from piezas import rutas

ESPERA_CARGA = 40        # segundos máximos para que abra la página
ESPERA_DATOS = 75        # segundos máximos esperando que la página cargue sus cuotas
CALMA = 6                # segundos sin datos nuevos = la página ya terminó
VERIFICACION = re.compile(r"just a moment|un momento|checking your browser|verify you are human|verifica que eres "
                          r"humano|no soy un robot|i'?m not a robot|captcha|access denied|acceso denegado|attention "
                          r"required|request blocked|has been blocked|ha sido bloquead", re.I)
SITIOS_VERIFICACION = re.compile(r"challenges\.cloudflare|hcaptcha|recaptcha|captcha-delivery|perimeterx|px-captcha|"
                                 r"geo\.captcha|arkoselabs", re.I)

from .lector_general import RASTREADORES  # noqa: E402

# Si la página no carga cuotas, se abre una vez su sección de fútbol o deportes (solo un enlace del mismo sitio).
IR_A_DEPORTES = r"""
(function(){
 var h = location.hostname.replace(/^www\./, '');
 var a = Array.prototype.filter.call(document.querySelectorAll('a[href]'), function(e){
   var t = (e.innerText || '').trim();
   if (!/^(f[úu]tbol|soccer|football|deportes|sports?|apuestas deportivas)$/i.test(t)) return false;
   try { var u = new URL(e.href); return u.hostname === h || u.hostname.slice(-(h.length + 1)) === '.' + h; }
   catch (x) { return false; }
 });
 if (!a.length) return '';
 a[0].click();
 return (a[0].innerText || '').trim();
})()
"""

# Se inyecta en la página y en sus marcos: copia las respuestas JSON que la página pide (fetch y XHR).
CAPTURA = r"""
(function(){
 if (window.__cz) return; window.__cz = 1;
 var arriba = (window.top === window);
 if (arriba) {
   window.__cuotas = []; window.__ult = Date.now();
   window.addEventListener('message', function(e){
     if (e.data && e.data.__cuota) guardar(String(e.data.url), String(e.data.body));
   });
 }
 function guardar(u, t){
   if (!arriba) { try { window.top.postMessage({__cuota: 1, url: u, body: t}, '*'); } catch (e) {} return; }
   if (window.__cuotas.length < 400 && t.length < 8000000) { window.__cuotas.push({url: u, body: t}); }
   window.__ult = Date.now();
 }
 function sirve(t){ t = (t || '').replace(/^\s+/, ''); return t[0] === '{' || t[0] === '['; }
 var RASTREO = new RegExp('__RASTREO__', 'i');
 var guardar0 = guardar;
 guardar = function(u, t){ if (!RASTREO.test(u)) guardar0(u, t); };
 // datos en vivo (WebSocket, por ejemplo SignalR): se guardan los mensajes de texto con JSON
 var WS = window.WebSocket;
 if (WS) {
   var nws = 0;
   var Nuevo = function(u, p){
     var s = (p === undefined) ? new WS(u) : new WS(u, p), url = 'ws:' + String(u);
     s.addEventListener('message', function(e){
       if (typeof e.data === 'string' && sirve(e.data) && nws++ < 300) guardar(url, e.data);
     });
     return s;
   };
   Nuevo.prototype = WS.prototype;
   ['CONNECTING', 'OPEN', 'CLOSING', 'CLOSED'].forEach(function(k){ Nuevo[k] = WS[k]; });
   window.WebSocket = Nuevo;
 }
 var f = window.fetch;
 if (f) window.fetch = function(){
   var a = arguments, p = f.apply(this, a);
   var u = String((a[0] && a[0].url) || a[0]);
   p.then(function(r){ try { r.clone().text().then(function(t){ if (sirve(t)) guardar(u, t); }); } catch (e) {} });
   return p;
 };
 var ab = XMLHttpRequest.prototype.open, en = XMLHttpRequest.prototype.send;
 XMLHttpRequest.prototype.open = function(m, u){ this.__u = u; return ab.apply(this, arguments); };
 XMLHttpRequest.prototype.send = function(){
   var x = this;
   x.addEventListener('load', function(){
     try {
       var t = (x.responseType === '' || x.responseType === 'text') ? x.responseText
             : (x.responseType === 'json' ? JSON.stringify(x.response) : '');
       if (sirve(t)) guardar(String(x.__u), t);
     } catch (e) {}
   });
   return en.apply(this, arguments);
 };
})();
"""
CAPTURA = CAPTURA.replace("__RASTREO__", RASTREADORES.pattern.replace("\\", "\\\\"))

# Casas cuyos datos llegan cifrados (Sportbet): se leen las cuotas que la página muestra en pantalla.
# Busca las tarjetas de partido en la página y dentro de sus componentes (shadow DOM). Devuelve JSON.
PANTALLA = r"""
(function(){
 var raices = [document], tarjetas = [];
 Array.prototype.forEach.call(document.querySelectorAll('*'), function(e){ if (e.shadowRoot) raices.push(e.shadowRoot); });
 function txt(e){ return e ? (e.textContent || '').replace(/\s+/g, ' ').trim() : ''; }
 raices.forEach(function(r){
   Array.prototype.forEach.call(r.querySelectorAll('.lv_event_card'), function(c){
     if (tarjetas.length >= 500) return;
     tarjetas.push({
       fecha: Array.prototype.map.call(c.querySelectorAll('.lv_event_card_info_point'), txt),
       equipos: Array.prototype.map.call(c.querySelectorAll('.lv_event_card_team_name'), txt),
       cuotas: Array.prototype.map.call(c.querySelectorAll('.lv_event_card_odd'), function(o){
         return [txt(o.querySelector('.lv_event_card_odd_info')), txt(o.querySelector('.lv_event_card_odd_num'))];
       }).filter(function(x){ return x[0] && x[1]; })
     });
   });
 });
 return JSON.stringify({tarjetas: tarjetas});
})()
"""


# Cierra anuncios y ventanas emergentes. Devuelve JSON: {cerrados, pide_persona, motivo}.
CERRAR = r"""
(function(){
 var NO_TOCAR = /tu edad|su edad|confirm(a|e|ar)? (que )?(eres|es|soy) mayor|mayor de (edad|18)|\+ ?18|18 a[ñn]os|years old|over 18|acept(a|e|ar) (los )?t[ée]rminos|t[ée]rminos y condiciones|accept (the )?terms/i;
 // registrarse o iniciar sesión: solo se cierra con la X; nunca se pulsa Registrarse, Entrar ni Depositar
 var CERRAR = /^(x|×|✕|✖|cerrar|close|ahora no|no,? gracias|m[áa]s tarde|omitir|saltar|skip|entendido|ok)$/i;
 var PRIVADO = /^(rechazar( todo| todas)?|reject( all)?|solo (las )?necesarias|only necessary|denegar|no aceptar)$/i;
 function visible(e){ var r = e.getBoundingClientRect(), s = getComputedStyle(e);
   return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none' && s.opacity !== '0'; }
 function capas(){
   return Array.prototype.filter.call(document.querySelectorAll('body *'), function(e){
     var s = getComputedStyle(e);
     if (s.position !== 'fixed' && s.position !== 'sticky' && !/dialog|modal|popup|overlay|banner|cookie/i.test(e.className + ' ' + (e.getAttribute('role') || ''))) return false;
     var r = e.getBoundingClientRect();
     return visible(e) && r.width * r.height > 20000;
   });
 }
 var cerrados = 0, pide = false, motivo = '';
 capas().forEach(function(capa){
   var texto = (capa.innerText || '').slice(0, 2000);
   var botones = Array.prototype.filter.call(capa.querySelectorAll('button,a,[role=button],[aria-label],span,div,i,svg'), visible);
   var privado = botones.filter(function(b){ return PRIVADO.test((b.innerText || '').trim()); })[0];
   if (/cookie/i.test(texto) && privado) { privado.click(); cerrados++; return; }
   var r = capa.getBoundingClientRect(), grande = r.width * r.height > 0.3 * innerWidth * innerHeight;
   if (NO_TOCAR.test(texto)) { if (grande) { pide = true; motivo = texto.slice(0, 160); } return; }
   var x = botones.filter(function(b){
     var t = (b.innerText || '').trim(), al = (b.getAttribute('aria-label') || '') + ' ' + (b.getAttribute('title') || '');
     var cl = String(b.className && b.className.baseVal !== undefined ? b.className.baseVal : b.className);
     return t.length < 20 && (CERRAR.test(t) || /cerrar|close|dismiss/i.test(al) || /(^|[-_ ])close([-_ ]|$)|icon-close|btn-close|modal-close/i.test(cl));
   })[0];
   if (x) { x.click(); cerrados++; }
 });
 return JSON.stringify({cerrados: cerrados, pide_persona: pide, motivo: motivo});
})()
"""

REVISAR = r"""
JSON.stringify({titulo: document.title || '', texto: ((document.body && document.body.innerText) || '').slice(0, 3000),
  marcos: Array.prototype.map.call(document.querySelectorAll('iframe'), function(f){ return f.src || ''; }),
  n: (window.__cuotas || []).length, quieto: window.__ult ? Date.now() - window.__ult : -1})
"""


class _Pagina(QWebEnginePage):
    """No abre ventanas nuevas, no responde avisos (siempre 'no'), no acepta certificados malos."""

    def javaScriptConfirm(self, origen, mensaje):
        return False

    def javaScriptAlert(self, origen, mensaje):
        pass

    def javaScriptPrompt(self, origen, mensaje, defecto):
        return False, ""

    def createWindow(self, tipo):
        return None

    def certificateError(self, error):
        return False


class Navegador:
    def __init__(self, pedir_persona=None, parar=lambda: False, guardar_en=None):
        """pedir_persona(page, casa, motivo) -> bool: muestra el navegador para que la persona confirme ella misma
        (edad, términos) y devuelve True si dice que siga. parar() -> True si se cerró el programa.
        guardar_en: carpeta donde el navegador recuerda las cookies (el grabador: así la edad que la persona
        confirmó una vez sigue confirmada). Sin ella no guarda nada en disco."""
        self.pedir_persona = pedir_persona
        self.parar = parar
        if guardar_en:
            self.perfil = QWebEngineProfile("grabador")
            self.perfil.setPersistentStoragePath(str(guardar_en))
            self.perfil.setCachePath(str(guardar_en))
            self.perfil.setPersistentCookiesPolicy(QWebEngineProfile.PersistentCookiesPolicy.ForcePersistentCookies)
        else:
            self.perfil = QWebEngineProfile()      # sin nombre = no guarda nada en disco
        self.page = _Pagina(self.perfil)
        s = self.page.settings()
        for atributo, valor in ((QWebEngineSettings.WebAttribute.PdfViewerEnabled, False),
                                (QWebEngineSettings.WebAttribute.PluginsEnabled, False),
                                (QWebEngineSettings.WebAttribute.JavascriptCanOpenWindows, False),
                                (QWebEngineSettings.WebAttribute.AutoLoadImages, False)):
            try:
                s.setAttribute(atributo, valor)
            except Exception:  # noqa: BLE001
                pass
        sc = QWebEngineScript()
        sc.setName("captura_cuotas")
        sc.setSourceCode(CAPTURA)
        sc.setInjectionPoint(QWebEngineScript.InjectionPoint.DocumentCreation)
        sc.setWorldId(QWebEngineScript.ScriptWorldId.MainWorld)
        sc.setRunsOnSubFrames(True)
        self.page.scripts().insert(sc)
        self.vista = None
        self._poner_en_vista()

    # ------------------------------------------------------------ ayudas
    def _poner_en_vista(self) -> None:
        """La página necesita un tamaño de pantalla real (si no, mide 0x0 y no se ven las ventanas emergentes).
        Se usa una vista que no aparece en la pantalla."""
        if getattr(self, "vista", None) is None:
            self.vista = QWebEngineView()
            self.vista.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
            self.vista.resize(1366, 900)
            self.vista.show()
        self.vista.setPage(self.page)

    @staticmethod
    def dormir(segundos: float) -> None:
        loop, t = QEventLoop(), QTimer()
        t.setSingleShot(True)
        t.timeout.connect(loop.quit)
        t.start(max(1, int(segundos * 1000)))
        loop.exec()
        t.stop()

    def js(self, codigo: str, espera: float = 10):
        res, loop, t = [], QEventLoop(), QTimer()
        t.setSingleShot(True)
        t.timeout.connect(loop.quit)

        def cb(v):
            res.append(v)
            loop.quit()
        self.page.runJavaScript(codigo, QWebEngineScript.ScriptWorldId.MainWorld, cb)
        t.start(int(espera * 1000))
        loop.exec()
        t.stop()
        return res[0] if res else None

    def js_json(self, codigo: str, espera: float = 10):
        v = self.js(codigo, espera)
        try:
            return json.loads(v) if isinstance(v, str) else None
        except ValueError:
            return None

    def cargar(self, url: str) -> bool:
        loop, t, hecho = QEventLoop(), QTimer(), []
        t.setSingleShot(True)
        t.timeout.connect(loop.quit)

        def fin(ok):
            hecho.append(ok)
            loop.quit()
        self.page.loadFinished.connect(fin)
        self.page.load(QUrl(url))
        t.start(ESPERA_CARGA * 1000)
        loop.exec()
        t.stop()
        try:
            self.page.loadFinished.disconnect(fin)
        except (RuntimeError, TypeError):
            pass
        return bool(hecho and hecho[0])

    def verificacion(self, r: dict | None) -> bool:
        if not r:
            return False
        return bool(VERIFICACION.search(r.get("titulo", "") + " " + r.get("texto", "")[:600])
                    or any(SITIOS_VERIFICACION.search(m) for m in r.get("marcos", [])))

    # ------------------------------------------------------------ una casa
    def leer(self, casa: dict) -> dict:
        """Abre la página de la casa y devuelve {estado, detalle, capturas: [{url, body}]}."""
        url = casa.get("pagina", "")
        if not (url.startswith("https://") or url.startswith("http://127.0.0.1:")):   # 127.0.0.1: solo pruebas
            return {"estado": "Sin página", "detalle": "Falta la dirección de la página de deportes en casas.json.",
                    "capturas": []}
        if not self.cargar(url):
            return {"estado": "No abrió", "detalle": "La página no abrió (sin internet, o la red bloquea este sitio).",
                    "capturas": []}
        inicio, pausado, cerrados, fue_a_deportes = time.monotonic(), False, 0, ""
        r = None
        while time.monotonic() - inicio < ESPERA_DATOS and not self.parar():
            self.dormir(1.5)
            r = self.js_json(REVISAR, 5)
            if self.verificacion(r):
                return {"estado": "Pidió verificación", "capturas": [],
                        "detalle": "La casa mostró una verificación de 'no soy robot' o un bloqueo; se saltó."}
            c = self.js_json(CERRAR, 5) or {}
            cerrados += c.get("cerrados", 0)
            n = (r or {}).get("n", 0)
            if c.get("pide_persona") and not n and not pausado:
                pausado = True
                sigue = bool(self.pedir_persona and self.pedir_persona(self.page, casa.get("casa", ""),
                                                                         c.get("motivo", "")))
                self._poner_en_vista()     # la página vuelve a la vista escondida
                if not sigue:
                    return {"estado": "Saltada", "capturas": [],
                            "detalle": "La casa pide confirmar edad o términos; usted eligió saltarla."}
                inicio = time.monotonic()
                continue
            if not n and not fue_a_deportes and casa.get("ir_a_deportes", True) and time.monotonic() - inicio > 15:
                fue_a_deportes = self.js(IR_A_DEPORTES, 5) or "-"
                continue
            self.js("window.scrollBy(0, 900)", 3)      # para que cargue lo de más abajo
            if n and (r or {}).get("quieto", 0) >= CALMA * 1000:
                break
        capturas = []
        crudo = self.js("JSON.stringify(window.__cuotas || [])", 20)
        try:
            capturas = json.loads(crudo) if isinstance(crudo, str) else []
        except ValueError:
            pass
        pantalla = self.leer_pantalla()
        if pantalla:
            capturas.append({"url": "pantalla:" + casa.get("casa", ""), "body": json.dumps(pantalla, ensure_ascii=False)})
        detalle = f"Cerró {cerrados} anuncio(s)." if cerrados else ""
        if fue_a_deportes and fue_a_deportes != "-":
            detalle = (detalle + f" Abrió su sección «{fue_a_deportes}».").strip()
        return {"estado": "Abrió", "detalle": detalle, "capturas": capturas}

    def leer_pantalla(self) -> dict | None:
        """Tarjetas de partido que muestra la página (para casas con datos cifrados). None si no hay."""
        for intento in range(2):
            datos = self.js_json(PANTALLA, 10)
            if isinstance(datos, dict) and datos.get("tarjetas"):
                return datos
            if intento == 0 and not self.parar():
                self.dormir(3)
        return None

    def cerrar(self) -> None:
        """Borra la página antes que su perfil (si no, Qt avisa y puede fallar al cerrar)."""
        try:
            self.page.load(QUrl("about:blank"))
            if self.vista is not None:
                self.vista.close()
                self.vista.deleteLater()
                self.vista = None
            pagina, self.page = self.page, None
            del pagina
            import gc
            gc.collect()
            self.perfil.deleteLater()
        except (RuntimeError, AttributeError):
            pass


def guardar_capturas(casa: str, capturas: list) -> None:
    """Deja lo que cargó la página en Documentos\\Buscador de arbitraje\\respuestas (para hacer su lector)."""
    d = rutas.carpeta_trabajo() / "respuestas"
    d.mkdir(parents=True, exist_ok=True)
    (d / f"{rutas.nombre_archivo_seguro(casa)} navegador.json").write_text(
        json.dumps(capturas, ensure_ascii=False), encoding="utf-8")
