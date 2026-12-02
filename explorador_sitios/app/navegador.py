"""MODO NAVEGADOR: para sitios que arman sus menús y pantallas con JavaScript (ej. SmartGob).

Abre el sitio en un navegador de verdad (QtWebEngine, el motor de Chrome), sin mostrarlo, y:
  - inicia sesión (llena usuario/clave en el panel elegido; si no puede, le pide a la persona que entre
    ella en la ventana y sigue con esa sesión);
  - DESPLIEGA los menús (flechitas), pestañas y acordeones;
  - hace clic en los ítems de menú y enlaces sin dirección (los que solo funcionan con JavaScript),
    guarda lo que aparece (texto, enlaces, documentos) y vuelve a empezar por el mismo camino;
  - si el sitio saca la sesión, vuelve a entrar solo y sigue.

SOLO LEE: hace clic únicamente en menús, pestañas y enlaces; NUNCA en botones, y nunca en nada cuyo texto
sea Cerrar sesión, Eliminar, Guardar, Enviar, Aprobar, Firmar, etc. Los avisos de «¿Está seguro?» se
contestan siempre que NO. Corre en el hilo de la ventana con esperas que no la congelan.
"""
from __future__ import annotations

import json
import os
import re
import time
import urllib.parse
from pathlib import Path

if os.name != "nt":   # (pruebas en Linux como administrador)
    os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--no-sandbox --disable-gpu --disable-software-rasterizer")

from PySide6.QtCore import QEventLoop, QTimer, QUrl
from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineProfile, QWebEngineScript, QWebEngineSettings

from piezas import rutas

from . import nucleo, web

MAX_CAMINO = 3          # cuántos clics seguidos (menú > submenú > pestaña) se siguen desde una página
MAX_CLICS_PAGINA = 80   # máximo de clics de menú por página cargada

# Palabras que nunca se tocan (se revisan en el texto, título, id, onclick y clase del elemento)
PELIGRO = (r"log[-_ ]?out|log[-_ ]?off|sign[-_ ]?out|salir|cerrar[ _-]?sesi|desconect|eliminar|borrar|delete|remove|"
           r"anular|dar[ _-]?de[ _-]?baja|guardar|grabar|enviar|aprobar|firmar|rechazar|pagar|confirmar|finalizar|"
           r"reasignar|devolver|archivar|notificar|descartar|aceptar|cancelar|restablecer|reiniciar|modificar|"
           r"editar|cambiar[ _-]?(clave|contrase)")

JS = r"""
(function(){
 if (window.__ex) return;
 var ex = window.__ex = {pend: 0, ultimo: Date.now(), abiertos: []};
 try { new MutationObserver(function(){ ex.ultimo = Date.now(); })
         .observe(document, {childList: true, subtree: true, attributes: true, characterData: true}); } catch (e) {}
 var so = XMLHttpRequest.prototype.send;
 XMLHttpRequest.prototype.send = function(){ ex.pend++; ex.ultimo = Date.now();
   this.addEventListener('loadend', function(){ ex.pend--; ex.ultimo = Date.now(); }); return so.apply(this, arguments); };
 if (window.fetch) { var fo = window.fetch; window.fetch = function(){ ex.pend++; var p = fo.apply(this, arguments);
   var d = function(){ ex.pend--; ex.ultimo = Date.now(); }; p.then(d, d); return p; }; }
 window.open = function(u){ if (u) ex.abiertos.push(String(u)); return null; };
 window.confirm = function(){ return false; };
 window.alert = function(){};
 var PELIGRO = new RegExp(%PELIGRO%, 'i');
 function vis(e){ if (!e || !e.getBoundingClientRect) return false; var r = e.getBoundingClientRect();
   var s = getComputedStyle(e); return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; }
 function txt(e){ return ((e.innerText || e.textContent || '') || e.title || e.getAttribute('aria-label') || e.value || '')
   .replace(/\s+/g, ' ').trim(); }
 function etiqueta(e){ return [txt(e), e.title || '', e.id || '', e.getAttribute('aria-label') || '',
   e.getAttribute('onclick') || '', e.getAttribute('href') || '', String(e.className || '')].join(' '); }
 function peligroso(e){ return PELIGRO.test(etiqueta(e)); }
 function sinDestino(a){ var h = (a.getAttribute('href') || '').trim(); return !h || h.charAt(0) === '#' || /^javascript:/i.test(h); }
 function norm(s){ return (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

 ex.quieto = function(){ if (document.readyState !== 'complete') return -2; if (ex.pend > 0) return -3;
   return Date.now() - ex.ultimo; };
 ex.hayClave = function(){ return [].slice.call(document.querySelectorAll('input[type=password]')).some(vis); };

 // ---- entrar
 ex.panel = function(p){ var n = norm(p);
   var c = [].slice.call(document.querySelectorAll('a,button,li,[role=tab],span,div')).filter(function(e){
     var t = norm(txt(e)); return vis(e) && t && txt(e).length < 40 && (t === n || t.indexOf(n) >= 0); });
   c = c.filter(function(e){ return !c.some(function(o){ return o !== e && e.contains(o); }); });   // el más interno (el enlace, no su li)
   if (!c.length) return 'sin-panel'; c[0].click(); return 'ok'; };
 ex.rellenar = function(u, c){
   var pw = [].slice.call(document.querySelectorAll('input[type=password]')).filter(vis)[0]; if (!pw) return 'sin-clave';
   var cont = pw.closest('form') || document;
   var us = null;
   [].slice.call(cont.querySelectorAll('input')).filter(function(i){
     return vis(i) && ['text', 'email', 'tel', 'number', ''].indexOf((i.type || '').toLowerCase()) >= 0; })
     .forEach(function(i){ if (i.compareDocumentPosition(pw) & 4) us = i; });
   if (!us) return 'sin-usuario';
   var poner = function(i, v){ var s = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
     s.call(i, v); i.dispatchEvent(new Event('input', {bubbles: true})); i.dispatchEvent(new Event('change', {bubbles: true})); };
   poner(us, u); poner(pw, c);
   var bs = [].slice.call(cont.querySelectorAll('button,input[type=submit],input[type=button],a')).filter(function(b){
     return vis(b) && (pw.compareDocumentPosition(b) & 4) && /iniciar|acceder|ingresar|entrar|login|sign ?in|continuar/i.test(txt(b)); });
   if (bs.length) { bs[0].click(); return 'click'; }
   var f = pw.closest('form'); if (f) { if (f.requestSubmit) f.requestSubmit(); else f.submit(); return 'submit'; }
   return 'sin-boton'; };

 // ---- desplegar menús
 ex.toggles = function(){
   var n = 0, vistos = [];
   var sel = '[aria-expanded="false"], .ui-panelmenu-header:not(.ui-state-active) > a, ' +
             '.ui-accordion-header:not(.ui-state-active), [data-toggle="collapse"], [data-bs-toggle="collapse"], .dropdown-toggle';
   var els = [].slice.call(document.querySelectorAll(sel));
   [].slice.call(document.querySelectorAll('li')).forEach(function(li){
     var a = li.querySelector(':scope > a, :scope > button, :scope > .ui-menuitem-link, :scope > div > a');
     var sub = li.querySelector(':scope > ul, :scope > div > ul, :scope > .ui-submenu-list');
     if (a && sub && !vis(sub) && vis(a) && sinDestino(a)) els.push(a);
   });
   els.forEach(function(e){ if (!vis(e) || peligroso(e) || vistos.indexOf(e) >= 0) return; vistos.push(e);
     try { e.click(); n++; } catch (x) {} });
   return n; };

 // ---- ítems en los que se puede hacer clic
 function lista(){
   var raiz = [].slice.call(document.querySelectorAll('nav, aside, [role=navigation], .layout-menu, .layout-sidebar, ' +
     '.ui-menu, .ui-panelmenu, .ui-tabs-nav, .sidebar, [class*=menu], [id*=menu]'));
   var enNav = function(e){ for (var i = 0; i < raiz.length; i++) if (raiz[i].contains(e)) return true; return false; };
   var cuenta = {}, out = [];
   [].slice.call(document.querySelectorAll('a, [role=menuitem], [role=tab]')).forEach(function(e){
     if (!vis(e) || peligroso(e)) return;
     var t = txt(e); if (!t || t.length > 80) return;
     var li = e.closest('li');
     if (li && e.tagName === 'A' && li.querySelector(':scope > ul, :scope > div > ul, :scope > .ui-submenu-list')) return; // desplegable
     var ruta = [], p = e.parentElement;
     while (p) { if (p.tagName === 'LI' && p.parentElement) { var ha = p.querySelector(':scope > a, :scope > button, :scope > div > a');
         if (ha && ha !== e) ruta.unshift(txt(ha)); } p = p.parentElement; }
     var base = ruta.concat([t]).join(' > ');
     cuenta[base] = (cuenta[base] || 0) + 1;
     var js = e.tagName !== 'A' || sinDestino(e);
     if (js && !e.getAttribute('onclick') && !enNav(e) && e.tagName === 'A' && !e.id) return;   // ancla suelta
     out.push({e: e, k: base + (cuenta[base] > 1 ? ' #' + cuenta[base] : ''), t: t, js: js, nav: enNav(e),
               href: js ? '' : e.href});
   });
   // iconos sueltos de la barra angosta de la izquierda (sin texto): abren su propio menú
   var ic = [].slice.call(document.querySelectorAll('a,button,[onclick],[role=button],li,div,span,i,svg')).filter(function(e){
     if (!vis(e) || txt(e) || peligroso(e)) return false; var r = e.getBoundingClientRect();
     if (r.left > 90 || r.top < 60 || r.width < 10 || r.width > 80 || r.height < 10 || r.height > 80) return false;
     if (e.tagName === 'LI' || e.tagName === 'DIV' || e.tagName === 'SPAN' || e.tagName === 'I' || e.tagName.toLowerCase() === 'svg')
       return e.tagName.toLowerCase() === 'svg' || e.tagName === 'I' || e.getAttribute('onclick') || getComputedStyle(e).cursor === 'pointer';
     return true; });
   ic = ic.filter(function(e){ return !ic.some(function(o){ return o !== e && e.contains(o); }); });
   ic.sort(function(a, b){ return a.getBoundingClientRect().top - b.getBoundingClientRect().top; });
   ic.forEach(function(e, n){ out.push({e: e, k: 'icono ' + (n + 1), t: 'icono ' + (n + 1), js: true, nav: true, href: ''}); });
   return out; }
 function pulsar(e){ try { ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(function(t){
     e.dispatchEvent(new MouseEvent(t, {bubbles: true, cancelable: true, view: window})); }); } catch (x) { try { e.click(); } catch (y) {} } }
 ex.nvis = function(){ return [].slice.call(document.querySelectorAll('a')).filter(function(a){ return vis(a) && txt(a); }).length; };
 ex.items = function(){ return JSON.stringify(lista().map(function(x){ return {k: x.k, t: x.t, js: x.js, nav: x.nav, href: x.href}; })); };
 ex.click = function(k){ var l = lista(); for (var i = 0; i < l.length; i++) if (l[i].k === k) {
     try { l[i].e.scrollIntoView({block: 'center'}); } catch (x) {} if (l[i].e.tagName === 'A' && l[i].e.target === '_blank') l[i].e.target = '_self'; if (/^icono /.test(k)) pulsar(l[i].e); else l[i].e.click(); return true; } return false; };

 ex.menu = function(){ var c = document.querySelector('nav, aside, .layout-menu, .layout-sidebar, [role=navigation], .ui-panelmenu, .ui-menu, [class*=menu]');
   return c ? c.outerHTML.replace(/\s+/g, ' ').slice(0, 9000) : '(no encontré ningún menú en la pantalla)'; };

 // ---- lo que hay en pantalla
 ex.estado = function(){
   var enl = [].slice.call(document.querySelectorAll('a[href], area[href], iframe[src], frame[src]')).map(function(a){
     var h = a.href || a.src; return {h: h, t: (a.tagName === 'A' ? txt(a) : (a.title || '')).slice(0, 200), p: a.tagName === 'A' && peligroso(a)}; });
   return JSON.stringify({url: location.href, titulo: document.title, texto: (document.body ? document.body.innerText : ''),
     enlaces: enl, abiertos: ex.abiertos.splice(0, ex.abiertos.length)}); };
})();
""".replace("%PELIGRO%", json.dumps(PELIGRO))


class _Pagina(QWebEnginePage):
    def __init__(self, perfil, dueno):
        super().__init__(perfil)
        self.dueno = dueno

    def acceptNavigationRequest(self, url, tipo, principal):
        return not (principal and self.dueno.bloquear(url.toString()))

    def javaScriptConfirm(self, origen, mensaje):
        return False                      # «¿Está seguro?» siempre NO

    def javaScriptAlert(self, origen, mensaje):
        return

    def javaScriptPrompt(self, origen, mensaje, defecto):
        return False, ""

    def createWindow(self, tipo):         # enlaces que quieren abrir otra ventana: se anota la dirección
        return self.dueno.ventana_captura()

    def certificateError(self, error):
        if not self.dueno.aj.certificado_estricto:
            error.acceptCertificate()
            return True
        return False


class _Captura(QWebEnginePage):
    def __init__(self, perfil, dueno):
        super().__init__(perfil)
        self.dueno = dueno

    def acceptNavigationRequest(self, url, tipo, principal):
        self.dueno.pendientes_extra.append(url.toString())
        return False


class ExploradorNavegador(nucleo.Explorador):
    """Igual que Explorador pero mirando las páginas con un navegador de verdad."""

    def __init__(self, aj, t=None, pedir_manual=None):
        super().__init__(aj, t)
        self.pedir_manual = pedir_manual        # función(page, texto) -> bool: la persona entra a mano
        self.perfil = QWebEngineProfile()       # sin guardar nada en disco
        self.perfil.setHttpUserAgent(web.AGENTE)
        self.perfil.downloadRequested.connect(self._descarga)
        self.page = _Pagina(self.perfil, self)
        s = self.page.settings()
        for atributo, valor in ((QWebEngineSettings.WebAttribute.PdfViewerEnabled, False),
                                (QWebEngineSettings.WebAttribute.PluginsEnabled, False),
                                (QWebEngineSettings.WebAttribute.JavascriptCanOpenWindows, True),
                                (QWebEngineSettings.WebAttribute.ShowScrollBars, False)):
            try:
                s.setAttribute(atributo, valor)
            except Exception:  # noqa: BLE001
                pass
        sc = QWebEngineScript()
        sc.setName("explorador")
        sc.setSourceCode(JS)
        sc.setInjectionPoint(QWebEngineScript.InjectionPoint.DocumentCreation)
        sc.setWorldId(QWebEngineScript.ScriptWorldId.MainWorld)
        self.page.scripts().insert(sc)
        self.cargando = False
        self.page.loadStarted.connect(lambda: setattr(self, "cargando", True))
        self.page.loadFinished.connect(lambda ok: setattr(self, "cargando", False))
        self.logueado = False
        self.descargas: list = []
        self.pendientes_extra: list[str] = []
        self.vista = None
        self.visitados: set[str] = set()
        self.menu_volcado = False
        self.bitacora: list[str] = []
        self.estados = 0
        self._capturas: list = []

    def poner_vista(self) -> None:
        """Ventana para MIRAR el navegador mientras trabaja (no hace falta tocar nada)."""
        if self.vista is not None:
            return
        from PySide6.QtWebEngineWidgets import QWebEngineView
        v = QWebEngineView()
        v.setPage(self.page)
        v.setWindowTitle("Navegador del Explorador: mire por dónde va (si pide entrar y no puede solo, le avisa para que entre usted)")
        v.resize(1150, 780)
        v.show()
        self.vista = v

    def quitar_vista(self) -> None:
        v, self.vista = self.vista, None
        if v is None:
            return
        try:
            v.setPage(None)
        except (TypeError, RuntimeError):
            pass
        v.close()
        v.deleteLater()

    def anotar(self, texto: str) -> None:
        self.bitacora.append(f"{time.strftime('%H:%M:%S')} {texto}")

    def guardar_bitacora(self) -> None:
        try:
            (self.carpeta / "navegador_diagnostico.txt").write_text("\n".join(self.bitacora[-1500:]), encoding="utf-8")
        except OSError:
            pass

    # ---------------------------------------------- esperas que no congelan la ventana
    def dormir(self, segundos: float) -> None:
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

    def js_json(self, codigo: str):
        v = self.js(codigo)
        try:
            return json.loads(v) if isinstance(v, str) else None
        except ValueError:
            return None

    def cargar(self, url: str, espera: float = 40) -> bool:
        loop, t = QEventLoop(), QTimer()
        t.setSingleShot(True)
        t.timeout.connect(loop.quit)
        hecho = []

        def fin(ok):
            hecho.append(ok)
            loop.quit()
        self.page.loadFinished.connect(fin)
        self.page.load(QUrl(url))
        t.start(int(espera * 1000))
        loop.exec()
        t.stop()
        try:
            self.page.loadFinished.disconnect(fin)
        except (RuntimeError, TypeError):
            pass
        self.quietud()
        return bool(hecho and hecho[0])

    def quietud(self, maximo: float = 12, calma: float = 0.8) -> None:
        """Espera a que la página termine de cargar y de cambiar (AJAX incluido)."""
        fin = time.monotonic() + maximo
        while time.monotonic() < fin and not self.parar():
            self.dormir(0.25)
            if self.cargando:
                continue
            q = self.js("window.__ex ? window.__ex.quieto() : -1", 3)
            if isinstance(q, (int, float)) and q >= calma * 1000:
                return
            if q == -1 and time.monotonic() + maximo - 2 > fin:   # la página no tiene nuestro script
                return

    def parar(self) -> bool:
        return super().parar() or bool(getattr(self, "_cerrado", False))

    # ---------------------------------------------- reglas
    def bloquear(self, url: str) -> bool:
        """True = no se navega ahí (otro sitio o enlace peligroso), pero sí durante el inicio de sesión."""
        if not self.logueado:
            return False
        if not web.mismo_sitio(url, self.aj.inicio, self.aj.subdominios):
            return True
        return web.es_peligroso(url)

    def ventana_captura(self):
        p = _Captura(self.perfil, self)
        self._capturas.append(p)
        return p

    # ---------------------------------------------- descargas
    def _descarga(self, item) -> None:
        carpeta = self.carpeta / "documentos"
        carpeta.mkdir(exist_ok=True)
        nombre = rutas.nombre_archivo_seguro(item.downloadFileName() or "documento", 100)
        destino = carpeta / nombre
        if destino.exists():
            destino = carpeta / f"{destino.stem}_{abs(hash(item.url().toString())) % 10**6}{destino.suffix}"
        item.setDownloadDirectory(str(carpeta))
        item.setDownloadFileName(destino.name)
        item.accept()
        self.descargas.append(item)

    def esperar_descargas(self, maximo: float = 180) -> None:
        fin = time.monotonic() + maximo
        while any(not d.isFinished() for d in self.descargas) and time.monotonic() < fin and not self.parar():
            self.dormir(0.3)
            for d in self.descargas:
                if not d.isFinished() and d.totalBytes() > self.aj.max_mb * 1024 * 1024:
                    d.cancel()

    def registrar_descargas(self, padre: str = "") -> None:
        self.esperar_descargas()
        for d in self.descargas:
            url = d.url().toString()
            ruta = Path(d.downloadDirectory()) / d.downloadFileName()
            self.idx.agregar(url, 1, padre, ruta.name, "documento")
            if d.isFinished() and ruta.exists() and ruta.stat().st_size > 0:
                texto, nota = nucleo.texto_documento(ruta)
                self.idx.guardar_texto(url, ruta.name, texto)
                self.idx.marcar(url, "bien", titulo=ruta.name, archivo=f"documentos/{ruta.name}", nota=nota,
                                bytes_=ruta.stat().st_size, clase="documento")
            else:
                self.idx.marcar(url, "grande" if d.totalBytes() > self.aj.max_mb * 1024 * 1024 else "error",
                                titulo=ruta.name, nota="No se pudo bajar o es más grande que el límite")
        self.descargas.clear()

    def bajar_documento(self, url: str, padre: str, texto: str) -> None:
        self.descargas.clear()
        self.page.download(QUrl(url))
        self.dormir(0.6)
        if not self.descargas:                       # el sitio no dio el archivo
            self.idx.marcar(url, "error", titulo=texto, nota="El sitio no entregó el documento (¿sin permiso?)")
            return
        self.registrar_descargas(padre)
        self.idx.db.execute("UPDATE paginas SET estado='repetido', nota='Se bajó con otra dirección' "
                            "WHERE url=? AND estado='pendiente'", (url,))

    # ---------------------------------------------- iniciar sesión
    def hay_clave(self) -> bool:
        return bool(self.js("window.__ex ? window.__ex.hayClave() : false", 5))

    def entrar(self) -> tuple[bool, str]:
        aj = self.aj
        if not aj.login_url:
            return True, ""
        self.logueado = False
        self.borrar_cookies()         # siempre desde cero: así la página muestra la entrada y se ponen las credenciales
        if not self.cargar(aj.login_url):
            return False, "No se pudo abrir la página de entrada."
        if not self.hay_clave():
            self.logueado = True
            return True, "Ya había una sesión."
        if aj.usuario and aj.clave:
            if aj.panel:
                if self.js(f"window.__ex.panel({json.dumps(aj.panel)})") == "sin-panel":
                    return self._manual(f"No encontré la pestaña «{aj.panel}» en la página de entrada.")
                self.dormir(0.8)
            r = self.js(f"window.__ex.rellenar({json.dumps(aj.usuario)}, {json.dumps(aj.clave)})")
            if r in ("click", "submit"):
                self.dormir(1.0)
                self.quietud(15)
                if not self.hay_clave():
                    self.logueado = True
                    return True, "Sesión iniciada en el navegador."
                return self._manual("El sitio no aceptó el usuario o la clave (o pide algo más).")
            return self._manual(f"No pude llenar la entrada sola ({r}).")
        return self._manual("Falta el usuario o la clave.")

    def _manual(self, motivo: str) -> tuple[bool, str]:
        """La persona entra a mano en una ventana del navegador; después el programa sigue con esa sesión."""
        if self.pedir_manual is None:
            return False, motivo
        tenia_vista = self.vista is not None
        self.quitar_vista()            # la ventana de «entre usted» usa el mismo navegador
        ok = self.pedir_manual(self.page, motivo + "\nEntre usted en la ventana y pulse «Ya entré».")
        if tenia_vista:
            self.poner_vista()
        if ok and not self.hay_clave():
            self.logueado = True
            return True, "Sesión iniciada a mano."
        return False, motivo

    def borrar_cookies(self) -> None:
        try:
            self.perfil.cookieStore().deleteAllCookies()
        except Exception:  # noqa: BLE001
            pass
        self.dormir(0.3)

    def sesion_perdida(self) -> bool:
        """¿El sitio nos devolvió a la entrada? (casilla de clave, dirección de entrada o aviso de sesión vencida)"""
        if self.hay_clave():
            return True
        actual = web.normalizar(str(self.js("location.href") or ""))
        if self.aj.login_url and actual and urllib.parse.urlsplit(actual).path.rstrip("/") == \
                urllib.parse.urlsplit(self.aj.login_url).path.rstrip("/"):
            return True
        texto = str(self.js("(document.title + ' ' + (document.body ? document.body.innerText : '')).slice(0, 700)") or "")
        return bool(re.search(r"viewexpired|view expired|sesi[oó]n (ha )?(expir|caduc|termin|finaliz)|su sesi[oó]n|"
                              r"session (has )?expired|tiempo de sesi[oó]n", texto, re.I))

    def elegir_inicio(self) -> None:
        """Después de entrar, el recorrido EMPIEZA por la pantalla a la que el sitio lleva al entrar (ahí está el menú
        de la sesión). La dirección inicial que escribió la persona queda para después (puede ser una portada
        pública que, al tocarla, saca la sesión)."""
        if not self.aj.login_url:
            return
        aterrizaje = web.normalizar(str(self.js("location.href") or ""))
        ruta_entrada = urllib.parse.urlsplit(self.aj.login_url).path.rstrip("/")
        if not aterrizaje or urllib.parse.urlsplit(aterrizaje).path.rstrip("/") == ruta_entrada \
                or self.sesion_perdida():
            return
        if urllib.parse.urlsplit(aterrizaje).path.rstrip("/") == urllib.parse.urlsplit(
                web.normalizar(self.aj.inicio)).path.rstrip("/"):
            return
        self.anotar(f"INICIO: se empieza por la pantalla a la que lleva al entrar: {aterrizaje}")
        self.mensajes.append(f"Se empezó por la pantalla a la que el sitio lleva al entrar: {aterrizaje}")
        self.idx.agregar(aterrizaje, 0, "", "Pantalla de inicio al entrar")
        if urllib.parse.urlsplit(web.normalizar(self.aj.inicio)).path.rstrip("/") == ruta_entrada:
            self.idx.marcar(self.aj.inicio, "omitido", nota="Es la entrada del sitio: se usó la pantalla a la que lleva al entrar")
        else:
            self.idx.db.execute("UPDATE paginas SET profundidad=1 WHERE url=? AND estado='pendiente'", (self.aj.inicio,))
        self.idx.confirmar()
        self.ya_en = aterrizaje

    def reentrar(self) -> bool:
        if self.reentradas >= nucleo.MAX_REENTRADAS or self.fallos_seguidos >= 3:
            return False
        bien = self.entrar()[0]
        if bien:
            self.reentradas += 1
            self.fallos_seguidos = 0
        else:
            self.fallos_seguidos += 1
        return bien

    # ---------------------------------------------- recorrido
    def correr(self, continuar: bool = True) -> dict:
        aj = self.aj
        (self.carpeta / "ajustes.json").write_text(json.dumps({**aj.guardable(), "navegador": True},
                                                                ensure_ascii=False, indent=2), encoding="utf-8")
        if not continuar:
            self.idx.reiniciar()
        else:
            self.idx.db.execute("UPDATE paginas SET estado='pendiente' WHERE estado='error' "
                                "AND nota LIKE 'El sitio pidió iniciar sesión%'")
        self.idx.agregar(aj.inicio, 0, "", "Inicio")
        self.idx.confirmar()
        self.avisar(0, aj.max_paginas, "Abriendo el navegador...")
        if aj.ver_navegador:
            self.poner_vista()
        bien, msg = self.entrar()
        if not bien:
            self.anotar(f"NO ENTRÓ: {msg}")
            self.guardar_bitacora()
            self.cerrar()
            self.idx.cerrar()
            return {"error": "No se pudo iniciar sesión: " + msg, "carpeta": self.carpeta}
        if msg:
            self.mensajes.append(msg)
        self.anotar(f"ENTRADA: {msg}; dirección actual: {self.js('location.href')}; título: {self.js('document.title')}")
        self.con_sesion = bool(aj.login_url)
        self.elegir_inicio()
        self._cargar_robots()
        hechas = 0
        try:
            while hechas < aj.max_paginas and not self.parar():
                sig = self.idx.siguiente()
                if not sig:
                    break
                url, prof, clase, texto_enlace = sig
                hechas += 1
                self.avisar(hechas, aj.max_paginas, url)
                try:
                    self.visitar(url, prof, clase, texto_enlace)
                except Exception as e:  # noqa: BLE001
                    self.idx.marcar(url, "error", nota=f"No se pudo procesar ({e})")
                self.idx.confirmar()
        finally:
            self.idx.confirmar()
        if self.reentradas:
            self.mensajes.append(f"El sitio cerró la sesión {self.reentradas} "
                                 f"vez{'es' if self.reentradas != 1 else ''}; el programa volvió a entrar solo.")
        if self.fallos_seguidos >= 3:
            self.mensajes.append("El sitio siguió cerrando la sesión y no se pudo volver a entrar: esas páginas "
                                 "quedaron anotadas. Use «Continuar donde quedó» para reintentarlas.")
        self.mensajes.append(f"Modo navegador: {self.estados} pantallas guardadas (incluye lo que sale al hacer clic "
                             "en menús y pestañas).")
        resumen = {"carpeta": self.carpeta, "hechas": hechas, "detenido": self.parar(), **self.idx.cuentas(),
                   "mensajes": self.mensajes}
        self.guardar_bitacora()
        try:
            resumen.update(nucleo.exportar(self.carpeta, self.idx))
        finally:
            self.cerrar()
            self.idx.cerrar()
        return resumen

    def visitar(self, url: str, prof: int, clase: str, texto_enlace: str) -> None:
        if not self.permitido_robots(url):
            self.idx.marcar(url, "omitido", nota="El sitio pide que los programas no revisen esta parte (robots.txt)")
            return
        if clase == "documento" or (web.extension(url) in web.DOCUMENTOS):
            if self.aj.documentos:
                self.bajar_documento(url, "", texto_enlace)
            else:
                self.idx.marcar(url, "omitido", nota="No se bajan documentos (opción apagada)")
            return
        if not self.cargar_con_sesion(url):
            self.idx.marcar(url, "error", nota="El sitio pidió iniciar sesión otra vez y no se pudo entrar de "
                                               "nuevo (o esta cuenta no tiene acceso). Se reintenta con «Continuar».")
            return
        self.pausa()
        self.explorar_estado(url, [], prof, texto_enlace)

    def pausa(self):
        self.dormir(self.aj.espera)

    def cargar_con_sesion(self, url: str) -> bool:
        if getattr(self, "ya_en", "") == url and not self.sesion_perdida():
            self.ya_en = ""              # ya estamos en esa pantalla, recién entrada: no se recarga
            return True
        self.ya_en = ""
        self.cargar(url)
        if self.con_sesion and self.sesion_perdida():
            self.anotar(f"SESIÓN PERDIDA al abrir {url}: se vuelve a la entrada y se ponen las credenciales")
            if not self.reentrar():
                return False
            self.cargar(url)
            if self.sesion_perdida():
                return False
        return True

    def clic_k(self, k: str) -> bool:
        """Clic en un elemento por su nombre. Si es un icono que abre/cierra el menú y lo cerró, se pulsa otra vez."""
        icono = k.startswith("icono ")
        antes = self.js("window.__ex.nvis()") if icono else 0
        if not self.js(f"window.__ex.click({json.dumps(k)})"):
            return False
        if icono:
            self.quietud(3)
            if (self.js("window.__ex.nvis()") or 0) < (antes or 0):
                self.js(f"window.__ex.click({json.dumps(k)})")
        return True

    def abrir_camino(self, base: str, camino: list[str]) -> bool:
        if not self.cargar_con_sesion(base):
            return False
        for k in camino:
            self.js("window.__ex.toggles()")
            self.dormir(0.3)
            self.js("window.__ex.toggles()")
            if not self.clic_k(k):
                return False
            self.quietud()
        return True

    def capturar(self, base: str, camino: list[str], prof: int, padre: str, texto_enlace: str) -> None:
        d = self.js_json("window.__ex.estado()")
        if not d:
            return
        real = web.normalizar(d["url"]) or base
        cambio = real != web.normalizar(base)
        clave = real if (cambio or not camino) else f"{real}#menu={' / '.join(camino)}"
        if clave in self.visitados:
            return
        self.visitados.add(clave)
        titulo = (d.get("titulo") or "").strip() or (camino[-1] if camino else texto_enlace) or real
        if camino:
            titulo = f"{camino[-1]} ({titulo})" if d.get("titulo") else camino[-1]
        html = self._html()
        nombre = nucleo._archivo_pagina(clave)
        (self.carpeta / "paginas" / nombre).write_text(
            f'<!-- {clave} -->\n<base href="{real}">\n' + html, encoding="utf-8", errors="replace")
        self.idx.agregar(clave, prof, padre, texto_enlace, "pagina")
        self.idx.guardar_texto(clave, titulo, d.get("texto", ""))
        self.idx.marcar(clave, "bien", titulo=titulo[:300], archivo=f"paginas/{nombre}",
                        nota="Pantalla que aparece al hacer clic: " + " > ".join(camino) if camino and not cambio else "",
                        bytes_=len(html), clase="pagina")
        self.estados += 1
        limite = self.aj.profundidad
        enlaces = [(e["h"], e["t"]) for e in d.get("enlaces", []) if not e.get("p")]
        enlaces += [(u, "") for u in d.get("abiertos", []) + self.pendientes_extra]
        self.pendientes_extra.clear()
        for u, txt in enlaces:
            u = web.normalizar(u)
            if not u or (limite and prof + 1 > limite) or not self.se_sigue(u, txt):
                continue
            self.idx.agregar(u, prof + 1, clave, txt[:200], "documento" if web.extension(u) in web.DOCUMENTOS else "pagina")
        self.idx.confirmar()

    def _html(self) -> str:
        res, loop, t = [], QEventLoop(), QTimer()
        t.setSingleShot(True)
        t.timeout.connect(loop.quit)

        def cb(h):
            res.append(h)
            loop.quit()
        self.page.toHtml(cb)
        t.start(10000)
        loop.exec()
        t.stop()
        return res[0] if res else ""

    def explorar_estado(self, base: str, camino: list[str], prof: int, texto_enlace: str, clics: list | None = None) -> None:
        """Guarda la pantalla actual y hace clic en sus menús/pestañas (hasta MAX_CAMINO seguidos)."""
        clics = clics if clics is not None else [0]
        self.capturar(base, camino, prof, base, texto_enlace)
        self.registrar_descargas(base)
        if len(camino) >= MAX_CAMINO or self.parar():
            return
        for vuelta in range(3):                              # abrir todas las flechitas de los menús
            abiertos = self.js("window.__ex.toggles()")
            self.anotar(f"DESPLEGAR vuelta {vuelta + 1}: {abiertos} flechitas abiertas")
            if not abiertos:
                break
            self.dormir(0.4)
        self.quietud(5)
        self.capturar(base, camino, prof, base, texto_enlace)   # ya con los submenús a la vista (más enlaces)
        items = self.js_json("window.__ex.items()") or []
        self.anotar(f"PANTALLA {base} camino={camino}: {len(items)} elementos "
                    f"({sum(1 for i in items if i['js'])} con clic de JavaScript, "
                    f"{sum(1 for i in items if not i['js'])} con dirección)")
        if not camino and not self.menu_volcado:
            self.menu_volcado = True
            self.anotar("TEXTO VISIBLE: " + str(self.js("(document.body ? document.body.innerText : '').slice(0, 1200)")).replace("\n", " | "))
            self.anotar("ELEMENTOS: " + "; ".join(f"[{'JS' if i['js'] else 'URL'}{'/nav' if i['nav'] else ''}] {i['k']}" for i in items[:80]))
            self.anotar("MENU HTML: " + str(self.js("window.__ex.menu()")))
        for it in items:
            if self.parar() or clics[0] >= MAX_CLICS_PAGINA:
                break
            if not it["js"]:
                continue
            vez = it["k"] if it["nav"] else f"{web.normalizar(base)}|{it['k']}"
            if vez in self.visitados:
                continue
            self.visitados.add(vez)
            clics[0] += 1
            self.avisar(self.estados, self.aj.max_paginas, "clic en: " + it["k"])
            self.pausa()
            antes = web.normalizar(str(self.js("location.href") or ""))
            if not self.clic_k(it["k"]):
                self.anotar(f"CLIC no encontró: {it['k']}")
                continue
            self.quietud()
            despues = web.normalizar(str(self.js("location.href") or ""))
            self.anotar(f"CLIC {it['k']}: dirección {'cambió a ' + despues if despues != antes else 'igual'}")
            if despues and not web.mismo_sitio(despues, self.aj.inicio, self.aj.subdominios):
                self.anotar(f"SALIÓ DEL SITIO con ese clic ({despues}): se vuelve")
                if not self.abrir_camino(base, camino):
                    return
                continue
            if self.con_sesion and self.sesion_perdida():            # el sitio sacó la sesión con ese clic
                self.anotar(f"SESIÓN PERDIDA con el clic en {it['k']}")
                if not (self.reentrar() and self.abrir_camino(base, camino)):
                    self.idx.agregar(f"{base}#menu={' / '.join(camino + [it['k']])}", prof + 1, base, it["k"])
                    self.idx.marcar(f"{base}#menu={' / '.join(camino + [it['k']])}", "error",
                                    nota="El sitio pidió iniciar sesión otra vez y no se pudo entrar de nuevo.")
                    return
                continue
            self.explorar_estado(base, camino + [it["k"]], prof, it["k"], clics)
            if self.parar():
                return
            if not self.abrir_camino(base, camino):              # volver a la pantalla de antes
                return

    def cerrar(self) -> None:
        """Suelta el navegador (sus procesos hijos terminan con él)."""
        self._cerrado = True
        self.quitar_vista()
        try:
            self.page.loadFinished.disconnect()
        except (RuntimeError, TypeError):
            pass
        for p in self._capturas:
            p.deleteLater()
        self._capturas.clear()
        self.page.deleteLater()
        self.perfil.deleteLater()
        self.dormir(0.2)


def explorar_navegador(aj: nucleo.Ajustes, t=None, continuar: bool = True, pedir_manual=None) -> dict:
    """Se llama desde la ventana (hilo principal)."""
    return ExploradorNavegador(aj, t, pedir_manual).correr(continuar)
