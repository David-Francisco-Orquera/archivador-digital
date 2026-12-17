"""Recorrido en SmartGob: entra, abre Reportes y baja el «REPORTE DE AUXILIARES DE EGRESOS POR CERTIFICACIONES Y
POR COMPROMISOS» en Excel, un archivo por año (período), con las partidas de Presupuesto Participativo.

Cómo trabaja (todo a la vista de David, en Brave/Chrome/Edge con un perfil propio de MatrizPP):
  1. Abre SmartGob. Si pide usuario y clave, pone los que David guardó en el programa (cifrados con Windows,
     solo en su PC). Si no hay guardados o no puede, David entra a mano en esa ventana y el programa sigue solo.
  2. Va a Reportes financieros (por el menú; la dirección que encuentra la recuerda para la próxima vez). Solo la
     da por buena si su lista «Tipo de Reporte» trae el reporte de auxiliares de egresos (la página de solo
     «Reportes» no sirve). Si no la encuentra, le pide a David que la abra a mano y sigue.
  3. Llena en este orden (como lo hace David): tipo de reporte (el de auxiliares de egresos por certificaciones y
     compromisos), período, presupuesto de egresos, función «servicios comunales», programa «obras públicas» y las
     partidas que dicen «PRESUPUESTO PARTICIPATIVO», de 5 en 5. Pulsa «Generar Informe» y «Generar Reporte(EXCEL)».
  4. Guarda el Excel en Documentos\\MatrizPP\\SmartGob como «Auxiliares egresos PP <año>.xlsx».

SOLO LEE: nunca pulsa Guardar, Enviar, Aprobar, Firmar, Eliminar ni nada que cambie algo en SmartGob.
Las peticiones que hace el sitio se anotan (sin claves ni sesiones) en SmartGob\\bitacora.json para mejorar el
recorrido después.
"""
from __future__ import annotations

import json
import re
import shutil
import time
from pathlib import Path

from piezas import cdp, credenciales, rutas

SITIO = "smartgob.ibarra.gob.ec"
INICIO = "https://smartgob.ibarra.gob.ec/planificacion/procesos/bienvenida"
REPORTE = "REPORTE DE AUXILIARES DE EGRESOS POR CERTIFICACIONES Y COMPROMISOS"
# El nombre exacto cambia un poco (certificación/certificaciones, «y por compromisos»...): se reconoce por palabras.
PALABRAS_REPORTE = ("AUXILIAR", "EGRESO", "CERTIFICACION", "COMPROMISO")
# Orden que dio David (16/12): tipo de reporte, período, presupuesto de egresos, función «servicios comunales»,
# programa «obras públicas» y las partidas de 5 en 5.
AJUSTES = {"funcion": "SERVICIOS COMUNALES", "programa": "OBRAS PUBLICAS", "partidas": "PRESUPUESTO PARTICIPATIVO",
           "presupuesto": "EGRESOS"}
OTROS = {"funcion": ["SERVICIOS COMUNALES", "F211", "211"], "programa": ["OBRAS PUBLICAS", "312"]}
TITULOS = {"periodo": ["Período:", "Periodo"], "presupuesto": ["Presupuesto de:", "Presupuesto"],
           "funcion": ["Función:", "Funcion"], "programa": ["Programas", "Programa:", "Programa"],
           "partidas": ["Partidas", "Partida:", "Partida"]}


def es_el_reporte(texto: str) -> bool:
    t = _n(texto)
    return all(k in t for k in PALABRAS_REPORTE)
ESPERA_ENTRADA = 600          # segundos que se espera a que David entre a mano
ESPERA_DESCARGA = 240
POR_VEZ = 5                    # SmartGob deja elegir hasta 5 partidas por reporte
# Opciones del menú que se prueban, en este orden («FINANCIER» = cualquier opción que diga financiero/a).
# David (16/12): la buena es la de Reportes financieros, no la de solo «Reportes».
DESTINOS = ["REPORTES PRESUPUESTO", "FINANCIER"]
URL_GUARDADA = "url_reportes_financieros"
# La página buena (captura de David 16/12): menú ⋮ > Reportes > Reportes Presupuesto.
URL_REPORTES = "https://smartgob.ibarra.gob.ec/planificacion/procesos/presupuesto/reportePresupuesto"
TITULOS_TIPO = ["Tipo de Reporte:", "Tipo Reporte", "Reporte:", "#0", "#1", "#2"]   # la «url_reportes» de antes apuntaba a la página equivocada

# Ayudas en la página: buscar campos por su título, elegir opciones de listas (PrimeNG, select, ng-select).
JS = r"""
(function(){
 if (window.__mpp) return;
 var M = window.__mpp = {};
 M.n = function(s){ return String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/\s+/g,' ').trim().toUpperCase(); };
 M.vis = function(e){ if (!e || !e.getBoundingClientRect) return false; var r = e.getBoundingClientRect(), s = getComputedStyle(e);
   return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
 M.texto = function(e){ return M.n(e.innerText || e.textContent || e.value || ''); };
 M.clic = function(e){ try { e.scrollIntoView({block:'center'}); } catch(x){}
   ['pointerdown','mousedown','pointerup','mouseup','click'].forEach(function(t){
     e.dispatchEvent(new MouseEvent(t, {bubbles:true, cancelable:true, view:window})); }); return true; };
 var LISTAS = 'p-dropdown,.p-dropdown,p-multiselect,.p-multiselect,p-select,.p-select,select,ng-select,.ng-select,p-autocomplete,.p-autocomplete';
 var CTRL = 'p-autocomplete,.p-autocomplete,p-dropdown,.p-dropdown,p-multiselect,.p-multiselect,p-select,.p-select,select,ng-select,.ng-select,[role=combobox],input:not([type=hidden]):not([type=checkbox])';
 M.campo = function(titulo){
   if (titulo === '@tipo') {                         // el campo que ya dice «auxiliares de egresos»
     var xs = [].slice.call(document.querySelectorAll(LISTAS + ',input:not([type=hidden]):not([type=checkbox])')).filter(M.vis);
     for (var j = 0; j < xs.length; j++) { var v = M.n((xs[j].value || '') + ' ' + (xs[j].innerText || xs[j].textContent || ''));
       if (v.indexOf('AUXILIAR') >= 0 && v.indexOf('EGRESO') >= 0) return xs[j].closest(LISTAS) || xs[j]; }
     return null; }
   if (titulo === '@partidas') {                     // la única lista de marcar varias (multiselect) de la pantalla
     var ms = [].slice.call(document.querySelectorAll('p-multiselect,.p-multiselect')).filter(M.vis)
       .filter(function(e, i, a){ return !a.some(function(o){ return o !== e && o.contains(e); }); });
     return ms.length ? ms[ms.length-1] : M.campo('Partidas'); }
   if (String(titulo).charAt(0) === '#') {           // el n-ésimo campo de lista de la pantalla
     var ls = [].slice.call(document.querySelectorAll(LISTAS))
       .filter(M.vis).filter(function(e, i, a){ return !a.some(function(o){ return o !== e && o.contains(e); }); });
     return ls[parseInt(String(titulo).slice(1), 10)] || null; }
   var t = M.n(titulo).replace(/:$/,''), cands = [].slice.call(document.querySelectorAll('label,span,div,p,b,strong,h5,h6,td'))
     .filter(function(e){ if (!M.vis(e)) return false; var x = M.texto(e).replace(/[\s:*]+$/,'');
       return x.length < 60 && (x === t || (x.indexOf(t) === 0 && x.length <= t.length + 4)); });
   if (!cands.length) return null;
   var todos = [].slice.call(document.querySelectorAll(CTRL)).filter(M.vis);
   function despues(lab){
     for (var i = 0; i < todos.length; i++) {
       var c = todos[i];
       if (lab.compareDocumentPosition(c) & Node.DOCUMENT_POSITION_FOLLOWING && !lab.contains(c)) {
         var dentro = c.closest(LISTAS.replace(',select,', ','));
         return dentro || c; } }
     return null; }
   var r = despues(cands[cands.length-1]);          // como siempre (así llegaba hasta el formulario)
   if (r) return r;
   // Solo si así no aparece: el título no es el texto de adentro de una lista (la lista vacía de «Partidas»).
   var fuera = cands.filter(function(e){ return !e.closest(LISTAS) && !e.querySelector(LISTAS); });
   return fuera.length ? despues(fuera[fuera.length-1]) : null; };
 M.valor = function(titulo){ var c = M.campo(titulo); if (!c) return null;
   if (c.tagName === 'SELECT') return M.n(c.options[c.selectedIndex] ? c.options[c.selectedIndex].text : '');
   if (c.tagName === 'INPUT') return M.n(c.value);
   var l = c.querySelector('.p-dropdown-label,.p-multiselect-label,.p-select-label,.ng-value-label,input'); return M.texto(l || c); };
 M.abrir = function(titulo){ var c = M.campo(titulo); if (!c) return 'sin campo';
   if (c.tagName === 'SELECT') return 'select';
   var inp = c.tagName === 'INPUT' ? c : c.querySelector('input:not([type=hidden])'); if (inp) { try { inp.focus(); } catch(x){} }
   var t = c.querySelector('.p-dropdown-trigger,.p-multiselect-trigger,.p-select-dropdown,.ng-arrow-wrapper') || c; M.clic(t); return 'ok'; };
 M.panel = function(){ var p = [].slice.call(document.querySelectorAll(
   '.p-dropdown-panel,.p-multiselect-panel,.p-select-overlay,.p-overlay,.ng-dropdown-panel,.cdk-overlay-pane,[role=listbox]')).filter(M.vis);
   return p.length ? p[p.length-1] : null; };
 M.filtrar = function(texto){ var p = M.panel(), i = p && p.querySelector('input[type=text],input:not([type])');
   if (!i) { i = document.activeElement; if (!i || i.tagName !== 'INPUT') return false; }
   var set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; set.call(i, texto);
   ['input','keyup','change'].forEach(function(t){ i.dispatchEvent(new Event(t, {bubbles:true})); }); return true; };
 M.opciones = function(){ var p = M.panel() || document;
   return [].slice.call(p.querySelectorAll('li[role=option],.p-dropdown-item,.p-multiselect-item,.p-select-option,.ng-option,[role=option]'))
     .filter(M.vis).map(function(e, i){ e.setAttribute('data-mpp', i);
       var cb = e.querySelector('.p-checkbox-box,.p-checkbox,input[type=checkbox]');
       var m = e.getAttribute('aria-selected') === 'true' || e.classList.contains('p-highlight') ||
         !!(cb && (cb.classList.contains('p-highlight') || cb.classList.contains('p-checkbox-checked') || cb.checked ||
           (cb.closest('.p-checkbox') && cb.closest('.p-checkbox').classList.contains('p-checkbox-checked'))));
       return {i: i, texto: M.texto(e), marcado: m}; }); };
 M.clicOpcion = function(i){ var e = document.querySelector('[data-mpp="'+i+'"]'); return e ? M.clic(e) : false; };
 M.elegirSelect = function(titulo, texto){ var c = M.campo(titulo); if (!c || c.tagName !== 'SELECT') return false;
   var t = M.n(texto); for (var k = 0; k < c.options.length; k++) { if (M.n(c.options[k].text).indexOf(t) >= 0) {
     c.selectedIndex = k; c.dispatchEvent(new Event('change', {bubbles:true})); return true; } } return false; };
 M.boton = function(texto){ var t = M.n(texto);
   var b = [].slice.call(document.querySelectorAll('button,a,[role=button],.p-button,input[type=button]')).filter(function(e){
     return M.vis(e) && M.texto(e).replace(/\s/g,'').indexOf(t.replace(/\s/g,'')) >= 0; });
   return b.length ? M.clic(b[0]) : false; };
 M.hay = function(texto){ var t = M.n(texto); return M.n(document.body ? document.body.innerText : '').indexOf(t) >= 0; };
 M.clave = function(){ return [].slice.call(document.querySelectorAll('input[type=password]')).filter(M.vis).length > 0; };
 M.entrar = function(u, c){
   var pw = [].slice.call(document.querySelectorAll('input[type=password]')).filter(M.vis)[0]; if (!pw) return false;
   var us = [].slice.call(document.querySelectorAll('input[type=text],input[type=email],input:not([type])')).filter(function(e){
     return M.vis(e) && (e.compareDocumentPosition(pw) & Node.DOCUMENT_POSITION_FOLLOWING); });
   var set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
   function poner(e, v){ e.focus(); set.call(e, v); ['input','change','blur'].forEach(function(t){ e.dispatchEvent(new Event(t, {bubbles:true})); }); }
   if (us.length) poner(us[us.length-1], u); poner(pw, c);
   var f = pw.closest('form'), b = [].slice.call((f || document).querySelectorAll('button,input[type=submit],.p-button')).filter(function(e){
     return M.vis(e) && /INGRES|INICIAR|ENTRAR|ACCEDER|LOGIN/.test(M.texto(e)); })[0];
   if (b) M.clic(b); else if (f) f.requestSubmit ? f.requestSubmit() : f.submit(); return true; };
 M.menu = function(destinos, probados){
   var c = [].slice.call(document.querySelectorAll('a,li,span,div')).filter(function(x){
     return M.vis(x) && !x.querySelector('a,li') && x.getBoundingClientRect().left > 60 && M.texto(x).length < 40; });
   for (var k = 0; k < destinos.length; k++) { var d = destinos[k];
     var e = c.filter(function(x){ var t = M.texto(x);
       return probados.indexOf(t) < 0 && (d === 'FINANCIER' ? t.indexOf('FINANCIER') >= 0 : t === d); });
     if (e.length) { var el = e[e.length-1]; M.clic(el); return M.texto(el); } }
   return ''; };
 M.cartel = function(texto){ var d = document.getElementById('__mpp_cartel');
   if (!texto) { if (d) d.remove(); return; }
   if (!d) { d = document.createElement('div'); d.id = '__mpp_cartel';
     d.style.cssText = 'position:fixed;left:0;right:0;bottom:0;z-index:2147483647;background:#0b5394;color:#fff;font:16px sans-serif;padding:12px 18px;box-shadow:0 -2px 8px #0005';
     (document.body || document.documentElement).appendChild(d); }
   d.textContent = 'MatrizPP: ' + texto; };
})();
"""

def carpeta() -> Path:
    c = rutas.carpeta_trabajo() / "SmartGob"
    c.mkdir(parents=True, exist_ok=True)
    return c


def _ajustes_ruta() -> Path:
    return rutas.carpeta_datos() / "smartgob.json"


def leer_ajustes() -> dict:
    d = dict(AJUSTES)
    try:
        d.update(json.loads(_ajustes_ruta().read_text(encoding="utf-8")))
    except (OSError, ValueError):
        pass
    return d


def guardar_ajustes(d: dict) -> None:
    _ajustes_ruta().write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")


def _limpiar_post(texto: str) -> str:
    """Quita claves, tokens y sesiones de lo que se anota en la bitácora."""
    t = (texto or "")[:3000]
    return re.sub(r'(?i)("?(?:pass\w*|clave|contrase\w*|token|auth\w*|session\w*|jwt|cookie)"?\s*[:=]\s*)("[^"]*"|[^&,}\s]*)',
                  r"\1***", t)


class Recorrido:
    def __init__(self, t=None, aviso=None, nav_preferido: str = ""):
        self.t = t
        self.aviso = aviso or (lambda texto: None)
        self.aj = leer_ajustes()
        self.dir = carpeta()
        self.bajadas = self.dir / "bajando"
        self.nav = cdp.Navegador(rutas.carpeta_local() / "perfil_smartgob", self.bajadas, nav_preferido)
        self.tab: cdp.Pestana | None = None
        self.bitacora: list[dict] = []
        self.respuestas: dict[str, dict] = {}
        self.ya_entre = False
        self.t_tipo = "Tipo de Reporte:"

    # ------------------------------------------------------------ utilidades
    def parado(self) -> bool:
        return bool(self.t is not None and getattr(self.t, "parar", False))

    def decir(self, texto: str, i: int = 0, n: int = 0) -> None:
        self.aviso(texto)
        if self.t is not None:
            self.t.avisar(i, n or 1, texto)
        self.js(f"window.__mpp && window.__mpp.cartel({json.dumps(texto)})")

    def dormir(self, s: float) -> None:
        fin = time.monotonic() + s
        while time.monotonic() < fin and not self.parado():
            try:
                self.tab.bombear(0.05)
            except (cdp.CDPError, OSError):
                time.sleep(0.05)
            self._eventos()

    def _eventos(self) -> None:
        ev, self.tab.eventos[:] = list(self.tab.eventos), []
        for e in ev:
            m, p = e.get("method"), e.get("params", {})
            if m == "Network.requestWillBeSent" and p.get("type") in ("XHR", "Fetch", "Document", "Other"):
                r = p.get("request", {})
                self.bitacora.append({"url": r.get("url", "")[:400], "metodo": r.get("method"),
                                      "datos": _limpiar_post(r.get("postData", "")), "id": p.get("requestId")})
            elif m == "Network.responseReceived":
                r = p.get("response", {})
                self.respuestas[p.get("requestId")] = {"url": r.get("url", ""), "tipo": r.get("mimeType", ""),
                                                       "nombre": (r.get("headers") or {}).get("content-disposition", "")
                                                       or (r.get("headers") or {}).get("Content-Disposition", "")}

    def js(self, codigo: str, espera: float = 15):
        if self.tab is None:
            return None
        try:
            v = self.tab.evaluar(JS + ";" + codigo, espera)
        except (cdp.CDPError, OSError):
            return None
        return v

    def esperar(self, cond: str, segundos: float, paso: float = 0.5) -> bool:
        fin = time.monotonic() + segundos
        while time.monotonic() < fin and not self.parado():
            if self.js(cond):
                return True
            self.dormir(paso)
        return False

    def ir(self, url: str) -> None:
        try:
            self.tab.llamar("Page.navigate", {"url": url}, 30)
        except cdp.CDPError:
            pass
        self.dormir(3)
        self.esperar("document.readyState === 'complete'", 40)
        self.dormir(1.5)

    # ------------------------------------------------------------ pasos
    def en_reportes(self) -> bool:
        if self.js("window.__mpp.clave()"):          # pantalla de usuario y clave: todavía no se entró
            return False
        if "REPORTEPRESUPUESTO" in (self.js("location.href") or "").upper() and self.js("window.__mpp.campo('#0') !== null"):
            return True
        return bool(self.js("window.__mpp.campo('Tipo de Reporte:') !== null || "
                            "window.__mpp.hay('Generar Reporte(EXCEL)')"))

    def entrar(self) -> None:
        """Deja la sesión abierta: con la clave guardada o esperando a que David entre a mano."""
        self.ir(INICIO)                              # siempre por la portada (así entraba bien en la 3.7)
        self.ya_entre = False
        fin = time.monotonic() + ESPERA_ENTRADA
        intento = False
        while time.monotonic() < fin and not self.parado():
            if self.js("window.__mpp.clave()"):
                if not intento and credenciales.tiene(SITIO):
                    intento = True
                    u, c = credenciales.leer(SITIO)
                    if c:
                        self.decir("Entrando a SmartGob con su usuario guardado...")
                        self.js(f"window.__mpp.entrar({json.dumps(u)}, {json.dumps(c)})")
                        self.dormir(6)
                        continue
                self.nav.al_frente()
                self.decir("Entre con su usuario y clave en esta ventana. Después el programa sigue solo.")
            elif self.js("window.__mpp.hay('Reportes') || window.__mpp.hay('Bandeja de tareas') || "
                         "window.__mpp.hay('Buenas')") and "/planificacion" in (self.js("location.href") or ""):
                self.ya_entre = True
                return
            elif "/planificacion" not in (self.js("location.href") or "") and not self.js("window.__mpp.clave()"):
                # portada con los módulos: entrar a Planificación
                if not self.js("window.__mpp.boton('Gestión de Planificación') || "
                               "(function(){var e=[].slice.call(document.querySelectorAll('div,a,span,p'))"
                               ".filter(function(x){return window.__mpp.vis(x) && window.__mpp.texto(x)"
                               ".indexOf('PLANIFICACION - PRESUPUESTO')>=0 && window.__mpp.texto(x).length<60;});"
                               "return e.length ? window.__mpp.clic(e[e.length-1]) : false;})()"):
                    self.js("window.__mpp.boton('Ingresar')")
                self.dormir(4)
                continue
            self.dormir(2)
        if not self.ya_entre:
            raise RuntimeError("No se pudo entrar a SmartGob (se esperó 10 minutos).")

    def opciones_de(self, titulo: str, filtro: str = "") -> list[str]:
        """Textos de las opciones de una lista (sin elegir nada)."""
        ops = self.js(f"(function(){{var c=window.__mpp.campo({json.dumps(titulo)}); if(!c||c.tagName!=='SELECT') return null;"
                      "return [].slice.call(c.options).map(function(o){return window.__mpp.n(o.text);});})()")
        if ops is not None:
            return list(ops)
        if self.js(f"window.__mpp.abrir({json.dumps(titulo)})") != "ok":
            return []
        self.dormir(1.2)
        if filtro:
            self.js(f"window.__mpp.filtrar({json.dumps(filtro)})")
            self.dormir(1.2)
        ops = [o["texto"] for o in (self.js("window.__mpp.opciones()") or [])]
        if filtro:
            self.js("window.__mpp.filtrar('')")
        self._cerrar_lista()
        return ops

    def titulo(self, clave: str, espera: float = 15) -> str:
        """El título con que aparece el campo en la pantalla (p. ej. «Programas» o «Programa:»)."""
        fin = time.monotonic() + espera
        while True:
            for t in TITULOS[clave]:
                if self.js(f"window.__mpp.campo({json.dumps(t)}) !== null"):
                    return t
            if time.monotonic() >= fin or self.parado():
                return TITULOS[clave][0]
            self.dormir(0.7)

    def es_la_pantalla(self) -> bool:
        """True si es la pantalla de Reportes (la de adentro, con «Generar Reporte(EXCEL)» y «Partidas»)."""
        if not self.en_reportes():
            return False
        self._cerrar_menu()
        if self.js("window.__mpp.hay('Generar Reporte(EXCEL)') && (window.__mpp.campo('Tipo de Reporte:') !== null"
                   " || window.__mpp.campo('@tipo') !== null)"):
            if self.js("window.__mpp.campo('@tipo') !== null"):
                self.t_tipo = "@tipo"
            return True
        self._cerrar_lista()                  # por si quedó abierto el menú o una lista
        self.esperar("window.__mpp.campo('#0') !== null", 10)
        for t in [self.t_tipo] + [x for x in TITULOS_TIPO if x != self.t_tipo]:
            if self.js(f"window.__mpp.campo({json.dumps(t)}) === null"):
                continue
            if es_el_reporte(self.js(f"window.__mpp.valor({json.dumps(t)})") or "") or \
                    any(es_el_reporte(o) for o in self.opciones_de(t, "AUXILIAR")):
                self.t_tipo = t
                return True
        return False

    def elegir_alguno(self, titulo: str, textos: list[str]) -> str:
        """Elige la primera opción que contiene alguno de los textos (en ese orden)."""
        ops = self.opciones_de(titulo)
        for t in textos:
            o = next((o for o in ops if _n(t) in o), None)
            if o:
                self.elegir(titulo, o)
                return o
        for t in textos:                      # lista que se llena al escribir: se prueba con el filtro
            try:
                return self.elegir(titulo, t)[0]
            except RuntimeError:
                continue
        raise RuntimeError(f"En «{titulo}» no encontré {' ni '.join('«' + t + '»' for t in textos)}.")

    def abrir_reportes(self) -> None:
        if self.es_la_pantalla():
            return
        for url in dict.fromkeys([self.aj.get(URL_GUARDADA) or URL_REPORTES, URL_REPORTES]):
            self.decir("Abriendo Reportes Presupuesto...")
            self.ir(url)
            if self.js("window.__mpp.clave()"):      # la sesión se cerró: entrar otra vez y volver
                self.entrar()
                self.ir(url)
            if self.esperar("window.__mpp.campo('#0') !== null", 20) and self.es_la_pantalla():
                self._recordar_reportes()
                return
        self.decir("Buscando Reportes financieros en el menú...")
        probados: list[str] = []
        for _ronda in range(3):
            # El menú está detrás de los íconos de la izquierda: se prueban uno por uno (solo abren menús).
            iconos = self.js("""(function(){var r=[];[].slice.call(document.querySelectorAll('a,button,li,div,span,i'))
              .filter(function(e){var b=e.getBoundingClientRect(); return window.__mpp.vis(e) && b.left<80 && b.top>60
              && b.width<70 && b.height<70 && b.width>10;}).forEach(function(e,i){e.setAttribute('data-mppi',i); r.push(i);});
              return r;})()""") or []
            for i in [None] + list(iconos)[:12]:
                if i is not None:
                    self.js(f"(function(){{var e=document.querySelector('[data-mppi=\"{i}\"]'); "
                            "return e ? window.__mpp.clic(e) : false;})()")
                    self.dormir(1.2)
                for _ in range(4):
                    antes = self.js("location.href") or ""
                    txt = self.js(f"window.__mpp.menu({json.dumps(DESTINOS)}, {json.dumps(probados)})")
                    if not txt:
                        break
                    self.dormir(2.5)
                    if self.esperar("window.__mpp.campo('#0') !== null", 4) and self.es_la_pantalla():
                        self._recordar_reportes()
                        return
                    if (self.js("location.href") or "") != antes or self.en_reportes():
                        probados.append(txt)          # abrió una página que no es la buena: no se vuelve a probar
                        break                         # el menú se cerró; se vuelve a abrir con el ícono
        self.esperar_a_mano()
        self._recordar_reportes()

    def esperar_a_mano(self) -> None:
        """David abre Reportes financieros en la ventana; el programa sigue solo cuando aparece."""
        self.nav.al_frente()
        self.decir("No reconocí la pantalla del reporte. Abra usted menú ⋮ > Reportes > Reportes Presupuesto "
                   "en esta ventana. El programa sigue solo cuando aparezca.")
        fin = time.monotonic() + ESPERA_ENTRADA
        mala = ""
        while time.monotonic() < fin and not self.parado():
            url = self.js("location.href") or ""
            if self.js("window.__mpp.clave()"):
                self.decir("Entre con su usuario y clave en esta ventana. Después el programa sigue solo.")
            elif url != mala and self.en_reportes():
                self.dormir(1.5)
                if self.es_la_pantalla():
                    return
                mala = url
                self.nav.al_frente()
                self.decir("Esta pantalla no tiene el reporte de auxiliares de egresos. "
                           "Abra Reportes Presupuesto, por favor; el programa sigue solo.")
            self.dormir(2)
        raise RuntimeError("No apareció la pantalla de Reportes financieros de SmartGob.")

    def _recordar_reportes(self) -> None:
        url = self.js("location.href") or ""
        if "bienvenida" not in url and SITIO in url:
            self.aj[URL_GUARDADA] = url
            self.aj.pop("url_reportes", None)
            guardar_ajustes(self.aj)

    def elegir(self, titulo: str, texto: str, varios: bool = False, forzar: bool = False) -> list[str]:
        """Elige en la lista que está debajo de `titulo` la(s) opción(es) que contienen `texto`.
        forzar: hace clic en la opción aunque ya se vea elegida (SmartGob solo muestra los campos siguientes
        después del clic)."""
        t = _n(texto)
        if self.js(f"window.__mpp.elegirSelect({json.dumps(titulo)}, {json.dumps(texto)})"):
            self.dormir(1.5)
            return [t]
        if not varios and not forzar and t and t in (self.js(f"window.__mpp.valor({json.dumps(titulo)})") or ""):
            return [t]
        r = self.js(f"window.__mpp.abrir({json.dumps(titulo)})")
        if r != "ok":
            raise RuntimeError(f"No encontré la lista «{titulo}» en Reportes de SmartGob.")
        self.dormir(1.2)
        self.js(f"window.__mpp.filtrar({json.dumps(texto)})")
        self.dormir(1.5)
        elegidas = []
        for _ in range(3):
            ops = self.js("window.__mpp.opciones()") or []
            buenas = [o for o in ops if t in o["texto"]]
            if not varios:
                exacta = [o for o in buenas if o["texto"] == t] or buenas
                if exacta:
                    self.js(f"window.__mpp.clicOpcion({exacta[0]['i']})")
                    self.dormir(1.5)
                    return [exacta[0]["texto"]]
            else:
                for o in buenas:
                    if not o["marcado"]:
                        self.js(f"window.__mpp.clicOpcion({o['i']})")
                        self.dormir(0.25)
                ops = self.js("window.__mpp.opciones()") or []
                elegidas = [o["texto"] for o in ops if t in o["texto"] and o["marcado"]]
                if buenas and len(elegidas) >= len(buenas):
                    break
            self.dormir(1.5)
        self._cerrar_lista()
        if not elegidas:
            raise RuntimeError(f"En «{titulo}» no encontré «{texto}».")
        return elegidas

    def _cerrar_menu(self) -> None:
        """Cierra el menú de la izquierda si quedó abierto (clic en un espacio vacío de la pantalla)."""
        self.js("""(function(){var M=window.__mpp; var m=[].slice.call(document.querySelectorAll('a,li,span,div'))
          .filter(function(x){return M.vis(x) && /^(INICIAR SOLICITUD|MANTENIMIENTOS|BANDEJA DE TAREAS)$/.test(M.texto(x));});
          if(!m.length) return false; var e=document.elementFromPoint(Math.max(window.innerWidth-40,400),
          Math.min(window.innerHeight-20,700)) || document.body; M.clic(e); return true;})()""")

    def _cerrar_lista(self) -> None:
        for tipo in ("keyDown", "keyUp"):
            try:
                self.tab.llamar("Input.dispatchKeyEvent", {"type": tipo, "key": "Escape", "code": "Escape",
                                                           "windowsVirtualKeyCode": 27})
            except cdp.CDPError:
                pass
        self.dormir(0.8)

    def periodos(self) -> list[str]:
        self.js(f"window.__mpp.abrir({json.dumps(self.titulo('periodo', 5))})")
        self.dormir(1.2)
        ops = [o["texto"] for o in (self.js("window.__mpp.opciones()") or []) if re.fullmatch(r"20\d\d", o["texto"])]
        self._cerrar_lista()
        return sorted(set(ops))

    def lista_partidas(self) -> list[str]:
        """Todas las partidas de la lista que tienen el texto de los ajustes (p. ej. PRESUPUESTO PARTICIPATIVO)."""
        t = _n(self.aj["partidas"])
        if self.js(f"window.__mpp.abrir({json.dumps('@partidas')})") != "ok":
            raise RuntimeError("No encontré la lista «Partidas» en Reportes de SmartGob.")
        self.dormir(1.2)
        self.js(f"window.__mpp.filtrar({json.dumps(self.aj['partidas'])})")
        self.dormir(1.5)
        vistas: list[str] = []
        for _ in range(40):                       # listas largas: se baja con la rueda hasta que no salgan nuevas
            nuevas = [o["texto"] for o in (self.js("window.__mpp.opciones()") or [])
                      if t in o["texto"] and o["texto"] not in vistas]
            if not nuevas:
                break
            vistas += nuevas
            self._bajar_lista()
            self.dormir(0.8)
        self.js("window.__mpp.filtrar('')")
        self._cerrar_lista()
        if not vistas:
            raise RuntimeError(f"En «Partidas» no encontré «{self.aj['partidas']}».")
        return vistas

    def _bajar_lista(self) -> None:
        self.js("(function(){var p=window.__mpp.panel(); if(!p) return; var w=p.querySelector("
                "'.p-multiselect-items-wrapper,.p-virtualscroller,.ng-dropdown-panel-items,[role=listbox]')||p;"
                "w.scrollTop=w.scrollTop+w.clientHeight;})()")

    def _subir_lista(self) -> None:
        self.js("(function(){var p=window.__mpp.panel(); if(!p) return; var w=p.querySelector("
                "'.p-multiselect-items-wrapper,.p-virtualscroller,.ng-dropdown-panel-items,[role=listbox]')||p;"
                "w.scrollTop=0;})()")

    def marcar_partidas(self, grupo: list[str]) -> list[str]:
        """Deja marcadas SOLO las partidas del grupo. SmartGob deja elegir hasta 5 a la vez, así que primero se
        quitan las del grupo anterior y después se marcan las nuevas, una por una con el buscador de la lista."""
        if self.js(f"window.__mpp.abrir({json.dumps('@partidas')})") != "ok":
            raise RuntimeError("No encontré la lista «Partidas» en Reportes de SmartGob.")
        self.dormir(1.2)
        quiero = set(grupo)
        marcadas: list[str] = []
        for _ in range(3):
            # 1) quitar las que sobran (sin filtro, recorriendo toda la lista)
            self.js("window.__mpp.filtrar('')")
            self.dormir(1.0)
            self._subir_lista()
            vistos = set()
            for _vuelta in range(40):
                ops = self.js("window.__mpp.opciones()") or []
                nuevos = [o for o in ops if o["texto"] not in vistos]
                if not nuevos:
                    break
                for o in nuevos:
                    vistos.add(o["texto"])
                    if o["marcado"] and o["texto"] not in quiero:
                        self.js(f"window.__mpp.clicOpcion({o['i']})")
                        self.dormir(0.4)
                self._bajar_lista()
                self.dormir(0.6)
            # 2) marcar las del grupo, cada una buscándola por su nombre
            marcadas = []
            for nombre in grupo:
                self.js(f"window.__mpp.filtrar({json.dumps(nombre)})")
                self.dormir(0.9)
                o = next((o for o in (self.js("window.__mpp.opciones()") or []) if o["texto"] == nombre), None)
                if o and not o["marcado"]:
                    self.js(f"window.__mpp.clicOpcion({o['i']})")
                    self.dormir(0.6)
                    o = next((x for x in (self.js("window.__mpp.opciones()") or []) if x["texto"] == nombre), o)
                if o and o["marcado"]:
                    marcadas.append(nombre)
            if len(marcadas) == len(grupo):
                break
        self.js("window.__mpp.filtrar('')")
        self._cerrar_lista()
        return marcadas

    def llenar(self, anio: str) -> None:
        aj = self.aj
        self._cerrar_menu()
        self.decir(f"Año {anio}: eligiendo el tipo de reporte...")
        # Siempre con clic, aunque ya se vea elegido: los demás campos aparecen recién después del clic.
        hecho = False
        for t in dict.fromkeys(["Tipo de Reporte:", self.t_tipo] + TITULOS_TIPO + ["@tipo"]):
            if self.js(f"window.__mpp.campo({json.dumps(t)}) === null"):
                continue
            ops = self.opciones_de(t) or []
            tipo = next((o for o in ops if es_el_reporte(o)), None) or \
                next((o for o in self.opciones_de(t, "AUXILIAR") if es_el_reporte(o)), None)
            if tipo:
                self.elegir(t, tipo, forzar=True)
                self.t_tipo = t
                hecho = True
                break
        if not hecho:
            raise RuntimeError("En «Tipo de Reporte» no encontré el reporte de auxiliares de egresos.")
        self.titulo("periodo", 20)                                # espera a que aparezca el período
        self.decir(f"Año {anio}: período, presupuesto de egresos, función y programa...")
        self.elegir(self.titulo("periodo"), anio)
        self.elegir(self.titulo("presupuesto"), aj["presupuesto"])

        def con_otros(clave):
            return list(dict.fromkeys([aj[clave]] + OTROS[clave]))
        self.elegir_alguno(self.titulo("funcion"), con_otros("funcion"))
        self.elegir_alguno(self.titulo("programa"), con_otros("programa"))
        self.dormir(2)

    def bajar(self, anio: str, i: int, n: int) -> tuple[list[Path], list[str]]:
        """Baja el reporte del año en partes de 5 partidas. Devuelve (archivos que sirven, problemas)."""
        self.decir(f"Año {anio}: llenando el reporte...", i, n)
        self.llenar(anio)
        self.decir(f"Año {anio}: buscando las partidas de presupuesto participativo...", i, n)
        partidas = self.lista_partidas()
        self.decir(f"Año {anio}: {len(partidas)} partidas, se bajan de {POR_VEZ} en {POR_VEZ}.", i, n)
        grupos = [partidas[k:k + POR_VEZ] for k in range(0, len(partidas), POR_VEZ)]
        for viejo in self.dir.glob(f"Auxiliares egresos PP {anio}*"):     # lo de una bajada anterior del mismo año
            viejo.unlink(missing_ok=True)
        hechos, problemas = [], []
        for k, grupo in enumerate(grupos, 1):
            if self.parado():
                break
            etiqueta = f"Año {anio}, parte {k} de {len(grupos)}"
            try:
                if k > 1 and not self.js("window.__mpp.campo('@partidas') !== null"):
                    self.llenar(anio)                 # el formulario se borró al generar: se vuelve a llenar
                elegidas = self.marcar_partidas(grupo)
                if not elegidas:
                    problemas.append(f"{etiqueta}: no se pudieron marcar las partidas")
                    continue
                self.decir(f"{etiqueta}: {len(elegidas)} partidas. Generando...", i, n)
                antes = {p.name for p in self.bajadas.glob("*")}
                if not self.js("window.__mpp.boton('Generar Informe')"):
                    raise RuntimeError("No encontré el botón «Generar Informe».")
                self.esperar("window.__mpp.hay('DATOS A GENERAR') || window.__mpp.hay('formatos disponibles')", 120, 1)
                self.dormir(2)
                if not self.js("window.__mpp.boton('Generar Reporte(EXCEL)') || window.__mpp.boton('EXCEL')"):
                    raise RuntimeError("No encontré el botón «Generar Reporte(EXCEL)».")
                self.decir(f"{etiqueta}: esperando el Excel de SmartGob...", i, n)
                archivo = self._esperar_archivo(antes)
                if archivo is None:
                    problemas.append(f"{etiqueta}: SmartGob no entregó el Excel a tiempo")
                    continue
                destino = self.dir / f"Auxiliares egresos PP {anio} parte {k:02d}{archivo.suffix.lower()}"
                destino.unlink(missing_ok=True)
                shutil.move(str(archivo), destino)
                if sirve(destino):
                    hechos.append(destino)
                    destino.with_suffix(".txt").write_text("\n".join(elegidas), encoding="utf-8")
                else:                                   # vacío o no es el reporte: se borra y se sigue
                    destino.unlink(missing_ok=True)
                    problemas.append(f"{etiqueta}: el Excel vino vacío y se borró")
            except RuntimeError as e:
                problemas.append(f"{etiqueta}: {e}")
            self.dormir(1)
        return hechos, problemas

    def _esperar_archivo(self, antes: set) -> Path | None:
        fin = time.monotonic() + ESPERA_DESCARGA
        while time.monotonic() < fin and not self.parado():
            nuevos = [p for p in self.bajadas.glob("*") if p.name not in antes
                      and not p.name.endswith((".crdownload", ".tmp", ".part")) and p.stat().st_size > 0]
            if nuevos:
                self.dormir(1.5)
                return max(nuevos, key=lambda p: p.stat().st_mtime)
            self.dormir(1)
        # Plan B: el Excel llegó como respuesta del sitio pero el navegador no lo guardó.
        for rid, r in list(self.respuestas.items())[::-1]:
            if re.search(r"sheet|excel|octet", r.get("tipo", ""), re.I):
                try:
                    b = self.tab.llamar("Network.getResponseBody", {"requestId": rid}, 30)
                except cdp.CDPError:
                    continue
                import base64
                datos = base64.b64decode(b["body"]) if b.get("base64Encoded") else b.get("body", "").encode()
                p = self.bajadas / "reporte_smartgob.xlsx"
                p.write_bytes(datos)
                return p
        return None

    # ------------------------------------------------------------ todo junto
    def correr(self, anios: list[str] | None = None) -> dict:
        hechos, faltan = [], []
        try:
            self.tab = self.nav.abrir()
            self.tab.llamar("Page.addScriptToEvaluateOnNewDocument", {"source": "window.confirm=function(){return false};"})
            self.entrar()
            self.abrir_reportes()
            disponibles = self.periodos()
            lista = [a for a in (anios or disponibles) if not disponibles or a in disponibles] or disponibles
            for i, anio in enumerate(lista, 1):
                if self.parado():
                    break
                if i > 1:
                    self.abrir_reportes() if not self.es_la_pantalla() else self.js("window.__mpp.boton('Limpiar')")
                    self.dormir(2)
                try:
                    archivos, problemas = self.bajar(anio, i, len(lista))
                except RuntimeError as e:
                    faltan.append(f"{anio}: {e}")
                    self._guardar_pantalla()
                    self.decir(f"Año {anio}: {e} Sigo con el siguiente año.")
                    self.dormir(8)
                    continue
                hechos += archivos
                faltan += problemas
            self.decir("Listo. Ya puede cerrar esta ventana o dejarla: el programa la cierra solo.")
            self.dormir(2)
        except Exception as e:
            self._guardar_pantalla()
            self.decir(f"Se detuvo: {e} Esta ventana se cierra en 20 segundos.")
            self.dormir(20)
            raise
        finally:
            self._guardar_bitacora()
            self.nav.cerrar()
            shutil.rmtree(self.bajadas, ignore_errors=True)
        return {"archivos": hechos, "faltan": faltan, "carpeta": self.dir}

    def _guardar_pantalla(self) -> None:
        """Anota qué títulos y listas se ven en la pantalla (para corregir el recorrido). Sin claves."""
        datos = self.js("""(function(){var M=window.__mpp, r={url:location.href, titulos:[], listas:[]};
          [].slice.call(document.querySelectorAll('label,span,b,strong,h5,h6,td,p')).filter(M.vis).forEach(function(e){
            var t=M.texto(e); if(t && t.length<60 && !e.querySelector('label,span') && r.titulos.indexOf(t)<0) r.titulos.push(t);});
          for(var i=0;i<12;i++){var c=M.campo('#'+i); if(!c) break; r.listas.push(M.texto(c).slice(0,80));}
          r.titulos=r.titulos.slice(0,150); return r;})()""")
        if datos:
            try:
                (self.dir / "pantalla.json").write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
            except OSError:
                pass

    def _guardar_bitacora(self) -> None:
        try:
            (self.dir / "bitacora.json").write_text(json.dumps(
                {"pasos": self.bitacora[-400:], "respuestas": list(self.respuestas.values())[-200:]},
                ensure_ascii=False, indent=1), encoding="utf-8")
        except OSError:
            pass


def sirve(ruta: Path) -> bool:
    """True si el Excel es el reporte de auxiliares y trae al menos una certificación o un movimiento."""
    try:
        from . import pagos_smartgob as PS
        rep = PS.leer_reporte(ruta)
    except Exception:  # noqa: BLE001
        return False
    return bool(rep.compromisos or rep.totales)


def _n(s) -> str:
    import unicodedata
    t = unicodedata.normalize("NFD", str(s or ""))
    return re.sub(r"\s+", " ", "".join(c for c in t if unicodedata.category(c) != "Mn")).strip().upper()


def traer(t, anios: list[str] | None = None, aviso=None, nav_preferido: str = "") -> dict:
    """Para la ventana: abre el navegador, baja un Excel por año y devuelve {'archivos', 'faltan', 'carpeta'}."""
    return Recorrido(t, aviso, nav_preferido).correr(anios)
