"""Recorrido en SmartGob: entra, abre Reportes y baja el «REPORTE DE AUXILIARES DE EGRESOS POR CERTIFICACIONES Y
POR COMPROMISOS» en Excel, un archivo por año (período), con las partidas de Presupuesto Participativo.

Cómo trabaja (todo a la vista de David, en Brave/Chrome/Edge con un perfil propio de MatrizPP):
  1. Abre SmartGob. David entra a mano con su usuario y clave en esa ventana (nunca se guarda la clave) y el
     programa sigue solo. Si la sesión se cierra a la mitad, se detiene, le pide entrar otra vez y sigue.
  2. Va a Reportes financieros (por el menú; la dirección que encuentra la recuerda para la próxima vez). Solo la
     da por buena si su lista «Tipo de Reporte» trae el reporte de auxiliares de egresos (la página de solo
     «Reportes» no sirve). Si no la encuentra, le pide a David que la abra a mano y sigue.
  3. Llena en este orden (como lo hace David): tipo de reporte (el de auxiliares de egresos por certificaciones y
     compromisos), período, presupuesto de egresos, función «servicios comunales», programa «obras públicas» y las
     TODAS las partidas de la lista (David 17/12: no se sabe si todas dicen «presupuesto participativo»), de 5 en 5. Pulsa «Generar Informe» y «Generar Reporte(EXCEL)».
  4. Guarda el Excel en Documentos\\Matriz PP\\SmartGob como «Auxiliares egresos PP <año> parte NN.xlsx».
     Revisa cada Excel: que sea del año pedido, de las partidas pedidas y que esté entero (con sus totales). Si no,
     lo aparta y lo vuelve a pedir.
  5. «Actualizar SmartGob» (David 22/12): los años vivos (2025 en adelante) se bajan otra vez en una carpeta
     «actualizando <año>»; cuando el año está completo, los Excel de antes pasan a «anteriores» (no se borran) y se
     anota qué cambió. Si se corta, la próxima vez sigue donde se quedó. 2023 y 2024 salen de los PDF auxiliares.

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

from piezas import cdp, credenciales, rutas  # credenciales: solo para BORRAR la clave guardada antes

SITIO = "smartgob.ibarra.gob.ec"
INICIO = "https://smartgob.ibarra.gob.ec/planificacion/procesos/bienvenida"
REPORTE = "REPORTE DE AUXILIARES DE EGRESOS POR CERTIFICACIONES Y COMPROMISOS"
# El nombre exacto cambia un poco (certificación/certificaciones, «y por compromisos»...): se reconoce por palabras.
PALABRAS_REPORTE = ("AUXILIAR", "EGRESO", "CERTIFICACION", "COMPROMISO")
# Orden que dio David (16/12): tipo de reporte, período, presupuesto de egresos, función «servicios comunales»,
# programa «obras públicas» y las partidas de 5 en 5.
AJUSTES = {"funcion": "SERVICIOS COMUNALES", "programa": "OBRAS PUBLICAS", "partidas": "",   # "" = todas las partidas de la lista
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
URL_GUARDADA = "url_reportes_financieros"
# 3.47 (David 22/12: «que explore bien SmartGob y me dé más información financiera»). Visto en su SmartGob ese día:
# Reportes Presupuesto tiene 10 reportes y los de abajo piden solo tipo y período. Se bajan una vez por año; el año
# abierto se vuelve a bajar si el Excel tiene más de DIAS_FINANZAS días. (palabras del tipo, nombre del archivo)
OTROS_REPORTES = [("CEDULA PRESUPUESTARIA", "Cedula presupuestaria"),
                  ("REGISTROS DE COMPROMISOS", "Compromisos"),
                  ("CERTIFICACIONES PRESUPUESTARIA", "Certificaciones"),
                  ("REFORMAS AL PRESUPUESTO", "Reformas"),
                  ("DISPONIBILIDAD PRESUPUESTARIA", "Disponibilidad"),
                  ("ESTADO DE EJECUCION", "Estado de ejecucion")]
DIAS_FINANZAS = 7
# Consulta pública (Metabase) «Consulta Avances POA» que SmartGob enlaza: se baja directo, sin clics.
POA_METABASE = "/metabase/api/public/card/cc1fa126-29c4-458d-9c21-32f3ef5cfb5b/query/json"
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
 // SmartGob es PrimeFaces 11 (JSF): listas .ui-selectonemenu / .ui-selectcheckboxmenu con un <select> o casillas
 // escondidos adentro. Lo de PrimeNG (p-dropdown...) queda por si alguna pantalla lo usa.
 var PF = '.ui-selectonemenu,.ui-selectcheckboxmenu,.ui-selectmanymenu,.ui-autocomplete,.ui-selectonelistbox';
 M.PF = PF;
 var LISTAS = PF + ',p-dropdown,.p-dropdown,p-multiselect,.p-multiselect,p-select,.p-select,select,ng-select,.ng-select,p-autocomplete,.p-autocomplete';
 var CTRL = PF + ',p-autocomplete,.p-autocomplete,p-dropdown,.p-dropdown,p-multiselect,.p-multiselect,p-select,.p-select,select,ng-select,.ng-select,[role=combobox],input:not([type=hidden]):not([type=checkbox])';
 M.campo = function(titulo){
   if (titulo === '@tipo') {                         // el campo que ya dice «auxiliares de egresos»
     var xs = [].slice.call(document.querySelectorAll(LISTAS + ',input:not([type=hidden]):not([type=checkbox])')).filter(M.vis);
     for (var j = 0; j < xs.length; j++) { var v = M.n((xs[j].value || '') + ' ' + (xs[j].innerText || xs[j].textContent || ''));
       if (v.indexOf('AUXILIAR') >= 0 && v.indexOf('EGRESO') >= 0) return xs[j].closest(LISTAS) || xs[j]; }
     return null; }
   if (String(titulo).charAt(0) === '#') {           // el n-ésimo campo de lista de la pantalla
     var ls = [].slice.call(document.querySelectorAll(LISTAS))
       .filter(M.vis).filter(function(e, i, a){ return !a.some(function(o){ return o !== e && o.contains(e); }); });
     return ls[parseInt(String(titulo).slice(1), 10)] || null; }
   var t = M.n(titulo).replace(/:$/,''), cands = [].slice.call(document.querySelectorAll('label,span,div,p,b,strong,h5,h6,td'))
     .filter(function(e){ if (!M.vis(e)) return false; var x = M.texto(e).replace(/[\s:*]+$/,'');
       return x.length < 60 && (x === t || (x.indexOf(t) === 0 && x.length <= t.length + 4)); })
     // no vale el texto que se ve DENTRO de una lista (p. ej. la lista «Partidas» que muestra «Partidas» vacía)
     // ni el cuadro que ENVUELVE a una lista (en SmartGob el <div> de «Partidas» solo tiene la lista adentro)
     .filter(function(e){ return !e.closest(LISTAS + ',.ui-selectonemenu-panel,.ui-selectcheckboxmenu-panel') &&
       !e.querySelector(LISTAS); });
   if (!cands.length) return null;
   var lab = cands[cands.length-1];
   // La lista que está DESPUÉS del título (así lo hacía la 3.14, que sí llegaba a Función). El <label for> de
   // SmartGob no siempre apunta a su propia lista, por eso solo se usa si no hay ninguna después.
   var todos = [].slice.call(document.querySelectorAll(CTRL)).filter(M.vis);
   for (var i = 0; i < todos.length; i++) {
     var c = todos[i];
     if (lab.compareDocumentPosition(c) & Node.DOCUMENT_POSITION_FOLLOWING && !lab.contains(c)) {
       var dentro = c.closest(LISTAS.replace(',select,', ','));
       return dentro || c; } }
   var para = lab.getAttribute && lab.getAttribute('for');
   if (para) { var dst = document.getElementById(para.replace(/_(focus|input)$/, '')) || document.getElementById(para);
     if (dst) { var w0 = dst.closest(LISTAS.replace(',select,', ',')); if (w0) return w0; if (M.vis(dst)) return dst; } }
   return null; };
 M.valor = function(titulo){ var c = M.campo(titulo); if (!c) return null;
   if (c.tagName === 'SELECT') return M.n(c.options[c.selectedIndex] ? c.options[c.selectedIndex].text : '');
   if (c.tagName === 'INPUT') return M.n(c.value);
   var l = c.querySelector('.ui-selectonemenu-label,.ui-selectcheckboxmenu-label,.p-dropdown-label,.p-multiselect-label,.p-select-label,.ng-value-label,input'); return M.texto(l || c); };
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
   // si hay una ventanita abierta (p. ej. «DATOS A GENERAR») se usa el botón de ella, no el de la página de atrás
   var enDlg = b.filter(function(e){ var d = e.closest('.ui-dialog,[role=dialog],.p-dialog'); return d && M.vis(d); });
   if (enDlg.length) return M.clic(enDlg[enDlg.length-1]);
   return b.length ? M.clic(b[0]) : false; };
 M.hay = function(texto){ var t = M.n(texto); return M.n(document.body ? document.body.innerText : '').indexOf(t) >= 0; };
 M.clave = function(){ return [].slice.call(document.querySelectorAll('input[type=password]')).filter(M.vis).length > 0; };
 // ---- PrimeFaces: se lee el <select>/casillas escondidos y se elige con el propio widget (sin abrir listas)
 M.pfEl = function(titulo){ var c = M.campo(titulo); return c ? (c.closest(PF) || null) : null; };
 M.pfw = function(el){ if (!el || !el.id || !window.PrimeFaces) return null; var w = null;
   try { w = PrimeFaces.getWidgetById ? PrimeFaces.getWidgetById(el.id) : null; } catch(x){}
   if (!w && PrimeFaces.widgets) { for (var k in PrimeFaces.widgets) { var x = PrimeFaces.widgets[k];
     if (x && x.id === el.id) { w = x; break; } } }
   return w; };
 M.pfCasillas = function(el){ return [].slice.call(el.querySelectorAll('input[type=checkbox]')).filter(function(b){
   return !b.closest('.ui-selectcheckboxmenu-panel,.ui-selectcheckboxmenu-header,.ui-selectcheckboxmenu-multiple-container'); }); };
 M.pfCargar = function(titulo){ var el = M.pfEl(titulo), w = M.pfw(el); if (!w) return false;
   try { if (w.cfg && w.cfg.dynamic && !w.isDynamicLoaded) {
     if (w.dynamicPanelLoad) w.dynamicPanelLoad(); else if (w._renderPanel) w._renderPanel(); return true; } } catch(x){}
   return false; };
 M.pfOpciones = function(titulo){ var el = M.pfEl(titulo); if (!el) return null;
   var sel = el.querySelector('select');
   if (sel) return {multi: !!sel.multiple, ops: [].slice.call(sel.options).map(function(o, i){
     return {i: i, texto: M.n(o.text), marcado: !!o.selected && o.value !== ''}; })};
   var cbs = M.pfCasillas(el); if (!cbs.length) return null;
   return {multi: true, ops: cbs.map(function(b, i){ var l = b.nextElementSibling;
     if (!l || l.tagName !== 'LABEL') l = b.id ? el.querySelector('label[for="' + b.id.replace(/(["\\])/g, '\\$1') + '"]') : null;
     return {i: i, texto: M.n(l ? l.textContent : b.value), marcado: !!b.checked}; })}; };
 M.disparar = function(e){ if (window.jQuery) jQuery(e).trigger('change'); else e.dispatchEvent(new Event('change', {bubbles: true})); };
 M.pfElegir = function(titulo, i, forzar){ var el = M.pfEl(titulo); if (!el) return 'sin campo';
   var sel = el.querySelector('select'); if (!sel || sel.multiple || !sel.options[i]) return 'sin opcion';
   var antes = sel.value, w = M.pfw(el);
   if (w && w.selectItem) { try { if (!w.items || !w.items.length) w.callHandleMethod(null, null); } catch(x){}
     try { if (w.items && w.items.length > i) { w.selectItem(w.items.eq(i));
       if (sel.value === antes && forzar) w.triggerChange();
       return sel.selectedIndex === i ? 'pf' : 'no'; } } catch(x){} }
   sel.selectedIndex = i; if (sel.value !== antes || forzar) M.disparar(sel);
   var lab = el.querySelector('.ui-selectonemenu-label'); if (lab && lab.tagName !== 'INPUT') lab.textContent = sel.options[i].text;
   return 'select'; };
 M.pfMarcar = function(titulo, textos){ var el = M.pfEl(titulo); if (!el) return null;
   var quiero = textos.map(M.n), info = M.pfOpciones(titulo); if (!info) return null;
   var sel = el.querySelector('select'), w = M.pfw(el);
   if (sel) { info.ops.forEach(function(o){ sel.options[o.i].selected = quiero.indexOf(o.texto) >= 0; }); M.disparar(sel); }
   else { var cbs = M.pfCasillas(el);
     if (w && w.toggleItem) { try { if (w.isLoaded && !w.isLoaded()) w._renderPanel(); } catch(x){} }
     var usa = !!(w && w.toggleItem && w.items && w.items.length === cbs.length);
     // primero se quitan las que sobran (SmartGob deja solo 5 a la vez) y después se ponen las del grupo
     [false, true].forEach(function(poner){ info.ops.forEach(function(o){ var q = quiero.indexOf(o.texto) >= 0;
       if (q !== poner || cbs[o.i].checked === q) return;
       if (usa) w.toggleItem(w.items.eq(o.i).find('.ui-chkbox-box').first());
       else { cbs[o.i].checked = q; M.disparar(cbs[o.i]); } }); }); }
   return M.pfOpciones(titulo).ops.filter(function(o){ return o.marcado; }).map(function(o){ return o.texto; }); };
 M.ocupado = function(){
   try { if (window.PrimeFaces && PrimeFaces.ajax && PrimeFaces.ajax.Queue && !PrimeFaces.ajax.Queue.isEmpty()) return true; } catch(x){}
   try { if (window.jQuery && jQuery.active > 0) return true; } catch(x){}
   return document.readyState !== 'complete'; };
 M.enlace = function(parte){ var a = [].slice.call(document.querySelectorAll('a[href]')).filter(function(x){
   return (x.getAttribute('href') || '').toUpperCase().indexOf(parte.toUpperCase()) >= 0; })[0];
   return a ? a.href : ''; };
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
    if _n(d.get("partidas")) == "PRESUPUESTO PARTICIPATIVO":     # lo que guardaban las versiones hasta la 3.16
        d["partidas"] = ""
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

    def esperar_ajax(self, segundos: float = 40) -> None:
        """Espera a que SmartGob (PrimeFaces) termine de cargar lo que pidió el último cambio."""
        self.dormir(0.4)
        self.esperar("!window.__mpp.ocupado()", segundos, 0.3)
        self.dormir(0.6)

    def pf(self, titulo: str):
        """Opciones de una lista de PrimeFaces sin abrirla: {'multi', 'ops': [{i, texto, marcado}]} o None.
        Si la lista trae sus opciones recién al abrirla (carga «dinámica»), se le piden primero."""
        if self.js(f"window.__mpp.pfCargar({json.dumps(titulo)})"):
            self.esperar_ajax()
        return self.js(f"window.__mpp.pfOpciones({json.dumps(titulo)})")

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
        return bool(self.js("window.__mpp.campo('Tipo de Reporte:') !== null || "
                            "(location.href.toUpperCase().indexOf('REPORTEPRESUPUESTO') >= 0 && "
                            "window.__mpp.campo('#0') !== null)"))

    def entrar(self) -> None:
        """Deja la sesión abierta: David entra a mano en la ventana (David 22/12: su clave nunca se guarda)."""
        self.ir(INICIO)                              # siempre por la portada (así entraba bien en la 3.7)
        self.ya_entre = False
        fin = time.monotonic() + ESPERA_ENTRADA
        while time.monotonic() < fin and not self.parado():
            if self.js("window.__mpp.clave()"):
                self.nav.al_frente()
                self.decir("Entre con su usuario y clave en esta ventana. Después el programa sigue solo "
                           "(su clave no se guarda).")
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
        info = self.pf(titulo)
        if info:                                     # PrimeFaces: se leen sin abrir la lista
            return [o["texto"] for o in info["ops"] if not filtro or _n(filtro) in o["texto"]]
        ops = self.js(f"(function(){{var c=window.__mpp.campo({json.dumps(titulo)}); if(!c||c.tagName!=='SELECT') return null;"
                      "return [].slice.call(c.options).map(function(o){return window.__mpp.n(o.text);});})()")
        if ops is not None:
            return [o for o in ops if not filtro or _n(filtro) in o]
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
        """True si es Reportes Presupuesto: tiene la lista «Tipo de Reporte» con el reporte de auxiliares de egresos.
        Se mira lo que tiene la lista sin abrir nada (en PrimeFaces las opciones están en un <select> escondido)."""
        if not self.en_reportes():
            return False
        for t in dict.fromkeys(["Tipo de Reporte:", self.t_tipo] + TITULOS_TIPO):
            if self.js(f"window.__mpp.campo({json.dumps(t)}) === null"):
                continue
            if es_el_reporte(self.js(f"window.__mpp.valor({json.dumps(t)})") or "") or \
                    any(es_el_reporte(o) for o in self.opciones_de(t, "AUXILIAR")):
                self.t_tipo = t
                return True
        return False

    def titulo_espera(self, titulo: str, segundos: float = 15) -> None:
        """Espera a que el campo vuelva a estar (SmartGob lo dibuja de nuevo después de cada cambio)."""
        self.esperar(f"window.__mpp.campo({json.dumps(titulo)}) !== null", segundos)

    def elegir_alguno(self, titulo: str, textos: list[str]) -> str:
        """Elige la primera opción que contiene alguno de los textos (en ese orden). Si la lista todavía no trae
        esas opciones (SmartGob la está llenando), espera hasta 20 s."""
        fin = time.monotonic() + 20
        while True:
            ops = self.opciones_de(titulo)
            if any(_n(t) in o for t in textos for o in ops) or time.monotonic() >= fin or self.parado():
                break
            self.dormir(1)
        for t in textos:
            o = next((o for o in ops if _n(t) in o), None)
            if o:
                self.elegir(titulo, o, forzar=True)
                return o
        for t in textos:                      # lista que se llena al escribir: se prueba con el filtro
            try:
                return self.elegir(titulo, t)[0]
            except RuntimeError:
                continue
        raise RuntimeError(f"En «{titulo}» no encontré {' ni '.join('«' + t + '»' for t in textos)}.")

    def abrir_reportes(self) -> None:
        """Va directo a Reportes Presupuesto (la dirección de la captura de David). Ya no recorre los menús."""
        if self.es_la_pantalla():
            return
        espera = "window.__mpp.campo('Tipo de Reporte:') !== null || window.__mpp.campo('#0') !== null"
        urls = [self.aj.get(URL_GUARDADA) or URL_REPORTES, URL_REPORTES]
        for url in dict.fromkeys(urls):
            self.decir("Abriendo Reportes Presupuesto...")
            self.ir(url)
            if self.js("window.__mpp.clave()"):      # la sesión se cerró: entrar otra vez y volver
                self.entrar()
                self.ir(url)
            self.esperar(espera, 20)
            if self.es_la_pantalla():
                self._recordar_reportes()
                return
        # Si la dirección cambió, el enlace del menú (aunque esté escondido) dice cuál es: se va a ese, sin hacer clic.
        enlace = self.js("window.__mpp.enlace('reportePresupuesto')") or ""
        if enlace and enlace not in urls:
            self.ir(enlace)
            self.esperar(espera, 20)
            if self.es_la_pantalla():
                self._recordar_reportes()
                return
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
        info = self.pf(titulo)
        if info:                                     # PrimeFaces: se elige con el widget, sin abrir la lista
            buenas = [o for o in info["ops"] if t and t in o["texto"]]
            if not buenas:
                raise RuntimeError(f"En «{titulo}» no encontré «{texto}».")
            if info["multi"]:
                hechas = self.js(f"window.__mpp.pfMarcar({json.dumps(titulo)}, "
                                 f"{json.dumps([o['texto'] for o in buenas])})") or []
                self.esperar_ajax()
                return list(hechas)
            o = next((o for o in buenas if o["texto"] == t), buenas[0])
            if o["marcado"] and forzar:
                # SmartGob (JSF) solo reacciona si el valor CAMBIA: si ya estaba elegido (p. ej. 2026 o Egresos) se
                # pasa un momento a otra opción y se vuelve, así carga la lista siguiente (Función, Programas...).
                otra = next((x for x in info["ops"] if x["i"] != o["i"]), None)
                if otra is not None:
                    self.js(f"window.__mpp.pfElegir({json.dumps(titulo)}, {otra['i']}, false)")
                    self.esperar_ajax()
                    self.titulo_espera(titulo)
            if not o["marcado"] or forzar or varios:
                self.js(f"window.__mpp.pfElegir({json.dumps(titulo)}, {o['i']}, {json.dumps(bool(forzar))})")
                self.esperar_ajax()
            return [o["texto"]]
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
        """Antes hacía clic en un espacio «vacío» para cerrar el menú y a veces caía en otra cosa. Ahora solo Escape."""
        self._cerrar_lista()

    def _cerrar_lista(self) -> None:
        for tipo in ("keyDown", "keyUp"):
            try:
                self.tab.llamar("Input.dispatchKeyEvent", {"type": tipo, "key": "Escape", "code": "Escape",
                                                           "windowsVirtualKeyCode": 27})
            except cdp.CDPError:
                pass
        self.dormir(0.8)

    def periodos(self) -> list[str]:
        info = self.pf(self.titulo("periodo", 5))
        if info:
            return sorted({o["texto"] for o in info["ops"] if re.fullmatch(r"20\d\d", o["texto"])})
        self.js(f"window.__mpp.abrir({json.dumps(self.titulo('periodo', 5))})")
        self.dormir(1.2)
        ops = [o["texto"] for o in (self.js("window.__mpp.opciones()") or []) if re.fullmatch(r"20\d\d", o["texto"])]
        self._cerrar_lista()
        return sorted(set(ops))

    def lista_partidas(self) -> list[str]:
        """Todas las partidas de la lista (o solo las que tienen el texto de los ajustes, si se puso uno)."""
        t = _n(self.aj["partidas"])
        info = self.pf(self.titulo("partidas"))
        if info:
            vistas = list(dict.fromkeys(o["texto"] for o in info["ops"] if t in o["texto"] and not _de_relleno(o["texto"])))
            if not vistas:
                raise RuntimeError(f"En «Partidas» no encontré {('«' + self.aj['partidas'] + '»') if t else 'ninguna partida'}.")
            return vistas
        if self.js(f"window.__mpp.abrir({json.dumps(self.titulo('partidas'))})") != "ok":
            raise RuntimeError("No encontré la lista «Partidas» en Reportes de SmartGob.")
        self.dormir(1.2)
        self.js(f"window.__mpp.filtrar({json.dumps(self.aj['partidas'])})")
        self.dormir(1.5)
        vistas: list[str] = []
        for _ in range(40):                       # listas largas: se baja con la rueda hasta que no salgan nuevas
            nuevas = [o["texto"] for o in (self.js("window.__mpp.opciones()") or [])
                      if t in o["texto"] and not _de_relleno(o["texto"]) and o["texto"] not in vistas]
            if not nuevas:
                break
            vistas += nuevas
            self.js("(function(){var p=window.__mpp.panel(); if(!p) return; var w=p.querySelector("
                    "'.p-multiselect-items-wrapper,.p-virtualscroller,.ng-dropdown-panel-items,[role=listbox]')||p;"
                    "w.scrollTop=w.scrollTop+w.clientHeight;})()")
            self.dormir(0.8)
        self._cerrar_lista()
        if not vistas:
            raise RuntimeError(f"En «Partidas» no encontré {('«' + self.aj['partidas'] + '»') if t else 'ninguna partida'}.")
        return vistas

    def marcar_partidas(self, grupo: list[str]) -> list[str]:
        """Deja marcadas SOLO las partidas del grupo (SmartGob deja elegir hasta 5 a la vez)."""
        titulo = self.titulo("partidas")
        if self.pf(titulo):
            hechas = self.js(f"window.__mpp.pfMarcar({json.dumps(titulo)}, {json.dumps(grupo)})") or []
            self.esperar_ajax()
            return [g for g in grupo if g in hechas]
        if self.js(f"window.__mpp.abrir({json.dumps(self.titulo('partidas'))})") != "ok":
            raise RuntimeError("No encontré la lista «Partidas» en Reportes de SmartGob.")
        self.dormir(1.2)
        self.js("window.__mpp.filtrar('')")          # sin filtro para poder quitar las del grupo anterior
        self.dormir(1.0)
        quiero = set(grupo)
        marcadas: list[str] = []
        for _ in range(3):
            vistos = set()
            for _vuelta in range(40):
                ops = self.js("window.__mpp.opciones()") or []
                nuevos = [o for o in ops if o["texto"] not in vistos]
                if not nuevos:
                    break
                for o in nuevos:
                    vistos.add(o["texto"])
                    if o["marcado"] != (o["texto"] in quiero):
                        self.js(f"window.__mpp.clicOpcion({o['i']})")
                        self.dormir(0.3)
                self.js("(function(){var p=window.__mpp.panel(); if(!p) return; var w=p.querySelector("
                        "'.p-multiselect-items-wrapper,.p-virtualscroller,.ng-dropdown-panel-items,[role=listbox]')||p;"
                        "w.scrollTop=w.scrollTop+w.clientHeight;})()")
                self.dormir(0.6)
            # comprobar con el filtro de cada partida (por si la lista es virtual)
            marcadas = []
            for nombre in grupo:
                self.js(f"window.__mpp.filtrar({json.dumps(nombre)})")
                self.dormir(0.8)
                o = next((o for o in (self.js("window.__mpp.opciones()") or []) if o["texto"] == nombre), None)
                if o and not o["marcado"]:
                    self.js(f"window.__mpp.clicOpcion({o['i']})")
                    self.dormir(0.5)
                    o = next((x for x in (self.js("window.__mpp.opciones()") or []) if x["texto"] == nombre), o)
                if o and o["marcado"]:
                    marcadas.append(nombre)
            if len(marcadas) == len(grupo):
                break
            self.js("window.__mpp.filtrar('')")
            self.dormir(1)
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
        self.esperar_ajax()
        self.titulo("periodo", 20)                                # espera a que aparezca el período
        self.decir(f"Año {anio}: período, presupuesto de egresos, función y programa...")
        # Todo con clic aunque ya se vea elegido (p. ej. el año actual): SmartGob muestra el campo siguiente recién
        # después del cambio.
        self.elegir(self.titulo("periodo"), anio, forzar=True)
        self.elegir(self.titulo("presupuesto", 20), aj["presupuesto"], forzar=True)

        def con_otros(clave):
            return list(dict.fromkeys([aj[clave]] + OTROS[clave]))
        self.elegir_alguno(self.titulo("funcion", 20), con_otros("funcion"))
        self.elegir_alguno(self.titulo("programa", 20), con_otros("programa"))
        self.titulo("partidas", 20)
        self.dormir(2)

    def sesion_cerrada(self) -> bool:
        """SmartGob volvió a la pantalla de usuario y clave (se cerró la sesión a la mitad)."""
        return bool(self.js("window.__mpp.clave()"))

    def volver_a_entrar(self, anio: str, i: int, n: int) -> None:
        self.decir("Se cerró la sesión de SmartGob. Entre otra vez con su usuario y clave en esta ventana: el "
                   "programa sigue donde se quedó.", i, n)
        self.entrar()
        self.abrir_reportes()
        self.llenar(anio)

    def bajar(self, anio: str, i: int, n: int) -> tuple[list[Path], list[str], bool]:
        """Baja el reporte del año en partes de 5 partidas, en la carpeta «actualizando <año>». Devuelve (archivos
        que sirven, problemas, ¿año completo?). Si se cortó, sigue con las partidas que faltan. Cada Excel se revisa
        (año, partidas, que esté entero); el que no sirve se aparta (no se borra) y se pide otra vez."""
        dest = carpeta_actualizando(self.dir, anio)
        ya = ya_bajado(dest, anio)
        if ya["completo"]:
            return ya["archivos"], [], True
        self.decir(f"Año {anio}: llenando el reporte...", i, n)
        self.llenar(anio)
        self.decir(f"Año {anio}: leyendo todas las partidas de la lista...", i, n)
        partidas = self.lista_partidas()
        _lista_ruta(dest, anio).write_text(json.dumps(partidas, ensure_ascii=False, indent=0), encoding="utf-8")
        faltan = [p for p in partidas if p not in ya["cubiertas"]]
        if not faltan:
            return ya["archivos"], [], True
        if ya["cubiertas"]:
            self.decir(f"Año {anio}: {len(partidas) - len(faltan)} partidas ya estaban bajadas; sigo con las "
                       f"{len(faltan)} que faltan, de {POR_VEZ} en {POR_VEZ}.", i, n)
        else:
            self.decir(f"Año {anio}: {len(partidas)} partidas, se bajan de {POR_VEZ} en {POR_VEZ}.", i, n)
        grupos = [faltan[k:k + POR_VEZ] for k in range(0, len(faltan), POR_VEZ)]
        hechos, problemas = list(ya["archivos"]), []
        numero, sin_datos, previas = ya["ultima"], 0, set()
        for k, grupo in enumerate(grupos, 1):
            if self.parado():
                break
            etiqueta = f"Año {anio}, parte {k} de {len(grupos)}"
            for intento in (1, 2, 3):
                try:
                    if self.sesion_cerrada():
                        self.volver_a_entrar(anio, i, n)
                    elif (k > 1 or intento > 1) and not self.js("window.__mpp.campo('Partidas') !== null"):
                        self.llenar(anio)             # el formulario se borró al generar: se vuelve a llenar
                    elegidas = self.marcar_partidas(grupo)
                    if not elegidas:
                        raise RuntimeError("no se pudieron marcar las partidas")
                    self.decir(f"{etiqueta}: {len(elegidas)} partidas. Generando... (faltan {len(grupos) - k} "
                               "partes después de esta)", i, n)
                    antes = {p.name for p in self.bajadas.glob("*")}
                    desde = time.time() - 2
                    if not self.js("window.__mpp.boton('Generar Informe')"):
                        raise RuntimeError("No encontré el botón «Generar Informe».")
                    self.esperar_ajax(120)
                    self.esperar("window.__mpp.hay('DATOS A GENERAR') || window.__mpp.hay('formatos disponibles')", 8, 1)
                    pest_antes = {p.get("id") for p in self._pestanas()}
                    resp_antes = set(self.respuestas)
                    if not self.js("window.__mpp.boton('Generar Reporte(EXCEL)') || window.__mpp.boton('EXCEL')"):
                        raise RuntimeError("No encontré el botón «Generar Reporte(EXCEL)».")
                    self.decir(f"{etiqueta}: esperando el Excel de SmartGob...", i, n)
                    archivo = self._esperar_archivo(antes, resp_antes, desde, pest_antes)
                    if archivo is None:
                        raise RuntimeError("SmartGob no entregó el Excel a tiempo")
                    numero += 1
                    destino = dest / f"Auxiliares egresos PP {anio} parte {numero:02d}{archivo.suffix.lower()}"
                    destino.unlink(missing_ok=True)
                    if archivo.parent == self.bajadas:
                        shutil.move(str(archivo), destino)
                    else:                               # de la carpeta Descargas de la persona: se copia, no se mueve
                        shutil.copy2(str(archivo), destino)
                    estado, motivo, trae = revisar_excel(destino, anio, elegidas, previas)
                    if estado in ("bueno", "sin_movimientos"):
                        if estado == "sin_movimientos":
                            otra = carpeta_sin_datos(dest) / destino.name
                            otra.unlink(missing_ok=True)
                            shutil.move(str(destino), otra)
                            destino = otra
                            sin_datos += 1
                        else:
                            hechos.append(destino)
                        destino.with_suffix(".txt").write_text("\n".join(elegidas), encoding="utf-8")
                        previas = trae
                        break
                    # no sirve: se aparta (no se borra) y se pide otra vez
                    aparte = carpeta_apartados(dest) / destino.name
                    aparte.unlink(missing_ok=True)
                    shutil.move(str(destino), aparte)
                    if intento < 3:
                        self.decir(f"{etiqueta}: {motivo}. Lo pido otra vez.", i, n)
                        self.dormir(2)
                        continue
                    problemas.append(f"{etiqueta}: {motivo} (el Excel quedó en «apartados»)")
                except RuntimeError as e:
                    if self.sesion_cerrada() and intento < 3:
                        continue                        # arriba se vuelve a entrar y se repite esta parte
                    if intento < 2 and not self.parado():
                        self.decir(f"{etiqueta}: {e}. Pruebo otra vez.", i, n)
                        self.dormir(3)
                        continue
                    problemas.append(f"{etiqueta}: {e}")
                break
            self.dormir(1)
        if sin_datos:
            self.decir(f"Año {anio}: {sin_datos} Excel sin movimientos (quedan en «sin datos»).", i, n)
        r = ya_bajado(dest, anio)
        return r["archivos"], problemas, r["completo"]

    # ------------------------------------------------------------ más información financiera (3.47)
    def bajar_finanzas(self, anios: list[str], forzar: bool = False) -> list[str]:
        """Los otros reportes de Reportes Presupuesto (cédula, compromisos, certificaciones, reformas,
        disponibilidad, ejecución), un Excel por reporte y año en SmartGob\\Finanzas, y el avance del POA.
        Lo ya bajado no se repite (el año abierto se renueva cada DIAS_FINANZAS días). Devuelve los problemas."""
        problemas = []
        self.poa_metabase()
        pend = finanzas_pendientes(anios, forzar)
        for k, (anio, palabras, nombre) in enumerate(pend, 1):
            if self.parado():
                break
            etiqueta = f"{nombre} {anio}"
            self.decir(f"Más información financiera: {etiqueta} ({k} de {len(pend)})...")
            try:
                if self.sesion_cerrada():
                    self.entrar()
                if not self.es_la_pantalla():
                    self.abrir_reportes()
                tipo = next((o for o in self.opciones_de(self.t_tipo or "Tipo de Reporte:") if _n(palabras) in o), None)
                if not tipo:
                    problemas.append(f"{etiqueta}: SmartGob no tiene ese reporte en «Tipo de Reporte».")
                    continue
                self.elegir(self.t_tipo or "Tipo de Reporte:", tipo, forzar=True)
                self.esperar_ajax()
                self.elegir(self.titulo("periodo", 20), anio, forzar=True)
                self.esperar_ajax()
                if self.js("window.__mpp.boton('Generar Informe')"):    # algunos reportes lo piden antes
                    self.esperar_ajax(120)
                antes = {p.name for p in self.bajadas.glob("*")}
                desde = time.time() - 2
                pest_antes = {p.get("id") for p in self._pestanas()}
                resp_antes = set(self.respuestas)
                if not self.js("window.__mpp.boton('Generar Reporte(EXCEL)') || window.__mpp.boton('EXCEL')"):
                    problemas.append(f"{etiqueta}: no encontré el botón «Generar Reporte(EXCEL)».")
                    self._guardar_pantalla(f"pantalla {nombre}.json")
                    continue
                archivo = self._esperar_archivo(antes, resp_antes, desde, pest_antes)
                if archivo is None:
                    problemas.append(f"{etiqueta}: SmartGob no entregó el Excel a tiempo.")
                    self._guardar_pantalla(f"pantalla {nombre}.json")
                    continue
                destino = ruta_finanzas(nombre, anio, archivo.suffix.lower() or ".xlsx")
                try:
                    for viejo in destino.parent.glob(f"{nombre} {anio}.*"):
                        viejo.unlink(missing_ok=True)
                except PermissionError:                         # Windows no deja cambiar un Excel abierto
                    problemas.append(f"{etiqueta}: tiene ese Excel abierto; ciérrelo y vuelva a actualizar.")
                    continue
                if archivo.parent == self.bajadas:
                    shutil.move(str(archivo), destino)
                else:
                    shutil.copy2(str(archivo), destino)
                self.bitacora.append({"metodo": "FINANZAS", "url": etiqueta, "datos": destino.name})
            except (RuntimeError, cdp.CDPError, OSError) as e:   # uno que falla no tumba lo ya bajado
                problemas.append(f"{etiqueta}: {e}")
                try:
                    self._guardar_pantalla(f"pantalla {nombre}.json")
                except Exception:  # noqa: BLE001
                    pass
        return problemas

    def poa_metabase(self) -> None:
        """Avance del POA (consulta pública de SmartGob): un pedido, sin clics. Si falla, no pasa nada."""
        try:
            datos = self.tab.evaluar(f"fetch({json.dumps(POA_METABASE)}, {{credentials: 'include'}})"
                                     ".then(r => r.ok ? r.text() : '')", 120, promesa=True)
            if datos and datos.lstrip().startswith("["):
                (carpeta_finanzas() / "Avance POA.json").write_text(datos, encoding="utf-8")
        except Exception:  # noqa: BLE001
            pass

    def _pestanas(self) -> list[dict]:
        f = getattr(self.nav, "pestanas", None)
        return f() if f else []

    def _bajar_url(self, url: str) -> Path | None:
        """Baja una dirección con la sesión de SmartGob (desde la misma página) y la guarda en «bajando»."""
        r = None
        try:
            r = self.tab.evaluar("""fetch(%s, {credentials: 'include'}).then(function(r){ return r.arrayBuffer().then(
              function(b){ var u = new Uint8Array(b), s = ''; for (var i = 0; i < u.length; i += 32768)
                s += String.fromCharCode.apply(null, u.subarray(i, i + 32768));
                return {tipo: r.headers.get('content-type') || '', nombre: r.headers.get('content-disposition') || '',
                        datos: btoa(s), n: u.length}; }); })""" % json.dumps(url), 120, promesa=True)
        except (cdp.CDPError, OSError):
            return None
        if not r or not r.get("n"):
            return None
        import base64
        datos = base64.b64decode(r["datos"])
        self.bitacora.append({"url": url[:400], "metodo": "GET (otra pestaña)", "datos": f"{r.get('tipo')} {r.get('n')} bytes",
                              "id": ""})
        if datos[:2] == b"PK":
            ext = ".xlsx"
        elif datos[:4] == b"\xd0\xcf\x11\xe0":
            ext = ".xls"
        else:
            return None                                 # no es un Excel (p. ej. una página de error)
        p = self.bajadas / f"reporte_smartgob_{int(time.time())}{ext}"
        p.write_bytes(datos)
        return p

    def _anotar_respuesta_excel(self, leidas: set) -> list[str]:
        """Guarda en la bitácora lo que respondió SmartGob al pulsar Excel y devuelve las direcciones que trae.
        «leidas» = respuestas ya vistas (se le agregan las que se leen ahora)."""
        urls = []
        for rid, r in list(self.respuestas.items()):
            if rid in leidas or "xml" not in r.get("tipo", ""):
                continue
            try:
                b = self.tab.llamar("Network.getResponseBody", {"requestId": rid}, 15)
            except cdp.CDPError:
                continue                                # todavía no llegó entera: se prueba en la vuelta siguiente
            leidas.add(rid)
            cuerpo = b.get("body", "") if not b.get("base64Encoded") else ""
            self.bitacora.append({"url": r.get("url", "")[:400], "metodo": "RESPUESTA EXCEL",
                                  "datos": _limpiar_post(re.sub(r'ViewState[^<]*', 'ViewState...', cuerpo)), "id": rid})
            urls += [u for u in re.findall(r"""['"]((?:https?://|/)[^'"<>\s]+)['"]""", cuerpo)
                     if not re.search(r"\.(css|js|png|gif)(\.xhtml)?(\?|$)", u)]
        return urls

    def _esperar_archivo(self, antes: set, resp_antes: set | None = None, desde: float = 0,
                         pest_antes: set | None = None) -> Path | None:
        """Espera el Excel en «bajando». También lo busca en la carpeta Descargas de Windows, en una pestaña nueva
        que haya abierto SmartGob (se baja con la misma sesión y se cierra la pestaña) y en lo que respondió el
        sitio al pulsar el botón."""
        fin = time.monotonic() + ESPERA_DESCARGA
        desde = desde or time.time() - 5
        vistas: set = set(pest_antes or ())
        leidas: set = set(resp_antes or ())
        probadas: set = set()
        while time.monotonic() < fin and not self.parado():
            if pest_antes is not None:
                for p in self._pestanas():
                    if p.get("id") in vistas:
                        continue
                    url = p.get("url", "")
                    if not url.startswith("http"):
                        continue                         # todavía cargando (about:blank)
                    vistas.add(p.get("id"))
                    self.bitacora.append({"url": url[:400], "metodo": "PESTAÑA NUEVA", "datos": p.get("title", "")[:100],
                                          "id": p.get("id")})
                    archivo = self._bajar_url(url)
                    self.nav.cerrar_pestana(p.get("id"))
                    if archivo:
                        return archivo
                if resp_antes is not None:
                    for url in self._anotar_respuesta_excel(leidas):
                        if url in probadas:
                            continue
                        probadas.add(url)
                        archivo = self._bajar_url(url)        # relativa: la resuelve la misma página
                        if archivo:
                            return archivo
            nuevos = [p for p in self.bajadas.glob("*") if p.name not in antes
                      and not p.name.endswith((".crdownload", ".tmp", ".part")) and p.stat().st_size > 0]
            for d in _carpetas_descargas():
                try:
                    nuevos += [p for p in d.glob("*.xls*") if p.stat().st_mtime >= desde and p.stat().st_size > 0
                               and not p.name.startswith("~$")]
                except OSError:
                    pass
            if nuevos:
                self.dormir(1.5)
                return max(nuevos, key=lambda p: p.stat().st_mtime)
            self.dormir(1)
        # Plan B: el Excel llegó como respuesta del sitio pero el navegador no lo guardó (solo respuestas NUEVAS:
        # antes podía tomar el Excel de la parte anterior).
        for rid, r in list(self.respuestas.items())[::-1]:
            if resp_antes is not None and rid in resp_antes:
                continue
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
    def correr(self, anios: list[str] | None = None, forzar: bool = False) -> dict:
        """Actualiza los años vivos (2025 en adelante). Un año ya actualizado HOY no se vuelve a bajar (salvo forzar)."""
        faltan, resumen = [], {}
        lista = [str(a) for a in (anios or anios_vivos())]
        est = leer_estado(self.dir)
        hoy = time.strftime("%Y-%m-%d")
        if not forzar:
            al_dia = [a for a in lista if est.get(a, {}).get("terminado") and est[a].get("ultima", "")[:10] == hoy
                      and not (carpeta_actualizando(self.dir, a, crear=False)).exists()]
            for a in al_dia:
                resumen[a] = {"al_dia": True, "ultima": est[a]["ultima"]}
            lista = [a for a in lista if a not in al_dia]
        vivos = [str(a) for a in (anios or anios_vivos())]
        if not lista and not finanzas_pendientes(vivos, forzar):
            return {"archivos": archivos_vigentes(self.dir), "faltan": [], "carpeta": self.dir, "resumen": resumen}
        try:
            credenciales.olvidar(SITIO)               # David 22/12: nunca guardar su clave (se borra la de antes)
        except Exception:  # noqa: BLE001
            pass
        try:
            self.tab = self.nav.abrir()
            self.tab.llamar("Page.addScriptToEvaluateOnNewDocument", {"source": "window.confirm=function(){return false};"})
            self.entrar()
            self.abrir_reportes()
            disponibles = self.periodos()
            no_hay = [a for a in lista if disponibles and a not in disponibles]
            for a in no_hay:
                faltan.append(f"{a}: SmartGob no tiene ese año en «Período».")
            lista = [a for a in lista if a not in no_hay]
            for i, anio in enumerate(lista, 1):
                if self.parado():
                    break
                if i > 1:
                    self.abrir_reportes() if not self.es_la_pantalla() else self.js("window.__mpp.boton('Limpiar')")
                    self.dormir(2)
                try:
                    _archivos, problemas, completo = self.bajar(anio, i, len(lista))
                except RuntimeError as e:
                    if self.sesion_cerrada():
                        try:
                            self.volver_a_entrar(anio, i, len(lista))
                            _archivos, problemas, completo = self.bajar(anio, i, len(lista))
                        except RuntimeError as e2:
                            e = e2
                            problemas, completo = None, False
                    else:
                        problemas, completo = None, False
                    if problemas is None:
                        faltan.append(f"{anio}: {e}")
                        self._guardar_pantalla()
                        self.decir(f"Año {anio}: {e} Sigo con el siguiente año.")
                        self.dormir(8)
                        resumen[anio] = {"terminado": False, "fallaron": [str(e)]}
                        continue
                faltan += problemas
                if completo:
                    resumen[anio] = cerrar_ronda(self.dir, anio)
                    resumen[anio]["fallaron"] = problemas
                else:
                    resumen[anio] = {"terminado": False, "fallaron": problemas,
                                     "partidas": len(ya_bajado(carpeta_actualizando(self.dir, anio), anio)["cubiertas"])}
            if not self.parado():
                faltan += self.bajar_finanzas(vivos, forzar)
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
        return {"archivos": archivos_vigentes(self.dir), "faltan": faltan, "carpeta": self.dir, "resumen": resumen}

    def _guardar_pantalla(self, nombre: str = "pantalla.json") -> None:
        """Anota qué títulos y listas se ven en la pantalla (para corregir el recorrido). Sin claves."""
        datos = self.js("""(function(){var M=window.__mpp, r={url:location.href, titulos:[], listas:[]};
          [].slice.call(document.querySelectorAll('label,span,b,strong,h5,h6,td,p')).filter(M.vis).forEach(function(e){
            var t=M.texto(e); if(t && t.length<60 && !e.querySelector('label,span') && r.titulos.indexOf(t)<0) r.titulos.push(t);});
          for(var i=0;i<12;i++){var c=M.campo('#'+i); if(!c) break; r.listas.push(M.texto(c).slice(0,80));}
          r.campos={}; ['Tipo de Reporte:','Período:','Presupuesto de:','Función:','Programas','Partidas'].forEach(function(t){
            var c=M.campo(t), o=M.pfOpciones(t); r.campos[t]={id:c?c.id:null, clase:c?String(c.className).slice(0,80):null,
              opciones:o?o.ops.slice(0,40).map(function(x){return x.texto+(x.marcado?' [X]':'');}):null};});
          r.etiquetas=[].slice.call(document.querySelectorAll('label[for]')).slice(0,40).map(function(l){return M.texto(l)+' -> '+l.getAttribute('for');});
          var f=document.getElementById('formMain'); r.html=f?f.outerHTML.replace(/value="[^"]{40,}"/g,'value="..."').slice(0,60000):'';
          r.titulos=r.titulos.slice(0,150); return r;})()""")
        if datos:
            try:
                (self.dir / nombre).write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
            except OSError:
                pass

    def _guardar_bitacora(self) -> None:
        try:
            (self.dir / "bitacora.json").write_text(json.dumps(
                {"pasos": self.bitacora[-400:], "respuestas": list(self.respuestas.values())[-200:]},
                ensure_ascii=False, indent=1), encoding="utf-8")
        except OSError:
            pass


def carpeta_finanzas() -> Path:
    d = carpeta() / "Finanzas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def ruta_finanzas(nombre: str, anio: str, ext: str = ".xlsx") -> Path:
    return carpeta_finanzas() / f"{nombre} {anio}{ext}"


def finanzas_pendientes(anios: list[str], forzar: bool = False) -> list[tuple[str, str, str]]:
    """(año, palabras del tipo, nombre) de los reportes que faltan. Un año cerrado se baja una vez, ya
    terminado el año (lo bajado antes del 31 de diciembre estaba incompleto: se renueva); el año abierto se renueva si el Excel tiene más de DIAS_FINANZAS días (o si se pide «forzar»)."""
    hoy = int(time.strftime("%Y"))
    out = []
    for anio in anios:
        for palabras, nombre in OTROS_REPORTES:
            hay = [x for x in carpeta_finanzas().glob(f"{nombre} {anio}.*") if x.suffix.lower() in (".xls", ".xlsx")]
            if hay and not forzar:
                bajado = hay[0].stat().st_mtime
                if int(anio) < hoy:
                    if bajado >= time.mktime((int(anio) + 1, 1, 1, 0, 0, 0, 0, 0, -1)):
                        continue
                elif time.time() - bajado < DIAS_FINANZAS * 86400:
                    continue
            out.append((anio, palabras, nombre))
    return out


def carpeta_sin_datos(carpeta_: Path) -> Path:
    d = carpeta_ / "sin datos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _carpetas_descargas() -> list[Path]:
    """La carpeta Descargas de Windows (por si el navegador guarda ahí y no en «bajando»)."""
    import os
    c = []
    for base in (os.environ.get("USERPROFILE"), str(Path.home())):
        if base:
            for nombre in ("Downloads", "Descargas"):
                d = Path(base) / nombre
                if d.is_dir() and d not in c:
                    c.append(d)
    return c


def _lista_ruta(carpeta_: Path, anio: str) -> Path:
    return carpeta_ / f"Partidas {anio}.json"


PATRON = "Auxiliares egresos PP {anio} parte *.xls*"


def anios_vivos() -> list[str]:
    """2025 hasta el año actual (David 22/12: 2023 y 2024 están cerrados y salen de los PDF auxiliares)."""
    return [str(a) for a in range(2025, max(2025, int(time.strftime("%Y"))) + 1)]


def carpeta_actualizando(base: Path, anio: str, crear: bool = True) -> Path:
    d = Path(base) / f"actualizando {anio}"
    if crear:
        d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_apartados(base: Path) -> Path:
    d = Path(base) / "apartados (no sirvieron)"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _estado_ruta(base: Path) -> Path:
    return Path(base) / "estado actualizacion.json"


def leer_estado(base: Path) -> dict:
    try:
        d = json.loads(_estado_ruta(base).read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def ultima_actualizacion(base: Path | None = None) -> dict:
    """{año: «AAAA-MM-DD HH:MM»} de la última vez que cada año quedó completo."""
    est = leer_estado(base or carpeta())
    return {a: v.get("ultima", "") for a, v in sorted(est.items()) if isinstance(v, dict) and v.get("terminado")}


def _partidas_del(rep) -> set:
    return {f"{k} - {v}" for k, v in rep.parroquia_de.items()}


def _coincide_pedida(codigo: str, parroquia: str, pedidas: list[str]) -> bool:
    from . import lectura as L
    nc, np_ = L.norm(codigo), L.norm(parroquia)
    for e in pedidas:
        ne = L.norm(e)
        if (nc and nc in ne) or (ne and ne.split(" ")[0] in nc and len(ne.split(" ")[0]) > 6) or \
                (np_ and len(np_) > 3 and re.search(rf"\b{re.escape(np_)}\b", ne)):
            return True
    return False


def revisar_excel(ruta: Path, anio: str | None = None, pedidas: list[str] | None = None,
                  anterior: set | None = None) -> tuple[str, str, set]:
    """(estado, motivo, partidas que trae). Estados: «bueno», «sin_movimientos», «ilegible», «otro_anio»,
    «incompleto», «otras_partidas». Solo los dos primeros cuentan como bajados."""
    from . import pagos_smartgob as PS
    try:
        rep = PS.leer_reporte(ruta)
    except Exception as e:  # noqa: BLE001
        return "ilegible", f"el Excel no se pudo leer ({e})", set()
    trae = _partidas_del(rep)
    if any("no encontré la fila de títulos" in a for a in rep.avisos):
        return "ilegible", "no es el reporte de auxiliares de egresos", trae
    if anio and rep.anio and rep.anio != int(anio):
        return "otro_anio", f"SmartGob entregó el año {rep.anio} y se pidió {anio}", trae
    if not rep.parroquia_de:
        if rep.total_general and not rep.compromisos:
            return "sin_movimientos", "", trae
        return "incompleto", "el Excel llegó sin partidas ni «Total GENERAL» (puede estar cortado)", trae
    if not rep.completo:
        return "incompleto", "el Excel llegó cortado o no cuadra con sus propios totales", trae
    if pedidas:
        bien = [k for k, v in rep.parroquia_de.items() if _coincide_pedida(k, v, pedidas)]
        ajenas = [v for k, v in rep.parroquia_de.items() if k not in bien]
        if (bien and ajenas) or (not bien and anterior and trae == anterior):
            return "otras_partidas", ("SmartGob entregó partidas que no se pidieron (" + ", ".join(ajenas[:3]) + ")"
                                      if ajenas and bien else "SmartGob entregó otra vez el grupo anterior"), trae
    if not rep.compromisos:
        return "sin_movimientos", "", trae
    return "bueno", "", trae


def ya_bajado(carpeta_: Path, anio: str) -> dict:
    """Lo que ya está bajado de un año en esa carpeta: {'archivos', 'cubiertas' (partidas), 'ultima' (n.º de parte),
    'completo'}. Un Excel cuenta solo si está entero y tiene al lado su .txt con las partidas que trae; uno en
    «sin datos» cuenta solo si de verdad es el reporte sin movimientos (antes contaba aunque no se pudiera leer, y
    esas partidas no se volvían a pedir nunca). Lo que no sirve se aparta (no se borra) para pedirlo otra vez."""
    archivos, cubiertas, ultima = [], set(), 0
    patron = PATRON.format(anio=anio)
    vacios = carpeta_ / "sin datos"
    for x in sorted(carpeta_.glob(patron)) + (sorted(vacios.glob(patron)) if vacios.is_dir() else []):
        if x.suffix.lower() == ".txt":
            continue
        m = re.search(r"parte (\d+)", x.stem)
        if m:
            ultima = max(ultima, int(m.group(1)))
        lista = x.with_suffix(".txt")
        if not lista.is_file() or x.stat().st_size == 0:
            continue
        estado = revisar_excel(x, anio)[0]
        if estado not in ("bueno", "sin_movimientos"):
            aparte = carpeta_apartados(carpeta_) / x.name
            aparte.unlink(missing_ok=True)
            shutil.move(str(x), aparte)
            shutil.move(str(lista), aparte.with_suffix(".txt"))
            continue
        if estado == "bueno" and x.parent != carpeta_ and not (carpeta_ / x.name).exists():
            # Se había pasado a «sin datos» porque no se pudo leer (David 17/12): ahora sí se lee, vuelve a la carpeta.
            shutil.move(str(x), carpeta_ / x.name)
            shutil.move(str(lista), carpeta_ / lista.name)
            x, lista = carpeta_ / x.name, carpeta_ / lista.name
        if estado == "bueno" and x.parent == carpeta_:
            archivos.append(x)
        cubiertas |= {p.strip() for p in lista.read_text(encoding="utf-8").splitlines() if p.strip()}
    completo = False
    try:
        todas = json.loads(_lista_ruta(carpeta_, anio).read_text(encoding="utf-8"))
        completo = bool(todas) and all(p in cubiertas for p in todas)
    except (OSError, ValueError):
        pass
    return {"archivos": archivos, "cubiertas": cubiertas, "ultima": ultima, "completo": completo}


def archivos_vigentes(base: Path) -> list[Path]:
    """Los Excel que valen ahora (de la carpeta SmartGob, no los de «actualizando» ni «anteriores»)."""
    base = Path(base)
    return sorted(x for x in base.glob("Auxiliares egresos PP * parte *.xls*") if x.with_suffix(".txt").is_file())


def _mover_anio(origen: Path, destino: Path, anio: str) -> list[Path]:
    movidos = []
    destino.mkdir(parents=True, exist_ok=True)
    for sub in ("", "sin datos"):
        o = origen / sub if sub else origen
        if not o.is_dir():
            continue
        d = destino / sub if sub else destino
        d.mkdir(parents=True, exist_ok=True)
        for x in list(o.glob(f"Auxiliares egresos PP {anio} parte *")):
            shutil.move(str(x), d / x.name)
            if x.suffix.lower().startswith(".xls"):
                movidos.append(d / x.name)
    lista = _lista_ruta(origen, anio)
    if lista.exists():
        shutil.move(str(lista), destino / lista.name)
    return movidos


def cerrar_ronda(base: Path, anio: str) -> dict:
    """El año quedó completo en «actualizando <año>»: los Excel de antes pasan a «anteriores» (no se borran), los
    nuevos quedan en la carpeta SmartGob y se anota qué cambió."""
    base = Path(base)
    act = carpeta_actualizando(base, anio)
    est = leer_estado(base)
    previo = est.get(anio, {}).get("ultima", "") or ""
    hora = time.strftime("%Y-%m-%d %H%M")
    viejos = [x for x in base.glob(PATRON.format(anio=anio)) if x.suffix.lower() != ".txt"]
    guardados: list[Path] = []
    sin_datos_viejos = list((base / "sin datos").glob(PATRON.format(anio=anio))) if (base / "sin datos").is_dir() else []
    if viejos or sin_datos_viejos:
        carpeta_vieja = base / "anteriores" / f"{anio} hasta {(previo or hora).replace(':', '')}"
        guardados = _mover_anio(base, carpeta_vieja, anio)
    nuevos = _mover_anio(act, base, anio)
    apart = act / "apartados (no sirvieron)"
    if apart.is_dir():
        _mover_carpeta(apart, carpeta_apartados(base))
    if not any(act.rglob("*.xls*")):
        shutil.rmtree(act, ignore_errors=True)
    cambios = comparar([x for x in guardados if x.parent.name != "sin datos"],
                       [x for x in nuevos if x.parent.name != "sin datos"])
    from . import pagos_smartgob as PS
    reps = [PS.leer_reporte(x) for x in nuevos if x.parent.name != "sin datos"]
    avisos = [a for r in reps for a in r.avisos]
    partidas = len(json.loads((base / f"Partidas {anio}.json").read_text(encoding="utf-8"))) \
        if (base / f"Partidas {anio}.json").exists() else 0
    est[anio] = {"ultima": time.strftime("%Y-%m-%d %H:%M"), "terminado": True, "partidas": partidas,
                 "archivos": len(nuevos), "cuadra": not avisos}
    _estado_ruta(base).write_text(json.dumps(est, ensure_ascii=False, indent=1), encoding="utf-8")
    if cambios:
        (base / f"Cambios {anio} {hora}.txt").write_text("\n".join(cambios), encoding="utf-8")
    return {"terminado": True, "partidas": partidas, "archivos": len(nuevos), "cuadra": not avisos,
            "avisos": avisos[:10], "cambios": cambios, "antes": previo, "ultima": est[anio]["ultima"]}


def _mover_carpeta(origen: Path, destino: Path) -> None:
    destino.mkdir(parents=True, exist_ok=True)
    for x in origen.iterdir():
        d = destino / x.name
        if d.exists():
            d = destino / f"{x.stem} {int(time.time())}{x.suffix}"
        shutil.move(str(x), d)


def comparar(antes: list, ahora: list) -> list[str]:
    """Qué cambió en SmartGob entre dos bajadas del mismo año: compromisos nuevos, pagos nuevos y montos distintos.
    Solo dice lo que leyó: no inventa nada."""
    from . import pagos_smartgob as PS
    if not antes:
        return []

    def mapa(archivos):
        out = {}
        for x in archivos:
            try:
                rep = PS.leer_reporte(x)
            except Exception:  # noqa: BLE001
                continue
            for c in rep.compromisos:
                k = (PS._codigo(c.partida), c.compromiso or f"CERT {c.certificacion}")
                out[k] = c
        return out
    a, b = mapa(antes), mapa(ahora)
    lineas = []
    for k, c in sorted(b.items(), key=lambda kv: (kv[1].parroquia, kv[0][1])):
        quien = " · ".join(x for x in (c.beneficiario, c.contrato) if x) or (c.obra or "")[:60]
        nombre = f"{c.parroquia}: {('compromiso ' + c.compromiso) if c.compromiso else ('certificación ' + c.certificacion)}"
        v = a.get(k)
        if v is None:
            if c.compromiso:
                lineas.append(f"Nuevo · {nombre} ({quien}): comprometido $ {c.comprometido:,.2f}, pagado $ {c.pagado:,.2f}")
            continue
        if abs(c.pagado - v.pagado) > PS.CENTAVO:
            lineas.append(f"Pago nuevo · {nombre} ({quien}): pagado $ {v.pagado:,.2f} → $ {c.pagado:,.2f} "
                          f"({'+' if c.pagado >= v.pagado else ''}$ {c.pagado - v.pagado:,.2f})")
        if abs(c.comprometido - v.comprometido) > PS.CENTAVO:
            lineas.append(f"Monto distinto · {nombre} ({quien}): comprometido $ {v.comprometido:,.2f} → "
                          f"$ {c.comprometido:,.2f}")
    for k, v in sorted(a.items()):
        if k not in b and v.compromiso:
            lineas.append(f"Ya no aparece · {v.parroquia}: compromiso {v.compromiso} (pagado $ {v.pagado:,.2f})")
    return lineas


def sirve(ruta: Path) -> bool:
    """True si el Excel es el reporte de auxiliares, entero, y trae al menos una certificación o un movimiento."""
    return revisar_excel(ruta)[0] == "bueno"


def _de_relleno(texto: str) -> bool:
    """«Seleccione...», «Partidas», «Todos»: textos de la lista que no son una partida."""
    return not texto or bool(re.fullmatch(r"(SELECCION\w*|PARTIDAS?|TODOS?|TODAS?|NINGUNA?)\W*", texto))


def _n(s) -> str:
    import unicodedata
    t = unicodedata.normalize("NFD", str(s or ""))
    return re.sub(r"\s+", " ", "".join(c for c in t if unicodedata.category(c) != "Mn")).strip().upper()


def traer(t, anios: list[str] | None = None, aviso=None, nav_preferido: str = "", forzar: bool = False) -> dict:
    """Para la ventana: «Actualizar SmartGob». Devuelve {'archivos', 'faltan', 'carpeta', 'resumen'}."""
    return Recorrido(t, aviso, nav_preferido).correr(anios, forzar)
