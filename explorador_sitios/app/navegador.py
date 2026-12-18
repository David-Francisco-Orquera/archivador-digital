"""MODO NAVEGADOR: para sitios que arman sus menús y pantallas con JavaScript (ej. SmartGob).

Abre el sitio en un navegador de verdad (QtWebEngine, el motor de Chrome), sin mostrarlo, y:
  - inicia sesión (llena usuario/clave en el panel elegido; si no puede, le pide a la persona que entre
    ella en la ventana y sigue con esa sesión);
  - DESPLIEGA los menús (flechitas), pestañas y acordeones;
  - hace clic en los ítems de menú y enlaces sin dirección (los que solo funcionan con JavaScript),
    guarda lo que aparece (texto, enlaces, documentos) y vuelve a empezar por el mismo camino;
  - si el sitio saca la sesión, vuelve a entrar solo y sigue.

SOLO LEE: hace clic en menús, pestañas, enlaces y botones de VER/BUSCAR/DESCARGAR; los de Editar, Iniciar,
Nuevo o Siguiente solo si la persona dice que sí; NUNCA en Cerrar sesión, Eliminar, Guardar, Enviar, Aprobar,
Firmar, Continuar, Sí/No de avisos, etc. Los avisos de «¿Está seguro?» se contestan siempre que NO.
Anota los cuadros para llenar, botones y tablas de cada pantalla. En tablas: solo la página 2 y 2 filas.
Sesión: si una pantalla pide la clave, la pone AHÍ MISMO; las pantallas de otros módulos se abren por el menú;
un módulo que no deja entrar dos veces se anota y no se insiste. Corre en el hilo de la ventana.
"""
from __future__ import annotations

import hashlib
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
           r"trash|anular|dar[ _-]?de[ _-]?baja|guardar|grabar|fa-save|pi-save|enviar|aprobar|firmar|rechazar|pagar|"
           r"confirmar|finalizar|reasignar|devolver|archivar|notificar|descartar|aceptar|cancelar|restablecer|"
           r"reiniciar|continuar|subir|upload|desbloque|bloquear|cambiar[ _-]?(clave|contrase)")
# Botones que se hacen SOLO si la persona dice que sí (abren una pantalla para crear o cambiar algo)
CONFIRMAR = (r"editar|modificar|fa-edit|pi-pencil|fa-pencil|iniciar|nuev[oa]|crear|agregar|a[ñn]adir|registrar|"
             r"solicitar|siguiente|ingresar|actualizar")
# Tipos de confirmación (la persona contesta una vez por tipo si elige «a todos»)
TIPOS_CONF = [("editar", r"editar|modificar|fa-edit|pi-pencil|fa-pencil"), ("iniciar", r"iniciar|solicitar|ingresar"),
              ("nuevo", r"nuev[oa]|crear|agregar|a[ñn]adir|registrar"), ("siguiente", r"siguiente"),
              ("actualizar", r"actualizar")]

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
 var CONF = new RegExp(%CONF%, 'i');
 var DESC = /descargar|download|export|excel|xlsx?\b|csv|\bzip\b|imprimir|print|\bpdf\b/i;
 var VER = /\bver\b|eye|detalle|consultar|buscar|search|filtrar|estado|historial|row-toggler|caret|expand|info/i;
 function vis(e){ if (!e || !e.getBoundingClientRect) return false; var r = e.getBoundingClientRect();
   var s = getComputedStyle(e); return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; }
 function txt(e){ return ((e.innerText || e.textContent || '') || e.title || e.getAttribute('aria-label') || e.value || '')
   .replace(/\s+/g, ' ').trim(); }
 function cls(c){ var k = c.className; return (k && k.baseVal !== undefined) ? k.baseVal : String(k || ''); }
 function iconos(e){ return [].slice.call(e.querySelectorAll('i,span,svg')).map(cls).join(' '); }
 function etiqueta(e){ return [txt(e), e.title || '', e.id || '', e.getAttribute('aria-label') || '',
   e.getAttribute('onclick') || '', e.getAttribute('href') || '', cls(e), iconos(e)].join(' '); }
 function clase(e){ var t = etiqueta(e); if (PELIGRO.test(t)) return 'peligro';
   if (/^(s[ií]|yes|ok|no)$/i.test(txt(e)) || e.closest('.ui-confirm-dialog, .ui-confirmdialog, [role=alertdialog]')) return 'peligro'; if (CONF.test(t)) return 'confirmar';
   if (DESC.test(t)) return 'descargar'; if (VER.test(t)) return 'ver'; return 'otro'; }
 function enPaginador(e){ return !!e.closest('.ui-paginator, .pagination, [class*=paginator], [class*=pagination], .dataTables_paginate'); }
 function tablas(){ return [].slice.call(document.querySelectorAll('table')).filter(vis); }
 function esDatos(tb){ var t = tb.closest('table'); return !!(tb.closest('.ui-datatable, .dataTable, .ui-treetable, [role=grid]') ||
   (t && /table|grid|datos/i.test(cls(t))) || tb.rows.length > 5); }
 function fila(e){ var tr = e.closest('tr'); if (!tr) return null; var tb = tr.closest('tbody'); if (!tb || !esDatos(tb)) return null;
   var fs = [].slice.call(tb.children).filter(function(x){ return x.tagName === 'TR' && vis(x); });
   return {f: fs.indexOf(tr), t: tablas().indexOf(tr.closest('table')) + 1}; }
 function nombreIcono(e){ var m = /(?:pi|fa)-([a-z-]+)/.exec(iconos(e) + ' ' + cls(e)); return m ? 'botón ' + m[1] : ''; }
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
   var enNav = function(e){ if (enPaginador(e)) return false; for (var i = 0; i < raiz.length; i++) if (raiz[i].contains(e)) return true; return false; };
   var cuenta = {}, out = [];
   var sel = 'a, [role=menuitem], [role=tab], button, input[type=button], input[type=submit], [role=button], .ui-row-toggler';
   [].slice.call(document.querySelectorAll(sel)).forEach(function(e){
     if (!vis(e)) return;
     if (e.tagName !== 'A' && e.parentElement && e.parentElement.closest('a, button')) return;       // (parte de otro)
     if ((e.getAttribute('role') === 'menuitem' || e.getAttribute('role') === 'tab') && e.tagName !== 'A' &&
         e.querySelector('a, button')) return;                                                        // (el enlace de adentro basta)
     var pag = enPaginador(e), c = clase(e), t = txt(e);
     if (t.length <= 2 && (e.title || e.getAttribute('aria-label'))) t = e.title || e.getAttribute('aria-label');
     var boton = e.tagName !== 'A' && !/menuitem|tab/.test(e.getAttribute('role') || '');
     var pre = '';
     if (pag) {                                       // de la paginación SOLO «página siguiente» (= ver la página 2)
       if (!/next|siguiente/i.test(etiqueta(e)) || /disabled/.test(cls(e))) return;
       c = 'ver'; t = 'página siguiente'; pre = 'tabla ' + (tablas().indexOf((e.closest('.ui-datatable, .dataTables_wrapper') || document).querySelector('table')) + 1) + ' > ';
     }
     if (c === 'peligro') return;
     if (!t) t = nombreIcono(e);
     if (!t || t.length > 80) return;
     if (boton && c === 'otro') return;               // botones sin función clara: solo se anotan en «campos»
     var fr = pag ? null : fila(e);
     if (fr && fr.f >= 0) {                            // dentro de una tabla: solo las 2 primeras filas (1 si pide permiso)
       if (fr.f >= (c === 'confirmar' ? 1 : 2)) return;
       pre = 'tabla ' + fr.t + ' fila ' + (fr.f + 1) + ' > ';
     }
     var li = e.closest('li');
     if (li && e.tagName === 'A' && li.querySelector(':scope > ul, :scope > div > ul, :scope > .ui-submenu-list')) return; // desplegable
     var ruta = [], p = e.parentElement;
     if (!pre) while (p) { if (p.tagName === 'LI' && p.parentElement) { var ha = p.querySelector(':scope > a, :scope > button, :scope > div > a');
         if (ha && ha !== e) ruta.unshift(txt(ha)); } p = p.parentElement; }
     var base = pre + ruta.concat([t]).join(' > ');
     cuenta[base] = (cuenta[base] || 0) + 1;
     var nav = enNav(e);
     var js = e.tagName !== 'A' || sinDestino(e) || (nav && !!e.getAttribute('onclick'));   // menú con onclick: se le hace clic
     if (js && e.tagName === 'A' && !e.getAttribute('onclick') && !nav && !e.id && !pag && !fr && sinDestino(e) && c !== 'confirmar'
         && !/commandlink|ui-tabs|tab/.test(cls(e) + ' ' + (e.parentElement ? cls(e.parentElement) : ''))) return;   // ancla suelta
     out.push({e: e, k: base + (cuenta[base] > 1 ? ' #' + cuenta[base] : ''), t: t, js: js, nav: nav,
               href: (e.tagName === 'A' && !sinDestino(e)) ? e.href : '', c: c});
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
   var tips = ic.map(tipFijo);                       // (un nombre que se repite es de la barra entera, no del icono)
   ic.forEach(function(e, n){ var t = tips[n] && tips.indexOf(tips[n]) === tips.lastIndexOf(tips[n]) ? tips[n] : '';
     out.push({e: e, k: 'icono ' + (n + 1), t: t || 'icono ' + (n + 1), js: true, nav: true, href: '', c: 'ver'}); });
   return out; }
 // nombre de un icono sin letras: el que muestra al pasar el ratón (Pág Publicas, Configuración...)
 var ATR_TIP = ['data-original-title', 'data-bs-original-title', 'data-tooltip', 'data-title', 'data-tip', 'data-hint',
                'ptooltip', 'mattooltip', 'tooltip', 'title', 'aria-label', 'alt'];
 function tipFijo(e){ for (var p = e, n = 0; p && n < 4 && p !== document.body; p = p.parentElement, n++) {
     for (var i = 0; i < ATR_TIP.length; i++) { var v = (p.getAttribute && p.getAttribute(ATR_TIP[i]) || '').replace(/\s+/g, ' ').trim();
       if (v && v.length <= 60) return v; } }
   return ''; }
 var SEL_TIP = '.ui-tooltip, .p-tooltip, [role=tooltip], .tooltip, .mat-tooltip, .mdc-tooltip, .tippy-box, [class*=tooltip], [class*=Tooltip]';
 function tipsVisibles(){ return [].slice.call(document.querySelectorAll(SEL_TIP)).filter(vis).map(txt)
     .filter(function(t){ return t && t.length <= 60; }); }
 ex.pasar = function(k){ var l = lista(); ex.tipsAntes = tipsVisibles();
   for (var i = 0; i < l.length; i++) if (l[i].k === k) { var e = l[i].e;
     ['pointerover', 'pointerenter', 'mouseover', 'mouseenter', 'mousemove'].forEach(function(t){
       try { e.dispatchEvent(new MouseEvent(t, {bubbles: t.indexOf('enter') < 0, cancelable: true, view: window})); } catch (x) {} });
     ex.pasado = e; return true; } return false; };
 ex.leerTip = function(){ var antes = ex.tipsAntes || [], t = tipsVisibles().filter(function(x){ return antes.indexOf(x) < 0; })[0] || '';
   var e = ex.pasado; ex.pasado = null;
   if (e) ['pointerout', 'pointerleave', 'mouseout', 'mouseleave'].forEach(function(n){
     try { e.dispatchEvent(new MouseEvent(n, {bubbles: n.indexOf('leave') < 0, cancelable: true, view: window})); } catch (x) {} });
   return t; };
 function pulsar(e){ try { ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(function(t){
     e.dispatchEvent(new MouseEvent(t, {bubbles: true, cancelable: true, view: window})); }); } catch (x) { try { e.click(); } catch (y) {} } }
 ex.nvis = function(){ return [].slice.call(document.querySelectorAll('a')).filter(function(a){ return vis(a) && txt(a); }).length; };
 // ir a una dirección haciendo clic en su entrada del menú (como lo haría la persona)
 ex.irMenu = function(ruta){ var a = [].slice.call(document.querySelectorAll('a[href]')).filter(function(x){
     try { return new URL(x.href, location.href).pathname === ruta && !peligroso(x); } catch (e) { return false; } })[0];
   if (!a) return false; var p = a.parentElement;
   while (p && p !== document.body) { if (p.tagName === 'UL' || p.tagName === 'DIV') { if (getComputedStyle(p).display === 'none') p.style.display = 'block'; } p = p.parentElement; }
   if (a.target === '_blank') a.target = '_self'; a.click(); return true; };
 // campos, botones y tablas de la pantalla (para saber qué se puede llenar, buscar o descargar)
 function nombreCampo(i){ var id = i.id || '', base = id.replace(/_(input|focus)$/, ''), l = null;
   [id, base, base + '_focus', base + '_input'].some(function(x){ if (!x) return false;
     try { l = document.querySelector('label[for="' + x.replace(/"/g, '') + '"]'); } catch (e) { l = null; } return !!l; });
   var t = l ? txt(l) : (i.getAttribute('placeholder') || i.getAttribute('aria-label') || i.title || '');
   if (!t) { var c = i.closest('.p-col-12, .p-field, .field, .form-group, td, .ui-g-12'); if (c) { var ll = c.querySelector('label'); if (ll) t = txt(ll); } }
   return (t || i.name || id).replace(/\s+/g, ' ').trim().slice(0, 80); }
 ex.campos = function(){
   var campos = [], vistos = {}, botones = {}, tabs = [];
   [].slice.call(document.querySelectorAll('input, select, textarea')).forEach(function(i){
     var tipo = (i.tagName === 'INPUT' ? (i.type || 'text') : i.tagName).toLowerCase();
     if (/hidden|submit|button|image|reset/.test(tipo) || /_focus$|_filter$/.test(i.id || '')) return;
     var visible = vis(i) || (i.tagName === 'SELECT' && i.closest('.ui-selectonemenu') && vis(i.closest('.ui-selectonemenu')));
     if (!visible || i.closest('thead, .ui-column-filter, .ui-paginator, .layout-menu-wrapper, .layout-menu-container, .topbar, nav, .mobile-search') ||
         /:filter$/.test(i.id || '')) return;
     if (tipo === 'checkbox' || tipo === 'radio') { var g = i.closest('table, .ui-selectmanycheckbox, .ui-selectoneradio, fieldset');
       if (g && g.querySelectorAll('input[type=' + tipo + ']').length > 3) { if (g.__ex) return; g.__ex = 1;
         var ops = [].slice.call(g.querySelectorAll('label')).map(txt).filter(Boolean);
         campos.push({n: nombreCampo(g.querySelector('input')) || 'opciones', tipo: 'lista de ' + ops.length + ' casillas', ops: ops.slice(0, 15)}); return; } }
     var n = nombreCampo(i), k = n + '|' + tipo; if (vistos[k]) return; vistos[k] = 1;
     var d = {n: n, tipo: tipo};
     if (i.tagName === 'SELECT') d.ops = [].slice.call(i.options).map(function(o){ return (o.text || '').trim(); }).filter(Boolean).slice(0, 25);
     if (i.required || /\*/.test(n)) d.obligatorio = true;
     campos.push(d); });
   [].slice.call(document.querySelectorAll('button, input[type=button], input[type=submit], a.ui-commandlink, a[onclick], [role=button]')).forEach(function(b){
     if (!vis(b) || b.closest('.layout-menu, nav, .ui-paginator, #topbar-menu')) return;
     var t = (txt(b) || b.title || b.getAttribute('aria-label') || nombreIcono(b) || '').slice(0, 60); if (!t) return;
     var c = clase(b), k = t + '|' + c; botones[k] = botones[k] || {n: t, clase: c, veces: 0}; botones[k].veces++; });
   var tbs = [];
   [].slice.call(document.querySelectorAll('.ui-datatable, .dataTables_wrapper, table')).forEach(function(w){
     if (w.tagName === 'TABLE' && w.closest('.ui-datatable, .dataTables_wrapper')) return;
     var t = w.tagName === 'TABLE' ? w : [].slice.call(w.querySelectorAll('table')).sort(function(a, b){
       return (b.tBodies[0] ? b.tBodies[0].rows.length : 0) - (a.tBodies[0] ? a.tBodies[0].rows.length : 0); })[0];
     if (!t || !vis(t)) return;
     var tb = t.tBodies[0]; if (!tb || !esDatos(tb)) return;
     var cols = [].slice.call((w.tagName === 'TABLE' ? w : w).querySelectorAll('thead th')).map(function(th){
       var x = th.querySelector('.ui-column-title'); return txt(x || th).slice(0, 50); })
       .filter(function(c, i, l){ return c && l.indexOf(c) === i; });
     var pg = w.querySelector('.ui-paginator-current, .dataTables_info');
     tbs.push({columnas: cols, filas: [].slice.call(tb.rows).filter(vis).length, total: pg ? txt(pg) : '',
               filtros: [].slice.call(t.querySelectorAll('thead input, thead select')).length}); });
   [].slice.call(document.querySelectorAll('[role=tab]')).forEach(function(x){ if (vis(x)) tabs.push(txt(x).slice(0, 60)); });
   return JSON.stringify({campos: campos.slice(0, 120), botones: Object.keys(botones).map(function(k){ return botones[k]; }).slice(0, 80),
                          tablas: tbs.slice(0, 15), pestanas: tabs.slice(0, 30)}); };
 ex.items = function(){ return JSON.stringify(lista().map(function(x){ return {k: x.k, t: x.t, js: x.js, nav: x.nav, href: x.href, c: x.c}; })); };
 ex.click = function(k){ var l = lista(); for (var i = 0; i < l.length; i++) if (l[i].k === k) {
     try { l[i].e.scrollIntoView({block: 'center'}); } catch (x) {} if (l[i].e.tagName === 'A' && l[i].e.target === '_blank') l[i].e.target = '_self'; if (/^icono /.test(k)) pulsar(l[i].e); else l[i].e.click(); return true; } return false; };

 ex.menu = function(){ var c = document.querySelector('nav, aside, .layout-menu, .layout-sidebar, [role=navigation], .ui-panelmenu, .ui-menu, [class*=menu]');
   return c ? c.outerHTML.replace(/\s+/g, ' ').slice(0, 9000) : '(no encontré ningún menú en la pantalla)'; };

 // ---- lo que hay en pantalla
 ex.estado = function(){
   var enl = [].slice.call(document.querySelectorAll('a[href], area[href], iframe[src], frame[src]')).map(function(a){
     var h = a.href || a.src; return {h: h, t: (a.tagName === 'A' ? txt(a) : (a.title || '')).slice(0, 200), p: a.tagName === 'A' && peligroso(a)}; });
   var pr = document.querySelector('.layout-content, .layout-main-content, main, [role=main], #content, .content') || document.body;
   return JSON.stringify({url: location.href, titulo: document.title, texto: (document.body ? document.body.innerText : ''),
     principal: pr ? pr.innerText : '',
     enlaces: enl, abiertos: ex.abiertos.splice(0, ex.abiertos.length)}); };
})();
""".replace("%PELIGRO%", json.dumps(PELIGRO)).replace("%CONF%", json.dumps(CONFIRMAR))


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
        self._memoria()

    def _memoria(self) -> None:
        self.huellas: set = set()                 # (dirección, huella del contenido) ya guardadas
        self.fallos_mod: dict[str, int] = {}      # módulos (primera carpeta de la dirección) que no dejan entrar
        self.mod_bloqueados: set[str] = set()
        self.respuestas: dict[str, bool] = {}     # «¿hago clic en Editar...?» contestadas
        self.no_preguntar: dict[str, bool] = {}   # por tipo: True = sí a todos, False = no a todos
        self.entradas_aqui = 0
        self.ya_en = ""
        self.nombres_icono: dict[str, str] = {}   # «icono 1» -> «Pág Publicas» (lo que dice al pasar el ratón)
        self.nav_k: set[str] = set()              # clics que son del menú del sitio (no de una pantalla)
        self.pedir_confirmacion = getattr(self, "pedir_confirmacion", None)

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

    def entrar(self, limpiar: bool = False) -> tuple[bool, str]:
        aj = self.aj
        if not aj.login_url:
            return True, ""
        self.logueado = False
        if limpiar:                   # solo la primera vez: después se conservan las sesiones de cada módulo
            self.borrar_cookies()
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
        bien, msg = self.entrar(limpiar=True)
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
        if self.entradas_aqui:
            self.mensajes.append(f"En {self.entradas_aqui} pantalla(s) el sitio pidió la clave y el programa la puso "
                                 "ahí mismo.")
        if self.mod_bloqueados:
            self.mensajes.append("Estas partes del sitio piden entrar aparte y no dejaron (quedan anotadas, sin "
                                 "insistir): " + ", ".join(f"/{m}/" for m in sorted(self.mod_bloqueados)))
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
        self.idx.db.execute("UPDATE paginas SET estado='repetido', nota='Lleva a una pantalla ya guardada' "
                            "WHERE url=? AND estado='pendiente'", (url,))

    def pausa(self):
        self.dormir(self.aj.espera)

    # ---------------------------------------------- sesión más inteligente
    @staticmethod
    def modulo(url: str) -> str:
        """Primera carpeta de la dirección (en SmartGob cada una es un módulo con su propia sesión)."""
        partes = [x for x in urllib.parse.urlsplit(url).path.split("/") if x]
        return partes[0] if len(partes) > 1 else ""

    def se_sigue(self, url: str, texto: str = "") -> bool:
        if self.modulo(url) in getattr(self, "mod_bloqueados", ()):
            return False
        return super().se_sigue(url, texto)

    def esperar_nav(self, antes: str, maximo: float = 30) -> None:
        """Después de un clic que lleva a otra dirección: espera a que cargue."""
        fin = time.monotonic() + maximo
        while time.monotonic() < fin and not self.parar():
            self.dormir(0.3)
            h = self.js("location.href + '|' + document.readyState", 3)
            if isinstance(h, str) and not h.startswith(antes + "|") and h.endswith("|complete"):
                break
        self.quietud(8)

    def ir_por_menu(self, url: str) -> bool:
        """Si la dirección es de OTRO módulo, se llega haciendo clic en su entrada del menú (como la persona),
        porque abrirla escrita hace que el sitio pida la clave otra vez."""
        actual = str(self.js("location.href") or "")
        if not actual or self.modulo(actual) == self.modulo(url):
            return False
        if not self.js(f"window.__ex ? window.__ex.irMenu({json.dumps(urllib.parse.urlsplit(url).path)}) : false"):
            return False
        self.anotar(f"POR EL MENÚ a {url}")
        self.esperar_nav(actual)
        return True

    def entrar_aqui(self) -> bool:
        """El sitio mostró la entrada en esta misma pantalla: se ponen las credenciales AQUÍ (sin ir a la
        primera página ni borrar nada), así ese módulo queda con sesión."""
        aj = self.aj
        if not (aj.usuario and aj.clave) or not self.hay_clave():
            return False
        if aj.panel:
            if self.js(f"window.__ex.panel({json.dumps(aj.panel)})") != "sin-panel":
                self.dormir(0.8)
        r = self.js(f"window.__ex.rellenar({json.dumps(aj.usuario)}, {json.dumps(aj.clave)})")
        if r not in ("click", "submit"):
            return False
        self.dormir(1.0)
        self.quietud(15)
        if self.sesion_perdida():
            return False
        self.entradas_aqui += 1
        self.logueado = True
        self.anotar(f"ENTRÓ AHÍ MISMO: {self.js('location.href')}")
        return True

    def recuperar(self, url: str) -> bool:
        """El sitio pidió la clave al abrir `url`. Primero se entra ahí mismo; si no, por la entrada principal."""
        if self.entrar_aqui():
            actual = web.normalizar(str(self.js("location.href") or ""))
            if urllib.parse.urlsplit(actual).path == urllib.parse.urlsplit(url).path:
                return True
            if not self.ir_por_menu(url):
                self.cargar(url)
            if not self.sesion_perdida():
                return True
        if self.fallos_mod.get(self.modulo(url), 0) >= 1 and self.modulo(url) != self.modulo(self.aj.login_url or ""):
            return False        # ese módulo ya no dejó entrar una vez: no se vuelve a la entrada principal por él
        if not self.reentrar():
            return False
        if not self.ir_por_menu(url):
            self.cargar(url)
        return not self.sesion_perdida()

    def fallo_modulo(self, url: str) -> None:
        mod = self.modulo(url)
        if not mod:
            return
        self.fallos_mod[mod] = self.fallos_mod.get(mod, 0) + 1
        if self.fallos_mod[mod] >= 2 and mod not in self.mod_bloqueados:
            self.mod_bloqueados.add(mod)
            self.anotar(f"MÓDULO /{mod}/ no deja entrar: no se insiste con sus páginas")
            p = urllib.parse.urlsplit(url)
            self.idx.db.execute("UPDATE paginas SET estado='error', nota=? WHERE estado='pendiente' AND url LIKE ?",
                                (f"Esta parte del sitio (/{mod}/) pide entrar aparte y no dejó; ábrala a mano si la "
                                 "necesita.", f"{p.scheme}://{p.netloc}/{mod}/%"))
            self.idx.confirmar()

    def cargar_con_sesion(self, url: str) -> bool:
        if self.modulo(url) in self.mod_bloqueados:
            return False
        if self.ya_en == url and not self.sesion_perdida():
            self.ya_en = ""              # ya estamos en esa pantalla, recién entrada: no se recarga
            return True
        self.ya_en = ""
        if not self.ir_por_menu(url):
            self.cargar(url)
        if not (self.con_sesion and self.sesion_perdida()):
            return True
        self.anotar(f"SESIÓN PEDIDA al abrir {url}: se ponen las credenciales")
        if self.recuperar(url):
            return True
        self.fallo_modulo(url)
        return False

    def clic_k(self, k: str) -> bool:
        """Clic en un elemento por su nombre. Si es un icono que abre/cierra el menú y lo cerró, se pulsa otra vez."""
        icono = k.startswith("icono ")
        antes = self.js("window.__ex.nvis()") if icono else 0
        if not self.js(f"window.__ex.click({json.dumps(k)})"):
            return False
        self.dormir(0.3)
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
            self.quietud(6)
        return True

    def nombrar_icono(self, it: dict) -> None:
        """Un icono sin letras de la barra del menú: se le pone el nombre que muestra al pasar el ratón
        (solo se pasa el ratón por encima, no se hace clic)."""
        k = it["k"]
        if not k.startswith("icono ") or k in self.nombres_icono:
            return
        nombre = it.get("t") if it.get("t") and it.get("t") != k else ""
        if not nombre:
            try:
                if self.js(f"window.__ex.pasar({json.dumps(k)})"):
                    self.dormir(0.7)
                    nombre = str(self.js("window.__ex.leerTip()") or "").strip()
            except Exception:  # noqa: BLE001
                nombre = ""
        self.nombres_icono[k] = nombre[:60] or k
        if nombre:
            self.anotar(f"ICONO {k} se llama «{nombre}»")

    def ruta_menu(self, camino: list[str]) -> list[str]:
        """El camino de clics en palabras del sitio: icono > grupo > opción (solo si empieza en el menú del sitio)."""
        if not camino or camino[0] not in self.nav_k:
            return []
        ruta = []
        for k in camino:
            if k.startswith("icono "):
                ruta.append(self.nombres_icono.get(k) or k)
                continue
            for parte in k.split(" > "):
                parte = re.sub(r" #[0-9]+$", "", parte).strip()
                if parte and (not ruta or ruta[-1] != parte):
                    ruta.append(parte)
        return ruta

    def capturar(self, base: str, camino: list[str], prof: int, padre: str, texto_enlace: str) -> None:
        d = self.js_json("window.__ex.estado()")
        if not d:
            return
        real = web.normalizar(d["url"]) or base
        cambio = real != web.normalizar(base)
        clave = real if (cambio or not camino) else f"{real}#menu={' / '.join(camino)}"
        if clave in self.visitados:
            return "ya"
        principal = re.sub(r"\s+", " ", d.get("principal") or d.get("texto") or "")[:40000]
        huella = (urllib.parse.urlsplit(real).path, hashlib.sha1(principal.encode("utf-8", "replace")).hexdigest())
        if principal.strip() and huella in self.huellas:     # misma pantalla con el mismo contenido: no se repite
            self.visitados.add(clave)
            return "dup"
        self.huellas.add(huella)
        self.visitados.add(clave)
        ruta = self.ruta_menu(camino)
        paso = (ruta[-1] if ruta else re.sub(r" #[0-9]+$", "", camino[-1].split(" > ")[-1])) if camino else ""
        titulo = (d.get("titulo") or "").strip() or paso or texto_enlace or real
        if camino:
            titulo = f"{paso} ({titulo})" if d.get("titulo") else paso
        html = self._html()
        nombre = nucleo._archivo_pagina(clave)
        (self.carpeta / "paginas" / nombre).write_text(
            f'<!-- {clave} -->\n<base href="{real}">\n' + html, encoding="utf-8", errors="replace")
        self.idx.agregar(clave, prof, padre, texto_enlace, "pagina")
        self.idx.guardar_texto(clave, titulo, d.get("texto", ""))
        self.idx.marcar(clave, "bien", titulo=titulo[:300], archivo=f"paginas/{nombre}",
                        nota="Pantalla que aparece al hacer clic: " + " > ".join(ruta or camino) if camino and not cambio else "",
                        bytes_=len(html), clase="pagina")
        self.idx.poner_menu(clave, ruta)
        self.estados += 1
        self.guardar_campos(clave, titulo)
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
        return "nuevo"

    def guardar_campos(self, clave: str, titulo: str) -> None:
        """Anota los cuadros para llenar, botones y tablas de la pantalla (no toca nada)."""
        c = self.js_json("window.__ex ? window.__ex.campos() : null")
        if not isinstance(c, dict):                # (se guarda aunque esté vacío: así se sabe que se revisó)
            return
        try:
            self.idx.guardar_campos(clave, titulo, c)
        except Exception:  # noqa: BLE001
            pass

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
        if self.capturar(base, camino, prof, base, texto_enlace) == "dup":
            self.anotar(f"REPETIDA (mismo contenido) {base} camino={camino}: no se vuelve a recorrer")
            return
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
            if it.get("href") and self.modulo(it["href"]) in self.mod_bloqueados:
                continue
            if it["nav"]:
                self.nav_k.add(it["k"])
                self.nombrar_icono(it)
            if it.get("c") == "confirmar" and not self.confirmar_clic(it["k"], base):
                self.anotar(f"SIN PERMISO (no se hizo clic): {it['k']}")
                continue
            clics[0] += 1
            self.avisar(self.estados, self.aj.max_paginas, "clic en: " + it["k"])
            self.pausa()
            antes = web.normalizar(str(self.js("location.href") or ""))
            if not self.clic_k(it["k"]):
                self.anotar(f"CLIC no encontró: {it['k']}")
                continue
            self.dormir(0.3)
            self.quietud(6)
            despues = web.normalizar(str(self.js("location.href") or ""))
            self.anotar(f"CLIC {it['k']}: dirección {'cambió a ' + despues if despues != antes else 'igual'}")
            if despues and not web.mismo_sitio(despues, self.aj.inicio, self.aj.subdominios):
                self.anotar(f"SALIÓ DEL SITIO con ese clic ({despues}): se vuelve")
                if not self.abrir_camino(base, camino):
                    return
                continue
            if self.con_sesion and self.sesion_perdida():            # el sitio pidió la clave con ese clic
                self.anotar(f"SESIÓN PEDIDA con el clic en {it['k']}")
                if self.entrar_aqui():                                # se entra ahí mismo; esa pantalla va a la lista
                    self.a_la_lista(str(self.js("location.href") or ""), prof, base, it["t"],
                                    self.ruta_menu(camino + [it["k"]]))
                elif despues:
                    self.fallo_modulo(despues)       # (al volver, si la pantalla de antes también pide clave, se entra)
                if not self.abrir_camino(base, camino):
                    return
                continue
            if despues and despues != antes:          # llevó a OTRA pantalla: va a la lista y se recorre aparte
                self.a_la_lista(despues, prof, base, it["t"], self.ruta_menu(camino + [it["k"]]))
                if not self.abrir_camino(base, camino):
                    return
                continue
            self.explorar_estado(base, camino + [it["k"]], prof, it["k"], clics)
            if self.parar():
                return
            if not self.abrir_camino(base, camino):              # volver a la pantalla de antes
                return

    def a_la_lista(self, url: str, prof: int, padre: str, texto: str, ruta: list[str] | None = None) -> None:
        url = web.normalizar(url)
        limite = self.aj.profundidad
        if not url or (limite and prof + 1 > limite) or not self.se_sigue(url, texto):
            return
        if self.idx.agregar(url, prof + 1, padre, texto[:200], "pagina"):
            self.anotar(f"LLEVA A {url}: queda en la lista para recorrerla")
        self.idx.poner_menu(url, ruta or [])
        self.idx.confirmar()

    def confirmar_clic(self, k: str, base: str) -> bool:
        """Botones como Editar / Iniciar / Nuevo / Siguiente: solo con permiso de la persona.
        (Aunque diga que sí, el programa NUNCA pulsa Guardar, Enviar, Eliminar, Firmar...)."""
        etiqueta = k.split(" > ")[-1]
        tipo = next((n for n, rx in TIPOS_CONF if re.search(rx, etiqueta, re.I)), "otro")
        if tipo in self.no_preguntar:
            return self.no_preguntar[tipo]
        clave = f"{urllib.parse.urlsplit(base).path}|{re.sub(r' #[0-9]+$', '', etiqueta)}"
        if clave in self.respuestas:
            return self.respuestas[clave]
        if self.pedir_confirmacion is None:
            return False
        titulo = str(self.js("document.title") or base)
        r = self.pedir_confirmacion(etiqueta, titulo, tipo)      # 'si', 'no', 'si_todos', 'no_todos'
        si = r in ("si", "si_todos")
        if r in ("si_todos", "no_todos"):
            self.no_preguntar[tipo] = si
        self.respuestas[clave] = si
        self.anotar(f"PREGUNTA «{etiqueta}» en {titulo}: {r}")
        return si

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


def explorar_navegador(aj: nucleo.Ajustes, t=None, continuar: bool = True, pedir_manual=None,
                       pedir_confirmacion=None) -> dict:
    """Se llama desde la ventana (hilo principal)."""
    ex = ExploradorNavegador(aj, t, pedir_manual)
    ex.pedir_confirmacion = pedir_confirmacion
    return ex.correr(continuar)
