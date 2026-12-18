"""Árbol de pantallas: de dónde sale cada pantalla y qué se puede hacer en ella (sin ventana).

Sale de lo que ya guardó el recorrido (páginas + campos y botones). No se navega de nuevo.
Cada pantalla queda como:
  - Trámite: tiene botones para crear, iniciar, editar, guardar, enviar, aprobar... (el programa no los tocó)
  - Reporte: deja descargar o generar reportes (PDF, Excel)
  - Consulta: tablas, búsquedas o datos para mirar
  - Solo menú: lleva a otras pantallas
  - No deja entrar: el sitio no la abrió con esta cuenta
  - Sin revisar: quedó en la lista y no se llegó
"""
from __future__ import annotations

import re
import urllib.parse

TRAMITE = re.compile(r"guardar|grabar|enviar|aprobar|firmar|rechazar|pagar|anular|eliminar|borrar|finalizar|"
                     r"reasignar|devolver|archivar|notificar|subir|dar\s*de\s*baja|registrar|solicitar|iniciar|"
                     r"nuev[oa]|crear|agregar|a[ñn]adir|editar|modificar|actualizar|ingresar", re.I)
GENERICO = re.compile(r"salir|cerrar\s*sesi|log\s*out|sign\s*out|cancelar|aceptar|continuar|cerrar$|^x$|"
                      r"buscar|limpiar|men[uú]|inicio|ayuda", re.I)
TIPOS = ["Trámite", "Reporte", "Consulta", "Solo menú", "No deja entrar", "Sin revisar"]


def _nombre(f: dict) -> str:
    t = (f.get("titulo") or "").strip() or (f.get("texto_enlace") or "").strip()
    if t:
        return t
    u = urllib.parse.urlsplit(f.get("url", ""))
    return (u.path.rstrip("/").split("/")[-1] or u.netloc or f.get("url", ""))


def _botones_comunes(campos: list[dict]) -> set[str]:
    """Botones que salen en casi todas las pantallas (barra de arriba): no dicen nada de cada una."""
    if len(campos) < 5:
        return set()
    cuenta: dict[str, int] = {}
    for c in campos:
        for n in {b.get("n", "") for b in c.get("botones", [])}:
            cuenta[n] = cuenta.get(n, 0) + 1
    return {n for n, k in cuenta.items() if k >= 0.6 * len(campos)}


def que_se_hace(datos: dict | None, comunes: set[str] = frozenset()) -> dict:
    """Clasifica una pantalla por sus botones, campos y tablas."""
    datos = datos or {}
    tram, rep, ver = [], [], []
    for b in datos.get("botones", []):
        n = (b.get("n") or "").strip()
        if not n or n in comunes:
            continue
        c = b.get("clase")
        if c == "descargar" or re.search(r"reporte|excel|pdf|imprimir|exportar|descargar", n, re.I):
            rep.append(n)
        elif c == "confirmar" or (TRAMITE.search(n) and not GENERICO.search(n)):
            tram.append(n)
        elif c in ("ver", "otro") and not GENERICO.search(n):
            ver.append(n)
    tablas = datos.get("tablas", [])
    campos = datos.get("campos", [])
    if tram:
        tipo = "Trámite"
    elif rep:
        tipo = "Reporte"
    elif tablas or ver or campos:
        tipo = "Consulta"
    else:
        tipo = "Solo menú"
    mirar = [f"tabla ({', '.join(t.get('columnas', [])[:6]) or 'sin títulos'})" for t in tablas[:3]] + ver
    return {"tipo": tipo, "tramites": list(dict.fromkeys(tram)), "reportes": list(dict.fromkeys(rep)),
            "mirar": list(dict.fromkeys(mirar)),
            "campos": [c.get("n", "") + (" *" if c.get("obligatorio") else "") for c in campos if c.get("n")]}


def _ruta_menu(f: dict) -> list[str]:
    """Camino del menú del sitio con el que se llegó (icono > grupo > opción). En recorridos de antes de la 3.6
    no se guardaba: se saca de la dirección del estado («...#menu=icono 1 / Planificación > Reportes»)."""
    m = (f.get("menu") or "").strip()
    if not m and "#menu=" in (f.get("url") or ""):
        m = f["url"].split("#menu=", 1)[1].replace(" / ", " > ")
    ruta = []
    for parte in m.split(" > "):
        parte = re.sub(r" #[0-9]+$", "", parte).strip()
        if parte and (not ruta or ruta[-1] != parte):
            ruta.append(parte)
    return ruta


def armar(filas: list[dict], campos: list[dict]) -> list[dict]:
    """Lista en orden de árbol: cada fila con su nivel, nombre, tipo y lo que se puede hacer.
    Lo que se abrió con el menú del sitio cuelga de su camino: icono > grupo > opción > pantalla
    (los grupos que solo despliegan opciones salen como «Solo menú»)."""
    pags = [f for f in filas if f.get("clase", "pagina") == "pagina"]
    por_url = {f["url"]: f for f in pags}
    datos = {c["url"]: c for c in campos}
    comunes = _botones_comunes(campos)
    # nodos: uno por pantalla y uno por cada grupo del menú que no tiene pantalla propia
    nodos: dict[str, dict] = {}
    raices: list[str] = []
    for f in pags:
        nodos["u:" + f["url"]] = {"f": f, "nombre": "", "hijos": []}
    por_camino: dict[tuple, str] = {}

    def colgar(hijo: str, padre: str | None) -> None:
        (nodos[padre]["hijos"] if padre else raices).append(hijo)

    for f in pags:
        p = f.get("padre") or ""
        ancla = "u:" + p if p and p in por_url and p != f["url"] else None
        ruta = _ruta_menu(f)
        previa = _ruta_menu(por_url[p]) if ancla else []
        if previa and ruta[:len(previa)] == previa:       # (el camino de la pantalla de arriba ya está puesto)
            ruta = ruta[len(previa):]
        yo = "u:" + f["url"]
        if not ruta:
            colgar(yo, ancla)
            continue
        arriba = ancla
        for n in range(1, len(ruta)):          # grupos del camino (se crean si no tienen pantalla propia)
            k = (ancla, tuple(ruta[:n]))
            if k not in por_camino:
                g = f"g:{len(nodos)}"
                nodos[g] = {"f": None, "nombre": ruta[n - 1], "hijos": []}
                colgar(g, arriba)
                por_camino[k] = g
            arriba = por_camino[k]
        k = (ancla, tuple(ruta))
        if k in por_camino and por_camino[k].startswith("g:"):   # el grupo sí tenía pantalla: se usa esa
            g = por_camino[k]
            nodos[yo]["hijos"] = nodos[g]["hijos"] + nodos[yo]["hijos"]
            hermanos = nodos[arriba]["hijos"] if arriba else raices
            hermanos[hermanos.index(g)] = yo
            del nodos[g]
        elif k in por_camino:                                    # (dos pantallas con el mismo camino)
            colgar(yo, por_camino[k])
            continue
        else:
            colgar(yo, arriba)
        por_camino[k] = yo
        nodos[yo]["nombre"] = ruta[-1]
    salida, vistos = [], set()

    def bajar(nid: str, nivel: int, camino: list[str]) -> None:
        if nid in vistos or nid not in nodos:
            return
        vistos.add(nid)
        nd = nodos[nid]
        f = nd["f"]
        if f is None:
            nombre = nd["nombre"]
            q = {"tipo": "Solo menú", "tramites": [], "reportes": [], "mirar": [], "campos": []}
            url, nota = "", "Grupo del menú del sitio: al abrirlo muestra las opciones de abajo."
        else:
            nombre = _nombre(f)
            if nd["nombre"] and nd["nombre"].lower() not in nombre.lower():
                nombre = f"{nd['nombre']} ({nombre})"
            if f.get("estado") == "bien":
                q = que_se_hace(datos.get(f["url"]), comunes)
            else:
                q = {"tipo": "Sin revisar" if f.get("estado") == "pendiente" else "No deja entrar",
                     "tramites": [], "reportes": [], "mirar": [], "campos": []}
            url, nota = f["url"], f.get("nota") or ""
        ruta = camino + [nombre]
        salida.append({"nivel": nivel, "nombre": nombre, "ruta": " > ".join(ruta), "url": url, "nota": nota, **q})
        for h in nd["hijos"]:
            bajar(h, nivel + 1, ruta)

    for r in raices:
        bajar(r, 0, [])
    for nid in list(nodos):                # (por si quedó algún ciclo)
        bajar(nid, 0, [])
    return salida


def cuentas(arbol: list[dict]) -> dict:
    return {t: sum(1 for a in arbol if a["tipo"] == t) for t in TIPOS}


def texto(arbol: list[dict], limite: int = 1500) -> str:
    """Árbol en texto con sangría, para leerlo o mandarlo a Claude."""
    marca = {"Trámite": "[TRÁMITE]", "Reporte": "[REPORTE]", "Consulta": "[VER]", "Solo menú": "",
             "No deja entrar": "[NO DEJA ENTRAR]", "Sin revisar": "[SIN REVISAR]"}
    L = []
    for a in arbol[:limite]:
        det = []
        if a["tramites"]:
            det.append("se puede: " + ", ".join(a["tramites"][:8]))
        if a["reportes"]:
            det.append("descarga: " + ", ".join(a["reportes"][:5]))
        if a["mirar"] and a["tipo"] != "Trámite":
            det.append("muestra: " + ", ".join(a["mirar"][:3]))
        linea = "  " * a["nivel"] + "- " + a["nombre"][:100]
        if marca[a["tipo"]]:
            linea += " " + marca[a["tipo"]]
        if det:
            linea += " — " + "; ".join(det)
        L.append(linea)
    if len(arbol) > limite:
        L.append(f"- … y {len(arbol) - limite} pantallas más (ver hoja Árbol del Excel)")
    return "\n".join(L)


# ------------------------------------------------------------------ árbol para el navegador
COLORES = {"Trámite": "#c2410c", "Reporte": "#1d4ed8", "Consulta": "#15803d", "Solo menú": "#6b7280",
           "No deja entrar": "#b91c1c", "Sin revisar": "#a16207"}


def anidar(arbol: list[dict]) -> list[dict]:
    """De la lista con niveles a ramas anidadas: [{..., 'hijos': [...]}, ...]."""
    raices, pila = [], []
    for a in arbol:
        n = {k: a[k] for k in ("nombre", "tipo", "tramites", "reportes", "mirar", "campos", "ruta", "url", "nota")}
        n["hijos"] = []
        while pila and pila[-1][0] >= a["nivel"]:
            pila.pop()
        (pila[-1][1]["hijos"] if pila else raices).append(n)
        pila.append((a["nivel"], n))
    return raices


def html(arbol: list[dict], titulo: str = "Sitio", fecha: str = "") -> str:
    """Página que se abre sola en el navegador (sin internet): el sitio al centro y sus ramas."""
    import json
    datos = {"nombre": titulo, "tipo": "centro", "hijos": anidar(arbol), "tramites": [], "reportes": [],
             "mirar": [], "campos": [], "ruta": titulo, "url": "", "nota": ""}
    js = json.dumps(datos, ensure_ascii=False).replace("</", "<\\/")
    k = cuentas(arbol)
    leyenda = "".join(
        f'<label class="ley"><input type="checkbox" data-t="{t}" checked>'
        f'<i style="background:{COLORES[t]}"></i>{t} <b>{n}</b></label>' for t, n in k.items() if n)
    return (PLANTILLA.replace("%TITULO%", _esc(titulo)).replace("%FECHA%", _esc(fecha))
            .replace("%LEYENDA%", leyenda).replace("%COLORES%", json.dumps(COLORES, ensure_ascii=False))
            .replace("%DATOS%", js))


def _esc(s: str) -> str:
    return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


PLANTILLA = r"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Árbol de %TITULO%</title>
<style>
:root{--fondo:#f7f5f0;--panel:#fff;--texto:#1f2937;--suave:#6b7280;--linea:#d6d3cc;--borde:#e5e2da}
@media (prefers-color-scheme:dark){:root{--fondo:#16181d;--panel:#1f2229;--texto:#e5e7eb;--suave:#9ca3af;--linea:#3a3f4a;--borde:#2c3039}}
*{box-sizing:border-box}html,body{margin:0;height:100%;font-family:Segoe UI,system-ui,sans-serif;background:var(--fondo);color:var(--texto)}
header{position:fixed;top:0;left:0;right:0;z-index:3;display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:10px 14px;
 background:var(--panel);border-bottom:1px solid var(--borde)}
header h1{font-size:17px;margin:0 8px 0 0}header small{color:var(--suave)}
#buscar{flex:0 1 260px;padding:7px 10px;border:1px solid var(--borde);border-radius:8px;background:var(--fondo);color:var(--texto);font-size:14px}
button{padding:6px 10px;border:1px solid var(--borde);border-radius:8px;background:var(--fondo);color:var(--texto);cursor:pointer;font-size:13px}
button:hover{border-color:var(--suave)}
.ley{display:inline-flex;align-items:center;gap:5px;font-size:13px;cursor:pointer;user-select:none}
.ley i{width:11px;height:11px;border-radius:50%;display:inline-block}.ley b{color:var(--suave);font-weight:600}
#lienzo{position:fixed;top:0;left:0;right:0;bottom:0;cursor:grab}#lienzo.mueve{cursor:grabbing}
svg{width:100%;height:100%}
.rama{fill:none;stroke:var(--linea);stroke-width:1.6}
.nodo rect{fill:var(--panel);stroke:var(--borde);stroke-width:1.2;rx:10}
.nodo:hover rect{stroke:var(--suave)}.nodo.sel rect{stroke-width:2.6}
.nodo.hallado rect{stroke:#eab308;stroke-width:3}
.nodo text{font-size:13px;fill:var(--texto);pointer-events:none}
.nodo .cnt{font-size:11px;fill:var(--suave)}
.centro rect{fill:#1f2937;stroke:#1f2937}.centro text{fill:#fff;font-weight:600;font-size:15px}
#ficha{position:fixed;right:14px;top:70px;bottom:14px;width:360px;max-width:calc(100% - 28px);z-index:2;overflow:auto;
 background:var(--panel);border:1px solid var(--borde);border-radius:12px;padding:16px;display:none;box-shadow:0 6px 24px rgba(0,0,0,.12)}
#ficha h2{font-size:16px;margin:0 0 4px}#ficha .tipo{display:inline-block;color:#fff;border-radius:6px;padding:2px 8px;font-size:12px;margin:4px 0 10px}
#ficha h3{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--suave);margin:14px 0 4px}
#ficha ul{margin:0;padding-left:18px;font-size:13.5px}#ficha p{margin:0;font-size:13.5px;word-break:break-word}
#ficha .cerrar{position:absolute;right:10px;top:10px}
#ayuda{position:fixed;left:14px;bottom:12px;z-index:2;font-size:12px;color:var(--suave)}
</style></head><body>
<div id="lienzo"><svg id="svg"><g id="mundo"></g></svg></div>
<header><h1>Árbol de %TITULO%</h1><small>%FECHA% · solo se miró: no se llenó, guardó ni envió nada</small>
<input id="buscar" placeholder="Buscar pantalla, botón o campo… (Enter = siguiente)">
<button id="abrirTodo">Abrir todo</button><button id="cerrarTodo">Cerrar todo</button><button id="centrar">Centrar</button>
%LEYENDA%</header>
<aside id="ficha"><button class="cerrar" id="cerrarFicha">✕</button><div id="fichaCont"></div></aside>
<div id="ayuda">Clic en una pantalla: abre sus ramas y su ficha · arrastre para moverse · rueda del ratón para acercar</div>
<script>
var DATOS = %DATOS%, COLOR = %COLORES%;
var ANCHO = 230, ALTO = 34, SEP_X = 300, SEP_Y = 44;
var svg = document.getElementById('svg'), mundo = document.getElementById('mundo');
var vista = {x: 80, y: 0, z: 1}, seleccion = null, ocultos = {};
(function prep(n, p, d){ n.padre = p; n.d = d; n.abierto = d < 1; n.hijos.forEach(function(h){ prep(h, n, d + 1); }); })(DATOS, null, 0);
function visible(n){ return !ocultos[n.tipo] || n.tipo === 'centro'; }
function cuenta(n){ var c = 0; n.hijos.forEach(function(h){ c += 1 + cuenta(h); }); return c; }
function corta(t, m){ return t.length > m ? t.slice(0, m - 1) + '…' : t; }
function hijosVis(n){ return n.abierto ? n.hijos.filter(function(h){ return visible(h) || tieneVis(h); }) : []; }
function tieneVis(n){ return n.hijos.some(function(h){ return visible(h) || tieneVis(h); }); }
function ubicar(){ var hoja = 0;
  (function u(n){ var hs = hijosVis(n); n.x = n.d * SEP_X;
    if (!hs.length){ n.y = hoja * SEP_Y; hoja++; } else { hs.forEach(u); n.y = (hs[0].y + hs[hs.length - 1].y) / 2; } })(DATOS); }
function el(tag, at){ var e = document.createElementNS('http://www.w3.org/2000/svg', tag); for (var k in at) e.setAttribute(k, at[k]); return e; }
function dibujar(){ ubicar(); mundo.innerHTML = ''; var ramas = el('g', {}), nodos = el('g', {}); mundo.appendChild(ramas); mundo.appendChild(nodos);
  (function d(n){ hijosVis(n).forEach(function(h){
      var x1 = n.x + ANCHO, y1 = n.y, x2 = h.x, y2 = h.y, m = (x1 + x2) / 2;
      ramas.appendChild(el('path', {'class': 'rama', d: 'M' + x1 + ',' + y1 + ' C' + m + ',' + y1 + ' ' + m + ',' + y2 + ' ' + x2 + ',' + y2,
        style: h.tipo !== 'centro' && COLOR[h.tipo] ? 'stroke:' + COLOR[h.tipo] + '55' : ''})); d(h); });
    var g = el('g', {'class': 'nodo' + (n.tipo === 'centro' ? ' centro' : '') + (n === seleccion ? ' sel' : '') + (n.hallado ? ' hallado' : ''),
      transform: 'translate(' + n.x + ',' + (n.y - ALTO / 2) + ')', style: 'cursor:pointer;opacity:' + (visible(n) ? 1 : .35)});
    var r = el('rect', {width: ANCHO, height: ALTO, rx: 10}); if (n === seleccion && COLOR[n.tipo]) r.style.stroke = COLOR[n.tipo]; g.appendChild(r);
    if (COLOR[n.tipo]) g.appendChild(el('circle', {cx: 14, cy: ALTO / 2, r: 5, fill: COLOR[n.tipo]}));
    var t = el('text', {x: n.tipo === 'centro' ? 14 : 26, y: ALTO / 2 + 4.5}); t.textContent = corta(n.nombre, n.hijos.length ? 24 : 29); g.appendChild(t);
    if (n.hijos.length){ var c = el('text', {'class': 'cnt', x: ANCHO - 10, y: ALTO / 2 + 4, 'text-anchor': 'end'});
      c.textContent = (n.abierto ? '−' : '+') + ' ' + cuenta(n); if (n.tipo === 'centro') c.style.fill = '#cbd5e1'; g.appendChild(c); }
    var tt = el('title', {}); tt.textContent = n.ruta || n.nombre; g.appendChild(tt);
    g.addEventListener('click', function(ev){ ev.stopPropagation(); if (n.hijos.length) n.abierto = !n.abierto; seleccion = n; ficha(n); dibujar(); });
    nodos.appendChild(g); })(DATOS);
  aplicar(); }
function aplicar(){ mundo.setAttribute('transform', 'translate(' + vista.x + ',' + vista.y + ') scale(' + vista.z + ')'); }
function centrar(n){ n = n || DATOS; var r = svg.getBoundingClientRect(); vista.x = r.width * .3 - (n.x + ANCHO / 2) * vista.z; vista.y = r.height / 2 - n.y * vista.z; aplicar(); }
function lista(t, xs){ return xs && xs.length ? '<h3>' + t + '</h3><ul>' + xs.map(function(x){ return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>' : ''; }
function esc(s){ return String(s).replace(/[&<>"]/g, function(c){ return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; }); }
var EXPLICA = {'Trámite': 'Aquí se inicia, crea, edita o envía algo. El programa vio los botones pero NO los tocó.',
  'Reporte': 'Deja generar o descargar reportes.', 'Consulta': 'Para mirar: tablas, búsquedas o datos.',
  'Solo menú': 'Solo lleva a otras pantallas.', 'No deja entrar': 'Con esta cuenta el sitio no la abrió.',
  'Sin revisar': 'Quedó en la lista y el recorrido no llegó.'};
function ficha(n){ var f = document.getElementById('ficha'); f.style.display = 'block';
  var h = '<h2>' + esc(n.nombre) + '</h2>';
  if (n.tipo === 'centro') h += '<p>' + cuenta(n) + ' pantallas encontradas.</p>';
  else h += '<span class="tipo" style="background:' + COLOR[n.tipo] + '">' + esc(n.tipo) + '</span><p>' + EXPLICA[n.tipo] + '</p>'
    + '<h3>Cómo se llega</h3><p>' + esc(n.ruta) + '</p>' + lista('Trámites que tiene', n.tramites) + lista('Reportes / descargas', n.reportes)
    + lista('Qué muestra', n.mirar) + lista('Campos para llenar (* obligatorio)', n.campos)
    + (n.hijos.length ? lista('Lleva a', n.hijos.map(function(x){ return x.nombre + ' (' + x.tipo + ')'; })) : '')
    + (n.nota ? '<h3>Nota</h3><p>' + esc(n.nota) + '</p>' : '') + (n.url ? '<h3>Dirección</h3><p>' + esc(n.url) + '</p>' : '');
  document.getElementById('fichaCont').innerHTML = h; }
function todos(fn){ (function t(n){ fn(n); n.hijos.forEach(t); })(DATOS); }
var hallados = [], cual = -1;
document.getElementById('buscar').addEventListener('input', function(){ var q = this.value.trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  hallados = []; cual = -1; todos(function(n){ n.hallado = false; });
  if (q.length > 1) todos(function(n){ var s = [n.nombre].concat(n.tramites, n.reportes, n.mirar, n.campos).join(' ').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (n.tipo !== 'centro' && s.indexOf(q) >= 0){ n.hallado = true; hallados.push(n); for (var p = n.padre; p; p = p.padre) p.abierto = true; } });
  dibujar(); });
document.getElementById('buscar').addEventListener('keydown', function(e){ if (e.key !== 'Enter' || !hallados.length) return;
  cual = (cual + 1) % hallados.length; seleccion = hallados[cual]; ficha(seleccion); dibujar(); centrar(seleccion); });
document.getElementById('abrirTodo').onclick = function(){ todos(function(n){ n.abierto = true; }); dibujar(); };
document.getElementById('cerrarTodo').onclick = function(){ todos(function(n){ n.abierto = n.d < 1; }); dibujar(); centrar(); };
document.getElementById('centrar').onclick = function(){ vista.z = 1; centrar(seleccion); };
document.getElementById('cerrarFicha').onclick = function(){ document.getElementById('ficha').style.display = 'none'; };
[].forEach.call(document.querySelectorAll('.ley input'), function(c){ c.onchange = function(){ ocultos[c.dataset.t] = !c.checked; dibujar(); }; });
var lienzo = document.getElementById('lienzo'), arr = null;
lienzo.addEventListener('mousedown', function(e){ arr = {x: e.clientX - vista.x, y: e.clientY - vista.y}; lienzo.classList.add('mueve'); });
window.addEventListener('mousemove', function(e){ if (arr){ vista.x = e.clientX - arr.x; vista.y = e.clientY - arr.y; aplicar(); } });
window.addEventListener('mouseup', function(){ arr = null; lienzo.classList.remove('mueve'); });
lienzo.addEventListener('wheel', function(e){ e.preventDefault(); var f = e.deltaY < 0 ? 1.12 : 1 / 1.12, z = Math.min(2.5, Math.max(.2, vista.z * f));
  vista.x = e.clientX - (e.clientX - vista.x) * z / vista.z; vista.y = e.clientY - (e.clientY - vista.y) * z / vista.z; vista.z = z; aplicar(); }, {passive: false});
dibujar(); centrar(); seleccion = DATOS; ficha(DATOS); dibujar();
</script></body></html>
"""
