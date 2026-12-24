"""Leer la bandeja «Enviados» de Quipux y bajar cada documento con sus anexos (SOLO LEE: no envía, no archiva,
no reasigna ni cambia nada en Quipux).

Es la misma forma que usaba el «Archivador Quipux» de David (v0.8-0.10, probado en el Quipux real):
  - La persona entra con SU usuario en la ventana del navegador y abre la bandeja (Enviados).
  - De esa bandeja se leen sus datos (carpeta, estado, tipo…) con `paginador_reload_obtener_dato` y se le pide a
    Quipux la lista con `cuerpo_paginador.php` por rangos de fechas. Si un rango trae más de una página, se parte
    en dos (hasta llegar a un día); si un solo día tiene más de una página, se separa por tipo de documento.
  - El documento principal: anexos/anexos_descargar_archivo.php?radi_nume=<id>&anex_codigo=&arch_tipo=0 …
    Los anexos: anexos/anexos_lista.php (POST radi_nume=<id>) y el mismo descargar con su código.
"""
from __future__ import annotations

import base64
import datetime as dt
import html as H
import json
import re
import time
from urllib.parse import parse_qs, quote, urlencode, urlparse

from piezas.quipux import QuipuxError, _celdas, _txt, norm

PAUSA = 0.4
ESPERA_BLOQUEO = 25
FRASE_BLOQUEO = "muchas peticiones"

PARAMS_PAGINADOR = ("txt_fecha_desde", "txt_fecha_hasta", "estado", "busqRadicados", "tipoLectura",
                    "slc_tarea_estado", "radi_tipo", "tipoanio")
TIPOS_DOC = (("1", "Oficio"), ("2", "Externo"), ("3", "Memorando"), ("4", "Circular"), ("5", "Acuerdo"),
             ("7", "Carta Ciudadano"), ("8", "Resolucion"), ("9", "Gaceta"))

JS_FETCH = r"""
(async (url, metodo, cuerpo, binario) => {
  const opts = {method: metodo, credentials: 'include'};
  if (cuerpo) { opts.body = cuerpo; opts.headers = {'Content-Type': 'application/x-www-form-urlencoded'}; }
  try {
    const r = await fetch(url, opts);
    const cd = r.headers.get('content-disposition') || '';
    const ct = r.headers.get('content-type') || '';
    const buf = new Uint8Array(await r.arrayBuffer());
    if (binario) {
      let s = ''; const paso = 0x8000;
      for (let i = 0; i < buf.length; i += paso) s += String.fromCharCode.apply(null, buf.subarray(i, i + paso));
      return {ok: r.ok, status: r.status, cd: cd, ct: ct, data: btoa(s), url: r.url};
    }
    let cs = (ct.match(/charset=([^;]+)/i) || [null, 'utf-8'])[1].trim(), txt;
    try { txt = new TextDecoder(cs).decode(buf); } catch (e) { txt = new TextDecoder('utf-8').decode(buf); }
    return {ok: r.ok, status: r.status, cd: cd, ct: ct, data: txt, url: r.url};
  } catch (e) { return {ok: false, status: 0, error: String(e)}; }
})(%s, %s, %s, %s)
"""

# Lee los datos de la bandeja abierta. Busca en todos los marcos de la ventana (Quipux la muestra en «mainFrame»).
# Si no está el letrero «Bandeja: …», se compara el código de la bandeja abierta con el del menú de la izquierda.
JS_BANDEJA = r"""
(() => {
  const ids = %s; const r = {};
  const marcos = [];
  const juntar = (w, n) => {
    try { if (w.document) marcos.push(w); } catch (e) { return; }
    if (n > 5) return;
    for (let i = 0; i < w.frames.length; i++) { try { juntar(w.frames[i], n + 1); } catch (e) {} }
  };
  juntar(window, 0);
  const texto = w => { try { return w.document.body ? (w.document.body.innerText || w.document.body.textContent || '')
                                                    : ''; } catch (e) { return ''; } };
  const nombre = w => { try { return w.name || ''; } catch (e) { return ''; } };
  const puntos = w => {
    let p = 0;
    try {
      if (/Bandeja:\s*\S/.test(texto(w))) p += 8;
      if (typeof w.paginador_reload_obtener_dato === 'function') p += 4;
      if (w.document.getElementById('carpeta')) p += 2;
      if (nombre(w) === 'mainFrame') p += 1;
    } catch (e) {}
    return p;
  };
  let w = window, mejor = 0;
  for (const m of marcos) { const p = puntos(m); if (p > mejor) { mejor = p; w = m; } }
  const d = w.document;
  const c = d.getElementById('carpeta'); r['carpeta'] = c ? String(c.value || '') : '';
  for (const id of ids) {
    try { r[id] = String(w.paginador_reload_obtener_dato(id)); }
    catch (e) { const el = d.getElementById(id); r[id] = el ? (el.value || '') : ''; }
  }
  if (!r['carpeta']) {
    const m = String(w.location.href).match(/[?&]carpeta=(\d+)/); if (m) r['carpeta'] = m[1];
  }
  const t = texto(w), pos = t.search(/Bandeja:\s*\S/);
  r['__texto'] = pos >= 0 ? t.slice(pos, pos + 200) : '';
  r['__menu'] = [];
  for (const m of marcos) {
    if (m === w) continue;
    let as = []; try { as = m.document.querySelectorAll('a, [onclick]'); } catch (e) {}
    for (const a of as) {
      const n = (a.textContent || '').replace(/\s+/g, ' ').trim();
      if (!n || n.length > 40 || r['__menu'].length > 200) continue;
      const cerca = a.closest('[onclick]');
      r['__menu'].push([n, (a.getAttribute('href') || '') + ' ' + (cerca ? cerca.getAttribute('onclick') : '')]);
    }
  }
  r['__puntos'] = mejor;
  r['__marcos'] = marcos.map(m => { try { return nombre(m) + ' ' + m.location.pathname + ' ' + puntos(m); }
                                    catch (e) { return '?'; } });
  r['__html'] = d.documentElement ? d.documentElement.outerHTML : '';
  r['__url'] = String(w.location.href); r['__top'] = String(window.location.href);
  return r;
})()
"""


def bandeja_del_menu(menu: list, carpeta: str) -> str:
    """Nombre de la bandeja abierta según el menú: la opción cuyo enlace lleva el mismo código de carpeta.
    '' si ninguna o si varias distintas lo llevan (mejor no adivinar)."""
    if not carpeta:
        return ""
    con_nombre = re.compile(rf"carpeta\s*=\s*['\"]?{re.escape(carpeta)}(?!\d)", re.I)
    halladas = {norm(re.sub(r"\s*\(\s*\d+\s*\)\s*$", "", n)): n for n, enlace in menu or []
                if con_nombre.search(H.unescape(str(enlace)))}
    return next(iter(halladas.values())) if len(halladas) == 1 else ""


class Quipux:
    """Pide páginas y archivos a Quipux con la sesión abierta en el navegador. `tab` tiene
    evaluar(js, espera, promesa=True) (cdp.Pestana o firefox.PestanaFirefox)."""

    def __init__(self, tab, base: str, dormir=time.sleep, parado=lambda: False, pausa: float | None = None,
                 pestanas=None):
        self.tab, self.base = tab, base.rstrip("/") + "/"
        self._dormir, self.parado = dormir, parado
        self.pausa = PAUSA if pausa is None else pausa
        self.pedidos = 0
        self._pestanas = pestanas                 # función que da todas las ventanas de Quipux abiertas
        self.visto: list[dict] = []               # lo que se encontró en cada ventana (para el diagnóstico)

    def url(self, ruta: str) -> str:
        return ruta if ruta.startswith("http") else self.base + ruta.lstrip("./")

    def _fetch(self, ruta: str, metodo: str = "GET", cuerpo: str | None = None, binario: bool = False) -> dict:
        for intento in range(4):
            if self.parado():
                raise QuipuxError("Se detuvo.")
            self._dormir(self.pausa)
            self.pedidos += 1
            js = JS_FETCH % (json.dumps(self.url(ruta)), json.dumps(metodo), json.dumps(cuerpo),
                             "true" if binario else "false")
            r = self.tab.evaluar(js, 300, promesa=True) or {}
            if not binario and FRASE_BLOQUEO in H.unescape(str(r.get("data") or "")).lower():
                if intento == 3:
                    raise QuipuxError("Quipux pidió ir más despacio varias veces seguidas. Espere unos minutos y "
                                      "vuelva a intentar (lo ya hecho queda guardado).")
                self._dormir(ESPERA_BLOQUEO)
                continue
            if not r.get("ok"):
                raise QuipuxError(f"Quipux no respondió (código {r.get('status')}). Puede que se haya cerrado la "
                                  "sesión: vuelva a entrar en la ventana del navegador.")
            return r
        return {}

    def texto(self, ruta: str, metodo: str = "GET", cuerpo: str | None = None) -> str:
        return str(self._fetch(ruta, metodo, cuerpo).get("data") or "")

    def archivo(self, ruta: str) -> tuple[bytes, str, str]:
        r = self._fetch(ruta, binario=True)
        m = re.search(r"filename\*?=(?:UTF-8'')?\"?([^\";]+)", r.get("cd") or "", re.I)
        return base64.b64decode(r.get("data") or ""), (m.group(1).strip() if m else ""), r.get("ct") or ""

    # ------------------------------------------------------------------ la bandeja
    def datos_bandeja(self) -> dict:
        """Datos de la bandeja que la persona tiene abierta: {'nombre', 'carpeta', 'params', 'es_enviados'}."""
        r = self._ventana_con_bandeja()
        texto = str(r.pop("__texto", "") or "")
        pantalla = leer_filas(str(r.pop("__html", "") or ""))[0]
        top = str(r.pop("__top", "") or "")
        m = re.search(r"Bandeja:\s*([^\n(<]+)", texto)
        nombre = " ".join(m.group(1).split()) if m else ""
        nombre = nombre or bandeja_del_menu(r.get("__menu") or [], str(r.get("carpeta") or ""))
        if top.startswith("http"):
            p = urlparse(top)
            self.base = f"{p.scheme}://{p.netloc}/"
        params = {k: v for k, v in r.items() if k in PARAMS_PAGINADOR}
        params["carpeta"] = r.get("carpeta", "")
        params["busqRadicados"] = ""              # sin filtros que hayan quedado escritos en la pantalla
        if params.get("radi_tipo") in {c for c, _ in TIPOS_DOC}:
            params["radi_tipo"] = "0"
        return {"nombre": nombre, "carpeta": r.get("carpeta", ""), "params": params, "pantalla": pantalla,
                "es_enviados": bool(re.match(r"(DOCUMENTOS )?ENVIAD", norm(nombre)))}

    def _ventana_con_bandeja(self) -> dict:
        """Al entrar, Quipux abre OTRA ventana (index_frames.php) y la primera se queda en la entrada, con la misma
        sesión: se miran todas y se trabaja con la que tiene la bandeja (la 1.4 miraba solo la primera: «está abierta
        la bandeja desconocida», David 24/12)."""
        tabs = [self.tab]
        if self._pestanas is not None:
            try:
                tabs = list(self._pestanas()) or tabs
            except Exception:  # noqa: BLE001  (el navegador cambiando de página)
                pass
        js = JS_BANDEJA % json.dumps(list(PARAMS_PAGINADOR))
        self.visto, mejor, mejor_tab, mejor_p = [], {}, None, -1
        for tab in tabs:
            try:
                r = tab.evaluar(js, 30) or {}
            except Exception:  # noqa: BLE001  (una ventana que se cerró)
                r = {}
            if r:
                self.visto.append(r)
            p = int(r.get("__puntos") or 0) if r else -1
            if p > mejor_p:
                mejor, mejor_tab, mejor_p = r, tab, p
        for tab in tabs:
            if tab is not mejor_tab and tab is not self.tab and hasattr(tab, "cerrar"):
                tab.cerrar()                      # solo se suelta la conexión; la ventana sigue abierta
        if mejor_tab is not None:
            self.tab = mejor_tab
        return dict(mejor)

    def guardar_diagnostico(self, carpeta) -> str:
        """Lo que se vio en cada ventana, en la PC de la persona, para poder corregir si no se reconoce la bandeja."""
        ruta = carpeta / "bandeja_no_reconocida.txt"
        partes = [f"{dt.datetime.now():%Y-%m-%d %H:%M}  ventanas de Quipux: {len(self.visto)}"]
        for r in self.visto:
            partes.append("\n".join(["=" * 80, f"ventana: {str(r.get('__top', '')).split('?')[0]}",
                                     f"marcos: {r.get('__marcos')}", f"carpeta: {r.get('carpeta')!r}",
                                     f"letrero: {r.get('__texto')!r}", f"menu: {r.get('__menu')}",
                                     "página:", str(r.get("__html") or "")[:60000]]))
        carpeta.mkdir(parents=True, exist_ok=True)
        ruta.write_text("\n".join(partes), encoding="utf-8")
        return str(ruta)

    def sesion_viva(self) -> bool:
        h = self.texto("busqueda/busqueda.php")
        return "txt_texto" in h or "busqueda_paginador" in h

    def lista(self, params: dict, desde: dt.date, hasta: dt.date, radi_tipo: str | None = None
              ) -> tuple[list[dict], int, int | None]:
        p = dict(params)
        p["txt_fecha_desde"], p["txt_fecha_hasta"] = desde.strftime("%Y-%m-%d"), hasta.strftime("%Y-%m-%d")
        if radi_tipo:
            p["radi_tipo"] = radi_tipo
        docs, paginas, total = leer_filas(self.texto("cuerpo_paginador.php?" + urlencode(p, quote_via=quote)))
        # Quipux con la sesión cerrada contesta la pantalla de entrada (sin error): no confundirla con «0 documentos»
        if not docs and total is None and not self.sesion_viva():
            raise QuipuxError("Se cerró la sesión de Quipux. Vuelva a entrar en la ventana del navegador, abra "
                              "«Enviados» y pulse «Leer enviados» (sigue desde donde quedó).")
        if total is not None and total > len(docs):
            paginas = max(paginas, 2)
        return docs, paginas, total

    def recorrer(self, params: dict, desde: dt.date, hasta: dt.date, aviso=lambda t: None,
                 incompletos: list | None = None) -> list[dict]:
        """Todos los documentos del rango, partiendo el rango mientras traiga más de una página."""
        incompletos = incompletos if incompletos is not None else []
        docs, paginas, total = self.lista(params, desde, hasta)
        aviso(f"{desde:%Y-%m-%d} a {hasta:%Y-%m-%d}: {total if total is not None else len(docs)} documento(s)")
        if paginas <= 1:
            return docs
        if desde < hasta:
            medio = desde + (hasta - desde) // 2
            return (self.recorrer(params, desde, medio, aviso, incompletos) +
                    self.recorrer(params, medio + dt.timedelta(days=1), hasta, aviso, incompletos))
        vistos, todos = set(), []
        for codigo, nombre in TIPOS_DOC:            # un solo día con más de una página: por tipo
            d2, pag2, tot2 = self.lista(params, desde, hasta, radi_tipo=codigo)
            for d in d2:
                if d["id"] not in vistos:
                    vistos.add(d["id"])
                    todos.append(d)
            if pag2 > 1:
                incompletos.append({"dia": f"{desde:%Y-%m-%d}", "tipo": nombre, "total": tot2 or len(d2),
                                    "tomados": len(d2)})
        for d in docs:
            if d["id"] not in vistos:
                vistos.add(d["id"])
                todos.append(d)
        if total is not None and len(todos) < total and not any(x["dia"] == f"{desde:%Y-%m-%d}" for x in incompletos):
            incompletos.append({"dia": f"{desde:%Y-%m-%d}", "tipo": "todos los tipos", "total": total,
                                "tomados": len(todos)})
        return todos

    # ------------------------------------------------------------------ cada documento
    def anexos(self, doc: dict) -> list[dict]:
        h = self.texto("anexos/anexos_lista.php", "POST", f"radi_nume={doc['id']}&chk_asociar_imagen=0")
        out = leer_anexos(h)
        if not out:
            out = leer_anexos(self.texto(f"verradicado.php?verrad={doc['id']}&carpeta={doc.get('carpeta', '')}"
                                         "&menu_ver=3"))
        return out

    def descargar(self, doc: dict, anex_codigo: str = "", arch_tipo: str = "0") -> tuple[bytes, str]:
        """El documento principal (anex_codigo vacío) o un anexo. Prueba las formas que acepta Quipux."""
        intentos = [{}, {"carpeta": doc.get("carpeta")}, {"tipo": "ver"},
                    {"carpeta": doc.get("carpeta"), "tipo": "ver"}]
        ultimo = ""
        for k in intentos:
            url = (f"anexos/anexos_descargar_archivo.php?radi_nume={doc['id']}&anex_codigo={anex_codigo}"
                   f"&arch_tipo={arch_tipo}&tipo_descarga={k.get('tipo', 'download')}")
            if k.get("carpeta"):
                url += f"&carpeta={k['carpeta']}"
            datos, nombre, ct = self.archivo(url)
            ultimo = ct
            if not datos or ("html" in ct.lower() and not es_pdf(datos)):
                continue
            if anex_codigo or es_pdf(datos):
                return datos, nombre
        raise QuipuxError(f"Quipux no entregó el archivo de {doc.get('numero') or doc['id']} "
                          f"(respondió «{ultimo or 'desconocido'}»).")


def es_pdf(datos: bytes) -> bool:
    return datos[:5].startswith(b"%PDF")


# ------------------------------------------------------------------ leer el HTML
def _filas_tr(html: str) -> list[str]:
    return re.findall(r"<tr\b[^>]*>((?:(?!<tr\b).)*?)</tr>", html or "", re.S | re.I)   # las de más adentro


def leer_filas(html: str) -> tuple[list[dict], int, int | None]:
    """La lista de la bandeja -> (documentos, páginas, total)."""
    texto = _txt(html)
    m = re.search(r"P(?:á|a)gina\s*(\d+)\s*/\s*(\d+)", texto, re.I)
    paginas = int(m.group(2)) if m else 1
    m = re.search(r"registros\s+encontrados\s*:?\s*(\d+)", texto, re.I)
    total = int(m.group(1)) if m else None
    cab: list[str] = []
    docs = []
    for tr in _filas_tr(html):
        if not cab and re.search(r"<th\b", tr, re.I):
            c = [norm(x) for x in _celdas(tr)]
            if any("ASUNTO" in x for x in c):
                cab = c
            continue
        chk = re.search(r"name=['\"]?checkValue\[(\d+)\]", tr)
        enlace = re.search(r"href=['\"]([^'\"]*verradicado\.php[^'\"]*)['\"]", tr, re.I)
        if not chk and not enlace:
            continue
        celdas = _celdas(tr)

        def col(*nombres):
            for i, c in enumerate(cab):
                if any(c.startswith(n) for n in nombres) and i < len(celdas):
                    return celdas[i]
            return ""
        q = parse_qs(urlparse(H.unescape(enlace.group(1))).query) if enlace else {}
        ident = chk.group(1) if chk else (q.get("verrad") or [""])[0]
        if not ident:
            continue
        patron = r"(\d{4}-\d{2}-\d{2})(?:\s+(\d{2}:\d{2}(?::\d{2})?))?"
        a = re.search(r"<a\b[^>]*verradicado\.php[^>]*>(.*?)</a>", tr, re.S | re.I)
        mf = re.search(patron, _txt(a.group(1)) if a else "") or re.search(patron, " ".join(celdas))
        docs.append({"id": ident, "carpeta": (q.get("carpeta") or [""])[0],
                     "para": col("PARA", "DESTINATARIO"), "de": col("DE", "REMITENTE"),
                     "asunto": col("ASUNTO"), "fecha": mf.group(1) if mf else "",
                     "hora": (mf.group(2) or "") if mf else "",
                     "numero": col("NUMERO DOCUMENTO", "NO. DOCUMENTO", "NO DOCUMENTO", "DOCUMENTO").replace(" ", ""),
                     "referencia": col("NO. REFERENCIA", "NO. DE REFERENCIA", "REFERENCIA").replace(" ", ""),
                     "tipo_doc": col("TIPO")})
    return docs, paginas, total


def leer_anexos(html: str) -> list[dict]:
    out = []
    for m in re.finditer(r"<tr\b[^>]*id=['\"]tr_anexo_(?!detalle_)([^'\"]+)['\"][^>]*>(.*?)</tr>", html or "",
                         re.S | re.I):
        codigo, fila = m.group(1), m.group(2)
        cel = re.search(r"<td\b[^>]*fjs_anexos_mostrar_detalle_archivo[^>]*>(.*?)</td>", fila, re.S | re.I)
        b = re.search(r"<b>(.*?)</b>", cel.group(1) if cel else "", re.S | re.I)
        nombre = _txt(b.group(1) if b else (cel.group(1) if cel else ""))
        t = re.search(r"anexos_descargar_archivo\('[^']*',\s*'[^']*',\s*'?(\d+)", fila)
        out.append({"codigo": codigo, "nombre": nombre, "arch_tipo": t.group(1) if t else "0"})
    return out
