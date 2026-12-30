"""Leer «Comunicaciones > Enviados» de SmartGob y bajar cada documento (SOLO LEE), para archivarlo igual que lo de
Quipux (David 30/12/2026: «añadimos un apartado para que también lo haga»).

SmartGob es PrimeFaces 11 (JSF): la lista se pasa de página y se filtra con sus propios controles, y el documento se
pide con el botón «Visualizar Documento» de la fila. Es el ÚNICO botón que se pulsa: en esa misma lista está
«Continuar Editando», y en otras «Archivar»; esos nunca se tocan.
  - La persona entra con SU usuario; el programa abre solo la bandeja (el ícono de la bandeja de arriba a la derecha).
  - Lo que SmartGob abriría en otra ventana no se abre: se toma su dirección y se baja (suele ser <módulo>/archivoWS,
    que da «el último documento pedido»; por eso se comprueba que no sea el mismo de antes y que diga su número).
  - En algún módulo la lista sale con los enviados de TODO el municipio y sin decir de quién es cada uno (visto en
    Planificación el 03/12): si pasa, no se lee.
Hecho con las pantallas que David guardó de SmartGob; los anexos no salen en esa lista, así que no se bajan.
"""
from __future__ import annotations

import base64
import datetime as dt
import hashlib
import json
import re
import time
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import urljoin, urlparse

from piezas.quipux import Conexion, QuipuxError, norm

from .bandeja import JS_FETCH, es_pdf

SISTEMA = "SmartGob"
URL = "https://smartgob.ibarra.gob.ec/administrativo/iniciarSesion"
POR_PAGINA = 30
UNIDADES_DE_TODOS = 4            # tantas unidades distintas en una página = es la lista de todo el municipio
TIPOS = {"M": "Memorando", "O": "Oficio", "C": "Circular", "R": "Resolución"}
SIN_SESION = ("Se cerró la sesión de SmartGob. Vuelva a entrar en la ventana del navegador y pulse otra vez el mismo botón "
              "(sigue desde donde quedó).")

JS = r"""
(async (que, a, b) => {
  const dormir = ms => new Promise(r => setTimeout(r, ms));
  const limpio = t => String(t || '').replace(/\s+/g, ' ').trim();
  const tabla = document.querySelector('[id$=":dtBandejaEnviados"]');
  const visible = e => !!(e && e.getClientRects().length);
  const widget = () => { const w = window.PrimeFaces ? PrimeFaces.widgets : {};
    for (const k in w) if (w[k] && w[k].id === tabla.id) return w[k];
    return null; };
  const esperar = async () => {
    const fin = Date.now() + 90000; let quietos = 0;
    while (Date.now() < fin) {
      await dormir(100);
      quietos = PrimeFaces.ajax.Queue.isEmpty() ? quietos + 1 : 0;
      if (quietos >= 3) return true;
    }
    return false; };
  const campoNumero = () => { for (const th of document.getElementById(tabla.id).querySelectorAll('thead th'))
      if (/^nro/i.test(limpio(th.getAttribute('aria-label')))) return th.querySelector('input');
    return null; };
  const leer = () => {
    const t = document.getElementById(tabla.id), w = widget(), p = w && (w.paginator || null);
    const cab = [...t.querySelectorAll('thead th')].map(h => limpio(h.getAttribute('aria-label')));
    const filas = [...t.querySelectorAll('tbody tr[data-ri]')].map(tr => [...tr.children].map(td => {
      const c = td.cloneNode(true); c.querySelectorAll('.ui-column-title, button').forEach(x => x.remove());
      const l = [...c.querySelectorAll('label')].map(x => limpio(x.textContent));
      return l.length > 1 ? l.join('\n') : limpio(c.textContent); }));
    return {cab, filas, paginas: p ? p.cfg.pageCount : 1, pagina: p ? p.cfg.page : 0,
            total: p ? p.cfg.rowCount : filas.length}; };
  if (que === 'estado') {
    const clave = [...document.querySelectorAll('input[type=password]')].some(visible);
    let ir = '';
    const en = [...document.querySelectorAll('a[href*="/quipuxSG/comunicaciones"]')].map(x => x.href);
    ir = en.find(x => x.includes('/administrativo/')) || en[0] || '';
    return {clave, lista: !!(tabla && window.PrimeFaces && widget()), ir, url: location.href};
  }
  if (que === 'ir') { location.assign(a); return true; }
  if (!tabla || !window.PrimeFaces || !widget()) return {sin: true};
  if (que === 'pagina') {                       // a = número de página (desde 0), b = filas por página
    const li = document.querySelector('li[role=tab] a[href$="tvEnviados"]');
    if (li && li.closest('li').getAttribute('aria-selected') !== 'true') { li.click(); await esperar(); }
    const n = campoNumero();
    if (n && n.value) { n.value = ''; widget().filter(); await esperar(); }
    const p = widget().paginator;
    if (p && p.cfg.rows !== b) { p.setRowsPerPage(b); if (!await esperar()) return {lento: true}; }
    const q = widget().paginator;
    if (q && q.cfg.page !== a) { q.setPage(a); if (!await esperar()) return {lento: true}; }
    return leer();
  }
  if (que === 'documento') {                    // a = número, b = fecha
    const buscar = () => [...document.getElementById(tabla.id).querySelectorAll('tbody tr[data-ri]')].filter(tr => {
      const c = [...tr.children].map(td => limpio(td.textContent).replace(/^Nro\. Documento/, ''));
      return c[0] === a && (!b || c.some(x => x.includes(b))); });
    let filas = buscar();
    if (filas.length !== 1) {
      const n = campoNumero(); if (!n) return {noesta: true};
      n.value = a; widget().filter(); if (!await esperar()) return {lento: true};
      filas = buscar();
    }
    if (filas.length !== 1) return {noesta: true, hay: filas.length};
    const boton = [...filas[0].querySelectorAll('button')].filter(x => x.title === 'Visualizar Documento');
    if (boton.length !== 1) return {sinboton: true};
    const urls = [], xml = [], fuentes = () => [...document.querySelectorAll('iframe,embed,object')]
      .map(x => x.src || x.data || '').filter(Boolean);
    const antes = new Set(fuentes()), R = PrimeFaces.ajax.ResponseProcessor, A = PrimeFaces.ajax.Response;
    const abrir = window.open, redirigir = R.doRedirect, manejar = A.handle;
    window.open = u => { if (u) urls.push(String(u));
      const v = {focus() {}, close() {}, print() {}, document: {write() {}, close() {}}};
      Object.defineProperty(v, 'location', {set: x => urls.push(String(x)), get: () => ({set href(x) { urls.push(String(x)); }})});
      return v; };
    R.doRedirect = n => urls.push(n.getAttribute('url'));
    A.handle = function (x) { try { xml.push(new XMLSerializer().serializeToString(x)); } catch (e) {}
      return manejar.apply(this, arguments); };
    let listo = false;
    try { boton[0].click(); listo = await esperar(); await dormir(300); }
    finally { window.open = abrir; R.doRedirect = redirigir; A.handle = manejar; }
    for (const f of fuentes()) if (!antes.has(f)) urls.push(f);
    const t = xml.join('\n');
    for (const m of t.replace(/&amp;/g, '&').matchAll(/["'(]([^"'()\s<>]*(?:archivoWS|dynamiccontent|\.pdf)[^"'()\s<>]*)["')]/g))
      urls.push(m[1]);
    return {urls, xml: t.slice(0, 60000), url: location.href, lento: !listo};
  }
})(%s, %s, %s)
"""


class ConexionSmartGob(Conexion):
    """El navegador con SmartGob. Mejor Brave/Chrome/Edge (con ellos ya se probó SmartGob en la PC de David)."""

    def __init__(self, perfil: Path | None = None, navegador=None):
        from piezas import cdp
        con_cdp = "" if navegador is not None else next(iter(cdp.disponibles()), "")
        super().__init__(URL, perfil=perfil, preferido=con_cdp, navegador=navegador)

    def esperar_entrada(self, aviso=lambda t: None, parado=lambda: False, espera: float = 900, dormir=time.sleep):
        """Hasta que se vea la lista de Comunicaciones (la abre el programa apenas la persona entra)."""
        fin, abierta_en = time.monotonic() + espera, 0.0
        aviso("Entre a SmartGob con su usuario y clave en la ventana del navegador (el programa no los ve)...")
        while time.monotonic() < fin:
            if parado():
                raise QuipuxError("Se detuvo.")
            if not self.abierto():
                raise QuipuxError("Se cerró la ventana del navegador. Pulse otra vez «Abrir SmartGob».")
            try:
                tabs = self.pestanas()
            except Exception:  # noqa: BLE001  (el navegador todavía arrancando o cambiando de página)
                tabs = []
            elegida, ir = None, None
            for tab in tabs:
                e = estado(tab)
                if e.get("lista") and elegida is None:
                    elegida = tab
                elif e.get("ir") and not e.get("clave") and ir is None:
                    ir = (tab, e["ir"])
            if elegida is not None:
                self._soltar(tabs, elegida)
                self.sesion = SimpleNamespace(tab=elegida)
                return self.sesion
            if ir is not None and time.monotonic() - abierta_en > 20:
                aviso("Abriendo Comunicaciones de SmartGob…")
                abierta_en = time.monotonic()
                try:
                    ir[0].evaluar(JS % ('"ir"', json.dumps(ir[1]), "null"), 20, promesa=True)
                except Exception:  # noqa: BLE001  (la página cambia mientras contesta)
                    pass
            self._soltar(tabs, None)
            dormir(2)
        raise QuipuxError("No se pudo entrar a SmartGob (pasaron 15 minutos). Pulse otra vez «Abrir SmartGob».")

    def _soltar(self, tabs: list, menos) -> None:
        if self._nav is None and self.cdp is not None:
            for tab in tabs:
                if tab is not menos:
                    tab.cerrar()                      # solo la conexión; la pestaña sigue abierta


def estado(tab) -> dict:
    try:
        return tab.evaluar(JS % ('"estado"', "null", "null"), 20, promesa=True) or {}
    except Exception:  # noqa: BLE001
        return {}


class SmartGob:
    sistema = SISTEMA

    def __init__(self, tab, dormir=time.sleep, parado=lambda: False, diagnostico: Path | None = None):
        self.tab, self._dormir, self.parado, self.diagnostico = tab, dormir, parado, diagnostico
        self._vistos: dict[str, str] = {}             # huella de cada PDF ya entregado -> su número

    def _js(self, que: str, a=None, b=None) -> dict:
        if self.parado():
            raise QuipuxError("Se detuvo.")
        self._dormir(0.3)
        try:
            r = self.tab.evaluar(JS % (json.dumps(que), json.dumps(a), json.dumps(b)), 200, promesa=True) or {}
        except Exception as e:  # noqa: BLE001  (la página cambió: casi siempre volvió a pedir la clave)
            if self.sesion_viva():                    # no fue la sesión: la pantalla es distinta de lo esperado
                self._guardar_diagnostico(que, {"xml": repr(e)})
                raise QuipuxError("SmartGob no contestó como se esperaba. Vuelva a intentar; si se repite, mande a David "
                                  "el archivo diagnostico\\smartgob_documento.txt.") from e
            raise QuipuxError(SIN_SESION) from e
        if r.get("sin") or not r:
            raise QuipuxError(SIN_SESION)
        if r.get("lento"):
            raise QuipuxError("SmartGob está tardando demasiado en contestar. Vuelva a intentar en unos minutos (lo ya "
                              "hecho queda guardado).")
        return r

    def sesion_viva(self) -> bool:
        return bool(estado(self.tab).get("lista"))

    # ------------------------------------------------------------------ la lista
    def enviados(self, desde: str, aviso=lambda i, n, t: None) -> list[dict]:
        """Los enviados con fecha >= `desde` (AAAA-MM-DD). La lista viene de lo más nuevo a lo más viejo."""
        docs, i, paginas, primero_antes, ultima, en_orden = {}, 0, 1, None, "9999", True
        while i < paginas:
            aviso(i, paginas, f"Leyendo enviados de SmartGob, página {i + 1} de {paginas}… ({len(docs)} documentos)")
            r = self._js("pagina", i, POR_PAGINA)
            paginas = int(r.get("paginas") or 1)
            nuevos = [d for d in (leer_fila(r["cab"], f) for f in r["filas"]) if d]
            if r["filas"] and not nuevos:
                raise QuipuxError("No se reconoció la lista de Enviados de SmartGob (cambió su pantalla). Avise a David.")
            if i == 0:
                de_todos(nuevos)
            primero = nuevos[0]["id"] if nuevos else None
            if int(r.get("pagina") or 0) != i or (primero and primero == primero_antes):
                raise QuipuxError("SmartGob no pasó de página. Vuelva a pulsar «Leer enviados de SmartGob».")
            primero_antes = primero
            for d in nuevos:
                en_orden = en_orden and d["fecha"] <= ultima
                ultima = d["fecha"]
                if d["fecha"] >= desde:
                    docs.setdefault(d["id"], d)
            if en_orden and nuevos and ultima < desde:
                break
            i += 1
        return list(docs.values())

    # ------------------------------------------------------------------ cada documento
    def anexos(self, _doc: dict) -> list[dict]:
        return []

    def descargar(self, doc: dict, *_x) -> tuple[bytes, str]:
        numero, r, dudoso = doc["numero"], {}, None
        doc.pop("aviso", None)
        for _ in range(2):
            r = self._js("documento", numero, f"{doc.get('fecha', '')} {doc.get('hora', '')}".strip())
            if r.get("noesta") or r.get("sinboton"):
                raise QuipuxError(f"{numero} no está ahora en Enviados de SmartGob.")
            for datos in self._bajar(r):
                texto = texto_de(datos)
                huella = hashlib.sha1(texto.encode() if texto else datos).hexdigest()
                if self._vistos.get(huella, numero) != numero:      # SmartGob volvió a dar el de antes
                    continue
                if texto and numero_simple(numero) not in texto:
                    dudoso = (datos, huella)
                    continue
                self._vistos[huella] = numero
                return datos, f"{numero}.pdf"
            self._dormir(1.5)
        if dudoso is not None:
            doc["aviso"] = "El PDF que dio SmartGob no dice este número: ábralo y compruébelo."
            self._vistos[dudoso[1]] = numero
            return dudoso[0], f"{numero}.pdf"
        self._guardar_diagnostico(numero, r)
        raise QuipuxError(f"SmartGob no entregó el PDF de {numero}.")

    def _bajar(self, r: dict):
        base = r.get("url") or URL
        modulo = urlparse(base).path.strip("/").split("/")[0]
        host, ya = urlparse(base).netloc, set()
        for u in [*r.get("urls", []), f"/{modulo}/archivoWS"]:
            u = urljoin(base, u)
            if u in ya or urlparse(u).netloc != host:
                continue
            ya.add(u)
            x = self.tab.evaluar(JS_FETCH % (json.dumps(u), '"GET"', "null", "true"), 300, promesa=True) or {}
            datos = base64.b64decode(x.get("data") or "")
            if x.get("ok") and es_pdf(datos):
                yield datos

    def _guardar_diagnostico(self, numero: str, r: dict) -> None:
        if self.diagnostico is None:
            return
        try:
            self.diagnostico.mkdir(parents=True, exist_ok=True)
            (self.diagnostico / "smartgob_documento.txt").write_text(
                f"{dt.datetime.now():%Y-%m-%d %H:%M}  {numero}\ndirecciones: {r.get('urls')}\n{r.get('xml', '')}",
                encoding="utf-8")
        except OSError:
            pass


# ------------------------------------------------------------------ leer cada fila
def leer_fila(cab: list[str], celdas: list[str]) -> dict | None:
    def col(*nombres):
        return next((c for h, c in zip(cab, celdas) if any(norm(h).startswith(n) for n in nombres)), "")
    numero = col("NRO").replace(" ", "")
    m = re.search(r"(\d{4}-\d{2}-\d{2})(?:\s+(\d{2}:\d{2}))?", col("FECHA"))
    if not numero or not m:
        return None
    fecha, hora = m.group(1), m.group(2) or ""
    return {"id": f"SG-{re.sub(r'[^A-Za-z0-9-]', '_', numero)}-{re.sub(r'[^0-9]', '', fecha + hora)}",
            "sistema": SISTEMA, "numero": numero, "fecha": fecha, "hora": hora, "asunto": " ".join(col("ASUNTO").split()),
            "para": para(col("PARA")), "referencia": col("TRAMITE"), "tipo_doc": TIPOS.get(numero[:1], "")}


def para(texto: str) -> str:
    """«(PARA) UNO (PARA) DOS (CC) TRES» -> «UNO; DOS» (las copias no son destinatarios)."""
    partes = re.findall(r"\(([^()]{1,12})\)\s*([^()]+)", texto)
    quienes = [" ".join(n.split()) for q, n in partes if norm(q) == "PARA"]
    return "; ".join(quienes) or " ".join(texto.split())


def unidad_de(numero: str) -> str:
    m = re.match(r"[A-Z]+-[A-Z]{2,}-(.+)-\d+-\d{4}-SG$", numero)
    return m.group(1) if m else ""


def de_todos(docs: list[dict]) -> None:
    unidades = {u for d in docs if (u := unidad_de(d["numero"]))}
    if len(unidades) >= UNIDADES_DE_TODOS:
        raise QuipuxError("SmartGob está mostrando los enviados de todo el municipio, no solo los de esta persona "
                          f"({', '.join(sorted(unidades)[:5])}…), y ahí no dice de quién es cada uno. No se leyó nada. En "
                          "SmartGob entre al módulo Administrativo, abra Comunicaciones (el ícono de bandeja, arriba a la "
                          "derecha) y vuelva a intentar.")


def numero_simple(numero: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", norm(re.sub(r"^[A-Z]-|-SG$", "", numero)))      # «IMI-UG-0455-2026»


def texto_de(datos: bytes) -> str:
    """El texto del PDF sin espacios ni signos ("" si es escaneado y no se puede saber)."""
    try:
        import pymupdf
        with pymupdf.open(stream=datos, filetype="pdf") as pdf:
            t = "".join(p.get_text() for p in pdf)
    except Exception:  # noqa: BLE001
        return ""
    t = re.sub(r"[^A-Z0-9]", "", norm(t))
    return t if len(t) >= 40 else ""
