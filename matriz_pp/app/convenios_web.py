"""Convenios publicados en la página del Municipio (ibarra.gob.ec › Documentos legales › Convenios).

El flujo del Presupuesto Participativo, como lo explicó David (20/12/2026):
  1. Formato de Inversión (FI): lo primero; ahí cada parroquia prioriza sus obras.
  2. Convenios: con esas obras se firman los convenios (transferencia al GAD parroquial, cogestión...).
  3. SERCOP: con las obras de los convenios se contrata.
  4. SmartGob: lo que se pagó de todo eso.

Este módulo:
  - `traer`: abre su navegador (el de la PC, porque la página solo responde desde Ecuador) en la búsqueda pública
    de convenios, busca año por año (2023 a 2026) y lee la tabla (tipo, título, fecha), 50 por página. Solo lee:
    no escribe nada en la página.
  - `vincular`: de esos convenios se queda con los que nombran una de SUS parroquias y dice qué es cada uno:
    está en su matriz (por el código), es una obra de su matriz (por el nombre), está en un FI, o no está en sus
    matrices (fiestas, clubes...: no es del Presupuesto Participativo).
  - `excel`: el Excel «CONVENIOS PP» con eso.
Los convenios del PP sirven después para cruzar SmartGob (pagos_smartgob) y para separar en el SERCOP lo que es del
PP de lo que no (nucleo.procesos_no_en_matriz).
"""
from __future__ import annotations

import datetime as dt
import json
import re
import time
from pathlib import Path

import openpyxl

from piezas import rutas

from . import formato_tablero as F
from . import lectura as L

URL = "https://sigm2.ibarra.gob.ec/sigm8/search_ad_convenio_lectura/"
ANIOS = (2023, 2024, 2025, 2026)
_RX_CODIGO = re.compile(r"\b(\d{1,4})\s*-\s*([A-Z]{2,8}(?:-[A-Z]{2,4})?)\s*-\s*(20\d\d)\b")
_RX_FECHA = re.compile(r"(\d{1,2})/(\d{1,2})/(20\d\d)")
# palabras de trámite que traen todos los títulos: no dicen qué obra es
_TRAMITE = {"CONVENIO", "CONVENIOS", "NRO", "GOBIERNO", "AUTONOMO", "ANTONOMO", "DESCENTRALIZADO", "MUNICIPAL",
            "MIGUEL", "IBARRA", "PARROQUIAL", "RURAL", "RURUAL", "TRANSFERENCIA", "RECURSOS", "ECONOMICOS",
            "COGESTION", "COGSTION", "COMUNITARIA", "MORADORES", "CANTON", "EJECUCION", "ENTRE", "NOTIFICACION",
            "COOPERACION", "INTERINSTITUCIONAL", "CALLE", "CALLES", "DESDE", "HASTA"}


# ------------------------------------------------------------------ guardar / leer
def carpeta() -> Path:
    d = rutas.carpeta_trabajo() / "Convenios"
    d.mkdir(parents=True, exist_ok=True)
    return d


def archivo() -> Path:
    return carpeta() / "convenios_municipio.json"


def leer(ruta: Path | None = None) -> dict:
    ruta = Path(ruta) if ruta else archivo()
    if not ruta.exists():
        return {}
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def codigo_de(titulo: str) -> str:
    m = _RX_CODIGO.search(str(titulo or "").upper())
    return f"{int(m.group(1)):03d}-{m.group(2)}-{m.group(3)}" if m else ""


def fecha_iso(texto: str) -> str:
    m = _RX_FECHA.search(str(texto or ""))
    return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else ""


def fila_de(d: dict) -> dict:
    """Una fila tal como la lee el navegador -> convenio."""
    titulo = re.sub(r"\s+", " ", str(d.get("titulo") or "")).strip()
    fecha = fecha_iso(d.get("fecha"))
    return {"anio": int(fecha[:4]) if fecha else 0, "fecha": fecha, "tipo": str(d.get("tipo") or "").strip(),
            "titulo": titulo, "codigo": codigo_de(titulo), "clave": str(d.get("clave") or "")}


def guardar(convenios: list[dict], por_anio: dict, faltan: list[str], ruta: Path | None = None) -> Path:
    ruta = Path(ruta) if ruta else archivo()
    vistos, unicos = set(), []
    for c in convenios:
        k = (c["fecha"], c["titulo"])
        if k not in vistos:
            vistos.add(k)
            unicos.append(c)
    unicos.sort(key=lambda c: (c["fecha"], c["titulo"]), reverse=True)
    ruta.write_text(json.dumps({"bajado": dt.datetime.now().isoformat(timespec="minutes"), "url": URL,
                                "por_anio": por_anio, "faltan": faltan, "convenios": unicos},
                               ensure_ascii=False, indent=1), encoding="utf-8")
    return ruta


# ------------------------------------------------------------------ qué es cada convenio
def parroquia_en(titulo: str, parroquias: list[str]) -> str:
    """La parroquia que nombra el título (la más larga si nombra varias: «SAN ANTONIO DE IBARRA»)."""
    t = " " + L.norm(titulo) + " "
    hallados = []
    for p in parroquias:
        n = L.norm(p)
        for variante in {n, re.sub(r"^(LA|EL|LAS|LOS) ", "", n)}:
            if len(variante) >= 4 and re.search(r"\b" + re.escape(variante) + r"\b", t):
                hallados.append((len(n), t.find(variante), p))
                break
    hallados.sort(key=lambda x: (-x[0], x[1]))
    return hallados[0][2] if hallados else ""


def _palabras(texto: str, parroquia: str = "") -> set[str]:
    from .pagos_smartgob import _palabras as pw
    quitar = _TRAMITE | set(L.norm(parroquia).split())
    return {w for w in pw(texto) if w not in quitar}


def _parecido(titulo: str, obra: str, parroquia: str, barrio: str = "") -> float:
    """De 0 a 1: cuánto de la obra (y de su barrio) está en el título del convenio, sin palabras de trámite.
    El barrio cuenta: dos «casa comunal» de barrios distintos no son la misma obra."""
    a, b = _palabras(titulo, parroquia), _palabras(obra, parroquia) | _palabras(barrio, parroquia)
    if not a or not b:
        return 0.0
    comunes = len(a & b)
    return comunes / min(len(a), len(b)) if comunes >= 2 else 0.0


def _codigos_matriz(p) -> dict:
    """código de convenio -> (parroquia, [obras]) según la matriz de parroquias y contratos y convenios."""
    out: dict[str, tuple] = {}
    for f in getattr(p, "filas", None) or []:
        for texto in (f.get("convenio"), f.get("contrato"), f.get("observacion")):
            for c in L.convenios_en(texto) + [codigo_de(texto)]:
                if c:
                    par, obras = out.get(c, (f["parroquia"], []))
                    if f.get("obra") and f["obra"] not in obras:
                        obras.append(f["obra"])
                    out[c] = (par, obras)
    ruta = getattr(p, "ruta_contratos", None)
    if ruta and Path(ruta).exists():
        try:
            _cab, det, _av = L.leer_contratos(ruta)
        except Exception:  # noqa: BLE001
            det = []
        conocidas = p.parroquias() if hasattr(p, "parroquias") else []
        for d in det:
            from .pagos_smartgob import _nombre_parroquia
            par = _nombre_parroquia(d.parroquia, conocidas)
            for c in L.convenios_en(d.contrato) + [codigo_de(d.contrato)]:
                if c:
                    _p, obras = out.get(c, (par, []))
                    if d.obra and d.obra not in obras:
                        obras.append(d.obra)
                    out[c] = (par, obras)
    return out


def vincular(datos: dict, p) -> list[dict]:
    """Los convenios que nombran una de sus parroquias, con qué es cada uno. «es_pp» = está en sus matrices o FI."""
    convenios = (datos or {}).get("convenios") or []
    if not convenios or p is None:
        return []
    parroquias = p.parroquias() if hasattr(p, "parroquias") else sorted({o.parroquia for o in p.obras})
    codigos = _codigos_matriz(p)
    obras = {}
    for o in getattr(p, "obras", None) or []:
        obras.setdefault(o.parroquia, []).append(o)
    fis = []                                  # (parroquia como la escribe el FI, archivo, obra)
    for r in getattr(p, "fi_clasificado", None) or []:
        for f in r.get("filas") or []:
            fis.append((L.norm(r.get("parroquia") or ""), r.get("fi"), f.get("obra") or ""))
    out = []
    for c in convenios:
        par = parroquia_en(c["titulo"], parroquias)
        if not par:
            continue
        v = {**c, "parroquia": par, "relacion": "", "es_pp": False, "obras": [], "ids": [], "fi": ""}
        k = c.get("codigo") or ""
        if k and k in codigos:
            par_m, obras_m = codigos[k]
            v.update(relacion="Está en su matriz (mismo código)", es_pp=True, obras=list(obras_m))
            v["ids"] = [o.id for o in obras.get(par_m, []) if o.obra in obras_m]
        else:
            mejor = max(((_parecido(c["titulo"], o.obra, par, getattr(o, "barrio", "")), o) for o in obras.get(par, [])),
                        key=lambda x: x[0], default=(0.0, None))
            if mejor[0] >= 0.6:
                v.update(relacion="Es una obra de su matriz (por el nombre)", es_pp=True, obras=[mejor[1].obra],
                         ids=[mejor[1].id])
            else:
                del_fi = max(((_parecido(c["titulo"], ob, par), fi, ob) for pf, fi, ob in fis
                              if L.norm(par) and L.norm(par) in pf),
                             key=lambda x: x[0], default=(0.0, "", ""))
                if del_fi[0] >= 0.6:
                    v.update(relacion="Está en un FI (todavía no en la matriz)", es_pp=True, obras=[del_fi[2]],
                             fi=del_fi[1])
                else:
                    v["relacion"] = "No está en sus matrices ni en los FI (no parece del PP)"
        out.append(v)
    out.sort(key=lambda v: (not v["es_pp"], v["parroquia"], v["fecha"]))
    return out


def para_sercop(convenios_pp: list[dict], descripcion: str, parroquia_pista: str = "") -> dict | None:
    """El convenio del PP al que se parece la descripción de un proceso del SERCOP (o None)."""
    mejor, puntos = None, 0.0
    for c in convenios_pp:
        if not c.get("es_pp"):
            continue
        for obra in (c.get("obras") or []) + [c["titulo"]]:
            s = _parecido(descripcion, obra, c["parroquia"])
            if s > puntos:
                mejor, puntos = c, s
    return mejor if puntos >= 0.6 else None


# ------------------------------------------------------------------ Excel
COLS = [("Año", "anio", 6), ("Fecha", "fecha", 11), ("Parroquia", "parroquia", 16), ("Código", "codigo", 15),
        ("¿Qué es?", "relacion", 34), ("Obra en su matriz / FI", "obra", 40), ("Tipo", "tipo", 18),
        ("Título del convenio (página del Municipio)", "titulo", 90)]


def excel(vinculados: list[dict], destino: Path, datos: dict | None = None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CONVENIOS PP"
    pp = [v for v in vinculados if v["es_pp"]]
    otros = [v for v in vinculados if not v["es_pp"]]
    bajado = (datos or {}).get("bajado", "")
    fila = F._titulo(ws, "Convenios de sus parroquias · página del Municipio",
                     f"Documentos legales › Convenios, años {', '.join(str(a) for a in ANIOS)}"
                     + (f" (bajado el {bajado.replace('T', ' ')})" if bajado else "") + ". Primero los que están "
                     "en sus matrices o FI (son del Presupuesto Participativo); en amarillo los demás. " + F.generado(),
                     len(COLS))
    F._cabecera(ws, fila, COLS)
    cab = fila
    for v in pp + otros:
        fila += 1
        d = {**v, "obra": "; ".join(v.get("obras") or []) + (f" ({v['fi']})" if v.get("fi") else "")}
        for j, (_t, k, _a) in enumerate(COLS, 1):
            F._celda(ws, fila, j, d.get(k), fondo=None if v["es_pp"] else F.REVISAR[1],
                     negrita=k == "codigo", centro=k in ("anio", "fecha"))
    F._fin_tabla(ws, cab, len(COLS), len(pp) + len(otros), col_fija=4)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"CONVENIOS PP {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta


# ------------------------------------------------------------------ bajar con el navegador (en la PC de David)
JS = r"""
window.__cw = window.__cw || (function () {
  const norm = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toUpperCase();
  const txt = (e) => (e ? (e.innerText !== undefined ? e.innerText : e.textContent) || "" : "");
  const visible = (e) => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  function fila(doc, etq) {           // la fila cuya PRIMERA celda dice exactamente la etiqueta («Fecha Suscripción:»)
    for (const tr of doc.querySelectorAll("tr")) {
      const td = tr.querySelector("td");
      if (td && norm(td.textContent).replace(/:$/, "").trim() === etq && tr.querySelector("input,select")) return tr;
    }
    return null;
  }
  function elegir(sel, texto) {
    const o = [...sel.options].find((x) => norm(x.text) === texto);
    if (o && sel.value !== o.value) { sel.value = o.value; sel.dispatchEvent(new Event("change", { bubbles: true })); }
    return !!o;
  }
  function escribir(inp, v) {
    inp.focus(); inp.value = v;
    for (const ev of ["input", "keyup", "change", "blur"]) inp.dispatchEvent(new Event(ev, { bubbles: true }));
  }
  function docs(d, out) {            // este documento y los de sus marcos (la tabla de resultados va en un iframe)
    out = out || []; out.push(d);
    for (const f of d.querySelectorAll("iframe,frame")) { try { if (f.contentDocument) docs(f.contentDocument, out); } catch (e) {} }
    return out;
  }
  function grilla() {
    for (const d of docs(document)) {
      if (d === document) continue;
      if (/LISTADO DE CONVENIOS|NO HAY REGISTROS|NO EXISTEN|SIN REGISTROS/.test(norm(txt(d.body)))) return d;
    }
    return null;
  }
  return {
    poner(anio) {
      const ff = fila(document, "FECHA SUSCRIPCION"), ft = fila(document, "TITULO O FRASE"), fp = fila(document, "TIPO");
      if (!ff) return { ok: false, motivo: "No encontré «Fecha Suscripción»." };
      if (ft) { const i = ft.querySelector("input"); if (i) escribir(i, ""); }
      if (fp) { const s = fp.querySelector("select"); if (s) elegir(s, "TODO"); }
      const s = ff.querySelector("select"); if (s) elegir(s, "IGUAL");
      const cajas = [...ff.querySelectorAll("input")].filter((i) => i.type !== "hidden" && visible(i));
      if (cajas.length < 3) return { ok: false, motivo: "La fecha no tiene las 3 cajas (día, mes, año)." };
      escribir(cajas[0], ""); escribir(cajas[1], ""); escribir(cajas[2], String(anio));
      return { ok: true };
    },
    buscar() {
      const b = [...document.querySelectorAll("a,span,input,button,div")].find((e) =>
        visible(e) && (norm(e.title) === "BUSQUEDA" || (e.children.length === 0 && norm(e.textContent || e.value) === "BUSCAR")));
      if (!b) return false;
      b.click(); return true;
    },
    leer() {
      const d = grilla();
      if (!d) return { hay: false };
      const texto = norm(txt(d.body));
      const m = texto.match(/\[(\d+) A (\d+) DE (\d+)\]/);
      const filas = [];
      for (const tr of d.querySelectorAll("tr")) {
        const tds = [...tr.children].filter((x) => x.tagName === "TD");
        if (tds.length !== 3 || !/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(txt(tds[2]).trim())) continue;
        const a = tds[1].querySelector("a"), h = a ? a.getAttribute("href") || "" : "";
        const k = h.match(/@SC_par@([0-9a-f]{16,})'/i);
        filas.push({ tipo: txt(tds[0]).trim(), titulo: txt(tds[1]).trim(), fecha: txt(tds[2]).trim(), clave: k ? k[1] : "" });
      }
      const vacio = /NO HAY REGISTROS|NO EXISTEN|SIN REGISTROS/.test(texto) && !filas.length;
      return { hay: true, desde: m ? +m[1] : (filas.length ? 1 : 0), hasta: m ? +m[2] : filas.length,
               total: m ? +m[3] : (vacio ? 0 : filas.length), filas, vacio };
    },
    porPagina(n) {
      const d = grilla(); if (!d) return false;
      const s = [...d.querySelectorAll("select")].find((x) => [...x.options].some((o) => o.text.trim() === String(n)));
      if (!s) return false;
      const o = [...s.options].find((x) => x.text.trim() === String(n));
      if (s.value === o.value) return true;
      s.value = o.value; s.dispatchEvent(new Event("change", { bubbles: true }));   // dispara su onchange
      return true;
    },
    ir(desde) {
      const d = grilla(); if (!d) return false;
      const w = d.defaultView;
      if (typeof w.nm_gp_submit_rec !== "function") return false;
      w.nm_gp_submit_rec(desde); return true;
    },
    pantalla() { return docs(document).map((d) => norm(txt(d.body)).slice(0, 3000)).join("\n---\n"); }
  };
})();
"""


class Busqueda:
    """Maneja la búsqueda pública de convenios en un navegador abierto por el programa (solo lee)."""

    def __init__(self, tab, dormir=time.sleep, parado=lambda: False):
        self.tab, self._dormir, self.parado = tab, dormir, parado

    def js(self, codigo: str, espera: float = 20):
        try:
            return self.tab.evaluar(JS + ";" + codigo, espera)
        except Exception:  # noqa: BLE001
            return None

    def esperar(self, cond, segundos: float, paso: float = 0.7):
        fin = time.monotonic() + segundos
        while time.monotonic() < fin and not self.parado():
            r = self.js("window.__cw.leer()")
            if r and cond(r):
                return r
            self._dormir(paso)
        return None

    def anio(self, anio: int, ir_a_inicio, aviso=lambda t: None) -> tuple[list[dict], int, str]:
        """(convenios del año, total que dice la página, problema). Recorre todas las páginas."""
        ir_a_inicio()
        r = self.js(f"window.__cw.poner({int(anio)})")
        if not r or not r.get("ok"):
            return [], 0, (r or {}).get("motivo") or "No se pudo llenar el formulario de búsqueda."
        if not self.js("window.__cw.buscar()"):
            return [], 0, "No encontré el botón «Buscar»."

        def del_anio(x):
            if x.get("vacio") or x.get("total") == 0:
                return x.get("vacio", False)
            return x.get("filas") and all(f["fecha"].endswith(f"/{anio}") for f in x["filas"]) and x.get("total")
        r = self.esperar(del_anio, 60)
        if r is None:
            return [], 0, "La página no mostró resultados a tiempo."
        total = int(r.get("total") or 0)
        if not total:
            return [], 0, ""
        if total > len(r["filas"]) and self.js("window.__cw.porPagina(50)"):
            r2 = self.esperar(lambda x: x.get("desde") == 1 and x.get("hasta", 0) >= min(total, 50), 30)
            r = r2 or self.js("window.__cw.leer()") or r
        filas = list(r["filas"])
        hasta = int(r.get("hasta") or len(filas))
        while hasta < total and not self.parado():
            aviso(f"Convenios {anio}: {hasta} de {total}")
            desde = hasta + 1
            if not self.js(f"window.__cw.ir({desde})"):
                return [fila_de(f) for f in filas], total, f"No pude pasar a la página que empieza en {desde}."
            r = self.esperar(lambda x, d=desde: x.get("desde") == d and x.get("filas"), 40)
            if r is None:
                return [fila_de(f) for f in filas], total, f"La página que empieza en {desde} no cargó."
            filas += r["filas"]
            hasta = int(r.get("hasta") or (desde + len(r["filas"]) - 1))
        return [fila_de(f) for f in filas], total, ""


def traer(t=None, anios=ANIOS, nav_preferido: str = "") -> dict:
    """Abre su navegador, baja los convenios de los años pedidos y los guarda. Devuelve un resumen."""
    from piezas import cdp
    parado = (lambda: bool(t is not None and getattr(t, "parar", False)))

    def aviso(texto, i=0):
        if t is not None:
            t.avisar(i, len(anios) + 1, texto)
    nav = cdp.Navegador(rutas.carpeta_local() / "perfil_convenios", carpeta() / "bajando", nav_preferido)
    tab = nav.abrir()
    todos, por_anio, faltan = [], {}, []
    try:
        b = Busqueda(tab, parado=parado)

        def inicio():
            try:
                tab.llamar("Page.navigate", {"url": URL}, 30)
            except Exception:  # noqa: BLE001
                pass
            time.sleep(2)                          # deja cargar
            fin = time.monotonic() + 40
            while time.monotonic() < fin and not b.js("document.readyState === 'complete' && "
                                                       "!!document.querySelector('select')"):
                time.sleep(0.5)
            time.sleep(1)
        for i, anio in enumerate(anios, 1):
            if parado():
                faltan.append(f"{anio}: se detuvo")
                break
            aviso(f"Buscando los convenios de {anio}...", i)
            filas, total, problema = b.anio(anio, inicio, aviso)
            todos += filas
            por_anio[str(anio)] = {"pagina": total, "leidos": len(filas)}
            if problema or len(filas) < total:
                faltan.append(f"{anio}: {problema or f'se leyeron {len(filas)} de {total}'}")
                try:
                    (carpeta() / f"pantalla {anio}.txt").write_text(str(b.js("window.__cw.pantalla()") or ""),
                                                                   encoding="utf-8")
                except OSError:
                    pass
    finally:
        nav.cerrar()
    ruta = guardar(todos, por_anio, faltan)
    return {"archivo": str(ruta), "n": len(todos), "por_anio": por_anio, "faltan": faltan}
