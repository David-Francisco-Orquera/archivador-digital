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


def para_que(titulo: str) -> str:
    """Lo que dice el título después de «PARA» (la mayoría dice ahí en qué se usa el dinero)."""
    m = re.search(r"\bPARA\b\s+(.*)$", str(titulo or ""), re.I | re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip(" .\"“”") if m else ""


def dinero(v: float) -> str:
    """88627.97 -> «88.627,97» (como se escribe en Ecuador)."""
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _comparar(v: dict, obras_por_id: dict) -> None:
    """Monto del convenio contra el valor de esas obras en su matriz (el año del convenio; si no hay, el total)."""
    if v.get("monto") is None or not v.get("ids"):
        v["cuadra"] = ""
        return
    os_ = [obras_por_id[i] for i in v["ids"] if i in obras_por_id]
    del_anio = sum(float(o.valores.get(v["anio"]) or 0) for o in os_)
    total = sum(float(x or 0) for o in os_ for x in o.valores.values())
    valor, cual = (del_anio, str(v["anio"])) if del_anio else (total, "todos los años")
    v["valor_matriz"], v["valor_matriz_de"] = round(valor, 2), cual
    if not valor:
        v["cuadra"] = "La matriz no tiene valor para esa obra"
    elif abs(valor - v["monto"]) <= 1:
        v["cuadra"] = "Coincide"
    else:
        v["cuadra"] = f"No coincide: la matriz tiene $ {dinero(valor)} ({cual})"


def vincular(datos: dict, p, fichas: dict | None = None) -> list[dict]:
    """Los convenios que nombran una de sus parroquias, con qué es cada uno. «es_pp» = está en sus matrices o FI.
    Con la ficha y el PDF de cada uno (si ya se bajaron): monto, plazo, fechas, para qué es y si cuadra con la matriz."""
    convenios = (datos or {}).get("convenios") or []
    fichas = leer_fichas() if fichas is None else fichas
    if not convenios or p is None:
        return []
    parroquias = p.parroquias() if hasattr(p, "parroquias") else sorted({o.parroquia for o in p.obras})
    codigos = _codigos_matriz(p)
    obras = {}
    for o in getattr(p, "obras", None) or []:
        obras.setdefault(o.parroquia, []).append(o)
    por_id = {o.id: o for o in getattr(p, "obras", None) or [] if hasattr(o, "id")}
    fis = []                                  # (parroquia como la escribe el FI, archivo, obra)
    for r in getattr(p, "fi_clasificado", None) or []:
        for f in r.get("filas") or []:
            fis.append((L.norm(r.get("parroquia") or ""), r.get("fi"), f.get("obra") or ""))
    out = []
    for c in convenios:
        f = ficha_buena(fichas.get(clave_de(c)))
        # 3.36: si el título no dice la parroquia, la dice el PDF (objeto) o con quién se firmó
        par = parroquia_en(c["titulo"], parroquias) or parroquia_en(
            f"{f.get('suscrito_con') or ''} {f.get('objeto') or ''}", parroquias)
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
            por_objeto = max(((_parecido(f.get("objeto") or "", o.obra, par, getattr(o, "barrio", "")), o)
                              for o in obras.get(par, [])), key=lambda x: x[0], default=(0.0, None))
            if mejor[0] >= 0.6:
                v.update(relacion="Es una obra de su matriz (por el nombre)", es_pp=True, obras=[mejor[1].obra],
                         ids=[mejor[1].id])
            elif f.get("objeto") and por_objeto[0] >= 0.6:
                v.update(relacion="Es una obra de su matriz (por el objeto del PDF)", es_pp=True,
                         obras=[por_objeto[1].obra], ids=[por_objeto[1].id])
            else:
                del_fi = max(((_parecido(c["titulo"], ob, par), fi, ob) for pf, fi, ob in fis
                              if L.norm(par) and L.norm(par) in pf),
                             key=lambda x: x[0], default=(0.0, "", ""))
                if del_fi[0] >= 0.6:
                    v.update(relacion="Está en un FI (todavía no en la matriz)", es_pp=True, obras=[del_fi[2]],
                             fi=del_fi[1])
                else:
                    v["relacion"] = "No está en sus matrices ni en los FI (no parece del PP)"
        v.update({k: f.get(k) for k in ("monto", "plazo", "plazo_dias", "desde", "hasta", "suscrito_con", "objeto",
                                         "link", "aviso")})
        v["para_que"] = v.get("objeto") or para_que(c["titulo"])
        _comparar(v, por_id)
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
        ("¿Qué es?", "relacion", 30), ("Obra en su matriz / FI", "obra", 36),
        ("Monto del convenio", "monto", 15), ("Valor en su matriz", "valor_matriz", 15), ("¿Cuadra?", "cuadra", 30),
        ("Plazo (días)", "plazo_dias", 9), ("Desde", "desde", 11), ("Hasta", "hasta", 11),
        ("Suscrito con", "suscrito_con", 26), ("Para qué es el dinero", "para_que", 70), ("Tipo", "tipo", 18),
        ("Título del convenio (página del Municipio)", "titulo", 70), ("PDF (en la página)", "pdf", 18)]


SIN_FICHA = "Falta leer su ficha: pulse «Excel de convenios» o «Traer de la página...»"


def fecha_corta(iso) -> str:
    """2025-11-24 -> 24/11/2025 (como lo escribe usted)."""
    m = re.fullmatch(r"(20\d\d)-(\d\d)-(\d\d)", str(iso or ""))
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else (iso or "")


def sin_ficha(vinculados: list[dict]) -> list[dict]:
    """Los convenios del Presupuesto Participativo a los que todavía les falta el monto (ficha sin leer)."""
    return [v for v in vinculados if v["es_pp"] and v.get("monto") is None]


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
                     "en sus matrices o FI (son del Presupuesto Participativo); en amarillo los demás. "
                     + (f"{len(pp) - len(sin_ficha(pp))} de {len(pp)} del Presupuesto Participativo con monto y plazo "
                        "leídos de su ficha. " if pp else "") + F.generado(),
                     len(COLS))
    F._cabecera(ws, fila, COLS)
    cab = fila
    for v in pp + otros:
        fila += 1
        d = {**v, "obra": "; ".join(v.get("obras") or []) + (f" ({v['fi']})" if v.get("fi") else ""),
             "pdf": "Abrir el PDF" if v.get("link") else (v.get("aviso") or "")}
        for k in ("fecha", "desde", "hasta"):
            d[k] = fecha_corta(d.get(k))
        if v["es_pp"] and v.get("monto") is None and not d["cuadra"]:
            d["cuadra"] = v.get("aviso") or SIN_FICHA
        for j, (_t, k, _a) in enumerate(COLS, 1):
            fondo = None if v["es_pp"] else F.REVISAR[1]
            if k == "cuadra" and str(d.get(k) or "").startswith("No coincide"):
                fondo = "FDECEC"
            F._celda(ws, fila, j, d.get(k), fondo=fondo, negrita=k == "codigo",
                     formato=F.DINERO if k in ("monto", "valor_matriz") else None,
                     centro=k in ("anio", "fecha", "desde", "hasta", "plazo_dias"))
            if k == "pdf" and v.get("link"):
                ws.cell(fila, j).hyperlink = v["link"]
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
    poner(anio, frase) {
      const ff = fila(document, "FECHA SUSCRIPCION"), ft = fila(document, "TITULO O FRASE"), fp = fila(document, "TIPO");
      if (!ff) return { ok: false, motivo: "No encontré «Fecha Suscripción»." };
      if (ft) { const i = ft.querySelector("input"); if (i) escribir(i, frase || ""); }
      if (fp) { const s = fp.querySelector("select"); if (s) elegir(s, "TODO"); }
      const s = ff.querySelector("select"); if (s) elegir(s, "IGUAL");
      const cajas = [...ff.querySelectorAll("input")].filter((i) => i.type !== "hidden" && visible(i));
      if (cajas.length < 3) return { ok: false, motivo: "La fecha no tiene las 3 cajas (día, mes, año)." };
      escribir(cajas[0], ""); escribir(cajas[1], ""); escribir(cajas[2], anio ? String(anio) : "");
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
    abrir(i) {                       // abre la ficha del convenio de la fila i (0 = la primera)
      const d = grilla(); if (!d) return false;
      const links = [];
      for (const tr of d.querySelectorAll("tr")) {
        const tds = [...tr.children].filter((x) => x.tagName === "TD");
        if (tds.length === 3 && /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(txt(tds[2]).trim())) links.push(tds[1].querySelector("a"));
      }
      const a = links[i]; if (!a) return false;
      a.click(); return true;
    },
    ficha() {                        // «Detalle de Convenio»: etiqueta -> valor, y el enlace del PDF
      for (const d of docs(document)) {
        if (d === document || !/DETALLE DE CONVENIO/.test(norm(txt(d.body)))) continue;
        const campos = {};
        for (const tr of d.querySelectorAll("tr")) {
          const tds = [...tr.children].filter((x) => x.tagName === "TD");
          if (tds.length < 2) continue;
          const k = norm(txt(tds[0])).replace(/:$/, "").trim();
          if (k && k.length < 40 && !(k in campos)) campos[k] = txt(tds[1]).replace(/\s+/g, " ").trim();
        }
        const a = [...d.querySelectorAll("a")].find((x) => /\.PDF$/i.test(txt(x).trim()) || /nm_mostra_doc/.test(x.getAttribute("href") || ""));
        return { hay: true, campos, pdf: a ? txt(a).trim() : "" };
      }
      return { hay: false };
    },
    abrirPdf() {
      for (const d of docs(document)) {
        const a = [...d.querySelectorAll("a")].find((x) => /nm_mostra_doc/.test(x.getAttribute("href") || "") || /\.PDF$/i.test(txt(x).trim()));
        if (a) { a.click(); return true; }
      }
      return false;
    },
    pdfUrl() {                       // la dirección del PDF que muestra el visor de la ficha
      for (const d of docs(document)) {
        for (const x of d.querySelectorAll("iframe,embed,object")) {
          const u = x.src || x.data || x.getAttribute("src") || x.getAttribute("data") || "";
          if (/\.pdf($|[?#])|_lib\/file\//i.test(u) && /^https?:/i.test(new URL(u, d.baseURI).href))
            return new URL(u, d.baseURI).href;
        }
      }
      return "";
    },
    // 3.36: la dirección del PDF se arma como lo hace la página (nm_mostra_doc -> <form>_doc.php?...), desde el
    // marco de la ficha: así el sitio recibe la referencia de su propia aplicación (si no, devuelve el formulario).
    docUrl() {
      for (const d of docs(document)) {
        const html = d.documentElement ? d.documentElement.outerHTML : "";
        const m = html.match(/nm_mostra_doc\(\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'\s*\)/);
        if (!m) continue;
        const s = html.match(/_doc\.php\?script_case_init=(\d+)/) || html.match(/name=["']?script_case_init["']?[^>]*value=["']?(\d+)/i)
          || html.match(/value=["']?(\d+)["']?[^>]*name=["']?script_case_init/i);
        const nombre = m[2].replace(/ /g, "**Ecom**").replace(/#/g, "**Jvel**").replace(/\+/g, "**Plus**");
        const q = new URLSearchParams({ script_case_init: s ? s[1] : "1", nm_cod_doc: m[1], nm_nome_doc: nombre, nm_cod_apl: m[3] });
        return { url: new URL(m[3] + "_doc.php?" + q.toString(), d.baseURI).href, marco: docs(document).indexOf(d) };
      }
      return null;
    },
    bajar(url, marco) {              // pide el archivo desde el marco de la ficha (con su sesión) -> base64
      const ds = docs(document), d = ds[marco] || ds[ds.length - 1] || document, w = d.defaultView || window;
      return w.fetch(url, { credentials: "include" }).then((r) => r.arrayBuffer().then((a) => {
        const v = new Uint8Array(a); let s = "";
        for (let i = 0; i < v.length; i += 0x8000) s += String.fromCharCode.apply(null, v.subarray(i, i + 0x8000));
        return { b64: btoa(s), tipo: r.headers.get("content-type") || "", estado: r.status, n: v.length };
      })).catch((e) => ({ error: String(e) }));
    },
    marcoFicha() {
      const ds = docs(document);
      const i = ds.findIndex((d) => /DETALLE DE CONVENIO/.test(norm(txt(d.body))));
      return i < 0 ? ds.length - 1 : i;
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


# ------------------------------------------------------------------ ficha y PDF de cada convenio
def archivo_fichas() -> Path:
    return carpeta() / "fichas.json"


def leer_fichas() -> dict:
    try:
        return json.loads(archivo_fichas().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar_fichas(fichas: dict) -> None:
    archivo_fichas().write_text(json.dumps(fichas, ensure_ascii=False, indent=1), encoding="utf-8")


def clave_de(c: dict) -> str:
    return c.get("clave") or f"{c.get('fecha')}|{L.norm(c.get('titulo'))[:120]}"


def numero(texto) -> float | None:
    """«USD $ 88.627,97 OCHENTA...» -> 88627.97 (también 88,627.97 y 20.000.00)."""
    m = re.search(r"(\d{1,3}(?:[.,\s]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)", str(texto or ""))
    if not m:
        return None
    t = m.group(1).replace(" ", "")
    dec = re.search(r"[.,](\d{1,2})$", t)
    entero = re.sub(r"[.,]", "", t[: dec.start()] if dec else t)
    return round(float(entero + ("." + dec.group(1) if dec else "")), 2)


def dias(texto) -> int | None:
    m = re.search(r"\((\d+)\)", str(texto or "")) or re.search(r"(\d+)\s*D[IÍ]AS", str(texto or "").upper())
    return int(m.group(1)) if m else None


def fecha_ficha(texto) -> str:
    m = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](20\d\d)", str(texto or ""))
    return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else ""


def de_la_ficha(campos: dict) -> dict:
    """Lo que dice la ficha de la página: monto, plazo, desde, hasta y con quién se firmó."""
    g = lambda *ks: next((campos[k] for k in ks if campos.get(k)), "")   # noqa: E731
    return {"monto": numero(g("MONTO")), "monto_texto": g("MONTO"), "plazo": g("PLAZO"), "plazo_dias": dias(g("PLAZO")),
            "desde": fecha_ficha(g("DESDE")), "hasta": fecha_ficha(g("HASTA")),
            "suscrito_con": g("SUSCRITO CON (NOMBRE)", "SUSCRITO CON NOMBRE")}


_RX_CLAUSULA = re.compile(r"\bCL[AÁ]USULA\b", re.I)


def del_texto(texto: str) -> dict:
    """Del texto del PDF: el OBJETO (para qué es el dinero), y el monto y plazo si el PDF los dice."""
    t = re.sub(r"[ \t]+", " ", str(texto or ""))
    out = {"objeto": "", "monto_pdf": None, "plazo_pdf": None}
    m = re.search(r"(?:CL[AÁ]USULA\s+[A-ZÁÉÍÓÚ]+\s*[.:\-–]*\s*)?\bOBJETO\b(?:\s+DEL\s+CONVENIO)?\s*[.:\-–]+", t, re.I)
    if m:
        resto = t[m.end():]
        fin = _RX_CLAUSULA.search(resto)
        obj = resto[: fin.start()] if fin else resto[:900]
        out["objeto"] = re.sub(r"\s+", " ", obj).strip(" .-–:")[:900]
    m = re.search(r"(?:MONTO|VALOR|CUANT[IÍ]A|SUMA)[^$\d]{0,120}(?:USD|US\$|\$)\s*\$?\s*([\d.,]+)", t, re.I)
    if m:
        out["monto_pdf"] = numero(m.group(1))
    m = re.search(r"PLAZO[^\d(]{0,150}\(?(\d{1,4})\)?\s*D[IÍ]AS", t, re.I)
    if m:
        out["plazo_pdf"] = int(m.group(1))
    return out


def leer_pdf(ruta: Path, hojas: int = 4) -> dict:
    """Texto de las primeras hojas (con OCR si es escaneado, como en Base de convenios) -> objeto, monto, plazo."""
    try:
        from piezas import leer_documentos
        d = leer_documentos.leer(ruta)
        if d.error:
            return {"objeto": "", "aviso": d.error}
        try:
            texto = d.inicio(hojas)
            r = del_texto(texto)
            if not r["objeto"] and texto.strip():          # el OBJETO a veces está más adentro
                texto = d.inicio(hojas * 2)
                r = del_texto(texto)
        finally:
            d.cerrar()
        if not r["objeto"] and d.tipo.startswith("PDF escaneado") and not texto.strip():
            from piezas import ocr
            r["aviso"] = ocr.ULTIMO_ERROR or "PDF escaneado sin lector de texto (OCR)"
        return r
    except Exception as e:  # noqa: BLE001
        return {"objeto": "", "aviso": f"No se pudo leer el PDF: {e}"}


VERSION_FICHA = 3          # 3.32-3.33 podían ser de otro convenio; 3.35 lee el PDF del visor y guarda su link


def es_este(c: dict, titulo: str) -> bool:
    """¿El título (de la lista o de la ficha) es el de este convenio? Por su código, o por el comienzo del título."""
    t = L.norm(titulo)
    if not t:
        return False
    if c.get("codigo"):
        return codigo_de(titulo) == c["codigo"]
    return t[:80] == L.norm(c["titulo"])[:80]


def ficha_buena(f: dict | None) -> dict:
    """Solo las fichas leídas y comprobadas (las viejas podían ser de otro convenio)."""
    return f if f and f.get("v") == VERSION_FICHA else {}


def _ficha_y_pdf(b: "Busqueda", c: dict, inicio, *_viejos) -> dict:
    """Busca el convenio por su código (o el comienzo del título), abre su ficha y lee su PDF en el visor."""
    inicio()
    b.codigo_actual = c.get("codigo") or c["titulo"][:60]
    frase = c.get("codigo") or " ".join(c["titulo"].split()[:12])
    r = b.js(f"window.__cw.poner(0, {json.dumps(frase)})")
    if not r or not r.get("ok") or not b.js("window.__cw.buscar()"):
        return {"aviso": "No se pudo buscar en la página."}
    # David 20/12: la lista de antes de buscar (la más reciente arriba) se tomaba por el resultado y se abría
    # siempre el primero (161-DPCYG-2025). Ahora se espera a que salga ESTE convenio y se comprueba su ficha.
    r = b.esperar(lambda x: x.get("vacio") or any(es_este(c, f["titulo"]) for f in x.get("filas") or []), 40)
    i = next((k for k, f in enumerate((r or {}).get("filas") or []) if es_este(c, f["titulo"])), None)
    if i is None:
        return {"aviso": "La página no lo encontró por su código."}
    if not b.js(f"window.__cw.abrir({i})"):
        return {"aviso": "No se pudo abrir la ficha."}
    fin = time.monotonic() + 40
    f = None
    while time.monotonic() < fin and not b.parado():
        f = b.js("window.__cw.ficha()")
        if f and f.get("hay") and es_este(c, (f.get("campos") or {}).get("TITULO", "")):
            break
        f = None
        b._dormir(0.7)
    if not f:
        return {"aviso": "No se abrió la ficha de este convenio."}
    out = {**de_la_ficha(f["campos"]), "pdf_nombre": f.get("pdf", ""), "v": VERSION_FICHA}
    if f.get("pdf"):
        out.update(_leer_pdf_del_convenio(b))
    return out


def _bitacora(texto: str) -> None:
    """Lo que pasó con cada PDF, para saber dónde falla (Documentos\\Matriz PP\\Convenios\\bitacora PDF.txt)."""
    try:
        with open(carpeta() / "bitacora PDF.txt", "a", encoding="utf-8") as fh:
            fh.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {texto}\n")
    except OSError:
        pass


def _leer_pdf_del_convenio(b: "Busqueda") -> dict:
    """David 21/12: «que los lea directamente del visualizador de ser posible y si no que los descargue».
    1) Se pide el PDF como lo pide la página, desde el marco de la ficha (sin abrir nada).
    2) Si no: se pulsa el enlace del PDF y se toma el que carga el visor (o la pestaña nueva que abra).
    3) Si no: se deja que el navegador lo descargue, se lee con la herramienta de PDF (y OCR si es escaneado)
       y se borra. Nunca quedan PDF guardados: en el Excel va el link."""
    codigo = getattr(b, "codigo_actual", "")
    problemas = []
    d = b.js("window.__cw.docUrl()") or {}
    url = str(d.get("url") or "") if isinstance(d, dict) else ""
    if url:
        crudo, motivo = _bajar_en_pagina(b, url, d.get("marco"))
        if crudo:
            _bitacora(f"{codigo}: PDF leído directo de la página ({len(crudo) // 1024} KB)")
            return {"link": url, "como": "directo", **_leido(crudo)}
        problemas.append(f"directo: {motivo}")
    else:
        problemas.append("directo: la ficha no trae la dirección del PDF")
    nav = getattr(b, "nav", None)
    antes_tabs = {t.get("id") for t in (nav.pestanas() if nav else [])}
    antes_bajadas = _archivos_en(getattr(nav, "descargas", None))
    eventos = getattr(b.tab, "eventos", None)
    if isinstance(eventos, list):
        eventos.clear()
    if not b.js("window.__cw.abrirPdf()"):
        problemas.append("no encontré el enlace del PDF en la ficha")
        _bitacora(f"{codigo}: SIN PDF — " + "; ".join(problemas))
        return {"aviso": "No se pudo leer el PDF: " + "; ".join(problemas)}
    crudo, url2, motivo = _pdf_del_visor(b, antes_tabs, antes_bajadas)
    if crudo:
        como = "descargado" if motivo == "descarga" else "visor"
        _bitacora(f"{codigo}: PDF leído ({como}, {len(crudo) // 1024} KB)")
        return {"link": url2 or url, "como": como, **_leido(crudo)}
    problemas.append(motivo)
    _bitacora(f"{codigo}: SIN PDF — " + "; ".join(problemas))
    out = {"aviso": "No se pudo leer el PDF: " + "; ".join(problemas)}
    if url2 or url:
        out["link"] = url2 or url
    return out


def _leido(crudo: bytes) -> dict:
    r = leer_pdf_bytes(crudo)
    r["pdf_leido"] = True
    return r


def _archivos_en(carpeta_) -> dict:
    try:
        return {x: x.stat().st_size for x in Path(carpeta_).iterdir() if x.is_file()} if carpeta_ else {}
    except OSError:
        return {}


def _bajar_en_pagina(b: "Busqueda", url: str, marco=None) -> tuple[bytes | None, str]:
    """Pide el archivo desde la página (con su sesión y desde el marco de la ficha). (bytes del PDF, motivo)."""
    import base64
    m = "null" if marco is None else str(int(marco))
    try:
        r = b.tab.evaluar(JS + f";window.__cw.bajar({json.dumps(url)}, {m})", 120, promesa=True)
    except Exception as e:  # noqa: BLE001
        return None, f"no respondió ({e})"
    if not isinstance(r, dict):
        return None, "no respondió"
    if r.get("error"):
        return None, f"error al pedirlo ({r['error']})"
    try:
        crudo = base64.b64decode(r.get("b64") or "")
    except ValueError:
        crudo = b""
    if crudo.startswith(b"%PDF"):
        return crudo, ""
    if not crudo:
        return None, f"llegó vacío (estado {r.get('estado')})"
    return None, f"llegó una página en vez del PDF ({r.get('tipo') or 'sin tipo'}, {len(crudo) // 1024} KB)"


def leer_pdf_bytes(crudo: bytes) -> dict:
    """Lee el PDF (con OCR si es escaneado) desde un archivo de paso que se borra enseguida."""
    import tempfile
    with tempfile.TemporaryDirectory(prefix="matrizpp_conv_") as d:
        ruta = Path(d) / "convenio.pdf"
        ruta.write_bytes(crudo)
        return leer_pdf(ruta)


def url_pdf(eventos) -> str:
    """La dirección del PDF que pidió el visor (la última respuesta que es un PDF o un archivo del sitio)."""
    url = ""
    for e in list(eventos or []):
        r = (e.get("params") or {}).get("response") or {}
        tipo, u = str(r.get("mimeType", "")).lower(), str(r.get("url", ""))
        if e.get("method") == "Network.responseReceived" and ("pdf" in tipo or "octet-stream" in tipo
                                                              or "_doc.php" in u or "/_lib/file/" in u):
            url = u
    return url if url.startswith("http") else ""


def _pdf_del_visor(b: "Busqueda", antes_tabs=(), antes_bajadas=None, espera: float = 45
                   ) -> tuple[bytes | None, str, str]:
    """Tras pulsar el enlace del PDF: el que cargó el visor, el de una pestaña nueva o el que se descargó.
    (bytes, dirección, motivo; motivo = «descarga» si vino de la carpeta de descargas)."""
    eventos = getattr(b.tab, "eventos", None)
    nav = getattr(b, "nav", None)
    antes_bajadas = antes_bajadas or {}
    fin = time.monotonic() + espera
    probadas, ultimo = set(), "el visor no mostró el PDF a tiempo"
    while time.monotonic() < fin and not b.parado():
        urls = [url_pdf(eventos), str(b.js("window.__cw.pdfUrl()") or "")]
        nuevas = [t for t in (nav.pestanas() if nav else []) if t.get("id") not in antes_tabs]
        urls += [str(t.get("url") or "") for t in nuevas]
        for u in urls:
            if u.startswith("http") and u not in probadas:
                probadas.add(u)
                crudo, motivo = _bajar_en_pagina(b, u, b.js("window.__cw.marcoFicha()"))
                if crudo:
                    for t in nuevas:
                        nav.cerrar_pestana(t.get("id"))
                    return crudo, u, ""
                ultimo = f"visor: {motivo}"
        for x, n in _archivos_en(getattr(nav, "descargas", None)).items():   # se descargó: leerlo y borrarlo
            if x.suffix.lower() == ".pdf" and antes_bajadas.get(x) != n and n > 0:
                try:
                    crudo = x.read_bytes()
                finally:
                    try:
                        x.unlink()
                    except OSError:
                        pass
                for t in nuevas:
                    nav.cerrar_pestana(t.get("id"))
                if crudo.startswith(b"%PDF"):
                    return crudo, "", "descarga"
                ultimo = "el archivo descargado no es un PDF"
        b._dormir(1)
    for t in [t for t in (nav.pestanas() if nav else []) if t.get("id") not in antes_tabs]:
        nav.cerrar_pestana(t.get("id"))
    return None, "", ultimo


def _pdf_en_visor(perfil: Path) -> None:
    """En el perfil del programa: que el navegador MUESTRE los PDF en su visor (no los baje)."""
    pref = perfil / "Default" / "Preferences"
    try:
        d = json.loads(pref.read_text(encoding="utf-8")) if pref.exists() else {}
    except (OSError, ValueError):
        d = {}
    d.setdefault("plugins", {})["always_open_pdf_externally"] = False
    d.setdefault("download", {})["prompt_for_download"] = False
    try:
        pref.parent.mkdir(parents=True, exist_ok=True)
        pref.write_text(json.dumps(d), encoding="utf-8")
    except OSError:
        pass


INTENTOS_PDF = 3


# ------------------------------------------------------------------ modo directo (3.37): sin tocar el formulario
# David 21/12: «no se ha movido de ahí» (foto: el formulario sin año y la lista de siempre, 1 a 10 de 3754). El
# programa escribía en las cajitas y pulsaba «Buscar», pero la página no buscaba. Ahora, desde la misma página
# abierta en su navegador (así responde desde Ecuador y con su sesión), se le piden los datos como los pide la
# propia página (pieza scriptcase: lista completa de 1000 en 1000, ficha y PDF), sin escribir ni pulsar nada.
_JS_PEDIR = r"""
(async (url, cuerpo, ref) => {
  try {
    const op = { method: cuerpo === null ? "GET" : "POST", credentials: "include", referrerPolicy: "unsafe-url" };
    if (cuerpo !== null) { op.body = cuerpo; op.headers = { "Content-Type": "application/x-www-form-urlencoded" }; }
    try { if (ref && new URL(ref, location.href).origin === location.origin) op.referrer = new URL(ref, location.href).href; } catch (e) {}
    const r = await fetch(url, op);
    const v = new Uint8Array(await r.arrayBuffer()); let s = "";
    for (let i = 0; i < v.length; i += 0x8000) s += String.fromCharCode.apply(null, v.subarray(i, i + 0x8000));
    return { b64: btoa(s), tipo: r.headers.get("content-type") || "", estado: r.status };
  } catch (e) { return { error: String(e) }; }
})"""


def pedir_en_pagina(tab, espera: float = 120):
    """pedir(url, datos, referente) -> (bytes, tipo) hecho por la página abierta en el navegador (pieza scriptcase)."""
    import base64
    import urllib.parse
    from piezas import scriptcase

    def pedir(url, datos=None, referente=""):
        cuerpo = urllib.parse.urlencode(datos) if datos is not None else None
        r = tab.evaluar(f"{_JS_PEDIR}({json.dumps(url)}, {json.dumps(cuerpo)}, {json.dumps(referente)})",
                        espera, promesa=True)
        if not isinstance(r, dict):
            raise scriptcase.ErrorSitio("La página no respondió.")
        if r.get("error"):
            raise scriptcase.ErrorSitio(f"La página no pudo pedir los datos ({r['error']}).")
        if int(r.get("estado") or 200) >= 400:
            raise scriptcase.ErrorSitio(f"El sitio respondió con error {r.get('estado')}.")
        return base64.b64decode(r.get("b64") or ""), str(r.get("tipo") or "")
    return pedir


def _fila_scriptcase(f: dict) -> dict:
    from piezas import scriptcase
    campo = lambda palabra: next((v for k, v in f.items() if not k.startswith("_") and palabra in k), "")  # noqa: E731
    return fila_de({"titulo": scriptcase.titulo_de(f), "fecha": campo("fecha"), "tipo": campo("tipo")})


def lista_directa(sb, anios, aviso=lambda t: None, parado=lambda: False) -> tuple[list[dict], dict, int]:
    """Toda la lista de convenios (1000 por pedido) -> (convenios de los años pedidos, por año, total)."""
    todos, total = [], 0
    for filas, total in sb.paginas(parado):
        todos += [_fila_scriptcase(f) for f in filas]
        aviso(f"Lista de convenios: {len(todos)} de {total}")
    if total and len(todos) < total and not parado():
        raise RuntimeError(f"Se leyeron {len(todos)} de {total} convenios.")
    elegidos = [c for c in todos if c["anio"] in set(anios)]
    por_anio = {str(a): {"pagina": sum(1 for c in elegidos if c["anio"] == a),
                         "leidos": sum(1 for c in elegidos if c["anio"] == a)} for a in anios}
    return elegidos, por_anio, total


def ficha_directa(sb, fila_sc: dict, pedir) -> dict:
    """Ficha + PDF de una fila de la página actual de la lista (sin abrir nada en pantalla)."""
    from piezas import scriptcase
    f = sb.ficha(fila_sc)
    campos = {L.norm(e): v for e, v in f.campos}
    out = {**de_la_ficha(campos), "pdf_nombre": f.archivo or ("PDF" if f.pdf else ""), "v": VERSION_FICHA}
    if not f.pdf:
        return out
    out["link"] = f.pdf
    try:
        crudo, tipo = pedir(f.pdf, None, f.pdf.split("?")[0].rsplit("/", 1)[0] + "/")
    except scriptcase.ErrorSitio as e:
        _bitacora(f"{codigo_de(f.titulo)}: SIN PDF (directo) — {e}")
        return {**out, "aviso": f"No se pudo leer el PDF: {e}"}
    if not crudo.startswith(b"%PDF"):
        _bitacora(f"{codigo_de(f.titulo)}: SIN PDF (directo) — llegó {tipo or 'otra cosa'} ({len(crudo) // 1024} KB)")
        return {**out, "aviso": "No se pudo leer el PDF: el sitio devolvió una página en vez del PDF."}
    _bitacora(f"{codigo_de(f.titulo) or f.titulo[:60]}: PDF leído directo ({len(crudo) // 1024} KB)")
    return {**out, "como": "directo", **_leido(crudo)}


def fichas_directas(sb, pedir, pendientes: list[dict], fichas: dict, aviso, parado, faltan: list) -> None:
    """Abre las fichas pendientes en orden de prioridad: por cada grupo se recorre la lista (1000 por página) y se
    abren las de esa página (los enlaces solo valen para la página mostrada)."""
    orden = {clave_de(c): i for i, c in enumerate(pendientes)}
    grupos = [set(list(orden)[i:i + 200]) for i in range(0, len(orden), 200)]
    hechas = 0
    for grupo in grupos:
        for filas, _total in sb.paginas(parado):
            for fs in filas:
                if parado():
                    faltan.append("fichas: se detuvo")
                    return
                c = _fila_scriptcase(fs)
                k = clave_de(c)
                if k not in grupo:
                    continue
                grupo.discard(k)
                hechas += 1
                aviso(f"Ficha y PDF {hechas} de {len(orden)}: {c.get('codigo') or c['titulo'][:50]}")
                previa = fichas.get(k) or {}
                try:
                    nueva = ficha_directa(sb, fs, pedir)
                    if "aviso" not in nueva:
                        previa.pop("aviso", None)
                except Exception as e:  # noqa: BLE001
                    _bitacora(f"{c.get('codigo') or c['titulo'][:60]}: ERROR {e}")
                    nueva = {"aviso": f"Error: {e}"}
                fichas[k] = {**previa, **nueva, "intentos": int(previa.get("intentos") or 0) + 1,
                             "leido": dt.datetime.now().isoformat(timespec="minutes")}
                guardar_fichas(fichas)
            if not grupo:
                break


def falta(f: dict) -> bool:
    """¿Hay que (volver a) abrir esta ficha? Nunca leída; leída sin monto ni PDF; o con PDF que no se pudo leer
    (hasta 3 intentos, para no quedarse en uno que el sitio nunca entrega)."""
    if not f.get("leido"):
        return True
    if f.get("monto") is None and not f.get("link"):
        return int(f.get("intentos") or 1) < INTENTOS_PDF
    if f.get("pdf_nombre") and not (f.get("objeto") or f.get("pdf_leido")):
        return int(f.get("intentos") or 1) < INTENTOS_PDF
    return False


def orden_fichas(lista: list[dict], elegir=None, parroquias=()) -> list[dict]:
    """David 21/12: «que revise TODOS los convenios en los años programados». Primero los de sus obras (PP),
    luego los demás de sus parroquias y al final todos los otros; lo ya leído no se repite."""
    vistos, out = set(), []
    grupos = [list(elegir(lista)) if elegir else [],
              [c for c in lista if parroquias and parroquia_en(c["titulo"], list(parroquias))], lista]
    for g in grupos:
        for c in g:
            k = clave_de(c)
            if k not in vistos:
                vistos.add(k)
                out.append(c)
    return out


def traer(t=None, anios=ANIOS, nav_preferido: str = "", parroquias=(), elegir=None, solo_fichas=False) -> dict:
    """Abre su navegador, baja los convenios de los años pedidos y los guarda. Devuelve un resumen.
    elegir(convenios) -> los convenios cuya ficha y PDF se abren (si no, todos los de `parroquias`).
    solo_fichas: no vuelve a recorrer el listado; abre solo las fichas que faltan."""
    from piezas import cdp
    parado = (lambda: bool(t is not None and getattr(t, "parar", False)))

    def aviso(texto, i=0):
        if t is not None:
            t.avisar(i, len(anios) + 1, texto)
    perfil = rutas.carpeta_local() / "perfil_convenios"
    _pdf_en_visor(perfil)
    nav = cdp.Navegador(perfil, carpeta() / "bajando", nav_preferido)
    tab = nav.abrir()
    todos, por_anio, faltan, pendientes = [], {}, [], []
    abiertos = 0
    try:
        b = Busqueda(tab, parado=parado)
        b.nav = nav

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
        sb = pedir = None
        try:                                       # 3.37: primero sin tocar el formulario
            inicio()
            from piezas import scriptcase
            pedir = pedir_en_pagina(tab)
            sb = scriptcase.Buscador(URL, pedir=pedir)
            if not solo_fichas:
                aviso("Leyendo la lista completa de convenios...", 1)
                todos, por_anio, _t = lista_directa(sb, anios, lambda x: aviso(x, 1), parado)
                _bitacora(f"LISTA directa: {len(todos)} convenios de {', '.join(map(str, anios))} (de {_t} en total)")
            else:
                sb.abrir()
        except Exception as e:  # noqa: BLE001
            _bitacora(f"LISTA directa no funcionó ({e}); se usa el formulario de la página")
            sb, todos, por_anio = None, [], {}
        for i, anio in enumerate(() if (solo_fichas or sb is not None) else anios, 1):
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
        if solo_fichas:
            previo = leer()
            todos, por_anio = previo.get("convenios") or [], previo.get("por_anio") or {}
        ruta = guardar(todos, por_anio, faltan)
        # ficha y PDF de los convenios de SUS parroquias (los que ya se leyeron antes no se repiten)
        fichas = leer_fichas()
        for k in [k for k, f in fichas.items() if not ficha_buena(f)]:   # viejas: el PDF pudo ser de otro convenio
            viejo = (fichas.pop(k) or {}).get("pdf")
            try:
                if viejo and Path(viejo).parent == carpeta() / "PDF":
                    Path(viejo).unlink(missing_ok=True)
            except OSError:
                pass
        for vieja in [carpeta() / "PDF", nav.descargas]:   # David 20/12: no quiere los PDF en su carpeta
            for x in (vieja.glob("*.pdf") if vieja.exists() else []):
                try:
                    x.unlink()
                except OSError:
                    pass
        try:
            (carpeta() / "PDF").rmdir()                  # solo si quedó vacía
        except OSError:
            pass
        lista = leer(ruta).get("convenios", [])
        pendientes = [c for c in orden_fichas(lista, elegir, parroquias) if falta(fichas.get(clave_de(c)) or {})]
        abiertos = len(pendientes)
        if sb is not None and pendientes:
            try:
                fichas_directas(sb, pedir, pendientes, fichas, lambda x: aviso(x, len(anios)), parado, faltan)
                pendientes = []
            except Exception as e:  # noqa: BLE001
                _bitacora(f"FICHAS directas no funcionaron ({e}); se usa la página")
                fichas = leer_fichas()
                pendientes = [c for c in pendientes if falta(fichas.get(clave_de(c)) or {})]
        for k, c in enumerate(pendientes, 1):
            if parado():
                faltan.append("fichas: se detuvo")
                break
            aviso(f"Ficha y PDF {k} de {len(pendientes)}: {c.get('codigo') or c['titulo'][:50]}", len(anios))
            c = {x: c.get(x) for x in ("anio", "fecha", "tipo", "titulo", "codigo", "clave")}
            previa = fichas.get(clave_de(c)) or {}
            try:
                nueva = _ficha_y_pdf(b, c, inicio)
                if "aviso" not in nueva:
                    previa.pop("aviso", None)
                fichas[clave_de(c)] = {**previa, **nueva, "intentos": int(previa.get("intentos") or 0) + 1,
                                       "leido": dt.datetime.now().isoformat(timespec="minutes")}
            except Exception as e:  # noqa: BLE001  (un convenio raro no para a los demás)
                _bitacora(f"{c.get('codigo') or c['titulo'][:60]}: ERROR {e}")
                fichas[clave_de(c)] = {**previa, "aviso": f"Error: {e}", "intentos": int(previa.get("intentos") or 0) + 1,
                                       "leido": dt.datetime.now().isoformat(timespec="minutes")}
            guardar_fichas(fichas)
    finally:
        nav.cerrar()
    ruta = guardar(todos, por_anio, faltan)
    fichas = leer_fichas()
    return {"abiertos": abiertos, "archivo": str(ruta), "n": len(todos), "por_anio": por_anio, "faltan": faltan,
            "fichas": sum(1 for f in fichas.values() if f.get("monto") is not None),
            "pdfs": sum(1 for f in fichas.values() if f.get("pdf_leido")),
            "sin_pdf": sum(1 for f in fichas.values() if f.get("pdf_nombre") and not f.get("pdf_leido")),
            "total_fichas": sum(1 for f in fichas.values() if f.get("leido")),
            "objetos": sum(1 for f in fichas.values() if f.get("objeto"))}
