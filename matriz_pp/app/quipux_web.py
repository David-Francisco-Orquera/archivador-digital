"""Quipux del Presupuesto Participativo (David 21/12/2026).

«Revisa todos los Quipux que tengan relación con el presupuesto participativo o con cualquier proyecto de la
información que estamos tratando: a veces hay cambios de priorización y ahí siempre existe algún registro; con eso
tenemos un historial de qué pasó, podemos añadir comentarios y no dejar cabos sueltos.»

Se basa en su «Archivador Quipux» (v0.10, Firefox + selenium), que ya funcionaba en el GAD:
  - Quipux del GAD (sistema Quipux en PHP): https://docs3.ibarra.gob.ec:8056/
  - La persona entra con SU usuario en la ventana del navegador; el programa nunca ve ni guarda la clave.
  - Con esa sesión, el programa le pide a Quipux, desde la misma página (fetch con la sesión), la lista de cada
    bandeja: `cuerpo_paginador.php?carpeta=N&txt_fecha_desde=AAAA-MM-DD&txt_fecha_hasta=...&busqRadicados=texto...`.
    «Texto a Buscar» busca en Número de documento, Asunto y No. de referencia (mínimo 3 letras) y el rango de
    fechas no puede pasar de 12 meses. Cada página trae 20; las demás con `adodb_next_page=2, 3...` (el programa
    viejo no lo sabía y se quedaba con 20: «se tomaron 20»).
  - Si se piden muchas cosas seguidas Quipux responde «Se están recibiendo muchas peticiones»: se va despacio
    (0,6 s entre pedidos) y, si pasa, se espera 25 s y se reintenta.
  - Leer la LISTA no marca nada. Abrir un documento (verradicado.php: su información o su recorrido) lo marca como
    «leído» en Quipux: por eso el recorrido de cada documento solo se lee si la persona dice que sí.
Solo lee: no envía, no archiva, no reasigna ni cambia nada en Quipux.
"""
from __future__ import annotations

import datetime as dt
import html as H
import json
import re
import time
from pathlib import Path

import openpyxl

from piezas import rutas

from . import convenios_web as CW
from . import formato_tablero as F
from . import lectura as L

URL = "https://docs3.ibarra.gob.ec:8056/"
DESDE_ANIO = 2023
# lo que se escribe en «Texto a Buscar» (busca en el asunto, el número y la referencia)
TERMINOS = ("participativo", "prioriz", "PSM-", "-PS-", "cogesti")
PAUSA = 0.6
ESPERA_BLOQUEO = 25
FRASE_BLOQUEO = "muchas peticiones"
# la 1.ª página de cada búsqueda tarda en el Quipux real ~1 minuto (21/12: 57 s un mes, 78 s un año); las demás <1 s
ESPERA_RESPUESTA = 300
# las que no sirven para el historial (borradores y eliminados)
SIN_HISTORIA = ("ELIMINAD", "ELABORACI", "NO ENVIAD")
CONOCIDAS = {"10": "Archivados", "12": "Reasignados"}   # vistas en el diagnóstico de su Archivador Quipux

JS_PEDIR = r"""
(async (ruta) => {
  const r = await fetch(ruta, {credentials: 'include'});
  const ct = r.headers.get('content-type') || '';
  const buf = new Uint8Array(await r.arrayBuffer());
  let cs = (ct.match(/charset=([^;]+)/i) || [null, 'utf-8'])[1].trim(), txt;
  try { txt = new TextDecoder(cs).decode(buf); } catch (e) { txt = new TextDecoder('utf-8').decode(buf); }
  return {ok: r.ok, status: r.status, url: r.url, data: txt};
})(%s)
"""


class QuipuxError(Exception):
    """Mensaje claro, en español, para mostrar tal cual."""


# ------------------------------------------------------------------ guardar / leer
def carpeta() -> Path:
    d = rutas.carpeta_trabajo() / "Quipux"
    d.mkdir(parents=True, exist_ok=True)
    return d


def archivo() -> Path:
    return carpeta() / "quipux_pp.json"


def leer(ruta: Path | None = None) -> dict:
    ruta = Path(ruta) if ruta else archivo()
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar(docs: list[dict], bandejas: dict, faltan: list[str], recorridos: dict | None = None,
            ruta: Path | None = None) -> Path:
    ruta = Path(ruta) if ruta else archivo()
    previo = leer(ruta)
    rec = {**(previo.get("recorridos") or {}), **(recorridos or {})}
    docs = sorted(docs, key=lambda d: (d.get("fecha", ""), d.get("numero", "")), reverse=True)
    ruta.write_text(json.dumps({"bajado": dt.datetime.now().isoformat(timespec="minutes"), "url": URL,
                                "bandejas": bandejas, "faltan": faltan, "documentos": docs, "recorridos": rec},
                               ensure_ascii=False, indent=1), encoding="utf-8")
    return ruta


# ------------------------------------------------------------------ leer el HTML de Quipux
def _txt(h: str) -> str:
    h = re.sub(r"<br\s*/?>", " ", h or "", flags=re.I)
    return re.sub(r"\s+", " ", H.unescape(re.sub(r"<[^>]+>", " ", h))).replace("\xa0", " ").strip()


def _celdas(fila_html: str) -> list[str]:
    return [_txt(c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", fila_html, re.S | re.I)]


def _fila_en(html: str, pos: int) -> str:
    ini = html.lower().rfind("<tr", 0, pos)
    fin = html.lower().find("</tr>", pos)
    return html[ini:fin] if ini >= 0 and fin > 0 else ""


def leer_lista(html: str) -> tuple[list[dict], int, int]:
    """La lista de una bandeja (cuerpo_paginador.php) -> (documentos, total encontrados, páginas)."""
    total = re.search(r"registros encontrados:\s*(?:<[^>]+>\s*)*(\d+)", html, re.I)
    pags = re.search(r"P(?:á|&aacute;|a)gina\s*\d+\s*/\s*(\d+)", html, re.I)
    total = int(total.group(1)) if total else 0
    paginas = int(pags.group(1)) if pags else 1
    cab: list[str] = []
    m = re.search(r"N(?:ú|&uacute;|u)mero Documento", html, re.I)
    if m:
        cab = [L.norm(c) for c in _celdas(_fila_en(html, m.start()))]

    def col(celdas, *nombres):
        for i, c in enumerate(cab):
            if any(c.startswith(n) for n in nombres) and i < len(celdas):
                return celdas[i]
        return ""
    docs, vistos = [], set()
    for m in re.finditer(r"checkValue\[(\d+)\]", html):
        fila = _fila_en(html, m.start())
        if not fila or m.group(1) + fila[:40] in vistos:
            continue
        vistos.add(m.group(1) + fila[:40])
        celdas = _celdas(fila)
        car = re.search(r"carpeta=(\d+)", fila)
        fecha = col(celdas, "FECHA DOCUMENTO") or next((c for c in celdas if re.match(r"\d{4}-\d{2}-\d{2}", c)), "")
        docs.append({"id": m.group(1), "numero": col(celdas, "NUMERO DOCUMENTO", "NO. DOCUMENTO"),
                     "fecha": fecha[:10], "de": col(celdas, "DE"), "para": col(celdas, "PARA", "DESTINATARIO"),
                     "asunto": col(celdas, "ASUNTO"), "estado": col(celdas, "ESTADO"),
                     "comentario": col(celdas, "COMENTARIO"), "carpeta": car.group(1) if car else ""})
    return docs, total, paginas


def leer_avanzada(html: str, pagina: int = 1) -> tuple[list[dict], bool]:
    """Los resultados de la «Búsqueda Avanzada» (busqueda/busqueda_paginador.php) -> (documentos, ¿hay otra página?).
    Cada fila trae mostrar_documento("ID","NÚMERO"); las filas con «→» son copias del mismo documento que le llegaron
    a otra persona (se juntan con el original y se anota quién más lo tiene)."""
    cab: list[str] = []
    m = re.search(r"No\.\s*Documento", html, re.I)
    if m:
        cab = [L.norm(c) for c in _celdas(_fila_en(html, m.start()))]

    def col(celdas, *nombres):
        for i, c in enumerate(cab):
            if any(c.startswith(n) for n in nombres) and i < len(celdas):
                return celdas[i]
        return ""
    docs: dict[str, dict] = {}
    for m in re.finditer(r"mostrar_documento\(\s*[\"']([^\"']+)[\"']\s*,\s*[\"']([^\"']*)[\"']", html):
        fila = _fila_en(html, m.start())
        if not fila:
            continue
        celdas = _celdas(fila)
        celda_num = col(celdas, "NO. DOCUMENTO") or (celdas[0] if celdas else "")
        copia = "→" in celda_num
        # el número se toma de su columna (3.41): si el segundo dato de mostrar_documento() no es el número, todos
        # los documentos se juntaban en uno solo y quedaban «muy pocos»
        num = celda_num.replace("→", "").strip() or H.unescape(m.group(2)).strip() or m.group(1)
        fecha = col(celdas, "FECHA DOCUMENTO") or next((c for c in celdas if re.match(r"\d{4}-\d{2}-\d{2}", c)), "")
        quien = ", ".join(x for x in (col(celdas, "USUARIO ACTUAL"), col(celdas, "AREA ACTUAL")) if x)
        d = docs.get(num)
        if d is None:
            d = docs[num] = {"id": m.group(1), "numero": num, "fecha": fecha[:10],
                             "referencia": col(celdas, "NO. DE REFERENCIA"), "asunto": col(celdas, "ASUNTO"),
                             "de": col(celdas, "DE"), "para": col(celdas, "PARA"),
                             "tipo_doc": col(celdas, "TIPO DE DOCUMENTO"), "estado": col(celdas, "ESTADO"),
                             "comentario": "", "carpeta": "", "lo_tienen": []}
        elif not copia and d["id"] != m.group(1):
            continue
        if quien and quien not in d["lo_tienen"]:
            d["lo_tienen"].append(quien)
    return list(docs.values()), hay_otra_pagina(html, pagina)


def param_pagina(html: str) -> str:
    """Cómo llama Quipux al número de página en sus enlaces (normalmente adodb_next_page)."""
    m = re.search(r"(\w+_next_page)(?:=|&#61;)\d+", html or "")
    return m.group(1) if m else "adodb_next_page"


def hay_otra_pagina(html: str, pagina: int) -> bool:
    """¿Hay una página después de esta? Por los enlaces del paginador, por «Página 1/5» o por «>» / «Siguiente»."""
    html = html or ""
    nums = {int(n) for n in re.findall(r"_next_page(?:=|&#61;)(\d+)", html)}
    if any(n > pagina for n in nums):
        return True
    m = re.search(r"P(?:á|&aacute;|a)gina\s*\d+\s*(?:/|de)\s*(\d+)", html, re.I)
    return bool(m and int(m.group(1)) > pagina)


def total_avanzada(html: str) -> int | None:
    """Cuántos dice Quipux que encontró («registros encontrados: N»), si lo dice."""
    m = re.search(r"(?:registros|documentos)\s+encontrados\s*:?\s*(?:<[^>]+>\s*)*([\d.,]+)", html or "", re.I)
    return int(re.sub(r"\D", "", m.group(1))) if m and re.sub(r"\D", "", m.group(1)) else None


def leer_recorrido(html: str) -> list[dict]:
    """El recorrido de un documento (verradicado.php ... &menu_ver=1): quién lo pasó a quién, cuándo y qué dijo."""
    m = re.search(r"<th[^>]*>\s*(?:<[^>]+>\s*)*Acci(?:ó|&oacute;|o)n", html, re.I)
    if not m:
        return []
    cab = [L.norm(c) for c in _celdas(_fila_en(html, m.start()))]
    ini = max(0, html.lower().rfind("<tr", 0, m.start()))
    fin_tabla = html.lower().find("</table>", m.start())
    cuerpo = html[ini:fin_tabla if fin_tabla > 0 else len(html)]
    out = []
    for f in re.findall(r"<tr[^>]*>(.*?)</tr>", cuerpo, re.S | re.I)[1:]:
        c = _celdas(f)
        if len(c) < 2 or not any(c):
            continue
        d = {}
        for i, nombre in enumerate(cab):
            if i < len(c):
                k = ("accion" if nombre.startswith("ACCI") else "fecha" if nombre.startswith("FECHA") else
                     "de" if nombre == "DE" else "para" if nombre.startswith("PARA") else
                     "comentario" if nombre.startswith("COMENTARIO") or nombre.startswith("OBSERVA") else
                     "area" if nombre.startswith("AREA") else None)
                if k:
                    d[k] = c[i]
        if d:
            out.append(d)
    return out


def bandejas_del_menu(html: str) -> dict[str, str]:
    """carpeta -> nombre, del menú de Quipux (llamarListado('Recibidos', 3) o enlaces con carpeta=N)."""
    out = {}
    for m in re.finditer(r"llamarListado\(\s*['\"]([^'\"]+)['\"]\s*,\s*['\"]?(\d+)", html):
        out.setdefault(m.group(2), _txt(m.group(1)))
    for m in re.finditer(r"<a[^>]+carpeta=(\d+)[^>]*>(.*?)</a>", html, re.S | re.I):
        nombre = re.sub(r"\(\d+\)", "", _txt(m.group(2))).strip()
        if nombre and len(nombre) < 40:
            out.setdefault(m.group(1), nombre)
    return out


# ------------------------------------------------------------------ hablar con Quipux (en la PC de David)
class Sesion:
    """Pide páginas a Quipux con la sesión abierta en el navegador (solo lee)."""

    def __init__(self, tab, base: str, dormir=time.sleep, parado=lambda: False, pausa=PAUSA):
        self.tab, self.base = tab, base.rstrip("/") + "/"
        self._dormir, self.parado, self.pausa = dormir, parado, pausa
        self.pedidos = 0

    def pedir(self, ruta: str) -> str:
        url = ruta if ruta.startswith("http") else self.base + ruta.lstrip("./")
        for intento in range(4):
            if self.parado():
                raise QuipuxError("Se detuvo.")
            self._dormir(self.pausa)
            self.pedidos += 1
            r = self.tab.evaluar(JS_PEDIR % json.dumps(url), ESPERA_RESPUESTA, promesa=True) or {}
            texto = str(r.get("data") or "")
            if FRASE_BLOQUEO in H.unescape(texto).lower():
                if intento == 3:
                    raise QuipuxError("Quipux pidió ir más despacio varias veces seguidas. Espere unos minutos y "
                                      "vuelva a pulsar «Traer de Quipux...»: sigue con lo que falte.")
                self._dormir(ESPERA_BLOQUEO)
                continue
            if not r.get("ok"):
                raise QuipuxError(f"Quipux no respondió (código {r.get('status')}).")
            return texto
        return ""

    def lista(self, carpeta: str, desde: str, hasta: str, texto: str, pagina: int = 1) -> str:
        q = {"carpeta": carpeta, "txt_fecha_desde": desde, "txt_fecha_hasta": hasta, "estado": "-1",
             "busqRadicados": texto, "tipoLectura": "2", "slc_tarea_estado": "0", "radi_tipo": "0", "tipoanio": ""}
        if pagina > 1:
            q.update({"orderNo": "3", "orderTipo": "desc", "adodb_next_page": str(pagina)})
        from urllib.parse import urlencode
        return self.pedir("cuerpo_paginador.php?" + urlencode(q))

    def avanzada(self, ruta: str, campos: dict, desde: str, hasta: str, texto: str, pagina: int = 1) -> str:
        """Una página de la «Búsqueda Avanzada», pedida igual que la pide la pantalla de Quipux."""
        from urllib.parse import urlencode
        q = {"orderNo": "", "orderTipo": "desc"}
        if pagina > 1:
            q[getattr(self, "param_pagina", "adodb_next_page")] = str(pagina)
        q.update({"txt_tipo_busqueda": "avanzada", "txt_nume_documento": "", "rad_nume_docu_exacto": "1",
                  "txt_nume_referencia": "", "txt_usua_remitente": "", "txt_usua_destinatario": "",
                  "txt_texto": texto[:70], "txt_tipo_documento": "0", "txt_categoria": "", "txt_tipificacion": "",
                  "txt_fecha_desde": desde, "txt_fecha_hasta": hasta, "txt_inst_codi": "", "txt_depe_codi": "0",
                  "txt_usua_codi": "0", "txt_estado": "999", "txt_tipo_fecha": "0", "txt_campo_metadato": "",
                  "txt_sino_firma": "2", "txt_reporte": ""})
        # 3.42 (visto en el Quipux real con la sesión de David, 21/12): «Todos» es estado 999 y firma 2, y categoría
        # y tipificación van VACÍAS. Con categoría «0» Quipux no devuelve NADA (por eso salían solo los de antes).
        q.update({k: v for k, v in campos.items() if k in q and k not in ("txt_texto", "txt_fecha_desde",
                                                                         "txt_fecha_hasta")})
        return self.pedir(ruta.rsplit("/", 1)[0] + "/busqueda_paginador.php?" + urlencode(q))

    def entro(self) -> bool:
        """¿Ya hay sesión? (la lista de una bandeja responde con «registros encontrados»)."""
        try:
            h = self.lista("10", f"{dt.date.today().year}-01-01", dt.date.today().isoformat(), "zzzzq")
        except Exception:  # noqa: BLE001  (todavía en la página de entrada, o en otra página)
            return False
        return "registros encontrados" in h.lower()


def _rangos(desde_anio: int = DESDE_ANIO, hoy: dt.date | None = None) -> list[tuple[str, str]]:
    """Un rango por año (Quipux no deja más de 12 meses), hasta hoy."""
    hoy = hoy or dt.date.today()
    return [(f"{a}-01-01", min(dt.date(a, 12, 31), hoy).isoformat()) for a in range(desde_anio, hoy.year + 1)]


def _rangos_mensuales(desde_anio: int = DESDE_ANIO, hoy: dt.date | None = None) -> list[tuple[str, str]]:
    """Un rango por MES (3.41). Con un año entero Quipux puede cortar la lista (devolvía «muy pocos»); mes por mes
    cada búsqueda trae menos y no se pierde nada."""
    hoy = hoy or dt.date.today()
    out = []
    for a in range(desde_anio, hoy.year + 1):
        for m in range(1, 13):
            ini = dt.date(a, m, 1)
            if ini > hoy:
                break
            fin = min((dt.date(a + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)), hoy)
            out.append((ini.isoformat(), fin.isoformat()))
    return out


def buscar(s: Sesion, bandejas: dict[str, str], terminos=TERMINOS, rangos=None, aviso=lambda t: None,
           ya: dict | None = None) -> tuple[list[dict], list[str]]:
    """Busca cada término en cada bandeja y año, todas las páginas. Junta lo repetido (un documento puede estar en
    Enviados y en Archivados)."""
    docs: dict[str, dict] = dict(ya or {})
    faltan = []
    rangos = rangos or _rangos()
    for car, nombre in bandejas.items():
        if any(x in L.norm(nombre) for x in SIN_HISTORIA):
            continue
        for desde, hasta in rangos:
            for t in terminos:
                aviso(f"Quipux · {nombre} · {desde[:4]} · «{t}»")
                pagina, paginas = 1, 1
                while pagina <= paginas:
                    try:
                        filas, _total, paginas = leer_lista(s.lista(car, desde, hasta, t, pagina))
                    except QuipuxError:
                        raise
                    except Exception as e:  # noqa: BLE001
                        faltan.append(f"{nombre} {desde[:4]} «{t}»: {e}")
                        break
                    for d in filas:
                        k = d["numero"] or d["id"]
                        viejo = docs.get(k)
                        if viejo:
                            if nombre not in viejo["bandejas"]:
                                viejo["bandejas"].append(nombre)
                        else:
                            docs[k] = {**d, "bandejas": [nombre], "carpeta": d.get("carpeta") or car}
                    pagina += 1
    return list(docs.values()), faltan


RUTAS_AVANZADA = ("busqueda/busqueda.php",)


def campos_avanzada(html: str) -> dict[str, str]:
    """Los valores que trae el formulario de la Búsqueda Avanzada (institución, área, servidor y los combos)."""
    out: dict[str, str] = {}
    for m in re.finditer(r"<input[^>]*>", html or "", re.I):
        t = m.group(0)
        n = re.search(r"name=['\"]?([\w]+)", t)
        v = re.search(r"value=['\"]([^'\"]*)['\"]", t)
        if not n or "radio" in t.lower() and "checked" not in t.lower():
            continue
        out.setdefault(n.group(1), H.unescape(v.group(1)) if v else "")
    for m in re.finditer(r"<select[^>]*name=['\"]?(\w+)[^>]*>(.*?)</select>", html or "", re.I | re.S):
        ops = re.findall(r"<option([^>]*)>", m.group(2), re.I)
        valores = [(re.search(r"value=['\"]?([^'\" >]*)", o, re.I), re.search(r"\bselected\b", o, re.I)) for o in ops]
        elegida = next((v for v, sel in valores if sel and v), None) or next((v for v, _ in valores if v), None)
        if elegida is not None:                  # sin «selected» el navegador usa la PRIMERA opción (como Firefox)
            out[m.group(1)] = elegida.group(1)
    return out


def hallar_avanzada(s: "Sesion", extra: list[str] | tuple = ()) -> tuple[str, dict] | None:
    """Abre (solo lee) la pantalla de la Búsqueda Avanzada y devuelve (ruta, valores del formulario)."""
    for ruta in list(extra) + list(RUTAS_AVANZADA):
        try:
            h = s.pedir(ruta)
        except QuipuxError:
            raise
        except Exception:  # noqa: BLE001
            continue
        if "busqueda_paginador" in h or "txt_tipo_busqueda" in h or 'name="txt_texto"' in h:
            return ruta, campos_avanzada(h)
    return None


def buscar_avanzada(s: "Sesion", ruta: str, campos: dict, terminos=TERMINOS, rangos=None, aviso=lambda t: None,
                    ya: dict | None = None, max_paginas: int = 1000, diagnostico: Path | None = None,
                    al_avanzar=None, nombre: str = "Búsqueda avanzada") -> tuple[list[dict], list[str]]:
    """Busca cada término en la «Búsqueda Avanzada» de Quipux, AÑO por año desde 2023 (Quipux deja 12 meses), todas
    las páginas (30 filas cada una; 2024 «participativo» = 100 páginas). Año por año y no mes por mes porque la
    primera página de cada búsqueda tarda ~1 minuto en el Quipux real.
    Busca en todas las áreas; si así no sale nada, con el área y el servidor que trae la pantalla.
    Sigue pidiendo páginas mientras el paginador diga que hay más o mientras cada página llegue llena con
    documentos nuevos (por si Quipux escribe el paginador de otra forma). Anota en `diagnostico` lo que trajo cada
    búsqueda, para comparar con lo que Quipux dice que encontró."""
    docs: dict[str, dict] = dict(ya or {})
    faltan: list[str] = []
    rangos = rangos or _rangos()
    todas = {**campos, "txt_depe_codi": "0", "txt_usua_codi": "0"}
    usar, decidido = todas, False
    lineas: list[str] = []
    llena = 0                                     # cuántas filas trae una página llena (se aprende de la primera)
    for n_r, (desde, hasta) in enumerate(rangos, 1):
        for t in terminos:
            pagina, traidos, total, vistos = 1, 0, None, set()
            while pagina <= max_paginas:
                aviso(f"Quipux · {nombre} · {desde[:4]} · «{t}» · página {pagina} ({len(docs)} documentos "
                      "hasta ahora; la primera página de cada búsqueda tarda ~1 minuto)")
                try:
                    h = s.avanzada(ruta, usar, desde, hasta, t, pagina)
                    if pagina == 1:
                        s.param_pagina = param_pagina(h) if "_next_page" in h else getattr(s, "param_pagina",
                                                                                          "adodb_next_page")
                        total = total_avanzada(h)
                        if diagnostico is not None and n_r == 1 and t == terminos[0]:
                            _guardar_html(diagnostico, "busqueda_avanzada_pagina1.html", h)
                    filas, hay_mas = leer_avanzada(h, pagina)
                    if filas:
                        decidido = True
                    elif not decidido and pagina == 1 and campos.get("txt_depe_codi") not in (None, "", "0"):
                        decidido = True    # se prueba una sola vez: ¿esta cuenta solo deja buscar en su área?
                        h = s.avanzada(ruta, campos, desde, hasta, t, pagina)
                        filas, hay_mas = leer_avanzada(h, pagina)
                        if filas:
                            usar = campos
                            total = total_avanzada(h)
                except QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    faltan.append(f"{nombre} {desde[:7]} «{t}»: {e}")
                    break
                ids = {d["id"] for d in filas}
                nuevos = ids - vistos
                vistos |= ids
                traidos += len(filas)
                if pagina == 1:
                    llena = max(llena, len(filas))
                for d in filas:
                    k = d["numero"] or d["id"]
                    viejo = docs.get(k)
                    if viejo:
                        if nombre not in viejo.setdefault("bandejas", []):
                            viejo["bandejas"].append(nombre)
                        for q in d.get("lo_tienen") or []:
                            if q not in viejo.setdefault("lo_tienen", []):
                                viejo["lo_tienen"].append(q)
                        for c in ("referencia", "tipo_doc"):
                            viejo[c] = viejo.get(c) or d.get(c, "")
                    else:
                        docs[k] = {**d, "bandejas": [nombre]}
                if not nuevos:
                    break                                   # la página repite lo mismo: no hay más
                otra = hay_mas or (total is not None and len(vistos) < total) or \
                    (total is None and llena >= 10 and len(filas) >= llena)
                if not otra:
                    break
                pagina += 1
            lineas.append(f"{desde[:10]}\t{t}\tpáginas {pagina}\tfilas {traidos}\tdistintos {len(vistos)}"
                          f"\tQuipux dice {total if total is not None else '?'}")
        if diagnostico is not None:
            _guardar_txt(diagnostico, "busqueda_avanzada.txt", "mes\ttérmino\tpáginas\tfilas\tdistintos\ttotal\n"
                         + "\n".join(lineas))
        if al_avanzar is not None:
            al_avanzar(list(docs.values()), faltan)
    return list(docs.values()), faltan


def _guardar_html(carpeta_: Path, nombre: str, texto: str) -> None:
    try:
        Path(carpeta_).mkdir(parents=True, exist_ok=True)
        (Path(carpeta_) / nombre).write_text(texto or "", encoding="utf-8")
    except OSError:
        pass


_guardar_txt = _guardar_html


# ------------------------------------------------------------------ solo las obras que faltan (David 21/12)
# «Esas que no aparecen en ningún lado: nos vamos a centrar en la búsqueda de esas obras; especializar el buscador
# solo para lo que falta.» Se busca el NOMBRE DEL BARRIO de cada obra (Quipux lo busca en el asunto y en el texto),
# solo en los años en que la obra tiene valor y el año anterior (la priorización se hace antes).
_GENERICAS = {"BARRIO", "BARRIOS", "COMUNIDAD", "SECTOR", "URBANIZACION", "URB", "CALLE", "CALLES", "AV", "AVENIDA",
              "PARROQUIA", "CENTRO", "CENTRAL", "LA", "EL", "LOS", "LAS", "DE", "DEL", "Y", "SAN", "SANTA", "NUEVO",
              "NUEVA", "ALTO", "BAJO", "VARIOS", "TODOS", "TODAS", "COMUNIDADES", "SECTORES", "COOPERATIVA", "COOP"}
_PREFIJOS = re.compile(r"^(?:(?:BARRIO|COMUNIDAD|SECTOR|URBANIZACION|URB|COOPERATIVA|COOP|CALLE|AVENIDA|AV)\.?\s+)+")
HECHOS = "faltantes_hechos.json"


def clave_barrio(barrio: str) -> str:
    """«BARRIO SAN JOSÉ DE CHORLAVÍ» -> «SAN JOSE DE CHORLAVI»: lo que se escribe en Quipux para buscarlo."""
    n = re.split(r"\s*[,;/(]\s*", str(barrio or ""))[0]
    n = _PREFIJOS.sub("", L.norm(n)).strip(" .,-")
    n = re.split(r"\s+Y\s+|\s+-\s+", n)[0].strip()
    palabras = [w for w in n.split() if w not in _GENERICAS]
    if not palabras or max(len(w) for w in palabras) < 4:
        return ""
    return n[:70]


def busquedas_faltantes(obras, hoy: dt.date | None = None, desde_anio: int = 2019) -> list[tuple[str, list[int]]]:
    """[(texto a buscar, [años])] para las obras que faltan: su barrio, en los años con valor y el anterior."""
    hoy = hoy or dt.date.today()
    por_clave: dict[str, set] = {}
    for o in obras:
        k = clave_barrio(getattr(o, "barrio", ""))
        if not k:
            continue
        anios = {int(a) for a, v in (getattr(o, "valores", None) or {}).items()
                 if str(a).isdigit() and (L.num(v) or 0) > 0}
        anios = anios | {a - 1 for a in anios} or set(range(DESDE_ANIO, hoy.year + 1))
        por_clave.setdefault(k, set()).update(a for a in anios if desde_anio <= a <= hoy.year)
    return sorted((k, sorted(a)) for k, a in por_clave.items() if a)


def _hechos() -> set:
    try:
        return set(json.loads((carpeta() / HECHOS).read_text(encoding="utf-8")))
    except (OSError, ValueError):
        return set()


def _anotar_hecho(clave: str) -> None:
    h = _hechos() | {clave}
    try:
        (carpeta() / HECHOS).write_text(json.dumps(sorted(h), ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def buscar_faltantes(s: "Sesion", ruta: str, campos: dict, obras, aviso=lambda t: None, ya: dict | None = None,
                     al_avanzar=None, hoy: dt.date | None = None) -> tuple[list[dict], list[str]]:
    """Busca en Quipux solo el barrio de cada obra que falta, año por año. Lo ya buscado no se repite."""
    docs = dict(ya or {})
    faltan: list[str] = []
    hechos = _hechos()
    pendientes = [(k, a) for k, anios in busquedas_faltantes(obras, hoy) for a in anios if f"{k}|{a}" not in hechos]
    hoy = hoy or dt.date.today()
    for i, (k, a) in enumerate(pendientes, 1):
        aviso(f"Búsqueda {i} de {len(pendientes)}: «{k}» en {a}")
        lista, mas = buscar_avanzada(s, ruta, campos, terminos=(k,),
                                     rangos=[(f"{a}-01-01", min(dt.date(a, 12, 31), hoy).isoformat())],
                                     aviso=lambda t, i=i: aviso(f"Búsqueda {i} de {len(pendientes)}: " + t),
                                     ya=docs, nombre="Búsqueda de obras que faltan", max_paginas=60)
        docs = {(d.get("numero") or d.get("id")): d for d in lista}
        faltan += mas
        if not mas:
            _anotar_hecho(f"{k}|{a}")
        if al_avanzar is not None:
            al_avanzar(list(docs.values()), faltan)
    return list(docs.values()), faltan


# ------------------------------------------------------------------ qué es cada Quipux y de qué obra
_RX_CAMBIO = re.compile(r"REPRIORIZ|CAMBIO\S* DE (LA )?PRIORIZ|MODIFICA\S* (DE )?(LA )?PRIORIZ|REFORMA|"
                        r"SUSTITU|REEMPLAZ|CAMBIO DE OBRA|CAMBIO DE PROYECTO")


def que_es(asunto: str) -> str:
    a = L.norm(asunto)
    if "PRIORIZ" in a and _RX_CAMBIO.search(a) or re.search(r"REPRIORIZ", a):
        return "Cambio de priorización"
    if "PRIORIZ" in a:
        return "Priorización"
    if CW.codigo_de(asunto) or "CONVENIO" in a:
        return "Convenio"
    if "PARTICIPATIV" in a:
        return "Presupuesto Participativo"
    return "Otro"


def link(d: dict) -> str:
    """El enlace para abrir ese Quipux (desde su bandeja, o como lo abre la Búsqueda Avanzada)."""
    if not d.get("id"):
        return ""
    if d.get("carpeta"):
        return f"{URL}verradicado.php?verrad={d['id']}&carpeta={d['carpeta']}"
    from urllib.parse import quote
    return f"{URL}verradicado.php?verrad={d['id']}&textrad={quote(d.get('numero', ''))}&menu_ver_tmp=3&tipo_ventana=popup"


def vincular(datos: dict, p) -> list[dict]:
    """Los Quipux del PP con su parroquia y, si se puede, las obras de su matriz (por código o por el nombre)."""
    docs = (datos or {}).get("documentos") or []
    if not docs or p is None:
        return []
    parroquias = p.parroquias() if hasattr(p, "parroquias") else []
    codigos = CW._codigos_matriz(p)
    conv = {c["codigo"]: c for c in (getattr(p, "convenios_web", None) or []) if c.get("codigo") and c.get("es_pp")}
    obras: dict[str, list] = {}
    for o in getattr(p, "obras", None) or []:
        obras.setdefault(o.parroquia, []).append(o)
    rec = (datos or {}).get("recorridos") or {}
    por_barrio: dict[str, list] = {}               # 3.45: el asunto nombra el barrio pero no la parroquia
    for o in getattr(p, "obras", None) or []:
        k = clave_barrio(getattr(o, "barrio", ""))
        if k:
            por_barrio.setdefault(" " + k + " ", []).append(o)
    out = []
    for d in docs:
        a = L.norm(d.get("asunto"))
        cod = CW.codigo_de(d.get("asunto", ""))
        par = CW.parroquia_en(d.get("asunto", ""), parroquias)
        v = {**d, "codigo": cod, "parroquia": par, "tipo": que_es(d.get("asunto", "")), "ids": [], "obras": [],
             "recorrido": rec.get(d.get("id"), [])}
        if cod and cod in conv:
            v["ids"], v["obras"] = list(conv[cod].get("ids") or []), list(conv[cod].get("obras") or [])
            v["parroquia"] = v["parroquia"] or conv[cod].get("parroquia", "")
        elif cod and cod in codigos:
            par_m, obras_m = codigos[cod]
            v["parroquia"] = v["parroquia"] or par_m
            v["obras"] = list(obras_m)
            v["ids"] = [o.id for o in obras.get(par_m, []) if o.obra in obras_m]
        elif par:
            parecidas = sorted(((CW._parecido(d.get("asunto", ""), o.obra, par, getattr(o, "barrio", "")), o)
                                for o in obras.get(par, [])), key=lambda x: -x[0])
            buenas = [o for s_, o in parecidas if s_ >= 0.6][:3]
            v["ids"], v["obras"] = [o.id for o in buenas], [o.obra for o in buenas]
        if not v["ids"] and por_barrio:
            texto = " " + re.sub(r"[^A-Z0-9 ]", " ", a) + " "
            cand = [o for k, os_ in por_barrio.items() if k in texto for o in os_]
            buenas = sorted(((CW._parecido(d.get("asunto", ""), o.obra, o.parroquia, getattr(o, "barrio", "")), o)
                             for o in cand), key=lambda x: -x[0])
            buenas = [o for s_, o in buenas if s_ >= 0.5][:3]
            if buenas:
                v["ids"], v["obras"] = [o.id for o in buenas], [o.obra for o in buenas]
                v["parroquia"] = v["parroquia"] or buenas[0].parroquia
        es_pp = ("PARTICIPATIV" in a or "PRIORIZ" in a or bool(v["ids"]) or (cod in conv) or (cod in codigos))
        if not es_pp:
            continue
        v["link"] = link(d)
        out.append(v)
    out.sort(key=lambda v: (v.get("fecha", ""), v.get("numero", "")), reverse=True)
    return out


# ------------------------------------------------------------------ Excel
COLS = [("Fecha", "fecha", 11), ("Número", "numero", 22), ("¿Qué es?", "tipo", 22), ("Parroquia", "parroquia", 16),
        ("Obra en su matriz", "obra", 40), ("Asunto", "asunto", 70), ("De", "de", 30), ("Para", "para", 30),
        ("Estado", "estado", 12), ("Lo tiene ahora", "lo_tienen", 34), ("Dónde se encontró", "bandejas", 20),
        ("Quipux", "link", 14)]


def excel(vinculados: list[dict], destino: Path, datos: dict | None = None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QUIPUX PP"
    bajado = str((datos or {}).get("bajado", "")).replace("T", " ")
    fila = F._titulo(ws, "Quipux del Presupuesto Participativo · historial",
                     "Lo que dice Quipux (asunto, de quién y para quién) sobre el Presupuesto Participativo, las "
                     "priorizaciones y sus convenios" + (f", leído el {bajado}" if bajado else "") + ". En rojo, los "
                     "cambios de priorización. " + F.generado(), len(COLS))
    F._cabecera(ws, fila, COLS)
    cab = fila
    for v in vinculados:
        fila += 1
        d = {**v, "fecha": CW.fecha_corta(v.get("fecha")), "obra": "; ".join(v.get("obras") or []),
             "bandejas": ", ".join(v.get("bandejas") or []), "lo_tienen": "; ".join(v.get("lo_tienen") or []),
             "link": "Abrir en Quipux" if v.get("link") else ""}
        for j, (_t, k, _a) in enumerate(COLS, 1):
            F._celda(ws, fila, j, d.get(k), fondo="FDECEC" if v["tipo"] == "Cambio de priorización" else None,
                     negrita=k == "numero", centro=k == "fecha")
            if k == "link" and v.get("link"):
                ws.cell(fila, j).hyperlink = v["link"]
    F._fin_tabla(ws, cab, len(COLS), len(vinculados), col_fija=3)
    con_rec = [v for v in vinculados if v.get("recorrido")]
    if con_rec:
        ws2 = wb.create_sheet("RECORRIDO")
        cols2 = [("Número", "numero", 22), ("Fecha", "fecha", 20), ("Acción", "accion", 22), ("De", "de", 30),
                 ("Para", "para", 30), ("Comentario", "comentario", 70)]
        f2 = F._titulo(ws2, "Recorrido de cada Quipux", "Quién lo pasó a quién y qué comentó. " + F.generado(),
                       len(cols2))
        F._cabecera(ws2, f2, cols2)
        c2, n = f2, 0
        for v in con_rec:
            for paso in v["recorrido"]:
                f2 += 1
                n += 1
                for j, (_t, k, _a) in enumerate(cols2, 1):
                    F._celda(ws2, f2, j, v["numero"] if k == "numero" else paso.get(k), negrita=k == "numero")
        F._fin_tabla(ws2, c2, len(cols2), n, col_fija=1)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"QUIPUX PP {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta


# ------------------------------------------------------------------ el recorrido completo (en la PC de David)
class _Navegador:
    """Firefox (Quipux «se abre en Firefox»: en Brave no se ve nada, David 21/12); si no hay Firefox, Brave/Chrome/
    Edge. Las dos cosas se ven igual para el resto: `pestanas()` -> [{"url", "tab"}], `cerrar()`."""

    def __init__(self, url: str, nav_preferido: str = ""):
        from piezas import firefox
        perfil = rutas.carpeta_local()
        if not nav_preferido and firefox.buscar_firefox():
            self.ff = firefox.Firefox(perfil / "perfil_quipux_firefox", carpeta() / "bajando").abrir(url)
            self.cdp = None
        else:
            from piezas import cdp
            self.ff = None
            self.cdp = cdp.Navegador(perfil / "perfil_quipux", carpeta() / "bajando", nav_preferido)
            tab = self.cdp.abrir()
            try:
                tab.llamar("Page.navigate", {"url": url}, 30)
            except Exception:  # noqa: BLE001
                pass
            self.cdp.al_frente()

    def pestanas(self) -> list[dict]:
        if self.ff is not None:
            from piezas import firefox
            return [{"url": c["url"], "tab": firefox.PestanaFirefox(self.ff, c["context"])}
                    for c in self.ff.contextos()]
        from piezas import cdp
        out = []
        for p_ in self.cdp.pestanas():
            if p_.get("webSocketDebuggerUrl"):
                out.append({"url": p_.get("url", ""), "ws": p_["webSocketDebuggerUrl"],
                            "tab": None, "_cdp": cdp})
        return out

    def tab(self, p_: dict):
        if p_.get("tab") is not None:
            return p_["tab"]
        p_["tab"] = p_["_cdp"].Pestana(p_["ws"])
        return p_["tab"]

    def cerrar(self) -> None:
        (self.ff or self.cdp).cerrar()


def traer(t=None, nav_preferido: str = "", recorridos: bool = False, url: str = URL, espera_entrada: float = 900,
          dormir=time.sleep, navegador=None, faltantes=None) -> dict:
    """Abre Firefox en Quipux, espera a que la persona entre con su usuario y lee las bandejas."""
    from urllib.parse import urlparse
    parado = (lambda: bool(t is not None and getattr(t, "parar", False)))

    def aviso(texto, i=0, n=0):
        if t is not None:
            t.avisar(i, n or 1, texto)
    host = urlparse(url).netloc
    nav = navegador or _Navegador(url, nav_preferido)
    faltan, docs, bandejas, rec = [], [], {}, {}
    try:
        aviso("Entre a Quipux con su usuario y clave en la ventana del navegador (el programa no los ve)...")
        fin = time.monotonic() + espera_entrada
        s = None
        while s is None and time.monotonic() < fin and not parado():
            dormir(3)
            for p_ in nav.pestanas():
                if host not in str(p_.get("url", "")):
                    continue
                prueba = Sesion(nav.tab(p_), url, dormir=dormir, parado=parado)
                if prueba.entro():
                    s = prueba
                    break
        if s is None:
            raise QuipuxError("No se pudo entrar a Quipux (pasaron 15 minutos o se detuvo). Vuelva a pulsar "
                              "«Traer de Quipux...» y entre con su usuario en la ventana del navegador.")
        aviso("Ya entró. Buscando la Búsqueda Avanzada...")
        menu = ""
        for p_ in nav.pestanas():
            if host in str(p_.get("url", "")):
                try:
                    menu += s.pedir(p_["url"])
                except QuipuxError:
                    raise
                except Exception:  # noqa: BLE001
                    pass
        for marco in re.findall(r"<frame[^>]+src=['\"]?([^'\" >]+)", menu, re.I):
            try:
                menu += s.pedir(marco)
            except QuipuxError:
                raise
            except Exception:  # noqa: BLE001
                pass
        previo = {(d.get("numero") or d.get("id")): d for d in leer().get("documentos") or []}
        extra = [u for u in re.findall(r"""(?:src|href|location\.href)\s*=\s*['"]?([^'" >]*busqueda[^'" >]*\.php)""",
                                       menu, re.I) if "paginador" not in u]
        av = hallar_avanzada(s, extra)
        if faltantes is not None:                # solo las obras que faltan (por su barrio)
            if not av:
                raise QuipuxError("No se encontró la Búsqueda Avanzada de Quipux: sin ella no se pueden buscar las "
                                  "obras que faltan.")
            bandejas = {"avanzada": "Búsqueda avanzada", "faltantes": "Búsqueda de obras que faltan"}
            docs, faltan = buscar_faltantes(s, av[0], av[1], faltantes, aviso=aviso, ya=previo,
                                            al_avanzar=lambda d, f: guardar(d, bandejas, f))
        elif av:                                 # lo principal: la Búsqueda Avanzada (todas las áreas)
            aviso("Buscando en la Búsqueda Avanzada de Quipux...")
            bandejas = {"avanzada": "Búsqueda avanzada"}
            docs, faltan = buscar_avanzada(s, av[0], av[1], aviso=aviso, ya=previo, diagnostico=carpeta(),
                                           al_avanzar=lambda d, f: guardar(d, bandejas, f))
        else:
            faltan.append("No se encontró la pantalla de Búsqueda Avanzada: se buscó solo en sus bandejas.")
            bandejas = bandejas_del_menu(menu)
        if not av and not bandejas:                         # sin menú: se prueba qué carpetas responden con una lista
            for n in range(0, 31):
                try:
                    h = s.lista(str(n), f"{dt.date.today().year}-01-01", dt.date.today().isoformat(), "zzzzq")
                except QuipuxError:
                    raise
                except Exception:  # noqa: BLE001
                    continue
                if "registros encontrados" in h.lower():
                    bandejas[str(n)] = CONOCIDAS.get(str(n), f"Bandeja {n}")
        if not av:
            docs, mas = buscar(s, bandejas, aviso=aviso, ya=previo)
            faltan += mas
        guardar(docs, bandejas, faltan)
        if recorridos:
            ya = leer().get("recorridos") or {}
            pp = [d for d in docs if d.get("id") and d["id"] not in ya and
                  ("PARTICIPATIV" in L.norm(d.get("asunto")) or "PRIORIZ" in L.norm(d.get("asunto")))]
            for i, d in enumerate(pp, 1):
                if parado():
                    faltan.append("recorridos: se detuvo")
                    break
                aviso(f"Recorrido {i} de {len(pp)}: {d.get('numero')}")
                try:
                    rec[d["id"]] = leer_recorrido(s.pedir(link(d).replace(URL, "") + "&menu_ver=1"))
                except QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    faltan.append(f"recorrido {d.get('numero')}: {e}")
                if i % 10 == 0:
                    guardar(docs, bandejas, faltan, rec)
    finally:
        if docs or rec:
            guardar(docs, bandejas, faltan, rec)
        nav.cerrar()
    return {"archivo": str(archivo()), "n": len(docs), "bandejas": list(bandejas.values()), "faltan": faltan,
            "recorridos": len(rec)}
