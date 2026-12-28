"""Buscar en la «Búsqueda Avanzada» de Quipux (GAD Ibarra) con la sesión de la persona. SOLO LEE.

Salió de MatrizPP 3.42-3.45 (app/quipux_web.py), probado en el Quipux real con la sesión de David el 2026-12-21:
  - La persona entra con SU usuario en la ventana del navegador; el programa nunca ve ni guarda la clave.
  - Con esa sesión se le pide a Quipux, desde la misma página (fetch con la sesión), cada página de
    `busqueda/busqueda_paginador.php` igual que la pide la pantalla de Búsqueda Avanzada.
  - «Todos» = txt_estado 999, txt_sino_firma 2, txt_categoria y txt_tipificacion VACÍAS (con categoría «0» Quipux
    no devuelve NADA). 30 filas por página (las filas con «→» son copias del mismo documento), páginas con
    adodb_next_page. El rango de fechas no puede pasar de 12 meses: se busca AÑO por año.
  - La 1.ª página de cada búsqueda tarda ~60-80 s en el Quipux real (las demás < 1 s).
  - txt_texto busca en el asunto Y en el texto del documento.
  - Si se piden muchas cosas seguidas Quipux responde «Se están recibiendo muchas peticiones»: se espera y reintenta.
  - PDF y anexos: los mismos pedidos que hace la pantalla del documento (anexos/anexos_lista.php por POST y
    anexos/anexos_descargar_archivo.php), tomados del «Archivador Quipux» v0.10 que David ya usaba con su Quipux.
  - Leer la LISTA no marca nada. Abrir un documento (verradicado.php, su recorrido) lo marca como «leído».
No envía, no archiva, no reasigna ni cambia nada en Quipux.

Uso:
    con = Conexion(url)                  # abre Firefox (o Brave/Chrome/Edge) en Quipux, perfil propio
    con.esperar_entrada(aviso, parado)   # espera a que la persona entre con su usuario
    docs = buscar(con.sesion, con.ruta, con.campos, Consulta(texto="...", desde="2023-01-01", hasta="2026-12-21"))
    con.cerrar()
"""
from __future__ import annotations

import base64
import datetime as dt
import html as H
import json
import re
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote, unquote, urlencode, urlparse

QUIPUX = {"Quipux docs3 (principal)": "https://docs3.ibarra.gob.ec:8056/",
          "Quipux docs1": "https://docs1.ibarra.gob.ec:8054/"}
URL = "https://docs3.ibarra.gob.ec:8056/"
RUTA_AVANZADA = "busqueda/busqueda.php"
PAUSA = 0.6
ESPERA_BLOQUEO = 25
FRASE_BLOQUEO = "muchas peticiones"
ESPERA_RESPUESTA = 300
MAX_ARCHIVO = 12 * 1024 * 1024      # un anexo más grande que esto no se baja (se anota)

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

# formulario = null (GET) o el cuerpo de un POST; binario = el archivo en base64 (si no pasa del máximo)
JS_ENVIAR = r"""
(async (ruta, formulario, binario, maximo) => {
  const o = {credentials: 'include'};
  if (formulario !== null) { o.method = 'POST'; o.body = formulario;
    o.headers = {'Content-Type': 'application/x-www-form-urlencoded'}; }
  const r = await fetch(ruta, o);
  const ct = r.headers.get('content-type') || '', cd = r.headers.get('content-disposition') || '';
  const s0 = {ok: r.ok, status: r.status, url: r.url, ct: ct, cd: cd};
  if (binario && Number(r.headers.get('content-length') || 0) > maximo) return {...s0, grande: true, data: ''};
  const buf = new Uint8Array(await r.arrayBuffer());
  if (binario) {
    if (buf.length > maximo) return {...s0, grande: true, data: ''};
    let s = ''; const paso = 0x8000;
    for (let i = 0; i < buf.length; i += paso) s += String.fromCharCode.apply(null, buf.subarray(i, i + paso));
    return {...s0, data: btoa(s)};
  }
  let cs = (ct.match(/charset=([^;]+)/i) || [null, 'utf-8'])[1].trim(), txt;
  try { txt = new TextDecoder(cs).decode(buf); } catch (e) { txt = new TextDecoder('utf-8').decode(buf); }
  return {...s0, data: txt};
})(%s)
"""


class QuipuxError(Exception):
    """Mensaje claro, en español, para mostrar tal cual."""


def norm(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or ""))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().upper()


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


def leer_avanzada(html: str, pagina: int = 1) -> tuple[list[dict], bool]:
    """Resultados de busqueda_paginador.php -> (documentos, ¿hay otra página?). Las filas con «→» son copias del
    mismo documento que le llegaron a otra persona: se juntan con el original y se anota quién más lo tiene."""
    cab: list[str] = []
    m = re.search(r"No\.\s*Documento", html, re.I)
    if m:
        cab = [norm(c) for c in _celdas(_fila_en(html, m.start()))]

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
        num = celda_num.replace("→", "").strip() or H.unescape(m.group(2)).strip() or m.group(1)
        fecha = col(celdas, "FECHA DOCUMENTO") or next((c for c in celdas if re.match(r"\d{4}-\d{2}-\d{2}", c)), "")
        quien = ", ".join(x for x in (col(celdas, "USUARIO ACTUAL"), col(celdas, "AREA ACTUAL")) if x)
        d = docs.get(num)
        if d is None:
            d = docs[num] = {"id": m.group(1), "numero": num, "fecha": fecha[:10],
                             "referencia": col(celdas, "NO. DE REFERENCIA"), "asunto": col(celdas, "ASUNTO"),
                             "de": col(celdas, "DE"), "para": col(celdas, "PARA"),
                             "tipo_doc": col(celdas, "TIPO DE DOCUMENTO"), "estado": col(celdas, "ESTADO"),
                             "lo_tienen": []}
        elif not copia and d["id"] != m.group(1):
            continue
        if quien and quien not in d["lo_tienen"]:
            d["lo_tienen"].append(quien)
    return list(docs.values()), hay_otra_pagina(html, pagina)


def param_pagina(html: str) -> str:
    m = re.search(r"(\w+_next_page)(?:=|&#61;)\d+", html or "")
    return m.group(1) if m else "adodb_next_page"


def hay_otra_pagina(html: str, pagina: int) -> bool:
    html = html or ""
    nums = {int(n) for n in re.findall(r"_next_page(?:=|&#61;)(\d+)", html)}
    if any(n > pagina for n in nums):
        return True
    m = re.search(r"P(?:á|&aacute;|a)gina\s*\d+\s*(?:/|de)\s*(\d+)", html, re.I)
    return bool(m and int(m.group(1)) > pagina)


def total_avanzada(html: str) -> int | None:
    m = re.search(r"(?:registros|documentos)\s+encontrados\s*:?\s*(?:<[^>]+>\s*)*([\d.,]+)", html or "", re.I)
    return int(re.sub(r"\D", "", m.group(1))) if m and re.sub(r"\D", "", m.group(1)) else None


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
        if elegida is not None:                  # sin «selected» el navegador usa la PRIMERA opción
            out[m.group(1)] = elegida.group(1)
    return out


def leer_recorrido(html: str) -> list[dict]:
    """El recorrido de un documento (verradicado.php ... &menu_ver=1): quién lo pasó a quién, cuándo y qué dijo."""
    m = re.search(r"<th[^>]*>\s*(?:<[^>]+>\s*)*Acci(?:ó|&oacute;|o)n", html, re.I)
    if not m:
        return []
    cab = [norm(c) for c in _celdas(_fila_en(html, m.start()))]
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


def leer_anexos(html: str) -> list[dict]:
    """La lista de anexos de un documento (anexos_lista.php): [{"codigo", "nombre", "tipo"}]."""
    out = []
    for m in re.finditer(r"<tr[^>]*\bid=['\"]?tr_anexo_(?!detalle_)([^'\"\s>]+)[^>]*>(.*?)(?=<tr[^>]*\bid=['\"]?tr_anexo_|$)",
                         html or "", re.S | re.I):
        cuerpo = m.group(2)
        celda = (re.search(r"<td[^>]*fjs_anexos_mostrar_detalle_archivo[^>]*>(.*?)</td>", cuerpo, re.S | re.I)
                 or re.search(r"<b[^>]*>(.*?)</b>", cuerpo, re.S | re.I))
        nombre = _txt(celda.group(1)) if celda else _txt(cuerpo.split("</tr", 1)[0])
        t = re.search(r"anexos_descargar_archivo\(\s*'[^']*',\s*'[^']*',\s*'?(\d+)", H.unescape(cuerpo))
        out.append({"codigo": m.group(1), "nombre": nombre[:200], "tipo": t.group(1) if t else "0"})
    return out


def link(d: dict, url: str = URL) -> str:
    """El enlace para abrir ese Quipux como lo abre la Búsqueda Avanzada (ojo: lo marca como «leído»)."""
    if not d.get("id"):
        return ""
    return (f"{url.rstrip('/')}/verradicado.php?verrad={d['id']}&textrad={quote(d.get('numero', ''))}"
            "&menu_ver_tmp=3&tipo_ventana=popup")


# ------------------------------------------------------------------ hablar con Quipux
class Sesion:
    """Pide páginas a Quipux con la sesión abierta en el navegador (solo lee). `tab` tiene evaluar(js, espera,
    promesa=True) (cdp.Pestana o firefox.PestanaFirefox)."""

    def __init__(self, tab, base: str = URL, dormir=time.sleep, parado=lambda: False, pausa=PAUSA):
        self.tab, self.base = tab, base.rstrip("/") + "/"
        self._dormir, self.parado, self.pausa = dormir, parado, pausa
        self.pedidos = 0
        self.param_pagina = "adodb_next_page"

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
                                      "vuelva a buscar.")
                self._dormir(ESPERA_BLOQUEO)
                continue
            if not r.get("ok"):
                raise QuipuxError(f"Quipux no respondió (código {r.get('status')}). Puede que se haya cerrado la "
                                  "sesión: vuelva a entrar en la ventana del navegador.")
            return texto
        return ""

    def enviar(self, ruta: str, formulario: str | None = None, binario: bool = False) -> dict:
        """Como `pedir`, pero también manda un formulario (POST) o trae un archivo: {"datos", "tipo", "nombre"}.
        Un archivo de más de MAX_ARCHIVO no se baja («grande»)."""
        url = ruta if ruta.startswith("http") else self.base + ruta.lstrip("./")
        args = ", ".join(json.dumps(x) for x in (url, formulario, binario, MAX_ARCHIVO))
        for intento in range(4):
            if self.parado():
                raise QuipuxError("Se detuvo.")
            self._dormir(self.pausa)
            self.pedidos += 1
            r = self.tab.evaluar(JS_ENVIAR % args, ESPERA_RESPUESTA, promesa=True) or {}
            datos = base64.b64decode(r.get("data") or "") if binario else str(r.get("data") or "")
            muestra = datos[:4000].decode("latin1") if binario else datos
            if not muestra.startswith("%PDF") and FRASE_BLOQUEO in H.unescape(muestra).lower():
                if intento == 3:
                    raise QuipuxError("Quipux pidió ir más despacio varias veces seguidas. Espere unos minutos y "
                                      "vuelva a intentar: sigue con lo que falta.")
                self._dormir(ESPERA_BLOQUEO)
                continue
            m = re.search(r"filename\*?=(?:UTF-8'')?\"?([^\";]+)", str(r.get("cd") or ""), re.I)
            return {"ok": bool(r.get("ok")), "estado": r.get("status"), "datos": datos, "tipo": str(r.get("ct") or ""),
                    "nombre": unquote(m.group(1)).strip() if m else "", "grande": bool(r.get("grande"))}
        return {}

    def entro(self) -> bool:
        """¿Ya hay sesión? (la pantalla de la Búsqueda Avanzada trae su formulario)."""
        try:
            h = self.pedir(RUTA_AVANZADA)
        except Exception:  # noqa: BLE001
            return False
        return "txt_texto" in h or "busqueda_paginador" in h

    def avanzada(self, ruta: str, campos: dict, q: dict, pagina: int = 1) -> str:
        """Una página de la Búsqueda Avanzada. `q` = los campos de la consulta (txt_texto, fechas, número...)."""
        p = {"orderNo": "", "orderTipo": "desc"}
        if pagina > 1:
            p[self.param_pagina] = str(pagina)
        p.update({"txt_tipo_busqueda": "avanzada", "txt_nume_documento": "", "rad_nume_docu_exacto": "1",
                  "txt_nume_referencia": "", "txt_usua_remitente": "", "txt_usua_destinatario": "",
                  "txt_texto": "", "txt_tipo_documento": "0", "txt_categoria": "", "txt_tipificacion": "",
                  "txt_fecha_desde": "", "txt_fecha_hasta": "", "txt_inst_codi": "", "txt_depe_codi": "0",
                  "txt_usua_codi": "0", "txt_estado": "999", "txt_tipo_fecha": "0", "txt_campo_metadato": "",
                  "txt_sino_firma": "2", "txt_reporte": ""})
        p.update({k: v for k, v in campos.items() if k in p and k not in q and not k.startswith("txt_fecha")
                  and k not in ("txt_texto", "txt_nume_documento", "txt_usua_remitente", "txt_usua_destinatario")})
        p.update(q)
        return self.pedir(ruta.rsplit("/", 1)[0] + "/busqueda_paginador.php?" + urlencode(p))


def hallar_avanzada(s: Sesion) -> tuple[str, dict]:
    h = s.pedir(RUTA_AVANZADA)
    if "busqueda_paginador" in h or "txt_tipo_busqueda" in h or "txt_texto" in h:
        return RUTA_AVANZADA, campos_avanzada(h)
    raise QuipuxError("No se encontró la Búsqueda Avanzada de Quipux. ¿Entró con su usuario?")


# ------------------------------------------------------------------ la búsqueda
@dataclass
class Consulta:
    texto: str = ""                 # busca en el asunto Y el texto del documento
    numero: str = ""                # número de documento (o parte)
    referencia: str = ""
    remitente: str = ""             # «De» (nombre)
    destinatario: str = ""          # «Para» (nombre)
    desde: str = ""                 # AAAA-MM-DD
    hasta: str = ""

    def campos(self) -> dict:
        q = {"txt_texto": self.texto.strip()[:70]}
        if self.numero.strip():
            q.update({"txt_nume_documento": self.numero.strip(), "rad_nume_docu_exacto": "0"})
        for k, v in (("txt_nume_referencia", self.referencia), ("txt_usua_remitente", self.remitente),
                     ("txt_usua_destinatario", self.destinatario)):
            if v.strip():
                q[k] = v.strip()
        return q

    def vacia(self) -> bool:
        return not any(x.strip() for x in (self.texto, self.numero, self.referencia, self.remitente,
                                           self.destinatario))

    def nombre(self) -> str:
        partes = [self.texto, self.numero, self.referencia, self.remitente, self.destinatario]
        return " ".join(p.strip() for p in partes if p.strip())[:60] or "busqueda"


def rangos_anuales(desde: str, hasta: str) -> list[tuple[str, str]]:
    """Quipux no deja más de 12 meses: un rango por año calendario (del más nuevo al más viejo)."""
    d = dt.date.fromisoformat(desde)
    h = dt.date.fromisoformat(hasta)
    if h < d:
        d, h = h, d
    out = []
    for a in range(d.year, h.year + 1):
        ini = max(d, dt.date(a, 1, 1))
        fin = min(h, dt.date(a, 12, 31))
        out.append((ini.isoformat(), fin.isoformat()))
    return out[::-1]


def buscar(s: Sesion, ruta: str, campos: dict, consulta: Consulta, aviso=lambda i, n, t: None,
           al_avanzar=None, max_paginas: int = 1000) -> tuple[list[dict], list[str]]:
    """Todas las páginas, año por año. Busca en todas las áreas; si así no sale nada, con el área y el servidor
    que trae la pantalla (por si la cuenta solo deja buscar en su área). Devuelve (documentos, problemas)."""
    docs: dict[str, dict] = {}
    problemas: list[str] = []
    rangos = rangos_anuales(consulta.desde, consulta.hasta)
    todas = {**campos, "txt_depe_codi": "0", "txt_usua_codi": "0"}
    usar, decidido, llena = todas, False, 0
    for n_r, (desde, hasta) in enumerate(rangos, 1):
        q = {**consulta.campos(), "txt_fecha_desde": desde, "txt_fecha_hasta": hasta}
        pagina, total, vistos = 1, None, set()
        while pagina <= max_paginas:
            aviso(n_r - 1, len(rangos), f"Año {desde[:4]} · página {pagina} · {len(docs)} documentos hasta ahora"
                  + (" (la primera página de cada año tarda ~1 minuto)" if pagina == 1 else ""))
            try:
                h = s.avanzada(ruta, usar, q, pagina)
                if pagina == 1:
                    if "_next_page" in h:
                        s.param_pagina = param_pagina(h)
                    total = total_avanzada(h)
                filas, hay_mas = leer_avanzada(h, pagina)
                if filas:
                    decidido = True
                elif not decidido and pagina == 1 and campos.get("txt_depe_codi") not in (None, "", "0"):
                    decidido = True
                    h = s.avanzada(ruta, campos, q, pagina)
                    filas, hay_mas = leer_avanzada(h, pagina)
                    if filas:
                        usar, total = campos, total_avanzada(h)
            except QuipuxError:
                raise
            except Exception as e:  # noqa: BLE001
                problemas.append(f"{desde[:4]} página {pagina}: {e}")
                break
            ids = {d["id"] for d in filas}
            nuevos = ids - vistos
            vistos |= ids
            if pagina == 1:
                llena = max(llena, len(filas))
            for d in filas:
                k = d["numero"] or d["id"]
                viejo = docs.get(k)
                if viejo:
                    for x in d.get("lo_tienen") or []:
                        if x not in viejo["lo_tienen"]:
                            viejo["lo_tienen"].append(x)
                else:
                    docs[k] = d
            if not nuevos:
                break
            otra = hay_mas or (total is not None and len(vistos) < total) or \
                (total is None and llena >= 10 and len(filas) >= llena)
            if not otra:
                break
            pagina += 1
        else:                                          # se llegó a max_paginas y Quipux tenía más
            problemas.append(f"{desde[:4]}: solo las primeras {max_paginas} páginas"
                             + (f" ({len(vistos)} de {total} documentos)" if total else ""))
        if al_avanzar is not None:
            al_avanzar(ordenar(docs.values()), problemas)
    aviso(len(rangos), len(rangos), f"{len(docs)} documentos")
    return ordenar(docs.values()), problemas


def ordenar(docs) -> list[dict]:
    return sorted(docs, key=lambda d: (d.get("fecha", ""), d.get("numero", "")), reverse=True)


def recorrido(s: Sesion, d: dict) -> list[dict]:
    """Quién lo tuvo (ojo: abrirlo lo marca como «leído» en Quipux)."""
    return leer_recorrido(s.pedir(link(d, s.base).replace(s.base, "") + "&menu_ver=1"))


# ------------------------------------------------------------------ bajar el PDF y los anexos
def abrir_documento(s: Sesion, d: dict) -> str:
    """La página del documento (lo marca como «leído»). Quipux la pide antes de dar sus archivos."""
    return s.pedir(link(d, s.base).replace(s.base, ""))


def anexos(s: Sesion, d: dict) -> list[dict]:
    r = s.enviar("anexos/anexos_lista.php", f"radi_nume={quote(str(d['id']))}&chk_asociar_imagen=0")
    return leer_anexos(r.get("datos") or "")


def bajar_archivo(s: Sesion, d: dict, codigo: str = "", tipo: str = "0") -> dict:
    """El PDF del documento (sin `codigo`) o uno de sus anexos: {"datos", "nombre", "tipo", "grande", "problema"}."""
    ultimo: dict = {}
    for forma in ("download", "ver"):
        r = s.enviar(f"anexos/anexos_descargar_archivo.php?radi_nume={quote(str(d['id']))}&anex_codigo={quote(codigo)}"
                     f"&arch_tipo={quote(tipo)}&tipo_descarga={forma}", binario=True)
        ultimo = r or ultimo
        if r.get("grande"):
            return {**r, "problema": f"pesa más de {MAX_ARCHIVO // 1048576} MB"}
        datos = r.get("datos") or b""
        if datos[:1024].lstrip().startswith(b"%PDF") or (codigo and datos and "html" not in r["tipo"].lower()):
            return {**r, "problema": ""}
    return {**ultimo, "problema": f"Quipux no entregó el archivo ({ultimo.get('tipo') or 'sin respuesta'})"}


# ------------------------------------------------------------------ el navegador
class Conexion:
    """Firefox (Quipux «se abre en Firefox») con perfil propio; si no hay Firefox, Brave/Chrome/Edge.
    La sesión queda abierta para varias búsquedas; `cerrar()` cierra el navegador y su árbol de procesos."""

    def __init__(self, url: str = URL, perfil: Path | None = None, descargas: Path | None = None,
                 preferido: str = "", navegador=None):
        self.url = url.rstrip("/") + "/"
        self.host = urlparse(self.url).netloc
        self.sesion: Sesion | None = None
        self.ruta, self.campos = RUTA_AVANZADA, {}
        self.ff = self.cdp = None
        self._nav = navegador                 # para pruebas: objeto con pestanas() -> [{"url", "tab"}]
        if navegador is None:
            from . import rutas
            perfil = Path(perfil or rutas.carpeta_local())
            descargas = Path(descargas or rutas.carpeta_trabajo() / "bajados")
            from . import firefox
            if not preferido and firefox.buscar_firefox():
                self.ff = firefox.Firefox(perfil / "perfil_quipux_firefox", descargas).abrir(self.url)
            else:
                from . import cdp
                self.cdp = cdp.Navegador(perfil / "perfil_quipux", descargas, preferido)
                tab = self.cdp.abrir()
                try:
                    tab.llamar("Page.navigate", {"url": self.url}, 30)
                except Exception:  # noqa: BLE001
                    pass
                self.cdp.al_frente()

    def abierto(self) -> bool:
        """¿Sigue abierta la ventana del navegador? Se pregunta al navegador mismo (por su conexión), no al proceso:
        en Windows el firefox.exe que se lanza le pasa la ventana a otro proceso y termina enseguida (1.0 decía
        «Se cerró la ventana del navegador» con Quipux abierto, David 21/12)."""
        if self._nav is not None:
            return True
        try:
            if self.ff is not None:
                self.ff.contextos()
                return True
            if self.cdp is not None and self.cdp.puerto:
                from . import cdp
                cdp.http_json(f"http://127.0.0.1:{self.cdp.puerto}/json/version")
                return True
        except Exception:  # noqa: BLE001
            return False
        return False

    def pestanas(self) -> list:
        """Pestañas del sitio de Quipux, cada una con su objeto para evaluar JavaScript."""
        if self._nav is not None:
            return [p["tab"] for p in self._nav.pestanas() if self.host in str(p.get("url", ""))]
        if self.ff is not None:
            from . import firefox
            return [firefox.PestanaFirefox(self.ff, c["context"]) for c in self.ff.contextos()
                    if self.host in str(c.get("url", ""))]
        from . import cdp
        return [cdp.Pestana(p["webSocketDebuggerUrl"]) for p in self.cdp.pestanas()
                if p.get("webSocketDebuggerUrl") and self.host in str(p.get("url", ""))]

    def esperar_entrada(self, aviso=lambda t: None, parado=lambda: False, espera: float = 900,
                        dormir=time.sleep) -> Sesion:
        """Espera a que la persona entre con su usuario en la ventana del navegador (hasta 15 minutos)."""
        if self.sesion is not None:
            if self.sesion.entro():
                return self.sesion
            self.sesion = None
        aviso("Entre a Quipux con su usuario y clave en la ventana del navegador (el programa no los ve)...")
        fin = time.monotonic() + espera
        while time.monotonic() < fin:
            if parado():
                raise QuipuxError("Se detuvo.")
            if not self.abierto():
                raise QuipuxError("Se cerró la ventana del navegador. Vuelva a buscar y entre a Quipux.")
            try:
                tabs = self.pestanas()
            except Exception:  # noqa: BLE001  (el navegador todavía arrancando o cambiando de página)
                tabs = []
            for tab in tabs:
                s = Sesion(tab, self.url, parado=parado)
                if s.entro():
                    self.sesion = s
                    self.ruta, self.campos = hallar_avanzada(s)
                    return s
                if self._nav is None and self.cdp is not None:
                    tab.cerrar()                      # la conexión de esa pestaña no se usa
            dormir(3)
        raise QuipuxError("No se pudo entrar a Quipux (pasaron 15 minutos). Vuelva a buscar y entre con su usuario "
                          "en la ventana del navegador.")

    def mostrar(self, url: str) -> None:
        """Abre una dirección en una pestaña nueva del navegador del programa (con la sesión de Quipux)."""
        try:
            if self.ff is not None:
                c = self.ff.llamar("browsingContext.create", {"type": "tab"}).get("context")
                if c:
                    self.ff.navegar(c, url)
            elif self.cdp is not None:
                (self.cdp.raiz or self.cdp.tab).llamar("Target.createTarget", {"url": url}, 15)
                self.cdp.al_frente()
        except Exception as e:  # noqa: BLE001
            raise QuipuxError(f"No se pudo abrir en el navegador: {e}") from e

    def cerrar(self) -> None:
        for n in (self.ff, self.cdp):
            if n is not None:
                try:
                    n.cerrar()
                except Exception:  # noqa: BLE001
                    pass
        self.ff = self.cdp = None
        self.sesion = None


__all__ = ["Conexion", "Consulta", "QuipuxError", "Sesion", "abrir_documento", "anexos", "bajar_archivo", "buscar",
           "campos_avanzada", "leer_anexos", "leer_avanzada", "leer_recorrido", "link", "rangos_anuales", "recorrido", "QUIPUX", "URL"]
