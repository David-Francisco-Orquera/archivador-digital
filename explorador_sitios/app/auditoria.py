"""REVISAR LO GUARDADO (auditor): mira lo que ya se bajó de un sitio, SIN volver a recorrerlo, y dice qué
está bien, qué conviene repetir y qué falta. Puede dejar en la lista SOLO lo malo para que «Continuar donde
quedó» lo repita (lo bueno no se toca).

Revisa:
  - pantallas que en realidad son la página de entrada (se guardó la clave en vez del contenido);
  - pantallas vacías o casi vacías; archivos que ya no están en la carpeta;
  - pantallas repetidas (mismo contenido con otra dirección);
  - pantallas sin la lista de cuadros/botones (guardadas con una versión vieja del programa);
  - documentos vacíos o escaneados (sin texto para buscar);
  - entradas del menú del sitio que nunca se guardaron;
  - lo que quedó con error o pendiente.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import re
import urllib.parse
from pathlib import Path

from piezas import excel

from . import nucleo, web

MIN_TEXTO = 80          # menos letras que esto = pantalla casi vacía
ENTRADA = re.compile(r"<input[^>]+type=[\"']?password", re.I)
AVISO_ENTRADA = re.compile(r"iniciar sesi[oó]n|inicie sesi[oó]n|contrase[ñn]a|sesi[oó]n (ha )?(expir|caduc|termin)|"
                           r"viewexpired", re.I)
MENU = re.compile(r"<ul[^>]+class=\"[^\"]*(layout-menu|ui-menu|ui-panelmenu|sidebar|nav)[^\"]*\"", re.I)
ENLACE = re.compile(r"<a\b[^>]*\bhref=\"([^\"#][^\"]*)\"[^>]*>(.*?)</a>", re.I | re.S)

GRAVEDAD = {"mal": "Mal (conviene repetir)", "revisar": "Revisar", "info": "Información"}


def _texto_plano(html: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html))


def revisar(carpeta: Path) -> dict:
    """Devuelve {'hallazgos': [...], 'resumen': {...}, 'faltan_menu': [...]}. No cambia nada."""
    carpeta = Path(carpeta)
    idx = nucleo.Indice(carpeta)
    try:
        filas = idx.filas()
        textos = {u: (t or "") for u, t in idx.db.execute("SELECT url, texto FROM textos")}
        con_campos = {u for (u,) in idx.db.execute("SELECT url FROM campos")}
    finally:
        idx.cerrar()
    aj = nucleo.leer_ajustes(carpeta)
    modo_navegador = bool(aj.get("navegador"))
    hallazgos: list[dict] = []

    def anotar(f, gravedad, motivo, repetir=False):
        hallazgos.append({"url": f["url"], "titulo": f.get("titulo") or "", "gravedad": gravedad, "motivo": motivo,
                          "repetir": repetir, "clase": f.get("clase") or "pagina"})

    huellas: dict[str, str] = {}
    guardadas: set[str] = set()
    menu: dict[str, str] = {}
    paginas_bien = [f for f in filas if f["estado"] == "bien" and f["clase"] == "pagina"]
    docs_bien = [f for f in filas if f["estado"] == "bien" and f["clase"] == "documento"]
    for f in paginas_bien:
        guardadas.add(f["url"].split("#")[0])
        ruta = carpeta / (f["archivo"] or "")
        if not f["archivo"] or not ruta.exists():
            anotar(f, "mal", "El archivo guardado ya no está en la carpeta", True)
            continue
        try:
            html = ruta.read_text(encoding="utf-8", errors="replace")
        except OSError:
            anotar(f, "mal", "No se pudo abrir el archivo guardado", True)
            continue
        texto = textos.get(f["url"]) or _texto_plano(html)
        principal = texto.split("[CAMPOS Y BOTONES]")[0]
        if ENTRADA.search(html) and (AVISO_ENTRADA.search(principal[:1500]) or len(principal.strip()) < 600):
            anotar(f, "mal", "Se guardó la pantalla de ENTRADA (pedía la clave), no el contenido", True)
            continue
        if len(principal.strip()) < MIN_TEXTO:
            anotar(f, "revisar", f"Casi vacía ({len(principal.strip())} letras): quizá no terminó de cargar", True)
            continue
        h = hashlib.sha1(re.sub(r"\s+", " ", principal).strip().encode("utf-8", "replace")).hexdigest()
        if h in huellas:
            anotar(f, "info", f"Mismo contenido que «{huellas[h]}» (repetida; no hace falta repetirla)")
            continue
        else:
            huellas[h] = f["titulo"] or f["url"]
        if modo_navegador and f["url"] not in con_campos:
            anotar(f, "revisar", "Sin la lista de cuadros y botones (se guardó con una versión vieja)", True)
        if MENU.search(html):                     # entradas del menú del sitio que aparecen en esta pantalla
            for m in ENLACE.finditer(html[:400000]):
                href, txt = m.group(1), _texto_plano(m.group(2)).strip()
                u = web.normalizar(urllib.parse.urljoin(f["url"], href))
                if u and txt and web.mismo_sitio(u, aj.get("inicio") or f["url"], bool(aj.get("subdominios"))) \
                        and not web.es_peligroso(u, txt) and web.extension(u) not in web.DOCUMENTOS:
                    menu.setdefault(u, txt[:80])
    for f in docs_bien:
        ruta = carpeta / (f["archivo"] or "")
        if not f["archivo"] or not ruta.exists() or ruta.stat().st_size == 0:
            anotar(f, "mal", "El documento falta o está vacío", True)
        elif not (textos.get(f["url"]) or "").strip() and ruta.suffix.lower() in (".pdf", ".docx", ".xlsx"):
            anotar(f, "info", "Documento sin texto (escaneado o protegido): solo se encuentra por su nombre")
    for f in filas:
        if f["estado"] == "error":
            nota = (f["nota"] or "").lower()
            otra = ("sesi" in nota or "entrar" in nota) and "aparte" not in nota
            anotar(f, "revisar", f"No se pudo: {f['nota'] or 'sin detalle'}", otra)
        elif f["estado"] == "pendiente":
            anotar(f, "info", "Falta revisarla (use «Continuar donde quedó»)")
    todas = {f["url"].split("#")[0] for f in filas}
    faltan_menu = [{"url": u, "texto": t} for u, t in sorted(menu.items(), key=lambda x: x[1])
                   if u not in guardadas and u not in todas]
    malas = sum(h["gravedad"] == "mal" for h in hallazgos)
    rev = sum(h["gravedad"] == "revisar" for h in hallazgos)
    urls_bien = {f["url"] for f in paginas_bien}
    paginas_ok = len(paginas_bien) - len({h["url"] for h in hallazgos
                                          if h["url"] in urls_bien and h["gravedad"] in ("mal", "revisar")})
    total = max(1, len(paginas_bien))
    pct = round(100 * paginas_ok / total)
    if not paginas_bien:
        nota, veredicto = "rojo", "Todavía no hay pantallas guardadas."
    elif pct >= 85 and malas == 0:
        nota, veredicto = "verde", "Lo guardado está BIEN y sirve para consultar y para futuros programas."
    elif pct >= 60:
        nota, veredicto = "amarillo", "Lo guardado sirve en buena parte; conviene repetir solo lo marcado."
    else:
        nota, veredicto = "rojo", "Mucho de lo guardado no sirve (pantallas de entrada o vacías): repita lo marcado."
    resumen = {"pantallas": len(paginas_bien), "pantallas_bien": paginas_ok, "porcentaje": pct,
               "documentos": len(docs_bien), "malas": malas, "revisar": rev,
               "con_campos": len(con_campos & {f["url"] for f in paginas_bien}),
               "repetidas": sum(h["motivo"].startswith("Mismo contenido") for h in hallazgos),
               "faltan_menu": len(faltan_menu), "para_repetir": len({h["url"] for h in hallazgos if h["repetir"]}),
               "semaforo": nota, "veredicto": veredicto, "fecha": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
    return {"hallazgos": hallazgos, "resumen": resumen, "faltan_menu": faltan_menu}


def texto_resumen(r: dict) -> str:
    s = r["resumen"]
    return "\n".join([
        f"{ {'verde': '🟢', 'amarillo': '🟡', 'rojo': '🔴'}[s['semaforo']] } {s['veredicto']}",
        "",
        f"Pantallas guardadas: {s['pantallas']} (bien: {s['pantallas_bien']}, {s['porcentaje']}%)",
        f"Documentos: {s['documentos']}",
        f"Con lista de cuadros y botones: {s['con_campos']}",
        f"Mal (conviene repetir): {s['malas']}   Para revisar: {s['revisar']}   Repetidas: {s['repetidas']}",
        f"Entradas del menú que nunca se guardaron: {s['faltan_menu']}",
        f"Se pueden volver a hacer solas: {s['para_repetir'] + s['faltan_menu']}",
    ])


def guardar_informe(carpeta: Path, r: dict) -> Path:
    """REVISION_LO_GUARDADO.xlsx (+ .md para Claude) en la carpeta del sitio."""
    carpeta = Path(carpeta)
    s = r["resumen"]
    res = [[k, v] for k, v in (
        ("Fecha de la revisión", s["fecha"]), ("Resultado", s["veredicto"]),
        ("Pantallas guardadas", s["pantallas"]), ("Pantallas bien", f"{s['pantallas_bien']} ({s['porcentaje']}%)"),
        ("Documentos", s["documentos"]), ("Con lista de cuadros y botones", s["con_campos"]),
        ("Mal (conviene repetir)", s["malas"]), ("Para revisar", s["revisar"]), ("Repetidas", s["repetidas"]),
        ("Entradas del menú sin guardar", s["faltan_menu"]),
        ("Se pueden volver a hacer solas", s["para_repetir"] + s["faltan_menu"]))]
    orden = {"mal": 0, "revisar": 1, "info": 2}
    hs = sorted(r["hallazgos"], key=lambda h: (orden[h["gravedad"]], h["motivo"]))
    hojas = [excel.Hoja("Resumen", [("Qué", 38), ("Resultado", 70)], res),
             excel.Hoja("Hallazgos", [("Gravedad", 22), ("Qué pasa", 60), ("Título", 40), ("Dirección", 60),
                                      ("Se repite sola", 14)],
                        [[GRAVEDAD[h["gravedad"]], h["motivo"], h["titulo"], h["url"], "Sí" if h["repetir"] else ""]
                         for h in hs],
                        amarillas={(i, 0) for i, h in enumerate(hs) if h["gravedad"] != "info"})]
    if r["faltan_menu"]:
        hojas.append(excel.Hoja("Falta del menú", [("Entrada del menú", 40), ("Dirección", 70)],
                                [[x["texto"], x["url"]] for x in r["faltan_menu"]]))
    xlsx = carpeta / "REVISION_LO_GUARDADO.xlsx"
    try:
        excel.guardar(hojas, xlsx)
    except PermissionError:
        xlsx = carpeta / f"REVISION_LO_GUARDADO {dt.datetime.now():%H%M%S}.xlsx"
        excel.guardar(hojas, xlsx)
    L = [f"# Revisión de lo guardado ({s['fecha']})", "", texto_resumen(r), ""]
    for g in ("mal", "revisar"):
        sel = [h for h in hs if h["gravedad"] == g]
        if sel:
            L += [f"## {GRAVEDAD[g]}", ""] + [f"- {h['titulo'][:90]} — {h['url']} — {h['motivo']}" for h in sel[:300]] + [""]
    if r["faltan_menu"]:
        L += ["## Entradas del menú sin guardar", ""] + [f"- {x['texto']} — {x['url']}" for x in r["faltan_menu"][:300]]
    (carpeta / "REVISION_LO_GUARDADO.md").write_text("\n".join(L), encoding="utf-8")
    return xlsx


def preparar_repeticion(carpeta: Path, r: dict) -> int:
    """Deja en la lista SOLO lo malo (y lo que falta del menú) para que «Continuar donde quedó» lo repita.
    Lo bueno no se toca. Devuelve cuántas quedaron en la lista."""
    idx = nucleo.Indice(Path(carpeta))
    n = 0
    try:
        for h in r["hallazgos"]:
            if not h["repetir"]:
                continue
            url = h["url"]
            base = url.split("#")[0]
            if "#menu=" in url:                    # una pantalla de menú mala: se borra y se repite su página
                idx.db.execute("DELETE FROM paginas WHERE url=?", (url,))
                idx.db.execute("DELETE FROM textos WHERE url=?", (url,))
                idx.db.execute("DELETE FROM campos WHERE url=?", (url,))
                url = base
            if idx.db.execute("SELECT 1 FROM paginas WHERE url=?", (url,)).fetchone() is None:
                idx.agregar(url, 1, "", h["titulo"])
            idx.db.execute("UPDATE paginas SET estado='pendiente', nota='Se repite tras la revisión' WHERE url=?",
                           (url,))
            n += 1
        for x in r["faltan_menu"]:
            if idx.agregar(x["url"], 1, "", x["texto"]):
                n += 1
        idx.confirmar()
    finally:
        idx.cerrar()
    return n
