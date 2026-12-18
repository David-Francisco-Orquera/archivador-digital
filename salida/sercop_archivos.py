"""PDF de los procesos del SERCOP para la carpeta del convenio (pedido de David 2026-12-18).

La ventana «Bajar PDF del proceso» (gui/sercop_archivos.py) abre el portal de compras públicas con un
navegador interno: pone el código del proceso en el buscador, David escribe el captcha si lo pide y, en
la página del proceso, el programa baja SOLO los PDF a <convenio>\\SERCOP_DESCARGAS\\<código>. Ahí
David los ve uno por uno:
  - «Sí me sirve»  -> el PDF se MUEVE a 01_HABILITANTES del convenio (SERCOP_<código>_<nombre>.pdf);
  - «No es»        -> el PDF se BORRA y no se vuelve a bajar.
Lo decidido queda en SERCOP_DESCARGAS\\decisiones.json. Aquí está todo lo que no necesita Qt.
"""
from __future__ import annotations

import json
import re
import shutil
import unicodedata
import urllib.parse
from pathlib import Path

from salida.carpeta_convenio import carpetaReal, esConvenio
from salida.pdf_capa_texto import sanearNombre

BUSCADOR = "https://www.compraspublicas.gob.ec/ProcesoContratacion/compras/PC/buscarProceso.cpe?sg=1"
DOMINIO = "compraspublicas.gob.ec"
DESCARGAS = "SERCOP_DESCARGAS"
_GENERICO = re.compile(r"^\s*(descargar|bajar|ver|abrir|archivo|documento|clic|click|aqu[ií]|pdf|link|enlace)"
                       r"[\w\s.:-]{0,15}$", re.I)
_ARCHIVO = re.compile(r"bajarArchivo|Archivo=|descarg|\.pdf(\?|#|$)", re.I)


def _norm(t: str) -> str:
    t = unicodedata.normalize("NFKD", str(t or ""))
    return "".join(c for c in t if not unicodedata.combining(c)).upper()


def carpetaConvenio(ruta: str | Path) -> Path:
    """La carpeta del convenio a partir del Excel o Word (…\\89-PSM-2022_LA_CAROLINA\\00_CONTROL\\x.xlsx)."""
    p = Path(ruta)
    for c in ([] if p.suffix else [p]) + list(p.parents)[:4]:
        if c.name and esConvenio(c.name):
            return c
    base = p.parent if p.suffix else p
    return base.parent if re.match(r"\d\d_", base.name) else base


def permitido(url: str, extra: tuple[str, ...] = ()) -> bool:
    """Solo se navega y se baja del portal de compras públicas."""
    u = urllib.parse.urlparse(url)
    if u.scheme in ("about", "data", "blob") or url.startswith("about:"):
        return True
    host = (u.hostname or "").lower()
    if u.scheme == "https" and (host == DOMINIO or host.endswith("." + DOMINIO)):
        return True
    return any(url.startswith(e) for e in extra)


def enlacesDeArchivos(enlaces: list[dict], ya_vistos: set[str], extra: tuple[str, ...] = ()) -> list[dict]:
    """De los enlaces de la página, los que bajan un archivo del portal (sin repetir ni los ya decididos)."""
    out, vistos = [], set(ya_vistos)
    for e in enlaces or []:
        url = str(e.get("url") or "").strip()
        if not url or url in vistos or not permitido(url, extra) or not _ARCHIVO.search(url):
            continue
        if re.search(r"\.(docx?|xlsx?|zip|rar|7z|jpe?g|png|dwg)(\?|#|$)", url, re.I):
            continue                                  # solo PDF
        vistos.add(url)
        texto = re.sub(r"\s+", " ", str(e.get("texto") or "")).strip()
        fila = re.sub(r"\s+", " ", str(e.get("fila") or "")).strip()
        if fila and (_GENERICO.match(texto) or len(re.sub(r"[^A-Za-z0-9]", "", texto)) < 4):
            sin = fila.replace(texto, " ").strip() if texto else fila
            texto = re.sub(r"\s+", " ", sin) or fila      # «Descargar» no dice qué es: se usa la fila de la tabla
        out.append({"url": url, "texto": texto[:120]})
    return out


def esPdf(ruta: str | Path) -> bool:
    try:
        with open(ruta, "rb") as f:
            return f.read(1024).lstrip().startswith(b"%PDF")
    except OSError:
        return False


def esActa(*textos: str) -> bool:
    t = _norm(" ".join(textos))
    return bool(re.search(r"\bACTA\b", t))


def nombrePdf(texto_enlace: str, nombre_servidor: str) -> str:
    """Nombre legible: el texto del enlace si dice algo, si no el que da el portal."""
    texto = re.sub(r"\.pdf$", "", texto_enlace or "", flags=re.I).strip()
    base = texto if len(re.sub(r"[^A-Za-z0-9]", "", texto)) >= 4 else Path(nombre_servidor or "documento").stem
    return sanearNombre(base, 90) + ".pdf"


def _libre(carpeta: Path, nombre: str) -> Path:
    destino = carpeta / nombre
    n = 2
    while destino.exists():
        destino = carpeta / f"{Path(nombre).stem} ({n}).pdf"
        n += 1
    return destino


class Descargas:
    """Lo bajado y lo decidido de cada proceso, en <convenio>\\SERCOP_DESCARGAS."""

    def __init__(self, convenio: str | Path):
        self.convenio = Path(convenio)
        self.carpeta = self.convenio / DESCARGAS
        self.ruta = self.carpeta / "decisiones.json"
        try:
            self.datos = json.loads(self.ruta.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.datos = {}

    # ---------------------------------------------------------------- lo guardado
    def _proc(self, codigo: str) -> dict:
        return self.datos.setdefault(codigo, {"archivos": [], "descartados": []})

    def guardar(self) -> None:
        self.carpeta.mkdir(parents=True, exist_ok=True)
        self.ruta.write_text(json.dumps(self.datos, ensure_ascii=False, indent=1), encoding="utf-8")

    def carpetaDe(self, codigo: str) -> Path:
        c = self.carpeta / sanearNombre(codigo, 60)
        c.mkdir(parents=True, exist_ok=True)
        return c

    def vistos(self, codigo: str) -> set[str]:
        p = self._proc(codigo)
        return set(p["descartados"]) | {a["url"] for a in p["archivos"] if a.get("url")}

    def archivos(self, codigo: str) -> list[dict]:
        """Los de ese proceso, quitando los que ya no existen (si los movió o borró a mano)."""
        p = self._proc(codigo)
        vivos = []
        for a in p["archivos"]:
            ruta = self.convenio / a["ruta"]
            if ruta.exists():
                vivos.append(a)
            elif a.get("estado") == "pendiente":
                p["descartados"].append(a.get("url", ""))
        p["archivos"] = vivos
        return vivos

    # ---------------------------------------------------------------- bajado
    def agregar(self, codigo: str, url: str, texto: str, ruta: Path) -> dict | None:
        """Un archivo recién bajado. Si no es PDF se borra y se devuelve None."""
        ruta = Path(ruta)
        p = self._proc(codigo)
        if not esPdf(ruta):
            ruta.unlink(missing_ok=True)
            p["descartados"].append(url)
            self.guardar()
            return None
        a = {"url": url, "texto": texto, "ruta": str(ruta.relative_to(self.convenio)).replace("\\", "/"),
             "nombre": ruta.name, "estado": "pendiente", "acta": esActa(texto, ruta.name)}
        p["archivos"].append(a)
        self.guardar()
        return a

    # ---------------------------------------------------------------- decidir
    def sirve(self, codigo: str, a: dict) -> Path:
        """Se mueve a 01_HABILITANTES con el código del proceso adelante."""
        hab = self.convenio / carpetaReal(self.convenio, "01")
        hab.mkdir(parents=True, exist_ok=True)
        origen = self.convenio / a["ruta"]
        nombre = a["nombre"]
        if not _norm(nombre).startswith("SERCOP"):
            nombre = sanearNombre(f"SERCOP_{codigo}_{Path(nombre).stem}", 110) + ".pdf"
        destino = _libre(hab, nombre)
        shutil.move(str(origen), str(destino))
        a.update(estado="sirve", ruta=str(destino.relative_to(self.convenio)).replace("\\", "/"), nombre=destino.name)
        self.guardar()
        return destino

    def noEs(self, codigo: str, a: dict) -> None:
        """Se borra y no se vuelve a bajar."""
        (self.convenio / a["ruta"]).unlink(missing_ok=True)
        p = self._proc(codigo)
        p["archivos"] = [x for x in p["archivos"] if x is not a and x.get("ruta") != a["ruta"]]
        if a.get("url"):
            p["descartados"].append(a["url"])
        self.guardar()

    # ---------------------------------------------------------------- para la lista y el Excel
    def resumen(self, codigo: str) -> dict:
        arch = self.archivos(codigo)
        sirven = [a for a in arch if a["estado"] == "sirve"]
        return {"bajados": len(arch), "pendientes": sum(1 for a in arch if a["estado"] == "pendiente"),
                "sirven": [a["nombre"] for a in sirven],
                "acta": next((a["nombre"] for a in sirven if a.get("acta")), "")}


# ---------------------------------------------------------------- JavaScript para la página
JS_PONER_CODIGO = r"""
(function(c){
 var ins=[].slice.call(document.querySelectorAll('input')).filter(function(i){
   var t=(i.type||'text').toLowerCase(); return t=='text'||t=='search'||t=='';});
 function txt(i){return (i.name||'')+' '+(i.id||'')+' '+(i.placeholder||'')+' '+(i.title||'');}
 var cap=ins.filter(function(i){return /captcha|imagen|verific|seguridad|image/i.test(txt(i));});
 var cod=ins.filter(function(i){return /c[oó]d/i.test(txt(i)) && cap.indexOf(i)<0;});
 if(cod.length){ cod[0].value=c; ['input','change','keyup'].forEach(function(e){
   cod[0].dispatchEvent(new Event(e,{bubbles:true}));}); }
 if(cap.length) cap[0].focus(); else if(cod.length) cod[0].focus();
 return cod.length ? 'ok' : 'no';
})(%CODIGO%)
"""

JS_PESTANA_ARCHIVOS = r"""
(function(){
 var el=[].slice.call(document.querySelectorAll('a,li,td,span,div,button')).filter(function(e){
   return /^\s*archivos\s*$/i.test(e.innerText||'') && e.offsetParent!==null;});
 if(el.length){ el[el.length-1].click(); return 'ok'; } return 'no';
})()
"""

JS_ENLACES = r"""
(function(){
 var out=[];
 function rec(doc){
  [].slice.call(doc.querySelectorAll('a,[onclick]')).forEach(function(a){
   var h=a.getAttribute('href')||'', oc=a.getAttribute('onclick')||'', u='';
   var t=(a.innerText||a.title||a.getAttribute('aria-label')||'').trim().slice(0,150);
   try{
    if(h && !/^\s*(javascript:|#)/i.test(h)) u=new URL(h, doc.baseURI).href;
    else { var m=(h+' '+oc).match(/['"]([^'"]*(bajarArchivo|\.pdf|Archivo=|descarg)[^'"]*)['"]/i);
           if(m) u=new URL(m[1], doc.baseURI).href; }
   }catch(e){}
   if(u){ var tr=a.closest ? a.closest('tr') : null;
          var fila=tr ? (tr.innerText||'').replace(/\s+/g,' ').trim().slice(0,150) : '';
          out.push({url:u, texto:t, fila:fila}); }
  });
  [].slice.call(doc.querySelectorAll('iframe,frame')).forEach(function(f){ try{ rec(f.contentDocument); }catch(e){} });
 }
 rec(document);
 return JSON.stringify(out);
})()
"""


def jsPonerCodigo(codigo: str) -> str:
    return JS_PONER_CODIGO.replace("%CODIGO%", json.dumps(codigo))


def esPaginaDeProceso(url: str) -> bool:
    return "informacionprocesocontratacion" in url.lower()
