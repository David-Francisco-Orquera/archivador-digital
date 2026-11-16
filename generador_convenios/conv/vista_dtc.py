"""Convierte el DTC en HTML sencillo para mostrarlo al lado del convenio (panel izquierdo)."""
from __future__ import annotations

import base64
import html
import io

import docx
from docx.oxml.ns import qn

from .lector_dtc import recorrer

W_B = qn("w:b")


def _png(img: dict) -> tuple[str, str] | None:
    """(mime, base64) listo para <img>. EMF/WMF se convierten a PNG (Windows sí puede)."""
    tipo = img["tipo"]
    if tipo in ("image/png", "image/jpeg", "image/gif", "image/bmp"):
        return tipo, base64.b64encode(img["datos"]).decode()
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(img["datos"]))
        if hasattr(im, "load") and "wmf" in (im.format or "").lower():
            im.load(dpi=150)
        salida = io.BytesIO()
        im.convert("RGB").save(salida, "PNG")
        return "image/png", base64.b64encode(salida.getvalue()).decode()
    except Exception:  # noqa: BLE001 - en Linux no se puede dibujar EMF
        return None


def _negrita(el) -> bool:
    runs = [r for r in el.iter(qn("w:r")) if (r.findtext(qn("w:t")) or "").strip()]
    if not runs:
        return False
    return all((rpr := r.find(qn("w:rPr"))) is not None and rpr.find(W_B) is not None
               and rpr.find(W_B).get(qn("w:val")) not in ("0", "false") for r in runs)


def dtc_a_html(ruta) -> str:
    documento = docx.Document(str(ruta))
    partes = []
    for i, b in enumerate(recorrer(documento)):
        if b["tipo"] == "p":
            for img in b["imagenes"]:
                conv = _png(img)
                if conv:
                    partes.append(f'<figure class="dtc-img" data-bloque="{i}"><img src="data:{conv[0]};base64,'
                                  f'{conv[1]}" alt="imagen del DTC"></figure>')
                else:
                    partes.append(f'<div class="dtc-img sin-vista" data-bloque="{i}">Imagen {html.escape(img["nombre"])}'
                                  f' (tabla de Excel pegada). Sus datos se leyeron exactos y están en la tabla de '
                                  f'frentistas del convenio.</div>')
            if b["texto"]:
                clase = "dtc-p" + (" dtc-tit" if _negrita(b["el"]) else "") + (" dtc-li" if b["lista"] else "")
                partes.append(f'<p class="{clase}" data-bloque="{i}">{html.escape(b["texto"])}</p>')
        else:
            filas = "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in f) + "</tr>" for f in b["filas"])
            partes.append(f'<table class="dtc-tabla" data-bloque="{i}" data-tabla="{b["n_tabla"]}">{filas}</table>')
            for img in b["imagenes"]:
                conv = _png(img)
                if conv:
                    partes.append(f'<figure class="dtc-img" data-bloque="{i}"><img src="data:{conv[0]};base64,'
                                  f'{conv[1]}" alt="imagen del DTC"></figure>')
    return "\n".join(partes)
