"""Capa de texto invisible en las COPIAS de la carpeta de entrega, con el OCR ya hecho.

Pedido de David (2026-12-04): que los PDF que salen del programa queden con el OCR
para no tener que volver a pasarlo. El texto de cada hoja escaneada ya está guardado en
datos/cache_ocr_paquete.json (lo leyó la entrega o el índice desde el informe); aquí se
escribe en la copia como texto invisible, así se puede buscar (Ctrl+F) y copiar.

- No se vuelve a pasar OCR: solo se usa lo guardado (o lo leído en esta misma corrida).
- Los originales no se tocan: solo la copia de la entrega.
- Hojas que ya tienen texto: se dejan como están.
- El texto va renglón por renglón de arriba abajo, a lo ancho de la hoja: Ctrl+F lleva a la
  hoja correcta, pero el resaltado puede no caer justo encima de la palabra.
"""
from __future__ import annotations

from pathlib import Path

MIN_TEXTO = 30   # igual que en salida/escaneado.py: menos que esto es "hoja sin texto"


def _escribir(pagina, texto: str) -> bool:
    import pymupdf as fitz
    lineas = [" ".join(x.split()) for x in (texto or "").splitlines()]
    lineas = [x for x in lineas if x]
    if not lineas:
        return False
    r = pagina.rect
    margen = 24
    alto = max(4.0, min(14.0, (r.height - 2 * margen) / len(lineas)))
    ancho_util = r.width - 2 * margen
    y = r.y0 + margen + alto
    for linea in lineas:
        tam = min(alto * 0.9, 11.0)
        largo = fitz.get_text_length(linea, fontname="helv", fontsize=tam)
        if largo > ancho_util:
            tam = max(1.0, tam * ancho_util / largo)
        # el texto se escribe en coordenadas sin girar: compensar la rotacion de la hoja
        punto = fitz.Point(r.x0 + margen, y) * pagina.derotation_matrix
        pagina.insert_text(punto, linea, fontsize=tam, fontname="helv", render_mode=3,
                           rotate=pagina.rotation)
        y += alto
    return True


def agregarCapa(copia: Path, origen: Path, paginas_origen: list[int] | None, cache,
                leidas: list[tuple[str, float]] | None = None) -> int:
    """Escribe el OCR guardado en las hojas sin texto de `copia`. `paginas_origen[j]` es la
    hoja del PDF original que corresponde a la hoja j de la copia (None = las mismas).
    Devuelve cuántas hojas quedaron con texto nuevo. Nunca falla la entrega: ante cualquier
    problema deja la copia como estaba."""
    import pymupdf as fitz
    from salida.escaneado import huellaPagina
    if copia.suffix.lower() != ".pdf" or origen.suffix.lower() != ".pdf":
        return 0
    hechas = 0
    tmp = copia.with_name(copia.stem + ".~capa.pdf")
    try:
        with fitz.open(str(origen)) as src, fitz.open(str(copia)) as doc:
            for j, pag in enumerate(doc):
                if len((pag.get_text("text") or "").strip()) >= MIN_TEXTO:
                    continue
                i = paginas_origen[j] if paginas_origen is not None and j < len(paginas_origen) else j
                if i >= src.page_count:
                    continue
                texto = ""
                if leidas is not None and i < len(leidas):
                    texto = leidas[i][0] or ""
                if not texto.strip() and cache is not None:
                    g = cache.get(huellaPagina(src, i)) or cache.get(huellaPagina(doc, j))
                    texto = (g or {}).get("t", "") if isinstance(g, dict) else ""
                if len(texto.strip()) >= 3 and _escribir(pag, texto):
                    hechas += 1
            if hechas:
                doc.save(str(tmp), garbage=3, deflate=True)
        if hechas:
            tmp.replace(copia)
    except Exception:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        return 0
    return hechas
