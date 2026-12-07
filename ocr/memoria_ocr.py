"""OCR una sola vez (pedido de David, 2026-12-07).

Dos cosas:
1. MEMORIA ÚNICA: todo lo leído con OCR se guarda en datos\\cache_ocr.json, por la huella del
   contenido de cada hoja (no por nombre ni carpeta): aunque el archivo se mueva o se renombre,
   no se vuelve a leer. Las memorias viejas (cache_ocr_paquete.json, cache_ocr_escaneado.json)
   se juntan aquí la primera vez y se borran.
2. TEXTO DENTRO DEL PDF ORIGINAL: las hojas escaneadas que se leyeron quedan con su texto
   invisible dentro del propio archivo (Ctrl+F funciona en cualquier lado y ningún programa
   vuelve a pasar OCR). David pidió NO guardar copia del original sin OCR.
   Seguridad: se escribe en un archivo temporal al lado, se revisa (mismas hojas, el texto se
   lee) y solo entonces reemplaza al original, con su misma fecha de modificación. Si algo
   falla (archivo abierto, sin permiso, PDF firmado electrónicamente, con clave) el original
   queda tal cual y el texto queda igual en la memoria.
"""
from __future__ import annotations

import json
import os
from pathlib import Path

MIN_TEXTO = 30            # menos que esto es "hoja sin texto" (igual que en el resto)
MARCA = "ArchivadorOCR"   # clave en el catálogo del PDF: el texto invisible es nuestro
NOMBRE_CACHE = "cache_ocr.json"
CACHES_VIEJOS = ("cache_ocr_paquete.json", "cache_ocr_escaneado.json")


def carpetaDatos() -> Path:
    from utilidades.comunes import carpeta_base
    c = Path(carpeta_base()) / "datos"
    c.mkdir(parents=True, exist_ok=True)
    return c


def rutaCache(carpeta: Path | None = None) -> Path:
    """Ruta de la memoria única. La primera vez junta las memorias viejas de cada pantalla."""
    carpeta = Path(carpeta) if carpeta else carpetaDatos()
    nueva = carpeta / NOMBRE_CACHE
    viejos = [carpeta / n for n in CACHES_VIEJOS if (carpeta / n).exists()]
    if viejos:
        datos: dict = {}
        if nueva.exists():
            try:
                datos = json.loads(nueva.read_text(encoding="utf-8"))
            except Exception:
                datos = {}
        for v in viejos:
            try:
                for k, val in json.loads(v.read_text(encoding="utf-8")).items():
                    datos.setdefault(k, val)
            except Exception:
                continue
        try:
            tmp = nueva.with_suffix(".tmp")
            tmp.write_text(json.dumps(datos, ensure_ascii=False), encoding="utf-8")
            tmp.replace(nueva)
            for v in viejos:
                v.unlink(missing_ok=True)
        except OSError:
            pass
    return nueva


def activo(config: dict | None) -> bool:
    if os.environ.get("ARCHIVADOR_PRUEBAS_SIN_OCR_EN_ORIGINAL") == "1":
        return False   # en las pruebas no se tocan los PDF de ejemplo del repositorio
    return bool((config or {}).get("ocr_dentro_del_pdf", True))


def tieneMarca(doc) -> bool:
    """True si el texto invisible del PDF lo escribió este programa (no hay que rehacerlo)."""
    try:
        tipo, valor = doc.xref_get_key(doc.pdf_catalog(), MARCA)
        return tipo != "null" and valor not in ("", "null")
    except Exception:
        return False


def _firmado(doc) -> bool:
    try:
        if doc.get_sigflags() > 0:
            return True
    except Exception:
        pass
    try:
        for pag in doc:
            for w in pag.widgets() or []:
                if w.field_type == 6:   # PDF_WIDGET_TYPE_SIGNATURE
                    return True
    except Exception:
        pass
    return False


def guardarEnOriginal(ruta: str | Path, textos: dict[int, tuple[str, float]],
                      cache=None, config: dict | None = None) -> int:
    """Escribe como texto invisible, DENTRO del PDF original, el OCR de las hojas `textos`
    ({hoja: (texto, confianza)}) que aún no tienen texto. Devuelve cuántas hojas quedaron
    con texto. Nunca lanza error: ante cualquier problema el original queda como estaba."""
    ruta = Path(ruta)
    if not activo(config) or ruta.suffix.lower() != ".pdf" or not textos:
        return 0
    if ruta.name.endswith(".tmp_revision.pdf"):
        return 0
    import pymupdf as fitz
    from salida.capa_texto_cache import _escribir
    from salida.escaneado import huellaPagina

    tmp = ruta.with_name(ruta.stem + ".~ocr.pdf")
    escritas: list[int] = []
    try:
        st = ruta.stat()
        if not os.access(ruta, os.W_OK):
            return 0
        with fitz.open(str(ruta)) as doc:
            if doc.needs_pass or doc.is_encrypted or _firmado(doc):
                return 0
            total = doc.page_count
            for i, (texto, _conf) in sorted(textos.items()):
                if not (0 <= i < total) or len((texto or "").strip()) < MIN_TEXTO:
                    continue
                pag = doc[i]
                if len((pag.get_text("text") or "").strip()) >= MIN_TEXTO:
                    continue
                if _escribir(pag, texto):
                    escritas.append(i)
            if not escritas:
                return 0
            doc.xref_set_key(doc.pdf_catalog(), MARCA, "true")
            doc.save(str(tmp), garbage=1, deflate=True)
        # revisar la copia antes de reemplazar
        with fitz.open(str(tmp)) as nuevo:
            if nuevo.page_count != total:
                raise ValueError("cambió el número de hojas")
            for i in escritas:
                if len((nuevo[i].get_text("text") or "").strip()) < MIN_TEXTO:
                    raise ValueError(f"la hoja {i + 1} no quedó con texto")
            if cache is not None:   # la hoja cambió de huella: la memoria la reconoce igual
                for i in escritas:
                    cache.put(huellaPagina(nuevo, i), {"t": textos[i][0], "c": textos[i][1]})
        os.replace(tmp, ruta)
        try:
            os.utime(ruta, (st.st_atime, st.st_mtime))
        except OSError:
            pass
        if cache is not None:
            cache.guardar()
        return len(escritas)
    except Exception:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        return 0
