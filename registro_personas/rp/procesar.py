"""Procesar PDFs: cada página -> hoja con sus filas recortadas, guardadas en la base."""
from __future__ import annotations

from pathlib import Path
from typing import Callable

from . import digitos, hojas
from .base import Base
from .rutas import localizar_tesseract


EXTENSIONES = {".pdf", ".xlsx", ".xlsm", ".xls", ".csv"}


def listar_pdfs(rutas: list[Path]) -> list[Path]:
    """PDF escaneados y también Excel/CSV con datos ya digitados."""
    salida = []
    for r in rutas:
        r = Path(r)
        if r.is_dir():
            salida += sorted(p for p in r.rglob("*") if p.suffix.lower() in EXTENSIONES and not p.name.startswith("~$"))
        elif r.suffix.lower() in EXTENSIONES:
            salida.append(r)
    return salida


def procesar_archivo(base: Base, ruta: Path, aviso=None, cancelar=None, red=None, tesseract=None) -> dict:
    if Path(ruta).suffix.lower() != ".pdf":
        from .importar_excel import importar_excel
        try:
            return importar_excel(base, Path(ruta))
        except Exception as e:  # noqa: BLE001
            return {"estado": "error", "archivo": Path(ruta).name, "error": str(e)}
    return procesar_pdf(base, ruta, aviso, cancelar, red, tesseract)


def procesar_pdf(base: Base, ruta: Path, aviso: Callable[[str, int, int], None] | None = None,
                 cancelar: Callable[[], bool] | None = None, red=None, tesseract=None) -> dict:
    """Devuelve {'estado': 'nuevo'|'repetido'|'error', ...}."""
    ruta = Path(ruta)
    h = hojas.hash_archivo(ruta)
    previo = base.documento(h)
    if previo:
        return {"estado": "repetido", "archivo": ruta.name, "antes": previo["nombre"],
                "por": previo["cargado_por"], "en": (previo["cargado_en"] or "")[:16].replace("T", " ")}
    red = red if red is not None else digitos.cargar_red()
    tesseract = tesseract if tesseract is not None else localizar_tesseract()
    barrios = base.nombres_barrios()
    resultado = {"estado": "nuevo", "archivo": ruta.name, "hojas": 0, "filas": 0, "sin_tabla": 0}
    analizadas = []
    try:
        for n, img, total in hojas.paginas_pdf(ruta):
            if cancelar and cancelar():
                return {"estado": "cancelado", "archivo": ruta.name}
            if aviso:
                aviso(ruta.name, n, total)
            analizadas.append(hojas.analizar_pagina(img, n, red, tesseract))
            resultado["total_paginas"] = total
    except Exception as e:  # noqa: BLE001
        return {"estado": "error", "archivo": ruta.name, "error": str(e)}
    # lo que se lee en una página sirve para las demás del mismo documento (mismo evento)
    comun = {}
    for campo in ("parroquia", "fecha", "tema", "lugar"):
        valores = [getattr(x, campo) for x in analizadas if getattr(x, campo)]
        comun[campo] = max(set(valores), key=valores.count) if valores else ""
    base.guardar_documento(h, ruta.name, len(analizadas))
    for hoja in analizadas:
        for campo, v in comun.items():
            if not getattr(hoja, campo):
                setattr(hoja, campo, v)
        barrio = hojas.barrio_en_texto(f"{hoja.tema} {hoja.lugar} {hoja.encabezado_texto}", barrios)
        if barrio and hoja.parroquia:
            base.fijar_barrio(barrio, hoja.parroquia, "aprendido")
        enc = hojas.jpg(hoja.encabezado_img, 1500, 60) if hoja.encabezado_img is not None else b""
        pag = hojas.jpg(hoja.imagen_pagina, 1600, 60) if hoja.imagen_pagina is not None else b""
        filas = [hojas.jpg(f.recorte, 1500, 70) for f in hoja.filas]
        base.guardar_hoja(h, hoja, barrio, enc, filas, pag)
        resultado["hojas"] += 1
        resultado["filas"] += sum(1 for f in hoja.filas if not f.vacia)
        resultado["sin_tabla"] += 0 if hoja.reconocida else 1
    return resultado


def agregar_filas_a_hoja(base: Base, hid: str, cantidad: int) -> None:
    """Para hojas sin tabla reconocida: crea filas vacías que se llenan mirando la página."""
    h = base.hoja(hid)
    ya = base.con.execute("SELECT COUNT(*) FROM filas WHERE hoja=?", (hid,)).fetchone()[0]
    for i in range(ya + 1, ya + 1 + cantidad):
        base.con.execute("INSERT OR IGNORE INTO filas(id,hoja,numero,vacia_auto,estado) VALUES(?,?,?,?,?)",
                         (f"{hid}-{i:02d}", hid, i, 0, "pendiente"))
    base.anotar("hoja", hid, "agregó filas a mano", {"cantidad": cantidad, "documento": h["documento"][:16]})
    base.con.commit()

