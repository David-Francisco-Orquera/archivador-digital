"""Demo de la Fase 2: toma la capa de texto del PDF que genero la Fase 1 y
extrae tipo/numero/fecha con niveles de confianza y nombre de archivo propuesto.

Uso:
    python pruebas/demo_fase2.py [ruta_pdf_con_texto]

Si no se pasa ruta, usa el PDF OCR de la Fase 1.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))  # permitir ejecucion directa: python pruebas\demo_fase2.py

import pymupdf as fitz

from extraccion.metadatos import construirNombreArchivo, extraerMetadatos


def display(dato: dict) -> str:
    if dato.get("valor"):
        return f"{dato['valor']} [{dato['confianza']}]"
    return "None [baja]"


def obtenerTexto(ruta_pdf: Path) -> str:
    """Toma el texto OCR de la Fase 1 (JSON) o, en su defecto, la capa del PDF."""
    json_res = ruta_pdf.with_name(ruta_pdf.stem.replace("_ocr", "") + "_ocr_resultados.json")
    if json_res.exists():
        with open(json_res, encoding="utf-8") as fh:
            datos = json.load(fh)
        return "\n".join(p.get("texto", "") for p in datos.get("paginas", []))
    doc = fitz.open(str(ruta_pdf))
    return "\n".join(pagina.get_text("text") for pagina in doc)


def main(argv: list[str]) -> int:
    ruta = Path(argv[1]) if len(argv) > 1 else (
        RAIZ / "salida" / "fase1" / "oficio_ejemplo_escaneado_ocr.pdf")
    if not ruta.exists():
        print("No existe el PDF:", ruta)
        return 1
    texto = obtenerTexto(ruta)
    metadatos = extraerMetadatos(texto)
    print("\n=== EXTRACTION DE METADATOS (Fase 2) ===")
    print("Archivo   :", ruta.name)
    print("Tipo      :", display(metadatos["tipo"]), "inferido:", metadatos["tipo"].get("inferido"))
    print("Numero    :", display(metadatos["numero"]), "formato:", metadatos["numero"].get("formato"))
    print("Fecha     :", display(metadatos["fecha"]), "con_lugar:", metadatos["fecha"]["con_lugar"])
    print("Coherencia:", metadatos["validacion"]["coherente"], "-", metadatos["validacion"]["nota"])
    print("Revision  :", metadatos["requiere_revision"])
    print("Foto fragmentos:")
    for clave in ("tipo", "numero", "fecha"):
        frag = metadatos[clave]["fragmento"]
        if frag:
            print(f"  {clave}: {frag!r}")
    print("Nombre propuesto:", construirNombreArchivo(metadatos))
    print()
    with open(RAIZ / "salida" / "fase1" / "metadatos_demo.json", "w", encoding="utf-8") as fh:
        json.dump(metadatos, fh, ensure_ascii=False, indent=2)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
