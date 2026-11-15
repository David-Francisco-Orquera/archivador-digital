"""Inspector rapido de PDFs: cuantas paginas, si tienen texto digital o
son escaneos, y una muestra del texto de las primeras paginas.

Uso:
    python pruebas/inspeccionar_pdf.py <archivo.pdf> [archivo2.pdf ...]
"""
from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

import pymupdf as fitz


def inspeccionar(ruta: Path, paginas_muestra: int = 3) -> None:
    doc = fitz.open(str(ruta))
    print(f"\n=== {ruta.name} ===")
    print(f"paginas: {doc.page_count}   metadata: {doc.metadata.get('producer', '?')}")
    con_texto = 0
    for i, pagina in enumerate(doc):
        if i >= 60 and doc.page_count > 80:
            print(f"  ... ({doc.page_count - 60} paginas mas no inspeccionadas)")
            break
        texto = (pagina.get_text("text") or "").strip()
        if len(texto) >= 30:
            con_texto += 1
        if i < paginas_muestra:
            muestra = " | ".join(texto.splitlines()[:12])
            print(f"  pag {i + 1}: {len(texto):5d} caract digitales -> {muestra[:400]}")
    print(f"  paginas con texto digital (>=30 car.): {con_texto}/{doc.page_count}")
    doc.close()


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(__doc__)
        return 1
    for arg in argv[1:]:
        ruta = Path(arg)
        if ruta.exists():
            inspeccionar(ruta)
        else:
            print("No existe:", ruta)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
