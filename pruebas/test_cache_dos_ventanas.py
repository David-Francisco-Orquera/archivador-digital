"""Error 10 (revisión 2026-12-22): con dos ventanas del Archivador abiertas (o la lectura de fondo y
una pantalla a la vez), la que guardaba al último borraba lo que la otra había leído."""
import json
import threading

from salida.escaneado import CacheOcr


def test_dos_ventanas_no_se_pisan(tmp_path):
    ruta = tmp_path / "cache_ocr.json"
    a, b = CacheOcr(ruta), CacheOcr(ruta)     # las dos abren el archivo vacío
    a.put("pdf1|p1", ["texto de la ventana A", 90])
    b.put("pdf2|p1", ["texto de la ventana B", 88])
    a.guardar()
    b.guardar()                                # antes: esto borraba lo de A
    c = CacheOcr(ruta)
    assert c.get("pdf1|p1") == ["texto de la ventana A", 90]
    assert c.get("pdf2|p1") == ["texto de la ventana B", 88]


def test_lo_nuevo_gana_y_no_queda_candado(tmp_path):
    ruta = tmp_path / "cache_ocr.json"
    ruta.write_text(json.dumps({"x": ["viejo", 50]}), encoding="utf-8")
    a = CacheOcr(ruta)
    a.put("x", ["leído de nuevo", 95])
    a.guardar()
    assert CacheOcr(ruta).get("x") == ["leído de nuevo", 95]
    assert not list(tmp_path.glob("*.lock")) and not list(tmp_path.glob("*.tmp"))


def test_muchos_a_la_vez(tmp_path):
    ruta = tmp_path / "cache_ocr.json"
    cajas = [CacheOcr(ruta) for _ in range(6)]
    for i, c in enumerate(cajas):
        c.put(f"k{i}", [f"t{i}", 80])
    hilos = [threading.Thread(target=c.guardar) for c in cajas]
    for h in hilos:
        h.start()
    for h in hilos:
        h.join()
    final = CacheOcr(ruta)
    assert all(final.get(f"k{i}") == [f"t{i}", 80] for i in range(6))
