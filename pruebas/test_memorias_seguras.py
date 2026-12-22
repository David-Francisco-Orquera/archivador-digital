"""Lo aprendido no se pierde si su archivo queda dañado (p. ej. USB sacada mientras guardaba)
(revisión 2026-12-22, error 9). Antes: el archivo ilegible se leía como vacío y al guardar se
pisaba sin copia."""
from __future__ import annotations

import json

from salida.memoria_entrega import MemoriaEntrega
from salida.orden_aprendido import Aprendido
from utilidades.json_seguro import leer, guardar


def test_archivo_danado_se_aparta_antes_de_guardar(tmp_path):
    ruta = tmp_path / "memoria_entrega.json"
    ruta.write_bytes(b'{"version": 1, "filas": {"89-PSM-2022": {"x": ')   # cortado a la mitad
    m = MemoriaEntrega(ruta)
    m.datos["filas"]["otro"] = {"y": 1}
    assert m.guardar()
    apartados = list(tmp_path.glob("memoria_entrega.dañado-*.json"))
    assert len(apartados) == 1 and apartados[0].read_bytes().startswith(b'{"version": 1, "filas"')


def test_se_recupera_del_respaldo(tmp_path):
    ruta = tmp_path / "orden_aprendido.json"
    a = Aprendido(ruta)
    a.datos["decisiones"]["k"] = "v1"
    a.guardar()
    a.datos["decisiones"]["k"] = "v2"
    a.guardar()                      # deja respaldo de la versión v1
    ruta.write_text("{ roto", encoding="utf-8")
    b = Aprendido(ruta)
    assert b.datos["decisiones"].get("k") == "v1"


def test_leer_y_guardar_normal(tmp_path):
    ruta = tmp_path / "x.json"
    assert leer(ruta) == {}
    guardar(ruta, {"a": 1})
    assert leer(ruta) == {"a": 1} and json.loads(ruta.read_text(encoding="utf-8")) == {"a": 1}
