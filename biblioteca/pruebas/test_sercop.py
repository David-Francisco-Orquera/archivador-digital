"""Pieza sercop.py con un portal inventado (no se consulta internet)."""
import io
import json
import urllib.parse

from piezas import sercop


class _R(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def test_buscar_paginas_y_guardado(tmp_path):
    pedidos = []

    def abrir(req, timeout=20):
        q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(req.full_url).query))
        pedidos.append(q)
        pag = int(q["page"])
        datos = [{"ocid": f"ocds-{pag}", "title": f"MCO-GADAMB-2021-00{pag}", "amount": "100.5",
                  "buyerName": "GAD PARROQUIAL RURAL DE AMBUQUI"}] if pag <= 2 else []
        return _R(json.dumps({"data": datos, "pages": 2}).encode())

    sercop.ESPERA = 0
    cli = sercop.Cliente(tmp_path, abrir)
    r = sercop.buscar(cli, 2021, "ADOQUINADO", "AMBUQUI")
    assert [p["codigo"] for p in r] == ["MCO-GADAMB-2021-001", "MCO-GADAMB-2021-002"]
    assert r[0]["monto"] == 100.5 and pedidos[0]["buyer"] == "AMBUQUI"
    assert len(pedidos) == 2
    sercop.buscar(cli, 2021, "ADOQUINADO", "AMBUQUI")       # ya guardado: no vuelve a pedir
    assert len(pedidos) == 2


def test_codigos():
    assert sercop.codigos_en("proceso MCO - GADAMB-2021-004 y CDC-GADAMB-001-2020") == [
        "MCO-GADAMB-2021-004", "CDC-GADAMB-001-2020"]
    assert sercop.mismo_codigo("MCO-GADAMB-2021-0004", "mco-gadamb-2021-004")


def test_detener_sin_red(tmp_path):
    def abrir(req, timeout=20):
        raise OSError("sin red")
    sercop.ESPERA = 0
    cli = sercop.Cliente(tmp_path, abrir)
    assert cli.pedir({"year": 2021, "search": "X"}, detener=lambda: True) == {"_error": "detenido"}
