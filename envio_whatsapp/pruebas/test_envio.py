"""Pruebas de Envio WhatsApp con datos FICTICIOS y sin internet. Correr: python -m pytest envio_whatsapp/pruebas -q"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402


@pytest.mark.parametrize("entrada,esperado", [
    ("0991234567", "593991234567"), ("991234567", "593991234567"), (991234567.0, "593991234567"),
    ("+593 99 123 4567", "593991234567"), ("593991234567", "593991234567"),
    ("062345678", None), ("099", None), (None, None), ("", None)])
def test_normalizar(entrada, esperado):
    from app import nucleo
    assert nucleo.normalizar_telefono(entrada) == esperado


def _excel(tmp_path, filas):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "contactos"
    ws.append(["Nombre", "Teléfono", "Consentimiento"])
    for f in filas:
        ws.append(f)
    ruta = tmp_path / "c.xlsx"
    wb.save(ruta)
    return ruta


def test_procesar_reglas(tmp_path):
    from app import nucleo
    ruta = _excel(tmp_path, [["Ana Prueba", "0991111111", "si"], ["Beto Prueba", "0992222222", "NO"],
                             ["Caro Prueba", "123", "SI"], ["Dani Prueba", "0991111111", "SI"],
                             ["Eva Prueba", "0993333333", "SI"], ["Fito Prueba", "0994444444", "SI"]])
    contactos = nucleo.leer_contactos(ruta)
    assert len(contactos) == 6
    llamados = []

    def falso(cfg, tel):
        llamados.append(tel)
        return {"estado": "ACEPTADO", "codigo_http": 200, "message_id": "wamid.X", "error": ""}

    cfg = nucleo.Config(token="t", phone_number_id="1", maximo=2, pausa=0)
    filas = nucleo.procesar(None, contactos, cfg, True, enviar=falso)
    assert [f["estado"] for f in filas] == ["ACEPTADO", "SIN_CONSENTIMIENTO", "NUMERO_INVALIDO", "REPETIDO",
                                             "ACEPTADO", "NO_ENVIADO"]
    assert llamados == ["593991111111", "593993333333"]
    simul = nucleo.procesar(None, contactos, cfg, False, enviar=falso)
    assert simul[0]["estado"] == "SIMULADO" and len(llamados) == 2   # simular no llama a la API
    assert nucleo.guardar_registro(filas, tmp_path / "r.xlsx").exists()


def test_excel_en_blanco_y_config(tmp_path):
    from app import nucleo
    ruta = nucleo.crear_excel_en_blanco(tmp_path / "b.xlsx")
    c = nucleo.leer_contactos(ruta)
    assert c[0]["telefono_original"] == "0991234567" and c[0]["consentimiento"] == "NO"
    cfg = nucleo.Config(token="abc", phone_number_id="123", maximo=7)
    nucleo.guardar_config(cfg, tmp_path)
    assert nucleo.cargar_config(tmp_path).maximo == 7
    assert nucleo.Config().falta() and not cfg.falta()


def test_error_de_meta(monkeypatch):
    """Simula la respuesta de error de Meta sin internet."""
    import io
    import json
    import urllib.error
    from app import nucleo

    def falla(*a, **k):
        cuerpo = json.dumps({"error": {"code": 190, "message": "expired"}}).encode()
        raise urllib.error.HTTPError("u", 401, "x", {}, io.BytesIO(cuerpo))
    monkeypatch.setattr(nucleo.urllib.request, "urlopen", falla)
    r = nucleo.enviar_plantilla(nucleo.Config(token="t", phone_number_id="1"), "593991234567")
    assert r["estado"] == "ERROR" and "Token vencido" in r["error"]


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("ENVIO_WHATSAPP_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0
