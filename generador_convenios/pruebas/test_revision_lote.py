"""Revisar en lote: DTC contra convenios Word ya hechos (datos ficticios)."""
from __future__ import annotations

import sys
from pathlib import Path

import docx

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))
sys.path.insert(0, str(AQUI))

from conv.configuracion import POR_DEFECTO  # noqa: E402
from conv.generador import generar  # noqa: E402
from conv.preparar import preparar, revisar_todo  # noqa: E402
from conv.revision_lote import clasificar, guardar_excel, revisar_carpeta  # noqa: E402
from test_generador import CED, crear_dtc  # noqa: E402


def _dtc(ruta: Path) -> Path:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    return crear_dtc(ruta)


def _convenio(dtc: Path, salida: Path, **cambios) -> Path:
    d = preparar(dtc)
    d.update(numero="099", anio="2026", fecha="2026-11-05", barrios="EL PRUEBA", memorando_viabilidad="IMI-PRUEBA-M")
    d["representante"].update(nombre="PERSONA FICTICIA", cedula=CED, telefono="0990000000", correo="a@b.c")
    d.update(cambios)
    salida.parent.mkdir(parents=True, exist_ok=True)
    return generar(d, dict(POR_DEFECTO), dtc, salida)


def _cambiar_celda(ruta: Path, viejo: str, nuevo: str) -> None:
    doc = docx.Document(str(ruta))
    for t in doc.tables:
        for fila in t.rows:
            for c in fila.cells:
                if c.text.strip() == viejo:
                    for p in c.paragraphs:
                        for r in p.runs:
                            r.text = r.text.replace(viejo, nuevo)
    doc.save(str(ruta))


def test_todo_cuadra_y_se_reconoce_sin_mirar_nombres(tmp_path):
    carpeta = tmp_path / "revision"
    dtc = _dtc(carpeta / "archivo 1.docx")
    _convenio(dtc, carpeta / "words" / "archivo 2.docx")
    (carpeta / "viejo.doc").write_bytes(b"x")
    _convenio(dtc, carpeta / "words" / "versiones anteriores" / "viejo.docx")
    c = clasificar(carpeta)
    assert [f.name for f in c["dtcs"]] == ["archivo 1.docx"]
    assert [f.name for f in c["convenios"]] == ["archivo 2.docx"]  # versiones anteriores no cuenta
    r = revisar_carpeta(carpeta)
    assert r["cuenta"]["verde"] == 1, r["filas"]
    assert r["filas"][0]["numero"] == "099-2026"
    assert any("guárdelo como .docx" in p["motivo"] for p in r["problemas"])


def test_marca_lo_que_no_cuadra(tmp_path):
    carpeta = tmp_path / "revision"
    dtc = _dtc(carpeta / "dtc.docx")
    w = _convenio(dtc, carpeta / "conv.docx")
    _cambiar_celda(w, "1.488,00", "1.400,00")  # cantidad de adoquines del presupuesto
    _cambiar_celda(w, "16", "15")              # total de bordillos
    r = revisar_carpeta(carpeta)
    f = r["filas"][0]
    assert f["estado"] == "rojo"
    ques = " | ".join(x["que"] for x in f["diferencias"])
    assert "rubro 1,3" in ques and "cantidad" in ques
    assert "Total de bordillos" in ques
    excel = guardar_excel(r, tmp_path / "res.xlsx")
    from openpyxl import load_workbook
    wb = load_workbook(str(excel))
    assert wb.sheetnames[:2] == ["RESUMEN", "DIFERENCIAS"]
    assert wb["RESUMEN"]["A2"].value == "No cuadra"


def test_sin_word_y_word_sin_dtc(tmp_path):
    carpeta = tmp_path / "revision"
    _dtc(carpeta / "dtc.docx")
    otro = crear_dtc(tmp_path / "otro_dtc.docx")
    doc = docx.Document(str(otro))
    for p in doc.paragraphs:
        if p.text.startswith("PROYECTO:"):
            p.runs[0].text = "PROYECTO: ADOQUINADO DE LA CALLE OTRA COSA DESDE LA CALLE TRES, PARROQUIA ALPACHACA."
            for r in p.runs[1:]:
                r.text = ""
    doc.save(str(otro))
    _convenio(otro, carpeta / "conv otro.docx")
    r = revisar_carpeta(carpeta)
    assert r["cuenta"]["sin_word"] == 1
    assert [Path(g["word"]).name for g in r["words_sin_dtc"]] == ["conv otro.docx"]


def test_diferencias_pasan_a_la_revision_en_amarillo(tmp_path):
    d = preparar(crear_dtc(tmp_path / "dtc.docx"))
    d["_diferencias_word"] = {"word": "conv.docx", "lista": [
        {"nivel": "rojo", "que": "Total de bordillos", "dtc": "16", "word": "15"}]}
    obs = [o for o in revisar_todo(d) if o["campo"] == "word"]
    assert obs and obs[0]["nivel"] == "amarillo" and "Total de bordillos" in obs[0]["mensaje"]


def test_servidor_revisa_y_abre_lado_a_lado(tmp_path, monkeypatch):
    import conv.rutas
    from conv import servidor
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("GENERADOR_CONVENIOS_DATOS", str(tmp_path / "Doc"))
    monkeypatch.setattr(servidor, "carpeta_datos", conv.rutas.carpeta_datos)
    monkeypatch.setattr(servidor, "carpeta_salida", conv.rutas.carpeta_salida)
    carpeta = tmp_path / "revision"
    dtc = _dtc(carpeta / "dtc.docx")
    w = _convenio(dtc, carpeta / "conv.docx")
    _cambiar_celda(w, "16", "15")
    srv = servidor.iniciar()
    srv.server_close()
    r = servidor.revisar_en_lote(str(carpeta))
    assert Path(r["excel"]).exists()
    assert servidor.ultima_revision_lote()["carpeta"] == str(carpeta)
    a = servidor.abrir_de_lote(str(dtc))
    datos = a["datos"]
    assert datos["numero"] == "099" and datos["_importado_de"] == "conv.docx"
    assert any(o["campo"] == "word" and "bordillos" in o["mensaje"] for o in datos["observaciones"])
    assert servidor._permitido_abrir(w, {}) and not servidor._permitido_abrir(tmp_path / "otra.docx", {})
