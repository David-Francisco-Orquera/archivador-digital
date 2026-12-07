"""Pruebas del convenio "en curso" por expedientes (salida/seguimiento_cierre.py): el expediente
llega por partes y el programa recuerda donde se quedo."""
from __future__ import annotations

import datetime as dt
import shutil

import pytest

from pruebas.test_paquete_cierre import CERTIFICACION, CONVENIO, OFICIO, PLANILLA, _pdf
from salida.seguimiento_cierre import ARCHIVO, LECTURAS, agregarExpediente, cargar, resumen

COMPROBANTE = ("COMPROBANTE DE EGRESO Nro. CE-2020-1401\nIbarra, 11 de septiembre de 2020\n"
               "Transferencia SPI al GAD Parroquial Rural de Ambuquí por USD 69.300,00 primer desembolso")


def test_expedientes_por_partes(tmp_path):
    fin = tmp_path / "financiero"
    _pdf(fin / "exp financiero.pdf", [CERTIFICACION, COMPROBANTE])
    trabajo = tmp_path / "33-PSM-2020_PAQUETE_CIERRE"

    r1 = agregarExpediente([fin], "Dirección Financiera", {}, convenio="33-PSM-2020", carpeta=trabajo,
                           hoy=dt.datetime(2026, 11, 30, 9))
    assert r1["expediente"] == 1 and r1["novedades"] is None      # el primero va en el paquete normal
    est = cargar(trabajo)
    assert est["convenio"] == "33-PSM-2020" and len(est["expedientes"]) == 1
    assert est["checklist"]["A04"] == "Está" and est["checklist"]["A06"] == "No hallado"
    assert len(list((trabajo / LECTURAS).glob("*.json"))) == 1
    docs1 = [(d.id, d.tipo) for d in r1["docs"]]

    # el PDF de Financiero se devolvio: lo leido queda guardado en la carpeta del convenio
    shutil.rmtree(fin)
    par = tmp_path / "participacion"
    _pdf(par / "exp participacion.pdf", CONVENIO + [OFICIO] + [CERTIFICACION] + PLANILLA[:1])
    r2 = agregarExpediente([par], "Participación Ciudadana", {}, carpeta=trabajo,
                           hoy=dt.datetime(2026, 12, 2, 10))
    assert r2["expediente"] == 2
    assert [(d.id, d.tipo) for d in r2["docs"]][:len(docs1)] == docs1    # los D01... no cambian
    assert ("A06", "Convenio", "No hallado", "Está") in [(a, "Convenio", b, c) for a, _, b, c in r2["cambios"]
                                                         if a == "A06"]
    nov = r2["novedades"]
    assert nov.name == "NOVEDADES_02_Participación_Ciudadana.md"
    t = nov.read_text(encoding="utf-8")
    assert "esto trae SOLO lo nuevo" in t and "A06" in t and "→ Está" in t
    assert "CLÁUSULA OCTAVA" in t                                       # texto del convenio nuevo
    assert "Partida 00.00.F211.312.7306" not in t                      # la certificacion ya la teniamos
    assert "Ya los teníamos" in t
    assert "## Datos nuevos para el Excel maestro" in t and "Beneficiario" in t
    assert len(t) < len(r2["partes"][0].read_text(encoding="utf-8"))   # mucho menos que el paquete entero
    # el paquete completo sigue teniendo todo
    completo = r2["partes"][0].read_text(encoding="utf-8")
    assert "exp financiero.pdf" in completo and "exp participacion.pdf" in completo
    assert "Dirección Financiera" in resumen(cargar(trabajo)) and "2 expediente" in resumen(cargar(trabajo))

    # volver a agregar el mismo PDF no duplica nada
    r3 = agregarExpediente([par], "Otro", {}, carpeta=trabajo)
    assert r3["novedades"] is None and r3["ya_estaban"] and len(cargar(trabajo)["expedientes"]) == 2


def test_falta_la_memoria(tmp_path):
    _pdf(tmp_path / "a" / "x.pdf", [CERTIFICACION])
    trabajo = tmp_path / "t"
    agregarExpediente([tmp_path / "a"], "Otro", {}, carpeta=trabajo)
    shutil.rmtree(trabajo / LECTURAS)
    assert (trabajo / ARCHIVO).is_file()
    with pytest.raises(ValueError, match="memoria del convenio"):
        agregarExpediente([tmp_path / "a"], "Otro", {}, carpeta=trabajo)


def test_mismo_nombre_en_dos_expedientes(tmp_path):
    _pdf(tmp_path / "a" / "escaneo.pdf", [CERTIFICACION])
    _pdf(tmp_path / "b" / "escaneo.pdf", [OFICIO])
    trabajo = tmp_path / "t"
    agregarExpediente([tmp_path / "a"], "Dirección Financiera", {}, carpeta=trabajo)
    r = agregarExpediente([tmp_path / "b"], "Secretaría General", {}, carpeta=trabajo)
    assert r["pdfs"] == ["escaneo.pdf", "escaneo (2).pdf"]
    assert "escaneo (2).pdf" in r["novedades"].read_text(encoding="utf-8")


def test_pantalla_convenio_en_curso(tmp_path, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import gui.paquete as gp
    prefs: dict = {}
    monkeypatch.setattr(gp, "leer_json", lambda nombre: dict(prefs))
    monkeypatch.setattr(gp, "guardar_json", lambda nombre, datos: prefs.update(datos))

    _pdf(tmp_path / "fin" / "f.pdf", [CERTIFICACION, COMPROBANTE])
    _pdf(tmp_path / "par" / "p.pdf", CONVENIO + [OFICIO])
    p = gp.PantallaPaquete()
    assert p.b_armar.text() == "Armar paquete"

    def correr(carpeta_pdf, origen):
        p._agregar([str(carpeta_pdf)])
        p.c_origen.setCurrentText(origen)
        t = gp._Trabajo([p.lista.item(i).text() for i in range(p.lista.count())], p.e_convenio.text(), True,
                        None, p.c_origen.currentText(), p.c_curso.currentData())
        res = []
        t.terminado.connect(res.append)
        t.fallo.connect(lambda m: res.append(m))
        t.ejecutar()
        assert isinstance(res[0], dict), res
        p._alTerminar(res[0])
        return res[0]

    r1 = correr(tmp_path / "fin", "Dirección Financiera")
    assert p.c_curso.currentData() == str(r1["carpeta"]) and p.b_armar.text() == "Agregar al convenio"
    assert "Dirección Financiera" in p.lbl_seg.text() and p.lista.count() == 0
    assert r1["maestro"] is not None
    r2 = correr(tmp_path / "par", "Participación Ciudadana")
    assert r2["carpeta"] == r1["carpeta"] and r2["novedades"] is not None
    assert p.b_copiar.text() == "Copiar novedades" and "SOLO las NOVEDADES" in p.lbl.text()
    p._copiar()
    assert app.clipboard().text().startswith("# Novedades")
    assert "2 expediente" in p.lbl_seg.text()

    # si el usuario ya edito su maestro, el tercer expediente no lo toca
    m = r2["maestro"]
    os.utime(m, ns=(m.stat().st_atime_ns, m.stat().st_mtime_ns + 5_000_000_000))
    _pdf(tmp_path / "obras" / "o.pdf", PLANILLA[:1])
    r3 = correr(tmp_path / "obras", "Obras Públicas")
    assert r3["maestro"] is None and r3["maestro_editado"] == m and "no se tocó" in p.lbl.text()
    # al abrir la pantalla otra vez, el convenio sigue en la lista
    p2 = gp.PantallaPaquete()
    assert p2.c_curso.count() == 2 and "3 expediente" in p2.c_curso.itemText(1)
