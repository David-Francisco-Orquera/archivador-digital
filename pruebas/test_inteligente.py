"""Archivador más inteligente (pedido de David 2026-12-15): recuerda lo que él decide en la
revisión (salida/memoria_entrega.py) y propone los archivos más parecidos a lo que falta
(salida/candidatos.py). Los casos son los que se corrigieron a mano en el 029 (14/12)."""
from __future__ import annotations

import re
from datetime import date
from pathlib import Path

from salida.candidatos import mejores, puntuar, textoCandidatos
from salida.extraer_documento import claveCodigo, preparar
from salida.memoria_entrega import NO, SI, USAR, MemoriaEntrega


def _h(p: Path) -> str:
    import hashlib
    return hashlib.sha1(p.read_bytes()).hexdigest()


def _archivo(ruta: Path, contenido: str) -> Path:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(contenido, encoding="utf-8")
    return ruta


# ------------------------------------------------------------------------------- memoria
def test_memoria_recuerda_si_no_y_usar(tmp_path):
    ruta = tmp_path / "datos" / "memoria_entrega.json"
    a = _archivo(tmp_path / "o" / "a.pdf", "contenido A")
    b = _archivo(tmp_path / "o" / "b.pdf", "contenido B")
    doc = "Memorando GPI-NA-DGVI-2022-736-M"
    m = MemoriaEntrega(ruta)
    m.decidir("029-GPI-PS-2023", doc, NO, a, _h(a))
    m.decidir("029-GPI-PS-2023", doc, SI, b, _h(b))
    assert m.guardar()
    m2 = MemoriaEntrega(ruta)                       # se lee de nuevo desde el disco
    assert m2.esRechazado("029-gpi-ps-2023", doc, a, _h)
    assert not m2.esRechazado("029-GPI-PS-2023", doc, b, _h)
    assert m2.esConfirmado("029-GPI-PS-2023", doc, b, _h)
    assert not m2.esConfirmado("OTRO-CONVENIO", doc, b, _h)    # cada convenio es aparte
    # aunque le cambien el nombre y la carpeta, es el mismo archivo (por su contenido)
    movido = _archivo(tmp_path / "otra" / "renombrado.pdf", "contenido A")
    assert m2.esRechazado("029-GPI-PS-2023", doc, movido, _h)
    # cambiar de opinión: «es este» sobre el rechazado lo saca de la lista de «no es»
    m2.decidir("029-GPI-PS-2023", doc, SI, a, _h(a))
    assert not m2.esRechazado("029-GPI-PS-2023", doc, a, _h)
    assert "Confirmaste «a.pdf»" in m2.texto("029-GPI-PS-2023", doc)


def test_memoria_ubica_el_elegido_aunque_lo_muevan(tmp_path):
    m = MemoriaEntrega(tmp_path / "m.json")
    c = _archivo(tmp_path / "o" / "oficio escaneado.pdf", "el oficio")
    m.decidir("999", "Oficio Nro. 130", USAR, c, _h(c))
    nuevo = _archivo(tmp_path / "o2" / "2023-01-10_Oficio_130.pdf", "el oficio")
    otro = _archivo(tmp_path / "o2" / "oficio escaneado.pdf", "otro contenido")
    assert m.ubicarElegido("999", "Oficio Nro. 130", [otro, nuevo], _h) == nuevo
    c.unlink()
    assert m.ubicarElegido("999", "Oficio Nro. 130", [otro], _h) is None


def test_memoria_aprende_numeros_equivalentes(tmp_path):
    """029 fila 33: el informe dice PCI-DGVI-2025-035 y la resolución real es
    PCI-DCP-REF-PAC-2025-035. Elegida una vez, se recuerda para otros convenios."""
    m = MemoriaEntrega(tmp_path / "m.json")
    r = _archivo(tmp_path / "o" / "RESOLUCION PCI-DCP-REF-PAC-2025-035.pdf", "res")
    doc = "Resolución Nro. PCI-DGVI-2025-035"
    m.decidir("029", doc, USAR, r, _h(r), preparar(doc, None).codigos)
    k = claveCodigo("PCI-DGVI-2025-035")
    assert claveCodigo("PCI-DCP-REF-PAC-2025-035") in m.alias()[k]
    # en otro convenio, con otra fecha que no coincide: igual sale primero por lo aprendido
    b = preparar(doc, date(2025, 1, 1))
    p, motivos = puntuar(b, "RESOLUCION PCI-DCP-REF-PAC-2025-035.pdf", "", m.alias())
    assert p >= 55 and any("antes elegiste" in x for x in motivos), (p, motivos)
    # si el archivo ya lleva el mismo número no hay nada que aprender
    m2 = MemoriaEntrega(tmp_path / "m2.json")
    s = _archivo(tmp_path / "o" / "Oficio PCI-DGVI-2025-035.pdf", "x")
    m2.decidir("029", doc, USAR, s, _h(s), preparar(doc, None).codigos)
    assert m2.alias() == {}


# ----------------------------------------------------------------------------- candidatos
def test_candidatos_casos_del_029():
    alias = {}
    # número con una letra distinta en el nombre (029 fila 9)
    b = preparar("Memorando GPI-NA-DGVI-2022-736-M", date(2022, 11, 2))
    p, mot = puntuar(b, "2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf", "", alias)
    assert p >= 80 and "una letra distinta" in mot[0], (p, mot)
    # número parecido (029 fila 33)
    b = preparar("Resolución Nro. PCI-DGVI-2025-035", date(2025, 11, 14))
    p, mot = puntuar(b, "RESOLUCION PCI-DCP-REF-PAC-2025-035.pdf", "", alias)
    assert 30 <= p < 80 and "parecido" in mot[0], (p, mot)
    # el número dentro del PDF (texto ya leído)
    b = preparar("Oficio Nro. IMI-OP-2026-00086-O", date(2026, 4, 29))
    texto = claveCodigo("OFICIO Nro. IMI-OP-2026-00086-O Ibarra, 29 de abril de 2026")
    p, mot = puntuar(b, "escaneo_17.pdf", texto, alias)
    assert p >= 60 and "dentro del PDF" in mot[0] and "la fecha aparece dentro" in mot, (p, mot)


def test_mejores_ordena_y_no_propone_lo_debil(tmp_path):
    archivos = [(Path("2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf"), ""),
                (Path("Memorando GPI-NA-DGVI-2022-797-M.pdf"), ""),          # otro número
                (Path("memorando varios.pdf"), ""),                           # solo el tipo
                (Path("2022-11-02_Acta.pdf"), "")]                            # solo la fecha
    c = mejores("Memorando GPI-NA-DGVI-2022-736-M", date(2022, 11, 2), archivos)
    assert [x.ruta.name for x in c] == ["2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf"], c
    t = textoCandidatos(c)
    assert "1) «2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf»" in t and "Usar este" in t
    assert textoCandidatos([]) == ""


# ------------------------------------------------------------------------------ caducidad
def test_archivador_caduca_despues_de_mayo_2027():
    """El Archivador solo lo usa David: caducidad de emergencia hasta mayo 2027 (2026-12-15)."""
    raiz = Path(__file__).resolve().parent.parent
    texto = (raiz / "archivador.pyw").read_text(encoding="utf-8")
    assert re.search(r'ULTIMO_DIA = "2027-05-31"', texto)
    assert texto.index("detener_si_vencio") > texto.index("--diagnostico")
    assert texto.index("detener_si_vencio") < texto.index('"--lote" in argumentos')
    from utilidades.caducidad import Caducidad
    assert Caducidad("x", "2027-05-31").ultimo_dia == date(2027, 5, 31)


# ------------------------------------------------------------- con la entrega de verdad
def test_entrega_aplica_lo_decidido_en_la_revision(tmp_path):
    from pruebas.test_entrega import _docx, _expediente, _oficio
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    malo = o / "2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf"
    _expediente(malo, [["texto borroso sin numero legible", "Ibarra", "Atentamente"]])
    bueno = o / "escaneo 17.pdf"
    _expediente(bueno, [_oficio("GPI-NA-DGVI-2026-0101-O", "5 de mayo de 2026")])
    idx = tmp_path / "i.docx"
    doc = "Memorando GPI-NA-DGVI-2022-736-M"
    _docx(idx, [["9", doc, "02/11/2022", "No ubicado en las carpetas revisadas", ""]])
    mem = MemoriaEntrega(tmp_path / "memoria.json")
    x = crearEntrega(idx, [o], tmp_path / "E", memoria=mem)["resultados"][0]
    assert x.origen == malo and "revisar" in x.estado.lower(), (x.estado, x.observacion)
    convenio = "999-GPI-PS-2020"

    # 1) «Es este»: la próxima vez ya no sale para revisar
    mem.decidir(convenio, doc, SI, malo, _h(malo))
    x = crearEntrega(idx, [o], tmp_path / "E2", memoria=mem)["resultados"][0]
    assert x.origen == malo and "revisar" not in x.estado.lower(), (x.estado, x.observacion)
    assert "Confirmado por ti" in x.observacion

    # 2) «No es este»: no se vuelve a usar y se proponen parecidos (que no sean él)
    mem.decidir(convenio, doc, NO, malo, _h(malo))
    x = crearEntrega(idx, [o], tmp_path / "E3", memoria=mem)["resultados"][0]
    assert x.origen != malo and x.estado == "No encontrado", (x.estado, x.observacion)
    assert all(c.ruta != malo for c in x.candidatos)

    # 3) «Usar este»: el archivo elegido se entrega aunque su contenido no diga el número
    mem.decidir(convenio, doc, USAR, bueno, _h(bueno), preparar(doc, None).codigos)
    x = crearEntrega(idx, [o], tmp_path / "E4", memoria=mem)["resultados"][0]
    assert x.origen == bueno and x.destino and x.destino.exists(), (x.estado, x.observacion)
    assert x.estado == "Copiado" and "Lo elegiste tú" in x.observacion


def test_no_encontrado_trae_los_mas_parecidos(tmp_path):
    """La resolución parecida con OTRA fecha no se entrega (es otro documento según la regla del
    14/12), pero ahora sale como el más parecido para que David decida con un clic."""
    from pruebas.test_entrega import _docx, _expediente
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    _expediente(o / "RESOLUCION PCI-DCP-REF-PAC-2025-036.pdf",
                [["PREFECTURA DE IMBABURA", "RESOLUCIÓN Nro. PCI-DCP-REF-PAC-2025-036",
                  "Dado en Ibarra, a 26 de mayo de 2025", "RESUELVE:", "Artículo 1.- Otra cosa."]])
    idx = tmp_path / "i.docx"
    _docx(idx, [["34", "Resolución Nro. PCI-DGVI-2025-036", "14/11/2025", "Expediente", ""]])
    x = crearEntrega(idx, [o], tmp_path / "E",
                     memoria=MemoriaEntrega(tmp_path / "m.json"))["resultados"][0]
    assert x.estado == "No encontrado", (x.estado, x.observacion)
    assert x.candidatos and x.candidatos[0].ruta.name == "RESOLUCION PCI-DCP-REF-PAC-2025-036.pdf"
    assert "Los más parecidos" in x.observacion
    # sin memoria (como antes) no cambia nada
    x = crearEntrega(idx, [o], tmp_path / "E2")["resultados"][0]
    assert x.estado == "No encontrado" and not x.candidatos


# ------------------------------------------------------------- acta de fiel cumplimiento
def test_fiel_cumplimiento_equivale_a_recepcion_definitiva():
    """David 15/12: «el acta de fiel cumplimiento es a veces también el acta de recepción
    definitiva»."""
    from salida.extraer_documento import equivalentesDe
    assert ("fiel_cumplimiento", "recepcion_definitiva") in equivalentesDe("Acta de Fiel Cumplimiento")
    assert ("fiel_cumplimiento", "cierre") in equivalentesDe("Acta de Fiel Cumplimiento")
    assert equivalentesDe("Acta de recepción definitiva") == [("recepcion_definitiva", "fiel_cumplimiento")]
    assert equivalentesDe("Oficio Nro. 130") == []
    b = preparar("Acta de Fiel Cumplimiento", None)
    p, mot = puntuar(b, "escaneo_4.pdf", claveCodigo("ACTA DE RECEPCIÓN DEFINITIVA En Ibarra"), {})
    assert p >= 30 and any(m.startswith("acta de recepcion definitiva") for m in mot), (p, mot)


def test_entrega_usa_recepcion_definitiva_para_fiel_cumplimiento(tmp_path):
    from pruebas.test_entrega import _docx
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    o.mkdir()
    (o / "ACTA DE RECEPCION DEFINITIVA.pdf").write_bytes(b"%PDF-1.4 acta")
    idx = tmp_path / "i.docx"
    _docx(idx, [["40", "Acta de Fiel Cumplimiento", "", "Expediente", ""]])
    x = crearEntrega(idx, [o], tmp_path / "E")["resultados"][0]
    assert x.estado == "Copiado - revisar", (x.estado, x.observacion)
    assert x.origen.name == "ACTA DE RECEPCION DEFINITIVA.pdf"
    assert "a veces es también el acta de fiel cumplimiento" in x.observacion
    # si también está la de fiel cumplimiento, va esa
    (o / "ACTA FIEL CUMPLIMIENTO.pdf").write_bytes(b"%PDF-1.4 otra")
    x = crearEntrega(idx, [o], tmp_path / "E2")["resultados"][0]
    assert x.origen.name == "ACTA FIEL CUMPLIMIENTO.pdf", x.observacion


def test_acta_de_cierre_del_029_es_el_acta_de_fiel_cumplimiento(tmp_path):
    """El 029 tiene el «Acta de Cierre y Fiel Cumplimiento» con nombre de archivo
    acta_cierre_convenio_nro_029-gpi-ps-2023-signed-signed-signed.pdf (y otra copia con una firma
    menos). Va la que tiene más firmas; la de OTRO convenio nunca."""
    from pruebas.test_entrega import _docx
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    o.mkdir()
    (o / "acta_cierre_convenio_nro_999-gpi-ps-2020-signed-signed.pdf").write_bytes(b"%PDF-1.4 dos")
    (o / "acta_cierre_convenio_nro_999-gpi-ps-2020-signed-signed-signed.pdf").write_bytes(b"%PDF-1.4 tres")
    (o / "acta_cierre_convenio_nro_179-gpi-ps-2021-signed-signed-signed-signed.pdf").write_bytes(b"%PDF-1.4 otro")
    idx = tmp_path / "i.docx"
    _docx(idx, [["47", "Acta de fiel cumplimiento", "", "Expediente", ""]])
    x = crearEntrega(idx, [o], tmp_path / "E")["resultados"][0]
    assert x.estado == "Copiado - revisar", (x.estado, x.observacion)
    assert x.origen.name == "acta_cierre_convenio_nro_999-gpi-ps-2020-signed-signed-signed.pdf"
    assert "acta de cierre a veces es también el acta de fiel cumplimiento" in x.observacion


def test_candidato_acta_de_cierre():
    b = preparar("Acta de fiel cumplimiento", None)
    p, mot = puntuar(b, "acta_cierre_convenio_nro_029-gpi-ps-2023-signed.pdf", "", {})
    assert p >= 30 and any(m.startswith("acta de cierre") for m in mot), (p, mot)


def test_es_este_sigue_valiendo_si_el_ocr_cambia_el_pdf(tmp_path):
    """Falla real (David 2026-12-17): marcaba «Es este», pulsaba «Aplicar mis decisiones» y los
    amarillos seguían amarillos. El OCR guarda su texto DENTRO del PDF escaneado, así que al
    rehacer la entrega el archivo ya no tenía la misma huella. Ahora vale también su ruta."""
    import pymupdf as fitz
    from pruebas.test_entrega import _docx, _expediente
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    malo = o / "2022-11-02_Memorando_GPI-NA-DGV1I-2022-736-M.pdf"
    _expediente(malo, [["texto borroso sin numero legible", "Ibarra", "Atentamente"]])
    idx = tmp_path / "i.docx"
    doc = "Memorando GPI-NA-DGVI-2022-736-M"
    _docx(idx, [["9", doc, "02/11/2022", "No ubicado en las carpetas revisadas", ""]])
    mem = MemoriaEntrega(tmp_path / "memoria.json")
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=mem)
    x = r["resultados"][0]
    assert x.origen == malo and "revisar" in x.estado.lower(), (x.estado, x.observacion)
    mem.decidir(r["convenio"], doc, SI, malo, _h(malo))
    mem.guardar()
    # el OCR escribe texto invisible dentro del mismo PDF: cambia tamaño y huella
    with fitz.open(str(malo)) as d:
        d[0].insert_text((50, 700), "texto del OCR", render_mode=3)
        d.saveIncr()
    assert malo.stat().st_size != mem.fila(r["convenio"], doc)[SI]["tam"]
    mem = MemoriaEntrega(tmp_path / "memoria.json")
    x = crearEntrega(idx, [o], tmp_path / "E", memoria=mem)["resultados"][0]   # «Aplicar»
    assert "revisar" not in x.estado.lower(), (x.estado, x.observacion)
    assert "Confirmado por ti" in x.observacion
    # un archivo con otro nombre y otra ruta no se toma por confirmado
    otro = tmp_path / "otra" / malo.name
    otro.parent.mkdir()
    otro.write_bytes(b"%PDF-1.4 otro")
    assert not mem.esConfirmado(r["convenio"], doc, otro, _h)


def test_es_este_vale_para_hojas_unidas(tmp_path):
    """Hojas unidas de dos archivos = PDF temporal nuevo en cada entrega (otra carpeta)."""
    from salida.memoria_entrega import TEMP_UNIR
    a = tmp_path / (TEMP_UNIR + "abc") / "Memorando 736.pdf"
    b = tmp_path / (TEMP_UNIR + "xyz") / "Memorando 736.pdf"
    for p, t in ((a, b"uno"), (b, b"dos cambiado")):
        p.parent.mkdir()
        p.write_bytes(t)
    mem = MemoriaEntrega(tmp_path / "m.json")
    mem.decidir("C", "Memorando 736", SI, a, _h(a))
    assert mem.esConfirmado("C", "Memorando 736", b, _h)
    assert not mem.esConfirmado("C", "Otro documento", b, _h)


def test_usar_este_respeta_el_archivo_elegido(tmp_path):
    """Falla de David 2026-12-17: «coloco usar un archivo en vez de otro y el programa me lo
    cambia por otro que no seleccioné». El elegido se entrega tal cual: ni la copia con más
    firmas u hojas, ni un archivo suelto con el mismo número, ni solo unas hojas."""
    import fitz

    from pruebas.test_entrega import _docx, _expediente, _oficio
    from salida.entrega import crearEntrega
    o = tmp_path / "o"
    acta = [["ACTA DE CIERRE Y FIEL CUMPLIMIENTO", "CONVENIO Nro. 999-GPI-PS-2020",
             "En Ibarra, a 12 de septiembre de 2022", "Las partes declaran cumplido el convenio."],
            ["Hoja de firmas", "Firman las partes", "Atentamente"]]
    tres = o / "acta_cierre_convenio-signed-signed-signed.pdf"
    _expediente(tres, acta + [["Firma adicional", "Atentamente"]])
    dos = o / "otra" / "acta_cierre_convenio-signed-signed.pdf"
    _expediente(dos, acta)
    # expediente grande y, aparte, el oficio suelto con el mismo número
    exp = o / "EXPEDIENTE COMPLETO.pdf"
    _expediente(exp, [_oficio(f"{i}-OTRO-2021", f"{i + 1} de mayo de 2021") for i in range(4)]
                + [_oficio("GPI-NA-DGVI-2021-0130-O", "15 de mayo de 2021")]
                + [_oficio(f"{i}-MAS-2021", f"{i + 2} de junio de 2021") for i in range(3)])
    suelto = o / "2021-05-15_Oficio_GPI-NA-DGVI-2021-0130-O.pdf"
    _expediente(suelto, [_oficio("GPI-NA-DGVI-2021-0130-O", "15 de mayo de 2021")])
    idx = tmp_path / "i.docx"
    d_acta, d_of = "Acta de cierre y fiel cumplimiento", "Oficio GPI-NA-DGVI-2021-0130-O"
    _docx(idx, [["1", d_acta, "12/09/2022", "acta_cierre_convenio-signed-signed-signed.pdf", ""],
                ["2", d_of, "15/05/2021", "2021-05-15_Oficio_GPI-NA-DGVI-2021-0130-O.pdf", ""]])
    mem = MemoriaEntrega(tmp_path / "m.json")
    conv = "999-GPI-PS-2020"
    mem.decidir(conv, d_acta, USAR, dos, _h(dos))
    mem.decidir(conv, d_of, USAR, exp, _h(exp), preparar(d_of, None).codigos)
    r = {x.entrada.numero: x for x in
         crearEntrega(idx, [o], tmp_path / "E", memoria=mem)["resultados"]}
    a, b = r["1"], r["2"]
    assert a.origen == dos and a.estado == "Copiado", (a.origen, a.estado, a.observacion)
    assert "Lo elegiste tú" in a.observacion
    assert b.origen == exp and b.estado == "Copiado", (b.origen, b.estado, b.observacion)
    with fitz.open(b.destino) as d:
        assert d.page_count == 8          # el expediente entero, como lo eligió
