"""Lista «documentación adjunta» del informe y kardex = cuentas por cobrar (David 2026-12-24, 013-PSM-2023)."""
from pathlib import Path

import docx

from salida import indice_informe as ii
from salida.entrega import Buscador, EntradaIndice, filasAgregadas
from salida.memoria_entrega import MemoriaEntrega


def _informe(ruta: Path) -> Path:
    d = docx.Document()
    d.add_paragraph("Convenio Nro. 013-PSM-2023 suscrito el 05/04/2023 (certificación de Secretaría "
                    "General del 11/04/2023).")
    d.add_paragraph("2.9. El kardex de Cuentas por Cobrar del GAD Parroquial La Esperanza, emitido por "
                    "Dirección Financiera el 14/12/2026, registra el CE 2023/1504.")
    d.add_paragraph("Como documentación adjunta al cierre del presente convenio se entrega:")
    for x in ("Convenio 013-PSM-2023 y certificación de Secretaría General del 11/04/2023.",
              "Comprobante de egreso CE 2023/1504 (04/07/2023), dos copias.",
              "Kardex de Cuentas por Cobrar del GAD Parroquial La Esperanza al 14/12/2026.",
              "Estado de cuenta bancario del GAD Parroquial."):
        d.add_paragraph(x)
    d.add_paragraph("Por lo expuesto, me permito solicitar se notifique el presente informe al GAD "
                    "Parroquial Rural La Esperanza y se proceda con el cierre del convenio, en base a "
                    "los documentos de respaldo que constan en el expediente.")
    d.save(ruta)
    return ruta


def test_todo_lo_adjunto_entra_una_sola_vez(tmp_path):
    ps, datos = ii.leerInforme(_informe(tmp_path / "informe.docx"))
    docs = ii.detectarDocumentos(ps, {**datos, "convenio": "013-PSM-2023"})
    nombres = [d.descripcion() for d in docs]
    kardex = [d for d in docs if d.nombre == "Kardex de Cuentas por Cobrar"]
    assert len(kardex) == 1 and len(kardex[0].menciones) >= 2       # una fila, varias menciones
    assert kardex[0].fecha is not None and kardex[0].fecha.isoformat() == "2026-12-14"
    cert = [d for d in docs if d.nombre == "Certificación de Secretaría General"]
    assert len(cert) == 1 and cert[0].fecha.isoformat() == "2023-04-11"
    assert len(cert[0].menciones) == 2                               # datos generales + lista
    assert any(n.startswith("Estado de cuenta bancario del GAD Parroquial") for n in nombres)
    assert sum("1504" in n for n in nombres) == 1
    assert sum(d.tipo == "Convenio" for d in docs) == 1
    assert not any("copias" in n or "Por lo expuesto" in n for n in nombres)


def test_kardex_y_cuentas_por_cobrar_son_el_mismo(tmp_path):
    a = tmp_path / "cuentas por cobrar, comprobante de abono en el gab ibarra.pdf"
    b = tmp_path / "otro.pdf"
    for p in (a, b):
        p.write_bytes(b"%PDF-1.4\n")
    assert Buscador([a, b]).porDocumento("Kardex de Cuentas por Cobrar") == [a]
    assert Buscador([a, b]).porDocumento("Kardex") == [a]


def test_fila_agregada_a_mano_se_conserva(tmp_path):
    arch = tmp_path / "kardex.pdf"
    arch.write_bytes(b"%PDF-1.4\n")
    m = MemoriaEntrega(tmp_path / "memoria.json")
    m.agregarFila("013-PSM-2023", "Kardex de Cuentas por Cobrar", "14/12/2026", arch, "h1")
    assert m.guardar()
    m2 = MemoriaEntrega(tmp_path / "memoria.json")         # al abrir de nuevo sigue ahí
    entradas = [EntradaIndice("1", "Convenio Nro. 013-PSM-2023", "", None, "B")]
    extra = filasAgregadas(m2, "013-PSM-2023", entradas)
    assert [e.documento for e in extra] == ["Kardex de Cuentas por Cobrar"]
    assert extra[0].numero == "2" and extra[0].fecha.isoformat() == "2026-12-14"
    assert m2.elegido("013-PSM-2023", "Kardex de Cuentas por Cobrar")["nombre"] == "kardex.pdf"
    # si el índice ya la trae, no se repite
    assert filasAgregadas(m2, "013-PSM-2023", entradas + extra) == []
