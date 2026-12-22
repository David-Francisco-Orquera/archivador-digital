"""Caso David 2026-12-22, convenio 013-PSM-2023 (GAD Parroquial La Esperanza): los comprobantes
de egreso CE 2023/1504 y CE 2023/1610 salían «Cita indirecta» aunque sus PDF estaban en la carpeta
(«2023-07-04_Comprobante_SIN_NUMERO.pdf»…). El informe escribe «CE 2023/1504» y el comprobante dice
«COMPROBANTE DE EGRESO No. 1504» con el año aparte: no se reconocía. Además el CE 2023/1504 está
dos veces (…_Comprobante_… y …_Comprobante1_…): se toma uno y se avisa del otro."""
import shutil
from pathlib import Path

import docx
import pymupdf as fitz
import pytest

from pruebas.test_entrega import _docx_origen
from salida.entrega import CITA_INDIRECTA, crearEntrega
from salida.indice_informe import crearIndice

def _pdf(ruta, paginas):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for t in paginas:
        d.new_page().insert_textbox(fitz.Rect(60, 60, 540, 780), t, fontsize=11)
    d.save(str(ruta))
    d.close()


def armar(base: Path, formato="No. {n}"):
    conv = base / "013-PSM-2023_LA_ESPERANZA"
    ce = lambda n, f: ("GOBIERNO AUTONOMO DESCENTRALIZADO MUNICIPAL DE SAN MIGUEL DE IBARRA\n"
                       f"COMPROBANTE DE EGRESO {formato.format(n=n)}\nPeriodo: 2023\nFecha: {f}\n"
                       "Beneficiario: GAD PARROQUIAL RURAL LA ESPERANZA\nConcepto: Transferencia convenio "
                       "013-PSM-2023\nValor: USD 25.000,00")
    _pdf(conv / "2023-07-04_Comprobante_SIN_NUMERO.pdf", [ce(1504, "04/07/2023")])
    _pdf(conv / "2023-07-04_Comprobante1_SIN_NUMERO.pdf", [ce(1504, "04/07/2023") + "\n(copia)"])
    _pdf(conv / "2023-07-21_Comprobante2_SIN_NUMERO.pdf", [ce(1610, "21/07/2023")])
    _pdf(conv / "2023-06-30_Compromiso_000652.pdf", [
        "COMPROMISO PRESUPUESTARIO Nro. 000652\nIbarra, 30 de junio de 2023\nPartida 7801020\n"
        "Beneficiario: GAD Parroquial Rural La Esperanza"])
    _pdf(conv / "2023-07-20_Memorando_IMI-FIN-2023-01851-M.pdf", [
        "Memorando Nro. IMI-FIN-2023-01851-M\nIbarra, 20 de julio de 2023\nPARA: Tesorería\n"
        "Se adjunta el comprobante de egreso CE 2023/1504 del 4 de julio de 2023 y se solicita "
        "el pago del CE 2023/1610 al GAD Parroquial La Esperanza, convenio 013-PSM-2023."])
    _pdf(conv / "13-PSM-2023_01_05-04-2023_CONVENIO.pdf", [
        "CONVENIO DE COOPERACION Nro. 013-PSM-2023\nEntre el GAD Municipal de Ibarra y el GAD "
        "Parroquial Rural La Esperanza\nIbarra, 5 de abril de 2023\nPrimera.- Antecedentes",
        "Décima.- Terminación: acta de terminación y acta de liquidación."])
    inf = docx.Document()
    inf.add_paragraph("CONVENIO NRO. 013-PSM-2023")
    t = inf.add_table(rows=1, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "Nro. de Convenio:", "013-PSM-2023"
    inf.add_paragraph("2.1.\tEl 5 de abril de 2023 se suscribió el Convenio Nro. 013-PSM-2023.")
    inf.add_paragraph("2.2.\tEl 30 de junio de 2023 se emitió el Compromiso presupuestario Nro. 000652.")
    inf.add_paragraph("2.3.\tCon Comprobante de egreso CE 2023/1504 del 4 de julio de 2023 se transfirió el primer desembolso.")
    inf.add_paragraph("2.4.\tCon Memorando Nro. IMI-FIN-2023-01851-M del 20 de julio de 2023 se pidió el segundo pago.")
    inf.add_paragraph("2.5.\tCon Comprobante de egreso CE 2023/1610 del 21 de julio de 2023 se transfirió el segundo desembolso.")
    ruta = conv / "INFORME_TECNICO.docx"
    inf.save(str(ruta))
    return conv, ruta




C1504 = ("2023-07-04_Comprobante_SIN_NUMERO.pdf", "2023-07-04_Comprobante1_SIN_NUMERO.pdf")


def _estados(r):
    return {x.entrada.documento.split(" (")[0]: x for x in r["resultados"]}


@pytest.mark.parametrize("formato", ["No. {n}", "Nro: 000{n}", "Nº {n}"])
def test_indice_y_entrega_encuentran_los_comprobantes(tmp_path, formato):
    conv, inf = armar(tmp_path, formato)
    ind = crearIndice(inf, [conv])
    filas = {f["documento"].split(" (")[0]: f for f in ind["filas"]}
    # el 1504 está dos veces: vale cualquiera de las dos (el orden de los archivos cambia en Windows)
    for n, archivos in (("1504", C1504), ("1610", ("2023-07-21_Comprobante2_SIN_NUMERO.pdf",))):
        f = filas[f"Comprobante de egreso CE 2023/{n}"]
        assert f["origen"] != "Cita indirecta" and f["archivo"].startswith(archivos)
    assert "OTRAS COPIAS" in filas["Comprobante de egreso CE 2023/1504"]["ubicado"]
    r = crearEntrega(ind["docx"], [conv], tmp_path / "ENTREGA")
    e = _estados(r)
    usado = e["Comprobante de egreso CE 2023/1504"].origen.name
    assert usado in C1504
    assert e["Comprobante de egreso CE 2023/1610"].origen.name == "2023-07-21_Comprobante2_SIN_NUMERO.pdf"
    for k in ("Comprobante de egreso CE 2023/1504", "Comprobante de egreso CE 2023/1610"):
        assert e[k].estado.startswith(("Copiado", "Extraído")), (k, e[k].estado)
    # lo que ya salía bien sigue bien
    for k in ("Convenio 013-PSM-2023", "Compromiso presupuestario Nro. 000652",
              "Memorando IMI-FIN-2023-01851-M"):
        assert e[k].estado.startswith(("Copiado", "Extraído")), (k, e[k].estado)
    # la otra copia del 1504 se avisa, no se entrega dos veces y no da error
    otro = next(x for x in C1504 if x != usado)
    assert otro in e["Comprobante de egreso CE 2023/1504"].observacion
    nombres = [p.name for p in r["carpeta"].iterdir()]
    assert sum("1504" in n or "04 jul 2023" in n for n in nombres) == 1


def test_indice_viejo_con_cita_indirecta_igual_los_entrega(tmp_path):
    """El índice que David ya tiene dice «Cita indirecta» en esas filas: la entrega los busca
    por su contenido y, si están, los entrega."""
    conv, _inf = armar(tmp_path)
    idx = tmp_path / "indice_viejo.docx"
    _docx_origen(idx, [
        ["1", "Convenio Nro. 013-PSM-2023", "05/04/2023", "Digital", "13-PSM-2023_01_05-04-2023_CONVENIO.pdf"],
        ["12", "Comprobante de egreso CE 2023/1504", "04/07/2023", "Cita indirecta",
         "Cita indirecta: se cita en «2023-07-20_Memorando_IMI-FIN-2023-01851-M.pdf» (hoja 1)"],
        ["14", "Comprobante de egreso CE 2023/1610", "21/07/2023", "Cita indirecta",
         "Cita indirecta: se cita en «2023-07-20_Memorando_IMI-FIN-2023-01851-M.pdf» (hoja 1)"]])
    r = crearEntrega(idx, [conv], tmp_path / "E")
    e = {x.entrada.numero: x for x in r["resultados"]}
    assert e["12"].estado != CITA_INDIRECTA and e["12"].origen.name in C1504
    assert e["14"].estado != CITA_INDIRECTA and e["14"].origen.name == "2023-07-21_Comprobante2_SIN_NUMERO.pdf"


def test_copia_identica_se_avisa(tmp_path):
    conv, inf = armar(tmp_path)
    shutil.copy2(conv / "2023-07-04_Comprobante_SIN_NUMERO.pdf", conv / "2023-07-04_Comprobante1_SIN_NUMERO.pdf")
    ind = crearIndice(inf, [conv])
    r = crearEntrega(ind["docx"], [conv], tmp_path / "ENTREGA")
    x = _estados(r)["Comprobante de egreso CE 2023/1504"]
    otro = next(n for n in C1504 if n != x.origen.name)
    assert "otra copia igual" in x.observacion and otro in x.observacion
