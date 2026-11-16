"""Crea plantilla/convenio_modelo.docx a partir del convenio modelo bien hecho (036-DPCYG-2026).

Se quitan los datos personales (frentistas, representante) porque el programa los reemplaza siempre.
Uso: python herramientas/crear_plantilla.py "CONVENIO 036-DPCYG-2026 PRIORATO.docx" APELLIDO1 APELLIDO2
(los apellidos del representante del modelo, para borrarlos; no se guardan en el código)
"""
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

AQUI = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(AQUI))
from conv.docx_util import poner_texto, texto_de  # noqa: E402

d = docx.Document(sys.argv[1])
t = d.tables[0]
filas = t._tbl.findall(qn("w:tr"))
for fila in filas[2:]:  # se deja solo "Nº FRENTISTAS" y la fila de títulos
    t._tbl.remove(fila)
reemplazos = {
    "SEÑOR ": [("SEÑOR NOMBRE DEL REPRESENTANTE", None)],
    "C.C.": [("C.C. 0000000000", True)],
}
for p in d.paragraphs:
    for inicio, seg in reemplazos.items():
        if p.text.strip().startswith(inicio):
            poner_texto(p, seg)
    tx = p.text
    if tx.startswith("Teléfono: ") and any(ch.isdigit() for ch in tx):
        poner_texto(p, [("Teléfono: ", True), ("\t", True), ("0000000000", False)])
    if "Mail:" in tx and p.style.name.startswith("Heading"):
        poner_texto(p, [("Mail:", True), ("\t\t", True), ("correo@ejemplo.com", False)])
salida = AQUI / "plantilla" / "convenio_modelo.docx"
for p in d.paragraphs:
    for r in p.runs:
        apellidos = [a.upper() for a in sys.argv[2:]]
        if apellidos and any(a in r.text.upper() for a in apellidos):
            r.text = "NOMBRE DEL REPRESENTANTE" if apellidos[0] in r.text.upper() else ""
    if p.text.startswith("Calle:") and p.text.strip().endswith("Puruhanta"):
        poner_texto(p, [("Calle:", True), (" \t\t", None), ("Calle del representante", None)])
d.save(salida)
print("listo:", salida)
