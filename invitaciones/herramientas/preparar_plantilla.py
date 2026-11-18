"""Convierte el oficio de ejemplo (ejemplo_original.docx) en la plantilla con campos {{...}}.

Uso: python invitaciones/herramientas/preparar_plantilla.py
Resultado: invitaciones/plantilla/Plantilla invitacion.docx
Se conserva el formato de cada párrafo (se deja el primer run y se vacían los demás).
"""
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

AQUI = Path(__file__).resolve().parent
ORIGEN = AQUI / "ejemplo_original.docx"
DESTINO = AQUI.parent / "plantilla" / "Plantilla invitacion.docx"


def poner(parrafo, *textos):
    """Deja en el párrafo los textos dados, uno por run (los runs sobrantes se vacían)."""
    runs = parrafo.runs
    for i, run in enumerate(runs):
        run.text = textos[i] if i < len(textos) else ""


def main():
    d = docx.Document(str(ORIGEN))
    p = d.paragraphs
    assert p[4].text == "Patricio Gavilima", "el ejemplo cambió"
    # antes se alineaba a la derecha con espacios; ahora con alineación derecha (no se corta la fecha)
    poner(p[0], "Oficio Nro. {{OFICIO}}")
    poner(p[1], "Ibarra, {{FECHA}}")
    p[0].alignment = p[1].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    poner(p[3], "{{TRATAMIENTO}}")
    poner(p[4], "{{NOMBRE}}")
    poner(p[5], "{{CARGO}}")
    poner(p[9], "Por medio de la presente, me permito extender ",
          "a usted la INVITACIÓN a la Firma de Convenio del Adoquinado {{DE_LAS_CALLES}} a {{PERTENECE}}.")
    poner(p[10], "{{CALLES}}")
    p[10].alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p[12].runs
    # Día / Hora / Lugar: se conservan las etiquetas en negrita
    textos = [x.text for x in r]
    nuevo = ["Día:", " ", "    {{DIA}}", "", "", "", "\n", "Hora:", " ", " {{HORA}}", "", "", "", "", "\n",
             "Lugar", ":", " ", "{{LUGAR}}"]
    assert len(textos) == len(nuevo), textos
    for run, t in zip(r, nuevo):
        run.text = t
    poner(p[18], "{{FIRMA_NOMBRE}}", "\n", "{{FIRMA_CARGO}}")
    DESTINO.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(DESTINO))
    print("Listo:", DESTINO)


if __name__ == "__main__":
    main()
