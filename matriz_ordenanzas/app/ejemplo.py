"""Informes FICTICIOS (Word y PDF) con el formato de cumplimiento de ordenanzas, para las pruebas y el
diagnóstico. Nunca se usan informes reales en el repositorio."""
from __future__ import annotations

from pathlib import Path

GENERAL = [("CAMPO", "INFORMACIÓN"),
           ("DIRECCIÓN RESPONSABLE", "Dirección de Prueba Ambiental"),
           ("SERVIDOR/A RESPONSABLE Y CARGO", "Ing. Ana Ficticia Prueba — Analista de Prueba"),
           ("PERÍODO EVALUADO", "Del 1 de enero al 30 de junio de 2026"),
           ("ORDENANZA (TÍTULO OFICIAL)", "Ordenanza ficticia que regula los residuos de prueba"),
           ("FECHA DE VIGENCIA / REFORMAS", "Vigente desde 15/03/2019; reforma 10/08/2022"),
           ("DEPENDENCIAS CORRESPONSABLES", "Dirección Financiera de prueba")]
OBJETO = "La Dirección informa el cumplimiento de los Arts. 12 y 18 en las parroquias urbanas."
SEGUIMIENTO = [("ARTÍCULO / DISPOSICIÓN", "OBLIGACIÓN CONCRETA", "ACCIONES Y RESULTADOS", "ESTADO", "EVIDENCIA"),
               ("Art. 12", "Realizar campañas de separación de residuos.", "Se hizo 1 campaña en mayo.",
                "Cumplida", "Informe técnico 045-2026"),
               ("Art. 18", "Controlar a los generadores grandes.", "Se visitaron 5 de 12 generadores.",
                "En proceso", "Actas de visita"),
               ("Art. 20", "Publicar el catastro de gestores.", "Sin avance en el período.",
                "Pendiente", "Ninguna")]
INDICADORES = [("RESULTADO", "FUENTE DE VERIFICACIÓN"),
               ("1 campaña de separación realizada", "Informe técnico 045-2026 (Art. 12)"),
               ("420 personas capacitadas", "Listas de asistencia"),
               ("5 visitas de control", "Actas de visita")]
DIFICULTADES = [("DIFICULTAD O INCUMPLIMIENTO", "CAUSA IDENTIFICADA", "ACCIÓN PROPUESTA", "RESPONSABLE Y PLAZO"),
                ("Poco personal para control", "Vacantes sin llenar", "Pedir 2 técnicos",
                 "Talento Humano / 30-09-2026")]
CONCLUSIONES = ["1. Se cumplió la campaña del Art. 12.", "2. Se recomienda reforzar el control del Art. 18."]
FIRMAS = [("Elaborado por:", "Ing. Ana Ficticia Prueba", "Analista de Prueba"),
          ("Revisado y aprobado por:", "Mgs. Luis Ficticio Prueba", "Director de Prueba")]
FECHA = "Fecha: 8 de julio de 2026"


def crear_docx(ruta: str | Path) -> Path:
    import docx
    d = docx.Document()
    d.add_paragraph("INFORME DE CUMPLIMIENTO DE ORDENANZAS MUNICIPALES")

    def tabla(filas):
        t = d.add_table(rows=0, cols=len(filas[0]))
        for f in filas:
            celdas = t.add_row().cells
            for c, v in zip(celdas, f):
                c.text = v
    d.add_paragraph("1. INFORMACIÓN GENERAL")
    tabla(GENERAL)
    d.add_paragraph("2. OBJETO Y ALCANCE")
    d.add_paragraph(OBJETO)
    d.add_paragraph("3. SEGUIMIENTO DE OBLIGACIONES")
    tabla(SEGUIMIENTO)
    d.add_paragraph("4. INDICADORES Y RESULTADOS")
    tabla(INDICADORES)
    d.add_paragraph("5. DIFICULTADES Y ACCIONES CORRECTIVAS")
    tabla(DIFICULTADES)
    d.add_paragraph("6. CONCLUSIONES Y RECOMENDACIONES")
    for c in CONCLUSIONES:
        d.add_paragraph(c)
    d.add_paragraph("7. ANEXOS Y VALIDACIÓN")
    d.add_paragraph("1. Informe técnico 045-2026")
    tabla(FIRMAS)
    d.add_paragraph(FECHA)
    ruta = Path(ruta)
    d.save(str(ruta))
    return ruta


def crear_pdf(ruta: str | Path) -> Path:
    """PDF con texto y tablas con líneas (como un Word guardado como PDF)."""
    import pymupdf
    doc = pymupdf.open()
    pag = doc.new_page(width=595, height=842)
    y = [50]

    def nueva_hoja_si(alto):
        nonlocal pag
        if y[0] + alto > 800:
            pag = doc.new_page(width=595, height=842)
            y[0] = 50

    def texto(t, tam=10):
        nueva_hoja_si(20)
        pag.insert_text((60, y[0] + tam), t, fontsize=tam, fontname="helv")
        y[0] += tam + 10

    def tabla(filas, alto=34):
        ancho = 475 / len(filas[0])
        for f in filas:
            nueva_hoja_si(alto)
            for i, v in enumerate(f):
                r = pymupdf.Rect(60 + i * ancho, y[0], 60 + (i + 1) * ancho, y[0] + alto)
                pag.draw_rect(r, color=(0, 0, 0), width=0.7)
                pag.insert_textbox(r + (3, 3, -3, -3), v, fontsize=7, fontname="helv")
            y[0] += alto
        y[0] += 12
    texto("INFORME DE CUMPLIMIENTO DE ORDENANZAS MUNICIPALES", 12)
    texto("1. INFORMACIÓN GENERAL")
    tabla(GENERAL)
    texto("2. OBJETO Y ALCANCE")
    texto(OBJETO, 8)
    texto("3. SEGUIMIENTO DE OBLIGACIONES")
    tabla(SEGUIMIENTO, 40)
    texto("4. INDICADORES Y RESULTADOS")
    tabla(INDICADORES)
    texto("5. DIFICULTADES Y ACCIONES CORRECTIVAS")
    tabla(DIFICULTADES)
    texto("6. CONCLUSIONES Y RECOMENDACIONES")
    for c in CONCLUSIONES:
        texto(c, 8)
    texto("7. ANEXOS Y VALIDACIÓN")
    texto("1. Informe técnico 045-2026", 8)
    tabla(FIRMAS)
    texto(FECHA, 8)
    ruta = Path(ruta)
    doc.save(str(ruta))
    doc.close()
    return ruta
