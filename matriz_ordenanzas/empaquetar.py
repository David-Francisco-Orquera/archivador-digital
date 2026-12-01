"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python <carpeta>/empaquetar.py"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import EXE, NOMBRE, VERSION  # noqa: E402
from piezas.empaquetar import Paquete, armar  # noqa: E402

# Repo PRIVADO solo de descargas; el programa lleva una llave de solo lectura (secreto DESCARGAS_LECTURA,
# la pone GitHub al armar). Cambiar ETIQUETA por programa.
DESCARGAS = "David-Francisco-Orquera/descargas"
ETIQUETA = "matriz-ordenanzas"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Doble clic en {EXE}.exe (no instala nada).
2. Arriba: "Crear matriz nueva..." (una matriz vacía) o "Abrir matriz..." (la que ya tiene).
3. "Agregar informes (Word o PDF)..." o arrástrelos a la ventana. A la izquierda se ve el informe y a la
   derecha la matriz llenándose: verde = tal cual del informe, amarillo = revisar, rojo = falta,
   azul = corregido por usted. Clic en una celda = ve de dónde salió; doble clic = la corrige.
4. "Guardar en la matriz": antes deja una copia de la matriz en Documentos\\{NOMBRE}\\respaldos.

VIGENCIA
Funciona hasta el 31 de diciembre de 2026. Para extenderlo hay que publicar una versión nueva
(se instala con actualizar.bat).

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "MatrizOrdenanzas.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=True,
                  datos=[(AQUI / "plantilla" / "MATRIZ_MONITOREO_CUMPLIMIENTO_ORDENANZAS.xlsx", "plantilla")],
                  recoger_datos=["docx", "pdfminer"], incluir_modulos=["pdfplumber"],
                  excluir=["pypdfium2", "pypdfium2_raw"],
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
